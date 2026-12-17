# -*- coding: utf-8 -*-
"""
Request Status feature: subjects, students (registrations), request status
per subject, and a stand-alone document-status page for every request.

Copy this file next to views.py (letters/status_views.py) and add the URLs
listed in urls_snippet.txt.
"""
import re
import uuid
from collections import Counter, defaultdict
from datetime import date, datetime

from django.contrib import messages
from django.core.exceptions import ValidationError
from django.core.files.storage import default_storage
from django.core.validators import validate_email
from django.core.paginator import Paginator
from django.db import transaction
from django.db.models import Count, Q
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.utils import timezone
from django.views.decorators.http import require_POST

from .decorators import admin_required, get_role, staff_required
from .docgen import H_COMPANY, H_PERIOD, KIND_TO_TEMPLATE_TYPE, normalize_letter_type
from .names import clean as names_clean, join_name, split_full_name, strip_prefix
from .models import (
    ChangeLog,
    Course,
    Enrollment,
    GeneratedDocument,
    LetterType,
    LetterTypeMapping,
    Student,
    StudentRecord,
    UploadedBatch,
)
from .views import (
    _field_ready,
    _load_table,
    _parse_thai_date,
    get_student_email,
    log_activity,
)

PAGE_SIZE = 50
SEMESTER_RE = re.compile(r'^\d{4}/\d$')          # 2026/1
STUDENT_ID_RE = re.compile(r'^\d{7,10}$')          # digits only
SUBJECT_RE = re.compile(r'^\s*([A-Za-z]{2,6}\s*-?\s*\d{3,4}[A-Za-z]?)\s*[-:]?\s*(.*)$')   # "ITE497 สหกิจศึกษา"
VALID_YEARS = {'1', '2', '3', '4'}


def _valid_email(value):
    try:
        validate_email(value)
        return True
    except ValidationError:
        return False


DEFAULT_MIN_YEAR = 2          # year 1 students may not register internship subjects


def _one_per_semester_block(student, course, semester):
    """Reason text if the student already has a different subject in this semester, else None."""
    other = (Enrollment.objects.filter(student=student, semester=semester)
             .exclude(course=course).select_related('course').first())
    if other:
        return (f"Already registered in {other.course.code} for {semester} - "
                f"a student can register only one subject per semester")
    return None


def _split_subject(text):
    """'ITE497 สหกิจศึกษา' -> ('ITE497', 'สหกิจศึกษา'); returns (None, '') if it is not a subject code."""
    m = SUBJECT_RE.match(text or '')
    if not m:
        return None, ''
    return _norm_code(m.group(1)), m.group(2).strip()

# ----------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------
STAGE_RECEIVED, STAGE_DRAFT, STAGE_SIGNED, STAGE_SENT = 0, 1, 2, 3
STAGE_INFO = {
    STAGE_RECEIVED: ('รับคำร้อง', 'bg-gray-100 text-gray-700'),
    STAGE_DRAFT: ('อยู่ระหว่างดำเนินการ', 'bg-yellow-100 text-yellow-800'),
    STAGE_SIGNED: ('คณบดีลงนามแล้ว', 'bg-blue-100 text-blue-700'),
    STAGE_SENT: ('ส่งอีเมลแล้ว', 'bg-green-100 text-green-700'),
}

# "refer" in the UI = the 'confirm' (referral/confirmation) letter type
BASE_KINDS = [
    ('request', 'Request'),
    ('confirm', 'Confirm / Referral'),
    ('extension', 'Extension'),
]


def _norm_code(value):
    """ITCS 499 / itcs-499 -> ITCS499"""
    return re.sub(r'[\s\-_/]+', '', str(value or '')).upper()


def _has_file(field):
    """Cheap check (no storage call): is a file name stored on the field?"""
    return bool(field and getattr(field, 'name', ''))


def _list_stage(doc):
    """Stage used on list pages. Does not touch storage, so it stays fast."""
    if doc is None:
        return STAGE_RECEIVED
    if doc.email_sent_at or doc.status == GeneratedDocument.STATUS_SENT:
        return STAGE_SENT
    if _has_file(doc.signed_file):
        return STAGE_SIGNED
    if _has_file(doc.file) or doc.status == GeneratedDocument.STATUS_GENERATED:
        return STAGE_DRAFT
    return STAGE_RECEIVED


def _kind_resolver():
    """Same logic as docgen.resolve_letter_type, but loads the mapping once."""
    mapping = {
        m.raw_text: m.letter_type.slug
        for m in LetterTypeMapping.objects.select_related('letter_type')
    }

    def resolve(raw):
        raw = str(raw or '').strip()
        return mapping.get(raw) or normalize_letter_type(raw)

    return resolve


def _kind_columns():
    """Letter-type columns: the 3 built-in ones + any extra LetterType rows."""
    cols = list(BASE_KINDS)
    known = {slug for slug, _ in cols}
    for lt in LetterType.objects.order_by('id'):
        if lt.slug not in known:
            cols.append((lt.slug, lt.display_name))
            known.add(lt.slug)
    return cols


def _course_matches(code_norm, record_course):
    rec = _norm_code(record_course)
    return bool(code_norm) and bool(rec) and (rec == code_norm or code_norm in rec)


def _build_rows(enrollments):
    """
    For every enrollment find the student's request records for that subject
    and work out the status of each letter type.

    Matching rule: same student ID and the record's course_id equals (or
    contains) the subject code, ignoring spaces/case. The semester is not part
    of the match because the record's semester is derived from the internship
    period; it is shown in the cell tooltip instead.
    """
    enrollments = list(enrollments)
    columns = _kind_columns()
    col_slugs = {slug for slug, _ in columns}
    resolve = _kind_resolver()

    student_ids = {e.student.student_id.strip() for e in enrollments}
    records = list(
        StudentRecord.objects.filter(student_id__in=student_ids).order_by('id')
    )
    by_student = defaultdict(list)
    for r in records:
        by_student[r.student_id.strip()].append(r)

    latest_doc = {}
    for d in GeneratedDocument.objects.filter(record__in=records).order_by('id'):
        latest_doc[d.record_id] = d            # later id wins

    used_other = False
    rows = []
    for e in enrollments:
        code_norm = _norm_code(e.course.code)
        cells = {}
        for r in by_student.get(e.student.student_id.strip(), []):
            if not _course_matches(code_norm, r.course_id):
                continue
            kind = resolve(r.letter_type)
            if kind not in col_slugs:
                kind = 'other'
                used_other = True
            doc = latest_doc.get(r.id)
            cells[kind] = {                    # newest record per letter type
                'record': r,
                'doc': doc,
                'stage': _list_stage(doc),
                'label': STAGE_INFO[_list_stage(doc)][0],
                'css': STAGE_INFO[_list_stage(doc)][1],
            }
        rows.append({
            'enrollment': e,
            'student': e.student,
            'course': e.course,
            'cells': cells,
            'requested': bool(cells),
            'best_stage': max((c['stage'] for c in cells.values()), default=None),
        })

    if used_other:
        columns = columns + [('other', 'Other')]
    for row in rows:
        row['cell_list'] = [row['cells'].get(slug) for slug, _ in columns]
    return rows, columns


# ----------------------------------------------------------------------
# 1. Request status (main page)
# ----------------------------------------------------------------------
@staff_required
def request_status(request):
    q = request.GET.get('q', '').strip()                 # subject text
    subject_id = request.GET.get('subject', '').strip()
    semester = request.GET.get('semester', '').strip()
    year = request.GET.get('year', '').strip()           # whole academic year, e.g. 2569
    stage_f = request.GET.get('stage', '').strip()       # letter status
    student_q = request.GET.get('student', '').strip()
    state = request.GET.get('state', 'all')

    enrollments = Enrollment.objects.select_related('student', 'course')
    if q:
        enrollments = enrollments.filter(
            Q(course__code__icontains=q) | Q(course__name__icontains=q) | Q(course__name_th__icontains=q)
        )
    if subject_id.isdigit():
        enrollments = enrollments.filter(course_id=int(subject_id))
    if semester:
        enrollments = enrollments.filter(semester=semester)
    if year.isdigit():
        enrollments = enrollments.filter(semester__startswith=year + '/')
    if student_q:
        enrollments = enrollments.filter(
            Q(student__student_id__icontains=student_q) | Q(student__display_name__icontains=student_q)
        )
    enrollments = enrollments.order_by('course__code', 'student__student_id')

    rows, columns = _build_rows(enrollments)
    total = len(rows)
    requested = sum(1 for r in rows if r['requested'])
    emailed = sum(1 for r in rows if r['best_stage'] == STAGE_SENT)

    stage_ids = {'received': STAGE_RECEIVED, 'draft': STAGE_DRAFT, 'signed': STAGE_SIGNED, 'emailed': STAGE_SENT}
    if stage_f in stage_ids:
        rows = [r for r in rows if any(c and c['stage'] == stage_ids[stage_f] for c in r['cell_list'])]
    if state == 'requested':
        rows = [r for r in rows if r['requested']]
    elif state == 'not_requested':
        rows = [r for r in rows if not r['requested']]

    page = Paginator(rows, PAGE_SIZE).get_page(request.GET.get('page'))
    params = request.GET.copy()
    params.pop('page', None)

    return render(request, 'letters/request_status.html', {
        'page': page,
        'columns': columns,
        'total': total,
        'requested': requested,
        'not_requested': total - requested,
        'emailed': emailed,
        'courses': Course.objects.all(),
        'semesters': Enrollment.objects.order_by('-semester').values_list('semester', flat=True).distinct(),
        'years': sorted({str(x).split('/')[0] for x in Enrollment.objects.values_list('semester', flat=True) if '/' in str(x)}, reverse=True),
        'f': {'q': q, 'subject': subject_id, 'semester': semester, 'year': year, 'stage': stage_f,
              'student': student_q, 'state': state},
        'querystring': params.urlencode(),
        'has_roster': Enrollment.objects.exists(),
    })


# ----------------------------------------------------------------------
# 2. Document status (stand-alone page for one request)
# ----------------------------------------------------------------------
def _first(data, keys):
    for k in keys:
        v = (data or {}).get(k)
        if v and str(v).strip():
            return str(v).strip()
    return ''


@staff_required
def document_status(request, record_id):
    record = get_object_or_404(StudentRecord.objects.select_related('batch'), id=record_id)
    doc = GeneratedDocument.objects.filter(record=record).last()
    kind = _kind_resolver()(record.letter_type)
    kind_label = dict(_kind_columns()).get(kind, record.letter_type or '—')

    draft_ready = bool(doc and (_field_ready(doc.file) or doc.status in
                                (GeneratedDocument.STATUS_GENERATED, GeneratedDocument.STATUS_SENT)))
    skipped = bool(doc and doc.status == GeneratedDocument.STATUS_SKIPPED and not draft_ready)
    signed_ready = bool(doc and _field_ready(doc.signed_file))
    sent = bool(doc and (doc.email_sent_at or doc.status == GeneratedDocument.STATUS_SENT))

    try:
        email_to = get_student_email(record)
    except Exception:
        email_to = ''

    form_time = _first(record.data, ['Timestamp', 'timestamp', 'ประทับเวลา'])
    batch = record.batch

    steps = [
        {
            'title': '1. รับคำร้อง',
            'state': 'done',
            'time': batch.uploaded_at if batch else None,
            'detail': (f"Uploaded in batch #{batch.id} — {batch.file_name}" if batch else ''),
            'extra': (f"Form submitted: {form_time}" if form_time else ''),
            'links': [],
        },
        {
            'title': '2. อยู่ระหว่างดำเนินการ (สร้างร่างหนังสือ)',
            'state': 'done' if draft_ready else ('skipped' if skipped else 'todo'),
            'time': doc.created_at if (doc and draft_ready) else None,
            'detail': (f"Skipped: {doc.skip_reason}" if skipped and doc.skip_reason else ''),
            'extra': '',
            'links': ([{'label': 'Open draft (.docx)', 'url': reverse('letters:preview_record_docx', args=[record.id])},
                       {'label': 'Preview PDF', 'url': reverse('letters:preview_record_pdf', args=[record.id])}]
                      if draft_ready else []),
        },
        {
            'title': '3. คณบดีลงนามแล้ว (อัปโหลดไฟล์ลงนาม)',
            'state': 'done' if signed_ready else 'todo',
            'time': None,
            'detail': 'Signed PDF is attached to this request.' if signed_ready else 'Waiting for the signed PDF.',
            'extra': '',
            'links': ([{'label': 'Open signed PDF', 'url': reverse('letters:view_signed_pdf', args=[doc.id])}]
                      if signed_ready else []),
        },
        {
            'title': '4. ส่งอีเมลแล้ว',
            'state': 'done' if sent else 'todo',
            'time': doc.email_sent_at if (doc and sent) else None,
            'detail': (f"Sent to {email_to}" if sent and email_to else
                       (f"Will be sent to {email_to}" if email_to else 'No student email found in the data.')),
            'extra': '',
            'links': [],
        },
    ]

    # progress + "what to do next"
    done_count = sum(1 for s in steps if s['state'] == 'done')
    if done_count == 4:
        current = STAGE_SENT
        next_step = {'text': 'All steps are complete.', 'url': '', 'label': ''}
    elif skipped:
        current = STAGE_RECEIVED
        next_step = {'text': 'The draft was skipped. Check the reason and generate it again.',
                     'url': reverse('letters:preview', args=[batch.id]) if batch else '',
                     'label': 'Open batch preview'}
    elif not draft_ready:
        current = STAGE_RECEIVED
        next_step = {'text': 'The draft letter has not been generated yet.',
                     'url': reverse('letters:preview', args=[batch.id]) if batch else '',
                     'label': 'Open batch preview'}
    elif not signed_ready:
        current = STAGE_DRAFT
        next_step = {'text': 'Waiting for the signed PDF to be uploaded.',
                     'url': reverse('letters:signed_preview') + (f"?batch_id={batch.id}" if batch else ''),
                     'label': 'Upload signed papers'}
    else:
        current = STAGE_SIGNED
        next_step = {'text': 'Signed letter is ready to be emailed to the student.',
                     'url': reverse('letters:signed_preview') + (f"?batch_id={batch.id}" if batch else ''),
                     'label': 'Send emails'}

    student = Student.objects.filter(student_id=record.student_id.strip()).first()
    others = []
    docs_by_record = {}
    siblings = list(StudentRecord.objects.filter(student_id=record.student_id).exclude(id=record.id).order_by('-id'))
    for d in GeneratedDocument.objects.filter(record__in=siblings).order_by('id'):
        docs_by_record[d.record_id] = d
    resolve = _kind_resolver()
    for r in siblings:
        st = _list_stage(docs_by_record.get(r.id))
        others.append({'record': r, 'kind': resolve(r.letter_type), 'label': STAGE_INFO[st][0], 'css': STAGE_INFO[st][1]})

    return render(request, 'letters/document_status.html', {
        'record': record,
        'doc': doc,
        'student': student,
        'kind_label': kind_label,
        'steps': steps,
        'stage_label': STAGE_INFO[current][0],
        'stage_css': STAGE_INFO[current][1],
        'progress': int(done_count / 4 * 100),
        'next_step': next_step,
        'others': others,
        'changes': record.changes.select_related('changed_by'),
        'is_admin': get_role(request.user) == 'admin',
    })


def log_changes(request, record, new_company, new_period, reason=''):
    """Write one ChangeLog row for each of company / period that really changed."""
    reason = (reason or '').strip()[:255]
    for field, old, new in (('company', record.company, new_company), ('period', record.period, new_period)):
        old, new = (old or '').strip(), (new or '').strip()
        if old != new:
            ChangeLog.objects.create(record=record, field=field, old_value=old, new_value=new,
                                     reason=reason, changed_by=request.user)
            log_activity(request, 'CHANGE', f"Request #{record.id} {field}: '{old}' -> '{new}'" + (f" ({reason})" if reason else ''))


@admin_required
@require_POST
def record_change(request, record_id):
    """Admin edits the company and/or internship period after the change was approved on paper."""
    record = get_object_or_404(StudentRecord, id=record_id)
    company = request.POST.get('company', '').strip()
    period = request.POST.get('period', '').strip()
    reason = request.POST.get('reason', '').strip()
    if not company or not period:
        messages.error(request, "Company and period cannot be empty.")
        return redirect('letters:document_status', record_id=record.id)
    problem = _period_problem(period)
    if problem:
        messages.error(request, f"Period {problem}")
        return redirect('letters:document_status', record_id=record.id)
    if company == (record.company or '').strip() and period == (record.period or '').strip():
        messages.info(request, "Nothing changed.")
        return redirect('letters:document_status', record_id=record.id)
    log_changes(request, record, company, period, reason)
    data = dict(record.data or {})
    for key in list(data.keys()):
        k = str(key).lower()
        if key in H_COMPANY:
            data[key] = company
        if key in H_PERIOD:
            data[key] = period
    record.data, record.company, record.period = data, company, period
    record.save()
    messages.success(request, "Saved. The change is in the history below. Generate or download the letter again to use the new details.")
    return redirect('letters:document_status', record_id=record.id)


# ----------------------------------------------------------------------
# 3. Subjects
# ----------------------------------------------------------------------
@staff_required
def subject_list(request):
    q = request.GET.get('q', '').strip()
    courses = Course.objects.annotate(n_students=Count('enrollments'))
    if q:
        courses = courses.filter(Q(code__icontains=q) | Q(name__icontains=q) | Q(name_th__icontains=q))
    edit = None
    edit_id = request.GET.get('edit', '')
    if edit_id.isdigit():
        edit = Course.objects.filter(id=int(edit_id)).first()
    return render(request, 'letters/subject_list.html', {'courses': courses, 'edit': edit, 'q': q})


@staff_required
@require_POST
def subject_save(request):
    code = _norm_code(request.POST.get('code'))
    name = request.POST.get('name', '').strip()
    name_th = request.POST.get('name_th', '').strip()
    course_id = request.POST.get('id', '')
    min_year = request.POST.get('min_year', str(DEFAULT_MIN_YEAR)).strip()
    semester = request.POST.get('semester', '').strip()
    start_date = request.POST.get('start_date', '').strip() or None
    end_date = request.POST.get('end_date', '').strip() or None
    i_name = request.POST.get('instructor_name', '').strip()[:200]
    i_email = request.POST.get('instructor_email', '').strip()[:200]
    i_phone = request.POST.get('instructor_phone', '').strip()[:100]

    if semester and not SEMESTER_RE.match(semester):
        messages.error(request, "Semester must look like 2569/1.")
        return redirect('letters:subject_list')
    if not code:
        messages.error(request, "Subject code is required.")
        return redirect('letters:subject_list')
    if start_date and end_date and end_date < start_date:        # ISO dates compare as text
        messages.error(request, "The semester end date cannot be before the start date.")
        return redirect('letters:subject_list')
    if min_year not in VALID_YEARS:
        messages.error(request, "Minimum year must be 1-4.")
        return redirect('letters:subject_list')
    min_year = int(min_year)

    clash = Course.objects.filter(code=code)
    if course_id.isdigit():
        clash = clash.exclude(id=int(course_id))
    if clash.exists():
        messages.error(request, f"Subject {code} already exists.")
        return redirect('letters:subject_list')

    if course_id.isdigit():
        course = get_object_or_404(Course, id=int(course_id))
        course.code, course.name, course.name_th, course.min_year = code, name, name_th, min_year
        course.semester, course.start_date, course.end_date = semester, start_date, end_date
        course.instructor_name, course.instructor_email, course.instructor_phone = i_name, i_email, i_phone
        course.save()
        messages.success(request, f"Subject {code} updated.")
    else:
        Course.objects.create(code=code, name=name, name_th=name_th, min_year=min_year,
                              semester=semester, start_date=start_date, end_date=end_date,
                              instructor_name=i_name, instructor_email=i_email, instructor_phone=i_phone)
        messages.success(request, f"Subject {code} added.")
    log_activity(request, 'EDIT_SUBJECT', f"Saved subject {code}")
    return redirect('letters:subject_list')


@staff_required
@require_POST
def subject_delete(request, pk):
    course = get_object_or_404(Course, pk=pk)
    code = course.code
    # Once the semester of a subject has started, the subject cannot be deleted.
    if course.started:
        messages.error(request, f"Subject {code} cannot be deleted: its semester {course.semester or ''} started on {course.start_date:%d/%m/%Y}.")
        return redirect('letters:subject_list')
    course.delete()                                      # also removes its registrations
    log_activity(request, 'DELETE_SUBJECT', f"Deleted subject {code}")
    messages.success(request, f"Subject {code} deleted.")
    return redirect('letters:subject_list')


SUBJECT_IMPORT_ALIASES = {
    'code': ['code', 'subject', 'subjectcode', 'courseid', 'รหัสวิชา', 'รหัส'],
    'name': ['name', 'nameen', 'englishname', 'subjectname', 'ชื่อวิชา', 'ชื่อภาษาอังกฤษ'],
    'name_th': ['nameth', 'thainame', 'ชื่อไทย', 'ชื่อวิชาภาษาไทย'],
    'min_year': ['minyear', 'minimumyear', 'ชั้นปีขั้นต่ำ'],
    'semester': ['semester', 'term', 'ภาคเรียน', 'ภาคการศึกษา'],
    'start_date': ['startdate', 'semesterstart', 'start', 'วันเริ่ม', 'วันเริ่มภาคเรียน'],
    'end_date': ['enddate', 'semesterend', 'end', 'วันสิ้นสุด', 'วันสิ้นสุดภาคเรียน'],
    'instructor_name': ['instructorname', 'instructor', 'อาจารย์ผู้ดูแล', 'อาจารย์'],
    'instructor_email': ['instructoremail', 'อีเมลอาจารย์'],
    'instructor_phone': ['instructorphone', 'เบอร์โทรอาจารย์'],
}


def _parse_date(text):
    text = (text or '').strip()
    if not text or text.lower() == 'nat':
        return None
    try:
        return datetime.strptime(text[:10], '%Y-%m-%d').date()
    except ValueError:
        return None


@staff_required
@require_POST
def subject_import(request):
    """CSV/Excel with columns: code, name, name_th, min_year, semester, start_date, end_date,
    instructor_name, instructor_email, instructor_phone (only code is required)."""
    f = request.FILES.get('file')
    if not f:
        messages.error(request, "Choose a CSV or Excel file first.")
        return redirect('letters:subject_list')
    try:
        df = _load_table(f)
    except Exception as e:
        messages.error(request, f"Could not read the file: {e}")
        return redirect('letters:subject_list')

    col = {}
    for header in df.columns:
        key = _header_key(header)
        for field, aliases in SUBJECT_IMPORT_ALIASES.items():
            if field not in col and key in aliases:
                col[field] = header
    if 'code' not in col:
        messages.error(request, "The file needs a subject code column (code).")
        return redirect('letters:subject_list')

    def cell(row, field):
        return str(row.get(col[field], '') if field in col else '').strip()

    created = updated = 0
    problems = []
    with transaction.atomic():
        for idx, row in enumerate(df.to_dict(orient='records')):
            line = idx + 2
            code, name_from_code = _split_subject(cell(row, 'code'))
            if not code:
                problems.append((line, f"'{cell(row, 'code')}' is not a valid subject code (e.g. ITE497) - row skipped"))
                continue
            name = cell(row, 'name')
            name_th = cell(row, 'name_th') or name_from_code
            min_year_text = cell(row, 'min_year')
            if min_year_text and min_year_text not in VALID_YEARS:
                problems.append((line, f"minimum year '{min_year_text}' must be 1-4 - {DEFAULT_MIN_YEAR} used"))
                min_year_text = ''
            min_year = int(min_year_text) if min_year_text else None
            extra = {'semester': cell(row, 'semester'),
                     'instructor_name': cell(row, 'instructor_name'),
                     'instructor_email': cell(row, 'instructor_email'),
                     'instructor_phone': cell(row, 'instructor_phone')}
            for dfield in ('start_date', 'end_date'):
                raw = cell(row, dfield)
                parsed = _parse_date(raw)
                if raw and not parsed:
                    problems.append((line, f"{dfield} '{raw}' is not a date (use YYYY-MM-DD) - left empty"))
                extra[dfield] = parsed
            course, was_created = Course.objects.get_or_create(
                code=code, defaults={'name': name, 'name_th': name_th, 'min_year': min_year or DEFAULT_MIN_YEAR,
                                     **{k: v for k, v in extra.items() if v}})
            if was_created:
                created += 1
            else:
                changed = False
                if name and course.name != name:
                    course.name, changed = name, True
                if name_th and course.name_th != name_th:
                    course.name_th, changed = name_th, True
                if min_year and course.min_year != min_year:
                    course.min_year, changed = min_year, True
                for k, v in extra.items():
                    if v and getattr(course, k) != v:
                        setattr(course, k, v)
                        changed = True
                if changed:
                    course.save()
                    updated += 1

    log_activity(request, 'IMPORT_SUBJECTS', f"Imported subjects: {created} new, {updated} updated, {len(problems)} problem(s)")
    messages.success(request, f"Imported {created} new and updated {updated} existing subject(s).")
    if problems:
        shown = "; ".join(f"row {n}: {t}" for n, t in problems[:10])
        messages.warning(request, f"{len(problems)} problem(s) found in the file. {shown}")
    return redirect('letters:subject_list')


# ----------------------------------------------------------------------
# 4. Students and registrations
# ----------------------------------------------------------------------
@staff_required
def student_list(request):
    q = request.GET.get('q', '').strip()
    year = request.GET.get('year', '').strip()
    students = Student.objects.prefetch_related('enrollments__course')
    if q:
        students = students.filter(Q(student_id__icontains=q) | Q(display_name__icontains=q)
                                   | Q(first_name__icontains=q) | Q(last_name__icontains=q))
    if year:
        students = students.filter(year=year)
    page = Paginator(students, PAGE_SIZE).get_page(request.GET.get('page'))
    params = request.GET.copy()
    params.pop('page', None)
    return render(request, 'letters/student_list.html', {
        'page': page,
        'q': q,
        'year': year,
        'years': Student.objects.exclude(year='').order_by('year').values_list('year', flat=True).distinct(),
        'querystring': params.urlencode(),
        'total': students.count(),
    })


@staff_required
def enrollment_list(request):
    """All registrations (student x subject x semester) with filters."""
    q = request.GET.get('q', '').strip()
    semester = request.GET.get('semester', '').strip()
    course_id = request.GET.get('course', '').strip()
    year = request.GET.get('year', '').strip()
    rows = Enrollment.objects.select_related('student', 'course')
    if q:
        rows = rows.filter(Q(student__student_id__icontains=q) | Q(student__display_name__icontains=q)
                           | Q(student__first_name__icontains=q) | Q(student__last_name__icontains=q))
    if semester:
        rows = rows.filter(semester=semester)
    if course_id.isdigit():
        rows = rows.filter(course_id=int(course_id))
    if year:
        rows = rows.filter(student__year=year)
    total = rows.count()
    page = Paginator(rows, PAGE_SIZE).get_page(request.GET.get('page'))
    params = request.GET.copy()
    params.pop('page', None)
    return render(request, 'letters/enrollment_list.html', {
        'page': page, 'total': total, 'q': q, 'semester': semester, 'course_id': course_id, 'year': year,
        'semesters': Enrollment.objects.order_by('-semester').values_list('semester', flat=True).distinct(),
        'courses': Course.objects.all(),
        'querystring': params.urlencode(),
    })


@staff_required
def student_form(request, pk=None):
    student = get_object_or_404(Student, pk=pk) if pk else None
    courses = Course.objects.all()
    form = {
        'student_id': student.student_id if student else '',
        'first_name': student.first_name if student else '',
        'middle_name': (student.middle_name or '') if student else '',
        'last_name': student.last_name if student else '',
        'email': student.email if student else '',
        'year': student.year if student else '',
        'semester': '',
        'courses': [],
    }
    errors = []

    if request.method == 'POST':
        form.update({
            'student_id': request.POST.get('student_id', '').strip(),
            'first_name': names_clean(request.POST.get('first_name')),
            'middle_name': names_clean(request.POST.get('middle_name')),
            'last_name': names_clean(request.POST.get('last_name')),
            'email': request.POST.get('email', '').strip(),
            'year': request.POST.get('year', '').strip(),
            'semester': request.POST.get('semester', '').strip(),
            'courses': request.POST.getlist('courses'),
        })
        if not form['student_id']:
            errors.append("Student ID is required.")
        elif not STUDENT_ID_RE.match(form['student_id']):
            errors.append("Student ID must be 7-10 digits.")
        if form['email'] and not _valid_email(form['email']):
            errors.append("Email address is not valid.")
        if form['year'] and form['year'] not in VALID_YEARS:
            errors.append("Year must be 1-4.")
        if not form['first_name']:
            errors.append("First name is required.")
        if not form['last_name']:
            errors.append("Last name is required.")
        clash = Student.objects.filter(student_id=form['student_id'])
        if student:
            clash = clash.exclude(pk=student.pk)
        if form['student_id'] and clash.exists():
            errors.append(f"Student ID {form['student_id']} already exists.")
        picked = [int(c) for c in form['courses'] if str(c).isdigit()]
        if picked and not SEMESTER_RE.match(form['semester']):
            errors.append("Enter the semester as year/term, e.g. 2026/1, when you select subjects.")
        if len(set(picked)) > 1:
            errors.append("A student can register only one subject per semester - choose one subject.")
        for course in Course.objects.filter(id__in=set(picked)):
            if student is not None and SEMESTER_RE.match(form['semester']):
                reason = _one_per_semester_block(student, course, form['semester'])
                if reason:
                    errors.append(reason + ".")

        if not errors:
            with transaction.atomic():
                if student is None:
                    student = Student()
                student.student_id = form['student_id']
                student.first_name = form['first_name']
                student.middle_name = form['middle_name'] or None
                student.last_name = form['last_name']
                student.email = form['email']
                student.year = form['year']
                student.save()
                added = 0
                for cid in (c for c in form['courses'] if str(c).isdigit()):
                    if cid.isdigit():
                        _, created = Enrollment.objects.get_or_create(
                            student=student, course_id=int(cid), semester=form['semester'])
                        added += created
            log_activity(request, 'EDIT_STUDENT', f"Saved student {student.student_id} (+{added} registrations)")
            messages.success(request, f"Saved {student.student_id}" + (f" with {added} new registration(s)." if added else "."))
            return redirect('letters:student_detail', pk=student.pk)

    return render(request, 'letters/student_form.html', {
        'student': student,
        'form': form,
        'errors': errors,
        'courses': courses,
        'selected_courses': {int(c) for c in form['courses'] if str(c).isdigit()},
    })


@staff_required
def student_detail(request, pk):
    student = get_object_or_404(Student, pk=pk)
    enrollments = student.enrollments.select_related('student', 'course')
    rows, columns = _build_rows(enrollments)

    # requests from this student that match none of the registered subjects
    matched_ids = {c['record'].id for r in rows for c in r['cells'].values()}
    resolve = _kind_resolver()
    unmatched = []
    recs = list(StudentRecord.objects.filter(student_id=student.student_id).exclude(id__in=matched_ids))
    docs = {}
    for d in GeneratedDocument.objects.filter(record__in=recs).order_by('id'):
        docs[d.record_id] = d
    for r in recs:
        st = _list_stage(docs.get(r.id))
        unmatched.append({'record': r, 'kind': resolve(r.letter_type),
                          'label': STAGE_INFO[st][0], 'css': STAGE_INFO[st][1]})

    # ---- internship history: every request this student has made, newest first ----
    all_recs = list(StudentRecord.objects.filter(student_id=student.student_id).order_by('-id'))
    docs_by_rec = {}
    for d in GeneratedDocument.objects.filter(record__in=all_recs).order_by('id'):
        docs_by_rec[d.record_id] = d
    reg = [(_norm_code(e.course.code), e.course, e.semester) for e in student.enrollments.select_related('course')]
    history = []
    for r in all_recs:
        norm = _norm_code(r.course_id)
        hit = next(((c, sem) for code, c, sem in reg if code and code in norm and (not r.semester or sem == r.semester)), None) if norm else None
        st = _list_stage(docs_by_rec.get(r.id))
        history.append({'record': r, 'kind': resolve(r.letter_type), 'registered': hit is not None,
                        'label': STAGE_INFO[st][0], 'css': STAGE_INFO[st][1]})
    companies = sorted({h['record'].company.strip() for h in history if h['record'].company.strip()})

    return render(request, 'letters/student_detail.html', {
        'student': student, 'rows': rows, 'columns': columns, 'unmatched': unmatched,
        'history': history, 'companies': companies,
    })


@staff_required
@require_POST
def student_bulk_delete(request):
    """Delete the ticked students, or every student that matches the current search / year filter."""
    if request.POST.get('all_matching') == '1':
        q = request.POST.get('q', '').strip()
        year = request.POST.get('year', '').strip()
        students = Student.objects.all()
        if q:
            students = students.filter(Q(student_id__icontains=q) | Q(display_name__icontains=q)
                                       | Q(first_name__icontains=q) | Q(last_name__icontains=q))
        if year:
            students = students.filter(year=year)
    else:
        ids = [int(i) for i in request.POST.getlist('ids') if i.isdigit()]
        students = Student.objects.filter(id__in=ids)
    n = students.count()
    if not n:
        messages.warning(request, "No students were ticked.")
    else:
        students.delete()
        log_activity(request, 'DELETE_STUDENT', f"Deleted {n} student(s) at once from the Students page")
        messages.success(request, f"{n} student(s) deleted with their registrations. Request records are kept.")
    return redirect('letters:student_list')


@staff_required
@require_POST
def student_delete(request, pk):
    student = get_object_or_404(Student, pk=pk)
    sid = student.student_id
    student.delete()
    log_activity(request, 'DELETE_STUDENT', f"Deleted student {sid}")
    messages.success(request, f"Student {sid} deleted. Their request records are kept.")
    return redirect('letters:student_list')


@staff_required
def request_manage(request):
    """Every saved request in one table: search, filter, edit and delete (one or many)."""
    q = request.GET.get('q', '').strip()
    semester = request.GET.get('semester', '').strip()
    batch_id = request.GET.get('batch', '').strip()
    rows = StudentRecord.objects.select_related('batch').order_by('-id')
    if q:
        rows = rows.filter(Q(student_id__icontains=q) | Q(display_name__icontains=q) | Q(company__icontains=q))
    if semester:
        rows = rows.filter(semester=semester)
    if batch_id.isdigit():
        rows = rows.filter(batch_id=int(batch_id))
    total = rows.count()
    page = Paginator(rows, PAGE_SIZE).get_page(request.GET.get('page'))
    resolve = _kind_resolver()
    for r in page:
        r.kind = resolve(r.letter_type)
    params = request.GET.copy()
    params.pop('page', None)
    return render(request, 'letters/request_manage.html', {
        'page': page, 'total': total, 'q': q, 'semester': semester, 'batch_id': batch_id,
        'semesters': StudentRecord.objects.exclude(semester='').order_by('-semester').values_list('semester', flat=True).distinct(),
        'batches': UploadedBatch.objects.annotate(n=Count('records')).order_by('-uploaded_at')[:50],
        'querystring': params.urlencode(),
    })


@staff_required
@require_POST
def batch_delete(request, batch_id):
    """Delete a whole upload with every request that came from it."""
    batch = get_object_or_404(UploadedBatch, pk=batch_id)
    name, n = batch.file_name, batch.records.count()
    batch.delete()
    log_activity(request, 'DELETE_BATCH', f"Deleted upload '{name}' with {n} request(s)")
    messages.success(request, f"Upload '{name}' deleted together with its {n} request(s).")
    return redirect('letters:request_manage')


@staff_required
@require_POST
def request_bulk_delete(request):
    ids = [int(i) for i in request.POST.getlist('ids') if i.isdigit()]
    if not ids:
        messages.warning(request, "No requests were ticked.")
    else:
        n = StudentRecord.objects.filter(id__in=ids).count()
        StudentRecord.objects.filter(id__in=ids).delete()
        log_activity(request, 'DELETE_RECORD', f"Deleted {n} request(s) from Request management")
        messages.success(request, f"{n} request(s) deleted.")
    nxt = request.POST.get('next', '')
    return redirect(nxt if nxt.startswith('/') and not nxt.startswith('//') else 'letters:request_manage')


@staff_required
@require_POST
def record_delete(request, record_id):
    """Delete one request (and its letters) from the student's history."""
    rec = get_object_or_404(StudentRecord, pk=record_id)
    sid, label = rec.student_id, f"{rec.course_id} {rec.semester}".strip()
    student = Student.objects.filter(student_id=sid).first()
    rec.delete()
    log_activity(request, 'DELETE_RECORD', f"Deleted request of {sid} ({label}) from the student page")
    messages.success(request, f"Request of {sid} deleted.")
    nxt = request.POST.get('next', '')
    if nxt.startswith('/') and not nxt.startswith('//'):
        return redirect(nxt)
    if student:
        return redirect('letters:student_detail', pk=student.pk)
    return redirect('letters:student_list')


@staff_required
@require_POST
def enrollment_delete(request, pk):
    enrollment = get_object_or_404(Enrollment.objects.select_related('student', 'course'), pk=pk)
    student_pk = enrollment.student_id
    enrollment.delete()
    messages.success(request, "Registration removed.")
    return redirect('letters:student_detail', pk=student_pk)


# ----------------------------------------------------------------------
# 5. Import students + registrations from CSV / Excel
# ----------------------------------------------------------------------
IMPORT_ALIASES = {
    'student_id': ['studentid', 'id', 'รหัสนักศึกษา', 'รหัส'],
    'name': ['name', 'fullname', 'displayname', 'ชื่อ', 'ชื่อนามสกุล', 'ชื่อสกุล'],
    'first_name': ['firstname', 'givenname', 'ชื่อจริง', 'ชื่อต้น'],
    'middle_name': ['middlename', 'ชื่อกลาง'],
    'last_name': ['lastname', 'surname', 'familyname', 'นามสกุล'],
    'year': ['year', 'ชั้นปี', 'ปี'],
    'email': ['email', 'อีเมล'],
    'semester': ['semester', 'ภาคเรียน', 'เทอม'],
    'subjects': ['subject', 'subjects', 'course', 'courses', 'courseid', 'รหัสวิชา', 'วิชา'],
}


def _header_key(h):
    return re.sub(r'[\s_\-\.]+', '', str(h or '').lower())


# ---- "are you sure?" step: hold the file between the check and the import ----
def _stash_upload(request, f, kind, **extra):
    """Save the uploaded file temporarily and remember it in the session. Returns a token."""
    token = uuid.uuid4().hex
    f.seek(0)
    path = default_storage.save(f"pending_imports/{token}/{f.name}", f)
    pending = request.session.get('pending_imports', {})
    pending[token] = {'path': path, 'name': f.name, 'kind': kind, **extra}
    request.session['pending_imports'] = pending
    request.session.modified = True
    return token


def _load_stash(request, token, kind):
    """-> (open file, info) or (None, None) if the token is unknown/expired."""
    info = request.session.get('pending_imports', {}).get(token)
    if not info or info.get('kind') != kind:
        return None, None
    try:
        return default_storage.open(info['path']), info
    except Exception:
        return None, None


def _drop_stash(request, token):
    pending = request.session.get('pending_imports', {})
    info = pending.pop(token, None)
    if info:
        try:
            default_storage.delete(info['path'])
        except Exception:
            pass
    request.session['pending_imports'] = pending
    request.session.modified = True


def _problem(line, level, who, text):
    """level: 'skip' = this data will not be imported, 'warn' = imported but please check."""
    return {'where': f"Row {line}", 'level': level, 'who': who, 'text': text}


def _import_students_table(df, default_semester, commit):
    """
    Read the table and create/update students, subjects and registrations.
    commit=False is a dry run: everything is rolled back, only the report is returned.
    """
    col = {}
    for header in df.columns:
        key = _header_key(header)
        for field, aliases in IMPORT_ALIASES.items():
            if field not in col and key in aliases:
                col[field] = header
    if 'last_name' in col and 'first_name' not in col and 'name' in col:
        col['first_name'] = col.pop('name')       # a "ชื่อ" column next to a last-name column is the first name
    has_parts = 'first_name' in col
    if 'student_id' not in col or not (has_parts or 'name' in col):
        return {'error': "The file needs a student ID column and a name column (or first name and last name columns)."}

    def cell(row, field):
        return str(row.get(col[field], '') if field in col else '').strip()

    regs = rows_ok = 0
    new_ids, updated_ids = set(), set()      # distinct students (a student can appear on several rows)
    new_courses = set()
    problems = []
    seen = {}                     # student_id -> (row number, name) for in-file duplicates
    seen_regs = set()

    with transaction.atomic():
        for idx, row in enumerate(df.to_dict(orient='records')):
            line = idx + 2        # row number as shown in Excel (header = row 1)
            sid = cell(row, 'student_id')
            if has_parts:
                first, middle = strip_prefix(cell(row, 'first_name')), names_clean(cell(row, 'middle_name'))
                last, check = names_clean(cell(row, 'last_name')), False
            else:
                first, middle, last, check = split_full_name(cell(row, 'name'))
            name = join_name(first, middle, last)

            if not sid:
                problems.append(_problem(line, 'skip', name or '(no ID)', "Student ID is empty - row not imported"))
                continue
            if not STUDENT_ID_RE.match(sid):
                problems.append(_problem(line, 'skip', sid, f"Student ID '{sid}' must be 7-10 digits - row not imported"))
                continue
            if not name:
                problems.append(_problem(line, 'skip', sid, "Name is empty - row not imported"))
                continue

            if sid in seen and seen[sid][1] != name:
                problems.append(_problem(line, 'warn', sid,
                    f"Duplicate ID with a different name: '{name}' here vs '{seen[sid][1]}' on row {seen[sid][0]} - first name kept"))
                name = seen[sid][1]
            seen.setdefault(sid, (line, name))

            student, created = Student.objects.get_or_create(
                student_id=sid,
                defaults={'display_name': name, 'first_name': first, 'middle_name': middle or None, 'last_name': last})
            if check and not has_parts:
                problems.append(_problem(line, 'warn', sid,
                    f"Name '{name}' was split as first '{first}', middle '{middle or '-'}', last '{last or '-'}' - please check"))
            if created:
                new_ids.add(sid)
            else:
                if sid not in new_ids:
                    updated_ids.add(sid)
                if student.display_name != name:
                    problems.append(_problem(line, 'warn', sid,
                        f"Already in the system as '{student.display_name}', file says '{name}' - saved name kept"))

            year = re.sub(r'\D', '', cell(row, 'year'))
            if cell(row, 'year'):
                if year in VALID_YEARS:
                    student.year = year
                else:
                    problems.append(_problem(line, 'warn', sid, f"Year '{cell(row, 'year')}' must be 1-4 - year not saved"))

            email = cell(row, 'email')
            if email:
                if _valid_email(email):
                    student.email = email
                else:
                    problems.append(_problem(line, 'warn', sid, f"Email '{email}' is not valid - email not saved"))
            student.save()
            rows_ok += 1

            semester = cell(row, 'semester') or default_semester
            for part in filter(None, (p.strip() for p in re.split(r'[,;\n]+', cell(row, 'subjects')))):
                code, course_name = _split_subject(part)
                if not code:
                    problems.append(_problem(line, 'skip', sid, f"Subject '{part}' is not a valid code (e.g. ITE497) - not registered"))
                    continue
                if not SEMESTER_RE.match(semester):
                    problems.append(_problem(line, 'skip', sid, f"Semester '{semester}' must look like 2026/1 - {code} not registered"))
                    continue
                if (sid, code, semester) in seen_regs:
                    problems.append(_problem(line, 'warn', sid, f"{code} is listed again for {semester} - counted once"))
                    continue
                seen_regs.add((sid, code, semester))

                course, c_created = Course.objects.get_or_create(code=code, defaults={'name': course_name})
                if c_created:
                    new_courses.add(code)
                    problems.append(_problem(line, 'warn', sid, f"Subject {code} is not in the Subjects list - it will be created"))
                elif course_name and not course.name:
                    course.name = course_name
                    course.save()
                _, e_created = Enrollment.objects.get_or_create(student=student, course=course, semester=semester)
                regs += e_created

        if not commit:
            transaction.set_rollback(True)          # dry run: keep nothing

    return {'new_students': len(new_ids), 'updated': len(updated_ids), 'regs': regs, 'rows_ok': rows_ok,
            'total_rows': len(df), 'new_courses': new_courses, 'problems': problems}


@staff_required
@require_POST
def student_import(request):
    token = request.POST.get('token', '')
    default_semester = request.POST.get('default_semester', '').strip()

    if token:                                                   # second step: answer to "are you sure?"
        if request.POST.get('action') == 'cancel':
            _drop_stash(request, token)
            messages.info(request, "Import cancelled. Nothing was saved.")
            return redirect('letters:student_list')
        f, info = _load_stash(request, token, 'students')
        if f is None:
            messages.error(request, "The pending import expired. Please choose the file again.")
            return redirect('letters:student_list')
        default_semester = info.get('default_semester', '')
        file_name = info['name']
    else:                                                       # first step: new file
        f = request.FILES.get('file')
        if not f:
            messages.error(request, "Choose a CSV or Excel file first.")
            return redirect('letters:student_list')
        if default_semester and not SEMESTER_RE.match(default_semester):
            messages.error(request, "Default semester must look like 2026/1.")
            return redirect('letters:student_list')
        file_name = f.name

    try:
        df = _load_table(f)
    except Exception as e:
        messages.error(request, f"Could not read the file: {e}")
        if token:
            _drop_stash(request, token)
        return redirect('letters:student_list')

    if not token:
        dry = _import_students_table(df, default_semester, commit=False)
        if dry.get('error'):
            messages.error(request, dry['error'])
            return redirect('letters:student_list')
        if dry['problems']:                                     # ask before importing
            token = _stash_upload(request, f, 'students', default_semester=default_semester)
            n_skip = sum(1 for p in dry['problems'] if p['level'] == 'skip')
            return render(request, 'letters/import_confirm.html', {
                'title': 'Check the student file before importing',
                'n_problems': len(dry['problems']),
                'file_name': file_name,
                'token': token,
                'action_url': reverse('letters:student_import'),
                'cancel_url': reverse('letters:student_list'),
                'summary': [
                    ('Rows in file', dry['total_rows']),
                    ('New students', dry['new_students']),
                    ('Already in the system (will be updated)', dry['updated']),
                    ('New registrations', dry['regs']),
                    ('Problems found', len(dry['problems'])),
                ],
                'problems': dry['problems'][:200],
                'more': max(0, len(dry['problems']) - 200),
                'confirm_note': (f"“Import anyway” saves everything that is valid. "
                                 f"{n_skip} item(s) marked “Not imported” are left out; items marked “Check” are saved as described."),
            })

    result = _import_students_table(df, default_semester, commit=True)
    if token:
        _drop_stash(request, token)
    problems = result['problems']
    log_activity(request, 'IMPORT_STUDENTS',
                 f"Imported {result['new_students']} new / {result['updated']} existing students, "
                 f"{result['regs']} registrations, {len(problems)} problem(s) confirmed")
    msg = f"Imported {result['new_students']} new and {result['updated']} existing student(s), {result['regs']} new registration(s)."
    if result['new_courses']:
        msg += f" New subjects created: {', '.join(sorted(result['new_courses']))}."
    messages.success(request, msg)
    if problems:
        shown = "; ".join(f"{p['where'].lower()}: {p['text']}" for p in problems[:10])
        more = f" (+{len(problems) - 10} more)" if len(problems) > 10 else ""
        messages.warning(request, f"{len(problems)} problem(s) were in the file. {shown}{more}")
    return redirect('letters:student_list')


# ----------------------------------------------------------------------
# 6. Data check: compare every request with the student / subject lists
# ----------------------------------------------------------------------
ERROR, WARN = 'error', 'warn'

ISSUE_LABELS = {
    'bad_id': 'Invalid student ID',
    'no_student': 'Student not in list',
    'no_letter_type': 'Letter type empty',
    'bad_letter_type': 'Letter type unknown',
    'no_subject': 'Subject empty',
    'bad_subject': 'Subject unknown',
    'not_registered': 'Not on the subject list yet',
    'two_subjects': 'Two subjects in one semester',
    'name_mismatch': 'Name differs from list',
    'missing_field': 'Required field empty',
    'bad_email': 'Invalid email',
    'duplicate': 'Duplicate request',
}

_NAME_PREFIX_RE = re.compile(r'^(นางสาว|นาง|นาย|น\.ส\.?|mrs\.?|mr\.?|ms\.?|miss|dr\.?)', re.I)


def _name_key(value):
    """Name without title, spaces or punctuation, for comparing two spellings."""
    s = re.sub(r'\s+', '', str(value or '')).lower()
    s = _NAME_PREFIX_RE.sub('', s)
    return re.sub(r'[^a-z0-9฀-๿]', '', s)


def _period_problem(period):
    """None if the period reads as 'D M YYYY - D M YYYY' with end >= start, else a short reason."""
    text = (period or '').strip()
    if not text:
        return None                                   # reported as an empty field instead
    m = re.search(r'\(([^)]*[-\u2013][^)]*)\)', text)       # a range inside brackets, not "(2 เดือน)"
    if not m:
        text = re.sub(r'\([^)]*\)', '', text)
    text = text.replace('วันที่', '')
    parts = re.split(r'\s*[-\u2013\u2014]\s*|\s+ถึง\s+', (m.group(1) if m else text))
    if len(parts) != 2:
        return 'is not a date range such as "1 พ.ย. 2568 - 31 ม.ค. 2569"'
    start, end = _parse_thai_date(parts[0]), _parse_thai_date(parts[1])
    if not start or not end:
        return 'dates could not be read'
    if end[2] is None and start[2] is None:
        return None                                   # no year written at all: not an error
    try:
        end_d = date(end[2] or start[2], end[1], end[0])
        start_year = start[2] or end[2]
        start_d = date(start_year, start[1], start[0])
        if start[2] is None and start_d > end_d:      # "1 พ.ย. - 31 ม.ค. 2569" crosses a year
            start_d = date(start_year - 1, start[1], start[0])
    except ValueError:
        return 'contains a date that does not exist'
    if end_d < start_d:
        return 'ends before it starts'
    return None



# ----------------------------------------------------------------------
# Company names and company changes
# ----------------------------------------------------------------------
_COMPANY_NOISE = ('บริษัท', 'จำกัด', 'มหาชน', 'ประเทศไทย', 'company', 'limited', 'co', 'ltd', 'inc', 'corp', 'public')


def _company_key(name):
    text = str(name or '').lower()
    for word in _COMPANY_NOISE:
        text = text.replace(word, '')
    return re.sub(r'[^a-z0-9฀-๿]', '', text)


def _same_company(a, b):
    """True when two spellings very likely name the same company."""
    ka, kb = _company_key(a), _company_key(b)
    if not ka or not kb:
        return False
    if ka == kb:
        return True
    if min(len(ka), len(kb)) >= 4 and (ka in kb or kb in ka):
        return True
    from difflib import SequenceMatcher
    return SequenceMatcher(None, ka, kb).ratio() >= 0.85


def _period_dates(period):
    """(start, end) as dates, or None when the period cannot be read."""
    text = (period or '').strip()
    m = re.search(r'\(([^)]*[-\u2013][^)]*)\)', text)       # a range inside brackets, not "(2 เดือน)"
    if not m:
        text = re.sub(r'\([^)]*\)', '', text)
    text = text.replace('วันที่', '')
    parts = re.split(r'\s*[-\u2013\u2014]\s*|\s+ถึง\s+', (m.group(1) if m else text))
    if len(parts) != 2:
        return None
    start, end = _parse_thai_date(parts[0]), _parse_thai_date(parts[1])
    if not start or not end or end[2] is None:
        return None
    try:
        end_d = date(end[2], end[1], end[0])
        start_d = date(start[2] or end[2], start[1], start[0])
        if start[2] is None and start_d > end_d:
            start_d = date(start_d.year - 1, start[1], start[0])
    except ValueError:
        return None
    return start_d, end_d


def _unlisted_students(records):
    """Students named in a request file who are not in the student list yet.
    -> {student_id: [records]} (empty while no student list has been loaded)."""
    if not Student.objects.exists():
        return {}
    known = set(Student.objects.values_list('student_id', flat=True))
    out = {}
    for r in records:
        sid = (r.student_id or '').strip()
        if STUDENT_ID_RE.match(sid) and sid not in known:
            out.setdefault(sid, []).append(r)
    return out


def _bring_in_students(request, unlisted, ticked):
    """Add the ticked students (and their subject registration) to the system.
    Returns (records_to_keep_out, number_added)."""
    courses = [(_norm_code(c.code), c) for c in Course.objects.all()]
    added, left_out = 0, []
    for sid, recs in unlisted.items():
        if sid not in ticked:
            left_out.extend(recs)
            continue
        first = recs[0]
        stu, _ = Student.objects.get_or_create(student_id=sid, defaults={
            'display_name': (first.display_name or '').strip() or sid,
            'year': (first.year or '').strip()})
        added += 1
        for r in recs:
            r.data = dict(r.data or {}, _confirmed_not_in_list=True)
            norm = _norm_code(r.course_id)
            course = next((c for code, c in courses if code and code in norm), None) if norm else None
            if course is not None and r.semester:
                Enrollment.objects.get_or_create(student=stu, course=course, semester=r.semester)
    if added:
        log_activity(request, 'ADD_STUDENTS',
                     f"Brought {added} student(s) who were not in the student list into the system "
                     f"(confirmed while importing a request file).")
    return left_out, added


def _check_records(records):
    """-> list of {'record', 'issues': [(level, code, message)], 'worst'} in record order."""
    students = {s.student_id.strip(): s for s in Student.objects.all()}
    enrolled = defaultdict(set)
    for e in Enrollment.objects.all():
        enrolled[e.student_id].add(e.course_id)
    courses = [(_norm_code(c.code), c) for c in Course.objects.all()]
    courses_with_list = set(Enrollment.objects.values_list('course_id', flat=True))   # subjects whose list was imported
    # The comparisons below only make sense once the lists are in use.
    use_students, use_courses = bool(students), bool(courses)
    known_kinds = {slug for slug, _ in _kind_columns()} | set(KIND_TO_TEMPLATE_TYPE) | set(KIND_TO_TEMPLATE_TYPE.values())   # built-in letters are always known
    resolve = _kind_resolver()

    # which subject does each request belong to? (needed for the "one subject per semester" check)
    def subject_of(r):
        norm = _norm_code(r.course_id)
        return next((c for code, c in courses if code and code in norm), None) if norm else None

    subjects_by_semester = defaultdict(set)
    for r in records:
        c = subject_of(r)
        if c is not None and (r.student_id or '').strip() and r.semester:
            subjects_by_semester[((r.student_id or '').strip(), r.semester)].add(c.code)

    # ---- company names and company changes ----
    this_pks = {r.pk for r in records if r.pk}
    known_requests = defaultdict(list)                  # student id -> requests already saved
    known_companies = {}                                # company key -> first spelling seen
    for o in StudentRecord.objects.exclude(pk__in=this_pks).exclude(company=''):
        known_requests[(o.student_id or '').strip()].append(o)
        known_companies.setdefault(_company_key(o.company), o.company.strip())
    seen_in_list = defaultdict(list)                    # student id -> earlier rows of this list

    results = []
    for r in records:
        issues = []
        sid = (r.student_id or '').strip()

        # student
        stu = None
        if not STUDENT_ID_RE.match(sid):
            issues.append((ERROR, 'bad_id', f"Student ID '{sid}' must be 7-10 digits"))
        else:
            stu = students.get(sid)
            if stu is None and use_students and not (r.data or {}).get('_confirmed_not_in_list'):
                issues.append((ERROR, 'no_student', f"Student {sid} is not in the student list"))

        # letter type
        raw_type = (r.letter_type or '').strip()
        if not raw_type:
            issues.append((ERROR, 'no_letter_type', "Letter type is empty (the system would treat it as a Request letter)"))
        elif resolve(raw_type) not in known_kinds:
            issues.append((ERROR, 'bad_letter_type', f"Letter type '{raw_type}' is not recognised"))

        # subject
        subject_text = (r.course_id or '').strip()
        if not subject_text:
            issues.append((ERROR, 'no_subject', "Subject is empty"))
        else:
            norm = _norm_code(subject_text)
            course = next((c for code, c in courses if code and code in norm), None)
            if course is None and use_courses:
                issues.append((ERROR, 'bad_subject', f"Subject '{subject_text}' is not in the Subjects list"))
            elif course is not None:
                # Letters are submitted BEFORE course registration, so this is only a hint.
                # Nothing is assumed from the student ID or study year (retakers and older cohorts are normal).
                if stu is not None and course.id in courses_with_list and course.id not in enrolled[stu.id]:
                    issues.append((WARN, 'not_registered',
                                   f"{stu.student_id} is not on the registration list of {course.code} yet. "
                                   f"This may be fine - letters are requested before registration."))
                taken = subjects_by_semester.get((sid, r.semester), set())
                if len(taken) > 1:
                    issues.append((WARN, 'two_subjects',
                                   f"Requests for {', '.join(sorted(taken))} are in the same semester {r.semester} - "
                                   f"a student can register only one subject per semester"))

        # name
        if stu is not None and r.display_name.strip() and _name_key(stu.display_name) != _name_key(r.display_name):
            issues.append((WARN, 'name_mismatch', f"Name '{r.display_name.strip()}' differs from the list ('{stu.display_name}')"))

        # required fields
        missing = [label for label, value in (
            ('student name', r.display_name), ('company', r.company),
            ('contact person', r.contractor), ('internship position', r.internship_position),
            ('period', r.period)) if not str(value or '').strip()]
        if missing:
            issues.append((ERROR, 'missing_field', "Empty: " + ", ".join(missing)))

        # emails anywhere in the form row
        for key, value in (r.data or {}).items():
            text = str(value or '').strip()
            if text and ('mail' in str(key).lower() or 'อีเมล' in str(key)) and not _valid_email(text):
                label = str(key).split('\n')[0][:40]
                issues.append((WARN, 'bad_email', f"Email '{text}' in '{label}' is not valid"))

        seen_in_list[sid].append(r)

        # repeat submission
        if (r.times or 1) > 1:
            issues.append((WARN, 'duplicate', f"Same request was submitted before (time #{r.times})"))

        worst = ERROR if any(i[0] == ERROR for i in issues) else (WARN if issues else None)
        results.append({'record': r, 'issues': [{'level': l, 'code': c, 'text': t} for l, c, t in issues], 'worst': worst})
    return results


@staff_required
def data_check(request):
    batches = list(UploadedBatch.objects.order_by('-uploaded_at'))
    batch_id = request.GET.get('batch_id') or (str(batches[0].id) if batches else '')
    show = request.GET.get('show', 'issues')              # issues | ok | all

    records = StudentRecord.objects.all()
    if batch_id.isdigit():
        records = records.filter(batch_id=int(batch_id))
    results = _check_records(list(records.order_by('batch_id', 'row_index', 'id')))

    n_error = sum(1 for x in results if x['worst'] == ERROR)
    n_warn = sum(1 for x in results if x['worst'] == WARN)
    n_ok = sum(1 for x in results if x['worst'] is None)
    kinds = Counter(i['code'] for x in results for i in x['issues'])
    kind_summary = [(code, ISSUE_LABELS[code], n) for code, n in kinds.most_common()]

    if show == 'issues':
        results = [x for x in results if x['worst']]
    elif show == 'ok':
        results = [x for x in results if not x['worst']]

    page = Paginator(results, PAGE_SIZE).get_page(request.GET.get('page'))
    params = request.GET.copy()
    params.pop('page', None)
    return render(request, 'letters/data_check.html', {
        'page': page,
        'batches': batches,
        'batch_id': batch_id,
        'show': show,
        'total': n_error + n_warn + n_ok,
        'n_error': n_error,
        'n_warn': n_warn,
        'n_ok': n_ok,
        'kind_summary': kind_summary,
        'querystring': params.urlencode(),
        'has_roster': Student.objects.exists(),
    })
