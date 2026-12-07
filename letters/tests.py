# -*- coding: utf-8 -*-
from django.test import SimpleTestCase, TestCase

from .docgen import _full_name
from .models import Student
from .names import join_name, split_full_name


class NameHelpersTests(SimpleTestCase):
    def test_two_words(self):
        self.assertEqual(split_full_name("ธนกฤต บุญมี"), ("ธนกฤต", "", "บุญมี", False))

    def test_prefix_is_removed(self):
        self.assertEqual(split_full_name("นายธนกฤต บุญมี")[:3], ("ธนกฤต", "", "บุญมี"))
        self.assertEqual(split_full_name("Mr. John Smith")[:3], ("John", "", "Smith"))

    def test_three_words_flagged_for_check(self):
        self.assertEqual(split_full_name("ธนกฤต ภัทร บุญมี"), ("ธนกฤต", "ภัทร", "บุญมี", True))

    def test_long_name(self):
        first, middle, last, check = split_full_name("Maria Anna Louise  de la Cruz")
        self.assertEqual((first, middle, last, check), ("Maria", "Anna Louise de la", "Cruz", True))

    def test_join_leaves_no_gap_without_middle(self):
        self.assertEqual(join_name("ธนกฤต", None, "บุญมี"), "ธนกฤต บุญมี")
        self.assertEqual(join_name("ธนกฤต", "", "บุญมี"), "ธนกฤต บุญมี")
        self.assertEqual(join_name("ธนกฤต", "ภัทร", "บุญมี"), "ธนกฤต ภัทร บุญมี")

    def test_letter_name_with_and_without_middle(self):
        base = {'คำนำหน้าชื่อ': 'นาย', 'ชื่อ': 'ธนกฤต', 'นามสกุล': 'บุญมี'}
        self.assertEqual(_full_name(base), "นายธนกฤต บุญมี")
        self.assertEqual(_full_name({**base, 'ชื่อกลาง': 'ภัทร'}), "นายธนกฤต ภัทร บุญมี")


class StudentModelTests(TestCase):
    def test_display_name_follows_parts(self):
        s = Student.objects.create(student_id="6787001", first_name="ธนกฤต", last_name="บุญมี")
        self.assertEqual(s.display_name, "ธนกฤต บุญมี")
        self.assertIsNone(s.middle_name)
        s.middle_name = "ภัทร"
        s.save()
        self.assertEqual(s.display_name, "ธนกฤต ภัทร บุญมี")
        s.middle_name = ""
        s.save()
        self.assertIsNone(s.middle_name)
        self.assertEqual(s.display_name, "ธนกฤต บุญมี")


import io
import pandas as pd
from django.contrib.auth.models import User
from django.urls import reverse

from .docgen import generate_for_row
from .status_views import _import_students_table


class ImportAndFormTests(TestCase):
    def test_import_with_separate_columns(self):
        df = pd.DataFrame([
            {'student_id': '6787001', 'ชื่อ': 'ธนกฤต', 'ชื่อกลาง': 'ภัทร', 'นามสกุล': 'บุญมี'},
            {'student_id': '6787002', 'ชื่อ': 'สมหญิง', 'ชื่อกลาง': '', 'นามสกุล': 'ใจดี'},
        ])
        res = _import_students_table(df, '2569/1', commit=True)
        self.assertEqual(res['new_students'], 2)
        a, b = Student.objects.get(student_id='6787001'), Student.objects.get(student_id='6787002')
        self.assertEqual((a.first_name, a.middle_name, a.last_name), ('ธนกฤต', 'ภัทร', 'บุญมี'))
        self.assertEqual((b.first_name, b.middle_name, b.last_name), ('สมหญิง', None, 'ใจดี'))
        self.assertEqual(b.display_name, 'สมหญิง ใจดี')

    def test_import_with_one_name_column_warns_on_three_words(self):
        df = pd.DataFrame([
            {'student_id': '6787003', 'ชื่อ-นามสกุล': 'นายธนกฤต ภัทร บุญมี'},
            {'student_id': '6787004', 'ชื่อ-นามสกุล': 'สมหญิง ใจดี'},
        ])
        res = _import_students_table(df, '2569/1', commit=True)
        self.assertEqual(Student.objects.get(student_id='6787003').middle_name, 'ภัทร')
        warned = [p for p in res['problems'] if 'please check' in p['text']]
        self.assertEqual(len(warned), 1)

    def test_form_saves_parts_and_blank_middle_is_null(self):
        User.objects.create_user('s', password='p', is_staff=True)
        self.client.login(username='s', password='p')
        r = self.client.post(reverse('letters:student_new'), {
            'student_id': '6787005', 'first_name': 'ธนกฤต', 'middle_name': '', 'last_name': 'บุญมี'})
        self.assertEqual(r.status_code, 302)
        s = Student.objects.get(student_id='6787005')
        self.assertIsNone(s.middle_name)
        self.assertEqual(s.display_name, 'ธนกฤต บุญมี')

    def test_letter_has_no_extra_gap(self):
        from docx import Document
        base = {'ประเภทหนังสือที่ขอ': 'confirm', 'คำนำหน้าชื่อ': 'นาย', 'ชื่อ': 'ธนกฤต', 'นามสกุล': 'บุญมี',
                'รหัสนักศึกษา': '6787001'}
        for extra, expected in (({}, 'นายธนกฤต บุญมี'), ({'ชื่อกลาง': 'ภัทร'}, 'นายธนกฤต ภัทร บุญมี')):
            buf, _name = generate_for_row({**base, **extra}, ref_no='001', kind_override='confirm', force_builtin=True)
            text = '\n'.join(p.text for p in Document(buf).paragraphs)
            tables = ' '.join(c.text for t in Document(buf).tables for row in t.rows for c in row.cells)
            self.assertIn(expected, text + tables)
            self.assertNotIn('  ', expected)


from .models import Course, Enrollment


class NextYearAndEnrollmentPageTests(TestCase):
    def test_same_student_new_year_new_subject(self):
        Course.objects.create(code='ITE497', name='Internship')
        Course.objects.create(code='ITE498', name='Cooperative')
        df1 = pd.DataFrame([{'student_id': '6787001', 'name': 'ธนกฤต บุญมี', 'year': '3', 'subjects': 'ITE497', 'semester': '2569/1'}])
        df2 = pd.DataFrame([{'student_id': '6787001', 'name': 'ธนกฤต บุญมี', 'year': '4', 'subjects': 'ITE498', 'semester': '2570/1'}])
        _import_students_table(df1, '', commit=True)
        res = _import_students_table(df2, '', commit=True)
        self.assertEqual(Student.objects.count(), 1)
        self.assertEqual(res['updated'], 1)
        self.assertEqual(Enrollment.objects.filter(student__student_id='6787001').count(), 2)
        self.assertEqual(Student.objects.get().year, '4')

    def test_second_subject_in_same_semester_is_skipped(self):
        Course.objects.create(code='ITE497', name='A'); Course.objects.create(code='ITE498', name='B')
        _import_students_table(pd.DataFrame([{'student_id': '6787001', 'name': 'ก ข', 'year': '4', 'subjects': 'ITE497', 'semester': '2569/1'}]), '', True)
        res = _import_students_table(pd.DataFrame([{'student_id': '6787001', 'name': 'ก ข', 'year': '4', 'subjects': 'ITE498', 'semester': '2569/1'}]), '', True)
        self.assertEqual(Enrollment.objects.count(), 1)
        self.assertTrue(any('one subject per semester' in p['text'] for p in res['problems']))

    def test_enrollment_page_filters(self):
        User.objects.create_user('s', password='p', is_staff=True); self.client.login(username='s', password='p')
        c = Course.objects.create(code='ITE497', name='A')
        for i, sem in enumerate(('2569/1', '2570/1')):
            st = Student.objects.create(student_id=f'678700{i}', first_name='ก', last_name='ข', year='4')
            Enrollment.objects.create(student=st, course=c, semester=sem)
        r = self.client.get(reverse('letters:enrollment_list'))
        self.assertEqual(r.context['total'], 2)
        r = self.client.get(reverse('letters:enrollment_list'), {'semester': '2570/1'})
        self.assertEqual(r.context['total'], 1)
