from django.db import migrations


def clear_running_numbers(apps, schema_editor):
    """The old system gave every request a running number (001, 002, ...). Letters no longer use it:
    staff type the อว number themselves. Numbers that are only digits are the automatic ones, so they are cleared;
    anything staff typed (for example 'อว 78.363/123') stays."""
    for name in ('StudentRecord', 'GeneratedDocument'):
        model = apps.get_model('letters', name)
        for obj in model.objects.exclude(ref_no='').only('id', 'ref_no'):
            if obj.ref_no.strip().isdigit():
                model.objects.filter(pk=obj.pk).update(ref_no='')


class Migration(migrations.Migration):
    dependencies = [('letters', '0029_student_name_parts')]
    operations = [migrations.RunPython(clear_running_numbers, migrations.RunPython.noop)]
