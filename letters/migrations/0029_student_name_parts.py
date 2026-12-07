from django.db import migrations, models


def split_existing_names(apps, schema_editor):
    """Fill first/middle/last from the old single name; the old text is kept in display_name."""
    from letters.names import split_full_name
    Student = apps.get_model('letters', 'Student')
    for s in Student.objects.all():
        first, middle, last, _ = split_full_name(s.display_name)
        s.first_name, s.middle_name, s.last_name = first, middle or None, last
        s.save(update_fields=['first_name', 'middle_name', 'last_name'])


class Migration(migrations.Migration):
    dependencies = [
        ("letters", "0028_letterhead_layout"),
    ]

    operations = [
        migrations.AddField(model_name='student', name='first_name',
                            field=models.CharField(blank=True, default='', max_length=100)),
        migrations.AddField(model_name='student', name='middle_name',
                            field=models.CharField(blank=True, max_length=100, null=True)),
        migrations.AddField(model_name='student', name='last_name',
                            field=models.CharField(blank=True, default='', max_length=100)),
        migrations.RunPython(split_existing_names, migrations.RunPython.noop),
    ]
