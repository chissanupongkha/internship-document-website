from django.db import migrations, models

OLD_NAME = "(ดร.พัฒนศักดิ์ มงคลวัฒน์)"
OLD_TITLE = "คณบดีคณะเทคโนโลยีสารสนเทศและการสื่อสาร"
NEW_NAME = "(ผศ. ดร. วรรณรัช สันติอมรทัต)"
NEW_TITLE = "คณบดี"


def forwards(apps, schema_editor):
    S = apps.get_model('letters', 'LetterSettings')
    S.objects.filter(dean_name=OLD_NAME).update(dean_name=NEW_NAME)
    S.objects.filter(dean_title=OLD_TITLE).update(dean_title=NEW_TITLE)


class Migration(migrations.Migration):
    dependencies = [('letters', '0030_clear_running_numbers')]
    operations = [
        migrations.AlterField('lettersettings', 'dean_name',
                              models.CharField(default=NEW_NAME, max_length=150)),
        migrations.AlterField('lettersettings', 'dean_title',
                              models.CharField(default=NEW_TITLE, max_length=200)),
        migrations.RunPython(forwards, migrations.RunPython.noop),
    ]
