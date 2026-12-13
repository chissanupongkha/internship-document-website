#!/bin/sh
set -e

# Create required media directories on local disk (mount a volume at MEDIA_ROOT to keep them)
MEDIA_DIR="${MEDIA_ROOT:-/app/media}"
mkdir -p "$MEDIA_DIR/signed_docs"
mkdir -p "$MEDIA_DIR/generated_letters"
mkdir -p "$MEDIA_DIR/letter_templates" "$MEDIA_DIR/logos"

# Run database migrations
python manage.py migrate --noinput
python manage.py collectstatic --noinput

# Create the first admin from DJANGO_SUPERUSER_* variables (Django reads them itself).
# "|| true" keeps the container starting when the admin already exists.
if [ "$DJANGO_SUPERUSER_USERNAME" ]; then
    python manage.py createsuperuser --noinput || true
fi

exec "$@"