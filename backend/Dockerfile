FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    MALLOC_ARENA_MAX=2 \
    HOME=/tmp

# LibreOffice Writer is required for DOCX-to-PDF conversion on Render. KhmerOS
# supplies the exact school-template fonts, with Noto as general fallback.
RUN apt-get update \
    && apt-get install -y --no-install-recommends libreoffice-writer libreoffice-calc fontconfig fonts-khmeros fonts-noto-core qpdf \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .
RUN python manage.py collectstatic --noinput

RUN useradd --create-home --uid 10001 gradebook \
    && mkdir -p /app/runtime/jobs \
    && chown -R gradebook:gradebook /app
USER gradebook

CMD ["python", "run_services.py"]
