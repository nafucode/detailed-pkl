FROM python:3.12-slim

# Bundle DejaVu fonts so that ReportLab always has a Unicode-capable family.
RUN apt-get update \
    && apt-get install --no-install-recommends -y \
        fonts-dejavu-core \
        fonts-dejavu-extra \
        libjpeg62-turbo \
        libfreetype6 \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt

COPY app ./app
COPY tests ./tests

# The uploads directory is used for transient files only; nothing persistent.
RUN mkdir -p /app/uploads

ENV PYTHONPATH=/app \
    PYTHONUNBUFFERED=1

EXPOSE 8000

CMD ["uvicorn", "app.main:app", "--host", "0.0.0.0", "--port", "8000"]
