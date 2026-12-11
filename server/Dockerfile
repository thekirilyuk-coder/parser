FROM python:3.12-slim

# Библиотеки, нужные для работы с изображениями внутри PDF
RUN apt-get update && apt-get install -y --no-install-recommends libgl1 libglib2.0-0 \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY app.py fixes.py exact.py structured.py ooxml_order.py templates_engine.py ./
COPY templates ./templates
COPY fonts ./fonts

# Запуск не от администратора
RUN useradd --create-home --uid 10001 appuser
USER appuser
ENV TMPDIR=/tmp PYTHONDONTWRITEBYTECODE=1 HOME=/tmp

EXPOSE 8000
HEALTHCHECK CMD python -c "import urllib.request;urllib.request.urlopen('http://localhost:8000/health')" || exit 1

CMD ["uvicorn", "app:app", "--host", "0.0.0.0", "--port", "8000", "--workers", "2"]
