FROM python:3.11-slim

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1

WORKDIR /app

COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

ENV HEADLESS=true \
    TRANSLATE_HOST=0.0.0.0 \
    TRANSLATE_PORT=5001 \
    WEB_HOST=0.0.0.0 \
    WEB_PORT=8000

EXPOSE 8000 5001

CMD ["python", "app.py"]
