FROM python:3.11-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY web_advokat.py .
COPY qonunlar.db .
COPY api_kalitlar.txt .
CMD ["sh", "-c", "uvicorn web_advokat:app --host 0.0.0.0 --port ${PORT:-8000}"]
