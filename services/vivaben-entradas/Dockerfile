FROM python:3.11-slim

WORKDIR /app
RUN pip install --no-cache-dir --default-timeout=120 --retries 10 fastapi==0.115.6 uvicorn==0.34.0 lxml==5.3.0 pypdf==5.1.0 openpyxl==3.1.5 requests==2.32.3 pillow==11.0.0

COPY app.py /app/app.py
EXPOSE 3007
CMD ["uvicorn", "app:app", "--host", "0.0.0.0", "--port", "3007"]
