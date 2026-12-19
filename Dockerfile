FROM python:3.12-slim

WORKDIR /app

COPY epd_service/requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY epd_service ./epd_service
COPY excel_to_xml.html form.html intake.html client.html directory.html feedback.js version.js theme.css ./

EXPOSE 8000

CMD ["uvicorn", "epd_service.api.main:app", "--host", "0.0.0.0", "--port", "8000", "--proxy-headers", "--forwarded-allow-ips", "*"]
