FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PPT_WEEKLY_TEMPLATE_PATH=/service/templates/TEMPLATE_FE_Weekly_Performance_Report.pptx \
    PPT_MONTHLY_TEMPLATE_PATH=/service/templates/TEMPLATE_FE_Monthly_Performance_Report.pptx \
    PPT_TEMP_DIRECTORY=/tmp/msco-fe-ppt-api

WORKDIR /service

COPY requirements.txt ./requirements.txt
RUN pip install --no-cache-dir -r requirements.txt

COPY app ./app
COPY templates ./templates

RUN useradd --create-home --uid 10001 appuser \
    && mkdir -p /tmp/msco-fe-ppt-api \
    && chown -R appuser:appuser /service /tmp/msco-fe-ppt-api

USER appuser

EXPOSE 8000

CMD ["uvicorn", "app.main:app", "--host", "0.0.0.0", "--port", "8000", "--proxy-headers"]
