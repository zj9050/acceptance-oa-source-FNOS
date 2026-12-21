# 离线部署：基础镜像已内置 Flask 3.0.3 / openpyxl 3.1.5（由既有 acceptance-oa 镜像打标签而来）
FROM perf-oa-base:1.0

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    DATA_DIR=/app/data

WORKDIR /app

COPY main.py ./
COPY pdf_report.py ./
COPY vendor ./vendor
COPY templates ./templates
COPY fonts ./fonts
COPY tls-ca ./tls-ca
COPY data/records.json ./seed/records.json

RUN mkdir -p /app/data

EXPOSE 8080

CMD ["python", "main.py"]
