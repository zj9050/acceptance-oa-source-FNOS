# 离线部署：基于已发布的上一版镜像（内置 Flask 3.0.3 / openpyxl 3.1.5 / vendor 与字体），覆盖源码后重新打包
FROM ghcr.io/zj9050/performance-oa:2.0.24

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
