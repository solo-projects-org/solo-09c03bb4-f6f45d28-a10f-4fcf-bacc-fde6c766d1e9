FROM python:3.11-slim

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    PORT=8000

WORKDIR /app

# 先装依赖，利用层缓存
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# 拷贝应用代码（vendor/ 与 .git 由 .dockerignore 排除，容器内用 site-packages）
COPY app ./app
COPY wsgi.py ./wsgi.py

# 上传文件与 CSV 报告的持久化目录
RUN mkdir -p /app/instance/uploads /app/instance/reports
VOLUME ["/app/instance"]

EXPOSE 8000

# 单 worker + 线程并发：openpyxl 为 CPU 密集，多 worker 可按副本水平扩展
CMD ["gunicorn", "--bind", "0.0.0.0:8000", "--workers", "2", "--threads", "2", "--timeout", "300", "--max-requests", "50", "--max-requests-jitter", "10", "wsgi:app"]
