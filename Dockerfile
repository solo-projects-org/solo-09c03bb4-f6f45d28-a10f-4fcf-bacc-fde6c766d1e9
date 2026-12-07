FROM python:3.11-slim

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    PORT=8000

WORKDIR /app

# 先装依赖，利用层缓存
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# 拷贝应用代码（.git / vendor / tests / *.md 由 .dockerignore 排除）
COPY app ./app
COPY wsgi.py ./wsgi.py
COPY cli_recalc.py ./cli_recalc.py
COPY tools ./tools

# 上传任务、SQL 脚本、SQLite 库与 CSV 产物的持久化目录
RUN mkdir -p /app/instance/jobs
VOLUME ["/app/instance"]

EXPOSE 8000

# 单服务 + 线程并发：openpyxl 解析与 SQLite 执行均为 CPU/IO 混合，
# 每个任务使用独立 job 目录与 facts.db，可按副本水平扩展。
CMD ["gunicorn", "--bind", "0.0.0.0:8000", "--workers", "2", "--threads", "2", "--timeout", "300", "--max-requests", "50", "--max-requests-jitter", "10", "wsgi:app"]
