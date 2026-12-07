"""Gunicorn/Flask 入口：python wsgi.py 可本地直接启动。"""

import os
import sys

_PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
_VENDOR = os.path.join(_PROJECT_ROOT, "vendor")
if os.path.isdir(_VENDOR):
    sys.path.insert(0, _VENDOR)
sys.path.insert(0, _PROJECT_ROOT)

from app.web import create_app  # noqa: E402

app = create_app()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "8000")))
