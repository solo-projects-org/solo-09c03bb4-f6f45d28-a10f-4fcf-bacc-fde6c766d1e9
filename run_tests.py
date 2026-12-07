"""隔离模式测试入口：python3 -I run_tests.py [pytest 参数...]"""

import os
import sys

_ROOT = os.path.dirname(os.path.abspath(__file__))
for path in (os.path.join(_ROOT, "vendor"), _ROOT):
    if os.path.isdir(path) and path not in sys.path:
        sys.path.insert(0, path)

import pytest  # noqa: E402

if __name__ == "__main__":
    raise SystemExit(pytest.main(["-q", *sys.argv[1:]]))
