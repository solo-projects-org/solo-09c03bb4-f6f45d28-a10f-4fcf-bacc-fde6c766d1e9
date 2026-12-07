"""pytest 公共路径：项目内 vendor（若存在）与项目根加入 sys.path。"""

import os
import sys

_ROOT = os.path.dirname(os.path.abspath(__file__))
_VENDOR = os.path.join(_ROOT, "vendor")
if os.path.isdir(_VENDOR) and _VENDOR not in sys.path:
    sys.path.insert(0, _VENDOR)
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)
