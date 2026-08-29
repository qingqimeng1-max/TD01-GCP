"""CRA 监查问题打印工具 - 程序入口。

直接 python app.py 启动。
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "vendor"))

from ui import main

if __name__ == "__main__":
    main()
