"""Windows Sağ Tık Menüsü için penceresiz (pythonw) başlatıcı."""

from __future__ import annotations

import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from uyap_converter.cli import main

if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
