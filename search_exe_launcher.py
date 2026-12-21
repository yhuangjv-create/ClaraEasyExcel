"""打包入口：python -m PyInstaller ... search_exe_launcher.py。"""

from __future__ import annotations

from mkr.search_exe import main

if __name__ == "__main__":
    raise SystemExit(main())
