from __future__ import annotations

import subprocess
import sys
from pathlib import Path


ROOT_DIR = Path(__file__).resolve().parent


def _ensure_deps() -> None:
    try:
        import openpyxl  # noqa: F401

        return
    except Exception:
        pass

    req = ROOT_DIR / "requirements.txt"
    if not req.exists():
        raise RuntimeError("requirements.txt not found; cannot auto-install dependencies.")

    print("Installing dependencies...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", str(req)])


def main() -> int:
    _ensure_deps()
    import menu

    return menu.main()


if __name__ == "__main__":
    raise SystemExit(main())

