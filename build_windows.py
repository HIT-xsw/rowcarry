"""Build the portable Windows desktop program in dist/ from a clean venv."""
from pathlib import Path
import subprocess
import sys

BASE = Path(__file__).resolve().parent


def build():
    if sys.platform != "win32":
        raise SystemExit("Please build on Windows.")
    command = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--onefile",
               "--windowed", "--noupx", "--log-level", "WARN",
               "--name", "RowCarry", "--icon", str(BASE / "app.ico")]
    # Avoid pulling unrelated optional components from a development environment.
    for module in ("numpy", "pandas", "pytest", "setuptools", "IPython", "matplotlib",
                   "scipy", "cryptography", "lxml", "pydoc", "unittest.mock", 'PIL', 'pypdf', 'pypdfium2', 'reportlab'):
        command.extend(["--exclude-module", module])
    
    command.extend(["--add-data", "THIRD_PARTY.txt;.", "desktop.py"])
    subprocess.run(command, cwd=BASE, check=True)


if __name__ == "__main__":
    build()
