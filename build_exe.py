"""Build and smoke-test the GUI with the same interpreter as the project."""

from pathlib import Path
import subprocess
import sys
from zipfile import ZipFile

from fines.art import app_icon
from fines.checker import load_references


ROOT = Path(__file__).resolve().parent


def package_portable(exe):
    """Ship only the standalone executable, never a developer environment or user data."""
    target = exe.with_name("Fines-Windows.zip")
    temporary = target.with_suffix(".zip.tmp")
    with ZipFile(temporary, "w") as archive:
        archive.write(exe, "Fines.exe")
    with ZipFile(temporary) as archive:
        if archive.testzip() is not None:
            raise RuntimeError("Не удалось проверить архив Fines-Windows.zip.")
    temporary.replace(target)


def main():
    templates = ROOT / "templates.json"
    load_references(templates)
    work = ROOT / "build"
    work.mkdir(exist_ok=True)
    icon = work / "Fines.ico"
    app_icon(256).save(icon, format="ICO", sizes=[(n, n) for n in (16, 24, 32, 48, 64, 128, 256)])
    subprocess.run([
        sys.executable, "-m", "PyInstaller", "--noconfirm", "--onefile", "--windowed",
        "--noupx", "--name", "Fines", "--icon", str(icon), "--specpath", str(work),
        "--workpath", str(work / "pyinstaller"), "--distpath", str(ROOT / "dist"),
        "--add-data", f"{templates}:.", "--hidden-import", "olefile", str(ROOT / "desktop.py"),
    ], cwd=ROOT, check=True)
    exe = ROOT / "dist" / "Fines.exe"
    subprocess.run([str(exe), "--self-test"], cwd=work, check=True, timeout=90)
    package_portable(exe)


if __name__ == "__main__":
    main()
