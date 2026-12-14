"""Create an offline Linux bundle from an explicit allowlist."""

from pathlib import Path
import tarfile

from fines.checker import load_references
from server.install import MODULES

ROOT = Path(__file__).resolve().parent
FILES = (
    "templates.json",
    *(f"fines/{name}.py" for name in MODULES),
    "server/install.py", "server/config.example.toml", "server/README.md",
    "server/fines-automation.service", "server/fines-automation.timer",
)


def build(root=ROOT):
    load_references(root / "templates.json")
    target = root / "dist/Fines-Server.tar.gz"
    target.parent.mkdir(exist_ok=True)
    tmp = target.with_suffix(".tmp")
    with tarfile.open(tmp, "w:gz") as archive:
        for name in FILES:
            source = root / name
            if not source.is_file() or source.is_symlink():
                raise ValueError(f"Требуется обычный файл {name}")
            archive.add(source, arcname="Fines-Server/" + name, recursive=False)
    with tarfile.open(tmp, "r:gz") as archive:
        if archive.getnames() != ["Fines-Server/" + name for name in FILES]:
            raise ValueError("Некорректный состав архива")
        for name in FILES:
            with archive.extractfile("Fines-Server/" + name) as file:
                if file.read() != (root / name).read_bytes():
                    raise ValueError(f"Ошибка упаковки {name}")
    tmp.replace(target)
    return target


if __name__ == "__main__":
    print(build())
