"""Windows entry point. The one-file bundle is read-only, user data is external."""

import argparse
import os
from pathlib import Path
import sys
from tempfile import TemporaryDirectory

from fines import settings
from fines.checker import load_references


def default_config(executable, local):
    folder = executable.resolve().parent
    if (folder / "config.toml").is_file():
        return folder / "config.toml"
    # Reuse the original project for builds launched from its dist directory.
    project = folder.parent if folder.name.casefold() == "dist" else folder
    if (project / "Fines_GUI.cmd").is_file() and (project / "fines").is_dir():
        return project / "config.toml"
    return local / "FinesAutomation" / "config.toml"


def self_test():
    import olefile
    import tkinter as tk
    from fines import gui

    with TemporaryDirectory() as tmp:
        path = Path(tmp) / "config.toml"
        load_references(settings.template_path(path, {}))
        root = tk.Tk()
        root.withdraw()
        try:
            window = gui.Window(root, path)
            for page in ("settings", "files", "mail"):
                window.show_page(page)
                root.update_idletasks()
        finally:
            root.destroy()


def main():
    from fines import gui

    parser = argparse.ArgumentParser()
    parser.add_argument("--config", type=Path)
    parser.add_argument("--self-test", action="store_true")
    args = parser.parse_args()
    if args.self_test:
        return self_test()
    local = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local"))
    exe = Path(sys.executable) if getattr(sys, "frozen", False) else Path(__file__)
    path = args.config.resolve() if args.config else default_config(exe, local)
    gui.launch(path)


if __name__ == "__main__":
    main()
