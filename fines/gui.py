"""Desktop controls for the existing file checks and mail worker."""

from copy import deepcopy
from dataclasses import replace
import json
import logging
import os
from pathlib import Path
from queue import Empty, Queue
import sqlite3
from tempfile import NamedTemporaryFile
from threading import Event, Thread
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import tomllib

from . import settings, state
from .checker import load_references
from .local import MAIL_FILETYPE, document_report, mail_report
from .mail import cycle

PROJECT = Path(__file__).resolve().parent.parent
BG = "#eef2f7"
INK = "#182a43"
MUTED = "#4d6077"
BLUE = "#164cc6"

IMAP = (
    ("host", "Сервер", ""), ("port", "Порт", 993), ("tls", "Защита", "ssl"),
    ("username", "Логин", ""), ("folder", "Папка", "Штрафы"), ("password", "Пароль", ""),
)
SMTP = (
    ("host", "Сервер", ""), ("port", "Порт", 465), ("tls", "Защита", "ssl"),
    ("username", "Логин", ""), ("password", "Пароль", ""),
    ("sender", "Отправитель", ""), ("recipient", "Получатель", ""),
    ("ca_file", "Доверенный CA", ""),
)


def read_config(path):
    if not path.exists():
        return {}
    with path.open("rb") as file:
        data = tomllib.load(file)
    for name in ("imap", "smtp", "service"):
        settings.section(data, name)
    return data


def write_config(path, data):
    lines = []
    for name, values in data.items():
        if not isinstance(values, dict) or any(type(val) not in (str, int, bool, float) for val in values.values()):
            raise ValueError("Этот файл настроек содержит параметры, которые нужно редактировать вручную.")
        lines.append(f"[{json.dumps(name, ensure_ascii=False)}]")
        lines.extend(f"{json.dumps(key, ensure_ascii=False)} = {json.dumps(val, ensure_ascii=False)}"
                     for key, val in values.items())
        lines.append("")
    temporary = None
    try:
        with NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent, delete=False) as file:
            temporary = Path(file.name)
            file.write("\n".join(lines))
        temporary.replace(path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def field_shortcut(event):
    # Tk's default Ctrl+V binding depends on the layout. Windows VK codes do not.
    if event.state & (0x0008 | 0x20000):  # Leave AltGr combinations to the keyboard.
        return
    key = event.keysym.casefold()
    if os.name == "nt":
        key = {ord("V"): "v", ord("A"): "a"}.get(event.keycode, key)
    if key in ("v", "cyrillic_em", "м"):
        event.widget.event_generate("<<Paste>>")
    elif key in ("a", "cyrillic_ef", "ф"):
        event.widget.event_generate("<<SelectAll>>")
    else:
        return
    return "break"  # Do not also run the class binding for the same keystroke.


def enable_field_editing(entry):
    menu = tk.Menu(entry, tearoff=False)
    menu.add_command(label="Вставить", accelerator="Ctrl+V", command=lambda: entry.event_generate("<<Paste>>"))
    menu.add_command(label="Выделить всё", accelerator="Ctrl+A", command=lambda: entry.event_generate("<<SelectAll>>"))

    def popup(event):
        entry.focus_set()
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    entry.bind("<Control-KeyPress>", field_shortcut)
    entry.bind("<Button-3>", popup)


class JournalHandler(logging.Handler):
    def __init__(self, events):
        super().__init__(logging.INFO)
        self.events = events
        self.setFormatter(logging.Formatter("%(asctime)s   %(message)s", "%H:%M:%S"))

    def emit(self, record):
        self.events.put(("log", self.format(record)))


class Window:
    def __init__(self, root, config_path):
        self.root = root
        self.config_path = config_path
        self.saved = read_config(config_path)
        self.values = {}
        self.events = Queue()
        self.stop_requested = Event()
        self.running = False
        self.closing = False

        root.title("Проверка штрафов")
        root.geometry("960x740")
        root.minsize(710, 655)
        root.configure(background=BG)
        root.protocol("WM_DELETE_WINDOW", self.close)
        self.build_ui()
        self.root.after(100, self.drain_events)

    def build_ui(self):
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure(".", font=("Segoe UI", 10), foreground=INK)
        style.configure("TFrame", background=BG)
        style.configure("TLabel", background=BG)
        style.configure("Muted.TLabel", foreground=MUTED)
        style.configure("Title.TLabel", font=("Segoe UI", 24, "bold"))
        style.configure("Section.TLabel", font=("Segoe UI", 13, "bold"))
        style.configure("TLabelframe", background=BG, bordercolor="#c8d3e0", padding=12)
        style.configure("TLabelframe.Label", background=BG, foreground=INK, font=("Segoe UI", 11, "bold"))
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", padding=(18, 7))
        style.configure("Accent.TButton", background=BLUE, foreground="white", padding=(12, 6))
        style.map("Accent.TButton", background=[("disabled", "#5e6e86"), ("active", "#113d9e")],
                  foreground=[("disabled", "#f3f5f7")])
        style.configure("TButton", padding=(10, 6))
        style.configure("TEntry", padding=(5, 3))
        style.configure("TCombobox", padding=(5, 3))

        outer = ttk.Frame(self.root, padding=(22, 14))
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text="Проверка штрафов", style="Title.TLabel").pack(anchor="w")
        ttk.Label(outer, text="Опрос почты и сверка документов с эталонами", style="Muted.TLabel").pack(
            anchor="w", pady=(1, 12)
        )
        tabs = ttk.Notebook(outer)
        tabs.pack(fill="both", expand=True)
        mail_tab = ttk.Frame(tabs, padding=(3, 9))
        files_tab = ttk.Frame(tabs, padding=(3, 10))
        tabs.add(mail_tab, text="Почта")
        tabs.add(files_tab, text="Проверка файла")
        self.build_mail(mail_tab)
        self.build_files(files_tab)

    def build_mail(self, panel):
        form = ttk.Frame(panel)
        form.pack(fill="x")
        form.columnconfigure((0, 1), weight=1, uniform="connection")
        self.connection_fields(form, 0, "Входящие · IMAP", "imap", IMAP)
        self.connection_fields(form, 1, "Исходящие · SMTP", "smtp", SMTP)
        options = ttk.Frame(panel)
        options.pack(fill="x", pady=(8, 6))
        ttk.Label(options, text="Опрос каждые, сек.").pack(side="left")
        saved_service = settings.section(self.saved, "service")
        self.interval = tk.StringVar(value=saved_service.get("poll_seconds", 60))
        interval = ttk.Entry(options, textvariable=self.interval, width=7)
        enable_field_editing(interval)
        interval.pack(side="left", padx=(8, 12))
        ttk.Button(options, text="Сохранить настройки", command=self.save).pack(side="right")

        actions = ttk.Frame(panel)
        actions.pack(fill="x")
        self.start_button = ttk.Button(actions, text="Запустить опрос", style="Accent.TButton",
                                       command=lambda: self.start(once=False))
        self.start_button.pack(side="left")
        self.once_button = ttk.Button(actions, text="Один цикл", command=lambda: self.start(once=True))
        self.once_button.pack(side="left", padx=8)
        self.stop_button = ttk.Button(actions, text="Остановить", command=self.stop, state="disabled")
        self.stop_button.pack(side="left")
        self.status = tk.StringVar(value="Опрос остановлен")
        ttk.Label(actions, textvariable=self.status, style="Muted.TLabel").pack(side="right")
        scope = ttk.Frame(panel)
        scope.pack(fill="x", pady=(4, 8))
        self.recheck_all = tk.BooleanVar(value=False)
        self.recheck_box = ttk.Checkbutton(scope, text="Перепроверить всю папку один раз",
                                           variable=self.recheck_all)
        self.recheck_box.pack(side="left")
        ttk.Label(scope, text="Без галочки — только новые письма.", style="Muted.TLabel").pack(side="left", padx=12)
        ttk.Label(panel, text="Журнал", style="Section.TLabel").pack(anchor="w")
        self.journal = self.text_area(panel, height=4)

    def connection_fields(self, parent, column, title, key, specification):
        group = ttk.LabelFrame(parent, text=title)
        group.grid(row=0, column=column, sticky="nsew", padx=(0, 8) if column == 0 else (8, 0))
        group.columnconfigure(1, weight=1)
        data = settings.section(self.saved, key)
        ports = settings.IMAP_PORTS if key == "imap" else settings.SMTP_PORTS
        for row, (name, label, default) in enumerate(specification):
            ttk.Label(group, text=label).grid(row=row, column=0, sticky="w", padx=(0, 10), pady=2)
            if name == "port":
                default = ports.get(data.get("tls"), default)
            variable = tk.StringVar(value="" if name == "password" else data.get(name, default))
            self.values[key, name] = variable
            if name == "tls":
                entry = ttk.Combobox(group, values=("ssl", "starttls"), textvariable=variable, state="readonly")
                entry.bind("<<ComboboxSelected>>", lambda _event: self.tls_port_changed(key, ports))
            elif name == "folder":
                entry = ttk.Combobox(group, values=("Штрафы", "INBOX/Штрафы", "INBOX.Штрафы"), textvariable=variable)
            else:
                entry = ttk.Entry(group, textvariable=variable, show="*" if name == "password" else "")
            if name != "tls":
                enable_field_editing(entry)
            entry.grid(row=row, column=1, columnspan=1 if name == "ca_file" else 2, sticky="ew", pady=2)
            if name == "ca_file":
                ttk.Button(group, text="Файл…", command=self.choose_smtp_ca).grid(
                    row=row, column=2, padx=(5, 0), sticky="e"
                )

    def choose_smtp_ca(self):
        path = filedialog.askopenfilename(
            parent=self.root, title="Выберите доверенный сертификат SMTP в формате PEM",
            filetypes=[("Сертификаты PEM", ("*.pem", "*.crt")), ("Все файлы", "*")],
        )
        if path:
            self.values["smtp", "ca_file"].set(path)

    def tls_port_changed(self, key, ports):
        port = self.values[key, "port"]
        if not port.get() or port.get() in {str(value) for value in ports.values()}:
            port.set(ports[self.values[key, "tls"].get()])

    def build_files(self, panel):
        ttk.Label(panel, text="Локальная сверка", style="Section.TLabel").pack(anchor="w")
        ttk.Label(panel, text="Выберите документ Word или сохранённое письмо с вложением.",
                  style="Muted.TLabel").pack(anchor="w", pady=(2, 12))
        buttons = ttk.Frame(panel)
        buttons.pack(fill="x", pady=(0, 10))
        ttk.Button(buttons, text="Выбрать DOCX", style="Accent.TButton",
                   command=lambda: self.check_file(is_mail=False)).pack(side="left")
        ttk.Button(buttons, text="Выбрать EML или MSG", command=lambda: self.check_file(is_mail=True)).pack(
            side="left", padx=8
        )
        self.file_status = tk.StringVar(value="Файл не выбран")
        ttk.Label(panel, textvariable=self.file_status, wraplength=650,
                  style="Muted.TLabel").pack(anchor="w", pady=(0, 6))
        self.report = self.text_area(panel, height=10)

    @staticmethod
    def text_area(parent, height):
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True, pady=(2, 0))
        text = tk.Text(frame, height=height, wrap="word", bg="white", fg=INK, padx=12, pady=8,
                       font=("Segoe UI", 10), relief="flat", borderwidth=0, state="disabled")
        scroll = ttk.Scrollbar(frame, command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        text.pack(side="left", fill="both", expand=True)
        return text

    @staticmethod
    def write_text(widget, content, *, append=False):
        widget.configure(state="normal")
        if not append:
            widget.delete("1.0", "end")
        widget.insert("end", content)
        if append:
            lines = int(widget.index("end-1c").split(".")[0])
            if lines > 1000:
                widget.delete("1.0", f"{lines - 999}.0")
            widget.see("end")
        widget.configure(state="disabled")

    def current_settings(self, *, require_passwords):
        data = deepcopy(self.saved)
        for section_name, fields in (("imap", IMAP), ("smtp", SMTP)):
            section = data.setdefault(section_name, {})
            for name, _, _ in fields:
                if name == "password":
                    continue
                val = self.values[section_name, name].get().strip()
                if name == "port":
                    if not val.isascii() or not val.isdecimal():
                        raise ValueError(f"Укажите числовой порт {section_name.upper()}.")
                    val = int(val)
                section[name] = val
        interval = self.interval.get().strip()
        if not interval.isascii() or not interval.isdecimal():
            raise ValueError("Укажите интервал опроса в секундах.")
        data.setdefault("service", {})["poll_seconds"] = int(interval)
        config = settings.from_mapping(self.config_path, data, os.environ, require_passwords=False)
        imap_password = self.values["imap", "password"].get() or config.imap.password
        smtp_password = self.values["smtp", "password"].get() or config.smtp.password
        if require_passwords and not imap_password:
            raise ValueError("Введите пароль IMAP.")
        if require_passwords and config.smtp.username and not smtp_password:
            raise ValueError("Введите пароль SMTP или оставьте логин пустым для доверенного реле.")
        return data, replace(config, imap=replace(config.imap, password=imap_password),
                             smtp=replace(config.smtp, password=smtp_password))

    def save(self):
        try:
            data, _ = self.current_settings(require_passwords=False)
            if read_config(self.config_path) != self.saved:
                raise ValueError("Файл конфигурации изменился. Откройте окно заново перед сохранением.")
            write_config(self.config_path, data)
        except (OSError, ValueError) as exc:
            messagebox.showerror("Настройки", str(exc), parent=self.root)
            return
        self.saved = data
        self.write_text(self.journal, "Настройки сохранены. Пароли остаются в текущем окне.\n", append=True)

    def check_file(self, *, is_mail):
        filetype = MAIL_FILETYPE if is_mail else ("Документы Word", "*.docx")
        selected = filedialog.askopenfilename(
            parent=self.root, title="Выберите файл для сверки", filetypes=[filetype]
        )
        if not selected:
            return
        path = Path(selected)
        try:
            template_name = settings.word(settings.section(self.saved, "service"), "templates", "templates.json")
            references = load_references(self.config_path.parent / template_name)
            ok, report = (mail_report if is_mail else document_report)(path, references)
            self.file_status.set(f"{'Соответствует' if ok else 'Требует проверки'}  ·  {path.name}")
        except (OSError, ValueError) as exc:
            report = str(exc)
            self.file_status.set("Ошибка чтения файла")
        self.write_text(self.report, report)

    def start(self, *, once):
        if self.running:
            return
        try:
            _, config = self.current_settings(require_passwords=True)
        except ValueError as exc:
            messagebox.showerror("Настройки", str(exc), parent=self.root)
            return
        self.stop_requested.clear()
        self.running = True
        self.start_button.state(["disabled"])
        self.once_button.state(["disabled"])
        recheck_all = self.recheck_all.get()
        self.recheck_all.set(False)
        self.recheck_box.state(["disabled"])
        self.stop_button.state(["!disabled"])
        self.status.set("Перепроверка папки" if recheck_all else "Опрос выполняется")
        Thread(target=self.run, args=(config, once, recheck_all), name="fines-mail", daemon=True).start()

    def run(self, config, once, recheck_all=False):
        logger = logging.getLogger("fines")
        previous = logger.level
        handler = JournalHandler(self.events)
        logger.setLevel(logging.INFO)
        logger.addHandler(handler)
        outcome = "Опрос остановлен"
        try:
            templates = load_references(config.templates)
            with state.open_db(config.database) as db:
                while not self.stop_requested.is_set():
                    logger.info("%s папки IMAP «%s».", "Перепроверка" if recheck_all else "Опрос", config.imap.folder)
                    ok = cycle(db, config, templates, recheck_all=recheck_all)
                    if recheck_all and not once:
                        self.events.put(("status", "Опрос выполняется"))
                    recheck_all = False
                    logger.info("Цикл завершён%s.", "" if ok else " с ошибкой")
                    if once:
                        outcome = "Цикл завершён" if ok else "Ошибка опроса"
                        break
                    self.stop_requested.wait(config.poll_seconds)
        except (OSError, ValueError, sqlite3.Error) as exc:
            logger.error("Опрос прерван: %s", exc)
            outcome = "Ошибка опроса"
        finally:
            logger.removeHandler(handler)
            logger.setLevel(previous)
            self.events.put(("finished", outcome))

    def stop(self):
        self.stop_requested.set()
        self.stop_button.state(["disabled"])
        self.status.set("Завершается текущий цикл")

    def close(self):
        if self.running:
            self.closing = True
            self.stop()
        else:
            self.root.destroy()

    def drain_events(self):
        for _ in range(100):
            try:
                kind, value = self.events.get_nowait()
            except Empty:
                break
            if kind == "log":
                self.write_text(self.journal, value + "\n", append=True)
            elif kind == "status":
                if not self.stop_requested.is_set():
                    self.status.set(value)
            else:
                self.running = False
                if self.closing:
                    self.root.destroy()
                    return
                self.start_button.state(["!disabled"])
                self.once_button.state(["!disabled"])
                self.recheck_box.state(["!disabled"])
                self.stop_button.state(["disabled"])
                self.status.set(value)
        self.root.after(100, self.drain_events)


def launch(config_path):
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        raise ValueError("Не удалось открыть графическое окно Tk.") from exc
    try:
        Window(root, config_path)
    except (OSError, ValueError) as exc:
        messagebox.showerror("Проверка штрафов", str(exc), parent=root)
        root.destroy()
        return
    root.mainloop()
