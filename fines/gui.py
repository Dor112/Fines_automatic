"""Desktop controls for the existing file checks and mail worker."""

from copy import deepcopy
from dataclasses import replace
from datetime import datetime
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
from PIL import ImageTk

from . import art, settings, state
from .ui import (AMBER, BG, BLUE, GREEN, MUTED, SUBTLE, WHITE, INK,
                 button, card, decorate, divider, font, icon, label)
from .checker import load_references
from .local import MAIL_FILETYPE, document_report, mail_report
from .mail import cycle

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
        path.parent.mkdir(parents=True, exist_ok=True)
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
        tag = "error" if record.levelno >= logging.ERROR else "warning" if record.levelno >= logging.WARNING else ""
        self.events.put(("log", (self.format(record), tag)))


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
        root.geometry(f"{min(1080, root.winfo_screenwidth()-40)}x{min(740, root.winfo_screenheight()-90)}")
        root.minsize(820, 600)
        root.configure(background=BG)
        root.protocol("WM_DELETE_WINDOW", self.close)
        self.build_ui()
        self.root.after(100, self.drain_events)

    def build_ui(self):
        decorate(self.root)
        self.app_icon = ImageTk.PhotoImage(art.app_icon(48), master=self.root)
        self.root.iconphoto(True, self.app_icon)
        top = tk.Frame(self.root, bg=WHITE, height=56)
        top.pack(fill="x")
        top.pack_propagate(False)
        icon(top, "verified", 24).pack(side="left", padx=(24, 10))
        label(top, "Проверка штрафов", size=16, bold=True).pack(side="left", padx=(0, 32))
        self.status = tk.StringVar(value="Опрос остановлен")
        self.status_text = label(top, textvariable=self.status, size=12, color=SUBTLE)
        self.status_text.pack(side="right", padx=(7, 22))
        self.status_dot = label(top, "●", size=16, color="#b7c4d5")
        self.status_dot.pack(side="right")
        self.status.trace_add("write", self.status_changed)
        divider(self.root)

        area = tk.Frame(self.root, bg=BG)
        area.pack(fill="both", expand=True)
        content = tk.Frame(area, bg=BG)

        def resize(event):
            gap = 32 if event.height >= 650 else 16
            content.place(anchor="n", relx=0.5, y=gap, width=min(896, event.width - 40),
                          height=event.height - 2 * gap)

        area.bind("<Configure>", resize)
        self.nav = {}
        self.pages = {}
        for index, (key, title, glyph) in enumerate((
                ("mail", "Почта", "mail"), ("files", "Проверка файла", "document"),
                ("settings", "Настройки", "settings")), 1):
            frame = tk.Frame(top, bg=WHITE)
            frame.pack(side="left", fill="y", padx=10)
            bar = tk.Frame(frame, height=3, bg=WHITE)
            bar.pack(side="bottom", fill="x")
            pics = [ImageTk.PhotoImage(art.symbol(glyph, 17, color), master=self.root)
                    for color in (MUTED, BLUE)]
            self.root.ui_images.extend(pics)
            nav = ttk.Button(frame, text="  " + title, style="Nav.TButton", cursor="hand2",
                             image=(pics[0], "selected", pics[1]), compound="left",
                             command=lambda page=key: self.show_page(page))
            nav.pack(fill="both", expand=True, padx=3)
            self.root.bind(f"<Control-Key-{index}>", lambda _e, page=key: self.show_page(page))
            self.nav[key] = (nav, bar)
            self.pages[key] = tk.Frame(content, bg=BG)

        self.build_settings(self.pages["settings"])
        self.build_mail(self.pages["mail"])
        self.build_files(self.pages["files"])
        for (section, name), variable in self.values.items():
            if name != "password":
                variable.trace_add("write", self.settings_changed)
        self.interval.trace_add("write", self.settings_changed)
        self.show_page("mail")

    def settings_changed(self, *_):
        self.save_hint.configure(fg=AMBER)
        self.save_status.set("Есть несохранённые изменения. Пароли действуют до закрытия окна.")

    def show_page(self, page):
        for name, (nav, bar) in self.nav.items():
            selected = page == name
            nav.state(["selected" if selected else "!selected"])
            bar.configure(bg=BLUE if selected else WHITE)
            if not selected:
                self.pages[name].pack_forget()
        self.pages[page].pack(fill="both", expand=True)
        self.root.focus_set()

    def status_changed(self, *_):
        status = self.status.get()
        color = "#b7c4d5"
        if "Ошибка" in status or "Завершение" in status:
            color = AMBER
        elif self.running or "завершён" in status:
            color = GREEN
        self.status_dot.configure(fg=color)

    def build_mail(self, panel):
        control = card(panel)
        control.pack(fill="x", pady=(0, 22))
        icon(control, art.mail_illustration()).pack(side="right", padx=(0, 32), pady=21)
        left = tk.Frame(control, bg=WHITE)
        left.pack(side="left", padx=(32, 6), fill="x", expand=True)
        label(left, "ТЕКУЩИЙ МОНИТОРИНГ", size=12, bold=True, color=SUBTLE).pack(anchor="w")
        title = tk.Frame(left, bg=WHITE)
        title.pack(fill="x", pady=(3, 20))
        label(title, "Папка ", size=25).pack(side="left")
        self.folder_title = label(title, textvariable=self.values["imap", "folder"], size=25,
                                  bold=True, anchor="w")
        self.folder_title.pack(side="left", fill="x", expand=True)
        options = tk.Frame(left, bg=WHITE)
        options.pack(fill="x")
        label(options, "Интервал (сек)", color=MUTED).pack(side="left")
        saved_service = settings.section(self.saved, "service")
        self.interval = tk.StringVar(value=saved_service.get("poll_seconds", 60))
        self.interval_entry = ttk.Entry(options, textvariable=self.interval, width=7, font=font(), justify="center")
        enable_field_editing(self.interval_entry)
        self.interval_entry.pack(side="left", padx=(12, 24))
        self.recheck_all = tk.BooleanVar(value=False)
        self.recheck_box = ttk.Checkbutton(options, text=" Перепроверить всю папку один раз",
                                           variable=self.recheck_all, cursor="hand2")
        self.recheck_box.pack(side="left")
        actions = tk.Frame(left, bg=WHITE)
        actions.pack(fill="x", pady=(22, 0))
        self.start_button = button(actions, "Запустить опрос", lambda: self.start(once=False),
                                   style="Main", glyph="play")
        self.start_button.pack(side="left")
        self.once_button = button(actions, "Один цикл", lambda: self.start(once=True))
        self.once_button.pack(side="left", padx=12)
        self.stop_button = button(actions, "Остановить", self.stop, glyph="pause")
        self.stop_button.pack(side="left")
        self.stop_button.state(["disabled"])
        self.journal = self.viewer(panel, "Журнал событий", "terminal",
                                   "Журнал пуст. Здесь появятся события опроса почты.", journal=True)

    def build_settings(self, panel):
        heading = tk.Frame(panel, bg=BG)
        heading.pack(fill="x", pady=(0, 18))
        self.save_button = button(heading, "Сохранить настройки", self.save, style="Main")
        self.save_button.pack(side="right")
        label(heading, "Настройки почты", size=23, bold=True).pack(anchor="w")
        self.save_status = tk.StringVar(value="Пароли действуют до закрытия окна и не сохраняются в файле.")
        self.save_hint = label(heading, textvariable=self.save_status, color=MUTED)
        self.save_hint.pack(anchor="w", pady=(4, 0))
        form = tk.Frame(panel, bg=BG)
        form.pack(fill="x")
        form.columnconfigure((0, 1), weight=1, uniform="connection")
        self.inputs = []
        self.connection_fields(form, 0, "Входящие · IMAP", "imap", IMAP)
        self.connection_fields(form, 1, "Исходящие · SMTP", "smtp", SMTP)
        label(panel, f"Файл настроек  ·  {self.config_path}", color=MUTED, wraplength=740,
              justify="left", size=12).pack(anchor="w", pady=(10, 0))

    def connection_fields(self, parent, column, title, key, specification):
        group = card(parent)
        group.grid(row=0, column=column, sticky="nsew", padx=(0, 9) if column == 0 else (9, 0))
        heading = tk.Frame(group, bg=WHITE)
        heading.pack(fill="x", padx=20, pady=15)
        icon(heading, "mail" if key == "imap" else "open", 20).pack(side="left", padx=(0, 9))
        label(heading, title, size=16, bold=True).pack(side="left")
        divider(group)
        grid = tk.Frame(group, bg=WHITE)
        grid.pack(fill="x", padx=19, pady=12)
        grid.columnconfigure(1, weight=1)
        data = settings.section(self.saved, key)
        ports = settings.IMAP_PORTS if key == "imap" else settings.SMTP_PORTS
        for row, (name, caption, default) in enumerate(specification):
            label(grid, caption, color=MUTED).grid(row=row, column=0, sticky="w", padx=(0, 14))
            if name == "port":
                default = ports.get(data.get("tls"), default)
            variable = tk.StringVar(value="" if name == "password" else data.get(name, default))
            self.values[key, name] = variable
            options = dict(textvariable=variable, font=font(), width=12)
            if name == "tls":
                entry = ttk.Combobox(grid, values=("ssl", "starttls"), state="readonly", **options)
                entry.bind("<<ComboboxSelected>>", lambda _event: self.tls_port_changed(key, ports))
            elif name == "folder":
                entry = ttk.Combobox(grid, values=("Штрафы", "INBOX/Штрафы", "INBOX.Штрафы"), **options)
            else:
                entry = ttk.Entry(grid, show="*" if name == "password" else "", **options)
            if name != "tls":
                enable_field_editing(entry)
            entry.grid(row=row, column=1, columnspan=1 if name == "ca_file" else 2, sticky="ew", pady=4)
            self.inputs.append(entry)
            if name == "ca_file":
                browse = button(grid, "Файл…", self.choose_smtp_ca, style="Link")
                browse.grid(row=row, column=2, padx=(5, 0))
                self.inputs.append(browse)
        if key == "imap":
            label(group, "Укажите папку «Штрафы» или полный путь к ней, например INBOX/Штрафы.",
                  color=SUBTLE, wraplength=312, justify="left").pack(anchor="w", padx=19, pady=(0, 12))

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
        label(panel, "Проверка файла", size=23, bold=True).pack(anchor="w")
        label(panel, "Локальная проверка без подключения к почте и отправки отчёта.",
              color=MUTED).pack(anchor="w", pady=(4, 18))
        selectors = tk.Frame(panel, bg=BG)
        selectors.pack(fill="x", pady=(0, 20))
        selectors.columnconfigure((0, 1), weight=1, uniform="file")
        for col, title, details, glyph, action in (
                (0, "Документ Word", "Сверка со всеми тремя шаблонами", "document", "Выбрать DOCX"),
                (1, "Письмо с вложением", "Проверка темы письма и документа", "mail", "Выбрать EML или MSG")):
            group = card(selectors)
            group.grid(row=0, column=col, sticky="nsew", padx=(0, 9) if not col else (9, 0))
            icon(group, glyph, 34).pack(side="left", anchor="n", padx=(22, 16), pady=24)
            info = tk.Frame(group, bg=WHITE)
            info.pack(side="left", pady=20)
            label(info, title, size=17, bold=True).pack(anchor="w")
            label(info, details, color=SUBTLE).pack(anchor="w", pady=(3, 14))
            button(info, action, lambda mail=bool(col): self.check_file(is_mail=mail)).pack(anchor="w")
        self.file_status = tk.StringVar()
        self.report = self.viewer(panel, "Результат проверки", "verified",
                                  "Выберите документ или письмо для проверки.")

    def viewer(self, parent, title, glyph, placeholder, *, journal=False):
        panel = card(parent)
        panel.pack(fill="both", expand=True)
        toolbar = tk.Frame(panel, bg=WHITE)
        toolbar.pack(fill="x", padx=22, pady=10)
        icon(toolbar, glyph, 18, MUTED).pack(side="left", padx=(0, 9))
        label(toolbar, title, color=MUTED, bold=True, size=14).pack(side="left")
        divider(panel)
        if not journal:
            self.verdict = label(panel, textvariable=self.file_status, bold=True, anchor="w")
            self.verdict.pack(fill="x", padx=22, pady=(9, 0))
        body = tk.Frame(panel, bg=WHITE)
        body.pack(fill="both", expand=True, padx=14, pady=10)
        text = tk.Text(body, height=1, width=1, wrap="word", bg=WHITE, fg=INK, padx=8, pady=4,
                       font=("Consolas", -13) if journal else font(14), spacing3=5, relief="flat",
                       highlightthickness=0, borderwidth=0, state="disabled")
        scroll = ttk.Scrollbar(body, command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        text.tag_configure("error", foreground="#b33330")
        text.tag_configure("warning", foreground=AMBER)
        text.tag_configure("time", foreground=SUBTLE)
        text.pack(side="left", fill="both", expand=True)
        empty = tk.Frame(body, bg=WHITE)
        icon(empty, "activity" if journal else "document", 38, "#c6d1e2").pack(pady=(0, 8))
        label(empty, placeholder, color="#73859f").pack()

        def refresh():
            if text.get("1.0", "end-1c"):
                empty.place_forget()
                if not scroll.winfo_manager():
                    scroll.pack(side="right", fill="y")
            else:
                scroll.pack_forget()
                empty.place(relx=0.5, rely=0.5, anchor="center")

        def copy():
            data = text.get("1.0", "end-1c")
            if data:
                self.root.clipboard_clear()
                self.root.clipboard_append(data)
                copy_btn.configure(text="Скопировано")
                self.root.after(1500, lambda: copy_btn.configure(text="Копировать"))

        def clear():
            self.write_text(text, "")
            if not journal:
                self.file_status.set("")

        text.refresh = refresh
        refresh()
        copy_btn = button(toolbar, "Копировать", copy, style="Link")
        copy_btn.pack(side="right")
        button(toolbar, "Очистить", clear, style="Link").pack(side="right", padx=(0, 6))
        return text

    @staticmethod
    def write_text(widget, content, *, append=False, tag=""):
        widget.configure(state="normal")
        if append:
            widget.insert("end", content[:8], "time")
            widget.insert("end", content[8:], tag)
            lines = int(widget.index("end-1c").split(".")[0])
            if lines > 1000:
                widget.delete("1.0", f"{lines - 999}.0")
            widget.see("end")
        else:
            widget.delete("1.0", "end")
            widget.insert("end", content)
        widget.configure(state="disabled")
        widget.refresh()

    def current_settings(self, *, require_passwords):
        data = deepcopy(self.saved)
        for section_name, fields in (("imap", IMAP), ("smtp", SMTP)):
            section = data.setdefault(section_name, {})
            for name, caption, _ in fields:
                if name == "password":
                    continue
                val = self.values[section_name, name].get().strip()
                if not val and (name in ("host", "sender", "recipient", "folder")
                                or (section_name == "imap" and name == "username")):
                    raise ValueError(f"Заполните поле «{caption}» в разделе {section_name.upper()}.")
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
        self.save_status.set("Настройки сохранены. Пароли действуют до закрытия окна.")
        self.save_hint.configure(fg=GREEN)
        self.write_text(self.journal, datetime.now().strftime("%H:%M:%S   Настройки сохранены.\n"), append=True)

    def check_file(self, *, is_mail):
        filetype = MAIL_FILETYPE if is_mail else ("Документы Word", "*.docx")
        selected = filedialog.askopenfilename(
            parent=self.root, title="Выберите файл для сверки", filetypes=[filetype]
        )
        if not selected:
            return
        path = Path(selected)
        try:
            references = load_references(settings.template_path(self.config_path, settings.section(self.saved, "service")))
            ok, report = (mail_report if is_mail else document_report)(path, references)
            self.file_status.set(f"{'Соответствует' if ok else 'Требует проверки'}  ·  {path.name}")
            self.verdict.configure(fg=GREEN if ok else AMBER)
        except (OSError, ValueError) as exc:
            report = str(exc)
            self.file_status.set("Ошибка чтения файла")
            self.verdict.configure(fg=AMBER)
        self.write_text(self.report, report)

    def lock_settings(self, locked):
        for control in [*self.inputs, self.interval_entry, self.save_button]:
            control.state(["disabled" if locked else "!disabled"])

    def start(self, *, once):
        if self.running:
            return
        try:
            _, config = self.current_settings(require_passwords=True)
        except ValueError as exc:
            if "интервал" not in str(exc).lower():
                self.show_page("settings")
            messagebox.showerror("Настройки", str(exc), parent=self.root)
            return
        self.stop_requested.clear()
        self.running = True
        self.lock_settings(True)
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
        self.status.set("Завершение цикла")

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
                message, tag = value
                self.write_text(self.journal, message + "\n", append=True, tag=tag)
            elif kind == "status":
                if not self.stop_requested.is_set():
                    self.status.set(value)
            else:
                self.running = False
                if self.closing:
                    self.root.destroy()
                    return
                self.start_button.state(["!disabled"])
                self.lock_settings(False)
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
