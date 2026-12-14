"""Small ttk and Tk building blocks shared by the three desktop views."""

import tkinter as tk
from tkinter import ttk

from PIL import Image, ImageDraw, ImageTk

from . import art
from .art import BLUE

BG = "#f0f2f5"
INK = "#182a43"
MUTED = "#4d6077"
SUBTLE = "#64748b"
EDGE = "#e0e6ed"
WHITE = "#ffffff"
GREEN = "#098658"
AMBER = "#aa520d"


def font(size=13, bold=False):
    return ("Segoe UI Semibold" if bold else "Segoe UI", -size)


def label(parent, text="", *, color=INK, size=13, bold=False, **options):
    return tk.Label(parent, text=text, font=font(size, bold), fg=color, bg=parent["bg"],
                    borderwidth=0, padx=0, pady=0, **options)


def icon(parent, name, size=18, color=BLUE):
    image = art.symbol(name, size, color) if isinstance(name, str) else name
    photo = ImageTk.PhotoImage(image, master=parent)
    widget = label(parent, image=photo)
    widget.photo = photo
    return widget


def card(parent):
    frame = tk.Frame(parent, bg=WHITE, highlightthickness=1, highlightbackground=EDGE)
    return frame


def divider(parent):
    tk.Frame(parent, bg=EDGE, height=1).pack(fill="x")


def decorate(root):
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure(".", font=font(), foreground=INK, background=WHITE)
    for kind in ("TEntry", "TCombobox"):
        style.configure(kind, padding=(8, 5), bordercolor="#c8d3e0", lightcolor=WHITE,
                        darkcolor=WHITE, fieldbackground=WHITE, arrowcolor=MUTED)
        style.map(kind, bordercolor=[("focus", BLUE)], fieldbackground=[("readonly", WHITE)],
                  foreground=[("readonly", INK), ("disabled", SUBTLE)])
    style.configure("TCheckbutton", background=WHITE, font=font(), padding=0)
    style.map("TCheckbutton", background=[("active", WHITE)], indicatorbackground=[("selected", BLUE)],
              indicatorforeground=[("selected", WHITE)], foreground=[("disabled", SUBTLE)])
    style.configure("Vertical.TScrollbar", arrowsize=11, troughcolor="#f7f9fc", background="#cad4e1",
                    borderwidth=0, bordercolor=WHITE, lightcolor=WHITE, darkcolor=WHITE)
    root.option_add("*TCombobox*Listbox.font", font())
    root.ui_images = []

    def tile(fill, edge):
        image = Image.new("RGB", (64, 64), WHITE)
        ImageDraw.Draw(image).rounded_rectangle((0, 0, 63, 63), 18, fill=fill, outline=edge, width=4)
        photo = ImageTk.PhotoImage(image.resize((16, 16), Image.Resampling.LANCZOS), master=root)
        root.ui_images.append(photo)
        return photo

    for name, normal, hover, pressed, color in (
        ("Main", (BLUE, BLUE), ("#205ae0", "#205ae0"), ("#123da1", "#123da1"), WHITE),
        ("Plain", (WHITE, "#c8d3e0"), ("#f5f8ff", "#8aa8e9"), ("#edf3ff", "#8aa8e9"), INK),
        ("Link", (WHITE, WHITE), ("#edf3ff", "#edf3ff"), ("#e2ebff", "#e2ebff"), BLUE),
    ):
        element = name + ".border"
        style.element_create(element, "image", tile(*normal),
                             ("disabled", tile("#f5f6f8", "#e1e6ed")), ("pressed", tile(*pressed)),
                             ("active", tile(*hover)), ("focus", tile(normal[0], "#739afa")),
                             border=6, sticky="nsew")
        layout = [(element, {"sticky": "nswe", "children": [
            ("Button.padding", {"sticky": "nswe", "children": [
                ("Button.label", {"sticky": "nswe"})]})]})]
        style.layout(name + ".TButton", layout)
        pad = {"Main": (20, 6), "Plain": (16, 6), "Link": (7, 2)}[name]
        style.configure(name + ".TButton", font=font(13, name != "Link"), padding=pad,
                        foreground=color, anchor="center", width=0)
        style.map(name + ".TButton", foreground=[("disabled", "#90a0b4")])
    style.layout("Nav.TButton", [("Button.label", {"sticky": "nsew"})])
    style.configure("Nav.TButton", font=font(14, True), anchor="center", width=0,
                    background=WHITE, foreground=MUTED)
    style.map("Nav.TButton", foreground=[("selected", BLUE), ("active", BLUE), ("focus", BLUE)],
              background=[("active", "#f6f9ff"), ("focus", "#f6f9ff")])


def button(parent, text, command, *, style="Plain", glyph=None):
    options = {}
    if glyph:
        color = WHITE if style == "Main" else (BLUE if style == "Link" else MUTED)
        photo = ImageTk.PhotoImage(art.symbol(glyph, 17, color), master=parent)
        faded = ImageTk.PhotoImage(art.symbol(glyph, 17, "#99a5b6"), master=parent)
        parent.winfo_toplevel().ui_images.extend((photo, faded))
        options = {"image": (photo, "disabled", faded), "compound": "left"}
    return ttk.Button(parent, text=("  " if glyph else "") + text, style=style + ".TButton",
                      command=command, cursor="hand2", **options)

