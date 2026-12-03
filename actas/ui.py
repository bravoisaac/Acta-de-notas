"""Componentes visuales nativos; no contienen lógica de notas o archivos."""
from __future__ import annotations

import tkinter as tk

BG = "#f4f7fb"
WHITE = "#ffffff"
INK = "#20334a"
MUTED = "#62758a"
BORDER = "#e2e9f1"
ACCENT = "#176c62"


class Surface(tk.Frame):
    """Tarjeta con esquinas suaves que conserva el dimensionado normal de Tk."""

    def __init__(self, master, *, color=WHITE, outline=BORDER, padding=16, **kwargs):
        super().__init__(master, bg=master.cget("background"), **kwargs)
        self.color, self.outline = color, outline
        self.background = tk.Canvas(self, bg=self.cget("bg"), highlightthickness=0, bd=0, takefocus=0)
        self.background.place(x=0, y=0, relwidth=1, relheight=1)
        self.content = tk.Frame(self, bg=color)
        self.content.pack(fill="both", expand=True, padx=padding, pady=padding)
        self.background.bind("<Configure>", self._draw)

    def _draw(self, _event=None):
        w, h, r = self.winfo_width() - 1, self.winfo_height() - 1, 13
        self.background.delete("all")
        self.background.create_polygon(
            1+r, 1, w-r, 1, w, 1, w, 1+r, w, h-r, w, h,
            w-r, h, 1+r, h, 1, h, 1, h-r, 1, 1+r, 1, 1,
            smooth=True, splinesteps=20, fill=self.color, outline=self.outline, width=1,
        )

    def set_outline(self, color):
        self.outline = color
        self._draw()


class Icon(tk.Canvas):
    def __init__(self, master, kind, *, size=36, color=ACCENT, background="#eaf5f1"):
        super().__init__(master, width=size, height=size, bg=background, highlightthickness=0, bd=0, takefocus=0)
        scale = size / 36
        def line(*points, **kwargs):
            return self.create_line(*(v * scale for v in points), fill=color, width=1.8, capstyle="round", joinstyle="round", **kwargs)
        if kind == "folder":
            line(8, 13, 8, 10, 16, 10, 19, 13, 28, 13, 28, 26, 8, 26, 8, 13, 28, 13)
            line(8, 17, 28, 17)
        elif kind == "sheet":
            line(10, 7, 23, 7, 27, 12, 27, 29, 10, 29, 10, 7)
            line(22, 7, 22, 13, 27, 13)
            line(14, 18, 23, 18)
            line(14, 22, 23, 22)
            line(14, 26, 19, 26)
        elif kind == "check":
            self.create_oval(7*scale, 7*scale, 29*scale, 29*scale, outline=color, width=1.8)
            line(12, 18, 16, 22, 24, 14)
        elif kind == "search":
            self.create_oval(8*scale, 7*scale, 23*scale, 22*scale, outline=color, width=1.8)
            line(21, 21, 28, 28)
        else:
            line(10, 18, 26, 18)
            line(20, 12, 26, 18, 20, 24)


class MetricCard(Surface):
    def __init__(self, master, title, helper, *, color, tint, command):
        super().__init__(master, color=tint, outline=tint, padding=12, takefocus=1, cursor="hand2")
        self.tint = tint
        self.command = command
        self.value = tk.Label(self.content, text="—", font=("Segoe UI Semibold", 24), bg=tint, fg=color, anchor="w")
        self.value.pack(side="left", padx=(0, 12))
        words = tk.Frame(self.content, bg=tint)
        words.pack(side="left", fill="x", expand=True)
        tk.Label(words, text=title, font=("Segoe UI Semibold", 10), bg=tint, fg=INK, anchor="w").pack(anchor="w")
        self.helper = tk.Label(words, text=helper, font=("Segoe UI", 9), bg=tint, fg=MUTED, anchor="w")
        self.helper.pack(anchor="w", pady=(2, 0))
        def bind_children(widget):
            widget.bind("<Button-1>", lambda _: self.invoke())
            for child in widget.winfo_children():
                bind_children(child)
        bind_children(self)
        self.bind("<Return>", lambda _: self.invoke())
        self.bind("<space>", lambda _: self.invoke())
        self.bind("<FocusIn>", lambda _: self.set_outline(ACCENT))
        self.bind("<FocusOut>", lambda _: self.set_outline(ACCENT if getattr(self, "active", False) else tint))
        self.active = False

    def invoke(self):
        self.focus_set()
        self.command()

    def set_active(self, active):
        self.active = active
        self.set_outline(ACCENT if active else self.tint)


class Tooltip:
    """Ayuda con la ruta completa sin ocupar toda la pantalla."""

    def __init__(self, widget, text):
        self.widget, self.text = widget, text
        self.timer = None
        self.window = None
        widget.bind("<Enter>", self._schedule, add=True)
        widget.bind("<Leave>", self.hide, add=True)
        widget.bind("<ButtonPress>", self.hide, add=True)
        widget.bind("<Destroy>", self.hide, add=True)

    def _schedule(self, _event=None):
        self.hide()
        self.timer = self.widget.after(650, self.show)

    def show(self):
        self.timer = None
        value = self.text() if callable(self.text) else self.text
        if not value:
            return
        self.window = tk.Toplevel(self.widget)
        self.window.wm_overrideredirect(True)
        self.window.wm_geometry(f"+{self.widget.winfo_rootx()+8}+{self.widget.winfo_rooty()+self.widget.winfo_height()+5}")
        tk.Label(self.window, text=value, wraplength=640, justify="left", bg=INK, fg=WHITE,
                 padx=12, pady=8, font=("Segoe UI", 9)).pack()

    def hide(self, _event=None):
        if self.timer:
            self.widget.after_cancel(self.timer)
            self.timer = None
        if self.window:
            self.window.destroy()
            self.window = None
