"""Small reusable card, button and tooltip widgets."""

from __future__ import annotations

import tkinter as tk


class Card(tk.Frame):
    def __init__(self, master, colors, title: str = "", **kwargs):
        super().__init__(master, bg=colors["card"], highlightbackground=colors["border"], highlightthickness=1, bd=0, **kwargs)
        self.colors = colors
        if title:
            tk.Label(self, text=title, bg=colors["card"], fg=colors["text"], font=("Segoe UI Semibold", 12)).pack(anchor="w", padx=16, pady=(13, 7))


class FlatButton(tk.Button):
    def __init__(self, master, colors, text: str, command=None, accent=False, subtle=False, **kwargs):
        bg = colors["accent"] if accent else colors["card_alt"] if subtle else colors["button"]
        fg = "#FFFFFF" if accent else colors["text"]
        active = colors["accent_hover"] if accent else colors["border"]
        font = kwargs.pop("font", ("Segoe UI Semibold", 10))
        padx = kwargs.pop("padx", 14)
        pady = kwargs.pop("pady", 8)
        super().__init__(master, text=text, command=command, bg=bg, fg=fg, activebackground=active, activeforeground=fg, disabledforeground=colors["muted"], relief="flat", bd=0, cursor="hand2", font=font, padx=padx, pady=pady, **kwargs)


class StatusDot(tk.Canvas):
    def __init__(self, master, color: str, background: str):
        super().__init__(master, width=12, height=12, bg=background, highlightthickness=0)
        self.dot = self.create_oval(2, 2, 10, 10, fill=color, outline="")

    def set_color(self, color: str) -> None:
        self.itemconfigure(self.dot, fill=color)


class Tooltip:
    def __init__(self, widget, text_getter):
        self.widget = widget
        self.text_getter = text_getter
        self.window = None
        widget.bind("<Enter>", self.show, add="+")
        widget.bind("<Leave>", self.hide, add="+")

    def show(self, _event=None):
        text = self.text_getter() if callable(self.text_getter) else self.text_getter
        if not text:
            return
        self.window = tk.Toplevel(self.widget)
        self.window.wm_overrideredirect(True)
        self.window.wm_geometry(f"+{self.widget.winfo_rootx()+12}+{self.widget.winfo_rooty()+28}")
        tk.Label(self.window, text=text, bg="#0F172A", fg="#F8FAFC", padx=8, pady=5, font=("Segoe UI", 9)).pack()

    def hide(self, _event=None):
        if self.window:
            self.window.destroy()
            self.window = None
