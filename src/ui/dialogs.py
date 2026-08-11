"""Custom local modal dialogs for the GUI."""

from __future__ import annotations

import tkinter as tk
import webbrowser

from ui.components import FlatButton
from ui.theme import apply_windows_titlebar_theme


AUTHOR_NAME = "Дмитро Поляк"
CONTACT_TEXT = "t.me/AH0001BP"
CONTACT_URL = "https://t.me/AH0001BP"


def open_contact_url(opener=None) -> bool:
    """Delegate the URL to the OS browser; never issue a request in FuelReport."""
    try:
        return bool((opener or webbrowser.open)(CONTACT_URL))
    except Exception:
        return False


def about(parent, colors) -> None:
    """Show the single theme-aware About window without performing network I/O."""
    existing = getattr(parent, "_about_window", None)
    if existing is not None:
        try:
            if existing.winfo_exists():
                existing.lift()
                existing.focus_force()
                return
        except tk.TclError:
            pass

    window = tk.Toplevel(parent)
    parent._about_window = window
    window.title("Про програму")
    window.configure(bg=colors["bg"])
    window.transient(parent)
    window.grab_set()
    window.resizable(False, False)
    window.minsize(430, 390)
    window.after(80, lambda: apply_windows_titlebar_theme(window, colors.get("bg", "").casefold() != "#eef2f7"))

    body = tk.Frame(window, bg=colors["card"], padx=24, pady=20)
    body.pack(fill="both", expand=True, padx=12, pady=12)
    tk.Label(body, text="FuelReport", bg=colors["card"], fg=colors["text"], font=("Segoe UI Semibold", 17)).pack(anchor="w")
    tk.Label(body, text="Версія 1.0.4", bg=colors["card"], fg=colors["muted"], font=("Segoe UI", 10)).pack(anchor="w", pady=(2, 14))
    tk.Label(body, text="Локальна програма для автоматизації\nформування паливних донесень.", justify="left", bg=colors["card"], fg=colors["text"], font=("Segoe UI", 10)).pack(anchor="w")
    tk.Label(body, text=f"Автор:\n{AUTHOR_NAME}", justify="left", bg=colors["card"], fg=colors["text"], font=("Segoe UI", 10)).pack(anchor="w", pady=(16, 10))
    tk.Label(body, text="Зв'язок:", bg=colors["card"], fg=colors["muted"], font=("Segoe UI", 9)).pack(anchor="w")
    contact = tk.Label(body, text=CONTACT_TEXT, cursor="hand2", bg=colors["card"], fg=colors["accent"], font=("Segoe UI", 10, "underline"))
    contact.pack(anchor="w")
    status = tk.Label(body, text="", bg=colors["card"], fg=colors["muted"], font=("Segoe UI", 9))
    status.pack(anchor="w", pady=(5, 0))

    def open_contact(_event=None):
        opened = open_contact_url()
        status.configure(text="" if opened else "Не вдалося відкрити браузер. Скопіюйте адресу кнопкою нижче.", fg=colors["muted"] if opened else colors["warning"])

    def copy_contact():
        try:
            window.clipboard_clear()
            window.clipboard_append(CONTACT_URL)
            window.update_idletasks()
            status.configure(text="Контакт скопійовано", fg=colors["success"])
        except tk.TclError:
            status.configure(text="Не вдалося скопіювати контакт", fg=colors["warning"])

    contact.bind("<Button-1>", open_contact)
    tk.Label(body, text="© 2026 Дмитро Поляк", bg=colors["card"], fg=colors["muted"], font=("Segoe UI", 9)).pack(anchor="w", pady=(14, 12))
    buttons = tk.Frame(body, bg=colors["card"])
    buttons.pack(fill="x")

    def close(_event=None):
        try:
            window.grab_release()
        except tk.TclError:
            pass
        parent._about_window = None
        window.destroy()

    FlatButton(buttons, colors, "Закрити", close, accent=True).pack(side="right")
    FlatButton(buttons, colors, "Скопіювати контакт", copy_contact, subtle=True).pack(side="right", padx=8)
    window.bind("<Escape>", close)
    window.protocol("WM_DELETE_WINDOW", close)
    window.focus_force()


def modal(parent, colors, title: str, message: str, *, confirm=False, details: list[str] | None = None) -> bool:
    result = {"value": False}
    window = tk.Toplevel(parent)
    window.title(title)
    window.configure(bg=colors["bg"])
    window.transient(parent)
    window.grab_set()
    window.resizable(True, True)
    window.minsize(440, 220)
    window.after(80, lambda: apply_windows_titlebar_theme(window, colors.get("bg", "").casefold() != "#eef2f7"))
    body = tk.Frame(window, bg=colors["card"], padx=20, pady=18)
    body.pack(fill="both", expand=True, padx=12, pady=12)
    tk.Label(body, text=title, bg=colors["card"], fg=colors["text"], font=("Segoe UI Semibold", 14)).pack(anchor="w")
    tk.Label(body, text=message, justify="left", wraplength=560, bg=colors["card"], fg=colors["muted"], font=("Segoe UI", 10)).pack(anchor="w", fill="x", pady=(10, 12))
    if details:
        text = tk.Text(body, height=min(14, max(5, len(details))), bg=colors["card_alt"], fg=colors["text"], relief="flat", font=("Consolas", 9), padx=10, pady=8)
        text.pack(fill="both", expand=True, pady=(0, 12))
        text.insert("1.0", "\n".join(details))
        text.configure(state="disabled")
    buttons = tk.Frame(body, bg=colors["card"])
    buttons.pack(fill="x")
    def close(value: bool):
        result["value"] = value
        window.destroy()
    if confirm:
        FlatButton(buttons, colors, "Продовжити", lambda: close(True), accent=True).pack(side="right")
        FlatButton(buttons, colors, "Скасувати", lambda: close(False), subtle=True).pack(side="right", padx=8)
    else:
        FlatButton(buttons, colors, "Закрити", lambda: close(True), accent=True).pack(side="right")
    window.protocol("WM_DELETE_WINDOW", lambda: close(False))
    parent.wait_window(window)
    return result["value"]
