"""Custom local modal dialogs for the GUI."""

from __future__ import annotations

import tkinter as tk
import threading
import webbrowser

from ui.components import FlatButton
from ui.theme import apply_windows_titlebar_theme
from validation_issues import format_issue, visible_issues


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
    tk.Label(body, text="Версія 1.0.4.1", bg=colors["card"], fg=colors["muted"], font=("Segoe UI", 10)).pack(anchor="w", pady=(2, 14))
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


def validation_details_dialog(parent, colors, summary: dict[str, object], export_command, *, initial_filter: str = "ALL") -> None:
    """Show structured validation issues without flooding the main window."""
    window = tk.Toplevel(parent)
    window.title("Деталі перевірки")
    window.configure(bg=colors["bg"])
    window.transient(parent)
    window.grab_set()
    window.geometry("820x680")
    window.minsize(680, 520)
    window.after(80, lambda: apply_windows_titlebar_theme(window, colors.get("bg", "").casefold() != "#eef2f7"))

    body = tk.Frame(window, bg=colors["card"], padx=18, pady=16)
    body.pack(fill="both", expand=True, padx=12, pady=12)
    tk.Label(body, text="Деталі перевірки", bg=colors["card"], fg=colors["text"], font=("Segoe UI Semibold", 15)).pack(anchor="w")
    aggregate = (
        "Підсумок локальної перевірки\n"
        f"Перевірено ідентифікаторів: {summary.get('checked', 0)}   ·   "
        f"Автоматично нормалізовано: {summary.get('auto_normalized', 0)}   ·   "
        f"Попереджень: {summary.get('warnings', 0)}   ·   "
        f"Помилок рядків: {summary.get('row_errors', 0)}   ·   "
        f"Критичних помилок: {summary.get('critical_issues', summary.get('blocking_errors', 0))}\n"
        f"Відсутніх у донесенні: {summary.get('missing', 0)}   ·   "
        f"Неоднозначних дублів: {summary.get('ambiguous', 0)}   ·   "
        f"Дат замість номерів: {summary.get('dates', 0)}   ·   "
        f"Числових ідентифікаторів: {summary.get('numeric', 0)}   ·   "
        f"Кирилиця/латиниця: {summary.get('alphabet', 0)}"
    )
    tk.Label(body, text=aggregate, justify="left", wraplength=760, bg=colors["card"], fg=colors["muted"], font=("Segoe UI", 9)).pack(anchor="w", fill="x", pady=(4, 10))

    controls = tk.Frame(body, bg=colors["card"])
    controls.pack(fill="x", pady=(0, 8))
    selected_filter = tk.StringVar(value=initial_filter if initial_filter in {"ALL", "CRITICAL", "ERROR", "WARNING"} else "ALL")
    show_all = {"value": False}
    issues = list(summary.get("issues", []))
    text = tk.Text(body, bg=colors["card_alt"], fg=colors["text"], relief="flat", font=("Consolas", 9), padx=12, pady=10, wrap="word")
    text.pack(fill="both", expand=True)
    status = tk.Label(body, text="", bg=colors["card"], fg=colors["muted"], font=("Segoe UI", 9))
    status.pack(anchor="w", fill="x", pady=(7, 0))

    def refresh() -> None:
        shown, hidden = visible_issues(issues, selected_filter.get(), show_all["value"])
        sections: list[str] = []
        for severity, heading in (("CRITICAL", "КРИТИЧНІ ПРОБЛЕМИ"), ("ERROR", "ПОМИЛКИ"), ("WARNING", "ПОПЕРЕДЖЕННЯ"), ("INFO", "ІНФОРМАЦІЯ")):
            values = [issue for issue in shown if issue.get("severity") == severity]
            if values:
                sections.append(heading)
                sections.extend(format_issue(issue) for issue in values)
        if hidden:
            sections.append(f"… Ще {hidden} проблем не показано. Натисніть «Показати всі проблеми».")
        if not sections:
            sections.append("Проблем не знайдено.")
        text.configure(state="normal")
        text.delete("1.0", "end")
        text.insert("1.0", "\n\n".join(sections))
        text.configure(state="disabled")

    def select_filter(value: str) -> None:
        selected_filter.set(value)
        show_all["value"] = value == "CRITICAL"
        refresh()

    for value, label in (("ALL", "Усі"), ("CRITICAL", "Критичні"), ("ERROR", "Помилки"), ("WARNING", "Попередження")):
        FlatButton(controls, colors, label, lambda selected=value: select_filter(selected), subtle=True, padx=10, pady=5).pack(side="left", padx=(0, 5))

    def reveal_all() -> None:
        show_all["value"] = True
        refresh()

    FlatButton(controls, colors, "Показати всі проблеми", reveal_all, subtle=True, padx=10, pady=5).pack(side="right")

    buttons = tk.Frame(body, bg=colors["card"])
    buttons.pack(fill="x", pady=(10, 0))

    def export() -> None:
        export_button.configure(state="disabled")
        status.configure(text="Експорт звіту...", fg=colors["muted"])

        def finish(text_value: str, color: str) -> None:
            try:
                status.configure(text=text_value, fg=color)
                export_button.configure(state="normal")
            except tk.TclError:
                pass

        def worker() -> None:
            try:
                path = export_command()
            except Exception as error:
                try:
                    window.after(0, finish, f"Не вдалося експортувати звіт: {error}", colors["warning"])
                except tk.TclError:
                    pass
            else:
                try:
                    window.after(0, finish, f"Звіт збережено: {path}", colors["success"])
                except tk.TclError:
                    pass

        threading.Thread(target=worker, daemon=True).start()

    FlatButton(buttons, colors, "Закрити", window.destroy, accent=True).pack(side="right")
    export_button = FlatButton(buttons, colors, "Експортувати звіт перевірки", export, subtle=True)
    export_button.pack(side="right", padx=8)
    window.protocol("WM_DELETE_WINDOW", window.destroy)
    refresh()
    parent.wait_window(window)
