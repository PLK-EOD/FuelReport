"""Modern, fully local desktop UI for the verified fuel-report workflow."""

from __future__ import annotations

import os
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, ttk

from openpyxl.utils.exceptions import InvalidFileException

from ui.components import Card, FlatButton, StatusDot, Tooltip
from ui.dialogs import about, modal, validation_details_dialog
from ui.theme import apply_windows_titlebar_theme, effective_theme, palette, set_customtkinter_appearance
from progress import ProgressUpdate
from validation_issues import export_validation_report
from workflow import check_files, generate, validate_inputs


def formation_allowed(validation_summary: dict[str, int]) -> bool:
    return validation_summary.get("blocking_errors", 0) == 0


def critical_issue_count(validation_summary: dict[str, object]) -> int:
    return int(validation_summary.get("critical_issues", validation_summary.get("blocking_errors", 0)) or 0)


def blocking_validation_message(validation_summary: dict[str, object]) -> str:
    count = critical_issue_count(validation_summary)
    last_two = count % 100
    last = count % 10
    noun = "критичну помилку" if last == 1 and last_two != 11 else "критичні помилки" if last in (2, 3, 4) and not 12 <= last_two <= 14 else "критичних помилок"
    return f"Формування заблоковано: виявлено {count} {noun}. Перегляньте деталі перевірки."


def attention_issue_count(validation_summary: dict[str, object]) -> int:
    issues = validation_summary.get("issues", [])
    if isinstance(issues, list):
        return sum(issue.get("severity") in {"ERROR", "WARNING"} for issue in issues if isinstance(issue, dict))
    return int(validation_summary.get("row_errors", 0) or 0) + int(validation_summary.get("warnings", 0) or 0)


def validation_presentation(validation_summary: dict[str, object] | None) -> dict[str, object]:
    if not validation_summary:
        return {"message": "Дані ще не перевірено", "attention": 0, "critical": 0, "button": "Деталі перевірки"}
    critical = critical_issue_count(validation_summary)
    attention = attention_issue_count(validation_summary)
    if critical:
        message = f"Формування заблоковано.\nВиявлено критичних проблем: {critical}."
        button = "Відкрити проблеми"
    else:
        message = "Перевірку завершено.\nКритичних проблем не виявлено."
        if attention:
            message += f" Потребують уваги: {attention}."
        button = "Деталі перевірки"
    return {"message": message, "attention": attention, "critical": critical, "button": button}


class FuelReportApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Паливне донесення")
        self.geometry("760x780")
        self.minsize(700, 700)
        self.report_path: Path | None = None
        self.pzp_paths: list[Path] = []
        self.warehouse_paths: list[Path] = []
        self.other_unit_paths: list[Path] = []
        self.output_dir: Path | None = None
        self.validation_summary: dict[str, object] | None = None
        self.generation_summary: dict[str, object] | None = None
        self.busy = False
        self._about_window = None
        self.verified = False
        self.theme_name = tk.StringVar(value="Система")
        self.status_text = "Готово"
        self.technical_log: list[str] = []
        self.colors = palette("Система")
        self._effective_theme = effective_theme("Система")
        self._build()
        self.after(120, self._sync_titlebar_theme)
        self.after(3000, self._watch_system_theme)

    def _build(self) -> None:
        for child in self.winfo_children():
            child.destroy()
        self.colors = palette(self.theme_name.get())
        self.configure(bg=self.colors["bg"])

        header = tk.Frame(self, bg=self.colors["bg"])
        header.pack(fill="x", padx=22, pady=(18, 10))
        title_box = tk.Frame(header, bg=self.colors["bg"])
        title_box.pack(side="left")
        tk.Label(title_box, text="Паливне донесення", bg=self.colors["bg"], fg=self.colors["text"], font=("Segoe UI Semibold", 21)).pack(anchor="w")
        tk.Label(title_box, text="Формування місячного звіту", bg=self.colors["bg"], fg=self.colors["muted"], font=("Segoe UI", 10)).pack(anchor="w")
        tk.Label(header, text="v1.0.4.1", bg=self.colors["card_alt"], fg=self.colors["muted"], font=("Segoe UI Semibold", 9), padx=8, pady=4).pack(side="right", padx=(8, 0))
        theme = tk.OptionMenu(header, self.theme_name, "Система", "Світла", "Темна", command=self._change_theme)
        theme.configure(bg=self.colors["card"], fg=self.colors["text"], activebackground=self.colors["card_alt"], activeforeground=self.colors["text"], relief="flat", bd=0, highlightthickness=0, font=("Segoe UI", 9))
        theme["menu"].configure(bg=self.colors["card"], fg=self.colors["text"])
        theme.pack(side="right")
        self.theme_selector = theme

        holder = tk.Frame(self, bg=self.colors["bg"])
        holder.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(holder, bg=self.colors["bg"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(holder, orient="vertical", command=self.canvas.yview)
        self.content = tk.Frame(self.canvas, bg=self.colors["bg"])
        self.content.bind("<Configure>", lambda _e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas_window = self.canvas.create_window((0, 0), window=self.content, anchor="nw")
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self.canvas_window, width=e.width))
        self.canvas.configure(yscrollcommand=scrollbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        self.canvas.bind_all("<MouseWheel>", lambda e: self.canvas.yview_scroll(int(-e.delta / 120), "units"))

        self._build_report_card()
        self._build_distribution_card()
        self._build_output_card()
        self._build_primary_actions()
        self._build_validation_card()
        self._build_generation_card()

        footer = tk.Frame(self, bg=self.colors["card"], highlightbackground=self.colors["border"], highlightthickness=1)
        footer.pack(fill="x", side="bottom")
        footer_top = tk.Frame(footer, bg=self.colors["card"])
        footer_top.pack(fill="x", padx=16, pady=(7, 3))
        self.progress_status_label = tk.Label(footer_top, text=self.status_text, bg=self.colors["card"], fg=self.colors["text"], font=("Segoe UI Semibold", 9), anchor="w")
        self.progress_status_label.pack(side="left", fill="x", expand=True)
        self.progress_percent_label = tk.Label(footer_top, text="", bg=self.colors["card"], fg=self.colors["muted"], font=("Segoe UI", 9), width=5, anchor="e")
        self.progress_percent_label.pack(side="right")
        about_link = tk.Label(footer_top, text="Про програму", cursor="hand2", bg=self.colors["card"], fg=self.colors["muted"], font=("Segoe UI", 9))
        about_link.pack(side="right", padx=(10, 0))
        about_link.bind("<Button-1>", lambda _event: about(self, self.colors))
        FlatButton(footer_top, self.colors, "Деталі", self.show_technical_log, subtle=True, font=("Segoe UI", 8), padx=9, pady=3).pack(side="right", padx=(8, 0))
        self.progress = ttk.Progressbar(footer, mode="determinate", maximum=100, value=0)
        self.progress.pack(fill="x", padx=16, pady=(0, 9))
        self._update_buttons()

    def _change_theme(self, _value=None) -> None:
        self._apply_theme(self.theme_name.get())

    def _apply_theme(self, selection: str) -> None:
        new_effective = effective_theme(selection)
        new_colors = palette(selection)
        old_colors = self.colors
        if new_effective == self._effective_theme and new_colors == old_colors:
            self._sync_titlebar_theme()
            return
        self.colors = new_colors
        self._effective_theme = new_effective
        set_customtkinter_appearance("System" if selection == "Система" else new_effective)
        self._recolor_widget_tree(self, old_colors, new_colors)
        if hasattr(self, "theme_selector"):
            self.theme_selector["menu"].configure(bg=new_colors["card"], fg=new_colors["text"], activebackground=new_colors["card_alt"], activeforeground=new_colors["text"])
        self.after(50, self._sync_titlebar_theme)

    def _recolor_widget_tree(self, widget, old: dict[str, str], new: dict[str, str]) -> None:
        color_map = {old[key].casefold(): new[key] for key in old if key in new}
        option_names = ("background", "foreground", "activebackground", "activeforeground", "disabledforeground", "highlightbackground", "highlightcolor", "insertbackground", "selectbackground", "selectforeground")
        updates = {}
        for option in option_names:
            try:
                current = widget.cget(option)
            except tk.TclError:
                continue
            if isinstance(current, str) and current.casefold() in color_map:
                updates[option] = color_map[current.casefold()]
        if updates:
            try:
                widget.configure(**updates)
            except tk.TclError:
                pass
        if isinstance(widget, tk.Canvas):
            for item in widget.find_all():
                for option in ("fill", "outline"):
                    try:
                        current = widget.itemcget(item, option)
                        if current.casefold() in color_map:
                            widget.itemconfigure(item, **{option: color_map[current.casefold()]})
                    except tk.TclError:
                        pass
        for child in widget.winfo_children():
            self._recolor_widget_tree(child, old, new)

    def _sync_titlebar_theme(self) -> None:
        try:
            self.update_idletasks()
            if not apply_windows_titlebar_theme(self, self._effective_theme == "dark"):
                self._log("Системна рамка: використано стандартний режим Windows")
        except (tk.TclError, RuntimeError):
            pass

    def _watch_system_theme(self) -> None:
        try:
            if self.theme_name.get() == "Система":
                detected = effective_theme("Система")
                if detected != self._effective_theme:
                    self._apply_theme("Система")
            self.after(3000, self._watch_system_theme)
        except tk.TclError:
            pass

    def _card(self, title: str) -> Card:
        card = Card(self.content, self.colors, title)
        card.pack(fill="x", padx=22, pady=6)
        return card

    def _build_report_card(self) -> None:
        card = self._card("Донесення")
        row = tk.Frame(card, bg=self.colors["card"])
        row.pack(fill="x", padx=16, pady=(0, 14))
        indicator = self.colors["success"] if self.report_path and self.report_path.is_file() else self.colors["muted"]
        self.report_dot = StatusDot(row, indicator, self.colors["card"])
        self.report_dot.pack(side="left", padx=(0, 9))
        info = tk.Frame(row, bg=self.colors["card"])
        info.pack(side="left", fill="x", expand=True)
        name = self.report_path.name if self.report_path else "Не вибрано"
        folder = self._short_folder(self.report_path.parent) if self.report_path else "Оберіть файл .xlsx або .xlsm"
        self.report_name_label = tk.Label(info, text=name, bg=self.colors["card"], fg=self.colors["text"], anchor="w", font=("Segoe UI Semibold", 10))
        self.report_name_label.pack(fill="x")
        self.report_folder_label = tk.Label(info, text=folder, bg=self.colors["card"], fg=self.colors["muted"], anchor="w", font=("Segoe UI", 9))
        self.report_folder_label.pack(fill="x")
        Tooltip(self.report_name_label, lambda: str(self.report_path or ""))
        self.report_clear = FlatButton(row, self.colors, "Очистити", self.clear_report, subtle=True)
        self.report_clear.pack(side="right", padx=(7, 0))
        self.report_button = FlatButton(row, self.colors, "Змінити" if self.report_path else "Обрати", self.choose_report, accent=True)
        self.report_button.pack(side="right")

    def _build_distribution_card(self) -> None:
        card = self._card("Роздатки")
        self.pzp_controls, self.pzp_title_label, self.pzp_summary_label = self._distribution_section(card, "ПЗП", self.pzp_paths, self.add_pzp, self.clear_pzp, lambda: self.show_file_list("Роздатки ПЗП", self.pzp_paths))
        separator = tk.Frame(card, bg=self.colors["border"], height=1)
        separator.pack(fill="x", padx=16, pady=2)
        self.warehouse_controls, self.warehouse_title_label, self.warehouse_summary_label = self._distribution_section(card, "Склад", self.warehouse_paths, self.add_warehouse, self.clear_warehouse, lambda: self.show_file_list("Роздатки складу", self.warehouse_paths))

        separator = tk.Frame(card, bg=self.colors["border"], height=1)
        separator.pack(fill="x", padx=16, pady=2)
        self.other_unit_controls, self.other_unit_title_label, self.other_unit_summary_label = self._distribution_section(
            card, "Інші частини", self.other_unit_paths, self.add_other_unit, self.clear_other_unit,
            lambda: self.show_file_list("Заправка в інших військових частинах", self.other_unit_paths))

    def _distribution_section(self, card, title, paths, add_command, clear_command, view_command):
        frame = tk.Frame(card, bg=self.colors["card"])
        frame.pack(fill="x", padx=16, pady=10)
        info = tk.Frame(frame, bg=self.colors["card"])
        info.pack(side="left", fill="x", expand=True)
        title_label = tk.Label(info, text=f"{title} · {len(paths)} файл(ів)", bg=self.colors["card"], fg=self.colors["text"], anchor="w", font=("Segoe UI Semibold", 10))
        title_label.pack(fill="x")
        summary = ", ".join(path.name for path in paths[:3]) if paths else "Файли не додано"
        if len(paths) > 3:
            summary += f" · та ще {len(paths)-3}"
        label = tk.Label(info, text=summary, bg=self.colors["card"], fg=self.colors["muted"], anchor="w", font=("Segoe UI", 9), wraplength=370, justify="left")
        label.pack(fill="x")
        Tooltip(label, lambda: "\n".join(str(path) for path in paths))
        view = FlatButton(frame, self.colors, "Список", view_command, subtle=True)
        view.pack(side="right", padx=(6, 0))
        clear = FlatButton(frame, self.colors, "Очистити", clear_command, subtle=True)
        clear.pack(side="right", padx=(6, 0))
        add = FlatButton(frame, self.colors, "Додати", add_command, accent=True)
        add.pack(side="right")
        return (add, clear, view), title_label, label

    def _build_output_card(self) -> None:
        card = self._card("Папка результату")
        row = tk.Frame(card, bg=self.colors["card"])
        row.pack(fill="x", padx=16, pady=(0, 14))
        available = bool(self.output_dir and self.output_dir.is_dir())
        self.output_dot = StatusDot(row, self.colors["success"] if available else self.colors["muted"], self.colors["card"])
        self.output_dot.pack(side="left", padx=(0, 9))
        info = tk.Frame(row, bg=self.colors["card"])
        info.pack(side="left", fill="x", expand=True)
        name = self.output_dir.name if self.output_dir else "Не вибрано"
        path = self._short_folder(self.output_dir) if self.output_dir else "Оберіть доступну локальну папку"
        self.output_name_label = tk.Label(info, text=name, bg=self.colors["card"], fg=self.colors["text"], anchor="w", font=("Segoe UI Semibold", 10))
        self.output_name_label.pack(fill="x")
        self.output_folder_label = tk.Label(info, text=path, bg=self.colors["card"], fg=self.colors["muted"], anchor="w", font=("Segoe UI", 9))
        self.output_folder_label.pack(fill="x")
        Tooltip(self.output_name_label, lambda: str(self.output_dir or ""))
        self.output_open = FlatButton(row, self.colors, "Відкрити", self.open_output, subtle=True)
        self.output_open.pack(side="right", padx=(7, 0))
        self.output_button = FlatButton(row, self.colors, "Обрати", self.choose_output, accent=True)
        self.output_button.pack(side="right")

    def _build_primary_actions(self) -> None:
        frame = tk.Frame(self.content, bg=self.colors["bg"])
        frame.pack(fill="x", padx=22, pady=(8, 2))
        self.check_button = FlatButton(frame, self.colors, "Перевірити дані", self.start_check, accent=True, font=("Segoe UI Semibold", 11), pady=11)
        self.check_button.pack(side="left", fill="x", expand=True, padx=(0, 5))
        self.generate_button = FlatButton(frame, self.colors, "Сформувати донесення", self.start_generate, accent=True, font=("Segoe UI Semibold", 11), pady=11)
        self.generate_button.pack(side="left", fill="x", expand=True, padx=(5, 0))

    def _build_validation_card(self) -> None:
        card = self._card("Перевірка даних")
        self.validation_title_label = card.winfo_children()[0]
        self.validation_state_label = tk.Label(card, text="Дані ще не перевірено", bg=self.colors["card"], fg=self.colors["muted"], font=("Segoe UI", 10), wraplength=670, justify="left")
        self.validation_state_label.pack(anchor="w", padx=16)
        self.validation_counts_label = tk.Label(card, text="Проблеми: —   ·   Критичні: —", bg=self.colors["card"], fg=self.colors["muted"], font=("Segoe UI", 9))
        self.validation_counts_label.pack(anchor="w", padx=16, pady=(7, 9))
        actions = tk.Frame(card, bg=self.colors["card"])
        actions.pack(fill="x", padx=16, pady=(0, 14))
        self.validation_details_button = FlatButton(actions, self.colors, "Деталі перевірки", self.show_validation_details, subtle=True)
        self.validation_details_button.pack(side="left")
        self._update_validation_card()

    def _build_generation_card(self) -> None:
        card = self._card("Результат формування")
        self.generation_title_label = card.winfo_children()[0]
        self.generation_state_label = tk.Label(card, text="Донесення ще не сформовано", bg=self.colors["card"], fg=self.colors["muted"], font=("Segoe UI", 10), padx=10, pady=4)
        self.generation_state_label.pack(anchor="w", padx=16)
        actions = tk.Frame(card, bg=self.colors["card"])
        actions.pack(fill="x", padx=16, pady=(0, 14))
        self.open_result_button = FlatButton(actions, self.colors, "Відкрити донесення", self.open_generated_report, accent=True)
        self.open_result_button.pack(side="left")
        self.open_result_folder_button = FlatButton(actions, self.colors, "Відкрити папку", self.open_output, subtle=True)
        self.open_result_folder_button.pack(side="left", padx=7)
        self._update_generation_card()

    def _metrics(self, card, metrics) -> dict[str, tk.Label]:
        grid = tk.Frame(card, bg=self.colors["card"])
        grid.pack(fill="x", padx=12, pady=10)
        labels = {}
        for index, (label, value) in enumerate(metrics):
            tile = tk.Frame(grid, bg=self.colors["card_alt"], padx=8, pady=7)
            tile.grid(row=index // 5, column=index % 5, sticky="nsew", padx=4, pady=4)
            grid.columnconfigure(index % 5, weight=1)
            value_label = tk.Label(tile, text=str(value), bg=self.colors["card_alt"], fg=self.colors["text"], font=("Segoe UI Semibold", 14))
            value_label.pack()
            labels[label] = value_label
            tk.Label(tile, text=label, bg=self.colors["card_alt"], fg=self.colors["muted"], font=("Segoe UI", 8), wraplength=100).pack()
        return labels

    def _short_folder(self, path: Path | None) -> str:
        if not path:
            return ""
        parts = path.parts
        return str(path) if len(parts) <= 3 else f"…\\{parts[-2]}\\{parts[-1]}"

    def _update_report_card(self) -> None:
        selected = bool(self.report_path and self.report_path.is_file())
        self.report_name_label.configure(text=self.report_path.name if self.report_path else "Не вибрано")
        self.report_folder_label.configure(text=self._short_folder(self.report_path.parent) if self.report_path else "Оберіть файл .xlsx або .xlsm")
        self.report_dot.set_color(self.colors["success"] if selected else self.colors["muted"])
        self.report_button.configure(text="Змінити" if self.report_path else "Обрати")

    def _update_distribution_card(self, kind: str) -> None:
        if kind == "other_unit":
            paths = self.other_unit_paths
            summary = ", ".join(path.name for path in paths[:3]) if paths else "Файли не додано"
            if len(paths) > 3:
                summary += f" · та ще {len(paths)-3}"
            self.other_unit_title_label.configure(text=f"Інші частини · {len(paths)} файл(ів)")
            self.other_unit_summary_label.configure(text=summary)
            return
        if kind == "pzp":
            paths, title, title_label, summary_label = self.pzp_paths, "ПЗП", self.pzp_title_label, self.pzp_summary_label
        else:
            paths, title, title_label, summary_label = self.warehouse_paths, "Склад", self.warehouse_title_label, self.warehouse_summary_label
        summary = ", ".join(path.name for path in paths[:3]) if paths else "Файли не додано"
        if len(paths) > 3:
            summary += f" · та ще {len(paths)-3}"
        title_label.configure(text=f"{title} · {len(paths)} файл(ів)")
        summary_label.configure(text=summary)

    def _update_output_card(self) -> None:
        available = bool(self.output_dir and self.output_dir.is_dir())
        self.output_name_label.configure(text=self.output_dir.name if self.output_dir else "Не вибрано")
        self.output_folder_label.configure(text=self._short_folder(self.output_dir) if self.output_dir else "Оберіть доступну локальну папку")
        self.output_dot.set_color(self.colors["success"] if available else self.colors["muted"])

    def _update_validation_card(self) -> None:
        s = self.validation_summary
        state = "normal" if s else "disabled"
        self.validation_details_button.configure(state=state)
        if not s:
            self.validation_title_label.configure(text="Перевірка даних")
            self.validation_state_label.configure(text="Дані ще не перевірено", fg=self.colors["muted"])
            self.validation_counts_label.configure(text="Проблеми: —   ·   Критичні: —")
            self.validation_details_button.configure(text="Деталі перевірки")
            return
        presentation = validation_presentation(s)
        critical = int(presentation["critical"])
        attention = int(presentation["attention"])
        color = self.colors["danger"] if critical else self.colors["warning"] if attention else self.colors["success"]
        self.validation_title_label.configure(text="Перевірка завершена")
        self.validation_details_button.configure(text=str(presentation["button"]))
        self.validation_state_label.configure(text=str(presentation["message"]), fg=color)
        self.validation_counts_label.configure(text=f"Проблеми: {attention + critical}   ·   Критичні: {critical}")

    def _update_generation_card(self) -> None:
        s = self.generation_summary
        state = "normal" if s and s["validation_pass"] else "disabled"
        for button in (self.open_result_button, self.open_result_folder_button):
            button.configure(state=state)
        if not s:
            self.generation_title_label.configure(text="Результат формування")
            self.generation_state_label.configure(text="Донесення ще не сформовано", bg=self.colors["card"], fg=self.colors["muted"])
            return
        passed = s["validation_pass"]
        self.generation_title_label.configure(text="Результат готовий" if passed else "Не вдалося підтвердити результат")
        if passed:
            text = f"Донесення успішно сформовано.\nОпрацьовані роздатки: {len(s.get('processed_files', []))}."
            self.generation_state_label.configure(text=text, bg=self.colors["card"], fg=self.colors["success"])
        else:
            self.generation_state_label.configure(text="Перегляньте деталі перевірки результату.", bg=self.colors["card"], fg=self.colors["danger"])

    def _excel_files(self, multiple=False, allow_legacy=False):
        pattern = "*.xlsx *.xlsm *.xls" if allow_legacy else "*.xlsx *.xlsm"
        options = {"title": "Оберіть Excel-файл", "filetypes": [("Excel", pattern)]}
        return filedialog.askopenfilenames(**options) if multiple else filedialog.askopenfilename(**options)

    def choose_report(self) -> None:
        value = self._excel_files()
        if value:
            self.report_path = Path(value)
            self.invalidate("Файл донесення змінено")

    def clear_report(self) -> None:
        self.report_path = None
        self.invalidate("Вибір донесення очищено")

    def _add_files(self, destination: list[Path]) -> None:
        values = self._excel_files(multiple=True, allow_legacy=True)
        known = {str(path).casefold() for path in destination}
        for value in values:
            if value.casefold() not in known:
                destination.append(Path(value))
                known.add(value.casefold())
        if values:
            self.invalidate("Список роздаток змінено")

    def add_pzp(self): self._add_files(self.pzp_paths)
    def add_warehouse(self): self._add_files(self.warehouse_paths)
    def add_other_unit(self): self._add_files(self.other_unit_paths)
    def clear_other_unit(self): self.other_unit_paths.clear(); self.invalidate("Список інших частин очищено")
    def clear_pzp(self): self.pzp_paths.clear(); self.invalidate("Список ПЗП очищено")
    def clear_warehouse(self): self.warehouse_paths.clear(); self.invalidate("Список складу очищено")

    def choose_output(self) -> None:
        value = filedialog.askdirectory(title="Оберіть папку результату")
        if value:
            self.output_dir = Path(value)
            self.invalidate("Папку результату змінено")

    def invalidate(self, reason="Вибір змінено") -> None:
        self.verified = False
        self.validation_summary = None
        self.generation_summary = None
        self._log(reason + ". Потрібна повторна перевірка.")
        self._update_report_card()
        self._update_distribution_card("pzp")
        self._update_distribution_card("warehouse")
        self._update_distribution_card("other_unit")
        self._update_output_card()
        self._update_validation_card()
        self._update_generation_card()
        self._set_status(self.status_text)
        self._update_buttons()

    def _inputs_valid(self) -> bool:
        try:
            self._paths()
            return True
        except Exception:
            return False

    def _update_buttons(self) -> None:
        picker_state = "disabled" if self.busy else "normal"
        for button in (self.report_button, self.report_clear, self.output_button, self.output_open, *self.pzp_controls, *self.warehouse_controls, *self.other_unit_controls):
            button.configure(state=picker_state)
        self.check_button.configure(state="normal" if not self.busy and self._inputs_valid() else "disabled")
        self.generate_button.configure(state="normal" if self.verified and not self.busy else "disabled")
        self.output_open.configure(state="normal" if not self.busy and self.output_dir and self.output_dir.is_dir() else "disabled")

    def _paths(self):
        if self.report_path is None:
            raise ValueError("Оберіть файл донесення.")
        if self.output_dir is None:
            raise ValueError("Оберіть папку результату.")
        validate_inputs(self.report_path, self.pzp_paths, self.warehouse_paths, self.output_dir, self.other_unit_paths)
        return self.report_path, list(self.pzp_paths), list(self.warehouse_paths), self.output_dir, list(self.other_unit_paths)

    def _start(self, stage: str, worker) -> None:
        try:
            args = self._paths()
        except Exception as error:
            self._show_error(error)
            return
        self.busy = True
        self.status_text = stage
        self._log(stage)
        self._apply_progress(ProgressUpdate.indeterminate(stage))
        self._update_buttons()
        threading.Thread(target=self._worker, args=(worker, args), daemon=True).start()

    def _worker(self, worker, args) -> None:
        try:
            result = worker(*args, progress_callback=self._queue_progress)
        except Exception as error:
            self.after(0, self._finish_error, error)
        else:
            self.after(0, self._finish_success, worker, result)

    def _queue_progress(self, update: ProgressUpdate) -> None:
        self.after(0, self._apply_progress, update)

    def _apply_progress(self, update: ProgressUpdate) -> None:
        self.progress.stop()
        self.status_text = update.message
        self.progress_status_label.configure(text=update.message)
        percentage = update.percentage
        if update.state == "indeterminate":
            self.progress.configure(mode="indeterminate", maximum=100, value=0)
            self.progress_percent_label.configure(text="")
            self.progress.start(12)
        elif update.state in {"determinate", "completed"}:
            self.progress.configure(mode="determinate", maximum=100, value=percentage or 0)
            self.progress_percent_label.configure(text=f"{percentage}%" if percentage is not None else "")
        else:
            self.progress.configure(mode="determinate", maximum=100, value=0)
            self.progress_percent_label.configure(text="")

    def start_check(self) -> None:
        self.verified = False
        self._start("Перевірка файлів…", check_files)

    def start_generate(self) -> None:
        row_errors = (self.validation_summary or {}).get("row_errors", 0)
        if row_errors:
            text = (f"Виявлено {row_errors} проблемних записів.\nВони не можуть бути автоматично зіставлені та будуть пропущені.\nІнші коректні записи буде перенесено.\n\nПродовжити формування?")
            if not modal(self, self.colors, "Проблемні записи", text, confirm=True):
                self._set_status("Формування скасовано")
                return
        self._start("Формування донесення…", generate)

    def _finish_success(self, worker, result) -> None:
        self.busy = False
        if worker is check_files:
            self.validation_summary = result
            self.verified = formation_allowed(result)
            self._log(f"Перевірка: ROW_ERROR={result['row_errors']}, BLOCKING_ERROR={result['blocking_errors']}")
            self._set_status("Перевірка завершена")
            self._update_validation_card()
            self._update_generation_card()
            self._update_buttons()
            self._apply_progress(ProgressUpdate.completed("Перевірку завершено", blocked=not self.verified))
            if result["blocking_errors"]:
                modal(self, self.colors, "Критична помилка", blocking_validation_message(result))
        else:
            self.generation_summary = result
            self._log(f"Формування: written={result['written']}, consumption_written={result['consumption_written']}, consumption_conflicts={result['consumption_conflict_nonzero']}, validation={result['validation_pass']}")
            self._set_status("Завершено" if result["validation_pass"] else "Validation не пройдено")
            self._update_generation_card()
            self._update_buttons()
            self._apply_progress(ProgressUpdate.completed("Готово") if result["validation_pass"] else ProgressUpdate.failed())
            if not result["validation_pass"]:
                modal(self, self.colors, "Помилка перевірки результату", "Донесення не позначено як успішно сформоване. Перегляньте validation_report.txt.")

            if result.get("processed_warning"):
                modal(self, self.colors, "Попередження", result["processed_warning"])

    def _finish_error(self, error: Exception) -> None:
        self.busy = False
        self.verified = False
        self._apply_progress(ProgressUpdate.failed())
        self._show_error(error)
        self._update_buttons()

    def _show_error(self, error: Exception) -> None:
        if isinstance(error, PermissionError):
            text = "Не вдалося зберегти файл. Можливо, він відкритий у Microsoft Excel або немає прав на запис."
        elif isinstance(error, InvalidFileException):
            text = "Excel-файл пошкоджений або має непідтримуваний формат."
        elif isinstance(error, KeyError):
            text = "У вибраному файлі не знайдено потрібний аркуш."
        elif isinstance(error, FileExistsError):
            text = "Результат уже існує. Оберіть іншу папку або перемістіть попередній результат."
        elif "заголов" in str(error).casefold() or "структур" in str(error).casefold():
            text = "Не вдалося визначити структуру таблиці. Перевірте правильність вибраного файлу."
        else:
            text = str(error) or "Невідома помилка."
        self._log("ПОМИЛКА: " + text)
        self._apply_progress(ProgressUpdate.failed())
        modal(self, self.colors, "Помилка", text)

    def _set_status(self, text: str) -> None:
        self.status_text = text
        if hasattr(self, "progress_status_label"):
            self.progress_status_label.configure(text=text)

    def _log(self, text: str) -> None:
        self.technical_log.append(text)
        self.status_text = text

    def show_file_list(self, title: str, paths: list[Path]) -> None:
        modal(self, self.colors, title, f"Вибрано файлів: {len(paths)}", details=[str(path) for path in paths] or ["Файли не вибрано"])

    def show_validation_details(self) -> None:
        if not self.validation_summary:
            return
        initial_filter = "CRITICAL" if critical_issue_count(self.validation_summary) else "ALL"
        validation_details_dialog(
            self,
            self.colors,
            self.validation_summary,
            self.export_current_validation_report,
            initial_filter=initial_filter,
        )

    def export_current_validation_report(self) -> Path:
        if not self.validation_summary or not self.output_dir:
            raise ValueError("Спочатку виконайте локальну перевірку та оберіть папку результату.")
        path = export_validation_report(self.validation_summary.get("issues", []), self.output_dir)
        self._log(f"Експортовано звіт перевірки: {path.name}")
        return path

    def show_technical_log(self) -> None:
        modal(self, self.colors, "Технічний журнал", "Події поточного сеансу", details=self.technical_log or ["Подій ще немає"])

    def open_file(self, name: str) -> None:
        if self.output_dir:
            path = self.output_dir / name
            if path.exists():
                os.startfile(path)
            else:
                modal(self, self.colors, "Файл не знайдено", f"Файл ще не створено:\n{path}")

    def open_output(self) -> None:
        if self.output_dir and self.output_dir.is_dir():
            os.startfile(self.output_dir)

    def open_generated_report(self) -> None:
        if self.generation_summary and Path(self.generation_summary["output_file"]).exists():
            os.startfile(self.generation_summary["output_file"])

    def open_generated_log(self) -> None:
        if self.generation_summary and Path(self.generation_summary["log_file"]).exists():
            os.startfile(self.generation_summary["log_file"])


def main() -> None:
    FuelReportApp().mainloop()


if __name__ == "__main__":
    main()
