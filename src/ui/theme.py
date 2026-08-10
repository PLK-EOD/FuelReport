"""Local GUI palettes and safe Windows system-theme integration."""

from __future__ import annotations

import ctypes
import sys
from ctypes import wintypes


LIGHT_PALETTE = {
    "bg": "#EEF2F7", "card": "#F8FAFC", "card_alt": "#E8EDF4",
    "text": "#172033", "muted": "#64748B", "border": "#CBD5E1",
    "accent": "#2563EB", "accent_hover": "#1D4ED8", "success": "#16A34A",
    "warning": "#D97706", "danger": "#DC2626", "button": "#DCE4EE",
}

DARK_PALETTE = {
    "bg": "#0B1220", "card": "#172033", "card_alt": "#202B40",
    "text": "#F1F5F9", "muted": "#9CA3AF", "border": "#334155",
    "accent": "#3B82F6", "accent_hover": "#2563EB", "success": "#22C55E",
    "warning": "#F59E0B", "danger": "#F87171", "button": "#344158",
}

THEMES = {"Світла": LIGHT_PALETTE, "Темна": DARK_PALETTE}


def detect_windows_theme() -> str:
    """Return ``dark`` or ``light`` without modifying the Windows registry."""
    if sys.platform != "win32":
        return "light"
    try:
        import winreg

        path = r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as key:
            value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
        return "dark" if int(value) == 0 else "light"
    except (OSError, ValueError, TypeError, ImportError):
        return "light"


def effective_theme(selection: str) -> str:
    if selection == "Темна":
        return "dark"
    if selection == "Світла":
        return "light"
    return detect_windows_theme()


def palette(selection: str) -> dict[str, str]:
    return dict(DARK_PALETTE if effective_theme(selection) == "dark" else LIGHT_PALETTE)


def set_customtkinter_appearance(mode: str) -> None:
    """Synchronize CustomTkinter when available; tkinter remains a safe fallback."""
    try:
        import customtkinter

        customtkinter.set_appearance_mode(mode.capitalize())
    except (ImportError, AttributeError, RuntimeError):
        pass


def apply_windows_titlebar_theme(window, is_dark: bool) -> bool:
    """Best-effort Windows 10/11 title-bar theming; never blocks GUI startup."""
    if sys.platform != "win32":
        return False
    try:
        dwmapi = ctypes.WinDLL("dwmapi", use_last_error=True)
        setter = getattr(dwmapi, "DwmSetWindowAttribute", None)
        if setter is None:
            return False
        setter.argtypes = (wintypes.HWND, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD)
        setter.restype = ctypes.c_long
        raw_hwnd = int(window.winfo_id())
        hwnd_value = raw_hwnd
        try:
            parent_hwnd = int(ctypes.windll.user32.GetParent(raw_hwnd) or 0)
            if parent_hwnd:
                hwnd_value = parent_hwnd
        except (OSError, AttributeError, TypeError, ValueError):
            pass
        hwnd = wintypes.HWND(hwnd_value)
        enabled = wintypes.BOOL(1 if is_dark else 0)
        for attribute in (20, 19):
            result = setter(hwnd, attribute, ctypes.byref(enabled), ctypes.sizeof(enabled))
            if result == 0:
                return True
    except (OSError, AttributeError, TypeError, ValueError, ctypes.ArgumentError):
        return False
    return False
