"""Colours and fonts. One place to change the look of every tool built from this template."""
import customtkinter as ctk

NAVY_BG = "#0b1730"      # window background
NAVY_SIDE = "#081228"    # sidebar
NAVY_CARD = "#142a50"    # panels / cards
NAVY_CARD_2 = "#1b3463"  # hover, alternate rows
EDGE = "#24406f"         # thin borders
ACCENT = "#2563eb"       # primary blue
ACCENT_HOVER = "#1d4ed8"
TEXT = "#e6edf8"
MUTED = "#8ea3c4"
GOOD = "#34d399"
WARN = "#fbbf24"
BAD = "#f87171"

FONT = "Segoe UI"        # Windows default; Tk falls back silently elsewhere


def apply():
    ctk.set_appearance_mode("dark")
    ctk.set_default_color_theme("blue")


def font(size=13, weight="normal"):
    return ctk.CTkFont(family=FONT, size=size, weight=weight)


def money(x):
    """1234567.5 -> '1,234,567.50'; negatives in brackets like accountants read them."""
    if x is None:
        return ""
    x = round(float(x), 2)
    s = f"{abs(x):,.2f}"
    return f"({s})" if x < 0 else s
