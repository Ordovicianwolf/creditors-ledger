"""Reusable UI pieces in the navy theme."""
from datetime import datetime
import tkinter as tk
from tkinter import ttk

import customtkinter as ctk

from . import theme as T


def ui_scale(widget) -> float:
    """CustomTkinter scales its own widgets for high-DPI screens (Surface = 200%); plain ttk
    widgets such as the Treeview don't, so pixel sizes for those go through this factor."""
    try:
        return ctk.ScalingTracker.get_widget_scaling(widget)
    except Exception:
        return 1.0


def tkfont(root, size=13, weight="normal"):
    """Font for plain tk/ttk widgets in pixels, scaled like CTk's own. Point sizes don't follow
    CTk's DPI scaling on Windows, which left table text tiny on a 200% screen (Surface)."""
    return (T.FONT, -int(round(size * ui_scale(root))), weight)


def style_treeview(root):
    k = ui_scale(root)
    s = ttk.Style(root)
    s.theme_use("clam")
    s.configure("Navy.Treeview", background=T.NAVY_CARD, fieldbackground=T.NAVY_CARD,
                foreground=T.TEXT, rowheight=int(34 * k), borderwidth=0, font=tkfont(root, 14))
    s.configure("Navy.Treeview.Heading", background=T.NAVY_SIDE, foreground=T.MUTED,
                relief="flat", font=tkfont(root, 13, "bold"), padding=(int(10 * k), int(8 * k)))
    s.map("Navy.Treeview.Heading", background=[("active", T.NAVY_CARD_2)])
    s.map("Navy.Treeview", background=[("selected", T.ACCENT)], foreground=[("selected", "#ffffff")])
    s.layout("Navy.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])


class DataTable(ctk.CTkFrame):
    """Treeview with columns spec [(key, heading, width, 'w'|'e')]. Numbers right-aligned.
    Click a heading to sort. rows: list of dicts; each row may carry '_tag' (good/warn/bad/muted/bold)."""

    def __init__(self, master, columns, height=12, on_select=None, selectmode="browse",
                 empty="Nothing here yet.", **kw):
        super().__init__(master, fg_color=T.NAVY_CARD, corner_radius=12, **kw)
        self.columns = columns
        k = ui_scale(self)
        self.tree = ttk.Treeview(self, columns=[c[0] for c in columns], show="headings",
                                 style="Navy.Treeview", height=height, selectmode=selectmode)
        for key, head, width, anchor in columns:
            self.tree.heading(key, text=head, anchor=anchor, command=lambda k=key: self._sort(k))
            self.tree.column(key, width=int(width * k), minwidth=int(40 * k), anchor=anchor, stretch=False)
        self._need = {}
        self.tree.bind("<Configure>", lambda e: self._fit(e.width))
        sb = ctk.CTkScrollbar(self, orientation="vertical", command=self.tree.yview,
                              button_color=T.EDGE, button_hover_color=T.ACCENT)
        xb = ctk.CTkScrollbar(self, orientation="horizontal", command=self.tree.xview,
                              button_color=T.EDGE, button_hover_color=T.ACCENT, height=12)
        self.tree.configure(yscrollcommand=sb.set, xscrollcommand=xb.set)
        self.grid_rowconfigure(0, weight=1); self.grid_columnconfigure(0, weight=1)
        self.tree.grid(row=0, column=0, sticky="nsew", padx=(8, 0), pady=(8, 0))
        sb.grid(row=0, column=1, sticky="ns", padx=(2, 4), pady=8)
        xb.grid(row=1, column=0, sticky="ew", padx=8, pady=(0, 4))
        for tag, colour in (("good", T.GOOD), ("warn", T.WARN), ("bad", T.BAD), ("muted", T.MUTED)):
            self.tree.tag_configure(tag, foreground=colour)
        self.tree.tag_configure("bold", font=tkfont(self, 14, "bold"))
        self.tree.tag_configure("alt", background="#17305b")
        self._rows, self._footer, self._sort_desc = [], [], {}
        self.empty = ctk.CTkLabel(self, text=empty, text_color=T.MUTED, font=T.font(12), fg_color=T.NAVY_CARD)
        if on_select:
            self.tree.bind("<<TreeviewSelect>>", lambda e: on_select(self.selected()))

    def load(self, rows, footer=None):
        """rows sort when a heading is clicked; footer rows (totals) always stay at the bottom."""
        self._rows = list(rows)
        if footer is not None:
            self._footer = list(footer)
        self.tree.delete(*self.tree.get_children())
        for i, r in enumerate(self._rows + self._footer):
            vals = [self._fmt(r.get(c[0]), c[3]) for c in self.columns]
            tags = [t for t in (r.get("_tag"),) if t] + (["alt"] if i % 2 else [])
            self.tree.insert("", "end", iid=str(i), values=vals, tags=tags)
        if self._rows:
            self.empty.place_forget()
        else:
            self.empty.place(relx=0.5, rely=0.55, anchor="center")
        self._measure()
        self._fit(self.tree.winfo_width())

    def _measure(self):
        """Width each number column needs for its widest value (or heading)."""
        import tkinter.font as tkf
        body = tkf.Font(root=self, font=tkfont(self, 14))
        head = tkf.Font(root=self, font=tkfont(self, 13, "bold"))
        pad = int(16 * ui_scale(self))
        for i, (key, title, _, anchor) in enumerate(self.columns):
            if anchor != "e":
                continue
            vals = {self._fmt(r.get(key), anchor) for r in self._rows + self._footer}
            self._need[key] = max([head.measure(title) + int(14 * ui_scale(self))]   # heading has its own padding
                                  + [body.measure(v) for v in vals]) + pad

    def _fit(self, avail):
        """Fit the columns to the table's width: number columns get what their figures need, text
        columns (names) share the rest. Only when even that can't fit does sideways scrolling start."""
        if avail < 50:
            return
        k = ui_scale(self)
        if not self._need and self._rows == []:
            self._measure()
        nums = {c[0]: self._need.get(c[0], int(c[2] * k)) for c in self.columns if c[3] == "e"}
        texts = [c for c in self.columns if c[3] != "e"]
        left = avail - sum(nums.values()) - 4
        base = sum(int(c[2] * k) for c in texts) or 1
        for key, w in nums.items():
            self.tree.column(key, width=w)
        for key, _, width, _ in texts:
            share = int(width * k) * left // base
            self.tree.column(key, width=max(int(160 * k), share))
        if left < int(160 * k) * len(texts):   # still too wide: make room by narrowing the menu, once
            shell = self.winfo_toplevel()
            if getattr(shell, "auto_collapse", False) and not shell.collapsed:
                shell.auto_collapse = False
                shell.after_idle(lambda: shell.set_collapsed(True))

    @staticmethod
    def _fmt(v, anchor):
        if isinstance(v, float) and anchor == "e":
            return T.money(v)
        if isinstance(v, int) and not isinstance(v, bool):
            return f"{v:,}"
        return "" if v is None else str(v)

    def selected(self):
        """Selected data rows (a total row is never returned)."""
        return [self._rows[int(i)] for i in self.tree.selection() if int(i) < len(self._rows)]

    def rows(self):
        """What the table shows, in its current order, totals last (for Excel export)."""
        return self._rows + self._footer

    @staticmethod
    def _sort_key(v):
        if isinstance(v, str):
            try:   # dates shown as 05-Mar-2026 sort as dates, not alphabetically
                return (0, datetime.strptime(v.strip(), "%d-%b-%Y").toordinal(), "")
            except ValueError:
                return (1, 0, v.lower())
        return (0, v, "")

    def _sort(self, key):
        # first click: names and dates A-Z / oldest first, amounts largest first; next click flips it
        numeric = any(c[0] == key and c[3] == "e" for c in self.columns)
        desc = not self._sort_desc[key] if key in self._sort_desc else numeric
        self._sort_desc[key] = desc
        filled = [r for r in self._rows if r.get(key) not in (None, "")]
        blank = [r for r in self._rows if r.get(key) in (None, "")]   # blanks stay last either way
        self.load(sorted(filled, key=lambda r: self._sort_key(r.get(key)), reverse=desc) + blank)


class Card(ctk.CTkFrame):
    """Rounded panel with a title row (title, optional count badge, optional buttons on the right).
    Put content in card.body."""

    def __init__(self, master, title, subtitle="", **kw):
        super().__init__(master, fg_color=T.NAVY_CARD, corner_radius=14, border_width=1, border_color=T.EDGE, **kw)
        head = ctk.CTkFrame(self, fg_color="transparent"); head.pack(fill="x", padx=16, pady=(12, 6))
        left = ctk.CTkFrame(head, fg_color="transparent"); left.pack(side="left")
        row = ctk.CTkFrame(left, fg_color="transparent"); row.pack(anchor="w")
        ctk.CTkLabel(row, text=title, font=T.font(14, "bold"), text_color=T.TEXT).pack(side="left")
        self.badge = ctk.CTkLabel(row, text="", font=T.font(11, "bold"), text_color=T.NAVY_BG,
                                  fg_color=T.WARN, corner_radius=9, height=20)
        if subtitle:
            ctk.CTkLabel(left, text=subtitle, font=T.font(11), text_color=T.MUTED).pack(anchor="w")
        self.actions = ctk.CTkFrame(head, fg_color="transparent"); self.actions.pack(side="right")
        self.body = ctk.CTkFrame(self, fg_color="transparent"); self.body.pack(fill="both", expand=True, padx=8, pady=(0, 8))

    def set_badge(self, text, colour=None):
        if text:
            self.badge.configure(text=f"  {text}  ", fg_color=colour or T.WARN)
            self.badge.pack(side="left", padx=10)
        else:
            self.badge.pack_forget()


class Kpi(ctk.CTkFrame):
    def __init__(self, master, label, value="", colour=None, **kw):
        super().__init__(master, fg_color=T.NAVY_CARD, corner_radius=14, border_width=1, border_color=T.EDGE, **kw)
        ctk.CTkLabel(self, text=label.upper(), text_color=T.MUTED, font=T.font(11, "bold")).pack(anchor="w", padx=16, pady=(12, 0))
        self.val = ctk.CTkLabel(self, text=value, text_color=colour or T.TEXT, font=T.font(22, "bold"))
        self.val.pack(anchor="w", padx=16, pady=(0, 12))

    def set(self, value, colour=None):
        self.val.configure(text=value)
        if colour:
            self.val.configure(text_color=colour)


def button(master, text, command, primary=True, tip=None, **kw):
    b = ctk.CTkButton(master, text=text, command=command, corner_radius=10, height=34,
                      font=T.font(12, "bold"),
                      fg_color=T.ACCENT if primary else T.NAVY_CARD_2,
                      hover_color=T.ACCENT_HOVER if primary else T.EDGE,
                      border_width=0 if primary else 1, border_color=T.EDGE, **kw)
    if tip:
        Tooltip(b, tip)
    return b


class Tooltip:
    """Small note that appears when the mouse rests on a widget for half a second."""

    def __init__(self, widget, text, delay=500):
        self.widget, self.text, self.delay, self.tip, self.job = widget, text, delay, None, None
        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self._hide, add="+")
        widget.bind("<ButtonPress>", self._hide, add="+")

    def _schedule(self, _e=None):
        self._hide()
        self.job = self.widget.after(self.delay, self._show)

    def _show(self):
        x = self.widget.winfo_rootx()
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        self.tip = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        tw.configure(bg=T.EDGE)
        tk.Label(tw, text=self.text, justify="left", bg=T.NAVY_CARD_2, fg=T.TEXT, font=tkfont(self.widget, 13),
                 wraplength=int(360 * ui_scale(self.widget)), padx=10, pady=6).pack(padx=1, pady=1)

    def _hide(self, _e=None):
        if self.job:
            self.widget.after_cancel(self.job); self.job = None
        if self.tip:
            self.tip.destroy(); self.tip = None


def toast(root, text, kind="good", ms=3500):
    colour = {"good": T.GOOD, "warn": T.WARN, "bad": T.BAD}[kind]
    f = ctk.CTkFrame(root, fg_color=T.NAVY_CARD_2, corner_radius=10, border_width=1, border_color=colour)
    ctk.CTkLabel(f, text=text, text_color=T.TEXT, font=T.font(12), wraplength=520, justify="left").pack(padx=16, pady=10)
    f.place(relx=0.99, rely=0.98, anchor="se")
    root.after(ms, f.destroy)


class AppShell(ctk.CTk):
    """Window with a left sidebar. Register pages with add_page(name, icon, factory);
    factory(parent, app) returns a frame with an optional refresh() method."""

    def __init__(self, title, subtitle="", size="1280x800"):
        T.apply()
        super().__init__(fg_color=T.NAVY_BG)
        self.title(title)
        self.geometry(size)
        self.minsize(1000, 640)
        style_treeview(self)

        self.side = ctk.CTkFrame(self, fg_color=T.NAVY_SIDE, corner_radius=0, width=220)
        self.side.pack(side="left", fill="y")
        self.side.pack_propagate(False)
        self.toggle = ctk.CTkButton(self.side, text="\u00ab", width=34, height=28, corner_radius=8,
                                    font=T.font(14, "bold"), fg_color="transparent", hover_color=T.NAVY_CARD,
                                    text_color=T.MUTED, command=self.toggle_side)
        self.toggle.pack(anchor="e", padx=10, pady=(10, 0))
        Tooltip(self.toggle, "Hide or show the menu names, for more room on small screens")
        self.brand = ctk.CTkFrame(self.side, fg_color="transparent")
        self.brand.pack(fill="x", padx=18, pady=(4, 18))
        ctk.CTkLabel(self.brand, text=title, font=T.font(17, "bold"), text_color=T.TEXT,
                     wraplength=180, justify="left").pack(anchor="w")
        if subtitle:
            ctk.CTkLabel(self.brand, text=subtitle, font=T.font(11), text_color=T.MUTED).pack(anchor="w")
        self.nav = ctk.CTkFrame(self.side, fg_color="transparent"); self.nav.pack(fill="x")

        self.body = ctk.CTkFrame(self, fg_color=T.NAVY_BG, corner_radius=0)
        self.body.pack(side="left", fill="both", expand=True)
        self.pages, self.navbtns, self.icons, self.current = {}, {}, {}, None
        self.collapsed, self.prefs_file, self.auto_collapse = False, None, True
        self.footer = ctk.CTkLabel(self.side, text="", font=T.font(10), text_color=T.MUTED, justify="left", wraplength=190)
        self.footer.pack(side="bottom", anchor="w", padx=18, pady=14)

    def add_page(self, name, icon, factory):
        b = ctk.CTkButton(self.nav, text=f"  {icon}   {name}", anchor="w", height=38, corner_radius=10,
                          font=T.font(13), fg_color="transparent", hover_color=T.NAVY_CARD,
                          text_color=T.MUTED, command=lambda: self.show(name))
        b.pack(fill="x", padx=10, pady=2)
        Tooltip(b, name)
        self.navbtns[name], self.icons[name] = b, icon
        self.pages[name] = factory
        if self.collapsed:
            self.set_collapsed(True)

    def set_collapsed(self, on):
        """Narrow sidebar: icons only, so wide tables (age analysis) get the room."""
        self.collapsed = on
        self.side.configure(width=64 if on else 220)
        self.toggle.configure(text="\u00bb" if on else "\u00ab")
        if on:
            self.brand.pack_forget(); self.footer.pack_forget()
            self.toggle.pack_configure(anchor="center", padx=0)
        else:
            self.toggle.pack_configure(anchor="e", padx=10)
            self.brand.pack(fill="x", padx=18, pady=(4, 18), before=self.nav)
            self.footer.pack(side="bottom", anchor="w", padx=18, pady=14)
        for n, b in self.navbtns.items():
            b.configure(text=self.icons[n] if on else f"  {self.icons[n]}   {n}", anchor="center" if on else "w")
            b.pack_configure(padx=8 if on else 10)

    def toggle_side(self):
        self.auto_collapse = False   # the user chose: leave it as they set it
        self.set_collapsed(not self.collapsed)
        if self.prefs_file:
            try:
                import json
                self.prefs_file.write_text(json.dumps({"sidebar_collapsed": self.collapsed}))
            except OSError:
                pass

    def load_prefs(self, path):
        """Remember the sidebar choice between runs (a small ui.json beside the data)."""
        import json
        self.prefs_file = path
        try:
            choice = json.loads(path.read_text()).get("sidebar_collapsed")
        except (OSError, ValueError):
            return
        self.auto_collapse = False
        if choice:
            self.set_collapsed(True)

    def show(self, name):
        if self.current is not None:
            self.current.destroy()
        for n, b in self.navbtns.items():
            b.configure(fg_color=T.ACCENT if n == name else "transparent",
                        text_color="#ffffff" if n == name else T.MUTED)
        self.current = self.pages[name](self.body, self)
        self.current.pack(fill="both", expand=True, padx=24, pady=20)
        self.current_name = name


def page_header(master, title, subtitle=""):
    h = ctk.CTkFrame(master, fg_color="transparent")
    h.pack(fill="x", pady=(0, 14))
    ctk.CTkLabel(h, text=title, font=T.font(22, "bold"), text_color=T.TEXT).pack(anchor="w")
    if subtitle:
        ctk.CTkLabel(h, text=subtitle, font=T.font(12), text_color=T.MUTED).pack(anchor="w")
    return h
