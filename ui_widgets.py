"""Custom Tk widgets for the CUCMProvisioner dashboard: themes, rounded
cards, pill buttons, KPI tiles, a progress ring and step badges."""

import tkinter as tk

FONT = "Segoe UI"
FONT_SEMI = "Segoe UI Semibold"

THEMES = {
    "light": {
        "bg": "#F4F6FB", "card": "#FFFFFF", "border": "#E3E8F0", "text": "#1B2333",
        "muted": "#6B7280", "faint": "#9AA3AF", "stripe": "#F8FAFD", "select": "#DCEBFF",
        "side": "#0F1B33", "side2": "#17264A", "side_text": "#E8EDF7", "side_muted": "#8E9BB8",
        "field": "#1E2F55", "head": "#EEF2F8",
        "primary": "#0E9F9A", "primary_hover": "#0B8580", "accent": "#3B82F6",
        "ok": "#16A34A", "warn": "#D97706", "bad": "#DC2626", "info": "#2563EB", "pending": "#94A3B8",
        "ok_bg": "#EAF7EE", "warn_bg": "#FFF6E5", "bad_bg": "#FDECEC",
        "log_bg": "#FBFCFE",
    },
    "dark": {
        "bg": "#0B1220", "card": "#131C2E", "border": "#22304A", "text": "#E6EBF5",
        "muted": "#97A3BA", "faint": "#5D6B85", "stripe": "#162034", "select": "#1E3A66",
        "side": "#070D19", "side2": "#101A2E", "side_text": "#E8EDF7", "side_muted": "#7F8BA6",
        "field": "#1A2742", "head": "#18233A",
        "primary": "#14B8A6", "primary_hover": "#0D9488", "accent": "#60A5FA",
        "ok": "#22C55E", "warn": "#F59E0B", "bad": "#F87171", "info": "#60A5FA", "pending": "#64748B",
        "ok_bg": "#11291C", "warn_bg": "#2E2310", "bad_bg": "#341618",
        "log_bg": "#0F1727",
    },
}


def rounded_rect(canvas, x1, y1, x2, y2, r, **kw):
    r = max(0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2,
           x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return canvas.create_polygon(pts, smooth=True, **kw)


class Card(tk.Canvas):
    """Rounded card. Put widgets in .body (a Frame that fills the card)."""

    def __init__(self, parent, T, radius=14, pad=14, fill=None, outline=None, **kw):
        bg = parent.cget("bg")
        super().__init__(parent, bg=bg, highlightthickness=0, bd=0, **kw)
        self.T, self.radius, self.pad = T, radius, pad
        self._fixed = False
        self.fill = fill or T["card"]
        self.outline = outline or T["border"]
        self.body = tk.Frame(self, bg=self.fill)
        self._win = self.create_window(pad, pad, anchor="nw", window=self.body)
        self.bind("<Configure>", self._redraw)
        self.body.bind("<Configure>", self._fit)

    def _redraw(self, _e=None):
        self.delete("bgshape")
        w, h = self.winfo_width(), self.winfo_height()
        rounded_rect(self, 1, 1, w - 2, h - 2, self.radius, fill=self.fill, outline=self.outline,
                     tags="bgshape")
        self.tag_lower("bgshape")
        self.itemconfigure(self._win, width=max(1, w - 2 * self.pad))
        if self._fixed:
            self.itemconfigure(self._win, height=max(1, h - 2 * self.pad))

    def _fit(self, _e=None):
        if not self._fixed:
            need = self.body.winfo_reqheight() + 2 * self.pad
            if abs(int(float(self.cget("height"))) - need) > 1:
                self.configure(height=need)

    def fixed(self):
        """Let the card be sized by its packer (body stretches to fill)."""
        self._fixed = True
        return self


class PillButton(tk.Canvas):
    """Rounded button with hover. kind: primary | secondary | danger | ghost | side."""

    def __init__(self, parent, T, text, command=None, kind="secondary", icon="", width=None,
                 height=34, font_size=10):
        bg = parent.cget("bg")
        self.T, self.kind, self.command = T, kind, command
        self.text = (f"{icon}  {text}" if icon else text)
        self.font = (FONT_SEMI, font_size)
        tmp = tk.Label(parent, text=self.text, font=self.font)
        w = width or tmp.winfo_reqwidth() + 30
        tmp.destroy()
        super().__init__(parent, width=w, height=height, bg=bg, highlightthickness=0, bd=0,
                         cursor="hand2")
        self.state = "normal"
        self.hover = False
        self.bind("<Enter>", lambda e: self._set_hover(True))
        self.bind("<Leave>", lambda e: self._set_hover(False))
        self.bind("<ButtonRelease-1>", self._click)
        self.bind("<Configure>", lambda e: self._draw())
        self._draw()

    def _colors(self):
        T = self.T
        if self.state == "disabled":
            if self.kind == "side":
                return T["side2"], T["side_muted"], ""
            if self.kind in ("primary", "danger"):
                return T["border"], T["faint"], ""
            return self.cget("bg"), T["faint"], T["border"]
        k = self.kind
        if k == "primary":
            return (T["primary_hover"] if self.hover else T["primary"]), "#FFFFFF", ""
        if k == "danger":
            return ("#B91C1C" if self.hover else T["bad"]), "#FFFFFF", ""
        if k == "side":
            return (T["field"] if self.hover else T["side2"]), T["side_text"], T["field"]
        if k == "ghost":
            return (T["head"] if self.hover else self.cget("bg")), T["text"], ""
        return (T["head"] if self.hover else T["card"]), T["text"], T["border"]

    def _draw(self):
        self.delete("all")
        fill, fg, outline = self._colors()
        w, h = self.winfo_width(), self.winfo_height()
        if w <= 1:
            w, h = int(self.cget("width")), int(self.cget("height"))
        rounded_rect(self, 1, 1, w - 2, h - 2, h / 2 - 1, fill=fill, outline=outline or fill)
        self.create_text(w / 2, h / 2, text=self.text, fill=fg, font=self.font)
        self.configure(cursor="hand2" if self.state == "normal" else "arrow")

    def _set_hover(self, v):
        self.hover = v
        self._draw()

    def _click(self, _e):
        if self.state == "normal" and self.command and self.hover:
            self.command()

    def config(self, **kw):           # keep b.config(state=...) working
        if "state" in kw:
            self.state = kw.pop("state")
            self._draw()
        if "text" in kw:
            self.text = kw.pop("text")
            self._draw()
        if kw:
            super().config(**kw)

    configure = config


class KpiTile(Card):
    def __init__(self, parent, T, title, icon, color):
        super().__init__(parent, T, radius=14, pad=12, width=150, height=72)
        self.color = color
        b = self.body
        badge = tk.Canvas(b, width=40, height=40, bg=self.fill, highlightthickness=0)
        rounded_rect(badge, 1, 1, 39, 39, 12, fill=color, outline=color)
        badge.create_text(20, 20, text=icon, fill="#FFFFFF", font=(FONT_SEMI, 13))
        badge.pack(side="left")
        col = tk.Frame(b, bg=self.fill)
        col.pack(side="left", padx=12)
        self.value = tk.Label(col, text="0", font=(FONT_SEMI, 19), fg=T["text"], bg=self.fill)
        self.value.pack(anchor="w")
        tk.Label(col, text=title, font=(FONT, 9), fg=T["muted"], bg=self.fill).pack(anchor="w")

    def set(self, v):
        self.value.config(text=str(v))


class ProgressRing(tk.Canvas):
    """Donut chart: segments [(value, color)], centre text = % complete."""

    def __init__(self, parent, T, size=150):
        super().__init__(parent, width=size, height=size, bg=parent.cget("bg"),
                         highlightthickness=0)
        self.T, self.size = T, size
        self.set([], 0, "No workbook")

    def set(self, segments, pct, caption):
        self.delete("all")
        s, w = self.size, 16
        box = (w / 2 + 2, w / 2 + 2, s - w / 2 - 2, s - w / 2 - 2)
        self.create_oval(*box, outline=self.T["border"], width=w)
        total = sum(v for v, _ in segments)
        start = 90
        for v, color in segments:
            if not total or not v:
                continue
            extent = -360 * v / total
            if abs(extent) >= 359.9:
                self.create_oval(*box, outline=color, width=w)
            else:
                self.create_arc(*box, start=start, extent=extent, style="arc", outline=color,
                                width=w)
            start += extent
        self.create_text(s / 2, s / 2 - 8, text=f"{pct}%", fill=self.T["text"],
                         font=(FONT_SEMI, 22))
        self.create_text(s / 2, s / 2 + 18, text=caption, fill=self.T["muted"], font=(FONT, 9))


class StepBadge(tk.Canvas):
    """Numbered circle in the sidebar; turns into a green tick when done."""

    def __init__(self, parent, T, number):
        super().__init__(parent, width=26, height=26, bg=parent.cget("bg"), highlightthickness=0)
        self.T, self.number = T, number
        self.set(False)

    def set(self, done):
        self.delete("all")
        color = self.T["ok"] if done else self.T["primary"]
        self.create_oval(1, 1, 25, 25, fill=color, outline=color)
        self.create_text(13, 13, text="✓" if done else str(self.number), fill="#FFFFFF",
                         font=(FONT_SEMI, 10))


def bar(fraction, width=12):
    """Text progress bar for Treeview cells."""
    fraction = max(0.0, min(1.0, fraction))
    full = int(round(fraction * width))
    return "█" * full + "░" * (width - full)
