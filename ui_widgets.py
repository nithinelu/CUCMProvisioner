"""Custom Tk widgets for the CUCMProvisioner dashboard: themes, smooth cards,
buttons, fields, switches, KPI tiles and the progress ring.

Sizes are design pixels at 100 % display scaling; px() converts them. Shapes are
drawn with Pillow at 4x size and scaled down, because Tk cannot smooth edges."""

import ctypes
import tkinter as tk
from tkinter import font as tkfont
from tkinter import ttk

from PIL import Image, ImageDraw, ImageTk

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


SCALE = 1.0         # display scaling (1.25 on a 125 % display), set by init_display()
ICON_FONT = None    # Windows' icon font, or None when it is not installed

# Codepoints shared by Segoe Fluent Icons (Windows 11) and Segoe MDL2 Assets (10)
ICONS = {
    "add": "\ue710", "app": "\ue717", "apps": "\ue71d", "check": "\ue73e", "clear": "\ue8e6",
    "clock": "\ue823", "close": "\ue711", "connect": "\ue71b", "copy": "\ue8c8",
    "doc": "\ue8a5", "excel": "\ue8a7", "folder": "\ue838", "history": "\ue81c",
    "list": "\ue8fd", "moon": "\ue708", "play": "\ue768", "refresh": "\ue72c",
    "select": "\ue8b3", "send": "\ue724", "server": "\ue977", "star": "\ue734",
    "stop": "\ue71a", "sun": "\ue706", "undo": "\ue7a7", "warning": "\ue7ba",
}


def enable_high_dpi():
    """Call before creating the Tk window: draw at the display's real resolution
    instead of letting Windows stretch (blur) the window."""
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except (AttributeError, OSError):
        pass


def init_display(root):
    """Read the display scaling and pick the icon font."""
    global SCALE, ICON_FONT
    SCALE = max(1.0, root.winfo_fpixels("1i") / 96)
    families = set(tkfont.families(root))
    ICON_FONT = next((f for f in ("Segoe Fluent Icons", "Segoe MDL2 Assets") if f in families), None)


def px(n):
    """Design pixels -> screen pixels; also accepts a (before, after) tuple."""
    if isinstance(n, (tuple, list)):
        return tuple(px(v) for v in n)
    return int(round(n * SCALE))


# --------------------------------------------------------------------------
# smooth shapes (drawn 4x larger with Pillow, then scaled down)
# --------------------------------------------------------------------------
SS = 4


def _rgb(color):
    return tuple(int(color[i:i + 2], 16) for i in (1, 3, 5))


def mix(a, b, t):
    """Colour between a and b (t = 0..1)."""
    return "#%02X%02X%02X" % tuple(round(x + (y - x) * t) for x, y in zip(_rgb(a), _rgb(b)))


def _photo(widget, key, draw):
    """Image cache per Tk root (images die with their root)."""
    cache = widget._root().__dict__.setdefault("_image_cache", {})
    if key not in cache:
        cache[key] = ImageTk.PhotoImage(draw(), master=widget._root())
    return cache[key]


def draw_round(w, h, r, top, bottom=None, outline=None, line=1):
    """RGBA rounded rectangle in real pixels, optional vertical gradient and border."""
    W, H = w * SS, h * SS
    mask = Image.new("L", (W, H), 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, W - 1, H - 1), r * SS, fill=255)
    if bottom and bottom != top:
        ramp = Image.linear_gradient("L").resize((W, H))
        fill = Image.composite(Image.new("RGB", (W, H), bottom), Image.new("RGB", (W, H), top), ramp)
    else:
        fill = Image.new("RGB", (W, H), top)
    if outline:
        b = line * SS
        inner = Image.new("L", (W, H), 0)
        ImageDraw.Draw(inner).rounded_rectangle((b, b, W - 1 - b, H - 1 - b), max(0, r * SS - b),
                                                fill=255)
        fill = Image.composite(fill, Image.new("RGB", (W, H), outline), inner)
    out = fill.convert("RGBA")
    out.putalpha(mask)
    return out.resize((w, h), Image.LANCZOS)


def round_photo(widget, w, h, r, top, bottom=None, outline=None):
    key = ("round", w, h, r, top, bottom, outline)
    return _photo(widget, key, lambda: draw_round(w, h, r, top, bottom, outline))


def draw_logo(size):
    """App logo: white handset on a teal tile (also used to build app.ico)."""
    s = size * SS
    img = draw_round(s, s, s * 0.23, "#19C3B2", "#0B7F86")
    layer = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    white = (255, 255, 255, 255)
    d.arc((s * .20, s * .33, s * .80, s * .93), 200, 340, fill=white, width=round(s * .135))
    for x in (.155, .625):
        d.rounded_rectangle((s * x, s * .47, s * (x + .22), s * .675), s * .065, fill=white)
    layer = layer.rotate(-45 + 180, resample=Image.BICUBIC, center=(s / 2, s / 2))
    img.alpha_composite(layer)
    return img.resize((size, size), Image.LANCZOS)


def draw_status(size, fraction, state, T):
    """Small ring for the plan table: grey, partly filled, green tick or red cross."""
    s = size * SS
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    m, w = s * .08, round(s * .15)
    box = (m, m, s - m, s - m)
    white, lw = "#FFFFFF", round(s * .11)
    if state == "failed":
        d.ellipse(box, fill=T["bad"])
        for a, b in (((.35, .35), (.65, .65)), ((.65, .35), (.35, .65))):
            d.line((a[0] * s, a[1] * s, b[0] * s, b[1] * s), fill=white, width=lw)
    elif fraction >= 1:
        d.ellipse(box, fill=T["ok"])
        d.line((s * .30, s * .52, s * .45, s * .66, s * .71, s * .37), fill=white, width=lw,
               joint="curve")
    else:
        d.arc(box, 0, 360, fill=T["border"] if state == "empty" else T["pending"], width=w)
        if fraction > 0:
            d.arc(box, -90, -90 + 360 * fraction, fill=T["ok"], width=w)
    return img.resize((size, size), Image.LANCZOS)


def status_photo(widget, T, fraction, state):
    size, step = px(17), round(max(0, min(1, fraction)) * 20) / 20
    if fraction < 1:
        step = min(step, .95)
    return _photo(widget, ("status", size, step, state, T["ok"], T["border"]),
                  lambda: draw_status(size, step, state, T))


def app_photo(widget, size):
    return _photo(widget, ("logo", size), lambda: draw_logo(size))


# --------------------------------------------------------------------------
# widgets
# --------------------------------------------------------------------------
class Card(tk.Canvas):
    """Rounded card. Put widgets in .body (a Frame that fills the card)."""

    def __init__(self, parent, T, radius=12, pad=14, fill=None, outline=None, **kw):
        for k in ("width", "height"):
            if k in kw:
                kw[k] = px(kw[k])
        super().__init__(parent, bg=parent.cget("bg"), highlightthickness=0, bd=0, **kw)
        self.T, self.radius, self.pad = T, px(radius), px(pad)
        self._fixed = False
        self.fill = fill or T["card"]
        self.outline = outline or T["border"]
        self.body = tk.Frame(self, bg=self.fill)
        self._win = self.create_window(self.pad, self.pad, anchor="nw", window=self.body)
        self.bind("<Configure>", self._redraw)
        self.body.bind("<Configure>", self._fit)

    def _corner(self, i):
        """One quarter of a small smooth rounded square (0=nw 1=ne 2=sw 3=se)."""
        r = self.radius
        key = ("corner", i, r, self.fill, self.outline)
        x, y = (i % 2) * r, (i // 2) * r
        return _photo(self, key, lambda: draw_round(2 * r, 2 * r, r, self.fill,
                                                    outline=self.outline).crop((x, y, x + r, y + r)))

    def _redraw(self, _e=None):
        # only the corners are images, so resizing a large card stays fast
        self.delete("shape")
        w, h, r = self.winfo_width(), self.winfo_height(), self.radius
        for box in ((r, 0, w - r, h), (0, r, w, h - r)):
            self.create_rectangle(*box, fill=self.fill, width=0, tags="shape")
        for box in ((r, 0, w - r, 0), (r, h - 1, w - r, h - 1), (0, r, 0, h - r),
                    (w - 1, r, w - 1, h - r)):
            self.create_line(*box, fill=self.outline, tags="shape")
        for i in range(4):
            self.create_image((i % 2) * (w - r), (i // 2) * (h - r), anchor="nw",
                              image=self._corner(i), tags="shape")
        self.tag_lower("shape")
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
    """Smooth button with icon, hover, pressed and disabled looks.
    kind: primary | secondary | danger | ghost | side. icon: a name from ICONS."""

    def __init__(self, parent, T, text, command=None, kind="secondary", icon="", width=0,
                 height=36, font_size=10):
        self.T, self.kind, self.command, self.text = T, kind, command, text
        self.icon = ICONS.get(icon, "") if ICON_FONT else ""
        self.state, self.hover, self.pressed = "normal", False, False
        self.font = tkfont.Font(parent, family=FONT_SEMI, size=font_size)
        self.icon_font = tkfont.Font(parent, family=ICON_FONT or FONT, size=font_size + 1)
        need = self._content_width() + px(32)
        super().__init__(parent, width=max(px(width), need), height=px(height),
                         bg=parent.cget("bg"), highlightthickness=0, bd=0, takefocus=1)
        self.bind("<Enter>", lambda e: self._look(hover=True))
        self.bind("<Leave>", lambda e: self._look(hover=False, pressed=False))
        self.bind("<ButtonPress-1>", lambda e: self._look(pressed=True))
        self.bind("<ButtonRelease-1>", self._click)
        self.bind("<Return>", self._key)
        self.bind("<space>", self._key)
        self.bind("<FocusIn>", lambda e: self._draw())
        self.bind("<FocusOut>", lambda e: self._draw())
        self.bind("<Configure>", lambda e: self._draw())

    def _content_width(self):
        w = self.font.measure(self.text)
        return w + (self.icon_font.measure(self.icon) + px(8) if self.icon else 0)

    def _colors(self):
        """-> top, bottom, border, text"""
        T, k = self.T, self.kind
        back = tk.Canvas.cget(self, "bg")
        if self.state == "disabled":
            if k == "side":
                return T["side2"], None, T["side2"], mix(T["side_muted"], T["side2"], .35)
            if k == "ghost":
                return back, None, back, T["faint"]
            return T["head"], None, T["border"], T["faint"]
        if k in ("tab", "tab_on"):
            on = k == "tab_on"
            fill = mix(back, T["primary"], .13) if on else T["head"] if self.hover else back
            return fill, None, fill, T["primary"] if on else T["muted"]
        if k in ("primary", "danger"):
            base = T["primary"] if k == "primary" else T["bad"]
            top, bottom = mix(base, "#FFFFFF", .12), mix(base, "#000000", .10)
            if self.pressed:
                top = bottom = mix(base, "#000000", .22)
            elif self.hover:
                top, bottom = mix(base, "#FFFFFF", .22), base
            return top, bottom, mix(base, "#000000", .16), "#FFFFFF"
        if k == "side":
            fill = mix(T["field"], "#FFFFFF", .10) if self.hover else T["field"]
            return (T["side2"] if self.pressed else fill), None, mix(T["field"], "#FFFFFF", .12), \
                T["side_text"]
        if k == "ghost":
            fill = T["border"] if self.pressed else T["head"] if self.hover else back
            return fill, None, fill, T["primary"]
        fill = T["border"] if self.pressed else T["head"] if self.hover else T["card"]
        return fill, None, mix(T["border"], T["muted"], .25), T["text"]

    def _draw(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w <= 1:
            w, h = int(self.cget("width")), int(self.cget("height"))
        top, bottom, border, fg = self._colors()
        if self.state == "normal" and self.focus_get_safe():
            border = self.T["accent"]
        self.create_image(0, 0, anchor="nw",
                          image=round_photo(self, w, h, px(8), top, bottom, border))
        x, y = (w - self._content_width()) / 2, h / 2
        if self.icon:
            fg_icon = self.T["primary"] if self.kind == "secondary" and self.state == "normal" else fg
            self.create_text(x, y, text=self.icon, fill=fg_icon, font=self.icon_font, anchor="w")
            x += self.icon_font.measure(self.icon) + px(8)
        self.create_text(x, y, text=self.text, fill=fg, font=self.font, anchor="w")
        super().configure(cursor="hand2" if self.state == "normal" else "arrow")

    def focus_get_safe(self):
        try:
            return self.focus_get() is self and self._by_key
        except (KeyError, AttributeError, tk.TclError):
            return False

    _by_key = True

    def _look(self, **kw):
        if kw.get("pressed"):
            self._by_key = False        # mouse use shows no focus frame
        for k, v in kw.items():
            setattr(self, k, v)
        self._draw()

    def _click(self, _e):
        run = self.state == "normal" and self.pressed and self.hover
        self._look(pressed=False)
        if run and self.command:
            self.command()

    def _key(self, _e):
        self._by_key = True
        if self.state == "normal" and self.command:
            self.command()

    def config(self, **kw):           # keep b.config(state=...) working
        if "state" in kw:
            self.state = kw.pop("state")
            super().configure(takefocus=1 if self.state == "normal" else 0)
            self._draw()
        if "text" in kw:
            self.text = kw.pop("text")
            self._draw()
        if kw:
            super().configure(**kw)

    configure = config


class Chip(tk.Canvas):
    """Rounded status label with a coloured dot."""

    def __init__(self, parent, text, bg, fg, height=30):
        super().__init__(parent, height=px(height), bg=parent.cget("bg"), highlightthickness=0)
        self.font = tkfont.Font(parent, family=FONT_SEMI, size=9)
        self.config(text=text, bg=bg, fg=fg)

    def config(self, text, bg, fg):
        w, h = self.font.measure(text) + px(42), int(self.cget("height"))
        super().configure(width=w)
        self.delete("all")
        self.create_image(0, 0, anchor="nw", image=round_photo(self, w, h, h // 2, bg))
        d = px(8)
        self.create_image(px(14), h // 2, anchor="w", image=round_photo(self, d, d, d // 2, fg))
        self.create_text(px(28), h / 2, text=text, fill=fg, font=self.font, anchor="w")


class RoundField(tk.Canvas):
    """Entry (or read-only list, when values is given) on a smooth rounded field."""

    def __init__(self, parent, T, variable, fill, fg, values=None, show="", height=33):
        super().__init__(parent, width=px(60), height=px(height), bg=parent.cget("bg"),
                         highlightthickness=0, bd=0)
        self.T, self.fill = T, fill
        if values:
            self.inner = ttk.Combobox(self, textvariable=variable, values=values, state="readonly",
                                      style="Side.TCombobox", width=4)
        else:
            self.inner = tk.Entry(self, textvariable=variable, show=show, bg=fill, fg=fg, width=4,
                                  insertbackground=fg, relief="flat", bd=0, highlightthickness=0,
                                  selectbackground=T["primary"], font=(FONT, 10))
        self._win = self.create_window(px(10), 0, anchor="w", window=self.inner)
        self.focused = False
        self.inner.bind("<FocusIn>", lambda e: self._focus(True), add="+")
        self.inner.bind("<FocusOut>", lambda e: self._focus(False), add="+")
        self.bind("<Button-1>", lambda e: self.inner.focus_set())
        self.bind("<Configure>", lambda e: self._draw())

    def _focus(self, on):
        self.focused = on
        self._draw()

    def _draw(self):
        w, h = self.winfo_width(), self.winfo_height()
        if w < px(20):          # not laid out yet
            return
        self.delete("shape")
        edge = self.T["primary"] if self.focused else mix(self.fill, self.T["side_muted"], .22)
        self.create_image(0, 0, anchor="nw", tags="shape",
                          image=round_photo(self, w, h, px(7), self.fill, outline=edge))
        self.tag_lower("shape")
        self.coords(self._win, px(10), h // 2)
        self.itemconfigure(self._win, width=max(1, w - px(16)))


class SmoothBar(tk.Canvas):
    """Rounded progress bar with the ttk.Progressbar options this app uses."""

    def __init__(self, parent, T, height=8):
        super().__init__(parent, height=px(height), bg=parent.cget("bg"), highlightthickness=0)
        self.T, self.maximum, self.value = T, 1.0, 0.0
        self.bind("<Configure>", lambda e: self._draw())

    def config(self, maximum=None, value=None):
        if maximum is not None:
            self.maximum = float(maximum) or 1.0
        if value is not None:
            self.value = float(value)
        self._draw()

    def _draw(self):
        w, h = self.winfo_width(), self.winfo_height()
        if w <= 1:
            return
        self.delete("all")
        done = int(w * min(1.0, self.value / self.maximum))
        for length, color in ((w, self.T["border"]), (done, self.T["primary"])):
            if length >= h:
                # end caps are images, the middle is a rectangle: cheap to redraw per step
                cap, r = round_photo(self, h, h, h // 2, color), h // 2
                self.create_image(0, 0, anchor="nw", image=cap)
                self.create_image(length - h, 0, anchor="nw", image=cap)
                self.create_rectangle(r, 0, length - h + r, h, fill=color, width=0)


class Tabs(tk.Frame):
    """Simple tab strip; children are created with this widget as parent."""

    def __init__(self, parent, T):
        super().__init__(parent, bg=parent.cget("bg"))
        self.T, self.pages, self.labels, self.current = T, [], [], None
        self.strip = tk.Frame(self, bg=self.cget("bg"))
        self.strip.pack(fill="x", pady=(0, px(8)))

    def add(self, page, text):
        i = len(self.pages)
        b = PillButton(self.strip, self.T, text, lambda: self.select(i), kind="ghost", height=30,
                       font_size=9)
        b.pack(side="left", padx=(0, px(4)))
        self.pages.append(page)
        self.labels.append(b)
        self.select(0 if self.current is None else self.current)

    def select(self, i):
        for n, (page, b) in enumerate(zip(self.pages, self.labels)):
            page.pack_forget()
            b.kind = "tab_on" if n == i else "tab"
            b._draw()
        self.pages[i].pack(fill="both", expand=True)
        self.current = i


class KpiTile(Card):
    def __init__(self, parent, T, title, icon, color):
        super().__init__(parent, T, pad=14, width=150, height=72)
        b, size = self.body, px(42)
        badge = tk.Canvas(b, width=size, height=size, bg=self.fill, highlightthickness=0)
        badge.create_image(0, 0, anchor="nw", image=round_photo(
            badge, size, size, px(11), mix(color, "#FFFFFF", .16), mix(color, "#000000", .10)))
        if ICON_FONT:
            badge.create_text(size / 2, size / 2, text=ICONS[icon], fill="#FFFFFF",
                              font=(ICON_FONT, 15))
        badge.pack(side="left")
        col = tk.Frame(b, bg=self.fill)
        col.pack(side="left", padx=px(12))
        self.value = tk.Label(col, text="0", font=(FONT_SEMI, 19), fg=T["text"], bg=self.fill,
                              pady=0, bd=0)
        self.value.pack(anchor="w")
        tk.Label(col, text=title, font=(FONT, 9), fg=T["muted"], bg=self.fill, pady=0, bd=0).pack(
            anchor="w")

    def set(self, v):
        self.value.config(text=str(v))


class ProgressRing(tk.Canvas):
    """Donut chart: segments [(value, color)], centre text = % complete."""

    def __init__(self, parent, T, size=150):
        self.T, self.size = T, px(size)
        super().__init__(parent, width=self.size, height=self.size, bg=parent.cget("bg"),
                         highlightthickness=0)
        self.set([], 0, "No workbook")

    def _render(self, segments):
        s = self.size * SS
        img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        w, m = round(s * .105), SS * 2
        box = (m, m, s - m, s - m)
        d.arc(box, 0, 360, fill=self.T["border"], width=w)
        total, start = sum(v for v, _ in segments), -90
        for v, color in segments:
            if v:
                d.arc(box, start, start + 360 * v / total, fill=color, width=w)
                start += 360 * v / total
        return img.resize((self.size, self.size), Image.LANCZOS)

    def set(self, segments, pct, caption):
        self.delete("all")
        c = self.size / 2
        self._img = ImageTk.PhotoImage(self._render(segments), master=self._root())
        self.create_image(0, 0, anchor="nw", image=self._img)
        self.create_text(c, c - px(7), text=f"{pct}%", fill=self.T["text"], font=(FONT_SEMI, 20))
        self.create_text(c, c + px(16), text=caption, fill=self.T["muted"], font=(FONT, 9))


class StepBadge(tk.Canvas):
    """Numbered circle in the sidebar; turns into a green tick when done."""

    def __init__(self, parent, T, number):
        self.d = px(26)
        super().__init__(parent, width=self.d, height=self.d, bg=parent.cget("bg"),
                         highlightthickness=0)
        self.T, self.number = T, number
        self.set(False)

    def set(self, done):
        self.delete("all")
        color, d = self.T["ok"] if done else self.T["primary"], self.d
        self.create_image(0, 0, anchor="nw", image=round_photo(self, d, d, d // 2, color))
        tick = done and ICON_FONT
        self.create_text(d / 2, d / 2, text=ICONS["check"] if tick else str(self.number),
                         fill="#FFFFFF", font=(ICON_FONT, 9) if tick else (FONT_SEMI, 10))


def style_switches(root, style, T):
    """Turn Side.TCheckbutton into a smooth on/off switch."""
    w, h, gap = px(34), px(19), px(8)

    def draw(on):
        img = Image.new("RGBA", (w + gap, h), (0, 0, 0, 0))
        img.alpha_composite(draw_round(w, h, h / 2, T["primary"] if on else
                                       mix(T["field"], "#FFFFFF", .16)))
        k = h - 2 * px(3)
        img.alpha_composite(draw_round(k, k, k / 2, "#FFFFFF" if on else T["side_muted"]),
                            (w - k - px(3) if on else px(3), px(3)))
        return img
    off, on = (_photo(root, ("switch", v, T["side"], T["primary"]), lambda v=v: draw(v))
               for v in (False, True))
    root._switch_no = getattr(root, "_switch_no", 0) + 1
    name = f"Switch{root._switch_no}.indicator"
    style.element_create(name, "image", off, ("selected", on), border=0, sticky="w")
    style.layout("Side.TCheckbutton", [("Checkbutton.padding", {"sticky": "nswe", "children": [
        (name, {"side": "left", "sticky": ""}),
        ("Checkbutton.label", {"side": "left", "sticky": "w"})]})])


def slim_scrollbar(text):
    """Swap the old-style bar of a ScrolledText for the themed one."""
    text.vbar.pack_forget()
    bar = ttk.Scrollbar(text.frame, orient="vertical", command=text.yview)
    bar.pack(side="right", fill="y", before=text._w)     # str(text) is its frame
    text.configure(yscrollcommand=bar.set)
