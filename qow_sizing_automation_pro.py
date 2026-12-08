"""
QOW Sizing Automation Pro v1.4 - batch jersey/garment personalisation for Photoshop.
Runs on Windows 7 SP1 / 8 / 8.1 / 10 / 11 (build with Python 3.8 for Windows 7, 3.9+ for newer systems).
Requires: Adobe Photoshop and:  pip install pywin32 pillow tkinterdnd2
          (tkinterdnd2 is optional - it only enables drag & drop)
Run:      python qow_sizing_automation_pro.py

What is new in v1.4
  * New Dashboard (start page): live batch donut, size-wise table, readiness checks, setup at a glance, metrics and
    size charts. New Sizes page (size chart + garment presets with a live chart).
  * Header shows today's date and a live clock; welcome name (click to change); Quick actions (Ctrl+K).
  * Appearance: Light, Neon (navy / violet glow) and Dark themes with accent colours; collapsible menu.
  * Sizes renamed XSMALL ... 6XLARGE (4XLARGE 52x33, 5XLARGE 54x33, 6XLARGE 56x33); faster batches (resize once per size).

What was new in v1.3
  * New "Text & PSD" page: jersey numbers (same / different num1 + num2), Fit Long Player Names (height stays
    100%, only the width is reduced), Keep Each Number Layer Size, Scan & Match PSD, layer -> column connect,
    Keep Layer Size list and "keep styled text looking the same" (scale layer styles on resize).
  * Works offline and online: everything runs locally; when a connection exists the roster can also be imported
    from a Google Sheets / CSV link, with a saved offline copy. Network badge in the header, roster autosave.

What was new in v1.2
  * Opens fast: window stays hidden until the UI is ready, pywin32 / Pillow load in the background.
  * Stays responsive: Photoshop work, previews and the Photoshop check all run off the UI thread and talk
    to the UI through a message queue; the roster updates one row at a time instead of rebuilding.
  * Fast mode: the template is opened once and duplicated per player (no re-opening / re-parsing the PSD).
  * Crisp on 125% / 150% / 200% displays, small-screen safe window size, font fallback for old Windows.
  * Remembers template, output folder, export settings and size chart; Retry Failed; finish sound;
    Excel-friendly CSV (UTF-8 BOM) with automatic Windows-1252 fallback on import; crash log.
  * Fix: "RGB" export used to convert the file to Grayscale (wrong Photoshop mode constant).
"""
import os, sys, re, csv, json, time, queue, threading, subprocess, traceback, tkinter as tk
from collections import Counter
from tkinter import ttk, filedialog, messagebox, font as tkfont

if os.name == "nt":  # crisp text on scaled displays - must run before the first Tk() is created
    try:
        import ctypes
        try: ctypes.windll.shcore.SetProcessDpiAwareness(1)        # Windows 8.1 / 10 / 11
        except Exception: ctypes.windll.user32.SetProcessDPIAware()  # Windows Vista / 7 / 8
    except Exception:
        pass
try:
    import winsound
except ImportError:
    winsound = None
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
except Exception:
    TkinterDnD = DND_FILES = None

# pywin32 and Pillow are imported lazily (in the background) so the window opens immediately
pythoncom = wc = Image = ImageTk = None
_lazy_lock = threading.Lock()


def load_com():
    global pythoncom, wc
    with _lazy_lock:
        if wc is None:
            try:
                import pythoncom as _pc
                import win32com.client as _wc
                pythoncom, wc = _pc, _wc
            except Exception:
                return False
    return True


def load_pil():
    global Image, ImageTk
    with _lazy_lock:
        if Image is None:
            try:
                from PIL import Image as _im, ImageTk as _it
                _im.MAX_IMAGE_PIXELS = None  # big print-size exports are fine
                Image, ImageTk = _im, _it
            except Exception:
                return False
    return True

# ------------------------------------------------------------------ data
ACCENTS = {"Neon Blue": "#4f7cff", "Emerald Green": "#00e676", "Ocean Blue": "#29b6f6", "Royal Purple": "#b388ff",
           "Sunset Orange": "#ff9800", "Crimson Red": "#ff5252", "Cyber Pink": "#ff4081", "Teal Slate": "#1de9b6"}
CONFIG = os.path.join(os.path.expanduser("~"), ".qow_sizing_theme.json")  # same file as v1.0
SIZES = ["XSMALL", "SMALL", "MEDIUM", "LARGE", "XLARGE", "XXLARGE", "3XLARGE", "4XLARGE", "5XLARGE", "6XLARGE", "Custom"]


def _k(x): return re.sub(r"[\s\-_.]+", "", str(x)).lower()


SIZE_ALIAS = {_k(x): x for x in SIZES}   # old / short names still work when importing or typing sizes
for _a, _s in (("xs", "XSMALL"), ("extrasmall", "XSMALL"), ("s", "SMALL"), ("m", "MEDIUM"), ("med", "MEDIUM"), ("l", "LARGE"),
               ("xl", "XLARGE"), ("extralarge", "XLARGE"), ("xxl", "XXLARGE"), ("2xl", "XXLARGE"), ("2xlarge", "XXLARGE"),
               ("xxxl", "3XLARGE"), ("3xl", "3XLARGE"), ("xxxxl", "4XLARGE"), ("4xl", "4XLARGE"), ("5xl", "5XLARGE"), ("6xl", "6XLARGE")):
    SIZE_ALIAS[_a] = _s
BASE = [(38, 27), (40, 28), (42, 29), (44, 30), (46, 31), (48, 32), (50, 33), (52, 33), (54, 33), (56, 33), (52, 23)]  # width x height, inches
GARMENT_SCALE = {"T-Shirt": 1.0, "Jersey": 1.03, "Hoodie": 1.12, "Shorts": 0.55,
                 "Sleeves": 0.45, "Longsleeves": 1.25}  # sample presets only
NAME_KEYS = {"player name", "name", "pname"}
NUM_KEYS = {"player number", "number", "no", "#", "num", "numbers"}   # main number layer(s)
NUM1_KEYS = {"num1", "number1", "number 1", "no1"}                   # first jersey number layer
NUM2_KEYS = {"num2", "number2", "number 2", "no2"}                   # second jersey number layer
SIZE_KEYS = {"size label", "size", "xs", "xl", "2xl", "3xl"} | {s.lower() for s in SIZES}
SIZE_LOWER = [s.lower() for s in SIZES]
FONT = "Segoe UI"  # falls back to Tahoma / Arial on systems without it
Z = 1.0  # UI scale factor, set from the screen DPI once the window exists
CRASH_LOG = os.path.join(os.path.expanduser("~"), ".qow_sizing_error.log")
CACHE = os.path.join(os.path.expanduser("~"), ".qow_roster_cache.csv")   # last roster downloaded from a link (offline copy)
APP_VER = "1.4"
COLS = ("name", "no", "no2", "size")   # data columns a PSD layer can be connected to
TARGET_LABEL = {"name": "Player Name", "no": "Number", "no1": "Number (num1)", "no2": "Number 2 (num2)", "size": "Size",
                "logo": "Logo (protected)", "skip": "Leave unchanged", None: "-  not connected"}
LAYER_CHOICES = (("Auto (by layer name)", None), ("Player Name", "name"), ("Number", "no"), ("Number 2", "no2"),
                 ("Size", "size"), ("Leave unchanged", "skip"))
SAVED = ("tpl", "out", "garment", "fmt", "mode", "dpi", "naming", "case")  # remembered between runs


def px(n):
    return max(1, int(round(n * Z)))

# ------------------------------------------------------------------ palette
P = {}


def _rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def blend(a, b, t):
    return "#%02x%02x%02x" % tuple(round(x + (y - x) * t) for x, y in zip(_rgb(a), _rgb(b)))


def lum(h):
    r, g, b = _rgb(h)
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255


def on(color):
    return "#000000" if lum(color) > 0.55 else "#ffffff"


def palette(mode, accent_name):
    acc = ACCENTS.get(accent_name, ACCENTS["Neon Blue"])
    if mode == "light":
        p = dict(bg="#f3f5f9", side="#e8ebf2", card="#ffffff", field="#eef1f6", border="#d3d8e2", fg="#1b1f29",
                 muted="#667085", ok="#16a34a", warn="#d97706", err="#dc2626", info="#2563eb", hov="#000000", hovt=0.08,
                 acc_text=blend(acc, "#000000", 0.4))
    elif mode == "neon":  # deep navy with blue / violet glow
        p = dict(bg="#050a1c", side="#070d26", card="#0b1330", field="#111d44", border="#1c2c63", fg="#f1f5ff",
                 muted="#8d9ac2", ok="#2dd4a3", warn="#fbbf24", err="#f87171", info="#60a5fa", hov="#ffffff", hovt=0.12,
                 acc_text=blend(acc, "#ffffff", 0.2))
    else:
        p = dict(bg="#0f1115", side="#0a0c0f", card="#171a21", field="#1f242d", border="#2a303b", fg="#e8eaf0",
                 muted="#8b93a3", ok="#34d399", warn="#fbbf24", err="#f87171", info="#60a5fa", hov="#ffffff", hovt=0.12,
                 acc_text=acc)
    p["acc"], p["acc_fg"], p["mode"] = acc, on(acc), mode
    p["acc2"] = blend(acc, "#b46bff", 0.6)  # second colour of the blue -> violet gradient
    p["acc_dim"] = blend(acc, p["card"], 0.82)
    p["inset"] = blend(p["card"], p["bg"], 0.5)
    p["row"] = blend(p["card"], p["field"], 0.8)  # table rows
    return p


def set_palette(mode, accent_name):
    p = palette(mode, accent_name)
    P.clear(); P.update(p)


def kind_colors(kind):  # -> fill, text, outline
    if kind == "primary": return P["acc"], P["acc_fg"], P["acc"]
    if kind == "dark": return P["fg"], P["bg"], P["fg"]
    if kind == "danger": return P["err"], on(P["err"]), P["err"]
    if kind == "info": return P["info"], on(P["info"]), P["info"]
    if kind == "success": return P["ok"], on(P["ok"]), P["ok"]
    return P["field"], P["fg"], P["border"]


def rr(c, x1, y1, x2, y2, r, **kw):
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return c.create_polygon(pts, smooth=True, **kw)


class RBtn(tk.Canvas):
    """Flat rounded button with hover, pressed, focus-ring and disabled states."""

    def __init__(self, parent, text, command=None, kind="secondary", w=None, h=32, size=9):
        self.fnt = tkfont.Font(family=FONT, size=size, weight="bold")
        self.text, self.command, self.kind = text, command, kind
        self.enabled, self.hover, self.down = True, False, False
        self._last = None
        super().__init__(parent, width=px(w) if w else self.fnt.measure(text) + px(30), height=px(h), bg=parent.cget("bg"),
                         highlightthickness=0, bd=0, cursor="hand2", takefocus=1)
        for ev, fn in (("<Enter>", self._enter), ("<Leave>", self._leave), ("<ButtonPress-1>", self._press),
                       ("<ButtonRelease-1>", self._release), ("<Configure>", lambda e: self._draw()),
                       ("<FocusIn>", lambda e: self._draw()), ("<FocusOut>", lambda e: self._draw()),
                       ("<Return>", self._key), ("<space>", self._key)):
            self.bind(ev, fn)
        self._draw()

    def _draw(self):
        w, h = self.winfo_width(), self.winfo_height()
        if w < 4: w, h = int(self["width"]), int(self["height"])
        try: focused = self.enabled and self.focus_get() is self
        except Exception: focused = False
        key = (w, h, self.enabled, self.down, self.hover, focused, self.kind, self.text)
        if key == self._last: return  # nothing changed -> skip the redraw
        self._last = key
        self.delete("all")
        bg, fg, bd = kind_colors(self.kind)
        if not self.enabled: bg, fg, bd = P["field"], P["muted"], P["border"]
        elif self.down: bg = blend(bg, "#000000", 0.18)
        elif self.hover: bg = blend(bg, P["hov"], P["hovt"])
        rr(self, 1, 1, w - 1, h - 1, px(9), fill=bg, outline=P["acc_text"] if focused else bd, width=2 if focused else 1)
        self.create_text(w / 2, h / 2, text=self.text, fill=fg, font=self.fnt)

    def _enter(self, e): self.hover = True; self._draw()
    def _leave(self, e): self.hover = self.down = False; self._draw()
    def _press(self, e):
        if self.enabled: self.down = True; self.focus_set(); self._draw()

    def _release(self, e):
        was, self.down = self.down, False
        self._draw()
        if was and self.enabled and 0 <= e.x <= self.winfo_width() and 0 <= e.y <= self.winfo_height() and self.command:
            self.command()

    def _key(self, e):
        if self.enabled and self.command: self.command()

    def set_enabled(self, flag):
        self.enabled = flag; self.configure(cursor="hand2" if flag else "arrow"); self._draw()

    def set_kind(self, kind):
        self.kind = kind; self._draw()

    def set_text(self, text):
        self.text = text; self._draw()


def watch(widget, var, fn):
    """Call fn() whenever `var` changes; the hook removes itself when `widget` is destroyed."""
    def cb(*_):
        try: fn()
        except tk.TclError: pass
    tid = var.trace_add("write", cb)

    def gone(e):
        if e.widget is widget:
            try: var.trace_remove("write", tid)
            except Exception: pass
    widget.bind("<Destroy>", gone, add="+")


class Switch(tk.Canvas):
    """Small on/off toggle bound to a BooleanVar."""

    def __init__(self, parent, var, command=None):
        super().__init__(parent, width=px(40), height=px(22), bg=parent.cget("bg"), highlightthickness=0, bd=0,
                         cursor="hand2", takefocus=1)
        self.var, self.command = var, command
        for ev in ("<Button-1>", "<space>", "<Return>"): self.bind(ev, self._toggle)
        for ev in ("<FocusIn>", "<FocusOut>"): self.bind(ev, lambda e: self._draw())
        watch(self, var, self._draw)
        self._draw()

    def _toggle(self, e=None):
        self.focus_set(); self.var.set(not self.var.get())
        if self.command: self.command()

    def _draw(self):
        self.delete("all")
        on, w, h = bool(self.var.get()), px(40), px(22)
        try: focused = self.focus_get() is self
        except Exception: focused = False
        track = P["acc"] if on else blend(P["muted"], P["bg"], 0.55)
        rr(self, 1, 1, w - 1, h - 1, h // 2 - 1, fill=track, outline=P["acc_text"] if focused else track, width=2 if focused else 1)
        d = h - px(8); x = w - px(4) - d if on else px(4)
        self.create_oval(x, px(4), x + d, px(4) + d, fill="#ffffff" if on else P["card"], outline="")


def draw_grad(c, w, h, c1, c2, step=3):
    """Horizontal gradient on a canvas (no images needed)."""
    n = max(1, int(w // step) + 1)
    for i in range(n):
        c.create_rectangle(i * step, 0, i * step + step + 1, h, fill=blend(c1, c2, i / max(1, n - 1)), width=0)


def chart_colors(n):
    stops = [P["acc"], P["acc2"], "#22d3ee", P["acc"]]
    out = []
    for i in range(n):
        t = i / max(1, n - 1) * (len(stops) - 1); k = min(int(t), len(stops) - 2)
        out.append(blend(stops[k], stops[k + 1], t - k))
    return out


def nice_ticks(vmax, n=4):
    step = max(1, int(-(-vmax // n)))
    mag = 10 ** (len(str(step)) - 1)
    for m in (1, 2, 5, 10):  # 1, 2, 5, 10 x power of ten
        if step <= m * mag: step = m * mag; break
    top = step * max(1, int(-(-vmax // step)))
    return list(range(0, top + 1, step)), top


SIZE_SHORT = {"XSMALL": "XS", "SMALL": "S", "MEDIUM": "M", "LARGE": "L", "XLARGE": "XL", "XXLARGE": "2XL", "3XLARGE": "3XL",
              "4XLARGE": "4XL", "5XLARGE": "5XL", "6XLARGE": "6XL", "Custom": "Custom"}


class Donut(tk.Canvas):
    """Ring chart: segments = [(fraction, colour), ...] drawn clockwise from the top."""

    def __init__(self, parent, size=190, thick=22):
        self.sz, self.thick = px(size), px(thick)
        super().__init__(parent, width=self.sz, height=self.sz, bg=parent.cget("bg"), highlightthickness=0, bd=0)
        self.segs, self.text, self.sub, self.track = [], "", "", P["field"]

    def set(self, segs, text, sub=""):
        self.segs, self.text, self.sub, self.track = segs, text, sub, P["field"]; self.draw()

    def draw(self):
        self.delete("all")
        s, t = self.sz, self.thick; m = t / 2 + px(2); box = (m, m, s - m, s - m)
        self.create_oval(*box, outline=self.track, width=t)
        start = 90.0
        for frac, col in self.segs:
            if frac <= 0: continue
            if frac >= 0.999: self.create_oval(*box, outline=col, width=t); break
            self.create_arc(*box, start=start, extent=-360.0 * frac, style="arc", outline=col, width=t); start -= 360.0 * frac
        self.create_text(s / 2, s / 2 - (px(8) if self.sub else 0), text=self.text, fill=P["fg"], font=(FONT, max(10, int(s / px(1) / 6)), "bold"))
        if self.sub: self.create_text(s / 2, s / 2 + px(16), text=self.sub, fill=P["muted"], font=(FONT, 8))


class BarChart(tk.Canvas):
    """Vertical bars with a gridline scale, a label and a sub-label under every bar."""

    def __init__(self, parent, height=190):
        super().__init__(parent, height=px(height), bg=parent.cget("bg"), highlightthickness=0, bd=0)
        self.data = None
        self.bind("<Configure>", lambda e: self.draw())

    def set(self, labels, values, subs, inside=None, fixed_top=None):
        self.data = (labels, values, subs, inside or [""] * len(values), fixed_top); self.draw()

    def draw(self):
        self.delete("all")
        if not self.data: return
        labels, values, subs, inside, fixed_top = self.data
        W, H = self.winfo_width(), self.winfo_height()
        if W < px(80) or H < px(80): return
        left, bottom, top = px(34), px(44), px(10)
        ch, cw = H - bottom - top, W - left - px(6)
        ticks, vmax = nice_ticks(max(max(values), 1))
        if fixed_top: vmax = max(vmax, fixed_top)
        for tv in ticks:
            y = top + ch * (1 - tv / vmax)
            self.create_line(left, y, W - px(4), y, fill=P["border"], dash=(2, 4))
            self.create_text(left - px(8), y, text=str(tv), anchor="e", fill=P["muted"], font=(FONT, 8))
        n = len(values); slot = cw / n; bw = min(px(24), slot * 0.55); cols = chart_colors(n)
        wide = slot >= px(64)
        for i, v in enumerate(values):
            cx, h = left + slot * (i + 0.5), ch * v / vmax
            if v > 0:
                rr(self, cx - bw / 2, top + ch - h, cx + bw / 2, top + ch, min(px(5), max(1, h / 2), bw / 2), fill=cols[i], outline="")
                if inside[i] and h > px(30): self.create_text(cx, top + ch - h / 2, text=inside[i], angle=90, fill="#ffffff", font=(FONT, 7, "bold"))
            lab = labels[i] if wide else SIZE_SHORT.get(labels[i], labels[i])
            self.create_text(cx, top + ch + px(12), text=lab, fill=P["fg"], font=(FONT, 8))
            self.create_text(cx, top + ch + px(28), text=subs[i], fill=P["muted"], font=(FONT, 8))


class Tile(tk.Canvas):
    """Metric tile: big value + label. The first tile uses the blue -> violet gradient."""

    def __init__(self, parent, label, grad=False):
        super().__init__(parent, height=px(84), bg=P["card"], highlightthickness=1, highlightbackground=P["border"], bd=0)
        self.label, self.value, self.grad, self.color = label, "0", grad, None
        self.bind("<Configure>", lambda e: self.draw())

    def set(self, value, color=None):
        self.value, self.color = str(value), color; self.draw()

    def draw(self):
        self.delete("all")
        W, H = self.winfo_width(), self.winfo_height()
        if W < px(40): return
        if self.grad:
            draw_grad(self, W, H, P["acc"], P["acc2"]); fg, mut, x = "#ffffff", "#e8ebff", px(18)
        else:
            self.create_rectangle(px(14), px(18), px(17), H - px(18), fill=blend(P["acc"], P["acc2"], 0.4), width=0)
            fg, mut, x = self.color or P["fg"], P["muted"], px(30)
        self.create_text(x, H * 0.4, text=self.value, anchor="w", fill=fg, font=(FONT, 20, "bold"))
        self.create_text(x, H * 0.77, text=self.label, anchor="w", fill=mut, font=(FONT, 9))


class ScrollFrame(tk.Frame):
    """A page that scrolls vertically when its content is taller than the window. Put widgets in `.body`."""

    def __init__(self, parent, bg):
        super().__init__(parent, bg=bg)
        self.columnconfigure(0, weight=1); self.rowconfigure(0, weight=1)
        self.cv = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0, yscrollincrement=px(24))
        self.sb = ttk.Scrollbar(self, orient="vertical", command=self.cv.yview)
        self.cv.configure(yscrollcommand=self.sb.set)
        self.cv.grid(row=0, column=0, sticky="nsew"); self.sb.grid(row=0, column=1, sticky="ns")
        self.body = tk.Frame(self.cv, bg=bg)
        self._win = self.cv.create_window(0, 0, window=self.body, anchor="nw")
        self.body.bind("<Configure>", lambda e: self.cv.configure(scrollregion=self.cv.bbox("all")))
        self.cv.bind("<Configure>", lambda e: self.cv.itemconfigure(self._win, width=e.width))

    def wheel(self, e):  # called by the app's single global <MouseWheel> binding
        try: w = self.winfo_containing(e.x_root, e.y_root)
        except Exception: return
        if w is None or isinstance(w, (ttk.Treeview, tk.Text, tk.Listbox)): return  # those scroll themselves
        p = w
        while p is not None and p is not self: p = getattr(p, "master", None)
        if p is self: self.cv.yview_scroll(-1 if e.delta > 0 else 1, "units")


def _num(x):
    try: return float(x)
    except Exception:
        m = re.search(r"-?\d+(?:\.\d+)?", str(x))
        return float(m.group()) if m else 0.0


def layer_wh(layer):
    """(width, height) of a layer in the current ruler units (the app sets inches while it works)."""
    b = layer.Bounds
    return abs(_num(b[2]) - _num(b[0])), abs(_num(b[3]) - _num(b[1]))


def squeeze_to(layer, target, shrink_only):
    """Scale ONLY the width so the layer is `target` wide (height stays 100%). True if it changed."""
    w, _h = layer_wh(layer)
    if target <= 0 or w <= 0: return False
    if shrink_only and w <= target * 1.001: return False
    if abs(w - target) <= target * 0.002: return False
    layer.Resize(100.0 * target / w, 100.0, 5)  # 5 = middle centre anchor
    return True


def auto_target(low):
    """Which data column a layer name is connected to automatically."""
    if "logo" in low: return "logo"
    if low in NAME_KEYS: return "name"
    if low in NUM_KEYS: return "no"
    if low in NUM1_KEYS: return "no1"
    if low in NUM2_KEYS: return "no2"
    if low in SIZE_KEYS: return "size"
    return None


def decode_bytes(raw):
    for enc in ("utf-8-sig", "cp1252", "latin-1"):  # Excel on Windows saves CSV as Windows-1252
        try: return raw.decode(enc)
        except UnicodeDecodeError: continue
    return raw.decode("utf-8", "replace")


def csv_url(u):
    """Turn a normal Google Sheets link into its CSV export link; other links are used as they are."""
    u = u.strip()
    if "docs.google.com/spreadsheets" in u:
        if "/d/e/" in u:  # "Publish to the web" link
            return u if "output=" in u else u + ("&" if "?" in u else "?") + "output=csv"
        m = re.search(r"/spreadsheets/d/([\w-]+)", u)
        if m:
            g = re.search(r"[#&?]gid=(\d+)", u)
            return "https://docs.google.com/spreadsheets/d/%s/export?format=csv" % m.group(1) + ("&gid=" + g.group(1) if g else "")
    return u


def fetch_text(url, timeout=15, limit=5000000):
    """Download a CSV / text file. Raises ConnectionError (offline) or RuntimeError (bad link) with a readable message."""
    import urllib.request, urllib.error, socket
    url = csv_url(url)
    req = urllib.request.Request(url, headers={"User-Agent": "QOWSizingAutomationPro/" + APP_VER, "Accept": "text/csv,text/plain,*/*"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r: raw = r.read(limit + 1)
    except urllib.error.HTTPError as e:
        raise RuntimeError("The server answered %s. For Google Sheets use Share > Anyone with the link can view." % e.code)
    except (urllib.error.URLError, socket.timeout, OSError):
        raise ConnectionError("Could not reach the internet - you are offline or the site is blocked.")
    if len(raw) > limit: raise RuntimeError("That file is too large to be a player list.")
    text = decode_bytes(raw)
    if re.match(r"\s*<(!doctype|html)", text, re.I):
        raise RuntimeError("That link returned a web page, not CSV data. For Google Sheets use Share > Anyone with the link can view.")
    return text


def walk(container):
    for l in container.ArtLayers:
        yield l
    for s in container.LayerSets:
        yield from walk(s)


def canon(size):
    return SIZE_ALIAS.get(_k(size))


def scan_layers(container, path=()):
    """[(path, index, lower-case name)] for every art layer. `path` = LayerSet indexes from the document,
    so the same layer can be found again in a duplicate of the document without walking it again."""
    out = []
    arts = container.ArtLayers
    for i in range(1, arts.Count + 1):
        out.append((path, i, arts.Item(i).Name.lower().strip()))
    sets = container.LayerSets
    for j in range(1, sets.Count + 1):
        out += scan_layers(sets.Item(j), path + (j,))
    return out


def classify(scan, cmap=None, keep=()):
    """Sort layers into what gets filled (name / no / no1 / no2 / size) and what must not be distorted (logo).
    cmap = {layer name: column or "skip"} from "Connect PSD Text Layers to Columns"; keep = layer names to protect."""
    t = {"name": [], "no": [], "no1": [], "no2": [], "size": [], "logo": []}
    cmap = cmap or {}
    for path, i, n in scan:
        ref, m = (path, i), cmap.get(n)
        if n in keep: t["logo"].append(ref)          # protected from distortion, may still be filled below
        if m in COLS: t[m].append(ref)
        elif m == "skip": continue
        elif "logo" in n:
            if n not in keep: t["logo"].append(ref)
        else:
            a = auto_target(n)
            if a: t[a].append(ref)
    return t


def layer_at(doc, path, i):
    c = doc
    for j in path: c = c.LayerSets.Item(j)
    return c.ArtLayers.Item(i)


# ------------------------------------------------------------------ app
class App(tk.Tk):
    PAGES = (("dash", "⌂", "Dashboard", "Overview of your batch, setup and sizes", ("Sizing ", "Dashboard")),
             ("setup", "⚙", "Setup", "Template, export settings and file naming", ("Project ", "Setup")),
             ("sizes", "▦", "Sizes", "Size chart (inches) and garment presets", ("Size ", "Chart")),
             ("layers", "Aa", "Text & PSD", "Jersey numbers, long names and PSD matching", ("Text & ", "PSD")),
             ("roster", "☰", "Roster", "Players, numbers and sizes", ("Player ", "Roster")),
             ("run", "▶", "Run", "Batch, progress and log", ("Batch ", "Run")))

    def __init__(self):
        super().__init__()
        self.withdraw()  # hidden until the UI is fully built -> no flicker, appears instantly
        global Z, FONT
        try: Z = min(3.0, max(1.0, self.winfo_fpixels("1i") / 96.0))
        except Exception: Z = 1.0
        try:
            fams = set(tkfont.families(self))
            if FONT not in fams: FONT = next((f for f in ("Tahoma", "Arial", "Helvetica") if f in fams), "TkDefaultFont")
        except Exception:
            pass
        self.q = queue.Queue()  # worker threads -> UI thread
        threading.Thread(target=load_com, daemon=True).start()  # pywin32 loads while the UI is being built
        self.dnd_ok = False
        if TkinterDnD:
            try: TkinterDnD._require(self); self.dnd_ok = True
            except Exception: pass
        cfg = self._load_cfg()
        self.theme = cfg.get("theme") if cfg.get("theme") in ACCENTS else "Neon Blue"
        self.mode = cfg.get("mode") if cfg.get("mode") in ("neon", "dark", "light") else "neon"
        if cfg.get("ui_ver") != 2: self.mode, self.theme = "neon", "Neon Blue"  # first start of the new dashboard look
        self.page = "dash"
        try:
            import getpass; nm = getpass.getuser().replace(".", " ").replace("_", " ").strip()
        except Exception:
            nm = ""
        self.user = str(cfg.get("user") or (nm[:1].upper() + nm[1:] if nm else "there"))[:24]
        self.side_collapsed, self.ps_ver, self._dj = False, "", None
        set_palette(self.mode, self.theme)
        self.title("QOW Sizing Automation Pro")
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(px(1320), sw - 40), min(px(820), sh - 60)  # never taller than a 1366x768 laptop screen
        self.geometry("%dx%d+%d+%d" % (w, h, max(0, (sw - w) // 2), max(0, (sh - h) // 3)))
        self.minsize(min(px(1100), w), min(px(700), h)); self.configure(bg=P["bg"])
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        tc = cfg.get("text") if isinstance(cfg.get("text"), dict) else {}
        self.t = dict(jersey=tk.StringVar(value=tc.get("jersey") if tc.get("jersey") in ("same", "diff") else "same"),
                      fit_custom=tk.BooleanVar(value=bool(tc.get("fit_custom", False))),
                      fit_width=tk.StringVar(value=str(tc.get("fit_width", "13"))),
                      own=tk.BooleanVar(value=bool(tc.get("own", False))),
                      styles=tk.BooleanVar(value=bool(tc.get("styles", True))),
                      connect=tk.BooleanVar(value=bool(tc.get("connect", False))))
        cm, kp = tc.get("cmap"), tc.get("keep")
        self.cmap = {str(k).lower(): v for k, v in cm.items() if v in COLS + ("skip",)} if isinstance(cm, dict) else {}
        self.keepset = {str(x).lower() for x in kp} if isinstance(kp, list) else set()
        self.scan_rows, self.scan_doc, self._scan_busy = [], "", False
        self.tab = tk.StringVar(value="text")
        self.net_ok, self._net_busy = None, False
        self.last_url = str(cfg.get("last_url", ""))
        self.pause_ev, self.cancel_ev = threading.Event(), threading.Event()
        self.pause_ev.set()
        self.last_export = self.worker_thread = self._img = self._img_path = None
        self._pv_busy = self._ps_busy = False
        self._rj = self._sj = self._dj = None
        d = dict(tpl="", out="", garment="T-Shirt", fmt="JPG", mode="CMYK", dpi="150",
                 naming="[Garment]_[Name]_[No]", case="UPPERCASE", name="", no="", no2="", size="SMALL", search="")
        saved = cfg.get("settings") if isinstance(cfg.get("settings"), dict) else {}
        self.v = {k: tk.StringVar(value=str(saved.get(k, x)) if k in SAVED else x) for k, x in d.items()}
        for k, ok in (("fmt", ("JPG", "PNG", "PDF")), ("mode", ("RGB", "CMYK")), ("dpi", ("72", "150", "300")),
                      ("case", ("UPPERCASE", "lowercase", "Title Case", "As Typed"))):
            if self.v[k].get() not in ok: self.v[k].set(d[k])
        if not os.path.isfile(self.v["tpl"].get()): self.v["tpl"].set("")
        if not os.path.isdir(self.v["out"].get()): self.v["out"].set("")
        if self.v["garment"].get() not in GARMENT_SCALE: self.v["garment"].set("T-Shirt")
        if not self.v["naming"].get().strip(): self.v["naming"].set(d["naming"])
        self.dims = {s: (tk.StringVar(), tk.StringVar()) for s in SIZES}
        self.shutdown = tk.BooleanVar()
        self.fast = tk.BooleanVar(value=bool(cfg.get("fast", True)))
        # state that survives theme rebuilds
        self.rows, self._next_id, self.by_id = [], 1, {}
        saved_rows = []
        for it in (cfg.get("roster") if isinstance(cfg.get("roster"), list) else [])[:5000]:  # roster autosave
            if isinstance(it, list) and len(it) == 4 and all(isinstance(x, str) for x in it): saved_rows.append((it[0], it[1], it[3], it[2]))
        self.add_rows(saved_rows or [("SANTOS", "10", "Small"), ("REYES", "7", "Medium")])
        self.log_lines, self.running, self.paused = [], False, False
        self.status_text, self.prog_val, self.prog_max = "Ready.", 0, 1
        self.met_vals = {k: "0" for k in ("Total", "Success", "Failed", "Time", "ETA", "Speed")}
        self.ps_ok, self.sort_col, self.sort_rev, self._ed = None, None, False, None
        self.chips = {}; self._tb_sig = {}
        self._style(); self._build(); self.apply_preset(self.v["garment"].get())
        sd = cfg.get("dims") if isinstance(cfg.get("dims"), dict) else {}
        sd = {(canon(k) or k): v for k, v in sd.items()}  # size chart saved with the old size names
        for s in SIZES:  # restore the user's own size chart
            try:
                wv, hv = sd[s]; float(wv); float(hv)
                self.dims[s][0].set(str(wv)); self.dims[s][1].set(str(hv))
            except Exception:
                pass
        self._apply_state()
        # traces are attached after the initial fill so start-up does not trigger saves / refreshes
        self.v["search"].trace_add("write", lambda *_: self._refresh_soon())
        for k in SAVED: self.v[k].trace_add("write", lambda *_: self._save_soon())
        for a, b in self.dims.values():
            a.trace_add("write", lambda *_: self._save_soon()); b.trace_add("write", lambda *_: self._save_soon())
        self.fast.trace_add("write", lambda *_: self._save_soon())
        for k in ("tpl", "out", "garment", "fmt", "mode", "dpi"): self.v[k].trace_add("write", lambda *_: self._dash_soon())
        for a, b in self.dims.values():
            a.trace_add("write", lambda *_: self._dash_soon()); b.trace_add("write", lambda *_: self._dash_soon())
        self.bind_all("<Control-k>", self.open_quick); self.bind_all("<Control-K>", self.open_quick)
        for var in self.t.values(): var.trace_add("write", lambda *_: self._text_changed())
        self.bind_all("<MouseWheel>", self._wheel_all, add="+")
        for i, (k, *_r) in enumerate(self.PAGES, 1):
            self.bind_all(f"<Control-Key-{i}>", lambda e, k=k: self.show_page(k))
        self.update_idletasks(); self.deiconify()
        self.after(10, self._pump); self.after(1200, self.check_ps); self.after(2500, self.check_net); self.after(100, self._tick)

    # ---------- styling ----------
    def _style(self):
        s = ttk.Style(self); s.theme_use("clam")
        s.configure("TCombobox", fieldbackground=P["field"], background=P["field"], foreground=P["fg"], arrowcolor=P["muted"],
                    bordercolor=P["border"], lightcolor=P["field"], darkcolor=P["field"], selectbackground=P["field"],
                    selectforeground=P["fg"], padding=4, arrowsize=14)
        s.map("TCombobox", fieldbackground=[("readonly", P["field"])], foreground=[("readonly", P["fg"])],
              bordercolor=[("focus", P["acc"]), ("hover", P["acc"])], background=[("active", P["field"])],
              arrowcolor=[("hover", P["acc_text"])])
        for opt, val in (("background", P["card"]), ("foreground", P["fg"]), ("selectBackground", P["acc"]),
                         ("selectForeground", P["acc_fg"]), ("font", (FONT, 10))):
            self.option_add(f"*TCombobox*Listbox.{opt}", val)
        s.configure("Q.Horizontal.TProgressbar", background=P["acc"], troughcolor=P["field"], bordercolor=P["field"],
                    lightcolor=P["acc"], darkcolor=P["acc"], thickness=10)
        s.configure("Q.Treeview", background=P["card"], fieldbackground=P["card"], foreground=P["fg"], bordercolor=P["card"],
                    lightcolor=P["card"], darkcolor=P["card"], rowheight=px(28), font=(FONT, 10), borderwidth=0)
        s.map("Q.Treeview", background=[("selected", P["acc"])], foreground=[("selected", P["acc_fg"])])
        s.configure("Q.Treeview.Heading", background=P["field"], foreground=P["muted"], relief="flat",
                    font=(FONT, 9, "bold"), padding=(8, 6), borderwidth=0)
        s.map("Q.Treeview.Heading", background=[("active", P["border"])], foreground=[("active", P["fg"])])
        s.configure("Vertical.TScrollbar", background=P["field"], troughcolor=P["card"], bordercolor=P["card"],
                    arrowcolor=P["muted"], lightcolor=P["field"], darkcolor=P["field"])
        s.map("Vertical.TScrollbar", background=[("active", P["border"])])

    # ---------- widget helpers ----------
    def lbl(self, parent, text, muted=False, size=9, bold=True, fg=None, **kw):
        return tk.Label(parent, text=text, bg=kw.pop("bg", parent.cget("bg")), fg=fg or (P["muted"] if muted else P["fg"]),
                        font=(FONT, size, "bold" if bold else "normal"), **kw)

    def card(self, parent, title=None):
        o = tk.Frame(parent, bg=P["card"], highlightthickness=1, highlightbackground=P["border"])
        if title: tk.Label(o, text=title.upper(), bg=P["card"], fg=P["muted"], font=(FONT, 8, "bold")).pack(anchor="w", padx=16, pady=(12, 0))
        b = tk.Frame(o, bg=P["card"]); b.pack(fill="both", expand=True, padx=16, pady=(6, 14))
        return o, b

    def btn(self, parent, text, cmd, kind="secondary", **kw):
        return RBtn(parent, text, cmd, kind, **kw)

    def entry(self, parent, var, w=18, **kw):
        return tk.Entry(parent, textvariable=var, width=w, bg=P["field"], fg=P["fg"], insertbackground=P["fg"], relief="flat",
                        highlightthickness=1, highlightbackground=P["border"], highlightcolor=P["acc"], font=(FONT, 10), **kw)

    def combo(self, parent, var, vals, w=18):
        return ttk.Combobox(parent, textvariable=var, values=vals, width=w, state="readonly", font=(FONT, 10))

    def badge(self, parent, text, color):
        return tk.Label(parent, text=text, fg=color, bg=blend(color, parent.cget("bg"), 0.82), font=(FONT, 9, "bold"), padx=10, pady=3)

    def hover_bind(self, w, base, over):
        w.bind("<Enter>", lambda e: w.config(bg=over)); w.bind("<Leave>", lambda e: w.config(bg=base))

    # ---------- layout ----------
    def _build(self):
        self.chips = {}
        self.columnconfigure(1, weight=1); self.rowconfigure(0, weight=1)
        self._sidebar()
        main = tk.Frame(self, bg=P["bg"]); main.grid(row=0, column=1, sticky="nsew")
        main.columnconfigure(0, weight=1); main.rowconfigure(1, weight=1)
        bg = P["bg"]
        hd = tk.Frame(main, bg=bg); hd.grid(row=0, column=0, sticky="ew", padx=24, pady=(14, 6)); hd.columnconfigure(0, weight=1)
        L = tk.Frame(hd, bg=bg); L.grid(row=0, column=0, sticky="nw")
        eb = tk.Frame(L, bg=bg); eb.pack(anchor="w")
        tk.Frame(eb, bg=P["acc"], width=3, height=px(12)).pack(side="left")
        tk.Label(eb, text="QOW Sizing Automation", bg=bg, fg=P["acc_text"], font=(FONT, 8, "bold")).pack(side="left", padx=8)
        tr = tk.Frame(L, bg=bg); tr.pack(anchor="w", pady=(2, 0))
        self.h_t1 = tk.Label(tr, bg=bg, fg=P["fg"], font=(FONT, 22, "bold")); self.h_t1.pack(side="left")
        self.h_t2 = tk.Label(tr, bg=bg, fg=P["acc_text"], font=(FONT, 22, "bold")); self.h_t2.pack(side="left")
        self.h_sub = tk.Label(L, bg=bg, fg=P["muted"], font=(FONT, 10)); self.h_sub.pack(anchor="w")
        self.h_info = tk.Label(L, bg=bg, fg=P["muted"], font=(FONT, 9)); self.h_info.pack(anchor="w", pady=(6, 0))
        R = tk.Frame(hd, bg=bg); R.grid(row=0, column=1, sticky="ne")
        r1 = tk.Frame(R, bg=bg); r1.pack(anchor="e")
        self.ps_badge = tk.Label(r1, font=(FONT, 9, "bold"), padx=12, pady=5); self.ps_badge.pack(side="left", padx=(0, 8))
        self.net_badge = tk.Label(r1, font=(FONT, 9, "bold"), padx=12, pady=5); self.net_badge.pack(side="left", padx=(0, 8))
        self.btn(r1, "?", self._help, w=36, h=36).pack(side="left", padx=(0, 8))
        self.av = tk.Canvas(r1, width=px(44), height=px(44), bg=bg, highlightthickness=0, cursor="hand2"); self.av.pack(side="left")
        wl = tk.Frame(r1, bg=bg, cursor="hand2"); wl.pack(side="left", padx=(8, 0))
        tk.Label(wl, text="Welcome back,", bg=bg, fg=P["muted"], font=(FONT, 8), cursor="hand2").pack(anchor="w")
        tk.Label(wl, text=self.user + "  ⌄", bg=bg, fg=P["fg"], font=(FONT, 11, "bold"), cursor="hand2").pack(anchor="w")
        for w in (self.av, wl, *wl.winfo_children()): w.bind("<Button-1>", lambda e: self.edit_user())
        r2 = tk.Frame(R, bg=bg); r2.pack(anchor="e", pady=(10, 0))
        chip = tk.Frame(r2, bg=P["card"], highlightthickness=1, highlightbackground=P["border"]); chip.pack(side="left", padx=(0, 8))
        self.clk_date = tk.Label(chip, bg=P["card"], fg=P["fg"], font=(FONT, 9, "bold"), padx=10, pady=8); self.clk_date.pack(side="left")
        tk.Frame(chip, bg=P["border"], width=1).pack(side="left", fill="y", pady=6)
        self.clk_time = tk.Label(chip, bg=P["card"], fg=P["acc_text"], font=(FONT, 9, "bold"), padx=10, pady=8, width=11); self.clk_time.pack(side="left")
        self.btn(r2, "Quick actions   Ctrl+K", self.open_quick, "primary", h=36, size=8).pack(side="left", padx=(0, 8))
        self.btn(r2, "≡", self.open_menu, w=40, h=36).pack(side="left")
        self._tick_once()
        self.stage = tk.Frame(main, bg=bg); self.stage.grid(row=1, column=0, sticky="nsew", padx=24, pady=(0, 14))
        self.stage.columnconfigure(0, weight=1); self.stage.rowconfigure(0, weight=1)
        self.pages = {"dash": self._pg_dash(self.stage), "setup": self._pg_setup(self.stage), "sizes": self._pg_sizes(self.stage),
                      "layers": self._pg_layers(self.stage), "roster": self._pg_roster(self.stage), "run": self._pg_run(self.stage)}
        for f in self.pages.values(): f.grid(row=0, column=0, sticky="nsew")
        self.show_page(self.page, save=False)
        if self.dnd_ok:
            for w in (self, *self.pages.values()): self._dnd(w)

    def _sidebar(self):
        col, bg = self.side_collapsed, P["side"]
        sb = tk.Frame(self, bg=bg, width=px(66 if col else 222)); sb.grid(row=0, column=0, sticky="nsew")
        sb.pack_propagate(False); sb.grid_propagate(False); self.sb = sb
        bot = tk.Frame(sb, bg=bg); bot.pack(side="bottom", fill="x", padx=12, pady=14)
        self.btn(bot, "◐" if col else "◐   Appearance", self.open_appearance, w=42 if col else 196, h=40).pack()
        if not col: tk.Label(bot, text="© QOW Sizing Automation Pro", bg=bg, fg=P["muted"], font=(FONT, 8)).pack(pady=(14, 0))
        logo = tk.Frame(sb, bg=bg); logo.pack(fill="x", padx=12 if col else 16, pady=(20, 14))
        q = tk.Canvas(logo, width=px(42), height=px(42), bg=bg, highlightthickness=0, cursor="hand2"); q.pack(side="left")
        rr(q, 1, 1, px(41), px(41), px(12), fill=blend(P["acc"], P["acc2"], 0.35), outline="")
        q.create_text(px(21), px(21), text="Q", fill="#ffffff", font=(FONT, 17, "bold"))
        if col:
            q.bind("<Button-1>", lambda e: self.toggle_side())
        else:
            c2 = tk.Frame(logo, bg=bg); c2.pack(side="left", padx=10)
            tk.Label(c2, text="QOW", bg=bg, fg=P["fg"], font=(FONT, 18, "bold")).pack(anchor="w")
            tk.Label(c2, text="Sizing Automation Pro", bg=bg, fg=P["muted"], font=(FONT, 8)).pack(anchor="w")
            ham = tk.Label(logo, text="≡", bg=bg, fg=P["muted"], font=(FONT, 16), cursor="hand2"); ham.pack(side="right")
            ham.bind("<Button-1>", lambda e: self.toggle_side())
            self.ps_pill = tk.Label(sb, text="", bg=bg, fg=P["fg"], font=(FONT, 8, "bold"), padx=10, pady=6, highlightthickness=1,
                                    highlightbackground=blend(P["acc"], bg, 0.3))
            self.ps_pill.pack(fill="x", padx=16, pady=(0, 18))
            tk.Label(sb, text="MENU", bg=bg, fg=P["muted"], font=(FONT, 8, "bold")).pack(anchor="w", padx=20, pady=(0, 6))
        self.nav = {}
        for key, icon, title, *_ in self.PAGES:
            cv = tk.Canvas(sb, height=px(46), bg=bg, highlightthickness=0, cursor="hand2"); cv.pack(fill="x", padx=6 if col else 10, pady=2)
            self.nav[key] = cv
            cv.bind("<Configure>", lambda e, k=key: self._nav_paint(k))
            cv.bind("<Button-1>", lambda e, k=key: self.show_page(k))
            cv.bind("<Enter>", lambda e, k=key: self._nav_paint(k, True)); cv.bind("<Leave>", lambda e, k=key: self._nav_paint(k, False))

    def toggle_side(self):
        self.side_collapsed = not self.side_collapsed
        self.sb.destroy(); self._sidebar(); self.paint_ps()
        self.update_idletasks()
        for k in self.nav: self._nav_paint(k)

    def _nav_paint(self, key, hover=False):
        cv = self.nav.get(key)
        if cv is None: return
        try:
            W, H = cv.winfo_width(), cv.winfo_height()
            if W < 20: return
            cv.delete("all"); active = key == self.page
            if active: draw_grad(cv, W, H, P["acc"], P["acc2"]); fg = "#ffffff"
            elif hover: cv.create_rectangle(0, 0, W, H, fill=P["field"], width=0); fg = P["fg"]
            else: fg = P["muted"]
            info = next(p for p in self.PAGES if p[0] == key)
            cv.create_text(W / 2 if self.side_collapsed else px(26), H / 2, text=info[1], fill=fg, font=(FONT, 12, "bold"))
            if not self.side_collapsed: cv.create_text(px(52), H / 2, text=info[2], anchor="w", fill=fg, font=(FONT, 11, "bold"))
        except tk.TclError: pass

    def show_page(self, key, save=True):
        self.end_edit(True)
        self.page = key; self.pages[key].tkraise()
        for k in self.nav: self._nav_paint(k)
        info = next(p for p in self.PAGES if p[0] == key)
        self.h_t1.config(text=info[4][0]); self.h_t2.config(text=info[4][1]); self.h_sub.config(text=info[3])
        if key == "dash": self.refresh_dash()
        if save: self._save()

    # ---------- header: clock, user, quick actions, menu, help ----------
    def _tick_once(self):
        t = time.localtime()
        try:
            self.clk_date.config(text=f"{t.tm_mday} {time.strftime('%B %Y', t)}")
            self.clk_time.config(text=time.strftime("%I:%M:%S %p", t).lstrip("0"))
        except (AttributeError, tk.TclError): pass

    def _tick(self):  # one loop for the whole session; the labels are looked up fresh so theme rebuilds are fine
        self._tick_once(); self.after(1000, self._tick)

    def _paint_avatar(self):
        c = getattr(self, "av", None)
        if c is None: return
        try:
            c.delete("all"); s_ = px(44)
            c.create_oval(2, 2, s_ - 2, s_ - 2, fill=P["acc_dim"], outline=P["acc"], width=2)
            c.create_text(s_ / 2, s_ / 2, text=(self.user[:1] or "?").upper(), fill=P["acc_text"], font=(FONT, 14, "bold"))
            col = {True: P["ok"], None: P["muted"]}.get(self.ps_ok, P["warn"])
            c.create_oval(s_ - px(15), s_ - px(15), s_ - px(3), s_ - px(3), fill=col, outline=P["bg"], width=2)
        except tk.TclError: pass

    def edit_user(self):
        from tkinter import simpledialog
        n = simpledialog.askstring("Your name", "Name shown in the welcome message:", initialvalue=self.user, parent=self)
        if n and n.strip():
            self.user = n.strip()[:24]; self._save(); self.after(10, self._restyle)

    def _help(self):
        lines = [f"Ctrl+{i}    {p[2]}" for i, p in enumerate(self.PAGES, 1)]
        messagebox.showinfo("Keyboard shortcuts", "\n".join(lines) + "\nCtrl+K    Quick actions\nCtrl+A    Select all players (Roster)\nDelete    Remove selected players\n\n"
                            "Works offline: only 'From Link' needs internet.")

    def open_menu(self):
        m = tk.Menu(self, tearoff=0, bg=P["card"], fg=P["fg"], activebackground=P["acc"], activeforeground=P["acc_fg"], bd=0)
        m.add_command(label="Appearance…", command=self.open_appearance)
        m.add_command(label="Expand menu" if self.side_collapsed else "Collapse menu", command=self.toggle_side)
        m.add_separator()
        m.add_command(label="Open output folder", command=self.open_out); m.add_command(label="Export roster CSV…", command=self.export_csv)
        m.add_command(label="Keyboard shortcuts", command=self._help)
        x, y = self.winfo_pointerxy(); m.tk_popup(x, y)

    def open_quick(self, e=None):
        d0 = getattr(self, "_q_dlg", None)
        if d0 is not None and d0.winfo_exists(): d0.lift(); return "break"
        acts = [(f"Go to {p[2]}", (lambda k=p[0]: self.show_page(k)), f"Ctrl+{i}") for i, p in enumerate(self.PAGES, 1)]
        acts += [("Start batch", self.start, ""), ("Retry failed rows", self.retry_failed, ""), ("Scan Photoshop file", self.scan_psd, ""),
                 ("Validate PSD template", self.validate, ""), ("Import players from CSV", self.import_csv, ""),
                 ("Import players from link (online)", self.import_link, ""), ("Export roster CSV", self.export_csv, ""),
                 ("Open output folder", self.open_out, ""), ("Appearance", self.open_appearance, ""), ("Keyboard shortcuts", self._help, "")]
        d = tk.Toplevel(self); self._q_dlg = d
        d.title("Quick actions"); d.configure(bg=P["card"]); d.transient(self); d.resizable(False, False)
        pad = tk.Frame(d, bg=P["card"]); pad.pack(padx=18, pady=16)
        q = tk.StringVar(); ent = self.entry(pad, q, 44); ent.pack(fill="x", ipady=6)
        lb = tk.Listbox(pad, width=52, height=11, bg=P["field"], fg=P["fg"], selectbackground=P["acc"], selectforeground=P["acc_fg"],
                        relief="flat", highlightthickness=0, activestyle="none", font=(FONT, 10), bd=0)
        lb.pack(fill="x", pady=(10, 0)); shown = []

        def fill(*_):
            lb.delete(0, "end"); shown.clear(); t = q.get().strip().lower()
            for lab, fn, key in acts:
                if t in lab.lower(): shown.append(fn); lb.insert("end", f"{lab}" + (f"      {key}" if key else ""))
            if shown: lb.selection_set(0)

        def run(_e=None):
            sel = lb.curselection()
            if not sel: return
            fn = shown[sel[0]]; d.destroy(); self.after(40, fn)

        def move(dx):
            sel = lb.curselection()
            if shown:
                i = max(0, min(len(shown) - 1, (sel[0] if sel else 0) + dx)); lb.selection_clear(0, "end"); lb.selection_set(i); lb.see(i)
            return "break"
        q.trace_add("write", fill); fill()
        ent.bind("<Return>", run); ent.bind("<Down>", lambda e: move(1)); ent.bind("<Up>", lambda e: move(-1))
        lb.bind("<Double-1>", run); d.bind("<Escape>", lambda e: d.destroy())
        d.update_idletasks()
        d.geometry("+%d+%d" % (self.winfo_rootx() + max(0, (self.winfo_width() - d.winfo_width()) // 2), self.winfo_rooty() + px(110)))
        ent.focus_set()
        return "break"

    def open_appearance(self):
        d0 = getattr(self, "_app_dlg", None)
        if d0 is not None and d0.winfo_exists(): d0.lift(); return
        d = tk.Toplevel(self); self._app_dlg = d
        d.title("Appearance"); d.configure(bg=P["card"]); d.transient(self); d.resizable(False, False)
        pad = tk.Frame(d, bg=P["card"]); pad.pack(padx=26, pady=22)
        tk.Label(pad, text="Appearance", bg=P["card"], fg=P["fg"], font=(FONT, 15, "bold")).pack(anchor="w")
        tk.Label(pad, text="Pick a theme and an accent colour. Your choice is remembered.", bg=P["card"], fg=P["muted"], font=(FONT, 9)).pack(anchor="w", pady=(2, 16))
        tk.Label(pad, text="THEME", bg=P["card"], fg=P["muted"], font=(FONT, 8, "bold")).pack(anchor="w")
        row = tk.Frame(pad, bg=P["card"]); row.pack(anchor="w", pady=(6, 16))
        for mode, name in (("light", "Light"), ("neon", "Neon"), ("dark", "Dark")):
            q = palette(mode, self.theme); sel = self.mode == mode
            c = tk.Canvas(row, width=px(150), height=px(112), bg=P["card"], highlightthickness=0, cursor="hand2"); c.pack(side="left", padx=(0, 12))
            rr(c, 2, 2, px(148), px(88), px(10), fill=q["bg"], outline=P["acc"] if sel else P["border"], width=3 if sel else 1)
            c.create_rectangle(px(9), px(9), px(42), px(81), fill=q["side"], width=0)
            c.create_rectangle(px(14), px(16), px(37), px(26), fill=blend(q["acc"], q["acc2"], 0.4), width=0)
            for yy in (34, 44, 54): c.create_rectangle(px(14), px(yy), px(37), px(yy + 6), fill=q["border"], width=0)
            for (x1, y1, x2, y2) in ((50, 11, 140, 44), (50, 50, 140, 80)):
                c.create_rectangle(px(x1), px(y1), px(x2), px(y2), fill=q["card"], outline=q["border"])
                c.create_rectangle(px(x1 + 8), px(y1 + 8), px(x1 + 40), px(y1 + 13), fill=q["fg"], width=0)
                c.create_rectangle(px(x1 + 8), px(y1 + 19), px(x2 - 10), px(y1 + 24), fill=q["acc"], width=0)
            c.create_text(px(75), px(101), text=name + ("  ✓" if sel else ""), fill=P["fg"], font=(FONT, 9, "bold"))
            c.bind("<Button-1>", lambda e, m=mode: self.set_look(mode=m))
        tk.Label(pad, text="ACCENT COLOUR", bg=P["card"], fg=P["muted"], font=(FONT, 8, "bold")).pack(anchor="w")
        dots = tk.Frame(pad, bg=P["card"]); dots.pack(anchor="w", pady=(6, 2))
        nm = tk.Label(pad, text=self.theme, bg=P["card"], fg=P["muted"], font=(FONT, 9)); nm.pack(anchor="w", pady=(2, 0))
        for name, color in ACCENTS.items():
            c = tk.Canvas(dots, width=px(34), height=px(34), bg=P["card"], highlightthickness=0, cursor="hand2"); c.pack(side="left", padx=2)
            c.create_oval(px(4), px(4), px(30), px(30), fill=color, outline=P["fg"] if name == self.theme else color, width=3)
            c.bind("<Button-1>", lambda e, n=name: self.set_look(accent=n))
            c.bind("<Enter>", lambda e, n=name: nm.config(text=n)); c.bind("<Leave>", lambda e: nm.config(text=self.theme))
        self.btn(pad, "Close", d.destroy, "primary", w=100).pack(anchor="e", pady=(14, 0))
        d.bind("<Escape>", lambda e: d.destroy())
        d.update_idletasks()
        d.geometry("+%d+%d" % (self.winfo_rootx() + max(0, (self.winfo_width() - d.winfo_width()) // 2), self.winfo_rooty() + px(90)))

    # ---------- Dashboard ----------
    def sec_head(self, parent, eyebrow, title):
        f = tk.Frame(parent, bg=P["bg"])
        e = tk.Frame(f, bg=P["bg"]); e.pack(anchor="w")
        tk.Frame(e, bg=P["acc"], width=3, height=px(11)).pack(side="left")
        tk.Label(e, text=eyebrow, bg=P["bg"], fg=P["acc_text"], font=(FONT, 8, "bold")).pack(side="left", padx=8)
        tk.Label(f, text=title, bg=P["bg"], fg=P["fg"], font=(FONT, 16, "bold")).pack(anchor="w", pady=(2, 0))
        return f

    def dcard(self, parent, icon, title):
        card = P["card"]
        o = tk.Frame(parent, bg=card, highlightthickness=1, highlightbackground=P["border"])
        tk.Frame(o, bg=blend(P["acc"], card, 0.35), height=2).pack(fill="x")  # glowing top edge
        if title:
            h = tk.Frame(o, bg=card); h.pack(fill="x", padx=16, pady=(14, 8))
            tk.Label(h, text=icon, bg=P["acc_dim"], fg=P["acc_text"], font=(FONT, 11, "bold"), width=3, pady=4, highlightthickness=1,
                     highlightbackground=blend(P["acc"], card, 0.5)).pack(side="left")
            tk.Label(h, text=title, bg=card, fg=P["fg"], font=(FONT, 11, "bold")).pack(side="left", padx=14)
        b = tk.Frame(o, bg=card); b.pack(fill="both", expand=True, padx=16, pady=(0, 16))
        return o, b

    def _legend(self, parent, n):
        bg = parent.cget("bg"); f = tk.Frame(parent, bg=bg); rows = []
        for _ in range(n):
            r = tk.Frame(f, bg=bg); r.pack(anchor="w", pady=2)
            d = tk.Label(r, text="●", bg=bg, font=(FONT, 8)); d.pack(side="left")
            t = tk.Label(r, text="", bg=bg, fg=P["fg"], font=(FONT, 9)); t.pack(side="left", padx=6)
            rows.append((d, t))
        return f, rows

    @staticmethod
    def _set_legend(rows, items):
        for (d, t), (txt, col) in zip(rows, items): d.config(fg=col); t.config(text=txt)

    def _pg_dash(self, parent):
        sf = ScrollFrame(parent, P["bg"]); body = sf.body; body.columnconfigure(0, weight=1); card, bg = P["card"], P["bg"]
        r = [0]

        def head(eb, ttl, top=0):
            self.sec_head(body, eb, ttl).grid(row=r[0], column=0, sticky="ew", pady=(top, 10)); r[0] += 1

        def band(cols):
            f = tk.Frame(body, bg=bg); f.grid(row=r[0], column=0, sticky="ew"); r[0] += 1
            for i, w in enumerate(cols): f.columnconfigure(i, weight=w, uniform="b%d" % r[0])
            return f
        # ---- live progress
        head("Live progress", "Batch overview")
        top = band((2, 5))
        o = tk.Frame(top, bg=card, highlightthickness=1, highlightbackground=P["border"]); o.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        tk.Frame(o, bg=blend(P["acc"], card, 0.35), height=2).pack(fill="x")
        self.dn_main = Donut(o, 190, 24); self.dn_main.pack(pady=(40, 18))
        lg, self.lg_main = self._legend(o, 3); lg.pack(pady=(0, 30))
        right = tk.Frame(top, bg=bg); right.grid(row=0, column=1, sticky="nsew"); right.columnconfigure(0, weight=1)
        o, b = self.dcard(right, "▤", "Size wise"); o.grid(row=0, column=0, sticky="ew", pady=(0, 14))
        self.tb_size = tk.Frame(b, bg=card); self.tb_size.pack(fill="x")
        o, b = self.dcard(right, "✓", "Readiness"); o.grid(row=1, column=0, sticky="ew")
        self.tb_ready = tk.Frame(b, bg=card); self.tb_ready.pack(fill="x")
        # ---- configuration
        head("Configuration", "Setup at a glance", 20)
        cf = band((2, 2, 3))
        for c, (attr, ttl_col) in enumerate((("dn_roster", "roster"), ("dn_exp", "exp"))):
            o, b = self.dcard(cf, "", None); o.grid(row=0, column=c, sticky="nsew", padx=(0, 14))
            b.pack_configure(pady=(14, 16))
            dn = Donut(b, 110, 14); dn.pack(side="left"); setattr(self, attr, dn)
            tx = tk.Frame(b, bg=card); tx.pack(side="left", padx=16)
            ttl = tk.Label(tx, text="", bg=card, font=(FONT, 12, "bold")); ttl.pack(anchor="w", pady=(0, 6))
            lg, rows = self._legend(tx, 2); lg.pack(anchor="w")
            setattr(self, "ttl_" + ttl_col, ttl); setattr(self, "lg_" + ttl_col, rows)
        o, b = self.dcard(cf, "", None); o.grid(row=0, column=2, sticky="nsew"); b.pack_configure(pady=(18, 16))
        self.stat = []
        for c, lab in enumerate(("Sizes in chart", "Garment", "Format", "Colour mode")):
            b.columnconfigure(c, weight=1, uniform="st")
            f = tk.Frame(b, bg=card); f.grid(row=0, column=c, sticky="w", padx=6)
            tk.Frame(f, bg=blend(P["acc"], P["acc2"], 0.4), width=3, height=px(46)).pack(side="left", padx=(0, 10))
            col = tk.Frame(f, bg=card); col.pack(side="left")
            v = tk.Label(col, text="", bg=card, fg=P["acc_text"], font=(FONT, 15, "bold")); v.pack(anchor="w", pady=(6, 0))
            tk.Label(col, text=lab, bg=card, fg=P["muted"], font=(FONT, 9)).pack(anchor="w")
            self.stat.append(v)
        # ---- metrics
        head("Metrics", "Batch details", 20)
        mt = tk.Frame(body, bg=bg); mt.grid(row=r[0], column=0, sticky="ew"); r[0] += 1
        self.dt = {}
        for i, (k, lab) in enumerate((("Total", "Total players"), ("Success", "Exported"), ("Failed", "Failed"), ("Time", "Elapsed"), ("ETA", "ETA"), ("Speed", "Speed"))):
            mt.columnconfigure(i, weight=1, uniform="mt")
            t = Tile(mt, lab, grad=(i == 0)); t.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 8, 0)); self.dt[k] = t
        # ---- size analytics
        head("Size analytics", "Sizes", 20)
        an = band((1, 1))
        o, b = self.dcard(an, "◔", "Players per size"); o.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        b.columnconfigure(1, weight=1)
        inf = tk.Frame(b, bg=card); inf.grid(row=0, column=0, sticky="sw", padx=(0, 10))
        self.pp_big = tk.Label(inf, bg=card, fg=P["fg"], font=(FONT, 26, "bold")); self.pp_big.pack(anchor="w")
        tk.Label(inf, text="players", bg=card, fg=P["fg"], font=(FONT, 11)).pack(anchor="w")
        self.pp_note = tk.Label(inf, bg=card, fg=P["ok"], font=(FONT, 8)); self.pp_note.pack(anchor="w", pady=(6, 0))
        self.ch_players = BarChart(b, 230); self.ch_players.grid(row=0, column=1, sticky="nsew")
        o, b = self.dcard(an, "▦", "Size chart (inches)"); o.grid(row=0, column=1, sticky="nsew")
        b.columnconfigure(1, weight=1)
        inf = tk.Frame(b, bg=card); inf.grid(row=0, column=0, sticky="sw", padx=(0, 10))
        self.sc_big = tk.Label(inf, bg=card, fg=P["fg"], font=(FONT, 26, "bold")); self.sc_big.pack(anchor="w")
        tk.Label(inf, text="widest", bg=card, fg=P["fg"], font=(FONT, 11)).pack(anchor="w")
        tk.Label(inf, text="width bars · height below", bg=card, fg=P["ok"], font=(FONT, 8)).pack(anchor="w", pady=(6, 0))
        self.ch_dims = BarChart(b, 230); self.ch_dims.grid(row=0, column=1, sticky="nsew")
        tk.Frame(body, bg=bg, height=px(10)).grid(row=r[0], column=0)
        return sf

    def size_dims(self):
        """{size: (width, height)} for every size whose two numbers are valid."""
        out = {}
        for sz in SIZES:
            try:
                w, h = (float(x.get().replace(",", ".")) for x in self.dims[sz])
                if w > 0 and h > 0: out[sz] = (w, h)
            except ValueError: pass
        return out

    def fill_table(self, name, frame, cols, rows, empty=""):
        sig = (tuple(cols), tuple((tuple(c), t) for c, t in rows), empty, P["card"], P["acc"])
        if self._tb_sig.get(name) == sig: return  # nothing changed -> no flicker
        self._tb_sig[name] = sig
        for w in frame.winfo_children(): w.destroy()
        card = P["card"]
        hd = tk.Frame(frame, bg=card, height=px(26)); hd.pack(fill="x"); hd.pack_propagate(False)
        for title, rx, anc in cols: tk.Label(hd, text=title, bg=card, fg=P["muted"], font=(FONT, 8)).place(relx=rx, rely=0.5, anchor=anc)
        tones = {"ok": blend(P["ok"], card, 0.82), "err": blend(P["err"], card, 0.8), "warn": blend(P["warn"], card, 0.82), "": P["row"]}
        for cells, tone in rows:
            fr = tk.Frame(frame, bg=tones[tone], height=px(38)); fr.pack(fill="x", pady=3); fr.pack_propagate(False)
            for (title, rx, anc), txt in zip(cols, cells):
                tk.Label(fr, text=txt, bg=tones[tone], fg=P["fg"], font=(FONT, 9)).place(relx=rx, rely=0.5, anchor=anc)
        if not rows and empty: tk.Label(frame, text=empty, bg=card, fg=P["muted"], font=(FONT, 9)).pack(pady=14)

    def _dash_soon(self):
        if getattr(self, "_dj", None): return  # a refresh is already queued: bursts (a running batch) collapse into one
        self._dj = self.after(250, self.refresh_dash)

    def refresh_dash(self):
        self._dj = None
        if not hasattr(self, "dn_main"): return
        try: self._refresh_dash()
        except tk.TclError: pass

    @staticmethod
    def _short(path, n=46):
        return path if len(path) <= n else "…" + path[-(n - 1):]

    def _refresh_dash(self):
        rows, total = self.rows, len(self.rows)
        done = sum(r["run"].startswith("✔") for r in rows); fail = sum(r["run"].startswith("✘") for r in rows); pend = total - done - fail
        dims = self.size_dims(); iss = self.issues(); warn_n = sum(v[1] == "warn" for v in iss.values()); err_n = sum(v[1] == "err" for v in iss.values())
        garment, fmt, dpi, cmode = self.v["garment"].get(), self.v["fmt"].get(), self.v["dpi"].get(), self.v["mode"].get()
        pct = lambda a, b: round(100 * a / b) if b else 0
        self.h_info.config(text=f"{total} player{'s' * (total != 1)} · {len(SIZES)} sizes · {garment} · {fmt} {dpi} dpi")
        # donuts
        fr = lambda n: n / total if total else 0
        self.dn_main.set([(fr(done), P["ok"]), (fr(fail), P["err"]), (fr(pend), P["acc"])], f"{pct(done, total)}%")
        self._set_legend(self.lg_main, [(f"Exported ({done})", P["ok"]), (f"Pending ({pend})", P["acc"]), (f"Failed ({fail})", P["err"])])
        ready = total - len(iss)
        self.dn_roster.set([(fr(ready), P["acc"]), (fr(len(iss)), P["warn"])], f"{pct(ready, total)}%")
        self.ttl_roster.config(text=f"Roster: {total}", fg=P["acc_text"])
        self._set_legend(self.lg_roster, [(f"Ready ({ready})", P["acc"]), (f"Issues ({len(iss)})", P["warn"])])
        self.dn_exp.set([(fr(done), P["ok"])], f"{pct(done, total)}%")
        self.ttl_exp.config(text=f"Exported: {done}", fg=P["ok"])
        self._set_legend(self.lg_exp, [(f"Exported ({done})", P["ok"]), (f"Remaining ({total - done})", P["acc"])])
        for v, txt in zip(self.stat, (str(len(SIZES)), garment, f"{fmt} · {dpi}", cmode)): v.config(text=txt)
        # size wise table
        cnt = Counter(canon(r["size"]) for r in rows)
        by = {sz: [0, 0, 0] for sz in SIZES}  # exported, failed, pending
        for r in rows:
            sz = canon(r["size"])
            if sz in by: by[sz][0 if r["run"].startswith("✔") else 1 if r["run"].startswith("✘") else 2] += 1
        cols = [("Size", 0.03, "w"), ("Players", 0.38, "center"), ("Exported", 0.53, "center"), ("Failed", 0.68, "center"), ("Pending", 0.82, "center"), ("%", 0.95, "center")]
        trs = [((sz, str(cnt[sz]), str(by[sz][0]), str(by[sz][1]), str(by[sz][2]), f"{pct(by[sz][0], cnt[sz])}%"), "err" if by[sz][1] else "")
               for sz in SIZES if cnt[sz]]
        self.fill_table("size", self.tb_size, cols, trs, "No players yet - add them on the Roster page.")
        # readiness table
        tpl, out = self.v["tpl"].get(), self.v["out"].get()
        ps = {True: ("Connected" + (f" · v{'.'.join(self.ps_ver.split('.')[:2])}" if self.ps_ver else ""), "ok"), False: ("Not detected (launches when the batch starts)", ""),
              None: ("Checking…", ""), "nocom": ("pywin32 is missing - cannot talk to Photoshop", "err")}[self.ps_ok]
        if self.scan_rows:
            tg = [self.target_of(x["low"]) for x in self.scan_rows if x["text"]]
            okl = "name" in tg and any(k in tg for k in ("no", "no1", "no2"))
            layers = (f"{self.scan_doc}: Player Name {'✔' if 'name' in tg else '✘'}  Number {'✔' if any(k in tg for k in ('no', 'no1', 'no2')) else '✘'}", "ok" if okl else "warn")
        else: layers = ("Not scanned yet - Text & PSD page", "")
        sizes_ok = len(dims) == len(SIZES)
        if not total: ros = ("Roster is empty", "err")
        else: ros = (f"{total} players · {warn_n} warning(s) · {err_n} invalid", "err" if err_n else "warn" if warn_n else "ok")
        net = {True: ("Online - link import available", "ok"), False: ("Offline - everything still works", "warn"), None: ("Checking…", "")}[self.net_ok]
        rd = [("PSD template", (self._short(os.path.basename(tpl)), "ok") if os.path.isfile(tpl) else ("Not selected or not found", "err")),
              ("Output folder", (self._short(out), "ok") if os.path.isdir(out) else ("Not selected or not found", "err")),
              ("Photoshop", ps), ("PSD layers", layers),
              ("Size chart", (f"{len(SIZES)} sizes · {garment}", "ok") if sizes_ok else ("Check the width / height values", "err")),
              ("Roster", ros), ("Network", net)]
        self.fill_table("ready", self.tb_ready, [("Check", 0.03, "w"), ("Status", 0.30, "w")], [((a, b[0]), b[1]) for a, b in rd])
        # metrics
        mv = self.met_vals
        idle = not self.running and mv["Total"] == "0"
        self.dt["Total"].set(str(total) if idle else mv["Total"])
        self.dt["Success"].set(mv["Success"], P["ok"] if mv["Success"] != "0" else None)
        self.dt["Failed"].set(mv["Failed"], P["err"] if mv["Failed"] != "0" else None)
        for k in ("Time", "ETA", "Speed"): self.dt[k].set(mv[k])
        # charts
        vals = [cnt[sz] for sz in SIZES]
        self.pp_big.config(text=str(total)); self.pp_note.config(text=f"{sum(1 for v in vals if v)} of {len(SIZES)} sizes used")
        self.ch_players.set(list(SIZES), vals, [f"{pct(v, total)}%" for v in vals], [str(v) if v else "" for v in vals])
        wv = [dims.get(sz, (0, 0)) for sz in SIZES]
        widest = max((w for w, _ in wv), default=0)
        self.sc_big.config(text=f'{widest:g}"')
        args = (list(SIZES), [w for w, _ in wv], [f'{h:.1f}"' for _, h in wv], [f"{w:g}" if w else "" for w, _ in wv])
        self.ch_dims.set(*args)
        ch = getattr(self, "sz_chart", None)
        if ch is not None and ch.winfo_exists(): ch.set(*args)

    def _pg_setup(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.rowconfigure(0, weight=1)
        pg.columnconfigure(0, weight=3, uniform="s"); pg.columnconfigure(1, weight=2, uniform="s")
        L = tk.Frame(pg, bg=P["bg"]); L.grid(row=0, column=0, sticky="nsew", padx=(0, 8)); L.columnconfigure(0, weight=1)
        R = tk.Frame(pg, bg=P["bg"]); R.grid(row=0, column=1, sticky="nsew", padx=(8, 0)); R.columnconfigure(0, weight=1)

        o, b = self.card(L, "Files"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12)); b.columnconfigure(1, weight=1)
        drop = tk.Label(b, text="⇩   Drop a PSD / PSB here, or a folder to set the output" if self.dnd_ok
                        else "Click Browse to choose your PSD template and output folder",
                        bg=P["field"], fg=P["muted"], font=(FONT, 10), pady=14, highlightthickness=1, highlightbackground=P["border"])
        drop.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, 10))
        for r, (t, k, cmd) in enumerate([("PSD Template", "tpl", self.pick_psd), ("Output Folder", "out", self.pick_out)], 1):
            self.lbl(b, t).grid(row=r, column=0, sticky="w", padx=(0, 12))
            self.entry(b, self.v[k], 24).grid(row=r, column=1, sticky="ew", ipady=4, pady=4)
            self.btn(b, "Browse", cmd).grid(row=r, column=2, padx=(8, 0))
        self.btn(b, "✓  Validate PSD", self.validate, "info").grid(row=3, column=1, sticky="w", pady=(8, 0))
        tips = ("Layer names:  Name / Player Name / PName   ·   Number / No / # / num1 / num2   ·   Size / Size Label / Small…\n"
                "Include “Logo” in a layer name to protect it from distortion. Different layer names? Use the Text & PSD page (Ctrl+4).")
        self.lbl(b, tips, muted=True, size=8, bold=False, justify="left").grid(row=4, column=0, columnspan=3, sticky="w", pady=(10, 0))
        if self.dnd_ok:
            for w in (drop, o): self._dnd(w)

        o, b = self.card(R, "Export settings"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        b.columnconfigure((0, 1), weight=1, uniform="e")
        for i, (t, k, vals) in enumerate([("Garment type", "garment", list(GARMENT_SCALE)), ("File format", "fmt", ["JPG", "PNG", "PDF"]),
                                          ("Colour mode", "mode", ["RGB", "CMYK"]), ("Export DPI", "dpi", ["72", "150", "300"])]):
            r, c = (i // 2) * 2, i % 2
            self.lbl(b, t).grid(row=r, column=c, sticky="w", padx=(0 if c == 0 else 8, 0))
            self.combo(b, self.v[k], vals, 16).grid(row=r + 1, column=c, sticky="ew", padx=(0 if c == 0 else 8, 0 if c else 8), pady=(2, 8))

        o, b = self.card(L, "File naming"); o.grid(row=1, column=0, sticky="ew"); b.columnconfigure(1, weight=1)
        self.lbl(b, "Naming format").grid(row=0, column=0, sticky="w", padx=(0, 12))
        self.combo(b, self.v["naming"], ["[Garment]_[Name]_[No]", "[Name]_[No]", "[No]_[Name]_[Size]", "[Size]_[Name]_[No]", "[Garment]_[Name]_[No]_[Size]"], 30).grid(row=0, column=1, sticky="ew", pady=3)
        self.lbl(b, "Auto text case").grid(row=1, column=0, sticky="w", padx=(0, 12))
        self.combo(b, self.v["case"], ["UPPERCASE", "lowercase", "Title Case", "As Typed"], 30).grid(row=1, column=1, sticky="ew", pady=3)

        o, b = self.card(R, "Quick presets"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        fl = tk.Frame(b, bg=P["card"]); fl.pack(fill="x")
        for i, g in enumerate(GARMENT_SCALE):
            self.chips[g] = self.btn(fl, g, lambda g=g: self.apply_preset(g), h=30)
            self.chips[g].grid(row=i // 3, column=i % 3, padx=3, pady=3, sticky="ew"); fl.columnconfigure(i % 3, weight=1)

        o, b = self.card(R, "Size dimensions (inches)"); o.grid(row=1, column=0, sticky="ew")
        for c, t in enumerate(("Size", "Width", "", "Height")):
            self.lbl(b, t, muted=True, size=8).grid(row=0, column=c, sticky="w", padx=3)
        for r, s_ in enumerate(SIZES, 1):
            self.lbl(b, s_).grid(row=r, column=0, sticky="w", padx=(0, 14))
            self.entry(b, self.dims[s_][0], 7, justify="center").grid(row=r, column=1, padx=3, pady=2, ipady=2)
            self.lbl(b, "×", muted=True).grid(row=r, column=2)
            self.entry(b, self.dims[s_][1], 7, justify="center").grid(row=r, column=3, padx=3, ipady=2)
        self.lbl(b, "Sample sizing presets only. Follow your official size chart.", size=8, fg=P["warn"]).grid(row=len(SIZES) + 1, column=0, columnspan=4, sticky="w", pady=(10, 0))
        return pg

    def _pg_sizes(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.rowconfigure(0, weight=1)
        pg.columnconfigure(0, weight=2, uniform="z"); pg.columnconfigure(1, weight=3, uniform="z")
        L = tk.Frame(pg, bg=P["bg"]); L.grid(row=0, column=0, sticky="nsew", padx=(0, 8)); L.columnconfigure(0, weight=1)
        R = tk.Frame(pg, bg=P["bg"]); R.grid(row=0, column=1, sticky="nsew", padx=(8, 0)); R.columnconfigure(0, weight=1); R.rowconfigure(0, weight=1)
        o, b = self.card(L, "Quick presets"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        fl = tk.Frame(b, bg=P["card"]); fl.pack(fill="x")
        for i, g in enumerate(GARMENT_SCALE):
            self.chips[g] = self.btn(fl, g, lambda g=g: self.apply_preset(g), h=30)
            self.chips[g].grid(row=i // 3, column=i % 3, padx=3, pady=3, sticky="ew"); fl.columnconfigure(i % 3, weight=1)

        o, b = self.card(L, "Size dimensions (inches)"); o.grid(row=1, column=0, sticky="ew")
        for c, t in enumerate(("Size", "Width", "", "Height")):
            self.lbl(b, t, muted=True, size=8).grid(row=0, column=c, sticky="w", padx=3)
        for r, s_ in enumerate(SIZES, 1):
            self.lbl(b, s_).grid(row=r, column=0, sticky="w", padx=(0, 14))
            self.entry(b, self.dims[s_][0], 7, justify="center").grid(row=r, column=1, padx=3, pady=2, ipady=2)
            self.lbl(b, "×", muted=True).grid(row=r, column=2)
            self.entry(b, self.dims[s_][1], 7, justify="center").grid(row=r, column=3, padx=3, ipady=2)
        self.lbl(b, "Sample sizing presets only. Follow your official size chart.", size=8, fg=P["warn"]).grid(row=len(SIZES) + 1, column=0, columnspan=4, sticky="w", pady=(10, 0))
        o, b = self.dcard(R, "▦", "Size chart preview (inches)"); o.grid(row=0, column=0, sticky="nsew")
        self.sz_chart = BarChart(b, 330); self.sz_chart.pack(fill="both", expand=True)
        self.lbl(b, "Bars = width. The small number under each size is its height. Edit the table on the left - the chart follows.",
                 muted=True, size=8, bold=False).pack(anchor="w", pady=(8, 0))
        return pg

    # ---------- Text & PSD page ----------
    def inset(self, parent):
        return tk.Frame(parent, bg=P["inset"], highlightthickness=1, highlightbackground=P["border"])

    def wrap_lbl(self, parent, text, size=8, muted=True, bold=False, pad=0, **kw):
        l = tk.Label(parent, text=text, bg=parent.cget("bg"), fg=P["muted"] if muted else P["fg"], justify="left", anchor="w",
                     font=(FONT, size, "bold" if bold else "normal"), wraplength=px(240), **kw)
        parent.bind("<Configure>", lambda e: l.config(wraplength=max(px(90), e.width - px(pad))), add="+")
        return l

    def step_head(self, parent, n, title, hint):
        f = tk.Frame(parent, bg=P["bg"])
        tk.Label(f, text="STEP", bg=P["bg"], fg=P["muted"], font=(FONT, 7, "bold")).pack(side="left", pady=(6, 0))
        tk.Label(f, text=n, bg=P["bg"], fg=P["muted"], font=(FONT, 8, "bold")).pack(side="left", padx=(5, 8), pady=(5, 0))
        tk.Label(f, text=title, bg=P["bg"], fg=P["fg"], font=(FONT, 12, "bold")).pack(side="left")
        tk.Label(f, text=hint, bg=P["bg"], fg=P["muted"], font=(FONT, 9)).pack(side="right")
        return f

    def pill(self, parent, text, color=None):
        color = color or P["muted"]
        return tk.Label(parent, text=text, fg=color, bg=parent.cget("bg"), font=(FONT, 7, "bold"), padx=7, pady=1,
                        highlightthickness=1, highlightbackground=color)

    def option_cards(self, parent, var, options):  # options: (value, glyph, title, subtitle)
        wrap, cards = tk.Frame(parent, bg=parent.cget("bg")), {}
        for c, (val, glyph, title, sub) in enumerate(options):
            wrap.columnconfigure(c, weight=1, uniform="oc")
            f = tk.Frame(wrap, cursor="hand2", highlightthickness=1); f.grid(row=0, column=c, sticky="nsew", padx=(0 if c == 0 else 6, 0))
            g = tk.Label(f, text=glyph, font=(FONT, 10, "bold"), width=4); g.pack(side="left", padx=(6, 0))
            col = tk.Frame(f); col.pack(side="left", fill="both", expand=True, padx=(0, 8), pady=8)
            t = tk.Label(col, text=title, font=(FONT, 9, "bold"), anchor="w"); t.pack(anchor="w")
            sl = tk.Label(col, text=sub, font=(FONT, 8), anchor="w", justify="left", wraplength=px(120)); sl.pack(anchor="w")
            cards[val] = (f, g, col, t, sl)
            for w in (f, g, col, t, sl): w.bind("<Button-1>", lambda e, v=val: var.set(v))

        def paint():
            for val, (f, g, col, t, sl) in cards.items():
                on = var.get() == val; bg = P["acc_dim"] if on else P["card"]
                f.config(bg=bg, highlightbackground=P["acc"] if on else P["border"])
                for w in (g, col, t, sl): w.config(bg=bg)
                g.config(fg=P["acc_text"] if on else P["muted"]); t.config(fg=P["fg"]); sl.config(fg=P["muted"])
        watch(wrap, var, paint); paint()
        return wrap

    def _pg_layers(self, parent):
        sf = ScrollFrame(parent, P["bg"]); body = sf.body; body.columnconfigure(0, weight=1)
        # ---- STEP 2: text sizing
        self.step_head(body, "2", "Text Sizing", "Choose how jersey numbers and long names are fitted.").grid(row=0, column=0, sticky="ew", pady=(0, 6))
        o, b = self.card(body); o.grid(row=1, column=0, sticky="ew", pady=(0, 18))
        hd = tk.Frame(b, bg=P["card"]); hd.pack(fill="x", pady=(0, 10))
        tk.Label(hd, text="⛶", bg=P["field"], fg=P["fg"], font=(FONT, 12, "bold"), width=3, pady=3, highlightthickness=1,
                 highlightbackground=P["border"]).pack(side="left")
        hc = tk.Frame(hd, bg=P["card"]); hc.pack(side="left", padx=10)
        tk.Label(hc, text="Text Sizing", bg=P["card"], fg=P["fg"], font=(FONT, 9, "bold")).pack(anchor="w")
        tk.Label(hc, text="Jersey numbers and long player names", bg=P["card"], fg=P["muted"], font=(FONT, 9)).pack(anchor="w")
        row = tk.Frame(b, bg=P["card"]); row.pack(fill="x")
        for c in range(3): row.columnconfigure(c, weight=1, uniform="ts")

        a = self.inset(row); a.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        tk.Label(a, text="JERSEY NUMBER SETUP", bg=P["inset"], fg=P["muted"], font=(FONT, 8, "bold")).pack(anchor="w", padx=12, pady=(12, 8))
        self.option_cards(a, self.t["jersey"], (("same", "= =", "Same Number", "num1 and num2 both get the same value"),
                                                ("diff", "1 2", "Different Numbers", "Add a 5th column for the second number"))
                          ).pack(fill="x", padx=12, pady=(0, 12))

        f = self.inset(row); f.grid(row=0, column=1, sticky="nsew", padx=4); f.columnconfigure(0, weight=1)
        top = tk.Frame(f, bg=P["inset"]); top.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 0)); top.columnconfigure(0, weight=1)
        tx = tk.Frame(top, bg=P["inset"]); tx.grid(row=0, column=0, sticky="ew")
        tk.Label(tx, text="Fit Long Player Names", bg=P["inset"], fg=P["fg"], font=(FONT, 9, "bold")).pack(anchor="w")
        self.wrap_lbl(tx, "Keep text height at 100% and reduce only the width when a name is too long.", pad=8).pack(fill="x", anchor="w")
        self.btn(top, "Use Current Player Layer Size", self.use_name_width, "dark", h=34, size=8).grid(row=0, column=1, sticky="ne", padx=(8, 0))
        sw = tk.Frame(f, bg=P["inset"]); sw.grid(row=1, column=0, sticky="w", padx=12, pady=(10, 4))
        Switch(sw, self.t["fit_custom"]).pack(side="left")
        tk.Label(sw, text="Use a Custom Player Name Width", bg=P["inset"], fg=P["fg"], font=(FONT, 9)).pack(side="left", padx=8)
        tk.Label(f, text="WIDTH", bg=P["inset"], fg=P["muted"], font=(FONT, 7, "bold")).grid(row=2, column=0, sticky="w", padx=12, pady=(6, 2))
        wr = tk.Frame(f, bg=P["inset"]); wr.grid(row=3, column=0, sticky="w", padx=12)
        self.e_width = tk.Entry(wr, textvariable=self.t["fit_width"], width=8, bg=P["field"], fg=P["fg"], insertbackground=P["fg"], relief="flat",
                                highlightthickness=1, highlightbackground=P["border"], highlightcolor=P["acc"], font=(FONT, 10),
                                disabledbackground=P["field"], disabledforeground=P["muted"])
        self.e_width.pack(side="left", ipady=5)
        tk.Label(wr, text="in", bg=P["field"], fg=P["muted"], font=(FONT, 8, "bold"), padx=8, pady=6, highlightthickness=1,
                 highlightbackground=P["border"]).pack(side="left")
        self.note_fit = self.wrap_lbl(f, "", pad=24); self.note_fit.grid(row=4, column=0, sticky="ew", padx=12, pady=(10, 12))

        g = self.inset(row); g.grid(row=0, column=2, sticky="nsew", padx=(8, 0))
        tk.Label(g, text="Keep Each Number Layer Size", bg=P["inset"], fg=P["fg"], font=(FONT, 9, "bold")).pack(anchor="w", padx=12, pady=(12, 0))
        self.wrap_lbl(g, "Uses each layer's own current width, so num1 and num2 can stay different sizes.", pad=24).pack(fill="x", padx=12)
        sw = tk.Frame(g, bg=P["inset"]); sw.pack(anchor="w", padx=12, pady=(12, 6))
        Switch(sw, self.t["own"]).pack(side="left")
        tk.Label(sw, text="Fit each number to its own PSD layer width", bg=P["inset"], fg=P["fg"], font=(FONT, 9)).pack(side="left", padx=8)
        self.wrap_lbl(g, "The app measures number, num, num1, and num2 separately before replacing their text.", pad=24).pack(fill="x", padx=12, pady=(0, 12))

        # ---- STEP 3: scan & match
        self.step_head(body, "3", "Scan & Match PSD", "Check the PSD text layers and connect them to your data columns.").grid(row=2, column=0, sticky="ew", pady=(0, 6))
        o, b = self.card(body); o.grid(row=3, column=0, sticky="ew", pady=(0, 6)); b.columnconfigure(0, weight=1)
        bar = tk.Frame(b, bg=P["field"], highlightthickness=1, highlightbackground=P["border"]); bar.grid(row=0, column=0, sticky="ew", pady=(0, 14))
        self.tabs = {}
        for c, (key, glyph, title, badge) in enumerate((("text", "A", "Text Layers", "REQUIRED"), ("keep", "↔", "Keep Layer Size", "OPTIONAL"))):
            bar.columnconfigure(c, weight=1, uniform="tb")
            fr = tk.Frame(bar, cursor="hand2"); fr.grid(row=0, column=c, sticky="nsew", padx=3, pady=3)
            ins = tk.Frame(fr); ins.pack(pady=9)
            parts = [tk.Label(ins, text=glyph, font=(FONT, 10, "bold")), tk.Label(ins, text=title, font=(FONT, 9, "bold")),
                     tk.Label(ins, text=badge, font=(FONT, 8, "bold"), padx=8, pady=1, highlightthickness=1)]
            for w in parts: w.pack(side="left", padx=3)
            self.tabs[key] = (fr, ins, parts)
            for w in (fr, ins, *parts): w.bind("<Button-1>", lambda e, k=key: self.tab.set(k))
        watch(bar, self.tab, self._show_tab)
        self.tab_pages = {}
        for k in ("text", "keep"):
            fr = tk.Frame(b, bg=P["card"]); fr.grid(row=1, column=0, sticky="ew"); fr.columnconfigure(0, weight=1); self.tab_pages[k] = fr
        self._tab_text(self.tab_pages["text"]); self._tab_keep(self.tab_pages["keep"])
        self._show_tab(); self._sync_text_ui()
        return sf

    def _tab_text(self, pg):
        r1 = tk.Frame(pg, bg=P["card"]); r1.pack(fill="x")
        c = tk.Canvas(r1, width=px(30), height=px(30), bg=P["card"], highlightthickness=0); c.pack(side="left", anchor="n")
        c.create_oval(2, 2, px(28), px(28), fill=P["card"], outline=P["border"]); c.create_text(px(15), px(15), text="1", fill=P["fg"], font=(FONT, 9, "bold"))
        tx = tk.Frame(r1, bg=P["card"]); tx.pack(side="left", padx=10, fill="x", expand=True)
        h = tk.Frame(tx, bg=P["card"]); h.pack(anchor="w")
        tk.Label(h, text="Scan & Match", bg=P["card"], fg=P["fg"], font=(FONT, 11, "bold")).pack(side="left")
        self.pill(h, "DO THIS FIRST").pack(side="left", padx=8)
        tk.Label(tx, text="Reads the text layers of the open PSD and checks that they match your player list columns.", bg=P["card"], fg=P["muted"],
                 font=(FONT, 9), anchor="w").pack(anchor="w", pady=(2, 0))
        self.btn_scan = self.btn(pg, "Scan Photoshop File", self.scan_psd, "dark", h=40, size=9); self.btn_scan.pack(fill="x", pady=(12, 8))
        self.scan_msg = tk.Label(pg, text="No scan yet.", bg=P["card"], fg=P["muted"], font=(FONT, 9), anchor="w", justify="left", wraplength=px(900))
        self.scan_msg.pack(fill="x")
        tw = tk.Frame(pg, bg=P["card"]); tw.pack(fill="x", pady=(6, 10)); tw.columnconfigure(0, weight=1)
        cols = ("layer", "content", "width", "target")
        self.scan_tree = t = ttk.Treeview(tw, columns=cols, show="headings", style="Q.Treeview", selectmode="browse", height=6)
        for cc, txt, w, anc in zip(cols, ("Text layer", "Current text", "Width", "Connected to"), (220, 260, 90, 220), ("w", "w", "center", "w")):
            t.heading(cc, text=txt, anchor=anc); t.column(cc, width=px(w), anchor=anc, stretch=cc in ("content", "target"))
        for tag, col in (("ok", P["ok"]), ("warn", P["warn"]), ("none", P["muted"])): t.tag_configure(tag, foreground=col)
        sc = ttk.Scrollbar(tw, orient="vertical", command=t.yview); t.configure(yscrollcommand=sc.set)
        t.grid(row=0, column=0, sticky="ew"); sc.grid(row=0, column=1, sticky="ns")
        self.scan_hint = tk.Label(pg, text="", bg=P["card"], fg=P["muted"], font=(FONT, 8), anchor="w"); self.scan_hint.pack(fill="x")
        t.bind("<Double-1>", self._connect_pick); t.bind("<Button-3>", self._connect_pick)
        tk.Frame(pg, bg=P["border"], height=1).pack(fill="x", pady=12)

        st = self.inset(pg); st.pack(fill="x"); st.columnconfigure(0, weight=1)
        tx = tk.Frame(st, bg=P["inset"]); tx.grid(row=0, column=0, sticky="w", padx=12, pady=10)
        tk.Label(tx, text="Gradient, Pattern & Stroke Styles", bg=P["inset"], fg=P["fg"], font=(FONT, 9, "bold")).pack(anchor="w")
        tk.Label(tx, text="Keep styled text looking the same after resize.", bg=P["inset"], fg=P["muted"], font=(FONT, 8)).pack(anchor="w")
        Switch(st, self.t["styles"]).grid(row=0, column=1, padx=14)

        cn = self.inset(pg); cn.pack(fill="x", pady=(10, 8)); cn.columnconfigure(1, weight=1)
        tk.Label(cn, text="A", bg=P["field"], fg=P["fg"], font=("Times New Roman", 15, "bold"), width=2, pady=4).grid(row=0, column=0, padx=(12, 10), pady=12)
        tx = tk.Frame(cn, bg=P["inset"]); tx.grid(row=0, column=1, sticky="w")
        tk.Label(tx, text="Connect PSD Text Layers to Columns", bg=P["inset"], fg=P["fg"], font=(FONT, 10, "bold")).pack(anchor="w")
        tk.Label(tx, text="Use this when PSD layer names do not match your data columns.", bg=P["inset"], fg=P["muted"], font=(FONT, 9)).pack(anchor="w")
        self.conn_pill = tk.Label(cn, font=(FONT, 8, "bold"), padx=10, pady=3, highlightthickness=1, cursor="hand2")
        self.conn_pill.grid(row=0, column=2, padx=14); self.conn_pill.bind("<Button-1>", lambda e: self.t["connect"].set(not self.t["connect"].get()))
        tk.Label(pg, text="Uses the PSD open in Photoshop.", bg=P["card"], fg=P["muted"], font=(FONT, 9), padx=10, pady=4, highlightthickness=1,
                 highlightbackground=P["border"]).pack(anchor="w")

    def _tab_keep(self, pg):
        tk.Label(pg, text="Keep Layer Size", bg=P["card"], fg=P["fg"], font=(FONT, 11, "bold")).pack(anchor="w")
        tk.Label(pg, text="Tick the layers that must not be stretched when the file is resized to a size on the chart (badges, crests, sponsor art…). "
                 "Layers with “Logo” in their name are always protected.", bg=P["card"], fg=P["muted"], font=(FONT, 9), anchor="w", justify="left",
                 wraplength=px(900)).pack(fill="x", pady=(2, 10))
        row = tk.Frame(pg, bg=P["card"]); row.pack(fill="x", pady=(0, 8))
        self.btn(row, "Scan Photoshop File", self.scan_psd, "dark", h=32, size=8).pack(side="left")
        self.btn(row, "Clear ticks", self.keep_clear, h=32, size=8).pack(side="left", padx=8)
        self.keep_note = tk.Label(row, text="", bg=P["card"], fg=P["muted"], font=(FONT, 9)); self.keep_note.pack(side="left", padx=8)
        tw = tk.Frame(pg, bg=P["card"]); tw.pack(fill="x"); tw.columnconfigure(0, weight=1)
        cols = ("keep", "layer", "type", "width")
        self.keep_tree = t = ttk.Treeview(tw, columns=cols, show="headings", style="Q.Treeview", selectmode="browse", height=8)
        for cc, txt, w, anc in zip(cols, ("Keep size", "Layer", "Type", "Width"), (90, 330, 120, 100), ("center", "w", "w", "center")):
            t.heading(cc, text=txt, anchor=anc); t.column(cc, width=px(w), anchor=anc, stretch=cc == "layer")
        t.tag_configure("on", foreground=P["acc_text"])
        sc = ttk.Scrollbar(tw, orient="vertical", command=t.yview); t.configure(yscrollcommand=sc.set)
        t.grid(row=0, column=0, sticky="ew"); sc.grid(row=0, column=1, sticky="ns")
        t.bind("<Button-1>", self._keep_click)

    def _show_tab(self):
        cur = self.tab.get()
        for k, fr in getattr(self, "tab_pages", {}).items():
            try:
                if k == cur: fr.grid()
                else: fr.grid_remove()
            except tk.TclError: pass
        for k, (fr, ins, parts) in getattr(self, "tabs", {}).items():
            try:
                on = k == cur; bg = P["card"] if on else P["field"]
                fr.config(bg=bg, highlightthickness=1 if on else 0, highlightbackground=P["border"]); ins.config(bg=bg)
                parts[0].config(bg=bg, fg=P["fg"]); parts[1].config(bg=bg, fg=P["fg"] if on else P["muted"])
                parts[2].config(bg=bg, fg=P["muted"], highlightbackground=P["muted"])
            except tk.TclError: pass

    def _sync_text_ui(self):  # keeps every enabled/disabled state and note in step with the settings
        try:
            on = bool(self.t["fit_custom"].get())
            self.e_width.config(state="normal" if on else "disabled")
            self.note_fit.config(text="Custom width is on: names wider than this are squeezed in width only (height stays 100%)." if on
                                 else "Automatic protection is on. Enable this only to use a custom width.")
        except (AttributeError, tk.TclError): pass
        try:
            c = bool(self.t["connect"].get())
            self.conn_pill.config(text="ON" if c else "OFF", fg=P["acc_fg"] if c else P["muted"], bg=P["acc"] if c else P["inset"],
                                  highlightbackground=P["acc"] if c else P["muted"])
        except (AttributeError, tk.TclError): pass
        try: self._apply_cols()
        except (AttributeError, tk.TclError): pass
        try: self._fill_scan()
        except (AttributeError, tk.TclError): pass

    # ----- scanning the PSD that is open in Photoshop
    def target_of(self, low):
        if self.t["connect"].get() and low in self.cmap: return self.cmap[low]
        return auto_target(low)

    def scan_psd(self, then=None):
        if self.running: return messagebox.showinfo("Scan Photoshop File", "A batch is running - scan again when it finishes.")
        if not load_com(): return messagebox.showerror("Missing", "Install pywin32:  pip install pywin32")
        if self._scan_busy: return
        self._scan_busy = True
        for b in (getattr(self, "btn_scan", None),):
            try: b.set_enabled(False)
            except Exception: pass
        try: self.scan_msg.config(text="Scanning… (Photoshop may take a moment)", fg=P["muted"])
        except (AttributeError, tk.TclError): pass
        threading.Thread(target=self._scan_job, args=(self.v["tpl"].get(), then), daemon=True).start()

    def _scan_job(self, tpl, then):
        rows, name, err, opened, doc, saved, ps = [], "", None, False, None, None, None
        com = False
        try:
            pythoncom.CoInitialize(); com = True
            try: ps = wc.GetActiveObject("Photoshop.Application")
            except Exception: ps = None
            if ps is None:
                if not os.path.isfile(tpl): raise RuntimeError("Photoshop is not running. Open your PSD in Photoshop (or choose a PSD template on the Setup page) and scan again.")
                ps = wc.Dispatch("Photoshop.Application")
            saved = self._setup_ps(ps)
            try: doc = ps.ActiveDocument
            except Exception: doc = None
            if doc is None:
                if not os.path.isfile(tpl): raise RuntimeError("No PSD is open in Photoshop. Open it (or choose a PSD template on the Setup page) and scan again.")
                doc = ps.Open(tpl); opened = True

            def go(cont, path):
                arts = cont.ArtLayers
                for i in range(1, arts.Count + 1):
                    l = arts.Item(i); nm = l.Name
                    r = dict(path=path, idx=i, name=nm, low=nm.lower().strip(), text=False, content="", w=0.0)
                    try: r["text"] = int(l.Kind) == 2  # psTextLayer
                    except Exception: pass
                    if r["text"]:
                        try: r["content"] = str(l.TextItem.Contents).replace("\r", " ⏎ ").replace("\n", " ⏎ ")[:40]
                        except Exception: pass
                    try: r["w"] = layer_wh(l)[0]
                    except Exception: pass
                    rows.append(r)
                sets = cont.LayerSets
                for j in range(1, sets.Count + 1): go(sets.Item(j), path + (j,))
            go(doc, ()); name = doc.Name
        except Exception as e:
            err = str(e)
        finally:
            try:
                if opened and doc is not None: doc.Close(2)
            except Exception: pass
            if saved is not None and ps is not None: self._restore_ps(ps, saved)
            if com:
                try: pythoncom.CoUninitialize()
                except Exception: pass
        self.post(self._scan_done, rows, name, err, then)

    def _scan_done(self, rows, name, err, then):
        self._scan_busy = False
        try: self.btn_scan.set_enabled(True)
        except Exception: pass
        if err:
            try: self.scan_msg.config(text="Scan failed: " + err, fg=P["err"])
            except (AttributeError, tk.TclError): pass
            self.say("✘ Scan failed: " + err); return
        self.scan_rows, self.scan_doc = rows, name; self._dash_soon()
        self.say(f"Scanned {name}: {sum(r['text'] for r in rows)} text layer(s), {len(rows)} layer(s) in total")
        self._fill_scan()
        if then: then()

    def _scan_summary(self):
        found = {k: 0 for k in ("name", "no", "no1", "no2", "size")}; skipped = 0
        for r in self.scan_rows:
            tg = self.target_of(r["low"])
            if tg in found:
                if r["text"]: found[tg] += 1
                else: skipped += 1
        has_no, diff = found["no"] + found["no1"] + found["no2"] > 0, self.t["jersey"].get() == "diff"
        parts = [("✔" if found["name"] else "✘") + " Player Name", ("✔" if has_no else "✘") + " Number"]
        if diff: parts.append(("✔" if found["no2"] else "✘") + " Number 2 (needs a text layer named num2)")
        else: parts.append("✔ num1 / num2 get the same number" if found["no1"] + found["no2"] else "- num1 / num2 not used")
        parts.append("✔ Size" if found["size"] else "- Size (optional)")
        ok = bool(found["name"]) and has_no and (found["no2"] > 0 or not diff)
        msg = f"{self.scan_doc}:   " + "     ".join(parts)
        if skipped: msg += f"\n{skipped} layer(s) have a matching name but are not text layers and will be skipped."
        return msg, ok

    def _fill_scan(self):
        t = getattr(self, "scan_tree", None)
        if t is None or not t.winfo_exists(): return
        t.delete(*t.get_children())
        for i, r in enumerate(self.scan_rows):
            if not r["text"]: continue
            tg = self.target_of(r["low"])
            label = TARGET_LABEL[tg] + ("  ·  keeps size" if r["low"] in self.keepset else "")
            t.insert("", "end", iid=str(i), values=(r["name"], r["content"], f"{r['w']:.2f} in" if r["w"] else "", label),
                     tags=("none" if tg is None else "warn" if tg == "skip" else "ok",))
        try:
            if self.scan_rows:
                msg, ok = self._scan_summary(); self.scan_msg.config(text=msg, fg=P["ok"] if ok else P["warn"])
            else: self.scan_msg.config(text="No scan yet.", fg=P["muted"])
            self.scan_hint.config(text="Double-click a layer to choose which column it uses." if self.t["connect"].get() and self.scan_rows
                                  else ("Turn on “Connect PSD Text Layers to Columns” to change a connection." if self.scan_rows else ""))
        except tk.TclError: pass
        k = getattr(self, "keep_tree", None)
        if k is not None and k.winfo_exists():
            k.delete(*k.get_children())
            for i, r in enumerate(self.scan_rows):
                auto, on = "logo" in r["low"], r["low"] in self.keepset
                k.insert("", "end", iid=str(i), values=("☑ auto" if auto else "☑" if on else "☐", r["name"], "Text" if r["text"] else "Other",
                                                       f"{r['w']:.2f} in" if r["w"] else ""), tags=("on",) if (on or auto) else ())
            try: self.keep_note.config(text=f"{len(self.keepset)} layer(s) protected" if self.scan_rows else "Scan the PSD first to list its layers.")
            except tk.TclError: pass

    def _connect_pick(self, e):
        t = self.scan_tree; iid = t.identify_row(e.y)
        if not iid: return
        if not self.t["connect"].get():
            return self.say("Turn on “Connect PSD Text Layers to Columns” first, then choose a column for the layer.")
        t.selection_set(iid); low = self.scan_rows[int(iid)]["low"]
        m = tk.Menu(self, tearoff=0, bg=P["card"], fg=P["fg"], activebackground=P["acc"], activeforeground=P["acc_fg"], bd=0)
        for label, val in LAYER_CHOICES: m.add_command(label=label, command=lambda v=val: self._set_conn(low, v))
        m.tk_popup(e.x_root, e.y_root)

    def _set_conn(self, low, val):
        if val is None: self.cmap.pop(low, None)
        else: self.cmap[low] = val
        self._fill_scan(); self._save_soon()

    def _keep_click(self, e):
        t = self.keep_tree; iid = t.identify_row(e.y)
        if not iid or t.identify_region(e.x, e.y) != "cell": return
        low = self.scan_rows[int(iid)]["low"]
        if "logo" in low: return self.say("Layers with “Logo” in the name are always protected.")
        if low in self.keepset: self.keepset.discard(low)
        else: self.keepset.add(low)
        self._fill_scan(); self._save_soon()

    def keep_clear(self):
        self.keepset.clear(); self._fill_scan(); self._save_soon()

    def use_name_width(self):
        self.scan_psd(then=self._apply_name_width)

    def _apply_name_width(self):
        c = [r for r in self.scan_rows if r["text"] and r["w"] > 0 and self.target_of(r["low"]) == "name"]
        if not c:
            return messagebox.showwarning("Player name layer", "No player name text layer was found in the open PSD.\n\nName it Name / Player Name / PName, "
                                          "or connect it in Step 3 (Connect PSD Text Layers to Columns).")
        w = f"{c[0]['w']:.2f}".rstrip("0").rstrip(".")
        self.t["fit_width"].set(w); self.t["fit_custom"].set(True)
        self.say(f"Custom player name width set to {w} in (current width of layer “{c[0]['name']}”).")

    def _pg_roster(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.columnconfigure(0, weight=1); pg.rowconfigure(1, weight=1)
        o, b = self.card(pg, "Add player"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        row = tk.Frame(b, bg=P["card"]); row.pack(fill="x")
        self.lbl(row, "Name").pack(side="left")
        e1 = self.entry(row, self.v["name"], 16); e1.pack(side="left", padx=(6, 12), ipady=4)
        self.lbl(row, "No").pack(side="left")
        e2 = self.entry(row, self.v["no"], 5); e2.pack(side="left", padx=(6, 12), ipady=4)
        self.no2_box = tk.Frame(row, bg=P["card"])  # only shown for "Different Numbers"
        self.lbl(self.no2_box, "No 2").pack(side="left")
        e3 = self.entry(self.no2_box, self.v["no2"], 5); e3.pack(side="left", padx=(6, 12), ipady=4)
        self.size_combo = self.combo(row, self.v["size"], SIZES, 10); self.size_combo.pack(side="left", padx=(0, 12))
        self.btn(row, "+  Add", self.add_player, "primary").pack(side="left")
        for e in (e1, e2, e3): e.bind("<Return>", lambda ev: self.add_player())
        row2 = tk.Frame(b, bg=P["card"]); row2.pack(fill="x", pady=(10, 0))
        self.btn(row2, "Paste", self.paste).pack(side="left")
        self.btn(row2, "Import CSV", self.import_csv).pack(side="left", padx=(6, 0))
        self.btn(row2, "From Link (online)", self.import_link).pack(side="left", padx=(6, 0))
        self.btn(row2, "Export CSV", self.export_csv).pack(side="left", padx=(6, 0))

        o, b = self.card(pg); o.grid(row=1, column=0, sticky="nsew"); b.rowconfigure(1, weight=1); b.columnconfigure(0, weight=1)
        bar = tk.Frame(b, bg=P["card"]); bar.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        self.lbl(bar, "Search").pack(side="left")
        self.entry(bar, self.v["search"], 22).pack(side="left", padx=8, ipady=3)
        self.bd_total = self.badge(bar, "0 players", P["info"]); self.bd_total.pack(side="left", padx=(8, 4))
        self.bd_warn = self.badge(bar, "⚠ 0", P["warn"]); self.bd_warn.pack(side="left", padx=4)
        self.bd_err = self.badge(bar, "✘ 0", P["err"]); self.bd_err.pack(side="left", padx=4)
        self.btn(bar, "Clear All", self.clear_all, "danger").pack(side="right")
        self.btn(bar, "Delete Selected", self.del_selected).pack(side="right", padx=6)

        cols = ("idx", "name", "no", "no2", "size", "status")
        self.tree = t = ttk.Treeview(b, columns=cols, show="headings", style="Q.Treeview", selectmode="extended")
        for c, (w, anc) in zip(cols, ((50, "center"), (280, "w"), (90, "center"), (90, "center"), (120, "center"), (200, "w"))):
            t.column(c, width=px(w), anchor=anc, stretch=c in ("name", "status"))
        self._headings(); self._apply_cols()
        sc = ttk.Scrollbar(b, orient="vertical", command=t.yview); t.configure(yscrollcommand=sc.set)
        t.grid(row=1, column=0, sticky="nsew"); sc.grid(row=1, column=1, sticky="ns")
        t.tag_configure("even", background=P["card"]); t.tag_configure("odd", background=blend(P["card"], P["field"], 0.55))
        t.tag_configure("hit", background=P["acc_dim"])
        for tag, col in (("warn", P["warn"]), ("err", P["err"]), ("ok", P["ok"]), ("busy", P["info"])): t.tag_configure(tag, foreground=col)
        self.lbl(b, "Double-click a cell to edit  ·  click a header to sort  ·  Delete removes selected  ·  right-click for more"
                 + ("  ·  drop a CSV here" if self.dnd_ok else ""), muted=True, size=8, bold=False).grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        t.bind("<Double-1>", self.edit_cell); t.bind("<Button-1>", lambda e: self.end_edit(True))
        t.bind("<MouseWheel>", lambda e: self.end_edit(False)); t.bind("<Delete>", lambda e: self.del_selected())
        t.bind("<Control-a>", lambda e: (t.selection_set(t.get_children()), "break")[1]); t.bind("<Button-3>", self.ctx_menu)
        self.ctx = tk.Menu(self, tearoff=0, bg=P["card"], fg=P["fg"], activebackground=P["acc"], activeforeground=P["acc_fg"], bd=0)
        self.ctx.add_command(label="Duplicate", command=self.dup_selected); self.ctx.add_command(label="Delete", command=self.del_selected)
        if self.dnd_ok: self._dnd(t)
        return pg

    def _pg_run(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.columnconfigure(0, weight=1); pg.rowconfigure(2, weight=1)
        o, b = self.card(pg, "Batch control"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        top = tk.Frame(b, bg=P["card"]); top.pack(fill="x")
        self.status = self.lbl(top, "Ready.", fg=P["acc_text"], size=10); self.status.pack(side="left")
        tk.Checkbutton(top, text="Shut down PC after batch", variable=self.shutdown, bg=P["card"], fg=P["fg"], selectcolor=P["field"],
                       activebackground=P["card"], activeforeground=P["fg"], highlightthickness=0, font=(FONT, 9)).pack(side="right")
        tk.Checkbutton(top, text="Fast mode (resize once per size)", variable=self.fast, bg=P["card"], fg=P["fg"], selectcolor=P["field"],
                       activebackground=P["card"], activeforeground=P["fg"], highlightthickness=0, font=(FONT, 9)).pack(side="right", padx=(0, 18))
        self.prog = ttk.Progressbar(b, style="Q.Horizontal.TProgressbar"); self.prog.pack(fill="x", pady=10)
        ctl = tk.Frame(b, bg=P["card"]); ctl.pack(fill="x")
        self.b_start = self.btn(ctl, "▶   START BATCH", self.start, "primary", h=42, size=11); self.b_start.pack(side="left", fill="x", expand=True)
        self.b_pause = self.btn(ctl, "Pause", self.pause, h=42); self.b_pause.pack(side="left", padx=(8, 0))
        self.b_resume = self.btn(ctl, "Resume", self.resume, h=42); self.b_resume.pack(side="left", padx=(8, 0))
        self.b_cancel = self.btn(ctl, "Cancel Job", self.cancel, "danger", h=42); self.b_cancel.pack(side="left", padx=(8, 0))
        self.b_retry = self.btn(ctl, "Retry Failed", self.retry_failed, h=42); self.b_retry.pack(side="left", padx=(8, 0))

        mt = tk.Frame(pg, bg=P["bg"]); mt.grid(row=1, column=0, sticky="ew", pady=(0, 12)); self.met = {}
        colors = {"Success": P["ok"], "Failed": P["err"]}
        for i, k in enumerate(self.met_vals):
            mt.columnconfigure(i, weight=1, uniform="m")
            t = tk.Frame(mt, bg=P["card"], highlightthickness=1, highlightbackground=P["border"])
            t.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 6, 0))
            self.lbl(t, k.upper(), muted=True, size=8).pack(anchor="w", padx=14, pady=(10, 0))
            self.met[k] = self.lbl(t, "0", fg=colors.get(k, P["acc_text"]), size=18); self.met[k].pack(anchor="w", padx=14, pady=(0, 10))

        bot = tk.Frame(pg, bg=P["bg"]); bot.grid(row=2, column=0, sticky="nsew"); bot.rowconfigure(0, weight=1)
        bot.columnconfigure(0, weight=1)
        o, b = self.card(bot, "Live activity log"); o.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        b.rowconfigure(0, weight=1); b.columnconfigure(0, weight=1)
        self.log = tk.Text(b, bg=P["field"], fg=P["fg"], relief="flat", state="disabled", font=("Consolas", 9), height=6,
                           highlightthickness=0, padx=8, pady=6)
        self.log.grid(row=0, column=0, sticky="nsew"); self.log.tag_config("ok", foreground=P["ok"]); self.log.tag_config("err", foreground=P["err"])
        sc = ttk.Scrollbar(b, orient="vertical", command=self.log.yview); self.log.configure(yscrollcommand=sc.set); sc.grid(row=0, column=1, sticky="ns")
        o, b = self.card(bot, "Live export preview"); o.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        self.prev = tk.Label(b, text="No export yet", bg=P["field"], fg=P["muted"], width=30, height=7, font=(FONT, 9)); self.prev.pack(fill="x")
        for t, c, k in (("Open Output Folder", self.open_out, "secondary"), ("View Last Export", self.view_last, "info"), ("Clear Log", self.clear_log, "secondary")):
            self.btn(b, t, c, k).pack(fill="x", pady=(8, 0))
        return pg

    def _apply_state(self):
        self.paint_ps(); self.paint_net(); self.status.config(text=self.status_text); self.refresh_dash()
        self.prog.config(maximum=self.prog_max, value=self.prog_val)
        for k, v in self.met_vals.items(): self.met[k].config(text=v)
        for ln in self.log_lines: self._log_write(ln)
        self.set_run_buttons(); self.show_preview(); self.refresh_tree()
        for g, b in self.chips.items(): b.set_kind("primary" if g == self.v["garment"].get() else "secondary")
        self._sync_text_ui(); self._fill_scan(); self._show_tab()

    def _load_cfg(self):
        try:
            with open(CONFIG, encoding="utf-8") as f: cfg = json.load(f)
            return cfg if isinstance(cfg, dict) else {}
        except Exception:
            return {}

    def _save_soon(self):
        if self._sj:
            try: self.after_cancel(self._sj)
            except Exception: pass
        self._sj = self.after(800, self._save)

    def _save(self):
        self._sj = None
        try:
            data = {"theme": self.theme, "mode": self.mode, "page": self.page, "ui_ver": 2, "user": self.user, "fast": bool(self.fast.get()),
                    "settings": {k: self.v[k].get() for k in SAVED}, "last_url": self.last_url,
                    "text": {"jersey": self.t["jersey"].get(), "fit_custom": bool(self.t["fit_custom"].get()), "fit_width": self.t["fit_width"].get(),
                             "own": bool(self.t["own"].get()), "styles": bool(self.t["styles"].get()), "connect": bool(self.t["connect"].get()),
                             "cmap": self.cmap, "keep": sorted(self.keepset)},
                    "roster": [[r["name"], r["no"], r.get("no2", ""), r["size"]] for r in self.rows[:5000]],
                    "dims": {s: [self.dims[s][0].get(), self.dims[s][1].get()] for s in SIZES}}
            tmp = CONFIG + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f: json.dump(data, f)
            os.replace(tmp, CONFIG)  # atomic: a crash can never leave a half-written settings file
        except Exception:
            pass

    def set_look(self, mode=None, accent=None):
        if mode in ("neon", "dark", "light"): self.mode = mode
        if accent in ACCENTS: self.theme = accent
        self.after(10, self._restyle)

    def _restyle(self):
        self.end_edit(False)
        dlg = getattr(self, "_app_dlg", None)
        reopen = dlg is not None and dlg.winfo_exists()
        page = self.page
        set_palette(self.mode, self.theme); self.configure(bg=P["bg"])
        for w in self.winfo_children(): w.destroy()
        self._tb_sig = {}
        self._style(); self._build(); self.show_page(page, save=False); self._apply_state(); self._save()
        self.say(f"Look changed: {self.mode.title()} · {self.theme}")
        if reopen: self.after(60, self.open_appearance)

    # ---------- helpers ----------
    def post(self, fn, *a):
        """Thread-safe: run fn(*a) later on the Tk thread."""
        self.q.put((fn, a))

    def _pump(self):
        t0 = time.perf_counter()
        try:
            while time.perf_counter() - t0 < 0.025:  # never hog the UI thread for more than ~25 ms
                fn, a = self.q.get_nowait()
                try: fn(*a)
                except tk.TclError: pass  # widget was rebuilt / destroyed meanwhile
                except Exception: self.report_callback_exception(*sys.exc_info())
        except queue.Empty:
            pass
        finally:
            self.after(15 if not self.q.empty() else 40, self._pump)

    def report_callback_exception(self, exc, val, tb):
        txt = "".join(traceback.format_exception(exc, val, tb))
        try:
            with open(CRASH_LOG, "a", encoding="utf-8") as f: f.write(time.strftime("%Y-%m-%d %H:%M:%S ") + txt + "\n")
        except OSError:
            pass
        try: self._say(f"[{time.strftime('%H:%M:%S')}] ✘ Internal error: {val}  (details: {CRASH_LOG})")
        except Exception: pass

    def _refresh_soon(self):  # debounce roster refresh while typing in the search box
        if self._rj:
            try: self.after_cancel(self._rj)
            except Exception: pass
        self._rj = self.after(120, self.refresh_tree)

    def say(self, msg):
        self.post(self._say, f"[{time.strftime('%H:%M:%S')}] {msg}")

    def _say(self, line):
        self.log_lines = (self.log_lines + [line])[-500:]; self._log_write(line)

    def _log_write(self, line):
        tag = "ok" if "] ✔" in line else ("err" if "] ✘" in line or "Fatal" in line else "")
        try:
            lg = self.log; lg.config(state="normal"); lg.insert("end", line + "\n", tag)
            if int(lg.index("end-1c").split(".")[0]) > 700: lg.delete("1.0", "201.0")  # keep the widget light
            lg.see("end"); lg.config(state="disabled")
        except tk.TclError: pass

    def clear_log(self):
        self.log_lines = []
        self.log.config(state="normal"); self.log.delete("1.0", "end"); self.log.config(state="disabled")

    def paint_ps(self):
        col, txt = {None: (P["muted"], "● Photoshop: checking…"), True: (P["ok"], "● Photoshop connected"),
                    False: (P["warn"], "● Photoshop not detected (launches on start)"),
                    "nocom": (P["err"], "● pywin32 missing - cannot talk to Photoshop")}[self.ps_ok]
        self.ps_badge.config(text=txt, fg=col, bg=blend(col, P["bg"], 0.82))
        try:
            v = ".".join(self.ps_ver.split(".")[:2])
            self.ps_pill.config(text=("◆  Photoshop · v" + v) if self.ps_ok is True and v else
                                "◆  Photoshop · connected" if self.ps_ok is True else "◆  Photoshop · not connected")
        except (AttributeError, tk.TclError): pass
        self._paint_avatar()

    def _wheel_all(self, e):
        for pg in getattr(self, "pages", {}).values():
            if isinstance(pg, ScrollFrame): pg.wheel(e)

    def _text_changed(self):
        self._sync_text_ui(); self._save_soon()

    def paint_net(self):
        col, txt = {None: (P["muted"], "● Network: checking…"), True: (P["ok"], "● Online"),
                    False: (P["warn"], "● Offline - everything still works")}[self.net_ok]
        try: self.net_badge.config(text=txt, fg=col, bg=blend(col, P["bg"], 0.82))
        except (AttributeError, tk.TclError): pass

    def check_net(self):  # only a quick TCP connect, never blocks the UI, nothing is sent
        if not self._net_busy:
            self._net_busy = True
            threading.Thread(target=self._net_probe, daemon=True).start()
        self.after(20000, self.check_net)

    def _net_probe(self):
        import socket
        ok = False
        for host, port in (("1.1.1.1", 443), ("8.8.8.8", 53)):
            try: socket.create_connection((host, port), timeout=2.5).close(); ok = True; break
            except OSError: continue
        self.post(self._net_done, ok)

    def _net_done(self, ok):
        self._net_busy = False
        if self.net_ok is not None and ok != self.net_ok:
            self.say("Back online." if ok else "Offline - Photoshop work, roster and exports keep working; only link import needs internet.")
        self.net_ok = ok; self.paint_net(); self._dash_soon()

    def check_ps(self):  # the COM probe can block while Photoshop is busy -> never on the UI thread
        if not self.running and not self._ps_busy:
            self._ps_busy = True
            threading.Thread(target=self._ps_probe, daemon=True).start()
        self.after(4000, self.check_ps)

    def _ps_probe(self):
        state, ver = False, ""
        try:
            if not load_com(): state = "nocom"
            else:
                pythoncom.CoInitialize()
                try:
                    app = wc.GetActiveObject("Photoshop.Application"); state = True
                    try: ver = str(app.Version)
                    except Exception: pass
                except Exception: pass
                finally: pythoncom.CoUninitialize()
        except Exception:
            pass
        self.post(self._ps_done, state, ver)

    def _ps_done(self, state, ver=""):
        self._ps_busy = False
        if not self.running:
            self.ps_ok = state
            if state is True and ver: self.ps_ver = ver
            self.paint_ps(); self._dash_soon()

    def pick_psd(self):
        p = filedialog.askopenfilename(filetypes=[("Photoshop", "*.psd *.psb")])
        if p: self.v["tpl"].set(p)

    def pick_out(self):
        p = filedialog.askdirectory()
        if p: self.v["out"].set(p)

    def apply_preset(self, g):
        self.v["garment"].set(g)
        for s, (w, h) in zip(SIZES, BASE):
            k = GARMENT_SCALE[g]; self.dims[s][0].set(f"{w * k:.1f}"); self.dims[s][1].set(f"{h * k:.1f}")
        for name, b in self.chips.items():
            if b.winfo_exists(): b.set_kind("primary" if name == g else "secondary")

    # ---------- drag & drop ----------
    def _dnd(self, widget):
        try:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", lambda e: self.drop_files(self.tk.splitlist(e.data)))
        except Exception: pass

    def drop_files(self, paths):
        for p in paths:
            low = p.lower()
            if os.path.isdir(p): self.v["out"].set(p); self.say(f"Output folder set: {p}")
            elif low.endswith((".psd", ".psb")): self.v["tpl"].set(p); self.say(f"PSD template set: {os.path.basename(p)}")
            elif low.endswith((".csv", ".txt")): self.import_file(p); self.show_page("roster")

    # ---------- roster ----------
    def parse_line(self, ln):
        ln = ln.strip()
        if not ln: return None
        p = [x.strip() for x in (ln.split("\t") if "\t" in ln else next(csv.reader([ln])))]
        if not p or p[0].lower() in ("name", "player name"): return None
        if len(p) >= 4: return p[0], p[1], p[2], p[3]   # 4th column = second jersey number
        if len(p) >= 3: return p[0], p[1], p[2]
        if len(p) == 2: return p[0], p[1], self.v["size"].get()
        return None

    def add_rows(self, items):
        for it in items:
            n, no, sz = it[0], it[1], it[2]
            sz = canon(sz) or sz  # XL -> XLARGE etc.
            self.rows.append(dict(id=self._next_id, name=n, no=no, no2=it[3] if len(it) > 3 else "", size=sz, run="")); self._next_id += 1
        self.refresh_tree()
        try: self.tree.yview_moveto(1)
        except (AttributeError, tk.TclError): pass

    def add_player(self):
        n, no, no2 = self.v["name"].get().strip(), self.v["no"].get().strip(), self.v["no2"].get().strip()
        if not n: return
        self.add_rows([(n, no, self.v["size"].get(), no2)]); self.v["name"].set(""); self.v["no"].set(""); self.v["no2"].set("")

    def paste(self):
        try: text = self.clipboard_get()
        except tk.TclError: return
        items = [i for i in map(self.parse_line, text.splitlines()) if i]
        self.add_rows(items); self.say(f"Pasted {len(items)} player(s)")

    def import_file(self, p):
        with open(p, "rb") as f: raw = f.read()
        self.import_text(decode_bytes(raw), os.path.basename(p))

    def import_text(self, text, label, replace=False):
        items = [i for i in map(self.parse_line, text.splitlines()) if i]
        if replace: self.rows = []
        self.add_rows(items); self.say(f"Imported {len(items)} player(s) from {label}")
        return len(items)

    # ---------- online: import from a link (offline: saved copy) ----------
    def import_link(self):
        dlg = tk.Toplevel(self); dlg.title("Import players from a link"); dlg.configure(bg=P["card"]); dlg.transient(self); dlg.resizable(False, False)
        url, repl = tk.StringVar(value=self.last_url), tk.BooleanVar(value=False)
        if not url.get():
            try:
                c = self.clipboard_get().strip()
                if re.match(r"https?://\S+$", c): url.set(c)
            except tk.TclError: pass
        pad = tk.Frame(dlg, bg=P["card"]); pad.pack(padx=22, pady=18)
        self.lbl(pad, "Link to a Google Sheet or CSV file", size=10).pack(anchor="w")
        tk.Label(pad, text="Google Sheets: Share > Anyone with the link can view, then paste the link here.\n"
                 "Columns: Name, No, Size  (and No 2 as the 4th column for Different Numbers).", bg=P["card"], fg=P["muted"], font=(FONT, 9),
                 justify="left").pack(anchor="w", pady=(2, 8))
        e = self.entry(pad, url, 62); e.pack(fill="x", ipady=5); e.focus_set()
        tk.Checkbutton(pad, text="Replace the current list", variable=repl, bg=P["card"], fg=P["fg"], selectcolor=P["field"], activebackground=P["card"],
                       activeforeground=P["fg"], highlightthickness=0, font=(FONT, 9)).pack(anchor="w", pady=(8, 0))
        note = {True: "Online.", False: "Offline - you can still import the saved copy of your last link."}.get(self.net_ok, "")
        status = tk.Label(pad, text=note, bg=P["card"], fg=P["muted"], font=(FONT, 9), justify="left", wraplength=px(520)); status.pack(anchor="w", pady=(8, 0))
        bt = tk.Frame(pad, bg=P["card"]); bt.pack(fill="x", pady=(12, 0))
        go = self.btn(bt, "Import", None, "primary")
        go.command = lambda: self._link_go(dlg, url.get(), repl.get(), status, go)
        go.pack(side="left")
        self.btn(bt, "Use saved copy (offline)", lambda: self._link_cache(dlg, repl.get(), status)).pack(side="left", padx=8)
        self.btn(bt, "Close", dlg.destroy).pack(side="right")
        e.bind("<Return>", lambda ev: go.command()); dlg.bind("<Escape>", lambda ev: dlg.destroy())
        dlg.update_idletasks()
        dlg.geometry("+%d+%d" % (self.winfo_rootx() + max(0, (self.winfo_width() - dlg.winfo_width()) // 2), self.winfo_rooty() + px(120)))
        try: dlg.grab_set()
        except tk.TclError: pass

    def _link_go(self, dlg, url, replace, status, btn):
        url = url.strip()
        if not re.match(r"https?://", url, re.I): return status.config(text="Paste a link that starts with https://", fg=P["warn"])
        status.config(text="Downloading…", fg=P["muted"]); btn.set_enabled(False)
        threading.Thread(target=self._link_job, args=(dlg, url, replace, status, btn), daemon=True).start()

    def _link_job(self, dlg, url, replace, status, btn):
        text = err = None
        try: text = fetch_text(url)
        except Exception as ex: err = str(ex) or ex.__class__.__name__
        self.post(self._link_done, dlg, url, replace, status, btn, text, err)

    def _link_done(self, dlg, url, replace, status, btn, text, err):
        try: btn.set_enabled(True)
        except Exception: pass
        if err:
            self.say("✘ Link import failed: " + err)
            try: status.config(text=err + ("\nYour saved copy is still available." if os.path.isfile(CACHE) else ""), fg=P["err"])
            except tk.TclError: pass
            return
        try:
            with open(CACHE, "w", encoding="utf-8", newline="") as f: f.write(text)  # offline copy
        except OSError: pass
        self.last_url = url; self._save_soon()
        n = self.import_text(text, "link", replace)
        try:
            if n: dlg.destroy()
            else: status.config(text="No players found. Each line needs Name, No, Size.", fg=P["warn"])
        except tk.TclError: pass

    def _link_cache(self, dlg, replace, status):
        if not os.path.isfile(CACHE): return status.config(text="No saved copy yet - import from a link once while online.", fg=P["warn"])
        try:
            with open(CACHE, "rb") as f: text = decode_bytes(f.read())
        except OSError as ex: return status.config(text=f"Could not read the saved copy: {ex}", fg=P["err"])
        n = self.import_text(text, "the saved copy", replace)
        if n: dlg.destroy()
        else: status.config(text="The saved copy has no players.", fg=P["warn"])

    def import_csv(self):
        p = filedialog.askopenfilename(filetypes=[("CSV/Text", "*.csv *.txt")])
        if p: self.import_file(p)

    def export_csv(self):
        p = filedialog.asksaveasfilename(defaultextension=".csv")
        if p:
            with open(p, "w", newline="", encoding="utf-8-sig") as f:
                diff = self.t["jersey"].get() == "diff"; w = csv.writer(f)
                w.writerow(["Name", "No", "Size"] + (["No2"] if diff else []))
                w.writerows([r["name"], r["no"], r["size"]] + ([r.get("no2", "")] if diff else []) for r in self.rows)

    def del_selected(self):
        ids = {int(i) for i in self.tree.selection()}
        if ids: self.rows = [r for r in self.rows if r["id"] not in ids]; self.refresh_tree()

    def dup_selected(self):
        ids = {int(i) for i in self.tree.selection()}
        self.add_rows([(r["name"], r["no"], r["size"], r.get("no2", "")) for r in self.rows if r["id"] in ids])

    def clear_all(self):
        if self.rows and messagebox.askyesno("Clear roster", f"Remove all {len(self.rows)} players?"):
            self.rows = []; self.refresh_tree()

    def ctx_menu(self, e):
        iid = self.tree.identify_row(e.y)
        if iid:
            if iid not in self.tree.selection(): self.tree.selection_set(iid)
            self.ctx.tk_popup(e.x_root, e.y_root)

    def issues(self):
        nos = Counter(r["no"].strip().lower() for r in self.rows if r["no"].strip())
        full = Counter((r["name"].strip().lower(), r["no"].strip().lower(), r["size"].strip().lower()) for r in self.rows)
        out = {}
        for r in self.rows:
            n, no, sz = r["name"].strip().lower(), r["no"].strip().lower(), r["size"].strip().lower()
            if canon(r["size"]) is None: out[r["id"]] = ("✘ Unknown size", "err")
            elif full[(n, no, sz)] > 1: out[r["id"]] = ("⚠ Exact duplicate", "warn")
            elif no and nos[no] > 1: out[r["id"]] = ("⚠ Duplicate number", "warn")
            elif not n: out[r["id"]] = ("⚠ Missing name", "warn")
        return out

    def row_status(self, r, iss):
        run = r["run"]
        if run: return run, "ok" if run.startswith("✔") else "err" if run.startswith("✘") else "busy" if run.startswith("Proc") else ""
        return iss.get(r["id"], ("Ready", ""))

    def _apply_cols(self):  # "No 2" column and entry only exist for Different Numbers
        diff = self.t["jersey"].get() == "diff"
        t = getattr(self, "tree", None)
        if t is not None and t.winfo_exists():
            t.configure(displaycolumns=("idx", "name", "no", "no2", "size", "status") if diff else ("idx", "name", "no", "size", "status"))
        b, sc = getattr(self, "no2_box", None), getattr(self, "size_combo", None)
        if b is not None and sc is not None and b.winfo_exists() and sc.winfo_exists():
            if diff: b.pack(side="left", before=sc)
            else: b.pack_forget()

    def _headings(self):
        for c, t in zip(("idx", "name", "no", "no2", "size", "status"), ("#", "Name", "No", "No 2", "Size", "Status")):
            arrow = (" ▼" if self.sort_rev else " ▲") if c == self.sort_col else ""
            self.tree.heading(c, text=t + arrow, anchor="w" if c in ("name", "status") else "center", command=lambda c=c: self.sort_by(c))

    def sort_by(self, col):
        self.end_edit(True)
        self.sort_rev = not self.sort_rev if col == self.sort_col else False; self.sort_col = col
        iss = self.issues()

        def key(r):
            if col == "idx": return r["id"]
            if col in ("no", "no2"):
                s = r[col].strip(); return (0, int(s), "") if s.isdigit() else (1, 0, s.lower())
            if col == "size": return SIZES.index(canon(r["size"])) if canon(r["size"]) else 99
            if col == "status": return self.row_status(r, iss)[0]
            return r["name"].lower()
        self.rows.sort(key=key, reverse=self.sort_rev); self._headings(); self.refresh_tree()

    def refresh_tree(self):
        self._rj = None
        self.by_id = {r["id"]: r for r in self.rows}
        t = getattr(self, "tree", None)
        if t is None or not t.winfo_exists(): return
        sel = set(t.selection()); t.delete(*t.get_children())
        iss, q, warn, err = self.issues(), self.v["search"].get().strip().lower(), 0, 0
        for i, r in enumerate(self.rows):
            text, lvl = self.row_status(r, iss)
            if not r["run"]: warn += lvl == "warn"; err += lvl == "err"
            tags = ["odd" if i % 2 else "even", lvl]
            if q and q in f"{r['name']} {r['no']} {r['no2']} {r['size']}".lower(): tags.append("hit")
            t.insert("", "end", iid=str(r["id"]), values=(i + 1, r["name"], r["no"], r["no2"], r["size"], text), tags=tuple(x for x in tags if x))
        t.selection_set([s for s in sel if t.exists(s)])
        card = P["card"]
        for w, txt, col in ((self.bd_total, f"{len(self.rows)} players", P["info"]), (self.bd_warn, f"⚠ {warn} warning{'s' * (warn != 1)}", P["warn"] if warn else P["muted"]),
                            (self.bd_err, f"✘ {err} invalid", P["err"] if err else P["muted"])):
            w.config(text=txt, fg=col, bg=blend(col, card, 0.82))
        try: self.set_run_buttons()  # keeps "Retry Failed" in step with the table
        except (AttributeError, tk.TclError): pass
        self._save_soon()  # roster autosave
        self._dash_soon()

    # ---------- inline editing ----------
    def edit_cell(self, e):
        t = self.tree
        if t.identify_region(e.x, e.y) != "cell": return
        dc = [c for c in t["displaycolumns"]]
        if dc == ["#all"]: dc = list(t["columns"])
        try: k = int(t.identify_column(e.x).lstrip("#")) - 1
        except ValueError: return
        key, iid = (dc[k] if 0 <= k < len(dc) else None), t.identify_row(e.y)
        if key not in ("name", "no", "no2", "size") or not iid: return
        self.end_edit(True)
        x, y, w, h = t.bbox(iid, t.identify_column(e.x))
        row = next(r for r in self.rows if str(r["id"]) == iid)
        if key == "size":
            ed = ttk.Combobox(t, values=SIZES, state="readonly", font=(FONT, 10)); ed.set(row[key])
            ed.bind("<<ComboboxSelected>>", lambda ev: self.end_edit(True))
        else:
            ed = tk.Entry(t, bg=P["field"], fg=P["fg"], insertbackground=P["fg"], relief="flat", font=(FONT, 10), highlightthickness=2,
                          highlightbackground=P["acc"], highlightcolor=P["acc"])
            ed.insert(0, row[key]); ed.select_range(0, "end")
            ed.bind("<FocusOut>", lambda ev: self.after_idle(self.end_edit, True))
        ed.bind("<Return>", lambda ev: self.end_edit(True)); ed.bind("<Escape>", lambda ev: self.end_edit(False))
        ed.place(x=x, y=y, width=w, height=h); ed.focus_set(); self._ed = (ed, row, key)

    def end_edit(self, commit):
        if not self._ed: return
        ed, row, key = self._ed; self._ed = None
        try: val = ed.get().strip()
        except tk.TclError: val = None
        try: ed.destroy()
        except tk.TclError: pass
        if commit and val is not None and val != row[key]:
            row[key], row["run"] = val, ""; self.refresh_tree()

    # ---------- Photoshop ----------
    def _dlg(self, kind, title, msg):
        self.after(10, lambda: getattr(messagebox, kind)(title, msg))

    def validate(self):
        tpl = self.v["tpl"].get()
        if not os.path.isfile(tpl): return messagebox.showwarning("PSD", "Choose a PSD template first.")
        if self.running: return messagebox.showinfo("Validate PSD", "A batch is running - validate again when it finishes.")
        if not load_com(): return messagebox.showerror("Missing", "Install pywin32:  pip install pywin32")
        self.say("Validating PSD… (Photoshop may take a moment)")
        threading.Thread(target=self._validate_job, args=(tpl,), daemon=True).start()

    def _validate_job(self, tpl):  # runs off the UI thread so the window never freezes
        try:
            pythoncom.CoInitialize()
            try:
                ps = wc.Dispatch("Photoshop.Application")
                doc = ps.Open(tpl)
                try: names = [l.Name for l in walk(doc)]
                finally: doc.Close(2)
            finally:
                pythoncom.CoUninitialize()
        except Exception as e:
            return self.post(self._dlg, "showerror", "Validate PSD", f"Could not read the PSD in Photoshop:\n{e}")
        low = [n.lower().strip() for n in names]
        res = [("Name layer", any(n in NAME_KEYS for n in low)), ("Number layer", any(n in NUM_KEYS | NUM1_KEYS | NUM2_KEYS for n in low)),
               ("Size layer", any(n in SIZE_KEYS for n in low)), ("Logo layer(s)", any("logo" in n for n in low))]
        self.post(self._dlg, "showinfo", "Validate PSD",
                  "\n".join(f"{'✔' if ok else '✘'} {t}" for t, ok in res) + f"\n\n{len(names)} layers scanned.")

    def _setup_ps(self, ps):
        saved = {}
        try: saved["DisplayDialogs"] = ps.DisplayDialogs; ps.DisplayDialogs = 3  # no pop-ups that would stall a batch
        except Exception: pass
        saved["RulerUnits"] = ps.Preferences.RulerUnits; ps.Preferences.RulerUnits = 2  # inches
        return saved

    def _restore_ps(self, ps, saved):
        if "DisplayDialogs" in saved:
            try: ps.DisplayDialogs = saved["DisplayDialogs"]
            except Exception: pass
        try: ps.Preferences.RulerUnits = saved["RulerUnits"]
        except Exception: pass

    def _measure(self, doc, tg):
        """Width of every name / number layer in the untouched template (ruler units = inches)."""
        base = {}
        for key in ("name", "no", "no1", "no2"):
            for ref in tg[key]:
                try: base[ref] = layer_wh(layer_at(doc, *ref))[0]
                except Exception: pass
        return base

    def _resize(self, doc, W, H, c):
        """Resize to the size-chart dimensions. With "keep styled text looking the same" the Image Size command is used with
        Scale Styles on (gradient / pattern / stroke / shadow effects scale with the garment); on any problem the plain resize runs."""
        dpi = c["dpi"]
        if c.get("styles"):
            try:
                app = doc.Application; t = app.CharIDToTypeID
                try: app.ActiveDocument = doc  # the action works on the active document
                except Exception: pass
                d = wc.Dispatch("Photoshop.ActionDescriptor")
                d.PutUnitDouble(t("Wdth"), t("#Pxl"), float(max(1, round(W * dpi))))
                d.PutUnitDouble(t("Hght"), t("#Pxl"), float(max(1, round(H * dpi))))
                d.PutUnitDouble(t("Rslt"), t("#Rsl"), float(dpi))
                d.PutBoolean(app.StringIDToTypeID("scaleStyles"), True)
                d.PutBoolean(t("CnsP"), False)
                d.PutEnumerated(t("Intr"), t("Intp"), t("Bcbc"))  # bicubic
                app.ExecuteAction(t("ImgS"), d, 3)  # 3 = no dialogs
                if (abs(_num(doc.Width) - W) <= max(0.02, W * 0.01) and abs(_num(doc.Height) - H) <= max(0.02, H * 0.01)
                        and abs(_num(doc.Resolution) - dpi) < 0.5):
                    return
            except Exception:
                pass
            if not getattr(self, "_styles_warned", False):
                self._styles_warned = True
                self.say("Scale-styles resize was not available for this file; the normal resize was used instead.")
        doc.ResizeImage(W, H, dpi, 4)  # bicubic

    def _fill(self, doc, tg, strict, c, name, no, no2, size, base, wr):
        """Put the text in and fit it. `base` = layer widths of the untouched document, `wr` = width ratio of this document
        to the template (1 for the template itself) so a custom name width (template inches) stays correct."""
        vals = {"name": name, "no": no, "no1": no, "no2": (no2 or no) if c["jersey"] == "diff" else no, "size": size}
        for key, val in vals.items():
            for ref in list(tg[key]):
                try:
                    lyr = layer_at(doc, *ref); lyr.TextItem.Contents = val
                except Exception:
                    if strict: raise
                    tg[key].remove(ref)  # not a text layer: ignore it from now on
                    continue
                try:  # text fitting never makes an export fail
                    if key == "name":  # keep height at 100%, shrink the width only when the name is too long
                        limit = c["namew"] * wr if c["namew"] else base.get(ref, 0)
                        if limit: squeeze_to(lyr, limit, True)
                    elif key in ("no", "no1", "no2") and c["own"]:  # each number keeps its own layer width
                        if base.get(ref): squeeze_to(lyr, base[ref], False)
                except Exception:
                    pass

    def _render(self, doc, tg, strict, ow, oh, c, name, no, no2, size, W, H):
        """Classic path: fill the text, resize, convert and save one document. The caller closes `doc`."""
        self._fill(doc, tg, strict, c, name, no, no2, size, self._measure(doc, tg), 1.0)  # widths BEFORE the text is replaced
        logos = []
        for ref in tg["logo"]:
            try: logos.append(layer_at(doc, *ref))
            except Exception: pass
        self._resize(doc, W, H, c)
        for l in logos:  # undo distortion on logos
            try: l.Resize(100 * ow / W, 100 * oh / H, 5)
            except Exception: pass
        return self._finish(doc, c, name, no, size)

    def _finish(self, doc, c, name, no, size):
        fmt = c["fmt"]
        want = 3 if (c["mode"] == "CMYK" and fmt != "PNG") else 2  # Photoshop modes: 2 = RGB, 3 = CMYK
        try: cur = doc.Mode
        except Exception: cur = None
        if cur != want: doc.ChangeMode(want)
        fname = c["naming"].replace("[Garment]", c["garment"]).replace("[Name]", name).replace("[No]", no).replace("[Size]", size)
        fname = re.sub(r'[\\/:*?"<>|]+', "", fname).strip() or "export"
        ext = {"JPG": ".jpg", "PNG": ".png", "PDF": ".pdf"}[fmt]
        path, i = os.path.join(c["out"], fname + ext), 1
        while os.path.exists(path):
            path = os.path.join(c["out"], f"{fname}_{i}{ext}"); i += 1
        opts = self.__dict__.setdefault("_opts", {})  # save options are created once per batch
        opt = opts.get(fmt)
        if opt is None:
            opt = opts[fmt] = wc.Dispatch({"JPG": "Photoshop.JPEGSaveOptions", "PNG": "Photoshop.PNGSaveOptions", "PDF": "Photoshop.PDFSaveOptions"}[fmt])
            if fmt == "JPG": opt.Quality = 12  # maximum quality, unchanged
        doc.SaveAs(path, opt, True)
        return path

    def _slow(self, ps, c, name, no, no2, size, W, H):  # classic method: open the PSD for every player
        doc = ps.Open(c["tpl"])
        try:
            ow, oh = doc.Width, doc.Height
            return self._render(doc, classify(scan_layers(doc), c["cmap"], c["keep"]), False, ow, oh, c, name, no, no2, size, W, H)
        finally:
            doc.Close(2)  # never save changes to the template

    @staticmethod
    def _close(d):
        if d is not None:
            try: d.Close(2)
            except Exception: pass

    def _dup(self, ps, ctx, c, W, H):
        """Fast method. The template is opened once and resized ONCE PER SIZE (logos / kept layers un-distorted there too);
        each player is then a duplicate of that sized document, so only text, colour mode and save remain per player.
        The text is drawn at final resolution on the already-resized layers - same garment, no repeated resampling."""
        if ctx["master"] is None:
            m = ps.Open(c["tpl"])
            try: ow, oh, tg = m.Width, m.Height, classify(scan_layers(m), c["cmap"], c["keep"])
            except Exception:
                self._close(m); raise
            ctx.update(master=m, ow=ow, oh=oh, tg=tg)
        if ctx.get("sm") is None or ctx["sm_key"] != (W, H):
            self._close(ctx.get("sm")); ctx["sm"] = None
            sm = ctx["master"].Duplicate()
            try:
                self._resize(sm, W, H, c)
                for ref in ctx["tg"]["logo"]:  # undo distortion once, here
                    try: layer_at(sm, *ref).Resize(100 * ctx["ow"] / W, 100 * ctx["oh"] / H, 5)
                    except Exception: pass
                sbase = self._measure(sm, ctx["tg"])
            except Exception:
                self._close(sm); raise
            ctx.update(sm=sm, sm_key=(W, H), sbase=sbase)
        return ctx["sm"].Duplicate()

    def process(self, ps, row, c, ctx):
        name, no, no2, size = row
        fix = {"UPPERCASE": str.upper, "lowercase": str.lower, "Title Case": str.title}.get(c["case"], lambda s: s)
        name = fix(name)
        W, H = c["dims"][canon(size)]
        fast_err = None
        if ctx["fast"]:
            doc = None
            try:
                doc = self._dup(ps, ctx, c, W, H)
                self._fill(doc, ctx["tg"], ctx["probed"], c, name, no, no2, size, ctx["sbase"], W / ctx["ow"])
                path = self._finish(doc, c, name, no, size)
                ctx["probed"] = True
                return path
            except Exception as e:
                fast_err = e
            finally:
                if doc is not None:
                    try: doc.Close(2)
                    except Exception: pass
        path = self._slow(ps, c, name, no, no2, size, W, H)  # (a genuine error, e.g. disk full, is raised from here)
        if fast_err is not None:
            ctx["fast"] = False
            self.say(f"Fast mode switched off for this batch ({fast_err}); using the normal method.")
        return path

    # ---------- batch control ----------
    def retry_failed(self):
        self.start(retry=True)

    def start(self, retry=False):
        if self.running: return
        self.end_edit(True)
        if not load_com(): return messagebox.showerror("Missing", "Install pywin32:  pip install pywin32")
        if not self.rows: return messagebox.showwarning("Roster", "Roster is empty. Add players on the Roster page.")
        if not os.path.isfile(self.v["tpl"].get()) or not os.path.isdir(self.v["out"].get()):
            self.show_page("setup"); return messagebox.showwarning("Setup", "Select a valid PSD template and output folder.")
        iss = self.issues()
        bad = [r for r in self.rows if iss.get(r["id"], ("", ""))[1] == "err"]
        if bad:
            self.show_page("roster"); self.tree.selection_set([str(r["id"]) for r in bad]); self.tree.see(str(bad[0]["id"]))
            return messagebox.showwarning("Size", f"Unknown size: {bad[0]['size']}")
        warns = [r for r in self.rows if iss.get(r["id"], ("", ""))[1] == "warn"]
        if warns and not retry and not messagebox.askyesno("Check roster", f"{len(warns)} row(s) have warnings (duplicates or missing names).\n\nStart the batch anyway?"):
            self.show_page("roster"); self.tree.selection_set([str(r["id"]) for r in warns]); return
        todo = [r for r in self.rows if r["run"].startswith("✘")] if retry else list(self.rows)
        if not todo: return messagebox.showinfo("Retry failed", "There are no failed rows to retry.")
        dims = {}
        try:
            for s in {canon(r["size"]) for r in todo}:
                w, h = (float(x.get()) for x in self.dims[s])
                if w <= 0 or h <= 0: raise ValueError
                dims[s] = (w, h)
            dpi = int(self.v["dpi"].get())
        except ValueError:
            self.show_page("sizes"); return messagebox.showwarning("Size dimensions", "Check the width / height values for the sizes used in your roster.")
        namew = None
        if self.t["fit_custom"].get():
            try:
                namew = float(self.t["fit_width"].get().replace(",", "."))
                if namew <= 0: raise ValueError
            except ValueError:
                self.show_page("layers"); return messagebox.showwarning("Custom player name width", "Enter a width in inches greater than 0, or turn the custom width off.")
        self._styles_warned = False; self._opts = {}
        cfg = dict(tpl=self.v["tpl"].get(), out=self.v["out"].get(), garment=self.v["garment"].get(), fmt=self.v["fmt"].get(),
                   mode=self.v["mode"].get(), dpi=dpi, naming=self.v["naming"].get(), case=self.v["case"].get(), dims=dims,
                   fast=bool(self.fast.get()), jersey=self.t["jersey"].get(), namew=namew, own=bool(self.t["own"].get()),
                   styles=bool(self.t["styles"].get()), cmap=dict(self.cmap) if self.t["connect"].get() else {}, keep=frozenset(self.keepset))
        jobs = [(r["id"], r["name"], r["no"], r.get("no2", ""), r["size"]) for r in todo]
        for r in todo: r["run"] = "Queued"
        self.cancel_ev.clear(); self.pause_ev.set(); self.running, self.paused = True, False
        self.prog_val, self.prog_max = 0, len(jobs); self.status_text = "Starting…"
        self.met_vals = {k: "0" for k in self.met_vals}; self.met_vals["Total"] = str(len(jobs))
        self._apply_state()
        self.worker_thread = threading.Thread(target=self.worker, args=(jobs, cfg), daemon=True)
        self.worker_thread.start()

    def worker(self, jobs, cfg):  # background thread: talks to Photoshop, reports through self.post()
        ok = bad = 0; t0 = time.time()
        ctx = dict(master=None, sm=None, fast=cfg["fast"], probed=False)
        ps = saved = None; com = False
        try:
            pythoncom.CoInitialize(); com = True
            ps = wc.Dispatch("Photoshop.Application"); saved = self._setup_ps(ps)
            self.say(f"Batch started: {len(jobs)} item(s)" + ("  ·  fast mode" if ctx["fast"] else ""))
            if ctx["fast"]:  # same size next to each other = each size is prepared only once (output names are unaffected)
                jobs = sorted(jobs, key=lambda j: cfg["dims"][canon(j[4])])
            pv = 0.0
            for i, (rid, name, no, no2, size) in enumerate(jobs, 1):
                self.pause_ev.wait()
                if self.cancel_ev.is_set(): self.say("Cancelled."); break
                self.post(self.set_run, rid, "Processing…")
                try:
                    self.last_export = self.process(ps, (name, no, no2, size), cfg, ctx); ok += 1
                    self.say(f"✔ {os.path.basename(self.last_export)}")
                    self.post(self.set_run, rid, "✔ Done")
                    if time.time() - pv > 2.5: pv = time.time(); self.post(self.show_preview)  # thumbnails would steal CPU from Photoshop
                except Exception as e:
                    bad += 1; self.say(f"✘ {name} #{no}: {e}"); self.post(self.set_run, rid, "✘ Failed")
                self.post(self.update_metrics, i, len(jobs), ok, bad, time.time() - t0)
        except Exception as e:
            self.say(f"Fatal: {e}")
        finally:
            self._close(ctx.get("sm")); self._close(ctx["master"])
            if saved is not None: self._restore_ps(ps, saved)
            if com:
                try: pythoncom.CoUninitialize()
                except Exception: pass
        self.post(self.finish, ok, bad, time.time() - t0)

    def set_run(self, rid, text):  # updates ONE table row instead of rebuilding the whole table
        r = self.by_id.get(rid)
        if r is None: return
        r["run"] = text; self._dash_soon()
        t, iid = getattr(self, "tree", None), str(rid)
        try:
            if t is None or not t.exists(iid): return
            i = t.index(iid); q = self.v["search"].get().strip().lower()
            tags = ["odd" if i % 2 else "even", self.row_status(r, {})[1]]
            if q and q in f"{r['name']} {r['no']} {r['no2']} {r['size']}".lower(): tags.append("hit")
            t.item(iid, values=(i + 1, r["name"], r["no"], r["no2"], r["size"], text), tags=tuple(x for x in tags if x))
            t.see(iid)
        except tk.TclError: pass

    def update_metrics(self, i, n, ok, bad, el):
        self.prog_val, self.prog_max, self.status_text = i, n, f"Processing {i}/{n}"; self._dash_soon()
        self.met_vals = dict(zip(self.met_vals, map(str, [n, ok, bad, f"{el:.1f}s", f"{el / i * (n - i):.0f}s", f"{i / el * 60 if el else 0:.1f} p/m"])))
        try:
            self.prog.config(value=i); self.status.config(text=self.status_text)
            for k, v in self.met_vals.items(): self.met[k].config(text=v)
        except tk.TclError: pass

    def set_run_buttons(self):
        failed = not self.running and any(r["run"].startswith("✘") for r in self.rows)
        for b, flag in ((self.b_start, not self.running), (self.b_pause, self.running and not self.paused),
                        (self.b_resume, self.running and self.paused), (self.b_cancel, self.running), (self.b_retry, failed)):
            b.set_enabled(flag)

    def finish(self, ok=0, bad=0, el=0.0):
        cancelled = self.cancel_ev.is_set()
        self.running = self.paused = False
        for r in self.rows:
            if r["run"] == "Queued": r["run"] = ""
        self.status_text = ("Cancelled." if cancelled else "Done.") + f"  {ok} ok, {bad} failed"
        self.status.config(text=self.status_text)
        self.set_run_buttons(); self.refresh_tree(); self.show_preview(); self._dash_soon()
        self.say(f"Finished: {ok} done, {bad} failed in {el:.1f}s")
        if winsound and not cancelled:
            try: winsound.MessageBeep(0x40)
            except Exception: pass
        if self.shutdown.get() and not cancelled:
            subprocess.run(["shutdown", "/s", "/t", "60"], creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            self.say("PC will shut down in 60s (run 'shutdown /a' to abort).")

    def pause(self):
        self.pause_ev.clear(); self.paused = True; self.status_text = "Paused"; self.status.config(text="Paused"); self.set_run_buttons()

    def resume(self):
        self.pause_ev.set(); self.paused = False; self.status_text = f"Processing {self.prog_val}/{self.prog_max}"
        self.status.config(text=self.status_text); self.set_run_buttons()

    def cancel(self):
        self.cancel_ev.set(); self.pause_ev.set(); self.paused = False; self.set_run_buttons()

    # ---------- preview (thumbnail is made in a background thread) ----------
    def show_preview(self):
        p, w = self.last_export, getattr(self, "prev", None)
        if not p or w is None or not w.winfo_exists(): return
        if p == self._img_path and self._img is not None:
            w.config(image=self._img, text="", width=0, height=0)
        elif p.lower().endswith((".jpg", ".png")):
            if not self._pv_busy:
                self._pv_busy = True
                threading.Thread(target=self._preview_job, args=(p,), daemon=True).start()
        else:
            w.config(image="", text=os.path.basename(p), width=30, height=7)

    def _preview_job(self, path):
        im = None
        try:
            if load_pil():
                im = Image.open(path)
                try: im.draft("RGB", (px(500), px(300)))  # JPEG: decode at reduced size = much faster
                except Exception: pass
                im = im.convert("RGB"); im.thumbnail((px(250), px(150)))
        except Exception:
            im = None
        self.post(self._thumb_ready, im, path)

    def _thumb_ready(self, im, path):
        self._pv_busy = False
        w = getattr(self, "prev", None)
        if im is not None and w is not None and w.winfo_exists():
            self._img = ImageTk.PhotoImage(im); self._img_path = path
            w.config(image=self._img, text="", width=0, height=0)
        if self.last_export and self.last_export != path: self.show_preview()  # a newer export arrived meanwhile

    def on_close(self):
        if self.running:
            if not messagebox.askyesno("Batch running", "A batch is still running.\n\nCancel it and exit?"): return
            self.cancel()
            if self.worker_thread is not None: self.worker_thread.join(5)
        self._save(); self.destroy()

    def open_out(self):
        if os.path.isdir(self.v["out"].get()): os.startfile(self.v["out"].get())

    def view_last(self):
        if self.last_export and os.path.exists(self.last_export): os.startfile(self.last_export)


def main():
    try:
        App().mainloop()
    except Exception:
        txt = traceback.format_exc()
        try:
            with open(CRASH_LOG, "a", encoding="utf-8") as f: f.write(time.strftime("%Y-%m-%d %H:%M:%S ") + txt + "\n")
        except OSError:
            pass
        try:
            r = tk.Tk(); r.withdraw()
            messagebox.showerror("QOW Sizing Automation Pro", "The app could not start.\n\n" + txt[-700:] + "\nDetails saved to:\n" + CRASH_LOG)
            r.destroy()
        except Exception:
            pass


if __name__ == "__main__":
    main()
