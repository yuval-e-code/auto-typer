"""
Auto Typer 2.0 - מקליד טקסט בכל שדה שתבחרו (למשל חלונית בכרום).

התקנה:   pip install customtkinter pynput
הרצה:    python auto_typer.py

קיצורי מקלדת (עובדים מכל חלון):
  F8   - הקלדה מיידית במקום שבו נמצא הסמן (בלי ספירה לאחור)
  F9   - השהיה / המשך
  Esc  - עצירה
"""

import html
import json
import os
import re
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
import platform
import queue
import random
import threading
import time
from pathlib import Path
from tkinter import filedialog

import customtkinter as ctk
from pynput import keyboard
from pynput.keyboard import Controller, Key, KeyCode

APP_DIR = Path.home() / ".auto_typer"
CONFIG_FILE = APP_DIR / "config.json"
IS_MAC = platform.system() == "Darwin"
IS_WIN = platform.system() == "Windows"
VERSION = "3.3"
REMOTE_MAX_CPS = 40   # מעל זה שולחן עבודה מרוחק מתחיל לאבד/לבלבל הקשות

MODES = {"human": "אנושי", "fixed": "קבוע", "turbo": "טורבו", "paste": "הדבקה מהירה"}
MODES_REV = {v: k for k, v in MODES.items()}
THEMES = {"dark": "כהה", "light": "בהיר", "system": "מערכת"}
THEMES_REV = {v: k for k, v in THEMES.items()}

DEFAULTS = {
    "theme": "dark",
    "mode": "human",
    "cps": 25,            # תווים לשנייה
    "countdown": 5,       # שניות
    "repeat": 1,
    "shift_enter": True,
    "code_mode": True,
    "remote_mode": True,
    "heb_switch": False,
    "lang_method": "alt_digits",
    "variability": 50,
    "typos": False,
    "topmost": False,
    "minimize": True,
    "paste_chunk": 6000,   # הדבקה בחלקים: תווים מקסימום לכל הדבקה (0 = בלי חלוקה)
    "paste_delay": 2.0,    # שניות המתנה אחרי עדכון הלוח, לפני ה-Ctrl+V (זמן לסנכרון הלוח למחשב המרוחק)
    "snippets": [],
}

GREEN, GREEN_HOVER = "#16a34a", "#15803d"
RED, RED_HOVER = "#dc2626", "#b91c1c"
AMBER, AMBER_HOVER = "#d97706", "#b45309"


# ---------------------------------------------------------------- config ---
def load_config():
    cfg = dict(DEFAULTS)
    try:
        cfg.update(json.loads(CONFIG_FILE.read_text(encoding="utf-8")))
    except Exception:
        pass
    cfg.pop("last_text", None)  # לא שומרים טקסט מהרצה קודמת
    return cfg


def save_config(cfg):
    try:
        APP_DIR.mkdir(exist_ok=True)
        CONFIG_FILE.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def is_rtl(text):
    for ch in text:
        if "֐" <= ch <= "ۿ":
            return True
        if ch.isalpha():
            return False
    return False



# ------------------------------------------------------------ file reading ---
def _xml_texts(data, para_tag, text_tags, tab_tag=None):
    """מחלץ טקסט מ-XML של Office: פסקה לכל para_tag."""
    root = ET.fromstring(data)
    out = []
    for p in root.iter():
        if p.tag.rsplit("}", 1)[-1] != para_tag:
            continue
        parts = []
        for el in p.iter():
            name = el.tag.rsplit("}", 1)[-1]
            if name in text_tags and el.text:
                parts.append(el.text)
            elif tab_tag and name == tab_tag:
                parts.append("\t")
            elif name == "br":
                parts.append("\n")
        out.append("".join(parts))
    return "\n".join(out)


def _read_docx(path):
    with zipfile.ZipFile(path) as z:
        return _xml_texts(z.read("word/document.xml"), "p", {"t"}, "tab")


def _read_pptx(path):
    with zipfile.ZipFile(path) as z:
        slides = sorted((n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)),
                        key=lambda n: int(re.findall(r"\d+", n)[-1]))
        return "\n\n".join(_xml_texts(z.read(n), "p", {"t"}) for n in slides)


def _read_odf(path):
    with zipfile.ZipFile(path) as z:
        return _xml_texts(z.read("content.xml"), "p", {"p", "span", "s"})


def _read_xlsx(path):
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        out = []
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                if any(v is not None for v in row):
                    out.append("\t".join("" if v is None else str(v) for v in row))
        return "\n".join(out)
    except ImportError:
        pass
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter(ns + "si"):
                shared.append("".join(t.text or "" for t in si.iter(ns + "t")))
        out = []
        for n in sorted(n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n)):
            for row in ET.fromstring(z.read(n)).iter(ns + "row"):
                cells = []
                for c in row.iter(ns + "c"):
                    v = c.find(ns + "v")
                    if c.get("t") == "s" and v is not None:
                        cells.append(shared[int(v.text)])
                    elif c.get("t") == "inlineStr":
                        cells.append("".join(t.text or "" for t in c.iter(ns + "t")))
                    else:
                        cells.append("" if v is None else v.text or "")
                out.append("\t".join(cells))
        return "\n".join(out)


def _read_pdf(path):
    try:
        from pypdf import PdfReader
    except ImportError:
        raise ValueError("לקריאת PDF צריך להתקין: pip install pypdf")
    return "\n\n".join((pg.extract_text() or "") for pg in PdfReader(path).pages)


def _read_ipynb(path):
    nb = json.loads(Path(path).read_text(encoding="utf-8"))
    cells = []
    for c in nb.get("cells", []):
        src = c.get("source", "")
        cells.append("".join(src) if isinstance(src, list) else src)
    return "\n\n".join(cells)


def _decode_text(raw):
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16")
    if b"\x00" in raw[:4096]:
        raise ValueError("זה נראה כמו קובץ בינארי (תמונה/תוכנה) ולא טקסט")
    for enc in ("utf-8-sig", "cp1255"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode("latin-1")


def _strip_html(text):
    text = re.sub(r"(?is)<(script|style).*?</\1>", "", text)
    text = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</li>|</h\d>|</tr>", "\n", text)
    return html.unescape(re.sub(r"<[^>]+>", "", text))


def _strip_rtf(text):
    text = re.sub(r"\\'([0-9a-f]{2})", lambda m: bytes([int(m.group(1), 16)]).decode("cp1255", "replace"), text)
    text = re.sub(r"\\u(-?\d+)\??", lambda m: chr(int(m.group(1)) % 65536), text)
    text = re.sub(r"\\par[d]?\b ?", "\n", text)
    text = re.sub(r"\\[a-zA-Z]+-?\d* ?|[{}]", "", text)
    return text


def read_any_file(path):
    """קורא כמעט כל קובץ ומחזיר את הטקסט שבו."""
    ext = Path(path).suffix.lower()
    readers = {".docx": _read_docx, ".docm": _read_docx, ".pptx": _read_pptx, ".xlsx": _read_xlsx,
               ".xlsm": _read_xlsx, ".odt": _read_odf, ".odp": _read_odf, ".pdf": _read_pdf,
               ".ipynb": _read_ipynb}
    if ext in readers:
        return readers[ext](path)
    text = _decode_text(Path(path).read_bytes())
    if ext in (".html", ".htm", ".xhtml"):
        text = _strip_html(text)
    elif ext == ".rtf":
        text = _strip_rtf(text)
    return text


# ----------------------------------------------------------- char cleanup ---
CHAR_FIXES = {
    "“": '"', "”": '"', "„": '"', "״": '"', "‘": "'", "’": "'", "׳": "'", "–": "-", "—": "-",
    "−": "-", "…": "...", "\u00a0": " ", "\u2009": " ", "±": "+/-", "×": "x", "÷": "/",
    "≤": "<=", "≥": ">=", "≠": "!=", "→": "->", "←": "<-", "⇒": "=>", "•": "*", "·": "*",
    "°": " deg", "€": "EUR", "₪": "NIS", "✓": "V", "✔": "V", "✗": "X", "✘": "X",
}


def fix_special_chars(text):
    """מחליף תווים מיוחדים במקבילה רגילה, ומוחק אימוג'י וסימנים בלתי נראים."""
    text = "".join(CHAR_FIXES.get(c, c) for c in text)
    out = []
    for c in text:
        cat = unicodedata.category(c)
        if cat in ("So", "Cf", "Co", "Cs") or "\ufe00" <= c <= "\ufe0f":
            continue
        out.append(c)
    return "".join(out)



# ------------------------------------------------- hebrew-safe code prepare ---
_HEB = re.compile(r"[֐-׿יִ-ﭏ]")


def prepare_code(text, keep_comment_hebrew=False):
    r"""מכין קוד להקלדה בלי שום החלפת שפה:
    * עברית בתוך מחרוזות ("..." / '...') -> \uXXXX  (R/Python/JS מבינים את זה זהה למקור)
    * הערה (#) שיש בה עברית -> מושמטת (שורת הערה מלאה נשארת כ-'#' כדי לשמור על מספרי השורות)
    מחזיר (טקסט, מספר הערות שהושמטו, מספר תווים שהומרו)."""
    out, dropped, escaped = [], 0, 0
    q = None  # סוג המרכאות הפתוחות (נמשך גם לשורה הבאה)
    for line in text.split("\n"):
        res, i = [], 0
        while i < len(line):
            c = line[i]
            if q:
                if c == "\\" and i + 1 < len(line):
                    res.append(line[i:i + 2])
                    i += 2
                    continue
                if c == q:
                    q = None
                    res.append(c)
                elif q in "\"'" and _HEB.match(c):
                    res.append("\\u%04x" % ord(c))
                    escaped += 1
                else:
                    res.append(c)
            elif c in "\"'`":
                q = c
                res.append(c)
            elif c == "#":
                comment = line[i:]
                if _HEB.search(comment) and not keep_comment_hebrew:
                    dropped += 1
                    code_part = "".join(res).rstrip()
                    res = [code_part] if code_part else ["#"]
                else:
                    res.append(comment)
                break
            else:
                res.append(c)
            i += 1
        out.append("".join(res))
    return "\n".join(out), dropped, escaped

# ------------------------------------------------------------- key sender ---
# מקלדת אמריקאית: תו -> (scancode, צריך Shift)
US_KEYS = {}
for _row, _shifted, _start in [
    ("1234567890-=", "!@#$%^&*()_+", 0x02),
    ("qwertyuiop[]", "QWERTYUIOP{}", 0x10),
    ("asdfghjkl;'", 'ASDFGHJKL:"', 0x1E),
    ("zxcvbnm,./", "ZXCVBNM<>?", 0x2C),
]:
    for _i, (_a, _b) in enumerate(zip(_row, _shifted)):
        US_KEYS[_a] = (_start + _i, False)
        US_KEYS[_b] = (_start + _i, True)
US_KEYS.update({"`": (0x29, False), "~": (0x29, True), "\\": (0x2B, False), "|": (0x2B, True),
                " ": (0x39, False)})
US_BASE = {sc: ch for ch, (sc, sh) in US_KEYS.items() if not sh}

# עברית תקנית (SI-1452): אות -> המקש האנגלי שעליו היא נמצאת
HEB_KEYS = dict(zip("קראטוןםפשדגכעיחלךףזסבהנמצתץ", "ertyuiopasdfghjkl;zxcvbnm,."))

_ROWS = ["qwertyuiop", "asdfghjkl", "zxcvbnm"]
NEIGHBORS = {r[i]: r[max(0, i - 1):i] + r[i + 1:i + 2] for r in _ROWS for i in range(len(r))}

LANG_METHODS = {  # מפתח -> תיאור בממשק
    "alt_digits": "Alt+Shift+1 / Alt+Shift+2 (מומלץ)",
    "ctrl_digits": "Ctrl+Shift+1 / Ctrl+Shift+2",
    "toggle": "Alt+Shift (החלפה - פחות אמין)",
}
LANG_METHODS_REV = {v: k for k, v in LANG_METHODS.items()}


def untypable_chars(text, remote, heb_switch):
    """תווים שלא יגיעו ליעד במצב שולחן עבודה מרוחק."""
    if not remote:
        return []
    return [c for c in text if c not in US_KEYS and c not in "\n\r\t"
            and not (heb_switch and c in HEB_KEYS)]


NAMED = {  # שם -> (scancode, extended)
    "enter": (0x1C, False), "tab": (0x0F, False), "end": (0x4F, True), "delete": (0x53, True),
    "home": (0x47, True), "backspace": (0x0E, False),
    "shift": (0x2A, False), "alt": (0x38, False), "ctrl": (0x1D, False),
}

if IS_WIN:
    import ctypes
    from ctypes import wintypes

    _ULONG_PTR = ctypes.c_size_t

    class _KEYBDINPUT(ctypes.Structure):
        _fields_ = [("wVk", wintypes.WORD), ("wScan", wintypes.WORD), ("dwFlags", wintypes.DWORD),
                    ("time", wintypes.DWORD), ("dwExtraInfo", _ULONG_PTR)]

    class _MOUSEINPUT(ctypes.Structure):
        _fields_ = [("dx", wintypes.LONG), ("dy", wintypes.LONG), ("mouseData", wintypes.DWORD),
                    ("dwFlags", wintypes.DWORD), ("time", wintypes.DWORD), ("dwExtraInfo", _ULONG_PTR)]

    class _INPUTUNION(ctypes.Union):
        _fields_ = [("ki", _KEYBDINPUT), ("mi", _MOUSEINPUT)]

    class _INPUT(ctypes.Structure):
        _fields_ = [("type", wintypes.DWORD), ("u", _INPUTUNION)]

    _SendInput = ctypes.windll.user32.SendInput
    _SendInput.argtypes = (wintypes.UINT, ctypes.POINTER(_INPUT), ctypes.c_int)

    _user32 = ctypes.windll.user32
    _user32.LoadKeyboardLayoutW.restype = ctypes.c_void_p
    _user32.LoadKeyboardLayoutW.argtypes = (wintypes.LPCWSTR, wintypes.UINT)
    _user32.GetKeyboardLayout.restype = ctypes.c_void_p
    _user32.GetKeyboardLayout.argtypes = (wintypes.DWORD,)
    _user32.GetForegroundWindow.restype = wintypes.HWND
    _user32.GetWindowThreadProcessId.argtypes = (wintypes.HWND, ctypes.c_void_p)
    _user32.GetWindowThreadProcessId.restype = wintypes.DWORD
    _user32.PostMessageW.argtypes = (wintypes.HWND, wintypes.UINT, ctypes.c_size_t, ctypes.c_void_p)

    def force_english_layout():
        """מעביר את המקלדת של החלון הפעיל (כרום) לאנגלית דרך Windows - בלי הקשות.
        מחזיר (חלון, שפה קודמת) כדי להחזיר בסוף."""
        hwnd = _user32.GetForegroundWindow()
        if not hwnd:
            return None
        old = _user32.GetKeyboardLayout(_user32.GetWindowThreadProcessId(hwnd, None))
        en = _user32.LoadKeyboardLayoutW("00000409", 0x1)  # English (US), KLF_ACTIVATE
        if (old or 0) & 0xFFFF != 0x0409:
            _user32.PostMessageW(hwnd, 0x0050, 0, en)  # WM_INPUTLANGCHANGEREQUEST
            time.sleep(0.4)  # לתת לשפה להתחלף (וגם לשולחן העבודה המרוחק להסתנכרן)
            return hwnd, old
        return None

    def restore_layout(saved):
        if saved:
            hwnd, old = saved
            _user32.PostMessageW(hwnd, 0x0050, 0, old)

    def _send_scan(scan, up=False, ext=False):
        flags = 0x0008 | (0x0002 if up else 0) | (0x0001 if ext else 0)  # SCANCODE | KEYUP | EXTENDED
        inp = _INPUT(type=1, u=_INPUTUNION(ki=_KEYBDINPUT(0, scan, flags, 0, 0)))
        _SendInput(1, ctypes.byref(inp), ctypes.sizeof(_INPUT))


class KeySender:
    """שולח הקשות. במצב 'מרוחק' לוחץ על מקשים פיזיים (scancode) עם Shift אמיתי,
    כמו מקלדת רגילה - זה מה ששולחנות עבודה מרוחקים בדפדפן (Citrix/RDP/Horizon) מבינים."""

    def __init__(self, remote, heb_switch, lang_method="alt_digits", lang_delay=0.25):
        self.kb = Controller()
        self.remote = remote
        self.heb_switch = remote and heb_switch
        self.lang_method = lang_method
        self.lang_delay = lang_delay
        self.heb_on = False
        self.hold = 0.005 if remote else 0.0
        self.skipped = []
        self._pyn = {"enter": Key.enter, "tab": Key.tab, "end": Key.end, "delete": Key.delete, "home": Key.home,
                     "backspace": Key.backspace,
                     "shift": Key.shift, "alt": Key.alt, "ctrl": Key.cmd if IS_MAC else Key.ctrl}

    # --- מקשים בודדים ---
    def down(self, name_or_scan):
        self._key(name_or_scan, up=False)

    def up(self, name_or_scan):
        self._key(name_or_scan, up=True)

    def _key(self, k, up):
        if self.remote and IS_WIN:
            sc, ext = NAMED[k] if isinstance(k, str) else (k, False)
            _send_scan(sc, up, ext)
        else:
            if isinstance(k, str):
                key = self._pyn[k]
            else:
                key = KeyCode.from_char(US_BASE[k])
            (self.kb.release if up else self.kb.press)(key)

    def tap(self, k, shift=False):
        # בשולחן עבודה מרוחק: מרווח קטן בין לחיצה לשחרור, וב-Shift בפרט,
        # כדי שהחיבור לא יאבד/יחליף סדר של אירועים (זה מה שגרם ל-Shift "תקוע").
        h = self.hold
        if shift:
            self.down("shift")
            if h:
                time.sleep(h)
        self.down(k)
        if h:
            time.sleep(h)
        self.up(k)
        if shift:
            if h:
                time.sleep(h)
            self.up("shift")
        if h:
            time.sleep(h)

    def release_modifiers(self):
        """שחרור 'ליתר ביטחון' של Shift/Ctrl/Alt - בטוח גם אם הם לא לחוצים."""
        for m in ("shift", "ctrl", "alt"):
            self.up(m)

    def paste(self):
        self.down("ctrl")
        self.tap(US_KEYS["v"][0])
        self.up("ctrl")

    def _set_lang(self, heb):
        """עובר לעברית/אנגלית. בשיטות 1/2 הקיצור בוחר שפה מסוימת (ולא 'מחליף'),
        כך שגם אם לחיצה אחת הלכה לאיבוד - ההחלפה הבאה מתקנת, ואין 'היפוך' של כל ההמשך."""
        if self.lang_method == "toggle":
            if self.heb_on == heb:
                return
            self.down("alt")
            self.down("shift")
            self.up("shift")
            self.up("alt")
        else:
            mod = "alt" if self.lang_method == "alt_digits" else "ctrl"
            self.down(mod)
            self.down("shift")
            self.tap(US_KEYS["2" if heb else "1"][0])
            self.up("shift")
            self.up(mod)
        self.heb_on = heb
        time.sleep(self.lang_delay)  # לתת לשפה להתחלף במחשב המרוחק

    def begin(self):
        # לא שולחים "עבור לאנגלית" בהתחלה: אם הקיצור לא מוגדר במחשב המרוחק,
        # Windows מפרש אותו כ-Alt+Shift רגיל ומחליף לעברית. מניחים שמתחילים באנגלית.
        self.heb_on = False

    def ensure_english(self):
        if self.heb_switch and self.heb_on:
            self._set_lang(False)

    # --- תו ---
    def _unicode(self, ch):
        try:
            self.kb.type(ch)
        except Exception:
            self.skipped.append(ch)

    def char(self, ch):
        if not self.remote:
            self._unicode(ch)
            return
        if self.heb_switch and ch in HEB_KEYS:
            if not self.heb_on:
                self._set_lang(True)
            self.tap(US_KEYS[HEB_KEYS[ch]][0])
            return
        if ch in US_KEYS:
            # רווח וספרות זהים בשתי השפות - אין צורך להחליף
            if self.heb_on and not (ch == " " or ch.isdigit()):
                self._set_lang(False)
            sc, sh = US_KEYS[ch]
            self.tap(sc, shift=sh)
            return
        # תו שאין לו מקש (עברית בלי החלפת שפה, אימוג'י...) - שולחן עבודה מרוחק לא מקבל
        # אותו בכל מקרה, אז מדלגים עליו וממשיכים במקום לעצור
        self.skipped.append(ch)


# ---------------------------------------------------------------- engine ---
def set_system_clipboard(text, widget=None):
    """כותב טקסט ללוח המערכת ומוודא שנקלט.
    ב-Mac: דרך pbcopy. הלוח של Tk 8.6 ב-Mac מעדכן את ה-pasteboard "בעצלתיים" (addTypes בלי
    לקדם את changeCount), ולכן Horizon/RDP לא רואים שהלוח השתנה ומדביקים שוב את התוכן הקודם.
    ב-Windows: דרך Tk (חייב לרוץ ב-thread הראשי - widget)."""
    if IS_MAC:
        import subprocess
        env = dict(os.environ, LANG="en_US.UTF-8", LC_ALL="en_US.UTF-8")
        subprocess.run(["pbcopy"], input=text.encode("utf-8"), check=True, env=env)
        back = subprocess.run(["pbpaste"], capture_output=True, check=True, env=env).stdout.decode("utf-8", "replace")
        if back != text:
            raise RuntimeError("הלוח לא עודכן כמו שצריך (pbpaste החזיר תוכן אחר)")
        return
    if widget is None:
        raise RuntimeError("clipboard write needs the Tk widget on this platform")
    widget.clipboard_clear()
    widget.clipboard_append(text)
    widget.update_idletasks()


def split_paste_chunks(text, limit):
    """מחלק טקסט לחלקים של עד `limit` תווים, תמיד בגבול שורה (שורה לא נחתכת באמצע).
    שורה בודדת שארוכה מהמגבלה נחתכת בכוח. limit<=0 מחזיר חלק אחד."""
    if limit is None or limit <= 0 or len(text) <= limit:
        return [text] if text else []
    chunks, cur = [], ""
    for line in text.splitlines(keepends=True):
        while len(line) > limit:                 # שורה ענקית - חיתוך בכוח
            if cur:
                chunks.append(cur)
                cur = ""
            chunks.append(line[:limit])
            line = line[limit:]
        if len(cur) + len(line) > limit:
            chunks.append(cur)
            cur = ""
        cur += line
    if cur:
        chunks.append(cur)
    return chunks


class Typer:
    """מנוע ההקלדה. רץ ב-thread נפרד ומדווח לממשק דרך תור אירועים."""

    def __init__(self, events):
        self.events = events
        self.stop_ev = threading.Event()
        self.pause_ev = threading.Event()
        self.running = False
        self._next_t = 0.0
        self._drift = 1.0

    def start(self, text, opts):
        if self.running:
            return
        self.running = True
        self.stop_ev.clear()
        self.pause_ev.clear()
        threading.Thread(target=self._run, args=(text, opts), daemon=True).start()

    def stop(self):
        self.stop_ev.set()

    def _set_clipboard(self, text):
        """מעדכן את הלוח. ב-Mac ישירות (pbcopy); אחרת דרך ה-thread הראשי (Tk לא בטוח מ-thread אחר)."""
        if IS_MAC:
            set_system_clipboard(text)
            return
        done = threading.Event()
        self.events.put(("clipboard", (text, done)))
        if not done.wait(5) and not self.stop_ev.is_set():
            raise RuntimeError("עדכון הלוח לא הסתיים")

    def toggle_pause(self):
        if self.pause_ev.is_set():
            self.pause_ev.clear()
        else:
            self.pause_ev.set()
        return self.pause_ev.is_set()

    def _delay(self, ch, opts):
        cps = opts["cps"]
        if opts.get("remote_mode"):
            cps = min(cps, REMOTE_MAX_CPS)
        base = 1.0 / max(cps, 1)
        if opts["mode"] != "human":
            return base
        v = opts.get("variability", 50) / 100.0  # 0 = קבוע, 1 = משתנה מאוד

        # "מצב רוח": הקצב נסחף לאט - פרצים מהירים ותקופות איטיות יותר
        self._drift += random.gauss(0, 0.06 * v) + (1.0 - self._drift) * 0.02
        self._drift = min(1 + 0.6 * v, max(1 - 0.5 * v, self._drift))

        d = base / self._drift * random.lognormvariate(0, 0.35 * v + 0.05)
        if ch in US_KEYS and US_KEYS[ch][1]:
            d *= 1 + 0.4 * v                       # תווים עם Shift איטיים יותר
        if ch == " ":
            d += random.uniform(0, base * 2 * v)   # הפסקה קטנה בין מילים
        elif ch in ".,!?;:":
            d += random.uniform(0.05, 0.35) * v
        elif ch == "\n":
            d += random.uniform(0.15, 0.8) * v     # סוף שורה
        if random.random() < 0.012 * v and ch in " \n":
            d += random.uniform(0.6, 2.2)          # "רגע של מחשבה"
        return d

    def _checkpoint(self):
        """מטפל בהשהיה. מחזיר False אם צריך לעצור."""
        if self.pause_ev.is_set():
            while self.pause_ev.is_set() and not self.stop_ev.is_set():
                time.sleep(0.05)
            self._next_t = time.perf_counter()
        return not self.stop_ev.is_set()

    def _pace(self, ch, opts):
        # תזמון לפי "שעון יעד": ב-Windows sleep קצר מתעגל ל-~15ms, אז ישנים רק
        # כשמקדימים את הלו"ז - כך מהירויות גבוהות באמת מתקבלות.
        if opts["mode"] == "turbo" and not opts.get("remote_mode"):
            return
        self._next_t += self._delay(ch, opts)
        wait = self._next_t - time.perf_counter()
        if wait > 0.001:
            time.sleep(wait)
        elif wait < -0.25:
            self._next_t = time.perf_counter()

    def _clear_right(self, ks):
        # מוחק סוגריים/מרכאות שהעורך סגר אוטומטית מימין לסמן
        ks.tap("end", shift=True)
        ks.tap("delete")

    def _run(self, text, opts):
        stopped = False
        ks = KeySender(opts.get("remote_mode", False), False)
        saved_layout = None
        self._drift = 1.0
        typos = opts["mode"] == "human" and opts.get("typos", False)
        try:
            time.sleep(0.3)  # לתת למקש הקיצור להשתחרר
            if ks.remote and IS_WIN and opts["mode"] != "paste":
                saved_layout = force_english_layout()
            if opts["mode"] == "paste":
                chunks = split_paste_chunks(text, int(opts.get("paste_chunk", 0) or 0))
                if len(chunks) <= 1:
                    ks.paste()                      # הלוח כבר הוגדר ע"י הממשק
                    self.events.put(("progress", 1.0))
                    return
                # הדבקה בחלקים: לכל חלק - עדכון הלוח (ב-thread הראשי), המתנה לסנכרון
                # הלוח למחשב המרוחק, Ctrl+V, ורגע לנחות לפני שמחליפים את הלוח שוב.
                delay = max(0.2, float(opts.get("paste_delay", 2.0) or 0.2))
                n = len(chunks)
                for i, chunk in enumerate(chunks):
                    if not self._checkpoint():
                        stopped = True
                        break
                    self.events.put(("chunk", (i + 1, n)))
                    self._set_clipboard(chunk)
                    time.sleep(delay)
                    if not self._checkpoint():
                        stopped = True
                        break
                    ks.paste()
                    self.events.put(("progress", (i + 1) / n))
                    time.sleep(max(0.5, delay / 2))
                if not stopped:
                    self.events.put(("progress", 1.0))
                return

            code = opts.get("code_mode", False)
            lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
            if code:
                # העורך מזיח לבד אחרי Enter, לכן לא מקלידים את הרווחים שבתחילת השורה
                lines = [ln.lstrip(" \t").replace("\t", "    ") for ln in lines]
            total = max(1, sum(len(ln) for ln in lines) + len(lines) - 1)
            done = 0
            ks.begin()
            if opts.get("clear_line"):
                # המשך אחרי עצירה: מוחקים את השורה שהוקלדה חלקית
                ks.tap("end")
                ks.tap("home", shift=True)
                ks.tap("delete")
                time.sleep(0.05)
            self._next_t = time.perf_counter()

            for li, line in enumerate(lines):
                for ch in line:
                    if not self._checkpoint():
                        stopped = True
                        break
                    if typos and ch.lower() in NEIGHBORS and random.random() < 0.02:
                        # שגיאת הקלדה: מקש שכן, רגע של "שמתי לב", ומחיקה
                        wrong = random.choice(NEIGHBORS[ch.lower()])
                        ks.char(wrong.upper() if ch.isupper() else wrong)
                        self._pace(wrong, opts)
                        time.sleep(random.uniform(0.12, 0.4))
                        ks.tap("backspace")
                        self._next_t = time.perf_counter()
                    if ch == "\t":
                        ks.tap("tab")
                    else:
                        ks.char(ch)
                    done += 1
                    if done % 5 == 0:
                        self.events.put(("progress", done / total))
                    self._pace(ch, opts)
                if stopped or li == len(lines) - 1:
                    break
                if not self._checkpoint():
                    stopped = True
                    break
                if ks.remote:
                    ks.release_modifiers()
                    time.sleep(0.06)
                if code:
                    self._clear_right(ks)
                    ks.tap("enter")
                else:
                    ks.tap("enter", shift=opts["shift_enter"])
                if ks.remote:
                    # הפסקת נשימה: נותנים לחיבור המרוחק להדביק את הקצב
                    time.sleep(0.08 if (li + 1) % 15 else 0.6)
                    self._next_t = time.perf_counter()
                done += 1
                self.events.put(("progress", done / total))
                self.events.put(("line", li))
                self._pace("\n", opts)
            if not stopped and code:
                self._clear_right(ks)
            if not stopped:
                self.events.put(("progress", 1.0))
        except Exception as e:
            self.events.put(("error", str(e)))
            stopped = True
        finally:
            try:
                ks.release_modifiers()
            except Exception:
                pass
            try:
                if IS_WIN and saved_layout:
                    time.sleep(0.3)
                    restore_layout(saved_layout)
            except Exception:
                pass
            if ks.skipped:
                self.events.put(("skipped", ks.skipped))
            self.running = False
            self.events.put(("done", stopped))


# -------------------------------------------------------------------- UI ---
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.cfg = load_config()
        ctk.set_appearance_mode(self.cfg["theme"])
        ctk.set_default_color_theme("blue")

        self.title(f"Auto Typer {VERSION}")
        self.geometry("960x660")
        self.minsize(800, 580)

        self.events = queue.Queue()
        self.typer = Typer(self.events)
        self.countdown_job = None
        self.minimized_by_us = False
        self.toast = None
        self.last_note = ""
        self.typer_started = False
        self.run_lines = []
        self.lines_done = 0
        self._pending_text = ""
        self._pending_clear = False

        self.f_title = ctk.CTkFont(size=24, weight="bold")
        self.f_head = ctk.CTkFont(size=15, weight="bold")
        self.f_body = ctk.CTkFont(size=13)
        self.f_text = ctk.CTkFont(size=15)

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self._build_main()
        self._build_sidebar()

        self.attributes("-topmost", self.cfg["topmost"])
        self._on_text_change()

        # מצב Ctrl+V (לא נשמר בין הפעלות - תמיד מתחיל כבוי)
        self.ctrlv_on = False
        self._mods = set()
        self._eat_v_up = False
        self._clip_pending = False
        self._cur_mode = self.cfg["mode"]
        listener_kw = {"on_press": self._on_global_key}
        if IS_WIN:
            listener_kw["win32_event_filter"] = self._win_filter
        self.listener = keyboard.Listener(**listener_kw)
        self.listener.daemon = True
        self.listener.start()

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(50, self._poll)

    # ---------- layout ----------
    def _build_main(self):
        main = ctk.CTkFrame(self, fg_color="transparent")
        main.grid(row=0, column=0, sticky="nsew", padx=(16, 8), pady=16)
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(1, weight=1)

        # header
        header = ctk.CTkFrame(main, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        header.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(header, text=f"⌨  Auto Typer {VERSION}", font=self.f_title).grid(row=0, column=1, sticky="e")
        self.theme_btn = ctk.CTkSegmentedButton(
            header, values=list(THEMES.values()), command=self._set_theme, font=self.f_body)
        self.theme_btn.set(THEMES[self.cfg["theme"]])
        self.theme_btn.grid(row=0, column=0, sticky="w")

        bar = ctk.CTkFrame(header, corner_radius=10, border_width=1, border_color=("gray75", "gray30"))
        bar.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        self.ctrlv_switch = ctk.CTkSwitch(
            bar, text="מצב Ctrl+V  –  Ctrl+V בכל חלון יקליד את מה שבלוח לפי ההגדרות", font=self.f_head,
            command=self._toggle_ctrlv, progress_color=GREEN)
        self.ctrlv_switch.pack(side="right", padx=12, pady=8)
        hint = ("Ctrl+Shift+V = הדבקה רגילה" if IS_WIN else "זמין רק ב-Windows")
        ctk.CTkLabel(bar, text=hint, font=self.f_body, text_color=("gray40", "gray60")).pack(side="left", padx=12)
        if not IS_WIN:
            self.ctrlv_switch.configure(state="disabled")

        # text area
        text_card = ctk.CTkFrame(main, corner_radius=14)
        text_card.grid(row=1, column=0, sticky="nsew")
        text_card.grid_columnconfigure(0, weight=1)
        text_card.grid_rowconfigure(1, weight=1)

        tools = ctk.CTkFrame(text_card, fg_color="transparent")
        tools.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 4))
        tools.grid_columnconfigure(0, weight=1)
        self.stats_lbl = ctk.CTkLabel(tools, text="", font=self.f_body, text_color=("gray35", "gray65"))
        self.stats_lbl.grid(row=0, column=0, sticky="w")
        for col, (label, cmd) in enumerate(
                [("נקה", self._clear), ("תקן תווים", self._fix_chars), ("הדבק מהלוח", self._paste_clipboard),
                 ("פתח קובץ", self._open_file)], start=1):
            ctk.CTkButton(tools, text=label, width=90, height=28, font=self.f_body, command=cmd,
                          fg_color="transparent", border_width=1,
                          text_color=("gray10", "gray90")).grid(row=0, column=col, padx=3)

        ctk.CTkButton(tools, text="📋 העתק ל-Ctrl+V", width=130, height=28, font=self.f_body,
                      command=self._arm_ctrlv).grid(row=0, column=5, padx=(3, 0))

        self.textbox = ctk.CTkTextbox(text_card, font=self.f_text, wrap="word", corner_radius=10, border_width=0)
        self.textbox.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))
        self.textbox.bind("<KeyRelease>", lambda e: self._on_text_change())
        self.textbox.bind("<ButtonRelease-1>", lambda e: self.after(10, self._on_text_change))
        self.warn_lbl = ctk.CTkLabel(text_card, text="", font=self.f_body, text_color=("#b45309", "#fbbf24"),
                                     anchor="w", justify="left", wraplength=560)
        self.warn_lbl.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 8))
        self.warn_lbl.grid_remove()

        # settings
        st = ctk.CTkFrame(main, corner_radius=14)
        st.grid(row=2, column=0, sticky="ew", pady=10)
        st.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkLabel(st, text="מצב הקלדה", font=self.f_head).grid(row=0, column=1, sticky="e", padx=14, pady=(12, 4))
        self.mode_btn = ctk.CTkSegmentedButton(st, values=list(MODES.values()),
                                               command=lambda _: self._on_text_change(), font=self.f_body)
        self.mode_btn.set(MODES[self.cfg["mode"]])
        self.mode_btn.grid(row=0, column=0, sticky="w", padx=14, pady=(12, 4))

        self.cps_lbl = ctk.CTkLabel(st, text="", font=self.f_body)
        self.cps_lbl.grid(row=1, column=1, sticky="e", padx=14)
        self.cps_slider = ctk.CTkSlider(st, from_=5, to=600, number_of_steps=119, command=self._on_slider)
        self.cps_slider.set(self.cfg["cps"])
        self.cps_slider.grid(row=1, column=0, sticky="ew", padx=14, pady=4)

        self.cd_lbl = ctk.CTkLabel(st, text="", font=self.f_body)
        self.cd_lbl.grid(row=2, column=1, sticky="e", padx=14)
        self.cd_slider = ctk.CTkSlider(st, from_=1, to=15, number_of_steps=14, command=self._on_slider)
        self.cd_slider.set(self.cfg["countdown"])
        self.cd_slider.grid(row=2, column=0, sticky="ew", padx=14, pady=4)

        self.var_lbl = ctk.CTkLabel(st, text="", font=self.f_body)
        self.var_lbl.grid(row=3, column=1, sticky="e", padx=14)
        self.var_slider = ctk.CTkSlider(st, from_=0, to=100, number_of_steps=20, command=self._on_slider)
        self.var_slider.set(self.cfg["variability"])
        self.var_slider.grid(row=3, column=0, sticky="ew", padx=14, pady=4)

        opts = ctk.CTkFrame(st, fg_color="transparent")
        opts.grid(row=4, column=0, columnspan=2, sticky="ew", padx=10, pady=(6, 4))
        self.shift_var = ctk.BooleanVar(value=self.cfg["shift_enter"])
        self.code_var = ctk.BooleanVar(value=self.cfg["code_mode"])
        self.top_var = ctk.BooleanVar(value=self.cfg["topmost"])
        self.min_var = ctk.BooleanVar(value=self.cfg["minimize"])
        ctk.CTkCheckBox(opts, text="מצב קוד (RStudio וכו')", variable=self.code_var,
                        font=self.f_body, command=self._on_text_change).pack(side="right", padx=6)
        ctk.CTkCheckBox(opts, text="ירידת שורה עם Shift+Enter", variable=self.shift_var,
                        font=self.f_body).pack(side="right", padx=6)
        ctk.CTkCheckBox(opts, text="תמיד למעלה", variable=self.top_var, font=self.f_body,
                        command=lambda: self.attributes("-topmost", self.top_var.get())).pack(side="right", padx=6)
        ctk.CTkCheckBox(opts, text="מזער בזמן הקלדה", variable=self.min_var,
                        font=self.f_body).pack(side="right", padx=6)
        opts2 = ctk.CTkFrame(st, fg_color="transparent")
        opts2.grid(row=5, column=0, columnspan=2, sticky="ew", padx=10, pady=(0, 4))
        opts3 = ctk.CTkFrame(st, fg_color="transparent")
        opts3.grid(row=6, column=0, columnspan=2, sticky="ew", padx=10, pady=(0, 12))
        self.typos_var = ctk.BooleanVar(value=self.cfg["typos"])
        ctk.CTkCheckBox(opts3, text="שגיאות הקלדה ותיקון (במצב אנושי)", variable=self.typos_var,
                        font=self.f_body).pack(side="right", padx=6)
        self.remote_var = ctk.BooleanVar(value=self.cfg["remote_mode"])
        # החלפת שפה אוטומטית הוסרה: היא שלחה Alt/Ctrl+Shift+ספרה שב-RStudio מעבירים
        # את הפוקוס לקונסולה, ושפה שהתהפכה שיבשה את כל ההמשך. עברית בקוד מטופלת בלי החלפה.
        self.heb_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(opts2, text="שולחן עבודה מרוחק (מקשים פיזיים)", variable=self.remote_var,
                        font=self.f_body, command=self._on_slider).pack(side="right", padx=6)
        # הדבקה בחלקים (למצב "הדבקה מהירה"): מגבלת תווים להדבקה אחת + המתנה בין חלקים
        ctk.CTkLabel(opts2, text="הדבקה בחלקים של:", font=self.f_body).pack(side="right", padx=(14, 4))
        self.chunk_entry = ctk.CTkEntry(opts2, width=64, justify="center")
        self.chunk_entry.insert(0, str(self.cfg.get("paste_chunk", 6000)))
        self.chunk_entry.pack(side="right")
        ctk.CTkLabel(opts2, text="תווים  ·  המתנה:", font=self.f_body).pack(side="right", padx=(4, 4))
        self.chunk_delay_entry = ctk.CTkEntry(opts2, width=48, justify="center")
        self.chunk_delay_entry.insert(0, str(self.cfg.get("paste_delay", 2.0)))
        self.chunk_delay_entry.pack(side="right")
        ctk.CTkLabel(opts2, text="שנ'", font=self.f_body).pack(side="right", padx=(2, 0))
        self.chunk_entry.bind("<KeyRelease>", lambda e: self._on_text_change())
        self.chunk_delay_entry.bind("<KeyRelease>", lambda e: self._on_text_change())
        ctk.CTkLabel(opts, text="חזרות:", font=self.f_body).pack(side="right", padx=(12, 4))
        self.repeat_entry = ctk.CTkEntry(opts, width=50, justify="center")
        self.repeat_entry.insert(0, str(self.cfg["repeat"]))
        self.repeat_entry.pack(side="right")
        ctk.CTkLabel(opts, text="התחל משורה:", font=self.f_body).pack(side="right", padx=(12, 4))
        self.start_line_entry = ctk.CTkEntry(opts, width=60, justify="center")
        self.start_line_entry.insert(0, "1")
        self.start_line_entry.pack(side="right")
        self.repeat_entry.bind("<KeyRelease>", lambda e: self._on_text_change())

        # progress + actions
        act = ctk.CTkFrame(main, fg_color="transparent")
        act.grid(row=3, column=0, sticky="ew")
        act.grid_columnconfigure(0, weight=1)
        self.progress = ctk.CTkProgressBar(act, height=10, corner_radius=5)
        self.progress.set(0)
        self.progress.grid(row=0, column=0, columnspan=4, sticky="ew", pady=(0, 6))
        self.status_lbl = ctk.CTkLabel(act, text="מוכן", font=self.f_body)
        self.status_lbl.grid(row=1, column=0, sticky="w")

        self.resume_btn = ctk.CTkButton(act, text="", height=40, font=self.f_body, fg_color="transparent",
                                        border_width=1, text_color=("gray10", "gray90"), command=self.resume)
        self.resume_btn.grid(row=1, column=0, sticky="e", padx=4)
        self.resume_btn.grid_remove()
        self.stop_btn = ctk.CTkButton(act, text="■  עצור", width=100, height=40, font=self.f_head,
                                      fg_color=RED, hover_color=RED_HOVER, command=self.stop, state="disabled")
        self.stop_btn.grid(row=1, column=1, padx=4)
        self.pause_btn = ctk.CTkButton(act, text="❚❚  השהה", width=110, height=40, font=self.f_head,
                                       fg_color=AMBER, hover_color=AMBER_HOVER, command=self.toggle_pause,
                                       state="disabled")
        self.pause_btn.grid(row=1, column=2, padx=4)
        self.start_btn = ctk.CTkButton(act, text="▶  הקלד", width=140, height=40, font=self.f_head,
                                       fg_color=GREEN, hover_color=GREEN_HOVER, command=self.start_with_countdown)
        self.start_btn.grid(row=1, column=3, padx=(4, 0))

        ctk.CTkLabel(main, text="F8 הקלדה מיידית במקום הסמן   ·   F9 השהיה/המשך   ·   Esc עצירה",
                     font=self.f_body, text_color=("gray40", "gray60")).grid(row=4, column=0, pady=(8, 0))
        self._on_slider()

    def _build_sidebar(self):
        side = ctk.CTkFrame(self, width=250, corner_radius=14)
        side.grid(row=0, column=1, sticky="ns", padx=(8, 16), pady=16)
        side.grid_propagate(False)
        side.grid_columnconfigure(0, weight=1)
        side.grid_rowconfigure(2, weight=1)
        ctk.CTkLabel(side, text="קטעים שמורים", font=self.f_head).grid(row=0, column=0, sticky="e", padx=14, pady=(14, 6))
        ctk.CTkButton(side, text="+  שמור טקסט נוכחי", font=self.f_body,
                      command=self._save_snippet).grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 8))
        self.snip_frame = ctk.CTkScrollableFrame(side, fg_color="transparent")
        self.snip_frame.grid(row=2, column=0, sticky="nsew", padx=6, pady=(0, 10))
        self.snip_frame.grid_columnconfigure(0, weight=1)
        self._render_snippets()

    # ---------- snippets ----------
    def _render_snippets(self):
        for w in self.snip_frame.winfo_children():
            w.destroy()
        if not self.cfg["snippets"]:
            ctk.CTkLabel(self.snip_frame, text="אין עדיין קטעים.\nשמרו טקסט שחוזר על עצמו\nכדי לטעון אותו בלחיצה.",
                         font=self.f_body, text_color=("gray40", "gray60"), justify="center").grid(pady=20)
            return
        for i, snip in enumerate(self.cfg["snippets"]):
            row = ctk.CTkFrame(self.snip_frame, corner_radius=8)
            row.grid(row=i, column=0, sticky="ew", pady=3)
            row.grid_columnconfigure(1, weight=1)
            ctk.CTkButton(row, text="✕", width=28, height=28, fg_color="transparent",
                          hover_color=RED, text_color=("gray30", "gray70"),
                          command=lambda i=i: self._delete_snippet(i)).grid(row=0, column=0, padx=4, pady=4)
            ctk.CTkButton(row, text=snip["name"], anchor="e", height=28, fg_color="transparent",
                          text_color=("gray10", "gray90"), hover_color=("gray80", "gray25"), font=self.f_body,
                          command=lambda i=i: self._load_snippet(i)).grid(row=0, column=1, sticky="ew", padx=(0, 4))

    def _save_snippet(self):
        text = self._get_text()
        if not text:
            self._status("אין טקסט לשמירה")
            return
        default = text.strip().splitlines()[0][:25]
        name = ctk.CTkInputDialog(text=f"שם לקטע (ריק = \"{default}\"):", title="שמירת קטע").get_input()
        if name is None:
            return
        self.cfg["snippets"].append({"name": name.strip() or default, "text": text})
        save_config(self.cfg)
        self._render_snippets()

    def _load_snippet(self, i):
        self._set_text(self.cfg["snippets"][i]["text"])

    def _delete_snippet(self, i):
        del self.cfg["snippets"][i]
        save_config(self.cfg)
        self._render_snippets()

    # ---------- text helpers ----------
    def _get_text(self):
        return self.textbox.get("1.0", "end-1c")

    def _set_text(self, text):
        self.textbox.delete("1.0", "end")
        self.textbox.insert("1.0", text)
        self._on_text_change()

    def _clear(self):
        self._set_text("")

    def _paste_clipboard(self):
        try:
            self._set_text(self.clipboard_get())
        except Exception:
            self._status("הלוח ריק")

    def _open_file(self):
        paths = filedialog.askopenfilenames(filetypes=[
            ("כל הקבצים", "*.*"),
            ("קוד", "*.R *.r *.Rmd *.qmd *.py *.ipynb *.sql *.js *.ts *.java *.c *.cpp *.cs *.sh *.ps1 *.bat"),
            ("מסמכים", "*.txt *.md *.docx *.pptx *.xlsx *.odt *.pdf *.rtf *.html *.htm"),
            ("נתונים", "*.csv *.tsv *.json *.xml *.yaml *.yml *.ini *.log"),
        ])
        if not paths:
            return
        texts, errors = [], []
        for p in paths:
            try:
                texts.append(read_any_file(p))
            except Exception as e:
                errors.append(f"{Path(p).name}: {e}")
        if texts:
            self._set_text("\n\n".join(texts))
            names = ", ".join(Path(p).name for p in paths[:3]) + ("…" if len(paths) > 3 else "")
            self._status(f"נטען: {names}")
        if errors:
            self._status("לא נטען  ·  " + " | ".join(errors))

    def _fix_chars(self):
        text = self._get_text()
        fixed = fix_special_chars(text)
        self._set_text(fixed)
        n = sum(1 for c in text if c in CHAR_FIXES or c not in fixed)
        self._status(f"תוקנו {n} תווים מיוחדים" if fixed != text else "אין תווים לתיקון")

    def _prepare_for_remote(self, text, note=True):
        """בשולחן עבודה מרוחק: מתקן תווים מיוחדים, ובמצב קוד ממיר עברית כך שלא יהיה צורך להחליף שפה."""
        if not self.remote_var.get() or self._cur_mode == "paste":
            return text
        text = fix_special_chars(text)
        if self.code_var.get():
            text, dropped, escaped = prepare_code(text, keep_comment_hebrew=self.heb_var.get())
            if note and (dropped or escaped):
                parts = []
                if escaped:
                    parts.append(f"{escaped} אותיות עברית במחרוזות הוקלדו כ-\\u")
                if dropped:
                    parts.append(f"{dropped} הערות בעברית הושמטו")
                self.last_note = "  ·  ".join(parts)
        return text

    def _selected_text(self):
        try:
            return self.textbox.get("sel.first", "sel.last")
        except Exception:
            return ""

    def _text_to_type(self):
        return self._selected_text() or self._get_text()

    def _repeat(self):
        try:
            return max(1, min(999, int(self.repeat_entry.get())))
        except ValueError:
            return 1

    def _paste_chunk(self):
        try:
            return max(0, int(self.chunk_entry.get()))
        except (ValueError, AttributeError):
            return 0

    def _paste_delay(self):
        try:
            return max(0.2, min(60.0, float(self.chunk_delay_entry.get().replace(",", "."))))
        except (ValueError, AttributeError):
            return 2.0

    def _on_text_change(self):
        full = self._get_text()
        self.textbox.tag_config("dir", justify="right" if is_rtl(full) else "left")
        self.textbox.tag_add("dir", "1.0", "end")
        sel = self._selected_text()
        text = sel or full
        self._cur_mode = MODES_REV[self.mode_btn.get()]

        chars = len(text) * self._repeat()
        words = len(text.split()) * self._repeat()
        mode = MODES_REV[self.mode_btn.get()]
        if mode == "paste" or not chars:
            n_chunks = len(split_paste_chunks(text, self._paste_chunk())) if chars else 0
            if n_chunks > 1:
                secs = n_chunks * (self._paste_delay() + max(0.5, self._paste_delay() / 2))
                eta = f"{n_chunks} חלקים, ~{secs:.0f} שנ'"
            else:
                eta = "מיידי" if chars else "—"
        else:
            cps = 400 if mode == "turbo" else self.cps_slider.get()
            if self.remote_var.get():
                cps = min(cps, REMOTE_MAX_CPS)
            secs = chars / cps * ((1.15 + 0.6 * self.var_slider.get() / 100) if mode == "human" else 1)
            eta = f"{int(secs // 60)}:{int(secs % 60):02d} דק'" if secs >= 60 else f"{secs:.0f} שנ'"
        lines = text.count("\n") + 1 if text else 0
        prefix = "✂ רק הקטע המסומן  ·  " if sel else ""
        self.stats_lbl.configure(
            text=f"{prefix}{chars:,} תווים  ·  {lines:,} שורות  ·  {words:,} מילים  ·  זמן משוער: {eta}")

        prepared = self._prepare_for_remote(text, note=False)
        bad = untypable_chars(prepared, self.remote_var.get(), self.heb_var.get()) if mode != "paste" else []
        if bad:
            uniq = "".join(dict.fromkeys(bad))
            heb = any(c in HEB_KEYS for c in bad)
            tip = "הפעילו את העברית בהגדרות, או " if heb else ""
            self.warn_lbl.configure(text=f"⚠ {len(bad)} תווים לא יוקלדו בשולחן עבודה מרוחק: {uniq[:40]}"
                                         f"   ({tip}לחצו 'תקן תווים')")
            self.warn_lbl.grid()
        elif prepared != text and self.code_var.get() and mode != "paste":
            self.warn_lbl.configure(text="ℹ מצב קוד: עברית במחרוזות תוקלד כ-\\uXXXX (אותו קוד בדיוק), "
                                         "והערות בעברית יושמטו – בלי החלפת שפה, כדי שלא יתבלגן.")
            self.warn_lbl.grid()
        else:
            self.warn_lbl.grid_remove()

    def _on_slider(self, _=None):
        cps = int(self.cps_slider.get())
        capped = self.remote_var.get() and cps > REMOTE_MAX_CPS if hasattr(self, "remote_var") else False
        self.cps_lbl.configure(text=f"מהירות: {min(cps, REMOTE_MAX_CPS) if capped else cps} תווים/שנייה"
                                    + ("  (מוגבל במצב מרוחק)" if capped else ""))
        self.cd_lbl.configure(text=f"ספירה לאחור: {int(self.cd_slider.get())} שניות")
        v = int(self.var_slider.get())
        feel = "קבוע" if v == 0 else "עדין" if v <= 30 else "טבעי" if v <= 65 else "פרוע"
        self.var_lbl.configure(text=f"קצב משתנה: {v}% ({feel})")
        self._on_text_change()

    def _set_theme(self, label):
        self.cfg["theme"] = THEMES_REV[label]
        ctk.set_appearance_mode(self.cfg["theme"])

    def _status(self, text):
        self.status_lbl.configure(text=text)

    def _collect_settings(self):
        self.cfg.update(
            mode=MODES_REV[self.mode_btn.get()],
            cps=int(self.cps_slider.get()),
            countdown=int(self.cd_slider.get()),
            repeat=self._repeat(),
            shift_enter=self.shift_var.get(),
            code_mode=self.code_var.get(),
            remote_mode=self.remote_var.get(),
            heb_switch=False,
            variability=int(self.var_slider.get()),
            typos=self.typos_var.get(),
            topmost=self.top_var.get(),
            minimize=self.min_var.get(),
            paste_chunk=self._paste_chunk(),
            paste_delay=self._paste_delay(),
        )
        save_config(self.cfg)

    # ---------- toast (חלונית צפה קטנה) ----------
    def _show_toast(self):
        if self.toast:
            return
        t = ctk.CTkToplevel(self)
        t.overrideredirect(True)
        t.attributes("-topmost", True)
        w, h = 270, 96
        t.geometry(f"{w}x{h}+{self.winfo_screenwidth() - w - 30}+40")
        box = ctk.CTkFrame(t, corner_radius=12, border_width=2, border_color=GREEN)
        box.pack(fill="both", expand=True)
        self.toast_big = ctk.CTkLabel(box, text="", font=ctk.CTkFont(size=28, weight="bold"))
        self.toast_big.pack(pady=(10, 0))
        self.toast_small = ctk.CTkLabel(box, text="", font=self.f_body)
        self.toast_small.pack()
        self.toast = t

    def _toast(self, big, small):
        if self.toast:
            self.toast_big.configure(text=big)
            self.toast_small.configure(text=small)

    def _hide_toast(self):
        if self.toast:
            self.toast.destroy()
            self.toast = None

    # ---------- run control ----------
    def _busy(self):
        return self.typer.running or self.countdown_job is not None

    def start_with_countdown(self):
        if self._busy():
            return
        if not self._text_to_type():
            self._status("אין טקסט להקלדה")
            return
        self._pending_text = self._text_to_type()
        self._pending_clear = False
        self._collect_settings()
        self._set_running_ui(True)
        self._show_toast()
        if self.cfg["minimize"]:
            self.minimized_by_us = True
            self.iconify()
        self._countdown(self.cfg["countdown"])

    def _countdown(self, n):
        if n > 0:
            self._toast(str(n), "לחצו בתוך הקובץ · מקלדת על ENG")
            self._status(f"מתחיל בעוד {n}…")
            self.countdown_job = self.after(1000, self._countdown, n - 1)
            return
        self.countdown_job = None
        self._begin()

    def _begin(self):
        text = self._pending_text
        if not self._pending_clear and not getattr(self, "_no_repeat", False):  # הרצה חדשה - מוסיפים חזרות
            text = "\n".join([text] * self.cfg["repeat"])
        text = text.replace("\r\n", "\n").replace("\r", "\n")
        text = self._prepare_for_remote(text)
        if not self._pending_clear:
            try:
                start = max(1, int(self.start_line_entry.get()))
            except ValueError:
                start = 1
            if start > 1:
                text = "\n".join(text.split("\n")[start - 1:])
                self.last_note = (self.last_note + "  ·  " if self.last_note else "") + f"התחיל משורה {start}"
            self.start_line_entry.delete(0, "end")
            self.start_line_entry.insert(0, "1")
        self.run_lines = text.split("\n")
        self.lines_done = 0
        self.resume_btn.grid_remove()
        if self.cfg["mode"] == "paste" and len(split_paste_chunks(text, self.cfg.get("paste_chunk", 0))) <= 1:
            set_system_clipboard(text, self)
            self.update()
        self.typer_started = True
        self.progress.set(0)
        self._toast("0%", "מקליד…  Esc לעצירה")
        self._status("מקליד…")
        self._no_repeat = False
        self.typer.start(text, dict(self.cfg, clear_line=self._pending_clear))
        if getattr(self, "_restore_after_test", None):
            self.cfg["heb_switch"], self.cfg["repeat"], self.cfg["code_mode"] = self._restore_after_test
            self._restore_after_test = None
            self.last_note = f"בדיקה: צריך לצאת בדיוק  {self.LANG_TEST}"

    def start_now(self):
        """F8: מקליד מיד במקום שבו נמצא הסמן."""
        if self._busy() or not self._text_to_type():
            return
        self._pending_text = self._text_to_type()
        self._pending_clear = False
        self._collect_settings()
        self._set_running_ui(True)
        self._show_toast()
        self._begin()

    LANG_TEST = "abc שלום abc (OK)"

    def lang_test(self):
        """מקליד שורת בדיקה קצרה כדי לוודא שהחלפת השפה עובדת במחשב היעד."""
        if self._busy():
            return
        self._pending_text = self.LANG_TEST
        self._pending_clear = False
        self._collect_settings()
        saved = (self.cfg["heb_switch"], self.cfg["repeat"], self.cfg["code_mode"])
        self.cfg.update(heb_switch=True, repeat=1, code_mode=False)
        self._restore_after_test = saved
        self._set_running_ui(True)
        self._show_toast()
        if self.cfg["minimize"]:
            self.minimized_by_us = True
            self.iconify()
        self._countdown(self.cfg["countdown"])

    def resume(self):
        """ממשיך מהשורה שבה ההקלדה נעצרה (השורה החלקית נמחקת ומוקלדת מחדש)."""
        if self._busy() or not getattr(self, "run_lines", None):
            return
        self._pending_text = "\n".join(self.run_lines[self.lines_done:])
        self._pending_clear = True
        self._collect_settings()
        self._set_running_ui(True)
        self._show_toast()
        if self.cfg["minimize"]:
            self.minimized_by_us = True
            self.iconify()
        self._countdown(self.cfg["countdown"])

    def stop(self):
        if self.countdown_job:
            self.after_cancel(self.countdown_job)
            self.countdown_job = None
            self._finish(stopped=True)
        elif self.typer.running:
            self.typer.stop()

    def toggle_pause(self):
        if not self.typer.running:
            return
        paused = self.typer.toggle_pause()
        self.pause_btn.configure(text="▶  המשך" if paused else "❚❚  השהה")
        self._status("מושהה (F9 להמשך)" if paused else "מקליד…")
        self._toast("⏸" if paused else f"{int(self.progress.get() * 100)}%",
                    "מושהה – F9 להמשך" if paused else "מקליד…  Esc לעצירה")

    def _set_running_ui(self, running):
        self.start_btn.configure(state="disabled" if running else "normal")
        self.stop_btn.configure(state="normal" if running else "disabled")
        self.pause_btn.configure(state="normal" if running else "disabled", text="❚❚  השהה")

    def _finish(self, stopped):
        self._hide_toast()
        self._set_running_ui(False)
        if not stopped:
            self.progress.set(1)
        msg = "נעצר" if stopped else "הסתיים ✓"
        lines = getattr(self, "run_lines", [])
        if stopped and self.typer_started and self.lines_done < len(lines):
            self.resume_btn.configure(text=f"↻ המשך משורה {self.lines_done + 1}")
            self.resume_btn.grid()
            msg += f" בשורה {self.lines_done + 1}"
        self.typer_started = False
        if self.last_note:
            msg += "  ·  " + self.last_note
            self.last_note = ""
        self._status(msg)
        if self.minimized_by_us:
            self.minimized_by_us = False
            self.deiconify()

    # ---------- Ctrl+V mode ----------
    def _toggle_ctrlv(self):
        self.ctrlv_on = bool(self.ctrlv_switch.get())
        self.title(f"Auto Typer {VERSION}  ·  Ctrl+V פעיל" if self.ctrlv_on else f"Auto Typer {VERSION}")
        if self.ctrlv_on and self._cur_mode == "paste":
            self._status("שימו לב: במצב 'הדבקה מהירה' Ctrl+V עובד כרגיל. בחרו מצב הקלדה אחר.")
        else:
            self._status("מצב Ctrl+V פעיל – לחצו Ctrl+V בכל חלון" if self.ctrlv_on else "מצב Ctrl+V כבוי")

    def _arm_ctrlv(self):
        """מעתיק את הטקסט שבתוכנה (או רק את המסומן) ומפעיל את מצב Ctrl+V,
        כך ש-Ctrl+V בכל חלון אחר יקליד אותו."""
        text = self._text_to_type()
        if not text:
            self._status("אין טקסט להעתקה")
            return
        set_system_clipboard(text, self)
        self.update()
        if not IS_WIN:
            self._status("הטקסט הועתק (מצב Ctrl+V זמין רק ב-Windows)")
            return
        if not self.ctrlv_on:
            self.ctrlv_switch.select()
            self._toggle_ctrlv()
        if self._cur_mode == "paste":
            self._status("הועתק, אבל במצב 'הדבקה מהירה' Ctrl+V מדביק כרגיל – בחרו מצב הקלדה אחר")
        else:
            self._status(f"הועתקו {len(text):,} תווים ✓  לחצו Ctrl+V בחלון היעד כדי להקליד אותם")

    def _own_window_focused(self):
        try:
            fg = ctypes.windll.user32.GetForegroundWindow()
            pid = wintypes.DWORD()
            ctypes.windll.user32.GetWindowThreadProcessId(fg, ctypes.byref(pid))
            return pid.value == os.getpid()
        except Exception:
            return False

    def _win_filter(self, msg, data):
        """רץ ב-thread של pynput לפני שהמקש מגיע לחלונות. יכול 'לבלוע' את Ctrl+V."""
        if data.flags & 0x10:  # LLKHF_INJECTED - הקשה שהתוכנה עצמה שלחה
            return True
        vk = data.vkCode
        down = msg in (0x0100, 0x0104)
        mod = {0x11: "ctrl", 0xA2: "ctrl", 0xA3: "ctrl", 0x10: "shift", 0xA0: "shift", 0xA1: "shift",
               0x12: "alt", 0xA4: "alt", 0xA5: "alt", 0x5B: "win", 0x5C: "win"}.get(vk)
        if mod:
            (self._mods.add if down else self._mods.discard)(mod)
            return True
        if vk == 0x56:  # V
            if down and self.ctrlv_on and self._mods == {"ctrl"} and self._cur_mode != "paste" \
                    and not self._own_window_focused():
                self._eat_v_up = True
                self.events.put(("clip_type", None))
                self.listener.suppress_event()
            elif not down and self._eat_v_up:
                self._eat_v_up = False
                self.listener.suppress_event()
        return True

    def _clip_type(self):
        if self._busy() or self._clip_pending:
            return
        try:
            text = self.clipboard_get()
        except Exception:
            text = ""
        if not text:
            self._status("הלוח ריק או שאין בו טקסט")
            return
        self._clip_pending = True
        self._wait_ctrl_release(text, 0)

    def _wait_ctrl_release(self, text, tries):
        # מחכים שהמשתמש ישחרר את Ctrl, אחרת ההקלדה תהפוך לקיצורי מקלדת
        if self._mods & {"ctrl", "shift", "alt"} and tries < 200:
            self.after(25, self._wait_ctrl_release, text, tries + 1)
            return
        self._clip_pending = False
        if self._busy():
            return
        self._pending_text = text
        self._pending_clear = False
        self._collect_settings()
        self._no_repeat = True
        self._set_running_ui(True)
        self._begin()

    # ---------- events ----------
    def _on_global_key(self, key):
        # רץ ב-thread של pynput: רק שולחים אירוע לתור
        if key == Key.f8:
            self.events.put(("hotkey_start", None))
        elif key == Key.f9:
            self.events.put(("toggle_pause", None))
        elif key == Key.esc:
            self.events.put(("esc", None))

    def _poll(self):
        try:
            while True:
                kind, val = self.events.get_nowait()
                if kind == "progress":
                    self.progress.set(val)
                    if not self.typer.pause_ev.is_set():
                        self._toast(f"{int(val * 100)}%", "מקליד…  Esc לעצירה")
                elif kind == "line":
                    self.lines_done = val + 1
                elif kind == "clipboard":
                    txt, done = val
                    try:
                        set_system_clipboard(txt, self)
                    finally:
                        done.set()
                elif kind == "chunk":
                    i, n = val
                    self._status(f"מדביק חלק {i} מתוך {n}…")
                elif kind == "done":
                    self._finish(val)
                elif kind == "error":
                    self.last_note = f"שגיאה: {val}"
                elif kind == "skipped":
                    uniq = "".join(dict.fromkeys(val))
                    self.last_note = f"דולגו {len(val)} תווים שאין להם מקש: {uniq[:30]}"
                elif kind == "hotkey_start":
                    self.start_now()
                elif kind == "clip_type":
                    self._clip_type()
                elif kind == "toggle_pause":
                    self.toggle_pause()
                elif kind == "esc" and self._busy():
                    self.stop()
        except queue.Empty:
            pass
        self.after(50, self._poll)

    def _on_close(self):
        self.typer.stop()
        self._collect_settings()
        self.listener.stop()
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
