#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PastPack - a window on top of the v6.9 Cambridge pack script.

The pack engine (cambridge_question_pack*.py, v6.9) is used exactly as it is:
this file only replaces its text menus with tabs, check boxes and one button.
Nothing about the way the pack is cut, named or written is changed here.

Put this file next to cambridge_question_pack.py and run it (or Run-Cambridge-Pack.bat).
Python 3.8+ with tkinter, and the same PyMuPDF the script already needs.
"""

import importlib.util
import json
import os
import queue
import re
import sys
import threading
import traceback
from pathlib import Path

import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, ttk

APP_TITLE = "PastPack"
APP_VERSION = "1.0"


def utf8_streams():
    """Make the console streams UTF-8 so no Arabic is ever mangled there.

    Windows consoles start in a legacy code page (cp437 / cp1252) that has no
    Arabic at all; pythonw hands us None instead of a stream. Both cases are
    handled here, and nothing in this window prints Arabic to the console: every
    message the user must read is drawn inside the window.
    """
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.kernel32.SetConsoleOutputCP(65001)
            ctypes.windll.kernel32.SetConsoleCP(65001)
        except Exception:
            pass
HERE = Path(__file__).resolve().parent
SETTINGS_NAME = "cambridge_pack_ui.json"

# ---------------------------------------------------------------- language
# English is the key; AR holds the Arabic wording. RTL flips the whole layout.
RTL = False

AR = {
    # window / brand
    "Cambridge past papers": "أوراق كامبريدج السابقة",
    "عربي": "عربي",

    # tabs
    "Subject": "المادة",
    "Papers": "الأوراق",
    "Options": "الخيارات",
    "Run": "التشغيل",
    "Choose the subject the pack is built from": "اختار المادة اللي الحزمة هتتبني منها",
    "Tick the years, the sessions and the paper codes":
        "علّم على السنوات والجلسات وأكواد الأوراق",
    "How many questions, and where the PDFs go": "عدد الأسئلة، وفين الملفات تتكتب",
    "One button builds the pack": "زرار واحد يبني الحزمة",

    # subject tab
    "Pick the subject first. Everything on the Papers tab belongs to it.":
        "اختار المادة الأول. كل حاجة في تاب الأوراق بتتبعها.",
    "Next: Papers  >": "التالي: الأوراق  <",
    "How it works": "إزاي بيشتغل",
    "1.  Subject  -  pick the subject.": "1.  المادة  -  اختار المادة.",
    "2.  Papers  -  tick the years, the sessions and the paper codes.":
        "2.  الأوراق  -  علّم على السنوات والجلسات وأكواد الأوراق.",
    "3.  Options  -  every question, the first few, or a list you type; where the PDFs go.":
        "3.  الخيارات  -  كل الأسئلة، أو الأول شوية، أو قائمة بتكتبها بنفسك؛ وفولدر الحفظ.",
    "4.  Run  -  one button. It fetches what it needs, cuts the questions "
    "out and writes <code>-questions.pdf and <code>-mark-scheme.pdf, "
    "the same names the script always used.":
        "4.  التشغيل  -  زرار واحد: بيقرا الأوراق، ويقص الأسئلة، ويكتب الملفين "
        "بأسماء السكربت نفسها.",
    "Level: %s.  Papers for this subject are chosen on the Papers tab, "
    "then Generate on the Run tab cuts the questions out and writes the "
    "two PDFs with the same names the script always uses.":
        "المستوى: %s.  أوراق المادة دي بتتحدد في تاب الأوراق، وبعدين زرار «اعمل الحزمة» "
        "في تاب التشغيل بيقص الأسئلة ويكتب الملفين بنفس أسماء السكربت.",
    "Paper folder: %s\n%d files already there, %s.":
        "فولدر الأوراق: %s\nفيه %d ملف بالفعل، بحجم %s.",

    # papers tab
    "Years": "السنوات",
    "Click a year to tick it. The years load by themselves when you pick a "
    "subject; Scan asks the sites again. Offline, type a year and press Add.":
        "دوس على السنة عشان تعلّمها. السنوات بتتحمّل لوحدها أول ما تختار المادة، "
        "وزرار المسح بيسأل المواقع تاني. من غير إنترنت اكتبها واضغط «ضيف».",
    "Ticked years are the ones that will be generated.":
        "السنوات المعلّمة هي اللي هتتولد.",
    "Scan years": "اسأل عن السنوات",
    "Add": "ضيف",
    "Remove ticked": "امسح اللي متعلّم",
    "Newest first": "الأحدث الأول",
    "Retry": "إعادة المحاولة",
    "Searching for years ...": "بيدوّر على السنوات ...",
    "Could not read the years. Check the internet, then press Retry.":
        "معرفتش أقرا السنوات. اتأكد من الإنترنت وبعدين دوس «إعادة المحاولة».",
    "No years came back from the sites. Press Retry, or type a year and press Add.":
        "مفيش سنوات رجعت من المواقع. دوس «إعادة المحاولة»، أو اكتب السنة ودوس «ضيف».",
    "Could not read the years.": "معرفتش أقرا السنوات.",
    "Pick the year and the session here, then press Generate. The questions PDF "
    "and the mark scheme go to the output folder.":
        "اختار السنة والجلسة هنا، وبعدين دوس Generate. ملف الأسئلة وملف الإجابات "
        "بيروحوا لفولدر الإخراج.",
    "Year:": "السنة:",
    "Session:": "الجلسة:",
    "Pick a year first.": "اختار سنة الأول.",
    "Pick a session: May/June, October/November or February/March.":
        "اختار جلسة: مايو/يونيو، أكتوبر/نوفمبر، أو فبراير/مارس.",
    "Tick at least one paper code below.": "علّم على ورقة واحدة على الأقل تحت.",
    "Done: %s.": "تم التوليد: %s.",
    "Nothing was written - see the log on the Run tab.":
        "مفيش ملفات اتكتبت — شوف السجل في تاب التشغيل.",
    "No years came back from the sites.": "مفيش سنوات رجعت من المواقع.",
    "One row per year. Scan fills this from the sites;\n"
    "offline, type a year in the box above and press Add.\n"
    "Newest first puts the latest session on top.":
        "كل سنة في سطر. زرار المسح بيجيبها من المواقع؛\n"
        "ولو مفيش إنترنت اكتب السنة في الخانة فوق واضغط «ضيف».\n"
        "والأحدث الأول بيخلّي آخر سنة في القايمة.",
    "Sessions": "الجلسات",
    "May/June": "مايو/يونيو",
    "October/November": "أكتوبر/نوفمبر",
    "February/March": "فبراير/مارس",
    "Paper codes": "أكواد الأوراق",
    "Tick the components to cut. Check availability marks the ones "
    "this subject really has.":
        "علّم على الأجزاء اللي عايز تقصها. زرار التحقق بيعلّم اللي المادة دي فيها فعلاً.",
    "Check availability": "اتأكد من المتاح",
    "All": "الكل",
    "None": "امسح الكل",
    "Will be generated": "اللي هيتولد",
    "Nothing chosen yet: tick a year, a session and at least one paper code.":
        "لسه مفيش اختيار: علّم سنة وجلسة وكود ورقة واحد على الأقل.",
    "No year ticked yet: click a year in the list above (or type one and "
    "press Add).":
        "لسه مفيش سنة معلّمة: دوس على السنة في القايمة فوق، "
        "أو اكتبها في الخانة واضغط «ضيف».",
    "No session ticked yet: tick May/June, October/November or February/March.":
        "لسه مفيش جلسة معلّمة: علّم على مايو/يونيو أو أكتوبر/نوفمبر أو فبراير/مارس.",
    "No paper code ticked yet: tick at least one component.":
        "لسه مفيش كود ورقة معلّم: علّم على كود واحد على الأقل.",
    "The run stopped:\n%s\n\nThe full details are in the log under it.":
        "التشغيل وقف:\n%s\n\nالتفاصيل كلها في السجل اللي تحت.",
    "The language could not be switched. Everything you picked is still there; "
    "the details are in the log.":
        "اللغة ماقدرتش تتغيّر. كل اختياراتك زي ما هي، والتفاصيل في السجل.",
    "The pack script could not be opened:\n\n%s":
        "ملف السكربت ماقدرش يتفتح:\n\n%s",

    # options tab
    "Questions": "الأسئلة",
    "The same three choices the script's question menu offers: "
    "whole questions, the first few, or a list you type.":
        "نفس التلات اختيارات اللي قائمة السكربت بتعرضها: أسئلة كاملة، "
        "أو الأول شوية، أو قائمة بتكتبها بنفسك.",
    "Every question in each paper": "كل سؤال في كل ورقة",
    "First": "أول",
    "whole questions of each paper": "أسئلة كاملة من كل ورقة",
    "These": "دول",
    "e.g. 1-5, 7a, 9(b)  -  same as the script accepts":
        "مثال: 1-5, 7a, 9(b)  -  زي ما السكربت بيقبل",
    "Output": "المخرجات",
    "Folder": "الفولدر",
    "Browse": "اختار",
    "Open the folder when the pack is written": "افتح الفولدر لما الحزمة تتكتب",
    "Extras": "إضافات",
    "Write the mark scheme PDF as well": "اكتب ملف الإجابات (mark scheme) كمان",
    "Debug: log what the script detects in each paper":
        "تشخيص: سجّل اللي السكربت بيلاقيه في كل ورقة",
    "Paper folder": "فولدر الأوراق",
    "Downloaded papers are kept here and never fetched twice.":
        "الأوراق المنزّلة بتتخزن هنا وما بتتنزّلش تاني.",
    "Clear downloaded papers": "امسح الأوراق المنزّلة",

    # run tab
    "Generate": "التوليد",
    "One button. It reads every chosen paper, cuts the questions out, "
    "and writes the questions PDF and the mark scheme PDF.":
        "زرار واحد. بيقرا كل ورقة مختارة، ويقص الأسئلة، ويكتب ملف الأسئلة "
        "وملف الإجابات.",
    "Generate pack": "اعمل الحزمة",
    "Ready.": "جاهز.",
    "Log": "السجل",
    "Open output folder": "افتح فولدر النتائج",
    "Copy log": "انسخ السجل",
    "Clear log": "امسح السجل",
    "Log copied.": "اتنسخ السجل.",
    "Starting ...": "بيبدأ ...",
    "Done: %s": "خلص: %s",
    "Nothing written - see the log.": "مفيش حاجة اتكتبت - شوف السجل.",
    "Stopped with an error - see the log.": "وقف بخطأ - شوف السجل.",
    "%d years found.": "السنوات اللي اتلاقت: %d",
    "%d paper codes for %s %d.": "أكواد أوراق %s %d: %d",
    "Scanning years for %s ...": "بيسأل عن سنوات %s ...",
    "Checking papers for %s %s %d ...": "بيتحقق من أوراق %s %s %d ...",
    "Generating %d packs ...": "بيولّد %d حزمة ...",
    "Reading %s  (%d of %d)": "بيقرا %s  (%d من %d)",
    "Building the PDFs ...": "بيبني الملفات ...",

    "on": "مفعّل",
    "off": "مقفول",
    "every question": "كل الأسئلة",

    # dialogs
    "Type a four-digit year, e.g. 2021.": "اكتب سنة بأربع أرقام، مثال 2021.",
    "Tick a year first (or Add one).": "علّم على سنة الأول (أو ضيف واحدة).",
    "Tick a session first.": "علّم على جلسة الأول.",
    "Nothing to generate.\n\nTick at least one year on the Papers tab, one "
    "session, and one paper code.":
        "مفيش حاجة تتولد.\n\nعلّم سنة واحدة على الأقل في تاب الأوراق، وجلسة، وكود ورقة.",
    "%d papers will be downloaded and cut. That takes a while "
    "the first time.\n\nCarry on?":
        "هيتنزّل ويتقص %d ورقة. أول مرة بياخد وقت.\n\nنكمل؟",
    "Cannot use that output folder:\n%s": "مش قادر أستخدم فولدر الحفظ ده:\n%s",
    "Delete %d downloaded papers (%s)?\n\nThey will be downloaded "
    "again the next time they are needed.":
        "أمسح %d ورقة منزّلة (%s)؟\n\nهتتنزّل تاني لما نحتاجها.",
    "The paper folder is already empty.": "فولدر الأوراق فاضي أصلاً.",
    "Where should the PDFs go?": "فين الملفات تتكتب؟",
    "The pack script was not found.\n\nPut cambridge_question_pack.py (v6.9) in "
    "the same folder as this window:\n\n%s":
        "ملف السكربت مش موجود.\n\nحط cambridge_question_pack.py (v6.9) في نفس "
        "فولدر الواجهة:\n\n%s",
    "%s\n\nInstall it once with:\n\n    python -m pip "
    "install pymupdf":
        "%s\n\nسطّبها مرة واحدة بالأمر ده:\n\n    python -m pip install pymupdf",
}


def tr(text):
    """The wording for the language on screen right now."""
    if RTL and isinstance(text, str):
        return AR.get(text, text)
    return text


# ---------------------------------------------------------------- arabic text
# Tk draws one character after another: it does not join Arabic letters and it
# does not re-order a line for a right-to-left reader. Both are done here, so
# every string that reaches a widget is already in the shape it must appear in.
_MIRROR = {"(": ")", ")": "(", "[": "]", "]": "[", "{": "}", "}": "{",
           "<": ">", ">": "<", "\u00ab": "\u00bb", "\u00bb": "\u00ab"}
_RTL_RANGES = ((0x0600, 0x06FF), (0x0750, 0x077F), (0x08A0, 0x08FF),
               (0xFB50, 0xFDFF), (0xFE70, 0xFEFF))
_LAM_ALEF = {"\u0622": ("\ufef5", "\ufef6"), "\u0623": ("\ufef7", "\ufef8"),
             "\u0625": ("\ufef9", "\ufefa"), "\u0627": ("\ufefb", "\ufefc")}


def _build_forms():
    """Every Arabic letter mapped to its isolated, final, initial and medial form."""
    import unicodedata
    table = {}
    for code in range(0xFE70, 0xFEFD):
        char = chr(code)
        parts = unicodedata.decomposition(char)
        if not parts or not parts.startswith("<"):
            continue
        tag, _, base = parts.partition("> ")
        try:
            letter = chr(int(base.strip(), 16))
        except ValueError:
            continue
        table.setdefault(letter, {})[tag.strip("<>")] = char
    return table


_FORMS = _build_forms()


def _shape(text):
    out = []
    index = 0
    total = len(text)
    while index < total:
        char = text[index]
        nxt = text[index + 1] if index + 1 < total else ""
        prev_joins = index > 0 and "initial" in _FORMS.get(text[index - 1], {})
        if char == "\u0644" and nxt in _LAM_ALEF:          # lam + alef is one glyph
            alone, joined = _LAM_ALEF[nxt]
            out.append(joined if prev_joins else alone)
            index += 2
            continue
        forms = _FORMS.get(char)
        if not forms:
            out.append(char)
            index += 1
            continue
        next_joins = ("initial" in forms) and ("final" in _FORMS.get(nxt, {}))
        if prev_joins and next_joins and "medial" in forms:
            out.append(forms["medial"])
        elif prev_joins and "final" in forms:
            out.append(forms["final"])
        elif next_joins and "initial" in forms:
            out.append(forms["initial"])
        else:
            out.append(forms["isolated"])
        index += 1
    return "".join(out)


def _kind(char):
    if any(low <= ord(char) <= high for low, high in _RTL_RANGES):
        return "R"
    if char.isalnum():
        return "L"
    return "N"


_MARKS = ((0x064B, 0x0652), (0x0653, 0x0655), (0x0670, 0x0670), (0x06D6, 0x06ED))


def _is_mark(char):
    """A vowel sign belongs to the letter before it and must travel with it."""
    code = ord(char)
    return any(low <= code <= high for low, high in _MARKS)


def _reverse_rtl(chars):
    groups = []
    for char in chars:
        if groups and _is_mark(char):
            groups[-1].append(char)
        else:
            groups.append([char])
    out = []
    for group in reversed(groups):
        out.extend(_MIRROR.get(c, c) for c in group)
    return "".join(out)


def _bidi(text):
    kinds = [_kind(char) for char in text]
    resolved = []
    for index, kind in enumerate(kinds):
        if kind != "N":
            resolved.append(kind)
            continue
        following = text[index + 1] if index + 1 < len(text) else ""
        if following.isalpha():
            resolved.append(kinds[index + 1])
        elif resolved:
            resolved.append(resolved[-1])
        else:
            resolved.append("R")
    runs = []
    for kind, char in zip(resolved, text):
        if runs and runs[-1][0] == kind:
            runs[-1][1].append(char)
        else:
            runs.append([kind, [char]])
    out = []
    for kind, chars in reversed(runs):
        if kind == "R":
            out.append(_reverse_rtl(chars))
        else:
            out.append("".join(chars))
    return "".join(out)


def _has_arabic(text):
    return any(any(low <= ord(char) <= high for low, high in _RTL_RANGES)
               for char in text)


# Some Tk builds (Windows with Uniscribe, macOS, Tk 9 with harfbuzz) already
# join Arabic letters and lay the line out right to left by themselves. There the
# text must be handed over exactly as it is written. Older builds draw one glyph
# after another, and there this file has to do the joining and the ordering.
NATIVE_RTL = False


def detect_native_rtl(family):
    """True when this Tk shapes Arabic on its own.

    lam + alef is the test: a shaping engine draws it as one joined glyph, which
    is much narrower than the two letters drawn apart.
    """
    try:
        font = tkfont.Font(family=family, size=10)
        joined = font.measure("\u0644\u0627")
        apart = font.measure("\u0644") + font.measure("\u0627")
        return apart > 0 and joined < apart * 0.9
    except Exception:
        return False


def vis(text):
    """The one place Arabic is turned into the form Tk can draw.

    Every Arabic string on screen goes through here exactly once: either through
    T() for a dictionary word, or directly for text that is built by hand. Text
    that is already shaped is returned untouched, so a string that happens to
    pass through twice can never come out reversed. Latin-only strings are left
    alone, so file names, codes and numbers are never re-ordered.
    """
    if not text:
        return text
    if NATIVE_RTL:
        return text                      # Tk does the joining and ordering here
    if any(0xFB50 <= ord(char) <= 0xFEFF for char in str(text)):
        return text                      # already shaped: never do it twice
    if not _has_arabic(str(text)):
        return text
    return "\n".join(_bidi(_shape(line)) for line in str(text).split("\n"))


def count_ar(number, one, two, few, many):
    """Arabic counts: one, two, then 3-10 with the plural, 11+ with the singular."""
    if number == 1:
        return one
    if number == 2:
        return two
    if 3 <= number <= 10:
        return "%d %s" % (number, few)
    return "%d %s" % (number, many)


def T(text, *args):
    """The words for this language, laid out for the screen."""
    words = tr(text)
    if args:
        words = words % args
    return vis(words)



def side_start():
    """Where a row begins: left in English, right in Arabic."""
    return "right" if RTL else "left"


def side_end():
    return "left" if RTL else "right"


def text_anchor():
    return "e" if RTL else "w"


def text_justify():
    return "right" if RTL else "left"


def gap(first, second=0):
    """padx in reading order: the gap before the next widget, then the other one."""
    return (second, first) if RTL else (first, second)


def set_language_globals(code):
    global RTL
    RTL = (code == "ar")


def settings_path():
    """The little file that remembers the language, next to the script."""
    return HERE / SETTINGS_NAME


def read_settings():
    try:
        data = json.loads(settings_path().read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def load_language():
    code = read_settings().get("language")
    return code if code in ("en", "ar") else "en"


def save_language(code):
    data = read_settings()
    data["language"] = code
    try:
        settings_path().write_text(json.dumps(data, ensure_ascii=False, indent=2),
                                   encoding="utf-8")
        return True
    except OSError:
        return False

# ---------------------------------------------------------------- colours
BG        = "#F4F6F9"     # page background
PANEL     = "#FFFFFF"     # cards
INK       = "#1B2430"     # body text
MUTED     = "#66717E"     # secondary text
ACCENT    = "#0F6CBD"     # the one accent colour (WinUtil blue)
ACCENT_DK = "#0B5591"
LINE      = "#E3E7ED"     # hairlines and card borders
HEADER    = "#1B2430"     # sidebar
SIDEBAR   = "#1B2430"
SIDE_HOVER = "#27323F"
SIDE_TEXT = "#B7C2CE"
SIDE_LINE = "#2B3644"
TAB_IDLE  = "#E9EDF2"
TAB_HOVER = "#DDE3EA"
OK        = "#0F7B0F"
WARN      = "#8A5A00"
ERR       = "#B3261E"
GO        = "#0F7B2E"
GO_DK     = "#0B5C22"


def pick_font(root, wanted, fallback):
    """The first of these font families the machine actually has."""
    try:
        families = set(tkfont.families(root))
    except Exception:
        return (fallback, 9)
    for name in wanted:
        if name in families:
            return (name, 9)
    return (fallback, 9)


# ---------------------------------------------------------------- engine
def engine_version(path):
    """The VERSION line of an engine file, as a tuple for comparing."""
    try:
        text = path.read_text(encoding="utf-8", errors="ignore")
    except OSError:
        return None
    if "def build(" not in text:
        return None
    match = re.search(r'^VERSION\s*=\s*"([0-9][^"]*)"', text, re.MULTILINE)
    if not match:
        return (0,)
    parts = []
    for piece in re.split(r"[.\-]", match.group(1)):
        digits = re.match(r"\d+", piece)
        parts.append(int(digits.group()) if digits else 0)
    return tuple(parts)


def find_engine():
    """(path, version) of the newest pack engine beside this file."""
    candidates = []
    given = os.environ.get("CAMBRIDGE_PACK_ENGINE")
    if given:
        candidates.append(Path(given).expanduser())
    for folder in (HERE, HERE.parent):
        try:
            candidates.extend(sorted(folder.glob("cambridge_question_pack*.py")))
        except OSError:
            pass
    best = None
    for path in candidates:
        if path.name == Path(__file__).name or not path.is_file():
            continue
        version = engine_version(path)
        if version is None:
            continue
        if best is None or version > best[1]:
            best = (path, version)
    return best


def load_engine(path):
    """Import the engine file as a module (it runs its own top-level checks)."""
    spec = importlib.util.spec_from_file_location("cambridge_pack_engine", str(path))
    module = importlib.util.module_from_spec(spec)
    sys.modules["cambridge_pack_engine"] = module
    spec.loader.exec_module(module)
    return module


class QueueWriter:
    """Stands in for sys.stdout so the engine's prints land in the log."""

    def __init__(self, sink):
        self.sink = sink

    def write(self, text):
        if text:
            self.sink(text)

    def flush(self):
        pass

    def isatty(self):
        return False

    def fileno(self):
        raise OSError("no fileno on the GUI log")



# ---------------------------------------------------------------- progress
class ProgressBar(tk.Canvas):
    """A flat WinUtil-style bar: a fill while working, a sliding block while waiting."""

    def __init__(self, parent, height=8, **kw):
        super().__init__(parent, height=height, bg=PANEL, bd=0,
                         highlightthickness=0, **kw)
        self._value = 0.0
        self._busy = False
        self._tick = 0
        self.bind("<Configure>", lambda event: self._draw())

    def set(self, fraction):
        self._busy = False
        self._value = max(0.0, min(1.0, float(fraction)))
        self._draw()

    @property
    def value(self):
        return self._value

    def start(self):
        if not self._busy:
            self._busy = True
            self._tick = 0
            self._animate()

    def stop(self):
        self._busy = False
        self._draw()

    def _animate(self):
        if not self._busy:
            return
        self._tick = (self._tick + 1) % 24
        self._draw()
        self.after(55, self._animate)

    def _draw(self):
        self.delete("all")
        width = self.winfo_width()
        height = self.winfo_height()
        if width < 8 or height < 4:
            return
        radius = height / 2.0
        rounded_rect(self, 0, 0, width, height, radius, "#E3E7ED")
        if self._busy:
            block = max(70, width // 5)
            left = int((width + block) * (self._tick / 24.0)) - block
            left = max(0, min(width - block, left))
            rounded_rect(self, left, 0, left + block, height, radius, ACCENT)
        elif self._value > 0.0:
            right = max(height, int(width * self._value))
            rounded_rect(self, 0, 0, right, height, radius, ACCENT)



# ---------------------------------------------------------------- shapes
def rounded_points(x1, y1, x2, y2, radius, steps=7):
    """Points around a rounded rectangle, sampled so the corners are true arcs."""
    import math
    radius = max(0.0, min(radius, (x2 - x1) / 2.0, (y2 - y1) / 2.0))
    corners = ((x2 - radius, y1 + radius, -90, 0),
               (x2 - radius, y2 - radius, 0, 90),
               (x1 + radius, y2 - radius, 90, 180),
               (x1 + radius, y1 + radius, 180, 270))
    points = []
    for cx, cy, start, end in corners:
        for index in range(steps + 1):
            angle = math.radians(start + (end - start) * index / float(steps))
            points.extend((cx + radius * math.cos(angle),
                           cy + radius * math.sin(angle)))
    return points


def rounded_rect(canvas, x1, y1, x2, y2, radius, fill, outline="", width=1, tags=""):
    return canvas.create_polygon(rounded_points(x1, y1, x2, y2, radius),
                                 fill=fill, outline=outline, width=width,
                                 joinstyle="round", tags=tags)


# ---------------------------------------------------------------- icons
def draw_icon(canvas, kind, colour, size=20, width=1.6):
    """Line icons drawn straight onto a Canvas - no image files, no libraries."""
    canvas.delete("all")
    pad = 2.5
    far = size - pad
    mid = size / 2.0
    line = dict(fill=colour, width=width, capstyle="round", joinstyle="round")

    if kind == "book":
        # an open book: two pages, a spine, a couple of lines of text
        canvas.create_line(pad, size * 0.30, mid - 1, size * 0.20, **line)
        canvas.create_line(mid + 1, size * 0.20, far, size * 0.30, **line)
        canvas.create_line(pad, size * 0.30, pad, far, **line)
        canvas.create_line(far, size * 0.30, far, far, **line)
        canvas.create_line(mid - 1, size * 0.20, mid - 1, far - 1, **line)
        canvas.create_line(mid + 1, size * 0.20, mid + 1, far - 1, **line)
        canvas.create_line(pad, far, mid - 1, far - 2, **line)
        canvas.create_line(far, far, mid + 1, far - 2, **line)
    elif kind == "pages":
        # one sheet with a folded corner and two rules
        canvas.create_line(pad + 1, pad, size * 0.62, pad, **line)
        canvas.create_line(size * 0.62, pad, far, size * 0.34, **line)
        canvas.create_line(far, size * 0.34, far, far, **line)
        canvas.create_line(far, far, pad + 1, far, **line)
        canvas.create_line(pad + 1, far, pad + 1, pad, **line)
        canvas.create_line(size * 0.62, pad, size * 0.62, size * 0.34, **line)
        canvas.create_line(size * 0.62, size * 0.34, far, size * 0.34, **line)
        canvas.create_line(size * 0.30, size * 0.58, size * 0.72, size * 0.58, **line)
        canvas.create_line(size * 0.30, size * 0.76, size * 0.62, size * 0.76, **line)
    elif kind == "sliders":
        # three sliders with a knob each
        for y, x in ((size * 0.24, size * 0.38), (mid, size * 0.68), (size * 0.76, size * 0.32)):
            canvas.create_line(pad, y, far, y, **line)
            canvas.create_oval(x - 2.2, y - 2.2, x + 2.2, y + 2.2, outline=colour, width=width)
    elif kind == "play":
        canvas.create_polygon(size * 0.34, size * 0.22, far, mid,
                              size * 0.34, size * 0.78, fill="", outline=colour,
                              width=width, joinstyle="round")
    elif kind == "check":
        canvas.create_line(size * 0.22, mid, size * 0.42, size * 0.72, **line)
        canvas.create_line(size * 0.42, size * 0.72, size * 0.80, size * 0.28, **line)


# ---------------------------------------------------------------- widgets
class Card(tk.Canvas):
    """A white panel with rounded corners and a hairline border."""

    def __init__(self, parent, page_bg=BG, radius=12, pad=14, auto_height=True):
        super().__init__(parent, bg=page_bg, highlightthickness=0, bd=0)
        self.radius = radius
        self.pad = pad
        self.auto_height = auto_height
        self.inner = tk.Frame(self, bg=PANEL)
        self._window = self.create_window(pad, pad, window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", self._fit)
        self.bind("<Configure>", lambda event: self._paint())

    def _fit(self, _event=None):
        width = max(60, self.winfo_width() - 2 * self.pad)
        self.itemconfigure(self._window, width=width)
        if self.auto_height:
            wanted = self.inner.winfo_reqheight() + 2 * self.pad
            if self.winfo_reqheight() != wanted:
                self.configure(height=wanted)
        else:
            self.itemconfigure(self._window,
                               height=max(10, self.winfo_height() - 2 * self.pad))
        self._paint()

    def _paint(self):
        self.delete("shape")
        width = self.winfo_width()
        height = self.winfo_height()
        if width < 8 or height < 8:
            return
        rounded_rect(self, 0.5, 0.5, width - 0.5, height - 0.5, self.radius,
                     PANEL, LINE, 1, tags="shape")
        self.tag_lower("shape")


class PillButton(tk.Canvas):
    """A flat rounded button that reacts to the mouse."""

    KINDS = {"primary": (ACCENT, ACCENT_DK, "#FFFFFF"),
             "go": (GO, GO_DK, "#FFFFFF"),
             "ghost": ("#EDF0F4", "#DFE5EC", INK),
             "quiet": ("#FFFFFF", "#F1F4F7", INK)}

    def __init__(self, parent, text, command=None, kind="ghost", height=30,
                 pad_x=14, font=None, radius=7, min_width=0, translate=True):
        self.fill, self.hover, self.fore = self.KINDS.get(kind, self.KINDS["ghost"])
        self.text = T(text) if translate else vis(text)
        self.command = command
        self.radius = radius
        self._font = font or ("TkDefaultFont", 9)
        self._enabled = True
        measured = tkfont.Font(font=self._font).measure(self.text) + 2 * pad_x
        super().__init__(parent, width=max(min_width, measured), height=height,
                         bg=parent["bg"], highlightthickness=0, bd=0, cursor="hand2")
        self.bind("<Configure>", lambda event: self._paint(False))
        self.bind("<Enter>", lambda event: self._paint(self._enabled))
        self.bind("<Leave>", lambda event: self._paint(False))
        self.bind("<Button-1>", self._click)

    def set_state(self, enabled):
        self._enabled = bool(enabled)
        self.configure(cursor="hand2" if enabled else "arrow")
        self._paint(False)

    def invoke(self):
        """Fire the button the way a click would."""
        self._click()

    def _click(self, _event=None):
        if self._enabled and self.command:
            self.command()

    def _paint(self, hover):
        self.delete("all")
        width = max(self.winfo_width(), self.winfo_reqwidth())
        height = max(self.winfo_height(), self.winfo_reqheight())
        if not self._enabled:
            fill = "#EDF0F4"
            fore = "#A7B0BA"
        else:
            fill = self.hover if hover else self.fill
            fore = self.fore
        rounded_rect(self, 0.5, 0.5, width - 0.5, height - 0.5, self.radius, fill)
        self.create_text(width / 2.0, height / 2.0, text=self.text, fill=fore,
                         font=self._font)


class NavItem(tk.Frame):
    """One entry in the left sidebar: an icon, a label, a hover and an active state."""

    def __init__(self, parent, label, icon, family, command):
        super().__init__(parent, bg=SIDEBAR, cursor="hand2", height=40)
        self.pack_propagate(False)
        self.family = family
        self.icon_name = icon
        self.active = False
        self.command = command
        self.mark = tk.Frame(self, bg=SIDEBAR, width=3)
        self.mark.pack(side=side_start(), fill="y")
        self.icon = tk.Canvas(self, width=20, height=20, bg=SIDEBAR, highlightthickness=0)
        self.icon.pack(side=side_start(), padx=gap(12, 10))
        self.label = tk.Label(self, text=T(label), bg=SIDEBAR, fg=SIDE_TEXT,
                              anchor=text_anchor(), font=(family, 10))
        self.label.pack(side=side_start(), fill="both", expand=True)
        for widget in (self, self.icon, self.label, self.mark):
            widget.bind("<Button-1>", lambda event: self.command())
            widget.bind("<Enter>", self._enter)
            widget.bind("<Leave>", self._leave)
        self._paint()

    def _paint(self, bg=None, fore=None):
        bg = bg or (ACCENT if self.active else SIDEBAR)
        fore = fore or ("#FFFFFF" if self.active else SIDE_TEXT)
        self.configure(bg=bg)
        self.icon.configure(bg=bg)
        self.label.configure(bg=bg, fg=fore,
                             font=(self.family, 10, "bold" if self.active else "normal"))
        self.mark.configure(bg=("#FFFFFF" if self.active else bg))
        self.icon.delete("all")
        draw_icon(self.icon, self.icon_name, fore, 20)

    def _enter(self, _event=None):
        if not self.active:
            self._paint(SIDE_HOVER, "#FFFFFF")

    def _leave(self, _event=None):
        if not self.active:
            self._paint()

    def set_active(self, active):
        self.active = bool(active)
        self._paint()


class CheckRow(tk.Frame):
    """A modern check box: a rounded box that fills with the accent colour and a tick."""

    def __init__(self, parent, text, variable, family, command=None, box_bg=PANEL,
                 translate=True):
        super().__init__(parent, bg=box_bg, cursor="hand2")
        self.variable = variable
        self.command = command
        self.box_bg = box_bg
        self.box = tk.Canvas(self, width=18, height=18, bg=box_bg, highlightthickness=0)
        self.box.pack(side=side_start())
        self.label = tk.Label(self, text=T(text) if translate else text, bg=box_bg,
                              fg=INK, anchor=text_anchor(), font=(family, 9))
        self.label.pack(side=side_start(), padx=gap(8, 0))
        for widget in (self, self.box, self.label):
            widget.bind("<Button-1>", self._toggle)
            widget.bind("<Enter>", lambda e: self.box.configure(bg=box_bg))
        self.variable.trace_add("write", lambda *args: self._paint())
        self._paint()

    def _toggle(self, _event=None):
        self.variable.set(not bool(self.variable.get()))
        if self.command:
            self.command()

    def _paint(self):
        on = bool(self.variable.get())
        self.box.delete("all")
        fill = ACCENT if on else "#FFFFFF"
        outline = ACCENT if on else "#C3CBD5"
        rounded_rect(self.box, 1, 1, 17, 17, 4, fill, outline, 1.2)
        if on:
            self.box.create_line(5, 9, 8, 12.5, 13, 5.5, fill="#FFFFFF", width=2,
                                 capstyle="round", joinstyle="round")


class RadioRow(tk.Frame):
    """A modern radio button: a ring that fills with a dot when chosen."""

    def __init__(self, parent, text, variable, value, family, command=None, box_bg=PANEL):
        super().__init__(parent, bg=box_bg, cursor="hand2")
        self.variable = variable
        self.value = value
        self.command = command
        self.box_bg = box_bg
        self.box = tk.Canvas(self, width=18, height=18, bg=box_bg, highlightthickness=0)
        self.box.pack(side=side_start())
        self.label = tk.Label(self, text=T(text), bg=box_bg, fg=INK, anchor=text_anchor(),
                              font=(family, 9))
        self.label.pack(side=side_start(), padx=gap(8, 0))
        for widget in (self, self.box, self.label):
            widget.bind("<Button-1>", self._choose)
        self.variable.trace_add("write", lambda *args: self._paint())
        self._paint()

    def _choose(self, _event=None):
        self.variable.set(self.value)
        if self.command:
            self.command()

    def _paint(self):
        on = self.variable.get() == self.value
        self.box.delete("all")
        self.box.create_oval(2, 2, 16, 16, outline=ACCENT if on else "#C3CBD5", width=1.6)
        if on:
            self.box.create_oval(6, 6, 12, 12, outline="", fill=ACCENT)


# ---------------------------------------------------------------- window
class App(tk.Tk):
    def __init__(self, engine, engine_path):
        super().__init__()
        self.engine = engine
        self.engine_path = engine_path
        self.cache = engine.default_cache_dir()
        self.avail = engine.Availability(self.cache, say=self._say)
        self.events = queue.Queue()
        self.busy = False
        self.scanning = False        # a year scan is running in the background
        self.scan_token = 0          # only the newest scan's answer is used
        self._years_note = None      # the line under the year list, redrawn on a flip
        self._papers_done_state = None   # the last "done" line on the Papers tab
        self.last_output = None
        self.current_tab = "subject"
        self.lang = load_language()
        set_language_globals(self.lang)

        remembered = self.avail.last() or {}
        subject = remembered.get("subject")
        if subject not in engine.SUBJECTS:
            subject = "0625" if "0625" in engine.SUBJECTS else sorted(engine.SUBJECTS)[0]
        self.subject = tk.StringVar(value=subject)
        self.sessions = {code: tk.BooleanVar(value=(code == "M/J"))
                         for code in ("M/J", "O/N", "F/M")}
        self.papers = {code: tk.BooleanVar(value=(code == "11"))
                       for code in engine.CANDIDATE_PAPERS}
        self.years_all = []          # every year in the list, in display order
        self.year_ticked = set()     # the ones with a tick, the ones that get built
        self.q_mode = tk.StringVar(value="all")
        self.q_count = tk.IntVar(value=5)
        self.q_text = tk.StringVar(value="1-5")
        self.include_ms = tk.BooleanVar(value=True)
        self.debug = tk.BooleanVar(value=False)
        self.open_when_done = tk.BooleanVar(value=True)
        self.outdir = tk.StringVar(value=str(HERE))

        self.title("%s  -  v%s" % (APP_TITLE, APP_VERSION))
        self.geometry("1020x700")
        self.minsize(1020, 700)
        self.resizable(False, False)
        self.configure(bg=BG)
        self.base_font = pick_font(self, ("Segoe UI", "DejaVu Sans", "Helvetica"),
                                   "TkDefaultFont")
        self.mono_font = pick_font(self, ("Consolas", "Cascadia Mono", "DejaVu Sans Mono",
                                          "Courier New"), "TkFixedFont")
        global NATIVE_RTL
        NATIVE_RTL = detect_native_rtl(self.base_font[0])

        self._chrome()
        self._tab_subject()
        self._tab_papers()
        self._tab_options()
        self._tab_run()
        self.show_tab(self.current_tab)
        self._restore_last()
        self.refresh_status()
        self.after(120, self._drain)

    # ------------------------------------------------------------ chrome
    PAGES = {
        "subject": ("Subject", "Choose the subject the pack is built from"),
        "papers": ("Papers", "Tick the years, the sessions and the paper codes"),
        "options": ("Options", "How many questions, and where the PDFs go"),
        "run": ("Run", "One button builds the pack"),
    }

    def _chrome(self):
        side = tk.Frame(self, bg=SIDEBAR, width=184)
        side.pack(side=side_start(), fill="y")
        side.pack_propagate(False)

        brand = tk.Frame(side, bg=SIDEBAR, height=80)
        brand.pack(fill="x")
        brand.pack_propagate(False)
        logo = tk.Canvas(brand, width=24, height=24, bg=SIDEBAR, highlightthickness=0)
        if RTL:
            logo.place(x=184 - 16, y=22, anchor="ne")
        else:
            logo.place(x=16, y=22)
        draw_icon(logo, "book", "#FFFFFF", 24, 1.7)
        for text, colour, size, weight, top, left in (
                ("PastPack", "#FFFFFF", 11, "bold", 16, 50),
                (T("Cambridge past papers"), SIDE_TEXT, 8, "normal", 48, 16)):
            label = tk.Label(brand, text=text, bg=SIDEBAR, fg=colour,
                             font=(self.base_font[0], size, weight))
            if RTL:
                label.place(x=184 - left, y=top, anchor="ne")
            else:
                label.place(x=left, y=top)

        tk.Frame(side, bg=SIDE_LINE, height=1).pack(fill="x", padx=14, pady=(0, 10))

        self.nav = {}
        for key, label, icon in (("subject", "Subject", "book"),
                                 ("papers", "Papers", "pages"),
                                 ("options", "Options", "sliders"),
                                 ("run", "Run", "play")):
            item = NavItem(side, label, icon, self.base_font[0],
                           command=lambda k=key: self.show_tab(k))
            item.pack(fill="x", pady=2)
            self.nav[key] = item

        tk.Label(side, text="engine v%s" % getattr(self.engine, "VERSION", "?"),
                 bg=SIDEBAR, fg="#6C7887", anchor=text_anchor(),
                 font=(self.base_font[0], 8)).pack(side="bottom", fill="x", padx=16, pady=12)

        right = tk.Frame(self, bg=BG)
        right.pack(side=side_start(), fill="both", expand=True)

        head = tk.Frame(right, bg=PANEL, height=68)
        head.pack(side="top", fill="x")
        head.pack_propagate(False)
        box = tk.Frame(head, bg=PANEL)
        if RTL:
            box.place(relx=1.0, x=-22, y=14, anchor="ne")
        else:
            box.place(x=22, y=14)
        self.page_title = tk.Label(box, text="", bg=PANEL, fg=INK, anchor=text_anchor(),
                                   font=(self.base_font[0], 14, "bold"))
        self.page_title.pack(anchor=text_anchor())
        self.page_sub = tk.Label(box, text="", bg=PANEL, fg=MUTED, anchor=text_anchor(),
                                 font=(self.base_font[0], 9))
        self.page_sub.pack(anchor=text_anchor(), pady=(2, 0))

        corner = tk.Frame(head, bg=PANEL)
        if RTL:
            corner.place(x=22, y=18, anchor="nw")
        else:
            corner.place(relx=1.0, x=-22, y=18, anchor="ne")
        tk.Label(corner, text="v%s" % APP_VERSION, bg=PANEL,
                 fg=MUTED, font=(self.base_font[0], 9)).pack(side=side_end())
        self.language_button = PillButton(
            corner, "English" if RTL else "عربي", self.toggle_language,
            kind="quiet", height=26, pad_x=10, translate=False,
            font=(self.base_font[0], 9))
        self.language_button.pack(side=side_start(), padx=gap(10, 0))
        tk.Frame(right, bg=LINE, height=1).pack(side="top", fill="x")

        foot = tk.Frame(right, bg=PANEL, height=34,
                        highlightbackground=LINE, highlightthickness=1)
        foot.pack(side="bottom", fill="x")
        foot.pack_propagate(False)
        self.status_right = tk.Label(foot, text="", bg=PANEL, fg=MUTED,
                                     font=(self.base_font[0], 8), anchor="e")
        self.status_right.pack(side=side_end(), padx=14)
        self.status_left = tk.Label(foot, text="", bg=PANEL, fg=INK,
                                    font=(self.base_font[0], 8), anchor=text_anchor())
        self.status_left.pack(side=side_start(), padx=14)

        holder = tk.Frame(right, bg=BG)
        holder.pack(side="top", fill="both", expand=True)
        self.view = tk.Canvas(holder, bg=BG, highlightthickness=0, bd=0)
        self.view.pack(side=side_start(), fill="both", expand=True)
        self.vbar = ttk.Scrollbar(holder, orient="vertical", command=self.view.yview)
        self.view.configure(yscrollcommand=self._on_scroll)
        self.body = tk.Frame(self.view, bg=BG)
        self._body_window = self.view.create_window((18, 14), window=self.body,
                                                    anchor="nw")
        self.body.bind("<Configure>", self._body_changed)
        self.view.bind("<Configure>", self._view_resized)
        self.view.bind("<Enter>", lambda event: self._wheel(True))
        self.view.bind("<Leave>", lambda event: self._wheel(False))
        self.pages = {}

    def _body_changed(self, _event=None):
        self.view.configure(scrollregion=self.view.bbox("all"))

    def _view_resized(self, event):
        self.view.itemconfigure(self._body_window, width=max(200, event.width - 36))
        self._body_changed()

    def _on_scroll(self, first, last):
        if float(last) - float(first) >= 0.999:
            self.vbar.pack_forget()
        else:
            self.vbar.pack(side=side_end(), fill="y")
        self.view.yview_moveto(first)

    def _wheel(self, inside):
        for sequence in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            if inside:
                self.bind_all(sequence, self._scroll_wheel)
            else:
                self.unbind_all(sequence)

    def _scroll_wheel(self, event):
        if isinstance(event.widget, (tk.Listbox, tk.Text)):
            return                      # those scroll themselves
        if getattr(event, "num", None) == 4:
            step = -1
        elif getattr(event, "num", None) == 5:
            step = 1
        else:
            step = -1 if event.delta > 0 else 1
        self.view.yview_scroll(step, "units")

    def page(self, key):
        frame = tk.Frame(self.body, bg=BG)
        self.pages[key] = frame
        return frame

    def show_tab(self, key):
        self.current_tab = key
        for name, item in self.nav.items():
            item.set_active(name == key)
        title, sub = self.PAGES.get(key, ("", ""))
        self.page_title.configure(text=T(title))
        self.page_sub.configure(text=T(sub))
        for name, frame in self.pages.items():
            if name == key:
                frame.pack(fill="both", expand=True)
            else:
                frame.pack_forget()
        self.view.yview_moveto(0)
        self.after_idle(self._body_changed)

    # ------------------------------------------------------------ helpers
    def card(self, parent, title, subtitle=None, expand=False):
        """A rounded white panel with a heading, the way WinUtil groups its settings."""
        card = Card(parent, page_bg=BG, auto_height=not expand)
        card.pack(fill="both" if expand else "x", expand=expand, pady=(0, 10))
        inner = card.inner
        tk.Label(inner, text=T(title), bg=PANEL, fg=INK, anchor=text_anchor(),
                 font=(self.base_font[0], 10, "bold")).pack(fill="x")
        if subtitle:
            tk.Label(inner, text=T(subtitle), bg=PANEL, fg=MUTED, anchor=text_anchor(),
                     justify=text_justify(), wraplength=700,
                     font=(self.base_font[0], 9)).pack(fill="x", pady=(3, 9))
        else:
            tk.Frame(inner, bg=PANEL, height=8).pack(fill="x")
        return inner

    # ------------------------------------------------------------ language
    def toggle_language(self):
        """Swap the whole window between English and Arabic, keeping every choice."""
        self.apply_language("en" if self.lang == "ar" else "ar")

    def apply_language(self, code):
        if code == self.lang:
            return
        try:
            state = self.capture_state()
        except Exception:
            self.append_log(traceback.format_exc(), "err")
            state = None
        self.lang = code
        set_language_globals(code)
        save_language(code)
        try:
            for child in self.winfo_children():
                child.destroy()
            self.pages = {}
            self.nav = {}
            self._chrome()
            self._tab_subject()
            self._tab_papers()
            self._tab_options()
            self._tab_run()
            if state:
                self.restore_state(state)
            else:
                self.show_tab("subject")
            self.set_busy(self.busy)
            self.refresh_status()
        except Exception:
            self.append_log(traceback.format_exc(), "err")
            self.show_status("Language switch failed - see the log.", (), ERR)
            messagebox.showerror(
                APP_TITLE,
                vis(tr("The language could not be switched. Everything you picked "
                       "is still there; the details are in the log.")),
                parent=self)

    def show_status(self, key, args=(), fg=None):
        """The line next to the Generate button, kept as a key so it can be redrawn."""
        self._status = (key, tuple(args), fg)
        self.run_status.configure(text=T(key, *args),
                                  fg=fg or MUTED)

    def capture_state(self):
        """Everything the window holds that a redraw would otherwise lose."""
        tags = {}
        for name in ("ok", "warn", "err"):
            tags[name] = [str(index) for index in self.log_text.tag_ranges(name)]
        return {
            "tab": self.current_tab,
            "years": list(self.years_all),
            "year_sel": sorted(self.year_ticked),
            "log": self.log_text.get("1.0", "end-1c"),
            "log_tags": tags,
            "progress": self.progress.value,
            "scroll": self.view.yview()[0],
        }

    def restore_state(self, state):
        self.years_all = list(state["years"])
        self.year_ticked = set(state["year_sel"])
        self.draw_years()
        if self.subject.get() in self.subject_codes:
            index = self.subject_codes.index(self.subject.get())
            self.subject_list.selection_clear(0, "end")
            self.subject_list.selection_set(index)
            self.subject_list.see(index)
        self._refresh_subject()
        self.log_text.configure(state="normal")
        self.log_text.insert("1.0", state["log"])
        for name, flat in (state.get("log_tags") or {}).items():
            for start, end in zip(flat[0::2], flat[1::2]):
                self.log_text.tag_add(name, start, end)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")
        key, args, fg = getattr(self, "_status", ("Ready.", (), MUTED))
        self.run_status.configure(text=T(key, *args),
                                  fg=fg or MUTED)
        if state["progress"]:
            self.progress.set(state["progress"])
        self.show_tab(state["tab"])
        self.after_idle(lambda: self.view.yview_moveto(state["scroll"]))

    def _say(self, text):
        """The engine's availability messages go to the log."""
        self.events.put(("log", text + "\n"))

    def log(self, text, tag=None):
        self.events.put(("log", text if text.endswith("\n") else text + "\n", tag))

    def set_busy(self, busy):
        self.busy = busy
        for widget in (self.gen_button, self.papers_gen_button, self.scan_button,
                       self.show_button):
            if hasattr(widget, "set_state"):
                widget.set_state(not busy)
            else:
                widget.configure(state="disabled" if busy else "normal")

    def _restore_last(self):
        """Years and the last paper he used, straight from the index (no network)."""
        remembered = self.avail.last() or {}
        try:
            years = [int(y) for y in
                     self.avail.entry(self.subject.get()).get("years", {})]
        except Exception:
            years = []
        if years:
            self.set_years(years)
        if remembered.get("session") in self.sessions:
            for code, var in self.sessions.items():
                var.set(code == remembered["session"])
        if remembered.get("paper") in self.papers:
            for code, var in self.papers.items():
                var.set(code == remembered["paper"])

    # ------------------------------------------------------------ subject
    def _tab_subject(self):
        page = self.page("subject")
        card = self.card(page, "Subject",
                         "Pick the subject first. Everything on the Papers tab belongs to it.")
        row = tk.Frame(card, bg=PANEL)
        row.pack(fill="both", expand=True)

        left = tk.Frame(row, bg=PANEL)
        left.pack(side=side_start(), fill="y")
        self.subject_list = tk.Listbox(
            left, width=44, height=12, activestyle="none", exportselection=False,
            font=self.base_font, bg="#FFFFFF", fg=INK, relief="flat", bd=0,
            highlightthickness=1, highlightbackground=LINE,
            selectbackground=ACCENT, selectforeground="#FFFFFF")
        self.subject_list.pack(side=side_start(), fill="y")
        scroll = ttk.Scrollbar(left, orient="vertical", command=self.subject_list.yview)
        scroll.pack(side=side_start(), fill="y")
        self.subject_list.configure(yscrollcommand=scroll.set)

        self.subject_codes = sorted(self.engine.SUBJECTS)
        for code in self.subject_codes:
            entry = self.engine.SUBJECTS[code]
            name = entry if isinstance(entry, str) else entry[0]
            self.subject_list.insert("end", "  %s   %s" % (code, name))
        if self.subject.get() in self.subject_codes:
            index = self.subject_codes.index(self.subject.get())
            self.subject_list.selection_set(index)
            self.subject_list.see(index)
        self.subject_list.bind("<<ListboxSelect>>", self._on_subject)

        right = tk.Frame(row, bg=PANEL)
        right.pack(side=side_start(), fill="both", expand=True, padx=gap(18, 0))
        self.subject_name = tk.Label(right, text="", bg=PANEL, fg=INK,
                                     font=(self.base_font[0], 12, "bold"),
                                     anchor=text_anchor())
        self.subject_name.pack(fill="x")
        self.subject_note = tk.Label(right, text="", bg=PANEL, fg=MUTED,
                                     anchor=text_anchor(), justify=text_justify(),
                                     wraplength=360, font=(self.base_font[0], 9))
        self.subject_note.pack(fill="x", pady=(4, 10))
        self.subject_folder = tk.Label(right, text="", bg=PANEL, fg=MUTED,
                                       anchor=text_anchor(), justify=text_justify(),
                                       wraplength=360, font=(self.base_font[0], 9))
        self.subject_folder.pack(fill="x")

        buttons = tk.Frame(right, bg=PANEL)
        buttons.pack(fill="x", pady=(14, 0))
        PillButton(buttons, "Next: Papers  >", lambda: self.show_tab("papers"),
                   kind="primary", height=32, pad_x=16,
                   font=(self.base_font[0], 9)).pack(side=side_start())
        steps = self.card(page, "How it works", None, expand=True)
        for line in ("1.  Subject  -  pick the subject.",
                     "2.  Papers  -  tick the years, the sessions and the paper codes.",
                     "3.  Options  -  every question, the first few, or a list you type; "
                     "where the PDFs go.",
                     "4.  Run  -  one button. It fetches what it needs, cuts the questions "
                     "out and writes <code>-questions.pdf and <code>-mark-scheme.pdf, "
                     "the same names the script always used."):
            tk.Label(steps, text=T(line), bg=PANEL, fg=MUTED, anchor=text_anchor(),
                     justify=text_justify(), font=(self.base_font[0], 9),
                     wraplength=690).pack(fill="x", pady=1)
        self._refresh_subject()

    def _on_subject(self, _event=None):
        picked = self.subject_list.curselection()
        if not picked:
            return
        code = self.subject_codes[picked[0]]
        if code == self.subject.get():
            return                       # the same subject, nothing to load again
        self.subject.set(code)
        self._refresh_subject()
        self.refresh_status()
        self.auto_load_years()           # the years come by themselves

    def _refresh_subject(self):
        code = self.subject.get()
        entry = self.engine.SUBJECTS.get(code, "")
        name = entry if isinstance(entry, str) else entry[0]
        level = getattr(self.engine, "DEFAULT_LEVEL", "IGCSE") \
            if isinstance(entry, str) else entry[1]
        self.subject_name.configure(text="%s  %s" % (code, name))
        self.subject_note.configure(
            text=T("Level: %s.  Papers for this subject are chosen on the Papers tab, "
                    "then Generate on the Run tab cuts the questions out and writes the "
                    "two PDFs with the same names the script always uses.", level))
        count, size = self.engine.cache_usage(self.cache)
        self.subject_folder.configure(
            text=T("Paper folder: %s\n%d files already there, %s.",
                    self.cache, count, self.engine.human_size(size)))

    # ------------------------------------------------------------ papers
    def _tab_papers(self):
        page = self.page("papers")

        years_card = self.card(page, "Years",
                               "Click a year to tick it. The years load by themselves when "
                               "you pick a subject; Scan asks the sites again. Offline, "
                               "type a year and press Add.")
        tools_row = tk.Frame(years_card, bg=PANEL)
        tools_row.pack(fill="x")
        self.scan_button = self.small_button(tools_row, "Scan years", self.on_scan_years,
                                             primary=True)
        self.scan_button.pack(side=side_start())
        self.year_entry = tk.Entry(tools_row, width=7, font=self.base_font, relief="flat",
                                   bd=0, highlightthickness=1, highlightbackground=LINE,
                                   highlightcolor=ACCENT, justify="center")
        self.year_entry.pack(side=side_start(), padx=gap(12, 0), ipady=4)
        self.small_button(tools_row, "Add", self.on_add_year).pack(
            side=side_start(), padx=gap(6, 0))
        self.small_button(tools_row, "Remove ticked", self.on_remove_year).pack(
            side=side_start(), padx=gap(6, 0))
        self.small_button(tools_row, "Newest first", self.on_sort_years).pack(
            side=side_start(), padx=gap(6, 0))

        note_row = tk.Frame(years_card, bg=PANEL)
        note_row.pack(fill="x", pady=(6, 0))
        self.years_note = tk.Label(note_row, text="", bg=PANEL, fg=MUTED,
                                   anchor=text_anchor(), justify=text_justify(),
                                   font=(self.base_font[0], 9))
        self.retry_years = self.small_button(note_row, "Retry", self.on_scan_years)
        self.years_note.pack(side=side_start(), fill="x", expand=True)
        self._draw_years_note()

        row = tk.Frame(years_card, bg=PANEL)
        row.pack(fill="x", pady=(8, 0))
        column = tk.Frame(row, bg=PANEL)
        column.pack(side=side_start())
        box = tk.Frame(column, bg=PANEL)
        box.pack(side="top", anchor="e" if RTL else "w")
        self.year_list = tk.Listbox(box, width=20, height=4, selectmode="browse",
                                    exportselection=False, font=self.base_font,
                                    relief="flat", bd=0, highlightthickness=1,
                                    highlightbackground=LINE,
                                    selectbackground=ACCENT, selectforeground="#FFFFFF",
                                    activestyle="none", takefocus=0)
        self.year_list.pack(side=side_start())
        year_bar = ttk.Scrollbar(box, orient="vertical", command=self.year_list.yview)
        year_bar.pack(side=side_start(), fill="y")
        self.year_list.configure(yscrollcommand=year_bar.set)
        self.year_list.bind("<Button-1>", self.on_year_click)
        self.year_list.bind("<space>", self.on_year_key)
        self.year_list.bind("<Return>", self.on_year_key)
        tk.Label(column, text=T("Ticked years are the ones that will be generated."),
                 bg=PANEL, fg=ACCENT, anchor=text_anchor(), justify=text_justify(),
                 font=(self.base_font[0], 8)).pack(side="top", fill="x", pady=(5, 0))
        tk.Label(row, text=T("One row per year. Scan fills this from the sites;\n"
                              "offline, type a year in the box above and press Add.\n"
                              "Newest first puts the latest session on top."),
                 bg=PANEL, fg=MUTED, justify=text_justify(), anchor="ne" if RTL else "nw",
                 font=(self.base_font[0], 9)).pack(side=side_start(),
                                                   padx=gap(18, 0), pady=2)

        gen_card = self.card(page, "Generate",
                             "Pick the year and the session here, then press Generate. "
                             "The questions PDF and the mark scheme go to the output "
                             "folder.")
        pick_row = tk.Frame(gen_card, bg=PANEL)
        pick_row.pack(fill="x")
        tk.Label(pick_row, text=T("Year:"), bg=PANEL, fg=INK,
                 font=(self.base_font[0], 10)).pack(side=side_start())
        self.gen_year = ttk.Combobox(pick_row, state="readonly", width=9,
                                     font=self.base_font, values=[])
        self.gen_year.pack(side=side_start(), padx=gap(8, 24))
        self.gen_year.bind("<<ComboboxSelected>>", self._on_gen_year)
        tk.Label(pick_row, text=T("Session:"), bg=PANEL, fg=INK,
                 font=(self.base_font[0], 10)).pack(side=side_start())
        self.gen_session = ttk.Combobox(pick_row, state="readonly", width=24,
                                        font=self.base_font, values=[])
        self.gen_session.pack(side=side_start(), padx=gap(8, 0))
        self.gen_session.bind("<<ComboboxSelected>>", self._on_gen_session)
        self._gen_session_labels = {}

        act_row = tk.Frame(gen_card, bg=PANEL)
        act_row.pack(fill="x", pady=(10, 0))
        self.papers_gen_button = PillButton(act_row, "Generate pack",
                                            self.on_papers_generate, kind="go",
                                            height=40, pad_x=26, radius=9,
                                            font=(self.base_font[0], 12, "bold"),
                                            min_width=190)
        self.papers_gen_button.pack(side=side_start())
        self.papers_note = tk.Label(act_row, text="", bg=PANEL, fg=MUTED,
                                    anchor=text_anchor(), justify=text_justify(),
                                    wraplength=430, font=(self.base_font[0], 9))
        self.papers_note.pack(side=side_start(), padx=gap(18, 0), fill="x",
                              expand=True)
        self.papers_progress = ProgressBar(gen_card, height=6)
        self.papers_progress.pack(fill="x", pady=(10, 2))
        self.papers_result = tk.Label(gen_card, text="", bg=PANEL, fg=OK,
                                      anchor=text_anchor(), justify=text_justify(),
                                      wraplength=860, font=(self.base_font[0], 10, "bold"))
        self.papers_result.pack(fill="x")
        self.papers_files = tk.Label(gen_card, text="", bg=PANEL, fg=INK,
                                     anchor="w", justify="left", font=self.mono_font)
        self.papers_files.pack(fill="x")

        sess_card = self.card(page, "Sessions", None)
        sess_row = tk.Frame(sess_card, bg=PANEL)
        sess_row.pack(fill="x")
        for code, (_, _, label) in self.engine.SESSIONS.items():
            CheckRow(sess_row, vis("%s  (%s)" % (tr(label), code)), self.sessions[code],
                     self.base_font[0], self.refresh_status,
                     translate=False).pack(side=side_start(), padx=gap(0, 22))

        papers_card = self.card(page, "Paper codes",
                                "Tick the components to cut. Check availability marks the ones "
                                "this subject really has.")
        grid = tk.Frame(papers_card, bg=PANEL)
        grid.pack(fill="x")
        for index, code in enumerate(self.engine.CANDIDATE_PAPERS):
            column = 8 - (index % 9) if RTL else index % 9
            CheckRow(grid, code, self.papers[code], self.base_font[0],
                     self.refresh_status).grid(row=index // 9, column=column,
                                               sticky="w", padx=gap(0, 18), pady=3)
        button_row = tk.Frame(papers_card, bg=PANEL)
        button_row.pack(fill="x", pady=(8, 0))
        self.show_button = self.small_button(button_row, "Check availability",
                                             self.on_check_papers, primary=True)
        self.show_button.pack(side=side_start())
        self.small_button(button_row, "All",
                          lambda: self.set_all_papers(True)).pack(side=side_start(),
                                                                  padx=gap(8, 0))
        self.small_button(button_row, "None",
                          lambda: self.set_all_papers(False)).pack(side=side_start(),
                                                                   padx=gap(8, 0))

        preview_card = self.card(page, "Will be generated", None)
        self.preview = tk.Text(preview_card, height=4, relief="flat", bd=0,
                               font=self.mono_font, bg="#F7F9FB", fg=INK,
                               highlightthickness=1, highlightbackground=LINE,
                               wrap="none")
        self.preview.tag_configure("rtl", justify="right")
        self.preview.pack(fill="both", expand=True)
        self.preview.configure(state="disabled")
    def small_button(self, parent, text, command, primary=False):
        return PillButton(parent, text, command,
                          kind="primary" if primary else "ghost",
                          height=30, font=(self.base_font[0], 9))

    def set_all_papers(self, value):
        for var in self.papers.values():
            var.set(value)
        self.refresh_status()

    def on_add_year(self):
        text = self.year_entry.get().strip()
        if not re.fullmatch(r"20\d\d", text):
            messagebox.showwarning(APP_TITLE, T("Type a four-digit year, e.g. 2021."),
                                   parent=self)
            return
        if text not in self.years_all:
            self.years_all.append(text)
        self.year_ticked.add(text)
        self.year_entry.delete(0, "end")
        self.draw_years()
        self.refresh_status()

    def on_year_click(self, event):
        index = self.year_list.nearest(event.y)
        if 0 <= index < len(self.years_all):
            self.toggle_year(self.years_all[index])
        return "break"

    def on_year_key(self, event):
        index = self.year_list.index("active")
        if 0 <= index < len(self.years_all):
            self.toggle_year(self.years_all[index])
        return "break"

    def toggle_year(self, year):
        if year in self.year_ticked:
            self.year_ticked.discard(year)
        else:
            self.year_ticked.add(year)
        self.draw_years()
        self.refresh_status()

    def draw_years(self):
        """One row per year, a tick in front of the ones that will be built."""
        self.year_list.delete(0, "end")
        for year in self.years_all:
            ticked = year in self.year_ticked
            mark = "\u2713  " if ticked else "   "
            row = (year + "  " + mark.strip()) if RTL else (mark + year)
            self.year_list.insert("end", row)
            self.year_list.itemconfig(
                self.year_list.size() - 1,
                foreground=INK if ticked else MUTED,
                background="#EAF2FC" if ticked else "#FFFFFF")
        self.year_list.selection_clear(0, "end")

    def on_remove_year(self):
        self.years_all = [year for year in self.years_all
                          if year not in self.year_ticked]
        self.year_ticked.clear()
        self.draw_years()
        self.refresh_status()

    def on_sort_years(self):
        self.years_all = sorted(self.years_all, key=lambda y: int(y), reverse=True)
        self.draw_years()
        self.refresh_status()

    def set_years(self, years):
        self.apply_years(years, keep_ticks=False)

    def apply_years(self, years, keep_ticks=False):
        """Replace the list, keeping the years he already ticked when they survive."""
        years = [str(year) for year in sorted(set(years), reverse=True)]
        keep = {year for year in self.year_ticked if year in set(years)}
        self.years_all = years
        self.year_ticked = (keep if keep_ticks and keep else set(years[:1]))
        self.draw_years()
        self.refresh_status()

    def show_years_note(self, key, args=(), fg=None, retry=False):
        """The line under the year list: searching, how many, or what went wrong."""
        self._years_note = (key, tuple(args), fg or MUTED, retry)
        self._draw_years_note()

    def _draw_years_note(self):
        note = getattr(self, "years_note", None)
        if note is None:
            return
        if not self._years_note:
            note.configure(text="")
            self.retry_years.pack_forget()
            return
        key, args, fg, retry = self._years_note
        note.configure(text=T(key, *args), fg=fg)
        if retry:
            if not self.retry_years.winfo_manager():
                self.retry_years.pack(side=side_start(), padx=gap(0, 10),
                                      before=note)
        else:
            self.retry_years.pack_forget()

    def auto_load_years(self):
        """A subject he just picked: the years are read straight away, on their own."""
        subject = self.subject.get()
        self.scan_token += 1
        token = self.scan_token
        try:
            known = [int(year) for year in self.avail.entry(subject).get("years", {})]
        except Exception:
            known = []
        if known:
            self.apply_years(known, keep_ticks=False)
            self.log("Years for %s from the last scan: %s"
                     % (subject, ", ".join(str(year)
                                           for year in sorted(known, reverse=True))))
        else:
            self.years_all = []
            self.year_ticked = set()
            self.draw_years()
            self.refresh_status()
        self.start_year_scan(token, subject)

    def start_year_scan(self, token, subject):
        """Ask the sites in the background, so the window never waits."""
        self.scanning = True
        self.show_years_note("Searching for years ...", (), ACCENT, retry=False)
        self.show_status("Searching for years ...", (), MUTED)

        def work():
            try:
                years = list(self.avail.years(subject))
            except Exception:
                self.log(traceback.format_exc(), "warn")
                years = None
            self.events.put(("years", (token, subject, years)))

        threading.Thread(target=work, daemon=True).start()

    def _years_event(self, token, subject, years):
        if token != self.scan_token:
            return                      # he moved on to another subject
        self.scanning = False
        if years is None:
            self.show_years_note("Could not read the years. Check the internet, "
                                 "then press Retry.", (), WARN, retry=True)
            self.show_status("Could not read the years.", (), WARN)
            self.log("Reading the years for %s failed. Press Retry on the Papers tab."
                     % subject, "warn")
        elif years:
            self.apply_years(years, keep_ticks=True)
            self.show_years_note("%d years found.", (len(years),), OK, retry=False)
            self.show_status("%d years found.", (len(years),), OK)
        else:
            self.show_years_note("No years came back from the sites. Press Retry, or "
                                 "type a year and press Add.", (), WARN, retry=True)
            self.show_status("No years came back from the sites.", (), WARN)
            self.log("No years came back from the sites for %s. Offline? Type a year "
                     "and press Add." % subject, "warn")

    # ------------------------------------------------------------ options
    def _tab_options(self):
        page = self.page("options")

        questions = self.card(page, "Questions",
                              "The same three choices the script's question menu offers: "
                              "whole questions, the first few, or a list you type.")
        RadioRow(questions, "Every question in each paper", self.q_mode, "all",
                 self.base_font[0], self._on_mode).pack(anchor=text_anchor())
        row = tk.Frame(questions, bg=PANEL)
        row.pack(anchor=text_anchor(), pady=(6, 0))
        RadioRow(row, "First", self.q_mode, "first", self.base_font[0],
                 self._on_mode).pack(side=side_start())
        tk.Spinbox(row, from_=1, to=60, width=4, textvariable=self.q_count,
                   font=self.base_font, relief="flat", bd=0, highlightthickness=1,
                   highlightbackground=LINE, bg="#FFFFFF", justify="center",
                   buttonbackground="#EDF0F4", insertbackground=INK,
                   command=self.refresh_status).pack(side=side_start(),
                                                     padx=gap(8, 8), ipady=4)
        tk.Label(row, text=T("whole questions of each paper"), bg=PANEL, fg=INK,
                 font=self.base_font).pack(side=side_start())
        row2 = tk.Frame(questions, bg=PANEL)
        row2.pack(anchor=text_anchor(), pady=(6, 0))
        RadioRow(row2, "These", self.q_mode, "list", self.base_font[0],
                 self._on_mode).pack(side=side_start())
        self.q_entry = tk.Entry(row2, textvariable=self.q_text, width=26, relief="flat",
                                bd=0, font=self.mono_font, highlightthickness=1,
                                highlightbackground=LINE, highlightcolor=ACCENT)
        self.q_entry.pack(side=side_start(), padx=gap(8, 8), ipady=4)
        tk.Label(row2, text=T("e.g. 1-5, 7a, 9(b)  -  same as the script accepts"),
                 bg=PANEL, fg=MUTED, font=(self.base_font[0], 9)).pack(side=side_start())

        output = self.card(page, "Output", None)
        row3 = tk.Frame(output, bg=PANEL)
        row3.pack(fill="x")
        tk.Label(row3, text=T("Folder"), bg=PANEL, fg=INK, width=7, anchor=text_anchor(),
                 font=self.base_font).pack(side=side_start())
        tk.Entry(row3, textvariable=self.outdir, relief="flat", bd=0,
                 font=self.base_font, highlightthickness=1,
                 highlightbackground=LINE, highlightcolor=ACCENT).pack(
            side=side_start(), fill="x", expand=True, ipady=4)
        self.small_button(row3, "Browse", self.on_browse).pack(side=side_start(),
                                                               padx=gap(8, 0))
        CheckRow(output, "Open the folder when the pack is written",
                 self.open_when_done, self.base_font[0]).pack(anchor=text_anchor(),
                                                             pady=(8, 0))

        extras = self.card(page, "Extras", None)
        CheckRow(extras, "Write the mark scheme PDF as well", self.include_ms,
                 self.base_font[0], self.refresh_status).pack(anchor=text_anchor())
        CheckRow(extras, "Debug: log what the script detects in each paper", self.debug,
                 self.base_font[0]).pack(anchor=text_anchor(), pady=(6, 0))

        folder = self.card(page, "Paper folder",
                           "Downloaded papers are kept here and never fetched twice.")
        self.folder_label = tk.Label(folder, text="", bg=PANEL, fg=MUTED,
                                     anchor=text_anchor(), justify=text_justify(),
                                     font=(self.base_font[0], 9))
        self.folder_label.pack(fill="x")
        self.small_button(folder, "Clear downloaded papers",
                          self.on_clear_cache).pack(anchor=text_anchor(), pady=(8, 0))

    def _on_mode(self):
        state = "normal" if self.q_mode.get() == "list" else "disabled"
        self.q_entry.configure(state=state)
        self.refresh_status()

    def on_browse(self):
        chosen = filedialog.askdirectory(parent=self, initialdir=self.outdir.get(),
                                         title=T("Where should the PDFs go?"))
        if chosen:
            self.outdir.set(chosen)
            self.refresh_status()

    def on_clear_cache(self):
        count, size = self.engine.cache_usage(self.cache)
        if not count:
            messagebox.showinfo(APP_TITLE, T("The paper folder is already empty."),
                                parent=self)
            return
        if not messagebox.askyesno(
                APP_TITLE,
                T("Delete %d downloaded papers (%s)?\n\nThey will be downloaded "
                   "again the next time they are needed.",
                  count, self.engine.human_size(size)), parent=self):
            return
        removed, freed = self.engine.clear_cache(self.cache)
        self.log("Cleared the paper folder: %d file%s, %s freed."
                 % (removed, "" if removed == 1 else "s", self.engine.human_size(freed)), "warn")
        self._refresh_subject()
        self.refresh_status()

    # ------------------------------------------------------------ run
    def _tab_run(self):
        page = self.page("run")
        card = self.card(page, "Generate",
                         "One button. It reads every chosen paper, cuts the questions out, "
                         "and writes the questions PDF and the mark scheme PDF.")
        row = tk.Frame(card, bg=PANEL)
        row.pack(fill="x")
        self.gen_button = PillButton(row, "Generate pack", self.on_generate, kind="go",
                                     height=44, pad_x=28, radius=9,
                                     font=(self.base_font[0], 12, "bold"), min_width=200)
        self.gen_button.pack(side=side_start())
        self.run_status = tk.Label(row, text="", bg=PANEL, fg=MUTED,
                                   anchor=text_anchor(), justify=text_justify(),
                                   wraplength=470, font=(self.base_font[0], 9))
        self.run_status.pack(side=side_start(), padx=gap(18, 0), fill="x", expand=True)
        self.show_status("Ready.", (), MUTED)

        self.progress = ProgressBar(card, height=8)
        self.progress.pack(fill="x", pady=(16, 2))

        log_card = self.card(page, "Log", None)
        holder = tk.Frame(log_card, bg=PANEL)
        holder.pack(fill="both", expand=True)
        self.log_text = tk.Text(holder, height=13, relief="flat", bd=0, wrap="word",
                                font=self.mono_font, bg="#111820", fg="#D7DCE2",
                                insertbackground="#D7DCE2", highlightthickness=0)
        self.log_text.pack(side=side_start(), fill="both", expand=True)
        bar = ttk.Scrollbar(holder, orient="vertical", command=self.log_text.yview)
        bar.pack(side=side_start(), fill="y")
        self.log_text.configure(yscrollcommand=bar.set, state="disabled")
        self.log_text.tag_configure("ok", foreground="#6BD46B")
        self.log_text.tag_configure("warn", foreground="#E8C36A")
        self.log_text.tag_configure("err", foreground="#FF8A80")
        # the engine speaks English, but a traceback can quote an Arabic line of
        # this file: those lines get the proportional font that has the glyphs.
        self.log_text.tag_configure("ar", font=self.base_font)

        buttons = tk.Frame(log_card, bg=PANEL)
        buttons.pack(fill="x", pady=(8, 0))
        self.open_button = self.small_button(buttons, "Open output folder",
                                             self.on_open_output)
        self.open_button.pack(side=side_start())
        self.small_button(buttons, "Copy log", self.on_copy_log).pack(side=side_start(),
                                                                       padx=gap(8, 0))
        self.small_button(buttons, "Clear log", self.on_clear_log).pack(side=side_start(),
                                                                        padx=gap(8, 0))

    # ------------------------------------------------------------ selection
    def selected_years(self):
        return sorted(int(year) for year in self.year_ticked)

    def checked_sessions(self):
        return [code for code in ("F/M", "M/J", "O/N") if self.sessions[code].get()]

    def checked_papers(self):
        return [code for code in self.engine.CANDIDATE_PAPERS if self.papers[code].get()]

    def combos(self):
        years = self.selected_years()
        sessions = self.checked_sessions()
        papers = self.checked_papers()
        order = {"F/M": 0, "M/J": 1, "O/N": 2}
        out = [(year, session, paper)
               for year in sorted(years, reverse=True)
               for session in sorted(sessions, key=lambda s: order[s])
               for paper in papers]
        return out

    def refresh_status(self):
        code = self.subject.get()
        entry = self.engine.SUBJECTS.get(code, "")
        name = entry if isinstance(entry, str) else entry[0]
        years = self.selected_years()
        sessions = self.checked_sessions()
        papers = self.checked_papers()
        combos = self.combos()
        count = self.q_count.get()
        if self.q_mode.get() == "all":
            questions = "كل الأسئلة" if RTL else "every question"
        elif self.q_mode.get() == "first":
            if RTL:
                questions = "أول " + count_ar(count, "سؤال", "سؤالين", "أسئلة", "سؤال")
            else:
                questions = "first %d question%s" % (count, "" if count == 1 else "s")
        elif RTL:
            questions = "الأسئلة " + (self.q_text.get().strip() or "-")
        else:
            questions = "questions %s" % (self.q_text.get().strip() or "-")
        ms_state = "مفعّل" if self.include_ms.get() else "مقفول"
        ms_word = "مفتاح الإجابات: " + ms_state if RTL else \
            ("on" if self.include_ms.get() else "off")
        if RTL:
            parts = [code + " " + name,
                     count_ar(len(years), "سنة واحدة", "سنتان", "سنوات", "سنة"),
                     count_ar(len(sessions), "جلسة واحدة", "جلستان", "جلسات", "جلسة"),
                     count_ar(len(papers), "ورقة واحدة", "ورقتان", "أوراق", "ورقة"),
                     count_ar(len(combos), "حزمة واحدة", "حزمتان", "حزم", "حزمة"),
                     questions,
                     ms_word]
            self.status_left.configure(text=vis("، ".join(parts)))
        else:
            self.status_left.configure(
                text="%s %s  ·  %d year%s  ·  %d session%s  ·  %d paper%s  ·  %d pack%s"
                     "  ·  %s  ·  MS %s"
                     % (code, name,
                        len(years), "" if len(years) == 1 else "s",
                        len(sessions), "" if len(sessions) == 1 else "s",
                        len(papers), "" if len(papers) == 1 else "s",
                        len(combos), "" if len(combos) == 1 else "s",
                        questions, ms_word))
        self.refresh_gen_panel()
        count, size = self.engine.cache_usage(self.cache)
        if RTL:
            self.status_right.configure(text=vis("ملفات الأوراق: %d · %s"
                                                 % (count, self.engine.human_size(size))))
        else:
            self.status_right.configure(text="%d file%s · %s in the paper folder"
                                        % (count, "" if count == 1 else "s",
                                           self.engine.human_size(size)))
        if hasattr(self, "folder_label"):
            if RTL:
                self.folder_label.configure(text=vis("%s\nعدد الملفات %d، الحجم %s"
                                                     % (self.cache, count,
                                                        self.engine.human_size(size))))
            else:
                self.folder_label.configure(text="%s   (%d file%s, %s)"
                                            % (self.cache, count,
                                               "" if count == 1 else "s",
                                               self.engine.human_size(size)))
        if hasattr(self, "preview"):
            lines = [vis("%s/%s   %s %d" % (code, paper,
                                            tr(self.engine.SESSIONS[session][2]), year))
                     for year, session, paper in combos]
            self.preview.configure(state="normal")
            self.preview.delete("1.0", "end")
            if lines:
                empty = ""
            elif not self.selected_years():
                empty = T("No year ticked yet: click a year in the list above (or type "
                          "one and press Add).")
            elif not self.checked_sessions():
                empty = T("No session ticked yet: tick May/June, October/November or "
                          "February/March.")
            elif not self.checked_papers():
                empty = T("No paper code ticked yet: tick at least one component.")
            else:
                empty = T("Nothing chosen yet: tick a year, a session and at least one "
                          "paper code.")
            self.preview.insert("1.0", "\n".join(lines) if lines else empty)
            if RTL:
                self.preview.tag_add("rtl", "1.0", "end")
            self.preview.configure(state="disabled")

    # ------------------------------------------------------------ jobs
    def run_job(self, work, key, args=()):
        if self.busy:
            return
        self.busy = True
        self.set_busy(True)
        self.progress.start()
        self.show_status(key, args, MUTED)
        original = sys.stdout
        sys.stdout = QueueWriter(lambda text: self.events.put(("log", text)))

        def runner():
            try:
                work()
            except SystemExit as exc:
                self.events.put(("error", str(exc) or "the script stopped"))
            except Exception:
                self.events.put(("error", traceback.format_exc()))
            finally:
                sys.stdout = original
                self.events.put(("done", None))

        threading.Thread(target=runner, daemon=True).start()

    def refresh_gen_panel(self):
        """The Year/Session choice and the Generate button, kept true to the ticks."""
        if getattr(self, "gen_year", None) is None:
            return
        years = sorted(self.years_all, key=lambda year: int(year), reverse=True)
        self.gen_year.configure(values=years)
        ticked = [year for year in years if year in self.year_ticked]
        self.gen_year.set(ticked[0] if len(ticked) == 1 else "")
        self._gen_session_labels = {}
        labels = []
        for code in ("F/M", "M/J", "O/N"):
            shown = vis(tr(self.engine.SESSIONS[code][2]))
            self._gen_session_labels[shown] = code
            labels.append(shown)
        self.gen_session.configure(values=labels)
        checked = self.checked_sessions()
        self.gen_session.set(self._gen_session_labels and
                             next((label for label, code in
                                   self._gen_session_labels.items()
                                   if checked and code == checked[0]), ""))
        # what is still missing, and whether the button may be pressed
        sessions = checked
        papers = self.checked_papers()
        combos = self.combos()
        if not ticked:
            note = T("Pick a year first.")
        elif not sessions:
            note = T("Pick a session: May/June, October/November or February/March.")
        elif not papers:
            note = T("Tick at least one paper code below.")
        elif RTL:
            note = vis("جاهز: %s. دوس Generate."
                       % count_ar(len(combos), "حزمة واحدة", "حزمتين", "حزم", "حزمة"))
        else:
            note = "%d pack%s ready. Press Generate." % (
                len(combos), "" if len(combos) == 1 else "s")
        self.papers_note.configure(text=note,
                                   fg=OK if (ticked and sessions and papers) else MUTED)
        self.papers_gen_button.set_state(bool(combos) and not self.busy)
        self._draw_papers_done()

    def _on_gen_year(self, _event=None):
        year = self.gen_year.get().strip()
        if year:
            self.year_ticked = {year}
            self.draw_years()
            self.refresh_status()

    def _on_gen_session(self, _event=None):
        code = self._gen_session_labels.get(self.gen_session.get())
        if code:
            for one, var in self.sessions.items():
                var.set(one == code)
            self.refresh_status()

    def on_papers_generate(self):
        self.on_generate(stay=True)

    def _papers_done(self, questions_pdf, ms_pdf, questions):
        self._papers_done_state = (str(questions_pdf), str(ms_pdf or ""), questions)
        self._draw_papers_done()

    def _draw_papers_done(self):
        label = getattr(self, "papers_result", None)
        if label is None:
            return
        state = self._papers_done_state
        if not state:
            label.configure(text="")
            self.papers_files.configure(text="")
            return
        questions_pdf, ms_pdf, questions = state
        if questions is None:
            label.configure(text=T("Nothing was written - see the log on the Run tab."),
                            fg=ERR)
            self.papers_files.configure(text="")
            return
        if RTL:
            count = count_ar(questions, "سؤال واحد", "سؤالين", "أسئلة", "سؤال")
        else:
            count = "%d question%s" % (questions, "" if questions == 1 else "s")
        label.configure(text=T("Done: %s.", count), fg=OK)
        names = Path(questions_pdf).name
        if ms_pdf:
            names += "   +   " + Path(ms_pdf).name
        self.papers_files.configure(text="%s\n%s" % (Path(questions_pdf).parent, names))

    def on_scan_years(self):
        """Scan is the retry: ask the sites again for the subject on screen."""
        if self.scanning:
            return
        subject = self.subject.get()
        self.scan_token += 1
        self.log("Asking the sites which years %s has ..." % subject)
        self.start_year_scan(self.scan_token, subject)

    def on_check_papers(self):
        years = self.selected_years()
        sessions = self.checked_sessions()
        if not years:
            messagebox.showwarning(APP_TITLE, T("Tick a year first (or Add one)."),
                                   parent=self)
            return
        if not sessions:
            messagebox.showwarning(APP_TITLE, T("Tick a session first."), parent=self)
            return
        subject, year, session = self.subject.get(), years[0], sessions[0]

        def work():
            self.log("Asking the sites which papers %s has for %s %d ..."
                     % (subject, self.engine.SESSIONS[session][2], year))
            codes = self.avail.papers(subject, year, session)
            self.events.put(("papers", (year, session, codes)))

        self.run_job(work, "Checking papers for %s %s %d ...",
                     (subject, T(self.engine.SESSIONS[session][2]), year))

    def on_generate(self, stay=False):
        if self.busy:
            return
        combos = self.combos()
        if not combos:
            messagebox.showwarning(
                APP_TITLE,
                T("Nothing to generate.\n\nTick at least one year on the Papers tab, one "
                   "session, and one paper code."), parent=self)
            self.show_tab("papers")
            return
        if len(combos) > 40:
            if not messagebox.askyesno(
                    APP_TITLE,
                    T("%d papers will be downloaded and cut. That takes a while "
                       "the first time.\n\nCarry on?", len(combos)), parent=self):
                return
        outdir = Path(self.outdir.get()).expanduser()
        try:
            outdir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            messagebox.showerror(APP_TITLE,
                                 T("Cannot use that output folder:\n%s", exc), parent=self)
            return
        if not stay:
            self.show_tab("run")
        self.show_status("Starting ...", (), MUTED)
        self.run_job(lambda: self.generate(combos, outdir),
                     "Generating %d packs ...", (len(combos),))

    def generate(self, combos, outdir):
        eng = self.engine
        subject = self.subject.get()
        total = len(combos)
        read = {}
        picks = []
        failed = []
        self.log("Generating %d paper%s for %s."
                 % (total, "" if total == 1 else "s", subject), "ok")
        for index, (year, session, paper) in enumerate(combos, 1):
            code = "%s/%s/%s/%d" % (subject, paper, session, year)
            self.events.put(("status", ("Reading %s  (%d of %d)", (code, index, total))))
            self.events.put(("progress", (index - 1, total)))
            try:
                info = eng.read_paper(subject, paper, session, year, self.cache,
                                      self.avail, debug=self.debug.get(), progress=False)
            except eng.PaperUnavailable as exc:
                self.log("  ! %s: no site could supply it - skipped." % code, "err")
                for line in str(exc.report()).splitlines():
                    self.log("      " + line, "err")
                failed.append(code)
                continue
            except SystemExit as exc:
                self.log("  ! %s: %s" % (code, exc), "err")
                failed.append(code)
                continue
            if not info["available"]:
                self.log("  ! %s: no question numbers could be read - skipped." % code, "err")
                failed.append(code)
                continue
            info["parts_ok"] = eng.parts_with_answers(info, self.cache, self.avail)
            items = eng.available_items(info, info.get("parts_ok") or {})
            chosen = self.choose_questions(code, info, items)
            if not chosen:
                self.log("  ! %s: nothing chosen from it - skipped." % code, "err")
                failed.append(code)
                continue
            picks.append(dict(subject=subject, paper=paper, year=year, session=session,
                              questions=list(chosen)))
            read[(subject, year, session, paper)] = info
            self.avail.remember_title(subject, paper, info["title"])
            self.avail.remember_last(subject, year, session, paper)
            self.log("  %s  %s  ->  %s" % (code, eng.console_safe(info["title"] or ""),
                                           eng.format_selection(chosen)), "ok")
        if not picks:
            self.log("Nothing could be read, so nothing was written.", "err")
            self.events.put(("result", (None, None, failed, None)))
            return
        specs = eng.merge_picks(picks)
        self.events.put(("progress", (total, total)))
        self.events.put(("status", ("Building the PDFs ...", ())))
        self.log("Building the PDFs ...")
        questions_pdf, ms_pdf = eng.build(specs, outdir, self.debug.get(),
                                          eng.prepared_papers(read), self.avail, self.cache)
        if ms_pdf and not self.include_ms.get():
            try:
                Path(ms_pdf).unlink()
                self.log("Mark scheme written and then removed (the option is off): %s"
                         % ms_pdf, "warn")
                ms_pdf = None
            except OSError as exc:
                self.log("Could not remove the mark scheme file: %s" % exc, "warn")
        questions = sum(len(pick["questions"]) for pick in picks)
        self.events.put(("result", (questions_pdf, ms_pdf, failed, questions)))

    def choose_questions(self, code, info, items):
        """What to cut from one paper, by the rule chosen on the Options tab."""
        whole = [(q, None) for q in info["available"]
                 if q not in set(info.get("no_whole") or [])]
        mode = self.q_mode.get()
        if mode == "all":
            return whole
        if mode == "first":
            count = max(1, int(self.q_count.get()))
            return whole[:count]
        text = self.q_text.get().strip()
        try:
            asked = self.engine.parse_selection(text)
        except ValueError as exc:
            self.log("  ! %s: %s" % (code, exc), "err")
            return []
        allowed = set(items)
        chosen = [item for item in asked if item in allowed]
        skipped = [item for item in asked if item not in allowed]
        if skipped:
            self.log("  %s: not in this paper, left out: %s"
                     % (code, ", ".join("%d%s" % (q, part or "") for q, part in skipped)),
                     "warn")
        return chosen

    # ------------------------------------------------------------ events
    def _drain(self):
        try:
            while True:
                event = self.events.get_nowait()
                kind = event[0]
                if kind == "log":
                    self.append_log(event[1], event[2] if len(event) > 2 else None)
                elif kind == "status":
                    key, args = event[1]
                    self.show_status(key, args, MUTED)
                elif kind == "progress":
                    done, total = event[1]
                    fraction = (float(done) / total) if total else 0.0
                    self.progress.set(fraction)
                    bar = getattr(self, "papers_progress", None)
                    if bar is not None:
                        bar.set(fraction)
                elif kind == "years":
                    self._years_event(*event[1])
                elif kind == "papers":
                    year, session, codes = event[1]
                    for code, var in self.papers.items():
                        var.set(code in codes)
                    self.refresh_status()
                    self.show_status("%d paper codes for %s %d.",
                                     (len(codes), T(self.engine.SESSIONS[session][2]), year),
                                     OK if codes else WARN)
                    if not codes:
                        self.log("No papers came back for that year and session.", "warn")
                elif kind == "error":
                    self.report_error(event[1])
                elif kind == "result":
                    self.finish(*event[1])
                elif kind == "done":
                    self.busy = False
                    self.set_busy(False)
                    self.progress.stop()
        except queue.Empty:
            pass
        self.after(120, self._drain)

    def append_log(self, text, tag=None):
        """Write a log line. Arabic in it is shaped and ordered first, and drawn
        with a font that has the glyphs, so nothing shows up as garbage."""
        text = str(text)
        has_arabic = _has_arabic(text)
        if has_arabic:
            text = vis(text)
            tags = tuple(one for one in (tag, "ar") if one)
        else:
            tags = tag or ()
        self.log_text.configure(state="normal")
        self.log_text.insert("end", text, tags)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def report_error(self, detail, headline=None):
        """Show a failure inside the window, in the language on screen.

        The short sentence goes in a dialog; the whole traceback goes in the log
        below it, shaped, so nothing depends on a console code page.
        """
        detail = str(detail or "").strip()
        # the last non-empty line of a traceback is the real error; that is the
        # sentence the dialog shows, the rest stays in the log.
        lines = [line.strip() for line in detail.splitlines() if line.strip()]
        first = lines[-1] if lines else ""
        if len(first) > 400:
            first = first[:400] + " ..."
        self.append_log(detail + "\n", "err")
        self.show_status("Stopped with an error - see the log.", (), ERR)
        try:
            self.log_text.see("end")
        except Exception:
            pass
        template = tr("The run stopped:\n%s\n\nThe full details are in the log "
                      "under it.")
        message = vis(template.replace("%s", first))
        if headline:
            message = vis(tr(headline)) + "\n\n" + message
        try:
            messagebox.showerror(APP_TITLE, message, parent=self)
        except Exception:
            pass

    def finish(self, questions_pdf, ms_pdf, failed, questions=None):
        self.refresh_status()
        if questions_pdf:
            self.last_output = str(Path(questions_pdf).parent)
            self.progress.set(1.0)
            self.show_status("Done: %s", (Path(questions_pdf).name,), OK)
            self.append_log("\nWritten:\n  %s\n" % questions_pdf, "ok")
            if ms_pdf:
                self.append_log("  %s\n" % ms_pdf, "ok")
            if failed:
                self.append_log("  %d paper%s skipped: %s\n"
                                % (len(failed), "" if len(failed) == 1 else "s",
                                   ", ".join(failed)), "warn")
            self._papers_done(questions_pdf, ms_pdf, questions)
            if self.open_when_done.get():
                self.open_path(self.last_output)
        elif failed:
            self.show_status("Nothing written - see the log.", (), ERR)
            self._papers_done(None, None, None)

    # ------------------------------------------------------------ buttons
    def on_open_output(self):
        folder = self.last_output or self.outdir.get()
        self.open_path(folder)

    def open_path(self, folder):
        try:
            if os.name == "nt":
                os.startfile(folder)                       # noqa: only on Windows
            elif sys.platform == "darwin":
                os.system('open "%s"' % folder)
            else:
                os.system('xdg-open "%s" >/dev/null 2>&1 &' % folder)
        except Exception as exc:
            self.append_log("Could not open %s: %s\n" % (folder, exc), "warn")

    def on_copy_log(self):
        self.clipboard_clear()
        self.clipboard_append(self.log_text.get("1.0", "end").strip())
        self.show_status("Log copied.", (), MUTED)

    def on_clear_log(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")


def main():
    utf8_streams()
    set_language_globals(load_language())
    found = find_engine()
    if not found:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            APP_TITLE,
            T("The pack script was not found.\n\nPut cambridge_question_pack.py (v6.9) in "
               "the same folder as this window:\n\n%s", HERE))
        return 2
    try:
        engine = load_engine(found[0])
    except SystemExit as exc:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(APP_TITLE,
                             T("%s\n\nInstall it once with:\n\n    python -m pip "
                                "install pymupdf", exc or "PyMuPDF is missing."))
        return 2
    except Exception:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(APP_TITLE,
                             vis(tr("The pack script could not be opened:\n\n%s")
                                 .replace("%s", traceback.format_exc(limit=1).strip())))
        return 2
    app = App(engine, found[0])
    app.append_log("Engine: %s   (v%s)\n"
                   % (found[0], getattr(engine, "VERSION", "?")), "ok")
    app.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
