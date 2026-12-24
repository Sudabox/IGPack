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

import base64
import importlib.util
import shutil
import json
import math
import os
import queue
import re
import subprocess
import sys
import threading
import time
import traceback
import random
import zipfile
from pathlib import Path

import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, ttk

APP_TITLE = "PastPack"
APP_VERSION = "1.21"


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


def open_externally(path):
    """Show a PDF in the reader the computer already has, when the window cannot."""
    try:
        if os.name == "nt":
            os.startfile(str(path))            # noqa: S606 - his own file, his own machine
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
        return True
    except Exception:
        return False


def wrap_vis(text, family, size, pixels):
    """Break a shaped paragraph into lines before Tk draws it.

    Tk breaks the line after the text has been put in visual order, so the part
    that holds the end of the sentence lands above the part that holds its
    beginning. Here the paragraph is cut into pieces at the same width and the
    pieces are stacked from the bottom, which puts the sentence back in order.
    Text that is not shaped yet is left alone: Tk wraps it correctly.
    """
    if not text or NATIVE_RTL:
        return text
    body = str(text)
    if not any(0xFB50 <= ord(char) <= 0xFEFF for char in body):
        return text
    try:
        font = tkfont.Font(family=family, size=size)
    except Exception:
        return text
    out = []
    for para in body.split("\n"):
        if not para.strip():
            out.append("")
            continue
        pieces = []
        line = ""
        for word in reversed(para.split(" ")):
            trial = word if not line else word + " " + line
            if line and font.measure(trial) > pixels:
                pieces.append(line)
                line = word
            else:
                line = trial
        if line:
            pieces.append(line)
        out.extend(pieces)
    return "\n".join(out)


def count_ar(number, one, two, few, many):
    """Arabic counts: one, two, then 3-10 with the plural, 11+ with the singular."""
    if number == 1:
        return one
    if number == 2:
        return two
    if 3 <= number <= 10:
        return "%d %s" % (number, few)
    return "%d %s" % (number, many)


def papers_ar(number):
    """How many papers, with the Arabic shape of the number."""
    return count_ar(number, "امتحان واحد", "امتحانين", "امتحانات", "امتحان")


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
BG        = "#E9EFF3"     # page background
PANEL     = "#FFFFFF"     # cards
INK       = "#102A3C"     # body text
MUTED     = "#5B7284"     # secondary text
ACCENT    = "#0E7C7B"     # the one accent colour (teal)
ACCENT_DK = "#0A5F5E"
ACCENT_SOFT = "#E2F2F1"
ACCENT_PICK = "#CDE8E6"     # the chosen card: clearly deeper than a hover
GOLD      = "#B98A1D"
LINE      = "#D3DEE6"     # hairlines and card borders
HEADER    = "#1B2430"     # sidebar
SIDEBAR   = "#0F2A3D"
SIDE_HOVER = "#27323F"
SIDE_TEXT = "#B7C2CE"
SIDE_LINE = "#2B3644"
TAB_IDLE  = "#E9EDF2"
TAB_HOVER = "#DDE3EA"
OK        = "#177245"
WARN      = "#B98A1D"
ERR       = "#A6192E"
GO        = "#0F2A3D"
GO_DK     = "#0A1E2B"


def shade(colour, factor):
    """A darker or lighter version of a #rrggbb colour."""
    try:
        colour = colour.lstrip("#")
        red, green, blue = (int(colour[i:i + 2], 16) for i in (0, 2, 4))
        red = max(0, min(255, int(red * factor)))
        green = max(0, min(255, int(green * factor)))
        blue = max(0, min(255, int(blue * factor)))
        return "#%02X%02X%02X" % (red, green, blue)
    except Exception:
        return colour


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
CACHE_LIMIT = 1024 * 1024 * 1024      # one gigabyte


def app_cache_dir():
    """Where PastPack keeps the papers it downloads: its own folder in AppData.

    Never the output folder, and never beside the engine, so a paper he saved
    for an exam can never be mistaken for the cache.
    """
    base = os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA")
    if base:
        root = Path(base) / APP_TITLE
    elif os.name == "nt":
        root = Path.home() / "AppData" / "Local" / APP_TITLE
    else:
        root = Path(os.environ.get("XDG_DATA_HOME")
                    or (Path.home() / ".local" / "share")) / APP_TITLE
    return root / "papers"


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


def mix(colour_a, colour_b, amount):
    """Blend two #rrggbb colours: 0 is the first one, 1 is the second."""
    amount = max(0.0, min(1.0, float(amount)))
    try:
        a = colour_a.lstrip("#")
        b = colour_b.lstrip("#")
        out = []
        for i in (0, 2, 4):
            first = int(a[i:i + 2], 16)
            second = int(b[i:i + 2], 16)
            out.append(int(first + (second - first) * amount))
        return "#%02X%02X%02X" % tuple(out)
    except Exception:
        return colour_b if amount >= 0.5 else colour_a


def fit_text(text, font, max_width, floor=7):
    """The same words in the largest size that still fits: shrink, then ellipsis."""
    text = str(text)
    family = font[0]
    size = int(font[1]) if len(font) > 1 else 9
    extra = tuple(font[2:])
    weight = "bold" if "bold" in extra else "normal"
    try:
        probe = tkfont.Font(family=family, size=size, weight=weight)
    except Exception:
        return text, font
    while size > floor and probe.measure(text) > max_width:
        size -= 1
        probe.configure(size=size)
    new_font = (family, size) + extra
    if probe.measure(text) <= max_width:
        return text, new_font
    cut = text
    while cut and probe.measure(cut + "\u2026") > max_width:
        cut = cut[:-1]
    return ((cut + "\u2026") if cut else ""), new_font


def wrap_words(text, probe, max_width):
    """Break a name over lines at its spaces, and at its letters only if it must."""
    words = str(text).split()
    lines, current = [], ""
    for word in words:
        trial = (current + " " + word).strip()
        if current and probe.measure(trial) > max_width:
            lines.append(current)
            current = word
        else:
            current = trial
    if current:
        lines.append(current)
    out = []
    for line in lines:
        while probe.measure(line) > max_width and len(line) > 3:
            cut = len(line)
            while cut > 3 and probe.measure(line[:cut]) > max_width:
                cut -= 1
            out.append(line[:cut])
            line = line[cut:].lstrip()
        out.append(line)
    return [line for line in out if line]


def wrap_fit(text, font, max_width, max_lines=2, floor=8):
    """The whole name on a few lines, in the largest size that still fits."""
    family = font[0]
    size = int(font[1]) if len(font) > 1 else 9
    extra = tuple(font[2:])
    weight = "bold" if "bold" in extra else "normal"
    try:
        probe = tkfont.Font(family=family, size=size, weight=weight)
    except Exception:
        return [str(text)], font
    while True:
        probe.configure(size=size)
        rows = wrap_words(text, probe, max_width)
        if len(rows) <= max_lines or size <= floor:
            break
        size -= 1
    return rows, (family, size) + extra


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

    KINDS = {"primary": (ACCENT, "#1AA6A3", "#FFFFFF"),
             "go": (GO, "#2FBF6B", "#FFFFFF"),
             "ghost": ("#EEF3F6", "#CFE1E9", INK),
             "quiet": ("#FFFFFF", "#E4EEF3", INK)}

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
        self._level = 0.0
        self.bind("<Configure>", lambda event: self._draw())
        self.bind("<Enter>", lambda event: self._fade(1.0))
        self.bind("<Leave>", lambda event: self._fade(0.0))
        self.bind("<Button-1>", self._press)
        self.bind("<ButtonRelease-1>", self._release)

    def set_state(self, enabled):
        self._enabled = bool(enabled)
        self.configure(cursor="hand2" if enabled else "arrow")
        self._paint(False)

    def invoke(self):
        """Fire the button the way a click would."""
        self._click()

    def set_text(self, text):
        self.text = text
        self._paint(False)

    def _press(self, _event=None):
        """The button sinks a little under the finger, then does its work."""
        if not self._enabled:
            return
        self._pressed = True
        self.delete("all")
        width = max(self.winfo_width(), self.winfo_reqwidth())
        height = max(self.winfo_height(), self.winfo_reqheight())
        rounded_rect(self, 0.5, 1.5, width - 0.5, height + 0.5, self.radius,
                     shade(self.hover, 0.92))
        self.create_text(width / 2.0, height / 2.0 + 1, text=self.text,
                         fill=self.fore, font=self._font)

    def _release(self, _event=None):
        self._pressed = False
        self._paint(True)
        self._click()

    def _click(self, _event=None):
        if self._enabled and self.command:
            self.command()

    def _fade(self, target):
        """The button warms up under the mouse instead of snapping to a colour."""
        if not self._enabled:
            return
        self._target = float(target)
        if getattr(self, "_fading", False):
            return
        self._fading = True
        self._tick()

    def _tick(self):
        if not self.winfo_exists():
            return
        target = getattr(self, "_target", 0.0)
        level = getattr(self, "_level", 0.0)
        if abs(target - level) <= 0.25:
            self._level = target
            self._fading = False
            self._draw()
            return
        self._level = round(level + (0.25 if target > level else -0.25), 2)
        self._draw()
        try:
            self.after(16, self._tick)
        except Exception:
            self._fading = False

    def _paint(self, hover):
        self._level = 1.0 if (hover and self._enabled) else 0.0
        self._draw()

    def _draw(self):
        self.delete("all")
        width = max(self.winfo_width(), self.winfo_reqwidth())
        height = max(self.winfo_height(), self.winfo_reqheight())
        level = getattr(self, "_level", 0.0)
        if not self._enabled:
            fill = "#EDF0F4"
            fore = "#A7B0BA"
        else:
            fill = mix(self.fill, self.hover, level)
            fore = self.fore
            if level > 0.05 and self.fill == "#FFFFFF":
                rounded_rect(self, 0.5, 0.5, width - 0.5, height - 0.5,
                             self.radius + 1, "",
                             mix(PANEL, ACCENT, 0.25 * level), 1)
        rounded_rect(self, 0.5, 0.5, width - 0.5, height - 0.5, self.radius, fill)
        text, font = fit_text(self.text, self._font, max(24, width - 10))
        self.create_text(width / 2.0, height / 2.0, text=text, fill=fore,
                         font=font)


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
                              anchor=text_anchor(), font=(family, 13))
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
                             font=(self.family, 13, "bold" if self.active else "normal"))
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
AR.update({
    "Year": "السنة",
    "Paper": "الورقة",
    "Questions": "الأسئلة",
    "Answers": "الإجابات",
    "Generate": "التوليد",
    "Step %d of %d": "الخطوة %d من %d",
    "Choose the subject the pack is built from.":
        "اختار المادة اللي الباكدج هيتعمل منها.",
    "Pick the year. The exams that exist for that year come next.":
        "اختار السنة. الامتحانات المتاحة للسنة دي هتظهر في الخطوة اللي بعدها.",
    "Pick the session, then the paper.": "اختار الجلسة، وبعدين الورقة.",
    "Tick the questions from the list, or type their numbers.":
        "علّم على الأسئلة من القايمة، أو اكتب أرقامها.",
    "The mark scheme, and where the two PDFs go.":
        "ملف الإجابات، ومكان حفظ الملفين.",
    "One button writes the two PDFs.": "زرار واحد بيكتب الملفين.",
    "Next": "التالي",
    "Back": "رجوع",
    "Undo": "تراجع",
    "Select": "اختار",
    "Selected": "متختارة",
    "OK": "موافق",
    "Browse ...": "اختار فولدر ...",
    "Mark scheme (answers)": "ملف الإجابات (mark scheme)",
    "Generate exam": "ولّد الامتحان",
    "Pick a subject first.": "اختار المادة الأول.",
    "Pick a year first.": "اختار السنة الأول.",
    "Pick a paper first.": "اختار الورقة الأول.",
    "Choose at least one question.": "اختار سؤال واحد على الأقل.",
    "Loading the years ...": "بيدوّر على السنوات ...",
    "%d years available.": "السنوات المتاحة: %d",
    "No years came back. Check the internet, then press Retry.":
        "مفيش سنوات رجعت. اتأكد من الإنترنت وبعدين دوس «إعادة المحاولة».",
    "Loading the papers ...": "بيدوّر على الأوراق ...",
    "No papers in this session.": "مفيش أوراق في الجلسة دي.",
    "No papers came back for that year.": "مفيش أوراق رجعت للسنة دي.",
    "Paper %s": "ورقة %s",
    "Reading the paper ...": "بيقرا الورقة ...",
    "Type the numbers with commas, e.g. 1-5, 7a, 9(b)":
        "اكتب الأرقام بفاصلة، مثال: 1-5, 7a, 9(b)",
    "Chosen: %s": "المختار: %s",
    "Nothing chosen yet.": "لسه مختارتش حاجة.",
    "%s is not in this paper.": "%s مش موجود في الورقة دي.",
    "Could not read the paper. Check the internet, then press Retry.":
        "معرفتش أقرا الورقة. اتأكد من الإنترنت وبعدين دوس «إعادة المحاولة».",
    "Where the two PDFs go:": "مكان الملفين:",
    "Building ...": "بيولّد ...",
    "Done. %s.": "تم. %s.",
    "The two files:": "الملفين:",
    "Nothing was written - the details are below.":
        "مفيش ملفات اتكتبت — التفاصيل تحت.",
    "Pick the step above first.": "اختار الخطوة اللي قبلها الأول.",
    "Chosen questions": "الأسئلة اللي اخترتها",
    "Preview Question Paper": "معاينة ورقة الأسئلة",
    "Downloading the paper for the preview ...": "بينزّل الورقة للمعاينة ...",
    "The paper could not be opened.": "مش قادر أفتح الورقة.",
    "I could not show the paper.": "مش قادر أعرض الورقة.",
    "Open it in the reader": "افتحها في القارئ",
    "The preview window did not appear.": "نافذة المعاينة ما ظهرتش.",
    "Preview open.": "المعاينة مفتوحة.",
    "Preview": "معاينة",
    "Drawing the page ...": "بيرسم الصفحة ...",
    "One moment ...": "استنى شوية ...",
    "Preview open.": "المعاينة مفتوحة.",
    "Fit width": "عرض الصفحة",
    "Close": "قفل",
    "The cache is empty.": "الكاش فاضي.",
    "Delete the cache?": "أمسح الكاش؟",
    "Yes": "استمرار",
    "Cancel": "تراجع",
    "This deletes %s (%.1f MB). Any of them will be downloaded again from the "
    "internet the next time it is needed.":
        "ده هيمسح %s بحجم %.1f ميجا. أي امتحان منهم هيتحمّل تاني من النت أول ما "
        "تحتاجه.",
    "The cache reached %.1f MB.": "الكاش وصل %.1f ميجا.",
    "The cache holds %d papers, %.1f MB. %d of them were only opened, no exam was "
    "generated from them.":
        "الكاش فيه %s بحجم %.1f ميجا، منهم %s اتفتح للمعاينة بس ومتولّدش منه "
        "امتحان.",
    "These papers were opened but no exam was generated from them. The papers an "
    "exam was generated from stay.":
        "الأوراق دي اتفتحت بس متولّدش منها امتحان. اللي اتولّد منها امتحان هيفضل.",
    "The cache reached %.1f MB. Delete the papers no exam was generated from, "
    "and keep the ones that were?":
        "الكاش وصل %.1f ميجا. أمسح الأوراق اللي متولّدش منها امتحان وأسيب اللي "
        "اتولّد منها؟",
    "%d papers deleted, %.1f MB freed.":
        "اتمسح %s، واتفضّى %.1f ميجا.",
    "The cache holds %d papers, %.1f MB. Every one of them was used for an exam "
    "that was generated, so nothing is deleted.":
        "الكاش فيه %s بحجم %.1f ميجا، وكلهم اتولّد منهم امتحانات، فمفيش حاجة "
        "هتتمسح.",
    "The cache holds %d papers, %.1f MB. Every one of them was used for an exam "
    "that was generated, so nothing is deleted.":
        "الكاش فيه %s بحجم %.1f ميجا، وكلها اتولّد منها امتحانات، فمفيش حاجة "
        "هتتمسح.",
    "The cache holds %d papers, %.1f MB. %d of them (%.1f MB) were only opened, "
    "no exam was generated from them.\n\nDelete those %d and keep the rest?":
        "الكاش فيه %s بحجم %.1f ميجا، منهم %s (%.1f ميجا) اتفتحوا بس "
        "ومتولّدش منهم امتحان.\n\nأمسح اللي اتفتح للمعاينة بس وأسيب الباقي؟",
    "These papers were opened but no exam was generated from them. Delete %s "
    "(%.1f MB) now? The papers an exam was generated from stay.":
        "الأوراق دي اتفتحت بس متولّدش منها امتحان. أمسح %s (%.1f ميجا) "
        "دلوقتي؟ اللي اتولّد منها امتحان هيفضل.",
    "Every question is in the list. A part like 7a or 9(b) is in the list too.":
        "كل سؤال في القايمة، وأجزاء زي 7a أو 9(b) موجودة كمان.",
})

AR.update({
    "A card that was grey was tried and had no exam.":
        "الكارت الرمادي ده اتجرب ومفيش امتحان فيه.",
    "Pick a question to see it, then add it": "اختار سؤال تشوفه، وبعدين ضيفه",
    "Pick a question from the list and its snippet shows here.":
        "اختار سؤال من القايمة وهتظهر قصاصته هنا.",
    "Cutting the question out ...": "بنجهز صورة السؤال ...",
    "Random exam": "امتحان عشوائي",
    "Random exam: %d questions from %d papers.":
        "امتحان عشوائي: %s سؤال من %s ورقة.",
    "Sessions:": "الجلسات:",
    "Session": "الجلسة",
    "Year": "السنة",
    "Subject": "المادة",
    "Paper": "الورقة",
    "Paper %s": "ورقة %s",
    "Chosen questions": "الأسئلة المختارة",
    "No papers here yet.": "لسه مفيش أوراق هنا.",
    "The exam shows here once it is built.": "الامتحان هيظهر هنا بعد ما يتعمل.",
    "The files:": "الملفات:",
    "Where the two PDFs go:": "الملفين يتحفظوا فين:",
    "Nothing chosen yet.": "لسه مختارتش حاجة.",
    "One moment ...": "لحظة واحدة ...",
    "Done. %s.": "تم. %s.",
    "Step %d of %d": "الخطوة %d من %d",
    "Pick the step above first.": "كمّل الخطوة اللي فوق الأول.",
    "Cancel": "إلغاء",
    "Delete the cache?": "أمسح الكاش؟",
    "The cache is empty.": "الكاش فاضي.",
    "I could not show the paper.": "مش قادر أعرض الورقة.",
    "Drawing the page ...": "برسم الصفحة ...",
    "Where should the PDFs go?": "الملفين يتحفظوا فين؟",
})

AR.update({
    "A card that is grey was tried and had no exam.":
        "الكارت الرمادي ده اتجرب ومفيش امتحان فيه.",
    "No papers here yet.": "لسه مفيش أوراق هنا.",
})

AR.update({
    "Full screen": "شاشة كاملة",
})

AR.update({
    "Year and session": "السنة والجلسة",
    "Both lists are ready at once. Only the pair he picks is checked.":
        "القايمتين جاهزين على طول. التوليفة اللي يختارها بس هي اللي بتتفحص.",
    "Year": "السنة",
    "Session": "الجلسة",
    "Pick the paper.": "اختار الورقة.",
    "Pick the year and the session. Only that one is checked.":
        "اختار السنة والجلسة. اللي تختاره بس هو اللي بيتفحص.",
    "A combination that is not available says so, and nothing else happens.":
        "التوليفة اللي مش متاحة بتقول إنها مش متاحة، ومفيش حاجة تانية بتحصل.",
    "Check again": "اتأكد تاني",
    "Checking %s %s ...": "بيفحص %s %s ...",
    "Checking that year and session on the sites ...":
        "بيفحص السنة والجلسة دي على المواقع ...",
    "%s %s is not available. Pick another one.": "%s %s مش متاحة. اختار غيرها.",
    "%d papers in %s %s.": "%s ورقة في %s %s.",
    "Pick a session.": "اختار جلسة.",
    "Year %s is on the sites. Pick a session.":
        "سنة %s موجودة على المواقع. اختار الجلسة.",
    "Pick a session and it will be checked.":
        "اختار الجلسة وهتتفحص.",
    "The sites did not answer. Check the internet, then press Check again.":
        "المواقع مردتش. اتأكد من الإنترنت واضغط اتأكد تاني.",
})

AR.update({
    "Checking the past-paper sites. The first check takes about ten seconds.":
        "بيفحص مواقع الأوراق. أول فحص بياخد حوالي عشر ثواني.",
    "Looking for the papers in each session ...":
        "بيدور على الأوراق في كل جلسة ...",
    "Looking for the papers: session %d of 3 ...":
        "بيدور على الأوراق: جلسة %d من 3 ...",
    "Reading the paper and its questions ...": "بيقرا الورقة وأسئلتها ...",
    "Downloading the paper ...": "بينزّل الورقة ...",
    "Building the exam ...": "بيبني الامتحان ...",
    "Reading a few papers for the random exam ...":
        "بيقرا كام ورقة للامتحان العشوائي ...",
    "s": "ث",
})

AR.update({
    "Pick a question to see it, then add it": "اختار سؤال تشوفه، وبعدين ضيفه",
    "Pick a question from the list and its snippet shows here.":
        "اختار سؤال من القايمة وهتظهر قصاصته هنا.",
    "Cutting the question out ...": "بنجهز صورة السؤال ...",
    "Add": "إضافة",
    "Remove": "شيل",
    "Random exam": "امتحان عشوائي",
    "A random exam taken from more than one paper.":
        "امتحان عشوائي من أكتر من ورقة.",
    "Questions:": "الأسئلة:",
    "Papers:": "الورقات:",
    "Sessions:": "الجلسات:",
    "Start": "ابدأ",
    "Cancel": "إلغاء",
    "Picking a random exam ...": "بنجهز امتحان عشوائي ...",
    "%d questions from %d papers.": "%s سؤال من %s ورقة.",
    "No papers came back for a random exam.": "مفيش أوراق رجعت للامتحان العشوائي.",
    "Pick at least one session.": "اختار جلسة واحدة على الأقل.",
    "Pick a year first, so the papers can be found.":
        "اختار سنة الأول عشان نلاقي الأوراق.",
    "The exam shows here once it is built.": "الامتحان هيظهر هنا بعد ما يتعمل.",
    "Random exam: %d questions from %d papers.":
        "امتحان عشوائي: %s سؤال من %s ورقة.",
    " + %d from %d other papers": " + %s من %s ورقة تانية",
    "The files:": "الملفات:",
    "Choose at least one question.": "اختار سؤال واحد على الأقل.",
})


def ask_confirm(parent, title, body, yes_text, no_text):
    """A question with two buttons of our own: the yes does it, the other one does not."""
    window = tk.Toplevel(parent)
    window.title(title)
    window.configure(bg=PANEL)
    try:
        window.transient(parent)
    except Exception:
        pass
    window.resizable(False, False)
    family = parent.base_font[0]
    answer = {"value": False}
    shown = wrap_vis(body, family, 10, 460)
    tk.Label(window, text=shown, bg=PANEL, fg=INK, justify=text_justify(),
             anchor=text_anchor(), wraplength=460 if shown == body else 0,
             font=(family, 13)).pack(padx=22, pady=(22, 16))
    row = tk.Frame(window, bg=PANEL)
    row.pack(fill="x", padx=22, pady=(0, 18))

    def close(value):
        answer["value"] = value
        try:
            window.grab_release()
        except Exception:
            pass
        window.destroy()

    PillButton(row, yes_text, lambda: close(True), kind="go", height=32, pad_x=18,
               font=(family, 10, "bold"), translate=False).pack(side=side_end(),
                                                                padx=gap(10, 0))
    PillButton(row, no_text, lambda: close(False), kind="ghost", height=32, pad_x=18,
               font=(family, 13), translate=False).pack(side=side_end())
    window.update_idletasks()
    try:
        width = window.winfo_reqwidth()
        height = window.winfo_reqheight()
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - width) // 2)
        y = parent.winfo_rooty() + max(0, (parent.winfo_height() - height) // 3)
        window.geometry("%dx%d+%d+%d" % (width, height, x, y))
    except Exception:
        pass
    window.protocol("WM_DELETE_WINDOW", lambda: close(False))
    window.bind("<Escape>", lambda event: close(False))
    try:
        window.grab_set()
    except Exception:
        pass
    window.wait_window()
    return answer["value"]


def plain_dialog(parent, text, tone=None):
    """A message in our own window: the Arabic is broken into lines first."""
    window = tk.Toplevel(parent)
    window.title(APP_TITLE)
    window.configure(bg=PANEL)
    try:
        window.transient(parent)
    except Exception:
        pass
    window.resizable(False, False)
    family = getattr(parent, "base_font", ("DejaVu Sans", 10))[0]
    shown = wrap_vis(text, family, 10, 460)
    tk.Label(window, text=shown, bg=PANEL, fg=tone or INK, justify=text_justify(),
             anchor=text_anchor(), wraplength=460 if shown == text else 0,
             font=(family, 13)).pack(padx=22, pady=(22, 16))

    def close():
        try:
            window.grab_release()
        except Exception:
            pass
        window.destroy()

    row = tk.Frame(window, bg=PANEL)
    row.pack(fill="x", padx=22, pady=(0, 18))
    PillButton(row, "OK", close, kind="go", height=32, pad_x=18,
               font=(family, 10, "bold")).pack(side=side_end())
    window.update_idletasks()
    try:
        width = window.winfo_reqwidth()
        height = window.winfo_reqheight()
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - width) // 2)
        y = parent.winfo_rooty() + max(0, (parent.winfo_height() - height) // 3)
        window.geometry("%dx%d+%d+%d" % (width, height, x, y))
    except Exception:
        pass
    window.protocol("WM_DELETE_WINDOW", close)
    window.bind("<Escape>", lambda event: close())
    try:
        window.grab_set()
    except Exception:
        pass
    window.wait_window()


def show_info(parent, text):
    """A note for the user, in his own window when the words are Arabic."""
    if RTL:
        plain_dialog(parent, text)
        return
    messagebox.showinfo(APP_TITLE, text, parent=parent)


def show_error(parent, text):
    if RTL:
        plain_dialog(parent, text, ERR)
        return
    messagebox.showerror(APP_TITLE, text, parent=parent)


HOVERED = [None]            # the one card the mouse is lighting up right now

GLASS = (("#2FB3AE", "#0E7C7B"), ("#5AA9E6", "#2B6CB0"), ("#9B7EDE", "#6B46C1"),
         ("#57C785", "#2E9E63"), ("#F0B54A", "#C97F1E"), ("#F07167", "#C0392B"),
         ("#7B93A8", "#456077"), ("#E88BB4", "#B34C7D"))

SUBJECT_GLYPHS = {"0417": "chip", "0450": "chart", "0455": "coin", "0471": "plane",
                  "0478": "code", "0500": "book", "0510": "mic", "0580": "math",
                  "0610": "leaf", "0620": "flask", "0625": "atom", "0680": "globe"}


SUBJECT_ART = {
    "0417": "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",
    "0450": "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",
    "0455": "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",
    "0471": "iVBORw0KGgoAAAANSUhEUgAAA4QAAAHaCAMAAABvi3enAAAAqFBMVEXD69S86M625sqy5Meu48Sr4MKo4L+j37yk3byg3bqd3Lea2bWg07mV2LKR2K+T1q+R1K6O1KyL06qJ0aiG0KaB0KOCzqSAzKF9y595yp14yJx2x5pxyJdyxZZvxJVswpNnwI5hwIthvIpZu4VZuIRTtoBOtXxMsXpGsXZErnRBrXI+q3A8qG45qWw5p2w3pmo2pWk1pGgzo2cyomYxoWYwoGUvn2QunmMcgDjIAAA0m0lEQVR42u3dCVscN7Mo4MQYszgYDBiYGZaBMYsBO99Z7r3//59dG2bppaRaVFJL6qrnOSdO4mCm6ferUpVa/dc/FhYWg8ZfdgksLAyhhYUhJMcnSWw346M7tuD44Im/5fGXRUD8nV34bhPHneW5F1v3rOSmj4PwkzQCDUZCaI4MYVSFHIkkhDubGEDiByRM4pjxIf5cBiP724BRQrjjDaFE1ao0hKTBKpAe9WZgZ0ChP6+QcIQ7nGBK/OgNMURLiJXnPjFA/w3H9MeBEYRwZ0cbIdlgOoQGrbD6MxJCpkIeDTHCHVEwF4jbin0aEUKDVh9CZidmm7kMFLmQIdwJCQWGDogf6GEOK/LH+LnzFoIcgiEkBAh3MjW4ZQZHmgQDEQ6vcIeLcK8fuhS3xb1SdYSmsOwxYNBqkAyQf/v3CfEQ7vlDPx8yV4Zb5tCaoYzF4Fb4TFAsD1f4l4AgS2L4DH8rTVlqAP/OM4IJhk/lNfx5GP4lNrhnBs1gCR2ZZAr3pAoBhPv7+3vMEFuMuLmbW5KawYLKzmSbtJXkNWKfgnAfjPCkGCUfUijasrCMHKjMTyEHhqc/0BKOUGJQLx/yH7LAGdrcvpAyVJ0gqSkaNweSFP5FMqiXEsXpMCAVcjCav3wrTp1EmKIKxRD5Ee4zQipRXpVubYVQtHSo4O9DRrElyIIUglJ/DDtqCOUY0XT4UfDw75Ylw2gEP2QZgiq0oZCdBDXwURBmYnA7jkHLhNI0+KEehdsZKmwh/Pw79mXBlUjZVBphdDh6hRXg29raCm6Iughy/Qm1/HbmQvi5GToUw5aGHz/qjw5Hmw2r14c8Lxi2GNTh1wQWC6GCwU9hBq0irdegosJPAynEEYYnQqbEkKXhx7hP/I67DfqhRoTyPKhVhDoV/gUb9IREYqTdbIImzbgQ/l13FzTF/jSJP6IkOcLkBrfZBi0TjqQJKkGYkcI+woODg8+M4LdKd0IapapVacX72P6uqPhUqUJDWqI7/IYoh9DBAYSwHyFJkTOy0B8cjvJJ3xoIbglCfyUoGUhg5PrRRXjAR5iFwS0zWFca3KpU4YFHoR8hgSNLov7QULAurOpc0rw2U0cyNsRoUKcKRVTxEMpWiHuBg8Nt6Qml8V5f8Xep5jLJfQkR4ltkWLu0ZatADsIwg58zM7hVqcG/izeojnBwhZ8VFNIQkliGFqWU3aTMZw3reo9TDqeW5RH08+x9xWhoIcovP70ID2TBWSGK+zPbpITIUfj3GKMegh/R2A7YrE1cCIb7ayjURZiZQf1q1AyWgHAQhcEIv6xiYIdEiNuBDRrjVx7Bj8TYDgGYTuAKHIRQoJG6OqSsDEPeXhF3TlGxv5JTnpCgQyFpNRi0Euw52yAszCAVoREsvPYci0IHQiZH3bmhbHIfa99Mnfy2Soh0+uRzQRk9JkKyRuLaUKyQf+5FvGlh6QmwmsTnHkrw9sgQpxJMgBRWqgizM/jhwxgRjqH3QlT4aXCF+ggpFlGI5E3dgh7p1ohbMzWMHnTWgCqlKKiQ4Y/haYXwCztCsqHawpCwLjSDAoMfiwoOwU+aG9TC/a0VihDmYJDQIB1LMTpighUoXCL8+ju+aJWkgoqUvqnbP6lg7uMezRw+1bpseH3bklcMKteiLEm/5UkReiWi44pYBsc1pYj92qIRKxSPJfiIvrQQriOUIW12L9rCts1GWG2DNO7b+8r0J1WIFqLE4TwvAa4DQsjjKF4cEtKhaPda/alQrwatR574ldeUxSApDXLpURFSJcrSIb4yFLy6SfTmwhr3YddZgIoJik/1JSVBsT8qQtyibHpPmheyjwWWv0E0c45xX9pXburD8x/vLS+y2bxMHxshkhNlRan4KDbNZWFVBisrQBUAMgzKCtEvQQI3CI9XEeIQkMheGDYg7u7uog2ajx91EWbFUPH8lmrrT0wh62276HKQWYZimFbomAjzMLg9BoMfzOBYFHYRHlM4yvuk9ObMhuAOb1kYhnBgiAlf3V7Ogk9chXIVMgH6FBLy3ybcCBGJomRIWRhKjmDTbc6UFLrHIRUSn+hBPtFQcoAFG6BDmR8hOxuawWwMVkswe4VfuQqRTOi0KF0ZYgtD2v41LsEqEWqfClgXPi+/Hf5yMHAo4fVFQghCFA/uJYMK3gtEx20wwXosf4U7O6EGxQN6HkAOwpDuDPepCo5BnRdT1JQGazYYT+G+nsKvbIXkTNiXSC9I0YWhXyHvud6qq1G9VxTVVnyGbJLpG0SXg9RalORqifDk5OSYX5KSk2GQwR3eWTNjNVhh5stHoTgNElSdnCwRnp6ennSDJlGaDb0QG0NCFKLC22FqXQDGu8FzjR002KtBehYk+utBO90g3ATqkFSYsuf2DYhYe5R/3FOhDgXVZ4okUyQ/6olqoqUgMf815DXCi5Bal0qKUp7BwClhoQaNYI4KQ7IgrBBC2EmHIMe4CpsOd38HozNDPkql4O4LbHCE8FwK/9wzu6K1oIpBpALtWXMibFsU1qS853ydBv0dUs6isHiC3PXfiOTt+BTu0QhiT/AKK1EnPxJCb12azqBn49rHMRn8aAapVehQCr1VqAzhGqKGQn9BCo4pGpdSMQ1mhjL8MMLxEdxhR7Qnl6iJ0C0MR3giR6hoUDMN5oVQ4TzQUabBbBSmQOjulpJ2sjGmhZ6RPe+dFBUa5DRCP40jgvjRTjbkLgj7Ck+Q5WAT4bdlYA69yZA/syfv4ma9ommrugg/9rZub7uNoABUnNKTuqIuVkt1NITOUYVeQeozyHq0fssMmkIdhcHFKJYHYYStIFNsYmQmQ0c9urmcq0vLei1MHRQV3n4S0snIKnbBQH8bmZ8kDfpWgk5+EDQPQvf43gzmRHC7foJyhQyGqgpPOAp9mRAqTx0QxQo/+5+xX11r3jsKP1aoj/dS9uoMdnhhv23PH5T3nskNuotQhzIEIbUmRfqkjOMuWgrXl9w5rf9Ie3d92fgAguOAR174kdaAnndg7/MWg96WKKsSVUSIzSokRyCur7pvw0w9BJUN7uzUjXB3R8ZQqJDz2GAEhJBELBsyClLsQYrV9cYGhdsla1SbwhNWUVmHktbQSpSwbZuZBf28ghAS14Vug9jDTLuwwW2qwbJz4PbYDCZRuCcpRz0FKWkyqIGwyxDbQYM1ZwizwtUPZZfwrtDRpEF6Bap6T2ffJMUaMZxKlDQfxHbIcAjSEfYlelaG2NSesIF0RXAXOWPG353JT2LIEfGM9V+tBjsK91hBVcia0SN7REmuOAiRjd3k7WsMgzsEgwURjGFwVAS7DPd0GIZsV0M2akdFCKwLyQ1St0P4qCfme+urS4PjaYCGr/h4OZAypD+g7lQD14PKCNHeDH1SeIClwqZB9kvra0uDZjBY4Z6mQnQ4wVW4RHjxjRzIk4aN7+/oiNIihRm2aw90VYh6LO8NfI7qE2smisq0SmN/n5UCP+OvPjs6wp5aYi4HWwjfg12V+h02vvvDw0PSccDQjKLncAQGMX6sxwXMH3qIhUvh4SGhIQMuB2n+3ti1EH6TISQY/OI12EuEvTW4pUHMoLkLWQcqKdRASISIpMJWQXr0ZfkpWgoRg/05EKEaLQki/2TCtj7ZoMwUIgqRavTIXYzKEuHKXA8hyaF/78zXDkMgFaLTer7BjyMxGNakH/1CkKXQuRx07FZjEGyCgxASIFJL0obBVm8Ge8D+z83mMDi6NNh9fMD88bjRBLKaMqGlaAebCyGHoScZHjU7pI7+KJQKW0/04tvWCnHI5wfM3k2fAkOSwY5CcinKExiA0J8KwSkF3eDyjiM80VuSwW2ZwXYbxgjGUUhA6FdIT4ROhJPfcXHBoIju5wY6pOicsPMQBTwj/LRdXdCHgT6D+xbStaBjQu/ojKI7thn+fsdkskEoN3jq2T2D7R/1DOoZc/qKDRrBfBR6dsnQNoyiCJdBr0q9Cpvt0aPDvkLPnL7VHCWceFiRPnggKD81xUI4HVyWoiuE7s7oCWNF2Ne3DBWEUQ1WS1DRoPkKUuheDwoUaiB0WDw/p0wMHc2ZI+8zhb2CVDaqL5ug/4FzM6eZ+PCGTGOnzNFbeB+kR/ydn184+fkR9ily93P7O6TQnHDPNavfrSsbUrPfruW9YRR2xoOuASExB/r4ERCyDJ46DH4Fn6Xw1qO7mMHKilCWQbMVXeEXjsJTlkI+wjbD83OwJnUVpBDCQ+KYsLU5CzzysECNnCVgl6B5iqLQX4kir3whbFX7QwYlqInQ1ZvhGuwegO8xWD5BM1iWQt+IMBrCTocGYOh5pGLdHl12mQ69e0cb1Wj3KJFKDVofRr+45AYk8HD94E+7FsWG9ADBCwJBAsKWQyAVuo8Ebg4pDluP9X72GtyhGSw+DZrB/BW2eqNchK2+qA8YBeEE6c84ejMNhL0hBdAcdfdlyoUYVINyT8u0COX33pQ5XFej7eGEvyuDdGQmkRG269FjmUE/wd0ycyGToBnMAKFPIbc1ykQ4m82IDL+RezONIcUhYUq4b2kw/JAUiyCA3nOdAhKhP8fNlggvL2fLQBkCTVLnk4XNaX3j0XpkUr9HZZiTRvxdZYz8ZwlwEIWHm+VgTyGvL9pqizrxLeOyh9Dt0LeJrcWwX5D2TrhwHi/DzIYDyyR/N/QK1BLgcGnwoEHQs12t++ol/0Y1RGAL4So8FD2zCrA309g8ergM3xkzxRGUGWw2frlvC7LQh9fKgptwLwexrug5YnCDbxVdhDMqQjwT9g36z3kaRRpszV6MYD4KD/0KOcdZUBHOXAjXDtGlIajQsSY89CiktUcFEocP6P17tCrU0KTLgX2BR93ZRG9F6J3R0yrRhjgmwgsWQlcm/DxSg0awVIW9tgwJ4UUoQpdEV4/UqfD9AODWMfjcFWFJCgmvo8VWguZmkEp09bqG5Wa1I8mG0fPzRl/U346ZERFOvAiBVNh5xL6dCH0G8US4awQt0ijstkaPGc9OIAgnVIQbiZMJPRX2u6Otxkxz+7YkEVaRBtF5hHmJUGqSBH5pjyacG2WwCSE2HuxWoqoI++P6jcFD1CCaCI2gRSSFhyyF2EOEqgg3GF0Mz1sMT91DiqNuZ6Y/nUBH9ZmTDMNnAIdQeHgITiX8nVFkRtgYEYL+HMgQhJ5xYTsVQpu4uwYJp/6SEJaVAc1gngwPPQq/es9WIyEEFUoR9hm6ts3ACN8/FYTQsW2t4jQotHdgESPW9N7bMUeN8J2t5tu1jc3oZQjhbWzwzhnXlpkVQlJjJmeDu9wIGAaakTQAe5Wo53xDZEDonA/226FShK5kCE4p4HrUPavnLQnzD+SxCKOXjz7ectCVBr2TicgIgQZpb0RhBo1g/gqP+E0ZssJwhK7hfW9V6G2OfsF2b+/X43BPuA40IEMgPGqHc69ab8voqaMlQxjO8xE6NtDgS8Lj5sso/E8xMduj5Rg0grkrZCE88SE8D0V4fX15iWRDqEcKTSk60/qj1ZmHvqPWaBvXilsI7lHaMMZiGH6rnaIOgaz5INaU8ePaIPwTaD4EloVYd7Q7JkRfV79XYxVqBDNsxrh6ovgjhMQRPZ4DL9/cERH2ClLgiaYuQmRW7yBYKELvQN7SYAEKOQhPaSN6ZYSXjmFhc+9atzNDaI5WkAj3ZA8HmozBER65l4P+GT21KTMhVKKXfITQohA3eMQxuGcELYpDeK6B8OZPXK+DtIet05lx71pzTwk/F54J92RVqLR4stAMSh1KOebXX4t6qtC3+AOvibDpkIiwqfAMZOjtywQ8SZHzQJ6/I81IDMEPEtgj6Nusdu6fTHgXgiuBfYQNi2hN2t01c9YpSL+2j3lChvX74Bsx855AMAha8stEnRdgG2H3fFGwL+qd0bsJtriBCK99CPtPFcLb1r46EH7Gp/U55sOIBg3JMAqLRAgNKbqLQmjrqLsatTRoBnNDCCgktGQYC0IiwneH2M6ZDsLekpA5q+9KzD8NUh/ONXdlKARXg02CZ7+DviT0LAY72NwIsXJ00q5Gz85WBuFDR7HmaMYbSPeoBo1gjQhPhkIIN0nbE/vuFu5OJmQnwn1nuVdAGqT2Qpm9A4sogRai0IZtd2e0ZdBdiV5f6yFsl6PAeWueTWsihPmnQSNYhcKBEc6XgXVnegZ70/oTfyY8oC4JB0K4t0fuwfC7MWYwY4TYfNB3qNMFoRQFi9F3dWKE7QnFWbM72prUS/sygyDckxg0goaQNKeXIuwwbNaj7jEhuTnqOgEYjxzSIHlXjGiSbJFkGQjgc0wI3cUopRaF61AiQveasDOhgE956r2RKWOEvDRI35hmBCtE+C0iwhZDcP9ad2C/YrgZUfhm9RBDoMLbyyqIZ1RITlNw3xsW8cPHrwWwM5twtGSmU19LBtI3JyLsLwqnnUlha07Y2zjaOXO0PIT7EQ2ag9wU5oHQvzLs1aPrx3rPvjkeZTrsvabXP6jIguK+OwIWgZYGM86BzmcHT/9kmHeEZ2etFxA2EYIHOsEjiXk3EITXboQbg8v/lQB2zBwBb8pGts3kgHA/yCB1+WcUDKEH4cZhrzvTRbjJhPC2NaAg/expzmSBkKPvM68Atdu/gNXg6WkfYfNFvOfkyUQP4RwMB0LXsHAGImzs3+4c89Q/3gI0mBNCeRVqa8CRIZykQdh7ngJaEzafojjp75jBJ4UOhZYGLZIUoietOG13ZChb1VyjiV4pCgi8vb1FETozYWcD96Y7egzumDk8YCPctzRokWIxmAzhXISwOyfsInSf8wS/pDdzhJYGDeFwCG//BL4mfPuTpq0loeOR3s6K8FAwLPRG7Caod1cMZVuo8SsSYWc52EcI7ReVE3xzR0EIGuwi7Lws+2sf4YHP4BAIpQR5Bu2+N4RChM5lIbB5dDmhOHO+sR7KhaT3RO+nDvarq8WD+GOL4ePEW4e2tsm0+6JYW5Q0HVwK9CEEH2ma9deEywHFO8KTE+gAblouzEAh1+ChGTSERIRzIsI2Q3AT96y5d7SxZWaJsPUYxbFjRsFwmBFBbw2KEbT7PWt9cB26inPPiB56iBd4ft7Jj1qOXneq0el0Cho8674j9LhbjeaNUE7QDFaH8CwqwlsPQrg3018Tdp/qPT9bLwnBd1E0siG/Io2pkfInc/hZ6VmcvtNebPS9rbKcm0VXD03AtegNOQ3SEPYbpM5qtPdSppwRfjaDlgHlCKdrhJfxEXbL0dl02tq1dnb2bWMQeqg3U4RG0BCGIZxFQthTeA0YnELvg+lu4G6+jAJGOESf9DMriAZNXkXVaOsMi/WCEFgPOhJhez2I+kMQOqb10xZC55sournQ0ZxJizANQTNYciJsG+wlwj7CSzrCWxJC1yOFQDna3jHTKkd776xvjOsBhp8DIo1B1p5Qu9ez6npS4PUq0fZwkL5dlDeZgBFCMwrvknBzylMf4dcUCD8nJ3iILARNQuYGAxBiL17irwZp5WgfYe+FMH+6o9963VGgORMDoX4Qh/KGr1CDJ16B7TK03ZK54O6TIfgjNWZaCme95uhqTtjcO7reu7a5Q4+cj1PkpfGA2g7FCJ5YZBenhBTYHs87CE6n0HrQP6EXIgSeZeo/RXHenROeFowQObHwyAxWapCP0FWLOotRFkIwFV56M+H6e28pPG4pJCwNh4V4QEyClFmg3fCF2AP8tQ3Cp4tOgQNGxVnwdyxI5SjQlwEUnp52xxQ9hEcowoNcCB6Qnw40g3UZPPMahBHKs2AfoaM7eu17F8Xy4FFoUQiM7FvZMIt86H8819MLDeoOWAxvsAlv+TieoxSd9EpR/y6ZORXh4i3QR5n6IwrHmhBYFBaA8MAM2kKwYRBBOBUgvGUihEcUlxDCSRvhty5C15yi5/BwKIW8x5OOPADtZi+9GdNLhBcXF55tMtDLJvgEF6ugbODuvLJ+CiBsv5bpxLsuJKXDfAx6loB2l+e/6KNO5s8cw8HJBNsu6h/RowK9CPvN0VZ3dKNwfU4/htClcAiE5DRoBEdh8JsjDeIGZevBBQ2h65He9ukWzUfruwyPuww5qTAOSufXx9MgrQA9tcg+/B1RT0tm6jhSzXWmGqUU9SHEjlqDOjOt/aMQQk4qjIGQS/DICI7E4BlqUIDwVojw1vtM72zWO2MGVtipSWGGbIgSkNjXcjdDoSo0Vm1kMRQ+D8AuQWYpSgRI7Y7Ci8Lm5lE3w/7C0CdRPS1S9R2Snk4yfOWLI5ahcC068x7vSyC4AMO5JgRfmA0+WQ/MCrvrwq/DKBQRdBq0BFi5wXOnwQlsMApCx0tCPXPCrkJHPepNhUd8hAeWBi0UDAYmQv54EEeIPVc/W60JW6kQ3DbTZHgCMAxNhQSmCmnQbc/u89oMunJg48GlmeccC8JkYuGMDULSyb8MhN5keBRfYXAa9KQ/u8+rNngBG5z5XsKrg/AWekUh8Lrsafc5ik6HtLeJlLIulA0PA/3hK0EjWCwwor8LKMAJ/cz3Gmx8OrhYsDMh/ILC1rY1N8IzsB7NQKEKQTNYu8ELqsFr+nRwQUI4d60IHe8nbBi8OI+SCg8tDVpEIXh2rp0IlRC6BhT9V9YDBemqQ7rci966co6nKmCHh+6QumM9ouTeFWMEqiDonUm4/PlbMjfSpihSjraK0Ws3wvaw8Gy1EfYMQBiu8FCa+8gGj81g5VmQZZCPUGZwhXDuWRECCCcTKBXCCHup0KvwUE+h88tYGhz9WhAbDPoMXmonQgdCx0MU7lTYXxeCwwr/s77hORElhz+mS9F3ZlFInLsCWQw2BNKPNZyz/d2/x6ocnc8J3dH1Y73tPdyNVeE5iPDUjdCjkMpw8zdigl+NoBkUGNRF6DKIIJx4EBJTYbDC9d9YGrTQMihKhHN2IdrJhLckhGuGUEV6fu7YzI33Z1wWcYXeNSQOEOaXoktukZweqm+6DO9akDyYWKBx78uEN22DvVNmmpvXgGyop/AQ69NwDb79MbIq1AwWTxBGyDRI3SazCEF40yPYr0ebCPvrQljhib5Cdhp0nBdjBM0gatC/IgxJhGAmbD6sDy8KZ+/fbgdh/xFfx2MVJ/3X+YobpeRVoOMZJXQaYTd2ueiQOrT9rrO2wAbCq6vr/kY19Lklij5KJgRGhX2EKRQe6RL888fCE0HLfiMiCBicAgabCOkPDzIMYgid9WhwKjyh7J/hKuTNIywNjoOgy+AF22CcREjNhNeX4LKQlAodI8PjY9fikLC3O3AViG7Ltjs8d1iMkBhkTAd5ndF7IIA14Q2tNROKUF2hGTSC8QwqjejviQi7yfD9e7h6C/fKEJhUtCmeuurSE9ihqzr1TeBRggi/4e4Ui0T4JhNgJdjqx8zWZeimEHWc7tsHePc7GPzu7x9+B607uowrcFIBbCQFEyKikDrAP+IbPCamQKNXkTaywVkngKUg+dWDzBRIRdhQeAnXpEAyZGxji6RQUIUaweoJxjaoiBBpkF62vmeVVKitkLAx1AyaQcjgzNcTxYrRBRvhAw0hsIHUXZBO/B2aM+hkUu/Uggpy+Vs6+L5ShoGGr2qCE2e4ZhKtY2RYB4vyBD6swv9Qr+PZ3n5BOplMCM9VxFPoPjUb3RlqBqvOggUY1ELISIUBCr9SCXpOrjeCRhCsRWGD2SDsrwqDUmGowqXFDcmvcBFKIGgG614LlmHwAXuotzuluIT7M22HiEQfQlxhc/Hn2ZGGGzR5dXZfnPimU2gq2NqpfeUQKN8sigGkIhQodD5jGKwQNNnfFGoERyswisEb4SaZezHCmxsSwktpKlRUSNuYTVsL2v1eMUG+wWSJ8AHdwB2lICUpPDaCRlDd4Gx4gwSEhGx4tYpeMgQ7NBdYg8bXommM8RsuG//Iswwk9WAot4FpSI9JhV4rBfYNLneIXjW3iXrr0Hl3nyhrp+iDI0QIr0GEsRU2siP4r7xPB56FGDSIWQNEp4EOg5d8g/MYBt0I5/6iFFTYKUo9p8/IFZL4qaZBc5i5QFoaBOvQvkEPwPktNQ8uGAK9CL3P+HYeberuYpv6HDohul5I/a7svemJyFv786TBoW8Zi4joCI2YxkiQYxB6aAlGyAKII/RlQ1jhNIbCpcXN/8MIetowRnBcBDMwGITwxtsovSIpvMBrUrLCLsg+P3xTjBkcOUHA4LWqQX4i5COMUJAiS0Ny9PVZGhwjQVoavPS3ZObJilHCmtC7feaPRGxo6OhsuB1yLRIP6nXLM4NVEPSMIpxp8Poa3ycKDQZhgPe8pugyHh/5CNMoPJUbPGMatKiOYAKDd3oGSQgFqVBJIW4RTYHvf5IRrLsOJRGMbDAyQmFBCjRnfAr7Jen7X3p58f3fgC2Y0zPrwxhBjOBlnyDHoHIxKkMIzireLbq3z0yoDs+87012LAH7/gxf5d0XB8Gpi99VM1x7RJEJ/d2d4mTi8S2efgcNIbqDpvH5+hKBQ4LdDOHalPlGc7G7XuK2GJjalBpw+ru6cuIDACJZkLFFxsvvqROu12Uzs+EwCv/8NsJeNP6NYUQKE+gweFWEwSfHm3rDFM6UFPo1gntBWwbf/hzpnWFShq42QwliaZBTiPIM5oBQReFqkddOfJ4hhLAKXX9X/bvAwBQhkEaQmwYZBgMT4QbhMpgK+9vYXE84Tb3jCjfFrknn0xBdg767oHc7sLsBgVFXa0Q/wgheQeE3OBfO55kGV60YOUKkPdNSeHXFVri0iHNcoRO0QCfZhdGTCJx5gkDwxp8Fb6GOKEDw+58gC3zctEMRhMMrJCRF/kNsyz+4/XM2jRn+D9M0BsE4BheQwXu+wT7CAIVXagqXaa4NDwe4/Ir4fTbtPnE1tvSY6eeehhIkVaKcnihm8DvTYHSE3VRIVXgBV6WbDWekY5jod1z7ZzrJP+pVpytQIw1GMuhLhADC1Ap9CTHwEAWgAwP+sCcWZXRiwgnmaFCCUFnhRZDCt/+2r8/9P/6OH68xyL8XKiGIpUFdg6JiFERIA0naTnrVcgg8d9+rTZ316drb2793pL2wXjc/zE+Uyz1jBCn9UcaCTYB3zVjgLZkHGT4iwtvwvaRehUBWXO9zWdt7Z+kftzdvg81fej9dg5g7QJZAWvqLbvA+zGAAQrLCGVNhk+M5s+FA+PlGIWn+SicYw+ADzSCKMJ7CaUD/b9Je901JN0PnW+h8N0ZxYH5cgQEE6WlQxWA4wluFzaQUhRyIwI0APNu5/LnCP+Ep9A0ZxaH4cQG6BEIEA9JgGoNBCFUVUtLhewJ03AwTqPJc/4HIz9RWigP6YwsMIpjMILUYpSCMoLB3LuJG4VtSbE0a/NlvovNTjeGwQotRrtEsJkFeGhQYvA83SEEo75J6FLYgNkcWK47LgcNF518sl4BA9usWmbk4rMJitCujYM9JkJID6YNB1mSQhk8PYbDC9m0K3LHT9vih9SNcr/pmOmFjxYRzVj2B+BO7SQ1GQshS6JoXOheH6xu0ea82/9kfiRo15/AQC8EY/RqoFKCMLMggmNogHaGCQiAhTuF7vuFxCg3cPXVn988Ac/DwDjPVmOhzqwokEQxMg1ENMhBKN890IZLuePBumNE3ELb/PtOEmIvHtB90pitQTjAbgyuEd1Dw0uH8Rp4QO8O7ae8XvpZL46teUWMWO6Y1R/SrR/kRknqhJIJoR3QBAPR2Ren+fvwJH8K4Cq/CfkgzrrvkDmukmOKiiQU6CCY2qI3wjocQVXgdzuDtv7pSilmiMH2qAlUJZmAQQaipEEyIV/1OSu/Hsvy/2fI368YsYZg+DYEKBFlpML5BPsJb9tmk3rLURaHJbkYuO51/QC4Oy8GY/KqECHQRVEiDCQxiCH0gZTMLJ5NVTlwVnDPSj+S9yF1+0fXX51qcDRNmjydQhWA+BiUI70J6NFhZSo53dm9fovMlA/+I2ZAxTnosgC6BSgS1DAoSIQvhndKjhgEKr1mxyZYFOEwNMo8PG/qTv+ERZKZBpkFZMRqGMFThW/rCqs3rq1XSYwpc/ilM87MMoyJzugLVCDrTYBKDK4StP1srJaIQ2+OLFZVlcekx1/9Czi+tUABnCbO4CLj+DHxOfg2A3ZvZmQQ5Bh/Z22SCEYoV3sBerhzruvaVb/0I3uURhKs4NIgDAeQJFBD0GbxPYxBEKFDIPQZjw8iZ6m7e1d3IQ1ujaUoH8FqnDYM8Oc/YKYocYYEZ/NGJ52aACBd3kjUiW2HH482S3k0IvMgOTWKKBHittQYUpcHvEQw++Qw6ECZXGC9iVKfmK2IFej0sQdbx9joGXQiZKFGL71eqIocmMdEKEF8JzoWV6HAGhQgXSilRmhZb/918+Y80GAY5NImK/rxD4KQEUxskI8RAqitcJ8/5+jov3b1/iXWCDXcYCNEkhvvzt8WlBD2VaE4GRQiDFa5M9dTdrJnOmUEod68jOhy1xOBrd30dIQny06DsrZ/hBmUIF8TClPKSNRE57xcczOH4KGpcsus4SdBHUCENahoUIlzo7G2LFeJ8qAJxFBR1LtS1VKA+wVgGn3CDUoSIxqEVDu+wWot6lyeeQC9BTimqbzAKwgUhJc6zY3hznQpiRRQ1L8q1XGA8gkMZDEe4UHn+kBC35TosG6P6lYgq0P2kBLZZm/0Cei2DK4TfiRE0ToQPM139v9s5fvTpnYh1+AxDn+SQZtN/GDk69jACTH++TgwDIB1fi98zFkyE34Ny4/oqNS9Y19ndUtvy37z/d81ftxgSLd4UCVHD5eDftQLAm3ligmkNrhB2v4kwhZ6GTeMXq7/Z+Lq77f6u2/5/Ch4+hUu80XCYgcSSIqTu1COYvUEXwnCFS4akreC3d7xw5FEthwYxH4AcgdkQZBp0IoRCpvIuRjQuOXd3gA5Ekyg/COhGTaACwcgG1RG6LKIKY0C8FW7Smd/oQTSJ7IO4bhQFCgn60+AABiUI+xZDN9l0L50oMcZxiEM0idSD8G6iCZQSZLx4N6LBAITeGtUpsetx/Tebf7pKnu//ZNH8V1p7VpnPU5GPVzR+GgApW4lRgSKCWBqMYzAc4X1A++au9wvXb1jop0Pmc43XJlHoj3layVwjCfqn8iyC8Q2uEC7/PEWKiwhxx9kNMFd3SIM4EorEa3GjLlCJoMDgUySDHYTdCJHY+Oj6GtUY8p/z553/PVp9gnPy5oMSHM4gglDu0VenNpX2f/H2y9Z1E3Z6+PtV9Q+xKY6p9KNILx1z/7ATnoNg7/YD71R0i6jX4A/aBlEgXpZBRihV6dsCt4HZI9q+gtKGazqHARSH9xj0nQdcMX2BdwuvwfssDQYgVFDog/l9AdS2PY8RGAYeCncdHvnDC+bHP0whU4IaBkMQckiuLsHvv3yXRaeMZVAUPUuV6tDFRCwH9RYEEFn/udeB3xUM8haBUoN6COnZcXlFAI/3wK9o84+7CA4jHJN6XVroX4J5BIHqBKkGf8gNAggfPRGrTu0kyWbxuqZKdxiFYbTjikdnT7oIFBH8rkIwmUEKwtgK3Tq9S8qAA4rneUjMTmPMDzoXAlRIgg6CoWlQzeAKYefLPxIilcVVqlRgKHeY4gT/CuUFNGFIAuMRjLoc7Bh0ICQppOdJPY3BDAMcJn6VRsnqAgAyBMYg+CDanxZm0IVQWaEWR9Ie1ZgOB33BFJvmwN+r5DSvEIF0guEGfygadCLkoOQrfPvrw3AM7wLPgLuxUPfHEhiVYGqDZIQEkAEDDU6K/K7uUHgYo1HT84eeE8MXGJGgskERQl6efOTCfFhdqbCTNmQP7Ec6bNjUQSH7ESH2eP76tysdHlHfCxo6CJ9UF46/+eErSMrgIrXDsVEMulLhAlMSjGlQCyFucv2x1SaO3+M5DIM4AoqB1+cunkAnwRgGn1UMrhA6nGeQGX0NnJgMgyHWaTH8ooh/HtkR1DKIINRAiSt8DEiIcR0qQKzFosqVuBtIIIngYAaZCIUKYYvNi4FKDGQ43CKxNJyxPqyCPUWC5CeViG8YDDLIRahhs6GQU6IKnlhUPIt4yPe4lStPcQmICAwh+KjwYqUQg0oIf+isGNdXiN2lSeEwNsS0IlN9mLthBYYSfFLao01B6PtisTTCDL1JUfQAv+7Z/Pm98DQncjFWgJjAPAkyDFIQPkfMiUuKgElHQhSeZqP8joy5RSx/XIFhBLMwSEIYVyGSGVVGh66jou5MYlb+KMdmUwXqE4xlkIaQF3KZjKFi+NlSym+OMnZa+Eg/vftAfm6CzGHEi0JEQAgyfErL8P77EBBHR1HlmrEB+gWGERzCYByEAcnw6dEhkf9w4kAOx0FR61JpC6QSzCcNbhDiv1FPIUEkeaebzpGnkd5pavq0AQqSYCjBBAbpCF8UkiEjLyoxFDlUfqep6ZNuQwtPghyC3DSoZpCBUJAMvRhTMaSfNhz5Ld+GLwQgJjAKwRRpkInwRW19SFsk0h+/0DuKPzLEcjRG+uwygCKBLILDpUEuQmWFKRlKHcaCmCnHqJ92EUlgJILJDDIRqqhke+Q8jahkcZFQ4uAeE3y6hQigCB/3WUEWwZcoEYhQJJKfFTUZyno1SSAmI5n0s8gACvOfgCDd4MtL/ghfnvNgSDi6TQgxrUQVmYN+x4tYAD0CoxGMZlAXYWAyVGSo6DAziaWE1F+gQBWCSdOgPkKZTA5IskX195eCMk1bH17IZb0XE4zXCJUZfKVHCoQvz8MwpL8tMVCiUVwo+KMAvH8YhuBzRIJrhK+8yI7hcA4b1eq4y87Aq6grcGCCPINChDEU8nZ9M1aI9wkgjpGiFj8awHuNVWDUM9PEBqUIX1PVpByGQzts9XBG0XPRuGTaAh+f1Cby0o7MayKEURRGZEh848z377oUF5XqW+hcqPswgSkIJjAoR5gFQ/10qAaxJozq+OgAlZJgzgSDEL6+lMZwCIjxHldMO+tTvSLBALMlKDEYhDCSQu4k/zGOQ12IqZ7QGPBJB2WATIER3uWSyuAK4U9hRJod/ghPh3oYY3hsRRby4n5EzsVm4pMkwR/PcZ6QECoKRPjzJROGTwKGvPd1f08SFcGTAGTuSEP3pSUlKDUYjPCnSpHqV8l9DpH/SrZ7fnxPFQutSPYdC64mM/HhL7UmwxPfrf0b/+dgCDUVqjEUOJRATCexlLhXAxgiMAFBTYMKCDNlKHEogmgS5f7uHyIILI2gDkJVhS/PwzqUQRw1ReEVexhWYMjiT9egDkJdhZoMnx5TQhwdRfF1EgHEBaYhqG1QCeFwDEMdRoA4BoshF0cGUCKwDIJ6CH++ZsxQ6jAIYp0WA6/IQzSBwxEMNqiHUFvhy3NKh/EgVoJR4SpIASoLDDunIoZBRYTZM8Qcam2vqQqjzgd/EAOkCCycoC5CdYUshrEdakksQqPeR314SC4wFsFYBnURJmUYy6EfoqLE/Dgqf7aHIID6AjMlqI5Qu00ahSHuEIGoLXFIkHE+ykMgQJLApARfohGMgJCYHwUpM+FbZwZo3pQdId4CBvEab42g3ZxRfSRBqKRQ8tyFssME3Ztq+D2wrmscgc8vBRhMhHBghj+edCE+PhhF2VNHenP4egimQ6jGMJ5DJsTHIZaN2evj+pMNAZUeDMyDYEqEiRiGOeRCxDo4DyPSx/Yn7X+SDqgoh2BahD9f0zD0OIwCEadYtkbCp+NfsjCAP57TEExiMC1CRYaRHQogkigWhZH0eSQX6mlogVkRTI4wD4Y0hyKIVIv5cqR++8Kr8xQqsDqCAyCkKnx9ycGhWCLdYhYeOd+s+IpQL3lcgeRTCX9WjJDOUCEdeh3Gh8i0mFQk/xsLuQwaANGzQjXPBU0JYgiEugxl7yBlQwySKMKo6TLoTw/85E9JAKomwde0HIZBGG0jeIDGsFOGh8GpG/ofTghOcQ4RdeN15QgDnsd4jg0xgsThQEb7LE+xAT6/VEIwY4RwzZrU4TASo6pM8l0r+Isn8DXDOz1jhPjSUfWomkHGGdpIh/k2FJZ8WofD5LXYqwEhoYOTxCG5ffM4tnjS9hdV4Gumd3nmCFUYvjyrQEzWSK1IH8/fj7jTh2zv8ewR5uWQIbFSi4zPz7yyIxVYCEIdhooQORJrwcj7yD9SAiycYCkIKeP9CAfWaEosFSP7U/7QA6gk8DX3m7sUhKRdNsHzix8/4lMsQ6PkYwmu3nN8ga/539rlIFR0qA1RRjE/j+JPIbpmccaAxQksDSFt02m0l3XHozggyMDvWXilnpMIfC3krl4i/Dd5/AJjkIaN1pbTCC7zipALobEBRr0BA9+EyS0MhtChUJ0h+ezh53gSC9cY+tFVdqBFaMD8ysTggAidDIdzGPZ0Ym0aNT7ssxLAZAJ/DQFhSIQJGSpCVJGYsUatj/ecEGDRBIdGqMZQ1yEOUU1iHiCVP82zHsAo/Ze8CA6PUI+hskM2S0Wa5bCjXRbNFyGFd0BzI5gDQkWGcR1SJWpnyVCZcb6d58j+Ys0g8iOYB8LkDoPe1vb8PKjFwYP8+V8iA6xEYD4INRnGd8ihWA1GxidWfxOgzhw+U4IZIUzPMBgiR2K5GHkf8iUFwLoIZoXQzVDiMBVELsVCOPI/VPiFjHgc4a+MCWaGUOLTFwKTMccauUBV/k7VlfnUie6D3G/uUhAKGf76mRSiOsUQnfG/lQhpzpv2flVJsCSEgzrk1q3PdcdLAn5jEVgaQinDXz+VIL7GXy/Wgy/I3+tPBYG/CrmrC0OYgUNRL2dk+ML8jUtgkQjlDjUhCtuq9eML5KcE8FdR93ORCOUMf/1UhfiadLKRszwVf68/dQT+KuxuLhRhiEPdhJh+6J+bPBV+aimwOIEbhP/JN6LY/KkOUWXuX2DoXDpRCmTeGfne4vkjZDP899eAEMdjUe16yWrQf6shWAbCeA6jQazZouZFEi4CaxJYDkI+w3+lvRpViTVhVL4uP6VdmH8rI1gQQm2jErGvUaJOY8tI0ksp/eatBWG4Q2rqfI0aFbjj+QtuZlZw51aEUMEhuYZ9TReFkJP4C58m1HHb1oVQwyFjAPlqIeWnMc6r5p6tDqGKQ9ZWAJPH5KcyTq/phq0RoZJD5p4c05duP0tld2ulCLUcsnfHGb/o+8nqu1XrRajnULJP1fDF2c9Z5X1aNUJNh7Id46PXp7qfutabtHaEyhDFz26Mzp728ww136BLhP9VeKR0GPIUVSZm438A3QuO/XgLv3srQUhwqAwxBUUNmcm/S+3L/J/KBVaFUAWqIuFftUbKSnIct+W4EAZC/E8RCTOnFPcfA2gI9R3Ky9oR2QvvpIzqfhwlwnCIYSvMiulpNDJHdy+OFqEGxLTbxQtoqYRf0FHeh6NGqANx0J05ubQyNS7jaO/B0SPUghhhBqKvMsJ3qHTtRn3/GUJliVEs5hhq18tuPUMYBWLNFjUvkt1yhjA2xKowal8Yu9UMYVKJBWuMcSnsBoMQ/vd4In+txYbupR3PLTk+hIOazRtx5M9qN5MhzFfigCITfTK7hQxhSRJjshziI9iNYwhroFho2M1iCE2i+TOERtH4WRhCo2j8DKFZNH0WhtAsmj5DaBgNn4UhNIumL3uE/2OBhN0q4rCbBwlDaBLNnyE0iebPEBpCs2j6DKFRNH6G0MIwGj5DaBZN36gRmkKzaPqGM2gITaPZM4Sm0ewZQkNoGs3e4Aj/18LCYpBYIzSFFhaDGTSEFhaG0MLCEBpCC4vhEZpCC4uhDBpCC4tMEJpCC4uBDBpCCwtDaGFhCE2hhcWABg2hhUU2CP/5PxYWFgnjH0NoYZEdQlNoYTGEwSZCU2hhMYBBQ2hhkRNCU2hhkd5gG6EptLBIbrCD0BRaWKQ2aAgtLDJDaAotLBIb7CE0hRYWaQ32Ef7zfy0sLCLGPzhCU2hhkdIghNAUWlgkNAgiNIUWFukMwgiNoYVFKoJOhKbQwiKRQSdCU2hhkcagG6ExtLBIQdCL0BRaWCQw6EVoDC0sohPEEBpDC4vIBHGE5tDCIqZAGsJ//vl/FhYWoqD4IiE0iBYWcQCyEJpECwt1fwKEFhYW6mEILSwMoYXFuOP/A/80G3PlchFwAAAAAElFTkSuQmCC",
    "0478": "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",
    "0500": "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",
    "0510": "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",
    "0580": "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",
    "0610": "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",
    "0620": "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",
    "0625": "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",
    "0680": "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",
}

SESSION_ART = {
    "M/J": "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",
    "O/N": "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",
    "F/M": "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",
}

LOGO_PNG = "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"

WATERMARK_PNG = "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AAAAAgAAAAAgAAAAAAACAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAAIAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAAACAAAAACAAAAAAAAIAAAAAIAAAAAAAAgAAAAAgAAAAAAACAAAAACAAAAAAQHn/ALy3sHnixMqjAAAAAElFTkSuQmCC"


# ---------------------------------------------------------------- artwork
# Every picture below is baked in, so the window needs no files beside it and
# no extra packages: tkinter reads PNG on its own.
_PHOTOS = {}
ART_BASE = (900, 474)
ART_SIZES = tuple((ART_BASE[0] // f, ART_BASE[1] // f) for f in range(1, 7))
SESSION_BASE = (1080, 348)
SESSION_SIZES = tuple((SESSION_BASE[0] // f, SESSION_BASE[1] // f) for f in range(2, 6))


def _photo(key, data, factor=1):
    """One picture per key and scale, kept alive for as long as the app runs."""
    cache_key = (key, factor)
    photo = _PHOTOS.get(cache_key)
    if photo is not None:
        return photo
    try:
        photo = tk.PhotoImage(data=data)
        if factor > 1:
            photo = photo.subsample(factor, factor)
    except Exception:
        return None
    _PHOTOS[cache_key] = photo
    return photo


def card_photo(key, target_width):
    """The card picture for a subject or a session, at the nearest whole step."""
    key = str(key)
    if key in SUBJECT_ART:
        data, base = SUBJECT_ART[key], ART_BASE[0]
    elif key in SESSION_ART:
        data, base = SESSION_ART[key], SESSION_BASE[0]
    else:
        return None
    factor = int(round(base / float(max(60, target_width))))
    return _photo("card-" + key, data, max(1, min(8, factor)))


def logo_photo(target):
    factor = int(round(256.0 / float(max(16, target))))
    return _photo("logo", LOGO_PNG, max(1, min(8, factor)))


def watermark_photo(target):
    factor = int(round(1024.0 / float(max(64, target))))
    return _photo("watermark", WATERMARK_PNG, max(1, min(8, factor)))


def glass_tile(canvas, x, y, size, top, bottom, glyph="", radius=None):
    """A glassy rounded square: gradient, a light gloss, a rim, and a shadow."""
    radius = radius if radius is not None else max(6, int(size * 0.24))
    # the shadow sits a couple of pixels lower, so the square looks raised
    rounded_rect(canvas, x + 1, y + 3, x + size + 1, y + size + 3, radius,
                 "#DCE5EB", "", 0)
    bands = 14
    step = (size - 2.0) / bands
    for band in range(bands):
        band_top = y + 1 + band * step
        colour = mix(top, bottom, band / float(bands - 1))
        if band in (0, bands - 1):
            rounded_rect(canvas, x + 1, y + 1, x + size - 1, y + size - 1,
                         radius, colour, "", 0)
            continue
        inset = radius * 0.55
        canvas.create_rectangle(x + 1 + inset, band_top, x + size - 1 - inset,
                                band_top + step + 0.6, fill=colour, outline="")
    # gloss: a soft highlight band across the top, the way glass catches light
    rounded_rect(canvas, x + size * 0.14, y + size * 0.10, x + size * 0.86,
                 y + size * 0.40, max(4, int(size * 0.13)),
                 mix(top, "#FFFFFF", 0.30), "", 0)
    rounded_rect(canvas, x + size * 0.26, y + size * 0.15, x + size * 0.74,
                 y + size * 0.26, max(3, int(size * 0.09)),
                 mix(top, "#FFFFFF", 0.55), "", 0)
    # rim
    rounded_rect(canvas, x + 1, y + 1, x + size - 1, y + size - 1, radius, "",
                 mix(bottom, "#FFFFFF", 0.45), 1)
    if glyph:
        draw_glyph(canvas, x + size / 2.0, y + size * 0.58, size * 0.46, glyph,
                   "#FFFFFF")


def draw_glyph(canvas, cx, cy, size, name, colour):
    """A small white symbol drawn with canvas shapes: no font, no image files."""
    half = size / 2.0
    if name == "code":
        canvas.create_text(cx, cy, text="</>", fill=colour,
                           font=("DejaVu Sans Mono", max(8, int(size * 0.62)), "bold"))
    elif name == "math":
        canvas.create_text(cx, cy, text="\u03a3", fill=colour,
                           font=("DejaVu Sans", max(9, int(size * 0.85)), "bold"))
    elif name == "chip":
        canvas.create_rectangle(cx - half * 0.62, cy - half * 0.62, cx + half * 0.62,
                                cy + half * 0.62, outline=colour, width=max(1, size * 0.09))
        for k in (-0.3, 0.3):
            canvas.create_line(cx + k * size, cy - half * 0.95, cx + k * size,
                               cy - half * 0.62, fill=colour, width=max(1, size * 0.07))
            canvas.create_line(cx + k * size, cy + half * 0.62, cx + k * size,
                               cy + half * 0.95, fill=colour, width=max(1, size * 0.07))
            canvas.create_line(cx - half * 0.95, cy + k * size, cx - half * 0.62,
                               cy + k * size, fill=colour, width=max(1, size * 0.07))
            canvas.create_line(cx + half * 0.62, cy + k * size, cx + half * 0.95,
                               cy + k * size, fill=colour, width=max(1, size * 0.07))
    elif name == "chart":
        for index, height in enumerate((0.45, 0.8, 0.6)):
            left = cx - half * 0.8 + index * half * 0.62
            canvas.create_rectangle(left, cy + half * 0.7 - size * height * 0.7,
                                    left + half * 0.42, cy + half * 0.7,
                                    fill=colour, outline="")
        canvas.create_line(cx - half * 0.9, cy + half * 0.78, cx + half * 0.9,
                           cy + half * 0.78, fill=colour, width=max(1, size * 0.08))
    elif name == "coin":
        canvas.create_oval(cx - half * 0.85, cy - half * 0.85, cx + half * 0.85,
                           cy + half * 0.85, outline=colour, width=max(1, size * 0.1))
        canvas.create_text(cx, cy, text="\u00a3", fill=colour,
                           font=("DejaVu Sans", max(8, int(size * 0.7)), "bold"))
    elif name == "plane":
        canvas.create_polygon(cx, cy - half * 0.95, cx + half * 0.95, cy + half * 0.55,
                              cx, cy + half * 0.2, cx - half * 0.95, cy + half * 0.55,
                              fill=colour, outline="")
    elif name == "book":
        canvas.create_rectangle(cx - half * 0.85, cy - half * 0.7, cx - half * 0.05,
                                cy + half * 0.75, outline=colour, width=max(1, size * 0.08))
        canvas.create_rectangle(cx + half * 0.05, cy - half * 0.7, cx + half * 0.85,
                                cy + half * 0.75, outline=colour, width=max(1, size * 0.08))
        canvas.create_line(cx, cy - half * 0.7, cx, cy + half * 0.75, fill=colour,
                           width=max(1, size * 0.08))
    elif name == "mic":
        canvas.create_rectangle(cx - half * 0.3, cy - half * 0.95, cx + half * 0.3,
                                cy + half * 0.25, outline=colour, width=max(1, size * 0.09))
        canvas.create_arc(cx - half * 0.6, cy - half * 0.35, cx + half * 0.6,
                          cy + half * 0.75, start=180, extent=180, style="arc",
                          outline=colour, width=max(1, size * 0.08))
        canvas.create_line(cx, cy + half * 0.7, cx, cy + half * 0.95, fill=colour,
                           width=max(1, size * 0.08))
    elif name == "leaf":
        canvas.create_polygon(cx, cy - half * 0.95, cx + half * 0.85, cy - half * 0.1,
                              cx, cy + half * 0.95, cx - half * 0.85, cy - half * 0.1,
                              fill=colour, outline="")
        canvas.create_line(cx, cy - half * 0.8, cx, cy + half * 0.85, fill=mix(colour, "#2E9E63", 0.55),
                           width=max(1, size * 0.07))
    elif name == "flask":
        canvas.create_polygon(cx - half * 0.28, cy - half * 0.95, cx + half * 0.28,
                              cy - half * 0.95, cx + half * 0.28, cy - half * 0.15,
                              cx + half * 0.9, cy + half * 0.9, cx - half * 0.9,
                              cy + half * 0.9, cx - half * 0.28, cy - half * 0.15,
                              outline=colour, width=max(1, size * 0.08), fill="")
        canvas.create_oval(cx - half * 0.3, cy + half * 0.25, cx + half * 0.05,
                           cy + half * 0.6, fill=colour, outline="")
    elif name == "atom":
        canvas.create_oval(cx - half * 0.22, cy - half * 0.22, cx + half * 0.22,
                           cy + half * 0.22, fill=colour, outline="")
        for dx, dy in ((1, 0), (-1, 0)):
            canvas.create_oval(cx - half * 0.95 * abs(dx) - half * 0.25 * abs(dy),
                               cy - half * 0.42, cx + half * 0.95 * abs(dx) + half * 0.25 * abs(dy),
                               cy + half * 0.42, outline=colour, width=max(1, size * 0.06))
        canvas.create_oval(cx - half * 0.42, cy - half * 0.95, cx + half * 0.42,
                           cy + half * 0.95, outline=colour, width=max(1, size * 0.06))
    elif name == "calendar":
        canvas.create_rectangle(cx - half * 0.85, cy - half * 0.7, cx + half * 0.85,
                                cy + half * 0.85, outline=colour,
                                width=max(1, size * 0.08))
        canvas.create_line(cx - half * 0.85, cy - half * 0.25, cx + half * 0.85,
                           cy - half * 0.25, fill=colour, width=max(1, size * 0.08))
        for k in (-0.45, 0.45):
            canvas.create_line(cx + k * size, cy - half * 0.95, cx + k * size,
                               cy - half * 0.55, fill=colour, width=max(1, size * 0.09))
    elif name == "doc":
        canvas.create_polygon(cx - half * 0.7, cy - half * 0.9, cx + half * 0.35,
                              cy - half * 0.9, cx + half * 0.75, cy - half * 0.45,
                              cx + half * 0.75, cy + half * 0.9, cx - half * 0.7,
                              cy + half * 0.9, fill="", outline=colour,
                              width=max(1, size * 0.08))
        for row in (-0.35, 0.0, 0.35):
            canvas.create_line(cx - half * 0.45, cy + row * size, cx + half * 0.45,
                               cy + row * size, fill=colour,
                               width=max(1, size * 0.06))
    elif name == "globe":
        canvas.create_oval(cx - half * 0.9, cy - half * 0.9, cx + half * 0.9,
                           cy + half * 0.9, outline=colour, width=max(1, size * 0.08))
        canvas.create_oval(cx - half * 0.38, cy - half * 0.9, cx + half * 0.38,
                           cy + half * 0.9, outline=colour, width=max(1, size * 0.06))
        canvas.create_line(cx - half * 0.9, cy, cx + half * 0.9, cy, fill=colour,
                           width=max(1, size * 0.06))


def glyph_for_subject(code):
    return SUBJECT_GLYPHS.get(str(code), "book")


class TileButton(tk.Canvas):
    """A big card for one choice: the year, the session, the paper."""

    def __init__(self, parent, text, command=None, height=66, min_width=150,
                 font=None, sub="", icon="", hue=None, art=None):
        self.text = text
        self.sub = sub
        self.icon = icon
        self.art = art
        self.hue = hue or GLASS[0]
        self.command = command
        self._font = font or ("TkDefaultFont", 11)
        self._dead = False
        self._active = False
        self._hover = False
        super().__init__(parent, width=min_width, height=height, bg=parent["bg"],
                         highlightthickness=0, bd=0, cursor="hand2")
        self.bind("<Configure>", lambda event: self._paint())
        self.bind("<Enter>", lambda event: self._set_hover(True))
        self.bind("<Leave>", lambda event: self._set_hover(False))
        self.bind("<Button-1>", lambda event: self._click())
        self._paint()

    def _set_hover(self, on):
        if self._dead:
            return
        if on:
            previous = HOVERED[0]
            if previous is not None and previous is not self:
                previous.clear_hover()      # one lit card at a time, never two
            HOVERED[0] = self
        elif HOVERED[0] is self:
            HOVERED[0] = None
        self._hover = bool(on)
        self._fade(1.0 if on else 0.0)

    def clear_hover(self):
        """Back to plain white, whatever the mouse did on its way out."""
        self._hover = False
        if HOVERED[0] is self:
            HOVERED[0] = None
        self._fade(0.0)

    def _fade(self, target):
        """Light the card up over a few frames, and let it cool down again."""
        self._target = float(target)
        if getattr(self, "_fading", False):
            return
        self._fading = True
        self._tick()

    def _tick(self):
        if not self.winfo_exists():
            return
        target = getattr(self, "_target", 0.0)
        level = getattr(self, "_level", 0.0)
        if abs(target - level) <= 0.2:
            self._level = target
            self._fading = False
            self._paint()
            return
        self._level = round(level + (0.2 if target > level else -0.2), 2)
        self._paint()
        try:
            self.after(18, self._tick)
        except Exception:
            self._fading = False

    def set_dead(self, dead):
        """Tried before and nothing was there: grey, and it stays grey."""
        self._dead = bool(dead)
        self.configure(cursor="arrow" if self._dead else "hand2")
        self._paint()

    def set_active(self, active):
        self._active = bool(active)
        self._paint()

    def destroy(self):
        if HOVERED[0] is self:
            HOVERED[0] = None
        super().destroy()

    def play_reveal(self, delay=0):
        """A card arriving: washed out and a little low, then it settles."""
        if self.art:
            return                       # a picture cannot be washed out on a canvas
        self._reveal = 0.0
        self._paint()

        def tick():
            if not self.winfo_exists():
                return
            self._reveal = min(1.0, getattr(self, "_reveal", 0.0) + 0.18)
            self._paint()
            if self._reveal < 1.0:
                self.after(16, tick)

        self.after(max(0, delay), tick)

    def flash(self):
        """A quick pulse, so a pick is felt as well as seen."""
        self._fade(1.0)
        self.after(130, lambda: None if self._hover else self._fade(0.0))

    def _draw_tick(self, width, height):
        """A small tick in the corner of the card he actually picked."""
        cx = width - 20
        cy = 20
        self.create_oval(cx - 9, cy - 9, cx + 9, cy + 9, fill=ACCENT, outline="")
        self.create_line(cx - 4.2, cy + 0.2, cx - 1.2, cy + 3.4, cx + 4.4, cy - 3.6,
                         fill="#FFFFFF", width=2.2, capstyle="round",
                         joinstyle="round")

    def _click(self):
        if not self._dead and self.command:
            self.command()

    def _paint(self):
        self.delete("all")
        width = max(self.winfo_width(), self.winfo_reqwidth())
        height = max(self.winfo_height(), self.winfo_reqheight())
        level = getattr(self, "_level", 0.0)
        art = card_photo(self.art, width) if self.art else None
        reveal = getattr(self, "_reveal", 1.0)
        if self._dead:
            fill, line, fore = "#F1F4F6", "#DFE6EC", "#A9B4BE"
        elif self._active:
            # the chosen card: deeper teal and a heavier edge, so it never reads
            # as a card the mouse happens to be over
            fill, line, fore = ACCENT_PICK, ACCENT, ACCENT_DK
        else:
            fill = mix("#FFFFFF", "#E9F6F4", level)
            line = mix(LINE, ACCENT, level)
            fore = mix(INK, ACCENT_DK, level)
        lift = 0.0
        if reveal < 1.0 and art is None:
            lift = (1.0 - reveal) * 12.0
            fill = mix(PANEL, fill, reveal)
            line = mix(PANEL, line, reveal)
            fore = mix(PANEL, fore, reveal)
        rounded_rect(self, 3.5, 5.5, width - 1.5, height - 0.5, 10,
                     mix(PANEL, "#0F2A3D", 0.07), "", 0)
        if level > 0 and not self._dead and not self._active:
            # the halo: two faint rings just outside the card, so it looks lit
            rounded_rect(self, 0.5, 0.5, width - 0.5, height - 0.5, 12, "",
                         mix(PANEL, ACCENT, 0.10 * level), 2)
            rounded_rect(self, 1.2, 1.2, width - 1.2, height - 1.2, 11, "",
                         mix(PANEL, ACCENT, 0.22 * level), 1)
        if art is not None:
            # the card is a picture: the picture carries the glass and the light,
            # and the words stay on top so they follow the language and the size
            self.create_image(0, 0, image=art, anchor="nw")
            if self._dead:
                rounded_rect(self, 2.5, 2.5, width - 2.5, height - 2.5, 9,
                             "#F1F4F6", "#DFE6EC", 1)
            elif self._active:
                rounded_rect(self, 2.5, 2.5, width - 2.5, height - 2.5, 9, "",
                             ACCENT, 2.6)
            elif level > 0:
                rounded_rect(self, 2.5, 2.5, width - 2.5, height - 2.5, 9, "",
                             mix(ACCENT, ACCENT_DK, 0.25), 1.4)
        else:
            rounded_rect(self, 2.5, 2.5, width - 2.5, height - 2.5, 9, fill, line,
                         2.2 if self._active else 1 + 0.7 * level)
        if self._active:
            self._draw_tick(width, height)
        inner = max(40, width - 24)
        top_edge = 6.0
        bottom_edge = height - 10.0
        icon_size = 0
        if self.icon:
            icon_size = max(20, min(int(height * 0.42), int(width * 0.34), 64))
            room = 26 if self.sub else 18
            if icon_size + room > height - 8:
                icon_size = max(0, int(height - 8 - room))
            if icon_size < 18:
                icon_size = 0            # a card this short shows words only
        wide = art is not None and not self.sub and width > height * 1.5
        text_top = top_edge
        text_left = 0.0
        text_width = inner
        if wide:
            # a short wide card: the mark on the left, the words beside it
            icon_size = max(0, min(int(height * 0.52), 64))
            draw_glyph(self, height * 0.52, height / 2.0, icon_size * 0.95,
                       self.icon, "#FFFFFF")
            text_left = height * 0.92
            text_width = max(40, width - text_left - 16)
            base_size = min(int(self._font[1]), max(9, int(height * 0.30)))
        else:
            icon_size = 0
            if self.icon:
                icon_size = max(20, min(int(height * 0.42), int(width * 0.34), 64))
                room = 26 if self.sub else 18
                if icon_size + room > height - 8:
                    icon_size = max(0, int(height - 8 - room))
                if icon_size < 18:
                    icon_size = 0
            if icon_size:
                if art is not None:
                    draw_glyph(self, width / 2.0, top_edge + icon_size * 0.60,
                               icon_size * 0.95, self.icon, "#FFFFFF")
                else:
                    glass_tile(self, (width - icon_size) / 2.0, top_edge + lift,
                               icon_size, self.hue[0], self.hue[1], self.icon)
                text_top = top_edge + icon_size + 4
            lines = 2.9 if self.sub else 1.5
            max_size = int((bottom_edge - text_top) / lines)
            base_size = min(int(self._font[1]), max(9, max_size))
        font_in = (self._font[0], base_size) + tuple(self._font[2:])
        text, font = fit_text(self.text, font_in, text_width)
        # on a picture the words go white, with a shadow so they hold up on any
        # colour the picture happens to have under them
        shadow = mix(self.hue[1], "#08171F", 0.62) if art is not None else None
        if art is not None:
            fore, sub_fore = "#FFFFFF", "#E6F5F3"
        else:
            sub_fore = mix(MUTED, ACCENT_DK, level * 0.5)
        if wide:
            centre = height / 2.0
            if shadow:
                self.create_text(text_left + text_width / 2.0, centre + 1.4,
                                 text=text, fill=shadow, font=font)
            self.create_text(text_left + text_width / 2.0, centre, text=text,
                             fill=fore, font=font)
        elif self.sub:
            nominal = (self._font[0], max(9, int(font[1]) - 5))
            if art is not None:
                rows, sub_font = wrap_fit(self.sub, nominal, inner, max_lines=2,
                                          floor=8)
            else:
                one, sub_font = fit_text(self.sub, nominal, inner,
                                         floor=nominal[1])
                rows = [one]
            step = int(sub_font[1] * 1.30)
            last_cy = bottom_edge - step * 0.62 + lift
            first_cy = last_cy - step * (len(rows) - 1)
            main_cy = first_cy - step * 0.78 - base_size * 0.42
            for position, row in enumerate(rows):
                cy = first_cy + step * position
                if shadow:
                    self.create_text(width / 2.0, cy + 1.4, text=row,
                                     fill=shadow, font=sub_font)
                self.create_text(width / 2.0, cy, text=row, fill=sub_fore,
                                 font=sub_font)
            if shadow:
                self.create_text(width / 2.0, main_cy + 1.6, text=text,
                                 fill=shadow, font=font)
            self.create_text(width / 2.0, main_cy, text=text, fill=fore, font=font)
        else:
            centre = (text_top + bottom_edge) / 2.0 + lift
            if shadow:
                self.create_text(width / 2.0, centre + 1.6, text=text,
                                 fill=shadow, font=font)
            self.create_text(width / 2.0, centre, text=text, fill=fore, font=font)


class TileScroll(tk.Frame):
    """A grid of cards that scrolls instead of cutting the last row off."""

    def __init__(self, parent, tile_width=210, pad=8, bg=PANEL):
        super().__init__(parent, bg=bg)
        self.tile_width = tile_width
        self.pad = pad
        self.tiles = []
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0,
                                takefocus=1)
        self.bar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.pack(side=side_start(), fill="both", expand=True)
        self.bar.pack(side=side_end(), fill="y")
        self.inner = tk.Frame(self.canvas, bg=bg)
        self.window = self.canvas.create_window(0, 0, window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.bar.set)
        self.canvas.bind("<Configure>", self._resized)
        self.bind("<Configure>", self._resized)
        self.canvas.bind("<MouseWheel>", self._wheel)
        for name, amount, unit in (("<Button-4>", -1, "units"),
                                   ("<Button-5>", 1, "units"),
                                   ("<Up>", -1, "units"), ("<Down>", 1, "units"),
                                   ("<Prior>", -1, "pages"), ("<Next>", 1, "pages")):
            self.canvas.bind(name, lambda event, a=amount, u=unit:
                             self.canvas.yview_scroll(a, u))
        self.canvas.bind("<Enter>", lambda event: self.canvas.focus_set())
        self.canvas.bind("<Leave>", lambda event: self.clear_hovers(), add="+")
        self.bind("<Leave>", lambda event: self.clear_hovers(), add="+")

    def clear_hovers(self):
        for tile in list(self.tiles):
            if getattr(tile, "_hover", False) or getattr(tile, "_level", 0):
                tile.clear_hover()

    def add(self, tile):
        try:
            tile._base_h = int(tile.cget("height"))
        except Exception:
            tile._base_h = 70
        self.tiles.append(tile)
        return tile

    def _wheel(self, event):
        self.canvas.yview_scroll(-1 if getattr(event, "delta", 0) > 0 else 1, "units")

    def _resized(self, _event=None):
        self.after(10, self.layout)

    def layout(self, tries=0):
        width = self.canvas.winfo_width()
        height = self.canvas.winfo_height()
        if width < 80 or height < 60:
            if tries < 6:                 # the canvas has no size yet
                self.after(60, lambda: self.layout(tries + 1))
            return
        usable = max(1, width - 2 * self.pad)
        columns = max(1, int(usable // (self.tile_width + self.pad)))
        rows = max(1, (len(self.tiles) + columns - 1) // columns)
        natural = max([getattr(tile, "_base_h", 70) for tile in self.tiles] or [70])
        # the cards grow to fill the panel, but never past 1.6x their design height
        room = height - 2 * self.pad - rows * self.pad
        row_h = natural
        if room > rows * natural:
            row_h = int(min(natural * 1.6, room // rows))
        top = 0
        block = rows * row_h + rows * self.pad
        if block < height - 2 * self.pad:
            top = (height - 2 * self.pad - block) // 2   # few cards: sit in the middle
        self.inner.rowconfigure(0, minsize=top)
        for index, tile in enumerate(self.tiles):
            tile.configure(height=row_h)
            tile.grid(row=index // columns + 1, column=index % columns,
                      padx=self.pad // 2, pady=self.pad // 2, sticky="nsew")
        for row in range(rows):
            self.inner.rowconfigure(row + 1, minsize=row_h + self.pad, weight=0)
        for column in range(columns):
            self.inner.columnconfigure(column, weight=1, uniform="tile")
        self.canvas.itemconfigure(self.window, width=width)
        self.update_idletasks()
        # the scrollable area ends at the last card, never past it
        bottom = 1
        for tile in self.tiles:
            try:
                bottom = max(bottom, tile.winfo_y() + tile.winfo_height()
                             + self.pad // 2)
            except Exception:
                pass
        self.canvas.configure(scrollregion=(0, 0, width, bottom))
        needed = bottom > self.canvas.winfo_height() + 6
        if needed != getattr(self, "_bar_shown", None):
            self._bar_shown = needed
            if needed:
                self.bar.pack(side=side_end(), fill="y")
            else:
                self.bar.pack_forget()
            self.after(10, lambda: self.layout(tries + 1))
        if getattr(self, "_columns", None) != columns:
            self._columns = columns
            self.canvas.yview_moveto(0)     # a new shape starts at the top


class TileGrid(tk.Frame):
    """A fixed set of cards that all fit at once: no scrollbar, ever.

    The number of columns and the size of each card are worked out from the
    space the panel actually has, so every card is on screen at every size.
    """

    def __init__(self, parent, pad=10, bg=PANEL, max_ratio=1.25, snap=None,
                 rows_hint=None, min_columns=1, max_columns=12):
        super().__init__(parent, bg=bg)
        self.pad = pad
        self.max_ratio = max_ratio
        self.snap = snap
        self.rows_hint = rows_hint
        self.min_columns = min_columns
        self.max_columns = max_columns
        self.tiles = []
        self.bind("<Configure>", lambda event: self.after(8, self.layout))

    def add(self, tile):
        self.tiles.append(tile)
        return tile

    def layout(self, tries=0):
        width = self.winfo_width()
        height = self.winfo_height()
        if width < 80 or height < 60:
            if tries < 6:
                self.after(60, lambda: self.layout(tries + 1))
            return
        count = len(self.tiles)
        if not count:
            return
        if self.rows_hint:
            # a set he can count: four rows, as many columns as they need
            columns = int(math.ceil(count / float(self.rows_hint)))
            columns = max(1, min(count, columns))
            rows = (count + columns - 1) // columns
            best = (0, columns, rows, width / float(columns),
                    height / float(rows))
        else:
            best = None
            for columns in range(max(1, self.min_columns),
                                 min(count, self.max_columns) + 1):
                rows = (count + columns - 1) // columns
                cell_w = (width - self.pad * (columns + 1)) / float(columns)
                cell_h = (height - self.pad * (rows + 1)) / float(rows)
                if self.snap:
                    # what matters is the card that ends up on screen
                    fit = None
                    for size in sorted(self.snap, key=lambda item: -item[0]):
                        if size[0] <= cell_w + 1 and size[1] <= cell_h + 1:
                            fit = size
                            break
                    if fit is None:
                        fit = min(self.snap, key=lambda item: item[0])
                    block_w, block_h = columns * fit[0], rows * fit[1]
                    area = float(fit[0] * fit[1])
                else:
                    block_w, block_h = columns * cell_w, rows * cell_h
                    area = cell_w * cell_h
                ratio = max(block_w / block_h, block_h / block_w)
                panel = max(width / float(height), height / float(width))
                waste = columns * rows - count
                score = abs(ratio - panel) + waste * 0.35 - 0.10 * math.log(
                    max(1.0, area) / 100000.0)
                if best is None or score < best[0]:
                    best = (score, columns, rows, cell_w, cell_h)
        _, columns, rows, cell_w, cell_h = best
        self._columns = columns
        pad = self.pad
        cell_w = (width - pad * (columns + 1)) / float(columns)
        cell_h = (height - pad * (rows + 1)) / float(rows)
        cell_h = min(cell_h, cell_w * self.max_ratio)
        block = rows * cell_h + pad * (rows + 1)
        top = max(0, int((height - block) / 2))
        self.rowconfigure(0, minsize=top)
        tile_w, tile_h, stretch = int(cell_w), int(cell_h), "nsew"
        if self.snap:
            fit = None
            for size in sorted(self.snap, key=lambda item: -item[0]):
                if size[0] <= cell_w + 1 and size[1] <= cell_h + 1:
                    fit = size
                    break
            if fit is None:
                fit = min(self.snap, key=lambda item: item[0])
            tile_w, tile_h, stretch = fit[0], fit[1], ""
        for index, tile in enumerate(self.tiles):
            tile.configure(width=max(80, tile_w), height=max(46, tile_h))
            tile.grid(row=index // columns + 1, column=index % columns,
                      padx=pad // 2, pady=pad // 2, sticky=stretch)
        for column in range(columns):
            self.columnconfigure(column, weight=1, uniform="fit")
        for row in range(rows):
            self.rowconfigure(row + 1, minsize=int(cell_h), weight=0)


def reflow(container, tiles, tile_width, pad=8):
    """As many cards in a row as the width allows, and no more."""
    try:
        width = container.winfo_width()
    except Exception:
        return
    if width < 40:
        return
    columns = max(1, int((width + pad) // (tile_width + pad)))
    for index, tile in enumerate(tiles):
        tile.grid(row=index // columns, column=index % columns,
                  padx=pad // 2, pady=pad // 2, sticky="nsew")
    for column in range(columns):
        container.columnconfigure(column, weight=1, uniform="tile")


class StepItem(tk.Frame):
    """One numbered step in the sidebar."""

    def __init__(self, parent, number, label, family, command):
        super().__init__(parent, bg=SIDEBAR, cursor="hand2", height=42)
        self.pack_propagate(False)
        self.family = family
        self.number = number
        self.command = command
        self.active = False
        self.done = False
        self.enabled = False
        self.mark = tk.Frame(self, bg=SIDEBAR, width=3)
        self.mark.pack(side=side_start(), fill="y")
        self.badge = tk.Canvas(self, width=24, height=24, bg=SIDEBAR,
                               highlightthickness=0)
        self.badge.pack(side=side_start(), padx=gap(12, 10))
        self.label = tk.Label(self, text=T(label), bg=SIDEBAR, fg=SIDE_TEXT,
                              anchor=text_anchor(), font=(family, 13))
        self.label.pack(side=side_start(), fill="both", expand=True)
        for widget in (self, self.badge, self.label, self.mark):
            widget.bind("<Button-1>", lambda event: self.command())
            widget.bind("<Enter>", self._enter)
            widget.bind("<Leave>", self._leave)
        self._paint()

    def _paint(self, bg=None, fore=None):
        bg = bg or (ACCENT if self.active else SIDEBAR)
        if fore is None:
            if self.active:
                fore = "#FFFFFF"
            elif self.enabled:
                fore = SIDE_TEXT
            else:
                fore = "#59636F"
        self.configure(bg=bg)
        self.badge.configure(bg=bg)
        self.label.configure(bg=bg, fg=fore,
                             font=(self.family, 13,
                                   "bold" if self.active else "normal"))
        self.mark.configure(bg=("#FFFFFF" if self.active else bg))
        self.badge.delete("all")
        if self.done and not self.active:
            self.badge.create_oval(2, 2, 22, 22, outline="", fill=GO)
            draw_icon(self.badge, "check", "#FFFFFF", 24)
        else:
            self.badge.create_oval(2, 2, 22, 22, outline=fore, width=1.4)
            self.badge.create_text(12, 12, text=str(self.number), fill=fore,
                                   font=(self.family, 9, "bold"))

    def _enter(self, _event=None):
        if not self.active and self.enabled:
            self._paint(SIDE_HOVER, "#FFFFFF")

    def _leave(self, _event=None):
        if not self.active:
            self._paint()

    def set_state(self, active=False, done=False, enabled=False):
        self.active = bool(active)
        self.done = bool(done)
        self.enabled = bool(enabled)
        self._paint()


class App(tk.Tk):
    """Six steps, one at a time: subject, year, paper, questions, answers, generate."""

    STEPS = ("Subject", "Year", "Paper", "Questions", "Answers", "Generate")
    TITLES = (
        ("Subject", "Choose the subject the pack is built from."),
        ("Year", "Pick the year and the session. Only that one is checked."),
        ("Paper", "Pick the paper."),
        ("Questions", "Tick the questions from the list, or type their numbers."),
        ("Answers", "The mark scheme, and where the two PDFs go."),
        ("Generate", "One button writes the two PDFs."),
    )

    def __init__(self, engine, engine_path):
        super().__init__()
        self.engine = engine
        self.engine_path = engine_path
        self.cache = app_cache_dir()
        try:
            self.cache.mkdir(parents=True, exist_ok=True)
        except OSError:
            self.cache = engine.default_cache_dir()
        self._bring_old_papers(engine)
        self._preview_env()
        self.kept_path = self.cache / "kept.json"
        self.kept_tags = self._load_kept()
        self.cache_warned = False
        self.preview_cache = {}
        self.preview_token = 0
        self.preview_wanted = False
        self.preview_panel = None
        self.fetching_paper = False
        self.avail = engine.Availability(self.cache, say=self._say)
        self.events = queue.Queue()
        self.busy = False
        self.step = 0
        self.max_step = 0
        self.token = 0
        self.lang = load_language()
        set_language_globals(self.lang)

        self.subject = tk.StringVar(value="")
        self.year = tk.StringVar(value="")
        self.session = tk.StringVar(value="")
        self.paper = tk.StringVar(value="")
        self.q_text = tk.StringVar(value="")
        self.include_ms = tk.BooleanVar(value=True)
        self.outdir = tk.StringVar(value=str(HERE))

        self.years = []            # every year the subject has, newest first
        self.years_for = None      # the subject those years belong to
        self.papers_for = None     # (subject, year) the paper lists belong to
        self.paper_parts = {}      # question -> its part letters
        self.paper_subs = {}       # question -> {letter: [romans]}
        self.papers = {}           # session code -> paper codes that exist
        self.paper_key = None      # (subject, year, session, paper) the questions belong to
        self.paper_info = None
        self.paper_items = []      # every (question, part) this paper can offer
        self.chosen = []           # the (question, part) he picked
        self.q_error = ""
        self.loading = False
        self.status = ""
        self.wait_text = ""
        self.dead_combos = set()   # (year, session) that had no papers
        self.dead_papers = set()   # (year, session, paper) that could not be read
        self.status_key = None
        self.status_args = ()
        self.status_fg = MUTED
        self.log_lines = []
        self.result = None
        self.last_error = ""
        self.missing = tk.StringVar(value="")

        self.title("%s  -  v%s" % (APP_TITLE, APP_VERSION))
        self.geometry("1060x740")
        self.minsize(860, 600)
        self.configure(bg=BG)
        HOVERED[0] = None
        self.bind_all("<Motion>", self._hover_watch, add="+")
        self.bind_all("<Leave>", lambda event: self._clear_hovers(), add="+")
        self.base_font = pick_font(self, ("Dubai", "Noto Naskh Arabic",
                                          "IBM Plex Sans Arabic", "Segoe UI",
                                          "DejaVu Sans", "Helvetica"),
                                   "TkDefaultFont")
        self.latin_font = pick_font(self, ("Segoe UI Variable Display",
                                           "Segoe UI Semibold", "Segoe UI",
                                           "Calibri", "DejaVu Sans"),
                                    "TkDefaultFont")
        self.mono_font = pick_font(self, ("Consolas", "Cascadia Mono", "DejaVu Sans Mono",
                                          "Courier New"), "TkFixedFont")
        global NATIVE_RTL
        NATIVE_RTL = detect_native_rtl(self.ui_family())

        self._build()
        self._remember()
        self._render()
        self._refresh_cache_label()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(120, self._drain)
        self.bind("<Configure>", self._on_resize)

    # ------------------------------------------------------------ shell
    def _build(self):
        self.side = tk.Frame(self, bg=SIDEBAR, width=220)
        self.side.pack(side=side_start(), fill="y")
        self.side.pack_propagate(False)

        brand = tk.Frame(self.side, bg=SIDEBAR, height=86)
        brand.pack(fill="x")
        brand.pack_propagate(False)
        logo = tk.Canvas(brand, width=26, height=26, bg=SIDEBAR, highlightthickness=0)
        logo.pack(side=side_start(), padx=gap(16, 10), pady=(22, 0))
        draw_icon(logo, "book", "#FFFFFF", 26)
        words = tk.Frame(brand, bg=SIDEBAR)
        words.pack(side=side_start(), pady=(22, 0))
        tk.Label(words, text=APP_TITLE, bg=SIDEBAR, fg="#FFFFFF",
                 font=self.f(12, "bold"), anchor="w").pack(fill="x")
        tk.Label(words, text=T("Cambridge past papers"), bg=SIDEBAR, fg=SIDE_TEXT,
                 font=self.f(8), anchor="w", wraplength=170,
                 justify="left").pack(fill="x")

        self.step_items = []
        for index, name in enumerate(self.STEPS):
            item = StepItem(self.side, index + 1, name, self.ui_family(),
                            lambda i=index: self._jump(i))
            item.pack(fill="x")
            self.step_items.append(item)

        foot = tk.Frame(self.side, bg=SIDEBAR)
        foot.pack(side="bottom", fill="x", pady=14)
        self.cache_label = tk.Label(foot, text="", bg=SIDEBAR, fg="#7C8A97",
                                    font=self.f(8),
                                    anchor=text_anchor(), cursor="hand2",
                                    justify=text_justify(), wraplength=168)
        self.cache_label.pack(fill="x", padx=16, pady=(0, 4))
        self.cache_label.bind("<Button-1>", lambda event: self._cache_dialog())
        version = "engine v%s" % getattr(self.engine, "VERSION", "6.9")
        tk.Label(foot, text=version, bg=SIDEBAR, fg="#6C7A89",
                 font=self.f(8), anchor="w").pack(fill="x", padx=16)

        right = tk.Frame(self, bg=BG)
        right.pack(side=side_start(), fill="both", expand=True)

        head = tk.Frame(right, bg=BG)
        head.pack(fill="x", padx=24, pady=(20, 6))
        mark = logo_photo(54)
        if mark is not None:
            slot = tk.Canvas(head, width=mark.width(), height=mark.height(), bg=BG,
                             highlightthickness=0, bd=0)
            slot.create_image(mark.width() / 2.0, mark.height() / 2.0, image=mark)
            slot.mark = mark
            slot.pack(side=side_start(), padx=gap(0, 12))
        titles = tk.Frame(head, bg=BG)
        titles.pack(side=side_start(), fill="x", expand=True)
        self.title_label = tk.Label(titles, text="", bg=BG, fg=INK,
                                    font=self.f(17, "bold"),
                                    anchor=text_anchor())
        self.title_label.pack(fill="x")
        self.subtitle_label = tk.Label(titles, text="", bg=BG, fg=MUTED,
                                       anchor=text_anchor(), justify=text_justify(),
                                       font=self.f(10))
        self.subtitle_label.pack(fill="x", pady=(2, 0))
        self.crumb_frame = tk.Frame(titles, bg=BG)
        self.crumb_frame.pack(fill="x", pady=(6, 0))
        corner = tk.Frame(head, bg=BG)
        corner.pack(side=side_end(), anchor="n")
        self.lang_button = PillButton(corner, "English" if self.lang == "ar" else "عربي",
                                      self.toggle_language, kind="quiet", height=28,
                                      font=self.f(9), translate=False)
        self.lang_button.pack(side=side_end())
        tk.Label(corner, text="v%s" % APP_VERSION, bg=BG, fg=MUTED,
                 font=self.f(8)).pack(side=side_end(), padx=gap(0, 8))

        line = tk.Frame(right, bg=LINE, height=1)
        line.pack(fill="x", side="bottom")
        self.foot = tk.Frame(right, bg=PANEL, height=58)
        self.foot.pack(fill="x", side="bottom")
        self.foot.pack_propagate(False)
        tk.Frame(self.foot, bg=LINE, height=1).pack(fill="x", side="top")

        self.body = tk.Frame(right, bg=BG)
        self.body.pack(fill="both", expand=True, padx=24, pady=(4, 0))
        self.foot_mid = tk.Frame(self.foot, bg=PANEL)
        self.back_button = PillButton(self.foot_mid, "Back", self._back, kind="ghost",
                                      height=38, pad_x=24,
                                      font=self.f(12))
        self.next_button = PillButton(self.foot_mid, "Next", self._next,
                                      kind="primary", height=38, pad_x=34,
                                      font=self.f(12, "bold"))
        self.hint_label = tk.Label(self.foot, text="", bg=PANEL, fg=MUTED,
                                   anchor="center", justify="center",
                                   font=self.f(9))

    # ------------------------------------------------------------ helpers
    def _watermark_last(self, tries=0):
        """Put the mark in the panel that actually shows, not behind the content.

        Every step fills its card with an opaque frame, so the mark has to go
        into the deepest one that covers the card: the empty white space of that
        step is exactly what is left of it.
        """
        cards = [child for child in self.body.winfo_children()
                 if isinstance(child, Card)]
        if not cards:
            return
        card = cards[-1]
        if card.inner.winfo_width() < 120 or card.inner.winfo_height() < 120:
            if tries < 8:
                self.after(90, lambda: self._watermark_last(tries + 1))
            return
        body_area = self.body.winfo_width() * self.body.winfo_height()
        card_area = card.winfo_width() * card.winfo_height()
        if card_area < body_area * 0.72:
            # a short card leaves the page itself empty: the mark goes there
            self._paint_mark(self.body, rely=0.62)
            return
        area = card.inner.winfo_width() * card.inner.winfo_height()
        target = card.inner
        for _ in range(8):
            best = None
            for child in target.winfo_children():
                if not isinstance(child, (tk.Frame, tk.Canvas)):
                    continue
                size = child.winfo_width() * child.winfo_height()
                if size < area * 0.55:
                    continue
                if best is None or size > best[0]:
                    best = (size, child)
            if best is None:
                break
            target = best[1]
        self._paint_mark(target)

    def _holds_tiles(self, widget, depth=0):
        for child in widget.winfo_children():
            if isinstance(child, TileButton):
                return True
            if depth < 3 and self._holds_tiles(child, depth + 1):
                return True
        return False

    def _paint_mark(self, target, rely=0.5):
        """The PastPack mark, very faint, in the white space it was given."""
        if self._holds_tiles(target):
            return                       # a panel full of cards has no empty space
        if min(target.winfo_width(), target.winfo_height()) < 180:
            return                       # too small to carry a mark
        state = {"size": 0}
        if isinstance(target, tk.Canvas):
            item = {"id": None}

            def fit(_event=None):
                if not target.winfo_exists():
                    return
                width, height = target.winfo_width(), target.winfo_height()
                if width < 120 or height < 120:
                    return
                want = int(max(140, min(320, min(width, height) * 0.52)))
                if abs(want - state["size"]) < 20:
                    return
                photo = watermark_photo(want)
                if photo is None:
                    return
                state["size"] = want
                if item["id"] is not None:
                    try:
                        target.delete(item["id"])
                    except Exception:
                        pass
                item["id"] = target.create_image(width / 2.0, height / 2.0,
                                                 image=photo)
                # just above the panel's own background, under everything else
                target.tag_lower(item["id"])
                stack = target.find_all()
                if len(stack) > 1:
                    target.tag_raise(item["id"], stack[0])
                target.mark = photo

            target.bind("<Configure>", fit, add="+")
            fit()
            return
        holder = tk.Label(target, bg=target["bg"], bd=0, highlightthickness=0)
        holder.place(relx=0.5, rely=rely, anchor="center")
        holder.lower()

        def fit_frame(_event=None):
            if not holder.winfo_exists():
                return
            width, height = target.winfo_width(), target.winfo_height()
            if width < 180 or height < 180:
                return
            want = int(max(150, min(320, min(width, height) * 0.46)))
            if abs(want - state["size"]) < 20:
                return
            photo = watermark_photo(want)
            if photo is None:
                return
            state["size"] = want
            holder.configure(image=photo, width=photo.width(), height=photo.height())
            holder.image = photo
            holder.lower()

        target.bind("<Configure>", fit_frame, add="+")
        fit_frame()

    def _card(self, title, subtitle=None, fill_height=False):
        card = Card(self.body, page_bg=BG, pad=16, auto_height=not fill_height)
        if fill_height:
            card.pack(fill="both", expand=True, pady=(0, 12))
        else:
            card.pack(fill="x", pady=(0, 12))
        if title:
            tk.Label(card.inner, text=T(title), bg=PANEL, fg=INK,
                     font=self.f(12, "bold"),
                     anchor=text_anchor()).pack(fill="x")
        if subtitle:
            tk.Label(card.inner, text=T(subtitle), bg=PANEL, fg=MUTED,
                     anchor=text_anchor(), justify=text_justify(),
                     font=self.f(9)).pack(fill="x", pady=(1, 4))
        self._status_label(card.inner)          # what is happening comes first
        self.wait_area = tk.Frame(card.inner, bg=PANEL, height=30)
        self.wait_area.pack(fill="x")           # room for the waiting animation
        self.wait_area.pack_propagate(False)
        self.wait_canvas = tk.Canvas(self.wait_area, width=30, height=30, bg=PANEL,
                                     highlightthickness=0, bd=0)
        self.wait_label = tk.Label(self.wait_area, text="", bg=PANEL, fg=MUTED,
                                   anchor=text_anchor(),
                                   font=self.f(9))
        self._wait_running = False
        self._sync_wait()
        return card

    def _status_label(self, parent, pady=(8, 0)):
        """One status line per step, at the top of its card, never at the bottom."""
        existing = getattr(self, "status_label", None)
        if existing is not None:
            try:
                if existing.winfo_exists() and existing.master is parent:
                    return existing
            except Exception:
                pass
        self.status_label = tk.Label(parent, text=self._status_text(), bg=PANEL,
                                     fg=self.status_fg, anchor=text_anchor(),
                                     justify=text_justify(),
                                     font=self.f(9))
        self.status_label.pack(fill="x", pady=pady)
        return self.status_label

    def _status_text(self):
        if self.status_key:
            return T(self.status_key, *self.status_args)
        return self.status

    def _on_resize(self, event=None):
        """A new window size: give the paper a moment, then fit it to the new width."""
        if event is not None and getattr(event, "widget", None) is not self:
            return
        job = getattr(self, "_resize_job", None)
        if job is not None:
            try:
                self.after_cancel(job)
            except Exception:
                pass
        self._resize_job = self.after(160, self._after_resize)

    def _toggle_full(self):
        """The whole screen for the page, and back again."""
        try:
            zoomed = self.state() == "zoomed"
        except Exception:
            zoomed = False
        try:
            self.state("normal" if zoomed else "zoomed")
        except Exception:
            try:
                self.attributes("-fullscreen", not zoomed)
            except Exception:
                pass
        self.after(120, self._on_resize)

    def _after_resize(self):
        self._resize_job = None
        layout = getattr(self, "_step_layout", None)
        if layout is not None:
            try:
                layout()
            except Exception:
                pass
        for name in ("preview_panel", "papers_panel", "exam_panel"):
            panel = getattr(self, name, None)
            try:
                if panel is not None and panel.winfo_exists():
                    panel.refit()
            except Exception:
                pass

    def _working(self):
        """True while the program is fetching or reading something."""
        return bool(getattr(self, "loading", False) or getattr(self, "busy", False)
                    or getattr(self, "fetching_paper", False))

    def _set_wait(self, text):
        """What the program is doing right now, in his own words."""
        self.wait_text = text
        label = getattr(self, "wait_label", None)
        if label is not None:
            try:
                if label.winfo_exists():
                    label.configure(text=T(text))
            except Exception:
                pass

    def _tick_wait(self):
        """Seconds on the clock, so a slow site never looks like a frozen window."""
        if not self._working():
            return
        label = getattr(self, "wait_label", None)
        if label is not None:
            try:
                if label.winfo_exists():
                    seconds = int(time.time() - getattr(self, "_wait_started",
                                                        time.time()))
                    text = T(self.wait_text) if self.wait_text else T("One moment ...")
                    if seconds >= 2:
                        text = "%s  %d %s" % (text, seconds, T("s"))
                    label.configure(text=text)
            except Exception:
                pass
        self.after(500, self._tick_wait)

    def _sync_wait(self):
        """Show the waiting animation while work is going on, hide it when it ends."""
        area = getattr(self, "wait_area", None)
        if area is None or not area.winfo_exists():
            return
        working = self._working()
        if working:
            if not self.wait_canvas.winfo_manager():
                self.wait_canvas.pack(side=side_start(), padx=gap(2, 8), pady=2)
                self.wait_label.configure(
                    text=T(self.wait_text) if self.wait_text else T("One moment ..."))
                self.wait_label.pack(side=side_start())
            if not self._wait_running:
                self._wait_running = True
                self._wait_started = time.time()
                self._spin_wait()
                self._tick_wait()
        else:
            self._wait_running = False
            self.wait_canvas.pack_forget()
            self.wait_label.pack_forget()

    def _spin_wait(self):
        """A small ring of dots turning while the program waits. Main thread only."""
        canvas = getattr(self, "wait_canvas", None)
        if not getattr(self, "_wait_running", False) or canvas is None:
            return
        try:
            if not canvas.winfo_exists():
                return
        except Exception:
            return
        self._wait_step = (getattr(self, "_wait_step", 0) + 1) % 8
        canvas.delete("all")
        for index in range(8):
            angle = math.radians(index * 45)
            bright = (index == self._wait_step)
            radius = 11 if bright else 9
            x = 15 + radius * math.cos(angle)
            y = 15 + radius * math.sin(angle)
            size = 2.6 if bright else 1.9
            canvas.create_oval(x - size, y - size, x + size, y + size,
                               fill=ACCENT if bright else "#C9D4E0", outline="")
        self.after(110, self._spin_wait)

    def _spin(self):
        """Three dots after the status line while work is going on."""
        self._spin_step = (getattr(self, "_spin_step", 0) + 1) % 4
        label = getattr(self, "status_label", None)
        if not self._working():
            if label is not None and label.winfo_exists():
                label.configure(text=self._status_text())
            return
        if label is not None and label.winfo_exists():
            label.configure(text=self._status_text() + "." * self._spin_step,
                            fg=ACCENT if self.status_fg == MUTED else self.status_fg)
        self.after(420, self._spin)

    def _set_status(self, text="", fg=MUTED):
        """A sentence that is already in the right language."""
        self.status = text
        self.status_key = None
        self.status_args = ()
        self.status_fg = fg
        label = getattr(self, "status_label", None)
        if label is not None and label.winfo_exists():
            label.configure(text=text, fg=fg)
        self._sync_wait()
        if self._working():
            self.after(420, self._spin)

    def _set_status_key(self, key, args=(), fg=MUTED):
        """A sentence kept as a key, so a language flip redraws it in the new one."""
        self.status_key = key
        self.status_args = tuple(args)
        self.status = T(key, *args)
        self.status_fg = fg
        label = getattr(self, "status_label", None)
        if label is not None and label.winfo_exists():
            label.configure(text=self.status, fg=fg)
        self._sync_wait()
        if self._working():
            self.after(420, self._spin)

    def _say(self, text):
        self.events.put(("log", str(text)))

    def _log(self, text, tag=None):
        self.events.put(("log", str(text), tag))

    def toggle_language(self):
        self.apply_language("en" if self.lang == "ar" else "ar")

    def apply_language(self, code):
        if code == self.lang:
            return
        self.lang = code
        set_language_globals(code)
        save_language(code)
        try:
            for child in self.winfo_children():
                child.destroy()
            self.status_label = None
            self.status = ""             # an old sentence would be in the old language
            self.status_fg = MUTED
            self._build()
            self._render()
        except Exception:
            self.last_error = traceback.format_exc()
            show_error(self, self.last_error)

    # ------------------------------------------------------------ steps
    def _jump(self, index):
        if index <= self.max_step:
            self.step = index
            self._render()
            return
        self._say_missing(index)

    def _say_missing(self, index):
        """He pressed a step that is not open yet: say what is still missing."""
        for earlier in range(index):
            if not self._ready(earlier):
                self.hint_label.configure(text=T(self._missing(earlier)), fg=WARN)
                return
        self.hint_label.configure(text=T("Pick the step above first."), fg=WARN)

    def _next(self):
        if not self._ready(self.step):
            return
        self.step = min(self.step + 1, len(self.STEPS) - 1)
        self.max_step = max(self.max_step, self.step)
        self._render()

    def _back(self):
        if self.step > 0:
            self.step -= 1
            self._render()

    def _ready(self, index):
        if index == 0:
            return bool(self.subject.get())
        if index == 1:
            return bool(self.year.get() and self.session.get())
        if index == 2:
            return bool(self.paper.get())
        if index == 3:
            return bool(self.chosen)
        return True

    def _missing(self, index):
        if index == 0 and not self.subject.get():
            return "Pick a subject first."
        if index == 1 and not self.year.get():
            return "Pick a year first."
        if index == 1 and not self.session.get():
            return "Pick a session."
        if index == 2 and not self.paper.get():
            return "Pick a paper first."
        if index == 3 and not self.chosen:
            return "Choose at least one question."
        return ""

    def _render(self):
        for child in self.body.winfo_children():
            child.destroy()
        self.status_label = None
        self.status = ""            # a new step starts with nothing said on it
        self.status_key = None
        self.status_args = ()
        self.status_fg = MUTED
        self.token += 1
        title, subtitle = self.TITLES[self.step]
        self.title_label.configure(
            text=T("%s  -  %s", T("Step %d of %d", self.step + 1, len(self.STEPS)),
                   T(title)))
        self.subtitle_label.configure(text=T(subtitle))
        for index, item in enumerate(self.step_items):
            item.set_state(active=(index == self.step),
                           done=(index < self.step and self._ready(index)),
                           enabled=(index <= self.max_step))
        builders = (self._step_subject, self._step_year, self._step_paper,
                    self._step_questions, self._step_answers, self._step_generate)
        builders[self.step]()
        self.after(140, self._watermark_last)
        self._paint_crumbs()
        self._update_footer()
        self._reveal()

    def _paint_crumbs(self):
        """The choices so far, each one a way back to the step it came from."""
        frame = getattr(self, "crumb_frame", None)
        if frame is None or not frame.winfo_exists():
            return
        for child in frame.winfo_children():
            child.destroy()
        session = self.session.get()
        label = (T(self.engine.SESSIONS[session][2]) if session else T("Session"))
        parts = (
            (self.subject.get() or T("Subject"), 0, bool(self.subject.get())),
            (self.year.get() or T("Year"), 1, bool(self.year.get())),
            (label, 1, bool(session)),
            (T("Paper %s", self.paper.get()) if self.paper.get() else T("Paper"),
             2, bool(self.paper.get())),
        )
        family = self.ui_family()
        for position, (text, step, picked) in enumerate(parts):
            if position:
                tk.Label(frame, text="  /  ", bg=BG, fg="#AEB9C3",
                         font=(family, 9)).pack(side=side_start())
            here = (step == self.step) or (step == 1 and self.step == 1)
            fg = MUTED if not picked else (INK if here else ACCENT)
            item = tk.Label(frame, text=text, bg=BG, fg=fg,
                            font=(family, 9, "bold" if here and picked else "normal"))
            if picked and not here:
                item.configure(cursor="hand2")
                item.bind("<Button-1>", lambda event, s=step: self._crumb_go(s))
            item.pack(side=side_start())

    def _crumb_go(self, step):
        if step <= getattr(self, "max_step", 0):
            self._jump(step)

    def _reveal(self):
        """A short wipe from the top, so a new step arrives instead of appearing."""
        try:
            height = self.body.winfo_height()
        except Exception:
            return
        if height < 60:
            return
        cover = tk.Frame(self.body, bg=BG, bd=0, highlightthickness=0)
        try:
            cover.place(x=0, y=0, relwidth=1, height=height)
        except Exception:
            return
        steps = 8
        state = {"step": 0}

        def tick():
            state["step"] += 1
            try:
                if not cover.winfo_exists():
                    return
                left = int(height * (1 - state["step"] / float(steps)))
                if left <= 0:
                    cover.destroy()
                    return
                cover.place_configure(height=left)
            except Exception:
                return
            self.after(16, tick)

        self.after(8, tick)

    def _update_footer(self):
        """Back and next sit together in the middle: no wide gap between them."""
        for widget in (self.back_button, self.next_button, self.hint_label):
            widget.pack_forget()
        self.foot_mid.place_forget()
        shown = False
        if self.step > 0:
            self.back_button.pack(side=side_start(), padx=gap(0, 10))
            shown = True
        if self.step < len(self.STEPS) - 1:
            self.next_button.set_text(T("Next"))
            self.next_button.set_state(self._ready(self.step) and not self.busy)
            self.next_button.pack(side=side_start())
            shown = True
        if shown:
            self.foot_mid.place(relx=0.5, rely=0.5, anchor="center")
        missing = self._missing(self.step)
        if missing:
            self.hint_label.configure(text=T(missing), fg=MUTED)
            self.hint_label.pack(side=side_start(), padx=gap(18, 18))

    # ------------------------------------------------------------ cache
    def f(self, size, style=None):
        """One place for the interface type size, so it can grow all at once."""
        scaled = max(8, int(round(size * 1.32)))
        if style:
            return (self.ui_family(), scaled, style)
        return (self.ui_family(), scaled)

    def ui_family(self):
        """The face the interface draws with: clean Latin in English, Arabic otherwise."""
        if getattr(self, "lang", "ar") == "en":
            return getattr(self, "latin_font", self.base_font)[0]
        return self.base_font[0]

    def _hover_watch(self, event):
        """If a card thinks the mouse is still on it and it is not, cool it down."""
        card = HOVERED[0]
        if card is None:
            return
        try:
            under = self.winfo_containing(event.x_root, event.y_root)
        except Exception:
            return
        if under is not card:
            card.clear_hover()

    def _clear_hovers(self):
        card = HOVERED[0]
        if card is not None:
            card.clear_hover()

    def _bring_old_papers(self, engine):
        """Papers a previous version downloaded are copied in, never thrown away."""
        try:
            old = engine.default_cache_dir()
            if old.resolve() == self.cache.resolve():
                return
            if any(self.cache.glob("*.pdf")):
                return
            for path in list(old.glob("*.pdf")) + list(old.glob("*.json")):
                if path.name == self.kept_path.name:
                    continue
                try:
                    shutil.copy2(str(path), str(self.cache / path.name))
                except OSError:
                    pass
        except Exception:
            pass

    def _load_kept(self):
        try:
            data = json.loads(self.kept_path.read_text(encoding="utf-8"))
            return set(str(tag) for tag in data.get("tags", []))
        except Exception:
            return set()

    def _save_kept(self):
        try:
            self.kept_path.write_text(json.dumps({"tags": sorted(self.kept_tags)},
                                                 indent=1), encoding="utf-8")
        except OSError:
            pass

    def _cache_pdfs(self):
        try:
            return [path for path in self.cache.glob("*.pdf") if path.is_file()]
        except OSError:
            return []

    def _is_kept(self, path):
        return any(tag in path.name for tag in self.kept_tags)

    def _cache_stats(self):
        files = self._cache_pdfs()
        total = 0
        for path in files:
            try:
                total += path.stat().st_size
            except OSError:
                pass
        return len(files), total

    def _refresh_cache_label(self):
        label = getattr(self, "cache_label", None)
        if label is None or not label.winfo_exists():
            return
        count, total = self._cache_stats()
        megabytes = total / (1024.0 * 1024.0)
        if RTL:
            text = "الكاش: %s · %.1f ميجا" % (
                count_ar(count, "امتحان واحد", "امتحانين", "امتحانات", "امتحان"),
                megabytes)
        else:
            text = "Cache: %d paper%s · %.1f MB" % (
                count, "" if count == 1 else "s", megabytes)
        label.configure(text=wrap_vis(vis(text), self.ui_family(), 8, 168))

    def _mark_kept(self, tag):
        if not tag:
            return
        if tag not in self.kept_tags:
            self.kept_tags.add(tag)
            self._save_kept()
        self._refresh_cache_label()

    def _ask_delete(self, count, megabytes, headline=None):
        """Nothing is deleted without this: how many, how much, and that they come back."""
        if RTL:
            body = T("This deletes %s (%.1f MB). Any of them will be downloaded again "
                     "from the internet the next time it is needed.",
                     count_ar(count, "امتحان واحد", "امتحانين", "امتحانات", "امتحان"),
                     megabytes)
        else:
            body = ("This deletes %d paper%s (%.1f MB). Any of them will be downloaded "
                    "again from the internet the next time it is needed."
                    % (count, "" if count == 1 else "s", megabytes))
        if headline:
            body = headline + "\n\n" + body
        return ask_confirm(self, T("Delete the cache?"), body, T("Yes"),
                           T("Cancel"))

    def _purge_cache(self):
        """Delete the papers no exam was generated from; the kept ones stay."""
        removed = 0
        freed = 0
        for path in self._cache_pdfs():
            if self._is_kept(path):
                continue
            try:
                size = path.stat().st_size
                path.unlink()
                removed += 1
                freed += size
            except OSError:
                pass
        self._refresh_cache_label()
        if removed:
            megabytes = freed / (1024.0 * 1024.0)
            if RTL:
                gone = count_ar(removed, "امتحان واحد", "امتحانين", "امتحانات",
                                "امتحان")
                line = vis("اتمسح %s، واتفضّى %.1f ميجا." % (gone, megabytes))
            else:
                line = "%d paper%s deleted, %.1f MB freed." % (
                    removed, "" if removed == 1 else "s", megabytes)
            self._set_status(line, OK)
            show_info(self, line)
        return removed, freed

    def _check_cache_limit(self):
        count, total = self._cache_stats()
        if total < CACHE_LIMIT or self.cache_warned:
            return
        self.cache_warned = True
        megabytes = total / (1024.0 * 1024.0)
        removable = [path for path in self._cache_pdfs() if not self._is_kept(path)]
        spare = sum(path.stat().st_size for path in removable
                    if path.exists()) / (1024.0 * 1024.0)
        headline = T("The cache reached %.1f MB.", megabytes)
        if not removable:
            show_info(self, T("The cache holds %d papers, %.1f MB. Every one of "
                              "them was used for an exam that was generated, so "
                              "nothing is deleted.",
                              papers_ar(count) if RTL else count, megabytes))
            return
        if self._ask_delete(len(removable), spare, headline):
            self._purge_cache()

    def _cache_dialog(self):
        """What is in the cache, and a way to clear the part that is not needed."""
        count, total = self._cache_stats()
        removable = [path for path in self._cache_pdfs() if not self._is_kept(path)]
        megabytes = total / (1024.0 * 1024.0)
        spare = sum(path.stat().st_size for path in removable
                    if path.exists()) / (1024.0 * 1024.0)
        if not count:
            show_info(self, T("The cache is empty."))
            return
        if not removable:
            show_info(self, T("The cache holds %d papers, %.1f MB. Every one of "
                              "them was used for an exam that was generated, so "
                              "nothing is deleted.",
                              papers_ar(count) if RTL else count, megabytes))
            return
        if RTL:
            headline = T("The cache holds %d papers, %.1f MB. %d of them were only "
                         "opened, no exam was generated from them.",
                         papers_ar(count), megabytes, papers_ar(len(removable)))
        else:
            headline = ("The cache holds %d paper%s, %.1f MB. %d of them %s only "
                        "opened, no exam was generated from them."
                        % (count, "" if count == 1 else "s", megabytes,
                           len(removable),
                           "was" if len(removable) == 1 else "were"))
        if self._ask_delete(len(removable), spare, headline):
            self._purge_cache()

    def _on_close(self):
        """Closing the window: the papers no exam was generated from go."""
        removable = [path for path in self._cache_pdfs() if not self._is_kept(path)]
        if removable:
            spare = sum(path.stat().st_size for path in removable
                        if path.exists()) / (1024.0 * 1024.0)
            headline = T("These papers were opened but no exam was generated from "
                         "them. The papers an exam was generated from stay.")
            if self._ask_delete(len(removable), spare, headline):
                self._purge_cache()
        self.destroy()

    # ------------------------------------------------------------ data
    def _remember(self):
        """Start on the subject he used last time, and nothing else."""
        remembered = self.avail.last() or {}
        subject = remembered.get("subject")
        if subject in self.engine.SUBJECTS:
            self.subject.set(subject)
        elif "0625" in self.engine.SUBJECTS:
            self.subject.set("0625")
        else:
            self.subject.set(sorted(self.engine.SUBJECTS)[0])

    def _reset_below(self, step):
        """Anything a change at this step invalidates is dropped."""
        if step <= 0:
            self.dead_combos.clear()
            self.dead_papers.clear()
            self.year.set("")
        if step <= 1:
            self.session.set("")
            self.papers = {}
            self.papers_for = None
            self.combo_key = None
        if step <= 2:
            self.paper.set("")
        if step <= 3:
            self.extra_picks = []
            self.paper_key = None
            self.paper_info = None
            self.paper_items = []
            self.chosen = []
            self.q_text.set("")
            self.q_error = ""

    # ------------------------------------------------------------ 1 subject
    def _step_subject(self):
        card = self._card(None, None, fill_height=True)   # the step header says it
        self.subject_scroll = TileGrid(card.inner, pad=10, max_ratio=1.3,
                                       snap=ART_SIZES)
        self.subject_scroll.pack(fill="both", expand=True)
        self.subject_tiles = {}
        self.subject_codes = sorted(self.engine.SUBJECTS)
        for index, code in enumerate(self.subject_codes):
            entry = self.engine.SUBJECTS[code]
            name = entry if isinstance(entry, str) else entry[0]
            tile = TileButton(self.subject_scroll, code,
                              lambda c=code: self._pick_subject(c), height=158,
                              min_width=260, font=self.f(16, "bold"),
                              sub=name, icon=glyph_for_subject(code),
                              hue=GLASS[index % len(GLASS)], art=code)
            self.subject_tiles[code] = tile
            self.subject_scroll.add(tile)
        self.subject_scroll.layout()
        card.inner.after(120, self.subject_scroll.layout)
        card.inner.after(400, self.subject_scroll.layout)
        self._paint_tiles()

    def _pick_subject(self, code):
        if code == self.subject.get():
            return
        self.subject.set(code)
        self._reset_below(1)
        self.max_step = max(self.max_step, 1)
        self._paint_tiles()
        self._paint_crumbs()
        self._update_footer()

    def _on_subject(self, _event=None):
        picked = getattr(self, "subject_list", None)
        if picked is None or not picked.winfo_exists():
            return
        choice = picked.curselection()
        if not choice:
            return
        code = self.subject_codes[choice[0]]
        if code == self.subject.get():
            return
        self.subject.set(code)
        self._reset_below(1)
        self.max_step = max(self.max_step, 1)
        self._paint_crumbs()
        self._update_footer()

    # ------------------------------------------------------------ 2 year
    def _step_year(self):
        self._set_status("")            # nothing stale from another step
        card = self._card(None, None, fill_height=True)   # the step header says it
        grid = tk.Frame(card.inner, bg=PANEL)
        grid.pack(fill="both", expand=True)
        # the session cards come first: three of them, always in view
        grid.columnconfigure(0, weight=1)
        tk.Label(grid, text=T("Session"), bg=PANEL, fg=INK, anchor=text_anchor(),
                 font=self.f(10, "bold")).grid(row=0, column=0,
                                                            sticky="ew")
        sessions_box = TileGrid(grid, pad=8, max_ratio=2.6,
                                 snap=SESSION_SIZES)
        sessions_box.grid(row=1, column=0, sticky="ew", pady=(4, 0))
        sessions_box.configure(height=118)
        sessions_box.grid_propagate(False)
        grid.rowconfigure(1, weight=0, minsize=118)   # a short window keeps them
        self.session_codes = ["M/J", "O/N", "F/M"]
        self.session_tiles = {}
        for code in self.session_codes:
            tile = TileButton(sessions_box, T(self.engine.SESSIONS[code][2]),
                              lambda c=code: self._pick_session(c), height=128,
                              min_width=240, font=self.f(15),
                              icon="calendar", hue=GLASS[1], art=code)
            self.session_tiles[code] = tile
            sessions_box.add(tile)
        tk.Label(grid, text=T("Year"), bg=PANEL, fg=INK, anchor=text_anchor(),
                 font=self.f(10, "bold")).grid(row=2, column=0,
                                                            sticky="ew",
                                                            pady=(12, 0))
        self.years_scroll = TileGrid(grid, pad=8, rows_hint=4, min_columns=4,
                                     max_columns=5)
        self.years_scroll.grid(row=3, column=0, sticky="nsew", pady=(4, 0))
        grid.rowconfigure(3, weight=2)
        years_box = self.years_scroll
        if not self.years:
            self.years = [str(year) for year in range(time.localtime().tm_year,
                                                      2009, -1)]
        self.year_tiles = {}
        for year in self.years:
            tile = TileButton(years_box, year, lambda y=year: self._pick_year(y),
                              height=110, min_width=210,
                              font=self.f(15, "bold"))
            self.year_tiles[year] = tile
        tk.Label(grid, text=T("A card that was grey was tried and had no exam."),
                 bg=PANEL, fg=MUTED, anchor=text_anchor(), justify=text_justify(),
                 wraplength=520, font=self.f(9)).grid(row=4, column=0,
                                                                   sticky="ew",
                                                                   pady=(8, 0))

        for tile in self.year_tiles.values():
            self.years_scroll.add(tile)
        self.years_scroll.tiles = list(self.year_tiles.values())

        def lay_out(event=None):
            tall = self.years_scroll.winfo_height() >= 250
            self.years_scroll.rows_hint = 5 if tall else 4
            self.years_scroll.layout()
            sessions_box.layout()

        grid.bind("<Configure>", lay_out)
        years_box.bind("<Configure>", lambda event: lay_out())
        sessions_box.bind("<Configure>", lambda event: lay_out())
        grid.after(0, lay_out)
        grid.after(120, lay_out)
        grid.after(400, lay_out)

        def arrive():
            """The cards come in one after another, the way a phone shows a grid."""
            for position, tile in enumerate(self.years_scroll.tiles):
                tile.play_reveal(position * 24)

        grid.after(160, arrive)
        self._paint_tiles()
        self.retry_year_button = PillButton(card.inner, "Check again",
                                            self._check_combo, kind="ghost",
                                            height=28, font=self.f(9))

    def _paint_tiles(self):
        years = getattr(self, "year_tiles", None) or {}
        sessions = getattr(self, "session_tiles", None) or {}
        for year, tile in years.items():
            try:
                tile.set_dead(all((year, code) in self.dead_combos
                                  for code in self.session_codes))
                tile.set_active(year == self.year.get())
            except Exception:
                pass
        for code, tile in sessions.items():
            try:
                tile.set_dead((self.year.get(), code) in self.dead_combos)
                tile.set_active(code == self.session.get())
            except Exception:
                pass
        for code, tile in (getattr(self, "subject_tiles", None) or {}).items():
            try:
                tile.set_active(code == self.subject.get())
            except Exception:
                pass
        papers = getattr(self, "paper_tiles", None) or {}
        for code, tile in papers.items():
            try:
                tile.set_dead((self.year.get(), self.session.get(), code)
                              in self.dead_papers)
                tile.set_active(str(code) == self.paper.get())
            except Exception:
                pass

    def _pick_year(self, year):
        if year == self.year.get():
            return
        self.year.set(year)
        tile = (getattr(self, "year_tiles", None) or {}).get(year)
        if tile is not None:
            tile.flash()
        self._reset_below(2)
        self.max_step = max(self.max_step, 2)
        self._paint_tiles()
        self._paint_crumbs()
        self._update_footer()
        try:
            known = self.avail.entry(self.subject.get()).get("years", {})
        except Exception:
            known = {}
        if str(year) in known:
            self._set_status_key("Year %s is on the sites. Pick a session.",
                                 (year,), OK)
        else:
            self._set_status_key("Pick a session and it will be checked.", (), MUTED)
        if self.session.get():
            self._check_combo()

    def _pick_session(self, code):
        if code == self.session.get():
            return
        self.session.set(code)
        self._reset_below(2)
        self.max_step = max(self.max_step, 2)
        self._paint_tiles()
        self._paint_crumbs()
        self._update_footer()
        self._check_combo()

    def _fill_years(self):
        self._paint_tiles()

    def _fill_sessions(self):
        self._paint_tiles()

    def _on_year(self, _event=None):
        picked = self.year_list.curselection()
        if picked:
            self._pick_year(self.years[picked[0]])

    def _on_session(self, _event=None):
        picked = self.session_list.curselection()
        if picked:
            self._pick_session(self.session_codes[picked[0]])

    def _check_combo(self):
        """One request, for the year and session he actually picked."""
        subject, year, session = (self.subject.get(), self.year.get(),
                                  self.session.get())
        if not (subject and year and session):
            return
        if getattr(self, "combo_key", None) == (subject, year, session) and self.papers:
            return
        self.combo_key = (subject, year, session)
        self.loading = True
        self.papers = {}
        self.papers_for = None
        label = T(self.engine.SESSIONS[session][2])
        self._set_status_key("Checking %s %s ...", (year, label), ACCENT)
        self._set_wait("Checking that year and session on the sites ...")
        self._sync_wait()
        retry = getattr(self, "retry_year_button", None)
        if retry is not None and retry.winfo_exists():
            retry.pack_forget()
        token = self.token

        def work():
            try:
                codes = list(self.avail.papers(subject, int(year), session))
                problem = None
            except Exception:
                self._log(traceback.format_exc(), "err")
                codes, problem = [], "no answer"
            self.events.put(("combo", (token, (subject, year, session), codes,
                                       problem)))

        threading.Thread(target=work, daemon=True).start()

    def _combo_event(self, token, key, codes, problem):
        subject, year, session = key
        if key != (self.subject.get(), self.year.get(), self.session.get()):
            return                       # he moved on to another pair
        self.loading = False
        self._sync_wait()
        self._sync_wait()
        label = T(self.engine.SESSIONS[session][2])
        if problem:
            self._set_status_key("The sites did not answer. Check the internet, then "
                                 "press Check again.", (), WARN)
            retry = getattr(self, "retry_year_button", None)
            if retry is not None and retry.winfo_exists():
                retry.pack(anchor=text_anchor(), pady=(6, 0))
            return
        if not codes:
            self.dead_combos.add((year, session))
            self._paint_tiles()
            self._set_status_key("%s %s is not available. Pick another one.",
                                 (year, label), WARN)
            self.papers = {}
            self.paper.set("")
            retry = getattr(self, "retry_year_button", None)
            if retry is not None and retry.winfo_exists():
                retry.pack(anchor=text_anchor(), pady=(6, 0))
            if self.step == 2:
                self._fill_paper_list()
            return
        self.papers = {session: codes}
        self.papers_for = (subject, year)
        self._set_status_key("%d papers in %s %s.", (len(codes), year, label), OK)
        retry = getattr(self, "retry_year_button", None)
        if retry is not None and retry.winfo_exists():
            retry.pack_forget()
        if self.step == 2:
            self._fill_paper_list()

    def _fill_years(self):
        widget = getattr(self, "year_list", None)
        if widget is None or not widget.winfo_exists():
            return
        widget.delete(0, "end")
        for year in self.years:
            widget.insert("end", "  " + year)
        if self.year.get() in self.years:
            index = self.years.index(self.year.get())
            widget.selection_set(index)
            widget.see(index)

    def _on_year(self, _event=None):
        picked = self.year_list.curselection()
        if not picked:
            return
        year = self.years[picked[0]]
        if year == self.year.get():
            return
        self.year.set(year)
        self._reset_below(2)
        self.max_step = max(self.max_step, 2)
        self._update_footer()
        # a light check, from what is already known: no waiting for this one
        try:
            known = self.avail.entry(self.subject.get()).get("years", {})
        except Exception:
            known = {}
        if str(year) in known:
            self._set_status_key("Year %s is on the sites. Pick a session.", (year,), OK)
        else:
            self._set_status_key("Pick a session and it will be checked.", (), MUTED)
        if self.session.get():
            self._check_combo()

    def _start_years(self):
        """The years are a fixed list now: nothing to fetch here."""
        return

    def _start_years_old(self):
        subject = self.subject.get()
        if not subject or self.loading:
            return
        self.loading = True
        retry_now = getattr(self, "retry_year_button", None)
        if retry_now is not None and retry_now.winfo_exists():
            retry_now.set_state(False)
        self._set_status_key("Loading the years ...", (), ACCENT)
        self._set_wait("Checking the past-paper sites. The first check takes "
                       "about ten seconds.")
        retry = getattr(self, "retry_year_button", None)
        if retry is not None and retry.winfo_exists():
            retry.pack_forget()
        try:
            known = [int(year) for year in self.avail.entry(subject).get("years", {})]
        except Exception:
            known = []
        if known:
            self.years = [str(year) for year in sorted(known, reverse=True)]
            self.years_for = subject
            self._fill_years()
        token = self.token

        def work():
            try:
                years = list(self.avail.years(subject))
            except Exception:
                self._log(traceback.format_exc(), "err")
                years = None
            self.events.put(("years", (token, subject, years)))

        threading.Thread(target=work, daemon=True).start()

    def _years_event(self, token, subject, years):
        if subject != self.subject.get():
            return                      # he moved on to another subject
        self.loading = False
        retry = getattr(self, "retry_year_button", None)
        shown = retry is not None and retry.winfo_exists()
        if years is None:
            self._set_status_key("Could not read the years. Check the internet, "
                                   "then press Retry.", (), WARN)
            if shown:
                retry.pack(anchor=text_anchor(), pady=(6, 0))
            return
        if not years:
            self._set_status_key("No years came back. Check the internet, then press "
                                   "Retry.", (), WARN)
            if shown:
                retry.pack(anchor=text_anchor(), pady=(6, 0))
            return
        self.years = [str(year) for year in sorted(set(years), reverse=True)]
        self.years_for = subject
        self._fill_years()
        self._set_status_key("%d years available.", (len(self.years),), OK)
        if shown:
            retry.pack_forget()
        if not self.year.get() and self.step == 1:
            self._update_footer()

    # ------------------------------------------------------------ 3 paper
    def _step_paper(self):
        card = self._card(None, None, fill_height=True)   # the step header says it
        grid = tk.Frame(card.inner, bg=PANEL)
        grid.pack(fill="both", expand=True)
        label = self.engine.SESSIONS.get(self.session.get(), ("", "", ""))[2]
        self.paper_heading = tk.Label(
            grid, text=T("%s  ·  %s", self.year.get(), T(label)), bg=PANEL, fg=INK,
            anchor=text_anchor(), font=self.f(11, "bold"))
        self.paper_heading.pack(fill="x", pady=(0, 6))
        self.paper_scroll = TileScroll(grid, tile_width=230)
        self.paper_scroll.pack(fill="both", expand=True)
        self.paper_box = self.paper_scroll.inner
        self.paper_tiles = {}
        self.paper_list = None
        self._fill_paper_list()

        row = tk.Frame(grid, bg=PANEL)
        row.pack(fill="x", pady=(8, 0))
        self._step_layout = None
        self.papers_panel = None
        self.preview_button = None
        self.undo_button = PillButton(row, "Undo", self._undo_paper, kind="ghost",
                                      height=28, font=self.f(9))
        self.undo_button.set_state(bool(self.paper.get()))
        self.undo_button.pack(side=side_start())
        self.retry_paper_button = PillButton(row, "Check again", self._check_combo,
                                             kind="ghost", height=28,
                                             font=self.f(9))
        if not self.papers.get(self.session.get()):
            self._check_combo()

    def _fill_paper_list(self):
        box = getattr(self, "paper_box", None)
        if box is None or not box.winfo_exists():
            return
        for child in box.winfo_children():
            child.destroy()
        scroll = getattr(self, "paper_scroll", None)
        if scroll is not None:
            scroll.tiles = []
        self.paper_tiles = {}
        codes = [str(one) for one in (self.papers or {}).get(self.session.get()) or []]
        if not codes:
            tk.Label(box, text=T("No papers here yet."), bg=PANEL, fg=MUTED,
                     anchor=text_anchor(), font=self.f(9)).pack(
                fill="x", pady=10)
            return
        for code in codes:
            tile = TileButton(box, T("Paper %s", code),
                              lambda c=code: self._pick_paper(c), height=104,
                              min_width=210, font=self.f(14, "bold"),
                              icon="doc", hue=GLASS[3])
            self.paper_tiles[code] = tile
            if scroll is not None:
                scroll.add(tile)

        def lay_out(event=None):
            if scroll is not None:
                scroll.layout()

        box.bind("<Configure>", lay_out)
        box.after(0, lay_out)
        box.after(150, lay_out)
        self._paint_tiles()

    def _pick_paper(self, code):
        if code == self.paper.get():
            return
        self.paper.set(str(code))
        self._reset_below(3)
        self.max_step = max(self.max_step, 3)
        undo = getattr(self, "undo_button", None)
        if undo is not None and undo.winfo_exists():
            undo.set_state(True)
        self._paint_tiles()
        self._paint_crumbs()
        self._update_footer()

    def _on_paper_pick(self):
        return

    def _undo_paper(self):
        self.paper.set("")
        self._reset_below(3)
        undo = getattr(self, "undo_button", None)
        if undo is not None and undo.winfo_exists():
            undo.set_state(False)
        self._paint_tiles()
        self._paint_crumbs()
        self._update_footer()

    def _start_papers(self):
        self._check_combo()

    def _select_paper(self, session, paper):
        self.session.set(session)
        self.paper.set(str(paper))
        self._reset_below(3)
        self.max_step = max(self.max_step, 3)
        self._fill_paper_list()
        self._update_footer()

    def _fill_papers(self):
        boxes = getattr(self, "column_boxes", None)
        if not boxes:
            return
        for code, (header, body) in boxes.items():
            try:
                if not header.winfo_exists() or not body.winfo_exists():
                    continue            # the paper step is not on screen any more
            except Exception:
                continue
            header.configure(fg=INK)
            for child in body.winfo_children():
                child.destroy()
            codes = self.papers.get(code)
            if self.loading and not codes:
                tk.Label(body, text="...", bg="#F7F9FB", fg=MUTED,
                         font=self.f(9)).pack(pady=10)
                continue
            if not codes:
                header.configure(fg="#9AA5B1")
                tk.Label(body, text=wrap_vis(T("No papers in this session."),
                                             self.ui_family(), 9, 210),
                         bg="#F7F9FB",
                         fg="#9AA5B1", justify=text_justify(),
                         wraplength=210, anchor=text_anchor(),
                         font=self.f(9)).pack(fill="x", pady=12, padx=10)
                continue
            for paper in codes:
                selected = (code == self.session.get()
                            and str(paper) == self.paper.get())
                bg = "#E4EFFB" if selected else "#F7F9FB"
                line = tk.Frame(body, bg=bg)
                line.pack(fill="x")
                label = tk.Label(line, text=T("Paper %s", paper), bg=bg, fg=INK,
                                 anchor=text_anchor(),
                                 font=self.f(10, "bold" if selected else "normal"))
                label.pack(side=side_start(), fill="x", expand=True, padx=gap(10, 4),
                           pady=6)
                button = PillButton(line, "Selected" if selected else "Select",
                                    lambda s=code, p=paper: self._select_paper(s, p),
                                    kind="primary" if not selected else "ghost",
                                    height=24, pad_x=10,
                                    font=self.f(8))
                button.set_state(not selected)
                button.pack(side=side_end(), padx=gap(0, 8), pady=5)
                self.paper_rows[(code, str(paper))] = (line, label, button)

    def _select_paper(self, session, paper):
        if session == self.session.get() and str(paper) == self.paper.get():
            return
        self.session.set(session)
        self.paper.set(str(paper))
        self._reset_below(3)
        self.max_step = max(self.max_step, 3)
        self._fill_papers()
        self._start_paper_fetch()
        if getattr(self, "undo_button", None) is not None:
            self.undo_button.set_state(True)
        if getattr(self, "preview_button", None) is not None:
            self.preview_button.set_state(True)
        self._update_footer()

    def _undo_paper(self):
        self.session.set("")
        self.paper.set("")
        self._reset_below(3)
        self._fill_papers()
        if getattr(self, "undo_button", None) is not None:
            self.undo_button.set_state(False)
        if getattr(self, "preview_button", None) is not None:
            self.preview_button.set_state(False)
        self._update_footer()

    def _start_papers(self):
        """Ask the sites which papers exist for this subject and year, all sessions."""
        subject, year = self.subject.get(), self.year.get()
        if not (subject and year) or self.loading:
            return
        self.loading = True
        self.papers = {}
        self.papers_for = None
        self._set_status_key("Loading the papers ...", (), ACCENT)
        self._set_wait("Looking for the papers in each session ...")
        retry = getattr(self, "retry_paper_button", None)
        if retry is not None and retry.winfo_exists():
            retry.pack_forget()
        self._fill_papers()
        token = self.token

        def work():
            found = {}
            try:
                order = ("M/J", "O/N", "F/M")
                for position, code in enumerate(order, 1):
                    self.events.put(("wait", ("Looking for the papers: session %d of 3 ..."
                                              % position,)))
                    found[code] = list(self.avail.papers(subject, int(year), code))
            except Exception:
                self._log(traceback.format_exc(), "err")
                found = None
            self.events.put(("papers", (token, subject, year, found)))

        threading.Thread(target=work, daemon=True).start()

    def _papers_event(self, token, subject, year, found):
        return

    def _papers_event_old(self, token, subject, year, found):
        if (subject, year) != (self.subject.get(), self.year.get()):
            return
        self.loading = False
        retry = getattr(self, "retry_paper_button", None)
        shown = retry is not None and retry.winfo_exists()
        if found is None:
            self._set_status_key("No papers came back for that year.", (), WARN)
            self._fill_papers()
            if shown:
                retry.pack(anchor=text_anchor(), pady=(6, 0))
            return
        self.papers = found
        self.papers_for = (subject, year)
        self._fill_papers()
        total = sum(len(codes) for codes in found.values())
        self._set_status_key("%d papers found.", (total,), OK if total else WARN)
        if shown:
            retry.pack_forget()
        button = getattr(self, "preview_button", None)
        if button is not None and button.winfo_exists():
            button.set_state(bool(self.paper.get()))
        undo = getattr(self, "undo_button", None)
        if undo is not None and undo.winfo_exists():
            undo.set_state(bool(self.paper.get()))
        if self.step == 3 and self.paper_key != self._paper_key() and not self.loading:
            self._start_paper_read()        # the questions step was waiting for this

    # ------------------------------------------------------------ 4 questions
    def _paper_key(self):
        return (self.subject.get(), self.year.get(), self.session.get(),
                self.paper.get())

    def _step_questions(self):
        card = self._card(None, None, fill_height=True)   # the step header says it
        split = tk.Frame(card.inner, bg=PANEL)
        split.pack(fill="both", expand=True)

        paper_side = tk.Frame(split, bg=PANEL)
        paper_side.pack(side=side_end(), fill="both", expand=True, padx=gap(12, 0))
        self.preview_panel = PreviewPanel(paper_side, self, self.ui_family())
        self.preview_panel.pack(fill="both", expand=True)

        side = tk.Frame(split, bg=PANEL, width=340)
        side.pack(side=side_start(), fill="y")
        side.pack_propagate(False)

        def lay_out(event=None):
            """A narrower window gets a narrower list, so the snippet keeps its room."""
            try:
                width = split.winfo_width()
            except Exception:
                return
            side.configure(width=340 if width > 1100 else 240)

        self._step_layout = lay_out
        split.bind("<Configure>", lay_out)
        split.after(0, lay_out)
        self.q_active = getattr(self, "q_active", -1)
        self.q_hint = tk.Label(side, text=T("Pick a question to see it, then add it"),
                               bg=PANEL, fg=MUTED, anchor=text_anchor(),
                               justify=text_justify(), wraplength=220,
                               font=self.f(8))
        self.q_hint.pack(fill="x")
        self.q_entry = tk.Entry(side, textvariable=self.q_text, font=self.base_font,
                                relief="flat", bd=0, highlightthickness=1,
                                highlightbackground=LINE, highlightcolor=ACCENT,
                                justify="right" if RTL else "left")
        self.q_entry.pack(fill="x", pady=(4, 8), ipady=4)
        self.q_text.trace_add("write", lambda *args: self._sync_from_text())

        holder = tk.Frame(side, bg=PANEL)
        holder.pack(fill="both", expand=True)
        self.q_list = tk.Listbox(
            holder, height=4, width=24, selectmode="browse", exportselection=False,
            activestyle="none", font=self.base_font, bg="#FFFFFF", fg=INK,
            relief="flat", bd=0, highlightthickness=1, highlightbackground=LINE,
            selectbackground="#FFFFFF", selectforeground=INK, takefocus=1)
        self.q_list.pack(side=side_start(), fill="both", expand=True)
        bar = ttk.Scrollbar(holder, orient="vertical", command=self.q_list.yview)
        bar.pack(side=side_start(), fill="y")
        self.q_list.configure(yscrollcommand=bar.set)
        self.q_list.bind("<Button-1>", self._on_q_click)
        self.q_list.bind("<Double-Button-1>", self._on_q_double)
        self.q_list.bind("<space>", self._on_q_key)
        self.q_list.bind("<Return>", self._on_q_key)
        self.q_list.bind("<Up>", lambda event: self._on_q_move(-1))
        self.q_list.bind("<Down>", lambda event: self._on_q_move(1))

        self.add_button = PillButton(side, "Add", self._add_highlighted, kind="primary",
                                     height=26, font=self.f(9))
        self.add_button.pack(fill="x", pady=(6, 0))
        self.add_button.set_state(False)
        self.random_button = PillButton(side, "Random exam", self._random_dialog,
                                        kind="ghost", height=26,
                                        font=self.f(9))
        self.random_button.pack(fill="x", pady=(4, 0))

        tk.Label(side, text=T("Chosen questions"), bg=PANEL, fg=INK,
                 anchor=text_anchor(), font=self.f(10, "bold")).pack(
            fill="x", pady=(10, 2))
        outer, inner = self._scroll_area(side, 84, 300)
        outer.pack(fill="both", expand=True)
        self.chosen_box = inner
        self.chosen_count = tk.Label(side, text="", bg=PANEL, fg=INK,
                                     anchor=text_anchor(),
                                     font=self.f(10, "bold"))
        self.chosen_count.pack(fill="x", pady=(4, 0))
        self.q_error_label = tk.Label(side, text="", bg=PANEL, fg=ERR,
                                      anchor=text_anchor(), justify=text_justify(),
                                      wraplength=330, font=self.f(9))
        self.q_error_label.pack(fill="x", pady=(4, 0))
        self.retry_paper_read = PillButton(side, "Retry", self._start_paper_read,
                                           kind="ghost", height=28,
                                           font=self.f(9))
        self._status_label(card.inner)
        self._draw_q_list()
        self._show_chosen()
        key = self._paper_key()
        if self.paper_key != key and not self.loading:
            self._start_paper_read()
        else:
            self._crop_idle()

    def _crop_idle(self):
        """Nothing picked yet: the snippet panel says so instead of showing a page."""
        panel = getattr(self, "preview_panel", None)
        if panel is None or not panel.winfo_exists():
            return
        panel.hint(T("Pick a question from the list and its snippet shows here."))

    def _crop_bytes(self, info, qnum, width):
        """Cut one question out of the paper, without the examiner margin or the footer."""
        fitz = self.engine.pymupdf
        doc = fitz.open(str(info.get("path")))
        try:
            starts = info.get("starts") or []
            index = None
            for position, start in enumerate(starts):
                if int(start.get("q", -1)) == int(qnum):
                    index = position
                    break
            room = max(260, int(width))
            if index is None:
                page = doc[0]
                zoom = max(0.5, min(2.0, room / float(page.rect.width or 1)))
                return page.get_pixmap(matrix=fitz.Matrix(zoom, zoom)).tobytes("png")
            start = starts[index]
            page_no = int(start.get("page", 0))
            page = doc[page_no]
            y0 = max(0.0, float(start.get("y", 0)) - 8)
            y1 = page.rect.height - 36
            if (index + 1 < len(starts)
                    and int(starts[index + 1].get("page", -1)) == page_no):
                y1 = min(y1, float(starts[index + 1].get("y", y1)) - 4)
            x1 = page.rect.width
            try:
                for strip in self.engine.margin_strips(page):
                    if strip.x0 > page.rect.width * 0.6:
                        x1 = min(x1, strip.x0 - 4)
            except Exception:
                pass
            try:
                foot = self.engine.footer_line(page)
                if foot:
                    y1 = min(y1, foot[0] - 6)
            except Exception:
                pass
            clip = fitz.Rect(0, y0, x1, max(y0 + 40, y1))
            zoom = max(0.5, min(2.2, room / float(clip.width or 1)))
            return page.get_pixmap(clip=clip,
                                   matrix=fitz.Matrix(zoom, zoom)).tobytes("png")
        finally:
            doc.close()

    def _show_crop(self, item):
        panel = getattr(self, "preview_panel", None)
        info = self.paper_info
        if panel is None or not panel.winfo_exists():
            return
        if (not info or not info.get("path")
                or self.paper_key != self._paper_key()):
            self._crop_idle()
            return
        try:
            width = max(260, panel.canvas.winfo_width() - 24)
        except Exception:
            width = 480
        qnum = int(item[0])
        key = self._paper_key()
        self.crop_token = getattr(self, "crop_token", 0) + 1
        token = self.crop_token
        panel.message.configure(text=T("Cutting the question out ..."), fg=MUTED)
        panel.canvas.delete("page")

        def work():
            try:
                data = self._crop_bytes(info, qnum, width)
                problem = None
            except Exception:
                self._log(traceback.format_exc(), "err")
                data, problem = None, "the question could not be cut out of the page"
            self.events.put(("crop", (token, key, qnum, data, problem)))

        threading.Thread(target=work, daemon=True).start()

    def _crop_event(self, token, key, qnum, data, problem):
        if token != getattr(self, "crop_token", 0):
            return                       # a newer question was asked for
        if key != self._paper_key():
            return
        panel = getattr(self, "preview_panel", None)
        if panel is None or not panel.winfo_exists():
            return
        if problem or not data:
            panel.show_error(problem or "no image came back")
            return
        panel.show_crop(data, "Q%d" % qnum, (key, qnum))

    def _render_crop(self):
        """The window changed size: cut the same question again at the new width."""
        index = getattr(self, "q_active", -1)
        if 0 <= index < len(self.paper_items):
            self._show_crop(self.paper_items[index])

    def _highlight(self, index):
        widget = getattr(self, "q_list", None)
        if widget is None or not widget.winfo_exists():
            return
        if not (0 <= index < len(self.paper_items)):
            self.q_active = -1
            self._sync_add_button()
            self._crop_idle()
            return
        self.q_active = index
        widget.selection_clear(0, "end")
        widget.activate(index)
        widget.see(index)
        self._draw_q_list()
        self._sync_add_button()
        self._show_crop(self.paper_items[index])

    def _sync_add_button(self):
        button = getattr(self, "add_button", None)
        if button is None or not button.winfo_exists():
            return
        index = getattr(self, "q_active", -1)
        if 0 <= index < len(self.paper_items):
            item = self.paper_items[index]
            word = "Remove" if item in self.chosen else "Add"
            shown = "Q%d" % item[0] if item[1] is None else self._token(item)
            button.set_text(T("%s %s", T(word), shown))
            button.set_state(True)
        else:
            button.set_text(T("Add"))
            button.set_state(False)

    def _add_highlighted(self):
        index = getattr(self, "q_active", -1)
        if 0 <= index < len(self.paper_items):
            self._toggle_item(index)

    def _move_item(self, position, delta):
        """Move a chosen question up or down in his own list."""
        if not (0 <= position < len(self.chosen)):
            return
        target = position + delta
        if not (0 <= target < len(self.chosen)):
            return
        items = list(self.chosen)
        items[position], items[target] = items[target], items[position]
        self._reordering = items
        self.q_text.set(", ".join(self._token(one) for one in items))

    def _start_paper_fetch(self):
        """Bring the chosen paper into the cache, then show it in the panel below."""
        key = self._paper_key()
        if not all(key):
            return
        subject, year, session, paper = key
        self.fetching_paper = True
        self._set_status_key("Downloading the paper for the preview ...", (), ACCENT)
        self._set_wait("Downloading the paper ...")
        token = self.token

        def work():
            try:
                got = self.engine.fetch_file("qp", subject, paper, session,
                                             int(year), self.cache, self.avail,
                                             progress=False)
                path = got.get("path")
            except Exception:
                self._log(traceback.format_exc(), "err")
                path = None
            self.events.put(("preview_file", (token, key, path)))

        threading.Thread(target=work, daemon=True).start()

    def _preview_file_event(self, token, key, path):
        self.fetching_paper = False
        if key != self._paper_key():
            self._sync_wait()
            return
        panel = getattr(self, "papers_panel", None)
        if panel is None or not panel.winfo_exists():
            # the paper step is gone: the questions step has its own panel
            panel = getattr(self, "preview_panel", None)
            if panel is not None and panel.winfo_exists():
                if path is None:
                    panel.show_error("the paper could not be downloaded")
                    self._set_status_key("The paper could not be opened.", (), ERR)
                else:
                    self._refresh_cache_label()
                    self._preview_paper(path, panel)
                self._sync_wait()
                return
            if self.step == 3 and self.paper_key != self._paper_key():
                self._start_paper_read()
            self._sync_wait()
            return
        if path is None:
            panel.show_error("the paper could not be downloaded")
            self._set_status_key("The paper could not be opened.", (), ERR)
            return
        self._refresh_cache_label()
        self._preview_paper(path, panel)

    def _preview_paper(self, path, panel=None):
        """Show the paper in the panel beside the list. Nothing opens outside this window."""
        if panel is None:
            panel = getattr(self, "preview_panel", None)
        if panel is None or not panel.winfo_exists():
            return
        if not path or not Path(str(path)).exists():
            panel.show_error("the paper is not on disk: %s" % path)
            self._set_status_key("The paper could not be opened.", (), ERR)
            return
        panel.show(str(path))

    def _scroll_area(self, parent, height, width=200):
        """A small box that scrolls when it holds more rows than fit."""
        outer = tk.Frame(parent, bg="#F7F9FB", highlightthickness=1,
                         highlightbackground=LINE)
        canvas = tk.Canvas(outer, bg="#F7F9FB", highlightthickness=0, bd=0,
                           height=height, width=width)
        canvas.pack(side=side_start(), fill="both", expand=True)
        bar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        bar.pack(side=side_end(), fill="y")
        canvas.configure(yscrollcommand=bar.set)
        inner = tk.Frame(canvas, bg="#F7F9FB")
        window = canvas.create_window(0, 0, window=inner, anchor="nw")
        inner.bind("<Configure>",
                   lambda event: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>",
                    lambda event: canvas.itemconfigure(window, width=event.width))
        canvas.bind_all("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
        canvas.bind_all("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))
        return outer, inner

    def _token(self, item):
        question, part = item
        if part is None:
            return str(question)
        if "(" in part:
            letter, rest = part.split("(", 1)
            return "%d%s.%s" % (question, letter, rest.rstrip(")"))
        return "%d%s" % (question, part)

    def _draw_q_list(self):
        widget = getattr(self, "q_list", None)
        if widget is None or not widget.winfo_exists():
            return
        try:
            top = widget.yview()[0]
        except Exception:
            top = 0.0
        widget.delete(0, "end")
        chosen = set(self.chosen)
        active = getattr(self, "q_active", -1)
        for position, item in enumerate(self.paper_items):
            picked = item in chosen
            mark = "\u2713  " if picked else "   "
            token = self._token(item)
            row = (token + "  " + mark.strip()) if RTL else (mark + token)
            widget.insert("end", row)
            background = "#EAF2FC" if picked else "#FFFFFF"
            if position == active:
                background = "#D8E8FA"
            widget.itemconfig(widget.size() - 1,
                              foreground=INK if (picked or position == active) else MUTED,
                              background=background)
        widget.selection_clear(0, "end")
        # the list must not jump back to the top on every tick
        try:
            widget.yview_moveto(top)
            if 0 <= active < len(self.paper_items):
                widget.see(active)
        except Exception:
            pass

    def _show_chosen(self):
        box = getattr(self, "chosen_box", None)
        if box is None or not box.winfo_exists():
            return
        for child in box.winfo_children():
            child.destroy()
        if not self.chosen:
            tk.Label(box, text=T("Nothing chosen yet."), bg="#F7F9FB", fg=MUTED,
                     anchor=text_anchor(), font=self.f(9)).pack(
                fill="x", padx=10, pady=8)
        for position, item in enumerate(self.chosen):
            row = tk.Frame(box, bg="#F7F9FB")
            row.pack(fill="x", padx=6, pady=1)
            tk.Label(row, text=self._token(item), bg="#F7F9FB", fg=INK,
                     anchor=text_anchor(),
                     font=self.f(10)).pack(side=side_start(), fill="x",
                                                        expand=True, padx=gap(6, 0))
            PillButton(row, "\u00d7", lambda one=item: self._remove_item(one),
                       kind="ghost", height=20, pad_x=7, radius=4,
                       font=self.f(9)).pack(side=side_end())
            if position < len(self.chosen) - 1:
                PillButton(row, "\u2193", lambda p=position: self._move_item(p, 1),
                           kind="ghost", height=20, pad_x=7, radius=4,
                           font=self.f(9),
                           translate=False).pack(side=side_end(), padx=gap(2, 0))
            if position > 0:
                PillButton(row, "\u2191", lambda p=position: self._move_item(p, -1),
                           kind="ghost", height=20, pad_x=7, radius=4,
                           font=self.f(9),
                           translate=False).pack(side=side_end(), padx=gap(2, 0))
        count = getattr(self, "chosen_count", None)
        if count is not None and count.winfo_exists():
            if RTL:
                text = count_ar(len(self.chosen), "سؤال واحد مختار",
                                "سؤالين مختارين", "أسئلة مختارة", "سؤال مختار")
            else:
                text = "%d chosen" % len(self.chosen)
            count.configure(text=text, fg=INK if self.chosen else MUTED)
        error = getattr(self, "q_error_label", None)
        if error is not None and error.winfo_exists():
            error.configure(text=wrap_vis(self.q_error, self.ui_family(), 9, 420))

    def _remove_item(self, item):
        rest = [one for one in self.chosen if one != item]
        self.q_text.set(", ".join(self._token(one) for one in rest))

    def _sync_from_text(self):
        """The typed text decides what is chosen; the list shows it back."""
        text = self.q_text.get().strip()
        self.q_error = ""
        if not text:
            self.chosen = []
        else:
            try:
                parsed = self.engine.parse_selection(text, self.paper_parts,
                                                     self.paper_subs)
            except ValueError as exc:
                self.chosen = []
                self.q_error = str(exc)
                parsed = []
            if parsed:
                allowed = set(self.paper_items)
                self.chosen = [item for item in parsed if item in allowed]
                missing = [item for item in parsed if item not in allowed]
                if missing:
                    self.q_error = T("%s is not in this paper.",
                                     self._token(missing[0]))
        order = getattr(self, "_reordering", None)
        if order:
            self._reordering = None
            rank = {one: position for position, one in enumerate(order)}
            self.chosen.sort(key=lambda one: rank.get(one, 10 ** 6))
        self._draw_q_list()
        self._show_chosen()
        self._update_footer()

    def _on_q_click(self, event):
        index = self.q_list.nearest(event.y)
        if 0 <= index < len(self.paper_items):
            self._highlight(index)
        return "break"

    def _on_q_double(self, event):
        index = self.q_list.nearest(event.y)
        if 0 <= index < len(self.paper_items):
            self._highlight(index)
            self._toggle_item(index)
        return "break"

    def _on_q_key(self, _event=None):
        index = self.q_list.index("active")
        if 0 <= index < len(self.paper_items):
            self._highlight(index)
            self._toggle_item(index)
        return "break"

    def _on_q_move(self, delta):
        index = self.q_list.index("active")
        if index < 0:
            index = getattr(self, "q_active", -1)
        index = max(0, min(len(self.paper_items) - 1, index + delta))
        self._highlight(index)
        return "break"

    def _toggle_item(self, index):
        item = self.paper_items[index]
        chosen = [one for one in self.chosen if one != item]
        if item not in self.chosen:
            chosen.append(item)
        chosen.sort(key=lambda one: (one[0], one[1] or ""))
        self.q_active = index
        self.q_text.set(", ".join(self._token(one) for one in chosen))
        self._draw_q_list()
        self._sync_add_button()

    def _start_paper_read(self):
        """Read the chosen paper so its questions and parts can be listed."""
        key = self._paper_key()
        subject, year, session, paper = key
        if not (subject and year and session and paper) or self.loading:
            return
        self.loading = True
        self._set_status_key("Reading the paper ...", (), ACCENT)
        self._set_wait("Reading the paper and its questions ...")
        retry = getattr(self, "retry_paper_read", None)
        if retry is not None and retry.winfo_exists():
            retry.pack_forget()
        token = self.token

        def work():
            try:
                info = self.engine.read_paper(subject, paper, session, int(year),
                                              self.cache, self.avail, debug=False,
                                              progress=False)
            except Exception:
                self._log(traceback.format_exc(), "err")
                self.events.put(("paper", (token, key, ("error", None))))
                return
            if not info.get("available"):
                # the sites were asked and there is no exam under that code
                self.events.put(("paper", (token, key, ("missing", None))))
                return
            try:
                parts_ok = self.engine.parts_with_answers(info, self.cache, self.avail)
                info["parts_ok"] = parts_ok
                items = self.engine.available_items(info, parts_ok or {})
                payload = ("ok", (info, items))
            except Exception:
                self._log(traceback.format_exc(), "err")
                payload = ("error", None)
            self.events.put(("paper", (token, key, payload)))

        threading.Thread(target=work, daemon=True).start()

    def _paper_event(self, token, key, payload):
        if key != self._paper_key():
            return
        self.loading = False
        self._sync_wait()
        retry = getattr(self, "retry_paper_read", None)
        shown = retry is not None and retry.winfo_exists()
        state = payload[0] if isinstance(payload, tuple) and len(payload) == 2 else "ok"
        if state in ("missing", "error"):
            self.dead_papers.add((key[1], key[2], key[3]))
            self._paint_tiles()
            if state == "missing":
                self._set_status_key("This exam is not on the sites. Pick another "
                                     "paper.", (), WARN)
            else:
                self._set_status_key("Could not read the paper. Check the internet, "
                                     "then press Retry.", (), WARN)
            if shown:
                retry.pack(anchor=text_anchor(), pady=(10, 0))
            return
        info, items = payload[1]
        self.paper_key = key
        self.paper_info = info
        self.paper_items = items
        parts = info.get("parts_ok") or {}
        subs = info.get("subs_ok") or {}
        self.paper_parts = {q: [item[0] for item in parts.get(q) or []] for q in parts}
        self.paper_subs = {q: {letter: [sub[0] for sub in (subs.get(q, {}).get(letter) or [])]
                               for letter in (subs.get(q) or {})}
                           for q in (subs or {})}
        self._draw_q_list()
        self._sync_from_text()
        self._set_status_key("%d questions available.", (len(items),), OK)
        if shown:
            retry.pack_forget()
        self.q_active = -1
        self._sync_add_button()
        self._crop_idle()
        self.after(120, self._ensure_preview)

    def _ensure_preview(self):
        """The questions step shows the paper whether or not the button was used."""
        panel = getattr(self, "preview_panel", None)
        if panel is None or not panel.winfo_exists():
            return
        if getattr(panel, "photo", None) is not None:
            return
        tag = self._paper_tag()
        if tag:
            for suffix in ("_qp.pdf", ".pdf"):
                path = self.cache / (tag + suffix)
                try:
                    if path.exists():
                        self._preview_paper(str(path), panel)
                        return
                except OSError:
                    break
        if not getattr(self, "fetching_paper", False):
            self._start_paper_fetch()

    def _preview_from_papers(self):
        """The button on the paper step: straight to the questions step, paper beside."""
        if not all(self._paper_key()):
            self._set_status_key("Pick a paper first.", (), WARN)
            return
        self.preview_wanted = True
        if not self._ready(2):
            self._say_missing(3)
            return
        if self.step != 3:
            self.step = 3
            self.max_step = max(self.max_step, 3)
            self._render()
        self.after(120, self._ensure_preview)

    def _preview_log(self, detail):
        """Keep what happened on disk, so a failure on his machine can be read later."""
        try:
            self.cache.mkdir(parents=True, exist_ok=True)
            path = self.cache / "preview-errors.log"
            try:
                if path.stat().st_size > 200 * 1024:
                    kept = path.read_text(encoding="utf-8", errors="ignore")[-50000:]
                    path.write_text(kept, encoding="utf-8")
            except OSError:
                pass
            stamp = time.strftime("%Y-%m-%d %H:%M:%S")
            thread = "main" if threading.current_thread() is threading.main_thread() \
                else "worker"
            with open(path, "a", encoding="utf-8") as handle:
                handle.write("[%s] [%s]\n%s\n\n"
                             % (stamp, thread, str(detail).strip()))
        except Exception:
            pass

    def _preview_env(self):
        """One line about this machine, written once when the program opens."""
        try:
            import platform
            try:
                import pymupdf
                version = getattr(pymupdf, "__doc__", "") or ""
                pymupdf_line = "pymupdf ok"
            except Exception:
                pymupdf_line = "pymupdf MISSING"
            self._preview_log("preview start: python %s, tk %s, %s, %s"
                              % (platform.python_version(), self.tk.call("info",
                                                                         "patchlevel"),
                                 pymupdf_line, platform.platform()))
        except Exception:
            pass

    def start_preview(self, panel, path, page, zoom, fit_width=None,
                      fit_height=None):
        """Draw one page in the background. No Tk call happens in this thread."""
        panel.token = getattr(panel, "token", 0) + 1
        token = panel.token              # one counter per panel: no crossed answers
        key = (str(path), int(page), None if zoom is None else round(zoom, 2))
        room = None
        if zoom is None:
            room = fit_width if fit_width else None
            if not room:
                try:
                    room = max(200, panel.canvas.winfo_width() - 20)
                except Exception:
                    room = 600

        def work():
            data = None
            error = None
            count = 0
            index = int(page)
            used = float(zoom or 1.0)
            try:
                try:
                    import pymupdf as fitz
                except ImportError:
                    import fitz
                doc = fitz.open(str(path))
                count = doc.page_count
                if count < 1:
                    raise RuntimeError("the file has no pages")
                index = max(0, min(count - 1, index))
                if room:
                    # the whole page, not a cut-off top: fit the width AND the height
                    page_width = doc[index].rect.width or 1
                    page_height = doc[index].rect.height or 1
                    by_width = (room - 20) / float(page_width)
                    by_height = ((fit_height - 30) / float(page_height)
                                 if fit_height else by_width)
                    used = max(0.4, min(3.0, round(min(by_width, by_height), 2)))
                pix = doc[index].get_pixmap(matrix=fitz.Matrix(used, used))
                data = pix.tobytes("png")
                doc.close()
            except Exception as exc:
                error = "%s: %s" % (type(exc).__name__, exc)
            self.events.put(("preview_page",
                             (token, panel, index, count, used, data, error, key)))

        threading.Thread(target=work, daemon=True).start()

    def _preview_shown(self):
        """The page is on the canvas: now, and only now, the line can say so."""
        pass                     # the picture itself is the confirmation

    def _preview_page_event(self, token, panel, index, count, zoom, data, error,
                            key=None):
        """On the window's own thread: put the page on the canvas, then say it is there."""
        if token != getattr(panel, "token", 0):
            return                          # a newer page was asked for
        if panel is None or not panel.winfo_exists():
            return
        if error or not data:
            self._preview_log("preview failed: %s" % (error or "no image came back"))
            panel.show_error(error or "no image came back")
            self._set_status_key("The paper could not be opened.", (), ERR)
            return
        if not panel.draw(index, count, zoom, data):
            self._set_status_key("The paper could not be opened.", (), ERR)
            return
        if key is not None and key[2] is not None:
            entry = (count, round(zoom, 2), data)
            self.preview_cache[key] = entry
            self.preview_cache[(key[0], index, round(zoom, 2))] = entry
            while len(self.preview_cache) > 12:
                self.preview_cache.pop(next(iter(self.preview_cache)))
        self._preview_shown()

    def _paper_tag(self):
        """0680_11_s23 - the name the chosen paper must have in the cache."""
        subject, year, session, paper = self._paper_key()
        if not all((subject, year, session, paper)):
            return ""
        try:
            return str(self.engine.paper_tag(subject, paper, session, int(year)))
        except Exception:
            return ""

    # ------------------------------------------------------------ 5 answers
    def _step_answers(self):
        card = self._card("Answers", "The mark scheme, and where the two PDFs go.")
        CheckRow(card.inner, "Mark scheme (answers)", self.include_ms,
                 self.ui_family()).pack(anchor=text_anchor())
        folder = tk.Frame(card.inner, bg=PANEL)
        folder.pack(fill="x", pady=(16, 0))
        tk.Label(folder, text=T("Where the two PDFs go:"), bg=PANEL, fg=INK,
                 anchor=text_anchor(), font=self.f(10)).pack(
            side=side_start())
        self.outdir_label = tk.Label(folder, text=self.outdir.get(), bg=PANEL, fg=MUTED,
                                     anchor=text_anchor(), justify=text_justify(),
                                     font=self.mono_font)
        self.outdir_label.pack(side=side_start(), fill="x", expand=True,
                               padx=gap(10, 0))
        PillButton(folder, "Browse ...", self._browse, kind="ghost", height=28,
                   font=self.f(9)).pack(side=side_end())
        self._status_label(card.inner)
        self._set_status(self._summary(), MUTED)

    def _summary(self):
        key = self._paper_key()
        if not all(key):
            return ""
        subject, year, session, paper = key
        questions = ", ".join(self._token(item) for item in self.chosen)
        if RTL:
            return vis("%s · %s · %s · %s — الأسئلة: %s"
                       % (subject, year, tr(self.engine.SESSIONS[session][2]),
                          ("ورقة " + paper), questions))
        extras = getattr(self, "extra_picks", []) or []
        tail = ""
        if extras:
            total = sum(len(one.get("questions") or []) for one in extras)
            tail = T(" + %d from %d other papers", total, len(extras))
        return "%s · %s · %s · paper %s — questions: %s%s" % (
            subject, year, self.engine.SESSIONS[session][2], paper, questions, tail)

    def _browse(self):
        chosen = filedialog.askdirectory(parent=self, initialdir=self.outdir.get(),
                                         title=T("Where should the PDFs go?"))
        if chosen:
            self.outdir.set(chosen)
            label = getattr(self, "outdir_label", None)
            if label is not None and label.winfo_exists():
                label.configure(text=chosen)

    def _random_dialog(self):
        """How many questions, from how many papers, from which sessions."""
        if not self.subject.get():
            self._set_status_key("Pick a subject first.", (), WARN)
            return
        family = self.ui_family()
        window = tk.Toplevel(self)
        window.title(T("Random exam"))
        window.configure(bg=PANEL)
        try:
            window.transient(self)
        except Exception:
            pass
        window.resizable(False, False)
        answer = {"go": False}
        tk.Label(window, text=T("A random exam taken from more than one paper."),
                 bg=PANEL, fg=INK, anchor=text_anchor(), justify=text_justify(),
                 wraplength=360, font=(family, 10, "bold")).pack(
            fill="x", padx=22, pady=(20, 10))
        form = tk.Frame(window, bg=PANEL)
        form.pack(fill="x", padx=22)
        count_var = tk.StringVar(value="10")
        papers_var = tk.StringVar(value="3")
        for label, var in (("Questions:", count_var), ("Papers:", papers_var)):
            line = tk.Frame(form, bg=PANEL)
            line.pack(fill="x", pady=3)
            tk.Label(line, text=T(label), bg=PANEL, fg=INK, anchor=text_anchor(),
                     font=(family, 13)).pack(side=side_start())
            tk.Entry(line, textvariable=var, width=6, justify="center",
                     font=(family, 13), relief="flat", bd=0, highlightthickness=1,
                     highlightbackground=LINE).pack(side=side_end())
        tk.Label(form, text=T("Sessions:"), bg=PANEL, fg=INK, anchor=text_anchor(),
                 font=(family, 13)).pack(fill="x", pady=(10, 2))
        sessions = {}
        for code in ("M/J", "O/N", "F/M"):
            var = tk.BooleanVar(value=True)
            sessions[code] = var
            CheckRow(form, self.engine.SESSIONS[code][2], var, family).pack(
                anchor=text_anchor(), fill="x")

        def close(go):
            answer["go"] = go
            try:
                window.grab_release()
            except Exception:
                pass
            window.destroy()

        row = tk.Frame(window, bg=PANEL)
        row.pack(fill="x", padx=22, pady=(14, 18))
        PillButton(row, "Cancel", lambda: close(False), kind="ghost", height=30,
                   font=(family, 13)).pack(side=side_end(), padx=gap(8, 0))
        PillButton(row, "Start", lambda: close(True), kind="go", height=30,
                   font=(family, 10, "bold")).pack(side=side_end())
        window.update_idletasks()
        try:
            width = window.winfo_reqwidth()
            height = window.winfo_reqheight()
            x = self.winfo_rootx() + max(0, (self.winfo_width() - width) // 2)
            y = self.winfo_rooty() + max(0, (self.winfo_height() - height) // 3)
            window.geometry("%dx%d+%d+%d" % (width, height, x, y))
        except Exception:
            pass
        window.protocol("WM_DELETE_WINDOW", lambda: close(False))
        window.bind("<Escape>", lambda event: close(False))
        try:
            window.grab_set()
        except Exception:
            pass
        window.wait_window()
        if not answer["go"]:
            return
        try:
            count = max(1, min(60, int(count_var.get())))
        except (TypeError, ValueError):
            count = 10
        try:
            papers = max(1, min(10, int(papers_var.get())))
        except (TypeError, ValueError):
            papers = 3
        picked = [code for code, var in sessions.items() if var.get()]
        if not picked:
            self._set_status_key("Pick at least one session.", (), WARN)
            return
        self._start_random(count, papers, picked)

    def _start_random(self, count, papers_wanted, sessions):
        subject = self.subject.get()
        years = [int(one) for one in (self.years or []) if str(one).isdigit()][:6]
        if not years and self.year.get():
            try:
                years = [int(self.year.get())]
            except ValueError:
                years = []
        if not years:
            self._set_status_key("Pick a year first, so the papers can be found.", (),
                                 WARN)
            return
        self.loading = True
        self._set_status_key("Picking a random exam ...", (), ACCENT)
        self._set_wait("Reading a few papers for the random exam ...")
        self._sync_wait()
        token = self.token

        def work():
            found = []
            try:
                pool = []
                for year in years:
                    for code in sessions:
                        try:
                            codes = list(self.avail.papers(subject, year, code))
                        except Exception:
                            codes = []
                        for paper in codes:
                            pool.append((year, code, str(paper)))
                random.shuffle(pool)
                tried = 0
                for year, code, paper in pool:
                    if len(found) >= papers_wanted or tried >= papers_wanted * 3:
                        break
                    tried += 1
                    try:
                        info = self.engine.read_paper(subject, paper, code, year,
                                                      self.cache, self.avail,
                                                      debug=False, progress=False)
                        parts = self.engine.parts_with_answers(info, self.cache,
                                                               self.avail)
                        items = self.engine.available_items(info, parts or {})
                    except Exception:
                        continue
                    if not items:
                        continue
                    found.append(dict(subject=subject, paper=paper, session=code,
                                      year=year, items=list(items)))
            except Exception:
                self._log(traceback.format_exc(), "err")
                found = []
            self.events.put(("random", (token, found, count)))

        threading.Thread(target=work, daemon=True).start()

    def _random_event(self, token, found, count):
        self.loading = False
        self._sync_wait()
        if not found:
            self._set_status_key("No papers came back for a random exam.", (), WARN)
            return
        picks = []
        for entry in found:
            if len(picks) >= count:
                break
            picks.append(dict(subject=entry["subject"], paper=entry["paper"],
                              session=entry["session"], year=entry["year"],
                              questions=[random.choice(entry["items"])]))
        rounds = 0
        while sum(len(one["questions"]) for one in picks) < count and rounds < count * 10:
            rounds += 1
            entry = random.choice(found)
            target = next((one for one in picks
                           if (one["paper"], one["session"], one["year"])
                           == (entry["paper"], entry["session"], entry["year"])),
                          None)
            if target is None:
                target = dict(subject=entry["subject"], paper=entry["paper"],
                              session=entry["session"], year=entry["year"],
                              questions=[])
                picks.append(target)
            item = random.choice(entry["items"])
            if item not in target["questions"]:
                target["questions"].append(item)
        self.extra_picks = picks
        total = sum(len(one["questions"]) for one in picks)
        self._set_status_key("%d questions from %d papers.", (total, len(picks)), OK)
        self.max_step = max(self.max_step, 5)
        self.step = 5
        self._render()

    # ------------------------------------------------------------ 6 generate
    def _step_generate(self):
        card = self._card(None, None, fill_height=True)
        split = tk.Frame(card.inner, bg=PANEL)
        split.pack(fill="both", expand=True)

        panel_side = tk.Frame(split, bg=PANEL)
        panel_side.pack(side=side_end(), fill="both", expand=True, padx=gap(12, 0))
        self.exam_panel = PreviewPanel(panel_side, self, self.ui_family())
        self.exam_panel.pack(fill="both", expand=True)

        side = tk.Frame(split, bg=PANEL, width=380)
        side.pack(side=side_start(), fill="y")
        side.pack_propagate(False)
        row = tk.Frame(side, bg=PANEL)
        row.pack(fill="x")
        self.generate_button = PillButton(row, "Generate exam", self._generate,
                                          kind="go", height=46, pad_x=30, radius=9,
                                          font=self.f(13, "bold"),
                                          min_width=210)
        self.generate_button.pack(side=side_start())
        self.generate_button.set_state(not self.busy)
        self.extra_note = tk.Label(side, text="", bg=PANEL, fg=MUTED,
                                   anchor=text_anchor(), justify=text_justify(),
                                   wraplength=340, font=self.f(9))
        self.extra_note.pack(fill="x", pady=(8, 0))
        self.progress = ProgressBar(side, height=8)
        self.progress.pack(fill="x", pady=(14, 6))
        self.log_text = tk.Text(side, height=7, relief="flat", bd=0,
                                font=self.mono_font, bg="#F7F9FB", fg=INK,
                                highlightthickness=1, highlightbackground=LINE,
                                wrap="none")
        self.log_text.tag_configure("ok", foreground=GO)
        self.log_text.tag_configure("warn", foreground=WARN)
        self.log_text.tag_configure("err", foreground=ERR)
        self.log_text.pack(fill="both", expand=True)
        self.log_text.configure(state="disabled")
        for line, tag in self.log_lines:
            self._write_log(line, tag)
        self.result_label = tk.Label(side, text="", bg=PANEL, fg=OK,
                                     anchor=text_anchor(), justify=text_justify(),
                                     wraplength=340,
                                     font=self.f(11, "bold"))
        self.result_label.pack(fill="x", pady=(10, 0))
        self.files_label = tk.Label(side, text="", bg=PANEL, fg=INK,
                                    anchor="w", justify="left", font=self.mono_font,
                                    wraplength=340)
        self.files_label.pack(fill="x")
        self.ok_button = PillButton(side, "OK", self._acknowledge, kind="primary",
                                    height=32, pad_x=26,
                                    font=self.f(10, "bold"))
        self._show_extra_note()
        self._show_result()
        if self.result:
            self.exam_panel.show(self.result[0])
        else:
            self.exam_panel.hint(T("The exam shows here once it is built."))

    def _show_extra_note(self):
        label = getattr(self, "extra_note", None)
        if label is None or not label.winfo_exists():
            return
        extras = getattr(self, "extra_picks", []) or []
        if not extras:
            label.configure(text="")
            return
        total = sum(len(one.get("questions") or []) for one in extras)
        papers = sorted({(one["year"], one["session"], one["paper"]) for one in extras})
        label.configure(text=wrap_vis(
            T("Random exam: %d questions from %d papers.", total, len(papers)),
            self.ui_family(), 9, 340))

    def _generate(self):
        if self.busy:
            return
        key = self._paper_key()
        if not all(key):
            self._set_status_key("Pick a paper first.", (), WARN)
            return
        if not self.chosen and not getattr(self, "extra_picks", None):
            self._set_status_key("Choose at least one question.", (), WARN)
            return
        subject, year, session, paper = key
        outdir = Path(self.outdir.get()).expanduser()
        try:
            outdir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            show_error(self, T("Cannot use that output folder:\n%s", exc))
            return
        self.busy = True
        self.result = None
        self._show_result()
        self.generate_button.set_state(False)
        self.progress.start()
        self._set_status_key("Building ...", (), MUTED)
        self._set_wait("Building the exam ...")
        include_ms = bool(self.include_ms.get())
        chosen = list(self.chosen)

        def work():
            original = sys.stdout
            sys.stdout = QueueWriter(lambda text: self.events.put(("log", text)))
            try:
                info = self.paper_info
                if info is None or self.paper_key != key:
                    info = self.engine.read_paper(subject, paper, session, int(year),
                                                  self.cache, self.avail, debug=False,
                                                  progress=False)
                if not info.get("parts_ok"):
                    info["parts_ok"] = self.engine.parts_with_answers(
                        info, self.cache, self.avail)
                allowed = set(self.engine.available_items(info, info["parts_ok"] or {}))
                picked = [item for item in chosen if item in allowed]
                if not picked:
                    raise RuntimeError("nothing that was chosen is in this paper")
                picks = [dict(subject=subject, paper=paper, year=int(year),
                              session=session, questions=picked)]
                for extra in getattr(self, "extra_picks", []) or []:
                    picks.append(dict(extra))
                read = {(subject, int(year), session, paper): info}
                specs = self._make_specs(picks)
                try:
                    self.avail.remember_title(subject, paper, info.get("title"))
                    self.avail.remember_last(subject, int(year), session, paper)
                except Exception:
                    pass
                self.events.put(("progress", 0.35))
                q_pdf, ms_pdf = self.engine.build(
                    specs, outdir, False, self.engine.prepared_papers(read),
                    self.avail, self.cache)
                if ms_pdf and not include_ms:
                    Path(ms_pdf).unlink()
                    self.events.put(("log", "Mark scheme written and then removed "
                                            "(the option is off).\n", "warn"))
                    ms_pdf = None
                pack = ""
                try:
                    pieces = [Path(q_pdf)] + ([Path(ms_pdf)] if ms_pdf else [])
                    target = Path(q_pdf).with_suffix(".zip")
                    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
                        for piece in pieces:
                            z.write(str(piece), piece.name)
                    pack = str(target)
                except Exception:
                    self._log(traceback.format_exc(), "err")
                    self.events.put(("log", "the zip file could not be written\n",
                                     "warn"))
                self.events.put(("built", (q_pdf, ms_pdf, picked, pack)))
            except SystemExit as exc:
                self.events.put(("failed", str(exc) or "the script stopped"))
            except Exception:
                self.events.put(("failed", traceback.format_exc()))
            finally:
                sys.stdout = original

        threading.Thread(target=work, daemon=True).start()

    @staticmethod
    def _make_specs(picks):
        """One spec per paper, in the order he arranged, never re-sorted."""
        specs = []
        where = {}
        for pick in picks:
            key = (pick["subject"], pick["paper"], pick["session"], pick["year"])
            if key in where:
                target = specs[where[key]]
                for item in pick["questions"]:
                    if item not in target["questions"]:
                        target["questions"].append(item)
            else:
                where[key] = len(specs)
                specs.append(dict(pick, questions=list(pick["questions"])))
        return specs

    def _count_text(self, questions, items):
        if RTL:
            text = count_ar(questions, "سؤال واحد", "سؤالين", "أسئلة", "سؤال")
            if items != questions:
                text += " (%d عنصر)" % items
            return text
        text = "%d question%s" % (questions, "" if questions == 1 else "s")
        if items != questions:
            text += " (%d items)" % items
        return text

    def _built_event(self, questions_pdf, ms_pdf, picked, pack=""):
        key = self._paper_key()
        if all(key):
            self._mark_kept(self.engine.paper_tag(key[0], key[3], key[2],
                                                  int(key[1])))
        self._refresh_cache_label()
        self._check_cache_limit()
        self.busy = False
        self.generate_button.set_state(True)
        self.progress.set(1.0)
        self.progress.stop()
        questions = len({item[0] for item in picked})
        self.result = (str(questions_pdf), str(ms_pdf or ""), questions, len(picked),
                       str(pack or ""))
        panel = getattr(self, "exam_panel", None)
        if panel is not None and panel.winfo_exists():
            panel.show(str(questions_pdf))
        self._show_result()
        self._set_status_key("Done. %s.", (self._count_text(questions, len(picked)),), OK)
        files = Path(questions_pdf).parent
        lines = [str(files), Path(questions_pdf).name]
        if ms_pdf:
            lines.append(Path(ms_pdf).name)
        if pack:
            lines.append(Path(pack).name)
        message = T("Done. %s.", self._count_text(questions, len(picked)))
        message += "\n\n" + T("The files:") + "\n" + "\n".join(lines)
        try:
            show_info(self, message)
        except Exception:
            pass

    def _failed_event(self, detail):
        self.busy = False
        button = getattr(self, "generate_button", None)
        if button is not None:
            try:
                button.set_state(True)
            except Exception:
                pass
        bar = getattr(self, "progress", None)
        if bar is not None:
            try:
                bar.stop()
            except Exception:
                pass
        self.result = None
        self._show_result()
        detail = str(detail or "").strip()
        lines = [line.strip() for line in detail.splitlines() if line.strip()]
        last = lines[-1] if lines else ""
        self._append_log(detail + "\n", "err")
        self._set_status_key("Stopped with an error - the details are below.", (), ERR)
        message = T("The run stopped:") + "\n" + last[:400]
        try:
            show_error(self, message)
        except Exception:
            pass

    def _show_result(self):
        label = getattr(self, "result_label", None)
        button = getattr(self, "ok_button", None)
        files_label = getattr(self, "files_label", None)
        if label is None or not label.winfo_exists():
            return
        if not self.result:
            label.configure(text="")
            files_label.configure(text="")
            button.pack_forget()
            return
        questions_pdf, ms_pdf, questions, items = self.result[:4]
        pack = self.result[4] if len(self.result) > 4 else ""
        label.configure(text=wrap_vis(T("Done. %s.",
                                        self._count_text(questions, items)),
                                      self.ui_family(), 11, 860))
        names = ([Path(pack).name] if pack else [])
        names += [Path(questions_pdf).name] + ([Path(ms_pdf).name] if ms_pdf else [])
        files_label.configure(text=str(Path(questions_pdf).parent) + "\n"
                              + "\n".join(names))
        button.pack(anchor=text_anchor(), pady=(10, 0))

    def _acknowledge(self):
        self._set_status_key("Done. %s.", (self._count_text(
            self.result[2], self.result[3]) if self.result else "",), OK)

    # ------------------------------------------------------------ log + events
    def _write_log(self, text, tag=None):
        widget = getattr(self, "log_text", None)
        if widget is None or not widget.winfo_exists():
            return
        text = str(text)
        if _has_arabic(text):
            text = vis(text)
        widget.configure(state="normal")
        widget.insert("end", text, tag or ())
        widget.see("end")
        widget.configure(state="disabled")

    def _append_log(self, text, tag=None):
        text = str(text)
        self.log_lines.append((text, tag))
        if len(self.log_lines) > 400:
            self.log_lines = self.log_lines[-400:]
        self._write_log(text, tag)

    def _drain(self):
        try:
            while True:
                event = self.events.get_nowait()
                try:
                    self._dispatch(event)
                except Exception:
                    self._preview_log(traceback.format_exc())
                    self._set_status_key("Stopped with an error - the details are below.",
                                         (), ERR)
                    self._append_log(traceback.format_exc() + "\n", "err")
        except queue.Empty:
            pass
        self.after(120, self._drain)

    def _dispatch(self, event):
        """One event from a worker thread, on the window's own thread."""
        kind = event[0]
        if kind == "log":
            self._append_log(event[1], event[2] if len(event) > 2 else None)
        elif kind == "years":
            self._years_event(*event[1])
        elif kind == "papers":
            self._papers_event(*event[1])
        elif kind == "paper":
            self._paper_event(*event[1])
        elif kind == "built":
            self._built_event(*event[1])
        elif kind == "preview":
            self._preview_event(*event[1])
        elif kind == "preview_page":
            self._preview_page_event(*event[1])
        elif kind == "preview_file":
            self._preview_file_event(*event[1])
        elif kind == "combo":
            self._combo_event(*event[1])
        elif kind == "wait":
            self._set_wait(event[1])
        elif kind == "crop":
            self._crop_event(*event[1])
        elif kind == "random":
            self._random_event(*event[1])
        elif kind == "failed":
            self._failed_event(event[1])
        elif kind == "progress":
            bar = getattr(self, "progress", None)
            if bar is not None and bar.winfo_exists():
                bar.set(event[1])


AR.update({
    "This exam is not on the sites. Pick another paper.":
        "الامتحان ده مش موجود على المواقع. اختار ورقة تانية.",
    "%d papers found.": "الأوراق المتاحة: %d",
    "%d questions available.": "الأسئلة المتاحة في الورقة: %d",
    "Stopped with an error - the details are below.":
        "وقف بخطأ — التفاصيل تحت.",
    "The run stopped:": "التشغيل وقف:",
    "Cannot use that output folder:\n%s": "مش قادر أستخدم فولدر الحفظ ده:\n%s",
    "Where should the PDFs go?": "الملفين يتحفظوا فين؟",
})


def main():
    utf8_streams()
    set_language_globals(load_language())
    found = find_engine()
    if not found:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            APP_TITLE,
            wrap_vis(T("The pack script was not found.\n\nPut "
                       "cambridge_question_pack.py (v6.9) in the same folder as this "
                       "window:\n\n%s", HERE), "Segoe UI", 10, 430))
        return 2
    try:
        engine = load_engine(found[0])
    except SystemExit as exc:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(APP_TITLE,
                             wrap_vis(T("%s\n\nInstall it once with:\n\n    python -m "
                                        "pip install pymupdf",
                                        exc or "PyMuPDF is missing."),
                                      "Segoe UI", 10, 430))
        return 2
    except Exception:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(APP_TITLE,
                             wrap_vis(vis(tr("The pack script could not be opened:"
                                             "\n\n%s")
                                          .replace("%s",
                                                   traceback.format_exc(limit=1).strip())),
                                       "Segoe UI", 10, 430))
        return 2
    app = App(engine, found[0])
    app.mainloop()
    return 0


class PreviewPanel(tk.Frame):
    """The question paper itself, inside the questions step: no separate window.

    The page is drawn by a worker thread and handed back as PNG bytes; this panel
    only turns those bytes into a picture on its own canvas, on the main thread.
    """

    ZOOMS = (0.5, 0.75, 1.0, 1.25, 1.5, 2.0, 2.5, 3.0)

    def __init__(self, parent, app, family):
        super().__init__(parent, bg=PANEL, highlightthickness=1,
                         highlightbackground=LINE)
        self.app = app
        self.family = family
        self.path = None
        self.crop = None
        self.page = 0
        self.pages = 0
        self.zoom = 1.0
        self.photo = None
        self.fit = True
        self.manual_zoom = False
        self._fit_room = 0
        self.rowconfigure(1, weight=1)
        self.columnconfigure(0, weight=1)
        self._build()
        self.bind("<Configure>", self._resized)
        self.bind("<Map>", self._mapped)

    # ---------------- shell
    def _build(self):
        bar = tk.Frame(self, bg="#F7F9FB")
        bar.grid(row=0, column=0, sticky="ew")
        self.prev_button = PillButton(bar, "<", lambda: self.turn(-1), kind="ghost",
                                      height=24, pad_x=9,
                                      font=(self.family, 9, "bold"), translate=False)
        self.prev_button.pack(side=side_start(), padx=gap(8, 3), pady=5)
        self.next_button = PillButton(bar, ">", lambda: self.turn(1), kind="ghost",
                                      height=24, pad_x=9,
                                      font=(self.family, 9, "bold"), translate=False)
        self.next_button.pack(side=side_start(), padx=gap(0, 8), pady=5)
        self.page_label = tk.Label(bar, text="", bg="#F7F9FB", fg=INK,
                                   font=(self.family, 9))
        self.page_label.pack(side=side_start())
        self.fit_button = PillButton(bar, "Fit width", self.fit_width, kind="ghost",
                                     height=24, pad_x=9, font=(self.family, 8))
        self.fit_button.pack(side=side_end(), padx=gap(0, 8), pady=5)
        self.full_button = PillButton(bar, "Full screen", self._toggle_full,
                                      kind="ghost", height=24, pad_x=9,
                                      font=(self.family, 8))
        self.full_button.pack(side=side_end(), padx=gap(0, 6), pady=5)
        self.zoom_button = PillButton(bar, "+", lambda: self.zoom_by(1), kind="ghost",
                                      height=24, pad_x=9,
                                      font=(self.family, 13, "bold"), translate=False)
        self.zoom_button.pack(side=side_end(), padx=gap(0, 3), pady=5)
        self.zoom_label = tk.Label(bar, text="100%", bg="#F7F9FB", fg=INK, width=5,
                                   font=(self.family, 8))
        self.zoom_label.pack(side=side_end())
        self.zoom_out_button = PillButton(bar, "-", lambda: self.zoom_by(-1),
                                          kind="ghost", height=24, pad_x=9,
                                          font=(self.family, 13, "bold"),
                                          translate=False)
        self.zoom_out_button.pack(side=side_end(), pady=5)

        body = tk.Frame(self, bg="#8D97A3")
        body.grid(row=1, column=0, sticky="nsew")
        body.rowconfigure(1, weight=1)
        body.columnconfigure(1, weight=1)
        self.hr = tk.Canvas(body, height=16, bg="#EDF1F5", highlightthickness=0)
        self.hr.grid(row=0, column=1, sticky="ew")
        self.vr = tk.Canvas(body, width=16, bg="#EDF1F5", highlightthickness=0)
        self.vr.grid(row=1, column=0, sticky="ns")
        corner = tk.Canvas(body, width=16, height=16, bg="#E3E9EF",
                           highlightthickness=0)
        corner.grid(row=0, column=0)
        self.canvas = tk.Canvas(body, bg="#8D97A3", highlightthickness=0, bd=0,
                                xscrollincrement=20, yscrollincrement=20)
        self.canvas.grid(row=1, column=1, sticky="nsew")
        self.vbar = ttk.Scrollbar(body, orient="vertical", command=self.canvas.yview)
        self.vbar.grid(row=1, column=2, sticky="ns")
        self.hbar = ttk.Scrollbar(body, orient="horizontal",
                                  command=self.canvas.xview)
        self.hbar.grid(row=2, column=1, sticky="ew")
        self.canvas.configure(yscrollcommand=self._yscroll,
                              xscrollcommand=self._xscroll)
        self.canvas.bind("<Configure>", self._resized)
        self.canvas.bind("<MouseWheel>", self._wheel)
        self.canvas.bind("<Button-4>",
                         lambda event: self.canvas.yview_scroll(-1, "units"))
        self.canvas.bind("<Button-5>",
                         lambda event: self.canvas.yview_scroll(1, "units"))

        self.message = tk.Label(self, text="", bg=PANEL, fg=MUTED,
                                anchor=text_anchor(), justify=text_justify(),
                                wraplength=420, font=(self.family, 9))
        self.message.grid(row=2, column=0, sticky="ew", padx=8, pady=(4, 0))
        self.detail = tk.Label(self, text="", bg=PANEL, fg=ERR, anchor="w",
                               justify="left", wraplength=420,
                               font=(self.family, 8))
        self.open_button = PillButton(self, "Open it in the reader",
                                      self._open_reader, kind="ghost", height=26,
                                      font=(self.family, 9))
        self._idle()

    def _idle(self):
        self.message.configure(text="", fg=MUTED)
        self.detail.grid_remove()
        self.open_button.grid_remove()

    def _wheel(self, event):
        step = -1 if getattr(event, "delta", 0) > 0 else 1
        self.canvas.yview_scroll(step, "units")

    # ---------------- pages
    def hint(self, text=""):
        """Nothing to show yet: say what will show here, draw nothing."""
        self.path = None
        self.crop = None
        self.photo = None
        self.pages = 0
        self.canvas.delete("page")
        self.canvas.configure(scrollregion=(0, 0, 1, 1))
        self.page_label.configure(text="")
        self.zoom_label.configure(text="")
        self._idle()
        if text:
            self.message.configure(text=text, fg=MUTED)

    def show_crop(self, data, caption, item=None):
        """One question, cut out of the page: a snippet, not the whole paper."""
        try:
            photo = tk.PhotoImage(data=base64.b64encode(data).decode("ascii"))
        except Exception as exc:
            self.show_error("the question could not be drawn: %s" % exc)
            return False
        self.path = None
        self.crop = (data, caption, item)
        self.photo = photo
        self.pages = 0
        self.canvas.delete("page")
        try:
            spare = self.canvas.winfo_width() - photo.width()
        except Exception:
            spare = 0
        left = max(0, spare // 2) if spare > 0 else 0
        self.canvas.create_image(left, 0, image=photo, anchor="nw", tags="page")
        self.canvas.configure(scrollregion=(0, 0, max(photo.width(), left + 1),
                                            photo.height()))
        self.canvas.yview_moveto(0)
        self.canvas.xview_moveto(0)
        self.page_label.configure(text=caption)
        self.zoom_label.configure(text="")
        for button in (self.prev_button, self.next_button, self.zoom_button,
                       self.zoom_out_button, self.fit_button):
            try:
                button.set_state(False)
            except Exception:
                pass
        self._idle()
        self.hr.delete("all")
        self.vr.delete("all")
        return True

    def show(self, path):
        path = str(path)
        self.crop = None
        for button in (self.prev_button, self.next_button, self.zoom_button,
                       self.zoom_out_button, self.fit_button):
            try:
                button.set_state(True)
            except Exception:
                pass
        if path != self.path:
            self.path = path
            self.page = 0
            self.pages = 0
            self.fit = True
            self.manual_zoom = False
            try:
                # the old paper's page count is not this paper's page count
                self.page_label.configure(text="1 / ...")
            except Exception:
                pass
        self._request()

    def turn(self, step):
        if not self.pages:
            return
        page = max(0, min(self.pages - 1, self.page + step))
        if page != self.page:
            self.page = page
            self._request()

    def zoom_by(self, direction):
        if not self.path:
            return
        index = self.ZOOMS.index(min(self.ZOOMS, key=lambda z: abs(z - self.zoom)))
        index = max(0, min(len(self.ZOOMS) - 1, index + direction))
        if self.ZOOMS[index] != self.zoom:
            self.zoom = self.ZOOMS[index]
            self.fit = False
            self.manual_zoom = True
            self._request()

    def _toggle_full(self):
        getattr(self.app, "_toggle_full", lambda: None)()

    def fit_width(self):
        if not self.path:
            return
        self.fit = True
        self.manual_zoom = False
        self._request()

    def _resized(self, event=None):
        """The panel or its canvas changed size: fit the page again once it settles."""
        widget = getattr(event, "widget", None)
        if event is not None and widget is not self and widget is not self.canvas:
            return
        job = getattr(self, "_resize_job", None)
        if job is not None:
            try:
                self.after_cancel(job)
            except Exception:
                pass
        self._resize_job = self.after(200, self._resize_done)

    def _mapped(self, event=None):
        if event is not None and getattr(event, "widget", None) is not self:
            return
        self.after(80, self._request)

    def _resize_done(self):
        self._resize_job = None
        if self.crop and not self.path:
            getattr(self.app, "_render_crop", lambda: None)()
            return
        if not self.manual_zoom:
            self.fit = True           # a fitted page follows the window by itself
        self.refit()

    def refit(self):
        """The window changed size: a fitted page is drawn again at the new width."""
        if not self.path:
            return
        try:
            if not self.winfo_exists():
                return
        except Exception:
            return
        if self.fit:
            self._request()
        else:
            self._draw_rulers()

    def _request(self):
        if not self.path:
            return
        try:
            room = self.canvas.winfo_width()
        except Exception:
            room = 0
        if self.fit and (room < 200 or self.canvas.winfo_height() < 120):
            self.after(150, self._request)  # the panel has no size yet: wait a moment
            return
        key = None if self.fit else (self.path, self.page, round(self.zoom, 2))
        cached = self.app.preview_cache.get(key) if key is not None else None
        if cached is not None:
            pages, zoom, data = cached
            if self.draw(self.page, pages, zoom, data):
                self.app._preview_shown()
            return
        self._idle()
        self.message.configure(text=T("Drawing the page ..."), fg=MUTED)
        self.canvas.delete("page")
        self.canvas.create_text(max(60, self.canvas.winfo_width() / 2.0),
                                max(60, self.canvas.winfo_height() / 2.0),
                                text="...", fill="#FFFFFF", font=(self.family, 16),
                                tags="page")
        self.app.start_preview(self, self.path, self.page,
                               None if self.fit else self.zoom,
                               fit_width=room if self.fit else None,
                               fit_height=self.canvas.winfo_height()
                               if self.fit else None)

    def draw(self, page, pages, zoom, data):
        """Put the page on the canvas. True only when it is really there."""
        try:
            photo = tk.PhotoImage(data=base64.b64encode(data).decode("ascii"))
        except Exception as exc:
            self.show_error("the page could not be drawn: %s" % exc)
            return False
        self.page = int(page)
        self.pages = int(pages or self.pages)
        self.zoom = float(zoom or self.zoom)
        self.photo = photo
        self.canvas.delete("page")
        # a portrait page in a wide panel sits in the middle, not stuck to one edge
        try:
            spare = self.canvas.winfo_width() - photo.width()
        except Exception:
            spare = 0
        left = max(0, spare // 2) if spare > 0 else 0
        self.canvas.create_image(left, 0, image=photo, anchor="nw", tags="page")
        self.canvas.configure(scrollregion=(0, 0, max(photo.width(), left + 1),
                                            photo.height()))
        self.canvas.yview_moveto(0)
        self.canvas.xview_moveto(0)
        self.page_label.configure(text="%d / %d" % (self.page + 1, self.pages))
        self.zoom_label.configure(text="%d%%" % int(round(self.zoom * 100)))
        self._idle()
        self._draw_rulers()
        return True

    def show_error(self, detail):
        text = str(detail or "").strip().splitlines()
        last = text[-1] if text else ""
        self.canvas.delete("page")
        self.message.configure(text=T("I could not show the paper."), fg=ERR)
        self.detail.configure(text=last[:300])
        self.detail.grid(row=3, column=0, sticky="ew", padx=8, pady=(2, 0))
        if self.path and Path(self.path).exists():
            self.open_button.grid(row=4, column=0, sticky=text_anchor(),
                                  padx=8, pady=(6, 6))

    def _open_reader(self):
        if self.path:
            open_externally(self.path)

    def _xscroll(self, first, last):
        self.hbar.set(first, last)
        self._draw_rulers()

    def _yscroll(self, first, last):
        self.vbar.set(first, last)
        self._draw_rulers()

    def _draw_rulers(self):
        """A ruler along the top and the left, in centimetres of the real page."""
        width = max(1, self.canvas.winfo_width())
        height = max(1, self.canvas.winfo_height())
        x0 = self.canvas.canvasx(0)
        y0 = self.canvas.canvasy(0)
        per_cm = 72.0 / 2.54 * max(0.1, self.zoom)
        self.hr.delete("all")
        self.vr.delete("all")
        for horizontal, length, origin in ((True, width, x0), (False, height, y0)):
            canvas = self.hr if horizontal else self.vr
            step = per_cm / 2.0
            position = int(origin // step) * step
            while position < origin + length:
                screen = position - origin
                major = abs((position / per_cm) - round(position / per_cm)) < 0.02
                if horizontal:
                    canvas.create_line(screen, 16, screen, 5 if major else 10,
                                       fill="#7A8794")
                else:
                    canvas.create_line(16, screen, 5 if major else 10, screen,
                                       fill="#7A8794")
                if major:
                    label = "%d" % round(position / per_cm)
                    if horizontal:
                        canvas.create_text(screen + 2, 1, text=label, anchor="nw",
                                           fill="#5C6874", font=(self.family, 7))
                    else:
                        canvas.create_text(1, screen + 2, text=label, anchor="nw",
                                           fill="#5C6874", font=(self.family, 7))
                position += step



if __name__ == "__main__":
    sys.exit(main())
