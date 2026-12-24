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
APP_VERSION = "1.14"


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
             "ghost": ("#EEF3F6", "#E1E9EF", INK),
             "quiet": ("#FFFFFF", "#F1F5F8", INK)}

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
             font=(family, 10)).pack(padx=22, pady=(22, 16))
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
               font=(family, 10), translate=False).pack(side=side_end())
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
             font=(family, 10)).pack(padx=22, pady=(22, 16))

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


class TileButton(tk.Canvas):
    """A big card for one choice: the year, the session, the paper."""

    def __init__(self, parent, text, command=None, height=66, min_width=150,
                 font=None, sub=""):
        self.text = text
        self.sub = sub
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
        if level > 0 and not self._dead and not self._active:
            # the halo: two faint rings just outside the card, so it looks lit
            rounded_rect(self, 0.5, 0.5, width - 0.5, height - 0.5, 12, "",
                         mix(PANEL, ACCENT, 0.10 * level), 2)
            rounded_rect(self, 1.2, 1.2, width - 1.2, height - 1.2, 11, "",
                         mix(PANEL, ACCENT, 0.22 * level), 1)
        rounded_rect(self, 2.5, 2.5, width - 2.5, height - 2.5, 9, fill, line,
                     2.2 if self._active else 1 + 0.7 * level)
        if self._active:
            self._draw_tick(width, height)
        inner = max(40, width - 26)
        text, font = fit_text(self.text, self._font, inner)
        if self.sub:
            sub_font = (self._font[0], max(8, int(font[1]) - 4))
            sub, sub_font = fit_text(self.sub, sub_font, inner)
        self.create_text(width / 2.0, height / 2.0 - (7 if self.sub else 0),
                         text=text, fill=fore, font=font)
        if self.sub:
            self.create_text(width / 2.0, height / 2.0 + 13, text=sub,
                             fill=mix(MUTED, ACCENT_DK, level * 0.5),
                             font=sub_font)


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
        self.canvas.configure(scrollregion=(0, 0, width,
                                            max(1, self.inner.winfo_reqheight())))
        if getattr(self, "_columns", None) != columns:
            self._columns = columns
            self.canvas.yview_moveto(0)     # a new shape starts at the top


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
                              anchor=text_anchor(), font=(family, 10))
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
                             font=(self.family, 10,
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
        self.side = tk.Frame(self, bg=SIDEBAR, width=196)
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
                 font=(self.ui_family(), 12, "bold"), anchor="w").pack(fill="x")
        tk.Label(words, text=T("Cambridge past papers"), bg=SIDEBAR, fg=SIDE_TEXT,
                 font=(self.ui_family(), 8), anchor="w").pack(fill="x")

        self.step_items = []
        for index, name in enumerate(self.STEPS):
            item = StepItem(self.side, index + 1, name, self.ui_family(),
                            lambda i=index: self._jump(i))
            item.pack(fill="x")
            self.step_items.append(item)

        foot = tk.Frame(self.side, bg=SIDEBAR)
        foot.pack(side="bottom", fill="x", pady=14)
        self.cache_label = tk.Label(foot, text="", bg=SIDEBAR, fg="#7C8A97",
                                    font=(self.ui_family(), 8),
                                    anchor=text_anchor(), cursor="hand2",
                                    justify=text_justify(), wraplength=168)
        self.cache_label.pack(fill="x", padx=16, pady=(0, 4))
        self.cache_label.bind("<Button-1>", lambda event: self._cache_dialog())
        version = "engine v%s" % getattr(self.engine, "VERSION", "6.9")
        tk.Label(foot, text=version, bg=SIDEBAR, fg="#6C7A89",
                 font=(self.ui_family(), 8), anchor="w").pack(fill="x", padx=16)

        right = tk.Frame(self, bg=BG)
        right.pack(side=side_start(), fill="both", expand=True)

        head = tk.Frame(right, bg=BG)
        head.pack(fill="x", padx=24, pady=(20, 6))
        titles = tk.Frame(head, bg=BG)
        titles.pack(side=side_start(), fill="x", expand=True)
        self.title_label = tk.Label(titles, text="", bg=BG, fg=INK,
                                    font=(self.ui_family(), 17, "bold"),
                                    anchor=text_anchor())
        self.title_label.pack(fill="x")
        self.subtitle_label = tk.Label(titles, text="", bg=BG, fg=MUTED,
                                       anchor=text_anchor(), justify=text_justify(),
                                       font=(self.ui_family(), 10))
        self.subtitle_label.pack(fill="x", pady=(2, 0))
        self.crumb_frame = tk.Frame(titles, bg=BG)
        self.crumb_frame.pack(fill="x", pady=(6, 0))
        corner = tk.Frame(head, bg=BG)
        corner.pack(side=side_end(), anchor="n")
        self.lang_button = PillButton(corner, "English" if self.lang == "ar" else "عربي",
                                      self.toggle_language, kind="quiet", height=28,
                                      font=(self.ui_family(), 9), translate=False)
        self.lang_button.pack(side=side_end())
        tk.Label(corner, text="v%s" % APP_VERSION, bg=BG, fg=MUTED,
                 font=(self.ui_family(), 8)).pack(side=side_end(), padx=gap(0, 8))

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
                                      font=(self.ui_family(), 12))
        self.next_button = PillButton(self.foot_mid, "Next", self._next,
                                      kind="primary", height=38, pad_x=34,
                                      font=(self.ui_family(), 12, "bold"))
        self.hint_label = tk.Label(self.foot, text="", bg=PANEL, fg=MUTED,
                                   anchor="center", justify="center",
                                   font=(self.ui_family(), 9))

    # ------------------------------------------------------------ helpers
    def _card(self, title, subtitle=None, fill_height=False):
        card = Card(self.body, page_bg=BG, pad=16, auto_height=not fill_height)
        if fill_height:
            card.pack(fill="both", expand=True, pady=(0, 12))
        else:
            card.pack(fill="x", pady=(0, 12))
        if title:
            tk.Label(card.inner, text=T(title), bg=PANEL, fg=INK,
                     font=(self.ui_family(), 12, "bold"),
                     anchor=text_anchor()).pack(fill="x")
        if subtitle:
            tk.Label(card.inner, text=T(subtitle), bg=PANEL, fg=MUTED,
                     anchor=text_anchor(), justify=text_justify(),
                     font=(self.ui_family(), 9)).pack(fill="x", pady=(1, 4))
        self._status_label(card.inner)          # what is happening comes first
        self.wait_area = tk.Frame(card.inner, bg=PANEL, height=30)
        self.wait_area.pack(fill="x")           # room for the waiting animation
        self.wait_area.pack_propagate(False)
        self.wait_canvas = tk.Canvas(self.wait_area, width=30, height=30, bg=PANEL,
                                     highlightthickness=0, bd=0)
        self.wait_label = tk.Label(self.wait_area, text="", bg=PANEL, fg=MUTED,
                                   anchor=text_anchor(),
                                   font=(self.ui_family(), 9))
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
                                     font=(self.ui_family(), 9))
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
        self.subject_scroll = TileScroll(card.inner, tile_width=235)
        self.subject_scroll.pack(fill="both", expand=True)
        self.subject_tiles = {}
        self.subject_codes = sorted(self.engine.SUBJECTS)
        for code in self.subject_codes:
            entry = self.engine.SUBJECTS[code]
            name = entry if isinstance(entry, str) else entry[0]
            tile = TileButton(self.subject_scroll.inner, code,
                              lambda c=code: self._pick_subject(c), height=92,
                              min_width=210, font=(self.ui_family(), 15, "bold"),
                              sub=name)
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
                 font=(self.ui_family(), 10, "bold")).grid(row=0, column=0,
                                                            sticky="ew")
        sessions_box = tk.Frame(grid, bg=PANEL)
        sessions_box.grid(row=1, column=0, sticky="nsew", pady=(4, 0))
        grid.rowconfigure(1, weight=1, minsize=116)   # a short window keeps them
        sessions_box.columnconfigure(0, weight=1)
        sessions_box.columnconfigure(1, weight=1)
        sessions_box.columnconfigure(2, weight=1)
        sessions_box.rowconfigure(0, weight=1)     # a few cards sit in the middle
        sessions_box.rowconfigure(2, weight=1)
        self.session_codes = ["M/J", "O/N", "F/M"]
        self.session_tiles = {}
        for code in self.session_codes:
            tile = TileButton(sessions_box, T(self.engine.SESSIONS[code][2]),
                              lambda c=code: self._pick_session(c), height=104,
                              min_width=240, font=(self.ui_family(), 13))
            self.session_tiles[code] = tile
        tk.Label(grid, text=T("Year"), bg=PANEL, fg=INK, anchor=text_anchor(),
                 font=(self.ui_family(), 10, "bold")).grid(row=2, column=0,
                                                            sticky="ew",
                                                            pady=(12, 0))
        self.years_scroll = TileScroll(grid, tile_width=190)
        self.years_scroll.grid(row=3, column=0, sticky="nsew", pady=(4, 0))
        grid.rowconfigure(3, weight=2)
        years_box = self.years_scroll.inner
        if not self.years:
            self.years = [str(year) for year in range(time.localtime().tm_year,
                                                      2009, -1)]
        self.year_tiles = {}
        for year in self.years:
            tile = TileButton(years_box, year, lambda y=year: self._pick_year(y),
                              height=84, min_width=200,
                              font=(self.ui_family(), 13, "bold"))
            self.year_tiles[year] = tile
        tk.Label(grid, text=T("A card that was grey was tried and had no exam."),
                 bg=PANEL, fg=MUTED, anchor=text_anchor(), justify=text_justify(),
                 wraplength=520, font=(self.ui_family(), 9)).grid(row=4, column=0,
                                                                   sticky="ew",
                                                                   pady=(8, 0))

        for tile in self.year_tiles.values():
            self.years_scroll.add(tile)

        def lay_out(event=None):
            self.years_scroll.layout()
            reflow_sessions()

        def reflow_sessions():
            width = sessions_box.winfo_width()
            if width < 80:
                return
            height = 104 if width > 760 else 82   # a narrow window keeps all three
            for index, tile in enumerate(self.session_tiles.values()):
                if int(tile.cget("height")) != height:
                    tile.configure(height=height)
                    tile._base_h = height
                tile.grid(row=1, column=index, padx=4, pady=4, sticky="ew")
            for column in range(3):
                sessions_box.columnconfigure(column, weight=1)

        grid.bind("<Configure>", lay_out)
        years_box.bind("<Configure>", lambda event: lay_out())
        sessions_box.bind("<Configure>", lambda event: lay_out())
        grid.after(0, lay_out)
        grid.after(120, lay_out)
        grid.after(400, lay_out)
        self._paint_tiles()
        self.retry_year_button = PillButton(card.inner, "Check again",
                                            self._check_combo, kind="ghost",
                                            height=28, font=(self.ui_family(), 9))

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
            anchor=text_anchor(), font=(self.ui_family(), 11, "bold"))
        self.paper_heading.pack(fill="x", pady=(0, 6))
        self.paper_scroll = TileScroll(grid, tile_width=210)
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
                                      height=28, font=(self.ui_family(), 9))
        self.undo_button.set_state(bool(self.paper.get()))
        self.undo_button.pack(side=side_start())
        self.retry_paper_button = PillButton(row, "Check again", self._check_combo,
                                             kind="ghost", height=28,
                                             font=(self.ui_family(), 9))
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
                     anchor=text_anchor(), font=(self.ui_family(), 9)).pack(
                fill="x", pady=10)
            return
        for code in codes:
            tile = TileButton(box, T("Paper %s", code),
                              lambda c=code: self._pick_paper(c), height=78,
                              min_width=200, font=(self.ui_family(), 12, "bold"))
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
                         font=(self.ui_family(), 9)).pack(pady=10)
                continue
            if not codes:
                header.configure(fg="#9AA5B1")
                tk.Label(body, text=wrap_vis(T("No papers in this session."),
                                             self.ui_family(), 9, 210),
                         bg="#F7F9FB",
                         fg="#9AA5B1", justify=text_justify(),
                         wraplength=210, anchor=text_anchor(),
                         font=(self.ui_family(), 9)).pack(fill="x", pady=12, padx=10)
                continue
            for paper in codes:
                selected = (code == self.session.get()
                            and str(paper) == self.paper.get())
                bg = "#E4EFFB" if selected else "#F7F9FB"
                line = tk.Frame(body, bg=bg)
                line.pack(fill="x")
                label = tk.Label(line, text=T("Paper %s", paper), bg=bg, fg=INK,
                                 anchor=text_anchor(),
                                 font=(self.ui_family(), 10,
                                       "bold" if selected else "normal"))
                label.pack(side=side_start(), fill="x", expand=True, padx=gap(10, 4),
                           pady=6)
                button = PillButton(line, "Selected" if selected else "Select",
                                    lambda s=code, p=paper: self._select_paper(s, p),
                                    kind="primary" if not selected else "ghost",
                                    height=24, pad_x=10,
                                    font=(self.ui_family(), 8))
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
                               font=(self.ui_family(), 8))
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
                                     height=26, font=(self.ui_family(), 9))
        self.add_button.pack(fill="x", pady=(6, 0))
        self.add_button.set_state(False)
        self.random_button = PillButton(side, "Random exam", self._random_dialog,
                                        kind="ghost", height=26,
                                        font=(self.ui_family(), 9))
        self.random_button.pack(fill="x", pady=(4, 0))

        tk.Label(side, text=T("Chosen questions"), bg=PANEL, fg=INK,
                 anchor=text_anchor(), font=(self.ui_family(), 10, "bold")).pack(
            fill="x", pady=(10, 2))
        outer, inner = self._scroll_area(side, 84, 300)
        outer.pack(fill="both", expand=True)
        self.chosen_box = inner
        self.chosen_count = tk.Label(side, text="", bg=PANEL, fg=INK,
                                     anchor=text_anchor(),
                                     font=(self.ui_family(), 10, "bold"))
        self.chosen_count.pack(fill="x", pady=(4, 0))
        self.q_error_label = tk.Label(side, text="", bg=PANEL, fg=ERR,
                                      anchor=text_anchor(), justify=text_justify(),
                                      wraplength=330, font=(self.ui_family(), 9))
        self.q_error_label.pack(fill="x", pady=(4, 0))
        self.retry_paper_read = PillButton(side, "Retry", self._start_paper_read,
                                           kind="ghost", height=28,
                                           font=(self.ui_family(), 9))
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
            # the paper step is gone: carry on with the questions step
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
                     anchor=text_anchor(), font=(self.ui_family(), 9)).pack(
                fill="x", padx=10, pady=8)
        for position, item in enumerate(self.chosen):
            row = tk.Frame(box, bg="#F7F9FB")
            row.pack(fill="x", padx=6, pady=1)
            tk.Label(row, text=self._token(item), bg="#F7F9FB", fg=INK,
                     anchor=text_anchor(),
                     font=(self.ui_family(), 10)).pack(side=side_start(), fill="x",
                                                        expand=True, padx=gap(6, 0))
            PillButton(row, "\u00d7", lambda one=item: self._remove_item(one),
                       kind="ghost", height=20, pad_x=7, radius=4,
                       font=(self.ui_family(), 9)).pack(side=side_end())
            if position < len(self.chosen) - 1:
                PillButton(row, "\u2193", lambda p=position: self._move_item(p, 1),
                           kind="ghost", height=20, pad_x=7, radius=4,
                           font=(self.ui_family(), 9),
                           translate=False).pack(side=side_end(), padx=gap(2, 0))
            if position > 0:
                PillButton(row, "\u2191", lambda p=position: self._move_item(p, -1),
                           kind="ghost", height=20, pad_x=7, radius=4,
                           font=(self.ui_family(), 9),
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
                if not info.get("available"):
                    raise RuntimeError("no question numbers could be read")
                parts_ok = self.engine.parts_with_answers(info, self.cache, self.avail)
                info["parts_ok"] = parts_ok
                items = self.engine.available_items(info, parts_ok or {})
                payload = (info, items)
            except Exception:
                self._log(traceback.format_exc(), "err")
                payload = None
            self.events.put(("paper", (token, key, payload)))

        threading.Thread(target=work, daemon=True).start()

    def _paper_event(self, token, key, payload):
        if key != self._paper_key():
            return
        self.loading = False
        retry = getattr(self, "retry_paper_read", None)
        shown = retry is not None and retry.winfo_exists()
        if payload is None:
            self.dead_papers.add((key[1], key[2], key[3]))
            self._paint_tiles()
            self._set_status_key("Could not read the paper. Check the internet, then "
                                   "press Retry.", (), WARN)
            if shown:
                retry.pack(anchor=text_anchor(), pady=(10, 0))
            return
        info, items = payload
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
                 anchor=text_anchor(), font=(self.ui_family(), 10)).pack(
            side=side_start())
        self.outdir_label = tk.Label(folder, text=self.outdir.get(), bg=PANEL, fg=MUTED,
                                     anchor=text_anchor(), justify=text_justify(),
                                     font=self.mono_font)
        self.outdir_label.pack(side=side_start(), fill="x", expand=True,
                               padx=gap(10, 0))
        PillButton(folder, "Browse ...", self._browse, kind="ghost", height=28,
                   font=(self.ui_family(), 9)).pack(side=side_end())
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
                     font=(family, 10)).pack(side=side_start())
            tk.Entry(line, textvariable=var, width=6, justify="center",
                     font=(family, 10), relief="flat", bd=0, highlightthickness=1,
                     highlightbackground=LINE).pack(side=side_end())
        tk.Label(form, text=T("Sessions:"), bg=PANEL, fg=INK, anchor=text_anchor(),
                 font=(family, 10)).pack(fill="x", pady=(10, 2))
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
                   font=(family, 10)).pack(side=side_end(), padx=gap(8, 0))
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
                                          font=(self.ui_family(), 13, "bold"),
                                          min_width=210)
        self.generate_button.pack(side=side_start())
        self.generate_button.set_state(not self.busy)
        self.extra_note = tk.Label(side, text="", bg=PANEL, fg=MUTED,
                                   anchor=text_anchor(), justify=text_justify(),
                                   wraplength=340, font=(self.ui_family(), 9))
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
                                     font=(self.ui_family(), 11, "bold"))
        self.result_label.pack(fill="x", pady=(10, 0))
        self.files_label = tk.Label(side, text="", bg=PANEL, fg=INK,
                                    anchor="w", justify="left", font=self.mono_font,
                                    wraplength=340)
        self.files_label.pack(fill="x")
        self.ok_button = PillButton(side, "OK", self._acknowledge, kind="primary",
                                    height=32, pad_x=26,
                                    font=(self.ui_family(), 10, "bold"))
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
                                      font=(self.family, 10, "bold"), translate=False)
        self.zoom_button.pack(side=side_end(), padx=gap(0, 3), pady=5)
        self.zoom_label = tk.Label(bar, text="100%", bg="#F7F9FB", fg=INK, width=5,
                                   font=(self.family, 8))
        self.zoom_label.pack(side=side_end())
        self.zoom_out_button = PillButton(bar, "-", lambda: self.zoom_by(-1),
                                          kind="ghost", height=24, pad_x=9,
                                          font=(self.family, 10, "bold"),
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
