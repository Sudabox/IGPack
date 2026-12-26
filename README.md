# IGPack

**Build a custom question pack, and its matching mark scheme, from Cambridge IGCSE past papers.**

[![Latest release](https://img.shields.io/github/v/release/Sudabox/igpack?label=release)](https://github.com/Sudabox/igpack/releases/latest)
[![License](https://img.shields.io/github/license/Sudabox/igpack)](LICENSE)
[![Platform](https://img.shields.io/badge/platform-Windows%2010%20%7C%2011-0f766e)](#requirements)

IGPack is a small Windows app for teachers, tutors and students who work from Cambridge IGCSE past papers. Pick a subject, a year and a paper, tick the questions you want, and it writes two PDFs: a question pack with just those questions, and the matching mark scheme. The interface works in English and Arabic.

## What it does

- Choose a subject, a year and session, and a paper.
- Pick questions by ticking them in a list, or by typing numbers and ranges (`1-5`, `7a`, `9(b)`).
- Get a question pack PDF and a mark scheme PDF, cut from the paper you selected.
- Preview the paper inside the app while you choose, so you are not guessing from question numbers alone.

Nothing about the source paper is rewritten or re-typeset: the questions are cut out of the original PDF and placed into the pack, so the wording, diagrams and numbering stay as Cambridge published them.

## Features

- **Six-step wizard** - Subject, Year, Paper, Questions, Answers, Generate. Each step stays editable, and the sidebar shows where you are.
- **Paper preview** - zoom from 50% to 300%, fit to width, page turning, all inside the window. No separate PDF reader opens.
- **Two ways to pick questions** - tick them, or type a list with ranges and parts.
- **Mark scheme optional** - include it or leave it out.
- **Paper cache** - downloaded papers are kept in a cache folder with a size readout and a clear button, so nothing is downloaded twice.
- **English and Arabic** - one button flips the whole interface, right-to-left included, and the app remembers your choice.
- **Light and dark themes** - Aero Light and Dark Mode, also remembered.

## Requirements

| | |
|---|---|
| OS | Windows 10 or 11 |
| Python | None needed - the installer brings its own |
| Internet | Needed the first time, to download papers |
| Disk | About 25 MB for the portable Python, plus the papers you download |

If you would rather run it from source, you need Python 3.8 or newer with tkinter, and PyMuPDF.

## Install

### One line in PowerShell

```powershell
irm https://github.com/Sudabox/igpack/releases/latest/download/install.ps1 | iex
```

Paste it into PowerShell and press Enter. The script:

1. Looks for a Python 3 that has tkinter. If there is none, it downloads a portable Python 3.12 (about 22 MB, once) into `%LOCALAPPDATA%\IGPack` and uses that. Nothing is installed system-wide and no admin rights are needed.
2. Checks for PyMuPDF and installs it once into that Python if it is missing.
3. Downloads IGPack and opens the window.

IGPack is refreshed on every run, so you always get the latest build. If a pack engine is already sitting next to it, that copy is never overwritten.

### Or the installer file

Download `IGPack-Install.bat` from the [latest release](https://github.com/Sudabox/igpack/releases/latest) and double-click it. It runs the same steps and pauses on any error so you can read the message.

### From source

```bat
git clone https://github.com/Sudabox/igpack.git
cd IGPack
python -m pip install pymupdf
python IGPack.py
```

`IGPack.py` is one file and carries its own copy of the pack engine, so that is all you need. The repo also keeps the engine as a separate file for development, and the app uses that one when it sits beside it.

## How to use it

1. **Subject** - pick the subject the pack is built from.
2. **Year** - pick the year and the session (May/June, October/November or February/March). Only that one combination is checked, so a paper that was not sat in that session will not be offered.
3. **Paper** - pick the paper code for that session.
4. **Questions** - tick the questions you want, or type their numbers. Ranges and parts work: `1-5, 7a, 9(b)`.
5. **Answers** - include the mark scheme or not, and choose the folder the two PDFs go into.
6. **Generate** - one button. It downloads the paper if it is not cached yet, cuts the questions out and writes the PDFs.

## Output files

| What you built | Files written |
|---|---|
| One paper | `0625_11_s20-questions.pdf` and `0625_11_s20-mark-scheme.pdf` |
| Several papers | `0625-questions.pdf` and `0625-mark-scheme.pdf` |

The name is the subject code, the paper number, the session letter and the year, the same naming the engine has always used.

## Where it keeps things

- **The app:** `%LOCALAPPDATA%\IGPack`, where the installer puts the portable Python and `IGPack.py`.
- **Papers cache:** `%LOCALAPPDATA%\PastPack\papers`. The folder keeps its old name on purpose: it is where existing installs already keep their papers, and renaming it would lose them.
- **Settings:** `cambridge_pack_ui.json`, next to the app. It stores the language and theme you picked.
- **Your PDFs:** wherever you chose in step 5. Never the cache folder.

Papers you generated a pack from stay in the cache. A paper you only previewed is removed when you close the app. When the cache passes 1 GB, the app tells you and offers to clear the papers you did not use.

## Supported subjects

| Code | Subject | Code | Subject |
|---|---|---|---|
| 0417 | Information and Communication Technology | 0510 | English Second Language (oral endorsement) |
| 0450 | Business Studies | 0580 | Mathematics |
| 0455 | Economics | 0610 | Biology |
| 0471 | Travel and Tourism | 0620 | Chemistry |
| 0478 | Computer Science | 0625 | Physics |
| 0500 | English First Language | 0680 | Environmental Management |

## Version numbers

Two versions are shown, and they are different things:

- **App version** (for example `v1.56`) - the window you see. This is what the releases are numbered by.
- **Engine version** - the pack engine that does the PDF work, listed at the bottom of the sidebar. It ships inside `IGPack.py`.

## Troubleshooting

**"PyMuPDF is missing."**
Run `python -m pip install pymupdf` with the same Python that runs the app.

**No papers listed for a year or session.**
The public archives do not have that session for that paper. Try another session, or add the year manually and scan again.

**The window does not open at all.**
Run the install line again. It reports each step it takes and stops on an error with the reason, instead of closing silently.

**Is anything installed on my PC?**
No. The portable Python, PyMuPDF and IGPack live inside `%LOCALAPPDATA%\IGPack`, and the papers it downloads live in `%LOCALAPPDATA%\PastPack`. Delete those two folders and the app is gone.

**Does it work offline?**
Yes, for any paper already in the cache. Downloading a new paper needs a connection.

**Mac or Linux?**
Not supported. The app is Python and tkinter, but the installer and the launcher are Windows-only and that is the only setup it is tested on.

## Copyright and disclaimer

Copyright in Cambridge examination papers and mark schemes remains with Cambridge Assessment International Education. IGPack claims no rights in them, and the copyright line above is separate from the software license below.

IGPack does not host or distribute Cambridge examination papers or mark schemes. The application retrieves files that are already publicly available on third-party websites, at the user's request. Copyright in those papers remains with Cambridge Assessment International Education. IGPack is an independent tool and is not affiliated with, endorsed by, or connected to Cambridge Assessment International Education.

## License

MIT. See [LICENSE](LICENSE).
