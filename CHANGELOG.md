# Changelog

All notable changes to IGPack are recorded here.

The app version and the pack engine version move separately; the engine version is shown at the bottom of the app's sidebar.

## [1.60] - 2026-12-25

### Changed

- The pack engine (v6.12) now travels inside `IGPack.py`, so the app is a single file. On first run the built-in engine is unpacked once into `%LOCALAPPDATA%\PastPack` and used from there.
- There is no separate `cambridge_question_pack.py` to put beside the app any more.
- The installer puts the portable Python and the app in `%LOCALAPPDATA%\IGPack`.
