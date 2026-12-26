# Changelog

All notable changes to IGPack are recorded here.

The app version and the pack engine version move separately; the engine version is shown at the bottom of the app's sidebar.

## [1.63] - 2026-12-26

### Fixed

- An engine file sitting beside the app that is older than the engine carried inside `IGPack.py` is now ignored. The newer built-in engine (v6.12) is used instead of quietly running an engine from months ago.

## [1.60] - 2026-12-25

### Changed

- The pack engine (v6.12) now travels inside `IGPack.py`, so the app is a single file. On first run the built-in engine is unpacked once into `%LOCALAPPDATA%\PastPack` and used from there.
- There is no separate `cambridge_question_pack.py` to put beside the app any more.
- The installer puts the portable Python and the app in `%LOCALAPPDATA%\IGPack`.
