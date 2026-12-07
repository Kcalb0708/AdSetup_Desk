# PRODUCT.md — 四平台广告自动申报桌面端

## Product Summary
Windows desktop automation workstation for mobile app ad-monetization operations. Replaces legacy fingerprint-browser RPA by driving the user's local Google Chrome across four platforms (**AppsFlyer**, **AppLovin MAX**, **AdMob**, **Firebase**), reading an input Excel sheet row-by-row, writing back collected IDs and embedded Firebase config files directly into a new `.xlsx` workbook, and providing live step-level diagnostics and per-platform fault-tolerant summaries.

## Primary Users & Usage Context
- **Users**: Internal publishing & monetization ops specialists on Windows 10/11 desktop PCs (office daylight environment, typically alongside WPS Office / Microsoft Excel and Google Chrome).
- **Task Frequency**: Daily batch runs of 1–30 apps per Excel table across multiple isolated Chrome work profiles.
- **Core Requirements**:
  - Export 14-column standard Excel template (`应用名` … `用户条款`).
  - Manage isolated Chrome work profiles, launch zero-popup visible login window, and toggle visible-reuse vs headless-silent execution.
  - Select/deselect each of the 4 platforms (all checked by default); select/deselect AppLovin MAX ad unit types (`REWARD`, `INTER`, `Banner`; `REWARD + INTER` default).
  - Real-time timestamped step logs, progress tracking, fault-tolerant skip on single-platform failure with end-of-run failure summary, and one-click open result Excel / folder.
  - Remember last UI settings locally (`%LOCALAPPDATA%\AutoAdShenbao\ui_settings.json`).

## Surface Mode
- **Mode**: `Operate` — task-completion desktop workstation. Clarity, scanability, native predictability, and immediate error/progress visibility take priority over ornament.
