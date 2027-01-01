# ViluCell

<p align="left">
  <a href="https://github.com/Aleafsabir/vilucell-releases/releases/latest"><img alt="Latest Release v0.20.0" src="https://img.shields.io/badge/release-v0.20.0-0B5F6D?style=flat-square"></a>
  <img alt="Windows 10/11 x64" src="https://img.shields.io/badge/Windows-10%20%2F%2011%20x64-0B5F6D?style=flat-square">
  <img alt="Written in Pure Rust" src="https://img.shields.io/badge/built%20with-Pure%20Rust-1D6F7D?style=flat-square&logo=rust&logoColor=white">
  <img alt="Excel .xlsx Compatible" src="https://img.shields.io/badge/format-.xlsx%20native-0B5F6D?style=flat-square">
  <img alt="License: MIT OR Apache-2.0" src="https://img.shields.io/badge/license-MIT%20%2F%20Apache--2.0-3B6E5C?style=flat-square">
</p>

**ViluCell** is a fast, local-first, pure-Rust desktop spreadsheet built for **Finance, Tax, Business Ops, and Analytics**. It combines native Microsoft Excel `.xlsx` compatibility, Excel 365 dynamic arrays, Google Sheets power functions, live cross-workbook links, built-in pre-filing audit tools, and interactive dashboards — completely **offline-first**, with **zero subscription** and **zero telemetry**.

> **Releases-Only Repository:** This public repository hosts official signed Windows release packages and update metadata for ViluCell. It contains **no source code**.

[Download & Install](#download--install-windows-10--11-x64) · [Automatic Updates](#automatic-signed-in-app-updates) · [Features](#detailed-feature-breakdown) · [File Formats](#file-format-compatibility) · [Uninstall](#uninstalling) · [License & Attribution](#license--attribution)

---

## Download & Install (Windows 10 / 11 x64)

- **Direct Installer Download (`v0.20.0`):** **[ViluCell-Setup-0.20.0-windows-x64.zip](https://github.com/Aleafsabir/vilucell-releases/releases/download/v0.20.0/ViluCell-Setup-0.20.0-windows-x64.zip)**
- **Latest Releases Page:** **[github.com/Aleafsabir/vilucell-releases/releases/latest](https://github.com/Aleafsabir/vilucell-releases/releases/latest)**

### 3-Step Install (Zero Admin UAC · Zero External DLLs)

1. **Extract the ZIP:** Download **`ViluCell-Setup-0.20.0-windows-x64.zip`**, right-click it, and choose **Extract All...** *(do not run directly from inside Windows Explorer's ZIP preview)*.
2. **Run the 1-Click Installer:** Open the extracted folder and double-click **`Install-ViluCell.cmd`**.
3. **Approve First-Run SmartScreen:** Because ViluCell releases are independently published and not yet EV Authenticode-signed, Windows Defender SmartScreen may display *"Windows protected your PC"* on first launch. Confirm the download came from `https://github.com/Aleafsabir/vilucell-releases/releases`, then click **More info** -> **Run anyway**.

### What the Installer Sets Up

- Installs self-contained pure-Rust binaries (`ViluCell.exe` and `vilucell-cli.exe`) to `%LOCALAPPDATA%\ViluCell` — **no Administrator UAC prompt** and **no external runtimes or DLLs required**.
- Creates **Start Menu** and **Desktop** shortcuts.
- Registers **ViluCell** in Windows **Settings -> Apps -> Installed apps** for clean one-click removal.
- Adds **ViluCell** to the `.xlsx` / `.csv` **Open With** menu without changing your default Microsoft Excel association.
- Adds `%LOCALAPPDATA%\ViluCell` to your user `PATH` so `vilucell-cli` is available in newly opened terminals.
- Launches ViluCell automatically when installation finishes.

### Release Assets

| File | Purpose |
| --- | --- |
| `ViluCell-Setup-0.20.0-windows-x64.zip` | **Recommended for new installs** — 1-click per-user Windows installer (`ViluCell.exe`, `vilucell-cli.exe`, install/uninstall scripts) |
| `ViluCell-0.20.0-windows-x64.zip` | Slim update archive (`ViluCell.exe` + `vilucell-cli.exe`) downloaded automatically by the in-app updater |
| `latest.json` & `latest.json.sig` | Release metadata manifest and detached **Ed25519** cryptographic signature |
| `SHA256SUMS.txt` | **SHA-256** checksums for all downloadable ZIP archives |

---

## Automatic Signed In-App Updates

Once installed, you never need to manually re-download the installer for future versions:

- **Background Startup Check:** ViluCell checks for newer signed releases quietly in the background on launch.
- **Manual Check Anytime:** Go to **Help -> Check for Updates** or press **`Ctrl+Shift+P`** and run **Check for Updates**.
- **1-Click Update & Restart:** Click **Update & Restart** to download, verify, swap binaries, and relaunch with **zero data loss** — your settings, saved templates, and local recovery data in `%APPDATA%\ViluCell` stay untouched.
- **End-to-End Cryptographic Verification:** Every `latest.json` manifest is verified against ViluCell's embedded **Ed25519** public key (`latest.json.sig`) before any download begins, and every update archive is checked against its signed **SHA-256** digest before extraction.

To manually verify a downloaded archive in PowerShell, compare its hash against `SHA256SUMS.txt`:

```powershell
Get-FileHash .\ViluCell-Setup-0.20.0-windows-x64.zip -Algorithm SHA256
```

---

## Detailed Feature Breakdown

### Vilu Deep Lagoon Design, Command Palette & Autosave
- **Vilu Deep Lagoon (Light & Dark):** High-contrast, glare-free analytical interface designed for long spreadsheet sessions in either Light or Dark mode.
- **Keyboard-First Command Palette (`Ctrl+Shift+P`):** Instantly search and run commands, jump to sheets, tables, or defined names, toggle dark mode, open audit/links drawers, or check for updates.
- **60-Second Local Crash-Recovery Autosave:** Workbooks are automatically snapshotted locally every 60 seconds (`%APPDATA%\ViluCell\recovery`) so unexpected power loss or crashes never cost hours of work.

### 545+ Functions (Excel 365 + Google Sheets Exclusives)
- **Excel 365 & Dynamic Arrays:** Full spilling array engine including `XLOOKUP`, `FILTER`, `SORT`, `UNIQUE`, `LET`, `LAMBDA`, `GROUPBY`, `PIVOTBY`, `TRIMRANGE`, `REGEXTEST`, `REGEXEXTRACT`, `REGEXREPLACE`, and offline `FILTERXML`, alongside structured table references.
- **Google Sheets Power Functions:** `QUERY` (SQL-like queries directly over ranges), `ARRAYFORMULA`, `SPLIT`, `JOIN`, `FLATTEN`, `SORTN`, `COUNTUNIQUE`, `COUNTUNIQUEIFS`, `REGEXMATCH`, `ARRAY_CONSTRAIN`, `ISBETWEEN`, `ISEMAIL`, `ISURL`, `EPOCHTODATE`, `TO_*` conversion functions, operator functions, and in-cell `=SPARKLINE(...)` charts.

### Live Cross-Workbook Links & Local Data Connectors
- **Live Cross-Workbook Formulas:** Reference external workbooks using standard Excel syntax (`='[Book2.xlsx]Sheet1'!A1`) or `=IMPORTRANGE(...)` across open ViluCell workbooks with **live cross-workbook recalculation on edit**, plus seamless **closed `.xlsx` disk fallback** when the source file isn't open.
- **Local & Web Data Connectors:** Pull external data straight into cells with `IMPORTCSV`, `IMPORTTEXT`, `IMPORTJSON`, `IMPORTFOLDER`, `IMPORTDATA`, and `IMAGE`.
- **Links & Connections Manager:** Inspect every external link and connector from one drawer with one-click **Refresh All**, **Relink Path** (when files move), and **Freeze to Values** for cleanly archiving final tax filings or financial packs.

### Finance, Tax & Business Ops Template Gallery + Custom Builder
- **8 Built-In Parameterized Templates:**
  1. **GST & Tax Filing Summary**
  2. **Invoice & Tax Receipt**
  3. **12-Month P&L & Cash Flow**
  4. **Withholding & BPT Estimator**
  5. **Inventory & Reorder Control**
  6. **Sales & CRM Pipeline**
  7. **Payroll & Expense Ledger**
  8. **Executive KPI Dashboard**
- **Interactive Custom Schema Builder & User Gallery:** Define custom columns, types, and calculated fields to scaffold ready-to-use workbooks, then **Save to Gallery** (`%APPDATA%\ViluCell\templates`) for one-click reuse across periods or clients.

### Built-In Finance & Pre-Filing Audit Tools
- **Sheet Health Audit:** Scans your workbook before review or filing to flag hardcoded numbers inside formula columns, inconsistent column formulas, formula errors (`#REF!`, `#DIV/0!`, `#VALUE!`, `#N/A`, `#NAME?`), circular references, and broken external links.
- **Cell-by-Cell Workbook Diff:** Compare two versions of a workbook side-by-side to inspect exact value and formula changes across sheets.
- **Formula Step-Evaluator:** Break down complex nested formulas step-by-step to inspect intermediate results and verify calculation logic.

### Dashboard Canvas Sheet, Filter Presets & Pivot Analytics
- **12-Column Responsive Dashboard Canvas:** Add dedicated dashboard sheets via **`+ Dashboard`**, switch cleanly between **Edit** and **Present** modes, arrange **5 widget types** (*KPI Card*, *Chart*, *Table View*, *Filter Strip*, and *Text Note*), wire up the **Auto-Wired Global Filter Bar**, or generate a starter layout with **1-Click Auto-Build**.
- **Filter Presets (Bookmarks):** Save and restore named filter states with one click to move between management, department, or period views instantly.
- **PivotTables, PivotCharts, Slicers & Timelines:** Build PivotTables and PivotCharts with on-chart field filter buttons, plus multi-pivot **Slicers** and **Date Timelines**.
- **Clean `.xlsx` Interoperability:** Dashboards, presets, slicers, and timelines are stored cleanly inside `.xlsx` so Microsoft Excel opens ViluCell workbooks without repair prompts.

### High-Performance Calculation & Rendering Engine
- **Multi-Threaded Wave Recalculation:** Dependency-graph scheduling executes independent calculation waves in parallel using `rayon`.
- **Indexed Lookups & Criteria Aggregations:** Automatic indexing delivers up to **196x faster** performance on 10k-row `SUMIFS` and exact-match lookup workloads.
- **Fast I/O & Smooth Grid Rendering:** Parallel `.xlsx` reading/writing, optional **Trust Cached Values on Open** for instant inspection of massive workbooks, and cached grid rendering for responsive scrolling.

### CLI & MCP Automation (`vilucell-cli`)
- Bundled with every install (`vilucell-cli.exe`) for headless formula evaluation, batch command and template scripting, workbook inspection/conversion/checks, and a built-in **Model Context Protocol (MCP)** server with explicit read/write folder boundaries for AI-assisted spreadsheet workflows.

---

## File Format Compatibility

| Format | Support |
| --- | --- |
| **`.xlsx`** | Native read & write full round-trip (values, formulas, dynamic arrays, styles, tables, conditional formatting, data validation, charts, PivotTables, PivotCharts, slicers/timelines, Dashboard Canvas, sparklines, comments, hyperlinks, print settings) |
| **`.csv` / `.tsv`** | Native open and export |
| **`.xls`** (Excel 97–2003 BIFF8) | Read support (values, formulas, number formats, merged cells, column widths, row heights, defined names; save as `.xlsx`) |
| **`.xlsb` / `.ods`** | Worksheet data import using saved cached values (save as `.xlsx`) |
| **`.pdf`** (PDF 1.7) | Export with Page Break Preview and print layout settings |

---

## Uninstalling

Uninstall ViluCell cleanly at any time via Windows **Settings -> Apps -> Installed apps -> ViluCell -> Uninstall**, or run:

```text
%LOCALAPPDATA%\ViluCell\Uninstall-ViluCell.cmd
```

Your personal settings, templates, and recovery files in `%APPDATA%\ViluCell` are preserved by default. To remove them as well, run:

```powershell
powershell -ExecutionPolicy Bypass -File "$env:LOCALAPPDATA\ViluCell\Uninstall-ViluCell.ps1" -PurgeUserData
```

---

## License & Attribution

ViluCell is dual-licensed under the **MIT License** or the **Apache License, Version 2.0** (`MIT OR Apache-2.0`), at your option.

ViluCell is built on the open-source [**GridCraft**](https://github.com/storytold/gridcraft) spreadsheet engine (copyright GridCraft contributors, MIT OR Apache-2.0). ViluCell is an independent distribution; upstream trademark assets are not included and no endorsement is implied.
