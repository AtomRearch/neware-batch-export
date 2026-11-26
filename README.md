# neware-batch-export

[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Python](https://img.shields.io/badge/python-3.10%2B-blue)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/platform-Windows-lightgrey)](https://github.com/AtomRearch/neware-batch-export)
[![Release](https://img.shields.io/github/v/release/AtomRearch/neware-batch-export)](https://github.com/AtomRearch/neware-batch-export/releases)
[![NEWARE Developer Program](https://img.shields.io/badge/NEWARE-Developer%20Program-orange)](https://github.com/NEWARE-Tech/neware-official/discussions/2)

**Batch-export Neware `.ndax` files to complete, full-detail `.xlsx` — with GUI, cycle-mode display, parallel processing, and email notifications.**

> 📖 [中文说明 README_zh.md](README_zh.md)

> Developed as part of the [NEWARE Developer Program](https://github.com/NEWARE-Tech/neware-official/discussions/2).

---

## The Problem

Neware BTS 8.0 has a fundamental data quality gap between its two export modes:

| Mode | Sheets exported | Suitability |
|------|----------------|-------------|
| **Single-file export** (manual) | 8 full sheets — unit / test / cycle / **step** / **record** / log / idle / curve | ✅ Complete |
| **Built-in batch export** | Truncated — **step and record layers missing** | ❌ Incomplete |

The `step` and `record` sheets are the most important for machine learning and data-driven battery research — they contain the full time-series data at every recorded point. Without them, you cannot reconstruct charge/discharge curves, compute features, or build reliable ML models.

Yet the manual single-file export doesn't scale: clicking through hundreds of `.ndax` files one by one is not an option when you need to build a large dataset.

**This creates a bottleneck that affects every lab running AI/ML battery research with Neware equipment.** You either get volume or completeness — not both.

---

## The Solution

`BTSDAExReport.exe` (bundled with BTS 8.0) exposes an undocumented CLI:

```
BTSDAExReport.exe export custom "<input.ndax>" "<output.xlsx>"
```

The `custom` mode reads your saved `BTSDAConfig.iconf` and produces **the identical 8-sheet output as a manual single-file export** — including full step and record layers. We verified this by comparing row counts per sheet between manual and automated exports on real experimental data: they are identical.

This project wraps that CLI into a GUI tool with batch processing, parallel execution, and additional workflow features.

---

## Features

- ✅ **Full 8-sheet export** — identical to manual single-file export (step/record layers complete)
- ✅ **Cycle mode display** — shows the cycle-statistics mode currently configured in BTS (Step Default / Chg→Dchg / Dchg→Chg / Custom Step); read-only — this tool never modifies BTS configuration
- ✅ **Parallel processing** — configurable worker count (default: 3)
- ✅ **EN / 中文 UI toggle** — one-click language switch
- ✅ **Flexible path input** — paste single or multiple `r"..."` Python-style paths; `#`-prefixed lines auto-skipped
- ✅ **Folder scan** — browse directory, select `.ndax` files from a checklist
- ✅ **Custom output directory** — same folder as source, or a single destination
- ✅ **Skip existing** — skip files where `.xlsx` already exists (default on)
- ✅ **Summary CSV** — auto-generated after each batch (filename / cycles / size / elapsed time)
- ✅ **Email report** — optional post-export notification with summary table + CSV attachment
- ✅ **History** — last-used paths and settings restored on next launch
- ✅ **BTSDA conflict check** — warns if BTSDA.exe is running, which may interfere with the export

---

## Download and run

Download [NewareBatchExport v1.2.0 for Windows](https://github.com/AtomRearch/neware-batch-export/releases/download/v1.2.0/NewareBatchExport-v1.2.0.exe) and double-click the EXE. Python is bundled. Export requires a Neware BTS installation containing a copy of `BTSDAExReport.exe` that supports your data files.

If the BTS export log reports an unrecognized NDC version 14, ask NEWARE for a complete BTS client installer that supports NDC v14. On the same sample, exporter `8.0.0.42` produced no workbook and `8.0.0.46` produced all eight sheets.

To run from source on Windows, use Python 3.10+, run `python -m pip install customtkinter pywin32`, and launch `neware-export.bat`.

## Usage

### GUI

```bash
python neware_export_gui.py
```

or double-click `neware-export.bat`.

**Workflow:**
1. The header shows the **cycle mode currently configured in BTS** (read-only). If you need a different mode, set it in the BTS software first, then return here.
2. Paste `.ndax` paths — supports raw Python list format with inline comments:
   ```python
   r"E:\data\experiment_01.ndax",
   r"E:\data\experiment_02.ndax",
   # r"E:\data\skip_this.ndax",
   r"E:\data\experiment_03.ndax",
   ```
3. Or click **Scan Folder** to browse a directory and select files
4. Set output directory
5. Click **Export**

### PowerShell (headless)

```powershell
.\neware_batch_export.ps1 -InputDir "E:\path\to\ndax"
.\neware_batch_export.ps1 -InputDir "E:\data" -OutputDir "E:\xlsx" -Recurse -Force
```

---

## Configuration

The app looks for `BTSDAExReport.exe` on the first export. If prompted, browse to it in your Neware BTS installation. In **Cycle Mode**, choose an alternate `.iconf` file or restore the default path. The selected file is read to display the cycle mode.

Open **Email settings** and follow the in-app instructions to enter your SMTP server, port, encryption mode, sender, recipient and app password. Send a test message, save the settings, and enable **Email report on finish**. Windows encrypts the app password for the current user.

## Cycle Mode

Controls how BTS counts charge/discharge capacity per cycle. This is configured **in the BTS software itself** (`BTSDAConfig.iconf`) — the GUI displays the current value read-only and never changes it.

| Mode | Value | Description |
|------|-------|-------------|
| Step Default | 0 | Default step assignment (recommended) |
| Chg→Dchg | 1 | Charge-first cycle counting |
| Dchg→Chg | 2 | Discharge-first cycle counting |
| Custom Step | 3 | User-defined starting step |

To use a different mode, change it in BTS before exporting.

---

## Output sheets

| Sheet | Contents |
|-------|----------|
| `unit` | Unit settings |
| `test` | Channel / test metadata |
| `cycle` | Per-cycle statistics (capacity, CE, energy, DCIR…) |
| `step` | Per-step statistics |
| `record` | **Full time-series** — every recorded data point |
| `log` | Event log |
| `idle` | Rest segment data |
| `curve` | Computed curve data |

The `record` sheet is the primary source for ML feature extraction.

---

## Relationship to aurora-neware

[`aurora-neware`](https://github.com/EmpaEconversion/aurora-neware) controls Neware cyclers **during** experiments (start/stop channels, monitor status). This project handles **post-experiment data export**. They are complementary:

```
Run experiment → [aurora-neware: monitor & control]
                          ↓
                 Experiment complete
                          ↓
         [neware-batch-export: full .xlsx dataset]
                          ↓
                  ML / data analysis
```

---

## Verified on

- BTS 8.0 (`BTSDAExReport.exe` version 2024.06.24)
- Windows 10 / 11
- CT-series and BTS-series cyclers

---

## License

MIT

---
