# Project Dashboard (v0.0.6)

**Authors:** Samarth Ghodake & Helium  
**Release Date:** December 28, 2026  
**Platform:** Microsoft Excel + VBA (`.xlsm`) — 100% Offline

An interactive, offline student data management, attendance tracking, marks configuration, and analytics dashboard designed for college faculty and teachers. Features Obsidian Charcoal, Deep Slate, Champagne Gold, and Warm Alabaster styling, dynamic column resolution, embedded student photos, role-based access (`Developer`, `Teacher`, `Viewer`), and PDF reporting.

---

## What's New in v0.0.6

### 1. Developer-Only `Settings` Sheet (`Module1.bas`)
- Removed `SH_SET` (`Settings`) from the `Teacher` role visibility list in `ApplyRoleVisibility`.
- `Settings` is now **visible only to `Developer`** and remains `xlSheetVeryHidden` for `Teacher` and `Viewer` accounts.

### 2. Any-Parameter `Class_Insights` Analytics (`DashboardPlus.bas`, `ThisWorkbook_Paste_Ready.txt`)
- Replaced the fixed Division-only view with a **4-dropdown control bar (Row 3)**:
  - **`Group By` (`B3`):** Dynamically lists every usable column in `Student_DB` (`Division`, `Department`, `City`, `Blood_Group`, `Academic_Year`, `Teacher`, etc.) plus virtual **`Age`** calculated automatically from `DOB`.
  - **`Filter` (`D3`):** Dynamically lists `All` plus every distinct value for the active parameter (auto-resets to `All` when `Group By` changes).
  - **`Chart Style` (`F3`):** Choose between `Column`, `Bar`, `Line`, `Pie`, `Doughnut`, and `Area`.
  - **`Metric` (`H3`):** Switch between `Average %`, `Pass Rate %`, `Student Count`, and `Avg Attendance %`.
- Added a **Grouped Breakdown** table (`Group | Students | Average % | Pass Rate % | Avg Attendance % | Failed Count`) and **two live themed charts** (`<Metric> by <Group By>` and `Average Score by Subject`).
- Removed the **Top 10** and **Needs Attention** tables for a cleaner, focused analytics view.

### 3. Whole `Class_Insights` PDF Export (`DashboardPlus.bas`, `Toolbar.bas`)
- Clicking **`Export PDF`** on `Master_Sheet` now prompts admins (`Developer`/`Teacher`) to choose:
  - **YES** = **Student Profile PDF**
  - **NO** = **Class Insights Report PDF** (KPIs + **both charts embedded as crisp pictures** + all tables in the matching Obsidian/Slate/Gold/Alabaster theme)
  - Viewers continue going straight to their own Student Profile PDF.
- Added a dedicated **`Export Class PDF`** button directly on `Class_Insights`.
- Fixed `wsP.PrintArea` compile error (`Method or data member not found`) → `wsP.PageSetup.PrintArea`.

### 4. One-Click Photo Folder Import (`SmartImport.bas`)
- Clicking **`Import`** now lets you choose **files** (`YES`) or a **photo folder** (`NO`).
- Selecting a folder automatically loads every `.jpg`, `.jpeg`, `.png`, `.bmp`, and `.webp` image inside—no need to select 300–600 photos manually.

### 5. Truly Optional Backup Prompt (`DashboardPlus.bas`, `SmartImport.bas`)
- Changed `BackupNow` so skipping a backup (`NO`) **continues** the import/action instead of terminating it:
  - **YES** = Save backup copy and continue
  - **NO** = Skip backup and continue
  - **CANCEL** = Stop without modifying data
- Updated the misleading `"A backup copy is saved first. Continue?"` message inside `SmartImport.bas`.

### 6. Synced `DetectionDict.bas`
- Included the complete matching `DetectionDict.bas` containing both `SplitWords` and `AddRuleIfMissing` to prevent missing-procedure compile errors.

---

## Package Contents
- `Project_Dashboard_v0_0_5.xlsm` — Dashboard workbook
- `README.md` — Project overview & v0.0.6 release notes
- `Teacher_Guide.pdf` — Unified Teacher Guide (combines all guides and v0.0.2–v0.0.6 features)
- `vba-code/` — Latest verified VBA source modules:
  - `Module1.bas`
  - `Toolbar.bas`
  - `DashboardPlus.bas`
  - `SmartImport.bas`
  - `DetectionDict.bas`
  - `ThisWorkbook_Paste_Ready.txt`

---

## Quick Update Instructions (Excel VBA)
1. Open the workbook and press **`Alt + F11`** to open the VBA Editor.
2. For each `.bas` file in `vba-code/`, right-click the **existing** module → **Remove** (click **No** when asked to export), then use **File → Import File...** to import the updated `.bas` file. *(Avoid duplicates like `DashboardPlus1`.)*
3. Open **`ThisWorkbook`**, select all (`Ctrl + A`), and paste the contents of `vba-code/ThisWorkbook_Paste_Ready.txt`.
4. Click **Debug → Compile VBAProject** to verify zero errors, then save (`Ctrl + S`).

---

## Credits
Built by **Samarth Ghodake** & **Helium**.  
*(Student datasets and personal photos are intentionally excluded from this release package.)*
