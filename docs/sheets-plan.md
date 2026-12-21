# Office Suite: Spreadsheet app, analysis and plan (draft, 2026-12-21)

## 1. What Erik's two workbooks actually need

Both files (SAP_HD_Shop_Scheduler 1.xlsm, SAP_WO_Scheduler 4.xlsm) contain **no worksheet formulas at all**.
Every report is produced by VBA: roughly 4,800 lines (HD, 141 procedures, 6 modules) and 3,800 lines (WO, 117 procedures).
The HD file is a superset of WO (adds bays, shifts, Gantt, shop plan).

Sheets: Schedule Set Up, Dashboard, Work_Centres, Labour_Capacity, Schedule_Overrides, Weekly_Calendar, KPI_Check,
Load_vs_Capacity, Detailed_Schedule (+ Bays, Shop_Plan, Bay_Schedule in HD); hidden: SAP_Raw (~7,200 values), SAP_Processed,
Column_Map; very hidden: Contractor_Flags. 18 defined names (set_*, info_*) hold settings.

What the macros use from Excel (by frequency):
- Cells / Range / Rows / Columns reads and writes, UsedRange, last-row/col helpers
- Formatting: Font, Interior (fills), Borders, NumberFormat, Merge, AutoFit, RowHeight, FreezePanes, Zoom, gridlines off
- Data validation (list Y/N, decimal 0-500)
- Shapes.AddShape (rectangles / rounded rectangles as schedule "cards" and Gantt bars) with text
- Form Buttons.Add with OnAction (in-sheet macro buttons)
- Application: GetOpenFilename, GetSaveAsFilename, ScreenUpdating, Calculation, EnableEvents, DisplayAlerts, InchesToPoints, WorksheetFunction.Max/Min/CountA
- Workbooks.Open / Workbooks.OpenText (reads SAP export .xlsx/.xls/.csv/.txt and a labour file)
- PageSetup (print area, fit to page, landscape) and ExportAsFixedFormat to PDF
- VBA language: Collection, ReDim/arrays, Split/Join, Format, DateSerial, Weekday, Environ, MsgBox, quicksort helpers
- Events: Workbook_Open only. No Windows API Declares, no CreateObject, no ADODB/Outlook.

Conclusion: this is very achievable. The VBA is "plain" and self-contained; the hard parts are shapes, buttons and PDF export.

## 2. Recommended stack (shared with the Word and PowerPoint apps)

- **Shell: Tauri 2** (small native Windows app using the built-in WebView2; same project later builds Android and iOS apps). Rust is kept thin: file open/save dialogs, local file access, printing/PDF.
- **UI and all core logic: TypeScript + React.** One language for everything that matters, so the spreadsheet engine, file reader and VBA runtime also run on the phone later.
- **File format: our own packages/ooxml** (zip + Open XML parts), shared by all three apps. Keeps any part we don't understand yet, so saving never loses data. vbaProject.bin is kept byte-for-byte unless macros are edited.
- **VBA: our own interpreter (packages/vba).** Decompress the macro source from vbaProject.bin (MS-OVBA spec), parse and run it against an Excel-compatible object model (Application/Workbook/Worksheet/Range/Shapes...). Covers exactly what Erik's macros use first, then grows.
- **Formula engine: our own, with the goal of every Excel formula working.** That means all ~500 worksheet functions (math, text, date, lookup incl. XLOOKUP, statistical, financial, engineering, information, logical, database), dynamic arrays and spill (FILTER, SORT, UNIQUE, SEQUENCE), LET/LAMBDA, defined names, structured table references, 3-D and cross-sheet references, array formulas, R1C1, conditional-formatting and data-validation formulas, and Excel's exact quirks (1900 date system incl. the 1900 leap-year bug, error propagation, implicit intersection, floating-point display). Cached results in files are kept, and every function is tested against values produced by real Excel.
- **Installer:** a normal Setup.exe (Tauri's NSIS installer), per-user install, Start menu shortcut. Nothing leaves the PC.
- **Repo: private GitHub monorepo `office-suite`** with apps/sheets, apps/docs, apps/slides and shared packages.

Honest alternative considered: LibreOffice Calc (free, local, partial VBA support). Building our own is the goal, but it's a fallback and a reference for behaviour.

## 3. Milestones

**M1. Open, edit, save, run his macros (Windows).** Tauri app with a fast canvas-drawn grid; load/save .xlsx/.xlsm with styles, merges, hidden sheets, names, validation round-tripping; VBA source extraction + interpreter covering everything listed in section 1; macro list + run button; in-sheet buttons that call macros; shapes rendered; Setup.exe. Acceptance: open both sample files on his PC, run Import SAP + Build Schedule, results match Excel, save, reopen in real Excel without errors.
**M2. Formulas.** Full formula engine as described above: parser, dependency graph with fast recalculation, the most-used ~150 functions first, then the rest in batches until all ~500 pass a test suite checked against real Excel.
**M2b. Everyday spreadsheet.** Copy/paste, undo/redo, find/replace, sort/filter, number formats, conditional formatting, print/PDF.
**M3. Charts** (read/write/render common chart types).
**M4. Pivot tables.**
**M5. Macro editor + debugger** (edit VBA inside the app, save back to .xlsm so real Excel also uses the edited code).
**M6. Phone apps** (Android, iOS) from the same codebase, files stay local on device.

Rough effort: M1 is a few weeks of build sessions; full parity with Excel is a multi-year project, so milestones are ordered by what Erik actually uses.
