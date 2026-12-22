# Notion Excel Sync

A standalone AutoHotkey **v2** GUI utility for reconciling an open local Excel worksheet against
a Notion database — pull data down from Notion into the sheet, or push a column up to Notion.

This utility was split out of the [AHK Utility Library](https://github.com/noelGordon96/AHK_Utility_Lib)
and bundles local copies of that library's Notion/Excel layers in `lib\` (see **Dependencies**
below).

## What it does

Pick a Notion database from the list, point it at the Excel window to work on, then use:

- **Pull Database** — download the latest copy of the Notion database and save it as the local
  copy. This is the only button that talks to Notion when reading.
- **Pull Page ID** — match sheet rows to Notion pages and write each page's ID into a column.
  Or tick **Pull ALL pages (no matching)** to write every page's ID (optionally filtered)
  straight down an empty column, and optionally **Pull all properties into columns** to write
  every Notion property beside each ID — see [Pulling all pages](#pulling-all-pages-no-matching).
- **Pull Property** — copy one Notion property down a column, using the page IDs in the sheet.
- **Push Column** — push one Excel column **up** to a Notion property (text, URL/email/phone,
  single-select, status, multi-select, relation, date-only), with overwrite protection and a Set/Replace / Append
  choice. This **writes to Notion**, and can optionally create new pages. While it runs, the
  status bar shows a live *done of total* counter and (by default) each pushed cell turns green —
  see [Push progress and highlighting](#push-progress-and-highlighting).

Pull Page ID and Pull Property only ever read from the **local copy** (click Pull Database to
refresh it); the bottom status bar shows when that copy was last updated.

### Pulling all pages (no matching)

In **Pull Page ID**, tick **Pull ALL pages (no matching)** to skip matching entirely and write
*every* page's ID from the local copy straight down the chosen ID column (row 2 down, or from
the selected row when **Start at selected row** is ticked). Optionally narrow it with a single
**contains** filter — pick a Notion property and type a value, and only pages whose property
contains that value are written (leave the value blank to pull them all).

Because nothing is matched to existing rows, this mode is meant for an **empty** column: if the
ID column already holds data below its header it refuses to run and writes nothing, so a column
of values is never clobbered. Clear the column (or pick an empty one) and try again.

By default it writes page IDs only — use **Pull Property** afterwards to fill in other columns
from those IDs. To grab everything in one pass, also tick **Pull all properties into columns**
(enabled only while Pull ALL is on): every property of the database is written beside each ID,
one property per column. Each property's **header is added in row 1**, in the next unused columns
after the last existing header (the same rule as *Add new header…*'s default column), with the
columns in the schema's order (alphabetical by property name). Any **contains** filter still
applies — only the matching pages (and their properties) are written. Because each property
becomes a **new** header, if the sheet already heads a column with a property's name the pull
stops before writing anything and lists the clashing names; rename or remove those headers and
try again.

### Pushing dates (date-only)

Choose a Notion **date** property in Push Column and select **Set/Replace**. Use normal Excel
calendar dates (including date formulas) or text in exactly `YYYY-MM-DD` format. Numeric
cells are interpreted as Excel date serials using the workbook's 1900 or 1904 date system.
Text such as `10/23/2026` must first be converted to an Excel date or ISO text; the app does
not guess locale-specific formats. Values containing times, fractional-day serials, date
ranges, invalid dates, and Excel errors are rejected and reported as failed rows, not written.
A midnight Excel date has no fractional day and is accepted; the output never contains time.

Blank source cells are skipped and never clear an existing Notion date. Existing dates stay
unchanged unless **Overwrite existing data** is checked. Overwriting replaces the entire
Notion date value, including any previous time or range end, with one date. Dates do not support **Append**;
the dialog requires Set/Replace. New pages still require `NEW_PAGE` in the ID cell and **Create
missing pages** checked; their date is validated before creating the page and writing its ID
back. Blank IDs are still skipped, and the push still ends at the last populated ID cell.
This conversion applies to the GUI's column-push sweep, not the separate single-row helper.

### Push progress and highlighting

Push Column can take a while on a big column, so it reports progress as it goes. The main
window's status bar shows a live **done of total** counter (e.g. `12 of 200`) while the push
runs — it always does this, there is nothing to turn on.

By default it also fills each cell **green** as that cell is pushed, so a fully green column is
your sign the push finished. This is controlled by a setting in `NotionSync.ini`:

```ini
[Push]
HighlightPushedCells=true
```

The first time you run Push Column the key is written in automatically set to `true` (highlight
is on). Set it to `false` to turn highlighting off; the counter is unaffected either way. Only
cells that are actually pushed or that create a new page are colored — skipped, unchanged, and
failed rows are left alone — and re-running a push adds to the green without clearing earlier
fills.

## Running it

1. Open the Excel workbook you want to work on in **local desktop Excel** (online Microsoft 365
   sessions won't work — this reads Excel's COM object directly).
2. Run `NotionSync_main.ahk` with AutoHotkey v2. When an Excel window is open, the
   app detects it, fills its name into the **Excel Window Name** field, and opens the
   main window centered over it.
3. The first time **Pull Database** needs it, a dialog asks for your Notion integration secret
   (starts with `ntn_` or `secret_`). It is saved in `NotionSync.ini` next to the script, in
   **plain text**.

## Files

- `NotionSync_main.ahk` — the GUI application (run this one).
- `NotionExcelSync.ahk` — the Excel⇄Notion bridge library it includes.
- `lib\` — local (vendored) copies of the AHK Utility Library layers this project depends on
  (`ExcelCom.ahk`, `NotionAPI.ahk`, `NotionCom.ahk`, `UtilityWindows.ahk`). Committed so the
  project is self-contained; **treat as read-only here** — update them upstream in the library,
  not in this repo (see **Dependencies**).
- `NotionSync.ini` — *(created at runtime)* settings + saved API key + known databases.
  **Git-ignored — contains the API key in plain text.**
- `databases\` — *(created at runtime)* the saved local copy of each pulled database (real
  data). **Git-ignored.**
- `NotionSync_trace.log` — *(created at runtime)* a small troubleshooting log: one
  timestamped line per action, flushed immediately, so if the app ever closes
  unexpectedly the last line shows how far it got. Holds no secrets; safe to
  delete. **Git-ignored.**

## Dependencies

The Notion and Excel layers originate in the
[AHK Utility Library](https://github.com/noelGordon96/AHK_Utility_Lib), but a **local copy** of
each now lives in this repo's `lib\` folder, so the utility carries all of its dependencies with
it and runs wherever it is cloned:

- `lib\NotionCom.ahk` (friendly Notion layer) → `lib\NotionAPI.ahk` (raw API) + `lib\UtilityWindows.ahk`
- `lib\ExcelCom.ahk` (Excel COM layer)

`NotionExcelSync.ahk` includes these by a **repo-relative path** (`#Include lib\...`) — there is
no longer a hard-coded absolute path into the library's install location.

**These four files are vendored copies of stable library files — do not edit them here.** If one
needs a change, an addition, or a bug fix, make it **upstream in the AHK Utility Library** and
refresh the local copy; this repo is not the place to diverge from the library. (A future
enhancement may pull library updates in automatically instead of keeping a manual local copy.)

## Requirements

- Windows with [AutoHotkey v2](https://www.autohotkey.com/)
- A local installation of Microsoft Excel
- A Notion integration secret with access to the target database(s)