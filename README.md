# Splunk Excel Extraction

Download Splunk search results as a **native Excel (.xlsx) file** from a button in a Simple XML dashboard, instead of the CSV export Splunk offers out of the box.

Splunk cannot produce `.xlsx` files on its own (its export formats are CSV, JSON, XML and raw). This app builds the workbook **in the browser** with [SheetJS](https://sheetjs.com/): there is no server-side component, no external service and no change to `limits.conf`.

- App label: **Splunk Excel Extraction**
- App ID / folder name: `splunk_excel_extract` (used in URLs and in `script="splunk_excel_extract:export_excel.js"`)

---

## Table of contents

1. [Features](#features)
2. [Dependencies and requirements](#dependencies-and-requirements)
3. [App layout](#app-layout)
4. [Installation](#installation)
5. [Demo dashboards](#demo-dashboards)
6. [Adding an export button to a dashboard](#adding-an-export-button-to-a-dashboard)
7. [Button attributes reference](#button-attributes-reference)
8. [How values are converted](#how-values-are-converted)
9. [How it works](#how-it-works)
10. [Limitations](#limitations)
11. [Troubleshooting](#troubleshooting)
12. [Splunk Cloud](#splunk-cloud)
13. [Updating SheetJS](#updating-sheetjs)
14. [Packaging and uninstalling](#packaging-and-uninstalling)
15. [Licenses](#licenses)

---

## Features

- One click downloads a real `.xlsx` file. It opens in Excel without a format warning, and accents and Unicode are preserved.
- Exports any search or post-process search of the dashboard, referenced by its `id`.
- **Full result set**: the export contains every row of the search, not only the page displayed in the table. Results larger than the REST API page size (`maxresultrows`, 50,000 by default) are fetched page by page, with no `limits.conf` change.
- **Multi-sheet workbooks**: export several searches into one file, one sheet per search.
- **Typed cells**: numbers are written as numbers, `_time` as an Excel date, multivalue fields as multi-line cells.
- Auto-sized columns and a filter on the header row of every sheet.
- File name with an optional timestamp (`events_20261006_1705.xlsx`).
- Configured entirely through `data-*` attributes on the button: no JavaScript to write.
- Reusable from **any app**: a dashboard in another app loads the script with `script="splunk_excel_extract:export_excel.js"`, and SheetJS is always loaded from this app.
- No second search: the button reuses the job the dashboard already ran.
- Two demo dashboards that use data available on any instance (`makeresults` and `index=_internal`).

## Dependencies and requirements

| Item | Requirement |
|------|-------------|
| Splunk | Splunk Enterprise 8.2 or later, or Splunk Cloud (see [Splunk Cloud](#splunk-cloud)) |
| Dashboard type | **Classic dashboards (Simple XML)** only. Dashboard Studio does not allow custom JavaScript. |
| JavaScript library | **SheetJS Community Edition 0.20.3** (`xlsx.full.min.js`), bundled in `appserver/static/`. No CDN or Internet access needed. |
| Splunk JS framework | `jquery`, `splunkjs/mvc` and `splunkjs/mvc/simplexml/ready!`, provided by Splunk Web (RequireJS). |
| Browser | Any current browser (Chrome, Edge, Firefox, Safari). The file is generated and downloaded client-side. |
| Permissions | Admin rights to install the app. Users need **read** access to the app (granted to all roles by `metadata/default.meta`) so their browser can load the static files. |

## App layout

```
splunk_excel_extract/
├── README.md                              This file
├── LICENSE.txt                            Apache-2.0 license of this app
├── appserver/
│   └── static/
│       ├── export_excel.js                Export logic (click handler, conversion)
│       └── xlsx.full.min.js               SheetJS Community Edition 0.20.3
├── default/
│   ├── app.conf                           App metadata (label "Splunk Excel Extraction")
│   └── data/
│       └── ui/
│           ├── nav/default.xml            App navigation
│           └── views/
│               ├── excel_export_demo.xml            Demo: single and multi-sheet export
│               └── kpi_drilldown_export_demo.xml    Demo: KPI drilldown + export
├── licenses/
│   └── SheetJS-LICENSE.txt                Apache-2.0 license of SheetJS
├── metadata/
│   └── default.meta                       Permissions
└── static/
    └── appIcon*.png                       App icons (36x36 and 72x72)
```

## Installation

### Option A: Splunk Web

1. Package the folder (see [Packaging](#packaging-and-uninstalling)).
2. In Splunk Web go to **Apps → Manage Apps → Install app from file**.
3. Select the `.tgz` and click **Upload**.
4. Restart Splunk if prompted.

### Option B: Command line

```bash
tar -xzf splunk_excel_extract.tgz -C $SPLUNK_HOME/etc/apps/
$SPLUNK_HOME/bin/splunk restart
```

### Option C: Manual copy

Copy the `splunk_excel_extract` folder into `$SPLUNK_HOME/etc/apps/` and restart Splunk.

### Clear the static asset cache

Splunk and browsers cache the files in `appserver/static` aggressively. After installing, and **every time `export_excel.js` changes**:

1. Open `https://<your-splunk>/en-US/_bump` and click **Bump version**.
2. Hard-refresh the dashboard (Ctrl+F5 / Cmd+Shift+R).

## Demo dashboards

Both dashboards are in the app navigation menu.

### Excel Export Demo (`excel_export_demo`, default view)

Loads the script with `script="export_excel.js"` (same app). Uses 250 generated rows (`makeresults`), so it works on any instance without an index.

- **Download Excel (.xlsx)** exports the base search `search_export` (250 rows, columns `_time host status bytes response_ms user_id`) to `events_<timestamp>.xlsx`, sheet `Events`.
- **Download Excel (2 sheets)** exports `search_export` and the post-process search `search_summary` (one row per host) into `events_and_summary_<timestamp>.xlsx`, with the sheets `Events` and `Summary by host`.

The `user_id` column (`000001`, `000002`, ...) shows that values with leading zeros stay text, and `_time` is written as an Excel date.

### KPI Drilldown Export Demo (`kpi_drilldown_export_demo`)

Loads the script with `script="splunk_excel_extract:export_excel.js"`, the form to use from another app. Uses `index=_internal`, with a time range picker. Its labels are in French.

1. A Single Value shows the number of `ERROR` events (`index=_internal log_level=ERROR`).
2. Clicking it sets the token `show_detail` and reveals a table of errors by `component` and `sourcetype`.
3. Above the table, **Télécharger Excel (.xlsx)** exports the table's search (`search_detail`) to `detail_erreurs_<timestamp>.xlsx`, sheet `Erreurs`, and **Masquer le tableau** hides the table again (a standard Simple XML `data-unset-token` link, not part of this app's script).

Users need access to `index=_internal` (admins by default) to see data in this demo.

## Adding an export button to a dashboard

### 1. Load the script

On the root element of the dashboard (`<dashboard>` or `<form>`):

| Dashboard location | Attribute |
|--------------------|-----------|
| Inside this app | `script="export_excel.js"` or `script="splunk_excel_extract:export_excel.js"` |
| In any other app | `script="splunk_excel_extract:export_excel.js"` |

```xml
<form version="1.1" script="splunk_excel_extract:export_excel.js">
```

The `app:file` form tells Splunk to load the file from that app's `appserver/static/`, so nothing has to be copied into your own app. To combine with other scripts, separate them with commas: `script="my_app:other.js, splunk_excel_extract:export_excel.js"`.

### 2. Give the search an `id`

```xml
<search id="my_search">
  <query>index=main | stats count by host, sourcetype</query>
  <earliest>-24h</earliest>
  <latest>now</latest>
</search>
```

This works for global searches, searches inside a panel (`<table><search id="...">`) and post-process searches (`<search id="..." base="...">`). Exporting a post-process search exports every row of the post-processed result, not only the rows displayed on the current page of the table.

### 3. Add a button

Any element with the class `excel-export-btn` becomes an export button, usually inside an `<html>` panel:

```xml
<row>
  <panel>
    <html>
      <button class="btn btn-primary excel-export-btn"
              data-search="my_search"
              data-filename="host_report"
              data-sheet="Hosts">Download Excel</button>
    </html>
  </panel>
</row>
```

The `btn` / `btn-primary` classes are Splunk's Bootstrap styles and are optional.

### 4. Reload

Bump the static cache (see above) and reload the dashboard.

### Several searches in one workbook

```xml
<button class="btn excel-export-btn"
        data-search="search_a,search_b,search_c"
        data-sheet="Errors,Latency,Traffic"
        data-filename="weekly_report">Download full report</button>
```

Sheet names are matched to the searches in order. Missing names default to `Results`, `Results 2`, and so on.

## Button attributes reference

All attributes are optional, but `data-search` should always be set. Boolean attributes accept `true` or `false` (case-insensitive); any other value means the default.

| Attribute | Default | Description |
|-----------|---------|-------------|
| `data-search` | `search_export` | `id` of a search or post-process search, or a comma-separated list of ids (one sheet per id, in order). Ids are case-sensitive. |
| `data-filename` | `splunk_export` | File name without extension. A trailing `.xlsx` is ignored. |
| `data-sheet` | `Results` | Sheet name, or comma-separated names matching `data-search`. The characters `\ / ? * [ ] :` are replaced by `_`, names are cut to 31 characters and made unique (`Results`, `Results 2`, ...). |
| `data-timestamp` | `true` | `false` removes the `_YYYYMMDD_HHmm` suffix from the file name. |
| `data-keep-text` | `false` | `true` writes every value as text (no number conversion). |
| `data-keep-internal` | `false` | `true` keeps all internal fields starting with `_`. By default only `_time` and `_raw` are kept. |
| `data-dates` | `true` | `false` keeps `_time` as the original ISO text instead of an Excel date. |

Constants that are not exposed as attributes can be changed at the top of `export_excel.js`:

| Constant | Value | Meaning |
|----------|-------|---------|
| `TIMEOUT_MS` | 5 minutes | Maximum wait for the first results of a search, then for each following results page, before giving up |
| `MAX_CELL_CHARS` | 32,767 | Longer text values are truncated (Excel's limit per cell) |
| `MAX_SHEET_ROWS` | 1,048,576 | Rows per sheet, header included (Excel's limit). A larger search is refused with `Too many rows for one Excel sheet` |
| `MAX_COL_WIDTH` | 60 | Maximum column width (characters) |
| `DATE_FORMAT` | `yyyy-mm-dd hh:mm:ss` | Excel format applied to `_time` |

After changing a constant, bump the static cache (see [Clear the static asset cache](#clear-the-static-asset-cache)) so browsers load the new file.

## How values are converted

| Splunk value | Excel cell |
|--------------|------------|
| Integer or decimal such as `42`, `-3.5` | Number |
| Value with a leading zero such as `007` or `000123` | Text (identifiers are never altered) |
| Number with more than 15 digits | Text (Excel keeps only 15 significant digits) |
| `_time` | Date/time formatted `yyyy-mm-dd hh:mm:ss`, in the browser's local time |
| Multivalue field | One cell, values separated by line breaks |
| Empty / null | Empty cell |
| Text longer than 32,767 characters | Truncated (Excel's limit per cell) |
| Internal fields other than `_time` and `_raw` (`_bkt`, `_cd`, `_indextime`, ...) | Dropped (unless `data-keep-internal="true"`) |

Values are always written as typed cells, never as formulas: a value such as `=SUM(A1:A9)` stays plain text.

**About dates.** `_time` is converted to an Excel serial number by the script itself, using the wall-clock time of the user's browser. SheetJS' own date handling is not used because it adds a few seconds of error in time zones that had an unusual UTC offset in 1899 (for example Europe/Paris). Use `data-dates="false"` to keep the original ISO text with its time zone offset.

## How it works

```
 Dashboard                                Browser
┌──────────────────────┐   click   ┌──────────────────────────────────────┐
│ <button class=       │ ────────▶ │ export_excel.js                      │
│  "excel-export-btn"> │           │  1. read data-* attributes           │
└──────────────────────┘           │  2. mvc.Components.get(searchId)     │
                                   │  3. manager.data('results',          │
┌──────────────────────┐           │       {count:0, output_mode:         │
│ <search id="...">    │ ◀──────── │        'json_rows'})                 │
│ (already running in  │  results  │  4. next pages with offset, until    │
│  the dashboard)      │  (pages)  │     every row of the job is fetched  │
└──────────────────────┘           │  5. SheetJS builds the worksheet(s)  │
                                   │  6. XLSX.writeFile() → download      │
                                   └──────────────────────────────────────┘
```

- The button reuses the job the dashboard already ran and reads its results through the Splunk JS SDK. No second search is dispatched, and the export uses the dashboard's current tokens and time range.
- Splunk returns at most `maxresultrows` rows (`limits.conf`, `[restapi]`, 50,000 by default) per request, even with `count: 0`. The script therefore requests the following pages with `offset` from the **same** job until it has every row: up to the job's `resultCount` for a finished search, or until an empty page for a post-process search, whose row count is not known in advance. Each request stays within `maxresultrows`, so nothing has to be changed in `limits.conf`.
- Pages are merged by field name, so a field that only appears in later pages still gets its own column.
- If the search is still running, the button shows `Preparing...` and the export starts as soon as results are available. While further pages are fetched, it shows `Preparing... <n> rows`.
- If the search is re-run (token change, refresh) while pages are being fetched, the export stops with `The search was re-run, please retry.` instead of mixing rows from two jobs.
- SheetJS is registered in RequireJS under the name `xlsx` (the AMD name SheetJS declares). The path is `../app/<app>/xlsx.full.min`, where `<app>` is the app that serves `export_excel.js` (read from the script's own URL, `splunk_excel_extract` by default). It does **not** depend on the app of the dashboard.

## Limitations

- **Classic Simple XML only.** Dashboard Studio cannot load custom JavaScript.
- **Client-side generation.** Memory and CPU of the user's machine are the limit: every row is held in the browser before the file is written. Very large exports (several hundred thousand cells) can make the browser slow or freeze; aggregate with SPL first.
- **Splunk result cap.** The REST API returns at most `maxresultrows` rows per request (`limits.conf`, `[restapi]`, default 50,000). The script pages through the job with `offset` until every row is fetched, so no `limits.conf` change is needed; very large jobs simply take several requests. Results the search itself did not keep cannot be exported (for example events beyond a search-side limit, or the events a non-transforming base search drops before a post-process search runs).
- **Excel limits.** 1,048,576 rows (header included) and 16,384 columns per sheet, 32,767 characters per cell, 31 characters per sheet name. Cell length and sheet names are handled by the script. The row count is **checked**: a search with more than 1,048,575 result rows is not exported and the button shows `Too many rows for one Excel sheet (N, max 1048576)` (N counts the header row); the page fetching stops as soon as the limit is exceeded. Reduce such result sets in SPL (`stats`, filters, `| head 1048575`) or split them over several searches/sheets. The column count is not checked.
- **Basic formatting only.** Header row, auto-sized columns, filter and date format. SheetJS Community Edition does not write cell styles (colours, bold) or frozen panes.
- **Only searches with an `id`** can be exported. Searches without an id are invisible to the script.
- **Current state of the dashboard.** The export contains the results as currently run, with the current tokens and time range. A search that has not run yet (for example one depending on an unset token) makes the button wait until the 5-minute timeout (`TIMEOUT_MS`).
- **Time zone.** `_time` is written in the browser's local time; the time zone itself is not stored in the cell.
- **Security.** A user can export only the data the dashboard already shows them. The export does not bypass any role or index restriction.

## Troubleshooting

| Symptom | Likely cause and fix |
|---------|----------------------|
| Button does nothing | Open the developer console (F12). Check that `export_excel.js` loaded without a 404 and that the dashboard root has the `script` attribute. Bump the static cache and hard-refresh. |
| Console: `Script error for "xlsx"` | `xlsx.full.min.js` could not be loaded. Open `https://<your-splunk>/en-US/static/app/splunk_excel_extract/xlsx.full.min.js`: if it fails, the app is not installed or the user's role has no read access to it. Then bump the static cache. |
| `404` on `export_excel.js` | Wrong `script` attribute. From another app, use `script="splunk_excel_extract:export_excel.js"`. |
| Console: `SheetJS ... could not be loaded` | Same causes as `Script error for "xlsx"`. |
| Button shows `Search "xxx" not found` | `data-search` does not match any search `id` in the dashboard (case-sensitive). |
| Button shows `No results to export` | The search (or every search of a multi-sheet button) finished with zero rows. |
| Button shows `The search failed.` | The search returned an error; fix the SPL first. |
| Button shows `Timed out waiting for results.` | The search produced no results within 5 minutes or never started (unset token), or one results page took more than 5 minutes. Increase `TIMEOUT_MS` or fix the search. |
| Button shows `The search was re-run, please retry.` | The search restarted (token change, refresh) while the pages were being fetched. Click again once it has finished. |
| Button shows `Failed to fetch the results.` | A results page request failed (session expired, network, job expired). Reload the dashboard and retry. |
| Button shows `Export failed (see console)` | SheetJS could not build or write the file. The console shows the error (`[export_excel] Export failed`). |
| Button stays on `Preparing... <n> rows` for a long time | A very large job is being fetched page by page. Wait, or reduce the result set in SPL. |
| Changes to the JS have no effect | Static files are cached. Use `/_bump` and a hard refresh. |
| Fewer rows than expected | Check the job's result count in the Job Inspector: the export contains every row of the job. Exactly 50,000 rows has two usual causes: an old cached `export_excel.js` without pagination (bump the static cache), or a search that itself produced only 50,000 rows: for example `\| makeresults count=120000` is capped by `makeresults` at `maxresultrows` (warning in the job), and a post-process search only sees the rows of its base job. Event searches (`index=... \| fields ...`) and `stats` are not capped this way. |
| Post-process export has the right row count but empty columns | The base search is a non-transforming event search without `\| fields`: Splunk only keeps the default fields (`_time`, `host`, `source`, ...) in its results, so the post-process cannot see the other fields. List them in the base search, e.g. `index=web \| fields _time status bytes`. |
| Button shows `Too many rows for one Excel sheet (N, max 1048576)` | One search returns more rows than an Excel sheet can hold (1,048,576 rows, header included; `N+` means "at least N", the fetching stopped at the limit). Reduce the result set in SPL (`stats`, filters, `\| head 1048575`) or split it over several searches/sheets. |

## Splunk Cloud

You cannot copy files to `appserver/static` on Splunk Cloud. Either:

- install the app from Splunkbase (**Apps → Find More Apps**, or the Admin Config Service), if the published version is marked compatible with Splunk Cloud; or
- install your own package as a **private app**:
  1. Package the app (including `appserver/static`) as a `.tgz` (see [Packaging](#packaging-and-uninstalling)).
  2. Upload it through **Apps → Manage Apps → Install app from file**, or through the Admin Config Service (ACS).
  3. The app goes through **AppInspect** vetting. Custom JavaScript is allowed; the `check_for_splunk_js` warning is informational. For a private app, set `check_for_updates = false` in `default/app.conf` to avoid the `check_for_updates_disabled` warning.

## Updating SheetJS

The bundled `xlsx.full.min.js` is the Community Edition **0.20.3**, downloaded from the official SheetJS CDN (`https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js`). It includes the fixes for CVE-2023-30533 (prototype pollution) and CVE-2024-22363 (ReDoS) that affect versions up to 0.19.2, including 0.18.5, the last version published on npm. To upgrade:

1. Download the newest `xlsx.full.min.js` from [cdn.sheetjs.com](https://cdn.sheetjs.com/).
2. Replace the file in `appserver/static/`.
3. Bump the static cache and hard-refresh.

## Packaging and uninstalling

### Build the package

Before a release, set the new version in `default/app.conf` (`version` in both `[id]` and `[launcher]`) and increment `build` in `[install]`: Splunk Web uses `build` to refresh the cached files of `appserver/static` after an upgrade.

From the folder that contains `splunk_excel_extract/`, with GNU tar (Linux or WSL):

```bash
tar --exclude='.*' --exclude='*Zone.Identifier' \
    --exclude='splunk_excel_extract/local' \
    --exclude='splunk_excel_extract/metadata/local.meta' \
    --owner=0 --group=0 \
    -czf splunk_excel_extract.tgz splunk_excel_extract
tar -tzvf splunk_excel_extract.tgz   # check the content
```

- `--exclude='.*'` keeps `.git` and other hidden files out of the package. Splunkbase and AppInspect reject packages that contain them.
- `local/` and `metadata/local.meta` hold settings of an instance where the folder was used; they must not be shipped.
- `*Zone.Identifier` files are created by Windows when files are copied into WSL.
- On macOS, use `COPYFILE_DISABLE=1` and GNU tar (`gtar`) so that no `._*` files are added.
- If the files have Windows (CRLF) line endings, for example after a checkout with Git's `core.autocrlf=true`, convert them to LF first or build the package from a Linux/WSL checkout. `git -c core.autocrlf=false archive --format=tar.gz --prefix=splunk_excel_extract/ -o splunk_excel_extract.tgz HEAD` also produces a clean package with LF endings, from the last commit only (uncommitted changes are not included).

Splunk accepts `.tgz`, `.tar.gz` and `.spl` (same format, different extension).

### Validate before uploading to Splunkbase

In a Python virtual environment (Linux, macOS or WSL; AppInspect needs `libmagic`):

```bash
python3 -m venv .venv-appinspect && . .venv-appinspect/bin/activate
pip install splunk-appinspect
splunk-appinspect inspect splunk_excel_extract.tgz --mode precert \
    --included-tags cloud --included-tags splunk_appinspect \
    --data-format json --output-file appinspect_report.json
```

Create the virtual environment outside the app folder so it is not packaged. The expected result is 0 failures and 0 errors. Two warnings are normal:

- `check_for_splunk_js`: Splunk collects telemetry on apps that use SplunkJS; it has no impact on the app.
- `check_for_updates_disabled`: applies only to private apps that are not uploaded to Splunkbase. Splunkbase apps keep `check_for_updates = true`.

One check is skipped, `check_for_valid_package_id`, because the app has no `app.manifest` (optional, used by the Splunk Packaging Toolkit).

### Uninstall

In Splunk Web: **Apps → Manage Apps → Delete** next to the app. Or:

```bash
$SPLUNK_HOME/bin/splunk remove app splunk_excel_extract
```

Dashboards in other apps that reference `splunk_excel_extract:export_excel.js` stop exporting once the app is removed.

## Licenses

- This app is licensed under the Apache License 2.0, Copyright 2026 Bichoumac. See `LICENSE.txt`.
- **SheetJS Community Edition** is licensed under the Apache License 2.0. The license text is in `licenses/SheetJS-LICENSE.txt`.
