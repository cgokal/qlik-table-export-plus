# Development notes

Background, Qlik findings and design decisions behind Table Export Plus, collected while building
v0.1–v0.5 against Qlik Sense Enterprise (client-managed) May 2026. The README describes *what* the
extension does; this file records *why* it works the way it does and what is still open.

## The problem

- A straight table shows a totals row on screen, but Qlik's built-in **Export data** (xlsx) only
  contains the data rows. At the time of writing (May 2026, November 2026 just released) there was no
  native option to include the totals.
- Sheets use the Dashboard objects **tab container** with several straight tables per tab. Exporting
  them one by one, opening each tab first, is tedious.

## How the export works

- **Hybrid export:** the engine's native export is used for the data
  (`model.exportData('OOXML', '/qHyperCubeDef')` → `qUrl`), so number formats and headers stay as in
  Qlik and large tables are produced server-side. The file is downloaded in the browser, opened with
  ExcelJS, and the totals row is added. Several tables are copied into one workbook as separate sheets.
- **Totals values** come from `layout.qHyperCube.qGrandTotalRow` (one entry per measure), so they
  respect selections, section access and each measure's totals function.
- **Totals position/label:** `layout.totals.show === true` means "Auto" (top); otherwise
  `totals.position` is `top`, `bottom` or `noTotals`. An empty label falls back to `Totals`.
- **Column matching:** Excel header cells are matched to dimensions/measures by title first
  (robust against hidden columns and reordering), then by position (`qColumnOrder`).
- **Download URL:** a relative `qUrl` needs the virtual proxy prefix, derived from the page path
  (`/<prefix>/sense/app/...`).
- **File names:** `[Prefix_]SheetName[_TableName]_YYYYMMDD_HHmm.xlsx`; characters not allowed in file
  or sheet names are removed; sheet names are cut to 31 characters and kept unique. Data is English
  or Dutch, so accented characters are kept by default (optional ASCII replacement).

## Qlik findings

### Object types

- Tables: `sn-table` (new straight table) and `table` (legacy). Any type containing "table" is
  treated as a table.
- Pivot tables: `pivot-table` (legacy) and `sn-pivot-table`. Listed with a `pivot` tag
  (`core.classifyObjectType`). **Design decision:** a pivot shows its own totals inside the pivot, so
  the native export is used as is and `applyTotals` is skipped. Merged header cells of the native
  export are copied by `copyWorksheet` (needed when several objects go into one workbook).
- Containers seen on real sheets: `sn-tabbed-container` (Dashboard objects tab container),
  `sn-layout-container`, plus objects without children (`sn-shape`, `filterpane`, `action-button`,
  `sn-nav-menu`).

### Child order

- `getChildInfos()` returns children in **creation order**, not in the order shown in the UI.
- Sheet: `props.cells[]` has `row`/`col` and `bounds.{x,y}`; objects are ordered top to bottom, then
  left to right.

### Tab container (`sn-tabbed-container`)

- Tabs are in `props.objects` in display order:
  `{ childRefId, label, condition: { qValueExpression: { qExpr } } }`.
- `childRefId` is **not** the child's object id. The child stores the same `childRefId` in its own
  properties; the container's `layout.qChildList.qItems[].qData.childRefId` maps it to the child id
  (`qInfo.qId`).
- **Show condition:** `layout.objects[].condition` holds the evaluated value. An empty expression
  always shows the tab; otherwise the tab is hidden when the value is 0. Without an evaluated value only
  a literal `0`/`false` is treated as hidden.
- Tables inside tabs often have **no title**; the tab label is used as their name.
- **Active tab (DOM):** the selected tab header is `[role="tab"][aria-selected="true"]` with
  `id="tab-<containerId>-<childRefId>"` and `data-testid="container-tab-<childRefId>"`.
  Hidden tabs (show condition 0) have no tab header.

### DOM (not an official API)

- Sheet grid cells carry the object id as `tid="<id>"`; rendered objects have the class
  `qv-object-<id>`. Visibility detection relies on these, so it should be re-checked after Qlik
  upgrades. If detection breaks, export still works; only the preselection is lost.
- Containers without a usable structure fall back to matching on-screen tab headers to table titles.

### Property panel and styling

- Edit mode: `qlik.navigation.getMode()` (`'edit'`), with `$scope.options.interactionState === 2` as
  fallback. In edit mode the button ignores clicks so the object can be selected and moved.
- A text property with a `defaultValue` cannot stay empty in practice; the label has no
  `defaultValue` (new objects get the text from `initialProperties`) so an empty label stays empty.
- The native **Styling panel** (`component: "styling-panel"`, `useGeneral`) is undocumented for
  extensions and reportedly does not apply the values; not used. Button styling is implemented with
  our own properties (`style.*`, `icon.*`) and color pickers (`dualOutput: true`).
- Qlik's **Copy/Paste style** does not cover extension properties (and not buttons at all); the
  extension has its own Copy / Paste / Reset style buttons, storing the style in `localStorage`.
- Icon/label alignment: the icon is an inline element aligned to the text baseline and centered on
  the cap height (`vertical-align: calc((1cap - 1.15em) / 2)`), not on the line box.

### Diagnostics

- With **Debug** on, the menu offers **Download diagnostics**: container properties and layouts,
  creation order vs. order used, hidden tabs, tab headers and an HTML excerpt. Ask for this file
  instead of guessing Qlik structures. The file contains the user's real app names; never copy
  those values into the repository.

### Tables without data

- Reported bug: `exportData` on a table/pivot without data makes Qlik show its own "Export failed -
  There is no data to export" dialog; the engine error code is **13001**. Reproduced by the owner on a
  pivot table.
- Design decision (owner): flag such tables in the menu (*no data* tag, disabled checkbox, not
  preselected, skipped by *Select all*) instead of letting the export fail.
- Detection: `core.isEmptyHyperCube(layout)` is true when `layout.qHyperCube.qSize` has `qcx` or `qcy`
  equal to 0. Safety net: `core.isNoDataError(err)` (code 13001) makes `exportOne` skip the table;
  `runExport` reports the skipped tables and does not download an empty file.
- Not yet confirmed in Qlik: that `qSize` is 0 for an empty pivot (and straight table) layout. If an
  empty table is not flagged, the safety net still prevents the error dialog, but the table stays
  ticked. Ask for **Download diagnostics** (it now includes `empty` and `qSize` per table).

## Verified in Qlik vs. not yet

Confirmed by the owner in Qlik Sense May 2026:

- Export with totals, several tables into one workbook (separate sheets), file name with sheet name.
- Tab order in menu and workbook (v0.3 on-screen tab header fallback).
- Button styling (general check), empty label, no export in edit mode.

Not yet confirmed in Qlik (tested only with mocks that mirror the real structure):

- Empty-table detection via `qSize` and error code 13001 (see *Tables without data*).
- Pivot tables: `exportData('OOXML', '/qHyperCubeDef')` on a pivot, what the native file contains
  (multi-level headers, collapsed/expanded rows, totals) and that merged headers are copied correctly.
  If it differs, ask the owner for **Download diagnostics** plus a native pivot export.
- v0.5.0 tab container handling: tabs hidden by a show condition are not listed, untitled tables
  named after their tab, active tab from the selected tab header.
- Show conditions that are expressions (variables, selections) rather than a literal `0`.
- Copy / Paste / Reset style buttons in the property panel; background image from the media library.
- Icon alignment with the QlikView Sans font (verified in five other fonts).

## Open items

- After making the repository public: add a branch ruleset for `main` (restrict deletions, block
  force pushes, require a pull request with 0 approvals, require the `test` status check).
- Fill in the GitHub *About* box (description, releases link, topics).
- Ideas: a "Filters" sheet with the current selections; experiment with the native styling panel.
