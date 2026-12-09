# Changelog

Each version has a section below. The Release workflow publishes the section of a version as the
GitHub Release notes, together with the QMC package `table-export-plus-vX.Y.Z.zip`.

## [Unreleased]

## [0.6.1] - 2026-12-09

- Fix: exporting a table or pivot table without data (for example because of the current selections) failed with Qlik's "Export failed / There is no data to export" dialog (error 13001). Such tables are now listed with a **no data** tag, are not preselected and cannot be ticked. If the engine still reports error 13001 during an export, that table is skipped and named in the message while the other tables are exported; if nothing is left, no file is downloaded.

## [0.6.0] - 2026-12-07

- Pivot tables (`pivot-table`, `sn-pivot-table`) are listed with a `pivot` tag and exported with Qlik's native export as is; no totals row is added. Merged header cells are kept when several objects are exported into one workbook.
- CI: tests run on every push; for branches a pull request into `main` is opened automatically when they pass.
- Clearer extension description in the QMC/object library: mentions tab containers and exporting several tables into one workbook.

## [0.5.0] - 2026-11-20

First release. MIT licensed.

### Export
- Exports straight tables to Excel **including the totals row**: Qlik's native xlsx export
  (number formats and headers as in Qlik) plus the grand totals computed by the engine.
- Totals position (top/bottom) and label follow the table settings; tables with totals turned off
  are exported without totals.
- Several tables become separate sheets in one workbook.
- File name: `[Prefix_]SheetName[_TableName]_YYYYMMDD_HHmm.xlsx`; characters not allowed in file or
  sheet names are removed; optional replacement of accented characters.
- Selections and section access apply, as all data comes through the engine.

### Table selection
- Lists the tables on the current sheet, including tables inside containers and the Dashboard
  objects tab container. Pivot tables are never listed.
- Order follows the sheet layout (top to bottom, left to right) and the tab order.
- Tab container: tab order, labels and show conditions are read from the container; tables on a
  tab whose show condition evaluates to 0 are not listed. Untitled tables are named after their tab.
- Tables on the active tab and tables placed directly on the sheet are preselected.

### Button
- Styling: label (font size, color or color expression, bold, italic, underline, alignment),
  background color or image, border, corner radius, icon (show/hide, choice, position),
  fit to label or fill the object. An empty label gives an icon-only button.
- Copy / paste / reset style between Table Export Plus buttons (also across sheets and apps).
- No export on click in edit mode, so the object can be selected and moved.

### Troubleshooting
- Debug mode with a downloadable diagnostics file (container structure, order used, tab headers).
