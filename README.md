# Table Export Plus (Qlik Sense Enterprise extension)

A button extension that exports straight tables to Excel **including the totals row** — also the tables inside tab containers, several at once, into one workbook.

## Why

Qlik Sense's built-in *Export data* has two gaps this extension fills:

1. **The totals row is missing.** A straight table shows its totals on screen, but the Excel file from *Export data* contains only the data rows. Table Export Plus adds the totals row, with the values computed by the Qlik engine.
2. **Tables inside tab containers are tedious to export.** With *Export data* every table is exported on its own, and tables on other tabs first have to be opened. Table Export Plus lists all tables on the sheet, including those in tab containers (in tab order, skipping tabs hidden by a show condition), preselects the active tab, and exports the selected tables as separate sheets of a single Excel file.

## What it does

- On click, it lists every table and pivot table on the current sheet, including tables inside the Dashboard objects Tab container and other containers.
- Tables on the **active tab**, and tables placed directly on the sheet, are preselected. Tables on other tabs can be ticked as well.
- For each table it takes Qlik's **native xlsx export**, so number formats and headers stay as they are in Qlik. It then appends the totals row using the values computed by the engine (`qGrandTotalRow`).
  - The totals row position (top or bottom) and its label come from the table's own settings.
  - The totals row is bold and separated by a thin border.
  - If totals are turned off in a table, that table is exported without totals and the user is told so.
- Tables and pivot tables **without data** (e.g. all rows excluded by the selections) cannot be exported by Qlik (error 13001, "There is no data to export"). They are shown with a *no data* tag and cannot be ticked.
- When several tables are selected they become **separate sheets in one file**.
- File name format: `[Prefix_]SheetName[_TableName]_YYYYMMDD_HHmm.xlsx`. The table name is only added when a single table is exported.
- Characters not allowed in file or sheet names (`\ / : * ? " < > | [ ]`) are removed automatically. Sheet names are cut to 31 characters and kept unique.
- Selections and section access apply automatically, because all data comes through the engine.
- Menu and sheet order follow the order defined in the UI: tables on the sheet by position (top to bottom, left to right), tables in a tab container by tab order (not by creation date).
- Tab container (Dashboard objects): tab order, tab labels and show conditions are read from the container (`objects` list, linked to the tables by `childRefId`). Tables on a tab whose show condition evaluates to 0 are not listed. Tables without a title are named after their tab. The active tab is read from the selected tab header.
- For other containers the order is read from the container properties; if they do not contain it, the tab headers shown on screen are matched to the table titles.
- The button can be styled like the native Button object: label style, background color/image, border and icon.

## Installation (QMC)

1. Download `table-export-plus-vX.Y.Z.zip` from the latest [release](https://github.com/cgokal/qlik-table-export-plus/releases/latest) and import it via **QMC → Extensions → Import**.
2. Open the app in the hub, put the sheet in edit mode and add **Custom objects → Table Export Plus** to the sheet. Placing it outside the tab container is recommended.
3. Property panel, under **Appearance**:
   - **Button:** label (leave empty for an icon-only button), size (fit to label / fill object). In edit mode the button does not react to clicks, so the object can be selected and moved.
   - **Label style:** font size, font color (picker or expression), bold, italic, underline, alignment
   - **Background:** color (picker or expression), image from the media library with size and position
   - **Border:** on/off, width, color (picker or expression), corner radius
   - **Icon:** show/hide, icon (download, file download, spreadsheet, table, export, save), position (left/right)
   - **Copy / paste style:** *Copy style* on one button, *Paste style* on another (also on another sheet or in another app on the same server, in the same browser). Only the look is copied (label style, background, border, icon); label text and export settings are kept. *Reset style to default* restores the original look. Qlik's built-in Copy/Paste style does not cover these settings (and does not support buttons).
   - **Export:** file name prefix, replace accented characters in file name (é→e, ë→e…), debug

   Color expressions accept CSS colors such as `#1a7f37`, `rgb(26,127,55)` or `red`, e.g. `=If(Sum(Sales) > 1000, '#1a7f37', '#c62828')`.

## First test in a real environment (checklist)

Some Qlik-specific assumptions in the code could not be verified without a Qlik server. Please check:

1. **Active tab detection:** switch tabs in the tab container and click the button.
   - Expected: tables on the active tab are ticked and labelled "active tab".
   - If not, enable **Debug** and share the `[TableExportPlus] tables` output from the browser console (especially the `visible` field). The selector can then be adjusted to Qlik's DOM.
2. **Table order:** if the order in the menu does not match the tab order, enable **Debug**, open the menu and click **Download diagnostics**. Share the downloaded `table-export-plus-diagnostics.json`. It contains the sheet and container properties, the creation order, the order used and the tab headers found on screen; table definitions (expressions) are not included.
3. **Copy / paste style:** copy the style of one button and paste it into another; the target should update immediately. A background image from one app's media library may not exist in another app.
4. **Background image:** pick an image from the media library and check that it is displayed (relative URLs get the virtual proxy prefix).
5. **Tables missing from the menu:** check the object types (`type`) in the debug output. Any type containing "table" is treated as a table; types containing "pivot" are listed as pivot tables (tag `pivot`).
6. **Download error (HTTP 4xx):** this may be related to the virtual proxy prefix. Share the error message and the structure of the URL you open the app with.
7. **Totals values:** compare on-screen totals with the Excel totals. Try the "Auto", "Sum" and "None" totals functions.
8. **File name:** if file names with accented characters arrive broken, enable "Replace accented characters in file name".

## Development

```bash
npm install
```

```bash
npm test
```

```bash
npm run smoke
```

```bash
npm run build
```

- `npm test`: core unit tests.
- `npm run smoke`: end-to-end browser test with a mocked qlik and tab container.
- `npm run build`: builds the QMC zip into `dist/` (not committed; releases are built by GitHub Actions).

## Making changes

Changes go through a branch and a pull request, not directly to `main`:

1. Push the change to a branch (e.g. `fix/...`, `feature/...`).
2. The [CI workflow](.github/workflows/ci.yml) runs the unit and smoke tests on every push. When they pass on a branch, it opens a pull request into `main` (once; later pushes are added to the same pull request).
3. Review the pull request and merge it. Nothing reaches `main` without this step.

One-time setting: **Settings → Actions → General → Workflow permissions → Allow GitHub Actions to create and approve pull requests**.

## Releasing a new version

1. Set the new version in `extension/table-export-plus.qext`, `package.json` and `VERSION` in `extension/table-export-plus.js`.
2. Add a section `## [X.Y.Z] - YYYY-MM-DD` to `CHANGELOG.md`.
3. Merge the change into `main` (see *Making changes*).
4. Start the release in one of these ways:
   - **Actions** tab → **Release** → **Run workflow** → enter the version (e.g. `0.5.0`). The tag `vX.Y.Z` is created on `main`.
   - **Releases** page → **Draft a new release** → new tag `vX.Y.Z` on `main` → **Publish release**. The zip is attached to it a few minutes later.
   - Push a tag: `git tag vX.Y.Z && git push origin vX.Y.Z`.

The [Release workflow](.github/workflows/release.yml) checks that the version matches the files, runs the unit and smoke tests, builds the zip and publishes it on the Releases page with the changelog section as notes. If a check fails, nothing is published.

Files:
- `extension/table-export-plus.js`: Qlik side (discovery, visibility, menu, export flow).
- `extension/lib/core.js`: Qlik-independent logic (totals row, copying, naming, child ordering, button style). Tested in Node.
- `extension/lib/exceljs.min.js`: ExcelJS 4.4.0 (MIT), bundled.

## Known limitations / next steps

- Active tab detection relies on the DOM, not an official API. A short regression test is recommended after Qlik upgrades. If detection breaks, export still works; only the preselection is lost.
- Pivot tables are exported with Qlik's native export as is: no totals row is added (a pivot shows its own totals), and the result has not been verified in Qlik yet (see `docs/NOTES.md`).
- For very large tables (hundreds of thousands of rows) adding the totals row in the browser can take a few seconds.
- Possible additions: a "Filters" sheet showing the current selections, showing tab labels in the menu.

## Development notes

Qlik findings, design decisions and items not yet verified in Qlik are collected in [docs/NOTES.md](docs/NOTES.md).

## License

[MIT](LICENSE) © 2026 Caner Gökal

The extension bundles [ExcelJS](https://github.com/exceljs/exceljs) (MIT); see [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md). Both files are included in the QMC zip.
