# CLAUDE.md

Table Export Plus is a Qlik Sense Enterprise (client-managed) visualization extension: a button that
exports straight tables to Excel including the totals row, also tables inside tab containers, several
at once into one workbook. Read `README.md` for features and `docs/NOTES.md` for Qlik findings,
design decisions and what is still unverified.

## Layout

- `extension/` is exactly what ships in the QMC zip.
  - `table-export-plus.js`: Qlik side (AMD module): discovery, DOM visibility, menu, export flow,
    property panel, paint.
  - `lib/core.js`: Qlik-independent logic (totals row, worksheet copy, naming, ordering, tab container
    resolution, button style, copy/paste style). UMD; tested in Node. Put new logic here when it can
    be tested without Qlik.
  - `lib/exceljs.min.js`: vendored ExcelJS 4.4.0 (MIT). Do not edit.
- `test/core.test.js`: unit tests (`node:test`).
- `test/smoke/`: browser end-to-end test with a mocked `qlik` module and mocked engine objects.
- `.github/workflows/ci.yml`: tests on every push; opens a PR into `main` for other branches.
- `.github/workflows/release.yml`: version check, tests, zip, GitHub Release.

## Rules

- **English only** in code, comments, UI text, docs and commit messages. (Chat with the owner may be
  in Turkish.)
- **Test data must be made up.** Diagnostics files and screenshots from the owner contain real app,
  tab and column names; never copy them into the repository. Mirror the structure with neutral values.
- **Never push to `main`.** Work on a branch (`fix/...`, `feature/...`, `docs/...`) and push it; CI
  opens the pull request when the tests pass. The owner reviews and merges.
- Commits are made as `Claude <noreply@anthropic.com>`.
- Do not guess Qlik internals. When behavior depends on the real Qlik structure, ask the owner for the
  **Download diagnostics** file (Debug mode in the extension) and build on what it shows.
- Keep the Qlik behavior that is confirmed working; check `docs/NOTES.md` before changing discovery,
  ordering or visibility logic.

## Commands

```bash
npm ci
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

`npm run smoke` needs Playwright. In Claude Code cloud sessions use the preinstalled one:
`NODE_PATH=$(npm root -g) npm run smoke`. CI installs `playwright@1.49.1` with `--no-save`; do not add
Playwright to `package.json`.

## Releasing

1. On a branch: bump the version in `extension/table-export-plus.qext`, `package.json` and
   `VERSION` in `extension/table-export-plus.js` (the release workflow fails if they differ), and add a
   `## [X.Y.Z] - YYYY-MM-DD` section to `CHANGELOG.md` (move items from `Unreleased`).
2. After the PR is merged, the owner runs **Actions → Release → Run workflow** with the version.
   Cloud sessions cannot push tags (the proxy rejects them with 403), so do not try.

## Pitfalls

- Read `.qext` with `JSON.parse(fs.readFileSync(...))`, not `require()` (it is not a `.json` file).
- Headless Chromium replaces non-ASCII download file names with `download`; the smoke test therefore
  enables `asciiFileName`.
- In cloud sessions the GitHub API may run as a different account and cannot see this private
  repository; use `git` for reads and pushes. Pull requests are opened by the CI workflow.
- GitHub Actions re-runs use the workflow file of the original run; after fixing a workflow, start a
  new run instead of "Re-run".
