const test = require('node:test');
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const core = require('../extension/lib/core.js');

function layoutFixture(overrides = {}) {
  return Object.assign({
    totals: { show: true, position: 'noTotals', label: 'Grand total' },
    qHyperCube: {
      qDimensionInfo: [{ qFallbackTitle: 'Region' }, { qFallbackTitle: 'Product' }],
      qMeasureInfo: [{ qFallbackTitle: 'Sales' }, { qFallbackTitle: 'Quantity' }],
      qColumnOrder: [],
      qGrandTotalRow: [
        { qText: '1,234.50', qNum: 1234.5 },
        { qText: '42', qNum: 42 }
      ]
    }
  }, overrides);
}

// Worksheet resembling a Qlik native export: header + data, with a number format
async function nativeLikeWorkbook(headers, rows) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  ws.addRow(headers);
  rows.forEach(r => ws.addRow(r));
  ws.getColumn(3).numFmt = '#,##0.00';
  for (let r = 2; r <= rows.length + 1; r++) ws.getRow(r).getCell(3).numFmt = '#,##0.00';
  // write and reload to simulate loading a real file
  const buf = await wb.xlsx.writeBuffer();
  const wb2 = new ExcelJS.Workbook();
  await wb2.xlsx.load(buf);
  return wb2;
}

const vals = row => Array.from({ length: row.cellCount }, (_, i) => {
  const v = row.getCell(i + 1).value;
  return v === null ? undefined : v;
});

async function roundTrip(wb) {
  const buf = await wb.xlsx.writeBuffer();
  const out = new ExcelJS.Workbook();
  await out.xlsx.load(buf);
  return out;
}

const HEADERS = ['Region', 'Product', 'Sales', 'Quantity'];

test('resolveTotalsPosition', () => {
  assert.equal(core.resolveTotalsPosition({ totals: { show: true } }), 'top');
  assert.equal(core.resolveTotalsPosition({ totals: { show: false, position: 'bottom' } }), 'bottom');
  assert.equal(core.resolveTotalsPosition({ totals: { show: false, position: 'top' } }), 'top');
  assert.equal(core.resolveTotalsPosition({ totals: { show: false, position: 'noTotals' } }), null);
  assert.equal(core.resolveTotalsPosition({ qHyperCube: { qGrandTotalRow: [{ qNum: 1 }] } }), 'top');
  assert.equal(core.resolveTotalsPosition({ qHyperCube: {} }), null);
});

test('buildTotalRow: label in first dimension, correct measure values', () => {
  const r = core.buildTotalRow(layoutFixture(), HEADERS);
  assert.deepEqual(r.values, ['Grand total', null, 1234.5, 42]);
});

test('buildTotalRow: different column order is matched by title', () => {
  const r = core.buildTotalRow(layoutFixture(), ['Quantity', 'Region', 'Sales', 'Product']);
  assert.deepEqual(r.values, [42, 'Grand total', 1234.5, null]);
});

test('buildTotalRow: hidden column (missing from export) is skipped', () => {
  const r = core.buildTotalRow(layoutFixture(), ['Region', 'Quantity']);
  assert.deepEqual(r.values, ['Grand total', 42]);
});

test('buildTotalRow: positional fallback using qColumnOrder', () => {
  const l = layoutFixture();
  l.qHyperCube.qColumnOrder = [2, 0, 1, 3];
  // headers do not match (e.g. label differences) -> follow qColumnOrder
  const r = core.buildTotalRow(l, ['x', 'y', 'z', 'w']);
  assert.deepEqual(r.values, [1234.5, 'Grand total', null, 42]);
});

test('buildTotalRow: totals "None" (qNum NaN) comes through as text/empty', () => {
  const l = layoutFixture();
  l.qHyperCube.qGrandTotalRow = [{ qText: '', qNum: 'NaN' }, { qText: '-', qNum: 'NaN' }];
  const r = core.buildTotalRow(l, HEADERS);
  assert.deepEqual(r.values, ['Grand total', null, '', null]);
});

test('buildTotalRow: empty label -> "Totals"', () => {
  const l = layoutFixture({ totals: { show: true, label: '  ' } });
  const r = core.buildTotalRow(l, HEADERS);
  assert.equal(r.values[0], 'Totals');
});

test('buildTotalRow: headers with special characters and Dutch accents', () => {
  const l = layoutFixture();
  l.qHyperCube.qDimensionInfo = [{ qFallbackTitle: 'Regio / Land?' }, { qFallbackTitle: 'Coöperatie' }];
  l.qHyperCube.qMeasureInfo = [{ qFallbackTitle: 'Omzet (€)' }, { qFallbackTitle: 'Aantal [stuks]' }];
  const r = core.buildTotalRow(l, ['Aantal [stuks]', 'Regio / Land?', 'Coöperatie', 'Omzet (€)']);
  assert.deepEqual(r.values, [42, 'Grand total', null, 1234.5]);
});

test('applyTotals: top (Auto) - inserted below the header, format kept', async () => {
  const wb = await nativeLikeWorkbook(HEADERS, [
    ['North', 'A', 1000, 30],
    ['South', 'B', 234.5, 12]
  ]);
  const res = core.applyTotals(wb.worksheets[0], layoutFixture());
  assert.deepEqual(res, { added: true, position: 'top', row: 2 });
  const ws = (await roundTrip(wb)).worksheets[0];
  assert.equal(ws.rowCount, 4);
  assert.deepEqual(vals(ws.getRow(2)), ['Grand total', undefined, 1234.5, 42]);
  assert.equal(ws.getRow(2).getCell(3).numFmt, '#,##0.00');
  assert.equal(ws.getRow(2).getCell(1).font.bold, true);
  assert.deepEqual(vals(ws.getRow(3)), ['North', 'A', 1000, 30]);
  assert.deepEqual(vals(ws.getRow(1)), HEADERS);
});

test('applyTotals: bottom - appended after the last row', async () => {
  const wb = await nativeLikeWorkbook(HEADERS, [
    ['North', 'A', 1000, 30],
    ['South', 'B', 234.5, 12]
  ]);
  const res = core.applyTotals(wb.worksheets[0], layoutFixture({ totals: { show: false, position: 'bottom', label: 'Grand total' } }));
  assert.equal(res.position, 'bottom');
  const ws = (await roundTrip(wb)).worksheets[0];
  assert.equal(ws.rowCount, 4);
  assert.deepEqual(vals(ws.getRow(4)), ['Grand total', undefined, 1234.5, 42]);
  assert.equal(ws.getRow(4).getCell(3).numFmt, '#,##0.00');
});

test('applyTotals: leaves the sheet untouched when totals are off', async () => {
  const wb = await nativeLikeWorkbook(HEADERS, [['North', 'A', 1, 1]]);
  const res = core.applyTotals(wb.worksheets[0], layoutFixture({ totals: { show: false, position: 'noTotals' } }));
  assert.equal(res.added, false);
  assert.equal(wb.worksheets[0].rowCount, 2);
});

test('applyTotals: with no data (empty selection result) only the totals row is added', async () => {
  const wb = await nativeLikeWorkbook(HEADERS, []);
  const res = core.applyTotals(wb.worksheets[0], layoutFixture());
  assert.equal(res.added, true);
  assert.equal(wb.worksheets[0].rowCount, 2);
});

test('copyWorksheet: values, formats and widths are copied', async () => {
  const src = await nativeLikeWorkbook(HEADERS, [['North', 'A', 1000, 30]]);
  src.worksheets[0].getColumn(1).width = 25;
  core.applyTotals(src.worksheets[0], layoutFixture());
  const out = new ExcelJS.Workbook();
  core.copyWorksheet(src.worksheets[0], out.addWorksheet('Copy'));
  const ws = (await roundTrip(out)).worksheets[0];
  assert.equal(ws.name, 'Copy');
  assert.equal(ws.getColumn(1).width, 25);
  assert.deepEqual(vals(ws.getRow(2)), ['Grand total', undefined, 1234.5, 42]);
  assert.equal(ws.getRow(2).getCell(1).font.bold, true);
  assert.equal(ws.getRow(3).getCell(3).numFmt, '#,##0.00');
});

test('copyWorksheet: merged cells (pivot headers) are copied', async () => {
  const src = new ExcelJS.Workbook();
  const sws = src.addWorksheet('Pivot');
  sws.addRow(['Region', '2025', null, '2026', null]);
  sws.addRow([null, 'Sales', 'Qty', 'Sales', 'Qty']);
  sws.addRow(['North', 1, 2, 3, 4]);
  sws.mergeCells('B1:C1');
  sws.mergeCells('D1:E1');
  sws.mergeCells('A1:A2');
  const out = new ExcelJS.Workbook();
  core.copyWorksheet(sws, out.addWorksheet('Copy'));
  const ws = (await roundTrip(out)).worksheets[0];
  assert.deepEqual(ws.model.merges.slice().sort(), ['A1:A2', 'B1:C1', 'D1:E1']);
  assert.equal(ws.getCell('B1').value, '2025');
  assert.equal(ws.getCell('D1').value, '2026');
  assert.deepEqual(vals(ws.getRow(3)), ['North', 1, 2, 3, 4]);
});

test('classifyObjectType: tables, pivots, everything else', () => {
  assert.equal(core.classifyObjectType('sn-table'), 'table');
  assert.equal(core.classifyObjectType('table'), 'table');
  assert.equal(core.classifyObjectType('pivot-table'), 'pivot');
  assert.equal(core.classifyObjectType('sn-pivot-table'), 'pivot');
  assert.equal(core.classifyObjectType('SN-Pivot-Table'), 'pivot');
  assert.equal(core.classifyObjectType('table-export-plus'), null);
  assert.equal(core.classifyObjectType('sn-tabbed-container'), null);
  assert.equal(core.classifyObjectType('barchart'), null);
  assert.equal(core.classifyObjectType(undefined), null);
});

test('isEmptyHyperCube: only a known size of zero counts as empty', () => {
  assert.equal(core.isEmptyHyperCube({ qHyperCube: { qSize: { qcx: 3, qcy: 0 } } }), true);
  assert.equal(core.isEmptyHyperCube({ qHyperCube: { qSize: { qcx: 0, qcy: 5 } } }), true);
  assert.equal(core.isEmptyHyperCube({ qHyperCube: { qSize: { qcx: 3, qcy: 5 } } }), false);
  assert.equal(core.isEmptyHyperCube({ qHyperCube: {} }), false);
  assert.equal(core.isEmptyHyperCube({}), false);
  assert.equal(core.isEmptyHyperCube(undefined), false);
});

test('isNoDataError: engine error 13001 only', () => {
  assert.equal(core.isNoDataError({ code: 13001, message: 'x' }), true);
  assert.equal(core.isNoDataError({ code: '13001' }), true);
  assert.equal(core.isNoDataError({ error: { code: 13001 } }), true);
  assert.equal(core.isNoDataError({ code: 15000 }), false);
  assert.equal(core.isNoDataError(new Error('boom')), false);
  assert.equal(core.isNoDataError(null), false);
});

test('sanitizeSheetName: forbidden characters, 31 char limit, uniqueness', () => {
  const used = {};
  assert.equal(core.sanitizeSheetName('Sales / Region [2026]', used), 'Sales Region 2026');
  assert.equal(core.sanitizeSheetName('Sales / Region [2026]', used), 'Sales Region 2026 (2)');
  assert.equal(core.sanitizeSheetName('Omzet? Regio: *Noord*', used), 'Omzet Regio Noord');
  assert.equal(core.sanitizeSheetName('Coöperatie België', used), 'Coöperatie België');
  const long = core.sanitizeSheetName('A'.repeat(40), used);
  assert.equal(long.length, 31);
  assert.equal(core.sanitizeSheetName('A'.repeat(40), used).length, 31);
  assert.equal(core.sanitizeSheetName('', used), 'Sheet');
});

test('buildFileName: sheet name + timestamp, special characters removed', () => {
  const d = new Date(2026, 10, 20, 9, 5);
  assert.equal(core.buildFileName({ sheetName: 'Sales Overview', date: d }), 'Sales Overview_20261120_0905.xlsx');
  assert.equal(core.buildFileName({ prefix: 'Report', sheetName: 'A/B?', tableName: 'T:1 "x" <y>|*', date: d }), 'Report_A B_T 1 x y_20261120_0905.xlsx');
  assert.equal(core.buildFileName({ sheetName: 'Coöperatie België', date: d }), 'Coöperatie België_20261120_0905.xlsx');
});

test('buildFileName: ascii option replaces accented characters', () => {
  const d = new Date(2026, 10, 20, 9, 5);
  assert.equal(core.buildFileName({ sheetName: 'Coöperatie België één', date: d, ascii: true }), 'Cooperatie Belgie een_20261120_0905.xlsx');
  assert.equal(core.toAscii('Straße café 日本'), 'Strasse cafe __');
});

test('orderChildIds: follows the tab order in properties, not creation order', () => {
  // created: A, B, C (C added last) - but C was moved to the first tab
  const props = {
    qInfo: { qId: 'tabC', qType: 'sn-tabbed-container' },
    tabs: [
      { label: 'New', settings: { content: 'C' } },
      { label: 'Region', content: 'A' },
      { label: 'Product', content: 'B' }
    ]
  };
  assert.deepEqual(core.orderChildIds(['A', 'B', 'C'], props, 'tabC'), ['C', 'A', 'B']);
});

test('orderChildIds: ignores own id and hypercube, unreferenced children come last', () => {
  const props = {
    qInfo: { qId: 'self' },
    qHyperCubeDef: { qDimensions: [{ cId: 'Z' }] },
    children: [{ refId: 'B' }]
  };
  assert.deepEqual(core.orderChildIds(['A', 'B'], props, 'self'), ['B', 'A']);
});

test('orderChildIds: picks up children referenced only by reference-like keys', () => {
  const props = { tabs: [{ childRefId: 'X' }, { childRefId: 'A' }] };
  assert.deepEqual(core.orderChildIds(['A'], props), ['X', 'A']);
});

test('orderChildIds: no properties -> creation order', () => {
  assert.deepEqual(core.orderChildIds(['A', 'B'], {}), ['A', 'B']);
});

test('orderSheetCells: top to bottom, then left to right (grid and bounds)', () => {
  const grid = { cells: [{ name: 'a', row: 5, col: 0 }, { name: 'b', row: 0, col: 12 }, { name: 'c', row: 0, col: 0 }] };
  assert.deepEqual(core.orderSheetCells(['a', 'b', 'c', 'd'], grid), ['c', 'b', 'a', 'd']);
  const bounds = { cells: [{ name: 'a', bounds: { y: 50, x: 0 } }, { name: 'b', bounds: { y: 10, x: 40 } }, { name: 'c', bounds: { y: 10, x: 5 } }] };
  assert.deepEqual(core.orderSheetCells(['a', 'b', 'c'], bounds), ['c', 'b', 'a']);
});

test('resolveButtonStyle: defaults', () => {
  const s = core.resolveButtonStyle({});
  assert.equal(s.button.backgroundColor, '#0f9d4a');
  assert.equal(s.button.color, '#ffffff');
  assert.equal(s.button.fontSize, '13px');
  assert.equal(s.button.border, '1px solid #0a7d3b');
  assert.equal(s.button.width, 'auto');
  assert.deepEqual(s.icon, { show: true, name: 'download', position: 'left' });
});

test('resolveButtonStyle: picker values, expressions, font style, fill, no border', () => {
  const s = core.resolveButtonStyle({
    style: {
      size: 'fill', fontSize: 20, fontColor: { index: -1, color: '#111111' },
      bgColor: { index: 3, color: '#222222' }, bgColorExpr: 'rgb(1,2,3)',
      bold: false, italic: true, underline: true, align: 'right', borderShow: false, borderRadius: 10
    },
    icon: { show: false, name: 'table', position: 'right' }
  });
  assert.equal(s.button.color, '#111111');
  assert.equal(s.button.backgroundColor, 'rgb(1,2,3)');
  assert.equal(s.button.fontWeight, '400');
  assert.equal(s.button.fontStyle, 'italic');
  assert.equal(s.button.textDecoration, 'underline');
  assert.equal(s.button.justifyContent, 'flex-end');
  assert.equal(s.button.border, 'none');
  assert.equal(s.button.borderRadius, '10px');
  assert.equal(s.button.width, '100%');
  assert.deepEqual(s.icon, { show: false, name: 'table', position: 'right' });
});

test('resolveButtonStyle: invalid expression falls back, background image resolved', () => {
  const s = core.resolveButtonStyle({
    style: {
      fontColorExpr: 'not a color;}', fontSize: 'abc',
      bgImageEnabled: true, bgImage: { qStaticContentUrl: { qUrl: '/appcontent/x/logo.png' } }, bgImageSize: 'contain'
    }
  }, u => '/vp' + u);
  assert.equal(s.button.color, '#ffffff');
  assert.equal(s.button.fontSize, '13px');
  assert.equal(s.button.backgroundImage, 'url("/vp/appcontent/x/logo.png")');
  assert.equal(s.button.backgroundSize, 'contain');
});

test('referencedChildIds: only known children found in properties, in order', () => {
  const props = { qInfo: { qId: 'self' }, tabs: [{ x: 'B' }, { y: 'A' }, { childRefId: 'unknown' }] };
  assert.deepEqual(core.referencedChildIds(['A', 'B', 'C'], props, 'self'), ['B', 'A']);
  assert.deepEqual(core.referencedChildIds(['A', 'B'], { tabs: [{ label: 'Region' }] }), []);
});

test('orderByTabLabels: matches titles to tab labels, unmatched last', () => {
  const items = [{ t: 'Region Sales' }, { t: 'Product Quantity' }, { t: 'Unlabelled' }, { t: 'Newest  table' }];
  const r = core.orderByTabLabels(items, ['newest table', 'Region Sales', 'Product Quantity'], i => i.t);
  assert.deepEqual(r.items.map(i => i.t), ['Newest  table', 'Region Sales', 'Product Quantity', 'Unlabelled']);
  assert.equal(r.matched, 3);
});

test('orderByTabLabels: duplicate titles take labels in order', () => {
  const items = [{ id: 1, t: 'Sales' }, { id: 2, t: 'Sales' }, { id: 3, t: 'Cost' }];
  const r = core.orderByTabLabels(items, ['Cost', 'Sales', 'Sales'], i => i.t);
  assert.deepEqual(r.items.map(i => i.id), [3, 1, 2]);
});

test('copy/paste style: only style and icon are transferred', () => {
  const source = {
    qInfo: { qId: 'src' }, buttonLabel: 'Download', filePrefix: 'A', debug: true,
    style: { fontSize: 20, bgColor: { index: -1, color: '#000000' }, bgImage: { qStaticContentUrlDef: { qUrl: '/x.png' } } },
    icon: { show: false, name: 'table', position: 'right' }
  };
  const target = { qInfo: { qId: 'dst' }, buttonLabel: 'Export', filePrefix: 'B', debug: false, style: { fontSize: 10 }, icon: { show: true } };
  const copied = core.parseCopiedStyle(JSON.stringify(core.extractStyle(source)));
  assert.ok(copied);
  const result = core.applyStyle(target, copied);
  assert.deepEqual(result.style, source.style);
  assert.deepEqual(result.icon, source.icon);
  assert.equal(result.buttonLabel, 'Export');
  assert.equal(result.filePrefix, 'B');
  assert.equal(result.debug, false);
  assert.equal(result.qInfo.qId, 'dst');
  // the copy is independent of the source object
  source.style.fontSize = 99;
  assert.equal(result.style.fontSize, 20);
  // the input properties are not mutated
  assert.equal(target.style.fontSize, 10);
});

test('parseCopiedStyle: rejects unrelated or broken values', () => {
  assert.equal(core.parseCopiedStyle(null), null);
  assert.equal(core.parseCopiedStyle('not json'), null);
  assert.equal(core.parseCopiedStyle('{"kind":"other","v":1,"style":{},"icon":{}}'), null);
  assert.equal(core.parseCopiedStyle('{"kind":"table-export-plus-style","v":2,"style":{},"icon":{}}'), null);
  assert.equal(core.parseCopiedStyle('{"kind":"table-export-plus-style","v":1,"style":{}}'), null);
});

test('defaultStyleProps: resolves to the default look', () => {
  const s = core.resolveButtonStyle(core.defaultStyleProps());
  const d = core.resolveButtonStyle({});
  assert.deepEqual(s, d);
});

// Mirrors the structure of an sn-tabbed-container (Qlik Sense May 2026); values are made up
const TABBED_PROPS = {
  qInfo: { qId: 'TabBox1', qType: 'sn-tabbed-container' },
  objects: [
    { childRefId: 'refTabA1', label: 'Open Items', condition: { qValueExpression: { qExpr: '' } } },
    { childRefId: 'refTabB2', label: 'Closed Items', condition: { qValueExpression: { qExpr: '' } } },
    { childRefId: 'refTabC3', label: 'Closed Items', condition: { qValueExpression: { qExpr: '0' } } }
  ]
};
const REF_TO_ID = { refTabA1: 'tbl-1', refTabB2: 'tbl-2', refTabC3: 'tbl-3' };

test('resolveTabEntries: tab order, labels and literal 0 condition (no layout)', () => {
  assert.deepEqual(core.resolveTabEntries(TABBED_PROPS, null, REF_TO_ID), [
    { id: 'tbl-1', refId: 'refTabA1', label: 'Open Items', hidden: false },
    { id: 'tbl-2', refId: 'refTabB2', label: 'Closed Items', hidden: false },
    { id: 'tbl-3', refId: 'refTabC3', label: 'Closed Items', hidden: true }
  ]);
});

test('resolveTabEntries: evaluated condition from the layout wins', () => {
  const props = JSON.parse(JSON.stringify(TABBED_PROPS));
  props.objects[0].condition.qValueExpression.qExpr = "=GetSelectedCount(Year) > 0";
  props.objects[2].condition.qValueExpression.qExpr = '=1=1';
  const layout = { objects: [
    { childRefId: 'refTabA1', label: 'Open Items', condition: 0 },
    { childRefId: 'refTabB2', label: 'Closed Items', condition: 0 }, // empty expression -> always shown
    { childRefId: 'refTabC3', label: 'Closed Items', condition: -1 }
  ] };
  assert.deepEqual(core.resolveTabEntries(props, layout, REF_TO_ID).map(e => e.hidden), [true, false, false]);
});

test('resolveTabEntries: reordered tabs and unresolvable entries', () => {
  const props = { objects: [TABBED_PROPS.objects[1], { childRefId: 'unknown', label: 'X' }, TABBED_PROPS.objects[0]] };
  assert.deepEqual(core.resolveTabEntries(props, null, REF_TO_ID).map(e => e.id), ['tbl-2', 'tbl-1']);
  assert.equal(core.resolveTabEntries({ tabs: [] }, null, REF_TO_ID), null);
  assert.equal(core.resolveTabEntries(TABBED_PROPS, null, {}), null);
});

test('isConditionFalse', () => {
  assert.equal(core.isConditionFalse('', 0), false);
  assert.equal(core.isConditionFalse('  ', undefined), false);
  assert.equal(core.isConditionFalse('0', undefined), true);
  assert.equal(core.isConditionFalse('=0', undefined), true);
  assert.equal(core.isConditionFalse('=False()', undefined), true);
  assert.equal(core.isConditionFalse('=vShow', undefined), false);
  assert.equal(core.isConditionFalse('=vShow', '0'), true);
  assert.equal(core.isConditionFalse('=vShow', -1), false);
  assert.equal(core.isConditionFalse('=vShow', { qNum: 0, qText: '0' }), true);
});

test('activeRefFromTabAttrs', () => {
  assert.equal(core.activeRefFromTabAttrs('TabBox1', { id: 'tab-TabBox1-refTabA1' }), 'refTabA1');
  assert.equal(core.activeRefFromTabAttrs('TabBox1', { id: 'x', testId: 'container-tab-refTabB2' }), 'refTabB2');
  assert.equal(core.activeRefFromTabAttrs('TabBox1', { id: 'tab-Other-refTabA1' }), null);
});
