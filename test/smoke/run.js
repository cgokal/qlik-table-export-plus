/*
 * Browser smoke test: end-to-end flow of the extension with a mocked qlik + tab container.
 * Run: node test/smoke/run.js
 */
const http = require('http');
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const { chromium } = require('playwright');
const assert = require('assert/strict');

const ROOT = path.resolve(__dirname, '../..');

async function nativeXlsx(headers, rows) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  ws.addRow(headers);
  rows.forEach(r => ws.addRow(r));
  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Mimics the native export of a pivot table: two header rows with merged cells
async function pivotXlsx() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  ws.addRow(['Region', '2025', null, '2026', null]);
  ws.addRow([null, 'Sales', 'Qty', 'Sales', 'Qty']);
  ws.addRow(['North', 1, 2, 3, 4]);
  ws.mergeCells('A1:A2');
  ws.mergeCells('B1:C1');
  ws.mergeCells('D1:E1');
  return Buffer.from(await wb.xlsx.writeBuffer());
}

(async () => {
  const files = {
    '/vp/tempcontent/p1.xlsx': await pivotXlsx(),
    '/vp/tempcontent/p2.xlsx': await nativeXlsx(['Region', 'Sales'], [['East', 5]]),
    '/vp/tempcontent/t1.xlsx': await nativeXlsx(['Region', 'Sales'], [['North', 100], ['South', 50]]),
    '/vp/tempcontent/t2.xlsx': await nativeXlsx(['Product', 'Quantity'], [['A', 3], ['B', 4]]),
    '/vp/tempcontent/t3.xlsx': await nativeXlsx(['Customer', 'Revenue'], [['X', 10]])
  };
  const server = http.createServer((req, res) => {
    const url = req.url.split('?')[0];
    if (files[url]) {
      res.writeHead(200, { 'Content-Type': 'application/octet-stream' });
      return res.end(files[url]);
    }
    if (url === '/vp/sense/app/test/sheet/s1') {
      res.writeHead(200, { 'Content-Type': 'text/html' });
      return res.end(fs.readFileSync(path.join(__dirname, 'page.html')));
    }
    if (url === '/require.js') {
      res.writeHead(200, { 'Content-Type': 'text/javascript' });
      return res.end(fs.readFileSync(path.join(ROOT, 'node_modules/requirejs/require.js')));
    }
    if (url.startsWith('/ext/')) {
      const p = path.join(ROOT, 'extension', url.substring(5));
      if (fs.existsSync(p)) {
        res.writeHead(200, { 'Content-Type': 'text/javascript' });
        return res.end(fs.readFileSync(p));
      }
    }
    res.writeHead(404); res.end();
  });
  await new Promise(r => server.listen(0, r));
  const port = server.address().port;

  const browser = await chromium.launch();
  const page = await browser.newPage({ acceptDownloads: true });
  const errors = [];
  page.on('pageerror', e => errors.push(e.message));
  page.on('console', m => { if (m.type() === 'error') errors.push(m.text()); });

  try {
    await page.goto(`http://localhost:${port}/vp/sense/app/test/sheet/s1`);
    await page.waitForSelector('#ext .tep-main');
    const btnStyle = await page.$eval('#ext .tep-main', b => {
      const cs = getComputedStyle(b);
      const kids = [...b.querySelector('.tep-content').children].map(c => c.className);
      return {
        color: cs.color, bg: cs.backgroundColor, fontSize: cs.fontSize, fontStyle: cs.fontStyle,
        radius: cs.borderTopLeftRadius, border: cs.borderTopWidth + ' ' + cs.borderTopColor,
        fill: b.getBoundingClientRect().width === b.parentElement.getBoundingClientRect().width,
        kids, icon: b.querySelector('.tep-icon svg rect') ? 'table' : 'other'
      };
    });
    console.log('Button:', JSON.stringify(btnStyle));
    assert.deepEqual(btnStyle, {
      color: 'rgb(18, 52, 86)', bg: 'rgb(255, 200, 0)', fontSize: '18px', fontStyle: 'italic',
      radius: '12px', border: '3px rgb(255, 0, 0)', fill: true,
      kids: ['tep-label', 'tep-icon'], icon: 'table'
    });
    await page.screenshot({ path: path.join(__dirname, 'button.png'), clip: { x: 0, y: 0, width: 1280, height: 80 } });
    // edit mode: the click must not open the export menu
    await page.evaluate(() => { window.__mode = 'edit'; });
    await page.click('#ext .tep-main');
    await page.waitForTimeout(300);
    assert.equal(await page.$('.tep-backdrop'), null, 'menu must not open in edit mode');
    await page.evaluate(() => { window.__mode = 'analysis'; });

    await page.click('#ext .tep-main');
    await page.waitForSelector('.tep-item');

    const items = await page.$$eval('.tep-item', els => els.map(e => ({
      name: e.querySelector('.tep-name').textContent,
      tag: e.querySelector('.tep-tag').textContent,
      checked: e.querySelector('input').checked
    })));
    const groups = await page.$$eval('.tep-grp', els => els.map(e => e.textContent));
    console.log('Menu:', JSON.stringify(items), JSON.stringify(groups));
    assert.deepEqual(items, [
      { name: 'Sheet Table', tag: 'on sheet', checked: true },
      { name: 'Open Items', tag: 'active tab', checked: true },
      { name: 'Closed Items', tag: 'other tab', checked: false },
      { name: 'Newest Table', tag: 'other tab', checked: false },
      { name: 'Region Sales', tag: 'active tab', checked: true },
      { name: 'Product Quantity', tag: 'other tab', checked: false },
      { name: 'Beta Table', tag: 'active tab', checked: true },
      { name: 'Alpha Table', tag: 'other tab', checked: false },
      { name: 'Legacy Pivot', tag: 'on sheet', checked: true },
      { name: 'New Pivot', tag: 'on sheet', checked: true },
      { name: 'Empty Pivot', tag: 'on sheet', checked: false },
      { name: 'Surprise Pivot', tag: 'on sheet', checked: true }
    ]);
    // a table without data is flagged, cannot be ticked and is skipped by "Select all"
    const emptyRow = await page.$eval('.tep-item:has-text("Empty Pivot")', e => ({
      disabled: e.querySelector('input').disabled, tags: [...e.querySelectorAll('.tep-tag')].map(t => t.textContent)
    }));
    assert.deepEqual(emptyRow, { disabled: true, tags: ['on sheet', 'pivot', 'no data'] });
    assert.match(await page.textContent('.tep-status'), /1 without data/);
    assert.deepEqual(groups, ['Sheet', 'Tab container', 'Sales Tabs', 'Other Tabs', 'Sheet']);
    // pivots carry an extra "pivot" tag, tables do not
    const pivotTags = await page.$$eval('.tep-item', els => els.map(e => e.querySelectorAll('.tep-tag').length));
    assert.deepEqual(pivotTags, [1, 1, 1, 1, 1, 1, 1, 1, 2, 2, 3, 2]);

    await page.click('.tep-ft .tep-link:has-text("Select all")');
    assert.equal(await page.$eval('.tep-item:has-text("Empty Pivot") input', i => i.checked), false);
    assert.equal(await page.$$eval('.tep-item input:not(:disabled)', is => is.every(i => i.checked)), true);
    await page.click('.tep-ft .tep-link:has-text("Clear selection")');
    // restore the default preselection for the export below
    for (const name of ['Sheet Table', 'Open Items', 'Region Sales', 'Beta Table', 'Legacy Pivot', 'New Pivot', 'Surprise Pivot']) {
      await page.check(`.tep-item:has-text("${name}") input`);
    }

    // diagnostics download (debug mode)
    const [diagDl] = await Promise.all([
      page.waitForEvent('download'),
      page.click('text=Download diagnostics')
    ]);
    assert.equal(diagDl.suggestedFilename(), 'table-export-plus-diagnostics.json');
    const diag = JSON.parse(fs.readFileSync(await diagDl.path(), 'utf8'));
    const src = Object.fromEntries(diag.menuOrder.filter(t => t.container).map(t => [t.container.id, t.container.orderSource]));
    console.log('Diagnostics order sources:', JSON.stringify(src), 'dom tabs:', JSON.stringify(diag.dom.tabD.tabLabels));
    assert.deepEqual(src, { tabE: 'tabs', tabC: 'properties', tabD: 'screen-tabs' });
    assert.deepEqual(diag.objects.find(o => o.id === 'tabE').hiddenByCondition, ['cccc3333-0003']);
    assert.deepEqual(diag.dom.tabD.tabLabels, ['Beta Table', 'Alpha Table']);
    assert.ok(diag.objects.some(o => o.id === 'tabD' && o.orderSource === 'creation' && o.properties && o.layout && o.layout.title === 'Other Tabs'));
    assert.ok(diag.objects.some(o => o.id === 'tblA' && o.table && !o.properties));

    const [download] = await Promise.all([
      page.waitForEvent('download'),
      page.click('.tep-ft .tep-btn')
    ]);
    // the pivot the engine refused (13001) is skipped and reported, the other tables are still exported
    await page.waitForFunction(() => /Skipped, no data: Surprise Pivot/.test(document.querySelector('.tep-status').textContent));
    const fileName = download.suggestedFilename();
    console.log('File:', fileName);
    assert.match(fileName, /^Report_Sales Overview Belgie_\d{8}_\d{4}\.xlsx$/);

    const buf = fs.readFileSync(await download.path());
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);
    const dump = wb.worksheets.map(ws => ({
      name: ws.name,
      rows: ws.getSheetValues().slice(1).map(r => (r || []).slice(1))
    }));
    console.log('Excel:', JSON.stringify(dump));
    assert.deepEqual(dump, [
      { name: 'Sheet Table', rows: [['Customer', 'Revenue'], ['X', 10], ['Grand total', 10]] },
      { name: 'Open Items', rows: [['Region', 'Sales'], ['Totals', 150], ['North', 100], ['South', 50]] },
      { name: 'Region Sales', rows: [['Region', 'Sales'], ['Totals', 150], ['North', 100], ['South', 50]] },
      { name: 'Beta Table', rows: [['Product', 'Quantity'], ['Totals', 7], ['A', 3], ['B', 4]] },
      // pivots: native export as is, no totals row (the hypercube grand total 999 must not appear)
      { name: 'Legacy Pivot', // ExcelJS reports the master value for every cell of a merged range
      rows: [['Region', '2025', '2025', '2026', '2026'], ['Region', 'Sales', 'Qty', 'Sales', 'Qty'], ['North', 1, 2, 3, 4]] },
      { name: 'New Pivot', rows: [['Region', 'Sales'], ['East', 5]] }
    ]);
    // merged pivot headers survive the copy into the combined workbook
    assert.deepEqual(wb.getWorksheet('Legacy Pivot').model.merges.slice().sort(), ['A1:A2', 'B1:C1', 'D1:E1']);
    assert.equal(wb.worksheets[1].getRow(2).getCell(2).font.bold, true);
    // only tables without data selected: nothing is downloaded and the user is told why
    await page.click('.tep-ft .tep-link:has-text("Select all")');
    await page.click('.tep-ft .tep-link:has-text("Clear selection")');
    await page.check('.tep-item:has-text("Surprise Pivot") input');
    let unexpectedDownload = false;
    page.once('download', () => { unexpectedDownload = true; });
    await page.click('.tep-ft .tep-btn');
    await page.waitForFunction(() => /Nothing was exported: there is no data in Surprise Pivot/.test(document.querySelector('.tep-status').textContent));
    assert.equal(unexpectedDownload, false);
    await page.click('.tep-ft .tep-sec');

    // empty label: no fallback text, icon only
    const emptyLabel = await page.evaluate(() => {
      const root = document.getElementById('ext');
      window.__ext.paint.call({}, [root], Object.assign({}, window.__layout, { buttonLabel: '' }));
      const btn = root.querySelector('.tep-main');
      return { text: btn.textContent, label: !!btn.querySelector('.tep-label'), icon: !!btn.querySelector('.tep-icon') };
    });
    console.log('Empty label:', JSON.stringify(emptyLabel));
    assert.deepEqual(emptyLabel, { text: '', label: false, icon: true });

    // copy style from the first button, paste into a second button (through its backendApi)
    const paste = await page.evaluate(async () => {
      const items = window.__ext.definition.items.settings.items.styleTools.items;
      const stored = { qInfo: { qId: 'btn2' }, buttonLabel: 'Second', filePrefix: 'Keep', style: {}, icon: {} };
      const api2 = {
        getProperties: () => Promise.resolve(JSON.parse(JSON.stringify(stored))),
        setProperties: p => { Object.assign(stored, p); return Promise.resolve(); }
      };
      const div = document.createElement('div');
      div.style.height = '50px';
      document.body.appendChild(div);
      window.__ext.paint.call({ backendApi: api2 }, [div], { qInfo: { qId: 'btn2' }, buttonLabel: 'Second' });

      items.copyStyle.action(Object.assign({ qInfo: { qId: 'extObj' } }, window.__layout));
      const panelData = { qInfo: { qId: 'btn2' }, buttonLabel: 'Second', style: {}, icon: {} };
      items.pasteStyle.action(panelData);
      await new Promise(r => setTimeout(r, 100));
      const toast = [...document.querySelectorAll('.tep-toast')].map(t => t.textContent);

      // repaint the second button with its new properties
      window.__ext.paint.call({ backendApi: api2 }, [div], stored);
      const cs = getComputedStyle(div.querySelector('.tep-main'));
      return {
        label: stored.buttonLabel, prefix: stored.filePrefix,
        bgExpr: stored.style.bgColorExpr, icon: stored.icon,
        rendered: { bg: cs.backgroundColor, color: cs.color, text: div.textContent },
        toast
      };
    });
    console.log('Paste style:', JSON.stringify(paste));
    assert.deepEqual(paste, {
      label: 'Second', prefix: 'Keep', bgExpr: 'rgb(255, 200, 0)',
      icon: { show: true, name: 'table', position: 'right' },
      rendered: { bg: 'rgb(255, 200, 0)', color: 'rgb(18, 52, 86)', text: 'Second' },
      toast: ['Style copied', 'Style pasted']
    });

    assert.deepEqual(errors, []);
    console.log('SMOKE TEST OK');
  } catch (e) {
    console.error('SMOKE TEST FAILED', e, errors);
    await page.screenshot({ path: path.join(__dirname, 'failure.png') });
    process.exitCode = 1;
  } finally {
    await browser.close();
    server.close();
  }
})();
