/*
 * Table Export Plus - Qlik Sense Enterprise extension
 * Copyright (c) 2026 Caner Gökal. MIT License, see LICENSE.
 *
 * Flow:
 *  1. On click, all table objects on the current sheet (including those inside containers /
 *     tab containers) are discovered recursively through the engine.
 *  2. Objects currently visible in the DOM are detected -> tables on the active tab are preselected.
 *  3. For each selected table the native engine ExportData (xlsx) is fetched, opened with ExcelJS,
 *     and the totals row from layout.qHyperCube.qGrandTotalRow is appended.
 *  4. When several tables are selected they become separate sheets in one file.
 *     The file name contains the sheet name.
 */
define([
  'qlik',
  './lib/core',
  './lib/exceljs.min'
], function (qlik, core, ExcelJSModule) {
  'use strict';

  var ExcelJS = ExcelJSModule || window.ExcelJS;
  var NS = 'tep';
  var SELF_TYPE = 'table-export-plus';
  var VERSION = '0.6.1';

  // Exportable object types: straight tables ("table", "sn-table", ...) and pivot tables
  // ("pivot-table", "sn-pivot-table"). Returns 'table', 'pivot' or null (see core.classifyObjectType).
  function tableKind(type) {
    return core.classifyObjectType(type);
  }

  // ---------------------------------------------------------------------------
  // Styles
  // ---------------------------------------------------------------------------
  var CSS = [
    '.' + NS + '-wrap{display:flex;align-items:center;justify-content:center;height:100%;width:100%;box-sizing:border-box;}',
    '.' + NS + '-main{font-family:inherit;line-height:1.2;padding:6px 14px;cursor:pointer;display:inline-flex;gap:6px;align-items:center;max-width:100%;box-sizing:border-box;overflow:hidden;}',
    '.' + NS + '-main:hover{filter:brightness(0.92);}',
    '.' + NS + '-main:focus-visible{outline:2px solid #3f8ab3;outline-offset:2px;}',
    // Icon and label sit in one line of text. The icon is placed relative to the text baseline and
    // centered on the cap height of the font (1cap), not on the line box, which also holds descender space.
    '.' + NS + '-content{display:block;min-width:0;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}',
    '.' + NS + '-icon{display:inline-block;width:1.15em;height:1.15em;vertical-align:-0.225em;vertical-align:calc((1cap - 1.15em) / 2);}',
    '.' + NS + '-icon:not(:only-child):first-child{margin-right:0.45em;}',
    '.' + NS + '-icon:not(:only-child):last-child{margin-left:0.45em;}',
    '.' + NS + '-icon svg{display:block;width:100%;height:100%;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;}',
    '.' + NS + '-btn{font:inherit;font-size:13px;font-weight:600;padding:6px 14px;border-radius:4px;border:1px solid #0a7d3b;background:#0f9d4a;color:#fff;cursor:pointer;display:inline-flex;gap:6px;align-items:center;max-width:100%;}',
    '.' + NS + '-btn:hover{background:#0a7d3b;}',
    '.' + NS + '-btn[disabled]{opacity:.6;cursor:progress;}',
    '.' + NS + '-backdrop{position:fixed;inset:0;background:rgba(0,0,0,.25);z-index:10000;display:flex;align-items:center;justify-content:center;}',
    '.' + NS + '-dlg{background:#fff;color:#333;border-radius:6px;box-shadow:0 8px 32px rgba(0,0,0,.25);width:min(480px,calc(100vw - 32px));max-height:min(70vh,640px);display:flex;flex-direction:column;font-family:"Source Sans Pro",Arial,sans-serif;font-size:14px;}',
    '.' + NS + '-hd{padding:14px 16px 8px;font-size:16px;font-weight:600;border-bottom:1px solid #eee;}',
    '.' + NS + '-sub{font-size:12px;font-weight:400;color:#777;margin-top:2px;}',
    '.' + NS + '-list{overflow:auto;padding:8px 16px;flex:1;}',
    '.' + NS + '-grp{font-size:11px;text-transform:uppercase;letter-spacing:.04em;color:#888;margin:10px 0 4px;}',
    '.' + NS + '-item{display:flex;align-items:center;gap:8px;padding:5px 0;cursor:pointer;}',
    '.' + NS + '-item input{margin:0;}',
    '.' + NS + '-name{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}',
    '.' + NS + '-tag{font-size:11px;padding:1px 6px;border-radius:8px;background:#eef6f0;color:#0a7d3b;white-space:nowrap;}',
    '.' + NS + '-tag.off{background:#f2f2f2;color:#888;}',
    '.' + NS + '-tag.warn{background:#fdf0e1;color:#a65b00;}',
    '.' + NS + '-item.' + NS + '-empty{cursor:not-allowed;opacity:.65;}',
    '.' + NS + '-ft{display:flex;gap:8px;justify-content:flex-end;align-items:center;padding:10px 16px;border-top:1px solid #eee;}',
    '.' + NS + '-ft .' + NS + '-status{flex:1;font-size:12px;color:#777;}',
    '.' + NS + '-ft .' + NS + '-status.err{color:#c62828;}',
    '.' + NS + '-sec{font:inherit;padding:6px 12px;border-radius:4px;border:1px solid #ccc;background:#fff;cursor:pointer;}',
    '.' + NS + '-toast{position:fixed;left:50%;bottom:32px;transform:translateX(-50%);z-index:10001;background:#333;color:#fff;padding:8px 14px;border-radius:4px;font:13px "Source Sans Pro",Arial,sans-serif;box-shadow:0 4px 16px rgba(0,0,0,.25);max-width:calc(100vw - 32px);}',
    '.' + NS + '-link{font:inherit;font-size:12px;border:0;background:none;color:#0a7d3b;cursor:pointer;padding:0;margin-right:auto;}'
  ].join('\n');

  function ensureStyle() {
    if (document.getElementById(NS + '-style')) return;
    var s = document.createElement('style');
    s.id = NS + '-style';
    s.textContent = CSS;
    document.head.appendChild(s);
  }

  function el(tag, attrs, children) {
    var e = document.createElement(tag);
    Object.keys(attrs || {}).forEach(function (k) {
      if (k === 'class') e.className = attrs[k];
      else if (k === 'text') e.textContent = attrs[k];
      else if (k.indexOf('on') === 0) e.addEventListener(k.substring(2), attrs[k]);
      else e.setAttribute(k, attrs[k]);
    });
    (children || []).forEach(function (c) { if (c) e.appendChild(c); });
    return e;
  }

  // ---------------------------------------------------------------------------
  // Icons (inline SVG, stroke uses the label color)
  // ---------------------------------------------------------------------------
  var ICONS = {
    download: '<path d="M12 3v12"/><path d="M7 10l5 5 5-5"/><path d="M5 21h14"/>',
    export: '<path d="M14 3h7v7"/><path d="M21 3l-9 9"/><path d="M19 14v5a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2h5"/>',
    table: '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18"/><path d="M3 15h18"/><path d="M9 4v16"/>',
    spreadsheet: '<path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6"/><path d="M8 13l4 5"/><path d="M12 13l-4 5"/>',
    save: '<path d="M5 3h11l5 5v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/><path d="M7 3v6h8"/><rect x="7" y="13" width="10" height="8"/>',
    file: '<path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6"/><path d="M12 12v6"/><path d="M9 15l3 3 3-3"/>'
  };

  function iconEl(name) {
    var span = el('span', { class: NS + '-icon', 'aria-hidden': 'true' });
    span.innerHTML = '<svg viewBox="0 0 24 24">' + (ICONS[name] || ICONS.download) + '</svg>';
    return span;
  }

  function applyCss(node, css) {
    Object.keys(css).forEach(function (k) { node.style[k] = css[k]; });
  }

  // Relative content URLs (media library, temp content) need the virtual proxy prefix
  function proxyPrefix() {
    var m = window.location.pathname.match(/^(.*?)\/sense\//i);
    return m ? m[1] : '';
  }

  function withPrefix(url) {
    if (!url || /^(https?:|data:|blob:)/i.test(url)) return url;
    var prefix = proxyPrefix();
    var path = url.charAt(0) === '/' ? url : '/' + url;
    if (prefix && path.toLowerCase().indexOf(prefix.toLowerCase() + '/') === 0) prefix = '';
    return prefix + path;
  }

  // ---------------------------------------------------------------------------
  // Table discovery (engine)
  // ---------------------------------------------------------------------------

  function discoverTables(enigmaApp, sheetId, debug) {
    var found = [];
    var diag = [];
    var layouts = {}; // evaluated layouts of non-table objects (show conditions, child lists)
    var seen = {};
    seen[sheetId] = true;

    function titleOf(layout) {
      var t = layout && typeof layout.title === 'string' ? layout.title.trim() : '';
      return t || (layout && layout.qMeta && layout.qMeta.title) || '';
    }

    // ctx: { container, tab } - tab is set for the direct children of a tab container
    function visit(id, ctx) {
      if (seen[id]) return Promise.resolve();
      seen[id] = true;
      return enigmaApp.getObject(id).then(function (model) {
        if (!model) return;
        return model.getLayout().then(function (layout) {
          var type = layout.qInfo && layout.qInfo.qType;
          var kind = tableKind(type);
          if (kind) {
            diag.push({ id: id, type: type, title: titleOf(layout), tab: ctx.tab || null, table: true, kind: kind,
              empty: core.isEmptyHyperCube(layout), qSize: layout.qHyperCube && layout.qHyperCube.qSize || null });
            found.push({
              id: id,
              type: type,
              kind: kind,
              model: model,
              // the engine refuses to export an empty table ("There is no data to export", 13001)
              empty: core.isEmptyHyperCube(layout),
              // tables often have no title; inside a tab container the tab label is the natural name
              title: titleOf(layout) || (ctx.tab && ctx.tab.label) || ((kind === 'pivot' ? 'Pivot ' : 'Table ') + (found.length + 1)),
              container: ctx.container,
              tabRefId: ctx.tab ? ctx.tab.refId : null
            });
            return;
          }
          if (type === SELF_TYPE) return;
          layouts[id] = layout;
          // Container-like object: group the tables below it under this container
          var childCtx = {
            container: {
              id: id,
              type: type,
              title: titleOf(layout) || (ctx.tab && ctx.tab.label) || ''
            },
            tab: null
          };
          return visitChildrenOf(model, childCtx, id, false);
        });
      }).catch(function (err) {
        if (debug) console.warn('[TableExportPlus] could not read object', id, err);
      });
    }

    // childRefId -> child object id, from the container's child list (layout) or the children's properties
    function childRefMap(selfId, childIds, props) {
      var map = {};
      var wanted = 0;
      (Array.isArray(props.objects) ? props.objects : []).forEach(function (e) {
        if (e && typeof e.childRefId === 'string') wanted++;
      });
      if (!wanted) return Promise.resolve(map);
      var mapped = {};
      var items = (layouts[selfId] && layouts[selfId].qChildList && layouts[selfId].qChildList.qItems) || [];
      items.forEach(function (it) {
        var ref = it && it.qData && it.qData.childRefId;
        if (ref && it.qInfo) { map[ref] = it.qInfo.qId; mapped[it.qInfo.qId] = true; }
      });
      var missing = childIds.filter(function (cid) { return !mapped[cid]; });
      if (Object.keys(map).length >= wanted || !missing.length) return Promise.resolve(map);
      return Promise.all(missing.map(function (cid) {
        return enigmaApp.getObject(cid).then(function (m) { return m.getProperties(); }).then(function (p) {
          if (p && typeof p.childRefId === 'string') map[p.childRefId] = cid;
        }, function () { /* ignore unreadable child */ });
      })).then(function () { return map; });
    }

    function visitChildrenOf(model, ctx, selfId, isSheet) {
      return model.getChildInfos().then(function (infos) {
        var childIds = (infos || []).map(function (i) { return i.qId; });
        return model.getProperties().then(function (props) {
          return (isSheet ? Promise.resolve({}) : childRefMap(selfId, childIds, props)).then(function (refToId) {
            // getChildInfos returns creation order; use the order defined in the UI instead
            var ids;
            var orderSource;
            var tabs = isSheet ? null : core.resolveTabEntries(props, layouts[selfId], refToId);
            var tabById = {};
            var hidden = [];
            if (isSheet) {
              ids = core.orderSheetCells(childIds, props);
              orderSource = 'sheet-position';
            } else if (tabs) {
              // tab container: tab order, labels and show conditions come from props.objects
              ids = [];
              tabs.forEach(function (t) {
                tabById[t.id] = t;
                if (t.hidden) hidden.push(t.id); else ids.push(t.id);
              });
              childIds.forEach(function (cid) {
                if (!tabById[cid]) ids.push(cid); // children not listed as a tab keep creation order
              });
              orderSource = 'tabs';
            } else {
              ids = core.orderChildIds(childIds, props, selfId);
              orderSource = core.referencedChildIds(childIds, props, selfId).length ? 'properties' : 'creation';
            }
            if (ctx.container && ctx.container.id === selfId) ctx.container.orderSource = orderSource;
            diag.push({
              id: selfId, type: props.qInfo && props.qInfo.qType, title: props.title || '',
              creationOrder: childIds, usedOrder: ids, hiddenByCondition: hidden, orderSource: orderSource,
              childRefMap: refToId, properties: props, layout: layouts[selfId] || null
            });
            if (debug) {
              console.log('[TableExportPlus] children of', selfId, {
                type: props.qInfo && props.qInfo.qType, creationOrder: childIds, usedOrder: ids,
                hiddenByCondition: hidden, orderSource: orderSource, properties: props
              });
            }
            // visit sequentially so the menu order follows the order on the sheet
            return ids.reduce(function (p, cid) {
              return p.then(function () {
                var t = tabById[cid];
                return visit(cid, { container: ctx.container, tab: t ? { label: t.label, refId: t.refId } : null });
              });
            }, Promise.resolve());
          });
        });
      });
    }

    return enigmaApp.getObject(sheetId).then(function (sheet) {
      return Promise.all([sheet.getLayout(), visitChildrenOf(sheet, { container: null, tab: null }, sheetId, true)])
        .then(function (r) {
          return { sheetTitle: (r[0].qMeta && r[0].qMeta.title) || 'Sheet', tables: found, diag: diag };
        });
    });
  }

  // ---------------------------------------------------------------------------
  // Visibility detection (DOM) -> active tab
  // There is no official API; we look for elements carrying the object id as an attribute value
  // (e.g. tid, data-qid ...) and check whether they are actually visible on screen.
  // Result: id -> true (visible) | false (in the DOM but hidden) | null (not found in the DOM)
  // ---------------------------------------------------------------------------
  function isElementVisible(e) {
    if (!e.getClientRects().length) return false;
    var r = e.getBoundingClientRect();
    if (r.width < 2 || r.height < 2) return false;
    var cs = window.getComputedStyle(e);
    if (cs.visibility === 'hidden' || cs.display === 'none' || Number(cs.opacity) === 0) return false;
    // no ancestor may be hidden or have zero opacity
    for (var p = e.parentElement; p && p !== document.body; p = p.parentElement) {
      var ps = window.getComputedStyle(p);
      if (ps.visibility === 'hidden' || Number(ps.opacity) === 0) return false;
    }
    return true;
  }

  function detectVisibility(ids, ownRoot) {
    var hits = findElementsById(ids, ownRoot);
    var result = {};
    ids.forEach(function (id) {
      if (!hits[id]) { result[id] = null; return; }
      result[id] = hits[id].some(isElementVisible);
    });
    return result;
  }

  // Elements carrying the given object ids as an attribute value (excluding our own element)
  function findElementsById(ids, ownRoot) {
    var want = {};
    ids.forEach(function (id) { want[id] = true; });
    var hits = {};
    var all = document.querySelectorAll('*');
    for (var i = 0; i < all.length; i++) {
      var e = all[i];
      if (ownRoot && ownRoot.contains(e)) continue;
      var attrs = e.attributes;
      var hit = null;
      for (var a = 0; a < attrs.length; a++) {
        if (want[attrs[a].value]) { hit = attrs[a].value; break; }
      }
      // the Qlik client marks rendered objects with the class "qv-object-<id>"
      if (!hit && typeof e.className === 'string' && e.className.indexOf('qv-object-') !== -1) {
        var tokens = e.className.split(/\s+/);
        for (var t = 0; t < tokens.length; t++) {
          if (tokens[t].indexOf('qv-object-') === 0 && want[tokens[t].substring(10)]) { hit = tokens[t].substring(10); break; }
        }
      }
      if (hit) (hits[hit] = hits[hit] || []).push(e);
    }
    return hits;
  }

  // Tab header labels of a container as displayed on screen (in display order)
  function readTabLabels(containerEls) {
    for (var i = 0; i < (containerEls || []).length; i++) {
      var tabs = containerEls[i].querySelectorAll('[role="tab"]');
      if (tabs.length) {
        return Array.prototype.map.call(tabs, function (t) {
          return (t.getAttribute('aria-label') || t.textContent || '').replace(/\s+/g, ' ').trim();
        });
      }
    }
    return [];
  }

  /**
   * Active tab of each tab container, read from the selected tab header
   * (role="tab" aria-selected="true", id="tab-<containerId>-<childRefId>").
   * Tables of tab containers get visible=true on the active tab and false on the others.
   */
  function applyActiveTabs(tables, vis, ownRoot) {
    var cids = {};
    tables.forEach(function (t) { if (t.tabRefId && t.container) cids[t.container.id] = true; });
    var ids = Object.keys(cids);
    if (!ids.length) return vis;
    var els = findElementsById(ids, ownRoot);
    var active = {};
    ids.forEach(function (cid) {
      (els[cid] || []).some(function (root) {
        var sel = root.querySelectorAll('[role="tab"][aria-selected="true"]');
        for (var i = 0; i < sel.length; i++) {
          var ref = core.activeRefFromTabAttrs(cid, { id: sel[i].id, testId: sel[i].getAttribute('data-testid') });
          if (ref) { active[cid] = ref; return true; }
        }
        return false;
      });
    });
    tables.forEach(function (t) {
      if (t.tabRefId && t.container && active[t.container.id]) vis[t.id] = t.tabRefId === active[t.container.id];
    });
    return vis;
  }

  /**
   * Fallback ordering: for containers whose properties carry no child order,
   * reorder their tables by the tab headers shown on screen (matched by title).
   */
  function applyTabOrderFallback(tables, ownRoot) {
    var containers = {};
    tables.forEach(function (t) {
      if (t.container && t.container.orderSource === 'creation') containers[t.container.id] = t.container;
    });
    var ids = Object.keys(containers);
    if (!ids.length) return tables;
    var els = findElementsById(ids, ownRoot);
    var out = tables.slice();
    ids.forEach(function (cid) {
      var labels = readTabLabels(els[cid]);
      containers[cid].tabLabels = labels;
      if (!labels.length) return;
      // tables of this container form a contiguous run (depth-first discovery)
      var start = -1;
      var end = -1;
      out.forEach(function (t, i) {
        if (t.container && t.container.id === cid) { if (start === -1) start = i; end = i; }
      });
      if (start === -1) return;
      var group = out.slice(start, end + 1).filter(function (t) { return t.container.id === cid; });
      if (group.length !== end - start + 1) return; // not contiguous (nested containers); leave as is
      var r = core.orderByTabLabels(group, labels, function (t) { return t.title; });
      if (r.matched) {
        Array.prototype.splice.apply(out, [start, group.length].concat(r.items));
        containers[cid].orderSource = 'screen-tabs';
      }
    });
    return out;
  }

  function buildDiagnostics(ctx, res, vis) {
    var containerIds = {};
    res.tables.forEach(function (t) { if (t.container) containerIds[t.container.id] = true; });
    var els = findElementsById(Object.keys(containerIds), ctx.ownRoot);
    var dom = {};
    Object.keys(containerIds).forEach(function (cid) {
      var list = els[cid] || [];
      dom[cid] = {
        elementsFound: list.length,
        tabLabels: readTabLabels(list),
        html: list.length ? list[0].outerHTML.substring(0, 30000) : null
      };
    });
    return {
      tool: 'Table Export Plus diagnostics',
      version: VERSION,
      createdAt: new Date().toISOString(),
      userAgent: navigator.userAgent,
      sheetId: ctx.sheetId,
      sheetTitle: res.sheetTitle,
      menuOrder: res.tables.map(function (t) {
        return {
          id: t.id, type: t.type, title: t.title, visible: vis ? vis[t.id] : null,
          container: t.container ? { id: t.container.id, type: t.container.type, title: t.container.title, orderSource: t.container.orderSource } : null
        };
      }),
      objects: res.diag,
      dom: dom
    };
  }

  function downloadJson(obj, fileName) {
    var blob = new Blob([JSON.stringify(obj, null, 2)], { type: 'application/json' });
    var url = URL.createObjectURL(blob);
    var a = el('a', { href: url, download: fileName });
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 1000);
  }

  // ---------------------------------------------------------------------------
  // Export
  // ---------------------------------------------------------------------------
  function resolveDownloadUrl(qUrl) {
    if (/^https?:\/\//i.test(qUrl)) return qUrl;
    // virtual proxy prefix: /<prefix>/sense/app/... -> /<prefix>
    return window.location.origin + withPrefix(qUrl);
  }

  function exportOne(table) {
    return table.model.getLayout().then(function (layout) {
      if (core.isEmptyHyperCube(layout)) return { skipped: true, title: table.title };
      return table.model.exportData('OOXML', '/qHyperCubeDef').then(function (res) {
        var qUrl = typeof res === 'string' ? res : (res.qUrl || (res.result && res.result.qUrl));
        if (!qUrl) throw new Error('Could not get the export URL');
        return fetch(resolveDownloadUrl(qUrl), { credentials: 'include' });
      }).then(function (resp) {
        if (!resp.ok) throw new Error('Could not download the export file (HTTP ' + resp.status + ')');
        return resp.arrayBuffer();
      }).then(function (buf) {
        var wb = new ExcelJS.Workbook();
        return wb.xlsx.load(buf).then(function () {
          var ws = wb.worksheets[0];
          // Pivot tables show their own totals inside the pivot, so the native export is used as is.
          var isPivot = table.kind === 'pivot';
          var info = isPivot ? { added: false, position: null, row: null } : core.applyTotals(ws, layout);
          return { workbook: wb, worksheet: ws, totals: info, title: table.title, pivot: isPivot };
        });
      }, function (err) {
        // safety net: the layout looked fine but the engine reports that there is no data
        if (core.isNoDataError(err)) return { skipped: true, title: table.title };
        throw err;
      });
    });
  }

  function buildWorkbook(results) {
    var used = {};
    var base = results[0].workbook;
    // the first table's workbook is the base; remove any other sheets from the native export
    base.worksheets.slice(1).forEach(function (ws) { base.removeWorksheet(ws.id); });
    results[0].worksheet.name = core.sanitizeSheetName(results[0].title, used);
    for (var i = 1; i < results.length; i++) {
      var dst = base.addWorksheet(core.sanitizeSheetName(results[i].title, used));
      core.copyWorksheet(results[i].worksheet, dst);
    }
    return base;
  }

  function download(buffer, fileName) {
    var blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    if (window.navigator && window.navigator.msSaveOrOpenBlob) {
      window.navigator.msSaveOrOpenBlob(blob, fileName);
      return;
    }
    var url = URL.createObjectURL(blob);
    var a = el('a', { href: url, download: fileName });
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 1000);
  }

  function runExport(selected, sheetTitle, settings) {
    // export tables one by one so the engine and the browser are not overloaded
    var results = [];
    var skipped = []; // tables without data: the engine cannot export them
    return selected.reduce(function (p, t) {
      return p.then(function () {
        return exportOne(t).then(function (r) { (r.skipped ? skipped : results).push(r); });
      });
    }, Promise.resolve()).then(function () {
      if (!results.length) {
        // nothing to write: do not download an empty file
        return { fileName: null, results: results, skipped: skipped };
      }
      var wb = buildWorkbook(results);
      var fileName = core.buildFileName({
        prefix: settings.filePrefix,
        sheetName: sheetTitle,
        tableName: results.length === 1 ? results[0].title : '',
        ascii: settings.asciiFileName
      });
      return wb.xlsx.writeBuffer().then(function (buf) {
        download(buf, fileName);
        return { fileName: fileName, results: results, skipped: skipped };
      });
    });
  }

  // ---------------------------------------------------------------------------
  // Menu
  // ---------------------------------------------------------------------------
  function openMenu(ctx) {
    ensureStyle();
    var settings = ctx.settings;
    var status = el('span', { class: NS + '-status', text: 'Looking for tables…' });
    var list = el('div', { class: NS + '-list' });
    var exportBtn = el('button', { class: NS + '-btn', type: 'button', disabled: 'disabled', text: 'Export to Excel' });
    var selectAll = el('button', { class: NS + '-link', type: 'button', text: 'Select all' });
    var sub = el('div', { class: NS + '-sub', text: '' });
    var dlg = el('div', { class: NS + '-dlg', role: 'dialog', 'aria-modal': 'true' }, [
      el('div', { class: NS + '-hd' }, [document.createTextNode('Export to Excel (with totals row)'), sub]),
      list,
      el('div', { class: NS + '-ft' }, [
        selectAll, status,
        el('button', { class: NS + '-sec', type: 'button', text: 'Cancel', onclick: close }),
        exportBtn
      ])
    ]);
    var backdrop = el('div', { class: NS + '-backdrop' }, [dlg]);
    backdrop.addEventListener('mousedown', function (e) { if (e.target === backdrop) close(); });
    function onKey(e) { if (e.key === 'Escape') close(); }
    document.addEventListener('keydown', onKey);
    document.body.appendChild(backdrop);

    function close() {
      document.removeEventListener('keydown', onKey);
      backdrop.remove();
    }

    function setStatus(text, isErr) {
      status.textContent = text;
      status.className = NS + '-status' + (isErr ? ' err' : '');
    }

    var checks = [];
    function refreshButton() {
      var n = checks.filter(function (c) { return c.box.checked; }).length;
      exportBtn.disabled = n === 0;
      exportBtn.textContent = n > 1 ? 'Export to Excel (' + n + ' tables)' : 'Export to Excel';
    }

    discoverTables(ctx.enigmaApp, ctx.sheetId, settings.debug).then(function (res) {
      sub.textContent = 'Sheet: ' + res.sheetTitle;
      res.tables = applyTabOrderFallback(res.tables, ctx.ownRoot);
      var tables = res.tables;
      if (settings.debug) {
        var diagBtn = el('button', { class: NS + '-link', type: 'button', text: 'Download diagnostics' });
        diagBtn.addEventListener('click', function () {
          var vis = applyActiveTabs(tables, detectVisibility(tables.map(function (t) { return t.id; }), ctx.ownRoot), ctx.ownRoot);
          downloadJson(buildDiagnostics(ctx, res, vis), 'table-export-plus-diagnostics.json');
        });
        selectAll.parentNode.insertBefore(diagBtn, selectAll.nextSibling);
      }
      if (!tables.length) {
        setStatus('No tables found on this sheet.', true);
        return;
      }
      var vis = applyActiveTabs(tables, detectVisibility(tables.map(function (t) { return t.id; }), ctx.ownRoot), ctx.ownRoot);
      if (settings.debug) {
        console.log('[TableExportPlus] tables', tables.map(function (t) {
          return { id: t.id, type: t.type, title: t.title, container: t.container && t.container.id, visible: vis[t.id] };
        }));
      }

      var lastGroup;
      tables.forEach(function (t) {
        var v = vis[t.id];
        // Preselect visible tables. A top-level object not found in the DOM is still preselected (it is on the sheet anyway).
        var preselect = !t.empty && (v === true || (v === null && !t.container));
        var groupKey = t.container ? t.container.id : '__sheet';
        if (groupKey !== lastGroup) {
          list.appendChild(el('div', {
            class: NS + '-grp',
            text: t.container ? (t.container.title || (/tabbed/i.test(t.container.type || '') ? 'Tab container' : 'Container')) : 'Sheet'
          }));
          lastGroup = groupKey;
        }
        var box = el('input', { type: 'checkbox' });
        box.checked = preselect;
        // an empty table cannot be exported (the engine answers "no data to export"), so it cannot be ticked
        if (t.empty) box.disabled = true;
        box.addEventListener('change', refreshButton);
        var tagText = !t.container ? 'on sheet' : (v === true ? 'active tab' : 'other tab');
        var row = el('label', { class: NS + '-item', title: t.title + ' (' + t.id + ')' }, [
          box,
          el('span', { class: NS + '-name', text: t.title }),
          el('span', { class: NS + '-tag' + (v === true || !t.container ? '' : ' off'), text: tagText }),
          t.kind === 'pivot' ? el('span', { class: NS + '-tag off', text: 'pivot' }) : null,
          t.empty ? el('span', { class: NS + '-tag warn', text: 'no data' }) : null
        ]);
        if (t.empty) row.className += ' ' + NS + '-empty';
        list.appendChild(row);
        checks.push({ box: box, table: t });
      });
      var emptyCount = tables.filter(function (t) { return t.empty; }).length;
      setStatus(tables.length + ' table(s) found' + (emptyCount ? ', ' + emptyCount + ' without data (cannot be exported)' : ''));
      refreshButton();
    }).catch(function (err) {
      console.error('[TableExportPlus]', err);
      setStatus('Could not read tables: ' + (err && err.message || err), true);
    });

    selectAll.addEventListener('click', function () {
      var usable = checks.filter(function (c) { return !c.box.disabled; });
      var allOn = usable.every(function (c) { return c.box.checked; });
      usable.forEach(function (c) { c.box.checked = !allOn; });
      selectAll.textContent = allOn ? 'Select all' : 'Clear selection';
      refreshButton();
    });

    exportBtn.addEventListener('click', function () {
      var selected = checks.filter(function (c) { return c.box.checked; }).map(function (c) { return c.table; });
      if (!selected.length) return;
      exportBtn.disabled = true;
      setStatus('Preparing… (' + selected.length + ' table(s))');
      runExport(selected, sub.textContent.replace(/^Sheet: /, ''), settings).then(function (r) {
        var noData = r.skipped.map(function (x) { return x.title; });
        if (!r.results.length) {
          setStatus('Nothing was exported: there is no data in ' + noData.join(', ') + '.', true);
          exportBtn.disabled = false;
          return;
        }
        var noTotals = r.results.filter(function (x) { return !x.pivot && !x.totals.added; }).map(function (x) { return x.title; });
        var notes = [];
        if (noData.length) notes.push('Skipped, no data: ' + noData.join(', '));
        if (noTotals.length) notes.push('Tables with totals turned off were exported without totals: ' + noTotals.join(', '));
        if (notes.length) {
          setStatus('Downloaded. ' + notes.join('. '));
          exportBtn.disabled = false;
        } else {
          close();
        }
      }).catch(function (err) {
        console.error('[TableExportPlus]', err);
        setStatus('Error: ' + (err && err.message || err), true);
        exportBtn.disabled = false;
      });
    });
  }

  // ---------------------------------------------------------------------------
  // Extension definition
  // ---------------------------------------------------------------------------
  // ---------------------------------------------------------------------------
  // Copy / paste style
  // The copied style is kept in the browser (localStorage), so it can be pasted into a button
  // on another sheet or in another app on the same Qlik server.
  // ---------------------------------------------------------------------------
  var STYLE_STORAGE_KEY = 'tableExportPlus.copiedStyle';
  var apis = {}; // object id -> backendApi, registered on paint

  function storageGet() {
    try { return window.localStorage.getItem(STYLE_STORAGE_KEY); } catch (e) { return null; }
  }

  function storageSet(value) {
    try { window.localStorage.setItem(STYLE_STORAGE_KEY, value); return true; } catch (e) { return false; }
  }

  function toast(message) {
    ensureStyle();
    var t = el('div', { class: NS + '-toast', role: 'status', text: message });
    document.body.appendChild(t);
    setTimeout(function () { t.remove(); }, 2500);
  }

  // Writes style/icon to the object through the engine; falls back to the panel data object
  function writeStyle(data, styleProps) {
    var id = data && data.qInfo && data.qInfo.qId;
    var api = id && apis[id];
    data.style = JSON.parse(JSON.stringify(styleProps.style));
    data.icon = JSON.parse(JSON.stringify(styleProps.icon));
    if (!api) return Promise.resolve();
    return api.getProperties().then(function (props) {
      return api.setProperties(core.applyStyle(props, styleProps));
    });
  }

  function copyStyleAction(data) {
    var ok = storageSet(JSON.stringify(core.extractStyle(data)));
    toast(ok ? 'Style copied' : 'Could not copy the style (browser storage is blocked)');
  }

  function pasteStyleAction(data) {
    var copied = core.parseCopiedStyle(storageGet());
    if (!copied) { toast('No copied style. Use "Copy style" on another Export button first.'); return; }
    writeStyle(data, copied).then(function () { toast('Style pasted'); }, function (err) {
      console.error('[TableExportPlus]', err);
      toast('Could not paste the style');
    });
  }

  function resetStyleAction(data) {
    writeStyle(data, core.defaultStyleProps()).then(function () { toast('Style reset to default'); }, function (err) {
      console.error('[TableExportPlus]', err);
      toast('Could not reset the style');
    });
  }

  // Edit mode: navigation API first, extension interaction state (2 = edit) as fallback
  function isEditMode(ext) {
    try {
      if (qlik.navigation && typeof qlik.navigation.getMode === 'function') {
        return qlik.navigation.getMode() === qlik.navigation.EDIT || qlik.navigation.getMode() === 'edit';
      }
    } catch (e) { /* fall through */ }
    var opts = ext && ext.$scope && ext.$scope.options;
    return !!(opts && opts.interactionState === 2);
  }

  // ---------------------------------------------------------------------------
  // Property panel
  // ---------------------------------------------------------------------------
  var D = core.STYLE_DEFAULTS;

  function colorPicker(ref, label, defColor, show) {
    return {
      ref: ref, label: label, component: 'color-picker', type: 'object', dualOutput: true,
      defaultValue: { index: -1, color: defColor }, show: show
    };
  }

  function colorExpr(ref, show) {
    return {
      ref: ref, label: 'Color expression (optional, overrides the picker)', type: 'string',
      expression: 'optional', defaultValue: '', show: show
    };
  }

  function styleOf(data) { return (data && data.style) || {}; }
  function iconOf(data) { return (data && data.icon) || {}; }

  var definition = {
    type: 'items',
    component: 'accordion',
    items: {
      settings: {
        uses: 'settings',
        items: {
          buttonSettings: {
            label: 'Button',
            type: 'items',
            items: {
              buttonLabel: { ref: 'buttonLabel', label: 'Label (leave empty for an icon-only button)', type: 'string', expression: 'optional' },
              size: {
                ref: 'style.size', label: 'Size', type: 'string', component: 'buttongroup', defaultValue: D.size,
                options: [{ value: 'fit', label: 'Fit to label' }, { value: 'fill', label: 'Fill object' }]
              }
            }
          },
          labelStyle: {
            label: 'Label style',
            type: 'items',
            items: {
              fontSize: { ref: 'style.fontSize', label: 'Font size (px)', type: 'number', component: 'slider', min: 8, max: 48, step: 1, defaultValue: D.fontSize },
              fontColor: colorPicker('style.fontColor', 'Font color', D.fontColor),
              fontColorExpr: colorExpr('style.fontColorExpr'),
              bold: { ref: 'style.bold', label: 'Bold', type: 'boolean', component: 'switch', options: [{ value: true, label: 'On' }, { value: false, label: 'Off' }], defaultValue: D.bold },
              italic: { ref: 'style.italic', label: 'Italic', type: 'boolean', component: 'switch', options: [{ value: true, label: 'On' }, { value: false, label: 'Off' }], defaultValue: D.italic },
              underline: { ref: 'style.underline', label: 'Underline', type: 'boolean', component: 'switch', options: [{ value: true, label: 'On' }, { value: false, label: 'Off' }], defaultValue: D.underline },
              align: {
                ref: 'style.align', label: 'Alignment', type: 'string', component: 'buttongroup', defaultValue: D.align,
                options: [{ value: 'left', label: 'Left' }, { value: 'center', label: 'Center' }, { value: 'right', label: 'Right' }]
              }
            }
          },
          background: {
            label: 'Background',
            type: 'items',
            items: {
              bgColor: colorPicker('style.bgColor', 'Background color', D.bgColor),
              bgColorExpr: colorExpr('style.bgColorExpr'),
              bgImageEnabled: { ref: 'style.bgImageEnabled', label: 'Background image', type: 'boolean', component: 'switch', options: [{ value: true, label: 'On' }, { value: false, label: 'Off' }], defaultValue: D.bgImageEnabled },
              bgImage: {
                ref: 'style.bgImage.qStaticContentUrlDef.qUrl', layoutRef: 'style.bgImage.qStaticContentUrl.qUrl',
                label: 'Image', type: 'string', component: 'media',
                show: function (data) { return !!styleOf(data).bgImageEnabled; }
              },
              bgImageSize: {
                ref: 'style.bgImageSize', label: 'Image size', type: 'string', component: 'dropdown', defaultValue: D.bgImageSize,
                options: [{ value: 'cover', label: 'Fill' }, { value: 'contain', label: 'Fit' }, { value: 'stretch', label: 'Stretch' }, { value: 'auto', label: 'Original size' }],
                show: function (data) { return !!styleOf(data).bgImageEnabled; }
              },
              bgImagePosition: {
                ref: 'style.bgImagePosition', label: 'Image position', type: 'string', component: 'dropdown', defaultValue: D.bgImagePosition,
                options: [
                  { value: 'left top', label: 'Top left' }, { value: 'center top', label: 'Top center' }, { value: 'right top', label: 'Top right' },
                  { value: 'left center', label: 'Center left' }, { value: 'center center', label: 'Center' }, { value: 'right center', label: 'Center right' },
                  { value: 'left bottom', label: 'Bottom left' }, { value: 'center bottom', label: 'Bottom center' }, { value: 'right bottom', label: 'Bottom right' }
                ],
                show: function (data) { return !!styleOf(data).bgImageEnabled; }
              }
            }
          },
          border: {
            label: 'Border',
            type: 'items',
            items: {
              borderShow: { ref: 'style.borderShow', label: 'Border', type: 'boolean', component: 'switch', options: [{ value: true, label: 'On' }, { value: false, label: 'Off' }], defaultValue: D.borderShow },
              borderWidth: {
                ref: 'style.borderWidth', label: 'Border width (px)', type: 'number', component: 'slider', min: 0, max: 10, step: 1, defaultValue: D.borderWidth,
                show: function (data) { return styleOf(data).borderShow !== false; }
              },
              borderColor: colorPicker('style.borderColor', 'Border color', D.borderColor, function (data) { return styleOf(data).borderShow !== false; }),
              borderColorExpr: colorExpr('style.borderColorExpr', function (data) { return styleOf(data).borderShow !== false; }),
              borderRadius: { ref: 'style.borderRadius', label: 'Corner radius (px)', type: 'number', component: 'slider', min: 0, max: 50, step: 1, defaultValue: D.borderRadius }
            }
          },
          icon: {
            label: 'Icon',
            type: 'items',
            items: {
              iconShow: { ref: 'icon.show', label: 'Show icon', type: 'boolean', component: 'switch', options: [{ value: true, label: 'On' }, { value: false, label: 'Off' }], defaultValue: core.ICON_DEFAULTS.show },
              iconName: {
                ref: 'icon.name', label: 'Icon', type: 'string', component: 'dropdown', defaultValue: core.ICON_DEFAULTS.name,
                options: [
                  { value: 'download', label: 'Download' }, { value: 'file', label: 'File download' }, { value: 'spreadsheet', label: 'Spreadsheet' },
                  { value: 'table', label: 'Table' }, { value: 'export', label: 'Export' }, { value: 'save', label: 'Save' }
                ],
                show: function (data) { return iconOf(data).show !== false; }
              },
              iconPosition: {
                ref: 'icon.position', label: 'Icon position', type: 'string', component: 'buttongroup', defaultValue: core.ICON_DEFAULTS.position,
                options: [{ value: 'left', label: 'Left' }, { value: 'right', label: 'Right' }],
                show: function (data) { return iconOf(data).show !== false; }
              }
            }
          },
          styleTools: {
            label: 'Copy / paste style',
            type: 'items',
            items: {
              copyStyle: { component: 'button', label: 'Copy style', action: copyStyleAction },
              pasteStyle: { component: 'button', label: 'Paste style', action: pasteStyleAction },
              resetStyle: { component: 'button', label: 'Reset style to default', action: resetStyleAction },
              styleToolsInfo: {
                component: 'text',
                label: 'Copies the look of the button (label style, background, border, icon). Label text and export settings are not copied.'
              }
            }
          },
          exportSettings: {
            label: 'Export',
            type: 'items',
            items: {
              filePrefix: { ref: 'filePrefix', label: 'File name prefix (optional)', type: 'string', expression: 'optional', defaultValue: '' },
              asciiFileName: { ref: 'asciiFileName', label: 'Replace accented characters in file name (é→e, ë→e…)', type: 'boolean', defaultValue: false },
              debug: { ref: 'debug', label: 'Debug (console log)', type: 'boolean', defaultValue: false }
            }
          }
        }
      }
    }
  };

  // ---------------------------------------------------------------------------
  // Extension definition
  // ---------------------------------------------------------------------------
  return {
    initialProperties: {
      buttonLabel: 'Export to Excel',
      filePrefix: '',
      asciiFileName: false,
      debug: false,
      style: core.defaultStyleProps().style,
      icon: core.defaultStyleProps().icon
    },
    definition: definition,
    support: { snapshot: false, export: false, exportData: false },

    paint: function ($element, layout) {
      ensureStyle();
      var self = this;
      var root = $element[0];
      root.innerHTML = '';
      if (self.backendApi && layout.qInfo && layout.qInfo.qId) apis[layout.qInfo.qId] = self.backendApi;
      var st = core.resolveButtonStyle(layout, withPrefix);
      // An empty label is intentional (e.g. icon-only button): no fallback text
      var labelText = typeof layout.buttonLabel === 'string' ? layout.buttonLabel.trim() : '';
      var children = labelText ? [el('span', { class: NS + '-label', text: labelText })] : [];
      if (st.icon.show) {
        if (st.icon.position === 'right') children.push(iconEl(st.icon.name));
        else children.unshift(iconEl(st.icon.name));
      }
      var btn = el('button', {
        class: NS + '-main', type: 'button',
        title: 'Export tables to Excel with the totals row', 'aria-label': labelText || 'Export to Excel'
      }, [el('span', { class: NS + '-content' }, children)]);
      applyCss(btn, st.button);
      if (isEditMode(self)) btn.style.cursor = 'default';
      btn.addEventListener('click', function (e) {
        // In edit mode the click belongs to Qlik (selecting/moving the object), not to the export
        if (isEditMode(self)) return;
        e.stopPropagation();
        var nav = qlik.navigation.getCurrentSheetId();
        var sheetId = nav && (nav.sheetId || nav);
        var app = qlik.currApp(self);
        openMenu({
          enigmaApp: app.model.enigmaModel,
          sheetId: sheetId,
          ownRoot: root,
          settings: { filePrefix: layout.filePrefix, asciiFileName: !!layout.asciiFileName, debug: !!layout.debug }
        });
      });
      var wrap = el('div', { class: NS + '-wrap' }, [btn]);
      applyCss(wrap, st.wrap);
      root.appendChild(wrap);
      return qlik.Promise.resolve();
    }
  };
});
