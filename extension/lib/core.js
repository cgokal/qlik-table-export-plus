/*
 * Table Export Plus - core
 * Copyright (c) 2026 Caner Gökal. MIT License, see LICENSE.
 * Qlik-independent logic: computing the totals row, appending it to a worksheet,
 * copying worksheets and sanitizing names. Works with both RequireJS (Qlik) and Node (tests).
 */
(function (root, factory) {
  if (typeof define === 'function' && define.amd) {
    define([], factory);
  } else if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.TableExportCore = factory();
  }
})(this, function () {
  'use strict';

  var DEFAULT_TOTALS_LABEL = 'Totals';

  /**
   * Derives where the table displays its totals row from the layout.
   * sn-table / straight table: totals.show=true means "Auto" (top). show=false means position decides.
   * The legacy table uses the same structure.
   * @returns {'top'|'bottom'|null}
   */
  function resolveTotalsPosition(layout) {
    var totals = layout && layout.totals;
    if (!totals) {
      // No totals setting, but the engine returns a grand total: top (Qlik default)
      var gtr = layout && layout.qHyperCube && layout.qHyperCube.qGrandTotalRow;
      return gtr && gtr.length ? 'top' : null;
    }
    if (totals.show !== false) return 'top';
    if (totals.position === 'top' || totals.position === 'bottom') return totals.position;
    return null; // 'noTotals'
  }

  function resolveTotalsLabel(layout) {
    var t = layout && layout.totals;
    var label = t && typeof t.label === 'string' ? t.label : '';
    return label.trim() ? label : DEFAULT_TOTALS_LABEL;
  }

  /**
   * Describes the hypercube columns in their displayed order.
   * @returns {Array<{kind:'dim'|'measure', title:string, measureIndex:number}>}
   */
  function buildColumnDescriptors(layout) {
    var hc = (layout && layout.qHyperCube) || {};
    var dims = hc.qDimensionInfo || [];
    var meas = hc.qMeasureInfo || [];
    var all = [];
    dims.forEach(function (d) {
      all.push({ kind: 'dim', title: d.qFallbackTitle || '', measureIndex: -1 });
    });
    meas.forEach(function (m, i) {
      all.push({ kind: 'measure', title: m.qFallbackTitle || '', measureIndex: i });
    });
    var order = hc.qColumnOrder;
    if (Array.isArray(order) && order.length === all.length && isPermutation(order, all.length)) {
      return order.map(function (idx) { return all[idx]; });
    }
    return all;
  }

  function isPermutation(arr, n) {
    var seen = {};
    for (var i = 0; i < arr.length; i++) {
      var v = arr[i];
      if (typeof v !== 'number' || v < 0 || v >= n || seen[v]) return false;
      seen[v] = true;
    }
    return true;
  }

  function norm(s) {
    return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase();
  }

  function totalCellValue(entry) {
    if (!entry) return null;
    var n = Number(entry.qNum);
    if (entry.qNum !== undefined && entry.qNum !== 'NaN' && isFinite(n)) {
      return n;
    }
    var t = entry.qText;
    if (t === undefined || t === null || t === '-') return null;
    return t;
  }

  /**
   * Computes the total value for every column of the Excel header row.
   * Columns are matched by header title first (robust against hidden columns / reordering),
   * and fall back to the column at the same position when no title matches.
   * @param {Object} layout - Qlik object layout
   * @param {string[]} headers - header texts in the Excel sheet (left to right)
   * @returns {{values: Array, kinds: Array<string|null>}}
   */
  function buildTotalRow(layout, headers) {
    var descriptors = buildColumnDescriptors(layout);
    var gtr = (layout.qHyperCube && layout.qHyperCube.qGrandTotalRow) || [];
    var used = new Array(descriptors.length);
    var matched = new Array(headers.length);

    // 1) match by title
    headers.forEach(function (h, col) {
      var key = norm(h);
      if (!key) return;
      for (var i = 0; i < descriptors.length; i++) {
        if (!used[i] && norm(descriptors[i].title) === key) {
          used[i] = true;
          matched[col] = descriptors[i];
          return;
        }
      }
    });
    // 2) positional fallback for unmatched columns
    headers.forEach(function (h, col) {
      if (matched[col]) return;
      if (col < descriptors.length && !used[col]) {
        used[col] = true;
        matched[col] = descriptors[col];
      }
    });

    var label = resolveTotalsLabel(layout);
    var labelPlaced = false;
    var values = [];
    var kinds = [];
    matched.forEach(function (d, col) {
      if (!d) { values[col] = null; kinds[col] = null; return; }
      kinds[col] = d.kind;
      if (d.kind === 'measure') {
        values[col] = totalCellValue(gtr[d.measureIndex]);
      } else if (!labelPlaced) {
        values[col] = label;
        labelPlaced = true;
      } else {
        values[col] = null;
      }
    });
    // With no dimensions (measures only) no label is placed; Qlik does not show one either
    return { values: values, kinds: kinds };
  }

  function findHeaderRow(ws) {
    var max = Math.min(ws.rowCount || 0, 20);
    for (var r = 1; r <= max; r++) {
      var row = ws.getRow(r);
      if (row && row.actualCellCount > 0) return r;
    }
    return 1;
  }

  function cellText(cell) {
    var v = cell.value;
    if (v === null || v === undefined) return '';
    if (typeof v === 'object') {
      if (v.richText) return v.richText.map(function (p) { return p.text; }).join('');
      if (v.text !== undefined) return String(v.text);
      if (v.result !== undefined) return String(v.result);
    }
    return String(v);
  }

  function headerCount(ws, headerRowNo) {
    var row = ws.getRow(headerRowNo);
    var last = 0;
    row.eachCell({ includeEmpty: false }, function (cell, colNumber) {
      if (colNumber > last) last = colNumber;
    });
    return Math.max(last, ws.columnCount || 0);
  }

  /**
   * Appends the totals row to a worksheet produced by the native Qlik export.
   * @param {Object} ws - ExcelJS Worksheet
   * @param {Object} layout - Qlik object layout
   * @param {Object} [opts] - { position: 'top'|'bottom' } (taken from the layout when omitted)
   * @returns {{added: boolean, position: string|null, row: number|null}}
   */
  function applyTotals(ws, layout, opts) {
    opts = opts || {};
    var position = opts.position || resolveTotalsPosition(layout);
    var gtr = layout && layout.qHyperCube && layout.qHyperCube.qGrandTotalRow;
    if (!position || !gtr || !gtr.length) {
      return { added: false, position: null, row: null };
    }

    var headerRowNo = findHeaderRow(ws);
    var n = headerCount(ws, headerRowNo);
    var headers = [];
    for (var c = 1; c <= n; c++) headers.push(cellText(ws.getRow(headerRowNo).getCell(c)));

    var totals = buildTotalRow(layout, headers);
    var lastDataRowNo = ws.rowCount;
    var hasData = lastDataRowNo > headerRowNo;

    var targetRowNo;
    var formatSourceRowNo;
    if (position === 'top') {
      targetRowNo = headerRowNo + 1;
      ws.spliceRows(targetRowNo, 0, []);
      formatSourceRowNo = hasData ? targetRowNo + 1 : null;
    } else {
      targetRowNo = lastDataRowNo + 1;
      formatSourceRowNo = hasData ? lastDataRowNo : null;
    }

    var row = ws.getRow(targetRowNo);
    var src = formatSourceRowNo ? ws.getRow(formatSourceRowNo) : null;
    for (var col = 1; col <= n; col++) {
      var v = totals.values[col - 1];
      var cell = row.getCell(col);
      cell.value = v === undefined ? null : v;
      var fmt = src ? src.getCell(col).numFmt : null;
      if (fmt && typeof v === 'number') cell.numFmt = fmt;
      if (src && src.getCell(col).alignment) cell.alignment = src.getCell(col).alignment;
      cell.font = Object.assign({}, (src && src.getCell(col).font) || {}, { bold: true });
      cell.border = position === 'top'
        ? { bottom: { style: 'thin' } }
        : { top: { style: 'thin' } };
    }
    row.commit && row.commit();
    return { added: true, position: position, row: targetRowNo };
  }

  function cloneStyle(style) {
    return style ? JSON.parse(JSON.stringify(style)) : {};
  }

  /**
   * Copies a worksheet into an empty worksheet of another workbook (values + styles + widths).
   */
  function copyWorksheet(src, dst) {
    (src.columns || []).forEach(function (col, i) {
      if (col && col.width) dst.getColumn(i + 1).width = col.width;
    });
    src.eachRow({ includeEmpty: true }, function (row, rowNumber) {
      var dRow = dst.getRow(rowNumber);
      if (row.height) dRow.height = row.height;
      row.eachCell({ includeEmpty: false }, function (cell, colNumber) {
        var dCell = dRow.getCell(colNumber);
        dCell.value = cell.value;
        dCell.style = cloneStyle(cell.style);
      });
      dRow.commit && dRow.commit();
    });
    // merged cells (multi-level pivot headers); after the values, so merged cells keep their master value
    var merges = (src.model && src.model.merges) || [];
    merges.forEach(function (range) { dst.mergeCells(range); });
    if (src.views && src.views.length) dst.views = JSON.parse(JSON.stringify(src.views));
    return dst;
  }

  /**
   * Classifies a Qlik object type: 'table' (straight table, new or legacy), 'pivot' (pivot table,
   * new or legacy) or null (anything else, including this extension itself).
   */
  function classifyObjectType(type) {
    if (!type) return null;
    var t = String(type).toLowerCase();
    if (t === 'table-export-plus' || t.indexOf('table') === -1) return null;
    return t.indexOf('pivot') !== -1 ? 'pivot' : 'table';
  }

  /**
   * True when the layout of a table or pivot table has a hypercube that is known to be empty
   * (no rows or no columns), e.g. because of the current selections. The engine refuses to export
   * such an object ("There is no data to export", error 13001). Unknown size means "not empty".
   */
  function isEmptyHyperCube(layout) {
    var size = layout && layout.qHyperCube && layout.qHyperCube.qSize;
    if (!size) return false;
    return size.qcy === 0 || size.qcx === 0;
  }

  /**
   * True when an error from exportData is the engine's "no data to export" error (code 13001).
   */
  function isNoDataError(err) {
    if (!err) return false;
    var code = err.code !== undefined ? err.code : (err.error && err.error.code);
    return Number(code) === 13001;
  }

  /**
   * Excel sheet name rules: max 31 characters, \ / ? * [ ] : not allowed, must be unique.
   */
  function sanitizeSheetName(name, used) {
    var base = String(name || 'Sheet').replace(/[\\\/\?\*\[\]:]/g, ' ').replace(/\s+/g, ' ').trim();
    base = base.replace(/^'+|'+$/g, '') || 'Sheet';
    base = base.substring(0, 31);
    used = used || {};
    var candidate = base;
    var i = 2;
    while (used[candidate.toLowerCase()]) {
      var suffix = ' (' + i + ')';
      candidate = base.substring(0, 31 - suffix.length) + suffix;
      i++;
    }
    used[candidate.toLowerCase()] = true;
    return candidate;
  }

  function sanitizeFilePart(s) {
    return String(s || '').replace(/[\\\/:\*\?"<>\|]/g, ' ').replace(/\s+/g, ' ').trim();
  }

  // Letters that Unicode NFD decomposition does not reduce to plain ASCII
  var TRANSLIT_MAP = { 'ß': 'ss', 'æ': 'ae', 'Æ': 'AE', 'ø': 'o', 'Ø': 'O', 'ł': 'l', 'Ł': 'L', 'đ': 'd', 'Đ': 'D' };

  /** Reduces accented characters to ASCII; any remaining non-ASCII character becomes '_'. */
  function toAscii(s) {
    var out = String(s || '').replace(/[ßæÆøØłŁđĐ]/g, function (ch) { return TRANSLIT_MAP[ch]; });
    if (out.normalize) out = out.normalize('NFD').replace(/[̀-ͯ]/g, '');
    return out.replace(/[^\x20-\x7E]/g, '_');
  }

  // ---------------------------------------------------------------------------
  // Child ordering
  // ---------------------------------------------------------------------------

  // Property keys that may hold child object references in containers which do not use qChildList
  var REF_KEY = /^(refId|childRefId|objectId|childId|cId)$/i;
  // Subtrees that never describe child order (and may contain the object's own id)
  var SKIP_KEYS = { qInfo: true, qHyperCubeDef: true, qHyperCube: true, qListObjectDef: true, qChildListDef: true, qMetaDef: true };

  /**
   * Orders the children of a container the way the user arranged them.
   * The engine returns child infos in creation order; the container's properties (e.g. its tab list)
   * hold the order defined in the UI. The property tree is walked depth-first and every string equal
   * to a known child id (or stored under a reference-like key) is taken in order of first appearance.
   * Children not referenced in the properties keep their original order and come last.
   * @param {string[]} childIds - ids from getChildInfos (creation order)
   * @param {Object} props - the container's properties
   * @param {string} [selfId] - the container's own id (ignored)
   * @returns {string[]} ordered ids (may include extra ids referenced only in properties)
   */
  function orderChildIds(childIds, props, selfId) {
    var known = {};
    childIds.forEach(function (id) { known[id] = true; });
    var ordered = [];
    var taken = {};
    if (selfId) taken[selfId] = true;

    (function walk(node, depth) {
      if (!node || typeof node !== 'object' || depth > 10) return;
      if (Array.isArray(node)) {
        node.forEach(function (n) { walk(n, depth + 1); });
        return;
      }
      Object.keys(node).forEach(function (k) {
        if (SKIP_KEYS[k]) return;
        var v = node[k];
        if (typeof v === 'string') {
          if (v && !taken[v] && (known[v] || REF_KEY.test(k))) {
            taken[v] = true;
            ordered.push(v);
          }
        } else if (v && typeof v === 'object') {
          walk(v, depth + 1);
        }
      });
    })(props, 0);

    childIds.forEach(function (id) {
      if (!taken[id]) { taken[id] = true; ordered.push(id); }
    });
    return ordered;
  }

  /**
   * Returns the known child ids that the container's properties reference, in order.
   * An empty result means the properties carry no ordering information for the children.
   */
  function referencedChildIds(childIds, props, selfId) {
    var known = {};
    childIds.forEach(function (id) { known[id] = true; });
    if (selfId) delete known[selfId];
    var refs = [];
    var taken = {};
    (function walk(node, depth) {
      if (!node || typeof node !== 'object' || depth > 10) return;
      if (Array.isArray(node)) { node.forEach(function (x) { walk(x, depth + 1); }); return; }
      Object.keys(node).forEach(function (k) {
        if (SKIP_KEYS[k]) return;
        var v = node[k];
        if (typeof v === 'string') {
          if (known[v] && !taken[v]) { taken[v] = true; refs.push(v); }
        } else if (v && typeof v === 'object') {
          walk(v, depth + 1);
        }
      });
    })(props, 0);
    return refs;
  }

  /**
   * Reorders items by the order of tab labels (e.g. read from the tab headers on screen).
   * An item matches the first unused label equal to its title (case/whitespace-insensitive).
   * Unmatched items keep their relative order and come after the matched ones.
   * @param {Array} items
   * @param {string[]} labels - tab labels in display order
   * @param {Function} titleOf - item -> title
   * @returns {{items: Array, matched: number}}
   */
  function orderByTabLabels(items, labels, titleOf) {
    var usedLabel = [];
    var keyed = items.map(function (item, i) {
      var t = norm(titleOf(item));
      var idx = -1;
      for (var j = 0; j < labels.length; j++) {
        if (!usedLabel[j] && norm(labels[j]) === t && t) { idx = j; usedLabel[j] = true; break; }
      }
      return { item: item, i: i, idx: idx };
    });
    var matched = keyed.filter(function (k) { return k.idx !== -1; }).length;
    keyed.sort(function (a, b) {
      if (a.idx !== -1 && b.idx !== -1) return a.idx - b.idx;
      if (a.idx !== -1) return -1;
      if (b.idx !== -1) return 1;
      return a.i - b.i;
    });
    return { items: keyed.map(function (k) { return k.item; }), matched: matched };
  }

  // ---------------------------------------------------------------------------
  // Tab container (sn-tabbed-container): tabs are listed in props.objects as
  // { childRefId, label, condition: { qValueExpression: { qExpr } } }. childRefId is not the
  // child's object id; each child object stores the same childRefId in its own properties.
  // ---------------------------------------------------------------------------

  /**
   * Decides whether a show condition hides its tab.
   * An empty condition always shows the tab. Otherwise the evaluated value from the layout is used
   * (Qlik shows the tab when the result is non-zero). Without an evaluated value only a literal
   * 0 / false is treated as hidden.
   */
  function isConditionFalse(expr, evaluated) {
    var x = String(expr == null ? '' : expr).trim();
    if (!x) return false;
    if (evaluated !== undefined && evaluated !== null && evaluated !== '') {
      if (typeof evaluated === 'number') return evaluated === 0;
      if (typeof evaluated === 'boolean') return !evaluated;
      if (typeof evaluated === 'object') {
        if (typeof evaluated.qNum === 'number') return evaluated.qNum === 0;
        if (typeof evaluated.qText === 'string') evaluated = evaluated.qText; else return false;
      }
      var s = String(evaluated).trim().toLowerCase();
      return s === '0' || s === 'false';
    }
    var lit = x.replace(/^=/, '').trim().toLowerCase();
    return lit === '0' || lit === 'false' || lit === 'false()';
  }

  function conditionExpr(cond) {
    if (cond == null) return '';
    if (typeof cond === 'string' || typeof cond === 'number') return String(cond);
    if (cond.qValueExpression) return cond.qValueExpression.qExpr || '';
    if (cond.qStringExpression) return cond.qStringExpression.qExpr || '';
    return '';
  }

  function textOf(v) {
    if (typeof v === 'string') return v;
    if (v && v.qStringExpression && typeof v.qStringExpression.qExpr === 'string') return v.qStringExpression.qExpr;
    return '';
  }

  /**
   * Resolves the tabs of a tab container to child object ids.
   * @param {Object} props - container properties
   * @param {Object} layout - container layout (evaluated conditions/labels), may be null
   * @param {Object} refToId - childRefId -> child object id
   * @returns {Array<{id, refId, label, hidden}>|null} tabs in display order, or null when the
   *          container does not use this structure or no tab could be resolved
   */
  function resolveTabEntries(props, layout, refToId) {
    var entries = props && Array.isArray(props.objects) ? props.objects : null;
    if (!entries) return null;
    var evaluated = {};
    ((layout && Array.isArray(layout.objects)) ? layout.objects : []).forEach(function (e) {
      if (e && typeof e.childRefId === 'string') evaluated[e.childRefId] = e;
    });
    var out = [];
    entries.forEach(function (e) {
      if (!e || typeof e.childRefId !== 'string') return;
      var id = refToId[e.childRefId];
      if (!id) return;
      var ev = evaluated[e.childRefId];
      var label = (ev && typeof ev.label === 'string' && ev.label) || textOf(e.label);
      out.push({
        id: id,
        refId: e.childRefId,
        label: label,
        hidden: isConditionFalse(conditionExpr(e.condition), ev ? ev.condition : undefined)
      });
    });
    return out.length ? out : null;
  }

  /**
   * Reads the active tab's childRefId from tab header attributes, e.g.
   * id="tab-<containerId>-<childRefId>" or data-testid="container-tab-<childRefId>".
   */
  function activeRefFromTabAttrs(containerId, attrs) {
    if (!attrs) return null;
    var prefix = 'tab-' + containerId + '-';
    if (attrs.id && attrs.id.indexOf(prefix) === 0) return attrs.id.substring(prefix.length) || null;
    var tid = attrs.testId;
    if (tid && tid.indexOf('container-tab-') === 0) return tid.substring('container-tab-'.length) || null;
    return null;
  }

  /**
   * Orders the objects on a sheet by their position: top to bottom, then left to right.
   * Supports both the grid layout (row/col) and the newer bounds layout (y/x).
   * Objects without position info keep their original order and come last.
   */
  function orderSheetCells(childIds, sheetProps) {
    var pos = {};
    ((sheetProps && sheetProps.cells) || []).forEach(function (c) {
      if (!c || !c.name) return;
      var b = c.bounds;
      var y = b && typeof b.y === 'number' ? b.y : c.row;
      var x = b && typeof b.x === 'number' ? b.x : c.col;
      if (typeof y === 'number' && typeof x === 'number') pos[c.name] = { y: y, x: x };
    });
    return childIds
      .map(function (id, i) { return { id: id, i: i, p: pos[id] }; })
      .sort(function (a, b) {
        if (a.p && b.p) return (a.p.y - b.p.y) || (a.p.x - b.p.x) || (a.i - b.i);
        if (a.p) return -1;
        if (b.p) return 1;
        return a.i - b.i;
      })
      .map(function (e) { return e.id; });
  }

  // ---------------------------------------------------------------------------
  // Button styling
  // ---------------------------------------------------------------------------

  var STYLE_DEFAULTS = {
    size: 'fit',
    fontSize: 13,
    fontColor: '#ffffff',
    bold: true,
    italic: false,
    underline: false,
    align: 'center',
    bgColor: '#0f9d4a',
    bgImageEnabled: false,
    bgImageSize: 'cover',
    bgImagePosition: 'center center',
    borderShow: true,
    borderWidth: 1,
    borderRadius: 4,
    borderColor: '#0a7d3b'
  };

  var ICON_DEFAULTS = { show: true, name: 'download', position: 'left' };

  var COLOR_RE = /^(#[0-9a-f]{3,8}|rgba?\([^)]*\)|hsla?\([^)]*\)|[a-z]+)$/i;

  /**
   * Resolves a color from an expression (wins when not empty) or a color-picker value
   * ({index, color} with dualOutput, or a plain string).
   */
  function resolveColor(expr, picked, fallback) {
    var e = typeof expr === 'string' ? expr.trim() : '';
    if (e && COLOR_RE.test(e)) return e;
    if (picked && typeof picked === 'object' && typeof picked.color === 'string' && COLOR_RE.test(picked.color)) return picked.color;
    if (typeof picked === 'string' && COLOR_RE.test(picked)) return picked;
    return fallback;
  }

  function num(v, fallback, min, max) {
    var n = Number(v);
    if (v === '' || v === null || v === undefined || !isFinite(n)) return fallback;
    return Math.min(max, Math.max(min, n));
  }

  function pick(v, allowed, fallback) {
    return allowed.indexOf(v) !== -1 ? v : fallback;
  }

  /**
   * Turns the extension layout into the CSS of the wrapper and the button.
   * @param {Object} layout - extension layout (layout.style, layout.icon)
   * @param {Function} [urlResolver] - maps a relative media URL to an absolute one
   */
  function resolveButtonStyle(layout, urlResolver) {
    var s = Object.assign({}, STYLE_DEFAULTS, (layout && layout.style) || {});
    var ic = Object.assign({}, ICON_DEFAULTS, (layout && layout.icon) || {});
    var fill = s.size === 'fill';
    var align = pick(s.align, ['left', 'center', 'right'], 'center');
    var justify = { left: 'flex-start', center: 'center', right: 'flex-end' }[align];

    var button = {
      fontSize: num(s.fontSize, STYLE_DEFAULTS.fontSize, 6, 96) + 'px',
      color: resolveColor(s.fontColorExpr, s.fontColor, STYLE_DEFAULTS.fontColor),
      fontWeight: s.bold ? '600' : '400',
      fontStyle: s.italic ? 'italic' : 'normal',
      textDecoration: s.underline ? 'underline' : 'none',
      justifyContent: justify,
      textAlign: align,
      backgroundColor: resolveColor(s.bgColorExpr, s.bgColor, STYLE_DEFAULTS.bgColor),
      backgroundImage: 'none',
      border: 'none',
      borderRadius: num(s.borderRadius, STYLE_DEFAULTS.borderRadius, 0, 200) + 'px',
      width: fill ? '100%' : 'auto',
      height: fill ? '100%' : 'auto'
    };

    var imgUrl = s.bgImage && s.bgImage.qStaticContentUrl && s.bgImage.qStaticContentUrl.qUrl;
    if (s.bgImageEnabled && imgUrl) {
      var url = urlResolver ? urlResolver(imgUrl) : imgUrl;
      button.backgroundImage = 'url("' + String(url).replace(/"/g, '%22') + '")';
      button.backgroundSize = { cover: 'cover', contain: 'contain', stretch: '100% 100%', auto: 'auto' }[s.bgImageSize] || 'cover';
      button.backgroundPosition = s.bgImagePosition || STYLE_DEFAULTS.bgImagePosition;
      button.backgroundRepeat = 'no-repeat';
    }

    if (s.borderShow) {
      var bw = num(s.borderWidth, STYLE_DEFAULTS.borderWidth, 0, 20);
      button.border = bw + 'px solid ' + resolveColor(s.borderColorExpr, s.borderColor, STYLE_DEFAULTS.borderColor);
    }

    return {
      wrap: { justifyContent: fill ? 'center' : justify, padding: fill ? '0' : '4px' },
      button: button,
      icon: {
        show: ic.show !== false,
        name: ic.name || ICON_DEFAULTS.name,
        position: pick(ic.position, ['left', 'right'], 'left')
      }
    };
  }

  // ---------------------------------------------------------------------------
  // Copy / paste style
  // ---------------------------------------------------------------------------

  var STYLE_CLIPBOARD_VERSION = 1;

  function clone(o) { return o === undefined ? undefined : JSON.parse(JSON.stringify(o)); }

  /**
   * Extracts the visual style of a button from its properties.
   * Only appearance is copied: label text and export settings are not.
   */
  function extractStyle(props) {
    return {
      kind: 'table-export-plus-style',
      v: STYLE_CLIPBOARD_VERSION,
      style: clone((props && props.style) || {}),
      icon: clone((props && props.icon) || {})
    };
  }

  /** Validates a value read back from storage. Returns null when it is not a copied style. */
  function parseCopiedStyle(raw) {
    var obj = raw;
    if (typeof raw === 'string') {
      try { obj = JSON.parse(raw); } catch (e) { return null; }
    }
    if (!obj || obj.kind !== 'table-export-plus-style' || obj.v !== STYLE_CLIPBOARD_VERSION) return null;
    if (!obj.style || typeof obj.style !== 'object' || !obj.icon || typeof obj.icon !== 'object') return null;
    return obj;
  }

  /** Returns new properties with the copied style applied; everything else is kept. */
  function applyStyle(props, copied) {
    var out = clone(props) || {};
    out.style = clone(copied.style);
    out.icon = clone(copied.icon);
    return out;
  }

  /** Default style/icon as stored in properties (color pickers use the {index, color} shape). */
  function defaultStyleProps() {
    var d = STYLE_DEFAULTS;
    return {
      style: {
        size: d.size,
        fontSize: d.fontSize,
        fontColor: { index: -1, color: d.fontColor },
        fontColorExpr: '',
        bold: d.bold,
        italic: d.italic,
        underline: d.underline,
        align: d.align,
        bgColor: { index: -1, color: d.bgColor },
        bgColorExpr: '',
        bgImageEnabled: d.bgImageEnabled,
        bgImage: { qStaticContentUrlDef: {} },
        bgImageSize: d.bgImageSize,
        bgImagePosition: d.bgImagePosition,
        borderShow: d.borderShow,
        borderWidth: d.borderWidth,
        borderRadius: d.borderRadius,
        borderColor: { index: -1, color: d.borderColor },
        borderColorExpr: ''
      },
      icon: { show: ICON_DEFAULTS.show, name: ICON_DEFAULTS.name, position: ICON_DEFAULTS.position }
    };
  }

  function pad(n) { return n < 10 ? '0' + n : String(n); }

  /**
   * File name: [prefix_]SheetName[_TableName]_YYYYMMDD_HHmm.xlsx
   */
  function buildFileName(opts) {
    var d = opts.date || new Date();
    var stamp = d.getFullYear() + pad(d.getMonth() + 1) + pad(d.getDate()) + '_' + pad(d.getHours()) + pad(d.getMinutes());
    var parts = [opts.prefix, opts.sheetName, opts.tableName]
      .map(sanitizeFilePart)
      .filter(function (p) { return p; });
    parts.push(stamp);
    var name = parts.join('_') + '.xlsx';
    return opts.ascii ? toAscii(name) : name;
  }

  return {
    resolveTotalsPosition: resolveTotalsPosition,
    resolveTotalsLabel: resolveTotalsLabel,
    buildColumnDescriptors: buildColumnDescriptors,
    buildTotalRow: buildTotalRow,
    applyTotals: applyTotals,
    copyWorksheet: copyWorksheet,
    classifyObjectType: classifyObjectType,
    isEmptyHyperCube: isEmptyHyperCube,
    isNoDataError: isNoDataError,
    sanitizeSheetName: sanitizeSheetName,
    buildFileName: buildFileName,
    toAscii: toAscii,
    orderChildIds: orderChildIds,
    orderSheetCells: orderSheetCells,
    referencedChildIds: referencedChildIds,
    orderByTabLabels: orderByTabLabels,
    isConditionFalse: isConditionFalse,
    resolveTabEntries: resolveTabEntries,
    activeRefFromTabAttrs: activeRefFromTabAttrs,
    resolveButtonStyle: resolveButtonStyle,
    extractStyle: extractStyle,
    parseCopiedStyle: parseCopiedStyle,
    applyStyle: applyStyle,
    defaultStyleProps: defaultStyleProps,
    resolveColor: resolveColor,
    STYLE_DEFAULTS: STYLE_DEFAULTS,
    ICON_DEFAULTS: ICON_DEFAULTS
  };
});
