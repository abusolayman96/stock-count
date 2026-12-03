/* Inventory report parser: turns positioned PDF text into rows. Shared by the page and the node test. */
(function (root) {
  var HEAD = ['SKU', 'Title', 'Variation', 'Category', 'Location', 'Qty'];
  function num(s) { return parseFloat(String(s).replace(/,/g, '')); }
  function clean(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); }

  // items: [{s, x, y, w}] with y growing downward
  function parsePage(items) {
    items = items.filter(function (i) { return clean(i.s) !== ''; });
    var hdr = null;
    for (var k = 0; k < items.length && !hdr; k++) {
      if (clean(items[k].s) !== 'SKU') continue;
      var names = {};
      items.forEach(function (v) { if (Math.abs(v.y - items[k].y) < 2) names[clean(v.s)] = v; });
      if (HEAD.every(function (h) { return names[h]; })) hdr = names;
    }
    if (!hdr) return [];
    var qc = hdr.Qty.x + hdr.Qty.w / 2;
    var u = (qc - hdr.SKU.x) / 304.85;
    var edges = [hdr.SKU.x - 6 * u, hdr.Title.x - 4 * u, hdr.Variation.x - 4 * u, hdr.Category.x - 4 * u, hdr.Location.x - 4 * u, qc - 17 * u, qc + 17 * u];
    function col(it) {
      var c = it.x + it.w / 2;
      if (c >= edges[5] && c < edges[6]) return 5;
      var x = it.x + 0.5;
      for (var i = 0; i < 5; i++) if (x >= edges[i] && x < edges[i + 1]) return i;
      return -1;
    }
    var body = items.filter(function (i) { return i.y > hdr.SKU.y + 8 * u; });
    var anchors = [], rest = [], money = [];
    body.forEach(function (it) {
      var c = col(it);
      if (c === 5 && /^-?[\d,]+(\.\d+)?$/.test(clean(it.s))) anchors.push({ it: it, cells: [[], [], [], [], []] });
      else if (c >= 0 && c < 5) rest.push({ it: it, c: c });
      else if (it.x > edges[6] && /^-?[\d,]+(\.\d+)?$/.test(clean(it.s))) money.push(it);
    });
    if (!anchors.length) return [];
    rest.forEach(function (r) {
      var best = 0, bd = Infinity;
      for (var i = 0; i < anchors.length; i++) {
        var d = Math.abs(anchors[i].it.y - r.it.y);
        if (d < bd) { bd = d; best = i; }
      }
      anchors[best].cells[r.c].push(r.it);
    });
    function text(cell, sep) {
      cell.sort(function (a, b) { return Math.abs(a.y - b.y) > 1.5 ? a.y - b.y : a.x - b.x; });
      var lines = [], cur = null, last = null;
      cell.forEach(function (it) {
        if (!last || Math.abs(it.y - last.y) > 1.5) { cur = []; lines.push(cur); }
        cur.push(it); last = it;
      });
      return clean(lines.map(function (ln) {
        var s = '';
        ln.forEach(function (it, i) {
          if (i && it.x - (ln[i - 1].x + ln[i - 1].w) > 1) s += ' ';
          s += it.s;
        });
        return clean(s);
      }).join(sep));
    }
    var out = [];
    anchors.forEach(function (a) {
      var sku = text(a.cells[0], '').replace(/\s+/g, '');
      if (!sku) return;
      var m = money.filter(function (it) { return Math.abs(it.y - a.it.y) < 1.5; }).sort(function (x, y) { return x.x - y.x; }).map(function (it) { return num(it.s); });
      var k = m.length ? m[0] : 0, up = m.length >= 3 ? m[2] : m.length === 2 ? m[1] : k;
      out.push({ s: sku, t: text(a.cells[1], ' '), v: text(a.cells[2], ' '), c: text(a.cells[3], ' '), l: text(a.cells[4], ' ') || 'No Location', q: num(a.it.s), u: up, k: k });
    });
    return out;
  }

  // table: array of arrays from an Excel/CSV sheet
  function parseTable(table) {
    var hi = -1, map = {};
    var want = { s: /^(sku|barcode|code|item ?code)$/i, t: /^(title|name|product|product ?name|item|description)$/i, v: /^(variation|variant|size)$/i, c: /^(category|cat)$/i, l: /^(location|warehouse|store|outlet|branch)$/i, q: /^(qty|quantity|stock|system ?qty|current ?stock)$/i, p: /^(physical ?qty|physical|counted)$/i, u: /^(price|unit ?price|sale ?price|rate|mrp)$/i, k: /^(cost|unit ?cost|cost ?price)$/i };
    for (var r = 0; r < Math.min(table.length, 30) && hi < 0; r++) {
      var m = {};
      (table[r] || []).forEach(function (cell, ci) {
        var h = clean(cell);
        for (var k in want) if (m[k] == null && want[k].test(h)) m[k] = ci;
      });
      if (m.s != null && m.q != null) { hi = r; map = m; }
    }
    if (hi < 0) return null;
    var out = [];
    for (var i = hi + 1; i < table.length; i++) {
      var row = table[i] || [], sku = clean(row[map.s]).replace(/\s+/g, '');
      var q = num(row[map.q]);
      if (!sku || /^total/i.test(sku)) continue;
      var o = { s: sku, t: map.t != null ? clean(row[map.t]) : '', v: map.v != null ? clean(row[map.v]) : '', c: map.c != null ? clean(row[map.c]) : '', l: (map.l != null ? clean(row[map.l]) : '') || '', q: isFinite(q) ? q : 0 };
      if (map.p != null && clean(row[map.p]) !== '' && isFinite(num(row[map.p]))) o.p = num(row[map.p]);
      var uu = map.u != null ? num(row[map.u]) : NaN, kk = map.k != null ? num(row[map.k]) : NaN;
      o.u = isFinite(uu) ? uu : isFinite(kk) ? kk : 0; o.k = isFinite(kk) ? kk : o.u;
      out.push(o);
    }
    return out;
  }
  root.InvParser = { parsePage: parsePage, parseTable: parseTable, clean: clean };
})(typeof window !== 'undefined' ? window : globalThis);
