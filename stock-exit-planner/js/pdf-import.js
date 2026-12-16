/* pdf-import.js: client-side brokerage statement PDF reader for the Stock Exit Planner.
 * pdf.js (pdfjs-dist 3.x classic build) is loaded from a CDN only when a PDF is actually dropped or chosen.
 * Nothing is uploaded: the file is read in the browser. Exposes window.PdfImport.
 * parse(file, {account, ccy}) -> { broker, kind, positions[], trades[], warnings[], chars, pages }
 * Row objects are raw ({ticker,name,acctText,ccy,qty,acb,acbCcy,price,source,note,flags}); the page wraps them with mkPos / foldTrades. */
(function (root) {
  "use strict";
  var VER = "3.11.174";
  var SOURCES = [
    ["https://cdn.jsdelivr.net/npm/pdfjs-dist@" + VER + "/build/pdf.min.js", "https://cdn.jsdelivr.net/npm/pdfjs-dist@" + VER + "/build/pdf.worker.min.js"],
    ["https://cdnjs.cloudflare.com/ajax/libs/pdf.js/" + VER + "/pdf.min.js", "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/" + VER + "/pdf.worker.min.js"]
  ];
  function loadScript(src) { return new Promise(function (ok, no) { var s = document.createElement("script"); s.src = src; s.onload = ok; s.onerror = function () { no(new Error("could not load " + src)); }; document.head.appendChild(s); }); }
  var loading = null;
  function ensurePdfJs() {      // on demand, once; tries each CDN
    if (root.pdfjsLib) return Promise.resolve();
    if (loading) return loading;
    loading = (async function () {
      var fails = [];
      for (var i = 0; i < SOURCES.length; i++) {
        try { await loadScript(SOURCES[i][0]); } catch (e) { fails.push(e.message); continue; }
        if (root.pdfjsLib) { root.pdfjsLib.GlobalWorkerOptions.workerSrc = SOURCES[i][1]; return; }
      }
      loading = null; throw new Error("PDF.js could not be loaded (" + fails.join("; ") + "). Check your connection or content blocker, or import the broker's CSV export instead.");
    })();
    return loading;
  }

  // ---------- text extraction: group text items into lines by Y, split lines into cells by X gaps ----------
  function itemsToLines(items) {
    var toks = [];
    items.forEach(function (it) {
      if (!it || typeof it.str !== "string" || !it.str.trim() || !it.transform) return;
      var h = Math.abs(it.height) || Math.abs(it.transform[3]) || 10;
      toks.push({ s: it.str, x: it.transform[4], y: it.transform[5], w: it.width || it.str.length * h * 0.5, h: h });
    });
    toks.sort(function (a, b) { return b.y - a.y || a.x - b.x; });
    var rows = [];
    toks.forEach(function (t) {
      var r = rows[rows.length - 1];
      if (r && Math.abs(r.y - t.y) <= Math.max(2, 0.45 * Math.min(r.h, t.h))) { r.toks.push(t); r.h = Math.max(r.h, t.h); } else rows.push({ y: t.y, h: t.h, toks: [t] });
    });
    return rows.map(function (r) {
      r.toks.sort(function (a, b) { return a.x - b.x; });
      var cells = [], cur = null;
      r.toks.forEach(function (t) {
        if (cur && t.x - cur.x1 <= r.h * 0.8) { cur.t += (t.x - cur.x1 > r.h * 0.12 && !/\s$/.test(cur.t) && !/^\s/.test(t.s) ? " " : "") + t.s; cur.x1 = Math.max(cur.x1, t.x + t.w); }
        else { cur = { t: t.s, x0: t.x, x1: t.x + t.w }; cells.push(cur); }
      });
      cells.forEach(function (c) { c.t = c.t.replace(/\s+/g, " ").trim(); });
      cells = cells.filter(function (c) { return c.t; });
      return { y: r.y, h: r.h, cells: cells, text: cells.map(function (c) { return c.t; }).join("   ") };
    }).filter(function (l) { return l.cells.length; });
  }
  async function extract(file) {
    await ensurePdfJs();
    var pdf = await root.pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise, lines = [], warnings = [];
    for (var p = 1; p <= pdf.numPages; p++) {
      try { var tc = await (await pdf.getPage(p)).getTextContent(); itemsToLines(tc.items).forEach(function (l) { l.page = p; lines.push(l); }); }
      catch (e) { warnings.push("Page " + p + " could not be read (" + e.message + ")."); }
    }
    var pages = pdf.numPages; try { pdf.destroy(); } catch (e) { /* ignore */ }
    return { lines: lines, pages: pages, warnings: warnings };
  }

  // ---------- small helpers ----------
  function num(v) {
    if (v === null || v === undefined) return null;
    var s = String(v).trim().replace(/[−–]/g, "-"); if (!s || /^(-|--|n\/a|na)$/i.test(s)) return null;
    var neg = /^\(.*\)$/.test(s) || /^-/.test(s) || /-$/.test(s); s = s.replace(/[\s$,()+-]/g, "").replace(/(CAD|USD)$/i, "");
    if (!/^(\d+\.?\d*|\.\d+)$/.test(s)) return null; var x = Number(s); return neg ? -x : x;
  }
  function ccyOf(v) { var s = String(v || "").toUpperCase(); if (/\b(USD|US\$|U\.S\.|US)\b/.test(s)) return "USD"; if (/\b(CAD|C\$|CDN|CANADIAN)\b/.test(s)) return "CAD"; return null; }
  var MONEY = /\d[\d,]*\.\d{2}/;
  var HDR = [   // header cell text -> field; order matters (more specific first)
    ["avg", /^(avg\.?|average)\s*(cost|price)(\s*\/?\s*(per\s*)?share)?(\s*\(.*\))?$|^cost\s*(price|\/\s*share|per share)(\s*\(.*\))?$|^unit cost$/],
    ["book", /^(total\s*)?(book\s*(cost|value)|cost\s*basis|adjusted\s*cost(\s*base)?|total\s*cost|acb|book)(\s*\(.*\))?$/],
    ["mv", /^(total\s*)?(market\s*value|mkt\s*value|value|current\s*value)(\s*\(.*\))?$/],
    ["price", /^((market|mkt|last|close|closing|current)\s*price|price|t\.?\s*price|trade\s*price|execution\s*price|exec\.?\s*price|unit\s*price)(\s*\(.*\))?$/],
    ["qty", /^(quantity|qty|shares|units|position|shares\s*\/\s*units|no\.?\s*of\s*shares)$/],
    ["symbol", /^(symbol|ticker|security\s*symbol)$/],
    ["desc", /^(description|security|security\s*name|security\s*description|name)$/],
    ["cur", /^(currency|ccy|curr\.?)$/],
    ["date", /^(date|date\s*\/\s*time|trade\s*date|transaction\s*date|execution\s*date|settlement\s*date)$/],
    ["type", /^(type|transaction|activity|activity\s*type|action|buy\s*\/\s*sell|side|transaction\s*type)$/],
    ["fee", /^(commission|commissions|fee|fees|comm\s*\/\s*fee|commission\s*\/\s*fee|comm\.?)(\s*\(.*\))?$/]
  ];
  function hdrKey(text) { var t = String(text).toLowerCase().replace(/\s+/g, " ").trim(); for (var i = 0; i < HDR.length; i++) if (HDR[i][1].test(t)) return HDR[i][0]; return null; }
  function mkHeader(cells) {      // -> { cols:[{key,x0,x1,raw}], keys:Set } or null
    var cols = cells.map(function (c) { return { key: hdrKey(c.t), x0: c.x0, x1: c.x1, raw: c.t }; }), keys = {};
    cols.forEach(function (c) { if (c.key && !keys[c.key]) keys[c.key] = c; });
    var n = Object.keys(keys).length; if (n < 3) return null;
    var hasId = keys.symbol || keys.desc, hasAmt = keys.price || keys.mv || keys.book || keys.avg;
    if (!keys.qty || !hasId || !hasAmt) return null;
    return { cols: cols, keys: keys, trades: !!keys.date };
  }
  function mergeHeaderLines(a, b) {   // a header split over two printed lines ("Market" / "Price")
    var groups = a.cells.map(function (c) { return { t: c.t, x0: c.x0, x1: c.x1 }; });
    b.cells.forEach(function (c) {
      var g = groups.find(function (g) { return Math.min(g.x1, c.x1) - Math.max(g.x0, c.x0) > 0; });
      if (g) { g.t += " " + c.t; g.x0 = Math.min(g.x0, c.x0); g.x1 = Math.max(g.x1, c.x1); } else groups.push({ t: c.t, x0: c.x0, x1: c.x1 });
    });
    return groups.sort(function (p, q) { return p.x0 - q.x0; });
  }
  function assign(header, cells) {    // -> { key: text }; each data cell goes to the header column it overlaps most (else nearest)
    var out = {};
    cells.forEach(function (c) {
      var best = null, bo = 0, bd = Infinity, bk = null;
      header.cols.forEach(function (h) {
        var o = Math.min(h.x1, c.x1) - Math.max(h.x0, c.x0), d = Math.abs((h.x0 + h.x1) / 2 - (c.x0 + c.x1) / 2);
        if (o > bo) { bo = o; best = h; } if (d < bd) { bd = d; bk = h; }
      });
      var h = best || bk; if (!h || !h.key) return;
      out[h.key] = out[h.key] ? out[h.key] + " " + c.t : c.t;
    });
    return out;
  }
  function acctOf(text) {   // heading text -> { text (for the page's classifier), note } | null
    if (MONEY.test(text) || text.length > 100) return null;
    var words = text.split(/\s+/).length; if (words > 12) return null;
    if (!(words <= 6 || /account|acct|#/i.test(text))) return null;
    if (/\bfhsa\b|first home savings/i.test(text)) return { text: "TFSA", note: "FHSA treated as TFSA (tax-free qualifying withdrawals); change it if you prefer" };
    if (/\btfsa\b|tax[- ]?free savings|\bceli\b/i.test(text)) return { text: "TFSA" };
    if (/\brrsp\b|\brrif\b|\blira\b|\blif\b|\bprif\b|\blrsp\b|spousal|registered retirement/i.test(text)) return { text: "RRSP" };
    if (/\bcorporat|\bcorp\b|\binc\b|\bltd\b|holdco|\bbusiness\b/i.test(text)) return { text: "Corporate" };
    if (/non[- ]?reg|unregistered|\bmargin\b|cash account|\bindividual\b|\bjoint\b|\btaxable\b|\bpersonal\b|^cash$/i.test(text)) return { text: "Non-Registered" };
    return null;
  }
  function ccyHeading(text) {
    if (MONEY.test(text) || text.length > 80) return null;
    if (/^\s*(usd|cad)\s*$/i.test(text)) return text.trim().toUpperCase();
    if (/\b(u\.?s\.?\s*dollars?|us\s*dollars?|usd)\b/i.test(text) && !/\bcad\b/i.test(text)) return "USD";
    if (/\b(canadian\s*dollars?|cdn\s*dollars?|cad)\b/i.test(text) && !/\busd\b/i.test(text)) return "CAD";
    return null;
  }
  function tickerFrom(sym, desc) {
    var s = String(sym || "").trim().toUpperCase().split(/\s+/)[0];
    if (/^[A-Z0-9][A-Z0-9.\-]{0,9}$/.test(s) && /[A-Z]/.test(s) && !/^(TOTAL|CASH|CAD|USD|SYMBOL)$/.test(s)) return s;
    var d = String(desc || ""), m = d.match(/\(([A-Z]{1,5}(?:[.\-][A-Z]{1,3})?)\)/) || d.match(/^([A-Z]{1,5}(?:[.\-][A-Z]{1,3})?)\s*[-–:]\s/);
    return m ? m[1] : null;
  }
  function sideOf(s) { var t = String(s || "").toLowerCase(); if (/\b(buy|bought|purchase)\b|^buy/.test(t)) return "buy"; if (/\b(sell|sold|sale)\b|^sell/.test(t)) return "sell"; return null; }
  function detectBroker(lines) {
    var head = lines.slice(0, 80).map(function (l) { return l.text; }).join("\n"), all = lines.map(function (l) { return l.text; }).join("\n");
    if (/interactive brokers|\bibkr\b/i.test(head) || (/open positions/i.test(all) && /mark-to-market|activity statement/i.test(all))) return "Interactive Brokers";
    if (/td direct investing|td waterhouse|td webbroker/i.test(all)) return "TD Direct Investing";
    if (/wealthsimple/i.test(all)) return "Wealthsimple";
    return "Unknown broker";
  }

  // ---------- statement parser ----------
  function parseLines(lines, d) {
    d = d || {}; var broker = detectBroker(lines), ibkr = broker === "Interactive Brokers";
    var tabId = 0, pending = [], positions = [], trades = [], warnings = [], ctx = { acct: null, ccy: null, asset: "" }, hdr = null, prev = null, tables = 0, noteSet = {};
    var docAcct = null;
    for (var i = 0; i < Math.min(60, lines.length) && !docAcct; i++) docAcct = acctOf(lines[i].text);
    for (var i = 0; i < lines.length; i++) {
      var ln = lines[i], h = mkHeader(ln.cells);
      if (!h && !/\d/.test(ln.text.replace(/\(.*?\)/g, "")) && ln.cells.length >= 2) {      // a header printed over 2-3 lines ("Market" / "Symbol ..." / "Price"): fold the digit-free lines below it
        var merged = ln, best = null, bestK = 0, ov = function (A, B) { return B.some(function (c) { return A.some(function (g) { return Math.min(g.x1, c.x1) - Math.max(g.x0, c.x0) > 0; }); }); };
        for (var k = 1; k <= 2 && i + k < lines.length; k++) {
          var nx = lines[i + k]; if (nx.page !== ln.page || /\d/.test(nx.text.replace(/\(.*?\)/g, ""))) break;
          if (best && !ov(merged.cells, nx.cells)) break;          // once valid, only absorb lines that continue the same columns
          merged = { cells: mergeHeaderLines(merged, nx).map(function (c) { return { t: c.t, x0: c.x0, x1: c.x1 }; }) };
          var hk = mkHeader(merged.cells); if (hk) { best = hk; bestK = k; }
        }
        if (best) { h = best; i += bestK; }
      }
      if (h) { hdr = h; prev = null; tabId++; tables++; continue; }
      var first = ln.cells[0].t;
      if (/^(total|subtotal|grand total)\b/i.test(first)) { hdr = null; prev = null; continue; }
      var row = hdr ? assign(hdr, ln.cells) : null, ok = false;
      if (row) {
        var tk = tickerFrom(row.symbol, row.desc), qty = num(row.qty);
        if (hdr.trades) {
          var side = sideOf(row.type) || (ibkr && qty !== null && qty !== 0 ? (qty > 0 ? "buy" : "sell") : null), px = num(row.price);
          if (tk && side && qty && px !== null && px > 0 && !(ibkr && /option|forex|future|warrant|cfd|bond/i.test(ctx.asset))) {
            var ac = ctx.acct || docAcct, cc = ccyOf(row.cur) || ctx.ccy || (/\.(TO|V|CN)$/.test(tk) ? "CAD" : null);
            trades.push({ date: row.date || "", ticker: tk, name: row.desc || tk, side: side, qty: Math.abs(qty), price: px, fee: Math.abs(num(row.fee) || 0), ccy: cc || d.ccy || "CAD",
              acctText: ac ? ac.text : "", source: broker, flags: (ac ? [] : ["acct"]).concat(cc ? [] : ["ccy"]), note: ac && ac.note || "" });
            ok = true;
          }
        } else if (tk && qty && qty > 0 && !(ibkr && /option|forex|future|warrant|cfd|bond/i.test(ctx.asset))) {
          var price = num(row.price), mvv = num(row.mv), flags = [], note = [];
          if (price === null && mvv !== null) { price = mvv / qty; note.push("Price derived from market value"); }
          if (price !== null && price > 0) {
            var avg = hdr.keys.avg ? num(row.avg) : null, bk = hdr.keys.book ? num(row.book) : null, acb = null;
            if (avg !== null && avg > 0) acb = avg; else if (bk !== null && bk > 0) acb = bk / qty;   // total book cost -> per-share ACB
            var costHdr = (avg !== null && hdr.keys.avg ? hdr.keys.avg.raw : hdr.keys.book ? hdr.keys.book.raw : ""), cc2 = ccyOf(row.cur), ccy = cc2 || ctx.ccy || (/\.(TO|V|CN)$/.test(tk) ? "CAD" : null);
            if (!ccy) flags.push("ccy");
            ccy = ccy || d.ccy || "CAD";
            var acbCcy = ccyOf(costHdr.replace(/^.*\(/, "(")) || ccy;
            if (acb === null) { acb = price; flags.push("acb"); note.push("No book cost found: ACB set to the market price, edit it"); }
            var ac2 = ctx.acct || docAcct; if (ac2 && ac2.note) note.push(ac2.note);
            if (!ac2) flags.push("acct");
            if (acbCcy !== ccy) note.push("Book cost is in " + acbCcy);
            var p = { ticker: tk, name: (row.desc || "").replace(/\s+/g, " "), acctText: ac2 ? ac2.text : "", ccy: ccy, qty: qty, acb: acb, acbCcy: acbCcy, price: price, source: broker, note: note.join(". "), flags: flags };
            p.y = ln.y; p.tab = tabId; positions.push(p); prev = p; ok = true;
            pending.forEach(function (q) { if (q.next === null && q.tab === tabId) q.next = p; });
          }
        }
      }
      if (ok) continue;
      // not a data row: wrapped description, or a heading that changes the account / currency context
      var onlyDesc = hdr && !hdr.trades && ln.cells.length === 1 && hdr.keys.desc && ln.cells[0].x0 >= hdr.keys.desc.x0 - 8 && ln.cells[0].x0 <= hdr.keys.desc.x1 && !ccyHeading(ln.text) && !/^(stocks|equities)$/i.test(ln.text);
      if (onlyDesc) { pending.push({ text: ln.text, y: ln.y, prev: prev, next: null, tab: tabId }); continue; }   // wrapped description: joined to the nearest row below
      var a = acctOf(ln.text); if (a) { if (!ctx.acct || ctx.acct.text !== a.text) ctx.ccy = null; ctx.acct = a; }
      var c = ccyHeading(ln.text); if (c) ctx.ccy = c;
      if (ibkr && ln.cells.length <= 2 && /^(stocks|equity and index options|options|forex|futures|bonds|warrants|cfds?|etfs?)$/i.test(ln.text.trim())) ctx.asset = ln.text.trim();
      if (hdr && ln.cells.length === 1 && !MONEY.test(ln.text)) { /* section caption inside a table: keep the header */ }
    }
    pending.forEach(function (q) {   // a wrapped description line belongs to whichever row (above / below) is vertically closer
      var up = q.prev && q.prev.tab === q.tab ? q.prev : null, dn = q.next, du = up ? Math.abs(up.y - q.y) : Infinity, dd = dn ? Math.abs(dn.y - q.y) : Infinity;
      if (dd < du) dn.name = (q.text + " " + dn.name).trim(); else if (up) up.name = (up.name + " " + q.text).trim();
    });
    return { broker: broker, positions: positions, trades: trades, tables: tables, warnings: warnings };
  }

  async function parse(file, d) {
    var ex = await extract(file), warnings = ex.warnings.slice();
    var chars = ex.lines.map(function (l) { return l.text; }).join("").replace(/\s/g, "").length;
    var res = { broker: "?", kind: "PDF", positions: [], trades: [], warnings: warnings, chars: chars, pages: ex.pages, scanned: false };
    if (chars < Math.max(30, 15 * ex.pages)) {
      res.scanned = true; warnings.unshift("This PDF has almost no extractable text (" + chars + " characters across " + ex.pages + " page" + (ex.pages === 1 ? "" : "s") + "), so it looks like a scan or image-only statement. Text is not OCR'd here: download the CSV export from your broker instead.");
      return res;
    }
    var r = parseLines(ex.lines, d); res.broker = r.broker;
    if (r.positions.length) { res.positions = r.positions; res.kind = "Statement PDF (holdings)"; if (r.trades.length) warnings.push(r.trades.length + " trade row(s) were ignored because the statement also lists current holdings."); }
    else if (r.trades.length) { res.trades = r.trades; res.kind = "Statement PDF (trades)"; }
    else warnings.push(r.tables ? "Found a table but no rows that read as holdings or trades (needs Symbol, Quantity and a price / value / cost column)." : "No holdings or trades table was recognised. Statement layouts vary: try the broker's CSV export, or enter the position by hand.");
    return res;
  }

  root.PdfImport = { parse: parse, parseLines: parseLines, itemsToLines: itemsToLines, extract: extract, ensurePdfJs: ensurePdfJs, hdrKey: hdrKey };
  if (typeof module !== "undefined" && module.exports) module.exports = root.PdfImport;
})(typeof window !== "undefined" ? window : globalThis);
