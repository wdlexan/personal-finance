/* price-feed.js: dual-source quote feed for the holdings views.
 *   1. Repo snapshot  (data/prices.json, refreshed by .github/workflows/update-prices.yml)
 *   2. Live API       (Twelve Data /price, optional, needs the user's own API key)
 * Classic script (no ES module) so the pages also work when opened from file://.
 * Exposes window.PriceFeed. Nothing here ever contains an API key; the key comes from the caller. */
(function (root) {
  "use strict";
  var LIVE_CACHE_KEY = "bc_price_feed_live_v1";
  var LIVE_TTL_MS = 10 * 60 * 1000;               // live quotes (and their localStorage cache) expire after 10 minutes
  var REPO_MAX_AGE_MS = 7 * 24 * 3600 * 1000;     // snapshot is "expired" after a week (covers weekends and holidays)
  var TD_URL = "https://api.twelvedata.com/price";
  var TD_BATCH = 120;                             // Twelve Data's per-request symbol cap
  // Resolved against the page, so it works from any folder and under https://wdlexan.github.io/personal-finance/.
  // stock-exit-planner/index.html -> ../data/prices.json -> <site root>/data/prices.json
  var DEFAULT_SNAPSHOT_URL = "../data/prices.json";

  function feedError(code, message) { var e = new Error(message); e.code = code; return e; }
  function ms(iso) { var t = Date.parse(iso); return isFinite(t) ? t : null; }
  function posNum(v) { var n = typeof v === "string" ? parseFloat(v) : v; return typeof n === "number" && isFinite(n) && n > 0 ? n : null; }

  // HXT.TO -> HXT:TSX (Twelve Data wants symbol:exchange). US tickers pass through unchanged.
  function toTwelveSymbol(t) { return /\.TO$/i.test(t) ? t.replace(/\.TO$/i, "").toUpperCase() + ":TSX" : String(t).toUpperCase(); }
  function fromTwelveSymbol(s) { return /:TSX$/i.test(s) ? s.replace(/:TSX$/i, "").toUpperCase() + ".TO" : String(s).toUpperCase(); }

  // Candidate quote symbols for a holding: the ticker as typed, plus ".TO" for a bare CAD ticker (e.g. XEQT -> XEQT.TO).
  function candidates(h) {
    var t = String(h.ticker || "").trim().toUpperCase(); if (!t) return [];
    return /\./.test(t) || h.ccy !== "CAD" ? [t] : [t, t + ".TO"];
  }
  function resolveSymbol(h, known) {
    var c = candidates(h); for (var i = 0; i < c.length; i++) if (known && known[c[i]]) return c[i];
    return c.length ? c[c.length - 1] : null;
  }

  // ---- source 1: repo snapshot --------------------------------------------------
  async function loadRepoSnapshot(url) {
    var u = (url || DEFAULT_SNAPSHOT_URL) + (String(url || DEFAULT_SNAPSHOT_URL).indexOf("?") < 0 ? "?" : "&") + "t=" + Date.now();
    var res = await fetch(u, { cache: "no-store" });
    if (!res.ok) throw feedError("SNAPSHOT", "Repo prices.json not available (HTTP " + res.status + ").");
    var j = await res.json();
    if (!j || typeof j !== "object" || !j.quotes || ms(j.updatedAt) === null) throw feedError("SNAPSHOT", "Repo prices.json has an unexpected format.");
    return j;
  }

  // ---- source 2: Twelve Data, with a 10 minute localStorage cache -----------------
  function readCache() {
    try { var c = JSON.parse(localStorage.getItem(LIVE_CACHE_KEY) || "null"); return c && c.quotes ? c : { quotes: {} }; } catch (e) { return { quotes: {} }; }
  }
  function writeCache(c) { try { localStorage.setItem(LIVE_CACHE_KEY, JSON.stringify(c)); } catch (e) { /* storage full or blocked: just skip caching */ } }
  function freshLiveQuotes(now) {          // { "HXT.TO": {price, asOf(ms)} } for entries still inside the TTL
    var c = readCache(), out = {}; now = now || Date.now();
    for (var k in c.quotes) { var q = c.quotes[k]; if (q && posNum(q.price) && now - q.asOf < LIVE_TTL_MS && q.asOf <= now + 60000) out[k] = q; }
    return out;
  }

  // Returns { quotes (all fresh, cached + new), fetched, cached, errors:[{symbol,message}], rateLimited }.
  // Throws feedError with code NO_KEY | AUTH | RATE_LIMIT | NETWORK | API when nothing could be fetched.
  async function fetchLiveTwelveDataPrices(tickers, apiKey) {
    apiKey = String(apiKey || "").trim();
    if (!apiKey) throw feedError("NO_KEY", "Enter a Market Data API key to fetch live prices.");
    var want = Array.from(new Set((tickers || []).map(function (t) { return String(t).trim().toUpperCase(); }).filter(Boolean)));
    var cache = readCache(), now = Date.now(), fresh = freshLiveQuotes(now);
    var need = want.filter(function (t) { return !fresh[t]; });
    var result = { quotes: {}, fetched: 0, cached: want.length - need.length, errors: [], rateLimited: false };
    want.forEach(function (t) { if (fresh[t]) result.quotes[t] = fresh[t]; });
    for (var i = 0; i < need.length; i += TD_BATCH) {
      var batch = need.slice(i, i + TD_BATCH), sent = batch.map(toTwelveSymbol), body;
      var url = TD_URL + "?symbol=" + sent.map(encodeURIComponent).join(",") + "&apikey=" + encodeURIComponent(apiKey);
      var res;
      try { res = await fetch(url); } catch (e) { throw feedError("NETWORK", "Could not reach Twelve Data (network or browser block)."); }
      try { body = await res.json(); } catch (e) { throw feedError("API", "Twelve Data returned an unreadable response (HTTP " + res.status + ")."); }
      if (res.status === 429 || (body && body.code === 429 && body.status === "error")) throw feedError("RATE_LIMIT", "Twelve Data rate limit reached. Wait a minute and try again.");
      if (body && body.status === "error") throw feedError(body.code === 401 || body.code === 403 ? "AUTH" : "API", (body.message || "Twelve Data error") + (body.code ? " (" + body.code + ")" : ""));
      var asOf = Date.now();
      // One symbol -> {price}; several -> {SYMBOL: {price} | {status:"error",...}}.
      batch.forEach(function (t, j) {
        var r = batch.length === 1 && body && "price" in body ? body : body && body[sent[j]];
        var p = r && posNum(r.price);
        if (p) { result.quotes[t] = { price: p, asOf: asOf }; cache.quotes[t] = { price: p, asOf: asOf }; result.fetched++; }
        else {
          var rl = r && r.code === 429; if (rl) result.rateLimited = true;
          result.errors.push({ symbol: t, message: r && r.message ? r.message : "No price returned" });
        }
      });
    }
    writeCache(cache);
    if (!result.fetched && !result.cached && result.errors.length) throw feedError(result.rateLimited ? "RATE_LIMIT" : "API", result.rateLimited ? "Twelve Data rate limit reached. Wait a minute and try again." : "No live prices returned: " + result.errors[0].message);
    return result;
  }

  // ---- merge -----------------------------------------------------------------------
  // Mutates holdings in place: price, priceSource ("live-api" | "repo-json"), priceAsOf (ISO).
  // Picks, per holding, whichever non-expired source is newer. manualOverride holdings are never touched.
  // opts: { repo: snapshot|null, live: {SYM:{price,asOf}} (default: fresh localStorage cache), now: ms }
  function applyQuotesToHoldings(holdings, opts) {
    opts = opts || {}; var now = opts.now || Date.now(), repo = opts.repo || null, live = opts.live || freshLiveQuotes(now);
    var repoAt = repo ? ms(repo.updatedAt) : null, repoOk = repoAt !== null && now - repoAt < REPO_MAX_AGE_MS, rq = repoOk ? repo.quotes : {};
    var s = { updated: 0, fromLive: 0, fromRepo: 0, locked: 0, unmatched: [], currencyMismatch: [] };
    (holdings || []).forEach(function (h) {
      if (h.manualOverride === true) { s.locked++; return; }
      var c = candidates(h), best = null;
      c.forEach(function (sym) {
        var l = live[sym], r = rq[sym];
        if (l && posNum(l.price) && now - l.asOf < LIVE_TTL_MS && (!best || l.asOf > best.asOf)) best = { price: +l.price, asOf: l.asOf, source: "live-api" };
        if (r && posNum(r.price) && repoOk) {
          if (r.currency && h.ccy && String(r.currency).toUpperCase() !== h.ccy) { s.currencyMismatch.push(h.ticker); return; }
          if (!best || repoAt > best.asOf) best = { price: +r.price, asOf: repoAt, source: "repo-json" };
        }
      });
      if (!best) { s.unmatched.push(h.ticker); return; }
      h.price = best.price; h.priceSource = best.source; h.priceAsOf = new Date(best.asOf).toISOString();
      s.updated++; if (best.source === "live-api") s.fromLive++; else s.fromRepo++;
    });
    return s;
  }

  // Newest price stamp across holdings, for the status badge: { asOf: ISO|null, label: "Live API"|"Repo JSON"|null }
  function describeHoldings(holdings) {
    var best = null;
    (holdings || []).forEach(function (h) { var t = h.priceAsOf && ms(h.priceAsOf); if (t !== null && t !== undefined && (!best || t > best.t)) best = { t: t, src: h.priceSource }; });
    return best ? { asOf: new Date(best.t).toISOString(), label: best.src === "live-api" ? "Live API" : "Repo JSON" } : { asOf: null, label: null };
  }
  // Symbols to ask the live API about: every holding that is not locked, resolved against the repo snapshot's known symbols.
  function liveSymbols(holdings, repo) {
    var known = repo && repo.quotes || {}, out = [];
    (holdings || []).forEach(function (h) { if (h.manualOverride === true) return; var s = resolveSymbol(h, known); if (s && out.indexOf(s) < 0) out.push(s); });
    return out;
  }

  var api = { loadRepoSnapshot: loadRepoSnapshot, fetchLiveTwelveDataPrices: fetchLiveTwelveDataPrices, applyQuotesToHoldings: applyQuotesToHoldings,
    describeHoldings: describeHoldings, liveSymbols: liveSymbols, toTwelveSymbol: toTwelveSymbol, fromTwelveSymbol: fromTwelveSymbol, LIVE_TTL_MS: LIVE_TTL_MS, DEFAULT_SNAPSHOT_URL: DEFAULT_SNAPSHOT_URL };
  root.PriceFeed = api; if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
