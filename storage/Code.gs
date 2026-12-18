/**
 * Finn Hall Storage: Google Sheet backend
 * ---------------------------------------
 * 1. Make a new Google Sheet (call it "Finn Storage").
 * 2. Extensions → Apps Script → delete what's there → paste this whole file → Save.
 * 3. Deploy → New deployment → type "Web app" → Execute as: Me, Who has access: Anyone → Deploy.
 *    Allow the permissions it asks for, then copy the Web app link (ends in /exec).
 * 4. Paste that link into API_URL near the top of index.html.
 * After changing this file later: Deploy → Manage deployments → ✏️ edit → Version: New version → Deploy
 * (the link stays the same).
 *
 * Then click Run on "setup" once (top bar: pick setup → Run) and allow the permissions. This makes the tabs
 * and lets the script open store links to read an item's name and price for the Requests tab.
 *
 * The script makes five tabs by itself: Items, Places, Shopping (requests + shopping list), Loans, Log.
 * You can edit Items / Places / Shopping right in the sheet too. Leave the "id" column alone
 * (new rows you type without an id get one automatically). The Log tab is a record; don't edit it.
 */

var LOG_ROWS_SENT = 400;  // how many recent log lines the site gets

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === 'load') return out_(handle_({ action: 'load' }));
  return out_({ ok: true, message: 'Finn storage backend is running. Open the website to use it.' });
}

function doPost(e) {
  var p;
  try { p = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'Bad request' }); }
  return out_(handle_(p));
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(p) {
  try {
    if (p.action === 'linkInfo') return { ok: true, info: linkInfo_(p.url) };
    if (p.action === 'load') {
      var db0 = readDb_();
      var fixed = CORE.normalize(db0);
      if (fixed.Items || fixed.Places || fixed.Shopping) {
        var l0 = LockService.getScriptLock(); l0.waitLock(20000);
        try { db0 = readDb_(); fixed = CORE.normalize(db0); writeDirty_(db0, fixed); } finally { l0.releaseLock(); }
      }
      return { ok: true, data: snapshot_(db0) };
    }
    // Writes: the page may resend a request if Google was slow to answer, so remember answers by opId
    var cache = CacheService.getScriptCache();
    if (p.opId) { var hit = cache.get('op_' + p.opId); if (hit) return JSON.parse(hit); }
    var lock = LockService.getScriptLock();
    lock.waitLock(25000);
    var res;
    try {
      var db = readDb_();
      var fix = CORE.normalize(db);
      var r = CORE.applyOp(db, p.action, p, p.who || '', stamp_());
      for (var k in fix) r.dirty[k] = true;
      writeDirty_(db, r.dirty);
      appendLogs_(r.logs);
      res = { ok: true, result: r.result, data: snapshot_(db) };
    } finally { lock.releaseLock(); }
    if (p.opId) { try { cache.put('op_' + p.opId, JSON.stringify({ ok: true, result: res.result, data: res.data, repeat: true }), 600); } catch (e2) {} }
    return res;
  } catch (err) {
    console.error(err && err.stack || err);
    return { ok: false, error: err && err.userMessage ? err.message : 'The sheet had a problem: ' + (err && err.message || err) };
  }
}

function daysAgo_(n) {
  return Utilities.formatDate(new Date(Date.now() - n * 864e5), Session.getScriptTimeZone() || 'America/Los_Angeles', 'yyyy-MM-dd HH:mm:ss');
}

// Opens a store link and reads the item's name and price (for the Requests tab)
function linkInfo_(url) {
  url = String(url || '').trim();
  if (!/^https?:\/\//i.test(url)) return { title: '', price: '', site: '' };
  var cache = CacheService.getScriptCache(), ck = 'link_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, url));
  var hit = cache.get(ck); if (hit) return JSON.parse(hit);
  var html = '';
  try {
    var r = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true, followRedirects: true, validateHttpsCertificates: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36', 'Accept-Language': 'en-US,en;q=0.9', 'Accept': 'text/html,application/xhtml+xml' }
    });
    if (r.getResponseCode() < 400) html = r.getContentText();
  } catch (e) { console.log('link fetch failed: ' + e); }
  var info = CORE.linkInfoFromHtml(html, url);
  try { cache.put(ck, JSON.stringify(info), 21600); } catch (e) {}
  return info;
}

function stamp_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'America/Los_Angeles', 'yyyy-MM-dd HH:mm:ss');
}

function sheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  var cols = CORE.TABLES[name];
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), cols.length).setNumberFormat('@');
  }
  return sh;
}

// Header names in the sheet decide the column order, so columns can be moved around safely
function headers_(sh, name) {
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var h = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function (x) { return String(x).trim(); });
  var want = CORE.TABLES[name], changed = false;
  want.forEach(function (c) {
    if (h.indexOf(c) < 0) {
      var empty = h.indexOf('');
      if (empty >= 0) h[empty] = c; else h.push(c);
      changed = true;
    }
  });
  if (changed) {
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    sh.getRange(1, 1, sh.getMaxRows(), h.length).setNumberFormat('@');
  }
  return h;
}

function readTable_(name) {
  var sh = sheet_(name), h = headers_(sh, name), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var vals = sh.getRange(2, 1, n, h.length).getDisplayValues();
  return vals.map(function (row) {
    var o = {};
    h.forEach(function (c, i) { if (c) o[c] = String(row[i]).trim(); });
    return o;
  }).filter(function (o) { return o.name; });
}

function writeTable_(name, rows) {
  var sh = sheet_(name), h = headers_(sh, name), old = sh.getLastRow() - 1;
  if (old > 0) sh.getRange(2, 1, old, h.length).clearContent();
  if (!rows.length) return;
  var range = sh.getRange(2, 1, rows.length, h.length);
  range.setNumberFormat('@');  // keep "1/2 a bag", "~50", "3" as typed
  range.setValues(rows.map(function (r) { return h.map(function (c) { return c && r[c] != null ? String(r[c]) : ''; }); }));
}

function readDb_() {
  return { items: readTable_('Items'), places: readTable_('Places'), shopping: readTable_('Shopping'), loans: readTable_('Loans') };
}

function writeDirty_(db, dirty) {
  if (dirty.Items) writeTable_('Items', db.items);
  if (dirty.Places) writeTable_('Places', db.places);
  if (dirty.Shopping) writeTable_('Shopping', db.shopping);
  if (dirty.Loans) writeTable_('Loans', db.loans || []);
}

function appendLogs_(logs) {
  if (!logs || !logs.length) return;
  var sh = sheet_('Log'), h = headers_(sh, 'Log');
  var range = sh.getRange(sh.getLastRow() + 1, 1, logs.length, h.length);
  range.setNumberFormat('@');
  range.setValues(logs.map(function (r) { return h.map(function (c) { return c && r[c] != null ? String(r[c]) : ''; }); }));
}

function readLog_() {
  var sh = sheet_('Log'), h = headers_(sh, 'Log'), last = sh.getLastRow();
  if (last < 2) return [];
  var start = Math.max(2, last - LOG_ROWS_SENT + 1);
  var vals = sh.getRange(start, 1, last - start + 1, h.length).getDisplayValues();
  return vals.map(function (row) {
    var o = {};
    h.forEach(function (c, i) { if (c) o[c] = String(row[i]); });
    return o;
  });
}

function snapshot_(db) {
  return {
    items: db.items, places: db.places, shopping: db.shopping, loans: (db.loans || []).filter(function (l) { return l.status !== 'back' || l.returnedAt > daysAgo_(30); }), log: readLog_(),
    sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl(), serverTime: stamp_()
  };
}

// Optional: run once from the editor to make the tabs and grant permissions before deploying
function setup() {
  ['Items', 'Places', 'Shopping', 'Loans', 'Log'].forEach(function (n) { headers_(sheet_(n), n); });
  try { UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true }); } catch (e) {}  // asks for the "connect to websites" permission
  var first = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (first && first.getName() === 'Sheet1' && first.getLastRow() === 0) SpreadsheetApp.getActiveSpreadsheet().deleteSheet(first);
}


// ===== Shared logic: the same code runs in the page and in Code.gs =====
var CORE = (function () {
  var TABLES = {
    Items:    ['id', 'name', 'area', 'spot', 'category', 'qty', 'size', 'lowAt', 'notes', 'color', 'updatedAt', 'updatedBy'],
    Places:   ['id', 'area', 'name', 'note', 'order'],
    Shopping: ['id', 'name', 'qty', 'area', 'notes', 'link', 'price', 'status', 'addedBy', 'addedAt', 'doneAt', 'decidedBy'],
    Loans:    ['id', 'name', 'itemId', 'where', 'qty', 'n', 'who', 'at', 'status', 'returnedAt', 'returnedBy'],
    Log:      ['when', 'who', 'action', 'item', 'where', 'change', 'after', 'note', 'itemId']
  };

  function uid(p) { return p + Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }
  function str(v) { return v == null ? '' : String(v).trim(); }
  function key(s) { return str(s).toLowerCase().replace(/\s+/g, ' '); }
  function fail(msg) { var e = new Error(msg); e.userMessage = true; throw e; }

  // "12", "~50", "500+", "3 kits", "1 pack" -> number we can count up/down. "1/2 a bag", "some" -> null
  function parseQty(s) {
    s = str(s);
    var m = /^(~|≈|about\s+|approx\.?\s+)?\s*(\d+(?:\.\d+)?)(\s*\+)?(.*)$/i.exec(s);
    if (!m) return null;
    var rest = m[4] || '';
    if (/^\s*[\/.\d]/.test(rest)) return null; // fractions like 1/2
    return { n: Number(m[2]), approx: !!m[1], plus: !!m[3], rest: rest };
  }
  function formatQty(p, n) {
    n = Math.round(n * 100) / 100;
    return (p.approx ? '~' : '') + n + (p.plus ? '+' : '') + p.rest;
  }
  function stockState(item) {
    var p = parseQty(item.qty);
    if (!p) return str(item.qty) ? 'text' : 'unknown';
    if (p.n <= 0) return 'out';
    var low = parseFloat(item.lowAt);
    if (!isNaN(low) && p.n <= low) return 'low';
    return 'ok';
  }
  // How many is "a few", "about half", "~20", "10-15"? Returns {n, approx} or null.
  var WORDS = { a: 1, an: 1, one: 1, single: 1, two: 2, pair: 2, 'a pair': 2, couple: 2, 'a couple': 2, three: 3, few: 3, 'a few': 3, four: 4, five: 5, some: 4, several: 5, handful: 5, 'a handful': 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10, dozen: 12, 'a dozen': 12 };
  function estimateQty(text, cur) {
    var t = str(text).toLowerCase().replace(/[.,!]+$/, '').replace(/\s+/g, ' ');
    if (!t) return null;
    var approx = /~|≈|about|around|roughly|approx|maybe|ish|or so|-|–| to |few|couple|some|several|handful|half|quarter|bunch/.test(t);
    var have = cur && typeof cur.n === 'number' ? cur.n : null;
    if (/^(all|all of (it|them)|everything|the rest|whole (thing|box|bag|pack))$/.test(t)) return have == null ? null : { n: have, approx: false, all: true };
    var frac = /(half|quarter|third)/.exec(t);
    if (frac && !/\d/.test(t)) {
      if (have == null) return null;
      var f = frac[1] === 'half' ? 0.5 : frac[1] === 'quarter' ? 0.25 : 1 / 3;
      return { n: Math.max(1, Math.round(have * f)), approx: true };
    }
    var range = /(\d+(?:\.\d+)?)\s*(?:-|–|to|or)\s*(\d+(?:\.\d+)?)/.exec(t);
    if (range) return { n: Math.round((Number(range[1]) + Number(range[2])) / 2), approx: true };
    var num = /(\d+(?:\.\d+)?)/.exec(t);
    if (num) return { n: Number(num[1]), approx: approx };
    var w = t.replace(/^(about|around|roughly|maybe|approx\.?|just) /, '').replace(/ (or so|ish|of (them|it|those))$/, '');
    var wd = w.split(' ').slice(0, 2).join(' ');
    if (WORDS[wd] != null) return { n: WORDS[wd], approx: approx };
    if (WORDS[w.split(' ')[0]] != null) return { n: WORDS[w.split(' ')[0]], approx: approx };
    return null;
  }

  // "https://www.staples.com/carson-dellosa-rolled-scalloped-border-3-x-65-sky-blue-108533/product_24608422" -> "Carson Dellosa Rolled Scalloped Border 3 X 65 Sky Blue"
  function slugTitle(url) {
    var m = /^https?:\/\/([^\/?#]+)([^?#]*)/i.exec(str(url));
    if (!m) return '';
    var segs = m[2].split('/').map(function (x) { try { return decodeURIComponent(x); } catch (e) { return x; } });
    var best = '';
    segs.forEach(function (sg) {
      sg = sg.replace(/\.(html?|aspx?|php)$/i, '');
      if (/^(dp|gp|product|products|p|ip|item|itm|s|b|c|shop|en|us|en-us|pd)$/i.test(sg)) return;
      if (/^[A-Z0-9]{8,12}$/.test(sg) || /^product_\d+$/i.test(sg) || /^\d+$/.test(sg)) return;
      var words = sg.split(/[-_+]+/).filter(Boolean);
      if (words.length >= 2 && words.join(' ').length > best.length && /[a-z]{3}/i.test(sg)) best = words.join(' ');
    });
    best = best.replace(/(\s(a-|A-)?[0-9]{5,}|\s[0-9a-z]{0,3}[0-9]{6,}[0-9a-z]*)+$/i, '').replace(/\s+/g, ' ').trim();
    if (!best) return '';
    return best.split(' ').map(function (x) { return /^[a-z]/.test(x) ? x.charAt(0).toUpperCase() + x.slice(1) : x; }).join(' ');
  }
  function siteName(url) { var m = /^https?:\/\/(?:www\.|smile\.)?([^\/?#:]+)/i.exec(str(url)); return m ? m[1].toLowerCase() : ''; }
  function decodeEntities(s) {
    return str(s).replace(/&#(\d+);/g, function (_, d) { return String.fromCharCode(+d); }).replace(/&#x([0-9a-f]+);/gi, function (_, h) { return String.fromCharCode(parseInt(h, 16)); })
      .replace(/&quot;/g, '"').replace(/&apos;|&#39;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&nbsp;/g, ' ').replace(/&reg;/g, '®').replace(/&trade;/g, '™').replace(/&copy;/g, '©').replace(/&ndash;/g, '–').replace(/&mdash;/g, '—').replace(/&rsquo;|&lsquo;/g, "'").replace(/&rdquo;|&ldquo;/g, '"').replace(/&amp;/g, '&');
  }
  function cleanTitle(t) {
    t = decodeEntities(t).replace(/\s+/g, ' ').trim();
    t = t.replace(/^Amazon\.com\s*:\s*/i, '').replace(/\s*:\s*[^:]{0,40}(Products|Supplies|Home & Kitchen|Toys & Games|Kitchen|Electronics)\s*$/i, '');
    t = t.replace(/\s*[|–—-]\s*(Amazon(\.com)?|Staples(®)?|Target|Walmart(\.com)?|Michaels( Stores)?|Office Depot.*|OfficeMax|Costco|Etsy|Dollar Tree|Joann|Hobby Lobby|Best Buy|eBay|IKEA|Home Depot|Lowe's|Uline|Oriental Trading.*|Walgreens|CVS.*)\s*$/i, '');
    t = t.replace(/\s*[:|]\s*(Target|Walmart\.com|Staples)\s*$/i, '');
    return t.trim();
  }
  function badTitle(t) { return !t || t.length < 4 || /^(amazon\.com|robot check|access denied|just a moment|attention required|page not found|404|sorry|captcha|are you a human|pardon our interruption|forbidden|error)/i.test(t); }
  function toPrice(v) {
    if (v == null) return '';
    var m = /(\d{1,5}(?:,\d{3})*(?:\.\d{1,2})?)/.exec(String(v));
    if (!m) return '';
    var n = Number(m[1].replace(/,/g, ''));
    return n > 0 && n < 100000 ? n.toFixed(2) : '';
  }
  // Read a product page's name and price (Apps Script fetches the page; this just reads the HTML)
  function parseProductPage(html, url) {
    html = String(html || '').slice(0, 2000000);
    var title = '', price = '', m, re;
    function meta(prop) {
      var r1 = new RegExp('<meta[^>]+(?:property|name|itemprop)=["\']' + prop + '["\'][^>]*content=["\']([^"\']*)', 'i');
      var r2 = new RegExp('<meta[^>]+content=["\']([^"\']*)["\'][^>]*(?:property|name|itemprop)=["\']' + prop + '["\']', 'i');
      var x = r1.exec(html) || r2.exec(html); return x ? x[1] : '';
    }
    // JSON-LD Product
    re = /<script[^>]+application\/ld\+json[^>]*>([\s\S]*?)<\/script>/gi;
    while ((m = re.exec(html)) && !(title && price)) {
      try {
        var stack = [JSON.parse(m[1].trim())];
        while (stack.length) {
          var o = stack.shift();
          if (!o || typeof o !== 'object') continue;
          if (Array.isArray(o)) { stack = stack.concat(o); continue; }
          if (o['@graph']) stack = stack.concat(o['@graph']);
          var ty = [].concat(o['@type'] || []).join(' ');
          if (/Product/i.test(ty)) {
            if (!title && o.name) title = String(o.name);
            var offers = [].concat(o.offers || []);
            offers.forEach(function (of) {
              if (price || !of) return;
              price = toPrice(of.price || of.lowPrice || (of.priceSpecification && [].concat(of.priceSpecification)[0].price));
            });
          }
        }
      } catch (e) {}
    }
    if (!price) price = toPrice(meta('product:price:amount') || meta('og:price:amount') || meta('price') || meta('twitter:data1'));
    if (!price) { m = /itemprop=["']price["'][^>]*content=["']([\d.,]+)/i.exec(html); if (m) price = toPrice(m[1]); }
    if (!price) { m = /class=["']a-offscreen["'][^>]*>\s*\$\s*([\d,]+\.\d\d)/i.exec(html); if (m) price = toPrice(m[1]); }
    if (!price) { m = /"(?:priceAmount|currentPrice|salePrice|finalPrice|price)"\s*:\s*\{?[^{}]{0,40}?"?(\d{1,4}\.\d{2})/i.exec(html); if (m) price = toPrice(m[1]); }
    if (!title) { m = /id=["']productTitle["'][^>]*>([\s\S]*?)<\/span>/i.exec(html); if (m) title = m[1]; }
    if (!title) title = meta('og:title') || meta('twitter:title');
    if (!title) { m = /<title[^>]*>([\s\S]*?)<\/title>/i.exec(html); if (m) title = m[1]; }
    title = cleanTitle(title);
    if (badTitle(title)) title = '';
    return { title: title, price: price };
  }
  function linkInfoFromHtml(html, url) {
    var r = parseProductPage(html, url);
    var fromPage = !!r.title;
    return { title: r.title || slugTitle(url), price: r.price, site: siteName(url), fromPage: fromPage };
  }

  // Large and Small rolls of the same paper share one color
  function siblings(db, it) { return db.items.filter(function (o) { return key(o.name) === key(it.name); }); }

  function where(it) { return [str(it.area), str(it.spot)].filter(Boolean).join(' · '); }

  function findItem(db, id) {
    for (var i = 0; i < db.items.length; i++) if (db.items[i].id === id) return db.items[i];
    fail('That item is no longer in the list. It may have been removed by someone else. Refresh and try again.');
  }
  function findBy(list, id, what) {
    for (var i = 0; i < list.length; i++) if (list[i].id === id) return list[i];
    fail('That ' + what + ' is no longer in the list. Refresh and try again.');
  }
  function samePlace(db, area, name) {
    for (var i = 0; i < db.places.length; i++) {
      var pl = db.places[i];
      if (key(pl.area) === key(area) && key(pl.name) === key(name)) return pl;
    }
    return null;
  }
  function ensurePlace(db, area, name, dirty) {
    var pl = samePlace(db, area, name);
    if (pl) return pl;
    var max = 0;
    db.places.forEach(function (p) { if (key(p.area) === key(area)) max = Math.max(max, Number(p.order) || 0); });
    pl = { id: uid('p'), area: str(area), name: str(name), note: '', order: String(max + 1) };
    db.places.push(pl);
    dirty.Places = true;
    return pl;
  }
  function dupItem(db, it, exceptId) {
    for (var i = 0; i < db.items.length; i++) {
      var o = db.items[i];
      if (o.id !== exceptId && key(o.name) === key(it.name) && key(o.area) === key(it.area) && key(o.spot) === key(it.spot) && key(o.size) === key(it.size)) return o;
    }
    return null;
  }
  function cleanItem(src) {
    var it = {};
    TABLES.Items.forEach(function (k) { it[k] = str(src[k]); });
    return it;
  }
  function logLine(now, who, action, it, change, after, note) {
    return { when: now, who: str(who), action: action, item: it ? it.name + (it.size ? ' (' + it.size + ')' : '') : '', where: it ? where(it) : '', change: str(change), after: str(after), note: str(note), itemId: it ? it.id : '' };
  }

  // Old area names are moved to the new ones (Dec 2026: "Work room" became "Staff workroom")
  var AREA_RENAMES = { 'work room': 'Staff workroom', 'workroom': 'Staff workroom', 'staff work room': 'Staff workroom', 'kitchen': 'Staff kitchen' };
  // Assign ids to rows people typed straight into the sheet
  function normalize(db) {
    var changed = {};
    [['items', 'Items'], ['places', 'Places'], ['shopping', 'Shopping']].forEach(function (t) {
      (db[t[0]] || []).forEach(function (r) { var to = AREA_RENAMES[key(r.area)]; if (to && r.area !== to) { r.area = to; changed[t[1]] = true; } });
    });
    db.items = db.items.filter(function (r) { return str(r.name); });
    db.items.forEach(function (r) { if (!r.id) { r.id = uid('i'); changed.Items = true; } });
    db.places = db.places.filter(function (r) { return str(r.name); });
    db.places.forEach(function (r) { if (!r.id) { r.id = uid('p'); changed.Places = true; } });
    db.shopping = db.shopping.filter(function (r) { return str(r.name); });
    db.shopping.forEach(function (r) {
      if (!r.id) { r.id = uid('s'); changed.Shopping = true; }
      if (!r.status) { r.status = 'need'; changed.Shopping = true; }
    });
    db.loans = (db.loans || []).filter(function (r) { return str(r.name); });
    db.loans.forEach(function (r) { if (!r.id) { r.id = uid('l'); changed.Loans = true; } });
    // every item's spot exists as a place
    db.items.forEach(function (r) { if (r.spot && !samePlace(db, r.area, r.spot)) ensurePlace(db, r.area, r.spot, changed); });
    return changed;
  }

  function importInto(db, p, who, now, dirty, logs) {
    var counts = { added: 0, updated: 0, skipped: 0, places: 0, shopping: 0 }, seen = {};
    if (p.replace) { db.items = []; db.places = []; db.shopping = []; dirty.Items = dirty.Places = dirty.Shopping = true; }
    (p.places || []).forEach(function (pl) {
      if (!str(pl.name)) return;
      if (!samePlace(db, pl.area, pl.name)) { var n = ensurePlace(db, pl.area, pl.name, dirty); n.note = str(pl.note); counts.places++; }
    });
    (p.items || []).forEach(function (src) {
      var it = cleanItem(src);
      if (!it.name) return;
      if (!it.spot) it.spot = 'Unsorted';
      var before = db.places.length;
      ensurePlace(db, it.area, it.spot, dirty);
      if (db.places.length > before) counts.places++;
      var d = dupItem(db, it, null);
      if (d && seen[d.id]) {
        // listed twice in the same file (like two "Scotch Tape" rows): add the counts together
        var a = parseQty(d.qty), b = parseQty(it.qty);
        if (a && b) d.qty = formatQty(a, a.n + b.n); else if (it.qty) d.qty = [d.qty, it.qty].filter(Boolean).join(' + ');
        if (it.notes && d.notes.indexOf(it.notes) < 0) d.notes = [d.notes, it.notes].filter(Boolean).join('; ');
        dirty.Items = true; return;
      }
      if (d) {
        seen[d.id] = true;
        if (p.onDuplicate === 'skip') { counts.skipped++; return; }
        if (it.qty) d.qty = it.qty;
        if (it.notes) d.notes = it.notes;
        if (it.category) d.category = it.category;
        d.updatedAt = now; d.updatedBy = str(who);
        counts.updated++;
      } else {
        it.id = uid('i'); it.updatedAt = now; it.updatedBy = str(who);
        db.items.push(it); seen[it.id] = true;
        counts.added++;
      }
      dirty.Items = true;
    });
    (p.shopping || []).forEach(function (src) {
      if (!str(src.name)) return;
      var dupe = db.shopping.some(function (s) { return key(s.name) === key(src.name) && s.status !== 'done'; });
      if (dupe) return;
      db.shopping.push({ id: uid('s'), name: str(src.name), qty: str(src.qty), area: str(src.area), notes: str(src.notes), link: str(src.link), status: src.status === 'bought' ? 'bought' : 'need', addedBy: str(who), addedAt: now, doneAt: '' });
      counts.shopping++; dirty.Shopping = true;
    });
    var parts = [];
    if (counts.added) parts.push(counts.added + ' new');
    if (counts.updated) parts.push(counts.updated + ' updated');
    if (counts.skipped) parts.push(counts.skipped + ' skipped');
    if (counts.shopping) parts.push(counts.shopping + ' on the shopping list');
    logs.push({ when: now, who: str(who), action: p.replace ? 'replaced all' : 'imported', item: str(p.source) || 'spreadsheet', where: '', change: parts.join(', '), after: '', note: '', itemId: '' });
    return counts;
  }

  function applyOp(db, action, p, who, now) {
    var dirty = {}, logs = [], result = null, it, old, d;
    switch (action) {
      case 'saveItem': {
        var src = cleanItem(p.item || {});
        if (!src.name) fail('Give the item a name.');
        if (!src.area) fail('Pick where it is kept.');
        if (!src.spot) fail('Pick a cabinet or spot.');
        ensurePlace(db, src.area, src.spot, dirty);
        if (src.id) {
          it = findItem(db, src.id);
          d = dupItem(db, src, it.id);
          if (d) fail('"' + d.name + '" is already listed in ' + where(d) + '. Change that one instead.');
          var changes = [];
          if (where(it) !== where(src)) changes.push('moved from ' + where(it));
          if (it.qty !== src.qty) changes.push('count ' + (it.qty || '?') + ' → ' + (src.qty || '?'));
          if (it.name !== src.name) changes.push('renamed from ' + it.name);
          ['category', 'size', 'lowAt', 'notes', 'color'].forEach(function (k) { if (it[k] !== src[k]) changes.push(k === 'lowAt' ? 'low alert ' + (src.lowAt || 'off') : k + ' changed'); });
          TABLES.Items.forEach(function (k) { if (k !== 'id') it[k] = src[k]; });
          it.updatedAt = now; it.updatedBy = str(who);
          if (changes.length) logs.push(logLine(now, who, 'edited', it, changes.join('; '), it.qty, p.note));
        } else {
          d = dupItem(db, src, null);
          if (d) fail('"' + d.name + '" is already listed in ' + where(d) + '. Use + on that one instead.');
          it = src; it.id = uid('i'); it.updatedAt = now; it.updatedBy = str(who);
          db.items.push(it);
          logs.push(logLine(now, who, 'added', it, it.qty ? '+' + it.qty : 'new item', it.qty, p.note));
        }
        dirty.Items = true; result = it; break;
      }
      case 'adjust': {
        it = findItem(db, p.id);
        var q = parseQty(it.qty);
        var delta = Number(p.delta);
        if (!delta || isNaN(delta)) fail('Nothing to change.');
        if (!q) {
          if (delta > 0 && !str(it.qty)) q = { n: 0, approx: false, plus: false, rest: '' };
          else fail('"' + it.name + '" is counted as "' + it.qty + '", so it can\'t go up or down by one. Tap the count to type a new one.');
        }
        var before = q.n, next = Math.max(0, before + delta);
        it.qty = formatQty(q, next);
        it.updatedAt = now; it.updatedBy = str(who);
        var chg = delta < 0 ? '−' + Math.min(-delta, before) : '+' + delta;
        logs.push(logLine(now, who, delta < 0 ? 'took' : 'restocked', it, chg, it.qty, p.note));
        dirty.Items = true; result = it; break;
      }
      case 'setCount': {
        it = findItem(db, p.id);
        old = it.qty;
        it.qty = str(p.qty);
        if (old === it.qty) { result = it; break; }
        it.updatedAt = now; it.updatedBy = str(who);
        logs.push(logLine(now, who, 'counted', it, (old || '?') + ' → ' + (it.qty || '?'), it.qty, p.note));
        dirty.Items = true; result = it; break;
      }
      case 'deleteItem': {
        it = findItem(db, p.id);
        db.items = db.items.filter(function (x) { return x.id !== it.id; });
        logs.push(logLine(now, who, 'removed', it, 'had ' + (it.qty || '?'), '', p.note));
        dirty.Items = true; result = { id: it.id }; break;
      }
      case 'savePlace': {
        var pl = p.place || {};
        var area = str(pl.area), name = str(pl.name);
        if (!area || !name) fail('A spot needs an area and a name.');
        if (pl.id) {
          var cur = findBy(db.places, pl.id, 'spot');
          var other = samePlace(db, area, name);
          if (other && other.id !== cur.id) fail(area + ' already has a spot called "' + name + '".');
          if (key(cur.area) !== key(area) || key(cur.name) !== key(name)) {
            db.items.forEach(function (x) { if (key(x.area) === key(cur.area) && key(x.spot) === key(cur.name)) { x.area = area; x.spot = name; dirty.Items = true; } });
            logs.push({ when: now, who: str(who), action: 'spot', item: '', where: cur.area + ' · ' + cur.name, change: 'renamed to ' + area + ' · ' + name, after: '', note: '', itemId: '' });
          }
          cur.area = area; cur.name = name; cur.note = str(pl.note);
          result = cur;
        } else {
          if (samePlace(db, area, name)) fail(area + ' already has a spot called "' + name + '".');
          result = ensurePlace(db, area, name, dirty);
          result.note = str(pl.note);
          logs.push({ when: now, who: str(who), action: 'spot', item: '', where: area + ' · ' + name, change: 'new spot', after: '', note: '', itemId: '' });
        }
        dirty.Places = true; break;
      }
      case 'movePlace': {
        var mp = findBy(db.places, p.id, 'spot');
        var sib = db.places.filter(function (x) { return key(x.area) === key(mp.area); })
          .sort(function (a, b) { return (Number(a.order) || 0) - (Number(b.order) || 0); });
        var ix = sib.indexOf(mp), to = ix + (p.dir < 0 ? -1 : 1);
        if (to < 0 || to >= sib.length) { result = mp; break; }
        sib.splice(ix, 1); sib.splice(to, 0, mp);
        sib.forEach(function (x, i) { x.order = String(i + 1); });
        dirty.Places = true; result = mp; break;
      }
      case 'deletePlace': {
        var dp = findBy(db.places, p.id, 'spot');
        var n = db.items.filter(function (x) { return key(x.area) === key(dp.area) && key(x.spot) === key(dp.name); }).length;
        if (n) fail('Move or remove the ' + n + ' item' + (n === 1 ? '' : 's') + ' in ' + dp.name + ' first.');
        db.places = db.places.filter(function (x) { return x.id !== dp.id; });
        logs.push({ when: now, who: str(who), action: 'spot', item: '', where: dp.area + ' · ' + dp.name, change: 'removed spot', after: '', note: '', itemId: '' });
        dirty.Places = true; result = { id: dp.id }; break;
      }
      case 'saveNeed': {
        var s = p.need || {};
        if (!str(s.name)) fail('What needs to be bought?');
        var row;
        if (s.id) row = findBy(db.shopping, s.id, 'shopping list item');
        else {
          row = { id: uid('s'), status: 'need', addedBy: str(who), addedAt: now, doneAt: '' };
          db.shopping.push(row);
          logs.push({ when: now, who: str(who), action: 'to buy', item: str(s.name), where: str(s.area), change: str(s.qty) ? 'need ' + str(s.qty) : 'added to shopping list', after: '', note: str(s.notes), itemId: str(s.itemId) });
        }
        ['name', 'qty', 'area', 'notes', 'link', 'price'].forEach(function (k) { if (s[k] != null || !s.id) row[k] = str(s[k]); });
        if (s.addedBy != null && str(s.addedBy)) row.addedBy = str(s.addedBy);
        dirty.Shopping = true; result = row; break;
      }
      case 'needStatus': {
        var r2 = findBy(db.shopping, p.id, 'shopping list item');
        var st = ['need', 'bought', 'done'].indexOf(p.status) >= 0 ? p.status : 'need';
        if (r2.status !== st) {
          r2.status = st; r2.doneAt = st === 'need' ? '' : now;
          logs.push({ when: now, who: str(who), action: st === 'bought' ? 'bought' : st === 'done' ? 'put away' : 'to buy', item: r2.name, where: r2.area, change: st === 'need' ? 'back on the list' : '', after: '', note: '', itemId: '' });
        }
        dirty.Shopping = true; result = r2; break;
      }
      case 'deleteNeed': {
        var r3 = findBy(db.shopping, p.id, 'shopping list item');
        db.shopping = db.shopping.filter(function (x) { return x.id !== r3.id; });
        dirty.Shopping = true; result = { id: r3.id }; break;
      }
      case 'clearDone': {
        var before2 = db.shopping.length;
        db.shopping = db.shopping.filter(function (x) { return x.status !== 'done'; });
        if (db.shopping.length !== before2) dirty.Shopping = true;
        result = { removed: before2 - db.shopping.length }; break;
      }
      case 'putAway': {
        // Bought something on the shopping list: add it to an item (or make a new one) and tick it off
        var need = findBy(db.shopping, p.needId, 'shopping list item');
        var add = Number(p.addQty);
        if (p.itemId) {
          it = findItem(db, p.itemId);
          var pq = parseQty(it.qty);
          old = it.qty;
          if (add > 0) {
            if (pq) it.qty = formatQty(pq, pq.n + add);
            else if (!str(it.qty)) it.qty = String(add);
            else it.qty = str(p.newQtyText) || it.qty;
          }
          it.updatedAt = now; it.updatedBy = str(who);
          logs.push(logLine(now, who, 'restocked', it, add > 0 ? '+' + add : 'restocked', it.qty, 'from shopping list'));
        } else {
          var ni = cleanItem(p.newItem || {});
          if (!ni.name) ni.name = need.name;
          if (!ni.area || !ni.spot) fail('Pick where it goes.');
          if (!ni.qty && add > 0) ni.qty = String(add);
          ensurePlace(db, ni.area, ni.spot, dirty);
          d = dupItem(db, ni, null);
          if (d) fail('"' + d.name + '" is already in ' + where(d) + '. Pick it from the list instead.');
          ni.id = uid('i'); ni.updatedAt = now; ni.updatedBy = str(who);
          db.items.push(ni); it = ni;
          logs.push(logLine(now, who, 'added', it, it.qty ? '+' + it.qty : 'new item', it.qty, 'from shopping list'));
        }
        need.status = 'done'; need.doneAt = now;
        dirty.Items = true; dirty.Shopping = true; result = it; break;
      }
      case 'checkout': {
        // Someone takes things out of storage. Amounts can be rough ("a few", "~20", "about half").
        var lines = p.lines || [];
        if (!str(who)) fail('Type your name first.');
        if (!lines.length) fail('Pick at least one thing.');
        db.loans = db.loans || [];
        var done = [];
        lines.forEach(function (ln) {
          var item = findItem(db, ln.id);
          var cur = parseQty(item.qty);
          var est = estimateQty(ln.qty, cur);
          if (!str(ln.qty)) fail('How many ' + item.name + '?');
          var before = item.qty, chg = str(ln.qty);
          if (cur && est) {
            var left = Math.max(0, cur.n - est.n);
            cur.approx = cur.approx || est.approx;
            item.qty = formatQty(cur, left);
            chg = '−' + (est.approx ? '~' : '') + Math.min(est.n, cur.n) + (/[a-z]/i.test(str(ln.qty)) ? ' (' + str(ln.qty) + ')' : '');
          }
          item.updatedAt = now; item.updatedBy = str(who);
          logs.push(logLine(now, who, ln.back ? 'borrowed' : 'checked out', item, chg, item.qty, p.note));
          if (ln.back) {
            db.loans.push({ id: uid('l'), name: item.name + (item.size ? ' (' + item.size + ')' : ''), itemId: item.id, where: where(item), qty: str(ln.qty), n: est ? String(est.n) : '', who: str(who), at: now, status: 'out', returnedAt: '', returnedBy: '' });
            dirty.Loans = true;
          }
          done.push(item.id);
        });
        dirty.Items = true; result = { items: done }; break;
      }
      case 'returnLoan': {
        var loan = findBy(db.loans || [], p.id, 'borrowed item');
        if (loan.status === 'back') { result = loan; break; }
        loan.status = 'back'; loan.returnedAt = now; loan.returnedBy = str(who);
        var li = null;
        for (var q2 = 0; q2 < db.items.length; q2++) if (db.items[q2].id === loan.itemId) li = db.items[q2];
        if (li) {
          var lq = parseQty(li.qty), back = Number(p.n != null && p.n !== '' ? p.n : loan.n);
          if (lq && back > 0) { li.qty = formatQty(lq, lq.n + back); }
          li.updatedAt = now; li.updatedBy = str(who);
          logs.push(logLine(now, who, 'returned', li, back > 0 ? '+' + back : loan.qty, li.qty, loan.who && key(loan.who) !== key(who) ? 'borrowed by ' + loan.who : ''));
          dirty.Items = true;
        } else {
          logs.push({ when: now, who: str(who), action: 'returned', item: loan.name, where: loan.where, change: loan.qty, after: '', note: '', itemId: loan.itemId });
        }
        dirty.Loans = true; result = loan; break;
      }
      case 'request': {
        var rq = p.request || {};
        if (!str(rq.link) || !/^https?:\/\//i.test(str(rq.link))) fail('Paste a link to the item (starting with http).');
        if (!str(rq.name)) fail('What is it called?');
        if (!str(rq.qty)) fail('How many do you want?');
        if (!str(rq.who)) fail('Who is asking for it?');
        var nr = { id: uid('s'), name: str(rq.name), qty: str(rq.qty), area: str(rq.area), notes: str(rq.notes), link: str(rq.link), price: str(rq.price), status: 'requested', addedBy: str(rq.who), addedAt: now, doneAt: '', decidedBy: '' };
        db.shopping.push(nr);
        logs.push({ when: now, who: str(rq.who), action: 'requested', item: nr.name, where: nr.area, change: 'wants ' + nr.qty, after: '', note: nr.notes, itemId: str(rq.itemId) });
        dirty.Shopping = true; result = nr; break;
      }
      case 'decideRequest': {
        var dr = findBy(db.shopping, p.id, 'request');
        var ok = p.decision === 'approve';
        dr.status = ok ? 'need' : p.decision === 'reopen' ? 'requested' : 'declined';
        dr.decidedBy = p.decision === 'reopen' ? '' : str(who); dr.doneAt = p.decision === 'reopen' ? '' : now;
        if (ok) dr.doneAt = '';
        logs.push({ when: now, who: str(who), action: ok ? 'approved' : p.decision === 'reopen' ? 'requested' : 'declined', item: dr.name, where: dr.area, change: ok ? 'on the shopping list' : p.decision === 'reopen' ? 'reopened' : 'request declined', after: '', note: dr.addedBy ? 'asked by ' + dr.addedBy : '', itemId: '' });
        dirty.Shopping = true; result = dr; break;
      }
      case 'savePapers': {
        // Paper colors picked out of a photo: give existing colors their new shade, add new colors (numbered in photo order)
        var papers = p.papers || [], added = 0, recolored = 0;
        if (!papers.length) fail('No colors picked.');
        papers.forEach(function (pp) {
          var col = str(pp.color).toLowerCase();
          if (!/^#[0-9a-f]{6}$/.test(col)) fail('One of the colors is not a color.');
          if (pp.id) {
            var ex = findItem(db, pp.id);
            siblings(db, ex).forEach(function (o) { if (o.color !== col) { o.color = col; o.updatedAt = now; o.updatedBy = str(who); } });
            recolored++;
            return;
          }
          var np = cleanItem({ name: pp.name, area: pp.area || p.area, spot: pp.spot || p.spot, category: pp.category || p.category || 'Paper rolls', qty: pp.qty, size: pp.size, color: col });
          if (!np.name) fail('Every new color needs a name.');
          if (!np.area || !np.spot) fail('Pick where the paper is kept.');
          ensurePlace(db, np.area, np.spot, dirty);
          var dp = dupItem(db, np, null);
          if (dp) { siblings(db, dp).forEach(function (o) { o.color = col; }); recolored++; return; }
          np.id = uid('i'); np.updatedAt = now; np.updatedBy = str(who);
          db.items.push(np); added++;
          logs.push(logLine(now, who, 'added', np, np.qty ? '+' + np.qty : 'new color', np.qty, col + ' from ' + (str(p.source) || 'a photo')));
        });
        if (recolored) logs.push({ when: now, who: str(who), action: 'edited', item: recolored + ' paper color' + (recolored === 1 ? '' : 's'), where: '', change: 'color set from ' + (str(p.source) || 'a photo'), after: '', note: '', itemId: '' });
        dirty.Items = true; result = { added: added, recolored: recolored }; break;
      }
      case 'saveColor': {
        // One color (all its roll sizes): number, shade, name
        var ids = p.ids || [];
        if (!ids.length) fail('Nothing to change.');
        var first = findItem(db, ids[0]);
        var group = siblings(db, first);
        var c2 = str(p.color).toLowerCase();
        if (c2 && !/^#[0-9a-f]{6}$/.test(c2)) fail('That is not a color.');
        var newName = str(p.name) || first.name, ch = [];
        if (key(newName) !== key(first.name)) {
          var clash = db.items.filter(function (o) { return key(o.name) === key(newName) && group.indexOf(o) < 0; })[0];
          if (clash) fail('"' + clash.name + '" already exists.');
          ch.push('renamed from ' + first.name);
        }
        if (c2 && c2 !== str(first.color).toLowerCase()) ch.push('shade ' + (first.color || 'none') + ' → ' + c2);
        group.forEach(function (o) {
          o.name = newName;
          if (c2) o.color = c2;
          o.updatedAt = now; o.updatedBy = str(who);
        });
        if (ch.length) logs.push(logLine(now, who, 'edited', first, ch.join('; '), '', p.note));
        dirty.Items = true; result = first; break;
      }
      case 'note': {
        // A change made somewhere else (the front desk site) that should still show in this log
        logs.push({ when: now, who: str(who), action: str(p.logAction) || 'edited', item: str(p.item), where: str(p.where), change: str(p.change), after: str(p.after), note: str(p.note), itemId: str(p.itemId) });
        result = {}; break;
      }
      case 'removeItems': {
        var rm = {}; (p.ids || []).forEach(function (x) { rm[x] = true; });
        var n0 = db.items.length;
        db.items = db.items.filter(function (x) { return !rm[x.id]; });
        if (db.items.length !== n0) { dirty.Items = true; logs.push({ when: now, who: str(who), action: 'removed', item: (n0 - db.items.length) + ' items', where: str(p.where), change: str(p.why) || 'removed', after: '', note: '', itemId: '' }); }
        result = { removed: n0 - db.items.length }; break;
      }
      case 'import': {
        result = importInto(db, p, who, now, dirty, logs);
        break;
      }
      default: fail('Unknown action: ' + action);
    }
    return { result: result, dirty: dirty, logs: logs };
  }

  function sortPlaces(places, areaOrder) {
    return places.slice().sort(function (a, b) {
      var ia = areaOrder.indexOf(a.area), ib = areaOrder.indexOf(b.area);
      if (ia < 0) ia = 99; if (ib < 0) ib = 99;
      if (ia !== ib) return ia - ib;
      if (a.area !== b.area) return a.area < b.area ? -1 : 1;
      return (Number(a.order) || 0) - (Number(b.order) || 0);
    });
  }

  function CORE_KEYNUM(t) { return /^\s*\d+(\.\d+)?\s*$/.test(str(t)); }
  return { TABLES: TABLES, applyOp: applyOp, estimateQty: estimateQty, slugTitle: slugTitle, siteName: siteName, linkInfoFromHtml: linkInfoFromHtml, parseProductPage: parseProductPage, normalize: normalize, parseQty: parseQty, formatQty: formatQty, stockState: stockState, where: where, key: key, uid: uid, sortPlaces: sortPlaces };
})();
