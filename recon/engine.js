/* X Consultants bank reconciliation engine.
   Runs entirely in the browser. No network calls, no storage of file contents.
   Exposes window.ReconEngine (and module.exports under Node for tests). */
(function (root) {
  'use strict';

  var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

  /* ---------- dates: stored as integer day numbers (days since 1970-01-01, UTC) ---------- */
  function dayNum(y, m, d) {
    if (!(y >= 1900 && y <= 2200 && m >= 1 && m <= 12 && d >= 1 && d <= 31)) return null;
    var t = Date.UTC(y, m - 1, d), dt = new Date(t);
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null; /* 31/02 etc. */
    return Math.round(t / 86400000);
  }
  function fromDay(n) { var d = new Date(n * 86400000); return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate() }; }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function fmtDate(n) { if (n == null) return ''; var p = fromDay(n); return pad(p.d) + '/' + pad(p.m) + '/' + p.y; }
  function fmtDateWords(n) { if (n == null) return ''; var p = fromDay(n); return p.d + ' ' + MONTHS[p.m - 1] + ' ' + p.y; }
  function year2(y) { return y < 50 ? 2000 + y : (y < 100 ? 1900 + y : y); }

  /* Split a raw date into numeric parts. Returns {a,b,c,iso} or {serial} or null. */
  function dateParts(raw) {
    if (raw == null) return null;
    if (typeof raw === 'number') return { serial: raw };
    if (raw instanceof Date && !isNaN(raw)) return { jsdate: raw };
    var s = String(raw).trim();
    if (!s) return null;
    if (/^\d{5}(\.\d+)?$/.test(s)) return { serial: parseFloat(s) };            /* Excel serial as text */
    var m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})(?:[T\s].*)?$/);   /* ISO */
    if (m) return { iso: true, y: +m[1], m: +m[2], d: +m[3] };
    m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2}|\d{4})(?:\s.*)?$/);     /* dd/mm/yy(yy) or mm/dd */
    if (m) return { a: +m[1], b: +m[2], y: year2(+m[3]) };
    m = s.match(/^(\d{1,2})[\s-]([A-Za-z]{3,9})[\s-](\d{2}|\d{4})$/);           /* 1 Nov 2026, 01-Nov-26 */
    if (m) {
      var mi = MONTHS.findIndex(function (x) { return x.toLowerCase().indexOf(m[2].toLowerCase().slice(0, 3)) === 0; });
      if (mi >= 0) return { iso: true, y: year2(+m[3]), m: mi + 1, d: +m[1] };
    }
    return null;
  }
  function excelSerialToDay(serial) {
    /* Excel day 25569 = 1970-01-01 (1900 date system, includes the 1900 leap-year bug). */
    var n = Math.floor(serial) - 25569;
    return (n > -25000 && n < 120000) ? n : null;
  }
  /* fmt: 'uk' | 'us' | 'iso' | 'auto' (auto must be resolved with detectDateFormat first) */
  function parseDate(raw, fmt) {
    var p = dateParts(raw);
    if (!p) return null;
    if (p.serial != null) return excelSerialToDay(p.serial);
    if (p.jsdate) return dayNum(p.jsdate.getFullYear(), p.jsdate.getMonth() + 1, p.jsdate.getDate());
    if (p.iso) return dayNum(p.y, p.m, p.d);
    if (fmt === 'iso') return null;
    if (fmt === 'us') return dayNum(p.y, p.a, p.b);
    return dayNum(p.y, p.b, p.a); /* UK default */
  }
  /* Unambiguous evidence only. Returns {fmt, ambiguous, reason}. */
  function detectDateFormat(raws) {
    var dmy = 0, mdy = 0, iso = 0, amb = 0;
    raws.forEach(function (r) {
      var p = dateParts(r);
      if (!p) return;
      if (p.iso || p.serial != null || p.jsdate) { iso++; return; }
      if (p.a > 12 && p.b <= 12) dmy++;
      else if (p.b > 12 && p.a <= 12) mdy++;
      else amb++;
    });
    if (dmy && !mdy) return { fmt: 'uk', ambiguous: false, reason: 'Found a first number above 12, so dates are DD/MM/YYYY.' };
    if (mdy && !dmy) return { fmt: 'us', ambiguous: false, reason: 'Found a second number above 12, so dates are MM/DD/YYYY.' };
    if (dmy && mdy) return { fmt: 'uk', ambiguous: true, reason: 'Dates are inconsistent (some look DD/MM, some MM/DD). Using UK DD/MM/YYYY — check the preview.' };
    if (iso && !amb) return { fmt: 'iso', ambiguous: false, reason: 'Dates are in YYYY-MM-DD or Excel date format.' };
    return { fmt: 'uk', ambiguous: amb > 0, reason: amb ? 'All dates could be read either way (both numbers 12 or below), so we used UK DD/MM/YYYY.' : '' };
  }

  /* ---------- amounts: integer pence ---------- */
  function parseAmount(raw) {
    if (raw == null) return null;
    if (typeof raw === 'number') return isFinite(raw) ? Math.round(raw * 100) : null;
    var s = String(raw).trim();
    if (s === '') return 0;  /* blank cell = zero (used for money in / out pairs) */
    var neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/[£$€\s,]/g, '').replace(/^GBP|GBP$/i, '');
    if (/-$/.test(s)) { neg = !neg; s = s.slice(0, -1); }
    if (/^-/.test(s)) { neg = !neg; s = s.slice(1); }
    if (/^\+/.test(s)) s = s.slice(1);
    if (!/^\d+(\.\d+)?$|^\.\d+$/.test(s)) return null;
    var v = Math.round(parseFloat(s) * 100);
    return neg ? -v : v;
  }
  function money(p) {
    var neg = p < 0, a = Math.abs(p);
    var s = '£' + Math.floor(a / 100).toLocaleString('en-GB') + '.' + pad(a % 100);
    return neg ? '−' + s : s;
  }

  /* ---------- column detection ---------- */
  var HDR = {
    date: /^(transaction\s*)?date$|^(posting|value|trans(action)?)\s*date$|^date\s*(posted|of transaction)$|^dt$/i,
    desc: /^(description|details|narrative|memo|particulars|transaction|payee|name|reference description|transaction description)$/i,
    amount: /^(amount|value|amount\s*\(£\)|amount\s*gbp|net amount|gbp)$/i,
    moneyIn: /^(money\s*in|paid\s*in|in|receipts?|deposits?)$/i,
    moneyOut: /^(money\s*out|paid\s*out|out|payments?|withdrawals?)$/i,
    ref: /^(ref|reference|ref\.?|cheque\s*no\.?|doc(ument)?\s*no\.?|transaction\s*id|id)$/i
  };
  /* side 'A' (bank statement): Debit = money out, Credit = money in.
     side 'B' (cashbook / ledger): Debit = money in, Credit = money out. */
  function detectColumns(headers, side) {
    var map = { date: -1, desc: -1, amount: -1, moneyIn: -1, moneyOut: -1, ref: -1 };
    headers.forEach(function (h, i) {
      var t = String(h == null ? '' : h).trim();
      Object.keys(HDR).forEach(function (k) { if (map[k] < 0 && HDR[k].test(t)) map[k] = i; });
      var dr = /^(debit|dr|debit\s*amount|debits)$/i.test(t), cr = /^(credit|cr|credit\s*amount|credits)$/i.test(t);
      if (dr) { if (side === 'B') { if (map.moneyIn < 0) map.moneyIn = i; } else if (map.moneyOut < 0) map.moneyOut = i; }
      if (cr) { if (side === 'B') { if (map.moneyOut < 0) map.moneyOut = i; } else if (map.moneyIn < 0) map.moneyIn = i; }
    });
    if (map.desc < 0) headers.forEach(function (h, i) { if (map.desc < 0 && /desc|detail|narr|memo/i.test(String(h))) map.desc = i; });
    if (map.date < 0) headers.forEach(function (h, i) { if (map.date < 0 && /date/i.test(String(h))) map.date = i; });
    if (map.amount >= 0) { map.moneyIn = -1; map.moneyOut = -1; }
    return map;
  }

  /* ---------- CSV ---------- */
  function parseCSV(text) {
    text = String(text).replace(/^\uFEFF/, '');
    var delim = ',';
    var first = text.split(/\r?\n/)[0] || '';
    if ((first.match(/;/g) || []).length > (first.match(/,/g) || []).length) delim = ';';
    if ((first.match(/\t/g) || []).length > (first.match(new RegExp(delim, 'g')) || []).length) delim = '\t';
    var rows = [], row = [], f = '', q = false;
    for (var i = 0; i < text.length; i++) {
      var c = text[i];
      if (q) {
        if (c === '"') { if (text[i + 1] === '"') { f += '"'; i++; } else q = false; }
        else f += c;
      } else if (c === '"') q = true;
      else if (c === delim) { row.push(f); f = ''; }
      else if (c === '\n' || c === '\r') {
        if (c === '\r' && text[i + 1] === '\n') i++;
        row.push(f); f = ''; rows.push(row); row = [];
      } else f += c;
    }
    if (f !== '' || row.length) { row.push(f); rows.push(row); }
    return rows.filter(function (r) { return r.some(function (x) { return String(x).trim() !== ''; }); });
  }
  /* Find the header row: first row (within 15) that maps a date and an amount column. */
  function findHeader(rows, side) {
    for (var i = 0; i < Math.min(15, rows.length); i++) {
      var m = detectColumns(rows[i], side);
      if (m.date >= 0 && (m.amount >= 0 || m.moneyIn >= 0 || m.moneyOut >= 0)) return i;
    }
    return 0;
  }

  /* Build normalised rows from a table + mapping. side: 'A' | 'B' */
  function normalise(table, opt) {
    /* opt: {headerRow, map, dateFmt, sign:'neg'|'pos', side} */
    var out = [], bad = [];
    for (var r = opt.headerRow + 1; r < table.length; r++) {
      var row = table[r];
      if (!row || !row.some(function (x) { return String(x == null ? '' : x).trim() !== ''; })) continue;
      var m = opt.map;
      var rawDate = m.date >= 0 ? row[m.date] : '';
      var date = parseDate(rawDate, opt.dateFmt);
      var amt = null, rawAmt;
      if (m.amount >= 0) { rawAmt = row[m.amount]; amt = parseAmount(rawAmt); if (String(rawAmt == null ? '' : rawAmt).trim() === '') amt = null; }
      else {
        var ri = m.moneyIn >= 0 ? row[m.moneyIn] : '', ro = m.moneyOut >= 0 ? row[m.moneyOut] : '';
        rawAmt = (ri === '' || ri == null ? '' : 'in ' + ri) + (ro === '' || ro == null ? '' : ' out ' + ro);
        var pi = parseAmount(ri), po = parseAmount(ro);
        if (pi === null || po === null || (String(ri == null ? '' : ri).trim() === '' && String(ro == null ? '' : ro).trim() === '')) amt = null;
        else amt = Math.abs(pi) - Math.abs(po);
      }
      if (amt !== null && m.amount >= 0 && opt.sign === 'pos') amt = -amt;
      var desc = m.desc >= 0 ? String(row[m.desc] == null ? '' : row[m.desc]).trim() : '';
      var ref = m.ref >= 0 ? String(row[m.ref] == null ? '' : row[m.ref]).trim() : '';
      var rowNo = r + 1; /* spreadsheet row number, header included */
      if (date === null || amt === null) {
        bad.push({ side: opt.side, row: rowNo, rawDate: rawDate == null ? '' : String(rawDate), rawAmount: rawAmt == null ? '' : String(rawAmt), desc: desc,
          problem: date === null && amt === null ? 'Date and amount not readable' : (date === null ? 'Date not readable or not a real calendar date' : 'Amount not readable') });
        continue;
      }
      out.push({ id: opt.side + rowNo, side: opt.side, row: rowNo, date: date, rawDate: rawDate, desc: desc, ref: ref, amt: amt });
    }
    return { rows: out, bad: bad };
  }

  /* ---------- text similarity (ranking only, never the sole basis for a match) ---------- */
  var STOP = { payment: 1, receipt: 1, the: 1, ltd: 1, limited: 1, to: 1, from: 1, ref: 1, and: 1 };
  function tokens(s) { return String(s || '').toLowerCase().split(/[^a-z0-9]+/).filter(function (t) { return t && !STOP[t]; }); }
  function similarity(a, b) {
    var ta = tokens(a), tb = tokens(b);
    if (!ta.length || !tb.length) return 0;
    var set = {}; ta.forEach(function (t) { set[t] = 1; });
    var hit = 0; tb.forEach(function (t) { if (set[t]) hit++; });
    return hit / Math.max(ta.length, tb.length);
  }
  function refMatch(a, b) { return a.ref && b.ref && a.ref.replace(/\s/g, '').toLowerCase() === b.ref.replace(/\s/g, '').toLowerCase(); }

  function dayWord(n) { return n === 1 ? '1 day' : n + ' days'; }
  function pairKey(aIds, bIds) { return aIds.slice().sort().join(',') + '|' + bIds.slice().sort().join(','); }

  /* ---------- the matcher ----------
     settings: {window, tol}
     decisions: {manual:[{a:[ids],b:[ids],kind,diff}], rejected:{key:1}, broken:{key:1}} */
  function reconcile(A, B, settings, decisions) {
    var win = Math.max(0, Math.min(31, settings.window | 0)), tol = Math.max(0, settings.tol | 0);
    decisions = decisions || { manual: [], rejected: {}, broken: {} };
    var used = {}, matches = [], suggestions = [], dropped = [];
    var byId = {}; A.concat(B).forEach(function (r) { byId[r.id] = r; });

    /* 1. manual decisions first (kept if their rows still exist) */
    decisions.manual.forEach(function (d) {
      var ok = d.a.concat(d.b).every(function (id) { return byId[id] && !used[id]; });
      if (!ok) { dropped.push(d); return; }
      d.a.concat(d.b).forEach(function (id) { used[id] = 1; });
      var ra = d.a.map(function (i) { return byId[i]; }), rb = d.b.map(function (i) { return byId[i]; });
      matches.push(makeMatch(ra, rb, d.kind === 'manual' ? 'Manual' : 'Confirmed', d.kind === 'manual' ? 'Matched by you' + (sum(ra) !== sum(rb) ? ' — amounts differ by ' + money(sum(ra) - sum(rb)) : '') : 'Confirmed by you', d.kind));
    });
    function sum(rs) { return rs.reduce(function (t, r) { return t + r.amt; }, 0); }
    function free(r) { return !used[r.id]; }
    function amtOk(x, y) { return Math.abs(x - y) <= tol; }
    function blocked(aIds, bIds) { var k = pairKey(aIds, bIds); return decisions.rejected[k] || decisions.broken[k]; }

    /* amount index: sorted arrays + binary search, so 10,000-row files stay fast */
    function index(rows) { return rows.slice().sort(function (x, y) { return x.amt - y.amt; }); }
    function near(ix, amt) {
      var lo = 0, hi = ix.length;
      while (lo < hi) { var mid = (lo + hi) >> 1; if (ix[mid].amt < amt - tol) lo = mid + 1; else hi = mid; }
      var out = [];
      for (var i = lo; i < ix.length && ix[i].amt <= amt + tol; i++) out.push(ix[i]);
      return out;
    }
    var IXA = index(A), IXB = index(B);
    /* 2. exact: same amount (within tolerance), same date */
    A.filter(free).forEach(function (a) {
      var c = near(IXB, a.amt).filter(function (b) { return free(b) && b.date === a.date && !blocked([a.id], [b.id]); });
      if (!c.length) return;
      c.sort(function (x, y) { return (refMatch(a, y) - refMatch(a, x)) || (similarity(a.desc, y.desc) - similarity(a.desc, x.desc)) || (x.row - y.row); });
      var b = c[0];
      used[a.id] = used[b.id] = 1;
      var r = refMatch(a, b) ? 'Same amount, reference and date' : 'Same amount, same date';
      matches.push(makeMatch([a], [b], 'High', r, 'auto'));
    });

    /* 3. date-window 1:1 candidates */
    function cands(a) {
      return near(IXB, a.amt).filter(function (b) { return free(b) && Math.abs(b.date - a.date) <= win && !blocked([a.id], [b.id]); });
    }
    function candsOfB(b) {
      return near(IXA, b.amt).filter(function (a) { return free(a) && Math.abs(b.date - a.date) <= win && !blocked([a.id], [b.id]); });
    }
    /* auto only when unambiguous AND the reference agrees (amount + window alone is suggested, not auto) */
    A.filter(free).forEach(function (a) {
      var c = cands(a);
      if (c.length !== 1) return;
      var b = c[0];
      if (candsOfB(b).length !== 1 || !refMatch(a, b)) return;
      used[a.id] = used[b.id] = 1;
      matches.push(makeMatch([a], [b], 'High', 'Same amount and reference, ' + dayWord(Math.abs(b.date - a.date)) + ' apart', 'auto'));
    });

    /* 4. groups: one row = 2..5 rows on the other side, same sign, dates within the window */
    var byDate = { A: {}, B: {} };
    B.forEach(function (r) { if (free(r)) (byDate.A[r.date] = byDate.A[r.date] || []).push(r); });
    A.forEach(function (r) { if (free(r)) (byDate.B[r.date] = byDate.B[r.date] || []).push(r); });
    groupPass(A, B, 'A');
    groupPass(B, A, 'B');
    function groupPass(ONE, MANY, oneSide) {
      ONE.filter(free).forEach(function (o) {
        if (!o.amt) return;
        var pool = [];
        for (var dd = o.date - win; dd <= o.date + win; dd++) (byDate[oneSide][dd] || []).forEach(function (m) { if (free(m) && m.amt && (m.amt > 0) === (o.amt > 0) && Math.abs(m.amt) <= Math.abs(o.amt) + tol) pool.push(m); });
        if (pool.length < 2) return;
        pool.sort(function (x, y) { return Math.abs(x.date - o.date) - Math.abs(y.date - o.date); });
        if (pool.length > 18) pool = pool.slice(0, 18);
        var found = [], limit = 2;
        (function search(start, pick, total) {
          if (found.length >= limit) return;
          if (pick.length >= 2 && amtOk(total, o.amt)) { found.push(pick.slice()); return; }
          if (pick.length === 5) return;
          for (var i = start; i < pool.length; i++) { pick.push(pool[i]); search(i + 1, pick, total + pool[i].amt); pick.pop(); if (found.length >= limit) return; }
        })(0, [], 0);
        if (!found.length) return;
        var g = found[0];
        var aRows = oneSide === 'A' ? [o] : g, bRows = oneSide === 'A' ? g : [o];
        if (blocked(aRows.map(id), bRows.map(id))) return;
        var sameDay = g.every(function (m) { return m.date === o.date; });
        var reason = (oneSide === 'A' ? 'One bank line = ' + g.length + ' book entries' : 'One book entry = ' + g.length + ' bank lines') + ' adding to the same total' + (sameDay ? ', same date' : '');
        if (found.length === 1) {
          aRows.concat(bRows).forEach(function (r) { used[r.id] = 1; });
          matches.push(makeMatch(aRows, bRows, sameDay ? 'High' : 'Medium', reason, 'auto'));
        } else {
          suggestions.push(makeMatch(aRows, bRows, 'Low', reason + ' (more than one combination adds up — check it)', 'suggested'));
        }
      });
    }
    function id(r) { return r.id; }

    /* 5. suggestions: remaining same-amount pairs inside the window */
    var taken = {};
    A.filter(free).forEach(function (a) {
      var c = cands(a).filter(function (b) { return !taken[b.id]; });
      if (!c.length) return;
      c.sort(function (x, y) { return (Math.abs(x.date - a.date) - Math.abs(y.date - a.date)) || (similarity(a.desc, y.desc) - similarity(a.desc, x.desc)); });
      var b = c[0], gap = Math.abs(b.date - a.date);
      var sim = similarity(a.desc, b.desc) >= 0.5 || refMatch(a, b);
      var conf = gap <= 1 ? 'Medium' : (gap <= 3 ? 'Low' : 'Low');
      if (sim && conf === 'Low') conf = 'Medium';
      if (sim && gap <= 1 && c.length === 1) conf = 'High';
      var reason = 'Same amount, ' + (gap === 0 ? 'same date' : dayWord(gap) + ' apart') + (refMatch(a, b) ? ', same reference' : '') + (c.length > 1 || candsOfB(b).length > 1 ? ' — ' + Math.max(c.length, candsOfB(b).length) + ' possible partners, check which is right' : '');
      taken[b.id] = 1;
      suggestions.push(makeMatch([a], [b], conf, reason, 'suggested'));
    });

    var sugIds = {}; suggestions.forEach(function (s) { s.a.concat(s.b).forEach(function (r) { sugIds[r.id] = 1; }); });
    var unA = A.filter(function (r) { return free(r) && !sugIds[r.id]; });
    var unB = B.filter(function (r) { return free(r) && !sugIds[r.id]; });
    matches.forEach(function (m, i) { m.group = 'M' + (i + 1); });
    suggestions.forEach(function (m, i) { m.group = 'S' + (i + 1); });
    return { matches: matches, suggestions: suggestions, unA: unA, unB: unB, dropped: dropped };
  }
  function makeMatch(aRows, bRows, conf, reason, kind) {
    var ta = aRows.reduce(function (t, r) { return t + r.amt; }, 0), tb = bRows.reduce(function (t, r) { return t + r.amt; }, 0);
    return { a: aRows, b: bRows, totalA: ta, totalB: tb, diff: ta - tb, confidence: conf, reason: reason, kind: kind,
      key: pairKey(aRows.map(function (r) { return r.id; }), bRows.map(function (r) { return r.id; })) };
  }

  /* ---------- totals, proof and adjusted balances ---------- */
  function totals(rows, bad) {
    var inn = 0, out = 0;
    rows.forEach(function (r) { if (r.amt > 0) inn += r.amt; else out += -r.amt; });
    return { read: rows.length, excluded: bad.length, moneyIn: inn, moneyOut: out, net: inn - out };
  }
  function sumAmt(rs) { return rs.reduce(function (t, r) { return t + r.amt; }, 0); }
  function proof(A, B, badA, badB, res, opening) {
    var tA = totals(A, badA), tB = totals(B, badB);
    var diff = tA.net - tB.net;
    var UA = sumAmt(res.unA), UB = sumAmt(res.unB);
    var SA = 0, SB = 0; res.suggestions.forEach(function (s) { SA += s.totalA; SB += s.totalB; });
    var MD = 0; res.matches.forEach(function (m) { MD += m.diff; });
    var check = (UA - UB) + (SA - SB) + MD;
    var out = { A: tA, B: tB, diff: diff, UA: UA, UB: UB, SA: SA, SB: SB, MD: MD, agrees: check === diff };
    if (opening && (opening.A !== null || opening.B !== null)) {
      var oA = opening.A || 0, oB = opening.B || 0;
      var cA = oA + tA.net, cB = oB + tB.net;
      var adjA = cA + UB + SB, adjB = cB + UA + SA;
      out.balances = { openA: oA, openB: oB, closeA: cA, closeB: cB, adjA: adjA, adjB: adjB, agree: adjA - adjB + MD === 0, gap: adjA - adjB + MD };
    }
    out.items = {
      inTransit: res.unB.filter(function (r) { return r.amt > 0; }),
      unpresented: res.unB.filter(function (r) { return r.amt < 0; }),
      bankOnly: res.unA,
      pending: res.suggestions
    };
    return out;
  }
  function duplicates(rows) {
    var seen = {}, out = [];
    rows.forEach(function (r) {
      var k = r.date + '|' + r.amt + '|' + r.desc.toLowerCase();
      (seen[k] = seen[k] || []).push(r);
    });
    Object.keys(seen).forEach(function (k) { if (seen[k].length > 1) out.push(seen[k]); });
    return out;
  }

  var api = { parseDate: parseDate, detectDateFormat: detectDateFormat, parseAmount: parseAmount, money: money, fmtDate: fmtDate, fmtDateWords: fmtDateWords,
    detectColumns: detectColumns, parseCSV: parseCSV, findHeader: findHeader, normalise: normalise, reconcile: reconcile, proof: proof, duplicates: duplicates,
    pairKey: pairKey, similarity: similarity, dayNum: dayNum };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ReconEngine = api;
})(this);
