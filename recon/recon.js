/* X Consultants bank reconciliation tool — UI.
   PRIVACY: file contents are read with FileReader and kept in memory only.
   Nothing from a file (rows, amounts, descriptions, file names) is sent over the
   network, written to analytics, cookies or localStorage. Only column mapping
   and settings are remembered (localStorage key xc-recon-settings). */
(function () {
  'use strict';
  var E = window.ReconEngine;
  var EMBED = !!window.RECON_EMBED;
  var MAX_ROWS = 10000; /* [OWNER TO CONFIRM: row limit] tested at 10,000 rows per file */
  var WA_BASE = 'https://wa.me/447737347412?text=';
  var WA_MSG = 'Hi X Consultants, I used your reconciliation tool and need help with my unmatched items';
  var SUPA_URL = 'https://cxgmjncyvhldvbylzfxl.supabase.co';
  var SUPA_KEY = 'sb_publishable_n73WgbrjmjUWP6Cp_BsgOw_SKee7PlR';
  var LS = 'xc-recon-settings';
  var app = document.getElementById('rcApp');
  if (!app || !E) return;

  var MODES = {
    bank: { name: 'Bank vs cashbook', help: 'Match your bank statement to your cashbook or accounting records — the standard month-end bank reconciliation.', A: 'Source A — Bank statement', B: 'Source B — Cashbook / ledger', signB: 'neg' },
    ledger: { name: 'Ledger vs ledger', help: 'Compare two listings of the same account, e.g. a sales ledger against a customer statement.', A: 'Source A — Ledger 1', B: 'Source B — Ledger 2', signB: 'neg' },
    ic: { name: 'Intercompany', help: 'Match one company’s balance with another group company — the other side normally shows amounts with the opposite sign.', A: 'Source A — Company A ledger', B: 'Source B — Company B ledger', signB: 'pos' },
    vat: { name: 'VAT / control account', help: 'Tie a control account (e.g. VAT or suppliers control) back to the supporting listing.', A: 'Source A — Control account', B: 'Source B — Supporting listing', signB: 'neg' }
  };
  var FIELDS = [['date', 'Date'], ['desc', 'Description'], ['amount', 'Amount (single signed column)'], ['moneyIn', 'Money in / Debit'], ['moneyOut', 'Money out / Credit'], ['ref', 'Reference']];

  var S = blankState();
  function blankState() {
    var saved = loadSaved();
    return {
      mode: saved.mode || 'bank', window: saved.window != null ? saved.window : 5, tol: saved.tol || 0,
      files: { A: null, B: null }, decisions: { manual: [], rejected: {}, broken: {} }, undo: [],
      sample: false, ran: false, result: null, proof: null, sel: { A: {}, B: {} }, opening: { A: null, B: null }, msg: '', confirmReset: false, pendingManual: false
    };
  }
  function loadSaved() { try { return JSON.parse(localStorage.getItem(LS) || '{}') || {}; } catch (e) { return {}; } }
  function save() {
    try {
      var d = loadSaved(); d.mode = S.mode; d.window = S.window; d.tol = S.tol; d.maps = d.maps || {};
      ['A', 'B'].forEach(function (k) { var f = S.files[k]; if (f && !S.sample) d.maps[k + ':' + f.sig] = { map: f.map, dateFmt: f.dateFmtSel, sign: f.sign }; });
      localStorage.setItem(LS, JSON.stringify(d));
    } catch (e) { }
  }
  function ev(name, params) { try { if (!EMBED && window.gtag) window.gtag('event', name, params || {}); } catch (e) { } }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  var M = E.money;
  function amtCell(p) { return '<td class="num amt' + (p < 0 ? ' neg' : '') + '">' + M(p) + '</td>'; }

  /* ---------- file loading ---------- */
  function readFile(side, file) {
    var name = file.name || 'file', ext = (name.split('.').pop() || '').toLowerCase();
    S.files[side] = { name: name, loading: true };
    render();
    if (['csv', 'xlsx', 'xls', 'txt'].indexOf(ext) < 0) return fileError(side, name, 'This file type (.' + esc(ext) + ') is not supported. Please upload a .csv, .xlsx or .xls file — most banks and accounting packages can export one.');
    var fr = new FileReader();
    fr.onerror = function () { fileError(side, name, 'We could not open this file. It may be damaged or still downloading — try exporting it again.'); };
    if (ext === 'csv' || ext === 'txt') {
      fr.onload = function () { gotTable(side, name, E.parseCSV(fr.result)); };
      fr.readAsText(file);
    } else {
      fr.onload = function () {
        loadXLSX(function (ok) {
          if (!ok) return fileError(side, name, 'The Excel reader did not load. Check your connection and try again, or save the file as CSV.');
          try {
            var wb = window.XLSX.read(fr.result, { type: 'array', cellDates: false });
            var ws = wb.Sheets[wb.SheetNames[0]];
            var t = window.XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
            gotTable(side, name, t);
          } catch (e) { fileError(side, name, 'We could not read this Excel file. If it is password-protected, remove the password or save it as CSV.'); }
        });
      };
      fr.readAsArrayBuffer(file);
    }
  }
  var xlsxState = 0, xlsxWait = [];
  function loadXLSX(cb) {
    if (window.XLSX) return cb(true);
    xlsxWait.push(cb);
    if (xlsxState) return;
    xlsxState = 1;
    var s = document.createElement('script'); s.src = '/recon/xlsx.full.min.js';
    s.onload = function () { xlsxWait.splice(0).forEach(function (f) { f(true); }); };
    s.onerror = function () { xlsxState = 0; xlsxWait.splice(0).forEach(function (f) { f(false); }); };
    document.head.appendChild(s);
  }
  function fileError(side, name, msg) { S.files[side] = { name: name, error: msg }; render(); }
  function gotTable(side, name, table) {
    table = (table || []).filter(function (r) { return r && r.some(function (x) { return String(x == null ? '' : x).trim() !== ''; }); });
    if (!table.length) return fileError(side, name, 'This file is empty. Export the statement again with at least one transaction.');
    if (table.length - 1 > MAX_ROWS) return fileError(side, name, 'This file has ' + (table.length - 1).toLocaleString('en-GB') + ' rows. The tool handles up to ' + MAX_ROWS.toLocaleString('en-GB') + ' rows per file — split it by month and reconcile each part.');
    var hr = E.findHeader(table, side);
    var headers = table[hr].map(function (h, i) { var t = String(h == null ? '' : h).trim(); return t || ('Column ' + (i + 1)); });
    var map = E.detectColumns(headers, side);
    var sig = headers.join('|').toLowerCase();
    var saved = (loadSaved().maps || {})[side + ':' + sig];
    var f = { name: name, table: table, headerRow: hr, headers: headers, map: map, sig: sig, dateFmtSel: 'uk', sign: side === 'B' ? MODES[S.mode].signB : 'neg' };
    if (saved) { f.map = saved.map; f.dateFmtSel = saved.dateFmt || 'uk'; f.sign = saved.sign || f.sign; f.restored = true; }
    if (map.date < 0 && map.amount < 0 && map.moneyIn < 0 && map.moneyOut < 0 && !saved) f.warn = 'We could not recognise the column headings. Choose which column holds the date and the amount below.';
    S.files[side] = f;
    S.decisions = { manual: [], rejected: {}, broken: {} }; S.undo = []; S.ran = false; S.result = null;
    prepare(side);
    if (S.files.A && S.files.A.rows && S.files.B && S.files.B.rows && !S.sample) run();
    else render();
  }
  function prepare(side, prevPreview) {
    var f = S.files[side];
    if (!f || !f.table) return;
    var raws = f.map.date >= 0 ? f.table.slice(f.headerRow + 1).map(function (r) { return r[f.map.date]; }) : [];
    f.detected = E.detectDateFormat(raws);
    f.dateFmt = f.dateFmtSel === 'auto' ? f.detected.fmt : f.dateFmtSel;
    var hasAmt = f.map.amount >= 0 || f.map.moneyIn >= 0 || f.map.moneyOut >= 0;
    f.ready = f.map.date >= 0 && hasAmt;
    if (!f.ready) { f.rows = null; f.bad = []; return; }
    var n = E.normalise(f.table, { headerRow: f.headerRow, map: f.map, dateFmt: f.dateFmt, sign: f.sign, side: side });
    f.rows = n.rows; f.bad = n.bad;
    if (!n.rows.length) f.warn = 'No rows could be read with this mapping. Check the date and amount columns below.';
    else if (f.warn && /could not recognise/.test(f.warn)) f.warn = '';
    if (prevPreview && prevPreview !== previewSig(f)) f.dateNotice = true;
  }
  function previewSig(f) { return (f.rows || []).slice(0, 5).map(function (r) { return r.date; }).join(','); }

  /* ---------- sample data (spec 7.2 / 7.3) ---------- */
  var SAMPLE_A = 'Date,Description,Amount\n01/11/2026,Customer payment A,1000.00\n02/11/2026,Supplier payment,-250.50\n03/11/2026,Customer payment B,500.00\n04/11/2026,Bank charge,-15.00\n05/11/2026,Customer payment C,750.25';
  var SAMPLE_B = 'Date,Description,Amount\n01/11/2026,Customer A receipt,1000.00\n02/11/2026,Supplier,-250.50\n04/11/2026,Customer B receipt,500.00\n05/11/2026,Customer C receipt,750.25\n06/11/2026,Unmatched receipt,99.99';
  function loadSample() {
    S = blankState(); S.mode = 'bank'; S.window = 5; S.tol = 0; S.sample = true;
    S.files.A = null; S.files.B = null;
    gotTable('A', 'sample-bank-statement.csv', E.parseCSV(SAMPLE_A));
    gotTable('B', 'sample-cashbook.csv', E.parseCSV(SAMPLE_B));
    ['A', 'B'].forEach(function (k) { var f = S.files[k]; f.map = E.detectColumns(f.headers, k); f.dateFmtSel = 'uk'; f.sign = 'neg'; f.restored = false; prepare(k); });
    ev('recon_sample_run');
    run();
  }

  /* ---------- run ---------- */
  function run() {
    var A = S.files.A, B = S.files.B;
    if (!(A && A.rows && B && B.rows)) { render(); return; }
    var big = A.rows.length + B.rows.length > 4000;
    if (big) { S.busy = true; render(); }
    setTimeout(function () {
      var res = E.reconcile(A.rows, B.rows, { window: S.window, tol: S.tol }, S.decisions);
      S.result = res;
      S.proof = E.proof(A.rows, B.rows, A.bad, B.bad, res, S.opening);
      S.dropMsg = res.dropped.length ? res.dropped.length + ' of your earlier manual decisions no longer applied (their rows changed) and were dropped.' : '';
      if (res.dropped.length) { S.decisions.manual = S.decisions.manual.filter(function (d) { return res.dropped.indexOf(d) < 0; }); }
      var first = !S.ran;
      S.ran = true; S.busy = false; S.sel = { A: {}, B: {} }; S.pendingManual = false;
      save();
      render();
      if (first) ev('recon_complete', { mode: S.mode, sample: S.sample ? 'yes' : 'no' });
    }, big ? 30 : 0);
  }
  function decide(label, fn) {
    S.undo.push({ label: label, d: JSON.parse(JSON.stringify(S.decisions)) });
    if (S.undo.length > 25) S.undo.shift();
    fn(S.decisions);
    run();
    announce(label + ' — totals updated.');
  }
  function announce(t) { var l = document.getElementById('rcLive'); if (l) { l.textContent = ''; setTimeout(function () { l.textContent = t; }, 30); } }
  function ids(rs) { return rs.map(function (r) { return r.id; }); }

  /* ---------- render ---------- */
  function render() {
    var h = '';
    h += '<div class="app-bar"><button type="button" class="btn btn-primary" data-act="sample">Try it with sample data</button>' +
      '<span class="sp"></span>' +
      ((S.files.A || S.files.B) ? '<button type="button" class="btn btn-ghost btn-sm" data-act="reset">' + (S.confirmReset ? 'Click again to clear everything' : 'Start over') + '</button>' : '') + '</div>';
    h += '<fieldset class="modes"><legend>Matching mode</legend>' + Object.keys(MODES).map(function (k) {
      return '<div class="mode"><input type="radio" name="rcMode" id="m_' + k + '" value="' + k + '"' + (S.mode === k ? ' checked' : '') + '><label for="m_' + k + '">' + MODES[k].name + (k === 'bank' ? ' (default)' : '') + '</label></div>';
    }).join('') + '</fieldset><p class="mode-help">' + MODES[S.mode].help + '</p>';
    h += '<div class="srcs">' + srcBox('A') + srcBox('B') + '</div>';
    h += '<div class="settings"><div class="fld"><label for="rcWin">Date window (days)</label><input id="rcWin" type="number" min="0" max="31" value="' + S.window + '"><small>Matches can be this many days apart (0–31).</small></div>' +
      '<div class="fld"><label for="rcTol">Amount tolerance (pence)</label><input id="rcTol" type="number" min="0" max="10000" value="' + S.tol + '"><small>0 = amounts must match exactly.</small></div>' +
      ((S.files.A && S.files.A.ready && S.files.B && S.files.B.ready) ? '<button type="button" class="btn btn-primary" data-act="run">' + (S.ran ? 'Re-run reconciliation' : 'Reconcile now') + '</button>' : '') + '</div>';
    var A = S.files.A, B = S.files.B;
    var hasA = !!(A && A.rows), hasB = !!(B && B.rows);
    if (hasA !== hasB) h += '<p class="guide">Now upload your second file to reconcile.</p>';
    if (S.busy) h += '<p class="busy" role="status">Matching… large files can take a few seconds.</p>';
    if (S.ran && S.result) h += results();
    app.innerHTML = h;
    bind();
    updateMBar();
  }
  function srcBox(side) {
    var f = S.files[side], lab = MODES[S.mode][side];
    var h = '<section class="src" aria-labelledby="h' + side + '"><h2 id="h' + side + '">' + lab + '</h2>';
    if (!f || f.error || f.loading) {
      h += '<label class="drop" data-drop="' + side + '"><input type="file" accept=".csv,.xlsx,.xls,text/csv" data-file="' + side + '"><b>' + (f && f.loading ? 'Reading ' + esc(f.name) + '…' : 'Drop your file here or click to browse') + '</b><small>CSV, Excel .xlsx or .xls · up to ' + MAX_ROWS.toLocaleString('en-GB') + ' rows</small></label>';
      if (f && f.error) h += '<p class="err" role="alert"><b>' + esc(f.name) + ':</b> ' + f.error + '</p>';
      return h + '</section>';
    }
    h += '<div class="file-tag"><span><b>' + esc(f.name) + '</b> · ' + (f.table.length - f.headerRow - 1).toLocaleString('en-GB') + ' data rows detected</span>' +
      '<span><label class="btn btn-ghost btn-sm" style="position:relative">Replace<input type="file" accept=".csv,.xlsx,.xls,text/csv" data-file="' + side + '" class="sr-only"></label> <button type="button" class="btn btn-ghost btn-sm" data-act="remove" data-side="' + side + '">Remove</button></span></div>';
    if (f.restored) h += '<p class="note note-ok">We reused the column mapping you chose last time for this layout. Check it below.</p>';
    if (f.warn) h += '<p class="note" role="alert">' + f.warn + '</p>';
    h += '<div class="map"><div class="map-grid">' + FIELDS.map(function (fd) {
      var cur = f.map[fd[0]];
      return '<div class="fld"><label for="map_' + side + '_' + fd[0] + '">' + fd[1] + '</label><select id="map_' + side + '_' + fd[0] + '" data-map="' + side + '" data-f="' + fd[0] + '"><option value="-1">— not used —</option>' +
        f.headers.map(function (hd, i) { return '<option value="' + i + '"' + (cur === i ? ' selected' : '') + '>' + esc(hd) + '</option>'; }).join('') + '</select></div>';
    }).join('') + '</div>';
    if (!(f.map.amount >= 0 || f.map.moneyIn >= 0 || f.map.moneyOut >= 0)) h += '<p class="note">Map either <b>Amount</b> or the <b>Money in / Money out</b> pair before reconciling.</p>';
    if (f.map.date < 0) h += '<p class="note">Map the <b>Date</b> column before reconciling.</p>';
    h += '<div class="map-grid" style="margin-top:8px"><div class="fld"><label for="df_' + side + '">Date format</label><select id="df_' + side + '" data-df="' + side + '">' +
      [['uk', 'UK — DD/MM/YYYY (default)'], ['us', 'US — MM/DD/YYYY'], ['iso', 'ISO — YYYY-MM-DD'], ['auto', 'Auto-detect']].map(function (o) { return '<option value="' + o[0] + '"' + (f.dateFmtSel === o[0] ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') + '</select></div>' +
      '<div class="fld"><label for="ob_' + side + '">Opening balance (optional)</label><input id="ob_' + side + '" type="text" inputmode="decimal" data-ob="' + side + '" value="' + (S.opening[side] != null ? (S.opening[side] / 100).toFixed(2) : '') + '" placeholder="e.g. 1250.00"></div></div>';
    if (f.dateFmtSel === 'auto' && f.detected) h += '<p class="note' + (f.detected.ambiguous ? '' : ' note-ok') + '">' + esc(f.detected.reason || 'Format detected.') + '</p>';
    else if (f.detected && f.detected.ambiguous && f.dateFmtSel === 'uk') h += '<p class="note note-ok">All dates could be read either way, so we used UK DD/MM/YYYY.</p>';
    if (f.dateNotice) h += '<p class="note" role="status">Date format changed — check the preview dates look right.</p>';
    if (f.map.amount >= 0) h += '<fieldset class="signs"><legend>Amount sign</legend>' +
      '<label><input type="radio" name="sg_' + side + '" value="neg" data-sign="' + side + '"' + (f.sign === 'neg' ? ' checked' : '') + '> Amounts: money out is negative (bank statement style)</label>' +
      '<label><input type="radio" name="sg_' + side + '" value="pos" data-sign="' + side + '"' + (f.sign === 'pos' ? ' checked' : '') + '> Amounts: money out is positive (ledger style) — we flip the signs</label></fieldset>';
    else if (f.map.moneyIn >= 0 || f.map.moneyOut >= 0) h += '<p class="note note-ok">Money in / out columns: money in counts as positive and money out as negative. A blank cell counts as zero.</p>';
    if (f.rows && f.rows.length) {
      h += '<div class="prev"><table><caption class="sr-only">Preview of the first rows of ' + esc(f.name) + '</caption><thead><tr><th scope="col">Date in file</th><th scope="col">Read as</th><th scope="col">Description</th><th scope="col" class="num">Amount</th></tr></thead><tbody>' +
        f.rows.slice(0, 5).map(function (r) { return '<tr><td>' + esc(r.rawDate) + '</td><td>' + E.fmtDateWords(r.date) + '</td><td>' + esc(r.desc) + '</td>' + amtCell(r.amt) + '</tr>'; }).join('') + '</tbody></table></div>';
    }
    if (f.bad && f.bad.length) h += '<p class="note" role="alert">' + f.bad.length + ' row' + (f.bad.length === 1 ? '' : 's') + ' could not be read and ' + (f.bad.length === 1 ? 'is' : 'are') + ' excluded from totals — see “Rows we could not read” below the results.</p>';
    return h + '</div></section>';
  }

  function results() {
    var r = S.result, p = S.proof, A = S.files.A, B = S.files.B, h = '<div class="results">';
    if (S.sample) h += '<p class="sample-label">Sample data — upload your own files to reconcile for real.</p>';
    if (S.dropMsg) h += '<p class="note" role="status">' + S.dropMsg + '</p>';
    var mA = 0, mTot = 0; r.matches.forEach(function (m) { mA += m.a.length; mTot += m.totalA; });
    var nA = A.rows.length;
    h += '<p class="headline">' + mA + ' of ' + nA + ' ' + (S.mode === 'bank' ? 'bank lines' : 'Source A lines') + ' matched' + (r.suggestions.length ? ' · ' + r.suggestions.length + ' suggested match' + (r.suggestions.length === 1 ? '' : 'es') + ' to check' : '') + '.</p>';
    h += '<div class="cards">' +
      card('Matched', r.matches.length + ' match' + (r.matches.length === 1 ? '' : 'es'), M(mTot) + ' matched in Source A', 'st-ok', 'Matched') +
      card('Suggested matches', String(r.suggestions.length), r.suggestions.length ? 'Confirm or reject below' : 'Nothing to check', r.suggestions.length ? 'st-warn' : '', r.suggestions.length ? 'Needs review' : 'None') +
      card('Unmatched in Source A', String(r.unA.length), M(p.UA), r.unA.length ? 'st-warn' : 'st-ok', r.unA.length ? 'Unmatched' : 'All matched') +
      card('Unmatched in Source B', String(r.unB.length), M(p.UB), r.unB.length ? 'st-warn' : 'st-ok', r.unB.length ? 'Unmatched' : 'All matched') +
      card('Difference', M(p.diff), 'Source A net − Source B net', p.diff ? 'st-bad' : 'st-ok', p.diff ? 'Difference' : 'Balanced') + '</div>';
    /* proof */
    h += '<div class="proof"><h2>Source totals and proof</h2><div class="tbl" style="overflow-x:auto"><table><thead><tr><th scope="col">Source</th><th scope="col" class="num">Rows read</th><th scope="col" class="num">Excluded (unreadable)</th><th scope="col" class="num">Money in</th><th scope="col" class="num">Money out</th><th scope="col" class="num">Net total</th></tr></thead><tbody>' +
      ['A', 'B'].map(function (k) { var t = p[k]; return '<tr><th scope="row">' + MODES[S.mode][k] + '</th><td class="num">' + t.read + '</td><td class="num">' + t.excluded + '</td><td class="num">' + M(t.moneyIn) + '</td><td class="num">−' + M(t.moneyOut).replace('−', '') + '</td>' + amtCell(t.net) + '</tr>'; }).join('') + '</tbody></table></div>';
    h += '<p class="eq">Source A net ' + M(p.A.net) + ' − Source B net ' + M(p.B.net) + ' = difference <b>' + M(p.diff) + '</b></p>';
    var parts = 'Unmatched A (' + M(p.UA) + ') − unmatched B (' + M(p.UB) + ')';
    var val = p.UA - p.UB;
    var sugNote = '';
    if (p.SA !== p.SB) { parts += ' + suggested A (' + M(p.SA) + ') − suggested B (' + M(p.SB) + ')'; val += p.SA - p.SB; }
    else if (p.SA || p.SB) sugNote = ' <span style="color:var(--muted)">(suggested matches net to £0.00 until you confirm or reject them)</span>';
    if (p.MD) { parts += ' + differences on manual matches (' + M(p.MD) + ')'; val += p.MD; }
    h += '<p class="eq">' + parts + ' = ' + M(val) + ' ' + (p.agrees ? '<b class="okt">✓ agrees</b>' : '<b class="badt">✗ does not agree — please contact us</b>') + sugNote + '</p>';
    h += '<div class="adj"><h3 style="font-size:16px;margin:12px 0 4px">Adjusting items</h3>' +
      itemList('Receipts in the books, not yet on the bank statement (deposits in transit)', p.items.inTransit) +
      itemList('Payments in the books, not yet cleared (unpresented payments)', p.items.unpresented) +
      itemList('Bank-only items not yet in the books (e.g. bank charges, interest)', p.items.bankOnly) +
      (p.items.pending.length ? '<p><b>Pending suggested matches</b> (treated as unmatched until you confirm):</p><ul>' + p.items.pending.map(function (s) { return '<li>' + M(s.totalA) + ' (A) / ' + M(s.totalB) + ' (B) — ' + esc(s.reason) + '</li>'; }).join('') + '</ul>' : '') + '</div>';
    if (p.balances) {
      var b = p.balances;
      h += '<h3 style="font-size:16px;margin:12px 0 4px">Adjusted balances</h3><div style="overflow-x:auto"><table><tbody>' +
        '<tr><th scope="row">Source A: opening ' + M(b.openA) + ' + net ' + M(p.A.net) + '</th><td class="num">Closing ' + M(b.closeA) + '</td></tr>' +
        '<tr><th scope="row">Source B: opening ' + M(b.openB) + ' + net ' + M(p.B.net) + '</th><td class="num">Closing ' + M(b.closeB) + '</td></tr>' +
        '<tr><th scope="row">Source A closing + unmatched B items' + (p.SB ? ' + pending B' : '') + '</th><td class="num">Adjusted ' + M(b.adjA) + '</td></tr>' +
        '<tr><th scope="row">Source B closing + unmatched A items' + (p.SA ? ' + pending A' : '') + '</th><td class="num">Adjusted ' + M(b.adjB) + '</td></tr></tbody></table></div>' +
        '<p class="eq">' + (b.agree ? '<b class="okt">✓ The adjusted balances agree to the penny.</b>' : '<b class="badt">✗ The adjusted balances differ by ' + M(b.gap) + '.</b> Check the opening balances and any unreadable rows.') + '</p>';
    } else h += '<p style="font-size:13.5px;color:var(--muted)">Add opening balances above each file to see closing and adjusted balances.</p>';
    h += '</div>';
    /* undo */
    h += '<div class="undo-row">' + (S.undo.length ? '<button type="button" class="btn btn-ghost btn-sm" data-act="undo">Undo: ' + esc(S.undo[S.undo.length - 1].label) + '</button>' : '') + '</div>';
    /* tables in order */
    if (r.suggestions.length) h += sec('Suggested matches', 'Check each one: confirm it if it is the same transaction, or reject it.', ['Confidence', 'Reason', 'Source', 'Date', 'Description', 'Amount', 'Action'], r.suggestions.map(function (s, i) { return groupRows(s, 'Suggested', 'warn', '<button type="button" class="btn btn-primary btn-sm" data-act="confirm" data-i="' + i + '">Confirm match</button><button type="button" class="btn btn-ghost btn-sm" data-act="reject" data-i="' + i + '">Reject</button>'); }).join(''));
    h += sec('Matched', '', ['Confidence', 'Reason', 'Source', 'Date', 'Description', 'Amount', 'Action'], r.matches.length ? r.matches.map(function (m, i) { return groupRows(m, 'Matched', 'ok', '<button type="button" class="btn btn-ghost btn-sm" data-act="unmatch" data-i="' + i + '">Unmatch</button>'); }).join('') : '<tr><td colspan="7">No matches yet.</td></tr>');
    h += unmatchedSec('A', r.unA) + unmatchedSec('B', r.unB);
    h += manualBar();
    var bad = (A.bad || []).concat(B.bad || []);
    if (bad.length) h += sec('Rows we could not read', bad.length + ' row' + (bad.length === 1 ? ' was' : 's were') + ' excluded from all totals. Fix them in your file and upload it again.', ['Status', 'Source', 'Row', 'Date in file', 'Amount in file', 'Problem'], bad.map(function (x) { return '<tr><td><span class="state bad">Unreadable</span></td><td>' + x.side + '</td><td>' + x.row + '</td><td>' + esc(x.rawDate) + '</td><td>' + esc(x.rawAmount) + '</td><td>' + esc(x.problem) + '</td></tr>'; }).join(''));
    var dups = E.duplicates(A.rows).map(function (g) { return ['A', g]; }).concat(E.duplicates(B.rows).map(function (g) { return ['B', g]; }));
    if (dups.length) h += sec('Possible duplicates', 'The same date, amount and description appear more than once in one file. They are kept — check they are not double entries.', ['Status', 'Source', 'Rows', 'Date', 'Description', 'Amount'], dups.map(function (d) { var g = d[1]; return '<tr><td><span class="state warn">Possible duplicate</span></td><td>' + d[0] + '</td><td>' + g.map(function (x) { return x.row; }).join(', ') + '</td><td>' + E.fmtDate(g[0].date) + '</td><td>' + esc(g[0].desc) + '</td>' + amtCell(g[0].amt) + '</tr>'; }).join(''));
    /* exports */
    h += '<div class="exports"><button type="button" class="btn btn-ghost" data-act="csv">Download CSV (free)</button><button type="button" class="btn btn-ghost" data-act="xlsx">Download Excel report</button><button type="button" class="btn btn-ghost" data-act="pdf">Download PDF now</button></div>';
    h += leadCapture() + segCTA();
    h += '<div class="help-row"><a class="btn btn-wa" target="_blank" rel="noopener" data-cta="recon-wa" href="' + WA_BASE + encodeURIComponent(WA_MSG) + '">WhatsApp us about unmatched items</a><a class="btn btn-ghost" href="tel:+447737347412" data-cta="recon-call">Call 07737 347412</a></div>';
    return h + '</div>';
  }
  function card(k, v, s, cls, state) { return '<div class="card ' + cls + '"><div class="k">' + k + '</div><div class="v">' + v + '</div><div class="s">' + s + '</div><div class="s"><span class="state ' + (cls === 'st-ok' ? 'ok' : cls === 'st-bad' ? 'bad' : 'warn') + '">' + state + '</span></div></div>'; }
  function itemList(title, rows) { return rows.length ? '<p><b>' + title + ':</b></p><ul>' + rows.map(function (x) { return '<li>' + E.fmtDate(x.date) + ' ' + esc(x.desc) + ' ' + M(x.amt) + '</li>'; }).join('') + '</ul>' : '<p><b>' + title + ':</b> none</p>'; }
  function sec(title, intro, cols, body) {
    return '<section class="res-sec" aria-label="' + esc(title) + '"><h2>' + title + '</h2>' + (intro ? '<p style="color:var(--muted);font-size:14px;margin:-4px 0 8px">' + intro + '</p>' : '') +
      '<div class="tbl"><table><thead><tr>' + cols.map(function (c) { return '<th scope="col"' + (c === 'Amount' ? ' class="num"' : '') + '>' + c + '</th>'; }).join('') + '</tr></thead><tbody>' + body + '</tbody></table></div></section>';
  }
  function groupRows(m, label, st, actions) {
    var rows = m.a.map(function (x) { return ['A', x]; }).concat(m.b.map(function (x) { return ['B', x]; }));
    return rows.map(function (rw, i) {
      var x = rw[1], last = i === rows.length - 1;
      return '<tr class="' + (last ? 'grp-end' : 'grp') + '">' +
        (i === 0 ? '<td rowspan="' + rows.length + '"><span class="state ' + st + '">' + label + '</span><br><span class="conf">' + m.confidence + ' confidence</span><br><small>' + m.group + '</small></td><td rowspan="' + rows.length + '">' + esc(m.reason) + (m.diff ? '<br><b class="neg">Difference ' + M(m.diff) + '</b>' : '') + (rows.length > 2 ? '<br><small>Group total A ' + M(m.totalA) + ' · B ' + M(m.totalB) + '</small>' : '') + '</td>' : '') +
        '<td>' + rw[0] + ' · row ' + x.row + '</td><td>' + E.fmtDate(x.date) + '</td><td>' + esc(x.desc) + (x.ref ? '<br><small>Ref ' + esc(x.ref) + '</small>' : '') + '</td>' + amtCell(x.amt) +
        (i === 0 ? '<td rowspan="' + rows.length + '"><div class="acts">' + actions + '</div></td>' : '') + '</tr>';
    }).join('');
  }
  function unmatchedSec(side, rows) {
    var title = 'Unmatched — ' + (side === 'A' ? 'Source A' : 'Source B');
    return sec(title, rows.length ? 'Tick rows on both sides to match them yourself.' : '', ['Select', 'Status', 'Date', 'Description', 'Reference', 'Amount'], rows.length ? rows.map(function (x) {
      return '<tr><td><input type="checkbox" class="chk" data-sel="' + side + '" data-id="' + x.id + '"' + (S.sel[side][x.id] ? ' checked' : '') + ' aria-label="Select ' + esc(x.desc) + ' ' + M(x.amt) + '"></td><td><span class="state warn">Unmatched</span></td><td>' + E.fmtDate(x.date) + '</td><td>' + esc(x.desc) + '</td><td>' + esc(x.ref) + '</td>' + amtCell(x.amt) + '</tr>';
    }).join('') : '<tr><td colspan="6">None — everything in this source is matched or suggested.</td></tr>');
  }
  function selRows(side) { var all = side === 'A' ? S.result.unA : S.result.unB; return all.filter(function (x) { return S.sel[side][x.id]; }); }
  function manualBar() {
    var a = selRows('A'), b = selRows('B');
    if (!a.length && !b.length) return '';
    var ta = a.reduce(function (t, x) { return t + x.amt; }, 0), tb = b.reduce(function (t, x) { return t + x.amt; }, 0), d = ta - tb;
    var okSel = a.length >= 1 && b.length >= 1, agree = Math.abs(d) <= S.tol, group = a.length > 1 || b.length > 1;
    var btn = '';
    if (okSel && agree) btn = '<button type="button" class="btn btn-primary btn-sm" data-act="manual">Match selected</button>';
    else if (okSel && !group) btn = S.pendingManual ? '<button type="button" class="btn btn-primary btn-sm" data-act="manual">Yes, match anyway with a ' + M(d) + ' difference</button>' : '<button type="button" class="btn btn-ghost btn-sm" data-act="manualask">Match selected…</button>';
    return '<div class="mbar" role="status">Selected A: ' + a.length + ' (' + M(ta) + ') · B: ' + b.length + ' (' + M(tb) + ') · Remaining difference <b' + (agree ? '' : ' class="neg"') + '>' + M(d) + '</b> ' + btn +
      (okSel && !agree ? '<span style="color:var(--warn)">' + (group ? 'Group totals must agree before matching.' : 'Amounts differ beyond your tolerance.') + '</span>' : '') +
      (!okSel ? '<span style="color:var(--muted)">Select at least one row on each side.</span>' : '') + '</div>';
  }
  function leadCapture() {
    if (EMBED) return '<div class="lead-cap"><h2>Email me the full Excel + PDF report</h2><p>Open the full tool on xconsultants.co.uk to request the formatted report.</p><a class="btn btn-primary" target="_blank" rel="noopener" href="https://xconsultants.co.uk/tools/reconciliation?utm_source=embed&amp;utm_medium=widget&amp;utm_campaign=reconciliation">Open the full tool</a></div>';
    return '<section class="lead-cap" id="rcLead" aria-labelledby="leadH"><h2 id="leadH">Email me the full Excel + PDF report</h2>' +
      '<p>We\'ll email your formatted reconciliation report — matched, unmatched and the difference explained. Your files were processed in your browser and were not uploaded.</p>' +
      '<form id="leadForm" novalidate><div class="fld"><label for="ldEmail">Email address (required)</label><input id="ldEmail" type="email" autocomplete="email" required></div>' +
      '<div class="fld"><label for="ldName">First name (optional)</label><input id="ldName" type="text" autocomplete="given-name"></div>' +
      '<button type="submit" class="btn btn-primary">Email my report</button>' +
      '<label class="consent"><input type="checkbox" id="ldMkt"> Also send me deadline reminders and tax tips. Unsubscribe anytime.</label>' +
      '<p class="form-msg" id="ldMsg" role="status" aria-live="polite"></p>' +
      '<p class="fine">We use your email address to send this report. Reminders and tax tips only if you tick the box. Only your email, name and consent are sent — no file contents. <a href="/privacy">Privacy notice</a>.</p></form></section>';
  }
  function segCTA() {
    var p = S.proof, r = S.result, unN = r.unA.length + r.unB.length, unTot = Math.abs(p.UA) + Math.abs(p.UB);
    var hi = (unN >= 10 || unTot > 100000) ? 'a' : (Date.now() < Date.UTC(2027, 1, 1) ? 'c' : 'b');
    function opt(k, tag, text, href, btn) { return '<div class="seg-opt' + (hi === k ? ' hi' : '') + '">' + (hi === k ? '<span class="tag">Most relevant to your result</span>' : '') + '<p>' + text + '</p><a class="btn ' + (hi === k ? 'btn-primary' : 'btn-ghost') + ' btn-sm" href="' + href + '" data-cta="recon-seg-' + k + '">' + btn + '</a></div>'; }
    return '<section class="seg" aria-labelledby="segH"><h2 id="segH">Need a hand with what’s left?</h2><div class="seg-grid">' +
      opt('a', '', 'Lots unmatched? Bookkeeping clean-up — we sort the backlog and reconcile it for you. Fixed quote before we start.<!-- [OWNER TO CONFIRM: from-price or "fixed quote before we start"] -->', '/contact?service=Bookkeeping#book', 'Get a clean-up quote') +
      opt('b', '', 'MTD quarterly filing is coming — monthly bookkeeping package so every quarter is already reconciled.<!-- [OWNER TO CONFIRM: from-price per month] -->', '/contact?service=MTD%20%2F%20monthly%20bookkeeping#book', 'Ask about monthly bookkeeping') +
      opt('c', '', 'Self Assessment due? We prepare, check and file it for £149 fixed fee. Deadline 31 January 2027 for 2025/26.<!-- [OWNER TO CONFIRM: including VAT / plus VAT] -->', '/contact?service=Self%20Assessment#book', 'Book my £149 return') +
      '</div></section>';
  }

  /* ---------- events ---------- */
  function bind() {
    app.querySelectorAll('[data-file]').forEach(function (inp) { inp.addEventListener('change', function () { if (inp.files && inp.files[0]) { S.sample = false; readFile(inp.dataset.file, inp.files[0]); } }); });
    app.querySelectorAll('[data-drop]').forEach(function (z) {
      ['dragenter', 'dragover'].forEach(function (t) { z.addEventListener(t, function (e) { e.preventDefault(); z.classList.add('over'); }); });
      ['dragleave', 'drop'].forEach(function (t) { z.addEventListener(t, function (e) { e.preventDefault(); z.classList.remove('over'); }); });
      z.addEventListener('drop', function (e) { var f = e.dataTransfer && e.dataTransfer.files[0]; if (f) { S.sample = false; readFile(z.dataset.drop, f); } });
    });
    app.querySelectorAll('input[name=rcMode]').forEach(function (r) { r.addEventListener('change', function () { S.mode = r.value; if (S.files.B && S.files.B.table && S.files.B.map.amount >= 0) { S.files.B.sign = MODES[S.mode].signB; prepare('B'); } save(); if (S.ran) run(); else render(); }); });
    app.querySelectorAll('[data-map]').forEach(function (sel) { sel.addEventListener('change', function () { var f = S.files[sel.dataset.map]; f.map[sel.dataset.f] = +sel.value; if (sel.dataset.f === 'amount' && +sel.value >= 0) { f.map.moneyIn = -1; f.map.moneyOut = -1; } if ((sel.dataset.f === 'moneyIn' || sel.dataset.f === 'moneyOut') && +sel.value >= 0) f.map.amount = -1; f.restored = false; var pv = previewSig(f); prepare(sel.dataset.map, pv); save(); if (S.ran) run(); else render(); }); });
    app.querySelectorAll('[data-df]').forEach(function (sel) { sel.addEventListener('change', function () { var f = S.files[sel.dataset.df]; var pv = previewSig(f); f.dateFmtSel = sel.value; f.dateNotice = false; prepare(sel.dataset.df, pv); save(); if (S.ran) run(); else render(); }); });
    app.querySelectorAll('[data-sign]').forEach(function (r) { r.addEventListener('change', function () { var f = S.files[r.dataset.sign]; f.sign = r.value; prepare(r.dataset.sign); save(); if (S.ran) run(); else render(); }); });
    app.querySelectorAll('[data-ob]').forEach(function (inp) { inp.addEventListener('change', function () { var v = inp.value.trim(); S.opening[inp.dataset.ob] = v === '' ? null : E.parseAmount(v); if (S.ran) run(); }); });
    var w = document.getElementById('rcWin'), t = document.getElementById('rcTol');
    if (w) w.addEventListener('change', function () { S.window = Math.max(0, Math.min(31, parseInt(w.value, 10) || 0)); save(); if (S.ran) run(); else render(); });
    if (t) t.addEventListener('change', function () { S.tol = Math.max(0, Math.min(10000, parseInt(t.value, 10) || 0)); save(); if (S.ran) run(); else render(); });
    app.querySelectorAll('[data-sel]').forEach(function (c) { c.addEventListener('change', function () { var m = S.sel[c.dataset.sel]; if (c.checked) m[c.dataset.id] = 1; else delete m[c.dataset.id]; S.pendingManual = false; refreshBar(); }); });
    app.querySelectorAll('[data-act]').forEach(function (b) { b.addEventListener('click', function () { act(b.dataset.act, b); }); });
    var lf = document.getElementById('leadForm'); if (lf) lf.addEventListener('submit', submitLead);
  }
  function refreshBar() {
    var old = app.querySelector('.mbar'), html = manualBar();
    var holder = document.createElement('div'); holder.innerHTML = html;
    var nb = holder.firstChild;
    var anchor = app.querySelectorAll('.res-sec');
    if (old) { if (nb) old.replaceWith(nb); else old.remove(); }
    else if (nb) { var unB = [].filter.call(anchor, function (s) { return /Source B/.test(s.getAttribute('aria-label')); })[0]; if (unB) unB.after(nb); }
    app.querySelectorAll('.mbar [data-act]').forEach(function (b) { b.addEventListener('click', function () { act(b.dataset.act, b); }); });
  }
  function act(a, el) {
    var r = S.result;
    if (a === 'sample') return loadSample();
    if (a === 'reset') { if (!S.confirmReset) { S.confirmReset = true; render(); setTimeout(function () { if (S.confirmReset) { S.confirmReset = false; render(); } }, 5000); return; } try { var d = loadSaved(); delete d.maps; localStorage.setItem(LS, JSON.stringify({})); } catch (e) { } S = blankState(); S.mode = 'bank'; S.window = 5; S.tol = 0; render(); announce('Cleared. Upload two files or try the sample.'); return; }
    if (a === 'remove') { S.files[el.dataset.side] = null; S.ran = false; S.result = null; S.decisions = { manual: [], rejected: {}, broken: {} }; S.undo = []; S.sample = false; render(); return; }
    if (a === 'run') return run();
    if (a === 'confirm') { var s = r.suggestions[+el.dataset.i]; return decide('confirm match ' + M(s.totalA), function (d) { d.manual.push({ a: ids(s.a), b: ids(s.b), kind: 'confirmed' }); }); }
    if (a === 'reject') { var s2 = r.suggestions[+el.dataset.i]; return decide('reject suggestion ' + M(s2.totalA), function (d) { d.rejected[s2.key] = 1; }); }
    if (a === 'unmatch') {
      var m = r.matches[+el.dataset.i];
      return decide('unmatch ' + M(m.totalA), function (d) {
        var k = m.key, found = false;
        d.manual = d.manual.filter(function (x) { var same = E.pairKey(x.a, x.b) === k; if (same) found = true; return !same; });
        if (!found) d.broken[k] = 1;
      });
    }
    if (a === 'manualask') { S.pendingManual = true; refreshBar(); return; }
    if (a === 'manual') {
      var sa = selRows('A'), sb = selRows('B');
      var tot = sa.reduce(function (t, x) { return t + x.amt; }, 0);
      return decide('manual match ' + M(tot), function (d) { d.manual.push({ a: ids(sa), b: ids(sb), kind: 'manual' }); });
    }
    if (a === 'undo') { var u = S.undo.pop(); if (u) { S.decisions = u.d; run(); announce('Undone: ' + u.label + '.'); } return; }
    if (a === 'csv') return exportCSV();
    if (a === 'xlsx') return exportXLSX();
    if (a === 'pdf') return exportPDF();
  }

  /* ---------- exports ---------- */
  function today() { var d = new Date(); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
  function todayUK() { return new Date().toLocaleDateString('en-GB'); }
  function allRows() {
    var r = S.result, out = [];
    r.matches.forEach(function (m) { m.a.concat(m.b).forEach(function (x) { out.push({ status: m.kind === 'manual' ? 'Matched (manual)' : 'Matched', group: m.group, conf: m.confidence, reason: m.reason + (m.diff ? ' (difference ' + M(m.diff) + ')' : ''), x: x }); }); });
    r.suggestions.forEach(function (m) { m.a.concat(m.b).forEach(function (x) { out.push({ status: 'Suggested', group: m.group, conf: m.confidence, reason: m.reason, x: x }); }); });
    r.unA.forEach(function (x) { out.push({ status: 'Unmatched A', group: '', conf: '', reason: '', x: x }); });
    r.unB.forEach(function (x) { out.push({ status: 'Unmatched B', group: '', conf: '', reason: '', x: x }); });
    return out;
  }
  function summaryLines() {
    var p = S.proof, r = S.result;
    var L = [['Bank reconciliation' + (S.sample ? ' — SAMPLE DATA' : '')], ['Produced', todayUK()], ['Source A file', S.files.A.name], ['Source B file', S.files.B.name],
      ['Settings', 'Date format A: ' + S.files.A.dateFmt.toUpperCase() + ', B: ' + S.files.B.dateFmt.toUpperCase() + '; window ' + S.window + ' days; tolerance ' + S.tol + 'p; mode ' + MODES[S.mode].name],
      ['Source A rows read', p.A.read], ['Source A excluded (unreadable)', p.A.excluded], ['Source A net', p.A.net / 100],
      ['Source B rows read', p.B.read], ['Source B excluded (unreadable)', p.B.excluded], ['Source B net', p.B.net / 100],
      ['Difference (A − B)', p.diff / 100], ['Unmatched A total', p.UA / 100], ['Unmatched B total', p.UB / 100], ['Suggested (pending) A − B', (p.SA - p.SB) / 100],
      ['Difference equation', 'Source A net ' + M(p.A.net) + ' − Source B net ' + M(p.B.net) + ' = ' + M(p.diff) + '; unmatched A ' + M(p.UA) + ' − unmatched B ' + M(p.UB) + (p.SA || p.SB ? ' + suggested ' + M(p.SA - p.SB) : '') + (p.MD ? ' + manual differences ' + M(p.MD) : '') + (p.agrees ? ' — agrees' : ' — does not agree')],
      ['Matched', r.matches.length], ['Suggested', r.suggestions.length]];
    if (p.balances) { var b = p.balances; L.push(['Closing A', b.closeA / 100], ['Closing B', b.closeB / 100], ['Adjusted A', b.adjA / 100], ['Adjusted B', b.adjB / 100], ['Adjusted balances agree', b.agree ? 'Yes' : 'No']); }
    return L;
  }
  function download(name, blob) { var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 500); }
  function csvCell(v) { v = v == null ? '' : String(v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }
  function exportCSV() {
    var lines = [];
    if (S.sample) lines.push('SAMPLE DATA - invented example');
    lines.push(['Status', 'Match group', 'Confidence', 'Reason', 'Source', 'Row', 'Date', 'Description', 'Reference', 'Amount'].join(','));
    allRows().forEach(function (o) { var x = o.x; lines.push([o.status, o.group, o.conf, o.reason, x.side, x.row, E.fmtDate(x.date), x.desc, x.ref, (x.amt / 100).toFixed(2)].map(csvCell).join(',')); });
    (S.files.A.bad || []).concat(S.files.B.bad || []).forEach(function (b) { lines.push(['Unreadable', '', '', b.problem, b.side, b.row, b.rawDate, b.desc, '', b.rawAmount].map(csvCell).join(',')); });
    lines.push('');
    summaryLines().forEach(function (l) { lines.push(l.map(function (v) { return typeof v === 'number' && Math.abs(v) < 1e9 && String(v).indexOf('.') >= 0 ? v.toFixed(2) : v; }).map(csvCell).join(',')); });
    download('reconciliation-' + today() + '.csv', new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }));
    ev('recon_export', { format: 'csv' });
  }
  function exportXLSX() {
    loadXLSX(function (ok) {
      if (!ok) { alert('The Excel writer did not load. Please try again, or use Download CSV.'); return; }
      var X = window.XLSX, wb = X.utils.book_new();
      function sheet(name, head, rows, moneyCols, dateCols) {
        var aoa = (S.sample ? [['SAMPLE DATA — invented example']] : []).concat([head]).concat(rows);
        var ws = X.utils.aoa_to_sheet(aoa, { cellDates: true });
        var start = S.sample ? 2 : 1;
        for (var r = start; r < aoa.length; r++) {
          (moneyCols || []).forEach(function (c) { var a = X.utils.encode_cell({ r: r, c: c }); if (ws[a] && ws[a].t === 'n') ws[a].z = '£#,##0.00;-£#,##0.00'; });
          (dateCols || []).forEach(function (c) { var a = X.utils.encode_cell({ r: r, c: c }); if (ws[a]) ws[a].z = 'dd/mm/yyyy'; });
        }
        ws['!cols'] = head.map(function (h) { return { wch: Math.max(12, String(h).length + 4) }; });
        X.utils.book_append_sheet(wb, ws, name);
      }
      function jsd(n) { var p = new Date(n * 86400000); return new Date(p.getUTCFullYear(), p.getUTCMonth(), p.getUTCDate()); }
      var sum = summaryLines().map(function (l) { return l; });
      sum.push([], ['Prepared with the free reconciliation tool at xconsultants.co.uk — check unmatched items before filing.']);
      sheet('Summary', ['X Consultants — Bank reconciliation', ''], sum, [1], []);
      var head = ['Status', 'Match group', 'Confidence', 'Reason', 'Source', 'Row', 'Date', 'Description', 'Reference', 'Amount'];
      function rowsFor(f) { return allRows().filter(f).map(function (o) { var x = o.x; return [o.status, o.group, o.conf, o.reason, x.side, x.row, jsd(x.date), x.desc, x.ref, x.amt / 100]; }); }
      sheet('Matched', head, rowsFor(function (o) { return /^Matched/.test(o.status); }), [9], [6]);
      sheet('Suggested', head, rowsFor(function (o) { return o.status === 'Suggested'; }), [9], [6]);
      sheet('Unmatched A', head, rowsFor(function (o) { return o.status === 'Unmatched A'; }), [9], [6]);
      sheet('Unmatched B', head, rowsFor(function (o) { return o.status === 'Unmatched B'; }), [9], [6]);
      var p = S.proof, adj = [];
      p.items.inTransit.forEach(function (x) { adj.push(['Receipt in books, not yet in bank', jsd(x.date), x.desc, x.amt / 100]); });
      p.items.unpresented.forEach(function (x) { adj.push(['Unpresented payment', jsd(x.date), x.desc, x.amt / 100]); });
      p.items.bankOnly.forEach(function (x) { adj.push(['Bank-only item not yet in books', jsd(x.date), x.desc, x.amt / 100]); });
      sheet('Adjusting items', ['Type', 'Date', 'Description', 'Amount'], adj, [3], [1]);
      sheet('Unreadable rows', ['Source', 'Row', 'Date in file', 'Amount in file', 'Problem'], (S.files.A.bad || []).concat(S.files.B.bad || []).map(function (b) { return [b.side, b.row, b.rawDate, b.rawAmount, b.problem]; }), [], []);
      X.writeFile(wb, 'reconciliation-' + today() + '.xlsx');
      ev('recon_export', { format: 'xlsx' });
    });
  }
  function exportPDF() {
    var p = S.proof, r = S.result, A = S.files.A, B = S.files.B;
    function tbl(title, rows) {
      return '<h2>' + title + '</h2>' + (rows.length ? '<table><tr><th>Status</th><th>Group</th><th>Src</th><th>Row</th><th>Date</th><th>Description</th><th>Reason</th><th class="n">Amount</th></tr>' + rows.map(function (o) { var x = o.x; return '<tr><td>' + o.status + '</td><td>' + o.group + '</td><td>' + x.side + '</td><td>' + x.row + '</td><td>' + E.fmtDate(x.date) + '</td><td>' + esc(x.desc) + '</td><td>' + esc(o.reason) + '</td><td class="n">' + M(x.amt) + '</td></tr>'; }).join('') + '</table>' : '<p>None.</p>');
    }
    var all = allRows(), smp = S.sample ? '<p class="smp">SAMPLE DATA — invented example</p>' : '';
    var html = '<!doctype html><html lang="en-GB"><head><meta charset="utf-8"><title>Bank reconciliation ' + today() + '</title><style>body{font:12px/1.45 Arial,Helvetica,sans-serif;color:#111;margin:24px}h1{font-size:20px;margin:4px 0}h2{font-size:14px;margin:18px 0 6px;border-bottom:2px solid #0B72E7;padding-bottom:3px}table{width:100%;border-collapse:collapse}td,th{border:1px solid #bbb;padding:4px 6px;text-align:left;vertical-align:top}th{background:#eef4fb}.n{text-align:right;white-space:nowrap}.brand{color:#0B72E7;font-weight:700;letter-spacing:.18em}.smp{font-weight:700;color:#a35a00;border:2px solid #a35a00;padding:6px;text-align:center}footer{margin-top:20px;font-size:11px;color:#444}@page{margin:12mm}</style></head><body>' + smp +
      '<p class="brand">X CONSULTANTS</p><h1>Bank reconciliation</h1><p>Produced ' + todayUK() + ' · Source A: ' + esc(A.name) + ' · Source B: ' + esc(B.name) + '</p>' +
      '<p>Settings: date format A ' + A.dateFmt.toUpperCase() + ', B ' + B.dateFmt.toUpperCase() + ' · date window ' + S.window + ' days · tolerance ' + S.tol + 'p · mode ' + MODES[S.mode].name + '</p>' +
      '<h2>Summary</h2><table><tr><th>Matched</th><td>' + r.matches.length + '</td><th>Suggested</th><td>' + r.suggestions.length + '</td></tr><tr><th>Unmatched A</th><td>' + r.unA.length + ' · ' + M(p.UA) + '</td><th>Unmatched B</th><td>' + r.unB.length + ' · ' + M(p.UB) + '</td></tr><tr><th>Difference</th><td colspan="3">' + M(p.diff) + '</td></tr></table>' +
      '<h2>Source totals proof</h2><table><tr><th>Source</th><th>Rows read</th><th>Excluded</th><th class="n">Money in</th><th class="n">Money out</th><th class="n">Net</th></tr>' + ['A', 'B'].map(function (k) { var t = p[k]; return '<tr><td>' + k + '</td><td>' + t.read + '</td><td>' + t.excluded + '</td><td class="n">' + M(t.moneyIn) + '</td><td class="n">' + M(-t.moneyOut) + '</td><td class="n">' + M(t.net) + '</td></tr>'; }).join('') + '</table>' +
      '<p>Source A net ' + M(p.A.net) + ' − Source B net ' + M(p.B.net) + ' = ' + M(p.diff) + '. Unmatched A ' + M(p.UA) + ' − unmatched B ' + M(p.UB) + (p.SA || p.SB ? ' + suggested ' + M(p.SA - p.SB) : '') + (p.MD ? ' + manual differences ' + M(p.MD) : '') + (p.agrees ? ' — agrees.' : ' — does not agree.') + '</p>' +
      (p.balances ? '<h2>Adjusted balances</h2><table><tr><th>Closing A</th><td class="n">' + M(p.balances.closeA) + '</td><th>Closing B</th><td class="n">' + M(p.balances.closeB) + '</td></tr><tr><th>Adjusted A</th><td class="n">' + M(p.balances.adjA) + '</td><th>Adjusted B</th><td class="n">' + M(p.balances.adjB) + '</td></tr></table><p>' + (p.balances.agree ? 'Adjusted balances agree to the penny.' : 'Adjusted balances differ by ' + M(p.balances.gap) + '.') + '</p>' : '') +
      '<h2>Adjusting items</h2><table><tr><th>Type</th><th>Date</th><th>Description</th><th class="n">Amount</th></tr>' +
      p.items.inTransit.map(function (x) { return '<tr><td>Receipt in books, not yet in bank</td><td>' + E.fmtDate(x.date) + '</td><td>' + esc(x.desc) + '</td><td class="n">' + M(x.amt) + '</td></tr>'; }).join('') +
      p.items.unpresented.map(function (x) { return '<tr><td>Unpresented payment</td><td>' + E.fmtDate(x.date) + '</td><td>' + esc(x.desc) + '</td><td class="n">' + M(x.amt) + '</td></tr>'; }).join('') +
      p.items.bankOnly.map(function (x) { return '<tr><td>Bank-only item not yet in books</td><td>' + E.fmtDate(x.date) + '</td><td>' + esc(x.desc) + '</td><td class="n">' + M(x.amt) + '</td></tr>'; }).join('') + '</table>' +
      tbl('Matched', all.filter(function (o) { return /^Matched/.test(o.status); })) + tbl('Suggested (pending)', all.filter(function (o) { return o.status === 'Suggested'; })) +
      tbl('Unmatched — Source A', all.filter(function (o) { return o.status === 'Unmatched A'; })) + tbl('Unmatched — Source B', all.filter(function (o) { return o.status === 'Unmatched B'; })) +
      '<h2>Rows we could not read</h2>' + ((A.bad || []).concat(B.bad || []).length ? '<table><tr><th>Src</th><th>Row</th><th>Date in file</th><th>Amount in file</th><th>Problem</th></tr>' + (A.bad || []).concat(B.bad || []).map(function (b) { return '<tr><td>' + b.side + '</td><td>' + b.row + '</td><td>' + esc(b.rawDate) + '</td><td>' + esc(b.rawAmount) + '</td><td>' + esc(b.problem) + '</td></tr>'; }).join('') + '</table>' : '<p>None.</p>') +
      smp + '<footer>Prepared with the free reconciliation tool at xconsultants.co.uk — check unmatched items before filing.</footer><script>window.onload=function(){window.print();}<\/script></body></html>';
    var w = window.open('', '_blank');
    if (!w) { alert('Please allow pop-ups to create the PDF, or use Download CSV.'); return; }
    w.document.open(); w.document.write(html); w.document.close();
    ev('recon_export', { format: 'pdf' });
  }

  /* ---------- lead capture (email, name and consent only — never file data) ---------- */
  function submitLead(e) {
    e.preventDefault();
    var em = document.getElementById('ldEmail'), nm = document.getElementById('ldName'), mk = document.getElementById('ldMkt'), msg = document.getElementById('ldMsg'), btn = e.target.querySelector('button[type=submit]');
    var email = em.value.trim();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]{2,}$/.test(email)) { msg.className = 'form-msg err'; msg.textContent = 'Please enter a valid email address, for example name@company.co.uk.'; em.focus(); return; }
    btn.disabled = true; btn.textContent = 'Sending…';
    var consent = mk.checked, ts = new Date().toISOString(), page = location.origin + location.pathname;
    var fields = { 'form-name': 'recon-report', email: email, first_name: nm.value.trim(), marketing_consent: consent ? 'yes' : 'no', consent_timestamp: ts, page: page, sample: S.sample ? 'yes' : 'no' };
    /* [OWNER TO CONFIRM: email provider / form endpoint]. Until one is configured the request is recorded
       (Netlify Forms + Supabase) so it is not lost, and the visitor is offered the instant download. */
    var nf = fetch('/', { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams(fields).toString() });
    var sb = fetch(SUPA_URL + '/rest/v1/contact_messages', { method: 'POST', headers: { apikey: SUPA_KEY, Authorization: 'Bearer ' + SUPA_KEY, 'Content-Type': 'application/json', Prefer: 'return=minimal' },
      body: JSON.stringify({ name: fields.first_name || email, email: email, client_type: 'Reconciliation report request', message: 'Reconciliation report request\nMarketing consent: ' + (consent ? 'YES' : 'no') + ' at ' + ts + '\nPage: ' + page + '\nSample data: ' + fields.sample }) });
    Promise.allSettled([nf, sb]).then(function (r) {
      var ok = r.some(function (x) { return x.status === 'fulfilled' && x.value && x.value.ok; });
      btn.disabled = false; btn.textContent = 'Email my report';
      if (ok) {
        msg.className = 'form-msg ok';
        msg.innerHTML = 'Thanks — your request is recorded and we will email your report within one working day. Automatic report emails are not switched on yet, so you can also <button type="button" class="btn btn-ghost btn-sm" id="ldPdf">Download PDF now</button> <button type="button" class="btn btn-ghost btn-sm" id="ldXls">Download Excel now</button>';
        document.getElementById('ldPdf').onclick = exportPDF; document.getElementById('ldXls').onclick = exportXLSX;
        ev('recon_report_request', { marketing_consent: consent ? 'yes' : 'no' });
      } else {
        msg.className = 'form-msg err';
        msg.innerHTML = 'Sorry, that did not send. Please try again, or <button type="button" class="btn btn-ghost btn-sm" id="ldPdf">Download PDF now</button>';
        document.getElementById('ldPdf').onclick = exportPDF;
      }
    });
  }

  /* ---------- templates ---------- */
  window.reconTemplate = function (kind) {
    var rows = [['Date', 'Description', 'Amount', 'Money in', 'Money out', 'Reference'], ['01/11/2026', 'EXAMPLE — customer receipt', '1000.00', '', '', 'INV-1001'], ['02/11/2026', 'EXAMPLE — supplier payment', '-250.50', '', '', 'PO-2001']];
    if (kind === 'csv') return download('reconciliation-template.csv', new Blob([rows.map(function (r) { return r.map(csvCell).join(','); }).join('\r\n')], { type: 'text/csv' }));
    loadXLSX(function (ok) { if (!ok) return; var X = window.XLSX, wb = X.utils.book_new(); X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(rows), 'Template'); X.writeFile(wb, 'reconciliation-template.xlsx'); });
  };
  window.reconSample = function () { loadSample(); var t = document.getElementById('rcApp'); if (t) t.scrollIntoView({ behavior: 'smooth', block: 'start' }); };
  window.reconToLead = function () { if (!S.ran) return window.reconSample(); var l = document.getElementById('rcLead'); if (l) l.scrollIntoView({ behavior: 'smooth', block: 'start' }); };
  function updateMBar() { var b = document.getElementById('mbarThird'); if (b) b.textContent = S.ran ? 'Email my report' : 'Try sample data'; }

  render();
})();
