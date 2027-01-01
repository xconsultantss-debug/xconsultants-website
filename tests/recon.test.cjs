/* Regression tests for the bank reconciliation engine (recon/engine.js).
   Run: node tests/recon.test.cjs   — exits non-zero if anything fails. UK DD/MM/YYYY is the default. */
const E = require('../recon/engine.js');
let pass = 0, fail = 0;
function t(name, got, want) {
  const ok = JSON.stringify(got) === JSON.stringify(want);
  ok ? pass++ : fail++;
  console.log((ok ? 'PASS ' : 'FAIL ') + name + (ok ? '' : '  got ' + JSON.stringify(got) + ' want ' + JSON.stringify(want)));
}
const D = (s, f) => E.fmtDate(E.parseDate(s, f));

/* dates */
t('31/01/2027 is 31 January 2027 (UK default)', D('31/01/2027'), '31/01/2027');
t('31/01/2027 in words', E.fmtDateWords(E.parseDate('31/01/2027')), '31 January 2027');
t('01/11/2026 is 1 November, not 11 January', E.fmtDateWords(E.parseDate('01/11/2026')), '1 November 2026');
t('29/02/2028 leap day is valid', D('29/02/2028'), '29/02/2028');
t('29/02/2027 (not a leap year) is rejected', E.parseDate('29/02/2027'), null);
t('31/04/2027 (no 31 April) is rejected', E.parseDate('31/04/2027'), null);
t('month-end 30/04/2027', D('30/04/2027'), '30/04/2027');
t('month-end 31/12/2026', D('31/12/2026'), '31/12/2026');
t('ISO 2027-01-31', D('2027-01-31'), '31/01/2027');
t('US format only when chosen: 01/11/2026 -> 11 January', E.fmtDateWords(E.parseDate('01/11/2026', 'us')), '11 January 2026');
t('day-first evidence detected from 31/01/2027', E.detectDateFormat(['31/01/2027', '05/02/2027']).fmt, 'uk');

/* amounts */
t('£1,234.56', E.parseAmount('£1,234.56'), 123456);
t('(250.00) is negative', E.parseAmount('(250.00)'), -25000);
t('250.00- is negative', E.parseAmount('250.00-'), -25000);

/* matching helpers */
function rows(side, list) { return list.map((r, i) => ({ id: side + (i + 2), side, row: i + 2, date: E.parseDate(r[0]), rawDate: r[0], desc: r[1], ref: r[2] || '', amt: E.parseAmount(r[3]) })); }
const S = { window: 3, tol: 0 };

/* exact 1:1 across a month end, and a leap day */
let A = rows('A', [['31/01/2027', 'Card payment Tesco', '', '-45.20'], ['29/02/2028', 'Sales receipt', 'INV101', '500.00']]);
let B = rows('B', [['31/01/2027', 'Tesco', '', '-45.20'], ['29/02/2028', 'Invoice 101', 'INV101', '500.00']]);
let r = E.reconcile(A, B, S);
t('month-end and leap-day rows match 1:1', r.matches.length, 2);
t('nothing left unmatched', [r.unA.length, r.unB.length], [0, 0]);

/* duplicates are flagged, not double-matched */
A = rows('A', [['15/01/2027', 'Direct debit Vodafone', '', '-30.00'], ['15/01/2027', 'Direct debit Vodafone', '', '-30.00']]);
B = rows('B', [['15/01/2027', 'Vodafone', '', '-30.00']]);
t('duplicate bank lines are flagged', E.duplicates(A).length, 1);
r = E.reconcile(A, B, S);
t('one book entry matches only one of the duplicates', [r.matches.length, r.unA.length, r.unB.length], [1, 1, 0]);

/* many-to-one: one bank deposit = three invoices */
A = rows('A', [['20/01/2027', 'Bank deposit', '', '600.00']]);
B = rows('B', [['19/01/2027', 'Invoice 201', '', '100.00'], ['20/01/2027', 'Invoice 202', '', '200.00'], ['20/01/2027', 'Invoice 203', '', '300.00']]);
r = E.reconcile(A, B, S);
const g = r.matches.concat(r.suggestions).find(m => m.a.length === 1 && m.b.length === 3);
t('many-to-one: 1 deposit = 3 invoices is found', !!g, true);

/* date window respected */
A = rows('A', [['01/01/2027', 'Payment', 'X1', '-99.00']]);
B = rows('B', [['10/01/2027', 'Payment', 'X1', '-99.00']]);
r = E.reconcile(A, B, S);
t('rows 9 days apart are not auto-matched with a 3-day window', r.matches.length, 0);

console.log('\n' + pass + ' passed, ' + fail + ' failed');
process.exit(fail ? 1 : 0);
