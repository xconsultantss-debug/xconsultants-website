// Regression tests for the calculators in index.html (2026/27 rates).
// Run: node tests/calculators.test.mjs  — exits non-zero if any figure changes.
import fs from 'node:fs';
import vm from 'node:vm';
const html = fs.readFileSync(new URL('../index.html', import.meta.url), 'utf8');
const app = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]).find(s => s.includes('const TOOLS'));
const code = app.replace('const TOOL_SRC', 'globalThis.__T = TOOLS;\nconst TOOL_SRC');   // grab the calculators as soon as they exist
const S = new Proxy(function () {}, { get: (t, k) => k === Symbol.toPrimitive ? () => 0 : k === 'then' ? undefined : S, apply: () => S, construct: () => S, set: () => true });
const ctx = { document: S, window: S, location: { pathname: '/', search: '', hash: '' }, history: S, navigator: S, matchMedia: () => ({ matches: false, addEventListener() {} }), setTimeout: () => 0, setInterval: () => 0, requestAnimationFrame: () => 0, addEventListener() {}, IntersectionObserver: function () { return S; }, MutationObserver: function () { return S; }, ResizeObserver: function () { return S; }, fetch: () => new Promise(() => {}), Promise, sessionStorage: { getItem() { return null; }, setItem() {} }, localStorage: { getItem() { return null; }, setItem() {} }, console, Intl, Math, Date, JSON, Number, String, Array, Object, Symbol, Map, Set, RegExp, Error, URLSearchParams };
vm.createContext(ctx);
try { vm.runInContext(code, ctx, { timeout: 5000 }); } catch (e) { /* the rest of the app needs a real browser */ }
if (!ctx.__T) { console.log('FAIL could not load the calculators'); process.exit(1); }
const T = ctx.__T;
const defs = k => Object.assign({}, ...T[k].fields.map(f => ({ [f.id]: f.def })));
let pass = 0, fail = 0;
const t = (name, got, want) => { const ok = got === want; ok ? pass++ : fail++; console.log((ok ? 'PASS ' : 'FAIL ') + name + ': ' + got + (ok ? '' : '  (expected ' + want + ')')); };
const sal = T.salary.calc(Object.assign(defs('salary'), { gross: 50000 }));
t('Salary £50,000 take-home', sal.minis[1].v, '£39,519.60');
const rowsTxt = JSON.stringify(sal);
t('Salary £50,000 income tax £7,486.00 appears', rowsTxt.includes('7,486.00'), true);
t('Salary £50,000 employee NI £2,994.40 appears', rowsTxt.includes('2,994.40'), true);
t('VAT £100 + 20%', T.vat.calc({ amount: 100, rate: '20', dir: 'add', turnover: 0 }).hero.value, '£120.00');
t('VAT £1,000 + 20%', T.vat.calc({ amount: 1000, rate: '20', dir: 'add', turnover: 0 }).hero.value, '£1,200.00');
t('Corporation tax on £100,000 profit', T.corp.calc({ profit: 100000, months: 12, losses: 0, assoc: 0 }).hero.value, '£22,750.00');
t('Self Assessment on £30,000 profit', T.sa.calc({ profit: 30000, other: 0, rent: 0, propallow: false, propexp: 0, finance: 0, oth2: 0, scot: false }).hero.value, '£4,531.80');
console.log('\n' + pass + ' passed, ' + fail + ' failed');
process.exit(fail ? 1 : 0);
