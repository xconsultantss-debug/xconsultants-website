// Build step for Netlify (netlify.toml runs: node prerender.mjs): writes a static copy of index.html for every URL in
// sitemap.xml, with that page's own <title>, meta description, canonical,
// Open Graph tags and JSON-LD already in the HTML.
//
// Why: the site is a single-page app, so before JavaScript runs every URL
// served the homepage's title, description and canonical. Google got mixed
// signals for /salary/*, /tools/* and /knowledge/* pages.
//
// How: runs the site's own router code (applyMeta / renderSalaryLp) against a
// tiny fake <head>, so the static tags always match what the browser sets.
// No dependencies. Runs on every Netlify deploy, so it never goes stale.
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';

const ROOT = path.dirname(new URL(import.meta.url).pathname);
const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');

// ---- collect URLs from the sitemaps ----
const urls = new Set();
for (const f of ['sitemap.xml', 'sitemap-guides.xml']) {
  const p = path.join(ROOT, f);
  if (!fs.existsSync(p)) continue;
  for (const m of fs.readFileSync(p, 'utf8').matchAll(/<loc>\s*https?:\/\/[^/<]+(\/[^<]*)<\/loc>/g)) urls.add(m[1]);
}

// pages that exist but are not in the sitemap (noindex): login, portal and the 404 page
for (const x of ['/login', '/portal', '/404']) urls.add(x);

// ---- find the main app script (the one that defines applyMeta) ----
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
const app = scripts.find(s => s.includes('function applyMeta('));
if (!app) throw new Error('prerender: could not find the app script');

// ---- a forgiving stub for every DOM thing the app touches ----
function stub() {
  const fn = function () { return proxy; };
  const proxy = new Proxy(fn, {
    get(t, k) {
      if (k === Symbol.toPrimitive) return () => 0;
      if (k === Symbol.iterator) return function* () {};
      if (k === 'length') return 0;
      if (k === 'then') return undefined;
      return proxy;
    },
    set() { return true; },
    apply() { return proxy; },
    construct() { return proxy; },
  });
  return proxy;
}
const S = stub();

function makeHead() {
  const head = { title: '', meta: {}, links: {}, ld: {} };
  const el = (store, key) => ({
    setAttribute(a, v) { if (a === 'content') store[key] = v; },
    getAttribute() { return store[key]; },
    set content(v) { store[key] = v; }, get content() { return store[key]; },
    set href(v) { head.links[key] = v; }, get href() { return head.links[key]; },
  });
  return { head, el };
}

// Containers the app fills with JavaScript. Their HTML is copied into the
// static page so crawlers that don't run JavaScript (most AI crawlers: GPTBot,
// ClaudeBot, PerplexityBot...) still read the real answer.
const BODY_IDS = ['guideBody', 'toolInfo', 'answersBody', 'salaryLpBody', 'calcForm', 'calcOut', 'toolsHero', 'priceTableSvc', 'priceTablePage', 'svcFromVat', 'svcFromBk', 'svcFromSa', 'svcFromAcc', 'svcFromCt', 'svcFromPay', 'svcFromTaxi', 'svcFromForm'];
function capture(store, id) {
  return new Proxy({}, {
    get(t, k) {
      if (k === 'innerHTML') return store[id] || '';
      if (k === 'dataset') return {};
      if (k === 'querySelector' || k === 'querySelectorAll' || k === 'getElementById') return () => S;
      return S;
    },
    set(t, k, v) { if (k === 'innerHTML') store[id] = String(v); return true; },
  });
}
function render(urlPath) {
  const { head, el } = makeHead();
  const ldEls = {};
  const bodies = {};
  head.bodies = bodies;
  const document = new Proxy({}, {
    get(t, k) {
      if (k === 'title') return head.title;
      if (k === 'querySelector') return sel => {
        let m;
        if ((m = sel.match(/^meta\[(name|property)="([^"]+)"\]$/))) return el(head.meta, m[2]);
        if (sel === 'link[rel="canonical"]') return el(head.links, 'canonical');
        return S;
      };
      if (k === 'getElementById') return id => (id && id.startsWith('ld-')) ? (ldEls[id] || null)
        : BODY_IDS.includes(id) ? capture(bodies, id) : S;
      if (k === 'createElement') return tag => tag === 'script'
        ? { set id(v) { this._id = v; ldEls[v] = this; }, get id() { return this._id; },
            set textContent(v) { head.ld[this._id] = v; }, remove() { delete head.ld[this._id]; delete ldEls[this._id]; } }
        : S;
      if (k === 'head') return { appendChild(n) { if (n && n._id) ldEls[n._id] = n; } };
      if (k === 'readyState') return 'complete';
      return S;
    },
    set(t, k, v) { if (k === 'title') head.title = v; return true; },
  });
  // an ld+json element created then given an id: patch remove() on existing
  const ctx = {
    document, console: { log() {}, warn() {}, error() {} },
    location: { pathname: urlPath, search: '', hash: '', href: 'https://xconsultants.co.uk' + urlPath },
    history: { pushState() {}, replaceState() {} },
    window: null, navigator: S, localStorage: { getItem() { return null; }, setItem() {} },
    sessionStorage: { getItem() { return null; }, setItem() {} },
    matchMedia: () => ({ matches: false, addEventListener() {} }),
    requestAnimationFrame: () => 0, setTimeout: () => 0, setInterval: () => 0, clearTimeout() {}, clearInterval() {},
    addEventListener() {}, removeEventListener() {}, scrollTo() {},
    IntersectionObserver: function () { return S; }, ResizeObserver: function () { return S; },
    MutationObserver: function () { return S; },
    fetch: () => new Promise(() => {}), performance: { now: () => 0 }, innerHeight: 800, innerWidth: 1200, scrollY: 0, devicePixelRatio: 1,
    URLSearchParams, Intl, Math, Date, JSON, Number, String, Array, Object, Promise, Symbol, Map, Set, RegExp, Error,
  };
  ctx.window = ctx; ctx.self = ctx; ctx.globalThis = ctx;
  vm.createContext(ctx);
  const code = 'globalThis.__api={applyMeta:applyMeta,renderSalaryLp:renderSalaryLp,route:route};\n' + app;
  try { vm.runInContext(code, ctx, { timeout: 5000 }); } catch (e) { if (process.env.PRERENDER_DEBUG && !globalThis.__shown) { globalThis.__shown=1; console.warn("top:", e.message, (e.stack.match(/evalmachine[^:]*:(\d+)/)||[])[1]); } }
  // the route() call at the end of the app may not have run (or ran with the stub) — run it for this path
  ctx.location.pathname = urlPath;
  try { ctx.__api.route(); } catch (e) { if (process.env.PRERENDER_DEBUG) console.warn(urlPath, e.message); }
  return head;
}

const esc = s => String(s).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const escText = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function patch(head) {
  let out = html;
  const setMeta = (attr, key, val) => {
    if (val == null) return;
    const re = new RegExp('(<meta\\s+' + attr + '="' + key.replace(/[:.]/g, '\\$&') + '"\\s+content=")[^"]*(")');
    if (re.test(out)) out = out.replace(re, (m, a, b) => a + esc(val) + b);
  };
  out = out.replace(/<title>[\s\S]*?<\/title>/, '<title>' + escText(head.title) + '</title>');
  if (['notfound', 'login', 'portal'].includes(head.page)) out = out.replace('</title>', '</title>\n<meta name="robots" content="noindex,follow">');
  setMeta('name', 'description', head.meta.description);
  setMeta('property', 'og:title', head.meta['og:title']);
  setMeta('property', 'og:description', head.meta['og:description']);
  setMeta('property', 'og:url', head.meta['og:url']);
  setMeta('property', 'og:type', head.meta['og:type']);
  setMeta('name', 'twitter:title', head.title);
  setMeta('name', 'twitter:description', head.meta.description);
  // the homepage FAQ schema belongs to the homepage only
  out = out.replace(/(<script type="application\/ld\+json">)([\s\S]*?)(<\/script>)/, (m, a, body, c) => {
    try { const d = JSON.parse(body); if (d['@graph']) { d['@graph'] = d['@graph'].filter(x => x['@type'] !== 'FAQPage'); return a + JSON.stringify(d) + c; } } catch (e) {}
    return m; });
  // the no-JavaScript summary is only needed on the homepage; every other route is already static HTML
  out = out.replace(/<noscript>\s*<section[\s\S]*?<\/noscript>/, '');
  if (head.links.canonical) out = out.replace(/<link rel="canonical" href="[^"]*">/, '<link rel="canonical" href="' + esc(head.links.canonical) + '">');
  const ld = Object.entries(head.ld).map(([id, txt]) =>
    '<script type="application/ld+json" id="' + id + '">' + String(txt).replace(/</g, '\\u003c') + '</script>').join('\n');
  if (ld) out = out.replace('</head>', ld + '\n</head>');
  for (const [id, inner] of Object.entries(head.bodies || {})) {
    if (!inner) continue;
    const re = new RegExp('(<div[^>]*\\sid="' + id + '"[^>]*>)(</div>)');
    out = out.replace(re, (m, a, b) => a + inner + b);
  }
  /* the source index.html shows the home page without waiting for JS; other routes show only their own page */
  if (head.page && head.page !== 'home') out = out.replace('<section class="page active" data-page="home"', '<section class="page" data-page="home"');
  if (head.page) out = out.replace('<section class="page" data-page="' + head.page + '"', '<section class="page active" data-page="' + head.page + '"');
  if (head.page && !process.env.KEEP_ALL_PAGES) out = keepOnly(out, head.page);
  return out;
}


// Each route's HTML keeps ONLY its own page section: other pages' content, the 404 copy and the
// portal/login screens are removed so crawlers see one page per URL. Moving to another page does a
// normal page load (see route() in index.html).
function pageSpan(out, page) {
  const start = out.indexOf('<section class="page');
  const re = /<section class="page(?: active)?" data-page="([^"]+)"/g;
  const spans = [];
  let m;
  while ((m = re.exec(out))) {
    let i = m.index, depth = 0;
    const tag = /<(\/?)section\b[^>]*>/g; tag.lastIndex = i;
    let t;
    while ((t = tag.exec(out))) { depth += t[1] ? -1 : 1; if (depth === 0) { spans.push([m[1], m.index, tag.lastIndex]); break; } }
    re.lastIndex = tag.lastIndex;
  }
  return spans;
}
function keepOnly(out, page) {
  const spans = pageSpan(out, page);
  for (let k = spans.length - 1; k >= 0; k--) {
    const [pg, a, b] = spans[k];
    if (pg === page) continue;
    out = out.slice(0, a) + '<section class="page" data-page="' + pg + '" hidden></section>' + out.slice(b);
  }
  return out;
}

let n = 0;
const report = [];
const salaryLines = [];
// hand-built static pages (committed to the repo) that the app must not overwrite
const STATIC_PAGES = new Set(['/tools/reconciliation']);
for (const u of urls) {
  if (u === '/' || u === '' || STATIC_PAGES.has(u)) continue;           // index.html already is the homepage
  const head = render(u);
  const seg = u.replace(/^\/+|\/+$/g, '');
  head.page = seg === '404' ? 'notfound' : /^salary\//.test(seg) ? 'salarylp' : /^knowledge\/.+/.test(seg) ? 'guide' : seg.split('/')[0];
  if (!head.title || !head.links.canonical) { console.warn('prerender: skipped', u); continue; }
  // write /salary/42000 as salary/42000.html (not salary/42000/index.html):
  // Netlify serves the .html file at the slash-less URL, so there is no
  // redirect to a trailing-slash URL that would disagree with the canonical.
  const file = path.join(ROOT, u.replace(/^\/+|\/+$/g, '') + '.html');
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, patch(head));
  report.push(u + '  ->  ' + head.title);
  if (/^\/salary\//.test(u)) salaryLines.push([u, head.meta.description]);
  n++;
}
if (process.argv.includes('--verbose')) console.log(report.join('\n'));
console.log('prerender: wrote ' + n + ' pages');

// ---- llms.txt: one line per salary page, from the same figures the page shows ----
const llmsPath = path.join(ROOT, 'llms.txt');
if (fs.existsSync(llmsPath)) {
  const lines = salaryLines.map(([u, d]) => '- [' + d.split(' salary')[0].replace('On a ', '') + ' after tax](https://xconsultants.co.uk' + u + '): ' + d);
  const llms = fs.readFileSync(llmsPath, 'utf8').replace(
    /<!-- generated:salaries -->[\s\S]*?<!-- \/generated:salaries -->/,
    '<!-- generated:salaries -->\n' + lines.join('\n') + '\n<!-- /generated:salaries -->');
  fs.writeFileSync(llmsPath, llms);
}

// ---- llms-full.txt: the readable text of every pre-rendered page in one file,
// for AI assistants that prefer a single document to crawling page by page.
try {
  const text = h => h
    .replace(/<script[\s\S]*?<\/script>|<style[\s\S]*?<\/style>|<svg[\s\S]*?<\/svg>/g, ' ')
    .replace(/<\/(p|h[1-6]|li|tr|div|section|details|summary)>/g, '\n').replace(/<br\s*\/?>/g, '\n')
    .replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&pound;/g, '£')
    .replace(/&rarr;/g, '→').replace(/&middot;/g, '·').replace(/&ndash;/g, '–').replace(/&mdash;/g, '—')
    .replace(/&nearr;/g, '↗').replace(/&minus;/g, '−').replace(/&times;/g, '×').replace(/&#(\d+);/g, (m, n) => String.fromCharCode(+n)).replace(/&#39;|&rsquo;|&lsquo;/g, "'").replace(/&ldquo;|&rdquo;/g, '"').replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/[ \t]+/g, ' ').replace(/\n\s*\n+/g, '\n').trim();
  const parts = [];
  const head = fs.existsSync(llmsPath) ? fs.readFileSync(llmsPath, 'utf8') : '';
  if (head) parts.push(head.trim());
  for (const u of urls) {
    if (u === '/' || u === '' || ['/login', '/portal', '/404'].includes(u)) continue;
    const f = path.join(ROOT, u.replace(/^\/+|\/+$/g, '') + '.html');
    if (!fs.existsSync(f)) continue;
    const h = fs.readFileSync(f, 'utf8');
    const m = h.match(/<section class="page active" data-page="[^"]*"[^>]*>([\s\S]*?)<\/section>/);
    if (!m) continue;
    const body = text(m[1]);
    if (body.length < 200) continue;
    const t = (h.match(/<title>([^<]*)<\/title>/) || [])[1] || u;
    parts.push('\n\n---\n\n# ' + t.replace(/&amp;/g, '&') + '\nURL: https://xconsultants.co.uk' + u + '\n\n' + body);
  }
  fs.writeFileSync(path.join(ROOT, 'llms-full.txt'), parts.join(''));
  console.log('llms-full.txt: ' + (parts.length - 1) + ' pages');
} catch (e) { console.log('llms-full.txt: skipped (' + e.message + ')'); }

// ---- on Netlify, the homepage (index.html) also keeps only its own section. The repo copy stays
// complete because it is the template every route above is built from.
if (process.env.NETLIFY === 'true' || process.env.STRIP_HOME) {
  fs.writeFileSync(path.join(ROOT, 'index.html'), keepOnly(html, 'home'));
  console.log('index.html: homepage only');
}

// ---- IndexNow: tell Bing (which feeds ChatGPT search and Copilot), Yandex etc.
// about every URL on each production deploy. Key file lives in the site root.
const INDEXNOW_KEY = 'f01d584bf9c39b0c8d2ee64adeb26f71';
if (process.env.CONTEXT === 'production') {
  try {
    const res = await fetch('https://api.indexnow.org/indexnow', {
      method: 'POST', headers: { 'Content-Type': 'application/json; charset=utf-8' },
      body: JSON.stringify({ host: 'xconsultants.co.uk', key: INDEXNOW_KEY,
        keyLocation: 'https://xconsultants.co.uk/' + INDEXNOW_KEY + '.txt',
        urlList: [...urls].map(u => 'https://xconsultants.co.uk' + u) }),
      signal: AbortSignal.timeout(15000) });
    console.log('indexnow: HTTP ' + res.status);
  } catch (e) { console.log('indexnow: skipped (' + e.message + ')'); }  // never fail the build
}
