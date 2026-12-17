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

function render(urlPath) {
  const { head, el } = makeHead();
  const ldEls = {};
  const document = new Proxy({}, {
    get(t, k) {
      if (k === 'title') return head.title;
      if (k === 'querySelector') return sel => {
        let m;
        if ((m = sel.match(/^meta\[(name|property)="([^"]+)"\]$/))) return el(head.meta, m[2]);
        if (sel === 'link[rel="canonical"]') return el(head.links, 'canonical');
        return S;
      };
      if (k === 'getElementById') return id => (id && id.startsWith('ld-')) ? (ldEls[id] || null) : S;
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
  setMeta('name', 'description', head.meta.description);
  setMeta('property', 'og:title', head.meta['og:title']);
  setMeta('property', 'og:description', head.meta['og:description']);
  setMeta('property', 'og:url', head.meta['og:url']);
  setMeta('property', 'og:type', head.meta['og:type']);
  if (head.links.canonical) out = out.replace(/<link rel="canonical" href="[^"]*">/, '<link rel="canonical" href="' + esc(head.links.canonical) + '">');
  const ld = Object.entries(head.ld).map(([id, txt]) =>
    '<script type="application/ld+json" id="' + id + '">' + String(txt).replace(/</g, '\\u003c') + '</script>').join('\n');
  if (ld) out = out.replace('</head>', ld + '\n</head>');
  return out;
}

let n = 0;
const report = [];
for (const u of urls) {
  if (u === '/' || u === '') continue;           // index.html already is the homepage
  const head = render(u);
  if (!head.title || !head.links.canonical) { console.warn('prerender: skipped', u); continue; }
  // write /salary/42000 as salary/42000.html (not salary/42000/index.html):
  // Netlify serves the .html file at the slash-less URL, so there is no
  // redirect to a trailing-slash URL that would disagree with the canonical.
  const file = path.join(ROOT, u.replace(/^\/+|\/+$/g, '') + '.html');
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, patch(head));
  report.push(u + '  ->  ' + head.title);
  n++;
}
if (process.argv.includes('--verbose')) console.log(report.join('\n'));
console.log('prerender: wrote ' + n + ' pages');
