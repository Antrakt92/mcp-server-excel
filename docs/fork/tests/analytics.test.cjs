// Run the actual website script without a browser, Google requests or real cookies.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const root = path.join(__dirname, "../landing");
const source = fs.readFileSync(path.join(root, "analytics.js"), "utf8");
const origin = "https://excelmcp-antrakt.vercel.app";
const session = () => {
  const values = new Map();
  return {
    getItem: key => values.get(key) ?? null,
    setItem: (key, value) => values.set(key, value),
    removeItem: key => values.delete(key),
  };
};

function visit(url, { local = session(), tab = session(), referrer = "" } = {}) {
  const location = new URL(url, origin);
  const elements = new Map();
  const scripts = [], navigations = [], timers = [];
  const target = () => {
    const listeners = {};
    return {
      addEventListener(name, fn) { listeners[name] = fn; },
      emit(name, event = {}) { listeners[name]?.(event); },
      contains: () => false, setAttribute() {}, hidden: true,
    };
  };
  function element(id) {
    if (!elements.has(id)) elements.set(id, target());
    return elements.get(id);
  }
  const document = {
    ...target(), cookie: "", referrer,
    getElementById: element,
    querySelector: () => ({ href: origin + location.pathname }),
    createElement: () => ({}), head: { append: script => scripts.push(script) },
  };
  const window = {
    ...target(), clearTimeout() {},
    setTimeout(fn, ms) { timers.push({ fn, ms }); return timers.length; },
  };
  location.assign = href => navigations.push(href);
  location.reload = () => navigations.push("reload");
  vm.runInNewContext(source, { window, document, location, sessionStorage: tab, localStorage: local, URL, URLSearchParams });
  function click(href, button = 0, ctrlKey = false) {
    const a = { href: new URL(href, location).href, hasAttribute: key => key === "data-release-link" };
    const event = { button, ctrlKey, target: { closest: () => a }, preventDefault() { this.defaultPrevented = true; } };
    document.emit(button ? "auxclick" : "click", event);
    return !!event.defaultPrevented;
  }
  return {
    window, scripts, navigations, timers, click, local,
    allow: () => element("allow-analytics").emit("click"),
    decline: () => element("decline-analytics").emit("click"),
    events: () => Array.from(window.dataLayer || []).filter(args => args[0] === "event").map(args => args[1]),
    config: () => window.dataLayer.find(args => args[0] === "config")[2],
  };
}

test("all published pages have a canonical address and one set of opt-in controls", () => {
  const urls = fs.readFileSync(path.join(root, "sitemap.xml"), "utf8").matchAll(/<loc>(.*?)<\/loc>/g);
  let count = 0;
  for (const [, url] of urls) {
    const html = fs.readFileSync(path.join(root, new URL(url).pathname, "index.html"), "utf8");
    for (const needle of ['id="analytics-preferences"', 'id="open-analytics-preferences"', 'analytics.js"', 'rel="canonical" href="' + url + '"']) {
      assert.equal(html.split(needle).length, 2, url + " " + needle);
    }
    // Tags, resource hints and media must all be local before a visitor opts in.
    for (const [tag] of html.matchAll(/<(?:script|link|img|iframe|video|source|track)\b[^>]*>/gi)) {
      const resource = tag.match(/\s(?:src|href|poster)\s*=\s*["']([^"']+)["']/i);
      if (resource) {
        assert.equal(new URL(resource[1], url).origin, origin, tag);
      } else if (/^<script\b/i.test(tag)) {
        assert.match(tag, /\btype="application\/ld\+json"/i, url);
      }
    }
    count++;
  }
  assert.ok(count > 0);
});

test("no request before consent or after decline, including across tabs", () => {
  const page = visit("/");
  page.click("/quickstart/");
  assert.deepEqual(page.events(), []);
  assert.equal(page.scripts.length, 0);
  page.decline();
  const other = visit("/vba/", page);
  assert.equal(other.scripts.length, 0);
  other.allow();
  assert.equal(other.scripts.length, 1);
  page.decline();
  other.window.emit("storage", { key: null });
  assert.equal(other.click("/quickstart/"), false);
  assert.deepEqual(other.events(), []);
  assert.deepEqual(other.navigations, ["reload"]);
});

test("QA overrides consent and survives navigation without changing another tab", () => {
  const home = visit("/");
  home.allow();
  const local = home.local, tab = session();
  for (const url of ["/?qa=1", "/quickstart/", "https://preview.example/vba/", "http://localhost:3000/"]) {
    assert.equal(visit(url, { local, tab }).scripts.length, 0);
  }
  assert.equal(visit("/?qa=1", { local, tab: null }).scripts.length, 0);
  assert.equal(visit("/quickstart/", { local }).scripts.length, 1);
});

test("returning to a cached page after entering QA stops measurement in that tab", () => {
  const tab = session();
  const page = visit("/", { tab });
  page.allow();
  visit("/tools/?qa=1", { tab, local: page.local });
  page.window.emit("pageshow", { persisted: true });
  page.click("/quickstart/");
  assert.deepEqual(page.events(), []);
  assert.deepEqual(page.navigations, ["reload"]);
});

test("cached undecided and declined pages respect QA even when consent arrives later", () => {
  for (const previousChoice of ["unknown", "declined"]) {
    const tab = session();
    const page = visit("/", { tab });
    if (previousChoice === "declined") page.decline();
    visit("/vba/?qa=1", { tab, local: page.local });
    page.window.emit("pageshow", { persisted: true });
    visit("/why/", page).allow();
    page.window.emit("storage", { key: null });
    page.allow();
    assert.equal(page.scripts.length, 0);
    assert.deepEqual(page.navigations, ["reload"]);
  }
});

test("consented configuration only includes canonical page and known source labels", () => {
  const one = visit("/chatgpt/?via=mcp&query=private#detail", { referrer: "https://github.com/account/repo" });
  one.allow();
  assert.equal(one.config().page_location, origin + "/chatgpt/");
  assert.equal(one.config().page_referrer, "https://github.com");
  assert.equal(one.config().campaign_source, "mcp");
  const two = visit("/vs-code/?via=private", { local: one.local, referrer: "https://private.example/path" });
  assert.equal(two.config().page_referrer, "");
  assert.equal(two.config().campaign_source, undefined);
  assert.doesNotMatch(JSON.stringify(two.window.dataLayer), /private/);
});

test("setup navigation, reading instructions and sample clicks are different actions", () => {
  const start = visit("/claude-desktop/");
  start.allow();
  assert.equal(start.click("/quickstart/#extension"), false);
  assert.deepEqual(start.events(), ["setup_guide_click"]);
  const guide = visit("/quickstart/#extension", start);
  guide.click("#cli");
  guide.click("ExcelMcp-Sample-Sales.xlsx");
  assert.deepEqual(guide.events(), ["setup_guide_view", "sample_click"]);
});

test("real Quick Start downloads are classified once, even if the callback is late", () => {
  const html = fs.readFileSync(path.join(root, "quickstart/index.html"), "utf8");
  const links = [...html.matchAll(/<a class="package-download" data-release-link href="([^"]+)"/g)];
  const types = [];
  for (const [, href] of links) {
    const page = visit("/quickstart/");
    page.allow();
    assert.equal(page.click(href), true);
    assert.deepEqual(page.events(), ["setup_guide_view", "package_download_click"]);
    const data = page.window.dataLayer.at(-1)[2];
    types.push(data.package_type);
    assert.ok(page.timers[0].ms <= 250);
    page.timers[0].fn();
    data.event_callback();
    assert.deepEqual(page.navigations, [href]);
  }
  assert.deepEqual(types.sort(), ["cli", "mcp", "mcpb"]);
});

test("release pages stay separate and modified clicks keep browser behavior", () => {
  const page = visit("/");
  page.allow();
  const href = "https://github.com/Antrakt92/mcp-server-excel/releases/latest";
  assert.equal(page.click(href, 1), false);
  assert.equal(page.click(href, 0, true), false);
  page.click(href, 2);
  page.click("https://example.com/");
  assert.deepEqual(page.events(), ["release_link_click", "release_link_click"]);
  assert.deepEqual(page.timers, []);
});
