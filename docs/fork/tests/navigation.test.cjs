const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const script = fs.readFileSync(path.join(__dirname, "../landing/page.js"), "utf8");

function page(position = "sticky") {
  const header = { contains: () => false, getBoundingClientRect: () => ({ bottom: 65 }) };
  const element = (top, visibleFocus = true, height = 44) => ({
    matches: selector => selector === ":focus-visible" && visibleFocus,
    getBoundingClientRect: () => ({ top, bottom: top + height }),
  });
  const main = element(-3400);
  const frames = [];
  const scrolls = [];
  let onFocus;
  const document = {
    querySelector: selector => selector === ".site-header" ? header : null,
    getElementById: id => id === "content" ? main : null,
    addEventListener(type, callback) {
      if (type === "focusin") onFocus = callback;
    },
  };
  vm.runInNewContext(script, {
    document, window: { innerHeight: 320, scrollBy: (x, y) => scrolls.push([x, y]) },
    requestAnimationFrame: callback => frames.push(callback),
    getComputedStyle: () => ({ position }),
  });
  return {
    main, element, scrolls,
    focus(target) {
      document.activeElement = target;
      onFocus({ target });
    },
    render() { frames.splice(0).forEach(callback => callback()); },
  };
}

test("a pointer press that focuses the main landmark keeps the link under the pointer", () => {
  const p = page();
  p.focus(p.main);
  p.render();
  assert.deepEqual(p.scrolls, []);
});

test("only the current control hidden beneath the sticky header needs a scroll", () => {
  const p = page();
  p.focus(p.element(10));
  p.focus(p.element(200));
  p.render();
  assert.deepEqual(p.scrolls, []);
  p.focus(p.element(40));
  p.render();
  assert.deepEqual(p.scrolls, [[0, -33]]);
});

test("reverse tabbing on short screens reveals the label above the viewport", () => {
  const p = page("static");
  p.focus(p.element(-54));
  p.render();
  assert.deepEqual(p.scrolls, [[0, -62]]);
  p.focus(p.element(40));
  p.render();
  assert.equal(p.scrolls.length, 1);
});

test("a pointer press on a partially visible link does not move it before release", () => {
  const p = page();
  p.focus(p.element(40, false));
  p.render();
  assert.deepEqual(p.scrolls, []);
});

test("tabbing forward brings the bottom of the focused control into view", () => {
  const p = page("static");
  p.focus(p.element(299, true, 87));
  p.render();
  assert.deepEqual(p.scrolls, [[0, 74]]);
});

test("an oversized control keeps its top in view below the header", () => {
  const p = page();
  p.focus(p.element(150, true, 370));
  p.render();
  assert.deepEqual(p.scrolls, [[0, 77]]);
});
