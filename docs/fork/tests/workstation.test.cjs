// Load the page controller with a clock spy instead of the animated renderer.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const controller = fs.readFileSync(path.join(__dirname, "../landing/workstation.js"), "utf8")
  .replace(/^import .*?;\r?\n/, "");

function scene(reduced) {
  const preference = Object.assign(new EventTarget(), { matches: reduced });
  const control = Object.assign(new EventTarget(), { classList: { toggle() {} }, setAttribute() {} });
  const sheet = Object.assign(new EventTarget(), { dataset: { view: "vba" } });
  const choices = { querySelectorAll: () => [sheet] };
  const story = { querySelector: () => choices };
  const night = { querySelector: s => s === ".story" ? story : control };
  const ribbon = { getContext: () => null };
  const frames = new Set();
  let time;
  vm.runInNewContext(controller, {
    document: Object.assign(new EventTarget(), {
      documentElement: { classList: { toggle() {} } },
      querySelector: s => s === ".night" ? night : ribbon,
    }),
    window: {},
    matchMedia: () => preference,
    snapshots: { vba: 11 },
    createNightScene: () => seconds => { time = seconds; },
    requestAnimationFrame(fn) { frames.add(fn); return fn; },
    cancelAnimationFrame(fn) { frames.delete(fn); },
  });
  return {
    control, frames,
    time: () => time,
    pick: () => sheet.dispatchEvent(new Event("click")),
    reduce(matches) { preference.matches = matches; preference.dispatchEvent(new Event("change")); },
  };
}

test("a chosen sheet stays selected when the system motion preference changes", () => {
  for (const reduced of [false, true]) {
    const view = scene(reduced);
    assert.equal(view.time(), reduced ? null : 0);
    view.pick();
    assert.equal(view.time(), 11);
    view.reduce(true);
    assert.equal(view.time(), 11);
    assert.equal(view.control.hidden, true);
    view.reduce(false);
    assert.equal(view.time(), 11);
    assert.equal(view.frames.size, 0);
    view.control.dispatchEvent(new Event("click"));
    assert.equal(view.frames.size, 1);
    view.reduce(true);
    assert.equal(view.frames.size, 0);
    assert.equal(view.time(), null);
  }
});
