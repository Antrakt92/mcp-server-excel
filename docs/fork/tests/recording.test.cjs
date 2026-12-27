// Exercise the real page script without loading media or contacting the network.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const script = fs.readFileSync(path.join(__dirname, "../landing/page.js"), "utf8");

function page({ desktop = false, reduced = false, saveData = false, blocked = false } = {}) {
  const size = Object.assign(new EventTarget(), { matches: desktop });
  const motion = Object.assign(new EventTarget(), { matches: reduced });
  const connection = Object.assign(new EventTarget(), { saveData });
  const play = new EventTarget();
  const summary = { hidden: true, querySelector: () => play };
  const captions = Object.assign(new EventTarget(), { setAttribute() {} });
  const video = Object.assign(new EventTarget(), {
    dataset: {}, textTracks: [{ mode: "disabled" }], paused: true, currentTime: 0,
    starts: 0, focus() { this.focused = true; },
    scrollIntoView(options) { this.scroll = options.block; },
    async play() {
      this.starts++;
      if (blocked) throw new Error("Playback blocked");
      this.paused = false;
      this.dispatchEvent(new Event("play"));
    },
    pause() {
      this.paused = true;
      this.dispatchEvent(new Event("pause"));
    }
  });
  let report;
  let focused;
  play.focus = () => { focused = play; };
  class Observer {
    constructor(callback) { report = callback; }
    observe() {}
    disconnect() {} // A previously queued notification may still arrive.
  }
  vm.runInNewContext(script, {
    document: {
      get activeElement() { return focused; },
      querySelector: selector => ({ ".audit-result": summary, ".caption-toggle": captions })[selector],
      getElementById: id => id === "audit-demo" ? video : null,
    },
    window: { IntersectionObserver: Observer },
    navigator: { connection }, IntersectionObserver: Observer,
    matchMedia: query => query.includes("prefers-reduced-motion") ? motion : size,
  });
  return {
    video, summary, captions,
    focusCaptions() { focused = captions; },
    playFocused: () => focused === play,
    visible: intersectionRatio => report?.([{ intersectionRatio }]),
    click: () => play.dispatchEvent(new Event("click")),
    resize(matches) { size.matches = matches; size.dispatchEvent(new Event("change")); },
    reduce() { motion.matches = true; motion.dispatchEvent(new Event("change")); },
  };
}

test("a compact screen leads with the result and never plays merely on rotation or scroll", () => {
  const demo = page();
  assert.equal(demo.summary.hidden, false);
  assert.equal(demo.video.hidden, true);
  assert.equal(demo.captions.hidden, true);
  demo.resize(true);
  demo.visible(1);
  assert.equal(demo.video.starts, 0);
  demo.click();
  assert.equal(demo.summary.hidden, true);
  assert.equal(demo.video.hidden, false);
  assert.equal(demo.captions.hidden, false);
  assert.equal(demo.video.focused, true);
  assert.equal(demo.video.scroll, "nearest");
  assert.equal(demo.video.starts, 1);
  assert.equal(demo.video.dataset.playbackMode, undefined);
  demo.resize(false);
  assert.equal(demo.video.paused, false);
  demo.captions.dispatchEvent(new Event("click"));
  assert.equal(demo.video.textTracks[0].mode, "showing");
});

test("resizing before playback cancels even a queued desktop autoplay", () => {
  const demo = page({ desktop: true });
  demo.visible(.4);
  demo.focusCaptions();
  demo.resize(false);
  assert.equal(demo.playFocused(), true);
  demo.resize(true);
  demo.visible(1);
  assert.equal(demo.summary.hidden, false);
  assert.equal(demo.video.starts, 0);
});

test("only automatic playback stops on reduced motion, narrow screens or leaving the page", () => {
  for (const stop of [d => d.reduce(), d => d.resize(false), d => d.visible(.2)]) {
    const demo = page({ desktop: true });
    demo.visible(.84);
    assert.equal(demo.video.starts, 0);
    demo.visible(.9);
    assert.equal(demo.video.dataset.playbackMode, "autoplay");
    assert.equal(demo.video.muted, true);
    assert.equal(demo.video.paused, false);
    stop(demo);
    assert.equal(demo.video.paused, true);
    assert.equal(demo.video.dataset.playbackMode, undefined);
    demo.visible(1);
    assert.equal(demo.video.starts, 1);
    demo.video.play();
    demo.visible(0);
    assert.equal(demo.video.paused, false);
  }
});

test("manual play and pause on desktop take priority over automatic playback", () => {
  const demo = page({ desktop: true });
  demo.video.play();
  demo.video.pause();
  demo.visible(1);
  demo.resize(false);
  assert.equal(demo.video.starts, 1);
  assert.equal(demo.summary.hidden, true);
  assert.equal(demo.video.paused, true);
});

test("reduced motion and data saving prevent automatic playback", () => {
  for (const setting of [{ reduced: true }, { saveData: true }]) {
    const demo = page({ desktop: true, ...setting });
    demo.visible(1);
    assert.equal(demo.video.starts, 0);
    demo.resize(false);
    assert.equal(demo.summary.hidden, false);
  }
});

test("blocked playback leaves native controls and captions available", async () => {
  for (const desktop of [false, true]) {
    const demo = page({ desktop, blocked: true });
    if (desktop) demo.visible(1);
    else demo.click();
    await Promise.resolve();
    assert.equal(demo.video.starts, 1);
    assert.equal(demo.video.paused, true);
    assert.equal(demo.video.dataset.playbackMode, undefined);
    assert.ok(!demo.video.hidden && !demo.captions.hidden);
  }
});
