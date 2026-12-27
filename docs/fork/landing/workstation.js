import { createNightScene, snapshots } from "./night-scene.js";

// Watch the illustration itself. The first lines of a tall panel can appear
// long before the formula arrow or the sales rows are visible.
function observePanels() {
  const threshold = .8;
  const panel = ".preview, .sheet, .capabilities article";
  const pending = new Set(document.querySelectorAll(".preview, .sheet tbody, .trace, .report, .revision"));
  const root = document.documentElement;
  let entrances;
  let offset;

  function reveal(entries, observer) {
    if (observer !== entrances) return;
    for (const { target, intersectionRatio } of entries) {
      if (intersectionRatio < threshold) continue;
      observer.unobserve(target);
      pending.delete(target);
      target.closest(panel).classList.replace("folded", "unfolded");
    }
    if (!pending.size) headerChanges.disconnect();
  }

  // Use the same clearance as anchor navigation when scrolling back up.
  // IntersectionObserver margins are fixed, so rewatch only unseen panels.
  function syncClearance() {
    const height = root.style.getPropertyValue("--header-height") || "0px";
    if (height === offset) return;
    offset = height;
    entrances?.disconnect();
    entrances = new IntersectionObserver(reveal, { threshold, rootMargin: `-${height} 0px 0px` });
    for (const target of pending) entrances.observe(target);
  }

  const headerChanges = new MutationObserver(syncClearance);
  headerChanges.observe(root, { attributes: true, attributeFilter: ["style"] });
  for (const target of pending) target.closest(panel).classList.add("folded");
  syncClearance();
}

function start() {
  const scene = document.querySelector(".night");
  const story = scene.querySelector(".story");
  const ribbon = document.querySelector("#aurora");
  const control = scene.querySelector(".motion-control");
  const skyLight = ribbon.getContext("2d");
  const paint = createNightScene(story, skyLight);
  const preference = matchMedia("(prefers-reduced-motion: reduce)");
  let playing = true;
  let inspecting = false;
  let visible = false;
  let frame = null;
  let last = null;
  let clock = 0;

  function draw(now) {
    frame = requestAnimationFrame(draw);
    const dt = last === null ? 0 : now - last;
    if (last !== null && dt < 1000 / 30 - 1) return;
    // Dropped frames must not slow the story. Suspension clears last below
    // so time spent off screen or paused never advances the playhead.
    clock += dt / 1000;
    last = now;
    paint(clock);
  }

  function animate() {
    return playing && !preference.matches;
  }

  function syncFrame() {
    if (animate() && visible && !document.hidden) {
      if (frame === null) frame = requestAnimationFrame(draw);
    } else {
      if (frame !== null) cancelAnimationFrame(frame);
      frame = last = null;
    }
  }

  function syncMotion() {
    const ready = !preference.matches;
    control.hidden = !ready;
    control.classList.toggle("paused", !playing);
    control.title = playing ? "Pause animations" : "Play animations";
    control.setAttribute("aria-label", control.title);
    // Reduced motion defaults to the finished dashboard. A sheet chosen
    // explicitly stays selected through changes to the system preference.
    ribbon.hidden = !ready || !skyLight;
    paint(ready || inspecting ? clock : null);
    document.documentElement.classList.toggle("motion-on", animate());
    syncFrame();
  }

  if ("IntersectionObserver" in window) {
    observePanels();
    new IntersectionObserver(entries => {
      visible = entries[entries.length - 1].isIntersecting;
      syncFrame();
    }).observe(scene);
  } else {
    visible = true;
  }
  const choices = story.querySelector(".sheet-choices");
  choices.hidden = false;
  for (const button of choices.querySelectorAll("[data-view]")) {
    button.addEventListener("click", () => {
      inspecting = true;
      playing = false;
      clock = snapshots[button.dataset.view];
      syncMotion();
    });
  }
  control.addEventListener("click", () => {
    inspecting = false;
    playing = !playing;
    syncMotion();
  });
  document.addEventListener("visibilitychange", syncFrame);
  preference.addEventListener("change", syncMotion);
  syncMotion();
}

start();
