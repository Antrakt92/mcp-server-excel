import { createNightScene } from "./night-scene.js";

// The cat follows the sheet selection as the reader moves down the page.
// Draw one pose per scroll frame. It needs no timer while the reader stops.
function sheetProgress() {
  const track = document.querySelector(".sheet-track");
  const cat = track.querySelector("canvas");
  const ctx = cat.getContext("2d");
  if (!ctx) return () => {};

  const sprite = [
    "            #     # ",
    " ##         ##   ## ",
    " #+        ##+####+#",
    "  #   ###*#*#*#*#*##",
    "  ###*###*#*########",
    "    ##*#######.###.#",
    "    #########+##.##+",
    "     #######+++++++ ",
    "     ## #    ## #   "
  ];
  const palette = { "#": "#ff9c43", "+": "#ffe9b0", "*": "#bb481d", ".": "#261730" };
  let lastY = 0;
  let frame = null;
  let enabled = false;

  function update() {
    frame = null;
    track.hidden = !enabled || window.scrollY <= 0;
    if (track.hidden) return;
    const page = document.documentElement;
    const span = Math.max(1, page.scrollHeight - page.clientHeight);
    const pixelsLeft = Math.max(0, Math.round((1 - window.scrollY / span) * track.clientWidth));
    const offset = Math.min(track.clientWidth - cat.clientWidth, pixelsLeft);
    track.style.transform = "translateX(" + (-offset) + "px)";
    const stride = Math.floor(window.scrollY / 35) % 4;
    if (window.scrollY !== lastY) cat.style.transform = window.scrollY > lastY ? "" : "scaleX(-1)";
    lastY = window.scrollY;
    ctx.clearRect(0, 0, cat.width, cat.height);
    for (let y = 0; y < sprite.length; y++) {
      for (let x = 0; x < sprite[y].length; x++) {
        const color = palette[sprite[y][x]];
        if (!color) continue;
        ctx.fillStyle = color;
        ctx.fillRect(x, y + stride % 2, 1, 1);
      }
    }
    ctx.fillStyle = palette["+"];
    const step = [0, 1, 0, -1][stride];
    for (const x of [5, 8, 13, 16]) ctx.fillRect(x + (x % 2 ? -step : step), 9 + stride % 2, 2, 1);
  }

  function schedule() {
    if (enabled && frame === null) frame = requestAnimationFrame(update);
  }
  window.addEventListener("scroll", schedule, { passive: true });
  window.addEventListener("resize", schedule);
  if ("ResizeObserver" in window) new ResizeObserver(schedule).observe(document.body);
  return active => {
    enabled = active;
    if (!active) track.hidden = true;
    schedule();
  };
}

function start() {
  const scene = document.querySelector(".night");
  const photo = scene.querySelector(".key-art");
  const canvas = scene.querySelector("#night-motion");
  const ribbon = document.querySelector("#aurora");
  const control = scene.querySelector(".motion-control");
  const ctx = canvas.getContext("2d");
  const skyLight = ribbon.getContext("2d");
  if (!ctx || !skyLight || !window.Path2D) return;

  const paint = createNightScene(ctx, skyLight);
  const progress = sheetProgress();
  const preference = matchMedia("(prefers-reduced-motion: reduce)");
  const accents = document.querySelectorAll(".sheet, .benefits article, .capabilities article, .packages article");
  let playing = true;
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
    return playing && !preference.matches && photo.naturalWidth > 0;
  }

  function syncFrame() {
    if (animate() && visible && !document.hidden) {
      if (frame === null) frame = requestAnimationFrame(draw);
    } else {
      if (frame !== null) cancelAnimationFrame(frame);
      frame = last = null;
    }
  }

  const sections = "IntersectionObserver" in window ? new IntersectionObserver(entries => {
    for (const entry of entries) {
      entry.target.classList.toggle("in-view", animate() && entry.isIntersecting);
    }
  }, { rootMargin: "0px 0px -6% 0px" }) : null;

  function syncMotion() {
    const ready = photo.naturalWidth > 0 && !preference.matches;
    control.hidden = !ready;
    control.classList.toggle("paused", !playing);
    control.title = playing ? "Pause animations" : "Play animations";
    control.setAttribute("aria-label", control.title);
    // Pause on the current frame for reading. A system preference for less
    // motion always restores the original artwork, even during playback.
    canvas.hidden = ribbon.hidden = !ready;
    progress(animate());
    for (const element of accents) {
      if (animate()) sections?.observe(element);
      else {
        sections?.unobserve(element);
        element.classList.remove("in-view");
      }
    }
    syncFrame();
  }

  if ("IntersectionObserver" in window) {
    new IntersectionObserver(entries => {
      visible = entries[entries.length - 1].isIntersecting;
      syncFrame();
    }).observe(scene);
  } else {
    visible = true;
  }
  control.addEventListener("click", () => {
    playing = !playing;
    syncMotion();
  });
  document.addEventListener("visibilitychange", syncFrame);
  preference.addEventListener("change", syncMotion);
  photo.addEventListener("load", syncMotion);
  photo.addEventListener("error", syncMotion);
  syncMotion();
}

start();
