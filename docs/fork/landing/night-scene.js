function createAurora(skyLight) {
  // Pixel-wide curtains above the title. Draw to a small backing surface so
  // a wide monitor doesn't add work to the sky on each frame.
  const ribbon = skyLight.canvas;
  const curtains = ["#3698e1", "#25fdae"].map(color => {
    const gradient = skyLight.createLinearGradient(0, -50, 0, 5);
    gradient.addColorStop(0, color + "00");
    gradient.addColorStop(.85, color + "7a");
    gradient.addColorStop(.91, color + "ec");
    gradient.addColorStop(1, color + "00");
    return gradient;
  });
  function aurora(t) {
    skyLight.clearRect(0, 0, ribbon.width, ribbon.height);
    for (let layer = 0; layer < curtains.length; layer++) {
      skyLight.fillStyle = curtains[layer];
      const drift = t * .46 + layer * 2;
      for (let x = 0; x < ribbon.width; x++) {
        const hill = Math.sin(x * .042 + drift);
        const fold = Math.sin(x * .09 + 2.8 * hill + drift);
        const bottom = 38 + 12 * hill + 6 * fold + 7 * Math.cos(x * .02 - drift);
        const flicker = .78 + .22 * Math.sin(x * 2.3 + drift);
        skyLight.globalAlpha = flicker * (.25 + .22 * fold + .15 * (1 + hill));
        skyLight.setTransform(1, 0, 0, 1, x, Math.round(bottom));
        skyLight.fillRect(0, -50, 1, 55);
      }
    }
    skyLight.resetTransform();
  }
  return aurora;
}

function ease(n) {
  const x = Math.min(1, Math.max(0, n));
  return x * x * (3 - 2 * x);
}

const duration = 22.5;

function attr(element, name, value) {
  if (element.getAttribute(name) !== String(value)) element.setAttribute(name, value);
}

function chatTrack(message) {
  const cues = [...message.querySelectorAll("[data-at]")].reverse();
  let active = message.querySelector(".current");
  const check = message.querySelector("svg:last-child path");
  const icons = {
    fail: "M4 4l12 12M16 4 4 16",
    pass: "m3 10 5 5L18 5",
    working: "M10 2a8 8 0 1 1-8 8"
  };
  return t => {
    const cue = cues.find(span => Number(span.dataset.at) <= t);
    if (active !== cue) {
      active.classList.remove("current");
      active = cue;
      active.classList.add("current");
      if (check) {
        const state = cue.dataset.state || "working";
        message.dataset.state = state;
        check.setAttribute("d", icons[state]);
        check.removeAttribute("transform");
      }
    }
    const age = t - Number(cue.dataset.at);
    if (check && message.dataset.state === "working") {
      check.setAttribute("transform", "rotate(" + 320 * t + " 10 10)");
    }
    const offset = 5 * (1 - ease(age / .32));
    message.style.transform = offset ? "translateY(" + offset + "px)" : "";
  };
}

function move(element, x, y = 0) {
  attr(element, "transform", "translate(" + x + " " + y + ")");
}

// Pausing on any sheet, including with reduced motion, shows the finished
// cells, the corrected source or the verified chart at a stable point in time.
export const snapshots = { shifts: 13.35, vba: 11.25, weekly: 20 };

function drawWorkbook(story) {
  const book = story.querySelector(".worksheet");
  const buttons = book.querySelectorAll("[data-view]");
  const modules = book.querySelectorAll(".module");
  const lines = [...book.querySelectorAll(".source span:not(.fix)")];
  const fix = book.querySelector(".fix");
  const test = book.querySelector(".test-run");
  const input = test.querySelector("span");
  const result = test.querySelector("strong");
  const values = book.querySelectorAll(".fx-line span, .roster td span");
  const bars = book.querySelectorAll(".bars div");

  function setText(node, text) {
    if (node.textContent !== text) node.textContent = text;
  }

  return t => {
    const sheet = t < 1.5 ? "shifts" : t < 11.65 ? "vba" : t < 13.7 ? "shifts" : "weekly";
    if (book.dataset.sheet !== sheet) {
      book.dataset.sheet = sheet;
      for (const button of buttons) attr(button, "aria-pressed", button.dataset.view === sheet);
    }
    if (sheet === "shifts") {
      values.forEach((value, i) => value.hidden = t < 11.9 + .29 * i);
    } else if (sheet === "vba") {
      const name = "ShiftLogic".slice(0, Math.floor(10 * ease((t - 1.55) / .77))) || "Module1";
      for (const node of modules) setText(node, name);
      lines.forEach((line, i) => {
        const cut = Math.round(100 * (1 - ease((t - 2.6 - .41 * i) / .4)));
        line.style.clipPath = "inset(0 " + cut + "% 0 0)";
      });
      fix.hidden = t < 8.1;
      fix.style.clipPath = "inset(0 " + Math.round(100 * (1 - ease(t - 8.1))) + "% 0 0)";
      const failed = t >= 6.3 && t < 8.1;
      const passed = t >= 10.4 || (t >= 4.8 && t < 5.6);
      test.classList.toggle("failed", failed);
      test.classList.toggle("passed", passed);
      setText(input, t < 5.6 ? "08:00 → 16:00" : "22:00 → 06:00");
      setText(result, failed ? "−16 h ×" : passed ? "8 h ✓" : t < 4.8 ? "Test" : "…");
    } else {
      bars.forEach((bar, i) => {
        bar.style.setProperty("--level", ease((t - 13.7 - .36 * i) / 1.02));
        bar.classList.toggle("verified", t >= 18.15 + .5 * i);
      });
    }
  };
}

export function createNightScene(story, skyLight) {
  const aurora = skyLight && createAurora(skyLight);
  const signal = story.querySelector(".signal");
  const cat = story.querySelector(".desk-cat image");
  const ask = chatTrack(story.querySelector(".ask"));
  const reply = chatTrack(story.querySelector(".reply"));
  const workbook = drawWorkbook(story);
  let previousSky = -1;
  return function paint(seconds) {
    const still = seconds === null;
    const t = still ? snapshots.weekly : seconds % duration;
    const skyFrame = Math.floor(seconds * 15);
    if (!still && skyFrame !== previousSky) {
      aurora?.(seconds);
      previousSky = skyFrame;
    }
    signal.setAttribute("stroke-dashoffset", still ? 0 : 14 - 114 * ((t % 1.75) / 1.75));
    move(cat, 0, still ? 0 : 2 * Math.sin(seconds * 2));
    ask(still ? 1 : t);
    reply(t);
    workbook(t);
  };
}
