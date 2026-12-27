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

// The static SVG is the finished weekly sheet. All motion shares the page's
// pause-aware clock, including the code reveal and the two chat bubbles.
const duration = 22.5;
const resetAt = duration - .75;
const exitEditorAt = 11.65;
const openChartAt = 14.15;

// Most layers hold still between transitions. Avoid invalidating their SVG
// layout when just the chat indicator or the sky is moving.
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

function opacity(element, value) {
  attr(element, "opacity", value);
}

function drawEditor(story) {
  const panel = story.querySelector(".editor");
  const moduleName = story.querySelector(".module");
  const typing = story.querySelector("#typing path");
  const edit = story.querySelector(".edit-line");
  const fix = story.querySelector(".fix");
  const tail = story.querySelector(".return-lines");
  const test = story.querySelector(".test-run");
  const input = story.querySelector(".test-input");
  const value = story.querySelector(".test-value");
  const badge = story.querySelector(".test-badge");
  const label = story.querySelector(".test-label");
  let previousResult;
  return t => {
    const closed = t >= exitEditorAt + .65;
    opacity(panel, closed ? 0 : 1);
    if (closed) return;
    const open = ease((t - 2.3) / .7);
    move(panel, 428 * (1 - open) + 629 * ease((t - exitEditorAt) / .65));
    const name = "ShiftLogic".slice(0, Math.floor(10 * ease((t - 1.55) / .62))) || "Module1";
    if (moduleName.textContent !== name) moduleName.textContent = name;

    // Reveal five lines in the initial function. Insert the midnight branch
    // above the return statement only after the overnight test fails.
    const lines = 5 * Math.min(1, Math.max(0, (t - 2.9) / 1.8));
    const height = 28 * Math.floor(lines);
    const width = Math.round(422 * (lines % 1));
    attr(typing, "d", lines === 5 ? "M198 94h422v170H198z" :
      `M198 94h422v${height}H198zM198 ${94 + height}h${width}v28H198z`);
    const insert = ease((t - 8.1) / .4);
    move(tail, 0, -28 * (1 - insert));
    opacity(fix, ease((t - 8.46) / .42));
    opacity(edit, ease((t - 6.3) / .26));
    move(edit, 0, 28 * insert);
    attr(edit, "fill", t < 8.1 ? "#59303e" : "#124539");

    const night = t >= 5.6;
    const failed = night && t < 10.4;
    const result = failed ? "failed" : night ? "fixed" : "day";
    if (result !== previousResult) {
      input.textContent = night ? "22:00 → 06:00" : "08:00 → 16:00";
      value.textContent = failed ? "−16 h" : "8 h";
      value.setAttribute("fill", failed ? "#ff9e9c" : "#87ffc4");
      badge.setAttribute("fill", failed ? "#66303b" : "#104433");
      label.setAttribute("fill", failed ? "#ffd0cc" : "#9affa9");
      label.textContent = failed ? "Expected 8 h" : night ? "3 / 3 passed" : "Passed";
      previousResult = result;
    }
    const run = night ? failed ? 6.15 : 10.4 : 4.65;
    const fade = failed ? ease((t - 8.1) / .35) : 0;
    opacity(test, ease((t - run) / .3) - fade);
  };
}

function drawSheets(story) {
  const roster = story.querySelector(".roster");
  const selection = story.querySelector(".selection");
  const inputs = story.querySelector(".inputs");
  const results = story.querySelectorAll(".results text");
  const address = story.querySelector(".address");
  const formula = story.querySelector(".formula");
  const tab = story.querySelector(".active-tab");
  const dashboard = story.querySelector(".dashboard");
  const moon = story.querySelector(".moon");
  const bars = story.querySelectorAll(".bar");
  const amounts = story.querySelectorAll(".amount");
  const saved = story.querySelector(".saved");
  const receipt = story.querySelector(".saved text");
  const checks = story.querySelectorAll(".bar-check");
  const total = story.querySelector(".total-check");
  opacity(roster, 1);
  let showingFormula;
  return t => {
    const review = t >= exitEditorAt && t < resetAt;
    if (showingFormula !== review) {
      address.textContent = review ? "D4" : "A1";
      formula.textContent = review ? "=ShiftHours(B4,C4)" : "Day";
      showingFormula = review;
    }
    const scan = t >= resetAt ? 0 : ease((t - .2) / 1.05);
    attr(selection, "x", review ? 382 : 44);
    attr(selection, "y", review ? 249 : 118);
    attr(selection, "width", review ? 238 : 104 + 117 * Math.round(2 * scan));
    attr(selection, "height", review ? 44 : 43 + 44 * Math.round(3 * scan));
    opacity(inputs, review ? 1 : 0);
    results.forEach((cell, i) => opacity(cell, review ? ease((t - 12.15 - i * .2) / .24) : 0));

    const build = ease((t - openChartAt) / .7);
    const reset = ease((t - resetAt) / .75);
    const editor = ease((t - 2.25) / .52) - ease((t - exitEditorAt) / .56);
    move(tab, 14 + 122 * editor + 244 * (build - reset), 336);
    move(dashboard, 620 * (1 - build + reset));
    move(moon, 0, 18 * (1 - ease((t - openChartAt - .4) / 1.25)));
    bars.forEach((bar, i) => {
      const growth = ease((t - openChartAt - .4 - .24 * i) / .89);
      attr(bar, "transform", "scale(1 " + growth + ")");
      move(amounts[i], 0, -Number(bar.getAttribute("y")) * (1 - growth));
      opacity(amounts[i], ease(2 * growth));
    });
    // Reveal a check for each row as the agent reads the saved results.
    const status = t >= 18 ? "Reopened" : "Saved";
    if (receipt.textContent !== status) receipt.textContent = status;
    const reopen = ease((t - 17.35) / .35) - ease((t - 18) / .25);
    opacity(saved, ease((t - 16.65) / .3) - reopen - reset);
    checks.forEach((mark, i) => opacity(mark, ease((t - 18.1 - i * .39) / .25)));
    opacity(total, ease((t - 19.15) / .35));
  };
}

export function createNightScene(story, skyLight) {
  const aurora = skyLight && createAurora(skyLight);
  const signal = story.querySelector(".signal");
  const cat = story.querySelector(".desk-cat image");
  const ask = chatTrack(story.querySelector(".ask"));
  const reply = chatTrack(story.querySelector(".reply"));
  const editor = drawEditor(story);
  const sheets = drawSheets(story);
  let previousSky = -1;
  return function paint(seconds) {
    const still = seconds === null;
    const t = still ? 20 : seconds % duration;
    const skyFrame = Math.floor(seconds * 15);
    if (!still && skyFrame !== previousSky) {
      aurora?.(seconds);
      previousSky = skyFrame;
    }
    signal.setAttribute("stroke-dashoffset", still ? 0 : 14 - 114 * ((t % 1.75) / 1.75));
    move(cat, 0, still ? 0 : 2 * Math.sin(seconds * 2));
    ask(still ? 1 : t);
    reply(t);
    editor(t >= resetAt ? 0 : t);
    sheets(t);
  };
}
