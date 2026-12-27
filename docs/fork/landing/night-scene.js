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

// The SVG is a complete, readable example on its own. Animate only the marks
// on that sheet, using its viewBox coordinates so the pointer stays on a cell.
export function createNightScene(story, skyLight) {
  const aurora = skyLight && createAurora(skyLight);
  const signal = story.querySelector(".signal");
  const selection = story.querySelectorAll(".range rect");
  const bars = story.querySelectorAll(".bar");
  const amounts = story.querySelectorAll(".amount");
  const pointer = story.querySelector(".agent-pointer");
  const scanner = story.querySelector(".scanner");
  const south = story.querySelector(".south");
  const band = story.querySelector(".hidden-band");
  const pending = story.querySelector(".in-progress");
  const reply = story.querySelector(".reply");
  const cat = story.querySelector(".desk-cat image");
  let previousSky = -1;
  let previousStage = "";

  function renderSheet(age, audit) {
    // Follow the selection with the bars. For the second file retain the
    // missing bar's outline so the difference stays visible after the scan.
    const reveal = audit ? ease((age - 1.55) / .55) : 0;
    for (let i = 0; i < bars.length; ++i) {
      const shown = audit ? 1 : ease((age - .34 - i * .32) / 1.12);
      const scale = audit && i === 1 ? 1 - ease(age / .55) : shown;
      bars[i].setAttribute("transform", "scale(1 " + scale + ")");
      const height = -Number(bars[i].getAttribute("y"));
      amounts[i].setAttribute("transform", "translate(0 " + height * (1 - shown) + ")");
      amounts[i].setAttribute("opacity", audit && i === 1 ? reveal : ease(shown * 3));
    }

    const sweep = ease((age - .4) / 1.35);
    for (const rect of selection) {
      rect.setAttribute("height", audit ? 0 : 38 * (1 + Math.round(2 * sweep)));
    }
    band.setAttribute("opacity", reveal);
    south.setAttribute("opacity", audit ? 1 - ease(age / .38) + reveal : 1);
    scanner.setAttribute("opacity", audit ? ease(age * 3) * (1 - reveal) : 0);
    scanner.setAttribute("transform", "translate(0 " + (116 + 91 * sweep) + ")");

    const travel = audit ? 0 : ease((age - 1.6) / .62);
    const pointX = 322 + 212 * travel;
    const pointY = audit ? 116 + 91 * sweep : 188 + 76 * sweep - 105 * travel;
    pointer.setAttribute("transform", "translate(" + pointX + " " + pointY + ")");
    pointer.setAttribute("opacity", ease(age * 4) * (1 - ease((age - 2.2) / .36)));
  }

  return function paint(seconds) {
    const still = seconds === null;
    const t = still ? 4 : seconds;
    const phase = t % 14;
    const audit = phase >= 7;
    const age = phase % 7;
    const busy = age < 2.6;
    const entering = age < 3.05;
    const stage = (audit ? "compare" : "chart") + (busy ? "-working" : entering ? "-reply" : "-done");
    const skyFrame = Math.floor(t * 15);
    if (!still && skyFrame !== previousSky) {
      aurora?.(t);
      previousSky = skyFrame;
    }
    // A packet follows the connector from the prompt to the workbook.
    signal.setAttribute("stroke-dashoffset", still ? 0 : 14 - 114 * ((age % 1.75) / 1.75));
    cat.setAttribute("transform", "translate(0 " + (still ? 0 : 2 * Math.sin(t * 2)) + ")");
    if (previousStage !== stage) {
      story.classList.toggle("audit", audit);
      story.classList.toggle("busy", busy);
      pending.textContent = audit ? "Comparing files…" : "Building chart…";
    }
    if (busy || previousStage !== stage) renderSheet(age, audit);
    if (entering || previousStage !== stage) {
      const rise = 1 - ease((age - 2.6) / .45);
      reply.style.transform = "translateY(" + (busy ? 0 : 6 * rise) + "px)";
      reply.style.opacity = String(busy ? .93 : 1 - .15 * rise);
    }
    previousStage = stage;
  };
}
