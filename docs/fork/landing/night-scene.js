// All coordinates follow the 1536 × 1024 illustration. The overlay uses half
// resolution so the moving pixels match the artwork at every viewport size.
export function createNightScene(ctx, skyLight) {
  const mint = "#8fffc1";
  const gold = "#ffca71";
  const pixel = n => Math.round(n / 4) * 4;
  const clamp = n => Math.min(1, Math.max(0, n));
  const ease = n => clamp(n) ** 2 * (3 - 2 * clamp(n));
  function rect(x, y, w, h, color) {
    ctx.fillStyle = color;
    ctx.fillRect(x, y, w, h);
  }

  function glow(x, y, radius, color) {
    const light = ctx.createRadialGradient(x, y, 0, x, y, radius);
    light.addColorStop(0, color);
    light.addColorStop(1, color.slice(0, 7) + "00");
    rect(x - radius, y - radius, radius * 2, radius * 2, light);
  }

  function star(x, y, size, color) {
    const r = pixel(size);
    glow(x, y, size * 2.8, color + "50");
    rect(x - r, y - 2, r * 2, 4, color);
    rect(x - 2, y - r, 4, r * 2, color);
    rect(x - 4, y - 4, 8, 8, "#fffde6");
  }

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

  const stars = [[209,50], [250,142], [322,70], [540,34], [530,257], [541,166],
    [606,76], [1369,54], [1432,110], [1414,278], [302,390], [506,182], [725,54]];
  function sky(t) {
    for (const [x,y] of stars) {
      const brightness = (.5 + .5 * Math.sin(t * (1.3 + y % 3 / 2) + x)) ** 4;
      ctx.globalAlpha = brightness;
      star(x, y, 6 + brightness * 11, x % 3 ? mint : gold);
    }
    // A moon travels on the tilted ring, disappearing behind the planet.
    const phase = t * .84;
    const dx = 104 * Math.cos(phase);
    const dy = 17 * Math.sin(phase);
    const x = pixel(414 + dx * .93 + dy * .36);
    const y = pixel(121 - dx * .36 + dy * .93);
    ctx.globalAlpha = dy > 0 ? 1 : ease((Math.abs(dx) - 46) / 18);
    star(x, y, 10, gold);
    ctx.globalAlpha = 1;

    // Stagger the streaks, with a much fainter companion on the same trajectory.
    for (const delay of [0, .34]) {
      const p = ((t + .34) % 8.5 - delay) / 1.65;
      if (p <= 0 || p >= 1) continue;
      const x = pixel(657 - p * 466 - delay * 310);
      const y = pixel(4 + p * 224 - delay * 32);
      const strength = ease(p * 6) * ease((1 - p) * 4) * (delay ? .48 : 1);
      const length = delay ? 12 : 26;
      for (let i = length; i > 0; i--) {
        ctx.globalAlpha = strength * (1 - i / length);
        rect(x + i * 6, y - pixel(i * 2.9), 8, i < 9 ? 6 : 4, i < 7 ? "#efffd1" : "#51edcc");
        if (i % 3 === 0) rect(x + i * 6, y - i * 2, 4, 4, mint);
      }
      ctx.globalAlpha = strength;
      star(x, y, delay ? 7 : 15, mint);
      ctx.globalAlpha = 1;
    }
  }

  // Repaint just the still wisp with the mountain silhouette, then let each
  // new puff rise from the same point on the coffee and disperse at the top.
  const ridge = new Path2D("M356 464H444V497H456V592L411 610V614H372V597L403 576L356 552Z");
  const dusk = ctx.createLinearGradient(0, 464, 0, 614);
  dusk.addColorStop(0, "#04151f");
  dusk.addColorStop(.42, "#02131e");
  dusk.addColorStop(.5, "#030e16");
  dusk.addColorStop(1, "#020e16");
  function coffee(t) {
    ctx.fillStyle = dusk;
    ctx.fill(ridge);
    glow(407, 635, 65, "#f6854039");
    for (let strand = 0; strand < 2; strand++) {
      for (let i = 0; i < 40; i++) {
        const p = i / 40;
        const wave = Math.sin(10 * p - 2.5 * t + strand * 2.4);
        const x = 398 + strand * 17 + 20 * p + wave * (8 + 30 * p) + Math.sin(6 * p - t) * 17 * p;
        const y = 629 - i * 5;
        const width = 8 + pixel(12 * Math.sin(Math.PI * p));
        ctx.globalAlpha = .52 * (1 - p) * (strand ? .64 : 1);
        rect(pixel(x), y, width, 6, "#ffc586");
        rect(pixel(x) - 4, y, 4, 5, "#ffeaca");
      }
    }
    ctx.globalAlpha = 1;
  }

  // Local screen axes follow the sloping bezel. Clip the light sweep and
  // spreadsheet at the glass edge so the cat's paw stays in front of it.
  const glass = new Path2D("M699 336L902 332L906 339H982L989 332L1082 333Q1110 334 1106 361L1089 628Q1086 662 1050 658L679 640Q649 638 656 601L676 377Q680 343 699 336Z");
  const columns = [[2, 3, 7, 5, 4], [9, 8, 7, 5, 9], [5, 8, 3, 6, 6], [6, 13, 7, 9, 14]];
  const sums = columns.map(column => column.reduce((a, b) => a + b));
  const totals = columns[0].map((_, i) => columns.reduce((total, column) => total + column[i], 0));
  const cellsPerSecond = 2.45;
  function spreadsheet(t) {
    // Animate filling a column, carry its result into the chart and start again.
    const pos = (t * cellsPerSecond + 10) % 25;
    const col = Math.floor(pos / 5) + 1;
    const row = Math.floor(pos % 5);
    const fade = 1 - ease((pos - 23) / 2);
    for (let j = 0; j < 6; j++) {
      const x = 12 + j * 64;
      rect(x, 65, 60, 23, j === col ? gold : "#56e766");
      for (let i = 0; i < 5; i++) {
        const y = 94 + i * 34;
        rect(x, y, 60, 30, j === 0 ? "#228044" : i === row || j === col ? "#14603d" : "#084329");
        if (j === 0) {
          rect(x + 10, y + 12, 24 + i * 4, 6, mint);
          continue;
        }
        const index = (j - 1) * 5 + i;
        const width = j === 5 ? totals[i] * 1.4 : columns[j - 1][i] * 3.4;
        const fill = ease((pos - index) * 3);
        ctx.globalAlpha = .21 + .79 * fade * fill;
        rect(x + 6, y + 10, pixel(width), 10, j === 5 ? gold : mint);
        ctx.globalAlpha = 1;
      }
    }
    const x = 12 + col * 64, y = 94 + row * 34;
    glow(x + 30, y + 15, 97, "#baff5852");
    rect(x - 4, y - 4, 68, 38, "#fffbb3");
    rect(x, y, 60, 30, "#ed9e2f");
    rect(x + 7, y + 9, 36, 10, "#ffe88a");
    rect(x + 56, y + 26, 10, 10, "#fffed2");

    // The last column sums a row. The others fill down the sheet.
    for (let j = 0; j < 4; j++) {
      const h = 8 + pixel(.76 * sums[j] * ease((pos - j * 5) / 5) * fade);
      rect(284 + j * 29, 55 - h, 22, h, j === col - 1 ? gold : "#59f589");
      rect(284 + j * 29, 55 - h, 22, 4, "#efffc2");
    }
    ctx.font = "bold 30px Consolas, monospace";
    ctx.fillStyle = mint;
    ctx.fillText("fx", 22, 48);
    const letter = "ABCDEF"[col];
    const range = col === 5 ? "B" + (row + 2) + ":E" + (row + 2) : letter + "2:" + letter + "6";
    ctx.font = "bold 28px Consolas, monospace";
    ctx.fillText("=SUM(" + range + ")", 72, 48, 194);
    rect(72, 54, pixel(194 * pos / 25), 4, mint);
  }

  const kitten = [
    "##             ##",
    "#+#           #+#",
    "#++##       ##++#",
    "#+++#########+++#",
    "##+###########+##",
    "#################",
    "#################",
    "###   #####   ###",
    "###   #####   ###",
    "#++#####*#####++#",
    "####### # #######",
    " ############### ",
    "   ###########   "
  ];
  function heart(x, y) {
    glow(x + 18, y + 12, 58, "#ff926868");
    rect(x, y, 15, 8, "#ff956d");
    rect(x + 21, y, 15, 8, "#ff956d");
    for (let i = 0; i < 4; i++) rect(x + 5 * i, y + 8 + i * 6, 36 - 10 * i, 6, "#ff956d");
  }

  function catPortrait(age) {
    const blink = age < .22 || age > 1.1 && age < 1.32;
    const lift = pixel(9 * Math.sin(age * 5) - 30 * (1 - ease(age * 5)));
    for (let i = 0; i < kitten.length; i++) {
      for (let j = 0; j < kitten[i].length; j++) {
        const dot = kitten[i][j];
        const x = 80 + j * 14, y = 52 + i * 14 - lift;
        if (dot === " " && !(blink && i === 7)) continue;
        rect(x, y, 14, 14, dot === "+" ? "#fdaa66" : dot === "*" ? "#80414b" : "#7ffb9f");
      }
    }
    for (const x of [36, 342]) {
      const y = pixel(108 + 28 * Math.sin(age * 4 + x));
      heart(x, y);
    }
  }

  // Timings are seconds of visible playback. No focus changes, live workbook,
  // timers or input events are needed to follow the saved-file comparison.
  const portraitAt = 4.8;
  const loadAt = 7.1;
  const salesAt = 8;
  const chartAt = 17;
  const period = 21;
  const sales = [["North", 120], ["South", 80], ["West", 150]];

  function label(text, x, y, color = mint, size = 36) {
    ctx.fillStyle = color;
    ctx.font = "bold " + size + "px Consolas, monospace";
    ctx.fillText(text, x, y);
  }

  function comparison(age) {
    // Fold the hidden row, scan the saved rows, then outline what was found.
    const found = age >= 5.85;
    const folded = ease((age - 2.6) / .55) - ease((age - 5.8) / .55);
    label(found ? "Row 8 hidden" : age < 3 ? "Sales / Before" : "Sales / After", 25, 46, gold);
    rect(24, 58, 350, 4, "#46975e");
    if (found) {
      ctx.globalAlpha = 1 - folded;
      rect(20, 112, 362, 42, gold);
      ctx.globalAlpha = 1;
    }
    for (let i = 0; i < sales.length; i++) {
      const [region, amount] = sales[i];
      const y = 100 + i * 44 - (i === 2 ? pixel(folded * 44) : 0);
      const color = i === 1 && found ? "#012914" : mint;
      ctx.globalAlpha = ease((age - i * .12) * 5) * (i === 1 ? 1 - folded : 1);
      label((7 + i) + " " + region, 28, y, color);
      label("$" + amount, 278, y, color);
      ctx.globalAlpha = 1;
    }
    if (age > 4.35 && !found) {
      const y = pixel(60 + (age - 4.35) * 94);
      rect(22, y, 352, 4, gold);
      glow(190, y, 104, "#ffc16b5c");
    }
    rect(24, 207, 350, 4, "#46975e");
    label(found ? "Values unchanged" : age < 3 ? "Visible    $350" : "Visible    $270", 25, 250, "#fff5b9", 34);
  }

  function chart(age) {
    label("All sales", 26, 47, mint);
    rect(24, 206, 352, 4, mint);
    for (let i = 0; i < sales.length; i++) {
      const [region, amount] = sales[i];
      const x = 28 + i * 122;
      const progress = ease((age - i * .28) / 1.15);
      const height = pixel(amount * .72 * progress);
      const color = i === 2 ? gold : mint;
      rect(x + 10, 206 - height, 78, height, i === 2 ? "#d4862e" : "#1caf64");
      rect(x + 10, 202 - height, 78, 4, color);
      label(region, x, 248, color, 31);
      ctx.globalAlpha = progress;
      label("$" + amount, x + 8, 190 - height, color, 32);
      ctx.globalAlpha = 1;
    }
  }

  function monitor(t, phase) {
    ctx.save();
    ctx.clip(glass);
    rect(640, 320, 480, 360, "#002517");
    glow(814, 544, 350, "#006937a6");
    ctx.transform(1, .04, -.067, 1, 682, 346);
    // Each new picture opens from the phosphor line at the centre.
    const start = [chartAt, salesAt, loadAt, portraitAt, 0].find(cue => phase >= cue);
    const aperture = start === 0 && t < period ? 1 : ease((phase - start) * 2.8);
    ctx.save();
    ctx.beginPath();
    ctx.rect(-24, 138 - 165 * aperture, 480, 330 * aperture);
    ctx.clip();
    if (phase < portraitAt) spreadsheet(phase);
    else if (phase < loadAt) catPortrait(phase - portraitAt);
    else if (phase < salesAt) {
      const width = 392 * ease((phase - loadAt) * 1.35);
      glow(200, 140, 136, "#3bffc358");
      rect(200 - width / 2, 136, width, 6, mint);
    } else if (phase < chartAt) comparison(phase - salesAt);
    else chart(phase - chartAt);
    ctx.restore();
    if (aperture < 1) {
      ctx.globalAlpha = 1 - aperture;
      rect(12, 135, 386, 6, mint);
      ctx.globalAlpha = 1;
    }
    const beam = (t * 92) % 380 - 70;
    for (let i = 0; i < 6; i++) {
      ctx.globalAlpha = .024 * (6 - i);
      rect(-24, beam - 6 * i, 480, 6, mint);
    }
    ctx.globalAlpha = 1;
    for (let i = 0; i < 320; i += 6) rect(-24, i, 480, 2, "#00130839");
    glow(8, 10, 88, "#b4ffc8a8");
    ctx.restore();
  }

  function dreams(t, phase) {
    // The amber cat on the desk dreams in spreadsheet green.
    for (let i = 0; i < 3; i++) {
      const heartTime = phase - portraitAt - i * .38;
      const dreaming = heartTime >= 0 && heartTime < 1.75;
      const p = dreaming ? heartTime / 1.75 : (t / 3.4 + i / 3) % 1;
      const x = pixel(651 - 75 * p + 10 * Math.sin(6 * p));
      const y = pixel(199 - 142 * p);
      ctx.globalAlpha = Math.sin(Math.PI * p) * (dreaming ? 1 : .83);
      if (dreaming) heart(x, y - 25);
      else label("z", x, y, "#f7e2a5", 26 + pixel(30 * p));
    }
    ctx.globalAlpha = 1;
  }

  function readDisk(age) {
    if (age <= 0 || age > 1.7) return;
    ctx.globalAlpha = Math.sin(age * Math.PI / 1.7);
    glow(308, 833, 114, "#ffaf407a");
    for (let i = 0; i < 24; i++) {
      const p = (age - i * .028) / .95;
      if (p < 0 || p > 1) continue;
      const x = pixel(308 + p * 631);
      const y = pixel(833 - p * 107 - Math.sin(Math.PI * p) * (115 + i % 4 * 13));
      ctx.globalAlpha = (1 - i / 26) * ease((1 - p) * 9);
      if (i === 0) star(x, y, 15, gold);
      else rect(x, y, 12, 8, i % 2 ? mint : gold);
    }
    ctx.globalAlpha = Math.sin(age * Math.PI / 1.7);
    glow(939, 728, 152, "#ffbb5096");
    rect(874, 719, 136 * ease(age), 7, "#ffdc75");
    ctx.globalAlpha = 1;
  }

  function lights(t) {
    const beat = t * cellsPerSecond;
    for (let i = 0; i < 10; i++) {
      const age = (beat + 10 - (i * 3) % 10) % 10;
      if (age >= 1.65) continue;
      const x = 515 + i * 40, y = 800 + i * 2.8;
      ctx.globalAlpha = 1 - ease(age / 1.65);
      glow(x, y, 65, "#66ff86cc");
      rect(x - 9, pixel(y) - 6, 23, 8, "#deff9c");
    }
    const enter = beat % 5;
    if (enter < 1 && beat >= 5) {
      ctx.globalAlpha = 1 - ease(enter);
      glow(974, 850, 79, "#ff8e1ae6");
      rect(953, 842, 40, 8, "#fff59d");
    }
    ctx.globalAlpha = 1;
    const intensity = .5 + .5 * Math.sin(t * 2.4);
    glow(1082, 733, 39 + 21 * intensity, "#77ff92a0");
    glow(1083, 731, 16, "#fcffe8ba");
  }

  let previousSky = -1;
  return function paint(t) {
    const phase = t % period;
    const skyFrame = Math.floor(t * 15);
    if (skyFrame !== previousSky) aurora(t);
    previousSky = skyFrame;
    ctx.setTransform(.5, 0, 0, .5, 0, 0);
    ctx.clearRect(0, 0, 1536, 1024);
    sky(t);
    dreams(t, phase);
    coffee(t);
    lights(t);
    monitor(t, phase);
    readDisk(phase - loadAt);
  };
}
