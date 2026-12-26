// The demo replays the two public sample workbooks. It never requests local file access.
const workstation = document.querySelector("#workstation");
const intro = workstation.querySelector(".hero-copy");
const playback = workstation.querySelector(".case");
const screenPanel = document.querySelector("#crt");
const caseContent = document.querySelector("#case-content");
const guesses = document.querySelector("#case-guess");
const nextFrame = document.querySelector("#case-next");
const guide = document.querySelector("#case-guide");
const floppy = document.querySelector("#floppy");
const cat = document.querySelector("#cat");
const staticLink = document.querySelector("#load-disk");
const loadDisk = document.createElement("button");
loadDisk.type = "button";
loadDisk.id = staticLink.id;
loadDisk.className = staticLink.className;
loadDisk.append(...staticLink.childNodes);
staticLink.replaceWith(loadDisk);
cat.hidden = floppy.hidden = false;

const slides = [
  {
    caption: "Sales / Before",
    title: "Three sales add up to $350.",
    note: "North brought in $120, South $80 and West $150. Open the next copy of the report and see if you can spot the difference.",
    rows: [["7 North", "$120"], ["8 South", "$80"], ["9 West", "$150"]],
    footer: "Visible   $350",
    next: "Open revision →"
  },
  {
    caption: "Sales / After",
    title: "Where did $80 go?",
    note: "North and West are still there. The visible amounts now add up to $270. What happened to South? Pick a guess or go straight to the comparison.",
    rows: [["7 North", "$120"], ["9 West", "$150"]],
    footer: "Visible   $270",
    next: "Compare files →"
  },
  {
    caption: "File comparison",
    title: "Row 8 was hidden.",
    note: "The saved files differ in row visibility. The comparison found no edits to values or formulas. Try the same check with the two sample workbooks.",
    rows: [["Values", "0"], ["Formulas", "0"], ["Visibility", "1"]],
    footer: "Sales / Row 8"
  }
];

const feedback = {
  deleted: "The South sale is still in the file.",
  edited: "The amount is still $80.",
  hidden: "You got it. South is still there."
};

let step = 0;
let trigger;

function showSlide(index, guess) {
  step = index;
  const slide = slides[index];
  document.querySelector("#case-step").textContent = (index + 1) + " / " + slides.length;
  document.querySelector("#case-title").textContent = slide.title;
  document.querySelector("#case-note").textContent = guess
    ? feedback[guess] + " Excel MCP found one visibility change on Sales and no edits to values or formulas."
    : slide.note;
  guesses.hidden = index !== 1;
  screenPanel.querySelector(".crt-caption").textContent = slide.caption;
  screenPanel.querySelector(".crt-rows").replaceChildren(...slide.rows.map(([label, amount]) => {
    const row = document.createElement("div");
    const number = document.createElement("span");
    number.textContent = amount;
    row.append(label, number);
    return row;
  }));
  screenPanel.querySelector(".crt-result").textContent = slide.footer;
  nextFrame.hidden = !slide.next;
  nextFrame.textContent = slide.next || "";
  guide.hidden = !!slide.next;
  caseContent.focus({ preventScroll: true });
  caseContent.scrollIntoView({ block: "nearest" });
}

function insertDisk(event) {
  trigger = event.currentTarget;
  intro.hidden = floppy.hidden = true;
  playback.hidden = screenPanel.hidden = false;
  workstation.classList.add("running");
  workstation.setAttribute("aria-labelledby", "case-title");
  showSlide(0);
}

function ejectDisk() {
  workstation.classList.remove("running");
  playback.hidden = screenPanel.hidden = true;
  intro.hidden = floppy.hidden = false;
  workstation.setAttribute("aria-labelledby", "headline");
  trigger.focus({ preventScroll: true });
  trigger.scrollIntoView({ block: "nearest" });
}

loadDisk.addEventListener("click", insertDisk);
floppy.addEventListener("click", insertDisk);
nextFrame.addEventListener("click", () => showSlide(step + 1));
for (const button of guesses.querySelectorAll("button")) {
  button.addEventListener("click", () => showSlide(2, button.dataset.guess));
}
document.querySelector("#case-eject").addEventListener("click", ejectDisk);
workstation.addEventListener("keydown", event => {
  if (event.key === "Escape" && !playback.hidden) ejectDisk();
});

let heartTimer;
cat.addEventListener("click", () => {
  clearTimeout(heartTimer);
  cat.classList.add("happy");
  cat.setAttribute("aria-label", "The cat is purring");
  heartTimer = setTimeout(() => {
    cat.classList.remove("happy");
    cat.setAttribute("aria-label", "Pet the cat");
  }, 1650);
});
