const finder = document.querySelector(".finder");
const search = document.querySelector("#filter");
const count = document.querySelector("#count");
const empty = document.querySelector("#no-results");
const groups = Array.from(document.querySelectorAll("#results section"), section => ({
  section,
  link: document.querySelector('.directory-body nav a[href="#' + section.id + '"]'),
  rows: Array.from(section.querySelectorAll("details"), row => ({
    row,
    tools: Array.from(row.querySelectorAll("dt code"), code => code.textContent),
    commands: new Set(Array.from(row.querySelectorAll("dt")).flatMap(term =>
      Array.from(term.nextElementSibling.querySelectorAll("code"), action =>
        term.textContent.trim() + "." + action.textContent
      )
    )),
    text: [row.dataset.keywords, row.querySelector("summary").textContent, row.querySelector("dl").textContent]
      .join(" ").toLowerCase(),
  })),
}));

const toolNames = new Set(groups.flatMap(group => group.rows.flatMap(row => row.tools)));

function filterTools() {
  const words = search.value.toLowerCase().split(/\s+/)
    .map(word => word.replace(/^[\x60'"]+|[\x60'",.:;!?]+$/g, ""))
    .filter(Boolean);
  let total = 0;
  for (const { section, link, rows } of groups) {
    let matches = 0;
    for (const { row, tools, commands, text } of rows) {
      row.hidden = !words.every(word => {
        if (word.includes(".")) return commands.has(word);
        if (word.includes("_") && toolNames.has(word)) return tools.includes(word);
        return text.includes(word);
      });
      if (!row.hidden) matches++;
    }
    section.hidden = link.hidden = matches === 0;
    total += matches;
  }
  empty.hidden = total !== 0;
  count.textContent = total + (total === 1 ? " task" : " tasks") + (words.length ? " found" : " available");
}

function setFilter(value) {
  search.value = value;
  filterTools();
  search.focus({ preventScroll: true });
}

function followLink() {
  const target = document.getElementById(location.hash.slice(1));
  if (!target || !target.closest("#results")) return;
  if (target.closest("[hidden]")) {
    search.value = "";
    filterTools();
  }
  if (target.matches("details")) target.open = true;
  target.scrollIntoView();
}

search.addEventListener("input", filterTools);
document.querySelector("#reset").addEventListener("click", () => setFilter(""));
for (const button of document.querySelectorAll(".examples button")) {
  button.addEventListener("click", () => setFilter(button.textContent));
}
window.addEventListener("hashchange", followLink);
finder.hidden = false;
filterTools();
followLink();
