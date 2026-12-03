const copy = document.getElementById("copy-prompt");
const prompt = document.getElementById("first-prompt");
const status = document.getElementById("copy-status");

if (navigator.clipboard?.writeText) {
  copy.hidden = false;
  copy.addEventListener("click", async () => {
    try {
      await navigator.clipboard.writeText(prompt.textContent.trim());
      status.textContent = "Copied.";
    } catch {
      status.textContent = "Select the prompt to copy it.";
    }
  });
}
