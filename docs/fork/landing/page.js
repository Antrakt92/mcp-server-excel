const copy = document.getElementById("copy-prompt");
const prompt = document.getElementById("first-prompt");
const status = document.getElementById("copy-status");

if (copy && navigator.clipboard?.writeText) {
  copy.hidden = false;
  copy.addEventListener("click", async () => {
    try {
      await navigator.clipboard.writeText(prompt.textContent.trim());
      status.textContent = "Copied.";
      window.dispatchEvent(new Event("prompt-copied"));
    } catch {
      status.textContent = "Select the prompt to copy it.";
    }
  });
}

const demo = document.getElementById("audit-demo");
const reducedMotion = window.matchMedia("(prefers-reduced-motion: reduce)");

if (!reducedMotion.matches && "IntersectionObserver" in window) {
  const visibleVideoFraction = 0.85;
  const observer = new IntersectionObserver(([entry]) => {
    if (entry.intersectionRatio < visibleVideoFraction) {
      return;
    }
    observer.disconnect();

    if (reducedMotion.matches || !demo.paused || demo.currentTime !== 0) {
      return;
    }
    demo.muted = true;
    demo.dataset.playbackMode = "autoplay";
    demo.play().catch(() => {
      delete demo.dataset.playbackMode;
      // The native controls remain available if the browser blocks autoplay.
    });
  }, { threshold: visibleVideoFraction });
  observer.observe(demo);
}
