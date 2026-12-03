const siteHeader = document.querySelector(".site-header");

if (siteHeader && "ResizeObserver" in window) {
  // Use the rendered height so anchors stay visible if the navigation wraps.
  const syncScrollPadding = () => {
    const height = Math.ceil(siteHeader.getBoundingClientRect().height);
    document.documentElement.style.setProperty("--header-height", `${height}px`);
    document.documentElement.classList.toggle("header-in-flow", height > window.innerHeight / 3);
  };
  syncScrollPadding();
  new ResizeObserver(syncScrollPadding).observe(siteHeader);
  window.addEventListener("resize", syncScrollPadding);
}

if (siteHeader) {
  // Some engines treat focus behind a sticky header as already visible.
  document.addEventListener("focusin", ({ target }) => {
    if (siteHeader.contains(target) || target.matches(".skip")) {
      return;
    }
    requestAnimationFrame(() => {
      if (document.activeElement !== target || getComputedStyle(siteHeader).position !== "sticky") {
        return;
      }
      const top = target.getBoundingClientRect().top;
      const clearance = siteHeader.getBoundingClientRect().bottom + 8;
      if (top < clearance) {
        window.scrollBy(0, top - clearance);
      }
    });
  });
}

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
const captions = document.querySelector(".caption-toggle");
const track = demo?.textTracks?.[0];

if (captions && track) {
  function syncCaptionButton() {
    captions.setAttribute("aria-pressed", String(track.mode === "showing"));
  }

  captions.hidden = false;
  syncCaptionButton();
  demo.textTracks.addEventListener?.("change", syncCaptionButton);
  captions.addEventListener("click", () => {
    track.mode = track.mode === "showing" ? "disabled" : "showing";
    syncCaptionButton();
  });
}

const reducedMotion = window.matchMedia("(prefers-reduced-motion: reduce)");

if (demo && !reducedMotion.matches && !navigator.connection?.saveData && "IntersectionObserver" in window) {
  const startFraction = 0.85;
  const pauseFraction = 0.25;
  let autoStarted = false;

  function stopObserving() {
    observer.disconnect();
    reducedMotion.removeEventListener?.("change", handleMotionChange);
  }

  function finishAutoplay() {
    delete demo.dataset.playbackMode;
    demo.removeEventListener("pause", finishAutoplay);
    demo.removeEventListener("ended", finishAutoplay);
    stopObserving();
  }

  function handleMotionChange() {
    if (reducedMotion.matches) {
      if (autoStarted) {
        demo.pause();
      }
      stopObserving();
    }
  }

  const observer = new IntersectionObserver((entries) => {
    const entry = entries[entries.length - 1];
    if (autoStarted) {
      if (entry.intersectionRatio < pauseFraction) {
        demo.pause();
        stopObserving();
      }
      return;
    }
    if (entry.intersectionRatio < startFraction) {
      return;
    }
    if (reducedMotion.matches || !demo.paused || demo.currentTime !== 0) {
      stopObserving();
      return;
    }
    autoStarted = true;
    demo.muted = true;
    demo.dataset.playbackMode = "autoplay";
    demo.addEventListener("pause", finishAutoplay);
    demo.addEventListener("ended", finishAutoplay);
    demo.play()?.catch(() => {
      finishAutoplay();
      // The native controls remain available if the browser blocks autoplay.
    });
  }, { threshold: [pauseFraction, startFraction] });
  reducedMotion.addEventListener?.("change", handleMotionChange);
  observer.observe(demo);
}
