const siteHeader = document.querySelector(".site-header");

const menuToggle = document.querySelector(".menu-toggle");
const menu = document.getElementById("navigation");
if (menuToggle && menu) {
  const narrowMenu = matchMedia("(max-width: 46rem)");
  function displayMenu(open) {
    menuToggle.hidden = !narrowMenu.matches;
    menuToggle.setAttribute("aria-expanded", String(open));
    menu.hidden = narrowMenu.matches && !open;
  }
  displayMenu(false);
  narrowMenu.addEventListener("change", () => displayMenu(false));
  menuToggle.addEventListener("click", () => displayMenu(menu.hidden));
  document.addEventListener("keydown", event => {
    if (event.key === "Escape" && narrowMenu.matches && !menu.hidden) {
      displayMenu(false);
      menuToggle.focus();
    }
  });
  document.addEventListener("click", event => {
    if (narrowMenu.matches && !menuToggle.contains(event.target)) displayMenu(false);
  });
  siteHeader.addEventListener("focusout", event => {
    if (event.relatedTarget && !siteHeader.contains(event.relatedTarget) && narrowMenu.matches) {
      displayMenu(false);
    }
  });
}

if (siteHeader && "ResizeObserver" in window) {
  // Use the rendered height so anchors stay visible if the navigation wraps.
  const syncScrollPadding = () => {
    const height = Math.ceil(siteHeader.getBoundingClientRect().height);
    const pin = height <= window.innerHeight / 3 && !matchMedia("(max-height: 30rem)").matches;
    siteHeader.classList.toggle("pinned", pin);
    document.documentElement.style.setProperty("--header-height", pin ? `${height}px` : "0px");
  };
  syncScrollPadding();
  new ResizeObserver(syncScrollPadding).observe(siteHeader);
  window.addEventListener("resize", syncScrollPadding);
}

if (siteHeader) {
  // Browsers can stop scrolling as soon as any part of the focused control is visible.
  document.addEventListener("focusin", ({ target }) => {
    // WebKit can focus the main landmark on pointerdown. Scrolling it would move the link before pointerup.
    if (target === document.getElementById("content") || siteHeader.contains(target) || target.matches(".skip")) {
      return;
    }
    requestAnimationFrame(() => {
      if (document.activeElement !== target || !target.matches(":focus-visible")) {
        return;
      }
      const { top, bottom } = target.getBoundingClientRect();
      const pinned = getComputedStyle(siteHeader).position === "sticky";
      const clearance = (pinned ? siteHeader.getBoundingClientRect().bottom : 0) + 8;
      const overflow = bottom - (window.innerHeight - 8);
      if (top < clearance || overflow > 0) {
        // Keep the label visible even when the control is taller than the viewport.
        window.scrollBy(0, top < clearance ? top - clearance : Math.min(overflow, top - clearance));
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
    const text = prompt.textContent.trim();
    try {
      await navigator.clipboard.writeText(text);
      if (text !== prompt.textContent.trim()) return;
      status.textContent = "Copied.";
      window.dispatchEvent(new Event("prompt-copied"));
    } catch {
      if (text !== prompt.textContent.trim()) return;
      status.textContent = "Select the prompt to copy it.";
    }
  });
}

const questions = document.getElementById("sample-questions");
if (questions) {
  const response = document.getElementById("expected-answer");
  const buttons = questions.querySelectorAll("button");
  const request = document.getElementById("sample-request");
  questions.hidden = false;
  for (const button of buttons) {
    button.addEventListener("click", () => {
      for (const choice of buttons) {
        choice.setAttribute("aria-pressed", String(choice === button));
      }
      request.textContent = button.dataset.request;
      response.textContent = button.dataset.answer;
      status.textContent = "";
    });
  }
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

// A recording of the desktop is hard to read on small screens. Lead with
// the result there and keep playback an explicit choice after any resize.
function setupRecording(video, summary) {
  const desktop = matchMedia("(min-width: 62rem) and (min-height: 36rem) and (hover: hover) and (pointer: fine)");
  const reduced = matchMedia("(prefers-reduced-motion: reduce)");
  const connection = navigator.connection;
  let observer;
  let autoStarted = false;
  let watching = true;

  function stopWatching() {
    watching = false;
    observer?.disconnect();
    desktop.removeEventListener?.("change", adapt);
    reduced.removeEventListener?.("change", adapt);
    connection?.removeEventListener?.("change", adapt);
    video.removeEventListener("play", onPlay);
  }

  function onPlay() {
    if (!autoStarted) stopWatching();
  }

  function finish() {
    stopWatching();
    delete video.dataset.playbackMode;
    video.removeEventListener("pause", finish);
    video.removeEventListener("ended", finish);
  }

  function canAutoplay() {
    return desktop.matches && !reduced.matches && !connection?.saveData;
  }

  function adapt() {
    if (!watching || canAutoplay()) return;
    observer?.disconnect();
    if (autoStarted) {
      video.pause();
      finish();
    } else if (video.paused && video.currentTime === 0 && !desktop.matches && summary) {
      stopWatching();
      const play = summary.querySelector("button");
      const transferFocus = document.activeElement === video || document.activeElement === captions;
      summary.hidden = false;
      video.hidden = true;
      if (captions) captions.hidden = true;
      if (transferFocus) play.focus();
      play.addEventListener("click", () => {
        summary.hidden = true;
        video.hidden = false;
        if (captions && track) captions.hidden = false;
        video.focus({ preventScroll: true });
        // The trigger sits below the diff. Reveal only the missing part of the player.
        video.scrollIntoView({ block: "nearest", inline: "nearest" });
        // Keep native controls available even when playback is blocked.
        video.play()?.catch(() => {});
      }, { once: true });
    }
  }

  video.addEventListener("play", onPlay);
  desktop.addEventListener?.("change", adapt);
  if (!canAutoplay()) {
    adapt();
    return;
  }
  if (!("IntersectionObserver" in window)) return;
  observer = new IntersectionObserver(entries => {
    if (!watching) return;
    const { intersectionRatio } = entries[entries.length - 1];
    if (autoStarted) {
      if (intersectionRatio < .25) video.pause();
      return;
    }
    if (!canAutoplay() || intersectionRatio < .85 || !video.paused || video.currentTime !== 0) return;
    autoStarted = true;
    video.muted = true;
    video.dataset.playbackMode = "autoplay";
    video.addEventListener("pause", finish);
    video.addEventListener("ended", finish);
    video.play()?.catch(finish);
  }, { threshold: [.25, .85] });
  reduced.addEventListener?.("change", adapt);
  connection?.addEventListener?.("change", adapt);
  observer.observe(video);
}

if (demo) setupRecording(demo, document.querySelector(".audit-result"));
