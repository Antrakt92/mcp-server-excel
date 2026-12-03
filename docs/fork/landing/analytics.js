const productionOrigin = "https://excelmcp-antrakt.vercel.app";
const measurementId = "G-X8B6FV617Z";
const preferenceKey = "excelmcp-analytics-v1";
const fallbackDecline = "excelmcp-analytics-declined=1";
const preferenceDuration = 180 * 24 * 60 * 60;

if (location.origin === productionOrigin) {
  setupAnalytics();
}

function setupAnalytics() {
  const panel = document.getElementById("analytics-preferences");
  const settings = document.getElementById("open-analytics-preferences");
  const allow = document.getElementById("allow-analytics");
  const decline = document.getElementById("decline-analytics");
  const notice = document.getElementById("analytics-status");
  const demo = document.getElementById("audit-demo");
  const main = document.getElementById("content");
  const disableFlag = `ga-disable-${measurementId}`;
  let active = false;
  let pageOnlyGrant = false;
  let panelOpenedFromFooter = false;
  let demoEventPrefix = null;
  let demoFinished = false;

  function hasDeclineCookie() {
    return document.cookie.split(";").some((cookie) => cookie.trim() === fallbackDecline);
  }

  function readPreference() {
    if (hasDeclineCookie()) {
      return "decline";
    }
    try {
      const preference = JSON.parse(localStorage.getItem(preferenceKey));
      if (preference?.expires > Date.now() &&
          (preference.choice === "allow" || preference.choice === "decline")) {
        return preference.choice;
      }
    } catch {
      // Storage can be unavailable. Start with analytics disabled.
    }
    return null;
  }

  function enableAnalytics() {
    window[disableFlag] = false;
    if (active) {
      return;
    }
    active = true;
    window.dataLayer = window.dataLayer || [];
    window.gtag = function () {
      window.dataLayer.push(arguments);
    };
    window.gtag("consent", "default", {
      analytics_storage: "denied",
      ad_storage: "denied",
      ad_user_data: "denied",
      ad_personalization: "denied",
    });
    window.gtag("consent", "update", { analytics_storage: "granted" });
    window.gtag("js", new Date());
    window.gtag("config", measurementId, {
      allow_google_signals: false,
      allow_ad_personalization_signals: false,
      cookie_domain: "none",
      cookie_expires: preferenceDuration,
      cookie_update: false,
      page_location: productionOrigin + (["/demo/", "/quickstart/"].includes(location.pathname) ? location.pathname : "/"),
      page_referrer: document.referrer ? new URL(document.referrer).origin : "",
    });

    const tag = document.createElement("script");
    tag.async = true;
    tag.src = `https://www.googletagmanager.com/gtag/js?id=${measurementId}`;
    document.head.append(tag);
  }

  function disableAnalytics(canReload = true) {
    window[disableFlag] = true;
    if (!active) {
      return;
    }
    for (const cookie of ["_ga", `_ga_${measurementId.slice(2)}`]) {
      document.cookie = `${cookie}=; Path=/; Max-Age=0; Secure; SameSite=Lax`;
    }
    // Reload only after ensuring the next page cannot restore an older grant.
    if (canReload) {
      location.reload();
    }
  }

  function setPanel(open, focusHeading = false) {
    const restoreFocus = !open && panel.contains(document.activeElement);
    panel.hidden = !open;
    settings.setAttribute("aria-expanded", String(open));
    if (focusHeading) {
      panel.querySelector("h2").focus();
    } else if (restoreFocus) {
      (panelOpenedFromFooter ? settings : main).focus();
    }
    if (!open) {
      panelOpenedFromFooter = false;
    }
  }

  function savePreference(choice) {
    const blockedPreference = "Analytics is off on this page. Your browser blocked saving the change.";
    if (choice === "allow" && hasDeclineCookie()) {
      document.cookie = "excelmcp-analytics-declined=; Path=/; Max-Age=0; Secure; SameSite=Lax";
      if (hasDeclineCookie()) {
        disableAnalytics(false);
        notice.textContent = blockedPreference;
        return;
      }
    }
    try {
      localStorage.setItem(preferenceKey, JSON.stringify({
        choice,
        expires: Date.now() + preferenceDuration * 1000,
      }));
    } catch {
      // Read back the choice because some browsers silently drop writes.
    }
    if (choice === "decline" && readPreference() !== "decline") {
      try {
        localStorage.removeItem(preferenceKey);
      } catch {
        // A host-only decline cookie can override an older grant.
      }
      document.cookie = `${fallbackDecline}; Path=/; Max-Age=${preferenceDuration}; Secure; SameSite=Lax`;
    }

    const storedChoice = readPreference();
    pageOnlyGrant = choice === "allow" && storedChoice === null;
    notice.textContent = "";
    if (choice === "allow" && storedChoice !== "decline") {
      enableAnalytics();
      setPanel(false);
      return;
    }
    disableAnalytics(choice === "decline" && storedChoice === "decline");
    if (storedChoice !== choice) {
      notice.textContent = blockedPreference;
      return;
    }
    setPanel(false);
  }

  function checkWithdrawal() {
    if (!active || window[disableFlag]) {
      return;
    }
    const choice = readPreference();
    if (choice !== "allow" && !(choice === null && pageOnlyGrant)) {
      disableAnalytics();
    }
  }

  function canRecord() {
    checkWithdrawal();
    return active && !window[disableFlag];
  }

  function record(name) {
    if (canRecord()) {
      window.gtag("event", name);
    }
  }

  settings.hidden = false;
  settings.addEventListener("click", () => {
    panelOpenedFromFooter = panel.hidden;
    setPanel(panel.hidden, panel.hidden);
  });
  panel.addEventListener("keydown", (event) => {
    if (event.key === "Escape") {
      setPanel(false);
    }
  });
  allow.addEventListener("click", () => savePreference("allow"));
  decline.addEventListener("click", () => savePreference("decline"));

  const preference = readPreference();
  if (preference === "allow") {
    enableAnalytics();
  } else {
    disableAnalytics();
    setPanel(preference !== "decline");
  }

  window.addEventListener("storage", (event) => {
    if (event.key !== preferenceKey && event.key !== null) {
      return;
    }
    const choice = readPreference();
    pageOnlyGrant = false;
    setPanel(choice === null);
    if (choice === "allow") {
      enableAnalytics();
    } else {
      disableAnalytics();
    }
  });

  window.addEventListener("pageshow", checkWithdrawal);
  document.addEventListener("visibilitychange", checkWithdrawal);

  function recordReleaseLink(event) {
    const link = event.target.closest?.("[data-release-link]");
    if (!link || event.defaultPrevented || !canRecord()) {
      return;
    }
    if (event.button !== 0 || event.ctrlKey || event.metaKey || event.shiftKey ||
        event.altKey || (link.target && link.target !== "_self")) {
      window.gtag("event", "release_link_click");
      return;
    }

    // Bound the delay even when the Google script fails or is blocked.
    event.preventDefault();
    let navigationPending = true;
    const goToRelease = () => {
      if (navigationPending) {
        navigationPending = false;
        window.clearTimeout(fallback);
        location.assign(link.href);
      }
    };
    const timeout = 250;
    const fallback = window.setTimeout(goToRelease, timeout);
    window.gtag("event", "release_link_click", {
      event_callback: goToRelease,
      event_timeout: timeout,
    });
  }

  document.addEventListener("click", recordReleaseLink);
  document.addEventListener("auxclick", (event) => {
    if (event.button === 1) {
      recordReleaseLink(event);
    }
  });
  window.addEventListener("prompt-copied", () => record("audit_prompt_copy"));
  demo?.addEventListener("playing", () => {
    if (!demoEventPrefix && canRecord()) {
      demoEventPrefix = demo.dataset.playbackMode === "autoplay" ? "demo_autoplay" : "demo";
      window.gtag("event", `${demoEventPrefix}_start`);
    }
  });
  demo?.addEventListener("ended", () => {
    if (!demoEventPrefix || demoFinished || !canRecord()) {
      return;
    }
    let watchedSeconds = 0;
    for (let i = 0; i < demo.played.length; i++) {
      watchedSeconds += demo.played.end(i) - demo.played.start(i);
    }
    if (watchedSeconds >= 0.9 * demo.duration) {
      demoFinished = true;
      window.gtag("event", `${demoEventPrefix}_complete`);
    }
  });
}
