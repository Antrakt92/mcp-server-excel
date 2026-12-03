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
  const demo = document.getElementById("audit-demo");
  const disableFlag = `ga-disable-${measurementId}`;
  let active = false;
  let pageOnlyGrant = false;
  let demoStarted = false;
  let demoFinished = false;

  function readPreference() {
    if (document.cookie.split("; ").includes(fallbackDecline)) {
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
      page_location: productionOrigin + "/",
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

  function savePreference(choice) {
    try {
      localStorage.setItem(preferenceKey, JSON.stringify({
        choice,
        expires: Date.now() + preferenceDuration * 1000,
      }));
    } catch {
      if (choice === "decline") {
        try {
          localStorage.removeItem(preferenceKey);
        } catch {
          // The host-only cookie overrides any older stored grant.
        }
        document.cookie = `${fallbackDecline}; Path=/; Max-Age=${preferenceDuration}; Secure; SameSite=Lax`;
      }
    }
    if (choice === "allow" && document.cookie.split("; ").includes(fallbackDecline)) {
      document.cookie = "excelmcp-analytics-declined=; Path=/; Max-Age=0; Secure; SameSite=Lax";
    }
    const restoreFocus = panel.contains(document.activeElement);
    panel.hidden = true;
    if (restoreFocus) {
      settings.focus();
    }
    const storedChoice = readPreference();
    pageOnlyGrant = choice === "allow" && storedChoice === null;
    if (choice === "allow") {
      enableAnalytics();
    } else {
      disableAnalytics(storedChoice === "decline");
    }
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

  function record(name) {
    checkWithdrawal();
    if (active && !window[disableFlag]) {
      window.gtag("event", name);
    }
  }

  settings.hidden = false;
  settings.addEventListener("click", () => {
    panel.hidden = false;
    panel.querySelector("h2").focus();
  });
  allow.addEventListener("click", () => savePreference("allow"));
  decline.addEventListener("click", () => savePreference("decline"));

  const preference = readPreference();
  if (preference === "allow") {
    enableAnalytics();
  } else {
    disableAnalytics();
    panel.hidden = preference === "decline";
  }

  window.addEventListener("storage", (event) => {
    if (event.key !== preferenceKey && event.key !== null) {
      return;
    }
    const choice = readPreference();
    pageOnlyGrant = false;
    panel.hidden = choice !== null;
    if (choice === "allow") {
      enableAnalytics();
    } else {
      disableAnalytics();
    }
  });

  window.addEventListener("pageshow", checkWithdrawal);
  document.addEventListener("visibilitychange", checkWithdrawal);

  function recordReleaseLink(event) {
    if (event.target.closest?.("[data-release-link]")) {
      record("release_link_click");
    }
  }

  document.addEventListener("click", recordReleaseLink);
  document.addEventListener("auxclick", (event) => {
    if (event.button === 1) {
      recordReleaseLink(event);
    }
  });
  window.addEventListener("prompt-copied", () => record("audit_prompt_copy"));
  demo.addEventListener("playing", () => {
    if (!demoStarted && active && !window[disableFlag]) {
      demoStarted = true;
      record("demo_start");
    }
  });
  demo.addEventListener("ended", () => {
    if (demoStarted && !demoFinished && active && !window[disableFlag]) {
      demoFinished = true;
      record("demo_complete");
    }
  });
}
