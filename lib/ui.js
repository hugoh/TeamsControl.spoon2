// @ts-check
// Drives Teams' UI: its accessibility tree, the mute keystroke and the click
// fallback. The button lookup is adapted from `_teamsFindButtonByLabel` in
// https://github.com/RobvH/teams-mac-hotkeys

const MUTE_LABEL = /ute mic$/;
/** Teams' meeting controls sit about 20 levels deep in its web view. */
const MAX_DEPTH = 25;
/** Lets the progress alert paint before the lookup blocks Hammerspoon. */
const ALERT_PAINT_DELAY = 0.04;
// The mic can be open with no mute button to find (the pre-join screen, another
// app's call), so each miss doubles the wait before the next look.
const MISS_BACKOFF = 5;
const MISS_BACKOFF_MAX = 60;

/**
 * @typedef {object} ToggleHooks
 * @property {(text: string) => void} progress
 * @property {() => void} activated Teams had to be brought forward
 * @property {(muted: boolean) => void} done
 * @property {(muted: boolean) => void} still the state did not change
 * @property {(message: string) => void} fail
 * @property {(error: unknown) => void} crash
 */

/** @param {HSAXElement | null} button */
function muteLabel(button) {
  // A stale reference reads a null label.
  const label = button && (button.elementDescription || button.title);
  return label && MUTE_LABEL.test(label) ? label : null;
}

/** The label names what the button does: "Unmute mic" means muted. */
const labelMuted = (/** @type {string} */ label) => label.startsWith("Unmute");

/**
 * @param {HSAXElement} element
 * @returns {HSAXElement | null}
 */
function findButton(element, depth = 0) {
  if (depth > MAX_DEPTH) return null;
  if (element.role === "AXButton" && muteLabel(element)) return element;
  for (const child of element.children()) {
    const found = findButton(child, depth + 1);
    if (found) return found;
  }
  return null;
}

// Teams' main meeting window stops updating in the background, but the floating
// compact view, a non-standard window, stays live, so it is searched first.
/** @param {HSApplication} app */
function findMuteButton(app) {
  const windows = app.allWindows;
  for (const standard of [false, true]) {
    for (const window of windows) {
      if (window.isStandard !== standard) continue;
      const root = hs.ax.windowElement(window);
      const button = root && findButton(root);
      if (button) return button;
    }
  }
  return null;
}

// Changes when the compact view opens or closes, which can leave a cached button
// that still reads a valid label but is frozen.
const windowKey = (/** @type {HSApplication} */ app) =>
  app.allWindows
    .map((window) => window.id)
    .sort()
    .join(",");

// Teams keeps the mic open while muted, so an open mic is a cheap "maybe in a
// call". Any input counts: Teams may not use the system default.
const micInUse = () =>
  hs.audiodevice.allInputDevices().some((device) => device.isInUse);

/**
 * @param {import("./types").Settings} settings
 * @param {import("./types").Log} log
 */
function createUi(settings, log) {
  /** @type {HSAXElement | null} */
  let button = null;
  let buttonWindows = "";
  let misses = 0;
  let nextLook = 0;
  /** @type {HSTimer | null} */
  let step = null;
  /** @type {(() => void) | null} */
  let stopWaiting = null;

  // Walking the tree blocks Hammerspoon for up to a second, so the button found
  // is kept for next time.
  /** @param {HSApplication} app */
  const cached = (app) =>
    windowKey(app) === buttonWindows && muteLabel(button) ? button : null;

  /** @param {HSApplication} app */
  function find(app) {
    const known = cached(app);
    if (known) return known;
    buttonWindows = windowKey(app);
    button = findMuteButton(app);
    log.debug(`looked for the mute button: ${button ? "found" : "not found"}`);
    return button;
  }

  /**
   * @param {HSApplication} app
   * @returns {import("./types").Muted}
   */
  function muted(app) {
    if (!micInUse()) return { reason: "no mic in use" };
    const now = hs.timer.secondsSinceEpoch();
    if (windowKey(app) !== buttonWindows) misses = 0;
    else if (!button && now < nextLook)
      return { reason: "no mute button found" };
    const label = muteLabel(find(app));
    if (button) {
      misses = 0;
    } else {
      misses++;
      nextLook =
        now + Math.min(MISS_BACKOFF * 2 ** (misses - 1), MISS_BACKOFF_MAX);
    }
    return label
      ? { muted: labelMuted(label) }
      : { reason: "no mute button found" };
  }

  function cancel() {
    step?.stop();
    step = null;
    stopWaiting?.();
  }

  /**
   * Sends Cmd+Shift+M and, if that does not register, clicks the button.
   * @param {HSApplication | null} app
   * @param {ToggleHooks} hooks
   */
  function toggle(app, hooks) {
    if (!app) return hooks.fail("No active Teams call");

    /** @param {number} delay @param {() => void} run */
    const after = (delay, run) => {
      step = hs.timer.doAfter(delay, () => {
        try {
          run();
        } catch (error) {
          hooks.crash(error);
        }
      });
    };

    // A synthetic click lands on whatever is on screen, so unlike the keystroke
    // it needs Teams in front.
    /** @param {() => void} run */
    function withTeamsInFront(run) {
      if (hs.application.frontmost()?.bundleID === settings.teamsBundleID) {
        return run();
      }
      /** @param {HSApplication | null} activated */
      const onActivate = (activated) => {
        if (activated?.bundleID !== settings.teamsBundleID) return;
        stopWaiting?.();
        try {
          hooks.activated();
          run();
        } catch (error) {
          hooks.crash(error);
        }
      };
      const timeout = hs.timer.doAfter(settings.activationTimeout, () =>
        hooks.fail("Teams did not activate in time"),
      );
      stopWaiting = () => {
        timeout.stop();
        hs.application.off("didActivate", onActivate);
        stopWaiting = null;
      };
      hs.application.on("didActivate", onActivate);
      hs.application.launchOrFocus(settings.teamsBundleID).catch(hooks.crash);
    }

    /** @param {HSApplication} teams */
    function send(teams) {
      let target = find(teams);
      if (!target) return hooks.fail("No active Teams call");
      if (!hs.permissions.checkEventPosting()) {
        hs.permissions.requestEventPosting();
        return hooks.fail(
          "Allow Hammerspoon to send keystrokes, then restart it",
        );
      }
      const before = muteLabel(target);
      hs.eventtap.keyStroke(["cmd", "shift"], "m", teams);

      // Re-reading the same element avoids walking the tree on every check.
      const resolve = () => {
        if (!muteLabel(target)) target = find(teams);
        return target;
      };
      const label = () => muteLabel(resolve());

      // AXPress does nothing on Teams' web-view controls, so the fallback is a
      // real click where the button is.
      function click() {
        const element = resolve();
        const position = element?.position;
        const size = element?.size;
        if (!position || !size) return;
        const mouse = hs.mouse.absolutePosition();
        hs.eventtap.leftClick(position.x + size.w / 2, position.y + size.h / 2);
        hs.mouse.setAbsolutePosition(mouse.x, mouse.y);
      }

      /** @param {string | null} now */
      function settled(now) {
        if (!now || now === before) return false;
        hooks.done(labelMuted(now));
        return true;
      }

      /** @param {"keystroke" | "click"} phase @param {number} attempt */
      function check(phase, attempt) {
        const now = label();
        if (settled(now)) return;
        if (attempt < settings.clickSettleMaxRetries) {
          after(settings.clickSettleDelay, () => check(phase, attempt + 1));
        } else if (phase === "keystroke") {
          hooks.progress("Retrying Teams mute toggle…");
          // A frozen main-window label can hide a keystroke that worked; it
          // catches up once Teams is in front, and clicking then would undo it.
          withTeamsInFront(() => {
            after(settings.clickSettleDelay, () => {
              if (settled(label())) return;
              click();
              after(settings.clickSettleDelay, () => check("click", 1));
            });
          });
        } else if (now) {
          hooks.still(labelMuted(now));
        } else {
          hooks.fail("Mute toggle did not register");
        }
      }

      after(settings.clickSettleDelay, () => check("keystroke", 1));
    }

    // Only a lookup that has to walk the tree needs the alert painted first.
    if (cached(app)) send(app);
    else after(ALERT_PAINT_DELAY, () => send(app));
  }

  return { muted, toggle, cancel };
}

module.exports = { createUi };
