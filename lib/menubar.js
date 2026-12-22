// @ts-check
// The menu bar indicator shown during calls.

const { createMenuBarItem, guard } = require("./vendor/hs2-kit.js");

const ICONS = {
  muted: "NSTouchBarAudioInputMuteTemplate",
  unmuted: "NSTouchBarAudioInputTemplate",
};
const DOTS = { muted: "🟡", unmuted: "🟢" };

/**
 * @param {import("./types").Settings} settings
 * @param {import("./types").Log} log
 * @param {() => import("./types").Muted} currentMuted
 * @param {() => void} onClick
 */
function createMenubar(settings, log, currentMuted, onClick) {
  const slot = createMenuBarItem((item) => item.setClickCallback(onClick));
  /** @type {HSTimer | null} */
  let timer = null;
  let shown = "";

  function draw() {
    const current = currentMuted();
    const state =
      "reason" in current
        ? `hidden: ${current.reason}`
        : current.muted
          ? "muted"
          : "unmuted";
    if (state !== shown) {
      log.info(`Menu bar indicator: ${state}`);
      shown = state;
    }
    if (state !== "muted" && state !== "unmuted") return slot.hide();
    const icon = HSImage.fromName(ICONS[state]);
    if (icon) icon.template = true;
    const item = slot.item();
    item.setIcon(icon);
    if (settings.menubarStatusDot) item.title = DOTS[state];
    else if (item.title) item.title = ""; // null would read "null"
    slot.show();
  }

  // Nothing once stopped, so a toggle settling late cannot bring the item back.
  // Reads can throw while Teams redraws, and a timer stops for good on a throw.
  const drawSafely = guard(draw, (error) =>
    log.error(`menu bar refresh failed: ${error}`),
  );
  function refresh() {
    if (!timer) return;
    drawSafely();
  }

  return {
    refresh,
    start() {
      if (timer) return;
      slot.item();
      timer = hs.timer.doEvery(settings.menubarPollInterval, refresh);
      refresh();
    },
    stop() {
      timer?.stop();
      timer = null;
      slot.destroy();
      shown = "";
    },
  };
}

module.exports = { createMenubar };
