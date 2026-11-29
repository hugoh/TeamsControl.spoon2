// @ts-check
const { name } = require("./spoon.json");
const { createApi } = require("./lib/api.js");
const { createMenubar } = require("./lib/menubar.js");
const { createUi } = require("./lib/ui.js");

const SETTINGS = [
  "teamsBundleID",
  "activationTimeout",
  "clickSettleDelay",
  "clickSettleMaxRetries",
  "showMenubar",
  "menubarStatusDot",
  "menubarPollInterval",
  "useApi",
  "apiPort",
  "apiRetryInterval",
  "apiMaxRetries",
  "apiConfirmTimeout",
  "verbose",
];
/** Added to activationTimeout: how long a whole toggle may take. */
const DEADLINE_MARGIN = 3;

const log = {
  debug: (/** @type {string} */ text) => console.debug(`[${name}] ${text}`),
  info: (/** @type {string} */ text) => console.info(`[${name}] ${text}`),
  warn: (/** @type {string} */ text) => console.warn(`[${name}] ${text}`),
  error: (/** @type {string} */ text) => console.error(`[${name}] ${text}`),
};

let teamsRunning = false;
let watching = false;
/** @type {Function | null} ends the toggle in flight */
let abort = null;

/**
 * The microphone button of Microsoft Teams, from any app.
 * @namespace TeamsControl
 */
const TeamsControl = {
  /** Bundle identifier of the Microsoft Teams app. */
  teamsBundleID: "com.microsoft.teams2",
  /** Seconds to wait for Teams to come forward for the click fallback. */
  activationTimeout: 5,
  /** Seconds between checks that a toggle registered. */
  clickSettleDelay: 0.05,
  /** Checks before retrying by click, and again before giving up. */
  clickSettleMaxRetries: 10,
  /** Show a menu bar indicator during calls; clicking it toggles mute. */
  showMenubar: true,
  /** Show a green or yellow dot next to the indicator. */
  menubarStatusDot: true,
  /** Seconds between refreshes of the indicator. */
  menubarPollInterval: 1,
  /** Use Teams' local API when it is available. */
  useApi: true,
  /** Port of Teams' local API. */
  apiPort: 8124,
  /** Seconds between attempts to reach the API. */
  apiRetryInterval: 30,
  /** Attempts per Teams launch before giving up on the API. */
  apiMaxRetries: 3,
  /** Seconds to wait for the API to confirm before using the keystroke. */
  apiConfirmTimeout: 0.5,
  /** Log each API message, with the token removed. */
  verbose: false,

  /** What `bindHotkeys()` can bind. */
  bindings: {
    toggleMute: () => void TeamsControl.toggleMute(),
  },

  /**
   * Sets any of the properties above.
   * @param {object} options
   */
  configure(options) {
    for (const [key, value] of Object.entries(options)) {
      if (!SETTINGS.includes(key)) {
        throw new Error(`${name}: unknown setting '${key}'`);
      }
      Object.assign(TeamsControl, { [key]: value });
    }
    return TeamsControl;
  },

  /**
   * Toggles the meeting microphone and shows the result in an alert. A call made
   * while a toggle is in flight is ignored.
   * @returns {Promise<void>} settles when the toggle has, and never rejects
   */
  toggleMute() {
    if (abort) {
      log.debug("a toggle is already in flight; ignoring");
      return Promise.resolve();
    }
    return new Promise((resolve) => toggle(resolve));
  },

  /** Watches for Teams; while it runs, shows the indicator and uses the API. */
  start() {
    if (watching) TeamsControl.stop();
    watching = true;
    hs.application.on("didLaunch", onLaunch);
    hs.application.on("didTerminate", onQuit);
    if (hs.application.matchingBundleID(TeamsControl.teamsBundleID)) {
      teamsStarted();
    }
    return TeamsControl;
  },

  /** Cancels a toggle, removes the indicator and leaves the API. */
  stop() {
    abort?.();
    if (watching) {
      hs.application.off("didLaunch", onLaunch);
      hs.application.off("didTerminate", onQuit);
    }
    watching = false;
    teamsStopped();
    return TeamsControl;
  },
};

const ui = createUi(TeamsControl, log);
const api = createApi(TeamsControl, log, () => menubar.refresh());
const menubar = createMenubar(
  TeamsControl,
  log,
  currentMuted,
  TeamsControl.bindings.toggleMute,
);

function currentMuted() {
  const teams = hs.application.matchingBundleID(TeamsControl.teamsBundleID);
  if (!teams) return { reason: "Teams not running" };
  return api.muted() ?? ui.muted(teams);
}

/** @param {Function} settled */
function toggle(settled) {
  const teams = hs.application.matchingBundleID(TeamsControl.teamsBundleID);
  const previous = hs.application.frontmost();
  const deadline = TeamsControl.activationTimeout + DEADLINE_MARGIN;
  let activatedTeams = false;
  /** @type {HSUIAlert | null} */
  let progress = null;

  /** @param {string} text @param {number} seconds */
  const alert = (text, seconds) => hs.ui.alert(text).duration(seconds).show();

  // Long enough to read as "still working"; closed as soon as it is done.
  /** @param {string} text */
  const showProgress = (text) => {
    progress?.close();
    progress = alert(text, deadline);
  };

  const finish = () => {
    abort = null;
    deadman.stop();
    api.cancelToggle();
    ui.cancel();
    progress?.close();
    if (activatedTeams) previous?.activate();
    menubar.refresh();
    settled();
  };
  /** @param {string} message */
  const fail = (message) => {
    finish();
    alert(`🛑 ${message}`, 2);
  };
  /** @param {boolean} muted */
  const succeed = (muted) => {
    finish();
    alert(muted ? "🔶 Teams Muted" : "🎤 Teams Unmuted", 1);
  };
  /** @param {unknown} error */
  const crash = (error) => {
    log.error(`mute toggle failed: ${error}`);
    fail("Mute toggle failed");
  };

  const deadman = hs.timer.doAfter(deadline, () =>
    fail("Mute toggle timed out"),
  );
  abort = finish;

  const viaUi = () => {
    try {
      ui.toggle(teams, {
        progress: showProgress,
        activated: () => {
          activatedTeams = true;
        },
        done: succeed,
        still: (muted) => fail(`STILL ${muted ? "MUTED" : "UNMUTED"}`),
        fail,
        crash,
      });
    } catch (error) {
      crash(error);
    }
  };

  try {
    showProgress("Toggling Teams mute…");
    const useApi = api.canToggle();
    log.info(`toggling mute via ${useApi ? "the API" : "the keystroke"}`);
    if (useApi) api.toggle(succeed, viaUi);
    else viaUi();
  } catch (error) {
    crash(error);
  }
}

// Polling and API connections only make sense while Teams runs.
function teamsStarted() {
  if (!teamsRunning) log.info("Teams detected running");
  teamsRunning = true;
  if (TeamsControl.showMenubar) menubar.start();
  if (TeamsControl.useApi) api.start();
}

function teamsStopped() {
  if (teamsRunning) log.info("Teams no longer running");
  teamsRunning = false;
  menubar.stop();
  api.stop();
}

/** @param {HSApplication | null} app */
function onLaunch(app) {
  if (app?.bundleID === TeamsControl.teamsBundleID) teamsStarted();
}

/** @param {HSApplication | null} app */
function onQuit(app) {
  if (app?.bundleID === TeamsControl.teamsBundleID) teamsStopped();
}

module.exports = TeamsControl;
