// @ts-check
const { name } = require("./spoon.json");
const { createLog } = require("./lib/vendor/hs2-kit.js");
const { createApi } = require("./lib/api.js");
const { createMenubar } = require("./lib/menubar.js");
const { createUi } = require("./lib/ui.js");

/** Seconds a toggle may take on top of the waits its settings allow. */
const DEADLINE_MARGIN = 1;

const log = createLog(name);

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
  /**
   * Show a menu bar indicator during calls; clicking it toggles mute. Read by
   * `start()` and when Teams launches.
   */
  showMenubar: true,
  /** Show a green or yellow dot next to the indicator. */
  menubarStatusDot: true,
  /** Seconds between refreshes of the indicator. Read when it starts. */
  menubarPollInterval: 1,
  /**
   * Use Teams' local API when it is available. Read by `start()` and when Teams
   * launches.
   */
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

  /** The hotkeys that `hotkeys: "default"` binds. */
  defaultHotkeys: {
    toggleMute: [["ctrl", "alt", "cmd"], "m"],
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

/** The longest a toggle can take: the API, the keystroke, then the click. */
function toggleDeadline() {
  const settling =
    (TeamsControl.clickSettleMaxRetries + 2) * TeamsControl.clickSettleDelay;
  return (
    2 * TeamsControl.apiConfirmTimeout +
    2 * settling +
    TeamsControl.activationTimeout +
    DEADLINE_MARGIN
  );
}

/** @param {Function} settled */
function toggle(settled) {
  const deadline = toggleDeadline();
  /** @type {HSApplication | null} */
  let previous = null;
  /** @type {HSTimer | null} */
  let deadman = null;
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

  // A late callback may outlive its toggle, and must not end the next one.
  const finish = () => {
    if (abort !== finish) return false;
    abort = null;
    deadman?.stop();
    api.cancelToggle();
    ui.cancel();
    progress?.close();
    if (activatedTeams) previous?.activate();
    menubar.refresh();
    settled();
    return true;
  };
  /** @param {string} message */
  const fail = (message) => {
    if (finish()) alert(`🛑 ${message}`, 2);
  };
  /** @param {boolean} muted */
  const succeed = (muted) => {
    if (finish()) alert(muted ? "🔶 Teams Muted" : "🎤 Teams Unmuted", 1);
  };
  /** @param {unknown} error */
  const crash = (error) => {
    log.error(`mute toggle failed: ${error}`);
    fail("Mute toggle failed");
  };

  /** @param {boolean} [wasMuted] the state before an API toggle that may have worked */
  const viaUi = (wasMuted) => {
    try {
      const teams = hs.application.matchingBundleID(TeamsControl.teamsBundleID);
      ui.toggle(teams, wasMuted, {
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

  abort = finish;
  try {
    previous = hs.application.frontmost();
    deadman = hs.timer.doAfter(deadline, () => fail("Mute toggle timed out"));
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
