// @ts-check
// Client for Teams' local third-party API, a websocket on localhost. The URL,
// pairing flow and request format follow
// https://github.com/asp55/MSTeams.spoon2 (MIT, (c) 2026 asp55).
const { name, version } = require("../spoon.json");

const TOKEN_KEY = `${name}.apiToken`;

/**
 * The token's closing quote is optional: a message may be cut short.
 * @param {string} text
 */
const redact = (text) =>
  text.replace(/("tokenRefresh"\s*:\s*)"(?:[^"\\]|\\.)*"?/g, '$1"<redacted>"');

/**
 * @typedef {object} Pending a toggle waiting for Teams to confirm it
 * @property {boolean} before whether the mic was muted
 * @property {number} requestId
 * @property {HSTimer} timer
 * @property {(muted: boolean) => void} confirm
 * @property {(reason: string) => void} fail
 */

/**
 * @param {import("./types").Settings} settings
 * @param {import("./types").Log} log
 * @param {() => void} onState called when the meeting state may have changed
 */
function createApi(settings, log, onState) {
  // Numbers the current socket, so late events from a replaced one are ignored.
  let id = 0;
  let requestId = 0;
  let failures = 0;
  let running = false;
  let pairing = false;
  let queried = false;
  /** @type {HSWebSocket | null} */
  let socket = null;
  /** @type {HSTimer | null} */
  let retry = null;
  /** @type {{canToggleMute?: boolean, canPair?: boolean} | null} */
  let permissions = null;
  /** @type {{isMuted?: boolean, isInMeeting?: boolean} | null} */
  let state = null;
  /** @type {Pending | null} */
  let pending = null;

  function drop() {
    id++;
    retry?.stop();
    socket?.close();
    const waiting = pending;
    socket = retry = permissions = state = null;
    pairing = queried = false;
    waiting?.fail("connection lost");
  }

  /** @param {string} action */
  function send(action) {
    requestId++;
    socket?.send(JSON.stringify({ requestId, action, parameters: {} }));
    return requestId;
  }

  const canToggle = () =>
    socket !== null &&
    permissions?.canToggleMute === true &&
    state?.isMuted !== undefined &&
    state.isInMeeting !== false;

  /**
   * Teams confirms with a Success response, or with a state whose isMuted
   * flipped. A rejection, a lost connection or silence calls onFail instead.
   * @param {(muted: boolean) => void} onDone
   * @param {(wasMuted: boolean) => void} onFail given the state before the toggle,
   *   which may have worked all the same
   */
  function toggle(onDone, onFail) {
    const before = state?.isMuted === true;
    /** @param {() => void} run */
    const settle = (run) => {
      if (pending !== attempt) return;
      pending = null;
      attempt.timer.stop();
      run();
    };
    // Silence may only mean a slow Teams that did toggle: ask for its state
    // before the keystroke would toggle it back.
    const askThenGiveUp = () =>
      hs.timer.doAfter(settings.apiConfirmTimeout, () => {
        send("query-state");
        attempt.timer = hs.timer.doAfter(settings.apiConfirmTimeout, () =>
          attempt.fail("no confirmation"),
        );
      });
    /** @type {Pending} */
    const attempt = {
      before,
      requestId: 0,
      timer: askThenGiveUp(),
      confirm: (muted) => settle(() => onDone(muted)),
      fail: (reason) =>
        settle(() => {
          log.warn(`API toggle failed (${reason}); using the keystroke`);
          onFail(before);
        }),
    };
    pending = attempt;
    attempt.requestId = send("toggle-mute");
  }

  function cancelToggle() {
    pending?.timer.stop();
    pending = null;
  }

  /** @param {string} text */
  function receive(text) {
    if (settings.verbose) {
      log.debug(`API message: ${redact(text)}`);
    }
    let message;
    try {
      message = JSON.parse(text);
    } catch {
      log.warn(`unparsable API message: ${redact(text)}`);
      return;
    }
    if (message.tokenRefresh) {
      hs.userdefaults.set(TOKEN_KEY, message.tokenRefresh);
      log.info("API token received and saved");
      send("query-state");
    }
    if (message.response === "Pairing response resulted in no action") {
      log.info("pairing not completed; will retry on the next meeting update");
      pairing = false;
    }
    if (
      pending &&
      message.response &&
      message.requestId === pending.requestId
    ) {
      if (message.response === "Success") {
        // The state Teams pushes may come later than the next toggle.
        const isMuted = !pending.before;
        state = { ...state, isMuted };
        pending.confirm(isMuted);
      } else pending.fail(String(message.response));
    }

    const update = message.meetingUpdate;
    if (!update) return;
    const wasReady = canToggle();
    const hadState = state !== null;
    permissions = update.meetingPermissions ?? permissions;
    state = update.meetingState ?? state;
    if (canToggle() !== wasReady) {
      log.info(`API mute control: ${wasReady ? "unavailable" : "ready"}`);
    }
    const canPair = permissions?.canPair;
    if (!canPair) {
      pairing = false;
    } else if (!pairing) {
      pairing = true;
      log.info("pairing requested; approve it in Teams");
      send("pair");
    }
    if (!(hadState || update.meetingState || canPair || queried)) {
      queried = true;
      send("query-state");
    }
    onState();
    if (
      pending &&
      state?.isMuted !== undefined &&
      state.isMuted !== pending.before
    ) {
      pending.confirm(state.isMuted);
    }
  }

  // A refused connection is how we learn that the API is off. Retries stop after
  // apiMaxRetries, so turning the API on later takes a Teams restart.
  function lost() {
    drop();
    if (!running) return;
    failures++;
    if (failures > settings.apiMaxRetries) {
      log.warn(
        `API unreachable after ${settings.apiMaxRetries} retries; giving up until Teams restarts`,
      );
      return;
    }
    retry = hs.timer.doAfter(settings.apiRetryInterval, connect);
  }

  function connect() {
    drop();
    const current = id;
    const query = Object.entries({
      token: hs.userdefaults.get(TOKEN_KEY) ?? "",
      "protocol-version": "2.0.0",
      manufacturer: "Hammerspoon",
      device: name,
      app: name,
      "app-version": version,
    })
      .map(([key, value]) => `${key}=${encodeURIComponent(value)}`)
      .join("&");
    socket = hs.http.openWebSocket(
      `ws://localhost:${settings.apiPort}?${query}`,
    );
    if (!socket) return lost();

    /** @param {() => void} run */
    const handle = (run) => {
      if (current !== id) return;
      try {
        run();
      } catch (error) {
        log.error(`API event failed: ${error}`);
      }
    };
    const unavailable = () =>
      handle(() => {
        log.debug(`API unavailable; retrying in ${settings.apiRetryInterval}s`);
        lost();
      });
    socket
      .setOpenCallback(() =>
        handle(() => {
          failures = 0;
          log.info(`API connected on port ${settings.apiPort}`);
        }),
      )
      .setMessageCallback((text) => handle(() => receive(text)))
      .setCloseCallback(unavailable)
      .setErrorCallback(unavailable);
  }

  return {
    canToggle,
    toggle,
    cancelToggle,
    start() {
      running = true;
      failures = 0;
      connect();
    },
    stop() {
      running = false;
      drop();
    },
    /**
     * Teams pushes its state, so while it is known the tree is not walked.
     * Null when the API has nothing to say.
     * @returns {import("./types").Muted | null}
     */
    muted() {
      if (!socket || state?.isMuted === undefined) return null;
      if (state.isInMeeting === false) return { reason: "not in a meeting" };
      return { muted: state.isMuted };
    },
  };
}

module.exports = { createApi };
