const path = require("node:path");
const { createHs, loadSpoon } = require("hs2-mock");

const TEAMS = "com.microsoft.teams2";
const OTHER = "com.example.other";
const MIC = "NSTouchBarAudioInputTemplate";
const MUTED_MIC = "NSTouchBarAudioInputMuteTemplate";

function setup(t) {
  const { hs, ctl } = createHs();
  ctl.images.add(MIC);
  ctl.images.add(MUTED_MIC);
  ctl.addAudioDevice({ name: "Built-in Microphone", input: true });
  const mic = ctl.addAudioDevice({ name: "Headset", input: true });
  const console_ = {};
  for (const level of ["debug", "info", "warn", "error"]) {
    console_[level] = t.mock.method(console, level, () => {});
  }
  const logged = (level) =>
    console_[level].mock.calls.map((call) => call.arguments.join(" "));

  const walks = { count: 0 };
  const { windowElement } = hs.ax;
  hs.ax.windowElement = (window) => {
    walks.count++;
    return windowElement(window);
  };

  const spoon = loadSpoon(path.join(__dirname, ".."), hs);
  t.after(() => spoon.stop());

  const button = (label) =>
    ctl.element({
      role: "AXButton",
      elementDescription: label,
      position: { x: 100, y: 200 },
      size: { w: 46, h: 46 },
    });

  /** A Teams window, with a mute button unless `label` is null. */
  function makeWindow(label, { isStandard = true } = {}) {
    const buttons = label === null ? [] : [button(label)];
    const group = ctl.element({ role: "AXGroup", children: buttons });
    const root = ctl.element({ role: "AXWindow", children: [group] });
    const window = ctl.window(root, { isStandard });
    window.buttons = buttons;
    return window;
  }

  /** Teams running with these windows. */
  const runTeams = (...windows) =>
    ctl.addApp({ bundleID: TEAMS, allWindows: windows });
  const inFront = (...windows) => {
    const app = runTeams(...windows);
    ctl.activate(TEAMS);
    return app;
  };
  const inCall = (label) => {
    const window = makeWindow(label);
    runTeams(window);
    mic.isInUse = true;
    return window;
  };

  /** Starts a toggle and lets it past the pause that paints the alert. */
  async function toggle() {
    const state = { done: false };
    state.promise = spoon.toggleMute().then(() => {
      state.done = true;
    });
    await ctl.advance(0.04);
    return state;
  }

  /** Long enough for the keystroke phase to give up. */
  const keystrokePhase = () => ctl.advance(0.55);

  /** The shown menu bar item, or undefined. */
  const bar = () =>
    ctl.menubarItems.find((record) => !record.destroyed && record.visible);
  const tick = () => ctl.advance(spoon.menubarPollInterval);
  const socket = () => ctl.websockets.at(-1);
  const send = (message) => socket().message(JSON.stringify(message));
  const update = (meetingPermissions, meetingState) =>
    send({ meetingUpdate: { meetingPermissions, meetingState } });
  const connect = () => {
    runTeams();
    spoon.start();
    socket().open();
  };
  const actions = () => socket().sent.map((text) => JSON.parse(text).action);
  /** An open API with mute control, and Teams with a button in its tree. */
  const ready = () => {
    inFront(makeWindow("Mute mic"));
    spoon.start();
    socket().open();
    update({ canToggleMute: true }, { isMuted: false, isInMeeting: true });
  };

  return {
    hs,
    ctl,
    spoon,
    mic,
    walks,
    logged,
    button,
    makeWindow,
    runTeams,
    inFront,
    inCall,
    toggle,
    keystrokePhase,
    bar,
    tick,
    socket,
    send,
    update,
    connect,
    ready,
    actions,
    lastAlert: () => ctl.alerts.at(-1),
  };
}

module.exports = { setup, TEAMS, OTHER, MIC, MUTED_MIC };
