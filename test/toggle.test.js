const test = require("node:test");
const assert = require("node:assert/strict");
const { setup, TEAMS, OTHER } = require("./helpers.js");

test("shows the progress alert before walking the AX tree", (t) => {
  const { ctl, spoon, walks, inFront, makeWindow } = setup(t);
  inFront(makeWindow("Mute mic"));
  spoon.toggleMute();
  assert.deepEqual(ctl.alerts, ["Toggling Teams mute…"]);
  assert.equal(walks.count, 0);
  assert.equal(ctl.keystrokes.length, 0);
});

test("sends Cmd+Shift+M and reports the state once the label flips", async (t) => {
  const s = setup(t);
  const window = s.makeWindow("Mute mic");
  const app = s.inFront(window);
  const toggle = await s.toggle();
  assert.deepEqual(s.ctl.keystrokes, [
    { mods: ["cmd", "shift"], key: "m", app },
  ]);
  assert.equal(toggle.done, false);
  window.buttons[0].elementDescription = "Unmute mic";
  await s.ctl.advance(1);
  assert.equal(toggle.done, true);
  assert.equal(s.ctl.shownAlerts[0].closed, true);
  assert.equal(s.lastAlert(), "🔶 Teams Muted");
  assert.equal(s.walks.count, 1);
});

test("reuses the button of the last toggle, and sends at once", async (t) => {
  const s = setup(t);
  const window = s.makeWindow("Mute mic");
  s.inFront(window);
  await s.toggle();
  window.buttons[0].elementDescription = "Unmute mic";
  await s.ctl.advance(1);
  s.spoon.toggleMute();
  assert.equal(s.ctl.keystrokes.length, 2);
  window.buttons[0].elementDescription = "Mute mic";
  await s.ctl.advance(1);
  assert.equal(s.lastAlert(), "🎤 Teams Unmuted");
  assert.equal(s.walks.count, 1);
});

test("looks the button up again when Teams swaps it out", async (t) => {
  const s = setup(t);
  const window = s.makeWindow("Mute mic");
  s.inFront(window);
  await s.toggle();
  window.buttons[0].elementDescription = null;
  window.buttons.push(s.button("Unmute mic"));
  await s.ctl.advance(1);
  assert.equal(s.lastAlert(), "🔶 Teams Muted");
  assert.equal(s.walks.count, 2);
});

test("looks again when Teams' windows change", async (t) => {
  const s = setup(t);
  const window = s.makeWindow("Mute mic");
  const app = s.inFront(window);
  await s.toggle();
  window.buttons[0].elementDescription = "Unmute mic";
  await s.ctl.advance(1);
  app.allWindows = [window, s.makeWindow("Unmute mic", { isStandard: false })];
  await s.toggle();
  assert.equal(s.walks.count, 2);
});

test("reports when there is no mute button", async (t) => {
  const s = setup(t);
  s.inFront(s.makeWindow(null));
  const toggle = await s.toggle();
  assert.equal(s.ctl.keystrokes.length, 0);
  assert.equal(s.lastAlert(), "🛑 No active Teams call");
  assert.equal(toggle.done, true);
});

test("reports no call, without launching Teams, when it is not running", async (t) => {
  const s = setup(t);
  const toggle = await s.toggle();
  assert.deepEqual(s.ctl.launched, []);
  assert.equal(s.lastAlert(), "🛑 No active Teams call");
  assert.equal(toggle.done, true);
});

test("ignores a second toggle while one is in flight", async (t) => {
  const s = setup(t);
  s.inFront(s.makeWindow("Mute mic"));
  const first = await s.toggle();
  const second = await s.toggle();
  assert.equal(second.done, true);
  assert.equal(first.done, false);
  assert.equal(s.ctl.keystrokes.length, 1);
});

test("clicks the button when the keystroke does not register", async (t) => {
  const s = setup(t);
  const window = s.makeWindow("Mute mic");
  s.inFront(window);
  s.ctl.mouse = { x: 7, y: 8 };
  s.ctl.respondToClicks(() => {
    window.buttons[0].elementDescription = "Unmute mic";
  });
  await s.toggle();
  await s.ctl.advance(2);
  assert.deepEqual(s.ctl.clicks, [{ x: 123, y: 223 }]);
  assert.deepEqual(s.ctl.mouse, { x: 7, y: 8 });
  assert.equal(s.lastAlert(), "🔶 Teams Muted");
});

test("reports when the state does not change even after the click", async (t) => {
  const s = setup(t);
  s.inFront(s.makeWindow("Mute mic"));
  const toggle = await s.toggle();
  await s.ctl.advance(2);
  assert.equal(s.lastAlert(), "🛑 STILL UNMUTED");
  assert.equal(toggle.done, true);
});

function background(t) {
  const s = setup(t);
  const window = s.makeWindow("Mute mic");
  s.ctl.activate(OTHER);
  const app = s.runTeams(window);
  const other = s.hs.application.matchingBundleID(OTHER);
  const label = () => window.buttons[0];
  return { ...s, window, app, other, label };
}

test("sends the keystroke to Teams in the background", async (t) => {
  const s = background(t);
  await s.toggle();
  s.label().elementDescription = "Unmute mic";
  await s.ctl.advance(1);
  assert.equal(s.ctl.keystrokes[0].app, s.app);
  assert.deepEqual(s.ctl.launched, []);
  assert.deepEqual(s.ctl.activations, []);
  assert.equal(s.lastAlert(), "🔶 Teams Muted");
});

test("brings Teams forward only to click, then restores focus", async (t) => {
  const s = background(t);
  s.ctl.respondToClicks(() => {
    s.label().elementDescription = "Unmute mic";
  });
  await s.toggle();
  await s.keystrokePhase();
  assert.deepEqual(s.ctl.launched, [TEAMS]);
  assert.equal(s.ctl.clicks.length, 0);
  s.ctl.activate(TEAMS);
  await s.ctl.advance(1);
  assert.equal(s.ctl.clicks.length, 1);
  assert.deepEqual(
    s.ctl.activations.map((a) => a.bundleID),
    [OTHER],
  );
  assert.equal(s.lastAlert(), "🔶 Teams Muted");
});

test("skips the click when the label catches up once Teams is in front", async (t) => {
  const s = background(t);
  await s.toggle();
  await s.keystrokePhase();
  s.label().elementDescription = "Unmute mic";
  s.ctl.activate(TEAMS);
  await s.ctl.advance(1);
  assert.equal(s.ctl.clicks.length, 0);
  assert.equal(s.lastAlert(), "🔶 Teams Muted");
});

test("reports when Teams never comes forward, and settles once", async (t) => {
  const s = background(t);
  let settled = 0;
  s.spoon.toggleMute().then(() => settled++);
  await s.ctl.advance(20);
  assert.equal(s.ctl.clicks.length, 0);
  assert.equal(s.lastAlert(), "🛑 Teams did not activate in time");
  assert.equal(settled, 1);
});

test("gives up on a stuck toggle, restoring focus", async (t) => {
  const s = background(t);
  const toggle = await s.toggle();
  await s.keystrokePhase();
  s.spoon.clickSettleDelay = 20;
  s.ctl.activate(TEAMS);
  await s.ctl.advance(s.spoon.activationTimeout + 3);
  assert.equal(s.lastAlert(), "🛑 Mute toggle timed out");
  assert.deepEqual(
    s.ctl.activations.map((a) => a.bundleID),
    [OTHER],
  );
  assert.equal(toggle.done, true);
  const alerts = s.ctl.alerts.length;
  await s.ctl.advance(100);
  assert.equal(s.ctl.alerts.length, alerts);
});

test("reports an error thrown mid-toggle instead of staying busy", async (t) => {
  const s = setup(t);
  s.inFront(s.makeWindow("Mute mic"));
  s.hs.eventtap.keyStroke = () => {
    throw new Error("no permission");
  };
  const toggle = await s.toggle();
  assert.equal(toggle.done, true);
  assert.equal(s.lastAlert(), "🛑 Mute toggle failed");
  assert.match(s.logged("error")[0], /no permission/);
});

test("stop() cancels a toggle in flight", async (t) => {
  const s = setup(t);
  s.inFront(s.makeWindow("Mute mic"));
  const toggle = await s.toggle();
  s.spoon.stop();
  await s.ctl.advance(20);
  assert.equal(toggle.done, true);
  assert.equal(s.ctl.clicks.length, 0);
});

test("offers toggleMute as a bindable action", async (t) => {
  const { ctl, spoon } = setup(t);
  spoon.bindHotkeys({ toggleMute: [["ctrl", "alt"], "m"] });
  ctl.hotkeys[0].onPressed();
  assert.equal(ctl.alerts[0], "Toggling Teams mute…");
});

test("default hotkeys name only actions that exist, and bind", (t) => {
  const { spoon, ctl } = setup(t);
  assert.deepEqual(
    Object.keys(spoon.defaultHotkeys).filter((a) => !(a in spoon.bindings)),
    [],
  );
  spoon.bindHotkeys(spoon.defaultHotkeys);
  assert.equal(ctl.hotkeys.length, Object.keys(spoon.defaultHotkeys).length);
});

test("logs Teams starting and quitting once per change", (t) => {
  const s = setup(t);
  const count = (text) =>
    s.logged("info").filter((line) => line.endsWith(text)).length;
  s.spoon.start();
  s.spoon.stop();
  assert.equal(count("Teams no longer running"), 0);
  s.runTeams();
  s.spoon.start();
  s.ctl.launch({ bundleID: TEAMS });
  assert.equal(count("Teams detected running"), 1);
  s.ctl.quit(TEAMS);
  s.spoon.stop();
  assert.equal(count("Teams no longer running"), 1);
});

test("asks for the permission instead of sending a keystroke it may not post", async (t) => {
  const s = setup(t);
  s.ctl.eventPosting = false;
  s.inFront(s.makeWindow("Mute mic"));
  const toggle = await s.toggle();
  assert.equal(s.ctl.keystrokes.length, 0);
  assert.equal(s.ctl.eventPostingRequests, 1);
  assert.equal(
    s.lastAlert(),
    "🛑 Allow Hammerspoon to send keystrokes, then restart it",
  );
  assert.equal(toggle.done, true);
});

test("toggles through the API without the keystroke permission", async (t) => {
  const s = setup(t);
  s.ctl.eventPosting = false;
  s.ready();
  s.spoon.toggleMute();
  assert.equal(s.actions().at(-1), "toggle-mute");
  assert.equal(s.ctl.eventPostingRequests, 0);
});

test("clicks the main window's button when the compact view closes on activation", async (t) => {
  const s = setup(t);
  const main = s.makeWindow("Mute mic");
  const compact = s.makeWindow("Mute mic", { isStandard: false });
  compact.buttons[0].position = { x: 900, y: 10 };
  s.ctl.activate(OTHER);
  const app = s.runTeams(main, compact);
  await s.toggle();
  await s.keystrokePhase();
  app.allWindows = [main];
  s.ctl.activate(TEAMS);
  await s.ctl.advance(1);
  assert.deepEqual(s.ctl.clicks, [{ x: 123, y: 223 }]);
});

for (const [how, settle] of [
  ["rejects", (launch) => launch.reject(new Error("late"))],
  ["resolves to false", (launch) => launch.resolve(false)],
]) {
  test(`an activation that ${how} late leaves the next toggle alone`, async (t) => {
    const s = background(t);
    const launch = Promise.withResolvers();
    s.hs.application.launchOrFocus = () => launch.promise;
    await s.toggle();
    await s.keystrokePhase();
    await s.ctl.advance(s.spoon.activationTimeout);
    assert.equal(s.lastAlert(), "🛑 Teams did not activate in time");
    const next = await s.toggle();
    settle(launch);
    await s.ctl.flush();
    assert.equal(next.done, false);
    s.label().elementDescription = "Unmute mic";
    await s.ctl.advance(0.1);
    assert.equal(next.done, true);
    assert.equal(s.lastAlert(), "🔶 Teams Muted");
  });
}

test("fails at once when Teams cannot be activated", async (t) => {
  const s = background(t);
  s.hs.application.launchOrFocus = () => Promise.resolve(false);
  const toggle = await s.toggle();
  await s.keystrokePhase();
  assert.equal(toggle.done, true);
  assert.equal(s.lastAlert(), "🛑 Teams could not be activated");
});

test("reports an activation that fails with an error", async (t) => {
  const s = background(t);
  s.hs.application.launchOrFocus = () => Promise.reject(new Error("boom"));
  const toggle = await s.toggle();
  await s.keystrokePhase();
  assert.equal(toggle.done, true);
  assert.equal(s.lastAlert(), "🛑 Mute toggle failed");
});

test("does not launch Teams again when it quits mid-toggle", async (t) => {
  const s = background(t);
  const toggle = await s.toggle();
  s.ctl.quit(TEAMS);
  await s.keystrokePhase();
  assert.deepEqual(s.ctl.launched, []);
  assert.equal(toggle.done, true);
  assert.equal(s.lastAlert(), "🛑 No active Teams call");
});

test("does not reject when Hammerspoon throws at the start", async (t) => {
  const s = setup(t);
  const { frontmost } = s.hs.application;
  s.hs.application.frontmost = () => {
    throw new Error("boom");
  };
  await s.spoon.toggleMute();
  assert.equal(s.lastAlert(), "🛑 Mute toggle failed");
  s.hs.application.frontmost = frontmost;
  s.inFront(s.makeWindow("Mute mic"));
  await s.toggle();
  assert.equal(s.ctl.keystrokes.length, 1);
});

test("gives slower settle settings the time they ask for", async (t) => {
  const s = setup(t);
  s.inFront(s.makeWindow("Mute mic"));
  Object.assign(s.spoon, { clickSettleDelay: 1, activationTimeout: 1 });
  await s.toggle();
  await s.ctl.advance(60);
  assert.equal(s.lastAlert(), "🛑 STILL UNMUTED");
});
