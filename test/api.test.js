const test = require("node:test");
const assert = require("node:assert/strict");
const { setup, TEAMS, OTHER, MIC, MUTED_MIC } = require("./helpers.js");

const TOKEN = "TeamsControl.apiToken";
const STATE = { isMuted: false, isInMeeting: true };
const CAN = { canToggleMute: true };

test("connects while Teams runs, with the saved token encoded", (t) => {
  const s = setup(t);
  s.ctl.defaults.set(TOKEN, "a&b+c");
  s.spoon.start();
  assert.equal(s.ctl.websockets.length, 0);
  s.ctl.launch({ bundleID: TEAMS });
  assert.match(s.socket().url, /^ws:\/\/localhost:8124\?token=a%26b%2Bc&/);
});

test("does not connect when useApi is off", (t) => {
  const s = setup(t);
  s.runTeams();
  Object.assign(s.spoon, { useApi: false }).start();
  assert.equal(s.ctl.websockets.length, 0);
});

test("toggles through the API without a keystroke", async (t) => {
  const s = setup(t);
  s.ready();
  const toggle = await s.toggle();
  assert.deepEqual(JSON.parse(s.socket().sent[0]), {
    requestId: 1,
    action: "toggle-mute",
    parameters: {},
  });
  s.update(CAN, { ...STATE, isMuted: true });
  await s.ctl.flush();
  assert.equal(toggle.done, true);
  assert.equal(s.lastAlert(), "🔶 Teams Muted");
  assert.equal(s.ctl.keystrokes.length, 0);
});

test("takes a Success response as confirmation", async (t) => {
  const s = setup(t);
  s.ready();
  await s.toggle();
  s.send({ response: "Success", requestId: 1 });
  await s.ctl.flush();
  assert.equal(s.lastAlert(), "🔶 Teams Muted");
});

for (const [why, fail] of [
  ["rejects it", (s) => s.send({ response: "Not allowed", requestId: 1 })],
  ["drops the connection", (s) => s.socket().remoteClose()],
  ["does not answer", (s) => s.ctl.advance(2 * s.spoon.apiConfirmTimeout)],
]) {
  test(`falls back to the keystroke when Teams ${why}`, async (t) => {
    const s = setup(t);
    s.ready();
    await s.toggle();
    assert.equal(s.ctl.keystrokes.length, 0);
    await fail(s);
    await s.ctl.advance(0.05);
    assert.equal(s.ctl.keystrokes.length, 1);
  });
}

test("asks for the state before the keystroke, and does not toggle twice when Teams was slow", async (t) => {
  const s = setup(t);
  s.ready();
  const toggle = await s.toggle();
  await s.ctl.advance(s.spoon.apiConfirmTimeout);
  assert.deepEqual(s.actions(), ["toggle-mute", "query-state"]);
  s.update(CAN, { ...STATE, isMuted: true });
  await s.ctl.flush();
  assert.equal(toggle.done, true);
  assert.equal(s.lastAlert(), "🔶 Teams Muted");
  await s.ctl.advance(2);
  assert.equal(s.ctl.keystrokes.length, 0);
});

test("uses the keystroke when Teams reports no meeting", async (t) => {
  const s = setup(t);
  s.ready();
  s.update(CAN, { ...STATE, isInMeeting: false });
  await s.toggle();
  assert.deepEqual(s.actions(), []);
  assert.equal(s.ctl.keystrokes.length, 1);
});

test("uses the keystroke once the connection has dropped", async (t) => {
  const s = setup(t);
  s.ready();
  s.socket().error("lost");
  await s.toggle();
  assert.equal(s.ctl.keystrokes.length, 1);
});

test("shows the pushed state without walking the tree", (t) => {
  const s = setup(t);
  s.connect();
  s.update(CAN, { isMuted: true, isInMeeting: true });
  assert.equal(s.bar().icon.name, MUTED_MIC);
  s.update(CAN, STATE);
  assert.equal(s.bar().icon.name, MIC);
  assert.equal(s.walks.count, 0);
  s.update({}, { isMuted: false, isInMeeting: false });
  assert.equal(s.bar(), undefined);
});

test("saves a new token and asks for the meeting state", (t) => {
  const s = setup(t);
  s.connect();
  s.send({ tokenRefresh: "new" });
  assert.equal(s.ctl.defaults.get(TOKEN), "new");
  assert.deepEqual(s.actions(), ["query-state"]);
});

test("pairs once each time Teams allows it", (t) => {
  const s = setup(t);
  s.connect();
  s.update({ canPair: true }, {});
  s.update({ canPair: true }, {});
  assert.deepEqual(s.actions(), ["pair"]);
  s.update({ canPair: false }, {});
  s.update({ canPair: true }, {});
  assert.deepEqual(s.actions(), ["pair", "pair"]);
});

test("asks once for a meeting state that did not come", (t) => {
  const s = setup(t);
  s.connect();
  s.update(CAN);
  s.update(CAN);
  assert.deepEqual(s.actions(), ["query-state"]);
});

test("retries a refused connection, then gives up with one warning", async (t) => {
  const s = setup(t);
  s.runTeams();
  Object.assign(s.spoon, { apiMaxRetries: 2 }).start();
  for (let attempt = 0; attempt < 3; attempt++) {
    s.socket().error("refused");
    await s.ctl.advance(s.spoon.apiRetryInterval);
  }
  assert.equal(s.ctl.websockets.length, 3);
  assert.equal(s.logged("warn").length, 1);
  s.ctl.launch({ bundleID: TEAMS });
  assert.equal(s.ctl.websockets.length, 4);
});

test("forgives earlier failures once connected", async (t) => {
  const s = setup(t);
  s.runTeams();
  Object.assign(s.spoon, { apiMaxRetries: 1 }).start();
  s.socket().error("refused");
  await s.ctl.advance(s.spoon.apiRetryInterval);
  s.socket().open();
  s.socket().remoteClose();
  await s.ctl.advance(s.spoon.apiRetryInterval);
  assert.equal(s.ctl.websockets.length, 3);
});

test("closes the socket and stops retrying on stop or quit", async (t) => {
  const s = setup(t);
  s.connect();
  s.ctl.quit(TEAMS);
  assert.equal(s.socket().readyState, 3);
  await s.ctl.advance(100);
  assert.equal(s.ctl.websockets.length, 1);
});

test("logs messages only when verbose, without the token", (t) => {
  const s = setup(t);
  s.connect();
  s.send({ tokenRefresh: "s3cret" });
  assert.deepEqual(s.logged("debug"), []);
  s.spoon.verbose = true;
  s.send({ tokenRefresh: "s3cret" });
  const logged = s.logged("debug").join("\n");
  assert.doesNotMatch(logged, /s3cret/);
  assert.match(logged, /<redacted>/);
});

test("logs what goes wrong in a socket callback instead of throwing", (t) => {
  const s = setup(t);
  s.connect();
  s.hs.userdefaults.set = () => {
    throw new Error("boom");
  };
  s.send({ tokenRefresh: "x" });
  assert.match(s.logged("error")[0], /boom/);
  s.socket().message("not json");
  assert.match(s.logged("warn")[0], /not json/);
});

test("toggles back correctly before Teams pushes its new state", async (t) => {
  const s = setup(t);
  s.ready();
  await s.toggle();
  s.send({ response: "Success", requestId: 1 });
  await s.toggle();
  s.send({ response: "Success", requestId: 2 });
  assert.equal(s.lastAlert(), "🎤 Teams Unmuted");
});

/** A toggle whose connection drops, with the button then reading `label`. */
async function dropped(t, label) {
  const s = setup(t);
  const window = s.makeWindow("Mute mic");
  s.ctl.activate(OTHER);
  s.runTeams(window);
  s.spoon.start();
  s.socket().open();
  s.update(CAN, STATE);
  await s.toggle();
  window.buttons[0].elementDescription = label;
  s.socket().remoteClose();
  await s.ctl.advance(0.05);
  return { ...s, window };
}

test("does not undo an API toggle that worked unconfirmed", async (t) => {
  const s = await dropped(t, "Unmute mic");
  s.ctl.activate(TEAMS);
  await s.ctl.advance(0.05);
  assert.equal(s.lastAlert(), "🔶 Teams Muted");
  assert.equal(s.ctl.keystrokes.length, 0);
});

test("does not take a frozen label for an API toggle that worked", async (t) => {
  const s = await dropped(t, "Unmute mic");
  assert.equal(s.lastAlert(), "Toggling Teams mute…");
  s.window.buttons[0].elementDescription = "Mute mic";
  s.ctl.activate(TEAMS);
  await s.ctl.advance(0.05);
  assert.equal(s.ctl.keystrokes.length, 1);
});

test("keeps the token of an unparsable message out of the log", (t) => {
  const s = setup(t);
  s.connect();
  s.socket().message('{"tokenRefresh":"s3cret"');
  s.socket().message('{"tokenRefresh":"s3cr');
  const logged = s.logged("warn").join("\n");
  assert.match(logged, /<redacted>/);
  assert.doesNotMatch(logged, /s3cr/);
});

test("pairs again after a pairing that was not completed", (t) => {
  const s = setup(t);
  s.connect();
  s.update({ canPair: true }, {});
  s.send({ response: "Pairing response resulted in no action" });
  s.update({ canPair: true }, {});
  assert.deepEqual(s.actions(), ["pair", "pair"]);
});
