const test = require("node:test");
const assert = require("node:assert/strict");
const { setup, TEAMS, MIC, MUTED_MIC } = require("./helpers.js");

test("shows the mic and a green dot in a call, unmuted", (t) => {
  const s = setup(t);
  s.inCall("Mute mic");
  s.spoon.start();
  assert.equal(s.bar().icon.name, MIC);
  assert.equal(s.bar().icon.template, true);
  assert.equal(s.bar().item.title, "🟢");
});

test("follows a mute made in Teams, re-reading the same button", async (t) => {
  const s = setup(t);
  const window = s.inCall("Mute mic");
  s.spoon.start();
  const item = s.bar();
  window.buttons[0].elementDescription = "Unmute mic";
  await s.tick();
  assert.equal(s.bar(), item);
  assert.equal(item.icon.name, MUTED_MIC);
  assert.equal(item.item.title, "🟡");
  assert.equal(s.walks.count, 1);
});

test("keeps one menu bar item while Teams runs, so its place holds", async (t) => {
  const s = setup(t);
  s.mic.isInUse = false;
  s.spoon.start();
  s.ctl.launch({ bundleID: TEAMS, allWindows: [s.makeWindow("Mute mic")] });
  const created = [...s.ctl.menubarItems];
  assert.equal(created.length, 1);
  assert.equal(created[0].autosaveName, "TeamsControl");
  for (let i = 0; i < 2; i++) {
    s.mic.isInUse = true;
    await s.tick();
    assert.ok(s.bar());
    s.mic.isInUse = false;
    await s.tick();
    assert.equal(s.bar(), undefined);
  }
  assert.deepEqual(s.ctl.menubarItems, created);
  s.ctl.quit(TEAMS);
  assert.equal(created[0].destroyed, true);
});

test("can leave out the dot", (t) => {
  const s = setup(t);
  s.inCall("Mute mic");
  Object.assign(s.spoon, { menubarStatusDot: false }).start();
  assert.equal(s.bar().item.title, null);
});

test("hides without walking the tree when no mic is in use", async (t) => {
  const s = setup(t);
  s.inCall("Mute mic");
  s.mic.isInUse = false;
  s.spoon.start();
  assert.equal(s.bar(), undefined);
  assert.equal(s.walks.count, 0);
  s.mic.isInUse = true;
  await s.tick();
  assert.ok(s.bar());
  s.mic.isInUse = false;
  await s.tick();
  assert.equal(s.bar(), undefined);
});

test("prefers the compact view's button over the main window's", (t) => {
  const s = setup(t);
  s.runTeams(
    s.makeWindow("Mute mic"),
    s.makeWindow("Unmute mic", { isStandard: false }),
  );
  s.mic.isInUse = true;
  s.spoon.start();
  assert.equal(s.bar().icon.name, MUTED_MIC);
});

test("walks again as soon as a compact view opens", async (t) => {
  const s = setup(t);
  const main = s.makeWindow("Mute mic");
  const app = s.runTeams(main);
  s.mic.isInUse = true;
  s.spoon.start();
  app.allWindows = [main, s.makeWindow("Unmute mic", { isStandard: false })];
  await s.tick();
  assert.equal(s.bar().icon.name, MUTED_MIC);
});

test("walks less and less often while there is no mute button", async (t) => {
  const s = setup(t);
  s.inCall(null);
  s.spoon.start();
  assert.equal(s.walks.count, 1);
  await s.ctl.advance(4);
  assert.equal(s.walks.count, 1);
  await s.ctl.advance(1);
  assert.equal(s.walks.count, 2);
  await s.ctl.advance(9);
  assert.equal(s.walks.count, 2);
  await s.ctl.advance(1);
  assert.equal(s.walks.count, 3);
});

test("toggles on click, and updates once it settles", async (t) => {
  const s = setup(t);
  const window = s.makeWindow("Mute mic");
  s.mic.isInUse = true;
  s.inFront(window);
  s.spoon.start();
  s.bar().click();
  window.buttons[0].elementDescription = "Unmute mic";
  await s.ctl.advance(0.1);
  assert.equal(s.ctl.keystrokes.length, 1);
  assert.equal(s.bar().icon.name, MUTED_MIC);
});

test("a toggle settling after stop() does not bring the item back", async (t) => {
  const s = setup(t);
  s.mic.isInUse = true;
  s.inFront(s.makeWindow("Mute mic"));
  s.spoon.start();
  s.bar().click();
  s.spoon.stop();
  await s.ctl.advance(20);
  assert.equal(s.bar(), undefined);
});

test("polls only while Teams runs", async (t) => {
  const s = setup(t);
  s.mic.isInUse = true;
  s.spoon.start();
  await s.tick();
  assert.equal(s.bar(), undefined);
  s.ctl.launch({ bundleID: TEAMS, allWindows: [s.makeWindow("Mute mic")] });
  assert.ok(s.bar());
  s.ctl.quit(TEAMS);
  assert.equal(s.bar(), undefined);
  await s.tick();
  assert.equal(s.bar(), undefined);
});

test("showMenubar false shows nothing", (t) => {
  const s = setup(t);
  s.inCall("Mute mic");
  Object.assign(s.spoon, { showMenubar: false }).start();
  assert.equal(s.bar(), undefined);
});

test("logs each change of state once, saying why it is hidden", async (t) => {
  const s = setup(t);
  s.inCall("Mute mic");
  s.mic.isInUse = false;
  s.spoon.start();
  await s.tick();
  s.mic.isInUse = true;
  await s.tick();
  assert.deepEqual(
    s.logged("info").filter((line) => line.includes("Menu bar")),
    [
      "[TeamsControl] Menu bar indicator: hidden: no mic in use",
      "[TeamsControl] Menu bar indicator: unmuted",
    ],
  );
});

test("logs a failed refresh and keeps polling", async (t) => {
  const s = setup(t);
  const window = s.inCall("Mute mic");
  s.spoon.start();
  const { allInputDevices } = s.hs.audiodevice;
  s.hs.audiodevice.allInputDevices = () => {
    throw new Error("AX element went away");
  };
  await s.tick();
  assert.match(s.logged("error")[0], /AX element went away/);
  s.hs.audiodevice.allInputDevices = allInputDevices;
  window.buttons[0].elementDescription = "Unmute mic";
  await s.tick();
  assert.equal(s.bar().icon.name, MUTED_MIC);
});

test("removes the dot when it is turned off", async (t) => {
  const s = setup(t);
  s.inCall("Mute mic");
  s.spoon.start();
  s.spoon.menubarStatusDot = false;
  await s.tick();
  assert.equal(s.bar().item.title, null);
});
