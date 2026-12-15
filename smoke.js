// Run in the Hammerspoon 2 console:
//   require("~/Code/hugoh/TeamsControl.spoon2/smoke.js")
// Join a "Meet now" call in Teams, then press ctrl+alt+cmd+shift+m.
const spoon = hs.spoons.load("TeamsControl", { path: __dirname });
spoon.bindHotkeys({ toggleMute: [["ctrl", "alt", "cmd", "shift"], "m"] });
Object.assign(spoon, { verbose: true }).start();
console.log("TeamsControl started; hs.reload() removes it");
