# TeamsControl

A [Hammerspoon 2](https://github.com/Hammerspoon/Hammerspoon2) Spoon. Toggle the Microsoft Teams microphone from any app, and see whether it worked.

## Install

Add this to your Hammerspoon 2 config:

```js
hs.spoons.use("TeamsControl", {
  source:
    "https://github.com/hugoh/TeamsControl.spoon2/releases/latest/download/TeamsControl.spoon2.zip",
  hotkeys: "default", // toggleMute on ctrl+alt+cmd+M
  start: true,
});
```

The first time it runs, it downloads and installs the Spoon in the background, with a notification when it is ready.
After that it loads the installed copy.

- **Update**: run `hs.spoons.update("TeamsControl")` in the console, then reload your config.
- **Pin a version**: use a [release](https://github.com/hugoh/TeamsControl.spoon2/releases)'s own zip URL as `source`, and
  its SHA-256, shown on the release page, as `sha256`.
- **Install by hand**: download `TeamsControl.spoon2.zip` from the
  [latest release](https://github.com/hugoh/TeamsControl.spoon2/releases/latest), unzip it, and double-click
  `TeamsControl.spoon2`. `source` is then not needed, but `hs.spoons.update()` can't update it.

Use the release zip, not `source: "hugoh/TeamsControl.spoon2"`: the repository is not a ready-to-run Spoon.

## Configure

The examples below leave out `source`: add their options to the `hs.spoons.use()` call above rather than calling it twice.

```js
hs.spoons.use("TeamsControl", {
  hotkeys: "default", // toggleMute on ctrl+alt+cmd+M
  start: true,
});

// or, configured:
hs.spoons.use("TeamsControl", {
  config: { showMenubar: false },
  hotkeys: { toggleMute: [["ctrl", "alt", "cmd"], "t"] },
  start: true,
});
```

`toggleMute()` toggles the meeting microphone from any app and says in an alert whether it worked. It returns a
Promise that settles with the toggle, so a launcher can show that it is busy. During calls a menu bar item shows
the state; clicking it toggles. See the [API reference](https://teamscontrol-spoon2.larve.net/api/) for every
setting.

TeamsControl needs Hammerspoon 2 1.0.0-beta.6 or later and Accessibility permission. Without the Teams local API,
it also needs permission to send keystrokes, which it asks for on the first toggle; restart Hammerspoon after
allowing it.

Without the API, Teams must be in English: the mute button is found by its label. In any other language,
TeamsControl reports "No active Teams call".

## Teams local API (optional)

With Teams' third-party API on, toggles need no keystroke or focus change; otherwise TeamsControl sends
Cmd+Shift+M and, if that does not register, clicks the button. To turn the API on, put
`{"thirdPartyDevices/thirdPartyDevicesManagerEnabled": true}` in
`~/Library/Containers/com.microsoft.teams2/Data/Library/Application Support/Microsoft/MSTeams/configuration.json`,
restart Teams, join a call and approve TeamsControl. A pairing made by the Hammerspoon 1 spoon does not carry
over.

## Credits

The button lookup is adapted from [RobvH/teams-mac-hotkeys](https://github.com/RobvH/teams-mac-hotkeys). The API
client follows [asp55/MSTeams.spoon2](https://github.com/asp55/MSTeams.spoon2) (MIT, © 2026 asp55).

## Develop

`mise run test` type-checks and tests against [hs2-mock](https://github.com/hugoh/hs2-mock). To run the
working copy: `hs.spoons.load("TeamsControl", { path: "~/Code/hugoh/TeamsControl.spoon2" })`.
