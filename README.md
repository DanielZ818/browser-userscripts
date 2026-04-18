# browser-userscripts

A collection of browser userscripts for improving everyday web apps.

## Included Scripts

### SharePoint Stream Hotkeys

File: `sharepoint-stream-hotkeys.user.js`

Adds keyboard shortcuts to SharePoint-hosted Stream videos.

Features:

- Play and pause with familiar media keys
- Skip backward and forward without using the mouse
- Adjust volume from the keyboard
- Change playback speed with `[` and `]`
- Toggle mute and fullscreen
- Ignores shortcuts while typing in inputs, textareas, or editable fields
- Targets the active visible video on the page

Supported pages:

- `https://*.sharepoint.com/*/_layouts/15/stream.aspx*`

## Shortcuts

| Key | Action |
| --- | --- |
| `Space` / `K` | Play or pause |
| `J` | Jump back 10 seconds |
| `L` | Jump forward 10 seconds |
| `ArrowLeft` | Seek back 5 seconds |
| `ArrowRight` | Seek forward 15 seconds |
| `ArrowUp` | Increase volume |
| `ArrowDown` | Decrease volume |
| `[` | Slower playback speed |
| `]` | Faster playback speed |
| `M` | Mute or unmute |
| `F` | Toggle fullscreen |

## Installation

1. Install a userscript manager such as Tampermonkey.
2. Create a new userscript.
3. Paste in the contents of `sharepoint-stream-hotkeys.user.js`.
4. Save the script and open a supported SharePoint Stream video page.

