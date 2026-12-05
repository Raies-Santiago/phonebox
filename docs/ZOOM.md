# Zoom meeting controls

PhoneBox can show the Zoom meeting you are in (**Live** or **Muted**, whether your video is on, how many people are in
it) and give you three keys on the phone: **mute / unmute**, **start / stop video** and **leave**. They work while
Zoom is minimized or behind other windows, so the meeting stays in reach while you work in something else. The phone
vibrates when someone joins, and warns you when many people leave at once (see [Drop alert](#drop-alert)).

A small PowerShell script, the Zoom bridge, reads the Zoom desktop client's meeting toolbar through Windows
accessibility (MSAA), the way a screen reader does, and presses its buttons the same way. It sends the state to the
agent's [webhook API](GUIDE.md#webhooks); a **Custom HTML** widget shows it and runs the keys as
[shortcuts](GUIDE.md#numbers-for-a-shortcut).

Requirements: Windows 10 or 11 with the PhoneBox agent, and the Zoom desktop client (Zoom Workplace) **in English**.
Windows PowerShell 5.1 comes with Windows; nothing else is installed. Tested with Zoom 7.1.9.

## What it reads and sends

The bridge reads only the names of Zoom's meeting toolbar buttons, such as *"Mute, currently unmuted"*, *"Stop my
video"* and *"Participants, 3 participants"*, and sends to the agent on this computer (`127.0.0.1`):

| Field | Meaning |
|---|---|
| `inMeeting` | A meeting is on |
| `muted`, `videoOn` | Your microphone and camera in Zoom |
| `participants` | How many people are in the meeting, you included |
| `value`, `sub`, `level` | The same as text (**Live** / **Muted** / **No meeting**, "3 participants"), so a **Pushed value** widget can show it too |
| `drop` | For a minute after many people leave at once: `{ from, to, id }`, see [Drop alert](#drop-alert) |
| `lastAction` | What the last key did, for troubleshooting |

Participant names, the meeting's title, ID and chat never leave Zoom. The bridge makes no other connection; see the
Webhooks row in [PRIVACY.md](../PRIVACY.md). The value expires 30 seconds after the bridge's last update, so the widget
shows **Bridge off** when the bridge stops.

## 1. Install the script

Keep it where PhoneBox keeps its own files (PowerShell):

```powershell
$dir = "$env:LOCALAPPDATA\PhoneBox\zoom-bridge"
New-Item -ItemType Directory -Force $dir | Out-Null
Invoke-WebRequest -UseBasicParsing -OutFile "$dir\zoom-bridge.ps1" `
    https://raw.githubusercontent.com/ersinkoc/phonebox/main/docs/zoom-bridge.ps1
```

Read it before you run it: [zoom-bridge.ps1](zoom-bridge.ps1). Join a meeting and try it:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "$env:LOCALAPPDATA\PhoneBox\zoom-bridge\zoom-bridge.ps1" state
```

It prints the state, for example `{"value":"Live","sub":"1 participant",...,"inMeeting":true,...}`. The first run
takes a second longer: it compiles a small helper and keeps it in the same folder.

| Command | What it does |
|---|---|
| `zoom-bridge.ps1 watch` | Keeps the state on the agent while it runs (once a second; once every 10 seconds when nothing changes) |
| `zoom-bridge.ps1 state` | Prints the state once |
| `zoom-bridge.ps1 mute` | Presses Mute or Unmute |
| `zoom-bridge.ps1 video` | Presses Start video or Stop video |
| `zoom-bridge.ps1 leave` | Leaves the meeting, see [Leaving](#leaving) |

| Option | Meaning |
|---|---|
| `-Agent <url>` | Where the agent is (default `http://127.0.0.1:8765`) |
| `-Key <key>` | The key of the pushed value (default `zoom`). The widget reads `zoom`: change `KEY` at the top of its script too |
| `-Interval <seconds>` | How often `watch` reads Zoom (default 1) |
| `-NoJoinNotification` | No phone notification when someone joins |
| `-NoDropAlert` | No warning when many people leave at once |
| `-DropMin <n>`, `-DropPercent <n>`, `-DropWindow <seconds>` | When the drop alert fires (default 2 people, 25 %, 60 seconds), see [Drop alert](#drop-alert) |
| `-DropRepeat <n>` | How many times the drop notification is sent, 3 seconds apart (default 3) |
| `-DropPage <page id>` | The page the phone switches to with a drop alert, such as the one holding the widget (default: none) |

## 2. Start the bridge with Windows

`conhost.exe --headless` runs it without a console window. This adds it to the Startup folder and starts it now:

```powershell
$script = "$env:LOCALAPPDATA\PhoneBox\zoom-bridge\zoom-bridge.ps1"
$arguments = "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$script`" watch"
$link = (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path ([Environment]::GetFolderPath('Startup')) 'PhoneBox Zoom bridge.lnk'))
$link.TargetPath = 'conhost.exe'; $link.Arguments = $arguments; $link.Description = 'PhoneBox Zoom bridge'; $link.Save()
Start-Process conhost.exe -ArgumentList $arguments
```

Only one copy runs at a time; starting another one does nothing. Turn it off in Task Manager › Startup apps.

## 3. Add the shortcuts

In the settings, open **Shortcuts** and add three, each with **Command** `conhost.exe` and these **Arguments**
(with your user name in the path):

| ID | Label | Arguments |
|---|---|---|
| `zoom-mute` | Zoom mute | `--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Users\<you>\AppData\Local\PhoneBox\zoom-bridge\zoom-bridge.ps1" mute` |
| `zoom-video` | Zoom video | the same, ending in `video` |
| `zoom-leave` | Zoom leave | the same, ending in `leave` |

In `config.json` they look like this:

```json
{ "id": "zoom-mute", "label": "Zoom mute", "icon": "🎤", "color": "#f59e0b", "cmd": "conhost.exe",
  "args": "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File \"C:\\Users\\<you>\\AppData\\Local\\PhoneBox\\zoom-bridge\\zoom-bridge.ps1\" mute" }
```

They can also go on a **Shortcut grid** or **Big button** of their own.

## 4. Add the widget

Add a **Custom HTML** widget to a page (a whole page, 12 × 6, or half of one works well), paste
[zoom-widget.html](zoom-widget.html) into its **HTML** option and save. It shows:

- a dot and the state: green **In meeting**, orange **Muted**, grey **No meeting** or **Bridge off**;
- the number of people in the meeting;
- **Mute**, **Stop video** and **Leave**. Leave asks for a second tap within 3 seconds;
- an orange **People are leaving: 12 → 8** banner for a minute after a [drop](#drop-alert), with a siren.

The labels follow the phone's language: Spanish on a phone set to Spanish, English otherwise. A key stays dimmed until
the next update after a tap, about a second.

## Drop alert

When the participant count falls abruptly, for example because the meeting is wrapping up while Zoom is behind
other windows, the phone makes sure you notice:

- `watch` sends an error-level notification (the long vibration, a chime, and it lights up the night screen):
  *"People are leaving: 12 -> 8 in the meeting"*, three times, 3 seconds apart (`-DropRepeat`);
- with `-DropPage <page id>`, the first one also switches the phone to the page that holds the widget;
- the widget plays a two-tone siren for 6 seconds, at full volume and pitched at 2–3 kHz, where a phone's speaker is
  loudest, and shows a banner for a minute. Tap the banner to stop the siren.

The siren and the chime play at the phone's **media** volume, not the ringer's. Raising **Settings › General › Display
› Sound volume** in PhoneBox makes the chime louder too.

A drop is measured from the highest count of the last 60 seconds: at least **2 people** and at least **25 %** of them
must have left. One person leaving a meeting of two is not a drop; 12 → 8 or 4 → 2 is, whether they leave together or
one by one within the minute. The drop has to show on two readings in a row (about 2 seconds), so a count Zoom
misreads for a moment is ignored. After an alert, the next one is measured from the new count, so 12 → 8 → 4 warns
twice. The meeting ending, or you leaving it, is not a drop.

Change the thresholds with `-DropMin`, `-DropPercent` and `-DropWindow` on the `watch` command line (in the Startup
shortcut), or turn the alert off with `-NoDropAlert`. Moving to a breakout room changes the count Zoom shows and can
look like a drop.

## Leaving

**Leave** presses Zoom's **End** button and answers the dialog it opens with **Leave meeting**. It never chooses
**End meeting for all**: the meeting goes on for the others. When you are the host and others stay, Zoom asks you to
assign a new host with one already picked; the bridge takes it (**Assign and leave**). If you want someone else as
the host, make them host in Zoom first.

## Limitations

- **English only.** The bridge finds the buttons by their English names (`$Pattern` at the top of the script). With
  Zoom in another language it reports **No meeting**.
- **A Zoom update can rename a button.** Then a key reports, for example, `mute: no microphone button` in `lastAction`,
  and `state` may report **No meeting**. Run `state` after updating Zoom.
- **Windows and the desktop client only.** Zoom in a browser, on macOS or on Linux is not read.
- **Not tried yet:** webinars, breakout rooms and meetings where the host does not allow you to unmute.
- A key takes about half a second on the computer, plus the phone's round trip.

## Troubleshooting

| Problem | What to try |
|---|---|
| The widget says **Bridge off** | The bridge is not running: start it (step 2), or run `zoom-bridge.ps1 watch` in a PowerShell window to see its messages |
| **No meeting** during a meeting | Check that Zoom is in English (Settings › General › Language), then run `state` |
| A key does nothing | Check that the shortcut's ID is exactly `zoom-mute`, `zoom-video` or `zoom-leave`: the widget runs those IDs. Run the shortcut's command in PowerShell (without `conhost.exe --headless`) to see its output |
| The participant count stays 0 | Zoom keeps the toolbar of a meeting that has ended; the bridge ignores it. If it persists in a meeting, run `state` and report the Zoom version |

## Uninstall

Delete the **PhoneBox Zoom bridge** shortcut from the Startup folder (`shell:startup`), the folder
`%LOCALAPPDATA%\PhoneBox\zoom-bridge`, the three shortcuts and the widget. `DELETE /api/push/zoom` removes the last
state from the agent.
