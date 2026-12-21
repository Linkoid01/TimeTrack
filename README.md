# TimeTrack

A small Windows desktop time tracker with a Windows 11 look. Enter a date and
Start/End times (or use the presets), then **Log Time** appends the entry to
`time_tracking.xlsx` next to the script.

Repository: <https://github.com/Linkoid01/TimeTrack>

## Requirements

- Windows with **Python 3.10+** (tkinter included; tested on Python 3.14).
- Internet access for the first `pip install`.

## Setup and run

In PowerShell:

```powershell
git clone https://github.com/Linkoid01/TimeTrack.git
cd TimeTrack
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe time.py
```

The first run creates `time_tracking.xlsx` in the project folder.
`time_tracking.xlsx` is ignored by git, so your log stays local.

Quick usage: times accept `937`, `9:37` or `09.37` and are normalised to
`HH:MM`. `Up`/`Down` changes the focused time by 1 minute, `Shift+Up`/`Shift+Down`
by 15 minutes, and the mouse wheel works too. `F5` stamps End Now and `F6` stamps
Start Now; `Tab` moves Start → End → What is done? → Log Time. The last five
saved entries are shown at the bottom; click **? Shortcuts** for the full key
and time-format reference.

## Desktop shortcut (no terminal window)

Point the shortcut directly at `pythonw.exe` (the windowless Python
interpreter), not at `TimeTracker.bat`, so no console window appears.

### Manual

1. Press `Win+R`, type `shell:desktop`, press Enter.
2. In the Desktop folder, right-click an empty area → **New → Shortcut**.
3. Location: `C:\path\to\TimeTrack\.venv\Scripts\pythonw.exe`
   → **Next** → name it `Time Tracker` → **Finish**.
4. Right-click the new shortcut → **Properties**:
   - **Target**: `"C:\path\to\TimeTrack\.venv\Scripts\pythonw.exe" "C:\path\to\TimeTrack\time.py"`
   - **Start in**: `C:\path\to\TimeTrack`
   - **Change Icon…** → `C:\path\to\TimeTrack\assets\time_tracker.ico`
   - Click **OK**.

The **Start in** folder matters: the app stores `time_tracking.xlsx` there.
Keep the `assets` folder next to `time.py` — it contains the app/taskbar icon.
If another PC still shows the Python taskbar icon after pulling the latest code,
unpin/re-pin the app or recreate the shortcut above with the custom icon.

### PowerShell (run from the TimeTrack folder)

```powershell
$repo = (Get-Location).Path
$shell = New-Object -ComObject WScript.Shell
$link = $shell.CreateShortcut("$env:USERPROFILE\Desktop\Time Tracker.lnk")
$link.TargetPath = "$repo\.venv\Scripts\pythonw.exe"
$link.Arguments = "`"$repo\time.py`""
$link.WorkingDirectory = $repo
$link.IconLocation = "$repo\assets\time_tracker.ico"
$link.Save()
```

Double-clicking the resulting **Time Tracker** shortcut opens the app with no
terminal window.

If you prefer the included `TimeTracker.bat`, double-clicking it also opens
the app without leaving a console open (a console may flash briefly while the
`.bat` starts).
