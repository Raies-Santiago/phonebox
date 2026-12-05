<#
.SYNOPSIS
  Zoom bridge for PhoneBox: shows the Zoom meeting on the phone and mutes, stops the video or leaves from it.

.DESCRIPTION
  Reads the Zoom desktop client's meeting toolbar through Windows accessibility (MSAA), the same way a screen reader
  does, so it works while Zoom is minimized or behind other windows. Nothing goes through Zoom's servers.

    zoom-bridge.ps1 watch    keeps the state on the agent (POST /api/push/zoom) while it runs; start it at sign-in.
                             It also notifies the phone when someone joins and when many people leave at once.
    zoom-bridge.ps1 state    prints the state once, as JSON
    zoom-bridge.ps1 mute     presses Mute / Unmute         (PhoneBox shortcut)
    zoom-bridge.ps1 video    presses Start / Stop video    (PhoneBox shortcut)
    zoom-bridge.ps1 leave    presses End, then "Leave meeting" (never "End meeting for all")

  The toolbar's names depend on Zoom's language; this reads the English client. See docs/ZOOM.md.
#>
param(
    [ValidateSet('watch', 'state', 'mute', 'video', 'leave')][string]$Action = 'watch',
    [string]$Agent = 'http://127.0.0.1:8765',
    [ValidatePattern('^[A-Za-z0-9._-]{1,64}$')][string]$Key = 'zoom',
    [ValidateRange(0.3, 60)][double]$Interval = 1,
    # sends a phone notification when someone joins the meeting
    [switch]$NoJoinNotification,
    # warns when the participant count falls by at least -DropMin people and -DropPercent of the highest count seen
    # in the last -DropWindow seconds
    [switch]$NoDropAlert,
    [ValidateRange(1, 1000)][int]$DropMin = 2,
    [ValidateRange(1, 100)][int]$DropPercent = 25,
    [ValidateRange(5, 3600)][int]$DropWindow = 60,
    # how many times the drop notification is sent (3 seconds apart), and the page the phone switches to with it
    [ValidateRange(1, 10)][int]$DropRepeat = 3,
    [string]$DropPage = ''
)
$ErrorActionPreference = 'Stop'

# The names Zoom gives its toolbar buttons (English client).
$Pattern = @{
    Mic          = '^(Mute|Unmute), currently'      # "Mute, currently unmuted, Alt+A, …" / "Unmute, currently muted, …"
    Muted        = '^Unmute'
    Video        = '^(Start|Stop) my video'          # "Stop my video, Alt+V" while the camera is on
    VideoOn      = '^Stop'
    Participants = '^Participants\b.*?(\d+) participants'
    End          = '^(End|Leave), Alt\+Q'
    LeaveButton  = '^Leave meeting$'                 # in the "End meeting or leave meeting?" dialog
    AssignButton = '^Assign and leave$'              # its second step when a host leaves others behind
}

$source = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using Accessibility;

public static class PhoneBoxZoom {
    [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint id, ref Guid iid, [MarshalAs(UnmanagedType.Interface)] out object obj);
    [DllImport("oleacc.dll")] static extern int AccessibleChildren(IAccessible parent, int start, int count, [Out] object[] children, out int obtained);
    delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr FindWindow(string cls, string title);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern bool IsIconic(IntPtr h);

    static string ClassOf(IntPtr h) { var sb = new StringBuilder(256); GetClassName(h, sb, 256); return sb.ToString(); }

    static IntPtr FindChild(IntPtr parent, string cls) {
        IntPtr found = IntPtr.Zero;
        EnumChildWindows(parent, (h, l) => { if (ClassOf(h) == cls) { found = h; return false; } return true; }, IntPtr.Zero);
        return found;
    }

    /// <summary>Every meeting toolbar ("Meeting tools"). Zoom keeps the windows of meetings that have ended, toolbar and
    /// all, and hides every one while minimized, so there can be several, hidden ones included; the caller picks.</summary>
    public static IntPtr[] Toolbars() {
        var bars = new List<IntPtr>();
        EnumWindows((h, l) => {
            if (ClassOf(h) != "ConfMultiTabContentWndClass") return true;
            var c = FindChild(h, "ZPControlPanelClass");
            if (c != IntPtr.Zero) bars.Add(c);
            return true;
        }, IntPtr.Zero);
        return bars.ToArray();
    }

    [DllImport("user32.dll")] static extern IntPtr GetAncestor(IntPtr h, uint flags);
    public static string WindowState(IntPtr bar) {
        IntPtr top = GetAncestor(bar, 2 /* GA_ROOT */);
        return IsIconic(top) ? "minimized" : IsWindowVisible(top) ? "visible" : "hidden";
    }

    static IAccessible Root(IntPtr hwnd) {
        Guid iid = new Guid("618736E0-3C3D-11CF-810C-00AA00389B71"); object o;
        return AccessibleObjectFromWindow(hwnd, 0xFFFFFFFC /* OBJID_CLIENT */, ref iid, out o) == 0 ? o as IAccessible : null;
    }

    static void Walk(IAccessible acc, List<KeyValuePair<string, IAccessible>> list, int depth) {
        if (acc == null || depth > 15) return;
        string name = null; try { name = acc.get_accName(0); } catch {}
        if (!string.IsNullOrEmpty(name)) list.Add(new KeyValuePair<string, IAccessible>(name, acc));
        int count = 0; try { count = acc.accChildCount; } catch {}
        if (count <= 0) return;
        var kids = new object[count]; int got;
        if (AccessibleChildren(acc, 0, count, kids, out got) != 0) return;
        for (int i = 0; i < got; i++) Walk(kids[i] as IAccessible, list, depth + 1);
    }

    static List<KeyValuePair<string, IAccessible>> Elements(IntPtr hwnd) {
        var list = new List<KeyValuePair<string, IAccessible>>();
        if (hwnd != IntPtr.Zero) Walk(Root(hwnd), list, 0);
        return list;
    }

    /// <summary>The names of the toolbar's elements (hidden ones too: a hidden toolbar marks every element invisible).</summary>
    public static string[] Names(IntPtr hwnd) {
        var r = new List<string>(); foreach (var kv in Elements(hwnd)) r.Add(kv.Key); return r.ToArray();
    }

    /// <summary>Presses (default action) the first element whose name matches; false if there is none.</summary>
    public static bool Press(IntPtr hwnd, string pattern) {
        foreach (var kv in Elements(hwnd))
            if (Regex.IsMatch(kv.Key, pattern)) { kv.Value.accDoDefaultAction(0); return true; }
        return false;
    }

    /// <summary>Presses the first element on screen (not STATE_SYSTEM_INVISIBLE) whose name matches.</summary>
    static bool PressVisible(IntPtr hwnd, string pattern) {
        foreach (var kv in Elements(hwnd)) {
            int state = 0; try { state = (int)kv.Value.get_accState(0); } catch {}
            if ((state & 0x8000) == 0 && Regex.IsMatch(kv.Key, pattern)) { kv.Value.accDoDefaultAction(0); return true; }
        }
        return false;
    }

    static IntPtr LeaveDialog() {
        IntPtr dlg = FindWindow("zLeaveWndClass", null);
        return dlg != IntPtr.Zero && IsWindowVisible(dlg) ? dlg : IntPtr.Zero;
    }

    /// <summary>
    /// End on the toolbar, then "Leave meeting" in the dialog it opens. A host who leaves others behind gets a second
    /// step in the same dialog, "Assign a new host", with a participant already picked: "Assign and leave" takes it.
    /// The dialog closes as soon as it loses focus, so it is answered right away, in the same process. The caller
    /// checks whether the meeting is really gone.
    /// </summary>
    public static string Leave(IntPtr toolbar, string endPattern, string leavePattern, string assignPattern) {
        if (!Press(toolbar, endPattern)) return "no End button";
        IntPtr dlg = IntPtr.Zero;
        for (int i = 0; i < 60 && dlg == IntPtr.Zero; i++) { Thread.Sleep(50); dlg = LeaveDialog(); }
        if (dlg == IntPtr.Zero) return "no dialog";   // some meetings leave at once
        if (!PressVisible(dlg, leavePattern)) {
            // the dialog may already be on its second step (left open from an earlier press)
            return PressVisible(dlg, assignPattern) ? "assigned a new host and left" : "the leave dialog has no Leave meeting button";
        }
        for (int i = 0; i < 30; i++) {
            Thread.Sleep(50);
            dlg = LeaveDialog();
            if (dlg == IntPtr.Zero) return "left";
            if (PressVisible(dlg, assignPattern)) return "assigned a new host and left";
        }
        return "the leave dialog stayed open";
    }
}
'@

# Compiling takes about a second; the compiled helper is kept next to PhoneBox's data, one per version of the source.
function Import-Helper {
    $sha = [Security.Cryptography.SHA256]::Create()
    $hash = -join ($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($source))[0..7] | ForEach-Object { $_.ToString('x2') })
    $dir = Join-Path $env:LOCALAPPDATA 'PhoneBox\zoom-bridge'
    $dll = Join-Path $dir "PhoneBoxZoom-$hash.dll"
    if (-not (Test-Path $dll)) {
        New-Item -ItemType Directory -Force $dir | Out-Null
        Get-ChildItem $dir -Filter 'PhoneBoxZoom-*.dll' -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
        $tmp = "$dll.$PID.tmp"
        Add-Type -TypeDefinition $source -ReferencedAssemblies Accessibility -OutputAssembly $tmp -OutputType Library
        Move-Item -Force $tmp $dll
    }
    Add-Type -Path $dll
}

# The toolbar of the meeting that is on, or $null. Zoom keeps the toolbars of meetings that have ended: those count 0
# participants, while a meeting always counts you.
function Find-Meeting {
    $best = $null
    foreach ($bar in [PhoneBoxZoom]::Toolbars()) {
        $names = @([PhoneBoxZoom]::Names($bar))
        $mic = $names | Where-Object { $_ -match $Pattern.Mic } | Select-Object -First 1
        if (-not $mic) { continue }
        $people = $null
        foreach ($n in $names) { if ($n -match $Pattern.Participants) { $people = [int]$Matches[1]; break } }
        $window = [PhoneBoxZoom]::WindowState($bar)
        if (-not ($people -ge 1 -or ($null -eq $people -and $window -ne 'hidden'))) { continue }
        $m = [pscustomobject]@{ Bar = $bar; Names = $names; Mic = $mic; People = $people; Window = $window }
        if (-not $best -or ($window -eq 'visible' -and $best.Window -ne 'visible')) { $best = $m }
    }
    $best
}

function Get-ZoomState($Meeting = (Find-Meeting)) {
    if (-not $Meeting) { return [ordered]@{ value = 'No meeting'; inMeeting = $false } }
    $names = $Meeting.Names; $people = $Meeting.People
    $video = $names | Where-Object { $_ -match $Pattern.Video } | Select-Object -First 1
    $muted = $Meeting.Mic -match $Pattern.Muted
    $videoOn = if ($video) { $video -match $Pattern.VideoOn } else { $null }
    [ordered]@{
        value        = if ($muted) { 'Muted' } else { 'Live' }
        sub          = if ($null -ne $people) { "$people participant$(if ($people -ne 1) { 's' })" } else { '' }
        level        = if ($muted) { 'warn' } else { 'ok' }
        inMeeting    = $true
        muted        = $muted
        videoOn      = $videoOn
        participants = $people
        canLeave     = [bool]($names | Where-Object { $_ -match $Pattern.End } | Select-Object -First 1)
        window       = $Meeting.Window
    }
}

function Send-Agent([string]$Path, $Body) {
    $json = $Body | ConvertTo-Json -Compress -Depth 5
    Invoke-RestMethod -UseBasicParsing -Method Post -Uri "$Agent$Path" -ContentType 'application/json; charset=utf-8' `
        -Body ([Text.Encoding]::UTF8.GetBytes($json)) -TimeoutSec 3 | Out-Null
}

# A heartbeat keeps the value fresh; when the bridge stops, it expires and the widget says so.
function Send-State($State) { Send-Agent "/api/push/$Key`?ttl=30" $State }

# An abrupt drop: from the highest count of the last -DropWindow seconds, at least -DropMin people and -DropPercent
# of them have left. 2 -> 1 is one person leaving; 12 -> 8 or 4 -> 2 is a drop.
function Test-Drop([int]$Peak, [int]$Now) {
    $gone = $Peak - $Now
    $Peak -gt 0 -and $gone -ge $DropMin -and (100.0 * $gone / $Peak) -ge $DropPercent
}

# Watches the participant count of the meeting that is on. Step() takes each reading and returns the drop to report,
# or $null. A drop counts once it shows on two readings in a row, so a count Zoom misreads for a moment is ignored.
function New-DropWatch {
    $w = [pscustomobject]@{ History = New-Object Collections.Generic.List[object]; Pending = $false }
    $w | Add-Member ScriptMethod Step {
        param($People, [datetime]$At)
        $h = $this.History
        if ($null -eq $People) { $h.Clear(); $this.Pending = $false; return $null }
        $h.Add([pscustomobject]@{ At = $At; N = [int]$People })
        while ($h.Count -gt 1 -and ($At - $h[0].At).TotalSeconds -gt $DropWindow) { $h.RemoveAt(0) }
        $peak = ($h | Measure-Object N -Maximum).Maximum
        if (-not (Test-Drop $peak $People)) { $this.Pending = $false; return $null }
        if (-not $this.Pending) { $this.Pending = $true; return $null }
        # report it once: from now on a new drop is measured from this count
        $this.Pending = $false; $h.Clear(); $h.Add([pscustomobject]@{ At = $At; N = [int]$People })
        [ordered]@{ from = [int]$peak; to = [int]$People }
    }
    $w
}

function Invoke-ZoomAction([string]$Which) {
    # only the toolbar of the meeting that is on: never the leftover one of a meeting that has ended
    $meeting = Find-Meeting
    $bar = if ($meeting) { $meeting.Bar }
    $result = if (-not $meeting) { 'not in a meeting' } else {
        switch ($Which) {
            'mute' { if ([PhoneBoxZoom]::Press($bar, $Pattern.Mic)) { 'pressed' } else { 'no microphone button' } }
            'video' { if ([PhoneBoxZoom]::Press($bar, $Pattern.Video)) { 'pressed' } else { 'no video button' } }
            'leave' { [PhoneBoxZoom]::Leave($bar, $Pattern.End, $Pattern.LeaveButton, $Pattern.AssignButton) }
        }
    }
    # Zoom renames the button a moment after the press; tell the phone right away instead of at the next poll
    Start-Sleep -Milliseconds 350
    $state = Get-ZoomState
    if ($Which -eq 'leave' -and $meeting) {
        for ($i = 0; $i -lt 10 -and $state.inMeeting; $i++) { Start-Sleep -Milliseconds 300; $state = Get-ZoomState }
        if ($state.inMeeting) { $result = "still in the meeting ($result)" }
    }
    $state.lastAction = "$Which`: $result"
    try { Send-State $state } catch { }
    $state | ConvertTo-Json -Compress
}

Import-Helper
switch ($Action) {
    'state' { Get-ZoomState | ConvertTo-Json -Compress }
    'watch' {
        $mutex = New-Object Threading.Mutex($false, 'Local\PhoneBoxZoomBridge')
        if (-not $mutex.WaitOne(0)) { Write-Host 'The Zoom bridge is already running.'; exit 0 }
        Write-Host "Zoom bridge: pushing to $Agent/api/push/$Key every $Interval s (Ctrl+C to stop)"
        $last = ''; $lastSent = [datetime]::MinValue; $lastPeople = $null
        $drops = New-DropWatch; $drop = $null; $dropUntil = [datetime]::MinValue
        $alertsLeft = 0; $nextAlert = [datetime]::MinValue; $alertText = ''
        while ($true) {
            try {
                $state = Get-ZoomState
                $now = Get-Date
                $people = if ($state.inMeeting) { $state.participants } else { $null }
                $found = $drops.Step($people, $now)
                if ($found -and -not $NoDropAlert) {
                    # the widget shows it for a minute; "id" tells it apart from the previous one
                    $drop = $found; $drop.id = [int64]($now.ToUniversalTime() - [datetime]'1970-01-01').TotalMilliseconds
                    $dropUntil = $now.AddSeconds(60)
                    Write-Host "$(Get-Date -Format T) participants dropped from $($found.from) to $($found.to)"
                    $alertText = "People are leaving: $($found.from) -> $($found.to) in the meeting"
                    $alertsLeft = $DropRepeat; $nextAlert = $now
                }
                if ($null -eq $people -or $now -ge $dropUntil) { $drop = $null; $alertsLeft = 0 }
                # level "error": the phone's longer vibration. Sent again a few times, so it is hard to miss.
                if ($alertsLeft -gt 0 -and $now -ge $nextAlert) {
                    $note = @{ title = 'Zoom'; text = $alertText; level = 'error'; vibrate = $true; sound = $true; wake = $true; seconds = 10 }
                    if ($DropPage -and $alertsLeft -eq $DropRepeat) { $note.page = $DropPage }
                    try { Send-Agent '/api/notify' $note } catch { }
                    $alertsLeft--; $nextAlert = $now.AddSeconds(3)
                }
                if ($drop) { $state.drop = $drop }
                $json = $state | ConvertTo-Json -Compress
                if ($json -ne $last -or ((Get-Date) - $lastSent).TotalSeconds -ge 10) {
                    Send-State $state
                    $last = $json; $lastSent = Get-Date
                }
                if (-not $NoJoinNotification -and $null -ne $people -and $null -ne $lastPeople -and $people -gt $lastPeople) {
                    try { Send-Agent '/api/notify' @{ title = 'Zoom'; text = "Someone joined: $people in the meeting"; level = 'info'; vibrate = $true; seconds = 4 } } catch { }
                }
                $lastPeople = $people
            } catch {
                # the agent restarting or Zoom changing windows: try again on the next round
                Write-Host "$(Get-Date -Format T) $($_.Exception.Message)"
                $last = ''
            }
            Start-Sleep -Milliseconds ([int]($Interval * 1000))
        }
    }
    default { Invoke-ZoomAction $Action }
}
