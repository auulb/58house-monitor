# ============================================================================
# dsh-computer-use — Windows desktop control backend (PowerShell)
#
# Subcommands (invoked by the Node plugin as `powershell -File this.ps1 <op>`):
#   info        — list displays, cursor position, foreground window
#   screenshot  — capture the full virtual screen or a region to a PNG file
#   move        — move the cursor to (x, y), optionally over `durationMs`
#   click       — click at (x, y) with a button (left/right/middle) and count
#   drag        — press at (x1, y1), move to (x2, y2), release
#   scroll      — wheel-scroll at (x, y) by `clicks` (negative = down)
#   type        — type Unicode text via SendInput KEYEVENTF_UNICODE
#   key         — press a key combo, e.g. "ctrl+shift+esc" or ["ctrl+c", "enter"]
#   activate    — bring a window whose title contains `title` to the foreground
#
# JSON protocol: every subcommand writes ONE JSON object to stdout:
#   { ok: true, ...data } | { ok: false, error: "..." }
# All coordinates are PHYSICAL pixels of the virtual screen (DPI aware).
# ============================================================================

param(
    [Parameter(Mandatory = $true)][string]$Op,
    [Parameter(Mandatory = $false)][string]$Json = ''
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
try { [Console]::InputEncoding = [System.Text.Encoding]::UTF8 } catch {}

# JSON payload arrives on stdin (one line) or as the $Json argument; stdin wins
# so the Node side never fights shell quoting.
if ([string]::IsNullOrWhiteSpace($Json)) {
    $Json = [Console]::In.ReadToEnd()
}
if ([string]::IsNullOrWhiteSpace($Json)) { $Json = '{}' }

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Text;

public static class NativeInput {
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] public static extern bool GetCursorPos(out POINT lpPoint);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
    [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);
    [DllImport("user32.dll")] public static extern uint SendInput(uint nInputs, INPUT[] pInputs, int cbSize);

    [StructLayout(LayoutKind.Sequential)] public struct POINT { public int x; public int y; }
    [StructLayout(LayoutKind.Sequential)] public struct MOUSEINPUT { public int dx; public int dy; public uint mouseData; public uint dwFlags; public uint time; public IntPtr dwExtraInfo; }
    [StructLayout(LayoutKind.Sequential)] public struct KEYBDINPUT { public ushort wVk; public ushort wScan; public uint dwFlags; public uint time; public IntPtr dwExtraInfo; }
    [StructLayout(LayoutKind.Explicit)] public struct INPUTUNION { [FieldOffset(0)] public MOUSEINPUT mi; [FieldOffset(0)] public KEYBDINPUT ki; }
    [StructLayout(LayoutKind.Sequential)] public struct INPUT { public uint type; public INPUTUNION U; }

    public static INPUT MouseEvent(uint flags, int dx, int dy, uint data) {
        INPUT i = new INPUT();
        i.type = 0; // INPUT_MOUSE
        i.U.mi.dx = dx; i.U.mi.dy = dy; i.U.mi.mouseData = data; i.U.mi.dwFlags = flags;
        return i;
    }
    public static INPUT KeyEvent(ushort vk, ushort scan, uint flags) {
        INPUT i = new INPUT();
        i.type = 1; // INPUT_KEYBOARD
        i.U.ki.wVk = vk; i.U.ki.wScan = scan; i.U.ki.dwFlags = flags;
        return i;
    }
    public static void Fire(params INPUT[] inputs) {
        if (inputs.Length == 0) return;
        SendInput((uint)inputs.Length, inputs, Marshal.SizeOf(typeof(INPUT)));
    }
    public static void ActivateWindow(IntPtr hwnd) {
        ShowWindow(hwnd, 9); // SW_RESTORE
        uint dummy;
        uint fgThread = GetWindowThreadProcessId(GetForegroundWindow(), out dummy);
        uint targetThread = GetWindowThreadProcessId(hwnd, out dummy);
        uint selfThread = GetCurrentThreadId();
        bool attached = false;
        if (fgThread != 0 && targetThread != 0 && fgThread != targetThread) {
            attached = AttachThreadInput(selfThread, targetThread, true);
        }
        BringWindowToTop(hwnd);
        SetForegroundWindow(hwnd);
        if (attached) AttachThreadInput(selfThread, targetThread, false);
    }
    public static string CursorPos() {
        POINT p;
        if (!GetCursorPos(out p)) return "0,0";
        return p.x + "," + p.y;
    }
    public static int CursorX() { POINT p; if (!GetCursorPos(out p)) return 0; return p.x; }
    public static int CursorY() { POINT p; if (!GetCursorPos(out p)) return 0; return p.y; }
    public static void MoveTo(int x, int y) { SetCursorPos(x, y); }
    public static void ClickAt(int x, int y, string button, int clicks) {
        // int.MinValue 才是「没传坐标」的哨兵：负坐标是合法的多屏坐标，
        // 旧版用 x >= 0 判断会把左边/上面那块屏上的点击静默吞掉。
        if (x != int.MinValue && y != int.MinValue) SetCursorPos(x, y);
        uint down, up;
        switch ((button ?? "left").ToLowerInvariant()) {
            case "right": down = 0x08; up = 0x10; break;
            case "middle": down = 0x20; up = 0x40; break;
            default: down = 0x02; up = 0x04; break;
        }
        for (int c = 0; c < clicks; c++) {
            Fire(MouseEvent(down, 0, 0, 0), MouseEvent(up, 0, 0, 0));
            if (c < clicks - 1) System.Threading.Thread.Sleep(120);
        }
    }
    public static void Drag(int x1, int y1, int x2, int y2, int durationMs) {
        SetCursorPos(x1, y1);
        System.Threading.Thread.Sleep(50);
        Fire(MouseEvent(0x02, 0, 0, 0)); // LEFTDOWN
        int steps = Math.Max(1, durationMs / 16);
        for (int s = 1; s <= steps; s++) {
            int nx = x1 + (x2 - x1) * s / steps;
            int ny = y1 + (y2 - y1) * s / steps;
            SetCursorPos(nx, ny);
            System.Threading.Thread.Sleep(16);
        }
        System.Threading.Thread.Sleep(50);
        Fire(MouseEvent(0x04, 0, 0, 0)); // LEFTUP
    }
    public static void ScrollAt(int x, int y, int clicks, bool horizontal) {
        // 同 ClickAt：负坐标合法，只有 int.MinValue 表示「在当前位置滚」。
        if (x != int.MinValue && y != int.MinValue) SetCursorPos(x, y);
        uint data = (uint)(clicks * 120);
        Fire(MouseEvent(horizontal ? 0x1000u : 0x0800u, 0, 0, data));
    }
    public static void TypeText(string text) {
        var list = new System.Collections.Generic.List<INPUT>();
        for (int i = 0; i < text.Length; i++) {
            char ch = text[i];
            if (ch == '\n' || ch == '\r') {
                // \r\n 算一个换行：旧版对 \r 和 \n 各发一次 Enter，粘贴带 CRLF 的段落会多出空行。
                if (ch == '\r' && i + 1 < text.Length && text[i + 1] == '\n') i++;
                list.Add(KeyEvent(0x0D, 0, 0));          // Enter down
                list.Add(KeyEvent(0x0D, 0, 2));          // Enter up
            } else {
                list.Add(KeyEvent(0, (ushort)ch, 4));    // KEYEVENTF_UNICODE down
                list.Add(KeyEvent(0, (ushort)ch, 6));    // KEYEVENTF_UNICODE | KEYEVENTF_KEYUP
            }
        }
        Fire(list.ToArray());
    }
    public static void KeyCombo(string combo) {
        string[] parts = combo.Split('+');
        var mods = new System.Collections.Generic.List<ushort>();
        ushort main = 0;
        foreach (string raw in parts) {
            string p = raw.Trim().ToLowerInvariant();
            if (p.Length == 0) continue;
            ushort? vk = KeyVk(p);
            if (vk == null) throw new ArgumentException("unknown key '" + raw + "' in combo '" + combo + "'");
            if (IsModifier(p)) mods.Add(vk.Value); else main = vk.Value;
        }
        if (main == 0) throw new ArgumentException("combo '" + combo + "' has no non-modifier key");
        var seq = new System.Collections.Generic.List<INPUT>();
        foreach (ushort m in mods) seq.Add(KeyEvent(m, 0, 0));
        seq.Add(KeyEvent(main, 0, 0));
        seq.Add(KeyEvent(main, 0, 2));
        for (int i = mods.Count - 1; i >= 0; i--) seq.Add(KeyEvent(mods[i], 0, 2));
        Fire(seq.ToArray());
    }
    private static bool IsModifier(string p) {
        return p == "ctrl" || p == "control" || p == "shift" || p == "alt" || p == "win" || p == "lwin" || p == "rwin";
    }
    public static ushort? KeyVk(string name) {
        switch (name) {
            case "enter": case "return": return 0x0D;
            case "tab": return 0x09;
            case "esc": case "escape": return 0x1B;
            case "space": return 0x20;
            case "backspace": return 0x08;
            case "delete": case "del": return 0x2E;
            case "insert": return 0x2D;
            case "home": return 0x24;
            case "end": return 0x23;
            case "pageup": return 0x21;
            case "pagedown": return 0x22;
            case "up": return 0x26;
            case "down": return 0x28;
            case "left": return 0x25;
            case "right": return 0x27;
            case "capslock": return 0x14;
            case "numlock": return 0x90;
            case "scrolllock": return 0x91;
            case "printscreen": return 0x2C;
            case "win": case "lwin": return 0x5B;
            case "rwin": return 0x5C;
            case "menu": case "apps": return 0x5D;
            case "ctrl": case "control": return 0x11;
            case "shift": return 0x10;
            case "alt": return 0x12;
        }
        if (name.StartsWith("f") && name.Length <= 3) {
            int n;
            if (int.TryParse(name.Substring(1), out n) && n >= 1 && n <= 24) return (ushort)(0x6F + n);
        }
        if (name.Length == 1) {
            char c = name[0];
            if (c >= 'a' && c <= 'z') return (ushort)(c - 'a' + 0x41);
            if (c >= 'A' && c <= 'Z') return (ushort)(c - 'A' + 0x41);
            if (c >= '0' && c <= '9') return (ushort)(c - '0' + 0x30);
        }
        return null;
    }
}
"@

[void][NativeInput]::SetProcessDPIAware()

function Write-Result {
    param([object]$Data)
    [Console]::WriteLine(($Data | ConvertTo-Json -Compress -Depth 10))
}

function Fail {
    param([string]$Message)
    Write-Result @{ ok = $false; error = $Message }
    exit 1
}

function Get-VirtualScreen {
    $vs = [System.Windows.Forms.SystemInformation]::VirtualScreen
    return @{ x = $vs.X; y = $vs.Y; width = $vs.Width; height = $vs.Height }
}

function Invoke-Screenshot {
    param(
        [string]$OutPath,
        [int]$RegionX = -1,
        [int]$RegionY = -1,
        [int]$RegionWidth = -1,
        [int]$RegionHeight = -1
    )
    $vs = [System.Windows.Forms.SystemInformation]::VirtualScreen
    if ($RegionWidth -lt 0) {
        $x = $vs.X; $y = $vs.Y; $w = $vs.Width; $h = $vs.Height
    } else {
        $x = $RegionX; $y = $RegionY; $w = $RegionWidth; $h = $RegionHeight
    }
    $bmp = New-Object System.Drawing.Bitmap($w, $h)
    $gfx = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $gfx.CopyFromScreen($x, $y, 0, 0, (New-Object System.Drawing.Size($w, $h)))
    } finally {
        $gfx.Dispose()
    }
    $dir = Split-Path -Parent $OutPath
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    $bmp.Save($OutPath, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
    return @{ x = $x; y = $y; width = $w; height = $h }
}

try {
    $argsObj = $Json | ConvertFrom-Json

    switch ($Op) {
        'info' {
            $vs = Get-VirtualScreen
            $displays = @()
            $i = 0
            foreach ($s in [System.Windows.Forms.Screen]::AllScreens) {
                $displays += @{
                    index = $i
                    device = $s.DeviceName
                    primary = $s.Primary
                    bounds = @{ x = $s.Bounds.X; y = $s.Bounds.Y; width = $s.Bounds.Width; height = $s.Bounds.Height }
                    workingArea = @{ x = $s.WorkingArea.X; y = $s.WorkingArea.Y; width = $s.WorkingArea.Width; height = $s.WorkingArea.Height }
                }
                $i++
            }
            $cursorParts = ([NativeInput]::CursorPos()).Split(',')
            $cursor = @{ x = [int]$cursorParts[0]; y = [int]$cursorParts[1] }
            $fg = [NativeInput]::GetForegroundWindow()
            $fgTitle = ''
            if ($fg -ne [IntPtr]::Zero) {
                $sb = New-Object System.Text.StringBuilder 512
                [void][NativeInput]::GetWindowText($fg, $sb, 512)
                $fgTitle = $sb.ToString()
            }
            Write-Result @{
                ok = $true
                virtualScreen = $vs
                displays = $displays
                cursor = $cursor
                foregroundWindow = @{ handle = $fg.ToInt64(); title = $fgTitle }
            }
        }
        'screenshot' {
            $path = [string]$argsObj.path
            if ([string]::IsNullOrWhiteSpace($path)) { throw "screenshot requires a path" }
            $rx = -1; $ry = -1; $rw = -1; $rh = -1
            if ($argsObj.region) {
                $rx = [int]$argsObj.region.x; $ry = [int]$argsObj.region.y
                $rw = [int]$argsObj.region.width; $rh = [int]$argsObj.region.height
                if ($rw -le 0 -or $rh -le 0) { throw "region width/height must be positive" }
            }
            $shot = Invoke-Screenshot -OutPath $path -RegionX $rx -RegionY $ry -RegionWidth $rw -RegionHeight $rh
            $shot.ok = $true
            $shot.path = $path
            Write-Result $shot
        }
        'move' {
            $x = [int]$argsObj.x; $y = [int]$argsObj.y
            $durationMs = 0
            if ($null -ne $argsObj.durationMs) { $durationMs = [int]$argsObj.durationMs }
            if ($durationMs -gt 0) {
                # 起点直接问 C# 要整数：GetCursorPos 的 [ref] 参数在 PS 里接不了
                # System.Drawing.Point，旧写法会抛 Cannot convert ... NativeInput+POINT。
                $startX = [NativeInput]::CursorX()
                $startY = [NativeInput]::CursorY()
                $steps = [Math]::Max(1, [int]($durationMs / 16))
                for ($s = 1; $s -le $steps; $s++) {
                    $nx = $startX + [int](($x - $startX) * $s / $steps)
                    $ny = $startY + [int](($y - $startY) * $s / $steps)
                    [void][NativeInput]::SetCursorPos($nx, $ny)
                    Start-Sleep -Milliseconds 16
                }
            } else {
                [void][NativeInput]::SetCursorPos($x, $y)
            }
            Write-Result @{ ok = $true; x = $x; y = $y }
        }
        'click' {
            $x = [int]::MinValue; $y = [int]::MinValue
            if ($null -ne $argsObj.x) { $x = [int]$argsObj.x }
            if ($null -ne $argsObj.y) { $y = [int]$argsObj.y }
            $button = 'left'
            if ($null -ne $argsObj.button) { $button = [string]$argsObj.button }
            $clicks = 1
            if ($null -ne $argsObj.clicks) { $clicks = [int]$argsObj.clicks }
            [NativeInput]::ClickAt($x, $y, $button, $clicks)
            $cursorParts = ([NativeInput]::CursorPos()).Split(',')
            Write-Result @{ ok = $true; x = [int]$cursorParts[0]; y = [int]$cursorParts[1]; button = $button; clicks = $clicks }
        }
        'drag' {
            $x1 = [int]$argsObj.x1; $y1 = [int]$argsObj.y1
            $x2 = [int]$argsObj.x2; $y2 = [int]$argsObj.y2
            $durationMs = 300
            if ($null -ne $argsObj.durationMs) { $durationMs = [int]$argsObj.durationMs }
            [NativeInput]::Drag($x1, $y1, $x2, $y2, $durationMs)
            Write-Result @{ ok = $true; from = @{ x = $x1; y = $y1 }; to = @{ x = $x2; y = $y2 } }
        }
        'scroll' {
            $x = [int]::MinValue; $y = [int]::MinValue
            if ($null -ne $argsObj.x) { $x = [int]$argsObj.x }
            if ($null -ne $argsObj.y) { $y = [int]$argsObj.y }
            $clicks = 1
            if ($null -ne $argsObj.clicks) { $clicks = [int]$argsObj.clicks }
            $horizontal = $false
            if ($null -ne $argsObj.horizontal) { $horizontal = [bool]$argsObj.horizontal }
            [NativeInput]::ScrollAt($x, $y, $clicks, $horizontal)
            Write-Result @{ ok = $true; clicks = $clicks; horizontal = $horizontal }
        }
        'type' {
            $text = [string]$argsObj.text
            if ($text.Length -eq 0) { throw "type requires non-empty text" }
            [NativeInput]::TypeText($text)
            $delayMs = 0
            if ($null -ne $argsObj.delayMs) { $delayMs = [int]$argsObj.delayMs }
            if ($delayMs -gt 0) { Start-Sleep -Milliseconds $delayMs }
            Write-Result @{ ok = $true; chars = $text.Length }
        }
        'key' {
            $keys = $argsObj.keys
            $combos = @()
            if ($keys -is [array]) { $combos = @($keys) } else { $combos = @($keys.ToString()) }
            foreach ($combo in $combos) {
                [NativeInput]::KeyCombo($combo)
                Start-Sleep -Milliseconds 80
            }
            Write-Result @{ ok = $true; combos = @($combos) }
        }
        'activate' {
            $title = [string]$argsObj.title
            if ([string]::IsNullOrWhiteSpace($title)) { throw "activate requires a title" }
            $proc = Get-Process | Where-Object { $_.MainWindowHandle -ne 0 -and $_.MainWindowTitle -like "*$title*" } | Select-Object -First 1
            if (-not $proc) { throw "no window found with title containing '$title'" }
            $hwnd = $proc.MainWindowHandle
            [NativeInput]::ActivateWindow($hwnd)
            Start-Sleep -Milliseconds 150
            Write-Result @{ ok = $true; title = $proc.MainWindowTitle }
        }
        default { throw "unknown op '$Op'" }
    }
} catch {
    Fail $_.Exception.Message
}
