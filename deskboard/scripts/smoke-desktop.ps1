# 실제 Windows 바탕화면에서 위젯의 창 순서와 배치 동작을 확인한다.
#   1) 평소에는 다른 창 아래에 깔려 있고, 클릭해도 앞으로 나오지 않는다
#   2) Win+D(바탕화면 보기) 상태에서는 바탕화면 위에 보인다
#   3) 바탕화면 보기를 끝내면 다시 다른 창 아래로 내려간다
#   4) 바탕화면 보기 중에 타일을 눌러 연 프로그램을 가리지 않는다
#   5) 잠금을 풀면 끌어서 옮기고 크기를 바꿀 수 있고, 잠그면 고정되며, 다시 실행해도 그 자리에 뜬다
#   7) 단축키로 불러오면 다른 창 위로 올라오고, 다른 창을 쓰면 물러난다
#   8) 다른 프로그램에서 끌어온 파일이 바로가기가 되고, 프로그램 타일에 실제 아이콘이 그려진다
#   9) 타일을 끌어 순서를 바꿀 수 있다
#  11) 불러온 뒤 바로 타자를 치면 바로가기를 찾고, Enter 로 연다
#  12) 그날 처음 바꿀 때 보드의 백업이 남는다
#  10) 불러온 위젯은 겹쳐 있는 탐색기 창에서 파일을 집어 오는 동안 위에 남아 있고, 놓으면 바로가기가 된다
#  15) 기본 위치를 지정해 두면, 초기화가 그 자리와 크기로 돌려놓는다
#  14) 타일을 Ctrl+클릭하면 열지 않고, 그것이 들어 있는 폴더 경로를 클립보드에 넣는다
#  13) 화면 밖으로 밀려난 위젯을 트레이 메뉴의 "위치·크기 초기화"로 화면 안에 되찾는다
#   6) 바탕화면 보기 중에 탐색기가 죽었다 살아나도 위젯은 남아 있고, 새 바탕화면에서도 똑같이 동작한다
# 사용: pwsh scripts/smoke-desktop.ps1 -Exe <deskboard.exe 경로> [-Screenshot <png 경로>]
# 마우스를 직접 움직이고 다른 창을 최소화하므로 CI 같은 빈 환경에서만 돌린다.
param(
    [Parameter(Mandatory)][string]$Exe,
    [string]$Screenshot = ""
)
$ErrorActionPreference = "Stop"

Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Threading;
using System.Runtime.InteropServices;
public static class Win {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
    [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X, Y; }
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr FindWindowW(string cls, string title);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern IntPtr WindowFromPoint(POINT p);
    [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr h, uint flags);
    [DllImport("user32.dll")] public static extern IntPtr GetTopWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern IntPtr GetWindow(IntPtr h, uint cmd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassNameW(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", EntryPoint = "GetWindowLongPtrW")] public static extern IntPtr GetWindowLongPtr(IntPtr h, int index);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] public static extern IntPtr GetShellWindow();
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] public static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extra);
    [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
    [DllImport("user32.dll")] public static extern bool ShowWindowAsync(IntPtr h, int cmd);
    [DllImport("user32.dll")] public static extern bool PostMessageW(IntPtr h, uint msg, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr h, int x, int y, int w, int height, bool repaint);
    [DllImport("user32.dll")] public static extern bool GetWindowBand(IntPtr h, out uint band);
    [DllImport("user32.dll")] public static extern int GetSystemMetrics(int index);
    // PowerShell 은 $null 을 빈 문자열로 넘기므로, 클래스 이름 없이 제목으로만 찾는 일은 여기서 한다.
    public static IntPtr Find(string title) { return FindWindowW(null, title); }
    public static string Class(IntPtr h) { var s = new StringBuilder(256); GetClassNameW(h, s, 256); return s.ToString(); }
    public static string Title(IntPtr h) { var s = new StringBuilder(256); GetWindowTextW(h, s, 256); return s.ToString(); }
    public static long Style(IntPtr h) { return GetWindowLongPtr(h, -16).ToInt64(); }
    public static bool TopMost(IntPtr h) { return (GetWindowLongPtr(h, -20).ToInt64() & 0x8) != 0; }
    public static uint Pid(IntPtr h) { uint pid; GetWindowThreadProcessId(h, out pid); return pid; }
    public static int Band(IntPtr h) { uint band; try { return GetWindowBand(h, out band) ? (int)band : -1; } catch { return -2; } }
    public static IntPtr RootAt(int x, int y) { return GetAncestor(WindowFromPoint(new POINT { X = x, Y = y }), 2); }
    public static void Click(int x, int y) {
        SetCursorPos(x, y); Thread.Sleep(150);
        mouse_event(2, 0, 0, 0, UIntPtr.Zero); Thread.Sleep(60);
        mouse_event(4, 0, 0, 0, UIntPtr.Zero);
    }
    // Ctrl 을 누른 채 클릭한다.
    public static void CtrlClick(int x, int y) {
        SetCursorPos(x, y); Thread.Sleep(150);
        keybd_event(0x11, 0, 0, UIntPtr.Zero); Thread.Sleep(60);
        mouse_event(2, 0, 0, 0, UIntPtr.Zero); Thread.Sleep(60);
        mouse_event(4, 0, 0, 0, UIntPtr.Zero); Thread.Sleep(60);
        keybd_event(0x11, 0, 2, UIntPtr.Zero);
    }
    // Ctrl+Alt+D (위젯 불러오기 기본 단축키)
    public static void SummonHotkey() {
        keybd_event(0x11, 0, 0, UIntPtr.Zero); keybd_event(0x12, 0, 0, UIntPtr.Zero);
        keybd_event(0x44, 0, 0, UIntPtr.Zero); Thread.Sleep(60); keybd_event(0x44, 0, 2, UIntPtr.Zero);
        keybd_event(0x12, 0, 2, UIntPtr.Zero); keybd_event(0x11, 0, 2, UIntPtr.Zero);
    }
    // 영문 대문자와 숫자로 된 글을 치고 Enter 를 누른다.
    public static void TypeAndEnter(string text) {
        foreach (char c in text) {
            keybd_event((byte)c, 0, 0, UIntPtr.Zero); Thread.Sleep(40); keybd_event((byte)c, 0, 2, UIntPtr.Zero); Thread.Sleep(60);
        }
        Thread.Sleep(400);
        keybd_event(0x0D, 0, 0, UIntPtr.Zero); Thread.Sleep(40); keybd_event(0x0D, 0, 2, UIntPtr.Zero);
    }
    // 사람이 끄는 것처럼 누른 채로 조금씩 움직였다가 뗀다.
    public static void Drag(int x, int y, int dx, int dy) {
        SetCursorPos(x, y); Thread.Sleep(200);
        mouse_event(2, 0, 0, 0, UIntPtr.Zero); Thread.Sleep(400);
        for (int i = 1; i <= 20; i++) {
            SetCursorPos(x + dx * i / 20, y + dy * i / 20);
            mouse_event(1, 0, 0, 0, UIntPtr.Zero);
            Thread.Sleep(30);
        }
        Thread.Sleep(300);
        mouse_event(4, 0, 0, 0, UIntPtr.Zero); Thread.Sleep(500);
    }
}
'@

[Win]::SetProcessDPIAware() | Out-Null
$script:failures = 0
$script:started = @()

function Check([string]$name, [bool]$ok, [string]$detail = "") {
    if ($ok) { Write-Host "PASS  $name $detail" }
    else { Write-Host "FAIL  $name $detail"; $script:failures++ }
}

function RectOf([IntPtr]$h) {
    $rect = New-Object Win+RECT
    [Win]::GetWindowRect($h, [ref]$rect) | Out-Null
    return $rect
}

function RectText($rect) { "$($rect.R - $rect.L)x$($rect.B - $rect.T)@$($rect.L),$($rect.T)" }

# 두 사각형이 (오차 $slack 픽셀 안에서) 같은가
function SameRect($a, $b, [int]$slack = 0) {
    [Math]::Abs($a.L - $b.L) -le $slack -and [Math]::Abs($a.T - $b.T) -le $slack -and
    [Math]::Abs($a.R - $b.R) -le $slack -and [Math]::Abs($a.B - $b.B) -le $slack
}

function Describe([IntPtr]$h) {
    if ($h -eq [IntPtr]::Zero) { return "(none)" }
    "0x{0:X} [{1}] '{2}'" -f $h.ToInt64(), [Win]::Class($h), [Win]::Title($h)
}

# 조건이 참이 될 때까지 기다린다. 끝내 안 되면 false.
function WaitFor([scriptblock]$condition, [double]$seconds = 10) {
    $deadline = (Get-Date).AddSeconds($seconds)
    while ((Get-Date) -lt $deadline) {
        if (& $condition) { return $true }
        Start-Sleep -Milliseconds 100
    }
    return [bool](& $condition)
}

# 맨 위부터 창을 차례로 넘겨준다.
function TopLevelWindows() {
    $h = [Win]::GetTopWindow([IntPtr]::Zero)
    for ($i = 0; $h -ne [IntPtr]::Zero -and $i -lt 5000; $i++) {
        $h
        $h = [Win]::GetWindow($h, 2)
    }
}

# 위에서 아래로 창 순서를 적는다. 판단에 필요한 창만 남긴다.
# $everythingAbove 를 주면 그 창까지는 보이지 않는 창도 빠짐없이 적는다.
function DumpOrder([string]$label, [IntPtr]$everythingAbove = [IntPtr]::Zero) {
    Write-Host "--- window order: $label (foreground: $(Describe ([Win]::GetForegroundWindow())))"
    $shellPid = [Win]::Pid([Win]::GetShellWindow())
    $index = 0
    $all = $everythingAbove -ne [IntPtr]::Zero
    foreach ($h in TopLevelWindows) {
        $class = [Win]::Class($h)
        $title = [Win]::Title($h)
        $visible = [Win]::IsWindowVisible($h)
        if ($all -or $visible -or $class -in "WorkerW", "Progman" -or $title -like "DeskBoard*") {
            $r = RectOf $h
            $flags = @()
            if ($visible) { $flags += "visible" }
            if ([Win]::TopMost($h)) { $flags += "topmost" }
            if ([Win]::IsIconic($h)) { $flags += "minimized" }
            if ([Win]::Pid($h) -eq $shellPid) { $flags += "shell" }
            Write-Host ("  #{0,-4} 0x{1:X8} band={2} {3,-28} {4,-22} {5} {6}" -f $index, $h.ToInt64(), [Win]::Band($h), $class, "'$title'", (RectText $r), ($flags -join ","))
        }
        if ($h -eq $everythingAbove) { $all = $false }
        $index++
    }
}

# 창 순서에서 $a 가 $b 보다 위에 있는가
function IsAbove([IntPtr]$a, [IntPtr]$b) {
    foreach ($h in TopLevelWindows) {
        if ($h -eq $a) { return $true }
        if ($h -eq $b) { return $false }
    }
    return $false
}

# 최소화할 수 있는 평범한 창을 하나 띄운다.
# $dragFile 을 주면, 창을 누른 채 끌 때 그 파일을 끌어 옮기는 것처럼 동작한다 (탐색기에서 파일을 끄는 것과 같다).
function OpenWindow([string]$title, [int]$x, [int]$y, [int]$w, [int]$h, [string]$dragFile = "") {
    $code = @'
Add-Type -AssemblyName System.Windows.Forms
$f = New-Object Windows.Forms.Form
$f.Text = '{TITLE}'
$f.StartPosition = 'Manual'
$f.SetBounds({X}, {Y}, {W}, {H})
if ('{DRAG}') {
    $f.add_MouseDown({
        $files = New-Object System.Collections.Specialized.StringCollection
        $files.Add('{DRAG}') | Out-Null
        $data = New-Object Windows.Forms.DataObject
        $data.SetFileDropList($files)
        $f.DoDragDrop($data, [Windows.Forms.DragDropEffects]::Copy) | Out-Null
    })
}
[Windows.Forms.Application]::Run($f)
'@
    $code = $code.Replace('{TITLE}', $title).Replace('{DRAG}', $dragFile).Replace('{X}', "$x").Replace('{Y}', "$y").Replace('{W}', "$w").Replace('{H}', "$h")
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($code))
    $process = Start-Process powershell.exe -PassThru -ArgumentList "-NoProfile", "-WindowStyle", "Hidden", "-EncodedCommand", $encoded
    $script:started += $process
    $found = WaitFor { $c = [Win]::Find($title); $c -ne [IntPtr]::Zero -and [Win]::IsWindowVisible($c) } 30
    if (-not $found) { throw "test window '$title' did not appear" }
    return [Win]::Find($title)
}

# 화면을 차지하고 있는 다른 창들(실행기 콘솔 등)을 치워 위젯을 가리지 않게 한다.
function MinimizeOtherWindows() {
    $shellPid = [Win]::Pid([Win]::GetShellWindow())
    foreach ($h in @(TopLevelWindows)) {
        $captioned = ([Win]::Style($h) -band 0xC00000) -eq 0xC00000
        $box = RectOf $h
        $sized = ($box.R - $box.L) -gt 0 -and ($box.B - $box.T) -gt 0
        $ours = [Win]::Title($h) -like "DeskBoard*"
        if ([Win]::IsWindowVisible($h) -and $captioned -and $sized -and -not $ours -and -not [Win]::IsIconic($h) -and [Win]::Pid($h) -ne $shellPid) {
            Write-Host "minimizing $(Describe $h)"
            [Win]::ShowWindowAsync($h, 6) | Out-Null
        }
    }
    Start-Sleep -Seconds 1
}

# 탐색기 창 안에서 이름이 $prefix 로 시작하는 항목의 화면 좌표(항목 왼쪽에서 30픽셀 들어간 가운데 높이)를 찾는다.
# UI 자동화는 Windows PowerShell 에 들어 있어 그쪽에서 돌린다. 못 찾으면 $null.
function FindExplorerItem([IntPtr]$window, [string]$prefix) {
    $code = @'
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
$root = [Windows.Automation.AutomationElement]::FromHandle([IntPtr]{HWND})
$isItem = New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ControlTypeProperty, [Windows.Automation.ControlType]::ListItem)
foreach ($item in $root.FindAll([Windows.Automation.TreeScope]::Descendants, $isItem)) {
    if ($item.Current.Name -like '{PREFIX}*') {
        $box = $item.Current.BoundingRectangle
        Write-Output ("{0},{1}" -f [int]($box.X + 30), [int]($box.Y + $box.Height / 2))
        break
    }
}
'@
    $code = $code.Replace('{HWND}', "$($window.ToInt64())").Replace('{PREFIX}', $prefix)
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($code))
    $found = & powershell.exe -NoProfile -EncodedCommand $encoded 2>$null | Where-Object { $_ -match '^-?\d+,-?\d+$' } | Select-Object -First 1
    if (-not $found) { return $null }
    $parts = "$found".Split(',')
    return @{ X = [int]$parts[0]; Y = [int]$parts[1] }
}

function ExplorerWindow([string]$titlePrefix) {
    TopLevelWindows | Where-Object { [Win]::Class($_) -eq "CabinetWClass" -and [Win]::Title($_) -like "$titlePrefix*" } | Select-Object -First 1
}

function ConsoleWindows() {
    @(TopLevelWindows | Where-Object { [Win]::Title($_) -like "*cmd.exe*" })
}

function StopStarted($except) {
    foreach ($process in $script:started) {
        if ($process -and $process.Id -ne $except -and -not $process.HasExited) {
            Stop-Process -Id $process.Id -Force -ErrorAction SilentlyContinue
        }
    }
}

function StartWidget() {
    $process = Start-Process -FilePath $Exe -PassThru
    $script:started += $process
    $appeared = WaitFor { $w = [Win]::Find("DeskBoard"); $w -ne [IntPtr]::Zero -and [Win]::IsWindowVisible($w) } 60
    if ($appeared) { Start-Sleep -Seconds 4 }   # 화면이 그려질 시간
    return $process
}

$logFile = Join-Path $env:TEMP "deskboard-desktop.log"
try {
    Write-Host "OS: $((Get-CimInstance Win32_OperatingSystem).Caption) $([Environment]::OSVersion.Version)"
    $shell = [Win]::GetShellWindow()
    Write-Host "Shell window: $(Describe $shell)"
    if ($shell -eq [IntPtr]::Zero) { throw "no desktop shell in this session, so the desktop behaviour cannot be tested" }

    # 쓰고 있는 보드를 덮어쓰지 않는다.
    $dataDir = Join-Path $env:APPDATA "com.koko8787.deskboard"
    $boardFile = Join-Path $dataDir "board.json"
    $windowFile = Join-Path $dataDir "window.json"
    if (Test-Path $boardFile) { throw "$boardFile already exists; this test only runs on a machine without DeskBoard data" }
    New-Item -ItemType Directory -Force $dataDir | Out-Null
    $cmdPath = Join-Path $env:SystemRoot "System32\cmd.exe"
    $seed = @{
        version = 1
        categories = @(@{ id = "c1"; name = "Test"; tiles = @(@{ id = "t1"; name = "cmd"; target = $cmdPath; kind = "program" }) })
        notes = @(@{ id = "n1"; text = "smoke test"; x = 16; y = 16; w = 220; h = 160; color = "yellow"; z = 1 })
        settings = @{ split = 0.56; tileSize = "m"; opacity = 0.86; locked = $true }
    }
    $seed | ConvertTo-Json -Depth 8 | Set-Content -Path $boardFile -Encoding utf8
    $readBoard = { Get-Content $boardFile -Raw | ConvertFrom-Json }

    Remove-Item $logFile -ErrorAction SilentlyContinue
    $env:DESKBOARD_LOG = $logFile
    $app = StartWidget
    $widget = [Win]::Find("DeskBoard")
    Check "widget window appears" ($widget -ne [IntPtr]::Zero -and [Win]::IsWindowVisible($widget))
    if ($widget -eq [IntPtr]::Zero) { DumpOrder "widget missing"; throw "widget window did not appear" }

    $r = RectOf $widget
    $width = $r.R - $r.L
    $height = $r.B - $r.T
    Write-Host "Widget: $(Describe $widget) $(RectText $r)"
    $exStyle = [Win]::GetWindowLongPtr($widget, -20).ToInt64()
    Check "widget is kept out of Alt+Tab and the taskbar" (($exStyle -band 0x80) -ne 0)
    Check "widget starts below other windows, not always-on-top" (-not [Win]::TopMost($widget))
    Check "starting the widget does not take the focus" ([Win]::GetForegroundWindow() -ne $widget) (Describe ([Win]::GetForegroundWindow()))

    MinimizeOtherWindows

    # 덮개 창은 위젯의 오른쪽 60% 를 덮는다. 왼쪽은 클릭해 볼 수 있게 남겨 둔다.
    $coverX = $r.L + [int]($width * 0.4)
    $probeX = $r.L + [int]($width * 0.75)
    $probeY = $r.T + [int]($height * 0.5)
    # 위젯 아래로 조금 더 내려오게 해서, 위젯이 앞에 나와 있어도 덮개 창을 클릭할 수 있게 한다.
    $cover = OpenWindow "DeskBoardCover" $coverX $r.T ($width - [int]($width * 0.4)) ($height + 90)
    $coverOnlyX = $coverX + 80
    $coverOnlyY = $r.B + 50
    $atProbe = { [Win]::RootAt($probeX, $probeY) }
    # 1) 평소
    Check "normal: another window covers the widget" (WaitFor { (& $atProbe) -eq $cover } 5) (Describe (& $atProbe))
    $clickX = $r.L + [int]($width * 0.12)
    $clickY = $r.B - 30
    Check "normal: the uncovered part of the widget can be clicked" ([Win]::RootAt($clickX, $clickY) -eq $widget) (Describe ([Win]::RootAt($clickX, $clickY)))
    [Win]::Click($clickX, $clickY)
    Start-Sleep -Milliseconds 800
    Write-Host "after clicking the widget, foreground: $(Describe ([Win]::GetForegroundWindow()))"
    Check "normal: clicking the widget does not bring it in front" ((& $atProbe) -eq $cover) (Describe (& $atProbe))
    DumpOrder "normal"

    # 7) 불러오기 단축키
    [Win]::SummonHotkey()
    Check "hotkey: widget comes in front of other windows" (WaitFor { (& $atProbe) -eq $widget } 5) (Describe (& $atProbe))
    Check "hotkey: widget has the focus" (WaitFor { [Win]::GetForegroundWindow() -eq $widget } 3) (Describe ([Win]::GetForegroundWindow()))
    Check "hotkey: widget is always-on-top while summoned" ([Win]::TopMost($widget))
    [Win]::Click($coverOnlyX, $coverOnlyY)
    Check "summoned widget steps back when another window is used" (WaitFor { (& $atProbe) -eq $cover } 5) (Describe (& $atProbe))
    [Win]::SummonHotkey()
    Check "hotkey works again" (WaitFor { (& $atProbe) -eq $widget } 5) (Describe (& $atProbe))
    [Win]::SummonHotkey()
    Check "hotkey while summoned sends the widget back" (WaitFor { (& $atProbe) -eq $cover } 5) (Describe (& $atProbe))
    Check "and it is no longer always-on-top" (-not [Win]::TopMost($widget))
    Check "and returns the focus to the window used before" (WaitFor { [Win]::GetForegroundWindow() -eq $cover } 3) (Describe ([Win]::GetForegroundWindow()))

    # 11) 불러온 뒤 바로 타자를 쳐서 바로가기를 찾아 연다 ("cmd" 타일)
    $consolesBeforeSearch = ConsoleWindows
    [Win]::SummonHotkey()
    WaitFor { (& $atProbe) -eq $widget } 5 | Out-Null
    Start-Sleep -Milliseconds 600
    [Win]::TypeAndEnter("CMD")
    $foundBySearch = { ConsoleWindows | Where-Object { [Win]::IsWindowVisible($_) -and $consolesBeforeSearch -notcontains $_ } | Select-Object -First 1 }
    Check "typing right after summoning finds a shortcut and Enter opens it" (WaitFor { $null -ne (& $foundBySearch) } 12)
    Get-Process cmd -ErrorAction SilentlyContinue | Where-Object { $_.StartTime -gt $app.StartTime } | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 2
    [Win]::Click($coverOnlyX, $coverOnlyY)
    Check "after that the widget is back under other windows" (WaitFor { (& $atProbe) -eq $cover -and -not [Win]::TopMost($widget) } 6) (Describe (& $atProbe))

    # 8) 다른 프로그램에서 파일을 끌어다 놓기
    $dropFile = Join-Path $env:SystemRoot "explorer.exe"
    $source = OpenWindow "DeskBoardDragSource" 20 ($r.B + 30) 160 100 $dropFile
    $sourceBox = RectOf $source
    $fromX = $sourceBox.L + 80
    $fromY = $sourceBox.T + 60
    $toX = $r.L + 220
    $toY = $r.T + 105
    # 도우미 프로세스의 콘솔 창이 잠깐 떴다 사라지므로, 누를 자리와 놓을 자리가 드러날 때까지 기다린다.
    $ready = WaitFor { [Win]::RootAt($fromX, $fromY) -eq $source -and [Win]::RootAt($toX, $toY) -eq $widget } 10
    Check "drag source and drop spot are both reachable" $ready "from: $(Describe ([Win]::RootAt($fromX, $fromY))), to: $(Describe ([Win]::RootAt($toX, $toY)))"
    Start-Sleep -Milliseconds 500
    # 첫 카테고리의 타일 줄, 첫 타일 오른쪽 빈 자리에 놓는다.
    [Win]::Drag($fromX, $fromY, ($toX - $fromX), ($toY - $fromY))
    $dropped = WaitFor { @((& $readBoard).categories)[0].tiles.Count -eq 2 } 8
    $tilesNow = @((& $readBoard).categories)[0].tiles
    Check "a file dragged in from another program becomes a tile" ($dropped -and $tilesNow[1].target -eq $dropFile -and $tilesNow[1].name -eq "explorer" -and $tilesNow[1].kind -eq "program") ($tilesNow | ConvertTo-Json -Compress)
    Stop-Process -Id ($script:started | Select-Object -Last 1).Id -Force -ErrorAction SilentlyContinue

    # 12) 보드가 처음 바뀌기 직전의 내용이 백업으로 남는다
    $backups = @(Get-ChildItem (Join-Path $dataDir "backups") -Filter "board-*.json" -ErrorAction SilentlyContinue)
    $backupIsSeed = $backups.Count -eq 1 -and @((Get-Content $backups[0].FullName -Raw | ConvertFrom-Json).categories)[0].tiles.Count -eq 1
    Check "the first change of the day leaves a backup of the board as it was" $backupIsSeed "$($backups.Count) backup file(s)"

    # 9) 타일 끌어 옮기기: 첫 타일(cmd)을 둘째 타일(explorer)의 오른쪽 절반에 놓으면 그 뒤로 간다.
    #    (타일 폭 78 + 간격 6 이므로 둘째 타일의 오른쪽 절반은 첫 타일 가운데에서 114픽셀쯤 오른쪽이다.)
    $tileNames = { (@((& $readBoard).categories)[0].tiles | ForEach-Object { $_.name }) -join "," }
    $consolesBeforeReorder = @(ConsoleWindows).Count
    [Win]::Drag($r.L + 48, $r.T + 100, 114, 0)
    Check "dragging a tile past its neighbour reorders them" (WaitFor { (& $tileNames) -eq "explorer,cmd" } 5) (& $tileNames)
    [Win]::Drag($r.L + 48, $r.T + 100, 114, 0)
    Check "and dragging again puts them back" (WaitFor { (& $tileNames) -eq "cmd,explorer" } 5) (& $tileNames)
    Check "dragging a tile does not open it" (@(ConsoleWindows).Count -eq $consolesBeforeReorder -and $null -eq (ExplorerWindow ""))

    # 14) Ctrl+클릭: 첫 타일(cmd.exe)을 열지 않고, 그것이 들어 있는 폴더 경로를 클립보드에 넣는다.
    #     위젯이 앞 창이 아니어도 되어야 한다.
    $clipboard = { try { [string](Get-Clipboard -Raw) } catch { "(clipboard busy)" } }
    Set-Clipboard -Value "deskboard-smoke-test"
    Start-Sleep -Milliseconds 800
    $system32 = Join-Path $env:SystemRoot "System32"
    [Win]::CtrlClick($r.L + 48, $r.T + 100)
    Check "Ctrl+click on a tile copies the path of the folder it is in" (WaitFor { (& $clipboard) -eq $system32 } 6) "clipboard: $(& $clipboard)"
    Start-Sleep -Seconds 1
    Check "and does not open the tile" (@(ConsoleWindows).Count -eq $consolesBeforeReorder)

    # 10) 실제 탐색기 창에서 파일을 끌어오기. 탐색기 창은 위젯의 왼쪽 아래와 겹치게 두고,
    #     파일 목록은 위젯 아래쪽 빈 화면에 오게 한다.
    $dragDir = Join-Path $env:TEMP "deskboard-drag-test"
    New-Item -ItemType Directory -Force $dragDir | Out-Null
    $dragFile = Join-Path $dragDir "drag-me.txt"
    Set-Content -Path $dragFile -Value "drag me"
    Start-Process explorer.exe $dragDir
    # 탐색기는 뜨는 도중에 창을 한 번 갈아 치우기도 한다. 잠깐 뒤에도 같은 창이 남아 있을 때 그 창을 쓴다.
    $explorerOpened = WaitFor {
        $first = ExplorerWindow "deskboard-drag-test"
        if ($null -eq $first) { return $false }
        Start-Sleep -Milliseconds 700
        if ((ExplorerWindow "deskboard-drag-test") -ne $first) { return $false }
        $script:explorerWindow = $first
        return $true
    } 30
    Check "an Explorer window opens for the test folder" $explorerOpened
    if ($explorerOpened) {
        $explorer = $script:explorerWindow
        [Win]::MoveWindow($explorer, 0, 380, 640, 330, $true) | Out-Null
        Start-Sleep -Seconds 2
        $item = $null
        WaitFor { $script:foundItem = FindExplorerItem $explorer "drag-me"; $null -ne $script:foundItem } 20 | Out-Null
        $item = $script:foundItem
        Check "the file is listed in the Explorer window" ($null -ne $item) "$(if ($item) { "at $($item.X),$($item.Y)" })"
        # 위젯과 탐색기 창이 겹치는 자리 (바로가기 영역의 왼쪽 아래 빈 곳)
        $dropX = $r.L + 100
        $dropY = $r.T + 400
        if ($item) {
            Check "without summoning, the Explorer window covers that part of the widget" ([Win]::RootAt($dropX, $dropY) -eq $explorer) (Describe ([Win]::RootAt($dropX, $dropY)))
            [Win]::SummonHotkey()
            Check "summoned widget is above the overlapping Explorer window" (WaitFor { [Win]::RootAt($dropX, $dropY) -eq $widget } 5) (Describe ([Win]::RootAt($dropX, $dropY)))
            Check "the file can still be grabbed" ([Win]::RootAt($item.X, $item.Y) -eq $explorer) (Describe ([Win]::RootAt($item.X, $item.Y)))
            # 파일을 누른 채 위젯으로 끌어가는 동안, 탐색기 창이 앞 창이 되어도 위젯이 위에 남아 있어야 놓을 수 있다.
            [Win]::Drag($item.X, $item.Y, ($dropX - $item.X), ($dropY - $item.Y))
            $pulled = WaitFor { @((& $readBoard).categories)[0].tiles.Count -eq 3 } 8
            $last = @((& $readBoard).categories)[0].tiles | Select-Object -Last 1
            # (임시 폴더 경로는 짧은 이름(RUNNER~1)으로 올 수 있어서 끝부분만 견준다.)
            $isDraggedFile = $last.name -eq "drag-me.txt" -and $last.target -like "*\deskboard-drag-test\drag-me.txt" -and $last.kind -eq "file"
            Check "a file dragged from an Explorer window onto the summoned widget becomes a tile" ($pulled -and $isDraggedFile) ($last | ConvertTo-Json -Compress)
            # 놓고 나면 위젯이 앞 창이 되어 그대로 남는다. 다른 창을 쓰면 그때 물러난다.
            [Win]::Click($item.X, $item.Y)
            Check "after the drop, using the Explorer window sends the widget back" (WaitFor { [Win]::RootAt($dropX, $dropY) -eq $explorer -and -not [Win]::TopMost($widget) } 5) (Describe ([Win]::RootAt($dropX, $dropY)))
        }
        [Win]::PostMessageW($explorer, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null
        WaitFor { $null -eq (ExplorerWindow "deskboard-drag-test") } 10 | Out-Null
    }

    # 2) 바탕화면 보기 (Win+D 와 같은 동작)
    $shellApp = New-Object -ComObject Shell.Application
    $shellApp.ToggleDesktop()
    Check "show desktop: widget is visible on the desktop" (WaitFor { (& $atProbe) -eq $widget } 10) (Describe (& $atProbe))
    Check "show desktop: widget is not minimized or hidden" ([Win]::IsWindowVisible($widget) -and -not [Win]::IsIconic($widget))
    DumpOrder "desktop shown"

    if ($Screenshot) {
        Add-Type -AssemblyName System.Drawing
        $bitmap = New-Object System.Drawing.Bitmap $width, $height
        $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
        $graphics.CopyFromScreen($r.L, $r.T, 0, 0, $bitmap.Size)
        $bitmap.Save($Screenshot, [System.Drawing.Imaging.ImageFormat]::Png)
        # 넣어 둔 노란 메모가 그려졌는지로 화면이 제대로 떴는지 확인한다.
        $yellow = 0
        for ($y = 0; $y -lt $height; $y += 4) {
            for ($x = 0; $x -lt $width; $x += 4) {
                $c = $bitmap.GetPixel($x, $y)
                if ($c.R -ge 240 -and $c.G -ge 215 -and $c.G -le 245 -and $c.B -ge 110 -and $c.B -le 160) { $yellow++ }
            }
        }
        # 아이콘을 구하지 못한 프로그램 타일은 파란 네모(124,156,255)를 그린다. 첫 타일(cmd.exe)에 그게 없어야 한다.
        $placeholder = 0
        for ($y = 70; $y -lt 125; $y += 2) {
            for ($x = 14; $x -lt 110; $x += 2) {
                $c = $bitmap.GetPixel($x, $y)
                if ([Math]::Abs($c.R - 124) -le 8 -and [Math]::Abs($c.G - 156) -le 8 -and $c.B -ge 245) { $placeholder++ }
            }
        }
        $graphics.Dispose(); $bitmap.Dispose()
        Check "show desktop: the yellow note is drawn" ($yellow -ge 300) "($yellow yellow samples)"
        Check "the program tile shows a real icon, not the placeholder" ($placeholder -lt 20) "($placeholder placeholder samples)"
    }

    # 3) 바탕화면 보기 끝
    $shellApp.ToggleDesktop()
    Check "restored: other windows cover the widget again" (WaitFor { (& $atProbe) -eq $cover } 10) (Describe (& $atProbe))
    Check "restored: widget is no longer always-on-top" (WaitFor { -not [Win]::TopMost($widget) } 5)
    DumpOrder "restored"

    # 4) 바탕화면 보기 중에 위젯의 타일을 눌러 프로그램을 연다
    $shellApp.ToggleDesktop()
    Check "show desktop again: widget is visible" (WaitFor { (& $atProbe) -eq $widget } 10) (Describe (& $atProbe))
    $consolesBefore = ConsoleWindows
    # 첫 타일의 가운데쯤 (테두리 1 + 왼쪽 여백 12 / 헤더 36 + 여백 6 + 카테고리 이름 26)
    [Win]::Click($r.L + 48, $r.T + 100)
    $newConsole = { ConsoleWindows | Where-Object { [Win]::IsWindowVisible($_) -and $consolesBefore -notcontains $_ } | Select-Object -First 1 }
    $opened = WaitFor { $null -ne (& $newConsole) } 15
    Check "tile click opens the program" $opened
    if ($opened) {
        $console = & $newConsole
        Write-Host "opened: $(Describe $console)"
        Check "opened program is in front of the widget" (WaitFor { IsAbove $console $widget } 10)
    }
    Write-Host "widget always-on-top after opening: $([Win]::TopMost($widget))"
    DumpOrder "program opened from the shown desktop"
    Get-Process cmd -ErrorAction SilentlyContinue | Where-Object { $_.StartTime -gt $app.StartTime } | ForEach-Object { $script:started += $_ }

    Check "app is still running" (-not $app.HasExited)

    # 5) 위치·크기 조절. 다른 창은 모두 닫고 위젯만 남긴다.
    StopStarted $app.Id
    Start-Sleep -Seconds 2
    # 자물쇠 버튼: 헤더 오른쪽 끝에서 두 번째 (테두리 1 + 오른쪽 여백 8 + 설정 버튼 26 + 간격 4 + 버튼 절반 13)
    $clickLock = { param($rect) [Win]::Click($rect.R - 52, $rect.T + 18); Start-Sleep -Milliseconds 1500 }
    Check "widget can be reached to edit its layout" ([Win]::RootAt($r.R - 52, $r.T + 18) -eq $widget) (Describe ([Win]::RootAt($r.R - 52, $r.T + 18)))

    [Win]::Drag($r.L + 420, $r.T + 18, -60, 40)
    Check "locked: dragging the header does not move the widget" (SameRect (RectOf $widget) $r) (RectText (RectOf $widget))
    [Win]::Drag($r.R - 4, $r.B - 4, 40, 30)
    Check "locked: dragging the corner does not resize the widget" (SameRect (RectOf $widget) $r) (RectText (RectOf $widget))

    & $clickLock $r
    Check "the lock button unlocks the widget" ((& $readBoard).settings.locked -eq $false) (Get-Content $boardFile -Raw | ConvertFrom-Json | ConvertTo-Json -Compress -Depth 8)
    $unlocked = RectOf $widget
    Check "unlocking keeps position and size" (SameRect $unlocked $r) (RectText $unlocked)

    [Win]::Drag($unlocked.L + 420, $unlocked.T + 18, -60, 40)
    $moved = RectOf $widget
    $expected = New-Object Win+RECT
    $expected.L = $unlocked.L - 60; $expected.T = $unlocked.T + 40; $expected.R = $unlocked.R - 60; $expected.B = $unlocked.B + 40
    Check "unlocked: dragging the header moves the widget" (SameRect $moved $expected 3) "$(RectText $unlocked) -> $(RectText $moved)"

    [Win]::Drag($moved.R - 4, $moved.B - 4, 40, 30)
    $sized = RectOf $widget
    $expected.L = $moved.L; $expected.T = $moved.T; $expected.R = $moved.R + 40; $expected.B = $moved.B + 30
    Check "unlocked: dragging the corner resizes the widget" (SameRect $sized $expected 3) "$(RectText $moved) -> $(RectText $sized)"

    & $clickLock $sized
    $locked = RectOf $widget
    Check "locking keeps position and size" (SameRect $locked $sized) (RectText $locked)
    [Win]::Drag($locked.L + 420, $locked.T + 18, 50, 0)
    Check "locked again: the widget stays put" (SameRect (RectOf $widget) $locked) (RectText (RectOf $widget))

    Start-Sleep -Seconds 3
    $saved = if (Test-Path $windowFile) { Get-Content $windowFile -Raw | ConvertFrom-Json } else { $null }
    $savedOk = $null -ne $saved -and $saved.x -eq $locked.L -and $saved.y -eq $locked.T -and
        $saved.width -eq ($locked.R - $locked.L) -and $saved.height -eq ($locked.B - $locked.T)
    Check "position and size are saved" $savedOk "$(if ($saved) { $saved | ConvertTo-Json -Compress } else { '(no window.json)' })"
    $board = & $readBoard
    $boardOk = $board.settings.locked -eq $true -and @($board.categories)[0].tiles[0].name -eq "cmd" -and @($board.notes).Count -eq 1
    Check "the board is intact and the widget is locked again" $boardOk ($board | ConvertTo-Json -Compress -Depth 8)

    # 창을 닫으면 앱이 끝나고, 다시 켜면 두었던 자리에 뜬다.
    [Win]::PostMessageW($widget, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null
    Check "closing the window ends the app" (WaitFor { $app.HasExited } 15)
    if (-not $app.HasExited) { Stop-Process -Id $app.Id -Force }
    Start-Sleep -Seconds 2
    $app = StartWidget
    $again = [Win]::Find("DeskBoard")
    Check "widget starts again" ($again -ne [IntPtr]::Zero -and [Win]::IsWindowVisible($again))
    if ($again -ne [IntPtr]::Zero) {
        Check "widget comes back where it was left" (SameRect (RectOf $again) $locked) (RectText (RectOf $again))

        # 파일 놓기 받기는 앱이 뜰 때마다 새로 등록되고, 예전에는 뜰 때마다 되다 안 되다 했다.
        # 그래서 앱을 여러 번 다시 켜 가며 매번 파일을 끌어다 놓아 본다.
        $dropFiles = "regedit.exe", "notepad.exe", "write.exe", "hh.exe", "winhlp32.exe" | ForEach-Object { Join-Path $env:SystemRoot $_ } | Where-Object { Test-Path $_ }
        $round = 0
        foreach ($file in $dropFiles) {
            $round++
            if ($round -gt 1) {
                [Win]::PostMessageW($again, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null
                WaitFor { $app.HasExited } 15 | Out-Null
                if (-not $app.HasExited) { Stop-Process -Id $app.Id -Force }
                Start-Sleep -Seconds 2
                $app = StartWidget
                $again = [Win]::Find("DeskBoard")
            }
            $tilesBefore = @((& $readBoard).categories)[0].tiles.Count
            $source2 = OpenWindow "DeskBoardDragSource$round" 20 ($locked.B + 30) 160 100 $file
            $from2 = RectOf $source2
            $to2X = $locked.L + 100
            $to2Y = $locked.T + 400
            $ready2 = WaitFor { [Win]::RootAt($from2.L + 80, $from2.T + 60) -eq $source2 -and [Win]::RootAt($to2X, $to2Y) -eq $again } 10
            Start-Sleep -Milliseconds 500
            [Win]::Drag($from2.L + 80, $from2.T + 60, ($to2X - $from2.L - 80), ($to2Y - $from2.T - 60))
            $landed = WaitFor { @((& $readBoard).categories)[0].tiles.Count -eq $tilesBefore + 1 } 8
            Check "app start #$($round + 1): a dragged-in file becomes a tile" ($ready2 -and $landed) "reachable: $ready2, tiles: $((@((& $readBoard).categories)[0].tiles | ForEach-Object { $_.name }) -join ',')"
            # (방금 띄운 끌기 도우미가 목록의 마지막이다)
            Stop-Process -Id ($script:started | Select-Object -Last 1).Id -Force -ErrorAction SilentlyContinue
            Start-Sleep -Seconds 1
        }
    }

    # 13) 화면 구성이 바뀌어 위젯이 화면 밖에 걸치면 자물쇠·설정 단추를 누를 수 없다.
    #     트레이 메뉴의 "위치·크기 초기화"가 잠긴 채로도 위젯을 화면 안으로 데려와야 한다.
    #     트레이 메뉴는 직접 누를 수 없어, 같은 일을 시키는 실행 인자(--tray-action)로 대신한다.
    if ($again -ne [IntPtr]::Zero) {
        $screenW = [Win]::GetSystemMetrics(0)
        $screenH = [Win]::GetSystemMetrics(1)
        $width = $locked.R - $locked.L
        $height = $locked.B - $locked.T
        [Win]::MoveWindow($again, $screenW - 150, $locked.T, $width, $height, $true) | Out-Null
        $pushedOut = WaitFor { (RectOf $again).L -eq $screenW - 150 } 5
        Check "the widget can be pushed mostly off the screen" ($pushedOut -and (RectOf $again).R -gt $screenW) (RectText (RectOf $again))
        Start-Sleep -Milliseconds 500
        Start-Process -FilePath $Exe -ArgumentList "--tray-action", "reset" -Wait
        $inside = { $now = RectOf $again; $now.L -ge 0 -and $now.T -ge 0 -and $now.R -le $screenW -and $now.B -le $screenH }
        Check "tray reset brings the whole widget back onto the screen" (WaitFor $inside 10) "$(RectText (RectOf $again)) on ${screenW}x$screenH"
        $back = RectOf $again
        Check "tray reset puts it at the top right of the screen" ($back.T -lt 200 -and $screenW - $back.R -lt 200) (RectText $back)
        Check "and brings it in front so its lock button can be used" (WaitFor { [Win]::RootAt($back.R - 52, $back.T + 18) -eq $again -and [Win]::TopMost($again) } 5) (Describe ([Win]::RootAt($back.R - 52, $back.T + 18)))
        Check "the app is still the one that was running" (-not $app.HasExited -and [Win]::Find("DeskBoard") -eq $again)
        Start-Sleep -Seconds 2
        $savedNow = if (Test-Path $windowFile) { Get-Content $windowFile -Raw | ConvertFrom-Json } else { $null }
        Check "the new place is remembered" ($null -ne $savedNow -and $savedNow.x -eq $back.L -and $savedNow.y -eq $back.T) "$(if ($savedNow) { $savedNow | ConvertTo-Json -Compress })"

        # 다음 점검을 위해 불러온 것을 물리고 원래 자리로 돌려놓는다.
        if ([Win]::TopMost($again)) { [Win]::SummonHotkey() }
        Check "after the reset the widget can be sent back again" (WaitFor { -not [Win]::TopMost($again) } 5)
        [Win]::MoveWindow($again, $locked.L, $locked.T, $width, $height, $true) | Out-Null
        WaitFor { SameRect (RectOf $again) $locked } 5 | Out-Null
        Start-Sleep -Seconds 2

        # 15) 기본 위치를 지정해 두면, 같은 화면 구성에서는 초기화가 주 모니터 오른쪽 위가 아니라 그 자리와 크기로 돌려놓는다.
        #     (지정과 해제는 설정 화면의 단추가 하는 일이고, 여기서는 같은 일을 실행 인자로 시킨다.)
        $homeFile = Join-Path $dataDir "home.json"
        Start-Process -FilePath $Exe -ArgumentList "--tray-action", "set-home" -Wait
        Check "the current place can be set as the home position" (WaitFor { Test-Path $homeFile } 5) "$(if (Test-Path $homeFile) { Get-Content $homeFile -Raw })"
        [Win]::MoveWindow($again, $screenW - 150, $locked.T, $width, $height, $true) | Out-Null
        WaitFor { (RectOf $again).L -eq $screenW - 150 } 5 | Out-Null
        Start-Sleep -Milliseconds 500
        Start-Process -FilePath $Exe -ArgumentList "--tray-action", "reset" -Wait
        Check "with a home position, reset returns the widget to that place and size" (WaitFor { SameRect (RectOf $again) $locked } 10) "$(RectText (RectOf $again)), home is $(RectText $locked)"
        if (WaitFor { [Win]::TopMost($again) } 3) { [Win]::SummonHotkey() }
        WaitFor { -not [Win]::TopMost($again) } 5 | Out-Null
        Start-Process -FilePath $Exe -ArgumentList "--tray-action", "clear-home" -Wait
        Check "the home position can be cleared" (WaitFor { -not (Test-Path $homeFile) } 5)
        Start-Sleep -Seconds 2
    }

    # 6) 바탕화면 보기 중(위젯이 바탕화면 창에 딸려 있는 동안)에 탐색기가 죽었다 살아난다.
    $centerX = $locked.L + [int](($locked.R - $locked.L) / 2)
    $centerY = $locked.T + [int](($locked.B - $locked.T) / 2)
    $owner = { [Win]::GetWindow($again, 4) }
    $shellApp.ToggleDesktop()
    Check "show desktop before the shell restarts: widget is attached to the desktop" (WaitFor { (& $owner) -ne [IntPtr]::Zero } 10) (Describe (& $owner))
    $oldShell = [Win]::GetShellWindow()
    Get-Process explorer -ErrorAction SilentlyContinue | Stop-Process -Force
    $shellBack = WaitFor { $s = [Win]::GetShellWindow(); $s -ne [IntPtr]::Zero -and $s -ne $oldShell } 40
    Write-Host "INFO  shell after being killed: $(if ($shellBack) { 'restarted, ' + (Describe ([Win]::GetShellWindow())) } else { 'did not come back on this machine' })"
    Start-Sleep -Seconds 5
    Check "the app survives the shell restart" (-not $app.HasExited)
    Check "the widget window survives the shell restart" ([Win]::Find("DeskBoard") -eq $again -and [Win]::IsWindowVisible($again)) (RectText (RectOf $again))
    if ($shellBack) {
        Check "the widget lets go of the old desktop window" (WaitFor { (& $owner) -eq [IntPtr]::Zero } 10) (Describe (& $owner))
        # 새로 뜬 탐색기에서도 바탕화면 보기가 똑같이 동작해야 한다. 탐색기가 창을 다 띄울 시간을 준다.
        Start-Sleep -Seconds 10
        MinimizeOtherWindows
        (New-Object -ComObject Shell.Application).ToggleDesktop()
        $shown = WaitFor { (& $owner) -ne [IntPtr]::Zero -and [Win]::RootAt($centerX, $centerY) -eq $again } 15
        Check "show desktop works with the new shell" $shown "owner: $(Describe (& $owner)), at centre: $(Describe ([Win]::RootAt($centerX, $centerY)))"
    }
}
catch {
    Write-Host "ERROR $_"
    Write-Host $_.ScriptStackTrace
    $script:failures++
}
finally {
    StopStarted 0
    if (Test-Path $logFile) {
        Write-Host "--- widget's own window-order log"
        Get-Content $logFile | Select-Object -First 90 | ForEach-Object { Write-Host "  $_" }
    }
}

if ($script:failures -gt 0) { Write-Host "`n$($script:failures) check(s) failed"; exit 1 }
Write-Host "`nAll checks passed"
