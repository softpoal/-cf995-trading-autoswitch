param(
    [ValidateSet('GUI','Open','Close','ScheduledClose')]
    [string]$Mode = 'GUI'
)

$ErrorActionPreference = 'Continue'
$AppDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$ConfigPath = Join-Path $AppDir 'config.json'
$LogPath = Join-Path $AppDir 'log.txt'
$TaskOpen = 'C哥交易程式-開機自動開啟'
$TaskClose = 'C哥交易程式-定時關閉'
$TaskPeriodic = 'C哥交易程式-定時開啟'
$TaskGui = 'C哥交易程式-開啟介面'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
[System.Windows.Forms.Application]::EnableVisualStyles()

Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
public class Win {
    public delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc lpEnumFunc, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr hWndParent, EnumProc lpEnumFunc, IntPtr lParam);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int InternalGetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int X, int Y);
    [DllImport("user32.dll")] public static extern void mouse_event(uint dwFlags, uint dx, uint dy, uint dwData, UIntPtr dwExtraInfo);
    public static string Title(IntPtr h) { StringBuilder sb = new StringBuilder(512); InternalGetWindowText(h, sb, 512); return sb.ToString(); }
    public static void ClickAt(int x, int y) {
        SetCursorPos(x, y);
        System.Threading.Thread.Sleep(500);
        mouse_event(0x0002, 0, 0, 0, UIntPtr.Zero);
        System.Threading.Thread.Sleep(200);
        mouse_event(0x0004, 0, 0, 0, UIntPtr.Zero);
    }
}
'@

$script:LogBox = $null
function Write-Log([string]$msg) {
    $line = "[{0}] {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $msg
    try { Add-Content -Path $LogPath -Value $line -Encoding UTF8 } catch {}
    if ($script:LogBox) {
        $script:LogBox.AppendText($line + "`r`n")
        $script:LogBox.SelectionStart = $script:LogBox.TextLength
        $script:LogBox.ScrollToCaret()
        [System.Windows.Forms.Application]::DoEvents()
    } else {
        Write-Host $line
    }
}

# ---------- 排程工作（Schedule.Service COM，Win7/Win10 通用） ----------
function Register-TaskCompat([string]$name, [string]$arguments, [string]$triggerKind, [string]$startBoundary, [int]$delaySec, [int]$daysMask) {
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $svc = New-Object -ComObject Schedule.Service
    $svc.Connect()
    $folder = $svc.GetFolder('\')
    $task = $svc.NewTask(0)
    $task.RegistrationInfo.Description = 'C哥的程式交易 - 交易程式自動開關'
    $task.Principal.RunLevel = 1
    $task.Settings.Enabled = $true
    $task.Settings.AllowDemandStart = $true
    $task.Settings.StartWhenAvailable = $true
    $task.Settings.ExecutionTimeLimit = 'PT0S'
    $type = 1
    if ($triggerKind -eq 'Logon') { $type = 9 }
    if ($triggerKind -eq 'Daily') { $type = 2 }
    if ($triggerKind -eq 'Weekly') { $type = 3 }
    $trig = $task.Triggers.Create($type)
    $trig.Enabled = $true
    if ($startBoundary) { $trig.StartBoundary = $startBoundary }
    if ($triggerKind -eq 'Daily') { $trig.DaysInterval = 1 }
    if ($triggerKind -eq 'Weekly') { $trig.WeeksInterval = 1; $trig.DaysOfWeek = $daysMask }
    if ($triggerKind -eq 'Periodic') {
        $trig.Repetition.Interval = 'PT' + $delaySec + 'M'
        $trig.Repetition.Duration = 'P3650D'
        $trig.Repetition.StopAtDurationEnd = $false
    } elseif ($delaySec -gt 0) { $trig.Delay = 'PT' + $delaySec + 'S' }
    $action = $task.Actions.Create(0)
    $action.Path = $ps
    $action.Arguments = $arguments
    $action.WorkingDirectory = $AppDir
    [void]$folder.RegisterTaskDefinition($name, $task, 6, $null, $null, 3, $null)
}

function Expand-Path([string]$p) {
    if (([string]::IsNullOrEmpty($p) -or $p.Trim() -eq '')) { return $p }
    return [Environment]::ExpandEnvironmentVariables($p.Trim())
}


# JSON 相容層（Win7 PowerShell 2.0 沒有 ConvertFrom-Json，用 .NET 內建序列化）
Add-Type -AssemblyName System.Web.Extensions
function ConvertTo-PlainObject($obj) {
    if ($obj -is [System.Collections.IDictionary]) {
        $o = New-Object PSObject
        foreach ($k in $obj.Keys) { $o | Add-Member NoteProperty $k (ConvertTo-PlainObject $obj[$k]) }
        return $o
    }
    if ($obj -is [System.Collections.IList]) {
        $arr = @()
        foreach ($i in $obj) { $arr += ,(ConvertTo-PlainObject $i) }
        return ,$arr
    }
    return $obj
}
function ConvertFrom-JsonCompat([string]$json) {
    if (Get-Command ConvertFrom-Json -ErrorAction SilentlyContinue) { return ($json | ConvertFrom-Json) }
    $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
    return (ConvertTo-PlainObject ($ser.DeserializeObject($json)))
}
function ConvertTo-JsonString($obj) {
    if ($null -eq $obj) { return 'null' }
    if ($obj -is [bool]) { if ($obj) { return 'true' } else { return 'false' } }
    if ($obj -is [int] -or $obj -is [long] -or $obj -is [double] -or $obj -is [decimal]) { return [string]$obj }
    if ($obj -is [string]) {
        $e = $obj.Replace('\', '\\').Replace('"', '\"').Replace("`r", '\r').Replace("`n", '\n').Replace("`t", '\t')
        return '"' + $e + '"'
    }
    if ($obj -is [System.Collections.IDictionary]) {
        $parts = @()
        foreach ($k in $obj.Keys) { $parts += ((ConvertTo-JsonString ([string]$k)) + ':' + (ConvertTo-JsonString $obj[$k])) }
        return '{' + ($parts -join ',') + '}'
    }
    if ($obj -is [System.Collections.IEnumerable]) {
        $parts = @()
        foreach ($i in $obj) { $parts += (ConvertTo-JsonString $i) }
        return '[' + ($parts -join ',') + ']'
    }
    $parts = @()
    foreach ($pr in $obj.PSObject.Properties) {
        if ($pr.MemberType.ToString() -eq 'NoteProperty') { $parts += ((ConvertTo-JsonString $pr.Name) + ':' + (ConvertTo-JsonString $pr.Value)) }
    }
    if ($parts.Count -gt 0) { return '{' + ($parts -join ',') + '}' }
    return (ConvertTo-JsonString ([string]$obj))
}
function ConvertTo-JsonCompat($obj) {
    if (Get-Command ConvertTo-Json -ErrorAction SilentlyContinue) { return ($obj | ConvertTo-Json -Depth 6) }
    return (ConvertTo-JsonString $obj)
}
function ConvertTo-ConfigObject($ht) {
    return (ConvertFrom-JsonCompat (ConvertTo-JsonCompat $ht))
}

function Get-DefaultConfig {
    return @{
        prewarm = $false
        mcExe = 'C:\Program Files\TS Support\MultiCharts64\MultiCharts64.exe'
        startupDelaySec = 10
        openTime = '08:20'
        openDays = '1,2,3,4,5'
        closeTime = '23:30'
        closeDays = '0'
        rebootAfterClose = $true
        rebootCountdownSec = 30
        finalWaitSec = 0
        items = @(
            @{ name='NTPClock_2020'; type='一般程式'; path='C:\Users\User\Desktop\NTPClock_2020.exe'; process=''; waitSec=0; autoYes=$false },
            @{ name='CF995.CFv2'; type='一般程式'; path='C:\Program Files\TS Support\MultiCharts64\CF995.CFv2.exe'; process=''; waitSec=0; autoYes=$false },
            @{ name='績效管理上傳'; type='績效管理'; path='C:\Users\User\Desktop\cfp\CF995_績效管理上傳.exe'; process=''; waitSec=0; autoYes=$false },
            @{ name='Touchance'; type='Touchance'; path='C:\TOUCHANCE\APPs\Launcher.exe'; process='TOUCHANCE'; waitSec=15; autoYes=$false },
            @{ name='total'; type='MultiCharts'; path='C:\Users\User\Desktop\total.mcd'; process=''; waitSec=5; autoYes=$false },
            @{ name='MR'; type='MultiCharts'; path='C:\Users\User\Desktop\MR.mcd'; process=''; waitSec=10; autoYes=$true }
        )
    }
}

function Load-Config {
    if (Test-Path -LiteralPath $ConfigPath) {
        try {
            $cfg = ConvertFrom-JsonCompat ([System.IO.File]::ReadAllText($ConfigPath, [System.Text.Encoding]::UTF8))
            return $cfg
        } catch {
            Write-Log "設定檔讀取失敗，改用預設值：$($_.Exception.Message)"
        }
    }
    return (ConvertTo-ConfigObject (Get-DefaultConfig))
}

function Save-Config($cfg) {
    [System.IO.File]::WriteAllText($ConfigPath, (ConvertTo-JsonCompat $cfg), (New-Object System.Text.UTF8Encoding($true)))
}

function Ensure-DesktopShortcut {
    try {
        # 建立最高權限排程，之後點捷徑由排程啟動，不再跳 UAC 詢問
        $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $script = Join-Path $AppDir 'TradingAutoSwitch.ps1'
        # 已存在且指向目前資料夾就不要重建，否則會把正在執行的自己關掉
        $existing = (schtasks.exe /Query /TN $TaskGui /XML 2>$null) -join "`n"
        if (($existing -notlike ('*' + $script + '*')) -or ($existing -notlike '*WindowStyle Hidden*')) {
            Register-TaskCompat $TaskGui ('-STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $script + '" -Mode GUI') 'Once' '2099-01-01T00:00:00' 0
        }
        $desktop = [Environment]::GetFolderPath('Desktop')
        $lnk = Join-Path $desktop 'C哥交易程式自動開關.lnk'
        $exeCheck = Join-Path $AppDir 'TradingAutoSwitch.exe'
        if ((Test-Path -LiteralPath $lnk) -and (Test-Path -LiteralPath $exeCheck)) {
            $wsCheck = New-Object -ComObject WScript.Shell
            $existingLnk = $wsCheck.CreateShortcut($lnk)
            if ($existingLnk.TargetPath -eq $exeCheck) { return }
        }
        if (Test-Path -LiteralPath $lnk) { Remove-Item -LiteralPath $lnk -Force }
        $ws = New-Object -ComObject WScript.Shell
        $sc = $ws.CreateShortcut($lnk)
        $exePath = Join-Path $AppDir 'TradingAutoSwitch.exe'
        if (Test-Path -LiteralPath $exePath) {
            $sc.TargetPath = $exePath
            $sc.Arguments = ''
        } else {
            $sc.TargetPath = Join-Path $env:SystemRoot 'System32\schtasks.exe'
            $sc.Arguments = '/Run /TN "' + $TaskGui + '"'
        }
        $sc.WorkingDirectory = $AppDir
        if (Test-Path -LiteralPath $exePath) { $sc.IconLocation = $exePath + ',0' }
        else { $sc.IconLocation = (Join-Path $AppDir 'app_monitor.ico') + ',0' }
        $sc.Description = 'C哥的程式交易 - 交易程式自動開關'
        $sc.Save()
        Write-Log ('桌面捷徑已設定：' + $sc.TargetPath + ' 圖示：' + $sc.IconLocation)
    } catch {
        Write-Log "建立桌面捷徑失敗：$($_.Exception.Message)"
    }
}

# ---------- 共用：自動按「是」確認視窗（WinTC_3 測試成功的方法） ----------
function Click-YesDialogs {
    $script:clicked = $false
    $cbTop = [Win+EnumProc] { param($h, $l)
        $script:btn = [IntPtr]::Zero
        $cbChild = [Win+EnumProc] { param($ch, $l2)
            $t = [Win]::Title($ch)
            if ($t -match '是') { $script:btn = $ch; return $false }
            return $true
        }
        [void][Win]::EnumChildWindows($h, $cbChild, [IntPtr]::Zero)
        if ($script:btn -ne [IntPtr]::Zero) {
            [void][Win]::ShowWindow($h, 9)
            [void][Win]::SetForegroundWindow($h)
            Start-Sleep -Milliseconds 300
            [void][Win]::PostMessage($script:btn, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
            $script:clicked = $true
            return $false
        }
        return $true
    }
    [void][Win]::EnumWindows($cbTop, [IntPtr]::Zero)
    return $script:clicked
}

function Wait-ProcessExit([int]$procId, [int]$seconds) {
    $deadline = (Get-Date).AddSeconds($seconds)
    while ((Get-Date) -lt $deadline -and -not $script:CancelRun) {
        if (-not (Get-Process -Id $procId -ErrorAction SilentlyContinue)) { return $true }
        Start-Sleep -Seconds 1
        if ($script:LogBox) { [System.Windows.Forms.Application]::DoEvents() }
    }
    return -not (Get-Process -Id $procId -ErrorAction SilentlyContinue)
}

# ---------- 開啟 ----------
function Open-Performance($item) {
    $path = Expand-Path $item.path
    if (-not (Test-Path -LiteralPath $path)) { Write-Log "找不到檔案，跳過：$path"; return }
    $existing = Get-WmiObject Win32_Process | Where-Object { $_.ExecutablePath -eq $path }
    if ($existing) { Write-Log "$($item.name) 已在執行，跳過。"; return }
    $pr = Start-Process -FilePath $path -WorkingDirectory (Split-Path -Parent $path) -PassThru
    Write-Log "$($item.name) 啟動中..."
    $deadline = (Get-Date).AddSeconds(120); $ready = $false
    while ((Get-Date) -lt $deadline -and -not $script:CancelRun) {
        $proc = Get-Process -Id $pr.Id -ErrorAction SilentlyContinue
        if (-not $proc) { break }
        $proc.Refresh()
        if ($proc.MainWindowHandle -ne 0 -and $proc.Responding) {
            Start-Sleep -Seconds 3; $proc.Refresh()
            if ($proc.Responding) { $ready = $true; break }
        }
        Start-Sleep -Seconds 1
        if ($script:LogBox) { [System.Windows.Forms.Application]::DoEvents() }
    }
    if ($ready) { Write-Log "$($item.name) 就緒。" } else { Write-Log "警告：$($item.name) 120 秒內未確認就緒，繼續下一步。" }
    if ([int]$item.waitSec -gt 0) { Start-Sleep -Seconds ([int]$item.waitSec) }
}

function Open-Touchance($item) {
    $path = Expand-Path $item.path
    $procName = if ($item.process) { $item.process } else { 'TOUCHANCE' }
    $existing = Get-Process $procName -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($existing) { Write-Log "$procName 已在執行，跳過。"; return }
    if (-not (Test-Path -LiteralPath $path)) { Write-Log "找不到檔案，跳過：$path"; return }
    Start-Process -FilePath $path -WorkingDirectory (Split-Path -Parent $path)
    Write-Log "Launcher 啟動中，等待 $procName..."
    $deadline = (Get-Date).AddSeconds(90); $ready = $false
    while ((Get-Date) -lt $deadline -and -not $script:CancelRun) {
        $proc = Get-Process $procName -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($proc) {
            $proc.Refresh()
            if ($proc.MainWindowHandle -ne 0 -and $proc.Responding) {
                Start-Sleep -Seconds 5; $proc.Refresh()
                if ($proc.Responding) { $ready = $true; break }
            }
        }
        Start-Sleep -Seconds 2
        if ($script:LogBox) { [System.Windows.Forms.Application]::DoEvents() }
    }
    if ($ready) {
        $w = [int]$item.waitSec
        Write-Log "$procName 就緒，再等 $w 秒..."
        Start-Sleep -Seconds $w
        Write-Log "$procName 完成。"
    } else {
        Write-Log "警告：$procName 300 秒內未確認就緒，繼續下一步。"
    }
}

function Open-MultiCharts($cfg, $item) {
    $mcExe = Expand-Path $cfg.mcExe
    $mcd = Expand-Path $item.path
    $name = [IO.Path]::GetFileNameWithoutExtension($mcd)
    if (-not (Test-Path -LiteralPath $mcExe)) { Write-Log "找不到 MultiCharts 主程式，跳過：$mcExe"; return }
    if (-not (Test-Path -LiteralPath $mcd)) { Write-Log "找不到工作底稿，跳過：$mcd"; return }

    # 已開啟確認：以 mcd 檔為準，避免定時／自動重開時重複開新的 MC 視窗
    $already = $null
    try {
        $already = Get-WmiObject Win32_Process -Filter "Name='MultiCharts64.exe'" -ErrorAction SilentlyContinue |
            Where-Object { $_.CommandLine -and ($_.CommandLine -like ('*' + $name + '.mcd*')) } | Select-Object -First 1
    } catch {}
    if (-not $already) {
        # 手動開啟的 MC 啟動參數不含 mcd、標題也可能是工作表名稱，改以程序數量判定：
        # MC 程序數已達設定中的 MC 支數，視為都已開啟
        $mcCount = @($cfg.items | Where-Object { $_.type -eq 'MultiCharts' }).Count
        $running = @(Get-Process MultiCharts64 -ErrorAction SilentlyContinue).Count
        if ($mcCount -gt 0 -and $running -ge $mcCount) { $already = $true }
    }
    if ($already) {
        Write-Log "$name 已開啟，跳過，不重複開啟。"
        return
    }

    if ($item.autoYes) {
        # WinTC_3 測試版邏輯：載入期間監測並自動按「是」
        Start-Process $mcExe -ArgumentList "`"$mcd`""
        Write-Log "$name 啟動中，監測確認視窗..."
        $deadline = (Get-Date).AddSeconds(600)
        $lastDialog = Get-Date
        $startTime = Get-Date
        $windowReady = $false
        $clickCount = 0
        while ((Get-Date) -lt $deadline -and -not $script:CancelRun) {
            if (Click-YesDialogs) {
                $clickCount++
                Write-Log "已自動按「是」。（共 $clickCount 次）"
                $lastDialog = Get-Date
                $startTime = Get-Date
                Start-Sleep -Seconds 2
                continue
            }
            $proc = Get-Process MultiCharts64 -ErrorAction SilentlyContinue | Where-Object { ([Win]::Title($_.MainWindowHandle)) -like "*$name*" } | Select-Object -First 1
            if ($proc -and $proc.Responding) {
                if (-not $windowReady) {
                    $windowReady = $true
                    Write-Log "$name 視窗就緒，等待載入完成..."
                }
                if ($clickCount -eq 0) {
                    if (((Get-Date) - $startTime).TotalSeconds -ge 180) { Write-Log '180 秒內沒有確認視窗出現。'; break }
                } else {
                    if (((Get-Date) - $lastDialog).TotalSeconds -ge 15) { break }
                }
            }
            Start-Sleep -Milliseconds 500
            if ($script:LogBox) { [System.Windows.Forms.Application]::DoEvents() }
        }
        Write-Log "$name 載入完成，確認視窗共按了 $clickCount 次。"
        if ([int]$item.waitSec -gt 0) {
            Write-Log "$name 再等 $($item.waitSec) 秒..."
            Start-Sleep -Seconds ([int]$item.waitSec)
        }
        return
    }

    # v2 邏輯：視窗就緒＋穩定 5 秒，再等設定秒數（等待迴圈內的 UIA 掃描是節奏的一部分，不可移除）
    $before = @(Get-Process MultiCharts64 -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $p = Start-Process $mcExe -ArgumentList "`"$mcd`"" -PassThru
    Write-Log "$name 啟動中...（PID $($p.Id)，檔案 $mcd）"
    $diagAt = (Get-Date).AddSeconds(10)
    $deadline = (Get-Date).AddSeconds(90); $ready = $false
    while ((Get-Date) -lt $deadline -and -not $script:CancelRun) {
        $proc = Get-Process -Id $p.Id -ErrorAction SilentlyContinue
        if (-not $proc) {
            $new = Get-Process MultiCharts64 -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1
            if ($new) { $p = $new; $proc = $new } else { Start-Sleep -Seconds 2; continue }
        }
        $proc.Refresh()
        if ($proc.MainWindowHandle -ne 0 -and ([Win]::Title($proc.MainWindowHandle)) -like "*$name*" -and $proc.Responding) {
            Start-Sleep -Seconds 5; $proc.Refresh()
            if ($proc.Responding -and ([Win]::Title($proc.MainWindowHandle)) -like "*$name*") { $ready = $true; break }
        }
        if ((Get-Date) -ge $diagAt) {
            $diagAt = (Get-Date).AddSeconds(10)
            $dp = Get-Process -Id $p.Id -ErrorAction SilentlyContinue
            if ($dp) { $dp.Refresh(); Write-Log "$name 等待中：視窗標題「$([Win]::Title($dp.MainWindowHandle))」，回應 $($dp.Responding)。" }
            else { Write-Log "$name 等待中：啟動的程序已結束，尋找新的 MultiCharts 程序。" }
        }
        Start-Sleep -Seconds 2
        if ($script:LogBox) { [System.Windows.Forms.Application]::DoEvents() }
    }
    if ($ready) {
        $w = [int]$item.waitSec
        Write-Log "$name 視窗就緒，等 $w 秒讓資料載入..."
        for ($s = 0; $s -lt $w; $s++) {
            Start-Sleep -Seconds 1
            if ($script:LogBox) { [System.Windows.Forms.Application]::DoEvents() }
        }
        Write-Log "$name 完成。"
    } else {
        Write-Log "警告：$name 90 秒內未確認就緒，繼續下一步。"
    }
}

function Open-General($item) {
    $path = Expand-Path $item.path
    if (-not (Test-Path -LiteralPath $path)) { Write-Log "找不到檔案，跳過：$path"; return }
    $existing = Get-WmiObject Win32_Process | Where-Object { $_.ExecutablePath -eq $path }
    if ($existing) { Write-Log "$($item.name) 已在執行，跳過。"; return }
    Start-Process -FilePath $path -WorkingDirectory (Split-Path -Parent $path)
    Write-Log "$($item.name) 已啟動。"
    if ([int]$item.waitSec -gt 0) { Start-Sleep -Seconds ([int]$item.waitSec) }
}

function Invoke-OpenAll($cfg) {
    Write-Log '===== 開始開啟 ====='
    # MC 數量判定：低於設定值代表有 MC 被關掉，先全部關閉再依設定重開，狀態才確定；
    # 高於或等於設定值不動作（各支開啟時會跳過），僅在紀錄通知
    $mcConfigured = @($cfg.items | Where-Object { $_.type -eq 'MultiCharts' }).Count
    $mcRunning = @(Get-Process MultiCharts64 -ErrorAction SilentlyContinue).Count
    if ($false) {
    } elseif ($mcConfigured -gt 0 -and $mcRunning -gt $mcConfigured) {
        Write-Log "通知：MultiCharts 數量高於設定（設定 $mcConfigured 支、實際 $mcRunning 支），不動作。"
    }
    if ($cfg.prewarm) {
        $mcExe = Expand-Path $cfg.mcExe
        if (Test-Path -LiteralPath $mcExe) {
            $p = Start-Process $mcExe -PassThru
            Write-Log 'MultiCharts 預熱啟動，等 10 秒...'
            Start-Sleep -Seconds 10
            if (-not $p.HasExited) {
                taskkill /PID $p.Id | Out-Null
                $ws = New-Object -ComObject WScript.Shell
                for ($i = 0; $i -lt 20; $i++) { Start-Sleep -Seconds 1; if ($ws.AppActivate('警告')) { Start-Sleep -Milliseconds 500; $ws.SendKeys('{ENTER}'); break } }
                try { Wait-Process -Id $p.Id -Timeout 30 -ErrorAction Stop } catch { Write-Log '警告：預熱 MultiCharts 30 秒內未關閉。' }
                Write-Log 'MultiCharts 預熱完成。'
            }
        }
    }
    foreach ($item in @($cfg.items)) {
        if ($script:CancelRun) { Write-Log '已停止，後續項目不執行。'; break }
        switch ($item.type) {
            '績效管理'    { Open-Performance $item }
            'Touchance'   { Open-Touchance $item }
            'MultiCharts' { Open-MultiCharts $cfg $item }
            default       { Open-General $item }
        }
    }
    if ([int]$cfg.finalWaitSec -gt 0) {
        Write-Log "最後等 $($cfg.finalWaitSec) 秒..."
        Start-Sleep -Seconds ([int]$cfg.finalWaitSec)
    }
    Write-Log '===== 開啟完成 ====='
}

# ---------- 關閉（反序、正常關閉、不強制結束、無 GlobalServer） ----------
function Close-OneMultiCharts($isLast) {
    $root = [System.Windows.Automation.AutomationElement]::RootElement
    $proc = Get-Process MultiCharts64 -ErrorAction SilentlyContinue | Sort-Object StartTime -Descending | Select-Object -First 1
    if (-not $proc) { Write-Log 'MultiCharts 未在執行，跳過。'; return $false }
    Write-Log "MultiCharts（PID $($proc.Id)，啟動於 $($proc.StartTime)）關閉中..."
    $wins = $root.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
    $sent = $false
    foreach ($w in $wins) {
        if ($w.Current.ProcessId -eq $proc.Id -and $w.Current.Name -like 'MultiCharts64*') {
            try {
                $w.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).Close()
                Write-Log "已送出關閉：$($w.Current.Name)"
                $sent = $true
            } catch {}
            break
        }
    }
    if (-not $sent) { taskkill /PID $proc.Id | Out-Null }
    $deadline = (Get-Date).AddSeconds(60)
    while ((Get-Date) -lt $deadline -and -not $script:CancelRun) {
        if (-not (Get-Process -Id $proc.Id -ErrorAction SilentlyContinue)) { break }
        $script:clickedYes = $false
        if (-not $isLast) { Start-Sleep -Seconds 1; if ($script:LogBox) { [System.Windows.Forms.Application]::DoEvents() }; continue }
        $cbTop = [Win+EnumProc] { param($h, $l)
            if ([Win]::Title($h) -eq '警告' -or [Win]::Title($h) -eq 'Warning') {
                $script:btn = [IntPtr]::Zero
                $cbChild = [Win+EnumProc] { param($ch, $l2)
                    $t = [Win]::Title($ch)
                    if ($t -match '是' -or $t -match '^&?Yes$') { $script:btn = $ch; return $false }
                    return $true
                }
                [void][Win]::EnumChildWindows($h, $cbChild, [IntPtr]::Zero)
                if ($script:btn -ne [IntPtr]::Zero) {
                    [void][Win]::ShowWindow($h, 9)
                    [void][Win]::SetForegroundWindow($h)
                    Start-Sleep -Milliseconds 300
                    [void][Win]::PostMessage($script:btn, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
                    $script:clickedYes = $true
                    return $false
                }
            }
            return $true
        }
        [void][Win]::EnumWindows($cbTop, [IntPtr]::Zero)
        if ($script:clickedYes) { Write-Log '已自動按警告視窗的「是」。' }
        Start-Sleep -Seconds 1
        if ($script:LogBox) { [System.Windows.Forms.Application]::DoEvents() }
    }
    if (Get-Process -Id $proc.Id -ErrorAction SilentlyContinue) {
        if (-not $script:CancelRun) { Write-Log '警告：MultiCharts 60 秒內未關閉。' }
    } else {
        Write-Log 'MultiCharts 已關閉。'
    }
    return $true
}

function Close-Touchance($item) {
    $root = [System.Windows.Automation.AutomationElement]::RootElement
    $ws = New-Object -ComObject WScript.Shell
    $procName = if ($item.process) { $item.process } else { 'TOUCHANCE' }
    $launcher = Expand-Path $item.path
    $proc = Get-Process $procName -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $proc) { Write-Log "$procName 未在執行，跳過。"; return }
    Write-Log "$procName（PID $($proc.Id)）關閉中..."
    # v20：優先執行官方 StopTCore 關閉（新版 TC4 在 APPs\TCoreRelease\StopTCore64.exe，
    # 舊版在同 APP 資料夾的 StopTCore.exe）；等待期間仍掃描「確定」作雙重驗證，
    # 若找不到 StopTCore 或執行後仍未關閉，再走下面原本點 X＋按確定流程。
    $launcherDir = Split-Path -Parent $launcher
    $stopCandidates = @(
        (Join-Path $launcherDir 'TCoreRelease\StopTCore64.exe'),
        (Join-Path $launcherDir 'StopTCore64.exe'),
        (Join-Path $launcherDir 'TCoreRelease\StopTCore.exe'),
        (Join-Path $launcherDir 'StopTCore.exe')
    )
    $stopExe = $null
    foreach ($cand in $stopCandidates) {
        if (Test-Path -LiteralPath $cand) { $stopExe = $cand; break }
    }
    if ($stopExe) {
        Write-Log "執行 $stopExe 關閉 Touchance..."
        try {
            Start-Process -FilePath $stopExe -WorkingDirectory (Split-Path -Parent $stopExe)
        } catch {
            Write-Log "警告：執行 StopTCore 失敗：$($_.Exception.Message)"
        }
        $deadline = (Get-Date).AddSeconds(60)
        while ((Get-Date) -lt $deadline -and -not $script:CancelRun) {
            if (-not (Get-Process -Id $proc.Id -ErrorAction SilentlyContinue)) { break }
            $bcond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, '確定')
            $btn = $root.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $bcond)
            if ($btn) {
                try {
                    $btn.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
                    Write-Log '已自動按「確定」。'
                } catch {
                    $ws.SendKeys('{ENTER}')
                }
            }
            Start-Sleep -Seconds 1
            if ($script:LogBox) { [System.Windows.Forms.Application]::DoEvents() }
        }
        if (Get-Process -Id $proc.Id -ErrorAction SilentlyContinue) {
            Write-Log 'StopTCore 執行後 Touchance 仍在執行，改用原本點 X 關閉流程。'
        }
    } else {
        Write-Log '找不到 StopTCore64.exe／StopTCore.exe，改用原本點 X 關閉流程。'
    }
    if (Get-Process -Id $proc.Id -ErrorAction SilentlyContinue) {
    $findWin = {
        $wins = $root.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
        foreach ($w in $wins) {
            if ($w.Current.ProcessId -eq $proc.Id -and $w.Current.Name -eq $procName) { return $w }
        }
        return $null
    }
    $win = & $findWin
    if (-not $win) {
        Write-Log '主視窗找不到（縮到系統匣），重新執行 Launcher 叫出視窗...'
        if (Test-Path -LiteralPath $launcher) { Start-Process -FilePath $launcher -WorkingDirectory (Split-Path -Parent $launcher) }
        $deadline = (Get-Date).AddSeconds(30)
        while ((Get-Date) -lt $deadline -and -not $win) {
            Start-Sleep -Seconds 1
            $win = & $findWin
        }
    }
    if ($win) {
        try { $win.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).SetWindowVisualState([System.Windows.Automation.WindowVisualState]::Normal) } catch {}
        try { $win.SetFocus() } catch {}
        Start-Sleep -Seconds 2
        $rect = $win.Current.BoundingRectangle
        $x = [int]($rect.X + $rect.Width - 25)
        $y = [int]($rect.Y + 15)
        Write-Log "點右上角 X（$x, $y）"
        [Win]::ClickAt($x, $y)
        $deadline = (Get-Date).AddSeconds(60)
        while ((Get-Date) -lt $deadline -and -not $script:CancelRun) {
            if (-not (Get-Process -Id $proc.Id -ErrorAction SilentlyContinue)) { break }
            $bcond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, '確定')
            $btn = $root.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $bcond)
            if ($btn) {
                try {
                    $btn.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
                    Write-Log '已自動按「確定」。'
                } catch {
                    $ws.SendKeys('{ENTER}')
                }
            }
            Start-Sleep -Seconds 1
            if ($script:LogBox) { [System.Windows.Forms.Application]::DoEvents() }
        }
    }
    }
    if (Get-Process -Id $proc.Id -ErrorAction SilentlyContinue) {
        Write-Log "警告：$procName 仍在執行。"
    } else {
        Write-Log "$procName 已關閉。"
    }
    # Launcher 本身若還在，一併正常關閉
    if (Test-Path -LiteralPath $launcher) {
        $procs = @(Get-WmiObject Win32_Process | Where-Object { $_.ExecutablePath -eq $launcher })
        foreach ($pr in $procs) {
            taskkill /PID $pr.ProcessId | Out-Null
            [void](Wait-ProcessExit $pr.ProcessId 30)
        }
    }
}

function Close-ByPath($item) {
    $path = Expand-Path $item.path
    $procs = @(Get-WmiObject Win32_Process | Where-Object { $_.ExecutablePath -eq $path })
    if ($procs.Count -eq 0) { Write-Log "$($item.name) 未在執行，跳過。"; return }
    foreach ($pr in $procs) {
        Write-Log "$($item.name)（PID $($pr.ProcessId)）關閉中..."
        taskkill /PID $pr.ProcessId | Out-Null
        if (Wait-ProcessExit $pr.ProcessId 60) {
            Write-Log "$($item.name) 已關閉。"
        } else {
            Write-Log "警告：$($item.name) 60 秒後仍在執行。"
        }
    }
}

function Invoke-CloseAll($cfg) {
    Write-Log '===== 開始關閉 ====='
    $items = @($cfg.items)
    [array]::Reverse($items)
    $mcRemaining = @($items | Where-Object { $_.type -eq 'MultiCharts' }).Count
    foreach ($item in $items) {
        if ($script:CancelRun) { Write-Log '已停止，後續項目不執行。'; break }
        switch ($item.type) {
            'MultiCharts' {
                if ($mcRemaining -gt 0) {
                    [void](Close-OneMultiCharts ($mcRemaining -eq 1))
                    $mcRemaining--
                }
            }
            'Touchance' { Close-Touchance $item }
            default     { Close-ByPath $item }
        }
    }
    Write-Log '===== 關閉完成 ====='
}

# ---------- 排程工作（用 schtasks.exe，Win7 也可用） ----------
function Get-TaskStatus([string]$name) {
    $null = schtasks.exe /Query /TN $name 2>$null
    return ($LASTEXITCODE -eq 0)
}

function Add-StartupTask($cfg) {
    $delay = [int]$cfg.startupDelaySec
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $script = Join-Path $AppDir 'TradingAutoSwitch.ps1'
    Register-TaskCompat $TaskOpen ('-ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $script + '" -Mode Open') 'Logon' '' $delay
    Write-Log "已加入開機工作：登入後延遲 $delay 秒自動開啟。"
}

function Add-PeriodicTask($cfg) {
    $script = Join-Path $AppDir 'TradingAutoSwitch.ps1'
    $boundary = (Get-Date -Format 'yyyy-MM-dd') + 'T' + ([DateTime]::Parse($cfg.openTime).ToString('HH:mm:ss'))
    $days = @()
    if ($cfg.openDays) { $days = @([string]$cfg.openDays -split ',' | Where-Object { $_ -ne '' }) }
    if ($days.Count -eq 0 -or $days.Count -ge 7) {
        Register-TaskCompat $TaskPeriodic ('-ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $script + '" -Mode Open') 'Daily' $boundary 0 0
    } else {
        $mask = 0
        foreach ($d in $days) { $mask = $mask -bor [int][Math]::Pow(2, [int]$d) }
        Register-TaskCompat $TaskPeriodic ('-ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $script + '" -Mode Open') 'Weekly' $boundary 0 $mask
    }
    Write-Log "已加入定時開啟：$($cfg.openTime)（星期設定：$($cfg.openDays)，0=日 6=六），程式已開會跳過、沒開才開。"
}

function Add-CloseTask($cfg) {
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $script = Join-Path $AppDir 'TradingAutoSwitch.ps1'
    $boundary = (Get-Date -Format 'yyyy-MM-dd') + 'T' + ([DateTime]::Parse($cfg.closeTime).ToString('HH:mm:ss'))
    $days = @()
    if ($cfg.closeDays) { $days = @([string]$cfg.closeDays -split ',' | Where-Object { $_ -ne '' }) }
    if ($days.Count -eq 0 -or $days.Count -ge 7) {
        Register-TaskCompat $TaskClose ('-ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $script + '" -Mode ScheduledClose') 'Daily' $boundary 0 0
    } else {
        $mask = 0
        foreach ($d in $days) { $mask = $mask -bor [int][Math]::Pow(2, [int]$d) }
        Register-TaskCompat $TaskClose ('-ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $script + '" -Mode ScheduledClose') 'Weekly' $boundary 0 $mask
    }
    $rb = ''
    if ($cfg.rebootAfterClose) { $rb = '，關閉後重新開機' }
    Write-Log "已加入定時關閉：$($cfg.closeTime)$rb（星期設定：$($cfg.closeDays)，0=日 6=六）。"
}

function Remove-TaskByName([string]$name) {
    if (Get-TaskStatus $name) {
        $null = schtasks.exe /Delete /TN $name /F 2>$null
        Write-Log "已移除排程：$name"
    } else {
        Write-Log "排程不存在，無需移除：$name"
    }
}

# ---------- 非 GUI 模式 ----------
if ($Mode -ne 'GUI') {
    $cfg = Load-Config
    Ensure-DesktopShortcut
    $guiRunning = Get-WmiObject Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue |
        Where-Object { $_.CommandLine -like '*TradingAutoSwitch.ps1*Mode GUI*' } | Select-Object -First 1
    if ($guiRunning) {
        if ($Mode -eq 'Open') { Invoke-OpenAll $cfg }
        elseif ($Mode -eq 'Close') { Invoke-CloseAll $cfg }
        elseif ($Mode -eq 'ScheduledClose') {
            Invoke-CloseAll $cfg
            if ($cfg.rebootAfterClose) {
                $cd = [int]$cfg.rebootCountdownSec
                Write-Log "關閉完成，$cd 秒後重新開機（可用 shutdown /a 取消）。"
                shutdown.exe /r /t $cd /c 'C哥交易程式：定時關閉完成，即將重新開機。取消請執行 shutdown /a'
            }
        }
        exit
    }
    $logForm = New-Object System.Windows.Forms.Form
    $logForm.Text = 'C哥的程式交易 - 執行紀錄'
    $logForm.Size = New-Object System.Drawing.Size(900, 560)
    $logForm.StartPosition = 'CenterScreen'
    $script:LogBox = New-Object System.Windows.Forms.TextBox
    $script:LogBox.Multiline = $true
    $script:LogBox.ReadOnly = $true
    $script:LogBox.ScrollBars = 'Vertical'
    $script:LogBox.Dock = 'Fill'
    $script:LogBox.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 10)
    $logForm.Controls.Add($script:LogBox)
    $logForm.Show()
    [System.Windows.Forms.Application]::DoEvents()
    if ($Mode -eq 'Open') { Invoke-OpenAll $cfg }
    elseif ($Mode -eq 'Close') { Invoke-CloseAll $cfg }
    elseif ($Mode -eq 'ScheduledClose') {
        Invoke-CloseAll $cfg
        if ($cfg.rebootAfterClose) {
            $cd = [int]$cfg.rebootCountdownSec
            Write-Log "關閉完成，$cd 秒後重新開機（可用 shutdown /a 取消）。"
            shutdown.exe /r /t $cd /c 'C哥交易程式：定時關閉完成，即將重新開機。取消請執行 shutdown /a'
        }
    }
    Write-Log '執行結束，60 秒後自動關閉此視窗。'
    for ($i = 0; $i -lt 60; $i++) { Start-Sleep -Seconds 1; [System.Windows.Forms.Application]::DoEvents() }
    $logForm.Close()
    exit
}

# ---------- GUI ----------
$cfg = Load-Config
Ensure-DesktopShortcut

$DeepBlue = [System.Drawing.Color]::FromArgb(10, 23, 51)
$RoyalBlue = [System.Drawing.Color]::FromArgb(31, 92, 168)
$Teal = [System.Drawing.Color]::FromArgb(43, 179, 154)
$LightBg = [System.Drawing.Color]::FromArgb(240, 245, 250)

$form = New-Object System.Windows.Forms.Form
$form.Text = 'C哥的程式交易 - 交易程式自動開關'
$form.Size = New-Object System.Drawing.Size(980, 720)
$form.StartPosition = 'CenterScreen'
$form.BackColor = $LightBg
$form.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 10)
$icoPath = Join-Path $AppDir 'app_monitor.ico'
if (Test-Path -LiteralPath $icoPath) { try { $form.Icon = New-Object System.Drawing.Icon($icoPath) } catch {} }

# 頁首
$header = New-Object System.Windows.Forms.Panel
$header.Dock = 'Top'
$header.Height = 72
$header.BackColor = $DeepBlue
$form.Controls.Add($header)

$logoPath = Join-Path $AppDir 'logo.png'
if (Test-Path -LiteralPath $logoPath) {
    $pic = New-Object System.Windows.Forms.PictureBox
    $pic.Image = [System.Drawing.Image]::FromFile($logoPath)
    $pic.SizeMode = 'Zoom'
    $pic.Size = New-Object System.Drawing.Size(180, 60)
    $pic.Location = New-Object System.Drawing.Point(14, 6)
    $header.Controls.Add($pic)
}
$title = New-Object System.Windows.Forms.Label
$title.Text = "Brother C's  交易程式自動開關"
$title.ForeColor = [System.Drawing.Color]::White
$title.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 16, [System.Drawing.FontStyle]::Bold)
$title.Location = New-Object System.Drawing.Point(208, 10)
$title.AutoSize = $true
$header.Controls.Add($title)
$subtitle = New-Object System.Windows.Forms.Label
$subtitle.Text = 'Quantitative Trading · 每台電腦一份設定，中文路徑可正常顯示'
$subtitle.ForeColor = $Teal
$subtitle.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 10)
$subtitle.Location = New-Object System.Drawing.Point(210, 42)
$subtitle.AutoSize = $true
$header.Controls.Add($subtitle)

# 頁首右側連結圖示（v22）：方格圖形、不顯示連結文字；滑鼠移上去半浮（上移 3px）＋手指游標＋提示，點按開啟瀏覽器
$tip = New-Object System.Windows.Forms.ToolTip
function Add-HeaderIcon($file, $x, $url, $tipText) {
    $iconPath = Join-Path $AppDir $file
    if (-not (Test-Path -LiteralPath $iconPath)) { return }
    $pb = New-Object System.Windows.Forms.PictureBox
    $pb.Image = [System.Drawing.Image]::FromFile($iconPath)
    $pb.SizeMode = 'Zoom'
    $pb.Size = New-Object System.Drawing.Size(44, 44)
    $pb.Location = New-Object System.Drawing.Point($x, 14)
    $pb.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $pb.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pb.BackColor = [System.Drawing.Color]::Transparent
    $tip.SetToolTip($pb, $tipText)
    $pb.Add_MouseEnter({ param($s2, $e2) $s2.Location = New-Object System.Drawing.Point($s2.Location.X, ($s2.Location.Y - 3)) })
    $pb.Add_MouseLeave({ param($s2, $e2) $s2.Location = New-Object System.Drawing.Point($s2.Location.X, ($s2.Location.Y + 3)) })
    $pb.Tag = $url
    $pb.Add_Click({ param($s2, $e2) Start-Process $s2.Tag })
    $header.Controls.Add($pb)
}
Add-HeaderIcon 'icon_web.png' 788 'https://cf995.tw/' '官網連結 https://cf995.tw/'
Add-HeaderIcon 'icon_fb.png' 842 'https://www.facebook.com/cf995cf995' 'Facebook https://www.facebook.com/cf995cf995'
Add-HeaderIcon 'icon_line.png' 896 'https://lin.ee/RhE1c5C' '@cf995'

# ---------- 版本與更新（v1 起，GitHub 公開 repo 提供 version.json 與更新檔） ----------
$AppVersion = 'v1'
$AppVersionNum = 1
$UpdateBase = 'https://raw.githubusercontent.com/softpoal/-cf995-trading-autoswitch/main'
$script:RemoteInfo = $null
$EmbeddedChangelog = @(
    'v1　2026-12-28（目前使用中）',
    '・正式版 v1：開啟／關閉邏輯定版'
)

function Get-RemoteVersionInfo {
    try { [Net.ServicePointManager]::SecurityProtocol = [Enum]::ToObject([Net.SecurityProtocolType], 3072) } catch {}
    $wc = New-Object System.Net.WebClient
    $wc.Encoding = [System.Text.Encoding]::UTF8
    $wc.Headers.Add('User-Agent', 'CF995-TradingAutoSwitch')
    $json = $wc.DownloadString($UpdateBase + '/version.json?t=' + (Get-Date -Format 'yyyyMMddHHmmss'))
    return (ConvertFrom-JsonCompat $json)
}

function Get-FileSha256([string]$path) {
    $sha = New-Object System.Security.Cryptography.SHA256Managed
    $fs = [System.IO.File]::OpenRead($path)
    try { $hash = $sha.ComputeHash($fs) } finally { $fs.Close() }
    return (($hash | ForEach-Object { $_.ToString('x2') }) -join '')
}

function Invoke-OneClickUpdate($info, $statusLabel) {
    $tmpDir = Join-Path $AppDir ('update_tmp_' + (Get-Date -Format 'yyyyMMddHHmmss'))
    if (Test-Path -LiteralPath $tmpDir) { Remove-Item -LiteralPath $tmpDir -Recurse -Force }
    [void](New-Item -ItemType Directory -Path $tmpDir)
    try { [Net.ServicePointManager]::SecurityProtocol = [Enum]::ToObject([Net.SecurityProtocolType], 3072) } catch {}
    $wc = New-Object System.Net.WebClient
    $wc.Headers.Add('User-Agent', 'CF995-TradingAutoSwitch')
    $dlBase = $UpdateBase
    if ($info.basePath) { $dlBase = $UpdateBase + '/' + $info.basePath }
    Write-Log ('開始下載更新 ' + $info.version + '，來源 ' + $dlBase)
    foreach ($f in @($info.files)) {
        Write-Log ('下載更新檔：' + $f.name)
        $statusLabel.Text = '下載中：' + $f.name
        [System.Windows.Forms.Application]::DoEvents()
        $dest = Join-Path $tmpDir $f.name
        if ($f.b64) {
            $b64text = $wc.DownloadString($dlBase + '/' + $f.b64)
            [System.IO.File]::WriteAllBytes($dest, [Convert]::FromBase64String($b64text))
        } else {
            $wc.DownloadFile($dlBase + '/' + $f.name + '?t=' + (Get-Date -Format 'yyyyMMddHHmmss'), $dest)
        }
        $tryCount = 0
        while ((Get-FileSha256 $dest) -ne ([string]$f.sha256).ToLower()) {
            $tryCount++
            if ($tryCount -gt 3) { throw ('檔案校驗失敗：' + $f.name) }
            Write-Log ('校驗不符，重新下載：' + $f.name)
            Start-Sleep -Seconds 5
            $wc.DownloadFile($dlBase + '/' + $f.name + '?t=' + (Get-Date -Format 'yyyyMMddHHmmss'), $dest)
        }
        Write-Log ('更新檔下載完成：' + $f.name)
    }
    $backupDir = Join-Path $AppDir ('backup_' + $AppVersion + '_to_' + $info.version + '_' + (Get-Date -Format 'yyyyMMddHHmmss'))
    [void](New-Item -ItemType Directory -Path $backupDir)
    foreach ($f in @($info.files)) {
        $cur = Join-Path $AppDir $f.name
        if (Test-Path -LiteralPath $cur) { Copy-Item -LiteralPath $cur -Destination (Join-Path $backupDir $f.name) -Force }
    }
    # 由外部程序等本程式關閉後再覆蓋，避免圖示等檔案被占用無法更新
    $applyPath = Join-Path $tmpDir 'apply_update.ps1'
    $applyLines = @(
        'param([int]$WaitPid, [string]$AppDir, [string]$TmpDir)',
        'try { Wait-Process -Id $WaitPid -Timeout 5 -ErrorAction SilentlyContinue } catch {}',
        'try { Stop-Process -Id $WaitPid -Force -ErrorAction SilentlyContinue } catch {}',
        'Start-Sleep -Seconds 1',
        'foreach ($file in (Get-ChildItem -LiteralPath $TmpDir)) {',
        '    if ($file.Name -eq ''apply_update.ps1'') { continue }',
        '    Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $AppDir $file.Name) -Force',
        '}',
        '$ps = Join-Path $env:SystemRoot ''System32\WindowsPowerShell\v1.0\powershell.exe''',
        '$scriptPath = Join-Path $AppDir ''TradingAutoSwitch.ps1''',
        'Start-Process -FilePath $ps -ArgumentList (''-STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "'' + $scriptPath + ''" -Mode GUI'') -WorkingDirectory $AppDir',
        'Remove-Item -LiteralPath $TmpDir -Recurse -Force -ErrorAction SilentlyContinue'
    )
    [System.IO.File]::WriteAllLines($applyPath, $applyLines, (New-Object System.Text.UTF8Encoding($true)))
    $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $applyArgs = '-STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $applyPath + '" -WaitPid ' + $PID + ' -AppDir "' + $AppDir + '" -TmpDir "' + $tmpDir + '"'
    Start-Process -FilePath $psExe -ArgumentList $applyArgs -WorkingDirectory $AppDir -WindowStyle Hidden
    Write-Log ('已下載更新 ' + $info.version + '，重開後套用，舊版備份在 ' + $backupDir)
}

function Show-Changelog {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = '更新紀錄'
    $dlg.ClientSize = New-Object System.Drawing.Size(644, 560)
    $dlg.FormBorderStyle = 'Sizable'
    $dlg.MinimumSize = New-Object System.Drawing.Size(560, 520)
    $dlg.StartPosition = 'CenterParent'
    $dlg.BackColor = $LightBg
    $dlg.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 10)
    $head = New-Object System.Windows.Forms.Panel
    $head.Dock = 'Top'; $head.Height = 52; $head.BackColor = $DeepBlue
    $dlg.Controls.Add($head)
    $ht = New-Object System.Windows.Forms.Label
    $ht.Text = '更新紀錄'; $ht.ForeColor = [System.Drawing.Color]::White
    $ht.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 15, [System.Drawing.FontStyle]::Bold)
    $ht.Location = New-Object System.Drawing.Point(20, 12); $ht.AutoSize = $true
    $head.Controls.Add($ht)
    $hv = New-Object System.Windows.Forms.Label
    $hv.Text = '目前版本 ' + $AppVersion; $hv.ForeColor = [System.Drawing.Color]::FromArgb(120, 220, 200)
    $hv.Location = New-Object System.Drawing.Point(500, 16); $hv.AutoSize = $true
    $hv.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $head.Controls.Add($hv)
    $box = New-Object System.Windows.Forms.TextBox
    $box.Multiline = $true; $box.ReadOnly = $true
    $box.ScrollBars = 'Vertical'
    $box.BackColor = [System.Drawing.Color]::White
    $box.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 11)
    $box.Location = New-Object System.Drawing.Point(20, 68)
    $box.Size = New-Object System.Drawing.Size(604, 330)
    $box.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $box.Text = ($EmbeddedChangelog -join "`r`n")
    $dlg.Controls.Add($box)
    $status = New-Object System.Windows.Forms.Label
    $status.Location = New-Object System.Drawing.Point(260, 440)
    $status.Size = New-Object System.Drawing.Size(604, 24)
    $status.ForeColor = $RoyalBlue
    $status.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
    $dlg.Controls.Add($status)
    $lblVerSel = New-Object System.Windows.Forms.Label
    $lblVerSel.Text = '選取版本：'
    $lblVerSel.Location = New-Object System.Drawing.Point(20, 440)
    $lblVerSel.AutoSize = $true
    $lblVerSel.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
    $dlg.Controls.Add($lblVerSel)
    $cmbVersion = New-Object System.Windows.Forms.ComboBox
    $cmbVersion.DropDownStyle = 'DropDownList'
    $cmbVersion.Location = New-Object System.Drawing.Point(100, 436)
    $cmbVersion.Size = New-Object System.Drawing.Size(140, 28)
    $cmbVersion.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
    $dlg.Controls.Add($cmbVersion)
    $btnCheck = New-Object System.Windows.Forms.Button
    $btnCheck.Text = '檢查更新'
    $btnCheck.Size = New-Object System.Drawing.Size(150, 42)
    $btnCheck.Location = New-Object System.Drawing.Point(20, 466)
    $btnCheck.FlatStyle = 'Flat'; $btnCheck.BackColor = [System.Drawing.Color]::White; $btnCheck.ForeColor = $DeepBlue
    $btnCheck.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 12, [System.Drawing.FontStyle]::Bold)
    $btnCheck.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
    $dlg.Controls.Add($btnCheck)
    $btnUpdate = New-Object System.Windows.Forms.Button
    $btnUpdate.Text = '一鍵更新'
    $btnUpdate.Size = New-Object System.Drawing.Size(150, 42)
    $btnUpdate.Location = New-Object System.Drawing.Point(180, 466)
    $btnUpdate.FlatStyle = 'Flat'; $btnUpdate.BackColor = $Teal; $btnUpdate.ForeColor = [System.Drawing.Color]::White
    $btnUpdate.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 12, [System.Drawing.FontStyle]::Bold)
    $btnUpdate.Enabled = $false
    $btnUpdate.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
    $dlg.Controls.Add($btnUpdate)
    $btnRollback = New-Object System.Windows.Forms.Button
    $btnRollback.Text = '返回上一版'
    $btnRollback.Size = New-Object System.Drawing.Size(150, 42)
    $btnRollback.Location = New-Object System.Drawing.Point(340, 466)
    $btnRollback.FlatStyle = 'Flat'; $btnRollback.BackColor = [System.Drawing.Color]::White; $btnRollback.ForeColor = $DeepBlue
    $btnRollback.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 12, [System.Drawing.FontStyle]::Bold)
    $btnRollback.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
    $dlg.Controls.Add($btnRollback)
    $btnRollback.Add_Click({
        $backups = @(Get-ChildItem -LiteralPath $AppDir -Directory -Filter 'backup_*' -ErrorAction SilentlyContinue | Sort-Object Name -Descending)
        if ($backups.Count -eq 0) {
            $status.Text = '沒有上一版備份，無法返回。'
            return
        }
        $backupDir = $backups[0].FullName
        $r = [System.Windows.Forms.MessageBox]::Show(('確定返回上一版？將還原備份 ' + $backups[0].Name + '，設定保留，程式會自動重開。'), '返回上一版', 'YesNo')
        if ($r -ne 'Yes') { return }
        $tmpDir = Join-Path $AppDir ('update_tmp_' + (Get-Date -Format 'yyyyMMddHHmmss'))
        if (Test-Path -LiteralPath $tmpDir) { Remove-Item -LiteralPath $tmpDir -Recurse -Force }
        [void](New-Item -ItemType Directory -Path $tmpDir)
        foreach ($file in (Get-ChildItem -LiteralPath $backupDir -File)) {
            Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $tmpDir $file.Name) -Force
        }
        $applyPath = Join-Path $tmpDir 'apply_update.ps1'
        $applyLines = @(
            'param([int]$WaitPid, [string]$AppDir, [string]$TmpDir)',
            'try { Wait-Process -Id $WaitPid -Timeout 5 -ErrorAction SilentlyContinue } catch {}',
            'try { Stop-Process -Id $WaitPid -Force -ErrorAction SilentlyContinue } catch {}',
            'Start-Sleep -Seconds 1',
            'foreach ($file in (Get-ChildItem -LiteralPath $TmpDir)) {',
            '    if ($file.Name -eq ''apply_update.ps1'') { continue }',
            '    Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $AppDir $file.Name) -Force',
            '}',
            '$ps = Join-Path $env:SystemRoot ''System32\WindowsPowerShell\v1.0\powershell.exe''',
            '$scriptPath = Join-Path $AppDir ''TradingAutoSwitch.ps1''',
            'Start-Process -FilePath $ps -ArgumentList (''-STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "'' + $scriptPath + ''" -Mode GUI'') -WorkingDirectory $AppDir',
            'Remove-Item -LiteralPath $TmpDir -Recurse -Force -ErrorAction SilentlyContinue'
        )
        [System.IO.File]::WriteAllLines($applyPath, $applyLines, (New-Object System.Text.UTF8Encoding($true)))
        $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $applyArgs = '-STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $applyPath + '" -WaitPid ' + $PID + ' -AppDir "' + $AppDir + '" -TmpDir "' + $tmpDir + '"'
        Start-Process -FilePath $psExe -ArgumentList $applyArgs -WorkingDirectory $AppDir -WindowStyle Hidden
        Write-Log ('返回上一版，還原備份 ' + $backupDir)
        $dlg.Close()
        $form.Close()
        [System.Environment]::Exit(0)
    })
    $cmbVersion.Add_SelectedIndexChanged({
        $sel = [string]$cmbVersion.SelectedItem
        if ($sel -and $sel -ne $AppVersion) {
            $btnUpdate.Text = '一鍵更新到 ' + $sel
            $btnUpdate.Enabled = $true
        }
    })
    $btnCheck.Add_Click({
        $status.Text = '檢查中...'
        [System.Windows.Forms.Application]::DoEvents()
        try {
            $info = Get-RemoteVersionInfo
            $script:RemoteInfo = $info
            $lines = @()
            foreach ($h in @($info.history)) {
                $tag = ''
                if ([int]$h.versionNum -eq $AppVersionNum) { $tag = '（目前使用中）' }
                if ([int]$h.versionNum -gt $AppVersionNum) { $tag = '（新版本）' }
                $lines += ($h.version + '　' + $h.date + $tag)
                foreach ($n in @($h.notes)) { $lines += ('・' + $n) }
                $lines += ''
            }
            $box.Text = ($lines -join "`r`n")
            $cmbVersion.Items.Clear()
            foreach ($h in @($info.history)) { [void]$cmbVersion.Items.Add([string]$h.version) }
            if ($cmbVersion.Items.Count -gt 0) { $cmbVersion.SelectedIndex = 0 }
            if ([int]$info.versionNum -gt $AppVersionNum) {
                $status.Text = '有新版本 ' + $info.version + '，可按一鍵更新。'
                $btnUpdate.Text = '一鍵更新到 ' + $info.version
                $btnUpdate.Enabled = $true
            } else {
                $status.Text = '目前已是最新版本。'
                $btnUpdate.Enabled = $false
            }
        } catch {
            $status.Text = '檢查失敗，請確認網路後再試。'
            Write-Log ('檢查更新失敗：' + $_.Exception.Message)
        }
    })
    $btnUpdate.Add_Click({
        if (-not $script:RemoteInfo) { return }
        $sel = [string]$cmbVersion.SelectedItem
        if ($sel -and $sel -ne [string]$script:RemoteInfo.version) {
            try {
                $wc2 = New-Object System.Net.WebClient
                $wc2.Encoding = [System.Text.Encoding]::UTF8
                $wc2.Headers.Add('User-Agent', 'CF995-TradingAutoSwitch')
                $selInfo = ConvertFrom-JsonCompat ($wc2.DownloadString($UpdateBase + '/versions/' + $sel + '/version.json?t=' + (Get-Date -Format 'yyyyMMddHHmmss')))
                $script:RemoteInfo = $selInfo
            } catch {
                $status.Text = '選取的版本無法下載：' + $_.Exception.Message
                return
            }
        }
        $r = [System.Windows.Forms.MessageBox]::Show(('確定更新到 ' + $script:RemoteInfo.version + '？設定會保留，更新後程式會自動重開。'), '一鍵更新', 'YesNo')
        if ($r -ne 'Yes') { return }
        $btnCheck.Enabled = $false; $btnUpdate.Enabled = $false
        try {
            Invoke-OneClickUpdate $script:RemoteInfo $status
            $status.Text = '更新下載完成，程式即將重開套用...'
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Seconds 1
            $dlg.Close()
            $form.Close()
            [System.Environment]::Exit(0)
        } catch {
            $status.Text = '更新失敗：' + $_.Exception.Message
            Write-Log ('一鍵更新失敗：' + $_.Exception.Message)
            $btnCheck.Enabled = $true; $btnUpdate.Enabled = $true
        }
    })
    $dlg.Add_Shown({ $btnCheck.PerformClick() })
    [void]$dlg.ShowDialog()
}

$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Dock = 'Fill'
$form.Controls.Add($tabs)

# 分頁一：程式設定
$tab1 = New-Object System.Windows.Forms.TabPage
$tab1.Text = '① 程式設定'
$tab1.BackColor = $LightBg
$tab1.AutoScroll = $true
$tabs.TabPages.Add($tab1)

$grid = New-Object System.Windows.Forms.DataGridView
$grid.Dock = 'Top'
$grid.Height = 300
$grid.AllowUserToAddRows = $false
$grid.RowHeadersVisible = $false
$grid.AutoSizeColumnsMode = 'Fill'
$grid.BackgroundColor = [System.Drawing.Color]::White
$grid.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 10)

$colName = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$colName.HeaderText = '名稱'; $colName.Name = 'name'; $colName.FillWeight = 16
$colType = New-Object System.Windows.Forms.DataGridViewComboBoxColumn
$colType.HeaderText = '類型'; $colType.Name = 'type'; $colType.FillWeight = 16
[void]$colType.Items.AddRange(@('績效管理','Touchance','MultiCharts','一般程式'))
$colPath = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$colPath.HeaderText = '路徑（.exe 或 .mcd）'; $colPath.Name = 'path'; $colPath.FillWeight = 52
$colProc = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$colProc.HeaderText = '程序名稱'; $colProc.Name = 'process'; $colProc.FillWeight = 16
$colWait = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$colWait.HeaderText = '等穩定後(秒)'; $colWait.Name = 'waitSec'; $colWait.FillWeight = 13
$colYes = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
$colYes.HeaderText = '自動按是'; $colYes.Name = 'autoYes'; $colYes.FillWeight = 11
foreach ($c in @($colName, $colType, $colPath, $colProc, $colWait, $colYes)) { [void]$grid.Columns.Add($c) }
$tab1.Controls.Add($grid)

foreach ($item in @($cfg.items)) {
    [void]$grid.Rows.Add($item.name, $item.type, $item.path, $item.process, [int]$item.waitSec, [bool]$item.autoYes)
}

$btnPanel = New-Object System.Windows.Forms.FlowLayoutPanel
$btnPanel.Dock = 'Top'
$btnPanel.Height = 44
$btnPanel.Padding = New-Object System.Windows.Forms.Padding(6)
$tab1.Controls.Add($btnPanel)

function New-Button([string]$text, [int]$w = 120) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $text
    $b.Width = $w
    $b.Height = 32
    $b.FlatStyle = 'Flat'
    $b.BackColor = [System.Drawing.Color]::White
    $b.ForeColor = $DeepBlue
    return $b
}

$btnAdd = New-Button '＋ 新增程式'
$btnAdd.Add_Click({
    [void]$grid.Rows.Add('新程式', '一般程式', '', '', 0, $false)
})
$btnPanel.Controls.Add($btnAdd)

$btnBrowse = New-Button '瀏覽檔案…'
$btnBrowse.Add_Click({
    if ($grid.CurrentRow) {
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Filter = '程式或工作底稿 (*.exe;*.mcd)|*.exe;*.mcd|所有檔案 (*.*)|*.*'
        $dlg.AutoUpgradeEnabled = $false
        $dlg.InitialDirectory = [Environment]::GetFolderPath('Desktop')
        if ($dlg.ShowDialog($form) -eq 'OK') {
            $grid.CurrentRow.Cells['path'].Value = $dlg.FileName
            if (-not $grid.CurrentRow.Cells['name'].Value -or $grid.CurrentRow.Cells['name'].Value -eq '新程式') {
                $grid.CurrentRow.Cells['name'].Value = [IO.Path]::GetFileNameWithoutExtension($dlg.FileName)
            }
        }
    }
})
$btnPanel.Controls.Add($btnBrowse)

$btnUp = New-Button '上移' 80
$btnUp.Add_Click({
    $i = $grid.CurrentRow.Index
    if ($i -gt 0) {
        $vals = @($grid.Rows[$i].Cells | ForEach-Object { $_.Value })
        $grid.Rows.RemoveAt($i)
        $grid.Rows.Insert($i - 1, $vals)
        $grid.CurrentCell = $grid.Rows[$i - 1].Cells[0]
    }
})
$btnPanel.Controls.Add($btnUp)

$btnDown = New-Button '下移' 80
$btnDown.Add_Click({
    $i = $grid.CurrentRow.Index
    if ($i -ge 0 -and $i -lt $grid.Rows.Count - 1) {
        $vals = @($grid.Rows[$i].Cells | ForEach-Object { $_.Value })
        $grid.Rows.RemoveAt($i)
        $grid.Rows.Insert($i + 1, $vals)
        $grid.CurrentCell = $grid.Rows[$i + 1].Cells[0]
    }
})
$btnPanel.Controls.Add($btnDown)

$btnDel = New-Button '刪除' 80
$btnDel.Add_Click({
    if ($grid.CurrentRow) { $grid.Rows.Remove($grid.CurrentRow) }
})
$btnPanel.Controls.Add($btnDel)

$optPanel = New-Object System.Windows.Forms.Panel
$optPanel.Dock = 'Top'
$optPanel.Height = 110
$tab1.Controls.Add($optPanel)

$chkPrewarm = New-Object System.Windows.Forms.CheckBox
$chkPrewarm.Text = '開啟前先預熱 MultiCharts（先開一次再關）'
$chkPrewarm.Checked = [bool]$cfg.prewarm
$chkPrewarm.Location = New-Object System.Drawing.Point(12, 10)
$chkPrewarm.AutoSize = $true
$optPanel.Controls.Add($chkPrewarm)

$lblMc = New-Object System.Windows.Forms.Label
$lblMc.Text = 'MultiCharts 主程式：'
$lblMc.Location = New-Object System.Drawing.Point(12, 44)
$lblMc.AutoSize = $true
$optPanel.Controls.Add($lblMc)
$txtMcExe = New-Object System.Windows.Forms.TextBox
$txtMcExe.Text = $cfg.mcExe
$txtMcExe.Location = New-Object System.Drawing.Point(160, 40)
$txtMcExe.Width = 620
$optPanel.Controls.Add($txtMcExe)
$btnMcBrowse = New-Button '瀏覽…' 90
$btnMcBrowse.Location = New-Object System.Drawing.Point(790, 38)
$btnMcBrowse.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Filter = 'MultiCharts (*.exe)|*.exe'
    $dlg.AutoUpgradeEnabled = $false
    $dlg.InitialDirectory = [Environment]::GetFolderPath('Desktop')
    if ($dlg.ShowDialog($form) -eq 'OK') { $txtMcExe.Text = $dlg.FileName }
})
$optPanel.Controls.Add($btnMcBrowse)

$lblFinal = New-Object System.Windows.Forms.Label
$lblFinal.Text = '全部開完後再等（秒）：'
$lblFinal.Location = New-Object System.Drawing.Point(12, 80)
$lblFinal.AutoSize = $true
$optPanel.Controls.Add($lblFinal)
$numFinal = New-Object System.Windows.Forms.NumericUpDown
$numFinal.Minimum = 0; $numFinal.Maximum = 3600
$numFinal.Value = [Math]::Max(0, [Math]::Min(3600, [int]$cfg.finalWaitSec))
$numFinal.Location = New-Object System.Drawing.Point(190, 76)
$numFinal.Width = 90
$optPanel.Controls.Add($numFinal)

# 分頁二：開機／定時
$tab2 = New-Object System.Windows.Forms.TabPage
$tab2.Text = '② 開機／定時'
$tab2.BackColor = $LightBg
$tab2.AutoScroll = $true
$tabs.TabPages.Add($tab2)

$y = 24
$lblStart = New-Object System.Windows.Forms.Label
$lblStart.Text = '開機自動開啟'
$lblStart.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 13, [System.Drawing.FontStyle]::Bold)
$lblStart.ForeColor = $RoyalBlue
$lblStart.Location = New-Object System.Drawing.Point(24, $y); $lblStart.AutoSize = $true
$tab2.Controls.Add($lblStart); $y += 40

$lblDelay = New-Object System.Windows.Forms.Label
$lblDelay.Text = '登入後延遲（秒）：'
$lblDelay.Location = New-Object System.Drawing.Point(24, $y); $lblDelay.AutoSize = $true
$tab2.Controls.Add($lblDelay)
$numDelay = New-Object System.Windows.Forms.NumericUpDown
$numDelay.Minimum = 0; $numDelay.Maximum = 3600
$numDelay.Value = [Math]::Max(0, [Math]::Min(3600, [int]$cfg.startupDelaySec))
$numDelay.Location = New-Object System.Drawing.Point(180, ($y - 3)); $numDelay.Width = 90
$tab2.Controls.Add($numDelay); $y += 44

$btnAddStart = New-Button '一鍵加入開機工作' 190
$btnAddStart.Location = New-Object System.Drawing.Point(24, $y)
$tab2.Controls.Add($btnAddStart)
$btnRemoveStart = New-Button '移除開機自動開啟' 190
$btnRemoveStart.Location = New-Object System.Drawing.Point(228, $y)
$tab2.Controls.Add($btnRemoveStart)
$lblStartStatus = New-Object System.Windows.Forms.Label
$lblStartStatus.Location = New-Object System.Drawing.Point(432, ($y + 6)); $lblStartStatus.AutoSize = $true
$tab2.Controls.Add($lblStartStatus); $y += 64

$lblPeriodic = New-Object System.Windows.Forms.Label
$lblPeriodic.Text = '定時開啟程式（固定時間檢查，沒開才開）'
$lblPeriodic.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 13, [System.Drawing.FontStyle]::Bold)
$lblPeriodic.ForeColor = $RoyalBlue
$lblPeriodic.Location = New-Object System.Drawing.Point(24, $y); $lblPeriodic.AutoSize = $true
$tab2.Controls.Add($lblPeriodic); $y += 40

$lblOpenTime = New-Object System.Windows.Forms.Label
$lblOpenTime.Text = '開啟時間（HH:mm）：'
$lblOpenTime.Location = New-Object System.Drawing.Point(24, $y); $lblOpenTime.AutoSize = $true
$tab2.Controls.Add($lblOpenTime)
$txtOpenTime = New-Object System.Windows.Forms.TextBox
$txtOpenTime.Text = '08:20'
if ($cfg.openTime) { $txtOpenTime.Text = $cfg.openTime }
$txtOpenTime.Location = New-Object System.Drawing.Point(230, ($y - 3)); $txtOpenTime.Width = 90
$tab2.Controls.Add($txtOpenTime); $y += 40

$lblOpenDays = New-Object System.Windows.Forms.Label
$lblOpenDays.Text = '開啟星期：'
$lblOpenDays.Location = New-Object System.Drawing.Point(24, $y); $lblOpenDays.AutoSize = $true
$tab2.Controls.Add($lblOpenDays)
$dayNames = @('一','二','三','四','五','六','日')
$dayValues = @(1,2,3,4,5,6,0)
$script:chkOpenDays = @()
$selOpenDays = @('1','2','3','4','5')
if ($cfg.openDays) { $selOpenDays = @([string]$cfg.openDays -split ',') }
for ($di = 0; $di -lt 7; $di++) {
    $chk = New-Object System.Windows.Forms.CheckBox
    $chk.Text = '週' + $dayNames[$di]
    $chk.Tag = $dayValues[$di]
    $chk.Checked = (@($selOpenDays | Where-Object { $_ -eq [string]$dayValues[$di] }).Count -gt 0)
    $chk.Location = New-Object System.Drawing.Point((110 + $di * 70), $y)
    $chk.AutoSize = $true
    $tab2.Controls.Add($chk)
    $script:chkOpenDays += $chk
}
$y += 44

$btnAddPeriodic = New-Button '一鍵加入定時開啟' 190
$btnAddPeriodic.Location = New-Object System.Drawing.Point(24, $y)
$tab2.Controls.Add($btnAddPeriodic)
$btnRemovePeriodic = New-Button '移除定時開啟' 190
$btnRemovePeriodic.Location = New-Object System.Drawing.Point(228, $y)
$tab2.Controls.Add($btnRemovePeriodic)
$lblPeriodicStatus = New-Object System.Windows.Forms.Label
$lblPeriodicStatus.Location = New-Object System.Drawing.Point(432, ($y + 6)); $lblPeriodicStatus.AutoSize = $true
$tab2.Controls.Add($lblPeriodicStatus); $y += 64

$lblClose = New-Object System.Windows.Forms.Label
$lblClose.Text = '定時關閉程式／重新開機'
$lblClose.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 13, [System.Drawing.FontStyle]::Bold)
$lblClose.ForeColor = $RoyalBlue
$lblClose.Location = New-Object System.Drawing.Point(24, $y); $lblClose.AutoSize = $true
$tab2.Controls.Add($lblClose); $y += 40

$lblCloseTime = New-Object System.Windows.Forms.Label
$lblCloseTime.Text = '關閉時間（HH:mm）：'
$lblCloseTime.Location = New-Object System.Drawing.Point(24, $y); $lblCloseTime.AutoSize = $true
$tab2.Controls.Add($lblCloseTime)
$txtCloseTime = New-Object System.Windows.Forms.TextBox
$txtCloseTime.Text = $cfg.closeTime
$txtCloseTime.Location = New-Object System.Drawing.Point(230, ($y - 3)); $txtCloseTime.Width = 90
$tab2.Controls.Add($txtCloseTime); $y += 40

$lblCloseDays = New-Object System.Windows.Forms.Label
$lblCloseDays.Text = '關閉星期：'
$lblCloseDays.Location = New-Object System.Drawing.Point(24, $y); $lblCloseDays.AutoSize = $true
$tab2.Controls.Add($lblCloseDays)
$script:chkDays = @()
$dayNames = @('一','二','三','四','五','六','日')
$dayValues = @(1,2,3,4,5,6,0)
$selDays = @('1','2','3','4','5','6','0')
if ($cfg.closeDays) { $selDays = @([string]$cfg.closeDays -split ',') }
for ($di = 0; $di -lt 7; $di++) {
    $chk = New-Object System.Windows.Forms.CheckBox
    $chk.Text = '週' + $dayNames[$di]
    $chk.Tag = $dayValues[$di]
    $chk.Checked = (@($selDays | Where-Object { $_ -eq [string]$dayValues[$di] }).Count -gt 0)
    $chk.Location = New-Object System.Drawing.Point((110 + $di * 70), $y)
    $chk.AutoSize = $true
    $tab2.Controls.Add($chk)
    $script:chkDays += $chk
}
$y += 40

$chkReboot = New-Object System.Windows.Forms.CheckBox
$chkReboot.Text = '關閉程式完成後，重新開機'
$chkReboot.Checked = [bool]$cfg.rebootAfterClose
$chkReboot.Location = New-Object System.Drawing.Point(24, $y); $chkReboot.AutoSize = $true
$tab2.Controls.Add($chkReboot)
$lblCountdown = New-Object System.Windows.Forms.Label
$lblCountdown.Text = '重開機倒數（秒，可用 shutdown /a 取消）：'
$lblCountdown.Location = New-Object System.Drawing.Point(250, $y); $lblCountdown.AutoSize = $true
$tab2.Controls.Add($lblCountdown)
$numCountdown = New-Object System.Windows.Forms.NumericUpDown
$numCountdown.Minimum = 10; $numCountdown.Maximum = 3600
$numCountdown.Value = [Math]::Max(10, [Math]::Min(3600, [int]$cfg.rebootCountdownSec))
$numCountdown.Location = New-Object System.Drawing.Point(610, ($y - 3)); $numCountdown.Width = 90
$tab2.Controls.Add($numCountdown); $y += 48

$btnAddClose = New-Button '一鍵加入定時關閉' 190
$btnAddClose.Location = New-Object System.Drawing.Point(24, $y)
$tab2.Controls.Add($btnAddClose)
$btnRemoveClose = New-Button '移除定時關閉' 190
$btnRemoveClose.Location = New-Object System.Drawing.Point(228, $y)
$tab2.Controls.Add($btnRemoveClose)
$lblCloseStatus = New-Object System.Windows.Forms.Label
$lblCloseStatus.Location = New-Object System.Drawing.Point(432, ($y + 6)); $lblCloseStatus.AutoSize = $true
$tab2.Controls.Add($lblCloseStatus)

function Refresh-TaskStatus {
    $lblStartStatus.Text = if (Get-TaskStatus $TaskOpen) { '目前狀態：已加入 ✓' } else { '目前狀態：未加入' }
    $lblStartStatus.ForeColor = if (Get-TaskStatus $TaskOpen) { $Teal } else { [System.Drawing.Color]::Gray }
    $lblPeriodicStatus.Text = if (Get-TaskStatus $TaskPeriodic) { '目前狀態：已加入 ✓' } else { '目前狀態：未加入' }
    $lblPeriodicStatus.ForeColor = if (Get-TaskStatus $TaskPeriodic) { $Teal } else { [System.Drawing.Color]::Gray }
    $lblCloseStatus.Text = if (Get-TaskStatus $TaskClose) { '目前狀態：已加入 ✓' } else { '目前狀態：未加入' }
    $lblCloseStatus.ForeColor = if (Get-TaskStatus $TaskClose) { $Teal } else { [System.Drawing.Color]::Gray }
}

# 分頁三：執行紀錄
$tab3 = New-Object System.Windows.Forms.TabPage
$tab3.Text = '③ 執行紀錄'
$tab3.BackColor = $LightBg
$tabs.TabPages.Add($tab3)
$script:LogBox = New-Object System.Windows.Forms.TextBox
$script:LogBox.Multiline = $true
$script:LogBox.ReadOnly = $true
$script:LogBox.ScrollBars = 'Vertical'
$script:LogBox.Dock = 'Fill'
$script:LogBox.Font = New-Object System.Drawing.Font('Consolas', 10)
if (Test-Path -LiteralPath $LogPath) {
    $tail = @(Get-Content $LogPath -Encoding UTF8 -ErrorAction SilentlyContinue | Select-Object -Last 200)
    if ($tail) { $script:LogBox.Text = ($tail -join "`r`n") + "`r`n" }
}
$logTop = New-Object System.Windows.Forms.Panel
$logTop.Dock = 'Top'
$logTop.Height = 48
$logTop.BackColor = $LightBg
$tab3.Controls.Add($script:LogBox)
$tab3.Controls.Add($logTop)
$btnClearLog = New-Object System.Windows.Forms.Button
$btnClearLog.Text = '清除紀錄'
$btnClearLog.Size = New-Object System.Drawing.Size(140, 38)
$btnClearLog.Location = New-Object System.Drawing.Point(8, 5)
$btnClearLog.Anchor = 'Top,Left'
$btnClearLog.FlatStyle = 'Flat'
$btnClearLog.BackColor = [System.Drawing.Color]::White
$btnClearLog.ForeColor = $DeepBlue
$btnClearLog.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 11, [System.Drawing.FontStyle]::Bold)
$btnClearLog.Add_Click({
    $script:LogBox.Clear()
    try { [System.IO.File]::WriteAllText($LogPath, '', [System.Text.Encoding]::UTF8) } catch {}
    Write-Log '紀錄已清除。'
})
$logTop.Controls.Add($btnClearLog)
$btnUpdateLog = New-Object System.Windows.Forms.Button
$btnUpdateLog.Text = '更新紀錄'
$btnUpdateLog.Size = New-Object System.Drawing.Size(140, 38)
$btnUpdateLog.Location = New-Object System.Drawing.Point(156, 5)
$btnUpdateLog.Anchor = 'Top,Left'
$btnUpdateLog.FlatStyle = 'Flat'
$btnUpdateLog.BackColor = [System.Drawing.Color]::White
$btnUpdateLog.ForeColor = $DeepBlue
$btnUpdateLog.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 11, [System.Drawing.FontStyle]::Bold)
$btnUpdateLog.Add_Click({
    if (Test-Path -LiteralPath $LogPath) {
        $tail = @(Get-Content $LogPath -Encoding UTF8 -ErrorAction SilentlyContinue | Select-Object -Last 200)
        if ($tail) { $script:LogBox.Text = ($tail -join "`r`n") + "`r`n" }
    }
    $script:ScrollTimer.Start()
})
$logTop.Controls.Add($btnUpdateLog)

# 底部按鈕
$bottom = New-Object System.Windows.Forms.Panel
$bottom.Dock = 'Bottom'
$bottom.Height = 68
$bottom.BackColor = $LightBg
$form.Controls.Add($bottom)
$tabs.BringToFront()

function Read-ConfigFromUI {
    $items = @()
    foreach ($row in $grid.Rows) {
        if ($row.IsNewRow) { continue }
        $wait = 0
        [void][int]::TryParse([string]$row.Cells['waitSec'].Value, [ref]$wait)
        $items += @{
            name = [string]$row.Cells['name'].Value
            type = [string]$row.Cells['type'].Value
            path = [string]$row.Cells['path'].Value
            process = [string]$row.Cells['process'].Value
            waitSec = $wait
            autoYes = [bool]$row.Cells['autoYes'].Value
        }
    }
    $result = @{
        prewarm = $chkPrewarm.Checked
        mcExe = $txtMcExe.Text
        startupDelaySec = [int]$numDelay.Value
        openTime = $txtOpenTime.Text
        openDays = ((@($script:chkOpenDays | Where-Object { $_.Checked } | ForEach-Object { [string]$_.Tag })) -join ',')
        closeTime = $txtCloseTime.Text
        closeDays = ((@($script:chkDays | Where-Object { $_.Checked } | ForEach-Object { [string]$_.Tag })) -join ',')
        rebootAfterClose = $chkReboot.Checked
        rebootCountdownSec = [int]$numCountdown.Value
        finalWaitSec = [int]$numFinal.Value
        items = $items
    }
    return (ConvertTo-ConfigObject $result)
}

$btnOpen = New-Object System.Windows.Forms.Button
$btnOpen.Text = '▶ 一鍵開啟'
$btnOpen.Size = New-Object System.Drawing.Size(250, 48)
$btnOpen.Location = New-Object System.Drawing.Point(24, 10)
$btnOpen.FlatStyle = 'Flat'
$btnOpen.BackColor = $Teal
$btnOpen.ForeColor = [System.Drawing.Color]::White
$btnOpen.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 14, [System.Drawing.FontStyle]::Bold)
$btnOpen.Add_Click({
    $c = Read-ConfigFromUI
    Save-Config $c
    $tabs.SelectedTab = $tab3
    $btnOpen.Enabled = $false; $btnClose.Enabled = $false
    $script:CancelRun = $false
    try { Invoke-OpenAll $c } finally { $btnOpen.Enabled = $true; $btnClose.Enabled = $true }
})
$bottom.Controls.Add($btnOpen)

$btnClose = New-Object System.Windows.Forms.Button
$btnClose.Text = '■ 一鍵關閉'
$btnClose.Size = New-Object System.Drawing.Size(250, 48)
$btnClose.Location = New-Object System.Drawing.Point(290, 10)
$btnClose.FlatStyle = 'Flat'
$btnClose.BackColor = $RoyalBlue
$btnClose.ForeColor = [System.Drawing.Color]::White
$btnClose.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 14, [System.Drawing.FontStyle]::Bold)
$btnClose.Add_Click({
    $c = Read-ConfigFromUI
    Save-Config $c
    $tabs.SelectedTab = $tab3
    $btnOpen.Enabled = $false; $btnClose.Enabled = $false
    $script:CancelRun = $false
    try { Invoke-CloseAll $c } finally { $btnOpen.Enabled = $true; $btnClose.Enabled = $true }
})
$bottom.Controls.Add($btnClose)

$btnSave = New-Object System.Windows.Forms.Button
$btnSave.Text = '儲存設定'
$btnSave.Size = New-Object System.Drawing.Size(150, 48)
$btnSave.Location = New-Object System.Drawing.Point(700, 10)
$btnSave.FlatStyle = 'Flat'
$btnSave.BackColor = [System.Drawing.Color]::White
$btnSave.ForeColor = $DeepBlue
$btnSave.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 13, [System.Drawing.FontStyle]::Bold)
$btnSave.Add_Click({
    Save-Config (Read-ConfigFromUI)
    Write-Log '設定已儲存。'
    [System.Windows.Forms.MessageBox]::Show('設定已儲存。', 'C哥交易程式自動開關') | Out-Null
})
$bottom.Controls.Add($btnSave)

$btnStop = New-Object System.Windows.Forms.Button
$btnStop.Text = '停止執行'
$btnStop.Size = New-Object System.Drawing.Size(140, 48)
$btnStop.Location = New-Object System.Drawing.Point(552, 10)
$btnStop.FlatStyle = 'Flat'
$btnStop.BackColor = [System.Drawing.Color]::FromArgb(192, 57, 43)
$btnStop.ForeColor = [System.Drawing.Color]::White
$btnStop.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 13, [System.Drawing.FontStyle]::Bold)
$btnStop.Add_Click({
    $script:CancelRun = $true
    Write-Log '使用者按下停止執行，正在停止目前流程...'
})
$bottom.Controls.Add($btnStop)

$lblVersion = New-Object System.Windows.Forms.LinkLabel
$lblVersion.Text = $AppVersion
$lblVersion.Font = New-Object System.Drawing.Font('Microsoft JhengHei UI', 11, [System.Drawing.FontStyle]::Bold)
$lblVersion.LinkColor = $RoyalBlue
$lblVersion.ActiveLinkColor = $Teal
$lblVersion.VisitedLinkColor = $RoyalBlue
$lblVersion.AutoSize = $false
$lblVersion.Size = New-Object System.Drawing.Size(140, 28)
$lblVersion.TextAlign = 'MiddleRight'
$lblVersion.Location = New-Object System.Drawing.Point(812, 20)
$lblVersion.Cursor = [System.Windows.Forms.Cursors]::Hand
$tip.SetToolTip($lblVersion, '更新紀錄／檢查更新')
$lblVersion.Add_Click({ Show-Changelog })
$bottom.Controls.Add($lblVersion)

    $script:ScrollTimer = New-Object System.Windows.Forms.Timer
$script:ScrollTimer.Interval = 300
$script:ScrollTimer.Add_Tick({
    $script:ScrollTimer.Stop()
    $script:LogBox.Focus()
    $script:LogBox.SelectionStart = $script:LogBox.TextLength
    $script:LogBox.SelectionLength = 0
    $script:LogBox.ScrollToCaret()
    [void][Win]::SendMessage($script:LogBox.Handle, 0x00B6, [IntPtr]::Zero, [IntPtr]9999)
})
$tabs.Add_SelectedIndexChanged({
    if ($tabs.SelectedTab -eq $tab3) { $script:ScrollTimer.Start() }
})

$btnAddStart.Add_Click({
    $c = Read-ConfigFromUI
    Save-Config $c
    try { Add-StartupTask $c } catch { Write-Log "加入開機工作失敗：$($_.Exception.Message)" }
    Refresh-TaskStatus
})
$btnRemoveStart.Add_Click({
    $r = [System.Windows.Forms.MessageBox]::Show('確定移除開機自動開啟？設定會保留，之後可再加入。', '確認移除', 'YesNo')
    if ($r -eq 'Yes') { Remove-TaskByName $TaskOpen; Refresh-TaskStatus }
})
$btnAddPeriodic.Add_Click({
    $c = Read-ConfigFromUI
    Save-Config $c
    try { Add-PeriodicTask $c } catch { Write-Log "加入定時開啟失敗：$($_.Exception.Message)" }
    Refresh-TaskStatus
})
$btnRemovePeriodic.Add_Click({
    $r = [System.Windows.Forms.MessageBox]::Show('確定移除定時開啟？設定會保留，之後可再加入。', '確認移除', 'YesNo')
    if ($r -eq 'Yes') { Remove-TaskByName $TaskPeriodic; Refresh-TaskStatus }
})
$btnAddClose.Add_Click({
    $c = Read-ConfigFromUI
    Save-Config $c
    try { Add-CloseTask $c } catch { Write-Log "加入定時關閉失敗：$($_.Exception.Message)" }
    Refresh-TaskStatus
})
$btnRemoveClose.Add_Click({
    $r = [System.Windows.Forms.MessageBox]::Show('確定移除定時關閉？設定會保留，之後可再加入。', '確認移除', 'YesNo')
    if ($r -eq 'Yes') { Remove-TaskByName $TaskClose; Refresh-TaskStatus }
})

Refresh-TaskStatus
if (Test-Path -LiteralPath $ConfigPath) { Write-Log '程式已開啟。（build 1229-0149）' } else { Write-Log '程式已開啟。第一次使用：確認路徑後按「儲存設定」，先手動試跑一鍵開啟／關閉，再加入開機工作。' }
$form.Add_Shown({
    $script:UpdateTimer = New-Object System.Windows.Forms.Timer
    $script:UpdateTimer.Interval = 1200
    $script:UpdateTimer.Add_Tick({
        $script:UpdateTimer.Stop()
        try {
            $info = Get-RemoteVersionInfo
            $script:RemoteInfo = $info
            if ([int]$info.versionNum -gt $AppVersionNum) {
                $lblVersion.Text = $AppVersion + '（有新版 ' + $info.version + '）'
                $lblVersion.LinkColor = [System.Drawing.Color]::FromArgb(200, 40, 40)
                $lblVersion.VisitedLinkColor = [System.Drawing.Color]::FromArgb(200, 40, 40)
                $tip.SetToolTip($lblVersion, ('有新版本 ' + $info.version + '，點開看更新紀錄'))
                Write-Log ('檢查到新版本 ' + $info.version)
            }
        } catch {
            Write-Log ('自動檢查更新失敗：' + $_.Exception.Message)
        }
    })
    $script:UpdateTimer.Start()
})
[void]$form.ShowDialog()
