# DOCHTML-BD: the hidden Word that the checks and the tests of this repository use.
# Plain ASCII on purpose: Windows PowerShell 5.1 reads a script without a byte order mark in the code page of
# the PC, so any other letter in here would arrive as something else.
#
# A Word of its own runs on a desktop of its own that no screen shows. It has real windows there, so a page
# is drawn in it as in a Word the person sees, and the Word the person has open is never touched.
# The technique comes from PPHTML-BD / XLHTML-BD (MIT License).

$ErrorActionPreference = 'Stop'
if (-not $script:WdDesk) { $script:WdDesk = if ($env:DOCHTML_DESK) { $env:DOCHTML_DESK } else { 'DocHtmlDesk' } }
$script:WdLib = $PSScriptRoot
$script:WdScripts = Split-Path -Parent $script:WdLib
$script:WdHome = Split-Path -Parent $script:WdScripts
$script:Utf8NoBom = New-Object Text.UTF8Encoding($false)
$script:WdWatch = $null
$script:WdLock = $null

if (-not ('DeskKit.Desk' -as [type])) { Add-Type -TypeDefinition ([IO.File]::ReadAllText((Join-Path $script:WdScripts 'cs\DeskKit.cs'))) -ReferencedAssemblies System.Drawing }

function Initialize-Console { try { [Console]::OutputEncoding = $script:Utf8NoBom } catch {} }
function Say([string]$Text) { [Console]::Out.WriteLine($Text) }

# the folder this tool keeps its own files in (never the cache of the documents: that is %LOCALAPPDATA%\doc-html\cache)
function Get-WdRoot {
  $base = $env:LOCALAPPDATA; if (-not $base) { $base = $env:TEMP }
  $d = Join-Path $base 'doc-html'
  if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Force $d | Out-Null }
  return $d
}
function New-WdWorkDir([string]$Kind) {
  $d = Join-Path (Join-Path (Get-WdRoot) 'work') ($Kind + '-' + [DateTime]::Now.ToString('yyyyMMdd-HHmmss') + '-' + $PID)
  New-Item -ItemType Directory -Force $d | Out-Null
  return $d
}

function Find-WordExe {
  foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe', 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe') {
    try {
      $p = (Get-ItemProperty -LiteralPath $k -ErrorAction Stop).'(default)'
      if ($p) { $p = $p.Trim('"'); if (Test-Path -LiteralPath $p) { return $p } }
    } catch {}
  }
  return $null
}
function Get-WdMains {
  if (-not [DeskKit.Desk]::Exists($script:WdDesk)) { return @() }
  try { return @([DeskKit.Desk]::Windows($script:WdDesk, 0) | Where-Object { $_.Class -eq 'OpusApp' }) } catch { return @() }
}
function Get-WdPids { return @(Get-WdMains | ForEach-Object { $_.Pid } | Select-Object -Unique) }
# Application object of the hidden Word (through its document window, so it can never be another Word).
function Get-WdApp {
  foreach ($w in (Get-WdMains)) {
    $g = [DeskKit.Desk]::FindDescendant($script:WdDesk, $w.Hwnd, '_WwG', 0)
    if ($g -ne [IntPtr]::Zero) { try { return ([DeskKit.Desk]::NativeOm($script:WdDesk, $g)).Application } catch {} }
  }
  throw 'the hidden Word is not reachable'
}

# One check or test at a time has the hidden Word (a file no second process can open says who).
function Enter-WdLock([int]$WaitSec = 0) {
  if ($script:WdLock) { return $true }
  $dir = Join-Path (Get-WdRoot) 'hd'
  $sw = [Diagnostics.Stopwatch]::StartNew()
  while ($true) {
    try {
      if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null }
      $script:WdLock = [IO.File]::Open((Join-Path $dir ($script:WdDesk + '.lock')), [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
      return $true
    } catch {
      $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }
      if (($e.HResult -band 0xFFFF) -ne 32) { return $true }
    }
    if ($sw.Elapsed.TotalSeconds -ge $WaitSec) { return $false }
    Start-Sleep -Milliseconds 300
  }
}
function Exit-WdLock {
  if ($script:WdLock) { try { $script:WdLock.Dispose() } catch {} }
  $script:WdLock = $null
}
function Stop-Wd([switch]$KeepLock) {
  if (-not (Enter-WdLock)) { return 'in use' }
  try { return (Stop-WdNow) } finally { if (-not $KeepLock) { Exit-WdLock } }
}
# Ends what is left on the hidden desktop. Only ever touches processes that own Word windows there.
function Stop-WdNow {
  $pids = Get-WdPids
  if ($pids.Count -eq 0) { return 'not running' }
  foreach ($v in @(Get-Variable -ErrorAction SilentlyContinue)) {
    $o = $v.Value
    $held = @()
    if ($o -is [__ComObject]) { $held = , $o }
    elseif ($o -is [Collections.IDictionary]) { $held = @($o.Values | Where-Object { $_ -is [__ComObject] }) }
    foreach ($h in $held) { try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($h) } catch {} }
  }
  $o = $null; $held = $null; $h = $null; $v = $null
  try {
    $app = Get-WdApp
    $app.DisplayAlerts = 0
    for ($i = $app.Documents.Count; $i -ge 1; $i--) {
      try { $d = $app.Documents.Item($i); $d.Saved = $true; $d.Close(0); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($d) } catch {}
    }
    $d = $null
    $app.Quit(0)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
  } catch {
    # a Word without a document has no text window to reach it through: its main window is asked to close
    foreach ($w in (Get-WdMains)) { try { [void][DeskKit.Desk]::Close($script:WdDesk, $w.Hwnd) } catch {} }
  }
  $app = $null
  [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
  $sw = [Diagnostics.Stopwatch]::StartNew()
  while ($sw.Elapsed.TotalSeconds -lt 8 -and @($pids | Where-Object { Get-Process -Id $_ -ErrorAction SilentlyContinue }).Count -gt 0) { Start-Sleep -Milliseconds 300 }
  $forced = $false
  foreach ($p in $pids) { if (Get-Process -Id $p -ErrorAction SilentlyContinue) { try { Stop-Process -Id $p -Force -ErrorAction Stop; $forced = $true } catch {} } }
  if ($forced) { return 'ended (forced)' }
  return 'ended'
}
# The page engine (WebView2) of the hidden Word runs in processes of its own; they end a moment after it.
function Clear-WdEngine([int]$WaitSec = 6, [switch]$EndRest) {
  $dir = Join-Path (Join-Path (Get-WdRoot) 'hd') ('wvdata-' + $script:WdDesk)
  $like = '*' + [Management.Automation.WildcardPattern]::Escape($dir) + '*'
  $find = { @(Get-CimInstance Win32_Process -Filter "Name='msedgewebview2.exe'" -ErrorAction SilentlyContinue | Where-Object { $_.CommandLine -like $like }) }
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $left = @()
  while ($true) {
    $left = & $find
    if ($left.Count -eq 0) { return 'gone' }
    if ($sw.Elapsed.TotalSeconds -ge $WaitSec) { break }
    Start-Sleep -Milliseconds 250
  }
  if (-not $EndRest) { return 'still there' }
  foreach ($p in $left) { try { Stop-Process -Id $p.ProcessId -Force -ErrorAction Stop } catch {} }
  $sw.Restart()
  while ($sw.Elapsed.TotalSeconds -lt 3 -and (& $find).Count -gt 0) { Start-Sleep -Milliseconds 200 }
  return 'ended'
}
function Start-WdOnce([string]$Exe, [string]$Dir, [int]$WaitSec, [int]$BlockedSec = 8) {
  # /w = an instance of its own with an empty document, /q = no start picture
  $newPid = [DeskKit.Desk]::Start($script:WdDesk, ('"{0}" /w /q' -f $Exe), $Dir)
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $asked = $null
  $why = 'timeout'
  while ($sw.Elapsed.TotalSeconds -lt $WaitSec) {
    Start-Sleep -Milliseconds 500
    try {
      $app = Get-WdApp
      if ($app.Documents.Count -ge 1) {
        # a document that has a file is not the empty one this Word was started with: Word brought back a
        # document of the person. This Word is not used (and nothing of it is saved).
        $own = $true
        for ($i = 1; $i -le $app.Documents.Count; $i++) { if ([string]$app.Documents.Item($i).Path) { $own = $false } }
        if (-not $own) { $why = 'recovery'; break }
        return $app
      }
    } catch {}
    if (-not (Get-Process -Id $newPid -ErrorAction SilentlyContinue)) { return 'ended' }
    $open = @()
    try { $open = @([DeskKit.Desk]::Windows($script:WdDesk, $newPid) | Where-Object { $_.Visible -and ($_.Class -eq '#32770' -or $_.Class -eq 'NUIDialog') }) } catch {}
    if ($open.Count -eq 0) { $asked = $null; continue }
    foreach ($w in $open) { [void][DeskKit.Desk]::Close($script:WdDesk, $w.Hwnd) }
    if (-not $asked) { $asked = [Diagnostics.Stopwatch]::StartNew() }
    elseif ($asked.Elapsed.TotalSeconds -ge $BlockedSec) { $why = 'blocked'; break }
  }
  try { Stop-Process -Id $newPid -Force -ErrorAction SilentlyContinue } catch {}
  $sw.Restart()
  while ($sw.Elapsed.TotalSeconds -lt 5 -and (Get-Process -Id $newPid -ErrorAction SilentlyContinue)) { Start-Sleep -Milliseconds 200 }
  return $why
}
# True when Word has documents waiting to be recovered (it ended without closing them: a crash, a restart of
# the PC). The next Word that starts - also a hidden one - opens them and takes them off that list. That must
# be the Word the person sees, never the hidden one: seen on the PC this was written on, the hidden Word came
# up with a document of the person in its window.
# True when Word has documents to recover: a Word that is started then shows them, and a document of the person
# must never come up in the hidden Word. An entry that names only test copies of this tool (files in its own
# work folder, left by a hidden Word that ended badly) is removed first; any other entry is left alone.
function Test-WdRecovery([string[]]$OwnFolders = @()) {
  $own = @((Join-Path (Get-WdRoot) 'work')) + @($OwnFolders | Where-Object { $_ })
  $found = $false
  foreach ($v in '16.0', '15.0') {
    $k = "HKCU:\Software\Microsoft\Office\$v\Word\Resiliency\DocumentRecovery"
    $items = @()
    try { $items = @(Get-ChildItem -LiteralPath $k -ErrorAction Stop) } catch { continue }
    foreach ($item in $items) {
      $paths = @()
      try {
        $p = Get-ItemProperty -LiteralPath $item.PSPath
        foreach ($prop in $p.PSObject.Properties) {
          if ($prop.Value -is [byte[]]) {
            $t = [Text.Encoding]::Unicode.GetString($prop.Value)
            $paths += @([regex]::Matches($t, '[A-Za-z]:\\[^\x00-\x1f"<>|*?]{3,260}') | ForEach-Object { $_.Value })
          }
        }
      } catch {}
      # An entry is one of this tool when it names a document in a folder of the tool and nothing else but
      # the file Word kept of that document for recovery (in Word's own folder, named after the document).
      $docs = @(); $kept = @(); $other = 0
      $wordDir = (Join-Path $env:APPDATA 'Microsoft\Word').TrimEnd('\') + '\'
      foreach ($path in $paths) {
        $ok = $false
        foreach ($f in $own) { if ($path.StartsWith($f.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) { $ok = $true } }
        if ($ok) { if ($path -match '\.doc[xm]$') { $docs += $path } }
        elseif ($path.StartsWith($wordDir, [StringComparison]::OrdinalIgnoreCase) -and $path -match '\.asd$') { $kept += $path }
        else { $other++ }
      }
      $mine = ($docs.Count -gt 0 -and $other -eq 0)
      foreach ($a in $kept) {
        $fits = $false
        foreach ($d in $docs) { if ([IO.Path]::GetFileNameWithoutExtension($a).EndsWith([IO.Path]::GetFileNameWithoutExtension($d), [StringComparison]::OrdinalIgnoreCase)) { $fits = $true } }
        if (-not $fits) { $mine = $false }
      }
      if ($mine) {
        try {
          Remove-Item -LiteralPath $item.PSPath -Recurse -Force -ErrorAction Stop
          foreach ($a in $kept) { try { Remove-Item -LiteralPath $a -Force -ErrorAction Stop } catch {} }
        } catch { $found = $true }
      }
      else { $found = $true }
    }
  }
  return $found
}
# Starts the hidden Word and returns its Application object.
function Start-Wd([int]$WaitSec = 90) {
  if (Test-WdRecovery) { throw 'WD-RECOVERY' }
  if (-not (Enter-WdLock 120)) { throw 'WD-BUSY' }
  [void](Stop-Wd -KeepLock)
  [void](Clear-WdEngine 6 -EndRest)
  $exe = Find-WordExe
  if (-not $exe) { throw 'NO-WORD' }
  $dir = Join-Path (Get-WdRoot) 'hd'
  if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null }
  # The page engine of the hidden Word gets a browser profile of its own (the code in the document reads this).
  $env:DOCHTML_WV2_DATA = Join-Path $dir ('wvdata-' + $script:WdDesk)
  $env:DOCHTML_NOOPEN = '1'
  $why = ''
  for ($try = 1; $try -le 3; $try++) {
    $r = Start-WdOnce $exe $dir $WaitSec
    if ($r -isnot [string]) { return $r }
    $why = $r
    if ($why -eq 'timeout') { break }
    if ($why -eq 'recovery') { Exit-WdLock; throw 'WD-RECOVERY' }
    [void](Stop-Wd -KeepLock)
    Start-Sleep -Milliseconds 700
  }
  if ($why -eq 'ended') { throw 'WD-ENDED' }
  if ($why -eq 'blocked') { throw 'WD-BLOCKED' }
  throw 'WD-TIMEOUT'
}
# While a check runs, message boxes of the hidden Word are written down and closed. When the code of a document
# stops in the editor of Visual Basic (an error in the code: the editor comes up and every call into Word then
# waits for a person who is not there), a picture of the editor is kept and that hidden Word is ended, so the
# check fails at once and says why, in place of waiting for ever.
function Start-WdWatch {
  $state = [hashtable]::Synchronized(@{ stop = $false; dialogs = (New-Object Collections.ArrayList); dir = (Join-Path (Get-WdRoot) 'work'); shot = (Join-Path (Get-WdRoot) 'work\vbe-stopped.png') })
  $ps = [PowerShell]::Create()
  [void]$ps.AddScript({
    param($desk, $state)
    $seen = 0
    while (-not $state.stop) {
      Start-Sleep -Milliseconds 300
      try {
        $editor = $null
        foreach ($w in [DeskKit.Desk]::Windows($desk, 0)) {
          # (the small button "Layout Options" next to a selected picture is such a window too: no message box)
          if ($w.Visible -and $w.Class -eq 'NUIDialog' -and $w.Width -lt 90 -and $w.Height -lt 90) { continue }
          if ($w.Visible -and ($w.Class -eq '#32770' -or $w.Class -eq 'NUIDialog' -or $w.Class -eq 'bosa_sdm_msword')) {
            $n = $state.dialogs.Count + 1
            $pic = Join-Path $state.dir ('dialog-' + $n + '.png')
            $ok = $false
            try { $ok = [DeskKit.Desk]::Capture($desk, $w.Hwnd, $pic, 2) } catch {}
            [void]$state.dialogs.Add(('[' + $w.Class + ' ' + $w.Title + '] ' + $w.ChildText + $(if ($ok) { ' picture: ' + $pic } else { '' })))
            [void][DeskKit.Desk]::Close($desk, $w.Hwnd)
          }
          if ($w.Visible -and $w.Class -eq 'wndclass_desked_gsk') { $editor = $w }
        }
        if ($editor) { $seen++ } else { $seen = 0 }
        if ($editor -and $seen -ge 6) {
          $ok = $false
          try { $ok = [DeskKit.Desk]::Capture($desk, $editor.Hwnd, $state.shot, 2) } catch {}
          [void]$state.dialogs.Add(('[the code stopped in the editor: ' + $editor.Title + ']' + $(if ($ok) { ' picture: ' + $state.shot } else { '' })))
          try { Stop-Process -Id $editor.Pid -Force -ErrorAction Stop } catch {}
          $seen = 0
        }
      } catch {}
    }
  }).AddArgument($script:WdDesk).AddArgument($state)
  $script:WdWatch = @{ ps = $ps; state = $state; handle = $ps.BeginInvoke() }
}
function Get-WdDialogs { if ($script:WdWatch) { return @($script:WdWatch.state.dialogs.ToArray()) }; return @() }
function Stop-WdWatch {
  if (-not $script:WdWatch) { return }
  $script:WdWatch.state.stop = $true
  try { [void]$script:WdWatch.ps.EndInvoke($script:WdWatch.handle) } catch {}
  try { $script:WdWatch.ps.Dispose() } catch {}
  $script:WdWatch = $null
}
# Runs a macro of a document open in the hidden Word.
function Invoke-WdMacro($App, [string]$Name, [object[]]$MacroArgs = @()) {
  $callArgs = New-Object Collections.Generic.List[object]
  $callArgs.Add($Name)
  foreach ($a in $MacroArgs) { $callArgs.Add($a) }
  try { return [string]($App.GetType().InvokeMember('Run', [Reflection.BindingFlags]::InvokeMethod, $null, $App, $callArgs.ToArray())) }
  catch { $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }; return "RUN $Name FAILED: $($e.Message)" }
}
# The document window (the pane the text is drawn in) of the hidden Word.
function Get-WdPane {
  foreach ($w in (Get-WdMains)) {
    $g = [DeskKit.Desk]::FindDescendant($script:WdDesk, $w.Hwnd, '_WwG', 0)
    if ($g -ne [IntPtr]::Zero) { return @{ Main = $w.Hwnd; Pane = $g } }
  }
  return $null
}
# A picture of a window of the hidden desktop that is NOT a window of Word's text (a message box, the editor of
# Visual Basic). Never of Word's own windows: Word 2024 (16.0.20625) ends about a second after its text window
# was asked to draw itself for another program (PrintWindow) while a page runs in it (fault in wwlib.dll, seen
# five times on 2026-12-12). What a page shows is read from the page itself (DocHtml_Snap), where it is from
# DocHtml_Rect.
function Save-WdShot([string]$Png, [IntPtr]$Hwnd) {
  if ($Hwnd -eq [IntPtr]::Zero) { return $false }
  $p = Get-WdPane
  if ($p -and ($Hwnd -eq $p.Main -or $Hwnd -eq $p.Pane)) { return $false }
  foreach ($w in (Get-WdMains)) { if ($w.Hwnd -eq $Hwnd) { return $false } }
  # 2 = PW_RENDERFULLCONTENT: also what the graphics card draws
  return [DeskKit.Desk]::Capture($script:WdDesk, $Hwnd, $Png, 2)
}
