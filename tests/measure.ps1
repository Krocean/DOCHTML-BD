<#
.SYNOPSIS
  Measures what the tests only check against limits: how long building takes, how long a document takes to
  show its page (the first time on a PC, and again), what the pages cost Word while nothing happens and while
  the text scrolls, what a long document with many pictures and many watched things costs, and how long a
  value takes from the page to the document and back.
  Runs in the separate hidden Word; nothing appears on screen.
  The numbers are printed and written to %LOCALAPPDATA%\doc-html\test\measure-<label>.json
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File tests\measure.ps1 -Label before
#>
# Plain ASCII on purpose (see scripts\lib\wd_core.ps1).
param([string]$Label = 'run', [int]$Paragraphs = 1500, [int]$Controls = 60, [int]$Pictures = 150, [switch]$SkipLong)
$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot
$root = Split-Path -Parent $here
. (Join-Path $root 'scripts\lib\wd_core.ps1')
Initialize-Console
$py = $null
foreach ($n in 'python', 'py', 'python3') { $c = Get-Command $n -ErrorAction SilentlyContinue; if ($c) { $py = $c.Source; break } }
if (-not $py) { Say 'Python was not found.'; exit 2 }
$out = Join-Path (Get-WdRoot) 'test'
$dir = Join-Path $out 'measure'
if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
New-Item -ItemType Directory -Force $dir | Out-Null
$res = [ordered]@{ label = $Label; when = (Get-Date -Format 's') }
$ascii = New-Object Text.ASCIIEncoding

function Build([string[]]$A) {
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $o = & $py (Join-Path $root 'scripts\html2word.py') @A '--lang' 'en'
  return @{ Code = $LASTEXITCODE; Text = ($o -join "`n"); Sec = [Math]::Round($sw.Elapsed.TotalSeconds, 1) }
}
function M([string]$Name, [object[]]$A = @()) { return (Invoke-WdMacro $script:App $Name $A) }
function Ev([int]$N, [string]$Js) { return [string](M 'DocHtml_Eval' @($N, $Js)) }
function Wait-For([scriptblock]$Test, [int]$Ms = 5000, [int]$Step = 100) {
  $sw = [Diagnostics.Stopwatch]::StartNew()
  while ($sw.ElapsedMilliseconds -lt $Ms) { if (& $Test) { return $true }; Start-Sleep -Milliseconds $Step }
  return [bool](& $Test)
}
function Perf([bool]$Anew = $false) {
  $s = [string](M 'DocHtml_Perf' @($Anew)); $o = @{}
  foreach ($m in [regex]::Matches($s, '(\w+) n=(\d+) avg=([\d.]+) max=([\d.]+)')) {
    $o[$m.Groups[1].Value] = @{ N = [int]$m.Groups[2].Value; Avg = [double]$m.Groups[3].Value; Max = [double]$m.Groups[4].Value }
  }
  if ($s -match 'every=(\d+)ms') { $o.every = [int]$Matches[1] }
  return $o
}
function Median([double[]]$v) { $s = @($v | Sort-Object); if ($s.Count -eq 0) { return -1 }; return $s[[int][Math]::Floor($s.Count / 2)] }
# the processor time the hidden Word (and the page engine below it) used, in milliseconds
function Cpu {
  $t = 0.0
  foreach ($p in (Get-WdPids)) { try { $t += (Get-Process -Id $p -ErrorAction Stop).TotalProcessorTime.TotalMilliseconds } catch {} }
  return $t
}
# Opens a document the way a person does and tells how long its page takes to show (page $N).
function Open-Timed([string]$Path, [int]$N = 1) {
  $work = New-WdWorkDir 'measure'
  $copy = Join-Path $work ([IO.Path]::GetFileName($Path))
  Copy-Item -LiteralPath $Path -Destination $copy -Force
  $script:App = Start-Wd
  Start-WdWatch
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $d = $script:App.Documents.Open($copy)
  $x = @{ Doc = $d; Win = $d.ActiveWindow; OpenMs = [int]$sw.ElapsedMilliseconds }
  if ($x.Win.View.Type -ne 3) { $x.Win.View.Type = 3 }
  if ($x.Win.View.Zoom.Percentage -ne 60) { $x.Win.View.Zoom.Percentage = 60 }
  $s = ''
  while ($sw.Elapsed.TotalSeconds -lt 60) { $s = M 'DocHtml_State' @($N); if ($s -like '2 True*') { break }; Start-Sleep -Milliseconds 40 }
  $x.ShownMs = [int]$sw.ElapsedMilliseconds
  $x.State = $s
  return $x
}
function Close-X($x) {
  try { $x.Win.View.Zoom.Percentage = 100 } catch {}
  try { $x.Doc.Saved = $true; $x.Doc.Close(0) } catch {}
  Stop-WdWatch
  [void](Stop-Wd)
}
# what the pages cost while nothing happens: the person is taken as away, for $Sec seconds
function Rest([int]$Sec = 6) {
  [void](M 'DocHtml_TestInput' @([double]100000))
  Start-Sleep -Milliseconds 1500
  [void](Perf $true)
  $c0 = Cpu
  Start-Sleep -Seconds $Sec
  $c1 = Cpu
  $pf = Perf
  [void](M 'DocHtml_TestInput' @([double]-1))
  # codePercent: the share of the time Word spent in the code of the pages (quick looks, full looks and the
  # looks at the document for the pages in them). cpuPercent: all the processor time of that Word, with its
  # own work (a long document keeps Word busy for a while after every change, pages or not).
  return [ordered]@{ beatMs = $pf.every; quickAvgMs = $pf.tick.Avg; quickMaxMs = $pf.tick.Max; quickN = $pf.tick.N; fullAvgMs = $pf.look.Avg; fullMaxMs = $pf.look.Max; fullN = $pf.look.N
                     feedAvgMs = $pf.feed.Avg; feedMaxMs = $pf.feed.Max
                     codePercent = [Math]::Round(($pf.tick.N * $pf.tick.Avg + $pf.look.N * $pf.look.Avg) / ($Sec * 10.0), 2)
                     cpuPercent = [Math]::Round(($c1 - $c0) / ($Sec * 10.0), 2) }
}
function Rect([int]$N) {
  $p = ([string](M 'DocHtml_Rect' @($N))) -split '\|'
  if ($p.Count -lt 4) { return $null }
  return @{ box = ($p[2] -replace '[a-z]', '').Trim(); pic = ($p[3] -replace '[a-z]', '').Trim() }
}

try {
  # ---- 1. building
  Say '== building'
  & $py (Join-Path $here 'make_fixture.py') (Join-Path $dir 'report.docx') | Out-Null
  $report = Join-Path $dir 'report.docm'
  $b = [ordered]@{}
  $r = Build @((Join-Path $here 'pages\hello'), '-o', (Join-Path $dir 'hello.docm'))
  $b.hello = @{ sec = $r.Sec; code = $r.Code; kb = [Math]::Round((Get-Item -LiteralPath (Join-Path $dir 'hello.docm')).Length / 1KB) }
  $r = Build @((Join-Path $here 'pages\link'), '--doc', (Join-Path $dir 'report.docx'), '-o', $report, '--at', 'replace:{{chart}}', '--caption', 'Live sales')
  $b.report = @{ sec = $r.Sec; code = $r.Code; kb = [Math]::Round((Get-Item -LiteralPath $report).Length / 1KB) }
  $r = Build @((Join-Path $here 'pages\hello'), '-o', (Join-Path $dir 'hello-nb.docm'), '--no-browser')
  $b.helloNoBrowser = @{ sec = $r.Sec; code = $r.Code }
  foreach ($k in $b.Keys) { Say ("   {0,-16} built in {1,5} s   {2,5} KB   (exit {3})" -f $k, $b[$k].sec, $b[$k].kb, $b[$k].code) }
  $res.build = $b

  # ---- 2. opening: the first time on a PC (the page files are written), and again
  Say '== opening a document with a page'
  $o = [ordered]@{}
  $cache = Join-Path $dir 'cache'
  New-Item -ItemType Directory -Force $cache | Out-Null
  $env:DOCHTML_CACHE = $cache
  $x = Open-Timed $report
  $o.firstOpenMs = $x.OpenMs; $o.firstShownMs = $x.ShownMs; $o.state = $x.State
  Close-X $x
  $x = Open-Timed $report
  $o.againOpenMs = $x.OpenMs; $o.againShownMs = $x.ShownMs
  $res.open = $o
  Say ("   first time: Word has the document after {0} ms, the page is shown after {1} ms; again: {2} / {3} ms" -f $o.firstOpenMs, $o.firstShownMs, $o.againOpenMs, $o.againShownMs)

  # ---- 3. at rest, with the page on the screen; and the same with the pages switched off
  Say '== at rest (a page with 7 watched things on the screen)'
  $d = $x.Doc; $win = $x.Win
  [void](Wait-For { (Ev 1 'T.rows ? 1 : 0') -eq '1' } 8000)
  # (Word and the page engine are busy for a few seconds after a document opened: the numbers are taken afterwards)
  $sw = [Diagnostics.Stopwatch]::StartNew()
  while ($sw.Elapsed.TotalSeconds -lt 30) { $c0 = Cpu; Start-Sleep -Seconds 2; $c1 = Cpu; if (($c1 - $c0) / 20.0 -lt 5) { break } }
  $rest = Rest 6
  [void](M 'DocHtml_Toggle')
  Start-Sleep -Milliseconds 800
  $c0 = Cpu; Start-Sleep -Seconds 6; $c1 = Cpu
  $rest.cpuPercentPagesOff = [Math]::Round(($c1 - $c0) / 60.0, 2)
  [void](M 'DocHtml_Toggle')
  [void](Wait-For { (M 'DocHtml_State' @(1)) -like '2 True*' } 8000)
  $res.rest = $rest
  Say ("   a beat every {0} ms: quick look {1} ms on average ({2} at most), full look {3} ms ({4} at most), feeding the page {5} ms" -f $rest.beatMs, $rest.quickAvgMs, $rest.quickMaxMs, $rest.fullAvgMs, $rest.fullMaxMs, $rest.feedAvgMs)
  Say ("   the code of the pages takes {0} % of the time; processor of Word: {1} % of one core with the page running, {2} % with the pages switched off" -f $rest.codePercent, $rest.cpuPercent, $rest.cpuPercentPagesOff)

  # ---- 4. scrolling: how long until the view is on its picture again
  Say '== scrolling'
  $s = [ordered]@{}
  $lag = New-Object Collections.Generic.List[double]
  [void](Perf $true)
  for ($i = 0; $i -lt 24; $i++) {
    $dirn = if (($i % 8) -lt 4) { 1 } else { -1 }
    $before = (Rect 1).pic
    $sw = [Diagnostics.Stopwatch]::StartNew()
    if ($dirn -gt 0) { $win.SmallScroll(1) } else { $win.SmallScroll(0, 1) }
    $done = $false
    while ($sw.ElapsedMilliseconds -lt 1500) { $q = Rect 1; if ($q.pic -ne $before -and $q.box -eq $q.pic) { $done = $true; break } }
    if ($done) { $lag.Add($sw.Elapsed.TotalMilliseconds) }
    Start-Sleep -Milliseconds 120
  }
  $pf = Perf
  $s.steps = $lag.Count; $s.followMedianMs = [Math]::Round((Median $lag.ToArray()), 1); $s.followMaxMs = [Math]::Round(($lag | Measure-Object -Maximum).Maximum, 1)
  $s.fullAvgMs = $pf.look.Avg; $s.fullMaxMs = $pf.look.Max; $s.beatMs = $pf.every
  $res.scroll = $s
  Say ("   {0} steps: the view is on its picture again after {1} ms (median; {2} at most; includes asking Word from outside); a full look {3} ms, beat {4} ms" -f $s.steps, $s.followMedianMs, $s.followMaxMs, $s.fullAvgMs, $s.beatMs)

  # ---- 5. page -> document -> page
  Say '== a value from the page to the document and back'
  $t = [ordered]@{}
  [void](M 'DocHtml_TestInput' @([double]100))
  $loop = '(function(){window.__lat=[];var n=0,t0=0,stop=word.watch("total",function(v){if(t0&&v===String(5000+n)){window.__lat.push(Math.round(performance.now()-t0));t0=0;if(++n<20){setTimeout(go,120)}else{stop()}}});function go(){t0=performance.now();word.set("total",String(5000+n))}setTimeout(go,300);return 1})()'
  [void](Perf $true)
  [void](Ev 1 $loop)
  [void](Wait-For { (Ev 1 'window.__lat.length') -eq '20' } 20000)
  $lat = @((Ev 1 'window.__lat.join(",")').Trim('"') -split ',' | Where-Object { $_ -ne '' } | ForEach-Object { [double]$_ })
  $pf = Perf
  $t.loops = $lat.Count; $t.roundTripMedianMs = Median $lat; $t.roundTripMaxMs = ($lat | Measure-Object -Maximum).Maximum
  $t.writeAvgMs = $pf.write.Avg; $t.writeMaxMs = $pf.write.Max
  [void](M 'DocHtml_TestInput' @([double]-1))
  $res.roundTrip = $t
  Say ("   {0} times: median {1} ms, at most {2} ms (the write in the document itself {3} ms on average)" -f $t.loops, $t.roundTripMedianMs, $t.roundTripMaxMs, $t.writeAvgMs)
  Close-X $x

  # ---- 6. a long document: many paragraphs, many pictures that are no pages, a page that watches many things
  if (-not $SkipLong) {
    Say ("== a long document ({0} paragraphs, {1} pictures, a page that watches {2} content controls, a table, the headings and the counts)" -f $Paragraphs, $Pictures, $Controls)
    $long = Join-Path $dir 'long.docx'
    & $py (Join-Path $here 'make_fixture.py') $long $Paragraphs $Controls $Pictures | Out-Null
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append('<!doctype html><html><head><meta charset="utf-8"><title>many</title><style>body{font:11px sans-serif;margin:8px}b{display:inline-block;width:60px}</style></head><body><div>')
    for ($i = 1; $i -le $Controls; $i++) { [void]$sb.Append('<b data-word="f' + $i + '"></b>') }
    [void]$sb.Append('</div><table data-word-table="sales"></table><ol data-word-headings></ol><i data-word-stat="words"></i> <i data-word-stat="pages"></i><script>window.T={n:0};word.watch("f' + $Controls + '",function(v){T.last=v;T.n++})</script></body></html>')
    $page = Join-Path $dir 'many'
    New-Item -ItemType Directory -Force $page | Out-Null
    [IO.File]::WriteAllText((Join-Path $page 'index.html'), $sb.ToString(), $ascii)
    $longX = Join-Path $dir 'long.docm'
    $r = Build @($page, '--doc', $long, '-o', $longX, '--at', 'replace:{{chart}}')
    $l = [ordered]@{ buildSec = $r.Sec; code = $r.Code; kb = [Math]::Round((Get-Item -LiteralPath $longX).Length / 1KB) }
    $x = Open-Timed $longX
    $l.openMs = $x.OpenMs; $l.shownMs = $x.ShownMs; $l.state = $x.State
    $d = $x.Doc; $win = $x.Win
    $lastJs = 'document.querySelectorAll("b[data-word]")[' + ($Controls - 1) + '].textContent'
    [void](Wait-For { (Ev 1 $lastJs) -match '\d' } 20000)
    $l.pageHasLast = ((Ev 1 $lastJs) -match '\d')
    # Word reads and lays out a long document for a while after opening it: the numbers are taken afterwards
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($sw.Elapsed.TotalSeconds -lt 60) { $c0 = Cpu; Start-Sleep -Seconds 2; $c1 = Cpu; if (($c1 - $c0) / 20.0 -lt 25) { break } }
    $l.settledAfterSec = [int]$sw.Elapsed.TotalSeconds
    $rest = Rest 8
    foreach ($k in $rest.Keys) { $l['rest_' + $k] = $rest[$k] }
    $w = [string](M 'DocHtml_Watches')
    $cost = @{}
    foreach ($m in [regex]::Matches($w, '(?m)^\d+ (\w+) (\S*) ?cost=([\d.]+)')) { $k = $m.Groups[1].Value; $v = [double]$m.Groups[3].Value; if (-not $cost.ContainsKey($k) -or $cost[$k] -lt $v) { $cost[$k] = $v } }
    $l.lookValueMs = $cost['v']; $l.lookTableMs = $cost['t']; $l.lookHeadingsMs = $cost['h']; $l.lookStatsMs = $cost['s']
    # the person types in the document: how long until the page has it
    [void](M 'DocHtml_TestInput' @([double]100))
    $cc = $d.SelectContentControlsByTag('f' + $Controls).Item(1)
    $ty = New-Object Collections.Generic.List[double]
    for ($i = 0; $i -lt 8; $i++) {
      $want = [string](9000 + $i)
      $sw = [Diagnostics.Stopwatch]::StartNew()
      $cc.Range.Text = $want
      if (Wait-For { (Ev 1 'T.last') -eq ('"' + $want + '"') } 6000 20) { $ty.Add($sw.Elapsed.TotalMilliseconds) }
    }
    # ... and with the cursor in that control, as when a person types in it (each time one character more)
    $ty2 = New-Object Collections.Generic.List[double]
    $pic1 = $null; foreach ($s1 in $d.InlineShapes) { if ($s1.Title -eq 'htmlArea1') { $pic1 = $s1; break } }
    for ($i = 0; $i -lt 8; $i++) {
      $want = '7' * ($i + 3)
      $cc.Range.Select()
      # (the cursor stays in the control; the window shows the page again)
      $win.ScrollIntoView($pic1.Range, $true)
      [void](Wait-For { (M 'DocHtml_State' @(1)) -like '2 True*' } 4000 50)
      Start-Sleep -Milliseconds 400
      $sw = [Diagnostics.Stopwatch]::StartNew()
      $cc.Range.Text = $want
      if (Wait-For { (Ev 1 'T.last') -eq ('"' + $want + '"') } 4000 10) { $ty2.Add($sw.Elapsed.TotalMilliseconds) }
    }
    $d.Paragraphs.Item(1).Range.Select()
    $win.ScrollIntoView($pic1.Range, $true)
    [void](Wait-For { (M 'DocHtml_State' @(1)) -like '2 True*' } 4000 50)
    [void](M 'DocHtml_TestInput' @([double]-1))
    $l.docToPageMedianMs = [Math]::Round((Median $ty.ToArray())); $l.docToPageMaxMs = [Math]::Round(($ty | Measure-Object -Maximum).Maximum)
    $l.typedHereMedianMs = [Math]::Round((Median $ty2.ToArray())); $l.typedHereMaxMs = $(if ($ty2.Count) { [Math]::Round(($ty2 | Measure-Object -Maximum).Maximum) } else { -1 })
    # the person types text above the page for a few seconds: what a beat costs meanwhile (the longest one is
    # how long a key may wait for the code of the pages)
    [void](M 'DocHtml_TestInput' @([double]50))
    [void](Perf $true)
    $r1 = $d.Paragraphs.Item(1).Range
    for ($i = 0; $i -lt 30; $i++) { $r1.InsertAfter('x'); Start-Sleep -Milliseconds 100 }
    $pf = Perf
    [void](M 'DocHtml_TestInput' @([double]-1))
    $l.typingQuickAvgMs = $pf.tick.Avg; $l.typingQuickMaxMs = $pf.tick.Max; $l.typingFullAvgMs = $pf.look.Avg; $l.typingFullMaxMs = $pf.look.Max; $l.typingFeedMaxMs = $pf.feed.Max
    # scrolling through the long document, far from the page and back
    [void](Perf $true)
    for ($i = 0; $i -lt 10; $i++) { $win.LargeScroll(1); Start-Sleep -Milliseconds 80 }
    for ($i = 0; $i -lt 10; $i++) { $win.LargeScroll(0, 1); Start-Sleep -Milliseconds 80 }
    Start-Sleep -Milliseconds 600
    $pf = Perf
    $l.scrollFullAvgMs = $pf.look.Avg; $l.scrollFullMaxMs = $pf.look.Max; $l.scrollQuickAvgMs = $pf.tick.Avg; $l.scrollQuickMaxMs = $pf.tick.Max
    $l.shownAfterScroll = [bool](Wait-For { (M 'DocHtml_State' @(1)) -like '2 True*' } 6000)
    Close-X $x
    $res.long = $l
    Say ("   built in {0} s, {1} KB; page shown after {2} ms" -f $l.buildSec, $l.kb, $l.shownMs)
    Say ("   at rest: beat {0} ms, quick look {1} ms ({2} at most), full look {3} ms ({4} at most), feeding {5} ms ({6} at most); the code takes {7} % of the time (Word in all: {8} % of one core)" -f $l.rest_beatMs, $l.rest_quickAvgMs, $l.rest_quickMaxMs, $l.rest_fullAvgMs, $l.rest_fullMaxMs, $l.rest_feedAvgMs, $l.rest_feedMaxMs, $l.rest_codePercent, $l.rest_cpuPercent)
    Say ("   one look costs: a value {0} ms, the table {1} ms, the headings {2} ms, the counts {3} ms" -f $l.lookValueMs, $l.lookTableMs, $l.lookHeadingsMs, $l.lookStatsMs)
    Say ("   changed somewhere in the document -> on the page: median {0} ms, at most {1} ms; typed where the cursor is -> on the page: median {2} ms, at most {3} ms" -f $l.docToPageMedianMs, $l.docToPageMaxMs, $l.typedHereMedianMs, $l.typedHereMaxMs)
    Say ("   while typing above the page: quick look {0} ms ({1} at most), full look {2} ms ({3} at most), the longest look at the document {4} ms" -f $l.typingQuickAvgMs, $l.typingQuickMaxMs, $l.typingFullAvgMs, $l.typingFullMaxMs, $l.typingFeedMaxMs)
    Say ("   scrolling far: full look {0} ms ({1} at most), quick look {2} ms ({3} at most); page back in place: {4}" -f $l.scrollFullAvgMs, $l.scrollFullMaxMs, $l.scrollQuickAvgMs, $l.scrollQuickMaxMs, $l.shownAfterScroll)
  }
} catch {
  Say ('  the measurement stopped: ' + $_.Exception.Message + ' (line ' + $_.InvocationInfo.ScriptLineNumber + ')')
  $res.error = $_.Exception.Message
} finally {
  $env:DOCHTML_CACHE = $null
  $dlg = @(Get-WdDialogs)
  if ($dlg.Count) { Say ('  message boxes: ' + ($dlg -join ' || ')); $res.dialogs = $dlg }
  Stop-WdWatch
  try { [void](Stop-Wd) } catch {}
}
$file = Join-Path $out ("measure-$Label.json")
[IO.File]::WriteAllText($file, ($res | ConvertTo-Json -Depth 6), $script:Utf8NoBom)
Say ''
Say "written: $file"
if ($res.error) { exit 1 }
exit 0
