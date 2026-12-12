# DOCHTML-BD: the tests that need Word. A Word of its own runs on a desktop no screen shows (scripts\lib\wd_core.ps1);
# the Word the person has open is never touched.
#   powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1 [-Only name]
# Plain ASCII on purpose (see wd_core.ps1).
param([string]$Only = '')
$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot
$root = Split-Path -Parent $here
. (Join-Path $root 'scripts\lib\wd_core.ps1')
Initialize-Console
$py = $null
foreach ($n in 'python', 'py', 'python3') { $c = Get-Command $n -ErrorAction SilentlyContinue; if ($c) { $py = $c.Source; break } }
if (-not $py) { Say 'Python was not found.'; exit 2 }
$out = Join-Path $here 'out'
if (-not (Test-Path -LiteralPath $out)) { New-Item -ItemType Directory -Force $out | Out-Null }
$script:Pass = 0
$script:Fail = 0
$script:Failed = @()
function Check([string]$Name, $Ok, [string]$Detail = '') {
  if ($Ok) { $script:Pass++; Say ("  ok    " + $Name) }
  else { $script:Fail++; $script:Failed += $Name; Say ("  FAIL  " + $Name + $(if ($Detail) { '  -- ' + $Detail } else { '' })) }
}
function Build([string[]]$A) {
  $o = & $py (Join-Path $root 'scripts\html2word.py') @A '--lang' 'en' 2>&1
  if ($LASTEXITCODE -ne 0) { throw ('build failed: ' + ($o -join ' | ')) }
}
function M([string]$Name, [object[]]$A = @()) { return (Invoke-WdMacro $script:App $Name $A) }
function Ev([int]$N, [string]$Js) { return (Invoke-WdMacro $script:App 'DocHtml_Eval' @($N, $Js)) }
function EvJ([int]$N, [string]$Js) { $t = Ev $N $Js; if (-not $t) { return $null }; try { return ($t | ConvertFrom-Json) } catch { return $t } }
function WaitShown([int]$N, [int]$Sec = 25) {
  $st = ''
  for ($i = 0; $i -lt $Sec * 5; $i++) { $st = M 'DocHtml_State' @($N); if ($st -like '2 True*') { return $true }; Start-Sleep -Milliseconds 200 }
  Say ("        page $N state: $st | " + (M 'DocHtml_Status'))
  return $false
}
# Presses a button of the ribbon by its name, the way a screen reader does (the ribbon of the hidden Word cannot
# be clicked with the mouse). This is the real way from the button to the macro of the document.
Add-Type -ReferencedAssemblies Accessibility -TypeDefinition @'
using System; using System.Runtime.InteropServices; using Accessibility;
public static class AccKit {
  [DllImport("oleacc.dll")] static extern int AccessibleChildren(IAccessible c, int start, int count, [Out] object[] kids, out int got);
  static int nodes;
  static string NameOf(IAccessible a, object id) { try { return a.get_accName(id) ?? ""; } catch { return ""; } }
  public static string Press(object root, string name) {
    nodes = 0;
    var a = root as IAccessible;
    if (a == null) return "the ribbon is not accessible";
    return Walk(a, name, 0) ?? "not found: " + name;
  }
  static string Walk(IAccessible a, string name, int depth) {
    if (depth > 24 || nodes > 8000) return null;
    int count = 0;
    try { count = a.accChildCount; } catch { return null; }
    if (count <= 0 || count > 400) return null;
    var kids = new object[count]; int got = 0;
    try { AccessibleChildren(a, 0, count, kids, out got); } catch { return null; }
    for (int i = 0; i < got; i++) {
      nodes++;
      var ka = kids[i] as IAccessible;
      if (ka == null) continue;
      if (string.Equals(NameOf(ka, 0), name, StringComparison.OrdinalIgnoreCase)) {
        try { ka.accDoDefaultAction(0); return "pressed " + name; } catch (Exception e) { return "press failed: " + e.Message; }
      }
      string r = Walk(ka, name, depth + 1);
      if (r != null) return r;
    }
    return null;
  }
}
'@
function Press-Ribbon($App, [string]$Button) {
  try {
    $rb = $App.CommandBars.Item('Ribbon')
    $t = [AccKit]::Press($rb, 'HTML')
    if ($t -notlike 'pressed*') { return "tab: $t" }
    Start-Sleep -Milliseconds 800
    return [AccKit]::Press($rb, $Button)
  } catch { return "failed: $($_.Exception.Message)" }
}
function WaitFor([scriptblock]$Test, [int]$Ms = 5000) {
  $sw = [Diagnostics.Stopwatch]::StartNew()
  while ($sw.ElapsedMilliseconds -lt $Ms) { if (& $Test) { return $true }; Start-Sleep -Milliseconds 120 }
  return [bool](& $Test)
}
# runs a promise of page 1 (its helper T.run) and returns {ok, v}
function Ask([string]$Name, [string]$Expr, [int]$Ms = 8000) {
  [void](Ev 1 ("T.run('" + $Name + "', " + $Expr + ")"))
  $r = $null
  [void](WaitFor { $script:r1 = EvJ 1 ("T." + $Name + " === undefined ? null : T." + $Name); $null -ne $script:r1 } $Ms)
  return $script:r1
}
function Rect([int]$N) {
  $t = M 'DocHtml_Rect' @($N)
  $p = $t -split '\|'
  if ($p.Count -lt 4) { return $null }
  $num = { param($s) @(($s -replace '[a-z]', '').Trim() -split '\s+' | ForEach-Object { [int]$_ }) }
  return @{ full = (& $num $p[0]); vis = (& $num $p[1]); box = (& $num $p[2]); pic = (& $num $p[3]) }
}
function Pic([int]$N) { foreach ($s in $script:Doc1.InlineShapes) { if ($s.Title -eq ('htmlArea' + $N)) { return $s } }; return $null }
function CellText($Table, [int]$R, [int]$C) { $t = $Table.Cell($R, $C).Range.Text; return $t.Substring(0, $t.Length - 2) }
function Open-Doc([string]$File) {
  $work = New-WdWorkDir 'test'
  $copy = Join-Path $work ([IO.Path]::GetFileName($File))
  Copy-Item -LiteralPath $File -Destination $copy -Force
  $d = $script:App.Documents.Open($copy)
  Start-Sleep -Milliseconds 500
  # (a Word that was closed badly before may open a document for reading: the tests look at the layout for editing)
  if ($d.ActiveWindow.View.Type -ne 3) { $d.ActiveWindow.View.Type = 3 }
  # (Word opens a document at the zoom of the window it closed last: the tests want the whole picture in the window)
  if ($d.ActiveWindow.View.Zoom.Percentage -ne 60) { $d.ActiveWindow.View.Zoom.Percentage = 60 }
  return $d
}

Say 'build'
& $py (Join-Path $here 'make_fixture.py') | Out-Null
$report = Join-Path $out 'report.docm'
Build @((Join-Path $here 'pages\link'), '--doc', (Join-Path $here 'fixtures\report.docx'), '-o', $report, '--at', 'replace:{{chart}}', '--caption', 'Live sales')
Build @((Join-Path $here 'pages\note'), '--doc', $report, '--fluid', '--at', 'after:Details')
Check 'the document was built' (Test-Path -LiteralPath $report)

# ------------------------------------------------------------------ the pages in the document
if (-not $Only -or $Only -eq 'live') {
  Say 'live (Word on a hidden desktop)'
  $script:App = Start-Wd
  Start-WdWatch
  try {
    $script:Doc1 = Open-Doc $report
    $d = $script:Doc1
    $win = $d.ActiveWindow
    Check 'the macros run' ((M 'DocHtml_Version') -eq '0.1.0') (M 'DocHtml_Version')
    Check 'page 1 is shown in the document' (WaitShown 1)
    [void](M 'DocHtml_TestInput' @([double]100))
    $onIt = WaitFor { $r = Rect 1; ($r.box -join ' ') -eq ($r.pic -join ' ') } 3000
    $r = Rect 1
    Check 'the view sits exactly on its picture' $onIt (($r.box -join ' ') + ' / ' + ($r.pic -join ' '))
    $iw = EvJ 1 'window.innerWidth'
    Check 'a canvas page is laid out at its own width' ([Math]::Abs($iw - 960) -le 1) "innerWidth $iw"
    Check 'the page has the word object, live' ((Ev 1 'String(word.live) + word.page + word.mode') -eq '"true1canvas"')

    # reading
    Check 'markup: a content control' (WaitFor { (Ev 1 'document.getElementById("cust").textContent') -eq '"Contoso"' }) (Ev 1 'document.getElementById("cust").textContent')
    Check 'markup: a bookmark' (WaitFor { (Ev 1 'document.getElementById("total").textContent') -eq '"1200"' })
    Check 'markup: a table' (WaitFor { (Ev 1 'document.querySelectorAll("#tbl tbody tr").length') -eq '3' }) (Ev 1 'document.querySelectorAll("#tbl tr").length')
    Check 'markup: the headings' (WaitFor { (Ev 1 'document.querySelectorAll("#toc li").length') -eq '4' }) (Ev 1 'document.getElementById("toc").textContent')
    Check 'markup: the word count' (WaitFor { [int](Ev 1 'parseInt(document.getElementById("words").textContent.replace(/\D/g,""),10)||0') -gt 300 })
    $a = Ask 'g1' 'word.get("var:rate")'
    Check 'get: a document variable' ($a.ok -and $a.v -eq '0.1') ($a | ConvertTo-Json -Compress)
    $a = Ask 'g2' 'word.get("nosuchthing")'
    Check 'get: nothing by that name gives null' ($a.ok -and $null -eq $a.v)
    $a = Ask 'g3' 'word.table("#1")'
    Check 'table: by number' ($a.ok -and $a.v.Count -eq 4 -and $a.v[1][0] -eq 'Q1')
    $a = Ask 'g4' 'word.headings()'
    Check 'headings: levels and text' ($a.ok -and $a.v.Count -eq 4 -and $a.v[0].level -eq 1 -and $a.v[2].text -eq 'Details' -and $a.v[2].level -eq 2) ($a | ConvertTo-Json -Compress -Depth 4)
    $a = Ask 'g5' 'word.stats()'
    Check 'stats' ($a.ok -and $a.v.words -gt 300 -and $a.v.pages -ge 1) ($a | ConvertTo-Json -Compress)
    Check 'theme: the fonts of the document reach the page' ((Ev 1 'word.theme && word.theme.font ? getComputedStyle(document.documentElement).getPropertyValue("--word-font").length > 3 : false') -eq 'true')

    # the document changes -> the page follows
    $cc = $d.SelectContentControlsByTag('customer').Item(1)
    $cc.Range.Text = 'Fabrikam'
    Check 'watch: a content control that changes' (WaitFor { (Ev 1 'document.getElementById("cust").textContent') -eq '"Fabrikam"' })
    $tbl = $d.Tables.Item(1)
    $tbl.Cell(2, 3).Range.Text = '2400'
    Check 'watch: a table cell that changes' (WaitFor { (Ev 1 'T.rows && T.rows[1][2]') -eq '"2400"' }) (Ev 1 'JSON.stringify(T.rows)')

    # the page writes -> the document follows
    $a = Ask 's1' 'word.set("customer", "Northwind")'
    Check 'set: a content control' ($a.ok -and $cc.Range.Text -eq 'Northwind') ($a | ConvertTo-Json -Compress)
    $a = Ask 's2' 'word.set("approved", true)'
    Check 'set: a check box' ($a.ok -and $d.SelectContentControlsByTag('approved').Item(1).Checked)
    $a = Ask 's3' 'word.set("region", "South")'
    Check 'set: a choice of a list' ($a.ok -and $d.SelectContentControlsByTag('region').Item(1).Range.Text -eq 'South') ($a | ConvertTo-Json -Compress)
    $a = Ask 's4' 'word.set("total", "1500")'
    Check 'set: a bookmark (it stays a bookmark)' ($a.ok -and $d.Bookmarks.Exists('total') -and $d.Bookmarks.Item('total').Range.Text -eq '1500') ($a | ConvertTo-Json -Compress)
    $a = Ask 's5' 'word.set("var:rate", "0.2")'
    Check 'set: a document variable' ($a.ok -and $d.Variables.Item('rate').Value -eq '0.2')
    $a = Ask 's6' 'word.set("nosuchthing", "x")'
    Check 'set: an unknown name is refused' ($a -and -not $a.ok)
    $a = Ask 's7' 'word.setCell("sales", 1, 1, "42")'
    Check 'setCell' ($a.ok -and (CellText $tbl 2 2) -eq '42') ($a | ConvertTo-Json -Compress)
    $a = Ask 's8' 'word.appendRow("sales", ["Q4", "10", "100"])'
    Check 'appendRow' ($a.ok -and $tbl.Rows.Count -eq 5 -and (CellText $tbl 5 1) -eq 'Q4') ($a | ConvertTo-Json -Compress)
    Check 'the page sees its own writes' (WaitFor { (Ev 1 'T.rows && T.rows.length') -eq '5' })
    $a = Ask 's9' 'word.saveState({a: 1, b: "x"})'
    Check 'saveState: kept in the document' ($a.ok -and $d.Variables.Item('dochtml_state_1').Value -eq '{"a":1,"b":"x"}')

    # the page writes real content of Word
    $before = $d.Paragraphs.Count
    $a = Ask 'i1' 'word.insert({text: "Written by the page", id: "out"})'
    Check 'insert: text below the page' ($a.ok -and $d.Bookmarks.Exists('dh_1_out') -and $d.Bookmarks.Item('dh_1_out').Range.Text -like 'Written by the page*') ($a | ConvertTo-Json -Compress)
    $mid = $d.Paragraphs.Count
    $a = Ask 'i2' 'word.insert({text: "Written again", id: "out"})'
    Check 'insert: the same name replaces' ($a.ok -and $d.Paragraphs.Count -eq $mid -and $d.Bookmarks.Item('dh_1_out').Range.Text -like 'Written again*') ("paragraphs $before $mid " + $d.Paragraphs.Count)
    $a = Ask 'i3' 'word.insert({table: [["Item", "Value"], ["a", "1"], ["b", "2"]], id: "tab"})'
    Check 'insert: a table' ($a.ok -and $d.Tables.Count -eq 2) ($a | ConvertTo-Json -Compress)
    $a = Ask 'i4' 'word.insert({table: [["Item", "Value"], ["c", "3"]], id: "tab"})'
    Check 'insert: a table again replaces the table' ($a.ok -and $d.Tables.Count -eq 2 -and $d.Tables.Item(2).Rows.Count -eq 2) ("tables " + $d.Tables.Count)
    $a = Ask 'i5' 'word.insert({html: "<p>Rich <b>text</b> of the page</p><ul><li>one</li><li>two</li></ul>", id: "rich"})'
    Check 'insert: HTML becomes content of Word' ($a.ok -and $d.Content.Text -like '*Rich text of the page*') ($a | ConvertTo-Json -Compress)
    # HTML that would make Word run, load or follow something arrives without it
    $f0 = $d.Fields.Count; $p0 = $d.InlineShapes.Count
    $bad = '<p>Plain part<script>NOSCRIPT</script><img src=\"http://127.0.0.1:9/x.png\"><span style=\"mso-element:field-begin\"></span> INCLUDETEXT \"C:/nothing.txt\" <span style=\"mso-element:field-end\"></span><!--[if gte mso 9]><xml>NOXML</xml><![endif]--> a < b</p>'
    $a = Ask 'i6' ('word.insert({html: "' + $bad + '", id: "unsafe"})')
    $txt = $d.Content.Text
    Check 'insert: HTML arrives without scripts, outside files and fields' ($a.ok -and $txt -like '*Plain part*' -and $txt -like '*a < b*' -and $txt -notlike '*NOSCRIPT*' -and $txt -notlike '*NOXML*' -and $d.Fields.Count -eq $f0 -and $d.InlineShapes.Count -eq $p0) ("fields $f0 -> " + $d.Fields.Count + ", pictures $p0 -> " + $d.InlineShapes.Count)
    $safe = [string](M 'DlSafeHtml' @('<a href="javascript:x()" onclick="y()">k</a><td background = "http://h/x.png" style="background:URL(http://h/y.png)"><o:p>z</o:p><img src="data:image/png;base64,AAAA">'))
    Check 'the filter of that HTML' ($safe -notmatch '(?i)[^-]javascript:|[" ]background=|[^-]url\(|<o:p' -and $safe.Contains('src="data:image/png;base64,AAAA"') -and $safe.Contains('>z<')) $safe

    # the place in the document
    $a = Ask 'n1' 'word.goto({heading: 3})'
    Check 'goto: a heading' ($a.ok -and $script:App.Selection.Paragraphs.Item(1).Range.Text -like 'Details*') ($script:App.Selection.Paragraphs.Item(1).Range.Text)
    $d.Paragraphs.Item(1).Range.Select()
    $a = Ask 'n2' 'word.selection()'
    Check 'selection: what the person selected' ($a.ok -and $a.v.text -eq 'Quarterly report') ($a | ConvertTo-Json -Compress)
    $win.ScrollIntoView($d.Paragraphs.Item(1).Range, $true)
    Check 'page 1 is back in sight' (WaitShown 1)

    # scrolling, zooming
    $r0 = Rect 1
    $win.SmallScroll(4)
    Check 'scroll: the view follows the picture' (WaitFor { $r = Rect 1; $r.pic[1] -ne $r0.pic[1] -and ($r.vis[2] -lt 8 -or ($r.box[0] -eq $r.pic[0] -and $r.box[2] -eq $r.pic[2] -and $r.box[1] -ge $r.pic[1])) }) ((M 'DocHtml_Rect' @(1)))
    $win.ScrollIntoView($d.Paragraphs.Item($d.Paragraphs.Count).Range, $true)
    Check 'scroll: out of sight, the view is hidden' (WaitFor { (M 'DocHtml_State' @(1)) -like '2 False False' }) (M 'DocHtml_State' @(1))
    $win.ScrollIntoView($d.Paragraphs.Item(1).Range, $true)
    Check 'scroll: back in sight, the view is shown' (WaitShown 1)
    $win.View.Zoom.Percentage = 100
    Check 'zoom: the view takes the new size' (WaitFor { $r = Rect 1; $r.pic[2] -gt $r0.pic[2] -and $r.full[2] -eq $r.pic[2] }) ((M 'DocHtml_Rect' @(1)))
    $iw = EvJ 1 'window.innerWidth'
    Check 'zoom: the page keeps its own width' ([Math]::Abs($iw - 960) -le 1) "innerWidth $iw"
    $win.View.Zoom.Percentage = 60

    # the page that is as wide as the text
    $win.ScrollIntoView((Pic 2).Range, $true)
    Check 'page 2 (fluid) is shown' (WaitShown 2)
    $want = [Math]::Round((Pic 2).Width * 96 / 72)
    $iw = EvJ 2 'window.innerWidth'
    Check 'a fluid page is as wide as its place in the text' ([Math]::Abs($iw - $want) -le 2) "innerWidth $iw, wanted $want"
    $h0 = (Pic 2).Height
    $wasSaved = $d.Saved
    $d.Saved = $true
    [void](Ev 2 'document.getElementById("add").click()')
    Check 'a fluid page grows with its content' (WaitFor { (Pic 2).Height -gt $h0 + 20 }) ("height $h0 -> " + (Pic 2).Height)
    Check 'a page that fits itself does not make the document one to save' ($d.Saved)
    if (-not $wasSaved) { $d.Saved = $false }
    Check 'the view follows the new height' (WaitFor { $r = Rect 2; [Math]::Abs($r.full[3] - $r.pic[3]) -le 1 }) (M 'DocHtml_Rect' @(2))

    # the still pictures
    $win.ScrollIntoView($d.Paragraphs.Item(1).Range, $true)
    [void](WaitShown 1)
    $n = [int](M 'DocHtml_UpdatePictures')
    Check 'the still pictures follow what the pages show' ($n -ge 1 -and $d.InlineShapes.Count -eq 2 -and $null -ne (Pic 1) -and $null -ne (Pic 2)) "changed $n, pictures $($d.InlineShapes.Count)"
    Check 'the pages run on after that' ((WaitShown 1))
    # (a page may still be moving when its first picture is taken - a bar that grows: the second look may then
    # find it changed once more; after that nothing moves and nothing is written)
    Start-Sleep -Milliseconds 800
    [void](M 'DocHtml_UpdatePictures')
    $n2 = [int](M 'DocHtml_UpdatePictures')
    Check 'pictures that are up to date are left alone' ($n2 -eq 0) "changed $n2"

    # pause and resume
    [void](M 'DocHtml_Toggle')
    Check 'pause: the views go, the pictures show' (WaitFor { (M 'DocHtml_State' @(1)) -like '2 False*' })
    [void](M 'DocHtml_Toggle')
    Check 'resume' (WaitShown 1)
    # the tab the document adds to the ribbon: its button is pressed, the macro of the document runs
    $pr = Press-Ribbon $app 'Pause / run'
    Check 'the ribbon has the tab HTML; its button Pause / run pauses the pages' (($pr -like 'pressed*') -and (WaitFor { (M 'DocHtml_State' @(1)) -like '2 False*' })) $pr
    $pr = Press-Ribbon $app 'Pause / run'
    Check 'pressed again, the pages run again' (($pr -like 'pressed*') -and (WaitShown 1)) $pr
    if (-not (WaitShown 1 2)) { [void](M 'DocHtml_Toggle'); [void](WaitShown 1) }

    # saving
    $d.Save()
    Check 'the document saves with its pages running' ($d.Saved -and (WaitShown 1))
    Say ('        ' + (M 'DocHtml_Perf'))
    try { $d.ActiveWindow.View.Zoom.Percentage = 100 } catch {}
    $d.Close(0)
    Start-Sleep -Milliseconds 800
    $alive = $true; try { [void]$script:App.Name } catch { $alive = $false }
    Check 'Word is well after the document closed' $alive
  } catch {
    Check 'the live tests ran to the end' $false ($_.Exception.Message + ' @ line ' + $_.InvocationInfo.ScriptLineNumber)
  } finally {
    $dlg = @(Get-WdDialogs)
    Check 'no message box came up' ($dlg.Count -eq 0) ($dlg -join ' || ')
    Stop-WdWatch
    Stop-Wd
  }
}

# ------------------------------------------------------------------ a PC without the engine: the browser
if (-not $Only -or $Only -eq 'browser') {
  Say 'without the engine (the way of a Mac: the page goes to the browser)'
  $env:DOCHTML_NO_ENGINE = '1'
  $script:App = Start-Wd
  Start-WdWatch
  try {
    $script:Doc1 = Open-Doc $report
    Check 'the document says the engine is off' (WaitFor { (M 'DocHtml_Status') -like '*engineBad=True*' } 8000) (M 'DocHtml_Status')
    $file = M 'DocHtml_Export' @(1)
    Check 'the page is written for the browser' ($file -and (Test-Path -LiteralPath $file)) $file
    $snap = Join-Path (Split-Path -Parent $file) 'word-snapshot.js'
    $text = if (Test-Path -LiteralPath $snap) { [IO.File]::ReadAllText($snap) } else { '' }
    Check 'with the values the document has now' ($text.Contains('"customer":"Contoso"') -and $text.Contains('"sales":[["Quarter"') -and $text.Contains('"live":false')) ($text.Substring(0, [Math]::Min(200, $text.Length)))
    $self = [string](M 'DocHtml_SelfTest')
    Check 'the plain way of writing files (a Mac) works' ($self -like 'ok *') $self
    [void](M 'DocHtml_Check')
    $note = if ($self -match '^ok \d+ (.+)$') { Join-Path $Matches[1] 'dochtml-check.txt' } else { '' }
    $noteText = if ($note -and (Test-Path -LiteralPath $note)) { [IO.File]::ReadAllText($note) } else { '' }
    Check 'the check a person runs writes down what it found' ($noteText -like 'self test: ok *') $note
    try { $script:Doc1.ActiveWindow.View.Zoom.Percentage = 100 } catch {}
    $script:Doc1.Close(0)
  } catch {
    Check 'the browser tests ran to the end' $false ($_.Exception.Message + ' @ line ' + $_.InvocationInfo.ScriptLineNumber)
  } finally {
    Remove-Item Env:\DOCHTML_NO_ENGINE -ErrorAction SilentlyContinue
    Stop-WdWatch
    Stop-Wd
  }
}

Say ''
Say ("passed $script:Pass, failed $script:Fail" + $(if ($script:Fail) { ': ' + ($script:Failed -join '; ') } else { '' }))
exit $(if ($script:Fail) { 1 } else { 0 })
