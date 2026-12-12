<#
.SYNOPSIS
  What can be checked without Word, in a few seconds: the PowerShell scripts parse, the code files are plain
  ASCII, the batch file has the line ends cmd.exe wants, the C# of the test tools compiles the way the scripts
  compile it, the static check of the VBA finds nothing, the documents point at files that exist, the places
  that name the version agree, and the documents of the repository carry no name of a person and no folder of
  a PC. Runs on any Windows (also in GitHub Actions). Changes nothing.
  The pages in a document are checked by run-tests.ps1, which needs Word.
.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File tests\check-static.ps1
#>
# Plain ASCII on purpose (Windows PowerShell 5.1 reads a file without a byte order mark in the old code page).
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$script:Fails = 0
$script:Count = 0
function Check([string]$Name, $Ok, [string]$Detail = '') {
  $script:Count++
  if ($Ok) { [Console]::Out.WriteLine("  ok    $Name") } else { $script:Fails++; [Console]::Out.WriteLine("  FAIL  $Name   $Detail") }
}
function Get-Files([string]$Pattern) {
  return @(Get-ChildItem -LiteralPath $root -Recurse -File -Filter $Pattern -Force | Where-Object { $_.FullName.Substring($root.Length) -notmatch '\\(\.git|\.claude|node_modules|__pycache__)\\' -and $_.FullName.Substring($root.Length) -notmatch '^\\tests\\(out|fixtures)\\' })
}
function Rel([string]$Full) { return $Full.Substring($root.Length).TrimStart('\') }
function Read-Text([string]$Path) { return [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8) }

# ---- 1. every script parses
$bad = @()
$scripts = Get-Files '*.ps1'
foreach ($f in $scripts) {
  $tokens = $null; $errors = $null
  [void][Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tokens, [ref]$errors)
  if ($errors -and $errors.Count -gt 0) { $bad += ((Rel $f.FullName) + ': ' + $errors[0].Message) }
}
Check ("PowerShell scripts parse ($($scripts.Count))") ($bad.Count -eq 0) ($bad -join ' | ')

# ---- 2. code files are plain ASCII, VBA lines are short enough, batch files have the line ends of Windows
$bad = @(); $n = 0
foreach ($pat in '*.ps1', '*.cs', '*.bas', '*.cls', '*.cmd') {
  foreach ($f in (Get-Files $pat)) {
    $n++
    $bytes = [IO.File]::ReadAllBytes($f.FullName)
    for ($i = 0; $i -lt $bytes.Length; $i++) { if ($bytes[$i] -gt 126 -or ($bytes[$i] -lt 32 -and $bytes[$i] -ne 9 -and $bytes[$i] -ne 10 -and $bytes[$i] -ne 13)) { $bad += ((Rel $f.FullName) + ' (byte ' + $i + ')'); break } }
  }
}
Check ("code files are plain ASCII without control characters ($n)") ($bad.Count -eq 0) ($bad -join ' | ')
$bad = @()
foreach ($pat in '*.bas', '*.cls') {
  foreach ($f in (Get-Files $pat)) {
    $k = 0
    foreach ($line in [IO.File]::ReadAllLines($f.FullName)) { $k++; if ($line.Length -gt 1000) { $bad += ((Rel $f.FullName) + ':' + $k) } }
  }
}
Check 'VBA lines are at most 1000 characters' ($bad.Count -eq 0) ($bad -join ' | ')
$bad = @()
foreach ($f in (Get-Files '*.cmd')) {
  $t = [IO.File]::ReadAllText($f.FullName)
  if ($t -match "(?<!`r)`n") { $bad += (Rel $f.FullName) }
}
Check 'batch files have CR LF line ends' ($bad.Count -eq 0) ($bad -join ' | ')

# ---- 3. the C# of the test tools compiles the way wd_core.ps1 compiles it
$cs = Join-Path $root 'scripts\cs\DeskKit.cs'
$ok = $false; $why = ''
try { Add-Type -Path $cs -ReferencedAssemblies System.Drawing -ErrorAction Stop; $ok = $true } catch { $why = $_.Exception.Message }
Check 'scripts\cs\DeskKit.cs compiles' $ok $why

# ---- 4. the VBA: a static check without Word (names that are declared, words VBA keeps for itself, blocks that close)
$py = $null
foreach ($c in 'python', 'py') { if (Get-Command $c -ErrorAction SilentlyContinue) { $py = $c; break } }
if ($py) {
  $o = & $py (Join-Path $root 'tests\lint_vba.py') 2>&1 | Out-String
  Check 'the static check of the VBA finds nothing' ($LASTEXITCODE -eq 0 -and $o -match ' 0 finding\(s\)') ($o.Trim() -replace '\s+', ' ')
} else {
  [Console]::Out.WriteLine('  note  no Python on this PC: the VBA check and the builder tests were left out')
}
# what only Word for Windows can compile stays out of the Mac's way
$bad = @()
foreach ($f in (Get-Files '*.bas')) {
  $depth = 0; $mac = $false; $k = 0
  foreach ($line in [IO.File]::ReadAllLines($f.FullName)) {
    $k++
    $t = $line.Trim()
    if ($t -match '^#If\s+Mac\b') { $depth++; $mac = $true; continue }
    if ($t -match '^#If\b') { $depth++; continue }
    if ($t -match '^#Else\b' -and $depth -eq 1) { $mac = $false; continue }
    if ($t -match '^#End If\b') { $depth--; if ($depth -eq 0) { $mac = $false }; continue }
    # outside "#If Mac ... #Else": only inside the Windows branch may a line name a Windows library
    if ($t -match '^(Private |Public )?Declare\b' -and $t -match 'Lib "(user32|kernel32|gdi32|ole32|oleaut32|shell32|shlwapi|advapi32|WebView2Loader|combase)') {
      if ($depth -eq 0 -or $mac) { $bad += ((Rel $f.FullName) + ':' + $k) }
    }
  }
}
Check 'Windows libraries are declared only where a Mac does not compile' ($bad.Count -eq 0) ($bad -join ' | ')

# ---- 5. the places that name the version agree
$version = ((Read-Text (Join-Path $root 'VERSION')).Trim() -split '\s+')[1]
$vba = Read-Text (Join-Path $root 'scripts\vba\modDocHtml.bas')
$pyText = Read-Text (Join-Path $root 'scripts\html2word.py')
$log = Read-Text (Join-Path $root 'CHANGELOG.md')
$first = [regex]::Match($log, '(?m)^## \[?(\d+\.\d+\.\d+)')
Check "the version $version is the same in VERSION, the macros, the builder and the first entry of CHANGELOG.md" ($vba.Contains('DH_VERSION As String = "' + $version + '"') -and $pyText.Contains("VERSION = '" + $version + "'") -and $first.Success -and $first.Groups[1].Value -eq $version) $first.Value

# ---- 6. the documents point at files that exist
$bad = @()
foreach ($f in (Get-Files '*.md')) {
  $text = Read-Text $f.FullName
  foreach ($m in [regex]::Matches($text, '\]\((?!https?:|mailto:|#)([^)#\s]+)(#[^)]*)?\)')) {
    $target = [Uri]::UnescapeDataString($m.Groups[1].Value)
    $full = Join-Path (Split-Path -Parent $f.FullName) $target
    if (-not (Test-Path -LiteralPath $full)) { $bad += ((Rel $f.FullName) + ' -> ' + $target) }
  }
}
Check 'links in the documents lead to files that are there' ($bad.Count -eq 0) (($bad | Select-Object -First 6) -join ' | ')

# ---- 7. the built documents of the repository: no name of a person, no folder of a PC
Add-Type -AssemblyName System.IO.Compression.FileSystem
$bad = @(); $n = 0
foreach ($f in (Get-Files '*.doc?')) {
  $n++
  $zip = [IO.Compression.ZipFile]::OpenRead($f.FullName)
  try {
    foreach ($e in $zip.Entries) {
      if ($e.FullName -notmatch '\.(xml|rels)$') { continue }
      $r = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
      $t = $r.ReadToEnd(); $r.Dispose()
      if ($t -match '<dc:creator>[^<]+</dc:creator>|<cp:lastModifiedBy>[^<]+</cp:lastModifiedBy>|<Company>[^<]+</Company>|<Manager>[^<]+</Manager>') { $bad += ((Rel $f.FullName) + ': a name in ' + $e.FullName) }
      if ($t -match '(?i)[A-Z]:\\Users\\|/Users/[^/"<]+/') { $bad += ((Rel $f.FullName) + ': a folder of a PC in ' + $e.FullName) }
    }
  } finally { $zip.Dispose() }
}
Check ("the documents of the repository carry no name and no folder of a PC ($n)") ($bad.Count -eq 0) (($bad | Select-Object -First 6) -join ' | ')

[Console]::Out.WriteLine('')
[Console]::Out.WriteLine("passed $($script:Count - $script:Fails), failed $($script:Fails)")
exit $(if ($script:Fails) { 1 } else { 0 })
