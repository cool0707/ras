<#
.SYNOPSIS
  Runs LibreOffice's VBA compatibility tests (basic/qa/vba_tests, one file per function of
  VBA, each `doUnitTest()` returning "OK") in Excel and with `ras run --vba`, and compares
  what each returns.

.DESCRIPTION
  The tests are fetched at a fixed commit of LibreOffice into out\lo\src (they are MPL-2.0
  and are not part of this repository). Each becomes a module of one workbook made by Excel
  (`Option VBASupport 1`, which Excel does not know, is left out); the modules Excel cannot
  compile are left out (`ras excel compile`), and a module `RasLo` runs each test and writes
  what it returned. Tests that show a dialog (`MsgBox`) are not run.

.EXAMPLE
  pwsh -File tools\standin-check\lo\Check-LibreOffice.ps1
  pwsh -File tools\standin-check\lo\Check-LibreOffice.ps1 -Only abs,instr
#>
param(
    [string]$Ras = "",
    [string]$Out = "",
    [string[]]$Only = @(),
    # The commit of LibreOffice the tests are taken from.
    [string]$Commit = "44eaeaf2cd85d81f1ed6c586078113a244bec1db",
    # Excel's results of the last run (out\lo\excel.txt, the workbook in out\lo\work): only RAS runs.
    [switch]$ReuseExcel
)
$ErrorActionPreference = "Stop"
$here = $PSScriptRoot
$repo = (Resolve-Path "$here\..\..\..").Path
if (-not $Ras) { $Ras = Join-Path $repo "target\release\ras.exe" }
if (-not $Out) { $Out = Join-Path $here "..\out\lo" }
New-Item -ItemType Directory -Force $Out | Out-Null
$Out = (Resolve-Path $Out).Path
$Only = @($Only | ForEach-Object { $_ -split "," } | Where-Object { $_ })
$sjis = [Text.Encoding]::GetEncoding(932)

# 1. The tests, at the commit.
$src = Join-Path $Out "src-$($Commit.Substring(0, 8))"
if (-not (Test-Path (Join-Path $src "_test_asserts.vb"))) {
    New-Item -ItemType Directory -Force $src | Out-Null
    $list = Invoke-RestMethod "https://api.github.com/repos/LibreOffice/core/contents/basic/qa/vba_tests?ref=$Commit"
    $raw = "https://raw.githubusercontent.com/LibreOffice/core/$Commit/basic/qa"
    foreach ($f in $list | Where-Object { $_.name -like "*.vb" }) {
        Invoke-WebRequest "$raw/vba_tests/$($f.name)" -OutFile (Join-Path $src $f.name)
    }
    Invoke-WebRequest "$raw/cppunit/_test_asserts.vb" -OutFile (Join-Path $src "_test_asserts.vb")
}

# 2. The modules: a name VBA takes, without what only LibreOffice knows.
$work = Join-Path $Out "work"
$state = Join-Path $Out "state.json"
if ($ReuseExcel -and (Test-Path $state)) {
    $saved = Get-Content $state -Raw | ConvertFrom-Json -AsHashtable
    $tests = [ordered]@{}; foreach ($k in $saved.tests.Keys | Sort-Object) { $tests[$k] = $saved.tests[$k] }
    $skipped = [ordered]@{}; foreach ($k in $saved.skipped.Keys | Sort-Object) { $skipped[$k] = $saved.skipped[$k] }
    $book = Join-Path $work "Book.xlsm"
    $excelOut = Join-Path $Out "excel.txt"
}
if (-not ($ReuseExcel -and (Test-Path $state))) {
Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force $work | Out-Null
$tests = [ordered]@{}
$skipped = [ordered]@{}
# A line as Excel's VBA takes it: a character Shift_JIS cannot hold is `ChrW(…)` in a string
# (`"Stra" & ChrW(&H00DF) & "e"`, the same string) and `?` in a comment; a call of a Sub with
# its arguments in parentheses, which LibreOffice allows, says `Call`.
function Convert-Line([string]$line) {
    $out = [Text.StringBuilder]::new()
    $inString = $false
    for ($i = 0; $i -lt $line.Length; $i++) {
        $c = $line[$i]
        if ($c -eq '"') { $inString = -not $inString; [void]$out.Append($c); continue }
        if (-not $inString -and $c -eq "'") {
            $rest = $line.Substring($i)
            $kept = -join ($rest.ToCharArray() | ForEach-Object { if ($sjis.GetString($sjis.GetBytes([string]$_)) -ceq [string]$_) { $_ } else { "?" } })
            [void]$out.Append($kept)
            break
        }
        if ($sjis.GetString($sjis.GetBytes([string]$c)) -cne [string]$c) {
            if ($inString) { [void]$out.Append(('" & ChrW(&H{0:X4}) & "' -f [int]$c)) } else { [void]$out.Append("?") }
            continue
        }
        [void]$out.Append($c)
    }
    $fixed = $out.ToString()
    if ($fixed -match '^(\s*)(TestUtil\.\w+\s*\()') { $fixed = $Matches[1] + "Call " + $fixed.Substring($Matches[1].Length) }
    return $fixed
}
function Write-Module([string]$name, [string]$text, [string]$file) {
    $lines = @("Attribute VB_Name = `"$name`"") + @($text -split "`r?`n" | Where-Object { $_ -notmatch "^\s*Option\s+VBASupport" -and $_ -notmatch "^\s*Rem\s+Attribute" } | ForEach-Object { Convert-Line $_ })
    $body = ($lines -join "`r`n") + "`r`n"
    # (Excel imports a module in the code page of the system: a character it cannot hold is lost.)
    if ($sjis.GetString($sjis.GetBytes($body)) -ne $body) { return $false }
    [IO.File]::WriteAllBytes($file, $sjis.GetBytes($body))
    return $true
}
$asserts = (Get-Content (Join-Path $src "_test_asserts.vb") -Raw -Encoding utf8)
# (Each test's failures only: `TestInit` starts the text again.)
$asserts = $asserts -replace 'result = result & "Test Results"', 'result = "Test Results"'
[void](Write-Module "TestUtil" $asserts (Join-Path $work "TestUtil.bas"))
foreach ($f in Get-ChildItem $src -Filter *.vb | Where-Object { $_.Name -ne "_test_asserts.vb" } | Sort-Object Name) {
    $id = $f.BaseName
    if ($Only.Count -gt 0 -and $Only -notcontains $id) { continue }
    $text = Get-Content $f.FullName -Raw -Encoding utf8
    if ($text -notmatch "(?im)^\s*Function\s+doUnitTest") { $skipped[$id] = "doUnitTest が無い"; continue }
    if ($text -match "(?im)^[^']*\bMsgBox\b") { $skipped[$id] = "MsgBox を表示する"; continue }
    # (`LoErrRaise`: a name a RAS module can have too, without `_`.)
    $name = "Lo" + (-join ($id -split "[^A-Za-z0-9]+" | Where-Object { $_ } | ForEach-Object { $_.Substring(0, 1).ToUpper() + $_.Substring(1) }))
    if ($name.Length -gt 31) { $name = $name.Substring(0, 31) }
    if (-not (Write-Module $name $text (Join-Path $work "$name.bas"))) { $skipped[$id] = "Shift_JIS にできない文字がある"; continue }
    $tests[$id] = $name
}

function New-Runner([string[]]$names) {
    $cases = ($names | ForEach-Object { "    RasLoLine path, `"$_`", RasLoOne(`"$_`")" }) -join "`r`n"
    $ones = ($names | ForEach-Object { "        Case `"$_`": RasLoOne = $_.doUnitTest()" }) -join "`r`n"
    @"
Attribute VB_Name = "RasLo"
Option Explicit

' Runs every test; writes what each returned (one line each) to `path`, or prints it.
Public Sub RunAll(Optional ByVal path As String = "")
    If path <> "" Then CreateObject("Scripting.FileSystemObject").CreateTextFile(path, True, True).Close
$cases
End Sub

Private Sub RasLoLine(ByVal path As String, ByVal name As String, ByVal result As String)
    Dim f As Object, text As String
    text = name & vbTab & Replace(Replace(result, vbCr, ""), vbLf, " | ")
    If path = "" Then
        Debug.Print text
    Else
        ' (UTF-16: what Shift_JIS cannot hold stays as it is.)
        Set f = CreateObject("Scripting.FileSystemObject").OpenTextFile(path, 8, True, -1)
        f.WriteLine text
        f.Close
    End If
End Sub

Private Function RasLoOne(ByVal name As String) As String
    On Error GoTo Failed
    Select Case name
$ones
    End Select
    Exit Function
Failed:
    RasLoOne = "error " & Err.Number & ": " & Err.Description
End Function
"@
}

# 3. The workbook, made by Excel; the modules Excel cannot compile are left out.
$book = Join-Path $work "Book.xlsm"
function Build-Book([string[]]$names) {
    $runner = (New-Runner $names) -replace "`r?`n", "`r`n"
    [IO.File]::WriteAllBytes((Join-Path $work "RasLo.bas"), $sjis.GetBytes($runner))
    $xl = New-Object -ComObject Excel.Application
    $xl.DisplayAlerts = $false
    try {
        $wb = $xl.Workbooks.Add()
        while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
        foreach ($m in @("TestUtil") + $names + @("RasLo")) { [void]$wb.VBProject.VBComponents.Import((Join-Path $work "$m.bas")) }
        Remove-Item $book -ErrorAction SilentlyContinue
        $wb.SaveAs($book, 52)
        $wb.Close($false)
    } finally {
        $xl.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    }
}
[IO.File]::WriteAllText((Join-Path $work "ras.toml"), "[project]`nname = `"lo`"`nworkbook = `"Book.xlsm`"`n")
New-Item -ItemType Directory -Force (Join-Path $work "src") | Out-Null
$names = @($tests.Values)
for ($round = 0; $round -lt 20; $round++) {
    Build-Book $names
    $compiled = @(& $Ras excel compile --project $work 2>&1 | ForEach-Object { "$_" })
    $bad = @($names | Where-Object { $n = $_; $compiled | Where-Object { $_ -match "\b$n\b" } })
    if ($LASTEXITCODE -eq 0 -or $bad.Count -eq 0) { break }
    foreach ($b in $bad) {
        $id = ($tests.GetEnumerator() | Where-Object { $_.Value -eq $b }).Key
        $skipped[$id] = "Excel でコンパイルできない: " + (($compiled | Where-Object { $_ -match "\b$b\b" } | Select-Object -First 1) -replace "\s+", " ")
        $tests.Remove($id)
    }
    $names = @($tests.Values)
}

# 4. Excel.
$excelOut = Join-Path $Out "excel.txt"
Remove-Item $excelOut -ErrorAction SilentlyContinue
$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($book)
    [void]$xl.Run("'Book.xlsm'!RasLo.RunAll", $excelOut)
    $wb.Close($false)
} finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
@{ tests = $tests; skipped = $skipped } | ConvertTo-Json -Depth 3 | Set-Content $state -Encoding utf8NoBOM
}
$excel = @{}
foreach ($l in [IO.File]::ReadAllLines($excelOut, [Text.Encoding]::Unicode)) { $p = $l -split "`t", 2; $excel[$p[0]] = $p[1] }

# 5. RAS.
$rasOut = @(& $Ras run --vba $book --vba-dir (Join-Path $work "converted") --no-diff RasLo.RunAll 2>&1 | ForEach-Object { "$_" })
$standin = @{}
foreach ($l in $rasOut) { if ($l -match "^(Lo\w+)\t(.*)$") { $standin[$Matches[1]] = $Matches[2] } }
$notes = @($rasOut | Where-Object { $_ -notmatch "^(Lo\w+)\t" -and $_ -notmatch "^\[ras\]" })

# 6. What each returned.
$rows = foreach ($id in $tests.Keys) {
    $n = $tests[$id]
    $e = $excel[$n]; $r = $standin[$n]
    [pscustomobject]@{ test = $id; excel = $e; ras = $r; same = ($e -ceq $r) }
}
# (A test LibreOffice expects otherwise than Excel does is compared with what Excel says.)
$both = @($rows | Where-Object { $_.excel -eq "OK" -and $_.ras -eq "OK" })
$asExcel = @($rows | Where-Object { $_.excel -ne "OK" -and $_.same })
$rasWrong = @($rows | Where-Object { -not $_.same })
Write-Host ("Excel と RAS の両方で OK: {0} 本" -f $both.Count) -ForegroundColor Green
Write-Host ("Excel でも OK でなく、RAS も Excel と同じ結果: {0} 本（LibreOffice の期待が Excel と違う）" -f $asExcel.Count) -ForegroundColor Green
foreach ($x in $asExcel) { Write-Host ("  {0}: {1}" -f $x.test, $x.excel) }
Write-Host ("Excel と違う: {0} 本" -f $rasWrong.Count) -ForegroundColor Yellow
foreach ($x in $rasWrong) { Write-Host ("  {0}:`n    RAS   {1}`n    Excel {2}" -f $x.test, $x.ras, $x.excel) -ForegroundColor Yellow }
Write-Host ("動かさなかったもの: {0} 本" -f $skipped.Count)
foreach ($k in $skipped.Keys) { Write-Host ("  {0}: {1}" -f $k, $skipped[$k]) }
if ($notes.Count -gt 0) { Write-Host "ras run --vba:"; $notes | Where-Object { $_ -notmatch "^\s|^warning|^$" } | Select-Object -First 40 | ForEach-Object { Write-Host "  $_" } }
@{ commit = $Commit; rows = $rows; skipped = $skipped; notes = $notes } | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $Out "results.json") -Encoding utf8NoBOM
exit ([int]($rasWrong.Count -gt 0))
