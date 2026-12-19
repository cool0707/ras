<#
.SYNOPSIS
  Runs the same RAS programs on the stand-in for Excel (ras_book.node) and on Excel itself
  (ras_com.node), and compares what they print and the workbooks they leave.

.EXAMPLE
  pwsh -File tools\standin-check\Check-StandIn.ps1
  pwsh -File tools\standin-check\Check-StandIn.ps1 -Only clipboard,more -KeepExcel
  pwsh -File tools\standin-check\Check-StandIn.ps1 -Only vba -Record
#>
param(
    [string]$Ras = "",
    [string]$Target = "",
    [string]$Out = "",
    [string[]]$Only = @(),
    [switch]$KeepExcel,
    # The VBA scenarios (vba/): write what Excel printed into vba\expected.txt.
    [switch]$Record
)
$ErrorActionPreference = "Stop"
$here = $PSScriptRoot
$repo = (Resolve-Path "$here\..\..").Path
if (-not $Target) { $Target = Join-Path $repo "target\release" }
if (-not $Ras) { $Ras = Join-Path $Target "ras.exe" }
if (-not $Out) { $Out = Join-Path $here "out" }
$comDll = Join-Path $Target "ras_com.dll"
$bookDll = Join-Path $Target "ras_book.dll"
foreach ($f in $Ras, $comDll, $bookDll) { if (-not (Test-Path $f)) { throw "$f がありません（cargo build --release）" } }

# Each scenario: the project, the entry point, and whether the workbooks are compared.
$scenarios = @(
    @{ name = "rebuild"; project = "cells"; entry = "Main.rebuild" }
    @{ name = "dates"; project = "cells"; entry = "Main.dates" }
    @{ name = "sheets"; project = "cells"; entry = "Main.sheets" }
    @{ name = "failing"; project = "cells"; entry = "Main.failing" }
    @{ name = "insertAndDelete"; project = "cells"; entry = "Main.insertAndDelete" }
    @{ name = "clipboard"; project = "cells"; entry = "Main.clipboard" }
    @{ name = "sortAndFilter"; project = "cells"; entry = "Main.sortAndFilter" }
    @{ name = "formats"; project = "cells"; entry = "Main.formats" }
    @{ name = "manual"; project = "cells"; entry = "Main.manual" }
    @{ name = "more"; project = "cells"; entry = "Main.more" }
    @{ name = "files"; project = "cells"; entry = "Tools.files" }
    @{ name = "dictionary"; project = "cells"; entry = "Tools.dictionary" }
    @{ name = "regex"; project = "cells"; entry = "Tools.regex" }
    # The same questions asked of VBA in Excel (Probe.bas), which is what both should answer.
    @{ name = "probe"; project = "cells"; entry = "Probe.probe"; vba = "Probe.RunProbe" }
    # The order of the events: the VBA build in Excel against the stand-in.
    @{ name = "events.run"; project = "events"; entry = "Main.run"; packed = $true }
    @{ name = "events.sheets"; project = "events"; entry = "Main.sheets"; packed = $true }
    @{ name = "events.links"; project = "events"; entry = "Main.links"; packed = $true }
    # Shapes, controls and notes (a workbook of their own: New-ShapesSeed).
    @{ name = "shapes.names"; project = "shapes"; entry = "Main.names" }
    @{ name = "shapes.notes"; project = "shapes"; entry = "Main.notes" }
    @{ name = "shapes.insertRows"; project = "shapes"; entry = "Main.insertRows" }
    @{ name = "shapes.deleteRows"; project = "shapes"; entry = "Main.deleteRows" }
    @{ name = "shapes.insertColumns"; project = "shapes"; entry = "Main.insertColumns" }
    @{ name = "shapes.deleteColumns"; project = "shapes"; entry = "Main.deleteColumns" }
    @{ name = "shapes.cells"; project = "shapes"; entry = "Main.cells" }
    @{ name = "shapes.sizes"; project = "shapes"; entry = "Main.sizes" }
)
$Only = @($Only | ForEach-Object { $_ -split "," } | Where-Object { $_ })   # -File passes `a,b` as one string
if ($Only.Count -gt 0) { $scenarios = @($scenarios | Where-Object { $Only -contains $_.name }) }

# The VBA of a workbook run as it is (`ras run --vba`, spec §14.10.12) against VBA in Excel:
# the entries of vba\expected.txt (`== Module.Sub`), what Excel printed for each, and the
# differences known (vba\known.txt).
$vbaDir = Join-Path $here "vba"
$vbaExpected = [ordered]@{}
$current = $null
foreach ($l in (Get-Content (Join-Path $vbaDir "expected.txt") -Encoding utf8)) {
    if ($l.StartsWith("#")) { continue }
    if ($l.StartsWith("== ")) { $current = $l.Substring(3); $vbaExpected[$current] = [System.Collections.Generic.List[string]]::new(); continue }
    if ($null -ne $current) { $vbaExpected[$current].Add($l) }
}
$vbaKnown = @{}
foreach ($l in (Get-Content (Join-Path $vbaDir "known.txt") -Encoding utf8)) {
    if ($l.StartsWith("#") -or -not $l.Trim()) { continue }
    $parts = $l -split "\s+", 3
    $vbaKnown["$($parts[0]) $($parts[1])"] = $parts[2]
}
$vbaEntries = @($vbaExpected.Keys | Where-Object { $Only.Count -eq 0 -or $Only -contains "vba" -or $Only -contains "vba.$_" })

Remove-Item $Out -Recurse -Force -ErrorAction SilentlyContinue
$work = Join-Path $Out "work"
New-Item -ItemType Directory -Force $work, "$Out\standin", "$Out\excel" | Out-Null
$bookAddon = Join-Path $Out "ras_book.node"
Copy-Item $bookDll $bookAddon
# The addons as Node loads them: copies of what cargo built (a `.node` left in target\ may be old).
$comAddon = Join-Path $Out "ras_com.node"
Copy-Item $comDll $comAddon

function Invoke-Node([string]$dir, [string]$entry, [hashtable]$vars) {
    $psi = [System.Diagnostics.ProcessStartInfo]::new("node")
    $psi.ArgumentList.Add("--enable-source-maps")
    $psi.ArgumentList.Add((Join-Path $dir "build\debug\ras-main.js"))
    $psi.ArgumentList.Add($entry)
    $psi.WorkingDirectory = $dir
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    $psi.StandardErrorEncoding = [System.Text.Encoding]::UTF8
    foreach ($k in "RAS_COM_ADDON", "RAS_BOOK_ADDON", "RAS_MOCK_HOST", "RAS_WORKBOOKS", "RAS_DIALOGS", "RAS_RUN_REPORT", "RAS_ANSWERS") { $psi.Environment.Remove($k) | Out-Null }
    foreach ($k in $vars.Keys) { $psi.Environment[$k] = $vars[$k] }
    $p = [System.Diagnostics.Process]::Start($psi)
    $err = $p.StandardError.ReadToEndAsync()
    $stdout = $p.StandardOutput.ReadToEnd()
    if (-not $p.WaitForExit(120000)) { $p.Kill(); $stdout += "`n<timeout>" }
    $lines = @($stdout -split "`r?`n" | Where-Object { $_ -ne "" -and -not $_.StartsWith("[ras]") })
    @{ lines = $lines; stderr = $err.Result.Trim(); code = $p.ExitCode }
}

# The workbook of the shapes scenarios: shapes of several kinds (one renamed, one with a name
# like a default one), a group, form and ActiveX controls, and notes made out of row order.
function New-ShapesSeed([string]$file) {
    Add-Type -AssemblyName System.Drawing
    $png = Join-Path $work "pic.png"
    $bmp = [System.Drawing.Bitmap]::new(40, 30)
    $g = [System.Drawing.Graphics]::FromImage($bmp); $g.Clear([System.Drawing.Color]::SteelBlue); $g.Dispose()
    $bmp.Save($png, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
    $missing = [System.Reflection.Missing]::Value
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = "Sheet1"
    $ws.Range("A1").Formula = "見出し"
    $ws.Rows.Item(4).RowHeight = 30
    $ws.Columns.Item(3).ColumnWidth = 15
    $sh = $ws.Shapes
    [void]$sh.AddShape(1, 60, 20, 100, 40)                          # Rectangle 1
    $oval = $sh.AddShape(9, 200, 50, 80, 60)                        # Oval 2
    $t = $sh.AddTextbox(1, 30, 120, 120, 30)                        # TextBox 3
    $t.TextFrame.Characters().Text = "テキスト"
    [void]$sh.AddLine(10, 200, 150, 260)                            # Straight Connector 4
    $callout = $sh.AddShape(110, 300, 150, 90, 40)                  # Line Callout 1 5
    [void]$sh.AddPicture($png, $false, $true, 320, 10, 40, 30)      # Picture 7
    $sh.AddShape(5, 400, 80, 60, 30).Name = "MyBox"
    $sh.AddShape(1, 400, 130, 60, 30).Name = "正方形/長方形 99"
    $g1 = $sh.AddShape(1, 450, 200, 40, 20); $g2 = $sh.AddShape(9, 500, 220, 40, 20)
    [void]$sh.Range([object[]]@($g1.Name, $g2.Name)).Group()        # Group 12
    $oval.Placement = 2      # xlMove
    $callout.Placement = 3   # xlFreeFloating
    [void]$sh.AddFormControl(0, 20, 300, 80, 24)                    # Button 1
    [void]$sh.AddFormControl(1, 120, 300, 90, 18)                   # Check Box 2
    [void]$sh.AddFormControl(2, 220, 300, 90, 18)                   # Drop Down 3
    [void]$ws.OLEObjects().Add("Forms.CommandButton.1", $missing, $false, $false, $missing, $missing, $missing, 330, 300, 90, 24)
    [void]$ws.OLEObjects().Add("Forms.CheckBox.1", $missing, $false, $false, $missing, $missing, $missing, 440, 300, 90, 20)
    [void]$ws.Range("C5").AddComment("三つ目の行")                  # Comment 6
    [void]$ws.Range("A2").AddComment("一つ目")                      # Comment 7
    [void]$ws.Range("E1").AddComment("最初の行")                    # Comment 8
    $ws.Range("A2").Comment.Visible = $true
    $wb.SaveAs($file, 51)
    $wb.Close($false)
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $true
$xl.DisplayAlerts = $false
$results = @()
try {
    # The workbook the programs start from, written by Excel.
    $seed = Join-Path $work "seed.xlsx"
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = "Sheet1"
    # As formulas (text): PowerShell 7 does not pass a number to a property it has passed a string to.
    $rows = @(@("顧客", "担当", "単価", "数量"), @("A社", "佐藤", "100", "2"), @("B社", "鈴木", "250.5", "4"), @("C社", "佐藤", "30", "3"))
    for ($r = 0; $r -lt 4; $r++) { for ($c = 0; $c -lt 4; $c++) { $ws.Cells.Item($r + 1, $c + 1).Formula = $rows[$r][$c] } }
    $ws.Range("C2:C4").NumberFormat = "#,##0.00"
    $wb.SaveAs($seed, 51)
    $wb.Close($false)
    $seeds = @{ cells = $seed; events = $seed }
    if ($scenarios | Where-Object { $_.project -eq "shapes" }) {
        $seeds.shapes = Join-Path $work "shapes-seed.xlsx"
        New-ShapesSeed $seeds.shapes
    }

    foreach ($name in ($scenarios.project | Sort-Object -Unique)) {
        Copy-Item (Join-Path $here $name) (Join-Path $work $name) -Recurse
        Copy-Item $seeds[$name] (Join-Path $work "$name\Book.xlsx")
        & $Ras build --target js --project (Join-Path $work $name)
        if ($LASTEXITCODE -ne 0) { throw "ras build --target js ($name) が失敗しました" }
    }

    foreach ($s in $scenarios) {
        $dir = Join-Path $work $s.project
        $book = Join-Path $dir "Book.xlsx"
        $seed = $seeds[$s.project]
        Write-Host "== $($s.name)" -ForegroundColor Cyan

        Copy-Item $seed $book -Force
        $saved = Join-Path $Out "standin\$($s.name)"
        $a = Invoke-Node $dir $s.entry @{ RAS_BOOK_ADDON = $bookAddon; RAS_WORKBOOKS = $saved }

        Copy-Item $seed $book -Force
        $excelBook = Join-Path $Out "excel\$($s.name).xlsx"
        if ($s.packed) {
            # Excel raises its events for VBA only: the VBA build, written into a copy of the
            # workbook, is run as a macro, and what it returns is what it would have printed.
            # (A compile error of the VBA stops Excel in the VBA editor, and this script with it.)
            $packed = Join-Path $dir "Packed.xlsm"
            if (-not (Test-Path $packed)) {
                & $Ras pack --project $dir --convert --output $packed | Out-Null
                if ($LASTEXITCODE -ne 0) { throw "ras pack ($($s.name)) が失敗しました" }
            }
            $macroBook = Join-Path $dir "Run.xlsm"
            Copy-Item $packed $macroBook -Force
            $wb = $xl.Workbooks.Open($macroBook)
            # Deleting a sheet asks; the alerts can be on again after the macro before.
            $xl.DisplayAlerts = $false
            $text = "$($xl.Run("Run.xlsm!$($s.entry)"))"
            $b = @{ lines = @($text -split "`r?`n" | Where-Object { $_ -ne "" }); stderr = ""; code = 0 }
            $excelBook = $null
            $xl.EnableEvents = $false
        } else {
            $wb = $xl.Workbooks.Open($book)
            $b = Invoke-Node $dir $s.entry @{ RAS_COM_ADDON = $comAddon; RAS_DIALOGS = "dismiss" }
            $xl.CutCopyMode = 0
            $xl.Calculation = -4105
            $xl.ScreenUpdating = $true
            try { $wb.SaveCopyAs($excelBook) } catch { Write-Host "  SaveCopyAs: $_" -ForegroundColor Yellow }
        }
        foreach ($open in @($xl.Workbooks)) { $open.Close($false) }
        $xl.EnableEvents = $true

        # VBA itself, in a module imported into the same workbook.
        $v = $null
        if ($s.vba) {
            Copy-Item $seed $book -Force
            $wb = $xl.Workbooks.Open($book)
            $bas = Join-Path $work "Probe.bas"
            [IO.File]::WriteAllText($bas, ((Get-Content (Join-Path $here "Probe.bas") -Raw) -replace "`r?`n", "`r`n"), [Text.Encoding]::ASCII)
            [void]$wb.VBProject.VBComponents.Import($bas)
            $v = @("$($xl.Run($s.vba))" -split "`n" | Where-Object { $_ -ne "" })
            foreach ($open in @($xl.Workbooks)) { $open.Close($false) }
        }

        $n = [Math]::Max($a.lines.Count, $b.lines.Count)
        if ($v) { $n = [Math]::Max($n, $v.Count) }
        $diffs = @()
        for ($i = 0; $i -lt $n; $i++) {
            $x = if ($i -lt $a.lines.Count) { $a.lines[$i] } else { "<なし>" }
            $y = if ($i -lt $b.lines.Count) { $b.lines[$i] } else { "<なし>" }
            $z = if ($null -eq $v) { $null } elseif ($i -lt $v.Count) { $v[$i] } else { "<なし>" }
            if ($x -cne $y -or ($null -ne $z -and $x -cne $z)) { $diffs += @{ line = $i + 1; standin = $x; excel = $y; vba = $z } }
        }
        foreach ($d in $diffs) {
            Write-Host ("  {0,2}: 代役  {1}" -f $d.line, $d.standin) -ForegroundColor Yellow
            Write-Host ("      Excel {0}" -f $d.excel) -ForegroundColor Yellow
            if ($null -ne $d.vba) { Write-Host ("      VBA   {0}" -f $d.vba) -ForegroundColor Yellow }
        }
        foreach ($side in @(@("代役", $a), @("Excel", $b))) {
            if ($side[1].code -ne 0 -or $side[1].stderr) { Write-Host "  $($side[0]) の終了コード $($side[1].code): $($side[1].stderr)" -ForegroundColor Yellow }
        }

        $bookDiff = $null
        $standinBook = Join-Path $saved "Book.xlsx"
        if ($null -eq $excelBook) {
        } elseif ((Test-Path $standinBook) -and (Test-Path $excelBook)) {
            $bookDiff = @(& $Ras book diff $standinBook $excelBook 2>&1 | ForEach-Object { "$_" })
            if ($LASTEXITCODE -ne 0) { $bookDiff | ForEach-Object { Write-Host "  book: $_" -ForegroundColor Yellow } } else { $bookDiff = @() }
        } elseif (Test-Path $excelBook) {
            Write-Host "  代役はブックを保存していません（変更なし）"
        }
        if ($diffs.Count -eq 0 -and -not $bookDiff) { Write-Host "  同じ" -ForegroundColor Green }
        $results += @{ name = $s.name; entry = $s.entry; standin = $a; excel = $b; printed = $diffs; book = $bookDiff }
    }

    if ($vbaEntries.Count -gt 0) {
        $vw = Join-Path $work "vba"
        New-Item -ItemType Directory -Force $vw | Out-Null
        # (Standard modules, and class modules: `*.cls` with their `VERSION 1.0 CLASS` header.)
        $modules = @(Get-ChildItem $vbaDir | Where-Object { $_.Extension -in ".bas", ".cls" } | Sort-Object Name)
        $crlf = { param($t) $t -replace "`r?`n", "`r`n" }
        # The workbook with the VBA as written, made by Excel.
        $book = Join-Path $vw "Book.xlsm"
        $wb = $xl.Workbooks.Add()
        while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
        $wb.Worksheets.Item(1).Name = "Sheet1"
        foreach ($m in $modules) {
            $bas = Join-Path $vw $m.Name
            [IO.File]::WriteAllText($bas, (& $crlf (Get-Content $m.FullName -Raw)), [Text.Encoding]::ASCII)
            [void]$wb.VBProject.VBComponents.Import($bas)
        }
        $wb.SaveAs($book, 52)
        $wb.Close($false)
        # The same VBA with `Debug.Print` written to a file (`Print #` prints as `Debug.Print`
        # does), and a macro that runs an entry and notes the error that no handler took.
        $capture = Join-Path $vw "Capture.xlsm"
        $wb = $xl.Workbooks.Open($book)
        foreach ($m in $modules) {
            $wb.VBProject.VBComponents.Remove($wb.VBProject.VBComponents.Item($m.BaseName))
            $bas = Join-Path $vw "print-$($m.Name)"
            $text = (Get-Content $m.FullName -Raw) -replace "(?i)\bDebug\.Print\b", "Print #RasOut,"
            [IO.File]::WriteAllText($bas, (& $crlf $text), [Text.Encoding]::ASCII)
            [void]$wb.VBProject.VBComponents.Import($bas)
        }
        $cases = ($vbaEntries | ForEach-Object { "        Case `"$_`": $_" }) -join "`n"
        $runner = @"
Attribute VB_Name = "RasCapture"
Option Explicit
Public RasOut As Integer

Public Function RasRun(ByVal entry As String, ByVal path As String) As String
    ' Not the empty string: PowerShell 7 fails on the null BSTR it is returned as.
    RasRun = "done"
    RasOut = FreeFile
    Open path For Output As #RasOut
    On Error GoTo Failed
    Select Case entry
$cases
    End Select
    Close #RasOut
    Exit Function
Failed:
    Print #RasOut, "error " & Err.Number
    Close #RasOut
End Function
"@
        $bas = Join-Path $vw "RasCapture.bas"
        [IO.File]::WriteAllText($bas, (& $crlf $runner), [Text.Encoding]::ASCII)
        [void]$wb.VBProject.VBComponents.Import($bas)
        $wb.SaveAs($capture, 52)
        $wb.Close($false)

        $recorded = [ordered]@{}
        foreach ($entry in $vbaEntries) {
            $name = "vba.$entry"
            Write-Host "== $name" -ForegroundColor Cyan
            # Excel.
            $run = Join-Path $vw "Run.xlsm"
            Copy-Item $capture $run -Force
            $printed = Join-Path $vw "printed.txt"
            Remove-Item $printed -ErrorAction SilentlyContinue
            $wb = $xl.Workbooks.Open($run)
            $xl.DisplayAlerts = $false
            # `End` in the macro: Excel's Run fails with 0x800A9C68 (the files are closed, what
            # was printed is there).
            try { [void]$xl.Run("Run.xlsm!RasCapture.RasRun", $entry, $printed) }
            catch { if ("$_" -notmatch "800A9C68") { throw } }
            $excelBook = Join-Path $Out "excel\$name.xlsm"
            try { $wb.SaveCopyAs($excelBook) } catch { Write-Host "  SaveCopyAs: $_" -ForegroundColor Yellow }
            foreach ($open in @($xl.Workbooks)) { $open.Close($false) }
            $b = @(if (Test-Path $printed) { [IO.File]::ReadAllLines($printed, [Text.Encoding]::GetEncoding(932)) })
            while ($b.Count -gt 0 -and $b[-1] -eq "") { $b = @($b[0..($b.Count - 2)]) }
            $recorded[$entry] = $b
            # The stand-in: `ras run --vba` on the workbook Excel made.
            $converted = Join-Path $vw "converted"
            $json = & $Ras run --vba $book --vba-dir $converted --json $entry 2>$null
            $report = $null
            try { $report = ($json -join "`n") | ConvertFrom-Json } catch { }
            $a = @()
            $standinBook = $null
            if ($null -eq $report) {
                $a = @("<ras run --vba が結果を返しませんでした>")
            } else {
                $a = @($report.printed | ForEach-Object { "$_" -split "`n" })
                if ($report.error) { $a += "error $($report.error.code)" }
                foreach ($w in @($report.workbooks)) {
                    if ($w.file) {
                        $standinBook = Join-Path $Out "standin\$name.xlsm"
                        Copy-Item (Join-Path $converted $w.file) $standinBook -Force
                    }
                }
            }
            $want = @($vbaExpected[$entry])
            $n = [Math]::Max([Math]::Max($a.Count, $b.Count), $want.Count)
            $diffs = @()
            for ($i = 0; $i -lt $n; $i++) {
                $x = if ($i -lt $a.Count) { $a[$i] } else { "<なし>" }
                $y = if ($i -lt $b.Count) { $b[$i] } else { "<なし>" }
                $z = if ($i -lt $want.Count) { $want[$i] } else { "<なし>" }
                $known = $vbaKnown["$entry $($i + 1)"]
                if ($x -cne $y -and -not $known) { $diffs += @{ line = $i + 1; standin = $x; excel = $y } }
                elseif ($x -cne $y) { Write-Host ("  {0,2}: 既知の違い（{1}）: 代役 {2} / Excel {3}" -f ($i + 1), $known, $x, $y) }
                if ($y -cne $z -and -not $Record) { Write-Host ("  {0,2}: expected.txt と違う: Excel {1} / expected {2}（-Record で書き直す）" -f ($i + 1), $y, $z) -ForegroundColor Magenta }
            }
            foreach ($d in $diffs) {
                Write-Host ("  {0,2}: 代役  {1}" -f $d.line, $d.standin) -ForegroundColor Yellow
                Write-Host ("      Excel {0}" -f $d.excel) -ForegroundColor Yellow
            }
            $bookDiff = $null
            if ($standinBook -and (Test-Path $excelBook)) {
                $bookDiff = @(& $Ras book diff $standinBook $excelBook 2>&1 | ForEach-Object { "$_" })
                if ($LASTEXITCODE -ne 0) { $bookDiff | ForEach-Object { Write-Host "  book: $_" -ForegroundColor Yellow } } else { $bookDiff = @() }
            }
            if ($diffs.Count -eq 0 -and -not $bookDiff) { Write-Host "  同じ" -ForegroundColor Green }
            $results += @{ name = $name; entry = $entry; standin = @{ lines = $a }; excel = @{ lines = $b }; printed = $diffs; book = $bookDiff }
        }
        if ($Record) {
            # The comments at the top stay; the entries are written as Excel printed them.
            $head = @(Get-Content (Join-Path $vbaDir "expected.txt") -Encoding utf8 | Where-Object { $_.StartsWith("#") })
            $body = foreach ($k in $vbaExpected.Keys) {
                "== $k"
                if ($recorded.Contains($k)) { $recorded[$k] } else { $vbaExpected[$k] }
            }
            [IO.File]::WriteAllText((Join-Path $vbaDir "expected.txt"), ((@($head) + @($body)) -join "`n") + "`n", [Text.UTF8Encoding]::new($false))
            Write-Host "vba\expected.txt を Excel の出力で書き直しました"
        }
    }
} finally {
    if (-not $KeepExcel) {
        # Whatever went wrong, Excel is not left running.
        try { $xl.EnableEvents = $false; foreach ($open in @($xl.Workbooks)) { $open.Close($false) } } catch { }
        try { $xl.Quit() } catch { }
    }
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
$results | ConvertTo-Json -Depth 6 | Set-Content (Join-Path $Out "results.json") -Encoding utf8NoBOM
$bad = @($results | Where-Object { $_.printed.Count -gt 0 -or $_.book })
Write-Host ("{0} 本中 {1} 本に違い（{2}）" -f $results.Count, $bad.Count, (Join-Path $Out "results.json"))
exit ([int]($bad.Count -gt 0))
