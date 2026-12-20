# P08-B2: Windows desktop Excel smoke test on a disposable copy of a generated
# English benchmark fixture. Requires locally installed desktop Excel.
# Linux CI can record a skip without starting Excel. Use a new output directory.
[CmdletBinding(DefaultParameterSetName="Run")]
param(
    [Parameter(Mandatory=$true,ParameterSetName="Run")][string]$Fixture,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [Parameter(ParameterSetName="Run")][ValidateSet("bespoke","pair")][string]$Family="bespoke",
    [Parameter(ParameterSetName="Run")][ValidateSet(1000,10000,50000)][int]$Rows=1000,
    [Parameter(Mandatory=$true,ParameterSetName="Skip")][switch]$RecordNotRun,
    [Parameter(Mandatory=$true,ParameterSetName="Skip")][ValidateNotNullOrEmpty()][string]$Reason
)
$ErrorActionPreference="Stop"
if (Test-Path -LiteralPath $OutputDirectory) { throw "Choose a new output directory." }
if ($RecordNotRun) {
    $dest=(New-Item -ItemType Directory -Path $OutputDirectory).FullName
    $report=[ordered]@{
        family=$null; rows=$null; fixture_sha256=$null
        platform=[Environment]::OSVersion.VersionString
        excel_version=$null; excel_build=$null; tests=@()
        result="NOT RUN"; visual_print_mobile="NOT RUN"; reason=$Reason
    }
    $report | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $dest "excel-evidence.json") -Encoding UTF8
    return
}
$src=(Resolve-Path -LiteralPath $Fixture).Path
if ([IO.Path]::GetFileName($src) -ne "$Family-$Rows.xlsx") { throw "Use the matching generated benchmark fixture." }
$dest=(New-Item -ItemType Directory -Path $OutputDirectory).FullName
$copy=Join-Path $dest "excel-test.xlsx"
Copy-Item -LiteralPath $src -Destination $copy
$originalHash=(Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash
$report=[ordered]@{
    family=$Family; rows=$Rows; fixture_sha256=$originalHash
    platform=[Environment]::OSVersion.VersionString
    excel_version=$null; excel_build=$null; tests=@()
    result="NOT RUN"; visual_print_mobile="NOT RUN"
}
$excel=$null; $wb=$null; $sheet=$null; $raw=$null; $table=$null; $listRow=$null
function Add-Result([string]$Name,[double]$Elapsed,[string]$Status) {
    $script:report.tests+=@([ordered]@{name=$Name; seconds=[Math]::Round($Elapsed,3); status=$Status})
}
function Timed([string]$Name,[scriptblock]$Action) {
    $watch=[Diagnostics.Stopwatch]::StartNew()
    try { & $Action; Add-Result $Name $watch.Elapsed.TotalSeconds "PASS" }
    catch { Add-Result $Name $watch.Elapsed.TotalSeconds "FAIL"; throw }
}
function Assert-Value([string]$Address,[double]$Expected) {
    $actual=$script:sheet.Range($Address).Value2
    if ($null -eq $actual -or $actual -is [string] -or [Math]::Abs([double]$actual-$Expected) -gt [Math]::Max(1e-10,[Math]::Abs($Expected)*1e-12)) {
        throw "$Address expected $Expected, observed $actual"
    }
}
function Assert-Totals([int]$Count,[double]$Num,[double]$Den) {
    if ($Family -eq "bespoke") {
        Assert-Value "B5" $Count
        Assert-Value "B9" $Num
        Assert-Value "B10" ($Num/$Den)
        Assert-Value "B6" 0
    } else {
        Assert-Value "B11" $Count
        Assert-Value "B13" $Den
        Assert-Value "B14" $Num
        Assert-Value "B15" ($Num/$Den)
        Assert-Value "B12" 0
    }
}
function Attach-Sheets {
    if ($Family -eq "bespoke") {
        $script:raw=$script:wb.Worksheets.Item(1)
        $script:sheet=$script:wb.Worksheets.Item(2)
        $script:table=$script:raw.ListObjects.Item("CustomInput")
    } else {
        $script:sheet=$script:wb.Worksheets.Item(1)
        $script:raw=$script:wb.Worksheets.Item(2)
        $script:table=$script:raw.ListObjects.Item("LiveInput")
    }
}
function Assert-Table([int]$Count) {
    if ($script:table.ListRows.Count -ne $Count) { throw "Unexpected table row count" }
}
try {
    $excel=New-Object -ComObject Excel.Application
    $excel.Visible=$false
    # Disable macros, events and link updating for this known synthetic copy.
    $excel.AutomationSecurity=3
    $excel.EnableEvents=$false
    $excel.DisplayAlerts=$false
    $excel.AskToUpdateLinks=$false
    $report.excel_version=$excel.Version
    $report.excel_build=$excel.Build
    Timed "open_copy" { $script:wb=$script:excel.Workbooks.Open($copy,0,$false); Attach-Sheets }
    $excel.Calculation=-4105
    $cycles=$Rows/4
    $num=$cycles*60
    $den=$cycles*180
    Timed "full_recalculation" { $script:excel.CalculateFullRebuild(); Assert-Table $Rows; Assert-Totals $Rows $num $den }
    Timed "append_and_propagate" {
        $script:listRow=$script:table.ListRows.Add()
        $r=$script:listRow.Range
        $r.Cells.Item(1,1).Value2="QA-NEW-0001"
        $r.Cells.Item(1,2).Value2=[double]([DateTime]::new(2026,1,2).ToOADate())
        if ($Family -eq "bespoke") {
            $r.Cells.Item(1,3).Value2=[double]7
            $r.Cells.Item(1,4).Value2=[double]20
            if (-not $r.Cells.Item(1,5).HasFormula -or -not $r.Cells.Item(1,6).HasFormula) { throw "Missing propagated formula" }
        } else {
            $r.Cells.Item(1,3).Value2="Product A"
            $r.Cells.Item(1,4).Value2=[double]7
            $r.Cells.Item(1,5).Value2=[double]20
            if (-not $r.Cells.Item(1,6).HasFormula -or -not $r.Cells.Item(1,7).HasFormula) { throw "Missing propagated formula" }
        }
        $script:excel.Calculate()
        Assert-Table ($Rows+1); Assert-Totals ($Rows+1) ($num+7) ($den+20)
    }
    Timed "edit_and_recalculate" {
        $c=if ($Family -eq "bespoke") {3} else {4}
        $script:listRow.Range.Cells.Item(1,$c).Value2=[double]9
        $script:excel.Calculate()
        Assert-Totals ($Rows+1) ($num+9) ($den+20)
    }
    Timed "delete_and_recalculate" {
        $script:listRow.Delete()
        $script:excel.Calculate()
        Assert-Table $Rows; Assert-Totals $Rows $num $den
    }
    Timed "save_copy" { $script:wb.Save(); $script:wb.Close($false); $script:wb=$null }
    Timed "reopen_and_verify" {
        $script:wb=$script:excel.Workbooks.Open($copy,0,$false)
        Attach-Sheets
        $script:excel.CalculateFullRebuild()
        Assert-Table $Rows; Assert-Totals $Rows $num $den
    }
    if ((Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash -ne $originalHash) { throw "Original fixture changed" }
    $report.result="PASS"
} catch {
    if ($null -eq $excel) {
        $report.reason="Excel COM could not start"
    } else {
        $report.result="FAIL"
    }
    $report.error=$_.Exception.Message
    throw
} finally {
    if ($null -ne $wb) { try { $wb.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    foreach ($obj in @($listRow,$table,$raw,$sheet,$wb,$excel)) {
        if ($null -ne $obj -and [Runtime.InteropServices.Marshal]::IsComObject($obj)) {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj)
        }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    $report | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $dest "excel-evidence.json") -Encoding UTF8
}
