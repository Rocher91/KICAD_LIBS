#Requires -Version 5.1
<#
.SYNOPSIS
  Creates an MPS BOM from KiCad CSV using an EXISTING MPS .xls file as the Excel template.
  Runs on Windows with Microsoft Excel installed. No third-party Python packages.
  The template is opened read-only; output is always written as a NEW .xlsx file.
  The workbook's sheets, formatting, cell styles, logos, print setup, borders and widths
  are carried over by Excel itself. Only BOM data cells and (if necessary) body rows change.
.EXAMPLE
  .\Convert_KiCad_CSV_to_MPS_Exact.ps1 -Csv .\TEST_BOM_DNP.csv `
    -Template .\EVTM5SPD0GX_MEM_SOCKETS_00A_Bom.xls -Output .\TEST_BOM_DNP_MPS.xlsx
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$Csv,
    [Parameter(Mandatory=$true)][string]$Template,
    [Parameter(Mandatory=$true)][string]$Output,
    [string]$SheetName = '',
    [string]$DnpYes = 'Yes',
    [string]$DnpNo = 'No'
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$columns = @('Item','Reference','Quantity','Value','Description','Manufacturer',
             'Manufacturer Part Number','Footprint','Supplier','Supplier Part Number',
             'MPS PN','FARNELL','MOUSER','DIGIKEY','NoMounted','Package')
function Normalize-Column([object]$name) {
    if ($null -eq $name) { return '' }
    return ([string]$name -replace '[^a-zA-Z0-9]','').ToLowerInvariant()
}
function Release-Com($obj) {
    if ($null -ne $obj) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($obj) } catch {} }
}
$csvPath = (Resolve-Path -LiteralPath $Csv).Path
$templatePath = (Resolve-Path -LiteralPath $Template).Path
$outPath = [System.IO.Path]::GetFullPath($Output)
if ([string]::Equals($templatePath, $outPath, [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Output must be different from the original template file.'
}
if ([IO.Path]::GetExtension($outPath).ToLowerInvariant() -ne '.xlsx') {
    throw 'Output must have the .xlsx extension.'
}
if (Test-Path -LiteralPath $outPath) { throw "Output file already exists: $outPath (nothing overwritten)" }
$records = @(Import-Csv -LiteralPath $csvPath -Delimiter ',' -Encoding UTF8)
if ($records.Count -eq 0) { throw 'The KiCad CSV has no component rows.' }
$headers = @($records[0].PSObject.Properties.Name)
foreach ($required in @('Reference','Value','Quantity')) {
    if (-not ($headers | Where-Object { (Normalize-Column $_) -eq (Normalize-Column $required) })) {
        throw "The KiCad CSV is missing column: $required. Check delimiter ',' and header names."
    }
}
$inputMap = @{}
foreach($h in $headers) { $inputMap[(Normalize-Column $h)] = $h }
$excel = $null; $wb = $null; $sheet = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false
    $wb = $excel.Workbooks.Open($templatePath, 0, $true)

    # Auto-locate the BOM header row without hardcoding the source sheet layout.
    $candidates = @()
    foreach ($ws in $wb.Worksheets) {
        if ($SheetName -and $ws.Name -ne $SheetName) { continue }
        for ($r = 1; $r -le 100; $r++) {
            $colMap = @{}
            for ($c = 1; $c -le 60; $c++) {
                $key = Normalize-Column $ws.Cells.Item($r,$c).Value2
                if ($key -eq 'package') { $key = 'package' }
                if ($key -and -not $colMap.ContainsKey($key)) { $colMap[$key] = $c }
            }
            $score = 0
            foreach ($name in $columns) { if ($colMap.ContainsKey((Normalize-Column $name))) { $score++ } }
            if ($score -ge 12 -and $colMap.ContainsKey('reference') -and $colMap.ContainsKey('quantity')) {
                $candidates += [pscustomobject]@{ Sheet = $ws; Row = $r; Map = $colMap; Score = $score }
            }
        }
    }
    if ($candidates.Count -eq 0) {
        throw 'Could not identify a header row with at least 12/16 MPS columns. The original template layout needs inspection; no output was produced.'
    }
    $best = $candidates | Sort-Object Score -Descending | Select-Object -First 1
    $sheet = $best.Sheet; $headerRow = [int]$best.Row; $target = $best.Map
    Write-Host "MPS template: $($sheet.Name) | header row: $headerRow | matched columns: $($best.Score)/16"
    if ($best.Score -lt 16) {
        $missing = @($columns | Where-Object { -not $target.ContainsKey((Normalize-Column $_)) })
        throw "Template is missing these columns: $($missing -join ', '). No changes made."
    }

    $refCol = [int]$target['reference']; $itemCol = [int]$target['item']
    $startRow = $headerRow + 1
    # Detect the contiguous data region, stopping before blank/footer sections.
    $oldCount = 0
    for ($r = $startRow; $r -lt $startRow + 10000; $r++) {
        $ref = [string]$sheet.Cells.Item($r,$refCol).Value2
        $item = [string]$sheet.Cells.Item($r,$itemCol).Value2
        if ([string]::IsNullOrWhiteSpace($ref) -and [string]::IsNullOrWhiteSpace($item)) { break }
        $oldCount++
    }
    Write-Host "Existing data rows: $oldCount | new KiCad rows: $($records.Count)"
    if ($records.Count -gt $oldCount) {
        $diff = $records.Count - $oldCount
        $insertAt = $startRow + $oldCount
        if ($oldCount -gt 0) {
            # Insert complete body rows BEFORE any footer. Excel updates formulas/references.
            $sheet.Rows.Item("${insertAt}:$($insertAt + $diff - 1)").Insert() | Out-Null
            $modelRow = $insertAt - 1
            for ($r = $insertAt; $r -lt $insertAt + $diff; $r++) {
                $sheet.Rows.Item($modelRow).Copy() | Out-Null
                $sheet.Rows.Item($r).PasteSpecial(-4122) | Out-Null # xlPasteFormats only
                $sheet.Rows.Item($r).RowHeight = $sheet.Rows.Item($modelRow).RowHeight
            }
            # Excel COM en Windows PowerShell 5.1: no asignar Boolean a XlCutCopyMode.
            # $excel.CutCopyMode = $false
        } else {
            # Header followed by no existing BOM data; use the rows immediately below.
            Write-Warning 'No existing body rows were detected. Inspect the output formatting before release.'
        }
    }
    # Clean old BOM values, while retaining original formatting and all non-BOM cells.
    $clearCount = [Math]::Max($oldCount, $records.Count)
    for ($r = $startRow; $r -lt $startRow + $clearCount; $r++) {
        foreach($name in $columns) {
            $c = [int]$target[(Normalize-Column $name)]
            $sheet.Cells.Item($r, $c).ClearContents()
        }
    }
    for ($i = 0; $i -lt $records.Count; $i++) {
        $record = $records[$i]; $r = $startRow + $i
        foreach ($name in $columns) {
            $key = Normalize-Column $name
            $value = ''
            if ($name -eq 'NoMounted') {
                $dnpHeader = if ($inputMap.ContainsKey('nomounted')) { $inputMap['nomounted'] } elseif ($inputMap.ContainsKey('dnp')) { $inputMap['dnp'] } else { $null }
                $raw = if ($dnpHeader) { [string]$record.$dnpHeader } else { '' }
                $value = if ($raw.Trim().ToLowerInvariant() -in @('dnp','yes','true','1','x','si','sí')) { $DnpYes } else { $DnpNo }
            } elseif ($inputMap.ContainsKey($key)) {
                $sourceName = $inputMap[$key]; $value = [string]$record.$sourceName
            } elseif ($name -eq 'Item') {
                $value = [string]($i+1)
            }
            $c = [int]$target[$key]
            $cell = $sheet.Cells.Item($r,$c)
            if ($name -in @('Item','Quantity') -and $value -match '^\d+$') {
                $cell.Value2 = [double]$value
            } else {
                # MPN/Supplier codes must stay as text (leading zeros preserved).
                $cell.NumberFormat = '@'
                $cell.Value2 = $value
            }
        }
    }
    $outputDir = Split-Path -Parent $outPath
    if (-not (Test-Path -LiteralPath $outputDir)) { New-Item -ItemType Directory -Force -Path $outputDir | Out-Null }
    # 51 = xlsx. Excel itself retains workbook formatting far more faithfully
    # than rebuilding it in Python from scratch.
    $wb.SaveAs($outPath, 51)
    Write-Host "CREATED: $outPath" -ForegroundColor Green
    Write-Host 'Open in Excel and verify merged regions, formulas, print layout, and body-row formatting before releasing to manufacturing.'
} finally {
    if ($null -ne $wb) { try { $wb.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    Release-Com $sheet
    Release-Com $wb
    Release-Com $excel
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
