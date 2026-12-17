<#
.SYNOPSIS
  Opens every merged workbook written by `npm run merged` in Microsoft Excel and checks that it loads
  without repair and that Excel sees the merge result: sheet names and order, every cell value and
  formula, the VBA project, and for the layout-shift scenario the moved name, conditional format,
  validation, note, hyperlink, chart series and merged cells, plus the recalculated total.

.DESCRIPTION
  Optional local check for Windows machines with Excel installed; CI cannot run it. Macros are
  force-disabled before any workbook is opened, files are opened read-only, and nothing is saved.

.EXAMPLE
  npm run merged; powershell -ExecutionPolicy Bypass -File scripts/verify-merged-excel.ps1
#>
param(
  [string]$MergedDir = (Join-Path $PSScriptRoot '..\test\fixtures\generated\merged')
)

$ErrorActionPreference = 'Stop'
$manifestPath = Join-Path $MergedDir 'manifest.json'
if (-not (Test-Path -LiteralPath $manifestPath)) {
  throw "Merged workbooks not found at $manifestPath. Run 'npm run merged' first."
}
$manifest = Get-Content -Raw -LiteralPath $manifestPath | ConvertFrom-Json
$started = Get-Date
$results = New-Object System.Collections.Generic.List[object]

function Test-Cell($expected, $value, $formula) {
  if ($expected -eq '#pivot#') { return $true }
  if ($null -eq $expected) { return ($null -eq $value -or "$value" -eq '') }
  if ($expected -is [string] -and $expected.StartsWith('=')) { return $formula -eq $expected }
  if ($expected -is [bool]) { return $value -eq $expected }
  if ($expected -is [string]) { return "$value" -eq $expected }
  return [math]::Abs([double]$value - [double]$expected) -lt 1e-9
}

$excel = New-Object -ComObject Excel.Application
try {
  $excel.AutomationSecurity = 3 # msoAutomationSecurityForceDisable: never run macros
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  $excel.ScreenUpdating = $false
  $excel.EnableEvents = $false

  foreach ($entry in $manifest.files) {
    $path = (Resolve-Path -LiteralPath (Join-Path $MergedDir $entry.file)).Path
    $problems = New-Object System.Collections.Generic.List[string]
    $workbook = $null
    try {
      $workbook = $excel.Workbooks.Open($path, 0, $true)
      $names = @()
      foreach ($sheet in $workbook.Worksheets) { $names += $sheet.Name }
      $expectedNames = @($entry.sheets | ForEach-Object { $_.name })
      if (($names -join '|') -ne ($expectedNames -join '|')) {
        $problems.Add("sheets [$($names -join ', ')] expected [$($expectedNames -join ', ')]")
      }
      foreach ($sheetExpect in $entry.sheets) {
        $sheet = $workbook.Worksheets.Item($sheetExpect.name)
        $rows = @($sheetExpect.rows)
        $width = 1
        foreach ($row in $rows) { if (@($row).Count -gt $width) { $width = @($row).Count } }
        if ($rows.Count -eq 0) { continue }
        $range = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item($rows.Count, $width))
        $values = $range.Value2
        $formulas = $range.Formula
        $bad = 0
        for ($r = 0; $r -lt $rows.Count; $r++) {
          $row = @($rows[$r])
          for ($c = 0; $c -lt $width; $c++) {
            $expected = if ($c -lt $row.Count) { $row[$c] } else { $null }
            $value = if ($rows.Count -eq 1 -and $width -eq 1) { $values } else { $values[($r + 1), ($c + 1)] }
            $formula = if ($rows.Count -eq 1 -and $width -eq 1) { $formulas } else { $formulas[($r + 1), ($c + 1)] }
            if (-not (Test-Cell $expected $value $formula)) {
              $bad++
              if ($bad -le 3) { $problems.Add("$($sheetExpect.name)!$($sheet.Cells.Item($r + 1, $c + 1).Address($false, $false)) differs") }
            }
          }
        }
        if ($bad -gt 3) { $problems.Add("$($sheetExpect.name): $bad cells differ") }
      }
      if ([bool]$workbook.HasVBProject -ne [bool]$entry.macroEnabled) {
        $problems.Add("HasVBProject $($workbook.HasVBProject) expected $($entry.macroEnabled)")
      }
      foreach ($check in @($entry.checks)) {
        $actual = $null
        switch ($check.kind) {
          'name' { $actual = $workbook.Names.Item($check.cell).RefersTo }
          'conditionalFormat' { $actual = $workbook.Worksheets.Item($check.sheet).Cells.FormatConditions.Item(1).AppliesTo.Address() }
          'validation' { $actual = $workbook.Worksheets.Item($check.sheet).Cells.SpecialCells(-4174).Address() }
          'note' { $actual = $workbook.Worksheets.Item($check.sheet).Comments.Item(1).Parent.Address() }
          'hyperlink' { $actual = $workbook.Worksheets.Item($check.sheet).Hyperlinks.Item(1).Range.Address() }
          'chartSeries' { $actual = $workbook.Worksheets.Item($check.sheet).ChartObjects(1).Chart.SeriesCollection(1).Formula }
          'mergeArea' { $actual = $workbook.Worksheets.Item($check.sheet).Range($check.cell).MergeArea.Address() }
          'value' { $actual = $workbook.Worksheets.Item($check.sheet).Range($check.cell).Value2 }
        }
        if ("$actual" -ne "$($check.expected)") {
          $problems.Add("$($check.kind): '$actual' expected '$($check.expected)'")
        }
      }
    } catch {
      $problems.Add("Excel could not open or inspect the file: $($_.Exception.Message)")
    } finally {
      if ($null -ne $workbook) {
        $workbook.Close($false)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
      }
    }
    $results.Add([pscustomobject]@{
      File   = $entry.file
      Result = $(if ($problems.Count -eq 0) { 'PASS' } else { 'FAIL' })
      Detail = ($problems -join '; ')
    })
  }
} finally {
  $excel.Quit()
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}

$repairLogs = @(Get-ChildItem -LiteralPath $env:TEMP -Filter 'error*.xml' -ErrorAction SilentlyContinue |
  Where-Object { $_.LastWriteTime -ge $started })

$results | Format-Table -AutoSize -Wrap | Out-String -Width 220 | Write-Output
$failed = @($results | Where-Object { $_.Result -ne 'PASS' }).Count
if ($repairLogs.Count -gt 0) {
  Write-Output "Excel wrote repair logs: $($repairLogs.FullName -join ', ')"
  $failed += $repairLogs.Count
}
Write-Output "$($results.Count - @($results | Where-Object { $_.Result -ne 'PASS' }).Count) of $($results.Count) merged workbooks passed. Blocked merges: $(@($manifest.blocked).Count)."
if ($failed -gt 0) { exit 1 }
