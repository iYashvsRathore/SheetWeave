<#
.SYNOPSIS
  Opens every generated scenario workbook in Microsoft Excel and checks that it loads without
  repair and matches manifest.json: sheet names and order, last used row per sheet, charts,
  pivot tables, tables and the VBA project.

.DESCRIPTION
  Optional local check for Windows machines with Excel installed; CI cannot run it.
  Macros are force-disabled (AutomationSecurity = msoAutomationSecurityForceDisable) before any
  workbook is opened, files are opened read-only, and nothing is saved.

.EXAMPLE
  npm run fixtures; powershell -ExecutionPolicy Bypass -File scripts/verify-fixtures-excel.ps1
#>
param(
  [string]$FixturesDir = (Join-Path $PSScriptRoot '..\test\fixtures\generated')
)

$ErrorActionPreference = 'Stop'
$manifestPath = Join-Path $FixturesDir 'manifest.json'
if (-not (Test-Path -LiteralPath $manifestPath)) {
  throw "Fixtures not found at $manifestPath. Run 'npm run fixtures' first."
}
$manifest = Get-Content -Raw -LiteralPath $manifestPath | ConvertFrom-Json
$started = Get-Date
$results = New-Object System.Collections.Generic.List[object]

$excel = New-Object -ComObject Excel.Application
try {
  $excel.AutomationSecurity = 3 # msoAutomationSecurityForceDisable: never run macros
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  $excel.ScreenUpdating = $false
  $excel.EnableEvents = $false

  foreach ($scenario in $manifest.scenarios) {
    foreach ($side in @('base', 'current', 'incoming')) {
      $relative = $scenario.files.$side
      if (-not $relative) { continue }
      $expect = $scenario.expect.$side
      $path = (Resolve-Path -LiteralPath (Join-Path $FixturesDir $relative)).Path
      $problems = New-Object System.Collections.Generic.List[string]
      $workbook = $null
      try {
        # Open(FileName, UpdateLinks = 0, ReadOnly = True)
        $workbook = $excel.Workbooks.Open($path, 0, $true)
        $names = @()
        foreach ($sheet in $workbook.Worksheets) { $names += $sheet.Name }
        $expectedNames = @($expect.sheets | ForEach-Object { $_.name })
        if (($names -join '|') -ne ($expectedNames -join '|')) {
          $problems.Add("sheets [$($names -join ', ')] expected [$($expectedNames -join ', ')]")
        }
        $charts = 0; $pivots = 0; $tables = 0
        foreach ($sheetExpect in $expect.sheets) {
          $sheet = $workbook.Worksheets.Item($sheetExpect.name)
          $used = $sheet.UsedRange
          $lastRow = $used.Row + $used.Rows.Count - 1
          if ($lastRow -ne [int]$sheetExpect.lastRow) {
            $problems.Add("$($sheetExpect.name): last row $lastRow expected $($sheetExpect.lastRow)")
          }
          $charts += $sheet.ChartObjects().Count
          $pivots += $sheet.PivotTables().Count
          $tables += $sheet.ListObjects.Count
        }
        if ($charts -ne [int]$expect.charts) { $problems.Add("charts $charts expected $($expect.charts)") }
        if ($pivots -ne [int]$expect.pivotTables) { $problems.Add("pivot tables $pivots expected $($expect.pivotTables)") }
        if ($tables -ne [int]$expect.tables) { $problems.Add("tables $tables expected $($expect.tables)") }
        if ([bool]$workbook.HasVBProject -ne [bool]$expect.macroEnabled) {
          $problems.Add("HasVBProject $($workbook.HasVBProject) expected $($expect.macroEnabled)")
        }
      } catch {
        $problems.Add("Excel could not open the file: $($_.Exception.Message)")
      } finally {
        if ($null -ne $workbook) {
          $workbook.Close($false)
          [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
        }
      }
      $results.Add([pscustomobject]@{
        File   = $relative
        Result = $(if ($problems.Count -eq 0) { 'PASS' } else { 'FAIL' })
        Detail = ($problems -join '; ')
      })
    }
  }
} finally {
  $excel.Quit()
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}

# Excel writes a repair log (errorNNN.xml) to %TEMP% whenever it has to repair a file.
$repairLogs = @(Get-ChildItem -LiteralPath $env:TEMP -Filter 'error*.xml' -ErrorAction SilentlyContinue |
  Where-Object { $_.LastWriteTime -ge $started })

$results | Format-Table -AutoSize -Wrap | Out-String -Width 200 | Write-Output
$failed = @($results | Where-Object { $_.Result -ne 'PASS' }).Count
if ($repairLogs.Count -gt 0) {
  Write-Output "Excel wrote repair logs: $($repairLogs.FullName -join ', ')"
  $failed += $repairLogs.Count
}
Write-Output "$($results.Count - @($results | Where-Object { $_.Result -ne 'PASS' }).Count) of $($results.Count) workbooks passed."
if ($failed -gt 0) { exit 1 }
