# Build stats_kitchen_wagon.json from *-JP-Reviews-*.xlsx and *-product-images.zip in this folder
$ErrorActionPreference = 'Stop'
$base = Split-Path -Parent $MyInvocation.MyCommand.Path

function Find-StarColumn($ws) {
  $rows = [int]$ws.UsedRange.Rows.Count
  $cols = [int]$ws.UsedRange.Columns.Count
  $bestC = 8
  $bestScore = 0
  for ($c = 1; $c -le $cols; $c++) {
    $score = 0
    $maxR = [Math]::Min($rows, 120)
    for ($r = 2; $r -le $maxR; $r++) {
      $v = $ws.Cells.Item($r, $c).Value2
      if ($null -ne $v) {
        $n = 0
        if ($v -is [double] -or $v -is [int]) { $n = [double]$v }
        elseif ($v -is [string]) {
          $tmp = 0.0
          if ([double]::TryParse($v, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$tmp)) { $n = $tmp }
        }
        if ($n -ge 1 -and $n -le 5) { $score++ }
      }
    }
    if ($score -gt $bestScore) { $bestScore = $score; $bestC = $c }
  }
  return @{ Col = $bestC; Score = $bestScore }
}

$asinStats = @{}
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false

try {
  Get-ChildItem -LiteralPath $base -Filter '*-JP-Reviews-*.xlsx' | ForEach-Object {
    $path = $_.FullName
    $wb = $xl.Workbooks.Open($path)
    $ws = $wb.Worksheets.Item(1)
    $meta = Find-StarColumn $ws
    $starCol = $meta.Col
    $rows = [int]$ws.UsedRange.Rows.Count
    for ($r = 2; $r -le $rows; $r++) {
      $asin = [string]$ws.Cells.Item($r, 1).Text.Trim()
      if (-not $asin) { continue }
      $raw = $ws.Cells.Item($r, $starCol).Value2
      if ($null -eq $raw) { continue }
      $star = 0
      if ($raw -is [double] -or $raw -is [int]) { $star = [int][Math]::Round([double]$raw) }
      else {
        $dv = 0.0
        if (-not [double]::TryParse([string]$raw, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$dv)) { continue }
        $star = [int][Math]::Round($dv)
      }
      if ($star -lt 1 -or $star -gt 5) { continue }

      if (-not $asinStats.ContainsKey($asin)) {
        $asinStats[$asin] = [ordered]@{
          ASIN       = $asin
          Reviews    = 0
          Stars      = [System.Collections.ArrayList]@()
          Low12      = 0
          High45     = 0
          ByStar     = @(0, 0, 0, 0, 0, 0)
          SourceFile = $_.Name
        }
      }
      $o = $asinStats[$asin]
      $o.Reviews++
      [void]$o.Stars.Add($star)
      $o.ByStar[$star]++
      if ($star -le 2) { $o.Low12++ }
      if ($star -ge 4) { $o.High45++ }
    }
    $wb.Close($false)
  }
}
finally {
  $xl.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}

$zipMap = @{}
Get-ChildItem -LiteralPath $base -Filter '*-product-images.zip' | ForEach-Object {
  $a = ($_.BaseName -replace '-product-images$', '')
  $zipMap[$a] = $_.Name
}

$list = @(
  foreach ($k in $asinStats.Keys) {
    $o = $asinStats[$k]
    $avg = 0.0
    if ($o.Stars.Count -gt 0) { $avg = ($o.Stars | Measure-Object -Average).Average }
    [pscustomobject]@{
      ASIN           = $o.ASIN
      Reviews        = $o.Reviews
      Avg            = [Math]::Round($avg, 2)
      Low12          = $o.Low12
      High45         = $o.High45
      Low12Pct       = if ($o.Reviews -gt 0) { [Math]::Round(100.0 * $o.Low12 / $o.Reviews, 1) } else { 0 }
      High45Pct      = if ($o.Reviews -gt 0) { [Math]::Round(100.0 * $o.High45 / $o.Reviews, 1) } else { 0 }
      ByStar         = $o.ByStar[1..5]
      Zip            = $zipMap[$o.ASIN]
      SourceXlsx     = $o.SourceFile
    }
  }
) | Sort-Object Reviews -Descending

$totalReviews = ($list | Measure-Object -Property Reviews -Sum).Sum
$wSum = 0.0
$w = 0.0
foreach ($row in $list) {
  $wSum += [double]$row.Reviews * [double]$row.Avg
  $w += [double]$row.Reviews
}
$mAvg = if ($w -gt 0) { [Math]::Round($wSum / $w, 2) } else { 0 }
$totalLow = ($list | Measure-Object -Property Low12 -Sum).Sum
$mLowPct = if ($totalReviews -gt 0) { [Math]::Round(100.0 * $totalLow / $totalReviews, 1) } else { 0 }

# image counts keyed by zip basename ASIN
$imageCounts = @{}
Get-ChildItem -LiteralPath $base -Filter '*-product-images.zip' | ForEach-Object {
  $a = ($_.BaseName -replace '-product-images$', '')
  $tmp = Join-Path $env:TEMP ("kw_zip_" + [Guid]::NewGuid().ToString('N'))
  New-Item -ItemType Directory -Path $tmp | Out-Null
  try {
    Expand-Archive -LiteralPath $_.FullName -DestinationPath $tmp -Force
    $n = (Get-ChildItem -LiteralPath $tmp -Recurse -File | Where-Object { $_.Extension -match '\.(jpe?g|png|gif|webp)$' }).Count
    $imageCounts[$a] = $n
  }
  finally { Remove-Item -LiteralPath $tmp -Recurse -Force }
}

$out = [ordered]@{
  Generated    = (Get-Date -Format 'yyyy-MM-dd HH:mm')
  Category     = 'kitchen-wagon-bin-storage'
  AsinCount    = $list.Count
  TotalReviews = $totalReviews
  MarketAvg    = $mAvg
  Low12Pct     = $mLowPct
  Rows         = @(
    foreach ($row in $list) {
      [ordered]@{
        ASIN    = $row.ASIN
        Reviews = $row.Reviews
        Avg     = ('{0:N2}' -f $row.Avg)
        Low12   = $row.Low12
        High45  = $row.High45
        Images  = $(if ($imageCounts.ContainsKey($row.ASIN)) { $imageCounts[$row.ASIN] } else { $null })
      }
    }
  )
  Detail       = @($list | ForEach-Object { $_ })
  ImageByZipAsin = $imageCounts
}

$jsonPath = Join-Path $base 'stats_kitchen_wagon.json'
$out | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $jsonPath -Encoding UTF8
Write-Host "Wrote $jsonPath"
