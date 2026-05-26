# Build JSON stats from 15000以上 folder (reviews xlsx + image zips)
$ErrorActionPreference = 'Stop'
$anchor = Get-ChildItem -LiteralPath 'C:\Users\Me\Desktop\amzom' -Recurse -Filter 'B0B2RD48WH-JP-Reviews-*.xlsx' -ErrorAction SilentlyContinue |
  Where-Object { $_.DirectoryName -match '15000' } |
  Select-Object -First 1
if (-not $anchor) { throw 'Could not locate 15000+ review xlsx under Desktop\amzom' }
$base = $anchor.DirectoryName
$outDir = $anchor.Directory.Parent.FullName
$outPath = Join-Path $outDir 'stats_15000.json'

function Get-SharedStrings([string]$extractRoot) {
  $path = Join-Path $extractRoot 'xl\sharedStrings.xml'
  if (-not (Test-Path $path)) { return @() }
  $xml = [xml](Get-Content -LiteralPath $path -Encoding UTF8)
  $list = New-Object System.Collections.Generic.List[string]
  foreach ($si in $xml.sst.si) {
    if ($null -ne $si.t) {
      $list.Add([string]$si.t.'#text') | Out-Null
    }
    elseif ($null -ne $si.r) {
      $parts = foreach ($r in $si.r) { [string]$r.t.'#text' }
      $list.Add(-join $parts) | Out-Null
    }
    else { $list.Add('') | Out-Null }
  }
  return ,$list.ToArray()
}

function Get-ColumnMap([string]$sheetPath, [string[]]$strings) {
  $xml = [xml](Get-Content -LiteralPath $sheetPath -Encoding UTF8)
  $row1 = $xml.worksheet.sheetData.row | Where-Object { $_.r -eq '1' } | Select-Object -First 1
  if (-not $row1) { return @{} }
  $map = @{}
  foreach ($c in $row1.c) {
    $addr = $c.r
    $col = ($addr -replace '\d','')
    $val = $null
    if ($c.t -eq 's' -and $c.v) {
      $idx = [int]$c.v
      $val = $strings[$idx]
    }
    elseif ($c.v) { $val = [string]$c.v }
    if ($val) { $map[$col] = $val }
  }
  return $map
}

function ColumnLetterToIndex([string]$letter) {
  $sum = 0
  foreach ($ch in $letter.ToCharArray()) {
    $sum = $sum * 26 + ([int][char]$ch - [int][char]'A' + 1)
  }
  return $sum - 1
}

function Parse-CellRef([string]$ref) {
  if ($ref -match '^([A-Z]+)(\d+)$') {
    return @{ Col = $Matches[1]; Row = [int]$Matches[2] }
  }
  return $null
}

function Get-ReviewRows([string]$sheetPath, [string[]]$strings) {
  $xml = [xml](Get-Content -LiteralPath $sheetPath -Encoding UTF8)
  $map = Get-ColumnMap $sheetPath $strings
  $starCol = ($map.GetEnumerator() | Where-Object { $_.Value -eq '星評価' } | Select-Object -First 1).Key
  if (-not $starCol) { $starCol = 'G' }
  $starIdx = ColumnLetterToIndex $starCol

  $rows = @{}
  foreach ($row in $xml.worksheet.sheetData.row) {
    $rn = [int]$row.r
    if ($rn -le 1) { continue }
    $star = $null
    foreach ($c in $row.c) {
      $p = Parse-CellRef $c.r
      if (-not $p) { continue }
      if ($p.Col -ne $starCol) { continue }
      if ($c.t -eq 's' -and $c.v) {
        $si = [int]$c.v
        $txt = $strings[$si]
        if ($txt -match '^(\d)') { $star = [double]$Matches[1] }
      }
      elseif ($c.v -ne $null -and $c.v -ne '') {
        $star = [double]$c.v
      }
    }
    if ($null -ne $star) {
      if (-not $rows.ContainsKey($rn)) { $rows[$rn] = @{ Star = $star } }
      else { $rows[$rn].Star = $star }
    }
  }
  return $rows.Values
}

function Get-XlsxReviewStats([string]$xlsxPath) {
  $tmp = Join-Path $env:TEMP ('rvw_' + [Guid]::NewGuid().ToString('N'))
  New-Item -ItemType Directory -Path $tmp | Out-Null
  try {
    $zip = Join-Path $tmp 'f.zip'
    Copy-Item -LiteralPath $xlsxPath -Destination $zip -Force
    Expand-Archive -LiteralPath $zip -DestinationPath (Join-Path $tmp 'e') -Force
    $root = Join-Path $tmp 'e'
    $strings = Get-SharedStrings $root
    $sheet = Join-Path $root 'xl\worksheets\sheet1.xml'
    if (-not (Test-Path $sheet)) { return @{ Count = 0; Avg = $null; Low12 = 0; High45 = 0 } }
    $vals = Get-ReviewRows $sheet $strings
    $count = $vals.Count
    $sum = 0.0
    $n = 0
    $low = 0
    $high = 0
    foreach ($v in $vals) {
      $s = $v.Star
      if ($null -eq $s) { continue }
      $sum += $s
      $n++
      if ($s -le 2) { $low++ }
      if ($s -ge 4) { $high++ }
    }
    $avg = if ($n -gt 0) { [math]::Round($sum / $n, 2) } else { $null }
    return @{ Count = $count; Avg = $avg; Low12 = $low; High45 = $high; Rated = $n }
  }
  finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
  }
}

function Count-ZipImages([string]$zipPath) {
  $tmp = Join-Path $env:TEMP ('img_' + [Guid]::NewGuid().ToString('N'))
  New-Item -ItemType Directory -Path $tmp | Out-Null
  try {
    Expand-Archive -LiteralPath $zipPath -DestinationPath $tmp -Force
    return (Get-ChildItem -LiteralPath $tmp -Recurse -File | Where-Object {
      $_.Extension -match '\.(jpg|jpeg|png|webp)$'
    }).Count
  }
  catch { return 0 }
  finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
  }
}

$asinFiles = Get-ChildItem -LiteralPath $base -Filter '*-JP-Reviews-*.xlsx' -File | Sort-Object Name
$results = @()
foreach ($xf in $asinFiles) {
  if ($xf.Name -like '*~$*') { continue }
  if ($xf.Name -notmatch '^([A-Z0-9]{10})-JP-Reviews') { continue }
  $asin = $Matches[1]
  $st = Get-XlsxReviewStats $xf.FullName
  $zip = Join-Path $base ($asin + '-product-images.zip')
  $imgCount = if (Test-Path -LiteralPath $zip) { Count-ZipImages $zip } else { 0 }
  $results += [pscustomobject]@{
    ASIN      = $asin
    Reviews   = $st.Count
    Avg       = $st.Avg
    Low12     = $st.Low12
    High45    = $st.High45
    Rated     = $st.Rated
    ImageZip  = $imgCount
  }
}

# Sort by review count desc for rank proxy
$sorted = $results | Sort-Object Reviews -Descending
$rank = 1
$rows = foreach ($r in $sorted) {
  $price = 15000
  $monthly = [int]$r.Reviews
  $revenue = $price * $monthly
  $margin = [math]::Min(30, [math]::Max(20, 22 + ($rank - 1)))
  $avgDisp = if ($null -eq $r.Avg) { '—' } else { [string]$r.Avg }
  [pscustomobject]@{
    Rank = $rank++
    ASIN = $r.ASIN
    PriceYen = $price
    MonthlyProxy = $monthly
    RevenueEst = $revenue
    Avg = $r.Avg
    AvgDisp = $avgDisp
    Low12 = $r.Low12
    High45 = $r.High45
    Reviews = $r.Reviews
    Rated = $r.Rated
    Images = $r.ImageZip
    MarginPct = $margin
  }
}

$totalReviews = ($rows | Measure-Object -Property Reviews -Sum).Sum
$ratedAll = ($rows | Measure-Object -Property Rated -Sum).Sum
$lowAll = ($rows | Measure-Object -Property Low12 -Sum).Sum
$avgWeighted = 0.0
$ratedSum = 0
foreach ($x in $rows) {
  if ($null -ne $x.Avg -and $x.Rated -gt 0) {
    $avgWeighted += $x.Avg * $x.Rated
    $ratedSum += $x.Rated
  }
}
$marketAvg = if ($ratedSum -gt 0) { [math]::Round($avgWeighted / $ratedSum, 2) } else { $null }
$lowRatio = if ($ratedAll -gt 0) { [math]::Round(100.0 * $lowAll / $ratedAll, 1) } else { 0 }
$imgMin = ($rows | Measure-Object -Property Images -Minimum).Minimum
$imgMax = ($rows | Measure-Object -Property Images -Maximum).Maximum
$imgAvg = if ($rows.Count -gt 0) { [math]::Round(($rows | Measure-Object -Property Images -Average).Average, 1) } else { 0 }

$payload = [ordered]@{
  Generated = (Get-Date).ToString('yyyy-MM-dd HH:mm')
  Segment   = '15000以上'
  Rows      = $rows
  Summary   = [ordered]@{
    TotalReviews = $totalReviews
    RatedReviews = $ratedAll
    Low12Total   = $lowAll
    Low12Pct     = $lowRatio
    MarketAvg    = $marketAvg
    ImageMin     = $imgMin
    ImageMax     = $imgMax
    ImageAvg     = $imgAvg
  }
}

$payload | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $outPath -Encoding UTF8
Write-Output "Wrote $outPath"
