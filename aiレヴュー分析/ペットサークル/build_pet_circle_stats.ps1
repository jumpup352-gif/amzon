# pet_circle_data.xlsx + *-JP-Reviews*.xlsx -> stats_pet_circle.json
$ErrorActionPreference = 'Stop'
$anchor = Get-ChildItem -LiteralPath 'C:\Users\Me\Desktop\amzom' -Recurse -Filter 'pet_circle_data.xlsx' -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $anchor) { throw 'pet_circle_data.xlsx not found' }
$base = $anchor.DirectoryName
$outPath = Join-Path $base 'stats_pet_circle.json'

function Get-SharedStrings([string]$extractRoot) {
  $path = Join-Path $extractRoot 'xl\sharedStrings.xml'
  if (-not (Test-Path $path)) { return @() }
  $xml = [xml](Get-Content -LiteralPath $path -Encoding UTF8)
  $list = New-Object System.Collections.Generic.List[string]
  foreach ($si in $xml.sst.si) {
    if ($null -ne $si.t) { $list.Add([string]$si.t.'#text') | Out-Null }
    elseif ($null -ne $si.r) {
      $parts = foreach ($r in $si.r) { [string]$r.t.'#text' }
      $list.Add(-join $parts) | Out-Null
    }
    else { $list.Add('') | Out-Null }
  }
  return ,$list.ToArray()
}

function Parse-CellRef([string]$ref) {
  if ($ref -match '^([A-Z]+)(\d+)$') { return @{ Col = $Matches[1]; Row = [int]$Matches[2] } }
  return $null
}

function Get-ColumnMap([string]$sheetPath, [string[]]$strings) {
  $xml = [xml](Get-Content -LiteralPath $sheetPath -Encoding UTF8)
  $row1 = $xml.worksheet.sheetData.row | Where-Object { $_.r -eq '1' } | Select-Object -First 1
  if (-not $row1) { return @{} }
  $map = @{}
  foreach ($c in $row1.c) {
    $col = ($c.r -replace '\d', '')
    $val = $null
    if ($c.t -eq 's' -and $c.v) { $val = $strings[[int]$c.v] }
    elseif ($c.v) { $val = [string]$c.v }
    if ($val) { $map[$col] = $val }
  }
  return $map
}

function Get-RowCells([string]$sheetPath, [string[]]$strings, [int]$rowNum) {
  $xml = [xml](Get-Content -LiteralPath $sheetPath -Encoding UTF8)
  $row = $xml.worksheet.sheetData.row | Where-Object { [int]$_.r -eq $rowNum } | Select-Object -First 1
  if (-not $row) { return @{} }
  $cells = @{}
  foreach ($c in $row.c) {
    $p = Parse-CellRef $c.r
    if (-not $p) { continue }
    $v = $null
    if ($c.t -eq 's' -and $c.v) { $v = $strings[[int]$c.v] }
    elseif ($c.v -ne $null -and $c.v -ne '') {
      if ($c.t -eq 'n' -or -not $c.t) { $v = [double]$c.v } else { $v = [string]$c.v }
    }
    $cells[$p.Col] = $v
  }
  return $cells
}

function Get-ReviewStarCol([string]$sheetPath, [string[]]$strings) {
  $map = Get-ColumnMap $sheetPath $strings
  $k = ($map.GetEnumerator() | Where-Object { $_.Value -eq '星評価' } | Select-Object -First 1).Key
  if (-not $k) { return 'G' }
  return $k
}

function Get-ReviewStars([string]$sheetPath, [string[]]$strings, [string]$starCol) {
  $xml = [xml](Get-Content -LiteralPath $sheetPath -Encoding UTF8)
  $list = New-Object System.Collections.Generic.List[double]
  foreach ($row in $xml.worksheet.sheetData.row) {
    $rn = [int]$row.r
    if ($rn -le 1) { continue }
    $star = $null
    foreach ($c in $row.c) {
      $p = Parse-CellRef $c.r
      if (-not $p -or $p.Col -ne $starCol) { continue }
      if ($c.t -eq 's' -and $c.v) {
        $txt = $strings[[int]$c.v]
        if ($txt -match '^(\d(\.\d+)?)') { $star = [double]$Matches[1] }
      }
      elseif ($c.v -ne $null -and $c.v -ne '') { $star = [double]$c.v }
    }
    if ($null -ne $star) { $list.Add($star) | Out-Null }
  }
  return $list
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
    if (-not (Test-Path $sheet)) { return @{ Count = 0; Avg = $null; Low12 = 0; High45 = 0; Rated = 0 } }
    $starCol = Get-ReviewStarCol $sheet $strings
    $stars = Get-ReviewStars $sheet $strings $starCol
    $n = $stars.Count
    if ($n -eq 0) { return @{ Count = 0; Avg = $null; Low12 = 0; High45 = 0; Rated = 0 } }
    $sum = 0.0; $low = 0; $high = 0
    foreach ($s in $stars) { $sum += $s; if ($s -le 2) { $low++ }; if ($s -ge 4) { $high++ } }
    return @{ Count = $n; Avg = [math]::Round($sum / $n, 2); Low12 = $low; High45 = $high; Rated = $n }
  }
  finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

function Count-ZipImages([string]$zipPath) {
  $tmp = Join-Path $env:TEMP ('img_' + [Guid]::NewGuid().ToString('N'))
  New-Item -ItemType Directory -Path $tmp | Out-Null
  try {
    Expand-Archive -LiteralPath $zipPath -DestinationPath $tmp -Force
    return @(Get-ChildItem -LiteralPath $tmp -Recurse -File | Where-Object { $_.Extension -match '\.(jpg|jpeg|png|webp)$' }).Count
  }
  catch { return 0 }
  finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

function Unzip-Xlsx([string]$xlsxPath) {
  $tmp = Join-Path $env:TEMP ('xlsx_' + [Guid]::NewGuid().ToString('N'))
  New-Item -ItemType Directory -Path $tmp | Out-Null
  $zip = Join-Path $tmp 'f.zip'
  Copy-Item -LiteralPath $xlsxPath -Destination $zip -Force
  Expand-Archive -LiteralPath $zip -DestinationPath (Join-Path $tmp 'e') -Force
  return (Join-Path $tmp 'e'), $tmp
}

# --- Sales ---
$salesRoot, $salesTmp = Unzip-Xlsx $anchor.FullName
try {
  $salesSheet = Join-Path $salesRoot 'xl\worksheets\sheet1.xml'
  $strings = Get-SharedStrings $salesRoot
  # pet_circle_data.xlsx 固定列: A ASIN, G 価格, H 月間売上, I 月間販売数, L 星評価, M 粗利率(%), O ランキング
  $asinCol = 'A'
  $priceCol = 'G'
  $revCol = 'H'
  $unitsCol = 'I'
  $starColD = 'L'
  $marginCol = 'M'
  $rankCol = 'O'

  $xml = [xml](Get-Content -LiteralPath $salesSheet -Encoding UTF8)
  $salesRows = @()
  foreach ($row in $xml.worksheet.sheetData.row) {
    $rn = [int]$row.r
    if ($rn -le 1) { continue }
    $cells = @{}
    foreach ($c in $row.c) {
      $p = Parse-CellRef $c.r
      if (-not $p) { continue }
      $v = $null
      if ($c.t -eq 's' -and $c.v) { $v = $strings[[int]$c.v] }
      elseif ($c.v -ne $null -and $c.v -ne '') { $v = $c.v }
      $cells[$p.Col] = $v
    }
    $asin = [string]$cells[$asinCol]
    if ($asin -notmatch '^B0[A-Z0-9]{8}$') { continue }
    $salesRows += [pscustomobject]@{
      ASIN = $asin
      Price = [double]$cells[$priceCol]
      MonthlyRevenue = [double]$cells[$revCol]
      MonthlyUnits = [double]$cells[$unitsCol]
      Stars = if ($cells.ContainsKey($starColD)) { [double]$cells[$starColD] } else { $null }
      MarginPct = if ($cells.ContainsKey($marginCol)) { [double]$cells[$marginCol] } else { $null }
      Rank = if ($cells.ContainsKey($rankCol)) { [double]$cells[$rankCol] } else { 999999 }
    }
  }
}
finally { Remove-Item -LiteralPath $salesTmp -Recurse -Force -ErrorAction SilentlyContinue }

$salesRows = $salesRows | Sort-Object { $_.Rank }

# --- Reviews ---
$revFiles = Get-ChildItem -LiteralPath $base -Filter '*-JP-Reviews-*.xlsx' -File
$revMap = @{}
foreach ($rf in $revFiles) {
  if ($rf.Name -notmatch '^([A-Z0-9]{10})-JP-Reviews') { continue }
  $a = $Matches[1]
  $st = Get-XlsxReviewStats $rf.FullName
  $zip = Join-Path $base ($a + '-product-images.zip')
  $img = if (Test-Path -LiteralPath $zip) { Count-ZipImages $zip } else { 0 }
  $revMap[$a] = [pscustomobject]@{ ASIN = $a; Reviews = $st.Count; Avg = $st.Avg; Low12 = $st.Low12; High45 = $st.High45; Images = $img }
}

$merged = foreach ($s in $salesRows) {
  $r = $revMap[$s.ASIN]
  [pscustomobject]@{
    ASIN = $s.ASIN
    Price = $s.Price
    MonthlyUnits = [int]$s.MonthlyUnits
    MonthlyRevenue = [int]$s.MonthlyRevenue
    StarsData = $s.Stars
    MarginPct = $s.MarginPct
    RankCircle = [int]$s.Rank
    Reviews = if ($r) { $r.Reviews } else { 0 }
    AvgReviews = if ($r) { $r.Avg } else { $null }
    Low12 = if ($r) { $r.Low12 } else { 0 }
    High45 = if ($r) { $r.High45 } else { 0 }
    LpImages = if ($r) { $r.Images } else { 0 }
  }
}

$salesAsins = @($merged | ForEach-Object { $_.ASIN })
$extraReviews = $revMap.Values | Where-Object { $salesAsins -notcontains $_.ASIN }
$ratedTotal = ($revMap.Values | Measure-Object -Property Reviews -Sum).Sum
$lowTotal = ($revMap.Values | Measure-Object -Property Low12 -Sum).Sum
$ratedN = ($revMap.Values | Measure-Object -Property Reviews -Sum).Sum
$wSum = 0.0; $wN = 0
foreach ($v in $revMap.Values) {
  if ($null -ne $v.Avg -and $v.Reviews -gt 0) { $wSum += $v.Avg * $v.Reviews; $wN += $v.Reviews }
}
$marketAvg = if ($wN -gt 0) { [math]::Round($wSum / $wN, 2) } else { $null }
$lowRatio = if ($ratedN -gt 0) { [math]::Round(100.0 * $lowTotal / $ratedN, 1) } else { 0 }
$imgZipList = $revMap.Values | Where-Object { $_.Images -gt 0 }
$imgAvg = if ($imgZipList.Count -gt 0) { [math]::Round(($imgZipList | Measure-Object -Property Images -Average).Average, 1) } else { 0 }

$payload = [ordered]@{
  Generated = (Get-Date).ToString('yyyy-MM-dd HH:mm')
  Sales = @($merged)
  ExtraASINs = @($extraReviews | Select-Object ASIN, Reviews, Avg, Low12, High45, Images)
  Summary = [ordered]@{
    TotalReviewRows = $ratedTotal
    Low12Total = $lowTotal
    Low12Pct = $lowRatio
    MarketAvgFromReviews = $marketAvg
    LpImageZipAvg = $imgAvg
  }
}
$payload | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $outPath -Encoding UTF8
Write-Output "Wrote $outPath"
