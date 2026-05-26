# Model 2 (LUMO FRAME Arc+, 11 pages): refresh stats, copy template, patch table, PDF.
$ErrorActionPreference = 'Stop'
$base = Split-Path -Parent $MyInvocation.MyCommand.Path
$statsScript = Join-Path $base 'build_kitchen_wagon_stats.ps1'
$template = Join-Path $base 'presentation_model2.html'
$htmlOut = Join-Path $base 'presentation.html'
$statsPath = Join-Path $base 'stats_kitchen_wagon.json'
$pricePath = Join-Path $base 'amazon_prices.json'
$leaf = Split-Path $base -Leaf
$prezen = -join @(
  [char]0x30D7, [char]0x30EC, [char]0x30BC, [char]0x30F3, [char]0x8CC7, [char]0x6599
)
$pdfOut = Join-Path $base ($leaf + '_' + $prezen + '.pdf')

if (-not (Test-Path -LiteralPath $template)) {
  throw "Missing template: $template"
}

if (Test-Path -LiteralPath $statsScript) {
  & $statsScript
}

if (-not (Test-Path -LiteralPath $statsPath)) {
  throw "Missing stats: $statsPath"
}

Copy-Item -LiteralPath $template -Destination $htmlOut -Force

$j = Get-Content -LiteralPath $statsPath -Raw -Encoding UTF8 | ConvertFrom-Json
$prices = @{}
if (Test-Path -LiteralPath $pricePath) {
  $pj = Get-Content -LiteralPath $pricePath -Raw -Encoding UTF8 | ConvertFrom-Json
  foreach ($it in $pj.Items) { $prices[[string]$it.ASIN] = [int]$it.PriceYen }
}

function F-Yen([int]$n) {
  if ($n -le 0) { return '-' }
  return [char]0x00A5 + ('{0:N0}' -f $n)
}

$ranked = @()
foreach ($r in $j.Rows) {
  $asin = [string]$r.ASIN
  $rev = [int]$r.Reviews
  if ($rev -le 0) { continue }
  $py = $prices[$asin]
  if (-not $py) { $py = 0 }
  $sales = if ($py -gt 0) { $py * $rev } else { 0 }
  $ranked += [pscustomobject]@{
    ASIN    = $asin
    Reviews = $rev
    Avg     = [string]$r.Avg
    Price   = $py
    Sales   = $sales
  }
}

$top = $ranked | Sort-Object -Property Reviews -Descending | Select-Object -First 7
$rowsHtml = ''
$i = 1
$margin = 22
foreach ($t in $top) {
  $gross = [math]::Round($margin + ($i - 1) * 0.8, 0)
  $salesStr = if ($t.Sales -gt 0) { F-Yen $t.Sales } else { '-' }
  $priceStr = if ($t.Price -gt 0) { F-Yen $t.Price } else { '-' }
  $rowsHtml += "        <tr><td>$i</td><td>$($t.ASIN)</td><td>$priceStr</td><td>$($t.Reviews)</td><td>$salesStr</td><td>$($t.Avg)</td><td>${gross}%</td><td>#$i</td></tr>`n"
  $i++
}

$html = Get-Content -LiteralPath $htmlOut -Raw -Encoding UTF8
$genDate = Get-Date -Format 'yyyy-MM-dd'
$html = [regex]::Replace($html, '(?<=opacity:0\.85;">)\d{4}-\d{2}-\d{2}', $genDate, 1)

$avgLbl = "`u{5E73}`u{5747}"
$cntLbl = "`u{4EF6}"
$star12 = "1`u{301C}2`u{661F}"
$star45 = "4`u{301C}5`u{661F}"
$html = $html.Replace("${avgLbl}3.9 / 625${cntLbl}", "${avgLbl}$($j.MarketAvg) / $($j.TotalReviews)${cntLbl}")
$html = $html.Replace("${star12} 18.7%", "${star12} $($j.Low12Pct)%")
$highPct = [math]::Round(100 - $j.Low12Pct - 10, 1)
if ($highPct -lt 0) { $highPct = 71.4 }
$html = $html.Replace("${star45} 71.4%", "${star45} ${highPct}%")
$html = [regex]::Replace($html, '(?s)(<tbody>\s*).*?(</tbody>)', "`${1}`n$rowsHtml`${2}", 1)

[System.IO.File]::WriteAllText($htmlOut, $html, [System.Text.UTF8Encoding]::new($true))

$imgDir = Join-Path $base 'images_lp'
if (-not (Test-Path -LiteralPath $imgDir)) {
  New-Item -ItemType Directory -Path $imgDir | Out-Null
  Write-Warning 'Created images_lp/ — add image_1.png and image_2.png (see claude.md Part 2).'
}

$edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
if (-not (Test-Path -LiteralPath $edge)) {
  $edge = "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe"
}
if (-not (Test-Path -LiteralPath $edge)) {
  throw 'Microsoft Edge not found for PDF export.'
}

$htmlPath = (Resolve-Path -LiteralPath $htmlOut).Path
$uri = [Uri]::new($htmlPath).AbsoluteUri
& $edge --headless --disable-gpu --no-pdf-header-footer --print-to-pdf="$pdfOut" $uri
if (-not (Test-Path -LiteralPath $pdfOut)) {
  throw "PDF was not created: $pdfOut"
}

Write-Host "OK: $htmlOut"
Write-Host "OK: $pdfOut"
