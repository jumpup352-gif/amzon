# Fetch tax-included reference JPY from amazon.co.jp/dp/{ASIN} -> amazon_prices.json
$ErrorActionPreference = 'Stop'
$base = Split-Path -Parent $MyInvocation.MyCommand.Path
$statsPath = Join-Path $base 'stats_a_signboard.json'
if (-not (Test-Path -LiteralPath $statsPath)) { throw "Missing $statsPath" }

$raw = [System.IO.File]::ReadAllText($statsPath, [System.Text.UTF8Encoding]::new($false)).TrimStart([char]0xFEFF)
$j = $raw | ConvertFrom-Json
$asins = @()
foreach ($r in $j.Rows) { if ($r.ASIN) { $asins += [string]$r.ASIN } }
$asins = $asins | Select-Object -Unique

function Extract-ListPriceYen([string]$html) {
  if ($html -match 'fullPrice\\&quot;:(\d+)') { return [int]$Matches[1] }
  $m = [regex]::Match($html, 'priceAmount\\&quot;:(\d+)\\&quot;,\&quot;productTitle\\&quot;:')
  if ($m.Success) { return [int]$m.Groups[1].Value }
  $m2 = [regex]::Match($html, '\&quot;priceAmount\\&quot;:(\d+),\&quot;productTitle\\&quot;:')
  if ($m2.Success) { return [int]$m2.Groups[1].Value }
  $all = [System.Collections.Generic.List[int]]::new()
  foreach ($x in [regex]::Matches($html, 'priceAmount\\&quot;:(\d+)')) {
    $n = [int]$x.Groups[1].Value
    if ($n -ge 400 -and $n -le 3000000) { [void]$all.Add($n) }
  }
  if ($all.Count -eq 0) { return $null }
  return ($all | Measure-Object -Minimum).Minimum
}

$headers = @{
  'User-Agent'      = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36'
  'Accept-Language' = 'ja-JP,ja;q=0.9,en;q=0.7'
  'Referer'         = 'https://www.amazon.co.jp/'
}

$priceMap = @{}
$cachePath = Join-Path $base 'amazon_prices.json'
if (Test-Path -LiteralPath $cachePath) {
  try {
    $pcRaw = [System.IO.File]::ReadAllText($cachePath, [System.Text.UTF8Encoding]::new($false)).TrimStart([char]0xFEFF)
    $pc = $pcRaw | ConvertFrom-Json
    foreach ($it in $pc.Items) {
      if ($it.ASIN -and $null -ne $it.PriceYen) { $priceMap[[string]$it.ASIN] = [int]$it.PriceYen }
    }
  }
  catch { }
}

foreach ($asin in ($asins | Sort-Object)) {
  if ($priceMap.ContainsKey($asin)) { continue }
  $url = "https://www.amazon.co.jp/dp/$asin"
  try {
    $resp = Invoke-WebRequest -Uri $url -Headers $headers -UseBasicParsing -TimeoutSec 50
    $yen = Extract-ListPriceYen $resp.Content
    if ($yen) { $priceMap[$asin] = $yen }
  }
  catch { }
  Start-Sleep -Milliseconds 700
}

$out = [ordered]@{
  Generated = (Get-Date -Format 'yyyy-MM-dd HH:mm')
  Note      = 'amazon.co.jp embedded fullPrice/priceAmount, tax-included reference'
  Items     = @(
    foreach ($k in ($priceMap.Keys | Sort-Object)) {
      [pscustomobject]@{ ASIN = $k; PriceYen = $priceMap[$k] }
    }
  )
}

$utf8 = [System.Text.UTF8Encoding]::new($false)
[System.IO.File]::WriteAllText($cachePath, ($out | ConvertTo-Json -Depth 5), $utf8)
Write-Host "Wrote $cachePath ($($out.Items.Count) / $($asins.Count) ASINs with price)"
