# Fetch list/reference JPY from amazon.co.jp/dp/{ASIN} for ASINs in stats_kitchen_wagon.json -> amazon_prices.json
$ErrorActionPreference = 'Stop'
$base = Split-Path -Parent $MyInvocation.MyCommand.Path
$statsPath = Join-Path $base 'stats_kitchen_wagon.json'
if (-not (Test-Path -LiteralPath $statsPath)) { throw "Missing $statsPath" }

$j = Get-Content -LiteralPath $statsPath -Raw -Encoding UTF8 | ConvertFrom-Json
$asins = @()
foreach ($r in $j.Rows) { if ($r.ASIN) { $asins += [string]$r.ASIN } }
$asins = $asins | Select-Object -Unique

function Get-CenterSlice([string]$html) {
  $i = $html.IndexOf('id="centerCol"')
  if ($i -lt 0) { $i = $html.IndexOf('centerCol') }
  if ($i -lt 0) { $i = 0 }
  $len = [Math]::Min(250000, $html.Length - $i)
  if ($len -lt 1) { return $html }
  return $html.Substring($i, $len)
}

function Extract-ListPriceYen([string]$slice) {
  if ($slice -match 'fullPrice\\&quot;:(\d+)') {
    return [int]$Matches[1]
  }
  $m = [regex]::Match($slice, 'priceAmount\\&quot;:(\d+)\\&quot;,\&quot;productTitle\\&quot;:')
  if ($m.Success) { return [int]$m.Groups[1].Value }
  $m2 = [regex]::Match($slice, '\&quot;priceAmount\\&quot;:(\d+),\&quot;productTitle\\&quot;:')
  if ($m2.Success) { return [int]$m2.Groups[1].Value }
  $all = [System.Collections.Generic.List[int]]::new()
  foreach ($x in [regex]::Matches($slice, 'priceAmount\\&quot;:(\d+)')) {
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

$out = [ordered]@{
  Generated = (Get-Date -Format 'yyyy-MM-dd HH:mm')
  Source    = 'https://www.amazon.co.jp/dp/{ASIN} (embedded fullPrice / priceAmount+productTitle / min priceAmount in centerCol)'
  Items     = @()
}

foreach ($asin in ($asins | Sort-Object)) {
  $url = "https://www.amazon.co.jp/dp/$asin"
  $row = [ordered]@{ ASIN = $asin; PriceYen = $null; Error = $null }
  try {
    $resp = Invoke-WebRequest -Uri $url -Headers $headers -UseBasicParsing -TimeoutSec 45
    $slice = Get-CenterSlice $resp.Content
    $yen = Extract-ListPriceYen $slice
    $row.PriceYen = $yen
    if (-not $yen) { $row.Error = 'parse' }
  }
  catch {
    $row.Error = $_.Exception.Message
  }
  $out.Items += [pscustomobject]$row
  Start-Sleep -Milliseconds 750
}

$jsonOut = Join-Path $base 'amazon_prices.json'
($out | ConvertTo-Json -Depth 5) | Set-Content -LiteralPath $jsonOut -Encoding UTF8
Write-Host "Wrote $jsonOut ($($out.Items.Count) ASINs)"
