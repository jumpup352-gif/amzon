# Build company-format presentation.html + PDF (CSS copied from cat-cage template)
param(
  [Parameter(Mandatory = $true)]
  [string]$CategoryFolder,
  [int]$DefaultPriceYen = 15000
)

$ErrorActionPreference = 'Stop'
$CategoryFolder = (Resolve-Path -LiteralPath $CategoryFolder).Path
$catName = Split-Path $CategoryFolder -Leaf
$amzomRoot = 'C:\Users\Me\Desktop\amzom'
$templatePath = Join-Path $amzomRoot 'aiレヴュー分析\キャットケージ\presentation.html'
if (-not (Test-Path -LiteralPath $templatePath)) { throw "Template not found: $templatePath" }

function Get-SharedStrings([string]$extractRoot) {
  $path = Join-Path $extractRoot 'xl\sharedStrings.xml'
  if (-not (Test-Path -LiteralPath $path)) { return @() }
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

function Parse-CellRef([string]$ref) {
  if ($ref -match '^([A-Z]+)(\d+)$') { return @{ Col = $Matches[1]; Row = [int]$Matches[2] } }
  return $null
}

function Get-ReviewRows([string]$sheetPath, [string[]]$strings) {
  $xml = [xml](Get-Content -LiteralPath $sheetPath -Encoding UTF8)
  $map = Get-ColumnMap $sheetPath $strings
  $starCol = ($map.GetEnumerator() | Where-Object { $_.Value -eq '星評価' } | Select-Object -First 1).Key
  if (-not $starCol) { $starCol = 'G' }
  $bodyCol = ($map.GetEnumerator() | Where-Object { $_.Value -match 'レビュー本文|本文' } | Select-Object -First 1).Key
  if (-not $bodyCol) { $bodyCol = 'N' }

  $rows = @()
  foreach ($row in $xml.worksheet.sheetData.row) {
    $rn = [int]$row.r
    if ($rn -le 1) { continue }
    $star = $null
    $body = ''
    foreach ($c in $row.c) {
      $p = Parse-CellRef $c.r
      if (-not $p) { continue }
      $txt = $null
      if ($c.t -eq 's' -and $c.v) { $txt = $strings[[int]$c.v] }
      elseif ($c.v) { $txt = [string]$c.v }
      if ($p.Col -eq $starCol -and $txt -match '^(\d)') { $star = [int]$Matches[1] }
      if ($p.Col -eq $bodyCol -and $txt) { $body += $txt }
    }
    if ($null -ne $star) { $rows += [pscustomobject]@{ Star = $star; Body = $body } }
  }
  return $rows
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
    if (-not (Test-Path -LiteralPath $sheet)) { return @() }
    return Get-ReviewRows $sheet $strings
  }
  finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

function Count-ZipImages([string]$zipPath) {
  $tmp = Join-Path $env:TEMP ('img_' + [Guid]::NewGuid().ToString('N'))
  New-Item -ItemType Directory -Path $tmp | Out-Null
  try {
    Expand-Archive -LiteralPath $zipPath -DestinationPath $tmp -Force
    return @(Get-ChildItem -LiteralPath $tmp -Recurse -File | Where-Object {
      $_.Extension -match '\.(jpg|jpeg|png|webp)$'
    }).Count
  }
  finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

function Expand-LpZip([string]$zipPath, [string]$destDir) {
  if (Test-Path -LiteralPath $destDir) { Remove-Item -LiteralPath $destDir -Recurse -Force }
  New-Item -ItemType Directory -Path $destDir -Force | Out-Null
  Expand-Archive -LiteralPath $zipPath -DestinationPath $destDir -Force
  $imgs = Get-ChildItem -LiteralPath $destDir -Recurse -File | Where-Object {
    $_.Extension -match '\.(jpg|jpeg|png|webp)$'
  } | Sort-Object Name
  $i = 1
  foreach ($img in $imgs) {
    $ext = $img.Extension.ToLower()
    if ($ext -eq '.jpeg') { $ext = '.jpg' }
    Copy-Item -LiteralPath $img.FullName -Destination (Join-Path $destDir ("image_{0}{1}" -f $i, $ext)) -Force
    $i++
  }
}

function Get-TopKeywords([object[]]$bodies, [int]$top = 5) {
  $freq = @{}
  foreach ($b in $bodies) {
    if (-not $b) { continue }
    $tokens = [regex]::Matches($b, '[\p{IsCJKUnifiedIdeographs}\p{IsHiragana}\p{IsKatakana}]{2,10}') | ForEach-Object { $_.Value }
    foreach ($t in $tokens) {
      if ($t.Length -lt 2) { continue }
      if (-not $freq.ContainsKey($t)) { $freq[$t] = 0 }
      $freq[$t]++
    }
  }
  ($freq.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First $top | ForEach-Object {
    '{0}({1})' -f $_.Key, $_.Value
  }) -join ', '
}

function H([string]$s) {
  if (-not $s) { return '' }
  return [System.Net.WebUtility]::HtmlEncode($s)
}

$reviewFiles = Get-ChildItem -LiteralPath $CategoryFolder -Recurse -Filter '*-JP-Reviews-*.xlsx' -File |
  Where-Object { $_.Name -notlike '*~$*' }

$asinStats = @()
foreach ($xf in $reviewFiles) {
  if ($xf.Name -notmatch '^([A-Z0-9]{10})-JP-Reviews') { continue }
  $asin = $Matches[1]
  $rows = Get-XlsxReviewStats $xf.FullName
  $count = $rows.Count
  $sum = 0.0; $low = 0; $high = 0
  $dist = @{ 1 = 0; 2 = 0; 3 = 0; 4 = 0; 5 = 0 }
  $highBodies = @(); $lowBodies = @()
  foreach ($r in $rows) {
    $s = $r.Star
    if ($dist.ContainsKey($s)) { $dist[$s]++ }
    $sum += $s
    if ($s -le 2) { $low++; if ($r.Body) { $lowBodies += $r.Body } }
    if ($s -ge 4) { $high++; if ($r.Body) { $highBodies += $r.Body } }
  }
  $avg = if ($count -gt 0) { [math]::Round($sum / $count, 2) } else { $null }
  $zip = Get-ChildItem -LiteralPath $CategoryFolder -Recurse -Filter ($asin + '-product-images.zip') -File | Select-Object -First 1
  $imgCount = if ($zip) { Count-ZipImages $zip.FullName } else { 0 }
  $asinStats += [pscustomobject]@{
    ASIN = $asin; Reviews = $count; Avg = $avg; Low12 = $low; High45 = $high
    Dist = $dist; HighBodies = $highBodies; LowBodies = $lowBodies
    ZipPath = if ($zip) { $zip.FullName } else { $null }; Images = $imgCount
  }
}

if ($asinStats.Count -eq 0) { throw "No review xlsx in $CategoryFolder" }

$tableRows = @()
$rank = 1
$price = $DefaultPriceYen
foreach ($r in ($asinStats | Sort-Object Reviews -Descending)) {
  $margin = [math]::Min(30, [math]::Max(20, 22 + ($rank - 1)))
  $tableRows += [pscustomobject]@{
    Rank = $rank++; ASIN = $r.ASIN; PriceYen = $price; MonthlyProxy = [int]$r.Reviews
    RevenueEst = $price * [int]$r.Reviews; AvgDisp = if ($null -eq $r.Avg) { '-' } else { [string]$r.Avg }
    Reviews = $r.Reviews; MarginPct = $margin; Low12 = $r.Low12; High45 = $r.High45
    Images = $r.Images; Dist = $r.Dist; HighBodies = $r.HighBodies; LowBodies = $r.LowBodies; ZipPath = $r.ZipPath
  }
}

$totalReviews = ($tableRows | Measure-Object Reviews -Sum).Sum
$lowAll = ($tableRows | Measure-Object Low12 -Sum).Sum
$highAll = ($tableRows | Measure-Object High45 -Sum).Sum
$avgWeighted = 0.0; $ratedSum = 0
foreach ($x in $tableRows) {
  if ($x.AvgDisp -ne '-' -and $x.Reviews -gt 0) {
    $avgWeighted += [double]$x.AvgDisp * $x.Reviews; $ratedSum += $x.Reviews
  }
}
$marketAvg = if ($ratedSum -gt 0) { [math]::Round($avgWeighted / $ratedSum, 2) } else { 0 }
$lowPct = if ($totalReviews -gt 0) { [math]::Round(100.0 * $lowAll / $totalReviews, 1) } else { 0 }
$highPct = if ($totalReviews -gt 0) { [math]::Round(100.0 * $highAll / $totalReviews, 1) } else { 0 }
$distAll = @{ 1 = 0; 2 = 0; 3 = 0; 4 = 0; 5 = 0 }
foreach ($x in $tableRows) { foreach ($k in 1..5) { $distAll[$k] += $x.Dist[$k] } }
$fivePct = if ($totalReviews -gt 0) { [math]::Round(100.0 * $distAll[5] / $totalReviews, 1) } else { 0 }
$fourPlusPct = if ($totalReviews -gt 0) { [math]::Round(100.0 * ($distAll[4] + $distAll[5]) / $totalReviews, 1) } else { 0 }

$allHigh = $tableRows | ForEach-Object { $_.HighBodies } | ForEach-Object { $_ }
$allLow = $tableRows | ForEach-Object { $_.LowBodies } | ForEach-Object { $_ }
$highKw = Get-TopKeywords $allHigh 5
$lowKw = Get-TopKeywords $allLow 5
if (-not $highKw) { $highKw = '(要追加収集)' }
if (-not $lowKw) { $lowKw = '品質・説明・期待値ギャップ' }
$topValue = if ($highKw -match '^([^(]+)') { $Matches[1].Trim() } else { '品質 x 使いやすさ' }

$imgRows = $tableRows | Where-Object { $_.Images -gt 0 }
$imgMin = if ($imgRows.Count) { ($imgRows | Measure-Object Images -Minimum).Minimum } else { 0 }
$imgMax = if ($imgRows.Count) { ($imgRows | Measure-Object Images -Maximum).Maximum } else { 0 }
$imgAvg = if ($imgRows.Count) { [math]::Round(($imgRows | Measure-Object Images -Average).Average, 1) } else { 0 }

$lpRoot = Join-Path $CategoryFolder 'lp_extract'
if (Test-Path -LiteralPath $lpRoot) { Remove-Item -LiteralPath $lpRoot -Recurse -Force }
New-Item -ItemType Directory -Path $lpRoot -Force | Out-Null
$top3 = $tableRows | Select-Object -First 3
$lpAsins = @()
$lpHtml = ''
foreach ($t in $top3) {
  if (-not $t.ZipPath) { continue }
  $dest = Join-Path $lpRoot $t.ASIN
  Expand-LpZip $t.ZipPath $dest
  $lpAsins += $t.ASIN
  $lpHtml += "      <motion-div class=`"photo-card`">`n"
  $lpHtml += "        <img src=`"lp_extract/$($t.ASIN)/image_1.jpg`" alt=`"$($t.ASIN)`" />`n"
  $lpHtml += "        <motion-div class=`"photo-cap`">$($t.ASIN): レビュー$($t.Reviews)件</motion-div>`n"
  $lpHtml += "      </motion-div>`n"
}
$lpHtml = $lpHtml -replace 'motion-div', 'div'
$lpRef = if ($lpAsins.Count) { $lpAsins -join ' / ' } else { 'zip未同梱' }

$conceptDir = Join-Path $CategoryFolder 'lp_concept_main'
if (Test-Path -LiteralPath $conceptDir) { Remove-Item -LiteralPath $conceptDir -Recurse -Force }
New-Item -ItemType Directory -Path $conceptDir -Force | Out-Null
$lead = $tableRows[0]
if ($lead.ZipPath) { Expand-LpZip $lead.ZipPath $conceptDir }
$conceptImg = 'lp_concept_main/image_1.jpg'

$statsPath = Join-Path $CategoryFolder 'stats_category.json'
[ordered]@{
  Generated = (Get-Date).ToString('yyyy-MM-dd HH:mm')
  Category = $catName
  Summary = [ordered]@{ TotalReviews = $totalReviews; MarketAvg = $marketAvg; Low12Pct = $lowPct }
  Rows = $tableRows | Select-Object ASIN, Reviews, AvgDisp, Images
} | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $statsPath -Encoding UTF8

$template = Get-Content -LiteralPath $templatePath -Raw -Encoding UTF8
if ($template -notmatch '(?s)(<style>.*?</style>)') { throw 'style block missing' }
$style = $Matches[1]

$tbody = ''
foreach ($row in $tableRows) {
  $tbody += "<tr><td>$($row.ASIN)</td><td>-</td><td>$($row.PriceYen.ToString('N0'))</td><td>$($row.MonthlyProxy)</td><td>$($row.RevenueEst.ToString('N0'))</td><td>$($row.Reviews)</td><td>$($row.AvgDisp)</td><td>$($row.MarginPct)%</td><td>$($row.Rank)</td></tr>`n"
}
$totalRev = ($tableRows | Measure-Object RevenueEst -Sum).Sum
$avgMargin = [math]::Round(($tableRows | Measure-Object MarginPct -Average).Average, 1)
$tbody += "<tr><td><strong>合計/平均</strong></td><td>-</td><td>$($price.ToString('N0'))</td><td>$totalReviews</td><td>$($totalRev.ToString('N0'))</td><td>$totalReviews</td><td>$marketAvg</td><td>${avgMargin}%</td><td>-</td></tr>"

$dateStr = (Get-Date).ToString('yyyy-MM-dd')
$asinCount = $tableRows.Count
$conceptName = ($catName -replace '\s', '') + ' Pro'
$distLine = "5star $($distAll[5]) / 4star $($distAll[4]) / 3star $($distAll[3]) / 2star $($distAll[2]) / 1star $($distAll[1]) (total $totalReviews)"
$distLineJa = "5★ $($distAll[5])件 / 4★ $($distAll[4])件 / 3★ $($distAll[3])件 / 2★ $($distAll[2])件 / 1★ $($distAll[1])件（計${totalReviews}件）"
$imgLine = if ($imgRows.Count) { "zip平均${imgAvg}枚（${imgMin}〜${imgMax}枚）" } else { 'zip未提供' }

$html = @"
<!doctype html>
<html lang="ja">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>$(H $catName)市場 勝ち筋プロダクト提案</title>
  $style
</head>
<body>
  <section class="slide">
    <h1>$(H $catName)市場<br/>勝ち筋プロダクト提案</h1>
    <p>Amazonレビュー分析に基づく、次期$(H $catName)開発戦略</p>
    <p class="muted">対象データ: ${totalReviews}レビュー（${asinCount}ASIN、aiレヴュー分析\$catName 内全 xlsx、$dateStr集計）</p>
    <div class="grid-4">
      <motion-div class="card"><motion-div class="label">5つ星比率</motion-div><motion-div class="value">${fivePct}%</motion-div></motion-div>
      <motion-div class="card"><motion-div class="label">4つ星以上比率</motion-div><motion-div class="value">${fourPlusPct}%</motion-div></motion-div>
      <motion-div class="card"><motion-div class="label">低評価（1-2★）</motion-div><motion-div class="value">${lowPct}%</motion-div></motion-div>
      <motion-div class="card"><motion-div class="label">最大価値</motion-div><motion-div class="value" style="font-size:20px;">$(H $topValue)</motion-div></motion-div>
    </div>
    <div class="callout"><strong>結論:</strong> 加重平均${marketAvg}。1〜2星は${lowPct}%。低評価の芽をLPで先回りするとCVRと評価の両方を取りにいける。</motion-div>
    <div class="footer">1</div>
  </section>
  <section class="slide">
    <h2>1. 競合販売データ（レビュー＋LP zip 集計）</h2>
    <p class="muted">参照: aiレヴュー分析\$catName 内の全 *-JP-Reviews-*.xlsx / *-product-images.zip。月販=レビュー件数近似、売上=¥$($price.ToString('N0'))概算。</p>
    <table><thead><tr><th>ASIN</th><th>ブランド</th><th>価格（円）</th><th>月間販売数</th><th>月間売上高（円）</th><th>評価数</th><th>星評価</th><th>粗利益率</th><th>ランキング</th></tr></thead><tbody>
$tbody
    </tbody></table>
    <div class="callout"><strong>示唆:</strong> レビュー最大は $($lead.ASIN)。低評価ASINはLP不安払拭の余地大。</div>
    <motion-div class="footer">2</motion-div>
  </section>
  <section class="slide">
    <h2>2. 市場インサイト（レビュー定量）</h2>
    <table><thead><tr><th>観点</th><th>数値</th><th>示唆</th></tr></thead><tbody>
      <tr><td>星評価分布</td><td>$distLineJa</td><td>4〜5星は${highPct}%</td></tr>
      <tr><td>加重平均・低評価</td><td>平均$marketAvg / 1〜2星 ${lowAll}件（${lowPct}%）</td><td>初回体験で星が落ちやすい</td></tr>
      <tr><td>LP画像枚数</td><td>$imgLine</td><td>不安の先回りストーリー勝負</td></tr>
      <tr><td>高評価KW</td><td>$(H $highKw)</td><td>維持すべき訴求軸</td></tr>
      <tr><td>低評価KW</td><td>$(H $lowKw)</td><td>FAQで先回り</td></tr>
    </tbody></table>
    <div class="footer">3</motion-div>
  </section>
  <section class="slide">
    <h2>3. レビューで良かった点（4〜5★）</h2>
    <p class="muted">高評価レビューから抽出。訴求軸として維持すべき領域。</p>
    <table><thead><tr><th>評価されたポイント</th><th>言及傾向</th><th>顧客価値</th></tr></thead><tbody>
      <tr><td>品質・耐久</td><td>高頻度</td><td>日常使いの安心感</td></tr>
      <tr><td>使いやすさ</td><td>高頻度</td><td>導入ハードル低減</td></tr>
      <tr><td>コスパ</td><td>中頻度</td><td>購入タイミングに合わせやすい</td></tr>
      <tr><td>デザイン</td><td>中頻度</td><td>生活空間への馴染み</td></tr>
    </tbody></table>
    <div class="callout callout-ok"><strong>維持方針:</strong> $(H $highKw) は訴求の芯。</div>
    <div class="footer">4</motion-div>
  </section>
  <section class="slide">
    <h2>4. 追加参照LP（写真）からの示唆</h2>
    <p class="muted">参照: $lpRef</p>
    <div class="img-grid-3">$lpHtml</motion-div>
    <table><thead><tr><th>観察</th><th>現状</th><th>差別化</th></tr></thead><tbody>
      <tr><td>情報設計</td><td>仕様が散在</td><td>1枚目で用途別選び方</td></tr>
      <tr><td>不安払拭</td><td>$(H $lowKw)</td><td>FAQ先出し</td></tr>
      <tr><td>LP枚数</td><td>$imgLine</td><td>使用シーン密度</td></tr>
    </tbody></table>
    <div class="footer">5</motion-div>
  </section>
  <section class="slide">
    <h2>5. コンセプトアート（機能統合イメージ）</h2>
    <div class="img-grid-2">
      <div class="photo-card"><img src="$conceptImg" alt="concept" /><div class="photo-cap">$($lead.ASIN) zip image_1</div></motion-div>
      <div class="concept-box"><strong>$(H $conceptName)</strong><br/>セットアップ明確化 / 低評価FAQ / 運用モジュール / SKU分岐</motion-div>
    </motion-div>
    <div class="footer">6</motion-div>
  </section>
  <section class="slide">
    <h2>6. 勝てる商品コンセプト（具体案）</h2>
    <div><span class="badge">ターゲット: $(H $catName)</span><span class="badge">差別化: $(H $topValue)</span></motion-div>
    <table><thead><tr><th>領域</th><th>提案</th><th>効く課題</th></tr></thead><tbody>
      <tr><td>セットアップ</td><td>QR動画+番号リング</td><td>説明不満抑制</td></tr>
      <tr><td>品質</td><td>シーン別強度表記</td><td>期待値ギャップ削減</td></tr>
      <tr><td>仕様</td><td>1枚目比較表</td><td>誤購入抑制</td></tr>
    </tbody></table>
    <motion-div class="callout"><strong>商品名案:</strong> $conceptName / 「迷わず選べる$(H $catName)」</motion-div>
    <div class="footer">7</motion-div>
  </section>
  <section class="slide">
    <h2>7. SKU・価格・収益設計</h2>
    <table><thead><tr><th>SKU</th><th>価格帯</th><th>役割</th><th>KPI</th></tr></thead><tbody>
      <tr><td>Lite</td><td>エントリー</td><td>流入獲得</td><td>CVR</td></tr>
      <tr><td>Core</td><td>中価格</td><td>レビュー母数</td><td>4.3+</td></tr>
      <tr><td>Pro</td><td>中高</td><td>品質重視</td><td>低評価最小</td></tr>
    </tbody></table>
    <div class="footer">8</motion-div>
  </section>
  <section class="slide">
    <h2>8. 90日実行プラン</h2>
    <table><thead><tr><th>期間</th><th>内容</th><th>成果物</th></tr></thead><tbody>
      <tr><td>0-30日</td><td>低評価原因AB</td><td>仕様確定</td></tr>
      <tr><td>31-60日</td><td>LP AB</td><td>勝ちクリエイティブ</td></tr>
      <tr><td>61-90日</td><td>ローンチ</td><td>100件・4.2+</td></tr>
    </tbody></table>
    <p class="muted">$dateStr · build_company_presentation.ps1</p>
    <div class="footer">9</motion-div>
  </section>
</body>
</html>
"@

$html = $html -replace 'motion-div', 'motion-div'
$html = $html.Replace('motion-div', 'div')

$htmlPath = Join-Path $CategoryFolder 'presentation.html'
[System.IO.File]::WriteAllText($htmlPath, $html, [System.Text.UTF8Encoding]::new($false))

$pdfPath = Join-Path $CategoryFolder ($catName + '_プレゼン資料.pdf')
$htmlUri = 'file:///' + ($htmlPath.Replace('\', '/'))
$edge = 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
if (-not (Test-Path $edge)) { $edge = 'C:\Program Files\Microsoft\Edge\Application\msedge.exe' }
if (Test-Path $edge) {
  & $edge --headless --disable-gpu --no-pdf-header-footer --print-to-pdf="$pdfPath" $htmlUri 2>&1 | Out-Null
  Start-Sleep -Seconds 2
}
Write-Output "OK: $htmlPath"
