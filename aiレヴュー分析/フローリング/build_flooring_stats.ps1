param(
  [string]$BaseDir = $PSScriptRoot
)

$ErrorActionPreference = "Stop"

function HtmlEscape([object]$value) {
  if ($null -eq $value) { return "" }
  return [System.Net.WebUtility]::HtmlEncode([string]$value)
}

function ToNumber([object]$value) {
  if ($null -eq $value) { return $null }
  $s = ([string]$value) -replace "[^\d\.\-]", ""
  if ([string]::IsNullOrWhiteSpace($s)) { return $null }
  $n = 0.0
  if ([double]::TryParse($s, [ref]$n)) { return $n }
  return $null
}

function FormatYen([object]$value) {
  $n = ToNumber $value
  if ($null -eq $n) { return HtmlEscape $value }
  return "¥{0:N0}" -f $n
}

function FormatNum([object]$value) {
  $n = ToNumber $value
  if ($null -eq $n) { return HtmlEscape $value }
  return "{0:N0}" -f $n
}

function ReleaseCom($obj) {
  if ($null -ne $obj) {
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj)
  }
}

$salesPath = Join-Path $BaseDir "amazon flooring data.xlsx"
$reviewFiles = Get-ChildItem -LiteralPath $BaseDir -Filter "*-JP-Reviews-*.xlsx" | Sort-Object Name
$keywordPath = Get-ChildItem -LiteralPath $BaseDir -Filter "ReverseASIN-*.xlsx" | Select-Object -First 1
$imageDir = Join-Path $BaseDir "images_lp"
New-Item -ItemType Directory -Force -Path $imageDir | Out-Null

$conceptSvg = @'
<svg xmlns="http://www.w3.org/2000/svg" width="900" height="560" viewBox="0 0 900 560">
  <defs>
    <linearGradient id="bg" x1="0" x2="1" y1="0" y2="1">
      <stop offset="0" stop-color="#f8fafc"/>
      <stop offset="1" stop-color="#e0f2fe"/>
    </linearGradient>
    <linearGradient id="wood" x1="0" x2="1">
      <stop offset="0" stop-color="#c89b63"/>
      <stop offset="1" stop-color="#f3d19b"/>
    </linearGradient>
  </defs>
  <rect width="900" height="560" rx="36" fill="url(#bg)"/>
  <text x="56" y="70" font-family="Segoe UI, sans-serif" font-size="34" font-weight="700" fill="#0f172a">FireRetry Floor Sheet</text>
  <text x="56" y="112" font-family="Segoe UI, sans-serif" font-size="20" fill="#475569">準不燃・貼り直し・熱変形対策で選ばれる高機能床シート</text>
  <g transform="translate(70 170)">
    <rect x="0" y="0" width="760" height="270" rx="22" fill="#fff" stroke="#bfdbfe" stroke-width="4"/>
    <g transform="translate(42 38)">
      <rect x="0" y="0" width="680" height="52" rx="10" fill="url(#wood)"/>
      <rect x="0" y="68" width="680" height="52" rx="10" fill="url(#wood)"/>
      <rect x="0" y="136" width="680" height="52" rx="10" fill="url(#wood)"/>
      <path d="M28 26 C110 8 172 46 246 24 S396 8 494 30 S628 48 660 22" fill="none" stroke="#8b5e34" stroke-width="4" opacity=".55"/>
      <path d="M22 94 C122 112 194 80 278 100 S440 128 520 92 S624 80 660 106" fill="none" stroke="#8b5e34" stroke-width="4" opacity=".5"/>
      <path d="M34 162 C108 138 188 172 268 154 S400 130 492 160 S620 186 654 152" fill="none" stroke="#8b5e34" stroke-width="4" opacity=".5"/>
    </g>
  </g>
  <g font-family="Segoe UI, sans-serif" font-size="22" fill="#0f172a">
    <rect x="82" y="470" width="210" height="50" rx="25" fill="#dbeafe"/>
    <text x="116" y="503">準不燃/防炎</text>
    <rect x="344" y="470" width="210" height="50" rx="25" fill="#dcfce7"/>
    <text x="382" y="503">貼り直し可</text>
    <rect x="606" y="470" width="210" height="50" rx="25" fill="#fef3c7"/>
    <text x="642" y="503">熱変形対策</text>
  </g>
</svg>
'@
$conceptSvg | Set-Content -LiteralPath (Join-Path $imageDir "image_1.svg") -Encoding UTF8

$excel = $null
$sales = @()
$reviews = @()
$keywords = @()

try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false

  if (Test-Path -LiteralPath $salesPath) {
    $wb = $excel.Workbooks.Open($salesPath)
    try {
      $ws = $wb.Worksheets.Item(1)
      $used = $ws.UsedRange
      for ($r = 2; $r -le $used.Rows.Count; $r++) {
        $asin = [string]$ws.Cells.Item($r, 1).Text
        if ([string]::IsNullOrWhiteSpace($asin)) { continue }
        if ($asin.Trim() -eq "合計/平均") { continue }
        $sales += [pscustomobject]@{
          ASIN = $asin.Trim()
          Product = [string]$ws.Cells.Item($r, 2).Text
          Brand = [string]$ws.Cells.Item($r, 3).Text
          Seller = [string]$ws.Cells.Item($r, 4).Text
          Fulfillment = [string]$ws.Cells.Item($r, 5).Text
          Launch = [string]$ws.Cells.Item($r, 6).Text
          Price = [string]$ws.Cells.Item($r, 7).Text
          Revenue = [string]$ws.Cells.Item($r, 8).Text
          Units = [string]$ws.Cells.Item($r, 9).Text
          Rank = [string]$ws.Cells.Item($r, 10).Text
          ClickRate = [string]$ws.Cells.Item($r, 11).Text
          Conversion = [string]$ws.Cells.Item($r, 12).Text
        }
      }
    } finally {
      $wb.Close($false)
      ReleaseCom $wb
    }
  }

  $goodTerms = @("貼りやす", "簡単", "きれい", "防水", "厚", "しっかり", "おしゃれ", "カット", "賃貸", "掃除", "見た目", "リフォーム", "安い", "満足")
  $badTerms = @("剥が", "浮き", "薄", "ずれ", "匂", "臭", "色", "違", "傷", "粘着", "隙間", "滑", "破れ", "反り", "難しい", "足りない", "汚れ")
  $goodCounts = @{}
  $badCounts = @{}
  foreach ($t in $goodTerms) { $goodCounts[$t] = 0 }
  foreach ($t in $badTerms) { $badCounts[$t] = 0 }

  foreach ($file in $reviewFiles) {
    $asinFromFile = ($file.BaseName -split "-")[0]
    $wb = $excel.Workbooks.Open($file.FullName)
    try {
      $ws = $wb.Worksheets.Item(1)
      $used = $ws.UsedRange
      $count = 0
      $sum = 0.0
      $low = 0
      $high = 0
      $images = 0
      $samplesLow = New-Object System.Collections.Generic.List[string]
      $samplesHigh = New-Object System.Collections.Generic.List[string]

      for ($r = 2; $r -le $used.Rows.Count; $r++) {
        $rating = ToNumber $ws.Cells.Item($r, 7).Text
        if ($null -eq $rating) { continue }
        $count++
        $sum += $rating
        $title = [string]$ws.Cells.Item($r, 2).Text
        $body = [string]$ws.Cells.Item($r, 3).Text
        $text = "$title $body"
        $imageCount = ToNumber $ws.Cells.Item($r, 9).Text
        if ($null -ne $imageCount) { $images += [int]$imageCount }

        foreach ($term in $goodTerms) {
          if ($text.Contains($term)) { $goodCounts[$term]++ }
        }
        foreach ($term in $badTerms) {
          if ($text.Contains($term)) { $badCounts[$term]++ }
        }

        $snippet = ($text -replace "\s+", " ").Trim()
        if ($snippet.Length -gt 58) { $snippet = $snippet.Substring(0, 58) + "..." }
        if ($rating -le 2) {
          $low++
          if ($samplesLow.Count -lt 2 -and $snippet.Length -gt 0) { $samplesLow.Add($snippet) }
        }
        if ($rating -ge 4) {
          $high++
          if ($samplesHigh.Count -lt 2 -and $snippet.Length -gt 0) { $samplesHigh.Add($snippet) }
        }
      }
      $avg = if ($count -gt 0) { [math]::Round($sum / $count, 2) } else { 0 }
      $reviews += [pscustomobject]@{
        ASIN = $asinFromFile
        Reviews = $count
        Avg = $avg
        Low12 = $low
        Low12Pct = if ($count -gt 0) { [math]::Round($low * 100.0 / $count, 1) } else { 0 }
        High45 = $high
        High45Pct = if ($count -gt 0) { [math]::Round($high * 100.0 / $count, 1) } else { 0 }
        Images = $images
        LowSamples = @($samplesLow)
        HighSamples = @($samplesHigh)
      }
    } finally {
      $wb.Close($false)
      ReleaseCom $wb
    }
  }

  if ($keywordPath) {
    $wb = $excel.Workbooks.Open($keywordPath.FullName)
    try {
      $ws = $wb.Worksheets.Item(1)
      $used = $ws.UsedRange
      for ($r = 2; $r -le [Math]::Min($used.Rows.Count, 12); $r++) {
        $kw = [string]$ws.Cells.Item($r, 1).Text
        if ([string]::IsNullOrWhiteSpace($kw)) { continue }
        $keywords += [pscustomobject]@{
          Keyword = $kw
          Share = [string]$ws.Cells.Item($r, 3).Text
          SearchVolume = [string]$ws.Cells.Item($r, 4).Text
          Rank = [string]$ws.Cells.Item($r, 10).Text
        }
      }
    } finally {
      $wb.Close($false)
      ReleaseCom $wb
    }
  }
} finally {
  if ($excel) {
    $excel.Quit()
    ReleaseCom $excel
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}

$totalReviews = ($reviews | Measure-Object Reviews -Sum).Sum
$weightedAvg = if ($totalReviews -gt 0) { [math]::Round((($reviews | ForEach-Object { $_.Avg * $_.Reviews }) | Measure-Object -Sum).Sum / $totalReviews, 2) } else { 0 }
$totalLow = ($reviews | Measure-Object Low12 -Sum).Sum
$lowPct = if ($totalReviews -gt 0) { [math]::Round($totalLow * 100.0 / $totalReviews, 1) } else { 0 }
$totalHigh = ($reviews | Measure-Object High45 -Sum).Sum
$highPct = if ($totalReviews -gt 0) { [math]::Round($totalHigh * 100.0 / $totalReviews, 1) } else { 0 }
$topSales = $sales | Sort-Object { ToNumber $_.Revenue } -Descending | Select-Object -First 6
$topReviews = $reviews | Sort-Object Reviews -Descending
$topGood = $goodCounts.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 8
$topBad = $badCounts.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 8

$stats = [pscustomobject]@{
  Generated = (Get-Date -Format "yyyy-MM-dd HH:mm")
  Category = "フローリング"
  Summary = [pscustomobject]@{
    TotalReviews = $totalReviews
    MarketAvg = $weightedAvg
    Low12Pct = $lowPct
    High45Pct = $highPct
    SalesRows = $sales.Count
    ReviewFiles = $reviewFiles.Count
  }
  Sales = $sales
  Reviews = $topReviews
  GoodKeywords = $topGood
  BadKeywords = $topBad
  Keywords = $keywords
}
$stats | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $BaseDir "stats_flooring.json") -Encoding UTF8

function SalesRowsHtml($rows) {
  $out = ""
  foreach ($s in $rows) {
    $name = HtmlEscape $s.Product
    if ($name.Length -gt 34) { $name = $name.Substring(0, 34) + "..." }
    $out += "<tr><td><strong>$(HtmlEscape $s.ASIN)</strong><br><span class='muted'>$(HtmlEscape $s.Brand)</span></td><td>$name</td><td>$(FormatYen $s.Price)</td><td>$(FormatNum $s.Units)</td><td>$(FormatYen $s.Revenue)</td><td>$(HtmlEscape $s.Rank)</td><td>$(HtmlEscape $s.ClickRate)</td><td>$(HtmlEscape $s.Conversion)</td></tr>`n"
  }
  return $out
}

function ReviewRowsHtml($rows) {
  $out = ""
  foreach ($r in $rows) {
    $out += "<tr><td><strong>$(HtmlEscape $r.ASIN)</strong></td><td>$($r.Reviews)</td><td>$($r.Avg)</td><td>$($r.Low12) / $($r.Low12Pct)%</td><td>$($r.High45) / $($r.High45Pct)%</td><td>$($r.Images)</td></tr>`n"
  }
  return $out
}

function KeywordChipsHtml($items, $className) {
  $out = ""
  foreach ($i in $items) {
    if ($i.Value -le 0) { continue }
    $out += "<span class='chip $className'>$(HtmlEscape $i.Name) <b>$($i.Value)</b></span>"
  }
  return $out
}

function KeywordRowsHtml($rows) {
  $out = ""
  foreach ($k in $rows) {
    $out += "<tr><td>$(HtmlEscape $k.Keyword)</td><td>$(HtmlEscape $k.Share)</td><td>$(HtmlEscape $k.SearchVolume)</td><td>$(HtmlEscape $k.Rank)</td></tr>`n"
  }
  return $out
}

$salesRowsHtml = SalesRowsHtml $topSales
$reviewRowsHtml = ReviewRowsHtml $topReviews
$goodChipsHtml = KeywordChipsHtml $topGood "ok"
$badChipsHtml = KeywordChipsHtml $topBad "bad"
$keywordRowsHtml = KeywordRowsHtml $keywords
$bestSeller = $topSales | Select-Object -First 1
$highestReview = $topReviews | Sort-Object Avg -Descending | Select-Object -First 1
$riskLeader = $topReviews | Sort-Object Low12Pct -Descending | Select-Object -First 1
$generatedDate = Get-Date -Format "yyyy年M月d日"

$html = @"
<!doctype html>
<html lang="ja">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>フローリング 競合分析レポート</title>
  <style>
    @page { size: A4 landscape; margin: 12mm; }
    * { box-sizing: border-box; }
    body { margin: 0; font-family: "Segoe UI", "Yu Gothic UI", sans-serif; background: #f3f6fb; color: #1f2937; }
    .page { background: #fff; border: 1px solid #dbe3f0; border-radius: 12px; padding: 18px 22px 28px; min-height: 185mm; margin: 0 0 12mm; page-break-after: always; position: relative; overflow: hidden; }
    .page:last-child { page-break-after: auto; }
    .page.cover { background: linear-gradient(135deg, #0f172a, #1e3a5f); color: #fff; display: flex; flex-direction: column; justify-content: center; }
    .chapter { color: #2563eb; font-size: 14px; font-weight: 700; letter-spacing: .04em; margin-bottom: 8px; }
    .cover .chapter { color: #93c5fd; font-size: 16px; }
    h1 { font-size: 38px; line-height: 1.18; margin: 0 0 18px; }
    h2 { font-size: 27px; line-height: 1.25; margin: 0 0 12px; color: #0f172a; }
    h3 { font-size: 18px; margin: 0 0 8px; color: #111827; }
    p, li { font-size: 14px; line-height: 1.62; }
    .cover p { font-size: 16px; color: #dbeafe; max-width: 780px; }
    .muted { color: #64748b; font-size: 12px; }
    .grid2 { display: grid; grid-template-columns: repeat(2, 1fr); gap: 14px; }
    .grid3 { display: grid; grid-template-columns: repeat(3, 1fr); gap: 12px; }
    .grid4 { display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; }
    .card { border: 1px solid #dbeafe; background: #f8fbff; border-radius: 12px; padding: 13px; }
    .big { display: block; color: #0f172a; font-size: 29px; font-weight: 800; margin-bottom: 4px; }
    .chip { display: inline-block; border-radius: 999px; padding: 5px 10px; margin: 0 7px 8px 0; font-size: 13px; border: 1px solid #d6deea; background: #f8fafc; }
    .chip.ok { background: #ecfdf5; border-color: #bbf7d0; color: #065f46; }
    .chip.bad { background: #fef2f2; border-color: #fecaca; color: #991b1b; }
    table { width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 12.5px; }
    th, td { border: 1px solid #d6deea; padding: 7px 8px; text-align: left; vertical-align: top; }
    th { background: #edf3ff; font-weight: 700; color: #1e3a5f; }
    .concept { display: grid; grid-template-columns: 1.12fr 1fr 1fr; gap: 13px; align-items: stretch; }
    .photo { border: 1px solid #d6deea; border-radius: 14px; overflow: hidden; background: #f8fafc; min-height: 255px; }
    .photo img { width: 100%; height: 100%; object-fit: cover; display: block; }
    .mock { border: 2px dashed #93c5fd; border-radius: 14px; background: #eff6ff; padding: 14px; min-height: 255px; }
    .callout { border-left: 5px solid #2563eb; background: #eff6ff; padding: 10px 12px; border-radius: 8px; margin-top: 12px; font-size: 14px; }
    .footer { position: absolute; right: 22px; bottom: 10px; color: #64748b; font-size: 12px; }
    .cover .footer { color: #bfdbfe; }
    ul { padding-left: 20px; margin: 8px 0 0; }
  </style>
</head>
<body>
  <section class="page cover">
    <div class="chapter">フローリング / 競合分析レポート</div>
    <h1>市場戦略プレゼンテーション</h1>
    <p>販売データ、ASIN別レビュー、検索キーワードを統合し、貼るフローリング・床シート市場で勝つための商品改善と訴求方針を整理。</p>
    <p class="muted">データソース: amazon flooring data.xlsx / *-JP-Reviews-*.xlsx / ReverseASIN-JP-B0DX1KF1H6-Last-30-days.xlsx</p>
    <p>生成日: $generatedDate</p>
    <div class="footer">Page 1 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">1. 競合販売データ比較表</div>
    <h2>売上上位は「高単価×月販」のバランスで分かれる</h2>
    <table>
      <thead><tr><th>ASIN / ブランド</th><th>商品</th><th>価格</th><th>月販</th><th>推定月売上</th><th>ランキング</th><th>CTR</th><th>CVR</th></tr></thead>
      <tbody>
        $salesRowsHtml
      </tbody>
    </table>
    <div class="callout">トップ売上候補は <strong>$(HtmlEscape $bestSeller.ASIN)</strong>。価格だけでなく、レビュー蓄積と設置イメージの明確さが販売効率を左右している。</div>
    <div class="footer">Page 2 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">2. 市場インサイト</div>
    <h2>平均評価は高いが、失点は施工後の不安に集中</h2>
    <div class="grid2">
      <div class="card"><span class="big">$totalReviews</span><h3>レビュー母数</h3><p>6 ASIN合計。購入後の施工体験・耐久不安がレビュー上で見えやすい市場。</p></div>
      <div class="card"><span class="big">$weightedAvg</span><h3>市場平均評価</h3><p>基礎満足は一定水準。高評価は「簡単・見た目・掃除性」に寄る。</p></div>
      <div class="card"><span class="big">$lowPct%</span><h3>1〜2★比率</h3><p>低評価は剥がれ、浮き、色違い、粘着力、薄さへの不満が中心。</p></div>
      <div class="card"><span class="big">$highPct%</span><h3>4〜5★比率</h3><p>施工が成功したユーザーは満足度が高く、Before/After訴求と相性が良い。</p></div>
    </div>
    <div class="footer">Page 3 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">3. レビュー集計</div>
    <h2>不満は「剥がれ・浮き・色差」、好評は「簡単・きれい」</h2>
    <p><strong>好評頻出:</strong> $goodChipsHtml</p>
    <p><strong>不満頻出:</strong> $badChipsHtml</p>
    <table>
      <thead><tr><th>ASIN</th><th>件数</th><th>平均</th><th>1〜2★</th><th>4〜5★</th><th>画像投稿数</th></tr></thead>
      <tbody>
        $reviewRowsHtml
      </tbody>
    </table>
    <div class="callout">要点: 既存競合は「木目・防水・簡単施工」に寄りがち。勝つには、火まわり・賃貸退去・床暖房・ペット傷など、購入後の怖さを仕様で解決する必要がある。</div>
    <div class="footer">Page 4 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">4. LP画像からの示唆</div>
    <h2>LP画像から読み取れる示唆</h2>
    <div class="grid2">
      <div class="card"><h3>市場の定番訴求</h3><ul><li>木目・大理石などの柄バリエーション</li><li>防水、防汚、掃除しやすさ</li><li>ハサミやカッターでDIYできる簡単施工</li><li>賃貸でも雰囲気を変えられるBefore/After</li></ul></div>
      <div class="card"><h3>差別化余地</h3><ul><li>キッチン周りでも訴求できる準不燃/防炎グレード</li><li>退去時に原状回復しやすい貼り直し粘着</li><li>床暖房・日当たりで反りにくい耐熱コア</li><li>ペットの爪傷と滑りを抑える表面層</li></ul></div>
    </div>
    <div class="callout">LPは「貼ればきれい」では弱い。防火試験、貼り直し回数、床暖房可否、傷つきにくさなど、比較表で競合が即答できない仕様を前面化する。</div>
    <div class="footer">Page 5 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">5. コンセプト</div>
    <h2>FireRetry Floor：防火・貼り直し・耐熱で選ぶ床リメイク</h2>
    <div class="concept">
      <div class="photo"><img src="./images_lp/image_1.svg" alt="フローリング商品コンセプト"></div>
      <div class="card"><h3>主力仕様</h3><ul><li>準不燃/防炎グレードの表面層</li><li>3回程度の貼り直しを想定した微粘着層</li><li>床暖房・直射日光に配慮した耐熱コア</li><li>ペット爪傷・滑りを抑えるエンボス加工</li></ul></div>
      <div class="mock"><h3>LPで証明すること</h3><p>1. 防火/防炎の試験結果・適用範囲</p><p>2. 貼り直し後の粘着力比較</p><p>3. 熱による反り・収縮の比較</p><p>4. ペット滑り/傷の使用シーン</p></div>
    </div>
    <div class="footer">Page 6 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">6. 差別化提案</div>
    <h2>競合との差は「誰でも言える便利さ」ではなく規格・素材で作る</h2>
    <table>
      <thead><tr><th>領域</th><th>競合の主訴求</th><th>提案仕様・表現</th><th>期待効果</th></tr></thead>
      <tbody>
        <tr><td>防火・防炎</td><td>防水/防汚までが中心</td><td>準不燃相当または防炎性能を取得・明記。キッチン周り需要を狙う</td><td>高単価化しやすく、競合比較で強い理由になる</td></tr>
        <tr><td>貼り直し</td><td>強粘着 or 置くだけ</td><td>貼って剥がせる微粘着層。施工30分以内は再調整可能など条件を明記</td><td>賃貸・初心者の失敗リスクを下げ、購入ハードルを下げる</td></tr>
        <tr><td>熱変形対策</td><td>日当たり/床暖房の説明が弱い</td><td>耐熱コア、床暖房対応範囲、直射日光での反り比較を提示</td><td>浮き・反り・変形レビューを商品仕様で先回り</td></tr>
        <tr><td>ペット対応</td><td>掃除しやすい程度</td><td>爪傷に強いUVコート、防滑エンボス、消臭/抗菌表面をセット化</td><td>犬猫家庭に明確な選ぶ理由を作れる</td></tr>
        <tr><td>原状回復</td><td>賃貸OKの曖昧表現</td><td>糊残りしにくい剥離層、専用リムーバー同梱、下地NG表を明記</td><td>退去不安を解消し、レビュー低評価を減らす</td></tr>
      </tbody>
    </table>
    <p class="callout">結論: 次の商品は「おしゃれ・防水・簡単」では弱い。準不燃/防炎、貼り直し可能、床暖房対応、ペット耐傷防滑のように、仕様名だけで比較優位が伝わる機能を軸にする。</p>
    <div class="footer">Page 7 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">付録A</div>
    <h2>検索キーワードと需要の読み取り</h2>
    <div class="grid2">
      <div class="card"><span class="big">$($sales.Count)</span><h3>販売データ行数</h3><p>価格帯と月販の分布から、単価を上げるには施工安心の付加価値が必要。</p></div>
      <div class="card"><span class="big">$($reviewFiles.Count)</span><h3>レビュー対象ASIN</h3><p>評価差は大きくないため、低評価率の抑制が相対優位につながる。</p></div>
    </div>
    <table>
      <thead><tr><th>キーワード</th><th>シェア</th><th>検索量</th><th>順位情報</th></tr></thead>
      <tbody>
        $keywordRowsHtml
      </tbody>
    </table>
    <div class="footer">Page 8 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">付録B</div>
    <h2>データソース・再集計スクリプト</h2>
    <div class="grid2">
      <div class="card"><h3>入力データ</h3><ul><li>amazon flooring data.xlsx</li><li>B075XNTZ2F / B09Y2SKCQX / B0C27G9P3T / B0D7BPCY6X / B0F6BFT66Q / B0G1RH4PCX レビューExcel</li><li>ReverseASIN-JP-B0DX1KF1H6-Last-30-days.xlsx</li></ul></div>
      <div class="card"><h3>生成ファイル</h3><ul><li>build_flooring_stats.ps1</li><li>stats_flooring.json</li><li>presentation.html</li><li>フローリング_プレゼン資料.pdf</li></ul></div>
    </div>
    <p class="callout">再集計時は同フォルダで <strong>powershell -ExecutionPolicy Bypass -File .\build_flooring_stats.ps1</strong> を実行。Excelファイルを読み直してHTMLとPDFを更新する。</p>
    <div class="footer">Page 9 / 9</div>
  </section>
</body>
</html>
"@

$htmlPath = Join-Path $BaseDir "presentation.html"
$pdfPath = Join-Path $BaseDir "フローリング_プレゼン資料.pdf"
$html | Set-Content -LiteralPath $htmlPath -Encoding UTF8

$edgeCandidates = @(
  "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
  "C:\Program Files\Microsoft\Edge\Application\msedge.exe"
)
$edge = $edgeCandidates | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if ($edge) {
  $htmlUri = ([System.Uri]$htmlPath).AbsoluteUri
  & $edge --headless --disable-gpu --print-to-pdf="$pdfPath" "$htmlUri" | Out-Null
}

Write-Output "Generated: $htmlPath"
Write-Output "Generated: $(Join-Path $BaseDir 'stats_flooring.json')"
if (Test-Path -LiteralPath $pdfPath) {
  Write-Output "Generated: $pdfPath"
} else {
  Write-Output "PDF not generated: Microsoft Edge was not found."
}




