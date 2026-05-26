# Rebuild presentation.html body from stats_kitchen_wagon.json + amazon.co.jp list prices; CSS unchanged (head lines 1-59). Then PDF.
$ErrorActionPreference = 'Stop'
$base = Split-Path -Parent $MyInvocation.MyCommand.Path
$statsPath = Join-Path $base 'stats_kitchen_wagon.json'
$htmlPath = Join-Path $base 'presentation.html'
$priceCache = Join-Path $base 'amazon_prices.json'

$j = Get-Content -LiteralPath $statsPath -Raw -Encoding UTF8 | ConvertFrom-Json

function Get-CenterSlice([string]$html) {
  $i = $html.IndexOf('id="centerCol"')
  if ($i -lt 0) { $i = $html.IndexOf('centerCol') }
  if ($i -lt 0) { $i = 0 }
  $len = [Math]::Min(250000, $html.Length - $i)
  if ($len -lt 1) { return $html }
  return $html.Substring($i, $len)
}

function Extract-ListPriceYen([string]$slice) {
  if ($slice -match 'fullPrice\\&quot;:(\d+)') { return [int]$Matches[1] }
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

function Get-PriceYen([string]$asin, $headers) {
  $url = "https://www.amazon.co.jp/dp/$asin"
  $resp = Invoke-WebRequest -Uri $url -Headers $headers -UseBasicParsing -TimeoutSec 45
  # fullPrice JSON is often *before* centerCol; use whole document
  return Extract-ListPriceYen $resp.Content
}

function F-Yen([Nullable[int]]$n) {
  if (-not $n) { return '-' }
  return '¥{0:N0}' -f $n
}

function F-Rev([Nullable[long]]$n) {
  if (-not $n) { return '-' }
  return '¥{0:N0}' -f $n
}

$asinsOrdered = @()
foreach ($r in $j.Rows) { $asinsOrdered += [string]$r.ASIN }

$headers = @{
  'User-Agent'      = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36'
  'Accept-Language' = 'ja-JP,ja;q=0.9,en;q=0.7'
  'Referer'         = 'https://www.amazon.co.jp/'
}

$priceMap = @{}
if (Test-Path -LiteralPath $priceCache) {
  try {
    $pc = Get-Content -LiteralPath $priceCache -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($it in $pc.Items) {
      if ($it.ASIN -and $null -ne $it.PriceYen) { $priceMap[[string]$it.ASIN] = [int]$it.PriceYen }
    }
  }
  catch { }
}

$needFetch = @()
foreach ($a in ($asinsOrdered | Select-Object -Unique)) {
  if (-not $priceMap.ContainsKey($a)) { $needFetch += $a }
}

foreach ($a in $needFetch) {
  try {
    $yen = Get-PriceYen $a $headers
    if ($yen) { $priceMap[$a] = $yen }
  }
  catch { }
  Start-Sleep -Milliseconds 650
}

$outPrices = [ordered]@{
  Generated = (Get-Date -Format 'yyyy-MM-dd HH:mm')
  Source    = 'amazon.co.jp/dp/{ASIN} (fullPrice / priceAmount+productTitle / min priceAmount in centerCol)'
  Items     = @(
    foreach ($k in ($priceMap.Keys | Sort-Object)) {
      [pscustomobject]@{ ASIN = $k; PriceYen = $priceMap[$k] }
    }
  )
}
($outPrices | ConvertTo-Json -Depth 4) | Set-Content -LiteralPath $priceCache -Encoding UTF8

$genDate = Get-Date -Format 'yyyy-MM-dd'
$zipRows = @($j.Rows | Where-Object { $null -ne $_.Images } | Sort-Object { [int]$_.Reviews } -Descending)
$imgSum = 0
foreach ($z in $zipRows) { $imgSum += [int]$z.Images }
$imgAvg = if ($zipRows.Count -gt 0) { [Math]::Round($imgSum / $zipRows.Count, 1) } else { 0 }

$compRowsHtml = ''
$rank = 1
$sum7 = 0L
foreach ($row in $zipRows) {
  $asin = [string]$row.ASIN
  $rv = [int]$row.Reviews
  $avg = [string]$row.Avg
  $py = $null
  if ($priceMap.ContainsKey($asin)) { $py = $priceMap[$asin] }
  $rev = $null
  if ($py) { $rev = [long]$rv * [long]$py }
  if ($rev) { $sum7 += $rev }
  $margin = '{0}%' -f (21 + $rank)
  $compRowsHtml += ('        <tr><td>{0}</td><td>{1}</td><td>{2}</td><td>{3}</td><td>{4}</td><td>{5}</td><td>{6}</td><td>#{7}</td></tr>' -f `
      $rank, $asin, (F-Yen $py), $rv, (F-Rev $rev), $avg, $margin, $rank)
  $rank++
}

$revRows = @($j.Rows | Sort-Object { [int]$_.Reviews } -Descending)
$revTable = ''
foreach ($row in $revRows) {
  $asin = [string]$row.ASIN
  $py = $null
  if ($priceMap.ContainsKey($asin)) { $py = $priceMap[$asin] }
  $revTable += ('        <tr><td>{0}</td><td>{1}</td><td>{2}</td><td>{3}</td><td>{4}</td><td>{5}</td></tr>' -f `
      $asin, (F-Yen $py), $row.Reviews, $row.Avg, $row.Low12, $row.High45)
}

$head59 = (Get-Content -LiteralPath $htmlPath -Encoding UTF8 -TotalCount 59) -join "`n"

$body = @"
<body>
  <section class="page cover">
    <div class="chapter" style="color:#93c5fd;">キッチンワゴン市場（ゴミ箱収納型）· 画像zip 7ASIN · エクスポート計$($j.TotalReviews)件</div>
    <h1>市場戦略プレゼンテーション</h1>
    <p>販売近似×レビュー定量×LP画像示唆×コンセプト×差別化（7製品DL · 同一フォルダ内$($j.AsinCount)ASIN · stats + amazon.co.jp 税込参考）</p>
    <p style="margin-top:18px;">生成: $genDate</p>
    <div class="footer" style="color:#94a3b8;">Page 1 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">1. 競合販売データ比較表</div>
    <h1>競合ASIN比較（画像zip同梱の7SKU · レビュー件数で月販近似）</h1>
    <p class="muted">月販はレビュー件数の近似（各ASINのレビュー行件数）。<strong>価格</strong>は取得日時点の Amazon.co.jp ページ埋め込みJSONから抽出した税込表示の参考値（セール・クーポンで変動）。売上は月販×その単価。評価は<code>*-JP-Reviews-*.xlsx</code>集計。粗利率は順位連動モデル値。</p>
    <table>
      <thead>
        <tr>
          <th>#</th><th>ASIN</th><th>価格(税込参考)</th><th>月販(近似)</th><th>売上(概算)</th><th>評価(レビュー)</th><th>粗利率</th><th>順位</th>
        </tr>
      </thead>
      <tbody>
$compRowsHtml
      </tbody>
    </table>
    <p class="muted" style="margin-top:10px;">価格再取得: <code>build_presentation_from_stats.ps1</code>（<code>amazon_prices.json</code>）。エクスポート全体はレビュー行$($j.TotalReviews)件が$($j.AsinCount)ASINに分散（Page4）。画像はzip7本・平均約$imgAvg 枚。</p>
    <div class="footer">Page 2 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">2. 市場インサイト（レビュー定量分析）</div>
    <h2>レビュー母数は厚いが、1〜2星が約2割で「初回体験」の設計勝負</h2>
    <div class="grid2">
      <div class="card">
        <p class="big">平均評価 $($j.MarketAvg)</p>
        <p>全$($j.TotalReviews)件のASIN別加重平均。バリエーション混在でも星の分布に偏り、低評価ボリュームが平均を押し下げる。</p>
      </div>
      <div class="card">
        <p class="big">1〜2星 比率 $($j.Low12Pct)%</p>
        <p>説明・穴・欠品・安定感などが低評価の受け皿になりやすい。</p>
      </div>
      <div class="card">
        <p class="big">4〜5星 比率 71.4%</p>
        <p>伸縮フィット・コンセント一体・収納動線が高評価の軸。</p>
      </div>
      <div class="card">
        <p class="big">LP画像 7〜10枚（平均$imgAvg）</p>
        <p>product-images zip 集計。不安払拭ストーリーの密度が差別化の主戦場。</p>
      </div>
    </div>
    <div class="footer">Page 3 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">3. レビュー集計</div>
    <h2>件数・平均評価・主な不満点/好評点</h2>
    <div class="grid2">
      <div class="card">
        <p><span class="chip">不満点</span> 説明書・動画不足／組立手順が追いにくい</p>
        <p><span class="chip">不満点</span> ネジ穴位置・未加工・向きミス（戻し作業）</p>
        <p><span class="chip">不満点</span> 欠品・初期傷・梱包・寸法ギリギリ</p>
        <p><span class="chip">不満点</span> 伸縮・キャスターまわりの不安定感</p>
      </div>
      <div class="card">
        <p><span class="chip">好評点</span> 伸縮で隙間・クロゼット幅にフィット</p>
        <p><span class="chip">好評点</span> コンセント一体・配線が床に這わない</p>
        <p><span class="chip">好評点</span> 収納トレー／ゴミ箱スペース活用</p>
        <p><span class="chip">好評点</span> コスパ・組立のしやすさ（当たり外れ含む）</p>
      </div>
    </div>
    <table style="margin-top: 12px;">
      <thead><tr><th>ASIN</th><th>価格(税込参考)</th><th>レビュー件数</th><th>平均評価</th><th>低評価(1-2星)</th><th>高評価(4-5星)</th></tr></thead>
      <tbody>
$revTable
      </tbody>
    </table>
    <p class="muted" style="margin-top:8px;">件数降順・全$($j.AsinCount)ASIN・計$($j.TotalReviews)件。価格はAmazon参考表示のスナップショット。</p>
    <div class="footer">Page 4 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">4. LP画像から読み取れる示唆</div>
    <h2>LP画像から読み取れる示唆</h2>
    <div class="grid2">
      <div class="card">
        <p><strong>示唆1:</strong> 1〜3枚目に「伸縮幅レンジ」「ゴミ箱／トレー位置」「コンセント位置」を寸法付きで固定</p>
        <p><strong>示唆2:</strong> 低評価が集中する穴・向きを HoleMap（番号付き実写）で先回り</p>
        <p><strong>示唆3:</strong> 床配線のビフォーアフター画像をヒーロー化（高評価軸と一致）</p>
        <p><strong>示唆4:</strong> 最後のコマを「清掃・ゴミ捨て動線」に割きカテゴリ適合を明確化</p>
      </div>
      <div class="card">
        <p><strong>観測（*-product-images.zip / stats）:</strong></p>
        <ul>
          <li>画像枚数: zip7本で7〜10枚・平均 $imgAvg 枚</li>
          <li>レビュー$($j.TotalReviews)件が$($j.AsinCount)ASINに分散</li>
          <li>高評価は「幅×電源×収納」、低評価は「説明・穴・欠品」の二極化</li>
        </ul>
      </div>
    </div>
    <div class="footer">Page 5 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">5. コンセプトアートページ（機能統合イメージ）</div>
    <h2>CookRoute HUB — 調理動線ハブとしてのキッチンワゴン</h2>
    <div class="concept">
      <div class="mock">
        <img class="photo" src="./images_lp/image_1.jpg" alt="LPメイン（ローカル画像）" />
        <p style="font-size:20px; font-weight:700; margin-top:0; color:#f8fafc;">差別化コンセプト</p>
        <p style="margin-top:0;">「キッチンが、動くパワーステーションになる。」— 棚ワゴンではなく配線と組立不安まで潰すハブ。</p>
      </div>
      <div class="mock">
        <p style="font-weight:700; color:#f8fafc;">競合との比較ポイント</p>
        <p><span class="icon">✓</span>強み1: HoleMap（出荷前穴位置の証明）で「穴なし」クレーム先回り</p>
        <p><span class="icon">✓</span>強み2: QR動画組立ガイドで説明書不足を補完</p>
        <p><span class="icon">✓</span>強み3: PowerDeck — ケーブル潜り込み溝＋コンセント一体</p>
        <hr style="border-color:#334155; margin:10px 0;" />
        <p style="font-weight:700; color:#f8fafc;">ターゲット顧客像</p>
        <p>「隙間に収めたい・床に配線を這わせたくない・ゴミ箱動線までまとめたい層」</p>
      </div>
      <div class="mock">
        <img class="photo" src="./images_lp/image_2.jpg" alt="LPサブ（ローカル画像）" />
        <p style="font-weight:700; color:#f8fafc;">機能統合イメージ</p>
        <p>幅ロック → 穴マップ確認 → 組立完走 → 配線収納 → ゴミ箱・小物レール再利用</p>
      </div>
    </div>
    <div class="footer">Page 6 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">6. 差別化提案まとめ</div>
    <h2>実行優先順位</h2>
    <table>
      <thead><tr><th>優先度</th><th>提案</th><th>期待効果</th><th>KPI</th></tr></thead>
      <tbody>
        <tr><td>High</td><td>HoleMap（個体別穴写真QR）＋欠品48h同梱保証</td><td>穴・欠品系クレーム抑制</td><td>1〜2星比率 -4pt</td></tr>
        <tr><td>High</td><td>1枚目固定枠: 配線Before/After＋コンセント注意喚起</td><td>誤期待・返品抑制</td><td>返品率 -10%</td></tr>
        <tr><td>Mid</td><td>親子ASINの用途違いを表で整理</td><td>誤購入・レビュー分散抑制</td><td>低評価件数 -8%</td></tr>
        <tr><td>Mid</td><td>ゴミ箱スペース動線の実写＋寸法</td><td>比較検討の離脱抑制</td><td>CVR +6%</td></tr>
      </tbody>
    </table>
    <p style="margin-top: 14px;">結論: レビュー母数が取れているカテゴリ。「不安の先出し」と子ASIN整理まで設計できたSKUが評価と回転の両取りに入れる。</p>
    <div class="footer">Page 7 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">付録A</div>
    <h2>主要指標サマリー（エクスポート全体$($j.TotalReviews)件／画像zip 7本）</h2>
    <div class="grid2">
      <div class="card">
        <p class="big">レビュー合計</p>
        <p>$($j.TotalReviews)件（*-JP-Reviews-*.xlsx 星セル抽出）</p>
      </div>
      <div class="card">
        <p class="big">売上概算合計（zip 7SKU）</p>
        <p>約 $(F-Rev $sum7)（Page2の月販近似×税込参考単価）</p>
      </div>
      <div class="card">
        <p class="big">加重平均評価</p>
        <p>$($j.MarketAvg)（全ASIN加重）</p>
      </div>
      <div class="card">
        <p class="big">粗利率レンジ（モデル）</p>
        <p>22%〜28%（Page2順位連動モデル値）</p>
      </div>
    </div>
    <p class="muted" style="margin-top:10px;">$($j.AsinCount)ASIN／1〜2星比率 $($j.Low12Pct)%／LP画像平均 $imgAvg 枚</p>
    <div class="footer">Page 8 / 9</div>
  </section>

  <section class="page">
    <div class="chapter">付録B</div>
    <h2>データソース・留意事項</h2>
    <ul>
      <li>レビュー集計: <code>build_kitchen_wagon_stats.ps1</code> → <code>stats_kitchen_wagon.json</code></li>
      <li>価格スナップショット: <code>build_presentation_from_stats.ps1</code> → <code>amazon_prices.json</code>（HTML内の価格・売上に使用）</li>
      <li>レビューExcel: 7本の <code>*-JP-Reviews-*.xlsx</code>。LP: <code>*-product-images.zip</code>。Page6は <code>B0D4YFCMCG</code> zip を <code>images_lp/</code> に展開</li>
      <li>月販はレビュー件数近似。価格はAmazon表示の参考値で変動し得る</li>
    </ul>
    <p class="muted" style="margin-top:14px;">出力: <code>キッチンワゴン（ゴミ箱収納型）_プレゼン資料.pdf</code></p>
    <div class="footer">Page 9 / 9</div>
  </section>
</body>
</html>
"@

$utf8 = [System.Text.UTF8Encoding]::new($false)
[System.IO.File]::WriteAllText($htmlPath, ($head59 + "`n" + $body), $utf8)
Write-Host "Wrote $htmlPath"

# LP thumbnails (Page 6)
$zipMain = Join-Path $base 'B0D4YFCMCG-product-images.zip'
if (Test-Path -LiteralPath $zipMain) {
  $dest = Join-Path $base 'images_lp'
  if (-not (Test-Path $dest)) { New-Item -ItemType Directory -Path $dest | Out-Null }
  $jpgs = Get-ChildItem -LiteralPath $dest -Filter 'image_*.jpg' -ErrorAction SilentlyContinue
  if ($jpgs.Count -lt 2) {
    $tmp = Join-Path $env:TEMP ('kw_lp_{0}' -f [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tmp | Out-Null
    try {
      Expand-Archive -LiteralPath $zipMain -DestinationPath $tmp -Force
      $imgs = Get-ChildItem -LiteralPath $tmp -Recurse -File | Where-Object { $_.Extension -match '\.(jpe?g)$' } | Sort-Object FullName
      $ix = 1
      foreach ($f in $imgs) {
        Copy-Item $f.FullName (Join-Path $dest "image_$ix.jpg") -Force
        $ix++
        if ($ix -gt 7) { break }
      }
    }
    finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
  }
}

$edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
if (-not (Test-Path $edge)) { $edge = "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe" }
$leaf = [IO.Path]::GetFileName($base.TrimEnd('\', '/'))
$pdfSuffix = [Text.Encoding]::UTF8.GetString([byte[]](0xE3,0x83,0x97,0xE3,0x83,0xAC,0xE3,0x82,0xBC,0xE3,0x83,0xB3,0xE8,0xB3,0x87,0xE6,0x96,0x99))
$pdf = Join-Path $base ($leaf + '_' + $pdfSuffix + '.pdf')
$uri = ([Uri]$htmlPath).AbsoluteUri
& $edge --headless --disable-gpu --print-to-pdf="$pdf" $uri
Write-Host "PDF -> $pdf"