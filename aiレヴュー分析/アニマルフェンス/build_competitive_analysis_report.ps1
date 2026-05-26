Add-Type -AssemblyName System.IO.Compression.FileSystem

function Read-XlsxRows([string]$Path) {
  $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
  function Read-EntryXml($zip, $path) {
    $entry = $zip.GetEntry($path)
    if (-not $entry) { return $null }
    $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    [xml]$xml = $sr.ReadToEnd()
    $sr.Close()
    return $xml
  }
  try {
    $shared = @()
    $sst = Read-EntryXml $zip 'xl/sharedStrings.xml'
    if ($sst) {
      foreach ($si in $sst.sst.si) { $shared += [string]$si.InnerText }
    }
    $sheet = Read-EntryXml $zip 'xl/worksheets/sheet1.xml'
    $rows = @()
    foreach ($row in $sheet.worksheet.sheetData.row) {
      $cells = @{}
      foreach ($c in $row.c) {
        $v = if ($c.v) { [string]$c.v } else { '' }
        if ($c.t -eq 's' -and $v -ne '') { $v = $shared[[int]$v] }
        elseif ($c.t -eq 'inlineStr') { $v = [string]$c.is.InnerText }
        $col = ([regex]::Match([string]$c.r, '^[A-Z]+')).Value
        $cells[$col] = $v.Trim()
      }
      $rows += [pscustomobject]@{ Row=[int]$row.r; Cells=$cells }
    }
    return $rows
  }
  finally { $zip.Dispose() }
}

function HtmlEncode([object]$Value) {
  return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function Match-Any([string]$Text, [string[]]$Words) {
  foreach ($w in $Words) { if ($Text -like "*$w*") { return $true } }
  return $false
}

function Theme-List([string]$Text) {
  $themes = New-Object System.Collections.Generic.List[string]
  if (Match-Any $Text @('2人','一人','1人','作業','大変','辛い','根気','杭打','埋め込','石','設置','取り付け','インストール')) { $themes.Add('設置作業負荷') }
  if (Match-Any $Text @('強度','頑丈','しっかり','凹','固定','支柱','杭','金網','フェンス','脱走','大型犬','小型犬','ぶつか')) { $themes.Add('強度・固定安定') }
  if (Match-Any $Text @('足らない','短い','長さ','10m','20m','巻','サイズ','高さ')) { $themes.Add('寸法・検品信頼') }
  if (Match-Any $Text @('値段','価格','半額','コスパ','ホームセンター','安い','高い')) { $themes.Add('価格納得感') }
  if (Match-Any $Text @('細い','切れ','ニッパー','網','針金','ネット')) { $themes.Add('素材・加工性') }
  if ($themes.Count -eq 0) { $themes.Add('その他') }
  return $themes.ToArray()
}

$xlsx = Get-ChildItem -Filter *.xlsx | Sort-Object LastWriteTime -Descending | Select-Object -First 1
if (-not $xlsx) { throw 'レビューExcelが見つかりません。' }
$rows = Read-XlsxRows $xlsx.FullName
$dataRows = $rows | Where-Object { $_.Row -gt 1 -and $_.Cells.ContainsKey('A') -and $_.Cells['A'] }
$reviews = @()
foreach ($r in $dataRows) {
  $rating = 0
  [void][int]::TryParse([string]$r.Cells['G'], [ref]$rating)
  $helpful = 0
  [void][int]::TryParse([string]$r.Cells['H'], [ref]$helpful)
  $imageCount = 0
  [void][int]::TryParse([string]$r.Cells['I'], [ref]$imageCount)
  $text = (([string]$r.Cells['B']) + "。" + ([string]$r.Cells['C'])).Trim()
  $reviews += [pscustomobject]@{
    asin = [string]$r.Cells['A']
    title = [string]$r.Cells['B']
    body = [string]$r.Cells['C']
    rating = $rating
    helpful = $helpful
    imageCount = $imageCount
    variant = [string]$r.Cells['F']
    date = [string]$r.Cells['S']
    themes = @(Theme-List $text)
  }
}

$total = $reviews.Count
$avg = [math]::Round((($reviews | Measure-Object rating -Average).Average), 2)
$dist = @{}
1..5 | ForEach-Object { $dist[[string]$_] = @($reviews | Where-Object rating -eq $_).Count }
$themeCounts = @{}
foreach ($rv in $reviews) { foreach ($t in $rv.themes) { if (-not $themeCounts.ContainsKey($t)) { $themeCounts[$t] = 0 }; $themeCounts[$t]++ } }
$themeSummary = $themeCounts.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { [pscustomobject]@{ theme=$_.Key; count=$_.Value; share=[math]::Round($_.Value / [math]::Max(1,$total) * 100, 1) } }

$asinStats = @()
foreach ($g in ($reviews | Group-Object asin | Sort-Object Count -Descending)) {
  $items = @($g.Group)
  $asinStats += [pscustomobject]@{
    asin = $g.Name
    reviews = $items.Count
    avgRating = [math]::Round((($items | Measure-Object rating -Average).Average), 2)
    low = @($items | Where-Object { $_.rating -le 2 }).Count
    high = @($items | Where-Object { $_.rating -ge 4 }).Count
    imageReviews = @($items | Where-Object { $_.imageCount -gt 0 }).Count
    helpful = (($items | Measure-Object helpful -Sum).Sum)
    variants = @($items | ForEach-Object variant | Where-Object { $_ } | Sort-Object -Unique)
    topThemes = @($items | ForEach-Object { $_.themes } | Group-Object | Sort-Object Count -Descending | Select-Object -First 3 | ForEach-Object { "$($_.Name)($($_.Count))" })
    samplePositive = @($items | Where-Object { $_.rating -ge 4 -and $_.body } | Sort-Object helpful -Descending | Select-Object -First 1)
    sampleNegative = @($items | Where-Object { $_.rating -le 2 -and $_.body } | Sort-Object helpful -Descending | Select-Object -First 1)
  }
}

$stats = [pscustomobject]@{
  sourceFile = $xlsx.Name
  generatedAt = (Get-Date -Format 'yyyy-MM-dd HH:mm')
  totalReviews = $total
  uniqueAsins = ($asinStats.Count)
  averageRating = $avg
  ratingDistribution = $dist
  themes = $themeSummary
  asins = $asinStats
}
$stats | ConvertTo-Json -Depth 8 | Set-Content -Path 'animal_fence_review_stats.json' -Encoding UTF8

$cards = @()
foreach ($s in $asinStats) {
  $variantText = if ($s.variants.Count -gt 0) { ($s.variants | Select-Object -First 3 | ForEach-Object { HtmlEncode $_ }) -join '<br>' } else { '-' }
  $themesText = if ($s.topThemes.Count -gt 0) { ($s.topThemes | ForEach-Object { HtmlEncode $_ }) -join '<br>' } else { '-' }
  $cards += "<tr><td><strong>$(HtmlEncode $s.asin)</strong></td><td>$($s.reviews)</td><td>$($s.avgRating)</td><td>$($s.high)</td><td>$($s.low)</td><td>$($s.imageReviews)</td><td>$themesText</td><td class='small'>$variantText</td></tr>"
}

$themeRows = @()
$themeImplications = @{
  '設置作業負荷' = '2人作業・杭打ち・地面条件に依存。仮止めクリップ、打ち込み補助具、施工ステップの標準化が価格差の根拠になる。'
  '強度・固定安定' = '小型犬用途では満足だが、大型犬接触では凹み不安が出る。補強ポール、下部アンカー、テンション保持構造で上位SKU化できる。'
  '寸法・検品信頼' = '巻数不足・長さ認識違いは低評価に直結。巻末タグ、実測検品カード、長さ保証表記で返品リスクを下げる。'
  '価格納得感' = 'ホームセンター比較で割高感が出る。付属品・施工保証・検品証明をセット価値として見せる必要がある。'
  '素材・加工性' = '針金の細さや切断しやすさは施工性の利点にも不安にもなる。切断しやすいが保持力を担保する線径・メッシュ仕様を明記する。'
  'その他' = '満足レビューは用途が広く、表現が抽象化しやすい。用途別の成功例に翻訳してLPへ配置する。'
}
foreach ($t in $themeSummary) {
  $themeRows += "<tr><td><strong>$(HtmlEncode $t.theme)</strong></td><td>$($t.count)</td><td>$($t.share)%</td><td>$(HtmlEncode $themeImplications[$t.theme])</td></tr>"
}

$sampleRows = @()
foreach ($s in $asinStats) {
  $pos = if ($s.samplePositive.Count -gt 0) { "★$($s.samplePositive[0].rating) 「$(HtmlEncode $s.samplePositive[0].title)」<br><span class='quote'>$(HtmlEncode (($s.samplePositive[0].body -replace '\s+', ' ').Trim()))</span>" } else { '-' }
  $neg = if ($s.sampleNegative.Count -gt 0) { "★$($s.sampleNegative[0].rating) 「$(HtmlEncode $s.sampleNegative[0].title)」<br><span class='quote'>$(HtmlEncode (($s.sampleNegative[0].body -replace '\s+', ' ').Trim()))</span>" } else { '-' }
  $sampleRows += "<tr><td><strong>$(HtmlEncode $s.asin)</strong></td><td>$pos</td><td>$neg</td></tr>"
}

$topTheme = if ($themeSummary.Count -gt 0) { $themeSummary[0].theme } else { '-' }
$reportTitle = 'アニマルフェンス 競合分析レポート'
$html = @"
<!doctype html>
<html lang="ja">
<head>
<meta charset="utf-8">
<title>$reportTitle</title>
<style>
@page { size: A4 portrait; margin: 14mm; }
body { font-family: "Segoe UI", "Yu Gothic UI", sans-serif; color: #1f2937; background: #f3f6fb; margin: 0; }
.report { max-width: 1060px; margin: 0 auto; padding: 28px; }
.cover { background: linear-gradient(135deg, #0f172a, #1e3a5f); color: white; border-radius: 18px; padding: 36px 40px; margin-bottom: 22px; }
.cover .label { color: #93c5fd; font-weight: 700; letter-spacing: .08em; }
h1 { font-size: 34px; margin: 12px 0 8px; }
h2 { color: #1d4ed8; border-left: 6px solid #2563eb; padding-left: 10px; margin-top: 30px; font-size: 22px; }
h3 { margin: 18px 0 8px; color: #111827; }
.meta { color: #dbeafe; }
.grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin: 18px 0; }
.card { background: white; border: 1px solid #dbe3f0; border-radius: 14px; padding: 16px; box-shadow: 0 2px 8px rgba(15,23,42,.05); }
.big { font-size: 28px; font-weight: 800; color: #0f172a; }
.muted { color: #64748b; font-size: 13px; }
table { width: 100%; border-collapse: collapse; background: white; margin: 12px 0 18px; font-size: 13px; }
th { background: #edf3ff; color: #1e3a8a; text-align: left; }
th, td { border: 1px solid #d6deea; padding: 9px 10px; vertical-align: top; }
.small { font-size: 12px; color: #475569; }
.quote { color: #475569; font-size: 12px; }
.callout { background: #eff6ff; border: 1px solid #bfdbfe; border-radius: 14px; padding: 16px 18px; margin: 14px 0; }
.badge { display: inline-block; background: #dbeafe; color: #1d4ed8; border-radius: 999px; padding: 4px 10px; font-weight: 700; font-size: 12px; margin-right: 6px; }
.footer { color: #64748b; font-size: 12px; text-align: right; margin-top: 24px; }
@media print { body { background: white; } .report { padding: 0; } .card, table { break-inside: avoid; } h2 { break-after: avoid; } }
</style>
</head>
<body>
<div class="report">
  <section class="cover">
    <div class="label">COMPETITIVE REVIEW ANALYSIS</div>
    <h1>$reportTitle</h1>
    <p class="meta">データソース: $(HtmlEncode $xlsx.Name) / 生成日: $(Get-Date -Format 'yyyy-MM-dd')</p>
  </section>

  <section>
    <h2>1. エグゼクティブサマリー</h2>
    <div class="grid">
      <div class="card"><div class="muted">レビュー総数</div><div class="big">$total</div></div>
      <div class="card"><div class="muted">競合ASIN数</div><div class="big">$($asinStats.Count)</div></div>
      <div class="card"><div class="muted">平均星評価</div><div class="big">$avg</div></div>
      <div class="card"><div class="muted">最大テーマ</div><div class="big" style="font-size:20px">$(HtmlEncode $topTheme)</div></div>
    </div>
    <div class="callout">
      <span class="badge">結論</span>アニマルフェンス市場は「簡単にドッグラン・脱走防止柵を作れる」点で高評価が取れる一方、低評価は価格比較、巻数・長さの信頼、地面条件を含む設置負荷に集中しています。差別化はデザイン訴求より、施工補助・固定安定・検品保証をセットにした機能価値で作るべきです。
    </div>
  </section>

  <section>
    <h2>2. ASIN別 競合スコアカード</h2>
    <table>
      <thead><tr><th>ASIN</th><th>件数</th><th>平均</th><th>4-5★</th><th>1-2★</th><th>画像付</th><th>主要テーマ</th><th>確認できた型番</th></tr></thead>
      <tbody>$($cards -join "`n")</tbody>
    </table>
  </section>

  <section>
    <h2>3. 不満テーマと仕様課題</h2>
    <table>
      <thead><tr><th>テーマ</th><th>件数</th><th>構成比</th><th>商品設計への示唆</th></tr></thead>
      <tbody>$($themeRows -join "`n")</tbody>
    </table>
  </section>

  <section>
    <h2>4. 購入者が評価している価値</h2>
    <div class="callout">
      高評価レビューでは「小型犬向けの庭柵・簡易ドッグラン」「組み立て後のしっかり感」「コスパ」「長さ・高さが用途に合う」ことが購買理由になっています。LPでは、完成イメージだけでなく、犬種・地面・設置人数ごとの成功条件を先に示すと失敗レビューを減らせます。
    </div>
    <table>
      <thead><tr><th>評価軸</th><th>レビュー上の根拠</th><th>LPでの表現</th></tr></thead>
      <tbody>
        <tr><td>簡易ドッグラン化</td><td>「ドッグラン用」「脱走防止」「庭の内側に柵」など用途が明確。</td><td>小型犬・庭・裏庭・家庭菜園保護など用途別ビジュアルを用意。</td></tr>
        <tr><td>施工しやすさ</td><td>「素人でも簡単」「2人なら簡単」「インシロックで固定」など。</td><td>標準施工時間、必要工具、2人作業/1人補助具の違いを明記。</td></tr>
        <tr><td>固定後の安心感</td><td>「頑丈」「しっかり固定」「金網なので安心」が高評価。</td><td>支柱間隔、線径、固定点数、耐押し試験の図解で証明。</td></tr>
      </tbody>
    </table>
  </section>

  <section>
    <h2>5. レビュー原文サンプル</h2>
    <table>
      <thead><tr><th>ASIN</th><th>高評価の声</th><th>低評価・懸念の声</th></tr></thead>
      <tbody>$($sampleRows -join "`n")</tbody>
    </table>
  </section>

  <section>
    <h2>6. 差別化コンセプト案: SecureLine Yard Fence</h2>
    <table>
      <thead><tr><th>差別化領域</th><th>競合レビュー上の穴</th><th>提案仕様</th><th>検証・訴求方法</th></tr></thead>
      <tbody>
        <tr><td>施工補助</td><td>1人作業が辛い、石が多い場所が大変。</td><td>仮止めクリップ、打ち込みガイド、地面別スターター手順書を同梱。</td><td>「2人作業推奨」だけでなく、標準施工時間と必要工具を表で提示。</td></tr>
        <tr><td>固定安定</td><td>大型犬接触時の凹み・強度不安。</td><td>補強支柱、下部アンカー、支柱間隔ガイド、テンション保持バンド。</td><td>小型犬/中型犬/大型犬の推奨SKUと押し荷重テストを掲載。</td></tr>
        <tr><td>寸法信頼</td><td>20m注文に対して10mしかない等の巻数不満。</td><td>巻末色タグ、実測検品カード、長さ保証ラベル。</td><td>検品写真、巻数確認方法、交換保証の条件をLP上部に配置。</td></tr>
        <tr><td>価格納得</td><td>ホームセンター半額比較。</td><td>ネット・支柱・固定具・施工補助具のセット価値を明確化。</td><td>単品価格比較ではなく「施工完了までに必要な部材」比較表にする。</td></tr>
        <tr><td>加工性</td><td>細い針金は切りやすいが強度不安にも見える。</td><td>切断可能な線径と、角処理キャップ/結束部材をセット化。</td><td>ニッパー対応、切断端の安全処理、サビ対策を画像で説明。</td></tr>
      </tbody>
    </table>
  </section>

  <section>
    <h2>7. 商品ページ改善提案</h2>
    <table>
      <thead><tr><th>配置</th><th>入れるべき内容</th><th>狙い</th></tr></thead>
      <tbody>
        <tr><td>ファーストビュー直下</td><td>「小型犬向け」「大型犬は補強SKU推奨」「地面条件別の施工可否」</td><td>用途ミスマッチによる低評価を予防。</td></tr>
        <tr><td>比較表</td><td>競合の一般セットに対して、検品カード・仮止め・補強支柱の有無を比較。</td><td>価格差の理由を機能で説明。</td></tr>
        <tr><td>施工パート</td><td>支柱間隔、打ち込み深さ、石が多い庭での注意、2人作業手順。</td><td>「届いた後に困る」を減らす。</td></tr>
        <tr><td>保証パート</td><td>長さ不足時の対応、検品ラベル、巻数確認方法。</td><td>低評価化しやすい検品不満を先回り。</td></tr>
      </tbody>
    </table>
  </section>

  <section>
    <h2>8. 優先アクション</h2>
    <div class="callout">
      まずは「長さ検品」「施工補助」「固定安定」の3点を商品仕様とLPで同時に打ち出すのが最も効率的です。レビュー母数が少ないため過度な細分化より、失敗理由を潰すセット設計を前面に出す方が競合比較で強くなります。
    </div>
  </section>

  <div class="footer">Source: $(HtmlEncode $xlsx.Name) / Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm')</div>
</div>
</body>
</html>
"@
$html | Set-Content -Path 'animal_fence_competitive_analysis_report.html' -Encoding UTF8
'Generated animal_fence_review_stats.json and animal_fence_competitive_analysis_report.html'
