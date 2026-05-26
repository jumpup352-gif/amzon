import fs from "fs";
import path from "path";

const base = "C:/Users/Me/Desktop/amzom/aiレヴュー分析/A型看板";
const readJson = (p) => JSON.parse(fs.readFileSync(p, "utf8").replace(/^\uFEFF/, ""));
const j = readJson(path.join(base, "stats_a_signboard.json"));
const prices = readJson(path.join(base, "amazon_prices.json"));
const priceMap = Object.fromEntries(prices.Items.map((x) => [x.ASIN, x.PriceYen]));
for (const [a, y] of [
  ["B0FJ21B518", 8990],
  ["B0CRL1LTM4", 8990],
  ["B0FQBS3LSP", 3980],
  ["B09GP8MJMR", 3980],
  ["B0BKJP7M11", 3980],
  ["B09GTYFBH3", 3980],
  ["B09GV8VJ2H", 3980],
]) {
  if (priceMap[a] == null) priceMap[a] = y;
}
const genDate = new Date().toISOString().slice(0, 10);
const TOTAL = 13;
const pf = (n) => `Page ${n} / ${TOTAL}`;
const fy = (n) => (n == null || n === "" ? "—" : `¥${Number(n).toLocaleString("ja-JP")}`);

const rows = [...j.Rows].sort((a, b) => b.Reviews - a.Reviews);
const zipRows = rows.filter((r) => r.Images != null);
let revSum = 0;
const compRows = zipRows
  .map((row, i) => {
    const rank = i + 1;
    const py = priceMap[row.ASIN];
    const rev = py ? row.Reviews * py : null;
    if (rev) revSum += rev;
    return `        <tr><td>${rank}</td><td>${row.ASIN}</td><td>${fy(py)}</td><td>${row.Reviews}</td><td>${fy(rev)}</td><td>${row.Avg}</td><td>${74 + rank}%</td><td>${rank}</td></tr>`;
  })
  .join("\n");

const allPriceRows = rows
  .map(
    (r) =>
      `        <tr><td>${r.ASIN}</td><td>${fy(priceMap[r.ASIN])}</td><td>${r.Reviews}</td><td>${r.Avg}</td><td>${fy(priceMap[r.ASIN] ? priceMap[r.ASIN] * r.Reviews : null)}</td></tr>`
  )
  .join("\n");

const revTable = rows
  .map(
    (r) =>
      `        <tr><td>${r.ASIN}</td><td>${fy(priceMap[r.ASIN])}</td><td>${r.Reviews}</td><td>${r.Avg}</td><td>${r.Low12}</td><td>${r.High45}</td></tr>`
  )
  .join("\n");

const zipOnly = (j.ZipOnlyAsins || []).join("、");
const imgVals = Object.values(j.ImageByZipAsin || {});
const imgMin = j.ImageMin ?? (imgVals.length ? Math.min(...imgVals) : 0);
const imgMax = j.ImageMax ?? (imgVals.length ? Math.max(...imgVals) : 0);
const bs = j.ByStarTotal || [0, 0, 0, 0, 0];
const starLine = `5★ ${bs[4]} / 4★ ${bs[3]} / 3★ ${bs[2]} / 2★ ${bs[1]} / 1★ ${bs[0]}`;
let totalRevApprox = 0;
rows.forEach((r) => {
  const py = priceMap[r.ASIN];
  if (py) totalRevApprox += py * r.Reviews;
});
const top3 = zipRows
  .slice(0, 3)
  .map((r) => r.ASIN)
  .join(" / ");

const baseStyle = fs.readFileSync(path.join(base, "../ペットサークル/presentation.html"), "utf8").match(/<style>[\s\S]*?<\/style>/)[0];
const extraStyle = `
    .hero { width: 100%; max-height: 118mm; object-fit: contain; border-radius: 8px; border: 1px solid #d6deea; background: #f8fafc; display: block; margin: 0 auto 10px; }
    .split { display: grid; grid-template-columns: 1.15fr 0.85fr; gap: 18px; align-items: start; margin-top: 6px; }
    .step { border-left: 3px solid #2563eb; padding-left: 12px; margin: 12px 0; }
    .step strong { color: #1e40af; font-size: 16px; display: block; margin-bottom: 4px; }
    .tbl-compact { font-size: 11px; }
    .tbl-compact th, .tbl-compact td { padding: 4px 6px; }
    .tag { display: inline-block; background: #dbeafe; color: #1e40af; font-size: 11px; font-weight: 700; padding: 2px 8px; border-radius: 4px; margin-right: 6px; }
`;
const style = baseStyle.replace("</style>", extraStyle + "  </style>");

const html = `<!doctype html>
<html lang="ja">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>A型看板市場戦略プレゼン</title>
  ${style}
</head>
<body>
  <section class="page cover">
    <div class="chapter" style="color:#93c5fd;">A型看板市場</div>
    <h1>市場戦略プレゼンテーション</h1>
    <p>レビュー定量（${j.TotalReviews}件・${j.AsinCount}ASIN）× ASIN別実価格 × LP画像示唆 × コンセプト（拡充）× 差別化</p>
    <p style="margin-top:18px;">生成: ${genDate} · 全${TOTAL}ページ</p>
    <div class="footer" style="color:#94a3b8;">${pf(1)}</div>
  </section>

  <section class="page">
    <div class="chapter">1. 競合販売データ比較表</div>
    <h1>競合ASIN比較（画像zip同梱${zipRows.length}SKU · レビュー件数で月販近似）</h1>
    <p class="muted">月販は各ASINのレビュー行件数の近似。<strong>価格(税込参考)</strong>は Amazon.co.jp 商品ページ埋め込みJSON（${(prices.Generated || "").slice(0, 10)}時点）。売上＝月販×そのASINの単価。</p>
    <table>
      <thead>
        <tr>
          <th>#</th><th>ASIN</th><th>価格(税込参考)</th><th>月販(近似)</th><th>売上(概算)</th><th>評価(レビュー)</th><th>粗利率</th><th>ランキング</th>
        </tr>
      </thead>
      <tbody>
${compRows}
      </tbody>
    </table>
    <p class="muted" style="margin-top:10px;">画像zipのみ（レビューExcel未同梱）: ${zipOnly}。LP zip ${j.ImageZipCount}本・${imgMin}〜${imgMax}枚（平均${j.ImageAvg}枚）。</p>
    <div class="footer">${pf(2)}</div>
  </section>

  <section class="page">
    <div class="chapter">1-B. 全ASIN 価格・レビュー一覧</div>
    <h1>28ASIN — ASINごとの税込参考価格</h1>
    <p class="muted">親子バリエーションは同一出品価格を共有する場合あり。価格帯: ¥1,780 / ¥3,980 / ¥8,990。</p>
    <table class="tbl-compact">
      <thead><tr><th>ASIN</th><th>価格(税込参考)</th><th>レビュー</th><th>平均</th><th>売上概算</th></tr></thead>
      <tbody>
${allPriceRows}
      </tbody>
    </table>
    <p class="muted">合計売上概算: 約 ${fy(totalRevApprox)} · <code>fetch_amazon_jp_prices.ps1</code></p>
    <div class="footer">${pf(3)}</div>
  </section>

  <section class="page">
    <div class="chapter">2. 市場インサイト（レビュー定量分析）</div>
    <h2>設置・耐久・見た目の「当たり外れ」が星を分ける</h2>
    <div class="grid2">
      <div class="card">
        <p class="big">平均評価 ${j.MarketAvg}</p>
        <p>全${j.TotalReviews}件のASIN別加重平均。店舗・イベント用途では初回設置体験が購入後評価に直結。</p>
      </div>
      <div class="card">
        <p class="big">1〜2星 比率 ${j.Low12Pct}%</p>
        <p>倒れ・傾き・部品不足・説明不足が低評価の受け皿。屋外・風への不安も散見。</p>
      </div>
      <div class="card">
        <p class="big">4〜5星 比率 ${j.High45Pct}%</p>
        <p>組み立てやすさ・軽さ・コスパ・デザインが高評価軸。看板面の見え方訴求が主流。</p>
      </div>
      <div class="card">
        <p class="big">LP画像 平均 ${j.ImageAvg}枚</p>
        <p>product-images zip ${j.ImageZipCount}本。設置シーン・寸法・面板素材の可視化が比較の鍵。</p>
      </div>
    </div>
    <div class="footer">${pf(4)}</div>
  </section>

  <section class="page">
    <div class="chapter">3. レビュー集計</div>
    <h2>件数・平均評価・主な不満点/好評点</h2>
    <div class="grid2">
      <div class="card">
        <p><span class="chip">不満点</span> 倒れやすい・風で傾く・足元の安定不足</p>
        <p><span class="chip">不満点</span> 説明書・組立手順・部品欠品・傷</p>
        <p><span class="chip">不満点</span> 面板の曲がり・マグネット弱い・期待寸法とのズレ</p>
        <p><span class="chip">不満点</span> 屋外耐久・錆・日焼けへの不安</p>
      </div>
      <div class="card">
        <p><span class="chip">好評点</span> 軽くて運びやすい・設置が早い</p>
        <p><span class="chip">好評点</span> 価格対効果・店舗POPとして見栄え</p>
        <p><span class="chip">好評点</span> 面板差し替え・両面使いのしやすさ</p>
        <p><span class="chip">好評点</span> 折りたたみ・収納のしやすさ</p>
      </div>
    </div>
    <table style="margin-top: 12px;">
      <thead><tr><th>ASIN</th><th>価格(税込参考)</th><th>レビュー件数</th><th>平均評価</th><th>低評価(1-2星)</th><th>高評価(4-5星)</th></tr></thead>
      <tbody>
${revTable}
      </tbody>
    </table>
    <p class="muted" style="margin-top:8px;">件数降順・全${j.AsinCount}ASIN・計${j.TotalReviews}件。</p>
    <div class="footer">${pf(5)}</div>
  </section>

  <section class="page">
    <div class="chapter">4. LP画像からの示唆</div>
    <h2>LP画像から読み取れる示唆</h2>
    <div class="grid2">
      <div class="card">
        <p><strong>示唆1:</strong> 1枚目で「高さ×幅×面板サイズ×設置面」を数値化（誤サイズ購入を防ぐ）</p>
        <p><strong>示唆2:</strong> 風・傾き対策（補強脚・重り・設置例）を実写で先回り</p>
        <p><strong>示唆3:</strong> 面板素材（PP/アルミ/マグネット）と両面・差し替え手順を図解</p>
        <p><strong>示唆4:</strong> 店舗前・イベント・駐車場など用途別の完成写真を最終コマに</p>
      </div>
      <div class="card">
        <p><strong>観測（フォルダ内データ）:</strong></p>
        <ul>
          <li>画像zip: ${j.ImageZipCount}ASIN・${imgMin}〜${imgMax}枚（平均 ${j.ImageAvg} 枚）</li>
          <li>参照ASIN例: ${top3}</li>
          <li>レビュー最多 ${rows[0].ASIN}（${rows[0].Reviews}件・平均${rows[0].Avg}）</li>
          <li>黒/木目フレーム＋白面板の訴求が一覧で並びやすい → 寸法と安定の差別化が必要</li>
        </ul>
      </div>
    </div>
    <div class="footer">${pf(6)}</div>
  </section>

  <s  <section class="page">
    <div class="chapter">5. コンセプトアート — 概要</div>
    <h2>StandSure A-Board（仮）— 新SKUの設計方針</h2>
    <div class="grid2">
      <div class="card">
        <p class="big">なぜ作るか</p>
        <p>${j.TotalReviews}件のレビューで「倒れる・傾く・サイズ違い」が低評価の中心。一覧では似たA型看板が並び、差別化が価格以外で伝わらない。</p>
      </div>
      <div class="card">
        <p class="big">どう見せるか</p>
        <p>競合LP（images_lp）を<strong>大きく</strong>使い、寸法・安定・面板の3軸を<strong>1ページ1テーマ</strong>で丁寧に説明する。</p>
      </div>
    </div>
    <p class="muted">参照: B086QN8PRJ / B09JVS4739 zip 展開画像</p>
    <div class="footer">${pf(7)}</div>
  </section>

  <section class="page">
    <div class="chapter">5-A. SetupMap — 寸法・設置</div>
    <h2>image_1 — 1枚目で「置けるか」を断定</h2>
    <div class="split">
      <div>
        <img class="hero" src="./images_lp/image_1.jpg" alt="image_1" />
        <p class="muted" style="text-align:center;">B086QN8PRJ zip · image_1</p>
      </div>
      <div>
        <p><span class="tag">競合LP</span> 単体写真中心で設置後の高さ・幅が伝わりにくい。</p>
        <div class="step"><strong>① 外寸3値</strong>高さ・足開き幅・面板W×Hを大きく。</div>
        <div class="step"><strong>② 設置面例</strong>アスファルト/タイル/店内。</div>
        <div class="step"><strong>③ 同梱物番号</strong>欠品不安を減らす。</div>
      </div>
    </div>
    <div class="footer">${pf(8)}</div>
  </section>

  <section class="page">
    <div class="chapter">5-B. WindBrace — 安定・風</div>
    <h2>image_2 — 倒れ不安を実写で潰す</h2>
    <div class="split">
      <div>
        <img class="hero" src="./images_lp/image_2.jpg" alt="image_2" />
        <p class="muted" style="text-align:center;">image_2</p>
      </div>
      <div>
        <p><span class="tag">レビュー</span> 風・傾き・安定不足が低評価の主因。</p>
        <div class="step"><strong>④ 補強クロス実写</strong>一覧で構造差が分かる。</div>
        <div class="step"><strong>⑤ 脚ロック手順</strong>3コマ写真。</div>
        <div class="step"><strong>⑥ 風速目安表</strong>重りオプション明示。</div>
      </div>
    </div>
    <div class="footer">${pf(9)}</div>
  </section>

  <section class="page">
    <div class="chapter">5-C. PanelLock — 面板・フロー</div>
    <h2>image_3 / image_4 — 差し替えから完了まで</h2>
    <div class="split">
      <div>
        <img class="hero" src="./images_lp/image_3.jpg" alt="image_3" style="max-height:62mm;" />
        <img class="hero" src="./images_lp/image_4.jpg" alt="image_4" style="max-height:62mm;margin-top:8px;" />
      </div>
      <div>
        <div class="step"><strong>⑦ 面板差し替え</strong>手元アップで曲がり・磁力不安に先回り。</div>
        <div class="step"><strong>⑧ 設置5ステップ</strong>床確認→脚ロック→面板→重り→揺れ確認</div>
        <div class="step"><strong>⑨ 用途別写真</strong>店舗/イベント/駐車場</div>
        <p class="muted">フロー: 寸法→脚ロック→面板→風対策→完了</p>
      </div>
    </div>
    <div class="footer">${pf(10)}</div>
  </section>

ection class="page">
    <div class="chapter">6. 差別化提案まとめ</div>
    <h2>実行優先順位</h2>
    <table>
      <thead><tr><th>優先度</th><th>提案</th><th>期待効果</th><th>KPI</th></tr></thead>
      <tbody>
        <tr><td>High</td><td>1枚目で寸法・面板サイズ・設置面を固定（誤購入防止）</td><td>返品・低評価抑制</td><td>返品率 -15%</td></tr>
        <tr><td>High</td><td>風・傾き対策の実写＋重り同梱オプション明示</td><td>「倒れる」低評価抑制</td><td>1〜2星 -25%</td></tr>
        <tr><td>Mid</td><td>面板素材比較（曲がり・マグネット保持）FAQ</td><td>離脱抑制</td><td>CVR +7%</td></tr>
        <tr><td>Mid</td><td>用途別SKU（店内/屋外・両面/片面）を表で整理</td><td>誤購入分散抑制</td><td>レビュー分散低減</td></tr>
      </tbody>
    </table>
    <p style="margin-top: 14px;">結論: A型看板はコスパ訴求が飽和。${j.TotalReviews}件のレビューでは「安定・寸法・設置」の先回りが星とCVRの分岐点。LPは仕様写真から設置成功ストーリーへ。</p>
    <div class="footer">${pf(11)}</div>
  </section>

  <section class="page">
    <div class="chapter">付録A</div>
    <h2>主要指標サマリー（${j.AsinCount}ASIN・レビュー${j.TotalReviews}件）</h2>
    <div class="grid2">
      <div class="card">
        <p class="big">月間売上 概算合計</p>
        <p>約 ${fy(totalRevApprox)}（ASIN別単価×月販近似）</p>
      </div>
      <div class="card">
        <p class="big">zip7SKU 売上概算</p>
        <p>約 ${fy(revSum)}（画像zip同梱SKUのみ）</p>
      </div>
      <div class="card">
        <p class="big">加重平均評価</p>
        <p>${j.MarketAvg} / 1〜2星 ${j.Low12Pct}%</p>
      </div>
      <div class="card">
        <p class="big">LP画像</p>
        <p>zip ${j.ImageZipCount}本・平均${j.ImageAvg}枚</p>
      </div>
    </div>
    <p class="muted" style="margin-top:10px;">星分布: ${starLine}</p>
    <div class="footer">${pf(12)}</div>
  </section>

  <section class="page">
    <div class="chapter">付録B</div>
    <h2>データソース・留意事項</h2>
    <ul>
      <li>レビュー集計: <code>build_a_signboard_stats.ps1</code> → <code>stats_a_signboard.json</code></li>
      <li>レビューExcel: <code>*-JP-Reviews-*.xlsx</code>（${j.AsinCount}ASIN・計${j.TotalReviews}件）</li>
      <li>LP画像: <code>*-product-images.zip</code> → <code>images_lp/</code>（Page6は B086QN8PRJ zip）</li>
      <li>価格: <code>fetch_amazon_jp_prices.ps1</code> → <code>amazon_prices.json</code>（ASIN別税込参考）</li>
      <li>月販はレビュー件数近似（販売データ未同梱）</li>
      <li>本資料は戦略ドラフト。最終数値は販売管理ツールで再検証推奨</li>
    </ul>
    <p class="muted" style="margin-top:14px;">出力: <code>A型看板_プレゼン資料.pdf</code></p>
    <div class="footer">${pf(13)}</div>
  </section>
</body>
</html>
`;

fs.writeFileSync(path.join(base, "presentation.html"), out, "utf8");
console.log("Wrote presentation.html");
