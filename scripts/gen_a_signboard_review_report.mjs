import fs from "fs";
import path from "path";
import { execFileSync } from "child_process";
import { pathToFileURL } from "url";

const base = "C:/Users/Me/Desktop/amzom/aiレヴュー分析/A型看板";
const readJson = (p) => JSON.parse(fs.readFileSync(p, "utf8").replace(/^\uFEFF/, ""));
const stats = readJson(path.join(base, "stats_a_signboard.json"));
const insights = readJson(path.join(base, "review_insights_a_signboard.json"));
const prices = fs.existsSync(path.join(base, "amazon_prices.json"))
  ? readJson(path.join(base, "amazon_prices.json"))
  : { Items: [] };
const priceMap = Object.fromEntries((prices.Items || []).map((x) => [x.ASIN, x.PriceYen]));

const genDate = new Date().toISOString().slice(0, 10);
const TOTAL = 15;
const pf = (n) => `Page ${n} / ${TOTAL}`;
const esc = (s) =>
  String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
const fy = (n) => (n == null ? "—" : `¥${Number(n).toLocaleString("ja-JP")}`);

const pc = insights.ProductConcept || {};
const pillars = insights.differentiationPillars || [];
const gaps = insights.competitiveGaps || [];
const rows = [...stats.Rows].sort((a, b) => b.Reviews - a.Reviews);
const bs = stats.ByStarTotal || [0, 0, 0, 0, 0];
const maxStar = Math.max(...bs, 1);

const starBars = bs
  .map((c, i) => {
    const star = i + 1;
    const pct = Math.round((c / stats.TotalReviews) * 100);
    const w = Math.round((c / maxStar) * 100);
    return `<tr><td>${star}★</td><td>${c}件</td><td>${pct}%</td><td><div class="bar" style="width:${w}%"></div></td></tr>`;
  })
  .join("\n");

const kwRows = (list) =>
  (list || [])
    .slice(0, 10)
    .map((k) => `<tr><td>${esc(k.word)}</td><td>${k.count}件</td><td>${Math.round((k.count / stats.TotalReviews) * 100)}%</td></tr>`)
    .join("\n");

const asinRows = rows
  .slice(0, 12)
  .map(
    (r) =>
      `<tr><td>${r.ASIN}</td><td>${r.Reviews}</td><td>${r.Avg}</td><td>${r.Low12}</td><td>${fy(priceMap[r.ASIN])}</td></tr>`
  )
  .join("\n");

const riskRows = (insights.RiskAsins || [])
  .map(
    (r) =>
      `<tr><td>${r.ASIN}</td><td>${r.Avg}</td><td>${r.Low12}/${r.Reviews}</td><td>${(r.lowTerms || []).map((t) => `${t.word}(${t.count})`).join("・") || "—"}</td></tr>`
  )
  .join("\n");

const skuRows = (pc.priceBands || [])
  .map((b) => `<tr><td>${esc(b.sku)}</td><td>${esc(b.yen)}</td><td>${esc(b.role)}</td></tr>`)
  .join("\n");

const gapRows = gaps
  .map(
    (g) =>
      `<tr><td>${esc(g.gap)}</td><td>${esc(g.market)}</td><td><strong>${esc(g.ours)}</strong></td><td>${esc(g.impact)}</td></tr>`
  )
  .join("\n");

const pillarTableRows = pillars
  .map(
    (p) =>
      `<tr>
        <td><span class="num-badge">${esc(p.id)}</span> <strong>${esc(p.name)}</strong><br/><span class="muted">${esc(p.tagline)}</span></td>
        <td>${esc(p.spec)}</td>
        <td>${esc(p.reviewEvidence)}</td>
        <td>${esc(p.vsCompetitor)}</td>
      </tr>`
  )
  .join("\n");

const improveLi = (insights.Improvements || []).map((x) => `<li>${esc(x)}</li>`).join("\n");
const riskLi = (pc.risks || []).map((x) => `<li>${esc(x)}</li>`).join("\n");

function pillarCard(p, compact = false) {
  const img = p.imageFile ? `./images_lp/${p.imageFile}` : "./images_lp/image_1.jpg";
  return `
    <article class="pillar-card${compact ? " compact" : ""}">
      <div class="pillar-img"><img src="${img}" alt="${esc(p.name)}" /></div>
      <div class="pillar-body">
        <h3><span class="num-badge">${esc(p.id)}</span> ${esc(p.name)}</h3>
        <p class="pillar-tag">${esc(p.tagline)}</p>
        <p><strong>具体仕様:</strong> ${esc(p.spec)}</p>
        <p><strong>レビュー根拠:</strong> ${esc(p.reviewEvidence)}</p>
        <p><strong>競合との差:</strong> ${esc(p.vsCompetitor)}</p>
        <p><strong>お客様メリット:</strong> ${esc(p.customerBenefit)}</p>
        <p class="lp-proof"><strong>LP証拠:</strong> ${esc(p.lpProof)}</p>
      </div>
    </article>`;
}

const pillars12 = pillars.slice(0, 3).map((p) => pillarCard(p)).join("\n");
const pillars345 = pillars.slice(3).map((p) => pillarCard(p)).join("\n");

const style = fs
  .readFileSync(path.join(base, "../ペットサークル/presentation.html"), "utf8")
  .match(/<style>[\s\S]*?<\/style>/)[0]
  .replace(
    "</style>",
    `
    .page { page-break-after: always; overflow: visible; }
    .hero { width: 100%; max-height: 85mm; object-fit: contain; object-position: center; border-radius: 8px; border: 1px solid #d6deea; background: #f8fafc; display: block; }
    .split { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; align-items: start; }
    .split-3 { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 10px; }
    .bar { height: 10px; background: linear-gradient(90deg, #2563eb, #93c5fd); border-radius: 4px; min-width: 4px; }
    .tbl-compact { font-size: 11px; }
    .tbl-compact th, .tbl-compact td { padding: 5px 7px; vertical-align: top; }
    .exec { font-size: 15px; line-height: 1.65; }
    .num-badge { display: inline-flex; width: 28px; height: 28px; border-radius: 50%; background: #f97316; color: #fff; font-weight: 800; font-size: 14px; align-items: center; justify-content: center; margin-right: 6px; }
    .concept-layout { display: grid; grid-template-columns: 1.2fr 0.8fr; gap: 16px; align-items: stretch; min-height: 155mm; }
    .concept-visual { background: #f1f5f9; border: 2px solid #1e3a8a; border-radius: 12px; padding: 12px; display: flex; flex-direction: column; gap: 10px; overflow: visible; }
    .concept-visual img { width: 100%; height: auto; max-height: 70mm; object-fit: contain; object-position: center; background: #fff; border-radius: 8px; border: 1px solid #cbd5e1; }
    .concept-visual .main-shot { max-height: 82mm; }
    .concept-callouts { display: flex; flex-direction: column; gap: 8px; }
    .callout-box { border: 1px solid #dbe3f0; border-left: 4px solid #f97316; background: #fff; padding: 8px 10px; border-radius: 8px; font-size: 11.5px; line-height: 1.45; }
    .callout-box h4 { margin: 0 0 4px; font-size: 13px; color: #1e40af; }
    .callout-box p { margin: 2px 0; }
    .pillar-card { display: grid; grid-template-columns: 42mm 1fr; gap: 12px; border: 1px solid #dbe3f0; border-radius: 10px; padding: 10px; margin-bottom: 10px; background: #fafcff; page-break-inside: avoid; }
    .pillar-card.compact { margin-bottom: 8px; }
    .pillar-img { background: #f1f5f9; border-radius: 8px; padding: 6px; display: flex; align-items: center; justify-content: center; min-height: 38mm; }
    .pillar-img img { max-width: 100%; max-height: 36mm; object-fit: contain; }
    .pillar-body h3 { margin: 0 0 4px; font-size: 15px; color: #0f172a; }
    .pillar-tag { color: #2563eb; font-weight: 600; margin: 0 0 6px; font-size: 12px; }
    .pillar-body p { margin: 4px 0; font-size: 11.5px; line-height: 1.5; }
    .lp-proof { background: #eff6ff; padding: 6px 8px; border-radius: 6px; }
    .compare-hero { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-top: 10px; }
    .compare-hero figcaption { font-size: 11px; color: #64748b; text-align: center; margin-top: 4px; }
    .vs-table td:first-child { font-weight: 600; width: 18%; }
    .feature-shot { text-align: center; }
    .feature-shot img { max-height: 58mm; margin: 0 auto; }
    .feature-shot p { font-size: 12px; margin-top: 6px; }
  </style>`
  );

const html = `<!doctype html>
<html lang="ja">
<head>
  <meta charset="UTF-8" />
  <title>A型看板 — レビュー分析 &amp; 新商品提案 v2</title>
  ${style}
</head>
<body>
  <section class="page cover">
    <div class="chapter" style="color:#93c5fd;">review-analyzer × product-proposer × concept-art-creator × pdf-reporter</div>
    <h1>レビュー分析 &amp; 新商品提案レポート</h1>
    <p>A型看板 · ${stats.TotalReviews}件 / ${stats.AsinCount}ASIN · ${genDate}</p>
    <p style="margin-top:12px;">新商品 <strong>${esc(pc.name)}</strong> — 差別化5本柱＋コンセプトアート（見切れなしレイアウト）</p>
    <div class="footer" style="color:#94a3b8;">${pf(1)}</div>
  </section>

  <section class="page">
    <div class="chapter">エグゼクティブサマリー</div>
    <h2>総評</h2>
    <p class="exec">${esc(insights.Summary)}</p>
    <div class="grid2" style="margin-top:12px;">
      <div class="card"><p class="big">市場 ${stats.MarketAvg}点</p><p>4〜5★ ${stats.High45Pct}% · 1〜2★ ${stats.Low12Pct}%</p><p class="muted">${esc(insights.StarDistribution)}</p></div>
      <div class="card"><p class="big">${esc(pc.name)}</p><p>${esc(pc.tagline)}</p><p class="muted">ターゲット: ${esc(pc.target)}</p></div>
    </div>
    <table style="margin-top:12px;"><thead><tr><th>観点</th><th>レビューが示すこと</th><th>提案の芯</th></tr></thead><tbody>
      <tr><td>購買理由</td><td>簡単・軽い・ポスター差し替え・イベント/店舗向け</td><td>運用の速さは維持しつつ「倒れない・寸法が合う」で上位化</td></tr>
      <tr><td>失敗原因</td><td>風・倒れ・サイズ不一致・梱包/面板不良</td><td>SetupMap＋WindBrace＋FrameGuardで構造と情報で先回り</td></tr>
      <tr><td>市場構造</td><td>¥3,980帯にASIN密集・サムネ同一化</td><td>SearchOrangeでCTR → 詳細で証明</td></tr>
    </tbody></table>
    <div class="footer">${pf(2)}</div>
  </section>

  <section class="page">
    <div class="chapter">詳細分析 — 星評価</div>
    <h2>stats_a_signboard.json 集計</h2>
    <table><thead><tr><th>星</th><th>件数</th><th>構成比</th><th>分布</th></tr></thead><tbody>${starBars}</tbody></table>
    <p class="muted">Excel ${insights.TotalParsed}行解析 · 集計 ${stats.TotalReviews}件 · LP zip平均${stats.ImageAvg}枚</p>
    <div class="footer">${pf(3)}</div>
  </section>

  <section class="page">
    <div class="chapter">詳細分析 — キーワード</div>
    <div class="split">
      <div>
        <p><span class="chip">高評価（4〜5★）領域語</span></p>
        <table class="tbl-compact"><thead><tr><th>語</th><th>件数</th><th>構成比</th></tr></thead><tbody>${kwRows(insights.HighKeywords)}</tbody></table>
      </div>
      <div>
        <p><span class="chip" style="background:#fee2e2;color:#b91c1c;">低評価（1〜2★）領域語</span></p>
        <table class="tbl-compact"><thead><tr><th>語</th><th>件数</th><th>構成比</th></tr></thead><tbody>${kwRows(insights.LowKeywords)}</tbody></table>
      </div>
    </div>
    <h2 style="margin-top:14px;">review-analyzer 結論</h2>
    <ul>
      <li><strong>「風」は満足と不安の両方</strong> — 高評価でも最多クラスの言及。LPで「倒れない証拠」がないと星が割れる。</li>
      <li><strong>サイズは買う前の判断材料不足</strong> — 低評価に「大きい」「サイズ」が残る＝1枚目の寸法断定が必須。</li>
      <li><strong>品質クレームは再現性あり</strong> — B086QN8PRJ等で部品・不良・梱包が重なる＝検品の見える化が差になる。</li>
    </ul>
    <div class="footer">${pf(4)}</div>
  </section>

  <section class="page">
    <div class="chapter">詳細分析 — ASINリスク</div>
    <table class="tbl-compact"><thead><tr><th>ASIN</th><th>平均</th><th>低評価</th><th>低評価キーワード</th></tr></thead><tbody>${riskRows}</tbody></table>
    <h2 style="margin-top:10px;">上位ASIN（価格参考）</h2>
    <table class="tbl-compact"><thead><tr><th>ASIN</th><th>件数</th><th>平均</th><th>1-2★</th><th>価格</th></tr></thead><tbody>${asinRows}</tbody></table>
    <div class="footer">${pf(5)}</div>
  </section>

  <section class="page">
    <div class="chapter">競合ギャップ分析</div>
    <h2>市場の「全部同じに見える」ポイント vs 攻略</h2>
    <table class="vs-table tbl-compact"><thead><tr><th>ギャップ</th><th>競合の現状</th><th>StandSureの打ち手</th><th>期待インパクト</th></tr></thead><tbody>${gapRows}</tbody></table>
    <h2 style="margin-top:12px;">既存改善（維持＋先回り）</h2>
    <ul>${improveLi}</ul>
    <div class="footer">${pf(6)}</div>
  </section>

  <section class="page">
    <div class="chapter">新商品提案（product-proposer）</div>
    <h2>${esc(pc.name)}</h2>
    <p class="exec">${esc(pc.tagline)}</p>
    <div class="compare-hero">
      <figure><img class="hero" src="./images_lp/image_5.jpg" alt="競合型" /><figcaption>競合LP典型：折りたたみ・銀フレーム（寸法弱い）</figcaption></figure>
      <figure><img class="hero" src="./images_lp/image_1.jpg" alt="提案型" /><figcaption>StandSure提案：オレンジ帯＋寸法バッジ＋構造訴求</figcaption></figure>
    </div>
    <table class="tbl-compact" style="margin-top:10px;"><thead><tr><th>比較軸</th><th>市場標準（¥3,980帯）</th><th>${esc(pc.name)}</th></tr></thead><tbody>
      <tr><td>1枚目LP</td><td>折りたたみ写真</td><td><strong>SetupMap</strong> 外寸3値＋設置面</td></tr>
      <tr><td>安定性</td><td>「軽量」のみ</td><td><strong>WindBrace</strong> 実験＋風速表＋Pro重り</td></tr>
      <tr><td>面板</td><td>磁力不明</td><td><strong>PanelLock</strong> 手順60秒＋磁力kg表記</td></tr>
      <tr><td>品質</td><td>不良・梱包クレーム</td><td><strong>FrameGuard</strong> 検品シール＋二重箱</td></tr>
      <tr><td>検索CTR</td><td>銀×白で埋没</td><td><strong>SearchOrange</strong> 識別ライン</td></tr>
    </tbody></table>
    <div class="footer">${pf(7)}</div>
  </section>

  <section class="page">
    <div class="chapter">差別化5本柱 — 仕様・根拠・競合差</div>
    <table class="tbl-compact"><thead><tr><th>柱</th><th>具体仕様</th><th>レビュー根拠</th><th>競合との差</th></tr></thead><tbody>${pillarTableRows}</tbody></table>
    <div class="footer">${pf(8)}</div>
  </section>

  <section class="page">
    <div class="chapter">機能イメージ（LPカット）</div>
    <p class="muted">画像はトリミングせず全体表示（object-fit: contain）</p>
    <div class="split-3">
      <div class="feature-shot"><img class="hero" src="./images_lp/image_2.jpg" alt="WindBrace" /><p><strong>② WindBrace</strong><br/>脚ロック・クロスバー・風速目安</p></div>
      <div class="feature-shot"><img class="hero" src="./images_lp/image_3.jpg" alt="PanelLock" /><p><strong>③ PanelLock</strong><br/>差し替え4コマ・磁力実写</p></div>
      <div class="feature-shot"><img class="hero" src="./images_lp/image_7.jpg" alt="FrameGuard" /><p><strong>④ FrameGuard</strong><br/>断面・検品シール</p></div>
    </div>
    <p style="margin-top:10px;"><strong>設置フロー:</strong> 寸法確認（SetupMap）→ 脚ロック（WindBrace）→ 面板装着（PanelLock）→ 重り/風対策（Pro）→ 完了チェック</p>
    <div class="footer">${pf(9)}</div>
  </section>

  <section class="page">
    <div class="chapter">コンセプトアート — 完成イメージ（concept-art-creator）</div>
    <h2>検索一覧で一目で違う — 番号は画像の外側に配置（見切れ防止）</h2>
    <div class="concept-layout">
      <div class="concept-visual">
        <img class="main-shot" src="./images_lp/image_5.jpg" alt="メイン完成イメージ" />
        <div class="split">
          <img src="./images_lp/image_2.jpg" alt="安定詳細" />
          <img src="./images_lp/image_3.jpg" alt="面板詳細" />
        </div>
        <p class="muted" style="text-align:center;margin:0;">※競合LP素材をベースに、オレンジ帯・寸法バッジ・構造パーツを合成する想定（100%表示）</p>
      </div>
      <div class="concept-callouts">
        ${pillars
          .map(
            (p) => `
        <div class="callout-box">
          <h4><span class="num-badge" style="width:24px;height:24px;font-size:12px;">${esc(p.id)}</span> ${esc(p.name)}</h4>
          <p>${esc(p.tagline)}</p>
          <p class="muted">${esc(p.lpProof)}</p>
        </div>`
          )
          .join("")}
      </div>
    </div>
    <div class="footer">${pf(10)}</div>
  </section>

  <section class="page">
    <div class="chapter">コンセプト内訳 ①〜③</div>
    ${pillars12}
    <div class="footer">${pf(11)}</div>
  </section>

  <section class="page">
    <div class="chapter">コンセプト内訳 ④〜⑤</div>
    ${pillars345}
    <div class="footer">${pf(12)}</div>
  </section>

  <section class="page">
    <div class="chapter">SKU・価格・リスク</div>
    <table><thead><tr><th>SKU</th><th>価格帯</th><th>役割</th><th>同梱差別化</th></tr></thead><tbody>
      <tr><td>Lite（片面・屋内）</td><td>¥3,480〜3,980</td><td>新規流入</td><td>SetupMapカード</td></tr>
      <tr><td>Core（両面・標準脚）</td><td>¥4,980〜5,980</td><td>主力・レビュー獲得</td><td>+ PanelLock動画QR</td></tr>
      <tr><td>Pro（補強脚＋重り）</td><td>¥7,980〜8,990</td><td>屋外・風対策</td><td>+ WindBrace重り＋風速表</td></tr>
    </tbody></table>
    <h2 style="margin-top:12px;">リスク・注意点</h2>
    <ul>${riskLi}</ul>
    <div class="footer">${pf(13)}</div>
  </section>

  <section class="page">
    <div class="chapter">アクションプラン</div>
    <table><thead><tr><th>優先</th><th>アクション</th><th>成果物</th><th>KPI</th></tr></thead><tbody>
      <tr><td>P0</td><td>SetupMap 1枚目プロトタイプ（寸法オーバーレイ）</td><td>LPモック</td><td>サイズ系低評価 -30%</td></tr>
      <tr><td>P0</td><td>WindBrace 風吹き比較撮影</td><td>15秒動画</td><td>「倒れる」1-2★ -25%</td></tr>
      <tr><td>P1</td><td>Core ¥4,980テスト出品＋SearchOrangeサムネ</td><td>Amazon掲載</td><td>初月レビュー10件</td></tr>
      <tr><td>P1</td><td>FrameGuard 二重箱＋検品シール導入</td><td>QCチェックリスト</td><td>梱包クレーム -40%</td></tr>
      <tr><td>P2</td><td>用途別比較表（屋内/屋外）</td><td>A+コンテンツ</td><td>CVR +7%</td></tr>
    </tbody></table>
    <div class="footer">${pf(14)}</div>
  </section>

  <section class="page">
    <div class="chapter">データソース</div>
    <ul>
      <li><code>stats_a_signboard.json</code> / <code>review_insights_a_signboard.json</code></li>
      <li><code>scripts/analyze_a_signboard_reviews.mjs</code></li>
      <li><code>scripts/gen_a_signboard_review_report.mjs</code> → Edge PDF</li>
      <li>画像: <code>images_lp/</code>（zip展開・contain表示）</li>
    </ul>
    <p class="muted">${genDate} · v2（コンセプト見切れ修正・差別化5本柱詳細版）</p>
    <div class="footer">${pf(15)}</div>
  </section>
</body>
</html>`;

const fixed = html;
const htmlPath = path.join(base, "review_report.html");
fs.writeFileSync(htmlPath, fixed, "utf8");

const pdfPath = path.join(base, "A型看板_レビュー分析_新商品提案.pdf");
const edge = [
  "C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe",
  "C:/Program Files/Microsoft/Edge/Application/msedge.exe",
].find((p) => fs.existsSync(p));
execFileSync(
  edge,
  ["--headless", "--disable-gpu", "--no-pdf-header-footer", `--print-to-pdf=${pdfPath}`, pathToFileURL(htmlPath).href],
  { stdio: "inherit" }
);
console.log("HTML:", htmlPath);
console.log("PDF:", pdfPath, fs.statSync(pdfPath).size, "bytes");
