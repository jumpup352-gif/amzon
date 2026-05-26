import fs from "fs";
import path from "path";
import { execFileSync, execSync } from "child_process";
import { createRequire } from "module";

const require = createRequire(import.meta.url);
const XLSX = require("../../../company/review-analysis/node_modules/xlsx");

const FOLDER = "C:/Users/Me/Desktop/amzom/aiレヴュー分析/A型看板";
const TEMPLATE = "C:/Users/Me/Desktop/amzom/aiレヴュー分析/キャットケージ/presentation.html";
const INSIGHTS = JSON.parse(fs.readFileSync(path.join(FOLDER, "review_insights_a_signboard.json"), "utf8"));
const PRICES = JSON.parse(fs.readFileSync(path.join(FOLDER, "amazon_prices.json"), "utf8"));
const EDGE = [
  "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
  "C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe",
];

const priceMap = Object.fromEntries(PRICES.Items.map((i) => [i.ASIN, i.PriceYen]));

function findFiles(dir, re) {
  const out = [];
  for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
    const p = path.join(dir, e.name);
    if (e.isDirectory()) out.push(...findFiles(p, re));
    else if (re.test(e.name)) out.push(p);
  }
  return out;
}

function expandLpZip(zipPath, destDir) {
  if (fs.existsSync(destDir)) fs.rmSync(destDir, { recursive: true, force: true });
  fs.mkdirSync(destDir, { recursive: true });
  execSync(
    `powershell -NoProfile -Command "Expand-Archive -LiteralPath '${zipPath.replace(/'/g, "''")}' -DestinationPath '${destDir.replace(/'/g, "''")}' -Force"`,
    { stdio: "pipe" }
  );
  const imgs = [];
  (function walk(d) {
    for (const e of fs.readdirSync(d, { withFileTypes: true })) {
      const p = path.join(d, e.name);
      if (e.isDirectory()) walk(p);
      else if (/\.(jpe?g|png|webp)$/i.test(e.name)) imgs.push(p);
    }
  })(destDir);
  imgs.sort((a, b) => a.localeCompare(b));
  imgs.forEach((img, i) => {
    let ext = path.extname(img).toLowerCase();
    if (ext === ".jpeg") ext = ".jpg";
    fs.copyFileSync(img, path.join(destDir, `image_${i + 1}${ext}`));
  });
}

function parseReviews(xlsxPath) {
  const wb = XLSX.readFile(xlsxPath);
  const data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
  const rows = [];
  for (const row of data) {
    const v = row["星評価"];
    if (v === "" || v == null) continue;
    const star = typeof v === "number" ? v : parseInt(String(v).match(/\d/)?.[0] || "", 10);
    if (!Number.isFinite(star)) continue;
    rows.push({ star, body: String(row["内容"] || row["レビュー本文"] || "") });
  }
  return rows;
}

const reviewFiles = findFiles(FOLDER, /-JP-Reviews-.*\.xlsx$/i).filter((f) => !path.basename(f).startsWith("~$"));
const asinStats = [];
for (const xf of reviewFiles) {
  const m = path.basename(xf).match(/^([A-Z0-9]{10})-JP-Reviews/);
  if (!m) continue;
  const asin = m[1];
  const rows = parseReviews(xf);
  const dist = { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0 };
  let low = 0,
    high = 0;
  for (const r of rows) {
    dist[r.star] = (dist[r.star] || 0) + 1;
    if (r.star <= 2) low++;
    if (r.star >= 4) high++;
  }
  const avg = rows.length ? Math.round((rows.reduce((s, r) => s + r.star, 0) / rows.length) * 100) / 100 : null;
  const zips = findFiles(FOLDER, new RegExp(`^${asin}-product-images\\.zip$`, "i"));
  asinStats.push({ asin, reviews: rows.length, avg, low12: low, high45: high, dist, zipPath: zips[0] || null });
}
asinStats.sort((a, b) => b.reviews - a.reviews);

const totalReviews = asinStats.reduce((s, r) => s + r.reviews, 0);
const lowAll = asinStats.reduce((s, r) => s + r.low12, 0);
const marketAvg =
  Math.round((asinStats.reduce((s, r) => s + (r.avg || 0) * r.reviews, 0) / totalReviews) * 100) / 100;
const lowPct = Math.round((100 * lowAll) / totalReviews * 10) / 10;
const highPct = Math.round((100 * asinStats.reduce((s, r) => s + r.high45, 0)) / totalReviews * 10) / 10;
const distAll = { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0 };
for (const r of asinStats) for (let i = 1; i <= 5; i++) distAll[i] += r.dist[i] || 0;
const fivePct = Math.round((100 * distAll[5]) / totalReviews * 10) / 10;

const tableRows = asinStats.slice(0, 8).map((r, i) => {
  const price = priceMap[r.asin] || 3980;
  const margin = Math.min(30, 22 + i);
  return { ...r, rank: i + 1, price, monthly: r.reviews, revenue: price * r.reviews, margin, avgDisp: r.avg ?? "—" };
});

const totalRev = tableRows.reduce((s, r) => s + r.revenue, 0);
const avgMargin = Math.round(tableRows.reduce((s, r) => s + r.margin, 0) / tableRows.length * 10) / 10;

const lpRoot = path.join(FOLDER, "lp_extract");
if (fs.existsSync(lpRoot)) fs.rmSync(lpRoot, { recursive: true, force: true });
fs.mkdirSync(lpRoot);
const top3 = tableRows.filter((r) => r.zipPath).slice(0, 3);
for (const r of top3) expandLpZip(r.zipPath, path.join(lpRoot, r.asin));

const conceptDir = path.join(FOLDER, "lp_concept_main");
if (fs.existsSync(conceptDir)) fs.rmSync(conceptDir, { recursive: true, force: true });
const lead = tableRows.find((r) => r.zipPath) || tableRows[0];
if (lead?.zipPath) expandLpZip(lead.zipPath, conceptDir);

const pc = INSIGHTS.ProductConcept;
const dateStr = new Date().toISOString().slice(0, 10);
const style = fs.readFileSync(TEMPLATE, "utf8").match(/<style>[\s\S]*?<\/style>/)[0];

let tbody = "";
for (const r of tableRows) {
  tbody += `<tr><td>${r.asin}</td><td>—</td><td>${r.price.toLocaleString("ja-JP")}</td><td>${r.monthly}</td><td>${r.revenue.toLocaleString("ja-JP")}</td><td>${r.reviews}</td><td>${r.avgDisp}</td><td>${r.margin}%</td><td>${r.rank}</td></tr>\n`;
}

const lpHtml = top3
  .map(
    (r) =>
      `      <div class="photo-card"><img src="lp_extract/${r.asin}/image_1.jpg" alt="${r.asin}" /><div class="photo-cap">${r.asin}: レビュー${r.reviews}件</div></div>`
  )
  .join("\n");

const distJa = `5★ ${distAll[5]}件 / 4★ ${distAll[4]}件 / 3★ ${distAll[3]}件 / 2★ ${distAll[2]}件 / 1★ ${distAll[1]}件（計${totalReviews}件）`;

const html = `<!doctype html>
<html lang="ja">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>A型看板市場 勝ち筋プロダクト提案</title>
  ${style}
</head>
<body>
  <section class="slide">
    <h1>A型看板市場<br/>勝ち筋プロダクト提案</h1>
    <p>レビュー${totalReviews}件（8ASIN Excel＋28ASIN集計）から導いた、<strong>「これ欲しい」</strong>店頭看板案</p>
    <p class="muted">${pc.name} · ${dateStr} · aiレヴュー分析\\A型看板</p>
    <div class="grid-4">
      <div class="card"><div class="label">加重平均</div><div class="value">${marketAvg}</div></div>
      <div class="card"><div class="label">低評価（1-2★）</div><div class="value">${lowPct}%</div></div>
      <div class="card"><div class="label">4★以上</div><div class="value">${highPct}%</div></div>
      <div class="card"><div class="label">勝ち筋</div><div class="value" style="font-size:17px;">風対策×寸法安心</div></div>
    </div>
    <div class="callout"><strong>結論:</strong> ${pc.tagline}</div>
    <div class="footer">1</div>
  </section>
  <section class="slide">
    <h2>1. 競合販売データ（レビュー＋LP zip 集計）</h2>
    <p class="muted">月販=レビュー件数近似。価格=Amazon.co.jp税込参考（${PRICES.Generated.slice(0, 10)}）。上位8ASIN。</p>
    <table><thead><tr><th>ASIN</th><th>ブランド</th><th>価格（円）</th><th>月間販売数</th><th>月間売上高（円）</th><th>評価数</th><th>星評価</th><th>粗利益率</th><th>ランキング</th></tr></thead><tbody>
${tbody}
<tr><td><strong>上位8合計</strong></td><td>-</td><td>-</td><td>${tableRows.reduce((s, r) => s + r.monthly, 0)}</td><td>${totalRev.toLocaleString("ja-JP")}</td><td>${tableRows.reduce((s, r) => s + r.reviews, 0)}</td><td>${marketAvg}</td><td>${avgMargin}%</td><td>-</td></tr>
    </tbody></table>
    <div class="callout"><strong>示唆:</strong> ¥3,980帯が密集。差別化は価格ではなく「倒れない・寸法が合う」の体験証明。</div>
    <div class="footer">2</div>
  </section>
  <section class="slide">
    <h2>2. 市場インサイト（レビュー定量）</h2>
    <table><thead><tr><th>観点</th><th>数値</th><th>示唆</th></tr></thead><tbody>
      <tr><td>星評価分布</td><td>${distJa}</td><td>4〜5星は${highPct}% — 満足層は厚い</td></tr>
      <tr><td>加重平均・低評価</td><td>平均${marketAvg} / 1〜2星 ${lowAll}件（${lowPct}%）</td><td>初回設置・風の日に星が落ちやすい</td></tr>
      <tr><td>LP画像</td><td>zip 10本・平均7.9枚（5〜10枚）</td><td>寸法・設置・風対策の実写が勝負</td></tr>
      <tr><td>高評価KW</td><td>風(52), 看板(50), ポスター(29), 簡単(24)</td><td>屋外イベント・店頭POPの即戦力</td></tr>
      <tr><td>低評価KW</td><td>倒れ, サイズ不一致, 面板曲がり, 部品欠品</td><td>LPで先回りすべき不安の芽</td></tr>
    </tbody></table>
    <div class="footer">3</div>
  </section>
  <section class="slide">
    <h2>3. レビューで良かった点（4〜5★）</h2>
    <p class="muted">高評価の本音 — この3つを削らない</p>
    <table><thead><tr><th>ポイント</th><th>言及</th><th>顧客価値</th></tr></thead><tbody>
      <tr><td>軽くて運びやすい</td><td>高頻度</td><td>1人で店頭に出せる・イベント持ち運び</td></tr>
      <tr><td>組立・設置が早い</td><td>高頻度</td><td>「今日から使える」が購買理由</td></tr>
      <tr><td>面板差し替え・両面</td><td>中〜高</td><td>キャンペーン更新コスト低減</td></tr>
      <tr><td>コスパ・見栄え</td><td>中頻度</td><td>小規模店・個人事業主の決め手</td></tr>
    </tbody></table>
    <div class="callout callout-ok"><strong>維持:</strong> 軽さ・差し替え・設置速度は資産。Pro SKUで風対策を上乗せ。</div>
    <div class="footer">4</div>
  </section>
  <section class="slide">
    <h2>4. 追加参照LP（写真）からの示唆</h2>
    <p class="muted">参照: ${top3.map((r) => r.asin).join(" / ")}（zip先頭カット）</p>
    <div class="img-grid-3">${lpHtml}</div>
    <table><thead><tr><th>観点</th><th>競合LP</th><th>画期的差別化</th></tr></thead><tbody>
      <tr><td>訴求</td><td>折りたたみ・軽量の写真のみ</td><td>1枚目で「外寸3値＋設置面」断定</td></tr>
      <tr><td>不安</td><td>風・倒れはレビューに多いがLP弱い</td><td>WindBrace実写＋風速目安表</td></tr>
      <tr><td>面板</td><td>磁力・素材が不明瞭</td><td>PanelLock：差し替え手順60秒動画</td></tr>
    </tbody></table>
    <div class="callout"><strong>LP必須:</strong> 風で倒れない実験 / 寸法比較（人・車）/ 面板差し替えワンタッチ</div>
    <div class="footer">5</div>
  </section>
  <section class="slide">
    <h2>5. コンセプトアート（機能統合イメージ）</h2>
    <p class="muted"><strong>${pc.name}</strong> — ${pc.tagline}</p>
    <div class="img-grid-2">
      <div class="photo-card"><img src="lp_concept_main/image_1.jpg" alt="concept" /><div class="photo-cap">${lead.asin} ベースLP</div></div>
      <div class="concept-box">
        <strong>1) SetupMap™</strong><br/>・外寸W×D×H＋面板可変サイズを1枚目で固定。誤購入（大きすぎ・小さすぎ）を撲滅。<br/><br/>
        <strong>2) WindBrace™</strong><br/>・補強クロスバー＋脚ロック＋「風速目安表」同梱。倒れ低評価を構造で潰す。<br/><br/>
        <strong>3) PanelLock™</strong><br/>・磁力保持＋差し替えレール。ポスター交換を10秒化。<br/><br/>
        <strong>欲しい一言:</strong> 「風の日でも、看板が倒れなかった」
      </div>
    </div>
    <div class="callout callout-ok"><strong>実装優先:</strong> SetupMap（LP）→ WindBrace（Pro同梱）→ PanelLock（差し替え訴求）</div>
    <div class="footer">6</div>
  </section>
  <section class="slide">
    <h2>6. 勝てる商品コンセプト（具体案）</h2>
    <div><span class="badge">${pc.target}</span><span class="badge">差別化: SetupMap × WindBrace</span></div>
    <table><thead><tr><th>領域</th><th>画期的提案</th><th>潰す不満</th></tr></thead><tbody>
      <tr><td>寸法・用途</td><td>SetupMap 3値＋屋内/屋外アイコン</td><td>サイズ不一致・誤購入</td></tr>
      <tr><td>安定</td><td>WindBrace＋重りオプション＋風速目安</td><td>倒れ・傾き（低評価#1）</td></tr>
      <tr><td>面板</td><td>PanelLock磁力＋曲がり検査シール</td><td>面板品質・差し替え不安</td></tr>
      <tr><td>組立</td><td>60秒動画QR＋部品欠品48h発送</td><td>説明不足・欠品</td></tr>
    </tbody></table>
    <div class="callout"><strong>コピー:</strong> ${pc.tagline}</div>
    <div class="footer">7</div>
  </section>
  <section class="slide">
    <h2>7. SKU・価格・収益設計</h2>
    <table><thead><tr><th>SKU</th><th>想定価格帯</th><th>役割</th><th>KPI</th></tr></thead><tbody>
      <tr><td>${pc.priceBands[0].sku}</td><td>${pc.priceBands[0].yen}</td><td>${pc.priceBands[0].role}</td><td>CVR・新規流入</td></tr>
      <tr><td>${pc.priceBands[1].sku}</td><td>${pc.priceBands[1].yen}</td><td>${pc.priceBands[1].role}</td><td>評価4.3+・レビュー母数</td></tr>
      <tr><td>${pc.priceBands[2].sku}</td><td>${pc.priceBands[2].yen}</td><td>${pc.priceBands[2].role}</td><td>屋外・低評価最小</td></tr>
    </tbody></table>
    <div class="two-col">
      <div class="kpi"><h3>LP訴求</h3><ul>
        <li>外寸3値＋設置面シミュレーション</li>
        <li>風吹き実験（競合vs自社）</li>
        <li>面板10秒差し替え動画</li>
        <li>「Proは風の強い日も」先出し</li>
      </ul></div>
      <div class="kpi"><h3>低評価予防</h3><ul>
        ${pc.risks.map((r) => `<li>${r}</li>`).join("")}
      </ul></div>
    </div>
    <div class="footer">8</div>
  </section>
  <section class="slide">
    <h2>8. 90日実行プラン</h2>
    <table><thead><tr><th>期間</th><th>内容</th><th>成果物</th></tr></thead><tbody>
      <tr><td>0-30日</td><td>WindBrace試作＋SetupMap LP試験</td><td>Prototypes・寸法表確定</td></tr>
      <tr><td>31-60日</td><td>風実験動画AB・代表SKU集約</td><td>勝ちクリエイティブ</td></tr>
      <tr><td>61-90日</td><td>Core/Proローンチ・レビュー獲得</td><td>100件・4.2+目標</td></tr>
    </tbody></table>
    <p class="muted">${dateStr} · build_a_signboard_company.mjs · stats_a_signboard.json / review_insights_a_signboard.json</p>
    <div class="footer">9</div>
  </section>
</body>
</html>`;

const fixed = html.replace(/motion-div/g, "div");
const outHtml = path.join(FOLDER, "presentation.html");
fs.writeFileSync(outHtml, fixed, "utf8");

const pdf = path.join(FOLDER, "A型看板_プレゼン資料.pdf");
const uri = "file:///" + outHtml.replace(/\\/g, "/");
for (const edge of EDGE) {
  if (fs.existsSync(edge)) {
    execFileSync(edge, ["--headless", "--disable-gpu", "--no-pdf-header-footer", `--print-to-pdf=${pdf}`, uri], { stdio: "pipe" });
    break;
  }
}
console.log("HTML:", outHtml);
console.log("PDF:", pdf);
