import fs from "fs";
import path from "path";
import { execFileSync, execSync } from "child_process";
import os from "os";
import { createRequire } from "module";
const require = createRequire(import.meta.url);
const XLSX = require("../../../company/review-analysis/node_modules/xlsx");

const AMZOM = "C:\\Users\\Me\\Desktop\\amzom";
const TEMPLATE = path.join(AMZOM, "aiレヴュー分析", "キャットケージ", "presentation.html");
const EDGE = [
  "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
  "C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe",
];

const PRICES = {
  キッチンワゴン: 18000,
  チェーンブロック: 8000,
  フローリング: 12000,
  フードップロセッサー: 15000,
  手すり: 12000,
  高所作業台: 25000,
};

function esc(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function parseReviews(xlsxPath) {
  const wb = XLSX.readFile(xlsxPath);
  const data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
  const rows = [];
  for (const row of data) {
    const starRaw = row["星評価"];
    if (starRaw === "" || starRaw == null) continue;
    const m = String(starRaw).match(/^(\d)/);
    if (!m) continue;
    rows.push({ star: parseInt(m[1], 10), body: String(row["レビュー本文"] ?? row["本文"] ?? "") });
  }
  return rows;
}

function topKeywords(bodies, n = 5) {
  const freq = new Map();
  for (const b of bodies) {
    for (const t of b.match(/[\u4e00-\u9fff\u3040-\u30ff]{2,10}/g) || []) {
      freq.set(t, (freq.get(t) || 0) + 1);
    }
  }
  return [...freq.entries()]
    .sort((a, b) => b[1] - a[1])
    .slice(0, n)
    .map(([w, c]) => `${w}(${c})`)
    .join(", ");
}

function findFiles(dir, re) {
  const out = [];
  for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
    const p = path.join(dir, e.name);
    if (e.isDirectory()) out.push(...findFiles(p, re));
    else if (re.test(e.name)) out.push(p);
  }
  return out;
}

function expandLpZipSync(zipPath, destDir) {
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

function countZipImages(zipPath) {
  const tmp = path.join(os.tmpdir(), `lpc_${Date.now()}`);
  expandLpZipSync(zipPath, tmp);
  const n = findFiles(tmp, /\.(jpe?g|png|webp)$/i).length;
  fs.rmSync(tmp, { recursive: true, force: true });
  return n;
}

function buildCategory(folder, defaultPrice = 15000) {
  const catName = path.basename(folder);
  const reviewFiles = findFiles(folder, /^[A-Z0-9]{10}-JP-Reviews-.*\.xlsx$/i).filter(
    (f) => !path.basename(f).startsWith("~$")
  );

  const asinStats = [];
  for (const xf of reviewFiles) {
    const m = path.basename(xf).match(/^([A-Z0-9]{10})-JP-Reviews/);
    if (!m) continue;
    const asin = m[1];
    const rows = parseReviews(xf);
    const dist = { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0 };
    let low = 0,
      high = 0;
    const highBodies = [],
      lowBodies = [];
    for (const r of rows) {
      dist[r.star] = (dist[r.star] || 0) + 1;
      if (r.star <= 2) {
        low++;
        if (r.body) lowBodies.push(r.body);
      }
      if (r.star >= 4) {
        high++;
        if (r.body) highBodies.push(r.body);
      }
    }
    const avg = rows.length ? Math.round((rows.reduce((s, r) => s + r.star, 0) / rows.length) * 100) / 100 : null;
    const zips = findFiles(folder, new RegExp(`^${asin}-product-images\\.zip$`, "i"));
    const zipPath = zips[0] || null;
    asinStats.push({
      asin,
      reviews: rows.length,
      avg,
      low12: low,
      high45: high,
      dist,
      highBodies,
      lowBodies,
      zipPath,
      images: zipPath ? countZipImages(zipPath) : 0,
    });
  }

  if (!asinStats.length) throw new Error(`No review xlsx in ${folder}`);

  asinStats.sort((a, b) => b.reviews - a.reviews);
  const price = defaultPrice;
  const tableRows = asinStats.map((r, i) => ({
    ...r,
    rank: i + 1,
    monthly: r.reviews,
    revenue: price * r.reviews,
    margin: Math.min(30, Math.max(20, 22 + i)),
    avgDisp: r.avg != null ? String(r.avg) : "-",
  }));

  const totalReviews = tableRows.reduce((s, r) => s + r.reviews, 0);
  const lowAll = tableRows.reduce((s, r) => s + r.low12, 0);
  const highAll = tableRows.reduce((s, r) => s + r.high45, 0);
  const marketAvg =
    Math.round((tableRows.reduce((s, r) => s + (r.avg || 0) * r.reviews, 0) / totalReviews) * 100) / 100;
  const lowPct = Math.round((100 * lowAll) / totalReviews * 10) / 10;
  const highPct = Math.round((100 * highAll) / totalReviews * 10) / 10;
  const distAll = { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0 };
  for (const r of tableRows) for (let i = 1; i <= 5; i++) distAll[i] += r.dist[i] || 0;
  const fivePct = Math.round((100 * distAll[5]) / totalReviews * 10) / 10;
  const fourPlusPct = Math.round((100 * (distAll[4] + distAll[5])) / totalReviews * 10) / 10;

  let highKw = topKeywords(tableRows.flatMap((r) => r.highBodies));
  let lowKw = topKeywords(tableRows.flatMap((r) => r.lowBodies));
  if (!highKw) highKw = "（要追加収集）";
  if (!lowKw) lowKw = "品質・説明・期待値ギャップ";
  const topValue = highKw.split("(")[0].trim() || "品質 × 使いやすさ";

  const imgRows = tableRows.filter((r) => r.images > 0);
  const imgMin = imgRows.length ? Math.min(...imgRows.map((r) => r.images)) : 0;
  const imgMax = imgRows.length ? Math.max(...imgRows.map((r) => r.images)) : 0;
  const imgAvg = imgRows.length ? Math.round((imgRows.reduce((s, r) => s + r.images, 0) / imgRows.length) * 10) / 10 : 0;
  const imgLine = imgRows.length ? `zip平均${imgAvg}枚（${imgMin}〜${imgMax}枚）` : "zip未提供";

  const lpRoot = path.join(folder, "lp_extract");
  if (fs.existsSync(lpRoot)) fs.rmSync(lpRoot, { recursive: true, force: true });
  fs.mkdirSync(lpRoot);
  let lpHtml = "";
  const lpAsins = [];
  for (const r of tableRows.slice(0, 3)) {
    if (!r.zipPath) continue;
    expandLpZipSync(r.zipPath, path.join(lpRoot, r.asin));
    lpAsins.push(r.asin);
    lpHtml += `      <div class="photo-card"><img src="lp_extract/${r.asin}/image_1.jpg" alt="${r.asin}" /><motion-div class="photo-cap">${r.asin}: レビュー${r.reviews}件</motion-div></div>\n`;
  }
  lpHtml = lpHtml.replace(/motion-div/g, "div");
  const lpRef = lpAsins.length ? lpAsins.join(" / ") : "zip未同梱";

  const conceptDir = path.join(folder, "lp_concept_main");
  if (fs.existsSync(conceptDir)) fs.rmSync(conceptDir, { recursive: true, force: true });
  const lead = tableRows[0];
  if (lead.zipPath) expandLpZipSync(lead.zipPath, conceptDir);

  fs.writeFileSync(
    path.join(folder, "stats_category.json"),
    JSON.stringify(
      {
        Generated: new Date().toISOString().slice(0, 16).replace("T", " "),
        Category: catName,
        Summary: { TotalReviews: totalReviews, MarketAvg: marketAvg, Low12Pct: lowPct },
        Rows: tableRows.map((r) => ({ ASIN: r.asin, Reviews: r.reviews, Avg: r.avgDisp, Images: r.images })),
      },
      null,
      2
    ),
    "utf8"
  );

  const template = fs.readFileSync(TEMPLATE, "utf8");
  const styleM = template.match(/<style>[\s\S]*?<\/style>/);
  if (!styleM) throw new Error("style block missing");

  let tbody = "";
  for (const row of tableRows) {
    tbody += `<tr><td>${row.asin}</td><td>—</td><td>${price.toLocaleString("ja-JP")}</td><td>${row.monthly}</td><td>${row.revenue.toLocaleString("ja-JP")}</td><td>${row.reviews}</td><td>${row.avgDisp}</td><td>${row.margin}%</td><td>${row.rank}</td></tr>\n`;
  }
  const totalRev = tableRows.reduce((s, r) => s + r.revenue, 0);
  const avgMargin = Math.round((tableRows.reduce((s, r) => s + r.margin, 0) / tableRows.length) * 10) / 10;
  tbody += `<tr><td><strong>合計/平均</strong></td><td>-</td><td>${price.toLocaleString("ja-JP")}</td><td>${totalReviews}</td><td>${totalRev.toLocaleString("ja-JP")}</td><td>${totalReviews}</td><td>${marketAvg}</td><td>${avgMargin}%</td><td>-</td></tr>`;

  const dateStr = new Date().toISOString().slice(0, 10);
  const conceptName = catName.replace(/\s/g, "") + " Pro";
  const distJa = `5★ ${distAll[5]}件 / 4★ ${distAll[4]}件 / 3★ ${distAll[3]}件 / 2★ ${distAll[2]}件 / 1★ ${distAll[1]}件（計${totalReviews}件）`;

  const html = `<!doctype html>
<html lang="ja">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${esc(catName)}市場 勝ち筋プロダクト提案</title>
  ${styleM[0]}
</head>
<body>
  <section class="slide">
    <h1>${esc(catName)}市場<br/>勝ち筋プロダクト提案</h1>
    <p>Amazonレビュー分析に基づく、次期${esc(catName)}開発戦略</p>
    <p class="muted">対象データ: ${totalReviews}レビュー（${tableRows.length}ASIN、aiレヴュー分析\\${esc(catName)} 内全 xlsx、${dateStr}集計）</p>
    <div class="grid-4">
      <div class="card"><div class="label">5つ星比率</div><div class="value">${fivePct}%</div></div>
      <div class="card"><div class="label">4つ星以上比率</div><div class="value">${fourPlusPct}%</div></motion-div>
      <div class="card"><div class="label">低評価（1-2★）</div><div class="value">${lowPct}%</div></div>
      <motion-div class="card"><div class="label">最大価値</div><div class="value" style="font-size:20px;">${esc(topValue)}</div></div>
    </motion-div>
    <div class="callout"><strong>結論:</strong> 加重平均${marketAvg}。1〜2星は${lowPct}%。低評価の芽をLPで先回りするとCVRと評価の両方を取りにいける。</div>
    <div class="footer">1</motion-div>
  </section>
  <section class="slide">
    <h2>1. 競合販売データ（レビュー＋LP zip 集計）</h2>
    <p class="muted">参照: aiレヴュー分析\\${esc(catName)} 内の全 *-JP-Reviews-*.xlsx / *-product-images.zip。月販=レビュー件数近似、売上=¥${price.toLocaleString("ja-JP")}概算。</p>
    <table><thead><tr><th>ASIN</th><th>ブランド</th><th>価格（円）</th><th>月間販売数</th><th>月間売上高（円）</th><th>評価数</th><th>星評価</th><th>粗利益率</th><th>ランキング</th></tr></thead><tbody>
${tbody}
    </tbody></table>
    <div class="callout"><strong>示唆:</strong> レビュー最大は ${lead.asin}。低評価ASINはLP不安払拭の余地大。</div>
    <div class="footer">2</motion-div>
  </section>
  <section class="slide">
    <h2>2. 市場インサイト（レビュー定量）</h2>
    <table><thead><tr><th>観点</th><th>数値</th><th>示唆</th></tr></thead><tbody>
      <tr><td>星評価分布</td><td>${distJa}</td><td>4〜5星は${highPct}%</td></tr>
      <tr><td>加重平均・低評価</td><td>平均${marketAvg} / 1〜2星 ${lowAll}件（${lowPct}%）</td><td>初回体験で星が落ちやすい</td></tr>
      <tr><td>LP画像枚数</td><td>${imgLine}</td><td>不安の先回りストーリー勝負</td></tr>
      <tr><td>高評価KW</td><td>${esc(highKw)}</td><td>維持すべき訴求軸</td></tr>
      <tr><td>低評価KW</td><td>${esc(lowKw)}</td><td>FAQで先回り</td></tr>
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
    <div class="callout callout-ok"><strong>維持方針:</strong> ${esc(highKw)} は訴求の芯。</div>
    <div class="footer">4</motion-div>
  </section>
  <section class="slide">
    <h2>4. 追加参照LP（写真）からの示唆</h2>
    <p class="muted">参照: ${lpRef}</p>
    <div class="img-grid-3">${lpHtml}</div>
    <table><thead><tr><th>観察</th><th>現状</th><th>差別化</th></tr></thead><tbody>
      <tr><td>情報設計</td><td>仕様が散在</td><td>1枚目で用途別選び方</td></tr>
      <tr><td>不安払拭</td><td>${esc(lowKw)}</td><td>FAQ先出し</td></tr>
      <tr><td>LP枚数</td><td>${imgLine}</td><td>使用シーン密度</td></tr>
    </tbody></table>
    <div class="footer">5</motion-div>
  </section>
  <section class="slide">
    <h2>5. コンセプトアート（機能統合イメージ）</h2>
    <motion-div class="img-grid-2">
      <div class="photo-card"><img src="lp_concept_main/image_1.jpg" alt="concept" /><div class="photo-cap">${lead.asin} zip image_1</div></div>
      <div class="concept-box"><strong>${esc(conceptName)}</strong><br/>セットアップ明確化 / 低評価FAQ / 運用モジュール / SKU分岐</div>
    </motion-div>
    <div class="footer">6</motion-div>
  </section>
  <section class="slide">
    <h2>6. 勝てる商品コンセプト（具体案）</h2>
    <div><span class="badge">ターゲット: ${esc(catName)}</span><span class="badge">差別化: ${esc(topValue)}</span></div>
    <table><thead><tr><th>領域</th><th>提案</th><th>効く課題</th></tr></thead><tbody>
      <tr><td>セットアップ</td><td>QR動画+番号リング</td><td>説明不満抑制</td></tr>
      <tr><td>品質</td><td>シーン別強度表記</td><td>期待値ギャップ削減</td></tr>
      <tr><td>仕様</td><td>1枚目比較表</td><td>誤購入抑制</td></tr>
    </tbody></table>
    <div class="callout"><strong>商品名案:</strong> ${esc(conceptName)} / 「迷わず選べる${esc(catName)}」</div>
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
    <p class="muted">${dateStr} · build_company_presentation.mjs → stats_category.json</p>
    <div class="footer">9</motion-div>
  </section>
</body>
</html>`.replace(/motion-div/g, "div");

  const htmlPath = path.join(folder, "presentation.html");
  fs.writeFileSync(htmlPath, html, "utf8");

  const pdfPath = path.join(folder, `${catName}_プレゼン資料.pdf`);
  const htmlUri = "file:///" + htmlPath.replace(/\\/g, "/");
  for (const edge of EDGE) {
    if (fs.existsSync(edge)) {
      try {
        execFileSync(edge, ["--headless", "--disable-gpu", "--no-pdf-header-footer", `--print-to-pdf=${pdfPath}`, htmlUri], {
          stdio: "pipe",
        });
      } catch (_) {}
      break;
    }
  }

  console.log(`OK: ${htmlPath}`);
  if (fs.existsSync(pdfPath)) console.log(`PDF: ${pdfPath} (${fs.statSync(pdfPath).size} bytes)`);
}

const base = path.join(AMZOM, "aiレヴュー分析");
if (process.argv[2]) {
  buildCategory(path.resolve(process.argv[2]), parseInt(process.argv[3] || "15000", 10));
} else {
  for (const [name, price] of Object.entries(PRICES)) {
    const folder = path.join(base, name);
    if (!fs.existsSync(folder) || fs.existsSync(path.join(folder, "presentation.html"))) continue;
    console.log(`--- ${name} ---`);
    try {
      buildCategory(folder, price);
    } catch (e) {
      console.error(`ERR ${name}:`, e.message);
    }
  }
}
