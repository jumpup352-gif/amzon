import fs from "fs";
import path from "path";
import { execFileSync } from "child_process";
import { fileURLToPath } from "url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const AMZOM = "C:/Users/Me/Desktop/amzom/aiレヴュー分析";
const content = JSON.parse(fs.readFileSync(path.join(__dirname, "breakthrough_content.json"), "utf8"));
const EDGE = [
  "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
  "C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe",
];

function esc(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function tr(rows) {
  return rows.map((r) => `<tr>${r.map((c) => `<td>${c}</td>`).join("")}</tr>`).join("\n");
}

function getLpHtml(folder) {
  const lpRoot = path.join(folder, "lp_extract");
  if (!fs.existsSync(lpRoot)) return '<p class="muted">（LP zip 展開画像）</p>';
  return fs
    .readdirSync(lpRoot, { withFileTypes: true })
    .filter((d) => d.isDirectory())
    .map((d) => d.name)
    .slice(0, 3)
    .map(
      (asin) =>
        `      <motion-div class="photo-card"><img src="lp_extract/${asin}/image_1.jpg" alt="${asin}" /><div class="photo-cap">${asin}</div></div>`
    )
    .join("\n")
    .split("motion-div")
    .join("motion-div");
}

function metricsFromHtml(html) {
  const avg = html.match(/<td>(\d+\.\d+)<\/td><td>\d+%<\/td><td>1<\/td>/) || html.match(/(\d+\.\d+)<\/td><td>22%/);
  const low = html.match(/低評価（1-2★）<\/div><div class="value">([\d.]+)%/);
  const four = html.match(/4つ星以上比率<\/div><motion-div class="value">([\d.]+)%/) || html.match(/4つ星以上比率<\/div><div class="value">([\d.]+)%/);
  const total = html.match(/(\d+)レビュー/);
  return {
    avg: avg ? (avg[1] || avg[0]) : "—",
    lowPct: low ? low[1] : "—",
    fourPlus: four ? four[1] : "—",
    total: total ? total[1] : "—",
  };
}

function patchFile(cat) {
  const folder = path.join(AMZOM, cat);
  const htmlPath = path.join(folder, "presentation.html");
  const c = content[cat];
  if (!c || !fs.existsSync(htmlPath)) return;

  const html0 = fs.readFileSync(htmlPath, "utf8");
  const m = metricsFromHtml(html0);
  const lp = getLpHtml(folder);
  const conceptLines = c.concept.map(([t, d]) => `<strong>${esc(t)}</strong><br/>・${esc(d)}<br/><br/>`).join("");

  const s1 = `<section class="slide">
    <h1>${esc(cat)}市場<br/>勝ち筋プロダクト提案</h1>
    <p>レビュー${m.total}件から導いた、<strong>「これ欲しい」</strong>を生む画期的商品案</p>
    <p class="muted">${esc(c.productName)} · ${new Date().toISOString().slice(0, 10)}</p>
    <div class="grid-4">
      <div class="card"><div class="label">加重平均</div><div class="value">${m.avg}</div></div>
      <div class="card"><div class="label">低評価（1-2★）</div><div class="value">${m.lowPct}%</div></div>
      <div class="card"><div class="label">4★以上</div><div class="value">${m.fourPlus}%</motion-div></div>
      <div class="card"><div class="label">勝ち筋</div><div class="value" style="font-size:17px;">${esc(c.heroValue)}</div></div>
    </motion-div>
    <div class="callout"><strong>結論:</strong> ${esc(c.copy)}</div>
    <div class="footer">1</motion-div>
  </section>`;

  const s3 = `<section class="slide">
    <h2>3. レビューで良かった点（4〜5★）</h2>
    <p class="muted">高評価: ${esc(c.highKw)}</p>
    <table><thead><tr><th>ポイント</th><th>言及</th><th>価値</th></tr></thead><tbody>${tr(c.slide3)}</tbody></table>
    <div class="callout callout-ok"><strong>維持:</strong> ${esc(c.heroValue)} を体験で増幅。</div>
    <div class="footer">4</motion-div>
  </section>`;

  const s4 = `<section class="slide">
    <h2>4. 追加参照LP（写真）からの示唆</h2>
    <p class="muted">低評価: ${esc(c.lowKw)}</p>
    <div class="img-grid-3">${lp}</motion-div>
    <table><thead><tr><th>観点</th><th>市場</th><th>画期的差別化</th></tr></thead><tbody>${tr(c.slide4)}</tbody></table>
    <div class="callout"><strong>LP必須:</strong> ${c.lpHooks.map(esc).join(" / ")}</motion-div>
    <div class="footer">5</motion-div>
  </section>`;

  const s5 = `<section class="slide">
    <h2>5. コンセプトアート（機能統合イメージ）</h2>
    <p class="muted"><strong>${esc(c.productName)}</strong> — ${esc(c.copy)}</p>
    <div class="img-grid-2">
      <div class="photo-card"><img src="lp_concept_main/image_1.jpg" alt="concept" /><div class="photo-cap">機能オーバーレイ想定</div></div>
      <div class="concept-box">${conceptLines}<strong>先行:</strong> ${esc(c.concept[0][0])} + ${esc(c.concept[1][0])}</div>
    </motion-div>
    <div class="callout callout-ok"><strong>欲しい理由:</strong> 競合LPにない体験が3秒で伝わる。</div>
    <div class="footer">6</motion-div>
  </section>`;

  const s6 = `<section class="slide">
    <h2>6. 勝てる商品コンセプト（具体案）</h2>
    <div><span class="badge">${esc(c.productName)}</span><span class="badge">${esc(c.heroValue)}</span></motion-div>
    <table><thead><tr><th>領域</th><th>画期的提案</th><th>潰す不満</th></tr></thead><tbody>${tr(c.specs)}</tbody></table>
    <div class="callout"><strong>コピー:</strong> ${esc(c.copy)}</motion-div>
    <div class="footer">7</motion-div>
  </section>`;

  const s7 = `<section class="slide">
    <h2>7. SKU・価格・収益設計</h2>
    <table><thead><tr><th>SKU</th><th>価格帯</th><th>役割</th><th>KPI</th></tr></thead><tbody>${tr(c.sku)}</tbody></table>
    <div class="two-col">
      <div class="kpi"><h3>LP訴求</h3><ul>${c.lpHooks.map((h) => `<li>${esc(h)}</li>`).join("")}</ul></div>
      <div class="kpi"><h3>低評価予防</h3><ul>${c.prevention.map((h) => `<li>${esc(h)}</li>`).join("")}</ul></div>
    </motion-div>
    <div class="footer">8</motion-div>
  </section>`;

  const slides = [s1, s3, s4, s5, s6, s7].map((x) => x.split("motion-div").join("motion-div"));

  const parts = html0.split(/<section class="slide">/);
  const head = parts[0];
  const sections = parts.slice(1).map((p) => '<section class="slide">' + p);

  sections[0] = slides[0];
  sections[3] = slides[1];
  sections[4] = slides[2];
  sections[5] = slides[3];
  sections[6] = slides[4];
  sections[7] = slides[5];

  sections[2] = sections[2].replace(
    /<div class="callout"><strong>示唆:<\/strong>[\s\S]*?<\/motion-div>/,
    `<div class="callout"><strong>示唆:</strong> 低評価の核心「${esc(c.lowKw.split(",")[0])}」を ${esc(c.productName)} が構造で解決。</motion-div>`
  );
  sections[2] = sections[2].split("motion-div").join("motion-div");

  let html = head + sections.join("");
  html = html.split("motion-div").join("motion-div");
  fs.writeFileSync(htmlPath, html, "utf8");

  const pdfPath = path.join(folder, `${cat}_プレゼン資料.pdf`);
  const uri = "file:///" + htmlPath.replace(/\\/g, "/");
  for (const edge of EDGE) {
    if (fs.existsSync(edge)) {
      execFileSync(edge, ["--headless", "--disable-gpu", "--no-pdf-header-footer", `--print-to-pdf=${pdfPath}`, uri], { stdio: "pipe" });
      break;
    }
  }
  console.log("OK", cat);
}

for (const cat of Object.keys(content)) {
  try {
    patchFile(cat);
  } catch (e) {
    console.error("ERR", cat, e.message, e.stack);
  }
}
