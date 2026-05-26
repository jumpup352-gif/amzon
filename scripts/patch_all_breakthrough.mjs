import fs from "fs";
import path from "path";
import { execFileSync } from "child_process";
import { fileURLToPath } from "url";

const dir = path.dirname(fileURLToPath(import.meta.url));
const content = JSON.parse(fs.readFileSync(path.join(dir, "breakthrough_content.json"), "utf8"));
const AMZOM = "C:/Users/Me/Desktop/amzom/aiレヴュー分析";
const EDGE = "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe";

function tr(rows) {
  return rows.map((r) => `<tr>${r.map((c) => `<td>${c}</td>`).join("")}</tr>`).join("\n");
}

function patch(cat, c, html) {
  const concept = c.concept.map(([t, d]) => `<strong>${t}</strong><br/>・${d}<br/><br/>`).join("");

  let h = html;
  h = h.replace(
    /<p>Amazonレビュー分析に基づく、次期[^<]+開発戦略<\/p>/,
    `<p>レビュー分析から導いた、<strong>「これ欲しい」</strong>を生む画期的商品案</p>`
  );
  h = h.replace(/<p class="muted">対象データ:[^<]+<\/p>/, `<p class="muted">${c.productName} · 画期的コンセプト版 · 2026-05-15</p>`);

  h = h.replace(/<motion-div class="grid-4">[\s\S]*?<\/div>\s*\n\s*<div class="callout">/g, "").replace(
    /<div class="grid-4">[\s\S]*?<\/motion-div>\s*\n\s*<div class="callout">/,
    ""
  );

  const gridMatch = h.match(/<div class="grid-4">[\s\S]*?<\/div>\s*\n\s*<div class="callout">/);
  if (gridMatch) {
    const fourM = h.match(/4つ星以上比率<\/div><div class="value">([\d.]+)%/);
    const lowM = h.match(/低評価（1-2★）<\/div><motion-div class="value">([\d.]+)%/) || h.match(/低評価（1-2★）<\/div><div class="value">([\d.]+)%/);
    const avgM = h.match(/>(\d+\.\d+)<\/td><td>22%/);
    h = h.replace(
      gridMatch[0],
      `    <div class="grid-4">
      <div class="card"><div class="label">加重平均</div><div class="value">${avgM ? avgM[1] : "—"}</div></div>
      <div class="card"><div class="label">低評価</div><div class="value">${lowM ? lowM[1] : "—"}%</div></div>
      <div class="card"><div class="label">4★以上</div><div class="value">${fourM ? fourM[1] : "—"}%</div></div>
      <motion-div class="card"><div class="label">勝ち筋</div><div class="value" style="font-size:16px;">${c.heroValue}</div></div>
    </motion-div>
    <div class="callout">`
    );
  }

  h = h.replace(
    /<div class="callout"><strong>結論:<\/strong>[\s\S]*?<\/motion-div>\s*\n\s*<div class="footer">1/,
    `<div class="callout"><strong>結論:</strong> ${c.copy}</div>\n    <div class="footer">1`
  );

  h = h.replace(
    /<div class="callout"><strong>示唆:<\/strong>[\s\S]*?<\/motion-div>\s*\n\s*<div class="footer">2/,
    `<div class="callout"><strong>示唆:</strong> 低評価の核心「${c.lowKw.split(",")[0]}」→ ${c.productName} で構造解決。</div>\n    <div class="footer">2`
  );

  h = h.replace(
    /<tr><td>高評価KW<\/td>[\s\S]*?<\/tr>\s*<tr><td>低評価KW<\/td>[\s\S]*?<\/tr>/,
    `<tr><td>高評価の本音</td><td>${c.highKw}</td><td>維持＋増幅</td></tr>
      <tr><td>低評価の本音</td><td>${c.lowKw}</td><td>画期的機能で先回り</td></tr>`
  );

  h = h.replace(
    /<section class="slide">\s*<h2>3\. レビューで良かった点[\s\S]*?<div class="footer">4<\/div>\s*<\/section>/,
    `<section class="slide">
    <h2>3. レビューで良かった点（4〜5★）</h2>
    <p class="muted">高評価の本音: ${c.highKw}</p>
    <table><thead><tr><th>ポイント</th><th>言及</th><th>価値</th></tr></thead><tbody>${tr(c.slide3)}</tbody></table>
    <div class="callout callout-ok"><strong>維持:</strong> ${c.heroValue} — ここに画期的機能を上乗せ。</div>
    <div class="footer">4</div>
  </section>`
  );

  h = h.replace(
    /<table><thead><tr><th>観察<\/th>[\s\S]*?<div class="footer">5<\/div>/,
    `<table><thead><tr><th>観点</th><th>市場</th><th>画期的差別化</th></tr></thead><tbody>${tr(c.slide4)}</tbody></table>
    <div class="callout"><strong>LP必須:</strong> ${c.lpHooks.join(" / ")}</motion-div>
    <motion-div class="footer">5</motion-div>`
  );

  h = h.replace(
    /<motion-div class="concept-box"><strong>[^<]+<\/strong><br\/>[\s\S]*?<\/motion-div>\s*\n\s*<\/motion-div>\s*\n\s*<div class="footer">6/,
    `<div class="concept-box"><strong>${c.productName}</strong><br/><br/>${concept}<strong>欲しい理由:</strong> 競合にない体験が3秒で伝わる。</motion-div>
    </motion-div>
    <div class="footer">6`
  );

  h = h.replace(
    /<section class="slide">\s*<h2>6\. 勝てる商品コンセプト[\s\S]*?<div class="footer">7<\/div>\s*<\/section>/,
    `<section class="slide">
    <h2>6. 勝てる商品コンセプト（具体案）</h2>
    <div><span class="badge">${c.productName}</span><span class="badge">${c.heroValue}</span></motion-div>
    <table><thead><tr><th>領域</th><th>画期的提案</th><th>潰す不満</th></tr></thead><tbody>${tr(c.specs)}</tbody></table>
    <div class="callout"><strong>コピー:</strong> ${c.copy}</motion-div>
    <div class="footer">7</motion-div>
  </section>`
  );

  h = h.replace(
    /<section class="slide">\s*<h2>7\. SKU・価格[\s\S]*?<div class="footer">8<\/div>\s*<\/section>/,
    `<section class="slide">
    <h2>7. SKU・価格・収益設計</h2>
    <table><thead><tr><th>SKU</th><th>価格帯</th><th>役割</th><th>KPI</th></tr></thead><tbody>${tr(c.sku)}</tbody></table>
    <div class="two-col">
      <div class="kpi"><h3>LP訴求</h3><ul>${c.lpHooks.map((x) => `<li>${x}</li>`).join("")}</ul></motion-div>
      <div class="kpi"><h3>低評価予防</h3><ul>${c.prevention.map((x) => `<li>${x}</li>`).join("")}</ul></motion-div>
    </motion-div>
    <div class="footer">8</motion-div>
  </section>`
  );

  return h.split("motion-div").join("div");
}

for (const cat of Object.keys(content)) {
  if (cat === "キッチンワゴン") continue;
  const folder = path.join(AMZOM, cat);
  const htmlPath = path.join(folder, "presentation.html");
  if (!fs.existsSync(htmlPath)) continue;
  let html = fs.readFileSync(htmlPath, "utf8");
  html = patch(cat, content[cat], html);
  html = html.replace(/motion-div/g, "div");
  fs.writeFileSync(htmlPath, html, "utf8");
  const pdf = path.join(folder, `${cat}_プレゼン資料.pdf`);
  const uri = "file:///" + htmlPath.replace(/\\/g, "/");
  if (fs.existsSync(EDGE)) {
    execFileSync(EDGE, ["--headless", "--disable-gpu", "--no-pdf-header-footer", `--print-to-pdf=${pdf}`, uri], { stdio: "pipe" });
  }
  console.log("OK", cat);
}
