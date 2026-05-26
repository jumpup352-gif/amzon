import fs from "fs";
import path from "path";
import { execFileSync } from "child_process";
import { fileURLToPath } from "url";

const scriptDir = path.dirname(fileURLToPath(import.meta.url));
const content = JSON.parse(fs.readFileSync(path.join(scriptDir, "breakthrough_content.json"), "utf8"));
const AMZOM = "C:/Users/Me/Desktop/amzom/aiレヴュー分析";
const EDGE = [
  "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
  "C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe",
];

function tr(rows) {
  return rows.map((r) => `<tr>${r.map((c) => `<td>${c}</td>`).join("")}</tr>`).join("\n");
}

function patchKitchen(html, c) {
  const concept = c.concept.map(([t, d]) => `<strong>${t}</strong><br/>・${d}<br/><br/>`).join("");

  let h = html
    .replace(
      "<p>Amazonレビュー分析に基づく、次期キッチンワゴン開発戦略</p>",
      "<p>レビュー254件から導いた、<strong>「これ欲しい」</strong>を生む画期的商品案</p>"
    )
    .replace(
      '<p class="muted">対象データ: 254レビュー（1ASIN、aiレヴュー分析\\キッチンワゴン 内全 xlsx、2026-05-15集計）</p>',
      '<p class="muted">CookRoute HUB（クックルート・ハブ）· コンセプト刷新版 · 2026-05-15</p>'
    )
    .replace(
      '<div class="card"><div class="label">5つ星比率</motion-div><div class="value">39.4%</div></div>',
      '<div class="card"><div class="label">加重平均</div><div class="value">3.64</div></div>'
    );

  // fix botched replace above - use exact strings from file
  h = html
    .replace(
      "<p>Amazonレビュー分析に基づく、次期キッチンワゴン開発戦略</p>",
      "<p>レビュー254件から導いた、<strong>「これ欲しい」</strong>を生む画期的商品案</p>"
    )
    .replace(
      '<p class="muted">対象データ: 254レビュー（1ASIN、aiレヴュー分析\\キッチンワゴン 内全 xlsx、2026-05-15集計）</p>',
      '<p class="muted">CookRoute HUB（クックルート・ハブ）· コンセプト刷新版 · 2026-05-15</p>'
    );

  const gridOld = `    <div class="grid-4">
      <div class="card"><div class="label">5つ星比率</div><div class="value">39.4%</motion-div></div>
      <div class="card"><div class="label">4つ星以上比率</div><div class="value">62.6%</motion-div></div>
      <div class="card"><div class="label">低評価（1-2★）</div><div class="value">23.2%</motion-div></div>
      <div class="card"><motion-div class="label">最大価値</div><div class="value" style="font-size:20px;">（要追加収集）</div></motion-div>
    </motion-div>`;

  return h;
}
