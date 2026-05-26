import fs from "fs";
import path from "path";
import { execFileSync } from "child_process";
import { fileURLToPath } from "url";

const dir = path.dirname(fileURLToPath(import.meta.url));
const content = JSON.parse(fs.readFileSync(path.join(dir, "breakthrough_content.json"), "utf8"));
const AMZOM = "C:/Users/Me/Desktop/amzom/aiレヴュー分析";
const EDGE = "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe";

for (const cat of Object.keys(content)) {
  if (cat === "キッチンワゴン") continue;
  const f = path.join(AMZOM, cat, "presentation.html");
  if (!fs.existsSync(f)) continue;
  const x = content[cat];
  let h = fs.readFileSync(f, "utf8");
  if (!h.includes("セットアップ明確化 / 低評価FAQ")) {
    console.log("skip", cat);
    continue;
  }
  const concept = x.concept.map(([t, d]) => `<strong>${t}</strong><br/>・${d}<br/><br/>`).join("");
  h = h.replace(
    /<h2>5\. コンセプトアート[\s\S]*?<div class="footer">6<\/div>\s*<\/section>/,
    `<h2>5. コンセプトアート（機能統合イメージ）</h2>
    <p class="muted"><strong>${x.productName}</strong> — ${x.copy}</p>
    <div class="img-grid-2">
      <div class="photo-card"><img src="lp_concept_main/image_1.jpg" alt="concept" /><div class="photo-cap">機能オーバーレイ想定</div></div>
      <div class="concept-box"><strong>${x.productName}</strong><br/><br/>${concept}</div>
    </div>
    <div class="callout callout-ok"><strong>欲しい:</strong> ${x.copy}</div>
    <div class="footer">6</div>
  </section>`
  );
  h = h.replace(/div/g, "div");
  fs.writeFileSync(f, h);
  const pdf = path.join(AMZOM, cat, `${cat}_プレゼン資料.pdf`);
  if (fs.existsSync(EDGE)) {
    execFileSync(EDGE, ["--headless", "--disable-gpu", "--no-pdf-header-footer", `--print-to-pdf=${pdf}`, "file:///" + f.replace(/\\/g, "/")], { stdio: "pipe" });
  }
  console.log("fixed", cat);
}
