import fs from "fs";
import path from "path";
import { createRequire } from "module";
const require = createRequire(import.meta.url);
const XLSX = require("../../../company/review-analysis/node_modules/xlsx");

const base = "C:/Users/Me/Desktop/amzom/aiレヴュー分析";

function starOf(row) {
  const v = row["星評価"];
  if (v === "" || v == null) return null;
  const n = typeof v === "number" ? v : parseInt(String(v).match(/\d/)?.[0] || "", 10);
  return Number.isFinite(n) ? n : null;
}

function bodyOf(row) {
  return String(row["内容"] || row["レビュー本文"] || row["本文"] || "");
}

function analyze(dir) {
  const files = [];
  (function walk(d) {
    for (const e of fs.readdirSync(d, { withFileTypes: true })) {
      const p = path.join(d, e.name);
      if (e.isDirectory()) walk(p);
      else if (/-JP-Reviews-.*\.xlsx$/i.test(e.name) && !e.name.startsWith("~$")) files.push(p);
    }
  })(dir);

  const freqH = new Map(),
    freqL = new Map();
  let total = 0,
    low = 0,
    high = 0;
  const lowS = [],
    highS = [];

  for (const f of files) {
    const data = XLSX.utils.sheet_to_json(XLSX.readFile(f).Sheets[XLSX.readFile(f).SheetNames[0]], { defval: "" });
    for (const row of data) {
      const star = starOf(row);
      if (star == null) continue;
      total++;
      const body = bodyOf(row);
      const map = star <= 2 ? freqL : star >= 4 ? freqH : null;
      if (star <= 2) low++;
      if (star >= 4) high++;
      if (map) {
        for (const t of body.match(/[\u4e00-\u9fff\u3040-\u30ff]{2,8}/g) || []) {
          map.set(t, (map.get(t) || 0) + 1);
        }
        if (star <= 2 && body) lowS.push(body.slice(0, 120));
        if (star >= 4 && body) highS.push(body.slice(0, 120));
      }
    }
  }
  const top = (m) =>
    [...m.entries()]
      .sort((a, b) => b[1] - a[1])
      .slice(0, 15)
      .map(([w, c]) => `${w}(${c})`)
      .join(", ");

  return { total, low, high, topH: top(freqH), topL: top(freqL), lowS: lowS.slice(0, 5), highS: highS.slice(0, 5) };
}

const cats = ["キッチンワゴン", "チェーンブロック", "フローリング", "フードップロセッサー", "手すり", "高所作業台"];
for (const c of cats) {
  const r = analyze(path.join(base, c));
  console.log("\n###", c);
  console.log(JSON.stringify(r, null, 2));
}
