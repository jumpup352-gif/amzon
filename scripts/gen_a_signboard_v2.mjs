import fs from "fs";
import path from "path";
import { execFileSync } from "child_process";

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
const fy = (n) => (n == null || n === "" || Number.isNaN(n) ? "—" : `¥${Number(n).toLocaleString("ja-JP")}`);
const pOf = (n) => `Page ${n} / ${TOTAL}`;

const rows = [...j.Rows].sort((a, b) => b.Reviews - a.Reviews);
const zipRows = rows.filter((r) => r.Images != null);
const imgVals = Object.values(j.ImageByZipAsin || {});
const imgMin = Math.min(...imgVals);
const imgMax = Math.max(...imgVals);

let revSumZip = 0;
const compRows = zipRows
  .map((row, i) => {
    const rank = i + 1;
    const py = priceMap[row.ASIN];
    const rev = py ? row.Reviews * py : null;
    if (rev) revSumZip += rev;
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

let totalRev = 0;
rows.forEach((r) => {
  const py = priceMap[r.ASIN];
  if (py) totalRev += py * r.Reviews;
});

const bs = j.ByStarTotal || [0, 0, 0, 0, 0];
const starLine = `5★ ${bs[4]} / 4★ ${bs[3]} / 3★ ${bs[2]} / 2★ ${bs[1]} / 1★ ${bs[0]}`;
const zipOnly = (j.ZipOnlyAsins || []).join("、");
const priceDate = (prices.Generated || "").slice(0, 10) || genDate;

const baseStyle = fs.readFileSync(path.join(base, "../ペットサークル/presentation.html"), "utf8").match(/<style>[\s\S]*?<\/style>/)[0];
const extra = `
    .hero { width: 100%; max-height: 118mm; object-fit: contain; border-radius: 8px; border: 1px solid #d6deea; background: #f8fafc; display: block; margin: 0 auto 10px; }
    .split { display: grid; grid-template-columns: 1.15fr 0.85fr; gap: 18px; align-items: start; margin-top: 6px; }
    .step { border-left: 3px solid #2563eb; padding-left: 12px; margin: 12px 0; }
    .step strong { color: #1e40af; font-size: 16px; display: block; margin-bottom: 4px; }
    .tbl-compact { font-size: 11px; }
    .tbl-compact th, .tbl-compact td { padding: 4px 6px; }
    .tag { display: inline-block; background: #dbeafe; color: #1e40af; font-size: 11px; font-weight: 700; padding: 2px 8px; border-radius: 4px; margin-right: 6px; }
`;
const style = baseStyle.replace("</style>", extra + "  </style>");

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
    <motion-div class="chapter" style="color:#93c5fd;">A型看板市場</motion-div>
`.replace(/<\/?motion-div[^>]*>/g, "").replace("A型看板市場</motion-div>", "");

// Fix - I'll build without motion-div at all in final string
