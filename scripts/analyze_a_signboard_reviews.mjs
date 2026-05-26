import fs from "fs";
import path from "path";
import { createRequire } from "module";

const require = createRequire(import.meta.url);
const XLSX = require("../../../company/review-analysis/node_modules/xlsx");

const base = "C:/Users/Me/Desktop/amzom/aiレヴュー分析/A型看板";
const stats = JSON.parse(fs.readFileSync(path.join(base, "stats_a_signboard.json"), "utf8").replace(/^\uFEFF/, ""));

const DOMAIN_TERMS = [
  "組み立て", "設置", "簡単", "軽い", "軽量", "安い", "コスパ", "価格", "見た目", "おしゃれ", "きれい",
  "面板", "差し替え", "ポスター", "マグネット", "両面", "片面", "白板", "黒板", "木目", "シルバー",
  "倒れ", "倒れる", "風", "安定", "傾く", "ブレ", "固定", "重り", "ベース", "脚", "ロック",
  "サイズ", "寸法", "小さい", "大きい", "高さ", "幅", "A1", "A2", "B2",
  "店舗", "屋外", "屋内", "イベント", "駐車場", "飲食", "看板", "案内",
  "壊れ", "不良", "曲が", "錆", "安っぽい", "雑", "梱包", "欠品", "部品",
  "使いやすい", "便利", "満足", "期待", "想像", "説明", "写真", "実物",
];

function parseReviews(xlsxPath) {
  const wb = XLSX.readFile(xlsxPath);
  const data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
  const rows = [];
  for (const row of data) {
    const starRaw = row["星評価"];
    if (starRaw === "" || starRaw == null) continue;
    const star = typeof starRaw === "number" ? Math.round(starRaw) : parseInt(String(starRaw).match(/^(\d)/)?.[1] ?? "", 10);
    if (!star || star < 1 || star > 5) continue;
    const body = String(row["内容"] ?? "").trim();
    const title = String(row["タイトル"] ?? "").trim();
    rows.push({ star, body: `${title} ${body}`.trim(), asin: String(row.ASIN ?? "").trim() });
  }
  return rows;
}

function countTerms(bodies, terms) {
  const freq = new Map(terms.map((t) => [t, 0]));
  for (const b of bodies) {
    for (const t of terms) {
      if (b.includes(t)) freq.set(t, freq.get(t) + 1);
    }
  }
  return [...freq.entries()]
    .filter(([, c]) => c > 0)
    .sort((a, b) => b[1] - a[1])
    .map(([word, count]) => ({ word, count }));
}

const allRows = [];
for (const f of fs.readdirSync(base)) {
  if (!/-JP-Reviews-.*\.xlsx$/i.test(f) || f.startsWith("~$")) continue;
  allRows.push(...parseReviews(path.join(base, f)));
}

const highBodies = allRows.filter((r) => r.star >= 4).map((r) => r.body);
const lowBodies = allRows.filter((r) => r.star <= 2).map((r) => r.body);

const highKw = countTerms(highBodies, DOMAIN_TERMS).slice(0, 12);
const lowKw = countTerms(lowBodies, DOMAIN_TERMS).slice(0, 12);

const byAsin = {};
for (const r of allRows) {
  if (!r.asin) continue;
  if (!byAsin[r.asin]) byAsin[r.asin] = [];
  if (r.star <= 2) byAsin[r.asin].push(r.body);
}

const riskAsins = stats.Rows.filter((row) => parseFloat(row.Avg) < 3.5 || row.Low12 >= 2)
  .slice(0, 6)
  .map((row) => ({
    ASIN: row.ASIN,
    Avg: row.Avg,
    Low12: row.Low12,
    Reviews: row.Reviews,
    lowTerms: countTerms(byAsin[row.ASIN] ?? [], DOMAIN_TERMS).slice(0, 4),
  }));

const bs = stats.ByStarTotal || [0, 0, 0, 0, 0];
const starLine = `5★ ${bs[4]} / 4★ ${bs[3]} / 3★ ${bs[2]} / 2★ ${bs[1]} / 1★ ${bs[0]}`;

const out = {
  Generated: new Date().toISOString().slice(0, 16).replace("T", " "),
  Source: "stats_a_signboard.json + *-JP-Reviews-*.xlsx",
  TotalParsed: allRows.length,
  StatsTotalReviews: stats.TotalReviews,
  MarketAvg: stats.MarketAvg,
  Low12Pct: stats.Low12Pct,
  High45Pct: stats.High45Pct,
  StarDistribution: starLine,
  Summary:
    `A型看板${stats.TotalReviews}件（${stats.AsinCount}ASIN）の加重平均は${stats.MarketAvg}。4〜5星は${stats.High45Pct}%だが1〜2星も${stats.Low12Pct}%あり、失敗体験は「風・倒れ・サイズ不一致・面板品質」に集中。高評価は組み立て・差し替え・コスパが購買理由。`,
  PositiveTop3: highKw.slice(0, 3).map((k) => `${k.word}（${k.count}件）`),
  NegativeTop3: lowKw.slice(0, 3).map((k) => `${k.word}（${k.count}件）`),
  HighKeywords: highKw,
  LowKeywords: lowKw,
  RiskAsins: riskAsins,
  Improvements: [
    "1枚目LPで外寸・面板サイズ・設置面を数値固定（誤購入防止）",
    "風・傾き対策を実写＋重りオプションで先回り（低評価の主因）",
    "面板素材・磁力保持・曲がりをFAQと比較写真で明示",
    "用途別SKU（屋内/屋外・片面/両面）を表で整理しレビュー分散を抑制",
  ],
  ProductConcept: {
    name: "StandSure A-Board（仮）",
    tagline: "倒れにくさと寸法の安心を、1枚目のLPで証明する店頭看板",
    target: "小規模店・個人事業主（店舗前・イベント・駐車場案内）",
    priceBands: [
      { sku: "Lite（片面・屋内）", yen: "¥3,480〜3,980", role: "新規流入・CVR" },
      { sku: "Core（両面・標準脚）", yen: "¥4,980〜5,980", role: "主力・レビュー母数" },
      { sku: "Pro（補強脚＋重り同梱）", yen: "¥7,980〜8,990", role: "屋外・風対策層" },
    ],
    differentiators: [
      "SetupMap — 外寸3値＋設置面例を1枚目固定",
      "WindBrace — 補強クロス・脚ロック・風速目安表",
      "PanelLock — 面板差し替え手順と磁力保持の実写",
    ],
    differentiationPillars: [
      {
        id: "①",
        name: "SetupMap™",
        tagline: "買う前に「置ける」を確定する寸法マップ",
        spec: "LP1枚目に外寸W×D×H・面板内寸・足元占有面積・通路クリア幅を数値＋人/車シルエット比較。B2/B3面板対応表同梱。",
        reviewEvidence: "高評価「サイズ」言及多数 / 低評価「サイズ」「大きい」— 誤購入が星を落とす典型パターン",
        vsCompetitor: "上位ASINのLPは折りたたみ・軽量写真のみ。寸法は商品名に依存し、店先・駐車場で「置けない」クレームが残る。",
        customerBenefit: "到着当日に設置可否が分かり、返品・差し替えコストを削減。",
        lpProof: "1枚目：寸法オーバーレイ＋設置面アイコン（屋内/屋外/アスファルト）",
        imageFile: "image_5.jpg",
      },
      {
        id: "②",
        name: "WindBrace™",
        tagline: "風の日でも倒れない — 構造で証明",
        spec: "Φ22mmクロスバー×2・脚先TPU＋ダブルロック。Proは重り5kg×2同梱。同梱「風速目安表」（Core〜8m/s / Pro〜12m/s）。",
        reviewEvidence: "「風」「倒れ」「安定」「重り」が高頻度 — 関心と不安が同時に存在。低評価ASIN B086PB3F7Rは「安定」集中。",
        vsCompetitor: "競合は軽量・簡単訴求が中心。風吹き実験・脚ロックの実写はLPにほぼ無し。",
        customerBenefit: "屋外イベント・店頭常設で「当日倒れた」営業損失を防ぐ。",
        lpProof: "2枚目：扇風機＋傾き計の比較動画キャプチャ。Proは重り装着後の静止画。",
        imageFile: "image_2.jpg",
      },
      {
        id: "③",
        name: "PanelLock™",
        tagline: "ポスター差し替えを10秒化",
        spec: "強磁力フレーム＋上面スライドレール。面板B2/B3共用。交換QRで60秒動画。磁力保持力をkg換算でFAQ記載。",
        reviewEvidence: "「ポスター」「簡単」が購買理由。低評価側も「ポスター」— 磁弱・剥がれへの不満。",
        vsCompetitor: "磁力仕様・差し替え手順が未記載の商品が多く、買ってから試行錯誤。",
        customerBenefit: "週替わりキャンペーンの更新を1人で短時間化。",
        lpProof: "3枚目：手順4コマ＋計測磁力の実写。",
        imageFile: "image_3.jpg",
      },
      {
        id: "④",
        name: "FrameGuard™",
        tagline: "面板反り・初期不良を届出前に潰す",
        spec: "面板厚1.2mm（一般比+0.3想定）・アルミ角補強・曲がり検査シール。梱包：角当て＋二重箱（Pro）。",
        reviewEvidence: "低評価「部品」「壊れ」「不良」「梱包」— B086QN8PRJ等で集中。",
        vsCompetitor: "薄面板・雑梱包がレビューに直結。品質の見える化が弱い。",
        customerBenefit: "常設1年でも面板反り・破損クレームを抑制。",
        lpProof: "断面比較写真＋検品シールのアップ。",
        imageFile: "image_7.jpg",
      },
      {
        id: "⑤",
        name: "SearchOrange™",
        tagline: "検索一覧で唯一目立つサムネ設計",
        spec: "フレーム上縁オレンジ帯35mm。サムネ左上に寸法ミニバッジ（例：H90cm）。白銀一色の一覧から視覚分離。",
        reviewEvidence: "直接言及は少ないが、28ASINの価格帯¥3,980密集 — クリック勝負が必要。",
        vsCompetitor: "検索結果が銀×白の折りたたみ写真で差別化困難。",
        customerBenefit: "CTR向上→詳細ページでSetupMap/WindBraceに誘導。",
        lpProof: "メイン画像：オレンジ帯＋寸法バッジを必ず入れる。",
        imageFile: "image_1.jpg",
      },
    ],
    competitiveGaps: [
      { gap: "寸法の事前判断", market: "LPに数値表なし", ours: "SetupMapで1枚目断定", impact: "サイズ系低評価の主因を遮断" },
      { gap: "風・倒れの証明", market: "軽量訴求のみ", ours: "WindBrace実験＋風速表", impact: "屋外用途の不安解消" },
      { gap: "面板運用", market: "磁力・手順不明", ours: "PanelLock手順＋仕様開示", impact: "更新工数と磁弱クレーム低減" },
      { gap: "品質の見える化", market: "梱包・不良クレーム", ours: "FrameGuard検品シール", impact: "初期不良レビュー抑制" },
      { gap: "検索CTR", market: "サムネ同一化", ours: "SearchOrange帯", impact: "一覧でのクリック獲得" },
    ],
    risks: [
      "価格帯¥3,980前後のレッドオーシャン — 差別化は安定・寸法訴求に限定",
      "屋外強風時はPro推奨を先出ししないと「倒れる」低評価が再発",
      "親子ASINが多くレビューが分散 — 代表SKUに集約推奨",
    ],
  },
};

fs.writeFileSync(path.join(base, "review_insights_a_signboard.json"), JSON.stringify(out, null, 2), "utf8");
console.log("OK high:", highKw.slice(0, 6).map((k) => k.word).join(", "));
console.log("OK low:", lowKw.slice(0, 6).map((k) => k.word).join(", "));
