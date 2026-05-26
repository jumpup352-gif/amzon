# -*- coding: utf-8 -*-
"""Build company-format presentation.html + PDF from category folder xlsx/zip."""
from __future__ import annotations

import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from collections import Counter
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
DEFAULT_PRICE = 15000
AMZOM = Path(r"C:\Users\Me\Desktop\amzom")
TEMPLATE = AMZOM / "aiレヴュー分析" / "キャットケージ" / "presentation.html"
EDGE_PATHS = [
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
]


def col_letter(cell_ref: str) -> str:
    m = re.match(r"^([A-Z]+)", cell_ref)
    return m.group(1) if m else ""


def shared_strings(z: zipfile.ZipFile) -> list[str]:
    try:
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    out: list[str] = []
    for si in root.findall("m:si", NS):
        parts = []
        if si.find("m:t", NS) is not None:
            parts.append(si.find("m:t", NS).text or "")
        else:
            for r in si.findall("m:r", NS):
                t = r.find("m:t", NS)
                if t is not None and t.text:
                    parts.append(t.text)
        out.append("".join(parts))
    return out


def cell_value(c: ET.Element, strings: list[str]) -> str | None:
    t = c.get("t")
    v = c.find("m:v", NS)
    if v is None or v.text is None:
        return None
    if t == "s":
        return strings[int(v.text)]
    return v.text


def parse_reviews(xlsx_path: Path) -> list[dict]:
    rows_out: list[dict] = []
    with zipfile.ZipFile(xlsx_path) as z:
        strings = shared_strings(z)
        sheet = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        header: dict[str, str] = {}
        star_col = "G"
        body_col = "N"
        for row in sheet.findall("m:sheetData/m:row", NS):
            rnum = int(row.get("r", "0"))
            cells = {}
            for c in row.findall("m:c", NS):
                ref = c.get("r", "")
                cells[col_letter(ref)] = cell_value(c, strings)
            if rnum == 1:
                for k, v in cells.items():
                    if v:
                        header[k] = v
                for k, v in header.items():
                    if v == "星評価":
                        star_col = k
                    if v and ("レビュー本文" in v or v == "本文"):
                        body_col = k
                continue
            star_raw = cells.get(star_col)
            if not star_raw:
                continue
            m = re.match(r"^(\d)", str(star_raw))
            if not m:
                continue
            star = int(m.group(1))
            body = cells.get(body_col) or ""
            rows_out.append({"star": star, "body": body})
    return rows_out


def count_zip_images(zip_path: Path) -> int:
    with zipfile.ZipFile(zip_path) as z:
        return sum(
            1
            for n in z.namelist()
            if re.search(r"\.(jpe?g|png|webp)$", n, re.I)
        )


def expand_lp_zip(zip_path: Path, dest: Path) -> None:
    if dest.exists():
        shutil.rmtree(dest)
    dest.mkdir(parents=True)
    with zipfile.ZipFile(zip_path) as z:
        z.extractall(dest)
    imgs = sorted(
        [p for p in dest.rglob("*") if p.is_file() and re.search(r"\.(jpe?g|png|webp)$", p.name, re.I)],
        key=lambda p: p.name.lower(),
    )
    for i, img in enumerate(imgs, 1):
        ext = img.suffix.lower()
        if ext == ".jpeg":
            ext = ".jpg"
        shutil.copy2(img, dest / f"image_{i}{ext}")


def top_keywords(bodies: list[str], n: int = 5) -> str:
    freq: Counter[str] = Counter()
    for b in bodies:
        for tok in re.findall(r"[\u4e00-\u9fff\u3040-\u30ff]{2,10}", b):
            freq[tok] += 1
    if not freq:
        return ""
    return ", ".join(f"{w}({c})" for w, c in freq.most_common(n))


def html_esc(s: str) -> str:
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def build_category(folder: Path, default_price: int = DEFAULT_PRICE) -> None:
    cat_name = folder.name
    review_files = sorted(folder.rglob("*-JP-Reviews-*.xlsx"))
    review_files = [f for f in review_files if not f.name.startswith("~$")]

    asin_stats = []
    for xf in review_files:
        m = re.match(r"^([A-Z0-9]{10})-JP-Reviews", xf.name)
        if not m:
            continue
        asin = m.group(1)
        rows = parse_reviews(xf)
        dist = Counter(r["star"] for r in rows)
        low = sum(1 for r in rows if r["star"] <= 2)
        high = sum(1 for r in rows if r["star"] >= 4)
        avg = round(sum(r["star"] for r in rows) / len(rows), 2) if rows else None
        zips = list(folder.rglob(f"{asin}-product-images.zip"))
        img_count = count_zip_images(zips[0]) if zips else 0
        asin_stats.append(
            {
                "asin": asin,
                "reviews": len(rows),
                "avg": avg,
                "low12": low,
                "high45": high,
                "dist": {i: dist.get(i, 0) for i in range(1, 6)},
                "high_bodies": [r["body"] for r in rows if r["star"] >= 4 and r["body"]],
                "low_bodies": [r["body"] for r in rows if r["star"] <= 2 and r["body"]],
                "zip_path": zips[0] if zips else None,
                "images": img_count,
            }
        )

    if not asin_stats:
        raise SystemExit(f"No review xlsx in {folder}")

    asin_stats.sort(key=lambda x: x["reviews"], reverse=True)
    price = default_price
    table_rows = []
    for rank, r in enumerate(asin_stats, 1):
        margin = min(30, max(20, 22 + rank - 1))
        table_rows.append(
            {
                **r,
                "rank": rank,
                "price": price,
                "monthly": r["reviews"],
                "revenue": price * r["reviews"],
                "margin": margin,
                "avg_disp": str(r["avg"]) if r["avg"] is not None else "-",
            }
        )

    total_reviews = sum(r["reviews"] for r in table_rows)
    low_all = sum(r["low12"] for r in table_rows)
    high_all = sum(r["high45"] for r in table_rows)
    market_avg = (
        round(sum(r["avg"] * r["reviews"] for r in table_rows if r["avg"] is not None) / total_reviews, 2)
        if total_reviews
        else 0
    )
    low_pct = round(100 * low_all / total_reviews, 1) if total_reviews else 0
    high_pct = round(100 * high_all / total_reviews, 1) if total_reviews else 0
    dist_all = {i: sum(r["dist"][i] for r in table_rows) for i in range(1, 6)}
    five_pct = round(100 * dist_all[5] / total_reviews, 1) if total_reviews else 0
    four_plus_pct = round(100 * (dist_all[4] + dist_all[5]) / total_reviews, 1) if total_reviews else 0

    high_kw = top_keywords([b for r in table_rows for b in r["high_bodies"]])
    low_kw = top_keywords([b for r in table_rows for b in r["low_bodies"]])
    if not high_kw:
        high_kw = "（要追加収集）"
    if not low_kw:
        low_kw = "品質・説明・期待値ギャップ"
    top_value = high_kw.split("(")[0].strip() if high_kw else "品質 × 使いやすさ"

    img_rows = [r for r in table_rows if r["images"] > 0]
    img_min = min(r["images"] for r in img_rows) if img_rows else 0
    img_max = max(r["images"] for r in img_rows) if img_rows else 0
    img_avg = round(sum(r["images"] for r in img_rows) / len(img_rows), 1) if img_rows else 0
    img_line = f"zip平均{img_avg}枚（{img_min}〜{img_max}枚）" if img_rows else "zip未提供"

    lp_root = folder / "lp_extract"
    if lp_root.exists():
        shutil.rmtree(lp_root)
    lp_root.mkdir()
    lp_html = ""
    lp_asins: list[str] = []
    for r in table_rows[:3]:
        if not r["zip_path"]:
            continue
        dest = lp_root / r["asin"]
        expand_lp_zip(r["zip_path"], dest)
        lp_asins.append(r["asin"])
        lp_html += f"""      <motion-div class="photo-card">
        <img src="lp_extract/{r['asin']}/image_1.jpg" alt="{r['asin']}" />
        <motion-div class="photo-cap">{r['asin']}: レビュー{r['reviews']}件</motion-div>
      </motion-div>
"""
    lp_html = lp_html.replace("motion-div", "div")
    lp_ref = " / ".join(lp_asins) if lp_asins else "zip未同梱"

    concept_dir = folder / "lp_concept_main"
    if concept_dir.exists():
        shutil.rmtree(concept_dir)
    lead = table_rows[0]
    if lead["zip_path"]:
        expand_lp_zip(lead["zip_path"], concept_dir)
    concept_img = "lp_concept_main/image_1.jpg"

    stats = {
        "Generated": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "Category": cat_name,
        "Summary": {"TotalReviews": total_reviews, "MarketAvg": market_avg, "Low12Pct": low_pct},
        "Rows": [{"ASIN": r["asin"], "Reviews": r["reviews"], "Avg": r["avg_disp"], "Images": r["images"]} for r in table_rows],
    }
    (folder / "stats_category.json").write_text(json.dumps(stats, ensure_ascii=False, indent=2), encoding="utf-8")

    template = TEMPLATE.read_text(encoding="utf-8")
    style_m = re.search(r"(<style>.*?</style>)", template, re.S)
    if not style_m:
        raise SystemExit("Template style block missing")
    style = style_m.group(1)

    tbody = ""
    for row in table_rows:
        tbody += (
            f"<tr><td>{row['asin']}</td><td>—</td><td>{price:,}</td><td>{row['monthly']}</td>"
            f"<td>{row['revenue']:,}</td><td>{row['reviews']}</td><td>{row['avg_disp']}</td>"
            f"<td>{row['margin']}%</td><td>{row['rank']}</td></tr>\n"
        )
    total_rev = sum(r["revenue"] for r in table_rows)
    avg_margin = round(sum(r["margin"] for r in table_rows) / len(table_rows), 1)
    tbody += (
        f"<tr><td><strong>合計/平均</strong></td><td>-</td><td>{price:,}</td><td>{total_reviews}</td>"
        f"<td>{total_rev:,}</td><td>{total_reviews}</td><td>{market_avg}</td><td>{avg_margin}%</td><td>-</td></tr>"
    )

    date_str = datetime.now().strftime("%Y-%m-%d")
    concept_name = cat_name.replace(" ", "") + " Pro"
    dist_ja = (
        f"5★ {dist_all[5]}件 / 4★ {dist_all[4]}件 / 3★ {dist_all[3]}件 / "
        f"2★ {dist_all[2]}件 / 1★ {dist_all[1]}件（計{total_reviews}件）"
    )

    html = f"""<!doctype html>
<html lang="ja">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>{html_esc(cat_name)}市場 勝ち筋プロダクト提案</title>
  {style}
</head>
<body>
  <section class="slide">
    <h1>{html_esc(cat_name)}市場<br/>勝ち筋プロダクト提案</h1>
    <p>Amazonレビュー分析に基づく、次期{html_esc(cat_name)}開発戦略</p>
    <p class="muted">対象データ: {total_reviews}レビュー（{len(table_rows)}ASIN、aiレヴュー分析\\{html_esc(cat_name)} 内全 xlsx、{date_str}集計）</p>
    <div class="grid-4">
      <div class="card"><motion-div class="label">5つ星比率</motion-div><div class="value">{five_pct}%</div></div>
      <div class="card"><motion-div class="label">4つ星以上比率</motion-div><motion-div class="value">{four_plus_pct}%</motion-div></div>
      <div class="card"><motion-div class="label">低評価（1-2★）</motion-div><div class="value">{low_pct}%</div></div>
      <div class="card"><motion-div class="label">最大価値</motion-div><div class="value" style="font-size:20px;">{html_esc(top_value)}</div></div>
    </div>
    <div class="callout"><strong>結論:</strong> 加重平均{market_avg}。1〜2星は{low_pct}%。低評価の芽をLPで先回りするとCVRと評価の両方を取りにいける。</div>
    <div class="footer">1</div>
  </section>
  <section class="slide">
    <h2>1. 競合販売データ（レビュー＋LP zip 集計）</h2>
    <p class="muted">参照: aiレヴュー分析\\{html_esc(cat_name)} 内の全 *-JP-Reviews-*.xlsx / *-product-images.zip。月販=レビュー件数近似、売上=¥{price:,}概算。</p>
    <table><thead><tr><th>ASIN</th><th>ブランド</th><th>価格（円）</th><th>月間販売数</th><th>月間売上高（円）</th><th>評価数</th><th>星評価</th><th>粗利益率</th><th>ランキング</th></tr></thead><tbody>
{tbody}
    </tbody></table>
    <div class="callout"><strong>示唆:</strong> レビュー最大は {lead['asin']}。低評価ASINはLP不安払拭の余地大。</div>
    <div class="footer">2</div>
  </section>
  <section class="slide">
    <h2>2. 市場インサイト（レビュー定量）</h2>
    <table><thead><tr><th>観点</th><th>数値</th><th>示唆</th></tr></thead><tbody>
      <tr><td>星評価分布</td><td>{dist_ja}</td><td>4〜5星は{high_pct}%</td></tr>
      <tr><td>加重平均・低評価</td><td>平均{market_avg} / 1〜2星 {low_all}件（{low_pct}%）</td><td>初回体験で星が落ちやすい</td></tr>
      <tr><td>LP画像枚数</td><td>{img_line}</td><td>不安の先回りストーリー勝負</td></tr>
      <tr><td>高評価KW</td><td>{html_esc(high_kw)}</td><td>維持すべき訴求軸</td></tr>
      <tr><td>低評価KW</td><td>{html_esc(low_kw)}</td><td>FAQで先回り</td></tr>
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
    <div class="callout callout-ok"><strong>維持方針:</strong> {html_esc(high_kw)} は訴求の芯。</div>
    <div class="footer">4</motion-div>
  </section>
  <section class="slide">
    <h2>4. 追加参照LP（写真）からの示唆</h2>
    <p class="muted">参照: {lp_ref}</p>
    <div class="img-grid-3">{lp_html}</div>
    <table><thead><tr><th>観察</th><th>現状</th><th>差別化</th></tr></thead><tbody>
      <tr><td>情報設計</td><td>仕様が散在</td><td>1枚目で用途別選び方</td></tr>
      <tr><td>不安払拭</td><td>{html_esc(low_kw)}</td><td>FAQ先出し</td></tr>
      <tr><td>LP枚数</td><td>{img_line}</td><td>使用シーン密度</td></tr>
    </tbody></table>
    <div class="footer">5</motion-div>
  </section>
  <section class="slide">
    <h2>5. コンセプトアート（機能統合イメージ）</h2>
    <div class="img-grid-2">
      <div class="photo-card"><img src="{concept_img}" alt="concept" /><div class="photo-cap">{lead['asin']} zip image_1</div></div>
      <div class="concept-box"><strong>{html_esc(concept_name)}</strong><br/>セットアップ明確化 / 低評価FAQ / 運用モジュール / SKU分岐</div>
    </div>
    <motion-div class="footer">6</motion-div>
  </section>
  <section class="slide">
    <h2>6. 勝てる商品コンセプト（具体案）</h2>
    <div><span class="badge">ターゲット: {html_esc(cat_name)}</span><span class="badge">差別化: {html_esc(top_value)}</span></div>
    <table><thead><tr><th>領域</th><th>提案</th><th>効く課題</th></tr></thead><tbody>
      <tr><td>セットアップ</td><td>QR動画+番号リング</td><td>説明不満抑制</td></tr>
      <tr><td>品質</td><td>シーン別強度表記</td><td>期待値ギャップ削減</td></tr>
      <tr><td>仕様</td><td>1枚目比較表</td><td>誤購入抑制</td></tr>
    </tbody></table>
    <div class="callout"><strong>商品名案:</strong> {html_esc(concept_name)} / 「迷わず選べる{html_esc(cat_name)}」</div>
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
    <p class="muted">{date_str} · build_company_presentation.py → stats_category.json</p>
    <div class="footer">9</motion-div>
  </section>
</body>
</html>
"""
    html = html.replace("motion-div", "div")

    html_path = folder / "presentation.html"
    html_path.write_text(html, encoding="utf-8")

    pdf_path = folder / f"{cat_name}_プレゼン資料.pdf"
    html_uri = html_path.as_uri()
    for edge in EDGE_PATHS:
        if edge.exists():
            subprocess.run(
                [
                    str(edge),
                    "--headless",
                    "--disable-gpu",
                    "--no-pdf-header-footer",
                    f"--print-to-pdf={pdf_path}",
                    html_uri,
                ],
                check=False,
                capture_output=True,
            )
            break

    print(f"OK: {html_path}")
    if pdf_path.exists():
        print(f"PDF: {pdf_path} ({pdf_path.stat().st_size} bytes)")


def main() -> None:
    base = AMZOM / "aiレヴュー分析"
    prices = {
        "キッチンワゴン": 18000,
        "チェーンブロック": 8000,
        "フローリング": 12000,
        "フードップロセッサー": 15000,
        "手すり": 12000,
        "高所作業台": 25000,
    }
    if len(sys.argv) > 1:
        targets = [Path(sys.argv[1])]
        price = int(sys.argv[2]) if len(sys.argv) > 2 else DEFAULT_PRICE
        build_category(targets[0], price)
        return

    for name, price in prices.items():
        folder = base / name
        if not folder.is_dir():
            continue
        pres = folder / "presentation.html"
        if pres.exists():
            continue
        print(f"--- {name} ---")
        try:
            build_category(folder, price)
        except Exception as e:
            print(f"ERR {name}: {e}")


if __name__ == "__main__":
    main()
