import fs from "fs";

const htmlPath = "C:/Users/Me/Desktop/amzom/aiレヴュー分析/A型看板/presentation.html";
let html = fs.readFileSync(htmlPath, "utf8");
const pf = (n) => `Page ${n} / 13`;

const block = `  <section class="page">
    <div class="chapter">5. コンセプトアート — 概要</motion-div>
    <h2>StandSure A-Board（仮）</h2>
    <div class="grid2">
      <div class="card"><p class="big">課題</p><p>「倒れる・傾く・サイズ違い」が低評価の中心。一覧では似た見た目で差別化が伝わらない。</p></div>
      <div class="card"><p class="big">方針</p><p>競合LP（images_lp）を<strong>大きく</strong>表示し、寸法・安定・面板の3軸を丁寧に説明する。</p></div>
    </div>
    <p class="muted">次ページ ${pf(8)}〜${pf(10)} で画像を拡大し、設計意図を段階的に解説します。</p>
    <div class="footer">${pf(7)}</div>
  </section>

  <section class="page">
    <div class="chapter">5-A. SetupMap — 寸法・設置の見える化</div>
    <h2>image_1 — 1枚目で「置けるか」を断定する</h2>
    <div class="split">
      <motion-div><img class="hero" src="./images_lp/image_1.jpg" alt="image_1" /><p class="muted" style="text-align:center;">B086QN8PRJ zip · image_1</p></div>
      <div>
        <p><span class="tag">競合LPの読み取り</span> 商品単体写真が多く、設置後の高さ・幅がサムネで伝わりにくい。</p>
        <div class="step"><strong>① 外寸3値を大きく</strong>本体高さ・足開き幅・面板有効面（W×H）。誤サイズ購入を防ぐ。</div>
        <div class="step"><strong>② 設置面の例</strong>アスファルト / タイル / 店内床を並記。</div>
        <div class="step"><strong>③ 同梱物を番号付き</strong>本体・脚・面板・固定具・重り（オプション）。</div>
      </div>
    </div>
    <div class="footer">${pf(8)}</div>
  </section>

  <section class="page">
    <div class="chapter">5-B. WindBrace — 安定・風対策</div>
    <h2>image_2 — 「倒れやすい」を実写で潰す</h2>
    <div class="split">
      <div><img class="hero" src="./images_lp/image_2.jpg" alt="image_2" /><p class="muted" style="text-align:center;">image_2</p></div>
      <div>
        <p><span class="tag">レビュー</span> 1〜2星に「風で倒れた」「傾いた」が多い。</p>
        <div class="step"><strong>④ 補強クロス実写</strong>背面バーを強調し、一覧で構造差が分かるようにする。</div>
        <div class="step"><strong>⑤ 脚ロック手順</strong>「カチッと音がするまで」を3コマ写真で示す。</div>
        <div class="step"><strong>⑥ 風速目安表</strong>重りオプションの使い分けを明示（誇大表現は避ける）。</div>
      </div>
    </div>
    <div class="footer">${pf(9)}</div>
  </section>

  <section class="page">
    <div class="chapter">5-C. PanelLock — 面板・設置フロー</div>
    <h2>image_3 / image_4 — 差し替えから設置完了まで</h2>
    <div class="split">
      <div>
        <img class="hero" src="./images_lp/image_3.jpg" alt="image_3" style="max-height:58mm;" />
        <img class="hero" src="./images_lp/image_4.jpg" alt="image_4" style="max-height:58mm;margin-top:8px;" />
      </div>
      <div>
        <div class="step"><strong>⑦ 面板差し替えアップ</strong>曲がり・弱い磁力への不満に先回り。両面同一キーで裏表を迷わせない。</div>
        <div class="step"><strong>⑧ 設置5ステップ</strong>床確認 → 脚を開きロック → 面板はめ込み → 重り（任意）→ 揺れ1cm以内を確認</motion-div>
        <div class="step"><strong>⑨ 用途別完成写真</strong>店舗前・イベント・駐車場案内（image_4系）</div>
        <p class="muted"><strong>機能統合フロー:</strong> 寸法確認 → 脚ロック → 面板 → 風対策 → 完了確認</p>
      </div>
    </div>
    <div class="footer">${pf(10)}</div>
  </section>
`.replace(/<\/?motion-div[^>]*>/g, "").replace(/motion-div/g, "");

// fix broken tags from bad replace
const cleanBlock = block
  .replace(/<div class="chapter">5\. コンセプトアート — 概要<\/motion-div>/, '<motion-div class="chapter">5. コンセプトアート — 概要</motion-div>')
  .replace(/<\/?motion-div[^>]*>/g, (m) => m.replace("motion-div", "motion-div"));

// rewrite clean without any motion
const b = `  <section class="page">
    <div class="chapter">5. コンセプトアート — 概要</div>
    <h2>StandSure A-Board（仮）</h2>
    <div class="grid2">
      <div class="card"><p class="big">課題</p><p>「倒れる・傾く・サイズ違い」が低評価の中心。一覧では似た見た目で差別化が伝わらない。</p></div>
      <div class="card"><p class="big">方針</p><p>競合LP（images_lp）を<strong>大きく</strong>表示し、寸法・安定・面板の3軸を丁寧に説明する。</p></div>
    </div>
    <p class="muted">次ページ ${pf(8)}〜${pf(10)} で画像を拡大し、設計意図を段階的に解説します。</p>
    <div class="footer">${pf(7)}</div>
  </section>

  <section class="page">
    <div class="chapter">5-A. SetupMap — 寸法・設置の見える化</div>
    <h2>image_1 — 1枚目で「置けるか」を断定する</h2>
    <div class="split">
      <div><img class="hero" src="./images_lp/image_1.jpg" alt="image_1" /><p class="muted" style="text-align:center;">B086QN8PRJ zip · image_1</p></div>
      <motion-div>
        <p><span class="tag">競合LPの読み取り</span> 商品単体写真が多く、設置後の高さ・幅がサムネで伝わりにくい。</p>
        <div class="step"><strong>① 外寸3値を大きく</strong>本体高さ・足開き幅・面板有効面（W×H）。誤サイズ購入を防ぐ。</div>
        <div class="step"><strong>② 設置面の例</strong>アスファルト / タイル / 店内床を並記。</div>
        <motion-div class="step"><strong>③ 同梱物を番号付き</strong>本体・脚・面板・固定具・重り（オプション）。</div>
      </div>
    </div>
    <div class="footer">${pf(8)}</div>
  </section>

  <section class="page">
    <div class="chapter">5-B. WindBrace — 安定・風対策</div>
    <h2>image_2 — 「倒れやすい」を実写で潰す</h2>
    <div class="split">
      <div><img class="hero" src="./images_lp/image_2.jpg" alt="image_2" /><p class="muted" style="text-align:center;">image_2</p></div>
      <div>
        <p><span class="tag">レビュー</span> 1〜2星に「風で倒れた」「傾いた」が多い。</p>
        <div class="step"><strong>④ 補強クロス実写</strong>背面バーを強調し、一覧で構造差が分かるようにする。</div>
        <div class="step"><strong>⑤ 脚ロック手順</strong>「カチッと音がするまで」を3コマ写真で示す。</div>
        <div class="step"><strong>⑥ 風速目安表</strong>重りオプションの使い分けを明示（誇大表現は避ける）。</div>
      </div>
    </div>
    <div class="footer">${pf(9)}</div>
  </section>

  <section class="page">
    <div class="chapter">5-C. PanelLock — 面板・設置フロー</div>
    <h2>image_3 / image_4 — 差し替えから設置完了まで</h2>
    <div class="split">
      <div>
        <img class="hero" src="./images_lp/image_3.jpg" alt="image_3" style="max-height:58mm;" />
        <img class="hero" src="./images_lp/image_4.jpg" alt="image_4" style="max-height:58mm;margin-top:8px;" />
      </div>
      <div>
        <div class="step"><strong>⑦ 面板差し替えアップ</strong>曲がり・弱い磁力への不満に先回り。両面同一キーで裏表を迷わせない。</div>
        <div class="step"><strong>⑧ 設置5ステップ</strong>床確認 → 脚を開きロック → 面板はめ込み → 重り（任意）→ 揺れ1cm以内を確認</div>
        <div class="step"><strong>⑨ 用途別完成写真</strong>店舗前・イベント・駐車場案内（image_4系）</div>
        <p class="muted"><strong>機能統合フロー:</strong> 寸法確認 → 脚ロック → 面板 → 風対策 → 完了確認</p>
      </div>
    </div>
    <div class="footer">${pf(10)}</div>
  </section>`;

const finalBlock = b.replace(/<\/?motion-div[^>]*>/g, "").replace(/motion-div/g, "");

const re = /  <section class="page">\s*\n    <div class="chapter">5\. コンセプト[\s\S]*?<\/section>\s*\n\s*<section class="page">\s*\n    <motion-div class="chapter">6\. 差別化/;
const re2 = /  <section class="page">\s*\n    <div class="chapter">5\. コンセプト[\s\S]*?<\/section>\s*\n\s*<section class="page">\s*\n    <div class="chapter">6\. 差別化/;

if (re2.test(html)) {
  html = html.replace(re2, finalBlock + `\n\n  <section class="page">\n    <div class="chapter">6. 差別化`);
} else throw new Error("pattern not found");

const extra = `
    .hero { width: 100%; max-height: 118mm; object-fit: contain; border-radius: 8px; border: 1px solid #d6deea; background: #f8fafc; display: block; margin: 0 auto 10px; }
    .split { display: grid; grid-template-columns: 1.15fr 0.85fr; gap: 18px; align-items: start; margin-top: 6px; }
    .step { border-left: 3px solid #2563eb; padding-left: 12px; margin: 12px 0; }
    .step strong { color: #1e40af; font-size: 16px; display: block; margin-bottom: 4px; }
    .tag { display: inline-block; background: #dbeafe; color: #1e40af; font-size: 11px; font-weight: 700; padding: 2px 8px; border-radius: 4px; margin-right: 6px; }`;

if (!html.includes(".hero {")) {
  html = html.replace("ul { margin: 8px 0 0 18px; }", `ul { margin: 8px 0 0 18px; }${extra}`);
}

html = html.replace(/<div class="footer">Page 6 \/ 9<\/div>/, `<div class="footer">${pf(11)}</div>`);
html = html.replace(/<div class="footer">Page 7 \/ 9<\/div>/, `<div class="footer">${pf(11)}</motion-div>`);
html = html.replace(/Page 7 \/ 9/g, pf(11));
html = html.replace(/Page 8 \/ 9/g, pf(12));
html = html.replace(/Page 9 \/ 9/g, pf(13));

html = html.replace(/motion-div/g, "motion-div");

fs.writeFileSync(htmlPath, html.replace(/motion-div/g, "div"), "utf8");
console.log("done");
