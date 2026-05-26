import fs from "fs";
const p = "C:/Users/Me/Desktop/amzom/scripts/gen_a_signboard_html.mjs";
let s = fs.readFileSync(p, "utf8");
const i0 = s.indexOf("    <div class=\"chapter\">5. コンセプトアートページ（機能統合イメージ）</motion-div>");
const i0b = s.indexOf("    <div class=\"chapter\">5. コンセプトアートページ（機能統合イメージ）</div>");
const start = i0b >= 0 ? i0b - 22 : i0 - 22;
const i1 = s.indexOf("    <motion-div class=\"chapter\">6. 差別化提案まとめ</motion-div>");
const i1b = s.indexOf("    <div class=\"chapter\">6. 差別化提案まとめ</div>");
const end = (i1b >= 0 ? i1b : i1) - 22;
if (start < 0 || end < 0) throw new Error("markers " + start + " " + end);

const block = `  <section class="page">
    <div class="chapter">5. コンセプトアート — 概要</div>
    <h2>StandSure A-Board（仮）— 新SKUの設計方針</h2>
    <div class="grid2">
      <div class="card">
        <p class="big">なぜ作るか</p>
        <p>\${j.TotalReviews}件のレビューで「倒れる・傾く・サイズ違い」が低評価の中心。一覧では似たA型看板が並び、差別化が価格以外で伝わらない。</p>
      </div>
      <div class="card">
        <p class="big">どう見せるか</p>
        <p>競合LP（images_lp）を<strong>大きく</strong>使い、寸法・安定・面板の3軸を<strong>1ページ1テーマ</strong>で丁寧に説明する。</p>
      </div>
    </div>
    <p class="muted">参照: B086QN8PRJ / B09JVS4739 zip 展開画像</p>
    <div class="footer">\${pf(7)}</div>
  </section>

  <section class="page">
    <div class="chapter">5-A. SetupMap — 寸法・設置</div>
    <h2>image_1 — 1枚目で「置けるか」を断定</h2>
    <div class="split">
      <div>
        <img class="hero" src="./images_lp/image_1.jpg" alt="image_1" />
        <p class="muted" style="text-align:center;">B086QN8PRJ zip · image_1</p>
      </div>
      <div>
        <p><span class="tag">競合LP</span> 単体写真中心で設置後の高さ・幅が伝わりにくい。</p>
        <div class="step"><strong>① 外寸3値</strong>高さ・足開き幅・面板W×Hを大きく。</div>
        <div class="step"><strong>② 設置面例</strong>アスファルト/タイル/店内。</div>
        <div class="step"><strong>③ 同梱物番号</strong>欠品不安を減らす。</div>
      </div>
    </motion-div>
    <div class="footer">\${pf(8)}</div>
  </section>

  <section class="page">
    <div class="chapter">5-B. WindBrace — 安定・風</div>
    <h2>image_2 — 倒れ不安を実写で潰す</h2>
    <div class="split">
      <div>
        <img class="hero" src="./images_lp/image_2.jpg" alt="image_2" />
        <p class="muted" style="text-align:center;">image_2</p>
      </div>
      <div>
        <p><span class="tag">レビュー</span> 風・傾き・安定不足が低評価の主因。</p>
        <div class="step"><strong>④ 補強クロス実写</strong>一覧で構造差が分かる。</div>
        <div class="step"><strong>⑤ 脚ロック手順</strong>3コマ写真。</div>
        <div class="step"><strong>⑥ 風速目安表</strong>重りオプション明示。</div>
      </div>
    </div>
    <div class="footer">\${pf(9)}</div>
  </section>

  <section class="page">
    <div class="chapter">5-C. PanelLock — 面板・フロー</div>
    <h2>image_3 / image_4 — 差し替えから完了まで</h2>
    <div class="split">
      <div>
        <img class="hero" src="./images_lp/image_3.jpg" alt="image_3" style="max-height:62mm;" />
        <img class="hero" src="./images_lp/image_4.jpg" alt="image_4" style="max-height:62mm;margin-top:8px;" />
      </div>
      <div>
        <div class="step"><strong>⑦ 面板差し替え</strong>手元アップで曲がり・磁力不安に先回り。</div>
        <div class="step"><strong>⑧ 設置5ステップ</strong>床確認→脚ロック→面板→重り→揺れ確認</div>
        <div class="step"><strong>⑨ 用途別写真</strong>店舗/イベント/駐車場</div>
        <p class="muted">フロー: 寸法→脚ロック→面板→風対策→完了</p>
      </div>
    </div>
    <div class="footer">\${pf(10)}</div>
  </section>

`.split("motion-div").join("div");

s = s.slice(0, start) + block + s.slice(end);
s = s.replace(/\nconst fixed = html\.replace[\s\S]*?\nconst out = html\.replace[\s\S]*?\n/, "\n");
fs.writeFileSync(p, s, "utf8");
console.log("ok");
