import fs from "fs";
import { execFileSync } from "child_process";

const f = "C:/Users/Me/Desktop/amzom/aiレヴュー分析/キッチンワゴン/presentation.html";
let html = fs.readFileSync(f, "utf8");

const gridNew = `    <div class="grid-4">
      <div class="card"><div class="label">加重平均</div><div class="value">3.64</div></div>
      <div class="card"><div class="label">低評価（1-2★）</div><div class="value">23.2%</div></div>
      <div class="card"><div class="label">4★以上</div><div class="value">62.6%</div></div>
      <div class="card"><div class="label">勝ち筋</div><div class="value" style="font-size:17px;">幅×電源×穴ゼロ</div></div>
    </div>`;

html = html.replace(/<div class="grid-4">[\s\S]*?<\/div>\s*\n\s*<div class="callout">/, gridNew + '\n    <div class="callout">');

html = html.replace(
  '<div class="callout"><strong>結論:</strong> 加重平均3.64。1〜2星は23.2%。低評価の芽をLPで先回りするとCVRと評価の両方を取りにいける。</div>',
  '<div class="callout"><strong>結論:</strong> 「キッチンが、動くパワーステーションになる。」— 棚ワゴンではなく <strong>調理動線ハブ CookRoute HUB</strong> として再定義する。</div>'
);

html = html.replace(
  '<div class="callout"><strong>示唆:</strong> レビュー最大は B0D4YFCMCG。低評価ASINはLP不安払拭の余地大。</div>',
  '<div class="callout"><strong>示唆:</strong> 低評価23%の主因は「説明書なし・ネジ穴なし」。AR組立＋穴マップ合格証で構造的に解決。</div>'
);

html = html.replace(
  '<tr><td>高評価KW</td><td>（要追加収集）</td><td>維持すべき訴求軸</td></tr>\n      <tr><td>低評価KW</td><td>品質・説明・期待値ギャップ</td><td>FAQで先回り</td></tr>',
  '<tr><td>高評価の本音</td><td>組立簡単・幅調節・コンセント付</td><td>隙間に収まる＋床の配線が這わない</td></tr>\n      <tr><td>低評価の本音</td><td>説明書なし・穴なし/逆向き・部品欠品</td><td>AR SnapBuild＋HoleMap合格証</td></tr>'
);

const slide3 = `<section class="slide">
    <h2>3. レビューで良かった点（4〜5★）</h2>
    <p class="muted">159件の高評価 — 「欲しかった」を商品の芯に</p>
    <table><thead><tr><th>ポイント</th><th>レビュー証拠</th><th>顧客価値</th></tr></thead><tbody>
      <tr><td>伸縮で幅ピッタリ</td><td>最頻出</td><td>クローゼット・キッチン隙間に無駄なく収まる</td></tr>
      <tr><td>コンセント一体</td><td>高頻度</td><td>電子レンジ・炊飯器の配線が床を這わない</td></tr>
      <tr><td>組み立てが簡単</td><td>高頻度</td><td>新居・模様替えの初日から使える</td></tr>
      <tr><td>棚の追加購入</td><td>中頻度</td><td>用途が増えても買い足しで拡張</td></tr>
      <tr><td>耐荷重・コスパ</td><td>中頻度</td><td>プリンター棚・書類置きにも転用</td></tr>
    </tbody></table>
    <div class="callout callout-ok"><strong>維持:</strong> コンセント一体・幅ピッタリは絶対に削らない。ここに画期的機能を上乗せ。</div>
    <div class="footer">4</div>
  </section>`;

html = html.replace(/<section class="slide">\s*<h2>3\. レビューで良かった点[\s\S]*?<div class="footer">4<\/div>\s*<\/section>/, slide3);

const slide4table = `<table><thead><tr><th>観点</th><th>競合LP</th><th>画期的差別化</th></tr></thead><tbody>
      <tr><td>訴求</td><td>棚ワゴンのスペック写真</td><td>「調理動線ハブ」— 配線が消える15秒動画</td></tr>
      <tr><td>不安</td><td>穴・説明書トラブルが低評価の9割</td><td>穴マップ合格証＋AR組立を1枚目に</td></tr>
      <tr><td>差別</td><td>コンセントは写真1枚</td><td>PowerDeck：ケーブル潜り込み溝で「これ欲しい」</td></tr>
    </tbody></table>
    <div class="callout"><strong>LP1枚目:</strong> 床の配線ビフォーアフター / AR組立15秒 / HoleMap合格証開封</div>`;

html = html.replace(
  /<table><thead><tr><th>観察<\/th><th>現状<\/th><th>差別化<\/th><\/tr><\/thead><tbody>[\s\S]*?<\/table>\s*\n\s*<div class="footer">5<\/div>/,
  slide4table + '\n    <div class="footer">5</div>'
);

const concept = `<div class="concept-box"><strong>CookRoute HUB（クックルート・ハブ）</strong><br/><br/>
        <strong>1) AR SnapBuild™</strong><br/>・スマホをかざすと穴位置・向きを実寸表示。説明書紛失でも組立完了。<br/><br/>
        <strong>2) WidthLock 3クリック</strong><br/>・58 / 75 / 90cmでカチッと固定。伸縮のぐらつき不安をゼロに。<br/><br/>
        <strong>3) PowerDeck 一体型</strong><br/>・2口コンセント＋ケーブル潜り込み溝。床の配線ダクト不要。<br/><br/>
        <strong>4) HoleMap 合格証</strong><br/>・出荷前AI撮影→QRで「あなたの1台の穴マップ」。ネジ穴なし返品を撲滅。<br/><br/>
        <strong>5) PlusRail（後付け）</strong><br/>・調味料トレイ・ゴミ袋フック。ワゴンが調理ステーションに進化。<br/><br/>
        <strong>消費者の一言:</strong> 「説明書なくても組める！」「穴ミスないの安心」「配線が這わない最高」</div>`;

html = html.replace(
  /<div class="concept-box"><strong>キッチンワゴン Pro<\/strong><br\/>[\s\S]*?<\/div>\s*\n\s*<\/div>\s*\n\s*<div class="footer">6/,
  concept + '\n    </div>\n    <div class="callout callout-ok"><strong>実装優先:</strong> HoleMap合格証 → AR SnapBuild → PowerDeck の順でプロト。</div>\n    <div class="footer">6'
);

const slide6 = `<section class="slide">
    <h2>6. 勝てる商品コンセプト（具体案）</h2>
    <div><span class="badge">CookRoute HUB</span><span class="badge">幅×電源×穴ゼロ</span></div>
    <table><thead><tr><th>領域</th><th>画期的提案</th><th>潰す低評価</th></tr></thead><tbody>
      <tr><td>組立体験</td><td>AR SnapBuild＋60秒動画（番号リング同梱）</td><td>説明書なし・穴逆向き</td></tr>
      <tr><td>寸法</td><td>WidthLock 58/75/90＋設置シミュレーターLP</td><td>設置不可・返品</td></tr>
      <tr><td>品質保証</td><td>HoleMap合格証＋欠品48h部品発送</td><td>穴なし・部品欠品</td></tr>
      <tr><td>電源</td><td>PowerDeck 1500W＋コード収納溝</td><td>配線ストレス（高評価の核）</td></tr>
      <tr><td>拡張</td><td>PlusRail磁気＋耐荷重/段表示</td><td>用途拡張・LTV</td></tr>
    </tbody></table>
    <div class="callout"><strong>コピー:</strong> 「キッチンが、動くパワーステーションになる。」</div>
    <div class="footer">7</div>
  </section>`;

html = html.replace(/<section class="slide">\s*<h2>6\. 勝てる商品コンセプト[\s\S]*?<div class="footer">7<\/div>\s*<\/section>/, slide6);

const slide7 = `<section class="slide">
    <h2>7. SKU・価格・収益設計</h2>
    <table><thead><tr><th>SKU</th><th>価格帯</th><th>役割</th><th>KPI</th></tr></thead><tbody>
      <tr><td>Slim（棚3段）</td><td>¥14,800〜</td><td>隙間・クローゼット流入</td><td>CVR・幅調節訴求</td></tr>
      <tr><td>HUB（棚3段+PowerDeck）</td><td>¥18,800〜</td><td>主力・コンセント一体</td><td>4.3+「配線が消える」</td></tr>
      <tr><td>Chef（棚4段+PlusRail）</td><td>¥24,800〜</td><td>調理動線まで取る</td><td>低評価率最小</td></tr>
    </tbody></table>
    <div class="two-col">
      <div class="kpi"><h3>LPで「欲しい」を作る</h3><ul>
        <li>AR組立15秒デモ</li><li>幅58/75/90実寸比較</li><li>PowerDeck配線ビフォーアフター</li><li>HoleMap合格証開封</li>
      </ul></div>
      <div class="kpi"><h3>低評価予防</h3><ul>
        <li>電動ドリル不要・レンチのみ先出し</li><li>設置幅測定テンプレ同梱</li><li>欠品は部品のみ48h発送保証</li>
      </ul></div>
    </div>
    <div class="footer">8</div>
  </section>`;

html = html.replace(/<section class="slide">\s*<h2>7\. SKU・価格[\s\S]*?<div class="footer">8<\/div>\s*<\/section>/, slide7);

// fix accidental div typos
html = html.replace(/motion-div/g, "div");

fs.writeFileSync(f, html, "utf8");

const pdf = "C:/Users/Me/Desktop/amzom/aiレヴュー分析/キッチンワゴン/キッチンワゴン_プレゼン資料.pdf";
const uri = "file:///" + f.replace(/\\/g, "/");
const edge = "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe";
execFileSync(edge, ["--headless", "--disable-gpu", "--no-pdf-header-footer", `--print-to-pdf=${pdf}`, uri], { stdio: "pipe" });
console.log("Done kitchen wagon");
