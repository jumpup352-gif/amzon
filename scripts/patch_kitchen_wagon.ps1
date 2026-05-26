# Patch キッチンワゴン presentation with breakthrough concept (CSS untouched)
$ErrorActionPreference = 'Stop'
$f = 'C:\Users\Me\Desktop\amzom\aiレヴュー分析\キッチンワゴン\presentation.html'
$t = [System.IO.File]::ReadAllText($f, [System.Text.Encoding]::UTF8)

$gridOld = @'
    <div class="grid-4">
      <motion-div class="card"><div class="label">5つ星比率</div><div class="value">39.4%</div></div>
      <div class="card"><div class="label">4つ星以上比率</div><div class="value">62.6%</div></div>
      <div class="card"><div class="label">低評価（1-2★）</div><motion-div class="value">23.2%</div></div>
      <div class="card"><div class="label">最大価値</div><div class="value" style="font-size:20px;">（要追加収集）</div></div>
    </motion-div>
'@
