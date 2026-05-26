param([string]$Base = "C:\Users\Me\OneDrive\Desktop\amzom\aiレヴュー分析\手すり")
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Get-SharedStrings($tmp){
  $shared=@(); $ssPath=Join-Path $tmp 'xl\sharedStrings.xml'
  if(Test-Path $ssPath){ [xml]$ss=Get-Content -LiteralPath $ssPath -Encoding UTF8; $ns=New-Object System.Xml.XmlNamespaceManager($ss.NameTable); $ns.AddNamespace('d','http://schemas.openxmlformats.org/spreadsheetml/2006/main'); foreach($si in $ss.SelectNodes('//d:si',$ns)){ $shared += (($si.SelectNodes('.//d:t',$ns) | ForEach-Object { $_.'#text' }) -join '') } }
  return ,$shared
}
function Get-CellValue($c,$ns,$shared){ $v=$c.SelectSingleNode('d:v',$ns); if(-not $v){ return '' }; $val=$v.'#text'; if($c.t -eq 's' -and $val -ne ''){ return $shared[[int]$val] }; if($c.t -eq 'inlineStr'){ $t=$c.SelectSingleNode('.//d:t',$ns); if($t){ return $t.'#text' } }; return $val }
function Get-Col($ref){ return ([regex]::Match($ref,'^[A-Z]+').Value) }
$rowsAll=@(); $per=@()
foreach($file in Get-ChildItem -LiteralPath $Base -Filter '*-JP-Reviews-*.xlsx'){
  $target=($file.Name -replace '-JP-Reviews.*$',''); $tmp=Join-Path $env:TEMP ([guid]::NewGuid().ToString()); New-Item -ItemType Directory -Path $tmp | Out-Null
  [System.IO.Compression.ZipFile]::ExtractToDirectory($file.FullName,$tmp); $shared=Get-SharedStrings $tmp
  [xml]$sheet=Get-Content -LiteralPath (Join-Path $tmp 'xl\worksheets\sheet1.xml') -Encoding UTF8; $ns=New-Object System.Xml.XmlNamespaceManager($sheet.NameTable); $ns.AddNamespace('d','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
  $fileRows=@(); foreach($row in $sheet.SelectNodes('//d:sheetData/d:row[@r>1]',$ns)){ $cells=@{}; foreach($c in $row.SelectNodes('d:c',$ns)){ $cells[(Get-Col $c.r)]=Get-CellValue $c $ns $shared }; if($cells['G']){ $rating=[int]([double]$cells['G']); $obj=[pscustomobject]@{ SourceASIN=$target; VariantASIN=$cells['A']; Title=$cells['B']; Text=$cells['C']; Variation=$cells['F']; Rating=$rating; Helpful=[int]($cells['H'] -as [int]); Images=[int]($cells['I'] -as [int]); Date=$cells['S'] }; $fileRows += $obj; $rowsAll += $obj } }
  $per += [pscustomobject]@{ ASIN=$target; Reviews=$fileRows.Count; Avg=[math]::Round((($fileRows | Measure-Object Rating -Average).Average),2); Low12=@($fileRows | Where-Object {$_.Rating -le 2}).Count; High45=@($fileRows | Where-Object {$_.Rating -ge 4}).Count; Images=(($fileRows | Measure-Object Images -Sum).Sum + 0) }
  Remove-Item -LiteralPath $tmp -Recurse -Force
}
$dist=@{}; foreach($i in 1..5){ $dist["$i"] = @($rowsAll | Where-Object {$_.Rating -eq $i}).Count }
$terms='設置','簡単','しっかり','丈夫','アンカー','ナット','ドリル','コンクリート','ボルト','ビス','欠品','穴','ぐらつ','錆','階段','屋外','介護','固定','説明','追加','工具','重い'
$kw=@(); foreach($term in $terms){ $kw += [pscustomobject]@{ Term=$term; Count=@($rowsAll | Where-Object { ($_.Title+' '+$_.Text+' '+$_.Variation) -like "*$term*" }).Count } }
$out=[pscustomobject]@{ Generated=(Get-Date -Format 'yyyy-MM-dd HH:mm'); Category='手すり'; Summary=[pscustomobject]@{ TotalReviews=$rowsAll.Count; MarketAvg=[math]::Round((($rowsAll | Measure-Object Rating -Average).Average),2); Low12=@($rowsAll | Where-Object {$_.Rating -le 2}).Count; Low12Pct=[math]::Round((@($rowsAll | Where-Object {$_.Rating -le 2}).Count/[double]$rowsAll.Count*100),1); High45=@($rowsAll | Where-Object {$_.Rating -ge 4}).Count; High45Pct=[math]::Round((@($rowsAll | Where-Object {$_.Rating -ge 4}).Count/[double]$rowsAll.Count*100),1); RatingDistribution=$dist }; Rows=$per; KeywordCounts=($kw | Sort-Object Count -Descending); LowSamples=($rowsAll | Where-Object {$_.Rating -le 2} | Select-Object -First 8 SourceASIN,Rating,Title,Text,Variation); HighSamples=($rowsAll | Where-Object {$_.Rating -ge 4} | Select-Object -First 8 SourceASIN,Rating,Title,Text,Variation) }
$out | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $Base 'stats_handrail_reviews.json') -Encoding UTF8
