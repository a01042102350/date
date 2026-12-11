param([string]$Out = 'C:\Users\user\Desktop\2026년 1~10월 해외매출·국내매출 (11월30일).xlsx')
# 달별 결과 페이지(ekfmsrj.html)의 해외매출·국내매출 표를 1~10월 한 파일로 (엑셀 없이 xlsx 직접 만듦)
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
function T([string]$s) { ([Net.WebUtility]::HtmlDecode(($s -replace '<br\s*/?>', ' / ' -replace '<[^>]+>', ' ')) -replace '\s+', ' ').Trim() }
function NormH([string]$h, [int]$m) { $nx = $m % 12 + 1; $h = [regex]::Replace($h, "(?<!\d)$($m)월", '당월'); [regex]::Replace($h, "(?<!\d)$($nx)월", '다음 달') }
function ReadSec([string]$t, [string]$id, [int]$m) {
  $s = [regex]::Match($t, '<section class="sheet" id="' + $id + '"[\s\S]*?</section>').Value
  $hd = @([regex]::Matches([regex]::Match($s, '<thead>[\s\S]*?</thead>').Value, '<th[^>]*>([\s\S]*?)</th>') | % { NormH (T $_.Groups[1].Value) $m })
  $rows = @(); foreach ($tr in [regex]::Matches([regex]::Match($s, '<tbody>([\s\S]*?)</tbody>').Groups[1].Value, '<tr([^>]*)>([\s\S]*?)</tr>')) {
    if ($tr.Groups[2].Value -match 'colspan') { continue }
    $c = @([regex]::Matches($tr.Groups[2].Value, '<td[^>]*>([\s\S]*?)</td>') | % { T $_.Groups[1].Value })
    if (@($c | select -First 3 | ? { $_ -in '합계', '소계', 'TOTAL' }).Count) { continue }
    $o = [ordered]@{}; for ($j = 0; $j -lt $hd.Count; $j++) { $o[$hd[$j]] = if ($j -lt $c.Count) { $c[$j] } else { '' } }; $rows += ,$o }
  ,@($hd, $rows)
}
$data = @{ sum = @(); dom = @() }; $heads = @{ sum = New-Object Collections.ArrayList; dom = New-Object Collections.ArrayList }; $summ = @()
foreach ($m in 1..10) {
  $f = 'C:\ai\국내 해외 노빅스개발\2026{0:00}\ekfmsrj.html' -f $m; $t = [IO.File]::ReadAllText($f, [Text.Encoding]::UTF8)
  foreach ($k in 'sum', 'dom') { $r = ReadSec $t "s-$k" $m; foreach ($h in $r[0]) { if (-not $heads[$k].Contains($h)) { [void]$heads[$k].Add($h) } }; foreach ($o in $r[1]) { $o['월'] = "$($m)월"; $data[$k] += ,$o } }
}
function IsNum([string]$x) { $x -match '^-?[\d,]+(\.\d+)?$' -and $x -notmatch '^0\d' }
function ToD($x) { $s = ("$x" -replace '[^\d\.\-]', ''); if ($s -match '^-?\d+(\.\d+)?$') { [double]$s } else { 0.0 } }
function X([string]$s) { [Security.SecurityElement]::Escape($s) }
function ColL([int]$n) { $s = ''; while ($n -gt 0) { $r = ($n - 1) % 26; $s = [char](65 + $r) + $s; $n = [math]::Floor(($n - 1) / 26) }; $s }
function SheetXml($cols, $rows, $sumCols) {
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>')
  for ($j = 1; $j -le $cols.Count; $j++) { $w = [math]::Min(40, [math]::Max(9, ($cols[$j-1].Length * 1.6) + 2)); [void]$sb.Append("<col min=`"$j`" max=`"$j`" width=`"$w`" customWidth=`"1`"/>") }
  [void]$sb.Append('</cols><sheetData><row r="1">')
  for ($j = 1; $j -le $cols.Count; $j++) { [void]$sb.Append("<c r=`"$(ColL $j)1`" t=`"inlineStr`" s=`"1`"><is><t>$(X $cols[$j-1])</t></is></c>") }
  [void]$sb.Append('</row>'); $r = 1
  foreach ($o in $rows) { $r++; [void]$sb.Append("<row r=`"$r`">")
    for ($j = 1; $j -le $cols.Count; $j++) { $v = "$($o[$cols[$j-1]])"; if ($v -eq '') { continue }; $ref = "$(ColL $j)$r"
      if ((IsNum $v) -and $cols[$j-1] -notmatch '번호|Lot|품번|사업자|일련|승인') { $n = $v -replace ',', ''; $st = if ($n -match '\.') { 3 } else { 2 }; [void]$sb.Append("<c r=`"$ref`" s=`"$st`"><v>$n</v></c>") }
      else { [void]$sb.Append("<c r=`"$ref`" t=`"inlineStr`"><is><t xml:space=`"preserve`">$(X $v)</t></is></c>") } }
    [void]$sb.Append('</row>') }
  $r++; [void]$sb.Append("<row r=`"$r`"><c r=`"A$r`" t=`"inlineStr`" s=`"1`"><is><t>합계</t></is></c>")
  for ($j = 2; $j -le $cols.Count; $j++) { if ($sumCols -contains $cols[$j-1]) { $L = ColL $j; [void]$sb.Append("<c r=`"$L$r`" s=`"4`"><f>SUBTOTAL(9,$($L)2:$L$($r-1))</f></c>") } }
  [void]$sb.Append("</row></sheetData><autoFilter ref=`"A1:$(ColL $cols.Count)$($r-1)`"/></worksheet>"); $sb.ToString()
}
$sheets = @()
foreach ($k in 'sum', 'dom') {
  $cols = @('월') + @($heads[$k] | ? { $_ -and $_ -ne '해결' })
  $sumCols = @($cols | ? { $_ -match '\((원|EA|매|USD|엔|USD·엔)\)$' -and $_ -notmatch '환율|차이' })
  $sheets += ,@($(if ($k -eq 'sum') { '해외매출' } else { '국내매출' }), (SheetXml $cols $data[$k] $sumCols))
}
# 요약: 달별 해외매출 원화(회계) · 국내 당월 매출(일별마감)
$kS = @($heads['sum'] | ? { $_ -like '원화금액(회계)*' })[0]; $kD = @($heads['dom'] | ? { $_ -like '당월 매출(일별마감)*' })[0]; $kK = @($heads['sum'] | ? { $_ -eq '매출 종류' })[0]
$sumRows = foreach ($m in 1..10) { $ml = "$($m)월"; $hs = @($data.sum | ? { $_['월'] -eq $ml }); $ds = @($data.dom | ? { $_['월'] -eq $ml })
  $tot = 0.0; $prod = 0.0; foreach ($o in $hs) { $v = (ToD $o[$kS]); $tot += $v; if ("$($o[$kK])" -eq '제품매출') { $prod += $v } }
  $atl = 0.0; $dom = 0.0; foreach ($o in $ds) { $v = (ToD $o[$kD]); if ("$($o['고객사'])" -match '^ATLAS') { $atl += $v } else { $dom += $v } }
  [ordered]@{ '월' = $ml; '해외매출 (원)' = ('{0:N0}' -f $tot); '해외 제품매출 (원)' = ('{0:N0}' -f $prod); '해외 기타매출 (원)' = ('{0:N0}' -f ($tot - $prod)); '아트라스(국내매출에 있음) (원)' = ('{0:N0}' -f $atl); '대표 보고 매출 = 해외 + 아트라스 (원)' = ('{0:N0}' -f ($tot + $atl)); '국내 매출(일별마감, 아트라스 뺌) (원)' = ('{0:N0}' -f $dom); '해외 줄 수' = "$($hs.Count)"; '국내 고객사 수' = "$($ds.Count)" } }
$sc = @('월', '해외매출 (원)', '해외 제품매출 (원)', '해외 기타매출 (원)', '아트라스(국내매출에 있음) (원)', '대표 보고 매출 = 해외 + 아트라스 (원)', '국내 매출(일별마감, 아트라스 뺌) (원)', '해외 줄 수', '국내 고객사 수')
$sheets = @(,@('요약', (SheetXml $sc @($sumRows) @($sc | ? { $_ -match '\(원\)$' })))) + $sheets
# xlsx 묶기
if (Test-Path -LiteralPath $Out) { Remove-Item -LiteralPath $Out -Force }
$zip = [IO.Compression.ZipFile]::Open($Out, 'Create'); $enc = New-Object Text.UTF8Encoding $false
function Put($name, $text) { $e = $zip.CreateEntry($name); $w = New-Object IO.StreamWriter($e.Open(), $enc); $w.Write($text); $w.Close() }
$ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
for ($i = 1; $i -le $sheets.Count; $i++) { $ct += "<Override PartName=`"/xl/worksheets/sheet$i.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml`"/>" }
Put '[Content_Types].xml' ($ct + '</Types>')
Put '_rels/.rels' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
$wbx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'; $rel = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
for ($i = 1; $i -le $sheets.Count; $i++) { $wbx += "<sheet name=`"$(X $sheets[$i-1][0])`" sheetId=`"$i`" r:id=`"rId$i`"/>"; $rel += "<Relationship Id=`"rId$i`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`" Target=`"worksheets/sheet$i.xml`"/>" }
$wbx += '</sheets>'
for ($i = 2; $i -le $sheets.Count; $i++) { }
$wbx += '<definedNames>'; for ($i = 1; $i -le $sheets.Count; $i++) { }; $wbx += '</definedNames></workbook>'
$wbx = $wbx -replace '<definedNames></definedNames>', ''
Put 'xl/workbook.xml' $wbx
Put 'xl/_rels/workbook.xml.rels' ($rel + "<Relationship Id=`"rId99`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`" Target=`"styles.xml`"/></Relationships>")
Put 'xl/styles.xml' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts><fonts count="2"><font><sz val="10"/><name val="맑은 고딕"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="맑은 고딕"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0F3D3E"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment wrapText="1" vertical="center"/></xf><xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="3" fontId="1" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/></cellXfs></styleSheet>'
for ($i = 1; $i -le $sheets.Count; $i++) { Put "xl/worksheets/sheet$i.xml" $sheets[$i-1][1] }
$zip.Dispose()
"만듦: $Out / 해외 $($data.sum.Count)줄 · 국내 $($data.dom.Count)줄"
$sumRows | % { '{0} 해외 {1} · 국내 {2} · 대표 보고 {3}' -f $_['월'], $_['해외매출 (원)'], $_['국내 매출(일별마감, 아트라스 뺌) (원)'], $_['대표 보고 매출 = 해외 + 아트라스 (원)'] }
