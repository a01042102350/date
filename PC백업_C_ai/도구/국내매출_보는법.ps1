# 국내매출 보는 법 엑셀 (2026-12-14 사용자 "보는방법을 엄청쉽게 엑셀로"): 국내매출 숫자 3개(영업 일별마감 · 매출 마감 · 아마란스 장부)가 어떻게 이어지는지
#   읽는 것: 아마란스_매출대조.json, 달마다 MES_영업_대조.json(영업 일별마감 국내), 모아보기 index.html(아트라스콥코)
#   결과: C:\ai\국내 해외 노빅스개발\국내매출_보는법.xlsx  (시트: 한눈에 · 달마다) — 노빅스_전체.ps1 끝에서 다시 만듦
param([string]$Root = 'C:\ai\국내 해외 노빅스개발', [string]$Out = '')
$ErrorActionPreference = 'Stop'
if (-not $Out) { $Out = Join-Path $Root '국내매출_보는법.xlsx' }
function SetN($cell, $v) { $cell.Formula = ([double]$v).ToString('R', [Globalization.CultureInfo]::InvariantCulture) }   # 숫자 넣기 (Value2에 숫자를 바로 넣으면 엑셀 COM이 가끔 'Double → String' 오류)
function Txt([string]$s) { ([System.Net.WebUtility]::HtmlDecode(($s -replace '<[^>]+>', ' ')) -replace '\s+', ' ').Trim() }

$AJ = [IO.File]::ReadAllText((Join-Path $Root '아마란스_매출대조.json'), [Text.Encoding]::UTF8) | ConvertFrom-Json
$html = [IO.File]::ReadAllText((Join-Path $Root 'index.html'), [Text.Encoding]::UTF8)
$secD = [regex]::Match($html, '<section class="sheet" id="as-dom"[\s\S]*?</section>').Value
$atl = @{}
foreach ($tr in [regex]::Matches($secD, '<tr([^>]*)>([\s\S]*?)</tr>')) { $c = @([regex]::Matches($tr.Groups[2].Value, '<td[^>]*>([\s\S]*?)</td>') | % { Txt $_.Groups[1].Value }); $ym0 = [regex]::Match($tr.Groups[1].Value, 'data-m="(\d{6})"').Groups[1].Value; if ($ym0 -and $c.Count -gt 12 -and $c[1] -match 'ATLAS|아트라스' -and $c[12] -match '\d') { $atl[[int]$ym0] += [double]($c[12] -replace '[^\d\-]', '') } }   # 달 = 줄의 data-m(YYYYMM)

# 달마다 한 줄: 월, 영업, 아트라스, 신우텍, STX, 알멕, 선급금, 공제, 끝자리, 아마란스 실제
$rowsM = @()
$Y = [int](@($AJ.months | ? { -not $_.partial } | % { [math]::Floor([int]$_.ym / 100) } | sort)[-1])   # 분개장과 맞춘 달이 있는 가장 최근 해만 (2027년~엔 그 해 합계, 2026-12-14)
foreach ($x in @($AJ.months | ? { -not $_.partial -and [math]::Floor([int]$_.ym / 100) -eq $Y })) {
  $mj = [IO.File]::ReadAllText((Join-Path $Root "$($x.ym)\MES_영업_대조.json"), [Text.Encoding]::UTF8) | ConvertFrom-Json
  $v = [ordered]@{ sale = [double]$mj.saleDom; atl = [double]$atl[[int]$x.ym]; shin = 0.0; stx = 0.0; almek = 0.0; adv = 0.0; ded = 0.0; one = 0.0 }
  if ([math]::Abs($v.sale + $v.atl - [double]$x.dom.ours) -ge 0.5) { throw "$($x.m)월: 영업 + 아트라스 ≠ 매출 마감 국내매출" }
  foreach ($w in $x.dom.why) {
    if ($w.red) { throw "$($x.m)월에 설명 안 된 차이가 있음 — 먼저 확인" }
    $k = switch -regex ($w.kind) { '^장부' { 'stx' } '^기타매출' { if ($w.cust -match '신우텍') { 'shin' } elseif ($w.cust -match '알멕') { 'almek' } else { throw "새 종류 기타매출: $($w.cust)" } } '^선급금 공제' { 'ded' } '^선급금$' { 'adv' } '^세금계산서' { 'one' } default { throw "새 이유 종류: $($w.kind) ($($w.cust))" } }
    $v[$k] += [double]$w.a
  }
  $rowsM += , ([pscustomobject]@{ M = [int]$x.m; V = $v; Amr = [double]$x.dom.amr })
}
$TT = @{}; foreach ($k in 'sale', 'atl', 'shin', 'stx', 'almek', 'adv', 'ded', 'one') { $TT[$k] = [double](($rowsM | % { $_.V[$k] } | measure -Sum).Sum) }
$amrT = [double](($rowsM | measure Amr -Sum).Sum)
$mFrom = $rowsM[0].M; $mTo = $rowsM[-1].M

$tmp = Join-Path $env:TEMP ("국내매출_보는법_{0}.xlsx" -f (Get-Date -Format 'HHmmss'))
$xl = New-Object -ComObject Excel.Application
# (2026-12-23, 노빅스_엑셀.ps1과 같은 안전장치) 새로 띄운 빈 엑셀이어야 함 — 이미 열린 엑셀 창에 붙었으면(통합 문서가 있음) 숨기기·닫기 전에 멈춤: 사용자가 열어 둔 엑셀을 건드리지 않게
if ($xl.Workbooks.Count -gt 0) { [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null; throw '이미 열려 있는 엑셀 창에 붙어서 멈춤 — 열어 둔 엑셀을 건드리지 않으려고 아무것도 안 했음 (엑셀을 모두 닫고 다시 실행)' }
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Add(); while ($wb.Worksheets.Count -lt 2) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
  foreach ($s in $wb.Worksheets) { $s.Cells.Font.Name = '맑은 고딕'; $s.Cells.Font.Size = 12 }
  # ---------- 시트 1: 한눈에 ----------
  $ws = $wb.Worksheets.Item(1); $ws.Name = '한눈에'
  $ws.Cells(1, 1).Value2 = "국내매출 숫자가 왜 3개인가요? ($($Y)년 $mFrom~$($mTo)월 합계)"; $ws.Cells(1, 1).Font.Size = 18; $ws.Cells(1, 1).Font.Bold = $true
  $ws.Cells(2, 1).Value2 = '같은 국내매출인데 어디까지 넣느냐에 따라 숫자가 3개입니다. 위에서부터 차례로 더하고 빼면 ① → ② → ③으로 일치합니다.'
  $ws.Cells(2, 1).Font.Color = 0x666666
  $hd = @('단계', '무엇', '금액 (원)', '설명', '어디서 보는 숫자인가')
  for ($i = 0; $i -lt $hd.Count; $i++) { $ws.Cells(4, $i + 1).Value2 = $hd[$i] }
  $L = @(
    @('①', '영업이 판 물건', $TT.sale, '영업팀 일별마감 표에서 그달 세금계산서를 끊은 제품 매출. (신코·코마츠 = 일본 수출이라 해외매출로 따로)', "노빅스 'MES와 매출 대조' 탭 국내매출 카드", 'S1'),
    @('  더하기 +', '아트라스콥코', $TT.atl, '물건은 해외 수출처럼 나가지만 돈은 국내 세금계산서로 받음 → 영업 표에는 없고, 매출 마감 때 국내매출에 넣음', '', 'P'),
    @('②', '매출 마감 결과', 'F2', '우리가 매달 마감한 국내매출 (MES 출고 · 영업 일별마감 · 세금계산서를 맞춘 것)', '매출 마감 결과(index.html) 국내매출', 'S2'),
    @('  더하기 +', '신우텍 스크랩·AL재', $TT.shin, '공장에서 나온 고철·알루미늄 찌꺼기를 판 돈. 제품이 아니라 영업 표·마감에는 없지만, 회사 장부는 국내매출로 잡음', '', 'P'),
    @('  더하기 +', 'STX 작년 수정분 (1월)', $TT.stx, '작년 매출을 올해 1월 1일에 장부에서 고친 것. 물건 출고·세금계산서가 없음', '', 'P'),
    @('  더하기 +', '알멕 외주가공비 등', $TT.almek, '알멕 일을 해 주고 받은 가공비 등. 제품 출고가 아니라 마감에는 없지만 장부는 국내매출', '', 'P'),
    @('  빼기 −', '현대로템 선급금 (미리 받은 돈)', $TT.adv, '물건 주기 전에 미리 받은 돈. 영업 표는 매출로 적었지만, 장부는 아직 매출이 아니라 "미리 받은 돈(선수금)"으로 둠', '', 'M'),
    @('  더하기 +', '현대로템 선급금 공제', $TT.ded, '미리 받은 돈을 나중에 물건값에서 깎아 준 것. 영업 표는 매출에서 뺐지만, 장부는 매출은 그대로 두고 "미리 받은 돈"에서 뺌', '', 'P'),
    @('  더하기 +', '끝자리 1원 (1월 현대로템)', $TT.one, '세금계산서가 영업 표보다 1원 많음 (장부는 세금계산서 금액)', '', 'P'),
    @('③', '회사 장부 국내매출', 'F3', '아마란스 손익계산서의 국내매출 = 회사 공식 숫자 (대표 보고용)', "아마란스 손익계산서 / 노빅스 '매출액 (아마란스)' 탭", 'S3')
  )
  $r = 5; $r1 = 0; $r2 = 0
  foreach ($l0 in $L) {
    $ws.Cells($r, 1).Value2 = $l0[0]; $ws.Cells($r, 2).Value2 = $l0[1]; $ws.Cells($r, 4).Value2 = $l0[3]; $ws.Cells($r, 5).Value2 = $l0[4]
    if ($l0[2] -eq 'F2') { $ws.Cells($r, 3).Formula = "=C$($r - 2)+C$($r - 1)"; $r2 = $r }
    elseif ($l0[2] -eq 'F3') { $ws.Cells($r, 3).Formula = "=C$r2+SUM(C$($r2 + 1):C$($r - 1))" }
    else { SetN $ws.Cells($r, 3) $l0[2] }
    $rg = $ws.Range("A$($r):E$($r)")
    switch ($l0[5]) {
      'S1' { $rg.Interior.Color = 0xF7E8DA; $rg.Font.Bold = $true; $ws.Range("B$r,C$r").Font.Size = 14 }
      'S2' { $rg.Interior.Color = 0xDDF2E2; $rg.Font.Bold = $true; $ws.Range("B$r,C$r").Font.Size = 14 }
      'S3' { $rg.Interior.Color = 0x9ED6A9; $rg.Font.Bold = $true; $ws.Range("B$r,C$r").Font.Size = 15 }
      'M' { $ws.Range("A$r,C$r").Font.Color = 0x2B39C0 }
      'P' { $ws.Range("A$r").Font.Color = 0x5A5A5A }
    }
    $r++
  }
  $r3 = $r - 1
  $ws.Cells($r, 1).Value2 = '확인'; $ws.Cells($r, 2).Value2 = '아마란스에 실제로 있는 금액'; SetN $ws.Cells($r, 3) $amrT
  $ws.Cells($r, 4).Formula = "=IF(ROUND(C$r3-C$r,0)=0,""일치 — ③ 계산과 장부 실제 금액 일치"",""불일치! ""&TEXT(C$r3-C$r,""#,##0"")&""원"")"
  $ws.Range("A$($r):E$($r)").Font.Color = 0x1E8449; $ws.Range("A$($r):E$($r)").Font.Bold = $true
  $ws.Range("C5:C$r").NumberFormat = '#,##0'
  $ws.Range("A4:E4").Font.Bold = $true; $ws.Range("A4:E4").Interior.Color = 0x6B4A2C; $ws.Range("A4:E4").Font.Color = 0xFFFFFF
  $b = $ws.Range("A4:E$r").Borders; foreach ($e in 7, 8, 9, 10, 11, 12) { $b.Item($e).LineStyle = 1; $b.Item($e).Color = 0xCCCCCC }
  $r += 2
  $ws.Cells($r, 1).Value2 = '기억할 것'; $ws.Cells($r, 1).Font.Bold = $true; $ws.Cells($r, 1).Font.Size = 14
  $tips = @(
    "① 영업이 판 물건 = MES(공장 출고)와 영업 표를 1대1로 맞출 때 쓰는 숫자 → 노빅스 'MES와 매출 대조' 탭",
    '② 매출 마감 결과 = 매달 우리가 마감하는 국내매출 (① + 아트라스콥코)',
    "③ 회사 장부 = 손익계산서·대표 보고에 쓰는 공식 국내매출 (② + 스크랩·가공비 같은 제품 아닌 매출, 선급금 처리 차이) → 노빅스 '매출액 (아마란스)' 탭",
    '셋 다 틀린 숫자가 아니라 넣는 범위가 다른 것. 달마다 숫자는 옆 시트 [달마다]에 있음.'
  )
  foreach ($t0 in $tips) { $r++; $ws.Cells($r, 1).Value2 = '•'; $ws.Cells($r, 2).Value2 = $t0 }
  $ws.Columns(1).ColumnWidth = 12; $ws.Columns(2).ColumnWidth = 30; $ws.Columns(3).ColumnWidth = 20; $ws.Columns(4).ColumnWidth = 75; $ws.Columns(5).ColumnWidth = 34
  $ws.Range("D5:E$r3").WrapText = $true; $ws.Range("A5:E$($r3 + 1)").VerticalAlignment = -4108
  # ---------- 시트 2: 달마다 ----------
  $w2 = $wb.Worksheets.Item(2); $w2.Name = '달마다'
  $w2.Cells(1, 1).Value2 = '달마다 국내매출 — ① 영업 → ② 매출 마감 → ③ 회사 장부(아마란스)'; $w2.Cells(1, 1).Font.Size = 16; $w2.Cells(1, 1).Font.Bold = $true
  $h2 = @('월', '① 영업이 판 물건', '+ 아트라스콥코', '② 매출 마감 결과', '+ 신우텍 스크랩·AL재', '+ STX 작년 수정분', '+ 알멕 외주가공비 등', '− 현대로템 선급금', '+ 현대로템 선급금 공제', '+ 끝자리', '③ 회사 장부 (계산)', '아마란스 실제', '일치')
  for ($i = 0; $i -lt $h2.Count; $i++) { $w2.Cells(3, $i + 1).Value2 = $h2[$i] }
  $rr = 4
  foreach ($q in $rowsM) {
    $w2.Cells($rr, 1).Value2 = "$($q.M)월"
    SetN $w2.Cells($rr, 2) $q.V.sale; SetN $w2.Cells($rr, 3) $q.V.atl; $w2.Cells($rr, 4).Formula = "=B$rr+C$rr"
    $col = 5; foreach ($k in 'shin', 'stx', 'almek', 'adv', 'ded', 'one') { if ($q.V[$k]) { SetN $w2.Cells($rr, $col) $q.V[$k] }; $col++ }
    $w2.Cells($rr, 11).Formula = "=D$rr+SUM(E$($rr):J$($rr))"; SetN $w2.Cells($rr, 12) $q.Amr
    $w2.Cells($rr, 13).Formula = "=IF(ROUND(K$rr-L$rr,0)=0,""일치"",""불일치 ""&TEXT(K$rr-L$rr,""#,##0""))"
    $rr++
  }
  $w2.Cells($rr, 1).Value2 = '합계'
  for ($cc = 2; $cc -le 12; $cc++) { $a1 = $w2.Cells(4, $cc).Address($false, $false); $a2 = $w2.Cells($rr - 1, $cc).Address($false, $false); $w2.Cells($rr, $cc).Formula = "=SUM($($a1):$($a2))" }
  $w2.Cells($rr, 13).Formula = "=IF(ROUND(K$rr-L$rr,0)=0,""일치"",""불일치"")"
  $w2.Range("B4:L$rr").NumberFormat = '#,##0'
  $w2.Range("A3:M3").Font.Bold = $true; $w2.Range("A3:M3").WrapText = $true; $w2.Range("A3:M3").Interior.Color = 0x6B4A2C; $w2.Range("A3:M3").Font.Color = 0xFFFFFF; $w2.Rows(3).RowHeight = 36
  $w2.Range("B4:B$rr").Interior.Color = 0xF7E8DA; $w2.Range("D4:D$rr").Interior.Color = 0xDDF2E2; $w2.Range("K4:K$rr").Interior.Color = 0x9ED6A9
  $w2.Range("A$($rr):M$($rr)").Font.Bold = $true; $w2.Range("H4:H$rr").Font.Color = 0x2B39C0; $w2.Range("M4:M$rr").Font.Color = 0x1E8449
  $b2 = $w2.Range("A3:M$rr").Borders; foreach ($e in 7, 8, 9, 10, 11, 12) { $b2.Item($e).LineStyle = 1; $b2.Item($e).Color = 0xCCCCCC }
  $w2.Columns(1).ColumnWidth = 7; for ($cc = 2; $cc -le 12; $cc++) { $w2.Columns($cc).ColumnWidth = 17 }; $w2.Columns(13).ColumnWidth = 10
  $w2.Cells($rr + 2, 1).Value2 = "빈칸 = 그달엔 없음. 빨간 숫자 = 빼는 금액. 아마란스 실제 = 분개장 국내매출(4130000) 그달 합계 ($(@($AJ.journals | % { $_.file }) -join ', '))."
  $w2.Cells($rr + 2, 1).Font.Color = 0x666666
  $w2.Activate(); $xl.ActiveWindow.SplitRow = 3; $xl.ActiveWindow.SplitColumn = 1; $xl.ActiveWindow.FreezePanes = $true
  $ws.Activate(); $xl.ActiveWindow.DisplayGridlines = $false
  $wb.SaveAs($tmp, 51); $wb.Close($false)
} finally { $xl.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
Move-Item -LiteralPath $tmp -Destination $Out -Force
"만듦: $Out ($mFrom~$($mTo)월, ① {0:N0} → ② {1:N0} → ③ {2:N0}, 아마란스 실제 {3:N0})" -f $TT.sale, ($TT.sale + $TT.atl), ($TT.sale + $TT.atl + $TT.shin + $TT.stx + $TT.almek + $TT.adv + $TT.ded + $TT.one), $amrT
