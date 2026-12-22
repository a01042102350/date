# 노빅스 오류 모음 엑셀 — 1월~ 이번 달 MES ↔ 국내영업 일별마감 1대1 대조 결과를 한 파일로 (보고·노빅스 입력용, 2026-12-14)
#   읽는 것: C:\ai\국내 해외 노빅스개발\YYYYMM\MES_영업_대조.json (MES_영업자료_1대1.ps1 -Json)
#   결과: C:\ai\국내 해외 노빅스개발\노빅스_오류모음.xlsx  (시트: 달별 요약 · 단가 소급 · 불량 · 확인 필요 · 영업 소급 줄 점검 · 불량 반품)
param([string]$Root = 'C:\ai\국내 해외 노빅스개발', [string]$Out = '')
$ErrorActionPreference = 'Stop'
if (-not $Out) { $Out = Join-Path $Root '노빅스_오류모음.xlsx' }
$D = @(Get-ChildItem -LiteralPath $Root -Directory | ? { $_.Name -match '^\d{6}$' } | sort Name | % { $jf = Join-Path $_.FullName 'MES_영업_대조.json'; if (Test-Path -LiteralPath $jf) { [IO.File]::ReadAllText($jf, [Text.Encoding]::UTF8) | ConvertFrom-Json } })
if (-not $D.Count) { throw '대조 결과(json)가 없음' }
$multiY = @($D | % { [math]::Floor([int]$_.ym / 100) } | select -Unique).Count -gt 1   # 해가 둘 이상(2027년~)이면 달 이름에 해를 붙임
function ML($ym) { if ($multiY) { "$([math]::Floor([int]$ym / 100))년 $([int]$ym % 100)월" } else { "$([int]$ym % 100)월" } }
function N($v) { if ($null -eq $v -or $v -is [Management.Automation.PSCustomObject] -or "$v" -eq '') { $null } else { [double]$v } }   # json 빈 값은 {} 로 옴

# ---- 표 만들기 ----
$sum = New-Object Collections.ArrayList; $price = New-Object Collections.ArrayList; $bad = New-Object Collections.ArrayList; $chk = New-Object Collections.ArrayList; $retro = New-Object Collections.ArrayList; $ret = New-Object Collections.ArrayList
foreach ($m in $D) {
  $st = @{}; foreach ($s in $m.steps) { $st[$s.key] = [double]$s.amount }
  $nIn = 0; $nNext = 0
  foreach ($c in $m.checks) {
    $inS = $c.inSale -ne $false; if ($inS) { $nIn++ } else { $nNext++ }
    foreach ($p in $c.parts) {
      $base = @((ML $m.ym), $c.cust, $(if ($c.pnM) { $c.pnM } else { $c.pnD }), $c.item)
      if (-not $inS) { [void]$chk.Add(@($base + @("다음 달로 넘긴 줄(이번 달 매출 아님): $($p.why)", (N $p.a), (($c.mes) -join ' / '), (($c.day) -join ' / '), $c.mesNo, $c.dayRows))) }
      elseif ($p.t -eq '단가') { [void]$price.Add(@($base + @((N $p.q), (N $p.um), (N $p.ud), ((N $p.ud) - (N $p.um)), (N $p.a), $c.judge, $c.mesNo, $c.dayRows))) }
      elseif ($p.t -eq '불량') { [void]$bad.Add(@($base + @((N $p.q), (N $p.um), (N $p.a), $p.why, (($c.mes) -join ' / '), (($c.day) -join ' / '), $c.mesNo, $c.dayRows))) }
      else { [void]$chk.Add(@($base + @($p.why, (N $p.a), (($c.mes) -join ' / '), (($c.day) -join ' / '), $c.mesNo, $c.dayRows))) }
    }
  }
  foreach ($r in $m.retro) { [void]$retro.Add(@((ML $m.ym), $r.cust, "$($r.item) $($r.pn)".Trim(), $r.row, $r.note, (N $r.q), (N $r.u), (N $r.a), (N $r.price), (N $r.ratio), $r.match, $r.judge)) }
  foreach ($r in $m.returns) { [void]$ret.Add(@((ML $m.ym), $r.cust, $r.items, (N $r.n), (N $r.q), (N $r.a), $r.dates, $r.note, $r.mix)) }
  $rb = @($m.retro | ? { $_.judge -match '^★' }).Count
  [void]$sum.Add(@((ML $m.ym), [double]$m.mesTot, [double]$m.saleTot, [double]$m.saleDom, [double]$m.saleJp, $st['carry'], $st['prev'], $st['ret'], $st['retro'], $st['claim'], $st['etc'], $st['jp'], $st['rep'], $st['chkP'], $st['chkB'], $st['chkQ'], $st['rnd'], ([double]$m.mesTot + [double](($m.steps | measure amount -Sum).Sum) - [double]$m.saleTot), $nIn, $nNext, "$($m.retro.Count - $rb)/$($m.retro.Count)"))
}

# ---- 아마란스 매출액 대조 (아마란스_매출대조.ps1 결과) ----
$amrS = New-Object Collections.ArrayList; $amrD = New-Object Collections.ArrayList
$amrF = Join-Path $Root '아마란스_매출대조.json'
if (Test-Path -LiteralPath $amrF) {
  $AMR = [IO.File]::ReadAllText($amrF, [Text.Encoding]::UTF8) | ConvertFrom-Json
  foreach ($x in $AMR.months) {
    $ml = ML $x.ym
    if ($x.partial) {
      [void]$amrS.Add(@($ml, $null, $null, $null, "분개장에 아직 다 안 들어옴 (쓴 분개장 받은 때 $($x.jexp))", [double]$x.dom.ours, $null, [double]$x.exp.ours, $null, $null, ''))
      [void]$amrD.Add(@($ml, '', '분개장에 아직 다 안 들어옴', '', $null, "받은 분개장($($x.jfile))에 $ml 전표가 아직 다 안 들어 있음 — 그달 자동전표까지 들어간 분개장을 받으면 다시 맞춰 봄"))
      continue
    }
    $un = [double]$x.dom.unexplained + [double]$x.exp.unexplained
    [void]$amrS.Add(@($ml, [double]$x.dom.amr, [double]$x.exp.amr, ([double]$x.dom.amr + [double]$x.exp.amr), $(if ($x.status -eq '맞음') { '일치' } else { $x.status }), [double]$x.dom.ours, [double]$x.dom.diff, [double]$x.exp.ours, [double]$x.exp.diff, $un, (@($x.notes | % { "$($_.side): $($_.text)" }) -join ' / ')))
    foreach ($sd0 in @(@('국내', $x.dom, '매출 마감 국내매출', '아마란스 국내매출'), @('해외', $x.exp, '회계 수출 파일 해외매출', '아마란스 국외매출'))) {
      $p = $sd0[1]
      [void]$amrD.Add(@($ml, $sd0[0], "출발: $($sd0[2])", '', [double]$p.ours, ''))
      foreach ($w in $p.why) { [void]$amrD.Add(@($ml, $sd0[0], $(if ($w.red) { '설명 안 됨' } else { $w.kind }), $w.cust, [double]$w.a, $w.text)) }
      [void]$amrD.Add(@($ml, $sd0[0], "도착: $($sd0[3])", '', [double]$p.amr, $(if ([double]$p.unexplained) { "설명 안 된 금액 $('{0:N0}' -f [double]$p.unexplained)원 포함" } else { '일치' })))
    }
    foreach ($n0 in $x.notes) { [void]$amrD.Add(@($ml, $n0.side, '사람이 정한 것', '', $null, $n0.text)) }
  }
}

$sheets = @(
  @{ N = '달별 요약'; H = @('월', 'MES 국내 출고', '영업 매출(신코·코마츠 포함)', '그중 국내', '그중 신코·코마츠', '① 다음 달로 넘김', '② 지난달 이전 출고분', '③ 반품', '④ 영업 단가 소급 줄', '불량 클레임', '⑤ 물건 없이 청구(금형비 등)', '⑥ 신코·코마츠 환율', '⑦ 교체품', '⑧-1 단가 다름', '⑧-2 불량', '⑧-3 확인 필요', '원 미만 반올림', '안 맞는 금액(0이어야 함)', '확인할 건수', '다음 달로 넘긴 확인 건수', '영업 소급 줄(일치/전체)'); R = $sum; Money = @(2..18) }
  @{ N = '단가 소급'; H = @('월', '거래처', '품번', '품명', '수량', 'MES 단가', '계산서 단가(맞는 단가)', '1개당 차이', '소급분', '근거 · 설명', 'MES NO', '일별마감 행'); R = $price; Money = @(5, 6, 7, 8, 9) }
  @{ N = '불량'; H = @('월', '거래처', '품번', '품명', '불량 수량', 'MES 1개 금액', '금액(영업 − MES)', '내용', 'MES에는', '영업 자료에는', 'MES NO', '일별마감 행'); R = $bad; Money = @(5, 6, 7) }
  @{ N = '확인 필요'; H = @('월', '거래처', '품번', '품명', '무엇이 다른가', '금액(영업 − MES)', 'MES에는', '영업 자료에는', 'MES NO', '일별마감 행'); R = $chk; Money = @(6) }
  @{ N = '영업 소급 줄 점검'; H = @('월', '거래처', '품목', '일별마감 행', '비고', '소급 수량', '1개당 차이', '소급 금액', '제품 1개 값', '제품값의 비율', '판 수량과 일치', '판단'); R = $retro; Money = @(6, 7, 8, 9) }
  @{ N = '불량 반품'; H = @('월', '거래처', '품목', '줄 수', '돌아온 수량', '금액', '날짜', '영업 비고', '확인'); R = $ret; Money = @(4, 5, 6) }
)
if ($amrS.Count) {
  $sheets = @(@{ N = '매출액(아마란스)'; H = @('월', '국내매출(아마란스)', '해외매출(아마란스)', '합계(아마란스)', '아마란스와 일치', '매출 마감 국내매출', '국내 차이(아마란스 − 매출 마감)', '회계 해외매출', '해외 차이', '설명 안 된 금액', '맞추려고 사람이 정한 것'); R = $amrS; Money = @(2, 3, 4, 6, 7, 8, 9, 10); NoTot = $true }
    @{ N = '아마란스와 다른 이유'; H = @('월', '구분', '단계 · 이유', '거래처', '금액', '설명'); R = $amrD; Money = @(5); NoTot = $true }) + $sheets
}
# ---- 사람 체크 (노빅스.html 작업표 '체크 저장' 파일 → 국내 해외 노빅스개발\노빅스_체크\*.json, 같은 줄은 가장 나중 것) ----
$hum = New-Object Collections.ArrayList; $chkDir = Join-Path $Root '노빅스_체크'
if (Test-Path -LiteralPath $chkDir) {
  $mapH = [ordered]@{}
  foreach ($cf in @(Get-ChildItem -LiteralPath $chkDir -File -Filter '*.json' | sort Name)) {
    $cj = [IO.File]::ReadAllText($cf.FullName, [Text.Encoding]::UTF8) | ConvertFrom-Json
    foreach ($it in @($cj.items)) { if (-not "$($it.when)") { continue }; $old = $mapH[$it.key]; if (-not $old -or "$($it.when)" -ge "$($old.it.when)") { $mapH[$it.key] = @{ it = $it; file = $cf.Name } } }
  }
  $ox = { param($v) if ([int]("0$v")) { '☑' } else { '' } }
  foreach ($e in @($mapH.Values | sort { $_.it.ym }, { $_.it.cust })) { $it = $e.it; [void]$hum.Add(@((ML $it.ym), $it.cust, $it.pn, $it.item, $it.tool, (N $it.q), (N $it.um), (N $it.ud), (N $it.nu), (N $it.diff), (& $ox $it.m.p), (& $ox $it.m.b), (& $ox $it.m.n), (& $ox $it.m.d), $it.memo, $it.who, $it.when, $e.file)) }   # 같은 제품·관세·툴링비 칸은 뺌 (2026-12-22 사용자)
}
# ---- MES 수정 (노빅스.html MES 탭에서 고친 줄 — 같은 저장 파일의 mes 부분, 같은 줄은 가장 나중 것) ----
$mesH = New-Object Collections.ArrayList
if (Test-Path -LiteralPath $chkDir) {
  $mapM = [ordered]@{}
  foreach ($cf in @(Get-ChildItem -LiteralPath $chkDir -File -Filter '*.json' | sort Name)) {
    $cj = [IO.File]::ReadAllText($cf.FullName, [Text.Encoding]::UTF8) | ConvertFrom-Json
    foreach ($it in @($cj.mes)) { if (-not $it -or -not "$($it.when)") { continue }; $old = $mapM[$it.key]; if (-not $old -or "$($it.when)" -ge "$($old.it.when)") { $mapM[$it.key] = @{ it = $it; file = $cf.Name } } }
  }
  $fb = { param($v, $b) if (([int]("0$v")) -band $b) { '☑' } else { '' } }
  foreach ($e in @($mapM.Values | sort { $_.it.ym }, { [int](("$($_.it.no)" -split '-')[0]) })) { $it = $e.it; $da = $(if ($null -ne $it.a -and $null -ne $it.a0) { [double]$it.a - [double]$it.a0 } else { $null })
    [void]$mesH.Add(@((ML $it.ym), "$($it.no)", $it.date, $it.g, $it.cust, $it.pn, $it.item, (N $it.q0), (N $it.q), (N $it.u0), (N $it.u), (N $it.a0), (N $it.a), (N $da), (& $fb $it.f 32), (& $fb $it.f 1), (& $fb $it.f 2), $(if ([int]("0$($it.d)")) { '☑' } else { '' }), $it.memo, $it.who, $it.when, $e.file)) }
}
if ($mesH.Count) { $sheets = @($sheets) + @(@{ N = 'MES 수정'; H = @('월', 'NO', '출고일', '구분', '고객사', '품번', '품명', '원래 수량', '수량', '원래 단가', '단가', '원래 금액', '금액', '금액 차이', '단가 소급', '불량', '이월', '변경 완료', '메모', '담당자', '언제', '파일'); R = $mesH; Money = @(8, 9, 10, 11, 12, 13, 14); NoTot = $true }) }
if ($hum.Count) { $sheets = @($sheets) + @(@{ N = '사람 체크'; H = @('월', '거래처', '품번', '품명', '도구 판단', '수량', 'MES 단가', '영업 단가', '바꿀 단가', '바꾼 단가로 차액', '단가 소급', '불량', '이월', '변경 완료', '메모', '담당자', '언제', '파일'); R = $hum; Money = @(6, 7, 8, 9, 10); NoTot = $true }) }   # '작업자' → '담당자' (2026-12-22, 화면 노빅스.html과 같은 말 — 12/21 사용자가 화면 글자를 '담당자'로 바꿈)

$tmp = Join-Path $env:TEMP ("노빅스_오류모음_{0}.xlsx" -f (Get-Date -Format 'HHmmss'))
$xl = New-Object -ComObject Excel.Application
# (2026-12-22) 새로 띄운 빈 엑셀이어야 함 — 이미 열린 엑셀 창에 붙었으면(통합 문서가 있음) 숨기기·닫기 전에 멈춤: 사용자가 열어 둔 엑셀을 건드리지 않게
if ($xl.Workbooks.Count -gt 0) { [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null; throw '이미 열려 있는 엑셀 창에 붙어서 멈춤 — 열어 둔 엑셀을 건드리지 않으려고 아무것도 안 했음 (엑셀을 모두 닫고 다시 실행)' }
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Add(); while ($wb.Worksheets.Count -lt $sheets.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
  for ($k = 0; $k -lt $sheets.Count; $k++) {
    $sd = $sheets[$k]; $ws = $wb.Worksheets.Item($k + 1); $ws.Name = $sd.N
    $nc = $sd.H.Count; $nr = $sd.R.Count + 1
    $a = New-Object 'object[,]' $nr, $nc
    for ($j = 0; $j -lt $nc; $j++) { $a[0, $j] = [string]$sd.H[$j] }
    for ($i = 0; $i -lt $sd.R.Count; $i++) { $row = $sd.R[$i]; for ($j = 0; $j -lt $nc; $j++) { $v = $row[$j]; $a[($i + 1), $j] = $(if ($null -eq $v) { $null } elseif ($v -is [double] -or $v -is [int] -or $v -is [long] -or $v -is [decimal]) { [double]$v } else { [string]$v }) } }
    $rg = $ws.Range($ws.Cells(1, 1), $ws.Cells($nr, $nc)); $rg.Value2 = $a
    $hd = $ws.Range($ws.Cells(1, 1), $ws.Cells(1, $nc)); $hd.Font.Bold = $true; $hd.Interior.Color = 0xF8EEE8; $hd.WrapText = $true
    foreach ($cn in $sd.Money) { $ws.Columns($cn).NumberFormat = '#,##0' }
    $fmtU = { param($cn) $frac = @($sd.R | ? { $null -ne $_[$cn - 1] -and [math]::Abs([double]$_[$cn - 1] - [math]::Round([double]$_[$cn - 1])) -gt 0.0001 }).Count; $ws.Columns($cn).NumberFormat = $(if ($frac) { '#,##0.00' } else { '#,##0' }) }   # 원 미만 단가가 있을 때만 소수 둘째 자리
    if ($sd.N -eq '영업 소급 줄 점검') { $ws.Columns(10).NumberFormat = '0.0%'; & $fmtU 7 }
    if ($sd.N -eq '단가 소급') { foreach ($cn in 6, 7, 8) { & $fmtU $cn } }
    if ($sd.N -eq '불량') { & $fmtU 6 }
    if ($sd.R.Count -and $sd.N -ne '달별 요약' -and -not $sd.NoTot) {   # 합계 줄
      $tr = $nr + 1; $ws.Cells($tr, 1).Value2 = "합계 $($sd.R.Count)건"
      foreach ($cn in $sd.Money) { if ($sd.N -eq '단가 소급' -and $cn -in 6, 7, 8) { continue }; if ($sd.N -eq '영업 소급 줄 점검' -and $cn -in 7, 9) { continue }; if ($sd.N -eq '불량' -and $cn -eq 6) { continue }; $ws.Cells($tr, $cn).Formula = "=SUM($($ws.Cells(2, $cn).Address($false, $false)):$($ws.Cells($nr, $cn).Address($false, $false)))" }
      $ws.Range($ws.Cells($tr, 1), $ws.Cells($tr, $nc)).Font.Bold = $true }
    $ws.Columns.AutoFit() | Out-Null
    for ($j = 1; $j -le $nc; $j++) { if ($ws.Columns($j).ColumnWidth -gt 60) { $ws.Columns($j).ColumnWidth = 60; $ws.Columns($j).WrapText = $true } }
    $ws.Activate(); $xl.ActiveWindow.SplitRow = 1; $xl.ActiveWindow.FreezePanes = $true
    $rg.AutoFilter() | Out-Null
  }
  $wb.Worksheets.Item(1).Activate()
  $wb.SaveAs($tmp, 51); $wb.Close($false)
} finally { $xl.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
Move-Item -LiteralPath $tmp -Destination $Out -Force
"만듦: $Out (단가 소급 $($price.Count) · 불량 $($bad.Count) · 확인 필요 $($chk.Count) · 영업 소급 줄 $($retro.Count) · 불량 반품 $($ret.Count))"
