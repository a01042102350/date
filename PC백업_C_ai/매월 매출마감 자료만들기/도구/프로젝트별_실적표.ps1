# 프로젝트별 실적표 만들기 — 매달 (버튼 ⑨, 2026-12-07~)
# 사용: powershell -ExecutionPolicy Bypass -File 프로젝트별_실적표.ps1 -YM 202611 [-Journal 분개장.xlsx]
# 결과 파일 "YYYY년 수출 (YYYY.MM)_M월반영.xlsx" 에 시트 2장을 만든다 (지난달 시트를 복사해 숫자만 이번 달 값으로 — 모양은 그대로)
#  ① 'M월 수출매출(프로젝트별)'
#     - 위 표(해외) = ⑦ 해외매출 자동전표의 국외매출(4140000) 줄을 거래처(표의 줄)·프로젝트(칸)별로 합침
#         칸: 사형 101 / 자동 102 / 금형1 201 / 금형2(앨리슨) 202 / 가공1 401 / 가공2 402 / 가공3 403 / 그 밖 = 기타
#         줄: 툴링비·관세 인보이스는 '거래처(툴링)' 줄, 신코 스크랩은 '신코 스크랩' 줄, 처음 보는 거래처는 줄을 새로 넣고 알림
#     - 아래 표(국내 손 전표: Atlas Copco·신우택) = 아마란스 분개장(ACA0050…xlsx)의 국내매출(4130000) 줄
#         분개장에 아트라스가 없으면 해외영업팀 '인보이스별 상세'의 ATLAS COPCO 시트로 채움
#     - 오른쪽 메모 '국내매출' = ⑧ 국내매출 자동전표 합계
#  ② 'M월 국내매출(프로젝트별)' = ⑧ 국내매출 자동전표의 국내매출(4130000) 줄을 라인별 매출확정 업체 이름별로 (⑧을 아직 안 했으면 건너뛰고 알림)
#  다시 누르면 이번 달 시트 2장을 새로 만듦(비고 칸 입력은 줄 이름별로 되살림). 원래 파일은 백업 폴더에 복사본.
#  분개장은 C:\ai 밖으로 올라가지 않는 법인카드 마감 폴더에서 읽기만 함(복사하지 않음).
#  시험용: -Folder 다른폴더(결과 파일 복사본이 있는 곳) -ExpCsv 해외전표줄.csv -DomCsv 국내전표줄.csv
param([Parameter(Mandatory = $true)][string]$YM, [string]$Journal, [string]$Folder, [string]$ExpCsv, [string]$DomCsv)
$ErrorActionPreference = 'Stop'
$root = 'C:\ai\매월 매출마감 자료만들기'
. 'C:\ai\도구\엑셀없이_xlsx읽기.ps1'
$Y = [int]$YM.Substring(0, 4); $M = [int]$YM.Substring(4, 2); $cur = [DateTime]::new($Y, $M, 1); $prv = $cur.AddMonths(-1)
$MM = $cur.ToString('MM'); $ym4 = $cur.ToString('yyMM'); $pMon = $prv.Month
$monthDir = if ($Folder) { $Folder } else { Join-Path $root $YM }
$resF = Join-Path $monthDir "$($Y)년 수출 ($($Y).$($MM))_$($M)월반영.xlsx"
$expName = "$($M)월 수출매출(프로젝트별)"; $domName = "$($M)월 국내매출(프로젝트별)"
$newSheet = $cur.ToString('yy') + '.' + $MM + '(NEW)'
$workDir = Join-Path $monthDir '작업'; $bakDir = Join-Path $monthDir '백업'
New-Item -ItemType Directory -Force $workDir, $bakDir | Out-Null
$logF = Join-Path $workDir '프로젝트별_실행기록.txt'; $doneF = Join-Path $workDir '프로젝트별_결과.txt'; $U8 = New-Object Text.UTF8Encoding($true)
[IO.File]::WriteAllText($logF, "$($Y)년 $($M)월 프로젝트별 실적표 ($(Get-Date -f 'yyyy-MM-dd HH:mm:ss'))`r`n", $U8); if (Test-Path $doneF) { Remove-Item $doneF }
function Say([string]$t, [string]$c = 'Gray') { Write-Host $t -ForegroundColor $c; [IO.File]::AppendAllText($logF, "$t`r`n", $U8) }
function Done([string]$st, [string]$msg) { [IO.File]::WriteAllText($doneF, "$st`r`n$msg", $U8) }
$NOTES = New-Object Collections.Generic.List[string]
function Note([string]$lvl, [string]$t) { $NOTES.Add("[$lvl] $t") | Out-Null; Say "  [$lvl] $t" $(switch ($lvl) { '에러' { 'Red' } '알림' { 'Yellow' } default { 'DarkGray' } }) }
function NK($s) { ("$s" -replace '[\s\u3000]', '') }
function Num($v) { if ($null -eq $v -or "$v".Trim() -eq '') { return 0.0 }; if ($v -is [double]) { return $v }; $d = 0.0; if ([double]::TryParse(("$v" -replace '[,\s]', ''), [ref]$d)) { $d } else { 0.0 } }
function Won($v) { '{0:N0}' -f [double]$v }
function Locked($f) { if (-not (Test-Path -LiteralPath $f)) { return $false }; try { $h = [IO.File]::Open($f, 'Open', 'ReadWrite', 'None'); $h.Close(); $false } catch { $true } }
# 프로젝트 → 표의 칸 (B=2 사형, C=3 자동, D=4 금형1, E=5 금형2, G=7 가공1, H=8 가공2, I=9 가공3, J=10 기타)
$COLOF = @{ '101' = 2; '102' = 3; '201' = 4; '202' = 5; '401' = 7; '402' = 8; '403' = 9 }
$NUMCOLS = @(2, 3, 4, 5, 7, 8, 9, 10)

$xl = $null; $code = 1
try {
  Say "══ $($Y)년 $($M)월 프로젝트별 실적표 ══" 'Cyan'
  # ───────── ① 자료 읽기 ─────────
  Say '① 자료 읽기' 'Cyan'
  if (-not (Test-Path -LiteralPath $resF)) { throw "결과 파일이 없습니다: $([IO.Path]::GetFileName($resF)) — '③ 결과 만들기'를 먼저 눌러 주세요." }
  if (Locked $resF) { throw "결과 파일 '$([IO.Path]::GetFileName($resF))'이(가) 엑셀에서 열려 있습니다. 저장하고 닫은 뒤 다시 눌러 주세요." }

  # 해외: ⑦ 해외매출 자동전표 줄
  $vcsv = if ($ExpCsv) { $ExpCsv } else { Join-Path $root "해외자동전표\$YM\해외매출_자동전표_$($YM)_줄.csv" }
  if (-not (Test-Path -LiteralPath $vcsv)) { throw "해외매출 자동전표가 아직 없습니다. '⑦ 해외매출 자동전표'를 먼저 눌러 주세요. (없는 파일: 해외자동전표\$YM\해외매출_자동전표_$($YM)_줄.csv)" }
  $EXL = @(Import-Csv -LiteralPath $vcsv -Encoding UTF8 | Where-Object { "$($_.계정과목)" -eq '4140000' })
  if ($EXL.Count -eq 0) { throw "해외매출 자동전표에 국외매출(4140000) 줄이 없습니다. '⑦ 해외매출 자동전표'를 다시 눌러 주세요." }
  $exlSum = ($EXL | ForEach-Object { Num $_.계정금액 } | Measure-Object -Sum).Sum
  Say "  ⑦ 해외매출 자동전표: 국외매출 $($EXL.Count)줄, 합계 $(Won $exlSum)원 ($((Get-Item -LiteralPath $vcsv).LastWriteTime.ToString('MM-dd HH:mm')) 만든 것)"
  # 표의 줄 이름 정하기 (10월 표와 같은 규칙)
  function RowOf($x) { $n = "$($x.거래처명)"; $tool = "$($x.인보이스)" -match '툴링'; $duty = "$($x.인보이스)" -match '관세'
    if ($n -like 'ALLISON*') { if ($tool -or $duty) { return @('Allison(툴링,관세)', '  Allison(툴링,관세)', 'tool') } else { return @('Allison', '  Allison', 'cust') } }
    if ($n -like 'MERCURY*') { if ($tool) { return @('Mercury(툴링)', '  Mercury(툴링)', 'tool') } else { return @('Mercury', '  Mercury', 'cust') } }
    if ($n -like 'POLARIS*') { if ($tool) { return @('POLARIS(툴링)', '  POLARIS(툴링)', 'tool') } else { return @('Polaris', '   Polaris', 'cust') } }
    if ($n -like 'MEPPI*') { if ($tool) { return @('MEPPI(툴링)', '  MEPPI(툴링)', 'tool') } else { return @('MEPPI', '　MEPPI', 'cust') } }
    if ($n -like 'SINKO*') { if ("$($x.적요)" -match '스크랩$') { return @('SINKOINDLTD(신코)스크랩', 'SINKO IND LTD(신코)스크랩', 'jp') } else { return @('SINKOINDLTD(신코)', 'SINKO IND LTD(신코)', 'jp') } }
    if ($n -like 'JS TECH*') { return @('JSTECH(코마츠)', 'JS TECH (코마츠)', 'jp') }
    if ($n -like 'APPLIED*') { return @('Mic', '　Mic', 'cust') }
    if ($n -like 'EMERSON*') { return @('Emerson', '   Emerson', 'cust') }
    if ($n -like 'SAM*') { return @('Sam', '　Sam', 'cust') }
    if ($n -like 'BERGEN*') { return @('Bergenengine', '　Bergen engine', 'cust') }
    if ($n -like 'DOMETIC*') { return @('Dometic', '　Dometic ', 'cust') }
    $nm = ($n -replace '\s+', ' ').Trim(); if ($tool -or $duty) { return @((NK "$nm(툴링)"), "  $nm(툴링)", 'tool') }; @((NK $nm), "　$nm", 'cust') }
  $VAL = [ordered]@{}; $DISP = @{}; $KIND = @{}; $otherPj = @()
  foreach ($x in $EXL) { $ro = RowOf $x; $k = $ro[0]
    if (-not $VAL.Contains($k)) { $VAL[$k] = @{}; $DISP[$k] = $ro[1]; $KIND[$k] = $ro[2] }
    $c = $COLOF["$($x.프로젝트)"]; if (-not $c) { $c = 10; $otherPj += "$($x.인보이스) 프로젝트 '$($x.프로젝트)' $(Won $x.계정금액)원" }
    $VAL[$k][$c] = [double]$VAL[$k][$c] + (Num $x.계정금액) }
  if ($otherPj) { Note '알림' "국외매출 프로젝트가 사형·자동·금형·가공이 아니라 '기타' 칸에 넣은 줄: $($otherPj -join ' / ')" }

  # 국내: ⑧ 국내매출 자동전표 줄 (없으면 국내 시트·국내매출 메모는 건너뜀)
  $dcsv = if ($DomCsv) { $DomCsv } else { Join-Path $root "국내자동전표\$YM\국내매출_자동전표_$($YM)_줄.csv" }
  $DOM = $null; $domSum = $null; $domVch = 0
  if (Test-Path -LiteralPath $dcsv) {
    $DL = @(Import-Csv -LiteralPath $dcsv -Encoding UTF8 | Where-Object { "$($_.계정과목)" -eq '4130000' })
    $hasName = ($DL.Count -gt 0) -and ($DL[0].PSObject.Properties.Name -contains '라인별이름')
    $DOM = [ordered]@{}
    foreach ($x in ($DL | Sort-Object { [int](Num $_.순서) }, { [int](Num $_.작성번호) }, { [int](Num $_.라인순번) })) {
      $nm = if ($hasName -and "$($x.라인별이름)".Trim()) { ("$($x.라인별이름)" -replace '\s*\((\d+일|말일)\)', '').Trim() } else { "$($x.거래처명)".Trim() }
      $k = NK $nm; if (-not $DOM.Contains($k)) { $DOM[$k] = @{ 이름 = $nm; 값 = @{}; 기타 = @() } }
      $pj = "$($x.프로젝트)"; $c = switch ($pj) { '101' { 2 } '102' { 3 } '201' { 4 } '403' { 6 } default { 0 } }
      if ($c) { $DOM[$k]['값'][$c] = [double]$DOM[$k]['값'][$c] + (Num $x.계정금액) } else { $DOM[$k]['기타'] = @($DOM[$k]['기타']) + "프로젝트 $pj $(Won $x.계정금액)원" } }
    $domSum = ($DL | ForEach-Object { Num $_.계정금액 } | Measure-Object -Sum).Sum
    $domVch = @($DL | ForEach-Object { "$($_.작성일자)|$($_.작성번호)" } | Select-Object -Unique).Count
    Say "  ⑧ 국내매출 자동전표: 국내매출 $($DL.Count)줄, 전표 $($domVch)장, 업체 $($DOM.Count)곳, 합계 $(Won $domSum)원$(if (-not $hasName) { ' (업체 이름 칸이 없는 예전 기록이라 아마란스 거래처 이름으로 묶음 — ⑧을 다시 누르면 라인별 매출확정 이름으로 나뉨)' })"
    foreach ($k in $DOM.Keys) { if ($DOM[$k].기타) { Note '알림' "국내 $($DOM[$k].이름): 사형·자동·금형·가공3이 아닌 줄이 있어 표에 못 넣고 비고에 적었습니다 — $($DOM[$k].기타 -join ', ')" } } }
  else { Note '알림' "국내매출 자동전표가 아직 없어 '$domName' 시트와 수출 시트 오른쪽 '국내매출' 메모는 비워 두었습니다. 국내 자료를 넣고 '⑧ 국내매출 자동전표' → '⑨ 프로젝트별 실적표'를 다시 눌러 주세요." }

  # 국내 손 전표(아트라스·신우텍): 아마란스 분개장
  $jFiles = @()
  if ($Journal) { $jFiles = @($Journal) } else {
    $cardBooks = @(Get-ChildItem -LiteralPath 'C:\ai' -Directory -Filter '법인카드 마감*' -ErrorAction SilentlyContinue | ForEach-Object { Get-ChildItem -LiteralPath $_.FullName -Directory -Filter '장부*' -ErrorAction SilentlyContinue } | ForEach-Object { $_.FullName })
    foreach ($d in @(@($monthDir, (Join-Path $root "국내자동전표\$YM")) + $cardBooks)) {
      if (Test-Path -LiteralPath $d) { $jFiles += @(Get-ChildItem -LiteralPath $d -File -Filter 'ACA0050*.xlsx' -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike '~$*' }) } }
    $jFiles = @($jFiles | Sort-Object LastWriteTime -Descending | Select-Object -First 3 | ForEach-Object { $_.FullName }) }
  $HAND = @{}; $handSrc = @{}; $jUsed = $null; $jOthers = @()
  foreach ($jf in $jFiles) {
    $jx = Read-Xlsx $jf; $hd = ($jx.Rows | Where-Object { $_.R -eq 1 }).Cells; $hi = @{}
    for ($i = 0; $i -lt $hd.Count; $i++) { $h = NK $hd[$i]; if ($h -and -not $hi.ContainsKey($h)) { $hi[$h] = $i } }
    if (-not ($hi.ContainsKey('계정과목코드') -and $hi.ContainsKey('작성일') -and $hi.ContainsKey('대변금액') -and $hi.ContainsKey('거래처명'))) { Say "  분개장 모양이 아니라 건너뜀: $([IO.Path]::GetFileName($jf))"; continue }
    $mon = @($jx.Rows | Where-Object { $_.R -gt 1 -and "$($_.Cells[$hi['작성일']])" -like "$($Y)-$($MM)-*" })
    if ($mon.Count -eq 0) { Say "  분개장에 $($M)월 전표가 없어 건너뜀: $([IO.Path]::GetFileName($jf))"; continue }
    $jUsed = $jf; $dts = @($mon | ForEach-Object { "$($_.Cells[$hi['작성일']])" } | Sort-Object)
    Say "  분개장: $([IO.Path]::GetFileName($jf)) ($($dts[0]) ~ $($dts[-1]), $($mon.Count)줄)"
    foreach ($r0 in $mon) { $cl = $r0.Cells; if ("$($cl[$hi['계정과목코드']])" -ne '4130000') { continue }
      $who = "$($cl[$hi['거래처명']])".Trim(); $amt = (Num $cl[$hi['대변금액']]) - (Num $cl[$hi['차변금액']])
      $pj = if ($hi.ContainsKey('프로젝트코드')) { "$($cl[$hi['프로젝트코드']])".Trim() } else { '' }
      $when = "$($cl[$hi['작성일']]) #$($cl[$hi['작성번호']])"
      $rk = if ($who -match '아트라스|ATLAS') { 'AtlasCopco' } elseif ($who -match '신우텍|신우택' -and $who -notmatch '테크윈') { '신우택' } else { $null }
      if (-not $rk) { $jOthers += [pscustomobject]@{ 거래처 = $who; 금액 = $amt; 언제 = $when; 적요 = "$($cl[$hi['적요']])".Trim() }; continue }
      $c = $COLOF[$pj]; if (-not $c) { $c = 10; Note '알림' "분개장 $when $who 프로젝트 '$pj'(사형·자동·금형·가공 아님) $(Won $amt)원은 '기타' 칸에 넣었습니다." }
      if (-not $HAND.ContainsKey($rk)) { $HAND[$rk] = @{}; $handSrc[$rk] = @() }
      $HAND[$rk][$c] = [double]$HAND[$rk][$c] + $amt; if ($handSrc[$rk] -notcontains $when) { $handSrc[$rk] += $when } }
    break }
  if (-not $jUsed) { Note '알림' "아마란스 분개장(ACA0050…xlsx, $($M)월 전표가 든 것)을 찾지 못해 아래 표 신우택 줄을 비워 두었습니다. 분개장을 법인카드 마감 폴더의 장부 폴더에 넣고 다시 눌러 주세요." }
  foreach ($k in 'AtlasCopco', '신우택') { if ($HAND.ContainsKey($k)) { $tt = 0.0; foreach ($v0 in $HAND[$k].Values) { $tt += $v0 }; Say "  손 전표 $k : $(Won $tt)원 (분개장 $($handSrc[$k] -join ', '))" } }

  # 아트라스: 인보이스별 상세 'ATLAS COPCO' 시트 (분개장에 없을 때 쓰고, 있으면 서로 맞는지 봄)
  $ATD = $null; $detF = @(Get-ChildItem -LiteralPath $monthDir -File | Where-Object { $_.Name -like '*인보이스별 상세*' -and $_.Name -notlike '~$*' } | Sort-Object LastWriteTime -Descending | Select-Object -First 1 | ForEach-Object { $_.FullName })[0]

  $xl = New-Object -ComObject Excel.Application; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false; $xl.AskToUpdateLinks = $false
  if ($detF) { $wbA = $xl.Workbooks.Open($detF, 0, $true); $sa = $null; foreach ($s0 in $wbA.Worksheets) { if ($s0.Name -match 'ATLAS') { $sa = $s0 } }
    if ($sa) { $av = $sa.Range('O1:Z80').Value2; $hr = 0; $ic = 0
      for ($r = 1; $r -le 80 -and -not $hr; $r++) { for ($c = 1; $c -le 12; $c++) { if ((NK $av[$r, $c]) -eq '인보이스') { $hr = $r; $ic = $c; break } } }
      if ($hr) { $acol = @{}; for ($c = 1; $c -le 12; $c++) { $h = NK $av[$hr, $c]
          $t = switch -regex ($h) { '^사형' { 2 } '^자동' { 3 } '^금형' { 4 } '^가공1' { 7 } '^가공2' { 8 } '^가공3' { 9 } default { 0 } }; if ($t -and -not $acol.ContainsKey($t)) { $acol[$t] = $c } }
        $ATD = @{}; for ($r = $hr + 1; $r -le 80; $r++) { $iv = NK $av[$r, $ic]; if (-not $iv -or $iv -notmatch '[A-Za-z]') { continue }
          foreach ($t in $acol.Keys) { $ATD[$t] = [double]$ATD[$t] + (Num $av[$r, $acol[$t]]) } } } }
    $wbA.Close($false) }
  if ($ATD) { $adt = 0.0; foreach ($v0 in $ATD.Values) { $adt += $v0 }
    if (-not $HAND.ContainsKey('AtlasCopco')) { if ($adt) { $HAND['AtlasCopco'] = $ATD; Note '참고' "아트라스는 분개장에 아직 전표가 없어 인보이스별 상세 ATLAS COPCO 시트로 채웠습니다($(Won $adt)원)." } }
    else { $hdt = 0.0; foreach ($v0 in $HAND['AtlasCopco'].Values) { $hdt += $v0 }; $akeys = @(@($ATD.Keys) + @($HAND['AtlasCopco'].Keys) | Select-Object -Unique)
      $diff = @(foreach ($t in $akeys) { if ([Math]::Abs([double]$ATD[$t] - [double]$HAND['AtlasCopco'][$t]) -ge 1) { $t } })
      if ($diff) { Note '알림' "아트라스: 분개장 전표 $(Won $hdt)원과 인보이스별 상세 ATLAS COPCO 시트 $(Won $adt)원이 라인별로 다릅니다. 표에는 분개장(실제 전표) 값을 넣었습니다." } } }

  # ───────── ② 결과 파일에 시트 만들기 ─────────
  Say '② 시트 만들기' 'Cyan'
  $ts = Get-Date -f yyyyMMdd_HHmmss
  Copy-Item -LiteralPath $resF (Join-Path $bakDir "$([IO.Path]::GetFileNameWithoutExtension($resF))_프로젝트별넣기전_$ts.xlsx")
  $tmpF = Join-Path $workDir "프로젝트별_만드는중_$ts.xlsx"; Copy-Item -LiteralPath $resF $tmpF -Force   # 끝까지 성공해야 결과 파일과 바꿈
  $wb = $xl.Workbooks.Open($tmpF)
  if ($wb.ReadOnly) { throw '결과 파일이 읽기 전용으로 열렸습니다.' }
  # 결과 시트 당월매출과 ⑦ 합계 비교(⑦ 뒤에 ③을 다시 만들었는지)
  $rs = $null; foreach ($s0 in $wb.Worksheets) { if ((NK $s0.Name) -eq (NK $newSheet)) { $rs = $s0 } }
  if ($rs) { $rv = $rs.Range('A1:K800').Value2; $tJ = $null; $atJ = 0.0; $st0 = 1
    for ($r = 1; $r -le 120; $r++) { if ((NK $rv[$r, 1]) -match '^◆') { $st0 = $r; break } }
    for ($r = $st0; $r -le 800; $r++) { $a = NK $rv[$r, 1]; if ($a -match '^총계') { $tJ = Num $rv[$r, 10]; break }; if ($a -eq 'ATLASKOREA') { $atJ += Num $rv[$r, 10] } }
    if ($null -ne $tJ) { $want = $tJ - $atJ
      if ([Math]::Abs($want - $exlSum) -ge 1) { Note '알림' "결과 시트 '$newSheet' 당월매출(ATLAS 제외) $(Won $want)원과 ⑦ 해외매출 자동전표 합계 $(Won $exlSum)원이 $(Won ($want - $exlSum))원 다릅니다. ③을 다시 만들었다면 '⑦ 해외매출 자동전표'를 다시 누르고 ⑨를 다시 눌러 주세요." }
      else { Say "  결과 시트 당월매출(ATLAS 제외) = ⑦ 해외매출 자동전표 합계 $(Won $exlSum)원 (차이 0)" } } }
  # 지난달 시트(틀) 찾기
  function FindTpl($kind, $curName) { $want = "$($pMon)월 $($kind)매출(프로젝트별)"; $hit = $null; $last = $null
    foreach ($s0 in $wb.Worksheets) { if ($s0.Name -eq $curName) { continue }; if ($s0.Name -eq $want) { $hit = $s0 }
      $a1 = "$($s0.Range('A1').Value2)"; if ($a1 -match "$($kind)매출\(프로젝트별") { $last = $s0 } }
    if ($hit) { $hit } else { $last } }
  # 이미 있는 이번 달 시트: 비고 입력을 읽고 지움 (다시 만들기)
  $KEEPL = @{}; $KEEPH = @{}
  foreach ($pair in @(@($expName, 12, $KEEPL), @($domName, 8, $KEEPH))) { $old = $null; foreach ($s0 in $wb.Worksheets) { if ($s0.Name -eq $pair[0]) { $old = $s0 } }
    if ($old) { $ov = $old.Range('A1:L80').Value2; for ($r = 5; $r -le 80; $r++) { $k = NK $ov[$r, 1]; $t = "$($ov[$r, $pair[1]])".Trim()
        if ($k -and $t -and $k -notin '합계', '소계', '업체명' -and -not $old.Cells($r, $pair[1]).HasFormula -and -not $pair[2].ContainsKey($k)) { $pair[2][$k] = $ov[$r, $pair[1]] } }   # 사람이 적은 비고만 (합계 줄·수식 칸 빼고)
      $old.Name = "옛_$($pair[0])"; Say "  이미 있던 '$($pair[0])' 시트는 새로 만든 뒤 지움$(if ($pair[2].Count) { " (비고 $($pair[2].Count)칸 되살림)" })" 'Yellow' } }   # 지난달 시트를 지운 뒤 다시 누를 때 틀로 쓰려고 끝까지 남겨 둠 (2026-12-10)
  $tplE = FindTpl '수출' $expName; $tplD = FindTpl '국내' $domName   # 지난달 시트가 없으면 이번 달 옛 시트(옛_…)를 틀로
  if (-not $tplE) { throw "결과 파일에 '…수출매출(프로젝트별)' 시트가 하나도 없어 틀로 쓸 수 없습니다. 백업 폴더의 예전 결과 파일에서 시트를 복사해 넣어 주세요." }
  # 새 시트 위치: 프로젝트별 시트들 맨 뒤
  $lastP = $null; foreach ($s0 in $wb.Worksheets) { if ("$($s0.Range('A1').Value2)" -match '매출\(프로젝트별') { $lastP = $s0 } }
  $tplE.Copy([Type]::Missing, $lastP); $ws = $wb.Worksheets.Item($lastP.Index + 1); $ws.Name = $expName
  Say "  '$expName' ← '$($tplE.Name)' 복사"
  $ws.Range('A1').Value2 = "$($Y)년 $($M)월 수출매출(프로젝트별 실적금액)"
  if ("$($ws.Range('A2').Value2)" -match '매출') { $ws.Range('A2').Value2 = "$($M)월 매출-비율" }
  # 위 표 줄 찾기
  function MapRows() { $script:rTot = 0; $script:rTool = 0; $script:rJp = 0; $script:ROW = @{}
    for ($r = 5; $r -le 80; $r++) { $k = NK $ws.Cells($r, 1).Value2; if ($k -eq '합계') { $script:rTot = $r; break }
      if (-not $k) { continue }; $script:ROW[$k] = $r
      if ($k -eq 'Allison(툴링,관세)') { $script:rTool = $r }; if (-not $script:rJp -and $k -match '^(JSTECH|SINKO)') { $script:rJp = $r } } }
  MapRows
  if (-not $rTot) { throw "'$($tplE.Name)' 시트에서 위 표 '합 계' 줄을 찾지 못했습니다." }
  foreach ($k in @($VAL.Keys)) { if ($ROW.ContainsKey($k)) { continue }
    $at = if ($KIND[$k] -eq 'tool') { if ($rTool) { $rTool } else { $rTot } } else { if ($rJp) { $rJp } else { $rTot } }
    $ws.Rows($at).Insert(-4121, 0) | Out-Null
    $ws.Cells($at, 1).Value2 = [string]$DISP[$k]; $ws.Cells($at, 6).Formula = "=SUM(B$($at):E$($at))"; $ws.Cells($at, 11).Formula = "=SUM(F$($at):J$($at))"
    if ($KIND[$k] -eq 'tool') { $ws.Cells($at, 15).Value2 = $ws.Cells($at + 1, 15).Value2 }
    Note '알림' "표에 없던 줄 '$(($DISP[$k]).Trim())'을(를) $(if ($KIND[$k] -eq 'tool') { '툴링 줄들 아래(Allison(툴링,관세) 위)' } else { '해외 거래처 줄 끝(JS TECH 위)' })에 새로 넣었습니다. 위치가 맞는지 봐 주세요."
    MapRows }
  # 숫자 칸 비우고 이번 달 값
  for ($r = 5; $r -lt $rTot; $r++) { $k = NK $ws.Cells($r, 1).Value2; if (-not $k) { continue }
    foreach ($c in $NUMCOLS) { $ws.Cells($r, $c).Value2 = $null }
    if ($VAL.Contains($k)) { foreach ($c in $VAL[$k].Keys) { $ws.Cells($r, $c).Value2 = [double]$VAL[$k][$c] } }
    if ($KEEPL.ContainsKey($k)) { $ws.Cells($r, 12).Value2 = $KEEPL[$k].psobject.BaseObject } }
  foreach ($c in 2..12) { $cl = [string][char](64 + $c); $ws.Cells($rTot, $c).Formula = "=SUM($($cl)5:$($cl)$($rTot - 1))" }
  # 아래 표(국내 손 전표)
  $rH = @{}; $rSub = 0; $rAll = 0
  for ($r = $rTot + 1; $r -le $rTot + 25; $r++) { $k = NK $ws.Cells($r, 1).Value2; if ($k -eq '신우텍') { $k = '신우택' }
    if ($k -in 'AtlasCopco', '신우택') { $rH[$k] = $r }; if ($k -eq '소계') { $rSub = $r }; if ($k -eq '합계') { $rAll = $r } }
  foreach ($k in 'AtlasCopco', '신우택') { if (-not $rH.ContainsKey($k)) { if ($HAND.ContainsKey($k)) { Note '알림' "아래 표에 '$k' 줄이 없어 넣지 못했습니다." }; continue }
    $r = $rH[$k]; foreach ($c in $NUMCOLS) { $ws.Cells($r, $c).Value2 = $null }
    if ($HAND.ContainsKey($k)) { foreach ($c in $HAND[$k].Keys) { $ws.Cells($r, $c).Value2 = [double]$HAND[$k][$c] } }
    elseif ($k -eq '신우택' -and $jUsed) { Note '알림' "분개장($([IO.Path]::GetFileName($jUsed)))에 $($M)월 신우텍 국내매출 전표가 없어 신우택 줄을 비워 두었습니다. 전표를 친 뒤 분개장을 새로 받아 다시 눌러 주세요." }
    if ($KEEPL.ContainsKey($k)) { $ws.Cells($r, 12).Value2 = $KEEPL[$k].psobject.BaseObject } }
  # 오른쪽 메모 '국내매출' = 국내매출 자동전표 합계
  for ($r = 5; $r -le $rTot + 25; $r++) { if ((NK $ws.Cells($r, 17).Value2) -eq '국내매출') { if ($null -ne $domSum) { $ws.Cells($r, 18).Value2 = [double]$domSum } else { $ws.Cells($r, 18).Value2 = $null } } }
  # 표에 없는 국내매출 줄(분개장) 알려 주기
  if ($jOthers) { $dn = @{}; if ($null -ne $DOM) { foreach ($x in $DL) { $dn[(NK "$($x.거래처명)")] = 1 } }
    $notAuto = @($jOthers | Where-Object { -not $dn.ContainsKey((NK $_.거래처)) })
    if ($notAuto) { $g = $notAuto | Group-Object 거래처 | ForEach-Object { "$($_.Name) $(Won (($_.Group | Measure-Object 금액 -Sum).Sum))원($((@($_.Group | ForEach-Object 언제 | Select-Object -Unique)) -join ', '))" }
      Note '참고' "분개장의 $($M)월 국내매출 중 이 표(아트라스·신우택)에 넣지 않은 전표$(if ($null -ne $DOM) { '(국내매출 자동전표에도 없는 것)' }): $($g -join ' / ')$(if ($null -eq $DOM) { ' — 국내매출 자동전표를 올린 뒤라면 그 전표들입니다.' })" } }
  $xl.Calculate()
  $expTot = Num $ws.Cells($rTot, 11).Value2
  $handTot = if ($rSub) { Num $ws.Cells($rSub, 11).Value2 } else { 0 }; $allTot = if ($rAll) { Num $ws.Cells($rAll, 11).Value2 } else { $expTot + $handTot }
  if ([Math]::Abs($expTot - $exlSum) -ge 1) { Note '에러' "위 표 합계 $(Won $expTot)원이 ⑦ 국외매출 합계 $(Won $exlSum)원과 다릅니다." }
  Say "  위 표(해외) 합계 $(Won $expTot)원 = ⑦ 국외매출 합계 / 아래 표(국내 손 전표) 소계 $(Won $handTot)원 / 합계 $(Won $allTot)원" 'Green'

  # 국내 시트
  $rAuto = $null
  if ($null -ne $DOM) {
    if (-not $tplD) { Note '에러' "결과 파일에 지난달 '…국내매출(프로젝트별)' 시트가 없어 '$domName' 시트를 만들지 못했습니다." }
    else {
      $tplD.Copy([Type]::Missing, $ws); $wd = $wb.Worksheets.Item($ws.Index + 1); $wd.Name = $domName
      Say "  '$domName' ← '$($tplD.Name)' 복사"
      $wd.Range('A1').Value2 = "$($Y)년 $($M)월 국내매출(프로젝트별 실적금액)"; if ("$($wd.Range('A2').Value2)" -match '매출') { $wd.Range('A2').Value2 = "$($M)월 매출" }
      $tot = 0; for ($r = 5; $r -le 120; $r++) { if ((NK $wd.Cells($r, 1).Value2) -eq '합계') { $tot = $r; break } }
      if (-not $tot) { throw "'$($tplD.Name)' 시트에서 '합 계' 줄을 찾지 못했습니다." }
      $nOld = $tot - 5; $n = $DOM.Count
      if ($n -gt $nOld) { $wd.Range("$($tot - 1):$($tot - 1 + $n - $nOld - 1)").EntireRow.Insert() | Out-Null } elseif ($n -lt $nOld) { $wd.Range("$(5 + $n):$($tot - 1)").EntireRow.Delete() | Out-Null }
      $last = 4 + $n; $tot = $last + 1
      $wd.Range("A5:H$last").ClearContents() | Out-Null
      $i = 5; foreach ($k in $DOM.Keys) { $e = $DOM[$k]; $wd.Cells($i, 1).Value2 = [string]$e.이름
        foreach ($c in $e.값.Keys) { $wd.Cells($i, $c).Value2 = [double]$e.값[$c] }
        $wd.Cells($i, 5).Formula = "=SUM(B$($i):D$($i))"; $wd.Cells($i, 7).Formula = "=SUM(E$($i):F$($i))"
        $bg = @(); if ($KEEPH.ContainsKey($k)) { $bg += "$($KEEPH[$k])" }; if ($e.기타) { $bg += "표 칸에 없는 프로젝트: $($e.기타 -join ', ')" }; if ($bg) { $wd.Cells($i, 8).Value2 = [string]($bg -join ' / ') }
        $i++ }
      foreach ($c in 'B', 'C', 'D', 'E', 'F', 'G') { $wd.Range("$c$tot").Formula = "=SUM($($c)5:$c$last)" }; $wd.Range("H$tot").ClearContents() | Out-Null
      for ($r = $tot + 1; $r -le $tot + 8; $r++) { $a = "$($wd.Cells($r, 1).Value2)"
        if ($a -match '^자료') { $wd.Cells($r, 1).Value2 = "자료: ⑧ 국내매출 자동전표의 국내매출 줄 (국내영업 '라인별 매출확정' 업체별, 라인나누기 반영, 신코·코마츠는 해외매출에 들어가 있어 뺌)" }
        elseif ($a -match '자동전표\s*합계') { $wd.Cells($r, 1).Value2 = "국내매출 자동전표 합계($($domVch)장)"; $wd.Cells($r, 7).Value2 = [double]$domSum; $rAuto = $r }
        elseif ($a -match '^차이') { if ($rAuto) { $wd.Cells($r, 7).Formula = "=G$tot-G$rAuto" } } }
      $xl.Calculate(); $dTot = Num $wd.Cells($tot, 7).Value2
      if ([Math]::Abs($dTot - $domSum) -ge 1) { Note '에러' "국내 시트 합계 $(Won $dTot)원이 국내매출 자동전표 합계 $(Won $domSum)원과 다릅니다(표 칸에 없는 프로젝트 때문)." }
      Say "  국내 시트: $($n)곳, 합계 $(Won $dTot)원 (국내매출 자동전표 $($domVch)장과 같음)" 'Green' } }

  # 다른 달(지난달 등) 프로젝트별 시트 지우기 — 이번 달 시트만 남김 (사용자 요청 2026-12-10)
  #  국내 시트를 못 만들었으면(⑧ 전) 국내 틀은 남겨 둠 → ⑧ 뒤 ⑨를 다시 누를 때 씀
  $madeD = $false; foreach ($s0 in $wb.Worksheets) { if ($s0.Name -eq $domName) { $madeD = $true } }
  $delS = @(); foreach ($s0 in $wb.Worksheets) { if ($s0.Name -in $expName, $domName) { continue }; $a1 = "$($s0.Range('A1').Value2)"
    if ($a1 -match '수출매출\(프로젝트별' -or ($madeD -and $a1 -match '국내매출\(프로젝트별')) { $delS += $s0 } }
  foreach ($s0 in $delS) { $nm = $s0.Name; $s0.Delete(); Say "  다른 달 시트 지움: '$nm'" }
  $ws.Activate(); $ws.Range('A1').Select() | Out-Null
  $wb.Save(); $wb.Close($false); $wb = $null
  if (Locked $resF) { throw "결과 파일이 그 사이 엑셀에서 열렸습니다. 닫고 다시 눌러 주세요. (만든 것은 작업 폴더 $([IO.Path]::GetFileName($tmpF))에 있음)" }
  Copy-Item -LiteralPath $tmpF $resF -Force; Remove-Item -LiteralPath $tmpF -Force
  Say "  저장: $([IO.Path]::GetFileName($resF)) (원래 파일은 백업 폴더에)" 'Green'
  Say '══ 끝 ══' 'Cyan'
  $sum = "결과 파일: $([IO.Path]::GetFileName($resF))`r`n시트: $expName$(if ($null -ne $DOM) { ", $domName" })`r`n해외(위 표) $(Won $expTot)원 / 국내 손 전표(아래 표) $(Won $handTot)원 / 합계 $(Won $allTot)원$(if ($null -ne $domSum) { "`r`n국내매출 자동전표 합계 $(Won $domSum)원" })"
  if ($NOTES.Count) { $sum += "`r`n`r`n확인할 것:`r`n" + ($NOTES -join "`r`n") }
  Done 'OK' $sum; $code = 0
} catch {
  Say "  ✖ 멈췄습니다: $($_.Exception.Message)" 'Red'
  Done 'ERR' "멈췄습니다: $($_.Exception.Message)`r`n(결과 파일은 바뀌지 않았습니다)"
} finally {
  if ($xl) { try { foreach ($b in @($xl.Workbooks)) { $b.Close($false) } } catch { }; $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); $xl = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
}
exit $code
