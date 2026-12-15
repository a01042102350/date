# 영세율첨부서류제출명세서 엑셀 업로드 파일 만들기 (아마란스 부가가치세 > 영세율첨부서류제출명세서 > 엑셀 업로드) — 매달
# 사용: powershell -ExecutionPolicy Bypass -File 영세율첨부서류_업로드.ps1 -YM 202610 [-CheckOnly] [-ExcludeReturns]
# 근거(2026-12-15, 10월 아마란스 화면(acf3020) 10줄과 서류명·발급자·날짜·환율·외화·원화가 모두 같음을 확인):
#  - 대상 = 수출 결과 파일(…_M월반영.xlsx) 'YY.MM(NEW)' 시트의 이번 달 매출 줄 중 면장 칸에 수출신고번호가 없는 줄 = 툴링비·관세
#    · 다음 달 이월(회색 또는 '이월' 칸 금액)·ATLAS(국내 전자세금계산서)는 뺌
#    · 수출신고번호가 있는 줄은 수출실적명세서(수출재화)에 들어가므로 뺌 — 툴링비라도 면장이 있으면 뺌(10월 DSM2610-24·27)
#    · 마이너스 줄 중 수출신고번호(끝 글자 X)가 없는 줄 = 고품 회수(반품, 면장 칸 = 수입신고번호 …M) 등은 넣음, 비고 '고품 회수(반품)'
#      — 수출실적명세서 기타영세율에 마이너스로 들어가 있어 두 서류 합계가 같아짐(2026-12-15 사용자: "넣어도 상관없으면 넣어줘").
#      아마란스·홈택스가 마이너스 금액을 안 받으면 -ExcludeReturns 로 빼고 다시 만듦
#  - 칸: 회사코드 1000(거래처 업로드 때 쓴 값) / 서류명 = 수출 파일 인보이스 그대로('(툴링비)'·'(관세)' 붙은 이름)
#    / 발급자 = 도구\해외전표_거래처.csv 거래처명('-' 뺌 — 양식 설명) / 발급일자 = 선적일자 = BL일자(8자리 숫자) / 통화 = 거래처 설정 통화
#    / 환율 = 수출 파일 환율 / 당기제출 = 당기신고: 외화(소수 둘째 자리까지 — 셋째 자리부터 버림, 아마란스도 이렇게 가지고 있음:
#      10월 DSM2608-AL06 관세 22,594.495 → 22,594.49)·원화(수출 파일 원화 그대로)
#  - 양식 = 아마란스에서 받은 '부가세_엑셀업로드_양식'(1줄 이름·2줄 칸코드·3줄 설명, 4줄부터 자료) — 엑셀로 다시 저장하지 않고 양식 파일에 줄만 더함
#    (월 폴더 '영세율첨부서류 엑셀'에 받은 양식이 있으면 그것, 없으면 도구\영세율첨부서류_업로드_양식.xlsx)
#  - 같은 폴더에 아마란스 화면을 엑셀로 받은 'acf3020Grid…xlsx'가 있으면 서류명으로 짝지어 줄마다 비교
param([Parameter(Mandatory = $true)][string]$YM, [switch]$CheckOnly, [switch]$ExcludeReturns, [string]$ResultFile, [string]$OutDir)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$root = 'C:\ai\매월 매출마감 자료만들기'; $toolDir = Split-Path $MyInvocation.MyCommand.Path
if ($YM -notmatch '^20\d{2}(0[1-9]|1[0-2])$') { throw "마감월은 202610처럼 6자리로 넣어 주세요: $YM" }
$Yr = [int]$YM.Substring(0, 4); $Mo = [int]$YM.Substring(4, 2); $firstDay = [DateTime]::new($Yr, $Mo, 1); $MM = $firstDay.ToString('MM')
$monthDir = Join-Path $root $YM
$sheetName = $firstDay.ToString('yy') + '.' + $MM + '(NEW)'
if (-not $ResultFile) { $ResultFile = Join-Path $monthDir "$($Yr)년 수출 ($($Yr).$($MM))_$($Mo)월반영.xlsx" }
if (-not $OutDir) { $OutDir = Join-Path $monthDir '영세율첨부서류 엑셀' }
$outFile = Join-Path $OutDir "영세율첨부서류_업로드_$($YM).xlsx"
$workDir = Join-Path $monthDir '작업'; New-Item -ItemType Directory -Force $workDir | Out-Null
$U8 = New-Object Text.UTF8Encoding($true); $logF = Join-Path $workDir '영세율첨부_실행기록.txt'
[IO.File]::WriteAllText($logF, "$($Yr)년 $($Mo)월 영세율첨부서류 업로드 파일 ($(Get-Date -f 'yyyy-MM-dd HH:mm:ss'))`r`n", $U8)
function Say([string]$m, [string]$fg = 'Gray') { Write-Host $m -ForegroundColor $fg; [IO.File]::AppendAllText($logF, "$m`r`n", $U8) }
$CHK = New-Object Collections.Generic.List[object]
function Chk($lvl, $what, $text) {
  $CHK.Add([pscustomobject]@{ 구분 = $lvl; 대상 = $what; 내용 = $text }) | Out-Null
  $fc = switch ($lvl) { '에러' { 'Red' } '다름' { 'Red' } '참고' { 'Gray' } default { 'Yellow' } }
  Say "  [$lvl] $what : $text" $fc }
$IC = [Globalization.CultureInfo]::InvariantCulture
function NumD($v) {
  if ($null -eq $v) { return $null }; if ($v -is [double]) { return [decimal]$v }
  $t0 = ("$v" -replace '[,₩\$¥\s]', ''); if ($t0 -eq '') { return $null }
  $d0 = [decimal]0; if ([decimal]::TryParse($t0, [Globalization.NumberStyles]::Any, $IC, [ref]$d0)) { return $d0 }; return $null }
function NormKey($s) { ("$s" -replace '\s', '').ToUpper() }
function Day8($v) { if ($v -is [double]) { return [DateTime]::FromOADate($v).ToString('yyyyMMdd') }; return ("$v" -replace '[^0-9]', '') }
function ColName([int]$n) { $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = ([string][char](65 + $m)) + $s; $n = [int][math]::Floor(($n - 1) / 26) }; $s }
function ColNum([string]$cs) { $n = 0; foreach ($ch in $cs.ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }; $n }
function Read-Entry($zip, $name) { $e = $zip.GetEntry($name); if (-not $e) { return $null }; $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); try { $sr.ReadToEnd() } finally { $sr.Close() } }
function Write-Entry($zip, $name, $text) { $old = $zip.GetEntry($name); if ($old) { $old.Delete() }; $ne = $zip.CreateEntry($name); $sw = New-Object IO.StreamWriter($ne.Open(), (New-Object Text.UTF8Encoding($false))); try { $sw.Write($text) } finally { $sw.Close() } }
function Esc([string]$s) { [Security.SecurityElement]::Escape($s) }
function Close-Xl($app) { if ($app) { try { $app.Quit() } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } }

$code = 1
try {
  Say "══ $($Yr)년 $($Mo)월 영세율첨부서류제출명세서 업로드 파일 ══" 'Cyan'
  if (-not (Test-Path -LiteralPath $ResultFile)) { throw "수출 결과 파일이 없습니다: $ResultFile" }
  Say "  수출 파일: $([IO.Path]::GetFileName($ResultFile)) / 시트 $sheetName"
  $CUST = @{}; Import-Csv (Join-Path $toolDir '해외전표_거래처.csv') -Encoding UTF8 | ForEach-Object { $CUST[$_.키] = $_ }

  # ── ① 수출 파일 이번 달 시트 읽기 ──
  $ROWS = New-Object Collections.Generic.List[object]
  $xl = New-Object -ComObject Excel.Application; $xl.DisplayAlerts = $false
  try {
    $wb = $xl.Workbooks.Open($ResultFile, 0, $true)
    $ws = $null; foreach ($s0 in $wb.Worksheets) { if (($s0.Name -replace '\s', '') -eq $sheetName) { $ws = $s0 } }
    if (-not $ws) { throw "수출 파일에 '$sheetName' 시트가 없습니다." }
    $hdr = 0; for ($q = 5; $q -le 80; $q++) { if ($ws.Cells($q, 1).Text -match '^◆') { $hdr = $q; break } }
    if (-not $hdr) { throw "'$sheetName' 시트에서 '◆ 국외매출' 머리글 줄을 못 찾았습니다." }
    $endRow = 0
    for ($q = $hdr + 3; $q -le 800; $q++) {
      $a1 = "$($ws.Cells($q,1).Value2)".Trim(); if ($a1 -match '총\s*계') { $endRow = $q; break }
      $invNo = "$($ws.Cells($q,3).Value2)".Trim(); if (-not $invNo) { continue }
      # 다음 달 이월 = 인보이스·면장 칸이 회색이거나 '이월' 칸(K)에 금액 (해외매출_자동전표와 같은 규칙)
      $isGray = $false; foreach ($gc in 3, 4) { $cv = [int64]$ws.Cells($q, $gc).Interior.Color; $rr = $cv % 256; $gg = [int64][Math]::Floor($cv / 256) % 256; $bb = [int64][Math]::Floor($cv / 65536) % 256; if ($rr -eq $gg -and $gg -eq $bb -and $cv -ne 16777215) { $isGray = $true } }
      $hasCarry = [bool]"$($ws.Cells($q,11).Formula)".Trim()
      $krwV = $ws.Cells($q, 9).Value2
      # 마이너스 줄만 오른쪽 메모 칸(L~T)을 읽음 — '고품 회수' 표시를 비고에 씀
      $memoT = if ($krwV -is [double] -and $krwV -lt 0) { (@(12..20 | ForEach-Object { "$($ws.Cells($q, $_).Text)".Trim() } | Where-Object { $_ }) -join ' / ') } else { '' }
      $ROWS.Add([pscustomobject]@{ 행 = $q; 키 = $(if ($a1 -like 'ALLISON*') { 'ALLISON' } else { $a1 }); 인보이스 = $invNo; 면장 = "$($ws.Cells($q, 4).Text)".Trim()
          BL = $ws.Cells($q, 6).Value2; 환율 = $ws.Cells($q, 7).Value2; 외화 = $ws.Cells($q, 8).Value2; 원화 = $krwV; 이월 = ($isGray -or $hasCarry); 메모 = $memoT }) | Out-Null
    }
    $wb.Close($false)
    if (-not $endRow) { throw "'$sheetName' 시트에서 '총계' 줄을 못 찾았습니다." }
  } finally { Close-Xl $xl; $xl = $null }

  # ── ② 영세율첨부서류에 넣을 줄 고르기 ──
  $declRx = '^\d{5}-\d{2}-\d{6}[A-Z]$'; $exportRx = '^\d{5}-\d{2}-\d{6}X$'   # 수출신고번호는 끝 글자 X, 수입신고번호(고품 회수)는 M
  $UP = New-Object Collections.Generic.List[object]; $nCarry = 0; $nAtlas = 0; $nDecl = 0; $nOther = 0
  foreach ($r0 in $ROWS) {
    if ($r0.이월) { $nCarry++; continue }
    if ($r0.키 -like 'ATLAS*') { $nAtlas++; continue }
    $dKrw = NumD $r0.원화
    $isMinus = ($null -ne $dKrw -and $dKrw -lt 0)
    # 마이너스 줄 중 수출신고번호(…X)가 없는 줄 = 고품 회수(반품, 수입신고번호 …M) 등 → 수출실적명세서 기타영세율에 마이너스로 들어감 → 넣음 (2026-12-15 사용자)
    $isReturn = $isMinus -and ($r0.면장 -notmatch $exportRx)
    if ($isReturn -and $ExcludeReturns) { $nOther++; Chk '참고' $r0.인보이스 ("마이너스 줄({0:N0}원)은 -ExcludeReturns 라서 넣지 않았습니다." -f $dKrw); continue }
    if (-not $isReturn -and $r0.면장 -match $declRx) {
      $nDecl++
      if ($isMinus) { Chk '참고' $r0.인보이스 ("마이너스 줄({0:N0}원)인데 수출신고번호 '{1}'가 있어 수출실적명세서(수출재화)로 갑니다 — 넣지 않았습니다." -f $dKrw, $r0.면장) }
      continue }
    $isDuty = ($r0.인보이스 -match '관세') -or ($r0.면장 -match '관세'); $isTool = ($r0.인보이스 -match '툴링') -or ($r0.면장 -match '툴링')
    if (-not ($isDuty -or $isTool -or $isReturn)) { $nOther++; Chk '확인' $r0.인보이스 "면장 칸('$($r0.면장)')에 수출신고번호가 없는데 툴링비·관세도 아니라 넣지 않았습니다. 면장 번호를 확인해 주세요."; continue }
    if ($null -eq $dKrw) { $nOther++; Chk '에러' $r0.인보이스 "원화 금액이 숫자가 아닙니다('$($r0.원화)')."; continue }
    if ($dKrw -eq 0) { $nOther++; Chk '참고' $r0.인보이스 '원화 0원이라 넣지 않았습니다.'; continue }
    $cu = $CUST[$r0.키]; if (-not $cu) { $nOther++; Chk '에러' $r0.인보이스 "도구\해외전표_거래처.csv에 '$($r0.키)' 거래처가 없어 발급자 이름을 모릅니다."; continue }
    if (-not ($r0.BL -is [double])) { $nOther++; Chk '에러' $r0.인보이스 "BL일자가 날짜가 아닙니다('$($r0.BL)')."; continue }
    $blDay = [DateTime]::FromOADate($r0.BL)
    $dRate = NumD $r0.환율; $dFx = NumD $r0.외화
    if ($null -eq $dRate -or $dRate -le 0) { $nOther++; Chk '에러' $r0.인보이스 "환율이 비었거나 숫자가 아닙니다('$($r0.환율)')."; continue }
    if ($null -eq $dFx -or $dFx -eq 0) { $nOther++; Chk '에러' $r0.인보이스 "외화 금액이 비었거나 0입니다('$($r0.외화)')."; continue }
    if ([Math]::Sign($dFx) -ne [Math]::Sign($dKrw)) { $nOther++; Chk '에러' $r0.인보이스 ("외화 {0}와 원화 {1:N0}원의 부호(+/−)가 다릅니다." -f $dFx, $dKrw); continue }
    if ($dKrw -ne [decimal]::Truncate($dKrw)) { $nOther++; Chk '에러' $r0.인보이스 "원화에 원 미만 금액이 있습니다($dKrw)."; continue }
    if ($dRate * 10000 -ne [decimal]::Truncate($dRate * 10000)) { $nOther++; Chk '에러' $r0.인보이스 "환율 $($dRate)이 소수 넷째 자리를 넘습니다(양식은 넷째 자리까지)."; continue }
    $fx2 = [decimal]::Truncate($dFx * 100) / 100
    if ($fx2 -ne $dFx) { Chk '알림' $r0.인보이스 ("외화 {0}가 소수 셋째 자리까지 있어 양식(둘째 자리까지)에 맞게 {1:N2}로 넣었습니다(셋째 자리 버림 — 아마란스도 이 값). 원화 {2:N0}원은 수출 파일 그대로." -f $dFx, $fx2, $dKrw) }
    $calc = [decimal]::Truncate($dFx * $dRate)
    if ($calc -ne $dKrw) {
      if ($isReturn) { Chk '참고' $r0.인보이스 ("마이너스(반품) 줄 원화 {0:N0}원은 외화×환율({1:N0}원)이 아니라 수출 파일(기초자료) 금액 그대로 넣었습니다." -f $dKrw, $calc) }
      else { Chk '알림' $r0.인보이스 ("원화 {0:N0}원이 외화×환율(원 미만 버림) {1:N0}원과 다릅니다 — 수출 파일 원화 그대로 넣었습니다." -f $dKrw, $calc) } }
    if ($blDay.Year -ne $Yr -or $blDay.Month -ne $Mo) { Chk '알림' $r0.인보이스 "BL일자 $($blDay.ToString('yyyy-MM-dd'))가 이번 달이 아닙니다." }
    $cur3 = "$($cu.통화)".Trim().ToUpper(); if ($cur3 -notmatch '^[A-Z]{3}$') { $nOther++; Chk '에러' $r0.인보이스 "도구\해외전표_거래처.csv의 '$($r0.키)' 통화 칸이 3글자 환종(USD 등)이 아닙니다('$($cu.통화)')."; continue }
    $issuer = ("$($cu.거래처명)".Trim() -replace '-', '')
    if ($r0.인보이스.Length -gt 40) { $nOther++; Chk '에러' $r0.인보이스 '서류명이 40자를 넘습니다(양식은 40자까지).'; continue }
    if ($issuer.Length -gt 20) { $nOther++; Chk '에러' $r0.인보이스 "발급자 '$issuer'가 20자를 넘습니다(양식은 20자까지)."; continue }
    $note = ''; if ($isMinus) { $note = if ($r0.메모 -match '고품') { '고품 회수(반품)' } elseif ($r0.면장 -match 'M$') { '반품(수입신고)' } else { '마이너스' } }
    $UP.Add([pscustomobject]@{ 행 = $r0.행; 구분 = $(if ($isReturn) { '마이너스' } elseif ($isDuty) { '관세' } else { '툴링비' }); 서류명 = $r0.인보이스; 발급자 = $issuer; 날짜 = $blDay.ToString('yyyyMMdd'); 통화 = $cur3; 환율 = $dRate; 외화 = $fx2; 원화 = $dKrw; 비고 = $note }) | Out-Null
  }
  Say ("  수출 파일 줄 {0}개 중: 다음 달 이월 {1} · ATLAS(국내 세금계산서) {2} · 수출신고번호 있음(수출실적명세서로 감) {3} · 그 밖에 뺀 줄 {4} → 영세율첨부서류 {5}줄" -f $ROWS.Count, $nCarry, $nAtlas, $nDecl, $nOther, $UP.Count)
  $sumFx = [decimal]0; $sumKrw = [decimal]0; foreach ($u in $UP) { $sumFx += $u.외화; $sumKrw += $u.원화 }
  foreach ($u in $UP) { Say ("    {0,-26} {1,-15} {2} {3} 환율 {4,9} 외화 {5,12:N2} 원화 {6,13:N0} {7}" -f $u.서류명, $u.발급자, $u.날짜, $u.통화, $u.환율, $u.외화, $u.원화, $u.비고) }
  Say ("  합계: 툴링비 {0}줄 · 관세 {1}줄 · 마이너스(고품 회수 등) {2}줄 / 외화 {3:N2} / 원화 {4:N0}원" -f @($UP | Where-Object { $_.구분 -eq '툴링비' }).Count, @($UP | Where-Object { $_.구분 -eq '관세' }).Count, @($UP | Where-Object { $_.구분 -eq '마이너스' }).Count, $sumFx, $sumKrw) 'Cyan'

  # ── ③ 아마란스 화면을 받은 파일(acf3020Grid…xlsx)과 비교 ──
  $gridF = @(Get-ChildItem -LiteralPath $OutDir -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'acf3020Grid*.xlsx' -and $_.Name -notlike '~$*' } | Sort-Object LastWriteTime -Descending)
  $nSame = 0; $nDiff = 0
  if ($gridF.Count) {
    Say "  아마란스 화면 파일과 비교: $($gridF[0].Name)"
    $GR = New-Object Collections.Generic.List[object]; $gTot = $null
    $xl = New-Object -ComObject Excel.Application; $xl.DisplayAlerts = $false
    try {
      $wb = $xl.Workbooks.Open($gridF[0].FullName, 0, $true); $gs = $wb.Worksheets.Item(1)
      $gnr = $gs.UsedRange.Rows.Count; $gnc = $gs.UsedRange.Columns.Count
      $hc = @{}; for ($c = 1; $c -le $gnc; $c++) { $h1 = ("$($gs.Cells(1, $c).Value2)" -replace '\s', ''); if ($h1 -and -not $hc.ContainsKey($h1)) { $hc[$h1] = $c } }
      $okShape = $true; foreach ($need in 'No', '서류명', '발급자', '발급일', '선적일', '통화', '환율', '당기제출금액', '당기신고해당분') { if (-not $hc.ContainsKey($need)) { $okShape = $false } }
      if ($okShape) { foreach ($gk in '당기제출금액', '당기신고해당분') { if (("$($gs.Cells(2, $hc[$gk]).Value2)" -replace '\s', '') -ne '외화' -or ("$($gs.Cells(2, $hc[$gk] + 1).Value2)" -replace '\s', '') -ne '원화') { $okShape = $false } } }
      if (-not $okShape) { Chk '확인' '' '아마란스 화면 파일의 머리글 모양이 예상과 달라 비교하지 못했습니다(No·서류명·발급자·발급일·선적일·통화·환율·당기제출금액 외화/원화·당기신고해당분 외화/원화).' }
      else {
        $cSub = $hc['당기제출금액']; $cRep = $hc['당기신고해당분']
        for ($r = 3; $r -le $gnr; $r++) {
          $nm = "$($gs.Cells($r, $hc['서류명']).Value2)".Trim(); if (-not $nm) { continue }
          if ($nm -eq '합계') { $gTot = [pscustomobject]@{ 제출외화 = (NumD $gs.Cells($r, $cSub).Value2); 제출원화 = (NumD $gs.Cells($r, $cSub + 1).Value2) }; continue }
          if (-not ($gs.Cells($r, $hc['No']).Value2 -is [double])) { continue }
          $GR.Add([pscustomobject]@{ 서류명 = $nm; 발급자 = "$($gs.Cells($r, $hc['발급자']).Value2)".Trim(); 발급일 = (Day8 $gs.Cells($r, $hc['발급일']).Value2); 선적일 = (Day8 $gs.Cells($r, $hc['선적일']).Value2)
              통화 = "$($gs.Cells($r, $hc['통화']).Value2)".Trim().ToUpper(); 환율 = (NumD $gs.Cells($r, $hc['환율']).Value2)
              제출외화 = (NumD $gs.Cells($r, $cSub).Value2); 제출원화 = (NumD $gs.Cells($r, $cSub + 1).Value2); 신고외화 = (NumD $gs.Cells($r, $cRep).Value2); 신고원화 = (NumD $gs.Cells($r, $cRep + 1).Value2) }) | Out-Null
        }
      }
      $wb.Close($false)
    } finally { Close-Xl $xl; $xl = $null }
    if ($okShape) {
      $gm = @($GR | Where-Object { $_.선적일 -like "$($Yr)$($MM)*" }); $gOther = $GR.Count - $gm.Count
      if ($gOther) { Chk '참고' '' "아마란스 화면 파일에 다른 달 줄이 $($gOther)개 있어 비교에서 뺐습니다." }
      $gIdx = @{}; foreach ($g in $gm) { $gkey = NormKey $g.서류명; if ($gIdx.ContainsKey($gkey)) { $nDiff++; Chk '다름' $g.서류명 '아마란스 화면에 같은 서류명이 두 번 있습니다(두 번 들어갔을 수 있음).' } else { $gIdx[$gkey] = $g } }
      $seen = @{}
      foreach ($u in $UP) {
        $gkey = NormKey $u.서류명; $g = $gIdx[$gkey]
        if (-not $g) { $nDiff++; Chk '다름' $u.서류명 '만든 파일에는 있는데 아마란스 화면에는 없습니다.'; continue }
        $seen[$gkey] = $true; $dd = New-Object Collections.Generic.List[string]
        if ((NormKey $g.발급자) -ne (NormKey $u.발급자)) { $dd.Add("발급자 아마란스 '$($g.발급자)' / 파일 '$($u.발급자)'") }
        if ($g.발급일 -ne $u.날짜) { $dd.Add("발급일 $($g.발급일) / $($u.날짜)") }
        if ($g.선적일 -ne $u.날짜) { $dd.Add("선적일 $($g.선적일) / $($u.날짜)") }
        if ($g.통화 -ne $u.통화) { $dd.Add("통화 $($g.통화) / $($u.통화)") }
        if ($g.환율 -ne $u.환율) { $dd.Add("환율 $($g.환율) / $($u.환율)") }
        if ($g.제출외화 -ne $u.외화) { $dd.Add("당기제출 외화 $($g.제출외화) / $($u.외화)") }
        if ($g.제출원화 -ne $u.원화) { $dd.Add("당기제출 원화 $($g.제출원화) / $($u.원화)") }
        if ($g.신고외화 -ne $u.외화) { $dd.Add("당기신고 외화 $($g.신고외화) / $($u.외화)") }
        if ($g.신고원화 -ne $u.원화) { $dd.Add("당기신고 원화 $($g.신고원화) / $($u.원화)") }
        if ($dd.Count) { $nDiff++; Chk '다름' $u.서류명 ('아마란스 / 만든 파일: ' + ($dd -join ', ')) } else { $nSame++ }
      }
      foreach ($gkey in @($gIdx.Keys)) { if (-not $seen.ContainsKey($gkey)) { $nDiff++; Chk '다름' $gIdx[$gkey].서류명 '아마란스 화면에는 있는데 만든 파일에는 없습니다.' } }
      if ($gTot -and -not $gOther -and ($gTot.제출외화 -ne $sumFx -or $gTot.제출원화 -ne $sumKrw)) { $nDiff++; Chk '다름' '합계' ("아마란스 합계 외화 {0:N2}·원화 {1:N0} / 만든 파일 외화 {2:N2}·원화 {3:N0}" -f $gTot.제출외화, $gTot.제출원화, $sumFx, $sumKrw) }
      if (-not $nDiff) { Say ("  → 아마란스 화면과 {0}줄 모두 같음 (외화 {1:N2} · 원화 {2:N0}원)" -f $nSame, $sumFx, $sumKrw) 'Green' }
      else { Say ("  → 아마란스 화면과 같은 줄 {0} · 다른 곳 {1}" -f $nSame, $nDiff) 'Red' }
    }
  } else { Say "  (아마란스 화면 파일 acf3020Grid…xlsx가 '$OutDir'에 없어 비교는 건너뜀)" }

  # ── ④ 업로드 파일 만들기 (양식 파일에 4줄부터 줄만 더함) ──
  $nErr = @($CHK | Where-Object { $_.구분 -eq '에러' }).Count
  if ($CheckOnly) { Say '  (확인만 — 업로드 파일은 만들지 않음)' 'Cyan' }
  elseif ($nErr) { throw "에러 $($nErr)건이 있어 업로드 파일을 만들지 않았습니다. 위 [에러] 줄을 고친 뒤 다시 실행해 주세요." }
  elseif (-not $UP.Count) { Say '  넣을 줄이 없어 업로드 파일을 만들지 않았습니다.' 'Yellow' }
  else {
    $tplKeep = Join-Path $toolDir '영세율첨부서류_업로드_양식.xlsx'
    $tplF = @(Get-ChildItem -LiteralPath $OutDir -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -like '부가세_엑셀업로드_양식*.xlsx' -and $_.Name -notlike '~$*' } | Sort-Object LastWriteTime -Descending)
    if ($tplF.Count) { $tplFile = $tplF[0].FullName } elseif (Test-Path -LiteralPath $tplKeep) { $tplFile = $tplKeep } else { throw "업로드 양식이 없습니다: '$OutDir'에 아마란스에서 받은 '부가세_엑셀업로드_양식.xlsx'를 넣어 주세요." }
    Say "  양식: $tplFile"
    New-Item -ItemType Directory -Force $OutDir | Out-Null
    $tmp = Join-Path $workDir "영세율첨부서류_업로드_$($YM)_만드는중.xlsx"
    if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force }
    Copy-Item -LiteralPath $tplFile $tmp -Force
    $colOf = @{}; $want = New-Object Collections.Generic.List[object]
    $z = [IO.Compression.ZipFile]::Open($tmp, 'Update')
    try {
      $sheetPath = 'xl/worksheets/sheet1.xml'
      $sheet = Read-Entry $z $sheetPath; $sst = Read-Entry $z 'xl/sharedStrings.xml'
      if (-not $sheet -or -not $sst) { throw '양식 파일 모양이 예상과 다릅니다(sheet1 또는 공유 문자열 없음).' }
      [xml]$ssx = $sst
      $strs = @($ssx.sst.si | ForEach-Object { if ($_.t -is [string]) { $_.t } elseif ($_.t) { $_.t.'#text' } else { ($_.r | ForEach-Object { if ($_.t -is [string]) { $_.t } else { $_.t.'#text' } }) -join '' } })
      $row2 = [regex]::Match($sheet, '(?s)<row [^>]*r="2"[^>]*>(.*?)</row>').Groups[1].Value
      foreach ($cm in [regex]::Matches($row2, '(?s)<c r="([A-Z]+)2"([^>]*?)(?:/>|>(.*?)</c>)')) {
        $v = [regex]::Match($cm.Groups[3].Value, '<v>(.*?)</v>').Groups[1].Value
        if ($cm.Groups[2].Value -match 't="s"' -and $v -ne '') { $v = $strs[[int]$v] }
        $v = "$v".Trim(); if ($v -and -not $colOf.ContainsKey($v)) { $colOf[$v] = ColNum $cm.Groups[1].Value } }
      foreach ($need in 'CO_CD', 'STR_1', 'STR_2', 'STR_3', 'STR_4', 'STR_5', 'MN_1', 'MN_2', 'MN_3', 'MN_4', 'MN_5') { if (-not $colOf.ContainsKey($need)) { throw "업로드 양식 2줄에 '$need' 칸이 없습니다 — 영세율첨부서류제출명세서 화면에서 받은 양식인지 봐 주세요." } }
      if ($sheet -match '<row [^>]*r="4"') { throw '양식 4줄에 이미 자료가 있습니다 — 아마란스에서 받은 빈 양식을 넣어 주세요.' }
      $styleOf = @{}
      foreach ($cm in [regex]::Matches($sheet, '<col [^>]*>')) { $mn = [int][regex]::Match($cm.Value, 'min="(\d+)"').Groups[1].Value; $mx = [int][regex]::Match($cm.Value, 'max="(\d+)"').Groups[1].Value; $sm = [regex]::Match($cm.Value, 'style="(\d+)"'); if ($sm.Success) { for ($c = $mn; $c -le $mx; $c++) { $styleOf[$c] = $sm.Groups[1].Value } } }
      $uniq = [int][regex]::Match($sst, 'uniqueCount="(\d+)"').Groups[1].Value
      $cnt = [int][regex]::Match($sst, '\scount="(\d+)"').Groups[1].Value
      $sIdx = New-Object 'Collections.Generic.Dictionary[string,int]'; for ($i = 0; $i -lt $strs.Count; $i++) { if (-not $sIdx.ContainsKey($strs[$i])) { $sIdx[$strs[$i]] = $i } }
      $addSi = New-Object Text.StringBuilder; $rowsXml = New-Object Text.StringBuilder
      $rn = 4
      foreach ($u in $UP) {
        $vals = @{ CO_CD = '1000'; STR_1 = $u.서류명; STR_2 = $u.발급자; STR_3 = $u.날짜; STR_4 = $u.날짜; STR_5 = $u.통화; MN_1 = $u.환율; MN_2 = $u.외화; MN_3 = $u.원화; MN_4 = $u.외화; MN_5 = $u.원화 }
        if ($u.비고 -and $colOf.ContainsKey('STR_6')) { $vals['STR_6'] = $u.비고 }   # 비고(30자까지): 마이너스 줄만 '고품 회수(반품)' 등
        $want.Add($vals) | Out-Null
        [void]$rowsXml.Append("<row r=`"$rn`">")
        foreach ($k in @($vals.Keys | Sort-Object { $colOf[$_] })) {
          $cn = $colOf[$k]; $ref = "$(ColName $cn)$rn"; $stA = if ($styleOf.ContainsKey($cn)) { " s=`"$($styleOf[$cn])`"" } else { '' }
          $val = $vals[$k]
          if ($val -is [decimal]) { [void]$rowsXml.Append("<c r=`"$ref`"$stA><v>$($val.ToString($IC))</v></c>") }
          else {
            $val = "$val"; if (-not $sIdx.ContainsKey($val)) { $sIdx[$val] = $uniq; $uniq++; [void]$addSi.Append('<si><t xml:space="preserve">' + (Esc $val) + '</t></si>') }
            $cnt++; [void]$rowsXml.Append("<c r=`"$ref`"$stA t=`"s`"><v>$($sIdx[$val])</v></c>") }
        }
        [void]$rowsXml.Append('</row>'); $rn++
      }
      $lastRow = $rn - 1; $lastCol = ColName (($colOf.Values | Measure-Object -Maximum).Maximum)
      $sheet = $sheet.Replace('</sheetData>', $rowsXml.ToString() + '</sheetData>')
      $sheet = [regex]::Replace($sheet, '<dimension ref="[^"]*"/>', "<dimension ref=`"A1:$($lastCol)$($lastRow)`"/>")
      $sst = $sst.Replace('</sst>', $addSi.ToString() + '</sst>')
      $sst = [regex]::Replace($sst, 'uniqueCount="\d+"', "uniqueCount=`"$uniq`"")
      $sst = [regex]::Replace($sst, '(\s)count="\d+"', "`${1}count=`"$cnt`"")
      [void][xml]$sheet; [void][xml]$sst   # 깨진 XML이면 여기서 멈춤
      Write-Entry $z $sheetPath $sheet
      Write-Entry $z 'xl/sharedStrings.xml' $sst
    } finally { $z.Dispose() }

    # 만든 파일을 엑셀로 다시 열어 칸마다 확인
    $bad = 0
    $xl = New-Object -ComObject Excel.Application; $xl.DisplayAlerts = $false
    try {
      $wb = $xl.Workbooks.Open($tmp, 0, $true); $vs = $wb.Worksheets.Item(1)
      for ($i = 0; $i -lt $want.Count; $i++) {
        foreach ($k in $want[$i].Keys) {
          $exp = $want[$i][$k]; $got = $vs.Cells(4 + $i, $colOf[$k]).Value2
          $same = if ($exp -is [decimal]) { ($got -is [double]) -and ([decimal]$got -eq $exp) } else { "$got" -ceq "$exp" }
          if (-not $same) { $bad++; Say "  [다시 읽기] $(4 + $i)줄 $($k): 넣은 값 '$exp' / 읽은 값 '$got'" 'Red' } } }
      if ("$($vs.Cells(4 + $want.Count, 1).Value2)".Trim()) { $bad++; Say "  [다시 읽기] 자료 줄 아래 $(4 + $want.Count)줄에 값이 더 있습니다." 'Red' }
      $wb.Close($false)
    } finally { Close-Xl $xl; $xl = $null }
    if ($bad) { throw "만든 파일을 다시 읽어 보니 $($bad)칸이 달라 결과 자리에 옮기지 않았습니다(작업 폴더의 만드는중 파일)." }
    if (-not (Test-Path -LiteralPath $tplKeep)) { Copy-Item -LiteralPath $tplFile $tplKeep; try { Unblock-File -LiteralPath $tplKeep } catch {}; Say "  양식을 도구 폴더에도 보관: $tplKeep" }
    if (Test-Path -LiteralPath $outFile) { $bkDir = Join-Path $OutDir '백업'; New-Item -ItemType Directory -Force $bkDir | Out-Null; Move-Item -LiteralPath $outFile (Join-Path $bkDir "영세율첨부서류_업로드_$($YM)_$(Get-Date -f 'yyyyMMdd_HHmmss').xlsx") -Force; Say '  예전 업로드 파일은 백업 폴더로 옮김' }
    Move-Item -LiteralPath $tmp $outFile -Force
    try { Unblock-File -LiteralPath $outFile } catch {}
    Say "  만든 파일: $outFile ($($UP.Count)줄, 다시 읽어 칸마다 확인함)" 'Green'
  }
  $nWarn = @($CHK | Where-Object { $_.구분 -in '알림', '확인' }).Count; $nNote = @($CHK | Where-Object { $_.구분 -eq '참고' }).Count
  Say ("  끝: 영세율첨부서류 {0}줄 / 에러 {1} · 아마란스와 다름 {2} · 알림·확인 {3} · 참고 {4}" -f $UP.Count, $nErr, $nDiff, $nWarn, $nNote) 'Cyan'
  $code = 0
} catch { Say "  [멈춤] $($_.Exception.Message)" 'Red'; $code = 1 }
exit $code
