# 수출실적명세서 비교 — 매달 (2026-12-10~)
# 홈택스 '수출실적'(관세청 자료, 유니패스 선적일 기준) ↔ 아마란스 '수출실적명세서' 조회(전표 부가세 줄)를 수출신고번호로 한 줄씩 맞춰 봄
# 사용: powershell -ExecutionPolicy Bypass -File 수출실적명세서_비교.ps1 -YM 202611 [-Folder 다른폴더]
#   -YM 을 빼면 수출실적명세서비교 폴더에서 엑셀이 들어 있는 가장 최근 달
# 자료 폴더 = C:\ai\매월 매출마감 자료만들기\수출실적명세서비교\YYYYMM (사용자가 두 파일을 넣음, 같은 종류가 여러 개면 가장 최근 파일)
#   · 홈택스: 첫 줄에 수출신고번호·선적일자·원화환산금액 칸이 있는 엑셀 (예: 6098107963_20261210_2026_11월.xlsx)
#   · 아마란스: '(13)수출신고번호'·'전표정보' 칸이 있는 수출실적명세서 조회 엑셀 (예: grid_excel_2026-12-10_16-32.xlsx)
# 참고로 읽음(없으면 그 칸만 비움):
#   · 그 달 결과 파일 'YYYY년 수출 (YYYY.MM)_M월반영.xlsx' 의 'YY.MM(NEW)' 시트 → 거래처·인보이스·유니패스 날짜·다음 달 이월
#   · 해외매출 자동전표 줄 csv(⑦) → 기타영세(신고번호 없는 툴링비·관세·고품 회수) 건수·금액 대조, 올린 전표가 그대로인지
#   · 도구\서울외국환중개_환율.csv → 환율이 그날 서울외국환중개 매매기준율과 같은지
# 결과 = 자료 폴더\'YYYY년 M월 수출실적명세서 비교.xlsx' (요약 / 비교 / 기타영세 / 홈택스 원본 / 아마란스 원본)
#   원래 두 파일은 손대지 않음. 결과 파일이 있으면 자료 폴더\백업\ 에 복사해 두고 새로 만듦(작업 폴더 임시 파일에서 만든 뒤 바꿈)
# 판단: 같음 / 선적일만 다름(금액 같음 — 고칠 것 없음) / 선적일·환율 다름(같은 달 안 1~4일은 BL 날짜 그대로 치는 작업 규칙 — 원화 차이만 확인)
#       / 에러(외화·통화·환율·선적 달 다름, 아마란스 환율이 매매기준율과 다름, 한쪽에만 있음)
# 기록: 자료 폴더\작업\비교_실행기록.txt, 비교_결과.txt → 버튼 파일 '수출실적명세서비교\수출실적명세서_비교_실행.xlsm'(매월마감_실행.xlsm 과 따로, 2026-12-10 사용자)이 읽어 보여 줌
param([string]$YM, [string]$Folder)
$ErrorActionPreference = 'Stop'
$ROOT = 'C:\ai\매월 매출마감 자료만들기'
$CMPROOT = Join-Path $ROOT '수출실적명세서비교'
Add-Type -AssemblyName System.IO.Compression.FileSystem
. 'C:\ai\도구\엑셀_준비대기.ps1'
if (-not ('XlPidNs.XlPid' -as [type])) { Add-Type -Namespace XlPidNs -Name XlPid -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p);' }
$INV = [Globalization.CultureInfo]::InvariantCulture

if (-not $YM) {
  $cand = @(Get-ChildItem -LiteralPath $CMPROOT -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^\d{6}$' -and @(Get-ChildItem -LiteralPath $_.FullName -File -Filter '*.xls*' -ErrorAction SilentlyContinue).Count } | Sort-Object Name)
  if (-not $cand.Count) { Write-Host '수출실적명세서비교 폴더에 자료가 든 YYYYMM 폴더가 없습니다.' -ForegroundColor Red; exit 1 }
  $YM = $cand[-1].Name
}
if ($YM -notmatch '^\d{6}$') { Write-Host '-YM 은 202611 처럼 6자리로 적어 주세요.' -ForegroundColor Red; exit 1 }
$Yr = [int]$YM.Substring(0, 4); $Mo = [int]$YM.Substring(4, 2); $first = [DateTime]::new($Yr, $Mo, 1)
$src = if ($Folder) { $Folder } else { Join-Path $CMPROOT $YM }
$workDir = Join-Path $src '작업'; New-Item -ItemType Directory -Force $workDir | Out-Null   # 자료 폴더가 없으면 이때 같이 생김(두 파일을 넣을 곳)
$logF = Join-Path $workDir '비교_실행기록.txt'; $doneF = Join-Path $workDir '비교_결과.txt'; $U8 = New-Object Text.UTF8Encoding($true)
[IO.File]::WriteAllText($logF, "$($Yr)년 $($Mo)월 수출실적명세서 비교 ($(Get-Date -f 'yyyy-MM-dd HH:mm:ss'))`r`n", $U8)
if (Test-Path -LiteralPath $doneF) { Remove-Item -LiteralPath $doneF }

# ── 작은 도우미 ─────────────────────────────────────────────
function Say([string]$t, [string]$fg = 'Gray') { Write-Host $t -ForegroundColor $fg; [IO.File]::AppendAllText($logF, "$t`r`n", $U8) }
function Done([string]$st, [string]$msg) { [IO.File]::WriteAllText($doneF, "$st`r`n$msg", $U8) }
$NOTES = New-Object Collections.Generic.List[string]
function Note([string]$lvl, [string]$t) { $NOTES.Add("[$lvl] $t"); Say "  [$lvl] $t" $(switch ($lvl) { '에러' { 'Red' } '알림' { 'Yellow' } default { 'DarkGray' } }) }
function NK($s) { ("$s" -replace '[\s\u3000]', '') }
function Num($v) {
  if ($null -eq $v) { return $null }
  if ($v -is [double] -or $v -is [int] -or $v -is [decimal]) { return [double]$v }
  $s = ("$v" -replace '[,\s]', ''); if ($s -eq '') { return $null }
  $d = 0.0; if ([double]::TryParse($s, [Globalization.NumberStyles]::Float, $INV, [ref]$d)) { return $d }; return $null
}
function N0($v) { if ($null -eq $v) { 0.0 } else { [double]$v } }
function Won($v) { '{0:N0}' -f [Math]::Round([double]$v) }
function FxTxt($v) { ([double]$v).ToString('#,##0.00') }
function RateTxt([string]$cur, $v) { if ($null -eq $v) { return '(없음)' }; if ($cur -eq 'KRW') { return '원화' }; if ($cur -eq 'JPY') { return ([double]$v).ToString('0.0000') }; ([double]$v).ToString('#,##0.0###') }
function Locked($f) { if (-not (Test-Path -LiteralPath $f)) { return $false }; try { $fs = [IO.File]::Open($f, 'Open', 'ReadWrite', 'None'); $fs.Close(); $false } catch { $true } }
function NumKey($s) { ("$s" -replace '[^0-9A-Za-z]', '').ToUpper() }
function IsDeclNo([string]$k) { $k -match '^\d{13}[A-Z]$' }
function ShowNo([string]$k) { if ($k.Length -eq 14) { $k.Substring(0, 5) + '-' + $k.Substring(5, 2) + '-' + $k.Substring(7, 7) } else { $k } }
function ToDate($v) {
  if ($null -eq $v) { return $null }
  if ($v -is [DateTime]) { return $v.Date }
  $s = "$v".Trim(); if ($s -eq '') { return $null }
  $d = [DateTime]::MinValue
  foreach ($fmt in @('yyyyMMdd', 'yyyy-MM-dd', 'yyyy.MM.dd', 'yyyy/MM/dd', 'yyyy-MM-dd HH:mm:ss', 'yyyy-MM-ddTHH:mm:ss')) { if ([DateTime]::TryParseExact($s, $fmt, $INV, [Globalization.DateTimeStyles]::None, [ref]$d)) { return $d.Date } }
  $n = Num $s; if ($null -ne $n -and $n -gt 20000 -and $n -lt 80000) { return [DateTime]::FromOADate($n).Date }
  return $null
}
$WKD = @('일', '월', '화', '수', '목', '금', '토')
# 날짜 → '11월 11일(수)'  (함수 이름을 'MD'로 하면 폴더 만들기(md) 별명이 대신 실행됨 — 2026-12-10)
function DayTxt($d) { if ($null -eq $d) { return '(날짜 없음)' }; "$($d.Month)월 $($d.Day)일($($WKD[[int]$d.DayOfWeek]))" }
function IsWeekend($d) { ($null -ne $d) -and ($d.DayOfWeek -eq [DayOfWeek]::Saturday -or $d.DayOfWeek -eq [DayOfWeek]::Sunday) }
function SumOf($list, [string]$prop) { $t = 0.0; foreach ($o in $list) { $t += N0 $o.$prop }; [Math]::Round($t, 2) }   # 소수 찌꺼기(0.0000000005 같은 것) 없애려고 둘째 자리에서 반올림
function SumCur($list, [string]$cur) { $t = 0.0; foreach ($o in $list) { if ($o.Cur -eq $cur) { $t += N0 $o.Fx } }; [Math]::Round($t, 2) }
function BGR([int]$rr, [int]$gg, [int]$bb) { $rr + 256 * $gg + 65536 * $bb }
# 엑셀에 값 넣기: PowerShell이 감싼 값(PSObject)은 엑셀로 못 넘어가므로 숫자는 [double], 나머지는 [string]으로 벗겨서 넣음 (다른 도구들과 같은 방식)
function ArrSet($arr, [int]$i, [int]$j, $v) {
  if ($null -eq $v) { return }
  $b = $v.psobject.BaseObject
  if ($b -is [double] -or $b -is [int] -or $b -is [long] -or $b -is [decimal] -or $b -is [single]) { $arr.SetValue([object][double]$b, $i, $j) } else { $arr.SetValue([object][string]$b, $i, $j) }
}
function PutRow($ws, [int]$r, [int]$c0, $vals) {
  $a = New-Object 'object[,]' 1, $vals.Count
  for ($j = 0; $j -lt $vals.Count; $j++) { ArrSet $a 0 $j $vals[$j] }
  $ws.Range($ws.Cells.Item($r, $c0), $ws.Cells.Item($r, $c0 + $vals.Count - 1)).Value2 = $a
}
function SetV($cell, $v) { $a = New-Object 'object[,]' 1, 1; ArrSet $a 0 0 $v; $cell.Value2 = $a }

# ── 엑셀 읽기 (xlsx 는 엑셀 없이, xls 는 엑셀로) ──────────────────
function XT($node) { if ($null -eq $node) { return '' }; if ($node -is [string]) { return $node }; if ($node -is [Array]) { return ((@($node) | ForEach-Object { XT $_ }) -join '') }; return [string]$node.InnerText }
$script:xlApp = $null
function Get-Xl {
  if (-not $script:xlApp) {
    # 새 엑셀을 띄움. 혹시 이미 켜져 있던 엑셀(사용자 창)에 붙으면 숨기기·닫기를 하지 않고 바로 멈춤 (버튼 파일에서 돌 때 사용자 엑셀이 켜져 있으므로)
    $pre = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
    $app = New-Object -ComObject Excel.Application; Wait-ExcelReady $app
    [uint32]$p0 = 0; try { [void][XlPidNs.XlPid]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$p0) } catch {}
    if ($p0 -and $pre -contains [int]$p0) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}; throw '도구가 새 엑셀을 띄우지 못하고 이미 켜져 있던 엑셀에 붙었습니다. 사용자 엑셀은 건드리지 않고 멈춥니다 — 엑셀 창을 모두 저장하고 닫은 뒤 다시 실행해 주세요.' }
    $script:xlPre = $pre; $script:xlApp = $app; $script:xlApp.Visible = $false; $script:xlApp.DisplayAlerts = $false
  }
  return $script:xlApp
}
function Close-MyExcel($app) {
  if (-not $app) { return }
  [uint32]$xp = 0; try { [void][XlPidNs.XlPid]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$xp) } catch {}
  try { foreach ($w0 in @($app.Workbooks)) { if ($w0) { $w0.Close($false) } } } catch {}
  try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  if ($xp -and @($script:xlPre) -notcontains [int]$xp) { $pr = Get-Process -Id $xp -ErrorAction SilentlyContinue; if ($pr -and $pr.ProcessName -eq 'EXCEL' -and $pr.MainWindowHandle -eq 0) { Stop-Process -Id $xp -Force -ErrorAction SilentlyContinue } }   # 내가 띄운 창 없는 엑셀만
}
function Read-BookCom([string]$path, $sheetNames) {
  $app = Get-Xl; $out = [ordered]@{}
  $wb0 = $app.Workbooks.Open($path, 0, $true)
  try {
    $list = if ($sheetNames) { @(@($wb0.Worksheets) | Where-Object { $sheetNames -contains $_.Name }) } else { @($wb0.Worksheets.Item(1)) }
    foreach ($ws0 in $list) {
      $ur = $ws0.UsedRange; $v2 = $ur.Value2; $r0 = $ur.Row; $c0 = $ur.Column
      $rows = New-Object Collections.Generic.List[object]
      if ($v2 -is [Array]) {
        for ($i = 1; $i -le $v2.GetLength(0); $i++) {
          $cells = @{}
          for ($j = 1; $j -le $v2.GetLength(1); $j++) { $x0 = $v2[$i, $j]; if ($null -ne $x0) { $cells[$c0 + $j - 1] = if ($x0 -is [double]) { $x0.ToString('R', $INV) } else { [string]$x0 } } }
          $rows.Add(@{ R = $r0 + $i - 1; C = $cells })
        }
      } elseif ($null -ne $v2) { $rows.Add(@{ R = $r0; C = @{ $c0 = [string]$v2 } }) }
      $out[[string]$ws0.Name] = $rows
    }
  } finally { $wb0.Close($false) }
  return $out
}
function Read-Book([string]$path, $sheetNames) {
  # 결과 = [ordered]@{ 시트이름 = List[ @{ R = 행번호; C = @{ 열번호 = 글자 } } ] }  ($sheetNames 가 없으면 첫 시트만)
  if ($path -match '\.xls$') { return (Read-BookCom $path $sheetNames) }
  $out = [ordered]@{}
  $tmp = Join-Path $env:TEMP ('cmp_' + [guid]::NewGuid().ToString('N') + '.xlsx'); Copy-Item -LiteralPath $path $tmp
  $zip = [IO.Compression.ZipFile]::OpenRead($tmp)
  try {
    $getX = { param($nm) $e = $zip.GetEntry($nm); if (-not $e) { return $null }; $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); try { [xml]$sr.ReadToEnd() } finally { $sr.Close() } }
    $ss = New-Object Collections.Generic.List[string]
    $sx = & $getX 'xl/sharedStrings.xml'
    if ($sx) { foreach ($si in @($sx.sst.si)) { if ($null -ne $si.t) { $ss.Add((XT $si.t)) } else { $ss.Add(((@($si.r) | ForEach-Object { XT $_.t }) -join '')) } } }
    $wbx = & $getX 'xl/workbook.xml'; $rel = & $getX 'xl/_rels/workbook.xml.rels'
    $sheets = @($wbx.workbook.sheets.sheet)
    $pick = if ($sheetNames) { @($sheets | Where-Object { $sheetNames -contains $_.name }) } else { @($sheets[0]) }
    foreach ($sh in $pick) {
      $rid = $sh.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
      $target = (@($rel.Relationships.Relationship) | Where-Object { $_.Id -eq $rid }).Target
      $target = if ($target -match '^/') { $target.TrimStart('/') } else { 'xl/' + $target }
      $sxml = & $getX $target
      $rows = New-Object Collections.Generic.List[object]
      foreach ($row in @($sxml.worksheet.sheetData.row)) {
        if ($null -eq $row) { continue }
        $cells = @{}
        foreach ($cx in @($row.c)) {
          if ($null -eq $cx) { continue }
          $colL = ($cx.GetAttribute('r') -replace '\d', ''); $ci = 0; foreach ($chx in $colL.ToCharArray()) { $ci = $ci * 26 + ([int]$chx - 64) }
          $ty = $cx.GetAttribute('t')
          $val = if ($ty -eq 's') { $ss[[int](XT $cx.v)] } elseif ($ty -eq 'inlineStr') { if ($null -ne $cx.is.t) { XT $cx.is.t } else { (@($cx.is.r) | ForEach-Object { XT $_.t }) -join '' } } else { XT $cx.v }
          $cells[$ci] = $val
        }
        $rows.Add(@{ R = [int]$row.GetAttribute('r'); C = $cells })
      }
      $out[[string]$sh.name] = $rows
    }
  } finally { $zip.Dispose(); Remove-Item -LiteralPath $tmp -Force }
  return $out
}
function RowText($row) { (@($row.C.Values) | ForEach-Object { NK $_ }) -join '|' }
function HeadText($rows, [int]$n) { $t = ''; for ($i = 0; $i -lt [Math]::Min($n, $rows.Count); $i++) { $t += '|' + (RowText $rows[$i]) }; $t }

# ── 서울외국환중개 매매기준율 (③이 모아 둔 표) ───────────────────
$smbs = @{}
$fxF = Join-Path $ROOT '도구\서울외국환중개_환율.csv'
if (Test-Path -LiteralPath $fxF) { foreach ($rw in (Import-Csv -LiteralPath $fxF -Encoding UTF8)) { $d0 = ToDate $rw.날짜; if ($d0) { $smbs[$d0.ToString('yyyy-MM-dd')] = $rw } } }
function Smbs([string]$cur, $d) {
  # 그날 매매기준율. 주말·공휴일(표에 빈칸)은 앞 영업일. 평일인데 표에 그날이 없으면 확인 못 함($null)
  if ($null -eq $d -or ($cur -ne 'USD' -and $cur -ne 'JPY')) { return $null }
  for ($k = 0; $k -le 7; $k++) {
    $dd = $d.AddDays(-$k); $row = $smbs[$dd.ToString('yyyy-MM-dd')]
    if ($row) { $v = Num $row.$cur; if ($null -ne $v -and $v -ne 0) { return [pscustomobject]@{ Date = $dd; Rate = $v } }; continue }
    if (IsWeekend $dd) { continue }
    return $null
  }
  return $null
}

# ── 한 줄 비교 ───────────────────────────────────────────────
function Compare-One([string]$key, $hr, $ar) {
  $res = if ($resMap.ContainsKey($key)) { $resMap[$key] } else { $null }
  $vat = if ($vatBy.ContainsKey($key)) { $vatBy[$key] } else { $null }
  $cust = if ($res) { $res.Cust } elseif ($vat) { $vat.Cust } else { '' }
  $invNo = if ($res) { $res.Inv } elseif ($vat) { $vat.Inv } else { '' }   # $inv 로 쓰면 숫자 읽기용 $INV 와 겹침(대소문자 구분 안 함)
  $uni = if ($res) { $res.Uni } else { $null }
  $lvl = 'ok'; $resTxt = '같음'; $memo = New-Object Collections.Generic.List[string]; $diff = @{}
  $wonDiff = (N0 $(if ($ar) { $ar.Won })) - (N0 $(if ($hr) { $hr.Won }))
  if ($hr -and -not $ar) {
    $lvl = 'err'; $resTxt = '홈택스에만 있음'
    if ($res -and $res.Carry) { $memo.Add("수출 파일에서 다음 달 이월로 둔 건(유니패스 칸 $(DayTxt $res.Uni)) — 홈택스는 $(DayTxt $hr.Date) 선적으로 이번 달에 잡음, 이월이 맞는지 확인") }
    elseif ($res) { $memo.Add('수출 파일엔 이번 달 매출로 있는데 아마란스 수출실적명세서에 이 신고번호가 없음 — 그 전표 부가세 줄에 수출신고번호가 빠져 기타영세로 들어갔는지 확인') }
    else { $memo.Add('수출 파일에도 없는 신고번호 — 어느 수출 건인지(다른 달 매출·샘플 등) 확인') }
  } elseif ($ar -and -not $hr) {
    $lvl = 'err'; $resTxt = '아마란스에만 있음'
    if ($uni -and ($uni.Month -ne $Mo -or $uni.Year -ne $Yr)) { $memo.Add("수출 파일 유니패스 칸이 $($uni.Year)년 $(DayTxt $uni) — 홈택스는 그 달 목록에 잡힘, 아마란스 전표 달 확인") }
    else { $memo.Add("홈택스 $($Mo)월 목록에 없음 — 선적일이 다른 달이거나 신고번호가 틀렸는지 확인") }
  } else {
    $hRate = if ($hr.Cur -eq 'KRW') { 1.0 } else { N0 $hr.Rate }; $aRate = if ($ar.Cur -eq 'KRW') { 1.0 } else { N0 $ar.Rate }
    $dSame = ($null -ne $hr.Date -and $null -ne $ar.Date -and $hr.Date -eq $ar.Date)
    $cSame = ($hr.Cur -eq $ar.Cur)
    $rSame = [Math]::Abs($hRate - $aRate) -lt 0.000001
    $fSame = [Math]::Abs($hr.Fx - $ar.Fx) -lt 0.005
    $wSame = [Math]::Abs($wonDiff) -lt 0.5
    $mSame = ($null -ne $hr.Date -and $null -ne $ar.Date -and $hr.Date.Year -eq $ar.Date.Year -and $hr.Date.Month -eq $ar.Date.Month)
    if (-not $dSame) { $diff['Date'] = 1 }; if (-not $cSame) { $diff['Cur'] = 1 }; if (-not $rSame) { $diff['Rate'] = 1 }; if (-not $fSame) { $diff['Fx'] = 1 }; if (-not $wSame) { $diff['Won'] = 1 }
    $errs = @()
    if (-not $cSame) { $errs += "통화가 다름(홈택스 $($hr.Cur) · 아마란스 $($ar.Cur))" }
    if (-not $fSame) { $errs += "외화 금액이 다름(홈택스 $(FxTxt $hr.Fx) · 아마란스 $(FxTxt $ar.Fx)) — 인보이스·면장 금액 확인" }
    if (-not $mSame) { $errs += "선적 달이 다름(홈택스 $(DayTxt $hr.Date) · 아마란스 $(DayTxt $ar.Date)) — 유니패스 선적일 기준으로 어느 달 매출인지 확인" }
    if ($errs.Count) {
      $lvl = 'err'; $resTxt = if (-not $fSame) { '외화 다름' } elseif (-not $cSame) { '통화 다름' } else { '선적 달 다름' }
      foreach ($e0 in $errs) { $memo.Add($e0) }
    } elseif ($dSame -and $rSame -and $wSame) {
    } elseif (-not $dSame -and $rSame -and $wSame) {
      $lvl = 'info'; $resTxt = '선적일만 다름(금액 같음)'
      $why = if ($hr.Cur -eq 'KRW') { '원화 수출이라' } elseif ((IsWeekend $hr.Date) -or (IsWeekend $ar.Date)) { '주말이라 환율이 같아' } else { '환율이 같아' }
      $memo.Add("선적일 홈택스 $(DayTxt $hr.Date) · 아마란스 $(DayTxt $ar.Date) — $why 금액 차이 없음")
    } elseif (-not $dSame) {
      $lvl = 'warn'; $resTxt = '선적일·환율 다름'
      $more = if ($wonDiff -gt 0) { '아마란스가 많음' } else { '아마란스가 적음' }
      $memo.Add("선적일 홈택스 $(DayTxt $hr.Date) · 아마란스 $(DayTxt $ar.Date), 환율 $(RateTxt $hr.Cur $hRate) · $(RateTxt $ar.Cur $aRate) → 원화 $(Won ([Math]::Abs($wonDiff)))원 차이($more)")
    } elseif (-not $rSame) {
      $lvl = 'err'; $resTxt = '환율 다름'
      $memo.Add("같은 날인데 환율이 다름(홈택스 $(RateTxt $hr.Cur $hRate) · 아마란스 $(RateTxt $ar.Cur $aRate)) → 원화 $(Won ([Math]::Abs($wonDiff)))원 차이")
    } else {
      $lvl = 'warn'; $resTxt = '원화만 다름'
      $memo.Add("날짜·환율·외화가 같은데 원화가 $(Won ([Math]::Abs($wonDiff)))원 다름 — 원 단위 버림·반올림 차이인지 확인")
    }
    if (-not $dSame -and $mSame) {
      $gap = [int][Math]::Abs(($hr.Date - $ar.Date).TotalDays)
      if ($null -ne $uni) {
        if ($uni -eq $hr.Date) { $memo.Add("수출 파일 유니패스 칸도 $(DayTxt $uni) — 같은 달 안 $($gap)일 차이라 BL 날짜 그대로 친 건(작업 규칙)") }
        else { $memo.Add("수출 파일 유니패스 칸은 $(DayTxt $uni) — 홈택스 선적일과 다름, 확인") }
      } elseif ($res) { $memo.Add('수출 파일 유니패스 칸이 비어 있음 — 유니패스 선적일 확인') }
      if ($gap -gt 4) { $memo.Add("날짜가 $($gap)일 차이(4일 넘음) — 확인"); if ($lvl -ne 'err') { $lvl = 'warn' } }
    }
    $sa = Smbs $ar.Cur $ar.Date
    if ($sa -and [Math]::Abs($sa.Rate - $aRate) -ge 0.000001) {
      if ($lvl -ne 'err') { $lvl = 'err'; $resTxt = '아마란스 환율 틀림' }
      $memo.Add("아마란스 환율 $(RateTxt $ar.Cur $aRate)이 $(DayTxt $ar.Date) 서울외국환중개 매매기준율 $(RateTxt $ar.Cur $sa.Rate)과 다름")
    }
    $sh = Smbs $hr.Cur $hr.Date
    if ($sh -and [Math]::Abs($sh.Rate - $hRate) -ge 0.000001) { $memo.Add("참고: 홈택스 환율 $(RateTxt $hr.Cur $hRate)이 $(DayTxt $hr.Date) 서울외국환중개 매매기준율 $(RateTxt $hr.Cur $sh.Rate)과 다름") }
    if ($ar.Err) { if ($lvl -eq 'ok' -or $lvl -eq 'info') { $lvl = 'warn'; $resTxt = '아마란스 오류내역' }; $memo.Add("아마란스 오류내역 칸: $($ar.Err)") }
    if ($vat) {
      $vd = @()
      if ($vat.Date -ne $ar.Date) { $vd += "날짜 $(DayTxt $vat.Date)" }
      if ([Math]::Abs($vat.Won - $ar.Won) -ge 0.5) { $vd += "원화 $(Won $vat.Won)" }
      if ([Math]::Abs($vat.Fx - $ar.Fx) -ge 0.005) { $vd += "외화 $(FxTxt $vat.Fx)" }
      if ($vd.Count) { if ($lvl -eq 'ok' -or $lvl -eq 'info') { $lvl = 'warn'; $resTxt = '전표가 자동전표 자료와 다름' }; $memo.Add("아마란스 전표가 해외 자동전표 자료와 다름(자료: $($vd -join ', ')) — 올린 뒤 전표를 고쳤는지 확인") }
    } elseif ($vatList.Count) {
      if ($lvl -eq 'ok' -or $lvl -eq 'info') { $lvl = 'warn'; $resTxt = '자동전표 자료에 없음' }
      $memo.Add('해외 자동전표 자료에 없는 신고번호 — 손으로 친 전표인지 확인')
    }
  }
  [pscustomobject]@{ Key = $key; H = $hr; A = $ar; Cust = $cust; Inv = $invNo; Uni = $uni; Lvl = $lvl; Res = $resTxt; Memo = ($memo -join ' / '); Diff = $diff; WonDiff = $wonDiff }
}

$outName = "$($Yr)년 $($Mo)월 수출실적명세서 비교.xlsx"
$outF = Join-Path $src $outName
$exitCode = 0
try {
  if (-not (Test-Path -LiteralPath $src)) { throw "자료 폴더가 없습니다: $src — 이 폴더를 만들고 홈택스·아마란스 엑셀을 넣어 주세요." }
  Say "자료 폴더: $src"
  if (Locked $outF) { throw "결과 파일 '$outName' 이 엑셀에서 열려 있습니다. 닫고 다시 실행해 주세요." }

  # ① 두 파일 찾기 (첫 줄 머리글로 구분)
  $files = @(Get-ChildItem -LiteralPath $src -File | Where-Object { $_.Extension -match '^\.xlsx?$' -and $_.Name -notlike '~$*' -and $_.Name -ne $outName } | Sort-Object LastWriteTime -Descending)
  $homeCands = @(); $amaCands = @(); $bookRows = @{}
  foreach ($f in $files) {
    $bk = $null; try { $bk = Read-Book $f.FullName $null } catch { Note '참고' "'$($f.Name)' 을 읽지 못해 건너뜀 ($($_.Exception.Message))"; continue }
    if ($bk.Count -eq 0) { continue }
    $rows = $bk[0]; $bookRows[$f.FullName] = $rows
    $ht = HeadText $rows 3
    if ($ht -match '수출신고번호' -and $ht -match '선적일자' -and $ht -match '원화환산금액') { $homeCands += $f }
    elseif ($ht -match '수출신고번호' -and $ht -match '전표정보') { $amaCands += $f }
  }
  if (-not $homeCands.Count) { throw "홈택스 수출실적 엑셀을 찾지 못했습니다(첫 줄에 수출신고번호·선적일자·원화환산금액 칸이 있는 파일). 홈택스에서 받은 파일을 '$src' 에 넣어 주세요." }
  if (-not $amaCands.Count) { throw "아마란스 수출실적명세서 엑셀을 찾지 못했습니다('(13)수출신고번호'·'전표정보' 칸이 있는 파일). 아마란스 수출실적명세서 조회 화면에서 엑셀로 받아 '$src' 에 넣어 주세요." }
  $hF = $homeCands[0]; $aF = $amaCands[0]
  if ($homeCands.Count -gt 1) { Note '알림' "홈택스 파일이 $($homeCands.Count)개라 가장 최근 것 '$($hF.Name)' 을 씀" }
  if ($amaCands.Count -gt 1) { Note '알림' "아마란스 파일이 $($amaCands.Count)개라 가장 최근 것 '$($aF.Name)' 을 씀" }
  Say "홈택스: $($hF.Name) ($($hF.LastWriteTime.ToString('yyyy-MM-dd HH:mm')))"
  Say "아마란스: $($aF.Name) ($($aF.LastWriteTime.ToString('yyyy-MM-dd HH:mm')))"
  if ($hF.Name -match '_(\d{4})_(\d{1,2})월') { if ([int]$Matches[1] -ne $Yr -or [int]$Matches[2] -ne $Mo) { throw "홈택스 파일 '$($hF.Name)' 은 $($Matches[1])년 $($Matches[2])월 자료입니다. $($Yr)년 $($Mo)월 파일을 넣어 주세요." } }

  # ② 홈택스 읽기
  $hRows = $bookRows[$hF.FullName]
  $hi = -1; for ($i = 0; $i -lt $hRows.Count; $i++) { if ((RowText $hRows[$i]) -match '수출신고번호') { $hi = $i; break } }
  $hc = @{}
  foreach ($k in $hRows[$hi].C.Keys) { $t = NK $hRows[$hi].C[$k]; foreach ($nm in @('일련번호', '수출신고번호', '선적일자', '통화코드', '환율', '외화금액', '원화환산금액')) { if (-not $hc.ContainsKey($nm) -and $t -like "*$nm*") { $hc[$nm] = $k } } }
  foreach ($nm in @('수출신고번호', '선적일자', '통화코드', '환율', '외화금액', '원화환산금액')) { if (-not $hc.ContainsKey($nm)) { throw "홈택스 파일에 '$nm' 칸이 없습니다." } }
  $homeList = New-Object Collections.Generic.List[object]
  for ($i = $hi + 1; $i -lt $hRows.Count; $i++) {
    $cc = $hRows[$i].C; $raw = [string]$cc[$hc['수출신고번호']]; $key = NumKey $raw
    if (-not (IsDeclNo $key)) { continue }
    $homeList.Add([pscustomobject]@{ No = $(if ($hc.ContainsKey('일련번호')) { Num $cc[$hc['일련번호']] }); Key = $key; Raw = $raw.Trim(); Date = ToDate $cc[$hc['선적일자']]; Cur = ([string]$cc[$hc['통화코드']]).Trim().ToUpper(); Rate = Num $cc[$hc['환율']]; Fx = N0 (Num $cc[$hc['외화금액']]); Won = N0 (Num $cc[$hc['원화환산금액']]) })
  }
  Say "홈택스 수출실적 $($homeList.Count)건, 원화 $(Won (SumOf $homeList 'Won'))"

  # ③ 아마란스 읽기
  $aRows = $bookRows[$aF.FullName]
  $ai = -1; for ($i = 0; $i -lt $aRows.Count; $i++) { if ((RowText $aRows[$i]) -match '수출신고번호') { $ai = $i; break } }
  $acol = @{}
  $heads = New-Object Collections.Generic.List[object]; $heads.Add($aRows[$ai]); if ($ai + 1 -lt $aRows.Count) { $heads.Add($aRows[$ai + 1]) }
  foreach ($rr in $heads) { foreach ($k in $rr.C.Keys) { $t = NK $rr.C[$k]; foreach ($pr2 in @(@('구분', '구분'), @('건수', '건수'), @('번호', '수출신고번호'), @('일자', '일자'), @('통화', '통화'), @('환율', '환율'), @('외화', '외화'), @('원화', '원화'), @('오류', '오류'), @('전표', '전표'))) { if (-not $acol.ContainsKey($pr2[0]) -and $t -like "*$($pr2[1])*") { $acol[$pr2[0]] = $k } } } }
  foreach ($nm in @('구분', '번호', '일자', '통화', '환율', '외화', '원화')) { if (-not $acol.ContainsKey($nm)) { throw "아마란스 파일에서 '$nm' 칸을 찾지 못했습니다." } }
  $amaList = New-Object Collections.Generic.List[object]; $amaEtc = $null; $amaTot = $null; $amaOther = @()
  for ($i = $ai + 1; $i -lt $aRows.Count; $i++) {
    $cc = $aRows[$i].C; $kind = NK $cc[$acol['구분']]; $raw = [string]$cc[$acol['번호']]; $key = NumKey $raw
    $cnt = $(if ($acol.ContainsKey('건수')) { Num $cc[$acol['건수']] }); $fxv = N0 (Num $cc[$acol['외화']]); $wonv = N0 (Num $cc[$acol['원화']])
    if (IsDeclNo $key) {
      $amaList.Add([pscustomobject]@{ Kind = $kind; Key = $key; Raw = $raw.Trim(); Date = ToDate $cc[$acol['일자']]; Cur = ([string]$cc[$acol['통화']]).Trim().ToUpper(); Rate = Num $cc[$acol['환율']]; Fx = $fxv; Won = $wonv; Doc = $(if ($acol.ContainsKey('전표')) { ([string]$cc[$acol['전표']]).Trim() } else { '' }); Err = $(if ($acol.ContainsKey('오류')) { ([string]$cc[$acol['오류']]).Trim() } else { '' }) })
    } elseif ($kind -match '기타영세') { $amaEtc = [pscustomobject]@{ Cnt = N0 $cnt; Fx = $fxv; Won = $wonv } }
    elseif ($kind -match '합계') { $amaTot = [pscustomobject]@{ Cnt = N0 $cnt; Fx = $fxv; Won = $wonv } }
    elseif ($kind -ne '' -and ($wonv -ne 0 -or $fxv -ne 0)) { $amaOther += [pscustomobject]@{ Kind = $kind; Cnt = N0 $cnt; Fx = $fxv; Won = $wonv }; Note '알림' "아마란스 '$kind' 줄(신고번호 없음, $(Won $wonv)원)은 요약에 따로 보여 줌" }
  }
  Say "아마란스 수출재화 $($amaList.Count)건 $(Won (SumOf $amaList 'Won'))원, 기타영세 $(if ($amaEtc) { "$($amaEtc.Cnt)건 $(Won $amaEtc.Won)원" } else { '없음' }), 합계 $(if ($amaTot) { "$($amaTot.Cnt)건 $(Won $amaTot.Won)원" } else { '줄 없음' })"

  # 달 확인
  foreach ($pr3 in @(@('홈택스', $homeList), @('아마란스', $amaList))) {
    $lst = $pr3[1]; $off = @($lst | Where-Object { $null -eq $_.Date -or $_.Date.Year -ne $Yr -or $_.Date.Month -ne $Mo })
    if ($lst.Count -and $off.Count -gt $lst.Count / 2) { throw "$($pr3[0]) 자료의 날짜가 대부분 $($Yr)년 $($Mo)월이 아닙니다 — 다른 달 파일인지 확인해 주세요." }
    if ($off.Count) { Note '알림' "$($pr3[0]) 자료에 $($Mo)월이 아닌(또는 날짜 없는) 줄 $($off.Count)건: $((@($off) | ForEach-Object { ShowNo $_.Key }) -join ', ')" }
  }

  # ④ 참고 자료: 수출 파일(거래처·인보이스·유니패스·이월)
  $resMap = @{}
  $resF = Join-Path (Join-Path $ROOT $YM) "$($Yr)년 수출 ($($Yr).$($first.ToString('MM')))_$($Mo)월반영.xlsx"
  $resSheet = $first.ToString('yy') + '.' + $first.ToString('MM') + '(NEW)'
  if (Test-Path -LiteralPath $resF) {
    try {
      $rb = Read-Book $resF @($resSheet)
      if ($rb.Count -eq 0) { Note '참고' "수출 파일에 '$resSheet' 시트가 없어 거래처·유니패스 칸은 비움" }
      else {
        $rr = $rb[0]; $ri = -1
        for ($i = 0; $i -lt $rr.Count; $i++) { $t = RowText $rr[$i]; if ($t -match '면장번호' -and $t -match '(?i)invoice') { $ri = $i; break } }
        if ($ri -lt 0) { throw "'$resSheet' 시트에서 머리글(Invoice·면장번호) 줄을 찾지 못함" }
        $rc = @{}
        foreach ($k in $rr[$ri].C.Keys) {
          $t = NK $rr[$ri].C[$k]
          if (-not $rc.ContainsKey('거래처') -and $t -like '*거래처*') { $rc['거래처'] = $k }
          if (-not $rc.ContainsKey('Inv') -and $t -match '(?i)invoice') { $rc['Inv'] = $k }
          if (-not $rc.ContainsKey('면장') -and $t -like '*면장번호*') { $rc['면장'] = $k }
          if (-not $rc.ContainsKey('유니') -and $t -like '*유니패스*') { $rc['유니'] = $k }
          if (-not $rc.ContainsKey('BL') -and $t -like '*BL일자*' -and $t -notlike '*유니패스*') { $rc['BL'] = $k }
        }
        if ($ri + 1 -lt $rr.Count) { foreach ($k in $rr[$ri + 1].C.Keys) { $t = NK $rr[$ri + 1].C[$k]; if (-not $rc.ContainsKey('이월') -and $t -eq '이월') { $rc['이월'] = $k } } }
        for ($i = $ri + 2; $i -lt $rr.Count; $i++) {
          $cc = $rr[$i].C; $cu = NK $cc[$rc['거래처']]
          if ($cu -match '^총') { break }
          $key = NumKey $cc[$rc['면장']]
          if (-not (IsDeclNo $key) -or $resMap.ContainsKey($key)) { continue }
          $resMap[$key] = [pscustomobject]@{ Cust = ([string]$cc[$rc['거래처']]).Trim(); Inv = ([string]$cc[$rc['Inv']]).Trim(); Uni = $(if ($rc.ContainsKey('유니')) { ToDate $cc[$rc['유니']] }); Bl = $(if ($rc.ContainsKey('BL')) { ToDate $cc[$rc['BL']] }); Carry = $(if ($rc.ContainsKey('이월')) { (N0 (Num $cc[$rc['이월']])) -ne 0 } else { $false }) }
        }
        Say "수출 파일 '$resSheet' 시트: 수출신고번호 $($resMap.Count)건 (거래처·인보이스·유니패스 날짜)"
      }
    } catch { Note '참고' "수출 파일을 읽지 못해 거래처·유니패스 칸은 비움 ($($_.Exception.Message))" }
  } else { Note '참고' "수출 파일 '$(Split-Path $resF -Leaf)' 이 없어 거래처·유니패스 칸은 비움" }

  # ⑤ 참고 자료: 해외매출 자동전표 줄 csv(⑦)의 부가세 줄
  $vatList = @(); $vatBy = @{}
  $csvF = Join-Path $ROOT "해외자동전표\$YM\해외매출_자동전표_$($YM)_줄.csv"
  if (Test-Path -LiteralPath $csvF) {
    $vatList = @(Import-Csv -LiteralPath $csvF -Encoding UTF8 | Where-Object { "$($_.계정과목)".Trim() -eq '2550000' } | ForEach-Object {
        $cur = "$($_.환종)".Trim().ToUpper(); $rt = Num $_.환율; if ($cur -eq 'JPY' -and $null -ne $rt) { $rt = $rt / 100 }
        [pscustomobject]@{ Date = ToDate $_.작성일자; DocNo = [int](N0 (Num $_.작성번호)); Cust = "$($_.거래처명)".Trim(); Inv = "$($_.인보이스)".Trim(); Won = N0 (Num $_.공급가액); Cur = $cur; Fx = N0 (Num $_.외화금액); Rate = $rt; Key = NumKey $_.수출신고번호 } })
    foreach ($v0 in $vatList) { if ($v0.Key -and -not $vatBy.ContainsKey($v0.Key)) { $vatBy[$v0.Key] = $v0 } }
    Say "해외 자동전표 자료(⑦): 부가세 줄 $($vatList.Count)개, 공급가액 $(Won (SumOf $vatList 'Won'))"
  } else { Note '참고' '해외매출 자동전표 줄 자료(⑦)가 없어 기타영세 대조는 건너뜀' }
  if (-not $smbs.Count) { Note '참고' '서울외국환중개 환율표가 없어 매매기준율 확인은 건너뜀' }

  # ⑥ 수출신고번호로 짝짓기 (홈택스 순서 → 아마란스에만 있는 것)
  $hBy = @{}; foreach ($o in $homeList) { if (-not $hBy.ContainsKey($o.Key)) { $hBy[$o.Key] = New-Object Collections.Generic.List[object] }; $hBy[$o.Key].Add($o) }
  $aBy = @{}; foreach ($o in $amaList) { if (-not $aBy.ContainsKey($o.Key)) { $aBy[$o.Key] = New-Object Collections.Generic.List[object] }; $aBy[$o.Key].Add($o) }
  $order = New-Object Collections.Generic.List[string]
  foreach ($o in $homeList) { if (-not $order.Contains($o.Key)) { $order.Add($o.Key) } }
  foreach ($o in $amaList) { if (-not $order.Contains($o.Key)) { $order.Add($o.Key) } }
  $cmpRows = New-Object Collections.Generic.List[object]
  foreach ($key in $order) {
    $hl = @(); if ($hBy.ContainsKey($key)) { $hl = @($hBy[$key] | Sort-Object Date) }   # if 식의 결과로 받으면 한 건일 때 목록이 풀려 .Count 가 없음(5.1)
    $al = @(); if ($aBy.ContainsKey($key)) { $al = @($aBy[$key] | Sort-Object Date) }
    if ($hl.Count -gt 1 -or $al.Count -gt 1) { Note '알림' "수출신고번호 $(ShowNo $key) 가 여러 줄(홈택스 $($hl.Count) · 아마란스 $($al.Count)) — 날짜 순서대로 짝지음" }
    for ($p = 0; $p -lt [Math]::Max($hl.Count, $al.Count); $p++) {
      $hr0 = if ($p -lt $hl.Count) { $hl[$p] } else { $null }
      $ar0 = if ($p -lt $al.Count) { $al[$p] } else { $null }
      $cmpRows.Add((Compare-One $key $hr0 $ar0))
    }
  }
  Say "짝지은 줄 $($cmpRows.Count)개 (수출신고번호 $($order.Count)개)"
  $LVORDER = @{ ok = 0; info = 1; warn = 2; err = 3 }
  $LVNOTE = @{ info = '참고'; warn = '알림'; err = '에러' }
  foreach ($q in $cmpRows) { if ($q.Lvl -ne 'ok') { Note $LVNOTE[$q.Lvl] "$(ShowNo $q.Key) $($q.Cust) $($q.Inv): $($q.Res)$(if ([Math]::Abs($q.WonDiff) -ge 0.5) { " (원화 차이 $(Won $q.WonDiff))" })" } }

  # ⑦ 기타영세 대조 (자동전표 자료 중 아마란스 수출재화에 없는 신고번호·신고번호 없는 줄)
  $etcList = @($vatList | Where-Object { -not $_.Key -or -not $aBy.ContainsKey($_.Key) } | Sort-Object Date, DocNo)
  $etcMsg = ''; $etcLvl = 'ok'
  if ($amaEtc -and $vatList.Count) {
    $eCnt = $etcList.Count; $eWon = SumOf $etcList 'Won'; $eFx = SumOf $etcList 'Fx'; $handCnt = @($etcList | Where-Object { $_.DocNo -ge 9000 }).Count
    $sameCnt = ($amaEtc.Cnt -eq $eCnt); $sameWon = ([Math]::Abs($amaEtc.Won - $eWon) -lt 0.5); $sameFx = ([Math]::Abs($amaEtc.Fx - $eFx) -lt 0.005)
    if ($sameCnt -and $sameWon -and $sameFx) { $etcMsg = "기타영세 $($eCnt)건 · 원화 $(Won $eWon)원 · 외화 $(FxTxt $eFx) 모두 해외 자동전표 자료와 같음"; Note '참고' $etcMsg }
    elseif ($sameCnt -and $sameWon) {
      $etcLvl = 'warn'
      $etcMsg = "기타영세 $($eCnt)건 · 원화 $(Won $eWon)원은 같고 외화 합계만 다름(아마란스 $(FxTxt $amaEtc.Fx) · 자료 $(FxTxt $eFx), 차이 $(FxTxt ($amaEtc.Fx - $eFx)))" + $(if ($handCnt) { " — 자동전표로 올리지 않은 손 전표 $($handCnt)건(고품 회수 등)의 부가세 줄 외화 칸이 자료와 다를 수 있음, 아마란스에서 그 전표 외화 확인" } else { ' — 아마란스 기타영세 전표의 외화 칸 확인' })
      Note '알림' $etcMsg
    } else {
      $etcLvl = 'err'
      $etcMsg = "기타영세가 해외 자동전표 자료와 다름: 건수 아마란스 $($amaEtc.Cnt) · 자료 $eCnt, 원화 아마란스 $(Won $amaEtc.Won) · 자료 $(Won $eWon) — 신고번호 없이 친 전표가 더 있거나 빠졌는지 확인"
      Note '에러' $etcMsg
    }
  } elseif ($amaEtc) { $etcMsg = "기타영세 $($amaEtc.Cnt)건 $(Won $amaEtc.Won)원 (자동전표 자료가 없어 대조 안 함)" }
  elseif ($etcList.Count) { $etcLvl = 'err'; $etcMsg = "아마란스에 기타영세 줄이 없는데 자동전표 자료엔 신고번호 없는 줄이 $($etcList.Count)개 있음 — 확인"; Note '에러' $etcMsg }

  # 합계 확인
  $hWon = SumOf $homeList 'Won'; $aWon = SumOf $amaList 'Won'; $vatWon = SumOf $vatList 'Won'
  $amaSum = $aWon + $(if ($amaEtc) { $amaEtc.Won } else { 0 }) + (SumOf $amaOther 'Won')
  if ($amaTot -and [Math]::Abs($amaTot.Won - $amaSum) -ge 0.5) { Note '알림' "아마란스 파일의 합계 줄($(Won $amaTot.Won))이 줄들의 합($(Won $amaSum))과 다름 — 조회 화면을 다시 받아 주세요" }
  $totMsg = ''
  if ($amaTot -and $vatList.Count) {
    if ([Math]::Abs($amaTot.Won - $vatWon) -lt 0.5 -and $amaTot.Cnt -eq $vatList.Count) { $totMsg = "아마란스 합계 $($amaTot.Cnt)건 $(Won $amaTot.Won)원 = 해외 자동전표 자료 합계(같음)" }
    else { $totMsg = "아마란스 합계 $($amaTot.Cnt)건 $(Won $amaTot.Won)원 · 해외 자동전표 자료 $($vatList.Count)건 $(Won $vatWon)원 — 차이 $(Won ($amaTot.Won - $vatWon))원, 확인"; Note '알림' $totMsg }
  }
  $curs = New-Object Collections.Generic.List[string]; foreach ($c0 in 'USD', 'JPY', 'KRW') { $curs.Add($c0) }
  foreach ($lst0 in @($homeList, $amaList)) { foreach ($o in $lst0) { if (-not $curs.Contains([string]$o.Cur)) { $curs.Add([string]$o.Cur); Note '알림' "처음 보는 통화 '$($o.Cur)' — 요약 표엔 USD·JPY·KRW만 칸이 있음" } } }

  # ⑧ 결과 엑셀 만들기
  Say '결과 엑셀 만드는 중...'
  $xl = Get-Xl; $xl.ScreenUpdating = $false
  $wb = $xl.Workbooks.Add(); while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
  $wsS = $wb.Worksheets.Item(1); $wsS.Name = '요약'
  $wsC = $wb.Worksheets.Add([Reflection.Missing]::Value, $wsS); $wsC.Name = '비교'
  $wsE = $wb.Worksheets.Add([Reflection.Missing]::Value, $wsC); $wsE.Name = '기타영세(신고번호 없음)'
  foreach ($w1 in @($wsS, $wsC, $wsE)) { $w1.Cells.Font.Name = '맑은 고딕'; $w1.Cells.Font.Size = 10 }
  $CLR = @{ info = (BGR 0xC6 0xEF 0xCE); warn = (BGR 0xFF 0xEB 0x9C); err = (BGR 0xFF 0xC7 0xCE); head = (BGR 0xD9 0xD9 0xD9); home = (BGR 0xDD 0xEB 0xF7); ama = (BGR 0xE2 0xEF 0xDA); cmp = (BGR 0xFF 0xF2 0xCC); ref = (BGR 0xED 0xED 0xED) }
  function Rg($ws, [int]$r1, [int]$c1, [int]$r2, [int]$c2) { , $ws.Range($ws.Cells.Item($r1, $c1), $ws.Cells.Item($r2, $c2)) }   # 앞의 쉼표: 범위를 칸마다 풀어 돌려주지 않게
  function Box($rg) { $rg.Borders.LineStyle = 1; $rg.Borders.Weight = 2 }
  $made = Get-Date -f 'yyyy-MM-dd HH:mm'

  # 비교 시트
  $HDR = @('일련번호', '수출신고번호', '선적일자', '통화코드', '환율', '외화금액', '원화환산금액', '선(기)적 일자', '통화코드', '환율', '외화', '원화', '전표정보', '원화 차이 (아마란스−홈택스)', '결과', '확인할 것', '거래처', '인보이스', '유니패스 선적일')
  SetV $wsC.Cells.Item(1, 1) "$($Yr)년 $($Mo)월 수출실적명세서 비교 — 홈택스 ↔ 아마란스 (수출신고번호별)"; $wsC.Cells.Item(1, 1).Font.Size = 14; $wsC.Cells.Item(1, 1).Font.Bold = $true
  SetV $wsC.Cells.Item(2, 1) "홈택스: $($hF.Name)   /   아마란스: $($aF.Name)   /   만든 때 $made"
  $grp = @(@(1, 7, '홈택스 수출실적 (관세청 자료 · 유니패스 선적일 기준)', $CLR.home), @(8, 13, '아마란스 수출실적명세서 (전표 부가세 줄)', $CLR.ama), @(14, 16, '비교', $CLR.cmp), @(17, 19, "참고: 수출 파일 '$resSheet' 시트", $CLR.ref))
  foreach ($g in $grp) { $rg = Rg $wsC 3 $g[0] 3 $g[1]; $rg.Merge(); SetV $rg.Cells.Item(1, 1) $g[2]; $rg.Interior.Color = $g[3]; $rg.HorizontalAlignment = -4108; $rg.Font.Bold = $true; Box $rg }
  PutRow $wsC 4 1 $HDR
  $rgH = Rg $wsC 4 1 4 19; $rgH.Font.Bold = $true; $rgH.Interior.Color = $CLR.head; $rgH.HorizontalAlignment = -4108; $rgH.VerticalAlignment = -4108; $rgH.WrapText = $true; Box $rgH
  $nRow = $cmpRows.Count; $r1 = 5; $rEnd = $r1 + $nRow - 1
  if ($nRow) {
    $arr = New-Object 'object[,]' $nRow, 19
    for ($i = 0; $i -lt $nRow; $i++) {
      $q = $cmpRows[$i]; $hr0 = $q.H; $ar0 = $q.A
      if ($hr0) { ArrSet $arr $i 0 $hr0.No; ArrSet $arr $i 1 $hr0.Raw; if ($hr0.Date) { ArrSet $arr $i 2 $hr0.Date.ToOADate() }; ArrSet $arr $i 3 $hr0.Cur; ArrSet $arr $i 4 $hr0.Rate; ArrSet $arr $i 5 $hr0.Fx; ArrSet $arr $i 6 $hr0.Won }
      else { ArrSet $arr $i 1 (ShowNo $q.Key) }
      if ($ar0) { if ($ar0.Date) { ArrSet $arr $i 7 $ar0.Date.ToOADate() }; ArrSet $arr $i 8 $ar0.Cur; ArrSet $arr $i 9 $ar0.Rate; ArrSet $arr $i 10 $ar0.Fx; ArrSet $arr $i 11 $ar0.Won; ArrSet $arr $i 12 $ar0.Doc }
      ArrSet $arr $i 13 $q.WonDiff; ArrSet $arr $i 14 $q.Res; ArrSet $arr $i 15 $q.Memo; ArrSet $arr $i 16 $q.Cust; ArrSet $arr $i 17 $q.Inv
      if ($q.Uni) { ArrSet $arr $i 18 $q.Uni.ToOADate() }
    }
    $rgArr = $wsC.Range($wsC.Cells.Item($r1, 1), $wsC.Cells.Item($rEnd, 19))
    try { $rgArr.Value2 = $arr } catch {
      Say "  (표를 한 번에 넣지 못해 한 줄씩 넣음: $($_.Exception.Message))" 'DarkGray'
      for ($i = 0; $i -lt $nRow; $i++) {
        $one = @(); for ($j = 0; $j -lt 19; $j++) { $one += , $arr.GetValue($i, $j) }
        try { PutRow $wsC ($r1 + $i) 1 $one } catch {
          for ($j = 0; $j -lt 19; $j++) {
            $vv = $arr.GetValue($i, $j)
            try { SetV $wsC.Cells.Item($r1 + $i, $j + 1) $vv } catch { throw "비교 시트 $($r1 + $i)행 $($j + 1)번째 칸 값을 넣지 못함(값 종류 $(if ($null -eq $vv) { '없음' } else { $vv.GetType().Name }), 앞부분 '$("$vv".Substring(0, [Math]::Min(40, "$vv".Length)))'): $($_.Exception.Message)" }
          }
        }
      }
    }
    foreach ($cn in 3, 8, 19) { (Rg $wsC $r1 $cn $rEnd $cn).NumberFormat = 'yyyy-mm-dd' }
    foreach ($cn in 5, 10) { (Rg $wsC $r1 $cn $rEnd $cn).NumberFormat = '#,##0.00##' }
    foreach ($cn in 6, 11) { (Rg $wsC $r1 $cn $rEnd $cn).NumberFormat = '#,##0.00' }
    foreach ($cn in 7, 12) { (Rg $wsC $r1 $cn $rEnd $cn).NumberFormat = '#,##0' }
    (Rg $wsC $r1 14 $rEnd 14).NumberFormat = '#,##0'
    (Rg $wsC $r1 2 $rEnd 2).NumberFormat = '@'
    for ($i = 0; $i -lt $nRow; $i++) {
      $q = $cmpRows[$i]; $rw = $r1 + $i
      if ($q.Lvl -ne 'ok') {
        $col = $CLR[$q.Lvl]; (Rg $wsC $rw 15 $rw 16).Interior.Color = $col
        if (-not $q.H) { (Rg $wsC $rw 1 $rw 7).Interior.Color = $col }
        if (-not $q.A) { (Rg $wsC $rw 8 $rw 13).Interior.Color = $col }
        foreach ($dk in $q.Diff.Keys) { $cn = @{ Date = 8; Cur = 9; Rate = 10; Fx = 11; Won = 12 }[$dk]; $wsC.Cells.Item($rw, $cn).Interior.Color = $col }
        if ($q.Diff.ContainsKey('Won')) { $wsC.Cells.Item($rw, 14).Interior.Color = $col }
      }
    }
  }
  $tr = $rEnd + 1
  SetV $wsC.Cells.Item($tr, 2) "합계 ($($nRow)줄)"
  if ($nRow) { foreach ($cn in 7, 12, 14) { $cl = [char](64 + $cn); $wsC.Cells.Item($tr, $cn).Formula = "=SUM($cl$($r1):$cl$($rEnd))" } }
  foreach ($cn in 7, 12) { $wsC.Cells.Item($tr, $cn).NumberFormat = '#,##0' }; $wsC.Cells.Item($tr, 14).NumberFormat = '#,##0'
  $rgT = Rg $wsC $tr 1 $tr 19; $rgT.Font.Bold = $true; $rgT.Interior.Color = $CLR.head
  Box (Rg $wsC 4 1 $tr 19)
  $cmpWidths = @(7, 17, 11, 7, 10, 14, 15, 11, 7, 10, 14, 15, 21, 13, 22, 70, 18, 22, 11)
  for ($j = 0; $j -lt $cmpWidths.Count; $j++) { $wsC.Columns.Item($j + 1).ColumnWidth = $cmpWidths[$j] }
  (Rg $wsC $r1 16 $tr 16).WrapText = $true; (Rg $wsC $r1 1 $tr 19).VerticalAlignment = -4160
  $wsC.Rows.Item(4).RowHeight = 30
  if ($nRow) { [void](Rg $wsC $r1 1 $tr 19).Rows.AutoFit() }
  if ($nRow) { [void](Rg $wsC 4 1 $rEnd 19).AutoFilter() }

  # 기타영세 시트
  SetV $wsE.Cells.Item(1, 1) '기타영세(수출신고번호 없음) — 아마란스 ↔ 해외 자동전표 자료(⑦ 부가세 줄)'; $wsE.Cells.Item(1, 1).Font.Size = 14; $wsE.Cells.Item(1, 1).Font.Bold = $true
  SetV $wsE.Cells.Item(2, 1) '홈택스 수출실적엔 없는 영세율 매출(툴링비·관세·고품 회수 등). 아마란스는 건수·외화·원화 합계 한 줄만 보여 주므로 자동전표 자료의 줄들과 합계로 맞춰 봄'
  $EH = @('작성일자', '거래처', '인보이스', '구분', '통화', '외화', '환율', '원화', '신고번호', '전표')
  PutRow $wsE 4 1 $EH
  $rgEH = Rg $wsE 4 1 4 10; $rgEH.Font.Bold = $true; $rgEH.Interior.Color = $CLR.head; $rgEH.HorizontalAlignment = -4108
  $er = 5
  foreach ($v0 in $etcList) {
    $kindE = if ($v0.Inv -match '툴링') { '툴링비' } elseif ($v0.Inv -match '관세') { '관세' } elseif ($v0.Won -lt 0) { '고품 회수(마이너스)' } elseif ($v0.Key) { '신고번호가 아마란스 수출재화에 없음' } else { '그 밖(신고번호 없음)' }
    $docE = if ($v0.DocNo -ge 9000) { '손 전표(자동전표 업로드에서 뺌 — 다른 사람이 침)' } else { '자동전표로 올림' }
    $dv = if ($v0.Date) { $v0.Date.ToOADate() } else { $null }
    $vals = @($dv, $v0.Cust, $v0.Inv, $kindE, $v0.Cur, $v0.Fx, $v0.Rate, $v0.Won, $(if ($v0.Key) { ShowNo $v0.Key } else { '' }), $docE)
    PutRow $wsE $er 1 $vals
    if ($v0.DocNo -ge 9000) { (Rg $wsE $er 1 $er 10).Interior.Color = $CLR.warn }
    $er++
  }
  $eLast = $er - 1
  $eFxSum = SumOf $etcList 'Fx'; $eWonSum = SumOf $etcList 'Won'
  SetV $wsE.Cells.Item($er, 2) "자동전표 자료 합계 ($($etcList.Count)건)"; SetV $wsE.Cells.Item($er, 6) $eFxSum; SetV $wsE.Cells.Item($er, 8) $eWonSum
  $er2 = $er + 1
  SetV $wsE.Cells.Item($er2, 2) "아마란스 기타영세 $(if ($amaEtc) { "($($amaEtc.Cnt)건)" } else { '(줄 없음)' })"; if ($amaEtc) { SetV $wsE.Cells.Item($er2, 6) $amaEtc.Fx; SetV $wsE.Cells.Item($er2, 8) $amaEtc.Won }
  $er3 = $er + 2
  SetV $wsE.Cells.Item($er3, 2) '차이 (아마란스 − 자료)'
  if ($amaEtc) { SetV $wsE.Cells.Item($er3, 6) ([Math]::Round($amaEtc.Fx - $eFxSum, 2)); SetV $wsE.Cells.Item($er3, 8) ([Math]::Round($amaEtc.Won - $eWonSum, 2)) }
  (Rg $wsE $er 1 $er3 10).Font.Bold = $true; (Rg $wsE $er 1 $er3 10).Interior.Color = $CLR.head
  if ($etcLvl -ne 'ok') { (Rg $wsE $er3 1 $er3 10).Interior.Color = $CLR[$etcLvl] }
  Box (Rg $wsE 4 1 $er3 10)
  (Rg $wsE 5 1 $er3 1).NumberFormat = 'yyyy-mm-dd'; (Rg $wsE 5 6 $er3 6).NumberFormat = '#,##0.00'; (Rg $wsE 5 7 $er3 7).NumberFormat = '#,##0.00##'; (Rg $wsE 5 8 $er3 8).NumberFormat = '#,##0'
  if ($etcMsg) { $rgM = Rg $wsE ($er3 + 2) 1 ($er3 + 2) 10; $rgM.Merge(); SetV $rgM.Cells.Item(1, 1) $etcMsg; $rgM.WrapText = $true; $wsE.Rows.Item($er3 + 2).RowHeight = 45; $rgM.VerticalAlignment = -4160; if ($etcLvl -ne 'ok') { $rgM.Interior.Color = $CLR[$etcLvl] } }
  $etcWidths = @(11, 22, 24, 22, 6, 14, 10, 15, 18, 40); for ($j = 0; $j -lt $etcWidths.Count; $j++) { $wsE.Columns.Item($j + 1).ColumnWidth = $etcWidths[$j] }

  # 요약 시트
  SetV $wsS.Cells.Item(1, 1) "$($Yr)년 $($Mo)월 수출실적명세서 비교 (홈택스 ↔ 아마란스)"; $wsS.Cells.Item(1, 1).Font.Size = 16; $wsS.Cells.Item(1, 1).Font.Bold = $true
  SetV $wsS.Cells.Item(2, 1) "홈택스: $($hF.Name)  /  아마란스: $($aF.Name)  /  만든 때 $made"
  $sumHdr = @('구분', '건수', '원화', '외화 USD', '외화 JPY', '외화 KRW', '설명')
  PutRow $wsS 4 1 $sumHdr
  $rgSH = Rg $wsS 4 1 4 7; $rgSH.Font.Bold = $true; $rgSH.Interior.Color = $CLR.head; $rgSH.HorizontalAlignment = -4108
  $dCnt = $amaList.Count - $homeList.Count; $dWon = $aWon - $hWon
  $lines = New-Object Collections.Generic.List[object]
  $lines.Add(@('홈택스 수출실적 (수출신고번호별)', $homeList.Count, $hWon, (SumCur $homeList 'USD'), (SumCur $homeList 'JPY'), (SumCur $homeList 'KRW'), '관세청 자료, 유니패스 선적일·그날 매매기준율', $CLR.home))
  $lines.Add(@('아마란스 수출재화 (수출신고번호 있음)', $amaList.Count, $aWon, (SumCur $amaList 'USD'), (SumCur $amaList 'JPY'), (SumCur $amaList 'KRW'), '전표 부가세 줄(작성일 = BL 날짜)', $CLR.ama))
  $lines.Add(@('차이 (아마란스 − 홈택스)', $dCnt, $dWon, ((SumCur $amaList 'USD') - (SumCur $homeList 'USD')), ((SumCur $amaList 'JPY') - (SumCur $homeList 'JPY')), ((SumCur $amaList 'KRW') - (SumCur $homeList 'KRW')), $(if ([Math]::Abs($dWon) -lt 0.5 -and $dCnt -eq 0) { '건수·원화 합계 같음' } else { "원화 합계 $(Won $dWon)원 차이 — 아래 '같지 않은 건' 참고" }), $(if ([Math]::Abs($dWon) -lt 0.5 -and $dCnt -eq 0) { $CLR.info } else { $CLR.warn })))
  if ($amaEtc) { $lines.Add(@('아마란스 기타영세 (수출신고번호 없음)', $amaEtc.Cnt, $amaEtc.Won, $null, $null, $null, "툴링비·관세·고품 회수 등, 외화 합계(통화 섞임) $(FxTxt $amaEtc.Fx) — '기타영세' 시트", $null)) }
  foreach ($o in $amaOther) { $lines.Add(@("아마란스 $($o.Kind)", $o.Cnt, $o.Won, $null, $null, $null, "외화 합계(통화 섞임) $(FxTxt $o.Fx)", $CLR.warn)) }
  if ($amaTot) { $lines.Add(@('아마란스 합계', $amaTot.Cnt, $amaTot.Won, $null, $null, $null, "외화 합계(통화 섞임) $(FxTxt $amaTot.Fx)", $null)) }
  if ($vatList.Count) { $lines.Add(@('해외 자동전표 자료(⑦) 부가세 줄 합계', $vatList.Count, $vatWon, $null, $null, $null, $totMsg, $(if ($totMsg -match '같음') { $CLR.info } else { $CLR.warn }))) }
  $sr0 = 5
  for ($i = 0; $i -lt $lines.Count; $i++) {
    $ln = $lines[$i]; $rw = $sr0 + $i
    PutRow $wsS $rw 1 @($ln[0], $ln[1], $ln[2], $ln[3], $ln[4], $ln[5], $ln[6])
    if ($null -ne $ln[7]) { $wsS.Cells.Item($rw, 1).Interior.Color = $ln[7]; $wsS.Cells.Item($rw, 7).Interior.Color = $ln[7] }
  }
  $sEnd = $sr0 + $lines.Count - 1
  (Rg $wsS $sr0 2 $sEnd 2).NumberFormat = '#,##0'; (Rg $wsS $sr0 3 $sEnd 3).NumberFormat = '#,##0'; (Rg $wsS $sr0 4 $sEnd 6).NumberFormat = '#,##0.00'
  Box (Rg $wsS 4 1 $sEnd 7); (Rg $wsS $sr0 7 $sEnd 7).WrapText = $true

  # 결과 건수
  $rr2 = $sEnd + 2
  PutRow $wsS $rr2 1 @('결과', '건수', '원화 차이', '뜻')
  $rgR = Rg $wsS $rr2 1 $rr2 7; $rgR.Font.Bold = $true; $rgR.Interior.Color = $CLR.head; (Rg $wsS $rr2 4 $rr2 7).Merge()
  $RESDESC = @{ '같음' = '날짜·통화·환율·외화·원화 모두 같음'; '선적일만 다름(금액 같음)' = '날짜만 다르고 환율·금액이 같음 — 고칠 것 없음'; '선적일·환율 다름' = '아마란스는 BL 날짜 환율, 홈택스는 유니패스 선적일 환율 — 같은 달 안 1~4일은 BL 날짜 그대로 치는 작업 규칙대로 친 건, 원화 차이만 확인'; '원화만 다름' = '날짜·환율·외화가 같은데 원화가 다름 — 원 단위 처리 확인'; '환율 다름' = '같은 날인데 환율이 다름 — 고칠 것'; '외화 다름' = '외화 금액이 다름 — 고칠 것'; '통화 다름' = '통화가 다름 — 고칠 것'; '선적 달 다름' = '선적 달이 다름 — 어느 달 매출인지(이월) 확인'; '아마란스 환율 틀림' = '아마란스 환율이 서울외국환중개 매매기준율과 다름 — 고칠 것'; '전표가 자동전표 자료와 다름' = '올린 뒤 전표가 바뀌었는지 확인'; '자동전표 자료에 없음' = '손으로 친 전표인지 확인'; '아마란스 오류내역' = '아마란스 오류내역 칸에 글이 있음'; '홈택스에만 있음' = '아마란스 수출실적명세서에 없음 — 전표 확인'; '아마란스에만 있음' = '홈택스 이번 달 목록에 없음 — 확인' }
  $groups = @($cmpRows | Group-Object Res | Sort-Object @{ Expression = { $LVORDER[$_.Group[0].Lvl] } }, @{ Expression = { -$_.Count } })
  $rw = $rr2 + 1
  foreach ($g in $groups) {
    PutRow $wsS $rw 1 @($g.Name, $g.Count, (SumOf $g.Group 'WonDiff'))
    $rgD = Rg $wsS $rw 4 $rw 7; $rgD.Merge(); SetV $rgD.Cells.Item(1, 1) $(if ($RESDESC.ContainsKey($g.Name)) { $RESDESC[$g.Name] } else { '' }); $rgD.WrapText = $true
    $lv = $g.Group[0].Lvl; if ($lv -ne 'ok') { $wsS.Cells.Item($rw, 1).Interior.Color = $CLR[$lv] }
    $rw++
  }
  (Rg $wsS ($rr2 + 1) 2 ($rw - 1) 2).NumberFormat = '#,##0'; (Rg $wsS ($rr2 + 1) 3 ($rw - 1) 3).NumberFormat = '#,##0'
  Box (Rg $wsS $rr2 1 ($rw - 1) 7)

  # 같지 않은 건
  $bad = @($cmpRows | Where-Object { $_.Lvl -ne 'ok' })
  $rw += 1
  SetV $wsS.Cells.Item($rw, 1) "같지 않은 건 ($($bad.Count)건) — '비교' 시트에서 같은 색 줄"; $wsS.Cells.Item($rw, 1).Font.Bold = $true; $wsS.Cells.Item($rw, 1).Font.Size = 11; $rw++
  if ($bad.Count) {
    $bh = $rw
    foreach ($pr4 in @(@(1, '수출신고번호 · 거래처 · 인보이스'), @(2, '결과'), @(3, '원화 차이'), @(4, '확인할 것'))) { SetV $wsS.Cells.Item($rw, $pr4[0]) $pr4[1] }
    (Rg $wsS $rw 4 $rw 7).Merge(); $rgB = Rg $wsS $rw 1 $rw 7; $rgB.Font.Bold = $true; $rgB.Interior.Color = $CLR.head; $rw++
    foreach ($q in ($bad | Sort-Object @{ Expression = { -$LVORDER[$_.Lvl] } }, @{ Expression = { $_.Key } })) {
      SetV $wsS.Cells.Item($rw, 1) ("$(ShowNo $q.Key)`n$($q.Cust) $($q.Inv)".Trim()); $wsS.Cells.Item($rw, 1).WrapText = $true
      SetV $wsS.Cells.Item($rw, 2) $q.Res; $wsS.Cells.Item($rw, 2).Interior.Color = $CLR[$q.Lvl]; $wsS.Cells.Item($rw, 2).WrapText = $true
      SetV $wsS.Cells.Item($rw, 3) $q.WonDiff; $wsS.Cells.Item($rw, 3).NumberFormat = '#,##0'
      $rgQ = Rg $wsS $rw 4 $rw 7; $rgQ.Merge(); SetV $rgQ.Cells.Item(1, 1) $q.Memo; $rgQ.WrapText = $true
      $lenQ = [Math]::Max(2, [Math]::Ceiling($q.Memo.Length / 70)); $wsS.Rows.Item($rw).RowHeight = [Math]::Min(120, 14 * $lenQ + 4)
      $rw++
    }
    Box (Rg $wsS $bh 1 ($rw - 1) 7); (Rg $wsS $bh 1 ($rw - 1) 7).VerticalAlignment = -4160
  }
  # 기타영세·알림
  $rw += 1
  SetV $wsS.Cells.Item($rw, 1) '기타영세(신고번호 없음) 대조'; $wsS.Cells.Item($rw, 1).Font.Bold = $true; $wsS.Cells.Item($rw, 1).Font.Size = 11; $rw++
  $rgE2 = Rg $wsS $rw 1 $rw 7; $rgE2.Merge(); SetV $rgE2.Cells.Item(1, 1) $(if ($etcMsg) { $etcMsg } else { '기타영세 줄 없음' }); $rgE2.WrapText = $true; $wsS.Rows.Item($rw).RowHeight = 45; $rgE2.VerticalAlignment = -4160
  if ($etcLvl -ne 'ok') { $rgE2.Interior.Color = $CLR[$etcLvl] }; $rw += 2
  $others = @($NOTES | Where-Object { $_ -notmatch '^\[(에러|알림|참고)\] \d{5}-\d{2}-' -and -not ($etcMsg -and $_.EndsWith($etcMsg)) -and -not ($totMsg -and $_.EndsWith($totMsg)) })   # 줄마다 알림·기타영세·합계 알림은 위에 이미 있음
  if ($others.Count) {
    SetV $wsS.Cells.Item($rw, 1) '실행하며 남긴 메모'; $wsS.Cells.Item($rw, 1).Font.Bold = $true; $rw++
    foreach ($t in $others) { $rgN = Rg $wsS $rw 1 $rw 7; $rgN.Merge(); SetV $rgN.Cells.Item(1, 1) $t; $rgN.WrapText = $true; $wsS.Rows.Item($rw).RowHeight = [Math]::Min(60, 14 * [Math]::Max(1, [Math]::Ceiling($t.Length / 110)) + 4); $rw++ }
  }
  $sumWidths = @(34, 22, 15, 14, 16, 14, 60); for ($j = 0; $j -lt $sumWidths.Count; $j++) { $wsS.Columns.Item($j + 1).ColumnWidth = $sumWidths[$j] }

  # 원본 두 장 복사 (엑셀이 연 모양 그대로)
  foreach ($pr5 in @(@($hF, '홈택스 원본'), @($aF, '아마란스 원본'))) {
    try {
      $swb = $xl.Workbooks.Open($pr5[0].FullName, 0, $true)
      $swb.Worksheets.Item(1).Copy([Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count))
      $swb.Close($false)
      $wb.Worksheets.Item($wb.Worksheets.Count).Name = $pr5[1]
    } catch { Note '참고' "'$($pr5[1])' 시트를 복사하지 못함 ($($_.Exception.Message))" }
  }
  try { $wsC.Activate(); $xl.ActiveWindow.SplitRow = 4; $xl.ActiveWindow.SplitColumn = 2; $xl.ActiveWindow.FreezePanes = $true; $xl.ActiveWindow.Zoom = 90 } catch { }
  $wsS.Activate(); $wsS.Cells.Item(1, 1).Select() | Out-Null

  # 임시 파일로 저장 → 성공하면 결과 파일과 바꿈
  $tmpOut = Join-Path $workDir ("비교_임시_" + (Get-Date -f 'yyyyMMddHHmmss') + '.xlsx')
  $wb.SaveAs($tmpOut, 51); $wb.Close($false)
  if (Test-Path -LiteralPath $outF) {
    if (Locked $outF) { throw "결과 파일 '$outName' 이 엑셀에서 열려 있습니다. 닫고 다시 실행해 주세요. (새로 만든 것은 '$tmpOut' 에 있음)" }
    $bakDir = Join-Path $src '백업'; New-Item -ItemType Directory -Force $bakDir | Out-Null
    Copy-Item -LiteralPath $outF (Join-Path $bakDir ("$($Yr)년 $($Mo)월 수출실적명세서 비교_이전_" + (Get-Date -f 'yyyyMMdd_HHmmss') + '.xlsx'))
  }
  Move-Item -LiteralPath $tmpOut $outF -Force
  Say "결과: $outF" 'Green'

  $cntTxt = ($groups | ForEach-Object { "$($_.Name) $($_.Count)" }) -join ' · '
  $nErr = @($NOTES | Where-Object { $_.StartsWith('[에러]') }).Count    # 줄마다 에러 + 기타영세 에러 등 전부 (버튼 파일이 '에러 0건'으로 끝 상태를 정함)
  $nWarn = @($NOTES | Where-Object { $_.StartsWith('[알림]') }).Count
  $sum = "홈택스 $($homeList.Count)건 ↔ 아마란스 수출재화 $($amaList.Count)건: $cntTxt`r`n원화 합계 홈택스 $(Won $hWon) · 아마란스 $(Won $aWon) (차이 $(Won $dWon))`r`n$etcMsg`r`n에러 $($nErr)건 · 알림(확인할 것) $($nWarn)건`r`n결과 파일: $outF"
  Say ''; Say $sum 'Cyan'
  Done 'OK' $sum
} catch {
  $exitCode = 1
  $msg = $_.Exception.Message
  Say "멈췄습니다: $msg (도구 $($_.InvocationInfo.ScriptLineNumber)행: $("$($_.InvocationInfo.Line)".Trim()))" 'Red'
  Done 'ERROR' $msg
} finally {
  if ($script:xlApp) { Close-MyExcel $script:xlApp; $script:xlApp = $null }
}
exit $exitCode
