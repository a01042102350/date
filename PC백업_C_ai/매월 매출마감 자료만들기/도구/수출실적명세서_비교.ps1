# 수출실적명세서 비교 — 매달 (2026-12-10~)
# 홈택스 '수출실적'(관세청 자료) ↔ 아마란스 '수출실적명세서'를 수출신고번호로 한 줄씩 맞춰 세우고, 수출신고번호·외화금액(중요)·선적일자·환율이 같은지 =IF(I2=B2,"ok") 식으로 봄
#   2026-12-10 사용자: "간단하게 수출신고번호랑 선적일자랑 환율만 체크" — 10월에 손으로 하던 =IF(I20=B20,"ok") 모양
# 사용: powershell -ExecutionPolicy Bypass -File 수출실적명세서_비교.ps1 -YM 202611 [-Folder 다른폴더]
#   -YM 을 빼면 수출실적명세서비교 폴더에서 엑셀이 들어 있는 가장 최근 달
# 자료 폴더 = C:\ai\매월 매출마감 자료만들기\수출실적명세서비교\YYYYMM (사용자가 두 파일을 넣음, 같은 종류가 여러 개면 가장 최근 파일)
#   · 홈택스: 첫 줄에 수출신고번호·선적일자·원화환산금액 칸이 있는 엑셀 (예: 6098107963_20261210_2026_11월.xlsx)
#   · 아마란스: '(13)수출신고번호'·'전표정보' 칸이 있는 수출실적명세서 조회 엑셀 (예: grid_excel_2026-12-10_16-32.xlsx)
# 결과 = 자료 폴더\'YYYY년 M월 수출실적명세서 비교.xlsx' 시트 '비교' 한 장
#   A~G 홈택스 그대로 | H~O 같은 신고번호의 아마란스 수출재화(신고번호의 '-'는 빼서 홈택스와 같은 모양)
#   중요(2026-12-11 사용자: "수출신고번호랑 외화금액이 제일 중요해"): P 신고번호 =IF(I2=B2,"ok") · Q 외화금액 =IF(M2=F2,"ok") → 다르면 FALSE(빨간 칸) = [에러]
#   참고: R 선적일자 =IF(J2=C2,"ok") · S 환율 =IF(L2=E2,"ok") → 다르면 FALSE(노란 칸)
#     같은 달 안 1~4일 차이 = BL 날짜로 전표를 친 것(작업 규칙) → [참고], 날짜는 같은데 환율만 다름·5일 넘게 차이·다른 달 → [알림]
#     (외화금액 칸은 2026-12-10 사용자 요청으로 추가, 12-11 중요 칸을 앞으로)
#   원화 수출(KRW)은 홈택스 환율이 0, 아마란스가 1이라 S 칸은 'ok(원화)'
#   버튼 파일용 결과 첫 줄 = OK|KEY=중요 칸 다른 줄|REF=참고 칸만 다른 줄|CHK=그중 BL 날짜 규칙으로 설명 안 되는 줄|
#   한쪽에만 있는 번호는 맨 아래, 같은 번호가 여러 줄이면 날짜 순서로 짝. 아마란스 기타영세(신고번호 없음)·합계 줄은 넣지 않음
#   원래 두 파일은 손대지 않음. 결과 파일이 있으면 자료 폴더\백업\ 에 복사해 두고 새로 만듦(작업 폴더 임시 파일에서 만든 뒤 바꿈)
# 기록: 자료 폴더\작업\비교_실행기록.txt, 비교_결과.txt → 버튼 파일 '수출실적명세서비교\수출실적명세서_비교_실행.xlsm'(매월마감_실행.xlsm 과 따로)이 읽어 보여 줌
# 처음 만든 자세한 판(요약·기타영세·수출 파일·자동전표 대조)은 도구\백업\수출실적명세서_비교_자세한판_20261210.ps1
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
$Yr = [int]$YM.Substring(0, 4); $Mo = [int]$YM.Substring(4, 2)
if ($Mo -lt 1 -or $Mo -gt 12) { Write-Host "-YM 의 달($Mo)이 맞지 않습니다." -ForegroundColor Red; exit 1 }
$src = if ($Folder) { $Folder } else { Join-Path $CMPROOT $YM }
$workDir = Join-Path $src '작업'; New-Item -ItemType Directory -Force $workDir | Out-Null   # 자료 폴더가 없으면 이때 같이 생김(두 파일을 넣을 곳)
$logF = Join-Path $workDir '비교_실행기록.txt'; $doneF = Join-Path $workDir '비교_결과.txt'; $U8 = New-Object Text.UTF8Encoding($true)
[IO.File]::WriteAllText($logF, "$($Yr)년 $($Mo)월 수출실적명세서 비교 ($(Get-Date -f 'yyyy-MM-dd HH:mm:ss'))`r`n", $U8)
if (Test-Path -LiteralPath $doneF) { Remove-Item -LiteralPath $doneF }

# ── 작은 도우미 ─────────────────────────────────────────────
function Say([string]$t, [string]$fg = 'Gray') { Write-Host $t -ForegroundColor $fg; [IO.File]::AppendAllText($logF, "$t`r`n", $U8) }
function Done([string]$st, [string]$msg) { [IO.File]::WriteAllText($doneF, "$st`r`n$msg", $U8) }
function Note([string]$t) { Say "  [알림] $t" 'Yellow' }
function SayErr([string]$t) { Say "  [에러] $t" 'Red' }
function SayRef([string]$t) { Say "  [참고] $t" 'DarkGray' }
function NK($s) { ("$s" -replace '[\s\u3000]', '') }
function Num($v) {
  if ($null -eq $v) { return $null }
  if ($v -is [double] -or $v -is [int] -or $v -is [decimal]) { return [double]$v }
  $s = ("$v" -replace '[,\s]', ''); if ($s -eq '') { return $null }
  $d = 0.0; if ([double]::TryParse($s, [Globalization.NumberStyles]::Float, $INV, [ref]$d)) { return $d }; return $null
}
function N0($v) { if ($null -eq $v) { 0.0 } else { [double]$v } }
function Won($v) { '{0:N0}' -f [Math]::Round([double]$v) }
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
function DTxt($d) { if ($null -eq $d) { '(없음)' } else { $d.ToString('yyyy-MM-dd') } }
function RTxt($v) { if ($null -eq $v) { '(없음)' } else { ([double]$v).ToString('#,##0.0000', $INV) } }
function BGR([int]$rr, [int]$gg, [int]$bb) { $rr + 256 * $gg + 65536 * $bb }
# 엑셀에 값 넣기: 숫자는 [double], 나머지는 [string]으로 벗겨서 object[,] 배열로 넣음
#   (첫 Value2 를 글자 하나로 넣으면 그 뒤 배열 넣기가 'Object[,] → String' 오류로 멈춤 — 2026-12-10)
function ArrSet($arr, [int]$i, [int]$j, $v) {
  if ($null -eq $v) { return }
  $b = $v.psobject.BaseObject
  if ($b -is [double] -or $b -is [int] -or $b -is [long] -or $b -is [decimal] -or $b -is [single]) { $arr.SetValue([object][double]$b, $i, $j) } else { $arr.SetValue([object][string]$b, $i, $j) }
}
function SetV($cell, $v) { $a = New-Object 'object[,]' 1, 1; ArrSet $a 0 0 $v; $cell.Value2 = $a }

# ── 엑셀 읽기 (xlsx 는 엑셀 없이, xls 는 엑셀로) ──────────────────
function XT($node) { if ($null -eq $node) { return '' }; if ($node -is [string]) { return $node }; if ($node -is [Array]) { return ((@($node) | ForEach-Object { XT $_ }) -join '') }; return [string]$node.InnerText }
$script:xlApp = $null; $script:xlPre = @()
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
function Read-BookCom([string]$path) {
  $app = Get-Xl; $rows = New-Object Collections.Generic.List[object]
  $wb0 = $app.Workbooks.Open($path, 0, $true)
  try {
    $ur = $wb0.Worksheets.Item(1).UsedRange; $v2 = $ur.Value2; $r0 = $ur.Row; $c0 = $ur.Column
    if ($v2 -is [Array]) {
      for ($i = 1; $i -le $v2.GetLength(0); $i++) {
        $cells = @{}
        for ($j = 1; $j -le $v2.GetLength(1); $j++) { $x0 = $v2[$i, $j]; if ($null -ne $x0) { $cells[$c0 + $j - 1] = if ($x0 -is [double]) { $x0.ToString('R', $INV) } else { [string]$x0 } } }
        $rows.Add(@{ R = $r0 + $i - 1; C = $cells })
      }
    } elseif ($null -ne $v2) { $rows.Add(@{ R = $r0; C = @{ $c0 = [string]$v2 } }) }
  } finally { $wb0.Close($false) }
  return , $rows
}
function Read-Book([string]$path) {
  # 첫 시트만 → List[ @{ R = 행번호; C = @{ 열번호 = 글자 } } ]
  if ($path -match '\.xls$') { return (Read-BookCom $path) }
  $rows = New-Object Collections.Generic.List[object]
  $tmp = Join-Path $env:TEMP ('cmp_' + [guid]::NewGuid().ToString('N') + '.xlsx'); Copy-Item -LiteralPath $path $tmp
  $zip = [IO.Compression.ZipFile]::OpenRead($tmp)
  try {
    $getX = { param($nm) $e = $zip.GetEntry($nm); if (-not $e) { return $null }; $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); try { [xml]$sr.ReadToEnd() } finally { $sr.Close() } }
    $ss = New-Object Collections.Generic.List[string]
    $sx = & $getX 'xl/sharedStrings.xml'
    if ($sx) { foreach ($si in @($sx.sst.si)) { if ($null -ne $si.t) { $ss.Add((XT $si.t)) } else { $ss.Add(((@($si.r) | ForEach-Object { XT $_.t }) -join '')) } } }
    $wbx = & $getX 'xl/workbook.xml'; $rel = & $getX 'xl/_rels/workbook.xml.rels'
    $sh = @($wbx.workbook.sheets.sheet)[0]
    $rid = $sh.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $target = (@($rel.Relationships.Relationship) | Where-Object { $_.Id -eq $rid }).Target
    $target = if ($target -match '^/') { $target.TrimStart('/') } else { 'xl/' + $target }
    $sxml = & $getX $target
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
  } finally { $zip.Dispose(); Remove-Item -LiteralPath $tmp -Force }
  return , $rows
}
function RowText($row) { (@($row.C.Values) | ForEach-Object { NK $_ }) -join '|' }
function HeadText($rows, [int]$n) { $t = ''; for ($i = 0; $i -lt [Math]::Min($n, $rows.Count); $i++) { $t += '|' + (RowText $rows[$i]) }; $t }

$outName = "$($Yr)년 $($Mo)월 수출실적명세서 비교.xlsx"
$outF = Join-Path $src $outName
$exitCode = 0
try {
  Say "자료 폴더: $src"
  if (Locked $outF) { throw "결과 파일 '$outName' 이 엑셀에서 열려 있습니다. 닫고 다시 실행해 주세요." }

  # ① 두 파일 찾기 (첫 줄 머리글로 구분)
  $files = @(Get-ChildItem -LiteralPath $src -File | Where-Object { $_.Extension -match '^\.xlsx?$' -and $_.Name -notlike '~$*' -and $_.Name -ne $outName } | Sort-Object LastWriteTime -Descending)
  $homeCands = @(); $amaCands = @(); $bookRows = @{}
  foreach ($f in $files) {
    $rows = $null; try { $rows = Read-Book $f.FullName } catch { Say "  '$($f.Name)' 을 읽지 못해 건너뜀 ($($_.Exception.Message))"; continue }
    if (-not $rows -or $rows.Count -eq 0) { continue }
    $bookRows[$f.FullName] = $rows
    $ht = HeadText $rows 3
    if ($ht -match '수출신고번호' -and $ht -match '선적일자' -and $ht -match '원화환산금액') { $homeCands += $f }
    elseif ($ht -match '수출신고번호' -and $ht -match '전표정보') { $amaCands += $f }
  }
  if (-not $homeCands.Count) { throw "홈택스 수출실적 엑셀을 찾지 못했습니다(첫 줄에 수출신고번호·선적일자·원화환산금액 칸이 있는 파일). 홈택스에서 받은 파일을 '$src' 에 넣어 주세요." }
  if (-not $amaCands.Count) { throw "아마란스 수출실적명세서 엑셀을 찾지 못했습니다('(13)수출신고번호'·'전표정보' 칸이 있는 파일). 아마란스 수출실적명세서 조회 화면에서 엑셀로 받아 '$src' 에 넣어 주세요." }
  $hF = $homeCands[0]; $aF = $amaCands[0]
  if ($homeCands.Count -gt 1) { Note "홈택스 파일이 $($homeCands.Count)개라 가장 최근 것 '$($hF.Name)' 을 씀" }
  if ($amaCands.Count -gt 1) { Note "아마란스 파일이 $($amaCands.Count)개라 가장 최근 것 '$($aF.Name)' 을 씀" }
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

  # ③ 아마란스 읽기 (수출재화 = 신고번호 있는 줄만, 기타영세·합계 줄은 뺌)
  $aRows = $bookRows[$aF.FullName]
  $ai = -1; for ($i = 0; $i -lt $aRows.Count; $i++) { if ((RowText $aRows[$i]) -match '수출신고번호') { $ai = $i; break } }
  $acol = @{}
  $heads = New-Object Collections.Generic.List[object]; $heads.Add($aRows[$ai]); if ($ai + 1 -lt $aRows.Count) { $heads.Add($aRows[$ai + 1]) }
  foreach ($rr in $heads) {
    foreach ($k in $rr.C.Keys) {
      $t = NK $rr.C[$k]
      if ($t -eq 'No' -and -not $acol.ContainsKey('No')) { $acol['No'] = $k }
      foreach ($pr2 in @(@('구분', '구분'), @('번호', '수출신고번호'), @('일자', '일자'), @('통화', '통화'), @('환율', '환율'), @('외화', '외화'), @('원화', '원화'), @('전표', '전표'))) { if (-not $acol.ContainsKey($pr2[0]) -and $t -like "*$($pr2[1])*") { $acol[$pr2[0]] = $k } }
    }
  }
  foreach ($nm in @('번호', '일자', '통화', '환율', '외화', '원화')) { if (-not $acol.ContainsKey($nm)) { throw "아마란스 파일에서 '$nm' 칸을 찾지 못했습니다." } }
  $amaList = New-Object Collections.Generic.List[object]
  for ($i = $ai + 1; $i -lt $aRows.Count; $i++) {
    $cc = $aRows[$i].C; $raw = [string]$cc[$acol['번호']]; $key = NumKey $raw
    if (-not (IsDeclNo $key)) { continue }
    $amaList.Add([pscustomobject]@{ No = $(if ($acol.ContainsKey('No')) { Num $cc[$acol['No']] }); Key = $key; Raw = $raw.Trim(); Date = ToDate $cc[$acol['일자']]; Cur = ([string]$cc[$acol['통화']]).Trim().ToUpper(); Rate = Num $cc[$acol['환율']]; Fx = N0 (Num $cc[$acol['외화']]); Won = N0 (Num $cc[$acol['원화']]); Doc = $(if ($acol.ContainsKey('전표')) { ([string]$cc[$acol['전표']]).Trim() } else { '' }) })
  }
  $hWon = 0.0; foreach ($o in $homeList) { $hWon += $o.Won }
  $aWon = 0.0; foreach ($o in $amaList) { $aWon += $o.Won }
  Say "홈택스 $($homeList.Count)건 원화 $(Won $hWon) · 아마란스 수출재화 $($amaList.Count)건 원화 $(Won $aWon)"

  # 다른 달 파일이 아닌지
  foreach ($pr3 in @(@('홈택스', $homeList), @('아마란스', $amaList))) {
    $lst = $pr3[1]; $off = @($lst | Where-Object { $null -eq $_.Date -or $_.Date.Year -ne $Yr -or $_.Date.Month -ne $Mo })
    if ($lst.Count -and $off.Count -gt $lst.Count / 2) { throw "$($pr3[0]) 자료의 날짜가 대부분 $($Yr)년 $($Mo)월이 아닙니다 — 다른 달 파일인지 확인해 주세요." }
    if ($off.Count) { Note "$($pr3[0]) 자료에 $($Mo)월이 아닌(또는 날짜 없는) 줄 $($off.Count)건: $((@($off) | ForEach-Object { ShowNo $_.Key }) -join ', ')" }
  }

  # ④ 수출신고번호로 짝짓기 (홈택스 순서, 같은 번호가 여러 줄이면 날짜 순서로)
  $hBy = @{}; foreach ($o in $homeList) { if (-not $hBy.ContainsKey($o.Key)) { $hBy[$o.Key] = New-Object Collections.Generic.List[object] }; $hBy[$o.Key].Add($o) }
  $aBy = @{}; foreach ($o in $amaList) { if (-not $aBy.ContainsKey($o.Key)) { $aBy[$o.Key] = New-Object Collections.Generic.List[object] }; $aBy[$o.Key].Add($o) }
  $keys = New-Object Collections.Generic.List[string]
  foreach ($o in $homeList) { if (-not $keys.Contains($o.Key)) { $keys.Add($o.Key) } }
  foreach ($o in $amaList) { if (-not $keys.Contains($o.Key)) { $keys.Add($o.Key) } }
  $pairs = New-Object Collections.Generic.List[object]
  foreach ($key in $keys) {
    $hl = @(); if ($hBy.ContainsKey($key)) { $hl = @($hBy[$key] | Sort-Object Date) }
    $al = @(); if ($aBy.ContainsKey($key)) { $al = @($aBy[$key] | Sort-Object Date) }
    if ($hl.Count -gt 1 -or $al.Count -gt 1) { Note "수출신고번호 $(ShowNo $key) 가 여러 줄(홈택스 $($hl.Count) · 아마란스 $($al.Count)) — 날짜 순서대로 짝지음" }
    for ($k = 0; $k -lt [Math]::Max($hl.Count, $al.Count); $k++) {
      $hr = $null; $ar = $null
      if ($k -lt $hl.Count) { $hr = $hl[$k] }
      if ($k -lt $al.Count) { $ar = $al[$k] }
      $pairs.Add([pscustomobject]@{ Key = $key; H = $hr; A = $ar })
    }
  }
  $rowsOut = New-Object Collections.Generic.List[object]
  foreach ($p in $pairs) { if ($p.H -and $p.A) { $rowsOut.Add($p) } }
  foreach ($p in $pairs) { if (-not ($p.H -and $p.A)) { $rowsOut.Add($p) } }   # 한쪽에만 있는 번호는 맨 아래

  # ⑤ 엑셀 식과 같은 판단으로 세어 둠 (실행 기록·버튼 파일용)
  #   중요 = 수출신고번호·외화금액 → 다르면 [에러] / 참고 = 선적일자·환율 → BL 날짜 규칙(같은 달 안 1~4일)이면 [참고], 아니면 [알림]
  $nNo = 0; $nDate = 0; $nRate = 0; $nKrw = 0; $nFx = 0; $nKeyBad = 0; $nRef = 0; $nChk = 0
  foreach ($p in $rowsOut) {
    $h = $p.H; $a = $p.A
    if (-not ($h -and $a)) {
      $nKeyBad++
      if ($h) { SayErr "$(ShowNo $p.Key): 홈택스에만 있음 — 아마란스 수출재화에 이 신고번호가 없음(외화 $(([double]$h.Fx).ToString('#,##0.00', $INV)) $($h.Cur), 원화 $(Won $h.Won))" } else { SayErr "$(ShowNo $p.Key): 아마란스에만 있음 — 홈택스 $($Mo)월 목록에 없음(외화 $(([double]$a.Fx).ToString('#,##0.00', $INV)) $($a.Cur), 원화 $(Won $a.Won), 전표 $($a.Doc))" }
      continue
    }
    $nNo++
    $okD = ($null -ne $h.Date -and $null -ne $a.Date -and $h.Date -eq $a.Date)
    $krw = ($h.Cur -eq 'KRW' -and $a.Cur -eq 'KRW')
    $okR = (($null -ne $h.Rate -and $null -ne $a.Rate -and [double]$h.Rate -eq [double]$a.Rate) -or $krw)
    if ($okD) { $nDate++ }
    if ($okR) { $nRate++; if ($krw -and -not ($null -ne $h.Rate -and $null -ne $a.Rate -and [double]$h.Rate -eq [double]$a.Rate)) { $nKrw++ } }
    $okF = ([double]$h.Fx -eq [double]$a.Fx)   # 엑셀 식 =IF(M2=F2,"ok") 과 같게 딱 같을 때만
    if ($okF) { $nFx++ }
    if ($okD -and $okR -and $okF) { continue }
    $parts = @()
    if (-not $okF) { $parts += "외화금액 홈택스 $(([double]$h.Fx).ToString('#,##0.00', $INV)) · 아마란스 $(([double]$a.Fx).ToString('#,##0.00', $INV))" }
    if (-not $okD) { $parts += "선적일자 홈택스 $(DTxt $h.Date) · 아마란스 $(DTxt $a.Date)" }
    if (-not $okR) { $parts += "환율 홈택스 $(RTxt $h.Rate) · 아마란스 $(RTxt $a.Rate)" }
    if ([Math]::Abs($a.Won - $h.Won) -ge 0.5) { $parts += "원화 차이 $(Won ($a.Won - $h.Won))" }
    if (-not $okF) { $nKeyBad++; SayErr "$(ShowNo $p.Key): $($parts -join ' / ')"; continue }
    # 중요 칸(신고번호·외화금액)은 맞고 선적일자·환율만 다름
    $nRef++; $why = ''; $dd = 0
    if (-not $okD) {
      if ($null -eq $h.Date -or $null -eq $a.Date) { $why = '선적일자가 한쪽에 없음 — 확인' }
      else {
        $dd = [int][Math]::Abs(($a.Date - $h.Date).TotalDays)
        if ($a.Date.Year -ne $h.Date.Year -or $a.Date.Month -ne $h.Date.Month) { $why = "선적일자가 다른 달($($dd)일 차이) — 이월인지 확인" }
        elseif ($dd -gt 4) { $why = "선적일자 $($dd)일 차이 — BL 날짜 규칙(같은 달 안 1~4일)보다 큼, 확인" }
      }
    } else { $why = '날짜는 같은데 환율만 다름 — 아마란스 전표 환율 확인' }
    if ($why) { $nChk++; Note "$(ShowNo $p.Key): $why / $($parts -join ' / ')" }
    else { SayRef "$(ShowNo $p.Key): 같은 달 안 $($dd)일 차이 = BL 날짜로 친 것 / $($parts -join ' / ')" }
  }

  # ⑥ 결과 엑셀: A~G 홈택스 | H~O 아마란스 | P·Q 중요 확인 식 | R·S 참고 확인 식
  Say '결과 엑셀 만드는 중...'
  $xl = Get-Xl
  $wb = $xl.Workbooks.Add(); while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
  $ws = $wb.Worksheets.Item(1); $ws.Name = '비교'
  $ws.Cells.Font.Name = '맑은 고딕'; $ws.Cells.Font.Size = 10
  $heads = @('홈택스 일련번호', '수출신고번호', '선적일자', '통화코드', '환율', '외화금액', '원화환산금액', '아마란스 No', '(13)수출신고번호', '(14)선(기)적일자', '(15)통화코드', '(16)환율', '(17)외화', '(18)원화', '전표정보', '신고번호 (중요)', '외화금액 (중요)', '선적일자', '환율')
  $n = $rowsOut.Count; $last = $n + 1
  $arr = New-Object 'object[,]' ($n + 1), 19
  for ($j = 0; $j -lt 19; $j++) { ArrSet $arr 0 $j $heads[$j] }
  for ($i = 0; $i -lt $n; $i++) {
    $h = $rowsOut[$i].H; $a = $rowsOut[$i].A; $r = $i + 1
    if ($h) { ArrSet $arr $r 0 $h.No; ArrSet $arr $r 1 $h.Key; if ($h.Date) { ArrSet $arr $r 2 $h.Date.ToOADate() }; ArrSet $arr $r 3 $h.Cur; ArrSet $arr $r 4 $h.Rate; ArrSet $arr $r 5 $h.Fx; ArrSet $arr $r 6 $h.Won }
    if ($a) { ArrSet $arr $r 7 $a.No; ArrSet $arr $r 8 $a.Key; if ($a.Date) { ArrSet $arr $r 9 $a.Date.ToOADate() }; ArrSet $arr $r 10 $a.Cur; ArrSet $arr $r 11 $a.Rate; ArrSet $arr $r 12 $a.Fx; ArrSet $arr $r 13 $a.Won; ArrSet $arr $r 14 $a.Doc }
  }
  $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($last, 19)).Value2 = $arr
  if ($n -gt 0) {
    $ws.Range("P2:P$last").Formula = '=IF(I2=B2,"ok")'
    $ws.Range("Q2:Q$last").Formula = '=IF(M2=F2,"ok")'
    $ws.Range("R2:R$last").Formula = '=IF(J2=C2,"ok")'
    $ws.Range("S2:S$last").Formula = '=IF(L2=E2,"ok",IF(AND(D2="KRW",K2="KRW"),"ok(원화)"))'
  }
  # 합계 줄
  $t1 = $last + 1; $t2 = $last + 2
  SetV $ws.Cells.Item($t1, 1) '합계'
  $ws.Cells.Item($t1, 7).Formula = "=SUM(G2:G$last)"
  $ws.Cells.Item($t1, 14).Formula = "=SUM(N2:N$last)"
  SetV $ws.Cells.Item($t1, 15) 'ok 개수'
  $ws.Cells.Item($t1, 16).Formula = "=COUNTIF(P2:P$last,""ok"")"
  $ws.Cells.Item($t1, 17).Formula = "=COUNTIF(Q2:Q$last,""ok"")"
  $ws.Cells.Item($t1, 18).Formula = "=COUNTIF(R2:R$last,""ok"")"
  $ws.Cells.Item($t1, 19).Formula = "=COUNTIF(S2:S$last,""ok*"")"
  SetV $ws.Cells.Item($t2, 1) '차이 (아마란스 - 홈택스)'
  $ws.Cells.Item($t2, 14).Formula = "=N$t1-G$t1"
  $ws.Range("A$($t1):S$($t2)").Font.Bold = $true
  # 모양
  $rgH = $ws.Range('A1:S1'); $rgH.Font.Bold = $true; $rgH.HorizontalAlignment = -4108; $rgH.VerticalAlignment = -4108; $rgH.WrapText = $true
  $ws.Range('A1:G1').Interior.Color = (BGR 0xDD 0xEB 0xF7); $ws.Range('H1:O1').Interior.Color = (BGR 0xE2 0xEF 0xDA); $ws.Range('P1:Q1').Interior.Color = (BGR 0xF8 0xCB 0xAD); $ws.Range('R1:S1').Interior.Color = (BGR 0xFF 0xF2 0xCC)   # 중요 = 주황, 참고 = 연한 노랑
  $ws.Rows.Item(1).RowHeight = 30
  $ws.Range("C2:C$last").NumberFormat = 'yyyy-mm-dd'; $ws.Range("J2:J$last").NumberFormat = 'yyyy-mm-dd'
  $ws.Range("E2:E$last").NumberFormat = '#,##0.0000'; $ws.Range("L2:L$last").NumberFormat = '#,##0.0000'
  $ws.Range("F2:F$last").NumberFormat = '#,##0.00'; $ws.Range("M2:M$last").NumberFormat = '#,##0.00'
  $ws.Range("G2:G$t2").NumberFormat = '#,##0'; $ws.Range("N2:N$t2").NumberFormat = '#,##0'
  $ws.Range("A2:A$last").HorizontalAlignment = -4108; $ws.Range("H2:H$last").HorizontalAlignment = -4108; $ws.Range("D2:D$last").HorizontalAlignment = -4108; $ws.Range("K2:K$last").HorizontalAlignment = -4108
  $ws.Range("P2:S$t1").HorizontalAlignment = -4108
  $rgAll = $ws.Range("A1:S$last"); $rgAll.Borders.LineStyle = 1; $rgAll.Borders.Weight = 2
  foreach ($cL in @('H', 'P', 'R')) { $bd = $ws.Range("$($cL)1:$($cL)$last").Borders.Item(7); $bd.LineStyle = 1; $bd.Weight = -4138 }   # 홈택스 | 아마란스 | 중요 확인 | 참고 확인 사이 굵은 선
  if ($n -gt 0) {
    $fc = $ws.Range("P2:Q$last").FormatConditions.Add(1, 3, '=FALSE'); $fc.Interior.Color = (BGR 0xFF 0xC7 0xCE); $fc.Font.Color = (BGR 0x9C 0x00 0x06)   # 중요 FALSE = 빨간 칸
    $fc = $ws.Range("R2:S$last").FormatConditions.Add(1, 3, '=FALSE'); $fc.Interior.Color = (BGR 0xFF 0xEB 0x9C); $fc.Font.Color = (BGR 0x9C 0x57 0x00)   # 참고 FALSE = 노란 칸
  }
  $widths = @(8, 17, 11, 7, 11, 14, 15, 8, 17, 11, 7, 11, 14, 15, 22, 10, 10, 9, 10)
  for ($j = 0; $j -lt $widths.Count; $j++) { $ws.Columns.Item($j + 1).ColumnWidth = $widths[$j] }
  try { $ws.Activate(); $xl.ActiveWindow.SplitRow = 1; $xl.ActiveWindow.SplitColumn = 0; $xl.ActiveWindow.FreezePanes = $true; $xl.ActiveWindow.Zoom = 90 } catch { }
  try { [void]$ws.Range("A1:S$last").AutoFilter() } catch { }
  $ws.Cells.Item(1, 1).Select() | Out-Null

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

  $keyLine = if ($nKeyBad) { "→ 다른 줄 $($nKeyBad)건 (빨간 칸) 꼭 확인" } else { '→ 모두 맞음' }
  $refLine = if (-not $nRef) { '→ 모두 맞음' } elseif ($nChk) { "→ 다른 줄 $($nRef)건 (노란 칸), 그중 BL 날짜 규칙으로 설명 안 되는 줄 $($nChk)건 확인" } else { "→ 다른 줄 $($nRef)건 (노란 칸) = 모두 같은 달 안 1~4일 차이(BL 날짜로 친 것)" }
  $sum = "홈택스 $($homeList.Count)건 · 아마란스 수출재화 $($amaList.Count)건`r`n[중요] 수출신고번호 ok $nNo · 외화금액 ok $nFx $keyLine`r`n[참고] 선적일자 ok $nDate · 환율 ok $nRate$(if ($nKrw) { " (원화 수출 $($nKrw)건 포함)" }) $refLine`r`n원화 합계 홈택스 $(Won $hWon) · 아마란스 $(Won $aWon) (차이 $(Won ($aWon - $hWon)))`r`n결과 파일: $outF"
  Say ''; Say $sum 'Cyan'
  Done "OK|KEY=$nKeyBad|REF=$nRef|CHK=$nChk|" $sum
} catch {
  $exitCode = 1
  $msg = $_.Exception.Message
  Say "멈췄습니다: $msg (도구 $($_.InvocationInfo.ScriptLineNumber)행: $("$($_.InvocationInfo.Line)".Trim()))" 'Red'
  Done 'ERROR' $msg
} finally {
  if ($script:xlApp) { Close-MyExcel $script:xlApp; $script:xlApp = $null }
}
exit $exitCode
