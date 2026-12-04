# 빨간 칸 정리 (2026-12-04 사용자 결정: 방안 A + C)
#   A. MES 시트 빨간 칸을 3가지 색으로: 빨강 = 에러(고칠 것) / 주황 = 확인(사람이 한 번 볼 것) / 연한 회색 = 정상(회계와 다르지만 이유가 있음)
#   C. MES 시트 맨 끝에 '판정'(에러·확인·정상)과 '이유' 칸 + 엑셀 필터
#   기준: 숨은 시트 '오류목록'의 분류(에러/알림/참고/이월)와 '오류원본'의 사유. 회계 환율 ≠ 매매기준율은 회계 파일 기준이라 정상 (사용자 2026-12-04)
#   월마감_반영.ps1 끝에서 자동으로 부름. 따로: & "C:\ai\도구\빨간칸_정리.ps1" -YM 202610   (-DryRun = 저장 안 하고 숫자만)
param([int]$YM = 0, [string]$XlsPath = '', [switch]$DryRun, [string]$ReportCsv = '')
$ErrorActionPreference = 'Stop'
if (-not $YM -and $XlsPath) { $p0 = Split-Path (Split-Path $XlsPath -Parent) -Leaf; if ($p0 -match '^\d{6}$') { $YM = [int]$p0 } }
if (-not $YM) { throw '달을 -YM 202610 처럼 알려 주세요' }
$mm = $YM % 100
if (-not $XlsPath) { $XlsPath = "C:\ai\국내 해외 노빅스개발\$YM\mes$($mm)월.xls" }
$RED = 255; $ORG = 9226239; $GRY = 14277081   # 빨강 / 주황(FFC78C) / 연한 회색(D9D9D9)

# 오류목록 '항목' → MES 시트 칸
function Cols-Of([string]$it) {
  switch -regex ($it) {
    '^기초자료' { return @('기초자료환율', '기초자료달러') }
    '^환율' { return @('환율') }
    '^달러' { return @('달러') }
    '면장' { return @('수출면장 번호') }
    '^BL' { return @('BL날짜') }
    '^인보이스' { return @('인보이스 번호') }
    '출고Lot' { return @('출고Lot') }
    '전자세금계산서' { return @('전자세금계산서 금액') }
    '라인구분' { return @('사형', '자동', '금형 주조', '가공1(2공장)', '가공2(5공장)', '가공3(3공장)') }
    default { return @() }
  }
}
function Rows-Of([string]$s) {
  $o = @(); foreach ($m in [regex]::Matches($s, '(\d+)\s*[~∼-]\s*(\d+)|(\d+)')) { if ($m.Groups[1].Success) { $o += [int]$m.Groups[1].Value..[int]$m.Groups[2].Value } else { $o += [int]$m.Groups[3].Value } }; $o
}
# 사유 → 짧은 이유
function Label([string]$w) {
  if (-not $w) { return '사유 없음' }
  if ($w -match '사용자 확인|확인완료') { return '정한 것(확인완료)' }
  if ($w -match '6칸을 정할 수 없음') { return 'MES 라인구분 확인 필요' }
  if ($w -match '주조비\+가공비|차액 .*가공에 반영') { return '라인 나눔 차액(가공에 넣음)' }
  if ($w -match '회계 환율을 확인|회계 파일 환율 기준') { return '회계 환율 기준(매매기준율과 다름)' }
  if ($w -match '같은 달 안에서') { return 'BL날짜 차이(같은 달 안)' }
  if ($w -match '이월|BL 미발행|다음 달') { return '다음 달 매출(이월)' }
  if ($w -match '내부 고정환율|≠ 회계 외화금액|출하기준') { return 'MES 내부 환율 차이' }
  if ($w -match '전월|지난달|작년') { return '지난달 출고분' }
  if ($w -match '원화 고정|원화 거래|원화로|Bergen') { return '원화 거래' }
  if ($w -match 'MES 금액 없음|불량|매출 제외|[Rr]eplacement|무상') { return '매출 없음(불량대체·매출 제외)' }
  if ($w -match 'BL날짜 미확정|BL 미확정|BL날짜 없음') { return 'BL날짜 미확정(회계 BL 기준)' }
  if ($w -match '환율 자료 없음|환율 미기재|환율이 없|환율 없음') { return '환율 없음' }
  if ($w -match '단수|반올림|소수점') { return '단수 차이' }
  if ($w -match '인보이스 없음|번호 비어|면장번호가 비어|번호 없음') { return '기초자료에 번호 없음' }
  if ($w -match '전자세금계산서') { return '국내(전자세금계산서)' }
  $s = ($w -replace '\s+', ' ').Trim(); if ($s.Length -gt 40) { $s = $s.Substring(0, 40) + '…' }; $s
}
# 정상으로 볼 짧은 이유 (사용자 결정 2026-11-30·12-04)
$okLabels = @('정한 것(확인완료)', '라인 나눔 차액(가공에 넣음)', '회계 환율 기준(매매기준율과 다름)', 'BL날짜 차이(같은 달 안)', '다음 달 매출(이월)', 'MES 내부 환율 차이', '지난달 출고분', '원화 거래', '매출 없음(불량대체·매출 제외)', 'BL날짜 미확정(회계 BL 기준)', '환율 없음', '단수 차이', '국내(전자세금계산서)')

if (-not ('XlPidNs.XlPid' -as [type])) { Add-Type -Namespace XlPidNs -Name XlPid -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p);' }
function Close-MyExcel($app) {
  if (-not $app) { return }
  [uint32]$xp = 0; try { [void][XlPidNs.XlPid]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$xp) } catch {}
  try { foreach ($w0 in @($app.Workbooks)) { if ($w0) { $w0.Close($false) } } } catch {}
  try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  if ($xp) { $pr = Get-Process -Id $xp -ErrorAction SilentlyContinue; if ($pr -and $pr.ProcessName -eq 'EXCEL' -and $pr.MainWindowHandle -eq 0) { Stop-Process -Id $xp -Force -ErrorAction SilentlyContinue } }
}
$xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false; . "$PSScriptRoot\엑셀_준비대기.ps1"; Wait-ExcelReady $xl
$report = New-Object Collections.ArrayList
try {
  $wb = $xl.Workbooks.Open($XlsPath, 0, [bool]$DryRun)
  if (-not $DryRun -and $wb.ReadOnly) { throw "$XlsPath 이(가) 읽기 전용으로 열렸어요. 엑셀에서 닫고 다시 해 주세요." }
  $xl.ScreenUpdating = $false
  $ws = $wb.Worksheets.Item(1); $u = $ws.UsedRange; $nr = $u.Rows.Count; $nc0 = $u.Columns.Count
  $C = @{}; for ($j = 1; $j -le $nc0; $j++) { $h = "$($ws.Cells(1,$j).Value2)".Trim(); if ($h -and -not $C.ContainsKey($h)) { $C[$h] = $j } }
  $nc = if ($C['판정']) { $C['판정'] - 1 } else { $nc0 }   # 판정·이유 칸은 이 도구가 붙인 것 → 검사에서 뺌
  $last = $nr; if ("$($ws.Cells($nr,1).Value2)".Trim() -in 'TOTAL', '합계') { $last = $nr - 1 }
  $colName = @{}; foreach ($k in $C.Keys) { $colName[$C[$k]] = $k }

  # 1) 오류목록: (행|칸) → 분류·사유
  $cat = @{}; $why = @{}
  $es = @($wb.Worksheets | ? { $_.Name -eq '오류목록' })[0]
  if ($es) { $ev = $es.UsedRange.Value2; $en = $ev.GetLength(0)
    for ($i = 2; $i -le $en; $i++) {
      $c1 = "$($ev[$i,1])".Trim(); if ($c1 -notin '에러', '알림', '참고', '이월') { continue }
      foreach ($it in ("$($ev[$i,4])" -split '[,/]\s*')) { foreach ($cn in (Cols-Of $it.Trim())) { foreach ($r in (Rows-Of "$($ev[$i,5])")) {
        $k = "$r|$cn"; $rank = @{ '에러' = 3; '알림' = 2; '참고' = 1; '이월' = 1 }
        if (-not $cat[$k] -or $rank[$c1] -gt $rank[$cat[$k]]) { $cat[$k] = $c1 }
        $w0 = "$($ev[$i,10])".Trim(); if ($w0) { if ($why[$k]) { if ($why[$k] -notlike "*$w0*") { $why[$k] += " / $w0" } } else { $why[$k] = $w0 } }
      } } }
    } }
  # 2) 오류원본(숨은 시트): 오류목록에 없는 사유 보충
  $os = @($wb.Worksheets | ? { $_.Name -eq '오류원본' })[0]
  if ($os) { $ov = $os.UsedRange.Value2; $on = $ov.GetLength(0)
    for ($i = 2; $i -le $on; $i++) { $w0 = "$($ov[$i,8])".Trim(); if (-not $w0) { continue }
      foreach ($cn in (Cols-Of "$($ov[$i,1])".Trim())) { foreach ($r in (Rows-Of "$($ov[$i,2])")) { $k = "$r|$cn"; if (-not $why[$k]) { $why[$k] = $w0 } elseif ($why[$k] -notlike "*$w0*") { $why[$k] += " / $w0" } } } } }

  # 2-1) 달 폴더 확인완료.csv에 사용자가 정한 해외 출고Lot (항목 '해외 …', 거래처 칸 = 번호) → 그 줄은 정상
  $okLot = @{}; $okF = Join-Path (Split-Path $XlsPath -Parent) '확인완료.csv'
  if (Test-Path $okF) { foreach ($o in @(Import-Csv $okF -Encoding UTF8)) { if ("$($o.항목)" -match '^해외' -and "$($o.거래처)".Trim()) { $okLot["$($o.거래처)".Trim().ToUpper()] = "정한 것: $($o.항목)".Trim() } } }
  $lotKey = { param($x) ((("$x" -split '[,\s]')[0]) -replace "^['`"‘’]+", '').Trim().ToUpper() }

  # 3) 빨간 칸(+ 이 도구가 전에 칠한 주황·회색) 판정
  $out = New-Object 'object[,]' ($last - 1), 2
  $cnt = @{ 에러 = 0; 확인 = 0; 정상 = 0 }; $rowCnt = @{ 에러 = 0; 확인 = 0; 정상 = 0 }
  for ($r = 2; $r -le $last; $r++) {
    $lv = 0; $labs = New-Object Collections.ArrayList
    $rowOk = if ($okLot.Count -and $C['출고Lot']) { $okLot[(& $lotKey $ws.Cells($r, $C['출고Lot']).Value2)] } else { $null }
    for ($j = 1; $j -le $nc; $j++) {
      $cell = $ws.Cells($r, $j); $col0 = [int]$cell.Interior.Color
      if ($col0 -ne $RED -and $col0 -ne $ORG -and $col0 -ne $GRY) { continue }
      $cn = $colName[$j]; $k = "$r|$cn"; $w = $why[$k]; $lab = Label $w; $c1 = $cat[$k]
      if ($rowOk -and $c1 -ne '에러') { $lab = $rowOk; if ($okLabels -notcontains $lab) { $okLabels += $lab } }
      $verdict = if ($c1 -eq '에러') { '에러' }
                 elseif ($lab -in $okLabels) { '정상' }
                 elseif ($c1 -in '참고', '이월') { '정상' }
                 else { '확인' }
      $cnt[$verdict]++
      $lvl = @{ 정상 = 1; 확인 = 2; 에러 = 3 }[$verdict]; if ($lvl -gt $lv) { $lv = $lvl }
      $txt = if ($verdict -eq '에러') { "$cn`: " + $(if ($w) { ($w -replace '\s+', ' ').Trim() } else { '사유 없음' }) } else { $lab }
      if (-not $labs.Contains($txt)) { [void]$labs.Add($txt) }
      if (-not $DryRun) { $cell.Interior.Color = @{ 에러 = $RED; 확인 = $ORG; 정상 = $GRY }[$verdict] }
      [void]$report.Add([pscustomobject]@{ 월 = $mm; 행 = $r; 칸 = $cn; 판정 = $verdict; 이유 = $lab; 분류 = $c1; 구분 = "$($ws.Cells($r, $C['구분']).Value2)"; 고객사 = "$($ws.Cells($r, $C['고객사']).Value2)"; Lot = "$($ws.Cells($r, $C['출고Lot']).Value2)"; 사유 = $w })
    }
    $v0 = @('', '정상', '확인', '에러')[$lv]; if ($v0) { $rowCnt[$v0]++ }
    $out[($r - 2), 0] = $v0; $out[($r - 2), 1] = ($labs -join ' · ')
  }
  "$($mm)월: 칸 에러 $($cnt.에러) · 확인 $($cnt.확인) · 정상 $($cnt.정상) / 줄 에러 $($rowCnt.에러) · 확인 $($rowCnt.확인) · 정상 $($rowCnt.정상)"

  if (-not $DryRun) {
    $cJ = if ($C['판정']) { $C['판정'] } else { $nc0 + 1 }; $cY = $cJ + 1
    $ws.Cells(1, $cJ).Value2 = '판정'; $ws.Cells(1, $cY).Value2 = '이유'
    $ws.Range($ws.Cells(1, $cJ), $ws.Cells(1, $cY)).Interior.Color = [int]$ws.Cells(1, 1).Interior.Color
    $ws.Range($ws.Cells(1, $cJ), $ws.Cells(1, $cY)).Font.Bold = $true
    for ($r = 2; $r -le $last; $r++) {
      $v0 = [string]$out[($r - 2), 0]; $cl = $ws.Cells($r, $cJ)
      $cl.Value2 = $v0; $ws.Cells($r, $cY).Value2 = [string]$out[($r - 2), 1]   # 칸마다 씀 (월마감_반영 안에서 부를 때 2차원 배열 쓰기가 '형 변환' 오류로 실패, 2026-12-04)
      if ($v0 -eq '에러') { $cl.Interior.Color = $RED; $cl.Font.Color = 16777215 } elseif ($v0 -eq '확인') { $cl.Interior.Color = $ORG } elseif ($v0 -eq '정상') { $cl.Interior.Color = $GRY } else { $cl.Interior.ColorIndex = -4142 }
    }
    $ws.Columns($cJ).ColumnWidth = 7; $ws.Columns($cY).ColumnWidth = 42
    try { if ($ws.Cells(1, $cJ).Comment) { $ws.Cells(1, $cJ).Comment.Delete() }; [void]$ws.Cells(1, $cJ).AddComment("판정 = 에러(빨강, 고칠 것) / 확인(주황, 한 번 볼 것) / 정상(연한 회색, 회계와 다르지만 이유 있음) / 빈칸 = 다른 곳 없음. 필터로 골라 보세요.") } catch {}
    # 엑셀 필터 (이미 걸려 있으면 풀고 다시)
    if ($ws.AutoFilterMode) { $ws.AutoFilterMode = $false }
    $ws.Range($ws.Cells(1, 1), $ws.Cells($last, $cY)).AutoFilter() | Out-Null
    $xl.ScreenUpdating = $true; $wb.Save()
  }
  $wb.Close($false)
} finally { Close-MyExcel $xl; $xl = $null }
if ($ReportCsv) { $report | Export-Csv $ReportCsv -NoTypeInformation -Encoding UTF8 -Append }
