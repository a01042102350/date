# 검사자 제출용 정리본 만들기 (원본은 그대로, 복사본만 정리)
#  - mes 시트: 이월 행 빨간 칸 → 회색 / 달러 칸 빨간 → 연한 노랑(출하기준 금액변동, 참고) / 단수 차이·국해외(아틀라스) 빨간 → 해제
#    → 빨간 칸 = 진짜 에러만 (MES 금액이 비어 있는 행)
#  - 숨은 작업용 시트 '오류원본' 삭제, 오류목록의 다음 달 세금계산서 참고 줄 삭제
#  - HTML: GPT 문구·복사 버튼 삭제, 이름 변경
#  2026-11-12: -YM 으로 달을 받음 (예: -YM 202610 → 기초자료\202610\mes10월.xls, "2026년10월_매출마감_결과.html")
#  2026-12-21: 사유 글의 '사용자'(확인·결정한 사람) → '재무팀' (사용자 결정: 검사하는 사람은 '사용자'가 누군지 모름, 이름은 공개 저장소에 올라가서 부서로).
#              원본 결과(mesN월.xls·ekfmsrj.html)는 그대로. 받침에 맞춰 '사용자가' → '재무팀이'처럼 조사도 바꿈. -Who 로 다른 말을 줄 수 있음.
#              엑셀 자동화가 이미 열려 있던 엑셀 창에 붙으면 그 창을 건드리지 않고 멈춤(통합문서를 닫아 버리지 않게).
#  2026-12-21: -HtmlOnly = 엑셀은 그대로 두고 결과 페이지(html)만 지금 제출본 엑셀로 다시 만듦 (결과 페이지 도구를 고친 뒤 빨리 다시 만들 때)
param([int]$YM = 0, [string]$Dir = '', [string]$Mes = '', [string]$MonthLabel = '', [string]$Who = '재무팀', [switch]$HtmlOnly)
if (-not $YM -and $Dir -and (Split-Path $Dir -Leaf) -match '^\d{6}$') { $YM = [int](Split-Path $Dir -Leaf) }
if (-not $YM) { $YM = [int](@(Get-ChildItem 'C:\ai\국내 해외 노빅스개발' -Directory | ? { $_.Name -match '^\d{6}$' -and @(Get-ChildItem $_.FullName -File -Filter 'mes*월.xls' -ErrorAction SilentlyContinue).Count } | sort Name)[-1].Name) }
if (-not $Dir) { $Dir = "C:\ai\국내 해외 노빅스개발\$YM" }
if (-not $Mes) { $Mes = "mes$($YM % 100)월.xls" }
if (-not $MonthLabel) { $MonthLabel = "$([math]::Floor($YM / 100))년$($YM % 100)월" }
$GRAY = 15921906; $YEL = 10284031; $RED = 255
# '사용자' → $Who (조사는 받침에 맞춤: 가/이 · 는/은 · 를/을 · 와/과 · 로/으로, ㄹ 받침은 '로')
function Convert-WhoText([string]$txt) {
  $lastCode = [int][char]$Who[$Who.Length - 1]
  $jongIdx = if ($lastCode -ge 0xAC00 -and $lastCode -le 0xD7A3) { ($lastCode - 0xAC00) % 28 } else { 0 }
  $josa = if ($jongIdx) { @{ '가' = '이'; '는' = '은'; '를' = '을'; '와' = '과'; '로' = $(if ($jongIdx -eq 8) { '로' } else { '으로' }) } } else { @{ '가' = '가'; '는' = '는'; '를' = '를'; '와' = '와'; '로' = '로' } }
  foreach ($jk in '가', '는', '를', '와', '로') { $txt = $txt.Replace("사용자$jk", "$Who$($josa[$jk])") }
  $txt.Replace('사용자', $Who)
}
$out = Join-Path $Dir "제출본"; New-Item -ItemType Directory -Force $out | Out-Null
$xlsOut = Join-Path $out ($Mes -replace '\.xls$', '_제출본.xls'); if (-not $HtmlOnly) { Copy-Item (Join-Path $Dir $Mes) $xlsOut -Force } elseif (-not (Test-Path -LiteralPath $xlsOut)) { throw "제출본 엑셀이 없어 페이지만 다시 만들 수 없음: $xlsOut" }
# 엑셀을 닫을 때 오류로 꺼지면 윈도우가 '복원 모드'로 다시 켜서 파일을 읽기 전용으로 띄움 → 통합문서를 닫은 뒤 이 도구가 띄운 엑셀(PID)만 바로 끔 (2026-11-25)
if (-not ('XlPidNs.XlPid' -as [type])) { Add-Type -Namespace XlPidNs -Name XlPid -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p);' }
function Close-MyExcel($app) {
  if (-not $app) { return }
  [uint32]$xp = 0; try { [void][XlPidNs.XlPid]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$xp) } catch {}
  try { foreach ($w0 in @($app.Workbooks)) { if ($w0) { $w0.Close($false) } } } catch {}
  try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  if ($xp) { $pr = Get-Process -Id $xp -ErrorAction SilentlyContinue; if ($pr -and $pr.ProcessName -eq 'EXCEL' -and $pr.MainWindowHandle -eq 0) { Stop-Process -Id $xp -Force -ErrorAction SilentlyContinue } }
}
if (-not $HtmlOnly) {   # 엑셀 손보기 (-HtmlOnly면 건너뜀)
. "$PSScriptRoot\엑셀_준비대기.ps1"
$xl = New-Object -ComObject Excel.Application
if ($xl.Workbooks.Count -gt 0) { try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl) } catch {}; $xl = $null; throw "엑셀 자동화가 이미 열려 있던 엑셀 창에 붙었음 → 그 창은 건드리지 않고 멈춤. 열린 엑셀을 저장하고 닫은 뒤 다시 실행해 주세요." }   # 2026-12-21: 붙은 채로 끝나면 Close-MyExcel이 그 창의 통합문서를 닫아 버림
$xl.Visible = $false; $xl.DisplayAlerts = $false; Wait-ExcelReady $xl   # 엑셀이 준비될 때까지 기다림·거부된 호출 다시 시도 (2026-11-30)
try {
  $wb = $xl.Workbooks.Open($xlsOut); if ($wb.ReadOnly) { throw "제출본이 읽기 전용으로 열림" }
  $xl.ScreenUpdating = $false; $xl.Calculation = -4135
  $ws = $wb.Worksheets.Item(1); $nc = $ws.UsedRange.Columns.Count; $n = $ws.UsedRange.Rows.Count
  $C = @{}; for ($j = 1; $j -le $nc; $j++) { $h = "$($ws.Cells(1,$j).Value2)".Trim(); if ($h -and -not $C.ContainsKey($h)) { $C[$h] = $j } }
  $six = @('사형', '자동', '금형 주조', '가공1(2공장)', '가공2(5공장)', '가공3(3공장)') | % { $C[$_] } | ? { $_ }
  $cnt = @{ Gray = 0; Yel = 0; Clear = 0; Keep = 0 }
  for ($i = 2; $i -lt $n; $i++) {
    $carry = "$($ws.Cells($i,$C['BL날짜']).Text)" -eq '이월'
    $amtEmpty = -not "$($ws.Cells($i,$C['금액']).Value2)".Trim()
    $bg = $ws.Cells($i, $C['출고일']).Interior; $bgNone = $bg.ColorIndex -eq -4142; $bgC = [int]$bg.Color
    for ($j = 1; $j -le $nc; $j++) {
      $cell = $ws.Cells($i, $j); if ([int]$cell.Interior.Color -ne $RED) { continue }
      if ($carry) { $cell.Interior.Color = $GRAY; $cnt.Gray++ }
      elseif ($j -eq $C['달러']) { $cell.Interior.Color = $YEL; $cnt.Yel++ }
      elseif ($six -contains $j -and $amtEmpty) { $cnt.Keep++ }                       # 진짜 에러: MES 금액 없음
      elseif ($six -contains $j -or $j -eq $C['수출면장 번호']) { if ($bgNone) { $cell.Interior.ColorIndex = -4142 } else { $cell.Interior.Color = $bgC }; $cnt.Clear++ }   # 단수 차이·국해외(면장 없음 정상)
      else { $cnt.Keep++ }
    }
  }
  "mes 시트: 회색(이월) $($cnt.Gray) / 연한 노랑(달러) $($cnt.Yel) / 해제 $($cnt.Clear) / 빨간색 유지(에러) $($cnt.Keep)"
  foreach ($s in @($wb.Worksheets)) { if ($s.Name -in '오류원본', 'MES원본') { $s.Visible = -1; $nm0 = $s.Name; $s.Delete(); "숨은 시트 '$nm0' 삭제" } }
  $es = $wb.Worksheets.Item("오류목록"); $en = $es.UsedRange.Rows.Count; $del = 0; $delRaw = 0
  for ($i = $en; $i -ge 2; $i--) { if ("$($es.Cells($i,10).Text)" -match '이번 달 비교에서 제외') { $delRaw += [double]("0" + $es.Cells($i,6).Value2); $es.Range("A${i}:J${i}").Delete(-4162) | Out-Null; $del++ } }   # 오른쪽 요약표는 그대로 두고 A:J만 위로
  for ($i = 1; $i -le 12; $i++) { if ("$($es.Cells($i,12).Text)" -eq '참고') { $es.Cells($i,13).Value2 = [double]($es.Cells($i,13).Value2 - $del); $es.Cells($i,14).Value2 = [double]($es.Cells($i,14).Value2 - $delRaw) } }
  "오류목록: 다음 달 세금계산서 참고 $($del)줄 삭제"
  # 사유 글의 '사용자' → $Who (2026-12-21). 시트마다 값을 한 번에 읽어 '사용자'가 든 칸만 고침. 식이 든 칸·글자마다 서식이 다른 칸은 건드리지 않고 알림.
  $whoCnt = 0; $whoSkip = @()
  foreach ($wsW in @($wb.Worksheets)) {
    $urW = $wsW.UsedRange; $valsW = $urW.Value2; if ($null -eq $valsW) { continue }
    $hitsW = @()
    if ($valsW -is [Array]) { for ($rw = 1; $rw -le $valsW.GetUpperBound(0); $rw++) { for ($cw = 1; $cw -le $valsW.GetUpperBound(1); $cw++) { $vw = $valsW[$rw, $cw]; if ($vw -is [string] -and $vw.Contains('사용자')) { $hitsW += , @(($urW.Row + $rw - 1), ($urW.Column + $cw - 1), $vw) } } } }
    elseif ($valsW -is [string] -and $valsW.Contains('사용자')) { $hitsW += , @($urW.Row, $urW.Column, $valsW) }
    foreach ($hw in $hitsW) {
      $cellW = $wsW.Cells($hw[0], $hw[1]); $fw = $cellW.Font
      if ($cellW.HasFormula) { $whoSkip += "$($wsW.Name) 시트 $($hw[0])행 (식)"; continue }
      $mixedW = $false; foreach ($pw in @($fw.Color, $fw.Bold, $fw.Italic, $fw.Size, $fw.Name, $fw.Underline, $fw.Strikethrough)) { if ($null -eq $pw -or $pw -is [DBNull]) { $mixedW = $true } }
      if ($mixedW) { $whoSkip += "$($wsW.Name) 시트 $($hw[0])행 (글자마다 서식이 다름)"; continue }
      $cellW.Value2 = [string](Convert-WhoText $hw[2]); $whoCnt++
    }
  }
  "사유 글 '사용자' → '$Who': $($whoCnt)칸 바꿈" + $(if ($whoSkip.Count) { " / 못 바꾼 칸 $($whoSkip.Count): " + ($whoSkip -join ', ') } else { '' })
  # 숫자가 칸보다 길어 '#####'로 보이는 칸 → 숫자가 보일 때까지 그 칸만 1씩 넓힘 (2026-12-21 사용자: 합계 숫자 13자리가 폭 12.63 칸에 안 들어가 '#####'로 보임)
  #   숫자 길이가 칸 폭에 가까운 칸만 실제 보이는 글을 확인 (모든 칸을 다 보면 느림)
  $wideCols = 0; $wideCells = 0
  foreach ($wsH in @($wb.Worksheets)) {
    if ($wsH.Visible -ne -1) { continue }
    $urH = $wsH.UsedRange; $valsH = $urH.Value2; if (-not ($valsH -is [Array])) { continue }
    $r0H = $urH.Row; $c0H = $urH.Column; $cwH = @{}; $grown = @{}
    for ($rh = 1; $rh -le $valsH.GetUpperBound(0); $rh++) { for ($ch = 1; $ch -le $valsH.GetUpperBound(1); $ch++) {
      $vh = $valsH[$rh, $ch]; if (-not ($vh -is [double])) { continue }
      $colH = $c0H + $ch - 1; $colO = $wsH.Columns.Item($colH)
      if (-not $cwH.ContainsKey($colH)) { $cwH[$colH] = [double]([System.__ComObject].InvokeMember('ColumnWidth', [Reflection.BindingFlags]::GetProperty, $null, $colO, $null)) }
      if (('{0:N0}' -f [math]::Round($vh)).Length -lt $cwH[$colH] - 2.5) { continue }
      $cellH = $wsH.Cells.Item($r0H + $rh - 1, $colH); $tryH = 0
      while ("$($cellH.Text)" -match '^#+$' -and $tryH -lt 12) { $cwH[$colH] = $cwH[$colH] + 1; [void][System.__ComObject].InvokeMember('ColumnWidth', [Reflection.BindingFlags]::SetProperty, $null, $colO, @([double]$cwH[$colH])); $tryH++ }
      if ($tryH) { $wideCells++; $grown[$colH] = 1 }
    } }
    $wideCols += $grown.Count
  }
  "'#####' 칸 넓힘: $($wideCols)칸 ($($wideCells)곳)"
  $wb.Worksheets.Item(1).Activate() | Out-Null
  $xl.Calculation = -4105; $xl.ScreenUpdating = $true; $wb.Save(); $wb.Close($false)
} finally { Close-MyExcel $xl; $xl = $null }   # 엑셀 오류 종료·복원 창 방지 (2026-11-25)
}   # 엑셀 손보기 끝
# HTML
$htmlOut = Join-Path $out "$($MonthLabel)_매출마감_결과.html"
& "C:\ai\도구\월마감_HTML.ps1" -YM $YM -XlsPath $xlsOut -Out $htmlOut | Out-Null
$h = [IO.File]::ReadAllText($htmlOut)
$h = [regex]::Replace($h, '<div class="prompt">.*?</div>', '', 'Singleline')
$h = [regex]::Replace($h, '<div class="upload">.*?</div>', '', 'Singleline')   # 검사자용에는 자료 올리기 버튼 빼기
$h = [regex]::Replace($h, "document\.getElementById\('copy'\)[^\n]*\n?", '')
$h = [regex]::Replace($h, '\(2026-10-28 작업 [^)]*\)', '')
$h = $h.Replace('빨간 칸 = 회계 기준과 다르거나 자료 없음(사유는 오류목록).', '빨간 칸 = 고쳐야 할 에러(사유는 오류목록). 엑셀에서 회색 = 다음 달 이월, 연한 노랑 = 참고(출하기준 금액변동).')
$h = Convert-WhoText $h   # 엑셀에서 바꿨지만 다른 곳에서 들어온 '사용자'가 있어도 결과 페이지엔 안 남게 (2026-12-21)
[IO.File]::WriteAllText($htmlOut, $h, (New-Object Text.UTF8Encoding $false))
"HTML: $htmlOut (GPT 문구 남은 곳: $(([regex]::Matches($h, 'GPT')).Count))"
