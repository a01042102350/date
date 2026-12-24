# 2026-10-28 작업 8·9·10
#  8) BL날짜/인보이스: 해외=9월라인, 국내=출고일(출하일), 신코·코마츠=PDF. 회계 기준으로 다르면 빨간색 + 사유 시트
#  9) 면장별합계 + 면장별합계2 → 면장별합계 하나로 (신코·코마츠는 PDF 기준), 회계 기준 비교
# 10) mes9월: E(환율) 뒤 '기초자료환율', 달러 뒤 '기초자료달러' 열 추가 (PDF / 9월라인 값)
# 2026-11-12: 달을 -YM 으로 받음 (예: -YM 202610). 없으면 기초자료 폴더 중 mesN월.xls가 있는 가장 최근 달.
#   새 달은 먼저 월마감_준비.ps1 (MES 원본 → 환율·달러·면장·6칸) 실행 후 이 스크립트
param([int]$YM = 0)
if (-not $YM) { $YM = [int](@(Get-ChildItem 'C:\ai\국내 해외 노빅스개발' -Directory | ? { $_.Name -match '^\d{6}$' -and @(Get-ChildItem $_.FullName -File -Filter 'mes*월.xls' -ErrorAction SilentlyContinue).Count } | sort Name)[-1].Name) }
$yy = [int][math]::Floor($YM / 100); $mm = [int]($YM % 100); $nx = $mm % 12 + 1; $mm2 = '{0:00}' -f $mm; $yy2 = '{0:00}' -f ($yy % 100)
$mLab = "$($mm)월"; $nLab = "$($nx)월"; $lineName = "$($mm)월라인"; $sheetName = "mes$($mm)월"
$nextOA = (New-Object DateTime $yy, $mm, 1).AddMonths(1).ToOADate()   # 다음 달 1일 (예전 46296 = 2026-10-01)
$base = "C:\ai\국내 해외 노빅스개발\$YM"   # 월별 폴더: C:\ai\국내 해외 노빅스개발\YYYYMM (받은 자료 + mes + 결과 HTML + 백업\)
$mesPath = "$base\mes$($mm)월.xls"
$backup = "$base\백업\mes$($mm)월_백업_$(Get-Date -Format 'yyyyMMdd').xls"   # 하루 한 번(그날 처음 실행 전) 백업
"== $YM 반영 ($mesPath)"
if (-not (Test-Path $mesPath)) { throw "MES 파일이 없음: $mesPath" }
try { $fs0 = [IO.File]::Open($mesPath, 'Open', 'ReadWrite', 'None'); $fs0.Close() } catch { throw "mes$($mm)월.xls가 엑셀에서 열려 있음 → 닫고 다시 실행해 주세요" }
$fs0 = [IO.File]::OpenRead($mesPath); $hb = New-Object byte[] 64; [void]$fs0.Read($hb, 0, 64); $fs0.Close()
if ([Text.Encoding]::ASCII.GetString($hb) -match '<html') { throw "mes$($mm)월.xls가 아직 MES 원본 그대로임 → 먼저 & `"C:\ai\도구\월마감_준비.ps1`" -YM $YM" }
if (-not (Test-Path "$base\백업")) { New-Item -ItemType Directory "$base\백업" | Out-Null }
function Num($x) { $d = 0.0; if ([double]::TryParse("$x", [ref]$d)) { $d } else { $null } }
function K($x) { "$x".Trim() }
function DS($n) { if ($n) { [DateTime]::FromOADate($n).ToString('yyyy-MM-dd') } else { '없음' } }
function NZ0($x) { ((("$x" -replace '[^A-Za-z0-9]', '').ToUpper()) -replace '(?<=[A-Z])0+(?=\d)', '') }
# 해 넘김 (2026-12-24): 해 없이 적힌 달(매출내역서 인보이스 앞 'NN-', 글자 날짜 '1/5'·'01월 05일')은 마감 달과 10달 이상 떨어지면 옆 해로 봄
#   12월 마감의 1·2월 = 다음 해, 1월 마감의 11·12월 = 지난해. 그 밖의 달은 예전과 같음(1~11월 자료엔 이런 것이 없어 결과 그대로)
function MonthShift([int]$m, [int]$baseYM) { $d = $m - ($baseYM % 100); if ($d -le -10) { $d + 12 } elseif ($d -ge 10) { $d - 12 } else { $d } }   # + = 다음 달 쪽, - = 지난달 쪽
function YearFor([int]$m, [int]$baseYM) { $y = [int][math]::Floor($baseYM / 100); $d = $m - ($baseYM % 100); if ($d -le -10) { $y + 1 } elseif ($d -ge 10) { $y - 1 } else { $y } }
# BL날짜 차이 (2026-11-25 사용자: 라인 파일과 회계 BL날짜가 같은 달 안에서만 다르면 에러 아님 → 참고. 달이 바뀌면 매출 달이 달라지므로 에러로 남김)
function Get-BlDiff($b1, $b2) {
  if (-not $b1 -or -not $b2 -or [math]::Floor($b1) -eq [math]::Floor($b2)) { return $null }
  $d1 = [DateTime]::FromOADate($b1); $d2 = [DateTime]::FromOADate($b2)
  if ($d1.Year -eq $d2.Year -and $d1.Month -eq $d2.Month) { 'same' } else { 'month' }
}
# 서울외국환중개 매매기준율 (월마감_준비.ps1과 같은 방식: CSV에 없으면 smbs.biz, 휴일 = 앞 영업일)
$fxCsv = 'C:\ai\매월 매출마감 자료만들기\도구\서울외국환중개_환율.csv'; $fx = @{}
if (Test-Path $fxCsv) { foreach ($r0 in @(Import-Csv $fxCsv -Encoding UTF8)) { $p0 = @($r0.PSObject.Properties); $fx["$($p0[0].Value)".Trim()] = @{ USD = (Num $r0.USD); JPY = (Num $r0.JPY) } } }
function Get-Fx($oa, $cur) {
  $d = [DateTime]::FromOADate($oa)
  for ($k = 0; $k -le 10; $k++) {
    $dk = $d.AddDays(-$k); $key = $dk.ToString('yyyy-MM-dd')
    if (-not $fx.ContainsKey($key) -and $dk -le (Get-Date)) {
      try { [Net.ServicePointManager]::SecurityProtocol = 'Tls12'
        $t = (Invoke-WebRequest "http://www.smbs.biz/Flash/TodayExRate_flash.jsp?tr_date=$key" -UseBasicParsing -TimeoutSec 20).Content
        $fx[$key] = @{ USD = $(if ($t -match 'USD=([\d,\.]+)') { [double]($matches[1] -replace ',', '') } else { $null }); JPY = $(if ($t -match 'JPY=([\d,\.]+)') { [double]($matches[1] -replace ',', '') / 100 } else { $null }) }
      } catch { $fx[$key] = @{ USD = $null; JPY = $null } }
    }
    if ($fx.ContainsKey($key) -and $fx[$key][$cur]) { return [pscustomobject]@{ Rate = [double]$fx[$key][$cur]; Date = $key } }
  }
  $null
}
# 환율이 그 BL날짜의 매매기준율과 같은지 → 라인 파일·회계 환율이 서로 다른 게 BL날짜 차이 때문인지 판단
function Test-RateOnDate($rate, $bl) {
  if (-not $rate -or -not $bl) { return $false }
  $cu = if ($rate -lt 50) { 'JPY' } else { 'USD' }; $tol = if ($cu -eq 'JPY') { 0.0005 } else { 0.05 }
  $g = Get-Fx $bl $cu; [bool]($g -and [math]::Abs($g.Rate - $rate) -lt $tol)
}
$RED = 255; $PINK = 13421823; $HEAD = 14277081

if (-not (Test-Path $backup)) { Copy-Item $mesPath $backup }

# PDF 매출내역서 판독값 (신코.pdf p1, js.pdf p1) — BL날짜는 각 B/L On board 일자와도 일치 확인 (2026년 9월만. 10월부터는 매출내역서 엑셀만 읽음)
$pdf9 = [ordered]@{
  'DSM2608-SK05' = @{ Bl = '2026-09-04'; Rate = 8.712;  Fc = 10855290; Mj = '41072-26-702348X'; File = '신코.pdf'; Split = @{ '사형' = 76647650;  '금형 주조' = 556083;   '가공3(3공장)' = 17367553 }; Scrap = @(0, 0) }
  'DSM2609-SK01' = @{ Bl = '2026-09-07'; Rate = 8.6766; Fc = 12227374; Mj = '41072-26-702439X'; File = '신코.pdf'; Split = @{ '사형' = 76451055;  '금형 주조' = 6245740;  '가공3(3공장)' = 22950962 }; Scrap = @(95130, 349146) }
  'DSM2609-SK02' = @{ Bl = '2026-09-14'; Rate = 8.7625; Fc = 19165174; Mj = '41072-26-702583X'; File = '신코.pdf'; Split = @{ '사형' = 112534504; '금형 주조' = 20506534; '가공3(3공장)' = 32965488 }; Scrap = @(1928311, 0) }
  'DSM2609-SK03' = @{ Bl = '2026-09-20'; Rate = 8.8529; Fc = 9339380;  Mj = '41072-26-702665X'; File = '신코.pdf'; Split = @{ '사형' = 66373862;  '금형 주조' = 1264438;  '가공3(3공장)' = 14652504 }; Scrap = @(389788, 0) }
  'DSM2609-SK04' = @{ Bl = '2026-09-28'; Rate = 8.579;  Fc = 12873460; Mj = '41072-26-702741X'; File = '신코.pdf'; Split = @{ '사형' = 80695889;  '금형 주조' = 7864780;  '가공3(3공장)' = 21880744 }; Scrap = @(0, 0) }
  'DSM2609-JS01' = @{ Bl = '2026-09-15'; Rate = 8.7207; Fc = 7474920;  Mj = '41072-26-702465X'; File = 'js.pdf';   Split = @{ '사형' = 46473957;  '가공3(3공장)' = 18712577 }; Scrap = @(0, 0) }
  'DSM2609-JS02' = @{ Bl = '2026-09-23'; Rate = 8.6368; Fc = 7474920;  Mj = '41072-26-702629X'; File = 'js.pdf';   Split = @{ '사형' = 46026841;  '가공3(3공장)' = 18532548 }; Scrap = @(0, 0) }
  'DSM2609-JS03' = @{ Bl = '2026-09-30'; Rate = 8.6316; Fc = 5232444;  Mj = '41072-26-702700X'; File = 'js.pdf';   Split = @{ '사형' = 32199390;  '가공3(3공장)' = 12964973 }; Scrap = @(0, 0) }
}
$pdf = if ($YM -eq 202609) { $pdf9 } else { [ordered]@{} }
$cats = @('사형', '자동', '금형 주조', '가공1(2공장)', '가공2(5공장)', '가공3(3공장)')
$closeYM = $YM   # 마감 월

# 16) 신코·코마츠 매출내역서 엑셀 (예: '9월신코, 코마츠 지출품의서마감.xlsx'): 탭이 색칠된 시트에서 '인보이스'·'엔화금액' 표를 '합계' 줄 전까지 읽음
#     인보이스 앞 'NN-' = 월 (마감 월보다 크면 이월, 작으면 전월분). 엔화 소수점은 반올림(회계 기준), 소수점이 있으면 '알림'
function Read-SkJs($xl, $path, $ym) {
  function N0($x) { $d = 0.0; if ([double]::TryParse(("$x" -replace '[,\s₩]', ''), [ref]$d)) { $d } else { 0.0 } }
  $res = [ordered]@{}
  $wbX = $xl.Workbooks.Open($path, 0, $true)
  try {
    # 'YYYYMM' 이름 시트(예: 신코202610·코마츠202610, 2026-10월부터 파일이 둘로 나뉨)가 있으면 그 시트만, 없으면 탭이 색칠된 시트
    $shs = @(@($wbX.Worksheets) | ? { $_.Name -match "^(신코|코마츠)\s*$ym$" })
    if (-not $shs.Count) { $shs = @(@($wbX.Worksheets) | ? { $_.Tab.ColorIndex -ne -4142 -and $_.Visible -eq -1 }) }
    foreach ($sh in $shs) {
      $u = $sh.UsedRange; $nr = [math]::Min($u.Row + $u.Rows.Count - 1, 80); $ncx = [math]::Min($u.Column + $u.Columns.Count - 1, 60)
      $vv = $sh.Range($sh.Cells(1,1), $sh.Cells($nr,$ncx)).Value2
      $hr = $null; $col = @{}
      for ($i = 1; $i -le $nr -and -not $hr; $i++) { for ($j = 1; $j -le $ncx; $j++) { if ("$($vv[$i,$j])".Trim() -eq '인보이스') { $hr = $i; break } } }
      if (-not $hr) { continue }
      for ($j = 1; $j -le $ncx; $j++) { $h = ("$($vv[$hr,$j])" -replace '\s', ''); if ($h -and -not $col.ContainsKey($h)) { $col[$h] = $j } }
      if (-not $col['엔화금액']) { continue }
      for ($i = $hr + 1; $i -le $nr; $i++) {
        $inv = "$($vv[$i,$col['인보이스']])".Trim()
        if (-not $inv -or $inv -match '합\s*계') { break }
        $pm = $null; if ($inv -match '^(\d{1,2})\s*-\s*(.+)$') { $pm = [int]$matches[1]; $inv = $matches[2].Trim() }
        $blv = $vv[$i,$col['BL날짜']]
        $bl = if ($blv -is [double]) { [DateTime]::FromOADate($blv) } elseif ("$blv" -match '^(\d{1,2})/(\d{1,2})$') { $blMo = [int]$matches[1]; $blDy = [int]$matches[2]; New-Object DateTime (YearFor $blMo $ym), $blMo, $blDy } else { $null }   # 해 = 마감 달에 가까운 해 (2026-12-24)
        $fcRaw = N0 $vv[$i,$col['엔화금액']]
        $res[$inv] = @{ Bl = $(if ($bl) { $bl.ToString('yyyy-MM-dd') } else { '' }); Rate = (N0 $vv[$i,$col['환율']]); Fc = [math]::Round($fcRaw); FcRaw = $fcRaw; PrefixM = $pm
          Split = @{ '사형' = (N0 $vv[$i,$col['사형']]); '금형 주조' = $(if ($col['금형']) { N0 $vv[$i,$col['금형']] } else { 0.0 }); '가공3(3공장)' = (N0 $vv[$i,$col['가공']]) }
          Scrap = @($(if ($col['스크랩(사형)']) { N0 $vv[$i,$col['스크랩(사형)']] } else { 0.0 }), $(if ($col['스크랩(금형)']) { N0 $vv[$i,$col['스크랩(금형)']] } else { 0.0 }))
          File = "$($sh.Name) 시트"; Mj = '' }
      }
    }
  } finally { $wbX.Close($false) }
  $res
}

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
$xl = New-Object -ComObject Excel.Application; . "$PSScriptRoot\엑셀_준비대기.ps1"; Wait-ExcelReady $xl   # 엑셀이 준비될 때까지 기다림·거부된 호출 다시 시도 (2026-11-30)
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $skOut = @{}; $skAlert = @(); $skSrc = if ($pdf.Count) { 'PDF(눈으로 읽은 값)' } else { '없음' }
  # 신코·코마츠 매출내역서 엑셀: 9월은 한 파일('9월신코, 코마츠 지출품의서마감.xlsx'), 10월부터는 신코·코마츠 파일이 따로 → 모두 읽어 합침
  $skFs = @(Get-ChildItem $base -File | ? { $_.Name -match '신코|코마츠' -and $_.Extension -match '^\.xls' -and $_.Name -notmatch '^~\$' } | sort { if ($_.Name -match "^$($closeYM % 100)월") { 0 } else { 1 } }, Name)
  $xr = [ordered]@{}; $xrFile = @{}
  foreach ($skF in $skFs) { $x1 = Read-SkJs $xl $skF.FullName $closeYM; foreach ($k in $x1.Keys) { if (-not $xr.Contains($k)) { $xr[$k] = $x1[$k]; $xrFile[$k] = $skF.Name } } }
  if ($xr.Count) {
    foreach ($k in @($pdf.Keys)) { if (-not $xr.Contains($k)) { $skOut[$k] = "매출내역서 엑셀에 없음" } }   # 예: JS03 → 회계 회색이면 이월
    $pdf = [ordered]@{}
    foreach ($k in $xr.Keys) {
      $x = $xr[$k]
      if ($x.PrefixM -and (MonthShift $x.PrefixM $closeYM) -gt 0) { $skOut[$k] ="매출내역서 인보이스 앞 '$($x.PrefixM)-' → $($x.PrefixM)월 이월"; continue }
      $pdf[$k] = $x; $pdf[$k].File = "$($xrFile[$k]) [$($x.File)]"
      if ($x.PrefixM -and (MonthShift $x.PrefixM $closeYM) -lt 0) { $pdf[$k].Prev ="$($x.PrefixM)월분" }
      if ([math]::Abs($x.FcRaw - $x.Fc) -ge 0.005) { $skAlert += [pscustomobject]@{ Inv = $k; Raw = $x.FcRaw; Fc = $x.Fc; Rate = $x.Rate } }
    }
    $skSrc = "엑셀 " + ((@($xrFile.Values | select -Unique)) -join ', ')
  }
  $skFromAcc = (-not $pdf.Count) -and (-not $skFs.Count)   # 매출내역서 엑셀·PDF 모두 없음(2026년 1~8월) → 회계 파일 기준 (회계 읽은 뒤 채움)
  foreach ($k in $pdf.Keys) { $p = $pdf[$k]; $p.BlN = [DateTime]::Parse($p.Bl).ToOADate(); $p.Krw = ($p.Split.Values | measure -Sum).Sum + $p.Scrap[0] + $p.Scrap[1] }
  "신코·코마츠 기준: $skSrc / 읽은 인보이스 $($pdf.Count)건" + $(if ($skOut.Count) { " / 빠진 건: " + (($skOut.Keys | % { "$_($($skOut[$_]))" }) -join ', ') } else { '' }) + $(if ($skAlert.Count) { " / 엔화 소수점 알림: " + (($skAlert | % Inv) -join ', ') } else { '' })
  # N월라인: 인보이스별 bl 날짜·환율·달러·원화·6칸
  $line = @{}
  $lineF = @(Get-ChildItem $base -File | ? { $_.Name -match "^$lineName" -and $_.Extension -match '^\.xls' -and $_.Name -notmatch '^~\$' })[0]
  if (-not $lineF) { throw "$lineName 파일이 없음 ($base)" }
  $wb = $xl.Workbooks.Open($lineF.FullName, 0, $true)
  foreach ($s in $wb.Worksheets) {
    $u = $s.UsedRange; $v = $u.Value2; $nr = $u.Rows.Count; $nc = $u.Columns.Count; $hr = $null; $col = @{}
    for ($i = 1; $i -le [Math]::Min($nr, 25) -and -not $hr; $i++) { for ($j = 1; $j -le $nc; $j++) { if ("$($v[$i,$j])".Trim() -eq '인보이스') { $hr = $i } } }
    if (-not $hr) { continue }
    for ($j = 1; $j -le $nc; $j++) { $h = "$($v[$hr,$j])".Trim(); $h2 = $h -replace '\s', ''; if ($h -and -not $col.ContainsKey($h)) { $col[$h] = $j }; if ($h2 -and -not $col.ContainsKey($h2)) { $col[$h2] = $j } }
    # 1~4월 라인 파일 옛 머리글 '가공(1공장)·가공(2공장)·가공(3공장)' = 같은 자리의 '가공1(2공장)·가공2(5공장)·가공3(3공장)' (2026-11-25)
    foreach ($pr in @(@('가공1(2공장)', '가공(1공장)'), @('가공2(5공장)', '가공(2공장)'), @('가공3(3공장)', '가공(3공장)'))) { if (-not $col[$pr[0]] -and $col[$pr[1]]) { $col[$pr[0]] = $col[$pr[1]] } }
    $blC = if ($col['bl날짜']) { $col['bl날짜'] } else { $col['전자세금계산서발행일'] }
    for ($i = $hr + 1; $i -le $nr; $i++) {
      $inv = K $v[$i,$col['인보이스']]; if (-not $inv -or $line.ContainsKey($inv)) { continue }
      $sp = @{}; foreach ($c in $cats) { $cc0 = $col[($c -replace '\s', '')]; if ($cc0) { $sp[$c] = [double](Num $v[$i,$cc0]) } }   # 머리글 '금형주조'(띄어쓰기 없음)도 인식 (10월)
      $bl0 = Num $v[$i,$blC]; if (-not $bl0 -and "$($v[$i,$blC])".Trim() -match '^(\d{1,2})\s*월\s*(\d{1,2})\s*일$') { $blMo = [int]$matches[1]; $blDy = [int]$matches[2]; $bl0 = (New-Object DateTime (YearFor $blMo $YM), $blMo, $blDy).ToOADate() }   # 글자로 적힌 날짜 '04월 07일' (4월라인 SAM, 2026-11-25), 해 = 마감 달에 가까운 해 (2026-12-24)
      $line[$inv] = [pscustomobject]@{ Bl = $bl0; Rate = $(if ($col['환율']) { Num $v[$i,$col['환율']] }); Usd = $(if ($col['달러']) { Num $v[$i,$col['달러']] }); Krw = (Num $v[$i,$col['원화']]); Where = "$($s.Name)!R$($u.Row + $i - 1)"; Split = $sp }
    }
  }
  $wb.Close($false)

  # 회계 YY.MM(NEW): A 거래처, C 인보이스, D 면장번호, F BL일자, G 환율, H 외화, I 원화 ('Invoice' 머리글 다음 줄부터 '총계' 줄 전까지)
  $acc = @{}; $accList = @(); $accAtlas = @(); $accEtc = @()
  # 기타매출 후보 (사용자 2026-11-30): 면장 번호가 없는 회계 줄(관세·툴링비·중자비·선급비 등)도 매출 → 해외매출 표에 '기타매출'로 넣어 회계 당월과 같게 함
  #   인보이스처럼 생긴 번호만(DSM…, 2504T01·2605P05 같은 숫자 4자리+영문), 아트라스(DSM…-AT…)는 국내매출(국·해외)로 가므로 뺌, 원화 0원 줄 뺌
  $isEtcInv = { param($a0) "$($a0.Inv)" -match '^(DSM|\d{4}[A-Z])' -and "$($a0.Inv)" -notmatch '^DSM\s*\d{4}-AT\d' -and [double]$a0.Krw -ne 0 }
  $mjPat = '^\d{5}-\d{2}-\d{5,6}X$'   # 면장번호 (끝자리 5자리도 있음: SAM 2월 '41129-26-10276X', 2026-11-30)
  $accF = @(Get-ChildItem $base -File | ? { $_.Name -match '^회계.*수출' -and $_.Name -match "\($yy\.$mm2\)" -and $_.Name -notmatch '^~\$' })[0]
  if (-not $accF) { throw "회계 수출 파일이 없음 (회계 ... ($yy.$mm2).xlsx)" }
  $accSheet = "$yy2.$mm2(NEW)"
  $wb = $xl.Workbooks.Open($accF.FullName, 0, $true)
  # 옛 형식 'YY.MM (갑)' 시트 (2026년 1월, NEW 시트 없음): A 거래처(첫 줄만), B Invoice, D 면장, F BL, G 환율, H 외화, I 원화, J 당월, K 이월(금액 = 이월) → 같은 모양으로 바꿔 읽음 (사용자 2026-11-24)
  $accOld = $false; $sa = @($wb.Worksheets | ? { $_.Name -eq $accSheet })[0]
  if (-not $sa) { $sa = @($wb.Worksheets | ? { $_.Name -match "^$yy2\.$mm2\s*\(갑\)\s*$" })[0]; if ($sa) { $accOld = $true; $accSheet = $sa.Name.Trim(); "  (참고) 회계 '$yy2.$mm2(NEW)' 시트가 없어 옛 형식 '$accSheet' 시트로 읽음 (대략 비교)" } }
  if (-not $sa) { throw "회계 파일에 '$yy2.$mm2(NEW)' 시트가 없음" }
  $na0 = $sa.UsedRange.Row + $sa.UsedRange.Rows.Count - 1; $vA = $sa.Range("A1:F80").Value2; $ah0 = $null
  for ($i = 1; $i -le 80 -and -not $ah0; $i++) { for ($j = 1; $j -le 6; $j++) { if ("$($vA[$i,$j])".Trim() -eq 'Invoice') { $ah0 = $i; break } } }
  if (-not $ah0) { throw "회계 $accSheet 시트에서 'Invoice' 머리글을 못 찾음" }
  $v = $sa.Range("A$($ah0 + 1):K$na0").Value2; $custO = ''
  for ($i = 1; $i -le ($na0 - $ah0); $i++) {
    if ("$($v[$i,1])" -match '총\s*계') { break }
    if ($accOld) {
      $c1 = K $v[$i,1]; if ($c1 -and $c1 -notmatch '소\s*계') { $custO = ($c1 -replace '\s*\((창원|마산\d*|[^()]*공장)\)\s*$', '').Trim() }
      $inv = K $v[$i,2]; if (-not $inv -or $c1 -match '소\s*계') { continue }
      # 옛 형식엔 '전월 출하' 녹색이 없음 → 인보이스 번호의 연월(DSM2512-…, 2512P…)이 마감월보다 앞이면 전월 출하로 봄 (대략)
      $gO = $false; if ($inv -match '^(?:DSM\s*)?(\d{2})(\d{2})') { $gO = ([int]$matches[1] * 100 + [int]$matches[2]) -lt ([int]$yy2 * 100 + $mm) }
      $a = [pscustomobject]@{ R = $ah0 + $i; Cust = $custO; Inv = $inv; Mj = ((K $v[$i,4]) -replace '-X$', 'X'); Bl = (Num $v[$i,6]); Rate = (Num $v[$i,7]); Fc = (Num $v[$i,8]); Krw = (Num $v[$i,9]); Gray = ([bool](Num $v[$i,11]) -and -not (Num $v[$i,10])); Green = $gO }
      if ($a.Mj -match $mjPat) { $accList += $a } elseif (& $isEtcInv $a) { $accEtc += $a }
      if ($inv -match '^DSM\s*\d{4}-AT\d') { $accAtlas += $a }
      if (-not $acc.ContainsKey($inv)) { $acc[$inv] = $a }
      continue
    }
    $inv = K $v[$i,3]; if (-not $inv) { continue }
    $a = [pscustomobject]@{ R = $ah0 + $i; Cust = (K $v[$i,1]); Inv = $inv; Mj = ((K $v[$i,4]) -replace '-X$', 'X'); Bl = (Num $v[$i,6]); Rate = (Num $v[$i,7]); Fc = (Num $v[$i,8]); Krw = (Num $v[$i,9]); Gray = $false; Green = $false }
    if ($inv -match '^DSM\s*\d{4}-AT\d') { $accAtlas += $a }   # Atlas 원화 거래 합계용 (같은 번호가 두 줄이어도 모두 더함)
    $isMj = $a.Mj -match $mjPat
    if ($isMj -or (& $isEtcInv $a)) {
      $c = [int]$sa.Range("D$($a.R)").DisplayFormat.Interior.Color; $rr = $c -band 255; $gg = ($c -shr 8) -band 255; $bb = ($c -shr 16) -band 255
      # 이월 = 면장번호 칸 회색, 또는 원화가 J열(당월) 없이 K열(이월)에만 있음 (2026-11-25: 5월 2605P05·8월 DSM2608-21은 회색 없이 K열만 → 마감 파일 '이월_면장' 시트에 있음)
      #   회색 줄에 J열(당월)까지 채워진 경우(4월·5월 회계 파일)도 회색이면 다음 달 매출 → 당월에서 뺌 (두 번 세지 않음, 2026-11-30)
      $a.Gray = ($rr -eq $gg -and $gg -eq $bb -and $rr -lt 230) -or ([bool](Num $v[$i,11]) -and -not (Num $v[$i,10])); $a.Green = ($c -eq 10213316)
      if ($isMj) { $accList += $a } else { $accEtc += $a }
    }
    if (-not $acc.ContainsKey($inv)) { $acc[$inv] = $a }
  }
  $wb.Close($false)
  # 회계 인보이스 뒤 괄호 설명('DSM2602-18 (항공)') → 라인 파일은 번호만 씀 → 괄호 붙은 번호로도 라인 파일을 찾게 함 (2026-11-24)
  foreach ($k0 in @($acc.Keys)) { if ($k0 -match '^(.+?)\s*\(') { $b0 = $matches[1].Trim(); if (-not $line.ContainsKey($k0) -and $line.ContainsKey($b0)) { $line[$k0] = $line[$b0] } } }
  # 사람이 정한 회계 금액 고침 (목록_참고\회계_고침.csv: 매출월,인보이스,처리,원화,사유,정한날) — 2026-12-14 사용자: 아마란스 손익계산서 매출과 1원까지 맞춤
  #   처리 '매출 아님' = 그 줄 원화를 0원으로 (4월 DSM2603-EM04 = 3월 매출과 같은 면장, 7월 DSM2607-ALSMPL01 = 무상 샘플·아마란스 전표 없음)
  #   처리 '원화 고침' = 그 줄 원화를 적은 금액으로 (9월 '8월 오기재DSM2608-AL03(관세)' -5,882,792 → 아마란스 -5,882,871, DSM2609-SK03 82,680,597 → 82,680,592)
  #   인보이스 모양이 아니라 원래 빠지던 줄(8월 오기재 …)은 기타매출로 넣음. 인보이스 칸 글자 그대로(띄어쓰기만 무시) 찾고, 없으면 멈춤
  $accFixF = 'C:\ai\매월 매출마감 자료만들기\목록_참고\회계_고침.csv'
  if (Test-Path $accFixF) {
    $fixK = { param($x) ("$x" -replace '\s', '').ToUpper() }
    foreach ($o0 in @(Import-Csv $accFixF -Encoding UTF8 | ? { "$($_.매출월)".Trim() -eq "$closeYM" })) {
      $kF = & $fixK $o0.인보이스; $aF = @(@($accList) + @($accEtc) + @($acc.Values) | ? { (& $fixK $_.Inv) -eq $kF })
      if (-not $aF.Count) { throw "회계_고침.csv: $closeYM '$($o0.인보이스)' 줄을 회계 $accSheet 시트에서 못 찾음" }
      $aF = $aF[0]; $oldF = [double](Num $aF.Krw); $whyF = "$($o0.사유)".Trim(); $dF = "$($o0.정한날)".Trim()
      $newF = if ("$($o0.처리)" -match '매출\s*아님') { 0.0 } else { [double](Num ("$($o0.원화)" -replace '[,\s원]', '')) }
      $aF.Krw = $newF
      $aF | Add-Member NoteProperty FixNote ("회계 원화 {0:N0}원 → {1:N0}원으로 고침 (사용자 결정 {2}: {3})" -f $oldF, $newF, $dF, $whyF) -Force
      if (-not (@($accList) -contains $aF) -and -not (@($accEtc) -contains $aF)) { $accEtc += $aF }
      "회계 고침(사용자 결정): $($aF.Inv) {0:N0} → {1:N0}원" -f $oldF, $newF
    }
  }

  # 신코·코마츠 매출내역서가 없는 달(2026년 1~8월): 회계 파일의 SHINKO·JS TECH(코마츠) 줄을 기준으로 씀 (사용자 2026-11-24, 11월부터는 매출내역서 엑셀)
  #   회계에는 사형·가공 나눔이 없음 → 해외매출 6칸은 MES. 회계 'DSM25MM-JS..'(연도 오타, BL 2026년)는 'DSM26MM-JS..'로도 찾음
  if ($skFromAcc) {
    $skFix = @()
    foreach ($a in @($accList | ? { $_.Cust -match 'SHINKO|SINKO|JS\s*TECH|코마츠|신코' })) {
      $keys = @($a.Inv)
      if ($a.Inv -match '^DSM25\d{2}-(SK|JS)' -and $a.Bl -and [DateTime]::FromOADate($a.Bl).Year -eq 2026) { $k2 = $a.Inv -replace '^DSM25', 'DSM26'; if (-not $acc.ContainsKey($k2)) { $acc[$k2] = $a; $keys += $k2; $skFix += "$($a.Inv)→$k2" } }
      foreach ($k in $keys) {
        if ($a.Gray) { $skOut[$k] = "회계 면장번호 회색 → $nLab 이월"; continue }
        $pdf[$k] = @{ Bl = $(if ($a.Bl) { [DateTime]::FromOADate($a.Bl).ToString('yyyy-MM-dd') } else { '' }); BlN = $a.Bl; Rate = $a.Rate; Fc = $a.Fc; Krw = $a.Krw; Split = @{}; Scrap = @(0.0, 0.0); File = '회계 파일'; Mj = $a.Mj; FromAcc = $true }
      }
    }
    $skSrc = '회계 파일(신코·코마츠 매출내역서 없음)'
    "신코·코마츠 기준: 회계 파일 / 인보이스 $($pdf.Count)건" + $(if ($skOut.Count) { " / 이월: " + ($skOut.Keys -join ', ') } else { '' }) + $(if ($skFix.Count) { " / 회계 인보이스 연도 오타로 보여 함께 찾음: $($skFix -join ', ')" } else { '' })
  }

  $wb = $xl.Workbooks.Open($mesPath)
  $ws = $wb.Worksheets.Item($sheetName)
  if ($wb.ReadOnly) { throw "$sheetName.xls가 읽기 전용으로 열림(다른 Excel에서 열려 있음)" }
  $xl.ScreenUpdating = $false; $xl.Calculation = -4135   # 쓰는 동안 수동 계산
  # 10) 열 추가 (이미 있으면 건너뜀)
  $hd0a = @(1..($ws.UsedRange.Column + $ws.UsedRange.Columns.Count - 1) | % { "$($ws.Cells(1,$_).Value2)".Trim() })
  if ($hd0a -notcontains '기초자료환율') {
    if ("$($ws.Range('E1').Value2)".Trim() -ne '환율' -or "$($ws.Range('F1').Value2)".Trim() -ne '달러') { throw "E1/F1이 환율/달러가 아님: $($ws.Range('E1').Value2) / $($ws.Range('F1').Value2)" }
    $ws.Columns("F").Insert() | Out-Null; $ws.Range("F1").Value2 = '기초자료환율'
    $ws.Columns("H").Insert() | Out-Null; $ws.Range("H1").Value2 = '기초자료달러'
    "열 추가: F=기초자료환율, H=기초자료달러"
  }
  # 15) 금액 옆 '전자세금계산서 금액', 맨 끝 '세금계산서 일련번호' (이미 있으면 건너뜀)
  $nc0 = $ws.UsedRange.Column + $ws.UsedRange.Columns.Count - 1; $hd0 = @(1..$nc0 | % { "$($ws.Cells(1,$_).Value2)".Trim() })
  if ($hd0 -notcontains '전자세금계산서 금액') {
    $amtC0 = [array]::IndexOf($hd0, '금액') + 1; if ($amtC0 -lt 1) { throw "$($sheetName)에 '금액' 열이 없음" }
    $ws.Columns($amtC0 + 1).Insert() | Out-Null; $ws.Cells(1, $amtC0 + 1).Value2 = '전자세금계산서 금액'; $nc0++; "열 추가: 전자세금계산서 금액 (금액 옆)"
  }
  if (@(1..$nc0 | % { "$($ws.Cells(1,$_).Value2)".Trim() }) -notcontains '세금계산서 일련번호') {
    $ws.Cells(1, $nc0 + 1).Value2 = '세금계산서 일련번호'; $ws.Cells(1, $nc0).Copy() | Out-Null; $ws.Cells(1, $nc0 + 1).PasteSpecial(-4122) | Out-Null; "열 추가: 세금계산서 일련번호 (맨 끝)"
  }
  # 사람이 직접 체크하는 칸 (☐/☑) — 전자세금계산서 금액 앞. 반영을 다시 해도 체크 내용은 지우지 않음 (사용자 요청 2026-10-31)
  $chkCols = @('불량', '이월', '반품', '관세', '툴링비')
  $hd1 = @(1..($ws.UsedRange.Column + $ws.UsedRange.Columns.Count - 1) | % { "$($ws.Cells(1,$_).Value2)".Trim() })
  if ($hd1 -notcontains $chkCols[0]) {
    $pos = [array]::IndexOf($hd1, '전자세금계산서 금액') + 1; if ($pos -lt 1) { throw "'전자세금계산서 금액' 열이 없음" }
    for ($k = $chkCols.Count - 1; $k -ge 0; $k--) { $ws.Columns($pos).Insert() | Out-Null; $ws.Cells(1, $pos).Value2 = [string]$chkCols[$k] }
    "열 추가: 체크 칸 $($chkCols -join ', ') (전자세금계산서 금액 앞)"
  }
  # 열 위치 정리 (사용자 요청 2026-10-31): 체크 칸(불량·이월·반품·관세·툴링비) → 인보이스 번호 뒤(수출면장 번호 앞),
  #   환율·기초자료환율·달러·기초자료달러 → 금액 뒤(전자세금계산서 금액 앞). 이미 그 순서면 건너뜀
  function ColOf($name) { $n0 = $ws.UsedRange.Column + $ws.UsedRange.Columns.Count - 1; for ($j = 1; $j -le $n0; $j++) { if ("$($ws.Cells(1,$j).Value2)".Trim() -eq $name) { return $j } }; 0 }
  function PutBefore($names, $anchor) {
    $a0 = ColOf $anchor; if (-not $a0) { throw "'$anchor' 열이 없음" }
    $ok = $true; for ($q = 0; $q -lt $names.Count; $q++) { if ((ColOf $names[$q]) -ne ($a0 - $names.Count + $q)) { $ok = $false } }
    if ($ok) { return $false }
    foreach ($nm in $names) { $s0 = ColOf $nm; if (-not $s0) { throw "'$nm' 열이 없음" }; $ws.Columns($s0).Cut() | Out-Null; $ws.Columns((ColOf $anchor)).Insert() | Out-Null }
    $true
  }
  # TOTAL 줄 병합(예: A~O "TOTAL") 때문에 열을 옮길 수 없음 → 잠시 풀고, 옮긴 뒤 "TOTAL"을 출고수량 앞까지 다시 합침
  $trw = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count - 1; $totMerged = $false
  if ("$($ws.Cells($trw,1).Value2)".Trim() -eq 'TOTAL') { $rg0 = $ws.Range($ws.Cells($trw,1), $ws.Cells($trw, $ws.UsedRange.Column + $ws.UsedRange.Columns.Count - 1)); if ($rg0.MergeCells -ne $false) { $rg0.UnMerge() | Out-Null; $totMerged = $true } }
  if (PutBefore @('전자세금계산서 금액', '환율', '기초자료환율', '달러', '기초자료달러') '사형') { "열 이동: 금액 뒤 = 전자세금계산서 금액 → 환율·기초자료환율·달러·기초자료달러" }   # 사용자 요청 2026-10-31
  $cMemo = ColOf '메모'; $cEnd = $ws.UsedRange.Column + $ws.UsedRange.Columns.Count - 1   # 메모는 맨 끝 열 (사용자 요청 2026-10-31)
  if ($cMemo -and $cMemo -ne $cEnd) { $ws.Columns($cMemo).Cut() | Out-Null; $ws.Columns($cEnd + 1).Insert() | Out-Null; "열 이동: 메모 → 맨 끝" }
  if (PutBefore $chkCols '수출면장 번호') { "열 이동: 체크 칸 → 인보이스 번호 뒤" }
  if (PutBefore @('담당자') '구분') { "열 이동: 담당자 → 구분 앞" }   # 사용자 요청 2026-10-31
  # 출고Lot·체크 칸·BL날짜·인보이스 번호·수출면장 번호 → 금액 뒤(전자세금계산서 금액 앞) (사용자 요청 2026-11-02, 출고Lot은 맨 앞·BL날짜·인보이스는 체크 칸 뒤 2026-11-03)
  if (PutBefore (@('출고Lot') + $chkCols + @('BL날짜', '인보이스 번호', '수출면장 번호')) '전자세금계산서 금액') { "열 이동: 출고Lot·체크 칸·BL날짜·인보이스 번호·수출면장 번호 → 전자세금계산서 금액 앞" }
  if ($totMerged) { $q0 = (ColOf '출고수량') - 1; if ($q0 -ge 2) { $m0 = $ws.Range($ws.Cells($trw,1), $ws.Cells($trw,$q0)); $m0.Merge() | Out-Null; $m0.HorizontalAlignment = -4108 } }
  # 줄 정렬 (사용자 요청 2026-10-31): 국내 위 · 해외 아래, 각각 품번 순 → 출고일 순. NO는 MES 원래 번호 그대로(체크 기록 기준)
  #   줄 위치가 바뀌면 오류원본의 'MES 행' 번호도 새 위치로 바꿈. 국내/해외 사이 굵은 선
  $lastS = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count - 1; if ("$($ws.Cells($lastS,1).Value2)".Trim() -eq 'TOTAL') { $lastS-- }
  $cGuS = ColOf '구분'; $cPnS = ColOf '품번'; $cDtS = ColOf '출고일'; $cNoS = ColOf 'NO'; $ncS = $ws.UsedRange.Column + $ws.UsedRange.Columns.Count - 1
  if ($cGuS -and $cPnS -and $cDtS -and $cNoS) {
    $noOld = @{}; for ($r0 = 2; $r0 -le $lastS; $r0++) { $noOld["$($ws.Cells($r0,$cNoS).Value2)".Trim()] = $r0 }
    $dataS = $ws.Range($ws.Cells(2,1), $ws.Cells($lastS,$ncS))
    for ($r0 = 2; $r0 -le $lastS; $r0++) { $bd0 = $ws.Range($ws.Cells($r0,1), $ws.Cells($r0,$ncS)).Borders.Item(8); if ($bd0.Weight -eq -4138) { $bd0.Weight = 2 } }   # 예전 굵은 구분선만 가늘게
    $dataS.Sort($ws.Cells(2,$cGuS), 1, $ws.Cells(2,$cPnS), [Type]::Missing, 1, $ws.Cells(2,$cDtS), 1, 2) | Out-Null
    $mapS = @{}; $moved = 0; for ($r0 = 2; $r0 -le $lastS; $r0++) { $n0 = "$($ws.Cells($r0,$cNoS).Value2)".Trim(); $old0 = $noOld[$n0]; if ($old0) { $mapS["$old0"] = $r0; if ($old0 -ne $r0) { $moved++ } } }
    $firstOv = 0; for ($r0 = 2; $r0 -le $lastS; $r0++) { if ("$($ws.Cells($r0,$cGuS).Value2)".Trim() -eq '해외') { $firstOv = $r0; break } }
    if ($firstOv -gt 2) { $bd = $ws.Range($ws.Cells($firstOv,1), $ws.Cells($firstOv,$ncS)).Borders.Item(8); $bd.LineStyle = 1; $bd.Weight = -4138; $bd.Color = 0 }
    if ($moved) {
      foreach ($sh0 in @($wb.Worksheets)) { if ($sh0.Name -eq '오류원본') {
        $rn0 = $sh0.UsedRange.Rows.Count
        for ($r0 = 2; $r0 -le $rn0; $r0++) { $s0 = "$($sh0.Cells($r0,2).Value2)"; if (-not $s0 -or $s0 -match '^(해외|국내)매출') { continue }
          $s1 = [regex]::Replace($s0, '\d+', { param($m) if ($mapS.ContainsKey($m.Value)) { "$($mapS[$m.Value])" } else { $m.Value } }); if ($s1 -ne $s0) { $sh0.Cells($r0,2).NumberFormat = "@"; $sh0.Cells($r0,2).Value2 = [string]$s1 } }
      } elseif ($sh0.Name -in '면장불일치', '환율불일치', '달러불일치', '라인구분불일치') {   # 월마감_준비가 만든 첫 단계 시트(A열 'MES 행' = 정렬 전 번호)도 새 위치로 (2026-11-12)
        $rn0 = $sh0.UsedRange.Rows.Count
        for ($r0 = 2; $r0 -le $rn0; $r0++) { $x0 = $sh0.Cells($r0,1).Value2; if ($x0 -is [double] -and $mapS.ContainsKey("$([int]$x0)")) { $sh0.Cells($r0,1).Value2 = [double]$mapS["$([int]$x0)"] } }
      } }
      "줄 정렬: 국내 위 · 해외 아래(품번 → 출고일), $($moved)줄 위치 바뀜 (해외 시작 $($firstOv)행)"
    }
  }
  # 금액 직접 수정 (사용자 선택 2026-10-31, 방법 1): MES 원래 값은 완전 숨김 시트 'MES원본'에 NO 기준으로 보관(처음 본 값).
  #   단가만 고치면 금액 = 수량 × 단가. 바뀐 단가·금액 칸은 연한 노랑 + "원래 ○원" 메모, 6칸·달러는 새 금액 비율로 다시 계산. 되돌리면 표시도 지움
  $EDIT = 13434879; $amtEdits = @()
  $lastE = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count - 1; if ("$($ws.Cells($lastE,1).Value2)".Trim() -eq 'TOTAL') { $lastE-- }
  $eCols = @('출고수량', '단가', '금액', '달러', '사형', '자동', '금형 주조', '가공1(2공장)', '가공2(5공장)', '가공3(3공장)')
  $eC = @{}; foreach ($h0 in @('NO', '메모', '출고Lot', '고객사', '환율') + $eCols) { $eC[$h0] = ColOf $h0 }
  $os = $null; foreach ($sh0 in @($wb.Worksheets)) { if ($sh0.Name -eq 'MES원본') { $os = $sh0 } }
  if (-not $os) { $os = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $os.Name = 'MES원본'; $os.Cells(1,1).Value2 = 'NO'; for ($q = 0; $q -lt $eCols.Count; $q++) { $os.Cells(1, $q + 2).Value2 = [string]$eCols[$q] }; $os.Visible = 2; "숨은 시트 'MES원본' 만듦 (MES 원래 값 보관)" }
  $orig = @{}; $on0 = $os.UsedRange.Rows.Count; for ($r0 = 2; $r0 -le $on0; $r0++) { $k0 = "$($os.Cells($r0,1).Value2)".Trim(); if ($k0) { $orig[$k0] = $r0 } }
  $oNext = $on0 + 1
  for ($r0 = 2; $r0 -le $lastE; $r0++) {
    $no = "$($ws.Cells($r0,$eC['NO']).Value2)".Trim(); if (-not $no) { continue }
    if (-not $orig.ContainsKey($no)) {   # 처음 보는 줄 = 지금 값이 원래 값
      $os.Cells($oNext,1).NumberFormat = "@"; $os.Cells($oNext,1).Value2 = [string]$no
      for ($q = 0; $q -lt $eCols.Count; $q++) { $c0 = $eC[$eCols[$q]]; if ($c0) { $x0 = $ws.Cells($r0,$c0).Value2; if ($x0 -ne $null) { $os.Cells($oNext, $q + 2).Value2 = $x0 } } }
      $orig[$no] = $oNext; $oNext++; continue
    }
    $or = $orig[$no]; $o = @{}; for ($q = 0; $q -lt $eCols.Count; $q++) { $o[$eCols[$q]] = $os.Cells($or, $q + 2).Value2 }
    $qty = [double](Num $ws.Cells($r0,$eC['출고수량']).Value2); $pr = Num $ws.Cells($r0,$eC['단가']).Value2; $am = Num $ws.Cells($r0,$eC['금액']).Value2
    $oPr = Num $o['단가']; $oAm = Num $o['금액']
    $prCh = ($pr -ne $null -and $oPr -ne $null -and [math]::Abs($pr - $oPr) -ge 0.5) -or (($pr -eq $null) -ne ($oPr -eq $null))
    $amCh = ($am -ne $null -and $oAm -ne $null -and [math]::Abs($am - $oAm) -ge 0.5) -or (($am -eq $null) -ne ($oAm -eq $null))
    if ($prCh -and -not $amCh -and $pr -ne $null -and $qty) { $am = [math]::Round($qty * $pr); $ws.Cells($r0,$eC['금액']).Value2 = [double]$am; $amCh = [math]::Abs($am - [double]$oAm) -ge 0.5 }   # 단가만 고침 → 금액 자동
    foreach ($pair in @(@('단가', $prCh, $oPr), @('금액', $amCh, $oAm))) {
      $cell = $ws.Cells($r0, $eC[$pair[0]]); try { $cell.ClearComments() | Out-Null } catch {}
      if ($pair[1]) { $cell.Interior.Color = $EDIT; $cell.AddComment(("원래 {0} {1:N0}원 (MES)" -f $pair[0], [double]("0" + $pair[2]))) | Out-Null }
      elseif ([int]$cell.Interior.Color -eq $EDIT) { $cell.Interior.ColorIndex = -4142 }
    }
    # 6칸·달러: 금액이 바뀌면 원래 비율대로, 되돌리면 원래 값
    $ratio = if ($amCh -and $oAm) { [double]$am / [double]$oAm } else { 1.0 }
    $six = @(@('사형', '자동', '금형 주조', '가공1(2공장)', '가공2(5공장)', '가공3(3공장)') | ? { $eC[$_] -and (Num $o[$_]) })
    $acc6 = 0.0; for ($q = 0; $q -lt $six.Count; $q++) { $c0 = $eC[$six[$q]]; $nv = if ($q -eq $six.Count - 1 -and $amCh) { [double]$am - $acc6 } else { [math]::Round([double](Num $o[$six[$q]]) * $ratio) }; $acc6 += $nv; if ([math]::Abs([double](Num $ws.Cells($r0,$c0).Value2) - $nv) -ge 0.5) { $ws.Cells($r0,$c0).Value2 = $nv } }
    if ($eC['달러'] -and (Num $o['달러'])) { $nd = [math]::Round([double](Num $o['달러']) * $ratio, 2); if ([math]::Abs([double](Num $ws.Cells($r0,$eC['달러']).Value2) - $nd) -ge 0.005) { $ws.Cells($r0,$eC['달러']).Value2 = $nd } }
    if ($amCh -or $prCh) {
      $memo = "$($ws.Cells($r0,$eC['메모']).Value2)".Trim()
      $amtEdits += ,@('금액 수정', "$r0", "$($ws.Cells($r0,$eC['고객사']).Value2)".Trim(), "$($ws.Cells($r0,$eC['출고Lot']).Value2)".Trim(), ('원래 단가 {0:N0}원 / 금액 {1:N0}원' -f [double]("0" + $oPr), [double]("0" + $oAm)), ('수정 단가 {0:N0}원 / 금액 {1:N0}원' -f [double]("0" + $pr), [double]("0" + $am)), 'mes 시트 직접 수정', (("금액 수정: 원래 {0:N0}원 → {1:N0}원 ({2:+#,##0;-#,##0}원)" -f [double]("0" + $oAm), [double]("0" + $am), ([double]("0" + $am) - [double]("0" + $oAm))) + $(if ($memo) { " / 사유(메모): $memo" } else { " / 사유를 메모 칸에 적어 주세요" }) + " (참고)"))
    }
  }
  if ($amtEdits.Count) { "금액 직접 수정된 줄: $($amtEdits.Count)개 (노란 칸, 원래 금액은 메모)" }
  $nc = $ws.UsedRange.Columns.Count; $hdr = $ws.Range($ws.Cells(1,1), $ws.Cells(1,$nc)).Value2
  $C = @{}; for ($j = 1; $j -le $nc; $j++) { $h = "$($hdr[1,$j])".Trim(); if ($h -and -not $C.ContainsKey($h)) { $C[$h] = $j } }
  foreach ($h in '출고일','BL날짜','인보이스 번호','환율','기초자료환율','달러','기초자료달러','수출면장 번호','구분','고객사','금액','출고Lot','출고수량') { if (-not $C[$h]) { throw "$($sheetName)에 '$h' 열이 없음" } }
  $last = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count - 1
  if ("$($ws.Cells($last,1).Value2)".Trim() -eq 'TOTAL') { $tot = $last; $last-- } else { $tot = $null }
  $cTaxA = $C['전자세금계산서 금액']; $cTaxN = $C['세금계산서 일련번호']   # 매번 새로 채움
  # 체크 칸: 숫자 1 = ☑, 0 = ☐ (서식으로 표시). 칸 선택 → 1 입력 → Enter, 여러 칸은 선택 → 1 → Ctrl+Enter. 예전 ☑/☐ 글자는 1/0으로 바꿈. 체크 내용은 지우지 않음
  # HTML '체크 저장'으로 만든 체크_YYYYMM*.json 이 월 폴더에 있으면 여기서 합친 뒤 이름을 '체크_반영됨_…'으로 바꿈
  $chkJson = @(Get-ChildItem $base -File -Filter '체크_*.json' -ErrorAction SilentlyContinue | ? { $_.Name -notmatch '반영됨' } | sort LastWriteTime)
  $noCol = $C['NO']; $noRow = @{}; if ($noCol) { for ($r0 = 2; $r0 -le $last; $r0++) { $k0 = "$($ws.Cells($r0,$noCol).Value2)".Trim(); if ($k0) { $noRow[$k0] = $r0 } } }
  foreach ($h0 in $chkCols) {
    $cc = $C[$h0]; if (-not $cc) { continue }
    $rg = $ws.Range($ws.Cells(2,$cc), $ws.Cells($last,$cc))
    try { $rg.Validation.Delete() } catch {}
    $rg.Validation.Add(1, 1, 1, "0", "1") | Out-Null; $rg.Validation.InputTitle = "$h0 체크"; $rg.Validation.InputMessage = "1 = 체크(☑), 0 = 해제(☐)"; $rg.Validation.ErrorMessage = "1(체크) 또는 0(해제)만 입력해 주세요"
    $rg.NumberFormat = '[=1]"☑";"☐"'; $rg.HorizontalAlignment = -4108; $ws.Columns($cc).ColumnWidth = 6; $ws.Cells(1,$cc).HorizontalAlignment = -4108
    $cv = $rg.Value2
    for ($r0 = 1; $r0 -le ($last - 1); $r0++) { $x0 = "$($cv[$r0,1])".Trim(); $n0 = if ($x0 -eq '☑' -or $x0 -eq '1') { 1 } else { 0 }; if ("$($cv[$r0,1])" -ne "$n0") { $ws.Cells($r0 + 1, $cc).Value2 = [double]$n0 } }
  }
  $nJ = 0
  foreach ($jf in $chkJson) {
    $js = Get-Content $jf.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($pp in $js.PSObject.Properties) { $kk = $pp.Name -split '\|'; if ($kk.Count -ne 2) { continue }; $r0 = $noRow[$kk[0]]; $cc = $C[$kk[1]]; if ($r0 -and $cc -and ($chkCols -contains $kk[1])) { $ws.Cells($r0, $cc).Value2 = [double]$(if ([int]$pp.Value) { 1 } else { 0 }); $nJ++ } }
    Rename-Item $jf.FullName ("체크_반영됨_" + (Get-Date -Format 'yyyyMMdd_HHmm') + "_" + $jf.Name.Substring(3)) -ErrorAction SilentlyContinue
  }
  if ($chkJson.Count) { "HTML 체크 파일 $($chkJson.Count)개 → 엑셀에 $($nJ)칸 반영" }

  foreach ($cc in $cTaxA, $cTaxN) { $ws.Range($ws.Cells(2,$cc), $ws.Cells($last,$cc)).ClearContents() | Out-Null }
  $ws.Range($ws.Cells(2,$cTaxA), $ws.Cells($last + 1,$cTaxA)).NumberFormat = "#,##0"
  $ws.Columns($cTaxN).ColumnWidth = 27; $ws.Columns($cTaxN).WrapText = $true   # 일련번호(24자리)는 여러 개면 한 줄에 하나씩
  if ($tot) { $clT = ($ws.Cells(1,$cTaxA).Address($false,$false) -replace '\d',''); $ws.Cells($tot, $cTaxA).Formula = "=SUM(${clT}2:${clT}$last)" }
  $v = $ws.Range($ws.Cells(1,1), $ws.Cells($last,$nc)).Value2
  # 메모에 Replacement = 무상 교체품 → 금액·달러·기초자료달러 0이 정상, 에러 아님 (작업 13)
  $repl = @{}; if ($C['메모']) { for ($r = 2; $r -le $last; $r++) { if ("$($v[$r,$C['메모']])" -match 'replacement') { $repl[$r] = $true } } }
  # MES 메모 '재무팀 요청으로 매출 제외로 수정'이고 금액이 빈 줄(7월 금형 PPAP 발송·8월 Bergen RSM1 불량대체) → 매출이 아니라 회계에 없어도 정상 (2026-11-30)
  $noSale = @{}; if ($C['메모']) { for ($r = 2; $r -le $last; $r++) { if ("$($v[$r,$C['메모']])" -match '매출\s*제외' -and -not [double](Num $v[$r,$C['금액']])) { $noSale[$r] = $true } } }
  # 국내 MES 금액이 빈 행(Replacement 아님) = 불량대체 → 정상 (국내 영업팀 확인 2026-10-30). 전자세금계산서 금액 칸에 '불량대체'
  $bulD = @{}; for ($r = 2; $r -le $last; $r++) { if ("$($v[$r,$C['구분']])".Trim() -eq '국내' -and -not $repl[$r] -and -not (Num $v[$r,$C['금액']])) { $bulD[$r] = $true } }

  # 출고Lot 오기: 어느 자료에도 없고 비슷한 번호가 하나뿐이면 그 번호로 인식(예: DSM2608-AL6 → AL06, 8월 이월 건). MES 칸은 그대로 두고 빨간색
  $allKeys = @(@($line.Keys) + @($acc.Keys) + @($pdf.Keys) | sort -Unique)
  $lots = @{}; $alias = @{}
  for ($r = 2; $r -le $last; $r++) {
    $o = K $v[$r,$C['출고Lot']]; $lots[$r] = $o
    # 번호 앞 작은따옴표(6월 ''DSM2606-AL8TA'), 앞글자 오타(7월 'DSAM2607-SM01', 'SM2607-EM03') → 고쳐서 맞춤 (MES 칸은 그대로, 2026-11-24)
    $oc = ($o -replace "^['`"‘’]+", '').Trim(); if ($oc -match '^DSAM\d') { $oc = $oc -replace '^DSAM', 'DSM' } elseif ($oc -match '^SM\d{4}-') { $oc = 'D' + $oc }
    if ($oc -ne $o) {
      if ($line[$oc] -or $acc[$oc] -or $pdf[$oc]) { $alias[$r] = $o; $lots[$r] = $oc; continue }
      $cz = @($allKeys | ? { (NZ0 $_) -eq (NZ0 $oc) }); if ($cz.Count -eq 1) { $alias[$r] = $o; $lots[$r] = [string]$cz[0]; continue }
    }
    if (-not $o -or $o -notmatch '^(DSM|\d{4}P)' -or $line[$o] -or $acc[$o] -or $pdf[$o]) { continue }
    $cand = @($allKeys | ? { (NZ0 $_) -eq (NZ0 $o) })
    if (-not $cand.Count -and $o -match '^((?:DSM|\d{4}P)[^,\s]*)\s*,') { $o3 = $matches[1]; if ($allKeys -contains $o3) { $cand = @($o3) } }   # 번호 뒤 설명 글 (예: 7월 'DSM2607-AL05, 7월 21일 출하') → 쉼표 앞 번호로 맞춤 (사용자 2026-11-24)
    if (-not $cand.Count -and $o -match '^DSM\d{4}[A-Z]') { $cand = @($allKeys | ? { ($_ -replace '-', '') -eq $o }) }   # 하이픈 빠짐 (예: 1월 DSM2601R01 = DSM2601-R01, 2026-11-24)
    if (-not $cand.Count -and $o -match '^DSM(\d{4})-0*(\d+)TA$') { $o5 = "DSM$($matches[1])-AL$($matches[2])TA"; if ($allKeys -contains $o5) { $cand = @($o5) } }   # Allison TA 번호에 'AL' 빠짐 (6월 DSM2606-03TA = AL3TA, 7월 01TA = AL1TA, 2026-11-24)
    if (-not $cand.Count -and $o -match '^DSM(\d{4})-(\d)AL$') { $o6 = "DSM$($matches[1])-AL0$($matches[2])"; if ($allKeys -contains $o6) { $cand = @($o6) } }   # 'DSM2608-1AL' = AL01 (글자 순서 바뀜)
    if (-not $cand.Count -and $o -match '^DSM25\d{2}-') { $o2 = $o -replace '^DSM25', 'DSM26'; if ($allKeys -contains $o2) { $cand = @($o2) } }   # MES 출고Lot 연도 오타 (예: 6월 DSM2506-JS02 = DSM2606-JS02, 2026-11-24)
    if ($cand.Count -eq 1) { $alias[$r] = $o; $lots[$r] = [string]$cand[0]   # 사용자 확인 완료(12) → 에러 표시 안 함, 행 배경색 그대로
      $bg0 = $ws.Cells($r, $C['출고일']).Interior; if ($bg0.ColorIndex -eq -4142) { $ws.Cells($r, $C['출고Lot']).Interior.ColorIndex = -4142 } else { $ws.Cells($r, $C['출고Lot']).Interior.Color = [int]$bg0.Color } }
  }
  # 신코·코마츠 Lot(DSM…-SK·JS)인데 매출내역서 엑셀에 없음 → 다음 달 이월로 봄 (2026-11-12, 예: 10월 DSM2610-SK02 = 10월 출고·회계에도 없음)
  for ($r = 2; $r -le $last; $r++) { $o = $lots[$r]; if ($o -and -not $pdf[$o] -and -not $skOut[$o] -and ($o -match '^DSM\d{4}-(SK|JS)\d' -or ($o -match '^DSM' -and "$($v[$r,$C['고객사']])" -match '신코|코마츠'))) { $skOut[$o] = $(if ($skFromAcc) { '회계 파일에 없음' } else { '매출내역서 엑셀에 없음' }) } }

  $cBl = $C['BL날짜']; $cInv = $C['인보이스 번호']; $cFx = $C['기초자료환율']; $cUsd = $C['기초자료달러']
  foreach ($cc in $cBl, $cInv, $cFx, $cUsd) { $rg = $ws.Range($ws.Cells(2,$cc), $ws.Cells($last,$cc)); $rg.ClearContents() | Out-Null; $rg.ClearComments() | Out-Null }
  $blRows = @(); $invRows = @(); $cnt = @{ PDF = 0; LINE = 0; DOM = 0; Red = 0; InvRed = 0; Carry = 0 }
  $grp = [ordered]@{}   # 인보이스별 MES 행 (기초자료달러 배분용)
  # Atlas Copco: MES 출고Lot 빈칸인 달이 많음(1~8월) → 원화 전자세금계산서 거래라 그달 Atlas MES 합계 = 회계 Atlas(DSM…-AT) 합계면 정상(참고)으로 봄 (2026-11-24)
  $atRows = @(for ($r = 2; $r -le $last; $r++) { if (-not $lots[$r] -and "$($v[$r,$C['구분']])".Trim() -eq '해외' -and "$($v[$r,$C['고객사']])" -match 'atlas') { $r } })
  $atMes = [double](($atRows | % { [double](Num $v[$_,$C['금액']]) } | measure -Sum).Sum)
  $usedAt = @{}; foreach ($r in 2..$last) { if ($lots[$r] -match '-AT\d') { $usedAt[$lots[$r]] = $true } }
  $atAcc = [double](($accAtlas | ? { -not $usedAt[$_.Inv] } | % { [double]$_.Krw } | measure -Sum).Sum)
  # 회계 Atlas 청구서 중 작년 출고분(작년출고_올해매출.csv, 예: 5월 = 2025-06-11 출고 21,526,400원)은 이번 달 MES에 없음 → 빼고 비교 (2026-11-30)
  $atPrev = 0.0; $atPrevT = ''; $pyF0 = 'C:\ai\매월 매출마감 자료만들기\목록_참고\작년출고_올해매출.csv'
  if (Test-Path $pyF0) { $atPy = @(Import-Csv $pyF0 -Encoding UTF8 | ? { [int]$_.매출월 -eq $closeYM -and $_.거래처 -match 'Atlas|ATLAS|아트라스' }); $atPrev = [double](($atPy | % { [double]$_.매출원화 } | measure -Sum).Sum); $atPrevT = (@($atPy | % { "$($_.출고일) 출고 {0:N0}원" -f [double]$_.매출원화 })) -join ', ' }
  $atOk = $atRows.Count -and ([math]::Abs($atMes - $atAcc) -lt 1 -or ($atPrev -and [math]::Abs($atMes + $atPrev - $atAcc) -lt 1))
  $atNote = if ($atOk -and [math]::Abs($atMes - $atAcc) -ge 1) { " (회계 중 작년 출고분 $atPrevT 포함 → 그만큼 빼면 같음)" } else { '' }
  if ($atRows.Count) { "Atlas 출고Lot 빈칸 $($atRows.Count)줄: MES {0:N0}원 / 회계 Atlas {1:N0}원 → $(if ($atOk) { '같음(정상, 참고)' } else { '다름(에러)' })$atNote" -f $atMes, $atAcc }
  for ($r = 2; $r -le $last; $r++) {
    $lot = $lots[$r]; $kind = "$($v[$r,$C['구분']])".Trim(); $cust = "$($v[$r,$C['고객사']])".Trim()
    $bgI = $ws.Cells($r, $C['출고일']).Interior   # 원래 행 배경(SK05 추가행 주황 등) 유지
    $bgNone = ($bgI.ColorIndex -eq -4142); $bgCol = [int]$bgI.Color
    foreach ($cc in $cBl, $cInv, $cFx, $cUsd) { if ($bgNone) { $ws.Cells($r,$cc).Interior.ColorIndex = -4142 } else { $ws.Cells($r,$cc).Interior.Color = $bgCol } }
    $src = $null
    if ($skOut[$lot]) {   # 신코·코마츠인데 매출내역서 엑셀에 없음(또는 'NN-' 다음 달) → 회계 회색이면 이월
      $a0 = $acc[$lot]; $gray0 = @($accList | ? { $_.Inv -eq $lot -and $_.Gray }).Count -gt 0
      $ws.Cells($r,$cBl).NumberFormat = "@"; $ws.Cells($r,$cBl).Value2 = '이월'; $ws.Cells($r,$cBl).Interior.Color = 15921906; $cnt.Carry++
      $blRows += ,@($r, $cust, $lot, $(if ($a0) { $a0.Bl }), '신코·코마츠 매출내역서', $null, "$($skOut[$lot]) / $(if (-not $a0) { "회계에도 없음 → $nLab 이월 건으로 보임(BL 미발행)" } elseif ($gray0 -or $skOut[$lot] -match '이월') { "회계 면장번호 회색 → $nLab 이월 건" } else { '회계 면장번호가 회색이 아님 → 매출내역서에서 빠졌는지 확인해 주세요' })")
      continue
    }
    if ($pdf[$lot]) { $p = $pdf[$lot]; $src = [pscustomobject]@{ Name = $(if ($p.FromAcc) { '회계 파일(신코·코마츠)' } else { "$($p.File) 매출내역서" }); Bl = $p.BlN; Inv = $lot; Rate = $p.Rate; Fc = $p.Fc } ; $cnt.PDF++ }
    elseif ($kind -eq '해외' -and $atOk -and -not $lot -and $cust -match 'atlas') {
      $ws.Cells($r,$cBl).NumberFormat = "@"; $ws.Cells($r,$cBl).Value2 = '원화(Atlas)'
      if ($r -eq $atRows[0]) { $blRows += ,@($r, $cust, '', $null, '회계 Atlas(전자세금계산서)', $null, $(if ($atNote) { "MES 출고Lot 빈칸 $($atRows.Count)줄이지만 이번 달 Atlas MES 합계 {0:N0}원 + 작년 출고분({2}) = 회계 Atlas 합계 {1:N0}원이라 정상 (참고)" -f $atMes, $atAcc, $atPrevT } else { "MES 출고Lot 빈칸 $($atRows.Count)줄이지만 이번 달 Atlas MES 합계 {0:N0}원 = 회계 Atlas 합계 {1:N0}원이라 정상 (참고)" -f $atMes, $atAcc })) }
      continue
    }
    elseif ($kind -eq '해외') {
      $cnt.LINE++
      if ($line[$lot]) { $l = $line[$lot]; $src = [pscustomobject]@{ Name = "$lineName $($l.Where)"; Bl = $l.Bl; Inv = $lot; Rate = $l.Rate; Fc = $l.Usd } }
    }
    elseif ($kind -eq '국내') {
      # 국내: BL날짜 = 출하일(MES 출고일), 인보이스 번호는 기재하지 않음, 오류 표시 없음
      $d = Num $v[$r,$C['출고일']]; if ($d) { $ws.Cells($r,$cBl).Value2 = $d; $ws.Cells($r,$cBl).NumberFormat = "yyyy-mm-dd" }
      $cnt.DOM++; continue
    } else { continue }

    $a = $acc[$lot]
    $al = if ($alias[$r]) { " / MES 출고Lot 오기: '$($alias[$r])' → '$lot'로 인식" } else { '' }
    # BL날짜
    if ($src -and $src.Bl) { $ws.Cells($r,$cBl).Value2 = [double]$src.Bl; $ws.Cells($r,$cBl).NumberFormat = "yyyy-mm-dd" }
    $why = @(); $blSame = $false
    if (-not $src) { $why += "$($lineName)에 인보이스 없음" } elseif (-not $src.Bl) { $why += "$($src.Name)에 BL날짜 없음" + $(if ($cust -match 'bergen' -and $a -and $a.Bl) { " → Bergen은 원화 고정 거래라 회계 BL날짜·환율을 그대로 씀 (참고)" } else { '' }) }
    if (-not $a) { $why += "회계에 인보이스 없음(기준 없음)" }
    elseif ($src -and $src.Bl -and $a.Bl -and [math]::Floor($src.Bl) -ne [math]::Floor($a.Bl)) {
      # 2026-11-25 사용자: 같은 달 안에서 날짜만 다른 건 에러 아님(참고, 빨간색 안 칠함). 달이 바뀌면 매출 달이 달라지므로 에러
      if ((Get-BlDiff $src.Bl $a.Bl) -eq 'same') { $why += "BL날짜 다름: 기초자료 $(DS $src.Bl) / 회계 $(DS $a.Bl) → 같은 달 안에서 날짜만 달라 매출 달은 같음 (참고)"; $blSame = $true }
      else { $why += "BL날짜 다름: 기초자료 $(DS $src.Bl) / 회계 $(DS $a.Bl) → 매출 달이 달라짐($([DateTime]::FromOADate($src.Bl).Month)월 / $([DateTime]::FromOADate($a.Bl).Month)월). 어느 달 매출인지 확인해 주세요" }
    }
    if ($a -and $a.Bl -ge $nextOA -and -not $src) { $why += "회계 BL일 $(DS $a.Bl) → $nLab 이월 건($($lineName)은 당월 BL분만 있음)" }
    elseif ($a -and $a.Gray -and -not $src) { $why += "회계에서 이월로 표시(원화가 이월 칸에 있음) → $nLab 이월 건($($lineName)은 당월 BL분만 있음)" }   # 2026-11-25
    $carry = $a -and ($a.Bl -ge $nextOA -or $a.Gray) -and -not $src   # 회계 BL일이 다음 달 1일 이후 또는 회계 이월 표시 = 다음 달 이월 → 날짜 대신 '이월', 회색
    if ($carry) { $ws.Cells($r,$cBl).NumberFormat = "@"; $ws.Cells($r,$cBl).Value2 = '이월'; $ws.Cells($r,$cBl).Interior.Color = 15921906; $cnt.Carry++
      $blRows += ,@($r, $cust, $lot, $a.Bl, $lineName, $null, (($why -join ' / ') + $al)) }
    elseif ($why) { if (-not $blSame) { $ws.Cells($r,$cBl).Interior.Color = $RED; $cnt.Red++ }
      $blRows += ,@($r, $cust, $lot, $(if ($a) { $a.Bl }), $(if ($src) { $src.Name } else { $lineName }), $(if ($src) { $src.Bl }), (($why -join ' / ') + $al)) }
    # 인보이스 번호
    if ($src) { $ws.Cells($r,$cInv).NumberFormat = "@"; $ws.Cells($r,$cInv).Value2 = [string]$src.Inv }
    $why2 = @(); if (-not $src) { $why2 += "$($lineName)에 인보이스 없음" }; if (-not $a) { $why2 += "회계에 인보이스 없음(기준 없음)" }
    if ($a -and ($a.Bl -ge $nextOA -or $a.Gray) -and -not $src) { $why2 += "$nLab 이월 건" }
    if ($why2) { $ws.Cells($r,$cInv).Interior.Color = $RED; $cnt.InvRed++
      $invRows += ,@($r, $cust, $lot, $(if ($a) { $a.Inv }), $(if ($src) { $src.Name } else { $lineName }), $(if ($src) { $src.Inv } else { '없음' }), (($why2 -join ' / ') + $al)) }
    if (-not $grp.Contains($lot)) { $grp[$lot] = [pscustomobject]@{ Src = $src; Acc = $a; Cust = $cust; Rows = New-Object System.Collections.ArrayList } }
    [void]$grp[$lot].Rows.Add($r)
  }

  # 기초자료환율·기초자료달러 (인보이스 단위 값 → 달러는 MES 금액 비율로 행에 배분, 합계 = 기초자료 금액)
  $cmpRows = @()
  foreach ($lot in $grp.Keys) {
    $g = $grp[$lot]; $src = $g.Src; $a = $g.Acc; $rows = @($g.Rows)
    $jpy = [bool]$pdf[$lot]; $fmtR = if ($jpy) { "0.0000" } else { "#,##0.00" }
    $krwOnly = $src -and -not $src.Rate -and -not $src.Fc   # Bergen·Atlas: 9월라인 원화 거래
    $why = @()
    if (-not $src) { $why += "$($lineName)에 인보이스 없음 → 기초자료 환율·달러 없음"; if ($a -and ($a.Bl -ge $nextOA -or $a.Gray)) { $why += "$nLab 이월 건" } }
    elseif ($krwOnly) { }
    else {
      foreach ($r in $rows) { $ws.Cells($r,$cFx).Value2 = [double]$src.Rate; $ws.Cells($r,$cFx).NumberFormat = $fmtR }
      $amts = @($rows | % { [double](Num $ws.Cells($_, $C['금액']).Value2) }); $sum = ($amts | measure -Sum).Sum
      $acc2 = 0.0
      $endI = $rows.Count - 1; while ($endI -gt 0 -and -not $amts[$endI]) { $endI-- }   # 단수 차이는 금액 있는 마지막 행이 흡수(Replacement 0원 행은 0)
      for ($i = 0; $i -lt $rows.Count; $i++) {
        $val = if ($i -gt $endI -or ($sum -and -not $amts[$i])) { 0.0 } elseif ($i -eq $endI) { [math]::Round($src.Fc - $acc2, 2) } elseif ($sum) { [math]::Round($src.Fc * $amts[$i] / $sum, 2) } else { 0.0 }
        $acc2 += $val; $ws.Cells($rows[$i],$cUsd).Value2 = $val; $ws.Cells($rows[$i],$cUsd).NumberFormat = "#,##0.00"
      }
      if (-not $a) { $why += "회계에 인보이스 없음(기준 없음)" }
      else {
        $rateNote = $null
        if (-not $a.Rate -or [math]::Abs($a.Rate - $src.Rate) -ge 0.00005) {
          # 2026-11-25: 같은 달 안 BL날짜 차이 + 라인·회계 환율이 각자 BL날짜 매매기준율과 같음 → 날짜 차이 때문이라 에러 아님
          if ($a.Rate -and (Get-BlDiff $src.Bl $a.Bl) -eq 'same' -and (Test-RateOnDate $src.Rate $src.Bl) -and (Test-RateOnDate $a.Rate $a.Bl)) { $rateNote = "환율 다름: 기초자료 $($src.Rate) / 회계 $($a.Rate) → BL날짜가 달라 생긴 차이(둘 다 각자 BL날짜 환율이 맞음)" }
          else { $why += "환율 다름: 기초자료 $($src.Rate) / 회계 $($a.Rate)"; foreach ($r in $rows) { $ws.Cells($r,$cFx).Interior.Color = $RED } }
        }
        # Bergen = 원화 거래, 라인 파일에 외화 없음 → 외화 비교 안 함 (2026-11-24)
        if ((-not $a.Fc -or [math]::Abs($a.Fc - $src.Fc) -gt 0.01) -and -not ("$($a.Cust)" -match 'BERGEN' -and -not $src.Fc)) { $why += "외화금액 다름: 기초자료 {0:N2} / 회계 {1:N2}" -f $src.Fc, $a.Fc; foreach ($r in $rows) { $ws.Cells($r,$cUsd).Interior.Color = $RED } }
        if ($rateNote) { $why += $(if ($why) { $rateNote } else { "$rateNote (참고)" }) }   # 다른 문제가 같이 있으면 '참고'를 붙이지 않음(에러가 참고로 묻히지 않게)
      }
    }
    if (-not $src) { foreach ($r in $rows) { $ws.Cells($r,$cFx).Interior.Color = $RED; $ws.Cells($r,$cUsd).Interior.Color = $RED } }
    if ($why) { $cmpRows += ,@($lot, $g.Cust, $(if ($src) { $src.Name } else { $lineName }), $(if ($src) { $src.Rate }), $(if ($a) { $a.Rate }), $(if ($src) { $src.Fc }), $(if ($a) { $a.Fc }), (($rows | % { "R$_" }) -join ','), ($why -join ' / ')) }
  }
  # Replacement 행: 달러·기초자료달러 0, 달러·기초자료달러·6칸 빨간색 해제(행 배경색으로)
  foreach ($r in @($repl.Keys)) {
    $ws.Cells($r, $C['달러']).Value2 = 0.0; if ($ws.Cells($r, $cUsd).Value2 -ne $null) { $ws.Cells($r, $cUsd).Value2 = 0.0 }
    $bg0 = $ws.Cells($r, $C['출고일']).Interior
    foreach ($cc in @($C['달러'], $cUsd) + @($cats | % { $C[$_] } | ? { $_ })) { if ($bg0.ColorIndex -eq -4142) { $ws.Cells($r, $cc).Interior.ColorIndex = -4142 } else { $ws.Cells($r, $cc).Interior.Color = [int]$bg0.Color } }
  }
  # 불량대체 행: 6칸 빨간색 해제(행 배경색으로)
  foreach ($r in @($bulD.Keys)) {
    $bg0 = $ws.Cells($r, $C['출고일']).Interior
    foreach ($cc in @($cats | % { $C[$_] } | ? { $_ })) { if ($bg0.ColorIndex -eq -4142) { $ws.Cells($r, $cc).Interior.ColorIndex = -4142 } else { $ws.Cells($r, $cc).Interior.Color = [int]$bg0.Color } }
  }
  # 숫자 쉼표 서식 (품번·NO 등 번호 열은 건드리지 않음). 환율은 엔화(50 미만) 소수 4자리, 달러 2자리
  $endR = $last + 1
  foreach ($h in '출고수량', '주조비', '가공비', '단가', '금액', '사형', '자동', '금형 주조', '가공1(2공장)', '가공2(5공장)', '가공3(3공장)') { if ($C[$h]) { $ws.Range($ws.Cells(2,$C[$h]), $ws.Cells($endR,$C[$h])).NumberFormat = "#,##0" } }
  foreach ($h in '환율', '기초자료환율') { $ws.Range($ws.Cells(2,$C[$h]), $ws.Cells($endR,$C[$h])).NumberFormat = "[<50]#,##0.0000;#,##0.00" }
  foreach ($h in '달러', '기초자료달러') { $ws.Range($ws.Cells(2,$C[$h]), $ws.Cells($endR,$C[$h])).NumberFormat = "#,##0.00" }
  foreach ($cc in $cBl, $cInv, $cFx, $cUsd, $C['달러'], $C['환율']) { $ws.Columns($cc).AutoFit() | Out-Null }

  function NewSheet($name, $titles) {
    foreach ($s in @($wb.Worksheets)) { if ($s.Name -eq $name) { $s.Delete() } }
    $n = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $n.Name = $name
    for ($j = 0; $j -lt $titles.Count; $j++) { $n.Cells(1, $j + 1).Value2 = [string]$titles[$j] }
    $h = $n.Range($n.Cells(1,1), $n.Cells(1,$titles.Count)); $h.Font.Bold = $true; $h.Interior.Color = $HEAD
    $n
  }
  function Put($sh, $rowsArr) {
    for ($i = 0; $i -lt $rowsArr.Count; $i++) { for ($j = 0; $j -lt $rowsArr[$i].Count; $j++) {
      $x = $rowsArr[$i][$j]; if ($x -eq $null -or "$x" -eq '') { continue }
      if ($x -is [double] -or $x -is [int]) { $sh.Cells($i + 2, $j + 1).Value2 = [double]$x } else { $sh.Cells($i + 2, $j + 1).NumberFormat = "@"; $sh.Cells($i + 2, $j + 1).Value2 = [string]$x } } }
  }
  # 사유 시트 (실행할 때마다 새로 작성)
  $s1 = NewSheet "BL불일치사유" @('MES 행', '고객사', '인보이스 번호(출고Lot)', '회계 BL날짜(기준)', '기초자료 출처', '기초자료 BL날짜', '사유')
  Put $s1 $blRows
  for ($i = 0; $i -lt $blRows.Count; $i++) { $b = $blRows[$i][3]; $o = $blRows[$i][5]; if (-not $b) { $s1.Cells($i + 2, 4).Interior.Color = $PINK }; if (-not $o -or ($b -and [math]::Floor($o) -ne [math]::Floor($b))) { $s1.Cells($i + 2, 6).Interior.Color = $PINK } }
  $s1.Range("D:D").NumberFormat = "yyyy-mm-dd"; $s1.Range("F:F").NumberFormat = "yyyy-mm-dd"; $s1.Columns("A:G").AutoFit() | Out-Null
  $s2 = NewSheet "인보이스불일치" @('MES 행', '고객사', '출고Lot', '회계 인보이스 번호(기준)', '기초자료 출처', '기초자료 인보이스', '사유')
  Put $s2 $invRows
  for ($i = 0; $i -lt $invRows.Count; $i++) { if (-not $invRows[$i][3]) { $s2.Cells($i + 2, 4).Interior.Color = $PINK }; if ($invRows[$i][5] -eq '없음') { $s2.Cells($i + 2, 6).Interior.Color = $PINK } }
  $s2.Columns("A:G").AutoFit() | Out-Null
  $s3 = NewSheet "기초자료불일치" @('인보이스', '고객사', '기초자료 출처', '기초자료 환율', '회계 환율', '기초자료 달러(엔)', '회계 외화금액', 'MES 행', '사유')
  Put $s3 $cmpRows
  $s3.Range("D:E").NumberFormat = "#,##0.0000"; $s3.Range("F:G").NumberFormat = "#,##0.00"; $s3.Columns("A:I").AutoFit() | Out-Null

  # 9) 면장별합계 하나로: 회계 면장 목록(회색=10월 이월 제외). 신코·코마츠 = PDF 매출내역서, 그 외 = MES(SUMIFS) / MES에 없으면 9월라인 참고
  foreach ($s in @($wb.Worksheets)) { if ($s.Name -in '면장별합계', '면장별합계2', '해외매출') { $s.Delete() } }
  $gs = $wb.Worksheets.Add([Type]::Missing, $ws); $gs.Name = "해외매출"   # 12) 면장별합계 → 해외매출
  $ColL = { param($c) ($ws.Cells(1,$c).Address($false,$false) -replace '\d','') }
  $mesName = "'$sheetName'"; $mjL = & $ColL $C['수출면장 번호']
  $gh = @('수출면장 번호', '인보이스 번호', 'BL날짜', '고객사', '구분', '통화', '환율', '외화금액', '원화금액(회계)', 'MES 행 수', 'MES 출고수량', 'MES 금액') + $cats + @('스크랩(사형)', '스크랩(금형)', '출처 기준처', '에러내용', '매출 종류')
  # 기타매출 종류 (사용자 2026-11-30 정한 규칙): 관세 / 금형·목형·툴링·패턴 / PPAP·샘플·개발품 / 선급검사비 / 기타
  #   면장 없는 줄: 관세 글자 → 관세, 선급·ABS·CCS → 선급검사비, PPAP·샘플·개발 → PPAP·샘플·개발품, 툴링·TOOLING·중자 또는 번호 끝 T·TA → 툴링
  #   면장 있는 줄: '툴링비' 글자 → 기타 / PPAP·샘플 글자 → PPAP·샘플·개발품 / 라인 파일 '툴링비+PPAP' 건인데 MES 짝 없음 → 기타 / 아래 지정 목록
  $etcKind = { param($inv, $mj)
    $u = "$inv".ToUpper(); $m0 = "$mj"; $u0 = $u -replace '\s*\(.*$', ''
    if ($u -match '관세' -or $m0 -match '관세') { '관세' }
    elseif ($u -match '선급|\bABS\b|\bCCS\b' -or $m0 -match '선급') { '선급검사비' }
    elseif ($u -match 'PPAP|SAMPLE|SMPL|샘플|개발') { 'PPAP·샘플·개발품' }
    elseif ($u -match 'TOOL|툴링|금형|목형|패턴|PATTERN|중자' -or $m0 -match 'TOOL|툴링|금형|목형|패턴|중자' -or $u0 -match '-SK\d+-\d+$' -or $u0 -match '(\d(T|TA)|-T\d+|\dT\d+)$') { '금형·목형·툴링·패턴' }
    else { '' } }
  # 사용자가 정한 기타매출 청구서 목록 (C:\ai\매월 매출마감 자료만들기\목록_참고\기타매출_지정.csv: 인보이스,종류,사유,정한날)
  $etcFix = @{}; $etcF = 'C:\ai\매월 매출마감 자료만들기\목록_참고\기타매출_지정.csv'
  #   '매출월' 칸(YYYYMM)이 있으면 그 달에만 적용, 비어 있으면 모든 달 (2026-12-12: 11월 고품 회수 DSM2609-AL05·SM02 = 9월 제품 매출과 같은 번호라 11월에만)
  if (Test-Path $etcF) { foreach ($o0 in @(Import-Csv $etcF -Encoding UTF8)) { $k0 = (("$($o0.인보이스)" -replace '\s*\(.*$', '') -replace '\s', '').ToUpper(); $ym0 = "$($o0.매출월)".Trim(); if ($ym0 -and $ym0 -ne "$closeYM") { continue }; if ($k0) { $etcFix[$k0] = [pscustomobject]@{ Kind = "$($o0.종류)".Trim(); Why = "$($o0.사유)".Trim() } } } }
  $invKey = { param($x) (("$x" -replace '\s*\(.*$', '') -replace '\s', '').ToUpper() }
  for ($j = 0; $j -lt $gh.Count; $j++) { $gs.Cells(1, $j + 1).Value2 = [string]$gh[$j] }
  $mesMj = @{}; for ($r = 2; $r -le $last; $r++) { $m0 = "$($ws.Cells($r,$C['수출면장 번호']).Value2)".Trim(); if ($m0) { $mesMj[$m0]++ } }
  # 면장 한 장에 회계 인보이스가 여럿(5월 DSM2605-AL01·AL1TA 같은 면장)이면 면장으로만 모을 때 두 줄 모두 면장 전체 MES 금액이 붙음
  #   → 그런 면장은 MES '인보이스 번호' 칸까지 맞춰 모음 (2026-12-18, 노빅스 해외 대조에서 찾음: 4~7·9월 '짝 섞임')
  $invL = & $ColL $cInv
  $mjAcc = @{}; foreach ($t0 in @($accList | ? { -not $_.Gray })) { $m1 = "$($t0.Mj)".Trim(); if ($m1) { if (-not $mjAcc[$m1]) { $mjAcc[$m1] = @{} }; $mjAcc[$m1][(& $invKey $t0.Inv)] = 1 } }
  $mesMjInv = @{}; for ($r = 2; $r -le $last; $r++) { $m0 = "$($ws.Cells($r,$C['수출면장 번호']).Value2)".Trim(); if (-not $m0) { continue }; $i0 = & $invKey $ws.Cells($r,$cInv).Value2; if (-not $mesMjInv[$m0]) { $mesMjInv[$m0] = @{} }; if ($i0) { $mesMjInv[$m0][$i0] = 1 + $mesMjInv[$m0][$i0] } }
  $splitMj = @{}; foreach ($m1 in @($mjAcc.Keys)) { if ($mjAcc[$m1].Count -gt 1 -and $mesMjInv[$m1] -and @($mesMjInv[$m1].Keys | ? { $mjAcc[$m1].ContainsKey($_) }).Count) { $splitMj[$m1] = $true } }
  if ($splitMj.Count) { "해외매출: 면장 한 장에 인보이스가 여럿인 곳 $($splitMj.Count)개 → MES는 인보이스 번호까지 맞춰 모음 ($((@($splitMj.Keys | sort)) -join ', '))" }
  $row = 2; $nPdf = 0; $nMes = 0; $nRef = 0; $nRed = 0; $gsNotes = @()
  $okInv = @{}; $okF0 = "$base\확인완료.csv"
  if (Test-Path $okF0) { foreach ($o0 in @(Import-Csv $okF0 -Encoding UTF8)) { if ("$($o0.항목)" -match '^해외' -and "$($o0.거래처)".Trim()) { $okInv["$($o0.거래처)".Trim()] = [pscustomobject]@{ Why = "$($o0.사유)".Trim(); D = "$($o0.확인일)".Trim(); It = "$($o0.항목)".Trim() } } } }
  foreach ($t in @($accList | ? { -not $_.Gray })) {
    $note = @()
    $ik = & $invKey $t.Inv
    $hasMes = if ($splitMj[$t.Mj]) { [bool]$mesMjInv[$t.Mj][$ik] } else { [bool]$mesMj[$t.Mj] }   # 면장에 인보이스가 여럿이면 그 인보이스 MES 줄이 있어야 짝 (2026-12-18)
    $crit = if ($splitMj[$t.Mj]) { ",$mesName!${invL}:${invL},`$B$row" } else { '' }
    $ek = if ($etcFix.ContainsKey($ik)) { $etcFix[$ik].Kind } elseif ($t.Inv -match '툴링') { '기타' } elseif ("$($t.Inv)".ToUpper() -match 'PPAP|SAMPLE|SMPL|샘플|개발') { 'PPAP·샘플·개발품' } else { $null }   # 툴링비 글자인데 면장 있음 → 기타 (사용자 2026-11-30)
    if ($ek -and $etcFix.ContainsKey($ik) -and $etcFix[$ik].Why) { $note += "기타매출로 정함: $($etcFix[$ik].Why)" }
    $gs.Cells($row, 1).NumberFormat = "@"; $gs.Cells($row, 1).Value2 = [string]$t.Mj
    $gs.Cells($row, 2).Value2 = [string]$t.Inv
    if ($t.Bl) { $gs.Cells($row, 3).Value2 = [double]$t.Bl; $gs.Cells($row, 3).NumberFormat = "yyyy-mm-dd" }
    $gs.Cells($row, 4).Value2 = [string]$t.Cust
    $gs.Cells($row, 5).Value2 = [string]$(if ($t.Green) { '전월 출하·당월 선적' } else { '당월 출하·당월 선적' })
    $gs.Cells($row, 6).Value2 = [string]$(if (-not $t.Rate) { 'KRW' } elseif ($t.Rate -lt 50) { 'JPY' } elseif ($t.Cust -match 'BERGEN') { 'KRW(1,350 고정)' } else { 'USD' })
    if ($t.Rate) { $gs.Cells($row, 7).Value2 = [double]$t.Rate }; if ($t.Fc) { $gs.Cells($row, 8).Value2 = [double]$t.Fc }; if ($t.Krw) { $gs.Cells($row, 9).Value2 = [double]$t.Krw }
    $gs.Cells($row, 10).Formula = "=COUNTIFS($mesName!${mjL}:${mjL},`$A$row$crit)"
    $q = 11; foreach ($sc0 in @($C['출고수량'], $C['금액'])) { $sc = & $ColL $sc0; $gs.Cells($row, $q).Formula = "=SUMIFS($mesName!${sc}:${sc},$mesName!${mjL}:${mjL},`$A$row$crit)"; $q++ }
    # 회계 기준 비교 대상 (PDF 또는 9월라인)
    $p = $pdf[$t.Inv]; $l = $line[$t.Inv]
    # 툴링비: 회계는 'DSM2610-24(툴링비)', 라인 파일은 'DSM2610-24' → 뒤 '(툴링비)' 빼고 찾음. 툴링비는 MES 출고가 없는 것이 정상 (2026-11-12, 10월)
    $isTool = $t.Inv -match '툴링'
    if (-not $l -and $t.Inv -match '^(.+?)\s*\(') { $l = $line[$matches[1].Trim()] }   # 'DSM2610-24(툴링비)', 'DSM2602-18 (항공)' → 괄호 앞 번호로 라인 파일 찾음
    # 2026-11-25: 라인 파일 '툴링비+PPAP' 시트에 있는 인보이스(3월 AL1TA·6월 AL5TA = 마감 파일 '툴링비', 6월 T01 = '머큐리 PPAP 샘플')와 인보이스에 'PPAP'가 붙은 건 → 툴링비·샘플이라 MES 출고 없음이 정상
    if (-not $isTool -and (($l -and "$($l.Where)" -match '툴링|PPAP') -or $t.Inv -match 'PPAP')) { $isTool = $true }
    # (2026-11-24) 'TA' 인보이스를 관세로 봤다가 취소: 6월 MES에 TA 번호로 실제 HOUSING CENTER 출고가 있고 회계에 면장번호도 있음 → 일반 인보이스와 같게 처리
    $isTA = $false
    # 인보이스 번호의 연월이 마감월보다 앞(전월 출고분)인데 회계에 녹색 표시만 없는 경우 → 사용자 확인 방식(7월 DSM2606-JS02)대로 전월 출고분으로 봄 (2026-11-24)
    $prevInv = $false; if ($t.Inv -match '^(?:DSM\s*)?(\d{2})(\d{2})' -and [int]$matches[2] -ge 1 -and [int]$matches[2] -le 12) { $prevInv = ([int]$matches[1] * 100 + [int]$matches[2]) -lt ([int]$yy2 * 100 + $mm) }
    $noMes = if ($isTool) { $(if ($t.Inv -match '툴링') { "툴링비라 MES 출고 없음(정상)" } else { "라인 파일 '툴링비+PPAP' 건(툴링비·PPAP 샘플)이라 MES 출고 없음(정상)" }) } elseif ($isTA) { "관세 청구(TA)라 MES 출고 없음(정상)" } elseif ($t.Green) { "MES $mLab 출고에 없음(전월 출고분)" } elseif ($prevInv) { "MES $mLab 출고에 없음 → 인보이스 번호가 전월 이전 번호라 전월 출고분으로 봄(회계 녹색 표시만 없음, 참고)" } else { "MES $mLab 출고에 없음 → 회계는 이번 달 출하(녹색 아님)라 MES 출고 입력이 빠졌는지 확인해 주세요" }   # 2026-11-12
    # 면장은 있는데 라인 파일 '툴링비+PPAP' 건이고 MES 출고와 짝이 없음 → 기타매출 '기타' (사용자 2026-11-30: 3월 AL1TA·6월 AL5TA·T01 같은 샘플)
    if (-not $ek -and $isTool -and -not $hasMes) { $ek = '기타' }
    if ($ek) { $noMes = "기타매출($ek)이라 MES 출고와 짝짓지 않음(정상)" }
    # 회계 원화 0원(무상 견품 등, 4월 DSM2604-AL3TA '무상견품') → 매출이 없으니 MES 짝이 없어도 정상 (2026-11-30)
    $free0 = (-not $ek) -and (-not $hasMes) -and ($t.Krw -eq $null -or [double]$t.Krw -eq 0)
    if ($free0) { $noMes = "회계 원화 0원(무상 견품 등, 매출 없음)이라 MES 출고와 짝이 없어도 정상(참고)" }
    # 회계_고침.csv로 고친 줄 (2026-12-14): 고친 내용을 적고, '매출 아님'(0원)이면 라인 파일과 원화 비교를 안 함
    $fixed0 = [bool]$t.PSObject.Properties['FixNote']; $skipCmp = $fixed0 -and -not [double](Num $t.Krw)
    if ($fixed0) { $note += $t.FixNote; if ($skipCmp) { $free0 = $true; $noMes = "사용자 결정으로 이번 달 매출 아님 → MES 출고와 짝짓지 않음(참고)" } }
    # 신코·코마츠 매출내역서 엑셀 엔화에 소수점(예: 9월 SK03 9,339,379.52엔)이 있어 원화가 몇 원 다르면 → 회계 금액(엔화 반올림)으로 맞춤. 차이는 가장 큰 라인 칸에 넣음 (사용자 2026-11-30)
    $skFix = $null
    if ($p -and -not $p.FromAcc -and $t.Krw) {
      $al0 = @($skAlert | ? { $_.Inv -eq $t.Inv })[0]; $dK = [double]$t.Krw - [double]$p.Krw
      if ($al0 -and [math]::Abs($dK) -ge 0.5 -and [math]::Abs($dK) -le [math]::Max(2, [double]$al0.Rate)) {
        $kMax = @($cats | sort { [double]$p.Split[$_] } -Descending)[0]; $p.Split[$kMax] = [double]$p.Split[$kMax] + $dK; $oldK = [double]$p.Krw; $p.Krw = [double]$t.Krw
        $skFix = "매출내역서 엑셀 엔화가 {0:N2}엔(소수점)이라 원화 {1:N0}원 → 회계 금액 {2:N0}원(엔화 {3:N0}엔)으로 고침, 차이 {4:+#,##0;-#,##0}원은 {5} 칸에 넣음 (참고)" -f $al0.Raw, $oldK, [double]$t.Krw, $al0.Fc, $dK, $kMax
        $note += $skFix
      }
    }
    if ($p -and -not $p.FromAcc) {
      $cmp = [pscustomobject]@{ N = $p.File; Bl = $p.BlN; Rate = $p.Rate; Fc = $p.Fc; Krw = $p.Krw; Mj = $p.Mj }
      $k0 = 13; foreach ($k in $cats) { $vv = [double]$p.Split[$k]; if ($vv) { $gs.Cells($row, $k0).Value2 = $vv }; $k0++ }
      if ($p.Scrap[0]) { $gs.Cells($row, 19).Value2 = [double]$p.Scrap[0] }; if ($p.Scrap[1]) { $gs.Cells($row, 20).Value2 = [double]$p.Scrap[1] }
      $gs.Range($gs.Cells($row,13), $gs.Cells($row,20)).Interior.Color = 15921906
      $gs.Cells($row, 21).Value2 = [string]"$($p.File) 매출내역서(스크랩 별도 칸, 가공은 가공3)"; $nPdf++
      if (-not $hasMes) { $note += $noMes }
    } else {
      $cmp = if ($p) { [pscustomobject]@{ N = '회계 파일(신코·코마츠)'; Bl = $p.BlN; Rate = $p.Rate; Fc = $p.Fc; Krw = $p.Krw; Mj = $p.Mj } } elseif ($l) { [pscustomobject]@{ N = $lineName; Bl = $l.Bl; Rate = $l.Rate; Fc = $l.Usd; Krw = $l.Krw; Mj = $null } } else { $null }
      if ($hasMes) {
        $k0 = 13; foreach ($k in $cats) { $sc = & $ColL $C[$k]; $gs.Cells($row, $k0).Formula = "=SUMIFS($mesName!${sc}:${sc},$mesName!${mjL}:${mjL},`$A$row$crit)"; $k0++ }
        $gs.Cells($row, 21).Value2 = "MES"; $nMes++
      } elseif ($l -and -not $skipCmp) {
        $k0 = 13; foreach ($k in $cats) { if ($l.Split[$k]) { $gs.Cells($row, $k0).Value2 = [double]$l.Split[$k] }; $k0++ }
        $gs.Range($gs.Cells($row,13), $gs.Cells($row,18)).Interior.Color = 10092543; $gs.Cells($row, 21).Value2 = "$($lineName)(참고)"; $nRef++
        $note += $noMes
      } elseif ($free0) { $note += $noMes }
      else { $gs.Range($gs.Cells($row,13), $gs.Cells($row,18)).Interior.Color = $RED; $note += "6칸 분해 자료 없음"; $note += $noMes }
    }
    # 회계와 비교 → 다르면 해당 칸 빨간색
    if ($skipCmp) { }
    elseif (-not $cmp -and $isTA) { $note += "$($lineName)는 관세를 합계로만 적어 인보이스별 비교 안 함(참고)" }
    elseif (-not $cmp) { $note += "$($lineName)에 인보이스 없음(비교 불가)" }
    else {
      # 2026-11-25 사용자: 같은 달 안 BL날짜 차이는 에러 아님 → '≠' 없이 적어 에러 목록에 안 올림(빨간색도 안 칠함). 달이 바뀌면 에러
      $bd = Get-BlDiff $cmp.Bl $t.Bl
      if ($bd -eq 'same') { $note += "BL날짜: $($cmp.N) $(DS $cmp.Bl) / 회계 $(DS $t.Bl) (같은 달 안 날짜 차이)" }
      elseif ($bd) { $gs.Cells($row, 3).Interior.Color = $RED; $note += "BL날짜: $($cmp.N) $(DS $cmp.Bl) ≠ 회계 $(DS $t.Bl) → 매출 달이 달라짐, 어느 달 매출인지 확인" }
      if ($cmp.Mj -and $cmp.Mj -ne $t.Mj) { $gs.Cells($row, 1).Interior.Color = $RED; $note += "면장번호: $($cmp.N) $($cmp.Mj) ≠ 회계 $($t.Mj)" }
      if ($cmp.Rate -and (-not $t.Rate -or [math]::Abs($cmp.Rate - $t.Rate) -ge 0.00005)) {
        if ($t.Rate -and $bd -eq 'same' -and (Test-RateOnDate $cmp.Rate $cmp.Bl) -and (Test-RateOnDate $t.Rate $t.Bl)) { $note += "환율: $($cmp.N) $($cmp.Rate) / 회계 $($t.Rate) (BL날짜가 달라 생긴 차이)" }
        else { $gs.Cells($row, 7).Interior.Color = $RED; $note += "환율: $($cmp.N) $($cmp.Rate) ≠ 회계 $($t.Rate)" }
      }
      if ($cmp.Fc -and (-not $t.Fc -or [math]::Abs($cmp.Fc - $t.Fc) -gt 0.01)) { $gs.Cells($row, 8).Interior.Color = $RED; $note += "외화: {0} {1:N2} ≠ 회계 {2:N2}" -f $cmp.N, $cmp.Fc, $t.Fc }
      if ($cmp.Krw -and (-not $t.Krw -or [math]::Abs($cmp.Krw - $t.Krw) -gt 0.5)) { $gs.Cells($row, 9).Interior.Color = $RED; $note += "원화 금액 다름: {0} 합계 {1:N0}원 / 회계 {2:N0}원 → {3:N0}원 {4}{5}" -f $cmp.N, $cmp.Krw, $t.Krw, [math]::Abs($cmp.Krw - $t.Krw), $(if ($cmp.Krw -lt $t.Krw) { '적음' } else { '많음' }), $(if ($p) { $al0 = @($skAlert | ? { $_.Inv -eq $t.Inv })[0]; if ($al0) { ". 매출내역서 엑셀 엔화가 {0:N2}엔(소수점)이라 원화가 달라짐. 회계 {1:N0}엔이 맞음 → 이번 달에도 국내팀 엑셀 엔화 소수점을 확인해 주세요 (알림)" -f $al0.Raw, $t.Fc } else { ". 회계(엔화×환율)가 맞음 → 매출내역서 항목별 금액(사형·금형·가공·스크랩) 확인 필요" } } else { '' }) }
    }
    # 월 폴더 확인완료.csv에 사용자가 정상이라고 확인한 해외 인보이스(항목 '해외…', 거래처 칸 = 인보이스 번호) → 'MES 출고 없음'은 에러 대신 참고 (2026-11-24, 7월 DSM2606-JS02 = 6월 출고·7월 매출)
    $okI = $okInv[$t.Inv]; if ($okI) { $note = @($note | % { if ($_ -match '입력이 빠졌는지') { "MES $mLab 출고에 없음 → 사용자 확인: $($okI.Why) ($($okI.D))" } else { $_ } }) }
    if ($note | ? { $_ -match '≠|없음\(비교|금액 다름|입력이 빠졌는지' }) { $nRed++; $gsNotes += "  $($t.Inv)`t$($note -join ' / ')" }
    if ($note) { $gs.Cells($row, 22).Value2 = [string]($note -join ' / ') }
    if ($ek) { $gs.Cells($row, 5).Value2 = '기타매출' }
    $gs.Cells($row, 23).Value2 = [string]$(if ($ek) { "기타매출 — $ek" } else { '제품매출' })
    $row++
  }
  # 면장 없는 회계 줄 = 기타매출 (관세·툴링비·중자비·선급비 등, 사용자 2026-11-30). 회색(다음 달 이월)은 빼고 → 이월매출 시트로
  $nEtc = 0; $etcSum = [ordered]@{}
  foreach ($t in @($accEtc | ? { -not $_.Gray })) {
    $note = @(); $ik = & $invKey $t.Inv
    $k1 = if ($etcFix.ContainsKey($ik)) { $etcFix[$ik].Kind } else { & $etcKind $t.Inv $t.Mj }
    if (-not $k1) { $k1 = '기타(종류 확인)' }
    $gs.Cells($row, 1).NumberFormat = "@"; $gs.Cells($row, 1).Value2 = [string]$t.Mj
    $gs.Cells($row, 2).Value2 = [string]$t.Inv
    if ($t.Bl) { $gs.Cells($row, 3).Value2 = [double]$t.Bl; $gs.Cells($row, 3).NumberFormat = "yyyy-mm-dd" }
    $gs.Cells($row, 4).Value2 = [string]$t.Cust
    $gs.Cells($row, 5).Value2 = '기타매출'
    $gs.Cells($row, 6).Value2 = [string]$(if (-not $t.Rate) { 'KRW' } elseif ($t.Rate -lt 50) { 'JPY' } elseif ($t.Cust -match 'BERGEN') { 'KRW(1,350 고정)' } else { 'USD' })
    if ($t.Rate) { $gs.Cells($row, 7).Value2 = [double]$t.Rate }; if ($t.Fc) { $gs.Cells($row, 8).Value2 = [double]$t.Fc }; if ($t.Krw) { $gs.Cells($row, 9).Value2 = [double]$t.Krw }
    # 라인 파일 같은 번호(관세는 '관세' 시트에 있는 것만) → 6칸 참고·원화 비교
    $l = $line[$t.Inv]; if (-not $l -and $k1 -ne '관세' -and $t.Inv -match '^(.+?)\s*\(') { $l = $line[$matches[1].Trim()] }
    if ($l -and $k1 -eq '관세' -and "$($l.Where)" -notmatch '관세') { $l = $null }
    if ($l -and [double](Num $t.Krw)) {
      $k0 = 13; foreach ($k in $cats) { if ($l.Split[$k]) { $gs.Cells($row, $k0).Value2 = [double]$l.Split[$k] }; $k0++ }
      $gs.Range($gs.Cells($row,13), $gs.Cells($row,18)).Interior.Color = 10092543; $gs.Cells($row, 21).Value2 = "회계 파일 (기타매출) · $($lineName) 참고"
      if ($l.Krw -and $t.Krw -and [math]::Abs($l.Krw - $t.Krw) -gt 0.5) { $note += "원화: {0} {1:N0}원 / 회계 {2:N0}원 (참고)" -f $lineName, $l.Krw, $t.Krw }
    } else { $gs.Cells($row, 21).Value2 = '회계 파일 (기타매출)' }
    $note = @("기타매출 — $($k1): 물건 출고가 아니라 MES와 짝짓지 않음(정상)") + $note
    if ($etcFix.ContainsKey($ik) -and $etcFix[$ik].Why) { $note += "기타매출로 정함: $($etcFix[$ik].Why)" }
    if ($t.PSObject.Properties['FixNote']) { $note += $t.FixNote }   # 회계_고침.csv (2026-12-14)
    if ($k1 -eq '기타(종류 확인)') { $note += "회계에 관세·툴링·PPAP·선급 글자가 없어 종류를 정하지 못함 → 어떤 돈인지 알려 주세요 (참고)" }
    $gs.Cells($row, 22).Value2 = [string]($note -join ' / ')
    $gs.Cells($row, 23).Value2 = [string]"기타매출 — $k1"
    $gs.Range($gs.Cells($row,1), $gs.Cells($row,9)).Interior.Color = 15923686   # 연한 하늘색 = 기타매출 줄
    if (-not $etcSum.Contains($k1)) { $etcSum[$k1] = 0.0 }; $etcSum[$k1] += [double]$t.Krw
    $row++; $nEtc++
  }
  if ($nEtc) { "해외매출: 기타매출(면장 없는 회계 줄) $nEtc 줄 — " + ((@($etcSum.Keys | % { '{0} {1:N0}원' -f $_, $etcSum[$_] })) -join ', ') }
  $gs.Cells($row, 1).Value2 = "합계"; $gs.Range($gs.Cells($row,1), $gs.Cells($row,23)).Font.Bold = $true
  foreach ($cc in 9..20) { $cl = ($gs.Cells(1,$cc).Address($false,$false) -replace '\d',''); $gs.Cells($row, $cc).Formula = "=SUM(${cl}2:${cl}$($row-1))" }
  # 합계 줄 설명: 제품매출 + 기타매출(종류별) = 회계 당월(회색 줄 뺌, 아트라스는 국내매출)
  if ($row -gt 2) {
    $kv = $gs.Range($gs.Cells(2,9), $gs.Cells($row - 1, 9)).Value2; $kk = $gs.Range($gs.Cells(2,23), $gs.Cells($row - 1, 23)).Value2; $bySum = [ordered]@{}
    for ($i = 1; $i -le ($row - 2); $i++) { $k = if ($row -eq 3) { "$kk" } else { "$($kk[$i,1])" }; $x = if ($row -eq 3) { $kv } else { $kv[$i,1] }; if (-not $bySum.Contains($k)) { $bySum[$k] = 0.0 }; $bySum[$k] += [double](Num $x) }
    $tot0 = [double](($bySum.Values | measure -Sum).Sum)
    $gs.Cells($row, 22).Value2 = [string](("해외매출 {0:N0}원 = " -f $tot0) + ((@($bySum.Keys | sort { if ($_ -eq '제품매출') { 0 } else { 1 } }, { $_ } | % { '{0} {1:N0}' -f $_, $bySum[$_] })) -join ' + '))
    $gs.Cells($row, 23).Value2 = [string]('기타매출 {0:N0}원' -f ($tot0 - [double]$bySum['제품매출']))
  }
  # 담당 부서 (2026-12-07, 사용자 11/30): 신코·코마츠 = 국내영업(자료는 지금처럼 해외 회계 파일에서 가져옴), 나머지 = 해외영업
  $gs.Cells(1, 24).Value2 = '담당 부서'
  for ($r = 2; $r -lt $row; $r++) { $inv0 = "$($gs.Cells($r, 2).Value2)"; $cu0 = "$($gs.Cells($r, 4).Value2)"; if (-not $inv0 -and -not $cu0) { continue }
    $dp0 = if ($cu0 -match '신코|코마츠|SHINKO|KOMATSU|JS\s*TECH' -or $inv0 -match '-(SK|JS)\d') { '국내영업' } else { '해외영업' }; $gs.Cells($r, 24).Value2 = [string]$dp0 }
  $gs.Range("G2:G$row").NumberFormat = "#,##0.0000"; $gs.Range("H2:H$row").NumberFormat = "#,##0.00"; $gs.Range($gs.Cells(2,9), $gs.Cells($row,20)).NumberFormat = "#,##0"
  $h1 = $gs.Range($gs.Cells(1,1), $gs.Cells(1,24)); $h1.Font.Bold = $true; $h1.Interior.Color = $HEAD; $h1.WrapText = $true
  $gs.Columns(10).Delete() | Out-Null   # 'MES 행 수' 열 삭제 (사용자 지시 11)
  $gs.Range($gs.Cells(1,1), $gs.Cells($row,23)).Columns.AutoFit() | Out-Null
  $gs.Activate() | Out-Null; $xl.ActiveWindow.SplitRow = 1; $xl.ActiveWindow.SplitColumn = 0; $xl.ActiveWindow.FreezePanes = $true

  # 15) 국내매출 시트: MES 국내 출고(신코·코마츠 PDF 건 제외) 고객사별 1줄 + 아마란스 전자세금계산서(매출) 공급가액 비교
  # 2026-12-21: 아마란스 거래처 이름이 '주)대흥쿨러'(앞 괄호 빠짐)라 5·8월 세금계산서를 못 맞춤 → 앞의 '주)'·뒤의 '(주'도 뗌
  $kNorm = { param($x) (("$x" -replace '\(주\)|㈜|（주）|주식회사|\(유\)|^\s*주\)|\(주\s*$|\s', '' -replace '에스앤티', 'SNT' -replace '디엔솔루션즈', 'DN솔루션즈' -replace '아트라스콥코코리아|아트라스콥코', 'ATLASKOREA' -replace '^STX엔진방산$', 'STX엔진제1사업장').ToUpper()) }   # 거래처명 대응표 (일별마감 1~5월 'STX엔진㈜방산' = 6월부터 '제1사업장', MES·세금계산서는 제1사업장, 2026-11-24)
  # 세금계산서: 홈택스 '매출전자세금계산서목록(…).xls'가 있으면 그것(그 달 전체), 없으면 아마란스 acb2050…/세금계산서 파일 (2026-11-12, 10월: 아마란스 파일은 11/3에 뽑아 34매뿐 → 홈택스 52매 사용)
  $taxF = @(Get-ChildItem $base -File | ? { $_.Name -match '매출전자세금계산서목록' -and $_.Extension -match '^\.xls' -and $_.Name -notmatch '^~\$' } | sort LastWriteTime -Descending) | select -First 1
  if (-not $taxF) { $taxF = @(Get-ChildItem $base -File | ? { $_.Name -match '세금계산서|taxData' -and $_.Extension -match '^\.xls' -and $_.Name -notmatch '^~\$' } | sort { if ($_.Name -match "^$mLab") { 0 } else { 1 } }, Name) | select -First 1 }
  $taxLbl = if ($taxF -and $taxF.Name -match '매출전자세금계산서목록') { '홈택스 세금계산서 목록' } else { '아마란스 세금계산서' }
  $tax = @(); $closeYM = $YM   # 마감 월 (작성일 기준으로 이 달만 MES와 비교)
  $toDate = { param($x) if ($x -is [double]) { [DateTime]::FromOADate($x) } else { $p0 = [DateTime]::MinValue; if ([DateTime]::TryParse("$x".Trim(), [ref]$p0)) { $p0 } else { $null } } }
  if ($taxF -and $taxLbl -match '홈택스') {
    # 홈택스 목록: 머리글 줄(작성일자·승인번호·…), '상호'가 두 번(공급자·공급받는자) → '공급받는자사업자등록번호' 뒤의 상호 = 거래처
    $wbT = $xl.Workbooks.Open($taxF.FullName, 0, $true); $sT = $wbT.Worksheets.Item(1); $tn = $sT.UsedRange.Rows.Count; $tc = $sT.UsedRange.Columns.Count; $tv = $sT.Range($sT.Cells(1,1), $sT.Cells($tn,$tc)).Value2
    $th = $null; for ($i = 1; $i -le [math]::Min($tn, 15) -and -not $th; $i++) { $rowTxt = @(1..$tc | % { "$($tv[$i,$_])".Trim() }); if ($rowTxt -contains '작성일자' -and $rowTxt -contains '승인번호') { $th = $i } }
    if (-not $th) { $wbT.Close($false); throw "홈택스 세금계산서 목록 머리글(작성일자·승인번호)을 못 찾음: $($taxF.Name)" }
    $hc = @{}; $cBuyer = $null; $cBiz = $null
    for ($j = 1; $j -le $tc; $j++) { $h = "$($tv[$th,$j])".Trim(); if ($h -eq '공급받는자사업자등록번호') { $cBiz = $j }; if ($h -eq '상호' -and $cBiz -and -not $cBuyer) { $cBuyer = $j }; if ($h -and -not $hc.ContainsKey($h)) { $hc[$h] = $j } }
    for ($i = $th + 1; $i -le $tn; $i++) {
      $nm = "$($tv[$i,$cBuyer])".Trim(); if (-not $nm) { continue }
      $dtW = & $toDate $tv[$i,$hc['작성일자']]; $dtI = & $toDate $tv[$i,$hc['발급일자']]
      $kd = ("$($tv[$i,$hc['전자세금계산서분류']])" + ' ' + "$($tv[$i,$hc['전자세금계산서종류']])").Trim(); $kd = if ($kd -match '수정') { '수정' } else { '일반' }
      $tax += [pscustomobject]@{ Name = $nm; Key = (& $kNorm $nm); Biz = "$($tv[$i,$cBiz])".Trim(); D = $(if ($dtW) { $dtW.ToString('MM-dd') } else { '' }); Kind = $kd
        YM = $(if ($dtW) { $dtW.Year * 100 + $dtW.Month } else { $closeYM }); IssueYM = $(if ($dtI) { $dtI.Year * 100 + $dtI.Month } else { $null }); Issue = $(if ($dtI) { $dtI.ToString('yyyy-MM-dd') } else { '' }); Wrote = $(if ($dtW) { $dtW.ToString('yyyy-MM-dd') } else { '' })
        Item = "$($tv[$i,$hc['품목명']])".Trim(); Serial = ("$($tv[$i,$hc['승인번호']])".Trim() -replace '-', '')
        Sup = [double](Num $tv[$i,$hc['공급가액']]); Vat = [double](Num $tv[$i,$hc['세액']]); Tot = [double](Num $tv[$i,$hc['합계금액']]) }
    }
    $wbT.Close($false)
  } elseif ($taxF) {
    $wbT = $xl.Workbooks.Open($taxF.FullName, 0, $true); $sT = $wbT.Worksheets.Item(1); $tv = $sT.UsedRange.Value2; $tn = $sT.UsedRange.Rows.Count; $tc = $sT.UsedRange.Columns.Count
    $th = $null; for ($i = 1; $i -le [math]::Min($tn, 15) -and -not $th; $i++) { $rowTxt = @(1..$tc | % { "$($tv[$i,$_])".Trim() }); if ($rowTxt -contains '거래처명' -and $rowTxt -contains '공급가액') { $th = $i } }
    if (-not $th) { $wbT.Close($false); throw "세금계산서 파일 머리글(거래처명·공급가액)을 못 찾음: $($taxF.Name)" }
    $tcol = @{}; for ($j = 1; $j -le $tc; $j++) { $h = "$($tv[$th,$j])".Trim(); if ($h -and -not $tcol.ContainsKey($h)) { $tcol[$h] = $j } }
    $bizC = @($tcol.Keys | ? { $_ -match '사업자' })[0]; $serC = @($tcol.Keys | ? { $_ -match '승인번호|일련번호' })[0]
    for ($i = $th + 1; $i -le $tn; $i++) {
      $nm = "$($tv[$i,$tcol['거래처명']])".Trim(); if (-not $nm) { continue }
      if ($tcol['구분'] -and "$($tv[$i,$tcol['구분']])" -notmatch '매출') { continue }   # 매입 제외
      $dtW = & $toDate $tv[$i,$tcol['작성일']]; $dtI = if ($tcol['발급일']) { & $toDate $tv[$i,$tcol['발급일']] } else { $null }
      $dts = if ($dtW) { $dtW.ToString('MM-dd') } else { "$($tv[$i,$tcol['작성일']])".Trim() }
      $tax += [pscustomobject]@{ Name = $nm; Key = (& $kNorm $nm); Biz = $(if ($bizC) { "$($tv[$i,$tcol[$bizC]])".Trim() }); D = $dts; Kind = $(if ($tcol['분류']) { "$($tv[$i,$tcol['분류']])".Trim() })
        YM = $(if ($dtW) { $dtW.Year * 100 + $dtW.Month } else { $closeYM }); IssueYM = $(if ($dtI) { $dtI.Year * 100 + $dtI.Month } else { $null }); Issue = $(if ($dtI) { $dtI.ToString('yyyy-MM-dd') } else { '' }); Wrote = $(if ($dtW) { $dtW.ToString('yyyy-MM-dd') } else { '' })
        Item = $(if ($tcol['대표품목']) { "$($tv[$i,$tcol['대표품목']])".Trim() } else { '' })
        Serial = $(if ($serC) { "$($tv[$i,$tcol[$serC]])".Trim() } else { '' })
        Sup = [double](Num $tv[$i,$tcol['공급가액']]); Vat = $(if ($tcol['세액']) { [double](Num $tv[$i,$tcol['세액']]) } else { 0.0 }); Tot = $(if ($tcol['합계금액']) { [double](Num $tv[$i,$tcol['합계금액']]) } else { 0.0 }) }
    }
    $wbT.Close($false)
  }
  # 일별마감(예: 2609 시트): 9월 출하 / 전월 출하(9월 매출) / 반품·불량(-) / 단가 소급 / 10월 이월(매출 제외) / 불량반출(참고만). 소계 줄(날짜·품번 없음) 제외
  $mNo = $closeYM % 100; $nextNo = $mNo % 12 + 1; $mLab = "$($mNo)월"; $nLab = "$($nextNo)월"
  $pdfCustK = @{}; for ($r = 2; $r -le $last; $r++) { if ($pdf[$lots[$r]]) { $pdfCustK[(& $kNorm $v[$r,$C['고객사']])] = $true } }
  $daily = @(); $dailyBelow = @(); $dSheet = "$($closeYM - 200000)"
  $dPath = "$base\$($yy)년 일별마감list.xlsx"; if (-not (Test-Path $dPath)) { $dPath = "$(@(Get-ChildItem $base -File | ? { $_.Name -match '일별마감' -and $_.Extension -match '^\.xls' -and $_.Name -notmatch '^~\$' })[0].FullName)" }
  if ($dPath -and (Test-Path $dPath)) {
    $wbD = $xl.Workbooks.Open($dPath, 0, $true); $sD = $wbD.Worksheets.Item($dSheet); $dn = $sD.UsedRange.Rows.Count
    # 10월부터 '매출이월여부' 칸(K열, 예: '11월 이월')이 생김 → 머리글로 찾아 읽음 (2026-11-12)
    $dHdr = $sD.Range("A1:T1").Value2; $dCarryC = $null; for ($j = 1; $j -le 20; $j++) { if (("$($dHdr[1,$j])" -replace '\s', '') -eq '매출이월여부') { $dCarryC = $j } }
    # 머리글이 지워진 달(11월 2611 시트: K1 빈칸인데 K열에 '12월이월' 있음, 2026-12-12) → J~T열 중 'N월 이월' 글자가 가장 많은 칸을 매출이월여부 칸으로 봄
    if (-not $dCarryC) { $dScan = $sD.Range("J2:T$dn").Value2; $best = 0; for ($j = 1; $j -le 11; $j++) { $cntJ = 0; for ($i = 1; $i -le $dn - 1; $i++) { if ("$($dScan[$i,$j])" -match '^\s*\d{1,2}월\s*이월') { $cntJ++ } }; if ($cntJ -gt $best) { $best = $cntJ; $dCarryC = $j + 9 } }; if ($dCarryC) { "일별마감 $dSheet 시트: '매출이월여부' 머리글이 없어 'N월 이월' 글자가 있는 $([char](64 + $dCarryC))열($best 줄)을 이월 칸으로 읽음" } }
    $dv = $sD.Range("A1:$(if ($dCarryC -and $dCarryC -gt 9) { $sD.Cells(1,$dCarryC).Address($false,$false) -replace '\d', '' } else { 'I' })$dn").Value2; $dfm = $sD.Range("H1:H$dn").Formula; $wbD.Close($false)
    # 고객사별 하늘색 소계 줄(=SUM(H a:H b)) 범위 = 이번 달 매출(세금계산서와 같음). 소계가 있는 고객사의 범위 밖 줄은 비고가 없어도 이월 (사용자 확인 2026-10-29)
    # 총합계 줄 = 고객사 소계들을 쉼표로 더한 SUM(예: =SUM(H6,H21,…,H629), 1·2월은 끝에 '-1'). 그 아래는 따로 만든 표(출하 대기·이월 메모, 동림 이동현황 등)라 매출 아님 → 읽지 않음
    # (사용자 2026-11-26: "엑셀 밑에 표 만들어진 거면 에러 아님". 예: 7월 부경·벽진, 6월 벽진이 위쪽 줄과 아래 표에 두 번 있어 매출이 두 배로 잡혔음)
    $gtRow = 0; $gtN = 0
    for ($i = 2; $i -le $dn; $i++) { if ("$($dfm[$i,1])" -match '^=SUM\((H\d+(?:,H\d+)+)\)') { $n0 = ($matches[1] -split ',').Count; if ($n0 -ge 8 -and $n0 -gt $gtN) { $gtN = $n0; $gtRow = $i } } }
    if ($gtRow) { "일별마감 $dSheet 시트 총합계 줄: $gtRow 행 (소계 $gtN 개를 더함) → 그 아래 따로 만든 표는 매출에서 뺌" }
    $covD = @{}; $subK = @{}; $subA = @{}   # $subA[소계 줄] = 범위 첫 줄 (거래처 이름)
    # 한 칸 소계 =SUM(H28)도 소계로 봄 (11월 현대트랜시스 30행 = 28행만, 29행은 소계 밖 → 이월, 2026-12-12)
    for ($i = 2; $i -le $dn; $i++) { if ($gtRow -and $i -gt $gtRow) { break }; if ("$($dfm[$i,1])" -match '^=SUM\(H(\d+)(?::H(\d+))?\)$') { $a1 = [int]$matches[1]; $b1 = if ($matches[2]) { [int]$matches[2] } else { $a1 }; $subA[$i] = $a1; for ($k1 = $a1; $k1 -le $b1; $k1++) { $covD[$k1] = $i }; $subK[(& $kNorm $dv[$a1,2])] = $true } }
    for ($i = 2; $i -le $dn; $i++) {
      if ($gtRow -and $i -gt $gtRow) {   # 총합계 줄 아래 표 → 매출 아님 (어느 거래처 줄이 빠졌는지만 기록, 국내매출 참고 문구로)
        $cB = "$($dv[$i,2])".Trim(); $aB = [double](Num $dv[$i,8]); if ($cB -and $aB) { $dailyBelow += [pscustomobject]@{ R = $i; Key = (& $kNorm $cB); A = $aB } }
        continue
      }
      $c0 = "$($dv[$i,2])".Trim(); $d0 = $dv[$i,1]; $pn = "$($dv[$i,4])".Trim()
      # 소계 범위 안인데 업체명·출하일·품번이 빈 금액 줄(예: 10월 현대로템 97행 '24년 코레일 EMU-260 고속전철 78량' 18,100,000원) = 그 소계 거래처의 이번 달 매출 (2026-11-12)
      $inSubNo = (-not $c0) -and $covD[$i] -and -not ($d0 -is [double]) -and [double](Num $dv[$i,8]) -ne 0
      if ($inSubNo) { $c0 = "$($dv[$subA[$covD[$i]],2])".Trim(); if (-not $pn) { $pn = "$($dv[$i,3])".Trim() } }
      # 단가 소급 줄: 출하일 없이 업체·품명·품번·비고 칸에 '소급'이 적힌 금액 줄(합계 식 줄 제외) = 그 위 거래처의 이번 달 단가 소급 매출 (사용자 2026-11-26)
      #   예: 1·2·6월 명화 품번 칸 '단가소급'(업체 칸 빈칸), 5월 업체 칸 '단가 소급', 4월 명화 품명 '1월소급'~'4월소급'(합 110,863,472원 = 4/30 단가 소급 세금계산서), 8월 엘에스엠트론 'Case-Axle소급(6/19~7월)'
      $retroNo = $false
      if (-not ($d0 -is [double]) -and "$($dv[$i,2])|$($dv[$i,3])|$($dv[$i,4])|$($dv[$i,9])" -match '소급' -and [double](Num $dv[$i,8]) -ne 0 -and "$($dfm[$i,1])" -notmatch '^=\+?(SUM|SUBTOTAL)\(|^=\+?H\d+\s*[\+\-]') {
        $cU = if ($c0 -and $c0 -notmatch '소급') { $c0 } else { $u0 = ''; for ($j = $i - 1; $j -ge 2 -and -not $u0; $j--) { $t0 = "$($dv[$j,2])".Trim(); if ($t0 -and $t0 -notmatch '소급') { $u0 = $t0 } }; $u0 }
        if ($cU) { $c0 = $cU; $retroNo = $true; if (-not $pn) { $pn = @(@("$($dv[$i,3])".Trim(), "$($dv[$i,2])".Trim()) | ? { $_ })[0] } }
      }
      # 선급금·선급금공제 줄(품명에 '선급금', 금액 있음, 합계 식 아님) = 출고가 아니라 계약·공제라 그달 세금계산서에 들어감 (2026-12-07)
      #   예: 4월 현대로템 방산 81행 '선급금공제' -27,754,163(업체명 빈칸 → 위 거래처), 5월 72·73행, 6월 63~65행(소계 범위 밖이라 이월로 잡혔음)
      $advNo = "$($dv[$i,3])|$($dv[$i,4])" -match '선급금' -and [double](Num $dv[$i,8]) -ne 0 -and "$($dfm[$i,1])" -notmatch '^=\+?(SUM|SUBTOTAL)\('
      if ($advNo -and -not $c0) { $u0 = ''; for ($j = $i - 1; $j -ge 2 -and -not $u0; $j--) { $u0 = "$($dv[$j,2])".Trim() }; $c0 = $u0 }
      if ($advNo -and -not $pn) { $pn = "$($dv[$i,3])".Trim() }
      if (-not $c0) { continue }
      if (-not $retroNo -and -not $advNo -and -not ($d0 -is [double]) -and -not $pn) { continue }   # 소계 줄
      $k0 = & $kNorm $c0; if ($pdfCustK[$k0]) { continue }       # 신코·코마츠 = 해외매출(PDF 기준)
      $ymD = if ($d0 -is [double]) { $dd = [DateTime]::FromOADate($d0); $dd.Year * 100 + $dd.Month } else { 0 }
      $b0 = "$($dv[$i,9])".Trim(); $q0 = [double](Num $dv[$i,6]); $a0 = [double](Num $dv[$i,8])
      if ($retroNo) { $b0 = (@("단가 소급 줄 '$pn'") + @($(if ($b0) { $b0 }))) -join ' / ' }
      $dKv = if ($dCarryC) { "$($dv[$i,$dCarryC])".Trim() } else { '' }
      $isBd = "$($dv[$i,8])" -match '불량\s*대체'   # 금액 칸에 '불량대체'(또는 '불량 대체') = 매출 아님 → 소계 밖이어도 이월로 보지 않음
      # 출하일 없는 단가 소급 줄은 소계 범위 밖이어도 이월로 보지 않음 (맨 앞에서 'retro')
      $cat = if ($retroNo) { 'retro' }
             elseif ($b0 -match '불량반출') { 'bad' }
             elseif ($b0 -match "^$($nextNo)월\s*이월" -or $dKv -match "^$($nextNo)월\s*이월") { if ($dKv) { $b0 = (@("매출이월여부: $dKv") + @($(if ($b0) { $b0 }))) -join ' / ' }; 'carry' }
             elseif ($isBd) { if ($ymD -eq $closeYM) { 'cur' } elseif ($ymD) { 'prev' } else { 'nodate' } }
             elseif ($advNo) { if (-not $b0) { $b0 = '선급금 줄 = 그달 세금계산서에 들어감(소계 범위 밖이어도 이월 아님)' }; 'cur' }
             elseif ($subK[$k0] -and -not $covD[$i]) { if (-not $b0) { $b0 = '(비고 없음 · 일별마감 소계 범위 밖)' }; 'carry' } elseif ($b0 -match '소급') { 'retro' } elseif ($a0 -lt 0 -or $q0 -lt 0) { 'ret' } elseif ($ymD -eq $closeYM) { 'cur' } elseif ($ymD) { 'prev' } else { 'nodate' }
      # 불량대체: 일별마감 금액 칸(또는 비고)에 '불량대체', 원래 금액은 비고에 적힘 (예: 맥시스 금액 '불량대체' / 비고 9219000) → 매출 아님, MES와 차이 설명용
      $bd0 = if ("$($dv[$i,8])$b0" -match '불량\s*대체') { $n0 = Num ($b0 -replace '[^\d\.]', ''); if ($n0) { [double]$n0 } else { 0.0 } } else { $null }
      # 국내 기타매출 종류 (2026-12-07, 사용자 11/30 결정): 물건 출고가 아닌 매출 줄을 업체·품명·품번·비고 글자로 나눔
      #   매출이월여부(K) 칸은 안 봄(7월 STX '신규패턴'은 제품). '개발'이 먼저(두원 '목형,AL 주조소재(개발품)' = 개발품). 현대트랜시스 비고 '중자가 덜 들어감'은 제품
      $tx0 = "$($dv[$i,2])|$($dv[$i,3])|$($dv[$i,4])|$($dv[$i,9])"
      $ek0 = if ($cat -eq 'retro' -or $tx0 -match '소급') { '단가 소급' }
             elseif ($tx0 -match '개발|샘플|SAMPLE|PPAP') { 'PPAP·샘플·개발품' }
             elseif ($tx0 -match '금형|목형|패턴|툴링|TOOLING|중자\s*(금형|수정)|중자비') { '금형·목형·툴링·패턴' }
             elseif ($tx0 -match '수정품') { '수정품' }
             elseif ($tx0 -match '선급금') { '선급금·선급금 공제' }
             elseif ($inSubNo) { '기타' }
             elseif ($cat -eq 'ret') { '반품·불량환입' }
             else { $null }
      $daily += [pscustomobject]@{ R = $i; Cust = $c0; Key = $k0; YM = $ymD; Cat = $cat; Q = $q0; A = $a0; B = $b0; BD = $bd0; Pn = "$pn".ToUpper(); D0 = $(if ($d0 -is [double]) { [math]::Floor($d0) } else { $null }); Etc = $ek0; Nm = "$($dv[$i,3])".Trim() }
    }
  }
  # 사람이 정한 국내 기타매출 (목록_참고\국내기타_지정.csv: 매출월,거래처,종류,금액,일별마감행,사유,정한날) (2026-12-07)
  #   일별마감행이 있으면 그 줄을 이번 달 매출·그 종류로 (6월 명화 수정품 595·596행 = 소계 밖이지만 6월 세금계산서에 있음)
  #   없으면 금액을 그 거래처 매출에 더함 (6월 LS 불량환입 -2,166,183 = 세금계산서에서 빠짐)
  #   종류 '장부 맞추기용' = 출고·세금계산서 없이 장부에만 있는 금액 (1월 STX 420,000,000 작년 수정분) → 따로 한 줄, 매출·세금계산서 비교에는 안 넣음
  $dEtcF = 'C:\ai\매월 매출마감 자료만들기\목록_참고\국내기타_지정.csv'; $dEtcAdd = @(); $dBook = @()
  if (Test-Path $dEtcF) {
    foreach ($o0 in @(Import-Csv $dEtcF -Encoding UTF8 | ? { "$($_.매출월)".Trim() -eq "$closeYM" })) {
      $why0 = "$($o0.사유)".Trim(); $kd0 = "$($o0.종류)".Trim(); $am0 = [double](Num ("$($o0.금액)" -replace '[,\s원]', ''))
      $rs0 = @("$($o0.일별마감행)" -split '[;,\s]+' | ? { $_ -match '^\d+$' } | % { [int]$_ })
      if ($kd0 -match '장부') { $dBook += [pscustomobject]@{ Cust = "$($o0.거래처)".Trim(); Kind = $kd0; A = $am0; Why = $why0; D = "$($o0.정한날)".Trim() }; continue }
      # 종류 '금액 고침' (2026-12-21 사용자): 영업 일별마감 한 줄 금액이 세금계산서와 몇 원 다를 때 그 줄 금액을 목록의 '금액'으로 봄 (영업 파일은 안 고침)
      #   (1월 현대로템 방산 81행 선급금공제 -9,251,388 → -9,251,387 = 1월 30일 세금계산서 14,092,313원). 줄의 거래처가 목록과 다르면 멈춤
      if ($kd0 -match '금액 고침') {
        $kc0 = & $kNorm $o0.거래처; $hit0 = @($daily | ? { $rs0 -contains $_.R })
        if ($rs0.Count -ne 1 -or $hit0.Count -ne 1) { throw "국내기타_지정.csv: $closeYM '금액 고침'은 일별마감 한 줄만 적음 ($($o0.거래처) $($o0.일별마감행)행, 찾은 줄 $($hit0.Count))" }
        $x = $hit0[0]; if (-not ($x.Key.StartsWith($kc0) -or $kc0.StartsWith($x.Key))) { throw "국내기타_지정.csv: $closeYM 일별마감 $($x.R)행 거래처 '$($x.Cust)'가 목록의 '$($o0.거래처)'와 다름 → 일별마감 줄이 바뀌었는지 확인" }
        $old0 = [double]$x.A; $x.A = $am0; $x.B = (@("금액 고침($("$($o0.정한날)".Trim())): 일별마감 $('{0:N0}' -f $old0)원 → $('{0:N0}' -f $am0)원, $why0") + @($(if ($x.B) { $x.B }))) -join ' / '
        "일별마감 금액 고침: $($o0.거래처) $($x.R)행 $('{0:N0}' -f $old0) → $('{0:N0}' -f $am0)"
        continue
      }
      # 종류 '다음 달 이월' (2026-12-14 사용자): 일별마감에 '이월' 표시 없이 이번 달 소계에 들어 있지만 세금계산서는 다음 달 → 그 줄을 다음 달 이월로
      #   (3월 맥시스 513·514행·영창이엔지 345·346행 = 3월 말 출하, 4월 시트에도 다시 있고 4월 세금계산서·아마란스 4월 매출). 줄의 거래처가 목록과 다르면 멈춤
      if ($kd0 -match '이월') {
        $kc0 = & $kNorm $o0.거래처; $hit0 = @($daily | ? { $rs0 -contains $_.R })
        foreach ($x in $hit0) {
          if (-not ($x.Key.StartsWith($kc0) -or $kc0.StartsWith($x.Key))) { throw "국내기타_지정.csv: $closeYM 일별마감 $($x.R)행 거래처 '$($x.Cust)'가 목록의 '$($o0.거래처)'와 다름 → 일별마감 줄이 바뀌었는지 확인" }
          $x.Cat = 'carry'; $x.B = (@("정함($($o0.정한날)): $why0") + @($(if ($x.B) { $x.B }))) -join ' / '
        }
        if ($hit0.Count -ne $rs0.Count) { throw "국내기타_지정.csv: $closeYM $($o0.거래처) 일별마감 $($o0.일별마감행)행 중 $($hit0.Count)줄만 찾음" }
        continue
      }
      if ($rs0.Count) {
        $hit0 = @($daily | ? { $rs0 -contains $_.R })
        foreach ($x in $hit0) { $x.Cat = 'cur'; $x.Etc = $kd0; $x.B = (@("정함($($o0.정한날)): $why0") + @($(if ($x.B) { $x.B }))) -join ' / ' }
        if ($hit0.Count -ne $rs0.Count) { Write-Warning "국내기타_지정: $closeYM $($o0.거래처) 일별마감 $($o0.일별마감행)행 중 $($hit0.Count)줄만 찾음" }
      } elseif ($am0) { $dEtcAdd += [pscustomobject]@{ Cust = "$($o0.거래처)".Trim(); Key = (& $kNorm $o0.거래처); Kind = $kd0; A = $am0; Why = $why0; D = "$($o0.정한날)".Trim(); G = $null } }
    }
    "국내 기타매출 지정: 이번 달 $(@(Import-Csv $dEtcF -Encoding UTF8 | ? { "$($_.매출월)".Trim() -eq "$closeYM" }).Count)줄 ($dEtcF)"
  }
  # 고객사 묶기: MES · 일별마감 · 세금계산서를 거래처명으로 맞춤(㈜·(주)·주식회사·띄어쓰기 빼고 같으면 → 아니면 앞부분이 같은 곳이 하나뿐일 때)
  $dom = [ordered]@{}
  $newG = { param($name, $key) [pscustomobject]@{ Cust = $name; Key = $key; Rows = (New-Object System.Collections.ArrayList); Tax = (New-Object System.Collections.ArrayList); Day = (New-Object System.Collections.ArrayList) } }
  $findG = { param($key) $h0 = @($dom.Keys | ? { $dom[$_].Key -eq $key }); if (-not $h0.Count -and $key.Length -ge 2) { $h0 = @($dom.Keys | ? { $dom[$_].Key.Length -ge 2 -and ($dom[$_].Key.StartsWith($key) -or $key.StartsWith($dom[$_].Key)) }) }; if ($h0.Count -eq 1) { $h0[0] } else { $null } }
  # 세금계산서 이름과 비슷한 거래처 전부 (똑같은 이름 + 그 이름으로 시작하거나 그 이름에 들어가는 이름) (2026-12-17)
  $candT = { param($key) @($dom.Keys | ? { $k1 = $dom[$_].Key; $k1 -eq $key -or ($key.Length -ge 2 -and $k1.Length -ge 2 -and ($k1.StartsWith($key) -or $key.StartsWith($k1))) }) }
  for ($r = 2; $r -le $last; $r++) {
    if ("$($v[$r,$C['구분']])".Trim() -ne '국내' -or $pdf[$lots[$r]] -or $skOut[$lots[$r]]) { continue }
    $cu = "$($v[$r,$C['고객사']])".Trim(); if (-not $cu) { $cu = '(고객사 없음)' }
    if (-not $dom.Contains($cu)) { $dom[$cu] = & $newG $cu (& $kNorm $cu) }
    [void]$dom[$cu].Rows.Add($r)
  }
  # 국·해외: MES는 해외 출고지만 전자세금계산서 거래 → 세금계산서와 비교, 이번 달 매출 = 회계 원화
  # 아트라스(인보이스 DSM○○○○-AT○○)는 회계 면장 칸이 '-'·빈칸이어도 같음 — 회계(마감자료) 금액이 매출 (사용자 2026-11-30: 1~5월은 '전자세금계산서'를 안 적었음)
  #   거래처 이름은 파일마다 오타가 있어(ATRAS COPCO·ATLASC COPCO·아틀라스 콥코·ATLAS COPCO (한국)) 번호로 알아보고 이름은 'ATLAS KOREA'로 통일
  foreach ($a in @($acc.Values | ? { $_.Mj -match '전자세금계산서' -or $_.Inv -match '^DSM\s*\d{4}-AT\d' } | sort Inv)) {
    $cuA = if ($a.Inv -match '^DSM\s*\d{4}-AT\d') { 'ATLAS KOREA' } else { $a.Cust }
    $gk = "$cuA (국·해외)"
    if (-not $dom.Contains($gk)) { $dom[$gk] = & $newG $gk (& $kNorm $cuA); $dom[$gk] | Add-Member NoteProperty Acc (New-Object System.Collections.ArrayList) }
    [void]$dom[$gk].Acc.Add($a); for ($r = 2; $r -le $last; $r++) { if ($lots[$r] -eq $a.Inv) { [void]$dom[$gk].Rows.Add($r) } }
  }
  # 일별마감 → 고객사: 이름이 하나와만 맞으면 그곳. 여러 곳과 비슷하면(예: 일별마감 '현대로템(주)' ↔ MES '현대로템㈜철차'·'현대로템㈜방산')
  #   다른 곳은 제 이름 줄(현대로템㈜방산)이 따로 있으므로, 일별마감 줄이 아직 없는 곳 하나로 보냄 (2026-11-12, 10월)
  $candG = { param($key) $h0 = @($dom.Keys | ? { $dom[$_].Key -eq $key }); if (-not $h0.Count -and $key.Length -ge 2) { $h0 = @($dom.Keys | ? { $dom[$_].Key.Length -ge 2 -and ($dom[$_].Key.StartsWith($key) -or $key.StartsWith($dom[$_].Key)) }) }; $h0 }
  $dayPend = @()
  foreach ($x in $daily) { $cg = @(& $candG $x.Key); if ($cg.Count -eq 1) { [void]$dom[$cg[0]].Day.Add($x) } elseif ($cg.Count -gt 1) { $dayPend += $x } else { $gk = "일별마감:$($x.Cust)"; if (-not $dom.Contains($gk)) { $dom[$gk] = & $newG $x.Cust $x.Key }; [void]$dom[$gk].Day.Add($x) } }
  foreach ($pg in @($dayPend | group Key)) {
    $cg = @(@(& $candG $pg.Name) | ? { -not $dom[$_].Day.Count })
    $gk = if ($cg.Count -eq 1) { $cg[0] } else { "일별마감:$($pg.Group[0].Cust)" }
    if (-not $dom.Contains($gk)) { $dom[$gk] = & $newG $pg.Group[0].Cust $pg.Name }
    foreach ($x in $pg.Group) { [void]$dom[$gk].Day.Add($x) }
  }
  # 작성일이 마감 월이 아닌 세금계산서는 비교에서 빼고 참고로 (전월 = 전월 매출 정정분, 다음 달 = 다음 달 매출)
  $domNote = @()
  foreach ($t in @($tax | ? { $_.YM -ne $closeYM })) {
    $ym0 = "{0}-{1:00}" -f [math]::Floor($t.YM / 100), ($t.YM % 100)
    $why0 = if ($t.YM -lt $closeYM) { "작성일 $($t.Wrote) = 전월($ym0) 매출 정정분 → 이번 달 비교에서 제외 (참고)" } else { "작성일 $($t.Wrote) = $ym0 매출 → 이번 달 비교에서 제외 (참고)" }
    $domNote += ,@('국내매출', '', $t.Name, "세금계산서 $($t.Wrote) $($t.Kind)", "작성일 $($t.Wrote) / 발급일 $($t.Issue)", ('공급가액 {0:N0} ({1})' -f $t.Sup, $t.Kind), "$taxLbl ($($taxF.Name))", $why0)
  }
  $tax = @($tax | ? { $_.YM -eq $closeYM })
  $taxNon = @(); $taxPend = @()
  foreach ($t in $tax) {
    if ($t.Item -match '외주가공비|고철|AL\s*재|차량\s*매각|임차료') { $taxNon += $t; continue }
    $gk = & $findG $t.Key
    # 이름이 똑같은 거래처가 하나 있어도 그 이름으로 시작하는 다른 거래처가 있으면 금액으로 나눔 (2026-12-17 사용자: 11월 세금계산서 '현대트랜시스(주)' 2장 =
    #   상용 '현대트랜시스㈜' 4,282,731 + 중기 '현대트랜시스㈜중기' 372,321,800 — 이름만 보고 둘 다 상용에 붙여 빨간 칸 2개가 나왔음)
    if ($gk -and @(& $candT $t.Key).Count -gt 1) { $gk = $null }
    if (-not $gk) { $taxPend += $t; continue }
    [void]$dom[$gk].Tax.Add($t)
  }
  # 이름이 여러 고객사와 비슷한 세금계산서(예: '현대로템 주식회사' → 철차·방산, 'STX엔진㈜' → 민수·제1사업장): 같은 이름끼리 모아 금액으로 나눔 (2026-11-12)
  #   ① 모두 합친 금액이 한 곳의 이번 달 매출(일별마감, 없으면 MES 금액)과 같으면 그곳 ② 한 장씩 매출과 같은 곳 ③ 나머지는 매출이 가장 큰 곳
  $saleOf = { param($g0) $dy0 = @($g0.Day | ? { $_.Cat -in 'cur', 'prev', 'ret', 'retro', 'nodate' }); if ($dy0.Count) { [double](($dy0 | measure A -Sum).Sum) } else { [double](($g0.Rows | % { [double](Num $v[$_, $C['금액']]) } | measure -Sum).Sum) } }
  foreach ($pg in @($taxPend | group Key)) {
    $cg = @(& $candT $pg.Name)
    if (-not $cg.Count) { $taxNon += $pg.Group; continue }   # 국내매출·국해외 어디에도 없는 거래처 = 제품 외 매출로 보고 비교 안 함
    # 나눠 가진 거래처들은 세금계산서와 비교할 때 합쳐서 봄 (2026-12-07: 1월 현대로템 방산 '세금계산서 없음' -168,805,714 / 철차 +168,805,715 = 한 장에 같이 들어감)
    if ($cg.Count -gt 1) { foreach ($k1 in $cg) { if (-not $dom[$k1].PSObject.Properties['Joint']) { $dom[$k1] | Add-Member NoteProperty Joint "$($pg.Group[0].Name)" } } }
    $sl = @{}; foreach ($k1 in $cg) { $sl[$k1] = & $saleOf $dom[$k1] }
    $tot1 = [double](($pg.Group | measure Sup -Sum).Sum)
    $one = @($cg | ? { [math]::Abs($sl[$_] - $tot1) -lt 1 })
    if ($one.Count -eq 1) { foreach ($t in $pg.Group) { [void]$dom[$one[0]].Tax.Add($t) }; continue }
    $exN = @($cg | ? { $dom[$_].Key -eq $pg.Name })   # 이름이 똑같은 거래처가 있으면 금액으로 못 정한 나머지는 그곳으로 (2026-12-17)
    $big = if ($exN.Count -eq 1) { $exN[0] } else { @($cg | sort { $sl[$_] } -Descending)[0] }
    foreach ($t in $pg.Group) { $m1 = @($cg | ? { [math]::Abs($sl[$_] - $t.Sup) -lt 1 }); [void]$dom[$(if ($m1.Count -eq 1) { $m1[0] } else { $big })].Tax.Add($t) }
  }

  foreach ($e in $dEtcAdd) { $gk0 = & $findG $e.Key; if ($gk0) { $e.G = $dom[$gk0] } }   # 정한 기타매출 금액 → 거래처 줄
  foreach ($s in @($wb.Worksheets)) { if ($s.Name -eq '국내매출') { $s.Delete() } }
  $ks = $wb.Worksheets.Add([Type]::Missing, $gs); $ks.Name = '국내매출'
  # 2026-12-07: 맨 끝에 제품매출 · 기타매출 · 장부 맞추기용 · 기타매출 내용 (제품매출 + 기타매출 = 이번 달 매출, 세금계산서에만 있는 스크랩 등은 기타매출 칸에만)
  $kh = @('고객사', 'MES 출고수량', 'MES 금액', "일별마감 $mLab 출하 수량", "일별마감 $mLab 출하 금액", '출하 수량 차이(일별마감-MES)', '출하 금액 차이(일별마감-MES)',
          "전월 출하분($mLab 매출)", '반품·불량(-)', '단가 소급', "$nLab 이월(매출 제외)", "$mLab 매출(일별마감)",
          '거래처명(세금계산서)', '작성일', '세금계산서 매수', '공급가액(세금계산서)', '세액', '합계금액', "세금계산서 차이(공급가액-$mLab 매출)") + $cats + @('제품매출', '기타매출', '장부 맞추기용', '기타매출 내용', '출처 기준처', '에러내용')
  $cPr = 20 + $cats.Count; $cEt = $cPr + 1; $cBk = $cPr + 2; $cEx = $cPr + 3
  $etcLine = { param($kind, $xs) $xs = @($xs); $s0 = [double](($xs | measure A -Sum).Sum)
    $det = @($xs | select -First 6 | % { "{0}행{1} {2:N0}원" -f $_.R, $(if ($_.Nm -or $_.Pn) { " '" + (@(@($_.Nm, $_.Pn) | ? { $_ }) -join ' ') + "'" } else { '' }), $_.A })
    "{0} {1:N0}원 (일별마감 {2} 시트 {3}{4})" -f $kind, $s0, $mLab, ($det -join ', '), $(if ($xs.Count -gt 6) { " 외 $($xs.Count - 6)줄" } else { '' }) }
  for ($j = 0; $j -lt $kh.Count; $j++) { $ks.Cells(1, $j + 1).Value2 = [string]$kh[$j] }
  $nK = $kh.Count; $krow = 2; $domShip = @(); $domErr = @(); $domCarry = @(); $taxErr = @(); $jRes = @()
  # 사용자 확인 목록 (월 폴더 '확인완료.csv': 거래처,항목,사유,확인일) — 여기 적힌 거래처의 'MES 출고 없음'은 에러 대신 참고 (2026-11-12)
  $okList = @{}; $okF = "$base\확인완료.csv"
  if (Test-Path $okF) { foreach ($o0 in @(Import-Csv $okF -Encoding UTF8)) { if ("$($o0.항목)" -match 'MES 출고 없음' -and "$($o0.거래처)".Trim()) { $okList[(& $kNorm $o0.거래처)] = [pscustomobject]@{ Why = "$($o0.사유)".Trim(); D = "$($o0.확인일)".Trim() } } }; "사용자 확인 목록: $($okList.Count)곳 ($okF)" }
  # 사용자가 확인한 세금계산서 차이 (확인완료.csv 항목 '세금계산서 차이 -2,166,183'처럼 금액까지) → 차이가 그 금액 그대로면 빨간색 대신 연한 노랑 '확인함' (2026-11-26, 6월 엘에스엠트론 = 단가 소급, 일별마감이 맞음)
  $okTax = @{}; if (Test-Path $okF) { foreach ($o0 in @(Import-Csv $okF -Encoding UTF8)) { if ("$($o0.항목)" -match '세금계산서' -and "$($o0.거래처)".Trim()) { $am0 = $null; if ("$($o0.항목)" -match '(-?[\d,]+)\s*원?\s*$') { $am0 = [double]($matches[1] -replace ',', '') }; $okTax[(& $kNorm $o0.거래처)] = [pscustomobject]@{ Why = "$($o0.사유)".Trim(); D = "$($o0.확인일)".Trim(); Amt = $am0 } } } }
  # 노빅스 MES-영업 1대1 대조 결과 (월 폴더 MES_영업_대조.json, 도구\MES_영업자료_1대1.ps1이 만듦) → MES와 일별마감 출하 차이를 '반품·불량/단가 소급'으로 짐작하지 않고
  #   품목별로 맞대 본 실제 이유(MES 단가 다름·불량대체를 MES가 금액으로·확인 필요)를 거래처마다 적음. 영업 확인(confirm)도 같이 (2026-12-17 사용자)
  $n11 = @{}; $n11Made = ''; $n11Conf = @(); $n11F = "$base\MES_영업_대조.json"
  if (Test-Path -LiteralPath $n11F) {
    try { $n11J = Get-Content -LiteralPath $n11F -Raw -Encoding UTF8 | ConvertFrom-Json; $n11Made = "$($n11J.made)"
      foreach ($c0 in @($n11J.custs)) { if ($c0.name) { $n11["$($c0.name)"] = $c0.b } }; $n11Conf = @($n11J.confirm | ? { $_ })
      "MES-영업 1대1 대조 결과 읽음: $($n11.Count)곳 ($n11Made 만듦)" } catch { "MES-영업 1대1 대조 결과를 못 읽음(짐작 문구로 씀): $($_.Exception.Message)" }
  }
  $n11Lab = [ordered]@{ chkP = 'MES 단가가 계산서(영업) 단가와 다름'; chkB = '불량대체를 MES가 금액으로 넣음·MES 출고 빠짐'; chkQ = '수량이 안 맞거나 한쪽에만 있음(확인 필요)'; mesonly = 'MES에만 있음'; dayonly = '일별마감에만 있음'; other = '그 밖의 차이' }
  $n11Txt = { param($cust, $target)
    $b0 = $n11["$cust"]; if (-not $b0) { return $null }
    $ps = @(); $s0 = 0.0
    foreach ($k0 in $n11Lab.Keys) { $p0 = $b0.PSObject.Properties[$k0]; if ($p0 -and [math]::Abs([double]$p0.Value) -ge 1) { $ps += ("{0} {1:+#,##0;-#,##0}원" -f $n11Lab[$k0], [double]$p0.Value); $s0 += [double]$p0.Value } }
    # 물건 없이 청구한 것(금형비·목형 등, 11월 두원 목형 77,805,000)이 일별마감 출하 줄로 들어가 차이에 섞인 경우 → 그것까지 더해 맞으면 같이 적음
    $pe = $b0.PSObject.Properties['etc']
    if ($null -ne $target -and $pe -and [math]::Abs([double]$pe.Value) -ge 1 -and [math]::Abs($s0 - $target) -ge 1 -and [math]::Abs($s0 + [double]$pe.Value - $target) -lt 1) {
      $ps += ("물건 없이 청구(금형비·목형 등, MES 출고 없음 정상) {0:+#,##0;-#,##0}원" -f [double]$pe.Value); $s0 += [double]$pe.Value }
    $kc = & $kNorm $cust; $cf = @($n11Conf | ? { $k2 = & $kNorm $_.cust; $k2.Length -ge 2 -and $kc.StartsWith($k2) } | % { "영업 확인({0}): {1}" -f $_.date, $_.text })
    [pscustomobject]@{ Parts = $ps; Sum = $s0; Conf = $cf } }
  # 작년 출고 → 올해 매출 목록 (C:\ai\매월 매출마감 자료만들기\목록_참고\작년출고_올해매출.csv, 그쪽 '국내·해외영업 MES매칭 통합' 파일의 MES 매칭에서 뽑음)
  #   이번 달 매출에 들어간 작년 출고분을 출고일과 함께 '정상'으로 적음. 원본(일별마감·회계·MES)은 고치지 않음 (사용자 2026-11-30)
  $pyList = @(); $pyF = 'C:\ai\매월 매출마감 자료만들기\목록_참고\작년출고_올해매출.csv'
  if (Test-Path $pyF) { $pyList = @(Import-Csv $pyF -Encoding UTF8 | ? { [int]$_.매출월 -eq $closeYM } | % { $_ | Add-Member NoteProperty Key $(if ($_.거래처 -match 'Atlas|ATLAS|아트라스') { & $kNorm 'ATLAS KOREA' } else { & $kNorm $_.거래처 }) -PassThru }); "작년 출고분 목록: 이번 달 $($pyList.Count)줄 ($pyF)" }
  $sumCat = { param($xs, $cats0, $f) [double](($xs | ? { $cats0 -contains $_.Cat } | measure $f -Sum).Sum) }
  foreach ($g in @($dom.Values)) {
    $note = @(); $rowsG = @($g.Rows); $tx = @($g.Tax); $dy = @($g.Day); $jt = if ($g.PSObject.Properties['Joint']) { $g.Joint } else { $null }
    # 국내 MES 출고 → 세금계산서 승인번호를 mes 시트 '인보이스 번호' 칸에 (사용자 2026-11-30: 국내영업이 쓰기 편하게, 승인번호)
    #   1장이면 그 번호 / 10일·20일·말일로 끊으면 출고일 다음 작성일 / 같은 날 여러 장이면 대표품목 = MES 품명인 것, 아니면 'N장 중' 후보
    #   일별마감에서 다음 달 이월인 출고(같은 품번·출고일)는 '다음 달 계산서(이월)'. 이번 달 계산서가 없으면 빈칸
    $txM = @($tx | ? { $_.YM -eq $closeYM -and $_.Serial -and $_.Wrote } | sort Wrote)
    if ($rowsG.Count -and $txM.Count -and -not ([bool]$g.PSObject.Properties['Acc']) -and $cInv) {
      $nmK = { param($x) ("$x" -replace '[\s,\.\-\(\)]', '').ToUpper() }
      $dyCarry = @{}; foreach ($x0 in @($dy | ? { $_.Cat -eq 'carry' -and $_.Pn -and $_.D0 })) { $dyCarry["$($x0.Pn)|$($x0.D0)"] = $true }
      foreach ($r0 in $rowsG) {
        $dO = Num $v[$r0, $C['출고일']]; $dS0 = if ($dO) { [DateTime]::FromOADate([double]$dO).ToString('yyyy-MM-dd') } else { '' }
        $pnO = ("$($v[$r0, $C['품번']])").Trim().ToUpper()
        if ($dO -and $dyCarry["$pnO|$([math]::Floor([double]$dO))"]) { $txt = '다음 달 계산서(이월)' }
        else {
          $cand = @($txM | ? { $_.Wrote -ge $dS0 }); if (-not $cand.Count) { $cand = @($txM[-1]) }
          $same = @($cand | ? { $_.Wrote -eq $cand[0].Wrote })
          if ($same.Count -gt 1 -and $C['품명']) { $pnm = & $nmK $v[$r0, $C['품명']]; $hit = @($same | ? { $_.Item -and (& $nmK $_.Item) -eq $pnm }); if ($hit.Count -eq 1) { $same = $hit } }
          $txt = if ($same.Count -eq 1) { "계산서 $($same[0].D) $($same[0].Serial)" } else { "계산서 $($same[0].D) $($same.Count)장 중: " + ((@($same | % Serial)) -join ', ') }
        }
        $ws.Cells($r0, $cInv).NumberFormat = '@'; $ws.Cells($r0, $cInv).Value2 = [string]$txt
      }
    }
    $ks.Cells($krow, 1).Value2 = [string]$g.Cust
    $qty = 0.0; $amt = 0.0
    if ($rowsG.Count) {
      $qty = [double](($rowsG | % { [double](Num $v[$_, $C['출고수량']]) } | measure -Sum).Sum); $amt = [double](($rowsG | % { [double](Num $v[$_, $C['금액']]) } | measure -Sum).Sum)
      $ks.Cells($krow, 2).Value2 = $qty; $ks.Cells($krow, 3).Value2 = $amt
      $k0 = 20; foreach ($k in $cats) { $sv0 = [double](($rowsG | % { [double](Num $v[$_, $C[$k]]) } | measure -Sum).Sum); if ($sv0) { $ks.Cells($krow, $k0).Value2 = $sv0 }; $k0++ }
    }
    # 일별마감 나눠 담기
    $shipQ = [double](($dy | ? { $_.YM -eq $closeYM -and ($_.Cat -eq 'cur' -or $_.Cat -eq 'carry') } | measure Q -Sum).Sum)
    $shipA = [double](($dy | ? { $_.YM -eq $closeYM -and ($_.Cat -eq 'cur' -or $_.Cat -eq 'carry') } | measure A -Sum).Sum)
    $carry9 = [double](($dy | ? { $_.YM -eq $closeYM -and $_.Cat -eq 'carry' } | measure A -Sum).Sum)
    $prevA = & $sumCat $dy @('prev') 'A'; $retA = & $sumCat $dy @('ret') 'A'; $retroA = & $sumCat $dy @('retro') 'A'; $carryA = & $sumCat $dy @('carry') 'A'; $nodA = & $sumCat $dy @('nodate') 'A'
    $saleA = (& $sumCat $dy @('cur') 'A') + $prevA + $retA + $retroA + $nodA
    $hasDay = @($dy | ? { $_.Cat -ne 'bad' }).Count -gt 0
    $blw = @($dailyBelow | ? { $_.Key -eq $g.Key }); if ($blw.Count) { $note += "일별마감 {0} 시트 총합계 줄 아래 따로 만든 표(출하 대기·이월 메모)의 {1}줄 {2:N0}원({3}행)은 매출이 아니라 셈에서 뺌 (참고)" -f $mLab, $blw.Count, [double](($blw | measure A -Sum).Sum), ((@($blw | % R)) -join ', ') }
    if ($hasDay) {
      $ks.Cells($krow, 4).Value2 = $shipQ; $ks.Cells($krow, 5).Value2 = $shipA
      foreach ($pair in @(@(8, $prevA), @(9, $retA), @(10, $retroA), @(11, -$carryA))) { if ($pair[1]) { $ks.Cells($krow, $pair[0]).Value2 = [double]$pair[1] } }
      $ks.Cells($krow, 12).Value2 = $saleA
      if ($nodA) { $note += "일별마감 {1} 시트 {2}행(출하일이 비어 있는 줄) {0:N0}원은 소계에 들어 있어 {1} 매출에 넣음 (참고)" -f $nodA, $mLab, ((@($dy | ? { $_.Cat -eq 'nodate' } | % { "$($_.R)$(if ($_.B) { " '$($_.B)'" })" })) -join ', ') }
      if ($retA) { $note += "반품·불량으로 {0:N0}원 차감됨 (일별마감)" -f [math]::Abs($retA) }
      if ($retroA) { $note += "단가 소급 {0:N0}원 (일별마감)" -f $retroA }
      if ($carryA) { $note += "$nLab 이월 {0:N0}원은 {1} 매출에서 뺌 → 이월매출 시트" -f $carryA, $mLab
        $domCarry += [pscustomobject]@{ Cust = $g.Cust; Q = (& $sumCat $dy @('carry') 'Q'); A = $carryA; Rows = (@($dy | ? { $_.Cat -eq 'carry' } | % R) -join ', '); B = ((@($dy | ? { $_.Cat -eq 'carry' } | % B | select -Unique)) -join ' / '); Mes = (@($rowsG | sort) -join ', ') } }
      $nBad = @($dy | ? { $_.Cat -eq 'bad' }).Count; if ($nBad) { $note += "불량반출 기록 $($nBad)건은 매출이 아니라 참고로만 둠" }
    }
    # 불량대체: MES 금액 빈 줄 / 일별마감 '불량대체' 줄 → 정상
    $bdM = @($rowsG | ? { $bulD[$_] }); $bdD = @($dy | ? { $_.BD -ne $null -and $_.YM -eq $closeYM }); $bdDA = [double](($bdD | measure BD -Sum).Sum)
    if ($bdM.Count) { $note += "MES 금액이 빈 {0}줄(MES {1}행, 수량 {2:N0}개)은 불량대체 → 정상 (국내 영업팀 확인)" -f $bdM.Count, ((@($bdM | sort)) -join ', '), [double](($bdM | % { [double](Num $v[$_, $C['출고수량']]) } | measure -Sum).Sum) }
    if ($bdD.Count) { $note += "일별마감 {0} 시트 {1}행은 불량대체(금액 {2:N0}원) → 매출 아님, 정상" -f $mLab, ((@($bdD | % R)) -join ', '), $bdDA }
    $isKH = [bool]$g.PSObject.Properties['Acc']; $khMiss = 0.0
    if ($isKH) { $saleA = [double](($g.Acc | measure Krw -Sum).Sum); $ks.Cells($krow, 12).Value2 = $saleA
      $mesLots = @($rowsG | % { $lots[$_] }); $khMiss = [double](($g.Acc | ? { $mesLots -notcontains $_.Inv } | measure Krw -Sum).Sum)
      $note += "국·해외: MES는 해외 출고지만 전자세금계산서로 거래 → 회계 원화 {0:N0}원({1})을 {2} 매출로 봄" -f $saleA, ((@($g.Acc | % Inv)) -join ', '), $mLab }
    # 국내 기타매출 (2026-12-07): 일별마감 기타 줄(금형·목형·샘플·소급·반품 등) + 사람이 정한 금액 + 국·해외 세금계산서의 선급검사비(1월 아트라스 1,700,691)
    #   MES 출고 없음으로 확인한 거래처인데 사유가 '외주가공비'면 그 매출도 기타매출(외주가공비) (9월 알멕)
    $ok1 = $okList[$g.Key]
    if ($ok1 -and -not $rowsG.Count -and $ok1.Why -match '외주가공비') { foreach ($x in @($dy | ? { -not $_.Etc -and $_.Cat -in 'cur', 'prev', 'nodate' })) { $x.Etc = '외주가공비' } }
    $etcRows = @($dy | ? { $_.Etc -and $_.Cat -in 'cur', 'prev', 'ret', 'retro', 'nodate' })
    $etcAddG = @($dEtcAdd | ? { [object]::ReferenceEquals($_.G, $g) }); $addA = [double](($etcAddG | measure A -Sum).Sum)
    $khEtc = @(); if ($isKH) { $khEtc = @($tx | ? { $_.Item -match '선급|검사비' }) }; $khEtcA = [double](($khEtc | measure Sup -Sum).Sum)
    if ($addA -or $khEtcA) { $saleA += $addA + $khEtcA; $ks.Cells($krow, 12).Value2 = [double]$saleA }
    $etcTx = @(); foreach ($eg in @($etcRows | group Etc | sort Name)) { $etcTx += & $etcLine $eg.Name $eg.Group }
    foreach ($e in $etcAddG) { $etcTx += "{0} {1:N0}원 (정함 {2}: {3})" -f $e.Kind, $e.A, $e.D, $e.Why; $note += "{0} {1:N0}원을 {2} 매출에 넣음 (정함 {3}: {4}, 참고)" -f $e.Kind, $e.A, $mLab, $e.D, $e.Why }
    if ($khEtc.Count) { $etcTx += "선급검사비 {0:N0}원 (세금계산서 {1}, 물건 출고 아님)" -f $khEtcA, ((@($khEtc | % { "$($_.Wrote) '$($_.Item)'" })) -join ', '); $note += "세금계산서의 선급검사비 {0:N0}원은 물건이 아니라 기타매출로 {1} 매출에 넣음 (참고)" -f $khEtcA, $mLab }
    $etcA = [double](($etcRows | measure A -Sum).Sum) + $addA + $khEtcA
    if ($hasDay -or $isKH) { $ks.Cells($krow, $cPr).Value2 = [double]($saleA - $etcA) }
    if ($etcA) { $ks.Cells($krow, $cEt).Value2 = [double]$etcA }
    if ($etcTx.Count) { $ks.Cells($krow, $cEx).Value2 = [string]('기타매출 — ' + ($etcTx -join ' / ')) }
    $py = @($pyList | ? { $_.Key -eq $g.Key -and [double]$_.매출원화 -ne 0 })
    if ($py.Count) {
      $pyOld = @($py | ? { [int]$_.지난달수 -ge 2 })
      $note += "작년 출고분 {0}건 {1:N0}원이 {2} 매출에 들어 있음 → 정상 ({3}){4} (출처: 국내·해외영업 MES매칭 통합)" -f $py.Count, [double](($py | % { [double]$_.매출원화 } | measure -Sum).Sum), $mLab,
        ((@($py | group 출고일 | sort Name | % { "{0} 출고 {1:N0}원" -f $_.Name, [double](($_.Group | % { [double]$_.매출원화 } | measure -Sum).Sum) })) -join ', '),
        $(if ($pyOld.Count) { " / 그중 두 달 넘게 지난 출고 {0}건 {1:N0}원" -f $pyOld.Count, [double](($pyOld | % { [double]$_.매출원화 } | measure -Sum).Sum) } else { '' }) }
    # ① MES 출고 vs 일별마감 출하 (반품·재출고로 MES 수량·금액이 바뀌었는지)
    if ($rowsG.Count -and $hasDay) {
      $dq = $shipQ - $qty; $da = $shipA - $amt
      if ([math]::Abs($dq) -ge 0.5) { $ks.Cells($krow, 6).Value2 = $dq }; if ([math]::Abs($da) -ge 1) { $ks.Cells($krow, 7).Value2 = $da }
      if ([math]::Abs($dq) -ge 0.5 -or [math]::Abs($da) -ge 1) {
        # 사용자 규칙(2026-10-29): 일별마감이 MES보다 적으면(-) 반품·불량, 많으면(+) 단가 소급으로 봄 → 에러 아님, 출하금액변동으로
        $minus = if ([math]::Abs($da) -ge 1) { $da -lt 0 } else { $dq -lt 0 }
        $estLab = if ($minus) { '반품·불량' } else { '단가 소급' }
        foreach ($cc in 6, 7) { $ks.Cells($krow, $cc).Interior.Color = 10284031 }   # 연한 노랑 = 판단해서 분류한 칸
        if (($bdM.Count -or $bdD.Count) -and [math]::Abs($da + $bdDA) -lt 1) {   # 금액 차이가 불량대체로 다 설명됨(MES 금액 빈 줄은 금액 0이라 수량만 차이)
          $note += $(if ($bdDA) { "MES 출고보다 일별마감 $mLab 출하 금액이 {0:N0}원 적음 = 일별마감 불량대체 금액 → 불량대체(정상)" -f $bdDA }
                     else { "MES 출고와 일별마감 $mLab 출하가 수량만 {0:N0}개 다르고 금액은 같음 → MES 금액이 빈 불량대체 줄 때문(정상)" -f $dq })
        } else {
          $nx = & $n11Txt $g.Cust $da
          if ($nx -and $nx.Parts.Count -and [math]::Abs($nx.Sum - $da) -lt 1) {   # 품목별 대조로 차이가 다 설명됨 (2026-12-17)
            $note += "MES 출고보다 일별마감 $mLab 출하가 {0} (수량 {1:N0}개 / 금액 {2:N0}원) → 품목별로 맞대 본 이유(MES-영업 1대1 대조 {3}): {4}{5}" -f $(if ($minus) { '적음' } else { '많음' }), $dq, $da, $n11Made, ($nx.Parts -join ', '), $(if ($nx.Conf.Count) { ' / ' + ($nx.Conf -join ' / ') } else { '' })
          } else {
            $note += "MES 출고보다 일별마감 $mLab 출하가 {0} (수량 {1:N0}개 / 금액 {2:N0}원) → {3}(으)로 봄 (MES와 일별마감 차이로 판단{4})" -f $(if ($minus) { '적음' } else { '많음' }), $dq, $da, $estLab, $(if ($bdM.Count -or $bdD.Count) { ', 불량대체 포함' } else { '' })
            if ($nx -and $nx.Parts.Count) { $note += "품목별 대조(MES-영업 1대1 {0}) 이유: {1} = {2:N0}원, 차이 {3:N0}원과 {4:N0}원 다름 → 대조 결과가 오래됐으면 노빅스_전체를 다시 돌려 주세요" -f $n11Made, ($nx.Parts -join ', '), $nx.Sum, $da, ($da - $nx.Sum) }
          }
        }
      }
    } elseif ($rowsG.Count -and $daily.Count -and -not $isKH) {
      $ks.Cells($krow, 5).Interior.Color = $RED; $msg = "MES에는 $mLab 출고가 있는데 일별마감에 없음 → 일별마감 누락인지 확인해 주세요"
      $note += $msg; $domErr += ,@('국내매출', "국내매출 R$krow", $g.Cust, '', ('MES 금액 {0:N0}원' -f $amt), '일별마감 없음', "일별마감 $mLab 시트", $msg)
    } elseif ($hasDay -and $shipA) {
      $ok0 = $okList[$g.Key]   # 월 폴더 확인완료.csv에 사용자가 정상이라고 확인한 거래처 (예: 10월 알멕·우림 = 금형비 등 MES 출고 없이 매출)
      if ($ok0) {
        $ks.Cells($krow, 3).Interior.Color = 10284031   # 연한 노랑 = 확인해서 정상으로 둔 칸
        $msg = "{0} 매출은 맞음(일별마감 {1:N0}원, {0} 매출에 반영함). MES 출고는 없지만 정상으로 확인함: {2} (사용자 확인 {3}, 참고)" -f $mLab, $shipA, $ok0.Why, $ok0.D
      } else {
        $ks.Cells($krow, 3).Interior.Color = $RED; $msg = "{0} 매출은 맞음(일별마감 {1:N0}원, {0} 매출에 반영함). 그런데 MES에 출고 입력이 빠져 있음 → MES에 출고를 입력해 주세요" -f $mLab, $shipA
      }
      $note += $msg; $domErr += ,@('국내매출', "국내매출 R$krow", $g.Cust, '', 'MES 없음', ('일별마감 금액 {0:N0}원' -f $shipA), "일별마감 $mLab 시트", $msg)
    }
    # ② 세금계산서 vs 일별마감 매출 → 다르면 '전자세금계산서 금액 오류' 시트 (15)
    $sup = 0.0
    $serAll = ((@($tx | % Serial | ? { $_ } | select -Unique)) -join "`n")
    if ($tx.Count) {
      $ks.Cells($krow, 13).Value2 = [string]((@($tx | % Name | select -Unique)) -join ', ')
      $ks.Cells($krow, 14).NumberFormat = "@"; $ks.Cells($krow, 14).Value2 = [string]((@($tx | % D | select -Unique)) -join ', ')
      $ks.Cells($krow, 15).Value2 = [double]$tx.Count
      $sup = [double](($tx | measure Sup -Sum).Sum); $ks.Cells($krow, 16).Value2 = $sup
      $ks.Cells($krow, 17).Value2 = [double](($tx | measure Vat -Sum).Sum); $ks.Cells($krow, 18).Value2 = [double](($tx | measure Tot -Sum).Sum)
      if (@($tx | ? { $_.Kind -match '수정' }).Count) { $note += "수정세금계산서 포함(원본과 합친 금액)" }
      $late = @($tx | ? { $_.Kind -match '수정' -and $_.IssueYM -and $_.IssueYM -gt $closeYM })
      if ($late.Count) { $note += "다음 달 발급 수정세금계산서 포함(발급일 $((@($late | % Issue | select -Unique)) -join ', '), 작성일 기준 이번 달 반영)" }
      # mes9월 '전자세금계산서 금액'·'세금계산서 일련번호': 작성일이 같은 세금계산서끼리 묶고, MES 행은 출고일 이후 가장 가까운 작성일 묶음에 넣어 MES 금액 비율로 나눔
      if ($rowsG.Count) {
        $bk = @($tx | group Wrote | sort Name | % { [pscustomobject]@{ D = $_.Name; Sup = [double](($_.Group | measure Sup -Sum).Sum); Ser = ((@($_.Group | % Serial | ? { $_ })) -join "`n"); Rows = (New-Object System.Collections.ArrayList) } })
        foreach ($r0 in @($rowsG | sort { [double](Num $v[$_, $C['출고일']]) })) {
          $sd = [double](Num $v[$r0, $C['출고일']]); $sds = if ($sd) { [DateTime]::FromOADate($sd).ToString('yyyy-MM-dd') } else { '' }
          $b1 = @($bk | ? { $_.D -ge $sds })[0]; if (-not $b1) { $b1 = $bk[-1] }; [void]$b1.Rows.Add($r0)
        }
        foreach ($b1 in $bk) {
          $rs1 = @($b1.Rows); if (-not $rs1.Count) { continue }
          $am1 = @($rs1 | % { [double](Num $v[$_, $C['금액']]) }); $s1 = [double](($am1 | measure -Sum).Sum); $acc1 = 0.0
          $okSum = ($hasDay -or $isKH) -and [math]::Abs($sup - $saleA) -lt 1   # (가) 고객사 합계가 세금계산서와 맞으면 행에는 MES 금액 그대로 (사용자 선택 2026-10-29)
          for ($i1 = 0; $i1 -lt $rs1.Count; $i1++) {
            $val1 = if ($okSum) { $am1[$i1] } elseif ($i1 -eq $rs1.Count - 1) { $b1.Sup - $acc1 } elseif ($s1) { [math]::Round($b1.Sup * $am1[$i1] / $s1) } else { 0.0 }
            $acc1 += $val1; $ws.Cells($rs1[$i1], $cTaxA).Value2 = [double]$val1
            if ($b1.Ser) { $ws.Cells($rs1[$i1], $cTaxN).NumberFormat = "@"; $ws.Cells($rs1[$i1], $cTaxN).Value2 = [string]$b1.Ser }
          }
        }
      }
      if ($jt) { }   # 같은 세금계산서 이름을 나눠 가진 거래처(현대로템 철차·방산 등)는 표를 다 만든 뒤 합쳐서 비교 (2026-12-07)
      elseif ($hasDay -or $isKH) {
        $td = $sup - $saleA; if ([math]::Abs($td) -ge 1) { $ks.Cells($krow, 19).Value2 = $td
          $okT = $okTax[$g.Key]; $isOkT = [bool]($okT -and ($okT.Amt -eq $null -or [math]::Abs($okT.Amt - $td) -lt 1))
          $msg = "세금계산서 공급가액 {0:N0}원이 {1} 매출(일별마감) {2:N0}원과 {3:N0}원 다름 → " -f $sup, $mLab, $saleA, $td
          if ($isOkT) { $ks.Cells($krow, 19).Interior.Color = 10284031; $msg += "확인함: {0} (사용자 확인 {1}, 참고)" -f $okT.Why, $okT.D }
          else { $ks.Cells($krow, 19).Interior.Color = $RED; $msg += "계산서 금액 확인(수정세금계산서 필요 여부)" }
          $note += "$msg (전자세금계산서 금액 오류 시트)"; $taxErr += [pscustomobject]@{ Cust = $g.Cust; Sale = $saleA; Mes = $amt; Sup = $sup; Diff = $td; N = $tx.Count; D = ((@($tx | % D | select -Unique)) -join ', '); Ser = $serAll; Why = $msg; Ok = $isOkT } }
      } else { $ks.Cells($krow, 12).Interior.Color = $RED; $msg = "세금계산서는 있는데 일별마감 $mLab 매출에 없음 → 거래처명이 다르거나 전월분인지 확인해 주세요"
        $note += "$msg (전자세금계산서 금액 오류 시트)"; $taxErr += [pscustomobject]@{ Cust = $g.Cust; Sale = $null; Mes = $amt; Sup = $sup; Diff = $sup; N = $tx.Count; D = ((@($tx | % D | select -Unique)) -join ', '); Ser = $serAll; Why = $msg } }
    } elseif ($taxF -and -not $jt -and ($hasDay -or $isKH) -and [math]::Abs($saleA) -ge 1) {
      $ks.Cells($krow, 16).Interior.Color = $RED; $msg = "{0} 매출(일별마감) {1:N0}원이 있는데 세금계산서 없음 → 발행 전·거래처명 확인해 주세요" -f $mLab, $saleA
      $note += "$msg (전자세금계산서 금액 오류 시트)"; $taxErr += [pscustomobject]@{ Cust = $g.Cust; Sale = $saleA; Mes = $amt; Sup = $null; Diff = -$saleA; N = 0; D = ''; Ser = ''; Why = $msg }
    }
    if ($jt) { $jRes += [pscustomobject]@{ J = $jt; Cust = $g.Cust; Row = $krow; Sale = $(if ($hasDay -or $isKH) { [double]$saleA } else { 0.0 }); Sup = [double]$sup; Mes = [double]$amt; N = $tx.Count; D = ((@($tx | % D | select -Unique)) -join ', '); Ser = $serAll } }
    # ③ 출하기준 금액변동: MES 출하 기준(이월분 제외) vs 확정 매출(세금계산서, 없으면 일별마감)
    $fix = if ($tx.Count) { $sup } elseif ($hasDay -or $isKH) { $saleA } else { $null }
    if ($fix -ne $null -and $rowsG.Count) {
      $baseA = $amt - $carry9; $chg = $fix - $baseA
      if ([math]::Abs($chg) -ge 1) {
        $other = $chg - ($prevA + $retA + $retroA + $nodA + $khMiss - $bdDA + $addA + $khEtcA)
        $parts = @(); if ($prevA) { $parts += "전월 출하분 +{0:N0}" -f $prevA }; if ($retA) { $parts += "반품·불량 {0:N0}" -f $retA }; if ($retroA) { $parts += "단가 소급 {0:+#,##0;-#,##0}" -f $retroA }; if ($nodA) { $parts += "출하일 없는 줄 +{0:N0}" -f $nodA }
        if ($bdDA) { $parts += "불량대체(정상) -{0:N0}" -f $bdDA }
        if ($khMiss) { $parts += "MES {0} 출고에 없는 회계 건 +{1:N0}" -f $mLab, $khMiss }
        if ($addA -or $khEtcA) { $parts += "기타매출(정한 금액·선급검사비) {0:+#,##0;-#,##0}" -f ($addA + $khEtcA) }
        if ([math]::Abs($other) -ge 1) {
          $nx = & $n11Txt $g.Cust $other
          if ($nx -and $nx.Parts.Count -and [math]::Abs($nx.Sum - $other) -lt 1) { $parts += $nx.Parts }   # 품목별 대조 이유 (2026-12-17)
          else { $parts += "{0}(MES와 일별마감 차이로 판단) {1:+#,##0;-#,##0}" -f $(if ($other -lt 0) { '반품·불량' } else { '단가 소급' }), $other }
        }
        $domShip += ,@('출하기준 금액변동', '국내', $(if ($tx.Count) { "세금계산서 $($tx.Count)매" } else { '일별마감' }), $g.Cust, 'KRW', ((@($rowsG | sort)) -join ', '), $qty, $baseA, $fix, $chg, $null, $null, $null, $null, $(if ($baseA) { '{0:+0.00;-0.00}%' -f ($chg / $baseA * 100) } else { '' }),
          $(if ($tx.Count) { $taxLbl } else { "일별마감 $mLab 시트" }), ("MES 출하 기준(이월분 제외) → 확정 매출 차이: " + ($parts -join ' / ')))
      }
    }
    $ks.Cells($krow, $nK - 1).Value2 = [string]((@('MES') + @($(if ($hasDay) { '일별마감' })) + @($(if ($tx.Count) { '세금계산서' }))) -join ' + ')
    if ($note) { $ks.Cells($krow, $nK).Value2 = [string]($note -join ' / ') }
    $krow++
  }
  # 같은 세금계산서를 나눠 가진 거래처(현대로템 철차·방산, STX 민수·제1사업장)는 합쳐서 세금계산서와 비교 (2026-12-07)
  #   합치면 같음 → 각 줄 차이는 연한 노랑 + 참고 / 합쳐도 다름 → 에러 1줄(합친 이름)
  # 조사는 이름 끝 글자 받침에 맞춤 (2026-12-21 사용자: '현대로템㈜방산가' → '방산이'). 끝이 한글이 아니면(㈜·괄호·영문) 그 앞 한글로 봄
  function Get-JosaKo([string]$w, [string]$noBat, [string]$bat) { for ($ji = $w.Length - 1; $ji -ge 0; $ji--) { $jc = [int][char]$w[$ji]; if ($jc -eq 0x3231) { return $noBat }; if ($jc -ge 0xAC00 -and $jc -le 0xD7A3) { if ((($jc - 0xAC00) % 28) -ne 0) { return $bat } else { return $noBat } } }; $noBat }
  foreach ($jg in @($jRes | group J)) {
    $ms = @($jg.Group); if (-not @($ms | ? { $_.Sale -or $_.Sup }).Count) { continue }
    $sS = [double](($ms | measure Sale -Sum).Sum); $sT = [double](($ms | measure Sup -Sum).Sum); $dJ = $sT - $sS; $nmJ = (@($ms | % Cust)) -join ' + '; $okJ = [math]::Abs($dJ) -le 1.5   # 1원 = 끝자리 단수 차이(1월 현대로템, 2026-12-07)
    $tnJ = "'$($jg.Name)'" + (Get-JosaKo "$($jg.Name)" '를' '을'); $nmJ2 = $nmJ + (Get-JosaKo $nmJ '가' '이')
    $msgJ = if ([math]::Abs($dJ) -ge 1 -and $okJ) { "세금계산서 {0} {1} 나눠 가짐 → 합치면 공급가액 {2:N0}원, {3} 매출 {4:N0}원과 {5:N0}원 차이 = 원 단위 끝자리(단수) 차이 → 정상 (참고)" -f $tnJ, $nmJ2, $sT, $mLab, $sS, $dJ }
            elseif ([math]::Abs($dJ) -lt 1) { "세금계산서 {0} {1} 나눠 가짐 → 합치면 {2} 매출 {3:N0}원 = 공급가액 {4:N0}원으로 같음 → 정상 (한 장에 같이 들어간 세금계산서, 참고)" -f $tnJ, $nmJ2, $mLab, $sS, $sT }
            else { "세금계산서 {0} {1} 나눠 가짐 → 합쳐도 공급가액 {2:N0}원이 {3} 매출 {4:N0}원과 {5:N0}원 다름 → 계산서 금액 확인(수정세금계산서 필요 여부) (전자세금계산서 금액 오류 시트)" -f $tnJ, $nmJ2, $sT, $mLab, $sS, $dJ }
    foreach ($m in $ms) {
      $d1 = $m.Sup - $m.Sale
      if ([math]::Abs($d1) -ge 1) { $ks.Cells($m.Row, 19).Value2 = [double]$d1; $ks.Cells($m.Row, 19).Interior.Color = $(if ($okJ) { 10284031 } else { $RED }) }
      $old0 = "$($ks.Cells($m.Row, $nK).Value2)"; $ks.Cells($m.Row, $nK).Value2 = [string]((@($(if ($old0) { $old0 })) + @($msgJ)) -join ' / ')
    }
    if (-not $okJ) { $taxErr += [pscustomobject]@{ Cust = "$nmJ (합쳐 비교)"; Sale = $sS; Mes = [double](($ms | measure Mes -Sum).Sum); Sup = $sT; Diff = $dJ; N = [int](($ms | measure N -Sum).Sum); D = ((@($ms | % D | ? { $_ } | select -Unique)) -join ', '); Ser = ((@($ms | % Ser | ? { $_ } | select -Unique)) -join "`n"); Why = $msgJ } }
    "세금계산서 합쳐 비교: $nmJ → 차이 $('{0:N0}' -f $dJ)"
  }
  # 맨 아래 따로 (2026-12-07): 세금계산서에만 있는 기타매출(스크랩·외주가공비 등) · 거래처를 못 찾은 정한 금액 · 장부 맞추기용
  #   '매출(일별마감)'·세금계산서 칸은 비워 둠(지금까지의 합계·비교는 그대로) → 기타매출 / 장부 맞추기용 칸에만 금액
  $etcKindT = { param($it) if ($it -match '고철|AL\s*재|스크랩') { '스크랩(고철·AL재)' } elseif ($it -match '외주가공') { '외주가공비' } elseif ($it -match '차량') { '차량 매각' } elseif ($it -match '임차료') { '임차료' } elseif ($it -match '선급|검사비') { '선급검사비' } elseif ($it -match '금형|목형') { '금형·목형·툴링·패턴' } else { '기타(종류 확인)' } }
  $xRow0 = $krow
  foreach ($tg in @($taxNon | group Name | sort Name)) {
    $ts0 = @($tg.Group | sort Wrote); $sup0 = [double](($ts0 | measure Sup -Sum).Sum)
    $kd = @($ts0 | group { & $etcKindT $_.Item } | % { "{0} {1:N0}원" -f $_.Name, [double](($_.Group | measure Sup -Sum).Sum) })
    $det = @($ts0 | select -First 5 | % { "{0} '{1}' {2:N0}원 승인번호 {3}" -f $_.Wrote, $_.Item, $_.Sup, $_.Serial })
    $ks.Cells($krow, 1).Value2 = [string]$tg.Name; $ks.Cells($krow, $cEt).Value2 = [double]$sup0
    $ks.Cells($krow, $cEx).Value2 = [string]("기타매출 — {0} (세금계산서 {1}매: {2}{3})" -f ($kd -join ', '), $ts0.Count, ($det -join ', '), $(if ($ts0.Count -gt 5) { " 외 $($ts0.Count - 5)매" } else { '' }))
    $ks.Cells($krow, $nK - 1).Value2 = '세금계산서'
    $ks.Cells($krow, $nK).Value2 = '세금계산서에만 있는 매출(물건 출고가 아님) → 기타매출. MES·일별마감과 짝짓지 않음 (참고)'
    $krow++
  }
  foreach ($e in @($dEtcAdd | ? { -not $_.G })) {
    $ks.Cells($krow, 1).Value2 = [string]$e.Cust; $ks.Cells($krow, $cEt).Value2 = [double]$e.A
    $ks.Cells($krow, $cEx).Value2 = [string]("기타매출 — {0} {1:N0}원 (정함 {2}: {3})" -f $e.Kind, $e.A, $e.D, $e.Why)
    $ks.Cells($krow, $nK - 1).Value2 = '국내기타_지정'; $ks.Cells($krow, $nK).Value2 = '정한 기타매출인데 이 거래처를 국내매출 표에서 못 찾아 따로 적음 → 거래처 이름 확인 (참고)'
    $krow++
  }
  foreach ($b in $dBook) {
    $ks.Cells($krow, 1).Value2 = [string]"$($b.Cust) (장부 맞추기용)"; $ks.Cells($krow, $cBk).Value2 = [double]$b.A
    $ks.Cells($krow, $cEx).Value2 = [string]("장부 맞추기용 {0:N0}원 — {1} (정함 {2})" -f $b.A, $b.Why, $b.D)
    $ks.Cells($krow, $nK - 1).Value2 = '장부'; $ks.Cells($krow, $nK).Value2 = '출고·세금계산서 없이 장부에만 있는 금액 → 매출·세금계산서 비교에는 넣지 않고, 장부와 맞출 때만 씀 (참고)'
    $krow++
  }
  if ($krow -gt $xRow0) { $ks.Range($ks.Cells($xRow0, 1), $ks.Cells($krow - 1, $nK)).Interior.Color = 15923686; "국내매출: 기타매출·장부 맞추기용 줄 $($krow - $xRow0)개 (맨 아래)" }   # 연한 하늘색 줄
  $ks.Cells($krow, 1).Value2 = "합계"; $ks.Range($ks.Cells($krow,1), $ks.Cells($krow,$nK)).Font.Bold = $true
  foreach ($cc in @(2..12) + @(15..$cBk)) { $cl = ($ks.Cells(1,$cc).Address($false,$false) -replace '\d',''); $ks.Cells($krow, $cc).Formula = "=SUM(${cl}2:${cl}$($krow-1))" }
  $ks.Range($ks.Cells(2,2), $ks.Cells($krow,$cBk)).NumberFormat = "#,##0"
  $h1 = $ks.Range($ks.Cells(1,1), $ks.Cells(1,$nK)); $h1.Font.Bold = $true; $h1.Interior.Color = $HEAD; $h1.WrapText = $true; $ks.Rows(1).RowHeight = 45
  for ($cc = 1; $cc -lt $nK; $cc++) { $ks.Columns($cc).ColumnWidth = 13 }; $ks.Columns(1).ColumnWidth = 22; $ks.Columns(13).ColumnWidth = 20; $ks.Columns($nK - 1).ColumnWidth = 22
  $ks.Columns($nK).ColumnWidth = 70; $ks.Columns($nK).WrapText = $true; $ks.Columns($cEx).ColumnWidth = 60; $ks.Columns($cEx).WrapText = $true
  $ks.Activate() | Out-Null; $xl.ActiveWindow.SplitRow = 1; $xl.ActiveWindow.SplitColumn = 1; $xl.ActiveWindow.FreezePanes = $true
  $nDom = $krow - 2
  foreach ($r in @($bulD.Keys)) { $ws.Cells($r, $cTaxA).NumberFormat = "@"; $ws.Cells($r, $cTaxA).Value2 = '불량대체' }   # MES 금액 빈 행 = 불량대체(정상)

  # 15) '전자세금계산서 금액 오류' 시트: 국내매출(9월 매출) ≠ 세금계산서 공급가액, 또는 한쪽에만 있는 고객사
  $tsName = '전자세금계산서 금액 오류'
  foreach ($s in @($wb.Worksheets)) { if ($s.Name -eq $tsName) { $s.Delete() } }
  $ts = $wb.Worksheets.Add([Type]::Missing, $ks); $ts.Name = $tsName
  $th0 = @('고객사', "$mLab 매출(국내매출·일별마감)", 'MES 금액', '공급가액(세금계산서)', "차이(공급가액-$mLab 매출)", '세금계산서 매수', '작성일', '세금계산서 일련번호', '사유')
  for ($j = 0; $j -lt $th0.Count; $j++) { $ts.Cells(1, $j + 1).Value2 = [string]$th0[$j] }
  $trow = 2
  # 오류가 없으면 [결과]·[안내] 문구만 (빈 줄 없이) → HTML은 이런 줄을 표가 아닌 설명으로 보여 주고 개수에서 뺌
  if (-not $taxF) { $ts.Cells(2, 1).Value2 = "[안내] 아직 세금계산서 파일이 없음 → 기초자료 월 폴더에 아마란스 매출 세금계산서(작성일 그달 1일~말일)를 넣으면 자동으로 비교합니다"; $trow = 3 }
  elseif (-not $taxErr.Count) { $ts.Cells(2, 1).Value2 = "[결과] 오류 0건 — 국내매출 금액과 세금계산서 금액이 모두 맞음"; $trow = 3 }
  else {
    foreach ($x in $taxErr) {
      $ts.Cells($trow, 1).Value2 = [string]$x.Cust
      foreach ($pair in @(@(2, $x.Sale), @(3, $x.Mes), @(4, $x.Sup), @(5, $x.Diff), @(6, $x.N))) { if ($pair[1] -ne $null) { $ts.Cells($trow, $pair[0]).Value2 = [double]$pair[1] } }
      $ts.Cells($trow, 7).NumberFormat = "@"; $ts.Cells($trow, 7).Value2 = [string]$x.D
      $ts.Cells($trow, 8).NumberFormat = "@"; $ts.Cells($trow, 8).Value2 = [string]$x.Ser
      $ts.Cells($trow, 9).Value2 = [string]$x.Why; $ts.Cells($trow, 5).Interior.Color = $(if ($x.Ok) { 10284031 } else { $RED })   # 연한 노랑 = 사용자가 확인한 차이
      $trow++
    }
    $ts.Cells($trow, 1).Value2 = '합계'; foreach ($cc in 2..5) { $cl = ($ts.Cells(1,$cc).Address($false,$false) -replace '\d',''); $ts.Cells($trow, $cc).Formula = "=SUM(${cl}2:${cl}$($trow-1))" }; $ts.Range($ts.Cells($trow,1), $ts.Cells($trow,9)).Font.Bold = $true
  }
  if ($taxNon.Count) { if ($taxErr.Count) { $trow++ }; $ts.Cells($trow, 1).Value2 = [string]("[안내] 제품 외 매출 {0}매 {1:N0}원은 비교하지 않음: {2}" -f $taxNon.Count, ($taxNon | measure Sup -Sum).Sum, ((@($taxNon | % { "$($_.Name)($($_.Item))" } | select -Unique)) -join ', ')) }
  $ts.Range("B2:F$trow").NumberFormat = "#,##0"
  $h1 = $ts.Range($ts.Cells(1,1), $ts.Cells(1,9)); $h1.Font.Bold = $true; $h1.Interior.Color = $HEAD; $h1.WrapText = $true
  $ts.Columns("A:H").AutoFit() | Out-Null; foreach ($cc in 1, 7, 8) { if ($ts.Columns($cc).ColumnWidth -gt 30) { $ts.Columns($cc).ColumnWidth = 30; $ts.Columns($cc).WrapText = $true } }; $ts.Columns(9).ColumnWidth = 70; $ts.Columns(9).WrapText = $true
  $ts.Activate() | Out-Null; $xl.ActiveWindow.SplitRow = 1; $xl.ActiveWindow.SplitColumn = 0; $xl.ActiveWindow.FreezePanes = $true
  $nTaxErr = @($taxErr | ? { -not $_.Ok }).Count   # 확인함(연한 노랑)은 개수에서 뺌

  # 11) 오류 시트 합치기 → '오류목록' 한 장 (분류: 에러 / 10월 이월 / 참고)
  function T($x, $date) { if ($x -eq $null -or "$x" -eq '') { '' } elseif ($date -and $x -is [double]) { [DateTime]::FromOADate($x).ToString('yyyy-MM-dd') } elseif ($x -is [double]) { $x.ToString('#,##0.####') } else { "$x".Trim() } }
  # 시트명 → 열 매핑: 행, 고객사, 인보이스, 기준값, 비교값, 출처, 사유 (숫자=열 번호, 문자열=고정값, 스크립트블록=계산)
  $maps = [ordered]@{
    'BL불일치사유'   = @{ Item = 'BL날짜';   Map = { param($v,$i) @((T $v[$i,1]), (T $v[$i,2]), (T $v[$i,3]), (T $v[$i,4] 1), (T $v[$i,6] 1), (T $v[$i,5]), (T $v[$i,7])) } }
    '인보이스불일치' = @{ Item = '인보이스'; Map = { param($v,$i) @((T $v[$i,1]), (T $v[$i,2]), (T $v[$i,3]), (T $v[$i,4]), (T $v[$i,6]), (T $v[$i,5]), (T $v[$i,7])) } }
    '면장불일치'     = @{ Item = '수출면장'; Map = { param($v,$i) @((T $v[$i,1]), (T $v[$i,2]), (T $v[$i,3]), (T $v[$i,4]), (T $v[$i,6]), (T $v[$i,7]), (T $v[$i,8])) } }
    '환율불일치'     = @{ Item = '환율';     Map = { param($v,$i) @((T $v[$i,1]), (T $v[$i,2]), (T $v[$i,3]), (T $v[$i,7]), (T $v[$i,6]), "smbs.biz $(T $v[$i,5]) (BL $(T $v[$i,4] 1))", (T $v[$i,8])) } }
    '달러불일치'     = @{ Item = '달러';     Map = { param($v,$i) @((T $v[$i,1]), (T $v[$i,2]), (T $v[$i,3]), '', (T $v[$i,7]), "MES 금액 $(T $v[$i,5]) ÷ 환율 $(T $v[$i,6]) ($(T $v[$i,4]))", (T $v[$i,8])) } }
    '라인구분불일치' = @{ Item = '라인구분'; Map = { param($v,$i) @((T $v[$i,1]), (T $v[$i,2]), (T $v[$i,3]), (T $v[$i,5]), (T $v[$i,6]), (T $v[$i,4]), (T $v[$i,7])) } }
    '기초자료불일치' = @{ Item = '기초자료 환율·달러'; Map = { param($v,$i) @((T $v[$i,8]), (T $v[$i,2]), (T $v[$i,1]), "환율 $(T $v[$i,5]) / 외화 $(T $v[$i,7])", "환율 $(T $v[$i,4]) / 외화 $(T $v[$i,6])", (T $v[$i,3]), (T $v[$i,9])) } }
  }
  $errs = New-Object System.Collections.ArrayList
  # 행 단위 원자료는 숨김 시트 '오류원본'에 보관(없으면 예전 형식 '오류목록'에서). 이번에 원본 시트가 없는 항목(예전 스크립트가 만든 환율·달러 등)은 그대로 이어받음
  $have = @{}; foreach ($s in @($wb.Worksheets)) { $have[$s.Name] = $s }
  $regen = @($maps.Keys | ? { $have[$_] } | % { $maps[$_].Item }) + @('면장별합계', '해외매출', '국내매출', '금액 수정')
  $old = if ($have['오류원본']) { $have['오류원본'] } elseif ($have['오류목록'] -and "$($have['오류목록'].Range('B1').Value2)" -eq '항목') { $have['오류목록'] } else { $null }
  if ($old) {
    $off = if ($old.Name -eq '오류원본') { 1 } else { 2 }   # 예전 오류목록은 A열이 분류
    $on = $old.UsedRange.Rows.Count; $ov = $old.Range($old.Cells(1,1), $old.Cells($on, 9)).Value2
    for ($i = 2; $i -le $on; $i++) { $it = "$($ov[$i,$off])"; if ($it -and $regen -notcontains $it) { [void]$errs.Add(@($off..($off + 7) | % { "$($ov[$i,$_])" })) } }
  } elseif ($have['오류목록']) { throw "오류목록이 새 형식인데 숨김 시트 '오류원본'이 없음 — 백업에서 복구 필요" }
  foreach ($sn in $maps.Keys) {
    $s = $have[$sn]; if (-not $s) { continue }
    $n = $s.UsedRange.Rows.Count
    if ($n -ge 2) { $sv = $s.Range($s.Cells(1,1), $s.Cells($n, 9)).Value2
      for ($i = 2; $i -le $n; $i++) { if ("$($sv[$i,1])$($sv[$i,3])" -eq '') { continue }; [void]$errs.Add(@($maps[$sn].Item) + @(& $maps[$sn].Map $sv $i)) } }
    $s.Delete()
  }
  # 해외매출 에러내용도 포함
  $gv = $gs.UsedRange.Value2; $gn = $gs.UsedRange.Rows.Count
  for ($i = 2; $i -le $gn; $i++) { $e = "$($gv[$i,21])"; if ($e -match '≠|비교 불가|금액 다름|입력이 빠졌는지') { [void]$errs.Add(@('해외매출', "해외매출 R$i", "$($gv[$i,4])", "$($gv[$i,2])", '회계', '', "$($gv[$i,20])", $e)) } }
  foreach ($x in @($domErr) + @($domNote) + @($amtEdits)) { [void]$errs.Add($x) }   # 국내매출: 세금계산서·MES 한쪽에만 있는 건
  # 2026-12-04 사용자: 회계 환율 ≠ 매매기준율은 회계 파일 기준 → 예전에 만든 '(알림)' 문구도 참고로 바꿈 (8월 Mercury DSM2608-08)
  foreach ($x in $errs) { if ("$($x[7])" -match '회계 환율을 확인해 주세요 \(알림\)') { $x[7] = "$($x[7])" -replace '회계 환율을 확인해 주세요 \(알림\)', '회계 파일 환율 기준으로 봄 (참고)' } }
  # 원자료 → 숨김 시트 '오류원본' (다음 실행 때 다시 읽음)
  if ($have['오류원본']) { $have['오류원본'].Visible = -1; $have['오류원본'].Delete() }
  $rs = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $rs.Name = '오류원본'
  $rs.Range($rs.Cells(1,1), $rs.Cells($errs.Count + 1, 8)).NumberFormat = "@"
  $rh = @('항목', 'MES 행', '고객사', '인보이스/Lot', '기준값(회계·MES)', '비교값', '비교 출처', '사유'); for ($j = 0; $j -lt 8; $j++) { $rs.Cells(1, $j + 1).Value2 = [string]$rh[$j] }
  for ($ri = 0; $ri -lt $errs.Count; $ri++) { for ($ci = 0; $ci -lt 8; $ci++) { if ("$($errs[$ri][$ci])") { $rs.Cells(2 + $ri, 1 + $ci).Value2 = [string]$errs[$ri][$ci] } } }
  $rs.Visible = 2   # xlSheetVeryHidden
  # 분류 (MES 출고Lot 오기 DSM2608-AL6은 사용자 확인 완료 → 에러 아님, 이월로 분류)
  $nRepl = 0; $nShip = 0; $shipInv = [ordered]@{}
  $recs = @(foreach ($e in $errs) {
    $why = "$($e[7])"
    # 14) MES 출하 기준 금액 ≠ 확정 금액(회계·인보이스) → 에러 아님, '출하금액변동' 시트로
    if ($e[0] -eq '달러' -and $why -match '≠ 회계 외화금액') {
      if ("$($e[3])".Trim()) { $shipInv["$($e[3])".Trim()] = $true }
      $why = @($why -split ' / ' | ? { $_.Trim() -and $_ -notmatch '≠ 회계 외화금액' }) -join ' / '
      if (-not $why) { $nShip++; continue }
    }
    # Replacement 행(메모)만 가리키는 달러·라인구분 항목은 0이 정상 → 목록에서 제외
    $rn0 = @([regex]::Matches("$($e[1])", '\d+') | % { [int]$_.Value })
    if ("$($e[1])" -notmatch '^(해외|국내)매출' -and $rn0.Count -and @($rn0 | ? { -not $repl[$_] }).Count -eq 0 -and $e[0] -in '달러', '라인구분') { $nRepl++; continue }
    $allNoSale = ("$($e[1])" -notmatch '^(해외|국내)매출' -and $rn0.Count -and @($rn0 | ? { -not $noSale[$_] }).Count -eq 0)
    if ($allNoSale) { $why = "$why / MES에서 '매출 제외'로 고친 줄(금액 없음)이라 회계에 없어도 정상 (참고)" }
    # 확인완료.csv 항목 '해외 다음 달 매출' / '해외 지난달 매출' (거래처 칸 = MES 출고Lot 번호): 이번 달 회계에 없는 MES 출고의 매출 달을 사용자가 정함 (2026-11-30, 1월 Bergen R02·R03 = 2월 매출, 7월 DSM2606-AL03 48개 = 6월 매출)
    $lotK = ("$($e[3])" -split ',')[0].Trim(); $okM = if ($lotK) { $okInv[$lotK] }
    if ($okM -and $okM.It -match '다음\s*달') { $why = "$why / $($okM.Why) (사용자 확인 $($okM.D)) → 다음 달 이월" }
    elseif ($okM -and $okM.It -match '지난\s*달|전월') { $why = "$why / $($okM.Why) (사용자 확인 $($okM.D), 참고)" }
    if ($e[0] -eq '수출면장' -and "$($e[3])" -match '-AT\d' -and $why -notmatch '전자세금계산서') { $why = "$why (Atlas는 전자세금계산서 거래라 면장 없음)" }
    $why = $why -replace '\s*\([^()]*시트 참고\)', '' -replace ',\s*[^,()]*시트 참고', ''   # 지금은 없는 옛 시트 안내 제거
    $cls = if ($why -match '\(알림\)') { '알림' } elseif ($why -match '이월') { '이월' }
           elseif ($e[0] -eq '달러' -or $e[0] -eq '환율' -or $why -match '참고|차액 .*가공에 반영|전자세금계산서') { '참고' }
           else { '에러' }
    if ($cls -eq '이월' -and ($allNoSale -or ($okM -and $okM.It -match '지난\s*달|전월'))) { $cls = '참고' }   # 매출 제외 · 지난달 매출로 정한 출고는 이월이 아님 (2026-11-30, 7월 PPAP · DSM2606-AL03 48개)
    # 라인 코드 줄임말(사/자/금) → 전체 이름으로 (사용자 요청)
    # 다른 사람이 봐도 바로 알 수 있게: 줄임말·셀 주소·축약 문구를 쉬운 말로 (사용자 요청)
    $baseT = "$($e[4])"; $cmpT = "$($e[5])"
    if ($e[0] -eq '라인구분') {
      $full = @{ '사' = '사형'; '자' = '자동'; '금' = '금형' }
      $mesL = ($baseT -replace '^MES 라인구분:\s*', '').Trim(); $dayL = if ($cmpT -match '일별마감 라인:\s*(\S+)') { $matches[1].Trim() } else { '' }
      # 사용자 2026-11-24: 일별마감 '구' = 구매품(주조 라인 아님) → 목록에서 뺌, '생' = 생형(사형 방식) → MES가 사형이면 정상
      if ($why -match '사/자/금이 아님' -and $dayL -match '^구') { continue }
      if ($why -match '사/자/금이 아님' -and $dayL -match '^생') {
        if ($mesL -match '사형' -or -not $mesL) { continue }
        $baseT = "MES: $mesL"; $cmpT = "일별마감: 생형(사형)"; $why = "라인 다름: MES '$mesL' / 일별마감 '생'(생형 = 사형) → 어느 쪽이 맞는지 확인해 주세요"
      }
      elseif ($why -match '사/자/금이 아님') {
        $baseT = "MES: $(if ($mesL) { $mesL } else { '라인 없음' })"; $cmpT = "일별마감: '$dayL' (사형·자동·금형이 아님)"
        $why = if ($mesL) { "일별마감 파일에 라인이 '$dayL'(으)로 적혀 있어 맞는지 확인할 수 없음. MES에 적힌 '$mesL'(으)로 금액을 나눠 둠. → 일별마감 라인을 사형·자동·금형 중 하나로 고쳐 주세요 (참고)" }
                else { "일별마감 파일에는 '$dayL', MES에는 라인이 비어 있어 어느 라인(사형·자동·금형)인지 알 수 없음. → 라인을 확인해 주세요 (참고)" }
      } else {
        if ($dayL) { $cmpT = "일별마감: $(if ($full[$dayL]) { $full[$dayL] } else { $dayL })" }
        if ($baseT -match '^MES 라인구분:') { $baseT = "MES: $(if ($mesL) { $mesL } else { '라인 없음' })" }
      }
      if ($why -match 'MES 금액 없음 → 분해 불가') {   # 국내 영업팀 확인(2026-10-30): MES 금액 빈 행 = 불량대체 → 정상(참고). (10-29의 '담당자 입력 오류' 판단을 바꿈)
        $why = $why -replace 'MES 금액 없음 → 분해 불가', '불량대체: MES 금액이 비어 있는 것은 불량 대체품이라 정상 (국내 영업팀 확인). 금액이 없어 라인별로 나누지 않음'
        $cls = '참고'
      }
      $why = $why -replace '비율 차이\(0\.5%p 초과\):\s*', "MES와 $($lineName)의 라인별 금액 비율이 0.5% 넘게 다름 → " -replace ' vs 참고 ', " / $lineName "
      $why = [regex]::Replace($why, '수량×\(주조비\+가공비\) ([\d,]+) ≠ 금액 ([\d,]+) → 차액 (-?[\d,]+)을 가공에 반영', '수량×단가(주조비+가공비) = $1원, MES 금액 = $2원 → 차이 $3원은 단수 차이라 가공 금액에 넣음')
      if ($baseT -match '^([^/%,\s]+)/([^/%,\s]+)$') { $baseT = "MES 라인: $($matches[1]) / 가공: $(if ($matches[2] -eq '소재') { '없음(소재)' } else { $matches[2] })" }
      $why = $why -replace '사/자/금', '사형·자동·금형'
    }
    $why = [regex]::Replace($why, '원화 오류: (\S+) ([\d,]+) ≠ 회계 ([\d,]+) \(차 (-?[\d,]+)\) - 회계\(엔화×환율\)가 맞음, PDF 사형·금형·가공·스크랩 합계가 틀림', { param($m) $dd = [double]($m.Groups[4].Value -replace ',', ''); "$($m.Groups[1].Value) 항목별 금액(사형·금형·가공·스크랩) 합계 $($m.Groups[2].Value)원이 회계 $($m.Groups[3].Value)원(엔화×환율)보다 $('{0:N0}' -f [math]::Abs($dd))원 $(if ($dd -lt 0) { '적음' } else { '많음' }) → 회계가 맞음. PDF 금액 확인 필요" })
    $why = $why -replace "$($mLab)마감 번호 비어 있음", "$($mLab)마감 파일에 면장번호가 비어 있음" -replace '원화 거래\(환율 없음\) → 달러 미기재', '원화 거래라 환율이 없어 달러를 적지 않음' -replace '원화 거래\(회계 환율 없음\) → 환율 미기재', '원화 거래라 회계에 환율이 없어 환율을 적지 않음'
    $srcT = "$($e[6])" -replace '^MES 자체$', 'MES' -replace '\(스크랩 별도 칸, 가공은 가공3\)', ''
    $srcT = [regex]::Replace($srcT, '일별마감 (\d{2})(\d{2})!R(\d+)', { param($m) "일별마감 $([int]$m.Groups[2].Value)월 시트 $($m.Groups[3].Value)행" })
    $srcT = $srcT -replace '(\S+)!R(\d+)', '''$1'' 시트 $2행'
    [pscustomobject]@{ Cls = $cls; Item = "$($e[0])"; Row = "$($e[1])".Trim(); Cust = "$($e[2])".Trim(); Inv = "$($e[3])".Trim(); Base = $baseT; Cmp = $cmpT; Src = $srcT; Why = $why }
  })
  function U($xs) { @($xs | ? { "$_".Trim() } | % { "$_".Trim() } | select -Unique) }
  function RowList($rs0) { $ns = @($rs0 | ? { $_ -notmatch '^(해외|국내)매출' } | % { [regex]::Matches($_, '\d+') | % { [int]$_.Value } } | sort -Unique); (@($ns | % { "$_" }) + @(U ($rs0 | ? { $_ -match '^(해외|국내)매출' }))) -join ', ' }

  # 12) 이월매출 시트: BL 미확정·9월라인에 없음(회계 BL일 10월) + 회계 회색 면장 → 인보이스 1건 = 1줄
  $carry = [ordered]@{}
  foreach ($x in @($recs | ? { $_.Cls -eq '이월' -and $_.Inv } | sort Cust, Inv)) { $carry[$x.Inv] = $true }
  foreach ($t in @($accList | ? { $_.Gray })) { $carry[$t.Inv] = $true }
  foreach ($t in @($accEtc | ? { $_.Gray })) { $carry[$t.Inv] = $true }   # 기타매출(관세·툴링 등)도 회색이면 다음 달 매출 (2026-11-30)
  if ($have['이월매출']) { $have['이월매출'].Delete() }
  $cs = $wb.Worksheets.Add([Type]::Missing, $ts); $cs.Name = '이월매출'
  $ch = @('인보이스 번호', '고객사', '수출면장 번호(회계)', 'BL날짜(회계)', '환율(회계)', '외화금액(회계)', '원화금액(회계)', 'MES 행', 'MES 출고수량', 'MES 금액', '이월 사유', '참고')
  for ($j = 0; $j -lt $ch.Count; $j++) { $cs.Cells(1, $j + 1).Value2 = [string]$ch[$j] }
  $boiler = "$($lineName)에 인보이스 없음|$nLab 이월 건|BL날짜 미확정|환율 빨간색|회계에 인보이스 없음"
  $crow = 2
  # 이월 건인데 이번 달 회계에 면장·BL·원화가 비었거나 번호가 없음 → 다음 달 회계 파일(녹색 = 지난달 출고분)에서 채움 (사용자 2026-11-30: 1월 Allison AL03 면장, Bergen R02·R03 원화)
  #   이번 달 회계의 다른 번호 줄이 같은 면장이면(1월 회계 'DSM2602-R02' = 2월 회계 'DSM2601-R02') 번호 오타로 보고 한 줄로 합침
  $accNext = @{}; $nD = (New-Object DateTime $yy, $mm, 1).AddMonths(1); $nBase = "C:\ai\국내 해외 노빅스개발\$($nD.ToString('yyyyMM'))"
  $needNext = @($carry.Keys | ? { $a0 = $acc[$_]; -not $a0 -or -not ("$($a0.Mj)" -match $mjPat) -or -not $a0.Bl -or -not $a0.Krw })
  if ($needNext.Count -and (Test-Path $nBase)) {
    $nF = @(Get-ChildItem $nBase -File | ? { $_.Name -match '^회계.*수출' -and $_.Name -match "\($($nD.Year)\.$($nD.ToString('MM'))\)" -and $_.Name -notmatch '^~\$' })[0]
    if ($nF) { $wbN = $xl.Workbooks.Open($nF.FullName, 0, $true); $sN = @($wbN.Worksheets | ? { $_.Name -eq "$($nD.ToString('yy')).$($nD.ToString('MM'))(NEW)" })[0]
      if ($sN) { $nn = $sN.UsedRange.Row + $sN.UsedRange.Rows.Count - 1; $vN = $sN.Range("A1:K$nn").Value2; $hN = $null; for ($i = 1; $i -le [math]::Min(80, $nn) -and -not $hN; $i++) { for ($j = 1; $j -le 6; $j++) { if ("$($vN[$i,$j])".Trim() -eq 'Invoice') { $hN = $i; break } } }
        if ($hN) { for ($i = $hN + 1; $i -le $nn; $i++) { if ("$($vN[$i,1])" -match '총\s*계') { break }; $iv = K $vN[$i,3]; if ($iv -and -not $accNext.ContainsKey($iv)) { $accNext[$iv] = [pscustomobject]@{ Cust = (K $vN[$i,1]); Mj = ((K $vN[$i,4]) -replace '-X$', 'X'); Bl = (Num $vN[$i,6]); Rate = (Num $vN[$i,7]); Fc = (Num $vN[$i,8]); Krw = (Num $vN[$i,9]); File = $nF.Name } } } } }
      $wbN.Close($false) }
  }
  $fillN = @{}; foreach ($inv in $needNext) { if ($accNext[$inv]) { $fillN[$inv] = $accNext[$inv] } }
  $aliasOf = @{}; foreach ($inv in @($carry.Keys)) { $a0 = $acc[$inv]; if ($a0 -and -not $grp.Contains($inv) -and "$($a0.Mj)" -match $mjPat) { $y0 = @($fillN.Keys | ? { $_ -ne $inv -and $fillN[$_].Mj -eq $a0.Mj })[0]; if ($y0) { $aliasOf[$inv] = $y0 } } }
  if ($fillN.Count) { "이월매출: 이번 달 회계에 비어 있는 $($fillN.Count)건은 다음 달 회계($($nD.Month)월)에서 면장·BL·원화를 채움" + $(if ($aliasOf.Count) { " / 번호 오타로 합친 줄: " + ((@($aliasOf.Keys | % { "$_ = $($aliasOf[$_])" })) -join ', ') } else { '' }) }
  foreach ($inv in @($carry.Keys)) {
    if ($aliasOf.ContainsKey($inv)) { continue }   # 번호 오타 줄 → 맞는 번호 줄에 합침
    $a = $acc[$inv]; $mine = @($recs | ? { $_.Inv -eq $inv -and $_.Cls -ne '에러' })
    $fn = $fillN[$inv]; $als = @($aliasOf.Keys | ? { $aliasOf[$_] -eq $inv })
    if ($fn) {   # 비어 있는 칸만 다음 달 회계 값으로 (회계 원래 값이 있으면 그대로)
      $a = [pscustomobject]@{ Cust = $(if ($a -and $a.Cust) { $a.Cust } else { $fn.Cust }); Inv = $inv
        Mj = $(if ($a -and "$($a.Mj)" -match $mjPat) { $a.Mj } else { $fn.Mj }); Bl = $(if ($a -and $a.Bl) { $a.Bl } else { $fn.Bl }); Rate = $(if ($a -and $a.Rate) { $a.Rate } else { $fn.Rate })
        Fc = $(if ($a -and $a.Fc) { $a.Fc } else { $fn.Fc }); Krw = $(if ($a -and $a.Krw) { $a.Krw } else { $fn.Krw }); FromNext = $true; Had = [bool]$acc[$inv] }
    }
    $mr = if ($grp.Contains($inv)) { @($grp[$inv].Rows) } else { @() }
    $cust = if ($a -and $a.Cust) { $a.Cust } else { @($mine | % Cust | ? { $_ })[0] }
    $main = @(); if ($a -and $a.Bl -ge $nextOA) { $main += "회계 BL일 $(DS $a.Bl) → $nLab 매출" }
    if ($a -and @(@($accList) + @($accEtc) | ? { $_ -and $_.Inv -eq $inv -and $_.Gray }).Count) { $main += "회계 면장번호 회색(다음 달 이월)" }
    if (@($accEtc | ? { $_.Inv -eq $inv }).Count) { $main += $(if ($fn -and "$($fn.Mj)" -match $mjPat) { "이번 달 회계엔 면장이 아직 없음(다음 달 회계에 면장 있음)" } else { "기타매출(면장 없는 줄)" }) }
    if (-not $line[$inv] -and -not $pdf[$inv]) { $main += $(if ($skOut[$inv]) { '신코·코마츠 매출내역서에 없음(BL 미확정)' } else { "$($lineName)에 없음(BL 미확정)" }) }
    $extra = U ($mine | % { $_.Why -split ' / ' } | ? { $_ -notmatch $boiler -and $_ -notmatch '^회계 BL일' })
    if ($fn) { $extra = @($(if ($a.Had) { "비어 있던 면장·BL·원화는 $($fn.File)(다음 달)에서 가져옴" } else { "이번 달 회계에 이 번호가 없어 면장·BL·원화는 $($fn.File)(다음 달, 지난달 출고분)에서 가져옴" })) + @($extra | ? { $_ }) }
    foreach ($x0 in $als) { $extra = @("이번 달 회계에는 번호가 '$x0'(으)로 적혀 있음 — 면장 $($acc[$x0].Mj) · 원화 {0:N0}원이 같아 같은 건으로 봄(번호 오타)" -f [double]$acc[$x0].Krw) + @($extra | ? { $_ }) }
    $cs.Cells($crow, 1).NumberFormat = "@"; $cs.Cells($crow, 1).Value2 = [string]$inv
    if ($cust) { $cs.Cells($crow, 2).Value2 = [string]$cust }
    if ($a) {
      if ($a.Mj) { $cs.Cells($crow, 3).NumberFormat = "@"; $cs.Cells($crow, 3).Value2 = [string]$a.Mj }
      if ($a.Bl) { $cs.Cells($crow, 4).Value2 = [double]$a.Bl }; if ($a.Rate) { $cs.Cells($crow, 5).Value2 = [double]$a.Rate }
      if ($a.Fc) { $cs.Cells($crow, 6).Value2 = [double]$a.Fc }; if ($a.Krw) { $cs.Cells($crow, 7).Value2 = [double]$a.Krw }
    }
    $rl = if ($mr.Count) { (@($mr | sort) -join ', ') } else { RowList ($mine | % Row) }
    if ($rl) { $cs.Cells($crow, 8).NumberFormat = "@"; $cs.Cells($crow, 8).Value2 = [string]$rl } else { $cs.Cells($crow, 8).Value2 = "MES $mLab 출고 없음" }
    if ($mr.Count) { $cs.Cells($crow, 9).Value2 = [double](($mr | % { [double](Num $v[$_, $C['출고수량']]) } | measure -Sum).Sum); $cs.Cells($crow, 10).Value2 = [double](($mr | % { [double](Num $v[$_, $C['금액']]) } | measure -Sum).Sum) }
    $cs.Cells($crow, 11).Value2 = [string]($main -join ' / ')
    if ($extra) { $cs.Cells($crow, 12).Value2 = [string]($extra -join ' / ') }
    $crow++
  }
  $nCarryOv = $crow - 2
  foreach ($dc in $domCarry) {   # 국내: 일별마감 비고 '10월이월' → 다음 달 매출
    $cs.Cells($crow, 1).NumberFormat = "@"; $cs.Cells($crow, 1).Value2 = '-'
    $cs.Cells($crow, 2).Value2 = [string]$dc.Cust
    $cs.Cells($crow, 7).Value2 = [double]$dc.A
    $cs.Cells($crow, 8).NumberFormat = "@"; $cs.Cells($crow, 8).Value2 = [string]"일별마감 $mLab 시트 $($dc.Rows)행"
    $cs.Cells($crow, 9).Value2 = [double]$dc.Q; $cs.Cells($crow, 10).Value2 = [double]$dc.A
    $cs.Cells($crow, 11).Value2 = [string]"일별마감 $mLab 소계에 안 들어감($nLab 이월) → $nLab 매출"
    if ($dc.B) { $cs.Cells($crow, 12).Value2 = [string]"일별마감 비고: $($dc.B)" }
    $crow++
  }
  $cs.Cells($crow, 1).Value2 = '합계'; foreach ($cc in 7, 9, 10) { $cl = ($cs.Cells(1,$cc).Address($false,$false) -replace '\d',''); $cs.Cells($crow, $cc).Formula = "=SUM(${cl}2:${cl}$($crow-1))" }
  $cs.Range($cs.Cells($crow,1), $cs.Cells($crow,12)).Font.Bold = $true
  $cs.Range("D2:D$crow").NumberFormat = "yyyy-mm-dd"; $cs.Range("E2:E$crow").NumberFormat = "[<50]#,##0.0000;#,##0.00"; $cs.Range("F2:F$crow").NumberFormat = "#,##0.00"
  $cs.Range("G2:G$crow").NumberFormat = "#,##0"; $cs.Range("I2:J$crow").NumberFormat = "#,##0"
  $h1 = $cs.Range($cs.Cells(1,1), $cs.Cells(1,12)); $h1.Font.Bold = $true; $h1.Interior.Color = $HEAD
  $cs.Columns("A:J").AutoFit() | Out-Null; if ($cs.Columns("H").ColumnWidth -gt 28) { $cs.Columns("H").ColumnWidth = 28 }; $cs.Columns("H").WrapText = $true
  $cs.Columns("K").ColumnWidth = 40; $cs.Columns("L").ColumnWidth = 60; $cs.Columns("K:L").WrapText = $true
  # 맨 앞에 '구분'(해외/국내) 열, 머리글은 해외·국내 둘 다 맞게
  $cs.Columns(1).Insert() | Out-Null; $cs.Cells(1, 1).Value2 = '구분'
  for ($i = 2; $i -lt $crow; $i++) { $cs.Cells($i, 1).Value2 = [string]$(if ($i - 2 -lt $nCarryOv) { '해외' } else { '국내' }) }
  $cs.Cells(1, 8).Value2 = '원화금액(회계·일별마감)'; $cs.Cells(1, 9).Value2 = 'MES 행 / 일별마감 행'; $cs.Cells(1, 10).Value2 = '출고수량'; $cs.Cells(1, 11).Value2 = '출고 금액'
  $h1 = $cs.Range($cs.Cells(1,1), $cs.Cells(1,13)); $h1.Font.Bold = $true; $h1.Interior.Color = $HEAD; $cs.Columns(1).AutoFit() | Out-Null
  $cs.Activate() | Out-Null; $xl.ActiveWindow.SplitRow = 1; $xl.ActiveWindow.SplitColumn = 0; $xl.ActiveWindow.FreezePanes = $true
  $nCarry = $crow - 2

  # 14) 출하금액변동 시트: 출하 기준(MES 금액) vs 확정(회계) — 인보이스 1건 = 1줄. 국내는 전자세금계산서 자료가 오면 같은 형식으로 추가
  if ($have['출하금액변동']) { $have['출하금액변동'].Delete() }
  $ss = $wb.Worksheets.Add([Type]::Missing, $cs); $ss.Name = '출하금액변동'
  $sh0 = @('분류', '구분', '인보이스 번호', '고객사', '통화', 'MES 행', 'MES 출고수량', '출하기준 금액(MES)', '확정 금액(회계)', '원화 차액', '환율(회계)', '출하기준 외화', '확정 외화(회계)', '외화 차액', '차액률', '확정 출처', '사유')
  for ($j = 0; $j -lt $sh0.Count; $j++) { $ss.Cells(1, $j + 1).Value2 = [string]$sh0[$j] }
  $srow = 2
  foreach ($inv in @($shipInv.Keys | sort)) {
    if ($carry.Contains($inv) -or -not $grp.Contains($inv)) { continue }   # 이월 건은 이월매출 시트에서 관리
    $a = $acc[$inv]; if (-not $a -or -not $a.Rate) { continue }
    $mr = @($grp[$inv].Rows | ? { -not $repl[$_] })
    $mAmt = [double](($mr | % { [double](Num $v[$_, $C['금액']]) } | measure -Sum).Sum); $mQty = [double](($mr | % { [double](Num $v[$_, $C['출고수량']]) } | measure -Sum).Sum)
    $mFc = [math]::Round($mAmt / $a.Rate, 2); $dFc = [math]::Round($a.Fc - $mFc, 2)
    $cur = if ($a.Rate -lt 50) { 'JPY' } else { 'USD' }
    $vals0 = @('출하기준 금액변동', '해외', $inv, $a.Cust, $cur, ((@($mr | sort)) -join ', '), $mQty, $mAmt, $a.Krw, ($a.Krw - $mAmt), $a.Rate, $mFc, $a.Fc, $dFc, $(if ($mFc) { '{0:+0.00;-0.00}%' -f ($dFc / $mFc * 100) } else { '' }),
      $(if ($pdf[$inv]) { "회계 (= $($pdf[$inv].File) 매출내역서)" } else { "회계 (= $lineName)" }), "MES 금액은 내부 고정환율(약 1,350원/USD) 기준 → BL일 환율·인보이스 금액과 차이 (정상)")
    for ($j = 0; $j -lt $vals0.Count; $j++) { $x0 = $vals0[$j]; if ($x0 -eq $null -or "$x0" -eq '') { continue }
      if ($x0 -is [double] -or $x0 -is [int]) { $ss.Cells($srow, $j + 1).Value2 = [double]$x0 } else { $ss.Cells($srow, $j + 1).NumberFormat = "@"; $ss.Cells($srow, $j + 1).Value2 = [string]$x0 } }
    $srow++
  }
  foreach ($vals0 in $domShip) {   # 국내: 세금계산서 공급가액 ≠ MES 금액
    for ($j = 0; $j -lt $vals0.Count; $j++) { $x0 = $vals0[$j]; if ($x0 -eq $null -or "$x0" -eq '') { continue }
      if ($x0 -is [double] -or $x0 -is [int]) { $ss.Cells($srow, $j + 1).Value2 = [double]$x0 } else { $ss.Cells($srow, $j + 1).NumberFormat = "@"; $ss.Cells($srow, $j + 1).Value2 = [string]$x0 } }
    $srow++
  }
  $ss.Cells($srow, 1).Value2 = '합계'; foreach ($cc in 7, 8, 9, 10) { $cl = ($ss.Cells(1,$cc).Address($false,$false) -replace '\d',''); $ss.Cells($srow, $cc).Formula = "=SUM(${cl}2:${cl}$($srow-1))" }
  $ss.Range($ss.Cells($srow,1), $ss.Cells($srow,17)).Font.Bold = $true
  $ss.Range("G2:J$srow").NumberFormat = "#,##0"; $ss.Range("K2:K$srow").NumberFormat = "[<50]#,##0.0000;#,##0.00"; $ss.Range("L2:N$srow").NumberFormat = "#,##0.00"
  $h1 = $ss.Range($ss.Cells(1,1), $ss.Cells(1,17)); $h1.Font.Bold = $true; $h1.Interior.Color = $HEAD
  $ss.Columns("A:P").AutoFit() | Out-Null; if ($ss.Columns("F").ColumnWidth -gt 28) { $ss.Columns("F").ColumnWidth = 28 }; $ss.Columns("F").WrapText = $true; $ss.Columns("Q").ColumnWidth = 50; $ss.Columns("Q").WrapText = $true
  $ss.Activate() | Out-Null; $xl.ActiveWindow.SplitRow = 1; $xl.ActiveWindow.SplitColumn = 0; $xl.ActiveWindow.FreezePanes = $true
  $nShipInv = $srow - 2

  # 12) 오류목록: 이월 건 제외, 동일 인보이스 = 1줄(사유는 항목별로 모아서). 인보이스 없는 행은 행별 1줄
  $rest = @($recs | ? { -not ($_.Inv -and $carry.Contains($_.Inv) -and $_.Cls -ne '에러') -and $_.Cls -ne '이월' })
  $groups = [ordered]@{}
  foreach ($x in $rest) { $key = if ($x.Inv) { $x.Inv } else { "$($x.Item)|$($x.Row)" }; if (-not $groups.Contains($key)) { $groups[$key] = New-Object System.Collections.ArrayList }; [void]$groups[$key].Add($x) }
  $rowsOut = @(foreach ($key in $groups.Keys) {
    $g = @($groups[$key]); $cls = if (@($g | ? { $_.Cls -eq '에러' }).Count) { '에러' } elseif (@($g | ? { $_.Cls -eq '알림' }).Count) { '알림' } else { '참고' }
    $its = U ($g | % Item)
    $vals = { param($p) $u0 = U ($g | % $p); if ($u0.Count -le 2) { $u0 -join ' / ' } else { "행별 상이($($u0.Count)건, $sheetName 참고)" } }
    $why = @(foreach ($it in $its) { $ps = U ($g | ? { $_.Item -eq $it } | % { $_.Why -split ' / ' }); $(if ($its.Count -gt 1) { "[$it] " } else { '' }) + ($ps -join ' / ') }) -join "`n"
    ,@($cls, $g[0].Inv, (U ($g | % Cust) | select -First 1), ($its -join ', '), (RowList ($g | % Row)), [string]$g.Count, (& $vals 'Base'), (& $vals 'Cmp'), $(if (@(U ($g | % Src)).Count -le 2) { (U ($g | % Src)) -join ' / ' } else { (@(U ($g | % { $_.Src -replace '[\d,\.]+\s*÷', '÷' })) -join ' / ') + ' (행별)' }), $why)
  })
  $order = @{ '에러' = 0; '알림' = 1; '참고' = 2 }
  $rowsOut = @($rowsOut | sort { $order[$_[0]] }, { $_[3] }, { $_[1] })
  if ($have['오류목록']) { $have['오류목록'].Delete() }
  $es = $wb.Worksheets.Add([Type]::Missing, $ss); $es.Name = '오류목록'
  $eh = @('분류', '인보이스/Lot', '고객사', '항목', 'MES 행', '건수', '기준값(회계·MES)', '비교값', '비교 출처', '사유'); $ncE = $eh.Count
  $es.Range($es.Cells(1,1), $es.Cells($rowsOut.Count + 1, $ncE)).NumberFormat = "@"
  for ($j = 0; $j -lt $ncE; $j++) { $es.Cells(1, $j + 1).Value2 = [string]$eh[$j] }
  for ($ri = 0; $ri -lt $rowsOut.Count; $ri++) { for ($ci = 0; $ci -lt $ncE; $ci++) {
    $txt = [string]$rowsOut[$ri][$ci]
    if ($txt) { try { $es.Cells(2 + $ri, 1 + $ci).Value2 = [string]$rowsOut[$ri][$ci] } catch { throw "오류목록 쓰기 실패 R$($ri + 2) C$($ci + 1): $($_.Exception.Message)" } } } }
  $es.Range($es.Cells(1,6), $es.Cells($rowsOut.Count + 1, 6)).NumberFormat = "0"; for ($ri = 0; $ri -lt $rowsOut.Count; $ri++) { $es.Cells(2 + $ri, 6).Value2 = [double]$rowsOut[$ri][5] }
  $hdrE = $es.Range($es.Cells(1,1), $es.Cells(1,$ncE)); $hdrE.Font.Bold = $true; $hdrE.Interior.Color = $HEAD
  for ($i = 0; $i -lt $rowsOut.Count; $i++) { if ($rowsOut[$i][0] -eq '에러') { $es.Range($es.Cells($i + 2, 1), $es.Cells($i + 2, $ncE)).Interior.Color = [int]$PINK } elseif ($rowsOut[$i][0] -eq '알림') { $es.Range($es.Cells($i + 2, 1), $es.Cells($i + 2, $ncE)).Interior.Color = 10284031 } }   # ($c는 열 맵 $C와 겹치므로 사용 금지)
  $es.Columns("A:I").AutoFit() | Out-Null; $es.Columns("J").ColumnWidth = 80; $es.Columns("J").WrapText = $true
  foreach ($cl in 'C', 'D', 'E', 'G', 'H', 'I') { if ($es.Columns($cl).ColumnWidth -gt 28) { $es.Columns($cl).ColumnWidth = 28; $es.Columns($cl).WrapText = $true } }
  $es.Range($es.Cells(1,1), $es.Cells(1,$ncE)).AutoFilter() | Out-Null
  # 오른쪽 요약표
  $sc0 = $ncE + 2
  $sumRows = @(@('분류', '줄 수(인보이스)', '원래 행 수'), @('에러', [double]@($rowsOut | ? { $_[0] -eq '에러' }).Count, [double](@($rest | ? { $_.Cls -eq '에러' }).Count)), @('알림', [double]@($rowsOut | ? { $_[0] -eq '알림' }).Count, [double](@($rest | ? { $_.Cls -eq '알림' }).Count)), @('참고', [double]@($rowsOut | ? { $_[0] -eq '참고' }).Count, [double](@($rest | ? { $_.Cls -eq '참고' }).Count)), @('이월매출 시트', [double]$nCarry, [double](@($recs).Count - @($rest).Count)), @('출하금액변동 시트', [double]$nShipInv, [double]$nShip), @('전자세금계산서 금액 오류 시트', [double]$nTaxErr, [double]$nTaxErr))
  for ($i = 0; $i -lt $sumRows.Count; $i++) { for ($j = 0; $j -lt 3; $j++) { $val0 = $sumRows[$i][$j]; if ($val0 -is [double]) { $es.Cells(1 + $i, $sc0 + $j).Value2 = [double]$val0 } else { $es.Cells(1 + $i, $sc0 + $j).Value2 = [string]$val0 } } }
  $sum = $es.Range($es.Cells(1,$sc0), $es.Cells($sumRows.Count,$sc0 + 2)); $sum.Borders.LineStyle = 1; $sum.Columns.AutoFit() | Out-Null
  $es.Range($es.Cells(1,$sc0), $es.Cells(1,$sc0 + 2)).Font.Bold = $true; $es.Range($es.Cells(1,$sc0), $es.Cells(1,$sc0 + 2)).Interior.Color = $HEAD; $es.Range($es.Cells(2,$sc0), $es.Cells(2,$sc0 + 2)).Font.Color = $RED
  $es.Activate() | Out-Null; $xl.ActiveWindow.SplitRow = 1; $xl.ActiveWindow.SplitColumn = 0; $xl.ActiveWindow.FreezePanes = $true
  $errCnt = @($rowsOut | ? { $_[0] -eq '에러' }); $errList = @($errCnt | % { "  [$($_[3])] $($_[1]) MES행 $($_[4]) : $($_[9] -replace "`n", ' | ')" })
  "국내매출: 고객사 $($nDom)줄, 세금계산서 " + $(if ($taxF) { "$($taxF.Name) 매출 $($tax.Count)매" } else { "파일 없음(기초자료에 '$($mLab)세금계산서.xlsx' 넣으면 자동 비교)" })
  "Replacement 행 $($repl.Count)개 → 오류에서 제외 $($nRepl)건 / 불량대체 행 $($bulD.Count)개(MES $((@($bulD.Keys | sort)) -join ', ')행) → 참고 / 출하금액변동 $($nShipInv)건(원래 행 $($nShip))"
  "원자료 $(@($recs).Count)행 → 이월매출 $($nCarry)건, 오류목록 $($rowsOut.Count)줄 (에러 $($errCnt.Count) / 참고 $(@($rowsOut | ? { $_[0] -eq '참고' }).Count))"
  # ② 접어 두기 (사용자 2026-11-30): 출고 1번이 청구서 여러 장으로 나뉜 줄(메모 '[나눔 k/n]', 월마감_준비가 나눔) → 2번째 줄부터 첫 줄 아래로 묶고 접음. 왼쪽 + 누르면 펼침
  $cMgS = ColOf '메모'; $lastGS = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count - 1; $nGrpS = 0
  if ($cMgS) {
    try { $ws.Cells.ClearOutline() | Out-Null } catch {}
    $ws.Outline.SummaryRow = 0   # 묶음의 대표 줄이 위
    $gStS = 0; $gKS = 0
    for ($r0 = 2; $r0 -le $lastGS; $r0++) {
      $mgS = "$($ws.Cells($r0,$cMgS).Value2)"
      if ($mgS -match '^\[나눔 (\d+)/(\d+)\]') {
        $kS = [int]$matches[1]; $nS = [int]$matches[2]
        if ($kS -eq 1) { $gStS = $r0; $gKS = 1 } elseif ($gStS -and $kS -eq $gKS + 1) { $gKS = $kS } else { $gStS = 0 }
        if ($gStS -and $kS -eq $nS -and $nS -ge 2) {
          $ws.Range("A$($gStS + 1):A$($r0)").EntireRow.Group() | Out-Null
          $ws.Cells($gStS, $cMgS).Font.Bold = $true; $nGrpS++; $gStS = 0   # 바탕색은 그대로(빨강·노랑 표시 지키기)
        }
      } else { $gStS = 0 }
    }
    if ($nGrpS) { $ws.Outline.ShowLevels(1) | Out-Null; "② 접어 두기: 출고 1번 = 청구서 여러 장 $($nGrpS)건 → 첫 줄 아래로 접음 (왼쪽 + 누르면 펼침)" }
  }
  $ws.Activate() | Out-Null
  $xl.Calculation = -4105; $xl.ScreenUpdating = $true
  $wb.Save(); $wb.Close($false)

  "$($sheetName): 신코·코마츠(매출내역서) $($cnt.PDF)행 / 해외($lineName) $($cnt.LINE)행 / 국내(출고일) $($cnt.DOM)행"
  "  BL날짜 '이월' $($cnt.Carry)행, BL날짜 빨간색 $($cnt.Red)행, 인보이스 빨간색 $($cnt.InvRed)행, 기초자료 환율·달러 사유 $($cmpRows.Count)건(인보이스)"
  "해외매출: $($row - 2)건 (신코·코마츠 $nPdf / MES $nMes / $lineName 참고 $nRef), 회계와 불일치·비교불가 $($nRed)건"
  "`n== 해외매출 에러내용(불일치)"; $gsNotes
  "`n== 오류목록 '에러' 분류"; $errList
} finally { Close-MyExcel $xl; $xl = $null }   # 엑셀 오류 종료·복원 창 방지 (2026-11-25)
# 2026-12-04 빨간 칸 정리(A+C): MES 시트 빨간 칸 → 에러 빨강 / 확인 주황 / 정상 연한 회색 + '판정'·'이유' 칸·필터
#   반영 안에서 바로 부르면 엑셀 칸 쓰기가 '형 변환' 오류로 실패해서 따로 떨어진 PowerShell로 부름 (2026-12-04)
"`n== 빨간 칸 정리"; & powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\빨간칸_정리.ps1" -YM $YM
if ($LASTEXITCODE) { Write-Warning "빨간 칸 정리 실패(코드 $LASTEXITCODE) → 따로 실행: & `"$PSScriptRoot\빨간칸_정리.ps1`" -YM $YM" }
