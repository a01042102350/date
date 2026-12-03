# 수입 AL 예상 단가 — 매달 1~2일 실행 (2026-12-03 만듦)
#   1) 한국비철금속협회 가격정보 게시판의 'YYYY년 M월 LME 평균가격' 글 첨부 엑셀(날짜별 LME Cash Seller) → [한국비철금속협회] 시트에 쌓기
#   2) 서울외국환중개 매매기준율(USD) → [환율] 시트에 쌓기
#   3) 지난 달 (NEW) 시트를 복사해 'YY년MM월(NEW)' 시트 만들기 (날짜·제목·작성일자·월 표·평균 범위·월말환율 칸)
#   사용: 'AL 단가 만들기' 바로가기 더블클릭 (묻는 것 없이 지난 달로 돎) / 다른 달: -YM 202612
#   규칙(사용자 12/3): 계산식은 26년 10월 방식 그대로 복사, 9월 시트는 안 고침, 프리미엄은 지난 달 값 이어 받고 분기 첫 달(1·4·7·10월)엔 노란 칸으로 알림
param([string]$YM, [string]$XlsFile, [switch]$Test)   # -XlsFile: 다른 파일에 시험 / -Test: 끝나고 엑셀 안 열고 바로 닫힘
$ErrorActionPreference = 'Stop'
$base = Split-Path -Parent $PSScriptRoot
$xlsPath = $(if ($XlsFile) { $XlsFile } else { Join-Path $base '26년 수입 AL 예상 단가.xls' })
function Say($t, $c = 'White') { Write-Host $t -ForegroundColor $c }
. 'C:\ai\도구\엑셀없이_xlsx읽기.ps1'
$xl = $null; $mine = @(); $wb = $null
try {
  if (-not $YM) { $YM = (Get-Date).AddMonths(-1).ToString('yyyyMM') }
  if ($YM -notmatch '^\d{6}$') { throw "월은 숫자 6자리로 (예: 202612). 적은 값: $YM" }
  $Y = [int]$YM.Substring(0, 4); $Mo = [int]$YM.Substring(4, 2)
  $m0 = [datetime]::new($Y, $Mo, 1); $m1 = $m0.AddMonths(1).AddDays(-1); $days = $m1.Day
  $pm = $m0.AddMonths(-1)
  $newName = '{0:yy}년{0:MM}월(NEW)' -f $m0; $prevName = '{0:yy}년{0:MM}월(NEW)' -f $pm
  Say "`n===== $($Y)년 $($Mo)월 수입 AL 예상 단가 → 시트 '$newName' =====" Cyan
  if (-not (Test-Path -LiteralPath $xlsPath)) { throw "엑셀 파일이 없어요: $xlsPath" }

  # ── 1) 한국비철금속협회: 'YYYY년 M월 LME 평균가격' 글 찾기 → 첨부 엑셀 받기 ──
  Say "`n[1/4] 한국비철금속협회 LME 가격 받기" Yellow
  $site = 'https://www.nonferrous.or.kr/bbs/'
  $title = "$($Y)년 $($Mo)월 LME 평균가격"
  $seq = $null
  foreach ($pg in 1..3) {
    $r = Invoke-WebRequest "$($site)?act=bbs&subAct=list&bid=price&page=$pg" -UseBasicParsing -TimeoutSec 30
    $html = [Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray())
    $mt = [regex]::Match($html, 'href="\?act=bbs&(?:amp;)?subAct=view&(?:amp;)?bid=price[^"]*?seq=(\d+)"[^>]*>\s*(?:<[^>]+>\s*)*' + [regex]::Escape($title))
    if ($mt.Success) { $seq = $mt.Groups[1].Value; break }
  }
  if (-not $seq) { throw "협회 게시판에 '$title' 글이 아직 없어요 (보통 다음 달 1일 오전에 올라와요). 올라온 뒤 다시 실행해 주세요." }
  $r = Invoke-WebRequest "$($site)?act=bbs&subAct=view&bid=price&page=1&order_type=desc&seq=$seq" -UseBasicParsing -TimeoutSec 30
  $html = [Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray())
  $official = $null; $plain = ($html -replace '<[^>]+>', ' ' -replace '&nbsp;', ' ' -replace '\s+', ' '); $om = [regex]::Match($plain, "$($Y)년 $($Mo)월 평균가격.*?Primary Aluminium\s*:\s*([\d.]+)"); if ($om.Success) { $official = [double]$om.Groups[1].Value }
  $files = @([regex]::Matches($html, 'act=filedown&(?:amp;)?srl=2&(?:amp;)?file_seq=(\d+)') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
  if (-not $files.Count) { throw "'$title' 글에 첨부 파일이 없어요" }
  $dlDir = Join-Path $base "협회 자료\$YM"; New-Item -ItemType Directory -Force $dlDir | Out-Null
  $daily = $null
  foreach ($fs in $files) {
    $resp = Invoke-WebRequest "$($site)?act=filedown&srl=2&file_seq=$fs" -UseBasicParsing -TimeoutSec 60
    $fn = "첨부_$fs.xlsx"; $cd = "$($resp.Headers['Content-Disposition'])"
    if ($cd -match 'filename="([^"]+)"') { $fn = [uri]::UnescapeDataString($Matches[1]) -replace '[\\/:*?"<>|]', '_' }
    $fp = Join-Path $dlDir $fn; [IO.File]::WriteAllBytes($fp, $resp.RawContentStream.ToArray())
    if ($fp -notmatch '\.xlsx$') { continue }
    # 날짜별 값이 든 파일 = 'Primary Aluminium' 시트가 있는 것
    for ($i = 1; $i -le 15; $i++) { $x = $null; try { $x = Read-Xlsx $fp $i } catch { break }; if (-not $x -or -not $x.Sheet) { break }; if ($x.Sheet -eq 'Primary Aluminium') { $daily = $fp; break } }
    if ($daily) { break }
  }
  if (-not $daily) { throw "첨부 파일에서 날짜별 LME 값(Primary Aluminium 시트)을 못 찾았어요 → $dlDir" }
  # 협회 시트 칸 순서: B Cu · C Al · D Zn · E Pb · F Ni · G Sn  (값 = LME Cash SELLER)
  $METALS = [ordered]@{ 'Copper' = 'B'; 'Primary Aluminium' = 'C'; 'Zinc' = 'D'; 'Lead' = 'E'; 'Nickel' = 'F'; 'Tin' = 'G' }
  $lme = @{}   # 'yyyy-MM-dd' → @{B=..;C=..}
  for ($i = 1; $i -le 15; $i++) {
    $x = $null; try { $x = Read-Xlsx $daily $i } catch { break }; if (-not $x -or -not $x.Sheet) { break }
    if (-not $METALS.Contains($x.Sheet)) { continue }
    $col = $METALS[$x.Sheet]
    foreach ($row in $x.Rows) { $dv = "$($row.Cells[2])"; $sv = "$($row.Cells[4])"
      if ($dv -match '^\d{5}(\.0+)?$' -and $sv -match '^[\d.]+$') { $dt = [datetime]::FromOADate([double]$dv); if ($dt -ge $m0 -and $dt -le $m1) { $k = $dt.ToString('yyyy-MM-dd'); if (-not $lme.ContainsKey($k)) { $lme[$k] = @{} }; $lme[$k][$col] = [double]$sv } } }
  }
  if (-not $lme.Count) { throw "첨부 엑셀에 $($Mo)월 날짜별 값이 없어요 → $daily" }
  $alAvg = ($lme.Values | ForEach-Object { $_['C'] } | Measure-Object -Average).Average
  Say ("  LME {0}일 받음 (알루미늄 평균 {1:N2}{2})" -f $lme.Count, $alAvg, $(if ($official) { " · 협회 발표 $official" } else { '' })) Green

  # ── 2) 서울외국환중개 매매기준율 ──
  Say "`n[2/4] 서울외국환중개 환율 받기" Yellow
  $u = "http://www.smbs.biz/ExRate/StdExRate_xml.jsp?arr_value=USD_$($m0.ToString('yyyy-MM-dd'))_$($m1.ToString('yyyy-MM-dd'))"
  $resp = Invoke-WebRequest $u -UseBasicParsing -TimeoutSec 30
  $xmlT = [Text.Encoding]::GetEncoding(949).GetString($resp.RawContentStream.ToArray())
  $fx = [ordered]@{}
  foreach ($mm in [regex]::Matches($xmlT, "label='(\d\d)\.(\d\d)\.(\d\d)' value='([\d.]+)'")) { $dt = [datetime]::new(2000 + [int]$mm.Groups[1].Value, [int]$mm.Groups[2].Value, [int]$mm.Groups[3].Value); if ($dt -ge $m0 -and $dt -le $m1) { $fx[$dt.ToString('yyyy-MM-dd')] = [double]$mm.Groups[4].Value } }
  if (-not $fx.Count) { throw '서울외국환중개에서 환율을 못 받았어요' }
  $lastFx = @($fx.Keys)[-1]
  if ([datetime]$lastFx -lt $m1.AddDays(-4)) { Say "  주의: 마지막 환율이 $lastFx 이에요 (그 달이 아직 안 끝났을 수 있음)" Yellow }
  Say ("  환율 {0}일 받음 (평균 {1:N2} · 월말 {2} {3})" -f $fx.Count, ($fx.Values | Measure-Object -Average).Average, $lastFx, $fx[$lastFx]) Green

  # ── 3) 엑셀 열기 (백업 먼저) ──
  Say "`n[3/4] 엑셀에 넣기" Yellow
  $lock = Join-Path (Split-Path $xlsPath) ('~$' + (Split-Path $xlsPath -Leaf))
  if (Test-Path -LiteralPath $lock) { throw "엑셀 파일이 열려 있어요. '26년 수입 AL 예상 단가.xls'를 닫고 다시 실행해 주세요." }
  $bakDir = Join-Path $base '백업'; New-Item -ItemType Directory -Force $bakDir | Out-Null
  if (-not $Test) { Copy-Item -LiteralPath $xlsPath -Destination (Join-Path $bakDir ("26년 수입 AL 예상 단가_{0}.xls" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))) }
  $before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
  $xl = New-Object -ComObject Excel.Application
  $mine = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id)
  $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 3; $xl.AskToUpdateLinks = $false; $xl.ScreenUpdating = $false
  $wb = $xl.Workbooks.Open($xlsPath, 0, $false)
  if ($wb.ReadOnly) { throw '엑셀 파일이 읽기 전용으로 열렸어요 (다른 곳에서 열려 있음). 닫고 다시 실행해 주세요.' }
  $wb.CheckCompatibility = $false

  function Get-DateRows($ws, $firstRow) {   # A열 날짜 → 행 번호
    $map = @{}; $last = $ws.Cells.Item($ws.Rows.Count, 1).End(-4162).Row
    if ($last -ge $firstRow) { $vals = $ws.Range("A$($firstRow):A$last").Value2
      for ($i = 1; $i -le $last - $firstRow + 1; $i++) { $v = $(if ($last -eq $firstRow) { $vals } else { $vals[$i, 1] }); if ($v -is [double]) { $map[[datetime]::FromOADate($v).ToString('yyyy-MM-dd')] = $firstRow + $i - 1 } } }
    return @{ Map = $map; Last = $last }
  }
  # 협회 시트
  $wsN = $wb.Worksheets.Item('한국비철금속협회'); $dr = Get-DateRows $wsN 3; $nAdd = 0; $nUpd = 0
  foreach ($k in ($lme.Keys | Sort-Object)) {
    if ($dr.Map.ContainsKey($k)) { $r = $dr.Map[$k]; $nUpd++ }
    else { $r = $dr.Last + 1; [void]$wsN.Range("A$($r - 1):G$($r - 1)").Copy($wsN.Range("A$r")); $dr.Last = $r; $dr.Map[$k] = $r; $nAdd++ }
    $wsN.Range("A$r").Value2 = ([datetime]$k).ToOADate()
    foreach ($c in 'B', 'C', 'D', 'E', 'F', 'G') { if ($lme[$k].ContainsKey($c)) { $wsN.Range("$c$r").Value2 = $lme[$k][$c] } }
  }
  Say "  한국비철금속협회 시트: 새로 $nAdd 줄 · 고침 $nUpd 줄" Green
  # 환율 시트
  $wsF = $wb.Worksheets.Item('환율'); $dr = Get-DateRows $wsF 4; $nAdd = 0; $nUpd = 0
  foreach ($k in $fx.Keys) {
    if ($dr.Map.ContainsKey($k)) { $r = $dr.Map[$k]; $nUpd++ }
    else { $r = $dr.Last + 1; [void]$wsF.Range("A$($r - 1):C$($r - 1)").Copy($wsF.Range("A$r")); $dr.Last = $r; $dr.Map[$k] = $r; $nAdd++ }
    $wsF.Range("A$r").Value2 = ([datetime]$k).ToOADate(); $wsF.Range("B$r").Value2 = $fx[$k]; $wsF.Range("C$r").Formula = "=TEXT(A$r, `"aaaa`")"
  }
  Say "  환율 시트: 새로 $nAdd 줄 · 고침 $nUpd 줄" Green

  # ── 4) 월 시트 ──
  Say "`n[4/4] '$newName' 시트" Yellow
  $exists = $false; foreach ($s in $wb.Worksheets) { if ($s.Name -eq $newName) { $exists = $true } }
  $haveN = @{}; foreach ($k in $lme.Keys) { $haveN[$k] = $true }   # 이번 달 값 (시트에 이미 있던 값도 VLOOKUP으로 찾힘)
  if ($exists) {
    # 이미 있으면 사용자가 고친 칸은 그대로 두고, 빈 LME·환율 칸에만 새 값 연결
    $ws = $wb.Worksheets.Item($newName); $n = 0
    for ($r = 18; $r -le 48; $r++) { $v = $ws.Range("A$r").Value2; if (-not ($v -is [double])) { continue }; $k = [datetime]::FromOADate($v).ToString('yyyy-MM-dd')
      if ($haveN.ContainsKey($k) -and "$($ws.Range("C$r").Formula)" -eq '') { $ws.Range("C$r").Formula = "=VLOOKUP(A$r,한국비철금속협회!A:C,3,0)"; $n++ }
      if ($fx.Contains($k) -and "$($ws.Range("D$r").Formula)" -eq '') { $ws.Range("D$r").Formula = "=VLOOKUP(A$r,환율!A:B,2,0)"; $n++ } }
    Say "  이미 있는 시트라 새로 만들지 않고 빈 칸 $n 개만 채웠어요 (손으로 고친 칸은 그대로)" Yellow
  } else {
    $prevOk = $false; foreach ($s in $wb.Worksheets) { if ($s.Name -eq $prevName) { $prevOk = $true } }
    if (-not $prevOk) { throw "지난 달 시트 '$prevName'가 없어요. 지난 달부터 순서대로 만들어 주세요 (-YM $($pm.ToString('yyyyMM')))." }
    $prev = $wb.Worksheets.Item($prevName)
    $prev.Copy([Type]::Missing, $prev)
    $ws = $wb.Worksheets.Item($prev.Index + 1); $ws.Name = $newName; $ws.Visible = -1
    $ws.Range('A2').Value2 = "$($Y)년 $($m0.ToString('MM'))월 LME 시세 현황"
    $ws.Range('H2').Value2 = $m1.ToOADate()
    # 날짜 줄 (18행 = 1일 … 48행 = 31일)
    $lastFxRow = $null
    for ($r = 18; $r -le 48; $r++) {
      $d = $r - 17
      if ($d -gt $days) { $ws.Range("A$($r):E$r").ClearContents(); continue }
      $dt = $m0.AddDays($d - 1); $k = $dt.ToString('yyyy-MM-dd')
      $ws.Range("A$r").Value2 = $dt.ToOADate(); $ws.Range("B$r").Value2 = '톤/USD'
      if ($haveN.ContainsKey($k)) { $ws.Range("C$r").Formula = "=VLOOKUP(A$r,한국비철금속협회!A:C,3,0)" } else { $ws.Range("C$r").ClearContents() }
      if ($fx.Contains($k)) { $ws.Range("D$r").Formula = "=VLOOKUP(A$r,환율!A:B,2,0)"; $lastFxRow = $r } else { $ws.Range("D$r").ClearContents() }
      $ws.Range("E$r").Formula = "=TEXT(A$r,`"aaaa`")"
    }
    $ws.Range('I10').Formula = '=AVERAGE(C18:C48)'; $ws.Range('I12').Formula = '=AVERAGE(D18:D48)'
    # 월말환율적용가: 그 달 마지막 환율 줄로
    $f16 = "$($ws.Range('I16').Formula)"; if ($lastFxRow) { $ws.Range('I16').Formula = [regex]::Replace($f16, '\bD\d+\b', "D$lastFxRow") }
    # 위쪽 월 표 (5행 = 1월 … 16행 = 12월)
    $tr = 4 + $Mo
    if ($Mo -eq 1) { $ws.Range('B5:E16').ClearContents() }   # 새해: 표 비우고 1월부터 (26년 1월 시트와 같은 방식)
    else {
      $ws.Range("B$($tr - 1)").Value2 = [double]$prev.Range('I9').Value2; $ws.Range("C$($tr - 1)").Value2 = [double]$prev.Range('I10').Value2
      $ws.Range("D$($tr - 1)").Value2 = [double]$prev.Range('I12').Value2; $ws.Range("E$($tr - 1)").Value2 = [double]$prev.Range('I15').Value2
      [void]$ws.Range("B$($tr - 1):E$($tr - 1)").Copy($ws.Range("B$tr"))   # 서식 맞추기 (값은 아래에서 수식으로 덮어씀)
    }
    $ws.Range("B$tr").Formula = '=I9'; $ws.Range("C$tr").Formula = '=I10'; $ws.Range("D$tr").Formula = '=I12'; $ws.Range("E$tr").Formula = '=I15'
    if ($tr -lt 16) { $ws.Range("B$($tr + 1):E16").ClearContents() }
    # 분기 첫 달: MJP가 바뀌니 노란 칸으로 표시
    if ($Mo -in 1, 4, 7, 10) { $ws.Range('I6:I8').Interior.Color = 0x00FFFF; $q = [math]::Ceiling($Mo / 3); Say "  ★ $($q)분기 첫 달이에요. HYDRO가 준 새 MJP·베이스 프리미엄을 '$newName' 시트 I6·I7(노란 칸)에 넣어 주세요. 지금은 지난 달 값 그대로예요." Magenta }
    if ("$($ws.Range('I14').Formula)" -match '0\.99') { Say '  주의: I14 계산식이 예전(×0.99) 방식이에요. 10월 방식인지 확인해 주세요.' Red }
    try { $ws.Activate(); [void]$ws.Range('A1').Select() } catch { }
  }
  $xl.Calculate()
  $ws = $wb.Worksheets.Item($newName)
  $res = [ordered]@{ '프리미엄' = $ws.Range('I9').Value2; 'LME 평균' = $ws.Range('I10').Value2; '환율 평균' = $ws.Range('I12').Value2; '단가(원/kg)' = $ws.Range('I15').Value2; '월말환율 적용(원/kg)' = $ws.Range('I17').Value2 }
  $wb.Save()
  Say "`n저장했어요: $xlsPath" Green
  Say ("  프리미엄 {0:N2}$ · LME 평균 {1:N2}$ · 환율 평균 {2:N2} → 단가 {3:N2}원/kg (월말환율 적용 {4:N2})" -f $res['프리미엄'], $res['LME 평균'], $res['환율 평균'], $res['단가(원/kg)'], $res['월말환율 적용(원/kg)']) Cyan
  if ($official) { if ([math]::Abs($res['LME 평균'] - $official) -lt 0.01) { Say "  LME 평균이 협회 발표값($official)과 같아요 ✓" Green } else { Say ("  주의: LME 평균 {0:N2}이 협회 발표값 {1}과 달라요 — 빠진 날짜가 없는지 확인" -f $res['LME 평균'], $official) Red } }
  $wb.Close($false); $wb = $null
  Say "`n끝! 엑셀을 엽니다." Cyan
  if (-not $Test) { Start-Process -FilePath $xlsPath; Say "10초 뒤 이 창은 저절로 닫혀요." Green; Start-Sleep -Seconds 10 }
} catch {
  Say "`n오류가 났어요: $($_.Exception.Message)" Red
  Say '이 창 화면을 그대로 캡처해서 Claude에게 보여 주세요. (엑셀 파일은 바뀌지 않았어요 — 저장 전에 멈춤)' Yellow
  if (-not $Test) { [void](Read-Host "`n(캡처한 뒤) Enter를 누르면 창이 닫혀요") }
} finally {
  if ($wb) { try { $wb.Close($false) } catch { } }
  if ($xl) { try { $xl.Quit() } catch { }; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); Start-Sleep -Milliseconds 800 }
  foreach ($id in $mine) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
}
