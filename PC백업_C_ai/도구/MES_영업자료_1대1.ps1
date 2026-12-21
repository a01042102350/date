# MES ↔ 국내영업 일별마감 1대1 대조 (2026-12-14) — 단가 소급·불량·확인 필요로 나누고, MES 금액에서 영업 매출까지 원 단위로 맞춤
#   사용: MES_영업자료_1대1.ps1 -YM 202611        → 월 폴더에 MES_영업_대조.json + "MES-영업 대조 (YYYY년 M월).xlsx"
#         -NoExcel = json만 / -Out 엑셀경로 / -Json json경로 / -DailyFile 일별마감 파일(없으면 가장 최근 것으로 모든 달)
#   영업 확인 사항(같은 제품·LME 단가 변경)은 국내 해외 노빅스개발\MES_영업_확인.csv 에 한 줄씩.  그다음 노빅스_만들기.ps1 · 노빅스_엑셀.ps1 (또는 노빅스_전체.ps1)
param([string]$Out, [int]$YM = 0, [string]$DailyFile, [string]$Json, [string]$ConfirmCsv = 'C:\ai\국내 해외 노빅스개발\MES_영업_확인.csv', [switch]$NoExcel)
# 일별마감 = 영업이 가장 최근에 준 파일 하나로 모든 달을 봄 (영업이 지난달 시트를 고치기도 함 — 2026-12-14 확인: 1월 라인 1칸·7월 부경테크윈 1줄·10월 1칸)
# (일별마감 파일은 아래에서 달을 정한 뒤 그 해 파일로 고름 — 2026-12-14 내년에도 쓰게)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
if (-not $YM) { $YM = [int](@(Get-ChildItem 'C:\ai\국내 해외 노빅스개발' -Directory | ? { $_.Name -match '^\d{6}$' -and @(Get-ChildItem $_.FullName -File -Filter 'mes*월.xls' -ErrorAction SilentlyContinue).Count } | sort Name)[-1].Name) }
$base = "C:\ai\국내 해외 노빅스개발\$YM"
$yy = [math]::Floor($YM / 100); $mNo = $YM % 100; $nextNo = $mNo % 12 + 1; $prevNo = ($mNo + 10) % 12 + 1
if (-not $DailyFile) { $dfs = @(Get-ChildItem -Path "C:\ai\국내 해외 노빅스개발\$($yy)*\$($yy)년 일별마감list.xlsx" -ErrorAction SilentlyContinue | sort LastWriteTime -Descending); if (-not $dfs.Count) { throw "$($yy)년 일별마감list.xlsx 가 '국내 해외 노빅스개발\$($yy)MM' 달 폴더에 없음 — 영업에게 받은 일별마감 파일을 넣을 것" }; $DailyFile = $dfs[0].FullName }   # 그 해 파일 중 가장 최근 것 (해마다 파일이 따로)
if (-not $Json) { $Json = "$base\MES_영업_대조.json" }; if (-not $Out) { $Out = "$base\MES-영업 대조 ($($yy)년 $($mNo)월).xlsx" }
function Num($x) { $d = 0.0; if ([double]::TryParse(("$x" -replace ',', ''), [ref]$d)) { $d } else { $null } }
function PK($x) { ("$x" -replace '[^A-Za-z0-9]', '').ToUpper() }
$kNorm = { param($x) (("$x" -replace '\(주\)|㈜|（주）|주식회사|\(유\)|\s', '' -replace '에스앤티', 'SNT' -replace '디엔솔루션즈', 'DN솔루션즈' -replace '^STX엔진방산$', 'STX엔진제1사업장').ToUpper()) }
function DT($n) { if ($n) { [DateTime]::FromOADate($n).ToString('M"/"d') } else { '' } }

# ---------- 일별마감 한 시트 읽기 (월마감_반영.ps1 과 같은 규칙 + 소급·클레임 찾기) ----------
function Read-DSheet($wb, [string]$sn, [int]$cYM) {
  $nx = ($cYM % 100) % 12 + 1
  $sD = $wb.Worksheets.Item($sn); $dn = $sD.UsedRange.Rows.Count + $sD.UsedRange.Row - 1
  $dHdr = $sD.Range("A1:T1").Value2; $dCarryC = $null; for ($j = 1; $j -le 20; $j++) { if (("$($dHdr[1,$j])" -replace '\s', '') -eq '매출이월여부') { $dCarryC = $j } }
  if (-not $dCarryC) { $dScan = $sD.Range("J2:T$dn").Value2; $best = 0; for ($j = 1; $j -le 11; $j++) { $cntJ = 0; for ($i = 1; $i -le $dn - 1; $i++) { if ("$($dScan[$i,$j])" -match '^\s*\d{1,2}월\s*이월') { $cntJ++ } }; if ($cntJ -gt $best) { $best = $cntJ; $dCarryC = $j + 9 } } }
  $dv = $sD.Range("A1:T$dn").Value2; $dfm = $sD.Range("H1:H$dn").Formula
  $gtRow = 0; $gtN = 0
  for ($i = 2; $i -le $dn; $i++) { if ("$($dfm[$i,1])" -match '^=SUM\((H\d+(?:,H\d+)+)\)') { $n0 = ($matches[1] -split ',').Count; if ($n0 -ge 8 -and $n0 -gt $gtN) { $gtN = $n0; $gtRow = $i } } }
  $script:lastGt = $gtRow
  $covD = @{}; $subK = @{}; $subA = @{}
  for ($i = 2; $i -le $dn; $i++) { if ($gtRow -and $i -gt $gtRow) { break }; if ("$($dfm[$i,1])" -match '^=SUM\(H(\d+)(?::H(\d+))?\)$') { $a1 = [int]$matches[1]; $b1 = if ($matches[2]) { [int]$matches[2] } else { $a1 }; $subA[$i] = $a1; for ($k1 = $a1; $k1 -le $b1; $k1++) { $covD[$k1] = $i }; $subK[(& $kNorm $dv[$a1,2])] = $true } }
  $rowsD = New-Object Collections.ArrayList
  for ($i = 2; $i -le $dn; $i++) {
    if ($gtRow -and $i -gt $gtRow) { break }
    $c0 = "$($dv[$i,2])".Trim(); $d0 = $dv[$i,1]; $pn = "$($dv[$i,4])".Trim()
    $inSubNo = (-not $c0) -and $covD[$i] -and -not ($d0 -is [double]) -and [double](Num $dv[$i,8]) -ne 0
    if ($inSubNo) { $c0 = "$($dv[$subA[$covD[$i]],2])".Trim(); if (-not $pn) { $pn = "$($dv[$i,3])".Trim() } }
    $retroNo = $false
    if (-not ($d0 -is [double]) -and "$($dv[$i,2])|$($dv[$i,3])|$($dv[$i,4])|$($dv[$i,9])" -match '소급' -and [double](Num $dv[$i,8]) -ne 0 -and "$($dfm[$i,1])" -notmatch '^=\+?(SUM|SUBTOTAL)\(|^=\+?H\d+\s*[\+\-]') {
      $cU = if ($c0 -and $c0 -notmatch '소급') { $c0 } else { $u0 = ''; for ($j = $i - 1; $j -ge 2 -and -not $u0; $j--) { $t0 = "$($dv[$j,2])".Trim(); if ($t0 -and $t0 -notmatch '소급') { $u0 = $t0 } }; $u0 }
      if ($cU) { $c0 = $cU; $retroNo = $true; if (-not $pn) { $pn = @(@("$($dv[$i,3])".Trim(), "$($dv[$i,2])".Trim()) | ? { $_ })[0] } }
    }
    $advNo = "$($dv[$i,3])|$($dv[$i,4])" -match '선급금' -and [double](Num $dv[$i,8]) -ne 0 -and "$($dfm[$i,1])" -notmatch '^=\+?(SUM|SUBTOTAL)\('
    if ($advNo -and -not $c0) { $u0 = ''; for ($j = $i - 1; $j -ge 2 -and -not $u0; $j--) { $u0 = "$($dv[$j,2])".Trim() }; $c0 = $u0 }
    if (-not $c0) { continue }
    if (-not $retroNo -and -not $advNo -and -not ($d0 -is [double]) -and -not $pn) { continue }
    $k0 = & $kNorm $c0
    $ymD = if ($d0 -is [double]) { $dd = [DateTime]::FromOADate($d0); $dd.Year * 100 + $dd.Month } else { 0 }
    $b0 = "$($dv[$i,9])".Trim(); $q0 = [double](Num $dv[$i,6]); $a0 = [double](Num $dv[$i,8]); $u0 = [double](Num $dv[$i,7])
    $dKv = if ($dCarryC) { "$($dv[$i,$dCarryC])".Trim() } else { '' }
    $ex0 = (@(10, 11, 12, 13) | ? { $_ -ne $dCarryC } | % { "$($dv[$i,$_])".Trim() } | ? { $_ -and -not (Num $_) }) -join ' '   # J~M 글자 메모 (숫자 빼고)
    $txR = "$($dv[$i,3])|$($dv[$i,4])|$b0|$ex0"
    $isBd = "$($dv[$i,8])$b0" -match '불량\s*대체'
    $cat = if ($retroNo) { 'retro' }
           elseif ($b0 -match '불량반출' -and -not ($covD[$i] -and $a0 -ne 0)) { 'bad' }   # 소계 안 금액 있는 불량반출(6월 엘에스엠트론 478행 -2,166,183 = 세금계산서에 들어감)은 매출 차감 → 아래 규칙(마이너스 = 반품)
           elseif ($b0 -match "^$($nx)월\s*이월" -or $dKv -match "^$($nx)월\s*이월") { 'carry' }
           elseif ($isBd) { if ($ymD -eq $cYM) { 'cur' } elseif ($ymD) { 'prev' } else { 'nodate' } }
           elseif ($advNo) { 'cur' }
           elseif ($subK[$k0] -and -not $covD[$i]) { 'carry' }
           elseif ($txR -match '클레임|크레임|CLAIM') { 'claim' }
           elseif ($txR -match '소급' -or $u0 -lt 0 -or $b0 -match "^'?\d{2}/\d{1,2}\s*~?$") { 'retro' }
           elseif ($a0 -lt 0 -or $q0 -lt 0) { 'ret' } elseif ($ymD -eq $cYM) { 'cur' } elseif ($ymD) { 'prev' } else { 'nodate' }
    $tx0 = "$($dv[$i,2])|$($dv[$i,3])|$($dv[$i,4])|$($dv[$i,9])"
    $ek0 = if ($tx0 -match '금형|목형|패턴|툴링|TOOLING|중자\s*(금형|수정)|중자비') { '금형' } elseif ($tx0 -match '개발|샘플|SAMPLE|PPAP') { '샘플' } elseif ($tx0 -match '선급금') { '선급금' } else { '' }
    [void]$rowsD.Add([pscustomobject]@{ Side = 'D'; Ym = $cYM; R = $i; Cust = $c0; Key = $k0; D = $(if ($d0 -is [double]) { [math]::Floor($d0) } else { $null }); Nm = "$($dv[$i,3])".Trim(); Pn = $pn; P = (PK $pn)
      Q = $q0; U = $u0; A = $(if ($isBd) { 0.0 } else { $a0 }); Bd = $isBd; B = $b0; Ex = $ex0; Carry = $dKv; Cat = $cat; Etc = $ek0; Used = $false; YenU = $(if (Num $dv[$i,10]) { [double](Num $dv[$i,10]) } elseif (Num $dv[$i,9]) { [double](Num $dv[$i,9]) } else { $null }); Rate = (Num $dv[$i,12]); LowU = $false })
  }
  , $rowsD
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AskToUpdateLinks = $false
try {
  # ---------- MES (결과 파일 mesN월 시트, 국내 줄 = 신코·코마츠 포함) ----------
  $wbM = $xl.Workbooks.Open("$base\mes$($mNo)월.xls", 0, $true)
  $sM = $wbM.Worksheets.Item("mes$($mNo)월"); $ur = $sM.UsedRange; $mv = $ur.Value2; $mn = $ur.Rows.Count; $mc = $ur.Columns.Count
  $HdM = @{}; for ($j = 1; $j -le $mc; $j++) { $h = "$($mv[1,$j])".Trim(); if ($h -and -not $HdM.ContainsKey($h)) { $HdM[$h] = $j } }
  $wbM.Close($false)
  $mes = @()
  for ($r = 2; $r -le $mn; $r++) {
    if ("$($mv[$r,$HdM['구분']])".Trim() -ne '국내') { continue }
    $cu = "$($mv[$r,$HdM['고객사']])".Trim(); if (-not $cu) { continue }
    $d0 = $mv[$r,$HdM['출고일']]; $a0 = Num $mv[$r,$HdM['금액']]
    $mes += [pscustomobject]@{ Side = 'M'; Row = $r; NO = "$($mv[$r,$HdM['NO']])"; Cust = $cu; Key = (& $kNorm $cu); D = $(if ($d0 -is [double]) { [math]::Floor($d0) } else { $null })
      Nm = "$($mv[$r,$HdM['품명']])".Trim(); Pn = "$($mv[$r,$HdM['품번']])".Trim(); P = (PK $mv[$r,$HdM['품번']]); Q = [double](Num $mv[$r,$HdM['출고수량']]); U = [double](Num $mv[$r,$HdM['단가']])
      A = $(if ($null -eq $a0) { 0.0 } else { [double]$a0 }); Blank = ($null -eq $a0 -or $a0 -eq 0); Lot = "$($mv[$r,$HdM['출고Lot']])".Trim(); Memo = "$($mv[$r,$HdM['메모']])".Trim(); Used = $false }
  }
  "MES 국내 줄: $($mes.Count)"

  # ---------- 일별마감 (월마감_반영.ps1 과 같은 읽기 규칙) ----------
  $closeYM = $YM; $dSheet = "$($YM - 200000)"
  $wbD = $xl.Workbooks.Open($DailyFile, 0, $true)
  "일별마감 파일: $DailyFile"
  $sheetNames = @($wbD.Worksheets | % Name)
  $daily = Read-DSheet $wbD $dSheet $closeYM
  $gtRow = $script:lastGt
  # 사람이 정한 '다음 달 이월' (목록_참고\국내기타_지정.csv 종류 '…이월' = 월마감_반영.ps1과 같은 목록, 2026-12-14 사용자: 3월 맥시스·영창이엔지 → 4월)
  $dEtcF = 'C:\ai\매월 매출마감 자료만들기\목록_참고\국내기타_지정.csv'
  if (Test-Path $dEtcF) {
    foreach ($o0 in @(Import-Csv $dEtcF -Encoding UTF8 | ? { "$($_.매출월)".Trim() -eq "$closeYM" -and "$($_.종류)" -match '이월' })) {
      $rs0 = @("$($o0.일별마감행)" -split '[;,\s]+' | ? { $_ -match '^\d+$' } | % { [int]$_ }); $kc0 = & $kNorm $o0.거래처
      $hit0 = @($daily | ? { $rs0 -contains $_.R })
      foreach ($x in $hit0) {
        if (-not ($x.Key.StartsWith($kc0) -or $kc0.StartsWith($x.Key))) { throw "국내기타_지정.csv: $closeYM 일별마감 $($x.R)행 거래처 '$($x.Cust)'가 목록의 '$($o0.거래처)'와 다름 → 일별마감 줄이 바뀌었는지 확인" }
        $x.Cat = 'carry'; $x.Carry = "$($nextNo)월 이월(정함 $("$($o0.정한날)".Trim()))"; $x.B = (@("정함: $("$($o0.사유)".Trim())") + @($(if ($x.B) { $x.B }))) -join ' / '
      }
      if ($hit0.Count -ne $rs0.Count) { throw "국내기타_지정.csv: $closeYM $($o0.거래처) 일별마감 $($o0.일별마감행)행 중 $($hit0.Count)줄만 찾음" }
      "사람이 정한 다음 달 이월: $($o0.거래처) 일별마감 $($o0.일별마감행)행"
    }
    # 종류 '금액 고침' (2026-12-21 사용자, 월마감_반영.ps1과 같은 목록): 일별마감 한 줄 금액을 목록의 '금액'으로 (1월 현대로템 방산 81행 -9,251,388 → -9,251,387)
    foreach ($o0 in @(Import-Csv $dEtcF -Encoding UTF8 | ? { "$($_.매출월)".Trim() -eq "$closeYM" -and "$($_.종류)" -match '금액 고침' })) {
      $rs0 = @("$($o0.일별마감행)" -split '[;,\s]+' | ? { $_ -match '^\d+$' } | % { [int]$_ }); $kc0 = & $kNorm $o0.거래처
      $hit0 = @($daily | ? { $rs0 -contains $_.R })
      if ($rs0.Count -ne 1 -or $hit0.Count -ne 1) { throw "국내기타_지정.csv: $closeYM '금액 고침'은 일별마감 한 줄만 적음 ($($o0.거래처) $($o0.일별마감행)행, 찾은 줄 $($hit0.Count))" }
      $x = $hit0[0]; if (-not ($x.Key.StartsWith($kc0) -or $kc0.StartsWith($x.Key))) { throw "국내기타_지정.csv: $closeYM 일별마감 $($x.R)행 거래처 '$($x.Cust)'가 목록의 '$($o0.거래처)'와 다름 → 일별마감 줄이 바뀌었는지 확인" }
      $am0 = [double]("$($o0.금액)" -replace '[,\s원]', ''); $old0 = [double]$x.A; $x.A = $am0
      $x.B = (@("금액 고침($("$($o0.정한날)".Trim())): 일별마감 $('{0:N0}' -f $old0)원 → $('{0:N0}' -f $am0)원, $("$($o0.사유)".Trim())") + @($(if ($x.B) { $x.B }))) -join ' / '
      "사람이 정한 일별마감 금액 고침: $($o0.거래처) $($x.R)행 $('{0:N0}' -f $old0) → $('{0:N0}' -f $am0)"
    }
  }
  # 소급 줄 맞춰 보기용 — 지난 12달 시트
  $hist = @{}   # 숫자 열쇠 → 보통 표 (ordered 는 숫자를 순번으로 읽음)
  for ($k = 12; $k -ge 1; $k--) { $hy = [DateTime]::new($yy, $mNo, 1).AddMonths(-$k); $hym = $hy.Year * 100 + $hy.Month; $hsn = '{0:00}{1:00}' -f ($hy.Year % 100), $hy.Month; if ($sheetNames -contains $hsn) { $hist[$hym] = Read-DSheet $wbD $hsn $hym } }
  $wbD.Close($false)
  "일별마감 줄: $($daily.Count) (총합계 $gtRow 행 위) / 지난 시트 $($hist.Count)장: $((@($hist.Keys | sort) | % { $_ % 10000 }) -join ',')"
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); [GC]::Collect() }

# ---------- 표시 없는 소급 줄 찾기: 그 품목 평소 단가의 25%도 안 되는 단가 (8월 대호 58개 × 2,911원 등) ----------
$allD = @($daily) + @($hist.Values | % { $_ })
$refU = @{}
foreach ($g0 in @($allD + @($mes) | ? { $_.P -and $_.Q -gt 0 -and $_.U -gt 0 -and ($_.Side -eq 'M' -or $_.Cat -in 'cur', 'prev', 'nodate', 'carry') -and -not $_.Bd } | group P)) { $us = @($g0.Group | % U | sort); $refU[$g0.Name] = [pscustomobject]@{ U = $us[[math]::Floor(($us.Count - 1) / 2)]; N = $us.Count } }
function RefPrice($p) {
  if (-not $p) { return $null }; if ($refU.ContainsKey($p) -and $refU[$p].N -ge 2) { return $refU[$p].U }
  $c = @($refU.Keys | ? { $_.Length -ge 8 -and $p.Length -ge 8 -and ($_.StartsWith($p) -or $p.StartsWith($_)) } | sort { - $refU[$_].N }); if ($c.Count) { return $refU[$c[0]].U }
  if ($refU.ContainsKey($p)) { return $refU[$p].U }; $null }
$lowN = 0
foreach ($d in $allD) { if ($d.Cat -in 'cur', 'prev', 'nodate', 'ret' -and $d.U -gt 0 -and $d.Q -ne 0 -and -not $d.Bd -and "$($d.B) $($d.Ex)" -notmatch 'Replacement|교체') { $rp = RefPrice $d.P; if ($rp -and $d.U -lt 0.25 * $rp) { $d.Cat = 'retro'; $d.LowU = $true; if ($d.Ym -eq $YM) { $lowN++ } } } }
"표시 없이 단가가 아주 작은 줄 → 소급으로 봄: 이번 달 $lowN 줄"

# ---------- 거래처 묶기 (월마감 도구와 같은 규칙) ----------
$groups = [ordered]@{}
foreach ($x in $mes) { if (-not $groups.Contains($x.Key)) { $groups[$x.Key] = [pscustomobject]@{ Name = $x.Cust; DName = ''; M = (New-Object Collections.ArrayList); D = (New-Object Collections.ArrayList) } }; [void]$groups[$x.Key].M.Add($x) }
$cand = { param($key) $h0 = @($groups.Keys | ? { $_ -eq $key }); if (-not $h0.Count -and $key.Length -ge 2) { $h0 = @($groups.Keys | ? { $_.Length -ge 2 -and ($_.StartsWith($key) -or $key.StartsWith($_)) -and $groups[$_].M.Count }) }; $h0 }
$pend = @()
foreach ($x in $daily) { $cg = @(& $cand $x.Key); if ($cg.Count -eq 1) { [void]$groups[$cg[0]].D.Add($x) } elseif ($cg.Count -gt 1) { $pend += $x } else { $gk = "D:$($x.Key)"; if (-not $groups.Contains($gk)) { $groups[$gk] = [pscustomobject]@{ Name = $x.Cust; DName = ''; M = (New-Object Collections.ArrayList); D = (New-Object Collections.ArrayList) } }; [void]$groups[$gk].D.Add($x) } }
foreach ($pg in @($pend | group Key)) { $cg = @(@(& $cand $pg.Name) | ? { -not $groups[$_].D.Count }); $gk = if ($cg.Count -eq 1) { $cg[0] } else { "D:$($pg.Name)" }; if (-not $groups.Contains($gk)) { $groups[$gk] = [pscustomobject]@{ Name = $pg.Group[0].Cust; DName = ''; M = (New-Object Collections.ArrayList); D = (New-Object Collections.ArrayList) } }; foreach ($x in $pg.Group) { [void]$groups[$gk].D.Add($x) } }
foreach ($g in $groups.Values) { $g.DName = (@($g.D | % Cust | select -Unique) -join ', ') }

# ---------- 줄 짝짓기 ----------
$monthStart = [DateTime]::new($yy, $mNo, 1).ToOADate(); $monthEnd = [DateTime]::new($yy, $mNo, 1).AddMonths(1).ToOADate()
function InMon($n) { $null -ne $n -and $n -ge $monthStart -and $n -lt $monthEnd }
function Lev1([string]$a, [string]$b) {   # 한 글자만 다름(빠짐·더함·바뀜)
  if ($a -eq $b) { return $true }; if ([math]::Abs($a.Length - $b.Length) -gt 1) { return $false }
  if ($a.Length -eq $b.Length) { $n = 0; for ($i = 0; $i -lt $a.Length; $i++) { if ($a[$i] -ne $b[$i]) { $n++ } }; return ($n -le 1) }
  $s = if ($a.Length -lt $b.Length) { $a } else { $b }; $l = if ($a.Length -lt $b.Length) { $b } else { $a }
  for ($i = 0; $i -lt $l.Length; $i++) { if ($l.Remove($i, 1) -eq $s) { return $true } }; $false }
function NmK([string]$s) { ($s -replace '[^0-9A-Za-z가-힣]', '').ToUpper() }
function SameItem($m, $d) {
  # 한쪽 품번이 비어 있으면(1월 명화·브이텍스 영업 자료) 품명이 글자 그대로 같을 때만 같은 품목 (2026-12-14)
  if (-not $m.P -or -not $d.P) { $a0 = NmK $m.Nm; $b0 = NmK $d.Nm; return ($a0.Length -ge 3 -and $a0 -eq $b0) }
  if ($m.P -eq $d.P) { return $true }; $s = if ($m.P.Length -le $d.P.Length) { $m.P } else { $d.P }; $l = if ($m.P.Length -le $d.P.Length) { $d.P } else { $m.P }; if ($s.Length -ge 5 -and $l.Contains($s)) { return $true }
  # 숫자 부분(8자리 이상)이 같으면 같은 품목 — STX 'R' 붙이는 자리 다름(8810110401R ↔ 3270-R8810110401)
  $dm = @([regex]::Matches($m.P, '\d{8,}') | % Value); $dd = @([regex]::Matches($d.P, '\d{8,}') | % Value); if (@($dm | ? { $dd -contains $_ }).Count) { return $true }
  # 한 글자 오타 (맥시스 PGS11110 ↔ PGS1110)
  ($s.Length -ge 6 -and (Lev1 $m.P $d.P)) }
function DayGap($a, $b) { if ($null -eq $a -or $null -eq $b) { 999 } else { [math]::Abs($a - $b) } }
function SameMon($a, $b) { if ($null -eq $a -or $null -eq $b) { return $false }; $x1 = [DateTime]::FromOADate($a); $x2 = [DateTime]::FromOADate($b); ($x1.Year -eq $x2.Year -and $x1.Month -eq $x2.Month) }
function Find-Subset($target, $cands) {   # 수량 합이 target 인 2줄 이상 묶음 (앞 10줄 안에서)
  $c = @($cands | select -First 10); $n = $c.Count
  for ($mask = 1; $mask -lt [math]::Pow(2, $n); $mask++) { $sel = @(for ($b = 0; $b -lt $n; $b++) { if ($mask -band (1 -shl $b)) { $c[$b] } }); if ($sel.Count -ge 2 -and [math]::Abs((($sel | measure Q -Sum).Sum) - $target) -lt 0.001) { return , $sel } }
  $null }
$pairEligible = { param($d) $d.Cat -in 'cur', 'carry', 'prev', 'nodate', 'bad' -and -not $d.Used -and $d.Etc -ne '금형' }
$matches_ = New-Object Collections.ArrayList
function Add-Match($gk, $ms, $ds, [switch]$PnDiff) { foreach ($o in @($ms) + @($ds)) { $o.Used = $true }; [void]$matches_.Add(@{ G = $gk; Ms = @($ms | sort D, Row); Ds = @($ds | sort D, R); PnDiff = [bool]$PnDiff; Sub = (New-Object Collections.ArrayList) }) }
foreach ($gk in @($groups.Keys)) {
  $g = $groups[$gk]; $Ms = @($g.M | sort D, Row); $Ds = @($g.D)
  $freeM = { @($Ms | ? { -not $_.Used }) }
  $ex = { param($a, $b) if ($a.P -eq $b.P) { 0 } else { 1 } }
  # 1) 같은 품목 · 같은 수량 · 같은 날
  foreach ($m in & $freeM) { $c = @($Ds | ? { (& $pairEligible $_) -and (SameItem $m $_) -and $_.Q -eq $m.Q -and $_.D -eq $m.D } | sort { & $ex $m $_ }, R); if ($c.Count) { Add-Match $gk @($m) @($c[0]) } }
  $subPass = { param($gap)
    foreach ($m in & $freeM) { $c = @($Ds | ? { (& $pairEligible $_) -and (SameItem $m $_) -and (DayGap $m.D $_.D) -le $gap -and (SameMon $m.D $_.D) } | sort { & $ex $m $_ }, { DayGap $m.D $_.D }, R); $hit = Find-Subset $m.Q $c; if ($hit) { Add-Match $gk @($m) $hit } }
    foreach ($d in @($Ds | ? { & $pairEligible $_ })) { $c = @($Ms | ? { -not $_.Used -and (SameItem $_ $d) -and (DayGap $d.D $_.D) -le $gap -and (SameMon $d.D $_.D) } | sort { & $ex $_ $d }, { DayGap $d.D $_.D }, Row); $hit = Find-Subset $d.Q $c; if ($hit) { Add-Match $gk $hit @($d) } }
  }
  & $subPass 0   # 같은 날 나눠 적은 것 먼저 (STX 팽창탱크 11/4 1+2 = MES 3)
  # 2) 같은 품목 · 같은 수량 · 같은 달 안 가장 가까운 날
  foreach ($m in & $freeM) { $c = @($Ds | ? { (& $pairEligible $_) -and (SameItem $m $_) -and $_.Q -eq $m.Q -and (SameMon $m.D $_.D) } | sort { & $ex $m $_ }, { DayGap $m.D $_.D }, R); if ($c.Count) { Add-Match $gk @($m) @($c[0]) } }
  # 3) 나눠 적은 것 — 3일 안 → 같은 달
  & $subPass 3; & $subPass 31
  # 4) 한 품목의 남은 줄 전부: MES 수량 합 = 영업 같은 달 수량 합이면 한 묶음 (STX 8810901638: MES 1줄 44개 = 영업 9줄)
  foreach ($m in & $freeM) { if ($m.Used) { continue }
    $mm = @($Ms | ? { -not $_.Used -and $_.P -eq $m.P }); $dd = @($Ds | ? { (& $pairEligible $_) -and (SameItem $m $_) -and (SameMon $m.D $_.D) })
    if ($dd.Count -and [math]::Abs((($mm | measure Q -Sum).Sum) - (($dd | measure Q -Sum).Sum)) -lt 0.001) { Add-Match $gk $mm $dd } }
  # 5) 같은 품목 · 같은 수량 · 다른 달(40일 안)
  foreach ($m in & $freeM) { $c = @($Ds | ? { (& $pairEligible $_) -and (SameItem $m $_) -and $_.Q -eq $m.Q -and (DayGap $m.D $_.D) -le 40 } | sort { DayGap $m.D $_.D }, R); if ($c.Count) { Add-Match $gk @($m) @($c[0]) } }
  # 6) 같은 품목인데 수량이 다름 → 같은 달 안 가까운 날
  foreach ($m in & $freeM) { $c = @($Ds | ? { (& $pairEligible $_) -and (SameItem $m $_) -and (SameMon $m.D $_.D) } | sort { DayGap $m.D $_.D }, R); if ($c.Count) { Add-Match $gk @($m) @($c[0]) } }
  # 7) 품번이 달라도 3일 안 · 같은 수량 · 같은 단가 → 같은 출고로 봄
  foreach ($m in & $freeM) { $c = @($Ds | ? { (& $pairEligible $_) -and $_.Q -eq $m.Q -and (DayGap $m.D $_.D) -le 3 -and [math]::Abs($_.U - $m.U) -lt 1 } | sort { DayGap $m.D $_.D }, R); if ($c.Count) { Add-Match $gk @($m) @($c[0]) -PnDiff } }
  # 8) 품번이 달라도 같은 날 · 같은 수량
  foreach ($m in & $freeM) { $c = @($Ds | ? { (& $pairEligible $_) -and $_.Q -eq $m.Q -and $_.D -eq $m.D }); if ($c.Count) { Add-Match $gk @($m) @($c[0]) -PnDiff } }
  # 9) MES가 한 출고를 두 품목으로 적은 것 (맥시스 하우징 + 내피 = 영업 한 줄, 영업 단가 = 두 단가 합)
  foreach ($m in & $freeM) {
    foreach ($x in @($matches_ | ? { $_.G -eq $gk -and $_.Ms.Count -and $_.Ds.Count })) {
      if (@($x.Ms | ? { $_.D -eq $m.D -and $_.Q -eq $m.Q }).Count -and -not (SameItem $x.Ms[0] $m)) {
        $uD = [double](@($x.Ds | % U | sort -Descending)[0]); $uM = [double]((@($x.Ms | ? { $x.Sub -notcontains $_ }) | % U | measure -Sum).Sum) + ((@($x.Sub) | % U | measure -Sum).Sum) + $m.U
        if ([math]::Abs($uD - $uM) -lt 1) { $m.Used = $true; $x.Ms = @($x.Ms) + @($m); [void]$x.Sub.Add($m); break }
      }
    }
  }
  foreach ($m in & $freeM) { [void]$matches_.Add(@{ G = $gk; Ms = @($m); Ds = @(); Sub = (New-Object Collections.ArrayList) }) }
  foreach ($d in @($Ds | ? { -not $_.Used })) { [void]$matches_.Add(@{ G = $gk; Ms = @(); Ds = @($d); Sub = (New-Object Collections.ArrayList) }) }
}

# ---------- 판정 · 쉬운 말 설명 ----------
$nLab = "$($nextNo)월"; $mLab = "$($mNo)월"; $pLab = "$($prevNo)월"
$monthStart = [DateTime]::new($yy, $mNo, 1).ToOADate()
function ML($n) { if ($n) { "$([DateTime]::FromOADate($n).Month)월" } else { '' } }
$res = foreach ($x in $matches_) {
  $Ms = @($x.Ms); $Ds = @($x.Ds); $g = $groups[$x.G]
  $jp = ($x.G -match '^(신코|코마츠)$')   # 일본: MES 원화(엔화×8.5) / 영업 자료 엔화
  $mq = [double]((@($Ms | ? { @($x.Sub) -notcontains $_ }) | measure Q -Sum).Sum); $ma = [double](($Ms | measure A -Sum).Sum); $dq = [double](($Ds | measure Q -Sum).Sum); $da = [double](($Ds | measure A -Sum).Sum)
  $first = if ($Ms.Count) { $Ms[0] } else { $Ds[0] }
  $why = @(); $kind = ''; $lvl = 0   # 0 같음(색 없음) · 1 다르지만 정상(연한 파랑) · 2 확인 부탁(노랑)
  $carry = @($Ds | ? { $_.Cat -eq 'carry' }).Count -gt 0
  if ($Ms.Count -and $Ds.Count) {
    $bdD = @($Ds | ? { $_.Bd }).Count; $bdM = @($Ms | ? { $_.Blank }).Count; $repM = @($Ms | ? { $_.Memo -match 'Replacement' }).Count
    if ($jp -and [math]::Abs($mq - $dq) -lt 0.001 -and -not ($repM -and $bdM)) {
      # 일본: MES = 엔화 × 8.5원(고정), 영업 = 엔화 × 그날 환율 → 엔화 단가끼리 비교
      $muY = @($Ms | % { [math]::Round($_.U / 8.5, 2) } | select -Unique); $duY = @($Ds | % YenU | select -Unique); $rt = @($Ds | % Rate | ? { $_ } | select -Unique)
      $sameY = (@($duY | ? { $null -ne $_ -and @($muY | ? { [math]::Abs($_ - $duY[0]) -lt 1 }).Count }).Count -eq $duY.Count) -and $duY.Count -eq 1 -and $muY.Count -eq 1 -and [math]::Abs($muY[0] - $duY[0]) -lt 1
      if ($sameY) { $kind = '같음 (엔화 단가 같음)'; $lvl = 1; $why += "엔화 단가 같음({0:N0}엔). 원화 차이는 환율 차이뿐 — MES는 1엔 = 8.5원 고정, 영업은 그날 환율 {1}원 (정상)" -f $muY[0], (($rt | % { '{0:0.0000}' -f $_ }) -join '·') }
      else { $kind = '엔화 단가 다름'; $lvl = 1; $why += "MES 엔화 단가 {0}엔(원화 ÷ 8.5) / 영업 {1}엔 — 신코는 출하마다 엔화 단가가 달라 MES 한 단가와 어긋남 (출하기준 금액변동, 정상으로 봄). 환율도 다름(MES 8.5원 고정, 영업 {2}원)" -f (($muY | % { '{0:N0}' -f $_ }) -join '·'), (($duY | % { '{0:N0}' -f $_ }) -join '·'), (($rt | % { '{0:0.0000}' -f $_ }) -join '·') }
    }
    elseif ([math]::Abs($mq - $dq) -lt 0.001 -and [math]::Abs($ma - $da) -lt 1) { $kind = '같음' }
    elseif ([math]::Abs($mq - $dq) -lt 0.001) {
      if ($repM -and $bdM) { $kind = '교체품'; $lvl = 1; $why += "MES는 교체품(Replacement)이라 금액 없음, 영업 자료는 {0:N0}{1} → 교체품 청구 여부 참고" -f $da, $(if ($jp) { '엔' } else { '원' }) }
      elseif ($bdD -and -not $bdM -and $ma -gt 0) { $kind = '불량대체 다름'; $lvl = 2; $why += "영업 자료는 불량대체(0원)인데 MES에는 금액 {0:N0}원이 들어가 있음 → MES 금액을 비워야 하는지 확인 부탁" -f $ma }
      elseif ($bdM -and -not $bdD -and $da -gt 0) { $kind = '불량대체 다름'; $lvl = 2; $why += "MES는 금액이 비어 있음(불량대체)인데 영업 자료는 {0:N0}원 청구 → 어느 쪽이 맞는지 확인 부탁" -f $da }
      else {
        $mu = @($Ms | % U | select -Unique); $du = @($Ds | % U | select -Unique)
        $kind = '단가 다름'; $lvl = 2
        $why += "수량은 같은데 단가가 다름: MES {0}원 / 영업 {1}원 (1개당 {2:N0}원 차이) → 어느 단가가 맞는지 확인 부탁" -f (($mu | % { '{0:N0}' -f $_ }) -join '·'), (($du | % { '{0:N0}' -f $_ }) -join '·'), [math]::Abs(($da - $ma) / [math]::Max($mq, 1))
      }
    } else {
      $kind = '수량 다름'; $lvl = 2
      $why += "수량이 다름: MES {0:N0}개 / 영업 {1:N0}개 ({2:+#,##0;-#,##0}개) → 출고 수량 확인 부탁" -f $mq, $dq, ($dq - $mq)
    }
    $nmM = ($Ms[0].Nm -replace '[^0-9A-Za-z가-힣]', '').ToUpper(); $nmD = ($Ds[0].Nm -replace '[^0-9A-Za-z가-힣]', '').ToUpper()
    $nmSame = ($nmM -and $nmD -and ($nmM.Contains($nmD) -or $nmD.Contains($nmM)))
    if ($x.PnDiff -and -not $nmSame -and -not $Ds[0].P -and $kind -like '같음*') { $why += "영업 자료에 품번이 비어 있고 품명 표기가 다름(MES '{0}' {1} / 영업 '{2}') — 같은 날짜(3일 안)·수량·단가라 같은 출고로 짝지음, 금액 차이 없음" -f $Ms[0].Pn, $Ms[0].Nm, $Ds[0].Nm; $kind = '같음 (영업 품번 빈칸)'; $lvl = [math]::Max($lvl, 1) }
    elseif ($x.PnDiff -and -not $nmSame) { $why += "품번·품명이 다름: MES '{0}' {1} / 영업 '{2}' {3} (같은 날·같은 수량·같은 단가라 같은 출고로 짝지음) → 어느 품번이 맞는지 확인 부탁" -f $Ms[0].Pn, $Ms[0].Nm, $Ds[0].Pn, $Ds[0].Nm; $lvl = 2; if ($kind -like '같음*') { $kind = '품번·품명 다름' } }
    elseif ($x.PnDiff -or ($Ms[0].P -ne $Ds[0].P -and -not $Ds[0].P.Contains($Ms[0].P) -and -not $Ms[0].P.Contains($Ds[0].P))) { $why += "품번 적는 법이 다름: MES '{0}' / 영업 '{1}'" -f $Ms[0].Pn, $Ds[0].Pn; if ($kind -eq '같음') { $kind = '같음 (품번 표기만 다름)'; $lvl = [math]::Max($lvl, 1) } }
    if (@($x.Sub).Count) { $why += "MES는 한 출고를 {0}줄로 나눠 적음({1}) — 영업 단가 = MES 단가 합" -f $Ms.Count, ((@($Ms | % Nm | select -Unique)) -join ' + ') }
    $mdS = @($Ms | % D | select -Unique); $ddS = @($Ds | % D | select -Unique)
    if (($mdS -join ',') -ne ($ddS -join ',')) {
      $mMon = @($Ms | % { ML $_.D } | select -Unique); $dMon = @($Ds | % { ML $_.D } | select -Unique)
      $diffMon = ($mMon -join ',') -ne ($dMon -join ',')
      $why += "날짜가 다름: MES 출고 {0} / 영업 출하 {1}{2}" -f (($mdS | % { DT $_ }) -join '·'), (($ddS | % { DT $_ }) -join '·'), $(if ($diffMon) { ' → 달이 달라 어느 달 출고인지 확인 부탁' } else { ' (같은 달 안)' })
      if ($diffMon) { $lvl = 2; if ($kind -like '같음*') { $kind = '달이 다름' } }
      elseif ($kind -like '같음*') { $kind = '같음 (날짜만 다름)'; $lvl = [math]::Max($lvl, 1) }
    }
    if ($Ms.Count -gt 1 -or $Ds.Count -gt 1) { $why += "MES {0}줄 = 영업 {1}줄 (나눠 적었을 뿐 수량 합으로 맞춤)" -f $Ms.Count, $Ds.Count }
    if ($carry) { $why += "영업 자료에서 $nLab 매출로 넘김(이월) — $mLab 출고, $nLab 계산서 (정상)"; if ($lvl -eq 0) { $lvl = 1 } }
    if ($bdD -and $bdM) { $why += '불량대체 (양쪽 다 금액 없음, 정상)' }
  } elseif ($Ms.Count) {
    $m = $Ms[0]
    if ($m.Memo -match 'Replacement') { $kind = '교체품'; $lvl = 1; $why += '교체품(Replacement)이라 금액 없음 (정상)' }
    else { $kind = 'MES에만 있음'; $lvl = 2; $why += "MES에는 $mLab 출고가 있는데 영업 일별마감 $dSheet 시트에 같은 줄이 없음 → 일별마감 누락인지, MES 잘못 입력인지 확인 부탁" }
  } else {
    $d = $Ds[0]; $old = ($null -ne $d.D -and $d.D -lt $monthStart)
    if ($d.Cat -eq 'ret') { $kind = '반품'; $lvl = 1; $why += '반품(마이너스) — MES에는 반품을 적지 않음 (정상)' }
    elseif ($d.Cat -eq 'retro') { $kind = '단가 소급'; $lvl = 1; $why += $(if ($d.LowU) { "단가 소급 — 표시는 없지만 1개 {0:N0}원으로 평소 단가({1:N0}원)의 {2:0.0}%라 소급으로 봄. 물건 출고가 아니라 MES에 없음" -f $d.U, (RefPrice $d.P), (100 * $d.U / (RefPrice $d.P)) } else { '단가 소급 — 물건 출고가 아니라 MES에 없음 (정상)' }) }
    elseif ($d.Cat -eq 'claim') { $kind = '불량 클레임'; $lvl = 1; $why += "불량 클레임 — 불량 때문에 돈으로 깎아 준 것('$((@($d.B, $d.Ex) | ? { $_ }) -join ' ')'). 물건 출고가 아니라 MES에 없음" }
    elseif ($d.Cat -eq 'bad') { $kind = '불량반출'; $lvl = 1; $why += '불량반출 (참고)' }
    elseif ($d.Etc -eq '금형') { $kind = '금형비·목형'; $lvl = 1; $why += '금형비·목형 등 물건 출고가 아니라 MES에 없음 (정상으로 봄)' }
    elseif ($d.Etc -eq '선급금') { $kind = '선급금'; $lvl = 1; $why += '선급금 — 물건 출고가 아님 (정상)' }
    elseif ($null -eq $d.D -and $d.Q -eq 0) { $kind = '비용 정산 등'; $lvl = 1; $why += "출하일·수량 없는 줄('$($d.Nm)', $('{0:N0}' -f $d.A)원) — 물건 출고가 아니라 MES에 없음 (정상으로 봄)" }
    elseif ($old -and $d.Cat -eq 'carry') { $kind = "예전 출고 · $nLab 로 이월"; $lvl = 1; $why += "$(ML $d.D) 출고분인데 아직 계산서 전이라 $nLab 로 넘김 — MES에는 $(ML $d.D) 출고로 있음 (정상)" }
    elseif ($old) { $kind = "$(ML $d.D) 출고분"; $lvl = 1; $why += "$(ML $d.D) 출고 → $mLab 계산서 — MES에는 $(ML $d.D) 출고로 있음 (정상)" }
    elseif ($null -eq $d.D -and -not $d.Bd) { $kind = '출하일 없음'; $lvl = 2; $why += "영업 일별마감에 출하일이 비어 있는 줄 — 언제 나간 것인지 알 수 없고 MES $mLab 출고에도 없음 → 출하일 확인 부탁 (지난달 이전 출고분일 수 있음)" }
    elseif ($d.Bd) { $kind = '불량대체 (영업에만)'; $lvl = 2; $why += "영업 자료에 불량대체 {0:N0}개가 있는데 MES에 출고가 없음 → MES 출고 입력이 빠졌는지 확인 부탁" -f $d.Q }
    else { $kind = '영업 자료에만 있음'; $lvl = 2; $why += "영업 일별마감에는 $mLab 출하가 있는데 MES에 같은 줄이 없음 → MES 출고 입력이 빠졌는지(또는 품번이 다른지) 확인 부탁"; if ($d.Cat -eq 'carry') { $why += "$nLab 매출로 넘김(이월)" } }
  }
  [pscustomobject]@{ G = $x.G; Cust = $g.Name; Ms = $Ms; Ds = $Ds; Kind = $kind; Lvl = $lvl; Why = ($why -join ' / '); Jp = $jp
    MQ = $mq; MA = $ma; DQ = $dq; DA = $da; SortP = $(if ($first.P) { $first.P } else { 'ZZZ' }); SortD = $(if ($null -ne $first.D) { $first.D } else { 99999 }) }
}
# 빠진 줄 점검
$nM = [int](($res | % { $_.Ms.Count } | measure -Sum).Sum); $nD = [int](($res | % { $_.Ds.Count } | measure -Sum).Sum); "줄 점검: MES {0}/{1}, 일별마감 {2}/{3}" -f $nM, $mes.Count, $nD, $daily.Count; if ($nM -ne $mes.Count -or $nD -ne $daily.Count) { throw "빠지거나 두 번 들어간 줄이 있음" }
$order = @{}; $i0 = 0; foreach ($gk in $groups.Keys) { $order[$gk] = $i0++ }
$res = @($res | sort { $order[$_.G] }, SortP, SortD)

# ---------- 영업 확인(MES_영업_확인.csv) 반영 + ⑧ 을 '단가 차이' · '불량' · '확인 필요'로 나누기 ----------
# 한 개씩 짝짓기: MES 출고 수량과 영업 계산서 수량을 날짜 순으로 1개씩 맞춰, 단가가 다르면 단가 차이, 영업 '불량대체'(무상)와 맞는 MES 수량은 불량.
$conf = @(); if ($ConfirmCsv -and (Test-Path -LiteralPath $ConfirmCsv)) { $conf = @(Import-Csv -LiteralPath $ConfirmCsv -Encoding UTF8 | ? { "$($_.월)" -eq "$YM" -or "$($_.월)" -eq '전체' }) }
$cSame = @($conf | ? { $_.종류 -eq '같은 제품' }); $cLme = @($conf | ? { $_.종류 -eq '단가 변경' })
function F0($v) { if ([math]::Abs($v - [math]::Round($v)) -lt 0.005) { '{0:N0}' -f $v } else { '{0:N2}' -f $v } }
foreach ($x in $res) {
  foreach ($nm0 in 'BadA', 'PrA', 'QA') { $x | Add-Member -NotePropertyName $nm0 -NotePropertyValue 0.0 -Force }
  $x | Add-Member -NotePropertyName Judge -NotePropertyValue '' -Force; $x | Add-Member -NotePropertyName Cls -NotePropertyValue '' -Force
  $x | Add-Member -NotePropertyName Parts -NotePropertyValue (New-Object Collections.ArrayList) -Force
  if ($x.Lvl -ne 2) { continue }
  $Ms = @($x.Ms); $Ds = @($x.Ds); $df = if ($Ms.Count -and $Ds.Count) { $x.DA - $x.MA } elseif ($Ms.Count) { - $x.MA } else { $x.DA }
  if ($Ms.Count -and $Ds.Count -and $x.Kind -match '품번') {
    foreach ($c in $cSame) { $pp = @("$($c.품번)" -split '\|' | % { PK $_ }); if ($pp.Count -eq 2 -and @($Ms[0].P, $Ds[0].P) -contains $pp[0] -and @($Ms[0].P, $Ds[0].P) -contains $pp[1]) { $x.Kind = '같은 제품 (이름만 다름)'; $x.Lvl = 1; $x.Why += " / 영업 확인($($c.확인일)): $($c.내용)" } }
    if ($x.Lvl -ne 2) { continue }
  }
  $parts = $x.Parts
  if ($Ms.Count -and $Ds.Count) {
    $mSeg = New-Object Collections.ArrayList; $bSeg = New-Object Collections.ArrayList; $dSeg = New-Object Collections.ArrayList
    if (@($x.Sub).Count) { [void]$mSeg.Add(@{ Q = $x.MQ; U = $x.MA / $x.MQ }) }
    else { foreach ($m in @($Ms | sort D, Row)) { if ($m.Q -le 0) { continue }; if ($m.Blank) { [void]$bSeg.Add(@{ Q = $m.Q; U = 0.0 }) } else { [void]$mSeg.Add(@{ Q = $m.Q; U = $m.A / $m.Q }) } } }
    foreach ($d in @($Ds | ? { -not $_.Bd -and $_.Q -gt 0 } | sort D, R)) { [void]$dSeg.Add(@{ Q = $d.Q; U = $d.A / $d.Q }) }
    $bdQ = [double]((@($Ds | ? { $_.Bd }) | measure Q -Sum).Sum)
    $pairs = @{}
    $i = 0; $j = 0
    while ($i -lt $mSeg.Count -and $j -lt $dSeg.Count) { $q = [math]::Min($mSeg[$i].Q, $dSeg[$j].Q); $k0 = '{0:F4}|{1:F4}' -f $mSeg[$i].U, $dSeg[$j].U; if (-not $pairs[$k0]) { $pairs[$k0] = @{ Q = 0.0; UM = $mSeg[$i].U; UD = $dSeg[$j].U } }; $pairs[$k0].Q += $q; $mSeg[$i].Q -= $q; $dSeg[$j].Q -= $q; if ($mSeg[$i].Q -le 0.0001) { $i++ }; if ($dSeg[$j].Q -le 0.0001) { $j++ } }
    foreach ($pk0 in $pairs.Keys) { $pv = $pairs[$pk0]; $dU = $pv.UD - $pv.UM; if ([math]::Abs($dU) -ge 0.005) { [void]$parts.Add(@{ T = '단가'; Q = $pv.Q; UM = $pv.UM; UD = $pv.UD; A = $pv.Q * $dU }) } }
    $restM = [double](($mSeg | % { $_.Q } | measure -Sum).Sum); $uRestM = @($mSeg | ? { $_.Q -gt 0.0001 } | % { $_.U })
    $restD = [double](($dSeg | % { $_.Q } | measure -Sum).Sum)
    $restB = [double](($bSeg | % { $_.Q } | measure -Sum).Sum)
    # MES 무상(금액 빈칸)인데 영업은 청구
    if ($restD -gt 0.0001 -and $restB -gt 0.0001) { $q = [math]::Min($restD, $restB); $uD0 = @($dSeg | ? { $_.Q -gt 0.0001 })[0].U; [void]$parts.Add(@{ T = '확인'; Why = 'MES는 무상(금액 빈칸)인데 영업은 청구'; Q = $q; UD = $uD0; A = $q * $uD0 }); $restD -= $q; $restB -= $q }
    # 영업 불량대체(무상)인데 MES는 금액 → 불량
    if ($restM -gt 0.0001 -and $bdQ -gt 0) { $q = [math]::Min($restM, $bdQ); $uM0 = $uRestM[0]; [void]$parts.Add(@{ T = '불량'; Q = $q; UM = $uM0; A = - $q * $uM0; Why = ("영업 '불량대체'(무상) {0:N0}개를 MES는 1개 {1}원으로 금액에 넣음" -f $q, (F0 $uM0)) }); $restM -= $q; $bdQ -= $q }
    if ($bdQ -gt 0 -and $restB -gt 0) { $q = [math]::Min($bdQ, $restB); $bdQ -= $q; $restB -= $q }   # 양쪽 다 무상 = 정상
    if ($bdQ -gt 0) { [void]$parts.Add(@{ T = '불량'; Q = $bdQ; A = 0.0; Why = ("영업 '불량대체' {0:N0}개가 MES 출고에 없음 (금액 0원)" -f $bdQ) }) }
    if ($restM -gt 0.0001) { [void]$parts.Add(@{ T = '확인'; Q = $restM; UM = $uRestM[0]; A = - $restM * $uRestM[0]; Why = ("MES가 {0:N0}개 더 많음 — 영업 자료에 없는 출고" -f $restM) }) }
    if ($restD -gt 0.0001) { $uD0 = @($dSeg | ? { $_.Q -gt 0.0001 })[0].U; [void]$parts.Add(@{ T = '확인'; Q = $restD; UD = $uD0; A = $restD * $uD0; Why = ("영업이 {0:N0}개 더 많음 — MES에 없는 출고" -f $restD) }) }
  } elseif ($Ds.Count -and @($Ds | ? { $_.Bd }).Count) {
    $bq0 = [double]((@($Ds | ? { $_.Bd }) | measure Q -Sum).Sum); $wy0 = "영업 '불량대체' {0:N0}개가 MES 출고에 없음 (금액 0원)" -f $bq0
    [void]$parts.Add(@{ T = '불량'; Q = $bq0; A = 0.0; Why = $wy0 })
  } elseif ($Ms.Count) { [void]$parts.Add(@{ T = '확인'; Q = $x.MQ; A = $df; Why = 'MES에만 있는 출고 — 영업 자료에 같은 줄이 없음' }) }
  elseif ($x.Kind -eq '출하일 없음') { [void]$parts.Add(@{ T = '확인'; Q = $x.DQ; A = $df; Why = '영업 자료에 출하일이 비어 있음 — MES 이번 달 출고에 없음 (지난달 이전 출고분일 수 있음)' }) }
  else { [void]$parts.Add(@{ T = '확인'; Q = $x.DQ; A = $df; Why = '영업 자료에만 있는 줄 — MES 출고가 없음' }) }
  # 원 단위로 정확히: 단가·불량은 원 미만 반올림, 남은 것 = 확인
  $x.PrA = [math]::Round([double](($parts | ? { $_.T -eq '단가' } | % { $_.A } | measure -Sum).Sum), 0)
  $x.BadA = [math]::Round([double](($parts | ? { $_.T -eq '불량' } | % { $_.A } | measure -Sum).Sum), 0)
  $x.QA = [math]::Round($df - $x.PrA - $x.BadA, 0)
  $hasQ = @($parts | ? { $_.T -eq '확인' }).Count
  if (-not $hasQ -and [math]::Abs($x.QA) -le 1 -and $x.QA -ne 0) { $x.PrA += $x.QA; $x.QA = 0 }   # 1원 이하 반올림 찌꺼기
  # 확인 줄들의 합이 QA와 다르면 남은 몫을 한 줄로 (영업 마이너스 줄이 MES와 같이 짝지어진 경우 등) — 표의 줄 합 = 계단 금액이 되게
  $qSum = [double](($parts | ? { $_.T -eq '확인' } | % { [math]::Round([double]$_.A, 0) } | measure -Sum).Sum)
  if ($x.QA - $qSum -ne 0) {
    $negD = @($Ds | ? { $_.Q -lt 0 -or $_.A -lt 0 })
    $wq = if ($negD.Count) { "영업 자료의 마이너스 줄 {0:N0}개 {1:N0}원 (반품·불량환입으로 보임, 일별마감 {2}행)" -f [double](($negD | measure Q -Sum).Sum), [double](($negD | measure A -Sum).Sum), (@($negD | % R) -join '·') } else { '단가·불량으로 설명이 안 되는 금액' }
    [void]$parts.Add(@{ T = '확인'; A = $x.QA - $qSum; Why = $wq }) }
  foreach ($tt in @(@('단가', 'PrA'), @('불량', 'BadA'))) { $s1 = [double](($parts | ? { $_.T -eq $tt[0] } | % { [math]::Round([double]$_.A, 0) } | measure -Sum).Sum); $g1 = $x.($tt[1]) - $s1
    if ($g1 -ne 0) { $p1 = @($parts | ? { $_.T -eq $tt[0] } | sort { - [math]::Abs($_.A) })[0]; if ($p1 -and [math]::Abs($g1) -le 2) { $p1.A = [math]::Round([double]$p1.A, 0) + $g1 } else { throw "줄 합이 안 맞음: $($x.Cust) $($tt[0]) $g1" } } }
  if ($x.Kind -match '품번') { [void]$parts.Add(@{ T = '확인'; A = 0.0; Why = ("품번·품명이 다름: MES {0} '{1}' / 영업 {2} '{3}' — 같은 날·수량·단가라 같은 출고로 짝지음" -f $Ms[0].Pn, $Ms[0].Nm, $Ds[0].Pn, $Ds[0].Nm) }) }
  if ($x.Kind -match '달이 다름') { [void]$parts.Add(@{ T = '확인'; A = 0.0; Why = ("달이 다름: MES {0} 출고 / 영업 {1} 출하" -f ((@($Ms | % { DT $_.D } | select -Unique)) -join '·'), ((@($Ds | % { DT $_.D } | select -Unique)) -join '·')) }) }
  # 판단 글
  $jl = @()
  foreach ($pt in @($parts | ? { $_.T -eq '단가' })) { $jl += "단가 차이 {0:N0}개: MES {1}원 → 계산서 {2}원 (1개당 {3}원) = {4}원" -f $pt.Q, (F0 $pt.UM), (F0 $pt.UD), (F0 ($pt.UD - $pt.UM)), (F0 $pt.A) }
  foreach ($pt in @($parts | ? { $_.T -eq '불량' })) { $jl += "불량: $($pt.Why)" + $(if ($pt.A) { " = $(F0 $pt.A)원" }) }
  foreach ($pt in @($parts | ? { $_.T -eq '확인' })) { $jl += "확인 필요: $($pt.Why)" + $(if ($pt.A) { " = $(F0 $pt.A)원" }) }
  if (@($parts | ? { $_.T -eq '단가' }).Count) {
    $lm = @($cLme | ? { $x.Cust -match [regex]::Escape("$($_.거래처)") -or "$($_.거래처)" -and (& $kNorm $_.거래처) -eq $x.G })
    if ($lm.Count) { $jl += "→ 영업 확인($($lm[0].확인일)): $($lm[0].내용)" }
    foreach ($pt in @($parts | ? { $_.T -eq '단가' })) {
      $gap = $pt.UD - $pt.UM
      $rr = @($allD | ? { $_.Cat -eq 'retro' -and $_.U -and [math]::Abs([math]::Abs($_.U) - [math]::Abs($gap)) -lt 1 -and $_.Key -eq $Ds[0].Key -and $_.P -and ($_.P.Contains($Ms[0].P.Substring(0, [math]::Min(10, $Ms[0].P.Length))) -or $Ms[0].P.Contains($_.P)) })
      if ($rr.Count) { $jl += "→ 영업 소급 줄({0}월 시트 {1}행, 1개당 {2}원)과 같은 차이 — 단가가 바뀐 게 맞고 MES만 옛 단가" -f ($rr[0].Ym % 100), $rr[0].R, (F0 $rr[0].U); break }
    }
  }
  $x.Judge = $jl -join "`n"
  $x.Cls = (@(@('단가', '불량', '확인') | ? { $t0 = $_; @($parts | ? { $_.T -eq $t0 }).Count })) -join '·'
}
# ---------- 영업 소급 줄 맞춰 보기: (예전에 판 수량) × (1개당 차이) 가 맞는지 지난 시트에서 셈 ----------
$byYm = @{}; foreach ($k in $hist.Keys) { $byYm[$k] = $hist[$k] }; $byYm[$YM] = $daily
function PMatch($a, $b) { if (-not $a -or -not $b) { return $false }; if ($a -eq $b) { return $true }; $s = if ($a.Length -le $b.Length) { $a } else { $b }; $l = if ($a.Length -le $b.Length) { $b } else { $a }; ($s.Length -ge 8 -and $l.StartsWith($s)) }
function SameCust($a, $b) { $a -eq $b -or ($a.Length -ge 2 -and $b.Length -ge 2 -and ($a.StartsWith($b) -or $b.StartsWith($a))) }
function MonQ($ym, $key, $p) {   # 그 달 시트에서 계산서 끊은 수량 (판 것 − 반품), 불량대체·이월·소급 줄 빼고
  $rs = @($byYm[$ym] | ? { $_.Cat -in 'cur', 'prev', 'nodate', 'ret' -and -not $_.Bd -and $_.Q -ne 0 -and (SameCust $_.Key $key) -and (PMatch $_.P $p) })
  [pscustomobject]@{ Q = [double](($rs | measure Q -Sum).Sum); Sold = [double]((@($rs | ? { $_.Q -gt 0 }) | measure Q -Sum).Sum); Ret = [double]((@($rs | ? { $_.Q -lt 0 }) | measure Q -Sum).Sum); U = $(if (@($rs | ? { $_.Q -gt 0 }).Count) { @($rs | ? { $_.Q -gt 0 } | % U | sort)[[math]::Floor((@($rs | ? { $_.Q -gt 0 }).Count - 1) / 2)] } else { $null }) } }
function MLab($ym) { "$($ym % 100)월" }
function QTxt($mq) { if ($mq.Ret -lt 0) { "판 {0:N0} − 반품 {1:N0} = {2:N0}개" -f $mq.Sold, (- $mq.Ret), $mq.Q } else { "{0:N0}개" -f $mq.Q } }
$yms = @($byYm.Keys | sort)
$rtRes = foreach ($d in @($daily | ? { $_.Cat -eq 'retro' })) {
  $o = [ordered]@{ Ym = $YM; Cust = $d.Cust; Nm = $d.Nm; Pn = $(if ($d.Pn -ne '단가소급') { $d.Pn } else { '' }); R = $d.R; Note = (@($d.B, $d.Ex) | ? { $_ }) -join ' '; Q = $null; U = $null; A = $d.A; Price = $null; Match = ''; Ok = $false; Judge = ''; LowU = $d.LowU }
  if ($d.Q -ne 0 -and $d.U -ne 0) {
    $o.Q = $d.Q; $o.U = $d.U
    $wins = @()
    if ("$($d.B) $($d.Ex)" -match '(\d{2})/(\d{1,2})\s*(~)?') { $s0 = 200000 + [int]$matches[1] * 100 + [int]$matches[2]; $open = [bool]$matches[3]
      if ($open) { foreach ($e0 in @($yms | ? { $_ -ge $s0 } | sort)) { $wins += , @($yms | ? { $_ -ge $s0 -and $_ -le $e0 }) } } else { $wins += , @($s0) } }
    else { foreach ($m0 in @($yms | sort -Descending)) { $wins += , @($m0) }; foreach ($s1 in @($yms | sort -Descending)) { foreach ($e0 in @($yms | ? { $_ -gt $s1 } | sort)) { $wins += , @($yms | ? { $_ -ge $s1 -and $_ -le $e0 }) } } }
    foreach ($w in $wins) {
      if (@($w | ? { -not $byYm.Contains($_) }).Count) { continue }
      $qs = @($w | % { MonQ $_ $d.Key $d.P }); $tot = [double](($qs | % Q | measure -Sum).Sum)
      if ($tot -ne 0 -and [math]::Abs($tot - $d.Q) -lt 0.001) {
        $o.Ok = $true; $o.Price = @($qs | % U | ? { $_ })[0]
        $nz = @(for ($i = 0; $i -lt $w.Count; $i++) { if ($qs[$i].Q -ne 0) { $i } })
        $o.Match = if ($nz.Count -eq 1) { "{0} 시트: {1} — 소급 수량과 같음" -f (MLab $w[$nz[0]]), (QTxt $qs[$nz[0]]) } else { ((@($nz | % { "{0} {1:N0}" -f (MLab $w[$_]), $qs[$_].Q })) -join ' + ') + (" = {0:N0}개 — 소급 수량과 같음" -f $tot) }
        break }
    }
    if (-not $o.Ok) {
      $near = @($yms | sort -Descending | select -First 4 | % { $mq = MonQ $_ $d.Key $d.P; if ($mq.Q) { "{0} {1:N0}개" -f (MLab $_), $mq.Q } })
      $o.Match = $(if ($miss) { "비고의 달 시트가 이 파일에 없음(작년 자료 필요) — " } else { "" }) + "판 수량과 맞는 달을 못 찾음" + $(if ($near) { " (최근: " + ($near -join ', ') + ")" } else { " (일별마감 $($yms[0] % 10000)~ 시트에 이 품목 판매 없음 — 그 전 자료 필요)" }) }
    if (-not $o.Price) { $o.Price = RefPrice $d.P }
  } else {
    $cands = @(); $seen = @{}
    $items = @($allD | ? { (SameCust $_.Key $d.Key) -and $_.P -and $_.Q -gt 0 -and $_.Cat -in 'cur', 'prev', 'nodate' } | % P | select -Unique)
    foreach ($ym0 in @($yms | sort -Descending)) { foreach ($p0 in $items) {
      $mq = MonQ $ym0 $d.Key $p0; if ($mq.Q -lt 1 -or -not $mq.U) { continue }
      $per = [math]::Abs($d.A) / $mq.Q; if ([math]::Abs($per - [math]::Round($per)) -gt 0.000001 -or $per -lt 1 -or $per -gt 0.3 * $mq.U) { continue }
      $k0 = "$ym0|$($mq.Q)|$per"; if ($seen[$k0]) { continue }; $seen[$k0] = $true
      $cands += [pscustomobject]@{ Ym = $ym0; P = $p0; Q = $mq.Q; Per = [math]::Sign($d.A) * $per; U = $mq.U; Txt = ("{0} {1}: {2} × {3:N0}원" -f (MLab $ym0), $p0, (QTxt $mq), $per) } } }
    if ($cands.Count -eq 1) { $c0 = $cands[0]; $o.Q = $c0.Q; $o.U = $c0.Per; $o.Price = $c0.U; $o.Ok = $true; $o.Match = "수량·단가 없이 금액만 있음 → {0} 시트에서 판 {1:N0}개 × {2:N0}원 = {3:N0}원으로 딱 떨어짐 (품번 {4})" -f (MLab $c0.Ym), $c0.Q, [math]::Abs($c0.Per), [math]::Abs($d.A), $c0.P }
    elseif ($cands.Count -gt 1) { $o.Match = "수량·단가 없이 금액만 있음 → 딱 떨어지는 경우가 {0}개라 하나로 못 정함: {1}" -f $cands.Count, (($cands | select -First 4 | % Txt) -join ' / ') }
    else { $o.Match = '수량·단가 없이 금액만 있음 → 지난 12달 판 수량으로 딱 떨어지지 않음' }
  }
  $ratio = if ($o.Price -and $o.U) { [math]::Abs($o.U) / $o.Price } else { $null }
  $o.Judge = if ($ratio -and $ratio -gt 0.5) { '★ 1개당 금액이 제품값과 비슷 → 불량·반품을 소급으로 넣었을 수 있음, 영업 확인' } elseif ($o.Ok) { '진짜 단가 소급 (불량 아님)' } else { '★ 판 수량과 못 맞춤 → 영업에 소급 근거(수량·단가) 확인' }
  $o.Ratio = $ratio
  [pscustomobject]$o
}
$rtRes = @($rtRes)
# 소급 줄과 같은 날 비고 없이 적힌 원래 단가 마이너스 줄 (대호 11/30 같은 경우)
$retMix = @($daily | ? { $_.Cat -eq 'ret' -and -not $_.B -and -not $_.Ex -and $null -ne $_.D } | ? { $r0 = $_; @($daily | ? { $_.Cat -eq 'retro' -and $_.Key -eq $r0.Key -and $_.D -eq $r0.D }).Count })
$claims = @($daily | ? { $_.Cat -eq 'claim' })
"소급 줄 {0}개 (맞춤 {1}, 못 맞춤 {2}) / 소급과 섞인 반품 {3}줄 / 클레임 {4}줄" -f $rtRes.Count, @($rtRes | ? Ok).Count, @($rtRes | ? { -not $_.Ok }).Count, $retMix.Count, $claims.Count
foreach ($o in $rtRes) { "  [{0}] {1} {2} {3}행 | {4} × {5} = {6:N0} | {7} | {8}" -f $(if ($o.Ok) { '맞음' } else { '★' }), $o.Cust, $o.Nm, $o.R, $o.Q, $o.U, $o.A, $o.Match, $o.Judge }

# ---------- 엑셀 쓰기 ----------
$head = @('번호', '거래처', '품번', '품명', 'MES 출고일', 'MES 수량', 'MES 단가', 'MES 금액', 'MES 출고Lot', 'MES NO', '영업 출하일', '영업 수량', '영업 단가', '영업 금액', '영업 비고', '일별마감 행', '수량 차이 (영업−MES)', '금액 차이 (영업−MES)', '결과', '설명 · 확인할 것')
function Build-Rows($list) {
  $rows = New-Object Collections.ArrayList; $n = 0
  foreach ($x in $list) {
    $n++; $k = [math]::Max($x.Ms.Count, $x.Ds.Count)
    for ($j = 0; $j -lt $k; $j++) {
      $m = if ($j -lt $x.Ms.Count) { $x.Ms[$j] } else { $null }; $d = if ($j -lt $x.Ds.Count) { $x.Ds[$j] } else { $null }
      $src = if ($m) { $m } else { $d }
      $a = New-Object object[] 20
      $a[0] = if ($j -eq 0) { $n } else { $null }; $a[1] = if ($j -eq 0) { $x.Cust } else { '' }
      $a[2] = $src.Pn; $a[3] = $src.Nm
      if ($m) { $a[4] = $(if ($m.D) { [double]$m.D } else { '' }); $a[5] = $m.Q; $a[6] = $m.U; $a[7] = $(if ($m.Blank) { '(빈칸)' } else { $m.A }); $a[8] = $m.Lot; $a[9] = $m.NO }
      if ($d) { $a[10] = $(if ($d.D) { [double]$d.D } else { '' }); $a[11] = $d.Q; $a[12] = $d.U; $a[13] = $(if ($d.Bd) { '불량대체' } else { $d.A }); $a[14] = (@($d.B, $(if ($d.Carry) { "매출이월여부: $($d.Carry)" })) | ? { $_ }) -join ' / '; $a[15] = $d.R }
      if ($j -eq 0) { $a[16] = $x.DQ - $x.MQ; $a[17] = $x.DA - $x.MA; $a[18] = $x.Kind; $a[19] = $x.Why }
      [void]$rows.Add(@{ V = $a; Lvl = $x.Lvl; First = ($j -eq 0); Cust = $x.G })
    }
  }
  , $rows
}
function Write-Sheet($ws, $title, $note, $rowsL) {
  $ws.Cells.Font.Name = '맑은 고딕'; $ws.Cells.Font.Size = 10
  $t = New-Object 'object[,]' 2, 1; $t[0,0] = $title; $t[1,0] = $note; $ws.Range('A1:A2').Value2 = $t
  $ws.Range('A1').Font.Size = 14; $ws.Range('A1').Font.Bold = $true
  $h = New-Object 'object[,]' 1, 20; for ($j = 0; $j -lt 20; $j++) { $h[0,$j] = $head[$j] }
  $ws.Range('A4:T4').Value2 = $h
  $n = $rowsL.Count
  if ($n) {
    $arr = New-Object 'object[,]' $n, 20
    for ($i = 0; $i -lt $n; $i++) { for ($j = 0; $j -lt 20; $j++) { $arr[$i,$j] = $rowsL[$i].V[$j] } }
    $ws.Range($ws.Cells(5,1), $ws.Cells(4 + $n, 20)).Value2 = $arr
  }
  $last = 4 + [math]::Max($n, 1)
  $hd = $ws.Range('A4:T4'); $hd.Font.Bold = $true; $hd.WrapText = $true; $hd.VerticalAlignment = -4108; $hd.HorizontalAlignment = -4108; $hd.RowHeight = 33
  $ws.Range('E4:J4').Interior.Color = 0xF2E6DC   # MES 쪽 (연한 파랑, BGR)
  $ws.Range('K4:P4').Interior.Color = 0xD9EFE2   # 영업 쪽 (연한 녹색)
  foreach ($c in 'A4:D4', 'Q4:T4') { $ws.Range($c).Interior.Color = 0xE0E0E0 }
  $ws.Range("E5:E$last").NumberFormat = 'm/d'; $ws.Range("K5:K$last").NumberFormat = 'm/d'
  foreach ($c in 'F', 'G', 'H', 'L', 'M', 'N', 'Q', 'R') { $ws.Range("$($c)5:$($c)$last").NumberFormat = '#,##0' }
  $ws.Range("C5:C$last").NumberFormat = '@'
  for ($i = 0; $i -lt $n; $i++) {
    $r = 5 + $i; $L = $rowsL[$i].Lvl
    if ($L -eq 2) { $ws.Range("Q$($r):T$r").Interior.Color = 0x99FFFF }      # 노랑 = 확인 부탁
    elseif ($L -eq 1) { $ws.Range("Q$($r):T$r").Interior.Color = 0xF7EBDD } # 연한 파랑 = 다르지만 정상
    if ($i -gt 0 -and $rowsL[$i].Cust -ne $rowsL[$i - 1].Cust) { $ws.Range("A$($r):T$r").Borders.Item(8).Weight = -4138 }
  }
  $all = $ws.Range("A4:T$last"); $all.Borders.LineStyle = 1; $all.Borders.Weight = 2; $all.Borders.Color = 0xBFBFBF
  $widths = @(5, 16, 16, 22, 8, 7, 10, 12, 13, 6, 8, 7, 10, 12, 22, 7, 9, 12, 16, 60)
  for ($j = 0; $j -lt 20; $j++) { $ws.Columns.Item($j + 1).ColumnWidth = $widths[$j] }
  $ws.Range("T5:T$last").WrapText = $true; $ws.Range("O5:O$last").WrapText = $true; $ws.Range("D5:D$last").WrapText = $true
  $ws.Range("A5:T$last").VerticalAlignment = -4160
  $ws.Activate(); $ws.Application.ActiveWindow.SplitRow = 4; $ws.Application.ActiveWindow.SplitColumn = 2; $ws.Application.ActiveWindow.FreezePanes = $true
  $ws.Application.ActiveWindow.Zoom = 90
  $ws.PageSetup.Orientation = 2; $ws.PageSetup.Zoom = $false; $ws.PageSetup.FitToPagesWide = 1; $ws.PageSetup.FitToPagesTall = $false; $ws.PageSetup.PrintTitleRows = '$4:$4'
}

$allRows = Build-Rows $res
$chkRows = Build-Rows @($res | ? { $_.Lvl -eq 2 })
$cnt = @{ Same = @($res | ? { $_.Lvl -eq 0 }).Count; Ok = @($res | ? { $_.Lvl -eq 1 }).Count; Chk = @($res | ? { $_.Lvl -eq 2 }).Count }
"짝: 전체 $($res.Count) / 같음 $($cnt.Same) / 다르지만 정상 $($cnt.Ok) / 확인 부탁 $($cnt.Chk)"
$res | % { [pscustomobject]@{ 거래처 = $_.Cust; 결과 = $_.Kind; 단계 = $_.Lvl; MES = (($_.Ms | % { "$($_.Row)행 $(DT $_.D) $($_.Pn) [$($_.Nm)] $($_.Q)x$($_.U)=$($_.A)" }) -join ' ; '); 영업 = (($_.Ds | % { "$($_.R)행 $(DT $_.D) $($_.Pn) [$($_.Nm)] $($_.Q)x$($_.U)=$($_.A) [$($_.Cat)]" }) -join ' ; '); 설명 = $_.Why } } | Export-Csv -LiteralPath (Join-Path $base 'MES_영업_대조_점검.csv') -NoTypeInformation -Encoding UTF8
# ---------- 다리 표: MES 11월 출고 → (더하고 빼기) → 영업 11월 매출 ----------
$bk = [ordered]@{ carry = 0.0; prev = 0.0; ret = 0.0; retro = 0.0; claim = 0.0; etc = 0.0; jp = 0.0; rep = 0.0; chkP = 0.0; chkB = 0.0; chkQ = 0.0; mesonly = 0.0; dayonly = 0.0; other = 0.0; bad = 0.0 }
$bkC = @{}   # 거래처별
function AddB($g, $k, $v) { if ([math]::Abs($v) -lt 0.5) { return }; $script:bk[$k] += $v; if (-not $script:bkC.Contains($g)) { $script:bkC[$g] = [ordered]@{} }; if (-not $script:bkC[$g].Contains($k)) { $script:bkC[$g][$k] = 0.0 }; $script:bkC[$g][$k] += $v }
foreach ($x in $res) {
  $daC = [double]((@($x.Ds | ? { $_.Cat -eq 'carry' }) | measure A -Sum).Sum); $daB = [double]((@($x.Ds | ? { $_.Cat -eq 'bad' }) | measure A -Sum).Sum)
  if ($x.Ms.Count -and $x.Ds.Count) {
    $df = $x.DA - $x.MA
    $k = if ($x.Lvl -eq 2) { 'check' } elseif ($x.Jp -and $x.Kind -ne '교체품') { 'jp' } elseif ($x.Kind -eq '교체품') { 'rep' } else { 'other' }
    if ($k -eq 'check') { AddB $x.G 'chkB' $x.BadA; AddB $x.G 'chkP' $x.PrA; AddB $x.G 'chkQ' $x.QA } else { AddB $x.G $k $df }
    AddB $x.G 'carry' (-$daC); AddB $x.G 'bad' (-$daB)
  } elseif ($x.Ms.Count) { if ($x.Lvl -eq 2) { AddB $x.G 'chkB' $x.BadA; AddB $x.G 'chkP' $x.PrA; AddB $x.G 'chkQ' $x.QA } else { AddB $x.G 'mesonly' (-$x.MA) } }
  else {
    $d = $x.Ds[0]
    if ($d.Cat -in 'carry', 'bad') { continue }
    if ($x.Lvl -eq 2) { AddB $x.G 'chkB' $x.BadA; AddB $x.G 'chkP' $x.PrA; AddB $x.G 'chkQ' $x.QA; continue }
    $k = switch -regex ($x.Kind) { '^반품' { 'ret' } '소급' { 'retro' } '클레임' { 'claim' } '금형|비용|선급금' { 'etc' } '출고분' { 'prev' } default { 'dayonly' } }
    AddB $x.G $k $x.DA
  }
}
$mesTot = [double](($mes | measure A -Sum).Sum); $saleTot = [double]((@($daily | ? { $_.Cat -notin 'carry', 'bad' }) | measure A -Sum).Sum)
"다리 표(원 미만 반올림 전, 1원쯤 다를 수 있음 — 원 단위 점검은 아래에서 함): MES {0:N0} + 합 {1:N2} = {2:N2} / 영업 이번 달 매출 {3:N2}" -f $mesTot, (($bk.Values | measure -Sum).Sum), ($mesTot + ($bk.Values | measure -Sum).Sum), $saleTot
$bk.GetEnumerator() | % { "  {0} {1:N0}" -f $_.Key, $_.Value }
$jpK = @($groups.Keys | ? { $_ -match '^(신코|코마츠)$' })
$saleDom = [double]((@($daily | ? { $_.Cat -notin 'carry', 'bad' -and $jpK -notcontains $_.Key }) | measure A -Sum).Sum)
"영업 이번 달 매출 중 국내(신코·코마츠 뺌): {0:N0}" -f $saleDom
# ---------- 계단 단계 정의 (모든 달 공통, 예시는 그 달 거래처 큰 순) ----------
function TopEx($key, $n = 3) { $o = @($bkC.Keys | ? { $bkC[$_].Contains($key) -and [math]::Abs($bkC[$_][$key]) -ge 0.5 } | sort { - [math]::Abs($bkC[$_][$key]) } | select -First $n | % { "{0} {1:N0}" -f $groups[$_].Name, $bkC[$_][$key] }); if ($o.Count) { ' (' + ($o -join ' · ') + ' 등)' } else { '' } }
$stepDefs = @(
  [pscustomobject]@{ Key = 'carry'; Always = 1; Lvl = 1; Ask = '아니요 (정상)'; Short = "① $nLab로 넘김"; Label = "① $mLab에 나갔지만 계산서는 $nLab"; Desc = "물건은 $($mLab)에 나갔는데 영업이 '$nLab 이월'로 넘김 → $nLab 매출. 빼야 함" + (TopEx 'carry') }
  [pscustomobject]@{ Key = 'prev'; Always = 1; Lvl = 1; Ask = '아니요 (정상)'; Short = "② $pLab 이전 출고분"; Label = "② $pLab 이전에 나갔는데 계산서는 $mLab"; Desc = "지난달(또는 그 전)에 나간 물건을 $($mLab)에 계산서 끊음. MES에는 나간 달에 있으니 이번 달 MES엔 없음. 더해야 함" + (TopEx 'prev') }
  [pscustomobject]@{ Key = 'ret'; Always = 1; Lvl = 1; Ask = '아니요 (정상)'; Short = '③ 반품'; Label = '③ 반품 (불량 등으로 돌아온 것)'; Desc = "돌아온 물건 — 원래 단가 그대로 마이너스. MES에는 반품을 안 적음 → 아래 4번 표" + (TopEx 'ret') }
  [pscustomobject]@{ Key = 'retro'; Always = 1; Lvl = 1; Ask = '아니요 (정상)'; Short = '④ 단가 소급'; Label = '④ 단가 소급'; Desc = "이미 판 물건의 단가를 나중에 고쳐 차액만 청구·차감. 소급 줄마다 판 수량 × 단가 차이로 맞춰 봄 → 아래 4번 표" + (TopEx 'retro') }
  [pscustomobject]@{ Key = 'claim'; Always = 0; Lvl = 1; Ask = '참고 (불량)'; Short = '④-2 불량 클레임'; Label = '④-2 불량 클레임'; Desc = "불량 때문에 돈으로 깎아 준 것(영업 비고 '클레임'). 물건 출고가 아님 → 아래 4번 표" + (TopEx 'claim') }
  [pscustomobject]@{ Key = 'etc'; Always = 1; Lvl = 1; Ask = '아니요 (정상)'; Short = '⑤ 물건 없이 청구'; Label = '⑤ 물건 없이 청구한 것'; Desc = "금형비·목형·선급금·비용 정산 등. 물건이 안 나가니 MES에 없음" + (TopEx 'etc') }
  [pscustomobject]@{ Key = 'jp'; Always = 1; Lvl = 1; Ask = '아니요 (정상)'; Short = '⑥ 신코·코마츠 환율'; Label = '⑥ 신코·코마츠 환율 차이'; Desc = 'MES는 1엔 = 8.5원으로 고정 계산, 영업은 실제 그날 환율. 엔화 금액은 일치 (신코는 출하마다 엔화 단가도 조금씩 다름)' }
  [pscustomobject]@{ Key = 'rep'; Always = 1; Lvl = 1; Ask = '참고'; Short = '⑦ 교체품'; Label = '⑦ 신코 교체품'; Desc = '교체품(Replacement)은 MES 금액이 0인데 영업은 청구 — 참고' }
  [pscustomobject]@{ Key = 'bad'; Always = 0; Lvl = 1; Ask = '참고'; Short = '불량반출'; Label = '불량반출'; Desc = "영업 비고 '불량반출' — 매출 아님" + (TopEx 'bad') }
  [pscustomobject]@{ Key = 'other'; Always = 0; Lvl = 1; Ask = '참고'; Short = '금액 조금 다름'; Label = '같은 출고인데 금액이 조금 다름 (정상 범위)'; Desc = '같은 출고로 짝지었고 정상으로 본 것의 금액 차이' + (TopEx 'other') }
  [pscustomobject]@{ Key = 'mesonly'; Always = 0; Lvl = 1; Ask = '참고'; Short = 'MES에만 (정상)'; Label = 'MES에만 있음 (정상 범위)'; Desc = '교체품 등 MES에만 있고 정상으로 본 것' + (TopEx 'mesonly') }
  [pscustomobject]@{ Key = 'dayonly'; Always = 0; Lvl = 1; Ask = '참고'; Short = '영업에만 (정상)'; Label = '영업 자료에만 있음 (정상 범위)'; Desc = '영업 자료에만 있고 정상으로 본 것' + (TopEx 'dayonly') }
  [pscustomobject]@{ Key = 'chkP'; Always = 1; Lvl = 2; Ask = '★ 단가 확인'; Short = '⑧-1 단가 다름'; Label = '⑧-1 단가가 다름 → 단가 소급으로 정리'; Desc = "수량은 맞는데 MES 단가 ≠ 계산서(영업) 단가. 정확한 단가·소급분은 아래 3번 표" + (TopEx 'chkP') }
  [pscustomobject]@{ Key = 'chkB'; Always = 1; Lvl = 2; Ask = '★ MES 고치기'; Short = '⑧-2 불량'; Label = '⑧-2 불량 (불량대체)'; Desc = "불량 나서 무상으로 다시 보낸 것(불량대체)을 MES는 금액으로 넣음 / MES 출고가 빠짐 → 아래 3번 표" + (TopEx 'chkB') }
  [pscustomobject]@{ Key = 'chkQ'; Always = 0; Lvl = 2; Ask = '★ 확인 필요'; Short = '⑧-3 확인 필요'; Label = '⑧-3 확인 필요'; Desc = "수량이 안 맞거나 한쪽에만 있는 등 단가·불량으로 설명이 안 되는 것 → 아래 3번 표" + (TopEx 'chkQ') }
)
$stepDefs = @($stepDefs | ? { $_.Always -or [math]::Abs($bk[$_.Key]) -ge 0.5 })
$leftK = @($bk.Keys | ? { [math]::Abs($bk[$_]) -ge 0.5 -and @($stepDefs | % Key) -notcontains $_ }); if ($leftK.Count) { throw "계단에 안 들어간 금액: $($leftK -join ',')" }
# 확인 금액(QA)은 원 단위로 반올림해 넣었으므로, 그 반올림 몫($rndQ)을 빼고 맞는지 봄 (8월: 영업 단가 소수점 → 1.45원)
$rndQ = [double](($res | ? { $_.Lvl -eq 2 -and -not ($_.Ms.Count -eq 0 -and @($_.Ds | ? { $_.Cat -notin 'carry', 'bad' }).Count -eq 0) } | % { $df1 = if ($_.Ms.Count -and $_.Ds.Count) { $_.DA - $_.MA } elseif ($_.Ms.Count) { - $_.MA } else { $_.DA }; $_.QA - ($df1 - $_.PrA - $_.BadA) } | measure -Sum).Sum)
$gap0 = $saleTot - ($mesTot + ($bk.Values | measure -Sum).Sum - $rndQ); if ([math]::Abs($gap0) -ge 0.5) { throw ("계단이 안 맞음: {0:N2}원 차이" -f $gap0) }
# 원 단위 반올림 맞추기 (2026-12-14): 신코 엔화×환율 소수점 때문에 단계별로 반올림하면 합이 1원 어긋남(3월) → 소수점이 가장 큰 단계(보통 ⑥ 신코·코마츠 환율)에서 맞춤
function Fit-Round($vals, [double]$target) {   # $vals: 순서 있는 표(키→금액) → 반올림 표, 합 = 반올림한 target
  $r = [ordered]@{}; foreach ($k in @($vals.Keys)) { $r[$k] = [math]::Round([double]$vals[$k], 0) }
  $adj = [math]::Round($target, 0) - [double](($r.Values | measure -Sum).Sum)
  if ($adj -ne 0) { if ([math]::Abs($adj) -gt 5) { throw "반올림 맞추기 차이가 큼: $adj" }; $r['rnd'] = $adj }   # 원 미만 반올림 몫은 따로 한 줄로 보여 줌
  $r }
$bkR = Fit-Round $bk ([math]::Round($saleTot, 0) - [math]::Round($mesTot, 0))
if ([math]::Round($mesTot, 0) + [double](($bkR.Values | measure -Sum).Sum) -ne [math]::Round($saleTot, 0)) { throw "원 단위 계단이 안 맞음" }
$ckIn = @($res | ? { $_.Lvl -eq 2 -and -not ($_.Ms.Count -eq 0 -and @($_.Ds | ? { $_.Cat -notin 'carry', 'bad' }).Count -eq 0) })
foreach ($pp in @(@('chkP', 'PrA'), @('chkB', 'BadA'), @('chkQ', 'QA'))) { $s0 = [double](($ckIn | % { $_.($pp[1]) } | measure -Sum).Sum); if ([math]::Abs($s0 - $bkR[$pp[0]]) -gt 0) { throw ("확인 표 합({0:N0})이 계단 {1}({2:N0})과 다름" -f $s0, $pp[0], $bkR[$pp[0]]) } }
$bkCR = @{}; $gMesR = @{}; $gSaleR = @{}
foreach ($gk in @($groups.Keys)) { $g = $groups[$gk]
  $gMesR[$gk] = [math]::Round([double](($g.M | measure A -Sum).Sum), 0); $gSaleR[$gk] = [math]::Round([double]((@($g.D | ? { $_.Cat -notin 'carry', 'bad' }) | measure A -Sum).Sum), 0)
  $bkCR[$gk] = if ($bkC.Contains($gk)) { Fit-Round $bkC[$gk] ($gSaleR[$gk] - $gMesR[$gk]) } else { [ordered]@{} }
  if ($gMesR[$gk] + [double](($bkCR[$gk].Values | measure -Sum).Sum) -ne $gSaleR[$gk]) { throw "거래처 계단이 안 맞음: $($g.Name)" } }
$rndDef = [pscustomobject]@{ Key = 'rnd'; Always = 0; Lvl = 1; Ask = '참고'; Short = '원 미만 반올림'; Label = '원 미만 반올림'; Desc = '영업 자료의 원 미만 금액(신코·코마츠 엔화×환율, 소수점 단가)을 원 단위로 맞추며 생긴 몇 원' }
if ($bkR.Contains('rnd') -or @($bkCR.Values | ? { $_.Contains('rnd') }).Count) { if (-not $bkR.Contains('rnd')) { $bkR['rnd'] = 0.0 }; $stepDefs = @($stepDefs) + @($rndDef) }

# ---------- 모아보기용 결과 파일 (json) ----------
if ($Json) {
  function SegTxt($rows, $isM) { $o = foreach ($gq in @(@($rows | ? { -not ($(if ($isM) { $_.Blank } else { $_.Bd })) }) | group { "$($_.U)" })) { "{0:N0}개 × {1}원 ({2})" -f [double](($gq.Group | measure Q -Sum).Sum), (F0 ([double]$gq.Name)), (@($gq.Group | % { DT $_.D } | select -Unique) -join '·') }
    $b0 = @($rows | ? { $(if ($isM) { $_.Blank } else { $_.Bd }) }); if ($b0.Count) { $o = @($o) + @("{0}(0원) {1:N0}개 ({2})" -f $(if ($isM) { '금액 빈칸' } else { '불량대체' }), [double](($b0 | measure Q -Sum).Sum), (@($b0 | % { DT $_.D } | select -Unique) -join '·')) }; @($o) }
  $J = [ordered]@{
    ym = $YM; month = $mLab; made = (Get-Date).ToString('yyyy-MM-dd HH:mm'); dailyFile = (Split-Path $DailyFile -Leaf); dailyFolder = (Split-Path (Split-Path $DailyFile) -Leaf); dailySheet = $dSheet
    mesRows = $mes.Count; dailyRows = $daily.Count; mesTot = [math]::Round($mesTot, 0); saleTot = [math]::Round($saleTot, 0); saleDom = [math]::Round($saleDom, 0); saleJp = [math]::Round($saleTot - $saleDom, 0)
    counts = [ordered]@{ all = $res.Count; same = @($res | ? { $_.Lvl -eq 0 }).Count; ok = @($res | ? { $_.Lvl -eq 1 }).Count; check = @($res | ? { $_.Lvl -eq 2 }).Count }
    steps = @($stepDefs | % { [ordered]@{ key = $_.Key; label = $_.Label; short = $_.Short; amount = $bkR[$_.Key]; desc = $_.Desc; lvl = $_.Lvl } })
    custs = @($groups.Keys | % { $g = $groups[$_]; $ck = $_; [ordered]@{ name = $g.Name; dname = $g.DName; mes = $gMesR[$ck]; sale = $gSaleR[$ck]; b = $bkCR[$ck] } })
    checks = @($res | ? { $_.Lvl -eq 2 } | % { $x = $_; $Ms = @($x.Ms); $Ds = @($x.Ds)
      [ordered]@{ cust = $x.Cust; item = $(if ($Ds.Count) { $Ds[0].Nm } else { $Ms[0].Nm }); pnM = (@($Ms | % Pn | select -Unique) -join ', '); pnD = (@($Ds | % Pn | select -Unique) -join ', '); kind = $x.Kind; cls = $x.Cls
        mes = @(if ($Ms.Count) { SegTxt $Ms $true }); day = @(if ($Ds.Count) { SegTxt $Ds $false }); diff = [math]::Round($(if ($Ms.Count -and $Ds.Count) { $x.DA - $x.MA } elseif ($Ms.Count) { - $x.MA } else { $x.DA }), 0)
        bad = $x.BadA; price = $x.PrA; qa = $x.QA; judge = $x.Judge
        inSale = -not ($Ms.Count -eq 0 -and @($Ds | ? { $_.Cat -notin 'carry', 'bad' }).Count -eq 0)   # 영업에만 있고 다음 달로 넘긴 줄 = 이번 달 매출·계단에 안 들어감
        parts = @($x.Parts | % { $pt = $_; [ordered]@{ t = $pt.T; q = $pt.Q; um = $(if ($null -ne $pt.UM) { [math]::Round([double]$pt.UM, 2) }); ud = $(if ($null -ne $pt.UD) { [math]::Round([double]$pt.UD, 2) }); a = [math]::Round([double]$pt.A, 0); why = $pt.Why } })
        mesNo = (@($Ms | % NO) -join ', '); mesLot = (@($Ms | % Lot | ? { $_ } | select -Unique) -join ', '); dayRows = (@($Ds | % R) -join ', ') } })
    retro = @($rtRes | % { [ordered]@{ cust = $_.Cust; item = $_.Nm; pn = $_.Pn; row = $_.R; note = $_.Note; q = $_.Q; u = $_.U; a = [math]::Round($_.A, 0); price = $_.Price; ratio = $(if ($null -ne $_.Ratio) { [math]::Round($_.Ratio, 4) }); ok = $_.Ok; match = $_.Match; judge = $_.Judge; lowU = $_.LowU } })
    returns = @(@($daily | ? { $_.Cat -eq 'ret' }) | group Cust | % { $cg = $_; $mx = @($retMix | ? { $_.Cust -eq $cg.Name }); [ordered]@{ cust = $cg.Name; items = (@($cg.Group | % Nm | select -Unique) -join ', '); n = $cg.Count; q = [double](($cg.Group | measure Q -Sum).Sum); a = [math]::Round([double](($cg.Group | measure A -Sum).Sum), 0); dates = (@($cg.Group | % { DT $_.D } | select -Unique) -join '·'); note = (@($cg.Group | % { (@($_.B, $_.Ex) | ? { $_ }) -join ' ' } | ? { $_ } | select -Unique) -join ' / '); mix = $(if ($mx.Count) { "소급 줄들과 같은 날 비고 없이 적힌 {0}줄 {1:N0}원 (일별마감 {2}행) — 불량 반품이 맞는지 영업 확인" -f $mx.Count, [double](($mx | measure A -Sum).Sum), (@($mx | % R) -join '·') } else { '' }) } })
    claims = @($claims | % { [ordered]@{ cust = $_.Cust; item = "$($_.Nm) $($_.Pn)".Trim(); row = $_.R; date = (DT $_.D); a = [math]::Round($_.A, 0); note = (@($_.B, $_.Ex) | ? { $_ }) -join ' ' } })
    confirm = @($conf | % { [ordered]@{ cust = $_.거래처; kind = $_.종류; text = $_.내용; date = $_.확인일 } })
  }
  [IO.File]::WriteAllText($Json, ($J | ConvertTo-Json -Depth 8), (New-Object Text.UTF8Encoding $false))
  "json: $Json"
}
if ($env:ONLY_CSV -or $NoExcel) { return }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Add(); while ($wb.Worksheets.Count -lt 3) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
  $s1 = $wb.Worksheets.Item(1); $s1.Name = '쉽게 보기'
  $s2 = $wb.Worksheets.Item(2); $s2.Name = '확인 부탁 (다른 것만)'
  $s3 = $wb.Worksheets.Item(3); $s3.Name = '1대1 전체'
  Write-Sheet $s2 "$($yy)년 $mLab MES ↔ 영업 일별마감 — 확인 부탁드릴 것 $($cnt.Chk)건" "노란 칸 = MES와 영업 자료가 달라서 어느 쪽이 맞는지 확인이 필요한 것. 왼쪽(파랑) = MES, 가운데(녹색) = 영업 일별마감 $($dSheet) 시트." $chkRows
  Write-Sheet $s3 "$($yy)년 $mLab MES ↔ 영업 일별마감 — 한 줄씩 맞춘 전체 ($($res.Count)건)" "색 없음 = 같음 / 연한 파랑 = 다르지만 정상(이월·반품·소급·$pLab 출고분 등) / 노랑 = 확인 부탁. 같은 번호에 여러 줄 = 한쪽이 나눠 적은 것(합계로 맞춤)." $allRows

  # ---------- 쉽게 보기 (첫 시트) ----------
  $ws = $s1; $ws.Cells.Font.Name = '맑은 고딕'; $ws.Cells.Font.Size = 11
  function W($r, $c, $v) { $a = New-Object 'object[,]' 1, 1; $a[0,0] = $(if ($null -ne $v) { $v.PSObject.BaseObject } else { $null }); try { $ws.Cells.Item($r, $c).Value2 = $a } catch { throw ("엑셀 칸 쓰기 실패 {0}행 {1}열 [{2}] {3} / 합친 칸 {4} {5} / 시트 {6}" -f $r, $c, $(if ($null -ne $v) { $v.GetType().Name }), "$v", $ws.Cells.Item($r, $c).MergeCells, $ws.Cells.Item($r, $c).MergeArea.Address(), $ws.Name) } }
  function WF($r, $c, $f) { $ws.Cells.Item($r, $c).Formula = $f }
  function MG($r, $c1, $c2) { $rg = $ws.Range($ws.Cells.Item($r, $c1), $ws.Cells.Item($r, $c2)); $rg.Merge(); $rg.WrapText = $true; $rg.VerticalAlignment = -4108 }
  function Sec($r, $text) { W $r 1 $text; $ws.Cells.Item($r, 1).Font.Bold = $true; $ws.Cells.Item($r, 1).Font.Size = 13; $ws.Cells.Item($r, 1).Font.Color = 0x7F3F1F }
  function Box($r1, $r2, $c2) { $rg = $ws.Range($ws.Cells.Item($r1, 1), $ws.Cells.Item($r2, $c2)); $rg.Borders.LineStyle = 1; $rg.Borders.Color = 0xA6A6A6 }
  function Hd($r, $c2) { $rg = $ws.Range($ws.Cells.Item($r, 1), $ws.Cells.Item($r, $c2)); $rg.Font.Bold = $true; $rg.Interior.Color = 0xE0E0E0; $rg.HorizontalAlignment = -4108; $rg.VerticalAlignment = -4108; $rg.WrapText = $true }
  $widths = @(22, 30, 17, 17, 17, 17, 17, 17, 17, 15, 15, 24, 18); for ($j = 0; $j -lt 13; $j++) { $ws.Columns.Item($j + 1).ColumnWidth = $widths[$j] }
  $saleJp = $saleTot - $saleDom
  W 1 1 "$($yy)년 $mLab MES 출고 ↔ 영업 일별마감 — 쉽게 보기"; $ws.Cells.Item(1,1).Font.Size = 16; $ws.Cells.Item(1,1).Font.Bold = $true
  W 2 1 "만든 날 $((Get-Date).ToString('yyyy-MM-dd')) · 국내 거래처(신코·코마츠 포함) · 자세한 줄은 '확인 부탁 (다른 것만)'·'1대1 전체' 시트"; $ws.Cells.Item(2,1).Font.Color = 0x808080

  $r = 4; Sec $r '1. 두 자료가 뭔가요?'
  $r++; W $r 1 'MES'; MG $r 2 13 | Out-Null; W $r 2 "공장에서 물건이 나간 기록. $($mLab)에 트럭에 실려 나간 것만 있음. 반품은 적지 않음."
  $r++; W $r 1 '영업 일별마감'; MG $r 2 13 | Out-Null; W $r 2 "국내영업이 세금계산서를 끊으려고 적는 표($dSheet 시트). $($mLab)에 계산서를 끊은 것 = $mLab 매출. 지난달에 나갔는데 이번 달에 계산서 끊은 것, 반품, 단가 소급도 여기 들어감."
  $r++; W $r 1 '왜 금액이 다른가'; MG $r 2 13 | Out-Null; W $r 2 "MES는 '언제 나갔나', 영업은 '언제 계산서를 끊었나'라서 금액이 대부분 다름 — 이건 정상. 아래 계단에서 이유별로 더하고 빼면 1원도 안 틀리고 맞음. 진짜 다른 건 ⑧번(노란색)뿐이고, 그것도 '단가 차이'와 '불량'으로 나눠 놓음."
  foreach ($k in 5..7) { $ws.Cells.Item($k, 1).Font.Bold = $true; $ws.Rows.Item($k).RowHeight = 33 }
  Box 5 7 13

  $r = 9; Sec $r "2. MES 금액에서 출발해서 영업 매출까지 (계단)"
  $r++; W $r 1 '단계'; MG $r 1 2 | Out-Null; W $r 3 '금액 (원)'; W $r 4 '쉬운 설명'; MG $r 4 10 | Out-Null; W $r 11 '영업에 물어볼까?'; Hd $r 11
  $steps = @(, @("출발: MES $mLab에 나간 물건", $mesTot, "MES에 $mLab 출고로 적힌 국내 $($mes.Count)줄의 금액 (신코·코마츠 포함)", '', 0))
  foreach ($sd in $stepDefs) { $steps += , @($sd.Label, $bkR[$sd.Key], $sd.Desc, $sd.Ask, $sd.Lvl) }
  $r0 = $r + 1
  foreach ($s in $steps) { $r++; W $r 1 $s[0]; MG $r 1 2 | Out-Null; W $r 3 ([math]::Round([double]$s[1], 0)); W $r 4 $s[2]; MG $r 4 10 | Out-Null; W $r 11 $s[3]; $ws.Rows.Item($r).RowHeight = 33
    if ($s[4] -eq 2) { $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,11)).Interior.Color = 0x99FFFF; $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,11)).Font.Bold = $true }
    elseif ($s[4] -eq 0) { $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,11)).Font.Bold = $true; $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,11)).Interior.Color = 0xF2E6DC } }
  $r++; W $r 1 "도착: 영업 $mLab 매출"; MG $r 1 2 | Out-Null; WF $r 3 "=SUM(C$($r0):C$($r - 1))"
  W $r 4 ("영업 일별마감 {2} 시트의 {3} 매출 = 국내 {0:N0}원 + 신코·코마츠 {1:N0}원" -f $saleDom, $saleJp, $dSheet, $mLab); MG $r 4 10 | Out-Null
  W $r 11 $(if ([math]::Abs($saleTot - ($mesTot + ($bk.Values | measure -Sum).Sum)) -lt 1) { '맞음 (1원도 안 틀림)' } else { '안 맞음!' })
  $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,11)).Font.Bold = $true; $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,11)).Interior.Color = 0xD9EFE2; $ws.Rows.Item($r).RowHeight = 33
  $ws.Range("C$($r0):C$r").NumberFormat = '#,##0'; Box ($r0 - 1) $r 11
  $ws.Range("A$($r0):B$r").VerticalAlignment = -4108; $ws.Range("C$($r0):C$r").VerticalAlignment = -4108; $ws.Range("K$($r0):K$r").VerticalAlignment = -4108; $ws.Range("K$($r0):K$r").HorizontalAlignment = -4108

  # 3. 영업에 물어볼 것 (거래처·품목별)
  $chk = @($res | ? { $_.Lvl -eq 2 })
  $r += 2; Sec $r ("3. ⑧ 정말 다른 것 — {0}곳, 금액 차이 합계 {1:N0}원 = 단가 차이 {2:N0}원 + 불량 {3:N0}원" -f @($chk | % Cust | select -Unique).Count, [math]::Round([double](($chk | % { $_.DA - $_.MA } | measure -Sum).Sum), 0), [math]::Round($bk.chkP, 0), [math]::Round($bk.chkB, 0))
  $r++; W $r 1 ("불량 = 영업 자료에 '불량대체'(무상, 0원)로 적힌 수량만큼. 단가 차이 = 같은 수량을 1개씩 짝지어 MES 단가와 계산서 단가가 다른 만큼(정확한 단가·소급분은 '판단' 칸). 확인 필요 = 수량이 안 맞는 등 단가·불량으로 설명이 안 되는 것." + $(if ($conf.Count) { ' 영업 확인 반영: ' + ((@($conf | % { "$($_.거래처) $($_.내용)($($_.확인일))" })) -join ' / ') } else { '' })); MG $r 1 13 | Out-Null; $ws.Cells.Item($r, 1).Font.Color = 0x595959
  $r++; W $r 1 '거래처'; W $r 2 '품목'; W $r 3 '무엇이 다른가'; MG $r 3 4 | Out-Null; W $r 5 'MES에는'; MG $r 5 6 | Out-Null; W $r 7 '영업 자료에는'; MG $r 7 8 | Out-Null; W $r 9 '금액 차이 (영업 − MES)'; W $r 10 '그중 불량'; W $r 11 '그중 단가 차이'; W $r 12 '판단 · 할 일'; MG $r 12 13 | Out-Null; Hd $r 13; $ws.Rows.Item($r).RowHeight = 33
  $q1 = $r + 1; $badR = @()
  function Desc($rows, $isM) {
    $isB = { param($o) ((-not $isM -and $o.Bd) -or ($isM -and $o.Blank)) }
    $o = foreach ($gq in @(@($rows | ? { -not (& $isB $_) }) | group { "$($_.U)" })) { "{0:N0}개 × {1:N0}원 ({2})" -f [double](($gq.Group | measure Q -Sum).Sum), [double]$gq.Name, (@($gq.Group | % { DT $_.D } | select -Unique) -join '·') }
    $bdR = @($rows | ? { & $isB $_ }); if ($bdR.Count) { $o = @($o) + @("불량대체(0원) {0:N0}개 ({1})" -f [double](($bdR | measure Q -Sum).Sum), (@($bdR | % { DT $_.D } | select -Unique) -join '·')) }
    (@($o) -join "`n") }
  foreach ($cg in @($chk | group Cust)) {
    foreach ($ig in @($cg.Group | group { if ($_.Ms.Count) { $_.Ms[0].Nm } else { $_.Ds[0].Nm } })) {
      $xs = @($ig.Group); $kinds = @($xs | % Kind | select -Unique)
      $allM = @($xs | % { $_.Ms } | ? { $_ }); $allD = @($xs | % { $_.Ds } | ? { $_ })
      $what = switch -regex ($kinds[0]) {
        '단가' { "단가가 다름 ({0}번 출고)" -f $xs.Count }
        '불량대체 다름' { $uMs = [double]((@($allM | ? { -not $_.Blank }) | group D | select -First 1 | % { $_.Group } | % U | measure -Sum).Sum); $uDs = [double](@($allD | ? { -not $_.Bd } | % U)[0]); '불량대체(무상)로 나간 것이 MES에는 금액으로 들어감' + $(if ([math]::Abs($uMs - $uDs) -ge 1) { " + 단가도 다름" }) + $(if ((@($allM | % D | select -Unique) -join ',') -ne (@($allD | % D | select -Unique) -join ',')) { " + 날짜도 다름" }) }
        '영업에만' { '영업 자료엔 불량대체로 나갔는데 MES에 출고가 없음' }
        '품번' { '품번·품명이 다름 (같은 날·수량·단가)' }
        default { $kinds -join ', ' } }
      $ask = switch -regex ($kinds[0]) {
        '단가' { '어느 단가가 맞나요? MES 단가를 고쳐야 하나요?' }
        '불량대체 다름' { '불량대체 수량·출고일이 맞나요? MES 금액을 비워야 하나요?' }
        '영업에만' { 'MES에 출고 입력이 빠진 건가요?' }
        '품번' { '실제로 나간 품번은 어느 쪽인가요?' }
        default { '어느 쪽이 맞나요?' } }
      $nmT = if ($allD.Count -and $allM.Count) { "$($allD[0].Nm)`n(품번 $($allM[0].Pn))" } elseif ($allM.Count) { "$($allM[0].Nm)`n(품번 $($allM[0].Pn))" } else { "$($allD[0].Nm)`n(품번 $($allD[0].Pn))" }
      if ($kinds[0] -match '품번') { $nmT = "MES: $($allM[0].Nm) ($($allM[0].Pn))`n영업: $($allD[0].Nm) ($($allD[0].Pn))" }
      if (@($allM | % Nm | select -Unique).Count -gt 1) { $nmT = (@($allM | % Nm | select -Unique) -join ' + ') + "`n(" + (@($allM | % Pn | select -Unique) -join ', ') + ')' }
      if ($what -match '단가도') { $ask += ' 단가는 어느 쪽이 맞나요?' }; if ($what -match '날짜도') { $ask += ' 출고일은 언제가 맞나요?' }
      $r++; W $r 1 $cg.Name; W $r 2 $nmT; W $r 3 $what; MG $r 3 4 | Out-Null
      W $r 5 $(if ($allM.Count) { Desc $allM $true } else { '없음' }); MG $r 5 6 | Out-Null
      W $r 7 $(if ($allD.Count) { Desc $allD $false } else { '없음' }); MG $r 7 8 | Out-Null
      W $r 9 ([math]::Round([double](($xs | % { $_.DA - $_.MA } | measure -Sum).Sum), 0))
      $sB = [math]::Round([double](($xs | % BadA | measure -Sum).Sum), 0); $sP = [math]::Round([double](($xs | % PrA | measure -Sum).Sum), 0)
      if ($sB -ne 0 -or @($xs | ? { $_.Judge -match '불량' }).Count) { W $r 10 $sB }; if ($sP -ne 0) { W $r 11 $sP }
      $jt = (@($xs | % Judge | ? { $_ } | select -Unique) -join "`n"); if (-not $jt) { $jt = $ask }
      W $r 12 $jt; MG $r 12 13 | Out-Null
      if ($sB -ne 0 -or $jt -match '^불량') { $badR += $r }
      $lnN = [math]::Max(2, [math]::Max(@($allM | group U).Count, @($allD | group U).Count)); $lnJ = @($jt -split "`n").Count + [math]::Floor($jt.Length / 40); $ws.Rows.Item($r).RowHeight = [math]::Min(160, 17 * ([math]::Max($lnN, $lnJ) + 1))
    }
  }
  $ws.Range("A$($q1):M$r").VerticalAlignment = -4108; $ws.Range("A$($q1):B$r").WrapText = $true; $ws.Range("I$($q1):K$r").NumberFormat = '#,##0'
  $ws.Range("A$($q1):M$r").Interior.Color = 0xCCFFFF; foreach ($br in $badR) { $ws.Range("J$br").Interior.Color = 0xCCCCFF; $ws.Range("J$br").Font.Bold = $true }   # 불량 = 연한 빨강
  Box ($q1 - 1) $r 13
  $r++; W $r 1 '합계'; foreach ($cl in 'I', 'J', 'K') { WF $r ([int][char]$cl - 64) "=SUM($cl$($q1):$cl$($r - 1))"; $ws.Range("$cl$r").NumberFormat = '#,##0' }; $ws.Range("A$($r):M$r").Font.Bold = $true; Box $r $r 13

  # 4. 불량을 단가 소급으로 넣은 것이 있나? (영업 소급 줄 전부 점검 — 지난 시트에서 판 수량을 세어 맞춤)
  $r += 2; Sec $r ("4. 불량을 '단가 소급'으로 넣은 것이 있나? — 영업 자료의 소급 줄 {0}개 전부 점검" -f $rtRes.Count)
  $r++; W $r 1 "진짜 소급 = (예전에 판 수량) × (1개당 단가 차이). 단가 차이는 보통 제품값의 몇 %. 불량을 소급으로 넣었다면 1개당 금액이 제품값 전체이거나, 수량이 판 수량과 안 맞음. 판 수량은 일별마감 지난 시트에서 도구가 직접 셈(판 것 − 반품, 불량대체·이월 빼고)."; MG $r 1 13 | Out-Null; $ws.Cells.Item($r, 1).Font.Color = 0x595959; $ws.Rows.Item($r).RowHeight = 30
  $r++; foreach ($hh in @(@(1, '거래처'), @(2, '품목 (일별마감 행)'), @(3, '소급 수량'), @(4, '1개당 단가 차이'), @(5, '소급 금액'), @(6, '제품 1개 값'), @(7, '차이가 제품값의 몇 %'), @(8, '판 수량과 맞나'), @(12, '판단'))) { W $r $hh[0] $hh[1] }; MG $r 8 11 | Out-Null; MG $r 12 13 | Out-Null; Hd $r 13; $ws.Rows.Item($r).RowHeight = 33
  $s1r = $r + 1
  foreach ($o in $rtRes) {
    $r++
    W $r 1 $o.Cust; W $r 2 ("{0} {1}`n(일별마감 {2}행{3})" -f $o.Nm, $o.Pn, $o.R, $(if ($o.Note) { ", 비고 $($o.Note)" } elseif ($o.LowU) { ', 표시 없음 — 단가가 아주 작아 소급으로 봄' } else { '' })).Replace('  ', ' ')
    if ($null -ne $o.Q) { W $r 3 $o.Q }; if ($null -ne $o.U) { W $r 4 $o.U }; W $r 5 $o.A; if ($o.Price) { W $r 6 $o.Price }; if ($null -ne $o.Ratio) { W $r 7 $o.Ratio }
    W $r 8 $o.Match; MG $r 8 11 | Out-Null; W $r 12 $o.Judge; MG $r 12 13 | Out-Null
    if ($o.Judge -match '^★') { $ws.Range("A$($r):M$r").Interior.Color = 0x99FFFF }
    $ws.Rows.Item($r).RowHeight = [math]::Max(33, 15 * [math]::Ceiling($o.Match.Length / 45))
  }
  if (-not $rtRes.Count) { $r++; W $r 1 '이번 달 영업 자료에 소급 줄 없음'; MG $r 1 13 | Out-Null }
  $ws.Range("C$($s1r):F$r").NumberFormat = '#,##0'; $ws.Range("G$($s1r):G$r").NumberFormat = '0.0%'; $ws.Range("A$($s1r):M$r").VerticalAlignment = -4108; $ws.Range("A$($s1r):M$r").WrapText = $true; Box ($s1r - 1) $r 13
  $r++; W $r 1 '합계'; WF $r 5 "=SUM(E$($s1r):E$($r - 1))"; $ws.Range("E$r").NumberFormat = '#,##0'; $ws.Range("A$($r):M$r").Font.Bold = $true; Box $r $r 13
  # 클레임
  if ($claims.Count) {
    $r += 2; W $r 1 "불량 클레임 (불량 때문에 돈으로 깎아 준 것 — 소급이 아니라 불량, 위 계단 '불량 클레임'):"; MG $r 1 13 | Out-Null; $ws.Cells.Item($r, 1).Font.Bold = $true
    foreach ($d in $claims) { $r++; W $r 1 $d.Cust; W $r 2 ("{0} {1} (일별마감 {2}행, {3})" -f $d.Nm, $d.Pn, $d.R, (DT $d.D)); W $r 5 $d.A; W $r 8 ((@($d.B, $d.Ex) | ? { $_ }) -join ' '); MG $r 8 13 | Out-Null; $ws.Range("E$r").NumberFormat = '#,##0'; $ws.Range("A$($r):M$r").Interior.Color = 0xCCCCFF; Box $r $r 13 }
  }
  # 원래 단가 그대로 마이너스인 줄 = 불량·반품 (소급 아님)
  $r += 2; W $r 1 "반대로, 원래 단가 그대로 마이너스인 줄 = 물건이 통째로 돌아온 것(불량·반품). 소급이 아니라 위 계단 ③에 들어감:"; MG $r 1 13 | Out-Null; $ws.Cells.Item($r, 1).Font.Bold = $true
  $r++; foreach ($hh in @(@(1, '거래처'), @(2, '품목'), @(3, '줄 수'), @(4, '돌아온 수량'), @(5, '금액'), @(6, '날짜'), @(8, '참고 (영업 비고)'))) { W $r $hh[0] $hh[1] }; MG $r 6 7 | Out-Null; MG $r 8 13 | Out-Null; Hd $r 13
  $s2r = $r + 1
  foreach ($cgR in @(@($daily | ? { $_.Cat -eq 'ret' }) | group Cust)) {
    $r++; $its = @($cgR.Group | % Nm | select -Unique)
    W $r 1 $cgR.Name; W $r 2 ($its -join ', '); W $r 3 $cgR.Count; W $r 4 ([double](($cgR.Group | measure Q -Sum).Sum)); W $r 5 ([double](($cgR.Group | measure A -Sum).Sum))
    W $r 6 (@($cgR.Group | % { DT $_.D } | select -Unique) -join '·'); MG $r 6 7 | Out-Null
    $nts = @($cgR.Group | % { (@($_.B, $_.Ex) | ? { $_ }) -join ' ' } | ? { $_ } | select -Unique)
    $mx = @($retMix | ? { $_.Cust -eq $cgR.Name })
    $nt = if ($mx.Count) { "★ 소급 줄들과 같은 날({0}) 비고 없이 적힌 {1}줄 {2:N0}원 (일별마감 {3}행) — 1개당 원래 단가 그대로라 소급이 아니라 불량·반품 → 영업에 '불량 반품이 맞는지' 확인" -f (DT $mx[0].D), $mx.Count, [double](($mx | measure A -Sum).Sum), ((@($mx | % R)) -join '·') } else { $nts -join ' / ' }
    W $r 8 $nt; MG $r 8 13 | Out-Null
    if ($mx.Count) { $ws.Range("A$($r):M$r").Interior.Color = 0x99FFFF }
    $ws.Rows.Item($r).RowHeight = 33
  }
  $ws.Range("C$($s2r):E$r").NumberFormat = '#,##0'; $ws.Range("A$($s2r):M$r").VerticalAlignment = -4108; $ws.Range("A$($s2r):M$r").WrapText = $true; Box ($s2r - 1) $r 13
  $r++; W $r 1 '합계'; WF $r 5 "=SUM(E$($s2r):E$($r - 1))"; $ws.Range("E$r").NumberFormat = '#,##0'; $ws.Range("A$($r):M$r").Font.Bold = $true; Box $r $r 13
  $nBadRt = @($rtRes | ? { $_.Judge -match '^★' }).Count
  $r += 2; W $r 1 $(if (-not $nBadRt) { "결론: 소급 줄 $($rtRes.Count)개는 모두 '판 수량 × 단가 차이'로 딱 맞음 → 불량을 단가 소급으로 넣은 것은 못 찾음." + $(if ($retMix.Count) { ' 다만 소급 줄들과 섞여 있는 마이너스 줄(★)은 불량 반품이 맞는지 영업에 확인.' } else { '' }) + " 불량은 3번 표 '그중 불량'." } else { "결론: 소급 줄 중 $nBadRt 개(★)는 판 수량과 못 맞췄거나 1개당 금액이 큼 → 영업에 소급 근거 확인. 나머지는 판 수량 × 단가 차이로 딱 맞음." }); MG $r 1 13 | Out-Null
  $ws.Range("A$($r):M$r").Interior.Color = 0x99FFFF; $ws.Cells.Item($r, 1).Font.Bold = $true; $ws.Rows.Item($r).RowHeight = 36

  $r += 2; Sec $r '5. 거래처별로 보면 (위 계단을 거래처마다 나눈 것)'
  $keys = @($stepDefs | % Key); $kLab = @($stepDefs | % Short)

  $nK = $keys.Count; $cRes = 3 + $nK; $cOk = 4 + $nK; $lRes = [char](64 + $cRes); $lLastK = [char](64 + 2 + $nK); $lOk = [char](64 + $cOk)
  $r++; $hd4 = @('거래처', "MES $mLab 출고") + $kLab + @("영업 $mLab 매출 (결과)", '계산 맞나')
  for ($j = 0; $j -lt $hd4.Count; $j++) { W $r ($j + 1) $hd4[$j] }; Hd $r $cOk; $ws.Rows.Item($r).RowHeight = 33
  for ($j = 0; $j -lt $nK; $j++) { if ($keys[$j] -like 'chk*' -or $keys[$j] -eq 'check') { $ws.Cells.Item($r, 3 + $j).Interior.Color = 0x66FFFF } }
  $c1 = $r + 1
  foreach ($gk in $groups.Keys) {
    $g = $groups[$gk]; $r++
    $nm = if ($g.M.Count -and $g.DName -and (& $kNorm $g.DName) -ne $gk) { "$($g.Name)`n(영업: $($g.DName))" } else { $g.Name }
    W $r 1 $nm; W $r 2 ([math]::Round([double](($g.M | measure A -Sum).Sum), 0))
    for ($j = 0; $j -lt $nK; $j++) { $v = if ($bkCR[$gk].Contains($keys[$j])) { [double]$bkCR[$gk][$keys[$j]] } else { $null }
      if ($null -ne $v -and $v -ne 0) { W $r (3 + $j) $v; if ($keys[$j] -like 'chk*' -or $keys[$j] -eq 'check') { $ws.Cells.Item($r, 3 + $j).Interior.Color = $(if ($keys[$j] -eq 'chkB') { 0xCCCCFF } else { 0x99FFFF }); $ws.Cells.Item($r, 1).Interior.Color = 0x99FFFF } } }
    W $r $cRes ([math]::Round([double]((@($g.D | ? { $_.Cat -notin 'carry', 'bad' }) | measure A -Sum).Sum), 0))
    WF $r $cOk "=IF(ABS(B$r+SUM(C$($r):$lLastK$r)-$lRes$r)<1,""맞음"",""다름"")"
    if (@($res | ? { $_.G -eq $gk -and $_.Lvl -eq 2 }).Count) { $ws.Cells.Item($r, 1).Interior.Color = 0x99FFFF }
  }
  $r++; W $r 1 '합계'; for ($j = 2; $j -le $cRes; $j++) { $cl = [char](64 + $j); WF $r $j "=SUM($cl$($c1):$cl$($r - 1))" }; WF $r $cOk "=IF(ABS(B$r+SUM(C$($r):$lLastK$r)-$lRes$r)<1,""맞음"",""다름"")"
  $ws.Range("A$($r):$lOk$r").Font.Bold = $true; $ws.Range("A$($r):$lOk$r").Interior.Color = 0xD9EFE2
  $ws.Range("B$($c1):$lRes$r").NumberFormat = '#,##0;-#,##0;'; $ws.Range("A$($c1):A$r").WrapText = $true; $ws.Range("$lOk$($c1):$lOk$r").HorizontalAlignment = -4108; Box ($c1 - 1) $r $cOk
  $ws.Range("A$($c1):$lOk$r").VerticalAlignment = -4108

  # 6. 말 풀이
  $r += 2; Sec $r '6. 말 풀이'
  $words = @(
    @('이월', "물건은 나갔는데 계산서를 다음 달에 끊는 것. 영업 자료 비고·매출이월여부 칸의 '$nLab 이월'"),
    @('반품', '고객이 돌려보낸 물건. 영업 자료에 마이너스로 적음. MES에는 없음'),
    @('단가 소급', '단가가 바뀌어 이미 판 물건의 차액만 나중에 청구(또는 돌려줌). 금액 = 판 수량 × 1개당 차이(제품값의 몇 %)'),
    @('불량대체', '불량 난 물건을 새 물건으로 바꿔 보내는 것 — 무상이라 금액 0원이어야 함'),
    @('불량 반품', '불량이라 물건이 통째로 돌아온 것 — 원래 단가 그대로 마이너스. 소급과 다름'),
    @('교체품 (Replacement)', '신코에 바꿔 보낸 물건. MES 금액 0원'),
    @('출고Lot · NO', "MES에서 그 출고를 찾는 번호. '1대1 전체' 시트에 줄마다 있음")
  )
  $w1 = $r + 1
  foreach ($w in $words) { $r++; W $r 1 $w[0]; W $r 2 $w[1]; MG $r 2 13 | Out-Null; $ws.Cells.Item($r, 1).Font.Bold = $true }
  Box $w1 $r 13

  $ws.Activate(); $xl.ActiveWindow.DisplayGridlines = $false; $xl.ActiveWindow.Zoom = 90
  $ws.PageSetup.Orientation = 2; $ws.PageSetup.Zoom = $false; $ws.PageSetup.FitToPagesWide = 1; $ws.PageSetup.FitToPagesTall = $false
  $wb.SaveAs($Out, 51); $wb.Close($false)
  "저장: $Out"
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }

# 점검용 csv (scratchpad)
$res | % { [pscustomobject]@{ 거래처 = $_.Cust; 결과 = $_.Kind; 단계 = $_.Lvl; MES = (($_.Ms | % { "$($_.Row)행 $(DT $_.D) $($_.Pn) [$($_.Nm)] $($_.Q)x$($_.U)=$($_.A)" }) -join ' ; '); 영업 = (($_.Ds | % { "$($_.R)행 $(DT $_.D) $($_.Pn) [$($_.Nm)] $($_.Q)x$($_.U)=$($_.A) [$($_.Cat)]" }) -join ' ; '); 설명 = $_.Why } } | Export-Csv -LiteralPath (Join-Path $base 'MES_영업_대조_점검.csv') -NoTypeInformation -Encoding UTF8
