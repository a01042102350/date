param([string]$Out, [int]$YM = 202611)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$base = "C:\ai\국내 해외 노빅스개발\$YM"
$yy = [math]::Floor($YM / 100); $mNo = $YM % 100; $nextNo = $mNo % 12 + 1; $prevNo = ($mNo + 10) % 12 + 1
function Num($x) { $d = 0.0; if ([double]::TryParse(("$x" -replace ',', ''), [ref]$d)) { $d } else { $null } }
function PK($x) { ("$x" -replace '[^A-Za-z0-9]', '').ToUpper() }
$kNorm = { param($x) (("$x" -replace '\(주\)|㈜|（주）|주식회사|\(유\)|\s', '' -replace '에스앤티', 'SNT' -replace '디엔솔루션즈', 'DN솔루션즈' -replace '^STX엔진방산$', 'STX엔진제1사업장').ToUpper()) }
function DT($n) { if ($n) { [DateTime]::FromOADate($n).ToString('M"/"d') } else { '' } }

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
  $wbD = $xl.Workbooks.Open("$base\$($yy)년 일별마감list.xlsx", 0, $true); $sD = $wbD.Worksheets.Item($dSheet); $dn = $sD.UsedRange.Rows.Count
  $dHdr = $sD.Range("A1:T1").Value2; $dCarryC = $null; for ($j = 1; $j -le 20; $j++) { if (("$($dHdr[1,$j])" -replace '\s', '') -eq '매출이월여부') { $dCarryC = $j } }
  if (-not $dCarryC) { $dScan = $sD.Range("J2:T$dn").Value2; $best = 0; for ($j = 1; $j -le 11; $j++) { $cntJ = 0; for ($i = 1; $i -le $dn - 1; $i++) { if ("$($dScan[$i,$j])" -match '^\s*\d{1,2}월\s*이월') { $cntJ++ } }; if ($cntJ -gt $best) { $best = $cntJ; $dCarryC = $j + 9 } } }
  $dv = $sD.Range("A1:T$dn").Value2; $dfm = $sD.Range("H1:H$dn").Formula; $wbD.Close($false)
  $gtRow = 0; $gtN = 0
  for ($i = 2; $i -le $dn; $i++) { if ("$($dfm[$i,1])" -match '^=SUM\((H\d+(?:,H\d+)+)\)') { $n0 = ($matches[1] -split ',').Count; if ($n0 -ge 8 -and $n0 -gt $gtN) { $gtN = $n0; $gtRow = $i } } }
  $covD = @{}; $subK = @{}; $subA = @{}
  for ($i = 2; $i -le $dn; $i++) { if ($gtRow -and $i -gt $gtRow) { break }; if ("$($dfm[$i,1])" -match '^=SUM\(H(\d+)(?::H(\d+))?\)$') { $a1 = [int]$matches[1]; $b1 = if ($matches[2]) { [int]$matches[2] } else { $a1 }; $subA[$i] = $a1; for ($k1 = $a1; $k1 -le $b1; $k1++) { $covD[$k1] = $i }; $subK[(& $kNorm $dv[$a1,2])] = $true } }
  $daily = @()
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
    $b0 = "$($dv[$i,9])".Trim(); $q0 = [double](Num $dv[$i,6]); $a0 = [double](Num $dv[$i,8])
    $dKv = if ($dCarryC) { "$($dv[$i,$dCarryC])".Trim() } else { '' }
    $isBd = "$($dv[$i,8])$b0" -match '불량\s*대체'
    $cat = if ($retroNo) { 'retro' }
           elseif ($b0 -match '불량반출') { 'bad' }
           elseif ($b0 -match "^$($nextNo)월\s*이월" -or $dKv -match "^$($nextNo)월\s*이월") { 'carry' }
           elseif ($isBd) { if ($ymD -eq $closeYM) { 'cur' } elseif ($ymD) { 'prev' } else { 'nodate' } }
           elseif ($advNo) { 'cur' }
           elseif ($subK[$k0] -and -not $covD[$i]) { 'carry' } elseif ($b0 -match '소급') { 'retro' } elseif ($a0 -lt 0 -or $q0 -lt 0) { 'ret' } elseif ($ymD -eq $closeYM) { 'cur' } elseif ($ymD) { 'prev' } else { 'nodate' }
    $tx0 = "$($dv[$i,2])|$($dv[$i,3])|$($dv[$i,4])|$($dv[$i,9])"
    $ek0 = if ($tx0 -match '금형|목형|패턴|툴링|TOOLING|중자\s*(금형|수정)|중자비') { '금형' } elseif ($tx0 -match '개발|샘플|SAMPLE|PPAP') { '샘플' } elseif ($tx0 -match '선급금') { '선급금' } else { '' }
    $daily += [pscustomobject]@{ Side = 'D'; R = $i; Cust = $c0; Key = $k0; D = $(if ($d0 -is [double]) { [math]::Floor($d0) } else { $null }); Nm = "$($dv[$i,3])".Trim(); Pn = $pn; P = (PK $pn)
      Q = $q0; U = [double](Num $dv[$i,7]); A = $(if ($isBd) { 0.0 } else { $a0 }); Bd = $isBd; B = $b0; Carry = $dKv; Cat = $cat; Etc = $ek0; Used = $false; YenU = $(if (Num $dv[$i,10]) { [double](Num $dv[$i,10]) } elseif (Num $dv[$i,9]) { [double](Num $dv[$i,9]) } else { $null }); Rate = (Num $dv[$i,12]) }
  }
  "일별마감 줄: $($daily.Count) (총합계 $gtRow 행 위)"
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); [GC]::Collect() }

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
function SameItem($m, $d) { if (-not $m.P -or -not $d.P) { return $false }; if ($m.P -eq $d.P) { return $true }; $s = if ($m.P.Length -le $d.P.Length) { $m.P } else { $d.P }; $l = if ($m.P.Length -le $d.P.Length) { $d.P } else { $m.P }; if ($s.Length -ge 5 -and $l.Contains($s)) { return $true }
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
    if ($x.PnDiff -and -not $nmSame) { $why += "품번·품명이 다름: MES '{0}' {1} / 영업 '{2}' {3} (같은 날·같은 수량·같은 단가라 같은 출고로 짝지음) → 어느 품번이 맞는지 확인 부탁" -f $Ms[0].Pn, $Ms[0].Nm, $Ds[0].Pn, $Ds[0].Nm; $lvl = 2; if ($kind -like '같음*') { $kind = '품번·품명 다름' } }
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
    elseif ($d.Cat -eq 'retro') { $kind = '단가 소급'; $lvl = 1; $why += '단가 소급 — 물건 출고가 아니라 MES에 없음 (정상)' }
    elseif ($d.Cat -eq 'bad') { $kind = '불량반출'; $lvl = 1; $why += '불량반출 (참고)' }
    elseif ($d.Etc -eq '금형') { $kind = '금형비·목형'; $lvl = 1; $why += '금형비·목형 등 물건 출고가 아니라 MES에 없음 (정상으로 봄)' }
    elseif ($d.Etc -eq '선급금') { $kind = '선급금'; $lvl = 1; $why += '선급금 — 물건 출고가 아님 (정상)' }
    elseif ($null -eq $d.D -and $d.Q -eq 0) { $kind = '비용 정산 등'; $lvl = 1; $why += "출하일·수량 없는 줄('$($d.Nm)', $('{0:N0}' -f $d.A)원) — 물건 출고가 아니라 MES에 없음 (정상으로 봄)" }
    elseif ($old -and $d.Cat -eq 'carry') { $kind = "예전 출고 · $nLab 로 이월"; $lvl = 1; $why += "$(ML $d.D) 출고분인데 아직 계산서 전이라 $nLab 로 넘김 — MES에는 $(ML $d.D) 출고로 있음 (정상)" }
    elseif ($old) { $kind = "$(ML $d.D) 출고분"; $lvl = 1; $why += "$(ML $d.D) 출고 → $mLab 계산서 — MES에는 $(ML $d.D) 출고로 있음 (정상)" }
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
$res | % { [pscustomobject]@{ 거래처 = $_.Cust; 결과 = $_.Kind; 단계 = $_.Lvl; MES = (($_.Ms | % { "$($_.Row)행 $(DT $_.D) $($_.Pn) [$($_.Nm)] $($_.Q)x$($_.U)=$($_.A)" }) -join ' ; '); 영업 = (($_.Ds | % { "$($_.R)행 $(DT $_.D) $($_.Pn) [$($_.Nm)] $($_.Q)x$($_.U)=$($_.A) [$($_.Cat)]" }) -join ' ; '); 설명 = $_.Why } } | Export-Csv -LiteralPath (Join-Path (Split-Path $PSCommandPath) '1대1_점검.csv') -NoTypeInformation -Encoding UTF8
# ---------- 다리 표: MES 11월 출고 → (더하고 빼기) → 영업 11월 매출 ----------
$bk = [ordered]@{ carry = 0.0; prev = 0.0; ret = 0.0; retro = 0.0; etc = 0.0; jp = 0.0; rep = 0.0; check = 0.0; mesonly = 0.0; dayonly = 0.0; other = 0.0; bad = 0.0 }
$bkC = @{}   # 거래처별
function AddB($g, $k, $v) { if ([math]::Abs($v) -lt 0.5) { return }; $script:bk[$k] += $v; if (-not $script:bkC.Contains($g)) { $script:bkC[$g] = [ordered]@{} }; if (-not $script:bkC[$g].Contains($k)) { $script:bkC[$g][$k] = 0.0 }; $script:bkC[$g][$k] += $v }
foreach ($x in $res) {
  $daC = [double]((@($x.Ds | ? { $_.Cat -eq 'carry' }) | measure A -Sum).Sum); $daB = [double]((@($x.Ds | ? { $_.Cat -eq 'bad' }) | measure A -Sum).Sum)
  if ($x.Ms.Count -and $x.Ds.Count) {
    $df = $x.DA - $x.MA
    $k = if ($x.Lvl -eq 2) { 'check' } elseif ($x.Jp -and $x.Kind -ne '교체품') { 'jp' } elseif ($x.Kind -eq '교체품') { 'rep' } else { 'other' }
    AddB $x.G $k $df; AddB $x.G 'carry' (-$daC); AddB $x.G 'bad' (-$daB)
  } elseif ($x.Ms.Count) { AddB $x.G 'mesonly' (-$x.MA) }
  else {
    $d = $x.Ds[0]
    if ($d.Cat -in 'carry', 'bad') { continue }
    $k = switch -regex ($x.Kind) { '^반품' { 'ret' } '소급' { 'retro' } '금형|비용|선급금' { 'etc' } '출고분' { 'prev' } default { 'dayonly' } }
    AddB $x.G $k $x.DA
  }
}
$mesTot = [double](($mes | measure A -Sum).Sum); $saleTot = [double]((@($daily | ? { $_.Cat -notin 'carry', 'bad' }) | measure A -Sum).Sum)
"다리 표: MES {0:N0} + 합 {1:N0} = {2:N0} / 영업 11월 매출 {3:N0}" -f $mesTot, (($bk.Values | measure -Sum).Sum), ($mesTot + ($bk.Values | measure -Sum).Sum), $saleTot
$bk.GetEnumerator() | % { "  {0} {1:N0}" -f $_.Key, $_.Value }
$jpK = @($groups.Keys | ? { $_ -match '^(신코|코마츠)$' })
$saleDom = [double]((@($daily | ? { $_.Cat -notin 'carry', 'bad' -and $jpK -notcontains $_.Key }) | measure A -Sum).Sum)
"영업 11월 매출 중 국내(신코·코마츠 뺌): {0:N0}" -f $saleDom
if ($env:ONLY_CSV) { return }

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
  function W($r, $c, $v) { $a = New-Object 'object[,]' 1, 1; $a[0,0] = $v; $ws.Cells.Item($r, $c).Value2 = $a }
  function WF($r, $c, $f) { $ws.Cells.Item($r, $c).Formula = $f }
  function MG($r, $c1, $c2) { $rg = $ws.Range($ws.Cells.Item($r, $c1), $ws.Cells.Item($r, $c2)); $rg.Merge(); $rg.WrapText = $true; $rg.VerticalAlignment = -4108 }
  function Sec($r, $text) { W $r 1 $text; $ws.Cells.Item($r, 1).Font.Bold = $true; $ws.Cells.Item($r, 1).Font.Size = 13; $ws.Cells.Item($r, 1).Font.Color = 0x7F3F1F }
  function Box($r1, $r2, $c2) { $rg = $ws.Range($ws.Cells.Item($r1, 1), $ws.Cells.Item($r2, $c2)); $rg.Borders.LineStyle = 1; $rg.Borders.Color = 0xA6A6A6 }
  function Hd($r, $c2) { $rg = $ws.Range($ws.Cells.Item($r, 1), $ws.Cells.Item($r, $c2)); $rg.Font.Bold = $true; $rg.Interior.Color = 0xE0E0E0; $rg.HorizontalAlignment = -4108; $rg.VerticalAlignment = -4108; $rg.WrapText = $true }
  $widths = @(22, 30, 17, 17, 17, 17, 17, 17, 17, 17, 18, 9); for ($j = 0; $j -lt 12; $j++) { $ws.Columns.Item($j + 1).ColumnWidth = $widths[$j] }
  $saleJp = $saleTot - $saleDom
  W 1 1 "$($yy)년 $mLab MES 출고 ↔ 영업 일별마감 — 쉽게 보기"; $ws.Cells.Item(1,1).Font.Size = 16; $ws.Cells.Item(1,1).Font.Bold = $true
  W 2 1 "만든 날 $((Get-Date).ToString('yyyy-MM-dd')) · 국내 거래처(신코·코마츠 포함) · 자세한 줄은 '확인 부탁 (다른 것만)'·'1대1 전체' 시트"; $ws.Cells.Item(2,1).Font.Color = 0x808080

  $r = 4; Sec $r '1. 두 자료가 뭔가요?'
  $r++; W $r 1 'MES'; MG $r 2 12 | Out-Null; W $r 2 "공장에서 물건이 나간 기록. $($mLab)에 트럭에 실려 나간 것만 있음. 반품은 적지 않음."
  $r++; W $r 1 '영업 일별마감'; MG $r 2 12 | Out-Null; W $r 2 "국내영업이 세금계산서를 끊으려고 적는 표($dSheet 시트). $($mLab)에 계산서를 끊은 것 = $mLab 매출. 지난달에 나갔는데 이번 달에 계산서 끊은 것, 반품, 단가 소급도 여기 들어감."
  $r++; W $r 1 '왜 금액이 다른가'; MG $r 2 12 | Out-Null; W $r 2 "MES는 '언제 나갔나', 영업은 '언제 계산서를 끊었나'라서 금액이 대부분 다름 — 이건 정상. 아래 계단에서 이유별로 더하고 빼면 1원도 안 틀리고 맞음. 진짜 이상한 건 ⑧번(노란색)뿐."; $null = "(MES)와 '언제 계산서를 끊었나'(영업)가 달라서 대부분 다름 — 이건 정상. 아래 계단에서 이유별로 더하고 빼면 1원도 안 틀리고 맞음. 진짜 이상한 건 ⑧번(노란색)뿐."
  foreach ($k in 5..7) { $ws.Cells.Item($k, 1).Font.Bold = $true; $ws.Rows.Item($k).RowHeight = 33 }
  Box 5 7 12

  $r = 9; Sec $r "2. MES 금액에서 출발해서 영업 매출까지 (계단)"
  $r++; W $r 1 '단계'; MG $r 1 2 | Out-Null; W $r 3 '금액 (원)'; W $r 4 '쉬운 설명'; MG $r 4 10 | Out-Null; W $r 11 '영업에 물어볼까?'; Hd $r 11
  $steps = @(
    @('출발: MES 11월에 나간 물건', $mesTot, "MES에 $mLab 출고로 적힌 국내 $($mes.Count)줄의 금액", '', 0),
    @('① 11월에 나갔지만 계산서는 12월', $bk.carry, "물건은 $($mLab)에 나갔는데 영업이 '$nLab 이월'로 넘김 → $nLab 매출. 빼야 함", '아니요 (정상)', 1),
    @('② 10월 이전에 나갔는데 계산서는 11월', $bk.prev, "지난달(또는 그 전)에 나간 물건을 $($mLab)에 계산서 끊음. MES에는 나간 달에 있으니 이번 달 MES엔 없음. 더해야 함", '아니요 (정상)', 1),
    @('③ 반품', $bk.ret, '돌아온 물건(마이너스). MES에는 반품을 안 적음', '아니요 (정상)', 1),
    @('④ 단가 소급', $bk.retro, '이미 판 물건의 단가를 나중에 고쳐 차액만 청구·차감 (명화 −1,999,128 등)', '아니요 (정상)', 1),
    @('⑤ 물건 없이 청구한 것', $bk.etc, '금형비·목형(두원 77,805,000 등)·비용 정산(현대로템 ESC 등). 물건이 안 나가니 MES에 없음', '아니요 (정상)', 1),
    @('⑥ 신코·코마츠 환율 차이', $bk.jp, 'MES는 1엔 = 8.5원으로 고정 계산, 영업은 실제 그날 환율. 엔화 금액은 맞음 (신코는 출하마다 엔화 단가도 조금씩 다름)', '아니요 (정상)', 1),
    @('⑦ 신코 교체품', $bk.rep, '교체품(Replacement)은 MES 금액이 0인데 영업은 청구 — 참고', '참고', 1),
    @('⑧ MES와 영업이 정말 다른 것', $bk.check, 'MES 단가가 틀리거나, 불량대체(무상)가 MES에 금액으로 들어간 것 등 → 아래 3번 표', '★ 예 — 이것만', 2)
  )
  $r0 = $r + 1
  foreach ($s in $steps) { $r++; W $r 1 $s[0]; MG $r 1 2 | Out-Null; W $r 3 ([math]::Round([double]$s[1], 0)); W $r 4 $s[2]; MG $r 4 10 | Out-Null; W $r 11 $s[3]; $ws.Rows.Item($r).RowHeight = 33
    if ($s[4] -eq 2) { $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,11)).Interior.Color = 0x99FFFF; $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,11)).Font.Bold = $true }
    elseif ($s[4] -eq 0) { $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,11)).Font.Bold = $true; $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,11)).Interior.Color = 0xF2E6DC } }
  $r++; W $r 1 '도착: 영업 11월 매출'; MG $r 1 2 | Out-Null; WF $r 3 "=SUM(C$($r0):C$($r - 1))"
  W $r 4 ("국내 {0:N0}원 (11월 국내매출 자동전표·세금계산서 금액과 같음) + 신코·코마츠 {1:N0}원" -f $saleDom, $saleJp); MG $r 4 10 | Out-Null
  W $r 11 $(if ([math]::Abs($saleTot - ($mesTot + ($bk.Values | measure -Sum).Sum)) -lt 1) { '맞음 (1원도 안 틀림)' } else { '안 맞음!' })
  $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,11)).Font.Bold = $true; $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,11)).Interior.Color = 0xD9EFE2; $ws.Rows.Item($r).RowHeight = 33
  $ws.Range("C$($r0):C$r").NumberFormat = '#,##0'; Box ($r0 - 1) $r 11
  $ws.Range("A$($r0):B$r").VerticalAlignment = -4108; $ws.Range("C$($r0):C$r").VerticalAlignment = -4108; $ws.Range("K$($r0):K$r").VerticalAlignment = -4108; $ws.Range("K$($r0):K$r").HorizontalAlignment = -4108

  # 3. 영업에 물어볼 것 (거래처·품목별)
  $chk = @($res | ? { $_.Lvl -eq 2 })
  $r += 2; Sec $r ("3. 영업에 물어볼 것 — {0}곳, 금액 차이 합계 {1:N0}원 (영업 − MES)" -f @($chk | % Cust | select -Unique).Count, [math]::Round([double](($chk | % { $_.DA - $_.MA } | measure -Sum).Sum), 0))
  $r++; W $r 1 '거래처'; W $r 2 '품목'; W $r 3 '무엇이 다른가'; MG $r 3 4 | Out-Null; W $r 5 'MES에는'; MG $r 5 6 | Out-Null; W $r 7 '영업 자료에는'; MG $r 7 8 | Out-Null; W $r 9 '금액 차이 (영업 − MES)'; W $r 10 '물어볼 말'; MG $r 10 12 | Out-Null; Hd $r 12; $ws.Rows.Item($r).RowHeight = 33
  $q1 = $r + 1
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
      W $r 9 ([math]::Round([double](($xs | % { $_.DA - $_.MA } | measure -Sum).Sum), 0)); W $r 10 $ask; MG $r 10 12 | Out-Null
      $lnN = [math]::Max(2, [math]::Max(@($allM | group U).Count, @($allD | group U).Count)); $ws.Rows.Item($r).RowHeight = [math]::Min(130, 17 * ($lnN + 1))
    }
  }
  $ws.Range("A$($q1):L$r").VerticalAlignment = -4108; $ws.Range("A$($q1):B$r").WrapText = $true; $ws.Range("I$($q1):I$r").NumberFormat = '#,##0'
  $ws.Range("A$($q1):L$r").Interior.Color = 0xCCFFFF; Box ($q1 - 1) $r 12
  $r++; W $r 1 '합계'; WF $r 9 "=SUM(I$($q1):I$($r - 1))"; $ws.Cells.Item($r, 9).NumberFormat = '#,##0'; $ws.Range("A$($r):L$r").Font.Bold = $true; Box $r $r 12

  # 4. 거래처별 계단
  $r += 2; Sec $r '4. 거래처별로 보면 (위 계단을 거래처마다 나눈 것)'
  $r++; $hd4 = @('거래처', 'MES 11월 출고', '① 12월로 넘김', '② 10월 이전 출고분', '③ 반품', '④ 단가 소급', '⑤ 물건 없이 청구', '⑥ 신코·코마츠 환율', '⑦ 교체품', '⑧ 정말 다른 것', '영업 11월 매출 (결과)', '계산 맞나')
  for ($j = 0; $j -lt 12; $j++) { W $r ($j + 1) $hd4[$j] }; Hd $r 12; $ws.Rows.Item($r).RowHeight = 33; $ws.Cells.Item($r, 10).Interior.Color = 0x66FFFF
  $c1 = $r + 1
  $keys = @('carry', 'prev', 'ret', 'retro', 'etc', 'jp', 'rep', 'check')
  foreach ($gk in $groups.Keys) {
    $g = $groups[$gk]; $r++
    $nm = if ($g.M.Count -and $g.DName -and (& $kNorm $g.DName) -ne $gk) { "$($g.Name)`n(영업: $($g.DName))" } else { $g.Name }
    W $r 1 $nm; W $r 2 ([math]::Round([double](($g.M | measure A -Sum).Sum), 0))
    for ($j = 0; $j -lt 8; $j++) { $v = if ($bkC.Contains($gk) -and $bkC[$gk].Contains($keys[$j])) { [math]::Round([double]$bkC[$gk][$keys[$j]], 0) } else { $null }; if ($null -ne $v -and $v -ne 0) { W $r (3 + $j) $v } }
    W $r 11 ([math]::Round([double]((@($g.D | ? { $_.Cat -notin 'carry', 'bad' }) | measure A -Sum).Sum), 0))
    WF $r 12 "=IF(ABS(B$r+SUM(C$($r):J$r)-K$r)<1,""맞음"",""다름"")"
    if ($bkC.Contains($gk) -and $bkC[$gk].Contains('check') -and [math]::Abs($bkC[$gk]['check']) -ge 0.5) { $ws.Cells.Item($r, 10).Interior.Color = 0x99FFFF }
    if (@($res | ? { $_.G -eq $gk -and $_.Lvl -eq 2 }).Count) { $ws.Cells.Item($r, 10).Interior.Color = 0x99FFFF; $ws.Cells.Item($r, 1).Interior.Color = 0x99FFFF }
  }
  $r++; W $r 1 '합계'; for ($j = 2; $j -le 11; $j++) { $cl = [char](64 + $j); WF $r $j "=SUM($cl$($c1):$cl$($r - 1))" }; WF $r 12 "=IF(ABS(B$r+SUM(C$($r):J$r)-K$r)<1,""맞음"",""다름"")"
  $ws.Range("A$($r):L$r").Font.Bold = $true; $ws.Range("A$($r):L$r").Interior.Color = 0xD9EFE2
  $ws.Range("B$($c1):K$r").NumberFormat = '#,##0;-#,##0;'; $ws.Range("A$($c1):A$r").WrapText = $true; $ws.Range("L$($c1):L$r").HorizontalAlignment = -4108; Box ($c1 - 1) $r 12
  $ws.Range("A$($c1):L$r").VerticalAlignment = -4108

  # 5. 말 풀이
  $r += 2; Sec $r '5. 말 풀이'
  $words = @(
    @('이월', "물건은 나갔는데 계산서를 다음 달에 끊는 것. 영업 자료 K열 '12월 이월'"),
    @('반품', '고객이 돌려보낸 물건. 영업 자료에 마이너스로 적음. MES에는 없음'),
    @('단가 소급', '단가가 바뀌어 이미 판 물건의 차액만 나중에 청구(또는 돌려줌)'),
    @('불량대체', '불량 난 물건을 새 물건으로 바꿔 보내는 것 — 무상이라 금액 0원이어야 함'),
    @('교체품 (Replacement)', '신코에 바꿔 보낸 물건. MES 금액 0원'),
    @('출고Lot · NO', "MES에서 그 출고를 찾는 번호. '1대1 전체' 시트에 줄마다 있음")
  )
  $w1 = $r + 1
  foreach ($w in $words) { $r++; W $r 1 $w[0]; W $r 2 $w[1]; MG $r 2 12 | Out-Null; $ws.Cells.Item($r, 1).Font.Bold = $true }
  Box $w1 $r 12

  $ws.Activate(); $xl.ActiveWindow.DisplayGridlines = $false; $xl.ActiveWindow.Zoom = 90
  $ws.PageSetup.Orientation = 2; $ws.PageSetup.Zoom = $false; $ws.PageSetup.FitToPagesWide = 1; $ws.PageSetup.FitToPagesTall = $false
  $wb.SaveAs($Out, 51); $wb.Close($false)
  "저장: $Out"
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }

# 점검용 csv (scratchpad)
$res | % { [pscustomobject]@{ 거래처 = $_.Cust; 결과 = $_.Kind; 단계 = $_.Lvl; MES = (($_.Ms | % { "$($_.Row)행 $(DT $_.D) $($_.Pn) [$($_.Nm)] $($_.Q)x$($_.U)=$($_.A)" }) -join ' ; '); 영업 = (($_.Ds | % { "$($_.R)행 $(DT $_.D) $($_.Pn) [$($_.Nm)] $($_.Q)x$($_.U)=$($_.A) [$($_.Cat)]" }) -join ' ; '); 설명 = $_.Why } } | Export-Csv -LiteralPath (Join-Path (Split-Path $PSCommandPath) '1대1_점검.csv') -NoTypeInformation -Encoding UTF8
