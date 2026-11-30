# 예전 MES ↔ 새 MES 줄 단위 비교 (mes_old.csv 1~8·10월 원본, 9월은 mes_my.csv / mes_new.csv)
$ErrorActionPreference = 'Stop'
$W = 'C:\Users\user\AppData\Local\Temp\claude\d3df15a30ffc05d5\ac480345-177e-4ecb-8db7-e819891326b4\scratchpad\mesmatch'
function Nm($v) { $s = "$v" -replace '[,\s]', ''; if ($s -match '^-?\d+(\.\d+)?$') { [double]$s } else { 0 } }
function Row($r, $src) { [pscustomobject]@{ 원 = $src; 출고일 = "$($r.출고일)"; 구분 = "$($r.구분)"; 고객사 = "$($r.고객사)"; 품번 = "$($r.품번)"; 품명 = "$($r.품명)"; 수량 = (Nm $r.출고수량); 주조비 = (Nm $r.주조비); 가공비 = (Nm $r.가공비); 금액 = (Nm $r.금액); Lot = ("$($r.출고Lot)" -replace "^['`"‘’]+", '').Trim(); 메모 = "$($r.메모)".Trim(); 라인 = "$($r.라인구분)"; 가공 = "$($r.가공구분)"; 담당 = "$($r.담당자)" } }
$old = @(Import-Csv (Join-Path $W 'mes_old.csv') -Encoding UTF8 | ForEach-Object { Row $_ '예전' })
$old += @(Import-Csv (Join-Path $W 'mes_my.csv') -Encoding UTF8 | Where-Object { $_.월 -eq '9' -and $_.출고일 -like '2026-09*' } | ForEach-Object { Row ([pscustomobject]@{ 출고일 = $_.출고일; 구분 = $_.구분; 고객사 = $_.고객사; 품번 = $_.품번; 출고수량 = $_.수량; 금액 = $_.금액; 출고Lot = $_.Lot; 메모 = $_.메모 }) '예전9' })
$new = @(Import-Csv (Join-Path $W 'mes_new.csv') -Encoding UTF8 | ForEach-Object { Row $_ '새' })
function KF($r) { "$($r.출고일)|$($r.고객사)|$($r.품번)|$($r.수량)|$($r.금액)|$($r.Lot)|$($r.메모)" }
function K9($r) { "$($r.출고일)|$($r.고객사)|$($r.품번)|$($r.수량)|$($r.금액)|$($r.Lot)" }   # 9월 예전은 주조/가공 없음
function KP($r) { "$($r.출고일)|$($r.고객사)|$($r.품번)|$($r.수량)" }

'=== 달별 첫·끝 출고일 (예전 / 새)'
foreach ($m in 1..11) { $p = '2026-{0:D2}' -f $m; $a = @($old | Where-Object { $_.출고일 -like "$p*" } | ForEach-Object 출고일 | Sort-Object); $b = @($new | Where-Object { $_.출고일 -like "$p*" } | ForEach-Object 출고일 | Sort-Object)
  '{0,2}월  예전 {1} ~ {2} | 새 {3} ~ {4}' -f $m, $(if ($a) { $a[0] } else { '-' }), $(if ($a) { $a[-1] } else { '-' }), $b[0], $b[-1] }

$res = New-Object Collections.ArrayList
'=== 달별 예전 / 새'
foreach ($m in 1..10) { $p = '2026-{0:D2}' -f $m
  $a = @($old | Where-Object { $_.출고일 -like "$p*" }); $b = @($new | Where-Object { $_.출고일 -like "$p*" })
  $kf = if ($m -eq 9) { ${function:K9} } else { ${function:KF} }
  # 1) 완전히 같은 줄 지우기
  $pool = @{}; foreach ($r in $b) { $k = & $kf $r; if (-not $pool[$k]) { $pool[$k] = New-Object Collections.ArrayList }; [void]$pool[$k].Add($r) }
  $restA = New-Object Collections.ArrayList
  foreach ($r in $a) { $k = & $kf $r; if ($pool[$k] -and $pool[$k].Count) { $pool[$k].RemoveAt(0) } else { [void]$restA.Add($r) } }
  $restB = New-Object Collections.ArrayList; foreach ($v in $pool.Values) { foreach ($r in $v) { [void]$restB.Add($r) } }
  # 2) 날짜·고객사·품번·수량 같은 줄끼리 짝 → 바뀐 칸
  $pb = @{}; foreach ($r in $restB) { $k = KP $r; if (-not $pb[$k]) { $pb[$k] = New-Object Collections.ArrayList }; [void]$pb[$k].Add($r) }
  $nChg = 0; $nDel = 0
  foreach ($r in $restA) { $k = KP $r
    if ($pb[$k] -and $pb[$k].Count) { $n = $pb[$k][0]; $pb[$k].RemoveAt(0); $nChg++
      $d = @(); if ($r.Lot -ne $n.Lot) { $d += "Lot '$($r.Lot)' → '$($n.Lot)'" }; if ($r.금액 -ne $n.금액) { $d += ('금액 {0:N0} → {1:N0}' -f $r.금액, $n.금액) }
      if ($m -ne 9) { if ($r.메모 -ne $n.메모) { $d += "메모 '$($r.메모)' → '$($n.메모)'" } }
      [void]$res.Add([pscustomobject]@{ 월 = $m; 종류 = '바뀜'; 출고일 = $r.출고일; 고객사 = $r.고객사; 품번 = $r.품번; 수량 = $r.수량; 금액 = $n.금액; Lot = $n.Lot; 내용 = ($d -join ' / ') }) }
    else { $nDel++; [void]$res.Add([pscustomobject]@{ 월 = $m; 종류 = '없어짐'; 출고일 = $r.출고일; 고객사 = $r.고객사; 품번 = $r.품번; 수량 = $r.수량; 금액 = $r.금액; Lot = $r.Lot; 내용 = "메모 '$($r.메모)'" }) } }
  $nAdd = 0; foreach ($v in $pb.Values) { foreach ($n in $v) { $nAdd++; [void]$res.Add([pscustomobject]@{ 월 = $m; 종류 = '새로 생김'; 출고일 = $n.출고일; 고객사 = $n.고객사; 품번 = $n.품번; 수량 = $n.수량; 금액 = $n.금액; Lot = $n.Lot; 내용 = "메모 '$($n.메모)'" }) } }
  $sa = ($a | Measure-Object 금액 -Sum).Sum; $sb = ($b | Measure-Object 금액 -Sum).Sum
  '{0,2}월  예전 {1,4}줄 {2,15:N0}원 | 새 {3,4}줄 {4,15:N0}원 | 금액차 {5,13:N0} | 같음 {6,4} 바뀜 {7,3} 없어짐 {8,3} 새로 {9,3}' -f $m, $a.Count, $sa, $b.Count, $sb, ($sb - $sa), ($a.Count - $restA.Count), $nChg, $nDel, $nAdd }
$res | Export-Csv (Join-Path $W 'mes_diff.csv') -NoTypeInformation -Encoding UTF8
'=== 바뀐 칸 종류'
$res | Where-Object 종류 -eq '바뀜' | ForEach-Object { (@($_.내용 -split ' / ' | ForEach-Object { ($_ -split ' ')[0] }) | Sort-Object -Unique) -join '+' } | Group-Object | Sort-Object Count -Descending | ForEach-Object { '{0,5}  {1}' -f $_.Count, $_.Name }

'=== 한 파일 안에서 완전히 같은 줄 (새) — 예전에도 같았나'
$gN = $new | Group-Object { "$(KF $_)|$($_.주조비)|$($_.가공비)|$($_.구분)" } | Where-Object Count -gt 1
foreach ($g in $gN) { $r = $g.Group[0]; $p = $r.출고일.Substring(0, 7); $kf = if ($p -eq '2026-09') { ${function:K9} } else { ${function:KF} }
  $oc = @($old | Where-Object { (& $kf $_) -eq (& $kf $r) }).Count
  '  {0} {1} {2} {3}개 {4:N0}원 Lot {5} 메모 {6} → 새 {7}줄 / 예전 {8}줄' -f $r.출고일, $r.고객사, $r.품번, $r.수량, $r.금액, $r.Lot, $r.메모, $g.Count, $oc }
