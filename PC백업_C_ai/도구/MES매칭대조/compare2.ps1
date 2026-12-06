param([string]$Out = '')
# 그쪽 '국내·해외영업 MES매칭 통합(2026-01~10).xlsx' ↔ 내 1~10월 결과(ekfmsrj.html) 다시 대조 (2026-12-07)
#   거래처×월: 내 금액 = 해외매출(제품+기타매출) + 국내매출(제품매출+기타매출+장부 맞추기용) ↔ 그쪽 합계·계정별원장
#   해외 인보이스: 번호·금액·달로 짝을 찾아 번호 표기만 다른 줄(AL1 ↔ AL01, 코마츠 연도 등)은 '번호 표기만 다름'으로 따로 셈
#   그쪽 시트는 먼저 extract_tsv.ps1로 s1~s5.tsv를 꺼내 둠 ($W)
$ErrorActionPreference = 'Stop'
$W = 'C:\Users\user\AppData\Local\Temp\claude\d3df15a30ffc05d5\ac480345-177e-4ecb-8db7-e819891326b4\scratchpad\mesmatch'
$ROOT = 'C:\ai\국내 해외 노빅스개발'
. "$PSScriptRoot\common.ps1"
foreach ($k in @{ 'ATLASKOREA(국·해외)' = '아트라스콥코'; 'ATLASKOREA' = '아트라스콥코'; '아트라스콥코코리아' = '아트라스콥코'; '신우텍' = '신우텍'; '알멕' = '알멕'; 'LS엠트론' = 'LS엠트론' }.GetEnumerator()) { $ALIAS[$k.Key] = $k.Value }
function Key2([string]$nm) { $n0 = ($nm -replace '\(장부\s*맞추기용\)', '' -replace '\(합쳐 비교\)', ''); if ($n0 -match '^일별마감:') { $n0 = $n0 -replace '^일별마감:', '' }; Key $n0 }
function Txt([string]$s) { ([System.Net.WebUtility]::HtmlDecode(($s -replace '<[^>]+>', ' ')) -replace '\s+', ' ').Trim() }
function Get-Sec([string]$t, [string]$id) { [regex]::Match($t, '<section class="sheet" id="' + $id + '"[\s\S]*?</section>').Value }
function Read-Table([string]$sec) {
  $heads = @([regex]::Matches([regex]::Match($sec, '<thead>[\s\S]*?</thead>').Value, '<th[^>]*>([\s\S]*?)</th>') | ForEach-Object { Txt $_.Groups[1].Value })
  $body = [regex]::Match($sec, '<tbody>([\s\S]*?)</tbody>').Groups[1].Value; $rows = New-Object Collections.ArrayList
  foreach ($tr in [regex]::Matches($body, '<tr([^>]*)>([\s\S]*?)</tr>')) {
    if ($tr.Groups[2].Value -match 'colspan') { continue }
    $cells = @([regex]::Matches($tr.Groups[2].Value, '<td([^>]*)>([\s\S]*?)</td>') | ForEach-Object { Txt $_.Groups[2].Value })
    if (@($cells | Select-Object -First 3 | Where-Object { $_ -in '합계', '소계', 'TOTAL' }).Count) { continue }
    [void]$rows.Add($cells)
  }
  [pscustomobject]@{ Heads = $heads; Rows = $rows }
}
function Col($heads, [string]$like) { for ($i = 0; $i -lt $heads.Count; $i++) { if ($heads[$i] -like $like) { return $i } }; return -1 }
function C($r, [int]$i) { if ($i -ge 0 -and $i -lt $r.Count) { $r[$i] } else { '' } }
function IK([string]$s) { ($s -replace '\s|\(.*?\)', '').ToUpper() }
function CK([string]$s) { ((IK $s) -replace '(?<=-[A-Z]+)0+(?=\d)', '') }   # AL01 → AL1 (번호 앞 0 빼기)

# ── 내 것 (달별 결과 페이지)
$mine = New-Object Collections.ArrayList; $myInv = New-Object Collections.ArrayList
foreach ($dir in Get-ChildItem $ROOT -Directory | Where-Object Name -match '^2026(0[1-9]|10)$' | Sort-Object Name) {
  $m = [int]$dir.Name.Substring(4, 2); $t = [IO.File]::ReadAllText((Join-Path $dir.FullName 'ekfmsrj.html'), [Text.Encoding]::UTF8)
  $s = Read-Table (Get-Sec $t 's-sum'); $h = $s.Heads
  $iC = Col $h '고객사'; $iK = Col $h '원화금액(회계)*'; $iInv = Col $h '인보이스 번호'; $iKd = Col $h '매출 종류'; $iDp = Col $h '담당 부서'
  foreach ($r in $s.Rows) {
    $a = N (C $r $iK); $kd = C $r $iKd; $etc = $kd -match '^기타매출'
    [void]$mine.Add([pscustomobject]@{ M = $m; Src = '해외매출'; Cust = (C $r $iC); K = (Key2 (C $r $iC)); Prod = $(if ($etc) { [decimal]0 } else { $a }); Etc = $(if ($etc) { $a } else { [decimal]0 }); Book = [decimal]0 })
    [void]$myInv.Add([pscustomobject]@{ M = $m; Inv = (C $r $iInv); Ik = (IK (C $r $iInv)); Ck = (CK (C $r $iInv)); Cust = (C $r $iC); K = (Key2 (C $r $iC)); A = $a; Kind = $kd; Dept = (C $r $iDp); Used = $false })
  }
  $d = Read-Table (Get-Sec $t 's-dom'); $h = $d.Heads
  $iC = Col $h '고객사'; $iS = Col $h '*월 매출(일별마감)*'; $iP = Col $h '제품매출*'; $iE = Col $h '기타매출 (*'; if ($iE -lt 0) { $iE = Col $h '기타매출' }; $iB = Col $h '장부 맞추기용*'
  foreach ($r in $d.Rows) {
    $sale = C $r $iS; $e = N (C $r $iE); $b = N (C $r $iB); $p = N (C $r $iP)
    if ($sale -ne '') { $tot = N $sale; $etcA = $e; $prodA = $tot - $e } else { $prodA = [decimal]0; $etcA = $e }
    [void]$mine.Add([pscustomobject]@{ M = $m; Src = '국내매출'; Cust = (C $r $iC); K = (Key2 (C $r $iC)); Prod = $prodA; Etc = $etcA; Book = $b })
  }
}
"내 것: 거래처 줄 $($mine.Count), 해외 인보이스 $($myInv.Count)"

# ── 그쪽 거래처×월
$their = @{}; $dept = @{}
foreach ($line in (Get-Content (Join-Path $W 's1.tsv') -Encoding UTF8 | Select-Object -Skip 5)) {
  $c = $line -split "`t"; if ($c[0] -notin '국내영업', '해외영업' -or $c[1] -like '*소계' -or -not $c[1]) { continue }
  $k = Key $c[1]; $dept[$k] = $c[0]
  for ($m = 1; $m -le 10; $m++) { $b = 2 + ($m - 1) * 5; $their["$k|$m"] = [pscustomobject]@{ Prod = (N $c[$b]); Etc = (N $c[$b + 1]); Tot = (N $c[$b + 2]); Led = (N $c[$b + 3]) } }
}
$agg = @{}; $nm = @{}
foreach ($x in $mine) { $id = "$($x.K)|$($x.M)"; if (-not $agg.ContainsKey($id)) { $agg[$id] = [pscustomobject]@{ Prod = [decimal]0; Etc = [decimal]0; Book = [decimal]0; Src = '' } }
  $agg[$id].Prod += $x.Prod; $agg[$id].Etc += $x.Etc; $agg[$id].Book += $x.Book; if ($agg[$id].Src -notmatch $x.Src) { $agg[$id].Src = (@($agg[$id].Src, $x.Src) | ? { $_ }) -join '+' }
  if (-not $nm.ContainsKey($x.K)) { $nm[$x.K] = New-Object Collections.Generic.HashSet[string] }; [void]$nm[$x.K].Add($x.Cust) }
$keys = @(@($their.Keys) + @($agg.Keys) | ForEach-Object { ($_ -split '\|')[0] } | Select-Object -Unique)
$rowsC = foreach ($k in $keys) { for ($m = 1; $m -le 10; $m++) {
  $t = $their["$k|$m"]; $a = $agg["$k|$m"]
  $led = if ($t) { $t.Led } else { [decimal]0 }; $tt = if ($t) { $t.Tot } else { [decimal]0 }
  $myT = if ($a) { $a.Prod + $a.Etc + $a.Book } else { [decimal]0 }
  if ($led -eq 0 -and $tt -eq 0 -and $myT -eq 0) { continue }
  [pscustomobject][ordered]@{ 부서 = $(if ($dept.ContainsKey($k)) { $dept[$k] } else { '(그쪽에 없음)' }); 거래처 = $k; 월 = $m; '내 이름' = $(if ($nm.ContainsKey($k)) { ($nm[$k] -join ', ') } else { '' }); '내 표' = $(if ($a) { $a.Src } else { '' })
    '그쪽 제품매출' = $(if ($t) { $t.Prod } else { [decimal]0 }); '그쪽 기타매출' = $(if ($t) { $t.Etc } else { [decimal]0 }); '그쪽 합계' = $tt; '계정별원장' = $led
    '내 제품매출' = $(if ($a) { $a.Prod } else { [decimal]0 }); '내 기타매출' = $(if ($a) { $a.Etc } else { [decimal]0 }); '내 장부 맞추기용' = $(if ($a) { $a.Book } else { [decimal]0 }); '내 합계' = $myT
    '차이(내-원장)' = $myT - $led; '차이(내-그쪽 합계)' = $myT - $tt; '제품 차이(내-그쪽)' = $(if ($a) { $a.Prod } else { [decimal]0 }) - $(if ($t) { $t.Prod } else { [decimal]0 }) }
} }
$rowsC = @($rowsC | Sort-Object 부서, 거래처, 월)
$rowsC | Export-Csv (Join-Path $W 'cmp2.csv') -NoTypeInformation -Encoding UTF8
$same = @($rowsC | Where-Object { [math]::Abs($_.'차이(내-원장)') -le 10 }).Count
"거래처×월: $($rowsC.Count)칸 중 장부와 같음(±10원) $same 칸"
'월별 (장부 / 그쪽 합계 / 내 합계 / 내-장부)'
for ($m = 1; $m -le 10; $m++) { $g = @($rowsC | Where-Object 월 -eq $m); '{0,2}월 {1,16:N0} {2,16:N0} {3,16:N0} {4,14:N0}' -f $m, ($g | Measure-Object 계정별원장 -Sum).Sum, ($g | Measure-Object '그쪽 합계' -Sum).Sum, ($g | Measure-Object '내 합계' -Sum).Sum, ($g | Measure-Object '차이(내-원장)' -Sum).Sum }

# ── 해외 인보이스 (그쪽: MES 매칭(통합) 제품매출·기타항목 + 대상외, 원장 반영 O)
$L4 = Get-Content (Join-Path $W 's4.tsv') -Encoding UTF8; $h4 = $L4[3] -split "`t"; $i4 = @{}; for ($i = 0; $i -lt $h4.Count; $i++) { if (-not $i4.ContainsKey($h4[$i])) { $i4[$h4[$i]] = $i } }
$L5 = Get-Content (Join-Path $W 's5.tsv') -Encoding UTF8; $h5 = $L5[3] -split "`t"; $i5 = @{}; for ($i = 0; $i -lt $h5.Count; $i++) { if (-not $i5.ContainsKey($h5[$i])) { $i5[$h5[$i]] = $i } }
$thInv = @{}
foreach ($line in $L4 | Select-Object -Skip 4) { $c = $line -split "`t"; if ($c[$i4['부서']] -ne '해외영업' -or $c[$i4['원장 반영']] -ne 'O') { continue }
  $iv = $c[$i4['인보이스']]; if (-not $iv) { continue }; $mm = "$($c[$i4['매출월']])"; $id = "$(IK $iv)|$mm"
  if (-not $thInv.ContainsKey($id)) { $thInv[$id] = [pscustomobject]@{ Inv = $iv; Ik = (IK $iv); Ck = (CK $iv); M = $mm; Cust = $c[$i4['거래처']]; A = [decimal]0; Rows = 0; Src = 'MES 매칭' } }
  $thInv[$id].A += N $c[$i4['원화 계']]; $thInv[$id].Rows++ }
foreach ($line in $L5 | Select-Object -Skip 4) { $c = $line -split "`t"; if ($c[$i5['부서']] -ne '해외영업' -or $c[$i5['원장 반영']] -notlike 'O*') { continue }
  $iv = $c[$i5['인보이스']]; if (-not $iv) { continue }; $mm = "$($c[$i5['매출월']])"; $id = "$(IK $iv)|$mm"
  if (-not $thInv.ContainsKey($id)) { $thInv[$id] = [pscustomobject]@{ Inv = $iv; Ik = (IK $iv); Ck = (CK $iv); M = $mm; Cust = $c[$i5['거래처']]; A = [decimal]0; Rows = 0; Src = '대상외' } } elseif ($thInv[$id].Src -notmatch '대상외') { $thInv[$id].Src += '+대상외' }
  $thInv[$id].A += N $c[$i5['원화']]; $thInv[$id].Rows++ }
# 내 해외 인보이스를 번호·달로 묶음 (같은 번호가 한 달에 여러 줄이면 합침)
$myI = @{}; foreach ($x in $myInv) { if (-not $x.Ik) { continue }; $id = "$($x.Ik)|$($x.M)"; if (-not $myI.ContainsKey($id)) { $myI[$id] = [pscustomobject]@{ Inv = $x.Inv; Ik = $x.Ik; Ck = $x.Ck; M = "$($x.M)"; Cust = $x.Cust; A = [decimal]0; Kind = $x.Kind; Used = $false } }; $myI[$id].A += $x.A }
$rowsI = New-Object Collections.ArrayList
function AddI($st, $t, $my, $why) { [void]$rowsI.Add([pscustomobject][ordered]@{ 판단 = $st; '그쪽 번호' = $(if ($t) { $t.Inv } else { '' }); '내 번호(회계)' = $(if ($my) { $my.Inv } else { '' }); 거래처 = $(if ($t) { $t.Cust } else { $my.Cust })
  '그쪽 매출월' = $(if ($t) { $t.M } else { '' }); '내 매출월' = $(if ($my) { $my.M } else { '' }); '그쪽 원화' = $(if ($t) { $t.A } else { $null }); '내 원화(회계)' = $(if ($my) { $my.A } else { $null })
  '차이(내-그쪽)' = $(if ($t -and $my) { $my.A - $t.A } elseif ($my) { $my.A } else { - $t.A }); '내 매출 종류' = $(if ($my) { $my.Kind } else { '' }); 이유 = $why }) }
$tList = @($thInv.Values | Where-Object { $_.M -ne '이월' } | Sort-Object M, Ik)
# 1) 번호·달 같음
foreach ($t in $tList) { $my = $myI["$($t.Ik)|$($t.M)"]; if ($my -and -not $my.Used) { $my.Used = $true; $t | Add-Member NoteProperty Done $true -Force
  if ([math]::Abs($my.A - $t.A) -le 10) { AddI '같음' $t $my '' } else { AddI '금액 다름' $t $my '' } } }
# 2) 번호 표기만 다름: 앞 0 빼면 같고(AL1 = AL01) 달·금액 같음 / 코마츠 연도(DSM25 ↔ DSM26) / 같은 달·같은 거래처·같은 금액인데 번호만 다름
foreach ($t in @($tList | Where-Object { -not $_.Done })) {
  $cand = @($myI.Values | Where-Object { -not $_.Used -and $_.M -eq $t.M -and [math]::Abs($_.A - $t.A) -le 10 })
  $hit = @($cand | Where-Object { $_.Ck -eq $t.Ck })
  $why = 'AL1 ↔ AL01처럼 번호 앞 0만 다름'
  if (-not $hit.Count) { $hit = @($cand | Where-Object { ($_.Ck -replace '^DSM\d\d', '') -eq ($t.Ck -replace '^DSM\d\d', '') }); $why = '번호의 연도(DSM25 ↔ DSM26)만 다름' }
  if (-not $hit.Count) { $hit = @($cand | Where-Object { (Key2 $_.Cust) -eq (Key2 $t.Cust) }); $why = '같은 달 · 같은 거래처 · 같은 금액인데 번호가 다름' }
  if ($hit.Count -ge 1) { $my = $hit[0]; $my.Used = $true; $t | Add-Member NoteProperty Done $true -Force; AddI '번호 표기만 다름' $t $my $why }
}
# 3) 번호 같고 달만 다름
foreach ($t in @($tList | Where-Object { -not $_.Done })) {
  $hit = @($myI.Values | Where-Object { -not $_.Used -and ($_.Ck -eq $t.Ck) })
  if ($hit.Count -ge 1) { $my = $hit[0]; $my.Used = $true; $t | Add-Member NoteProperty Done $true -Force; AddI $(if ([math]::Abs($my.A - $t.A) -le 10) { '달만 다름' } else { '달·금액 다름' }) $t $my '' }
}
foreach ($t in @($tList | Where-Object { -not $_.Done })) { AddI '그쪽에만' $t $null '' }
foreach ($my in @($myI.Values | Where-Object { -not $_.Used } | Sort-Object M, Ik)) { AddI '내 쪽에만' $null $my '' }
$rowsI | Export-Csv (Join-Path $W 'inv2.csv') -NoTypeInformation -Encoding UTF8
'해외 인보이스 판단별: ' + ((@($rowsI | Group-Object 판단 | Sort-Object Count -Descending | ForEach-Object { "$($_.Name) $($_.Count)" })) -join ' · ')
# 그쪽 파일 안에서 같은 번호가 두 번(같은 달 다른 줄 묶음 말고, 대상외 + MES 매칭 둘 다 등)
$dupT = @($thInv.Values | Where-Object { $_.Src -match '\+' }); if ($dupT.Count) { "그쪽에서 MES 매칭과 대상외 둘 다 있는 번호: " + ((@($dupT | ForEach-Object { "$($_.Inv)($($_.M)월)" })) -join ', ') }
