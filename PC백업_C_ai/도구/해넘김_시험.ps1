# 해 넘김 시험 (2026-12-24): 월마감_준비·월마감_반영의 MonthShift·YearFor와 고친 줄을 떼어 돌림 — 도구·자료는 건드리지 않음
#   실행: powershell -NoProfile -File C:\ai\도구\해넘김_시험.ps1   → '결과: 맞음 32 · 틀림 0'이면 정상
# 해 넘김 고친 곳 시험 (도구는 실행하지 않고, 고친 함수·줄만 떼어 돌림)
$ErrorActionPreference = 'Stop'
$F = [ordered]@{ '준비' = 'C:\ai\도구\월마감_준비.ps1'; '반영' = 'C:\ai\도구\월마감_반영.ps1' }
$ok = 0; $bad = 0
function Check($name, $got, $want) { if ("$got" -eq "$want") { $script:ok++ } else { $script:bad++; "  ✗ $name → $got (바라는 값 $want)" } }
$asts = @{}
foreach ($k in $F.Keys) {
  $tok = $null; $err = $null
  $asts[$k] = [Management.Automation.Language.Parser]::ParseFile($F[$k], [ref]$tok, [ref]$err)
  $b = [IO.File]::ReadAllBytes($F[$k])[0..2]
  "{0}: 문법 오류 {1}개, 앞 3바이트 {2}" -f $k, $err.Count, (($b | % { '{0:X2}' -f $_ }) -join ' ')
}
# 두 도구의 MonthShift·YearFor가 글자까지 같은지
$fn = @{}
foreach ($k in $F.Keys) { foreach ($fd in $asts[$k].FindAll({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -in 'MonthShift', 'YearFor', 'ToOA' }, $true)) { $fn["$k|$($fd.Name)"] = $fd.Extent.Text } }
Check '두 도구 MonthShift 같음' ($fn['준비|MonthShift'] -eq $fn['반영|MonthShift']) 'True'
Check '두 도구 YearFor 같음' ($fn['준비|YearFor'] -eq $fn['반영|YearFor']) 'True'
. ([scriptblock]::Create($fn['준비|MonthShift'] + "`n" + $fn['준비|YearFor'] + "`n" + $fn['준비|ToOA']))

"== 1) 인보이스 앞 'NN-' 달: 예전 규칙과 다른 칸 (마감 달 × 앞 번호)"
$diff = @()
foreach ($base in 1..12) { foreach ($m in 1..12) {
  $old = if ($m -gt $base) { 1 } elseif ($m -lt $base) { -1 } else { 0 }
  $s = MonthShift $m (202600 + $base); $new = [math]::Sign($s)
  if ($old -ne $new) { $diff += "마감 $($base)월·'$($m)-' : 예전 $(@{1='다음 달';-1='지난달';0='이번 달'}[$old]) → 지금 $(@{1='다음 달';-1='지난달';0='이번 달'}[$new])" }
} }
$diff | % { "  $_" }
Check '바뀐 칸 수' $diff.Count 6
Check '12월 마감 1-' (MonthShift 1 202612) 1
Check '12월 마감 2-' (MonthShift 2 202612) 2
Check '12월 마감 12-' (MonthShift 12 202612) 0
Check '12월 마감 11-' (MonthShift 11 202612) -1
Check '1월 마감 12-' (MonthShift 12 202701) -1
Check '1월 마감 2-' (MonthShift 2 202701) 1
Check '10월 마감 11-' (MonthShift 11 202610) 1
Check '10월 마감 9-' (MonthShift 9 202610) -1

"== 2) 해 없는 글자 날짜"
Check 'YearFor 1월 @12월 마감' (YearFor 1 202612) 2027
Check 'YearFor 12월 @12월 마감' (YearFor 12 202612) 2026
Check 'YearFor 12월 @1월 마감' (YearFor 12 202701) 2026
Check 'YearFor 4월 @1월 마감(1월라인 04월 14일)' (YearFor 4 202601) 2026
$YM = 202612
function D($oa) { if ($oa) { [DateTime]::FromOADate($oa).ToString('yyyy-MM-dd') } else { '(없음)' } }
Check "ToOA '1/5' @202612" (D (ToOA '1/5')) '2027-01-05'
Check "ToOA '12/28' @202612" (D (ToOA '12/28')) '2026-12-28'
Check "ToOA '01월 05일' @202612" (D (ToOA '01월 05일')) '2027-01-05'
Check "ToOA '2026-12-28' @202612" (D (ToOA '2026-12-28')) '2026-12-28'
Check "ToOA 숫자 @202612" (D (ToOA ([double]46387.4))) '2026-12-31'
$YM = 202701
Check "ToOA '12/28' @202701" (D (ToOA '12/28')) '2026-12-28'
Check "ToOA '1/5' @202701" (D (ToOA '1/5')) '2027-01-05'
$YM = 202604
Check "ToOA '04월 07일' @202604 (예전과 같음)" (D (ToOA '04월 07일')) '2026-04-07'

"== 3) 반영 도구 안의 고친 줄 그대로 돌리기"
# Read-SkJs 안 '$bl = if (...)' 줄
$blAst = $asts['반영'].FindAll({ param($a) $a -is [Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq '$bl' }, $true) | Select-Object -First 1
. ([scriptblock]::Create($fn['반영|MonthShift'] + "`n" + $fn['반영|YearFor']))
foreach ($c in @(@(202612, '1/5', '2027-01-05'), @(202612, '12/28', '2026-12-28'), @(202701, '12/28', '2026-12-28'), @(202611, '11/3', '2026-11-03'), @(202612, ([double]46380), '2026-12-24'))) {
  $ym = $c[0]; $blv = $c[1]; $bl = $null
  Invoke-Expression $blAst.Extent.Text
  Check "매출내역서 BL '$($c[1])' @$($c[0])" $(if ($bl) { $bl.ToString('yyyy-MM-dd') } else { '(없음)' }) $c[2]
}
# 라인 파일 BL '01월 05일' 줄
$line157 = @([IO.File]::ReadAllLines($F['반영']) | ? { $_ -match "4월라인 SAM, 2026-11-25\), 해 = 마감 달에 가까운 해" })[0]
function Num($x) { $d = 0.0; if ([double]::TryParse("$x", [ref]$d)) { $d } else { $null } }
foreach ($c in @(@(202612, '01월 05일', '2027-01-05'), @(202612, '12월 28일', '2026-12-28'), @(202604, '04월 07일', '2026-04-07'), @(202701, '12월 30일', '2026-12-30'))) {
  $YM = $c[0]; $yy = [int][math]::Floor($YM / 100); $v = New-Object 'object[,]' 2, 2; $v[1, 1] = $c[1]; $i = 1; $blC = 1; $bl0 = $null
  Invoke-Expression $line157.Trim()
  Check "라인 BL '$($c[1])' @$($c[0])" (D $bl0) $c[2]
}
"== 결과: 맞음 $ok · 틀림 $bad"
