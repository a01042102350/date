# 회계 1~10월 줄을 내 규칙으로 제품/기타(종류) 구분 → 그쪽 파일 분류(s4 매출구분·s5 분류)와 비교 (읽기만)
$ErrorActionPreference = 'Stop'
$WD = 'C:\Users\user\AppData\Local\Temp\claude\d3df15a30ffc05d5\ac480345-177e-4ecb-8db7-e819891326b4\scratchpad\mesmatch'
function Nm($v) { $s = "$v" -replace '[^\d\.-]', ''; if ($s -match '^-?\d+(\.\d+)?$') { [double]$s } else { 0 } }
function Base([string]$x) { (($x -replace '\s*\(.*$', '') -replace '\s', '').ToUpper() }
# 그쪽: s4 (MES 매칭) + s5 (대상외) → (월|기본번호) 목록
$their = @{}
function AddT($k, $cls, $amt, $src) { if (-not $their.ContainsKey($k)) { $their[$k] = New-Object Collections.ArrayList }; [void]$their[$k].Add([pscustomobject]@{ Cls = $cls; Amt = $amt; Src = $src }) }
$L = Get-Content (Join-Path $WD 's4.tsv') -Encoding UTF8; $h = $L[3] -split "`t"; $ix = @{}; for ($i = 0; $i -lt $h.Count; $i++) { if (-not $ix.ContainsKey($h[$i])) { $ix[$h[$i]] = $i } }
$g4 = @{}
foreach ($line in $L | Select-Object -Skip 4) { $c = $line -split "`t"; if ($c.Count -lt 10) { continue }; $m = 0; $inv = Base $c[$ix['인보이스']]; if (-not $inv) { continue }
  $k = "$m|$inv|$($c[$ix['매출구분']])"; if (-not $g4[$k]) { $g4[$k] = 0.0 }; $g4[$k] += (Nm $c[$ix['원화 계']]) }
foreach ($k in $g4.Keys) { $p = $k -split '\|'; AddT "$($p[0])|$($p[1])" $p[2] $g4[$k] 'MES매칭' }
$L = Get-Content (Join-Path $WD 's5.tsv') -Encoding UTF8; $h = $L[3] -split "`t"; $ix = @{}; for ($i = 0; $i -lt $h.Count; $i++) { if (-not $ix.ContainsKey($h[$i])) { $ix[$h[$i]] = $i } }
foreach ($line in $L | Select-Object -Skip 4) { $c = $line -split "`t"; if ($c.Count -lt 10) { continue }; $m = 0; $inv = Base $c[$ix['인보이스']]; if (-not $inv) { continue }
  AddT "$m|$inv" $c[$ix['분류']] (Nm $c[$ix['원화']]) '대상외' }

# 내 규칙
function MyClass($r) {
  $inv = "$($r.인보이스)".ToUpper(); $mj = "$($r.면장)"; $hasMj = ($mj -replace '-X$', 'X') -match '^\d{5}-\d{2}-\d{5,6}X$'; $beige = $r.색 -eq 'F3EEDA'; $gray = $r.색 -match '^(BFBFBF|D9D9D9|A6A6A6|C0C0C0|808080)$'
  if ($inv -match 'SMPL|SAMPLE|샘플|PPAP|개발') { return 'PPAP·샘플·개발품' }
  if ($inv -match '관세' -or $mj -match '관세') { return '관세' }
  if ($inv -match '선급|\bABS\b|\bCCS\b' -or $mj -match '선급') { return '선급검사비' }
  if ($inv -match 'TOOL|툴링|금형|목형|패턴|PATTERN|중자' -or $mj -match 'TOOL|툴링|금형|목형|패턴|중자' -or $inv -match '-SK\d+-\d+$') { return '금형·목형·툴링·패턴' }
  if ($inv -match '-AT\d' -or $mj -match '전자세금계산서') { return '아트라스(국내)' }
  if ($gray) { return '제품' }
  if ($inv -match '\d(T|TA)$') { if (-not $hasMj) { return '금형·목형·툴링·패턴' } elseif ($beige) { return 'PPAP·샘플·개발품' } }
  if ($beige) { return '기타(종류 확인)' }
  if ($hasMj) { return '제품' }
  return '기타(종류 확인)'
}
$a = @(Import-Csv (Join-Path $WD 'acct_rows.csv') -Encoding UTF8 | Where-Object { $_.인보이스 -match '^(DSM|\d{4}P|DS\d)' -and [double]$_.원화 -ne 0 })
$res = foreach ($r in $a) { $mc = MyClass $r; $k = "0|$(Base $r.인보이스)"; $t = $their[$k]
  $tc = if (-not $t) { '(그쪽에 없음)' } else {
    $hit = @($t | Where-Object { [math]::Abs($_.Amt - [double]$r.원화) -lt 2 }); if ($hit.Count) { $hit[0].Cls } elseif ($mc -eq '제품' -and @($t | Where-Object { $_.Cls -match '제품매출' }).Count) { '제품매출' } else { (@($t | ForEach-Object Cls | Select-Object -Unique) -join '+') } }
  $tn = switch -regex ($tc) { '^제품매출$|^불량대체-청구$' { '제품' } '관세' { '관세' } '금형' { '금형·목형·툴링·패턴' } 'PPAP|샘플' { 'PPAP·샘플·개발품' } '선급' { '선급검사비' } default { $tc } }
  [pscustomobject]@{ 월 = [int]$r.월; 거래처 = ($r.거래처 -replace '\s+', ' '); 인보이스 = $r.인보이스; 면장 = $r.면장; 원화 = [double]$r.원화; 내규칙 = $mc; 그쪽 = $tn; 같음 = ($mc -eq $tn) } }
$res | Export-Csv (Join-Path $WD 'classify.csv') -NoTypeInformation -Encoding UTF8
"회계 줄 $(@($res).Count) (금액 있는 것)"
'--- 내 규칙 → 그쪽 분류 (줄, 원화)'
$res | Group-Object 내규칙, 그쪽 | Sort-Object { $_.Group[0].내규칙 }, { -$_.Count } | ForEach-Object { '{0,-46} {1,4}줄 {2,16:N0}' -f ($_.Name -replace ', ', ' → '), $_.Count, ($_.Group | Measure-Object 원화 -Sum).Sum }
