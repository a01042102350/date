# 새로 받은 MES(전체출고현황 (N).xls, HTML) 읽기 → 파일별 기간·줄수, 파일끼리 겹치는 줄, 예전 MES 원본과 비교 (읽기만)
$ErrorActionPreference = 'Stop'
$W = 'C:\Users\user\AppData\Local\Temp\claude\d3df15a30ffc05d5\ac480345-177e-4ecb-8db7-e819891326b4\scratchpad\mesmatch'
function T([string]$s) { ([Net.WebUtility]::HtmlDecode(($s -replace '<br\s*/?>', ' ' -replace '<[^>]+>', '')) -replace '\s+', ' ').Trim() }
function ReadMes([string]$path, [string]$src) {
  $t = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8)
  $hd = @([regex]::Matches([regex]::Match($t, '<thead>[\s\S]*?</thead>').Value, '<th[^>]*>([\s\S]*?)</th>') | ForEach-Object { T $_.Groups[1].Value })
  $body = [regex]::Match($t, '<tbody>([\s\S]*?)</tbody>').Groups[1].Value
  $out = New-Object Collections.ArrayList
  foreach ($tr in [regex]::Matches($body, '<tr[^>]*>([\s\S]*?)</tr>')) {
    $c = @([regex]::Matches($tr.Groups[1].Value, '<td[^>]*>([\s\S]*?)</td>') | ForEach-Object { T $_.Groups[1].Value })
    if ($c.Count -lt $hd.Count) { continue }
    $o = [ordered]@{ 파일 = $src }; for ($i = 0; $i -lt $hd.Count; $i++) { $o[$hd[$i]] = $c[$i] }
    [void]$out.Add([pscustomobject]$o)
  }
  , $out
}
function K($r) { "$($r.출고일)|$($r.고객사)|$($r.품번)|$($r.출고수량)|$($r.주조비)|$($r.가공비)|$($r.금액)|$($r.출고Lot)|$($r.메모)|$($r.구분)" }

# 1) 새 파일들
$new = New-Object Collections.ArrayList
'=== 새 파일별 기간'
foreach ($f in Get-ChildItem 'C:\ai\국내 해외 노빅스개발\MES_재다운로드' -File -Filter '*.xls' | Sort-Object { [int]([regex]::Match($_.Name, '\((\d+)\)').Groups[1].Value) }) {
  $rs = ReadMes $f.FullName $f.Name
  $ds = @($rs | ForEach-Object { $_.출고일 } | Where-Object { $_ -match '^\d{4}-' } | Sort-Object)
  $byM = $rs | Group-Object { "$($_.출고일)".Substring(0, 7) } | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Count)" }
  '{0,-22} {1,5}줄  {2} ~ {3}   달별: {4}' -f $f.Name, $rs.Count, $ds[0], $ds[-1], ($byM -join ', ')
  foreach ($r in $rs) { [void]$new.Add($r) }
}
"새 MES 모두 $($new.Count)줄"

# 2) 파일끼리 겹침: 같은 줄(키)이 두 파일 이상에 있는지
'=== 파일끼리 겹치는 줄'
$g = $new | Group-Object { K $_ }
$cross = @($g | Where-Object { @($_.Group.파일 | Select-Object -Unique).Count -gt 1 })
"두 파일 이상에 같은 줄: $($cross.Count)묶음"
$cross | Select-Object -First 15 | ForEach-Object { '  ' + $_.Name + '  ← ' + (@($_.Group.파일 | Select-Object -Unique) -join ', ') }
# 같은 날짜가 두 파일에 걸쳐 있는지 (기간 겹침)
$dayFiles = $new | Group-Object 출고일 | Where-Object { @($_.Group.파일 | Select-Object -Unique).Count -gt 1 }
"두 파일에 같이 들어간 출고일: $(@($dayFiles).Count)일  " + ((@($dayFiles) | ForEach-Object { "$($_.Name)(" + (@($_.Group.파일 | Select-Object -Unique | ForEach-Object { [regex]::Match($_, '\((\d+)\)').Groups[1].Value }) -join '·') + ')' }) -join ', ')
# 한 파일 안에서 완전히 같은 줄
$inFile = @($g | Where-Object { $_.Count -gt 1 -and @($_.Group.파일 | Select-Object -Unique).Count -eq 1 })
"한 파일 안에서 완전히 같은 줄: $($inFile.Count)묶음 (줄 $(($inFile | Measure-Object Count -Sum).Sum))"

# 3) 겹침 없앤 새 MES (날짜 기준: 한 날짜는 한 파일에서만)
$dayOwner = @{}; foreach ($d in ($new | Group-Object 출고일)) { $dayOwner[$d.Name] = ($d.Group | Group-Object 파일 | Sort-Object Count -Descending | Select-Object -First 1).Name }
$newU = @($new | Where-Object { $dayOwner[$_.출고일] -eq $_.파일 })
"겹침 뺀 새 MES: $($newU.Count)줄"
$newU | Export-Csv (Join-Path $W 'mes_new.csv') -NoTypeInformation -Encoding UTF8

# 4) 예전 MES 원본(각 달 백업\mesN월_MES원본.xls)
$old = New-Object Collections.ArrayList
foreach ($m in 1..10) { $p = 'C:\ai\국내 해외 노빅스개발\2026{0:D2}\백업\mes{1}월_MES원본.xls' -f $m, $m; if (-not (Test-Path $p)) { "예전 원본 없음: $p"; continue }
  $rs = ReadMes $p ("old$m"); foreach ($r in $rs) { if ("$($r.출고일)" -like ('2026-{0:D2}*' -f $m)) { [void]$old.Add($r) } } }
"예전 MES(1~10월 그 달 출고만) $($old.Count)줄"
$old | Export-Csv (Join-Path $W 'mes_old.csv') -NoTypeInformation -Encoding UTF8
'=== 달별 예전 / 새 (줄, 수량, 금액)'
function S($a, $p) { $a | Measure-Object $p -Sum | ForEach-Object Sum }
foreach ($m in 1..11) { $pfx = '2026-{0:D2}' -f $m
  $a = @($old | Where-Object { $_.출고일 -like "$pfx*" }); $b = @($newU | Where-Object { $_.출고일 -like "$pfx*" })
  $qa = ($a | ForEach-Object { [double]("$($_.출고수량)" -replace ',', '') } | Measure-Object -Sum).Sum; $qb = ($b | ForEach-Object { [double]("$($_.출고수량)" -replace ',', '') } | Measure-Object -Sum).Sum
  $aa = ($a | ForEach-Object { [double]("0$($_.금액)" -replace ',', '') } | Measure-Object -Sum).Sum; $ab = ($b | ForEach-Object { [double]("0$($_.금액)" -replace ',', '') } | Measure-Object -Sum).Sum
  '{0,2}월  예전 {1,4}줄 {2,8:N0}개 {3,16:N0}원 | 새 {4,4}줄 {5,8:N0}개 {6,16:N0}원 | 차이 {7,+5}줄 {8,16:N0}원' -f $m, $a.Count, $qa, $aa, $b.Count, $qb, $ab, ($b.Count - $a.Count), ($ab - $aa) }
