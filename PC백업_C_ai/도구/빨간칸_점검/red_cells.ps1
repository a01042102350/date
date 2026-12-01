# MES 탭 빨간 칸(st-bad) 분석: 달별 결과 페이지(ekfmsrj.html)에서 빨간 칸 → 칸 이름 · 오류목록 분류(에러/참고/이월/알림) · 사유 종류
$sp = 'C:\Users\user\AppData\Local\Temp\claude\d3df15a30ffc05d5\ac480345-177e-4ecb-8db7-e819891326b4\scratchpad'
function T([string]$s) { ([Net.WebUtility]::HtmlDecode(($s -replace '<[^>]+>', ' ')) -replace '\s+', ' ').Trim() }
$colItem = @{ 'BL날짜' = 'BL날짜'; '인보이스 번호' = '인보이스'; '수출면장 번호' = '수출면장'; '환율' = '환율'; '달러' = '달러'; '기초자료환율' = '기초자료 환율·달러'; '기초자료달러' = '기초자료 환율·달러'; '출고Lot' = '출고Lot' }
$out = New-Object Collections.ArrayList
foreach ($m in 1..10) {
  $ym = '2026{0:00}' -f $m; $t = [IO.File]::ReadAllText("C:\ai\국내 해외 노빅스개발\$ym\ekfmsrj.html", [Text.Encoding]::UTF8)
  $e = [regex]::Match($t, '<section class="sheet" id="s-err"[\s\S]*?</section>').Value
  $eh = @([regex]::Matches([regex]::Match($e, '<thead>[\s\S]*?</thead>').Value, '<th[^>]*>([\s\S]*?)</th>') | % { T $_.Groups[1].Value })
  $iCat = [array]::IndexOf($eh, '분류'); $iIt = [array]::IndexOf($eh, '항목'); $iRow = [array]::IndexOf($eh, 'MES 행'); $iWhy = [array]::IndexOf($eh, '사유'); $iLot = [array]::IndexOf($eh, '인보이스/Lot')
  $byRow = @{}
  foreach ($tr in [regex]::Matches([regex]::Match($e, '<tbody>([\s\S]*?)</tbody>').Groups[1].Value, '<tr[^>]*>([\s\S]*?)</tr>')) {
    $c = @([regex]::Matches($tr.Groups[1].Value, '<td[^>]*>([\s\S]*?)</td>') | % { T $_.Groups[1].Value })
    if ($c.Count -le $iWhy) { continue }
    $rows = @([regex]::Matches($c[$iRow], '\d+') | % { [int]$_.Value })
    foreach ($it in ($c[$iIt] -split ',\s*')) { foreach ($r in $rows) { $k = "$r|$it"; if (-not $byRow[$k]) { $byRow[$k] = @() }; $byRow[$k] += ,@($c[$iCat], $c[$iWhy]) } }
  }
  # 다른 시트(BL불일치사유 등)는 HTML에 없음 → 오류목록에 없으면 '오류목록에 없음'
  $s = [regex]::Match($t, '<section class="sheet" id="s-mes"[\s\S]*?</section>').Value
  $hd = @([regex]::Matches([regex]::Match($s, '<thead>[\s\S]*?</thead>').Value, '<th[^>]*>([\s\S]*?)</th>') | % { (T $_.Groups[1].Value) -replace '\s*\([^)]*\)$', '' })
  $iGu = [array]::IndexOf($hd, '구분'); $iCu = [array]::IndexOf($hd, '고객사'); $iL = [array]::IndexOf($hd, '출고Lot')
  $rn = 1
  foreach ($tr in [regex]::Matches([regex]::Match($s, '<tbody>([\s\S]*?)</tbody>').Groups[1].Value, '<tr([^>]*)>([\s\S]*?)</tr>')) {
    if ($tr.Groups[1].Value -match 'class="sep"') { continue }
    $rn++
    $tds = @([regex]::Matches($tr.Groups[2].Value, '<td([^>]*)>([\s\S]*?)</td>'))
    for ($j = 0; $j -lt $tds.Count; $j++) {
      if ($tds[$j].Groups[1].Value -notmatch 'st-bad') { continue }
      $col = $hd[$j]; $it = $colItem[$col]; $hits = if ($it) { $byRow["$rn|$it"] } else { $null }
      $cat = if ($hits) { (@($hits | % { $_[0] }) | sort -Unique) -join '/' } else { '오류목록에 없음' }
      $why = if ($hits) { $hits[0][1] } else { '' }
      [void]$out.Add([pscustomobject]@{ 월 = $m; 행 = $rn; 칸 = $col; 구분 = (T $tds[$iGu].Groups[2].Value); 고객사 = (T $tds[$iCu].Groups[2].Value); Lot = (T $tds[$iL].Groups[2].Value); 분류 = $cat; 사유 = $why })
    }
  }
}
$out | Export-Csv "$sp\red_cells.csv" -NoTypeInformation -Encoding UTF8
"빨간 칸 $($out.Count)개 / 줄 $(@($out | % { "$($_.월)|$($_.행)" } | sort -Unique).Count)개"
'--- 달별'; $out | group 월 | % { '{0}월 {1}칸' -f $_.Name, $_.Count }
'--- 분류별'; $out | group 분류 | sort Count -desc | % { '{0} {1}칸' -f $_.Name, $_.Count }
'--- 칸 × 분류'; $out | group 칸, 분류 | sort Count -desc | % { '{0} {1}칸' -f $_.Name, $_.Count }
