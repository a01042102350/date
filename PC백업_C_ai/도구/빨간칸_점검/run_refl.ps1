param([int[]]$Months = @(4, 5))
# 새 MES(11/30 재다운로드)로 다시 만들기: 달마다 백업 → 새 MES 넣기 → 준비 → 반영 → HTML → 제출본 → 점검 → 해외매출 = 회계 당월 − 아트라스 확인
$sp = 'C:\Users\user\AppData\Local\Temp\claude\d3df15a30ffc05d5\ac480345-177e-4ecb-8db7-e819891326b4\scratchpad'
$log = "$sp\run_refl.log"
$src = @{ 1 = 1; 2 = 2; 3 = 3; 4 = 4; 5 = 5; 6 = 6; 7 = 7; 8 = 8; 9 = 10; 10 = 9 }   # (9) 파일 = 10월, (10) 파일 = 9월
$exp = @{}; foreach ($x in (Import-Csv "$sp\mesmatch\ceo_sum.csv" -Encoding UTF8)) { $exp[[int]$x.월] = [double]$x.회계 }
$atl = @{ 1 = 86105600; 2 = 21526400; 3 = 64579200; 4 = 43052800; 5 = 64579200; 6 = 64579200; 7 = 43052800; 8 = 64579200; 9 = 43052800; 10 = 64579200 }
"시작 $(Get-Date)" | Out-File $log -Append -Encoding UTF8
foreach ($m in $Months) {
  $ym = [int]('2026{0:00}' -f $m); $base = "C:\ai\국내 해외 노빅스개발\$ym"; $tag = Get-Date -Format 'yyyyMMdd_HHmm'
  "`n######## $ym ########" | Out-File $log -Append -Encoding UTF8
  try {
    $mes = Join-Path $base "mes$($m)월.xls"
    try { $fs = [IO.File]::Open($mes, 'Open', 'ReadWrite', 'None'); $fs.Close() } catch { "멈춤: mes$($m)월.xls가 열려 있음" | Out-File $log -Append -Encoding UTF8; continue }
    $o2 = & "C:\ai\도구\월마감_반영.ps1" -YM $ym 2>&1 | Out-String -Width 600
    $o2 | Out-File "$log.$ym.txt" -Encoding UTF8
    ($o2 -split "`n" | Select-String '이월매출:|접어 두기|오류목록|실패|Exception') -join "`n" | Out-File $log -Append -Encoding UTF8
    & "C:\ai\도구\월마감_HTML.ps1" -YM $ym 2>&1 | Out-Null
    & "C:\ai\도구\제출본_만들기.ps1" -YM $ym 2>&1 | Out-Null
    $o3 = & "C:\ai\도구\제출전_점검.ps1" -YM $ym 2>&1 | Out-String -Width 400
    ($o3 -split "`n" | Select-String '합계줄|에러 \d|참고 \d|수식오류 [1-9]') -join "`n" | Out-File $log -Append -Encoding UTF8
    $t = [IO.File]::ReadAllText((Join-Path $base 'ekfmsrj.html'), [Text.Encoding]::UTF8); $s = [regex]::Match($t, '<section class="sheet" id="s-sum"[\s\S]*?</section>').Value
    $hd = @([regex]::Matches([regex]::Match($s, '<thead>[\s\S]*?</thead>').Value, '<th[^>]*>([\s\S]*?)</th>') | ForEach-Object { ([Net.WebUtility]::HtmlDecode(($_.Groups[1].Value -replace '<[^>]+>', ' ')) -replace '\s+', ' ').Trim() }); $ki = [array]::IndexOf($hd, '원화금액(회계) (원)'); $kk = [array]::IndexOf($hd, '매출 종류')
    $sum = 0.0; $by = [ordered]@{}
    foreach ($tr in [regex]::Matches([regex]::Match($s, '<tbody>([\s\S]*?)</tbody>').Groups[1].Value, '<tr[^>]*>([\s\S]*?)</tr>')) { $c = @([regex]::Matches($tr.Groups[1].Value, '<td[^>]*>([\s\S]*?)</td>') | ForEach-Object { ([Net.WebUtility]::HtmlDecode(($_.Groups[1].Value -replace '<[^>]+>', ' ')) -replace '\s+', ' ').Trim() }); if ($c.Count -gt $ki) { $v = [double]("0" + ($c[$ki] -replace '[^\d\.-]', '')); $sum += $v; $k = if ($kk -ge 0 -and $c.Count -gt $kk) { $c[$kk] } else { '?' }; if (-not $by.Contains($k)) { $by[$k] = 0.0 }; $by[$k] += $v } }
    $want = $exp[$m] - $atl[$m]
    ('검증: 해외매출 {0:N0} / 회계 당월−아트라스 {1:N0} / 차이 {2:N0} | {3}' -f $sum, $want, ($sum - $want), ((@($by.Keys | % { '{0} {1:N0}' -f $_, $by[$_] })) -join ' · ')) | Out-File $log -Append -Encoding UTF8
  } catch { "실패: $($_.Exception.Message) @ $($_.InvocationInfo.ScriptLineNumber)" | Out-File $log -Append -Encoding UTF8 }
}
"`n끝 $(Get-Date)" | Out-File $log -Append -Encoding UTF8
