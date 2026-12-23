# 쓰는 법: powershell -NoProfile -File C:\ai\도구\노빅스_MES원본비교.ps1   (읽기만 함, 파일을 만들거나 고치지 않음)
# 언제: 노빅스를 다시 만든 뒤(새 달 반영 등) — MES 탭 자료가 MES에서 받은 원본과 같은지 칸마다 확인 (2026-12-23 처음 만듦)
# 알고 있는 '일부러 다른 것': 청구서에 맞춰 나눠 적은 줄(NO 28-1 …)의 메모·출고Lot, 'DSM2608-1AL' → 'DSM2608-AL01'(월마감 규칙)
param([string]$Html = 'C:\ai\국내 해외 노빅스개발\노빅스.html')
# 노빅스 MES 탭 자료(1~11월) ↔ 달마다 보관한 MES 원본(백업\mesN월_MES원본.xls, MES에서 받은 그대로의 HTML 표) — 읽기만 함
# NO = MES 원래 번호 그대로(월마감 규칙) → NO로 짝지음. 나눠 적은 줄(28-1, 28-2 …)은 수량 합으로 비교
# 주의: PowerShell 변수는 대소문자를 안 가림 → 겹치지 않는 이름만 씀
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Web.Extensions
function Read-Shared([string]$p) { $fs = New-Object IO.FileStream($p, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite); try { $rd = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8, $true); $rd.ReadToEnd() } finally { $fs.Dispose() } }
$page = Read-Shared $Html
$q1 = $page.IndexOf('<script id="mesd"'); $q1 = $page.IndexOf('>', $q1) + 1; $q2 = $page.IndexOf('</script>', $q1)
$ser = New-Object Web.Script.Serialization.JavaScriptSerializer; $ser.MaxJsonLength = [int]::MaxValue
$novAll = $ser.DeserializeObject($page.Substring($q1, $q2 - $q1))
$fmtN = { param($v) if ($null -eq $v -or "$v" -eq '') { '' } else { ([double]$v).ToString('0.####', [Globalization.CultureInfo]::InvariantCulture) } }
$numP = { param($s) $v = ($s -replace '[,\s]', ''); if ($v -eq '') { '' } elseif ($v -match '^-?\d+(\.\d+)?$') { & $fmtN ([double]$v) } else { $s } }
$NAMES = @('NO', '출고일', '구분', '고객사', '품목구분', '품명', '품번', '라인구분', '가공구분', '출고수량', '주조비', '가공비', '단가', '금액', '출고Lot', '메모', '담당자')
# 노빅스 자료 칸 번호 (MESD): 1 NO, 2 출고일, 3 구분, 4 고객사, 17 품목구분, 5 품명, 6 품번, 7 라인구분, 8 가공구분, 9 수량, 25 주조비, 26 가공비, 10 단가, 11 금액, 12 Lot, 15 메모, 16 담당자
$NIDX = @{ '출고일' = 2; '구분' = 3; '고객사' = 4; '품목구분' = 17; '품명' = 5; '품번' = 6; '라인구분' = 7; '가공구분' = 8; '출고수량' = 9; '주조비' = 25; '가공비' = 26; '단가' = 10; '금액' = 11; '출고Lot' = 12; '메모' = 15; '담당자' = 16 }
$NUMF = @('출고수량', '주조비', '가공비', '단가', '금액')
$tot = @{}; $ex = @{}; $sumRaw = 0; $sumNov = 0; $sumPair = 0; $onlyRawAll = @(); $onlyNovAll = @(); $splitN = 0; $spaceOnly = 0
foreach ($mm in 1..11) {
  $ym = '2026{0:00}' -f $mm; $f = "C:\ai\국내 해외 노빅스개발\$ym\백업\mes$($mm)월_MES원본.xls"
  if (-not (Test-Path -LiteralPath $f)) { "$($ym): 원본 없음"; continue }
  $txt = Read-Shared $f
  if ($txt.IndexOf('<tr', [StringComparison]::OrdinalIgnoreCase) -lt 0) { "$($ym): HTML 표가 아님 — 못 읽음"; continue }
  $raw = New-Object Collections.ArrayList; $hidx = $null
  foreach ($mt in [regex]::Matches($txt, '<tr[^>]*>([\s\S]*?)</tr>', 'IgnoreCase')) {
    $cl = @([regex]::Matches($mt.Groups[1].Value, '<t[hd][^>]*>([\s\S]*?)</t[hd]>', 'IgnoreCase') | ForEach-Object { [Net.WebUtility]::HtmlDecode(($_.Groups[1].Value -replace '<[^>]+>', '')).Replace([string][char]0xA0, ' ').Trim() })
    if ($null -eq $hidx) { if ($cl -contains 'NO' -and $cl -contains '출고일') { $hidx = @{}; for ($k = 0; $k -lt $cl.Count; $k++) { if (-not $hidx.ContainsKey($cl[$k])) { $hidx[$cl[$k]] = $k } } }; continue }
    if ($cl.Count -lt 10 -or $cl[$hidx['NO']] -notmatch '^\d+$') { continue }
    $o = @{}; foreach ($nm in $NAMES) { $o[$nm] = if ($hidx.ContainsKey($nm) -and $hidx[$nm] -lt $cl.Count) { $cl[$hidx[$nm]] } else { $null } }
    if ($o['출고일'] -notlike "$($ym.Substring(0, 4))-$($ym.Substring(4, 2))-*") { continue }   # 그 달 출고만 (월마감 규칙과 같게)
    [void]$raw.Add($o)
  }
  $missingCols = @($NAMES | Where-Object { -not $hidx.ContainsKey($_) })
  $nov = @($novAll | Where-Object { "$($_[0])" -eq $ym })
  $grp = @{}; foreach ($r in $nov) { $base = "$($r[1])" -replace '-\d+$', ''; if (-not $grp.ContainsKey($base)) { $grp[$base] = New-Object Collections.ArrayList }; [void]$grp[$base].Add($r) }
  $sumRaw += $raw.Count; $sumNov += $nov.Count; $pairM = 0; $diffM = 0
  foreach ($o in $raw) {
    $no = $o['NO']; if (-not $grp.ContainsKey($no)) { $onlyRawAll += "$ym NO $no $($o['출고일']) $($o['고객사']) $($o['품번']) 수량 $($o['출고수량'])"; continue }
    $g = $grp[$no]; $grp.Remove($no); $pairM++
    if ($g.Count -gt 1) { $splitN++ }
    foreach ($nm in $NIDX.Keys) {
      if ($missingCols -contains $nm) { continue }
      $rv = if ($NUMF -contains $nm) { & $numP $o[$nm] } else { "$($o[$nm])" }
      if ($nm -eq '출고수량' -and $g.Count -gt 1) { $nv = & $fmtN ((@($g | ForEach-Object { [double]$_[9] }) | Measure-Object -Sum).Sum) }
      elseif ($nm -eq '금액' -and $g.Count -gt 1) { $nv = & $fmtN ((@($g | ForEach-Object { if ($null -ne $_[11]) { [double]$_[11] } else { 0 } }) | Measure-Object -Sum).Sum) }
      else { $x = $g[0][$NIDX[$nm]]; $nv = if ($NUMF -contains $nm) { & $fmtN $x } else { "$x" } }
      if ($rv -ne $nv) {
        if ($nm -eq '품명' -and ($rv -replace '\s', '') -eq ($nv -replace '\s', '')) { $spaceOnly++; continue }
        $diffM++; if (-not $tot.ContainsKey($nm)) { $tot[$nm] = 0; $ex[$nm] = New-Object Collections.ArrayList }; $tot[$nm]++
        [void]$ex[$nm].Add("$ym NO $no $($o['출고일']) $($o['고객사']) $($o['품번']): 원본[$rv] 노빅스[$nv]")
      }
    }
  }
  foreach ($k in $grp.Keys) { foreach ($r in $grp[$k]) { $onlyNovAll += "$ym NO $($r[1]) $($r[2]) $($r[4]) $($r[6]) 수량 $(& $fmtN $r[9])" } }
  $sumPair += $pairM
  "$($ym): 원본 $($raw.Count)줄 / 노빅스 $($nov.Count)줄 / NO로 짝지음 $pairM / 다른 칸 $diffM$(if ($missingCols.Count) { ' / 원본에 없는 칸: ' + ($missingCols -join ',') })"
}
"합계: 원본 $($sumRaw)줄 / 노빅스 $($sumNov)줄 / 짝지음 $sumPair (나눠 적은 줄 묶음 $splitN) / 원본에만 $($onlyRawAll.Count) / 노빅스에만 $($onlyNovAll.Count) / 품명 띄어쓰기만 다름 $spaceOnly"
foreach ($nm in ($tot.Keys | Sort-Object)) { "[$nm] 다름 $($tot[$nm])개"; $ex[$nm] | Select-Object -First 12 | ForEach-Object { "    $_" }; if ($ex[$nm].Count -gt 12) { "    … 외 $($ex[$nm].Count - 12)개" } }
$onlyRawAll | Select-Object -First 15 | ForEach-Object { "  원본에만: $_" }
$onlyNovAll | Select-Object -First 15 | ForEach-Object { "  노빅스에만: $_" }
