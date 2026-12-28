# HYDRO AL 인고트 선적(L/C) 한 건마다 '물품대 대비 비용' 모으기 — 읽기만 (전표출력 JSON, 2026-12-28)
#   사용: & '…\도구\AL비용_선적별.ps1' [-Months 202601,202602 …] (비우면 받아 둔 달 전부) — 칸 제목 = L/C를 연 달, 1월 칸은 선배 숫자와 7칸 같음(해상운임만 선배 칸에 없음)
#  '2026년 비용' 시트 1월 칸과 같은 방식: 외화·물품대 = B/U(선적서류 인수) 때 미착품 전표, 선적인수수수료 = 같은 전표의 '인수 수수료' 줄,
#  B/U 할인료 = '유산스 B/U 할인료' 줄, L/C OPEN = '수입개설수수료' + '전신료', 관세 = 부산세관 '관세' 줄(입항 뒤),
#  해상운임·통관수수료 = 그 선적 외화금액이 적힌 해상운임·통관수수료·보관료 줄, 운송료 = 우리기업로직스 '수입 인고트 (…kg)' 줄
param([string[]]$Months)
$root = Join-Path $env:TEMP 'AL비용_전표'   # AL비용_전표받기.ps1 이 받아 둔 것
if (-not $Months) { $Months = @(Get-ChildItem -LiteralPath $root -Directory | Where-Object { $_.Name -match '^\d{6}$' } | Sort-Object Name | ForEach-Object Name) }
function A($v) { $s = "$v" -replace '[,\s]', ''; if ($s) { [double]$s } else { 0 } }
$rows = @(foreach ($ym in $Months) { Get-ChildItem -LiteralPath (Join-Path $root $ym) -Filter '전표_*.json' | Sort-Object Name | ForEach-Object { ([IO.File]::ReadAllText($_.FullName) | ConvertFrom-Json).resultData } })
"읽은 달: $($Months -join ', ') / 줄 $($rows.Count)"
foreach ($r in $rows) { Add-Member -InputObject $r -NotePropertyName VK -NotePropertyValue "$($r.isuDt)|$($r.isuSq)" -Force; Add-Member -InputObject $r -NotePropertyName AM -NotePropertyValue ((A $r.drAm) + (A $r.crAm)) -Force }
$byV = @{}; foreach ($r in $rows) { if (-not $byV.ContainsKey($r.VK)) { $byV[$r.VK] = New-Object System.Collections.ArrayList }; [void]$byV[$r.VK].Add($r) }
function Ref($nm) { $m = [regex]::Match("$nm", '\(([0-9A-Z]{6,})\)'); if ($m.Success) { $m.Groups[1].Value } else { '' } }
function D($r) { '{0}/{1} #{2}' -f "$($r.isuDt)".Substring(4, 2), "$($r.isuDt)".Substring(6, 2), $r.isuSq }
$ships = @(foreach ($r in $rows | Where-Object { "$($_.acctCd)" -eq '1560000' -and (A $_.drAm) -gt 0 -and "$($_.trNm)" -match 'HYDRO' }) {
    $m = [regex]::Match("$($r.rmkDc)", '\$([\d,]+\.\d{2})\*@([\d,]+\.\d+)\s*\((\d{2}\.\d{2}\.\d{2})~(\d{2}\.\d{2}\.\d{2})\)')
    if (-not $m.Success) { continue }
    $same = $byV[$r.VK]
    $loan = $same | Where-Object { "$($_.acctCd)" -eq '2600000' } | Select-Object -First 1
    [pscustomobject]@{ USD = $m.Groups[1].Value; 환율 = $m.Groups[2].Value; 기간 = "$($m.Groups[3].Value)~$($m.Groups[4].Value)"; BU = $r; 물품대 = (A $r.drAm); 참조 = (Ref $loan.trNm); Same = $same }
  })
"선적(B/U) $($ships.Count)건"
$out = foreach ($s in ($ships | Sort-Object { $_.BU.isuDt })) {
  $usd = $s.USD; $usdRx = [regex]::Escape('$' + $usd)
  $note = New-Object System.Collections.ArrayList
  # 같은 B/U 전표 안: 인수 수수료 / LC개설수수료 환출 / ML개설 수수료
  $insu = @($s.Same | Where-Object { "$($_.rmkDc)" -match '인수\s*수수료' -and "$($_.acctCd)" -eq '1490000' })
  $hwan = @($s.Same | Where-Object { "$($_.rmkDc)" -match '환출' -and "$($_.acctCd)" -eq '1490000' })
  $ml = @($s.Same | Where-Object { "$($_.rmkDc)" -match 'ML개설' -and "$($_.acctCd)" -eq '1490000' })
  # L/C 개설: 환출 줄의 '$L/C금액*@환율'과 같은 개설수수료 줄 → 그 거래처(L/C 참조)의 전신료·조건변경
  $open = @(); $openRef = ''; $lcAmt = ''
  $hm = if ($hwan) { [regex]::Match("$($hwan[0].rmkDc)", '\$([\d,]+\.\d{2})\*@([\d,]+\.\d+)') } else { $null }
  if ($hm -and $hm.Success) { $key = '$' + $hm.Groups[1].Value + '*@' + $hm.Groups[2].Value; $lcAmt = $hm.Groups[1].Value
    $open = @($rows | Where-Object { "$($_.rmkDc)" -match '수입개설수수료' -and "$($_.rmkDc)".Contains($key) -and "$($_.acctCd)" -eq '1490000' }) }
  if ($open) { $openRef = Ref $open[0].trNm }
  $tel = @(); $chg = @()
  if ($open) { $tel = @($byV[$open[0].VK] | Where-Object { "$($_.rmkDc)" -match '전신료' -and "$($_.acctCd)" -eq '1490000' -and "$($_.rmkDc)" -notmatch '조건변경' })
    $chg = @($rows | Where-Object { (Ref $_.trNm) -eq $openRef -and "$($_.rmkDc)" -match '조건변경' -and "$($_.acctCd)" -eq '1490000' }) }
  # B/U 할인료(같은 B/U 참조), 환가료
  $bu = @($rows | Where-Object { (Ref $_.trNm) -eq $s.참조 -and "$($_.rmkDc)" -match 'B/U\s*할인료' -and "$($_.rmkDc)" -notmatch '환가료' -and "$($_.acctCd)" -eq '1490000' })
  $hg = @($rows | Where-Object { (Ref $_.trNm) -eq $s.참조 -and "$($_.rmkDc)" -match '환가료' -and "$($_.acctCd)" -eq '1490000' })
  # 입항 뒤: 이 외화금액이 적힌 원재료 줄 (관세·해상운임·통관수수료·보관료)
  $arr = @($rows | Where-Object { "$($_.acctCd)" -eq '1490000' -and "$($_.rmkDc)" -match $usdRx -and $_.VK -ne $s.BU.VK })
  $kwan = @($arr | Where-Object { "$($_.rmkDc)" -match '관세' -and "$($_.trNm)" -match '세관' })
  $sea = @($arr | Where-Object { "$($_.rmkDc)" -match '해상운임' })
  $cc = @($arr | Where-Object { "$($_.rmkDc)" -match '통관수수료' })
  $keep = @($arr | Where-Object { "$($_.rmkDc)" -match '보관료' })
  $goods2 = @($arr | Where-Object { "$($_.rmkDc)" -match '물품대' })
  # 입항한 달: 해상운임·통관수수료·관세 줄 적요 앞의 'M/D'(없으면 전표 날짜) — 적요의 무게(KG)는 틀린 게 있어(3/5 입항분 '199,749KG'·'60.53KG') 안 씀
  $arrM = ''; foreach ($x in ($sea + $cc + $kwan | Sort-Object isuDt)) { $dm = [regex]::Match("$($x.rmkDc)", '^\s*(\d{1,2})/(\d{1,2})\s'); if ($dm.Success) { $arrM = "$($x.isuDt)".Substring(0, 4) + ('{0:D2}' -f [int]$dm.Groups[1].Value) } else { $arrM = "$($x.isuDt)".Substring(0, 6) }; break }
  $kg = ''
  # 운송료: 입항한 달의 우리기업로직스 '수입 인고트 … 시내운송료' 줄(달마다 '인고트 보관료 N톤'은 뺌) — 3/31 운송료 적요가 2월 것을 베껴 '02.19신고/100,459kg'로 돼 있어도 선배 표는 3월 입항분으로 봄
  $trans = @(); if ($arrM) { $trans = @($rows | Where-Object { "$($_.acctCd)" -eq '1490000' -and "$($_.trNm)" -match '우리기업' -and "$($_.rmkDc)" -match '인고트|INGOT' -and "$($_.rmkDc)" -match '운송' -and "$($_.isuDt)".StartsWith($arrM) }) }
  $pd = $s.기간 -split '~'; $days = ([datetime]::ParseExact($pd[1], 'yy.MM.dd', $null) - [datetime]::ParseExact($pd[0], 'yy.MM.dd', $null)).TotalDays
  # 만기 상환(참고): 단기차입금 차변
  $pay = @($rows | Where-Object { "$($_.acctCd)" -eq '2600000' -and (A $_.drAm) -gt 0 -and "$($_.rmkDc)".Contains('$' + $usd) })
  function S($xs) { [double](($xs | ForEach-Object { $_.AM }) | Measure-Object -Sum).Sum }
  function W($xs) { (($xs | ForEach-Object { "$(D $_) $($_.AM.ToString('N0'))" }) -join ', ') }
  [pscustomobject]@{
    선적 = "B/U $(D $s.BU) (${usd}달러, 기간 $($s.기간), L/C $lcAmt 달러 $(if ($open) { '개설 ' + (D $open[0]) }))"
    외화 = $usd; 물품대 = $s.물품대; 관세 = (S $kwan); 선적인수수수료 = (S $insu); BU할인료 = (S $bu); LC개설 = (S ($open + $tel)); 해상운임통관 = (S ($sea + $cc + $keep)); 운송료 = (S $trans)
    입항월 = $arrM; 일수 = $days; LC개설일 = $(if ($open) { "$($open[0].isuDt)" } else { '' }); BU일 = "$($s.BU.isuDt)"
    참고 = "인수 $(W $insu) | B/U할인료 $(W $bu) | L/C개설 $(W ($open + $tel)) | 관세 $(W $kwan) | 해상운임 $(W $sea) | 통관수수료 $(W $cc) | 보관료 $(W $keep) | 운송료 $(W $trans) (무게 $kg) | 표에 안 넣은 작은 것: 환출 $(W $hwan) · ML $(W $ml) · 조건변경 $(W $chg) · 환가료 $(W $hg) | 만기 상환 $(W $pay)"
  }
}
$dupM = @($out | Where-Object { $_.입항월 } | Group-Object 입항월 | Where-Object { $_.Count -gt 1 } | ForEach-Object Name)
$out | ForEach-Object {
  ''
  $_.선적 + " · 입항 $($_.입항월)$(if ($dupM -contains $_.입항월) { ' (같은 달 입항이 여러 건 — 운송료를 나눠야 함, 지금은 겹쳐 셈)' }) · B/U 할인 연이율 {0:P3} ({1}일)" -f $(if ($_.물품대) { $_.BU할인료 / $_.물품대 * 360 / $_.일수 } else { 0 }), $_.일수
  $sum = $_.물품대 + $_.관세 + $_.선적인수수수료 + $_.BU할인료 + $_.LC개설 + $_.해상운임통관 + $_.운송료
  '  물품대 {0:N0} | 관세 {1:N0} ({2:P2}) | 선적인수 {3:N0} ({4:P2}) | B/U {5:N0} ({6:P2}) | L/C {7:N0} ({8:P2}) | 해상·통관 {9:N0} ({10:P2}) | 운송 {11:N0} ({12:P2}) | 합계 {13:N0} | 비용률 {14:P2}' -f $_.물품대, $_.관세, ($_.관세 / $_.물품대), $_.선적인수수수료, ($_.선적인수수수료 / $_.물품대), $_.BU할인료, ($_.BU할인료 / $_.물품대), $_.LC개설, ($_.LC개설 / $_.물품대), $_.해상운임통관, ($_.해상운임통관 / $_.물품대), $_.운송료, ($_.운송료 / $_.물품대), $sum, (($sum - $_.물품대) / $_.물품대)
  '  ' + $_.참고
}
