# 아마란스 매출 대조 (2026-12-14 사용자 결정): 달마다 국내매출·해외매출이 아마란스(손익계산서 = 분개장 국내매출 4130000·국외매출 4140000)와
#   1원까지 같은지 보고, 다르면 왜 다른지를 거래처별 이유로 적음. 이유를 다 더해도 안 맞는 금액은 '설명 안 됨'(빨간)으로 남김.
#   읽는 것: ① 아마란스 분개장 ACA0050Grid_excel_….xlsx — 법인카드 마감 폴더 '장부(분개장·거래처원장)'에서 1월 줄이 있는 가장 최근 파일 (읽기만, -Journal 로 직접 지정 가능)
#            ② 모아보기 index.html (월별 요약 = 해외매출, 국내매출 표 = 거래처별 당월 매출·세금계산서 차이·기타매출·장부 맞추기용)
#            ③ 목록_참고\회계_고침.csv · 국내기타_지정.csv (사람이 정한 것 — 맞추려고 고친 내용을 같이 보여 줌)
#   결과: C:\ai\국내 해외 노빅스개발\아마란스_매출대조.json — 합계와 이유만 (분개장 줄·적요는 안 넣음: 이 폴더는 공개 저장소에 올라감)
#   사용: 아마란스_매출대조.ps1 [-Journal 분개장.xlsx]   (노빅스_전체.ps1 이 모아보기 다음에 부름)
param([string]$Root = 'C:\ai\국내 해외 노빅스개발', [string]$Journal = '', [string]$Out = '')
$ErrorActionPreference = 'Stop'
if (-not $Out) { $Out = Join-Path $Root '아마란스_매출대조.json' }
$JDir = 'C:\ai\법인카드 마감(이화성)\장부(분개장·거래처원장)'
$Lst = 'C:\ai\매월 매출마감 자료만들기\목록_참고'
function Txt([string]$s) { ([System.Net.WebUtility]::HtmlDecode(($s -replace '<[^>]+>', ' ')) -replace '\s+', ' ').Trim() }
function NumV($s) { $x = ("$s" -replace '[\u2212\uFF0D]', '-') -replace '[^\d\.\-]', ''; if ($x -match '^-?\d+(\.\d+)?$') { [double]$x } else { $null } }
function W($v) { '{0:N0}' -f [double]$v }

# ---------- 1) 아마란스 분개장 읽기 (국내매출·국외매출·선수금 줄만, 머리글 이름으로 칸 찾음) ----------
function Read-Journal([string]$path) {
  $tmp = Join-Path $env:TEMP ('amr_' + [guid]::NewGuid().ToString('N') + '.xlsx'); Copy-Item -LiteralPath $path -Destination $tmp
  $xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
  try {
    $wb = $xl.Workbooks.Open($tmp, 0, $true); $ws = $wb.Worksheets.Item(1)
    $nr = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count - 1; $nc = $ws.UsedRange.Column + $ws.UsedRange.Columns.Count - 1
    $hr = 0; $col = @{}
    for ($r = 1; $r -le 5 -and -not $hr; $r++) {
      $hv = $ws.Range($ws.Cells($r, 1), $ws.Cells($r, $nc)).Value2
      for ($c = 1; $c -le $nc; $c++) { $h0 = ("$($hv[1, $c])" -replace '\s', ''); if ($h0 -and -not $col.ContainsKey($h0)) { $col[$h0] = $c } }
      if ($col.ContainsKey('대변계정과목') -and $col.ContainsKey('차변계정과목')) { $hr = $r } else { $col = @{} }
    }
    if (-not $hr) { throw "분개장 머리글(차변계정과목·대변계정과목)을 못 찾음: $path" }
    $need = [ordered]@{ d = @('작성일', '승인일'); dr = @('차변금액'); da = @('차변계정과목'); ca = @('대변계정과목'); cr = @('대변금액'); cust = @('거래처명') }
    $v = @{}
    foreach ($k in $need.Keys) {
      $cn = @($need[$k] | ? { $col.ContainsKey($_) } | % { $col[$_] })[0]
      if (-not $cn) { throw "분개장에 '$($need[$k] -join "' 또는 '")' 칸이 없음: $path" }
      $v[$k] = $ws.Range($ws.Cells($hr + 1, $cn), $ws.Cells([math]::Max($nr, $hr + 1), $cn)).Value2
    }
    $wb.Close($false)
  } finally { $xl.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null; Remove-Item -LiteralPath $tmp -ErrorAction SilentlyContinue }
  $n = $v['d'].GetLength(0); $rows = New-Object Collections.ArrayList; $jan = $false; $last = $null; $mset = @{}
  for ($i = 1; $i -le $n; $i++) {
    $dv = $v['d'][$i, 1]; if ($null -eq $dv -or "$dv" -eq '') { continue }
    $dt = if ($dv -is [double]) { [datetime]::FromOADate($dv) } else { $p = [datetime]::MinValue; if ([datetime]::TryParse(("$dv" -replace '\.', '-'), [ref]$p)) { $p } else { continue } }
    $mset[$dt.Year * 100 + $dt.Month] = 1; if ($dt.Month -eq 1) { $jan = $true }; if (-not $last -or $dt -gt $last) { $last = $dt }
    $da0 = "$($v['da'][$i, 1])"; $ca0 = "$($v['ca'][$i, 1])"
    if ("$da0$ca0" -notmatch '4130000|4140000|2590000') { continue }
    [void]$rows.Add([pscustomobject]@{ d = $dt; da = $da0; dr = [double](NumV $v['dr'][$i, 1]); ca = $ca0; cr = [double](NumV $v['cr'][$i, 1]); cust = "$($v['cust'][$i, 1])".Trim() })
  }
  [pscustomobject]@{ Rows = $rows; Jan = $jan; Last = $last; Months = @($mset.Keys | sort) }
}
function ExpOf($f) { if ($f.Name -match '(\d{4}-\d{2}-\d{2})_(\d{2})-(\d{2})') { "$($matches[1]) $($matches[2]):$($matches[3])" } else { $f.LastWriteTime.ToString('yyyy-MM-dd HH:mm') } }
# ---------- 2) 모아보기 index.html ----------
$idx = Join-Path $Root 'index.html'
$h = [IO.File]::ReadAllText($idx, [Text.Encoding]::UTF8)
function Sec($id) {
  $sec = [regex]::Match($h, "<section class=`"sheet`" id=`"$id`"[\s\S]*?</section>").Value
  if (-not $sec) { throw "매출 마감 결과(index.html)에 '$id' 표가 없음" }
  $heads = @([regex]::Matches([regex]::Match($sec, '<thead>[\s\S]*?</thead>').Value, '<th[^>]*>([\s\S]*?)</th>') | % { Txt $_.Groups[1].Value })
  $rs = foreach ($tr in [regex]::Matches([regex]::Match($sec, '<tbody>([\s\S]*?)</tbody>').Groups[1].Value, '<tr([^>]*)>([\s\S]*?)</tr>')) { $cc = @([regex]::Matches($tr.Groups[2].Value, '<td[^>]*>([\s\S]*?)</td>') | % { Txt $_.Groups[1].Value }); $y0 = [regex]::Match($tr.Groups[1].Value, 'data-m="(\d{6})"').Groups[1].Value; if ($y0 -and $cc.Count) { $cc[0] = $y0 }; , $cc }   # 맨 앞 '월' 칸 = 줄의 data-m(YYYYMM) — 2027년~ 해가 섞여도 맞게
  [pscustomobject]@{ H = $heads; R = @($rs) }
}
$SM = Sec 's-month'; $SD = Sec 'as-dom'
function HI($t, [string]$start) { $i = 0; foreach ($x in $t.H) { if ($x.StartsWith($start)) { return $i }; $i++ }; throw "매출 마감 결과(index.html) 표에 '$start' 칸이 없음" }
$cM = HI $SM '해외매출 원화'; $cMD = HI $SM '국내 당월'
$cCust = HI $SD '고객사'; $cSale = HI $SD '당월 매출'; $cTax = HI $SD '세금계산서 차이'; $cEtc = HI $SD '기타매출 ('; $cBook = HI $SD '장부 맞추기용'; $cEtcT = HI $SD '기타매출 내용'

# ---------- 3) 사람이 정한 것 (설명에 보여 줌) ----------
$fixAcc = @(); $f1 = Join-Path $Lst '회계_고침.csv'; if (Test-Path -LiteralPath $f1) { $fixAcc = @(Import-Csv -LiteralPath $f1 -Encoding UTF8) }
$fixDom = @(); $f2 = Join-Path $Lst '국내기타_지정.csv'; if (Test-Path -LiteralPath $f2) { $fixDom = @(Import-Csv -LiteralPath $f2 -Encoding UTF8) }

# ---------- 4) 거래처 이름 맞추기 ----------
function NK([string]$s) {
  $x = ($s -replace '^일별마감:\s*', '') -replace '\([^)]*\)', '' -replace '㈜|주식회사|유한회사', '' -replace '\s', ''
  $x = $x.ToUpper()
  if ($x -match '^ATLAS|^아트라스') { return '아트라스콥코' }
  if ($x -match '^현대로템') { return '현대로템' }; if ($x -match '^STX엔진') { return 'STX엔진' }; if ($x -match '^현대트랜시스') { return '현대트랜시스' }
  $x = $x -replace '^SNT', '에스앤티' -replace '^DN솔루션즈', '디엔솔루션즈' -replace '^부경테크윈', '부경테크원'
  $x
}

# ---------- 5) 달마다 맞추기 ----------
$months = @()
foreach ($r in $SM.R) { if ($r.Count -gt $cM -and $r[0] -match '^(\d{4})(\d{2})$') { $months += , ([pscustomobject]@{ y = [int]$matches[1]; m = [int]$matches[2]; ym = [int]$r[0]; exp = (NumV $r[$cM]); dom = (NumV $r[$cMD]) }) } }
$outM = @(); $bad = 0   # 해는 달마다 모아보기 data-m(YYYYMM)에서 (예전엔 2026 고정, 2026-12-14 내년에도 쓰게 고침)
# 분개장 고르기 (2026-12-14 사용자: 11월만 받아 넣어도 되게) — 달마다 그 달 줄이 들어 있는 가장 최근 분개장(받은 때 = 파일 이름의 날짜·시각)
$need = @($months | % { $_.ym }); $JM = @{}; $jUsed = @()
$cands = if ($Journal) { @(Get-Item -LiteralPath $Journal) } else { @(Get-ChildItem -LiteralPath $JDir -File -Filter 'ACA0050Grid_excel_*.xlsx' | sort { ExpOf $_ } -Descending) }
foreach ($f in $cands) {
  if (-not @($need | ? { -not $JM.ContainsKey($_) }).Count) { break }
  $J0 = Read-Journal $f.FullName; $got = @()
  foreach ($k in $J0.Months) { if ($need -contains $k -and -not $JM.ContainsKey($k)) { $JM[$k] = [pscustomobject]@{ J = $J0; F = $f; Exp = (ExpOf $f) }; $got += $k } }
  "  분개장 $($f.Name) (받은 때 $(ExpOf $f), 작성일 $(($J0.Months | % { $_ % 100 }) -join ','.ToString())월 들어 있음, 마지막 $($J0.Last.ToString('yyyy-MM-dd'))) → $(if ($got.Count) { "$(($got | % { $_ % 100 }) -join ',')월에 씀" } else { '안 씀 (더 최근 파일이 그 달을 가짐)' })"
  if ($got.Count) { $jUsed += , ([ordered]@{ file = $f.Name; exported = (ExpOf $f); last = $J0.Last.ToString('yyyy-MM-dd'); months = @($got | % { $_ % 100 } | sort) }) }
}
if (-not $JM.Count) { throw "$JDir 에 분개장(ACA0050Grid_excel_….xlsx)이 없음" }
foreach ($mo in $months) {
  $m = $mo.m; $ym = $mo.ym; $yr = $mo.y
  $jE = $JM[$ym]; $jr = if ($jE) { @($jE.J.Rows | ? { $_.d.Year -eq $yr -and $_.d.Month -eq $m }) } else { @() }
  $aDom = [double](($jr | ? { $_.ca -match '4130000' } | measure cr -Sum).Sum) - [double](($jr | ? { $_.da -match '4130000' } | measure dr -Sum).Sum)
  $aExp = [double](($jr | ? { $_.ca -match '4140000' } | measure cr -Sum).Sum) - [double](($jr | ? { $_.da -match '4140000' } | measure dr -Sum).Sum)
  # 우리 쪽 (모아보기 국내매출 표)
  $dr = @($SD.R | ? { $_.Count -gt $cEtcT -and $_[0] -eq "$ym" })
  $oDom = [double](($dr | % { NumV $_[$cSale] } | ? { $null -ne $_ } | measure -Sum).Sum)
  $notes = @()
  foreach ($x in @($fixDom | ? { "$($_.매출월)".Trim() -eq "$ym" -and $_.종류 -match '이월' })) { $notes += , ([ordered]@{ side = '국내'; text = "$($x.거래처): 사람이 정한 다음 달 이월 ($($x.정한날)) — $($x.사유)" }) }
  foreach ($x in @($fixAcc | ? { "$($_.매출월)".Trim() -eq "$ym" })) { $notes += , ([ordered]@{ side = '해외'; text = "$($x.인보이스): 회계 파일을 아마란스에 맞춰 고침 — $(if ($x.처리 -match '매출\s*아님') { '이번 달 매출 아님' } else { "원화 $(W $x.원화)원" }) ($($x.정한날)) · $($x.사유)" }) }
  $chkTot = if ($null -ne $mo.dom -and [math]::Abs($mo.dom - $oDom) -ge 0.5) { "매출 마감 결과 월별 요약 국내 $(W $mo.dom)원 ≠ 국내매출 표 합 $(W $oDom)원" } else { '' }
  if ($chkTot) { "주의 $($m)월: $chkTot" }
  $partial = ($aExp -lt 0.5 * [double]$mo.exp) -or ($aDom -lt 0.5 * $oDom)
  $domW = @(); $expW = @()
  if (-not $partial) {
    # 거래처 묶기 (두 쪽 이름을 같은 열쇠로, 한 이름이 다른 이름의 앞부분이면 한 묶음)
    $keys = @(@($dr | % { NK $_[$cCust] }) + @($jr | ? { "$($_.ca)$($_.da)" -match '4130000|2590000' } | % { NK $_.cust }) | ? { $_ } | select -Unique | sort Length, { $_ })
    $base = @{}; $bases = @()
    foreach ($k in $keys) { $b = @($bases | ? { $k.StartsWith($_) -and $_.Length -ge 2 })[0]; if ($b) { $base[$k] = $b } else { $base[$k] = $k; $bases += $k } }
    $GRP = @{}
    function GG($gk) { if (-not $GRP.ContainsKey($gk)) { $GRP[$gk] = [pscustomobject]@{ g = $gk; O = 0.0; A = 0.0; tax = 0.0; ours = @(); amr = @(); etc = @(); book = @(); P = 0.0; Q = 0.0; QD = $null } }; $GRP[$gk] }
    foreach ($r in $dr) {
      $o = GG $base[(NK $r[$cCust])]; if ($o.ours -notcontains $r[$cCust]) { $o.ours += $r[$cCust] }
      $s0 = NumV $r[$cSale]; if ($null -ne $s0) { $o.O += $s0 }
      $t0 = NumV $r[$cTax]; if ($null -ne $t0) { $o.tax += $t0 }
      $e0 = NumV $r[$cEtc]; if ($null -eq $s0 -and $null -ne $e0 -and $e0) { $o.etc += , @($e0, ($r[$cEtcT] -replace '^기타매출\s*—\s*', ''), $r[$cCust]) }
      $b0 = NumV $r[$cBook]; if ($null -ne $b0 -and $b0) { $o.book += , @($b0, $r[$cEtcT]) }
      if ($r[$cEtcT] -match '선급금' -and $r[$cEtcT] -notmatch '외 \d+줄') { $q0 = 0.0; foreach ($it in [regex]::Matches($r[$cEtcT], "'([^']*)' (-[\d,]+)원")) { if ($it.Groups[1].Value -match '공제') { $q0 += [double](NumV $it.Groups[2].Value) } }; if ($q0) { $o.QD = [double]$o.QD + $q0 } }
    }
    foreach ($r in @($jr | ? { "$($_.ca)$($_.da)" -match '4130000|2590000' })) {
      $o = GG $base[(NK $r.cust)]; if ($o.amr -notcontains $r.cust -and "$($r.ca)$($r.da)" -match '4130000') { $o.amr += $r.cust }
      if ($r.ca -match '4130000') { $o.A += $r.cr }; if ($r.da -match '4130000') { $o.A -= $r.dr }
      if ($r.ca -match '2590000') { $o.P += $r.cr }; if ($r.da -match '2590000') { $o.Q += $r.dr }
    }
    # 이유 붙이기: 거래처마다 남은 차이(아마란스 − 모아보기)를 줄이는 것만
    $left = @{}
    foreach ($o in @($GRP.Values | sort g)) {
      $res = $o.A - $o.O
      $nm = if ($o.ours.Count) { ($o.ours -join ' · ') } else { ($o.amr -join ' · ') }
      $add = { param($kind, $amt, $text) $script:domW += , ([pscustomobject]@{ cust = $nm; kind = $kind; a = [math]::Round($amt, 0); text = $text; red = $false }) }
      if ([math]::Abs($res) -lt 0.5) { continue }
      # ① 선급금: 일별마감은 받은 선급금을 매출(+), 선급금 공제를 매출 차감(−)으로 적음 / 아마란스는 둘 다 선수금
      if ($o.P -or $o.Q) {
        $blk = $o.Q - $o.P
        if ([math]::Abs($res - $blk) -lt [math]::Abs($res)) {
          if ($o.P) { & $add '선급금' (-$o.P) "현대로템 등에서 받은 선급금 $(W $o.P)원: 일별마감은 매출 줄로 적었지만 아마란스는 매출이 아니라 선수금(부채)으로 받음 → 아마란스 매출이 그만큼 적음" }
          if ($o.Q) { $qt = "선급금 공제 $(W $o.Q)원: 일별마감은 매출에서 뺐지만 아마란스는 매출은 그대로 두고 선수금에서 뺌 → 아마란스 매출이 그만큼 많음"; if ($null -ne $o.QD -and [math]::Abs([math]::Abs($o.QD) - $o.Q) -ge 0.5) { $qt += " (일별마감 공제 줄 합 $(W $o.QD)원, 아마란스 선수금 $(W $o.Q)원 → $(W ($o.Q - [math]::Abs($o.QD)))원은 공제 금액 끝자리 차이)" }; & $add '선급금 공제' $o.Q $qt }
          $res -= $blk
        }
      }
      # ② 세금계산서만 있는 기타매출 (스크랩·외주가공비 등): 모아보기는 '기타매출'로 따로, 아마란스는 국내매출
      foreach ($e in $o.etc) { if ([math]::Abs($res - $e[0]) -lt [math]::Abs($res)) { & $add '기타매출(세금계산서만)' $e[0] "$($e[1]) — 매출 마감은 당월 매출이 아닌 '기타매출'로 따로 보여 주고, 아마란스는 국내매출로 잡음"; $res -= $e[0] } }
      # ③ 장부 맞추기용 (작년 수정분 등)
      foreach ($e in $o.book) { if ([math]::Abs($res - $e[0]) -lt [math]::Abs($res)) { & $add '장부 맞추기용' $e[0] "$($e[1]) — 출고·세금계산서가 없어 매출 마감 당월 매출에는 없고, 아마란스에는 매출 전표가 있음"; $res -= $e[0] } }
      # ④ 세금계산서 금액 ≠ 일별마감 (아마란스는 세금계산서 금액)
      if ([math]::Abs($o.tax) -ge 0.5 -and [math]::Abs($res - $o.tax) -lt [math]::Abs($res)) { & $add '세금계산서 차이' $o.tax "세금계산서 공급가액이 일별마감보다 $(W ([math]::Abs($o.tax)))원 $(if ($o.tax -gt 0) { '많음' } else { '적음' }) — 아마란스는 세금계산서 금액으로 잡음"; $res -= $o.tax }
      if ([math]::Abs($res) -ge 0.5) { $left[$o.g] = @($res, $nm, ($o.amr -join ' · '), ($o.ours -join ' · ')) }
    }
    # ⑤ 이름만 달라 따로 보인 것: 한쪽 +X, 다른 쪽 −X
    foreach ($g1 in @($left.Keys | sort)) {
      if (-not $left.ContainsKey($g1)) { continue }
      $g2 = @($left.Keys | ? { $_ -ne $g1 -and [math]::Abs($left[$_][0] + $left[$g1][0]) -lt 0.5 } | sort)[0]
      if (-not $g2) { continue }
      $pa = if ($left[$g1][0] -gt 0) { $g1 } else { $g2 }; $pb = if ($pa -eq $g1) { $g2 } else { $g1 }
      $txt = "아마란스 거래처 이름 '$($left[$pa][2])'와 매출 마감 '$($left[$pb][3])'가 달라 따로 보임 — 금액 $(W ([math]::Abs($left[$g1][0])))원은 같은 매출"
      $domW += , ([pscustomobject]@{ cust = $left[$pa][1]; kind = '이름만 다름'; a = [math]::Round($left[$pa][0], 0); text = $txt; red = $false })
      $domW += , ([pscustomobject]@{ cust = $left[$pb][1]; kind = '이름만 다름'; a = [math]::Round($left[$pb][0], 0); text = $txt; red = $false })
      $left.Remove($g1); $left.Remove($g2)
    }
    foreach ($g1 in @($left.Keys | sort)) { $domW += , ([pscustomobject]@{ cust = $left[$g1][1]; kind = '설명 안 됨'; a = [math]::Round($left[$g1][0], 0); text = "아마란스 $(if ($left[$g1][2]) { "'$($left[$g1][2])'" } else { '(없음)' }) / 매출 마감 $(if ($left[$g1][3]) { "'$($left[$g1][3])'" } else { '(없음)' }) — 위 이유로 설명이 안 되는 차이. 세금계산서·전표를 확인할 것"; red = $true }) }
    # 해외: 합계가 다르면 설명 안 됨
    if ([math]::Abs($aExp - [double]$mo.exp) -ge 0.5) { $expW += , ([pscustomobject]@{ cust = ''; kind = '설명 안 됨'; a = [math]::Round($aExp - [double]$mo.exp, 0); text = '회계 수출 파일(해외매출)과 아마란스 국외매출 합계가 다름 — 인보이스별로 회계 파일 원화와 아마란스 국외매출 전표를 맞춰 볼 것'; red = $true }) }
  }
  $sDom = [double](($domW | measure a -Sum).Sum); $sExp = [double](($expW | measure a -Sum).Sum)
  $uDom = [double](($domW | ? { $_.red } | measure a -Sum).Sum); $uExp = [double](($expW | ? { $_.red } | measure a -Sum).Sum)
  if (-not $partial) {
    if ([math]::Abs($oDom + $sDom - $aDom) -ge 0.5) { throw "$($m)월 국내: 매출 마감 $(W $oDom) + 이유 합 $(W $sDom) ≠ 아마란스 $(W $aDom) — 도구 계산이 틀림" }
    if ([math]::Abs([double]$mo.exp + $sExp - $aExp) -ge 0.5) { throw "$($m)월 해외: 계산이 틀림" }
    if (@($domW | ? { $_.red }).Count + @($expW | ? { $_.red }).Count) { $bad++ }
  }
  $st = if ($partial) { '분개장에 아직 다 안 들어옴' } elseif (@($domW + $expW | ? { $_.red }).Count) { '설명 안 된 차이 있음' } else { '맞음' }
  "{0,2}월 {1}: 국내 아마란스 {2} (매출 마감 {3}, 이유 {4}건{5}) / 해외 아마란스 {6} (회계 {7})" -f $m, $st, (W $aDom), (W $oDom), $domW.Count, $(if ($uDom) { ", 설명 안 됨 $(W $uDom)" } else { '' }), (W $aExp), (W $mo.exp)
  foreach ($w in $domW) { "      {0,-14} {1,16} {2} — {3}" -f $w.kind, (W $w.a), $w.cust, $(if ($w.text.Length -gt 90) { $w.text.Substring(0, 90) + '…' } else { $w.text }) }
  $outM += , ([ordered]@{ m = $m; ym = $ym; jfile = $(if ($jE) { $jE.F.Name } else { '' }); jexp = $(if ($jE) { $jE.Exp } else { '' }); status = $st; partial = $partial; check = $chkTot
      dom = [ordered]@{ ours = $oDom; amr = $aDom; diff = $aDom - $oDom; unexplained = $uDom; why = @($domW) }
      exp = [ordered]@{ ours = [double]$mo.exp; amr = $aExp; diff = $aExp - [double]$mo.exp; unexplained = $uExp; why = @($expW) }
      notes = @($notes) })
}
$result = [ordered]@{ made = (Get-Date).ToString('yyyy-MM-dd HH:mm'); journals = @($jUsed); months = @($outM) }
[IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 8), (New-Object Text.UTF8Encoding $false))
"만듦: $Out ($($outM.Count)달, 설명 안 된 차이가 있는 달 $bad)"
