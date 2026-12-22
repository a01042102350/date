# 월마감 정리 페이지: 지금까지 정한 기준 · 달별 결과 · 남은 에러 · 확인 기다리는 것 · 매달 하는 순서를 한 페이지로 (2026-11-30 사용자 요청)
#   결과 = C:\ai\국내 해외 노빅스개발\정리.html  (달별 결과 YYYYMM\ekfmsrj.html, 모아보기 index.html로 연결)
#   새 달 마감(월마감_HTML.ps1 → 월마감_모아보기.ps1) 뒤에 다시 실행:  & "C:\ai\도구\월마감_정리.ps1"
#   숫자는 달별 ekfmsrj.html에서 읽기만 함. 정한 것 · 확인 기다리는 것 · 다음에 할 것은 아래 글($WAIT, $NEXT, 카드)에서 고침
#   사람이 정해 두는 목록: C:\ai\매월 매출마감 자료만들기\목록_참고\기타매출_지정.csv · 출고나눔_지정.csv · 회계당월_확인.csv · 작년출고_올해매출.csv
param([string]$Root = 'C:\ai\국내 해외 노빅스개발', [string]$Out = '', [string]$Cfg = 'C:\ai\매월 매출마감 자료만들기\목록_참고')
$ErrorActionPreference = 'Stop'
if (-not $Out) { $Out = Join-Path $Root '정리.html' }

function Enc([string]$s) { [System.Net.WebUtility]::HtmlEncode($s) }
function Txt([string]$s) { ([System.Net.WebUtility]::HtmlDecode(($s -replace '<[^>]+>', ' ')) -replace '\s+', ' ').Trim() }
function Num([string]$s) { $x = ((Txt $s) -replace '[^\d\.\-]', ''); if ($x -match '^-?\d+(\.\d+)?$') { [decimal]$x } else { [decimal]0 } }
function Won($d) { if ($d -eq $null) { '' } else { '{0:N0}' -f [decimal]$d } }
function WonZ($d) { if ($d -eq $null -or [decimal]$d -eq 0) { '' } else { '{0:N0}' -f [decimal]$d } }
function Href([string]$rel) { ($rel -split '/' | ForEach-Object { [Uri]::EscapeDataString($_) }) -join '/' }
function Get-Sec([string]$t, [string]$id) { [regex]::Match($t, '<section class="sheet" id="' + $id + '"[\s\S]*?</section>').Value }
function Read-Table([string]$sec) {
  $heads = @([regex]::Matches([regex]::Match($sec, '<thead>[\s\S]*?</thead>').Value, '<th[^>]*>([\s\S]*?)</th>') | ForEach-Object { Txt $_.Groups[1].Value })
  $body = [regex]::Match($sec, '<tbody>([\s\S]*?)</tbody>').Groups[1].Value
  $rows = New-Object Collections.ArrayList
  foreach ($tr in [regex]::Matches($body, '<tr([^>]*)>([\s\S]*?)</tr>')) {
    if ($tr.Groups[2].Value -match 'colspan') { continue }
    $cells = @([regex]::Matches($tr.Groups[2].Value, '<td([^>]*)>([\s\S]*?)</td>') | ForEach-Object { $_.Groups[2].Value })
    if (@($cells | Select-Object -First 3 | Where-Object { (Txt $_) -in '합계', '소계', 'TOTAL' }).Count) { continue }
    [void]$rows.Add([pscustomobject]@{ Attr = $tr.Groups[1].Value; Cells = $cells })
  }
  [pscustomobject]@{ Heads = $heads; Rows = $rows }
}
function Col-Of($heads, [string]$like) { for ($i = 0; $i -lt $heads.Count; $i++) { if ($heads[$i] -like $like) { return $i } }; return -1 }
function Cell($r, [int]$i) { if ($i -ge 0 -and $i -lt $r.Cells.Count) { Txt $r.Cells[$i] } else { '' } }
function Read-Csv0([string]$name) { $p = Join-Path $Cfg $name; if (Test-Path -LiteralPath $p) { @(Import-Csv -LiteralPath $p -Encoding UTF8) } else { @() } }

# ── 달별 숫자 (ekfmsrj.html에서)
$acct = @{}; foreach ($x in (Read-Csv0 '회계당월_확인.csv')) { $acct[[int]$x.월] = [decimal]$x.회계당월 }
$KIND = @('관세', '금형·목형·툴링·패턴', 'PPAP·샘플·개발품', '선급검사비', '기타', '기타(종류 확인)')
$MLIST = New-Object Collections.ArrayList; $ERRS = New-Object Collections.ArrayList; $WARN = New-Object Collections.ArrayList
$dirs = @(Get-ChildItem -LiteralPath $Root -Directory | Where-Object { $_.Name -match '^\d{6}$' -and (Test-Path -LiteralPath (Join-Path $_.FullName 'ekfmsrj.html')) } | Sort-Object Name)
foreach ($dir in $dirs) {
  $ym = $dir.Name; $mon = [int]$ym.Substring(4, 2); $file = Get-Item -LiteralPath (Join-Path $dir.FullName 'ekfmsrj.html')
  $t = [IO.File]::ReadAllText($file.FullName, [Text.Encoding]::UTF8)
  $s = Read-Table (Get-Sec $t 's-sum'); $iK = Col-Of $s.Heads '원화금액(회계)*'; $iKd = Col-Of $s.Heads '매출 종류'
  if ($iK -lt 0) { [void]$WARN.Add("$($mon)월: 해외매출 표에서 '원화금액(회계)' 칸을 못 찾음"); continue }
  $prod = [decimal]0; $etc = @{}; foreach ($k in $KIND) { $etc[$k] = [decimal]0 }; $hasKind = $iKd -ge 0
  foreach ($r in $s.Rows) { $a = Num (Cell $r $iK); $kd = Cell $r $iKd
    if ($kd -match '^기타매출\s*[—-]\s*(.+)$') { $nm = $matches[1].Trim(); if ($nm -match '종류 확인') { $nm = '기타(종류 확인)' }; if (-not $etc.ContainsKey($nm)) { $etc[$nm] = [decimal]0 }; $etc[$nm] += $a } else { $prod += $a } }
  $etcSum = [decimal]0; foreach ($k in $etc.Keys) { $etcSum += $etc[$k] }
  $d = Read-Table (Get-Sec $t 's-dom'); $iDs = Col-Of $d.Heads '*월 매출(일별마감)*'; $iRt = Col-Of $d.Heads '단가 소급*'; $iDp = Col-Of $d.Heads '제품매출*'; $iDe = Col-Of $d.Heads '기타매출 (*'; if ($iDe -lt 0) { $iDe = Col-Of $d.Heads '기타매출' }; $iBk = Col-Of $d.Heads '장부 맞추기용*'
  $atl = [decimal]0; $domA = [decimal]0; $retro = [decimal]0; $retroN = 0
  $domE = [decimal]0; $book = [decimal]0
  # 2026-12-07: 아트라스는 제품매출 칸(회계 금액)만 — 1월 선급검사비 1,700,691원은 국내 기타매출(세금계산서)이라 회계 당월 비교에서 뺌
  foreach ($r in $d.Rows) { $a = Num (Cell $r $iDs); if ((Cell $r 0) -match '^ATLAS') { $atl += $(if ($iDp -ge 0 -and (Cell $r $iDp) -ne '') { Num (Cell $r $iDp) } else { $a }) } else { $domA += $a }; $rv = Num (Cell $r $iRt); if ($rv -ne 0) { $retro += $rv; $retroN++ }
    $domE += Num (Cell $r $iDe); $book += Num (Cell $r $iBk) }
  $c = Read-Table (Get-Sec $t 's-carry'); $iC = Col-Of $c.Heads '원화금액(회계*'; $car = [decimal]0; foreach ($r in $c.Rows) { $car += Num (Cell $r $iC) }
  $e = Read-Table (Get-Sec $t 's-err'); $iCat = Col-Of $e.Heads '분류'; $iLot = Col-Of $e.Heads '인보이스/Lot'; $iCu = Col-Of $e.Heads '고객사'; $iIt = Col-Of $e.Heads '항목'; $iWhy = Col-Of $e.Heads '사유'
  $errN = 0; $refN = 0
  foreach ($r in $e.Rows) { $cat = Cell $r $iCat
    if ($cat -eq '에러') { $errN++; [void]$ERRS.Add([pscustomobject]@{ M = $mon; YM = $ym; Lot = (Cell $r $iLot); Cu = (Cell $r $iCu); It = (Cell $r $iIt); Why = (Cell $r $iWhy) }) }
    elseif ($cat -eq '참고') { $refN++ } }
  $fold = [regex]::Matches((Get-Sec $t 's-mes'), 'class="fold-btn"').Count
  $rep = $prod + $etcSum + $atl; $ac = if ($acct.ContainsKey($mon)) { $acct[$mon] } else { $null }
  [void]$MLIST.Add([pscustomobject]@{ M = $mon; YM = $ym; Prod = $prod; Etc = $etc; EtcSum = $etcSum; HasKind = $hasKind; Atl = $atl; Rep = $rep; Acct = $ac; Diff = $(if ($ac -ne $null) { $rep - $ac } else { $null }); Dom = $domA; DomE = $domE; Book = $book; Retro = $retro; RetroN = $retroN; Carry = $car; Err = $errN; Ref = $refN; Fold = $fold; Link = (Href "$ym/ekfmsrj.html"); Made = $file.LastWriteTime })
}
if (-not $MLIST.Count) { throw "결과 페이지(ekfmsrj.html)가 있는 달 폴더가 없음: $Root" }
$first = ($MLIST | Select-Object -First 1).M; $last = ($MLIST | Select-Object -Last 1).M
$sumOf = { param($f) $x = [decimal]0; foreach ($m in $MLIST) { $x += [decimal](& $f $m) }; $x }
$totRep = & $sumOf { param($m) $m.Rep }; $totProd = & $sumOf { param($m) $m.Prod }; $totEtc = & $sumOf { param($m) $m.EtcSum }; $totAtl = & $sumOf { param($m) $m.Atl }
$totErr = & $sumOf { param($m) $m.Err }; $totFold = & $sumOf { param($m) $m.Fold }; $okN = @($MLIST | Where-Object { $_.Diff -ne $null -and [math]::Abs([double]$_.Diff) -lt 1 }).Count; $chkN = @($MLIST | Where-Object { $_.Diff -ne $null }).Count

# ── 사람이 정해 둔 목록
$etcFix = Read-Csv0 '기타매출_지정.csv'; $splitFix = Read-Csv0 '출고나눔_지정.csv'; $prevY = Read-Csv0 '작년출고_올해매출.csv'
$prevOld = @($prevY | Where-Object { [int]("0" + $_.지난달수) -ge 2 })
$prevSum = [decimal]0; foreach ($x in $prevY) { $prevSum += Num $x.매출원화 }

# ── 확인 기다리는 것 / 다음에 할 것 (글을 바꾸려면 여기서)
$WAIT = @(
  @('해외영업', 'Allison 4/30 출고 31개 번호표', 'MES 출고Lot에 적힌 수량 합이 33개라 출고 31개와 안 맞아요. 지금은 회계 기준(AL4TA 3 · AL5TA 2 · AL6TA 6 · AL8TA 4 · AL10TA 8 · AL11TA 8)으로 나눠 두었어요. 답이 오면 출고나눔_지정.csv만 고치면 돼요.'),
  @('해외영업', 'EMERSON 번호 EM09T / EM01T', '회계 파일은 EM09T, 해외 라인 파일은 EM01T예요. 금액 · 달러 · 환율 · BL날짜는 같아요. 어느 번호가 맞는지 정해 주세요.'),
  @('해외영업', '3월라인 DSM2603-MCT01 1,509,314원', '해외 라인 파일에는 있는데 회계 파일에는 없어요.'),
  @('회계', '회계 4월 · 5월 파일 총계', '다음 달로 넘긴 회색 줄에도 당월 칸이 채워져 있어서 총계가 4월 944,254,500원, 5월 152,491,285원 많아요. 도구는 회색 줄을 빼고 세서 결과는 맞아요. 파일을 고칠지만 정하면 돼요.'),
  @('해외영업', '1월라인 · 9월라인 툴링 시트', '1월라인 툴링 시트에 4월 내용이, 9월라인 툴링 시트에 8월 내용이 남아 있어요. 도구는 같은 달 · 같은 금액일 때만 써서 결과에는 영향이 없어요.'),
  @('그쪽 파일', '통합 파일 담당자에게 알릴 것', '코마츠 번호 연도(25 → 26), AL1 → AL01 표기, AL09TA · AL3TA, 아트라스 6월 AT02가 두 번 들어감.')
)
$NEXT = @(
  @('그쪽 파일 담당자에게 보내기', '바탕화면의 고칠 곳 목록과 메일 글을 보내요. 답이 오면 다시 대조해요.'),
  @('12월 마감 (1월 초)', '12월 자료(MES 12월 · 회계 12월 파일 · 12월라인 · 신코 · 코마츠 · 일별마감 · 세금계산서)가 오면 준비 → 반영 → HTML → 제출본 → 제출 전 점검, 그다음 노빅스_전체.ps1 순서로 만들어요. 11월 마감은 끝났어요.'),
  @('아마란스 매출 대조 (12월)', '12월 자동전표까지 들어간 아마란스 분개장을 법인카드 마감(이화성)\장부(분개장·거래처원장) 폴더에 넣고 노빅스_전체.ps1을 다시 돌리면 12월도 아마란스 손익계산서와 맞춰 봐요(1~11월은 1원까지 맞음).')
)

# ── HTML
$css = @'
:root{--bg:#ffffff;--fg:#1e2a2a;--muted:#5b6b6a;--line:#d5dddc;--head:#0f3d3e;--headfg:#ffffff;--tint:#e6f0ee;--alt:#f6f8f8;--bad:#b42318;--badbg:#fdecea;--ok:#1b6e2a;--okbg:#e8f5e9;--warn:#8a5a00;--warnbg:#fff4dc;--card:#ffffff;--blue:#1d4f91;--bluebg:#e7f0fb}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){--bg:#0f1716;--fg:#e4ecea;--muted:#9fb0ae;--line:#2a3837;--head:#1f4a4a;--headfg:#ffffff;--tint:#16302f;--alt:#141f1e;--bad:#ff8a80;--badbg:#3a1714;--ok:#8fd19e;--okbg:#14301c;--warn:#f0c674;--warnbg:#33280f;--card:#121c1b;--blue:#9cc3f5;--bluebg:#16243a}}
:root[data-theme="dark"]{--bg:#0f1716;--fg:#e4ecea;--muted:#9fb0ae;--line:#2a3837;--head:#1f4a4a;--headfg:#ffffff;--tint:#16302f;--alt:#141f1e;--bad:#ff8a80;--badbg:#3a1714;--ok:#8fd19e;--okbg:#14301c;--warn:#f0c674;--warnbg:#33280f;--card:#121c1b;--blue:#9cc3f5;--bluebg:#16243a}
*{box-sizing:border-box}html{scroll-behavior:smooth}body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.6 "Malgun Gothic","맑은 고딕",system-ui,sans-serif;word-break:keep-all;overflow-wrap:anywhere}
header,main,footer{max-width:1200px;margin:0 auto;padding:0 16px}header{padding-top:26px}
h1{font-size:25px;margin:0 0 4px}h2{font-size:19px;margin:34px 0 4px;padding-top:8px}h3{font-size:16px;margin:0 0 6px}.sub{color:var(--muted);margin:0 0 14px}
nav.jump{position:sticky;top:0;z-index:5;background:var(--bg);border-bottom:1px solid var(--line);padding:8px 0;margin-top:10px}
nav.jump div{max-width:1200px;margin:0 auto;padding:0 16px;display:flex;flex-wrap:wrap;gap:6px}
nav.jump a{font-size:13px;padding:4px 10px;border-radius:999px;background:var(--tint);color:var(--fg);text-decoration:none;white-space:nowrap}nav.jump a:hover{background:var(--head);color:var(--headfg)}
.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px;margin:10px 0}
.stat{background:var(--tint);border-radius:10px;padding:10px 14px}.stat b{display:block;font-size:21px;font-variant-numeric:tabular-nums;white-space:nowrap}td.cu{white-space:nowrap;min-width:110px}.stat span{color:var(--muted);font-size:12.5px}
.stat.ok b{color:var(--ok)}.stat.bad b{color:var(--bad)}
.lead{margin:6px 0 12px;color:var(--muted)}
.btns{display:flex;flex-wrap:wrap;gap:8px;margin:10px 0}.btns a{display:inline-block;padding:7px 14px;border-radius:8px;background:var(--head);color:var(--headfg);text-decoration:none;font-weight:600;font-size:14px}.btns a.ghost{background:transparent;color:var(--fg);border:1px solid var(--line);font-weight:400}
.wrap{overflow-x:auto;border:1px solid var(--line);border-radius:10px;margin:8px 0}
table{border-collapse:collapse;width:100%;font-size:13.5px}th{background:var(--head);color:var(--headfg);font-weight:600;padding:7px 9px;text-align:center;white-space:nowrap;position:sticky;top:0}
td{padding:6px 9px;border-top:1px solid var(--line);vertical-align:top}tbody tr:nth-child(even){background:var(--alt)}td.n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}td.c{text-align:center;white-space:nowrap}
tr.tot td{font-weight:700;background:var(--tint)}td.ok{color:var(--ok);font-weight:700}td.bad{color:var(--bad);font-weight:700}td.zero{color:var(--muted)}
td a{color:var(--blue)}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(330px,1fr));gap:12px;margin:10px 0}
.card{background:var(--card);border:1px solid var(--line);border-left:6px solid var(--head);border-radius:10px;padding:12px 14px}
.card.blue{border-left-color:#2f6fc0}.card.org{border-left-color:#d97b00}.card.grn{border-left-color:#2e8b3e}.card.gray{border-left-color:#888}
.card p{margin:4px 0}.card ul{margin:4px 0;padding-left:20px}.card li{margin:2px 0}
.easy{background:var(--warnbg);border-radius:6px;padding:5px 9px;margin-top:8px;font-size:14px}.easy b{color:var(--warn)}
.tag{display:inline-block;font-size:12px;padding:1px 8px;border-radius:999px;background:var(--bluebg);color:var(--blue);margin-right:6px;white-space:nowrap}
ol.steps{padding-left:22px}ol.steps li{margin:6px 0}code{background:var(--tint);border-radius:5px;padding:1px 6px;font-size:13px;font-family:Consolas,"Malgun Gothic",monospace}
.chk{list-style:none;padding:0;margin:0}.chk li{border:1px solid var(--line);border-radius:10px;padding:9px 12px;margin:8px 0;background:var(--card)}.chk li b{display:block}
.note{background:var(--tint);border-radius:8px;padding:8px 12px;margin:8px 0}.warnbox{background:var(--badbg);color:var(--bad);border-radius:8px;padding:8px 12px;margin:8px 0}
footer{color:var(--muted);font-size:12.5px;padding-top:24px;padding-bottom:40px}
@media print{nav.jump{display:none}.wrap{overflow:visible}th{position:static}}
'@

$sb = New-Object System.Text.StringBuilder
function W([string]$x) { [void]$sb.Append($x) }
$now = Get-Date -Format 'yyyy-MM-dd HH:mm'
W "<!doctype html><html lang=`"ko`"><head><meta charset=`"utf-8`"><meta name=`"viewport`" content=`"width=device-width,initial-scale=1`"><title>2026 월마감 정리</title><style>$css</style></head><body>"
W "<header><h1>2026년 월마감 정리 ($($first)~$($last)월)</h1><p class=`"sub`">MES 출고 + 회계 수출 파일 기준으로 정리한 결과와 정한 기준이에요 · 만든 때 $now · 숫자는 달별 결과 페이지에서 읽어 와요</p>"
W "<div class=`"btns`"><a href=`"index.html`">매출 마감 결과 (달별 표)</a>"; foreach ($m in $MLIST) { W "<a class=`"ghost`" href=`"$($m.Link)`">$($m.M)월 결과</a>" }; W "</div></header>"
W "<nav class=`"jump`" aria-label=`"바로가기`"><div><a href=`"#sum`">한눈에</a><a href=`"#month`">달별 매출</a><a href=`"#etc`">기타매출 나눔</a><a href=`"#err`">남은 에러</a><a href=`"#rule`">정한 기준</a><a href=`"#list`">정해 둔 목록</a><a href=`"#wait`">확인 기다리는 것</a><a href=`"#next`">다음에 할 것</a><a href=`"#how`">매달 하는 순서</a><a href=`"#where`">파일 위치</a></div></nav><main>"

# 한눈에
W "<h2 id=`"sum`">한눈에</h2><div class=`"stats`">"
W "<div class=`"stat`"><b>$(Won $totRep)</b><span>대표님 보고 매출 $($first)~$($last)월 (해외 제품 + 해외 기타 + 아트라스)</span></div>"
W "<div class=`"stat$(if ($chkN -and $okN -eq $chkN) { ' ok' } else { ' bad' })`"><b>$($okN) / $($chkN)달</b><span>회계 파일 당월과 1원까지 같은 달</span></div>"
W "<div class=`"stat`"><b>$(Won $totProd)</b><span>해외 제품매출</span></div>"
W "<div class=`"stat`"><b>$(Won $totEtc)</b><span>해외 기타매출 (관세 · 툴링 · PPAP · 선급 · 기타)</span></div>"
W "<div class=`"stat$(if ($totErr) { ' bad' } else { ' ok' })`"><b>$($totErr)건</b><span>남은 에러 (사람이 봐야 할 것)</span></div>"
W "<div class=`"stat`"><b>$($totFold)건</b><span>출고 1번 = 청구서 여러 장 (접어 둠)</span></div>"
W "<div class=`"stat`"><b>$($WAIT.Count)건</b><span>확인 기다리는 것</span></div></div>"
W "<p class=`"lead`">대표님께 올리는 매출은 <b>회계 파일 당월 합계(다음 달로 넘긴 회색 줄은 뺌)</b>와 같아야 해요. 도구 결과 = 해외매출(제품 + 기타매출) + 아트라스(국내매출로 잡음). 아래 표의 '차이'가 0이면 맞아요.</p>"
if ($WARN.Count) { W "<div class=`"warnbox`">$(Enc ($WARN -join ' / '))</div>" }

# 달별 매출
W "<h2 id=`"month`">달별 매출</h2><p class=`"lead`">달을 누르면 그 달 결과 페이지(MES 출고 · 해외매출 · 국내매출 · 이월 · 오류목록)가 열려요.</p><div class=`"wrap`"><table><thead><tr><th>달</th><th>대표님 보고 매출</th><th>회계 당월</th><th>차이</th><th>해외 제품매출</th><th>해외 기타매출</th><th>아트라스(국내)</th><th>국내 매출(일별마감)</th><th>국내 기타매출</th><th>장부 맞추기용</th><th>단가 소급</th><th>다음 달 이월</th><th>남은 에러</th><th>접어 둔 출고</th></tr></thead><tbody>"
$tA = [decimal]0; $tDom = [decimal]0; $tDomE = [decimal]0; $tBook = [decimal]0; $tRet = [decimal]0; $tCar = [decimal]0; $tAc = [decimal]0
foreach ($m in $MLIST) {
  $dc = if ($m.Diff -eq $null) { '<td class="c zero">확인 값 없음</td>' } elseif ([math]::Abs([double]$m.Diff) -lt 1) { '<td class="c ok">0 ✓</td>' } else { "<td class=`"n bad`">$(Won $m.Diff)</td>" }
  W "<tr><td class=`"c`"><a href=`"$($m.Link)`">$($m.M)월</a></td><td class=`"n`"><b>$(Won $m.Rep)</b></td><td class=`"n`">$(Won $m.Acct)</td>$dc<td class=`"n`">$(Won $m.Prod)</td><td class=`"n`">$(Won $m.EtcSum)</td><td class=`"n`">$(WonZ $m.Atl)</td><td class=`"n`">$(Won $m.Dom)</td><td class=`"n`">$(WonZ $m.DomE)</td><td class=`"n`">$(WonZ $m.Book)</td><td class=`"n`">$(WonZ $m.Retro)</td><td class=`"n`">$(WonZ $m.Carry)</td><td class=`"c$(if ($m.Err) { ' bad' } else { ' ok' })`">$($m.Err)</td><td class=`"c`">$(if ($m.Fold) { $m.Fold } else { '' })</td></tr>"
  $tDom += $m.Dom; $tDomE += $m.DomE; $tBook += $m.Book; $tRet += $m.Retro; $tCar += $m.Carry; if ($m.Acct -ne $null) { $tAc += $m.Acct }
}
W "<tr class=`"tot`"><td class=`"c`">합계</td><td class=`"n`">$(Won $totRep)</td><td class=`"n`">$(Won $tAc)</td><td class=`"c`">$(if ($chkN -and $okN -eq $chkN) { '0 ✓' } else { '' })</td><td class=`"n`">$(Won $totProd)</td><td class=`"n`">$(Won $totEtc)</td><td class=`"n`">$(Won $totAtl)</td><td class=`"n`">$(Won $tDom)</td><td class=`"n`">$(WonZ $tDomE)</td><td class=`"n`">$(WonZ $tBook)</td><td class=`"n`">$(WonZ $tRet)</td><td class=`"n`">$(WonZ $tCar)</td><td class=`"c`">$totErr</td><td class=`"c`">$totFold</td></tr></tbody></table></div>"
W "<p class=`"lead`">국내 매출(일별마감)은 아트라스를 뺀 국내 고객사 합계예요. 국내 기타매출 = 물건 출고가 아닌 매출(금형·목형, 샘플·개발품, 단가 소급, 반품·불량환입, 수정품, 선급금, 세금계산서에만 있는 스크랩·외주가공비 등) — 스크랩처럼 세금계산서에만 있는 것은 국내 매출(일별마감)에는 안 들어 있어요. 장부 맞추기용 = 출고·세금계산서 없이 장부에만 있는 금액(1월 STX 작년 수정분). 다음 달 이월은 이번 달 출고인데 다음 달 매출로 넘긴 금액이에요(이번 달 매출에는 안 들어감).</p>"

# 기타매출 나눔
W "<h2 id=`"etc`">해외 기타매출 나눔</h2><p class=`"lead`">물건 출고가 아니라 돈만 청구한 줄(관세 · 툴링비 등)과 MES에 없는 샘플이에요. MES와 짝짓지 않고 회계 금액 그대로 매출에 넣어요.</p><div class=`"wrap`"><table><thead><tr><th>달</th>"
foreach ($k in $KIND) { W "<th>$(Enc $k)</th>" }; W "<th>기타매출 합계</th></tr></thead><tbody>"
$kt = @{}; foreach ($k in $KIND) { $kt[$k] = [decimal]0 }
foreach ($m in $MLIST) { W "<tr><td class=`"c`"><a href=`"$($m.Link)`">$($m.M)월</a></td>"; foreach ($k in $KIND) { $x = $m.Etc[$k]; if ($x -eq $null) { $x = [decimal]0 }; $kt[$k] += $x; $cl = if ($k -eq '기타(종류 확인)' -and $x -ne 0) { 'n bad' } else { 'n' }; W "<td class=`"$cl`">$(WonZ $x)</td>" }; W "<td class=`"n`"><b>$(Won $m.EtcSum)</b></td></tr>" }
W "<tr class=`"tot`"><td class=`"c`">합계</td>"; foreach ($k in $KIND) { W "<td class=`"n`">$(WonZ $kt[$k])</td>" }; W "<td class=`"n`">$(Won $totEtc)</td></tr></tbody></table></div>"
W "<p class=`"lead`">'기타(종류 확인)'에 금액이 생기면 도구가 종류를 못 정한 줄이에요 → 결과 페이지 해외매출 표 '매출 종류' 칸에서 찾아 종류를 정해 주세요(기타매출_지정.csv에 한 줄 넣으면 다음 반영 때 적용).</p>"

# 남은 에러
W "<h2 id=`"err`">남은 에러 ($($totErr)건)</h2>"
if ($ERRS.Count) {
  W "<p class=`"lead`">사람이 확인해야 하는 것만 모았어요(참고 · 이월은 정상이라 뺌). 달을 누르면 그 달 오류목록이 열려요.</p><div class=`"wrap`"><table><thead><tr><th>달</th><th>인보이스/Lot</th><th>고객사</th><th>무엇이</th><th>왜 (도구가 적은 사유)</th></tr></thead><tbody>"
  foreach ($x in $ERRS) { W "<tr><td class=`"c`"><a href=`"$(Href "$($x.YM)/ekfmsrj.html")`">$($x.M)월</a></td><td class=`"c`">$(Enc $x.Lot)</td><td class=`"cu`">$(Enc $x.Cu)</td><td class=`"c`">$(Enc $x.It)</td><td>$(Enc $x.Why)</td></tr>" }
  W "</tbody></table></div>"
} else { W "<p class=`"note`">남은 에러가 없어요.</p>" }

# 정한 기준
W @'
<h2 id="rule">정한 기준</h2><p class="lead">지금까지 정한 것이에요. 도구가 이대로 나눠요. 바꾸고 싶으면 '정해 둔 목록'의 파일이나 도구를 고쳐요.</p>
<div class="cards">
<div class="card grn"><h3>1. 정답은 MES + 회계 파일</h3><p>장부(계정별원장)가 아니라 <b>MES 출고</b>와 <b>최신 회계 수출 파일</b>로 판단해요.</p><ul><li>MES: 출고 1번이 매출 1번인지(빠짐 · 두 번 세기)</li><li>회계 파일: 해외 매출 달과 금액</li></ul><div class="easy"><b>쉽게 말하면</b> 물건이 나갔는지는 MES, 얼마에 언제 팔았는지는 회계 파일을 믿어요.</div></div>
<div class="card grn"><h3>2. 대표님 보고 매출 = 회계 당월</h3><p>해외매출(제품 + 기타매출) + 아트라스 = 회계 파일 당월 합계예요.</p><ul><li><b>회색 줄</b>은 다음 달 매출 → 이번 달에서 빼요. 당월 칸이 채워져 있어도 색으로 걸러요(4월 · 5월 파일).</li><li><b>녹색 줄</b>은 지난달 출고분 → 이번 달 매출이에요.</li></ul><div class="easy"><b>쉽게 말하면</b> 회계 파일에서 회색 줄만 빼고 더하면 대표님께 올릴 숫자예요. 두 번 세지 않아요.</div></div>
<div class="card blue"><h3>3. 기타매출 나누는 법 (해외)</h3><p>위에서부터 먼저 맞는 것으로 정해요.</p><ul>
<li>'관세' 글자 → <b>관세</b> (MES에 없음)</li>
<li>선급 · ABS · CCS → <b>선급검사비</b></li>
<li>PPAP · SAMPLE · 샘플 · 개발 → <b>PPAP·샘플·개발품</b></li>
<li>툴링 · 금형 · 목형 · 패턴 · 중자, 또는 번호 끝이 T · TA인데 <b>면장 없음</b> → <b>금형·목형·툴링·패턴</b></li>
<li>'툴링비'라고 적혔는데 <b>면장 있음</b> → <b>기타</b></li>
<li>면장은 있는데 MES 출고가 없는 샘플 · 상품 판매 → <b>기타</b> (기타매출_지정.csv)</li>
<li>면장 있고 MES 출고와 짝 있음 → <b>제품매출</b></li>
<li>어디에도 안 맞음 → <b>기타(종류 확인)</b> → 사람이 정함</li></ul>
<div class="easy"><b>쉽게 말하면</b> 면장이 있으면 물건이 나간 것, 없으면 돈만 청구한 것(툴링)이에요. 종류 이름은 그쪽 통합 파일과 같게 했어요.</div></div>
<div class="card blue"><h3>4. 출고 1번 = 청구서 여러 장 → 접어 두기</h3><p>MES 출고Lot에 <code>DSM2605-AL1TA 4개, DSM2605-AL2TA 6개 …</code>처럼 여러 번호가 적혀 있으면 청구서마다 줄을 나눠요. 수량 · 금액만 나누고 단가는 그대로예요.</p><ul><li>엑셀: 첫 줄만 보이고, 왼쪽 <b>+</b>를 누르면 나머지가 펼쳐져요. 번호(NO)는 28-1, 28-2 …</li><li>결과 페이지: MES 표에서 <b>▶ 청구서 N장</b>을 누르면 펼쳐져요.</li><li>번호표 수량 합이 출고수량과 안 맞으면 나누지 않고 알려 줘요 → 출고나눔_지정.csv에 맞는 나눔을 적어요.</li></ul><div class="easy"><b>쉽게 말하면</b> MES와 줄 수는 같게 두고, 필요할 때만 펼쳐서 청구서별로 봐요.</div></div>
<div class="card blue"><h3>5. 작년 출고 → 올해 매출은 정상</h3><p>작년에 출고했는데 올해 청구한 건 정상이에요. 국내매출 표 설명 칸에 <b>몇 월 며칠 출고분</b>인지 적어요. 원본 자료는 건드리지 않아요.</p>
'@
W "<ul><li>목록: 작년출고_올해매출.csv $($prevY.Count)줄 $(Won $prevSum)원</li><li>그중 두 달 넘게 지난 출고 $($prevOld.Count)줄 (현대로템 철차 · 브이텍스 · STX · 아트라스)</li></ul><div class=`"easy`"><b>쉽게 말하면</b> '왜 작년 물건이 올해 매출이지?' 하면 이 목록을 보면 돼요.</div></div>"
W @'
<div class="card org"><h3>6. 아트라스 = 국내매출</h3><p>아트라스콥코는 MES로는 해외 출고지만 <b>전자세금계산서</b>로 거래해요 → 국내매출 표 'ATLAS KOREA (국·해외)'에 회계 금액으로 넣어요.</p><ul><li>면장 칸에 '전자세금계산서'를 안 적은 달(1~5월)도 번호가 DSM○○○○-AT○○이면 잡아요.</li><li>파일마다 이름 오타(ATRAS · ATLASC · 아틀라스)가 있어서 이름이 아니라 번호로 찾아요.</li></ul></div>
<div class="card org"><h3>7. 신코 · 코마츠</h3><p>부서는 <b>국내영업</b>이에요. 자료는 지금처럼 <b>해외 회계 파일</b>에서 가져와요(해외 마감이 빨라서 먼저 마감을 잡을 수 있어요). 해외매출 표 맨 끝 <b>담당 부서</b> 칸에 '국내영업'으로 적어요(12월 7일).</p></div>
<div class="card org"><h3>8. 국내 기타매출 · 장부 맞추기용 (12월 7일)</h3><p>국내매출 표 맨 끝에 <b>제품매출 · 기타매출 · 장부 맞추기용 · 기타매출 내용</b> 칸이 있어요. 제품매출 + 기타매출 = 그 달 매출이에요.</p><ul><li>일별마감 줄의 글자로 나눠요: 소급 → <b>단가 소급</b> / 개발 · 샘플 · PPAP → <b>PPAP·샘플·개발품</b> / 금형 · 목형 · 패턴 → <b>금형·목형·툴링·패턴</b> / 수정품 / 선급금 / 마이너스 줄 → <b>반품·불량환입</b></li><li>'기타매출 내용' 칸에 <b>일별마감 몇 행</b>인지, 품명 · 금액을 적어요(단가 소급도 여기서 줄을 찾아요).</li><li>세금계산서에만 있는 스크랩(신우텍 고철 · AL재) · 외주가공비 → 표 맨 아래 하늘색 줄</li><li>아트라스 1월 선급검사비 1,700,691원 → 아트라스 줄 기타매출</li><li>9월 알멕 외주가공비 → 기타매출 (확인완료.csv 사유에 외주가공비)</li><li>6월 명화 수정품 24,967,800원 · 6월 LS 불량환입 -2,166,183원 → 6월 기타매출 (국내기타_지정.csv)</li><li>STX 420,000,000원 → 1월 <b>장부 맞추기용</b> '작년 수정분' (매출 · 세금계산서 비교에는 안 넣음)</li></ul><div class="easy"><b>쉽게 말하면</b> 국내 매출 합계는 그대로고, "물건 판 돈"과 "그 밖의 돈"이 칸으로 나뉘어 보여요.</div></div>
<div class="card org"><h3>12. 세금계산서 한 장을 나눠 가진 거래처 (12월 7일)</h3><p>현대로템 철차 · 방산처럼 세금계산서 한 장에 두 곳 물건이 같이 들어가면, 한쪽은 "세금계산서 없음", 다른 쪽은 "세금계산서가 더 큼"으로 보였어요. 이제 <b>합쳐서</b> 비교해요.</p><ul><li>합치면 같음 → 각 줄 차이는 연한 노랑 + 참고</li><li>합쳐도 다름 → 에러 1줄 (예: 현대로템 4 · 5 · 6월)</li></ul></div>
<div class="card gray"><h3>9. 그쪽 통합 파일과 다른 28줄 (참고)</h3><p>금액은 모두 같고 번호 표기만 달랐어요. 정한 것:</p><ul><li>코마츠 번호 연도 → 그쪽 파일이 틀림</li><li>Allison 2줄 → 내 파일이 맞음</li><li>EMERSON EM09T / EM01T → 금액 · 달러 같음, 번호 확인 중</li><li>신코 · Mercury China · 아트라스 → 맞음(패스)</li></ul></div>
<div class="card gray"><h3>10. MES 받는 법</h3><p>MES <b>전체출고현황</b>에서 <b>한 달씩 1일~말일</b>로 받아요. 길게 넣으면 최근 30일만 나와요. 첫 출고일이 4일 이후면 도구가 멈추고 다시 받으라고 해요(8월은 정말 8/7부터라 예외).</p></div>
<div class="card org"><h3>11. MES 칸 색 · 판정 (12월 4일)</h3><p>예전에는 회계와 조금만 달라도 빨갛게 칠해서 정상인 칸도 다 빨갰어요. 이제 3가지 색으로 나눠요.</p><ul><li><b>빨강 = 에러</b> → 고칠 것 (오류목록 '에러'와 같음)</li><li><b>주황 = 확인</b> → 사람이 한 번 볼 것 (사유를 못 정한 것, MES 라인구분이 이상한 것)</li><li><b>연한 회색 = 정상</b> → 회계와 다르지만 이유가 있음 (이월 · MES 내부 환율 · BL 미확정 · 원화 거래 · 라인 나눔 차액 · 확인완료.csv에 정한 것)</li><li>MES 표 맨 앞(엑셀은 맨 끝) <b>판정 · 이유</b> 칸으로 골라 볼 수 있어요.</li><li><b>회계 환율 ≠ 매매기준율</b>이면 회계 파일 환율을 따라요(정상). 예: 8월 Mercury DSM2608-08 1,441.1원.</li></ul><div class="easy"><b>쉽게 말하면</b> 빨강이 보이면 진짜 고칠 것, 주황은 한 번 볼 것, 회색은 이유 있는 정상이에요. 반영할 때 자동으로 칠해요.</div></div>
</div>
'@

# 정해 둔 목록
W "<h2 id=`"list`">정해 둔 목록 (사람이 고치는 파일)</h2><p class=`"lead`">C:\ai\매월 매출마감 자료만들기 폴더의 CSV 파일이에요. 엑셀로 열어 한 줄 넣고 저장하면 다음 반영 때 적용돼요.</p>"
W "<div class=`"cards`"><div class=`"card blue`"><h3>기타매출_지정.csv ($($etcFix.Count)줄)</h3><p>도구 규칙으로 못 정하는 회계 줄의 종류를 정해요.</p><div class=`"wrap`"><table><thead><tr><th>인보이스</th><th>종류</th><th>사유</th></tr></thead><tbody>"
foreach ($x in $etcFix) { W "<tr><td class=`"c`">$(Enc $x.인보이스)</td><td class=`"c`">$(Enc $x.종류)</td><td>$(Enc $x.사유)</td></tr>" }
W "</tbody></table></div></div><div class=`"card blue`"><h3>출고나눔_지정.csv ($($splitFix.Count)줄)</h3><p>MES 번호표가 출고수량과 안 맞을 때 맞는 나눔을 적어요.</p><div class=`"wrap`"><table><thead><tr><th>출고일</th><th>품번</th><th>나눔</th><th>사유</th></tr></thead><tbody>"
foreach ($x in $splitFix) { W "<tr><td class=`"c`">$(Enc $x.출고일)</td><td class=`"c`">$(Enc $x.품번)</td><td>$(Enc $x.나눔)</td><td>$(Enc $x.사유)</td></tr>" }
W "</tbody></table></div></div><div class=`"card gray`"><h3>그 밖의 목록</h3><ul><li><b>회계당월_확인.csv</b> — 달마다 회계 파일 당월 합계(회색 뺌). 이 페이지의 '차이' 확인에 써요. 새 달이면 한 줄 넣어요.</li><li><b>작년출고_올해매출.csv</b> — 작년 출고 → 올해 매출 목록($($prevY.Count)줄)</li><li>달 폴더의 <b>확인완료.csv</b> — 사람이 확인해서 정상으로 둔 것 (거래처,항목,사유,확인일)<br>· 항목 'MES 출고 없음': MES 없이 나간 매출(알멕 외주가공비 · 금형비 등)<br>· 항목 '해외 다음 달 매출' / '해외 지난달 매출' (거래처 칸 = 출고Lot 번호): 이번 달 회계에 없는 MES 출고의 매출 달을 정함 (1월 Bergen R02 · R03 = 2월, 7월 DSM2606-AL03 48개 = 6월)</li></ul></div></div>"

# 확인 기다리는 것
W "<h2 id=`"wait`">확인 기다리는 것 ($($WAIT.Count)건)</h2><p class=`"lead`">답이 오면 알려 주세요. 대부분 목록 파일 한 줄만 고치면 돼요.</p><ul class=`"chk`">"
foreach ($x in $WAIT) { W "<li><b><span class=`"tag`">$(Enc $x[0])</span>$(Enc $x[1])</b>$(Enc $x[2])</li>" }
W "</ul>"
# 다음에 할 것
W "<h2 id=`"next`">다음에 할 것 (도구)</h2><ul class=`"chk`">"
foreach ($x in $NEXT) { W "<li><b>$(Enc $x[0])</b>$(Enc $x[1])</li>" }
W "</ul>"

# 매달 하는 순서
W @'
<h2 id="how">매달 하는 순서</h2>
<div class="cards"><div class="card grn"><h3>1. 자료 넣기 — C:\ai\국내 해외 노빅스개발\YYYYMM\</h3><ul>
<li><b>mesN월.xls</b> — MES 전체출고현황 (한 달, 1일~말일, 받은 그대로)</li>
<li><b>회계 2026년 수출 (2026.MM).xlsx</b> — 회계 파일 (기준)</li>
<li><b>N월라인.xlsx</b> · <b>N월마감.xlsx</b> — 해외영업 마감 자료</li>
<li><b>N월신코_지출품의서 마감.xlsx</b> · <b>N월코마츠_…</b> — 신코 · 코마츠</li>
<li><b>2026년 일별마감list.xlsx</b> — 국내 (YYMM 시트)</li>
<li>아마란스 세금계산서 <b>taxData</b> 엑셀 — 국내 계산서 대조</li></ul></div>
<div class="card grn"><h3>2. 도구 실행 (PowerShell, 엑셀에서 mes 파일은 닫고)</h3><ol class="steps">
<li><code>&amp; "C:\ai\도구\월마감_준비.ps1" -YM YYYYMM</code><br>MES 원본 → 그 달 출고만, 환율 · 달러 · 면장 · 라인 6칸, 출고 나눔</li>
<li><code>&amp; "C:\ai\도구\월마감_반영.ps1" -YM YYYYMM</code><br>해외매출 · 국내매출 · 이월 · 오류목록 (여러 번 해도 됨, 체크 · 금액 수정은 남음)</li>
<li><code>&amp; "C:\ai\도구\월마감_HTML.ps1" -YM YYYYMM</code> → 결과 페이지 ekfmsrj.html</li>
<li><code>&amp; "C:\ai\도구\제출본_만들기.ps1" -YM YYYYMM</code> → 제출본\ , <code>제출전_점검.ps1</code>로 점검</li>
<li><code>&amp; "C:\ai\도구\월마감_모아보기.ps1"</code> · <code>&amp; "C:\ai\도구\월마감_정리.ps1"</code> → 매출 마감 결과 · 이 페이지</li></ol></div>
<div class="card org"><h3>3. 결과 보기</h3><ul><li>이 페이지에서 <b>차이 0</b>인지, <b>남은 에러</b>가 무엇인지 봐요.</li><li>에러는 달 결과 페이지 '오류목록'에서 사유를 보고 고쳐요(MES 번호 · 회계 줄).</li><li>'기타(종류 확인)'에 금액이 있으면 기타매출_지정.csv에 종류를 적어요.</li><li>GitHub에는 10분마다 자동으로 올라가요.</li></ul><div class="easy"><b>주의</b> 준비를 다시 하려면 <code>-Force</code> (지금 파일은 백업\에 남아요). 스크립트는 UTF-8(BOM)로 저장해야 한글이 안 깨져요.</div></div></div>
<h2 id="where">파일 위치</h2><div class="wrap"><table><thead><tr><th>무엇</th><th>어디</th></tr></thead><tbody>
<tr><td>달별 자료 · 결과</td><td><code>C:\ai\국내 해외 노빅스개발\YYYYMM\</code> (결과: mesN월.xls, ekfmsrj.html, 제출본\, 백업\)</td></tr>
<tr><td>매출 마감 결과 · 이 페이지</td><td><code>C:\ai\국내 해외 노빅스개발\index.html</code> · <code>C:\ai\국내 해외 노빅스개발\정리.html</code></td></tr>
<tr><td>도구</td><td><code>C:\ai\도구\</code> (월마감_준비 · 반영 · HTML · 제출본_만들기 · 제출전_점검 · 모아보기 · 정리, 사용법.txt)</td></tr>
<tr><td>정해 둔 목록</td><td><code>C:\ai\매월 매출마감 자료만들기\목록_참고\</code> (기타매출_지정 · 출고나눔_지정 · 회계당월_확인 · 작년출고_올해매출 .csv)</td></tr>
<tr><td>그쪽 통합 파일 · 대조</td><td><code>C:\ai\매월 매출마감 자료만들기\목록_참고\국내·해외영업 MES매칭 통합(2026-01~10).xlsx</code> · 대조 도구 <code>C:\ai\도구\MES매칭대조\</code></td></tr>
<tr><td>새로 받은 MES (11/30)</td><td><code>C:\ai\국내 해외 노빅스개발\MES_재다운로드\</code> (예전 MES는 각 달 백업\mesN월_MES원본_…_예전MES.xls)</td></tr>
</tbody></table></div>
'@
W "</main><footer>월마감_정리.ps1이 만든 페이지예요 · 숫자는 달별 결과 페이지(ekfmsrj.html)에서 읽음 · 정한 것 · 확인할 것 글은 도구 안에서 고쳐요 · $now</footer></body></html>"

[IO.File]::WriteAllText($Out, $sb.ToString(), (New-Object Text.UTF8Encoding $false))
"정리 페이지: $Out ($($MLIST.Count)달, 대표 보고 매출 $(Won $totRep)원, 회계와 같은 달 $okN/$chkN, 남은 에러 $($totErr)건, 접어 둔 출고 $($totFold)건)"
if ($WARN.Count) { "주의: " + ($WARN -join ' / ') }
