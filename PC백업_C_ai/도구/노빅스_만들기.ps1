# 노빅스.html 만들기 — 재무팀-노빅스 매출 마감 (누구나 쓰기 쉽게, 2026-12-14 사용자 요청)
#   읽는 것: 달마다 C:\ai\국내 해외 노빅스개발\YYYYMM\MES_영업_대조.json (MES_영업자료_1대1.ps1 -Json 으로 만듦)
#            + 모아보기 index.html 의 '월별 요약' 표(해외매출·국내매출·남은 에러)
#   결과: C:\ai\국내 해외 노빅스개발\노빅스.html (파일 하나, 인터넷 없어도 열림)
#   새 달: ① MES_영업자료_1대1.ps1 -YM YYYYMM -Json ... ② 월마감_모아보기.ps1 ③ 이 도구  (또는 노빅스_전체.ps1)
param([string]$Root = 'C:\ai\국내 해외 노빅스개발', [string]$Out = '')
$ErrorActionPreference = 'Stop'
if (-not $Out) { $Out = Join-Path $Root '노빅스.html' }
function Txt([string]$s) { ([System.Net.WebUtility]::HtmlDecode(($s -replace '<[^>]+>', ' ')) -replace '\s+', ' ').Trim() }

# 1) 달별 MES↔영업 대조 결과
$months = @()
foreach ($d in @(Get-ChildItem -LiteralPath $Root -Directory | ? { $_.Name -match '^\d{6}$' } | sort Name)) {
  $jf = Join-Path $d.FullName 'MES_영업_대조.json'
  if (Test-Path -LiteralPath $jf) { $months += , ([IO.File]::ReadAllText($jf, [Text.Encoding]::UTF8)) }
}
if (-not $months.Count) { throw "MES_영업_대조.json 이 있는 달이 없음" }

# 2) 모아보기 월별 요약 (해외매출·국내매출·에러)
$summ = @()
$idx = Join-Path $Root 'index.html'
if (Test-Path -LiteralPath $idx) {
  $h = [IO.File]::ReadAllText($idx, [Text.Encoding]::UTF8)
  $sec = [regex]::Match($h, '<section class="sheet" id="s-month"[\s\S]*?</section>').Value
  $heads = @([regex]::Matches([regex]::Match($sec, '<thead>[\s\S]*?</thead>').Value, '<th[^>]*>([\s\S]*?)</th>') | % { Txt $_.Groups[1].Value })
  foreach ($tr in [regex]::Matches([regex]::Match($sec, '<tbody>([\s\S]*?)</tbody>').Groups[1].Value, '<tr([^>]*)>([\s\S]*?)</tr>')) {
    $cells = @([regex]::Matches($tr.Groups[2].Value, '<td[^>]*>([\s\S]*?)</td>') | % { Txt $_.Groups[1].Value }); $ym0 = [regex]::Match($tr.Groups[1].Value, 'data-m="(\d{6})"').Groups[1].Value   # 달 = 줄의 data-m(YYYYMM), 2027년~ 해가 섞여도 맞게
    if (-not $cells.Count -or -not $ym0) { continue }
    $o = [ordered]@{ m = [int]$ym0 % 100; ym = [int]$ym0 }
    for ($i = 0; $i -lt $heads.Count -and $i -lt $cells.Count; $i++) { $o[$heads[$i]] = $cells[$i] }
    $summ += , $o
  }
}
# 3) 모아보기 국내매출과 맞추기: 아트라스(국·해외, 회계 원화로 국내매출에 넣음, 영업 일별마감에는 없음)
$adjMap = @{}
if (Test-Path -LiteralPath $idx) {
  $secD = [regex]::Match($h, '<section class="sheet" id="as-dom"[\s\S]*?</section>').Value
  foreach ($tr in [regex]::Matches($secD, '<tr([^>]*)>([\s\S]*?)</tr>')) {
    $c = @([regex]::Matches($tr.Groups[2].Value, '<td[^>]*>([\s\S]*?)</td>') | % { Txt $_.Groups[1].Value }); $ym0 = [regex]::Match($tr.Groups[1].Value, 'data-m="(\d{6})"').Groups[1].Value
    if ($c.Count -gt 12 -and $ym0 -and $c[1] -match 'ATLAS|아트라스') { $mk = $ym0; $v0 = $c[12] -replace '[^\d\-]', ''; if (-not $adjMap[$mk]) { $adjMap[$mk] = @() }; if ($v0) { $adjMap[$mk] += , ([ordered]@{ cust = $c[1]; a = [double]$v0; why = '아트라스콥코: MES는 해외 출고지만 세금계산서로 거래 → 매출 마감은 회계 원화를 국내매출에 넣음 (영업 일별마감에는 없음)' }) } }
  }
}
# (6월 엘에스엠트론 불량환입 -2,166,183은 일별마감 478행 소계 안에 있어 대조 쪽에서 이미 매출 차감으로 셈 → 따로 더하지 않음)
$adjJson = if ($adjMap.Count) { $adjMap | ConvertTo-Json -Depth 5 -Compress } else { '{}' }
$adjJson = $adjJson.Replace('</', '<\/')
# 4) 아마란스 매출 대조 (아마란스_매출대조.ps1 결과: 달마다 국내·해외 매출이 아마란스와 1원까지 맞는지 + 이유)
$amrF = Join-Path $Root '아마란스_매출대조.json'
# 5) 사람이 체크한 것 (작업표 '체크 저장' 파일 → 국내 해외 노빅스개발\노빅스_체크\*.json, 같은 줄은 가장 나중에 체크한 것)
$chkMap = [ordered]@{}; $chkDir = Join-Path $Root '노빅스_체크'
if (Test-Path -LiteralPath $chkDir) {
  foreach ($cf in @(Get-ChildItem -LiteralPath $chkDir -File -Filter '*.json' | sort Name)) {
    $cj = [IO.File]::ReadAllText($cf.FullName, [Text.Encoding]::UTF8) | ConvertFrom-Json
    foreach ($it in @($cj.items)) { if (-not "$($it.when)") { continue }; $old = $chkMap[$it.key]; if (-not $old -or "$($it.when)" -ge "$($old.when)") { $chkMap[$it.key] = [ordered]@{ m = $it.m; nu = $(if ($null -eq $it.nu -or "$($it.nu)" -eq '') { '' } else { [double]$it.nu }); memo = "$($it.memo)"; who = "$($it.who)"; when = "$($it.when)"; file = $cf.Name } } }   # 손대지 않은 줄(언제 칸 빈 것)은 건너뜀
  }
}
# 6) MES 탭 (2026-12-14 사용자): 달별 결과 페이지(YYYYMM\ekfmsrj.html)의 'MES 출고 데이터' 표를 그대로 읽어 1~N월 MES 줄 전부 → 수량·단가·네모 칸(불량·이월·반품·관세·툴링비·변경 완료)·메모를 고칠 수 있게
Add-Type -AssemblyName System.Web
function Jq([string]$s) { [System.Web.HttpUtility]::JavaScriptStringEncode($s, $true) }
function Jn($s) { $v = "$s" -replace '[,\s원]', ''; if ($v -match '^-?\d+(\.\d+)?$') { $v } else { 'null' } }
# MES 원본 글자 되살리기 (2026-12-23): 월마감이 MES 원본(HTML 형식 .xls)을 엑셀로 열 때 엑셀이 글자를 숫자·날짜로 바꿈
#   품번 앞 0이 빠짐(052982 → 52982), 날짜처럼 생긴 메모·출고Lot이 엑셀 날짜 숫자로 바뀜(6/26 → 46199)
#   → 달 폴더 백업\mesN월_MES원본.xls(MES에서 받은 그대로)를 NO로 찾아, 꼭 이 두 모양일 때만 원본 글자로 (사람이 일부러 고친 것은 그대로)
function Get-MesRawText([string]$dir) {
  $map = @{}; $mon = [int]((Split-Path $dir -Leaf).Substring(4, 2)); $rf = Join-Path $dir "백업\mes$($mon)월_MES원본.xls"
  if (-not (Test-Path -LiteralPath $rf)) { return $map }
  $fs = New-Object IO.FileStream($rf, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite); try { $rt = (New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8, $true)).ReadToEnd() } finally { $fs.Dispose() }
  $hx = $null
  foreach ($mt in [regex]::Matches($rt, '<tr[^>]*>([\s\S]*?)</tr>', 'IgnoreCase')) {
    $cl = @([regex]::Matches($mt.Groups[1].Value, '<t[hd][^>]*>([\s\S]*?)</t[hd]>', 'IgnoreCase') | ForEach-Object { [Net.WebUtility]::HtmlDecode(($_.Groups[1].Value -replace '<[^>]+>', '')).Replace([string][char]0xA0, ' ').Trim() })
    if ($null -eq $hx) { if ($cl -contains 'NO' -and $cl -contains '품번') { $hx = @{}; for ($i = 0; $i -lt $cl.Count; $i++) { if (-not $hx.ContainsKey($cl[$i])) { $hx[$cl[$i]] = $i } } }; continue }
    $rno = $cl[$hx['NO']]; if ($rno -notmatch '^\d+$') { continue }
    $one = @{}; foreach ($kk in '품번', '메모', '출고Lot') { $one[$kk] = $(if ($hx.ContainsKey($kk) -and $hx[$kk] -lt $cl.Count) { $cl[$hx[$kk]] } else { $null }) }
    $map[$rno] = $one
  }
  $map
}
$restN = @{ '품번' = 0; '메모' = 0; '출고Lot' = 0 }
function Restore-MesText([string]$kind, [string]$v, $rawV) {
  if ($null -eq $rawV -or $v -eq $rawV) { return $v }
  if ($kind -eq '품번') { if ($rawV -match '^0+\d+$' -and $v -eq $rawV.TrimStart('0')) { $script:restN[$kind]++; return $rawV }; return $v }
  if ($v -match '^\d{5}$' -and [int]$v -ge 40000 -and [int]$v -le 60000) { $dt = [DateTime]::FromOADate([double]$v); $ic = [Globalization.CultureInfo]::InvariantCulture; foreach ($fm in 'M/d', 'MM/dd', 'M-d', 'MM-dd', 'M.d', 'yyyy-MM-dd', 'yyyy/MM/dd', 'yyyy.MM.dd', 'M/d/yyyy') { if ($rawV -eq $dt.ToString($fm, $ic)) { $script:restN[$kind]++; return $rawV } } }
  $v
}
$mesParts = New-Object System.Collections.Generic.List[string]; $mesCnt = 0
foreach ($d in @(Get-ChildItem -LiteralPath $Root -Directory | ? { $_.Name -match '^\d{6}$' } | sort Name)) {
  $ef = Join-Path $d.FullName 'ekfmsrj.html'; if (-not (Test-Path -LiteralPath $ef)) { continue }
  $tbl = [regex]::Match([IO.File]::ReadAllText($ef, [Text.Encoding]::UTF8), '<table id="t-mes">[\s\S]*?</table>').Value; if (-not $tbl) { continue }
  $hd = @([regex]::Matches([regex]::Match($tbl, '<thead>[\s\S]*?</thead>').Value, '<th[^>]*>([\s\S]*?)</th>') | % { Txt $_.Groups[1].Value })
  $ix = @{}; for ($i = 0; $i -lt $hd.Count; $i++) { $k0 = ($hd[$i] -replace '\s*\(.*$', '').Trim(); if (-not $ix.ContainsKey($k0)) { $ix[$k0] = $i } }
  foreach ($need in 'NO', '출고일', '구분', '고객사', '품명', '품번', '출고수량', '단가', '금액', '출고Lot', '불량', '이월', '반품', '관세', '툴링비') { if (-not $ix.ContainsKey($need)) { throw "$($d.Name) MES 표에 '$need' 칸이 없음" } }
  $rawT = Get-MesRawText $d.FullName   # MES 원본 글자 (2026-12-23)
  foreach ($tr in [regex]::Matches($tbl, '<tr data-tags="[^"]*"[^>]*>([\s\S]*?)</tr>')) {
    $raw = @([regex]::Matches($tr.Groups[1].Value, '<td[^>]*>([\s\S]*?)</td>') | % { $_.Groups[1].Value })
    if ($raw.Count -lt $hd.Count) { continue }
    $no = Txt $raw[$ix['NO']]; if ($no -notmatch '^\d+(-\d+)?$') { continue }   # 나눠진 줄 = 29-1, 29-2 …
    $fl = 0; $bit = 1; foreach ($k1 in '불량', '이월', '반품', '관세', '툴링비') { if ($raw[$ix[$k1]] -match '\bchecked\b') { $fl += $bit }; $bit *= 2 }
    $g = { param($k2) if ($ix.ContainsKey($k2)) { Txt $raw[$ix[$k2]] } else { '' } }; $rr = $rawT[($no -replace '-\d+$', '')]
    $mesParts.Add('[' + (@($d.Name, (Jq $no), (Jq (& $g '출고일')), (Jq (& $g '구분')), (Jq (& $g '고객사')), (Jq (& $g '품명')), (Jq (Restore-MesText '품번' (& $g '품번') $(if ($rr) { $rr['품번'] }))), (Jq (& $g '라인구분')), (Jq (& $g '가공구분')), (Jn (& $g '출고수량')), (Jn (& $g '단가')), (Jn (& $g '금액')), (Jq (Restore-MesText '출고Lot' (& $g '출고Lot') $(if ($rr) { $rr['출고Lot'] }))), $fl, (Jq (& $g '판정')), (Jq (Restore-MesText '메모' (& $g '메모') $(if ($rr) { $rr['메모'] }))), (Jq (& $g '담당자')), (Jq (& $g '품목구분')), (Jq (& $g 'BL날짜')), (Jn (& $g '사형')), (Jn (& $g '자동')), (Jn (& $g '금형 주조')), (Jn (& $g '가공1')), (Jn (& $g '가공2')), (Jn (& $g '가공3')), (Jn (& $g '주조비')), (Jn (& $g '가공비'))) -join ',') + ']')
    $mesCnt++
  }
}
$mesJson = ('[' + ($mesParts -join ",`n") + ']').Replace('</', '<\/')
"MES 원본 글자 되살림: 품번 $($restN['품번']) · 메모 $($restN['메모']) · 출고Lot $($restN['출고Lot'])"
# 7) 해외 대조 (2026-12-18 사용자: 'MES와 매출 대조'를 국내·해외로 나눔) — 달별 결과 페이지의 '해외매출' 표(인보이스별 회계 ↔ MES)와 '이월매출' 표(해외 줄)
function Nn($s) { $v = "$s" -replace '[,\s원]', ''; if ($v -match '^-?\d+(\.\d+)?$') { [double]$v } else { $null } }
$ovs = New-Object System.Collections.Generic.List[object]
foreach ($d in @(Get-ChildItem -LiteralPath $Root -Directory | ? { $_.Name -match '^\d{6}$' } | sort Name)) {
  $ef = Join-Path $d.FullName 'ekfmsrj.html'; if (-not (Test-Path -LiteralPath $ef)) { continue }
  $hh = [IO.File]::ReadAllText($ef, [Text.Encoding]::UTF8)
  $rd = { param($secId)   # 표 하나 → 줄마다 [제목 → 글자] (제목 끝 단위 '(원)'·'(EA)'·'(USD·엔)'은 뺌)
    $tb = [regex]::Match([regex]::Match($hh, ('<section class="sheet" id="' + $secId + '"[\s\S]*?</section>')).Value, '<table[\s\S]*?</table>').Value
    if (-not $tb) { return }
    $hd = @([regex]::Matches([regex]::Match($tb, '<thead>[\s\S]*?</thead>').Value, '<th[^>]*>([\s\S]*?)</th>') | % { ((Txt $_.Groups[1].Value) -replace '\s*\((원|EA|USD·엔)\)\s*$', '').Trim() })
    $out = @()
    foreach ($tr in [regex]::Matches($tb, '<tr[^>]*>([\s\S]*?)</tr>')) {
      $c = @([regex]::Matches($tr.Groups[1].Value, '<td[^>]*>([\s\S]*?)</td>') | % { Txt $_.Groups[1].Value }); if ($c.Count -lt $hd.Count) { continue }
      $o = @{}; for ($i = 0; $i -lt $hd.Count; $i++) { $o[$hd[$i]] = $c[$i] }; $out += , $o
    }
    $out }
  $sumR = @(& $rd 's-sum' | ? { "$($_['인보이스 번호'])".Trim() -and "$($_['인보이스 번호'])" -notmatch '합계' })
  if (-not $sumR.Count) { continue }
  $carR = @(& $rd 's-carry' | ? { "$($_['구분'])" -eq '해외' })
  $ovs.Add([pscustomobject]@{ ym = [int]$d.Name
    sum = @($sumR | % { [pscustomobject]@{ inv = $_['인보이스 번호']; bl = $_['BL날짜']; cust = $_['고객사']; gubun = $_['구분']; cur = $_['통화']; rate = (Nn $_['환율']); fx = (Nn $_['외화금액']); krw = (Nn $_['원화금액(회계)']); mq = (Nn $_['MES 출고수량']); ma = (Nn $_['MES 금액']); err = $_['에러내용']; kind = $_['매출 종류'] } })
    carry = @($carR | % { [pscustomobject]@{ inv = $_['인보이스 번호']; cust = $_['고객사']; bl = $_['BL날짜(회계)']; rate = (Nn $_['환율(회계)']); fx = (Nn $_['외화금액(회계)']); krw = (Nn $_['원화금액(회계·일별마감)']); q = (Nn $_['출고수량']); a = (Nn $_['출고 금액']); why = $_['이월 사유'] } }) })
}
$ovsJson = if ($ovs.Count) { (ConvertTo-Json -InputObject $ovs.ToArray() -Depth 6 -Compress).Replace('</', '<\/') } else { '[]' }
Write-Host ("해외 대조: {0}달 (인보이스 {1}줄, 이월 {2}줄)" -f $ovs.Count, (($ovs | % { $_.sum.Count } | measure -Sum).Sum), (($ovs | % { $_.carry.Count } | measure -Sum).Sum))
# 사람이 MES 탭에서 고친 것 (전부 저장 파일의 mes 부분, 같은 줄은 가장 나중 것)
$mesChk = [ordered]@{}
if (Test-Path -LiteralPath $chkDir) {
  foreach ($cf in @(Get-ChildItem -LiteralPath $chkDir -File -Filter '*.json' | sort Name)) {
    $cj = [IO.File]::ReadAllText($cf.FullName, [Text.Encoding]::UTF8) | ConvertFrom-Json
    foreach ($it in @($cj.mes)) { if (-not $it -or -not "$($it.when)") { continue }; $old = $mesChk[$it.key]; if (-not $old -or "$($it.when)" -ge "$($old.when)") { $mesChk[$it.key] = [ordered]@{ q = $it.q; u = $it.u; f = [int]$it.f; d = [int]$it.d; memo = "$($it.memo)"; who = "$($it.who)"; when = "$($it.when)"; file = $cf.Name } } }
  }
}
$mesChkJson = if ($mesChk.Count) { ($mesChk | ConvertTo-Json -Depth 5 -Compress).Replace('</', '<\/') } else { '{}' }
Write-Host ("MES 줄: {0}줄 (수정한 MES 줄 {1})" -f $mesCnt, $mesChk.Count)
$chkJson = if ($chkMap.Count) { ($chkMap | ConvertTo-Json -Depth 5 -Compress).Replace('</', '<\/') } else { '{}' }
$amrJson = if (Test-Path -LiteralPath $amrF) { [IO.File]::ReadAllText($amrF, [Text.Encoding]::UTF8).Replace('</', '<\/') } else { 'null' }
$summJson = ($summ | ConvertTo-Json -Depth 4 -Compress); if (-not $summ.Count) { $summJson = '[]' } elseif ($summ.Count -eq 1) { $summJson = "[$summJson]" }
$dataJs = '[' + ($months -join ",`n") + ']'
$made = (Get-Date).ToString('yyyy-MM-dd HH:mm')
# </script> 가 자료 안에 있으면 페이지가 깨지므로 막음
$dataJs = $dataJs.Replace('</', '<\/'); $summJson = $summJson.Replace('</', '<\/')

$html = @'
<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>재무팀-노빅스 매출 마감</title>
<style>
:root{--ink:#1d2433;--sub:#5b6476;--line:#dfe3ea;--bg:#f5f7fa;--card:#fff;--blue:#1f5fbf;--blue2:#e8f0fc;--red:#c0392b;--red2:#fdecea;--yel:#fff6d6;--grn:#1e8449;--grn2:#e8f6ee;--org:#b9770e}
*{box-sizing:border-box}body{margin:0;font-family:"맑은 고딕","Malgun Gothic",system-ui,sans-serif;color:var(--ink);background:var(--bg);font-size:14px;line-height:1.55}
header{background:#14213d;color:#fff;padding:18px 28px}header h1{margin:0;font-size:22px}header p{margin:4px 0 0;color:#c9d3e6;font-size:13px}
nav{position:sticky;top:0;z-index:5;background:#fff;border-bottom:1px solid var(--line);padding:8px 20px;display:flex;flex-wrap:wrap;gap:6px}
nav button{border:1px solid var(--line);background:#fff;border-radius:18px;padding:7px 15px;font-size:14px;cursor:pointer;font-family:inherit}
nav button.on{background:var(--blue);color:#fff;border-color:var(--blue)}nav button .n{display:inline-block;min-width:20px;margin-left:5px;padding:0 6px;border-radius:10px;background:#eef1f6;color:var(--ink);font-size:12px}
nav button.on .n{background:#ffffff33;color:#fff}
main{padding:20px 28px;max-width:1500px;margin:0 auto}section{display:none}section.on{display:block}
h2{font-size:19px;margin:6px 0 4px}h3{font-size:16px;margin:22px 0 6px}.lead{color:var(--sub);margin:0 0 14px}
details.fold summary{cursor:pointer;list-style:none;display:inline-block;margin-top:4px;padding:1px 8px;border:1px solid var(--blue);border-radius:10px;color:var(--blue);font-weight:700}
details.fold summary::-webkit-details-marker{display:none}
details.fold summary::after{content:' +'} details.fold[open] summary::after{content:' −'}
details.fold[open] summary{margin-bottom:4px}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:12px;margin:12px 0 18px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 16px}.card .k{color:var(--sub);font-size:13px}.card .v{font-size:22px;font-weight:700;margin-top:2px}.card .s{color:var(--sub);font-size:12px;margin-top:3px}
.card.red{border-left:5px solid var(--red)}.card.org{border-left:5px solid var(--org)}.card.blue{border-left:5px solid var(--blue)}.card.grn{border-left:5px solid var(--grn)}
.box{background:#fff;border:1px solid var(--line);border-radius:10px;padding:14px 16px;margin:10px 0}
.tool{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:8px 0}.tool input,.tool select{padding:6px 9px;border:1px solid #c8ceda;border-radius:6px;font-family:inherit;font-size:14px}.tool input{min-width:230px}
.btn{border:1px solid var(--blue);color:var(--blue);background:#fff;border-radius:6px;padding:6px 12px;cursor:pointer;font-family:inherit;font-size:13px}.btn:hover{background:var(--blue2)}
.cnt{color:var(--sub);font-size:13px}
.tw{overflow:auto;max-height:72vh;border:1px solid var(--line);border-radius:8px;background:#fff}
table{border-collapse:collapse;width:100%;font-size:13px}th,td{border-bottom:1px solid #edf0f4;padding:6px 8px;vertical-align:top;text-align:left}
th{position:sticky;top:0;background:#eef2f8;z-index:1;font-weight:600;white-space:nowrap}td.n,th.n{text-align:right;white-space:nowrap}
th.c,td.c{text-align:center}
table.fit{width:auto} table.fit th,table.fit td{padding:6px 14px}
tr:hover td{background:#fafcff}td.why{min-width:320px;white-space:pre-line}tr.tot td{font-weight:700;background:#f2f5f9}
.neg{color:var(--red)}.wk-ch td{background:#fff8e1}.wk-un td:first-child{box-shadow:inset 4px 0 0 #e67e22}.wk-ok td{background:#eef8f0}td.cb{text-align:center}td.cb input{width:17px;height:17px;cursor:pointer}input.memo{width:180px;padding:4px 6px;border:1px solid #c8ceda;border-radius:5px;font-family:inherit}
table.nw{font-size:12.5px;width:auto}table.nw th,table.nw td{padding:5px 7px;white-space:nowrap}table.nw th{white-space:normal;word-break:keep-all;vertical-align:bottom;line-height:1.3}
table.nw td.why{white-space:pre-line;min-width:200px;max-width:420px}.cl2{display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden;white-space:normal}table.nw td.wr{white-space:normal;min-width:200px;max-width:380px}table.nw td.why .tag{white-space:normal}
table.nw td.tg,table.nw td.tg .small{white-space:nowrap}table.nw td.cu{max-width:150px;overflow:hidden;text-overflow:ellipsis}table.nw td.pc{max-width:120px;overflow:hidden;text-overflow:ellipsis}table.nw td .small{white-space:normal}table.nw td.mo .small{white-space:nowrap}
table.nw td.nm{max-width:170px;overflow:hidden;text-overflow:ellipsis}table.nw td.cut{max-width:200px;overflow:hidden;text-overflow:ellipsis}
table.nw th{position:sticky}table.nw th .rz{position:absolute;right:-3px;top:0;bottom:0;width:7px;cursor:col-resize;user-select:none;z-index:2}table.nw th .rz:hover,table.nw th .rz.on{background:#7f9fd4}body.rzing,body.rzing *{cursor:col-resize!important;user-select:none!important}table.nw td.nm .small{overflow:hidden;text-overflow:ellipsis}
table.compact .xc{display:none}table.wk input.memo{width:120px}table.wk input.nu{width:86px}
select.kd{padding:3px 4px;border:1px solid #c8ceda;border-radius:5px;font-family:inherit;font-size:12.5px;max-width:120px;cursor:pointer}select.kd.on{background:var(--blue2);border-color:var(--blue);color:var(--blue);font-weight:600}select.dn{padding:3px 4px;border:1px solid #c8ceda;border-radius:5px;font-family:inherit;font-size:12.5px;cursor:pointer}select.dn.on{background:var(--grn2);border-color:var(--grn);color:var(--grn);font-weight:700}
input.memo{cursor:pointer;text-overflow:ellipsis}#memo_pop{position:fixed;z-index:9000;display:none;box-sizing:border-box;background:#fffdf0;border:1px solid #d9c98a;border-radius:9px;box-shadow:0 8px 28px rgba(0,0,0,.25);padding:9px 11px 10px}#memo_pop .mp-h{display:flex;gap:8px;align-items:baseline;margin-bottom:6px;font-size:13.5px}#memo_pop .mp-w{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;min-width:0}
#memo_pop textarea{display:block;width:100%;box-sizing:border-box;resize:none;overflow-y:auto;font-family:inherit;font-size:14px;line-height:1.6;padding:7px 9px;border:1px solid #d9c98a;border-radius:6px;background:#fff;color:var(--ink)}#memo_pop textarea:focus{outline:2px solid var(--blue2);border-color:var(--blue)}#memo_pop .mp-f{display:flex;gap:6px;align-items:center;margin-top:7px}#memo_pop .mp-f .small{margin-right:auto}#memo_pop .mp-ok{font-weight:700}/* 달마다 표 (2026-12-23 사용자: 가운데에 안 와 있는 것들을 가운데로) — 제목 칸은 모두 가운데, 돈은 오른쪽(자릿수 맞춤), 월·건수·상태·링크는 가운데 */table.cen th{text-align:center;vertical-align:middle}table.cen td.c{text-align:center}/* hb = 제목 줄 바꿈 자리를 <br>로 정하고 그 밖에선 안 꺾음 (국내 달마다: 칸 폭이 바뀌면 '포함)'·'에러'만 따로 꺾이던 것) */table.hb th{white-space:nowrap}
#mes .mes-crumb{background:#e9eef5;padding:6px 10px;font-size:12px;color:#555;border:1px solid #d6dde8;border-radius:4px}#mes .mes-crumb b{color:#1e5bb8;font-weight:normal}#mes .mes-tool{display:flex;justify-content:center;margin:10px 0 6px}#mes .mes-tool .box{display:flex;align-items:center;gap:8px;border:1px solid #cfd6df;border-radius:3px;padding:6px 10px;background:#fff}#mes .mes-tool select,#mes .mes-tool input[type=date]{border:0;border-bottom:1px solid #999;font:inherit;font-size:13px;padding:3px 4px;background:#fff}#mes .mes-tool select{min-width:90px}#mes .mes-tool button{border:1px solid #333;background:#fff;width:32px;height:30px;font-size:14px;cursor:pointer;padding:0}#mes .mes-tool button.xls{font-weight:bold;font-size:12px}
#mes table.mes{border-collapse:separate;border-spacing:0;font-size:12px}#mes table.mes th{background:#3a3a3a;color:#fff;font-weight:bold;height:34px;text-align:center;vertical-align:middle;border-right:1px solid #555}#mes table.mes th.nv{background:#1f4e8c}#mes table.mes th .hd{display:inline-flex;align-items:center;gap:6px}#mes .hf-d{display:inline-block;width:14px;height:14px;background:#4a86e8;border-radius:2px;color:#fff;font-size:9px;line-height:14px;cursor:pointer}#mes .hf-d.on{background:#f39c12}#mes .hf-t{width:100%;min-width:90px;height:22px;border:1px solid #888;font:inherit;padding:0 4px;color:#222;background:#fff}
#mes table.mes td{height:40px;vertical-align:middle;border-bottom:1px solid #e3e3e3;border-right:1px solid #e3e3e3}#mes table.mes td.nv{background:#f7faff}#mes table.mes tr.wk-ch td{background:#fff8e1}#mes table.mes tr.wk-ok td{background:#eef8f0}#mes table.mes input.mesin{border:1px solid transparent;background:transparent;text-align:right;font:inherit;width:84px;padding:2px 4px}#mes table.mes input.mesin:hover,#mes table.mes input.mesin:focus{border-color:#c8ceda;background:#fff}
main:has(#mes.on){max-width:none}
.hf-pop{position:fixed;z-index:9500;background:#fff;border:1px solid #999;box-shadow:0 4px 12px rgba(0,0,0,.2);max-height:320px;overflow:auto;min-width:200px;font-size:12px}.hf-pop div{padding:5px 10px;cursor:pointer;white-space:nowrap}.hf-pop div:hover{background:#e9f1ff}.hf-pop div.on{font-weight:bold;color:#1e5bb8}
.tag{display:inline-block;padding:1px 8px;border-radius:10px;font-size:12px;white-space:nowrap}
.t-price{background:var(--blue2);color:var(--blue)}.t-bad{background:var(--red2);color:var(--red)}.t-chk{background:var(--yel);color:#8a6d00}.t-ok{background:var(--grn2);color:var(--grn)}
.steps td:first-child{white-space:nowrap}.steps tr.l2 td{background:var(--yel);font-weight:600}.steps tr.start td,.steps tr.end td{background:#eef2f8;font-weight:700}
.muted{color:var(--sub)}a{color:var(--blue)}ol li,ul li{margin:3px 0}.small{font-size:12px}
.mon{display:flex;flex-wrap:wrap;gap:6px;margin:8px 0}.mon button{border:1px solid var(--line);background:#fff;border-radius:6px;padding:5px 11px;cursor:pointer;font-family:inherit}.mon button.on{background:var(--ink);color:#fff}
.yrs{display:flex;flex-wrap:wrap;gap:6px;margin:10px 0 2px}.yrs button{border:1px solid #ffffff66;background:transparent;color:#fff;border-radius:16px;padding:4px 16px;cursor:pointer;font-family:inherit;font-size:14px}.yrs button.on{background:#fff;color:#14213d;font-weight:700;border-color:#fff}.yrs button.empty{opacity:.65;border-style:dashed}
@media print{nav,.tool,.yrs{display:none}section{display:block!important;page-break-before:always}.tw{max-height:none;overflow:visible}}
</style></head><body>
<header><h1>재무팀-노빅스 매출 마감</h1><div id="yrs" class="yrs"></div><p id="hdr"></p></header>
<nav id="nav"></nav>
<main>
<section id="amr"></section>
<section id="home"></section>
<section id="ovs"></section>
<section id="mes"></section>
<section id="price"></section>
<section id="bad"></section>
<section id="chk"></section>
<section id="retro"></section>
<section id="bridge"></section>
<section id="close"></section>
<section id="help"></section>
</main>
<script id="data" type="application/json">__DATA__</script>
<script id="summ" type="application/json">__SUMM__</script>
<script id="adj" type="application/json">__ADJ__</script>
<script id="amrd" type="application/json">__AMR__</script>
<script id="chkd" type="application/json">__CHK__</script>
<script id="mesd" type="application/json">__MESD__</script>
<script id="mesc" type="application/json">__MESC__</script>
<script id="ovsd" type="application/json">__OVS__</script>
<script>
// 해 고르기 (2026-12-14 사용자: 내년에도 씀) — 맨 위 [2026년][2027년] 단추, 고른 해의 달만 보임. 자료가 아직 없는 다음 해도 단추가 있음 (주소 뒤 ?y=2027)
const DALL = JSON.parse(document.getElementById('data').textContent, (k, v) => (['um', 'ud', 'u', 'q', 'a', 'price', 'ratio'].includes(k) && v && typeof v === 'object' && !Array.isArray(v) && !Object.keys(v).length) ? null : v);   // 빈 숫자 칸이 {}로 와서 'NaN'으로 보이던 것 → 빈칸 (불량대체 MES 단가·영업 소급 %, 2026-12-14)
const YRS = (() => { const s = [...new Set(DALL.map(m => Math.floor(m.ym / 100)))].sort((a, b) => a - b); return s.concat(s[s.length - 1] + 1); })();
const SELY = (() => { const q = +(new URLSearchParams(location.search).get('y') || 0); return YRS.includes(q) ? q : YRS[YRS.length - 2]; })();
const inY = ym => Math.floor(Number(ym) / 100) === SELY;
const D = DALL.filter(m => inY(m.ym));
const S = JSON.parse(document.getElementById('summ').textContent).filter(x => inY(x.ym));
const ADJ = JSON.parse(document.getElementById('adj').textContent);
const AMR = (a => { if (!a) return null; const ms = a.months.filter(x => inY(x.ym)); return ms.length ? {...a, months: ms} : null; })(JSON.parse(document.getElementById('amrd').textContent));
const CHK = JSON.parse(document.getElementById('chkd').textContent);
const MESD = JSON.parse(document.getElementById('mesd').textContent).filter(a => inY(a[0])), MESC = JSON.parse(document.getElementById('mesc').textContent);
const OVSD = JSON.parse(document.getElementById('ovsd').textContent || '[]');   // 해외 대조 자료 (2026-12-18)
const MADE = '__MADE__';
(() => {
  const yb = document.getElementById('yrs');
  yb.innerHTML = YRS.map(y => { const has = DALL.some(m => Math.floor(m.ym / 100) === y); return `<button data-y="${y}" class="${y === SELY ? 'on' : ''}${has ? '' : ' empty'}" title="${has ? y + '년 달들 보기' : y + '년 자료 아직 없음 — 달 폴더를 넣고 노빅스_전체.ps1을 돌리면 나옴'}">${y}년</button>`; }).join('');
  yb.onclick = e => { const b = e.target.closest('button'); if (b && +b.dataset.y !== SELY) location.href = location.href.split(/[?#]/)[0] + '?y=' + b.dataset.y + location.hash; };
})();
if (!D.length) {   // 자료가 아직 없는 해 (예: 2027년 1월 마감 전)
  document.getElementById('nav').style.display = 'none';
  document.getElementById('hdr').textContent = `${SELY}년 — 아직 자료 없음`;
  document.querySelector('main').innerHTML = `<div class="box"><h2>${SELY}년 자료가 아직 없습니다</h2><p>달마다 마감이 끝나면 여기에 ${SELY}년 1월, 2월 … 이 생깁니다. 위 단추로 다른 해를 볼 수 있습니다.</p><ol><li><b>C:\\ai\\국내 해외 노빅스개발\\${SELY}01</b> 같은 달 폴더에 그달 자료(MES 출고 mes1월.xls · 회계 ${SELY}년 수출 파일 · <b>${SELY}년 일별마감list.xlsx</b> · 세금계산서 등)를 넣고 월마감 ①~⑤를 돌립니다.</li><li><b>도구\\노빅스_전체.ps1 -YM ${SELY}01</b> 을 돌리면 이 페이지가 다시 만들어지고 ${SELY}년 단추에 1월이 나옵니다.</li><li>매출액(아마란스) 맞추기는 ${SELY}년 전표가 들어간 분개장을 '법인카드 마감(이화성)\\장부(분개장·거래처원장)' 폴더에 넣으면 됩니다.</li></ol></div>`;
  throw new Error(SELY + '년 자료 없음');
}
const won = v => (v === null || v === undefined || v === '') ? '' : Math.round(Number(v)).toLocaleString('ko-KR');
const num2 = v => (v === null || v === undefined || v === '') ? '' : (Math.abs(v - Math.round(v)) < 0.005 ? Math.round(v).toLocaleString('ko-KR') : Number(v).toLocaleString('ko-KR', {minimumFractionDigits: 2, maximumFractionDigits: 2}));
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]));
const cls = v => Number(v) < 0 ? 'n neg' : 'n';
const mlab = ym => (ym % 100) + '월';
const sum = (a, f) => a.reduce((s, x) => s + (Number(f(x)) || 0), 0);
const months = D.map(m => m.ym);
const yr = Math.floor(months[0] / 100), mRange = months.length > 1 ? mlab(months[0]) + '~' + mlab(months[months.length - 1]) : mlab(months[0]);   // 한 달뿐이면 "1월~1월" 대신 "1월"
document.getElementById('hdr').textContent = `${yr}년 ${mRange} · 만든 때 ${MADE} · 국내 MES 출고 ↔ 국내영업 일별마감(계산서) 1대1 대조, 단가 소급·불량 정리, 해외·국내 매출 마감 결과`;

// ---------- 표 만들기 (검색·달·거래처 고르기·엑셀로 받기) ----------
function makeTable(el, cols, rows, opt = {}) {
  const id = el.id + '_' + (opt.key || 't');
  const wrap = document.createElement('div');
  const custs = [...new Set(rows.map(r => r.cust).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'ko'));
  const ms = [...new Set(rows.map(r => r.ym))].sort();
  wrap.innerHTML = `<div class="tool"><input placeholder="찾기 (거래처·품번·품명·내용)" id="${id}_q">
    <select id="${id}_m"><option value="">모든 달</option>${ms.map(m => `<option value="${m}">${mlab(m)}</option>`).join('')}</select>
    <select id="${id}_c"><option value="">모든 거래처</option>${custs.map(c => `<option>${esc(c)}</option>`).join('')}</select>
    ${opt.sel ? `<select id="${id}_s" style="border:2px solid var(--blue)"><option value="">${esc(opt.sel.h)}: 전부 (${rows.length})</option>${[...new Set(rows.map(opt.sel.v))].filter(Boolean).map(v => `<option value="${esc(v)}">${esc(v)} (${rows.filter(r => opt.sel.v(r) === v).length})</option>`).join('')}</select>` : ''}
    <button class="btn" id="${id}_x">엑셀로 받기 (CSV)</button><span class="cnt" id="${id}_n"></span></div><div class="tw"><table class="nw"><thead><tr>${cols.map(c => `<th class="${c.n ? 'n' : ''}">${esc(c.h)}</th>`).join('')}</tr></thead><tbody id="${id}_b"></tbody></table></div>`;
  el.appendChild(wrap);
  const q = wrap.querySelector('#' + id + '_q'), sm = wrap.querySelector('#' + id + '_m'), sc = wrap.querySelector('#' + id + '_c'), tb = wrap.querySelector('#' + id + '_b'), nn = wrap.querySelector('#' + id + '_n'), ss = wrap.querySelector('#' + id + '_s');   // ss = 판단 거르기 (opt.sel, 2026-12-18)
  let cur = rows;
  function draw() {
    const t = q.value.trim().toLowerCase();
    cur = rows.filter(r => (!sm.value || String(r.ym) === sm.value) && (!sc.value || r.cust === sc.value) && (!ss || !ss.value || opt.sel.v(r) === ss.value) && (!t || cols.map(c => c.v(r)).join(' ').toLowerCase().includes(t)));
    let h = cur.map(r => `<tr>${cols.map(c => { const v = c.v(r); const disp = c.f ? c.f(v, r) : (c.n ? won(v) : esc(v)); const ck = c.h === '품번' ? 'pc' : (/^품(명|목)$/.test(c.h) ? 'nm' : ''), lg = !c.n && !c.w && !c.f && (ck || String(v ?? '').length > 16); return `<td class="${c.n ? cls(v) : (c.w ? 'why' : (lg ? (ck || 'cut') : ''))}"${lg ? ` title="${esc(v)}"` : ''}>${disp}</td>`; }).join('')}</tr>`).join('');
    if (opt.total && cur.length) h += `<tr class="tot">${cols.map((c, i) => i === 0 ? `<td>합계 ${cur.length}건</td>` : (c.sum ? `<td class="${cls(sum(cur, c.v))}">${won(sum(cur, c.v))}</td>` : '<td></td>')).join('')}</tr>`;
    tb.innerHTML = h || `<tr><td colspan="${cols.length}" class="muted">없음</td></tr>`;
    nn.textContent = `${cur.length}건`;
  }
  [q, sm, sc, ss].filter(Boolean).forEach(x => { x.addEventListener('input', draw); x.addEventListener('change', draw); });
  wrap.querySelector('#' + id + '_x').onclick = () => {
    const line = a => a.map(v => '"' + String(v ?? '').replace(/"/g, '""') + '"').join(',');
    const csv = '\ufeff' + [line(cols.map(c => c.h)), ...cur.map(r => line(cols.map(c => { const v = c.v(r); return c.n && v !== '' && v !== null && v !== undefined ? Math.round(v * 100) / 100 : v; })))].join('\r\n');
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([csv], {type: 'text/csv'})); a.download = (opt.file || '노빅스') + '.csv'; a.click();
  };
  draw();
}

// ---------- 자료 모으기 ----------
const priceRows = [], badRows = [], chkRows = [], nextRows = [], retroRows = [], retRows = [], claimRows = [];
for (const m of DALL) {   // 모든 해로 모은 뒤(12월 ↔ 다음 해 1월 짝 찾기) 아래에서 고른 해만 남김
  for (const c of m.checks) {
    const base = {ym: m.ym, kind: c.kind, cust: c.cust, item: c.item, pn: c.pnM || c.pnD, pnD: c.pnD, mesNo: c.mesNo, mesLot: c.mesLot, dayRows: c.dayRows, judge: c.judge, mes: (c.mes || []).join('\n'), day: (c.day || []).join('\n'), diff: c.diff};
    for (const p of c.parts) {
      if (c.inSale === false) nextRows.push({...base, q: p.q, a: p.a, why: p.why, t: p.t});
      else if (p.t === '단가') priceRows.push({...base, q: p.q, um: p.um, ud: p.ud, per: p.ud - p.um, a: p.a});
      else if (p.t === '불량') badRows.push({...base, q: p.q, um: p.um, a: p.a, why: p.why});
      else chkRows.push({...base, q: p.q, a: p.a, why: p.why});
    }
  }
  for (const r of m.retro) retroRows.push({ym: m.ym, ...r});
  for (const r of m.returns) retRows.push({ym: m.ym, ...r});
  for (const r of m.claims) claimRows.push({ym: m.ym, ...r});
}
// 달을 넘어 같은 물건: 이번 달 'MES에만 있음' ↔ 다음 달 '영업 자료에만 있음' (같은 거래처·수량·단가) → 서로 알려 줌
(() => {
  const seg = s => { const m = /^([\-\d,\.]+)개 × ([\d,\.]+)원 \(([^)]*)\)/.exec(s || ''); return m ? {q: +m[1].replace(/,/g, ''), u: +m[2].replace(/,/g, ''), d: m[3]} : null; };
  const used = new Set();
  for (const a of chkRows.filter(r => r.kind === 'MES에만 있음')) {
    const sa = seg(a.mes.split('\n')[0]); if (!sa) continue;
    const ny = a.ym % 100 === 12 ? a.ym + 89 : a.ym + 1;
    const b = chkRows.find(r => !used.has(r) && r.ym === ny && r.kind === '영업 자료에만 있음' && r.cust === a.cust && (s => s && s.q === sa.q && Math.abs(s.u - sa.u) < 1)(seg(r.day.split('\n')[0])));
    if (!b) continue; used.add(b); const sb = seg(b.day.split('\n')[0]);
    a.why += ` → ${mlab(ny)} 영업 자료에 같은 수량·단가로 있음(${sb.d} 출하, 일별마감 ${b.dayRows}행): MES는 ${mlab(a.ym)} 출고, 영업은 ${mlab(ny)} 출하로 적음 — 같은 물건이면 날짜만 다른 것`;
    b.why += ` → ${mlab(a.ym)} MES에 같은 수량·단가 출고가 있음(${sa.d}, MES NO ${a.mesNo}): 같은 물건이면 날짜만 다른 것`;
  }
})();
[priceRows, badRows, chkRows, nextRows, retroRows, retRows, claimRows].forEach(a => { const k = a.filter(r => inY(r.ym)); a.length = 0; a.push(...k); });   // 고른 해만
const retroBad = retroRows.filter(r => /^★/.test(r.judge));
const mixRows = retRows.filter(r => r.mix);

// ---------- 메뉴 ----------
// 탭 순서 (2026-12-18 사용자: 매출액과 MES 자리 바꿈) = MES · 국내 · 해외 · 매출액
const TABS = [['mes', 'MES', MESD.length], ['home', 'MES와 매출 대조 (국내)'], ['ovs', 'MES와 매출 대조 (해외)'], ['amr', '매출액 (아마란스)', AMR ? AMR.months.filter(x => x.status === '맞음').length + '/' + AMR.months.length : undefined], ['price', '단가 소급', priceRows.length], ['bad', '불량', badRows.length], ['chk', '확인 필요', chkRows.length + retroBad.length + mixRows.length + nextRows.length], ['retro', '영업 소급 줄 점검'], ['bridge', '달별 계단'], ['close', '매출 마감 결과'], ['help', '쓰는 법 · 말 풀이']];
const nav = document.getElementById('nav');
// 탭이 길어서: 매출액·MES와 매출 대조만 늘 보이고, 나머지는 '기타' 버튼을 누르면 아래 줄에 나옴 (2026-12-14 사용자)
const MAIN = ['amr', 'home', 'ovs', 'mes'], tabBtn = t => `<button data-t="${t[0]}">${t[1]}${t[2] !== undefined ? `<span class="n">${t[2]}</span>` : ''}</button>`;
nav.innerHTML = TABS.filter(t => MAIN.includes(t[0])).map(tabBtn).join('') + `<button data-x="more" id="nav_more">기타 <span id="nav_ar">▾</span></button><div id="nav2" style="display:none;flex-basis:100%;flex-wrap:wrap;gap:6px;padding-top:6px;border-top:1px dashed var(--line)">${TABS.filter(t => !MAIN.includes(t[0])).map(tabBtn).join('')}</div>`;
const nav2 = document.getElementById('nav2'), navMore = document.getElementById('nav_more');
const nav2Open = o => { nav2.style.display = o ? 'flex' : 'none'; document.getElementById('nav_ar').textContent = o ? '▴' : '▾'; };
function show(t) { document.querySelectorAll('section').forEach(s => s.classList.toggle('on', s.id === t)); nav.querySelectorAll('button[data-t]').forEach(b => b.classList.toggle('on', b.dataset.t === t)); const sub = !MAIN.includes(t); navMore.classList.toggle('on', sub); if (sub) nav2Open(true); location.hash = t; window.scrollTo(0, 0); }
nav.onclick = e => { const b = e.target.closest('button'); if (!b) return; if (b.dataset.x === 'more') { nav2Open(nav2.style.display === 'none'); return; } show(b.dataset.t); };

// ---------- MES와 매출 대조 (예전 '처음 화면') ----------
(() => {
  const el = document.getElementById('home');
  const sv = (m, k) => { const r = S.find(x => +x.ym === +m); if (!r) return null; const key = Object.keys(r).find(x => x.startsWith(k)); return key ? Number(String(r[key]).replace(/[^\d\-]/g, '')) : null; };
  const exp = sum(D, m => sv(m.ym, '해외매출 원화')), dom = sum(D, m => m.saleDom);
  const pA = sum(priceRows, r => r.a), bA = sum(badRows, r => r.a), cN = chkRows.length + retroBad.length + mixRows.length + nextRows.length;
  const sDom = ym => sv(ym, '국내 당월'), adjOf = ym => (ADJ[String(ym)] || []);
  // 국내매출 상자 아래: 아마란스 국내매출과 얼마·왜 다른지 짧게 (분개장이 다 들어온 달만, 1원까지 — 남으면 '설명 안 됨' 빨간)
  const amrNote = (() => {
    if (!AMR) return '';
    const ms = AMR.months.filter(x => !x.partial && D.some(m => +m.ym === +x.ym)); if (!ms.length) return '';
    const day = sum(ms, x => D.find(m => +m.ym === +x.ym).saleDom), amr = sum(ms, x => x.dom.amr), moa = sum(ms, x => x.dom.ours);
    const LAB = {'기타매출(세금계산서만)': '세금계산서만 있는 매출(스크랩·외주가공비 등)', '장부 맞추기용': '장부 맞추기용', '선급금': '선급금(아마란스는 선수금)', '선급금 공제': '선급금 공제', '세금계산서 차이': '끝자리 차이', '이름만 다름': '이름만 다름'};
    const who = l => [...new Set(l.flatMap(c => String(c).split(/[,·]/)).map(c => { const t = c.replace(/\(주\)|㈜|주식회사|\(.*?\)|\s/g, ''); const m = /^[A-Za-z]+|^[가-힣]{2,4}/.exec(t); return m ? m[0] : t; }).filter(Boolean))].join('·');
    const g = {}; ms.forEach(x => (x.dom.why || []).forEach(w => { (g[w.kind] = g[w.kind] || {a: 0, c: []}).a += w.a; g[w.kind].c.push(w.cust); }));
    const parts = [['아트라스콥코 (회계 원화)', moa - day]].concat(Object.entries(g).map(([k, v]) => [(LAB[k] || k) + (k === '세금계산서 차이' ? '' : ' — ' + who(v.c)), v.a]));
    const left = amr - day - sum(parts, p => p[1]); if (left) parts.push(['<b class="neg">설명 안 됨</b>', left]);
    const P = AMR.months.filter(x => x.partial);
    return `<div class="s" style="margin-top:8px;padding-top:6px;border-top:1px dashed #ccc">아마란스 국내매출 <b>${won(amr)}원</b>보다 <b>${won(Math.abs(amr - day))}원</b> ${amr >= day ? '적음' : '많음'}${P.length ? ' (' + P.map(x => x.m + '월').join('·') + ' 뺌, 분개장 기다림)' : ''}${left ? ' <b class="neg">— 설명 안 된 금액 있음</b>' : ''}<details class="fold"><summary>설명</summary>${parts.filter(p => p[1]).map(([k, a]) => `${k.startsWith('<b') ? k : esc(k)} <b>${a > 0 ? '+' : ''}${won(a)}</b>`).join('<br>')}</details></div>`;
  })();
  let h = `<h2>한눈에 보기</h2><p class="lead">공장에서 나간 기록(MES)과 국내영업이 계산서를 끊은 기록(일별마감)을 한 줄씩 맞춰 보고, 다른 것을 <b>단가 소급</b> · <b>불량</b> · <b>확인 필요</b>로 나눴습니다. 금액은 모두 원 단위까지 맞춰 봤습니다(달마다 'MES 금액 + 이유별 금액 = 영업 매출' 일치).</p>
  <div class="cards">
   <div class="card grn"><div class="k">해외매출 (${mRange})</div><div class="v">${won(exp)}원</div><div class="s">회계 수출 파일 기준 (매출 마감 결과)</div></div>
   <div class="card grn"><div class="k">국내매출 — 영업 일별마감 (신코·코마츠 뺌)</div><div class="v">${won(dom)}원</div><div class="s">신코·코마츠 ${won(sum(D, m => m.saleJp))}원 따로</div>${amrNote}</div>
   <div class="card blue"><div class="k">단가 소급으로 정리할 것</div><div class="v">${priceRows.length}건 · ${won(pA)}원</div><div class="s">MES 단가 ≠ 계산서 단가 (정확한 단가·소급분은 '단가 소급' 탭)</div></div>
   <div class="card red"><div class="k">불량 (MES 고칠 것)</div><div class="v">${badRows.length}건 · ${won(bA)}원</div><div class="s">무상 불량대체를 MES가 금액으로 넣음 / MES 출고 빠짐</div></div>
   <div class="card org"><div class="k">확인 필요 (영업에 물어볼 것)</div><div class="v">${cN}건</div><div class="s">수량 불일치·한쪽에만 있음·소급 근거 못 맞춤 등<details class="fold"><summary>설명</summary>수량이 안 맞거나 MES·영업 자료 한쪽에만 있음 <b>${chkRows.length}</b><br>다음 달로 넘김 (MES는 이번 달 출고, 영업은 다음 달 매출) <b>${nextRows.length}</b><br>영업 소급 줄 계산 불일치 (${retroRows.length}줄 중 ${retroRows.length - retroBad.length}줄 일치) <b>${retroBad.length}</b><br>반품과 다른 것이 섞인 줄 <b>${mixRows.length}</b><br>합계 <b>${cN}건</b> — 단가 소급·불량과는 따로 센 것</details></div></div>
   <div class="card" id="wk_card" style="cursor:pointer" title="누르면 변경 완료 내용이 열립니다"><div class="k">변경 완료 (아래 작업표)</div><div class="v">0줄</div><div class="s"></div></div>
   ${AMR ? (() => { const P = AMR.months.filter(x => x.partial), N = AMR.months.filter(x => !x.partial), G = N.filter(x => x.status === '맞음'); return `<div class="card ${G.length === N.length ? 'grn' : 'red'}"><div class="k">아마란스 손익계산서 매출액과</div><div class="v">${G.length} / ${N.length}달 일치</div><div class="s">${P.length ? P.map(x => x.m + '월').join(', ') + '은 분개장 기다림 · ' : ''}'매출액 (아마란스)' 탭에 이유</div></div>`; })() : ''}
   <div class="card"><div class="k">영업 소급 줄 점검</div><div class="v">${retroRows.length - retroBad.length} / ${retroRows.length}줄 일치</div><div class="s">판 수량 × 단가 차이로 딱 맞는지 지난 시트에서 셈</div></div>
  </div>
  <h3>달마다</h3><div class="tw" style="display:inline-block;max-width:100%"><table class="nw cen hb"><thead><tr><th>월</th><th class="n">해외매출(회계)</th><th class="n">국내매출<br>(일별마감)</th><th class="n">매출 마감<br>국내매출</th><th>매출 마감</th><th class="n">MES 국내 출고</th><th class="n">영업 매출<br>(신코·코마츠 포함)</th><th class="n">단가 차이</th><th class="n">불량</th><th class="n">확인 필요<br>금액</th><th class="n">확인 필요<br>건수</th><th>소급 줄</th><th class="n">매출 마감<br>남은 에러</th><th>고치기 (작업표)</th><th>달별 결과</th></tr></thead><tbody>`;
  for (const m of D) {
    const pr = priceRows.filter(r => r.ym === m.ym), bd = badRows.filter(r => r.ym === m.ym), ck = chkRows.filter(r => r.ym === m.ym), rt = retroRows.filter(r => r.ym === m.ym), rb = rt.filter(r => /^★/.test(r.judge)), mx = mixRows.filter(r => r.ym === m.ym);
    const err = sv(m.ym, '에러');
    h += `<tr><td class="c">${mlab(m.ym)}</td><td class="n">${won(sv(m.ym, '해외매출 원화'))}</td><td class="n">${won(m.saleDom)}</td><td class="n">${won(sDom(m.ym))}</td><td class="mo c">${(() => { const ad = adjOf(m.ym), g = sDom(m.ym) - m.saleDom - sum(ad, x => x.a); return (g === 0 ? '일치' : '<b class="neg">' + won(g) + '원 다름</b>') + (ad.length ? ` <span class="small muted" title="${esc(ad.map(x => x.cust + ' ' + won(x.a) + '원').join(', '))} 더함">· ${ad.map(x => esc(String(x.cust).replace(/\s*\(.*?\)/g, '').replace(/\s*KOREA$/i, '')) + ' +' + won(x.a)).join(', ')}</span>` : ''); })()}</td><td class="n">${won(m.mesTot)}</td><td class="n">${won(m.saleTot)}</td><td class="${cls(sum(pr, r => r.a))}">${won(sum(pr, r => r.a))}</td><td class="${cls(sum(bd, r => r.a))}">${won(sum(bd, r => r.a))}</td><td class="${cls(sum(ck, r => r.a))}">${won(sum(ck, r => r.a))}</td><td class="c">${ck.length + rb.length + mx.length + nextRows.filter(r => r.ym === m.ym).length}</td><td class="c">${rt.length ? `${rt.length - rb.length}/${rt.length} 일치` : '없음'}</td><td class="c">${err === null ? '' : err}</td><td class="c"><a href="#work" class="wkgo" data-wm="${m.ym}" title="아래 작업표를 이 달만 보이게 해서 바로 고칠 수 있음">${mlab(m.ym)} ${pr.length + bd.length + ck.length + nextRows.filter(r => r.ym === m.ym).length + rb.length + mx.length}줄 고치기</a></td><td class="c"><a href="${m.ym}/ekfmsrj.html" title="그달 매출 마감 결과 (MES 탭 체크 칸 = 월마감용, 따로 저장)">결과</a></td></tr>`;
  }
  h += `<tr class="tot"><td class="c">합계</td><td class="n">${won(exp)}</td><td class="n">${won(dom)}</td><td class="n">${won(sum(D, m => sDom(m.ym)))}</td><td></td><td class="n">${won(sum(D, m => m.mesTot))}</td><td class="n">${won(sum(D, m => m.saleTot))}</td><td class="${cls(pA)}">${won(pA)}</td><td class="${cls(bA)}">${won(bA)}</td><td class="${cls(sum(chkRows, r => r.a))}">${won(sum(chkRows, r => r.a))}</td><td class="c">${cN}</td><td class="c">${retroRows.length - retroBad.length}/${retroRows.length}</td><td class="c">${sum(D, m => sv(m.ym, '에러'))}</td><td class="c"><a href="#work" class="wkgo" data-wm="">전체 고치기</a></td><td></td></tr></tbody></table></div>
  <p class="small muted">'매출 마감 국내매출'은 아트라스콥코(MES는 해외 출고, 세금계산서로 거래)를 회계 원화로 넣은 금액이라, 영업 일별마감만 본 '국내매출(일별마감)'과 그만큼 다릅니다 — '매출 마감' 칸이 그 차이를 빼고 1원까지 맞는지 보여 줍니다. 해외매출·남은 에러 = 매출 마감 결과(index.html). 국내매출 = 영업 일별마감에서 그달 계산서를 끊은 금액(최신 일별마감 파일 기준). 단가 차이·불량·확인 필요 = 영업 매출 − MES (마이너스 = 영업이 MES보다 적음).</p>`;
  el.innerHTML = h;
})();

// ---------- 작업표: 회사 사람들이 한 줄씩 보고 네모 칸 체크 · 바꿀 단가 · 메모 · 작업자 (예전 MES 탭 체크 칸처럼, 2026-12-14 사용자) ----------
(() => {
  const el = document.getElementById('home');
  const MK = [['p', '단가 소급'], ['b', '불량'], ['n', '이월'], ['d', '변경 완료']];   // 관세·툴링비·같은 제품은 뺌 (2026-12-22 사용자: 국내 MES엔 없어 필요 없는 메뉴, 반품은 '불량'으로, 같은 제품은 영업이 품명으로 구분) — 저장 모양(m.s·m.t·m.l)은 그대로 둠
  const seg = s => { const m = /^([\-\d,\.]+)개 × ([\-\d,\.]+)원/.exec(s || ''); if (m) return {q: +m[1].replace(/,/g, ''), u: +m[2].replace(/,/g, '')}; const z = /\(0원\) ([\-\d,\.]+)개/.exec(s || ''); return z ? {q: +z[1].replace(/,/g, ''), u: 0} : null; };   // '금액 빈칸(0원) 4개'·'불량대체(0원) 29개' = 단가 0원
  const all = [], seen = {};
  const put = (arr, tool) => arr.forEach(r => all.push({...r, tool}));
  put(priceRows, '단가 소급'); put(badRows, '불량'); put(chkRows, '확인 필요'); put(nextRows, '다음 달로 넘김');
  retroBad.forEach(r => all.push({...r, tool: '소급 계산 불일치', dayRows: r.row || '', why: [r.judge, r.match].filter(Boolean).join(' / ')}));   // 위 '확인 필요' 상자 317 = 237 + 56 + 이것 + 반품 섞임 → 작업표도 551줄로 맞춤
  mixRows.forEach(r => all.push({...r, tool: '반품 섞임', item: r.items || '', pn: '', why: r.mix}));
  for (const r of all) {
    let k = [r.ym, r.tool, r.cust, r.mesNo || '', r.dayRows || '', r.pn || '', Math.round(r.q || 0), Math.round(r.a || 0)].join('|');
    seen[k] = (seen[k] || 0) + 1; if (seen[k] > 1) k += '#' + seen[k]; r.key = k;
    r.def = {p: 0, b: 0, n: 0, s: 0, t: 0, l: 0, d: 0};   // 처음엔 네모 칸 모두 빈칸 (도구 판단은 '도구 판단' 칸에만, 2026-12-14 사용자: 작업한 것처럼 보이지 않게)
    const sm = seg((r.mes || '').split('\n')[0]), sd = seg((r.day || '').split('\n')[0]);
    r.uM = r.um !== undefined && r.um !== null && r.tool !== '확인 필요' ? r.um : (sm ? sm.u : null);
    r.uD = r.ud !== undefined && r.ud !== null ? r.ud : (sd ? sd.u : null);
    r.qq = r.q !== undefined && r.q !== null ? r.q : (sm ? sm.q : (sd ? sd.q : null));
    r.desc = r.tool === '단가 소급' ? (r.judge || '') : (r.why || r.judge || '');
  }
  // 작업자 = '재무팀' (2026-12-21 사용자: 작업자는 재무팀으로 — 저장 파일이 공개 저장소로 올라가서 사람 이름 대신). 이 PC 기억의 작업자 이름도 한 번만 재무팀으로 바꿈
  try { if (localStorage.getItem('novix_who_team') !== '1') { localStorage.setItem('novix_who', '재무팀'); ['novix_work_v3', 'novix_mes_v1'].forEach(k => { const o = JSON.parse(localStorage.getItem(k) || '{}'); Object.values(o).forEach(v => { if (v && v.who) v.who = '재무팀'; }); localStorage.setItem(k, JSON.stringify(o)); }); localStorage.setItem('novix_who_team', '1'); } } catch (e) {}
  try { if (localStorage.getItem('novix_test_undo_1221') !== '1') { ['novix_mes_v1', 'novix_work_v3'].forEach(k => { const o = JSON.parse(localStorage.getItem(k) || '{}'); let n = 0; Object.keys(o).forEach(x => { if (String((o[x] || {}).when || '').startsWith('2026-12-21 15:31')) { delete o[x]; n++; } }); if (n) localStorage.setItem(k, JSON.stringify(o)); }); localStorage.setItem('novix_test_undo_1221', '1'); } } catch (e) {}   // 2026-12-21 사용자 시험(12/21 15:31 MES 11월 364번 줄)을 한 번만 되돌림
  const LKEY = 'novix_work_v3'; try { localStorage.removeItem('novix_work_v2'); localStorage.removeItem('novix_checks_v1'); } catch (e) {}   // v3 = 네모 칸 처음 빈칸(12/14) — 예전 브라우저 기억은 버림
  let loc = {}; try { loc = JSON.parse(localStorage.getItem(LKEY) || '{}'); } catch (e) { loc = {}; }
  let savedUpto = ''; try { savedUpto = localStorage.getItem('novix_saved_upto') || ''; } catch (e) {}
  const keep = () => { try { localStorage.setItem(LKEY, JSON.stringify(loc)); } catch (e) {} };
  // 작업자 칸 = 처음엔 그 줄 MES 담당자 (MES 출고를 입력한 사람, 2026-12-14 사용자) — 고친 사람이 있으면 그 이름으로 바뀜. 영업 자료에만 있는 줄은 빈칸
  const mwhoOf = {}; MESD.forEach(a => { mwhoOf[a[0] + '|' + a[1]] = a[16] || ''; });
  all.forEach(r => { r.mwho0 = [...new Set((String(r.mesNo || '').match(/\d+/g) || []).map(n => mwhoOf[r.ym + '|' + n]).filter(Boolean))].join(', '); });
  const base = r => { const s = CHK[r.key]; return s ? {m: {...r.def, ...s.m}, nu: s.nu ?? '', memo: s.memo || '', who: s.who || r.mwho0, when: s.when || ''} : {m: {...r.def}, nu: '', memo: '', who: r.mwho0, when: ''}; };
  const cur = r => { const b = base(r), l = loc[r.key]; return l ? {...b, ...l, m: {...b.m, ...l.m}} : b; };
  const AUTO_WHO = '재무팀';   // 고치면 저절로 들어가는 담당자 — 담당자가 이것으로만 바뀌고 나머지가 그대로면 '고친 것'이 아님 (2026-12-23 사용자: 아무것도 안 바꾼 줄에 '저장 안 한 줄' 표시 — MES 11월 364번)
  const same = (x, y) => MK.every(([k]) => (+!!x.m[k]) === (+!!y.m[k])) && (x.memo || '') === (y.memo || '') && String(x.nu ?? '') === String(y.nu ?? '') && ((x.who || '') === (y.who || '') || (x.who || '') === AUTO_WHO);
  const st = r => { const c = cur(r), l = loc[r.key]; return {c, unsaved: !!l && !same(c, base(r)) && (!savedUpto || (l.when || '') > savedUpto), changed: !MK.every(([k]) => (+!!c.m[k]) === (+!!r.def[k])) || c.nu !== '', done: !!c.m.d}; };
  { let n = 0; const kr = {}; all.forEach(r => { kr[r.key] = r; }); for (const k of Object.keys(loc)) { const r = kr[k]; if (r && same(cur(r), base(r))) { delete loc[k]; n++; } } if (n) keep(); }   // 이 PC 기억 중 바뀐 게 없는 흔적(담당자만 '재무팀')은 열 때 지움 (2026-12-23)
  const diffOf = (r, c) => (c.nu !== '' && r.qq !== null && r.uM !== null) ? Math.round(r.qq * (Number(c.nu) - r.uM)) : null;
  const custs = [...new Set(all.map(r => r.cust).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'ko'));
  const box = document.createElement('div');
  box.innerHTML = `<h3 id="work">작업표 — 한 줄씩 보고 구분 선택 · 변경 완료 · 바꿀 단가 · 메모를 적어 주세요 (${all.length}줄)</h3>
  <div class="tw" style="max-width:760px;margin:8px 0 14px"><table><thead><tr><th>판단</th><th class="n">줄 수</th><th class="c">설명</th></tr></thead><tbody>${[['단가 소급', '수량은 같은데 MES 단가와 영업 단가가 다름'], ['불량', '무상 불량대체를 MES가 금액으로 넣었거나 MES 출고가 빠짐'], ['확인 필요', '수량이 안 맞거나 MES·영업 자료 중 한쪽에만 있음'], ['다음 달로 넘김', 'MES는 이번 달 출고, 영업은 다음 달 매출로 잡음'], ['소급 계산 불일치', '영업이 넣은 소급 줄이 지난 시트의 판 수량 × 1개당 차이로 계산 불일치 (불량을 소급으로 넣었는지 확인)'], ['반품 섞임', '불량 반품 줄에 반품 말고 다른 것(소급 등)이 섞여 있음']].map(([k, d]) => `<tr><td><span class="tag ${k === '단가 소급' ? 't-price' : k === '불량' ? 't-bad' : 't-chk'}">${k}</span></td><td class="n"><b>${all.filter(r => r.tool === k).length}</b></td><td>${d}</td></tr>`).join('')}<tr class="tot"><td>합계</td><td class="n">${all.length}</td><td></td></tr></tbody></table></div>
  <div id="wk_mb" style="display:flex;flex-wrap:wrap;gap:6px;margin:0 0 12px"><button class="btn wkm" data-wm="" style="font-weight:700">전체 ${all.length}줄</button>${[...new Set(all.map(r => r.ym))].sort().map(m => `<button class="btn wkm" data-wm="${m}">${mlab(m)} ${all.filter(r => r.ym === m).length}줄</button>`).join('')}</div>
  <div class="tool"><input id="wk_who" type="hidden" value="재무팀"><span class="small muted" title="고친 줄의 담당자 칸과 저장 파일에 남는 이름 (2026-12-21 사용자: 담당자는 재무팀, 입력 칸이 검색창처럼 보여 헷갈림)">담당자: <b>재무팀</b></span>
   <select id="wk_m"><option value="">모든 달</option>${[...new Set(all.map(r => r.ym))].sort().map(m => `<option value="${m}">${mlab(m)}</option>`).join('')}</select>
   <select id="wk_c"><option value="">모든 거래처</option>${custs.map(c => `<option>${esc(c)}</option>`).join('')}</select>
   <select id="wk_t"><option value="">도구 판단 전부</option>${['단가 소급', '불량', '확인 필요', '다음 달로 넘김', '소급 계산 불일치', '반품 섞임'].map(x => `<option>${x}</option>`).join('')}</select>
   <select id="wk_s"><option value="">전부</option><option value="todo">아직 변경 완료 안 한 줄</option><option value="done">변경 완료</option><option value="chg">수정한 줄</option><option value="uns">저장 안 한 줄</option></select>
   <input id="wk_q" placeholder="찾기 (거래처·품번·품명·내용·메모)">
   <button class="btn" id="wk_cols" title="MES NO · 일별마감 행 · 언제">칸 더 보기 ▸</button>
   <button class="btn" id="wk_save" style="font-weight:700">전부 저장</button><button class="btn" id="wk_done" style="font-weight:700;border-color:var(--grn);color:var(--grn)">변경 완료 내용 <span id="wk_dn" class="tag t-ok">0</span></button><button class="btn" id="wk_reset" title="이 PC 브라우저에만 기억된 것(전부 저장 안 한 것 포함)을 지우고 처음 상태로">이 PC 기억 지우기</button><span class="cnt" id="wk_n"></span></div>
  <div id="wk_panel" class="box" style="display:none;border:2px solid var(--grn)"></div>
  <div class="tw"><table class="wk nw compact" id="wk_tbl"><thead><tr><th>월</th><th>거래처</th><th>품번</th><th>품명</th><th>도구 판단</th><th class="n">수량</th><th class="n">MES 단가</th><th class="n">영업 단가</th><th>바꿀 단가 (적는 칸)</th><th class="n">바꾼 단가로 차액</th><th>구분 (선택)</th><th class="c">변경 완료 (선택)</th><th>메모</th><th>담당자</th><th>내용</th><th class="xc">MES NO</th><th class="xc">일별마감 행</th><th class="xc">언제</th></tr></thead><tbody id="wk_b"></tbody></table></div>`;
  el.appendChild(box);
  const $ = id => box.querySelector('#' + id), tb = $('wk_b');
  $('wk_who').value = '재무팀';
  $('wk_who').addEventListener('change', () => { try { localStorage.setItem('novix_who', $('wk_who').value.trim()); } catch (e) {} });
  const tagOf = t => t === '단가 소급' ? 't-price' : t === '불량' ? 't-bad' : 't-chk';
  // 네모 칸 6개 → '구분' 고르기 칸 하나 (2026-12-18 사용자: 네모 칸 체크하고 옆으로 가서 확인하기 힘들다 → 눌러서 목록에서 고르기). 저장 모양(m.p·b·n·s·t·l)은 그대로
  const KD = MK.filter(([k]) => k !== 'd');
  const kdSel = m => { const on = KD.filter(([k]) => m[k]), multi = on.length > 1; return `<select class="kd${on.length ? ' on' : ''}"><option value="">— 선택 —</option>${multi ? `<option value="*" selected>${esc(on.map(([, h]) => h).join('·'))}</option>` : ''}${KD.map(([k, h]) => `<option value="${k}"${!multi && m[k] ? ' selected' : ''}>${h}</option>`).join('')}</select>`; };
  // 변경 완료도 고르기 칸 (2026-12-22 사용자: "스크롤로 하기로 했잖아" — 12/18 구분처럼 네모 칸 대신 눌러서 고르기). 저장 모양(m.d = 0/1)은 그대로
  const dnSel = (on, attr) => `<select class="dn${on ? ' on' : ''}" ${attr} title="다 끝낸 줄은 '변경 완료'를 선택하세요 (다시 '— 선택 —'을 선택하면 풀림)"><option value="">— 선택 —</option><option value="1"${on ? ' selected' : ''}>변경 완료</option></select>`;
  let view = [];
  function rowHtml(r, i) {
    const s = st(r), c = s.c, df = diffOf(r, c), uDiff = r.uM !== null && r.uD !== null && Math.abs(r.uM - r.uD) > 0.004;
    return `<tr data-i="${i}" data-k="${esc(r.key)}" class="${s.done ? 'wk-ok' : (s.changed ? 'wk-ch' : '')} ${s.unsaved ? 'wk-un' : ''}"><td>${mlab(r.ym)}</td><td class="cu" title="${esc(r.cust)}">${esc(r.cust)}</td><td class="pc" title="${esc(r.pn)}">${esc(r.pn)}</td><td class="nm" title="${esc(r.item)}">${esc(r.item)}</td><td><span class="tag ${tagOf(r.tool)}">${esc(r.tool)}</span></td><td class="n">${r.qq === null ? '' : num2(r.qq)}</td><td class="n">${r.uM === null ? '' : num2(r.uM)}</td><td class="n">${r.uD === null ? '' : (uDiff ? '<b>' + num2(r.uD) + '</b>' : num2(r.uD))}</td><td><input class="nu" inputmode="decimal" value="${esc(c.nu === '' ? '' : num2(Number(c.nu)))}" placeholder="단가"></td><td class="${df === null ? '' : cls(df)}">${df === null ? '' : won(df)}</td><td>${kdSel(c.m)}</td><td class="cb">${dnSel(c.m.d, 'data-m="d"')}</td><td><input class="memo" value="${esc(c.memo)}" placeholder="메모"></td><td><input class="who" value="${esc(c.who)}" placeholder="담당자" style="width:90px"></td><td class="why small"><div class="cl2" title="${esc(r.desc)}">${esc(r.desc)}</div></td><td class="xc">${esc(r.mesNo)}</td><td class="xc">${esc(r.dayRows)}</td><td class="small muted xc">${esc(c.when || '')}</td></tr>`;
  }
  function draw() {
    const m = $('wk_m').value, cu = $('wk_c').value, tt = $('wk_t').value, sv = $('wk_s').value, q = $('wk_q').value.trim().toLowerCase();
    view = all.filter(r => (!m || String(r.ym) === m) && (!cu || r.cust === cu) && (!tt || r.tool === tt) && (!q || [r.cust, r.pn, r.item, r.desc, cur(r).memo, cur(r).who].join(' ').toLowerCase().includes(q)) && (() => { if (!sv) return true; const s = st(r); return sv === 'todo' ? !s.done : sv === 'done' ? s.done : sv === 'chg' ? s.changed : s.unsaved; })());
    tb.innerHTML = view.map((r, i) => rowHtml(r, i)).join('') || `<tr><td colspan="23" class="muted">없음</td></tr>`;
    count();
  }
  function panel() {
    const P = $('wk_panel'), rows = all.filter(r => st(r).done);
    if (P.style.display === 'none') return;
    const tot = rows.reduce((s, r) => s + (diffOf(r, cur(r)) || 0), 0);
    const kinds = c => MK.filter(([k]) => k !== 'd' && c.m[k]).map(([, h]) => h).join(' · ');
    P.innerHTML = `<div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap"><b style="font-size:16px">변경 완료 내용 — ${rows.length}줄</b><span class="cnt">바꾼 단가로 차액 합계 <b class="${tot < 0 ? 'neg' : ''}">${won(tot)}원</b></span><button class="btn" id="wk_pcsv">엑셀로 받기 (CSV)</button><button class="btn" id="wk_pclose">닫기</button></div>
     <div class="tw" style="margin-top:8px;max-height:60vh"><table><thead><tr><th>월</th><th>거래처</th><th>품번</th><th>품명</th><th>구분 (사람이 고름)</th><th class="n">수량</th><th class="n">MES 단가</th><th class="n">영업 단가</th><th class="n">바꾼 단가</th><th class="n">차액</th><th>메모</th><th>담당자</th><th>언제</th></tr></thead><tbody>${rows.map(r => { const c = cur(r), df = diffOf(r, c); return `<tr><td>${mlab(r.ym)}</td><td>${esc(r.cust)}</td><td>${esc(r.pn)}</td><td>${esc(r.item)}</td><td>${esc(kinds(c) || r.tool)}${kinds(c) && kinds(c) !== r.tool ? `<div class="small muted">도구: ${esc(r.tool)}</div>` : ''}</td><td class="n">${r.qq === null ? '' : num2(r.qq)}</td><td class="n">${r.uM === null ? '' : num2(r.uM)}</td><td class="n">${r.uD === null ? '' : num2(r.uD)}</td><td class="n"><b>${c.nu === '' ? '' : num2(Number(c.nu))}</b></td><td class="${df === null ? '' : cls(df)}">${df === null ? '' : won(df)}</td><td>${esc(c.memo)}</td><td>${esc(c.who)}</td><td class="small muted">${esc(c.when)}</td></tr>`; }).join('') || '<tr><td colspan="13" class="muted">아직 변경 완료한 줄이 없습니다.</td></tr>'}</tbody></table></div>`;
    P.querySelector('#wk_pclose').onclick = () => { P.style.display = 'none'; };
    P.querySelector('#wk_pcsv').onclick = () => {
      const line = a => a.map(v => '"' + String(v ?? '').replace(/"/g, '""') + '"').join(',');
      const csv = '\ufeff' + [line(['월', '거래처', '품번', '품명', '구분', '도구 판단', '수량', 'MES 단가', '영업 단가', '바꾼 단가', '차액', '메모', '담당자', '언제']), ...rows.map(r => { const c = cur(r); return line([mlab(r.ym), r.cust, r.pn, r.item, kinds(c) || r.tool, r.tool, r.qq, r.uM, r.uD, c.nu, diffOf(r, c), c.memo, c.who, c.when]); })].join('\r\n');
      const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([csv], {type: 'text/csv'})); a.download = '변경완료_내용.csv'; a.click();
    };
  }
  function count() { const d = all.filter(r => st(r).done).length, u = all.filter(r => st(r).unsaved).length, g = all.filter(r => st(r).changed).length; $('wk_dn').textContent = d; $('wk_n').textContent = `${view.length}줄 보임 · 변경 완료 ${d}/${all.length} · 수정한 줄 ${g} · 저장 안 한 줄 ${u}`; panel(); card(); }
  function card() {   // 맨 위 '변경 완료' 상자 — 변경 완료를 고르면 바로 올라감
    const C = document.getElementById('wk_card'); if (!C) return;
    const rows = all.filter(r => st(r).done), tot = rows.reduce((s, r) => s + (diffOf(r, cur(r)) || 0), 0), by = {};
    rows.forEach(r => { by[r.tool] = (by[r.tool] || 0) + 1; });
    C.className = 'card' + (rows.length ? ' grn' : '');
    C.querySelector('.v').innerHTML = `${rows.length}줄${rows.length ? ` · <span class="${tot < 0 ? 'neg' : ''}">${won(tot)}원</span>` : ''}`;
    C.querySelector('.s').innerHTML = rows.length ? `바꾼 단가로 차액 합계 · ${Object.entries(by).map(([k, n]) => esc(k) + ' ' + n + '줄').join(' · ')}<br>남은 줄 ${all.length - rows.length} / ${all.length}` : `아직 없음 — 작업표에서 변경 완료를 선택하면 여기 올라갑니다 (전체 ${all.length}줄)`;
  }
  { const C = document.getElementById('wk_card'); if (C) C.onclick = () => { const P = $('wk_panel'); P.style.display = 'block'; panel(); P.scrollIntoView({behavior: 'smooth', block: 'start'}); }; }
  const mbOn = () => box.querySelectorAll('button.wkm').forEach(b => { const on = b.dataset.wm === $('wk_m').value; b.style.background = on ? 'var(--blue)' : ''; b.style.color = on ? '#fff' : ''; });   // 달 버튼: 누른 달만 보이고 파랗게
  box.querySelectorAll('button.wkm').forEach(b => b.onclick = () => { $('wk_m').value = b.dataset.wm; draw(); mbOn(); });
  $('wk_m').addEventListener('change', mbOn); mbOn();  el.querySelectorAll('a.wkgo').forEach(a => a.onclick = e => { e.preventDefault(); $('wk_m').value = a.dataset.wm; $('wk_c').value = ''; $('wk_t').value = ''; $('wk_s').value = ''; $('wk_q').value = ''; draw(); mbOn(); document.getElementById('work').scrollIntoView({behavior: 'smooth', block: 'start'}); });   // 달마다 표 '고치기' → 작업표를 그 달만
  { const colsSet = on => { $('wk_tbl').classList.toggle('compact', !on); $('wk_cols').textContent = on ? '칸 줄이기 ◂' : '칸 더 보기 ▸'; try { localStorage.setItem('novix_wk_cols', on ? '1' : ''); } catch (e) {} };   // 칸 더 보기 (2026-12-18)
    $('wk_cols').onclick = () => colsSet($('wk_tbl').classList.contains('compact')); try { if (localStorage.getItem('novix_wk_cols')) colsSet(true); } catch (e) {} }
  $('wk_reset').onclick = () => { const n = Object.keys(loc).length; if (!n) { alert('이 PC에 기억된 것이 없습니다 (처음 상태).'); return; } if (!confirm(`이 PC 브라우저에 기억된 ${n}줄을 지우고 처음 상태로 돌릴까요?\n(노빅스_체크 폴더에 저장해 둔 파일 내용은 그대로 남습니다)`)) return; loc = {}; keep(); draw(); };
  $('wk_done').onclick =() => { const P = $('wk_panel'); P.style.display = P.style.display === 'none' ? 'block' : 'none'; panel(); if (P.style.display !== 'none') P.scrollIntoView({behavior: 'smooth', block: 'nearest'}); };
  const stamp = () => { const now = new Date(), pad = n => String(n).padStart(2, '0'); return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())} ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`; };
  function edit(tr) {
    const r = view[+tr.dataset.i], m = {}, kv = tr.querySelector('select.kd').value, pm = cur(r).m;   // '*' = 예전에 여러 개 체크해 둔 것 → 그대로 둠
    KD.forEach(([k]) => { m[k] = kv === '*' ? (pm[k] ? 1 : 0) : (kv === k ? 1 : 0); }); m.d = tr.querySelector('select[data-m=d]').value === '1' ? 1 : 0;
    const nuS = tr.querySelector('input.nu').value.replace(/[,\s원]/g, ''), nu = nuS === '' || isNaN(Number(nuS)) ? '' : Number(nuS);
    const prevWho = cur(r).who || '', top = $('wk_who').value.trim(); let who = tr.querySelector('input.who').value.trim(); if (!who || (who === prevWho && top)) who = top || who;   // 고친 사람 = 지금 작업자 (칸에 다른 이름을 직접 적으면 그 이름)
    const nv = {m, nu, memo: tr.querySelector('input.memo').value.trim(), who, when: stamp()}, prev = cur(r);
    if (same(nv, base(r))) delete loc[r.key]; else loc[r.key] = nv;
    if (window.MS) MS.fromWork(r, prev, cur(r));   // MES 탭도 같이 바뀜 (바꿀 단가 → MES 단가, 단가 소급·불량·이월 → MES 판단 칸, 변경 완료 → MES 변경 완료 칸)
    keep(); const tmp = document.createElement('tbody'); tmp.innerHTML = rowHtml(r, +tr.dataset.i); tr.replaceWith(tmp.firstElementChild); count();   // (2026-12-22: 12/21 자동 저장을 되돌릴 때 남은 자동 저장 부르기(autoSave)를 뺌 — 없는 이름이라 바꿀 때마다 뒤에서 오류가 났음, 저장은 [전부 저장])
  }
  tb.addEventListener('change', e => { const tr = e.target.closest('tr[data-i]'); if (tr) edit(tr); });
  ['wk_m', 'wk_c', 'wk_t', 'wk_s'].forEach(id => $(id).addEventListener('change', draw)); $('wk_q').addEventListener('input', draw);
  // 저장 (2026-12-21 사용자: 저장할 곳을 고르지 않고 그냥 바로 저장되게, 저장됐다는 알림도 뜨게)
  //   [전부 저장] → '내려받기' 폴더에 '노빅스_작업_재무팀.json'을 묻지 않고 바로 내려받음 + 화면 아래 알림
  //   → 동기화 도구(10분마다)가 그 파일을 노빅스_체크 폴더로 옮기고 인터넷(GitHub)에 올림 → 다음에 노빅스를 만들 때 들어감
  //   (웹 화면은 보안 때문에 PC 폴더에 바로 못 씀 — 폴더를 한 번은 골라야 해서 이 방법으로 함)
  const toast = (msg, bad) => { let t = document.getElementById('nv_toast'); if (!t) { t = document.createElement('div'); t.id = 'nv_toast'; t.style.cssText = 'position:fixed;left:50%;bottom:28px;transform:translateX(-50%);z-index:9999;padding:12px 22px;border-radius:10px;font-size:15px;font-weight:700;color:#fff;box-shadow:0 4px 18px rgba(0,0,0,.28);max-width:86vw;text-align:center;transition:opacity .35s;pointer-events:none'; document.body.appendChild(t); } t.style.background = bad ? '#b42318' : '#1b6e2a'; t.textContent = msg; t.style.opacity = '1'; clearTimeout(t._h); t._h = setTimeout(() => { t.style.opacity = '0'; }, bad ? 8000 : 4000); };
  // 전부 저장 (작업표 + MES 탭에서 고친 줄을 한 파일로) — MES 탭의 '전부 저장'도 이것을 씀
  async function saveAll(top, say) {
    top = (top || '').trim() || '재무팀';
    try { localStorage.setItem('novix_who', top); } catch (e) {}
    const items = all.map(r => { const c = cur(r); return {key: r.key, ym: r.ym, cust: r.cust, pn: r.pn, item: r.item, tool: r.tool, q: r.qq, um: r.uM, ud: r.uD, nu: c.nu, diff: diffOf(r, c), m: c.m, memo: c.memo, who: c.who, when: c.when}; });
    const mes = window.MS ? MS.items() : [];
    const who = top.replace(/[\\/:*?"<>|\s]+/g, '_'), name = `노빅스_작업_${who}.json`;   // 작업자마다 파일 하나 (옮길 때 같은 이름을 덮어씀)
    const txt = JSON.stringify({who: top, made: stamp(), rows: items.length, items, mesRows: mes.length, mes}, null, 1);
    const what = `작업표 ${items.length}줄 + MES에서 고친 줄 ${mes.length}`;
    try { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([txt], {type: 'application/json'})); a.download = name; document.body.appendChild(a); a.click(); a.remove(); }
    catch (e) { toast('저장 못 했어요: ' + (e.message || e.name), 1); return false; }
    savedUpto = stamp(); try { localStorage.setItem('novix_saved_upto', savedUpto); } catch (e) {}
    draw(); if (window.MS) MS.redraw();
    const hm = savedUpto.slice(11, 16);
    say(`${hm} 저장됨 (${what}) — 내려받기 폴더에 저장, 10분 안에 노빅스_체크 폴더와 인터넷(GitHub)으로 저절로 옮겨져요`);
    toast(`저장되었습니다 ✓ ${hm} — 10분 안에 인터넷(GitHub)에도 올라가요`);
    return true;
  }  $('wk_save').onclick = () => saveAll($('wk_who').value.trim(), msg => { $('wk_n').textContent = msg; });
  // MES 탭과 서로 맞춤: MES NO → 작업표 줄
  const byNo = {}; all.forEach(r => (String(r.mesNo || '').match(/\d+/g) || []).forEach(n => { const k = r.ym + '|' + n; (byNo[k] = byNo[k] || []).push(r); }));
  window.WK = {
    rows: k => byNo[k] || [], cur, st, diffOf, saveAll, toast, savedUpto: () => savedUpto, stamp,
    fromMes(k, p) {   // MES 탭에서 고친 것 → 그 MES 줄에 걸린 작업표 줄 (p: nu·b·n·d 중 바뀐 것만, who·when)
      for (const r of byNo[k] || []) {
        const c = cur(r), nv = {m: {...c.m}, nu: c.nu, memo: c.memo, who: p.who || c.who, when: p.when};
        if ('nu' in p && window.MS && MS.full(r)) nv.nu = p.nu; ['p', 'b', 'n', 's', 't', 'l', 'd'].forEach(x => { if (x in p) nv.m[x] = p[x]; });
        if (same(nv, base(r))) delete loc[r.key]; else loc[r.key] = nv;
      }
      keep(); draw();
    }
  };
  draw();
})();

// ---------- MES 탭: 1~N월 MES 출고 전부 — 수량·단가·판단(단가 소급·불량·이월)·변경 완료·메모를 고침, 작업표와 서로 맞춤 (2026-12-14 사용자) ----------
(() => {
  const el = document.getElementById('mes');
  const MS_T = ['단가 소급', '불량', '확인 필요', '다음 달로 넘김', '소급 계산 불일치', '반품 섞임'];   // 틀린 것 거르기 목록 = 작업표 '도구 판단'과 같은 이름 (2026-12-18)
  const FL = [['단가 소급', 32], ['불량', 1], ['이월', 2]];   // 작업표 고르기 칸과 똑같이 (단가 소급·불량·이월 + 변경 완료), 서로 같이 바뀜 (2026-12-14 사용자). 관세(8)·툴링비(16)·같은 제품(64)은 2026-12-22 사용자 요청으로 고르기에서 뺌 — 비트는 안 건드림
  const R = MESD.map(a => ({ym: +a[0], no: String(a[1]), date: a[2], g: a[3], cust: a[4], item: a[5], pn: a[6], line: a[7], proc: a[8], q0: a[9], u0: a[10], a0: a[11], lot: a[12], f0: a[13] || 0, verdict: a[14], mmemo: a[15], mwho: a[16] || '', kind: a[17] || '', bl: a[18] || '', six: a.slice(19, 25), ju: a[25] ?? null, ga: a[26] ?? null}));
  R.forEach(r => { r.key = r.ym + '|' + r.no; });
  const byKey = {}; R.forEach(r => { byKey[r.key] = r; });
  const LK = 'novix_mes_v1'; let loc = {}; try { loc = JSON.parse(localStorage.getItem(LK) || '{}'); } catch (e) { loc = {}; }
  const keep = () => { try { localStorage.setItem(LK, JSON.stringify(loc)); } catch (e) {} };
  const orig = r => ({q: r.q0, u: r.u0, f: r.f0, d: 0, memo: '', who: r.mwho, when: ''});   // 작업자 칸 = 처음엔 MES 담당자
  const SIX = ['사형', '자동', '금형 주조', '가공1(2공장)', '가공2(5공장)', '가공3(3공장)'];
  const sixOf = (r, a) => {   // 금액이 바뀌면 6칸도 새 금액 비율로 (합계가 새 금액 비율과 1원까지 같게, 끝수는 큰 칸에서)
    if (a === r.a0) return r.six; if (a === null || !r.a0) return r.six.map(() => null);
    const s = r.six.map(v => v || 0), tot = s.reduce((x, y) => x + y, 0); if (!tot) return r.six;
    const out = s.map(v => Math.round(v * a / r.a0)), diff = Math.round(tot * a / r.a0) - out.reduce((x, y) => x + y, 0);
    if (diff) { let im = 0; s.forEach((v, i) => { if (Math.abs(v) > Math.abs(s[im])) im = i; }); out[im] += diff; }
    return out.map((v, i) => r.six[i] === null && v === 0 ? null : v);
  };
  const base = r => { const s = MESC[r.key]; return s ? {...orig(r), ...s} : orig(r); };
  const cur = r => { const l = loc[r.key]; return l ? {...base(r), ...l} : base(r); };
  const AUTO_WHO = '재무팀';   // 작업표와 같음 — 담당자가 저절로 '재무팀'으로만 바뀐 것은 고친 게 아님 (2026-12-23)
  const same = (x, y) => x.q === y.q && x.u === y.u && (x.f | 0) === (y.f | 0) && (+!!x.d) === (+!!y.d) && (x.memo || '') === (y.memo || '') && ((x.who || '') === (y.who || '') || (x.who || '') === AUTO_WHO);
  const amt = (r, c) => (c.q === r.q0 && c.u === r.u0) ? r.a0 : (c.q === null || c.u === null ? null : Math.round(c.q * c.u));
  const links = r => window.WK ? WK.rows(r.key) : [];
  const nosOf = w => String(w.mesNo || '').match(/\d+/g) || [];
  const mesQ = w => nosOf(w).reduce((s, n) => s + ((byKey[w.ym + '|' + n] || {}).q0 || 0), 0);
  const full = w => nosOf(w).length > 0 && w.qq !== null && w.qq !== undefined && Math.abs(mesQ(w) - Math.abs(w.qq)) < 0.001;   // 작업표 줄 수량 = 걸린 MES 줄 수량 합 일 때만 단가를 서로 맞춤 (일부 수량만 다른 줄은 MES 단가 전체를 바꾸면 틀림)
  const st = r => { const c = cur(r), l = loc[r.key], su = window.WK ? WK.savedUpto() : ''; return {c, changed: !(c.q === r.q0 && c.u === r.u0 && (c.f | 0) === (r.f0 | 0) && !c.d && !c.memo), unsaved: !!l && !same(c, base(r)) && (!su || (l.when || '') > su), done: !!c.d, linked: links(r).length > 0}; };
  { let n = 0; for (const k of Object.keys(loc)) { const r = byKey[k]; if (r && same(cur(r), base(r))) { delete loc[k]; n++; } } if (n) keep(); }   // 이 PC 기억 중 바뀐 게 없는 흔적(담당자만 '재무팀')은 열 때 지움 (2026-12-23 사용자: 11월 364번)
  const fmt = v => v === null || v === undefined || v === '' ? '' : num2(v);
  const num = s => { const v = String(s).replace(/[,\s원]/g, ''); return v === '' ? null : (isNaN(Number(v)) ? undefined : Number(v)); };
  const months = [...new Set(R.map(r => r.ym))].sort();
  if (!R.length) { el.innerHTML = '<h2>MES</h2><p class="lead">달별 결과 페이지(ekfmsrj.html)에서 MES 표를 못 읽었습니다.</p>'; return; }
  const custs = [...new Set(R.map(r => r.cust).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'ko'));
  let selM = String(months[months.length - 1]), lim = 600, view = [];
  const mRange = m => { if (!m) return ['', '']; const y = +m.slice(0, 4), mo = +m.slice(4, 6), last = new Date(y, mo, 0).getDate(); return [`${m.slice(0, 4)}-${m.slice(4, 6)}-01`, `${m.slice(0, 4)}-${m.slice(4, 6)}-${String(last).padStart(2, '0')}`]; };
  const HF = {}, HT = {};   // MES '전체출고현황' 모양 (2026-12-23 사용자): 머리글 ▼ = 목록에서 골라 거르기, 머리글 글자 칸 = 글자로 거르기
  const MHD = [['NO', '', '', 'c'], ['출고일'], ['구분', 'g', 'dd'], ['고객사', 'cust', 'dd'], ['품목구분', 'kind', 'dd'], ['품명', 'item', 'tf'], ['품번', 'pn', 'tf'], ['라인구분', 'line', 'dd'], ['가공구분', 'proc', 'dd'], ['출고수량', '', '', 'n'], ['주조비', '', '', 'n'], ['가공비', '', '', 'n'], ['단가', '', '', 'n'], ['금액', '', '', 'n'], ['출고Lot', 'lot', 'tf'], ['메모'], ['담당자']];
  const MH = [...MHD.map(([h, k, ty]) => `<th>${ty === 'tf' ? `<input class="hf-t" data-k="${k}" placeholder="${h}">` : `<span class="hd">${h}${ty === 'dd' ? `<span class="hf-d" data-k="${k}" title="골라서 거르기">▼</span>` : ''}</span>`}</th>`),
    ...['틀린 것 (작업표)', '판단 (선택)', '변경 완료 (선택)', '노빅스 메모', '확인 담당'].map(h => `<th class="nv">${h}</th>`),
    ...['월', 'BL날짜'].map(h => `<th class="xc">${h}</th>`), ...SIX.map(h => `<th class="n xc">${h}</th>`), '<th class="xc">월마감 판정</th>', '<th class="xc">언제</th>'];
  el.innerHTML = `<div class="mes-crumb">■ <b>노빅스</b> / MES 출고현황(N) <span class="small muted">— ${mlab(months[0])}~${mlab(months[months.length - 1])} ${R.length.toLocaleString()}줄 · 노란 줄 = 수정한 줄 · 초록 줄 = 변경 완료 · 왼쪽 빨간 선 = 아직 손 안 댄 틀린 줄 · 왼쪽 주황 선 = 아직 저장 안 한 줄 · 출고수량·단가는 눌러서 고침</span></div>
  <div class="cards" id="ms_cards" style="display:none"></div>
  <div class="mes-tool"><div class="box"><select id="ms_g"><option value="">전체</option><option>국내</option><option>해외</option></select><input type="date" id="ms_d1"> ~ <input type="date" id="ms_d2"><button id="ms_go" title="조회">🔍</button><button class="xls" id="ms_xls" title="보이는 줄을 엑셀(CSV)로 받기">xls</button></div></div>
  <div class="tool"><input id="ms_who" type="hidden" value="재무팀">
   <select id="ms_m" title="달 바로 고르기"><option value="">달 바로 고르기</option>${months.map(m => `<option value="${m}">${mlab(m)}</option>`).join('')}<option value="*">전체 기간</option></select>
   <select id="ms_t" title="틀린 것 (작업표) 칸으로 거르기" style="border:2px solid var(--blue)"><option value="">틀린 것: 전부 보기</option><option value="*">틀린 것 있는 줄만</option>${MS_T.map(x => `<option value="${x}">${x}</option>`).join('')}<option value="-">틀린 것 없는 줄만</option><option value="#chg">수정한 줄만</option></select>
   <select id="ms_s"><option value="">전부</option><option value="bad">틀린 것 (작업표에 있는 줄)</option><option value="chg">수정한 줄</option><option value="done">변경 완료</option><option value="uns">저장 안 한 줄</option><option value="vd">월마감 판정 있는 줄</option></select>
   <input id="ms_q" placeholder="찾기 (고객사·품번·품명·Lot·NO·메모)">
   <button class="btn" id="ms_cols" title="월·BL날짜·라인별 금액 6칸·월마감 판정·언제">칸 더 보기 ▸</button>
   <button class="btn" id="ms_save" style="font-weight:700">전부 저장</button><button class="btn" id="ms_reset" title="이 PC 브라우저에만 기억된 MES 고친 것을 지우고 처음 상태로">이 PC 기억 지우기</button><span class="cnt" id="ms_n"></span></div>
  <div class="tw"><table class="wk nw compact mes" id="ms_tbl"><thead><tr>${MH.join('')}</tr></thead><tbody id="ms_b"></tbody></table></div>
  <div id="ms_more" style="margin:8px 0"></div>`;
  const $ = id => el.querySelector('#' + id), tb = $('ms_b');
  $('ms_who').value = '재무팀';
  $('ms_who').addEventListener('change', () => { const v = $('ms_who').value.trim(); try { localStorage.setItem('novix_who', v); } catch (e) {} const w = document.getElementById('wk_who'); if (w) w.value = v; });
  const tagOf = t => t === '단가 소급' ? 't-price' : t === '불량' ? 't-bad' : 't-chk';
  // 네모 칸 6개 → 고르기 칸 하나 (2026-12-18 사용자, 작업표와 같음). 저장 모양(f 비트)은 그대로, 고르기 칸에 없는 비트(예전 반품 4)는 건드리지 않음
  const FB = FL.reduce((s, [, b]) => s | b, 0);
  const kdSelM = f => { const on = FL.filter(([, b]) => f & b), multi = on.length > 1; return `<select class="kd${on.length ? ' on' : ''}"><option value="">— 선택 —</option>${multi ? `<option value="*" selected>${esc(on.map(([h]) => h).join('·'))}</option>` : ''}${FL.map(([h, b]) => `<option value="${b}"${!multi && (f & b) ? ' selected' : ''}>${h}</option>`).join('')}</select>`; };
  // 변경 완료도 고르기 칸 (2026-12-22 사용자, 작업표와 같음). 저장 모양(d = 0/1)은 그대로
  const dnSel = (on, attr) => `<select class="dn${on ? ' on' : ''}" ${attr} title="다 끝낸 줄은 '변경 완료'를 선택하세요 (다시 '— 선택 —'을 선택하면 풀림)"><option value="">— 선택 —</option><option value="1"${on ? ' selected' : ''}>변경 완료</option></select>`;
  function rowHtml(r, i) {
    const s = st(r), c = s.c, a = amt(r, c), L = links(r);
    const tags = L.map(w => `<span class="tag ${tagOf(w.tool)}" title="${esc(w.desc || '')}">${esc(w.tool)}</span>${w.tool === '단가 소급' && w.uD !== null ? ` <span class="small muted">영업 ${num2(w.uD)}</span>${full(w) ? '' : ` <b class="small" title="${num2(mesQ(w))}개 중 ${num2(Math.abs(w.qq || 0))}개만 단가가 다름 — MES 단가는 직접 판단해서 고치세요">일부만</b>`}` : ''}`).join('<br>');
    const red = L.length && !s.done && !s.changed ? ' style="box-shadow:inset 3px 0 0 #c0392b"' : '';
    // MES '전체출고현황' 칸 순서 그대로 (2026-12-23 사용자) → 오른쪽 파란 칸 = 노빅스 칸, 수량·단가는 글자처럼 보이다가 누르면 고칠 수 있음
    return `<tr data-i="${i}" data-k="${esc(r.key)}" class="${s.done ? 'wk-ok' : (s.changed ? 'wk-ch' : '')} ${s.unsaved ? 'wk-un' : ''}"${red}><td class="c">${esc(r.no)}</td><td>${esc(r.date)}</td><td class="c">${esc(r.g)}</td><td class="cu" title="${esc(r.cust)}">${esc(r.cust)}</td><td>${esc(r.kind)}</td><td class="nm" title="${esc(r.item)}">${esc(r.item)}</td><td class="pc" title="${esc(r.pn)}">${esc(r.pn)}</td><td>${esc(r.line)}</td><td>${esc(r.proc)}</td>`
      + `<td class="n"><input class="mq mesin" inputmode="decimal" value="${fmt(c.q)}" style="width:62px">${c.q !== r.q0 ? `<div class="small muted">원래 ${fmt(r.q0) || '빈칸'}</div>` : ''}</td>`
      + `<td class="n">${r.ju === null ? '' : won(r.ju)}</td><td class="n">${r.ga === null ? '' : won(r.ga)}</td>`
      + `<td class="n"><input class="mu mesin" inputmode="decimal" value="${fmt(c.u)}">${c.u !== r.u0 ? `<div class="small muted">원래 ${fmt(r.u0) || '빈칸'}</div>` : ''}</td>`
      + `<td class="n">${a === null ? '' : won(a)}${a !== r.a0 ? `<div class="small muted">원래 ${r.a0 === null ? '빈칸' : won(r.a0)}</div>` : ''}</td>`
      + `<td>${esc(r.lot)}</td><td class="cut" title="${esc(r.mmemo)}">${esc(r.mmemo)}</td><td>${esc(r.mwho)}</td>`
      + `<td class="tg nv">${tags}</td><td class="nv">${kdSelM(c.f | 0)}</td><td class="cb nv">${dnSel(c.d, 'data-d="1"')}</td>`
      + `<td class="nv"><input class="memo" value="${esc(c.memo || '')}" placeholder="메모"></td><td class="nv"><input class="who" value="${esc(c.when ? (c.who || '') : '')}" placeholder="—" style="width:72px"></td>`
      + `<td class="xc">${mlab(r.ym)}</td><td class="xc">${esc(r.bl)}</td>`
      + (() => { const sx = sixOf(r, a); return sx.map((v, k) => `<td class="n xc">${v === null || v === undefined ? '' : won(v)}${v !== r.six[k] && r.six[k] !== null ? `<div class="small muted">원래 ${won(r.six[k])}</div>` : ''}</td>`).join(''); })()
      + `<td class="small wr xc">${esc(r.verdict)}</td><td class="small muted xc">${esc(c.when || '')}</td></tr>`;
  }
  // 틀린 것 (작업표) 칸으로 거르기 (2026-12-18 사용자: 단가 소급을 고르면 단가 소급만) — * = 틀린 것 있는 줄, - = 없는 줄
  const tTool = (r, tt) => { if (tt === '#chg') return st(r).changed;   /* 수정한 줄만 (2026-12-23 사용자: '틀린 것' 칸에서 바로 고르게) */ const L = links(r); return tt === '*' ? L.length > 0 : tt === '-' ? !L.length : L.some(w => w.tool === tt); };
  const inRange = r => { const d1 = $('ms_d1').value, d2 = $('ms_d2').value; return (!d1 || r.date >= d1) && (!d2 || r.date <= d2); };
  const BLANK = '__빈칸__';   // ▼ 목록의 '(빈칸)' = 빈 칸만 ('전체'는 '') (2026-12-23)
  const hfOk = (r, skip) => Object.entries(HF).every(([k, v]) => k === skip || !v || String(r[k] ?? '') === (v === BLANK ? '' : v)) && Object.entries(HT).every(([k, v]) => !v || String(r[k] ?? '').toLowerCase().includes(v.toLowerCase()));
  const rowOk = skip => {   // 거르기 전부 — skip = 그 ▼ 칸만 빼고 (▼ 목록 수를 엑셀처럼 다른 거르기를 한 줄로 셈, 2026-12-23)
    const g = $('ms_g').value, sv = $('ms_s').value, q = $('ms_q').value.trim().toLowerCase(), tt = $('ms_t').value;
    return r => inRange(r) && (!g || r.g === g) && hfOk(r, skip) && (!tt || tTool(r, tt))
      && (!q || [r.cust, r.pn, r.item, r.lot, r.no, r.mmemo, cur(r).memo, cur(r).who].join(' ').toLowerCase().includes(q))
      && (() => { if (!sv) return true; const s = st(r); return sv === 'bad' ? s.linked : sv === 'chg' ? s.changed : sv === 'done' ? s.done : sv === 'uns' ? s.unsaved : !!r.verdict; })();
  };
  function filt() {
    return R.filter(rowOk())
      .sort((a, b) => (b.date || '').localeCompare(a.date || '') || ((parseFloat(a.no) || 0) - (parseFloat(b.no) || 0)));   // MES처럼 최근 출고일 위, 같은 날은 NO 순
  }
  const mbOn = () => {};   // 달 단추 대신 날짜 범위 (2026-12-23 MES 모양)
  function draw(keepLim) {
    if (!keepLim) lim = 600;
    view = filt();
    tb.innerHTML = view.slice(0, lim).map(rowHtml).join('') || '<tr><td colspan="34" class="muted">없음</td></tr>';
    $('ms_more').innerHTML = view.length > lim ? `<button class="btn" id="ms_morebtn">다음 ${Math.min(600, view.length - lim)}줄 더 보기 (지금 ${lim} / ${view.length}줄)</button>` : '';
    count(); mbOn();
  }
  function count() {
    let lk = 0, ch = 0, dn = 0, un = 0; const byT = {};
    for (const r of R) { const s = st(r); if (s.linked) { lk++; links(r).forEach(w => { byT[w.tool] = (byT[w.tool] || 0) + 1; }); } if (s.changed) ch++; if (s.done) dn++; if (s.unsaved) un++; }
    { const S = $('ms_t'), base = R.filter(r => inRange(r)), lab = {'': '틀린 것: 전부 보기', '*': '틀린 것 있는 줄만', '-': '틀린 것 없는 줄만', '#chg': '수정한 줄만'};   // 고르기 목록에 고른 달 줄 수
      [...S.options].forEach(o => { const n = o.value === '' ? base.length : base.filter(r => tTool(r, o.value)).length; o.textContent = (lab[o.value] || o.value) + ' (' + n + ')'; }); }
    $('ms_n').textContent = `${view.length}줄 보임 · 틀린 것 ${lk} · 수정한 줄 ${ch} · 변경 완료 ${dn} · 저장 안 한 줄 ${un}`;
    const nD = R.filter(r => r.g === '국내').length;
    $('ms_cards').innerHTML = `<div class="card"><div class="k">MES 출고 줄</div><div class="v">${R.length}줄</div><div class="s">국내 ${nD} · 해외 ${R.length - nD} (달별 결과 페이지의 MES 표)</div></div>`
      + `<div class="card red"><div class="k">틀린 것 (작업표에 걸린 MES 줄)</div><div class="v">${lk}줄</div><div class="s">${Object.entries(byT).map(([k, n]) => esc(k) + ' ' + n).join(' · ') || '없음'}<br>왼쪽 빨간 선 = 아직 손 안 댄 줄</div></div>`
      + `<div class="card ${ch ? 'org' : ''}"><div class="k">수정한 줄</div><div class="v">${ch}줄</div><div class="s">수량·단가·구분·메모를 바꾼 줄 (노란 줄)</div></div>`
      + `<div class="card ${dn ? 'grn' : ''}"><div class="k">변경 완료</div><div class="v">${dn}줄</div><div class="s">저장 안 한 줄 ${un}</div></div>`;
  }
  function applyTo(k, p, who, when) {   // 작업표에서 바꾼 것 → MES 줄 (nu = 바꿀 단가, b = 불량, n = 이월, d = 변경 완료)
    const r = byKey[k]; if (!r) return;
    const c = cur(r), nv = {q: c.q, u: c.u, f: c.f | 0, d: c.d ? 1 : 0, memo: c.memo || '', who: who || c.who || '', when};
    if ('nu' in p) nv.u = p.nu === '' || p.nu === null ? r.u0 : Number(p.nu);
    if ('b' in p) nv.f = p.b ? (nv.f | 1) : (nv.f & ~1);
    if ('n' in p) nv.f = p.n ? (nv.f | 2) : (nv.f & ~2);
    if ('p' in p) nv.f = p.p ? (nv.f | 32) : (nv.f & ~32);
    if ('s' in p) nv.f = p.s ? (nv.f | 64) : (nv.f & ~64);
    if ('t' in p) nv.f = p.t ? (nv.f | 8) : (nv.f & ~8);
    if ('l' in p) nv.f = p.l ? (nv.f | 16) : (nv.f & ~16);
    if ('d' in p) nv.d = p.d ? 1 : 0;
    if (same(nv, base(r))) delete loc[k]; else loc[k] = nv;
  }
  function edit(tr) {
    const r = view[+tr.dataset.i], prev = cur(r);
    let q = num(tr.querySelector('input.mq').value), u = num(tr.querySelector('input.mu').value); if (q === undefined) q = prev.q; if (u === undefined) u = prev.u;
    const kv = tr.querySelector('select.kd').value, f = kv === '*' ? (prev.f | 0) : (((prev.f | 0) & ~FB) | (kv ? +kv : 0));
    const d = tr.querySelector('select[data-d]').value === '1' ? 1 : 0;
    const top = $('ms_who').value.trim(); let who = tr.querySelector('input.who').value.trim(); if (!who || (who === (prev.who || '') && top)) who = top || who;   // 고친 사람 = 지금 작업자
    const nv = {q, u, f, d, memo: tr.querySelector('input.memo').value.trim(), who, when: WK.stamp()};
    if (same(nv, base(r))) delete loc[r.key]; else loc[r.key] = nv;
    // 작업표에도 바로 (바뀐 것만): 단가 → 바꿀 단가, 불량 → 불량, 이월 → 이월, 변경 완료 → 변경 완료. 같은 작업표 줄에 걸린 다른 MES 줄도 같이
    const p = {};
    if (nv.u !== prev.u) p.nu = (nv.u === r.u0 || nv.u === null) ? '' : nv.u;
    if ((nv.f & 1) !== (prev.f & 1)) p.b = nv.f & 1 ? 1 : 0;
    if ((nv.f & 2) !== (prev.f & 2)) p.n = nv.f & 2 ? 1 : 0;
    if ((nv.f & 32) !== (prev.f & 32)) p.p = nv.f & 32 ? 1 : 0;
    if ((nv.f & 64) !== (prev.f & 64)) p.s = nv.f & 64 ? 1 : 0;
    if ((nv.f & 8) !== (prev.f & 8)) p.t = nv.f & 8 ? 1 : 0;
    if ((nv.f & 16) !== (prev.f & 16)) p.l = nv.f & 16 ? 1 : 0;
    if (nv.d !== (prev.d ? 1 : 0)) p.d = nv.d;
    const L = links(r);
    if (Object.keys(p).length && L.length) {
      WK.fromMes(r.key, {...p, who, when: nv.when});
      L.forEach(w => { const p2 = {...p}; if (!full(w)) delete p2.nu; nosOf(w).forEach(n => { const k2 = w.ym + '|' + n; if (k2 !== r.key) applyTo(k2, p2, who, nv.when); }); });
    }
    keep(); draw(true);
  }
  tb.addEventListener('change', e => { const tr = e.target.closest('tr[data-i]'); if (tr) edit(tr); });
  const fixRange = () => { const a = $('ms_d1'), b = $('ms_d2'); if (a.value && b.value && a.value > b.value) [a.value, b.value] = [b.value, a.value]; };   // 시작일이 끝일보다 늦으면 서로 바꿈 (2026-12-23)
  ['ms_g', 'ms_s', 'ms_t'].forEach(id => $(id).addEventListener('change', () => draw())); ['ms_d1', 'ms_d2'].forEach(id => $(id).addEventListener('change', () => { fixRange(); draw(); })); $('ms_q').addEventListener('input', () => draw());
  { const [a0, b0] = mRange(selM); $('ms_d1').value = a0; $('ms_d2').value = b0; }   // 처음 = 마지막 달
  $('ms_m').addEventListener('change', () => { const m = $('ms_m').value, ds = R.map(r => r.date).filter(Boolean).sort(); if (m === '*') { $('ms_d1').value = ds[0]; $('ms_d2').value = ds[ds.length - 1]; } else if (m) { const [a1, b1] = mRange(m); $('ms_d1').value = a1; $('ms_d2').value = b1; } draw(); });
  $('ms_go').onclick = () => { fixRange(); draw(); };
  el.querySelector('#ms_tbl thead').addEventListener('input', e => { if (e.target.classList.contains('hf-t')) { HT[e.target.dataset.k] = e.target.value; draw(); } });
  { let pop = null; const shut = () => { if (pop) { pop.remove(); pop = null; } };   // ▼ 목록 (2026-12-23: Esc·같은 ▼ 다시 누르기 = 닫기, 목록 수 = 다른 거르기를 한 뒤의 줄, '(빈칸)' 고르기)
    document.addEventListener('keydown', e => { if (e.key === 'Escape') shut(); });
    document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('#mes .hf-d'), was = pop ? pop.dataset.k : null; if (pop && !(e.target.closest && e.target.closest('.hf-pop'))) shut(); if (!b || was === b.dataset.k) return;
      const k = b.dataset.k, cnt = {}; R.filter(rowOk(k)).forEach(r => { const v = String(r[k] ?? ''); cnt[v] = (cnt[v] || 0) + 1; }); if (HF[k]) { const cv = HF[k] === BLANK ? '' : HF[k]; if (!(cv in cnt)) cnt[cv] = 0; }
      pop = document.createElement('div'); pop.className = 'hf-pop'; pop.dataset.k = k; pop.innerHTML = `<div data-v="" class="${!HF[k] ? 'on' : ''}">전체</div>` + Object.keys(cnt).sort((x, y) => x.localeCompare(y, 'ko')).map(v => { const dv = v === '' ? BLANK : v; return `<div data-v="${esc(dv)}" class="${HF[k] === dv ? 'on' : ''}">${esc(v || '(빈칸)')} (${cnt[v]})</div>`; }).join('');
      const rc = b.getBoundingClientRect(); pop.style.left = Math.max(4, Math.min(rc.left, innerWidth - 230)) + 'px'; pop.style.top = (rc.bottom + 4) + 'px'; document.body.appendChild(pop);
      pop.onclick = ev => { const it = ev.target.closest('div[data-v]'); if (!it) return; HF[k] = it.dataset.v; shut(); el.querySelectorAll('.hf-d').forEach(x => x.classList.toggle('on', !!HF[x.dataset.k])); draw(); }; }); }
  $('ms_xls').onclick = () => { const line = a => a.map(v => '"' + String(v ?? '').replace(/"/g, '""') + '"').join(','); const H = ['NO', '출고일', '구분', '고객사', '품목구분', '품명', '품번', '라인구분', '가공구분', '출고수량', '주조비', '가공비', '단가', '금액', '출고Lot', '메모', '담당자', '틀린 것', '판단', '변경 완료', '노빅스 메모', '확인 담당'];
    const rows = view.map(r => { const c = cur(r); return [r.no, r.date, r.g, r.cust, r.kind, r.item, r.pn, r.line, r.proc, c.q, r.ju, r.ga, c.u, amt(r, c), r.lot, r.mmemo, r.mwho, links(r).map(w => w.tool).join(' · '), FL.filter(([, b]) => (c.f | 0) & b).map(([h]) => h).join('·'), c.d ? '변경 완료' : '', c.memo || '', c.when ? c.who : '']; });
    const csv = '\ufeff' + [line(H), ...rows.map(line)].join('\r\n'); const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([csv], {type: 'text/csv'})); a.download = 'MES출고현황_노빅스.csv'; document.body.appendChild(a); a.click(); a.remove(); };
  el.querySelectorAll('button.msm').forEach(b => b.onclick = () => { selM = b.dataset.m; draw(); });
  $('ms_more').addEventListener('click', e => { if (e.target.id === 'ms_morebtn') { lim += 600; draw(true); } });
  // 칸 더 보기 / 줄이기 (2026-12-18) — 고른 것은 그 PC에 기억
  const colsSet = on => { $('ms_tbl').classList.toggle('compact', !on); $('ms_cols').textContent = on ? '칸 줄이기 ◂' : '칸 더 보기 ▸'; try { localStorage.setItem('novix_mes_cols', on ? '1' : ''); } catch (e) {} };
  $('ms_cols').onclick = () => colsSet($('ms_tbl').classList.contains('compact'));
  try { if (localStorage.getItem('novix_mes_cols')) colsSet(true); } catch (e) {}
  $('ms_save').onclick = () => WK.saveAll($('ms_who').value.trim(), msg => { $('ms_n').textContent = msg; });
  $('ms_reset').onclick = () => { const n = Object.keys(loc).length; if (!n) { alert('이 PC에 기억된 MES 고친 것이 없습니다 (처음 상태).'); return; } if (!confirm(`이 PC 브라우저에 기억된 MES ${n}줄을 지우고 처음 상태로 돌릴까요?\n(작업표 쪽 기억과 노빅스_체크 폴더에 저장한 파일은 그대로 남습니다)`)) return; loc = {}; keep(); draw(); };
  window.MS = {
    fromWork(w, prev, now) {   // 작업표에서 바꾼 것 → 그 줄의 MES NO 들 (바뀐 것만)
      const p = {}; if (String(prev.nu ?? '') !== String(now.nu ?? '') && full(w)) p.nu = now.nu;   // 일부 수량 줄은 MES 단가를 안 바꿈
      ['p', 'b', 'n', 's', 't', 'l', 'd'].forEach(x => { if ((+!!prev.m[x]) !== (+!!now.m[x])) p[x] = +!!now.m[x]; });
      if (!Object.keys(p).length) return;
      (String(w.mesNo || '').match(/\d+/g) || []).forEach(n => applyTo(w.ym + '|' + n, p, now.who, now.when));
      keep(); draw(true);
    },
    items: () => R.filter(r => cur(r).when).map(r => { const c = cur(r); return {key: r.key, ym: r.ym, no: r.no, date: r.date, g: r.g, cust: r.cust, pn: r.pn, item: r.item, lot: r.lot, q0: r.q0, u0: r.u0, a0: r.a0, q: c.q, u: c.u, a: amt(r, c), f: c.f | 0, d: c.d ? 1 : 0, memo: c.memo || '', who: c.who || '', when: c.when}; }),
    redraw: () => draw(true), full
  };
  draw();
})();

// ---------- 매출액 (아마란스와 맞춤) ----------
(() => {
  const el = document.getElementById('amr');
  if (!AMR) { el.innerHTML = `<h2>매출액 (아마란스)</h2><p class="lead">아마란스 대조 결과(아마란스_매출대조.json)가 없습니다. '아마란스_매출대조.ps1'을 실행하세요.</p>`; return; }
  const A = AMR.months, ok = A.filter(x => x.status === '맞음'), part = A.filter(x => x.partial);
  const stTag = x => x.status === '맞음' ? '<span class="tag t-ok">일치</span>' : (x.partial ? '<span class="tag t-chk">분개장에 아직 다 안 들어옴</span>' : '<span class="tag t-bad">설명 안 된 차이 있음</span>');
  const sumOk = (f) => sum(A.filter(x => !x.partial), f);
  let h = `<h2>매출액</h2>
  ${part.length ? `<div class="box"><b>${part.map(x => x.m + '월').join(', ')}</b>은 받은 분개장에 그달 전표가 아직 다 안 들어 있어 맞춰 보지 못했습니다 — 그달 자동전표까지 들어간 분개장을 다시 받아(그 달만 받아도 됨) '법인카드 마감(이화성)\\장부(분개장·거래처원장)' 폴더에 넣고 다시 만들면 맞춰 봅니다.</div>` : ''}
  <div class="cards">
   <div class="card grn"><div class="k">국내매출 (아마란스, ${ok.length ? ok[0].m + '~' + ok[ok.length - 1].m + '월' : ''})</div><div class="v">${won(sumOk(x => x.dom.amr))}원</div><div class="s">매출 마감 ${won(sumOk(x => x.dom.ours))}원 + 이유 ${won(sumOk(x => x.dom.diff))}원</div></div>
   <div class="card grn"><div class="k">해외매출 (아마란스)</div><div class="v">${won(sumOk(x => x.exp.amr))}원</div><div class="s">회계 수출 파일 ${won(sumOk(x => x.exp.ours))}원</div></div>
   <div class="card blue"><div class="k">매출액 합계 (아마란스)</div><div class="v">${won(sumOk(x => x.dom.amr + x.exp.amr))}원</div><div class="s">국내 + 해외</div></div>
   <div class="card ${A.some(x => !x.partial && x.status !== '맞음') ? 'red' : 'grn'}"><div class="k">아마란스와 일치</div><div class="v">${ok.length} / ${A.length - part.length}달 일치</div><div class="s">${part.length ? part.map(x => x.m + '월').join(', ') + ' 분개장 기다림' : '모든 달 맞춰 봄'}</div></div>
  </div>
  <h3>달마다</h3><div class="tw" style="display:inline-block;max-width:100%"><table class="fit cen"><thead><tr><th>월</th><th class="n">국내매출 (아마란스)</th><th class="n">해외매출 (아마란스)</th><th class="n">합계 (아마란스)</th><th class="c">일치</th><th class="n">매출 마감 국내매출</th><th class="n">국내 차이 (이유)</th><th class="n">회계 해외매출</th><th class="n">해외 차이</th><th class="n">설명 안 됨</th><th>사람이 정한 것</th></tr></thead><tbody>`;
  for (const x of A) {
    const p = x.partial;
    h += `<tr><td class="c">${x.m}월</td><td class="n">${p ? '<span class="muted">(' + won(x.dom.amr) + ')</span>' : won(x.dom.amr)}</td><td class="n">${p ? '<span class="muted">(' + won(x.exp.amr) + ')</span>' : won(x.exp.amr)}</td><td class="n">${p ? '' : won(x.dom.amr + x.exp.amr)}</td><td class="c">${stTag(x)}</td><td class="n">${won(x.dom.ours)}</td><td class="${cls(p ? 0 : x.dom.diff)}">${p ? '' : won(x.dom.diff) + ` <span class="small muted">(${x.dom.why.length}건)</span>`}</td><td class="n">${won(x.exp.ours)}</td><td class="${cls(p ? 0 : x.exp.diff)}">${p ? '' : won(x.exp.diff)}</td><td class="n">${p ? '' : (x.dom.unexplained || x.exp.unexplained ? '<b class="neg">' + won(x.dom.unexplained + x.exp.unexplained) + '</b>' : '0')}</td><td class="small c">${x.notes.length ? x.notes.length + '건' : ''}</td></tr>`;
  }
  h += `</tbody></table></div><p class="small muted">괄호 안 금액 = 아직 다 안 들어온 분개장의 금액(참고). 국내 차이 = 아마란스 − 매출 마감, 아래 달별 표에서 이유를 한 줄씩 볼 수 있습니다.</p>
  <h3>달별 자세히</h3><div class="mon" id="am"></div><div id="ab"></div>`;
  el.innerHTML = h;
  const am = el.querySelector('#am'), ab = el.querySelector('#ab');
  am.innerHTML = A.map(x => `<button data-m="${x.m}">${x.m}월</button>`).join('');
  const steps = (title, startLbl, x, endLbl) => {
    let s = `<h3>${title}</h3><div class="tw"><table class="steps"><thead><tr><th>단계</th><th>거래처</th><th class="n">금액 (원)</th><th class="c">설명</th></tr></thead><tbody><tr class="start"><td>출발: ${startLbl}</td><td></td><td class="n">${won(x.ours)}</td><td></td></tr>`;
    for (const w of x.why) s += `<tr class="${w.red ? 'l2' : ''}"><td>${w.red ? '<span class="tag t-bad">설명 안 됨</span>' : esc(w.kind)}</td><td>${esc(w.cust)}</td><td class="${cls(w.a)}">${won(w.a)}</td><td class="why">${esc(w.text)}</td></tr>`;
    if (!x.why.length) s += `<tr><td colspan="4" class="muted">차이 없음</td></tr>`;
    const t = x.ours + sum(x.why, w => w.a);
    s += `<tr class="end"><td>도착: ${endLbl}</td><td></td><td class="n">${won(x.amr)}</td><td>${Math.abs(t - x.amr) < 1 ? (x.unexplained ? '<b class="neg">설명 안 된 ' + won(x.unexplained) + '원 포함</b>' : '일치') : '<b class="neg">계산 불일치!</b>'}</td></tr></tbody></table></div>`;
    return s;
  };
  function draw(m) {
    const x = A.find(y => y.m === m); am.querySelectorAll('button').forEach(b => b.classList.toggle('on', Number(b.dataset.m) === m));
    let s = `<div class="box">${x.m}월: ${stTag(x)} · 아마란스 국내매출 <b>${won(x.dom.amr)}</b>원 · 해외매출 <b>${won(x.exp.amr)}</b>원 · 합계 <b>${won(x.dom.amr + x.exp.amr)}</b>원${x.check ? `<br><b class="neg">${esc(x.check)}</b>` : ''}</div>`;
    if (x.partial) s += `<p class="lead">받은 분개장(${x.jfile ? esc(x.jfile) + ', 받은 때 ' + esc(x.jexp) : '그 달이 든 파일 없음'})에 ${x.m}월 전표가 아직 다 안 들어 있습니다(국내 ${won(x.dom.amr)}원, 해외 ${won(x.exp.amr)}원만 있음). 그달 자동전표까지 들어간 분개장을 받으면 맞춰 봅니다.</p>`;
    else s += steps('국내매출', '매출 마감 국내매출 (MES·일별마감·세금계산서 마감)', x.dom, '아마란스 국내매출') + steps('해외매출', '회계 수출 파일 해외매출', x.exp, '아마란스 국외매출');
    if (x.notes.length) s += `<h3>맞추려고 사람이 정한 것</h3><div class="box"><ul>${x.notes.map(n => `<li><b>${esc(n.side)}</b> — ${esc(n.text)}</li>`).join('')}</ul></div>`;
    ab.innerHTML = s;
  }
  am.onclick = e => { const b = e.target.closest('button'); if (b) draw(Number(b.dataset.m)); };
  draw((ok.length ? ok[ok.length - 1] : A[A.length - 1]).m);
})();

// ---------- 단가 소급 ----------
(() => {
  const el = document.getElementById('price');
  el.innerHTML = `<h2>단가 소급 — MES 단가와 계산서 단가가 다른 것</h2><p class="lead">같은 출고를 1개씩 짝지어 보니 수량은 맞는데 단가만 다른 것입니다. <b>계산서 단가</b>(영업이 실제로 청구한 단가)가 맞는 단가이고, <b>소급분</b> = 수량 × (계산서 단가 − MES 단가). 노빅스에 넣을 때 이 표를 그대로 쓰면 됩니다.</p>`;
  makeTable(el, [
    {h: '월', v: r => mlab(r.ym)}, {h: '거래처', v: r => r.cust}, {h: '품번', v: r => r.pn}, {h: '품명', v: r => r.item},
    {h: '수량', v: r => r.q, n: 1, sum: 1}, {h: 'MES 단가', v: r => r.um, n: 1, f: v => num2(v)}, {h: '계산서 단가(맞는 단가)', v: r => r.ud, n: 1, f: v => `<b>${num2(v)}</b>`}, {h: '1개당 차이', v: r => r.per, n: 1, f: v => num2(v)},
    {h: '소급분', v: r => r.a, n: 1, sum: 1}, {h: '근거 · 설명', v: r => r.judge, w: 1}, {h: 'MES NO', v: r => r.mesNo}, {h: '일별마감 행', v: r => r.dayRows}
  ], priceRows, {key: 'p', total: 1, file: '단가소급_MES단가다름'});
})();

// ---------- 불량 ----------
(() => {
  const el = document.getElementById('bad');
  el.innerHTML = `<h2>불량</h2><p class="lead">① 영업 자료에 <b>'불량대체'(무상, 0원)</b>로 적힌 것을 MES는 금액으로 넣었거나, MES 출고가 빠진 것 → MES를 고칠 것.</p>`;
  makeTable(el, [
    {h: '월', v: r => mlab(r.ym)}, {h: '거래처', v: r => r.cust}, {h: '품번', v: r => r.pn}, {h: '품명', v: r => r.item},
    {h: '불량 수량', v: r => r.q, n: 1, sum: 1}, {h: 'MES 1개 금액', v: r => r.um, n: 1, f: v => num2(v)}, {h: '금액 (영업 − MES)', v: r => r.a, n: 1, sum: 1},
    {h: '내용', v: r => r.why, w: 1}, {h: 'MES에는', v: r => r.mes, w: 1}, {h: '영업 자료에는', v: r => r.day, w: 1}, {h: 'MES NO', v: r => r.mesNo}, {h: '일별마감 행', v: r => r.dayRows}
  ], badRows, {key: 'b', total: 1, file: '불량_불량대체'});
  const d2 = document.createElement('div'); d2.innerHTML = `<h3>② 불량 반품 — 물건이 통째로 돌아온 것 (원래 단가 그대로 마이너스)</h3><p class="lead">영업 자료에 마이너스로 적힌 반품입니다. MES는 반품을 적지 않으니 정상이고, 소급이 아니라 반품입니다. 비고에 '가공 전·후' 등이 적혀 있으면 불량 반품입니다.</p>`; el.appendChild(d2);
  makeTable(d2, [{h: '월', v: r => mlab(r.ym)}, {h: '거래처', v: r => r.cust}, {h: '품목', v: r => r.items}, {h: '줄 수', v: r => r.n, n: 1, sum: 1}, {h: '돌아온 수량', v: r => r.q, n: 1, sum: 1}, {h: '금액', v: r => r.a, n: 1, sum: 1}, {h: '날짜', v: r => r.dates}, {h: '영업 비고', v: r => r.note, w: 1}, {h: '확인', v: r => r.mix, w: 1}], retRows, {key: 'r', total: 1, file: '불량반품'});
  const d3 = document.createElement('div'); d3.innerHTML = `<h3>③ 불량 클레임 — 불량 때문에 돈으로 깎아 준 것</h3>`; el.appendChild(d3);
  makeTable(d3, [{h: '월', v: r => mlab(r.ym)}, {h: '거래처', v: r => r.cust}, {h: '품목', v: r => r.item}, {h: '일별마감 행', v: r => r.row}, {h: '날짜', v: r => r.date}, {h: '금액', v: r => r.a, n: 1, sum: 1}, {h: '영업 비고', v: r => r.note, w: 1}], claimRows, {key: 'c', total: 1, file: '불량클레임'});
})();

// ---------- 확인 필요 ----------
(() => {
  const el = document.getElementById('chk');
  el.innerHTML = `<h2>확인 필요 — 영업에 물어볼 것</h2><p class="lead">단가·불량으로 설명이 안 되는 것입니다. 짐작하지 않고 그대로 모았습니다.</p><h3>① MES와 영업 자료가 안 맞는 것</h3>`;
  const d1 = document.createElement('div'); el.appendChild(d1);
  makeTable(d1, [{h: '월', v: r => mlab(r.ym)}, {h: '거래처', v: r => r.cust}, {h: '품번', v: r => r.pn}, {h: '품명', v: r => r.item}, {h: '무엇이 다른가', v: r => r.why, w: 1}, {h: '금액 (영업 − MES)', v: r => r.a, n: 1, sum: 1}, {h: 'MES에는', v: r => r.mes, w: 1}, {h: '영업 자료에는', v: r => r.day, w: 1}, {h: 'MES NO', v: r => r.mesNo}, {h: '일별마감 행', v: r => r.dayRows}], chkRows, {key: 'q', total: 1, file: '확인필요'});
  const d2 = document.createElement('div'); d2.innerHTML = `<h3>② 영업 소급 줄 중 판 수량과 못 맞춘 것 · 1개당 금액이 큰 것</h3>`; el.appendChild(d2);
  makeTable(d2, [{h: '월', v: r => mlab(r.ym)}, {h: '거래처', v: r => r.cust}, {h: '품목', v: r => (r.item + ' ' + (r.pn || '')).trim()}, {h: '일별마감 행', v: r => r.row}, {h: '비고', v: r => r.note}, {h: '금액', v: r => r.a, n: 1, sum: 1}, {h: '맞춰 본 결과', v: r => r.match, w: 1}, {h: '판단', v: r => r.judge, w: 1}], retroBad, {key: 'x', total: 1, file: '소급근거_확인'});
  const d3 = document.createElement('div'); d3.innerHTML = `<h3>③ 소급 줄들과 섞여 적힌 마이너스 줄 (불량 반품이 맞는지)</h3>`; el.appendChild(d3);
  makeTable(d3, [{h: '월', v: r => mlab(r.ym)}, {h: '거래처', v: r => r.cust}, {h: '품목', v: r => r.items}, {h: '금액(그 거래처 반품 전체)', v: r => r.a, n: 1}, {h: '확인할 것', v: r => r.mix, w: 1}], mixRows, {key: 'y', file: '소급섞인반품_확인'});
  const d4 = document.createElement('div'); d4.innerHTML = `<h3>④ 영업 자료에만 있고 다음 달로 넘긴 줄 — 이번 달 MES 출고가 없음</h3><p class="lead">이번 달 매출이 아니라(다음 달 계산서) 위 계단 금액에는 안 들어갑니다. 다음 달에도 MES에 '지난달 출고'로 안 나오므로 MES 출고 입력이 빠졌는지 확인할 것.</p>`; el.appendChild(d4);
  makeTable(d4, [{h: '월', v: r => mlab(r.ym)}, {h: '거래처', v: r => r.cust}, {h: '품번', v: r => r.pn}, {h: '품명', v: r => r.item}, {h: '수량', v: r => r.q, n: 1, sum: 1}, {h: '금액', v: r => r.a, n: 1, sum: 1}, {h: '내용', v: r => r.why, w: 1}, {h: '영업 자료에는', v: r => r.day, w: 1}, {h: '일별마감 행', v: r => r.dayRows}], nextRows, {key: 'z', total: 1, file: '다음달로넘긴줄_MES없음'});
})();

// ---------- 영업 소급 줄 점검 ----------
(() => {
  const el = document.getElementById('retro');
  el.innerHTML = `<h2>영업 소급 줄 점검 — 불량을 소급으로 넣지 않았나?</h2><p class="lead">진짜 소급 = (예전에 판 수량) × (1개당 단가 차이), 1개당 차이는 보통 제품값의 몇 %. 일별마감 지난 시트에서 판 수량(판 것 − 반품, 불량대체·이월 빼고)을 도구가 직접 세어 맞췄습니다. 불량을 소급으로 넣었다면 1개당 금액이 제품값 전체이거나 수량이 안 맞습니다.</p>`;
  makeTable(el, [{h: '월', v: r => mlab(r.ym)}, {h: '거래처', v: r => r.cust}, {h: '품목', v: r => (r.item + ' ' + (r.pn || '')).trim()}, {h: '일별마감 행', v: r => r.row}, {h: '비고', v: r => r.note || (r.lowU ? '(표시 없음 — 단가가 아주 작아 소급으로 봄)' : '')}, {h: '소급 수량', v: r => r.q, n: 1}, {h: '1개당 차이', v: r => r.u, n: 1, f: v => num2(v)}, {h: '소급 금액', v: r => r.a, n: 1, sum: 1}, {h: '제품 1개 값', v: r => r.price, n: 1}, {h: '제품값의 %', v: r => r.ratio, n: 1, f: v => v === null || v === undefined ? '' : (v * 100).toFixed(1) + '%'}, {h: '판 수량과 일치', v: r => r.match, w: 1}, {h: '판단', v: r => r.judge, w: 1, f: v => `<span class="tag ${/^★/.test(v) ? 't-chk' : 't-ok'}">${esc(v)}</span>`}], retroRows, {key: 'r', total: 1, file: '영업소급줄_점검'});
})();

// ---------- MES와 매출 대조 (해외) (2026-12-18 사용자: 국내·해외로 나눔) ----------
//   출발 = MES 그달 '해외' 출고 금액 → 이유별로 더하고 빼서 → 도착 = 회계 수출 파일 해외매출 (달별 결과 페이지 '해외매출'·'이월매출' 표)
(() => {
  const el = document.getElementById('ovs');
  const OV = OVSD.filter(m => inY(m.ym));
  if (!OV.length) { el.innerHTML = '<h2>MES와 매출 대조 (해외)</h2><p class="lead">달별 결과 페이지(ekfmsrj.html)에서 해외매출 표를 못 읽었습니다.</p>'; return; }
  const JP = c => /SHINKO|SINKO|JS\s*TECH|신코|코마츠/i.test(c || '');   // 1~8월 회계는 'SINKO IND LTD'
  const ATL = c => /ATLAS|아트라스|아틀라스/i.test(c || '');
  // 관세·툴링은 MES에 안 넣음 → 물건 없는 청구, 정상 (2026-12-18 사용자). 회계에 관세·툴링(기타매출)으로 적혔거나 인보이스에 '툴링·관세' 글자가 있는 것만.
  //   이름 끝 'TA'만으로는 툴링이 아님 — 4~7월 DSM26xx-ALnTA 대부분은 앨리슨 HOUSING CENTER 실제 출고(MES 완제품, Lot = 인보이스 번호)
  const TOOL = r => /기타/.test(r.kind || '') || /툴링|관세|tooling|tariff/i.test(r.inv || '');
  const ST = [['prev', '① 지난달 출고분', '지난달 MES에 출고로 적힌 물건을 이번 달 선적·매출로 잡음 → 더함'],
    ['carry', '② 다음 달로 이월', '이번 달 MES 출고인데 선적(BL)이 다음 달이거나 회계 면장 번호가 회색 → 다음 달 매출이라 뺌 (이월매출 표)'],
    ['jp', '③ 신코·코마츠', '영업 자료가 국내영업 일별마감이라 국내 탭에서 1대1 비교 — 여기서는 회계 금액만 더함'],
    ['atl', '③-2 아트라스콥코 (국·해외)', 'MES는 해외 출고지만 세금계산서로 거래 → 매출 마감에서 국내매출로 들어감 → 해외에서는 뺌'],
    ['etc', '④ 관세·툴링·기타 (물건 없음)', '관세·툴링은 MES에 넣지 않음(정상) → 더함'],
    ['ret', '⑤ 반품·불량환입', '고품 회수 등 마이너스 매출 (MES에는 반품이 없음)'],
    ['rate', '⑥ 환율 차이', 'MES는 내부 고정 환율(1달러 약 1,350원)로 금액을 적고, 회계는 선적일 환율 → 차이 (정상)'],
    ['price', '⑦ 단가 차이 — 확인할 것', 'MES 단가 ≠ 인보이스 단가 (외화로 비교, 1개당 1원 넘게 다름) → MES 단가 확인', 1],
    ['pair', '⑦-2 MES 짝 섞임 — 확인할 것', 'MES 금액 ÷ 외화가 내부 환율에서 20% 넘게 벗어남 → MES 출고Lot에 다른 인보이스 물건이 섞였거나 번호를 잘못 적음. 어느 MES 줄인지는 아래 인보이스 표 \'내용\' 칸에 적음', 1],
    ['lateo', '⑦-3 다음 달 MES에 늦게 입력 — 확인할 것', '이번 달 인보이스 물건인데 MES에는 다음 달 출고로 적힘(출고Lot에 이 인보이스 번호) → 이번 달 매출이 맞음, 더함', 1],
    ['rnd', '⑧ 끝수 차이', '1개당 1원 안쪽 — 단가 끝자리(소수점) 차이 (정상)'],
    ['nomes', '⑨ MES 출고 없음 — 확인할 것', '회계에 이번 달 제품 매출이 있는데 MES 출고와 짝이 없고 지난달 출고분도 아님 → MES 입력 확인', 1],
    ['latei', '⑩-0 지난달 인보이스 늦은 입력 — 확인할 것', '지난달 인보이스 물건을 MES에 이번 달 출고로 늦게 적음(출고Lot에 지난달 인보이스 번호, 지난달 매출에 이미 들어감) → 뺌', 1],
    ['unk', '⑩ 어디에도 안 맞은 MES 출고 — 확인할 것', 'MES 해외 출고 중 이번 달 회계에도, 이월매출 표에도 없는 금액 → 확인', 1]];
  const allRows = [];
  // 인보이스 번호 열쇠: 'DSM2606-AL03, 6월 25일 출하분' → '2606-AL3' (앞 0·뒤 글 무시), 글자 없이 적은 Lot('DSM2606-03TA')은 숫자만으로 맞춤 (2026-12-18)
  const IKm = s => String(s || '').toUpperCase().match(/DSM\s*(\d{4})-([A-Z]*)0*(\d+)([A-Z]*)/);
  const IK = s => { const x = IKm(s); return x ? x[1] + '-' + x[2] + x[3] + x[4] : ''; };
  const sameInv = (lot, inv) => { const a = IKm(lot), b = IKm(inv); if (!a || !b) return false; return a[1] === b[1] && a[3] === b[3] && a[4] === b[4] && (a[2] === b[2] || !a[2]); };
  const ymAdd = (ym, d) => { let y = Math.floor(ym / 100), mo = ym % 100 + d; if (mo < 1) { y--; mo = 12; } if (mo > 12) { y++; mo = 1; } return y * 100 + mo; };
  const isCar = a => /이월/.test(String(a[18] || ''));
  const amt = L => L.reduce((s, a) => s + (Number(a[11]) || 0), 0), qty = L => L.reduce((s, a) => s + (Number(a[9]) || 0), 0);
  const near = (x, y) => Math.abs(x - y) <= Math.max(1000, Math.abs(y) * 0.001);
  const nos = L => L.map(a => a[1]).join('·'), lots = L => [...new Set(L.map(a => String(a[12]).replace(/^'/, '').split(',')[0].trim()))].join('·');
  // MES 화면에서 바로 찾게 출고일·품번·품명·수량·금액으로 적음 — 결과 파일 NO(83·100…)는 MES 화면 번호와 달라 못 찾음 (2026-12-21 사용자)
  const ds = s => { const p = String(s || '').split('-'); return p.length === 3 ? `${+p[1]}/${+p[2]}` : String(s || ''); };
  const md = a => `${ds(a[2])} 출고 품번 ${a[6]} ${a[5]} ${won(a[9])}개 ${won(a[11])}원`;
  const mdesc = L => L.map(md).join(' · '), lotsF = L => [...new Set(L.map(a => String(a[12]).replace(/^'/, '').trim()))].join(' / ');
  const cw = c => String(c || '').toLowerCase().replace(/[^a-z가-힣]/g, '').slice(0, 5);
  const sub = (L, t) => {   // 금액 합이 t에 맞는 줄 묶음 (가장 가까운 것, 22줄까지)
    L = L.slice().sort((x, y) => y[11] - x[11]).slice(0, 22); const suf = []; for (let i = L.length - 1, s = 0; i >= 0; i--) { s += Number(L[i][11]) || 0; suf[i] = s; }
    let best = null; const go = (i, s, p) => { if (p.length && near(s, t) && (!best || Math.abs(s - t) < best.d)) best = {d: Math.abs(s - t), p: p.slice()}; if (i >= L.length || s > t + 1000 || s + suf[i] < t - 1000) return; p.push(L[i]); go(i + 1, s + (Number(L[i][11]) || 0), p); p.pop(); go(i + 1, s, p); };
    go(0, 0, []); return best ? best.p : null; };
  const res = OV.map(m => {
    const mesT = MESD.filter(a => +a[0] === +m.ym && a[3] === '해외').reduce((s, a) => s + (Number(a[11]) || 0), 0);
    const R = {}, cnt = {};   // 내부 환율 = 통화마다 'MES 금액 ÷ 외화'가 가장 많이 나온 값 (달러 1,350 · 엔 8.5)
    m.sum.forEach(r => { if (r.cur && r.cur !== 'KRW' && r.fx && r.ma && !JP(r.cust) && !TOOL(r)) { const v = r.cur === 'JPY' ? Math.round(r.ma / r.fx * 10) / 10 : Math.round(r.ma / r.fx); (cnt[r.cur] = cnt[r.cur] || {})[v] = (cnt[r.cur][v] || 0) + 1; } });
    for (const c in cnt) R[c] = +Object.entries(cnt[c]).sort((x, y) => y[1] - x[1])[0][0];
    const carryA = m.carry.reduce((s, c) => s + (c.a || 0), 0);
    const atlA = MESD.filter(a => +a[0] === +m.ym && a[3] === '해외' && ATL(a[4])).reduce((s, a) => s + (Number(a[11]) || 0), 0) - m.sum.filter(r => ATL(r.cust)).reduce((s, r) => s + (r.ma || 0), 0);   // 해외매출 표에 없는 아트라스 MES 출고
    const run = drop => {   // drop = 짝이 섞여 MES 금액이 두 번 붙은 인보이스 (그 MES 금액은 세지 않음)
      const b = {}, rows = []; ST.forEach(([k]) => { b[k] = 0; }); let mSum = 0;
      for (const r of m.sum) {
        const k = r.krw || 0, ma = r.ma || 0, o = {ym: m.ym, inv: r.inv, bl: r.bl, cust: r.cust, cur: r.cur, fx: r.fx, rate: r.rate, krw: r.krw, mq: r.mq, ma: r.ma, mr: null, pd: null, rd: null, err: r.err, judge: ''};
        if (JP(r.cust)) { b.jp += k; o.judge = '신코·코마츠 (국내 탭)'; }
        else if (/반품|불량/.test(r.kind || '')) { b.ret += k; o.judge = '반품·불량환입'; }
        else if (TOOL(r)) { b.etc += k; o.judge = '관세·툴링 등'; if (ma) o.err = ['결과 페이지가 MES 금액 ' + won(ma) + '원을 붙였지만 관세·툴링은 MES에 안 넣음 → 세지 않음', o.err].filter(Boolean).join(' / '); }
        // 8월 DSM2607-SM04 = 결과 페이지가 '전월 출고분으로 봄' → 지난달 출고분 (2026-12-18)
        else if (!ma) { if (/전월/.test(r.gubun || '') || /전월 출고분/.test(r.err || '')) { b.prev += k; o.judge = '지난달 출고분'; } else { b.nomes += k; o.judge = 'MES 출고 없음'; } }
        else if (drop.has(r)) { b.pair += k; o.judge = '짝 섞임'; }
        else {
          mSum += ma; const Rc = R[r.cur]; let base = null, mq2 = r.mq || 0, part = '', note = '';
          if (r.cur !== 'KRW' && Rc && r.fx) { base = Math.round(r.fx * Rc); o.pd = base - ma; o.rd = k - base; o.mr = ma / r.fx; b.rate += o.rd; } else o.pd = k - ma;
          // MES가 인보이스보다 적을 때: 인보이스 일부가 지난달 MES(이월)에 있거나(9월 DSM2608-AM03), 다음 달 MES에 늦게 적힘(6월 DSM2606-AL03 → 7월 MES) (2026-12-18)
          if (o.pd >= 1 && IK(r.inv)) {
            const pv = MESD.filter(a => +a[0] === ymAdd(m.ym, -1) && a[3] === '해외' && isCar(a) && sameInv(a[12], r.inv)), pa = amt(pv);
            const nx = MESD.filter(a => +a[0] === ymAdd(m.ym, 1) && a[3] === '해외' && !isCar(a) && sameInv(a[12], r.inv)), na = amt(nx);
            if (pa && near(o.pd, pa)) { b.prev += pa; o.pd -= pa; mq2 += qty(pv); part = '일부 지난달 출고'; note = `인보이스 일부(${won(qty(pv))}개 ${won(pa)}원)는 지난달 ${mlab(ymAdd(m.ym, -1))} MES에 출고로 적힘 (지난달 MES: ${mdesc(pv)} — 지난달 이월매출 표에 있던 것) → 지난달 출고분으로 셈, 정상`; }
            else if (na && near(o.pd, na)) { b.lateo += na; o.pd -= na; mq2 += qty(nx); part = 'MES 늦은 입력'; note = `${won(qty(nx))}개(${won(na)}원)를 MES에 다음 달 ${mlab(ymAdd(m.ym, 1))} 출고로 늦게 적음 (다음 달 MES: ${mdesc(nx)}, 출고Lot '${lotsF(nx)}') → 매출은 이번 달이 맞고 MES 입력 달만 늦음`; }
            if (part && base !== null) o.mr = (base - o.pd) / r.fx;
          }
          const small = mq2 && Math.abs(o.pd) / Math.abs(mq2) < 1, mix = o.mr !== null && R[r.cur] && Math.abs(o.mr / R[r.cur] - 1) > 0.2;
          if (Math.abs(o.pd) >= 1) b[small ? 'rnd' : (mix ? 'pair' : 'price')] += o.pd;
          o.judge = Math.abs(o.pd) < 1 || small ? (part || (Math.abs(o.pd) < 1 ? '일치' : '끝수 차이')) : (mix ? '짝 섞임' : '단가 다름');
          if (mix && Math.abs(o.pd) >= 1 && base !== null) {   // 짝 섞임: 어느 MES 줄이 잘못인지 적음
            const own = MESD.filter(a => +a[0] === +m.ym && a[3] === '해외' && sameInv(a[12], r.inv));
            if (o.pd < 0) {   // MES가 더 많음 (6월 TA): 외화 ÷ MES 1개 값 = 인보이스 개수
              const u = r.mq ? ma / r.mq : 0, n = u ? base / u : 0, n0 = Math.round(n);
              note = (u && Math.abs(n - n0) < 0.02 && n0 > 0 && n0 < r.mq)
                ? `인보이스는 ${won(n0)}개(외화 ${num2(r.fx)} ÷ MES 1개 값 ${won(u)}원/${won(Rc)}원)인데, MES에는 이 인보이스로 ${won(r.mq)}개(${won(ma)}원)가 적힘${own.length ? ` (MES: ${mdesc(own)}, 출고Lot '${lotsF(own)}')` : ''} → ${won(r.mq - n0)}개(${won(-o.pd)}원)는 다른 인보이스 물건 — MES 출고Lot 번호·수량을 해외영업에 확인`
                : `MES 금액이 인보이스보다 ${won(-o.pd)}원 많음${own.length ? ` (MES: ${mdesc(own)}, 출고Lot '${lotsF(own)}')` : ''} → MES 출고Lot에 다른 인보이스 물건이 섞였는지 확인`;
            } else {   // MES가 더 적음 (7월 AL06): 같은 거래처 이번 달 MES 중 다른 번호로 적혀 이월로 빠진 줄에서 금액이 맞는 묶음을 찾음
              const cand = MESD.filter(a => +a[0] === +m.ym && a[3] === '해외' && isCar(a) && cw(a[4]) === cw(r.cust) && !sameInv(a[12], r.inv) && Number(a[11]) > 0);
              const hit = sub(cand, o.pd);
              note = hit
                ? `MES 출고Lot에 다른 번호 '${lotsF(hit)}'로 적혀 다음 달 이월로 빠진 ${hit.length}줄(${mdesc(hit)} — 합 ${won(qty(hit))}개 ${won(amt(hit))}원)이 금액으로 이 인보이스 몫과 맞음 → 이 ${hit.length}줄의 MES 출고Lot을 이 인보이스 번호 '${r.inv}'에 맞게 고쳐야 함 (그러면 이번 달 이월매출 표에서도 빠짐)`
                : `MES 금액이 인보이스보다 ${won(o.pd)}원 적음 → 이 인보이스 물건이 MES에 다른 번호로 적혔는지 확인`;
            }
          }
          if (note) o.err = [note, o.err].filter(Boolean).join(' / ');
        }
        rows.push(o);
      }
      b.atl = -atlA; b.carry = -carryA; b.unk = -(mesT - mSum - carryA - atlA);
      // 지난달 인보이스 물건을 이번 달 MES에 늦게 적은 줄 (7월 MES 44번 'DSM2606-AL03, 6월 25일 출하분') — 이번 달 회계에 그 번호가 없고, 안 맞은 금액 안에서만 (2026-12-18)
      const yy = String(m.ym).slice(2), keys = m.sum.map(r => r.inv);
      const late = MESD.filter(a => +a[0] === +m.ym && a[3] === '해외' && !isCar(a) && !JP(a[4]) && !ATL(a[4]) && IKm(a[12]) && IKm(a[12])[1] < yy && !keys.some(v => sameInv(a[12], v)));
      const lateA = amt(late);
      if (lateA && b.unk <= -lateA + 1) { b.latei = -lateA; b.unk += lateA;
        late.forEach(a => rows.push({ym: m.ym, inv: String(a[12]).replace(/^'/, ''), bl: '', cust: a[4], cur: '', fx: null, rate: null, krw: null, mq: Number(a[9]) || 0, ma: Number(a[11]) || 0, mr: null, pd: null, rd: null, judge: 'MES 늦은 입력',
          err: `MES ${mlab(m.ym)} ${md(a)}(출고Lot '${lotsF([a])}')은 출고Lot이 지난달 인보이스 번호 → 지난달 물건을 이번 달에 늦게 입력, 매출은 지난달에 이미 들어감 (지난달 인보이스 표에 같은 금액이 'MES 늦은 입력'으로 있음)`})); }
      return {b, rows};
    };
    // 1차로 세고, MES 금액이 실제 출고보다 넘치게 세어졌으면(같은 MES 금액이 두 인보이스에 붙음, 5월 AL01·AL1TA) 넘친 만큼만 겹친 쪽을 빼고 다시 셈 (2026-12-18)
    let rr = run(new Set());
    if (rr.b.unk >= 1) {
      let over = rr.b.unk; const g = {}, drop = new Set();
      m.sum.forEach(r => { if (r.ma && !JP(r.cust) && !TOOL(r)) (g[r.ma] = g[r.ma] || []).push(r); });
      const off = r => (R[r.cur] && r.fx) ? Math.abs(r.ma / r.fx / R[r.cur] - 1) : 9;
      Object.values(g).filter(L => L.length > 1).flatMap(L => L.sort((x, y) => off(x) - off(y)).slice(1)).sort((x, y) => y.ma - x.ma).forEach(r => { if (r.ma <= over + 1) { drop.add(r); over -= r.ma; } });
      if (drop.size) rr = run(drop);
    }
    const b = rr.b; allRows.push(...rr.rows);
    m.carry.forEach(c => allRows.push({ym: m.ym, inv: c.inv, bl: c.bl, cust: c.cust, cur: '', fx: c.fx, rate: c.rate, krw: c.krw, mq: c.q, ma: c.a, mr: null, pd: null, rd: null, err: c.why, judge: '다음 달 이월'}));
    const end = m.sum.reduce((s, r) => s + (r.krw || 0), 0), calc = mesT + ST.reduce((s, [k]) => s + b[k], 0);
    const sumOv = (S.find(x => +x.ym === +m.ym) || {}); const kS = Object.keys(sumOv).find(x => x.startsWith('해외매출 원화')); const moa = kS ? Number(String(sumOv[kS]).replace(/[^\d\-]/g, '')) : null;
    return {ym: m.ym, mesT, b, end, ok: Math.round(calc - end) === 0 && Math.abs(b.unk) < 1, moa, R, nSum: m.sum.length, nCar: m.carry.length};
  });
  const tot = k => res.reduce((s, x) => s + x.b[k], 0);
  const nPrice = allRows.filter(r => r.judge === '단가 다름').length, nBad = allRows.filter(r => r.judge === 'MES 출고 없음').length;
  let h = `<h2>MES와 매출 대조 (해외) — MES 해외 출고에서 출발해 회계 해외매출까지</h2>
  <p class="lead">공장에서 나간 기록(MES 해외 출고)과 회계 수출 파일(인보이스·선적일 환율)을 인보이스마다 맞춰 봤습니다. MES는 내부 고정 환율로 금액을 적어서 환율 차이는 정상이고, <b>단가 차이</b>·<b>MES 출고 없음</b>·<b>어디에도 안 맞은 출고</b>만 확인할 것입니다(노란 줄). 신코·코마츠는 '국내' 탭에서 영업 일별마감과 1대1로 비교합니다.</p>
  <div class="cards">
   <div class="card grn"><div class="k">회계 해외매출 (${mRange})</div><div class="v">${won(res.reduce((s, x) => s + x.end, 0))}원</div><div class="s">회계 수출 파일 · 인보이스 ${res.reduce((s, x) => s + x.nSum, 0)}줄</div></div>
   <div class="card"><div class="k">MES 해외 출고 (${mRange})</div><div class="v">${won(res.reduce((s, x) => s + x.mesT, 0))}원</div><div class="s">MES 내부 고정 환율 금액 (신코·코마츠 빼고)</div></div>
   <div class="card ${nPrice ? 'org' : 'grn'}"><div class="k">단가 차이 (MES 단가 ≠ 인보이스)</div><div class="v">${nPrice}건 · ${won(tot('price'))}원</div><div class="s">외화로 비교해 1개당 1원 넘게 다른 인보이스</div></div>
   <div class="card ${nBad || res.some(x => Math.abs(x.b.unk) >= 1) ? 'red' : 'grn'}"><div class="k">MES 출고 없음 · 안 맞은 출고</div><div class="v">${nBad}건 · ${won(tot('unk'))}원</div><div class="s">0이면 MES 해외 출고가 회계·이월에 모두 맞음</div></div>
  </div>
  <h3>달마다</h3><div class="tw"><table class="nw cen"><thead><tr><th>월</th><th class="n">MES 해외 출고</th>${ST.map(([, l]) => `<th class="n">${esc(l.replace(/ — 확인할 것/, ''))}</th>`).join('')}<th class="n">회계 해외매출</th><th class="c">맞음</th><th class="n">매출 마감 해외매출</th></tr></thead><tbody>`;
  for (const x of res) h += `<tr><td class="c">${mlab(x.ym)}</td><td class="n">${won(x.mesT)}</td>${ST.map(([k, , , w]) => `<td class="${cls(x.b[k])}"${w && Math.abs(x.b[k]) >= 1 ? ' style="background:var(--yel)"' : ''}>${x.b[k] ? won(x.b[k]) : ''}</td>`).join('')}<td class="n"><b>${won(x.end)}</b></td><td class="c">${x.ok ? '<span class="tag t-ok">일치</span>' : '<span class="tag t-bad">확인</span>'}</td><td class="n">${x.moa === null ? '' : won(x.moa)}${x.moa !== null && Math.round(x.moa - x.end) !== 0 ? ' <b class="neg">다름</b>' : ''}</td></tr>`;
  h += `<tr class="tot"><td class="c">합계</td><td class="n">${won(res.reduce((s, x) => s + x.mesT, 0))}</td>${ST.map(([k]) => `<td class="${cls(tot(k))}">${tot(k) ? won(tot(k)) : ''}</td>`).join('')}<td class="n">${won(res.reduce((s, x) => s + x.end, 0))}</td><td></td><td class="n">${won(res.reduce((s, x) => s + (x.moa || 0), 0))}</td></tr></tbody></table></div>
  <h3>달별 계단</h3><div class="mon" id="om"></div><div id="ob"></div>
  <h3 id="ovs_inv">인보이스별 — 위 '판단' 고르기로 단가 다름·이월 등만 볼 수 있음</h3>`;
  el.innerHTML = h;
  const om = el.querySelector('#om'), ob = el.querySelector('#ob');
  om.innerHTML = res.map(x => `<button data-y="${x.ym}">${mlab(x.ym)}</button>`).join('');
  function draw(ym) {
    const x = res.find(y => y.ym === ym); om.querySelectorAll('button').forEach(b0 => b0.classList.toggle('on', Number(b0.dataset.y) === ym));
    const rt = Object.entries(x.R).map(([c, v]) => `${c} ${c === 'JPY' ? v : won(v)}원`).join(' · ');
    let s = `<div class="tw"><table class="steps"><thead><tr><th>단계</th><th class="n">금액 (원)</th><th class="c">설명</th></tr></thead><tbody><tr class="start"><td>출발: MES ${mlab(ym)} 해외 출고</td><td class="n">${won(x.mesT)}</td><td>MES에 ${mlab(ym)} 출고로 적힌 해외 줄 (MES 내부 환율 ${esc(rt || '—')})</td></tr>`;
    for (const [k, l, d, w] of ST) if (Math.abs(x.b[k]) >= 1 || !w) s += `<tr class="${w && Math.abs(x.b[k]) >= 1 ? 'l2' : ''}"><td>${esc(l)}</td><td class="${cls(x.b[k])}">${won(x.b[k])}</td><td>${esc(d)}</td></tr>`;
    s += `<tr class="end"><td>도착: 회계 ${mlab(ym)} 해외매출</td><td class="n">${won(x.end)}</td><td>${x.ok ? '일치' : '<b class="neg">확인 필요</b>'} — 회계 수출 파일 인보이스 ${x.nSum}줄 · 다음 달 이월 ${x.nCar}줄</td></tr></tbody></table></div>`;
    ob.innerHTML = s;
  }
  om.onclick = e => { const b0 = e.target.closest('button'); if (b0) draw(Number(b0.dataset.y)); };
  draw(res[res.length - 1].ym);
  const box = document.createElement('div'); el.appendChild(box);
  const tg = v => `<span class="tag ${v === '일치' || v === '일부 지난달 출고' ? 't-ok' : (v === '단가 다름' || v === 'MES 출고 없음') ? 't-bad' : v === '끝수 차이' ? 't-price' : 't-chk'}">${esc(v)}</span>`;
  makeTable(box, [
    {h: '월', v: r => mlab(r.ym)}, {h: '인보이스', v: r => r.inv}, {h: 'BL날짜', v: r => r.bl}, {h: '고객사', v: r => r.cust}, {h: '판단', v: r => r.judge, f: v => tg(v)},
    {h: '통화', v: r => r.cur}, {h: '외화', v: r => r.fx, n: 1, f: v => v === null || v === undefined ? '' : num2(v)}, {h: '회계 환율', v: r => r.rate, n: 1, f: v => v === null || v === undefined ? '' : num2(v)},
    {h: '회계 원화', v: r => r.krw, n: 1, sum: 1}, {h: 'MES 수량', v: r => r.mq, n: 1}, {h: 'MES 금액', v: r => r.ma, n: 1, sum: 1},
    {h: 'MES 환율 (금액÷외화)', v: r => r.mr, n: 1, f: v => v === null || v === undefined ? '' : num2(v)}, {h: '단가 차이', v: r => r.pd, n: 1, sum: 1}, {h: '환율 차이', v: r => r.rd, n: 1, sum: 1},
    {h: '내용', v: r => r.err, w: 1}
  ], allRows, {key: 'o', total: 1, file: '해외_MES_회계_대조', sel: {h: '판단', v: r => r.judge}});
})();

// ---------- 달별 계단 ----------
(() => {
  const el = document.getElementById('bridge');
  el.innerHTML = `<h2>달별 계단 — MES 금액에서 출발해 영업 매출까지</h2><p class="lead">MES는 '언제 나갔나', 영업은 '언제 계산서를 끊었나'라 금액이 다릅니다. 이유별로 더하고 빼면 영업 매출과 일치합니다. 노란 줄(⑧)만 진짜 다른 것입니다.</p><div class="mon" id="bm"></div><div id="bb"></div>`;
  const bm = el.querySelector('#bm'), bb = el.querySelector('#bb');
  bm.innerHTML = D.map(m => `<button data-y="${m.ym}">${mlab(m.ym)}</button>`).join('');
  function draw(ym) {
    const m = D.find(x => x.ym === ym); bm.querySelectorAll('button').forEach(b => b.classList.toggle('on', Number(b.dataset.y) === ym));
    const tot = m.mesTot + sum(m.steps, s => s.amount);
    let h = `<div class="box">일별마감 파일: ${esc(m.dailyFolder)} 폴더 '${esc(m.dailyFile)}' ${esc(m.dailySheet)} 시트 · MES ${m.mesRows}줄 · 일별마감 ${m.dailyRows}줄 · 짝 ${m.counts.all}개 (같음 ${m.counts.same} · 다르지만 정상 ${m.counts.ok} · 확인 ${m.counts.check}) · 만든 때 ${esc(m.made)}</div>
      <div class="tw"><table class="steps"><thead><tr><th>단계</th><th class="n">금액 (원)</th><th class="c">설명</th></tr></thead><tbody><tr class="start"><td>출발: MES ${mlab(ym)} 국내 출고</td><td class="n">${won(m.mesTot)}</td><td>MES에 ${mlab(ym)} 출고로 적힌 국내 ${m.mesRows}줄 (신코·코마츠 포함)</td></tr>`;
    for (const s of m.steps) h += `<tr class="${s.lvl === 2 ? 'l2' : ''}"><td>${esc(s.label)}</td><td class="${cls(s.amount)}">${won(s.amount)}</td><td>${esc(s.desc)}</td></tr>`;
    h += `<tr class="end"><td>도착: 영업 ${mlab(ym)} 매출</td><td class="n">${won(tot)}</td><td>${Math.abs(tot - m.saleTot) < 1 ? '일치' : '<b class="neg">불일치!</b>'} — 국내 ${won(m.saleDom)} + 신코·코마츠 ${won(m.saleJp)}</td></tr></tbody></table></div>`;
    const keys = m.steps.map(s => s.key);
    h += `<h3>거래처별</h3><div class="tw"><table class="nw"><thead><tr><th>거래처</th><th class="n">MES 출고</th>${m.steps.map(s => `<th class="n">${esc(s.short)}</th>`).join('')}<th class="n">영업 매출</th><th class="c">일치</th></tr></thead><tbody>`;
    for (const c of m.custs) { const t = c.mes + sum(keys, k => c.b[k] || 0); h += `<tr><td>${esc(c.name)}${c.dname && c.dname !== c.name ? `<div class="small muted">영업: ${esc(c.dname)}</div>` : ''}</td><td class="n">${won(c.mes)}</td>${keys.map(k => `<td class="${cls(c.b[k] || 0)}">${c.b[k] ? won(c.b[k]) : ''}</td>`).join('')}<td class="n">${won(c.sale)}</td><td class="c">${Math.abs(t - c.sale) < 1 ? '일치' : '<b class="neg">불일치</b>'}</td></tr>`; }
    h += `</tbody></table></div>`;
    bb.innerHTML = h;
  }
  bm.onclick = e => { const b = e.target.closest('button'); if (b) draw(Number(b.dataset.y)); };
  draw(months[months.length - 1]);
})();

// ---------- 매출 마감 결과 ----------
(() => {
  const el = document.getElementById('close');
  let h = `<h2>매출 마감 결과 (해외·국내)</h2><p class="lead">해외는 회계 수출 파일, 국내는 MES · 일별마감 · 세금계산서 3자 비교로 마감한 결과입니다. 자세한 표는 아래 페이지에 있습니다.</p>
  <div class="box"><b><a href="index.html">매출 마감 결과 (index.html)</a></b> — 1~${mlab(months[months.length - 1])} 해외매출·국내매출·이월매출·출하금액변동·세금계산서 오류·오류목록을 한 페이지에<br><b><a href="정리.html">정리 (정리.html)</a></b> — 지금까지 정한 기준 · 대표 보고 매출 · 확인 기다리는 것 · 매달 하는 순서</div>
  <h3>달별 결과 페이지</h3><div class="mon">${D.map(m => `<a class="btn" href="${m.ym}/ekfmsrj.html">${mlab(m.ym)} 결과</a>`).join('')}</div>`;
  if (S.length) { const hs = Object.keys(S[0]).filter(k => k !== 'm' && k !== 'ym' && !/결과|만든/.test(k)); h += `<h3>월별 요약 (매출 마감 결과에서 가져옴)</h3><div class="tw"><table class="nw"><thead><tr>${hs.map(k => `<th>${esc(k)}</th>`).join('')}</tr></thead><tbody>${S.map(r => `<tr>${hs.map(k => `<td class="${/\d/.test(r[k]) && k !== '월' ? 'n' : ''}">${esc(r[k])}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`; }
  el.innerHTML = h;
})();

// ---------- 쓰는 법 · 말 풀이 ----------
document.getElementById('help').innerHTML = `<h2>쓰는 법</h2><div class="box"><ol>
<li>위 메뉴에서 보고 싶은 것을 누릅니다. 표마다 <b>찾기</b>(거래처·품번·품명), <b>달</b>, <b>거래처</b>로 고를 수 있습니다.</li>
<li><b>엑셀로 받기</b>를 누르면 지금 보이는 줄만 엑셀(CSV)로 받습니다 — 노빅스에 올리거나 보고서에 붙일 때 씁니다.</li>
<li><b>단가 소급</b> 탭 = 노빅스에 넣을 정확한 단가·소급분. <b>불량</b> 탭 = MES에서 고칠 것. <b>확인 필요</b> 탭 = 영업에 물어볼 것.</li>
<li><b>칸 폭</b> = 표 제목 칸(출고일·고객사·품명 등) 오른쪽 경계를 마우스로 끌면 줄였다 늘였다 할 수 있음. 경계를 두 번 누르면 원래 폭. 정한 폭은 그 PC 브라우저에 기억됨. 긴 글자는 '…'로 줄고, 마우스를 올리면 전체가 보임.</li>
<li><b>MES</b> 탭 = 1월부터 MES 출고 줄 전부를 MES '전체출고현황'과 같은 모양으로 (2026-12-23): 칸 순서가 MES와 같고(주조비·가공비 포함), 검은 머리글의 ▼ = 목록에서 골라 거르기(목록 = 다른 거르기를 한 뒤 남은 값과 줄 수, '(빈칸)' = 빈 칸만, 같은 ▼를 다시 누르거나 Esc = 닫기), 품명·품번·출고Lot 머리글 칸 = 글자로 거르기, 가운데 줄 = 국내·해외 / 날짜 ~ 날짜 / 🔍 / xls(보이는 줄을 엑셀로 받기). 처음엔 마지막 달, 다른 달은 '달 바로 고르기'. 최근 출고일이 위. 오른쪽 파란 칸이 노빅스 칸: 틀린 것(작업표에 걸린 줄 — 아직 손 안 댄 줄은 왼쪽 빨간 선)·판단(단가 소급·불량·이월 중 선택 — 불량 반품도 '불량')·변경 완료('변경 완료' 선택)·노빅스 메모·확인 담당(고친 줄만, 처음엔 '재무팀'). 출고수량·단가는 글자처럼 보이지만 누르면 고칠 수 있고, 고치면 금액이 다시 계산됨. MES 단가를 고치면 작업표 '바꿀 단가'도, 작업표에서 바꾸면 MES 단가도 같이 바뀜(작업표 줄 수량이 MES 줄 수량과 같을 때만 — 일부 수량만 다른 줄은 직접 판단). 고른 판단·변경 완료도 서로 같이 바뀜. 저장은 같은 '전부 저장' 파일 하나(엑셀 'MES 수정' 시트).</li>
<li><b>MES와 매출 대조</b> 탭 아래 <b>작업표</b> = 회사 사람들이 한 줄씩 구분(단가 소급·불량·이월 중 선택 — 불량 반품도 '불량')·변경 완료('변경 완료' 선택)·바꿀 단가·메모·담당자를 남기는 곳. 적는 대로 그 PC에 기억되고, <b>전부 저장</b>을 누르면 묻지 않고 '내려받기' 폴더에 '노빅스_작업_재무팀.json'으로 바로 저장(화면 아래 알림). 동기화 도구가 10분 안에 <code>국내 해외 노빅스개발\\노빅스_체크</code> 폴더로 옮기고 인터넷(GitHub)에 올림 → 다음에 노빅스를 만들 때 모두에게 보임(엑셀 '사람 체크' 시트). 담당자는 처음엔 '재무팀'.</li>
<li><b>메모</b> = 작업표·MES 탭의 메모 칸을 누르면 그 칸 아래에 작은 메모 창이 떠서 메모 전체를 줄 바꿔 읽을 수 있고, 거기서 바로 고칠 수도 있음. <b>확인</b>(또는 Enter) = 넣고 닫기, <b>취소</b>(또는 Esc) = 안 바꾸고 닫기. 창 밖을 누르거나 표를 굴려도 넣고 닫힘, 창이 열린 채 다른 줄 메모를 누르면 그 줄 메모로 바뀜. 메모는 한 줄 글이라 줄 바꿈은 띄어쓰기로 들어감.</li>
<li>영업이 확인해 준 것(같은 제품·LME 단가 변경 등)은 <code>국내 해외 노빅스개발\\MES_영업_확인.csv</code>에 한 줄씩 적으면 다음에 만들 때 반영됩니다.</li>
<li>새 달이 끝나면 '노빅스_전체.ps1 -YM YYYYMM'을 한 번 실행하면 이 페이지가 다시 만들어집니다.</li></ol></div>
<h2>말 풀이</h2><div class="box"><ul>
<li><b>MES</b> — 공장에서 물건이 나간 기록. 그 달에 나간 것만 있고 반품은 적지 않음.</li>
<li><b>영업 일별마감</b> — 국내영업이 세금계산서를 끊으려고 적는 표(YYMM 시트). 그 달 계산서 = 그 달 매출.</li>
<li><b>이월</b> — 물건은 나갔는데 계산서를 다음 달에 끊는 것.</li>
<li><b>단가 소급</b> — 단가가 바뀌어 이미 판 물건의 차액만 나중에 청구(또는 돌려줌). 금액 = 판 수량 × 1개당 차이(보통 제품값의 몇 %).</li>
<li><b>불량대체</b> — 불량 난 물건을 새 것으로 바꿔 보내는 것. 무상이라 금액 0원이어야 함.</li>
<li><b>불량 반품</b> — 불량이라 물건이 통째로 돌아온 것. 원래 단가 그대로 마이너스.</li>
<li><b>불량 클레임</b> — 불량 때문에 돈으로 깎아 준 것.</li>
<li><b>계산서 단가</b> — 영업이 세금계산서로 실제 청구한 단가(맞는 단가). <b>MES 단가</b> — MES에 등록된 단가.</li>
<li><b>MES NO · 일별마감 행</b> — 원래 자료에서 그 줄을 찾는 번호.</li></ul></div>`;

// ---------- 칸 폭 직접 조절 (2026-12-18 사용자: 출고일·고객명 같은 칸을 원하는 만큼 줄였다 늘였다) ----------
//   표 제목 칸 오른쪽 경계를 끌면 폭이 바뀜, 두 번 누르면 원래대로. 폭은 그 PC 브라우저에 기억(novix_colw) — 표(탭·순서) + 제목 글자로 찾음
(() => {
  const KEY = 'novix_colw'; let W = {}; try { W = JSON.parse(localStorage.getItem(KEY) || '{}'); } catch (e) { W = {}; }
  const st = document.createElement('style'); document.head.appendChild(st);
  const hk = th => (th.textContent || '').replace(/[▸◂]/g, '').trim() || ((th.querySelector('input[placeholder]') || {}).placeholder || '');   // 글자 대신 입력 칸인 머리글(MES 탭 품명·품번·출고Lot)은 안내 글자로 (2026-12-23: 셋이 같이 넓어지던 것)
  const tkOf = tb => { const s = tb.closest('section'); const all = s ? [...s.querySelectorAll('table.nw')] : []; return (s ? s.id : 'x') + '|' + all.indexOf(tb); };
  function css() {
    let out = '';
    document.querySelectorAll('table.nw[data-tk]').forEach(tb => { const w = W[tb.dataset.tk]; if (!w) return; const ths = tb.querySelectorAll('thead tr:first-child > th');
      ths.forEach((th, i) => { const px = w[hk(th)]; if (!px) return; const sel = `table.nw[data-tk="${tb.dataset.tk}"] tr > :nth-child(${i + 1})`;
        out += `${sel}{width:${px}px;min-width:${px}px;max-width:${px}px;overflow:hidden;text-overflow:ellipsis}${sel} input,${sel} select{max-width:100%}`; }); });
    st.textContent = out;
  }
  function prep(tb) {
    if (tb.dataset.tk) return; tb.dataset.tk = tkOf(tb);
    tb.querySelectorAll('thead tr:first-child > th').forEach(th => { if (!th.querySelector('.rz')) { const h = document.createElement('span'); h.className = 'rz'; h.title = '끌어서 칸 폭 조절 · 두 번 누르면 원래대로'; th.appendChild(h); } });
  }
  const scan = () => { let n = 0; document.querySelectorAll('table.nw').forEach(tb => { if (!tb.dataset.tk) { prep(tb); n++; } }); if (n) css(); };
  scan(); new MutationObserver(scan).observe(document.body, {childList: true, subtree: true});
  let drag = null;
  document.addEventListener('mousedown', e => { const h = e.target.closest('th .rz'); if (!h) return; e.preventDefault(); e.stopPropagation();
    const th = h.parentElement, tb = th.closest('table'); drag = {th, tb, h, x: e.clientX, w: th.getBoundingClientRect().width}; h.classList.add('on'); document.body.classList.add('rzing'); });
  document.addEventListener('mousemove', e => { if (!drag) return; const px = Math.max(30, Math.round(drag.w + e.clientX - drag.x)); const tk = drag.tb.dataset.tk; (W[tk] = W[tk] || {})[hk(drag.th)] = px; css(); });
  document.addEventListener('mouseup', () => { if (!drag) return; drag.h.classList.remove('on'); document.body.classList.remove('rzing'); drag = null; try { localStorage.setItem(KEY, JSON.stringify(W)); } catch (e) {} });
  document.addEventListener('dblclick', e => { const h = e.target.closest('th .rz'); if (!h) return; const th = h.parentElement, tk = th.closest('table').dataset.tk; if (W[tk]) { delete W[tk][hk(th)]; try { localStorage.setItem(KEY, JSON.stringify(W)); } catch (e) {} css(); } });
  document.addEventListener('click', e => { if (e.target.closest('th .rz')) { e.preventDefault(); e.stopPropagation(); } }, true);
})();
// ---------- 메모 창 (2026-12-23 사용자: 메모가 길면 칸 안에서 옆으로 넘기며 읽어야 해서 힘듦 → 메모를 누르면 메모장 같은 작은 창에 전체가 보이게) ----------
//   작업표·MES 탭의 메모 칸을 누르면 그 칸 바로 아래(자리가 없으면 위)에 작은 창: 메모 전체가 줄 바꿔 보이고, 그 자리에서 고칠 수도 있음
//   [확인]·Enter = 넣고 닫기 (창 밖을 누르거나 표를 굴려도 넣고 닫음) / [취소]·Esc = 안 바꾸고 닫기 / 창이 열린 채 다른 줄 메모를 누르면 그 줄 메모로 바뀜
//   넣을 때는 메모 칸 값을 바꾸고 'change'를 보내 원래 고치기(edit)를 그대로 탐 → 저장 모양·담당자·언제·MES 탭 연결은 전과 같음
//   메모는 한 줄 글: 칸이 한 줄이라 줄 바꿈이 들어가면 다른 칸을 고칠 때 메모가 몰래 바뀜 → 붙여 넣은 줄 바꿈은 띄어쓰기로. 한글을 쓰는 중 Enter는 글자 확정만
(() => {
  const SEL = '#wk_b input.memo, #ms_b input.memo';
  let pop = null, ta = null, on = null, t0 = 0;   // on = 지금 연 메모 칸 {inp, tbId, k}
  const labOf = (tr, tbId) => { const t = j => ((tr.cells[j] || {}).textContent || '').trim(); return (tbId === 'ms_b' ? [t(0) && 'NO ' + t(0), t(1), t(3), t(6)] : [t(0), t(1), t(2), t(5) && t(5) + '개']).filter(Boolean).join(' · '); };
  const find = (tbId, k) => { const tb = document.getElementById(tbId), tr = tb && [...tb.querySelectorAll('tr[data-k]')].find(x => x.dataset.k === k); return tr ? tr.querySelector('input.memo') : null; };
  function make() {
    pop = document.createElement('div'); pop.id = 'memo_pop';
    pop.innerHTML = '<div class="mp-h"><b>메모</b><span class="mp-w small muted"></span></div><textarea spellcheck="false" placeholder="메모를 적으세요"></textarea>'
      + '<div class="mp-f"><span class="small muted">Enter = 확인 · Esc = 취소</span><button class="btn mp-ok" type="button">확인</button><button class="btn mp-no" type="button">취소</button></div>';
    document.body.appendChild(pop); ta = pop.querySelector('textarea');
    pop.querySelector('.mp-ok').onclick = () => closeMemo(true, true);
    pop.querySelector('.mp-no').onclick = () => closeMemo(false, true);
    ta.addEventListener('keydown', e => { if (e.isComposing || e.keyCode === 229) return; if (e.key === 'Enter') { e.preventDefault(); closeMemo(true, true); } else if (e.key === 'Escape') { e.preventDefault(); closeMemo(false, true); } });
    ta.addEventListener('input', place);
  }
  function place() {   // 창 폭·높이(글 길이에 맞춤, 길면 창 안에서 굴림)와 자리
    if (!on) return; const r = on.inp.getBoundingClientRect(), W = innerWidth, H = innerHeight, w = Math.min(460, W - 16);
    pop.style.width = w + 'px'; ta.style.height = 'auto'; ta.style.height = Math.min(Math.max(ta.scrollHeight + 2, 82), 300) + 'px';
    const h = pop.offsetHeight; let y = r.bottom + 4; if (y + h > H - 8 && r.top - h - 4 >= 8) y = r.top - h - 4;   // 아래 자리가 모자라면 칸 위로
    pop.style.left = Math.max(8, Math.min(r.left, W - w - 8)) + 'px'; pop.style.top = Math.max(8, Math.min(y, H - h - 8)) + 'px';
  }
  function openMemo(inp) {
    const tr = inp.closest('tr[data-k]'), tb = inp.closest('tbody'); if (!tr || !tb) return;
    const tbId = tb.id, k = tr.dataset.k;
    if (on) { closeMemo(true, false); if (!inp.isConnected) { inp = find(tbId, k); if (!inp) return; } }   // 앞 메모를 넣으며 표를 다시 그렸으면(MES 탭) 같은 줄 칸을 다시 찾음
    if (!pop) make();
    on = {inp, tbId, k}; t0 = Date.now();
    pop.querySelector('.mp-w').textContent = labOf(inp.closest('tr'), tbId);
    ta.value = inp.value; pop.style.display = 'block'; place();
    ta.focus({preventScroll: true}); ta.setSelectionRange(ta.value.length, ta.value.length);
  }
  function closeMemo(apply, back) {
    if (!on) return; const {inp, tbId, k} = on; on = null; pop.style.display = 'none';
    const v = ta.value.replace(/\s*[\r\n]+\s*/g, ' ').trim();
    if (apply && inp.isConnected && v !== inp.value.trim()) { inp.value = v; inp.dispatchEvent(new Event('change', {bubbles: true})); }   // → 표의 원래 고치기(edit)
    if (back) { const x = inp.isConnected ? inp : find(tbId, k); if (x) x.focus({preventScroll: true}); }
  }
  document.addEventListener('click', e => { const inp = e.target.closest && e.target.closest(SEL); if (!inp) return; if (on && on.inp === inp) { ta.focus(); return; } openMemo(inp); });
  document.addEventListener('mousedown', e => { if (!on || pop.contains(e.target) || (e.target.closest && e.target.closest(SEL))) return; closeMemo(true, false); }, true);   // 창 밖을 누르면 넣고 닫음
  document.addEventListener('scroll', e => { if (!on || pop.contains(e.target) || Date.now() - t0 < 400) return; closeMemo(true, false); }, true);   // 표·화면을 굴리면 넣고 닫음 (창이 줄을 따라가지 않으므로)
  addEventListener('resize', () => { if (on) place(); });
})();
show((location.hash || '#mes').slice(1) || 'mes');   // 첫 화면 = 맨 앞 탭 MES (2026-12-18 사용자: 매출액과 자리 바꿈, 전엔 매출액)
</script></body></html>
'@
$html = $html.Replace('__DATA__', $dataJs).Replace('__SUMM__', $summJson).Replace('__ADJ__', $adjJson).Replace('__AMR__', $amrJson).Replace('__CHK__', $chkJson).Replace('__MESD__', $mesJson).Replace('__MESC__', $mesChkJson).Replace('__OVS__', $ovsJson).Replace('__MADE__', $made)
[IO.File]::WriteAllText($Out, $html, (New-Object Text.UTF8Encoding $false))
"만듦: $Out ($([math]::Round((Get-Item -LiteralPath $Out).Length / 1KB)) KB, $($months.Count)달)"
