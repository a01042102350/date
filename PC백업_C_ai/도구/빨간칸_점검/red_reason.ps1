# 빨간 칸(red_cells.csv) ↔ mes xls 사유 시트(환율불일치·달러불일치·면장불일치·BL불일치사유·인보이스불일치) → 종류별로 나눔
$sp = 'C:\Users\user\AppData\Local\Temp\claude\d3df15a30ffc05d5\ac480345-177e-4ecb-8db7-e819891326b4\scratchpad'
$red = @(Import-Csv "$sp\red_cells.csv" -Encoding UTF8)
$shMap = [ordered]@{ '환율불일치' = @('환율'); '달러불일치' = @('달러'); '면장불일치' = @('수출면장 번호'); 'BL불일치사유' = @('BL날짜', '기초자료환율', '기초자료달러'); '인보이스불일치' = @('인보이스 번호', '기초자료환율', '기초자료달러') }
$why = @{}
$xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  foreach ($m in 1..10) {
    $ym = '2026{0:00}' -f $m; $wb = $xl.Workbooks.Open("C:\ai\국내 해외 노빅스개발\$ym\mes$($m)월.xls", 0, $true)
    $ws = @($wb.Worksheets | ? { $_.Name -eq '오류원본' })[0]
    if ($ws) { $v = $ws.UsedRange.Value2; $nr = $v.GetLength(0)
      for ($i = 2; $i -le $nr; $i++) {
        $it = "$($v[$i,1])".Trim(); $w = "$($v[$i,8])".Trim(); if (-not $w) { continue }
        $cols = switch -regex ($it) { '^기초자료' { @('기초자료환율', '기초자료달러'); break } '^환율' { @('환율'); break } '^달러' { @('달러'); break } '면장' { @('수출면장 번호'); break } '^BL' { @('BL날짜'); break } '^인보이스' { @('인보이스 번호'); break } '출고Lot' { @('출고Lot'); break } default { @() } }
        $rs = @([regex]::Matches("$($v[$i,2])", '\d+') | % { [int]$_.Value })
        foreach ($r in $rs) { foreach ($col in $cols) { $k = "$m|$r|$col"; if ($why.ContainsKey($k)) { if ($why[$k] -notlike "*$w*") { $why[$k] += " / $w" } } else { $why[$k] = $w } } }
      } }
    $wb.Close($false)
  }
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
function Kind([string]$w, [string]$col) {
  if (-not $w) { return '사유 못 찾음' }
  if ($w -match '이월|BL 미발행|다음 달') { return '1 다음 달 매출(이월)' }
  if ($w -match '내부 고정환율|≠ 회계 외화금액') { return '2 MES 내부 환율 차이(출하금액변동)' }
  if ($w -match '전월|지난달|작년') { return '3 지난달 출고분' }
  if ($w -match '원화 고정|원화 거래|Bergen') { return '4 원화 거래(Bergen 등)' }
  if ($w -match 'MES 금액 없음|불량|매출 제외|replacement|Replacement') { return '5 매출 없음(불량대체·매출 제외)' }
  if ($w -match 'BL날짜 미확정|BL 미확정|BL날짜 없음') { return '6 BL날짜 미확정' }
  if ($w -match '회계 환율을 확인') { return '8 회계 환율 ≠ 매매기준율(알림)' }
  if ($w -match '면장번호 다름|매출 달이 달라짐') { return '9 진짜 다름(면장·BL 달)' }
  if ($w -match '인보이스 없음|번호 비어|환율 자료 없음|면장번호가 비어') { return '7 기초자료에 번호 없음(라인·마감 파일)' }
  return '0 기타'
}
$rows = foreach ($x in $red) { $w = $why["$($x.월)|$($x.행)|$($x.칸)"]; [pscustomobject]@{ 월 = [int]$x.월; 행 = [int]$x.행; 칸 = $x.칸; 구분 = $x.구분; 고객사 = $x.고객사; Lot = $x.Lot; 종류 = (Kind $w $x.칸); 사유 = $w } }
$rows | Export-Csv "$sp\red_kind.csv" -NoTypeInformation -Encoding UTF8
"빨간 칸 $($rows.Count) / 줄 $(@($rows | % { "$($_.월)|$($_.행)" } | sort -Unique).Count)"
'--- 종류별 (칸 / 줄)'; $rows | group 종류 | sort Name | % { '{0}: {1}칸 / {2}줄' -f $_.Name, $_.Count, @($_.Group | % { "$($_.월)|$($_.행)" } | sort -Unique).Count }
'--- 종류 × 칸'; $rows | group 종류, 칸 | sort Name | % { '{0}: {1}' -f $_.Name, $_.Count }
'--- 줄 기준: 진짜(7·8·9·0·못찾음) 하나라도 있는 줄'; $byRow = $rows | group 월, 행; $realRows = @($byRow | ? { @($_.Group | ? { $_.종류 -match '^(7|8|9|0)|못 찾음' }).Count }); "$($realRows.Count)줄"
'--- 9·8·0·못찾음 예시'; $rows | ? { $_.종류 -match '^(8|9|0)|못 찾음' } | group 월, Lot, 종류 | select -First 30 | % { $f = $_.Group[0]; '{0}월 {1} {2} [{3}] {4}칸: {5}' -f $f.월, $f.고객사, $f.Lot, $f.종류, $_.Count, ($f.사유 -replace '^(.{0,150}).*', '$1') }
'--- 7 예시'; $rows | ? { $_.종류 -match '^7' } | group 월, Lot | select -First 15 | % { $f = $_.Group[0]; '{0}월 {1} {2} {3}칸: {4}' -f $f.월, $f.고객사, $f.Lot, $_.Count, ($f.사유 -replace '^(.{0,150}).*', '$1') }
