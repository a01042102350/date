# 노빅스 한 번에 (2026-12-14): 그달 MES ↔ 영업 1대1 대조 → 모아보기(index.html) → 아마란스 매출 대조(json) → 정리.html → 노빅스.html → 노빅스_오류모음.xlsx
#   사용: 노빅스_전체.ps1 -YM 202612      (월마감_반영·HTML을 먼저 끝낸 뒤)
#         -All = 1월부터 모든 달 대조를 다시 (최신 일별마감 파일로, 엑셀 없이 json만) — 영업이 지난 시트를 고쳤을 때
param([int]$YM = 0, [switch]$All, [string]$Journal = '')   # -Journal = 아마란스 분개장 파일을 직접 지정 (없으면 법인카드 마감 폴더에서 1월부터 받은 가장 최근 것)
$ErrorActionPreference = 'Stop'
$T = 'C:\ai\도구'; $Root = 'C:\ai\국내 해외 노빅스개발'
if (-not $YM) { $YM = [int](@(Get-ChildItem $Root -Directory | ? { $_.Name -match '^\d{6}$' -and @(Get-ChildItem $_.FullName -File -Filter 'mes*월.xls' -ErrorAction SilentlyContinue).Count } | sort Name)[-1].Name) }
function Run($file, $argList) { $o = & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $T $file) @argList 2>&1 | % { "$_" }; if ($LASTEXITCODE) { $o; throw "$file 실패" }; $o | Select-String '다리 표|만듦|저장|합계:|줄 점검|아마란스|분개장|주의' | % { "  $($_.Line)" } }
if ($All) {
  foreach ($d in @(Get-ChildItem $Root -Directory | ? { $_.Name -match '^\d{6}$' -and [int]$_.Name -le $YM -and @(Get-ChildItem $_.FullName -File -Filter 'mes*월.xls' -ErrorAction SilentlyContinue).Count } | sort Name)) {
    "== $($d.Name) 대조 (json)"; Run 'MES_영업자료_1대1.ps1' @('-YM', $d.Name, '-NoExcel') }
}
"== $YM 대조 (json + 엑셀)"; Run 'MES_영업자료_1대1.ps1' @('-YM', "$YM")
"== 모아보기"; Run '월마감_모아보기.ps1' @()
"== 아마란스 매출 대조 (국내·해외 매출이 아마란스 손익계산서와 1원까지 맞는지)"; Run '아마란스_매출대조.ps1' @($(if ($Journal) { @('-Journal', $Journal) }))
"== 정리"; Run '월마감_정리.ps1' @()
"== 노빅스.html"; Run '노빅스_만들기.ps1' @()
"== 노빅스_오류모음.xlsx"; Run '노빅스_엑셀.ps1' @()
"== 국내매출_보는법.xlsx (국내매출 숫자 3개 이어 보기)"; Run '국내매출_보는법.ps1' @()
"끝: $Root\노빅스.html"
