# md 정리 점검 (2026-12-23 사용자: "한 번씩 메모리에 저장한 것을 분석해서 md에 잘 저장해 줘")
#   클로드 메모리(%USERPROFILE%\.claude\projects\c--ai\memory\*.md) 중 '마지막 md 정리' 뒤에 바뀐 것 = 폴더 CLAUDE.md로 옮길 거리
#   바뀐 것 = 내용(MD5)이 마지막 정리 때 적어 둔 지문과 다른 파일·새 파일 — 지문 = 메모리 폴더의 _md정리_지문.tsv(비공개 저장소로 두 PC가 같이 씀)
#     (2026-12-23 고침: 처음엔 '고친 시각'으로 봤는데, 노트북은 GitHub에서 받은 파일의 시각이 받은 시각이라 이미 정리한 것도 바뀐 것으로 나옴 → 내용으로)
#     지문 파일이 없으면 예전처럼 시각으로: C:\ai\.claude\CLAUDE.md 안 '마지막 md 정리: YYYY-MM-DD HH:mm' 뒤에 고친 것
#   사용:  powershell -NoProfile -File C:\ai\.claude\md_check.ps1         → 옮길 거리 목록
#          powershell -NoProfile -File C:\ai\.claude\md_check.ps1 -Done   → 다 옮긴 뒤: 지문을 지금 내용으로 + '마지막 md 정리'를 지금으로
#          (대화 시작 훅, .claude\settings.json) ... -Hook                  → 옮길 거리가 있을 때만 클로드에게 알림(JSON), 없으면 아무것도 안 냄
#   메모리 파일 안에 'md: 안 옮김' 글이 있으면(사용자 개인 메모) 건너뜀. MEMORY.md(목록)도 건너뜀.
#   이 파일은 공개 저장소로 올라감 — 메모리 내용·개인 파일 이름을 여기 적지 말 것.
param([switch]$Hook, [switch]$Done)
$ErrorActionPreference = 'Stop'
$root = 'C:\ai\.claude\CLAUDE.md'
$mem = Join-Path $env:USERPROFILE '.claude\projects\c--ai\memory'
$fp = Join-Path $mem '_md정리_지문.tsv'
$pat = '마지막 md 정리: (\d{4}-\d{2}-\d{2} \d{2}:\d{2})'
$enc = New-Object Text.UTF8Encoding $false

function Out-Ascii([string]$s) {   # 한글을 \uXXXX로 — 훅 출력이 어떤 글자 표(코드 페이지)로 읽혀도 안 깨지게
  $sb = New-Object Text.StringBuilder
  foreach ($ch in $s.ToCharArray()) { if ([int]$ch -lt 128) { [void]$sb.Append($ch) } else { [void]$sb.AppendFormat('\u{0:x4}', [int]$ch) } }
  $sb.ToString()
}
function Get-Md5([string]$p) { $fs = [IO.File]::Open($p, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite); try { $h = [Security.Cryptography.MD5]::Create(); ([BitConverter]::ToString($h.ComputeHash($fs)) -replace '-', '').ToLower() } finally { $fs.Dispose() } }
function Get-MemFiles { @(Get-ChildItem -LiteralPath $mem -File -Filter '*.md' | Where-Object { $_.Name -ne 'MEMORY.md' } | Sort-Object Name) }

try {
  if (-not (Test-Path -LiteralPath $root)) { if ($Hook) { exit 0 }; throw "없음: $root" }
  $text = [IO.File]::ReadAllText($root, $enc)
  $m = [regex]::Match($text, $pat)
  if ($Done) {
    $now = Get-Date -Format 'yyyy-MM-dd HH:mm'
    if (-not $m.Success) { throw "CLAUDE.md에 '마지막 md 정리: …' 줄이 없음" }
    $new = $text.Substring(0, $m.Index) + "마지막 md 정리: $now" + $text.Substring($m.Index + $m.Length)
    [IO.File]::WriteAllText($root, $new, $enc)
    if (Test-Path -LiteralPath $mem) {
      $rows = @("# md 정리 지문 — $now 에 md로 다 옮긴 메모리 내용(MD5). md_check.ps1 이 이것과 다른 메모리를 '옮길 거리'로 알림") + @(Get-MemFiles | Where-Object { -not ([IO.File]::ReadAllText($_.FullName, $enc)).Contains('md: 안 옮김') } | ForEach-Object { "$($_.Name)`t$(Get-Md5 $_.FullName)" })   # 개인 메모(md: 안 옮김)는 이름도 안 적음
      [IO.File]::WriteAllText($fp, (($rows -join "`r`n") + "`r`n"), $enc)
    }
    "마지막 md 정리를 $now 로 고치고 메모리 지문 $(if (Test-Path -LiteralPath $fp) { @([IO.File]::ReadAllLines($fp, $enc)).Count - 1 } else { 0 })개를 적었어요(개인 메모 빼고)."
    exit 0
  }
  if (-not (Test-Path -LiteralPath $mem)) { if ($Hook) { exit 0 }; "메모리 폴더 없음: $mem"; exit 0 }
  $known = @{}; $useFp = Test-Path -LiteralPath $fp
  if ($useFp) { foreach ($l in [IO.File]::ReadAllLines($fp, $enc)) { if ($l -and -not $l.StartsWith('#')) { $c = $l -split "`t"; if ($c.Count -ge 2) { $known[$c[0]] = $c[1] } } } }
  $last = if ($m.Success) { [datetime]::ParseExact($m.Groups[1].Value, 'yyyy-MM-dd HH:mm', $null) } else { [datetime]::MinValue }
  $todo = @()
  foreach ($f in (Get-MemFiles)) {
    if ($useFp) { if ($known.ContainsKey($f.Name) -and $known[$f.Name] -eq (Get-Md5 $f.FullName)) { continue } }
    elseif ($f.LastWriteTime -le $last.AddMinutes(1)) { continue }
    $t = [IO.File]::ReadAllText($f.FullName, $enc)
    if ($t.Contains('md: 안 옮김')) { continue }
    $desc = [regex]::Match($t, '(?m)^description:\s*(.+)$').Groups[1].Value.Trim().Trim('"')
    $todo += [pscustomobject]@{ Name = $f.Name; When = $f.LastWriteTime.ToString('MM-dd HH:mm'); Desc = $desc; New = ($useFp -and -not $known.ContainsKey($f.Name)) }
  }
  $lastTxt = if ($m.Success) { $m.Groups[1].Value } else { '(기록 없음)' }
  if ($Hook) {
    if (-not $todo.Count) { exit 0 }
    $list = ($todo | ForEach-Object { "$($_.Name)$(if ($_.New) { '(새 메모)' })" }) -join ', '
    $msg = "md 정리 알림: 마지막 md 정리($lastTxt) 뒤에 내용이 바뀐 클로드 메모리 $($todo.Count)개 — $list. " +
      "C:\ai\.claude\CLAUDE.md 'md 정리' 절대로: 사용자 일을 먼저 하고, 대화가 끝나기 전에 이 메모리들의 새 결정·규칙을 알맞은 폴더 CLAUDE.md에 옮긴 뒤 " +
      "'powershell -NoProfile -File C:\ai\.claude\md_check.ps1 -Done' 으로 지문·날짜를 고칠 것(사용자에게 한 줄로 알림). 사용자 개인 메모는 옮기지 않음."
    $json = '{"hookSpecificOutput":{"hookEventName":"SessionStart","additionalContext":"' + (Out-Ascii ($msg.Replace('\', '\\').Replace('"', '\"'))) + '"}}'
    [Console]::Out.Write($json)
    exit 0
  }
  "마지막 md 정리: $lastTxt ($(if ($useFp) { '내용 지문으로 비교' } else { '지문 없음 — 고친 시각으로 비교' }))"
  if (-not $todo.Count) { "옮길 메모리 없음 (모두 md에 반영됨)"; exit 0 }
  "그 뒤에 내용이 바뀐 메모리 $($todo.Count)개 (폴더 CLAUDE.md로 옮길 거리):"
  $todo | ForEach-Object { "  $($_.When)  $($_.Name)$(if ($_.New) { ' (새 메모)' }) — $($_.Desc)" }
} catch {
  if ($Hook) { exit 0 }   # 훅에서는 조용히 (대화 시작을 막지 않게)
  throw
}
