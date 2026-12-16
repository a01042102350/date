# 노트북 ↔ 데스크탑이 똑같은지 비교 (2026-12-11, 사용자: "노트북으로 자동으로 잘 넘어가는지 정확하게 확인")
#   각 PC가 10분 동기화 때 올리는 파일 목록(비공개 저장소 동기화상태\PC이름.tsv — 경로·크기·MD5 내용 지문·수정시각)을 한 줄씩 맞춰 봄
#   같음 = 경로·크기·MD5가 모두 같음(내용까지 같음). 다르면:
#     상대가 아직 못 받음 = 이 PC에서 상대 PC 마지막 보고 뒤에 바뀐 것 → 상대 PC가 켜져 있으면 10분 안에 받음
#     이 PC가 아직 못 받음 = 상대 PC에서 이 PC 마지막 보고 뒤에 바뀐 것 → 이 PC 다음 동기화 때 받음
#     확인 필요 = 시간으로 설명이 안 되는 차이(넘어가야 하는데 안 넘어감, 파일이 열려 있어 못 읽음 등) → 클로드에게
#     (2026-12-16~) 비공개 구역에서 한쪽이 지운 파일이 다른 쪽 목록에 남아 있으면 '아직 못 받음'으로 봄(지운 기록으로 확인)
#   보고는 목록이 바뀔 때만 새로 올라오므로 '마지막 보고' 시각이 오래돼도 그 뒤로 바뀐 게 없으면 정상
#   -Short = '지금 동기화' 창에 넣을 짧은 글 / -Fetch = 다른 PC 목록을 GitHub에서 바로 받아 봄(폴더는 안 건드림)
param([switch]$Short, [switch]$Fetch)
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$git = 'C:\Program Files\Git\cmd\git.exe'; $prv = 'C:\ai_github\ai-private'; $dir = Join-Path $prv '동기화상태'
$meName = $env:COMPUTERNAME

function Read-State([string[]]$lines) {
  $o = [pscustomobject]@{ Pc = ''; User = ''; Time = [datetime]::MinValue; Fail = ''; Eol = ''; Rows = @{} }
  foreach ($ln0 in $lines) {
    $ln = "$ln0".TrimStart([char]0xFEFF)
    if ($ln.StartsWith('#')) {
      $c = $ln.Substring(1) -split "`t", 2
      if ($c.Count -lt 2) { continue }
      switch ($c[0]) {
        'PC' { $o.Pc = $c[1] }
        '사용자' { $o.User = $c[1] }
        '만든때' { $o.Time = [datetime]::ParseExact($c[1].Trim(), 'yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) }
        '이번실패' { $o.Fail = $c[1] }      # 그 PC가 마지막 상태 보고를 만든 동기화에서 난 실패 (없으면 '없음')
        '줄바꿈맞춤' { $o.Eol = $c[1] }     # 그 PC 줄바꿈 한 번 맞춤 결과
      }
      continue
    }
    $c = $ln -split "`t"
    if ($c.Count -ge 5 -and $c[0] -ne '구분') { $o.Rows[$c[0] + '|' + $c[1]] = $c }
  }
  $o
}
function Get-PcLabel($n) { if ($n -like 'LAPTOP-*') { "노트북($n)" } elseif ($n -like 'DESKTOP-*') { "데스크탑($n)" } else { $n } }
function Get-ShowPath($k) {
  $parts = $k -split '\|', 2; $grp = $parts[0]; $rest = $parts[1] -replace '/', '\'
  switch ($grp) {
    'C:\ai' { "C:\ai\$rest" }
    '국내 해외 노빅스개발' { "C:\ai\국내 해외 노빅스개발\$rest" }
    '지출결의서' { "C:\ai\지출결의서\$rest" }
    '법인카드 마감(이화성)' { "C:\ai\법인카드 마감(이화성)\$rest" }
    '클로드메모리' { "클로드 메모리\$rest" }
    '바탕화면' { "바탕화면\$rest" }
    '문서_업무도구' { "문서\업무도구\$rest" }
    '문서_개인자료' { "문서\개인자료\$rest" }
    default { "$grp\$rest" }
  }
}
function Get-RowTime($row) { try { [datetime]::ParseExact($row[4].Trim(), 'yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) } catch { [datetime]::MinValue } }
# 지운 파일 (2026-12-16~ 비공개 저장소 구역은 지운 것도 다른 PC로 넘어감): 한쪽 목록에만 있는데 저장소에서 지워졌으면(지운 기록) '확인 필요'가 아니라 아직 덜 맞춘 것
#   다른 PC 사본은 그 PC 다음 동기화 때(10~20분) 동기화_휴지통 폴더로 옮겨짐
$prvGroups = @('지출결의서', '법인카드 마감(이화성)', '클로드메모리', '바탕화면', '문서_업무도구', '문서_개인자료')
$treeRef = if ($Fetch) { 'origin/main' } else { 'HEAD' }
$script:tree = $null
function Get-DeletedBy([string]$k) {   # 지워졌으면 지운 PC 이름(지운 기록 제목 맨 앞), 아니면 $null
  $parts = $k -split '\|', 2; if ($parts.Count -lt 2 -or $prvGroups -notcontains $parts[0]) { return $null }
  if ($null -eq $script:tree) {
    $script:tree = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $raw = (& $git -C $prv -c core.quotepath=false ls-tree -r -z --name-only $treeRef 2>$null) -join "`n"
    foreach ($x in $raw.Split([char]0)) { $x = $x.Trim("`n"); if ($x) { [void]$script:tree.Add($x) } }
  }
  if ($script:tree.Count -eq 0) { return $null }   # 저장소 목록을 못 읽음 → 예전처럼 봄
  $rp = $parts[0] + '/' + $parts[1]
  if ($script:tree.Contains($rp)) { return $null }
  $s = "$(& $git -C $prv -c core.quotepath=false --literal-pathspecs log -1 --diff-filter=D --format=%s $treeRef -- $rp 2>$null)".Trim()
  if ($s) { ($s -split ' ')[0] } else { $null }
}
# 한쪽에만 있는 파일인데 수정시각이 상대 보고보다 옛날인 것(복사본은 원본 시각 그대로 — 12/16 '확인 필요 40개'가 모두 12/14~15에 만든 백업 사본이었음)
#   → GitHub 저장소에 올라간 때로 다시 봄: 상대 마지막 보고 뒤에 올라갔으면 '아직 못 받음'
$dateRepo = 'C:\ai_github\date'
$script:addMap = $null
function Get-AddedTime([string]$k, [datetime]$since) {   # 그 파일이 저장소에 (다시) 올라간 가장 최근 때, 모르면 $null
  if ($null -eq $script:addMap) {
    $script:addMap = @{}
    $sinceTxt = $since.AddDays(-1).ToString('yyyy-MM-dd HH:mm')
    foreach ($rr in @(@{ R = $dateRepo; Ref = 'HEAD' }, @{ R = $prv; Ref = $treeRef })) {
      $t = $null
      foreach ($ln in @(& $git -C $rr.R -c core.quotepath=false log --diff-filter=A --name-only --format=@%ct "--since=$sinceTxt" $rr.Ref 2>$null)) {
        if ($ln -match '^@(\d+)$') { $t = [DateTimeOffset]::FromUnixTimeSeconds([long]$matches[1]).LocalDateTime }
        elseif ($ln -and $t) { $key = "$($rr.R)|$ln"; if (-not $script:addMap.ContainsKey($key)) { $script:addMap[$key] = $t } }   # 새것부터 나오므로 처음 것 = 가장 최근
      }
    }
  }
  $parts = $k -split '\|', 2; if ($parts.Count -lt 2) { return $null }
  $key = switch ($parts[0]) { 'C:\ai' { "$dateRepo|PC백업_C_ai/$($parts[1])" } '국내 해외 노빅스개발' { "$dateRepo|기초자료/$($parts[1])" } default { "$prv|$($parts[0])/$($parts[1])" } }
  $script:addMap[$key]
}

$meFile = Join-Path $dir "$meName.tsv"
if (-not (Test-Path -LiteralPath $meFile)) { "이 PC 파일 목록이 아직 없습니다 — 동기화가 한 번 더 돌면 생깁니다."; return }
$me = Read-State ([IO.File]::ReadAllLines($meFile, [Text.Encoding]::UTF8))

$others = [ordered]@{}
if ($Fetch) {
  & $git -C $prv -c credential.helper=manager fetch -q origin 2>$null
  foreach ($n in @(& $git -C $prv -c core.quotepath=false ls-tree --name-only origin/main '동기화상태/' 2>$null)) {
    $bn = [IO.Path]::GetFileNameWithoutExtension($n)
    if ($bn -ne $meName -and $n -like '*.tsv') { $others[$bn] = @(& $git -C $prv -c core.quotepath=false show "origin/main:$n" 2>$null) }
  }
} else {
  foreach ($f in @(Get-ChildItem -LiteralPath $dir -Filter '*.tsv' -ErrorAction SilentlyContinue)) {
    if ($f.BaseName -ne $meName) { $others[$f.BaseName] = [IO.File]::ReadAllLines($f.FullName, [Text.Encoding]::UTF8) }
  }
}
if ($others.Count -eq 0) {
  "다른 PC의 파일 목록이 아직 없습니다 — 노트북에서 새 동기화가 한 번 돌면 생깁니다(노트북을 켜 두면 20분 안)."
  return
}

foreach ($name in $others.Keys) {
  $ot = Read-State $others[$name]; $lab = Get-PcLabel $name
  $nick = ($lab -split '\(')[0]   # '노트북' / '데스크탑'
  $same = 0; $otLate = @(); $meLate = @(); $check = @()
  $keys = New-Object System.Collections.Generic.HashSet[string]
  foreach ($k in $me.Rows.Keys) { [void]$keys.Add($k) }
  foreach ($k in $ot.Rows.Keys) { [void]$keys.Add($k) }
  foreach ($k in $keys) {
    $a = $me.Rows[$k]; $b = $ot.Rows[$k]
    if ($a -and $b -and $a[2] -eq $b[2] -and $a[3] -eq $b[3] -and $a[3] -ne '읽기실패') { $same++; continue }
    if (-not $a -or -not $b) {
      $by = Get-DeletedBy $k
      if ($by) {
        $byTxt = if ($by -eq $meName) { '이 PC' } else { ((Get-PcLabel $by) -split '\(')[0] }
        if ($b) { $otLate += "{0}  ({1}에서 지운 파일 — {2}에 아직 남아 있음, {2} 다음 동기화 때 동기화_휴지통으로)" -f (Get-ShowPath $k), $byTxt, $nick }
        else { $meLate += "{0}  ({1}에서 지운 파일 — 이 PC에 아직 남아 있음, 다음 동기화 때 동기화_휴지통으로)" -f (Get-ShowPath $k), $byTxt }
        continue
      }
    }
    $ta = if ($a) { Get-RowTime $a } else { [datetime]::MinValue }
    $tb = if ($b) { Get-RowTime $b } else { [datetime]::MinValue }
    $why = if (-not $b) { "이 PC에만 있음" } elseif (-not $a) { "$($nick)에만 있음" } elseif ($a[3] -eq '읽기실패' -or $b[3] -eq '읽기실패') { "파일이 열려 있어 못 읽음" } else { "내용 다름" }
    $line = "{0}  ({1}{2}{3})" -f (Get-ShowPath $k), $why, $(if ($a) { ", 이 PC " + $ta.ToString('MM-dd HH:mm') } else { '' }), $(if ($b) { ", 상대 " + $tb.ToString('MM-dd HH:mm') } else { '' })
    if ($a -and $ta -ge $ot.Time -and $why -ne '파일이 열려 있어 못 읽음') { $otLate += $line }      # 상대 마지막 보고 뒤에 이 PC에서 바뀜
    elseif ($b -and $tb -ge $me.Time -and $why -ne '파일이 열려 있어 못 읽음') { $meLate += $line } # 이 PC 마지막 보고 뒤에 상대에서 바뀜
    else {
      $tAdd = if ((-not $a -or -not $b) -and $why -ne '파일이 열려 있어 못 읽음') { Get-AddedTime $k ([datetime]$(if ($ot.Time -lt $me.Time) { $ot.Time } else { $me.Time })) } else { $null }
      if ($tAdd -and $a -and $tAdd -ge $ot.Time) { $otLate += $line + " — GitHub에 $($tAdd.ToString('MM-dd HH:mm')) 올라감" }
      elseif ($tAdd -and $b -and $tAdd -ge $me.Time) { $meLate += $line + " — GitHub에 $($tAdd.ToString('MM-dd HH:mm')) 올라감" }
      else { $check += $line }
    }
  }
  if ($Short) {
    if ($otLate.Count -eq 0 -and $meLate.Count -eq 0 -and $check.Count -eq 0) {
      "{0}과 파일 {1:N0}개가 내용까지 모두 같습니다." -f $lab, $same
    } else {
      "{0}과 비교 ({1} 마지막 보고 {2:MM-dd HH:mm})" -f $lab, $nick, $ot.Time
      "같음 {0:N0}개 / {1}이 아직 못 받음 {2}개 / 이 PC가 아직 못 받음 {3}개 / 확인 필요 {4}개" -f $same, $nick, $otLate.Count, $meLate.Count, $check.Count
      if ($otLate.Count) { "  ({0}이 켜져 있으면 10~20분 안에 맞춰집니다)" -f $nick }
      foreach ($x in @($check | Select-Object -First 3)) { "  확인 필요: $x" }
    }
    if ($ot.Fail -and $ot.Fail -ne '없음') { "  확인 필요: {0} 동기화 실패 — {1}" -f $nick, $ot.Fail }
    continue
  }
  "■ {0} — 마지막 보고 {1:yyyy-MM-dd HH:mm} / 이 PC 보고 {2:yyyy-MM-dd HH:mm}" -f $lab, $ot.Time, $me.Time
  "   (보고는 파일 목록이 바뀔 때만 새로 올라옴 — 오래돼도 그 뒤 바뀐 게 없으면 정상)"
  if ($ot.Fail) { "   {0} 마지막 보고 때 동기화 실패: {1}" -f $nick, $ot.Fail }
  if ($ot.Eol) { "   {0} 줄바꿈 한 번 맞춤: {1}" -f $nick, $ot.Eol }
  "   같음: {0:N0}개 (경로·크기·MD5 내용 지문까지 같음)" -f $same
  "   {0}이 아직 못 받음: {1}개{2}" -f $nick, $otLate.Count, $(if ($otLate.Count) { " — 이 PC에서 그 뒤에 바뀐 것, $($nick)이 켜져 있으면 10분 안에 받음" } else { '' })
  $otLate | Select-Object -First 20 | ForEach-Object { "      $_" }
  "   이 PC가 아직 못 받음: {0}개{1}" -f $meLate.Count, $(if ($meLate.Count) { " — 이 PC 다음 동기화 때 받음" } else { '' })
  $meLate | Select-Object -First 20 | ForEach-Object { "      $_" }
  "   확인 필요: {0}개{1}" -f $check.Count, $(if ($check.Count) { " — 시간으로 설명 안 되는 차이, 클로드에게 알려 주세요" } else { '' })
  $check | Select-Object -First 30 | ForEach-Object { "      $_" }
}
