# C:\ai ↔ GitHub 자동 동기화 — 작업 스케줄러가 10분마다 실행. 노트북·데스크탑 모두 개인 저장소 date 한 곳으로
#   + 공개로 못 올리는 자료(카드·메모리·바탕화면 등)는 비공개 저장소 ai-private 로 (2026-12-11, 아래 '비공개 저장소' 부분)
#   + date 저장소도 파일을 바이트 그대로(.gitattributes '* -text', 2026-12-11 — 전엔 줄바꿈이 바뀌어 다른 PC 파일이 조금 달랐음)
#   + 맨 끝 '상태 보고': 이 PC 파일 목록(크기·MD5)을 비공개 저장소에 올려 다른 PC와 똑같은지 비교 (도구\동기화_비교.ps1)

# 지출결의서 도구(영수증·카드) 중 스크립트만 C:\ai\도구\신용카드로 복사해서 같이 백업 — 엑셀·PDF 같은 자료는 안 올림 (사용자 결정 2026-11-19)
#   2026-12-01: 바탕화면\지출결의서 → C:\ai\지출결의서, 바탕화면\ai\신용카드 ai → C:\ai\지출결의서\도구 로 옮김
#   C:\ai\지출결의서 폴더 자체는 공개 저장소에 안 올림(아래 $opt3의 /XD) — 카드 전표·영수증 자료라서
#   2026-12-11~: C:\ai\지출결의서 전체는 비공개 저장소 ai-private 로 다른 PC와 맞춤(아래) — 다른 PC에서 손으로 복사할 필요 없음
#   2026-12-23 사용자: 이 한 방향 복사(지출결의서\도구 → 공개 C:\ai\도구\신용카드)를 끔 — 스크립트에 사람 이름·카드 끝번호가 들어 있어 공개 저장소에 올라가고 있었음.
#     스크립트 백업은 비공개 저장소 ai-private '지출결의서/도구'로 충분(12/11~). 공개에만 있던 6개는 C:\ai\지출결의서\도구\(해외출장\, 백업\공개사본에만_있던_것_20261223\)로 옮김.
#     공개 쪽 C:\ai\도구\신용카드 는 아래 $opt3 /XD·상태 보고에서 빼고 공개 저장소 .gitignore 에도 넣음(다른 PC에 옛 사본이 남아 있어도 다시 안 올라감).
#     같은 날 C:\ai\도구\백업\폴더이름바꾸기전_20261201\도구\신용카드(12/1 백업 속 옛 사본)도 발견 → 폴더 이름 '신용카드'는 어디에 있든 공개에서 뺌($opt3 /XD 이름·상태 보고 XdName·.gitignore '신용카드/').
#     (옛 코드) robocopy 'C:\ai\지출결의서\도구' 'C:\ai\도구\신용카드' *.ps1 *.js *.md *.txt /S /XO /XD 백업*
#   C:\ai\국내 해외 노빅스개발 ↔ 기초자료/, C:\ai 나머지 전부 ↔ PC백업_C_ai/ (회사 저장소 부분은 2026-11-06부터 꺼 둠)
#  2) GitHub → PC: 다른 곳에서 GitHub에 올린 파일을 이 PC 폴더로 (더 새 파일만)
#  3) PC → GitHub: 이 PC 폴더에 넣은 파일을 GitHub로 (더 새 파일만, 지우지는 않음)
$git = "C:\Program Files\Git\cmd\git.exe"; $repo = "C:\ai_github\date"; $local = "C:\ai\국내 해외 노빅스개발"; $url = "https://github.com/a01042102350/date"
$log = "C:\ai\도구\동기화기록.txt"
function Log($m) { Add-Content -Path $log -Value ("{0:yyyy-MM-dd HH:mm}  {1}" -f (Get-Date), $m) -Encoding UTF8 }
$logN0 = if (Test-Path -LiteralPath $log) { @([IO.File]::ReadAllLines($log, [Text.Encoding]::UTF8)).Count } else { 0 }   # 이번 실행에서 생긴 '실패' 줄만 상태 보고에 넣으려고 (맨 아래)
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}   # git이 내보내는 한글 파일 이름이 기록에서 깨지지 않게 (2026-12-11: 작업 스케줄러로 돈 13:48 줄이 깨졌었음)

# ── 파일 지문·목록 도우미 (2026-12-16 위로 모음 — 비공개 저장소 '지운 파일 맞추기'·줄바꿈 맞춤·상태 보고에서 같이 씀)
function Get-Md5Hex([string]$path) {   # 상태 보고 목록의 MD5와 같은 값 (파일이 열려 있어도 읽음)
  $fs = [IO.File]::Open($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
  try { $h = [Security.Cryptography.MD5]::Create(); ([BitConverter]::ToString($h.ComputeHash($fs)) -replace '-', '').ToLower() } finally { $fs.Dispose() }
}
function Get-GitBlobHash([string]$path) {   # git hash-object --no-filters 와 같은 값 (12/11 파일 3개로 확인)
  $fs = [IO.File]::Open($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
  try {
    $sha = [Security.Cryptography.SHA1]::Create()
    $hdr = [Text.Encoding]::ASCII.GetBytes("blob $($fs.Length)`0")
    [void]$sha.TransformBlock($hdr, 0, $hdr.Length, $null, 0)
    $buf = New-Object byte[] 1048576
    while (($n = $fs.Read($buf, 0, $buf.Length)) -gt 0) { [void]$sha.TransformBlock($buf, 0, $n, $null, 0) }
    [void]$sha.TransformFinalBlock($buf, 0, 0)
    ([BitConverter]::ToString($sha.Hash) -replace '-', '').ToLower()
  } finally { $fs.Dispose() }
}
function Get-SyncFiles([string]$root, [string[]]$xdFull, [string[]]$xdName, [string[]]$xf, [long]$max) {   # robocopy와 같은 제외 규칙으로 파일 모으기
  $out = New-Object System.Collections.Generic.List[System.IO.FileInfo]
  $stack = New-Object System.Collections.Generic.Stack[string]; $stack.Push($root)
  while ($stack.Count -gt 0) {
    $di = New-Object System.IO.DirectoryInfo ($stack.Pop())
    try { $subs = $di.GetDirectories(); $fs = $di.GetFiles() } catch { continue }
    foreach ($sd in $subs) {
      if ($sd.Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
      if ($xdFull -contains $sd.FullName) { continue }
      $skip = $false; foreach ($n in $xdName) { if ($sd.Name -like $n) { $skip = $true; break } }
      if (-not $skip) { $stack.Push($sd.FullName) }
    }
    foreach ($fi in $fs) {
      $skip = $false; foreach ($n in $xf) { if ($fi.Name -like $n) { $skip = $true; break } }
      if (-not $skip -and ($max -le 0 -or $fi.Length -le $max)) { $out.Add($fi) }
    }
  }
  return ,$out
}

# ── 비공개 저장소 '지운 파일 맞추기' 도우미 (2026-12-16) — 규칙 설명은 아래 비공개 저장소 부분 머리에
#   '지난번 목록' = 지난번 동기화에서 ③(저장소 → PC 복사)이 끝났을 때 이 PC에 있던 파일 + 그때 저장소 내용 지문(git 해시) → .git\지난_동기화_목록.tsv (PC마다 따로, GitHub엔 안 올라감)
#   그 목록이 아직 없으면(새 방식 첫 실행) 맨 끝 상태 보고(동기화상태\PC이름.tsv)로 대신함
#   함수 결과는 하나씩 내보냄(목록을 통째로 넘기면 부르는 쪽 @()가 한 덩어리로 감싸 개수가 1이 되고 안전장치가 안 듦 — 12/16 09:48 '1개' 기록)
function Get-PrvHeadMap([string]$git, [string]$prv) {   # 저장소(HEAD)에 있는 파일 경로 → 내용 지문 (대소문자 구분 없이 — 윈도우와 같게)
  $hm = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)
  $raw = (& $git -C $prv -c core.quotepath=false ls-tree -r -z HEAD 2>$null) -join "`n"
  foreach ($x in $raw.Split([char]0)) {   # 한 줄 = '모드 blob 지문<탭>경로'
    $x = $x.Trim("`n"); $t = $x.IndexOf("`t"); if ($t -lt 0) { continue }
    $m = $x.Substring(0, $t) -split ' '; if ($m.Count -ge 3 -and $m[1] -eq 'blob') { $hm[$x.Substring($t + 1)] = $m[2] }
  }
  ,$hm
}
function Get-PrvLastRows([string]$snapFile, [string]$stFile, [string[]]$rps) {   # 키 '구분/경로' → Rp·Rel·Blob(그때 저장소 지문, 저장소에 없던 파일은 빈칸)·Md5(상태 보고로 대신할 때만)
  $r = @{}
  if (Test-Path -LiteralPath $snapFile) {
    foreach ($ln in [IO.File]::ReadAllLines($snapFile, [Text.Encoding]::UTF8)) {
      $c = $ln -split "`t"
      if ($c.Count -eq 3 -and $c[1] -and $rps -contains $c[0]) { $r["$($c[0])/$($c[1])"] = [pscustomobject]@{ Rp = $c[0]; Rel = $c[1]; Blob = $c[2]; Md5 = '' } }
    }
  } elseif (Test-Path -LiteralPath $stFile) {
    foreach ($ln in [IO.File]::ReadAllLines($stFile, [Text.Encoding]::UTF8)) {
      $c = $ln.TrimStart([char]0xFEFF) -split "`t"
      if ($c.Count -ge 5 -and $rps -contains $c[0] -and $c[3] -match '^[0-9a-f]{32}$') { $r["$($c[0])/$($c[1])"] = [pscustomobject]@{ Rp = $c[0]; Rel = $c[1]; Blob = ''; Md5 = $c[3] } }
    }
  }
  $r
}
function Save-PrvLastRows([string]$git, [string]$prv, $pairs, [string[]]$xf0, [long]$max, [string]$snapFile) {   # ③ 바로 뒤: 지금 이 PC에 있는 파일(동기화와 같은 제외 규칙) + 저장소 지문
  $hm = Get-PrvHeadMap $git $prv
  if ($hm.Count -eq 0) { throw '저장소 파일 목록을 못 읽음 — 지난번 목록 그대로 둠' }
  $sb = New-Object System.Text.StringBuilder
  foreach ($p in $pairs) {
    if (-not $p.Pc -or -not (Test-Path -LiteralPath $p.Pc)) { continue }
    $rootLen = $p.Pc.TrimEnd('\').Length + 1
    foreach ($fi in (Get-SyncFiles $p.Pc @() @($p.Xd | Where-Object { $_ }) (@($xf0) + @($p.Xf | Where-Object { $_ })) $max)) {
      $rel = $fi.FullName.Substring($rootLen) -replace '\\', '/'; $k = "$($p.Rp)/$rel"
      $b = ''; if ($hm.ContainsKey($k)) { $b = $hm[$k] }
      [void]$sb.Append($p.Rp).Append("`t").Append($rel).Append("`t").Append($b).Append("`n")
    }
  }
  [IO.File]::WriteAllText("$snapFile.새것", $sb.ToString(), (New-Object Text.UTF8Encoding $false))
  Move-Item -LiteralPath "$snapFile.새것" -Destination $snapFile -Force
}
function Find-PrvRemoteDeleted($git, $prv, $pm, $lastRows) {   # 다른 PC에서 지운 것: 지난번에도 지금도 이 PC에 있는데 저장소에선 지워짐(지운 기록)
  #   이 PC 파일 내용이 저장소 기록 어딘가에 있으면(= 이 PC에서 안 고친 사본 — 꺼져 있던 PC의 옛 판도) '지움', 기록에 없는 내용이면(이 PC에서 고친 것, 아직 안 올라감) '고침'
  if ($lastRows.Count -eq 0) { return }
  $head = Get-PrvHeadMap $git $prv; if ($head.Count -eq 0) { return }   # 저장소 목록을 못 읽으면 아무것도 안 함
  foreach ($k in @($lastRows.Keys)) {
    if ($head.ContainsKey($k)) { continue }
    $r = $lastRows[$k]; $p = $pm[$r.Rp]; if (-not $p -or -not $p.Pc) { continue }
    $pcf = Join-Path $p.Pc ($r.Rel -replace '/', '\')
    if (-not (Test-Path -LiteralPath $pcf -PathType Leaf)) { continue }
    $dc = "$(& $git -C $prv --literal-pathspecs log -1 --diff-filter=D --format=%H -- $k 2>$null)".Trim()
    if (-not $dc) { continue }   # 지운 기록 없음 = 아직 저장소에 못 올라간 파일 → ①이 올림
    $bh = $null; try { $bh = Get-GitBlobHash $pcf } catch {}   # 못 읽으면(다른 프로그램이 꽉 잡고 있음) '열림' → 이번엔 안 치우고 안 올림
    $st = '열림'; if ($bh) { & $git -C $prv cat-file -e $bh 2>$null; $st = $(if ($LASTEXITCODE -eq 0) { '지움' } else { '고침' }) }
    [pscustomobject]@{ K = $k; Rp = $r.Rp; Rel = $r.Rel; Pc = $pcf; Root = $p.Pc; St = $st }
  }
}
function Find-PrvLocalDeleted($git, $prv, $pm, $lastRows) {   # 이 PC에서 지운 것: 지난번엔 이 PC에 있었는데 지금 없음 → 저장소 것이 그때와 같으면 '지움', 그 뒤 다른 PC에서 고쳤으면 '고침'
  if ($lastRows.Count -eq 0) { return }
  $head = Get-PrvHeadMap $git $prv; if ($head.Count -eq 0) { return }
  foreach ($k in @($lastRows.Keys)) {
    if (-not $head.ContainsKey($k)) { continue }   # 저장소에도 이미 없음
    $r = $lastRows[$k]; $p = $pm[$r.Rp]
    if (-not $p -or -not $p.Pc -or -not (Test-Path -LiteralPath $p.Pc)) { continue }   # 구역 폴더째 안 보이면(드라이브·경로 문제) 아무것도 안 지움
    if (Test-Path -LiteralPath (Join-Path $p.Pc ($r.Rel -replace '/', '\'))) { continue }
    $rpf = Join-Path $prv ($k -replace '/', '\')
    if ($r.Blob) { $same = ($head[$k] -eq $r.Blob) }
    elseif ($r.Md5) { $m = ''; try { $m = Get-Md5Hex $rpf } catch {}; $same = ($m -eq $r.Md5) }
    else { continue }   # 지난번에 저장소에 없던 파일(큰 파일 등) → 지울 것 없음
    [pscustomobject]@{ K = $k; Rp = $r.Rp; Repo = $rpf; St = $(if ($same) { '지움' } else { '고침' }) }
  }
}
function Split-PrvDelCap($items, $lastRows) {   # 구역마다 한 번에 max(10개, 그 구역 파일의 절반) 넘게 지워지면 그 구역은 안 지움(폴더가 통째로 안 보이는 사고 대비) → @(할 것, 막은 것)
  $n = @{}; foreach ($c in $lastRows.Values) { $n[$c.Rp] = 1 + [int]$n[$c.Rp] }
  $ok = New-Object System.Collections.Generic.List[object]; $blk = New-Object System.Collections.Generic.List[object]
  foreach ($g in @(@($items) | Where-Object { $_ } | Group-Object Rp)) {
    $lim = [Math]::Max(10, [Math]::Floor(0.5 * [int]$n[$g.Name]))
    foreach ($x in $g.Group) { if ($g.Count -gt $lim) { $blk.Add($x) } else { $ok.Add($x) } }
  }
  ,@($ok, $blk)
}
function Join-Few($xs) { (@($xs) | Select-Object -First 5) -join ', ' }   # 기록에 앞의 5개만

# 클로드 대답·설명을 한국어로 (2026-12-15 사용자 "노트북도 한글로"): 이 PC 사용자 설정에 "language" 가 없으면 "language": "korean" 한 줄만 넣음 (다른 설정은 그대로, 넣기 전 파일은 settings.json.한국어넣기전.bak)
function Set-ClaudeKorean([string]$cs) {
  if (Test-Path -LiteralPath $cs) {
    $ct = [IO.File]::ReadAllText($cs, [Text.Encoding]::UTF8)
    if ($ct -match '"language"\s*:') { return $false }
    $i0 = $ct.IndexOf('{'); if ($i0 -lt 0) { throw "설정 파일 모양이 이상함: $cs" }
    Copy-Item -LiteralPath $cs -Destination "$cs.한국어넣기전.bak" -Force
    $rest = $ct.Substring($i0 + 1); $sep = if ($rest.Trim().StartsWith('}')) { '' } else { ',' }
    [IO.File]::WriteAllText($cs, $ct.Substring(0, $i0 + 1) + "`r`n  `"language`": `"korean`"$sep" + $rest, (New-Object Text.UTF8Encoding $false))
  } else { New-Item -ItemType Directory -Force (Split-Path $cs) | Out-Null; [IO.File]::WriteAllText($cs, "{`r`n  `"language`": `"korean`"`r`n}`r`n", (New-Object Text.UTF8Encoding $false)) }
  return $true
}
try { if (Set-ClaudeKorean (Join-Path $env:USERPROFILE '.claude\settings.json')) { Log '클로드 설정에 한국어(language: korean) 넣음 — 다음 대화부터 한글로' } } catch { Log ("실패: 클로드 한국어 설정 — {0}" -f $_.Exception.Message) }
# 노빅스 '전부 저장' 파일 옮기기 (2026-12-21 사용자: 저장할 곳을 고르지 않고 그냥 바로 저장되게)
#   노빅스 화면의 [전부 저장] = '내려받기' 폴더에 '노빅스_작업_<작업자>.json'을 묻지 않고 바로 내려받음 (같은 이름이 있으면 엣지가 ' (1)'을 붙임)
#   → 작업자마다 가장 새 파일 하나를 노빅스_체크 폴더로 복사(같은 이름 덮어씀, 노빅스_체크 것이 더 새면 그대로) → 복사가 끝난 뒤 내려받기의 그 이름 파일들 지움
#   → 아래 공개 저장소 동기화로 인터넷(GitHub)에 올라감. 실패해도 나머지 동기화는 계속
try {
  $dlDir = $null; try { $dlDir = (New-Object -ComObject Shell.Application).NameSpace('shell:Downloads').Self.Path } catch {}
  if (-not $dlDir -or -not (Test-Path -LiteralPath $dlDir)) { $dlDir = Join-Path $env:USERPROFILE 'Downloads' }
  $nvRe = '^노빅스_작업_(.+?)( \(\d+\))?\.json$'
  $nvF = @(Get-ChildItem -LiteralPath $dlDir -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -match $nvRe })
  if ($nvF.Count) {
    $chkDir = Join-Path "C:\ai\국내 해외 노빅스개발" '노빅스_체크'; New-Item -ItemType Directory -Force $chkDir | Out-Null
    foreach ($grp in @($nvF | Group-Object { [regex]::Match($_.Name, $nvRe).Groups[1].Value })) {
      $newest = @($grp.Group | Sort-Object LastWriteTime -Descending)[0]
      $dst = Join-Path $chkDir ("노빅스_작업_{0}.json" -f $grp.Name)
      if (-not (Test-Path -LiteralPath $dst) -or (Get-Item -LiteralPath $dst).LastWriteTime -lt $newest.LastWriteTime) {
        Copy-Item -LiteralPath $newest.FullName -Destination $dst -Force -ErrorAction Stop
        Log ("노빅스 저장 파일 옮김: 내려받기\{0} → 노빅스_체크\{1}" -f $newest.Name, (Split-Path $dst -Leaf))
      }
      foreach ($f0 in $grp.Group) { Remove-Item -LiteralPath $f0.FullName -Force -ErrorAction Stop }
    }
  }
} catch { Log ("실패: 노빅스 저장 파일 옮기기 — {0}" -f $_.Exception.Message) }

# 공개 저장소여도 올림 (사용자 결정 2026-10-29: "공개여도 상관없어")
$env:GIT_TERMINAL_PROMPT = '1'

# 회사 저장소(novix-finance-yunheeseung, 비공개): 엑셀·PDF·HTML까지 C:\ai 자료 전부 올림 — 어디서든 보게 (사용자 결정 2026-11-03)
#   노트북 ↔ 데스크탑 연동 (사용자 요청 2026-11-03): 모든 항목 양쪽으로, 더 새 파일이 이김, 지우지는 않음
#   C:\ai\도구 ↔ src\월마감\ / CLAUDE.md ↔ docs\월마감_작업규칙.md / 클로드 메모리 ↔ docs\클로드메모리\
#   C:\ai\국내 해외 노빅스개발 ↔ 기초자료\ / C:\ai 나머지 폴더·파일 ↔ 참고자료\ (.zip은 저장소 규칙상 제외, 동기화기록.txt는 PC마다 따로)
$repo2 = "C:\ai_github\novix-finance-yunheeseung"
$useCompany = $false   # 2026-11-06 사용자 결정: 노트북·데스크탑 모두 개인 저장소(date) 한 곳에만 올림 — 다른 PC·다른 회사에서도 쓰게. 회사 저장소는 더 안 올림(있던 파일은 그대로)
$opt2 = @('/E', '/XO', '/XF', '~$*', 'Thumbs.db', '*.zip', '동기화기록.txt', '/R:1', '/W:1', '/NFL', '/NDL', '/NJH', '/NJS', '/NP')
function SyncDir($a, $b) { New-Item -ItemType Directory -Force $a, $b | Out-Null; robocopy $b $a @opt2 | Out-Null; robocopy $a $b @opt2 | Out-Null }
function SyncFile($a, $b) {   # 이름이 다른 파일 한 쌍: 더 새 쪽으로 맞춤 (2초 이내 차이는 같은 것으로 봄)
  $fa = Get-Item $a -ErrorAction SilentlyContinue; $fb = Get-Item $b -ErrorAction SilentlyContinue
  if (-not $fa -and -not $fb) { return }
  if (-not $fb -or ($fa -and ($fa.LastWriteTimeUtc - $fb.LastWriteTimeUtc).TotalSeconds -gt 2)) { New-Item -ItemType Directory -Force (Split-Path $b) | Out-Null; Copy-Item $a $b -Force }
  elseif (-not $fa -or ($fb.LastWriteTimeUtc - $fa.LastWriteTimeUtc).TotalSeconds -gt 2) { New-Item -ItemType Directory -Force (Split-Path $a) | Out-Null; Copy-Item $b $a -Force }
}
if ($useCompany -and (Test-Path "$repo2\.git")) {
  & $git -C $repo2 -c credential.helper=manager pull --rebase origin main 2>&1 | Out-Null
  if ($LASTEXITCODE -ne 0) { & $git -C $repo2 rebase --abort 2>&1 | Out-Null; Log "실패: 회사 저장소에서 받아오기(pull) 안 됨 → 클로드에게 확인 요청" }
  else {
    SyncDir "C:\ai\도구" "$repo2\src\월마감"
    SyncFile "C:\ai\.claude\CLAUDE.md" "$repo2\docs\월마감_작업규칙.md"
    SyncDir (Join-Path $env:USERPROFILE ".claude\projects\c--ai\memory") "$repo2\docs\클로드메모리"
    SyncFile "$local\기초자료_넣는순서.txt" "$repo2\docs\기초자료_넣는순서.txt"
    SyncDir $local "$repo2\기초자료"
    $names = @(@(Get-ChildItem "C:\ai" -Directory) + @(Get-ChildItem "$repo2\참고자료" -Directory -ErrorAction SilentlyContinue) | % Name | ? { $_ -notin '기초자료', '도구' } | select -Unique)
    foreach ($nm in $names) { SyncDir "C:\ai\$nm" "$repo2\참고자료\$nm" }
    $fn = @(@(Get-ChildItem "C:\ai" -File) + @(Get-ChildItem "$repo2\참고자료" -File -ErrorAction SilentlyContinue) | % Name | ? { $_ -notlike '*.zip' -and $_ -notlike '~$*' -and $_ -ne 'CLAUDE.md' } | select -Unique)
    foreach ($nm in $fn) { SyncFile "C:\ai\$nm" "$repo2\참고자료\$nm" }
    & $git -C $repo2 add -A "src/월마감" "docs" "기초자료" "참고자료" 2>&1 | Out-Null
    & $git -C $repo2 diff --cached --quiet
    if ($LASTEXITCODE -ne 0) {
      $files2 = @(& $git -C $repo2 -c core.quotepath=false diff --cached --name-only)
      & $git -C $repo2 commit -m ("월마감 자료 동기화 {0:yyyy-MM-dd HH:mm} ({1}개 파일)" -f (Get-Date), $files2.Count) 2>&1 | Out-Null
      & $git -C $repo2 -c credential.helper=manager push origin main 2>&1 | Out-Null
      if ($LASTEXITCODE -eq 0) { Log ("회사 저장소 올림 {0}개: {1}" -f $files2.Count, (($files2 | select -First 5) -join ', ')) } else { Log "실패: 회사 저장소에 올리기(push) 안 됨 → 로그인·권한 확인 필요" }
    }
  }
}

# ── 비공개 저장소 a01042102350/ai-private ↔ 노트북·데스크탑 (사용자 결정 2026-12-11: 공개 저장소에 못 올리는 자료도 노트북에서 쓰게)
#   C:\ai\지출결의서 ↔ 지출결의서/ · C:\ai\법인카드 마감(이화성) ↔ 같은 이름/ · 클로드 메모리(로테이션 메모 rotation*.md 빼고) ↔ 클로드메모리/
#   바탕화면(바로가기 .lnk·.url, desktop.ini 빼고) ↔ 바탕화면/ · 문서\업무도구 ↔ 문서_업무도구/ · 문서\개인자료 ↔ 문서_개인자료/
#   순서: ⓪ 다른 PC에서 지운 파일을 이 PC에서도 치움 ① PC → 저장소 복사·기록(commit)
#         ② GitHub에서 받기(rebase — 같은 파일을 두 PC에서 고쳤으면 이 PC 것이 이김, 다른 쪽 것은 GitHub 기록에 남음)
#         ②-2 이 PC에서 지운 파일을 저장소에서도 지움 ③ 저장소 → PC 복사 ③-2 지난번 목록 저장 ④ GitHub에 올리기
#   더 새 파일이 이김, 50MB 넘는 파일은 안 올림(GitHub 한도 — 기록에 한 줄)
#   지운 파일도 맞춤 (2026-12-16 사용자 "바탕화면에서 지웠는데 왜 계속 생겨?" — 전엔 '지운 파일은 안 지움'이라 ③이 저장소 사본으로 10분마다 되살렸음)
#     지난번 목록 = 지난번 ③ 직후 이 PC에 있던 파일 + 그때 저장소 지문(.git\지난_동기화_목록.tsv). 받기(②)가 된 때만 새로 씀 → 인터넷이 끊겼을 때 지운 것도 다음에 찾음
#     이 PC에서 지움 = 지난번 목록에 있던 파일이 없어졌고 저장소 것이 그때와 같음 → 저장소에서도 지움(GitHub 기록엔 남음)
#     다른 PC에서 지움 = 저장소에서 지워졌고(지운 기록) 이 PC 파일 내용이 저장소 기록에 있음(이 PC에서 안 고친 사본) → 아주 지우지 않고 %USERPROFILE%\동기화_휴지통\날짜\ 로 옮김
#       (지운 게 ②에서 들어오고 이 PC 사본은 다음 실행 ⓪에서 치움 = 10~20분 걸림)
#     한쪽은 지우고 다른 쪽은 고쳤으면 고친 것이 남음. 구역마다 한 번에 max(10개, 그 구역 파일의 절반) 넘게 지워지면 안 지우고 '실패'로 기록(폴더가 통째로 안 보이는 사고 대비)
#     지운 걸 되살리려면 휴지통·동기화_휴지통에서 꺼내 제자리에 두면 됨(새 파일처럼 다시 올라감)
#   먼저 기록하고 받으니, 다른 PC 것이 이 PC에서 고친 파일을 기록 없이 덮어쓰는 일이 없음. 저장소 설정 core.autocrlf=false(+ .gitattributes '* -text') = 파일을 바이트 그대로
#   이 부분이 실패해도 아래 공개 저장소 동기화는 계속함
$prv = "C:\ai_github\ai-private"
if (Test-Path "$prv\.git") {
  try {
    $desk = [Environment]::GetFolderPath('Desktop'); $docs = [Environment]::GetFolderPath('MyDocuments')
    $pairs = @(
      [pscustomobject]@{ Pc = 'C:\ai\지출결의서'; Rp = '지출결의서'; Xf = @() },
      [pscustomobject]@{ Pc = 'C:\ai\법인카드 마감(이화성)'; Rp = '법인카드 마감(이화성)'; Xf = @() },
      [pscustomobject]@{ Pc = (Join-Path $env:USERPROFILE '.claude\projects\c--ai\memory'); Rp = '클로드메모리'; Xf = @('rotation*.md') },   # 로테이션 메모 = 다른 사람 개인정보, GitHub 백업 금지(사용자 확인) → 비공개 저장소에도 안 올림
      [pscustomobject]@{ Pc = $desk; Rp = '바탕화면'; Xf = @('*.lnk', '*.url', '*.exe', '*.msi', '*.iso'); Xd = @('Office 2019*') },   # 설치 파일은 PC마다 따로(12/11 노트북 Office 설치 폴더 — 라이선스 키 들어 있음 — 가 넘어왔었음)
      [pscustomobject]@{ Pc = "$docs\업무도구"; Rp = '문서_업무도구'; Xf = @() },
      [pscustomobject]@{ Pc = "$docs\개인자료"; Rp = '문서_개인자료'; Xf = @() }
    )
    $maxB = 50MB
    $prvXf0 = @('~$*', 'Thumbs.db', 'desktop.ini', '*.tmp')   # 모든 구역에서 빼는 파일 — 복사·지난번 목록·상태 보고가 같이 씀
    $po = @('/XO', "/MAX:$maxB", '/R:1', '/W:1', '/NFL', '/NDL', '/NJH', '/NJS', '/NP')
    function PrvCopy($from, $to, $xf, $xd, [switch]$NoEmpty) {   # -NoEmpty = 빈 폴더는 안 만듦(/S), 아니면 빈 폴더까지(/E)
      $a = @($from, $to, $(if ($NoEmpty) { '/S' } else { '/E' })) + $po + @('/XF') + $prvXf0 + @($xf | Where-Object { $_ })
      $xd2 = @($xd | Where-Object { $_ }); if ($xd2.Count) { $a += @('/XD') + $xd2 }   # 빼는 폴더(이름, * 가능)
      robocopy @a | Out-Null
    }
    $pm = @{}; foreach ($p in $pairs) { $pm[$p.Rp] = $p }
    $snapFile = "$prv\.git\지난_동기화_목록.tsv"
    $lastRows = Get-PrvLastRows $snapFile "$prv\동기화상태\$($env:COMPUTERNAME).tsv" @($pairs | ForEach-Object { $_.Rp })
    # ⓪ 다른 PC에서 지운 파일 → 이 PC에서도 동기화_휴지통으로 (열려 있어 못 옮긴 것은 ①에서 다시 안 올림)
    $keepXf = @()
    try {
      $rd = @(Find-PrvRemoteDeleted $git $prv $pm $lastRows)
      $cap = Split-PrvDelCap @($rd | Where-Object { $_.St -eq '지움' }) $lastRows
      if ($cap[1].Count) { Log ("실패: 다른 PC에서 지운 파일이 한 번에 너무 많아(구역마다 10개·절반까지) 이 PC에서는 안 치움 {0}개 → 클로드에게 확인 요청: {1}" -f $cap[1].Count, (Join-Few ($cap[1] | ForEach-Object { $_.K }))) }
      $trash = Join-Path $env:USERPROFILE ("동기화_휴지통\{0:yyyy-MM-dd}" -f (Get-Date))
      $moved = @(); $busy = @()
      foreach ($g in @($rd | Where-Object { $_.St -eq '열림' })) { $keepXf += $g.Pc; $busy += $g.K }
      foreach ($g in $cap[0]) {
        $dst = Join-Path (Join-Path $trash $g.Rp) ($g.Rel -replace '/', '\')
        if (Test-Path -LiteralPath $dst) { $dst = Join-Path (Split-Path $dst) ("{0} ({1:HHmmss}){2}" -f [IO.Path]::GetFileNameWithoutExtension($dst), (Get-Date), [IO.Path]::GetExtension($dst)) }
        try {
          New-Item -ItemType Directory -Force (Split-Path $dst) | Out-Null
          Move-Item -LiteralPath $g.Pc -Destination $dst -ErrorAction Stop
          $moved += $g.K
          $d = Split-Path $g.Pc; $top = $g.Root.TrimEnd('\')   # 비게 된 폴더도 정리(구역 맨 위 폴더는 남김)
          while ($d.Length -gt $top.Length -and @(Get-ChildItem -LiteralPath $d -Force -ErrorAction SilentlyContinue).Count -eq 0) { Remove-Item -LiteralPath $d -Force -ErrorAction SilentlyContinue; $d = Split-Path $d }
        } catch { $keepXf += $g.Pc; $busy += $g.K }
      }
      if ($moved.Count) { Log ("다른 PC에서 지운 파일 {0}개를 이 PC에서도 치움(동기화_휴지통으로): {1}" -f $moved.Count, (Join-Few $moved)) }
      if ($busy.Count) { Log ("알림: 다른 PC에서 지운 파일이 열려 있어 못 치움 — 다음 10분에 다시 {0}개: {1}" -f $busy.Count, (Join-Few $busy)) }
      $rk = @($rd | Where-Object { $_.St -eq '고침' } | ForEach-Object { $_.K })
      if ($rk.Count) { Log ("알림: 다른 PC에서 지웠지만 이 PC에서 고친 파일이라 남김(다시 올라감) {0}개: {1}" -f $rk.Count, (Join-Few $rk)) }
    } catch { Log ("실패: 다른 PC에서 지운 파일 맞추기 중 오류 — {0}" -f $_.Exception.Message) }
    # ① PC → 저장소, 기록
    foreach ($p in $pairs) { if ($p.Pc -and (Test-Path -LiteralPath $p.Pc)) { PrvCopy $p.Pc "$prv\$($p.Rp)" (@($p.Xf) + @($keepXf | Where-Object { $_.StartsWith($p.Pc.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase) })) $p.Xd } }
    $big = @(foreach ($p in $pairs) { if ($p.Pc -and (Test-Path -LiteralPath $p.Pc)) { Get-ChildItem -LiteralPath $p.Pc -Recurse -File -Force -ErrorAction SilentlyContinue | Where-Object { $_.Length -gt $maxB -and $_.Extension -notin '.lnk', '.url' } | ForEach-Object { $_.FullName } } })
    $bigTxt = ($big | Sort-Object) -join ' | '; $bigSt = "$prv\.git\큰파일_목록.txt"   # 목록이 바뀔 때만 기록에 한 줄
    $bigOld = if (Test-Path -LiteralPath $bigSt) { [IO.File]::ReadAllText($bigSt).Trim() } else { '' }
    if ($bigTxt -ne $bigOld) { [IO.File]::WriteAllText($bigSt, $bigTxt); if ($bigTxt) { Log ("비공개 저장소: 50MB 넘어 안 올리는 파일 {0}개 — {1}" -f $big.Count, $bigTxt) } }
    & $git -C $prv add -A 2>&1 | Out-Null
    & $git -C $prv diff --cached --quiet
    if ($LASTEXITCODE -ne 0) { & $git -C $prv commit -q -m ("{0} 동기화 {1:yyyy-MM-dd HH:mm}" -f $env:COMPUTERNAME, (Get-Date)) 2>&1 | Out-Null }
    # ② GitHub에서 받기 (다른 PC가 올린 파일은 '받음'으로 기록 — 바탕화면 '지금 동기화' 창에 보임)
    $o0 = "$(& $git -C $prv rev-parse -q --verify origin/main 2>$null)".Trim()
    $pulled = $false
    & $git -C $prv -c credential.helper=manager fetch -q origin 2>&1 | Out-Null
    if ($LASTEXITCODE -ne 0) {
      Log "실패: 비공개 저장소에서 받아오기(pull) 안 됨 → 인터넷·GitHub 로그인 확인, 계속되면 클로드에게 확인 요청"
    } else {
      & $git -C $prv rebase -q -X theirs origin/main 2>&1 | Out-Null   # = pull --rebase -X theirs
      if ($LASTEXITCODE -eq 0) { $pulled = $true }
      else {
        # 다시 얹기(rebase)가 안 되면(한 PC는 지우고 다른 PC는 고친 파일 등) → 합치기(merge): 내용이 부딪히면 이 PC 것, 지움↔고침이면 고친 것(작업폴더에 남은 것)을 남김 (2026-12-16)
        & $git -C $prv rebase --abort 2>&1 | Out-Null
        & $git -C $prv -c core.editor=true merge -q --no-edit -X ours origin/main 2>&1 | Out-Null
        if ($LASTEXITCODE -ne 0) {
          $un = @(((& $git -C $prv -c core.quotepath=false diff --name-only --diff-filter=U -z 2>$null) -join "`n").Split([char]0) | ForEach-Object { $_.Trim("`n") } | Where-Object { $_ })
          foreach ($u in $un) { & $git -C $prv --literal-pathspecs add -A -- $u 2>&1 | Out-Null }
          & $git -C $prv -c core.editor=true commit -q --no-edit 2>&1 | Out-Null
        }
        & $git -C $prv merge-base --is-ancestor origin/main HEAD 2>$null
        if ($LASTEXITCODE -eq 0) { $pulled = $true; Log "알림: 비공개 저장소 — 두 PC에서 같은 파일을 바꿔 합치기(merge)로 맞춤(지움↔고침이면 고친 것을 남김)" }
        else { & $git -C $prv merge --abort 2>&1 | Out-Null; Log "실패: 비공개 저장소 — 받아온 것과 합치기 안 됨 → 클로드에게 확인 요청" }
      }
    }
    if ($pulled) {
      $o1 = "$(& $git -C $prv rev-parse -q --verify origin/main 2>$null)".Trim()
      if ($o0 -and $o1 -and $o0 -ne $o1) {   # 다른 PC 상태 보고(맨 아래)는 기록에 안 남김. 지운 것은 '받음'과 따로
        $rf = @(& $git -C $prv -c core.quotepath=false diff --name-only --diff-filter=d $o0 $o1 2>$null | Where-Object { $_ -notlike '동기화상태/*' }); if ($rf.Count) { Log ("비공개 저장소 받음 {0}개: {1}" -f $rf.Count, (Join-Few $rf)) }
        $rdf = @(& $git -C $prv -c core.quotepath=false diff --name-only --diff-filter=D $o0 $o1 2>$null | Where-Object { $_ -notlike '동기화상태/*' }); if ($rdf.Count) { Log ("다른 PC에서 지운 파일 {0}개를 받음(이 PC 사본은 다음 동기화 때 동기화_휴지통으로): {1}" -f $rdf.Count, (Join-Few $rdf)) }
      }
      # ②-2 이 PC에서 지운 파일 → 저장소에서도 지움 (다른 PC는 다음 동기화 ⓪에서 동기화_휴지통으로)
      try {
        $ld = @(Find-PrvLocalDeleted $git $prv $pm $lastRows)
        $cap = Split-PrvDelCap @($ld | Where-Object { $_.St -eq '지움' }) $lastRows
        if ($cap[1].Count) { Log ("실패: 이 PC에서 지운 파일이 한 번에 너무 많아(구역마다 10개·절반까지) 저장소에서 안 지움 — 다시 받아짐 {0}개 → 클로드에게 확인 요청: {1}" -f $cap[1].Count, (Join-Few ($cap[1] | ForEach-Object { $_.K }))) }
        $gone = @(foreach ($d in $cap[0]) { try { Remove-Item -LiteralPath $d.Repo -Force -ErrorAction Stop; $d.K } catch {} })
        if ($gone.Count) {
          & $git -C $prv add -A 2>&1 | Out-Null
          & $git -C $prv commit -q -m ("{0} 지움 {1:yyyy-MM-dd HH:mm} ({2}개)" -f $env:COMPUTERNAME, (Get-Date), $gone.Count) 2>&1 | Out-Null
          Log ("이 PC에서 지운 파일 {0}개를 GitHub에서도 지움(다른 PC는 다음 동기화 때 동기화_휴지통으로): {1}" -f $gone.Count, (Join-Few $gone))
        }
        if ($gone.Count -lt $cap[0].Count) { Log ("실패: 이 PC에서 지운 파일 중 저장소 사본을 못 지운 것 {0}개 → 다음 10분에 다시" -f ($cap[0].Count - $gone.Count)) }
        $lk = @($ld | Where-Object { $_.St -eq '고침' } | ForEach-Object { $_.K })
        if ($lk.Count) { Log ("알림: 이 PC에서 지웠지만 다른 PC에서 고친 파일이라 다시 받음 {0}개: {1}" -f $lk.Count, (Join-Few $lk)) }
      } catch { Log ("실패: 이 PC에서 지운 파일 맞추기 중 오류 — {0}" -f $_.Exception.Message) }
      # ③ 저장소 → PC (빈 폴더는 안 가져옴 — 지운 폴더가 빈 채로 되살아나지 않게)
      foreach ($p in $pairs) { if ($p.Pc -and (Test-Path -LiteralPath "$prv\$($p.Rp)")) { PrvCopy "$prv\$($p.Rp)" $p.Pc $p.Xf $p.Xd -NoEmpty } }
      # ③-2 지난번 목록 저장 = 다음 실행에서 '지운 파일'을 찾는 기준 (받기가 된 때만 새로 씀 — 인터넷이 끊겼을 때 지운 것도 다음에 찾게)
      try { Save-PrvLastRows $git $prv $pairs $prvXf0 $maxB $snapFile } catch { Log ("실패: 비공개 저장소 지난번 목록 저장 중 오류 — {0}" -f $_.Exception.Message) }
      # ④ 안 올라간 기록이 있으면 올림
      $ahead = "$(& $git -C $prv rev-list --count origin/main..HEAD 2>$null)".Trim()
      if ($ahead -and $ahead -ne '0') {
        $pf = @(& $git -C $prv -c core.quotepath=false diff --name-only --diff-filter=d origin/main HEAD 2>$null | Where-Object { $_ -notlike '동기화상태/*' })   # 지운 것은 ②-2가 따로 기록
        & $git -C $prv -c credential.helper=manager push -q origin main 2>&1 | Out-Null
        if ($LASTEXITCODE -eq 0) { if ($pf.Count) { Log ("비공개 저장소 올림 {0}개: {1}" -f $pf.Count, (($pf | Select-Object -First 5) -join ', ')) } } else { Log "실패: 비공개 저장소에 올리기(push) 안 됨 → 다음 10분에 다시 함" }
      }
    }
  } catch { Log ("실패: 비공개 저장소 동기화 중 오류 — {0}" -f $_.Exception.Message) }
}

# ── 클로드 대화 기록 (2026-12-24 사용자: "데스크탑 대화 다 넘어오게 해줘") — 비공개 저장소의 PC별 가지 chat-PC이름에 압축해 최신 것만.
#    따로 스크립트(도구\대화기록_동기화.ps1), 실패해도 아래 공개 저장소 동기화는 계속. 빼는 대화 기준 = 비공개 구역 문서\업무도구\대화기록_동기화\빼는_낱말.txt
$chatPs = 'C:\ai\도구\대화기록_동기화.ps1'
if ((Test-Path "$prv\.git") -and (Test-Path -LiteralPath $chatPs)) { try { & $chatPs } catch { Log ("실패: 클로드 대화 기록 옮기기 — {0}" -f $_.Exception.Message) } }
$p0 = "$(& $git -C $repo rev-parse -q --verify origin/main 2>$null)".Trim()
& $git -C $repo pull --ff-only origin main 2>&1 | Out-Null
if ($LASTEXITCODE -ne 0) {
  # 두 PC가 거의 같은 때 올려 기록이 갈라지면 --ff-only 는 계속 실패함 → 이 PC 기록을 GitHub 것 위로 다시 얹어서 풂 (2026-12-11, 노트북 다시 씀)
  #   같은 파일을 두 PC에서 고쳤으면 이 PC 것이 남고, 다른 쪽 것은 GitHub 기록에 남음
  $hb = "$(& $git -C $repo rev-parse HEAD 2>$null)".Trim()
  & $git -C $repo pull --rebase -X theirs origin main 2>&1 | Out-Null
  if ($LASTEXITCODE -ne 0) { & $git -C $repo rebase --abort 2>&1 | Out-Null; Log "실패: GitHub에서 받아오기(pull) 안 됨 → 클로드에게 확인 요청"; exit }
  & $git -C $repo merge-base --is-ancestor $hb origin/main 2>$null
  if ($LASTEXITCODE -ne 0) { Log "알림: 두 PC 기록이 갈라져 있어 이 PC 기록을 GitHub 것 위로 다시 얹음(rebase)" }
}
$p1 = "$(& $git -C $repo rev-parse -q --verify origin/main 2>$null)".Trim()
if ($p0 -and $p1 -and $p0 -ne $p1) { $rf = @(& $git -C $repo -c core.quotepath=false diff --name-only $p0 $p1 2>$null); if ($rf.Count) { Log ("받음 {0}개: {1}" -f $rf.Count, (($rf | Select-Object -First 5) -join ', ')) } }

# 줄바꿈 그대로 맞춤 (2026-12-11) — 저장소에 .gitattributes('* -text' = 파일을 바이트 그대로)가 생긴 뒤 PC마다 한 번만
#   예전엔 git이 글자 파일 줄바꿈을 바꿔 저장·풀기(LF↔CRLF)해서, 다른 PC가 받은 스크립트·HTML·csv 301개와 PDF 1개(가면장)가 바이트까지 같지 않았음
#   → 작업폴더 파일 내용(git 해시)을 저장소 내용과 하나하나 비교해, 다른 것만 저장소 내용 그대로 다시 풂(바로 아래 GitHub → PC 복사로 이 PC 파일도 같아짐)
#   v1(update-index --really-refresh)은 크기·시각만 보고 내용을 안 읽어 노트북 150개를 못 찾았음(12/11 17:04 상태 보고로 확인)
#   v2(git hash-object --stdin-paths)는 PowerShell이 파일 이름 끝에 CR을 붙여 git이 하나도 못 읽음 → v3 = git과 같은 내용 해시(SHA-1 'blob 크기\0'+내용)를 직접 계산
#   v3은 다른 파일 153개를 바로 찾았지만 'checkout-index -f'가 크기·시각이 색인과 같으면 다시 안 써서 그대로였음(12/11 17:24 노트북 보고)
#   → v4 = 저장소 내용을 임시 파일로 꺼내(checkout-index --temp) 내용 해시를 확인하고, 줄바꿈(CR)만 다를 때만 작업폴더 파일과 바꿈
#     (진짜 내용이 다른 파일 = 아직 안 올라간 이 PC 수정일 수 있으니 안 건드림 → 평소처럼 올라감)
#   이 PC에서 고친 파일(PC 쪽이 작업폴더 사본과 크기·시각이 다름)도 건드리지 않음
#   (내용 해시 함수 Get-GitBlobHash 는 맨 위 도우미에 있음)
$eolMark = "$repo\.git\줄바꿈_그대로_v4.txt"
if ((Test-Path -LiteralPath "$repo\.gitattributes") -and -not (Test-Path -LiteralPath $eolMark)) {
  try {
    & $git -C $repo config core.autocrlf false
    $idx = @{}
    foreach ($ln in @(& $git -C $repo -c core.quotepath=false ls-files -s 2>$null)) { if ($ln -match '^\d+ ([0-9a-f]{40}) 0\t(.+)$') { $idx[$matches[2]] = $matches[1] } }
    if ($idx.Count -lt 100) { throw ("저장소 파일 목록을 못 읽음({0}개)" -f $idx.Count) }
    $chg = @(foreach ($k in $idx.Keys) { $wt0 = Join-Path $repo ($k -replace '/', '\'); if ((Test-Path -LiteralPath $wt0 -PathType Leaf) -and (Get-GitBlobHash $wt0) -ne $idx[$k]) { $k } })
    if ($chg.Count -gt [Math]::Max(400, $idx.Count / 2)) { throw ("저장소와 다른 파일이 너무 많음({0}/{1}) — 계산이 잘못됐을 수 있어 안 건드림" -f $chg.Count, $idx.Count) }
    $fixed = 0; $kept = @(); $diff = @()
    $l1 = [Text.Encoding]::GetEncoding(28591)   # 바이트를 글자 하나씩 그대로 (CR만 빼고 비교하려고)
    foreach ($f in $chg) {
      $wt = Join-Path $repo ($f -replace '/', '\')
      $pcf = if ($f -like '기초자료/*') { Join-Path $local ($f.Substring(5) -replace '/', '\') } elseif ($f -like 'PC백업_C_ai/*') { Join-Path 'C:\ai' ($f.Substring(10) -replace '/', '\') } else { $null }
      $a = Get-Item -LiteralPath $wt -Force -ErrorAction SilentlyContinue
      $b = if ($pcf) { Get-Item -LiteralPath $pcf -Force -ErrorAction SilentlyContinue } else { $null }
      if ($a -and $b -and ($a.Length -ne $b.Length -or [Math]::Abs(($a.LastWriteTimeUtc - $b.LastWriteTimeUtc).TotalSeconds) -gt 2)) { $kept += $f; continue }
      $tmpN = "$(& $git -C $repo -c core.quotepath=false checkout-index --temp -- $f 2>$null)".Split("`t")[0].Trim()
      $tmpP = if ($tmpN) { Join-Path $repo $tmpN } else { $null }
      try {
        if (-not $tmpP -or -not (Test-Path -LiteralPath $tmpP -PathType Leaf) -or (Get-GitBlobHash $tmpP) -ne $idx[$f] -or $a.Length -gt 100MB) { $kept += $f; continue }
        $sw = $l1.GetString([IO.File]::ReadAllBytes($wt)).Replace("`r", '')
        $st = $l1.GetString([IO.File]::ReadAllBytes($tmpP)).Replace("`r", '')
        if (-not [string]::Equals($sw, $st, [StringComparison]::Ordinal)) { $diff += $f; continue }   # 줄바꿈 말고 내용이 다름 → 안 건드림
        Move-Item -LiteralPath $tmpP -Destination $wt -Force; $tmpP = $null
        if ((Get-GitBlobHash $wt) -eq $idx[$f]) { $fixed++ } else { $kept += $f }
      } finally { if ($tmpP -and (Test-Path -LiteralPath $tmpP)) { Remove-Item -LiteralPath $tmpP -Force -ErrorAction SilentlyContinue } }
    }
    & $git -C $repo update-index -q --refresh 2>&1 | Out-Null
    [IO.File]::WriteAllText($eolMark, ("{0:yyyy-MM-dd HH:mm} 저장소 내용대로 다시 풂 {1}개 / 내용이 달라 둠 {2}개 / 이 PC에서 고친 것이라 둠 {3}개`r`n{4}" -f (Get-Date), $fixed, $diff.Count, $kept.Count, (@($diff) + @($kept) -join "`r`n")), [Text.Encoding]::UTF8)
    if ($fixed -or $kept.Count -or $diff.Count) { Log ("줄바꿈 그대로 맞춤(한 번만): 저장소 내용대로 다시 풂 {0}개{1}{2}" -f $fixed, $(if ($diff.Count) { " / 내용이 달라 둠 {0}개: {1}" -f $diff.Count, (($diff | Select-Object -First 3) -join ', ') } else { '' }), $(if ($kept.Count) { " / 이 PC에서 고친 것이라 둠 {0}개: {1}" -f $kept.Count, (($kept | Select-Object -First 3) -join ', ') } else { '' })) }
  } catch {   # 한 번만 시도하고 결과를 남김(매 10분 실패 기록이 쌓이지 않게) — 상태 보고 머리 '#줄바꿈맞춤'으로 다른 PC에서도 보임
    Log ("실패: 줄바꿈 맞춤 중 오류 — {0}" -f $_.Exception.Message)
    try { [IO.File]::WriteAllText($eolMark, ("{0:yyyy-MM-dd HH:mm} 실패: {1}" -f (Get-Date), $_.Exception.Message), [Text.Encoding]::UTF8) } catch {}
  }
}
$opt = @('/E', '/XO', '/XF', '~$*', 'Thumbs.db', '/R:1', '/W:1', '/NFL', '/NDL', '/NJH', '/NJS', '/NP')
robocopy "$repo\기초자료" $local @opt | Out-Null     # GitHub → PC
robocopy $local "$repo\기초자료" @opt | Out-Null     # PC → GitHub

# C:\ai 나머지 전부 ↔ PC백업_C_ai/ — 노트북 ↔ 데스크탑 연동 (데스크탑 방식 합침 2026-11-06). 기초자료·.git·동기화기록은 제외
#   C:\ai\지출결의서 도 제외 (2026-12-01, 카드 전표·영수증 자료 — 공개 저장소에 올리면 안 됨)
#   C:\ai\법인카드 마감(이화성) 도 제외 (2026-12-02 이름 바꿈, 옛 이름도 같이 제외) (2026-12-01, 카드 승인내역·청구서·사용 보고서 — 공개 저장소에 올리면 안 됨)
$all = "C:\ai"; $bak = "$repo\PC백업_C_ai"
$opt3 = @('/E', '/XO', '/XD', "$all\.git", "$all\국내 해외 노빅스개발", "$all\기초자료", "$all\지출결의서", "$all\법인카드 마감", "$all\법인카드 마감(이화성)", "$all\도구\신용카드", "$bak\.git", "$bak\기초자료", "$bak\지출결의서", "$bak\법인카드 마감", "$bak\법인카드 마감(이화성)", "$bak\도구\신용카드", '신용카드', '/XF', '~$*', 'Thumbs.db', '.gitkeep', '동기화기록.txt', '/R:1', '/W:1', '/NFL', '/NDL', '/NJH', '/NJS', '/NP')
robocopy $bak $all @opt3 | Out-Null     # GitHub → PC
robocopy $all $bak @opt3 | Out-Null     # PC → GitHub
# C:\ai 맨 위엔 사용자가 쓰는 3개(국내 해외 노빅스개발·매월 매출마감 자료만들기·지출결의서)만 보이게 — 나머지는 숨김 (2026-12-01 사용자 요청)
#   robocopy가 GitHub → PC 때 폴더 속성을 되돌리므로 매번 다시 숨김. CLAUDE.md는 C:\ai\.claude\CLAUDE.md 에 있음
foreach ($hd in '도구', '백업', '.claude', '.vscode', '.git') {
  $it = Get-Item -LiteralPath "$all\$hd" -Force -ErrorAction SilentlyContinue
  if ($it -and -not ($it.Attributes -band [IO.FileAttributes]::Hidden)) { $it.Attributes = $it.Attributes -bor [IO.FileAttributes]::Hidden }
}
# 빈 폴더 표시용 .gitkeep (PC 쪽으로는 안 가져옴)
foreach ($top in "$repo\기초자료", $bak) {
  Get-ChildItem $top -Directory -Recurse -Force | ? { -not (Get-ChildItem $_.FullName -Force) } | % { New-Item -ItemType File -Path (Join-Path $_.FullName '.gitkeep') | Out-Null }
}

& $git -C $repo add -A "기초자료" "PC백업_C_ai" 2>&1 | Out-Null
& $git -C $repo diff --cached --quiet
if ($LASTEXITCODE -ne 0) {   # 바뀐 것이 있을 때만 기록(commit)
  $files = @(& $git -C $repo -c core.quotepath=false diff --cached --name-only)
  & $git -C $repo commit -m ("자동 동기화 {0:yyyy-MM-dd HH:mm} ({1}개 파일)" -f (Get-Date), $files.Count) 2>&1 | Out-Null
}
# 안 올라간 기록이 있으면 올림 — 지난번에 기록만 하고 인터넷이 끊겨 못 올린 것도 다음 10분에 올라감 (2026-12-11)
$ahead = "$(& $git -C $repo rev-list --count origin/main..HEAD 2>$null)".Trim()
if ($ahead -and $ahead -ne '0') {
  $files = @(& $git -C $repo -c core.quotepath=false diff --name-only origin/main HEAD 2>$null)
  & $git -C $repo -c credential.helper=manager push origin main 2>&1 | Out-Null
  if ($LASTEXITCODE -eq 0) { Log ("올림 {0}개: {1}" -f $files.Count, (($files | select -First 5) -join ', ')) } else { Log "실패: GitHub에 올리기(push) 안 됨 → 다음 10분에 다시 함(계속되면 인터넷·로그인 확인)" }
}

# ── 상태 보고 (2026-12-11, 사용자: "노트북으로 자동으로 잘 넘어가는지 정확하게 확인")
#   위에서 맞추는 파일 전부(같은 제외 규칙)의 목록 = 구분·경로·크기·MD5(내용 지문)·수정시각 → 비공개 저장소 동기화상태\<PC이름>.tsv
#   → 다른 PC 목록과 한 줄씩 비교: 도구\동기화_비교.ps1 (바탕화면 '지금 동기화' 창에도 나옴)
#   목록이 바뀔 때만 올림(안 바뀌면 GitHub 기록 안 늘어남). MD5는 크기·수정시각이 그대로면 지난번 값을 다시 씀(.git\상태_MD5.tsv)
#   수정시각은 PC마다 다를 수 있음(받은 PC는 받은 때) — 비교는 경로·크기·MD5로만. 이 부분이 실패해도 동기화 자체엔 영향 없음
#   비공개 저장소 '지운 파일 맞추기'는 .git\지난_동기화_목록.tsv 가 없을 때(새 방식 첫 실행)만 이 목록을 대신 씀(2026-12-16). 파일 모으기 Get-SyncFiles 는 맨 위 도우미에 있음
if ((Test-Path "$prv\.git") -and $pairs) {
  try {
    $stDir = "$prv\동기화상태"; New-Item -ItemType Directory -Force $stDir | Out-Null
    $stRel = "동기화상태/$($env:COMPUTERNAME).tsv"; $stFile = Join-Path $stDir "$($env:COMPUTERNAME).tsv"
    $cacheF = "$prv\.git\상태_MD5.tsv"; $cache = @{}
    if (Test-Path -LiteralPath $cacheF) { foreach ($ln in [IO.File]::ReadAllLines($cacheF, [Text.Encoding]::UTF8)) { $c = $ln -split "`t"; if ($c.Count -eq 4) { $cache[$c[0]] = $c } } }
    $newCache = New-Object System.Collections.Generic.List[string]; $cacheDirty = $false
    $md5 = [Security.Cryptography.MD5]::Create()
    $groups = @(
      [pscustomobject]@{ L = 'C:\ai'; Root = 'C:\ai'; XdFull = @('C:\ai\.git', 'C:\ai\국내 해외 노빅스개발', 'C:\ai\기초자료', 'C:\ai\지출결의서', 'C:\ai\법인카드 마감', 'C:\ai\법인카드 마감(이화성)', 'C:\ai\도구\신용카드'); XdName = @('신용카드'); Xf = @('~$*', 'Thumbs.db', '.gitkeep', '동기화기록.txt'); Max = 0 },
      [pscustomobject]@{ L = '국내 해외 노빅스개발'; Root = $local; XdFull = @(); XdName = @(); Xf = @('~$*', 'Thumbs.db', '.gitkeep'); Max = 0 }
    )
    foreach ($p in $pairs) { $groups += [pscustomobject]@{ L = $p.Rp; Root = $p.Pc; XdFull = @(); XdName = @($p.Xd | Where-Object { $_ }); Xf = @($prvXf0) + @($p.Xf | Where-Object { $_ }); Max = $maxB } }
    $rows = New-Object System.Collections.Generic.List[string]
    foreach ($g in $groups) {
      if (-not $g.Root -or -not (Test-Path -LiteralPath $g.Root)) { continue }
      $rootLen = $g.Root.TrimEnd('\').Length + 1
      foreach ($fi in (Get-SyncFiles $g.Root $g.XdFull $g.XdName $g.Xf $g.Max)) {
        $ticks = [string]$fi.LastWriteTimeUtc.Ticks; $len = [string]$fi.Length; $c = $cache[$fi.FullName]
        if ($c -and $c[1] -eq $len -and $c[2] -eq $ticks) { $hx = $c[3] }
        else {
          $hx = '읽기실패'; $fsm = $null; $cacheDirty = $true
          try { $fsm = [IO.File]::Open($fi.FullName, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite); $hx = ([BitConverter]::ToString($md5.ComputeHash($fsm)) -replace '-', '').ToLower() } catch {} finally { if ($fsm) { $fsm.Dispose() } }
        }
        if ($hx -ne '읽기실패') { $newCache.Add(($fi.FullName, $len, $ticks, $hx) -join "`t") }
        $rows.Add(($g.L, ($fi.FullName.Substring($rootLen) -replace '\\', '/'), $len, $hx, $fi.LastWriteTime.ToString('yyyy-MM-dd HH:mm')) -join "`t")
      }
    }
    $rows.Sort([StringComparer]::Ordinal)
    # 머리에 이번 동기화에서 난 실패(시각 뺀 글)·줄바꿈 맞춤 결과도 — 동기화기록.txt는 PC마다 따로라 다른 PC에서 못 보므로 (바뀔 때만 다시 올라감)
    #   이미 지나간(해결된) 실패는 안 넣음: 다음 실행이 실패 없이 끝나면 '없음'으로 돌아감
    $runFail = @(if (Test-Path -LiteralPath $log) { [IO.File]::ReadAllLines($log, [Text.Encoding]::UTF8) | Select-Object -Skip $logN0 | Where-Object { $_ -match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}\s+실패' } | ForEach-Object { $_ -replace '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}\s+', '' } })
    $failTxt = if ($runFail.Count) { $runFail -join ' / ' } else { '없음' }
    $eolTxt = if (Test-Path -LiteralPath $eolMark) { "$([IO.File]::ReadAllLines($eolMark, [Text.Encoding]::UTF8) | Select-Object -First 1)" } else { '아직 안 함' }
    $core = @("#PC`t$($env:COMPUTERNAME)", "#사용자`t$($env:USERNAME)", "#파일수`t$($rows.Count)", "#이번실패`t$failTxt", "#줄바꿈맞춤`t$eolTxt", "구분`t경로`t크기`tMD5`t수정시각") + @($rows)
    $oldCore = @(if (Test-Path -LiteralPath $stFile) { [IO.File]::ReadAllLines($stFile, [Text.Encoding]::UTF8) | Where-Object { $_ -notlike '#만든때*' } })
    if (($oldCore -join "`n") -ne ($core -join "`n")) {   # 목록이 바뀌었을 때만 올림
      $txt = (@($core[0..2]) + @("#만든때`t{0:yyyy-MM-dd HH:mm}" -f (Get-Date)) + @($core[3..($core.Count - 1)])) -join "`n"
      [IO.File]::WriteAllText($stFile, $txt + "`n", (New-Object System.Text.UTF8Encoding $true))
      & $git -C $prv add -- $stRel 2>&1 | Out-Null
      & $git -C $prv commit -q -m ("{0} 상태 보고 {1:yyyy-MM-dd HH:mm} (파일 {2}개)" -f $env:COMPUTERNAME, (Get-Date), $rows.Count) -- $stRel 2>&1 | Out-Null
      & $git -C $prv -c credential.helper=manager push -q origin main 2>&1 | Out-Null   # 안 되면(다른 PC가 막 올림) 다음 10분에 같이 올라감
    }
    if ($cacheDirty -or $newCache.Count -ne $cache.Count) { [IO.File]::WriteAllLines($cacheF, $newCache, (New-Object System.Text.UTF8Encoding $false)) }
  } catch { Log ("실패: 상태 보고 만들기 중 오류 — {0}" -f $_.Exception.Message) }
}
