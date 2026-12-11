# C:\ai ↔ GitHub 자동 동기화 — 작업 스케줄러가 10분마다 실행. 노트북·데스크탑 모두 개인 저장소 date 한 곳으로
#   + 공개로 못 올리는 자료(카드·메모리·바탕화면 등)는 비공개 저장소 ai-private 로 (2026-12-11, 아래 '비공개 저장소' 부분)

# 지출결의서 도구(영수증·카드) 중 스크립트만 C:\ai\도구\신용카드로 복사해서 같이 백업 — 엑셀·PDF 같은 자료는 안 올림 (사용자 결정 2026-11-19)
#   2026-12-01: 바탕화면\지출결의서 → C:\ai\지출결의서, 바탕화면\ai\신용카드 ai → C:\ai\지출결의서\도구 로 옮김
#   C:\ai\지출결의서 폴더 자체는 공개 저장소에 안 올림(아래 $opt3의 /XD) — 카드 전표·영수증 자료라서
#   2026-12-11~: C:\ai\지출결의서 전체는 비공개 저장소 ai-private 로 다른 PC와 맞춤(아래) — 다른 PC에서 손으로 복사할 필요 없음
$deskTool = 'C:\ai\지출결의서\도구'
if (Test-Path $deskTool) {
  $toolBak = 'C:\ai\도구\신용카드'
  New-Item -ItemType Directory -Force $toolBak | Out-Null
  robocopy $deskTool $toolBak *.ps1 *.js *.md *.txt /S /XO /XD 백업* /R:1 /W:1 /NFL /NDL /NJH /NJS /NP | Out-Null
}
#   C:\ai\국내 해외 노빅스개발 ↔ 기초자료/, C:\ai 나머지 전부 ↔ PC백업_C_ai/ (회사 저장소 부분은 2026-11-06부터 꺼 둠)
#  2) GitHub → PC: 다른 곳에서 GitHub에 올린 파일을 이 PC 폴더로 (더 새 파일만)
#  3) PC → GitHub: 이 PC 폴더에 넣은 파일을 GitHub로 (더 새 파일만, 지우지는 않음)
$git = "C:\Program Files\Git\cmd\git.exe"; $repo = "C:\ai_github\date"; $local = "C:\ai\국내 해외 노빅스개발"; $url = "https://github.com/a01042102350/date"
$log = "C:\ai\도구\동기화기록.txt"
function Log($m) { Add-Content -Path $log -Value ("{0:yyyy-MM-dd HH:mm}  {1}" -f (Get-Date), $m) -Encoding UTF8 }
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}   # git이 내보내는 한글 파일 이름이 기록에서 깨지지 않게 (2026-12-11: 작업 스케줄러로 돈 13:48 줄이 깨졌었음)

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
#   순서: ① PC → 저장소 복사·기록(commit) ② GitHub에서 받기(rebase — 같은 파일을 두 PC에서 고쳤으면 이 PC 것이 이김, 다른 쪽 것은 GitHub 기록에 남음)
#         ③ 저장소 → PC 복사 ④ GitHub에 올리기. 더 새 파일이 이김, 지운 파일은 안 지움, 50MB 넘는 파일은 안 올림(GitHub 한도 — 기록에 한 줄)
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
    $po = @('/E', '/XO', "/MAX:$maxB", '/R:1', '/W:1', '/NFL', '/NDL', '/NJH', '/NJS', '/NP')
    function PrvCopy($from, $to, $xf, $xd) {
      $a = @($from, $to) + $po + @('/XF', '~$*', 'Thumbs.db', 'desktop.ini', '*.tmp') + @($xf | Where-Object { $_ })
      $xd2 = @($xd | Where-Object { $_ }); if ($xd2.Count) { $a += @('/XD') + $xd2 }   # 빼는 폴더(이름, * 가능)
      robocopy @a | Out-Null
    }
    # ① PC → 저장소, 기록
    foreach ($p in $pairs) { if ($p.Pc -and (Test-Path -LiteralPath $p.Pc)) { PrvCopy $p.Pc "$prv\$($p.Rp)" $p.Xf $p.Xd } }
    $big = @(foreach ($p in $pairs) { if ($p.Pc -and (Test-Path -LiteralPath $p.Pc)) { Get-ChildItem -LiteralPath $p.Pc -Recurse -File -Force -ErrorAction SilentlyContinue | Where-Object { $_.Length -gt $maxB -and $_.Extension -notin '.lnk', '.url' } | ForEach-Object { $_.FullName } } })
    $bigTxt = ($big | Sort-Object) -join ' | '; $bigSt = "$prv\.git\큰파일_목록.txt"   # 목록이 바뀔 때만 기록에 한 줄
    $bigOld = if (Test-Path -LiteralPath $bigSt) { [IO.File]::ReadAllText($bigSt).Trim() } else { '' }
    if ($bigTxt -ne $bigOld) { [IO.File]::WriteAllText($bigSt, $bigTxt); if ($bigTxt) { Log ("비공개 저장소: 50MB 넘어 안 올리는 파일 {0}개 — {1}" -f $big.Count, $bigTxt) } }
    & $git -C $prv add -A 2>&1 | Out-Null
    & $git -C $prv diff --cached --quiet
    if ($LASTEXITCODE -ne 0) { & $git -C $prv commit -q -m ("{0} 동기화 {1:yyyy-MM-dd HH:mm}" -f $env:COMPUTERNAME, (Get-Date)) 2>&1 | Out-Null }
    # ② GitHub에서 받기 (다른 PC가 올린 파일은 '받음'으로 기록 — 바탕화면 '지금 동기화' 창에 보임)
    $o0 = "$(& $git -C $prv rev-parse -q --verify origin/main 2>$null)".Trim()
    & $git -C $prv -c credential.helper=manager pull -q --rebase -X theirs origin main 2>&1 | Out-Null
    if ($LASTEXITCODE -ne 0) {
      & $git -C $prv rebase --abort 2>&1 | Out-Null
      Log "실패: 비공개 저장소에서 받아오기(pull) 안 됨 → 인터넷·GitHub 로그인 확인, 계속되면 클로드에게 확인 요청"
    } else {
      $o1 = "$(& $git -C $prv rev-parse -q --verify origin/main 2>$null)".Trim()
      if ($o0 -and $o1 -and $o0 -ne $o1) { $rf = @(& $git -C $prv -c core.quotepath=false diff --name-only $o0 $o1 2>$null); if ($rf.Count) { Log ("비공개 저장소 받음 {0}개: {1}" -f $rf.Count, (($rf | Select-Object -First 5) -join ', ')) } }
      # ③ 저장소 → PC
      foreach ($p in $pairs) { if ($p.Pc -and (Test-Path -LiteralPath "$prv\$($p.Rp)")) { PrvCopy "$prv\$($p.Rp)" $p.Pc $p.Xf $p.Xd } }
      # ④ 안 올라간 기록이 있으면 올림
      $ahead = "$(& $git -C $prv rev-list --count origin/main..HEAD 2>$null)".Trim()
      if ($ahead -and $ahead -ne '0') {
        $pf = @(& $git -C $prv -c core.quotepath=false diff --name-only origin/main HEAD 2>$null)
        & $git -C $prv -c credential.helper=manager push -q origin main 2>&1 | Out-Null
        if ($LASTEXITCODE -eq 0) { Log ("비공개 저장소 올림 {0}개: {1}" -f $pf.Count, (($pf | Select-Object -First 5) -join ', ')) } else { Log "실패: 비공개 저장소에 올리기(push) 안 됨 → 다음 10분에 다시 함" }
      }
    }
  } catch { Log ("실패: 비공개 저장소 동기화 중 오류 — {0}" -f $_.Exception.Message) }
}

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
$opt = @('/E', '/XO', '/XF', '~$*', 'Thumbs.db', '/R:1', '/W:1', '/NFL', '/NDL', '/NJH', '/NJS', '/NP')
robocopy "$repo\기초자료" $local @opt | Out-Null     # GitHub → PC
robocopy $local "$repo\기초자료" @opt | Out-Null     # PC → GitHub

# C:\ai 나머지 전부 ↔ PC백업_C_ai/ — 노트북 ↔ 데스크탑 연동 (데스크탑 방식 합침 2026-11-06). 기초자료·.git·동기화기록은 제외
#   C:\ai\지출결의서 도 제외 (2026-12-01, 카드 전표·영수증 자료 — 공개 저장소에 올리면 안 됨)
#   C:\ai\법인카드 마감(이화성) 도 제외 (2026-12-02 이름 바꿈, 옛 이름도 같이 제외) (2026-12-01, 카드 승인내역·청구서·사용 보고서 — 공개 저장소에 올리면 안 됨)
$all = "C:\ai"; $bak = "$repo\PC백업_C_ai"
$opt3 = @('/E', '/XO', '/XD', "$all\.git", "$all\국내 해외 노빅스개발", "$all\기초자료", "$all\지출결의서", "$all\법인카드 마감", "$all\법인카드 마감(이화성)", "$bak\.git", "$bak\기초자료", "$bak\지출결의서", "$bak\법인카드 마감", "$bak\법인카드 마감(이화성)", '/XF', '~$*', 'Thumbs.db', '.gitkeep', '동기화기록.txt', '/R:1', '/W:1', '/NFL', '/NDL', '/NJH', '/NJS', '/NP')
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
if ($LASTEXITCODE -eq 0) { exit }   # 바뀐 것 없음
$files = @(& $git -C $repo -c core.quotepath=false diff --cached --name-only)
& $git -C $repo commit -m ("자동 동기화 {0:yyyy-MM-dd HH:mm} ({1}개 파일)" -f (Get-Date), $files.Count) 2>&1 | Out-Null
& $git -C $repo -c credential.helper=manager push origin main 2>&1 | Out-Null
if ($LASTEXITCODE -eq 0) { Log ("올림 {0}개: {1}" -f $files.Count, (($files | select -First 5) -join ', ')) } else { Log "실패: GitHub에 올리기(push) 안 됨 → 로그인 확인 필요" }
