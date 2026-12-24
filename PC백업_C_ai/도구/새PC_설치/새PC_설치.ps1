# 새 PC 설치 (처음 한 번만) — 이 파일 하나만 있으면 됨, 어디서 실행해도 됨 (설치방법.txt 참고)
#  0) 계정 이름 확인  1) 엑셀 확인  2) Git 설치(없으면)
#  3) 저장소 2개 받기: date(공개 — 월마감 도구·기초자료·CLAUDE.md) + ai-private(비공개 — 카드 자료·클로드 메모리·바탕화면 등, 2026-12-11~)
#  4) date → C:\ai  5) ai-private → C:\ai\지출결의서·법인카드 마감(이화성), 클로드 메모리, 바탕화면, 문서\업무도구·개인자료
#  6) 클로드 설정(이 PC에 없을 때만)  7) 바탕화면 바로가기(지출결의서·지금 동기화)  8) VS Code·Claude Code(없으면)  9) 10분 자동 동기화 등록(배터리여도 돌게)
#  설치 뒤에는 이 PC와 다른 PC가 두 저장소로 10분마다 맞춰짐 (더 새 파일이 이김, 지우지는 않음)
$ErrorActionPreference = 'Stop'
# ISE나 x86(32비트) PowerShell로 열었으면 → 보통(64비트) Windows PowerShell 새 창에서 이어서 실행 (2026-12-11, 노트북에서 셋 중 뭘 열지 헷갈림)
$me = $MyInvocation.MyCommand.Path
if ($me -and ($psISE -or ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess))) {
  $ps = if ([Environment]::Is64BitProcess) { "$env:windir\System32\WindowsPowerShell\v1.0\powershell.exe" } else { "$env:windir\Sysnative\WindowsPowerShell\v1.0\powershell.exe" }
  "※ ISE나 x86 PowerShell이라서, 보통 PowerShell 새 창을 열어 설치를 이어 갑니다. 새로 뜬 파란 창을 보세요."
  Start-Process -FilePath $ps -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-NoExit', '-File', "`"$me`"")
  return
}
$git = "C:\Program Files\Git\cmd\git.exe"
$repoUrl = "https://github.com/a01042102350/date"; $repo = "C:\ai_github\date"
$prvUrl = "https://github.com/a01042102350/ai-private.git"; $prv = "C:\ai_github\ai-private"
$desk = [Environment]::GetFolderPath('Desktop'); $docs = [Environment]::GetFolderPath('MyDocuments')
function G { $old = $ErrorActionPreference; $ErrorActionPreference = 'Continue'; & $git @args 2>&1 | ForEach-Object { Write-Host "   $_" }; $code = $LASTEXITCODE; $ErrorActionPreference = $old; return $code }   # git 메시지는 화면에만, 오류로 멈추지 않게

"0) 이 PC 계정: $($env:USERNAME)"
$otherUser = $env:USERNAME -ne 'user'
if ($otherUser) { "   ※ 데스크탑 계정 이름은 'user' 입니다. 7)에서 작업용 엣지 바로가기를 이 PC용으로 바탕화면에 따로 만듭니다." }

"1) 엑셀 확인"
if (-not (Test-Path 'Registry::HKEY_CLASSES_ROOT\Excel.Application')) { "   ※ 엑셀이 아직 없습니다. 자료는 그대로 받아 두고, 엑셀을 쓰는 도구는 엑셀(오피스)을 깐 뒤에 됩니다." }   # 2026-12-11: 새 노트북은 오피스가 나중일 수 있어 멈추지 않음
else { "   엑셀 있음" }

"2) Git 확인"
if (-not (Test-Path $git)) { "   Git 설치 중..."; winget install --id Git.Git -e --source winget --accept-package-agreements --accept-source-agreements --silent; if (-not (Test-Path $git)) { throw "Git 설치 실패 — https://git-scm.com 에서 직접 설치해 주세요." } }
"   Git 있음"

"3) 저장소 2개 받기 (GitHub 로그인 창이 뜨면 a01042102350 계정으로 로그인)"
New-Item -ItemType Directory -Force "C:\ai_github" | Out-Null
#   중간에 멈춰(Ctrl+C·창 닫기) 덜 받아진 저장소 폴더가 남았으면 지우고 다시 받음 (C:\ai_github 안의 받기용 폴더만 — 실제 자료는 C:\ai 쪽) (2026-12-11)
function HasCommit($dir) { if (-not (Test-Path "$dir\.git")) { return $false }; $old = $ErrorActionPreference; $ErrorActionPreference = 'Continue'; & $git -C $dir rev-parse -q --verify HEAD 2>$null | Out-Null; $ok = ($LASTEXITCODE -eq 0); $ErrorActionPreference = $old; return $ok }
function DropBroken($dir) { if ($dir -like 'C:\ai_github\*' -and (Test-Path -LiteralPath $dir) -and -not (HasCommit $dir)) { "   덜 받아진 것 지우고 다시 받음: $dir"; Remove-Item -LiteralPath $dir -Recurse -Force } }
DropBroken $repo
if (-not (Test-Path "$repo\.git")) { $null = G -c credential.helper=manager clone -c core.autocrlf=false -c core.quotepath=false -c core.longpaths=true $repoUrl $repo } else { $null = G -C $repo -c credential.helper=manager pull --ff-only origin main }   # 줄바꿈 그대로(2026-12-11, 저장소 .gitattributes '* -text'와 같이)
if (-not (HasCommit $repo)) { throw "date 저장소를 받지 못했습니다. 인터넷을 확인하고 ↑(위쪽 화살표) → Enter 로 다시 해 주세요." }
"   date 받음"
DropBroken $prv
if (-not (Test-Path "$prv\.git")) { $null = G -c credential.helper=manager clone -c core.autocrlf=false -c core.quotepath=false -c core.longpaths=true $prvUrl $prv } else { $null = G -C $prv -c credential.helper=manager pull --rebase origin main }
if (-not (HasCommit $prv)) { throw "비공개 저장소(ai-private)를 받지 못했습니다(GitHub 로그인 안 됨). ↑(위쪽 화살표) → Enter 로 다시 하고, GitHub 창에서 'Sign in with a code'를 눌러 보세요." }
"   ai-private 받음"
foreach ($r in $repo, $prv) { $null = G -C $r config user.name "a01042102350"; $null = G -C $r config user.email "rlrn1234@ds-al.com"; $null = G -C $r config core.quotepath false }

"4) date → C:\ai"
$o = @('/E', '/XO', '/XF', '~$*', '.gitkeep', '동기화기록.txt', '/R:1', '/W:1', '/NFL', '/NDL', '/NJH', '/NJS', '/NP')
New-Item -ItemType Directory -Force "C:\ai\도구", "C:\ai\국내 해외 노빅스개발" | Out-Null
robocopy "$repo\기초자료" "C:\ai\국내 해외 노빅스개발" @o | Out-Null
if (Test-Path "$repo\PC백업_C_ai") { robocopy "$repo\PC백업_C_ai" "C:\ai" @o | Out-Null }
"   C:\ai\국내 해외 노빅스개발, C:\ai\도구, C:\ai\.claude\CLAUDE.md 등 복사 완료"

"5) ai-private → 카드 자료·클로드 메모리·바탕화면·문서"
$po = @('/E', '/XO', '/XF', '~$*', 'Thumbs.db', 'desktop.ini', '*.tmp', '/R:1', '/W:1', '/NFL', '/NDL', '/NJH', '/NJS', '/NP')
$mem = Join-Path $env:USERPROFILE ".claude\projects\c--ai\memory"
$pairs = [ordered]@{ '지출결의서' = 'C:\ai\지출결의서'; '법인카드 마감(이화성)' = 'C:\ai\법인카드 마감(이화성)'; '클로드메모리' = $mem; '바탕화면' = $desk; '문서_업무도구' = "$docs\업무도구"; '문서_개인자료' = "$docs\개인자료" }
foreach ($k in $pairs.Keys) {
  if ($pairs[$k] -and (Test-Path -LiteralPath "$prv\$k")) { robocopy "$prv\$k" $pairs[$k] @po | Out-Null; "   {0} → {1}" -f $k, $pairs[$k] }
}

"6) 클로드 설정 (이 PC에 없을 때만)"
$cs = Join-Path $env:USERPROFILE ".claude\settings.json"
if (-not (Test-Path $cs) -and (Test-Path "$prv\클로드설정\settings.json")) {
  New-Item -ItemType Directory -Force (Split-Path $cs) | Out-Null
  $j = [IO.File]::ReadAllText("$prv\클로드설정\settings.json") -replace [regex]::Escape('C:\\Users\\user\\Desktop'), ($desk -replace '\\', '\\')
  [IO.File]::WriteAllText($cs, $j, (New-Object System.Text.UTF8Encoding $false))
  "   만듦: $cs (데스크탑과 같은 설정 — 클로드가 바탕화면도 읽고, 확인 창이 덜 뜸)"
} else { "   이미 있어서 그대로 둠" }

"7) 바탕화면 바로가기"
$sh = New-Object -ComObject WScript.Shell
$l = $sh.CreateShortcut((Join-Path $desk '지출결의서.lnk')); $l.TargetPath = 'C:\ai\지출결의서'; $l.Save(); "   지출결의서 → C:\ai\지출결의서"
$l = $sh.CreateShortcut((Join-Path $desk '지금 동기화.lnk')); $l.TargetPath = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
$l.Arguments = '-NoProfile -ExecutionPolicy Bypass -File "C:\ai\도구\지금_동기화.ps1"'; $l.WorkingDirectory = 'C:\ai\도구'; $l.Description = '10분 안 기다리고 지금 바로 GitHub와 맞춤(받기+올리기)'; $l.Save(); "   지금 동기화 (바로 받기·올리기)"
$edge = 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
if (-not (Test-Path $edge)) { "   ※ 엣지가 '$edge' 에 없습니다. 카드 도구(영수증·지출결의서)는 이 위치의 엣지를 씁니다 — 클로드에게 알려 주세요." }
elseif ($otherUser) {
  $l = $sh.CreateShortcut((Join-Path $desk '작업용 엣지(그룹웨어 로그인).lnk')); $l.TargetPath = $edge
  $l.Arguments = "--user-data-dir=`"$env:LOCALAPPDATA\영수증_작업용엣지`" --remote-debugging-port=9333 --remote-allow-origins=http://127.0.0.1:9333 --no-first-run https://gw.ds-al.com/"
  $l.Save(); "   작업용 엣지(이 PC용) — C:\ai\지출결의서 안 '1. 작업용 엣지' 대신 바탕화면의 이것을 쓰세요"
}

"8) VS Code·Claude Code 확인"
$code = "$env:LOCALAPPDATA\Programs\Microsoft VS Code\bin\code.cmd"
if (-not (Test-Path $code) -and (Test-Path "C:\Program Files\Microsoft VS Code\bin\code.cmd")) { $code = "C:\Program Files\Microsoft VS Code\bin\code.cmd" }
if (-not (Test-Path $code)) {
  "   VS Code 설치 중..."
  $ErrorActionPreference = 'Continue'; winget install --id Microsoft.VisualStudioCode -e --scope user --source winget --accept-package-agreements --accept-source-agreements --silent | Out-Null; $ErrorActionPreference = 'Stop'
  if (-not (Test-Path $code)) { $code = "C:\Program Files\Microsoft VS Code\bin\code.cmd" }
}
if (Test-Path $code) {
  $ErrorActionPreference = 'Continue'; & $code --install-extension anthropic.claude-code 2>&1 | Out-Null; $ErrorActionPreference = 'Stop'
  "   VS Code 있음, Claude Code 확장 설치(이미 있으면 그대로)"
} else { "   ※ VS Code를 못 깔았습니다 — https://code.visualstudio.com 에서 설치 후 확장에서 'Claude Code' 설치" }

"9) 10분 자동 동기화 등록"
$p = "C:\ai\도구\깃허브_자동동기화.ps1"
# 2026-12-24: 창 없이(conhost --headless) 켬 — 노트북에서 12/21 절전 뒤부터 작업 스케줄러가 새 검은 창을 만드는 프로그램(powershell·cmd)은
#   켜지자마자 멈춰(스레드 1개, 0% CPU) 3일 동안 자동 동기화가 안 됐음. 창 없이 켜면 정상이고 작업도 스크립트 끝까지 기다림.
$act = New-ScheduledTaskAction -Execute "conhost.exe" -Argument "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$p`""
$trg = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 10)
$set = New-ScheduledTaskSettingsSet -StartWhenAvailable -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 15) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
Register-ScheduledTask -TaskName "월마감_깃허브_동기화" -Action $act -Trigger $trg -Settings $set -Description "C:\ai ↔ GitHub(a01042102350/date 공개 + ai-private 비공개) 10분마다 동기화" -Force | Out-Null
"   등록 완료 (노트북이 배터리로 돌 때도 동기화)"
""
"설치 끝. 이제 이 PC와 데스크탑이 10분마다 자동으로 맞춰집니다."
"  - 월마감 도구·기초자료 = 공개 저장소 date / 카드 자료·클로드 메모리·바탕화면·문서 = 비공개 저장소 ai-private"
"  - 같은 파일을 두 PC에서 동시에 고치지 마세요 (한쪽에서 끝내고 10~20분 뒤 다른 쪽에서)"
"  - 바로 맞추려면 바탕화면 '지금 동기화' 아이콘 (노트북 덮기 전에 한 번 누르기)"
"다음: VS Code에서 C:\ai 폴더를 열고 Claude Code에 로그인한 뒤 말하면 됩니다."
"      그룹웨어는 작업용 엣지로 이 PC에서 한 번 로그인하세요 (로그인은 PC마다 따로)."
