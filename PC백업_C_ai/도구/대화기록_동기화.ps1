# 클로드 대화 기록을 PC 사이로 옮김 (2026-12-24 사용자: "데스크탑 대화 다 넘어오게 해줘, 동기화 부탁해")
#   깃허브_자동동기화.ps1 이 비공개 저장소 동기화 다음에 부름(실패해도 나머지 동기화는 계속).
#   - 올리기: 이 PC 대화(%USERPROFILE%\.claude\projects\c--ai\*.jsonl)를 압축(.gz)해 비공개 저장소 ai-private 의
#     PC별 가지 'chat-PC이름'에 최신 것만 올림(커밋 하나를 계속 덮어써서 옛 판이 쌓이지 않음).
#     쓰는 중인 대화(최근 10분 안에 바뀜)는 한 시간에 한 번만 다 쓴 줄까지 사본으로(받는 쪽은 나중에 더 긴 판이 오면 바꿈). 다른 PC에서 받은 그대로인 대화는 다시 안 올림.
#     압축해도 45MB 넘으면 45MB 조각(.gz.p000 …)으로 나눠 올리고 받을 때 이어 붙임(GitHub 파일 하나 100MB 제한). 한 번에 새로 올리는 양은 150MB까지(작업 시간 15분 제한) — 나머지는 다음 회차, 최근 대화부터.
#   - 빼는 대화: 비공개 구역의 '문서\업무도구\대화기록_동기화\빼는_낱말.txt' 낱말(폴더 경로 조각 — 보통 낱말은 메모 고칠 때도 걸려서 안 됨)이 클로드가 실행한 도구 입력
#     (파일 경로·명령)에 있으면 그 대화는 안 올림. 이 파일이 없으면 아무것도 안 올림(받기만).
#   - 받기: 다른 PC 가지에서 받아 같은 폴더에 넣음 → VS Code 클로드 대화 목록에 나옴.
#     이 PC에 없거나, 이 PC 것이 받은 것의 앞부분과 똑같을 때(다른 PC에서 더 이어 쓴 것)만 넣음.
#     두 PC에서 같은 대화를 따로 이어 쓰면 이 PC 것을 두고 기록에 한 줄. 다른 PC가 안 올린 대화(skipped.tsv: 쓰는 중·빼는 낱말·너무 큼·다음 회차)는 바뀔 때 기록에 한 줄.
#   - 작업 폴더 C:\ai_github\chat_work (동기화 밖): up\ = 따로 git 저장소(.gz + list.tsv), recv\PC이름\, state.tsv
#   시험: -ChunkMB 8 (조각 크기), -IdleMinutes 0 (쓰는 중인 대화도), -TargetDir 다른폴더 -ReceiveMineToo (내 가지를 받아 보기), -NoUpload, -NoReceive
param([int]$IdleMinutes = 10, [string]$TargetDir = '', [switch]$NoUpload, [switch]$NoReceive, [switch]$ReceiveMineToo, [int]$ChunkMB = 45, [string]$Work = 'C:\ai_github\chat_work')

$ErrorActionPreference = 'Continue'
$git = "C:\Program Files\Git\cmd\git.exe"
$url = 'https://github.com/a01042102350/ai-private'
$logF = 'C:\ai\도구\동기화기록.txt'
function Log($m) { Add-Content -Path $logF -Value ("{0:yyyy-MM-dd HH:mm}  {1}" -f (Get-Date), $m) -Encoding UTF8 }
function Join-Few($xs) { (@($xs) | Select-Object -First 5) -join ', ' }

$me = $env:COMPUTERNAME
$src = Join-Path $env:USERPROFILE '.claude\projects\c--ai'
if (-not $TargetDir) { $TargetDir = $src }
$repoDir = Join-Path $Work 'up'   # 이 폴더 이름·목록 파일 이름은 영어로 — 윈도우 tar가 한글 이름을 깨뜨림(2026-12-24 시험)
$recvRoot = Join-Path $Work 'recv'
$stF = Join-Path $Work 'state.tsv'
$docs = [Environment]::GetFolderPath('MyDocuments')
$wordsF = Join-Path $docs '업무도구\대화기록_동기화\빼는_낱말.txt'
New-Item -ItemType Directory -Force $repoDir, $recvRoot | Out-Null

# 상태: 'up|이름' = 올린 판(크기|수정시각), 'recv|이름' = 받은 판, 'excl|이름' = 빼는 낱말로 뺀 판, 'ref|PC' = 처리한 가지 지문 …
$st = @{}
if (Test-Path -LiteralPath $stF) { foreach ($line0 in [IO.File]::ReadAllLines($stF, [Text.Encoding]::UTF8)) { $i0 = $line0.IndexOf("`t"); if ($i0 -gt 0) { $st[$line0.Substring(0, $i0)] = $line0.Substring($i0 + 1) } } }
function Save-St { [IO.File]::WriteAllLines($stF, [string[]]@($st.Keys | Sort-Object | ForEach-Object { "$_`t$($st[$_])" }), (New-Object Text.UTF8Encoding $false)) }

function Compress-Gz([string]$from, [string]$to, [long]$limit = -1) {   # $limit = 앞에서 이만큼만(쓰는 중인 대화의 사본)
  $in = [IO.File]::Open($from, 'Open', 'Read', 'ReadWrite')
  try { $out = [IO.File]::Create($to); try { $z = New-Object IO.Compression.GZipStream($out, [IO.Compression.CompressionMode]::Compress); try {
    if ($limit -lt 0) { $in.CopyTo($z) } else { $buf = New-Object byte[] 1048576; $left = $limit; while ($left -gt 0) { $k = $in.Read($buf, 0, [int][math]::Min([long]$buf.Length, $left)); if ($k -le 0) { break }; $z.Write($buf, 0, $k); $left -= $k } }
  } finally { $z.Dispose() } } finally { $out.Dispose() } } finally { $in.Dispose() }
}
function Get-LastLineEnd([string]$path) {   # 마지막 줄바꿈 바로 뒤 위치 = 다 쓴 줄까지의 크기
  $fs = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite')
  try { $len = $fs.Length; $pos = $len; $buf = New-Object byte[] 1048576
    while ($pos -gt 0) { $n = [int][math]::Min([long]$buf.Length, $pos); $pos -= $n; $fs.Position = $pos; $r = 0; while ($r -lt $n) { $k = $fs.Read($buf, $r, $n - $r); if ($k -le 0) { break }; $r += $k }
      for ($i = $r - 1; $i -ge 0; $i--) { if ($buf[$i] -eq 10) { return $pos + $i + 1 } } }
    return 0 } finally { $fs.Dispose() }
}
function Expand-Gz([string]$from, [string]$to) {
  $in = [IO.File]::OpenRead($from)
  try { $z = New-Object IO.Compression.GZipStream($in, [IO.Compression.CompressionMode]::Decompress); try { $out = [IO.File]::Create($to); try { $z.CopyTo($out) } finally { $out.Dispose() } } finally { $z.Dispose() } } finally { $in.Dispose() }
}
function Get-ShaHead([string]$path, [long]$n) {   # 파일 앞 n바이트의 SHA256
  $sha = [Security.Cryptography.SHA256]::Create(); $fs = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite')
  try {
    $buf = New-Object byte[] 1048576; $left = $n
    while ($left -gt 0) { $k = $fs.Read($buf, 0, [int][math]::Min([long]$buf.Length, $left)); if ($k -le 0) { break }; [void]$sha.TransformBlock($buf, 0, $k, $null, 0); $left -= $k }
    [void]$sha.TransformFinalBlock($buf, 0, 0); if ($left -gt 0) { return '' }; [BitConverter]::ToString($sha.Hash)
  } finally { $fs.Dispose(); $sha.Dispose() }
}
function Test-HasWords([string]$path, [string[]]$ws) {   # 클로드가 실행한 도구 입력에 낱말이 있나 (생각·답변·도구 결과·메모리 안내는 안 봄)
  $fs = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite'); $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8)
  try {
    while ($null -ne ($ln = $sr.ReadLine())) {
      if ($ln.IndexOf('"tool_use"') -lt 0) { continue }
      $hit = $false; foreach ($w in $ws) { if ($ln.IndexOf($w) -ge 0 -or $ln.IndexOf($w.Replace('\', '\\')) -ge 0) { $hit = $true; break } }   # 기록 줄 안에서는 \ 가 \\ 로 적힘
      if (-not $hit) { continue }
      try { $obj = $ln | ConvertFrom-Json } catch { return $true }   # 못 읽으면 안전하게 뺌
      foreach ($c in @($obj.message.content)) {
        if ($c.type -ne 'tool_use') { continue }
        $t = [regex]::Unescape(($c.input | ConvertTo-Json -Depth 30 -Compress))   # \\ → \ 로 되돌려 경로 그대로 비교
        foreach ($w in $ws) { if ($t.IndexOf($w) -ge 0) { return $true } }
      }
    }
  } finally { $sr.Dispose() }
  return $false
}

# 저장소 준비 (처음 한 번)
if (-not (Test-Path -LiteralPath (Join-Path $repoDir '.git'))) {
  & $git -C $repoDir init -q 2>$null
  & $git -C $repoDir config core.autocrlf false
  Add-Content -LiteralPath (Join-Path $repoDir '.git\info\exclude') -Value '*.tmp' -Encoding ASCII   # 압축 중 임시 파일은 안 올림
  & $git -C $repoDir remote add origin $url
  & $git -C $repoDir config remote.origin.fetch '+refs/heads/chat-*:refs/remotes/origin/chat-*'
  $un = "$(& $git -C 'C:\ai_github\ai-private' config --get user.name 2>$null)".Trim(); if (-not $un) { $un = $me }
  $ue = "$(& $git -C 'C:\ai_github\ai-private' config --get user.email 2>$null)".Trim(); if (-not $ue) { $ue = "$me@localhost" }
  & $git -C $repoDir config user.name $un; & $git -C $repoDir config user.email $ue
}

& $git -C $repoDir -c credential.helper=manager fetch -q --prune origin 2>$null
$online = ($LASTEXITCODE -eq 0)

# ── 받기
if (-not $NoReceive -and $online) {
  $refs = @(& $git -C $repoDir for-each-ref --format='%(refname:strip=3) %(objectname)' refs/remotes/origin/ 2>$null | Where-Object { $_ -like 'chat-*' })
  foreach ($r in $refs) {
    $nm, $hash = $r -split ' ', 2; $pc = $nm.Substring(5)
    if ($pc -eq $me -and -not $ReceiveMineToo) { continue }
    $rk = if ($ReceiveMineToo) { "ref|$pc|$TargetDir" } else { "ref|$pc" }
    if ($st[$rk] -eq $hash) { continue }   # 지난번에 본 그대로
    $dir = Join-Path $recvRoot $pc
    if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
    New-Item -ItemType Directory -Force $dir | Out-Null
    $tarF = "$dir.tar"
    & $git -C $repoDir archive --format=tar -o $tarF $hash 2>$null
    if ($LASTEXITCODE -ne 0) { Log "실패: 대화 기록 받기 — $pc 가지 풀기 안 됨"; continue }
    & "$env:SystemRoot\System32\tar.exe" -xf $tarF -C $dir 2>$null; Remove-Item -LiteralPath $tarF -Force
    $mf = Join-Path $dir 'list.tsv'
    if (-not (Test-Path -LiteralPath $mf)) { $st[$rk] = $hash; continue }
    New-Item -ItemType Directory -Force $TargetDir | Out-Null
    $got = @(); $old = (Get-Date).ToUniversalTime().AddDays(-30).Ticks
    foreach ($row in [IO.File]::ReadAllLines($mf, [Text.Encoding]::UTF8)) {
      $cols = $row -split "`t"; if ($cols.Count -lt 3) { continue }
      $name = $cols[0]; $len = [long]$cols[1]; $ticks = [long]$cols[2]
      if ($name -notmatch '^[\w\-]+\.jsonl$') { continue }   # 오래된 대화도 받음(2026-12-24 사용자 "다 넘어오게")
      $gz = Join-Path $dir "$name.gz"
      if (-not (Test-Path -LiteralPath $gz)) {   # 45MB 넘어 조각(.gz.p000 …)으로 온 것 → 이어 붙임
        $parts = @(Get-ChildItem -LiteralPath $dir -Filter "$name.gz.p*" -File | Sort-Object Name); if (-not $parts.Count) { continue }
        $o2 = [IO.File]::Create($gz); try { foreach ($pt in $parts) { $i2 = [IO.File]::OpenRead($pt.FullName); try { $i2.CopyTo($o2) } finally { $i2.Dispose() } } } finally { $o2.Dispose() }
      }
      $loc = Join-Path $TargetDir $name
      $locLen = if (Test-Path -LiteralPath $loc) { (Get-Item -LiteralPath $loc).Length } else { -1 }
      if ($locLen -ge $len) { continue }   # 같거나 이 PC 것이 더 김(이 PC가 올림)
      $tmp = "$loc.받는중"
      try { Expand-Gz $gz $tmp } catch { Log "실패: 대화 기록 받기 — $name 압축 풀기 안 됨"; Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue; continue }
      if ((Get-Item -LiteralPath $tmp).Length -ne $len) { Log "실패: 대화 기록 받기 — $name 크기가 목록과 다름"; Remove-Item -LiteralPath $tmp -Force; continue }
      if ($locLen -gt 0 -and (Get-ShaHead $loc $locLen) -ne (Get-ShaHead $tmp $locLen)) {
        Remove-Item -LiteralPath $tmp -Force
        if ($st["conf|$name"] -ne "$locLen|$len") { Log "대화 기록: 같은 대화를 두 PC에서 따로 이어 씀 — 이 PC 것을 둠($pc 것은 GitHub chat-$pc 가지에): $name"; $st["conf|$name"] = "$locLen|$len" }
        continue
      }
      Move-Item -LiteralPath $tmp -Destination $loc -Force
      $fi = Get-Item -LiteralPath $loc; $fi.LastWriteTimeUtc = New-Object DateTime($ticks, [DateTimeKind]::Utc)
      $st["recv|$name"] = "$len|$ticks"; $got += $name
    }
    $sk = Join-Path $dir 'skipped.tsv'   # 그 PC가 안 올린 대화와 까닭
    if (Test-Path -LiteralPath $sk) {
      $skRows = @([IO.File]::ReadAllLines($sk, [Text.Encoding]::UTF8) | Where-Object { $_ })
      $skTxt = ($skRows | ForEach-Object { $c4 = $_ -split "`t"; if ([long]$c4[2] -gt 0) { "{0}({1}, {2:N0}MB, {3} 마지막)" -f $(if ($c4[0] -match '\\') { $c4[0].Substring(0, $c4[0].IndexOf('\') + 9) } else { $c4[0].Substring(0, 8) }), $c4[3], ([long]$c4[1] / 1MB), ((New-Object DateTime([long]$c4[2], [DateTimeKind]::Utc)).ToLocalTime().ToString('MM-dd HH:mm')) } else { "{0}({1})" -f $c4[0].Substring(0, 8), $c4[3] } }) -join ', '
      if ($skRows.Count -and $st["skip|$pc"] -ne $skTxt) { Log ("대화 기록: {0}이 안 올린 대화 {1}개 — {2}" -f $pc, $skRows.Count, $skTxt); $st["skip|$pc"] = $skTxt }
    }
    $st[$rk] = $hash
    if ($got.Count) { Log ("대화 기록 받음 {0}개 ({1}에서): {2}" -f $got.Count, $pc, (Join-Few $got)) }
  }
  Save-St
}

# ── 올리기
if (-not $NoUpload) {
  $words = @()
  if (Test-Path -LiteralPath $wordsF) { $words = @([IO.File]::ReadAllLines($wordsF, [Text.Encoding]::UTF8) | ForEach-Object { $_.Trim() } | Where-Object { $_ -and -not $_.StartsWith('#') }) }
  if (-not $words.Count) {
    if ($st['flag|nowords'] -ne '1') { Log "대화 기록: 빼는 낱말 파일(문서\업무도구\대화기록_동기화\빼는_낱말.txt)이 없거나 비어 있어 이 PC 대화는 안 올림(받기만)"; $st['flag|nowords'] = '1'; Save-St }
  } else {
    $st.Remove('flag|nowords')
    $cut = (Get-Date).AddMinutes(-$IdleMinutes); $budget = 150MB; $used = 0; $upNames = @(); $exNames = @(); $later = 0
    $present = @{}; $skip = @()   # 안 올린 대화와 까닭 → skipped.tsv (받는 PC 기록에 나옴)
    $files = @(Get-ChildItem -LiteralPath $src -Filter '*.jsonl' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending)
    foreach ($f in $files) {
      $present[$f.Name] = 1
      $gzP = Join-Path $repoDir "$($f.Name).gz"
      $sig = "$($f.Length)|$($f.LastWriteTimeUtc.Ticks)"
      $sk0 = "$($f.Name)`t$($f.Length)`t$($f.LastWriteTimeUtc.Ticks)`t"
      $snapLen = -1
      if ($f.LastWriteTime -gt $cut) {   # 쓰는 중: 한 시간에 한 번만, 다 쓴 줄까지 사본으로 (2026-12-24: 데스크탑 대화가 시킨 일 없이도 계속 바뀌어 안 넘어왔음)
        $lastSnap = [long]("0" + $st["snap|$($f.Name)"])
        if ((Get-Date).ToUniversalTime().Ticks - $lastSnap -lt [TimeSpan]::FromMinutes(60).Ticks) { $skip += "$($f.Name)`t0`t0`t쓰는 중(한 시간에 한 번 사본)"; continue }
        $snapLen = Get-LastLineEnd $f.FullName
        if ($snapLen -le 0) { continue }
        $sig = "$snapLen|$($f.LastWriteTimeUtc.Ticks)"
      }   # 쓰는 중 → 다음 회차
      if ($st["recv|$($f.Name)"] -eq $sig) { Get-ChildItem -LiteralPath $repoDir -Filter "$($f.Name).gz*" -File | Remove-Item -Force; continue }   # 다른 PC에서 받은 그대로
      if ($st["up|$($f.Name)"] -eq $sig -and ((Test-Path -LiteralPath $gzP) -or (Test-Path -LiteralPath "$gzP.p000"))) { continue }
      if ($st["excl|$($f.Name)"] -eq $sig) { $skip += $sk0 + '빼는 낱말'; continue }
      if ($st["big|$($f.Name)"] -eq $sig) { $skip += $sk0 + '너무 큼'; continue }
      if (Test-HasWords $f.FullName $words) {
        Get-ChildItem -LiteralPath $repoDir -Filter "$($f.Name).gz*" -File | Remove-Item -Force
        $st["excl|$($f.Name)"] = $sig; $exNames += $f.Name; $skip += $sk0 + '빼는 낱말'; continue
      }
      if ($used -ge $budget) { $later++; $skip += $sk0 + '다음 회차'; continue }
      Compress-Gz $f.FullName "$gzP.tmp" $snapLen
      if ($snapLen -ge 0) { $st["snap|$($f.Name)"] = "$((Get-Date).ToUniversalTime().Ticks)" }
      $sz = (Get-Item -LiteralPath "$gzP.tmp").Length
      if ($sz -gt 1GB) { Remove-Item -LiteralPath "$gzP.tmp" -Force; Log ("대화 기록: 압축해도 {0:N0}MB라 너무 커서 안 올림: {1}" -f ($sz / 1MB), $f.Name); $st["big|$($f.Name)"] = $sig; $skip += $sk0 + '너무 큼'; continue }
      Get-ChildItem -LiteralPath $repoDir -Filter "$($f.Name).gz*" -File | Where-Object { $_.Name -notlike '*.tmp' } | Remove-Item -Force
      if ($sz -le $ChunkMB * 1MB) { Move-Item -LiteralPath "$gzP.tmp" -Destination $gzP -Force }
      else {   # GitHub는 파일 하나 100MB까지(50MB부터 경고) → 45MB 조각으로
        $chunk = $ChunkMB * 1MB; $buf2 = New-Object byte[] 1048576; $in2 = [IO.File]::OpenRead("$gzP.tmp"); $pi = 0
        try { while ($in2.Position -lt $in2.Length) { $o3 = [IO.File]::Create(("{0}.p{1:000}" -f $gzP, $pi)); try { $left2 = $chunk; while ($left2 -gt 0) { $k2 = $in2.Read($buf2, 0, [int][math]::Min([long]$buf2.Length, $left2)); if ($k2 -le 0) { break }; $o3.Write($buf2, 0, $k2); $left2 -= $k2 } } finally { $o3.Dispose() }; $pi++ } } finally { $in2.Dispose() }
        Remove-Item -LiteralPath "$gzP.tmp" -Force
      }
      $used += $sz; $st["up|$($f.Name)"] = $sig; $upNames += $f.Name
    }
    # 다른 폴더에서 연 대화(최근 7일)는 안 옮기지만 목록에는 적음 — 받는 PC 기록에 나와 어디 있는지 알 수 있게
    foreach ($pd in @(Get-ChildItem -LiteralPath (Split-Path $src -Parent) -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -ne (Split-Path $src -Leaf) })) {
      foreach ($of in @(Get-ChildItem -LiteralPath $pd.FullName -Filter '*.jsonl' -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -gt (Get-Date).AddDays(-7) })) { $skip += "$($pd.Name)\$($of.Name)`t$($of.Length)`t$($of.LastWriteTimeUtc.Ticks)`t다른 폴더라 안 옮김" }
    }
    # 이 PC에서 없어진 대화(클로드가 30일 지나 정리 등)는 가지에서도 뺌
    foreach ($g in @(Get-ChildItem -LiteralPath $repoDir -Filter '*.jsonl.gz*' -File | Where-Object { $_.Name -notlike '*.tmp' })) { $jn = $g.Name.Substring(0, $g.Name.IndexOf('.jsonl.gz') + 6); if (-not $present.ContainsKey($jn)) { Remove-Item -LiteralPath $g.FullName -Force; $st.Remove("up|$jn") } }
    # list.tsv = 이름·원래 크기·수정시각(받는 PC가 크기 확인·시각 되살림)
    $rows = @(Get-ChildItem -LiteralPath $repoDir -Filter '*.jsonl.gz*' -File | Where-Object { $_.Name -notlike '*.tmp' } | ForEach-Object { $_.Name.Substring(0, $_.Name.IndexOf('.jsonl.gz') + 6) } | Select-Object -Unique | ForEach-Object { $jn = $_; $v = $st["up|$jn"]; if ($v) { $p2 = $v -split '\|'; "$jn`t$($p2[0])`t$($p2[1])" } } | Sort-Object)
    [IO.File]::WriteAllLines((Join-Path $repoDir 'list.tsv'), [string[]]$rows, (New-Object Text.UTF8Encoding $false))
    [IO.File]::WriteAllLines((Join-Path $repoDir 'skipped.tsv'), [string[]]@($skip), (New-Object Text.UTF8Encoding $false))
    if ($exNames.Count) { Log ("대화 기록 {0}개는 빼는 낱말이 들어 있어 GitHub에 안 올림: {1}" -f $exNames.Count, (Join-Few $exNames)) }
    Save-St
    & $git -C $repoDir add -A 2>$null
    $dirty = @(& $git -C $repoDir status --porcelain 2>$null).Count -gt 0
    $hasHead = [bool]"$(& $git -C $repoDir rev-parse -q --verify HEAD 2>$null)".Trim()
    if ($dirty) {
      $msg = "{0} 대화 기록 {1:yyyy-MM-dd HH:mm} ({2}개)" -f $me, (Get-Date), $rows.Count
      if ($hasHead) { & $git -C $repoDir commit -q --amend -m $msg 2>$null } else { & $git -C $repoDir commit -q -m $msg 2>$null }
    }
    $head = "$(& $git -C $repoDir rev-parse -q --verify HEAD 2>$null)".Trim()
    $pushed = "$(& $git -C $repoDir rev-parse -q --verify "refs/remotes/origin/chat-$me" 2>$null)".Trim()
    if ($online -and $head -and $head -ne $pushed) {
      & $git -C $repoDir -c credential.helper=manager -c http.postBuffer=524288000 push -q --force origin "HEAD:refs/heads/chat-$me" 2>$null
      if ($LASTEXITCODE -eq 0) {
        & $git -C $repoDir update-ref "refs/remotes/origin/chat-$me" $head 2>$null
        if ($upNames.Count) { Log ("대화 기록 올림 {0}개{1}: {2}" -f $upNames.Count, $(if ($later) { " (나머지 $later 개는 다음 회차)" } else { '' }), (Join-Few $upNames)) }
        & $git -C $repoDir reflog expire --expire=now --all 2>$null; & $git -C $repoDir prune --expire=now 2>$null   # 덮어쓴 옛 판 지움(이 저장소는 대화 기록만)
      } else { Log "실패: 대화 기록 올리기(push) 안 됨 → 다음 10분에 다시 함" }
    }
  }
}
