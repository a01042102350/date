# 바탕화면 '지금 동기화' 아이콘 — 10분을 안 기다리고 지금 바로 GitHub와 맞춤 (다른 PC 것 받기 + 이 PC 것 올리기) (2026-12-11)
#   작업 스케줄러 '월마감_깃허브_동기화'를 한 번 실행하고 끝날 때까지 기다린 뒤, 이번에 받은·올린 것을 창으로 보여 줌
#   (스크립트를 직접 돌리지 않고 작업을 실행 → 10분 자동 실행과 겹쳐도 두 번 돌지 않음)
#   끝에 다른 PC와 파일 하나하나 비교한 결과도 보여 줌(도구\동기화_비교.ps1 -Short, 2026-12-11)
#   -NoPopup = 창 없이 글로만 (시험용)
param([switch]$NoPopup)
$tn = '월마감_깃허브_동기화'; $log = 'C:\ai\도구\동기화기록.txt'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8; $Host.UI.RawUI.WindowTitle = '지금 동기화' } catch {}
Add-Type -AssemblyName System.Windows.Forms
function Show-Result($text, $title, $warn) {
  if ($NoPopup) { "[$title]"; $text; return }
  $f = New-Object System.Windows.Forms.Form; $f.TopMost = $true
  $icon = if ($warn) { [System.Windows.Forms.MessageBoxIcon]::Warning } else { [System.Windows.Forms.MessageBoxIcon]::Information }
  [void][System.Windows.Forms.MessageBox]::Show($f, $text, $title, [System.Windows.Forms.MessageBoxButtons]::OK, $icon)
  $f.Dispose()
}

$t = Get-ScheduledTask -TaskName $tn -ErrorAction SilentlyContinue
if (-not $t) { Show-Result "자동 동기화가 이 PC에 등록되어 있지 않습니다.`n새PC_설치를 먼저 해 주세요." '지금 동기화 — 확인 필요' $true; exit }
if ($t.State -eq 'Disabled') { Show-Result "자동 동기화가 꺼져 있습니다(작업 스케줄러 '사용 안 함').`n클로드에게 알려 주세요." '지금 동기화 — 확인 필요' $true; exit }

"GitHub와 맞추는 중입니다... (보통 1분 안에 끝나고, 끝나면 창이 뜹니다)"
$n0 = if (Test-Path -LiteralPath $log) { @(Get-Content -LiteralPath $log -Encoding UTF8).Count } else { 0 }
$sw = [Diagnostics.Stopwatch]::StartNew()
while ((Get-ScheduledTask -TaskName $tn).State -eq 'Running' -and $sw.Elapsed.TotalMinutes -lt 5) { Start-Sleep 2 }   # 이미 도는 중이면 끝나길 기다렸다가
$before = (Get-ScheduledTaskInfo -TaskName $tn).LastRunTime
Start-ScheduledTask -TaskName $tn                                                                                     # 한 번 더 (방금 저장한 것까지)
do { Start-Sleep 2; $st = (Get-ScheduledTask -TaskName $tn).State; $inf = Get-ScheduledTaskInfo -TaskName $tn }
while (($st -eq 'Running' -or $inf.LastRunTime -le $before) -and $sw.Elapsed.TotalMinutes -lt 5)

$new = @(if (Test-Path -LiteralPath $log) { Get-Content -LiteralPath $log -Encoding UTF8 | Select-Object -Skip $n0 })
$lines = @($new | ForEach-Object { $_ -replace '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}\s+', '' })
$fail = @($lines | Where-Object { $_ -match '^실패' })
# 다른 PC와 파일 하나하나 비교 (2026-12-11 — 각 PC가 동기화 때 올리는 파일 목록·MD5로)
$cmp = @(try { & (Join-Path $PSScriptRoot '동기화_비교.ps1') -Short } catch { "다른 PC와 비교 못 함: $($_.Exception.Message)" })
$cmpTxt = if ($cmp.Count) { "`n`n[다른 PC와 비교]`n" + ($cmp -join "`n") } else { '' }
$cmpWarn = [bool]($cmp | Where-Object { $_ -match '확인 필요 [1-9]|비교 못 함|동기화 실패' })
if ($st -eq 'Running' -or $inf.LastRunTime -le $before) {
  Show-Result "5분이 지나도 안 끝났습니다. 인터넷을 확인하고 잠시 뒤 다시 눌러 주세요.`n계속되면 클로드에게 알려 주세요." '지금 동기화 — 확인 필요' $true
} elseif ($fail.Count) {
  Show-Result (($lines -join "`n") + $cmpTxt + "`n`n이 창 내용을 클로드에게 알려 주세요.") '지금 동기화 — 확인 필요' $true
} elseif ($lines.Count) {
  Show-Result ("맞췄습니다.`n`n" + ($lines -join "`n") + "`n`n(받음 = 다른 PC에서 가져온 것, 올림 = 이 PC에서 보낸 것, 지운 파일은 다른 PC에서도 지워지고 그 PC의 동기화_휴지통 폴더에 남음)" + $cmpTxt) $(if ($cmpWarn) { '지금 동기화 — 확인 필요' } else { '지금 동기화 — 끝' }) $cmpWarn
} else {
  Show-Result ("맞췄습니다. 새로 받거나 올릴 파일이 없습니다." + $cmpTxt) $(if ($cmpWarn) { '지금 동기화 — 확인 필요' } else { '지금 동기화 — 끝' }) $cmpWarn
}
