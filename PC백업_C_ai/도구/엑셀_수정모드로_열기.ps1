# 원챔버 '문서 더블클릭 = 읽기 모드'(서버 설정, 2026-11-24부터)를 피해서 엑셀 파일을 수정 모드로 여는 도구 (2026-11-25)
# 1) 오른쪽 클릭 → 더 많은 옵션 표시 → '엑셀 수정 모드로 열기'
# 2) 바탕화면 '엑셀 수정모드로 열기' 아이콘: 더블클릭하면 파일 고르는 창, 또는 엑셀 파일을 아이콘 위로 끌어다 놓기
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Files)
if (-not $Files -or -not $Files.Count) {
  Add-Type -AssemblyName System.Windows.Forms
  $d = New-Object System.Windows.Forms.OpenFileDialog
  $d.Title = '수정 모드로 열 엑셀 파일을 고르세요'; $d.InitialDirectory = 'C:\ai\국내 해외 노빅스개발'; $d.Filter = '엑셀 파일 (*.xlsx;*.xls;*.xlsm)|*.xlsx;*.xls;*.xlsm|모든 파일 (*.*)|*.*'; $d.Multiselect = $true
  if ($d.ShowDialog() -ne 'OK') { return }
  $Files = $d.FileNames
}
# 2026-12-01 고침: ① 그룹웨어·카드사에서 받은 파일의 '인터넷 표시'(제한된 보기 = 읽기 전용) 풀고 열기
#                  ② 이미 켜진 엑셀(원챔버 더블클릭으로 읽기 전용이 된 창)에 붙지 않게 새 엑셀(/x)로 열기
# 2026-12-01 추가: ③ 그룹웨어(엣지)에 올린 파일은 원챔버가 '엣지가 쓰는 중'으로 잡아 두어, 그 엣지가 꺼질 때까지 엑셀에서 읽기 전용이 됨
#                  → 원챔버 기록(dzMirror)에서 아직 켜진 엣지가 잡은 파일이면 '수정용 복사본'을 만들어 열지 물어봄
function Get-EdgeHold($path) {
  $logDir = 'C:\Program Files (x86)\Onechamber\dsmma\dzExplorerAgent\Log'
  $logs = @(Get-ChildItem -LiteralPath $logDir -Filter 'dzMirror_*.log' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime | Select-Object -Last 3)
  $pids = @{}
  foreach ($lg in $logs) {
    try {
      $fs = New-Object IO.FileStream($lg.FullName, 'Open', 'Read', 'ReadWrite'); $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8)
      while ($null -ne ($ln = $sr.ReadLine())) {
        if ($ln -match 'PID: (\d+), Proc: msedge\.exe, (?:File|Src): (.+)$' -and $Matches[2].Trim() -eq $path) { $pids[[int]$Matches[1]] = 1 }
      }
      $sr.Close()
    } catch {}
  }
  foreach ($id in $pids.Keys) { $p = Get-Process -Id $id -ErrorAction SilentlyContinue; if ($p -and $p.ProcessName -eq 'msedge') { return $true } }
  return $false
}
$xlExe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe' -ErrorAction SilentlyContinue).'(default)'
foreach ($f in $Files) {
  if (-not $f -or -not (Test-Path -LiteralPath $f)) { continue }
  if ($f -notlike 'O:\*') { try { Unblock-File -LiteralPath $f } catch {} }   # 원챔버(O:) 파일은 건드리지 않음
  if ($f -notlike 'O:\*' -and (Get-EdgeHold $f)) {
    Add-Type -AssemblyName System.Windows.Forms
    $nm = [IO.Path]::GetFileName($f)
    $ans = [System.Windows.Forms.MessageBox]::Show("'$nm'`n`n이 파일은 그룹웨어(엣지)에 올린 파일이라, 엣지를 모두 닫기 전까지는 읽기 전용으로만 열려요.`n`n[예] 같은 폴더에 '수정용 복사본'을 만들어 열기 (고친 뒤 이 복사본을 올리면 돼요)`n[아니요] 그냥 열기 (읽기 전용)`n[취소] 열지 않기", '엑셀 수정 모드로 열기', 'YesNoCancel', 'Information')
    if ($ans -eq 'Cancel') { continue }
    if ($ans -eq 'Yes') {
      $dir = [IO.Path]::GetDirectoryName($f); $base = [IO.Path]::GetFileNameWithoutExtension($f); $ext = [IO.Path]::GetExtension($f)
      $k = 1; do { $tag = $(if ($k -eq 1) { '(수정용)' } else { "(수정용$k)" }); $cp = Join-Path $dir "$base $tag$ext"; $k++ } while (Test-Path -LiteralPath $cp)
      Copy-Item -LiteralPath $f $cp; try { Unblock-File -LiteralPath $cp } catch {}
      $f = $cp
    }
  }
  if ($xlExe -and (Test-Path -LiteralPath $xlExe)) { Start-Process -FilePath $xlExe -ArgumentList '/x', "`"$f`"" } else { Start-Process -FilePath $f }
}
