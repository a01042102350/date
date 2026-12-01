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
$xlExe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe' -ErrorAction SilentlyContinue).'(default)'
foreach ($f in $Files) {
  if (-not $f -or -not (Test-Path -LiteralPath $f)) { continue }
  if ($f -notlike 'O:\*') { try { Unblock-File -LiteralPath $f } catch {} }   # 원챔버(O:) 파일은 건드리지 않음
  if ($xlExe -and (Test-Path -LiteralPath $xlExe)) { Start-Process -FilePath $xlExe -ArgumentList '/x', "`"$f`"" } else { Start-Process -FilePath $f }
}
