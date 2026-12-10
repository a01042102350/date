# 수출실적명세서_비교_실행.xlsm (수출실적명세서 비교 버튼 파일) 다시 만들기 — 버튼·매크로를 고칠 때만 실행
# 매월마감_실행.xlsm 과 따로 둠 (2026-12-10 사용자: 매달 쓰는 버튼 파일에 넣지 말고 수출실적명세서비교 폴더 안에 따로)
# 버튼: ① 자료 폴더 열기 / ② 비교 만들기(도구\수출실적명세서_비교.ps1 -YM) / ③ 결과 파일 열기
# 실행 기록은 자료 폴더\작업\비교_실행기록.txt · 비교_결과.txt 를 읽어 시트 아래에 보여 줌
# 엑셀 작업은 자식 창(-Child)에서 하고, 자식 창과 그 엑셀이 다 닫힌 뒤에 VBA 접근 설정을 되돌림
#   (한 창 안에서 하면 그 창이 끝날 때까지 엑셀이 안 닫혀서, 되돌린 뒤 엑셀이 닫히며 설정을 다시 1로 써 넣음 — 2026-12-10·11 두 번)
param([switch]$Child)
$ErrorActionPreference = 'Stop'
$dir = 'C:\ai\매월 매출마감 자료만들기\수출실적명세서비교'
$out = Join-Path $dir '수출실적명세서_비교_실행.xlsm'
$vba = @'
Option Explicit
Private Const CMP_ROOT As String = "C:\ai\매월 매출마감 자료만들기\수출실적명세서비교"
Private Const PS_FILE As String = "C:\ai\매월 매출마감 자료만들기\도구\수출실적명세서_비교.ps1"
Private Const TTL As String = "수출실적명세서 비교"
Private Const LOG_ROW As Long = 38

Private Function MonthText() As String
    MonthText = Trim(CStr(ThisWorkbook.Worksheets(1).Range("C4").Value))
End Function

Private Function MonthFolder(ByVal ym As String) As String
    MonthFolder = CMP_ROOT & "\" & ym
End Function

Private Function ResultPath(ByVal ym As String) As String
    ResultPath = MonthFolder(ym) & "\" & Left(ym, 4) & "년 " & CStr(CLng(Right(ym, 2))) & "월 수출실적명세서 비교.xlsx"
End Function

Private Function CheckMonth(ByVal ym As String) As Boolean
    If Len(ym) = 6 And IsNumeric(ym) Then
        If Val(Right(ym, 2)) >= 1 And Val(Right(ym, 2)) <= 12 Then CheckMonth = True: Exit Function
    End If
    MsgBox "마감월을 6자리 숫자로 넣어 주세요. 예: 202611", vbExclamation, TTL
End Function

Private Function Plain(ByVal s As String) As String
    ' 메시지 창에서 ? 로 깨지는 긴 줄표를 보통 줄표로
    Plain = Replace(Replace(s, ChrW(8212), "-"), ChrW(8211), "-")
End Function

Public Sub Open_Folder()
    Dim ym As String: ym = MonthText()
    If Not CheckMonth(ym) Then Exit Sub
    Dim f As String: f = MonthFolder(ym)
    If Dir(CMP_ROOT, vbDirectory) = "" Then MkDir CMP_ROOT
    If Dir(f, vbDirectory) = "" Then MkDir f
    Shell "explorer.exe """ & f & """", vbNormalFocus
End Sub

Public Sub Run_Compare()
    Dim ym As String: ym = MonthText()
    If Not CheckMonth(ym) Then Exit Sub
    Dim f As String: f = MonthFolder(ym)
    If Dir(f, vbDirectory) = "" Then
        MsgBox "폴더가 없습니다: " & f & vbCrLf & "'① 자료 폴더 열기'를 눌러 폴더를 만들고 홈택스·아마란스 엑셀을 넣어 주세요.", vbExclamation, TTL: Exit Sub
    End If
    If Dir(PS_FILE) = "" Then MsgBox "도구 파일이 없습니다: " & PS_FILE, vbCritical, TTL: Exit Sub
    If Not CloseResult(ym) Then Exit Sub
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(1)
    ws.Range("A" & LOG_ROW & ":A2000").EntireRow.Delete
    ws.Range("C6").Value = "비교 만드는 중... (검은 창이 닫힐 때까지 기다려 주세요, 1분 안팎)"
    ws.Range("C6").Interior.Color = RGB(255, 242, 204)
    DoEvents
    On Error Resume Next
    Kill f & "\작업\비교_결과.txt"
    Kill f & "\작업\비교_실행기록.txt"
    On Error GoTo 0
    Dim rc As Long: rc = CreateObject("WScript.Shell").Run("powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & PS_FILE & """ -YM " & ym, 1, True)
    ShowLog f, rc
End Sub

Public Sub Open_Result()
    Dim ym As String: ym = MonthText()
    If Not CheckMonth(ym) Then Exit Sub
    Dim p As String: p = ResultPath(ym)
    If Dir(p) = "" Then MsgBox "아직 결과 파일이 없습니다. '② 비교 만들기'를 먼저 눌러 주세요.", vbInformation, TTL: Exit Sub
    Workbooks.Open p
End Sub

Private Function CloseResult(ByVal ym As String) As Boolean
    Dim p As String: p = LCase(ResultPath(ym))
    Dim i As Long, wb As Workbook
    For i = Application.Workbooks.Count To 1 Step -1
        Set wb = Application.Workbooks(i)
        If LCase(wb.FullName) = p Then
            If MsgBox("지난번 비교 결과 파일이 열려 있습니다." & vbCrLf & "  - " & wb.Name & vbCrLf & vbCrLf & _
                      "닫고 새로 만들까요?" & vbCrLf & "(고친 내용이 있으면 저장해서 백업 폴더에 남기고, 새 결과에는 들어가지 않습니다)", vbOKCancel + vbQuestion, TTL) <> vbOK Then Exit Function
            If wb.ReadOnly Then wb.Close SaveChanges:=False Else wb.Close SaveChanges:=True
        End If
    Next
    CloseResult = True
End Function

Private Function ReadUtf8(ByVal p As String) As String
    If Dir(p) = "" Then Exit Function
    Dim st As Object: Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open: st.LoadFromFile p
    ReadUtf8 = st.ReadText: st.Close
End Function

Private Function TagNum(ByVal head As String, ByVal nm As String) As Long
    ' 결과 첫 줄 "OK|KEY=0|REF=8|CHK=0|" 에서 숫자 꺼내기 (없으면 -1)
    Dim p As Long, q As Long
    p = InStr(head, "|" & nm & "=")
    If p = 0 Then TagNum = -1: Exit Function
    p = p + Len(nm) + 2
    q = InStr(p, head, "|")
    If q = 0 Then q = Len(head) + 1
    TagNum = CLng(Val(Mid(head, p, q - p)))
End Function

Private Sub ShowLog(ByVal folder As String, ByVal rc As Long)
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(1)
    Dim logTxt As String: logTxt = ReadUtf8(folder & "\작업\비교_실행기록.txt")
    Dim res As String: res = ReadUtf8(folder & "\작업\비교_결과.txt")
    Dim lines() As String, i As Long, r As Long, s As String
    lines = Split(Replace(logTxt, vbCr, ""), vbLf)
    r = LOG_ROW
    ws.Cells(r, 1).Value = "실행 기록 (" & Format(Now, "yyyy-mm-dd hh:nn") & ")": ws.Cells(r, 1).Font.Bold = True: r = r + 1
    For i = 0 To UBound(lines)
        s = lines(i)
        If Len(Trim(s)) > 0 Then
            ws.Cells(r, 1).Value = "'" & s
            If InStr(s, "[에러]") > 0 Or InStr(s, "멈췄") > 0 Then
                ws.Range(ws.Cells(r, 1), ws.Cells(r, 8)).Interior.Color = RGB(255, 199, 206)
            ElseIf InStr(s, "[알림]") > 0 Then
                ws.Range(ws.Cells(r, 1), ws.Cells(r, 8)).Interior.Color = RGB(255, 235, 156)
            End If
            r = r + 1
        End If
    Next
    Dim head As String: head = Replace(Split(res & vbLf, vbLf)(0), vbCr, "")
    Dim ok As Boolean: ok = (rc = 0 And Left(head, 2) = "OK")
    Dim msg As String: msg = Mid(res, InStr(res & vbLf, vbLf) + 1)
    If ok Then
        ' 중요 = 수출신고번호·외화금액 (빨간 칸) / 참고 = 선적일자·환율 (노란 칸)
        Dim nKey As Long, nRef As Long, nChk As Long, st As String
        nKey = TagNum(head, "KEY"): nRef = TagNum(head, "REF"): nChk = TagNum(head, "CHK")
        If nKey < 0 Then
            st = "완료 - 결과 파일을 열어 FALSE 칸을 확인해 주세요"
            ws.Range("C6").Interior.Color = RGB(255, 235, 156)
        ElseIf nKey > 0 Then
            st = "완료 - 신고번호·외화금액 다른 줄 " & nKey & "건, 결과 파일의 빨간 칸 꼭 확인"
            ws.Range("C6").Interior.Color = RGB(255, 199, 206)
        ElseIf nChk > 0 Then
            st = "완료 - 신고번호·외화금액 모두 ok / 선적일자·환율 확인할 줄 " & nChk & "건 (실행 기록의 노란 줄)"
            ws.Range("C6").Interior.Color = RGB(255, 235, 156)
        Else
            st = "완료 - 신고번호·외화금액 모두 ok"
            If nRef > 0 Then st = st & " (선적일자·환율 다른 " & nRef & "건 = 같은 달 BL 날짜, 노란 칸)"
            ws.Range("C6").Interior.Color = RGB(198, 239, 206)
        End If
        ws.Range("C6").Value = st & "  " & Format(Now, "yyyy-mm-dd hh:nn")
        If Len(msg) > 900 Then msg = Left(msg, 900) & vbCrLf & "... (아래 실행 기록에 전부 있음)"
        If MsgBox("비교를 만들었습니다." & vbCrLf & vbCrLf & Plain(msg) & vbCrLf & vbCrLf & "결과 파일을 열까요?", vbYesNo + vbInformation, TTL) = vbYes Then Open_Result
    Else
        ws.Range("C6").Value = "멈췄습니다 - 아래 빨간 줄을 확인해 주세요"
        ws.Range("C6").Interior.Color = RGB(255, 199, 206)
        If msg = "" Then msg = "결과를 읽지 못했습니다. 검은 창에 나온 내용을 알려 주세요."
        If Len(msg) > 900 Then msg = Left(msg, 900) & vbCrLf & "... (아래 실행 기록에 전부 있음)"
        MsgBox Plain(msg), vbExclamation, TTL
    End If
End Sub
'@

if (-not $Child) {
  # ── 부모: VBA 접근 설정 켜기 → 자식 창에서 엑셀 작업 → 자식 창이 끝나고 새로 켜진 엑셀이 다 닫힌 뒤 되돌림 ──
  if (Test-Path -LiteralPath $out) { try { $fs0 = [IO.File]::Open($out, 'Open', 'ReadWrite', 'None'); $fs0.Close() } catch { throw "버튼 파일이 엑셀에서 열려 있습니다. 닫고 다시 실행해 주세요: $out" } }
  $key = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
  $old = (Get-ItemProperty $key -ErrorAction SilentlyContinue).AccessVBOM
  $before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
  Set-ItemProperty $key -Name AccessVBOM -Value 1 -Type DWord
  $rc = 1
  try {
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath -Child
    $rc = $LASTEXITCODE
  } finally {
    $t0 = Get-Date
    while (@(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id }).Count -and ((Get-Date) - $t0).TotalSeconds -lt 120) { Start-Sleep -Milliseconds 500 }
    $left = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })
    if ($left.Count) { "주의: 새로 켜진 엑셀(PID $(($left | ForEach-Object Id) -join ','))이 2분 안에 닫히지 않음 — 닫힌 뒤 VBA 접근 설정(AccessVBOM) 값을 꼭 확인" }
    for ($k = 0; $k -lt 2; $k++) {   # 되돌린 뒤 엑셀이 늦게 다시 써 넣는 일이 있어 3초 뒤 한 번 더
      if ($null -eq $old) { Remove-ItemProperty $key -Name AccessVBOM -ErrorAction SilentlyContinue } else { Set-ItemProperty $key -Name AccessVBOM -Value $old -Type DWord }
      Start-Sleep -Seconds 3
    }
    $now = (Get-ItemProperty $key -ErrorAction SilentlyContinue).AccessVBOM
    "VBA 접근 설정 되돌림: $(if ($null -eq $old) { '원래 없음 → 지움' } else { "원래 값 $old" }), 지금 $(if ($null -eq $now) { '없음' } else { $now })"
  }
  exit $rc
}

# ── 자식(-Child): 엑셀로 버튼 파일 만들기 (설정은 부모가 켜고 끔) ──
if (-not ('XlPidNs.XlPid' -as [type])) { Add-Type -Namespace XlPidNs -Name XlPid -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p);' }
. 'C:\ai\도구\엑셀_준비대기.ps1'
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
$xl = $null; $attached = $false
try {
  $xl = New-Object -ComObject Excel.Application; Wait-ExcelReady $xl
  # 이미 켜져 있던 사용자 엑셀에 붙으면 아무것도 하지 않고 멈춤 (끝에 Quit 하면 사용자 엑셀이 닫히므로, 2026-12-11)
  [uint32]$xp = 0; try { [void][XlPidNs.XlPid]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xp) } catch {}
  if ($xp -and $before -contains [int]$xp) { $attached = $true; throw '새 엑셀을 띄우지 못하고 이미 켜져 있던 엑셀에 붙었습니다. 사용자 엑셀은 건드리지 않고 멈춥니다 — 엑셀을 모두 저장하고 닫은 뒤 다시 실행해 주세요.' }
  $xl.DisplayAlerts = $false
  New-Item -ItemType Directory -Force $dir | Out-Null
  $wb = $xl.Workbooks.Add(); while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
  $ws = $wb.Worksheets.Item(1); $ws.Name = '수출실적명세서 비교'
  $ws.Cells.Font.Name = '맑은 고딕'; $ws.Cells.Font.Size = 10
  $ws.Columns.Item(1).ColumnWidth = 3; $ws.Columns.Item(2).ColumnWidth = 16; $ws.Columns.Item(3).ColumnWidth = 70
  for ($c = 4; $c -le 8; $c++) { $ws.Columns.Item($c).ColumnWidth = 12 }
  $ws.Range('B2').Value2 = '수출실적명세서 비교 (홈택스 ↔ 아마란스)'; $ws.Range('B2').Font.Size = 16; $ws.Range('B2').Font.Bold = $true
  $ws.Range('B4').Value2 = '마감월'; $ws.Range('C4').Formula = '=TEXT(EDATE(TODAY(),-1),"yyyymm")'
  $ws.Range('C4').Interior.Color = 0x99FFFF; $ws.Range('C4').Font.Size = 14; $ws.Range('C4').Font.Bold = $true; $ws.Range('C4').HorizontalAlignment = -4131
  $ws.Range('D4').Value2 = '← 자동으로 지난달. 다른 달이면 6자리로 직접 입력 (예: 202611)'; $ws.Range('D4').Font.Color = 0x808080
  $ws.Range('B5').Value2 = '자료 폴더'; $ws.Range('C5').Formula = '="C:\ai\매월 매출마감 자료만들기\수출실적명세서비교\"&C4'
  $ws.Range('D5').Value2 = '← 여기에 홈택스·아마란스 엑셀 두 개를 넣음'; $ws.Range('D5').Font.Color = 0x808080
  $ws.Range('B6').Value2 = '상태'; $ws.Range('C6').Value2 = '대기'
  $ws.Range('B4:B6').Font.Bold = $true
  # 버튼 (한 줄에 3개)
  $top = $ws.Range('B8').Top; $h = 34; $w = 170; $x0 = $ws.Range('B8').Left
  $btns = @(@('① 자료 폴더 열기', 'Open_Folder'), @('② 비교 만들기', 'Run_Compare'), @('③ 결과 파일 열기', 'Open_Result'))
  for ($i = 0; $i -lt $btns.Count; $i++) { $b = $ws.Buttons().Add($x0 + $i * ($w + 10), $top, $w, $h); $b.Characters().Text = $btns[$i][0]; $b.OnAction = $btns[$i][1]; $b.Font.Size = 12; $b.Font.Bold = $true; $b.Name = $btns[$i][1] }
  # 버튼 아래부터 쓰는 방법
  $btnBottom = $top + $h + 8; $helpRow = 9; while ($ws.Rows.Item($helpRow).Top -lt $btnBottom + 4) { $helpRow++ }
  $help = @(
    '쓰는 방법 (매달)',
    '1. 마감월 확인 → ① 자료 폴더 열기 → 그 폴더(수출실적명세서비교\YYYYMM)에 두 파일 넣기',
    '     · 홈택스 수출실적 엑셀 (예: 6098107963_20261210_2026_11월.xlsx)',
    '     · 아마란스 수출실적명세서 조회 엑셀 (예: grid_excel_2026-12-10_16-32.xlsx)',
    '     · 파일 이름은 그대로 두어도 됨 (칸 이름으로 어느 쪽 파일인지 알아봄, 같은 종류가 여러 개면 가장 최근 파일을 씀)',
    '2. ② 비교 만들기 → 같은 폴더에 "YYYY년 M월 수출실적명세서 비교.xlsx" (원본 두 파일은 그대로, 전에 만든 결과는 백업 폴더로)',
    '     · A~G 홈택스 그대로, H~O 같은 수출신고번호의 아마란스(번호의 "-"는 빼서 홈택스와 같은 모양)',
    '     · 중요: P 신고번호 =IF(I2=B2,"ok") · Q 외화금액 =IF(M2=F2,"ok") → 다르면 FALSE(빨간 칸) = 꼭 확인',
    '     · 참고: R 선적일자 =IF(J2=C2,"ok") · S 환율 =IF(L2=E2,"ok") → 다르면 FALSE(노란 칸) = 같은 달 안 1~4일 차이면 BL 날짜로 친 것(정상)',
    '     · 원화 수출은 홈택스 환율이 0이라 S 칸은 "ok(원화)", 한쪽에만 있는 번호는 맨 아래 줄, 맨 아래에 ok 개수·원화 합계',
    '3. ③ 결과 파일 열기 → 빨간 칸(신고번호·외화금액)부터 확인, 노란 칸은 실행 기록에 [알림]이 없으면 BL 날짜 규칙대로'
  )
  for ($i = 0; $i -lt $help.Count; $i++) { $ws.Cells.Item($helpRow + $i, 2).Value2 = $help[$i] }
  $ws.Cells.Item($helpRow, 2).Font.Bold = $true
  $logRow = $helpRow + $help.Count + 2
  if ($vba -notmatch 'Private Const LOG_ROW As Long = 38') { throw 'VBA 안의 LOG_ROW 줄을 찾지 못했습니다.' }
  $vba = $vba.Replace('Private Const LOG_ROW As Long = 38', "Private Const LOG_ROW As Long = $logRow")
  "버튼 $($btns.Count)개, 쓰는 방법 $($helpRow)행부터, 실행 기록 $($logRow)행부터"
  $m = $wb.VBProject.VBComponents.Add(1); $m.Name = 'ExportCompare'; $m.CodeModule.AddFromString($vba)
  $xl.ActiveWindow.DisplayGridlines = $false; $ws.Range('C4').Select() | Out-Null
  if (Test-Path -LiteralPath $out) { $bak = Join-Path $dir '백업'; New-Item -ItemType Directory -Force $bak | Out-Null; Copy-Item -LiteralPath $out (Join-Path $bak "수출실적명세서_비교_실행_이전_$(Get-Date -f yyyyMMdd_HHmmss).xlsm") }
  $wb.SaveAs($out, 52); $wb.Close($false)
  "저장: $out"
} finally {
  if ($xl -and -not $attached) { try { $xl.Quit() } catch { } }
  if ($xl) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }; $xl = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}   # 자식 창이 끝나면 엑셀도 닫힘 → 부모가 기다렸다가 설정을 되돌림
