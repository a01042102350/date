# 엑셀 자동화가 '호출 거부(RPC_E_CALL_REJECTED)'로 멈추지 않게 (2026-11-30: 엑셀이 켜지는 데 몇 초 걸려 바로 파일을 열면 거부됨)
#   1) OLE 메시지 필터: 엑셀이 바쁘다고 거부하면 0.2초 뒤 다시 시도 (최대 2분)
#   2) Wait-ExcelReady: 새로 띄운 엑셀이 '준비됨'이 될 때까지 최대 60초 기다림
#   쓰는 법(각 도구에서 엑셀을 띄운 바로 다음 줄):  . "$PSScriptRoot\엑셀_준비대기.ps1"; Wait-ExcelReady $xl
if (-not ('XlMsgFilter' -as [type])) {
  Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices;
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IOleMessageFilter {
  [PreserveSig] int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);
  [PreserveSig] int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);
  [PreserveSig] int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType); }
public class XlMsgFilter : IOleMessageFilter {
  [DllImport("Ole32.dll")] private static extern int CoRegisterMessageFilter(IOleMessageFilter newFilter, out IOleMessageFilter oldFilter);
  public static void Register() { IOleMessageFilter old; CoRegisterMessageFilter(new XlMsgFilter(), out old); }
  public static void Revoke() { IOleMessageFilter old; CoRegisterMessageFilter(null, out old); }
  int IOleMessageFilter.HandleInComingCall(int t, IntPtr h, int tick, IntPtr info) { return 0; }
  int IOleMessageFilter.RetryRejectedCall(IntPtr h, int tick, int type) { if (type == 2 && tick < 120000) return 200; return -1; }
  int IOleMessageFilter.MessagePending(IntPtr h, int tick, int type) { return 2; } }
'@
}
try { [XlMsgFilter]::Register() } catch { }   # STA(보통의 PowerShell 5.1 창)에서만 동작, 안 되면 아래 기다리기만
function Wait-ExcelReady($xlApp, [int]$Sec = 60) {
  $t0 = Get-Date
  while (((Get-Date) - $t0).TotalSeconds -lt $Sec) { $ok = $false; try { $ok = [bool]$xlApp.Ready } catch { $ok = $false }; if ($ok) { return }; Start-Sleep -Milliseconds 500 }
  Write-Warning "엑셀이 $Sec 초 안에 준비되지 않음 (계속 진행)"
}
