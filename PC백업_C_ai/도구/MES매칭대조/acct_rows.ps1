# 회계 1~10월 달 시트의 모든 줄 (거래처·인보이스·면장 칸·BL·원화·면장 칸 색) → acct_rows.csv (읽기만)
$ErrorActionPreference = 'Stop'
$WD = 'C:\Users\user\AppData\Local\Temp\claude\d3df15a30ffc05d5\ac480345-177e-4ecb-8db7-e819891326b4\scratchpad\mesmatch'
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
$xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3
$mineX = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id)
$out = New-Object Collections.ArrayList
try {
  foreach ($m in 1..10) { $ym = '2026{0:D2}' -f $m; $mm = '{0:D2}' -f $m; $p = Join-Path $WD "acct_$ym.xlsx"
    $src = Get-ChildItem "C:\ai\국내 해외 노빅스개발\$ym" -File | Where-Object { $_.Name -match '^회계.*수출' -and $_.Name -notmatch '^~\$' } | Select-Object -First 1
    Copy-Item -LiteralPath $src.FullName $p -Force
    $wb = $xl.Workbooks.Open($p, 0, $true)
    $old = $false; $ws = @($wb.Worksheets | Where-Object { $_.Name -eq "26.$mm(NEW)" })[0]
    if (-not $ws) { $ws = @($wb.Worksheets | Where-Object { $_.Name -match "^26\.$mm\s*\(갑\)" })[0]; $old = $true }
    $last = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count - 1; $vA = $ws.Range('A1:F80').Value2; $h0 = $null
    for ($i = 1; $i -le 80 -and -not $h0; $i++) { for ($j = 1; $j -le 6; $j++) { if ("$($vA[$i,$j])".Trim() -eq 'Invoice') { $h0 = $i; break } } }
    $v = $ws.Range("A$($h0 + 1):K$last").Value2; $cust = ''
    for ($i = 1; $i -le ($last - $h0); $i++) {
      $a1 = "$($v[$i,1])".Trim(); if ($a1 -match '총\s*계') { break }
      if ($a1 -and $a1 -notmatch '소\s*계') { $cust = $a1 }
      $inv = if ($old) { "$($v[$i,2])".Trim() } else { "$($v[$i,3])".Trim() }
      if (-not $inv -or $a1 -match '소\s*계') { continue }
      $r = $h0 + $i; $clr = [int]$ws.Range("D$r").DisplayFormat.Interior.Color
      $krw = $v[$i,9]; if (-not ($krw -is [double])) { $krw = 0 }
      $blv = $v[$i,6]; $blT = if ($blv -is [double] -and $blv -gt 40000 -and $blv -lt 50000) { [DateTime]::FromOADate($blv).ToString('yyyy-MM-dd') } else { "$blv" }
      $mj = "$($v[$i,4])".Trim(); $cu = if ($old) { $cust } elseif ($a1) { $a1 } else { $cust }; $dang = "$($v[$i,10])"; $iwol = "$($v[$i,11])"
      [void]$out.Add([pscustomobject]@{ 월 = $m; 행 = $r; 거래처 = $cu; 인보이스 = $inv; 면장 = $mj; BL = $blT; 원화 = [double]$krw; 당월 = $dang; 이월 = $iwol; 색 = ('{0:X6}' -f $clr) })
    }
    $wb.Close($false); "$ym : $(@($out | Where-Object 월 -eq $m).Count)줄 ($($ws.Name))"
  }
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl); $xl = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers(); Start-Sleep 2; foreach ($pp in @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $mineX -contains $_.Id -and $_.MainWindowHandle -eq 0 })) { Stop-Process -Id $pp.Id -Force } }
$out | Export-Csv (Join-Path $WD 'acct_rows.csv') -NoTypeInformation -Encoding UTF8
"모두 $($out.Count)줄"
