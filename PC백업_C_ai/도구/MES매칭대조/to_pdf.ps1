param([string]$Src, [string]$Pdf, [string]$Prefix = 'pg', [switch]$Print, [string]$DocName = '인쇄')
# HTML → PDF(엣지) → 페이지 그림(미리보기) → (선택) A4 인쇄
$sp = Split-Path $Src
$edge = 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
if (-not $Print) {
  $prof = Join-Path $sp 'edge_print_profile'; New-Item -ItemType Directory -Force $prof | Out-Null
  if (Test-Path -LiteralPath $Pdf) { Remove-Item -LiteralPath $Pdf -Force }
  $url = 'file:///' + ($Src -replace '\\', '/')
  $p = Start-Process -FilePath $edge -ArgumentList @('--headless=new', '--disable-gpu', '--no-first-run', '--no-pdf-header-footer', "--user-data-dir=`"$prof`"", "--print-to-pdf=`"$Pdf`"", "`"$url`"") -PassThru -WindowStyle Hidden
  if (-not $p.WaitForExit(90000)) { "Edge 시간 초과" }
  if (-not (Test-Path -LiteralPath $Pdf)) { throw 'PDF 안 만들어짐' }
  "PDF: $Pdf ($((Get-Item -LiteralPath $Pdf).Length) bytes)"
}
Add-Type -AssemblyName System.Runtime.WindowsRuntime, System.Drawing
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
$asTaskG = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
$asTaskA = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' })[0]
function Await($op, [Type]$t) { $task = $asTaskG.MakeGenericMethod($t).Invoke($null, @($op)); $task.Wait(); $task.Result }
function AwaitA($op) { $task = $asTaskA.Invoke($null, @($op)); $task.Wait() }
$sf = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Pdf)) ([Windows.Storage.StorageFile])
$doc = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($sf)) ([Windows.Data.Pdf.PdfDocument])
"페이지 수: $($doc.PageCount)"
$imgs = @()
for ($i = 0; $i -lt $doc.PageCount; $i++) {
  $pg = $doc.GetPage($i)
  $ro = New-Object Windows.Data.Pdf.PdfPageRenderOptions; $ro.DestinationWidth = $(if ($Print) { 2480 } else { 1240 })
  $ms = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
  AwaitA ($pg.RenderToStreamAsync($ms, $ro))
  $st = [System.IO.WindowsRuntimeStreamExtensions]::AsStream($ms); $st.Position = 0
  $bmp = [System.Drawing.Image]::FromStream($st)
  if (-not $Print) { $png = Join-Path $sp ("{0}_p{1}.png" -f $Prefix, ($i + 1)); $bmp.Save($png, [System.Drawing.Imaging.ImageFormat]::Png) }
  $imgs += $bmp
}
if ($Print) {
  $pd = New-Object System.Drawing.Printing.PrintDocument
  $pd.DocumentName = $DocName
  $pd.PrintController = New-Object System.Drawing.Printing.StandardPrintController
  $a4 = $pd.PrinterSettings.PaperSizes | Where-Object { $_.Kind -eq [System.Drawing.Printing.PaperKind]::A4 } | Select-Object -First 1
  if ($a4) { $pd.DefaultPageSettings.PaperSize = $a4 }
  $pd.DefaultPageSettings.Landscape = $false
  $script:k = 0
  $pd.add_PrintPage({ param($s, $e)
    $img = $imgs[$script:k]
    $e.Graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $w = $e.PageSettings.PaperSize.Width; $h = $e.PageSettings.PaperSize.Height
    $e.Graphics.DrawImage($img, [single](-$e.PageSettings.HardMarginX), [single](-$e.PageSettings.HardMarginY), [single]$w, [single]$h)
    $script:k++
    $e.HasMorePages = ($script:k -lt $imgs.Count)
  })
  $pd.Print()
  "인쇄 보냄: $($pd.PrinterSettings.PrinterName), $($imgs.Count)장"
}
foreach ($b in $imgs) { $b.Dispose() }
$doc = $null; [GC]::Collect()
