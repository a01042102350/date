# 비씨카드 '해외카드 매출내역'(비씨 사이트 '해외 매출표사본출력' PDF/zip)을 읽어 거래마다 한 줄로 돌려줌
# 2026-12-18 사용자: 지출결의서에 해외 결제가 섞여 오면 적요에 '미화*@적용환율'을 넣고 금액은 카드사 청구금액(수수료 포함)으로 해야 함
#  · PDF 속 글자를 그대로 읽음(그림 글자 인식 아님) — 칸 위치(네모 선)로 표의 칸을 나눔
#  · 거래 한 건 = 표 두 줄(위: 접수일자·고객성명·카드번호·현지거래일자·승인번호·국가·도시·업종 / 아래: 현지금액·통화·매출종류·미화·적용환율·수수료·단기카드수수료·청구금액), 가맹점명은 두 줄에 걸친 칸
#  · 검산: 미화 × 적용환율(원 미만 버림) + 수수료 + 단기카드 이용수수료 = 청구금액, 파일 맨 끝 '합 계'와 청구금액 합
# 쓰는 법: . .\해외매출표_읽기.ps1 ; $rows = Find-BcOverseasRows   (또는 Read-BcOverseasPdf '파일.pdf')

function ConvertFrom-PdfLiteral([string]$s) {
  # PDF 글자 '( … )' 안의 이스케이프를 풀어 바이트로
  $out = New-Object Collections.Generic.List[byte]; $i = 0
  while ($i -lt $s.Length) {
    $c = $s[$i]
    if ($c -eq '\' -and $i + 1 -lt $s.Length) {
      $n = $s[$i + 1]
      switch -CaseSensitive ($n) {
        'n' { $out.Add(10); $i += 2; continue }
        'r' { $out.Add(13); $i += 2; continue }
        't' { $out.Add(9); $i += 2; continue }
        'b' { $out.Add(8); $i += 2; continue }
        'f' { $out.Add(12); $i += 2; continue }
        default {
          if ($n -match '[0-7]') { $j = $i + 1; $oct = ''; while ($j -lt $s.Length -and $oct.Length -lt 3 -and $s[$j] -match '[0-7]') { $oct += $s[$j]; $j++ }; $out.Add([byte]([Convert]::ToInt32($oct, 8) -band 255)); $i = $j }
          elseif ($n -eq "`r") { $i += 2; if ($i -lt $s.Length -and $s[$i] -eq "`n") { $i++ } }
          elseif ($n -eq "`n") { $i += 2 }
          else { $out.Add([byte][int][char]$n); $i += 2 }
        }
      }
    } else { $out.Add([byte]([int][char]$c -band 255)); $i++ }
  }
  , $out.ToArray()
}

function Read-PdfTextItems([byte[]]$b) {
  # PDF 객체·스트림을 풀어 쪽마다 (x, y, 글자) 목록과 네모 칸 선을 돌려줌
  $L1 = [Text.Encoding]::GetEncoding(28591)
  $t = $L1.GetString($b)
  $objs = @{}; $rxObj = [regex]'(\d+)\s+0\s+obj\b'; $pos = 0
  while ($true) {
    $m = $rxObj.Match($t, $pos); if (-not $m.Success) { break }
    $num = [int]$m.Groups[1].Value; $p = $m.Index + $m.Length
    $iE = $t.IndexOf('endobj', $p); if ($iE -lt 0) { break }
    $iS = $t.IndexOf('stream', $p)
    if ($iS -ge 0 -and $iS -lt $iE) {
      $dict = $t.Substring($p, $iS - $p); $ds = $iS + 6; if ($t[$ds] -eq "`r") { $ds++ }; if ($t[$ds] -eq "`n") { $ds++ }
      $de = $t.IndexOf('endstream', $ds); $len = $de - $ds
      if ($dict -match '/Length\s+(\d+)(?!\s+\d+\s+R)') { $len = [int]$Matches[1] }
      $raw = New-Object byte[] $len; [Array]::Copy($b, $ds, $raw, 0, $len)
      $objs[$num] = @{ Dict = $dict; Raw = $raw }
      $iE = $t.IndexOf('endobj', $ds + $len); if ($iE -lt 0) { break }
    } else { $objs[$num] = @{ Dict = $t.Substring($p, $iE - $p); Raw = $null } }
    $pos = $iE + 6
  }
  function Get-StreamText($o) {
    if (-not $o -or -not $o.Raw) { return '' }
    if ($o.Dict -match '/FlateDecode') {
      $ms = New-Object IO.MemoryStream(, $o.Raw); $ms.Position = 2
      $dz = New-Object IO.Compression.DeflateStream($ms, [IO.Compression.CompressionMode]::Decompress)
      $ot = New-Object IO.MemoryStream; $dz.CopyTo($ot); $dz.Dispose()
      return $L1.GetString($ot.ToArray())
    }
    return $L1.GetString($o.Raw)
  }
  function HexStr([string]$h) { $sb = New-Object Text.StringBuilder; for ($k = 0; $k + 3 -lt $h.Length + 0; $k += 4) { [void]$sb.Append([char][Convert]::ToInt32($h.Substring($k, 4), 16)) }; if ($h.Length -eq 2) { [void]$sb.Append([char][Convert]::ToInt32($h, 16)) }; $sb.ToString() }
  # 글꼴: 이름별 (두 바이트 글꼴인지, 글자표)
  $fontCache = @{}
  function Get-Font($objNum) {
    if ($fontCache.ContainsKey($objNum)) { return $fontCache[$objNum] }
    $d = "$($objs[$objNum].Dict)"; $two = ($d -match '/Subtype\s*/Type0'); $map = @{}
    if ($d -match '/ToUnicode\s+(\d+)\s+0\s+R') {
      $cm = Get-StreamText $objs[[int]$Matches[1]]
      foreach ($bm in [regex]::Matches($cm, '(?s)beginbfchar(.*?)endbfchar')) { foreach ($pm in [regex]::Matches($bm.Groups[1].Value, '<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>')) { $map[[Convert]::ToInt32($pm.Groups[1].Value, 16)] = (HexStr $pm.Groups[2].Value) } }
      foreach ($bm in [regex]::Matches($cm, '(?s)beginbfrange(.*?)endbfrange')) {
        foreach ($pm in [regex]::Matches($bm.Groups[1].Value, '<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(?:<([0-9A-Fa-f]+)>|\[([^\]]*)\])')) {
          $lo = [Convert]::ToInt32($pm.Groups[1].Value, 16); $hi = [Convert]::ToInt32($pm.Groups[2].Value, 16)
          if ($pm.Groups[3].Success) { $dst = [Convert]::ToInt32($pm.Groups[3].Value, 16); for ($c = $lo; $c -le $hi; $c++) { $map[$c] = [string][char]($dst + $c - $lo) } }
          else { $arr = @([regex]::Matches($pm.Groups[4].Value, '<([0-9A-Fa-f]+)>')); for ($k = 0; $k -lt $arr.Count -and $lo + $k -le $hi; $k++) { $map[$lo + $k] = (HexStr $arr[$k].Groups[1].Value) } }
        }
      }
    }
    $f = @{ Two = $two; Map = $map }; $fontCache[$objNum] = $f; return $f
  }
  # 쪽 순서: /Type/Pages 의 /Kids
  $pageNums = @()
  foreach ($k in ($objs.Keys | Sort-Object)) { $d = "$($objs[$k].Dict)"; if ($d -match '/Type\s*/Pages\b' -and $d -match '/Kids\s*\[([^\]]*)\]') { $pageNums = @([regex]::Matches($Matches[1], '(\d+)\s+0\s+R') | ForEach-Object { [int]$_.Groups[1].Value }); break } }
  if (-not $pageNums.Count) { $pageNums = @($objs.Keys | Where-Object { "$($objs[$_].Dict)" -match '/Type\s*/Page\b' } | Sort-Object) }
  $pages = New-Object Collections.ArrayList; $pi = 0
  foreach ($pn in $pageNums) {
    $pi++; $pd = "$($objs[$pn].Dict)"
    $fonts = @{}; if ($pd -match '/Font\s*<<(.*?)>>') { foreach ($fm in [regex]::Matches($Matches[1], '/(\w+)\s+(\d+)\s+0\s+R')) { $fonts[$fm.Groups[1].Value] = Get-Font ([int]$fm.Groups[2].Value) } }
    $cNums = @(); if ($pd -match '/Contents\s+(\d+)\s+0\s+R') { $cNums = @([int]$Matches[1]) } elseif ($pd -match '/Contents\s*\[([^\]]*)\]') { $cNums = @([regex]::Matches($Matches[1], '(\d+)\s+0\s+R') | ForEach-Object { [int]$_.Groups[1].Value }) }
    $cs = ($cNums | ForEach-Object { Get-StreamText $objs[$_] }) -join "`n"
    $items = New-Object Collections.ArrayList
    foreach ($bt in [regex]::Matches($cs, '(?s)\bBT\b(.*?)\bET\b')) {
      $blk = $bt.Groups[1].Value; $x = 0.0; $y = 0.0; $font = $null
      $tokRx = '(?<tm>(-?[\d.]+)\s+(-?[\d.]+)\s+(-?[\d.]+)\s+(-?[\d.]+)\s+(-?[\d.]+)\s+(-?[\d.]+)\s+Tm)|(?<td>(-?[\d.]+)\s+(-?[\d.]+)\s+T[dD])|(?<tf>/(\w+)\s+[\d.]+\s+Tf)|(?<lit>\((?:\\.|[^\\)])*\)\s*(?:Tj|''))|(?<hex><[0-9A-Fa-f\s]*>\s*Tj)|(?<arr>\[(?:\\.|[^\]])*\]\s*TJ)'
      foreach ($tk in [regex]::Matches($blk, $tokRx, 'Singleline')) {
        $v = $tk.Value
        if ($tk.Groups['tm'].Success) { $nums = @([regex]::Matches($v, '-?[\d.]+') | ForEach-Object { [double]$_.Value }); $x = $nums[4]; $y = $nums[5] }
        elseif ($tk.Groups['td'].Success) { $nums = @([regex]::Matches($v, '-?[\d.]+') | ForEach-Object { [double]$_.Value }); $x += $nums[0]; $y += $nums[1] }
        elseif ($tk.Groups['tf'].Success) { $fn = ($v -replace '^/(\w+).*$', '$1'); $font = $fonts[$fn] }
        else {
          $byteParts = New-Object Collections.ArrayList
          if ($tk.Groups['hex'].Success) { $h = ($v -replace '[<>\sTj]', ''); if ($h.Length % 2) { $h += '0' }; $bb = New-Object byte[] ($h.Length / 2); for ($k = 0; $k -lt $bb.Length; $k++) { $bb[$k] = [Convert]::ToByte($h.Substring($k * 2, 2), 16) }; [void]$byteParts.Add($bb) }
          else { foreach ($sm in [regex]::Matches($v, '\((?:\\.|[^\\)])*\)', 'Singleline')) { [void]$byteParts.Add((ConvertFrom-PdfLiteral $sm.Value.Substring(1, $sm.Value.Length - 2))) } }
          $sb = New-Object Text.StringBuilder
          foreach ($bb in $byteParts) {
            if ($font -and $font.Two) { for ($k = 0; $k + 1 -lt $bb.Length; $k += 2) { $code = $bb[$k] * 256 + $bb[$k + 1]; if ($font.Map.ContainsKey($code)) { [void]$sb.Append($font.Map[$code]) } else { [void]$sb.Append('?') } } }
            else { foreach ($by in $bb) { if ($font -and $font.Map.ContainsKey([int]$by)) { [void]$sb.Append($font.Map[[int]$by]) } else { [void]$sb.Append([char]$by) } } }
          }
          $txt = $sb.ToString(); if ($txt.Trim()) { [void]$items.Add([pscustomobject]@{ Page = $pi; X = $x; Y = $y; Text = $txt.Trim() }) }
        }
      }
    }
    # 칸 선(네모): 'x y w h re' → 칸 왼쪽 x 들
    $rects = @([regex]::Matches($cs, '(-?[\d.]+)\s+(-?[\d.]+)\s+([\d.]+)\s+([\d.]+)\s+re\b') | ForEach-Object { [pscustomobject]@{ X = [double]$_.Groups[1].Value; Y = [double]$_.Groups[2].Value; W = [double]$_.Groups[3].Value; H = [double]$_.Groups[4].Value } })
    [void]$pages.Add([pscustomobject]@{ Page = $pi; Items = @($items); Rects = $rects })
  }
  , $pages.ToArray()
}

function Read-BcOverseasPdf([string]$Path, [byte[]]$Bytes = $null, [string]$Name = '') {
  if (-not $Bytes) { $Bytes = [IO.File]::ReadAllBytes($Path) }
  if (-not $Name) { $Name = [IO.Path]::GetFileName($Path) }
  $pages = Read-PdfTextItems $Bytes
  $allTxt = ($pages | ForEach-Object { $_.Items } | ForEach-Object { $_.Text }) -join ' '
  if ($allTxt -notmatch '해외카드\s*매출내역') { return [pscustomobject]@{ File = $Name; Ok = $false; Note = "비씨 '해외카드 매출내역'이 아님"; Rows = @(); Total = $null } }
  # 칸 경계: 높이 20짜리 칸 선의 왼쪽 x (가맹점명 칸은 높이 40)
  $xs = @($pages | ForEach-Object { $_.Rects } | Where-Object { $_.W -gt 40 -and $_.W -lt 200 -and $_.H -ge 15 -and $_.H -le 45 } | ForEach-Object { [Math]::Round($_.X, 1) } | Sort-Object -Unique)
  $right = @($pages | ForEach-Object { $_.Rects } | Where-Object { $_.W -gt 40 -and $_.W -lt 200 -and $_.H -ge 15 -and $_.H -le 45 } | ForEach-Object { $_.X + $_.W } | Measure-Object -Maximum).Maximum
  if ($xs.Count -lt 9) { return [pscustomobject]@{ File = $Name; Ok = $false; Note = "표 칸을 못 찾음(칸 $($xs.Count)개)"; Rows = @(); Total = $null } }
  $xs = $xs[0..8]
  function ColOf([double]$x) { $c = -1; for ($k = 0; $k -lt $xs.Count; $k++) { if ($x -ge $xs[$k] - 0.5) { $c = $k } }; if ($x -gt $right) { $c = -1 }; $c }
  # 줄(같은 y) 만들기 — 쪽 순서, 위에서 아래로
  $lines = New-Object Collections.ArrayList
  foreach ($pg in $pages) {
    foreach ($g in ($pg.Items | Where-Object { (ColOf $_.X) -ge 0 } | Group-Object { [Math]::Round($_.Y, 0) } | Sort-Object { - [double]$_.Name })) {
      $cells = @{}; foreach ($it in ($g.Group | Sort-Object X)) { $c = ColOf $it.X; if ($cells.ContainsKey($c)) { $cells[$c] += ' ' + $it.Text } else { $cells[$c] = $it.Text } }
      [void]$lines.Add([pscustomobject]@{ Page = $pg.Page; Y = [double]$g.Name; Cells = $cells })
    }
  }
  $total = $null; $mt = [regex]::Match($allTxt, '합\s*계\s*:\s*([\d,]+)\s*원'); if ($mt.Success) { $total = [double]($mt.Groups[1].Value -replace ',', '') }
  function N([string]$s) { $u = ("$s" -replace '[^\d.\-]', ''); if ($u -and $u -ne '-' -and $u -ne '.') { [double]$u } else { $null } }
  $rows = New-Object Collections.ArrayList; $pend = $null
  foreach ($ln in $lines) {
    $c = $ln.Cells
    if ("$($c[0])" -match '^\d{4}\.\d{2}\.\d{2}$' -and "$($c[2])" -match '(\d{4})\s*$') {
      # 위 줄
      $l4 = $Matches[1]
      $shop = @($pages | Where-Object { $_.Page -eq $ln.Page } | ForEach-Object { $_.Items } | Where-Object { (ColOf $_.X) -eq 4 -and $_.Y -le $ln.Y + 8 -and $_.Y -ge $ln.Y - 30 -and $_.Text -ne '가맹점명' } | Sort-Object { - $_.Y } | ForEach-Object { $_.Text })
      $shopNm = ''; foreach ($sp in $shop) { if (-not $shopNm) { $shopNm = $sp } elseif ($shopNm.Length -ge 15) { $shopNm += $sp } else { $shopNm += ' ' + $sp } }
      $pend = [pscustomobject]@{ 접수일자 = $c[0]; 고객성명 = "$($c[1])"; 카드번호 = "$($c[2])"; 끝4 = $l4; 현지거래일자 = "$($c[3])"; 가맹점명 = $shopNm; 승인번호 = "$($c[5])"; 국가명 = "$($c[6])"; 도시명 = "$($c[7])"; 업종명 = "$($c[8])"
        현지금액 = $null; 현지통화 = ''; 매출종류 = ''; 미화 = $null; 적용환율 = $null; 수수료 = $null; 단기카드수수료 = $null; 청구금액 = $null; 검산 = ''; 파일 = $Name }
      continue
    }
    if ($pend -and "$($c[1])" -match '\[\d+\]\s*([A-Z]{3})' -and $null -ne (N $c[0])) {
      $pend.현지금액 = N $c[0]; $pend.현지통화 = $Matches[1]; $pend.매출종류 = "$($c[2])"; $pend.미화 = N $c[3]; $pend.적용환율 = N $c[5]; $pend.수수료 = N $c[6]; $pend.단기카드수수료 = N $c[7]; $pend.청구금액 = N $c[8]
      $calc = [Math]::Floor([double]$pend.미화 * [double]$pend.적용환율 + 1e-6) + [double]$pend.수수료 + [double]$pend.단기카드수수료
      $pend.검산 = $(if ($null -ne $pend.청구금액 -and [Math]::Abs($calc - $pend.청구금액) -lt 0.5) { '맞음' } else { "다름(미화×환율+수수료 = $calc)" })
      [void]$rows.Add($pend); $pend = $null
    }
  }
  $sum = ($rows | Measure-Object 청구금액 -Sum).Sum
  $note = "거래 $($rows.Count)건, 청구금액 합 $('{0:N0}' -f $sum)원"
  $ok = $true
  if ($null -ne $total) { if ([Math]::Abs($total - $sum) -ge 0.5) { $ok = $false; $note += " — 파일 '합 계' $('{0:N0}' -f $total)원과 다름" } else { $note += ' = 파일 합계' } }
  if (@($rows | Where-Object { $_.검산 -ne '맞음' }).Count) { $ok = $false; $note += " — 검산 안 맞는 줄 $(@($rows | Where-Object { $_.검산 -ne '맞음' }).Count)건" }
  [pscustomobject]@{ File = $Name; Ok = $ok; Note = $note; Rows = @($rows); Total = $total }
}

function Find-BcOverseasRows {
  # 찾는 곳: ① C:\ai\지출결의서\카드사 해외자료 (정해 둔 곳) ② 바탕화면 ③ 다운로드(최근 90일) — '해외 매출표사본출력*.pdf / *.zip'
  param([string[]]$Dirs = @('C:\ai\지출결의서\카드사 해외자료', [Environment]::GetFolderPath('Desktop'), (Join-Path $env:USERPROFILE 'Downloads')), [int]$RecentDays = 90)
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $seen = @{}; $files = New-Object Collections.ArrayList; $all = New-Object Collections.ArrayList
  foreach ($dir in $Dirs) {
    if (-not (Test-Path -LiteralPath $dir)) { continue }
    $deep = ($dir -like '*카드사 해외자료*')
    $cand = @(Get-ChildItem -LiteralPath $dir -File -Recurse:$deep -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '해외\s*매출표|해외카드\s*매출' -and $_.Extension -match '^\.(pdf|zip)$' })
    if ($dir -like '*Downloads') { $cand = @($cand | Where-Object { $_.LastWriteTime -gt (Get-Date).AddDays(-$RecentDays) }) }
    foreach ($f in $cand) {
      $blobs = @()
      if ($f.Extension -eq '.zip') { try { $z = [IO.Compression.ZipFile]::OpenRead($f.FullName); foreach ($e in $z.Entries) { if ($e.Name -match '\.pdf$') { $ms = New-Object IO.MemoryStream; $st = $e.Open(); $st.CopyTo($ms); $st.Dispose(); $blobs += , @("$($f.Name)\$($e.Name)", $ms.ToArray()) } }; $z.Dispose() } catch { continue } }
      else { $blobs += , @($f.Name, [IO.File]::ReadAllBytes($f.FullName)) }
      foreach ($bl in $blobs) {
        $md5 = [BitConverter]::ToString((New-Object Security.Cryptography.MD5CryptoServiceProvider).ComputeHash([byte[]]$bl[1]))
        if ($seen.ContainsKey($md5)) { continue }; $seen[$md5] = 1
        try { $r = Read-BcOverseasPdf -Bytes ([byte[]]$bl[1]) -Name ("$dir\$($bl[0])") } catch { $r = [pscustomobject]@{ File = "$dir\$($bl[0])"; Ok = $false; Note = "읽기 실패: $($_.Exception.Message)"; Rows = @() } }
        [void]$files.Add($r); foreach ($row in $r.Rows) { [void]$all.Add($row) }
      }
    }
  }
  # 같은 거래(카드·승인번호·현지거래일·청구금액)가 여러 파일에 있으면 하나만
  $uniq = New-Object Collections.ArrayList; $key = @{}
  foreach ($row in $all) { $k = "$($row.끝4)|$($row.승인번호)|$($row.현지거래일자)|$($row.청구금액)"; if (-not $key.ContainsKey($k)) { $key[$k] = 1; [void]$uniq.Add($row) } }
  [pscustomobject]@{ Files = @($files); Rows = @($uniq) }
}
