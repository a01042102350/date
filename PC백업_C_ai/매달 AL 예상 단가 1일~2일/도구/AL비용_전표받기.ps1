# AL 물품대 대비 비용표용: 아마란스 전표출력(ACC1040) 달마다 전표 줄 전부 받기 — 읽기만, 작업용 엣지 뒤쪽 탭, 쓰기 요청 막음 (2026-12-28)
#   받은 자료는 회사 장부라 공개 저장소(C:\ai)에 두지 않고 PC 임시 폴더 %TEMP%\AL비용_전표\YYYYMM\ 에만. 다음: AL비용_선적별.ps1
#   사용: & '…\도구\AL비용_전표받기.ps1' -Months 202601,202602
param([string[]]$Months = @('202601'))
. 'C:\ai\지출결의서\도구\지출결의서인쇄\cdp.ps1'
$ErrorActionPreference = 'Stop'
$root = Join-Path $env:TEMP 'AL비용_전표'; if (-not (Test-Path -LiteralPath $root)) { [void](New-Item -ItemType Directory -Path $root) }
$allDiv = '1000|2000|3000|4000|5000|6000|7000|8000|'
$utf8 = New-Object Text.UTF8Encoding $false
$ver = Invoke-RestMethod "http://127.0.0.1:$($script:Port)/json/version"
$bws = New-Object System.Net.WebSockets.ClientWebSocket
$bws.ConnectAsync([Uri]$ver.webSocketDebuggerUrl, [Threading.CancellationToken]::None).Wait()
$script:ws = $bws; $script:cid = 0
$cr = Cdp 'Target.createTarget' @{ url = 'https://gw.ds-al.com/#/'; background = $true }
$tid = $cr['targetId']; Disconnect-Tab; Start-Sleep -Seconds 2
$tab = Get-Tabs | Where-Object { $_.id -eq $tid } | Select-Object -First 1
if (-not $tab) { throw '뒤쪽 탭을 못 찾음' }
Connect-Tab $tab
function Click-Search { Js "(() => { const b = Array.from(document.querySelectorAll('button')).filter(e => e.offsetParent !== null && /searchButton/.test(e.className)); if (!b.length) return 'none'; const e = b[b.length - 1]; ['mousedown','mouseup','click'].forEach(t => e.dispatchEvent(new MouseEvent(t, {bubbles: true}))); return 'ok'; })()" }
try {
  [void](Cdp 'Page.enable'); try { [void](Cdp 'Page.setWebLifecycleState' @{ state = 'active' }) } catch { }
  if (-not (WaitJs "document.body && document.body.innerText.indexOf('회계관리') >= 0" 60)) { throw '로그인 확인 필요 (회계관리 글자가 안 보임)' }
  Start-Sleep -Seconds 2
  [void](Js @"
(() => { window.__xs = []; window.__modV = null;
  const o = XMLHttpRequest.prototype.open, s = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.open = function(m, u) { this.__u = u; this.__m = m; return o.apply(this, arguments); };
  XMLHttpRequest.prototype.send = function(b) { const me = this; const u = String(me.__u || '');
    const isRead = /\/get[A-Z]|\/select|\/search|detailGrid|iniRead|flagsEx/.test(u);
    if (!isRead && /save|insert|update|delete|appr|remove|print|cancel|confirm|regist|modify|create|issue|upload|send|down|sync|import|scrap|docu|proc|exec/i.test(u)) { window.__xs.push({ u: 'BLOCKED ' + u, b: '', r: '' }); return; }
    if (/acc1040\/detailGrid/.test(u) && window.__modV) { try { const j = JSON.parse(b); Object.assign(j, window.__modV); b = JSON.stringify(j); } catch (e) { } }
    me.addEventListener('load', () => { window.__xs.push({ u: u, b: (typeof b === 'string' ? b : ''), r: me.responseText || '' }); });
    return s.call(this, b); };
  return 'ok'; })()
"@)
  [void](Js "location.hash = '#/A/ACC1040/ACC1040'")
  if (-not (WaitJs "document.body.innerText.indexOf('전표출력') >= 0" 40)) { '화면 글자 전표출력 안 보임 (계속 진행)' }
  Start-Sleep -Seconds 6
  foreach ($ym in $Months) {
    $outDir = Join-Path $root $ym; if (-not (Test-Path -LiteralPath $outDir)) { [void](New-Item -ItemType Directory -Path $outDir) }
    Get-ChildItem -LiteralPath $outDir -File | Where-Object { $_.Name -match '^전표_\d{3}\.json$' } | Remove-Item -Force
    $vFr = $ym + '01'; $vTo = $ym + '31'; $done = $false; $tot = 0
    for ($k = 0; $k -lt 150; $k++) {
      $before = Js "window.__xs.filter(x => /acc1040\/detailGrid/.test(x.u)).length"
      [void](Js "window.__modV = { isuDtFr: '$vFr', isuDtTo: '$vTo', divCds: '$allDiv', deptStr: '', empStr: '', insertDtFr: '', insertDtTo: '', rmkDc: '', startRowIndex: $($k * 100), currentRowCount: 100 }; 1")
      $c = Click-Search
      if (-not (WaitJs "window.__xs.filter(x => /acc1040\/detailGrid/.test(x.u)).length > $before" 120)) { throw "[$ym] $k 쪽 응답 없음 (조회: $c)" }
      Start-Sleep -Milliseconds 700
      $idx = Js "window.__xs.map((x, i) => /acc1040\/detailGrid/.test(x.u) ? i : -1).filter(i => i >= 0).pop()"
      $res = Js "window.__xs[$idx].r" 120
      [IO.File]::WriteAllText((Join-Path $outDir ("전표_{0:D3}.json" -f $k)), $res, $utf8)
      $n = [int](Js "(JSON.parse(window.__xs[$idx].r).resultData || []).length")
      [void](Js "window.__xs[$idx].r = ''; 1")
      $tot += $n
      if ($n -lt 100) { $done = $true; break }
      Start-Sleep -Milliseconds 400
    }
    "[$ym] $($k + 1)쪽 $tot 줄 $(if ($done) { '끝까지' } else { '덜 받음' })"
  }
  [void](Js "window.__modV = null; 1")
  'blocked: ' + (Js "window.__xs.filter(x => /BLOCKED/.test(x.u)).map(x => x.u).join(' | ')")
} finally { Disconnect-Tab; Close-Tab $tid }
