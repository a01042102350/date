# 엣지 즐겨찾기 모음: 이름이 비어 아이콘만 보이던 것에 이름을 붙이고, 긴 이름은 짧게 바꿈
# 엣지가 켜져 있으면 고쳐도 엣지가 덮어쓰므로, 평소 엣지가 모두 닫힐 때까지 기다렸다가 고치고 다시 엶
param([int]$WaitMin = 15)
$ErrorActionPreference = 'Stop'
$f = "$env:LOCALAPPDATA\Microsoft\Edge\User Data\Profile 1\Bookmarks"
function EdgeProcs { $ids = @(Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" | ? { $_.CommandLine -notmatch '영수증_작업용엣지' } | % ProcessId); if (-not $ids.Count) { return @() }; @(Get-Process -Id $ids -ErrorAction SilentlyContinue) }
function EdgeOpen { @(EdgeProcs | ? { $_.MainWindowHandle -ne 0 }).Count -gt 0 }   # 창이 떠 있는지 (백그라운드 상주는 제외)
$end = (Get-Date).AddMinutes($WaitMin)
while (EdgeOpen) { if ((Get-Date) -gt $end) { '엣지가 닫히지 않아 그만둠'; exit 1 }; Start-Sleep 2 }
EdgeProcs | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep 3

# 주소(앞부분) → 보일 이름
$map = [ordered]@{
  'gw.ds-al.com/#/login'                       = '그룹웨어'
  '112.220.81.162:8080/daeshin_clive'          = '대신 클라이브(사내)'
  'www.naver.com'                              = '네이버'
  'smbs.biz/ExRate'                            = '환율(서울외국환)'
  'kebhana.com/cont/mall'                      = '환율(하나은행)'
  'unipass.customs.go.kr'                      = '유니패스(관세청)'
  'on.ksure.or.kr'                             = '무역보험공사'
  'knbank.co.kr'                               = '경남은행'
  'biz.kebhana.com'                            = '하나은행 기업'
  'kiup.ibk.co.kr'                             = '기업은행'
  'ibz.nonghyup.com'                           = '농협 기업'
  'wooribank.com'                              = '우리은행'
  'ebank.koreaexim.go.kr'                      = '수출입은행'
  'msc.com'                                    = 'MSC 선적조회'
  'hmm21.com/company'                          = 'HMM'
  'hmm21.com/e-service'                        = 'HMM 조회'
  'kosmes.or.kr'                               = '중진공'
  'mmebsprodext.mercurymarine.com'             = '머큐리'
  'nonferrous.or.kr'                           = '비철금속협회'
  'acrobat.adobe.com'                          = 'PDF(아크로뱃)'
  'smart-factory.kr'                           = '스마트공장'
  'samili.com'                                 = '삼일 상담'
  'm.blog.naver.com/youngintax05'              = '결산순서(블로그)'
  'hanacard.co.kr'                             = '하나카드 기업'
  'isin.krx.co.kr'                             = 'KRX 표준코드'
  'ulocal.utradehub.or.kr'                     = '구매확인서'
  'sap.allisontransmission.com'                = '앨리슨'
  'taxlaw.nts.go.kr'                           = '국세법령'
  'olta.re.kr'                                 = '지방세법령'
  'gibamoney.or.kr'                            = '경남 육성자금'
  'ezbungae.com'                               = '이지분개'
  'finance.naver.com/marketindex'              = '시장지표(네이버)'
  'hrd.hyundai-rotem.co.kr'                    = '현대로템 교육'
  'aluminum-foil-roll.com'                     = '알루미늄 HS코드'
  'gw.ds-al.com/#/A/ACC1010/ACC1010?'          = '전표(재무실)'
  'gw.ds-al.com/#/A/ACC1010/ACC1010'           = '회계 전표 화면'
  'gw.ds-al.com/#/A/ACF3020'                   = '회계 ACF3020 화면'
  'gw.ds-al.com/#/'                            = '그룹웨어 홈'
  'globalinnoedu.com'                          = '글로벌이노에듀 강의'
  'smbs.biz/Member/Login'                      = '서울외국환 로그인'
  'hotels.naver.com'                           = '호텔시리우스 예약'
}
Copy-Item $f "$f.이름붙이기전_$(Get-Date -f yyyyMMdd_HHmm)" -Force
$j = Get-Content $f -Raw -Encoding UTF8 | ConvertFrom-Json
$used = @{}; $n = 0
foreach ($it in $j.roots.bookmark_bar.children) {
  if ($it.type -ne 'url') { continue }
  $u = [uri]::UnescapeDataString($it.url) -replace '^https?://', ''
  $key = $map.Keys | ? { $u.StartsWith($_) -or ($u -replace '^www\.', '').StartsWith($_) } | Select-Object -First 1
  if (-not $key) { continue }
  $name = $map[$key]
  if ($key -eq 'gw.ds-al.com/#/A/ACC1010/ACC1010?' -and $u -match 'isuDt=\d{4}(\d\d)(\d\d)&isuSq=(\d+)') { $name = "전표 $([int]$Matches[1])/$([int]$Matches[2]) $($Matches[3])번" }
  if ($used[$name]) { $used[$name]++; $name = "$name $($used[$name])" } else { $used[$name] = 1 }
  if ($it.name -ne $name) { "  '$($it.name)' → '$name'"; $it.name = $name; $n++ }
}
$j.PSObject.Properties.Remove('checksum')
[IO.File]::WriteAllText($f, ($j | ConvertTo-Json -Depth 100), (New-Object Text.UTF8Encoding $false))
"이름 바꾼 즐겨찾기: $n개"
Start-Process 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe' '--profile-directory="Profile 1"'
