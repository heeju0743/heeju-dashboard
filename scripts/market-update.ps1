# 시장 기록 자동 수집 (GitHub Actions에서 평일 장 마감 후 실행)
# - 코스피·코스닥 종가와 등락률, 나스닥100 선물(한국 장 마감 15:30 기준), 개인·외국인·기관 순매수(억원)
# - 그날 상한가 · 20% 이상 종목과 대표 테마 (네이버 증권 테마 기준)
# 결과: data/market-auto.json, data/naver-themes.json  (공개 시장 데이터만 담음)
param(
  [int]$Backfill = 0,          # 0이면 가장 최근 거래일만, N이면 최근 N 거래일의 지수·수급을 채움
  [string]$Out = 'data',
  [switch]$RefreshThemes       # 테마 표를 지금 다시 만듦 (기본은 6일마다)
)
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$H = @{ 'User-Agent' = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'; 'Accept' = 'application/json' }
$NAVER = 'https://m.stock.naver.com/api'
$warn = New-Object Collections.Generic.List[string]
$utf8 = New-Object Text.UTF8Encoding $false
if (-not (Test-Path $Out)) { New-Item -ItemType Directory -Force $Out | Out-Null }

function Get-Json([string]$u) {
  for ($i = 1; $i -le 3; $i++) {
    try {
      $r = Invoke-WebRequest -UseBasicParsing -Headers $H -Uri $u -TimeoutSec 30
      return ([Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray()) | ConvertFrom-Json)
    } catch { if ($i -eq 3) { throw "가져오기 실패: $u ($($_.Exception.Message))" }; Start-Sleep -Seconds (2 * $i) }
  }
}
function Signed([string]$s) {
  $s = $s.Trim(); if ($s -eq '') { return '' }
  if ($s -match '^[+-]') { return $s }
  if ($s -match '^0+([.,]0+)?$') { return $s }
  return '+' + $s
}
function Pct([string]$s) { $v = Signed $s; if ($v -eq '') { '' } else { $v + '%' } }
function Fmt2([double]$v) { $v.ToString('#,##0.00', [Globalization.CultureInfo]::InvariantCulture) }
function Read-JsonFile([string]$p) { if (Test-Path $p) { [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8) | ConvertFrom-Json } else { $null } }
function Write-JsonFile([string]$p, $o) { [IO.File]::WriteAllText($p, ($o | ConvertTo-Json -Depth 12 -Compress), $utf8) }
$nowIso = [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ')

# ---------- 기존 결과 불러오기 ----------
$autoPath = Join-Path $Out 'market-auto.json'
$old = Read-JsonFile $autoPath
$days = @{}
if ($old -and $old.days) { foreach ($p in $old.days.PSObject.Properties) { $days[$p.Name] = $p.Value } }

# ---------- 지수 ----------
$n = [Math]::Max(2, $Backfill)
$idx = @{}
foreach ($code in 'KOSPI', 'KOSDAQ') {
  $idx[$code] = @{}
  $page = 1; $got = 0
  while ($got -lt $n -and $page -le 10) {
    $list = @(Get-Json "$NAVER/index/$code/price?pageSize=60&page=$page")
    if (-not $list.Count) { break }
    foreach ($r in $list) { if ($got -lt $n) { $idx[$code][$r.localTradedAt] = $r; $got++ } }
    $page++
  }
}
$dates = @($idx['KOSPI'].Keys | Sort-Object -Descending)
if (-not $dates.Count) { throw '코스피 시세를 가져오지 못했어요.' }
$latest = $dates[0]
if ($Backfill -le 0) { $dates = @($latest) }

# ---------- 나스닥100 선물 (한국 15:30 기준 값, 직전 미국 정규장 마감 대비) ----------
$ndx = @{}
try {
  $range = if ($Backfill -gt 5) { '3mo' } else { '5d' }
  $ch = (Get-Json "https://query1.finance.yahoo.com/v8/finance/chart/NQ%3DF?range=$range&interval=60m").chart.result[0]
  $ts = @($ch.timestamp); $cl = @($ch.indicators.quote[0].close)
  $et = [TimeZoneInfo]::FindSystemTimeZoneById('Eastern Standard Time')
  $bars = for ($i = 0; $i -lt $ts.Count; $i++) {
    if ($null -ne $cl[$i]) {
      $u = [DateTimeOffset]::FromUnixTimeSeconds([long]$ts[$i]).UtcDateTime
      [pscustomobject]@{ t = $u; c = [double]$cl[$i]; etH = [TimeZoneInfo]::ConvertTimeFromUtc($u, $et).Hour }
    }
  }
  foreach ($d in $dates) {
    $target = [DateTime]::SpecifyKind([DateTime]::ParseExact($d, 'yyyy-MM-dd', $null), 'Utc').AddHours(6)   # 15:00 KST 시작 봉
    $now = $bars | Where-Object { $_.t -le $target } | Select-Object -Last 1
    $prev = $bars | Where-Object { $_.t -lt $target.AddHours(-6) -and $_.etH -eq 15 } | Select-Object -Last 1
    if ($now -and $prev -and ($target - $now.t).TotalHours -lt 4) {
      $ndx[$d] = @{ v = (Fmt2 $now.c); c = (Pct ((($now.c / $prev.c) - 1) * 100).ToString('0.00', [Globalization.CultureInfo]::InvariantCulture)) }
    }
  }
} catch { $warn.Add("나스닥 선물: $($_.Exception.Message)") }

# ---------- 지수 · 수급을 날짜별로 ----------
foreach ($d in $dates) {
  $m = [ordered]@{}
  $kp = $idx['KOSPI'][$d]; $kq = $idx['KOSDAQ'][$d]
  if ($kp) { $m.kospi = $kp.closePrice; $m.kospiC = Pct $kp.fluctuationsRatio }
  if ($kq) { $m.kosdaq = $kq.closePrice; $m.kosdaqC = Pct $kq.fluctuationsRatio }
  if ($ndx[$d]) { $m.ndx = $ndx[$d].v; $m.ndxC = $ndx[$d].c }
  foreach ($pair in @(@('KOSPI', 'Kp'), @('KOSDAQ', 'Kd'))) {
    try {
      $t = Get-Json "$NAVER/index/$($pair[0])/trend?bizdate=$($d -replace '-','')"
      if ($t.bizdate -eq ($d -replace '-', '')) {
        $m["sup$($pair[1])Ind"] = Signed $t.personalValue
        $m["sup$($pair[1])For"] = Signed $t.foreignValue
        $m["sup$($pair[1])Ins"] = Signed $t.institutionalValue
      }
    } catch { $warn.Add("수급 $d $($pair[0]): $($_.Exception.Message)") }
    Start-Sleep -Milliseconds 120
  }
  $ex = $days[$d]
  $day = [ordered]@{ date = $d; market = $m }
  if ($ex -and $ex.uh) { $day.uh = $ex.uh }
  if ($ex -and $ex.v) { $day.v = $ex.v }
  $days[$d] = $day
}

# ---------- 네이버 테마 표 (6일마다 새로 만듦) ----------
$themePath = Join-Path $Out 'naver-themes.json'
$tm = Read-JsonFile $themePath
$needThemes = $RefreshThemes -or -not $tm -or ([DateTime]::UtcNow - [DateTime]::Parse($tm.updated).ToUniversalTime()).TotalDays -gt 6
$groups = @()
try {
  $first = Get-Json "$NAVER/stocks/theme?page=1&pageSize=100"
  $groups += $first.groups
  $pages = [Math]::Ceiling($first.totalCount / 100)
  for ($p = 2; $p -le $pages; $p++) { $groups += (Get-Json "$NAVER/stocks/theme?page=$p&pageSize=100").groups }
} catch { $warn.Add("테마 목록: $($_.Exception.Message)") }
$todayRate = @{}; foreach ($g in $groups) { $todayRate[[int]$g.no] = [double]$g.changeRate }

if ($needThemes -and $groups.Count) {
  $themes = New-Object Collections.Generic.List[object]
  $stocks = @{}
  foreach ($g in ($groups | Sort-Object { [int]$_.no })) {
    $ti = $themes.Count
    $themes.Add([ordered]@{ no = [int]$g.no; name = $g.name })
    $p = 1
    do {
      try { $res = Get-Json "$NAVER/stocks/theme/$($g.no)?page=$p&pageSize=100" } catch { $warn.Add("테마 $($g.name): $($_.Exception.Message)"); break }
      foreach ($s in @($res.stocks)) {
        if (-not $stocks.ContainsKey($s.itemCode)) { $stocks[$s.itemCode] = [ordered]@{ n = $s.stockName; t = New-Object Collections.Generic.List[int] } }
        if (-not $stocks[$s.itemCode].t.Contains($ti)) { $stocks[$s.itemCode].t.Add($ti) }
      }
      $p++
      Start-Sleep -Milliseconds 150
    } while (@($res.stocks).Count -eq 100 -and $p -le 10)
  }
  $tm = [ordered]@{ updated = $nowIso; themes = $themes; stocks = $stocks }
  Write-JsonFile $themePath $tm
  $tm = Read-JsonFile $themePath
}

# ---------- 오늘의 상한가 · 20% 이상 ----------
try {
  $uh = New-Object Collections.Generic.List[object]
  foreach ($mk in 'KOSPI', 'KOSDAQ') {
    for ($p = 1; $p -le 5; $p++) {
      $res = Get-Json "$NAVER/stocks/up/$mk`?page=$p&pageSize=100"
      $list = @($res.stocks); $stop = $false
      foreach ($s in $list) {
        $r = [double]$s.fluctuationsRatio
        if ($r -lt 20) { $stop = $true; break }
        if ($s.stockEndType -ne 'stock') { continue }
        if (([string]$s.localTradedAt).Substring(0, 10) -ne $latest) { continue }
        $isUpper = $s.compareToPreviousPrice.name -eq 'UPPER_LIMIT'
        $uh.Add([ordered]@{
          name = $s.stockName; code = $s.itemCode; type = $(if ($isUpper) { '상한가' } else { '20%이상' })
          theme = ''; change = (Pct $s.fluctuationsRatio); price = $s.closePrice
          vol = (([string]$s.accumulatedTradingValueKrwHangeul) -replace '원$', ''); r = $r
        })
      }
      if ($stop -or $list.Count -lt 100) { break }
    }
  }
  # 대표 테마: 그날 상한가 · 20% 이상 종목과 가장 많이 겹치는 테마 (같으면 그날 많이 오른 테마)
  if ($tm -and $uh.Count) {
    $cnt = @{}
    foreach ($s in $uh) { $e = $tm.stocks.($s.code); if ($e) { foreach ($t in $e.t) { $cnt[[int]$t] = 1 + [int]$cnt[[int]$t] } } }
    foreach ($s in $uh) {
      $e = $tm.stocks.($s.code)
      if ($e -and @($e.t).Count) {
        $best = @($e.t) | Sort-Object @{ Expression = { $cnt[[int]$_] }; Descending = $true }, @{ Expression = { $todayRate[[int]$tm.themes[[int]$_].no] }; Descending = $true } | Select-Object -First 1
        $s.theme = $tm.themes[[int]$best].name
      }
    }
  }
  $sorted = @($uh | Sort-Object @{ Expression = { if ($_.type -eq '상한가') { 0 } else { 1 } } }, @{ Expression = { $_.r }; Descending = $true } | ForEach-Object { $_.Remove('r'); $_ })
  $day = $days[$latest]
  $day.uh = $sorted
} catch { $warn.Add("상한가 목록: $($_.Exception.Message)") }

# ---------- 바뀐 날만 v(버전) 갱신, 최근 250일만 보관 ----------
$outDays = [ordered]@{}
foreach ($d in ($days.Keys | Sort-Object -Descending | Select-Object -First 250 | Sort-Object)) {
  $day = $days[$d]
  if ($day -is [Collections.IDictionary]) {
    $prev = if ($old -and $old.days) { $old.days.$d } else { $null }
    $newSig = (@{ m = $day.market; u = $day.uh } | ConvertTo-Json -Depth 8 -Compress)
    $oldSig = if ($prev) { (@{ m = $prev.market; u = $prev.uh } | ConvertTo-Json -Depth 8 -Compress) } else { '' }
    $day.v = if ($prev -and $prev.v -and $newSig -eq $oldSig) { $prev.v } else { $nowIso }
  }
  $outDays[$d] = $day
}
Write-JsonFile $autoPath ([ordered]@{ updated = $nowIso; latest = $latest; warn = $warn; days = $outDays })
"최근 거래일 $latest · 날짜 $($outDays.Count)개 · 오늘 상한가/20% $(@($days[$latest].uh).Count)개 · 경고 $($warn.Count)개"
$warn | ForEach-Object { "경고: $_" }
