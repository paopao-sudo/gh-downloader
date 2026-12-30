#///////////////////////////////////////////////////////////////////////////////////
#// Copyright (C) 2026 Liml                                                       //
#///////////////////////////////////////////////////////////////////////////////////
#requires -Version 5.1
<#
  GitHub Release 加速下载助手（Windows PowerShell 5.1 + WinForms，无第三方依赖）
  输入 GitHub 项目根链接（如 https://github.com/Niko1221/Strata），自动索引最新 Release，
  列出全部可下载文件；对 proxies.json 中的代理测速，按勾选代理多线程分段续传下载。
  目录约定：
    <本目录>\gh-downloader.ps1       主程序（GUI + Worker）
    <本目录>\gh-downloader.vbs       无窗口启动器
    <本目录>\proxies.json            独立代理源配置（可增删）
    <本目录>\gh-downloader.json      界面状态与自定义代理
#>
[CmdletBinding()]
param(
  [switch]$Worker,
  [string]$RequestFile,
  [string]$ProgressFile
)

$ErrorActionPreference = 'Stop'
$script:Utf8 = New-Object System.Text.UTF8Encoding($false)
$script:ScriptPath = $PSCommandPath
$script:ScriptDir = Split-Path -Parent $PSCommandPath
$script:ProxiesPath = Join-Path $script:ScriptDir 'proxies.json'
$script:StatePath = Join-Path $script:ScriptDir 'gh-downloader.json'
$script:UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
$script:ProbeBytes = 2 * 1024 * 1024
$script:SpeedTestMaxSec = 50
$script:ResolveTimeoutSec = 50
$script:CurrentTag = ''

try {
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 -bor [Net.SecurityProtocolType]::Tls11 -bor [Net.SecurityProtocolType]::Tls
  [Net.ServicePointManager]::DefaultConnectionLimit = 128
  [Net.ServicePointManager]::Expect100Continue = $false
} catch { }

# ---------------------------------------------------------------------------
# 通用工具
# ---------------------------------------------------------------------------
function Get-Field {
  param($Obj, [string]$Name, $Default = $null)
  if ($null -eq $Obj) { return $Default }
  $p = $Obj.PSObject.Properties[$Name]
  if ($null -eq $p) { return $Default }
  if ($null -eq $p.Value) { return $Default }
  return $p.Value
}

function Get-JsonFromFile {
  param([string]$Path)
  if (-not (Test-Path -LiteralPath $Path)) { return $null }
  try { return (Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json) } catch { return $null }
}

function Get-JsonFromText {
  param([string]$Text)
  if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
  $s = $Text.Trim()
  if ($s.StartsWith('[')) {
    $a = $s.IndexOf('['); $b = $s.LastIndexOf(']')
    if ($a -ge 0 -and $b -gt $a) { $s = $s.Substring($a, $b - $a + 1) }
  } else {
    $i = $s.IndexOf('{'); $j = $s.LastIndexOf('}')
    if ($i -ge 0 -and $j -gt $i) { $s = $s.Substring($i, $j - $i + 1) }
  }
  try { return ($s | ConvertFrom-Json) } catch { return $null }
}

function Format-SizeText {
  param([double]$Bytes)
  if ($Bytes -le 0) { return '0 B' }
  if ($Bytes -ge 1GB) { return ('{0:N2} GB' -f ($Bytes / 1GB)) }
  if ($Bytes -ge 1MB) { return ('{0:N1} MB' -f ($Bytes / 1MB)) }
  if ($Bytes -ge 1KB) { return ('{0:N0} KB' -f ($Bytes / 1KB)) }
  return ('{0:N0} B' -f $Bytes)
}

function Format-SpeedUi {
  param([double]$BytesPerSecond)
  if ($BytesPerSecond -le 0) { return '—' }
  if ($BytesPerSecond -ge 1MB) { return ('{0:N2} MB/s' -f ($BytesPerSecond / 1MB)) }
  if ($BytesPerSecond -ge 1KB) { return ('{0:N0} KB/s' -f ($BytesPerSecond / 1KB)) }
  return ('{0:N0} B/s' -f $BytesPerSecond)
}

# 下载状态栏统一格式：已下载数据量(下载速度)，如 12.3 MB(1.50 MB/s)
function Format-FileProgressText {
  param([double]$Bytes, [double]$BytesPerSecond)
  return ('{0}({1})' -f (Format-SizeText $Bytes), (Format-SpeedUi $BytesPerSecond))
}

function Format-EtaUi {
  param([double]$Seconds)
  if ($Seconds -lt 0 -or $Seconds -gt 86400) { return '—' }
  if ($Seconds -ge 3600) { return ('{0} 小时 {1} 分' -f [int][Math]::Floor($Seconds / 3600), [int][Math]::Floor(($Seconds % 3600) / 60)) }
  if ($Seconds -ge 60) { return ('{0} 分 {1} 秒' -f [int][Math]::Floor($Seconds / 60), [int]($Seconds % 60)) }
  return ('{0} 秒' -f [int]$Seconds)
}

# 代理前缀 + 原始 GitHub URL；前缀为空表示直连
function Build-ProxyUrl {
  param([string]$Prefix, [string]$Url)
  $p = ([string]$Prefix).Trim()
  if (-not $p) { return $Url }
  return ($p.TrimEnd('/') + '/' + $Url.TrimStart('/'))
}

function Get-Sha256FromFile {
  param([string]$Path)
  $h = [System.Security.Cryptography.SHA256]::Create()
  try {
    $fs = [IO.File]::OpenRead($Path)
    try {
      $buf = New-Object byte[] (8 * 1024 * 1024)
      while (($n = $fs.Read($buf, 0, $buf.Length)) -gt 0) { $h.TransformBlock($buf, 0, $n, $null, 0) | Out-Null }
      $h.TransformFinalBlock((New-Object byte[] 0), 0, 0) | Out-Null
      return ([BitConverter]::ToString($h.Hash) -replace '-', '').ToLower()
    } finally { $fs.Dispose() }
  } finally { $h.Dispose() }
}

# 校验大小未知的源码归档（zip / tar.gz）是否真实完整，避免中断残留文件被误判为“下载完成”
function Test-CompletedArchive {
  param([string]$Path, [string]$Name)
  if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $false }
  $len = (Get-Item -LiteralPath $Path).Length
  if ($len -lt 64) { return $false }
  $fs = $null
  try {
    $fs = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    $head = New-Object byte[] 4
    [void]$fs.Read($head, 0, 4)
    if ($Name -match '(?i)\.(tar\.gz|tag\.gz|tgz)$') {
      if ($head[0] -ne 0x1F -or $head[1] -ne 0x8B -or $head[2] -ne 0x08) { return $false }
      # 完整解压到末尾以验证 gzip 数据流与尾部 CRC/ISIZE 未截断（不占大量内存）
      [void]$fs.Seek(0, [IO.SeekOrigin]::Begin)
      $gz = New-Object IO.Compression.GZipStream($fs, [IO.Compression.CompressionMode]::Decompress, $true)
      try {
        $buf = New-Object byte[] 65536
        while ($gz.Read($buf, 0, $buf.Length) -gt 0) { }
        return $true
      } catch { return $false } finally { $gz.Dispose() }
    }
    if ($head[0] -ne 0x50 -or $head[1] -ne 0x4B) { return $false }
    $tailLen = [int][Math]::Min(65557, $len)
    [void]$fs.Seek(-$tailLen, [IO.SeekOrigin]::End)
    $tail = New-Object byte[] $tailLen
    [void]$fs.Read($tail, 0, $tailLen)
    for ($i = $tailLen - 22; $i -ge 0; $i--) {
      if ($tail[$i] -eq 0x50 -and $tail[$i+1] -eq 0x4B -and $tail[$i+2] -eq 0x05 -and $tail[$i+3] -eq 0x06) { return $true }
    }
    return $false
  } catch { return $false } finally { if ($fs) { $fs.Dispose() } }
}

# 组装下载事件状态主键（按版本 + 文件条目隔离，避免不同版本 Source code 共用状态）
function Get-FileStateKey {
  param([string]$Tag, [string]$Name)
  if (-not $Tag) { $Tag = $script:CurrentTag }
  return "$Tag|$Name"
}

# 经代理依次尝试 GET，返回字节数组或 $null
function Invoke-GithubGetBytes {
  param([string[]]$Prefixes, [string]$Url, [int]$TimeoutMs = 20000, [string]$Range = '', [string]$Accept = '')
  $last = ''
  foreach ($p in $Prefixes) {
    $full = Build-ProxyUrl $p $Url
    try {
      $req = [Net.HttpWebRequest]::Create($full)
      $req.Method = 'GET'
      $req.Timeout = $TimeoutMs
      $req.ReadWriteTimeout = $TimeoutMs
      $req.AllowAutoRedirect = $true
      $req.UserAgent = $script:UA
      $req.Headers['Accept-Encoding'] = 'identity'
      if ($Accept) { $req.Accept = $Accept }
      if ($Range) { $req.AddRange($Range) }
      $resp = $req.GetResponse()
      try {
        $status = [int]$resp.StatusCode
        if ($status -lt 200 -or $status -ge 300) { throw "HTTP $status" }
        $ms = New-Object IO.MemoryStream
        $resp.GetResponseStream().CopyTo($ms)
        return ,@($ms.ToArray(), $p, $status)
      } finally { $resp.Close() }
    } catch {
      $last = "$(if ($p) { $p } else { '直连' }): $($_.Exception.Message)"
    }
  }
  if ($last) { throw $last }
  return $null
}

# RunspacePool 内执行的测速脚本（自包含：先判断连通性，不通则跳过测速；整体受剩余时间预算约束）
$script:SpeedWorkerScript = @'
param($ProxyInfo, $ProbeUrl, $ProbeBytes, $BudgetMs)
try {
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 -bor [Net.SecurityProtocolType]::Tls11 -bor [Net.SecurityProtocolType]::Tls
  [Net.ServicePointManager]::DefaultConnectionLimit = 128
  [Net.ServicePointManager]::Expect100Continue = $false
  $prefix = [string]$ProxyInfo.url
  $name = [string]$ProxyInfo.name
  $deadlineTicks = [DateTime]::UtcNow.AddMilliseconds([double]$BudgetMs).Ticks
  $totalSw = [Diagnostics.Stopwatch]::StartNew()

  # 第一步：连通性检查（直连无需检查）。返回任意 HTTP 状态码即说明代理服务器可达（含 301/302/403/404）。
  if ($prefix) {
    $connOk = $false
    $connErr = ''
    try {
      $baseUri = [Uri]$prefix
      $cReq = [Net.HttpWebRequest]::Create($baseUri.GetLeftPart([UriPartial]::Authority) + '/')
      $cReq.Method = 'GET'
      $cReq.Timeout = 4000
      $cReq.ReadWriteTimeout = 4000
      $cReq.AllowAutoRedirect = $false
      $cReq.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
      $cResp = $cReq.GetResponse()
      $cResp.Close()
      $connOk = $true
    } catch [System.Net.WebException] {
      if ($_.Exception.Response) { try { $_.Exception.Response.Close() } catch {}; $connOk = $true }
      else { $connErr = [string]$_.Exception.Status }
    } catch { $connErr = $_.Exception.Message }
    if (-not $connOk) {
      return [pscustomobject]@{ name = $name; url = $prefix; connOk = $false; skipped = $true; ok = $false; speed = 0.0; latencyMs = -1; status = '无法连接(已跳过)'; err = $connErr }
    }
  }

  # 第二步：下载测速（严格限制在剩余时间预算内，单次读阻塞由 BeginRead 超时兜底）
  $remainMs = [int](($deadlineTicks - [DateTime]::UtcNow.Ticks) / 10000)
  if ($remainMs -lt 800) {
    return [pscustomobject]@{ name = $name; url = $prefix; connOk = $true; skipped = $true; ok = $false; speed = 0.0; latencyMs = -1; status = '测速超时'; err = '超出测速时间预算' }
  }
  $perTimeout = [Math]::Max(1500, [Math]::Min(6000, $remainMs))
  $full = if ($prefix) { $prefix.TrimEnd('/') + '/' + $ProbeUrl.TrimStart('/') } else { $ProbeUrl }
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $req = [Net.HttpWebRequest]::Create($full)
  $req.Method = 'GET'
  $req.Timeout = $perTimeout
  $req.ReadWriteTimeout = $perTimeout
  $req.AllowAutoRedirect = $true
  $req.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
  $req.Headers['Accept-Encoding'] = 'identity'
  $req.AddRange(0, ([int64]$ProbeBytes - 1))
  $resp = $req.GetResponse()
  $latency = [int]$sw.ElapsedMilliseconds
  try {
    $status = [int]$resp.StatusCode
    if ($status -ne 200 -and $status -ne 206) { throw "HTTP $status" }
    $buf = New-Object byte[] $ProbeBytes
    $stream = $resp.GetResponseStream()
    $total = 0
    while ($total -lt $ProbeBytes) {
      $leftMs = [int](($deadlineTicks - [DateTime]::UtcNow.Ticks) / 10000)
      if ($leftMs -le 50) { break }
      $ar = $stream.BeginRead($buf, $total, [Math]::Min($ProbeBytes - $total, 262144), $null, $null)
      if (-not $ar.AsyncWaitHandle.WaitOne([Math]::Min($leftMs, $perTimeout))) {
        try { $stream.Close() } catch {}
        break
      }
      $n = $stream.EndRead($ar)
      if ($n -le 0) { break }
      $total += $n
    }
    $stream.Dispose()
    $sw.Stop()
    if ($total -lt [Math]::Min(65536, $ProbeBytes)) { throw "数据不足或读取超时 ($total B)" }
    $speed = ($total / 1MB) / [Math]::Max($sw.Elapsed.TotalSeconds, 0.001)
    [pscustomobject]@{ name = $name; url = $prefix; connOk = $true; skipped = $false; ok = $true; speed = [double]$speed; latencyMs = $latency; status = "OK ($status)"; err = '' }
  } finally { $resp.Close() }
} catch {
  [pscustomobject]@{ name = [string]$ProxyInfo.name; url = [string]$ProxyInfo.url; connOk = $true; skipped = $false; ok = $false; speed = 0.0; latencyMs = -1; status = '测速失败'; err = $_.Exception.Message }
}
'@

# RunspacePool 内执行的分片下载脚本（自包含：实时高速链接表 + 分片限速监测 + 自动切换高速链接）
$script:ChunkWorkerScript = @'
param($ProxyJson, $FastProxyJson, $Url, $Target, $ChunkBytes, $Size, $Chunks, $Retries, $ProgPath, $FastLinksPath)
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 -bor [Net.SecurityProtocolType]::Tls11
[Net.ServicePointManager]::DefaultConnectionLimit = 128
[Net.ServicePointManager]::Expect100Continue = $false
$parsed = ConvertFrom-Json -InputObject $ProxyJson
[object[]]$proxies = if ($parsed -is [array]) { $parsed } elseif ($null -ne $parsed) { @($parsed) } else { @() }
if ($proxies.Count -eq 0) { throw '没有可用的勾选代理' }
$parsedFast = ConvertFrom-Json -InputObject $FastProxyJson
[object[]]$fast = if ($parsedFast -is [array]) { $parsedFast } elseif ($null -ne $parsedFast) { @($parsedFast) } else { @() }
if ($fast.Count -eq 0) { $fast = @($proxies | ForEach-Object { [pscustomobject]@{ name = [string]$_.name; url = [string]$_.url; speed = 0.0 } }) }
$fs = [IO.File]::Open($Target, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::ReadWrite)
$enc = New-Object System.Text.UTF8Encoding($false)
# 分片最低期望吞吐约 0.4 MB/s：按分片大小动态计算软上限（6~30 秒），并设 3 秒早期慢速探测
$softSec = [Math]::Max(6.0, [Math]::Min(30.0, 2.5 + ([double]$ChunkBytes / 1MB) / 0.4))
$observed = @{}

function Write-ProgLine {
  param([string]$Line)
  for ($w = 0; $w -lt 20; $w++) {
    try { [IO.File]::AppendAllText($ProgPath, $Line + "`n", $enc); return } catch { Start-Sleep -Milliseconds 40 }
  }
}
function Get-ProxySpeed {
  param($P)
  $v = $P.PSObject.Properties['speed']
  if ($v -and $null -ne $v.Value) { return [double]$v.Value }
  return 0.0
}
function Normalize-Url { param([string]$U) ([string]$U).TrimEnd('/').ToLower() }
# 读取主线程实时维护的高速链接表（按下载过程中的真实吞吐动态排序，250ms 内复用结果减少文件读取）
$lastLinksRead = [Diagnostics.Stopwatch]::StartNew()
[object[]]$cachedRanked = @()
function Get-RankedLinks {
  if ($cachedRanked.Count -gt 0 -and $lastLinksRead.ElapsedMilliseconds -lt 250) { return $cachedRanked }
  $map = @{}
  foreach ($p in @($fast + $proxies)) {
    $k = Normalize-Url ([string]$p.url)
    if ($k -and -not $map.ContainsKey($k)) {
      $map[$k] = [pscustomobject]@{ P = $p; Sp = Get-ProxySpeed $p }
    }
  }
  if ($FastLinksPath -and (Test-Path -LiteralPath $FastLinksPath)) {
    try {
      $dynRaw = [IO.File]::ReadAllText($FastLinksPath, $enc)
      $dyn = ConvertFrom-Json -InputObject $dynRaw
      [object[]]$dynArr = if ($dyn -is [array]) { $dyn } elseif ($null -ne $dyn) { @($dyn) } else { @() }
      foreach ($d in $dynArr) {
        $k = Normalize-Url ([string]$d.url)
        if (-not $k) { continue }
        $sp = [double](Get-ProxySpeed $d)
        if ($map.ContainsKey($k)) { $map[$k].Sp = $sp }
        else { $map[$k] = [pscustomobject]@{ P = $d; Sp = $sp } }
      }
    } catch { }
  }
  $cachedRanked = @($map.Values | Sort-Object @{ Expression = { -$_.Sp } } | ForEach-Object { $_.P })
  $lastLinksRead.Restart()
  return $cachedRanked
}
function Select-FastProxy {
  param($Idx, [int]$Attempt, [string]$SkipUrl, [object[]]$Ranked)
  $skipKey = if ($SkipUrl) { Normalize-Url $SkipUrl } else { '' }
  $cands = @()
  $seen = @{}
  foreach ($p in @($Ranked + $proxies)) {
    $u = Normalize-Url ([string]$p.url)
    if (-not $u -or $u -eq $skipKey -or $seen.ContainsKey($u)) { continue }
    $seen[$u] = $true
    $sp = if ($observed.ContainsKey($u)) { [double]$observed[$u] } else { Get-ProxySpeed $p }
    $cands += [pscustomobject]@{ P = $p; Sp = $sp }
  }
  if ($cands.Count -eq 0) { return $proxies[($Idx + $Attempt) % $proxies.Count] }
  $best = $cands | Sort-Object @{ Expression = { -$_.Sp } } | Select-Object -First 1
  return $best.P
}
try {
  $maxAttempts = [Math]::Max([int]$Retries, 4)
  foreach ($idx in $Chunks) {
    $s = [int64]$idx * [int64]$ChunkBytes
    $e = [Math]::Min($s + [int64]$ChunkBytes, [int64]$Size) - 1
    $want = [int]($e - $s + 1)
    $ok = $false
    $used = ''
    $lastErr = ''
    $skipUrl = ''
    for ($attempt = 0; $attempt -lt $maxAttempts; $attempt++) {
      # 每一次尝试（含首试）都优先使用实时记录的最高速链接，避免退回加权列表中的慢代理
      $p = Select-FastProxy $idx $attempt $skipUrl (Get-RankedLinks)
      $prefix = [string]$p.url
      $pKey = Normalize-Url $prefix
      $pName = [string]$p.name
      $full = if ($prefix) { $prefix.TrimEnd('/') + '/' + $Url.TrimStart('/') } else { $Url }
      $swChunk = [Diagnostics.Stopwatch]::StartNew()
      $tooSlow = $false
      $readBytes = [int64]0
      try {
        $req = [Net.HttpWebRequest]::Create($full)
        $req.Method = 'GET'
        $req.Timeout = 12000
        $req.ReadWriteTimeout = [int]([Math]::Min(15000, $softSec * 1000))
        $req.AllowAutoRedirect = $true
        $req.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        $req.Headers['Accept-Encoding'] = 'identity'
        $req.AddRange($s, $e)
        $resp = $req.GetResponse()
        try {
          $status = [int]$resp.StatusCode
          if ($status -ne 200 -and $status -ne 206) { throw "HTTP $status" }
          $ms = New-Object IO.MemoryStream
          $stream = $resp.GetResponseStream()
          $buf = New-Object byte[] 131072
          try {
            while (($n = $stream.Read($buf, 0, $buf.Length)) -gt 0) {
              $ms.Write($buf, 0, $n)
              $readBytes += $n
              $el = $swChunk.Elapsed.TotalSeconds
              if ($el -ge 3.0 -and (($readBytes / 1MB) / $el) -lt 0.25) { $tooSlow = $true; break }
              if ($el -gt $softSec) { $tooSlow = $true; break }
            }
          } finally { try { $stream.Dispose() } catch {} }
          if ($tooSlow) {
            $ms.Dispose()
            $mbps = ($readBytes / 1MB) / [Math]::Max($swChunk.Elapsed.TotalSeconds, 0.01)
            $observed[$pKey] = [Math]::Max($mbps * 0.5, 0.01)
            $msg = "分片过慢(实测 $([Math]::Round($mbps,2)) MB/s)，切换已记录的高速链接"
            $lastErr = "$pName`: $msg"
            $skipUrl = $prefix
            Write-ProgLine ("SLOW|$idx|$prefix|$pName|$([Math]::Round($mbps, 4))")
            Write-ProgLine ("$idx|0|$lastErr|SWITCH")
            continue
          }
          $data = $ms.ToArray()
          $ms.Dispose()
          if ($data.Length -ne $want) { throw "分片长度不足 $($data.Length) != $want" }
          $fs.Seek($s, [IO.SeekOrigin]::Begin)
          $fs.Write($data, 0, $data.Length)
          $fs.Flush()
          $mbps = ($want / 1MB) / [Math]::Max($swChunk.Elapsed.TotalSeconds, 0.01)
          $observed[$pKey] = $mbps
          Write-ProgLine ("SPEED|$idx|$prefix|$pName|$([Math]::Round($mbps, 4))")
          $ok = $true
          $used = $pName
          break
        } finally { $resp.Close() }
      } catch {
        $lastErr = "$pName`: $($_.Exception.Message)"
        $skipUrl = $prefix
        $observed[$pKey] = 0.01
        Write-ProgLine ("SLOW|$idx|$prefix|$pName|0")
        if ($_.Exception.Message -match '429|403|503') {
          Start-Sleep -Milliseconds ([Math]::Min(5000, 1200 + $attempt * 400))
        }
      }
    }
    if ($ok) { Write-ProgLine ("$idx|$want|$used|OK") }
    else { Write-ProgLine ("$idx|0|$lastErr|FAIL") }
  }
} finally { $fs.Dispose() }
'@

# RunspacePool 内执行的未知大小文件流式下载脚本（Source code zip/tar.gz；支持过慢自动切换高速代理）
$script:StreamWorkerScript = @'
param($ProxyJson, $FastProxyJson, $Url, $UrlsJson, $Target, $Retries, $ProgPath)
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 -bor [Net.SecurityProtocolType]::Tls11
[Net.ServicePointManager]::DefaultConnectionLimit = 128
[Net.ServicePointManager]::Expect100Continue = $false
$parsed = ConvertFrom-Json -InputObject $ProxyJson
[object[]]$proxies = if ($parsed -is [array]) { $parsed } elseif ($null -ne $parsed) { @($parsed) } else { @() }
$parsedFast = ConvertFrom-Json -InputObject $FastProxyJson
[object[]]$fast = if ($parsedFast -is [array]) { $parsedFast } elseif ($null -ne $parsedFast) { @($parsedFast) } else { @() }
if ($proxies.Count -eq 0) { throw '没有可用的勾选代理' }
$parsedUrls = ConvertFrom-Json -InputObject $UrlsJson
$urls = if ($parsedUrls -is [array]) { @($parsedUrls) } elseif ($null -ne $parsedUrls) { @($parsedUrls) } else { @() }
if ($urls -notcontains $Url) { $urls = @($Url) + $urls }
$enc = New-Object System.Text.UTF8Encoding($false)
# 未知大小文件可能较大：按平均吞吐判断过慢（8 秒宽限后平均低于 0.15 MB/s 即切换），总时长上限 120 秒
$graceSec = 8.0
$softSec = 120.0
$minAvgBps = 0.15
function Write-ProgLine {
  param([string]$Line)
  for ($w = 0; $w -lt 20; $w++) {
    try { [IO.File]::AppendAllText($ProgPath, $Line + "`n", $enc); return } catch { Start-Sleep -Milliseconds 40 }
  }
}
function Get-ProxySpeed {
  param($P)
  $v = $P.PSObject.Properties['speed']
  if ($v -and $null -ne $v.Value) { return [double]$v.Value }
  return 0.0
}
# 只保留优选高速代理（已剔除低速/失效代理并按实测速度降序）；快捷列表为空时回退到勾选代理
[object[]]$order = @(); $seenOrder = @{}
foreach ($x in ($fast + $proxies)) {
  $u = ([string]$x.url).TrimEnd('/').ToLower()
  if (-not $u -or $seenOrder.ContainsKey($u)) { continue }
  $seenOrder[$u] = $true
  $order += $x
}
if ($order.Count -eq 0) { throw '没有可用的勾选代理' }
$maxAttempts = [Math]::Min([Math]::Max([int]$Retries, 4), 6)
$ok = $false
$lastErr = ''
$firstAttemptForUrl = $true
foreach ($cand in $urls) {
  $skipUrl = ''
  $firstAttemptForUrl = $true
  for ($attempt = 0; $attempt -lt $maxAttempts; $attempt++) {
    # 未知大小文件严格按实测速度从高到低单连接直下（不分片、不续传），过慢/失败即切下一高速代理
    $p = $null
    if ($firstAttemptForUrl -and (Get-ProxySpeed $order[0]) -gt 0) {
      $p = $order[0]
    } else {
      foreach ($x in $order) {
        if (([string]$x.url).TrimEnd('/').ToLower() -ne $skipUrl) { $p = $x; break }
      }
      if ($null -eq $p) { $p = $order[$attempt % $order.Count] }
    }
    $firstAttemptForUrl = $false
    $skipUrl = ([string]$p.url).TrimEnd('/').ToLower()
    $prefix = [string]$p.url
    Write-ProgLine ("0|0|$([string]$p.name)（$([Math]::Round((Get-ProxySpeed $p), 2)) MB/s）|SELECT")
    $full = if ($prefix) { $prefix.TrimEnd('/') + '/' + $cand.TrimStart('/') } else { $cand }
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $tooSlow = $false
    try {
      $req = [Net.HttpWebRequest]::Create($full)
      $req.Method = 'GET'
      $req.Timeout = 12000
      $req.ReadWriteTimeout = 12000
      $req.AllowAutoRedirect = $true
      $req.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
      $req.Headers['Accept-Encoding'] = 'identity'
      $resp = $req.GetResponse()
      try {
        $status = [int]$resp.StatusCode
        if ($status -lt 200 -or $status -ge 300) { throw "HTTP $status" }
        $stream = $resp.GetResponseStream()
        $fs = [IO.File]::Open($Target, [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::ReadWrite)
        $buf = New-Object byte[] 131072
        $total = [int64]0
        $lastProg = [Diagnostics.Stopwatch]::StartNew()
        try {
          while (($n = $stream.Read($buf, 0, $buf.Length)) -gt 0) {
            $fs.Write($buf, 0, $n)
            $total += $n
            $el = $sw.Elapsed.TotalSeconds
            if ($lastProg.Elapsed.TotalSeconds -ge 1.0) {
              $avg = ($total / 1MB) / [Math]::Max($el, 0.01)
              Write-ProgLine ("0|$total|$([string]$p.name)|PROG|$([Math]::Round($avg, 4))")
              $lastProg.Restart()
            }
            if ($el -gt $softSec) { $tooSlow = $true; break }
            if ($el -gt $graceSec -and (($total / 1MB) / $el) -lt $minAvgBps) { $tooSlow = $true; break }
          }
        } finally { $fs.Dispose(); try { $stream.Dispose() } catch {} }
        if ($tooSlow -or $total -le 0) {
          $avg = if ($sw.Elapsed.TotalSeconds -gt 0) { ($total / 1MB) / $sw.Elapsed.TotalSeconds } else { 0 }
          $msg = if ($tooSlow) { "流式下载过慢(平均 ${avg:N2} MB/s)，切换高速代理" } else { '返回内容为空' }
          $lastErr = "$([string]$p.name): $msg"
          $skipUrl = ([string]$p.url).TrimEnd('/').ToLower()
          Write-ProgLine ("0|0|$lastErr|SWITCH")
          continue
        }
        Write-ProgLine ("0|$total|$([string]$p.name)|OK")
        $ok = $true
        break
      } finally { $resp.Close() }
    } catch {
      $lastErr = "$([string]$p.name): $($_.Exception.Message)"
      $skipUrl = ([string]$p.url).TrimEnd('/').ToLower()
      if ($_.Exception.Message -match '429|403|503') { Start-Sleep -Milliseconds 1200 }
    }
  }
  if ($ok) { break }
  Write-ProgLine ("0|0|切换备用地址：$cand|ALT")
}
if (-not $ok) { Write-ProgLine ("0|0|$lastErr|FAIL") }
'@

# ---------------------------------------------------------------------------
# Worker 模式
# ---------------------------------------------------------------------------
if ($Worker) {
  $script:ProgressFile = $ProgressFile
  $script:LogFile = ''
  $script:Stage = '准备'

  function Emit-Event {
    param([string]$Type, $Fields)
    $obj = [ordered]@{ type = $Type }
    if ($Fields) { foreach ($k in $Fields.Keys) { $obj[$k] = $Fields[$k] } }
    try { [IO.File]::AppendAllText($script:ProgressFile, (($obj | ConvertTo-Json -Depth 12 -Compress) + "`n"), $script:Utf8) } catch { }
  }
  function Emit-Log { param([string]$Text) if ($Text) { Emit-Event 'log' ([ordered]@{ text = $Text }) } }
  function Emit-Progress {
    param([int]$Percent, [string]$Stage, [string]$Message)
    Emit-Event 'progress' ([ordered]@{ percent = $Percent; stage = $Stage; message = $Message })
  }
  function Emit-Result { param($Data) Emit-Event 'result' ([ordered]@{ data = $Data }) }
  function Emit-Failure { param([string]$Message) Emit-Event 'error' ([ordered]@{ message = $Message }) }

  function Get-ApiTryPrefixes {
    param($Proxies, $ExtraProxies = @())
    $enabled = @($Proxies | Where-Object { Get-Field $_ 'enabled' $true })
    $apiOk = @($enabled | Where-Object { (Get-Field $_ 'api' $false) -and [double](Get-Field $_ 'speed' 0) -gt 0 } | Sort-Object { [double](Get-Field $_ 'speed' 0) } -Descending | ForEach-Object { [string](Get-Field $_ 'url' '') })
    $apiUn = @($enabled | Where-Object { (Get-Field $_ 'api' $false) -and [double](Get-Field $_ 'speed' 0) -le 0 } | ForEach-Object { [string](Get-Field $_ 'url' '') })
    $nonApi = @($enabled | Where-Object { -not (Get-Field $_ 'api' $false) } | ForEach-Object { [string](Get-Field $_ 'url' '') })
    $extra = @($ExtraProxies | Where-Object { Get-Field $_ 'api' $false } | ForEach-Object { [string](Get-Field $_ 'url' '') })
    # 第一批：测速正常的 API 代理 + 直连 并发竞速（直连快则直连，直连不可达则由可用代理胜出）
    $firstWave = @()
    foreach ($p in (@($apiOk | Select-Object -First 5) + @('') + @($apiOk | Select-Object -Skip 5 -First 1) + @($apiUn | Select-Object -First 2))) {
      if ($firstWave -notcontains $p) { $firstWave += $p }
    }
    $rest = @()
    foreach ($p in @($apiUn + $nonApi + $extra)) { if ($firstWave -notcontains $p -and $rest -notcontains $p) { $rest += $p } }
    return @($firstWave + $rest)
  }

  # 并发分批竞速获取 URL：同一批内多个代理源同时请求，第一个有效 2xx 响应胜出；失败自动换下一批，严格受 BudgetMs 约束
  function Invoke-GithubGetBytesRace {
    param([string[]]$Prefixes, [string]$Url, [int]$TimeoutMs = 12000, [int]$BudgetMs = 40000, [string]$Accept = '', [int]$BatchSize = 8)
    $list = @()
    foreach ($p in $Prefixes) { if ($list -notcontains $p) { $list += $p } }
    if ($list.Count -eq 0) { $list = @('') }
    $swAll = [Diagnostics.Stopwatch]::StartNew()
    $lastErr = ''
    $scriptBlock = {
      param($Prefix, $Url, $TimeoutMs, $Accept)
      try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 -bor [Net.SecurityProtocolType]::Tls11 -bor [Net.SecurityProtocolType]::Tls
        [Net.ServicePointManager]::DefaultConnectionLimit = 64
        [Net.ServicePointManager]::Expect100Continue = $false
        $full = if ($Prefix) { $Prefix.TrimEnd('/') + '/' + $Url.TrimStart('/') } else { $Url }
        $req = [Net.HttpWebRequest]::Create($full)
        $req.Method = 'GET'
        $req.Timeout = $TimeoutMs
        $req.ReadWriteTimeout = $TimeoutMs
        $req.AllowAutoRedirect = $true
        $req.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        $req.Headers['Accept-Encoding'] = 'identity'
        if ($Accept) { $req.Accept = $Accept }
        $resp = $req.GetResponse()
        try {
          $status = [int]$resp.StatusCode
          if ($status -lt 200 -or $status -ge 300) { throw "HTTP $status" }
          $ms = New-Object IO.MemoryStream
          $resp.GetResponseStream().CopyTo($ms)
          return [pscustomobject]@{ ok = $true; bytes = $ms.ToArray(); prefix = $Prefix; status = $status; err = '' }
        } finally { $resp.Close() }
      } catch {
        return [pscustomobject]@{ ok = $false; bytes = $null; prefix = $Prefix; status = 0; err = $_.Exception.Message }
      }
    }
    $pool = [RunspaceFactory]::CreateRunspacePool(1, 16)
    $pool.Open()
    try {
      $idx = 0
      while ($idx -lt $list.Count -and $swAll.ElapsedMilliseconds -lt ($BudgetMs - 200)) {
        $remMs = [int]($BudgetMs - $swAll.ElapsedMilliseconds)
        if ($remMs -lt 300) { break }
        $take = [Math]::Min($BatchSize, $list.Count - $idx)
        $batch = @()
        for ($i = 0; $i -lt $take; $i++) {
          $p = $list[$idx]; $idx++
          $tMs = [Math]::Max(800, [Math]::Min($TimeoutMs, $remMs))
          $ps = [powershell]::Create(); $ps.RunspacePool = $pool
          [void]$ps.AddScript($scriptBlock).AddArgument($p).AddArgument($Url).AddArgument($tMs).AddArgument($Accept)
          $batch += [pscustomobject]@{ PS = $ps; Async = $ps.BeginInvoke(); Done = $false }
        }
        $swBatch = [Diagnostics.Stopwatch]::StartNew()
        $winner = $null
        while (-not $winner -and $swBatch.ElapsedMilliseconds -lt [Math]::Min($remMs, $TimeoutMs + 1500)) {
          foreach ($j in $batch) {
            if ($j.Done -or -not $j.Async.IsCompleted) { continue }
            $j.Done = $true
            try {
              $r = @($j.PS.EndInvoke($j.Async))[0]
              if ($r -and $r.ok -and $r.bytes -and $r.bytes.Length -gt 0) { $winner = $r; break }
              if ($r) { $lastErr = "$(if ($r.prefix) { $r.prefix } else { '直连' }): $($r.err)" }
            } catch { $lastErr = $_.Exception.Message }
            try { $j.PS.Dispose() } catch { }
          }
          if (-not $winner -and $batch.Count -gt 0) { Start-Sleep -Milliseconds 80 }
          if (@($batch | Where-Object { -not $_.Done }).Count -eq 0) { break }
        }
        # 关键：绝不在主线程同步调用 $ps.Stop()（会阻塞等待卡死的 Socket 线程退出）。
        # 未完成的任务直接放弃引用，由后台自然超时或 Worker 进程退出时统一回收。
        if ($winner) { return $winner }
      }
    } finally {
      try { $pool.BeginClose($null, $null) | Out-Null } catch { }
    }
    throw "所有候选源均未能成功获取（最后错误：$lastErr）"
  }

  # 提取指定 Release 的资产列表与 SHA-256 校验值
  function Get-ReleaseAssetList {
    param($Rel, [string[]]$TryOrder, [int]$ChecksumBudgetMs = 10000, [string]$Owner = '', [string]$Repo = '')
    $tag = [string](Get-Field $Rel 'tag_name' '')
    $assets = @(Get-Field $Rel 'assets' @())
    $shaMap = @{}
    if ($ChecksumBudgetMs -ge 1500) {
      foreach ($a in $assets) {
        $an = [string](Get-Field $a 'name' '')
        if ($an -match '(?i)^sha256sums(\.txt)?$|^checksums(\.txt)?$') {
          try {
            $dl = [string](Get-Field $a 'browser_download_url' '')
            $sumRaw = Invoke-GithubGetBytesRace -Prefixes $TryOrder -Url $dl -TimeoutMs 8000 -BudgetMs $ChecksumBudgetMs -BatchSize 6
            $sumText = [Text.Encoding]::UTF8.GetString($sumRaw.bytes)
            foreach ($line in ($sumText -split "`r?`n")) {
              $sm = [regex]::Match($line, '^\s*([0-9a-fA-F]{64})\s+\*?(.+)$')
              if ($sm.Success) { $shaMap[(Split-Path -Leaf ($sm.Groups[2].Value.Trim()))] = $sm.Groups[1].Value.ToLower() }
            }
            Emit-Log ("校验清单已读取：{0}（{1} 条）" -f $an, $shaMap.Count)
            break
          } catch { Emit-Log ("读取校验清单失败（忽略，不影响下载）：{0}" -f $_.Exception.Message) }
        }
      }
    }
    $list = @()
    foreach ($a in $assets) {
      $name = [string](Get-Field $a 'name' '')
      if (-not $name) { continue }
      $digest = [string](Get-Field $a 'digest' '')
      $sha = if ($shaMap.ContainsKey($name)) { $shaMap[$name] } elseif ($digest -match '(?i)^sha256:([0-9a-f]{64})$') { $Matches[1].ToLower() } else { '' }
      $list += [ordered]@{
        Name = $name
        Tag = $tag
        SaveName = $name
        Size = [int64](Get-Field $a 'size' 0)
        Url = [string](Get-Field $a 'browser_download_url' '')
        Sha256 = $sha
      }
    }
    # 补充 GitHub Release 的 Source code 下载链接（大小未知）
    # 优先使用 github.com/.../archive/refs/tags/...（绝大多数通用代理支持），
    # 备选 codeload.github.com 与官方 zipball_url/tarball_url（api.github.com，仅支持 API 的代理可用）
    # 存盘名按「项目名_版本号_sourceCode.zip / sourceCode.tag.gz」命名
    $srcZip = [string](Get-Field $Rel 'zipball_url' '')
    $srcTar = [string](Get-Field $Rel 'tarball_url' '')
    $safeRepo = ($Repo -replace '[\\/:*?"<>|]', '_')
    $safeTag = ($tag -replace '[\\/:*?"<>|]', '_')
    $saveZip = "${safeRepo}_${safeTag}_sourceCode.zip"
    $saveTar = "${safeRepo}_${safeTag}_sourceCode.tag.gz"
    if ($Owner -and $Repo -and $tag) {
      $zipUrls = @(
        "https://github.com/$Owner/$Repo/archive/refs/tags/$tag.zip",
        "https://codeload.github.com/$Owner/$Repo/zip/refs/tags/$tag"
      )
      $tarUrls = @(
        "https://github.com/$Owner/$Repo/archive/refs/tags/$tag.tar.gz",
        "https://codeload.github.com/$Owner/$Repo/tar.gz/refs/tags/$tag"
      )
      if ($srcZip -and $zipUrls -notcontains $srcZip) { $zipUrls += $srcZip }
      if ($srcTar -and $tarUrls -notcontains $srcTar) { $tarUrls += $srcTar }
      $list += [ordered]@{ Name = 'Source code (zip)'; Tag = $tag; SaveName = $saveZip; Size = [int64]0; Url = $zipUrls[0]; Urls = $zipUrls; Sha256 = '' }
      $list += [ordered]@{ Name = 'Source code (tar.gz)'; Tag = $tag; SaveName = $saveTar; Size = [int64]0; Url = $tarUrls[0]; Urls = $tarUrls; Sha256 = '' }
    } else {
      if ($srcZip) { $list += [ordered]@{ Name = 'Source code (zip)'; Tag = $tag; SaveName = $saveZip; Size = [int64]0; Url = $srcZip; Urls = @($srcZip); Sha256 = '' } }
      if ($srcTar) { $list += [ordered]@{ Name = 'Source code (tar.gz)'; Tag = $tag; SaveName = $saveTar; Size = [int64]0; Url = $srcTar; Urls = @($srcTar); Sha256 = '' } }
    }
    return $list
  }

  function ConvertTo-ReleaseMeta {
    param($Rel, $Owner, $Repo, [bool]$IsLatest = $false)
    return [ordered]@{
      tag = [string](Get-Field $Rel 'tag_name' '')
      name = [string](Get-Field $Rel 'name' '')
      publishedAt = [string](Get-Field $Rel 'published_at' '')
      url = [string](Get-Field $Rel 'html_url' '')
      prerelease = [bool](Get-Field $Rel 'prerelease' $false)
      isLatest = $IsLatest
      assetCount = @((Get-Field $Rel 'assets' @())).Count
      owner = $Owner
      repo = $Repo
    }
  }

  # 通过代理竞速读取项目简介（GitHub 仓库 API），失败返回空串，不影响主流程
  function Get-RepoDescription {
    param($Owner, $Repo, [string[]]$TryOrder, [int]$BudgetMs = 6000)
    if ($BudgetMs -lt 1000) { return '' }
    try {
      $r = Invoke-GithubGetBytesRace -Prefixes $TryOrder -Url "https://api.github.com/repos/$Owner/$Repo" -TimeoutMs 7000 -BudgetMs $BudgetMs -Accept 'application/vnd.github+json' -BatchSize 6
      $meta = Get-JsonFromText ([Text.Encoding]::UTF8.GetString($r.bytes))
      return [string](Get-Field $meta 'description' '')
    } catch { return '' }
  }

  # 解析 GitHub 项目根链接 -> Release 版本列表 + 默认最新版本的资产列表（50s 上限，不可达自动切换可用代理源）
  function Invoke-ResolveWorker {
    param($Req)
    $url = ([string](Get-Field $Req 'projectUrl' '')).Trim().TrimEnd('/')
    if (-not $url) { throw '请填写 GitHub 项目根链接。' }
    $m = [regex]::Match($url, '(?i)^https?://github\.com/([^/]+)/([^/]+?)(?:\.git)?(?:/.*)?$')
    if (-not $m.Success) { throw "无法识别的项目链接：$url（示例：https://github.com/f4exb/sdrangel）" }
    $owner = $m.Groups[1].Value; $repo = $m.Groups[2].Value
    $maxSec = [int](Get-Field $Req 'maxSeconds' $script:ResolveTimeoutSec)
    if ($maxSec -lt 5 -or $maxSec -gt 90) { $maxSec = $script:ResolveTimeoutSec }
    $swAll = [Diagnostics.Stopwatch]::StartNew()
    $apiUrl = "https://api.github.com/repos/$owner/$repo/releases?per_page=30"
    $tryOrder = @(Get-ApiTryPrefixes @(Get-Field $Req 'proxies' @()) @(Get-Field $Req 'extraProxies' @()))

    Emit-Progress 8 '解析' "正在并发尝试可用代理源索引 $owner/$repo（上限 ${maxSec} 秒）…"
    $rels = $null; $text = ''; $srcUsed = ''
    $attempt = 0
    while ($attempt -lt 4 -and ($maxSec * 1000 - $swAll.ElapsedMilliseconds) -gt 8000) {
      $attempt++
      $remMs = [int]($maxSec * 1000 - $swAll.ElapsedMilliseconds)
      # 为校验清单预留约 10 秒，首次目录获取最多占 40 秒预算
      $fetchBudget = [int]([Math]::Min(40000, [Math]::Max(8000, $remMs - 10000)))
      try {
        $raw = Invoke-GithubGetBytesRace -Prefixes $tryOrder -Url $apiUrl -TimeoutMs 12000 -BudgetMs $fetchBudget -Accept 'application/vnd.github+json' -BatchSize 8
        $text = [Text.Encoding]::UTF8.GetString($raw.bytes)
        $cand = @(Get-JsonFromText $text)
        if ($cand.Count -gt 0 -and (Get-Field $cand[0] 'tag_name' '')) {
          $rels = $cand
          $srcUsed = if ($raw.prefix) { [string]$raw.prefix } else { '直连' }
          Emit-Log ("目录解析成功（数据源：{0}，用时 {1:F1}s）" -f $srcUsed, $swAll.Elapsed.TotalSeconds)
          break
        }
        $badP = [string]$raw.prefix
        Emit-Log ("源 {0} 返回内容无效或受限，自动切换其他可用代理源重试…" -f $(if ($badP) { $badP } else { '直连' }))
        $tryOrder = @($tryOrder | Where-Object { $_ -ne $badP })
      } catch {
        Emit-Log ("第 $attempt 轮代理源请求未成功（{0}），自动切换下一批可用代理源…" -f $_.Exception.Message)
        if ($tryOrder.Count -gt 8) { $tryOrder = @($tryOrder | Select-Object -Skip 4) } else { $tryOrder = @($tryOrder | Select-Object -Skip 1) }
      }
    }
    if ($null -eq $rels -or $rels.Count -eq 0 -or -not (Get-Field $rels[0] 'tag_name' '')) {
      throw "解析超时或链接不可达（${maxSec} 秒内未能从可用代理源获取目录）：$text"
    }
    $valid = @($rels | Where-Object { -not [bool](Get-Field $_ 'draft' $false) })
    if ($valid.Count -eq 0) { throw "该项目没有可用的 Release 版本。" }
    # 最新正式版（非 prerelease）优先，其余按发布时间倒序
    $latestStable = @($valid | Where-Object { -not [bool](Get-Field $_ 'prerelease' $false) } | Select-Object -First 1)
    if ($latestStable.Count -gt 0) {
      $orderedRels = @($latestStable[0]) + @($valid | Where-Object { $_.tag_name -ne $latestStable[0].tag_name } | Sort-Object { [string](Get-Field $_ 'published_at' '') } -Descending)
    } else {
      $orderedRels = @($valid | Sort-Object { [string](Get-Field $_ 'published_at' '') } -Descending)
    }
    $relMeta = @()
    for ($i = 0; $i -lt $orderedRels.Count; $i++) {
      $relMeta += (ConvertTo-ReleaseMeta $orderedRels[$i] $owner $repo ($i -eq 0))
    }
    $first = $orderedRels[0]
    $tag = [string](Get-Field $first 'tag_name' '')
    $remainChecksumMs = [int]([Math]::Min(10000, $maxSec * 1000 - $swAll.ElapsedMilliseconds - 1200))
    Emit-Progress 75 '解析' "已获取版本目录，正在整理 $tag 的文件列表…"
    $list = @(Get-ReleaseAssetList $first $tryOrder $remainChecksumMs $owner $repo)
    Emit-Log ("最新版本：{0}，共 {1} 个版本可选，最新版本含 {2} 个文件（总解析用时 {3:F1}s）" -f $tag, $relMeta.Count, $list.Count, $swAll.Elapsed.TotalSeconds)
    # 通过代理竞速读取项目简介（用于历史记录第二列；失败不阻塞 Release 解析）
    $remainMs = [int]($maxSec * 1000 - $swAll.ElapsedMilliseconds - 1500)
    $description = ''
    if ($remainMs -ge 1500) {
      $description = Get-RepoDescription $owner $repo $tryOrder ([int]([Math]::Min(6000, $remainMs)))
    }
    Emit-Progress 100 '解析完成' ("共 {0} 个 Release 版本，默认显示 {1}（{2} 个文件）" -f $relMeta.Count, $tag, $list.Count)
    Emit-Result ([ordered]@{
      owner = $owner
      repo = $repo
      description = $description
      defaultTag = $tag
      releases = $relMeta
      release = $relMeta[0]
      assets = $list
    })
  }

  # 按需加载指定 Release 版本的资产列表（点击左侧版本目录时触发，同样 50s 上限与自动切换代理源）
  function Invoke-ReleaseAssetsWorker {
    param($Req)
    $owner = [string](Get-Field $Req 'owner' '')
    $repo = [string](Get-Field $Req 'repo' '')
    $tag = [string](Get-Field $Req 'tag' '')
    if (-not $owner -or -not $repo -or -not $tag) { throw '缺少版本参数。' }
    $maxSec = [int](Get-Field $Req 'maxSeconds' $script:ResolveTimeoutSec)
    if ($maxSec -lt 5 -or $maxSec -gt 90) { $maxSec = $script:ResolveTimeoutSec }
    $swAll = [Diagnostics.Stopwatch]::StartNew()
    $tryOrder = @(Get-ApiTryPrefixes @(Get-Field $Req 'proxies' @()) @(Get-Field $Req 'extraProxies' @()))
    $apiUrl = "https://api.github.com/repos/$owner/$repo/releases/tags/$([Uri]::EscapeDataString($tag))"
    Emit-Progress 25 '加载版本' "正在通过可用代理源加载 $tag（上限 ${maxSec} 秒）…"
    $fetchBudget = [int]([Math]::Min(40000, [Math]::Max(8000, $maxSec * 1000 - 10000)))
    $raw = Invoke-GithubGetBytesRace -Prefixes $tryOrder -Url $apiUrl -TimeoutMs 12000 -BudgetMs $fetchBudget -Accept 'application/vnd.github+json' -BatchSize 8
    $rel = Get-JsonFromText ([Text.Encoding]::UTF8.GetString($raw.bytes))
    if (-not $rel -or -not (Get-Field $rel 'tag_name' '')) { throw "未能获取版本 $tag 的信息" }
    $remainChecksumMs = [int]([Math]::Min(10000, $maxSec * 1000 - $swAll.ElapsedMilliseconds - 1200))
    $list = @(Get-ReleaseAssetList $rel $tryOrder $remainChecksumMs $owner $repo)
    Emit-Progress 100 '加载完成' ("{0}：共 {1} 个文件" -f $tag, $list.Count)
    Emit-Result ([ordered]@{ tag = $tag; release = (ConvertTo-ReleaseMeta $rel $owner $repo $false); assets = $list })
  }

  # 代理测速（先连通性检查，不通直接跳过；默认最多运行 50 秒）
  function Invoke-SpeedTestWorker {
    param($Req)
    $proxies = @(Get-Field $Req 'proxies' @() | Where-Object { Get-Field $_ 'enabled' $true })
    if ($proxies.Count -eq 0) { throw '请先勾选至少一个代理再测速。' }
    $probeUrl = [string](Get-Field $Req 'probeUrl' '')
    if (-not $probeUrl) { throw '缺少测速基准链接，请先解析 Release。' }
    $probeBytes = [int](Get-Field $Req 'probeBytes' $script:ProbeBytes)
    $maxSec = [int](Get-Field $Req 'maxSeconds' $script:SpeedTestMaxSec)
    if ($maxSec -lt 5 -or $maxSec -gt 60) { $maxSec = $script:SpeedTestMaxSec }
    $softDeadlineMs = ($maxSec - 3) * 1000  # 预留收尾时间，确保进程在 maxSec 内退出
    $swTotal = [Diagnostics.Stopwatch]::StartNew()
    Emit-Progress 3 '测速' ("正在测速 {0} 个代理（先测连通性，最多 {1} 秒）…" -f $proxies.Count, $maxSec)

    $pool = [RunspaceFactory]::CreateRunspacePool(1, [Math]::Min(32, $proxies.Count))
    $pool.Open()
    $jobs = @()
    foreach ($p in $proxies) {
      $ps = [powershell]::Create()
      $ps.RunspacePool = $pool
      [void]$ps.AddScript($script:SpeedWorkerScript).AddArgument($p).AddArgument($probeUrl).AddArgument($probeBytes).AddArgument([Math]::Max(2000, $softDeadlineMs - 500))
      $jobs += [pscustomobject]@{ Proxy = $p; PS = $ps; Async = $ps.BeginInvoke(); Handled = $false }
    }

    $results = New-Object System.Collections.ArrayList
    $doneCount = 0
    try {
      while ($doneCount -lt $jobs.Count -and $swTotal.ElapsedMilliseconds -lt $softDeadlineMs) {
        foreach ($j in $jobs) {
          if ($j.Handled -or -not $j.Async.IsCompleted) { continue }
          $j.Handled = $true
          $doneCount++
          $r = $null
          try {
            $out = @($j.PS.EndInvoke($j.Async))
            if ($out.Count -gt 0) { $r = $out[0] }
          } catch {
            $r = [pscustomobject]@{ name = [string](Get-Field $j.Proxy 'name' ''); url = [string](Get-Field $j.Proxy 'url' ''); connOk = $false; skipped = $true; ok = $false; speed = 0.0; latencyMs = -1; status = '无法连接(已跳过)'; err = $_.Exception.Message }
          }
          if ($null -eq $r) {
            $r = [pscustomobject]@{ name = [string](Get-Field $j.Proxy 'name' ''); url = [string](Get-Field $j.Proxy 'url' ''); connOk = $false; skipped = $true; ok = $false; speed = 0.0; latencyMs = -1; status = '测速超时'; err = '' }
          }
          $r | Add-Member -NotePropertyName 'enabled' -NotePropertyValue $true -Force
          [void]$results.Add($r)
          try { $j.PS.Dispose() } catch { }
          Emit-Event 'speed' ([ordered]@{ item = $r; index = $doneCount; total = $proxies.Count })
          Emit-Progress ([int](100.0 * $doneCount / $proxies.Count)) '测速' ("已完成 $doneCount/$($proxies.Count) · 已用时 $([int]$swTotal.Elapsed.TotalSeconds)s / ${maxSec}s")
        }
        if ($doneCount -lt $jobs.Count) { Start-Sleep -Milliseconds 120 }
      }

      # 到达软截止时间：中止未完成的代理，按超时跳过处理，保证整体不超过 maxSec
      foreach ($j in $jobs) {
        if ($j.Handled) { continue }
        $j.Handled = $true
        $doneCount++
        # 不调用阻塞式 PS.Stop()，直接按超时跳过并结束 Worker，残留线程随进程退出回收
        $r = [pscustomobject]@{ name = [string](Get-Field $j.Proxy 'name' ''); url = [string](Get-Field $j.Proxy 'url' ''); connOk = $false; skipped = $true; ok = $false; speed = 0.0; latencyMs = -1; status = '超时(已跳过)'; err = "超过 ${maxSec}s 未完成" }
        $r | Add-Member -NotePropertyName 'enabled' -NotePropertyValue $true -Force
        [void]$results.Add($r)
        Emit-Event 'speed' ([ordered]@{ item = $r; index = $doneCount; total = $proxies.Count })
      }
      $okCount = @($results | Where-Object { $_.ok }).Count
      $skipCount = @($results | Where-Object { $_.skipped }).Count
      Emit-Progress 100 '测速完成' ("可用 {0}，失败 {1}，无法连接跳过 {2}（耗时 {3:F1}s）" -f $okCount, ($results.Count - $okCount - $skipCount), $skipCount, $swTotal.Elapsed.TotalSeconds)
      Emit-Result ([ordered]@{ results = @($results.ToArray()); elapsedSec = [double]$swTotal.Elapsed.TotalSeconds })
    } finally {
      # 不阻塞等待残留线程，避免拖累测速时间上限（Close 改为非阻塞 BeginClose，且不调用 Dispose 以免阻塞）
      try { $pool.BeginClose($null, $null) | Out-Null } catch { }
    }
  }

  # 从 MirrorHub 拉取已验证节点并合并（新节点先做本地连通性检查，仅返回可达的新节点）
  $script:ConnCheckScript = @'
param($Url)
try {
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 -bor [Net.SecurityProtocolType]::Tls11 -bor [Net.SecurityProtocolType]::Tls
  $req = [Net.HttpWebRequest]::Create($Url.TrimEnd('/') + '/')
  $req.Method = 'GET'; $req.Timeout = 3500; $req.ReadWriteTimeout = 3500
  $req.AllowAutoRedirect = $false
  $req.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
  try {
    $resp = $req.GetResponse(); $code = [int]$resp.StatusCode; $resp.Close()
    return [pscustomobject]@{ url = $Url; ok = $true; code = $code }
  } catch [System.Net.WebException] {
    if ($_.Exception.Response) { $code = [int]$_.Exception.Response.StatusCode; try { $_.Exception.Response.Close() } catch {}; return [pscustomobject]@{ url = $Url; ok = $true; code = $code } }
    return [pscustomobject]@{ url = $Url; ok = $false; code = 0 }
  }
} catch { return [pscustomobject]@{ url = $Url; ok = $false; code = 0 } }
'@

  function Invoke-UpdateProxiesWorker {
    param($Req)
    $existingUrls = @{}
    foreach ($u in @(Get-Field $Req 'existingUrls' @())) { $existingUrls[([string]$u).Trim().TrimEnd('/').ToLower()] = $true }

    $rawUrl = 'https://raw.githubusercontent.com/mihsian77/MirrorHub/main/active-nodes.json'
    $tryOrder = Get-ApiTryPrefixes @(Get-Field $Req 'proxies' @())
    $jsonText = ''
    $via = ''

    # 源 1：MirrorHub GitHub Pages（直连一般可达）
    try {
      Emit-Progress 10 '更新代理源' '正在从 MirrorHub Pages 拉取 active-nodes.json…'
      $r1 = Invoke-GithubGetBytes -Prefixes @('') -Url 'https://mihsian77.github.io/MirrorHub/active-nodes.json' -TimeoutMs 8000
      $jsonText = [Text.Encoding]::UTF8.GetString($r1[0]); $via = 'MirrorHub Pages'
    } catch { Emit-Log ("MirrorHub Pages 直连失败（继续尝试加速源）：" + $_.Exception.Message) }

    # 源 2：代理前缀加速拉取 raw 文件
    if (-not $jsonText) {
      try {
        Emit-Progress 25 '更新代理源' '正在通过加速代理拉取 MirrorHub active-nodes.json…'
        $r2 = Invoke-GithubGetBytes -Prefixes $tryOrder -Url $rawUrl -TimeoutMs 10000
        $jsonText = [Text.Encoding]::UTF8.GetString($r2[0]); $via = $(if ($r2[1]) { [string]$r2[1] } else { '直连 raw' })
      } catch { Emit-Log ("代理加速拉取失败（继续尝试 API）：" + $_.Exception.Message) }
    }

    # 源 3：GitHub Contents API（Base64 内容）
    if (-not $jsonText) {
      Emit-Progress 40 '更新代理源' '正在通过 GitHub API 获取 MirrorHub 节点列表…'
      $r3 = Invoke-GithubGetBytes -Prefixes $tryOrder -Url 'https://api.github.com/repos/mihsian77/MirrorHub/contents/active-nodes.json' -TimeoutMs 12000 -Accept 'application/vnd.github+json'
      $meta = Get-JsonFromText ([Text.Encoding]::UTF8.GetString($r3[0]))
      if ($meta -and (Get-Field $meta 'content' '')) {
        $b64 = ([string]$meta.content) -replace '\s', ''
        $jsonText = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($b64)); $via = 'GitHub API'
      }
    }

    if (-not $jsonText) { throw '未能获取 MirrorHub 节点数据，请稍后重试。' }
    $doc = Get-JsonFromText $jsonText
    if (-not $doc -or -not (Get-Field $doc 'nodes' $null)) { throw 'MirrorHub 数据格式异常（缺少 nodes 字段）。' }

    # 仅保留官方已验证的通用前缀节点（与程序 url + 原始URL 拼接规则兼容）
    $candidates = @()
    $seenUrl = @{}
    foreach ($n in @($doc.nodes)) {
      $dom = ([string](Get-Field $n 'domain' '')).Trim()
      if (-not $dom) { continue }
      $cat = [string](Get-Field $n 'category' 'universal_proxy')
      if ($cat -ne 'universal_proxy' -and $cat -ne '') { continue }
      if ($false -eq (Get-Field $n 'verified' $true)) { continue }
      $u = if ($dom -match '^https?://') { $dom.TrimEnd('/') } else { 'https://' + $dom.TrimEnd('/') }
      $key = $u.TrimEnd('/').ToLower()
      if ($seenUrl.ContainsKey($key)) { continue }
      $seenUrl[$key] = $true
      if ($existingUrls.ContainsKey($key)) { continue }  # 已存在的不重复添加

      $apiCap = (@($n.capabilities) -contains 'api')
      $lat = [int](Get-Field $n 'latency_ms' 0)
      $note = if ($lat -gt 0) { "MirrorHub ${lat}ms 已验证" } else { 'MirrorHub 已验证节点' }
      $name = try { ([Uri]$u).Host } catch { $dom }
      $candidates += [ordered]@{ name = $name; url = $u; api = [bool]$apiCap; enabled = $true; custom = $false; note = $note }
    }
    Emit-Log ("MirrorHub 数据更新时间：{0}，官方收录验证节点 {1} 个，其中本列表尚未收录 {2} 个" -f (Get-Field $doc 'updated_at' '未知'), @($doc.nodes).Count, $candidates.Count)

    # 对新增候选做本地连通性检查（并发，最多 12 秒），只合并在本机网络下可达的链接
    $newNodes = @()
    $skippedLocal = 0
    if ($candidates.Count -gt 0) {
      Emit-Progress 60 '连通性检查' ("正在检查 {0} 个新候选节点的本地连通性…" -f $candidates.Count)
      $pool = [RunspaceFactory]::CreateRunspacePool(1, 16); $pool.Open()
      $jobs = @()
      foreach ($c in $candidates) {
        $ps = [powershell]::Create(); $ps.RunspacePool = $pool
        [void]$ps.AddScript($script:ConnCheckScript).AddArgument($c.url)
        $jobs += [pscustomobject]@{ Cand = $c; PS = $ps; Async = $ps.BeginInvoke(); Done = $false }
      }
      $sw = [Diagnostics.Stopwatch]::StartNew()
      try {
        while ($true) {
          foreach ($j in $jobs) {
            if ($j.Done -or -not $j.Async.IsCompleted) { continue }
            $j.Done = $true
            try { $r = @($j.PS.EndInvoke($j.Async))[0]; if ($r -and $r.ok) { $newNodes += $j.Cand } } catch { }
            try { $j.PS.Dispose() } catch { }
          }
          if (@($jobs | Where-Object { -not $_.Done }).Count -eq 0) { break }
          if ($sw.Elapsed.TotalSeconds -gt 10) { break }
          Start-Sleep -Milliseconds 120
        }
        foreach ($j in $jobs) {
          if (-not $j.Done) { try { $j.PS.Stop() } catch {}; try { $j.PS.Dispose() } catch {} }
        }
      } finally { try { $pool.BeginClose($null, $null) | Out-Null } catch { } }
      $skippedLocal = $candidates.Count - $newNodes.Count
    }
    Emit-Progress 100 '更新完成' ("新增可用代理 {0} 个（本地不可达跳过 {1} 个）" -f $newNodes.Count, $skippedLocal)
    Emit-Result ([ordered]@{
      nodes = $newNodes
      added = $newNodes.Count
      skippedLocal = $skippedLocal
      updatedAt = [string](Get-Field $doc 'updated_at' '')
      via = $via
    })
  }

  # 多线程分段续传下载
  function Invoke-DownloadWorker {
    param($Req)
    # 规范化文件清单，确保每个文件都是独立的标量条目，避免多文件被错误合并
    $normFiles = New-Object System.Collections.Generic.List[object]
    foreach ($f in @(Get-Field $Req 'files' @())) {
      if ($null -eq $f) { continue }
      $rawName = ([string](Get-Field $f 'Name' '')).Trim()
      $fn = [IO.Path]::GetFileName($rawName)
      $u = ([string](Get-Field $f 'Url' '')).Trim()
      if (-not $fn -or -not $u) { continue }
      $urls = @()
      foreach ($cu in @(Get-Field $f 'Urls' @())) {
        $s = ([string]$cu).Trim()
        if ($s -and $urls -notcontains $s) { $urls += $s }
      }
      if ($urls -notcontains $u) { $urls += $u }
      $saveName = [IO.Path]::GetFileName(([string](Get-Field $f 'SaveName' '')).Trim())
      if (-not $saveName) { $saveName = $fn }
      $normFiles.Add([pscustomobject]@{
        Name = $fn
        Tag = [string](Get-Field $f 'Tag' '')
        SaveName = $saveName
        Size = [int64](Get-Field $f 'Size' 0)
        Url = $u
        Urls = $urls
        Sha256 = ([string](Get-Field $f 'Sha256' '')).ToLower()
      })
    }
    $files = $normFiles.ToArray()
    $outDir = [string](Get-Field $Req 'outputDir' '')
    $proxies = @(Get-Field $Req 'proxies' @() | Where-Object { Get-Field $_ 'enabled' $true })
    $threads = [int](Get-Field $Req 'threads' 30)
    $chunkMb = [int](Get-Field $Req 'chunkMb' 2)
    $retries = [int](Get-Field $Req 'retries' 12)
    if ($files.Count -eq 0) { throw '请至少勾选一个要下载的文件。' }
    if (-not $outDir) { throw '请填写保存文件夹。' }
    if ($proxies.Count -eq 0) { throw '请至少勾选一个代理。' }
    if ($threads -lt 1 -or $threads -gt 60) { $threads = 30 }
    if ($chunkMb -lt 1 -or $chunkMb -gt 64) { $chunkMb = 2 }
    if ($retries -lt 1 -or $retries -gt 50) { $retries = 12 }
    if (-not (Test-Path -LiteralPath $outDir -PathType Container)) {
      New-Item -ItemType Directory -Force -Path $outDir | Out-Null
    }
    $free = [IO.DriveInfo]::new([IO.Path]::GetPathRoot($outDir)).AvailableFreeSpace
    $need = [int64](($files | Measure-Object -Property Size -Sum).Sum)
    if ($free -lt ($need * 1.02 + 100MB)) {
      throw ("目标磁盘可用空间不足（可用 {0}，需要约 {1}）。" -f (Format-SizeText $free), (Format-SizeText $need))
    }

    # 按测速结果构造加权代理顺序：测速正常的优先且越快权重越高（2~8），未测速中等权重（3），测速失败低权重（1）兜底
    $metaList = @($proxies | ForEach-Object {
      $p = $_
      $st = [string](Get-Field $p 'state' '')
      $sp = [double](Get-Field $p 'speed' 0)
      [pscustomobject]@{ P = $p; Sp = $sp; St = $st }
    })
    $maxSp = 0.0
    foreach ($m in $metaList) { if ($m.St -ne 'bad' -and $m.Sp -gt $maxSp) { $maxSp = $m.Sp } }
    $weighted = @()
    foreach ($m in $metaList) {
      if ($m.St -eq 'bad') { $w = 1; $rk = 2 }
      elseif ($m.Sp -gt 0 -and $maxSp -gt 0) { $w = [int](2 + [Math]::Round(6.0 * $m.Sp / $maxSp)); $rk = 0 }
      else { $w = 3; $rk = 1 }
      $weighted += [pscustomobject]@{ P = $m.P; W = $w; Rk = $rk; Sp = $m.Sp }
    }
    $orderedMeta = @($weighted | Sort-Object Rk, @{ Expression = { -$_.Sp } })
    $proxyOrder = @()
    foreach ($wm in $orderedMeta) {
      for ($k = 0; $k -lt $wm.W; $k++) { $proxyOrder += [ordered]@{ name = [string](Get-Field $wm.P 'name' ''); url = [string](Get-Field $wm.P 'url' '') } }
    }
    $proxyJson = ($proxyOrder | ConvertTo-Json -Depth 5 -Compress)
    # 去重并按实测速度从高到低排列，供分片过慢时立即切换高速代理
    $fastList = @()
    $seenFast = @{}
    foreach ($m in $orderedMeta) {
      $k = ([string](Get-Field $m.P 'url' '')).TrimEnd('/').ToLower()
      if ($seenFast.ContainsKey($k)) { continue }
      $seenFast[$k] = $true
      $fastList += [ordered]@{
        name = [string](Get-Field $m.P 'name' '')
        url = [string](Get-Field $m.P 'url' '')
        speed = $(if ($m.St -eq 'bad') { 0.0 } else { [double]$m.Sp })
      }
    }
    $fastList = @($fastList | Sort-Object @{ Expression = { -$_.speed } })
    $fastProxyJson = ($fastList | ConvertTo-Json -Depth 5 -Compress)

    # 下载过程中实时学习高速下载链接：主线程汇总各分片线程实测吞吐，写入共享评分表供所有线程即时切换
    $linkStatePath = Join-Path (Split-Path -Parent $script:ProgressFile) 'fastlinks.json'
    $runtimeLinks = @{}
    foreach ($m in $fastList) {
      $k = ([string]$m.url).TrimEnd('/').ToLower()
      $runtimeLinks[$k] = [pscustomobject]@{
        name = [string]$m.name; url = [string]$m.url
        score = [double]$m.speed; samples = 0; slowHits = 0
      }
    }
    $lastLinkWrite = [Diagnostics.Stopwatch]::StartNew()
    function Write-FastLinksFile {
      param([switch]$Force)
      if (-not $Force -and $lastLinkWrite.ElapsedMilliseconds -lt 400) { return }
      $lastLinkWrite.Restart()
      $arr = @($runtimeLinks.Values | Sort-Object @{ Expression = { -$_.score } } | ForEach-Object {
        [ordered]@{ name = $_.name; url = $_.url; speed = [Math]::Round([double]$_.score, 4) }
      })
      try { [IO.File]::WriteAllText($linkStatePath, ($arr | ConvertTo-Json -Depth 5 -Compress), $script:Utf8) } catch { }
    }
    function Apply-LinkFeedback {
      param([string]$Kind, [string]$Url, [string]$Name, [double]$Mbps)
      $k = ([string]$Url).TrimEnd('/').ToLower()
      if (-not $k -or -not $runtimeLinks.ContainsKey($k)) { return }
      $e = $runtimeLinks[$k]
      $old = [double]$e.score
      if ($Kind -eq 'SLOW') {
        $e.slowHits++
        $e.score = [Math]::Max(0.01, [Math]::Min($old * 0.55, [Math]::Max($Mbps, 0.01)))
        if ($e.slowHits -eq 1 -or $e.slowHits % 5 -eq 0) {
          Emit-Log ("  [低速链接降权] {0}：实测 {1:N2} MB/s，实时评分 {2:N2} MB/s" -f $Name, $Mbps, $e.score)
        }
      } else {
        $e.samples++
        $e.score = if ($e.samples -eq 1) { $Mbps } else { 0.6 * $old + 0.4 * $Mbps }
        if ($e.samples -eq 1 -or ($Mbps -gt $old * 1.3 -and $e.samples % 5 -eq 0)) {
          Emit-Log ("  [记录高速链接] {0}：实测 {1:N2} MB/s" -f $Name, $Mbps)
        }
      }
      Emit-Event 'link-speed' ([ordered]@{ name = $Name; url = $Url; speed = [double]$e.score; slow = ($Kind -eq 'SLOW') })
      Write-FastLinksFile
    }
    Write-FastLinksFile -Force

    # 未知大小文件（Source code）专用代理策略：剔除失效与低速代理，仅保留实测速度最高的若干代理
    $goodStream = @($fastList | Where-Object { [double]$_.speed -gt 0 })
    if ($goodStream.Count -gt 0) {
      $minStreamSp = [Math]::Max(0.15, [double]$goodStream[0].speed * 0.25)
      $streamOrder = @($goodStream | Where-Object { [double]$_.speed -ge $minStreamSp } | Select-Object -First 5)
      if ($streamOrder.Count -eq 0) { $streamOrder = @($goodStream | Select-Object -First 3) }
    } else {
      $streamOrder = @($fastList)
    }
    $streamProxyJson = ($streamOrder | ConvertTo-Json -Depth 5 -Compress)
    Emit-Log ("Source code 优选代理：{0}" -f (($streamOrder | ForEach-Object { ("{0} {1:N2} MB/s" -f $_.name, [double]$_.speed) }) -join '、'))
    $sorted = @($orderedMeta | ForEach-Object { $_.P })
    Emit-Log ("下载代理（按测速加权）：{0}" -f (($sorted | ForEach-Object { "$($_.name)$(if ([double](Get-Field $_ 'speed' 0) -gt 0) { ' ' + [Math]::Round([double]$_.speed, 2) + 'MB/s' } else { '' })" }) -join '、'))
    Emit-Log ("下载清单（{0} 个）：{1}" -f $files.Count, (($files | ForEach-Object { "{0} ({1})" -f $_.Name, (Format-SizeText ([double]$_.Size)) }) -join '、'))

    $chunkBytes = [int64]$chunkMb * 1MB
    $doneFiles = 0; $skipFiles = 0; $failedFiles = @()
    $fileIdx = 0
    foreach ($f in $files) {
      $fileIdx++
      $name = Split-Path -Leaf ([string](Get-Field $f 'Name' ''))
      $tag = [string](Get-Field $f 'Tag' '')
      $saveName = Split-Path -Leaf ([string](Get-Field $f 'SaveName' ''))
      if (-not $saveName) { $saveName = $name }
      $size = [int64](Get-Field $f 'Size' 0)
      $url = [string](Get-Field $f 'Url' '')
      $sha = ([string](Get-Field $f 'Sha256' '')).ToLower()
      if (-not $name -or -not $saveName -or -not $url) { continue }
      $bad = [IO.Path]::GetInvalidFileNameChars() | Where-Object { $saveName.Contains([string]$_) }
      if ($bad) { Emit-Log ("跳过非法文件名：$saveName"); continue }
      $target = Join-Path $outDir $saveName
      if ($saveName -ne $name) { Emit-Log ("[{0}] 存盘文件名：{1}" -f $name, $saveName) }
      $partsPath = $target + '.parts.json'
      $progPath = $target + '.chunklog'
      $urlMark = $target + '.url'
      $doneMark = $target + '.done'
      $markUrl = ''
      if (Test-Path -LiteralPath $urlMark -PathType Leaf) {
        try { $markUrl = ([IO.File]::ReadAllText($urlMark, $script:Utf8)).Trim() } catch { }
      }
      if ($markUrl -and $markUrl -ne $url) {
        # 同名文件来自不同版本/链接时，禁止把不同来源的分片续传到同一个文件
        Emit-Log ("同名文件来源变更，独立重新下载：{0}（旧 {1} -> 新 {2}）" -f $name, $markUrl, $url)
        Remove-Item -LiteralPath $target, $partsPath, $progPath, $urlMark, $doneMark -Force -ErrorAction SilentlyContinue
        $markUrl = ''
      }
      if (-not $markUrl -and (Test-Path -LiteralPath $partsPath)) {
        Emit-Log ("检测到无来源标记的旧断点，为避免错配重新下载：{0}" -f $name)
        Remove-Item -LiteralPath $target, $partsPath, $progPath -Force -ErrorAction SilentlyContinue
      }
      Emit-Event 'file-start' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; size = $size; bytes = [int64]0; index = $fileIdx; total = $files.Count })
      Emit-Progress 0 '下载' ("[{0}/{1}] {2}" -f $fileIdx, $files.Count, $name)
      $t0 = Get-Date

      if ($size -le 0) {
        # 大小未知（Source code zip/tar.gz）：必须以归档完整性/完成标记确认，中断残留绝不视为“下载完成”
        $existingLen = [int64]0
        if (Test-Path -LiteralPath $target -PathType Leaf) { $existingLen = (Get-Item -LiteralPath $target).Length }
        $markLen = [int64]0
        if (Test-Path -LiteralPath $doneMark -PathType Leaf) {
          try { $markLen = [int64](([IO.File]::ReadAllText($doneMark, $script:Utf8)).Trim()) } catch { }
        }
        $archiveOk = $false
        if ($existingLen -gt 0 -and (($markLen -eq $existingLen) -or -not (Test-Path -LiteralPath $progPath))) {
          $archiveOk = Test-CompletedArchive $target $saveName
        }
        if ($archiveOk) {
          $skipFiles++
          Emit-Log ("已存在且归档完整，跳过：{0}" -f $name)
          Emit-Event 'file-skip' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; bytes = $existingLen })
          Emit-Progress ([int](100 * $fileIdx / $files.Count)) '完成' ("{0} 已就绪" -f $name)
          continue
        }
        if ($existingLen -gt 0) {
          Emit-Log ("检测到未完成的源码归档残留（无断点续传），清理后重新下载：{0}" -f $name)
          Remove-Item -LiteralPath $target, $progPath, $urlMark, $doneMark -Force -ErrorAction SilentlyContinue
        }
        # 仅使用优选高速代理列表（已剔除低速/失效代理），单连接流式直下，不影响其他文件的分片下载
        $fastName = if ($streamOrder.Count -gt 0) { [string]$streamOrder[0].name } else { '按勾选顺序' }
        Emit-Log ("[{0}] 大小未知，选定高速代理 {1} 单连接流式直下（不分片、不续传，过慢自动切换次快代理）" -f $name, $fastName)
        [IO.File]::WriteAllText($urlMark, $url, $script:Utf8)
        [IO.File]::WriteAllText($progPath, '', $script:Utf8)
        $urlsJson = (@($f.Urls) | Where-Object { $_ } | ConvertTo-Json -Depth 4 -Compress)
        $pool = [RunspaceFactory]::CreateRunspacePool(1, 1); $pool.Open()
        $ps = [powershell]::Create(); $ps.RunspacePool = $pool
        [void]$ps.AddScript($script:StreamWorkerScript)
        [void]$ps.AddArgument($streamProxyJson)
        [void]$ps.AddArgument($streamProxyJson)
        [void]$ps.AddArgument($url)
        [void]$ps.AddArgument($urlsJson)
        [void]$ps.AddArgument($target)
        [void]$ps.AddArgument($retries)
        [void]$ps.AddArgument($progPath)
        $streamOk = $false; $streamBytes = [int64]0
        try {
          $async = $ps.BeginInvoke()
          $progOff = [int64]0
          while (-not $async.IsCompleted) {
            if (Test-Path -LiteralPath $progPath) {
              $fi = Get-Item -LiteralPath $progPath
              if ($fi.Length -gt $progOff) {
                $r = [IO.File]::Open($progPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
                try {
                  [void]$r.Seek($progOff, [IO.SeekOrigin]::Begin)
                  $sr = New-Object IO.StreamReader($r, $script:Utf8)
                  $chunkTxt = $sr.ReadToEnd(); $sr.Dispose()
                  $progOff = $fi.Length
                } finally { $r.Dispose() }
                foreach ($ln in ($chunkTxt -split "`r?`n")) {
                  if (-not $ln.Trim()) { continue }
                  $seg = $ln.Trim() -split '\|'
                  if ($seg.Count -ge 5 -and $seg[3] -eq 'PROG') {
                    Emit-Event 'file-speed' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; bytes = [int64]$seg[1]; bps = ([double]$seg[4] * 1MB) })
                  }
                }
              }
            }
            Start-Sleep -Milliseconds 250
          }
          $null = $ps.EndInvoke($async)
          $tail = if (Test-Path -LiteralPath $progPath) { [IO.File]::ReadAllText($progPath, $script:Utf8) } else { '' }
          foreach ($ln in ($tail -split "`r?`n")) {
            if (-not $ln.Trim()) { continue }
            $seg = $ln.Trim() -split '\|'
            if ($seg.Count -lt 4) { continue }
            if ($seg[3] -eq 'OK') { $streamOk = $true; $streamBytes = [int64]$seg[1] }
            elseif ($seg[3] -eq 'SELECT') { Emit-Log ("  [优选代理] {0}" -f $seg[2]) }
            elseif ($seg[3] -eq 'SWITCH') { Emit-Log ("  [切换高速代理] {0}：{1}" -f $name, $seg[2]) }
            elseif ($seg[3] -eq 'ALT') { Emit-Log ("  [切换备用地址] {0}" -f $seg[2]) }
            elseif ($seg[3] -eq 'FAIL') { Emit-Log ("  [失败] {0}：{1}" -f $name, $seg[2]) }
          }
        } catch {
          Emit-Log ("  [失败] {0}：{1}" -f $name, $_.Exception.Message)
        } finally {
          try { $ps.Dispose() } catch { }
          try { $pool.Close(); $pool.Dispose() } catch { }
        }
        if ($streamOk -and $streamBytes -gt 0 -and (Test-CompletedArchive $target $saveName)) {
          [IO.File]::WriteAllText($doneMark, ([string](Get-Item -LiteralPath $target).Length), $script:Utf8)
          Remove-Item -LiteralPath $progPath, $urlMark -Force -ErrorAction SilentlyContinue
          $doneFiles++
          $streamBps = $streamBytes / [Math]::Max(((Get-Date) - $t0).TotalSeconds, 0.01)
          Emit-Event 'file-done' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; shaOk = $true; bytes = $streamBytes; bps = [double]$streamBps })
          Emit-Log ("完成：{0}（{1} · 平均 {2}）" -f $name, (Format-SizeText $streamBytes), (Format-SpeedUi $streamBps))
          Emit-Progress ([int](100 * $fileIdx / $files.Count)) '完成' ("{0} 已就绪" -f $name)
        } else {
          Emit-Log ("[未完成] {0}：流式下载失败或归档不完整，请更换代理后重试" -f $name)
          Remove-Item -LiteralPath $target, $progPath, $urlMark, $doneMark -Force -ErrorAction SilentlyContinue
          $failedFiles += $name
          Emit-Event 'file-error' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; bytes = [int64]0; reason = '流式下载失败' })
        }
        continue
      }

      # 完整文件且校验通过则跳过；损坏则重新下载
      if (Test-Path -LiteralPath $target -PathType Leaf) {
        $curLen = (Get-Item -LiteralPath $target).Length
        if ($size -gt 0 -and $curLen -eq $size) {
          $hasParts = Test-Path -LiteralPath $partsPath
          if (-not $hasParts -and (-not $sha -or ((Get-Sha256FromFile $target) -eq $sha))) {
            $skipFiles++
            Emit-Log ("已存在且校验通过，跳过：{0}" -f $name)
            Emit-Event 'file-skip' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; bytes = $size })
            continue
          }
          if ($hasParts) {
            # 中断产生的半成品（已有断点）：保留已下载分片，按新勾选代理续传，绝不覆盖
            Emit-Log ("检测到未完成下载的断点，按本次勾选代理续传：{0}" -f $name)
          } else {
            Emit-Log ("文件已存在但 SHA-256 不符，重新下载：{0}" -f $name)
            Remove-Item -LiteralPath $target, $partsPath, $progPath -Force -ErrorAction SilentlyContinue
          }
        } elseif ($size -gt 0 -and $curLen -ne $size) {
          # 尺寸不符：重新预分配并清空断点（避免续传到错误大小的文件）
          Remove-Item -LiteralPath $partsPath, $progPath -Force -ErrorAction SilentlyContinue
        }
      }

      if (-not (Test-Path -LiteralPath $target -PathType Leaf)) {
        $fs = [IO.File]::Open($target, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try { if ($size -gt 0) { $fs.SetLength($size) } } finally { $fs.Dispose() }
      }
      if ($size -gt 0 -and (Get-Item -LiteralPath $target).Length -ne $size) {
        $fs = [IO.File]::Open($target, [IO.FileMode]::Open, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try { $fs.SetLength($size) } finally { $fs.Dispose() }
      }
      [IO.File]::WriteAllText($urlMark, $url, $script:Utf8)

      $done = @{}
      if (Test-Path -LiteralPath $partsPath) {
        try {
          $partsObj = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $partsPath -Raw -Encoding UTF8)
          foreach ($i in @($partsObj)) { $done[[int]$i] = $true }
        } catch { }
      }
      $totalChunks = [int]([Math]::Ceiling([double]$size / [double]$chunkBytes))
      $resumedBytes = [Math]::Min($size, [int64]($done.Count * $chunkBytes))
      Emit-Event 'file-speed' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; bytes = $resumedBytes; bps = [double]0 })
      $remain = @()
      for ($i = 0; $i -lt $totalChunks; $i++) { if (-not $done.ContainsKey($i)) { $remain += $i } }
      Emit-Log ("[{0}] 大小 {1}，分片 {2}，已完成 {3}，剩余 {4}（续传保留已有分片）" -f $name, (Format-SizeText $size), $totalChunks, $done.Count, $remain.Count)
      if ($remain.Count -eq 0) {
        $shaOk0 = $true
        if ($sha) { $shaOk0 = ((Get-Sha256FromFile $target) -eq $sha) }
        if ($shaOk0) {
          Remove-Item -LiteralPath $partsPath, $progPath, $urlMark -Force -ErrorAction SilentlyContinue
          $doneFiles++; Emit-Event 'file-done' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; shaOk = $true; bytes = $size; bps = [double]0 }); continue
        }
        Emit-Log ("全部分片已下载但 SHA-256 不符，清除后重下：{0}" -f $name)
        Remove-Item -LiteralPath $target, $partsPath, $progPath, $urlMark -Force -ErrorAction SilentlyContinue
        $failedFiles += $name
        Emit-Event 'file-error' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; bytes = [int64]0; reason = 'SHA-256 不匹配' })
        continue
      }

      # 清空本次传输日志，按 worker 数轮转分配剩余分片
      [IO.File]::WriteAllText($progPath, '', $script:Utf8)
      $workerCount = [Math]::Min($threads, [Math]::Min($remain.Count, 60))
      $buckets = @()
      for ($w = 0; $w -lt $workerCount; $w++) { $buckets += ,@() }
      for ($i = 0; $i -lt $remain.Count; $i++) { $buckets[$i % $workerCount] += $remain[$i] }

      $pool = [RunspaceFactory]::CreateRunspacePool(1, $workerCount)
      $pool.Open()
      $jobs = @()
      $progOff = [int64]0
      $progPart = ''
      $bytesSession = [int64]0
      try {
        for ($w = 0; $w -lt $workerCount; $w++) {
          $ps = [powershell]::Create()
          $ps.RunspacePool = $pool
          [void]$ps.AddScript($script:ChunkWorkerScript)
          [void]$ps.AddArgument($proxyJson)
          [void]$ps.AddArgument($fastProxyJson)
          [void]$ps.AddArgument($url)
          [void]$ps.AddArgument($target)
          [void]$ps.AddArgument($chunkBytes)
          [void]$ps.AddArgument($size)
          [void]$ps.AddArgument(@($buckets[$w]))
          [void]$ps.AddArgument($retries)
          [void]$ps.AddArgument($progPath)
          [void]$ps.AddArgument($linkStatePath)
          $jobs += [pscustomobject]@{ PS = $ps; Async = $ps.BeginInvoke() }
        }
        $lastEmit = Get-Date
        while (@($jobs | Where-Object { -not $_.Async.IsCompleted }).Count -gt 0) {
          # 读取子线程写入的分片结果，单线程更新断点文件
          if (Test-Path -LiteralPath $progPath) {
            $fi = Get-Item -LiteralPath $progPath
            if ($fi.Length -gt $progOff) {
              $reader = [IO.File]::Open($progPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
              try {
                [void]$reader.Seek($progOff, [IO.SeekOrigin]::Begin)
                $sr = New-Object IO.StreamReader($reader, $script:Utf8)
                $all = $sr.ReadToEnd()
                $sr.Dispose()
                $progOff = $fi.Length
                $progPart += $all
              } finally { $reader.Dispose() }
              $lines = $progPart -split "`n"
              $progPart = $lines[-1]
              foreach ($ln in @($lines[0..($lines.Count - 2)])) {
                if (-not $ln.Trim()) { continue }
                $seg = $ln.Trim() -split '\|'
                if ($seg.Count -lt 4) { continue }
                if ($seg[0] -eq 'SPEED' -or $seg[0] -eq 'SLOW') {
                  if ($seg.Count -ge 5) { Apply-LinkFeedback $seg[0] $seg[2] $seg[3] ([double]$seg[4]) }
                  continue
                }
                if ($seg[3] -eq 'OK') {
                  $done[[int]$seg[0]] = $true
                  $bytesSession += [int64]$seg[1]
                } elseif ($seg[3] -eq 'SWITCH') {
                  Emit-Log ("  [切换高速代理] 分片 {0}：{1}" -f $seg[0], $seg[2])
                } else {
                  Emit-Log ("  [失败] 分片 {0}：{1}" -f $seg[0], $seg[2])
                }
              }
              [IO.File]::WriteAllText($partsPath, (($done.Keys | Sort-Object) | ConvertTo-Json -Compress), $script:Utf8)
              if (((Get-Date) - $lastEmit).TotalMilliseconds -ge 220) {
                $dt = [Math]::Max(((Get-Date) - $t0).TotalSeconds, 0.01)
                $pct = [int]([Math]::Round(100.0 * $done.Count / $totalChunks))
                $bps = $bytesSession / $dt
                Emit-Event 'progress' ([ordered]@{ percent = $pct; stage = '下载'; message = ("[{0}/{1}] {2} · {3} · {4} · 剩余 {5}" -f $fileIdx, $files.Count, $name, (Format-SpeedUi $bps), ("{0}/{1} 片" -f $done.Count, $totalChunks), (Format-EtaUi ((($totalChunks - $done.Count) * $chunkBytes) / [Math]::Max($bps, 1)))) })
                Emit-Event 'file-speed' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; bytes = ($resumedBytes + $bytesSession); bps = [double]$bps })
                $lastEmit = Get-Date
              }
            }
          }
          Start-Sleep -Milliseconds 120
        }
        # 收尾仅读取尚未处理的分片日志（避免重复记录切换/失败日志）
        if (Test-Path -LiteralPath $progPath) {
          $fi = Get-Item -LiteralPath $progPath
          $rest = ''
          if ($fi.Length -gt $progOff) {
            $reader = [IO.File]::Open($progPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
            try {
              [void]$reader.Seek($progOff, [IO.SeekOrigin]::Begin)
              $sr = New-Object IO.StreamReader($reader, $script:Utf8)
              $rest = $sr.ReadToEnd(); $sr.Dispose()
              $progOff = $fi.Length
            } finally { $reader.Dispose() }
          }
          foreach ($ln in (($progPart + $rest) -split "`r?`n")) {
            if (-not $ln.Trim()) { continue }
            $seg = $ln.Trim() -split '\|'
            if (($seg[0] -eq 'SPEED' -or $seg[0] -eq 'SLOW') -and $seg.Count -ge 5) {
              Apply-LinkFeedback $seg[0] $seg[2] $seg[3] ([double]$seg[4])
            } elseif ($seg.Count -ge 4 -and $seg[3] -eq 'OK') { $done[[int]$seg[0]] = $true; $bytesSession += [int64]$seg[1] }
            elseif ($seg.Count -ge 4 -and $seg[3] -eq 'SWITCH') { Emit-Log ("  [切换高速代理] 分片 {0}：{1}" -f $seg[0], $seg[2]) }
          }
          [IO.File]::WriteAllText($partsPath, (($done.Keys | Sort-Object) | ConvertTo-Json -Compress), $script:Utf8)
        }
        foreach ($j in $jobs) {
          if ($j.PS.Streams.Error.Count -gt 0) {
            foreach ($e in $j.PS.Streams.Error) { Emit-Log ("  [线程] $($e.ToString())") }
          }
          $j.PS.Dispose()
        }
      } finally { $pool.Close(); $pool.Dispose(); Write-FastLinksFile -Force }

      if ($done.Count -eq $totalChunks) {
        $shaOk = $true
        if ($sha) {
          $actual = Get-Sha256FromFile $target
          $shaOk = ($actual -eq $sha)
          if (-not $shaOk) {
            Emit-Log ("SHA-256 校验失败：$name（期望 $sha，实际 $actual），已清除断点供重下")
            Remove-Item -LiteralPath $target, $partsPath, $progPath, $urlMark -Force -ErrorAction SilentlyContinue
            $failedFiles += $name
            Emit-Event 'file-error' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; bytes = [int64]0; reason = 'SHA-256 不匹配' })
            continue
          }
          Emit-Log ("SHA-256 校验通过：{0}" -f $name)
        }
        Remove-Item -LiteralPath $partsPath, $progPath, $urlMark -Force -ErrorAction SilentlyContinue
        $doneFiles++
        $finalBps = $bytesSession / [Math]::Max(((Get-Date) - $t0).TotalSeconds, 0.01)
        Emit-Event 'file-done' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; shaOk = $shaOk; bytes = $size; bps = [double]$finalBps })
        Emit-Progress ([int](100 * $fileIdx / $files.Count)) '完成' ("{0} 已就绪" -f $name)
      } else {
        $failedFiles += $name
        Emit-Log ("[未完成] {0}：已完成 {1}/{2} 片，断点已保存；重新勾选代理后点「开始下载」即可续传。" -f $name, $done.Count, $totalChunks)
        Emit-Event 'file-error' ([ordered]@{ name = $name; tag = $tag; saveName = $saveName; bytes = ($resumedBytes + $bytesSession); reason = ("完成 {0}/{1} 片" -f $done.Count, $totalChunks) })
      }
    }
    Emit-Progress 100 '结束' ("完成 {0} 个，跳过 {1} 个，未完成 {2} 个" -f $doneFiles, $skipFiles, $failedFiles.Count)
    Emit-Result ([ordered]@{ downloaded = $doneFiles; skipped = $skipFiles; failed = $failedFiles; outputDir = $outDir })
  }

  try {
    if (-not (Test-Path -LiteralPath $RequestFile)) { throw "请求文件不存在：$RequestFile" }
    $req = Get-Content -LiteralPath $RequestFile -Raw -Encoding UTF8 | ConvertFrom-Json
    switch ([string](Get-Field $req 'action' '')) {
      'resolve'        { Invoke-ResolveWorker $req }
      'assets'         { Invoke-ReleaseAssetsWorker $req }
      'speedtest'      { Invoke-SpeedTestWorker $req }
      'update-proxies' { Invoke-UpdateProxiesWorker $req }
      'download'  { Invoke-DownloadWorker $req }
      default     { throw "未知操作：$($req.action)" }
    }
  } catch {
    Emit-Failure $_.Exception.Message
    exit 1
  }
  exit 0
}

# ---------------------------------------------------------------------------
# GUI 模式
# ---------------------------------------------------------------------------
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$script:Accent = [Drawing.Color]::FromArgb(37, 99, 235)
$script:AccentDark = [Drawing.Color]::FromArgb(29, 78, 216)
$script:Bg = [Drawing.Color]::FromArgb(245, 247, 250)
$script:Card = [Drawing.Color]::White
$script:Border = [Drawing.Color]::FromArgb(226, 232, 240)
$script:Text = [Drawing.Color]::FromArgb(30, 41, 59)
$script:Muted = [Drawing.Color]::FromArgb(100, 116, 139)
$script:Green = [Drawing.Color]::FromArgb(22, 163, 74)
$script:Red = [Drawing.Color]::FromArgb(220, 38, 38)
$script:Phase = 'idle'
$script:Active = $null
$script:Releases = @()
$script:CurrentTag = ''
$script:Owner = ''
$script:Repo = ''
$script:Assets = @()
$script:ReleaseAssetsCache = @{}
$script:FileCheckState = @{}
$script:FileSpeedMap = @{}
$script:FileStatusMap = @{}
$script:FileBytesMap = @{}
$script:SuppressReleaseSelect = $false
$script:LastClickTag = ''
$script:LastClickTick = [int64]0
$script:PendingVersionClick = ''
$script:PendingDownloadWarn = ''
$script:Proxies = @()
$script:SpeedResults = @{}
$script:History = @()
$script:SuppressHistoryEdit = $false
$script:UiReady = $false

function New-Label {
  param([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H = 24, [bool]$Bold = $false, [Drawing.Color]$Color = $script:Text, [float]$Size = 9)
  $c = New-Object System.Windows.Forms.Label
  $c.Text = $Text; $c.Location = New-Object Drawing.Point($X, $Y)
  $c.Size = New-Object Drawing.Size($W, $H); $c.ForeColor = $Color
  $c.Font = New-Object Drawing.Font('Microsoft YaHei UI', $Size, $(if ($Bold) { [Drawing.FontStyle]::Bold } else { [Drawing.FontStyle]::Regular }))
  $c.AutoEllipsis = $true
  return $c
}

function New-Button {
  param([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H = 28, [bool]$Primary = $false)
  $c = New-Object System.Windows.Forms.Button
  $c.Text = $Text; $c.Location = New-Object Drawing.Point($X, $Y)
  $c.Size = New-Object Drawing.Size($W, $H); $c.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
  $c.Font = New-Object Drawing.Font('Microsoft YaHei UI', 9)
  $c.Cursor = [System.Windows.Forms.Cursors]::Hand
  if ($Primary) {
    $c.BackColor = $script:Accent; $c.ForeColor = [Drawing.Color]::White
    $c.FlatAppearance.BorderColor = $script:Accent
    $c.Add_MouseEnter({ $this.BackColor = $script:AccentDark })
    $c.Add_MouseLeave({ $this.BackColor = $script:Accent })
  } else {
    $c.BackColor = [Drawing.Color]::White; $c.ForeColor = $script:Text
    $c.FlatAppearance.BorderColor = $script:Border
    $c.Add_MouseEnter({ $this.BackColor = [Drawing.Color]::FromArgb(239, 246, 255) })
    $c.Add_MouseLeave({ $this.BackColor = [Drawing.Color]::White })
  }
  return $c
}

function New-TextBox {
  param([int]$X, [int]$Y, [int]$W, [int]$H = 28, [string]$Text = '')
  $c = New-Object System.Windows.Forms.TextBox
  $c.Location = New-Object Drawing.Point($X, $Y); $c.Size = New-Object Drawing.Size($W, $H)
  $c.Text = $Text; $c.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
  $c.Font = New-Object Drawing.Font('Microsoft YaHei UI', 9)
  $c.ForeColor = $script:Text; $c.BackColor = [Drawing.Color]::White
  return $c
}

function New-Numeric {
  param([int]$X, [int]$Y, [int]$W, [int]$Min, [int]$Max, [int]$Value)
  $c = New-Object System.Windows.Forms.NumericUpDown
  $c.Location = New-Object Drawing.Point($X, $Y); $c.Size = New-Object Drawing.Size($W, 26)
  $c.Minimum = $Min; $c.Maximum = $Max; $c.Value = $Value
  $c.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
  $c.Font = New-Object Drawing.Font('Microsoft YaHei UI', 9)
  return $c
}

function New-CardPanel {
  $p = New-Object System.Windows.Forms.Panel
  $p.BackColor = $script:Card
  $p.Padding = New-Object System.Windows.Forms.Padding(0)
  $p.Dock = [System.Windows.Forms.DockStyle]::Fill
  return $p
}

function New-Grid {
  param([string[]]$Columns, [int[]]$Widths)
  $g = New-Object System.Windows.Forms.DataGridView
  $g.AllowUserToAddRows = $false; $g.AllowUserToDeleteRows = $false
  $g.AllowUserToResizeRows = $false; $g.RowHeadersVisible = $false
  # 注意：DataGridView.ReadOnly = $true 会覆盖列级 ReadOnly 设置导致勾选框无法点击，必须保持整体 ReadOnly=$false
  $g.ReadOnly = $false; $g.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
  $g.EditMode = [System.Windows.Forms.DataGridViewEditMode]::EditOnEnter
  $g.BackgroundColor = [Drawing.Color]::White; $g.GridColor = $script:Border
  $g.BorderStyle = [System.Windows.Forms.BorderStyle]::None
  $g.EnableHeadersVisualStyles = $false
  $g.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::Fill
  $g.Font = New-Object Drawing.Font('Microsoft YaHei UI', 9)
  $g.RowTemplate.Height = 26
  $g.ColumnHeadersHeight = 30
  $g.ColumnHeadersDefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(239, 246, 255)
  $g.ColumnHeadersDefaultCellStyle.ForeColor = [Drawing.Color]::FromArgb(30, 58, 138)
  $g.ColumnHeadersDefaultCellStyle.Font = New-Object Drawing.Font('Microsoft YaHei UI', 9, [Drawing.FontStyle]::Bold)
  $g.ColumnHeadersDefaultCellStyle.Padding = New-Object System.Windows.Forms.Padding(6, 0, 0, 0)
  $g.DefaultCellStyle.ForeColor = $script:Text
  $g.DefaultCellStyle.SelectionBackColor = [Drawing.Color]::FromArgb(219, 234, 254)
  $g.DefaultCellStyle.SelectionForeColor = $script:Text
  $g.DefaultCellStyle.Padding = New-Object System.Windows.Forms.Padding(4, 0, 4, 0)
  $g.AlternatingRowsDefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(248, 250, 252)
  for ($i = 0; $i -lt $Columns.Count; $i++) {
    if ($Columns[$i] -eq '勾选') {
      $col = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
    } else {
      $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    }
    $col.Name = $Columns[$i]; $col.HeaderText = $Columns[$i]
    if ($Columns[$i] -eq '勾选') {
      $col.ReadOnly = $false; $col.Width = 44; $col.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::None
    } else {
      $col.ReadOnly = $true
      if ($Widths[$i] -gt 0) { $col.Width = $Widths[$i]; $col.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::None }
      else { $col.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill }
    }
    [void]$g.Columns.Add($col)
  }
  return $g
}

function Add-CardHeader {
  param($Panel, [string]$Title, [string]$Subtitle = '')
  $bar = New-Object System.Windows.Forms.Panel
  $bar.Dock = [System.Windows.Forms.DockStyle]::Top; $bar.Height = 36
  $bar.BackColor = [Drawing.Color]::White
  $bar.Controls.Add((New-Label $Title 14 7 150 24 $true $script:Text 10))
  if ($Subtitle) { $bar.Controls.Add((New-Label $Subtitle 170 9 760 20 $false $script:Muted 8.5)) }
  $line = New-Object System.Windows.Forms.Panel
  $line.Dock = [System.Windows.Forms.DockStyle]::Bottom; $line.Height = 1; $line.BackColor = $script:Border
  $bar.Controls.Add($line)
  $Panel.Controls.Add($bar)
}

# --- 窗体 ---
$form = New-Object System.Windows.Forms.Form
$form.Text = 'GitHub Release 加速下载助手'
$form.Size = New-Object Drawing.Size(1200, 900)
$form.MinimumSize = New-Object Drawing.Size(1060, 780)
$form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
$form.BackColor = $script:Bg
$form.Font = New-Object Drawing.Font('Microsoft YaHei UI', 9)
$form.KeyPreview = $true

$layout = New-Object System.Windows.Forms.TableLayoutPanel
$layout.Dock = [System.Windows.Forms.DockStyle]::Fill
$layout.ColumnCount = 1
$layout.RowCount = 5
$layout.Padding = New-Object System.Windows.Forms.Padding(0)
for ($r = 0; $r -lt 5; $r++) {
  $style = New-Object System.Windows.Forms.RowStyle
  switch ($r) {
    0 { $style.SizeType = [System.Windows.Forms.SizeType]::Absolute; $style.Height = 56 }
    1 { $style.SizeType = [System.Windows.Forms.SizeType]::Absolute; $style.Height = 120 }
    2 { $style.SizeType = [System.Windows.Forms.SizeType]::Percent; $style.Height = 100 }
    3 { $style.SizeType = [System.Windows.Forms.SizeType]::Absolute; $style.Height = 148 }
    4 { $style.SizeType = [System.Windows.Forms.SizeType]::Absolute; $style.Height = 26 }
  }
  [void]$layout.RowStyles.Add($style)
}
$form.Controls.Add($layout)

# 0 顶部标题栏
$header = New-Object System.Windows.Forms.Panel
$header.Dock = [System.Windows.Forms.DockStyle]::Fill; $header.BackColor = $script:AccentDark
$header.Controls.Add((New-Label 'GitHub Release 加速下载助手' 18 6 420 28 $true ([Drawing.Color]::White) 15))
$header.Controls.Add((New-Label '项目根链接 → 选择 Release 版本与文件 → 代理测速（≤50s） → 多线程分段续传' 18 34 680 18 $false ([Drawing.Color]::FromArgb(219, 234, 254)) 8.5))
$lblAttribution = New-Object System.Windows.Forms.LinkLabel
$lblAttribution.Text = '节点由 MirrorHub 提供 (MIT)'
$lblAttribution.Location = New-Object Drawing.Point(840, 18)
$lblAttribution.Size = New-Object Drawing.Size(300, 22)
$lblAttribution.LinkColor = [Drawing.Color]::FromArgb(191, 219, 254)
$lblAttribution.ActiveLinkColor = [Drawing.Color]::White
$lblAttribution.VisitedLinkColor = [Drawing.Color]::FromArgb(191, 219, 254)
$lblAttribution.BackColor = $script:AccentDark
$lblAttribution.Font = New-Object Drawing.Font('Microsoft YaHei UI', 8.5)
$lblAttribution.Add_LinkClicked({ try { [Diagnostics.Process]::Start('https://github.com/mihsian77/MirrorHub') } catch { } })
$header.Controls.Add($lblAttribution)
[void]$layout.Controls.Add($header, 0, 0)

# 1 顶部输入区
$inputCard = New-CardPanel
$inputCard.Size = New-Object Drawing.Size(1150, 120)
$inputCard.Margin = New-Object System.Windows.Forms.Padding(10, 8, 10, 4)
$inputCard.BackColor = $script:Card
$inputCard.Controls.Add((New-Label '项目根链接' 14 13 82 24 $true))
$inputCard.Controls.Add((New-Label '保存文件夹' 14 47 82 24 $true))
$inputCard.Controls.Add((New-Label '自定义代理' 14 81 82 24 $true))
$script:TxtProjectUrl = New-TextBox 100 11 930 28 'https://github.com/f4exb/sdrangel'
$script:TxtProjectUrl.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$script:TxtOutputDir = New-TextBox 100 45 930 28 'D:\下载'
$script:TxtOutputDir.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$script:TxtCustomProxy = New-TextBox 100 79 930 28 ''
$script:TxtCustomProxy.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$script:BtnResolve = New-Button '解析 Release' 1040 11 96 28 $true
$script:BtnResolve.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$script:BtnBrowse = New-Button '浏览…' 1040 45 96 28
$script:BtnBrowse.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$script:BtnAddProxy = New-Button '添加代理' 1040 79 96 28
$script:BtnAddProxy.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$inputCard.Controls.Add($script:TxtProjectUrl); $inputCard.Controls.Add($script:BtnResolve)
$inputCard.Controls.Add($script:TxtOutputDir); $inputCard.Controls.Add($script:BtnBrowse)
$inputCard.Controls.Add($script:TxtCustomProxy); $inputCard.Controls.Add($script:BtnAddProxy)
[void]$layout.Controls.Add($inputCard, 0, 1)

# 2 Tab 页容器：文件目录 | 代理下载
$tabMain = New-Object System.Windows.Forms.TabControl
$tabMain.Dock = [System.Windows.Forms.DockStyle]::Fill
$tabMain.Margin = New-Object System.Windows.Forms.Padding(10, 4, 10, 4)
$tabMain.Font = New-Object Drawing.Font('Microsoft YaHei UI', 10)
$layout.Controls.Add($tabMain, 0, 2)

# --- Tab 1：文件目录（左：Release 版本目录；右：对应文件目录） ---
$tabFiles = New-Object System.Windows.Forms.TabPage
$tabFiles.Text = '文件目录'
$tabFiles.BackColor = $script:Bg
$tabFiles.Padding = New-Object System.Windows.Forms.Padding(6)
$tabMain.TabPages.Add($tabFiles)

$split = New-Object System.Windows.Forms.SplitContainer
$split.Size = New-Object Drawing.Size(1060, 400)
$split.Dock = [System.Windows.Forms.DockStyle]::Fill
$split.Orientation = [System.Windows.Forms.Orientation]::Vertical
$split.SplitterWidth = 6
$split.BackColor = $script:Border
$split.SplitterDistance = 270
$split.Panel1MinSize = 200
$split.Panel2MinSize = 480
$split.Panel1.BackColor = $script:Card
$split.Panel2.BackColor = $script:Card
$tabFiles.Controls.Add($split)

# 左栏：Release 版本目录
$relPanel = $split.Panel1
$script:DgvReleases = New-Grid @('版本', '发布日期') @(0, 88)
$script:DgvReleases.Columns[0].AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
$script:DgvReleases.MultiSelect = $false
$script:DgvReleases.Dock = [System.Windows.Forms.DockStyle]::Fill
$script:DgvReleases.EditMode = [System.Windows.Forms.DataGridViewEditMode]::EditProgrammatically
$relPanel.Controls.Add($script:DgvReleases)
$relBar = New-Object System.Windows.Forms.Panel
# 与右侧文件工具栏高度保持一致（36），确保左右两栏的表格列头严格水平对齐
$relBar.Dock = [System.Windows.Forms.DockStyle]::Top; $relBar.Height = 36; $relBar.BackColor = [Drawing.Color]::FromArgb(250, 251, 253)
$script:LblRelCount = New-Label '点击版本切换右侧文件' 12 8 250 22 $false $script:Muted 8.5
$relBar.Controls.Add($script:LblRelCount)
$relPanel.Controls.Add($relBar)
Add-CardHeader $relPanel 'Release 版本目录' ''

# 右栏：文件目录
$fileCard = $split.Panel2
$script:DgvFiles = New-Grid @('勾选', '文件名', '大小', '下载状态', '状态') @(44, 0, 100, 170, 90)
$script:DgvFiles.Dock = [System.Windows.Forms.DockStyle]::Fill
$fileCard.Controls.Add($script:DgvFiles)
$fileBar = New-Object System.Windows.Forms.Panel
$fileBar.Dock = [System.Windows.Forms.DockStyle]::Top; $fileBar.Height = 36; $fileBar.BackColor = [Drawing.Color]::FromArgb(250, 251, 253)
$script:BtnFilesAll = New-Button '全选' 12 5 58 26
$script:BtnFilesNone = New-Button '全不选' 76 5 66 26
$script:BtnFilesInvert = New-Button '反选' 148 5 58 26
$script:TxtSearch = New-TextBox 214 5 180 26 ''
$script:LblFileStat = New-Label '共 0 个文件' 404 8 360 22 $false $script:Muted 8.5
$fileBar.Controls.Add($script:BtnFilesAll); $fileBar.Controls.Add($script:BtnFilesNone)
$fileBar.Controls.Add($script:BtnFilesInvert); $fileBar.Controls.Add($script:TxtSearch)
$fileBar.Controls.Add($script:LblFileStat)
$fileCard.Controls.Add($fileBar)
Add-CardHeader $fileCard '可下载文件' ''

# --- Tab 2：代理下载（上方：代理测速；底部：开始下载控制区） ---
$tabProxy = New-Object System.Windows.Forms.TabPage
$tabProxy.Text = '代理下载'
$tabProxy.BackColor = $script:Bg
$tabProxy.Padding = New-Object System.Windows.Forms.Padding(6)
$tabMain.TabPages.Add($tabProxy)

$proxyCard = New-Object System.Windows.Forms.Panel
$proxyCard.Dock = [System.Windows.Forms.DockStyle]::Fill
$proxyCard.BackColor = $script:Card
$proxyCard.Margin = New-Object System.Windows.Forms.Padding(0)
$script:DgvProxies = New-Grid @('勾选', '代理', '延迟(ms)', '速度(MB/s)', '状态', '说明') @(44, 210, 84, 100, 130, 0)
$script:DgvProxies.Dock = [System.Windows.Forms.DockStyle]::Fill
$proxyCard.Controls.Add($script:DgvProxies)
$proxyBar = New-Object System.Windows.Forms.Panel
$proxyBar.Dock = [System.Windows.Forms.DockStyle]::Top; $proxyBar.Height = 38; $proxyBar.BackColor = [Drawing.Color]::FromArgb(250, 251, 253)
$script:BtnSpeed = New-Button '开始测速' 12 6 100 26 $true
$script:BtnProxyUpdate = New-Button '更新代理源' 120 6 96 26 $true
$script:BtnProxyAll = New-Button '全选' 224 6 58 26
$script:BtnProxyNone = New-Button '全不选' 290 6 66 26
$script:BtnProxyDel = New-Button '删除所选' 364 6 80 26
$script:BtnProxyClean = New-Button '清理失效代理' 452 6 104 26
$script:LblProxyStat = New-Label '先测连通性，不通自动跳过（不删除）' 566 9 580 22 $false $script:Muted 8.5
$proxyBar.Controls.Add($script:BtnSpeed); $proxyBar.Controls.Add($script:BtnProxyAll)
$proxyBar.Controls.Add($script:BtnProxyNone); $proxyBar.Controls.Add($script:BtnProxyDel)
$proxyBar.Controls.Add($script:BtnProxyClean); $proxyBar.Controls.Add($script:BtnProxyUpdate)
$proxyBar.Controls.Add($script:LblProxyStat)
$proxyCard.Controls.Add($proxyBar)
Add-CardHeader $proxyCard '代理测速' ''

$dlCard = New-Object System.Windows.Forms.Panel
$dlCard.Size = New-Object Drawing.Size(1150, 92)
$dlCard.Dock = [System.Windows.Forms.DockStyle]::Bottom
$dlCard.Height = 92
$dlCard.BackColor = [Drawing.Color]::FromArgb(248, 250, 252)
$dlCard.Controls.Add((New-Label '线程' 14 12 34 24))
$script:NumThreads = New-Numeric 50 10 56 1 60 30
$dlCard.Controls.Add((New-Label '分片MB' 116 12 52 24))
$script:NumChunk = New-Numeric 170 10 56 1 64 2
$dlCard.Controls.Add((New-Label '重试' 236 12 34 24))
$script:NumRetries = New-Numeric 272 10 56 1 50 12
$script:BtnDownload = New-Button '开始下载' 344 8 120 32 $true
$script:BtnStop = New-Button '停止' 474 8 72 32
$script:LblCheckedSummary = New-Label '已勾选 0 个文件' 560 12 576 24 $true $script:Accent 9
$script:LblCheckedSummary.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$script:ProgressBar = New-Object System.Windows.Forms.ProgressBar
$script:ProgressBar.Location = New-Object Drawing.Point(14, 52)
$script:ProgressBar.Size = New-Object Drawing.Size(880, 26)
$script:ProgressBar.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$script:ProgressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
$script:LblProgress = New-Label '就绪' 904 54 232 22 $false $script:Muted 8.5
$script:LblProgress.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$dlCard.Controls.Add($script:NumThreads); $dlCard.Controls.Add($script:NumChunk)
$dlCard.Controls.Add($script:NumRetries); $dlCard.Controls.Add($script:BtnDownload)
$dlCard.Controls.Add($script:BtnStop); $dlCard.Controls.Add($script:ProgressBar)
$dlCard.Controls.Add($script:LblProgress); $dlCard.Controls.Add($script:LblCheckedSummary)
# 底部条加边框线
$dlTopLine = New-Object System.Windows.Forms.Panel
$dlTopLine.Dock = [System.Windows.Forms.DockStyle]::Top; $dlTopLine.Height = 1; $dlTopLine.BackColor = $script:Border
$dlCard.Controls.Add($dlTopLine)

# 先加 Fill 再加 Bottom，保证底部下载控制区不被遮挡
$tabProxy.Controls.Add($proxyCard)
$tabProxy.Controls.Add($dlCard)

# --- Tab 3：历史记录（位于「代理下载」右侧） ---
$tabHistory = New-Object System.Windows.Forms.TabPage
$tabHistory.Text = '历史记录'
$tabHistory.BackColor = $script:Bg
$tabHistory.Padding = New-Object System.Windows.Forms.Padding(6)
$tabMain.TabPages.Add($tabHistory)

$historyCard = New-Object System.Windows.Forms.Panel
$historyCard.Dock = [System.Windows.Forms.DockStyle]::Fill
$historyCard.BackColor = $script:Card
$script:DgvHistory = New-Grid @('项目根链接', '项目简介') @(460, 0)
$script:DgvHistory.Dock = [System.Windows.Forms.DockStyle]::Fill
$script:DgvHistory.MultiSelect = $true
$script:DgvHistory.ReadOnly = $false
$script:DgvHistory.Columns[1].ReadOnly = $false   # 项目简介允许双击编辑
$script:DgvHistory.EditMode = [System.Windows.Forms.DataGridViewEditMode]::EditProgrammatically
$historyCard.Controls.Add($script:DgvHistory)
$historyBar = New-Object System.Windows.Forms.Panel
$historyBar.Dock = [System.Windows.Forms.DockStyle]::Top; $historyBar.Height = 38; $historyBar.BackColor = [Drawing.Color]::FromArgb(250, 251, 253)
$script:BtnHistoryAdd = New-Button '新增' 12 6 72 26 $true
$script:BtnHistoryDel = New-Button '删除所选' 92 6 88 26
$script:LblHistoryStat = New-Label '双击「项目根链接」填入上方输入框；双击「项目简介」可编辑' 192 9 760 22 $false $script:Muted 8.5
$historyBar.Controls.Add($script:BtnHistoryAdd); $historyBar.Controls.Add($script:BtnHistoryDel)
$historyBar.Controls.Add($script:LblHistoryStat)
$historyCard.Controls.Add($historyBar)
Add-CardHeader $historyCard '项目根链接历史记录' ''
$tabHistory.Controls.Add($historyCard)

# 3 日志区（始终位于窗口底部，三个 Tab 下均可见）
$logCard = New-CardPanel
$logCard.Margin = New-Object System.Windows.Forms.Padding(10, 2, 10, 2)
$script:TxtLog = New-Object System.Windows.Forms.TextBox
$script:TxtLog.Dock = [System.Windows.Forms.DockStyle]::Fill
$script:TxtLog.Multiline = $true; $script:TxtLog.ReadOnly = $true
$script:TxtLog.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
$script:TxtLog.BorderStyle = [System.Windows.Forms.BorderStyle]::None
$script:TxtLog.BackColor = [Drawing.Color]::FromArgb(250, 251, 253)
$script:TxtLog.Font = New-Object Drawing.Font('Consolas', 9)
$logCard.Controls.Add($script:TxtLog)
Add-CardHeader $logCard '运行日志' ''
[void]$layout.Controls.Add($logCard, 0, 3)

# 4 状态栏
$script:StatusBar = New-Object System.Windows.Forms.StatusStrip
$script:StatusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
$script:StatusLabel.Text = '就绪'
[void]$script:StatusBar.Items.Add($script:StatusLabel)
[void]$layout.Controls.Add($script:StatusBar, 0, 4)

# --- 状态与配置 ---
function Add-LogText {
  param([string]$Text)
  $ts = (Get-Date).ToString('HH:mm:ss')
  [void]$script:TxtLog.AppendText("[$ts] $Text`r`n")
  if ($script:TxtLog.TextLength -gt 200000) { $script:TxtLog.Clear() }
}

function Flush-PendingDownloadWarn {
  if (-not $script:PendingDownloadWarn) { return }
  if ($script:Phase -ne 'idle' -or $null -ne $script:Active -or $script:PendingVersionClick) { return }
  $msg = $script:PendingDownloadWarn
  $script:PendingDownloadWarn = ''
  [System.Windows.Forms.MessageBox]::Show($form, $msg, '续传提示', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
}

function Get-HistoryKey {
  param([string]$Url)
  return ([string]$Url).Trim().TrimEnd('/').ToLower()
}

function Refresh-HistoryGrid {
  $script:SuppressHistoryEdit = $true
  try {
    $script:DgvHistory.Rows.Clear()
    foreach ($h in $script:History) {
      $idx = $script:DgvHistory.Rows.Add([string]$h.url, [string]$h.description)
      $script:DgvHistory.Rows[$idx].Tag = $h
    }
  } finally { $script:SuppressHistoryEdit = $false }
  $script:LblHistoryStat.Text = ("共 {0} 条历史记录 · 双击「项目根链接」填入上方输入框；双击「项目简介」可编辑" -f $script:History.Count)
}

function Add-HistoryEntry {
  param([string]$Url, [string]$Description = '')
  $u = ([string]$Url).Trim()
  if (-not $u) { return $false }
  $key = Get-HistoryKey $u
  $exists = @($script:History | Where-Object { $_.key -eq $key })[0]
  if ($exists) {
    if ($Description -and -not $exists.description) { $exists.description = ([string]$Description).Trim(); Refresh-HistoryGrid; Save-State }
    return $false
  }
  $script:History = @([pscustomobject]@{ key = $key; url = $u; description = ([string]$Description).Trim() }) + @($script:History)
  Refresh-HistoryGrid
  Save-State
  return $true
}

function Load-History {
  $script:History = @()
  $sdoc = Get-JsonFromFile $script:StatePath
  if ($sdoc) {
    foreach ($h in @(Get-Field $sdoc 'history' @())) {
      $u = ([string](Get-Field $h 'url' '')).Trim()
      if (-not $u) { continue }
      $k = Get-HistoryKey $u
      if (@($script:History | Where-Object { $_.key -eq $k }).Count -gt 0) { continue }
      $script:History += [pscustomobject]@{ key = $k; url = $u; description = [string](Get-Field $h 'description' '') }
    }
  }
  Refresh-HistoryGrid
}

# 界面状态（项目、参数、历史记录）；代理列表与测速状态统一保存在 proxies.json
function Save-State {
  try {
    $doc = [ordered]@{
      schema = 2
      projectUrl = $script:TxtProjectUrl.Text.Trim()
      outputDir = $script:TxtOutputDir.Text.Trim()
      threads = [int]$script:NumThreads.Value
      chunkMb = [int]$script:NumChunk.Value
      retries = [int]$script:NumRetries.Value
      history = @($script:History | ForEach-Object {
        [ordered]@{ url = [string]$_.url; description = [string]$_.description }
      })
    }
    [IO.File]::WriteAllText($script:StatePath, ($doc | ConvertTo-Json -Depth 8), $script:Utf8)
  } catch { }
}

# 代理配置 + 历史测速状态整合保存
function Save-Proxies {
  try {
    $doc = [ordered]@{
      schema = 2
      updatedAt = (Get-Date).ToString('yyyy-MM-dd')
      attribution = '节点数据部分来自 MirrorHub (MIT, https://github.com/mihsian77/MirrorHub)；可自由增删。'
      usage = 'url 为代理前缀，最终地址 = url + 原始 GitHub URL；url 为空表示直连。'
      proxies = @($script:Proxies | ForEach-Object {
        [ordered]@{
          name = [string]$_.name; url = [string]$_.url
          api = [bool]$_.api; enabled = [bool]$_.enabled
          custom = [bool](Get-Field $_ 'custom' $false)
          note = [string](Get-Field $_ 'note' '')
        }
      })
      speedResults = @($script:SpeedResults.Values | ForEach-Object {
        [ordered]@{
          name = [string]$_.name; url = [string]$_.url
          connOk = [bool]$_.connOk; skipped = [bool]$_.skipped; ok = [bool]$_.ok
          speed = [double]$_.speed; latencyMs = [int]$_.latencyMs
          status = [string]$_.status; err = [string]$_.err
        }
      })
    }
    [IO.File]::WriteAllText($script:ProxiesPath, ($doc | ConvertTo-Json -Depth 8), $script:Utf8)
  } catch { }
}

function Load-ProxiesAndState {
  $pdoc = Get-JsonFromFile $script:ProxiesPath
  $sdoc = Get-JsonFromFile $script:StatePath
  # 按 url（忽略大小写与末尾斜杠）去重，避免手工编辑配置产生重复节点
  $dedup = @{}
  $script:Proxies = @()
  foreach ($p in @(Get-Field $pdoc 'proxies' @())) {
    $k = ([string](Get-Field $p 'url' '')).Trim().TrimEnd('/').ToLower()
    if ($dedup.ContainsKey($k)) { continue }
    $dedup[$k] = $true
    $script:Proxies += $p
  }
  # 一次性迁移：旧版 gh-downloader.json 中的自定义代理与测速结果合并进 proxies.json
  $migrated = $false
  foreach ($cp in @(Get-Field $sdoc 'customProxies' @())) {
    $nm = [string](Get-Field $cp 'name' '')
    $rawUrl = [string](Get-Field $cp 'url' '')
    $u = $rawUrl.Trim().TrimEnd('/').ToLower()
    if ($nm -and -not $dedup.ContainsKey($u) -and -not @($script:Proxies | Where-Object { $_.name -eq $nm }).Count) {
      $dedup[$u] = $true
      $script:Proxies += [pscustomobject]@{ name = $nm; url = $rawUrl; api = [bool](Get-Field $cp 'api' $true); enabled = [bool](Get-Field $cp 'enabled' $true); custom = $true; note = '用户自定义代理' }
      $migrated = $true
    }
  }
  $script:SpeedResults = @{}
  foreach ($sr in (@(Get-Field $pdoc 'speedResults' @()) + @(Get-Field $sdoc 'speedResults' @()))) {
    $u = [string](Get-Field $sr 'url' '')
    if (-not $u) { continue }
    $script:SpeedResults[$u] = [pscustomobject]@{
      name = [string](Get-Field $sr 'name' '')
      url = $u
      connOk = [bool](Get-Field $sr 'connOk' $false)
      skipped = [bool](Get-Field $sr 'skipped' $false)
      ok = [bool](Get-Field $sr 'ok' $false)
      speed = [double](Get-Field $sr 'speed' 0)
      latencyMs = [int](Get-Field $sr 'latencyMs' -1)
      status = [string](Get-Field $sr 'status' '')
      err = [string](Get-Field $sr 'err' '')
    }
  }
  if ($sdoc -and ($sdoc.PSObject.Properties['customProxies'] -or $sdoc.PSObject.Properties['speedResults'])) {
    $migrated = $true
  }
  if ($sdoc) {
    if (Get-Field $sdoc 'projectUrl' '') { $script:TxtProjectUrl.Text = [string]$sdoc.projectUrl }
    if (Get-Field $sdoc 'outputDir' '') { $script:TxtOutputDir.Text = [string]$sdoc.outputDir }
    if ((Get-Field $sdoc 'threads' 0) -ge 1) { $script:NumThreads.Value = [int]$sdoc.threads }
    if ((Get-Field $sdoc 'chunkMb' 0) -ge 1) { $script:NumChunk.Value = [int]$sdoc.chunkMb }
    if ((Get-Field $sdoc 'retries' 0) -ge 1) { $script:NumRetries.Value = [int]$sdoc.retries }
  }
  # 先加载历史记录再保存，避免迁移时把历史清空
  Load-History
  Refresh-ProxyGrid
  if ($migrated) { Save-Proxies; Save-State; Add-LogText '已将旧版 gh-downloader.json 中的代理与测速状态迁移至 proxies.json' }
}

function Get-ProxyRowStatus {
  param($Sp)
  if (-not $Sp) { return @('—', '—', '未测') }
  $lat = if ($Sp.latencyMs -ge 0) { [string]$Sp.latencyMs } else { '—' }
  $spd = if ($Sp.ok) { [string][Math]::Round([double]$Sp.speed, 2) } else { '—' }
  $sta = if ($Sp.ok) { '正常' } elseif ($Sp.skipped) { [string]$Sp.status } else { '测速失败' }
  return @($lat, $spd, $sta)
}

function Update-ProxyStatLabel {
  $en = @($script:Proxies | Where-Object { $_.enabled }).Count
  $script:LblProxyStat.Text = "共 $($script:Proxies.Count) 个代理，已勾选 $en 个 · 不通自动跳过（不删除）"
}

function Refresh-ProxyGrid {
  $script:SuppressProxyStat = $true
  try {
    $script:DgvProxies.Rows.Clear()
    foreach ($p in $script:Proxies) {
      $key = [string]$p.url
      $sp = if ($script:SpeedResults.ContainsKey($key)) { $script:SpeedResults[$key] } else { $null }
      $c = Get-ProxyRowStatus $sp
      $idx = $script:DgvProxies.Rows.Add([bool]$p.enabled, [string]$p.name, $c[0], $c[1], $c[2], [string](Get-Field $p 'note' ''))
      $row = $script:DgvProxies.Rows[$idx]
      $row.Tag = $p
      if ($sp) {
        if (-not $sp.ok) { $row.Cells[4].Style.ForeColor = $script:Red }
        elseif ([double]$sp.speed -ge 1.5) { $row.Cells[4].Style.ForeColor = $script:Green }
      }
    }
  } finally { $script:SuppressProxyStat = $false }
  Update-ProxyStatLabel
}

function Update-ProxyGridRowByUrl {
  param($Url)
  foreach ($row in $script:DgvProxies.Rows) {
    if ($row.Tag -and [string]$row.Tag.url -eq [string]$Url) {
      $sp = if ($script:SpeedResults.ContainsKey([string]$Url)) { $script:SpeedResults[[string]$Url] } else { $null }
      $c = Get-ProxyRowStatus $sp
      $row.Cells[2].Value = $c[0]; $row.Cells[3].Value = $c[1]; $row.Cells[4].Value = $c[2]
      $row.Cells[4].Style.ForeColor = if ($sp -and $sp.ok) { $(if ([double]$sp.speed -ge 1.5) { $script:Green } else { $script:Text }) } else { $script:Red }
      break
    }
  }
}

function Get-CheckedFiles {
  $sel = @()
  foreach ($tag in @($script:ReleaseAssetsCache.Keys)) {
    $list = $script:ReleaseAssetsCache[$tag]
    if (-not $list) { continue }
    foreach ($a in @($list)) {
      $k = "${tag}|$($a.Name)"
      if ($script:FileCheckState.ContainsKey($k) -and $script:FileCheckState[$k]) { $sel += $a }
    }
  }
  return $sel
}

function Update-FileStat {
  if ($script:SuppressFileStat) { return }
  $selCur = 0; $sum = [int64]0
  foreach ($a in $script:Assets) {
    $k = "$($script:CurrentTag)|$($a.Name)"
    if ($script:FileCheckState.ContainsKey($k) -and $script:FileCheckState[$k]) { $selCur++; $sum += [int64]$a.Size }
  }
  $script:LblFileStat.Text = ("当前版本 {0} 个文件 · 已选 {1} 个（{2}）" -f $script:Assets.Count, $selCur, (Format-SizeText $sum))
  $selAll = @(Get-CheckedFiles)
  $sumAll = [int64]0
  foreach ($f in $selAll) { $sumAll += [int64]$f.Size }
  $script:LblCheckedSummary.Text = ("已勾选 {0} 个文件（合计 {1}）· 在「文件目录」页勾选/切换版本" -f $selAll.Count, (Format-SizeText $sumAll))
}

function Clear-AllFileChecks {
  # 点击版本号时清空所有版本的勾选状态，避免旧版本残留勾选被一并下载
  foreach ($k in @($script:FileCheckState.Keys)) { $script:FileCheckState[$k] = $false }
  $script:SuppressFileStat = $true
  try {
    foreach ($r in $script:DgvFiles.Rows) { $r.Cells[0].Value = $false }
  } finally { $script:SuppressFileStat = $false }
  Update-FileStat
}

function Get-FileStatusText {
  param([string]$Tag, [string]$Name, [string]$SaveName = '', [int64]$Size = 0)
  $stateKey = Get-FileStateKey $Tag $Name
  if ($script:FileStatusMap.ContainsKey($stateKey)) { return $script:FileStatusMap[$stateKey] }
  $outDir = $script:TxtOutputDir.Text.Trim()
  if (-not $outDir) { return '未下载' }
  $fn = if ($SaveName) { $SaveName } else { $Name }
  $target = Join-Path $outDir $fn
  if ($Size -le 0) {
    # 大小未知的 Source code：仅凭文件存在不足以判定完成，需完成标记 + 归档完整性校验
    $targetLen = if (Test-Path -LiteralPath $target -PathType Leaf) { (Get-Item -LiteralPath $target).Length } else { [int64]0 }
    $doneMark = $target + '.done'
    $markLen = [int64]0
    if (Test-Path -LiteralPath $doneMark -PathType Leaf) {
      try { $markLen = [int64](([IO.File]::ReadAllText($doneMark, $script:Utf8)).Trim()) } catch { }
    }
    if ($targetLen -gt 0 -and (($markLen -eq $targetLen) -or -not (Test-Path -LiteralPath ($target + '.chunklog')))) {
      if (Test-CompletedArchive $target $fn) { return '下载完成' }
    }
    if ($targetLen -gt 0 -and ((Test-Path -LiteralPath ($target + '.chunklog')) -or (Test-Path -LiteralPath ($target + '.url')) -or (Test-Path -LiteralPath $doneMark))) {
      # 清理本程序中断留下的源码包残留，避免被误认为已完成
      Remove-Item -LiteralPath $target, $doneMark, ($target + '.chunklog'), ($target + '.url') -Force -ErrorAction SilentlyContinue
    }
    return '未下载'
  }
  if (Test-Path -LiteralPath ($target + '.parts.json')) { return '可续传' }
  if (Test-Path -LiteralPath $target -PathType Leaf) { return '下载完成' }
  return '未下载'
}

function Find-FileRow {
  param([string]$Tag, [string]$Name, [string]$SaveName = '')
  foreach ($r in $script:DgvFiles.Rows) {
    $a = $r.Tag
    if ($null -eq $a) { continue }
    if ([string]$a.Name -ne $Name) { continue }
    if ($Tag -and $script:CurrentTag -ne $Tag) { continue }
    if ($SaveName -and ([string](Get-Field $a 'SaveName' '')) -ne $SaveName) { continue }
    return $r
  }
  return $null
}

function Refresh-FileGrid {
  $script:SuppressFileStat = $true
  try {
    $script:DgvFiles.Rows.Clear()
    $filter = $script:TxtSearch.Text.Trim()
    foreach ($a in $script:Assets) {
      $name = [string]$a.Name
      if ($filter -and $name -notmatch [regex]::Escape($filter)) { continue }
      $assetTag = if ([string](Get-Field $a 'Tag' '')) { [string]$a.Tag } else { $script:CurrentTag }
      $key = Get-FileStateKey $assetTag $name
      if (-not $script:FileCheckState.ContainsKey($key)) { $script:FileCheckState[$key] = $false }
      $bytes = if ($script:FileBytesMap.ContainsKey($key)) { [double]$script:FileBytesMap[$key] } else { [double]0 }
      $bps = if ($script:FileSpeedMap.ContainsKey($key)) { [double]$script:FileSpeedMap[$key] } else { [double]0 }
      $progressShow = Format-FileProgressText $bytes $bps
      $sizeShow = if ([double]$a.Size -gt 0) { Format-SizeText ([double]$a.Size) } else { '未知' }
      $statusShow = Get-FileStatusText $assetTag $name ([string](Get-Field $a 'SaveName' '')) ([int64]$a.Size)
      $idx = $script:DgvFiles.Rows.Add([bool]$script:FileCheckState[$key], $name, $sizeShow, $progressShow, $statusShow)
      $script:DgvFiles.Rows[$idx].Tag = $a
    }
  } finally { $script:SuppressFileStat = $false }
  Update-FileStat
}

function Set-CurrentTag {
  param([string]$Tag, [switch]$Force)
  if (-not $Tag) { return }
  if (-not $Force -and $Tag -eq $script:CurrentTag) { return }
  $script:CurrentTag = $Tag
  # 同步左侧选中行
  $script:SuppressReleaseSelect = $true
  try {
    foreach ($row in $script:DgvReleases.Rows) {
      $sel = ($row.Tag -and [string]$row.Tag.tag -eq $Tag)
      $row.Selected = $sel
      if ($sel) { $script:DgvReleases.CurrentCell = $row.Cells[0] }
    }
  } finally { $script:SuppressReleaseSelect = $false }

  if ($script:ReleaseAssetsCache.ContainsKey($Tag)) {
    $script:Assets = @($script:ReleaseAssetsCache[$Tag])
    Refresh-FileGrid
    $script:LblFileStat.Text = ("当前版本 {0} 个文件 · 已选 0 个（0 B）" -f $script:Assets.Count)
    Add-LogText ("版本 {0}：已清空勾选，文件列表来自缓存（{1} 个），无需等待" -f $Tag, $script:Assets.Count)
  } else {
    $script:Assets = @()
    Refresh-FileGrid
    $script:LblFileStat.Text = "正在加载 $Tag 的文件列表…"
    $script:StatusLabel.Text = "正在加载 $Tag 的文件列表…"
    if ($script:Phase -eq 'idle') { Start-AssetsWorker $Tag }
  }
}

function Set-Busy {
  param([bool]$Busy, [string]$PhaseName = '')
  $script:Phase = if ($Busy) { $PhaseName } else { 'idle' }
  $script:BtnResolve.Enabled = -not $Busy
  $script:BtnSpeed.Enabled = -not $Busy
  # 仅加载版本目录（assets）时仍允许直接开始下载已勾选文件（会自动中止目录预加载），无需手动点「停止」
  $script:BtnDownload.Enabled = (-not $Busy) -or ($PhaseName -eq 'assets')
  $script:BtnAddProxy.Enabled = -not $Busy
  $script:BtnProxyDel.Enabled = -not $Busy
  $script:BtnProxyClean.Enabled = -not $Busy
  $script:BtnProxyUpdate.Enabled = -not $Busy
  $script:BtnHistoryAdd.Enabled = -not $Busy
  $script:BtnHistoryDel.Enabled = -not $Busy
  $script:BtnStop.Enabled = $Busy
}

function Start-HelperWorker {
  param([string]$Kind, $Request)
  $wd = Join-Path ([IO.Path]::GetTempPath()) ('ghdl-' + [Guid]::NewGuid().ToString('N').Substring(0, 10))
  New-Item -ItemType Directory -Force -Path $wd | Out-Null
  $reqPath = Join-Path $wd 'request.json'
  $progPath = Join-Path $wd 'progress.ndjson'
  [IO.File]::WriteAllText($reqPath, ($Request | ConvertTo-Json -Depth 12), $script:Utf8)
  [IO.File]::WriteAllText($progPath, '', $script:Utf8)
  $psi = New-Object System.Diagnostics.ProcessStartInfo
  $psi.FileName = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
  $psi.Arguments = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', ('"' + $script:ScriptPath + '"'), '-Worker', '-RequestFile', ('"' + $reqPath + '"'), '-ProgressFile', ('"' + $progPath + '"')) -join ' '
  $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
  $p = [Diagnostics.Process]::Start($psi)
  return [pscustomobject]@{ Kind = $Kind; Process = $p; ProgPath = $progPath; WorkDir = $wd; Off = [int64]0; Partial = ''; Done = $false; Result = $null; Error = ''; StartTime = (Get-Date) }
}

function Stop-HelperWorker {
  if (-not $script:Active) { return }
  try { taskkill /T /F /PID $script:Active.Process.Id 2>$null | Out-Null } catch { }
  try { if (-not $script:Active.Process.HasExited) { $script:Active.Process.Kill() } } catch { }
  try { Remove-Item -LiteralPath $script:Active.WorkDir -Recurse -Force -ErrorAction SilentlyContinue } catch { }
  $script:Active = $null
}

# 文件列表已刷新：立刻结束目录加载任务，不等待竞速代理的残留后台请求超时
function Complete-ListWorker {
  if ($script:Active) { $script:Active.Done = $true }
  Stop-HelperWorker
  Set-Busy $false
  $script:ProgressBar.Value = 0
  $script:StatusLabel.Text = '就绪'
}

function Start-AssetsWorker {
  param([string]$Tag)
  if ($script:Phase -ne 'idle' -or -not $Tag) { return }
  Set-Busy $true 'assets'
  Add-LogText ("正在通过代理加载版本 {0} 的文件列表（上限 {1} 秒，完成后立即结束任务）…" -f $Tag, $script:ResolveTimeoutSec)
  $script:Active = Start-HelperWorker -Kind 'assets' -Request ([ordered]@{
    action = 'assets'; owner = $script:Owner; repo = $script:Repo; tag = $Tag; proxies = @(Get-EnabledProxies); extraProxies = @(Get-ExtraProxies); maxSeconds = $script:ResolveTimeoutSec
  })
}

function Get-ExtraProxies {
  # 未勾选的代理作为解析目录时的备用源（Worker 优先使用勾选源，失败后再自动尝试这些备用源）
  return @($script:Proxies | Where-Object { -not $_.enabled } | ForEach-Object {
    [ordered]@{ name = [string]$_.name; url = [string]$_.url; api = [bool]$_.api; enabled = $false; speed = 0.0 }
  })
}

function Get-EnabledProxies {
  return @($script:Proxies | Where-Object { $_.enabled } | ForEach-Object {
    $sp = if ($script:SpeedResults.ContainsKey([string]$_.url)) { $script:SpeedResults[[string]$_.url] } else { $null }
    $st = if ($null -eq $sp) { 'unknown' } elseif ($sp.ok) { 'ok' } else { 'bad' }
    [ordered]@{
      name = [string]$_.name; url = [string]$_.url
      api = [bool]$_.api; enabled = $true; custom = [bool](Get-Field $_ 'custom' $false)
      speed = if ($sp -and $sp.ok) { [double]$sp.speed } else { 0.0 }
      state = $st
    }
  })
}

function Handle-WorkerEvent {
  param($Ev)
  $t = [string]$Ev.type
  switch ($t) {
    'log' {
      Add-LogText ([string]$Ev.text)
    }
    'progress' {
      $script:ProgressBar.Value = [Math]::Max(0, [Math]::Min(100, [int]$Ev.percent))
      $script:LblProgress.Text = [string]$Ev.message
      $script:StatusLabel.Text = ("[{0}] {1}" -f $Ev.stage, $Ev.message)
    }
    'result' {
      $d = $Ev.data
      $kind = if ($script:Active) { $script:Active.Kind } else { '' }
      switch ($kind) {
        'resolve' {
          $script:Owner = [string]$d.owner
          $script:Repo = [string]$d.repo
          $script:Releases = @($d.releases)
          $script:ReleaseAssetsCache = @{}
          $script:FileCheckState = @{}
          $script:FileSpeedMap = @{}
          $script:FileStatusMap = @{}
          $script:FileBytesMap = @{}
          $tag = [string]$d.defaultTag
          $script:ReleaseAssetsCache[$tag] = @($d.assets)
          # 同步项目简介到历史记录
          $desc = ([string](Get-Field $d 'description' '')).Trim()
          if ($desc) {
            $hk = Get-HistoryKey $script:TxtProjectUrl.Text
            $hit = @($script:History | Where-Object { $_.key -eq $hk })[0]
            if ($hit -and -not ([string]$hit.description).Trim()) {
              $hit.description = $desc
              Refresh-HistoryGrid; Save-State
            }
          }
          $script:LblRelCount.Text = ("共 {0} 个版本（含预发布），点击左侧切换" -f $script:Releases.Count)
          $script:SuppressReleaseSelect = $true
          try {
            $script:DgvReleases.Rows.Clear()
            foreach ($r in $script:Releases) {
              $pub = [string]$r.publishedAt
              $pubShort = if ($pub.Length -ge 10) { $pub.Substring(0, 10) } else { $pub }
              $tagText = [string]$r.tag
              if ($r.isLatest) { $tagText = "$tagText ★最新" }
              elseif ($r.prerelease) { $tagText = "$tagText (预发布)" }
              $idx = $script:DgvReleases.Rows.Add($tagText, $pubShort)
              $script:DgvReleases.Rows[$idx].Tag = $r
            }
          } finally { $script:SuppressReleaseSelect = $false }
          $script:CurrentTag = ''
          Set-CurrentTag $tag -Force
          Add-LogText ("解析完成：共 {0} 个版本，默认显示最新版本 {1}（{2} 个文件）" -f $script:Releases.Count, $tag, $script:Assets.Count)
          # 首次解析加载文件列表时清空默认勾选，列表就绪即立刻结束版本加载
          Clear-AllFileChecks
          Complete-ListWorker
        }
        'assets' {
          $atag = [string]$d.tag
          $script:ReleaseAssetsCache[$atag] = @($d.assets)
          if ($script:CurrentTag -eq $atag) {
            $script:Assets = @($d.assets)
            Refresh-FileGrid
          }
          Add-LogText ("版本 {0} 文件列表加载完成：{1} 个（任务已结束）" -f $atag, @($d.assets).Count)
          if ($atag -eq $script:CurrentTag) { Clear-AllFileChecks }
          Complete-ListWorker
        }
        'speedtest' {
          foreach ($r in @($d.results)) { $script:SpeedResults[[string]$r.url] = $r }
          Refresh-ProxyGrid
          $ok = @($d.results | Where-Object { $_.ok }).Count
          $skip = @($d.results | Where-Object { $_.skipped }).Count
          $fail = @($d.results).Count - $ok - $skip
          Add-LogText ("测速结束：可用 {0}，测速失败 {1}，无法连接/超时跳过 {2}（已自动跳过且未删除代理；如需清理可手动点击「清理失效代理」）" -f $ok, $fail, $skip)
          $script:StatusLabel.Text = "测速完成：可用 $ok，跳过 $skip（未删除代理）"
          Save-Proxies
        }
        'update-proxies' {
          $existing = @{}
          foreach ($p in $script:Proxies) { $existing[([string]$p.url).Trim().TrimEnd('/').ToLower()] = $true }
          $addCount = 0
          foreach ($n in @($d.nodes)) {
            if (-not $n -or -not $n.url) { continue }
            $k = ([string]$n.url).Trim().TrimEnd('/').ToLower()
            if ($existing.ContainsKey($k)) { continue }
            $existing[$k] = $true
            $script:Proxies += [pscustomobject]@{
              name = [string]$n.name; url = [string]$n.url
              api = [bool]$n.api; enabled = $true
              custom = [bool](Get-Field $n 'custom' $false)
              note = [string]$n.note
            }
            $addCount++
          }
          Save-Proxies
          Refresh-ProxyGrid
          Add-LogText ("代理源更新完成（拉取通道：{0}，MirrorHub 更新时间：{1}）：新增可用代理 {2} 个，本地不可达跳过 {3} 个；当前列表共 {4} 个代理" -f $d.via, $d.updatedAt, $addCount, $d.skippedLocal, $script:Proxies.Count)
          $script:StatusLabel.Text = "代理源已更新：新增 $addCount 个可用代理"
        }
        'download' {
          Add-LogText ("下载结束：完成 {0}，跳过 {1}，未完成 {2}" -f $d.downloaded, $d.skipped, @($d.failed).Count)
          Refresh-ProxyGrid
          Save-Proxies
          if (@($d.failed).Count -gt 0) {
            # 延迟到任务收尾、Set-Busy $false 之后弹出，避免模态窗口阻塞状态复位
            $script:PendingDownloadWarn = ("有 {0} 个文件未完成，断点已保留。`r`n重新勾选可用代理后再点「开始下载」即可续传，不会覆盖已完成分片。" -f @($d.failed).Count)
          }
        }
      }
    }
    'speed' {
      $r = $Ev.item
      $script:SpeedResults[[string]$r.url] = $r
      Update-ProxyGridRowByUrl ([string]$r.url)
      if ($r.ok) { Add-LogText ("  · {0}：{1:N2} MB/s（{2} ms）" -f $r.name, [double]$r.speed, [int]$r.latencyMs) }
      elseif ($r.skipped) { Add-LogText ("  · {0}：{1}，跳过测速（{2}）" -f $r.name, $r.status, $r.err) }
      else { Add-LogText ("  · {0}：测速失败（{1}）" -f $r.name, [string]$r.err) }
    }
    'link-speed' {
      # 用大文件下载中的真实吞吐修正代理测速结果，让后续下载与 Source code 优选直接受益
      $u = [string]$Ev.url
      if ($u -and $script:SpeedResults.ContainsKey($u) -and [double]$Ev.speed -gt 0) {
        $script:SpeedResults[$u].speed = [double]$Ev.speed
      }
    }
    'file-start' {
      $n = [string]$Ev.name
      $evTag = [string](Get-Field $Ev 'tag' '')
      $evSave = [string](Get-Field $Ev 'saveName' '')
      $stateKey = Get-FileStateKey $evTag $n
      $script:FileBytesMap[$stateKey] = [double](Get-Field $Ev 'bytes' 0)
      $script:FileSpeedMap[$stateKey] = 0.0
      $script:FileStatusMap[$stateKey] = '正在下载'
      $row = Find-FileRow $evTag $n $evSave
      if ($row) {
        $row.Cells[3].Value = Format-FileProgressText ([double]$script:FileBytesMap[$stateKey]) 0
        $row.Cells[4].Value = '正在下载'
      }
      Add-LogText ("[{0}/{1}] 开始 / 续传：{2}（{3}）" -f $Ev.index, $Ev.total, $n, (Format-SizeText ([double]$Ev.size)))
    }
    'file-speed' {
      $n = [string]$Ev.name
      if (-not $n) { return }
      $evTag = [string](Get-Field $Ev 'tag' '')
      $evSave = [string](Get-Field $Ev 'saveName' '')
      $stateKey = Get-FileStateKey $evTag $n
      if ($Ev.PSObject.Properties['bytes']) { $script:FileBytesMap[$stateKey] = [double]$Ev.bytes }
      $bps = [double](Get-Field $Ev 'bps' 0)
      if ($bps -gt 0) { $script:FileSpeedMap[$stateKey] = $bps }
      $curBps = if ($script:FileSpeedMap.ContainsKey($stateKey)) { [double]$script:FileSpeedMap[$stateKey] } else { 0 }
      $row = Find-FileRow $evTag $n $evSave
      if ($row) { $row.Cells[3].Value = Format-FileProgressText ([double]$script:FileBytesMap[$stateKey]) $curBps }
    }
    'file-skip' {
      $n = [string]$Ev.name
      $evTag = [string](Get-Field $Ev 'tag' '')
      $evSave = [string](Get-Field $Ev 'saveName' '')
      $stateKey = Get-FileStateKey $evTag $n
      $script:FileStatusMap[$stateKey] = '下载完成'
      $script:FileBytesMap[$stateKey] = [double](Get-Field $Ev 'bytes' 0)
      $row = Find-FileRow $evTag $n $evSave
      if ($row) {
        $row.Cells[3].Value = Format-FileProgressText ([double]$script:FileBytesMap[$stateKey]) 0
        $row.Cells[4].Value = '下载完成'
      }
    }
    'file-done' {
      $n = [string]$Ev.name
      $evTag = [string](Get-Field $Ev 'tag' '')
      $evSave = [string](Get-Field $Ev 'saveName' '')
      $stateKey = Get-FileStateKey $evTag $n
      $script:FileStatusMap[$stateKey] = '下载完成'
      if ($Ev.PSObject.Properties['bytes']) { $script:FileBytesMap[$stateKey] = [double]$Ev.bytes }
      $bps = [double](Get-Field $Ev 'bps' 0)
      if ($bps -gt 0) { $script:FileSpeedMap[$stateKey] = $bps }
      $curBps = if ($script:FileSpeedMap.ContainsKey($stateKey)) { [double]$script:FileSpeedMap[$stateKey] } else { 0 }
      $row = Find-FileRow $evTag $n $evSave
      if ($row) {
        $row.Cells[3].Value = Format-FileProgressText ([double]$script:FileBytesMap[$stateKey]) $curBps
        $row.Cells[4].Value = '下载完成'
      }
      Add-LogText ("完成：{0}" -f $n)
    }
    'file-error' {
      $fn = [string]$Ev.name
      $evTag = [string](Get-Field $Ev 'tag' '')
      $evSave = [string](Get-Field $Ev 'saveName' '')
      $stateKey = Get-FileStateKey $evTag $fn
      $asset = @($script:Assets | Where-Object { $_.Name -eq $fn })[0]
      $saveName = if ($evSave) { $evSave } elseif ($asset) { [string](Get-Field $asset 'SaveName' '') } else { '' }
      if (-not $saveName) { $saveName = $fn }
      $outDir = $script:TxtOutputDir.Text.Trim()
      $st = if ($outDir -and (Test-Path -LiteralPath (Join-Path $outDir ($saveName + '.parts.json')))) { '可续传' } else { '未下载' }
      $script:FileStatusMap[$stateKey] = $st
      $script:FileSpeedMap[$stateKey] = 0.0
      $script:FileBytesMap[$stateKey] = [double](Get-Field $Ev 'bytes' 0)
      $row = Find-FileRow $evTag $fn $saveName
      if ($row) {
        $row.Cells[3].Value = Format-FileProgressText ([double]$script:FileBytesMap[$stateKey]) 0
        $row.Cells[4].Value = $st
      }
    }
    'error' {
      Add-LogText ("[错误] $($Ev.message)")
      if ($script:Active) { $script:Active.Error = [string]$Ev.message }
    }
  }
}

function Read-WorkerEventLines {
  param($W)
  if (-not (Test-Path -LiteralPath $W.ProgPath)) { return }
  $fi = Get-Item -LiteralPath $W.ProgPath
  if ($fi.Length -le $W.Off) { return }
  $fs = [IO.File]::Open($W.ProgPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
  try {
    [void]$fs.Seek($W.Off, [IO.SeekOrigin]::Begin)
    $sr = New-Object IO.StreamReader($fs, $script:Utf8)
    $txt = $sr.ReadToEnd(); $sr.Dispose()
    $W.Off = $fi.Length
    $raw = $W.Partial + $txt
    $lines = $raw -split "`n"
    $W.Partial = $lines[-1]
    for ($i = 0; $i -lt $lines.Count - 1; $i++) {
      $ln = $lines[$i].TrimEnd("`r")
      if (-not $ln.Trim()) { continue }
      $ev = Get-JsonFromText $ln
      if ($ev) { Handle-WorkerEvent $ev }
    }
  } finally { $fs.Dispose() }
}

function Read-WorkerEvents {
  if (-not $script:Active) {
    # 状态自愈：若界面处于忙碌但没有后台任务，自动恢复按钮可用（避免必须先点「停止」才能继续）
    if ($script:Phase -ne 'idle') {
      Set-Busy $false
      Add-LogText '[状态恢复] 未检测到后台任务，已自动恢复「开始下载」按钮可用'
    }
    return
  }
  $w = $script:Active

  # 测速硬性兜底（比 maxSec 多留 1 秒；即使子进程卡死也保证结束；只跳过超时代理，不删除任何代理）
  $spdLimitSec = [int]$script:SpeedTestMaxSec + 1
  if ($w.Kind -eq 'speedtest' -and ((Get-Date) - $w.StartTime).TotalSeconds -gt $spdLimitSec) {
    $spdMax = [int]$script:SpeedTestMaxSec
    foreach ($p in @($script:Proxies)) {
      $u = [string]$p.url
      if (-not $script:SpeedResults.ContainsKey($u)) {
        $script:SpeedResults[$u] = [pscustomobject]@{ name = [string]$p.name; url = $u; connOk = $false; skipped = $true; ok = $false; speed = 0.0; latencyMs = -1; status = '超时(已跳过)' }
      }
    }
    Stop-HelperWorker
    Set-Busy $false
    $script:ProgressBar.Value = 0
    $script:StatusLabel.Text = "测速已结束（${spdMax} 秒上限，未删除代理）"
    Refresh-ProxyGrid
    Save-Proxies
    $okCnt = @($script:SpeedResults.Values | Where-Object { $_.ok }).Count
    Add-LogText ("测速达到 $spdMax 秒上限已结束：未完成项已按超时跳过（未删除任何代理），当前测速正常 $okCnt 个")
    return
  }

  # 解析 Release / 版本文件加载超时保护（Worker 上限 50s，预留 3s 收尾）
  if (($w.Kind -eq 'resolve' -or $w.Kind -eq 'assets') -and ((Get-Date) - $w.StartTime).TotalSeconds -gt ([int]$script:ResolveTimeoutSec + 3)) {
    $tSec = [int]$script:ResolveTimeoutSec
    $kindName = $w.Kind
    Stop-HelperWorker
    Set-Busy $false
    $script:ProgressBar.Value = 0
    $script:StatusLabel.Text = "解析超时（${tSec} 秒上限）"
    Add-LogText ("解析超过 $tSec 秒未完成已终止：直连与候选代理源均未能返回结果，请检查网络或稍后重试。")
    if ($kindName -eq 'assets' -and $script:CurrentTag -and -not $script:ReleaseAssetsCache.ContainsKey($script:CurrentTag)) {
      $script:LblFileStat.Text = "加载 $script:CurrentTag 超时，可点击「解析 Release」重试"
    }
    return
  }

  # 更新代理源超时保护（最长 50 秒）
  if ($w.Kind -eq 'update-proxies' -and ((Get-Date) - $w.StartTime).TotalSeconds -gt 50) {
    Stop-HelperWorker
    Set-Busy $false
    $script:ProgressBar.Value = 0
    $script:StatusLabel.Text = '更新代理源超时'
    Add-LogText '更新代理源超时已结束，请检查网络后重试。'
    return
  }

  Read-WorkerEventLines $w
  if ($w.Process.HasExited) {
    # 子进程退出后再读一次尾部事件，随后清理；禁止递归调用自身
    Start-Sleep -Milliseconds 100
    Read-WorkerEventLines $w
    if (-not $w.Done) {
      $w.Done = $true
      $err = $w.Error
      $kind = $w.Kind
      try { Remove-Item -LiteralPath $w.WorkDir -Recurse -Force -ErrorAction SilentlyContinue } catch { }
      $script:Active = $null
      Set-Busy $false
      $script:ProgressBar.Value = 0
      $script:StatusLabel.Text = '就绪'
      if ($err) {
        Add-LogText ("[$kind] 失败：$err")
        if ($kind -eq 'assets' -and $script:CurrentTag -and -not $script:ReleaseAssetsCache.ContainsKey($script:CurrentTag)) {
          $script:LblFileStat.Text = "加载 $script:CurrentTag 失败：$err"
        }
      } elseif ($kind -eq 'assets' -and $script:CurrentTag -and -not $script:ReleaseAssetsCache.ContainsKey($script:CurrentTag)) {
        Start-AssetsWorker $script:CurrentTag
      }
    }
  }
}

# --- 事件绑定 ---
$script:BtnResolve.Add_Click({
  if ($script:Phase -ne 'idle') { return }
  $url = $script:TxtProjectUrl.Text.Trim()
  if (-not $url) { [System.Windows.Forms.MessageBox]::Show($form, '请填写 GitHub 项目根链接。', '提示') | Out-Null; return }
  # 不在历史记录中则自动添加（同时会持久化）
  $added = Add-HistoryEntry $url
  if ($added) { Add-LogText ("已自动加入历史记录：$url") }
  Save-State
  Set-Busy $true 'resolve'
  Add-LogText ("解析项目 Release 版本列表（上限 {0} 秒，链接不可达自动切换可用代理源）：{1}" -f $script:ResolveTimeoutSec, $url)
  $script:Active = Start-HelperWorker -Kind 'resolve' -Request ([ordered]@{
    action = 'resolve'; projectUrl = $url
    proxies = @(Get-EnabledProxies); extraProxies = @(Get-ExtraProxies); maxSeconds = $script:ResolveTimeoutSec
  })
})

$script:BtnBrowse.Add_Click({
  $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
  $dlg.Description = '选择文件保存文件夹'
  $dlg.SelectedPath = $script:TxtOutputDir.Text.Trim()
  if ($dlg.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
    $script:TxtOutputDir.Text = $dlg.SelectedPath; Save-State
  }
})

$script:TxtProjectUrl.Add_Leave({ Save-State })
$script:TxtOutputDir.Add_Leave({ Save-State })
$script:NumThreads.Add_ValueChanged({ if ($script:UiReady) { Save-State } })
$script:NumChunk.Add_ValueChanged({ if ($script:UiReady) { Save-State } })
$script:NumRetries.Add_ValueChanged({ if ($script:UiReady) { Save-State } })

$script:BtnAddProxy.Add_Click({
  $raw = $script:TxtCustomProxy.Text.Trim()
  if (-not $raw) { return }
  $url = $raw.Replace('{url}', '').TrimEnd('/')
  if ($url -and $url -notmatch '^https?://') { $url = 'https://' + $url }
  $name = if ($url) { ([Uri]$url).Host } else { '自定义代理' }
  if (@($script:Proxies | Where-Object { $_.url -eq $url }).Count -gt 0) {
    [System.Windows.Forms.MessageBox]::Show($form, "该代理已存在：$name", '提示') | Out-Null; return
  }
  $script:Proxies += [pscustomobject]@{ name = $name; url = $url; api = $true; enabled = $true; custom = $true; note = '用户自定义代理' }
  $script:TxtCustomProxy.Clear()
  Refresh-ProxyGrid; Save-Proxies; Save-State
  Add-LogText "已添加自定义代理：$name（建议先测速验证）"
})

# 文件勾选状态记录（跨版本切换保留勾选结果）
$script:BtnFilesAll.Add_Click({
  foreach ($a in $script:Assets) { $script:FileCheckState["$($script:CurrentTag)|$($a.Name)"] = $true }
  foreach ($r in $script:DgvFiles.Rows) { $r.Cells[0].Value = $true }
  Update-FileStat
})
$script:BtnFilesNone.Add_Click({
  foreach ($a in $script:Assets) { $script:FileCheckState["$($script:CurrentTag)|$($a.Name)"] = $false }
  foreach ($r in $script:DgvFiles.Rows) { $r.Cells[0].Value = $false }
  Update-FileStat
})
$script:BtnFilesInvert.Add_Click({
  foreach ($a in $script:Assets) {
    $k = "$($script:CurrentTag)|$($a.Name)"
    $cur = if ($script:FileCheckState.ContainsKey($k)) { [bool]$script:FileCheckState[$k] } else { $true }
    $script:FileCheckState[$k] = -not $cur
  }
  Refresh-FileGrid
})
$script:TxtSearch.Add_TextChanged({ Refresh-FileGrid })
$script:DgvFiles.Add_CellValueChanged({
  if ($_.ColumnIndex -lt 0 -or $_.RowIndex -lt 0) { return }
  if ($script:DgvFiles.Columns[$_.ColumnIndex].Name -eq '勾选' -and -not $script:SuppressFileStat) {
    $row = $script:DgvFiles.Rows[$_.RowIndex]
    if ($row.Tag) {
      $script:FileCheckState["$($script:CurrentTag)|$($row.Tag.Name)"] = [bool]$row.Cells[0].Value
      Update-FileStat
    }
  }
})
$script:DgvFiles.Add_CurrentCellDirtyStateChanged({
  if ($script:DgvFiles.IsCurrentCellDirty) { $script:DgvFiles.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit) }
})
# 鼠标点击勾选列即切换（单击即时生效）
$script:DgvFiles.Add_CellContentClick({
  if ($_.ColumnIndex -ge 0 -and $_.RowIndex -ge 0 -and $script:DgvFiles.Columns[$_.ColumnIndex].Name -eq '勾选') {
    $script:DgvFiles.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
  }
})

# 左侧 Release 版本点击：立刻清空勾选并显示空列表，无缓存则直接代理加载，列表更新完成即结束任务
function Invoke-ReleaseVersionClick {
  param([string]$Tag)
  if (-not $Tag) { return }
  # 合并同一次鼠标点击的 SelectionChanged + CellClick（150ms）
  $now = [Environment]::TickCount
  if ($Tag -eq $script:LastClickTag -and ($now - $script:LastClickTick) -lt 150) { return }
  $script:LastClickTag = $Tag
  $script:LastClickTick = $now
  Clear-AllFileChecks
  if ($script:Active -and $script:Active.Kind -eq 'assets') {
    # 上一次目录加载还未结束：立刻中止，最新点击优先
    Stop-HelperWorker
    Set-Busy $false
  }
  if ($script:Active) {
    # 下载/测速/更新代理等非目录任务进行中：只记一个待加载版本号，不打断当前任务
    $script:PendingVersionClick = $Tag
    Add-LogText ("点击版本 {0}：当前有「{1}」任务进行中，待结束后自动加载该文件列表" -f $Tag, $script:Active.Kind)
    return
  }
  $script:PendingVersionClick = ''
  Add-LogText ("点击版本 {0}：已清空勾选并刷新可下载文件列表" -f $Tag)
  if ($Tag -eq $script:CurrentTag -and -not $script:ReleaseAssetsCache.ContainsKey($Tag)) {
    Set-CurrentTag $Tag -Force
  } else {
    Set-CurrentTag $Tag
  }
}
$script:DgvReleases.Add_SelectionChanged({
  if ($script:SuppressReleaseSelect) { return }
  if ($script:DgvReleases.SelectedRows.Count -eq 0) { return }
  $r = $script:DgvReleases.SelectedRows[0].Tag
  if ($r -and $r.tag) { Invoke-ReleaseVersionClick ([string]$r.tag) }
})
$script:DgvReleases.Add_CellClick({
  if ($_.RowIndex -ge 0 -and $script:DgvReleases.Rows[$_.RowIndex].Tag) {
    Invoke-ReleaseVersionClick ([string]$script:DgvReleases.Rows[$_.RowIndex].Tag.tag)
  }
})

$script:DgvProxies.Add_CellValueChanged({
  if ($script:SuppressProxyStat) { return }
  if ($_.ColumnIndex -ge 0 -and $_.RowIndex -ge 0 -and $script:DgvProxies.Columns[$_.ColumnIndex].Name -eq '勾选') {
    $row = $script:DgvProxies.Rows[$_.RowIndex]
    if ($row.Tag) { $row.Tag.enabled = [bool]$row.Cells[0].Value }
    Save-Proxies; Save-State
    Update-ProxyStatLabel
  }
})
$script:DgvProxies.Add_CurrentCellDirtyStateChanged({
  if ($script:DgvProxies.IsCurrentCellDirty) { $script:DgvProxies.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit) }
})
$script:DgvProxies.Add_CellContentClick({
  if ($_.ColumnIndex -ge 0 -and $_.RowIndex -ge 0 -and $script:DgvProxies.Columns[$_.ColumnIndex].Name -eq '勾选') {
    $script:DgvProxies.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
  }
})
$script:BtnProxyAll.Add_Click({ foreach ($r in $script:DgvProxies.Rows) { $r.Cells[0].Value = $true; $r.Tag.enabled = $true }; Save-Proxies; Save-State; Refresh-ProxyGrid })
$script:BtnProxyNone.Add_Click({ foreach ($r in $script:DgvProxies.Rows) { $r.Cells[0].Value = $false; $r.Tag.enabled = $false }; Save-Proxies; Save-State; Refresh-ProxyGrid })
$script:BtnProxyDel.Add_Click({
  # 仅删除当前选中的行，避免未选中时误删全部已勾选代理
  $rm = @($script:DgvProxies.SelectedRows | ForEach-Object { $_.Tag } | Where-Object { $_ })
  if ($rm.Count -eq 0) {
    [System.Windows.Forms.MessageBox]::Show($form, '请先用鼠标点击选中要删除的代理行（按住 Ctrl 可多选），再点「删除所选」。', '提示') | Out-Null
    return
  }
  foreach ($x in $rm) { $script:Proxies = @($script:Proxies | Where-Object { $_ -ne $x }) }
  Refresh-ProxyGrid; Save-Proxies; Save-State
  Add-LogText ("已手动删除选中的 {0} 个代理配置" -f $rm.Count)
})
$script:BtnProxyUpdate.Add_Click({
  if ($script:Phase -ne 'idle') { return }
  Set-Busy $true 'update-proxies'
  Add-LogText '开始从 MirrorHub 拉取已验证代理节点并合并…'
  $script:StatusLabel.Text = '正在更新代理源…'
  $script:Active = Start-HelperWorker -Kind 'update-proxies' -Request ([ordered]@{
    action = 'update-proxies'
    existingUrls = @($script:Proxies | ForEach-Object { [string]$_.url })
    proxies = @(Get-EnabledProxies)
  })
})
function Test-IsOfficialFallback {
  param($ProxyObj)
  if (-not $ProxyObj) { return $false }
  $note = [string](Get-Field $ProxyObj 'note' '')
  if ($note -like '*官方备用域*') { return $true }
  $u = [string](Get-Field $ProxyObj 'url' '')
  try { if ($u -and ([Uri]$u).Host -eq 'gh-proxy.org') { return $true } } catch { }
  return $false
}

$script:BtnProxyClean.Add_Click({
  $badUrls = @($script:SpeedResults.Keys | Where-Object { $sp = $script:SpeedResults[$_]; $sp -and -not $sp.ok } | ForEach-Object { [string]$_ })
  # 官方备用域（gh-proxy.org）始终保留，不参与清理
  $rmList = @($script:Proxies | Where-Object { ($badUrls -contains [string]$_.url) -and -not (Test-IsOfficialFallback $_) })
  $keptOfficial = @($script:Proxies | Where-Object { ($badUrls -contains [string]$_.url) -and (Test-IsOfficialFallback $_) }).Count
  if ($rmList.Count -eq 0) {
    $tip = if ($keptOfficial -gt 0) { "失效代理中仅包含官方备用域（gh-proxy.org），已按要求始终保留。" } else { '暂无已测出的失效代理（可先点击「开始测速」）。' }
    [System.Windows.Forms.MessageBox]::Show($form, $tip, '提示') | Out-Null
    return
  }
  $before = $script:Proxies.Count
  $rmUrls = @($rmList | ForEach-Object { [string]$_.url })
  $script:Proxies = @($script:Proxies | Where-Object { $rmUrls -notcontains [string]$_.url })
  $rmCount = $before - $script:Proxies.Count
  foreach ($u in $rmUrls) { if ($script:SpeedResults.ContainsKey($u)) { $script:SpeedResults.Remove($u) } }
  Refresh-ProxyGrid; Save-Proxies; Save-State
  $keepMsg = if ($keptOfficial -gt 0) { "（官方备用域 $keptOfficial 个已保留）" } else { '' }
  Add-LogText "已手动清理 $rmCount 个测速失败/无法连接的代理$keepMsg"
})

# --- 历史记录 Tab 事件 ---
$script:BtnHistoryAdd.Add_Click({
  if ($script:Phase -ne 'idle') { return }
  $dlg = New-Object System.Windows.Forms.Form
  $dlg.Text = '新增历史记录'; $dlg.Size = New-Object Drawing.Size(560, 150)
  $dlg.MinimumSize = $dlg.Size
  $dlg.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
  $dlg.BackColor = $script:Bg
  $dlg.Font = New-Object Drawing.Font('Microsoft YaHei UI', 9)
  $dlg.Controls.Add((New-Label '项目根链接' 14 14 80 24 $true))
  $txt = New-TextBox 100 12 424 28 $script:TxtProjectUrl.Text.Trim()
  $txt.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
  $dlg.Controls.Add($txt)
  $btnOk = New-Button '确定' 364 62 76 28 $true
  $btnOk.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right
  $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
  $btnCancel = New-Button '取消' 448 62 76 28
  $btnCancel.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right
  $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
  $dlg.Controls.Add($btnOk); $dlg.Controls.Add($btnCancel)
  $dlg.AcceptButton = $btnOk; $dlg.CancelButton = $btnCancel
  if ($dlg.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
    $u = $txt.Text.Trim()
    if (-not $u) { return }
    if (Add-HistoryEntry $u) { Add-LogText ("已手动新增历史记录：$u") }
    else { [System.Windows.Forms.MessageBox]::Show($form, "该链接已在历史记录中：$u", '提示') | Out-Null }
  }
})
$script:BtnHistoryDel.Add_Click({
  $rm = @($script:DgvHistory.SelectedRows | ForEach-Object { $_.Tag } | Where-Object { $_ })
  if ($rm.Count -eq 0) {
    [System.Windows.Forms.MessageBox]::Show($form, '请先用鼠标点击选中要删除的历史记录行（按住 Ctrl 可多选），再点「删除所选」。', '提示') | Out-Null
    return
  }
  foreach ($x in $rm) { $script:History = @($script:History | Where-Object { $_ -ne $x }) }
  Refresh-HistoryGrid; Save-State
  Add-LogText ("已手动删除 {0} 条历史记录" -f $rm.Count)
})
$script:DgvHistory.Add_CellDoubleClick({
  if ($_.RowIndex -lt 0 -or $_.ColumnIndex -lt 0) { return }
  $row = $script:DgvHistory.Rows[$_.RowIndex]
  if ($_.ColumnIndex -eq 0) {
    $u = [string]$row.Cells[0].Value
    $script:TxtProjectUrl.Text = $u
    Save-State
    Add-LogText ("已从历史记录填入项目根链接：$u")
  } elseif ($_.ColumnIndex -eq 1) {
    $script:DgvHistory.BeginEdit($true)
  }
})
$script:DgvHistory.Add_CellValueChanged({
  if ($script:SuppressHistoryEdit) { return }
  if ($_.RowIndex -ge 0 -and $_.ColumnIndex -eq 1 -and $script:DgvHistory.Rows[$_.RowIndex].Tag) {
    $script:DgvHistory.Rows[$_.RowIndex].Tag.description = [string]$script:DgvHistory.Rows[$_.RowIndex].Cells[1].Value
    Save-State
  }
})

$script:BtnSpeed.Add_Click({
  if ($script:Phase -ne 'idle') { return }
  $allCached = @()
  foreach ($k in $script:ReleaseAssetsCache.Keys) { $allCached += @($script:ReleaseAssetsCache[$k]) }
  $poolAssets = if ($script:Assets.Count -gt 0) { @($script:Assets) } else { $allCached }
  $probe = @($poolAssets | Where-Object { [double]$_.Size -ge 4MB -and $_.Name -notmatch '(?i)\.(txt|sha256)$' } | Sort-Object Size -Descending | Select-Object -First 1)
  if (-not $probe) { $probe = @($poolAssets | Sort-Object Size -Descending | Select-Object -First 1) }
  if ($probe.Count -eq 0) {
    [System.Windows.Forms.MessageBox]::Show($form, '请先在「文件目录」页解析 Release 版本以获取测速基准文件。', '提示') | Out-Null
    return
  }
  $enabled = @(Get-EnabledProxies)
  if ($enabled.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show($form, '请先勾选至少一个代理。', '提示') | Out-Null; return }
  Set-Busy $true 'speedtest'
  Add-LogText ("开始测速：基准 {0}（{1}），候选代理 {2} 个，先测连通性（不通直接跳过），总时长不超过 {3} 秒" -f $probe[0].Name, (Format-SizeText ([double]$probe[0].Size)), $enabled.Count, $script:SpeedTestMaxSec)
  $script:Active = Start-HelperWorker -Kind 'speedtest' -Request ([ordered]@{
    action = 'speedtest'; proxies = $enabled; probeUrl = $probe[0].Url; probeBytes = $script:ProbeBytes; maxSeconds = $script:SpeedTestMaxSec
  })
})

$script:BtnDownload.Add_Click({
  if ($script:Phase -ne 'idle' -and $script:Phase -ne 'assets') { return }
  if ($script:Phase -eq 'assets') {
    # 正在预加载某版本目录时直接开始下载：自动取消预加载，避免必须先点「停止」
    Stop-HelperWorker
    $script:PendingVersionClick = ''
    Add-LogText '已中止版本目录预加载，转为执行下载任务'
  }
  $sel = @(Get-CheckedFiles)
  if ($sel.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show($form, '请先在「文件目录」页勾选至少一个文件。', '提示') | Out-Null; return }
  $outDir = $script:TxtOutputDir.Text.Trim()
  if (-not $outDir) { [System.Windows.Forms.MessageBox]::Show($form, '请填写保存文件夹。', '提示') | Out-Null; return }
  $enabled = @(Get-EnabledProxies)
  if ($enabled.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show($form, '请至少勾选一个代理。', '提示') | Out-Null; return }
  Save-State
  # 显式构造每个文件的独立条目，避免多文件被折叠/合并
  $fileList = New-Object System.Collections.Generic.List[object]
  $seenFile = @{}
  foreach ($a in $sel) {
    $fn = [IO.Path]::GetFileName(([string]$a.Name).Trim())
    $u = ([string]$a.Url).Trim()
    if (-not $fn -or -not $u) { continue }
    $k = "$fn|$u"
    if ($seenFile.ContainsKey($k)) { continue }
    $seenFile[$k] = $true
    $urls = @()
    foreach ($cu in @(Get-Field $a 'Urls' @())) {
      $s = ([string]$cu).Trim()
      if ($s -and $urls -notcontains $s) { $urls += $s }
    }
    $saveName = [IO.Path]::GetFileName(([string](Get-Field $a 'SaveName' '')).Trim())
    if (-not $saveName) { $saveName = $fn }
    $fileList.Add([pscustomobject]@{ Name = $fn; Tag = [string](Get-Field $a 'Tag' ''); SaveName = $saveName; Size = [int64]$a.Size; Url = $u; Urls = $urls; Sha256 = [string]$a.Sha256 })
  }
  if ($fileList.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show($form, '勾选的文件信息不完整，请重新解析 Release。', '提示') | Out-Null; return }
  $sum = [int64](($fileList | Measure-Object -Property Size -Sum).Sum)
  Add-LogText ("开始下载 {0} 个文件（{1}），线程 {2}，分片 {3}MB；已存在的分片将自动续传" -f $fileList.Count, (Format-SizeText $sum), $script:NumThreads.Value, $script:NumChunk.Value)
  Add-LogText ("目标文件：{0}" -f (($fileList | ForEach-Object { $_.Name }) -join '、'))
  $req = [ordered]@{
    action = 'download'
    outputDir = $outDir
    proxies = $enabled
    threads = [int]$script:NumThreads.Value
    chunkMb = [int]$script:NumChunk.Value
    retries = [int]$script:NumRetries.Value
    files = @($fileList.ToArray())
  }
  # 仅在校验通过且后台进程成功启动后才置忙碌，避免校验失败时按钮永久不可用
  try {
    $script:Active = Start-HelperWorker -Kind 'download' -Request $req
    if (-not $script:Active -or $null -eq $script:Active.Process) { throw '后台下载进程未启动' }
    Set-Busy $true 'download'
  } catch {
    $script:Active = $null
    Set-Busy $false
    Add-LogText ("[错误] 启动下载任务失败：$($_.Exception.Message)")
    [System.Windows.Forms.MessageBox]::Show($form, "启动下载任务失败：$($_.Exception.Message)", '错误', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
  }
})

$script:BtnStop.Add_Click({
  if ($script:Phase -eq 'idle') { return }
  Add-LogText '正在停止…已完成分片已保存，下次可续传'
  foreach ($r in $script:DgvFiles.Rows) {
    if ([string]$r.Cells[4].Value -eq '正在下载') {
      $fn = [string]$r.Cells[1].Value
      $asset = @($script:Assets | Where-Object { $_.Name -eq $fn })[0]
      $saveName = [string](Get-Field $asset 'SaveName' '')
      if (-not $saveName) { $saveName = $fn }
      $outDir = $script:TxtOutputDir.Text.Trim()
      $st = if ($outDir -and (Test-Path -LiteralPath (Join-Path $outDir ($saveName + '.parts.json')))) { '可续传' } else { '未下载' }
      $r.Cells[4].Value = $st
      $script:FileStatusMap[(Get-FileStateKey $script:CurrentTag $fn)] = $st
    }
  }
  Stop-HelperWorker
  Set-Busy $false
  $script:ProgressBar.Value = 0
  $script:StatusLabel.Text = '已停止（可续传）'
})

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 220
$timer.Add_Tick({
  try {
    Read-WorkerEvents
    if ($script:PendingVersionClick -and $script:Phase -eq 'idle' -and -not $script:Active) {
      $t = $script:PendingVersionClick
      $script:PendingVersionClick = ''
      $script:LastClickTag = ''
      Invoke-ReleaseVersionClick $t
    }
    Flush-PendingDownloadWarn
  }
  catch { Add-LogText ("[界面异常] $($_.Exception.Message)"); Stop-HelperWorker; Set-Busy $false }
})
$timer.Start()
$form.Add_FormClosing({
  if ($script:Phase -ne 'idle') { Stop-HelperWorker }
  $timer.Stop()
  Save-Proxies; Save-State
})

# --- 初始化 ---
Load-ProxiesAndState
Set-Busy $false
$script:UiReady = $true
$script:LblFileStat.Text = '尚未解析（请点击上方「解析 Release」）'
Add-LogText ("就绪：已加载上次代理测速结果 {0} 条；点击「解析 Release」加载目录并自动记入历史记录；点击任意版本号即可加载该版本的文件列表。" -f $script:SpeedResults.Count)
[void]$form.ShowDialog()
