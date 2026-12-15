<#
  天气数据.ps1 —— 为指定日期段准备天气数据
  来源优先级：
    智能：天气缓存.json → 历史天气提取.xlsx → 2345历史天气（在线），有缓存时最快
    自动：2345历史天气（在线） → 历史天气提取.xlsx → 天气缓存.json
    在线：2345历史天气 → 历史天气提取.xlsx → 天气缓存.json
    本地：历史天气提取.xlsx → 天气缓存.json
    缓存：只读天气缓存.json
  回写：提供 -缓存文件 且来源不是「缓存」时，把本次新取到的日期补进缓存（不覆盖已有日期）
  输出：天数数据.json（施工日记 rj / 监理日志 jl，工作内容全部留空）+ 天气明细.csv
#>
param(
  [Parameter(Mandatory=$true)][string]$开始,
  [Parameter(Mandatory=$true)][string]$结束,
  [string]$跳过 = '',
  [ValidateSet('智能', '自动', '在线', '本地', '缓存')][string]$来源 = '自动',
  [string]$缓存文件 = '',
  [string]$历史文件 = '',
  [Parameter(Mandatory=$true)][string]$输出,
  [string]$明细Csv = '',
  [int]$区域ID = 60338,
  [switch]$严格,
  [switch]$全部重取
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
$WEEK_CN = @('周日', '周一', '周二', '周三', '周四', '周五', '周六')

# ---------------------------------------------------------------- 基础函数
function Parse-DateEx {
  param([string]$s)
  $t = ('' + $s).Trim()
  $t = $t -replace '[／/]', '-'
  $t = $t -replace '年', '-' -replace '月', '-' -replace '日', ''
  $t = ($t -replace '\.', '-').Trim()
  foreach ($fmt in @('yyyy-M-d', 'yyyy-MM-dd', 'yyyy-M-d H:m:s', 'yyyy-MM-dd HH:mm:ss')) {
    $d = [datetime]::MinValue
    $ok = [datetime]::TryParseExact($t, $fmt, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$d)
    if ($ok) { return $d.Date }
  }
  throw ('无法识别的日期：' + $s)
}

function Split-Wind {
  param([string]$w)
  $t = ('' + $w).Trim() -replace '\s', ''
  $force = ''
  $m = [regex]::Match($t, '(\d+(?:-\d+)?级)')
  if ($m.Success) { $force = $m.Groups[1].Value }
  elseif ($t -match '微风') { $force = '微风' }
  $dir = ''
  $m2 = [regex]::Match($t, '^([东南西北]+)风')
  if ($m2.Success) { $dir = $m2.Groups[1].Value }
  elseif ($t -match '无持续风向') { $dir = '无持续' }
  return @{ dir = $dir; force = $force }
}

function Join-WindText {
  param([string]$dir, [string]$force)
  if ($dir -eq '无持续') {
    if ($force) { return ('无持续风向 ' + $force) }
    return '无持续风向'
  }
  if ($dir -and $force) { return ($dir + '风 ' + $force) }
  if ($dir) { return ($dir + '风') }
  if ($force) { return $force }
  return ''
}

function Split-Wx {
  param([string]$wx)
  $t = ('' + $wx).Trim()
  $parts = @($t -split '~' | Where-Object { $_ -ne '' } | ForEach-Object { $_.Trim() })
  if ($parts.Count -eq 0) { return @{ am = ''; pm = '' } }
  return @{ am = $parts[0]; pm = $parts[$parts.Count - 1] }
}

function Unescape-Xml {
  param([string]$s)
  if ($null -eq $s) { return '' }
  return ($s -replace '&lt;', '<' -replace '&gt;', '>' -replace '&quot;', '"' -replace '&apos;', "'" -replace '&amp;', '&')
}

# ---------------------------------------------------------------- 在线：2345 历史天气
function Get-OnlineMonth {
  param([int]$年, [int]$月)
  $url = 'https://tianqi.2345.com/Pc/GetHistory?areaInfo%5BareaId%5D=' + $区域ID +
         '&areaInfo%5BareaType%5D=2&date%5Byear%5D=' + $年 + '&date%5Bmonth%5D=' + $月
  $hdr = @{ 'User-Agent' = $UA; 'Referer' = ('https://tianqi.2345.com/wea_history/' + $区域ID + '.htm') }
  $resp = Invoke-WebRequest -Uri $url -Headers $hdr -UseBasicParsing -TimeoutSec 40
  $bytes = $resp.RawContentStream.ToArray()
  $text = [System.Text.Encoding]::UTF8.GetString($bytes)
  if ($text -notmatch '^\s*[{[]') {
    $text2 = [System.Text.Encoding]::GetEncoding(936).GetString($bytes)
    if ($text2 -match '^\s*[{[]') { $text = $text2 }
  }
  # 2345 反爬（滑块验证）时会返回 HTML 页面，此处给出明确提示
  if ($text -notmatch '^\s*[{[]') {
    if ($text -match '安全验证|滑块|验证码|captcha') {
      throw '2345 触发了安全验证（滑块），在线历史天气暂时不可用'
    }
    throw ('返回内容不是 JSON（前 60 字：' + $text.Substring(0, [Math]::Min(60, $text.Length)) + '）')
  }
  $j = $text | ConvertFrom-Json
  $out = @{}
  $data = [string]$j.data
  if (-not $data) { return $out }
  foreach ($m in [regex]::Matches($data, '<tr[^>]*>(.*?)</tr>', 'Singleline')) {
    $tds = [regex]::Matches($m.Groups[1].Value, '<td[^>]*>(.*?)</td>', 'Singleline')
    if ($tds.Count -lt 5) { continue }
    $cells = @()
    foreach ($td in $tds) {
      $v = $td.Groups[1].Value -replace '<[^>]+>', ''
      $v = $v -replace '&nbsp;', ' '
      $cells += $v.Trim()
    }
    if ($cells[0] -notmatch '^(\d{4})-(\d{1,2})-(\d{1,2})') { continue }
    $iso = '{0:d4}-{1:d2}-{2:d2}' -f [int]$Matches[1], [int]$Matches[2], [int]$Matches[3]
    $hi = $cells[1] -replace '[^0-9\-]', ''
    $lo = $cells[2] -replace '[^0-9\-]', ''
    $wx = $cells[3].Trim()
    $wind = $cells[4] -replace '\s', ''
    if ($hi -match '^-?\d{1,2}$' -and $lo -match '^-?\d{1,2}$' -and $wx) {
      $out[$iso] = @{ hi = $hi; lo = $lo; wx = $wx; wind = $wind }
    }
  }
  return $out
}

function Get-OnlineDays {
  param([string[]]$日期列表)
  $out = @{}
  $months = @($日期列表 | ForEach-Object { $_.Substring(0, 7) } | Sort-Object -Unique)
  $fail = 0
  foreach ($ym in $months) {
    $y = [int]$ym.Substring(0, 4); $m = [int]$ym.Substring(5, 2)
    $got = $null
    for ($try = 1; $try -le 2; $try++) {
      try { $got = Get-OnlineMonth -年 $y -月 $m; break }
      catch {
        # 注意：此处必须用 Write-Host，不能用 Write-Output
        # （Write-Output 会混入函数返回值，导致 $omap 变成数组而非哈希表）
        if ($try -ge 2) { Write-Host ('[警告] 在线取 ' + $ym + ' 失败：' + $_.Exception.Message) } else { Start-Sleep -Seconds 2 }
      }
    }
    if ($got) { foreach ($k in $got.Keys) { $out[$k] = $got[$k] } }
    else { $fail++ }
    # 连续 6 个月都取不到 → 判定在线源不可用，提前退出（避免几百次无效请求）
    if ($fail -ge 6) {
      Write-Host ('[天气] 在线源连续 ' + $fail + ' 个月取不到数据，已停止在线抓取（改用本地/缓存）')
      break
    }
  }
  return $out
}

# ---------------------------------------------------------------- 本地：历史天气提取.xlsx
function Get-XlsxWeather {
  param([string]$路径)
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $out = @{}
  if (-not (Test-Path -LiteralPath $路径)) { return $out }  $zip = [System.IO.Compression.ZipFile]::OpenRead($路径)
  try {
    $entries = @{}
    foreach ($e in $zip.Entries) { $entries[$e.FullName] = $e }
    $readEntry = {
      param($name)
      $e = $entries[$name]
      if ($null -eq $e) { return $null }
      $st = $e.Open()
      $sr = New-Object System.IO.StreamReader($st, [System.Text.Encoding]::UTF8)
      try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
    }

    $shared = New-Object System.Collections.ArrayList
    $ssXml = & $readEntry 'xl/sharedStrings.xml'
    if ($ssXml) {
      foreach ($si in [regex]::Matches($ssXml, '<si>(.*?)</si>', 'Singleline')) {
        $t = ''
        foreach ($tm in [regex]::Matches($si.Groups[1].Value, '<t[^>]*>(.*?)</t>', 'Singleline')) { $t += $tm.Groups[1].Value }
        [void]$shared.Add((Unescape-Xml $t))
      }
    }

    $wbXml = & $readEntry 'xl/workbook.xml'
    $relsXml = & $readEntry 'xl/_rels/workbook.xml.rels'
    $rels = @{}
    if ($relsXml) {
      foreach ($m in [regex]::Matches($relsXml, 'Id="([^"]+)"[^>]*Target="([^"]+)"')) {
        $rels[$m.Groups[1].Value] = $m.Groups[2].Value
      }
    }
    $sheets = @()
    if ($wbXml) {
      foreach ($m in [regex]::Matches($wbXml, '<sheet[^>]*name="([^"]+)"[^>]*r:id="(rId\d+)"')) {
        $sheets += , @($m.Groups[1].Value, $m.Groups[2].Value)
      }
    }

    $baseDate = [datetime]::new(1899, 12, 30)
    foreach ($sh in $sheets) {
      $tgt = $rels[$sh[1]]
      if (-not $tgt) { continue }
      if ($tgt -match '^/') { $tgt = $tgt.TrimStart('/') } else { $tgt = 'xl/' + ($tgt -replace '^\./', '') }
      $tgt = $tgt -replace 'xl/xl/', 'xl/'
      $sheetXml = & $readEntry $tgt
      if (-not $sheetXml) {
        $sheetNameOnly = $tgt.Split('/')[-1]
        foreach ($k in $entries.Keys) { if ($k.EndsWith($sheetNameOnly)) { $sheetXml = & $readEntry $k; break } }
      }
      if (-not $sheetXml) { continue }

      foreach ($rm in [regex]::Matches($sheetXml, '<row[^>]*r="(\d+)"[^>]*>(.*?)</row>', 'Singleline')) {
        $cells = @{}
        foreach ($cm in [regex]::Matches($rm.Groups[2].Value, '<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', 'Singleline')) {
          $col = $cm.Groups[1].Value
          $attrs = $cm.Groups[2].Value
          $inner = $cm.Groups[3].Value
          $val = ''
          if ($attrs -match 't="s"') {
            $vm = [regex]::Match($inner, '<v>(\d+)</v>')
            if ($vm.Success) { $idx = [int]$vm.Groups[1].Value; if ($idx -lt $shared.Count) { $val = $shared[$idx] } }
          } elseif ($attrs -match 't="inlineStr"') {
            $tm = [regex]::Match($inner, '<t[^>]*>(.*?)</t>', 'Singleline')
            if ($tm.Success) { $val = (Unescape-Xml $tm.Groups[1].Value) }
          } else {
            $vm = [regex]::Match($inner, '<v>(.*?)</v>', 'Singleline')
            if ($vm.Success) { $val = $vm.Groups[1].Value }
          }
          $cells[$col] = $val
        }
        if ($cells.Count -eq 0) { continue }

        # --- 选日期：带星期的文本日期 / Excel 序列号（以序列号为准）
        $textDates = @()
        $serialDate = $null
        foreach ($col in ($cells.Keys | Sort-Object)) {
          $v = '' + $cells[$col]
          if (-not $v) { continue }
          if ($v -match '周[一二三四五六日末]|星期[一二三四五六日天]') {
            $dm = [regex]::Match($v, '(\d{4})[-/年\.](\d{1,2})[-/月\.](\d{1,2})')
            if ($dm.Success) {
              try { $textDates += , @($col, [datetime]::new([int]$dm.Groups[1].Value, [int]$dm.Groups[2].Value, [int]$dm.Groups[3].Value)) } catch {}
            }
          }
          if ($v -match '^[45]\d{4}(\.0*)?$') {
            if ($null -eq $serialDate) { $serialDate = $baseDate.AddDays([int][double]$v) }
          }
        }
        $chosen = $null
        if ($serialDate) {
          $hit = @($textDates | Where-Object { $_[1] -eq $serialDate })
          if ($hit.Count -gt 0) { $chosen = $hit[0][1] } else { $chosen = $serialDate }
        } elseif ($textDates.Count -gt 0) {
          $chosen = $textDates[$textDates.Count - 1][1]
        }
        if (-not $chosen) { continue }

        # --- 天气：优先用派生列（最高/最低/上午/下午/风向/风力）
        $der = @{}
        foreach ($v in $cells.Values) {
          $dm = [regex]::Match(('' + $v), '^(最高|最低|上午|下午|风向|风力)：(.*)$')
          if ($dm.Success) { $der[$dm.Groups[1].Value] = $dm.Groups[2].Value.Trim() }
        }
        $numOk = {
          param($s, $lo, $hi)
          if ($null -eq $s) { return $false }
          $t = ('' + $s).Trim().TrimEnd('℃', '°', 'C', 'c')
          if ($t -notmatch '^-?\d{1,2}$') { return $false }
          $n = [int]$t
          return ($n -ge $lo -and $n -le $hi)
        }
        $rec = $null
        $haveAll = $true
        foreach ($k in @('最高', '最低', '上午', '下午', '风向', '风力')) { if (-not $der.ContainsKey($k)) { $haveAll = $false } }
        if ($haveAll -and (& $numOk $der['最高'] -60 60) -and (& $numOk $der['最低'] -60 60) `
            -and ($der['上午'] -match '[晴云阴雨雪雾霾尘沙雷阵冰雹风]') -and ($der['下午'] -match '[晴云阴雨雪雾霾尘沙雷阵冰雹风]') `
            -and ($der['风力'] -match '^\d{1,2}(-\d{1,2})?级$')) {
          $dirRaw = $der['风向']
          if ($dirRaw -notmatch '风$' -and $dirRaw -ne '无持续风向') { $dirRaw = $dirRaw + '风' }
          $rec = @{ hi = ('' + $der['最高']).Trim().TrimEnd('℃', '°', 'C', 'c')
                    lo = ('' + $der['最低']).Trim().TrimEnd('℃', '°', 'C', 'c')
                    wx = $(if ($der['上午'] -eq $der['下午']) { $der['上午'] } else { $der['上午'] + '~' + $der['下午'] })
                    wind = ($dirRaw + $der['风力']) }
        } else {
          $temps = @()
          foreach ($col in ($cells.Keys | Sort-Object)) {
            $v = '' + $cells[$col]
            if ($v -match '：') { continue }
            $t = $v.Trim().TrimEnd('℃', '°', 'C', 'c')
            if ($t -match '^-?\d{1,2}$' -and $t -ne '0') { $temps += , @($col, $t) }
          }
          $wxs = @()
          foreach ($col in ($cells.Keys | Sort-Object)) {
            $v = ('' + $cells[$col]).Trim()
            if (-not $v -or $v -match '：') { continue }
            if ($v -match '[晴云阴雨雪雾霾尘沙雷阵冰雹]' -and $v -notmatch '风' -and $v -notmatch '周') { $wxs += $v }
          }
          $winds = @()
          foreach ($col in ($cells.Keys | Sort-Object)) {
            $v = ('' + $cells[$col]).Trim()
            if (-not $v -or $v -match '：' -or $v.Length -gt 12) { continue }
            if ($v -match '风') { $winds += $v }
          }
          if ($temps.Count -ge 2 -and $wxs.Count -ge 1 -and $winds.Count -ge 1) {
            $hi = $null; $lo = $null
            $cd = @($temps | Where-Object { $_[0] -eq 'C' -or $_[0] -eq 'D' })
            $bc = @($temps | Where-Object { $_[0] -eq 'B' -or $_[0] -eq 'C' })
            if ($cd.Count -eq 2) { $hi = $cd[0][1]; $lo = $cd[1][1] }
            elseif ($bc.Count -eq 2) { $hi = $bc[0][1]; $lo = $bc[1][1] }
            else { $hi = $temps[0][1]; $lo = $temps[1][1] }
            if ((& $numOk $hi -60 60) -and (& $numOk $lo -60 60)) {
              $sp = Split-Wx $wxs[0]
              $rec = @{ hi = $hi; lo = $lo; wx = $wxs[0]; wind = $winds[0] }
            }
          }
        }
        if ($null -eq $rec) { continue }
        $iso = $chosen.ToString('yyyy-MM-dd')
        if ($out.ContainsKey($iso)) { continue }   # 保留先出现的有效行
        $out[$iso] = $rec
      }
    }
  } finally {
    $zip.Dispose()
  }
  return $out
}

# ---------------------------------------------------------------- 1. 日期列表
$d1 = Parse-DateEx $开始
$d2 = Parse-DateEx $结束
if ($d2 -lt $d1) { throw '结束日期早于开始日期' }
$allDays = New-Object System.Collections.ArrayList
for ($d = $d1; $d -le $d2; $d = $d.AddDays(1)) { [void]$allDays.Add($d.ToString('yyyy-MM-dd')) }

$skipSet = New-Object 'System.Collections.Generic.HashSet[string]'
if (('' + $跳过).Trim()) {
  foreach ($part in (('' + $跳过) -split '[;；]')) {
    $p = $part.Trim()
    if (-not $p) { continue }
    if ($p -match '[~～]|至') {
      $ab = @($p -split '[~～]|至')
      $a = Parse-DateEx $ab[0]; $b = Parse-DateEx $ab[1]
      for ($d = $a; $d -le $b; $d = $d.AddDays(1)) { [void]$skipSet.Add($d.ToString('yyyy-MM-dd')) }
    } else {
      [void]$skipSet.Add((Parse-DateEx $p).ToString('yyyy-MM-dd'))
    }
  }
}
$days = @($allDays | Where-Object { -not $skipSet.Contains($_) })
if ($days.Count -eq 0) { throw '日期段内没有任何需要生成的天数' }
Write-Output ('[天气] 日期段 ' + $d1.ToString('yyyy-MM-dd') + ' ~ ' + $d2.ToString('yyyy-MM-dd') + '，共 ' + $days.Count + ' 天')

# ---------------------------------------------------------------- 2. 来源优先级
$order = @()
switch ($来源) {
  '智能' { $order = @('cache', 'xlsx', 'online') }
  '自动' { $order = @('online', 'xlsx', 'cache') }
  '在线' { $order = @('online', 'xlsx', 'cache') }
  '本地' { $order = @('xlsx', 'online', 'cache') }
  '缓存' { $order = @('cache') }
}
if ($全部重取) { $order = @($order | Where-Object { $_ -ne 'cache' }); if ($order.Count -eq 0) { $order = @('online', 'xlsx') } }

$cacheMap = @{}
if ($order -contains 'cache' -and $缓存文件 -and (Test-Path -LiteralPath $缓存文件)) {
  $obj = Get-Content -LiteralPath $缓存文件 -Raw -Encoding UTF8 | ConvertFrom-Json
  if ($obj) {
    foreach ($p in $obj.PSObject.Properties) {
      $cacheMap[$p.Name] = @{ hi = [string]$p.Value.hi; lo = [string]$p.Value.lo; wx = [string]$p.Value.wx; wind = [string]$p.Value.wind }
    }
  }
}

$resolved = @{}
foreach ($src in $order) {
  $todo = @($days | Where-Object { -not $resolved.ContainsKey($_) })
  if ($todo.Count -eq 0) { break }
  if ($src -eq 'cache') {
    $hit = 0
    foreach ($iso in $todo) { if ($cacheMap.ContainsKey($iso)) { $resolved[$iso] = @{ rec = $cacheMap[$iso]; src = '缓存' }; $hit++ } }
    Write-Output ('[天气] 缓存命中 ' + $hit + ' 天')
  } elseif ($src -eq 'xlsx') {
    if ($历史文件 -and (Test-Path -LiteralPath $历史文件)) {
      Write-Host '[天气] 正在读取历史天气提取文件…'
      $xmap = Get-XlsxWeather -路径 $历史文件
      if ($null -eq $xmap -or -not ($xmap -is [System.Collections.IDictionary])) { $xmap = @{} }
      $hit = 0
      foreach ($iso in $todo) { if ($xmap.ContainsKey($iso)) { $resolved[$iso] = @{ rec = $xmap[$iso]; src = '本地' }; $hit++ } }
      Write-Host ('[天气] 本地文件命中 ' + $hit + ' 天')
    } else {
      Write-Host '[天气] 未找到本地历史天气文件，跳过'
    }
  } elseif ($src -eq 'online') {
    Write-Host ('[天气] 在线抓取 ' + $todo.Count + ' 天（按月份请求 2345 历史天气）…')
    $omap = Get-OnlineDays -日期列表 $todo
    if ($null -eq $omap -or -not ($omap -is [System.Collections.IDictionary])) { $omap = @{} }
    $hit = 0
    foreach ($iso in $todo) { if ($omap.ContainsKey($iso)) { $resolved[$iso] = @{ rec = $omap[$iso]; src = '在线' }; $hit++ } }
    Write-Host ('[天气] 在线命中 ' + $hit + ' 天')
  }
}

# ---------------------------------------------------------------- 2.5 回写缓存（只补缺，不覆盖已有日期）
if ($缓存文件 -and $来源 -ne '缓存' -and $resolved.Count -gt 0) {
  try {
    $cacheObj = [ordered]@{}
    if (Test-Path -LiteralPath $缓存文件) {
      $old = Get-Content -LiteralPath $缓存文件 -Raw -Encoding UTF8 | ConvertFrom-Json
      if ($old) { foreach ($p in $old.PSObject.Properties) { $cacheObj[$p.Name] = $p.Value } }
    }
    $added = 0
    foreach ($iso in @($resolved.Keys | Sort-Object)) {
      if ($cacheObj.Contains($iso)) { continue }
      $r = $resolved[$iso].rec
      $cacheObj[$iso] = [ordered]@{ hi = [string]$r.hi; lo = [string]$r.lo; wx = [string]$r.wx; wind = [string]$r.wind }
      $added++
    }
    if ($added -gt 0) {
      $cdir = Split-Path -Parent $缓存文件
      if ($cdir -and -not (Test-Path -LiteralPath $cdir)) { New-Item -ItemType Directory -Force -Path $cdir | Out-Null }
      [System.IO.File]::WriteAllText($缓存文件, ($cacheObj | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($false)))
      Write-Output ('[天气] 已回写缓存 ' + $added + ' 天 → ' + $缓存文件)
    }
  } catch {
    Write-Output ('[天气][警告] 回写缓存失败（不影响本次生成）：' + $_.Exception.Message)
  }
}

# ---------------------------------------------------------------- 3. 组装数据
$rj = New-Object System.Collections.ArrayList
$jl = New-Object System.Collections.ArrayList
$csv = New-Object System.Collections.ArrayList
$stat = @{ '在线' = 0; '本地' = 0; '缓存' = 0 }
$missing = New-Object System.Collections.ArrayList

foreach ($iso in $days) {
  $dt = [datetime]::ParseExact($iso, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
  $zh = '{0}年{1}月{2}日' -f $dt.Year, $dt.Month, $dt.Day
  $week = $WEEK_CN[[int]$dt.DayOfWeek]

  $hiT = ''; $loT = ''; $forceT = ''; $dirT = ''; $amT = ''; $pmT = ''
  $tempJL = ''; $wxJL = ''; $windJL = ''; $srcName = '缺失'
  if ($resolved.ContainsKey($iso)) {
    $rec = $resolved[$iso].rec
    $srcName = $resolved[$iso].src
    $stat[$srcName] = $stat[$srcName] + 1
    $sw = Split-Wx $rec.wx
    $wp = Split-Wind $rec.wind
    $hiT = '最高：' + $rec.hi + '℃'
    $loT = '最低：' + $rec.lo + '℃'
    $forceT = '风力：' + $wp.force
    $dirT = '风向：' + $wp.dir
    $amT = '上午：' + $sw.am
    $pmT = '下午：' + $sw.pm
    $tempJL = $rec.lo + '-' + $rec.hi + '℃'
    $wxJL = $rec.wx
    $windJL = Join-WindText -dir $wp.dir -force $wp.force
  } else {
    [void]$missing.Add($iso)
  }

  [void]$rj.Add([ordered]@{
    iso = $iso; zh = $zh
    hi = $hiT; lo = $loT; wind = $forceT; dir = $dirT; am = $amT; pm = $pmT
    contents = @(); counts = @(); notes = ''
  })
  [void]$jl.Add([ordered]@{
    iso = $iso; zh = $zh; week = $week
    wind = $windJL; temp = $tempJL; wx = $wxJL
    sg = ''; jlx = ''
  })
  $cHi = ''; $cLo = ''
  if ($resolved.ContainsKey($iso)) { $cHi = [string]$resolved[$iso].rec.hi; $cLo = [string]$resolved[$iso].rec.lo }
  [void]$csv.Add([pscustomobject][ordered]@{
    '日期' = $iso; '星期' = $week
    '最高气温' = $cHi
    '最低气温' = $cLo
    '天气' = $wxJL; '风力' = $windJL; '来源' = $srcName
  })
}

# ---------------------------------------------------------------- 4. 输出
$meta = [ordered]@{
  开始 = $d1.ToString('yyyy-MM-dd'); 结束 = $d2.ToString('yyyy-MM-dd')
  天数 = $days.Count; 跳过 = ('' + $跳过).Trim(); 天气来源模式 = $来源
  命中 = [ordered]@{ 在线 = $stat['在线']; 本地 = $stat['本地']; 缓存 = $stat['缓存']; 缺失 = $missing.Count }
  生成时间 = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
}
$payload = [ordered]@{ meta = $meta; rj = $rj; jl = $jl }
$json = $payload | ConvertTo-Json -Depth 8
$json = [regex]::Replace($json, '\\u([0-9a-fA-F]{4})', { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) })
[System.IO.File]::WriteAllText($输出, $json, (New-Object System.Text.UTF8Encoding($false)))
Write-Output ('[天气] 已写出 ' + $输出 + '（' + $days.Count + ' 天）')

if ($明细Csv) {
  $sb = New-Object System.Text.StringBuilder
  [void]$sb.AppendLine('日期,星期,最高气温,最低气温,天气,风力,来源')
  foreach ($r in $csv) {
    [void]$sb.AppendLine(($r.'日期' + ',' + $r.'星期' + ',' + $r.'最高气温' + ',' + $r.'最低气温' + ',' + $r.'天气' + ',' + $r.'风力' + ',' + $r.'来源'))
  }
  [System.IO.File]::WriteAllText($明细Csv, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
  Write-Output ('[天气] 已写出 ' + $明细Csv)
}

if ($missing.Count -gt 0) {
  Write-Output ('[天气][警告] 有 ' + $missing.Count + ' 天未取到天气（' + $missing[0] + ' 起），这些日期天气栏将留空，可稍后手工填写。')
  if ($严格) { throw ('严格模式下缺天气：' + $missing.Count + ' 天，首日 ' + $missing[0]) }
}
Write-Output ('[天气] 来源统计：在线 ' + $stat['在线'] + ' 天，本地 ' + $stat['本地'] + ' 天，缓存 ' + $stat['缓存'] + ' 天，缺失 ' + $missing.Count + ' 天')
