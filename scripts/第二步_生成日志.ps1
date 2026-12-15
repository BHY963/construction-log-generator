<#
  第二步_生成日志.ps1 —— 第二步：读取已核对的《工作内容_待核对.xlsx》，
  合并天气后生成《施工日记》《监理日志》，并把工作内容填入。

  流程：
    1) 读工作内容表（人工核对后的版本），按日期归并
    2) 取天气（调用 天气数据.ps1：在线 / 本地 / 缓存）
    3) 合并生成 天数数据.json
    4) 调用 施工日记.ps1、监理日志.ps1 生成两份 Word
#>
param(
  [string]$工作内容文件 = '',
  [string]$工程名称 = '',
  [string]$建设单位 = '',
  [string]$施工单位 = '',
  [string]$监理单位 = '',
  [ValidateSet('智能', '自动', '在线', '本地', '缓存', '回填')][string]$天气来源 = '智能',
  [int]$区域ID = 60338,
  [string]$输出目录 = '',
  [string]$配置 = '',
  [string]$历史文件 = '',
  [string]$缓存文件 = '',
  [switch]$只填空白天数,      # 只生成工作内容为空的日期（配合手工补充内容）
  [switch]$显示过程
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)

$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$ScriptDir = Join-Path $Root 'scripts'
$TplDir = Join-Path $Root '模板'
$WorkDir = Join-Path $Root '_临时'
if (-not (Test-Path -LiteralPath $WorkDir)) { New-Item -ItemType Directory -Force -Path $WorkDir | Out-Null }
if (-not $输出目录) { $输出目录 = Join-Path $Root '输出' }
if (-not (Test-Path -LiteralPath $输出目录)) { New-Item -ItemType Directory -Force -Path $输出目录 | Out-Null }
if (-not $工作内容文件) { $工作内容文件 = Join-Path $Root '工作内容\工作内容_待核对.xlsx' }
if (-not (Test-Path -LiteralPath $工作内容文件)) { throw ('未找到工作内容文件：' + $工作内容文件 + '（请先运行第一步_生成工作内容）') }
if (-not $配置) { $配置 = Join-Path $Root '项目配置.json' }

$cfg = $null
if (Test-Path -LiteralPath $配置) { try { $cfg = Get-Content -LiteralPath $配置 -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $cfg = $null } }
# 封面信息优先取命令行，其次 工程信息.json（菜单按 E 写入的），最后 项目配置.json
$infoPath = Join-Path $Root '工程信息.json'
$info = $null
if (Test-Path -LiteralPath $infoPath) { try { $info = Get-Content -LiteralPath $infoPath -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $info = $null } }
if (-not $工程名称 -and $info -and $info.工程名称) { $工程名称 = [string]$info.工程名称 }
if (-not $建设单位 -and $info -and $info.建设单位) { $建设单位 = [string]$info.建设单位 }
if (-not $施工单位 -and $info -and $info.施工单位) { $施工单位 = [string]$info.施工单位 }
if (-not $监理单位 -and $info -and $info.监理单位) { $监理单位 = [string]$info.监理单位 }
if (-not $工程名称 -and $cfg -and $cfg.工程名称) { $工程名称 = [string]$cfg.工程名称 }
if (-not $建设单位 -and $cfg -and $cfg.建设单位) { $建设单位 = [string]$cfg.建设单位 }
if (-not $施工单位 -and $cfg -and $cfg.施工单位) { $施工单位 = [string]$cfg.施工单位 }
if (-not $监理单位 -and $cfg -and $cfg.监理单位) { $监理单位 = [string]$cfg.监理单位 }

# ---------------------------------------------------------------- 小工具
function Unescape-Xml {
  param([string]$s)
  if ($null -eq $s) { return '' }
  # HtmlDecode 同时处理 &lt; 等命名实体和 &#26085; 这类数字实体（openpyxl/WPS 会写数字实体）
  return [System.Net.WebUtility]::HtmlDecode($s)
}
function CleanText($s) { if ($null -eq $s) { return '' }; return (('' + $s) -replace "[\r\n\a\x0b\f]", '').Trim() }
function Parse-DateEx {
  param([string]$s)
  $t = ('' + $s).Trim() -replace '年', '-' -replace '月', '-' -replace '日', ''
  $t = ($t -replace '[／/\.]', '-').Trim()
  foreach ($fmt in @('yyyy-M-d', 'yyyy-MM-dd')) {
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact($t, $fmt, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return $d.Date }
  }
  throw ('无法识别的日期：' + $s)
}
function Read-XlsxRows {
  param([string]$路径)
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $zip = [System.IO.Compression.ZipFile]::OpenRead($路径)
  try {
    $entries = @{}
    foreach ($e in $zip.Entries) { $entries[$e.FullName] = $e }
    $readEntry = {
      param($name)
      $e = $null
      if ($entries.ContainsKey($name)) { $e = $entries[$name] }
      else { foreach ($k in $entries.Keys) { if ($k.EndsWith($name)) { $e = $entries[$k]; break } } }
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
    # 属性顺序在不同软件里不一样（Excel / WPS / openpyxl），逐个标签取值
    foreach ($m in [regex]::Matches($relsXml, '<Relationship\b[^>]*>')) {
      $tag = $m.Value
      $rid = [regex]::Match($tag, 'Id="([^"]+)"').Groups[1].Value
      $rtg = [regex]::Match($tag, 'Target="([^"]+)"').Groups[1].Value
      if ($rid -and $rtg) { $rels[$rid] = $rtg }
    }
    $targets = New-Object System.Collections.ArrayList
    foreach ($sm in [regex]::Matches($wbXml, '<sheet\b[^>]*>')) {
      $tag = $sm.Value
      $name = [regex]::Match($tag, 'name="([^"]+)"').Groups[1].Value
      $rid = [regex]::Match($tag, 'r:id="([^"]+)"').Groups[1].Value
      if (-not $name -or -not $rid) { continue }
      $t = $rels[$rid]
      if (-not $t) { continue }
      if ($t -match '^/') { $t = $t.TrimStart('/') } else { $t = 'xl/' + ($t -replace '^\./', '') }
      $t = $t -replace 'xl/xl/', 'xl/'
      [void]$targets.Add(@($name, $t))
    }
    # 只读第一个工作表（工作内容）
    $sheetXml = $null
    if ($targets.Count -gt 0) { $sheetXml = & $readEntry $targets[0][1] }
    if (-not $sheetXml) { throw ('未找到工作表：' + $路径) }
    $out = New-Object System.Collections.ArrayList
    foreach ($rm in [regex]::Matches($sheetXml, '<row[^>]*r="(\d+)"[^>]*>(.*?)</row>', 'Singleline')) {
      $cells = @{}
      foreach ($cm in [regex]::Matches($rm.Groups[2].Value, '<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', 'Singleline')) {
        $col = $cm.Groups[1].Value
        $attrs = $cm.Groups[2].Value
        $inner = $cm.Groups[3].Value
        $val = ''
        $vm = [regex]::Match($inner, '<v>(.*?)</v>', 'Singleline')
        if ($attrs -match 't="s"') {
          if ($vm.Success) { $i = [int]$vm.Groups[1].Value; if ($i -lt $shared.Count) { $val = $shared[$i] } }
        } elseif ($attrs -match 't="inlineStr"') {
          $tm = [regex]::Match($inner, '<t[^>]*>(.*?)</t>', 'Singleline')
          if ($tm.Success) { $val = Unescape-Xml $tm.Groups[1].Value }
        } elseif ($vm.Success) { $val = $vm.Groups[1].Value }
        if ($val -ne '') { $cells[$col] = $val }
      }
      [void]$out.Add(@{ 行 = [int]$rm.Groups[1].Value; 单元格 = $cells })
    }
    return , @{ 名称 = $targets[0][0]; 行集 = $out }
  } finally { $zip.Dispose() }
}

# ---------------------------------------------------------------- 1. 读工作内容
Write-Output ('[第二步] 读工作内容：' + $工作内容文件)
$sheet = Read-XlsxRows -路径 $工作内容文件
$rows = $sheet.行集
# 表头定位
$headerRow = $null
$colIdx = @{}
foreach ($r in $rows) {
  if ($r.单元格.ContainsKey('A') -and (CleanText $r.单元格['A']) -eq '日期') {
    $headerRow = $r.行
    foreach ($col in $r.单元格.Keys) { $colIdx[(CleanText $r.单元格[$col])] = $col }
    break
  }
}
if (-not $headerRow) { throw '未在文件中找到表头行（A 列应为「日期」）' }
foreach ($need in @('日期', '工作内容')) {
  if (-not $colIdx.ContainsKey($need)) { throw ('表头缺少列：' + $need) }
}
Write-Output ('[第二步] 表头行 R' + $headerRow + '，列：' + (($colIdx.Keys | Sort-Object) -join '、'))

$dayMap = @{}
$order = New-Object System.Collections.ArrayList
foreach ($r in $rows) {
  if ($r.行 -le $headerRow) { continue }
  $c = $r.单元格
  if (-not $c.ContainsKey($colIdx['日期'])) { continue }
  $iso = CleanText $c[$colIdx['日期']]
  if ($iso -notmatch '^\d{4}-\d{2}-\d{2}$') {
    $iso2 = ''
    try { $iso2 = (Parse-DateEx $iso).ToString('yyyy-MM-dd') } catch { $iso2 = '' }
    if (-not $iso2) { continue }
    $iso = $iso2
  }
  $content = ''
  if ($c.ContainsKey($colIdx['工作内容'])) { $content = CleanText $c[$colIdx['工作内容']] }
  $cnt = ''
  if ($colIdx.ContainsKey('人数') -and $c.ContainsKey($colIdx['人数'])) { $cnt = CleanText $c[$colIdx['人数']] }
  $jlx = ''
  if ($colIdx.ContainsKey('监理意见') -and $c.ContainsKey($colIdx['监理意见'])) { $jlx = CleanText $c[$colIdx['监理意见']] }
  $mark = ''
  if ($colIdx.ContainsKey('标记') -and $c.ContainsKey($colIdx['标记'])) { $mark = CleanText $c[$colIdx['标记']] }
  $wxC = ''
  if ($colIdx.ContainsKey('天气') -and $c.ContainsKey($colIdx['天气'])) { $wxC = CleanText $c[$colIdx['天气']] }
  $seq = 0
  if ($colIdx.ContainsKey('序号') -and $c.ContainsKey($colIdx['序号'])) { [void][int]::TryParse((CleanText $c[$colIdx['序号']]), [ref]$seq) }
  if (-not $dayMap.ContainsKey($iso)) { $dayMap[$iso] = New-Object System.Collections.ArrayList; [void]$order.Add($iso) }
  # 工作内容为空的行：保留为“空白天”，供手工补充
  [void]$dayMap[$iso].Add([pscustomobject]@{ 序号 = $seq; 内容 = $content; 人数 = $cnt; 监理意见 = $jlx; 标记 = $mark; 天气 = $wxC })
}
$order = @($order | Sort-Object)
Write-Output ('[第二步] 共 ' + $order.Count + ' 天，' + (($order | ForEach-Object { $dayMap[$_].Count }) | Measure-Object -Sum).Sum + ' 条工作内容')

# 跳过日期段（配置）
if ($cfg -and $cfg.跳过日期段) {
  $skipSet = New-Object 'System.Collections.Generic.HashSet[string]'
  foreach ($part in @($cfg.跳过日期段)) {
    $p = ('' + $part).Trim()
    if (-not $p) { continue }
    if ($p -match '[~～]') {
      $ab = @($p -split '[~～]')
      for ($d = (Parse-DateEx $ab[0]); $d -le (Parse-DateEx $ab[1]); $d = $d.AddDays(1)) { [void]$skipSet.Add($d.ToString('yyyy-MM-dd')) }
    } else { [void]$skipSet.Add((Parse-DateEx $p).ToString('yyyy-MM-dd')) }
  }
  $before = $order.Count
  $order = @($order | Where-Object { -not $skipSet.Contains($_) })
  if ($before -ne $order.Count) { Write-Output ('[第二步] 按配置跳过 ' + ($before - $order.Count) + ' 天（跳过日期段）') }
}
if ($order.Count -eq 0) { throw '没有任何可用日期' }

$d1 = $order[0]; $d2 = $order[$order.Count - 1]

# ---------------------------------------------------------------- 2. 取天气
# 回填模式：不调 天气数据.ps1，直接解析工作内容表「天气」列（如「阴（24~36℃）东南风 2级」），
# 字段格式与 天气数据.ps1 输出完全一致（最高：36℃ / 风力：2级 / 上午：阴 / temp=24-36℃ 等）。
function Join-WindText2([string]$dir, [string]$force) {
  if ($dir -eq '无持续') { if ($force) { return ('无持续风向 ' + $force) } return '无持续风向' }
  if ($dir -and $force) { return ($dir + '风 ' + $force) }
  if ($dir) { return ($dir + '风') }
  if ($force) { return $force }
  return ''
}
function Parse-WxCell([string]$s) {
  # 解析「天气现象（最低~最高℃）风向 风力」→ @{ wx; lo; hi; dir(无"风"字); force }
  $r = @{ wx = ''; lo = ''; hi = ''; dir = ''; force = '' }
  $t = ('' + $s).Trim()
  if (-not $t) { return $r }
  $rest = ''
  $m = [regex]::Match($t, '^(?<wx>[^（(]+?)\s*[（(]\s*(?<lo>\d+)\s*[~～\-—－]\s*(?<hi>\d+)\s*℃?\s*[）)]\s*(?<rest>.*)$')
  if ($m.Success) {
    $r.wx = $m.Groups['wx'].Value.Trim()
    $r.lo = $m.Groups['lo'].Value
    $r.hi = $m.Groups['hi'].Value
    $rest = $m.Groups['rest'].Value
  } else {
    $r.wx = ($t -replace '[（(].*$', '').Trim()
    $rest = $t.Substring($r.wx.Length)
  }
  $rest = ($rest -replace '\s', '')
  $m2 = [regex]::Match($rest, '\d+(?:-\d+)?级')
  if ($m2.Success) { $r.force = $m2.Value }
  elseif ($rest -match '微风') { $r.force = '微风' }
  $m3 = [regex]::Match($rest, '^([东南西北]+)风')
  if ($m3.Success) { $r.dir = $m3.Groups[1].Value }
  elseif ($rest -match '无持续风向') { $r.dir = '无持续' }
  return $r
}

if ($天气来源 -eq '回填') {
  Write-Output '[天气] 来源=回填：按工作内容表「天气」列逐日解析'
  $WEEK_CN0 = @('周日', '周一', '周二', '周三', '周四', '周五', '周六')
  $rjWx = New-Object System.Collections.ArrayList
  $jlWx = New-Object System.Collections.ArrayList
  $csvWx = New-Object System.Collections.ArrayList
  $hitCnt = 0; $missList = New-Object System.Collections.ArrayList
  foreach ($iso in $order) {
    $dt = [datetime]::ParseExact($iso, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
    $zh = '{0}年{1}月{2}日' -f $dt.Year, $dt.Month, $dt.Day
    $week = $WEEK_CN0[[int]$dt.DayOfWeek]
    $raw = ''
    foreach ($row in $dayMap[$iso]) { if ([string]$row.天气) { $raw = [string]$row.天气; break } }
    $hiT = ''; $loT = ''; $forceT = ''; $dirT = ''; $amT = ''; $pmT = ''
    $tempJL = ''; $wxJL = ''; $windJL = ''
    $cHi = ''; $cLo = ''
    if ($raw) {
      $p = Parse-WxCell $raw
      if ($p.wx) {
        $hitCnt++
        $cHi = $p.hi; $cLo = $p.lo
        if ($p.hi) { $hiT = '最高：' + $p.hi + '℃' }
        if ($p.lo) { $loT = '最低：' + $p.lo + '℃' }
        $forceT = '风力：' + $p.force
        $dirT = '风向：' + $p.dir
        $aparts = @($p.wx -split '转' | Where-Object { $_ -ne '' } | ForEach-Object { $_.Trim() })
        if ($aparts.Count -gt 0) {
          $amT = '上午：' + $aparts[0]
          $pmT = '下午：' + $aparts[$aparts.Count - 1]
        }
        if ($p.lo -and $p.hi) { $tempJL = $p.lo + '-' + $p.hi + '℃' }
        $wxJL = $p.wx
        $windJL = Join-WindText2 -dir $p.dir -force $p.force
      }
    }
    if (-not $wxJL) { [void]$missList.Add($iso) }
    [void]$rjWx.Add([ordered]@{
      iso = $iso; zh = $zh
      hi = $hiT; lo = $loT; wind = $forceT; dir = $dirT; am = $amT; pm = $pmT; wx = $wxJL
      contents = @(); counts = @(); notes = ''
    })
    [void]$jlWx.Add([ordered]@{
      iso = $iso; zh = $zh; week = $week
      wind = $windJL; temp = $tempJL; wx = $wxJL
      sg = ''; jlx = ''
    })
    [void]$csvWx.Add([pscustomobject][ordered]@{
      '日期' = $iso; '星期' = $week
      '最高气温' = $cHi
      '最低气温' = $cLo
      '天气' = $wxJL; '风力' = $windJL; '来源' = '回填'
    })
  }
  $wx = [pscustomobject]@{
    meta = [pscustomobject]@{ 命中 = [pscustomobject]@{ 在线 = 0; 本地 = 0; 缓存 = 0; 回填 = $hitCnt; 缺失 = $missList.Count } }
    rj = $rjWx; jl = $jlWx
  }
  Write-Output ('[第二步] 天气命中：回填 ' + $hitCnt + ' / 缺失 ' + $missList.Count)
  if ($missList.Count -gt 0) {
    Write-Output ('[第二步][提示] 有 ' + $missList.Count + ' 天「天气」列无内容（已留空，可稍后手工补填）：' + (($missList | Select-Object -First 5) -join '、'))
  }
  # 回填模式也写出天气明细.csv（后续会统一补「工作内容」列）
  $sbWx = New-Object System.Text.StringBuilder
  [void]$sbWx.AppendLine('日期,星期,最高气温,最低气温,天气,风力,来源')
  foreach ($r in $csvWx) {
    [void]$sbWx.AppendLine(($r.'日期' + ',' + $r.'星期' + ',' + $r.'最高气温' + ',' + $r.'最低气温' + ',' + $r.'天气' + ',' + $r.'风力' + ',' + $r.'来源'))
  }
  [System.IO.File]::WriteAllText((Join-Path $输出目录 '天气明细.csv'), $sbWx.ToString(), (New-Object System.Text.UTF8Encoding($true)))
  Write-Output ('[天气] 已写出 ' + (Join-Path $输出目录 '天气明细.csv') + '（回填 ' + $csvWx.Count + ' 天）')
} else {
  $wxJson = Join-Path $WorkDir '天气原始.json'
  $needSet = New-Object 'System.Collections.Generic.HashSet[string]'
  foreach ($iso in $order) { [void]$needSet.Add($iso) }
  $skipList = New-Object System.Collections.ArrayList
  for ($d = (Parse-DateEx $d1); $d -le (Parse-DateEx $d2); $d = $d.AddDays(1)) {
    $iso = $d.ToString('yyyy-MM-dd')
    if (-not $needSet.Contains($iso)) { [void]$skipList.Add($iso) }
  }
  $跳过参数 = ''
  if ($skipList.Count -gt 0) { $跳过参数 = ($skipList -join ';') }
  $argsWx = @(
    '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $ScriptDir '天气数据.ps1'),
    '-开始', $d1, '-结束', $d2, '-来源', $天气来源,
    '-缓存文件', ($(if ($缓存文件) { $缓存文件 } else { Join-Path $Root '天气缓存.json' })),
    '-历史文件', ($(if ($历史文件) { $历史文件 } else { Join-Path $Root '历史天气提取.xlsx' })),
    '-区域ID', $区域ID,
    '-输出', $wxJson,
    '-明细Csv', (Join-Path $输出目录 '天气明细.csv')
  )
  if ($跳过参数) { $argsWx += @('-跳过', $跳过参数) }
  & powershell @argsWx
  if (-not (Test-Path -LiteralPath $wxJson)) { throw '天气数据准备失败' }
  $wx = Get-Content -LiteralPath $wxJson -Raw -Encoding UTF8 | ConvertFrom-Json
  Write-Output ('[第二步] 天气命中：' + $wx.meta.命中.在线 + ' 在线 / ' + $wx.meta.命中.本地 + ' 本地 / ' + $wx.meta.命中.缓存 + ' 缓存 / ' + $wx.meta.命中.缺失 + ' 缺失')
  if ([int]$wx.meta.命中.缺失 -gt 0) {
    Write-Output ('[第二步][提示] 有 ' + $wx.meta.命中.缺失 + ' 天缺天气（已留空，可稍后手工补填）：' + ($wx.rj | Where-Object { -not $_.wx } | Select-Object -First 5 | ForEach-Object { $_.iso }) -join '、')
  }
}
$wxRj = @{}; $wxJl = @{}
foreach ($d in $wx.rj) { $wxRj[$d.iso] = $d }
foreach ($d in $wx.jl) { $wxJl[$d.iso] = $d }

# ---------------------------------------------------------------- 3. 合并
$WEEK_CN = @('周日', '周一', '周二', '周三', '周四', '周五', '周六')
$rj = New-Object System.Collections.ArrayList
$jl = New-Object System.Collections.ArrayList
$emptyDays = New-Object System.Collections.ArrayList

foreach ($iso in $order) {
  $dt = [datetime]::ParseExact($iso, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
  $zh = '{0}年{1}月{2}日' -f $dt.Year, $dt.Month, $dt.Day
  $week = $WEEK_CN[[int]$dt.DayOfWeek]

  $items = @($dayMap[$iso] | Where-Object { $_.内容 } | Sort-Object 序号)
  $contents = @($items | ForEach-Object { $_.内容 })
  $counts = @($items | ForEach-Object { $_.人数 })
  $notes = ''
  for ($i = 0; $i -lt $contents.Count; $i++) { if ($i -gt 0) { $notes += "`r" }; $notes += (($i + 1).ToString() + '、' + $contents[$i]) }

  $isIdle = ($contents.Count -eq 1 -and $contents[0] -match '^\s*未施工\s*$')
  if ($contents.Count -eq 0) { [void]$emptyDays.Add($iso) }

  $wxr = $null; $wxj = $null
  if ($wxRj.ContainsKey($iso)) { $wxr = $wxRj[$iso] }
  if ($wxJl.ContainsKey($iso)) { $wxj = $wxJl[$iso] }

  [void]$rj.Add([ordered]@{
    iso = $iso; zh = $zh
    hi = $(if ($wxr) { [string]$wxr.hi } else { '' })
    lo = $(if ($wxr) { [string]$wxr.lo } else { '' })
    wind = $(if ($wxr) { [string]$wxr.wind } else { '' })
    dir = $(if ($wxr) { [string]$wxr.dir } else { '' })
    am = $(if ($wxr) { [string]$wxr.am } else { '' })
    pm = $(if ($wxr) { [string]$wxr.pm } else { '' })
    contents = [object[]]$contents
    counts = [object[]]$(if ($isIdle) { @() } else { $counts })
    notes = $(if ($isIdle) { '1、未施工' } else { $notes })
  })

  $xjlx = @($items | ForEach-Object { $_.监理意见 } | Where-Object { $_ })
  $seen = @{}; $xjlx = @($xjlx | Where-Object { if ($seen.ContainsKey($_)) { return $false }; $seen[$_] = $true; return $true })
  if ($isIdle) {
    $sgText = '1、未施工'
    $jlxText = '因雨停工'
    if ($wxj -and ([string]$wxj.wx -match '雪|冰雹|冻雨')) { $jlxText = '因雪停工' }
  } else {
    $sgText = $notes
    if ($xjlx.Count -eq 0) { if ($contents.Count -gt 0) { $xjlx = @('日常巡视') } }
    $jlxText = ($xjlx -join "`r")
  }
  [void]$jl.Add([ordered]@{
    iso = $iso; zh = $zh; week = $week
    wind = $(if ($wxj) { [string]$wxj.wind } else { '' })
    temp = $(if ($wxj) { [string]$wxj.temp } else { '' })
    wx = $(if ($wxj) { [string]$wxj.wx } else { '' })
    sg = $sgText
    jlx = $jlxText
  })
}

$payload = [ordered]@{
  meta = [ordered]@{
    开始 = $d1; 结束 = $d2; 天数 = $order.Count
    工作内容文件 = $工作内容文件
    天气来源模式 = $天气来源
    命中 = $wx.meta.命中
    空白天数 = $emptyDays.Count
    生成时间 = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
  }
  rj = $rj; jl = $jl
}
# ---------------------------------------------------------------- 3.5 天气明细.csv 补「工作内容」列
# 天气数据.ps1 写出的明细只有天气字段；这里按日期回填当天工作内容（与施工日记写入值一致），
# 便于核对天气来源与实际施工日的对应关系。含逗号/引号/换行的内容按 CSV 规则加引号转义。
$wxCsvPath = Join-Path $输出目录 '天气明细.csv'
if (Test-Path -LiteralPath $wxCsvPath) {
  function ConvertTo-CsvField([string]$s) {
    if ($s -match '[",\r\n]') { return ('"' + ($s -replace '"', '""') + '"') }
    return $s
  }
  $contMap = @{}
  foreach ($r in $rj) { $contMap[[string]$r.iso] = (@($r.contents) -join '；') }
  $lines = [System.IO.File]::ReadAllLines($wxCsvPath)
  $sb = New-Object System.Text.StringBuilder
  [void]$sb.AppendLine('日期,星期,最高气温,最低气温,天气,风力,来源,工作内容')
  $matched = 0
  foreach ($line in $lines) {
    if (-not ($line.Trim())) { continue }
    if ($line -like '日期,*') { continue }        # 旧表头丢弃，统一用新表头
    $iso = $line.Split(',')[0]
    $c = ''
    if ($contMap.ContainsKey($iso)) { $c = [string]$contMap[$iso]; $matched++ }
    [void]$sb.AppendLine($line + ',' + (ConvertTo-CsvField $c))
  }
  [System.IO.File]::WriteAllText($wxCsvPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
  Write-Output ('[第二步] 天气明细.csv 已补充「工作内容」列（日期匹配 ' + $matched + ' 天）')
}

$daysJson = Join-Path $WorkDir '天数数据.json'
$json = $payload | ConvertTo-Json -Depth 8
$json = [regex]::Replace($json, '\\u([0-9a-fA-F]{4})', { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) })
[System.IO.File]::WriteAllText($daysJson, $json, (New-Object System.Text.UTF8Encoding($false)))
Write-Output ('[第二步] 已生成 ' + $daysJson)
if ($emptyDays.Count -gt 0) { Write-Output ('[第二步][提示] 有 ' + $emptyDays.Count + ' 天工作内容为空（将只填天气）：' + ($emptyDays[0]) + ' 起') }

# ---------------------------------------------------------------- 4. 生成两份 Word
if (-not $施工单位 -or -not $工程名称 -or -not $建设单位) { throw '缺少封面信息：需要 -工程名称 -建设单位 -施工单位' }
if (-not $监理单位) { Write-Output '[第二步][提示] 未提供监理单位，监理日志封面将留空' }

$outSg = Join-Path $输出目录 ('施工日记_' + $d1 + '_' + $d2 + '.doc')
$outJl = Join-Path $输出目录 ('监理日志_' + $d1 + '_' + $d2 + '.doc')

# Word/WPS 的 COM 组件偶发返回 HRESULT E_FAIL（多为复制页时剪贴板被其他程序占用），
# 重跑一次通常就好；这里自动重试，避免整份日志白跑。
# 注意：只有「组件抖动」类失败（E_FAIL / COMException / 粘贴失败）才值得重试；
# 「页数不符 / 表格数不符 / 核对未通过」等内容结构类失败重试多少次都是同样结果，
# 必须直接报出子进程的原始原因，不再按组件错误提示（旧版统一文案会误导用户去关 Word）。
function Clear-DocRetryResidue {
  param([string]$目录)
  # 只清理无主窗口的 Word/WPS 隐藏实例（多为上次 COM 失败的残留），用户打开的可见窗口不动
  foreach ($name in @('WINWORD', 'wps')) {
    foreach ($p in @(Get-Process -Name $name -ErrorAction SilentlyContinue)) {
      if ($p.MainWindowHandle -eq 0) {
        try { Stop-Process -Id $p.Id -Force -ErrorAction Stop; Write-Output ('[第二步] 已清理残留进程 ' + $name + ' (PID ' + $p.Id + ')') } catch {}
      }
    }
  }
  # 半成品锁文件（~$ 开头）与换名残留（_生成中_PID.doc）
  foreach ($pat in @('~$*', '*_生成中_*.doc')) {
    foreach ($lf in @(Get-ChildItem -LiteralPath $目录 -Filter $pat -ErrorAction SilentlyContinue)) {
      try { Remove-Item -LiteralPath $lf.FullName -Force -ErrorAction Stop } catch {}
    }
  }
}
function Invoke-DocScript {
  param([string]$标题, [string[]]$子进程参数, [string]$输出文件, [int]$最多次数 = 3)
  for ($n = 1; $n -le $最多次数; $n++) {
    Write-Output ''
    Write-Output ('=== ' + $标题 + ' ===')
    if (Test-Path -LiteralPath $输出文件) {
      Remove-Item -LiteralPath $输出文件 -Force -ErrorAction SilentlyContinue
    }
    $prevEAP = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    $日志文本 = New-Object System.Text.StringBuilder
    try {
      & powershell @子进程参数 2>&1 | ForEach-Object {
        $line = [string]$_
        if ($显示过程 -or $line -notmatch '已(复制|填) ') { Write-Output $line }
        [void]$日志文本.AppendLine($line)
      }
    } finally { $ErrorActionPreference = $prevEAP }
    if ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $输出文件)) { return }
    $组件抖动 = ($日志文本.ToString() -match 'E_FAIL|COMException|粘贴失败|COM 组件')
    if (-not $组件抖动) {
      throw ($标题 + ' 生成失败（内容/结构问题，非组件偶发错误，重试无效；请按上方日志的 [失败]/[警告] 项处理后重跑）')
    }
    if ($n -lt $最多次数) {
      $等待 = 8 * $n
      Write-Output ('[' + $标题 + '] 第 ' + $n + ' 次生成失败（Word/WPS 组件偶发报错），清理残留进程与锁文件后 ' + $等待 + ' 秒自动重试')
      Clear-DocRetryResidue $WorkDir
      Start-Sleep -Seconds $等待
    } else {
      throw ($标题 + ' 连续 ' + $最多次数 + ' 次生成失败（退出码 ' + $LASTEXITCODE + '），请关闭已打开的 Word/WPS 窗口后重试')
    }
  }
}

$argsSg = @(
  '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $ScriptDir '施工日记.ps1'),
  '-数据', $daysJson, '-模板', (Join-Path $TplDir '施工日记模板.doc'), '-输出', $outSg,
  '-工程名称', $工程名称, '-建设单位', $建设单位, '-施工单位', $施工单位, '-临时目录', $WorkDir
)
Invoke-DocScript '生成施工日记' $argsSg $outSg

$argsJl = @(
  '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $ScriptDir '监理日志.ps1'),
  '-数据', $daysJson, '-模板', (Join-Path $TplDir '监理日志模板.doc'), '-输出', $outJl,
  '-工程名称', $工程名称, '-监理单位', $监理单位, '-临时目录', $WorkDir
)
Invoke-DocScript '生成监理日志' $argsJl $outJl

Write-Output ''
Write-Output '=== 第二步完成 ==='
Write-Output ('施工日记：' + $outSg)
Write-Output ('监理日志：' + $outJl)
Write-Output '下一步：运行「第三步_核对日志」检查两份文件。'
