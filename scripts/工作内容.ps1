<#
  工作内容.ps1 —— 第一步：根据《资料日期.xlsx》推导每日工作内容，导出 Excel 供人工核对

  设计原则：
    《资料日期.xlsx》是唯一事实源。本脚本不引用任何外部工序表。
    版式自动识别（不再按固定单元格/固定行号读取）：
      · 扫描所有工作表，识别任意位置的日期（日期格式、公式缓存值、日期文本）
      · 以空行划分区块；区块内自动识别日期列、表头行、左侧层级列
      · 兼容：名称在左日期在右、多列日期、表头多行、层级只写一次、公式日期
      · 名称 = 左侧最具体层级 + 上方列头（楼层/部位），并自动去重、补全

  每日内容规则：
    报验日（该日在资料中有节点）→ 节点名 + 「完成」
    非报验日                    → 取该日在施工序 + 「施工」
    节点之间的空档              → 未超过「空档延续上限」的按下一节点延续
    （默认 30 天；更长的停工期整段跳过，并在说明页列出，避免生成上千天重复内容）
    「XX完成」的前一天           → 该工序没有任何施工记录时补一条「XX施工」，
                                  不允许无记录直接完成；混凝土浇筑、现浇结构只有一天，不前推。
                                  （首日/前一日排版放不下/前一日全天停工除外，写入说明页）

  输出：
    工作内容_待核对.xlsx —— Sheet「工作内容」每行一条；Sheet「说明」统计 + 需人工核对清单
#>
param(
  [string]$资料文件 = '',
  [string]$输出 = '',
  [string]$配置 = '',
  [int]$每天最多条数 = 0,
  [int]$人数最少 = 0,
  [int]$人数最多 = 0,
  [string]$开始 = '',
  [string]$结束 = '',
  [string]$天气来源 = '',
  [string]$缓存文件 = '',
  [string]$历史文件 = ''
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)

$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
if (-not $资料文件) { $资料文件 = Join-Path $Root '资料日期.xlsx' }
if (-not $输出) {
  $dir = Join-Path $Root '工作内容'
  if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
  $输出 = Join-Path $dir '工作内容_待核对.xlsx'
}
if (-not $配置) { $配置 = Join-Path $Root '项目配置.json' }
if (-not (Test-Path -LiteralPath $资料文件)) { throw ('未找到资料文件：' + $资料文件) }

# ---------------------------------------------------------------- 配置
$cfg = $null
if (Test-Path -LiteralPath $配置) {
  try { $cfg = Get-Content -LiteralPath $配置 -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $cfg = $null }
}
if ($每天最多条数 -le 0) {
  if ($cfg -and $cfg.每天最多条数) { $每天最多条数 = [int]$cfg.每天最多条数 } else { $每天最多条数 = 7 }
}
if ($人数最少 -le 0) { if ($cfg -and $cfg.人数最少) { $人数最少 = [int]$cfg.人数最少 } else { $人数最少 = 6 } }
if ($人数最多 -le 0) { if ($cfg -and $cfg.人数最多) { $人数最多 = [int]$cfg.人数最多 } else { $人数最多 = 10 } }
$空档上限 = 30
if ($cfg -and $cfg.空档延续上限) { $空档上限 = [int]$cfg.空档延续上限 }
$部位型分部 = @('屋面')
if ($cfg -and $cfg.部位型分部) { $部位型分部 = @($cfg.部位型分部 | ForEach-Object { [string]$_ }) }
$忽略名称 = @('计划开工', '计划竣工')
if ($cfg -and $cfg.忽略名称) { $忽略名称 = @($cfg.忽略名称 | ForEach-Object { [string]$_ }) }
$同一工序上限 = 20
if ($cfg -and $cfg.同一工序上限) { $同一工序上限 = [int]$cfg.同一工序上限 }
$降人数天数 = 7
if ($cfg -and $cfg.降人数天数) { $降人数天数 = [int]$cfg.降人数天数 }
$降后人数 = 5
if ($cfg -and $cfg.降后人数) { $降后人数 = [int]$cfg.降后人数 }
$天气来源 = '智能'
if ($cfg -and $cfg.天气来源) { $天气来源 = [string]$cfg.天气来源 }
# 命令行（桌面程序）传入的来源优先
if ($PSBoundParameters.ContainsKey('天气来源') -and $PSBoundParameters['天气来源']) { $天气来源 = [string]$PSBoundParameters['天气来源'] }
# 同一天多个楼层日期相同被合并为不分层的工序：连续上限与降人数天数按 2 倍放宽
$mergedProcesses = New-Object 'System.Collections.Generic.HashSet[string]'

# ---------------------------------------------------------------- 小工具
$WEEK_CN = @('周日', '周一', '周二', '周三', '周四', '周五', '周六')
function Unescape-Xml {
  param([string]$s)
  if ($null -eq $s) { return '' }
  # Excel/openpyxl 会把中文写成 &#xxxxx; / &#xXXXX; 数字实体
  $s = [regex]::Replace($s, '&#x([0-9A-Fa-f]+);', {
    param($m)
    [char]::ConvertFromUtf32([Convert]::ToInt32($m.Groups[1].Value, 16))
  })
  $s = [regex]::Replace($s, '&#(\d+);', {
    param($m)
    [char]::ConvertFromUtf32([Convert]::ToInt32($m.Groups[1].Value))
  })
  return ($s -replace '&lt;', '<' -replace '&gt;', '>' -replace '&quot;', '"' -replace '&apos;', "'" -replace '&amp;', '&')
}
function Is-Junk {
  param([string]$v)
  $t = ('' + $v).Trim()
  if (-not $t) { return $true }
  return ($t -in @('/', '-', '—', '－', '无', 'N/A', 'n/a') -or $t -match '^#(REF|VALUE|DIV|N/A|NAME)')
}
function Try-DateIso {
  param([string]$s)
  $t = ('' + $s).Trim()
  if (-not $t) { return '' }
  $m = [regex]::Match($t, '^(\d{4})\s*[年./-]\s*(\d{1,2})\s*[月./-]\s*(\d{1,2})\s*日?(?:[T\s].*)?$')
  if (-not $m.Success) { return '' }
  $y = [int]$m.Groups[1].Value
  $mo = [int]$m.Groups[2].Value
  $d = [int]$m.Groups[3].Value
  if ($y -lt 1990 -or $y -gt 2100) { return '' }
  try { return ([datetime]::new($y, $mo, $d)).ToString('yyyy-MM-dd') } catch { return '' }
}
function Is-DateLikeText {
  param([string]$t)
  $t = ('' + $t).Trim()
  if (-not $t) { return $false }
  if ($t -match '^\d{4}\s*年\s*(\d{1,2}\s*月(\s*\d{1,2}\s*日)?)?$') { return $true }
  if ($t -match '^\d{4}\s*[./-]\s*\d{1,2}\s*月?$') { return $true }
  if ($t -match '^\d{1,2}\s*月(\s*\d{1,2}\s*日)?$') { return $true }
  if ($t -match '^\d{1,2}\s*[./-]\s*\d{1,2}\s*日$') { return $true }
  return $false
}
function Parse-DateEx {
  param([string]$s)
  $iso = Try-DateIso $s
  if (-not $iso) { throw ('无法识别的日期：' + $s) }
  return [datetime]::ParseExact($iso, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
}
function Col-ToIndex {
  param([string]$col)
  $n = 0
  foreach ($ch in $col.ToUpper().ToCharArray()) { $n = $n * 26 + ([int][char]$ch - 64) }
  return $n
}
function Test-DateNumFmt {
  param([int]$id, $custom)
  if (($id -ge 14 -and $id -le 22) -or ($id -ge 27 -and $id -le 36) -or ($id -ge 45 -and $id -le 47) -or ($id -ge 50 -and $id -le 58)) { return $true }
  if ($custom -and $custom.ContainsKey($id)) {
    $code = [string]$custom[$id]
    $code = $code -replace '"[^"]*"', '' -replace '\[[^\]]*\]', ''
    if ($code -match '[yYdD]') { return $true }
  }
  return $false
}
function Is-LevelLabel {
  param([string]$t)
  $t = ('' + $t).Trim()
  if (-not $t) { return $false }
  if ($t -match '^(地下|负)?[一二三四五六七八九十]+层$') { return $true }
  if ($t -match '^(屋顶层|屋面层|机房层|标准层|首层|地下室|架空层)$') { return $true }
  if ($t -match '^\d+层$') { return $true }
  return $false
}
function Is-DateHeaderLabel {
  param([string]$t)
  $t = ('' + $t).Trim()
  if (-not $t) { return $false }
  if ($t -match '^(日期|时间|报验日期|施工日期|开始日期|完成日期|开工日期|竣工日期|验收日期|资料日期|检验批日期|录入日期)$') { return $true }
  if ($t -match '^(日期|时间)\s*[\d一二三四五六七八九十]+$') { return $true }
  if ($t -match '^(通用|不分层|全场|整体|统一)(日期|时间)?$') { return $true }
  if ($t -match '^(日期|时间)[（(](不分层|通用|全场|选填)[)）]$') { return $true }
  return $false
}
function Is-LevelLocation {
  param([string]$t)
  $t = ('' + $t).Trim()
  if (-not $t) { return $false }
  if ($t -match '^(地下|负)?[一二三四五六七八九十\d]+层(东|南|西|北|正东|正南|正西|正北)?(内墙|外墙|地面|楼面|顶棚|屋面|墙面)$') { return $true }
  return $false
}
function Is-LocationLabel {
  param([string]$t)
  $t = ('' + $t).Trim()
  if (-not $t) { return $false }
  if ($t -match '^(东|南|西|北|正东|正南|正西|正北)?立面$') { return $true }
  if ($t -in @('室内', '室外', '内墙', '外墙', '地面', '楼面', '顶棚', '屋面', '墙面', '公共走廊', '走廊', '楼梯间', '卫生间', '水箱间', '机房', '机房层', '地下室', '屋顶层', '屋面层')) { return $true }
  if ($t -match '^[\d#]+楼梯$') { return $true }
  return $false
}
function Get-InheritedLabel {
  param([int]$start, [int]$r, [string]$col, $rowCells)
  for ($i = $r; $i -ge $start; $i--) {
    if (-not $rowCells.ContainsKey($i)) { continue }
    if (-not $rowCells[$i].ContainsKey($col)) { continue }
    $v = [string]$rowCells[$i][$col]
    if (Is-Junk $v) { continue }
    if (Try-DateIso $v) { continue }
    if (Is-DateLikeText $v) { continue }
    return (('' + $v).Trim())
  }
  return ''
}
function Compose-Name {
  param($parts)
  $clean = New-Object System.Collections.ArrayList
  foreach ($p in $parts) {
    $t = ('' + $p).Trim()
    if (-not $t) { continue }
    if ($clean.Count -gt 0 -and [string]$clean[$clean.Count - 1] -eq $t) { continue }
    [void]$clean.Add($t)
  }
  if ($clean.Count -eq 0) { return '' }
  $last = [string]$clean[$clean.Count - 1]

  # 楼层 + 部位 + 工序：如「一层」位于「内墙饰面砖」之下 → 一层内墙饰面砖
  # 单纯的结构楼层（上一层是主体/结构等）仍交给 Fix-Name 补成「一层混凝土浇筑」
  if ((Is-LevelLabel $last) -and $clean.Count -ge 2) {
    $j = $clean.Count - 2
    $combo = $last
    while ($j -ge 0 -and ((Is-LocationLabel $clean[$j]) -or (Is-LevelLabel $clean[$j]) -or (Is-LevelLocation $clean[$j]))) {
      $combo = $combo + $clean[$j]
      $j--
    }
    if ($j -ge 0) {
      $prev = [string]$clean[$j]
      if ($prev -notmatch '^(主体|主体结构|混凝土结构|结构|基础|砌体结构|装饰装修|屋面|给排水|建筑电气|通风|空调|电梯|智能建筑)$') {
        return (Merge-Text $combo $prev)
      }
    }
  }

  # 带楼层的部位：一层外墙 + 外墙饰面砖 → 一层外墙饰面砖
  if ((Is-LevelLocation $last) -and $clean.Count -ge 2) {
    $prev = [string]$clean[$clean.Count - 2]
    if ($prev -ne $last) { return (Merge-Text $last $prev) }
  }

  if ((Is-LocationLabel $last) -and $clean.Count -ge 2) {
    $prev = [string]$clean[$clean.Count - 2]
    if ($prev -ne $last -and -not (Is-LocationLabel $prev)) { return ($last + $prev) }
  }
  return $last
}
function Merge-Text {
  param([string]$prefix, [string]$name)
  $p = ('' + $prefix).Trim()
  $n = ('' + $name).Trim()
  if (-not $p) { return $n }
  if (-not $n) { return $p }
  if ($n.StartsWith($p)) { return $n }
  $max = [Math]::Min($p.Length, $n.Length)
  for ($k = $max; $k -ge 2; $k--) {
    if ($p.EndsWith($n.Substring(0, $k))) { return ($p + $n.Substring($k)) }
  }
  return ($p + $n)
}

# ---------------------------------------------------------------- 名称规整
# 资料里的简称补成完整工序名（只改名称，不动日期）
$REWRITE = @{
  '开工日期'       = '工程开工'
  '工程定位'       = '工程定位放线'
  '土方回填'       = '基槽及房心土方回填'
  '垫层'           = '垫层混凝土浇筑'
  '基础'           = '基础混凝土浇筑'
  '基础梁柱'       = '基础梁柱混凝土浇筑'
  '基础砌体'       = '基础墙体砌筑'
  '一层'           = '一层混凝土浇筑'
  '二层'           = '二层混凝土浇筑'
  '三层'           = '三层混凝土浇筑'
  '一层梁板柱'     = '一层梁板柱混凝土浇筑'
  '二层梁板柱'     = '二层梁板柱混凝土浇筑'
  '三层梁板柱'     = '三层梁板柱混凝土浇筑'
  '坡屋面墙柱梁板' = '坡屋面墙柱梁板混凝土浇筑'
  '一层砌体'       = '一层墙体砌筑'
  '二层砌体'       = '二层墙体砌筑'
  '三层砌体'       = '三层墙体砌筑'
  '一层构造柱'     = '一层构造柱混凝土浇筑'
  '二层构造柱'     = '二层构造柱混凝土浇筑'
  '三层构造柱'     = '三层构造柱混凝土浇筑'
  '主体验收'       = '主体结构验收'
}
function Fix-Name {
  param([string]$n)
  $t = ('' + $n).Trim()
  if ($REWRITE.ContainsKey($t)) { return $REWRITE[$t] }
  # 「垫层混凝土」「一层混凝土」补成「…混凝土浇筑」，便于识别浇筑节点
  if ($t -match '^(.*?)(混凝土|砼)$') { return ($t + '浇筑') }
  return $t
}

# ---------------------------------------------------------------- 工序分类
function Get-NodeKind {
  param([string]$n)
  $t = ('' + $n).Trim()
  if ($t -match '现浇结构') { return 'cast' }
  if ($t -match '(混凝土|砼)(浇筑)?$') { return 'concrete' }
  if ($t -eq '工程开工' -or $t -match '验槽$' -or $t -match '验收$' -or $t -match '试运行$') { return 'accept' }
  if ($t -match '回填$') { return 'backfill' }
  if ($t -match '砌体|墙体砌筑') { return 'masonry' }
  if ($t -match '构造柱|圈梁') { return 'secondary' }
  return 'process'
}
function Get-ConcretePart {
  param([string]$n)
  $t = ('' + $n).Trim()
  $p = $t -replace '(混凝土|砼)(浇筑)?$', ''
  if (-not $p) { $p = $t }
  return $p
}
function Test-ImportantAccept {
  param([string]$n)
  return ($n -match '验槽$' -or $n -match '基础验收$' -or $n -match '主体验收$' -or $n -match '主体结构验收$' -or $n -match '竣工验收$')
}
function Test-FloorPart {
  param([string]$p)
  return ($p -match '^(地下|负)?[一二三四五六七八九十\d]+层$' -or $p -eq '首层' -or $p -eq '标准层')
}
function Test-StructuralName {
  param([string]$n)
  $t = ('' + $n).Trim()
  if (-not $t) { return $false }
  if ($t -match '抹灰|装饰|门窗|防水|给排水|管道|电气|灯具|涂料|面层|节能|电梯|试运行|验收') { return $false }
  return ($t -match '土方|基槽|垫层|基础|混凝土|砼|现浇|钢筋|模板|砌体|墙体砌筑|构造柱|圈梁|坡屋面|主体')
}
function Test-StructuralContent {
  param($contents)
  foreach ($n in @($contents)) { if (Test-StructuralName ([string]$n)) { return $true } }
  return $false
}
function Test-AllDayPrecip {
  param([string]$wx)
  $t = ('' + $wx).Trim()
  if (-not $t) { return $false }
  $parts = @($t -split '~' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
  if ($parts.Count -eq 0) { return $false }
  foreach ($p in $parts) { if ($p -notmatch '雨|雪|冰雹|冻雨') { return $false } }
  return $true
}
function Get-WeatherText {
  param($w)
  if (-not $w) { return '' }
  $t = ([string]$w.wx).Trim() -replace '~', '转'
  if ($w.temp) { $t += '（' + [string]$w.temp + '）' }
  if ($w.wind) { $t += ' ' + [string]$w.wind }
  return $t.Trim()
}
function Get-CuringName {
  param([string]$n)
  $p = Get-ConcretePart $n
  if ($p) { return ($p + '混凝土养护') }
  return '混凝土养护'
}
# 垫层是素混凝土（灰土/碎石），既没有钢筋模板，也不需要养护
function Test-NoRebarCuring {
  param([string]$p)
  return ('' + $p) -match '垫层'
}

# 空档日 → 施工内容（按前后节点推断，允许返回空）
function Get-GapContents {
  param([string]$iso, [datetime]$dt, [string]$prevDate, [string]$nextDate, $prevNodes, $nextNodes)
  $out = New-Object System.Collections.ArrayList
  if (-not $nextDate) { return @() }
  $sincePrev = 9999
  if ($prevDate) {
    $pd = [datetime]::ParseExact($prevDate, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
    $sincePrev = ($dt - $pd).Days
  }
  $nd = [datetime]::ParseExact($nextDate, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
  $untilNext = ($nd - $dt).Days
  $prevConcrete = @($prevNodes | Where-Object { (Get-NodeKind ([string]$_.名称)) -eq 'concrete' })

  # 浇筑后第 1 天：混凝土养护；楼层部位同时放线（垫层不养护，跳过这段继续按下一节点推断）
  if ($sincePrev -eq 1 -and $prevConcrete.Count -gt 0) {
    $prevPart = Get-ConcretePart ([string]$prevConcrete[0].名称)
    if (-not (Test-NoRebarCuring $prevPart)) {
      [void]$out.Add((Get-CuringName ([string]$prevConcrete[0].名称)))
      if (Test-FloorPart $prevPart) { [void]$out.Add($prevPart + '放线') }
      return @($out)
    }
  }

  # 砌体完成第二天：该层构造柱浇筑
  if ($sincePrev -eq 1) {
    $prevMasonry = @($prevNodes | Where-Object { (Get-NodeKind ([string]$_.名称)) -eq 'masonry' })
    if ($prevMasonry.Count -gt 0) {
      $mp = [regex]::Match([string]$prevMasonry[0].名称, '^((?:地下|负)?[一二三四五六七八九十\d]+层|首层|标准层|屋顶层|机房层)')
      if ($mp.Success) { [void]$out.Add($mp.Groups[1].Value + '构造柱混凝土浇筑'); return @($out) }
    }
  }

  $nextKinds = @($nextNodes | ForEach-Object { Get-NodeKind ([string]$_.名称) })
  # 拆模前：浇筑后 7 天内做养护，不生成「现浇结构施工」（垫层不养护）
  if (($nextKinds -contains 'cast') -and $prevConcrete.Count -gt 0 -and $sincePrev -ge 2 -and $sincePrev -le $降人数天数 `
      -and -not (Test-NoRebarCuring (Get-ConcretePart ([string]$prevConcrete[0].名称)))) {
    [void]$out.Add((Get-CuringName ([string]$prevConcrete[0].名称)))
    return @($out)
  }

  foreach ($t in @($nextNodes | Sort-Object 名称)) {
    $nm = [string]$t.名称
    $kind = Get-NodeKind $nm
    if ($kind -eq 'concrete') {
      # 垫层无钢筋无模板，浇筑前的空档不生成「钢筋及模板安装」
      if ($untilNext -le $空档上限 -and -not (Test-NoRebarCuring (Get-ConcretePart $nm))) {
        [void]$out.Add((Get-ConcretePart $nm) + '钢筋及模板安装')
      }
    } elseif ($kind -eq 'cast') {
      continue
    } elseif ($kind -eq 'accept') {
      $prevIsEarth = $false
      foreach ($p in @($prevNodes)) { if ([string]$p.名称 -match '土方|基槽') { $prevIsEarth = $true; break } }
      if ($prevIsEarth -and $nm -match '验槽$' -and $untilNext -le $空档上限) { [void]$out.Add('基槽清理'); continue }
      # 地基验槽、基础验收、主体验收、竣工验收：只当天记录，不生成准备；普通验收/试运行留准备日保证连续
      if (-not (Test-ImportantAccept $nm) -and $untilNext -le $空档上限) { [void]$out.Add($nm + '准备') }
    } else {
      if ($untilNext -le $空档上限) { [void]$out.Add((Suffix-ByKind $nm $false)) }
    }
  }
  return @($out)
}

# ---------------------------------------------------------------- 读 xlsx（全部工作表 + 日期样式识别）
function Read-XlsxSheets {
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
    # 共享字符串
    $shared = New-Object System.Collections.ArrayList
    $ssXml = & $readEntry 'xl/sharedStrings.xml'
    if ($ssXml) {
      foreach ($si in [regex]::Matches($ssXml, '<si>(.*?)</si>', 'Singleline')) {
        $t = ''
        foreach ($tm in [regex]::Matches($si.Groups[1].Value, '<t[^>]*>(.*?)</t>', 'Singleline')) { $t += $tm.Groups[1].Value }
        [void]$shared.Add((Unescape-Xml $t))
      }
    }
    # 样式 → numFmtId（识别日期列）
    $xfFmt = @()
    $customFmt = @{}
    $stXml = & $readEntry 'xl/styles.xml'
    if ($stXml) {
      $nfs = [regex]::Match($stXml, '<numFmts[^>]*>(.*?)</numFmts>', 'Singleline')
      if ($nfs.Success) {
        foreach ($fm in [regex]::Matches($nfs.Groups[1].Value, '<numFmt[^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"[^>]*/?>', 'Singleline')) {
          $customFmt[[int]$fm.Groups[1].Value] = (Unescape-Xml $fm.Groups[2].Value)
        }
      }
      $m = [regex]::Match($stXml, '<cellXfs[^>]*>(.*?)</cellXfs>', 'Singleline')
      if ($m.Success) {
        foreach ($xf in [regex]::Matches($m.Groups[1].Value, '<xf\b[^>]*?(?:/>|>.*?</xf>)', 'Singleline')) {
          $fm = [regex]::Match($xf.Value, 'numFmtId="(\d+)"')
          if ($fm.Success) { $xfFmt += [int]$fm.Groups[1].Value } else { $xfFmt += 0 }
        }
      }
    }
    # 工作表清单
    $wbXml = & $readEntry 'xl/workbook.xml'
    $relsXml = & $readEntry 'xl/_rels/workbook.xml.rels'
    $rels = @{}
    if ($relsXml) {
      foreach ($rm2 in [regex]::Matches($relsXml, 'Id="([^"]+)"[^>]*Target="([^"]+)"')) { $rels[$rm2.Groups[1].Value] = $rm2.Groups[2].Value }
    }
    $sheets = New-Object System.Collections.ArrayList
    foreach ($sm in [regex]::Matches($wbXml, '<sheet\b[^>]*?/?>')) {
      $tag = $sm.Value
      $nm = [regex]::Match($tag, 'name="([^"]*)"')
      $rid = [regex]::Match($tag, 'r:id="([^"]*)"')
      if (-not $nm.Success) { continue }
      $sheetName = Unescape-Xml $nm.Groups[1].Value
      $target = ''
      if ($rid.Success -and $rels.ContainsKey($rid.Groups[1].Value)) {
        $target = [string]$rels[$rid.Groups[1].Value]
        if ($target -match '^/') { $target = $target.TrimStart('/') } else { $target = 'xl/' + ($target -replace '^\./', '') }
        $target = $target -replace 'xl/xl/', 'xl/'
      }
      if (-not $target) { $target = 'xl/worksheets/sheet' + ($sheets.Count + 1) + '.xml' }
      $sheetXml = & $readEntry $target
      if (-not $sheetXml) { continue }

      $grid = @{}
      foreach ($rm in [regex]::Matches($sheetXml, '<row[^>]*r="(\d+)"[^>]*>(.*?)</row>', 'Singleline')) {
        $rowNo = [int]$rm.Groups[1].Value
        foreach ($cm in [regex]::Matches($rm.Groups[2].Value, '<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', 'Singleline')) {
          $col = $cm.Groups[1].Value
          $attrs = $cm.Groups[2].Value
          $inner = $cm.Groups[3].Value
          $val = ''
          if ($attrs -match 't="s"') {
            $vm = [regex]::Match($inner, '<v>(.*?)</v>', 'Singleline')
            if ($vm.Success) { $i = [int]$vm.Groups[1].Value; if ($i -lt $shared.Count) { $val = $shared[$i] } }
          } elseif ($attrs -match 't="inlineStr"') {
            $tm = [regex]::Match($inner, '<t[^>]*>(.*?)</t>', 'Singleline')
            if ($tm.Success) { $val = Unescape-Xml $tm.Groups[1].Value }
          } elseif ($attrs -match 't="(str|d)"') {
            $vm = [regex]::Match($inner, '<v>(.*?)</v>', 'Singleline')
            if ($vm.Success) { $val = Unescape-Xml $vm.Groups[1].Value }
          } else {
            $vm = [regex]::Match($inner, '<v>(.*?)</v>', 'Singleline')
            if ($vm.Success) {
              $raw = $vm.Groups[1].Value
              $sid = -1
              $sm2 = [regex]::Match($attrs, 's="(\d+)"')
              if ($sm2.Success) { $sid = [int]$sm2.Groups[1].Value }
              $nf = -1
              if ($sid -ge 0 -and $sid -lt $xfFmt.Count) { $nf = $xfFmt[$sid] }
              if ((Test-DateNumFmt $nf $customFmt) -and ($raw -match '^\d+(\.\d+)?$')) {
                $n = [double]$raw
                if ($n -gt 1 -and $n -lt 80000) {
                  $val = ([datetime]::new(1899, 12, 30)).AddDays([int]$n).ToString('yyyy-MM-dd')
                } else { $val = $raw }
              } else { $val = $raw }
            }
          }
          if ($val -ne '') { $grid[(('' + $rowNo) + '|' + $col)] = $val }
        }
      }
      [void]$sheets.Add([pscustomobject]@{ 名称 = $sheetName; Grid = $grid })
    }
    return , $sheets
  } finally { $zip.Dispose() }
}

# ---------------------------------------------------------------- 自动识别节点
Write-Output ('[工作内容] 读取资料文件：' + $资料文件)
$sheets = Read-XlsxSheets -路径 $资料文件
if ($sheets.Count -eq 0) { throw '资料文件中没有可读取的工作表' }

$nodes = New-Object System.Collections.ArrayList        # 节点：日期 + 名称 + 来源单元格
$dateNotes = New-Object System.Collections.ArrayList     # 同项多日期提示
$parseNotes = New-Object System.Collections.ArrayList    # 解析提示
$partialDateCells = New-Object System.Collections.ArrayList  # 年月/月日等不完整日期
$sheetNames = New-Object System.Collections.ArrayList
$dateCellCount = 0
$regionCount = 0

foreach ($sheet in $sheets) {
  [void]$sheetNames.Add($sheet.名称)
  $grid = $sheet.Grid
  if ($grid.Count -eq 0) { continue }

  # 行 → 列 → 值
  $rowCells = @{}
  $datesByRow = @{}
  $dateByCell = @{}
  $sheetPartial = New-Object System.Collections.ArrayList
  $sheetDateCount = 0
  foreach ($k in @($grid.Keys)) {
    $sp = $k -split '\|'
    $r = [int]$sp[0]
    $c = [string]$sp[1]
    $v = [string]$grid[$k]
    if (-not $rowCells.ContainsKey($r)) { $rowCells[$r] = @{} }
    $rowCells[$r][$c] = $v
    $iso = Try-DateIso $v
    if ($iso) {
      $dateByCell[$k] = $iso
      if (-not $datesByRow.ContainsKey($r)) { $datesByRow[$r] = New-Object System.Collections.ArrayList }
      [void]$datesByRow[$r].Add($c)
      $sheetDateCount++
    } elseif (Is-DateLikeText $v) {
      [void]$sheetPartial.Add([pscustomobject]@{ 行 = $r; 列 = $c; 值 = (('' + $v).Trim()) })
    }
  }
  if ($sheetDateCount -eq 0) { continue }
  $dateCellCount += $sheetDateCount

  $allCols = @($grid.Keys | ForEach-Object { ($_ -split '\|')[1] } | Sort-Object -Unique)
  $allCols = @($allCols | Sort-Object { Col-ToIndex $_ })

  # 有内容的行（空行是区块分界）
  $contentRows = New-Object System.Collections.ArrayList
  foreach ($r in @($rowCells.Keys | Sort-Object)) {
    $has = $false
    foreach ($v in $rowCells[$r].Values) {
      if (-not (Is-Junk ([string]$v))) { $has = $true; break }
    }
    if ($has) { [void]$contentRows.Add([int]$r) }
  }

  # 按空行切区块
  $regions = New-Object System.Collections.ArrayList
  $start = -1
  $prev = -2
  foreach ($r in $contentRows) {
    if ($start -lt 0) { $start = $r }
    elseif ($r -ne ($prev + 1)) { [void]$regions.Add([pscustomobject]@{ 开始 = $start; 结束 = $prev }); $start = $r }
    $prev = $r
  }
  if ($start -ge 0) { [void]$regions.Add([pscustomobject]@{ 开始 = $start; 结束 = $prev }) }
  $regionCount += $regions.Count

  # 第一遍：识别每个区块的日期列、表头行，并统计全表楼层表头
  $levelCounts = @{}
  $regionInfos = New-Object System.Collections.ArrayList
  foreach ($reg in $regions) {
    $regionDateCols = New-Object 'System.Collections.Generic.HashSet[string]'
    for ($r = $reg.开始; $r -le $reg.结束; $r++) {
      if ($datesByRow.ContainsKey($r)) { foreach ($c in $datesByRow[$r]) { [void]$regionDateCols.Add([string]$c) } }
    }
    $headerRows = New-Object 'System.Collections.Generic.HashSet[int]'
    for ($r = $reg.开始; $r -le $reg.结束; $r++) {
      if ($datesByRow.ContainsKey($r)) { continue }
      foreach ($c in $regionDateCols) {
        if ($rowCells.ContainsKey($r) -and $rowCells[$r].ContainsKey($c)) {
          $v = [string]$rowCells[$r][$c]
          if (-not (Is-Junk $v) -and -not (Try-DateIso $v) -and -not (Is-DateLikeText $v) -and -not (Is-DateHeaderLabel $v)) { [void]$headerRows.Add($r); break }
        }
      }
    }
    foreach ($hr in $headerRows) {
      foreach ($c in $rowCells[$hr].Keys) {
        $v = ('' + $rowCells[$hr][$c]).Trim()
        if (Is-LevelLabel $v) {
          if (-not $levelCounts.ContainsKey($c)) { $levelCounts[$c] = @{} }
          $levelCounts[$c][$v] = [int]$levelCounts[$c][$v] + 1
        }
      }
    }
    [void]$regionInfos.Add([pscustomobject]@{ 开始 = $reg.开始; 结束 = $reg.结束; 日期列 = $regionDateCols; 表头行 = $headerRows })
  }
  # 全表默认楼层（用于“本区块没有表头、但一行有多个楼层日期”的情况，如门窗表）
  $levelMap = @{}
  foreach ($c in $levelCounts.Keys) {
    $best = ''
    $bestN = 0
    foreach ($k in $levelCounts[$c].Keys) {
      if ([int]$levelCounts[$c][$k] -gt $bestN) { $best = $k; $bestN = [int]$levelCounts[$c][$k] }
    }
    if ($best) { $levelMap[$c] = $best }
  }

  # 列号 → 列名（用于从右向左收集层级标签）
  $colIndexToName = @{}
  foreach ($cc in $allCols) { $colIndexToName[(Col-ToIndex $cc)] = $cc }

  # 只写到年月/月日的日期不能当报验日，记录下来提示补全
  foreach ($p in $sheetPartial) {
    $lab = ''
    for ($j = (Col-ToIndex $p.列) - 1; $j -ge 1; $j--) {
      $pc0 = $colIndexToName[$j]
      if (-not $pc0) { continue }
      if (-not $rowCells.ContainsKey($p.行) -or -not $rowCells[$p.行].ContainsKey($pc0)) { continue }
      $v0 = ('' + $rowCells[$p.行][$pc0]).Trim()
      if (Is-Junk $v0) { continue }
      if (Try-DateIso $v0) { continue }
      if (Is-DateLikeText $v0) { continue }
      if (Is-DateHeaderLabel $v0) { continue }
      $lab = $v0
      break
    }
    [void]$partialDateCells.Add([pscustomobject]@{ 位置 = ($sheet.名称 + '!' + $p.列 + $p.行); 值 = $p.值; 名称 = $lab })
  }

  # 第二遍：逐日期格生成节点
  foreach ($info in $regionInfos) {
    # 日期列分组：相邻列（E/F/G）为一组；B、J、M 等被空格/标签隔开则各自成组
    $dateGroups = New-Object System.Collections.ArrayList
    $dateGroupOf = @{}
    $sortedDateCols = @($info.日期列 | Sort-Object { Col-ToIndex $_ })
    $gi = -1
    $prevIdx = -999
    foreach ($dc in $sortedDateCols) {
      $di = Col-ToIndex $dc
      if ($gi -lt 0 -or $di -ne ($prevIdx + 1)) {
        $gi++
        [void]$dateGroups.Add((New-Object System.Collections.ArrayList))
      }
      [void]$dateGroups[$gi].Add($dc)
      $dateGroupOf[$dc] = $gi
      $prevIdx = $di
    }
    # 表头上下文：遇到新的顶级分部（A 列）时只保留该分部内的表头，
    # 避免“屋面”区块被上方“卫生间/楼层”表头串用。
    $ctxHeaders = New-Object 'System.Collections.Generic.HashSet[int]'
    $lastDateRow = -1
    $prevA = ''
    for ($r = $info.开始; $r -le $info.结束; $r++) {
      $aVal = ''
      if ($rowCells.ContainsKey($r) -and $rowCells[$r].ContainsKey('A')) { $aVal = ('' + $rowCells[$r]['A']).Trim() }
      if ($aVal -and $aVal -ne $prevA) {
        if ($lastDateRow -ge 0) {
          # 只有出现新的表头行时才重置，否则模板/钢筋/混凝土/现浇结构等
          # 连续行会丢掉上方的楼层表头（E8=二层现浇结构 被误判为 一层）。
          $newHeaders = @($info.表头行 | Where-Object { $_ -gt $lastDateRow -and $_ -le $r })
          if ($newHeaders.Count -gt 0) {
            $ctxHeaders = New-Object 'System.Collections.Generic.HashSet[int]'
            foreach ($hr in $newHeaders) { [void]$ctxHeaders.Add($hr) }
          }
        }
        $prevA = $aVal
      }
      if ($info.表头行.Contains($r)) { [void]$ctxHeaders.Add($r) }
      if (-not $datesByRow.ContainsKey($r)) { continue }
      $rowCols = $datesByRow[$r]

      # 同一行里多个楼层列填了相同日期 → 合并为不分层（只取第一列，名称不加楼层）
      $mergeState = @{}
      $isoCols = @{}
      foreach ($cc in $rowCols) {
        $kk = (('' + $r) + '|' + $cc)
        if (-not $dateByCell.ContainsKey($kk)) { continue }
        $g = -1
        if ($dateGroupOf.ContainsKey($cc)) { $g = $dateGroupOf[$cc] }
        $mk = ([string]$dateByCell[$kk]) + '|' + $g
        if (-not $isoCols.ContainsKey($mk)) { $isoCols[$mk] = New-Object System.Collections.ArrayList }
        [void]$isoCols[$mk].Add($cc)
      }
      foreach ($mk in $isoCols.Keys) {
        $cols = @($isoCols[$mk])
        if ($cols.Count -lt 2) { continue }
        $allFloor = $true
        foreach ($cc in $cols) {
          $hv = ''
          for ($i2 = $r - 1; $i2 -ge $info.开始; $i2--) {
            if ($ctxHeaders.Contains($i2) -and $rowCells.ContainsKey($i2) -and $rowCells[$i2].ContainsKey($cc)) {
              $v2 = [string]$rowCells[$i2][$cc]
              if (-not (Is-Junk $v2) -and -not (Try-DateIso $v2) -and -not (Is-DateLikeText $v2) -and -not (Is-DateHeaderLabel $v2)) { $hv = ('' + $v2).Trim(); break }
            }
          }
          if (-not $hv -and $levelMap.ContainsKey($cc)) { $hv = $levelMap[$cc] }
          if (-not (Is-LevelLabel $hv)) { $allFloor = $false; break }
        }
        if (-not $allFloor) { continue }
        $first = $true
        foreach ($cc in $cols) {
          if ($first) { $mergeState[$cc] = 'nofloor'; $first = $false } else { $mergeState[$cc] = 'skip' }
        }
      }

      foreach ($c in $rowCols) {
        $key = (('' + $r) + '|' + $c)
        if (-not $dateByCell.ContainsKey($key)) { continue }
        $iso = [string]$dateByCell[$key]
        $noFloorMerge = $false
        if ($mergeState.ContainsKey($c)) {
          if ($mergeState[$c] -eq 'skip') { continue }
          $noFloorMerge = $true
        }

        # 左侧层级：只取本日期列所在表格的标签列。
        # 相邻日期列（如 一层/二层/三层）视为同一组，共用左侧层级；
        # 遇到另一组日期列（如右侧并排台账的 J 列 / 计划列 M 列）立即停止，
        # 避免把左边表格的「找平层」串到右边表格的「一层」上。
        $parts = New-Object System.Collections.ArrayList
        $labelInDateCol = $false
        $cIdx = Col-ToIndex $c
        for ($ci = $cIdx - 1; $ci -ge 1; $ci--) {
          $pc = $colIndexToName[$ci]
          if (-not $pc) { continue }
          if (-not $rowCells.ContainsKey($r)) { continue }
          $sameVal = ''
          if ($rowCells[$r].ContainsKey($pc)) { $sameVal = ('' + $rowCells[$r][$pc]).Trim() }
          $sameIsText = (-not (Is-Junk $sameVal)) -and (-not (Try-DateIso $sameVal)) -and (-not (Is-DateLikeText $sameVal))
          if ($info.日期列.Contains($pc)) {
            # 同一列可能别的行放日期、本行放文字（如 C3=土方回填、D3=日期）。
            # 本行是文字时按标签处理，不能因为该列是日期列就跳过。
            if ($sameIsText) {
              if (-not (Is-DateHeaderLabel $sameVal) -and $sameVal -notmatch '^\d+(\.\d+)?$') {
                [void]$parts.Insert(0, $sameVal)
                $labelInDateCol = $true
              }
              continue
            }
            if ($dateGroupOf.ContainsKey($pc) -and $dateGroupOf[$pc] -eq $dateGroupOf[$c]) { continue }
            break
          }
          $v = Get-InheritedLabel $info.开始 $r $pc $rowCells
          if (-not $v) { continue }
          if (Is-DateLikeText $v) { continue }
          if (Is-DateHeaderLabel $v) {
            # 同行写「开工日期」等是标签，要保留；从上方继承来的日期表头才跳过
            $sameRow = ''
            if ($rowCells.ContainsKey($r) -and $rowCells[$r].ContainsKey($pc)) { $sameRow = ('' + $rowCells[$r][$pc]).Trim() }
            if (-not (Is-DateHeaderLabel $sameRow)) { continue }
          }
          if ($v -match '^\d+(\.\d+)?$') { continue }
          [void]$parts.Insert(0, $v)
        }
        $name = Compose-Name $parts
        if (-not $name) { continue }

        # 部位型分部（如“屋面”）作为前缀
        $top = Get-InheritedLabel $info.开始 $r 'A' $rowCells
        if ($top -and ($部位型分部 -contains $top) -and -not $name.StartsWith($top)) { $name = $top + $name }

        # 上方列头（楼层 / 部位），本区块没有则用全表默认楼层
        $header = ''
        for ($i = $r - 1; $i -ge $info.开始; $i--) {
          if ($ctxHeaders.Contains($i) -and $rowCells.ContainsKey($i) -and $rowCells[$i].ContainsKey($c)) {
            $v = [string]$rowCells[$i][$c]
            if (-not (Is-Junk $v) -and -not (Try-DateIso $v) -and -not (Is-DateLikeText $v) -and -not (Is-DateHeaderLabel $v)) { $header = ('' + $v).Trim(); break }
          }
        }
        if (-not $header -and $rowCols.Count -ge 2 -and $levelMap.ContainsKey($c)) { $header = $levelMap[$c] }
        # 标签本身插在日期列中间（如 C3=土方回填、D3=日期）时，日期属于该标签，
        # 不再套用上方楼层表头，避免出现「一层土方回填」。
        if ($header -and -not $labelInDateCol -and -not $noFloorMerge) {
          $lastPart = [string]$parts[$parts.Count - 1]
          $isLoc = Is-LocationLabel $lastPart
          # 单日期 + 楼层表头 + 名称本身已是部位（如“东立面一般抹灰”），不再重复加楼层
          if (-not ($isLoc -and $rowCols.Count -eq 1 -and (Is-LevelLabel $header))) {
            $name = Merge-Text $header $name
          }
        }
        $name = Fix-Name $name

        # 通用名称加分部分位前缀：建筑地面下的「找平层/找坡层/隔离层」→ 地面找平层 …
        # 屋面已在上面加过「屋面」前缀，不会再重复。
        if (($parts.Count -ge 2) -and ($name -match '^(找平层|找坡层|隔离层|保护层|防水层|面层|基层|垫层|保温层|结合层)$')) {
          $div = Get-InheritedLabel $info.开始 $r 'B' $rowCells
          if ($div) {
            if ($div -eq '建筑地面') { $div = '地面' }
            if ($div -ne $name -and -not $name.StartsWith($div)) { $name = $div + $name }
          }
        }

        if ($忽略名称 -contains $name -or $name -match '^计划(开工|竣工)$') {
          [void]$parseNotes.Add('已忽略计划节点「' + $name + '」（' + $iso + '，' + $sheet.名称 + '!' + $c + $r + '），不作为施工内容')
          continue
        }
        if ($name) {
          if ($noFloorMerge) { [void]$mergedProcesses.Add($name) }
          [void]$nodes.Add([pscustomobject]@{ 日期 = $iso; 名称 = $name; 区块 = ($sheet.名称 + '!' + $c + $r) })
        }
      }
      $lastDateRow = $r
    }
  }
  Write-Output ('[工作内容] 工作表「' + $sheet.名称 + '」：日期 ' + $sheetDateCount + ' 个，区块 ' + $regions.Count + ' 个')
}
Write-Output ('[工作内容] 解析出节点 ' + $nodes.Count + ' 条')

if ($partialDateCells.Count -gt 0) {
  $seenPartial = @{}
  $shown = 0
  foreach ($p in $partialDateCells) {
    $pk = $p.位置 + '|' + $p.值
    if ($seenPartial.ContainsKey($pk)) { continue }
    $seenPartial[$pk] = $true
    $shown++
    if ($shown -gt 20) { continue }
    $who = ''
    if ($p.名称) { $who = '，对应「' + $p.名称 + '」' }
    [void]$parseNotes.Add('日期只写到年月/月日，未作为报验日：「' + $p.值 + '」（' + $p.位置 + '）' + $who + '；如需报验请补全到具体某一天')
  }
  if ($partialDateCells.Count -gt 20) {
    [void]$parseNotes.Add('另有 ' + ($partialDateCells.Count - 20) + ' 处只写到年月/月日的日期未列出，均未作为报验日')
  }
}

# 单层工程：整表只出现「一层/首层」时，视为不分层施工，名称中省略楼层
$floorPrefixes = New-Object 'System.Collections.Generic.HashSet[string]'
foreach ($t in $nodes) {
  $fm = [regex]::Match([string]$t.名称, '^((?:地下|负)?[一二三四五六七八九十\d]+层|首层|屋顶层|屋面层|机房层|标准层|地下室)')
  if ($fm.Success) { [void]$floorPrefixes.Add($fm.Groups[1].Value) }
}
if ($floorPrefixes.Count -eq 1) {
  $onlyFloor = @($floorPrefixes)[0]
  if ($onlyFloor -eq '一层' -or $onlyFloor -eq '首层') {
    $stripped = 0
    foreach ($t in $nodes) {
      if (([string]$t.名称).StartsWith($onlyFloor)) {
        $n2 = ([string]$t.名称).Substring($onlyFloor.Length)
        if ($n2) { $t.名称 = $n2; $stripped++ }
      }
    }
    if ($stripped -gt 0) {
      [void]$parseNotes.Add('全表仅出现「' + $onlyFloor + '」，按不分层工程省略名称中的楼层前缀（共 ' + $stripped + ' 条）')
    }
  }
}

# ---------------------------------------------------------------- 去重（同日期同名称合并）
$uniq = New-Object System.Collections.ArrayList
$seen = @{}
foreach ($t in $nodes) {
  $k = ($t.日期 + '|' + $t.名称)
  if ($seen.ContainsKey($k)) { continue }
  $seen[$k] = $true
  [void]$uniq.Add($t)
}
$nodes = @($uniq | Sort-Object 日期, 名称)
if ($nodes.Count -eq 0) { throw '未从资料文件中识别出任何「日期 + 名称」节点，请检查表格（名称在左、日期在右）' }
$nodeDates = @($nodes | ForEach-Object { $_.日期 } | Sort-Object -Unique)
Write-Output ('[工作内容] 去重后节点 ' + $nodes.Count + ' 条，覆盖 ' + $nodeDates.Count + ' 个报验日')

# 基础和主体施工日期窗口（用于雨雪停工判断）
$structDates = @($nodes | Where-Object { Test-StructuralName ([string]$_.名称) } | ForEach-Object { [string]$_.日期 } | Sort-Object -Unique)
$structStart = ''
$structEnd = ''
if ($structDates.Count -gt 0) { $structStart = $structDates[0]; $structEnd = $structDates[$structDates.Count - 1] }

# 同项多日期：提示（不阻断，资料里同一工序常有多个检验批日期）
$byName = @{}
foreach ($t in $nodes) {
  if (-not $byName.ContainsKey($t.名称)) { $byName[$t.名称] = New-Object System.Collections.ArrayList }
  [void]$byName[$t.名称].Add($t.日期)
}
foreach ($k in ($byName.Keys | Sort-Object)) {
  $ds = @($byName[$k] | Sort-Object -Unique)
  if ($ds.Count -gt 1) {
    if ((Get-NodeKind $k) -eq 'cast') {
      [void]$dateNotes.Add('「' + $k + '」有 ' + $ds.Count + ' 个日期：' + ($ds -join '、') + '（现浇结构按拆模日期原样记录，不需要的请删除对应行）')
    } else {
      [void]$dateNotes.Add('「' + $k + '」有 ' + $ds.Count + ' 个日期：' + ($ds -join '、') + '（前面日期按「施工」、最后一个日期按「完成」输出；不需要的请删除对应行）')
    }
  }
}

# ---------------------------------------------------------------- 日期范围（不停工排除，全部生成，由人工核对删改）
$d1 = Parse-DateEx $nodeDates[0]
$d2 = Parse-DateEx $nodeDates[$nodeDates.Count - 1]
if ($开始) { $d1 = Parse-DateEx $开始 }
if ($结束) { $d2 = Parse-DateEx $结束 }

$allDays = New-Object System.Collections.ArrayList
for ($d = $d1; $d -le $d2; $d = $d.AddDays(1)) {
  [void]$allDays.Add($d.ToString('yyyy-MM-dd'))
}
Write-Output ('[工作内容] 记录范围 ' + $d1.ToString('yyyy-MM-dd') + ' ~ ' + $d2.ToString('yyyy-MM-dd') + '，共 ' + $allDays.Count + ' 天')

# ---------------------------------------------------------------- 第一步取天气
$wxMap = @{}
$wxMeta = $null
$wxError = ''
$tmpDir = Join-Path $Root '_临时'
if (-not (Test-Path -LiteralPath $tmpDir)) { New-Item -ItemType Directory -Force -Path $tmpDir | Out-Null }
$wxJson = Join-Path $tmpDir '第一步天气.json'
$wxCsv = Join-Path $tmpDir '第一步天气明细.csv'
$wxScript = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) '天气数据.ps1'
$wxCache = $缓存文件
if (-not $wxCache) { $wxCache = Join-Path $Root '天气缓存.json' }
$wxHist = $历史文件
if (-not $wxHist) { $wxHist = Join-Path $Root '历史天气提取.xlsx' }
if (Test-Path -LiteralPath $wxScript) {
  # 「回填」是第二步专用来源（读工作内容表「天气」列）；第一步没有该列可读，降级为智能，
  # 生成的《工作内容_待核对.xlsx》天气栏先按缓存/在线填充，第二步再由用户选择回填覆盖。
  $wxSrc = $天气来源
  if ($wxSrc -eq '回填') { $wxSrc = '智能'; Write-Output '[工作内容][提示] 第一步不支持「回填」来源，本次天气按智能获取；回填请在第二步选择' }
  Write-Output ('[工作内容] 获取天气（' + $wxSrc + '）…')
  try {
    & $wxScript -开始 $d1.ToString('yyyy-MM-dd') -结束 $d2.ToString('yyyy-MM-dd') -来源 $wxSrc -输出 $wxJson -明细Csv $wxCsv -缓存文件 $wxCache -历史文件 $wxHist | Out-Null
    if (Test-Path -LiteralPath $wxJson) {
      $wobj = Get-Content -LiteralPath $wxJson -Raw -Encoding UTF8 | ConvertFrom-Json
      if ($wobj.meta) { $wxMeta = $wobj.meta }
      foreach ($d in @($wobj.jl)) {
        if ($d.iso) { $wxMap[[string]$d.iso] = [pscustomobject]@{ wx = [string]$d.wx; temp = [string]$d.temp; wind = [string]$d.wind } }
      }
      Write-Output ('[工作内容] 天气已取 ' + $wxMap.Count + ' 天')
    }
  } catch {
    $wxError = $_.Exception.Message
    Write-Output ('[工作内容][警告] 天气获取失败，天气栏留空：' + $wxError)
  }
} else {
  $wxError = '未找到 天气数据.ps1'
  Write-Output ('[工作内容][警告] ' + $wxError + '，天气栏留空')
}

# 节点按日期归组
$byDate = @{}
foreach ($t in $nodes) {
  if (-not $byDate.ContainsKey($t.日期)) { $byDate[$t.日期] = New-Object System.Collections.ArrayList }
  [void]$byDate[$t.日期].Add($t)
}

# ---------------------------------------------------------------- 非报验日填充：取“下一个报验节点”的工序
$nodeList = @($nodes | Sort-Object 日期, 名称)
$dateNodes = @{}
foreach ($t in $nodeList) {
  if (-not $dateNodes.ContainsKey($t.日期)) { $dateNodes[$t.日期] = New-Object System.Collections.ArrayList }
  [void]$dateNodes[$t.日期].Add($t)
}
$nodeDatesSorted = @($dateNodes.Keys | Sort-Object)
# 同一工序有多个日期时：最后一个日期视为完成，前面的日期按施工输出
$lastDateByName = @{}
foreach ($t in $nodeList) { $lastDateByName[$t.名称] = $t.日期 }
# 验收 / 试运行类节点：不当作施工工序，改为「准备」类工作内容
function Is-AcceptOnly {
  param([string]$n)
  return ($n -match '验收$' -or $n -match '试运行$' -or $n -eq '工程开工')
}
# 验收 / 试运行类节点也不加「完成」后缀
function Suffix-ByKind {
  param([string]$n, [bool]$done)
  if ((Is-AcceptOnly $n) -or (Test-ImportantAccept $n)) { return $n }
  # 混凝土浇筑只有一天，浇筑当天就叫「XX混凝土浇筑」，不加「完成」
  if ($done -and (Get-NodeKind $n) -eq 'concrete') { return $n }
  if ($done) { return ($n + '完成') }
  return ($n + '施工')
}
# 监理意见的主语：去掉「完成/施工/安装」，避免出现「对…安装完成进行验收」
function Get-AcceptSubject {
  param([string]$n)
  $t = ('' + $n).Trim()
  if ($t.EndsWith('完成')) { $t = $t.Substring(0, $t.Length - 2).Trim() }
  if ($t.EndsWith('施工')) { $t = $t.Substring(0, $t.Length - 2).Trim() }
  if ($t.EndsWith('安装')) { $t = $t.Substring(0, $t.Length - 2).Trim() }
  return $t
}
# 同一工序：去掉「完成/施工」后缀后比较，避免完成日另起一段
function Get-ProcessKey {
  param([string]$n)
  $t = ('' + $n).Trim()
  if ($t.EndsWith('完成') -or $t.EndsWith('施工')) { $t = $t.Substring(0, $t.Length - 2).Trim() }
  return $t
}

# ---------------------------------------------------------------- 逐日装配
$items = New-Object System.Collections.ArrayList
$notes = New-Object System.Collections.ArrayList        # 每天条数超限（写入说明页）
$gapNotes = New-Object System.Collections.ArrayList
$runNotes = New-Object System.Collections.ArrayList     # 同一工序超长截断（写入说明页）
$preNotes = New-Object System.Collections.ArrayList     # 完成前置施工无法补填（写入说明页）
$dayRows = @{}
$recordedDays = @{}
$weatherStopDays = 0
$reducedPeopleRows = 0

# 基础和主体施工日期窗口（天气停工判断）
$structStartDt = $null
$structEndDt = $null
if ($structStart) { $structStartDt = Parse-DateEx $structStart }
if ($structEnd) { $structEndDt = Parse-DateEx $structEnd }

function Add-DayRow {
  param($rows, [string]$name, [string]$mark, [string]$src, [string]$opinion)
  foreach ($row in $rows) { if ($row.内容 -eq $name) { return } }
  [void]$rows.Add([pscustomobject]@{
    内容 = $name; 标记 = $mark; 来源 = $src; 监理意见 = $opinion; 减人 = $false
  })
}

foreach ($iso in $allDays) {
  $dt = [datetime]::ParseExact($iso, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
  $rows = New-Object System.Collections.ArrayList

  if ($byDate.ContainsKey($iso)) {
    # 报验日：节点名 + 完成（同一工序的早期日期按施工；现浇结构按拆模日原样记录；混凝土浇筑不加「完成」）
    foreach ($t in @($byDate[$iso] | Sort-Object 名称)) {
      $kind = Get-NodeKind ([string]$t.名称)
      if ($kind -eq 'cast') {
        Add-DayRow $rows ([string]$t.名称) '报验' ([string]$t.区块) ''
      } else {
        if ($kind -eq 'concrete') {
          # 浇筑当天先记钢筋及模板验收，再记浇筑（垫层无钢筋模板，只记浇筑）
          $part = Get-ConcretePart ([string]$t.名称)
          if (-not (Test-NoRebarCuring $part)) {
            Add-DayRow $rows ($part + '钢筋及模板验收') '施工中' ([string]$t.区块) ('对' + $part + '钢筋及模板进行隐蔽验收')
          }
        }
        $done = ($t.日期 -eq [string]$lastDateByName[$t.名称])
        Add-DayRow $rows (Suffix-ByKind $t.名称 $done) '报验' ([string]$t.区块) ''
      }
    }
  } else {
    # 非报验日：按前后报验节点推断，推断不出或超出上限就留空
    $prevDate = $null
    $nextDate = $null
    foreach ($nd in $nodeDatesSorted) {
      if ($nd -lt $iso) { $prevDate = $nd }
      elseif ($nd -gt $iso) { $nextDate = $nd; break }
    }
    if ($nextDate) {
      $prevNodes = @()
      if ($prevDate -and $dateNodes.ContainsKey($prevDate)) { $prevNodes = @($dateNodes[$prevDate]) }
      $nextNodes = @($dateNodes[$nextDate])
      $guess = @(Get-GapContents $iso $dt $prevDate $nextDate $prevNodes $nextNodes)
      foreach ($nm in $guess) {
        if ([string]$nm) { Add-DayRow $rows ([string]$nm) '施工中' ([string]$nextNodes[0].区块) '' }
      }
    }
  }

  if ($rows.Count -eq 0) { continue }

  # 每天上限
  if ($rows.Count -gt $每天最多条数) {
    $drop = @($rows[$每天最多条数..($rows.Count - 1)] | ForEach-Object { $_.内容 })
    [void]$notes.Add($iso + ' 有 ' + $rows.Count + ' 条，超过每天上限 ' + $每天最多条数 + '（未列出：' + ($drop -join '、') + '）')
    while ($rows.Count -gt $每天最多条数) { $rows.RemoveAt($rows.Count - 1) }
  }

  # 全天雨雪停工：只在基础/主体施工窗口内，且当天没有报验
  if ($structStartDt -and $structEndDt -and $dt -ge $structStartDt -and $dt -le $structEndDt -and $wxMap.ContainsKey($iso)) {
    $wxText = [string]$wxMap[$iso].wx
    if (Test-AllDayPrecip $wxText) {
      $hasReport = $false
      foreach ($row in $rows) { if ($row.标记 -eq '报验') { $hasReport = $true; break } }
      if (-not $hasReport) {
        $opinion = '因雨停工'
        if ($wxText -match '雪|冰雹|冻雨') { $opinion = '因雪停工' }
        $rows = New-Object System.Collections.ArrayList
        Add-DayRow $rows '未施工' '天气停工' '天气' $opinion
        $weatherStopDays++
      }
    }
  }

  $dayRows[$iso] = $rows
}

# ---------------------------------------------------------------- 日期连续：推断不出的孤立空天按前一天内容延续
$contFill = 0
foreach ($iso in $allDays) {
  if ($dayRows.ContainsKey($iso)) { continue }
  $dt = [datetime]::ParseExact($iso, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
  $prevDate = $null; $nextDate = $null
  foreach ($nd in $nodeDatesSorted) {
    if ($nd -lt $iso) { $prevDate = $nd }
    elseif ($nd -gt $iso) { $nextDate = $nd; break }
  }
  if (-not $prevDate -or -not $nextDate) { continue }
  $pd = [datetime]::ParseExact($prevDate, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
  $ndt = [datetime]::ParseExact($nextDate, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
  # 停工过长的空档保持留空（原逻辑）
  if (($dt - $pd).Days -gt $空档上限 -or ($ndt - $dt).Days -gt $空档上限) { continue }
  $fillName = ''
  $prevIso = $dt.AddDays(-1).ToString('yyyy-MM-dd')
  if ($dayRows.ContainsKey($prevIso)) {
    $prevRows = @($dayRows[$prevIso] | Where-Object { $_.内容 -ne '未施工' })
    $workRows = @($prevRows | Where-Object { $_.标记 -eq '施工中' })
    if ($workRows.Count -gt 0) { $prevRows = $workRows }
    if ($prevRows.Count -gt 0) {
      $pc = [string]$prevRows[$prevRows.Count - 1].内容
      if ($pc -match '养护$') {
        $fillName = $pc
      } elseif ($pc -match '放线$') {
        $fm = [regex]::Match($pc, '^((?:地下|负)?[一二三四五六七八九十\d]+层|首层|标准层|屋顶层|机房层)')
        if ($fm.Success) { $fillName = $fm.Groups[1].Value + '钢筋及模板安装' }
      }
      if (-not $fillName) { $fillName = (Get-ProcessKey $pc) + '施工' }
    }
  }
  if (-not $fillName -and $dateNodes.ContainsKey($nextDate)) {
    $fillName = (Get-ProcessKey ([string](@($dateNodes[$nextDate])[0].名称))) + '施工'
  }
  if (-not $fillName) { continue }
  $rows = New-Object System.Collections.ArrayList
  Add-DayRow $rows $fillName '施工中' '连续补填' ''
  $dayRows[$iso] = $rows
  $contFill++
}
if ($contFill -gt 0) { [void]$notes.Add('日期连续：' + $contFill + ' 天推断不出的孤立空天按前一天施工内容延续补填') }

# ---------------------------------------------------------------- 完成报验的前置施工
# 「XX完成」的前一天必须有该工序的施工记录，不能没有任何记录就直接完成；
# 缺失时在前一天补一条「XX施工」。前一天放不下（会把当天挤到第二页）就再往前找一天，
# 最多往前 7 天；仍放不下或前一天是记录范围第一天的，写入说明页交人工处理。
# 特例：混凝土浇筑、现浇结构是「只有一天」的工序，不前推——浇筑当天已按
#       「XX钢筋及模板验收 + XX混凝土浇筑」两条记录，现浇结构按拆模日只记当天。
# 单页容量实测（施工日记模板，全角字）：一天最多 6 条；只有一条时名称可到 24 字，
# 两条及以上时每条名称必须 ≤16 字，超过就会折页，第二步按「页数不符」拒绝出稿。
$preFill = 0
$preShifted = 0
$firstDay = [string]$allDays[0]
$INV_CULTURE = [System.Globalization.CultureInfo]::InvariantCulture
$页面行数上限 = [Math]::Min($每天最多条数, 6)
function Get-VisLen { param([string]$s) return (($s -replace '\s', '').Length) }
# 单页容量（施工日记模板实测）：一天最多 6 条；全部 ≤16 字时最稳，
# 出现 17～24 字的长名时，当天其余条目必须 ≤8 字才不折页（19+8、22+6 实测在一页内，19+13 起折页）。
function Test-FitsWith {
  param($rowsList, [string]$newName)
  $lens = @(foreach ($r in $rowsList) { Get-VisLen ([string]$r.内容) })
  $lens += (Get-VisLen $newName)
  $n = $lens.Count
  if ($n -gt $页面行数上限) { return $false }
  if ($n -eq 1) { return ($lens[0] -le 24) }
  $long = @($lens | Where-Object { $_ -gt 16 })
  if ($long.Count -eq 0) { return $true }
  if ($long.Count -gt 1) { return $false }
  if ($long[0] -gt 24) { return $false }
  foreach ($L in $lens) { if ($L -le 16 -and $L -gt 8) { return $false } }
  return $true
}
foreach ($iso in $allDays) {
  if (-not $dayRows.ContainsKey($iso)) { continue }
  $need = @()
  foreach ($row in @($dayRows[$iso])) {
    if ($row.标记 -ne '报验') { continue }
    $n = [string]$row.内容
    if (-not $n.EndsWith('完成')) { continue }
    $k = Get-ProcessKey $n
    if (-not $k) { continue }
    $kind = Get-NodeKind $k
    if ($kind -eq 'concrete' -or $kind -eq 'cast') { continue }
    if (-not ($need -contains $k)) { $need += $k }
  }
  if ($need.Count -eq 0) { continue }
  $curDt = [datetime]::ParseExact($iso, 'yyyy-MM-dd', $INV_CULTURE)
  foreach ($k in $need) {
    $placed = $false
    $gaveUp = ''
    for ($back = 1; $back -le 7; $back++) {
      $prevIso = $curDt.AddDays(-$back).ToString('yyyy-MM-dd')
      if ($prevIso -lt $firstDay) {
        $gaveUp = 'firstday'
        if ($iso -ne $firstDay) {
          [void]$preNotes.Add($iso + '「' + $k + '完成」往前已到记录范围第一天 ' + $firstDay + '，前置施工需人工补记')
        }
        break
      }
      $prevRows = @()
      if ($dayRows.ContainsKey($prevIso)) { $prevRows = @($dayRows[$prevIso]) }
      $isStop = $false
      foreach ($r in $prevRows) { if ($r.标记 -eq '天气停工') { $isStop = $true } }
      if ($isStop) { continue }
      $has = $false
      foreach ($r in $prevRows) {
        if ($r.标记 -ne '报验' -and (Get-ProcessKey ([string]$r.内容)) -eq $k) { $has = $true }
      }
      if ($has) { $placed = $true; break }
      $target = $null
      if ($dayRows.ContainsKey($prevIso)) { $target = $dayRows[$prevIso] }
      else { $target = New-Object System.Collections.ArrayList }
      if (-not (Test-FitsWith @($target) ($k + '施工'))) { continue }
      $dayRows[$prevIso] = $target
      Add-DayRow $target ($k + '施工') '施工中' '完成前置' ''
      $preFill++
      $placed = $true
      if ($back -gt 1) {
        $preShifted++
        [void]$preNotes.Add($iso + '「' + $k + '完成」的前一天放不下，前置施工改记在 ' + $prevIso)
      }
      break
    }
    if (-not $placed -and $gaveUp -ne 'firstday') {
      [void]$preNotes.Add($iso + '「' + $k + '完成」往前 7 天都排不下（「' + $k + '施工」' + (Get-VisLen ($k + '施工')) + ' 字，与当天其他条目同页会折页），需人工补记前置施工')
    }
  }
}
if ($preFill -gt 0) { Write-Output ('[工作内容] 完成前置施工：补填 ' + $preFill + ' 条「XX施工」（其中 ' + $preShifted + ' 条因前一天排版放不下，往前挪了 1～6 天）') }


# ---------------------------------------------------------------- 工序连续时长
# 「同一工序」按去掉完成/施工后缀后的名称归并（报验日不计入连续天数）；
# 连续超过上限只提示，不再改名「（续）」，日期名称保持原样连续；
# 连续超过降人数天数时人数降为「降后人数」左右随机。
$contentDates = @{}
foreach ($iso in $allDays) {
  if (-not $dayRows.ContainsKey($iso)) { continue }
  foreach ($row in $dayRows[$iso]) {
    $c = [string]$row.内容
    if ($c -eq '未施工') { continue }
    if ($row.标记 -eq '报验') { continue }
    $key = Get-ProcessKey $c
    if (-not $contentDates.ContainsKey($key)) { $contentDates[$key] = New-Object System.Collections.ArrayList }
    [void]$contentDates[$key].Add($iso)
  }
}

foreach ($c in @($contentDates.Keys | Sort-Object)) {
  $dates = @($contentDates[$c] | Sort-Object -Unique)
  $runs = New-Object System.Collections.ArrayList
  $cur = New-Object System.Collections.ArrayList
  $prevDt = $null
  foreach ($iso in $dates) {
    $dt = [datetime]::ParseExact($iso, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
    if ($null -ne $prevDt -and (($dt - $prevDt).Days -eq 1)) {
      [void]$cur.Add($iso)
    } else {
      if ($cur.Count -gt 0) { [void]$runs.Add($cur) }
      $cur = New-Object System.Collections.ArrayList
      [void]$cur.Add($iso)
    }
    $prevDt = $dt
  }
  if ($cur.Count -gt 0) { [void]$runs.Add($cur) }

  $redDays = $降人数天数
  if ($mergedProcesses.Contains($c)) { $redDays = $redDays * 2 }

  foreach ($run in $runs) {
    $runDates = @($run)
    if ($runDates.Count -gt $同一工序上限) {
      # 超长工序不再改名「（续）」，名称和日期原样连续，只在说明页提示
      [void]$runNotes.Add('「' + $c + '」连续 ' + $runDates.Count + ' 天，超过 ' + $同一工序上限 + ' 天，名称保持原样、日期保持连续，请核对实际工期')
    }
    if ($runDates.Count -gt $redDays) {
      foreach ($iso in $runDates) {
        foreach ($row in $dayRows[$iso]) {
          if ((Get-ProcessKey ([string]$row.内容)) -eq $c -and -not $row.减人) { $row.减人 = $true; $reducedPeopleRows++ }
        }
      }
    }
  }
}

# ---------------------------------------------------------------- 生成明细行
foreach ($iso in $allDays) {
  if (-not $dayRows.ContainsKey($iso)) { continue }
  $rows = @($dayRows[$iso])
  if ($rows.Count -eq 0) { continue }
  $dt = [datetime]::ParseExact($iso, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
  $week = $WEEK_CN[[int]$dt.DayOfWeek]
  $weatherText = ''
  if ($wxMap.ContainsKey($iso)) { $weatherText = Get-WeatherText $wxMap[$iso] }
  $recordedDays[$iso] = $true

  # 监理意见
  foreach ($row in $rows) {
    if ($row.监理意见) { continue }
    if ($row.标记 -ne '报验') { continue }
    $n = [string]$row.内容
    $subject = Get-AcceptSubject $n
    if ($n -match '验槽$') { $row.监理意见 = '参加地基验槽' }
    elseif ($n -eq '工程开工') { $row.监理意见 = '审核开工条件' }
    elseif ($n -match '验收$' -or $n -match '试运行$') { $row.监理意见 = '参加' + $n }
    elseif ($subject -match '混凝土浇筑|砼|浇筑') { $row.监理意见 = '对' + $subject + '进行旁站' }
    elseif ($subject -match '钢筋|导管|等电位|引下线|防水|隔离层|接地|基土|回填|灰土') { $row.监理意见 = '对' + $subject + '进行隐蔽验收' }
    else { $row.监理意见 = '对' + $subject + '进行验收' }
  }
  $hasJ = $false
  foreach ($row in $rows) { if ($row.监理意见) { $hasJ = $true; break } }
  if (-not $hasJ) { $rows[0].监理意见 = '日常巡视' }

  for ($i = 0; $i -lt $rows.Count; $i++) {
    $row = $rows[$i]
    $cnt = 0
    if ([string]$row.内容 -ne '未施工') {
      if ($row.减人) {
        # 连续超长工序：人数在「降后人数」左右随机（4～6），不再固定一个数
        $h = 0
        $s = ($iso + '|减员|' + [string]$row.内容)
        foreach ($ch in $s.ToCharArray()) { $h = ($h * 31 + [int]$ch) % 100000 }
        $low = $降后人数 - 1
        if ($low -lt 1) { $low = 1 }
        $cnt = $low + ($h % 3)
      } else {
        $h = 0
        $s = ($iso + '|' + [string]$row.内容)
        foreach ($ch in $s.ToCharArray()) { $h = ($h * 31 + [int]$ch) % 100000 }
        $cnt = $人数最少 + ($h % ($人数最多 - $人数最少 + 1))
      }
    }
    $remark = ''
    if ($row.标记 -eq '天气停工') { $remark = '全天雨雪，停工' }
    elseif ($row.减人) { $remark = '连续施工超' + $降人数天数 + '天，人数下调' }
    [void]$items.Add([pscustomobject][ordered]@{
      日期 = $iso; 星期 = $week; 天气 = $weatherText; 序号 = ($i + 1)
      工作内容 = $row.内容; 人数 = $cnt
      标记 = $row.标记; 监理意见 = $row.监理意见
      来源 = $row.来源
      备注 = $remark
    })
  }
}

$skippedDays = $allDays.Count - $recordedDays.Count
[void]$gapNotes.Add('空白 ' + $skippedDays + ' 天：仅超过空档延续上限（' + $空档上限 + ' 天）的长期停工段留空；重要验收只当天记录、不生成准备日。')
[void]$gapNotes.Add('天气停工 ' + $weatherStopDays + ' 天：基础和主体施工期间全天雨/雪且当天无报验，记为未施工。')
Write-Output ('[工作内容] 共 ' + $items.Count + ' 条，覆盖 ' + $recordedDays.Count + ' 天（日历 ' + $allDays.Count + ' 天，空白 ' + $skippedDays + ' 天，天气停工 ' + $weatherStopDays + ' 天）')

# ---------------------------------------------------------------- 写 xlsx
function Escape-Xml {
  param([string]$s)
  if ($null -eq $s) { return '' }
  return ($s -replace '&', '&amp;' -replace '<', '&lt;' -replace '>', '&gt;' -replace '"', '&quot;' -replace "'", '&apos;')
}
function New-CellXml {
  param([string]$ref, [string]$val, [bool]$isNum, [string]$style)
  $sAttr = ''
  if ($style) { $sAttr = ' s="' + $style + '"' }
  if ($null -eq $val -or $val -eq '') { return '<c r="' + $ref + '"' + $sAttr + '/>' }
  if ($isNum -and ($val -match '^-?\d+(\.\d+)?$')) { return '<c r="' + $ref + '"' + $sAttr + '><v>' + $val + '</v></c>' }
  return '<c r="' + $ref + '"' + $sAttr + ' t="inlineStr"><is><t xml:space="preserve">' + (Escape-Xml $val) + '</t></is></c>'
}
function New-SheetXml {
  param($表头, $行集, [int[]]$数字列, [int[]]$列宽, [string]$冻结)
  $sb = New-Object System.Text.StringBuilder
  [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
  [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
  if ($冻结) {
    [void]$sb.Append('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>')
  }
  if ($列宽.Count -gt 0) {
    [void]$sb.Append('<cols>')
    for ($i = 0; $i -lt $列宽.Count; $i++) {
      [void]$sb.Append('<col min="' + ($i + 1) + '" max="' + ($i + 1) + '" width="' + $列宽[$i] + '" customWidth="1"/>')
    }
    [void]$sb.Append('</cols>')
  }
  [void]$sb.Append('<sheetData>')
  $colLetters = @('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P')
  $r = 1
  [void]$sb.Append('<row r="1">')
  for ($i = 0; $i -lt $表头.Count; $i++) { [void]$sb.Append((New-CellXml -ref ($colLetters[$i] + '1') -val ([string]$表头[$i]) -isNum $false -style '1')) }
  [void]$sb.Append('</row>')
  foreach ($row in $行集) {
    $r++
    [void]$sb.Append('<row r="' + $r + '">')
    for ($i = 0; $i -lt $row.Count; $i++) {
      $num = ($数字列 -contains ($i + 1))
      [void]$sb.Append((New-CellXml -ref ($colLetters[$i] + $r) -val ([string]$row[$i]) -isNum $num -style ''))
    }
    [void]$sb.Append('</row>')
  }
  [void]$sb.Append('</sheetData></worksheet>')
  return $sb.ToString()
}
function Write-XlsxWorkbook {
  param([string]$路径, $表1, $表2)
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  if (Test-Path -LiteralPath $路径) { Remove-Item -LiteralPath $路径 -Force }
  $fs = [System.IO.File]::Open($路径, [System.IO.FileMode]::Create)
  $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
  $utf8 = New-Object System.Text.UTF8Encoding($false)
  $write = {
    param($name, $content)
    $e = $zip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
    $st = $e.Open()
    $sw = New-Object System.IO.StreamWriter($st, $utf8)
    try { $sw.Write($content) } finally { $sw.Dispose() }
  }
  & $write '[Content_Types].xml' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'
  & $write '_rels/.rels' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
  & $write 'xl/workbook.xml' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="工作内容" sheetId="1" r:id="rId1"/><sheet name="说明" sheetId="2" r:id="rId2"/></sheets></workbook>'
  & $write 'xl/_rels/workbook.xml.rels' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
  & $write 'xl/styles.xml' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="宋体"/></font><font><b/><sz val="11"/><name val="宋体"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
  & $write 'xl/worksheets/sheet1.xml' (New-SheetXml -表头 $表1.表头 -行集 $表1.行集 -数字列 $表1.数字列 -列宽 $表1.列宽 -冻结 '1')
  & $write 'xl/worksheets/sheet2.xml' (New-SheetXml -表头 $表2.表头 -行集 $表2.行集 -数字列 $表2.数字列 -列宽 $表2.列宽 -冻结 '')
  $zip.Dispose()
  $fs.Dispose()
}

$head1 = @('日期', '星期', '天气', '序号', '工作内容', '人数', '标记', '监理意见', '来源', '备注')
$rows1 = New-Object System.Collections.ArrayList
foreach ($it in $items) {
  [void]$rows1.Add(@($it.日期, $it.星期, $it.天气, $it.序号, $it.工作内容, $it.人数, $it.标记, $it.监理意见, $it.来源, $it.备注))
}
$sheet1 = @{ 表头 = $head1; 行集 = $rows1; 数字列 = @(4, 6); 列宽 = @(12, 8, 26, 6, 42, 6, 10, 30, 16, 24) }

$info = New-Object System.Collections.ArrayList
[void]$info.Add(@('生成时间', (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), '', ''))
[void]$info.Add(@('资料文件', $资料文件, '', ''))
[void]$info.Add(@('识别方式', '自动扫描工作表 + 表头/层级识别（不依赖固定单元格）', '', ''))
[void]$info.Add(@('工作表', ($sheetNames -join '、'), '', ''))
[void]$info.Add(@('日期单元格', [string]$dateCellCount, '', ''))
[void]$info.Add(@('区块数', [string]$regionCount, '', ''))
[void]$info.Add(@('记录范围', $d1.ToString('yyyy-MM-dd') + ' ~ ' + $d2.ToString('yyyy-MM-dd'), '', ''))
[void]$info.Add(@('日历天数', [string]$allDays.Count, '', ''))
[void]$info.Add(@('实际生成天数', [string]$recordedDays.Count, '', ''))
[void]$info.Add(@('空白天数', [string]$skippedDays, '', ''))
[void]$info.Add(@('天气停工天数', [string]$weatherStopDays, '', ''))
[void]$info.Add(@('天气来源', ($天气来源 + $(if ($wxError) { '（失败：' + $wxError + '）' } elseif ($wxMeta) { '（命中 ' + $wxMap.Count + ' 天）' } else { '' })), '', ''))
[void]$info.Add(@('节点总数', [string]$nodes.Count, '', ''))
[void]$info.Add(@('报验日数', [string]$nodeDates.Count, '', ''))
[void]$info.Add(@('每天最多条数', [string]$每天最多条数, '', ''))
[void]$info.Add(@('同一工序上限', ($同一工序上限.ToString() + ' 天（超长工序不再改名「（续）」，名称与日期原样连续，仅在说明页提示核对；多楼层同日期合并的不分层工序降人数天数放宽 2 倍）'), '', ''))
[void]$info.Add(@('降人数规则', ('同一工序连续超 ' + $降人数天数 + ' 天，人数在 ' + $降后人数 + ' 人左右随机（' + [Math]::Max(1, $降后人数 - 1) + '～' + ($降后人数 + 1) + ' 人）'), '', ''))
[void]$info.Add(@('完成前置施工', ('每个「XX完成」的前一天必须有该工序的「XX施工」，缺失自动补填；前一天排版放不下时往前挪（最多 7 天），本次补填 ' + $preFill + ' 条、前挪 ' + $preShifted + ' 条。混凝土浇筑、现浇结构只有一天，不前推'), '', ''))
[void]$info.Add(@('', '', '', ''))
[void]$info.Add(@('需人工核对', '', '', ''))
$cntChk = $notes.Count + $dateNotes.Count + $parseNotes.Count + $runNotes.Count + $preNotes.Count
if ($cntChk -eq 0) { [void]$info.Add(@('（无）', '', '', '')) }
foreach ($t in $parseNotes) { [void]$info.Add(@('解析提示', $t, '', '')) }
foreach ($t in $dateNotes) { [void]$info.Add(@('同项多日期', $t, '', '')) }
foreach ($t in $notes) { [void]$info.Add(@('条数超限', $t, '', '')) }
foreach ($t in $preNotes) { [void]$info.Add(@('前置施工', $t, '', '')) }
foreach ($t in $runNotes) { [void]$info.Add(@('工序超长', $t, '', '')) }
[void]$info.Add(@('', '', '', ''))
[void]$info.Add(@('生成规则', '报验日按资料节点记录；每个「XX完成」的前一天必须有该工序的施工记录，缺失自动补「XX施工」（混凝土浇筑、现浇结构只有一天，不前推）；混凝土浇筑当天先记「XX钢筋及模板验收」再记浇筑；空档日按前后节点推断：浇筑后第 1 天养护（楼层另加放线），拆模前养护，下一节点为浇筑时做钢筋及模板安装，验槽前做基槽清理；重要验收只当天记录，不生成准备。垫层为素混凝土，不记钢筋及模板、也不生成养护。', '', ''))
[void]$info.Add(@('天气规则', '第一步即获取天气；基础/主体施工期间全天雨/雪且当天无报验，记为「未施工」。', '', ''))
if ($gapNotes.Count -eq 0) { [void]$info.Add(@('（无）', '', '', '')) }
foreach ($t in $gapNotes) { [void]$info.Add(@('空白说明', $t, '', '')) }
[void]$info.Add(@('', '', '', ''))
[void]$info.Add(@('使用说明', '1) 本表为初稿，请逐行核对「工作内容」，可直接修改文字、删除不需要的行、复制行补充内容。', '', ''))
[void]$info.Add(@('', '2) 标记列：报验 = 该日为资料中的报验/验收节点；施工中 = 进行中的工作；天气停工 = 全天雨雪。', '', ''))
[void]$info.Add(@('', '3) 天气列来自 2345 历史天气，可自行修改；人数列为建议值，可自行调整。', '', ''))
[void]$info.Add(@('', '4) 若某天不需要记录，删除该天全部行即可（第二步将不生成该天）。', '', ''))
[void]$info.Add(@('', '5) 来源列是节点在资料表中的单元格，便于回查。', '', ''))
[void]$info.Add(@('', '6) 核对完成后保存本文件，再运行「第二步_生成日志」。', '', ''))
$sheet2 = @{ 表头 = @('项目', '内容', '', ''); 行集 = $info; 数字列 = @(); 列宽 = @(16, 100, 10, 10) }

Write-XlsxWorkbook -路径 $输出 -表1 $sheet1 -表2 $sheet2
Write-Output ('[工作内容] 已导出：' + $输出)
Write-Output ('[工作内容] 共 ' + $items.Count + ' 条，覆盖 ' + $recordedDays.Count + ' 天（日历 ' + $allDays.Count + ' 天，空白 ' + $skippedDays + ' 天，天气停工 ' + $weatherStopDays + ' 天）；需人工核对 ' + $cntChk + ' 项')
foreach ($t in $parseNotes) { Write-Output ('   [提示] ' + $t) }
foreach ($t in $dateNotes) { Write-Output ('   [多日期] ' + $t) }
foreach ($t in $notes) { Write-Output ('   [超限] ' + $t) }
foreach ($t in $preNotes) { Write-Output ('   [前置施工] ' + $t) }
foreach ($t in $runNotes) { Write-Output ('   [工序超长] ' + $t) }
foreach ($t in $gapNotes) { Write-Output ('   [空白] ' + $t) }
