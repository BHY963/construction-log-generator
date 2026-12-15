param(
  [Parameter(Mandatory=$true)][string]$数据,      # 天数数据.json
  [Parameter(Mandatory=$true)][string]$模板,      # 空白模板 .doc
  [Parameter(Mandatory=$true)][string]$输出,      # 成品路径
  [string]$工程名称 = '',
  [string]$建设单位 = '',
  [string]$施工单位 = '',
  [string]$封面日期 = '',                          # 留空则取数据起止日期
  [string]$标题 = '施 工 日 记',
  [string]$临时目录 = ''
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$sw = [System.Diagnostics.Stopwatch]::StartNew()

function Replace-Once($rng, $find, $repl) {
  $f = $rng.Find
  $f.ClearFormatting(); $f.Replacement.ClearFormatting()
  $f.Text = $find; $f.Replacement.Text = $repl
  $f.Forward = $true; $f.Wrap = 0
  return $f.Execute($find, $false, $false, $false, $false, $false, $true, 0, $false, $repl, 1)
}
function FontSig($rng) { $ft = $rng.Font; return ('' + $ft.NameFarEast + '|' + $ft.Name + '|' + $ft.Size + '|' + $ft.Bold) }
function Disable-AutoFormat($word) {
  # 关闭自动套用格式：否则纯数字内容（如 10）会被 Word 当成编号改写为 1
  try { $word.Options.AutoFormatAsYouTypeReplaceLists = $false } catch {}
  try { $word.Options.AutoFormatAsYouTypeApplyNumberedLists = $false } catch {}
  try { $word.Options.AutoFormatAsYouTypeApplyBulletedLists = $false } catch {}
  try { $word.Options.AutoFormatAsYouTypeReplaceQuotes = $false } catch {}
  try { $word.Options.AutoFormatAsYouTypeReplaceHyphens = $false } catch {}
}
function CleanText($s) { if ($null -eq $s) { return '' }; return ($s -replace "[\r\a\x0b\f]", '') }
function ZhFormat($iso) {
  $d = [datetime]::ParseExact($iso, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
  return ('{0}年{1}月{2}日' -f $d.Year, $d.Month, $d.Day)
}

# ------------------------------------------------------------ 表格自动调整
# 模板结构（实测）：R1-2 天气、R3 今日施工活动情况、R4 表头、R5..R11 内容区 7 行
# （行高 28.35、AtLeast）、R12 主要事项标题、R13 主要事项内容（行高 225.95）、R14-16 记录人
$内容基准行数 = 7      # 模板内容区基准行数（第 5..11 行），默认按模板保留 7 行
$内容行最少行数 = 5    # 跨页压缩时删空行的下限：内容区总量不得低于 5 行
$内容行高基准 = 28.35
$事项行高基准 = 225.95
$内容行硬上限 = 14     # 一页能容纳的内容行极限，超出截断并警告

# 动态行号：内容区默认保留模板 7 行（条数少不删行），主要事项内容行 = 6 + 内容区总行数
function Get-NotesRow([int]$m) { return (6 + [Math]::Max($m, $内容基准行数)) }

# 核对端定位主要事项内容行：内容区行数可能被跨页压缩删减（下限 5 行），公式不可靠，
# 改为向下扫描「主要事项」标题行（标题恒在内容行之前，首个命中即标题），内容行 = 标题行 + 1
function Find-NotesRow($tbl) {
  for ($r = 5; $r -le 30; $r++) {
    try {
      $t = (CleanText $tbl.Cell($r, 1).Range.Text)
      if ($t -match '主\s*要\s*事\s*项' -and $t.Length -le 15) { return ($r + 1) }
    } catch {}
  }
  return 0
}

# 自动调整①：条数超过 7 时按需加行（保留模板格式：行高/边框/字体随相邻行继承）。
# 条数不足 7 不删行：默认按模板保留 7 行；仅当跨页压缩时才允许删空行（见 Compress-OverflowPage）。
# 注意：合并表格中 Rows.Item 对合并行抛 0x800A1767，且静默失败会造成行号错位，
# 所以一律经 Cell(r,1).Range 取行对象操作，并在末尾做结构验证（不允许静默失败）。
function Resize-ContentRows($word, $tbl, [int]$m) {
  if ($m -gt $内容基准行数) {
    for ($a = 0; $a -lt ($m - $内容基准行数); $a++) {
      $added = $false
      try {
        $tbl.Cell(11 + $a, 1).Range.Select() | Out-Null
        $word.Selection.InsertRowsBelow(1)
        $added = $true
      } catch {}
      if (-not $added) {
        try { $tbl.Cell(11 + $a, 1).Range.Rows.Item(1).Range.Rows.Add() | Out-Null; $added = $true } catch {}
      }
      if (-not $added) { throw ('工作内容区加行失败（第 ' + ($a + 1) + ' 行）') }
    }
  }
  # 结构验证：内容区之后一行必须是「主要事项」标题行，否则说明加行未生效
  $titleRow = 5 + [Math]::Max($m, $内容基准行数)
  try {
    $t = $tbl.Cell($titleRow, 1).Range.Text
    if ($t -notmatch '事\s*项') { throw '' }
  } catch { throw ('工作内容区行数调整失败：第' + $titleRow + '行不是主要事项标题（增删行未生效）') }
}

# 自动调整②：工作内容列加宽（从「完成任务情况」列借宽，长内容少换行）+
# 主要事项行高保持模板基准（条数少不再借内容区释放空间），且不小于 notes 文本所需高度
function Set-AutoLayout($tbl, [int]$m, [string]$notes) {
  $keep = [Math]::Max($m, $内容基准行数)
  try {
    $w3 = $tbl.Cell(4, 3).Width
    if ($w3 -lt 135) {
      $delta = [Math]::Min(30, $tbl.Cell(4, 4).Width - 50)
      if ($delta -gt 0) {
        for ($r = 4; $r -le (4 + $keep); $r++) {
          try { $tbl.Cell($r, 3).Width = [single]($tbl.Cell($r, 3).Width + $delta) } catch {}
          try { $tbl.Cell($r, 4).Width = [single]($tbl.Cell($r, 4).Width - $delta) } catch {}
        }
      }
    }
  } catch {}
  $h = $事项行高基准
  if ($notes) {
    $need = ([regex]::Matches($notes, "`r")).Count + 1
    $need = $need * 16 + 10
    if ($h -lt $need) { $h = $need }
  }
  if ($h -lt 60) { $h = 60 }
  try {
    # 合并行不能走 Rows.Item（0x800A1767），经单元格 Range 取行对象；COM 数值属性须 [single]
    $row = $tbl.Cell((Get-NotesRow $m), 1).Range.Rows.Item(1)
    $row.HeightRule = 1      # wdRowHeightAtLeast：内容更多时仍允许自动增高
    $row.Height = [single]$h
  } catch {}
}

# 自动调整③：页适配兜底——某页表格跨页时四级压缩（仅此场景允许删行）：
# ① 优先压主要事项行高至 notes 所需下限；② 删内容区空行腾空间（只删无内容行，
#    总量不低于 5 行且不少于内容条数，保证内容完整）；③ 内容区+notes 行距改固定 13pt、
#    行高下限 22；④ 最后手段：内容区+notes 字号 12→10.5、行距 11pt。每级后 Repaginate 复查。
function Compress-OverflowPage($doc, $tbl, [int]$m, [int]$notesRow, $warn, [int]$k) {
  $keep = [Math]::Max($m, $内容基准行数)
  function Test-OnePage($doc, $tbl) {
    $doc.Repaginate()
    $p1 = $doc.Range($tbl.Range.Start, $tbl.Range.Start).Information(3)
    $p2 = $doc.Range($tbl.Range.End - 1, $tbl.Range.End - 1).Information(3)
    return ($p1 -eq $p2)
  }
  $needLines = 1
  try {
    $txt = $tbl.Cell($notesRow, 1).Range.Text
    $needLines = ([regex]::Matches($txt, "`r")).Count + 1
  } catch {}
  # 第一级：压主要事项行高（优先调整主要事项；按 15pt/行 + 6 估算下限）
  $minNotes = $needLines * 15 + 6
  if ($minNotes -lt 60) { $minNotes = 60 }
  for ($try = 1; $try -le 10; $try++) {
    try { $row = $tbl.Cell($notesRow, 1).Range.Rows.Item(1) } catch { break }
    $cur = $row.Height
    $next = $cur - 15
    if ($next -lt $minNotes) { $next = $minNotes }
    if ($next -ge $cur) { break }
    $row.Height = [single]$next
    if (Test-OnePage $doc $tbl) { return }
  }
  # 第二级：删空行腾空间——只删无内容行（人数列/内容列均空），从底部往上删；
  # 内容区总量下限 = max(5, 内容条数)，有内容的行一律不删，内容零丢失
  $deleted = 0
  for ($r = (4 + $keep); $r -ge 5; $r--) {
    if (($keep - $deleted) -le [Math]::Max($内容行最少行数, $m)) { break }
    $c2 = ''; $c3 = ''
    try { $c2 = ($tbl.Cell($r, 2).Range.Text -replace "[\r\a\x0b\f]", '').Trim() } catch {}
    try { $c3 = ($tbl.Cell($r, 3).Range.Text -replace "[\r\a\x0b\f]", '').Trim() } catch {}
    if ($c2 -or $c3) { continue }
    $ok = $false
    try { $tbl.Cell($r, 1).Range.Rows.Item(1).Delete(); $ok = $true } catch {}
    if (-not $ok) {
      try { $tbl.Cell($r, 1).Range.Select() | Out-Null; $doc.Application.Selection.Rows.Delete() | Out-Null; $ok = $true } catch {}
    }
    if ($ok) { $deleted++; $notesRow-- }
  }
  $rowsNow = $keep - $deleted
  if ($deleted -gt 0) {
    if (Test-OnePage $doc $tbl) { [void]$warn.Add('第' + $k + '页内容较多，已删除 ' + $deleted + ' 个空行适配一页'); return }
  }
  # 第三级：行距压缩（内容区各行 + notes 行，固定行距 13pt、行高下限 22）
  # 行高一律经 Cell(r,1).Range.Rows 取行对象（合并表上 Rows.Item 静默失效）
  for ($r = 5; $r -le (4 + $rowsNow); $r++) {
    try {
      $rng = $tbl.Cell($r, 3).Range
      $rng.ParagraphFormat.LineSpacingRule = 4      # wdLineSpaceExactly
      $rng.ParagraphFormat.LineSpacing = [single]13
      $row2 = $tbl.Cell($r, 1).Range.Rows.Item(1)
      $row2.HeightRule = 1
      $row2.Height = [single]22
    } catch {}
  }
  try {
    $rng = $tbl.Cell($notesRow, 1).Range
    $rng.ParagraphFormat.LineSpacingRule = 4
    $rng.ParagraphFormat.LineSpacing = [single]13
    $row = $tbl.Cell($notesRow, 1).Range.Rows.Item(1)
    $h = $needLines * 13 + 6
    if ($h -lt 50) { $h = 50 }
    $row.Height = [single]$h
  } catch {}
  if (Test-OnePage $doc $tbl) { [void]$warn.Add('第' + $k + '页内容较多，已压缩行距适配一页'); return }
  # 第四级：字号压缩（内容区 + notes → 10.5pt，行距 11pt），并压标题/记录人行高
  for ($r = 5; $r -le (4 + $rowsNow); $r++) {
    try {
      $rng = $tbl.Cell($r, 3).Range
      $rng.Font.Size = [single]10.5
      $rng.ParagraphFormat.LineSpacingRule = 4
      $rng.ParagraphFormat.LineSpacing = [single]11
      $tbl.Cell($r, 1).Range.Rows.Item(1).Height = [single]19
    } catch {}
  }
  try {
    $rng = $tbl.Cell($notesRow, 1).Range
    $rng.Font.Size = [single]10.5
    $rng.ParagraphFormat.LineSpacingRule = 4
    $rng.ParagraphFormat.LineSpacing = [single]11
    $row = $tbl.Cell($notesRow, 1).Range.Rows.Item(1)
    $h = $needLines * 11 + 6
    if ($h -lt 45) { $h = 45 }
    $row.Height = [single]$h
  } catch {}
  # 压格式行：今日施工活动情况标题、表头、主要事项标题、记录人 3 行（行高 ×0.75，无内容损失）
  foreach ($r in @(3, 4, ($notesRow - 1), ($notesRow + 1), ($notesRow + 2), ($notesRow + 3))) {
    try {
      $row3 = $tbl.Cell($r, 1).Range.Rows.Item(1)
      $row3.Height = [single]($row3.Height * 0.75)
    } catch {}
  }
  if (Test-OnePage $doc $tbl) { [void]$warn.Add('第' + $k + '页内容过多，已缩小字号至 10.5 适配一页'); return }
  [void]$warn.Add('第' + $k + '页自适应后仍跨页，请精简当天内容')
}
# 页数实测：本次会话刚改完的文档，ComputeStatistics/Information 会把文末空段落算进下一页
# （实测同一文件会话内 33 页、落盘重开后 32 页；表格位置在两处都正确），
# 用户打开看到的是重开后的分页，所以页数一律以「保存后另一实例重开」的实测值为准。
function Get-SettledPageCount($file) {
  $probe = Join-Path $临时目录 ('页数实测_' + $PID + '.doc')
  Copy-Item -LiteralPath $file -Destination $probe -Force
  $w2 = New-Object -ComObject Word.Application
  try {
    $w2.Visible = $false; $w2.DisplayAlerts = 0; $w2.ScreenUpdating = $false
    Disable-AutoFormat $w2
    $d2 = $w2.Documents.Open($probe, $false, $true)
    try { $d2.Repaginate(); return [int]$d2.ComputeStatistics(2) }
    finally { $d2.Close(0) }
  } finally {
    try { $w2.Quit() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($w2) } catch {}
    foreach ($lf in @(Get-ChildItem -LiteralPath $临时目录 -Filter '~$页数实测*' -ErrorAction SilentlyContinue)) { try { Remove-Item -LiteralPath $lf.FullName -Force } catch {} }
    try { Remove-Item -LiteralPath $probe -Force } catch {}
  }
}

# 封面与记录页的分界：封面之后的第一个分页符所在段落的起点（每次调用都重新计算）
function Get-CoverEnd($doc) {
  $firstTableStart = $doc.Tables.Item(1).Range.Start
  foreach ($p in $doc.Paragraphs) {
    if ($p.Range.Start -ge $firstTableStart) { break }
    if ($p.Range.Text.IndexOf([char]12) -ge 0) { return $p.Range.Start }
  }
  return $firstTableStart
}

# ---------------------------------------------------------------- 读数据
$data = Get-Content -LiteralPath $数据 -Raw -Encoding UTF8 | ConvertFrom-Json
$days = @($data.rj)
$N = $days.Count
if ($N -lt 1) { throw '数据文件中没有施工日记条目' }
Write-Output ('[施工日记] 天数 = ' + $N)

if (-not $临时目录) { $临时目录 = Split-Path -Parent $输出 }
if (-not (Test-Path -LiteralPath $临时目录)) { New-Item -ItemType Directory -Force -Path $临时目录 | Out-Null }
if (-not (Test-Path -LiteralPath (Split-Path -Parent $输出))) { New-Item -ItemType Directory -Force -Path (Split-Path -Parent $输出) | Out-Null }
$work = Join-Path $临时目录 '施工日记_生成中.doc'
try { Copy-Item -LiteralPath $模板 -Destination $work -Force }
catch {
  # 上一次异常退出可能留下被 Word/WPS 锁住的临时文件，换一个名字继续
  $work = Join-Path $临时目录 ('施工日记_生成中_' + $PID + '.doc')
  try { Copy-Item -LiteralPath $模板 -Destination $work -Force }
  catch { throw ('无法复制模板（模板可能正被 Word/WPS 占用）：' + $_.Exception.Message) }
}

if (-not $封面日期) {
  $封面日期 = (ZhFormat ([string]$data.meta.开始)) + '  至  ' + (ZhFormat ([string]$data.meta.结束))
}

$warn = New-Object System.Collections.Generic.List[string]
$fail = New-Object System.Collections.Generic.List[string]

$word = New-Object -ComObject Word.Application
$word.Visible = $false; $word.DisplayAlerts = 0; $word.ScreenUpdating = $false
Disable-AutoFormat $word
try {
  $doc = $word.Documents.Open($work)

  # ------------------------------------------------------------ 封面文字
  $firstTableStart = $doc.Tables.Item(1).Range.Start
  $coverPairs = @(
    @('施工单位：', $施工单位),
    @('工程名称：', $工程名称),
    @('建设单位：', $建设单位)
  )
  foreach ($pair in $coverPairs) {
    if (-not $pair[1]) { continue }
    $rng = $doc.Range(0, $firstTableStart)
    if (-not (Replace-Once $rng $pair[0] ($pair[0] + $pair[1]))) { [void]$warn.Add('封面未找到标签 ' + $pair[0]) }
  }

  $periodDone = $false
  foreach ($p in $doc.Paragraphs) {
    if ($p.Range.Start -ge $firstTableStart) { break }
    $t = $p.Range.Text
    $m = [regex]::Match($t, '年\s+月\s+日\s+至\s+年\s+月\s+日')
    if ($m.Success) {
      $abs = $p.Range.Start + $m.Index
      $doc.Range($abs, $abs + $m.Length).Text = $封面日期
      $periodDone = $true
      break
    }
  }
  if (-not $periodDone) { [void]$warn.Add('封面日期行未找到') }

  # 封面字体：宋体 15，整行加粗（与上一版一致）；此时才重新计算封面边界
  $coverEnd = Get-CoverEnd $doc
  for ($i = 1; $i -le $doc.Paragraphs.Count; $i++) {
    $p = $doc.Paragraphs.Item($i)
    if ($p.Range.Start -ge $coverEnd) { break }
    $t = $p.Range.Text
    if ($t -match '：' -or $t -match '年\s+月\s+日') {
      $ft = $p.Range.Font
      $ft.NameFarEast = '宋体'; $ft.Name = '宋体'; $ft.Size = 15; $ft.Bold = -1
    }
  }
  Write-Output ('[施工日记] 封面：[' + (CleanText $doc.Range(0, $coverEnd).Text) + ']')

  # ------------------------------------------------------------ 每页单元
  $rng = $doc.Range($coverEnd, $doc.Content.End)
  $rng.Find.ClearFormatting(); $rng.Find.Text = $标题
  if ($rng.Find.Execute()) {
    $startFixed = $rng.Paragraphs.Item(1).Range.Start
  } else {
    $startFixed = -1
    foreach ($p in $doc.Paragraphs) {
      if ($p.Range.Start -ge $coverEnd -and $p.Range.Text.IndexOf([char]12) -ge 0) { $startFixed = $p.Range.Start; break }
    }
    if ($startFixed -lt 0) { throw '无法定位第一页记录单元' }
    [void]$warn.Add('未找到页眉标题，改用分页符定位')
  }
  $tplEnd = $doc.Tables.Item(1).Range.End
  Write-Output ('[施工日记] 单元 startFixed=' + $startFixed + ' tplEnd=' + $tplEnd)

  # ------------------------------------------------------------ 复制页
  # 剪贴板只占用一次：整页模板 Copy 一次后循环 Paste（与监理日志.ps1 同一做法）。
  # 旧版每页都 Copy+Paste，几十页反复抢占剪贴板，易与他程序冲突：
  # Copy 抛 HRESULT E_FAIL，或剪贴板内容被覆盖导致 Paste 静默失效（不增表格也不报错）。
  $tpl = $doc.Range($startFixed, $tplEnd)
  $tpl.Copy()
  for ($i = 2; $i -le $N; $i++) {
    $expected = $doc.Tables.Count + 1
    $attempt = 0
    while ($doc.Tables.Count -lt $expected) {
      $attempt++
      if ($attempt -gt 3) { throw ('第 ' + $i + ' 页粘贴失败') }
      if ($attempt -gt 1) {
        # 上次粘贴未生效（剪贴板内容可能被其他程序覆盖）：重新 Copy 再试
        $tpl = $doc.Range($startFixed, $tplEnd)
        $tpl.Copy()
      }
      $endPos = $doc.Content.End - 1
      $doc.Range($endPos, $endPos).Paste()
    }
    if ($doc.Tables.Count -gt $expected) { throw ('第 ' + $i + ' 页粘贴多余（表格数 ' + $doc.Tables.Count + ' > ' + $expected + '）') }
    if (($i % 40) -eq 0) { $doc.UndoClear(); Write-Output ('[施工日记] 已复制 ' + $i + ' 页 t=' + [int]$sw.Elapsed.TotalSeconds + 's') }
  }
  $doc.UndoClear()
  Write-Output ('[施工日记] 表格数 = ' + $doc.Tables.Count)
  if ($doc.Tables.Count -ne $N) { throw ('表格数不符：期望 ' + $N + '，实际 ' + $doc.Tables.Count) }

  # ------------------------------------------------------------ 填天气 + 日期 + 工作内容
  $wxKeys = @(
    @(1, 3, '最高：'), @(1, 4, '风力：'), @(1, 5, '上午：'),
    @(2, 3, '最低：'), @(2, 4, '风向：'), @(2, 5, '下午：')
  )
  $contentCells = New-Object System.Collections.ArrayList
  for ($k = 1; $k -le $N; $k++) {
    $day = $days[$k - 1]
    $tbl = $doc.Tables.Item($k)
    $tblStart = $tbl.Range.Start
    $items = @($day.contents)
    $countsArr = @($day.counts)
    $m = $items.Count
    if ($m -gt $内容行硬上限) {
      [void]$warn.Add('第' + $k + '页工作内容 ' + $m + ' 条，超出一页容量 ' + $内容行硬上限 + ' 行，超出部分未写入')
      $items = $items[0..($内容行硬上限 - 1)]
      $m = $items.Count
    }

    # 自动调整①：工作内容区行数按条数增删（先调结构，行号稳定后再写内容）
    Resize-ContentRows $word $tbl $m
    $notesRow = Get-NotesRow $m

    # 日期行（右对齐，可见宽度 64 字符，整体回填避免折行）
    $dpara = $doc.Range($tblStart - 1, $tblStart).Paragraphs.Item(1)
    if ($dpara.Range.Text -notmatch '年\s+月\s+日') {
      [void]$warn.Add('日期行异常 @第' + $k + '页')
    } else {
      $rvis = $doc.Range($dpara.Range.Start, $dpara.Range.End - 1)
      $zh = [string]$day.zh
      $pad = 64 - $zh.Length
      if ($pad -lt 1) { $pad = 1 }
      $rvis.Text = (' ' * $pad) + $zh
    }

    # 天气六格
    $vals = @([string]$day.hi, [string]$day.wind, [string]$day.am, [string]$day.lo, [string]$day.dir, [string]$day.pm)
    for ($i = 0; $i -lt 6; $i++) {
      $val = $vals[$i]
      if (-not $val) { continue }
      $row = $wxKeys[$i][0]; $col = $wxKeys[$i][1]; $label = $wxKeys[$i][2]
      try { $cell = $tbl.Cell($row, $col) }
      catch { [void]$fail.Add('缺单元格(' + $row + ',' + $col + ')@第' + $k + '页'); continue }
      if (-not (Replace-Once $cell.Range $label $val)) { [void]$warn.Add('天气未替换(' + $row + ',' + $col + ')@第' + $k + '页') }
    }

    # 工作内容（第 5 行起：第2列人数、第3列内容；行数已按条数适配）
    for ($i = 0; $i -lt $items.Count; $i++) {
      $row = 5 + $i
      try { $cellC = $tbl.Cell($row, 3) } catch { [void]$fail.Add('缺内容格(' + $row + ',3)@第' + $k + '页'); continue }
      $cellC.Range.Text = [string]$items[$i]
      [void]$contentCells.Add(@($k, $row, 3))
      $cv = ''
      if ($i -lt $countsArr.Count) { $cv = [string]$countsArr[$i] }
      try { $cellB = $tbl.Cell($row, 2) } catch { [void]$fail.Add('缺人数据格(' + $row + ',2)@第' + $k + '页'); continue }
      if ($cv) { $cellB.Range.Text = $cv; [void]$contentCells.Add(@($k, $row, 2)) }
    }
    # 主要事项记录（notes，动态行号）
    $notes = [string]$day.notes
    if ($notes) {
      try { $tbl.Cell($notesRow, 1).Range.Text = $notes; [void]$contentCells.Add(@($k, $notesRow, 1)) }
      catch { [void]$fail.Add('缺主要事项格(' + $notesRow + ',1)@第' + $k + '页') }
    }

    # 自动调整②：列宽适配 + 主要事项行高
    Set-AutoLayout $tbl $m $notes

    if (($k % 40) -eq 0) { Write-Output ('[施工日记] 已填 ' + $k + ' 页 t=' + [int]$sw.Elapsed.TotalSeconds + 's') }
  }
  Write-Output ('[施工日记] 填写完成，警告 ' + $warn.Count + '，失败 ' + $fail.Count)

  # ------------------------------------------------------------ 字体归一（在页适配压缩之前：压缩允许个别页缩字号，归一不再覆盖）
  $fixed = 0
  for ($k = 1; $k -le $N; $k++) {
    $tbl = $doc.Tables.Item($k)
    foreach ($pair in $wxKeys) {
      try { $cell = $tbl.Cell($pair[0], $pair[1]) } catch { continue }
      if ((FontSig $cell.Range) -ne '宋体|宋体|12|0') {
        $ft = $cell.Range.Font
        $ft.NameFarEast = '宋体'; $ft.Name = '宋体'; $ft.Size = 12; $ft.Bold = 0
        $fixed++
      }
    }
  }
  # 工作内容格字体归一
  foreach ($cc in $contentCells) {
    try { $cell = $doc.Tables.Item($cc[0]).Cell($cc[1], $cc[2]) } catch { continue }
    if ((FontSig $cell.Range) -ne '宋体|宋体|12|0') {
      $ft = $cell.Range.Font
      $ft.NameFarEast = '宋体'; $ft.Name = '宋体'; $ft.Size = 12; $ft.Bold = 0
      $fixed++
    }
  }
  Write-Output ('[施工日记] 字体归一 ' + $fixed + ' 格')

  # ------------------------------------------------------------ 自动调整③：页适配兜底（跨页压缩）
  $doc.Repaginate()
  $压缩页数 = 0
  for ($k = 1; $k -le $N; $k++) {
    $tbl = $doc.Tables.Item($k)
    $m = @($days[$k - 1].contents).Count
    if ($m -gt $内容行硬上限) { $m = $内容行硬上限 }
    $p1 = $doc.Range($tbl.Range.Start, $tbl.Range.Start).Information(3)
    $p2 = $doc.Range($tbl.Range.End - 1, $tbl.Range.End - 1).Information(3)
    if ($p1 -ne $p2) {
      $压缩页数++
      try { Compress-OverflowPage $doc $tbl $m (Get-NotesRow $m) $warn $k }
      catch { [void]$warn.Add('第' + $k + '页页适配压缩异常：' + $_.Exception.Message) }
    }
  }
  Write-Output ('[施工日记] 表格自动调整完成（增删行/行高/列宽，跨页压缩 ' + $压缩页数 + ' 页）')

  # ------------------------------------------------------------ 净尾：压缩文末空段，避免多出一页
  $tailPara = $doc.Paragraphs.Item($doc.Paragraphs.Count)
  $tailText = $tailPara.Range.Text -replace "[\r\a\x0b\f]", ''
  if (-not $tailText.Trim()) {
    $tf = $tailPara.Range.Font
    $tf.NameFarEast = '宋体'; $tf.Name = '宋体'; $tf.Size = 1; $tf.Bold = 0
    $tailPara.Format.SpaceBefore = 0
    $tailPara.Format.SpaceAfter = 0
    $tailPara.Format.LineSpacingRule = 4      # wdLineSpaceExactly
    $tailPara.Format.LineSpacing = 1
  }

  # ------------------------------------------------------------ 逐页核对
  $badWx = 0; $badDate = 0; $badContent = 0
  for ($k = 1; $k -le $N; $k++) {
    $day = $days[$k - 1]
    $tbl = $doc.Tables.Item($k)
    $vals = @([string]$day.hi, [string]$day.wind, [string]$day.am, [string]$day.lo, [string]$day.dir, [string]$day.pm)
    for ($i = 0; $i -lt 6; $i++) {
      $val = $vals[$i]
      if (-not $val) { continue }
      try { $got = CleanText $tbl.Cell($wxKeys[$i][0], $wxKeys[$i][1]).Range.Text }
      catch { $badWx++; continue }
      if ($got -ne $val) {
        $badWx++
        if ($badWx -le 5) { [void]$warn.Add('核对不符@第' + $k + '页 ' + $wxKeys[$i][2] + ' 期望[' + $val + '] 实际[' + $got + ']') }
      }
    }
    # 工作内容核对（与写入端同样按硬上限截断）
    $items = @($day.contents)
    if ($items.Count -gt $内容行硬上限) { $items = $items[0..($内容行硬上限 - 1)] }
    $countsArr = @($day.counts)
    for ($i = 0; $i -lt $items.Count; $i++) {
      $row = 5 + $i
      $gotC = ''
      try { $gotC = CleanText $tbl.Cell($row, 3).Range.Text } catch {}
      if ($gotC -ne ([string]$items[$i])) { $badContent++; if ($badContent -le 5) { [void]$warn.Add('内容不符@第' + $k + '页 行' + $row + ' 期望[' + $items[$i] + '] 实际[' + $gotC + ']') } }
      if ($i -lt $countsArr.Count -and ([string]$countsArr[$i])) {
        $gotN = ''
        try { $gotN = CleanText $tbl.Cell($row, 2).Range.Text } catch {}
        if ($gotN -ne ([string]$countsArr[$i])) { $badContent++; if ($badContent -le 5) { [void]$warn.Add('人数不符@第' + $k + '页 行' + $row + ' 期望[' + $countsArr[$i] + '] 实际[' + $gotN + ']') } }
      }
    }
    $notes = [string]$day.notes
    if ($notes -and $notes -ne '1、未施工') {
      # 跨页压缩可能删过空行，行号以扫描「主要事项」标题为准（扫描失败再按公式兜底）
      $notesRow = Find-NotesRow $tbl
      if ($notesRow -eq 0) { $notesRow = Get-NotesRow $items.Count }
      try { $gotN = CleanText $tbl.Cell($notesRow, 1).Range.Text }
      catch { $badContent++ }
      $wantN = $notes -replace "`r", ''
      if ($gotN -ne $wantN) {
        $badContent++
        if ($badContent -le 5) { [void]$warn.Add('主要事项不符@第' + $k + '页 期望[' + $wantN + '] 实际[' + $gotN + ']') }
      }
    }
    $tblStart = $tbl.Range.Start
    $dpara = $doc.Range($tblStart - 1, $tblStart).Paragraphs.Item(1)
    $dtxt = CleanText $dpara.Range.Text
    if ($dtxt.Trim() -ne ([string]$day.zh)) {
      $badDate++
      if ($badDate -le 5) { [void]$warn.Add('日期不符@第' + $k + '页 [' + $dtxt.Trim() + ']') }
    }
  }
  Write-Output ('[施工日记] 核对：天气不符 ' + $badWx + ' 处，日期不符 ' + $badDate + ' 处，内容不符 ' + $badContent + ' 处')
  if ($badWx -gt 0 -or $badDate -gt 0 -or $badContent -gt 0) { [void]$fail.Add('逐页核对未通过') }

  $doc.Repaginate()
  $pagesInSession = $doc.ComputeStatistics(2)
  $doc.Save()
  $pages = Get-SettledPageCount $work
  $extra = ''
  if ($pagesInSession -ne $pages) { $extra = '（会话内预览 ' + $pagesInSession + '，落盘重开实测 ' + $pages + '）' }
  Write-Output ('[施工日记] 页数=' + $pages + ' 表格数=' + $doc.Tables.Count + '（期望 ' + ($N + 1) + ' 页）' + $extra)
  if ($pages -ne ($N + 1)) { [void]$fail.Add('页数不符：期望 ' + ($N + 1) + '，实际 ' + $pages) }
  $doc.Close($false)
  $doc = $null
} finally {
  if ($doc) { try { $doc.Close($false) } catch {} }
  try { $word.Quit() } catch {}
  if ($doc) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {} }
  try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
}
[GC]::Collect(); [GC]::WaitForPendingFinalizers()
# 清掉 Word 残留的 ~$ 锁文件，避免下次复制模板被占用
foreach ($lf in @(Get-ChildItem -LiteralPath $临时目录 -Filter '~$*生成中*' -ErrorAction SilentlyContinue)) {
  try { Remove-Item -LiteralPath $lf.FullName -Force -ErrorAction Stop } catch {}
}

if ($warn.Count -gt 0) { Write-Output '[施工日记][警告]'; foreach ($w in $warn) { Write-Output ('   - ' + $w) } }

if ($fail.Count -eq 0) {
  $copied = $false
  for ($try = 1; $try -le 3; $try++) {
    try { Copy-Item -LiteralPath $work -Destination $输出 -Force; $copied = $true; break }
    catch { Start-Sleep -Seconds 2 }
  }
  if (-not $copied) { throw ('无法写出成品（请先关闭已打开的 ' + $输出 + ' 后重试）') }
  Write-Output ('[施工日记] 已生成 ' + $输出)
} else {
  Write-Output '[施工日记][失败] 未写出成品：'
  foreach ($f in $fail) { Write-Output ('   - ' + $f) }
  exit 1
}
Write-Output ('[施工日记] 用时 ' + [int]$sw.Elapsed.TotalSeconds + ' 秒')
