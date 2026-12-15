param(
  [Parameter(Mandatory=$true)][string]$数据,      # 天数数据.json
  [Parameter(Mandatory=$true)][string]$模板,      # 空白模板 .doc
  [Parameter(Mandatory=$true)][string]$输出,      # 成品路径
  [string]$工程名称 = '',
  [string]$监理单位 = '',
  [string]$封面日期 = '',
  [string]$标题 = 'NO.',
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
$days = @($data.jl)
$N = $days.Count
if ($N -lt 1) { throw '数据文件中没有监理日志条目' }
Write-Output ('[监理日志] 天数 = ' + $N)

if (-not $临时目录) { $临时目录 = Split-Path -Parent $输出 }
if (-not (Test-Path -LiteralPath $临时目录)) { New-Item -ItemType Directory -Force -Path $临时目录 | Out-Null }
if (-not (Test-Path -LiteralPath (Split-Path -Parent $输出))) { New-Item -ItemType Directory -Force -Path (Split-Path -Parent $输出) | Out-Null }
$work = Join-Path $临时目录 '监理日志_生成中.doc'
try { Copy-Item -LiteralPath $模板 -Destination $work -Force }
catch {
  # 上一次异常退出可能留下被 Word/WPS 锁住的临时文件，换一个名字继续
  $work = Join-Path $临时目录 ('监理日志_生成中_' + $PID + '.doc')
  try { Copy-Item -LiteralPath $模板 -Destination $work -Force }
  catch { throw ('无法复制模板（模板可能正被 Word/WPS 占用）：' + $_.Exception.Message) }
}

if (-not $封面日期) {
  $封面日期 = (ZhFormat ([string]$data.meta.开始)) + ' 至 ' + (ZhFormat ([string]$data.meta.结束))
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
    @('工程项目名称：', $工程名称),
    @('监 理 单  位：', $监理单位)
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
      $doc.Range($abs, $abs + $m.Length).Text = $封面日期     # 只替换占位段，保留“日　期：”前缀
      $periodDone = $true
      break
    }
  }
  if (-not $periodDone) { [void]$warn.Add('封面日期行未找到') }

  # 封面字体：宋体 15；标签加粗、值不加粗（与上一版一致）；重新计算封面边界
  $coverEnd = Get-CoverEnd $doc
  for ($i = 1; $i -le $doc.Paragraphs.Count; $i++) {
    $p = $doc.Paragraphs.Item($i)
    if ($p.Range.Start -ge $coverEnd) { break }
    $t = $p.Range.Text
    if ($t -match '工程|单位|日\s+期|至') {
      $ft = $p.Range.Font
      $ft.NameFarEast = '宋体'; $ft.Name = '宋体'; $ft.Size = 15
      $idx = $t.IndexOf('：')
      if ($idx -ge 0) {
        $doc.Range($p.Range.Start, $p.Range.Start + $idx + 1).Font.Bold = -1
        $doc.Range($p.Range.Start + $idx + 1, $p.Range.End - 1).Font.Bold = 0
      } else {
        $p.Range.Font.Bold = -1
      }
    }
  }
  Write-Output ('[监理日志] 封面：[' + (CleanText $doc.Range(0, $coverEnd).Text) + ']')

  # ------------------------------------------------------------ 定位记录单元
  $rng = $doc.Content
  $rng.Find.ClearFormatting(); $rng.Find.Text = $标题
  if (-not $rng.Find.Execute()) { throw ('未找到记录单元标记 ' + $标题) }
  $noStart = $rng.Paragraphs.Item(1).Range.Start
  $startFixed = $doc.Range(0, $noStart).Paragraphs.Last.Range.Start
  if ($startFixed -lt $coverEnd) { throw '记录单元起点落在封面范围内，模板结构与预期不符' }
  $unitEnd = $doc.Content.End
  Write-Output ('[监理日志] 单元 startFixed=' + $startFixed + ' 封面结束=' + $coverEnd)

  # ------------------------------------------------------------ 重建页
  $tplUnit = $doc.Range($startFixed, $unitEnd)
  $tplUnit.Copy()
  $delEnd = $doc.Content.End - 1
  if ($delEnd -gt $startFixed) { $doc.Range($startFixed, $delEnd).Delete() | Out-Null }
  $doc.UndoClear()
  if ($doc.Tables.Count -ne 0) { throw '模板原有页面未清理干净' }
  for ($i = 1; $i -le $N; $i++) {
    $expected = $doc.Tables.Count + 1
    $attempt = 0
    while ($doc.Tables.Count -lt $expected) {
      $attempt++
      if ($attempt -gt 3) { throw ('第 ' + $i + ' 页粘贴失败') }
      $endPos = $doc.Content.End - 1
      $doc.Range($endPos, $endPos).Paste()
    }
    if ($doc.Tables.Count -gt $expected) { throw ('第 ' + $i + ' 页粘贴多余') }
    if (($i % 40) -eq 0) { $doc.UndoClear(); Write-Output ('[监理日志] 已复制 ' + $i + ' 页 t=' + [int]$sw.Elapsed.TotalSeconds + 's') }
  }
  $doc.UndoClear()
  Write-Output ('[监理日志] 表格数 = ' + $doc.Tables.Count)
  if ($doc.Tables.Count -ne $N) { throw ('表格数不符：期望 ' + $N + '，实际 ' + $doc.Tables.Count) }

  # ------------------------------------------------------------ 填天气/日期/施工情况与监理工作
  $cells = @(
    @(1, 2, 'zh'), @(1, 4, 'week'),
    @(3, 1, 'wind'), @(3, 2, 'temp'), @(3, 3, 'wx')
  )
  for ($k = 1; $k -le $N; $k++) {
    $day = $days[$k - 1]
    $tbl = $doc.Tables.Item($k)
    foreach ($c in $cells) {
      $val = [string]$day.($c[2])
      if (-not $val) { continue }
      try { $cell = $tbl.Cell($c[0], $c[1]) }
      catch { [void]$fail.Add('缺单元格(' + $c[0] + ',' + $c[1] + ')@第' + $k + '页'); continue }
      $cell.Range.Text = $val
    }
    # 施工情况 / 监理工作情况 / 文件及会议
    $sg = [string]$day.sg
    if ($sg) {
      try { $tbl.Cell(5, 1).Range.Text = ('施工情况：' + "`r" + $sg) }
      catch { [void]$fail.Add('缺施工情况格@第' + $k + '页') }
    }
    $jlx = [string]$day.jlx
    if ($jlx) {
      try { $tbl.Cell(6, 1).Range.Text = ('监理工作情况：' + "`r" + $jlx) }
      catch { [void]$fail.Add('缺监理工作格@第' + $k + '页') }
    }
    if (($k % 40) -eq 0) { Write-Output ('[监理日志] 已填 ' + $k + ' 页 t=' + [int]$sw.Elapsed.TotalSeconds + 's') }
  }
  Write-Output ('[监理日志] 填写完成，失败 ' + $fail.Count)

  # ------------------------------------------------------------ 净尾：压缩文末空段，避免多出一页
  $tailPara = $doc.Paragraphs.Item($doc.Paragraphs.Count)
  $tailText = $tailPara.Range.Text -replace "[\r\a\x0b\f]", ''
  if (-not $tailText.Trim()) {
    $tf = $tailPara.Range.Font
    $tf.NameFarEast = '宋体'; $tf.Name = '宋体'; $tf.Size = 1; $tf.Bold = 0
    $tailPara.Format.SpaceBefore = 0
    $tailPara.Format.SpaceAfter = 0
    $tailPara.Format.LineSpacingRule = 4
    $tailPara.Format.LineSpacing = 1
  }

  # ------------------------------------------------------------ 字体归一
  $fixed = 0
  for ($k = 1; $k -le $N; $k++) {
    $tbl = $doc.Tables.Item($k)
    foreach ($c in $cells) {
      try { $cell = $tbl.Cell($c[0], $c[1]) } catch { continue }
      if ((FontSig $cell.Range) -ne '宋体|宋体|12|0') {
        $ft = $cell.Range.Font
        $ft.NameFarEast = '宋体'; $ft.Name = '宋体'; $ft.Size = 12; $ft.Bold = 0
        $fixed++
      }
    }
    foreach ($r in @(5, 6)) {
      try { $cell = $tbl.Cell($r, 1) } catch { continue }
      if ((FontSig $cell.Range) -ne '宋体|宋体|12|0') {
        $ft = $cell.Range.Font
        $ft.NameFarEast = '宋体'; $ft.Name = '宋体'; $ft.Size = 12; $ft.Bold = 0
        $fixed++
      }
    }
  }
  Write-Output ('[监理日志] 字体归一 ' + $fixed + ' 格')

  # ------------------------------------------------------------ 逐页核对
  $bad = 0; $badText = 0
  for ($k = 1; $k -le $N; $k++) {
    $day = $days[$k - 1]
    $tbl = $doc.Tables.Item($k)
    foreach ($c in $cells) {
      $val = [string]$day.($c[2])
      if (-not $val) { continue }
      try { $got = CleanText $tbl.Cell($c[0], $c[1]).Range.Text }
      catch { $bad++; continue }
      if ($got -ne $val) {
        $bad++
        if ($bad -le 5) { [void]$warn.Add('核对不符@第' + $k + '页 ' + $c[2] + ' 期望[' + $val + '] 实际[' + $got + ']') }
      }
    }
    # 施工情况 / 监理工作情况
    foreach ($pair in @(@(5, 'sg', '施工情况：'), @(6, 'jlx', '监理工作情况：'))) {
      $want = [string]$day.($pair[1])
      if (-not $want) { continue }
      try { $gotT = CleanText $tbl.Cell($pair[0], 1).Range.Text }
      catch { $badText++; continue }
      $wantT = (($pair[2] + "`r" + $want) -replace "[`r`n]", '')
      if ($gotT -ne $wantT) {
        $badText++
        if ($badText -le 5) { [void]$warn.Add($pair[2] + '不符@第' + $k + '页 期望[' + $wantT + '] 实际[' + $gotT + ']') }
      }
    }
  }
  Write-Output ('[监理日志] 核对：日期天气不符 ' + $bad + ' 处，内容不符 ' + $badText + ' 处')
  if ($bad -gt 0 -or $badText -gt 0) { [void]$fail.Add('逐页核对未通过') }

  $doc.Repaginate()
  $pages = $doc.ComputeStatistics(2)
  Write-Output ('[监理日志] 页数=' + $pages + ' 表格数=' + $doc.Tables.Count + '（期望 ' + ($N + 1) + ' 页）')
  if ($pages -ne ($N + 1)) { [void]$fail.Add('页数不符：期望 ' + ($N + 1) + '，实际 ' + $pages) }
  $doc.Save()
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

if ($warn.Count -gt 0) { Write-Output '[监理日志][警告]'; foreach ($w in $warn) { Write-Output ('   - ' + $w) } }

if ($fail.Count -eq 0) {
  $copied = $false
  for ($try = 1; $try -le 3; $try++) {
    try { Copy-Item -LiteralPath $work -Destination $输出 -Force; $copied = $true; break }
    catch { Start-Sleep -Seconds 2 }
  }
  if (-not $copied) { throw ('无法写出成品（请先关闭已打开的 ' + $输出 + ' 后重试）') }
  Write-Output ('[监理日志] 已生成 ' + $输出)
} else {
  Write-Output '[监理日志][失败] 未写出成品：'
  foreach ($f in $fail) { Write-Output ('   - ' + $f) }
  exit 1
}
Write-Output ('[监理日志] 用时 ' + [int]$sw.Elapsed.TotalSeconds + ' 秒')
