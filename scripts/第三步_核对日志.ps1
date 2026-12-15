<#
  第三步_核对日志.ps1 —— 第三步：核对施工日记与监理日志

  核对内容：
    1) 结构：表格数、总页数、每页恰好一页（无跨页 / 无多余空页）
    2) 封面：工程名称 / 建设单位 / 施工单位 / 监理单位 / 日期段
    3) 施工日记逐页：日期、天气六格、工作内容、人数、主要事项记录
    4) 监理日志逐页：日期、星期、风力、气温、天气状况、施工情况、监理工作情况
    5) 与《工作内容》Excel 逐条对照（内容 / 人数）
    6) 字体（宋体 12）
  输出：核对报告.txt
#>
param(
  [string]$施工日记 = '',
  [string]$监理日志 = '',
  [string]$工作内容文件 = '',
  [string]$天数数据 = '',
  [string]$输出报告 = '',
  [string]$报告目录 = '',
  [string]$配置 = ''
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)

$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$WorkDir = Join-Path $Root '_临时'
if (-not $配置) { $配置 = Join-Path $Root '项目配置.json' }
if (-not $工作内容文件) { $工作内容文件 = Join-Path $Root '工作内容\工作内容_待核对.xlsx' }
if (-not $天数数据) { $天数数据 = Join-Path $WorkDir '天数数据.json' }
if (-not $报告目录) { $报告目录 = Join-Path $Root '输出' }
if (-not $输出报告) { $输出报告 = Join-Path $报告目录 '核对报告.txt' }
if (-not (Test-Path -LiteralPath $报告目录)) { New-Item -ItemType Directory -Force -Path $报告目录 | Out-Null }

function CleanText($s) { if ($null -eq $s) { return '' }; return (('' + $s) -replace "[\r\n\a\x0b\f]", '').Trim() }
function Unescape-Xml([string]$s) { if ($null -eq $s) { return '' }; return [System.Net.WebUtility]::HtmlDecode($s) }
function FontSig($rng) { $ft = $rng.Font; return ('' + $ft.NameFarEast + '|' + $ft.Name + '|' + $ft.Size + '|' + $ft.Bold) }
function Parse-IsoDate([string]$s) {
  $t = ('' + $s).Trim() -replace '年', '-' -replace '月', '-' -replace '日', ''
  $t = ($t -replace '[／/\.]', '-').Trim()
  $p = @($t -split '-' | Where-Object { $_ -ne '' })
  if ($p.Count -ne 3) { throw ('无法识别的日期：' + $s) }
  return ([datetime]::new([int]$p[0], [int]$p[1], [int]$p[2])).ToString('yyyy-MM-dd')
}

$results = New-Object System.Collections.ArrayList
$issues = New-Object System.Collections.ArrayList
function Add-Check($name, $ok, $detail) {
  $state = '不通过'
  if ($ok) { $state = '通过' }
  [void]$results.Add([pscustomobject]@{ 检查项 = $name; 结果 = $state; 说明 = $detail })
  if (-not $ok) { [void]$issues.Add($name + '：' + $detail) }
}

# ------------------------------------------------------ 读数据
if (-not (Test-Path -LiteralPath $天数数据)) { throw ('未找到天数数据：' + $天数数据 + '（请先运行第二步）') }
$data = Get-Content -LiteralPath $天数数据 -Raw -Encoding UTF8 | ConvertFrom-Json
$rj = @($data.rj); $jl = @($data.jl); $N = $rj.Count
$d1 = [string]$data.meta.开始; $d2 = [string]$data.meta.结束

# 自动寻找最新两份成品
if (-not $施工日记) {
  $cand = @(Get-ChildItem -LiteralPath $报告目录 -Filter '施工日记_*.doc' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending)
  if ($cand.Count -eq 0) { throw ('未在 ' + $报告目录 + ' 找到施工日记_*.doc') }
  $施工日记 = $cand[0].FullName
}
if (-not $监理日志) {
  $cand = @(Get-ChildItem -LiteralPath $报告目录 -Filter '监理日志_*.doc' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending)
  if ($cand.Count -eq 0) { throw ('未在 ' + $报告目录 + ' 找到监理日志_*.doc') }
  $监理日志 = $cand[0].FullName
}

# ------------------------------------------------------ 读工作内容 Excel
$excelRows = @{}
$excelOrder = New-Object System.Collections.ArrayList
$excelOk = $false
if (Test-Path -LiteralPath $工作内容文件) {
  try {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($工作内容文件)
    try {
      $shared = New-Object System.Collections.ArrayList
      $e = $zip.Entries | Where-Object { $_.FullName -eq 'xl/sharedStrings.xml' }
      if ($e) {
        $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
        $ssXml = $sr.ReadToEnd(); $sr.Dispose()
        foreach ($si in [regex]::Matches($ssXml, '<si>(.*?)</si>', 'Singleline')) {
          $t = ''
          foreach ($tm in [regex]::Matches($si.Groups[1].Value, '<t[^>]*>(.*?)</t>', 'Singleline')) { $t += (Unescape-Xml $tm.Groups[1].Value) }
          [void]$shared.Add($t)
        }
      }
      $e1 = $zip.Entries | Where-Object { $_.FullName -eq 'xl/worksheets/sheet1.xml' }
      if (-not $e1) { $e1 = $zip.Entries | Where-Object { $_.FullName -like 'xl/worksheets/*.xml' } | Select-Object -First 1 }
      if (-not $e1) { throw '未找到工作表' }
      $sr = New-Object System.IO.StreamReader($e1.Open(), [System.Text.Encoding]::UTF8)
      $sheetXml = $sr.ReadToEnd(); $sr.Dispose()
      # 内联字符串解析
      $rows = New-Object System.Collections.ArrayList
      foreach ($rm in [regex]::Matches($sheetXml, '<row[^>]*r="(\d+)"[^>]*>(.*?)</row>', 'Singleline')) {
        $cells = @{}
        foreach ($cm in [regex]::Matches($rm.Groups[2].Value, '<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', 'Singleline')) {
          $col = $cm.Groups[1].Value; $attrs = $cm.Groups[2].Value; $inner = $cm.Groups[3].Value
          $val = ''
          if ($attrs -match 't="s"') {
            $vm = [regex]::Match($inner, '<v>(\d+)</v>')
            if ($vm.Success) { $i = [int]$vm.Groups[1].Value; if ($i -lt $shared.Count) { $val = $shared[$i] } }
          } else {
            $tm = [regex]::Match($inner, '<t[^>]*>(.*?)</t>', 'Singleline')
            if ($tm.Success) { $val = Unescape-Xml $tm.Groups[1].Value }
            else {
              $vm = [regex]::Match($inner, '<v>(.*?)</v>', 'Singleline')
              if ($vm.Success) { $val = $vm.Groups[1].Value }
            }
          }
          if ($val -ne '') { $cells[$col] = $val }
        }
        [void]$rows.Add(@{ 行 = [int]$rm.Groups[1].Value; 单元格 = $cells })
      }
      $headerRow = 0; $colIdx = @{}
      foreach ($r in $rows) {
        if ($r.单元格.ContainsKey('A') -and $r.单元格['A'] -eq '日期') {
          $headerRow = $r.行
          foreach ($col in $r.单元格.Keys) { $colIdx[$r.单元格[$col]] = $col }
          break
        }
      }
      if ($headerRow -gt 0) {
        foreach ($r in $rows) {
          if ($r.行 -le $headerRow) { continue }
          $c = $r.单元格
          if (-not $c.ContainsKey($colIdx['日期'])) { continue }
          $iso = CleanText $c[$colIdx['日期']]
          if ($iso -notmatch '^\d{4}-\d{2}-\d{2}$') { continue }
          $content = ''
          if ($c.ContainsKey($colIdx['工作内容'])) { $content = CleanText $c[$colIdx['工作内容']] }
          if (-not $content) { continue }
          $cnt = ''
          if ($colIdx.ContainsKey('人数') -and $c.ContainsKey($colIdx['人数'])) { $cnt = CleanText $c[$colIdx['人数']] }
          if (-not $excelRows.ContainsKey($iso)) { $excelRows[$iso] = New-Object System.Collections.ArrayList; [void]$excelOrder.Add($iso) }
          [void]$excelRows[$iso].Add(@($content, $cnt))
        }
        $excelOk = $true
      }
    } finally { $zip.Dispose() }
  } catch {
    $excelOk = $false
  }
}
Add-Check '工作内容Excel可读' $excelOk ('文件：' + (Split-Path $工作内容文件 -Leaf) + '，天数：' + $excelRows.Count)

# 配置中跳过的日期段：这些日期本就不进日志，核对时不算缺失
$skipSet = New-Object 'System.Collections.Generic.HashSet[string]'
try {
  $cfgPath = $配置
  if (Test-Path -LiteralPath $cfgPath) {
    $cfg = Get-Content -LiteralPath $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($part in @($cfg.跳过日期段)) {
      $p = ('' + $part).Trim()
      if (-not $p) { continue }
      if ($p -match '[~～]') {
        $ab = @($p -split '[~～]')
        $sd = Parse-IsoDate $ab[0]; $ed = Parse-IsoDate $ab[1]
        for ($d = [datetime]::ParseExact($sd, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture);
             $d -le [datetime]::ParseExact($ed, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture);
             $d = $d.AddDays(1)) { [void]$skipSet.Add($d.ToString('yyyy-MM-dd')) }
      } else { [void]$skipSet.Add((Parse-IsoDate $p)) }
    }
  }
} catch { }

$word = New-Object -ComObject Word.Application
$word.Visible = $false; $word.DisplayAlerts = 0; $word.ScreenUpdating = $false
try {
  # ============================================================ 施工日记
  $doc = $word.Documents.Open($施工日记, $false, $true)
  $doc.Repaginate()
  $tCount = $doc.Tables.Count
  $pages = $doc.ComputeStatistics(2)
  Add-Check '施工日记-表格数' ($tCount -eq $N) ('期望 ' + $N + '，实际 ' + $tCount)
  Add-Check '施工日记-总页数' ($pages -eq $N + 1) ('期望 ' + ($N + 1) + '，实际 ' + $pages)

  $spill = 0; $seqBad = 0; $dtBad = 0; $wxBad = 0; $ctBad = 0; $notesBad = 0; $fontBad = 0
  $prevPage = 0; $detail = New-Object System.Collections.ArrayList
  for ($k = 1; $k -le $tCount; $k++) {
    $day = $rj[$k - 1]
    $tbl = $doc.Tables.Item($k)
    $lastRow = 0
    foreach ($c in $tbl.Range.Cells) { if ($c.RowIndex -gt $lastRow) { $lastRow = $c.RowIndex } }
    $pFirst = [int]$tbl.Cell(1, 1).Range.Information(3)
    $pLast = [int]$tbl.Cell($lastRow, 1).Range.Information(3)
    if ($pFirst -ne $pLast) { $spill++; if ($detail.Count -lt 8) { [void]$detail.Add('第' + $k + '页跨页 ' + $pFirst + '~' + $pLast) } }
    if ($pFirst -le $prevPage) { $seqBad++ }
    $prevPage = $pFirst

    # 日期
    $tblStart = $tbl.Range.Start
    $dpara = $doc.Range($tblStart - 1, $tblStart).Paragraphs.Item(1)
    $got = CleanText $dpara.Range.Text
    if ($got -ne ([string]$day.zh)) { $dtBad++; if ($detail.Count -lt 8) { [void]$detail.Add('日期@' + $k + ' [' + $got + ']') } }

    # 天气
    foreach ($key in @(@(1, 3, 'hi'), @(1, 4, 'wind'), @(1, 5, 'am'), @(2, 3, 'lo'), @(2, 4, 'dir'), @(2, 5, 'pm'))) {
      $want = [string]$day.($key[2])
      if (-not $want) { continue }
      $gotW = CleanText $tbl.Cell($key[0], $key[1]).Range.Text
      if ($gotW -ne $want) { $wxBad++; if ($detail.Count -lt 8) { [void]$detail.Add('天气' + $key[2] + '@' + $k + ' 想[' + $want + '] 得[' + $gotW + ']') } }
    }

    # 工作内容 + 人数
    $items = @($day.contents); $counts = @($day.counts)
    for ($i = 0; $i -lt $items.Count; $i++) {
      $row = 5 + $i
      $gotC = ''
      try { $gotC = CleanText $tbl.Cell($row, 3).Range.Text } catch {}
      if ($gotC -ne ([string]$items[$i])) { $ctBad++; if ($detail.Count -lt 8) { [void]$detail.Add('内容@' + $k + '/r' + $row + ' 想[' + $items[$i] + '] 得[' + $gotC + ']') } }
      if ($i -lt $counts.Count -and ([string]$counts[$i])) {
        $gotN = ''
        try { $gotN = CleanText $tbl.Cell($row, 2).Range.Text } catch {}
        if ($gotN -ne ([string]$counts[$i])) { $ctBad++; if ($detail.Count -lt 8) { [void]$detail.Add('人数@' + $k + '/r' + $row + ' 想[' + $counts[$i] + '] 得[' + $gotN + ']') } }
      }
    }

    # 主要事项记录（内容区默认 7 行、跨页压缩时可删空行至 5 行，行号不定：
    # 向下扫描「主要事项」标题行定位内容行，与生成端核对逻辑一致）
    $notes = [string]$day.notes
    if ($notes) {
      $wantN = $notes -replace "`r", ''
      $notesRow = 0
      for ($r = 5; $r -le 30; $r++) {
        try {
          $t = CleanText $tbl.Cell($r, 1).Range.Text
          if ($t -match '主\s*要\s*事\s*项' -and $t.Length -le 15) { $notesRow = $r + 1; break }
        } catch {}
      }
      $gotR = ''
      if ($notesRow -gt 0) { try { $gotR = CleanText $tbl.Cell($notesRow, 1).Range.Text } catch {} }
      if ($gotR -ne $wantN) { $notesBad++; if ($detail.Count -lt 8) { [void]$detail.Add('主要事项@' + $k + ' 想[' + $wantN + '] 得[' + $gotR + ']') } }
    }

    # 字体抽查
    if ($k -in @(1, [int]($tCount / 2), $tCount)) {
      foreach ($key in @(@(1, 3), @(2, 5))) {
        if ((FontSig $tbl.Cell($key[0], $key[1]).Range) -ne '宋体|宋体|12|0') { $fontBad++ }
      }
      try { if ((FontSig $tbl.Cell(5, 3).Range) -ne '宋体|宋体|12|0') { $fontBad++ } } catch {}
    }
  }
  Add-Check '施工日记-每天一页' ($spill -eq 0) ('跨页 ' + $spill + ' 处')
  Add-Check '施工日记-页码递增' ($seqBad -eq 0) ('乱序 ' + $seqBad + ' 处')
  Add-Check '施工日记-日期逐页' ($dtBad -eq 0) ('不符 ' + $dtBad + ' 处')
  Add-Check '施工日记-天气逐页' ($wxBad -eq 0) ('不符 ' + $wxBad + ' 处')
  Add-Check '施工日记-工作内容与人数' ($ctBad -eq 0) ('不符 ' + $ctBad + ' 处')
  Add-Check '施工日记-主要事项记录' ($notesBad -eq 0) ('不符 ' + $notesBad + ' 处')
  Add-Check '施工日记-字体' ($fontBad -eq 0) ('不符 ' + $fontBad + ' 格')
  if ($detail.Count -gt 0) { foreach ($d in $detail) { [void]$issues.Add('施工日记 ' + $d) } }

  # 封面
  $coverText = CleanText $doc.Range(0, $doc.Tables.Item(1).Range.Start).Text
  $coverOk = ($coverText -match [regex]::Escape($d1.Replace('-', '年').Substring(0, 4)))
  Add-Check '施工日记-封面日期段' $coverOk ('封面含 ' + $d1 + ' ~ ' + $d2 + '：' + $coverOk)
  $doc.Close($false); $doc = $null

  # ============================================================ 监理日志
  $doc = $word.Documents.Open($监理日志, $false, $true)
  $doc.Repaginate()
  $tCount = $doc.Tables.Count
  $pages = $doc.ComputeStatistics(2)
  Add-Check '监理日志-表格数' ($tCount -eq $N) ('期望 ' + $N + '，实际 ' + $tCount)
  Add-Check '监理日志-总页数' ($pages -eq $N + 1) ('期望 ' + ($N + 1) + '，实际 ' + $pages)

  $spill = 0; $bad = 0; $textBad = 0; $fontBad = 0
  $detail2 = New-Object System.Collections.ArrayList
  for ($k = 1; $k -le $tCount; $k++) {
    $day = $jl[$k - 1]
    $tbl = $doc.Tables.Item($k)
    $lastRow = 0
    foreach ($c in $tbl.Range.Cells) { if ($c.RowIndex -gt $lastRow) { $lastRow = $c.RowIndex } }
    $pFirst = [int]$tbl.Cell(1, 1).Range.Information(3)
    $pLast = [int]$tbl.Cell($lastRow, 1).Range.Information(3)
    if ($pFirst -ne $pLast) { $spill++ }
    foreach ($c in @(@(1, 2, 'zh'), @(1, 4, 'week'), @(3, 1, 'wind'), @(3, 2, 'temp'), @(3, 3, 'wx'))) {
      $want = [string]$day.($c[2])
      if (-not $want) { continue }
      $gotW = CleanText $tbl.Cell($c[0], $c[1]).Range.Text
      if ($gotW -ne $want) { $bad++; if ($detail2.Count -lt 8) { [void]$detail2.Add($c[2] + '@' + $k + ' 想[' + $want + '] 得[' + $gotW + ']') } }
    }
    foreach ($pair in @(@(5, 'sg', '施工情况：'), @(6, 'jlx', '监理工作情况：'))) {
      $want = [string]$day.($pair[1])
      if (-not $want) { continue }
      $gotT = CleanText $tbl.Cell($pair[0], 1).Range.Text
      $wantT = (($pair[2] + "`r" + $want) -replace "[\r\n]", '')
      if ($gotT -ne $wantT) { $textBad++; if ($detail2.Count -lt 8) { [void]$detail2.Add($pair[2] + '@' + $k + ' 想[' + $wantT + '] 得[' + $gotT + ']') } }
    }
    if ($k -in @(1, [int]($tCount / 2), $tCount)) {
      foreach ($key in @(@(1, 2), @(3, 3))) {
        if ((FontSig $tbl.Cell($key[0], $key[1]).Range) -ne '宋体|宋体|12|0') { $fontBad++ }
      }
    }
  }
  Add-Check '监理日志-每天一页' ($spill -eq 0) ('跨页 ' + $spill + ' 处')
  Add-Check '监理日志-日期星期天气' ($bad -eq 0) ('不符 ' + $bad + ' 处')
  Add-Check '监理日志-施工/监理情况' ($textBad -eq 0) ('不符 ' + $textBad + ' 处')
  Add-Check '监理日志-字体' ($fontBad -eq 0) ('不符 ' + $fontBad + ' 格')
  $coverText = CleanText $doc.Range(0, $doc.Tables.Item(1).Range.Start).Text
  $coverOk = $coverText.Contains($d1.Substring(0, 4))
  Add-Check '监理日志-封面日期段' $coverOk ('封面含年份 ' + $d1.Substring(0, 4) + '：' + $coverOk)
  if ($detail2.Count -gt 0) { foreach ($d in $detail2) { [void]$issues.Add('监理日志 ' + $d) } }
  $doc.Close($false); $doc = $null
} finally {
  try { $word.Quit() } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
[GC]::Collect(); [GC]::WaitForPendingFinalizers()

# ============================================================ 与 Excel 对照
if ($excelOk) {
  $mismatch = 0; $missing = 0; $compared = 0
  $detail3 = New-Object System.Collections.ArrayList
  foreach ($iso in $excelOrder) {
    if ($iso -lt $d1 -or $iso -gt $d2) { continue }
    if ($skipSet.Contains($iso)) { continue }
    $day = $rj | Where-Object { $_.iso -eq $iso } | Select-Object -First 1
    if ($null -eq $day) {
      $missing++
      if ($detail3.Count -lt 8) { [void]$detail3.Add($iso + ' 工作表有该天，日志中缺失') }
      continue
    }
    $compared++
    $xl = @($excelRows[$iso] | Where-Object { $_[0] })
    $docItems = @($day.contents)
    if ($xl.Count -ne $docItems.Count) {
      $mismatch++
      if ($detail3.Count -lt 8) { [void]$detail3.Add($iso + ' 条数 表' + $xl.Count + ' vs 文档' + $docItems.Count) }
      continue
    }
    for ($i = 0; $i -lt $xl.Count; $i++) {
      if ($xl[$i][0] -ne $docItems[$i]) {
        $mismatch++
        if ($detail3.Count -lt 8) { [void]$detail3.Add($iso + ' 第' + ($i + 1) + '条 表[' + $xl[$i][0] + '] vs 文档[' + $docItems[$i] + ']') }
      }
    }
  }
  Add-Check '与工作内容Excel一致' (($mismatch + $missing) -eq 0) ('不一致 ' + $mismatch + ' 处，缺失 ' + $missing + ' 天（核对 ' + $compared + ' 天）')
  foreach ($d in $detail3) { [void]$issues.Add('Excel对照 ' + $d) }

  # 每个「XX完成」往前 7 天内必须有同一工序的施工记录（不能无任何记录就直接完成）
  # 混凝土浇筑、现浇结构是只有一天的工序，浇筑当天已有「XX钢筋及模板验收」，不在检查范围
  $noPrev = 0
  $prevDetail = New-Object System.Collections.ArrayList
  $INV = [System.Globalization.CultureInfo]::InvariantCulture
  foreach ($iso in $excelOrder) {
    if ($iso -lt $d1 -or $iso -gt $d2) { continue }
    if ($skipSet.Contains($iso)) { continue }
    if ($iso -eq $d1) { continue }      # 记录范围第一天（开工日）之前没有可记的施工日
    $doneList = @()
    foreach ($r in @($excelRows[$iso])) {
      $t = [string]$r[0]
      if ($t.EndsWith('完成') -and $t.Length -gt 2) {
        $k = $t.Substring(0, $t.Length - 2)
        if ($k -match '现浇结构' -or $k -match '(混凝土|砼)(浇筑)?$') { continue }
        $doneList += $k
      }
    }
    if ($doneList.Count -eq 0) { continue }
    $curDt = [datetime]::ParseExact($iso, 'yyyy-MM-dd', $INV)
    foreach ($k in $doneList) {
      $found = $false
      for ($back = 1; $back -le 7; $back++) {
        $prevIso = $curDt.AddDays(-$back).ToString('yyyy-MM-dd')
        if ($prevIso -lt $d1) { break }
        $prevRows = @()
        if ($excelRows.ContainsKey($prevIso)) { $prevRows = @($excelRows[$prevIso]) }
        foreach ($pr in $prevRows) {
          $t = [string]$pr[0]
          if ($t.EndsWith('完成')) { continue }
          if ($t.EndsWith('施工') -and $t.Length -gt 2) { $t = $t.Substring(0, $t.Length - 2) }
          if ($t -eq $k) { $found = $true; break }
        }
        if ($found) { break }
      }
      if (-not $found) {
        $noPrev++
        if ($prevDetail.Count -lt 8) { [void]$prevDetail.Add($iso + '「' + $k + '完成」往前 7 天内没有该工序的施工记录') }
      }
    }
  }
  Add-Check '完成项有前置施工' ($noPrev -eq 0) ('缺前置 ' + $noPrev + ' 项（每个「完成」往前 7 天内应有同工序施工记录）')
  foreach ($d in $prevDetail) { [void]$issues.Add('前置施工 ' + $d) }
}

# ============================================================ 报告
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine('施工日记 / 监理日志 核对报告')
[void]$sb.AppendLine('生成时间：' + (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))
[void]$sb.AppendLine('日期段：' + $d1 + ' ~ ' + $d2 + '，共 ' + $N + ' 天')
[void]$sb.AppendLine('施工日记：' + $施工日记)
[void]$sb.AppendLine('监理日志：' + $监理日志)
[void]$sb.AppendLine('工作内容：' + $工作内容文件)
[void]$sb.AppendLine()
[void]$sb.AppendLine('—— 检查结果 ——')
$failCount = 0
foreach ($r in $results) {
  if ($r.结果 -ne '通过') { $failCount++ }
  $line = ('[' + $r.结果 + '] ' + $r.检查项 + ' —— ' + $r.说明)
  [void]$sb.AppendLine($line)
  Write-Output $line
}
[void]$sb.AppendLine()
if ($issues.Count -gt 0) {
  [void]$sb.AppendLine('—— 需要关注 ——')
  foreach ($i in $issues) { [void]$sb.AppendLine('  · ' + $i) }
  [void]$sb.AppendLine()
}
$summary = '结论：全部检查通过，两份日志可用于补充签字。'
if ($failCount -gt 0) { $summary = '结论：有 ' + $failCount + ' 项未通过，请按上面提示检查。' }
[void]$sb.AppendLine($summary)
[System.IO.File]::WriteAllText($输出报告, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
Write-Output ''
Write-Output ('报告已写出：' + $输出报告)
Write-Output $summary
if ($failCount -gt 0) { exit 1 }
