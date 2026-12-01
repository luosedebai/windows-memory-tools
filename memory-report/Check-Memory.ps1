# 内存占用检查 + Word 报告生成
# 默认采样 5 次、间隔 2 秒；结果写入 .docx（同目录“报告”文件夹）并附原始数据 .csv
# 用法:  .\Check-Memory.ps1
#        .\Check-Memory.ps1 -Samples 30 -IntervalSeconds 5
#        .\Check-Memory.ps1 -Samples 10 -IntervalSeconds 1 -NoOpen
[CmdletBinding()]
param(
    [int]$Samples = 5,
    [int]$IntervalSeconds = 2,
    [string]$OutDir = '',
    [switch]$NoOpen,
    [switch]$Detailed
)

$ErrorActionPreference = 'Stop'
try { Add-Type -AssemblyName System.IO.Compression -ErrorAction Stop } catch { }
try { Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop } catch { }

if ($Samples -lt 1) { $Samples = 1 }
if ($IntervalSeconds -lt 0) { $IntervalSeconds = 0 }
if ([string]::IsNullOrWhiteSpace($OutDir)) { $OutDir = Join-Path -Path $PSScriptRoot -ChildPath '报告' }
if (-not (Test-Path -LiteralPath $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir -Force) }

# ---------- XML helpers ----------
function Esc([string]$s) {
    if ($null -eq $s) { return '' }
    $t = [string]$s
    $t = $t -replace '&', '&amp;'
    $t = $t -replace '<', '&lt;'
    $t = $t -replace '>', '&gt;'
    $t = $t -replace '"', '&quot;'
    return $t
}

function Xml-Para {
    param([string]$Text, [int]$Size = 21, [switch]$Bold, [string]$Color = '', [int]$After = 120)
    $rpr = '<w:rPr>'
    if ($Bold) { $rpr += '<w:b/>' }
    if ($Color) { $rpr += ('<w:color w:val="{0}"/>' -f $Color) }
    $rpr += ('<w:sz w:val="{0}"/><w:szCs w:val="{0}"/></w:rPr>' -f $Size)
    return ('<w:p><w:pPr><w:spacing w:before="0" w:after="{0}" w:line="300" w:lineRule="auto"/></w:pPr><w:r>{1}<w:t xml:space="preserve">{2}</w:t></w:r></w:p>' -f $After, $rpr, (Esc $Text))
}

function Xml-Table {
    param($Rows, [int[]]$Widths, [int]$CellSize = 18)
    $border = '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/><w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/><w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/></w:tblBorders>'
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>' + $border)
    [void]$sb.Append('<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:left w:w="90" w:type="dxa"/><w:right w:w="90" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>')
    foreach ($w in $Widths) { [void]$sb.Append(('<w:gridCol w:w="{0}"/>' -f $w)) }
    [void]$sb.Append('</w:tblGrid>')
    $r = 0
    foreach ($row in $Rows) {
        [void]$sb.Append('<w:tr>')
        if ($r -eq 0) { [void]$sb.Append('<w:trPr><w:tblHeader/></w:trPr>') }
        $c = 0
        foreach ($cell in $row) {
            $width = 2000
            if ($c -lt $Widths.Count) { $width = $Widths[$c] }
            $shd = ''
            if ($r -eq 0) { $shd = '<w:shd w:val="clear" w:color="auto" w:fill="E8EEF7"/>' }
            [void]$sb.Append(('<w:tc><w:tcPr><w:tcW w:w="{0}" w:type="dxa"/>{1}<w:vAlign w:val="center"/></w:tcPr>' -f $width, $shd))
            [void]$sb.Append((Xml-Para -Text ([string]$cell) -Size $CellSize -Bold:($r -eq 0) -After 20))
            [void]$sb.Append('</w:tc>')
            $c++
        }
        [void]$sb.Append('</w:tr>')
        $r++
    }
    [void]$sb.Append('</w:tbl>')
    [void]$sb.Append('<w:p><w:pPr><w:spacing w:after="160"/></w:pPr></w:p>')
    return $sb.ToString()
}

function Write-Docx {
    param([string]$Path, [string]$BodyXml, [switch]$Landscape)
    $pgSz = '<w:pgSz w:w="11906" w:h="16838"/>'
    $pgMar = '<w:pgMar w:top="1300" w:right="1250" w:bottom="1300" w:left="1250" w:header="720" w:footer="720" w:gutter="0"/>'
    if ($Landscape) {
        $pgSz = '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
        $pgMar = '<w:pgMar w:top="1100" w:right="1100" w:bottom="1100" w:left="1100" w:header="600" w:footer="600" w:gutter="0"/>'
    }
    $docXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + $BodyXml +
        '<w:sectPr>' + $pgSz + $pgMar + '</w:sectPr></w:body></w:document>'
    $ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    $rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Create)
    $za = New-Object System.IO.Compression.ZipArchive -ArgumentList $fs, ([System.IO.Compression.ZipArchiveMode]::Create)
    $utf8 = New-Object System.Text.UTF8Encoding -ArgumentList $false
    $parts = @(
        @('[Content_Types].xml', $ct),
        @('_rels/.rels', $rels),
        @('word/document.xml', $docXml)
    )
    foreach ($p in $parts) {
        $entry = $za.CreateEntry([string]$p[0], [System.IO.Compression.CompressionLevel]::Optimal)
        $st = $entry.Open()
        $sw = New-Object System.IO.StreamWriter -ArgumentList $st, $utf8
        $sw.Write([string]$p[1])
        $sw.Flush()
        $sw.Dispose()
    }
    $za.Dispose()
    $fs.Dispose()
}

# ---------- 采样 ----------
Write-Host ('[1/2] 采样 ' + $Samples + ' 次，间隔 ' + $IntervalSeconds + ' 秒 ...')
$data = @()
for ($i = 1; $i -le $Samples; $i++) {
    $os = Get-CimInstance -ClassName Win32_OperatingSystem
    $totalKB = [double]$os.TotalVisibleMemorySize
    $freeKB = [double]$os.FreePhysicalMemory
    $usedKB = $totalKB - $freeKB
    $pct = 0.0
    if ($totalKB -gt 0) { $pct = [math]::Round(($usedKB / $totalKB) * 100.0, 1) }
    $climitKB = [double]$os.TotalVirtualMemorySize
    $cfreeKB = [double]$os.FreeVirtualMemory
    $cusedKB = $climitKB - $cfreeKB
    $data += [pscustomobject]@{
        Index          = $i
        Time           = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        TotalGB        = [math]::Round($totalKB / 1048576, 2)
        UsedGB         = [math]::Round($usedKB / 1048576, 2)
        FreeGB         = [math]::Round($freeKB / 1048576, 2)
        Pct            = $pct
        CommitGB       = [math]::Round($cusedKB / 1048576, 2)
        CommitLimitGB  = [math]::Round($climitKB / 1048576, 2)
    }
    if ($i -lt $Samples) { Start-Sleep -Seconds $IntervalSeconds }
}

$procCap = 12
if ($Detailed) { $procCap = 2147483647 }
$procs = @(Get-Process -ErrorAction SilentlyContinue |
    Where-Object { [double]$_.WorkingSet64 -gt 0 } |
    Sort-Object -Property WorkingSet64 -Descending |
    Select-Object -First $procCap)
$allProcs = $procs
$wsTotalBytes = 0.0
foreach ($p in $allProcs) { $wsTotalBytes += [double]$p.WorkingSet64 }
$wsTotalGB = [math]::Round($wsTotalBytes / 1073741824.0, 2)

$cs = Get-CimInstance -ClassName Win32_ComputerSystem
$mods = @(Get-CimInstance -ClassName Win32_PhysicalMemory -ErrorAction SilentlyContinue)
$pf = Get-CimInstance -ClassName Win32_PageFileUsage -ErrorAction SilentlyContinue | Select-Object -First 1

$pcts = @($data | ForEach-Object { $_.Pct })
$avgPct = [math]::Round(($pcts | Measure-Object -Average).Average, 1)
$maxPct = [math]::Round(($pcts | Measure-Object -Maximum).Maximum, 1)
$minPct = [math]::Round(($pcts | Measure-Object -Minimum).Minimum, 1)
$avgFreeGB = [math]::Round((($data | ForEach-Object { $_.FreeGB } | Measure-Object -Average).Average), 2)
$avgCommitGB = [math]::Round((($data | ForEach-Object { $_.CommitGB } | Measure-Object -Average).Average), 2)
$commitLimitGB = $data[$data.Count - 1].CommitLimitGB
$firstPct = $data[0].Pct
$lastPct = $data[$data.Count - 1].Pct
$trend = [math]::Round($lastPct - $firstPct, 1)
$totalGB = $data[$data.Count - 1].TotalGB

$modCount = 0
$modGB = 0.0
$modSpeed = ''
if ($mods.Count -gt 0) {
    $modCount = $mods.Count
    foreach ($m in $mods) { $modGB += [double]$m.Capacity / 1073741824.0 }
    $speeds = @($mods | ForEach-Object { [string]$_.Speed } | Sort-Object -Unique)
    $modSpeed = ($speeds -join '/') + ' MT/s'
}

$pfText = '未检测到页面文件'
if ($pf) {
    $pfText = ('分配 ' + $pf.AllocatedBaseSize + ' MB，当前使用 ' + $pf.CurrentUsage + ' MB（峰值 ' + $pf.PeakUsage + ' MB）')
}

# ---------- 结论 ----------
$verdict = '内存占用正常，无需处理。'
if ($maxPct -ge 85) {
    $verdict = '内存占用偏高（峰值达到 ' + $maxPct + '%），系统可能已经开始使用页面文件，表现为卡顿、切换窗口迟滞。'
} elseif ($maxPct -ge 70) {
    $verdict = '内存占用中等偏高（峰值 ' + $maxPct + '%），仍在安全范围内，但余量不多。'
}

$suggest = @()
if ($maxPct -ge 85) {
    $suggest += '关闭占用最高的常驻程序（见第四节），或在“任务管理器 > 启动”中禁用不必要的开机自启项。'
    $suggest += '若长期高于 85%，建议增加物理内存；仅扩大页面文件只能缓解崩溃，不能恢复速度。'
}
if ([math]::Abs($trend) -ge 3) {
    if ($trend -gt 0) {
        $suggest += '采样期间占用率上升了 ' + $trend + ' 个百分点，疑似存在持续增长（内存泄漏）的进程，可延长采样时间（-Samples 60 -IntervalSeconds 30）复测。'
    } else {
        $suggest += '采样期间占用率下降了 ' + ([math]::Abs($trend)) + ' 个百分点，说明有程序在释放内存（或刚执行过清理）。'
    }
}
$suggest += '页面文件当前使用量若接近分配上限，会在物理内存耗尽时直接导致程序崩溃，应优先关注。'

# ---------- 组装文档 ----------
$sb = New-Object System.Text.StringBuilder
[void]$sb.Append((Xml-Para -Text '内存占用检查报告' -Size 36 -Bold -After 80))
[void]$sb.Append((Xml-Para -Text ('生成时间：' + (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') + '　　计算机：' + $env:COMPUTERNAME) -Size 19 -Color '808080' -After 240))

[void]$sb.Append((Xml-Para -Text '一、检查概要' -Size 26 -Bold -After 100))
$overview = New-Object System.Collections.ArrayList
[void]$overview.Add(@('指标', '数值'))
[void]$overview.Add(@('计算机名', $env:COMPUTERNAME))
[void]$overview.Add(@('操作系统', ([string]$os.Caption).Trim()))
[void]$overview.Add(@('物理内存总量', ('{0} GB（可见 {1} GB）' -f [math]::Round(([double]$cs.TotalPhysicalMemory) / 1073741824.0, 1), $totalGB)))
[void]$overview.Add(@('内存条', ($modCount.ToString() + ' 条，共 ' + [math]::Round($modGB, 1) + ' GB，' + $modSpeed)))
[void]$overview.Add(@('页面文件', $pfText))
[void]$overview.Add(@('采样设置', ('共 ' + $Samples + ' 次，间隔 ' + $IntervalSeconds + ' 秒')))
[void]$overview.Add(@('检查区间', ($data[0].Time + '  ~  ' + $data[$data.Count - 1].Time)))
[void]$sb.Append((Xml-Table -Rows $overview.ToArray() -Widths @(2600, 6200)))

[void]$sb.Append((Xml-Para -Text '二、占用率统计' -Size 26 -Bold -After 100))
$stats = New-Object System.Collections.ArrayList
[void]$stats.Add(@('指标', '数值'))
[void]$stats.Add(@('平均物理内存占用率', ($avgPct.ToString() + ' %')))
[void]$stats.Add(@('最高占用率', ($maxPct.ToString() + ' %')))
[void]$stats.Add(@('最低占用率', ($minPct.ToString() + ' %')))
[void]$stats.Add(@('采样期间变化', ($trend.ToString() + ' 个百分点（正数为增长）')))
[void]$stats.Add(@('平均可用物理内存', ($avgFreeGB.ToString() + ' GB')))
[void]$stats.Add(@('平均已提交内存', ($avgCommitGB.ToString() + ' GB / 上限 ' + $commitLimitGB + ' GB')))
[void]$stats.Add(@('内存压力判定', $verdict))
[void]$sb.Append((Xml-Table -Rows $stats.ToArray() -Widths @(2600, 6200)))

[void]$sb.Append((Xml-Para -Text '三、采样明细' -Size 26 -Bold -After 100))
$detail = New-Object System.Collections.ArrayList
[void]$detail.Add(@('序号', '时间', '已用(GB)', '占用率(%)', '可用(GB)', '已提交(GB)', '提交上限(GB)'))
foreach ($d in $data) {
    [void]$detail.Add(@(
        [string]$d.Index, $d.Time, [string]$d.UsedGB, [string]$d.Pct, [string]$d.FreeGB, [string]$d.CommitGB, [string]$d.CommitLimitGB
    ))
}
[void]$sb.Append((Xml-Table -Rows $detail.ToArray() -Widths @(600, 2100, 1100, 1200, 1100, 1200, 1400)))

if ($Detailed) {
    [void]$sb.Append((Xml-Para -Text ('四、进程内存明细（最后一次采样，共 ' + $allProcs.Count + ' 个进程）') -Size 26 -Bold -After 60))
    [void]$sb.Append((Xml-Para -Text ('所有进程工作集合计 ' + $wsTotalGB + ' GB，占物理内存 ' + [math]::Round($wsTotalGB / $totalGB * 100.0, 1) + '%。工作集=进程实际占用的物理内存（与任务管理器的“内存”列一致）；私有=不被其他进程共享的部分（占内存列按工作集算）；峰值=该进程自启动以来工作集的最高值，当前值远低于峰值说明刚释放过。') -Size 18 -Color '595959' -After 100))
    $plist = New-Object System.Collections.ArrayList
    [void]$plist.Add(@('排名', '进程名', 'PID', '工作集(MB)', '占内存(%)', '私有(MB)', '峰值(MB)', '线程', '句柄'))
    $rank = 0
    $sumWs = 0.0; $sumPriv = 0.0; $sumPeak = 0.0
    foreach ($p in $allProcs) {
        $rank++
        $wsMB = [math]::Round(([double]$p.WorkingSet64) / 1048576, 1)
        $share = 0.0
        if ($totalGB -gt 0) { $share = [math]::Round(([double]$p.WorkingSet64) / 1073741824.0 / $totalGB * 100.0, 1) }
        $privMB = [math]::Round(([double]$p.PrivateMemorySize64) / 1048576, 1)
        $peakMB = [math]::Round(([double]$p.PeakWorkingSet64) / 1048576, 1)
        $sumWs += $wsMB; $sumPriv += $privMB; $sumPeak += $peakMB
        [void]$plist.Add(@(
            [string]$rank, [string]$p.ProcessName, [string]$p.Id, [string]$wsMB, [string]$share,
            [string]$privMB, [string]$peakMB, [string]$p.Threads.Count, [string]$p.HandleCount
        ))
    }
    [void]$plist.Add(@('合计', ('共 ' + $allProcs.Count + ' 个进程'), '', [string][math]::Round($sumWs, 1), '', [string][math]::Round($sumPriv, 1), [string][math]::Round($sumPeak, 1), '', ''))
    [void]$sb.Append((Xml-Table -Rows $plist.ToArray() -Widths @(700, 3600, 1100, 1600, 1400, 1500, 1500, 1100, 1200) -CellSize 16))
} else {
    [void]$sb.Append((Xml-Para -Text '四、内存占用最高的进程（最后一次采样）' -Size 26 -Bold -After 100))
    $plist = New-Object System.Collections.ArrayList
    [void]$plist.Add(@('排名', '进程名', 'PID', '工作集(MB)', '私有内存(MB)'))
    $rank = 0
    foreach ($p in $procs) {
        $rank++
        [void]$plist.Add(@(
            [string]$rank, [string]$p.ProcessName, [string]$p.Id,
            [string]([math]::Round(([double]$p.WorkingSet64) / 1048576, 1)),
            [string]([math]::Round(([double]$p.PrivateMemorySize64) / 1048576, 1))
        ))
    }
    [void]$sb.Append((Xml-Table -Rows $plist.ToArray() -Widths @(800, 2600, 1200, 1600, 1800)))
}

[void]$sb.Append((Xml-Para -Text '五、结论与建议' -Size 26 -Bold -After 100))
[void]$sb.Append((Xml-Para -Text ('结论：' + $verdict) -Size 21 -After 100))
foreach ($s in $suggest) {
    [void]$sb.Append((Xml-Para -Text ('· ' + $s) -Size 21 -After 80))
}
[void]$sb.Append((Xml-Para -Text '说明：本报告由 Check-Memory.ps1 自动生成。数据来源 Win32_OperatingSystem / Win32_PhysicalMemory / Get-Process；同一目录下的 .csv 为原始采样数据。' -Size 17 -Color '808080' -After 0))

# ---------- 输出 ----------
$stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
$baseName = '内存检查报告_' + $stamp
$docxPath = Join-Path -Path $OutDir -ChildPath ($baseName + '.docx')
$csvPath = Join-Path -Path $OutDir -ChildPath ($baseName + '.csv')

Write-Host '[2/2] 生成报告 ...'
Write-Docx -Path $docxPath -BodyXml $sb.ToString() -Landscape:$Detailed
function Save-Csv {
    param($Data, [string]$Path)
    if ($PSVersionTable.PSVersion.Major -ge 6) {
        $Data | Export-Csv -LiteralPath $Path -Encoding UTF8
    } else {
        $Data | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8
    }
}
Save-Csv -Data $data -Path $csvPath
if ($Detailed) {
    $procRows = @($allProcs | ForEach-Object {
        $startT = ''
        try { $startT = $_.StartTime.ToString('yyyy-MM-dd HH:mm:ss') } catch { }
        [pscustomobject][ordered]@{
            '进程名'   = $_.ProcessName
            'PID'      = $_.Id
            '工作集MB' = [math]::Round(([double]$_.WorkingSet64) / 1048576, 1)
            '私有MB'   = [math]::Round(([double]$_.PrivateMemorySize64) / 1048576, 1)
            '峰值MB'   = [math]::Round(([double]$_.PeakWorkingSet64) / 1048576, 1)
            '线程数'   = $_.Threads.Count
            '句柄数'   = $_.HandleCount
            '启动时间' = $startT
        }
    })
    Save-Csv -Data $procRows -Path (Join-Path -Path $OutDir -ChildPath ($baseName + '_进程明细.csv'))
}

Write-Host ''
Write-Host ('物理内存: ' + $totalGB + ' GB    平均占用: ' + $avgPct + ' %    峰值: ' + $maxPct + ' %')
Write-Host ('进程: ' + $allProcs.Count + ' 个，工作集合计 ' + $wsTotalGB + ' GB' + $(if ($Detailed) { '（已启用详细模式，报告为横向）' } else { '' }))
Write-Host ('报告: ' + $docxPath)
Write-Host ('数据: ' + $csvPath)

if (-not $NoOpen) { Start-Process -FilePath $docxPath }
