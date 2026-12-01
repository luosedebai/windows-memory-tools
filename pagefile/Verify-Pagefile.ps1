#Requires -Version 7
$ErrorActionPreference = 'Continue'
$key  = 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Memory Management'
$os   = Get-CimInstance Win32_OperatingSystem
$cs   = Get-CimInstance Win32_ComputerSystem
$lines = New-Object System.Collections.Generic.List[string]

$lines.Add('======================================================')
$lines.Add(' 页面文件状态')
$lines.Add('======================================================')
$lines.Add(('检查时间   : ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')))
$lines.Add(('物理内存   : {0:N2} GB' -f ($cs.TotalPhysicalMemory / 1GB)))
$lines.Add(('提交上限   : {0:N2} GB   (物理内存 + 页面文件)' -f ($os.TotalVirtualMemorySize / 1MB)))

$cfg = @((Get-ItemProperty -Path $key).PagingFiles)
$lines.Add(('注册表配置 : ' + ($cfg -join ' ; ')))

$usage = @(Get-CimInstance Win32_PageFileUsage)
if ($usage.Count -eq 0) {
  $lines.Add('当前页面文件 : 无')
} else {
  foreach ($u in $usage) {
    $lines.Add(('当前页面文件 : {0}   已分配 {1} MB   当前使用 {2} MB   峰值 {3} MB' -f $u.Name, $u.AllocatedBaseSize, $u.CurrentUsage, $u.PeakUsage))
  }
}

$cd = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\CrashControl').CrashDumpEnabled
$dumpText = switch ($cd) {
  0 { '无' }
  1 { '完整内存转储' }
  2 { '内核内存转储' }
  3 { '小内存转储' }
  7 { '自动内存转储' }
  default { ('未知(' + $cd + ')') }
}
$lines.Add(('崩溃转储   : ' + $dumpText + '   (值 ' + $cd + ')'))

$paths = @($cfg | Where-Object { $_ } | ForEach-Object { ($_ -split '\s+')[0] })
if (-not $paths) { $paths = @("$env:SystemDrive\pagefile.sys") }
foreach ($p in $paths) {
  $f = Get-Item -LiteralPath $p -Force -ErrorAction SilentlyContinue
  if ($null -eq $f) {
    $lines.Add(('文件 ' + $p + ' : 不存在'))
  } else {
    $lines.Add(('文件 ' + $p + ' : 存在   ' + [math]::Round($f.Length / 1GB, 2) + ' GB'))
  }
}

$lines.Add('')
$lines.Add('提示 : 改了配置需要重启才生效；重启前这里显示的仍是旧页面文件。')

$lines | ForEach-Object { Write-Host $_ }
$log = Join-Path $PSScriptRoot 'verify-result.log'
$lines | Set-Content -LiteralPath $log -Encoding utf8
