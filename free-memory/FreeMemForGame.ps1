#requires -Version 5.1
<#
.SYNOPSIS
  游戏前内存清理：结束可牺牲的后台程序 -> 触发 Mem Reduct 清理 -> 打印实测省下的内存。
.DESCRIPTION
  白名单只在第一次运行（或 -EditWhitelist）时勾选一次，之后每次直接读 whitelist.txt，不再弹窗。
  系统关键进程 / 安全软件 / 显卡与鼠标驱动 / 输入法 / DeepSeek Harness 自身（含 pwsh 子进程）永不结束。
  用法见 README.md。
.EXAMPLE
  .\FreeMemForGame.ps1 -Preview        # 看看会杀谁，不动手
.EXAMPLE
  .\FreeMemForGame.ps1                 # 真清一波（会弹一次 UAC）
.EXAMPLE
  .\FreeMemForGame.ps1 -EditWhitelist  # 重新勾选白名单
#>
[CmdletBinding()]
param(
  [switch]$Preview,          # 只打印将结束的进程，不杀、不清理、不提权
  [switch]$EditWhitelist,    # 重新打开勾选界面
  [switch]$InitWhitelist,    # 用内置推荐名单静默生成 whitelist.txt
  [switch]$Safe,             # 保守档：只结束常见可牺牲的后台程序
  [switch]$Aggressive,       # 激进档：连 explorer 一起结束，2 秒后拉起桌面
  [switch]$NoWait,           # 跳过 3 秒倒计时
  [switch]$SkipMemReduct,    # 不调用 Mem Reduct
  [ValidateSet('Auto','Hotkey','CLI')]
  [string]$Method = 'Auto',  # Auto = 先 Ctrl+F1 热键，失败再试命令行
  [switch]$NoElevate         # 内部/调试用：不自动提权
)

$ErrorActionPreference = 'Continue'

# 记住本次调用参数：函数里的 $PSBoundParameters 只含函数自己的参数，重启用的是这一份
$script:OrigParams = @{}
foreach($k0 in $PSBoundParameters.Keys){ $script:OrigParams[$k0] = $PSBoundParameters[$k0] }

# ---------- 路径与常量 ----------
$script:Root = $PSScriptRoot
if(-not $script:Root){ $script:Root = Split-Path -Parent $MyInvocation.MyCommand.Path }
$script:WhitelistPath = Join-Path $script:Root 'whitelist.txt'
$script:LogDir = Join-Path $script:Root 'logs'
$script:LogBuf = New-Object System.Collections.Generic.List[string]
$MR_EXE = if($env:MEMREDUCT_EXE){ $env:MEMREDUCT_EXE } else { Join-Path $env:ProgramFiles 'Mem Reduct\memreduct.exe' }
$MR_INI = Join-Path $env:APPDATA 'Henry++\Mem Reduct\memreduct.ini'
$MR_HOTKEY_VK = 0x70   # F1
$MR_HOTKEY_MOD = 624   # memreduct.ini 里 Ctrl+F1 的编码值

# ---------- 名单 ----------
# 硬保护：无论白名单怎么写都不会被结束。回合（火绒）= Hips*，鼠标 = lghub，显卡 = nv*，输入法 = *pinyin / wetype
$HardProtected = @'
system,registry,memory compression,secure system,idle,smss,csrss,wininit,winlogon,services,lsass,lsaiso,svchost,fontdrvhost,dwm,wudfhost,sihost,ctfmon,taskhostw,runtimebroker,shellexperiencehost,startmenuexperiencehost,searchhost,searchapp,searchindexer,searchprotocolhost,searchfilterhost,lockapp,logonui,userinit,audiodg,conhost,wmiprvse,sppsvc,dllhost,applicationframehost,textinputhost,msmpeng,nissrv,mpcmdrun,securityhealthservice,securityhealthsystray,smartscreen,hipsdaemon,hipstray,hipsmain,hipsleakfix,nvcontainer,nvdisplay.container,nvsphelper,nvsphelper64,nvtelemetry,rtkauduservice,lghub_agent,lghub_updater,ghelper,asusptpservice,baidupinyin,sogoucloud,sgtool,wetype,qqpinyin,chsime,imecard,msimtf,rtkauduservice64,rtkauduservice,dax3api,gameinputredistservice,gameinputrawinputproxy,memreduct,pwsh,powershell,windowsterminal,cmd,openconsole,node,explorer
'@ -split ','

# 勾选界面里默认勾上（=保留）的：日常在用的工具/平台，杀它们会打断你打游戏
$RecommendedKeep = @'
steam,steamwebhelper,wallpaper64,wallpaper32,lghub_agent,lghub_system_tray,voltide,ghelper,baidupinyin,nvcontainer,nvrla,nvdisplay.container,nvidia overlay,pc_flutter
'@ -split ','

# -Safe 档的可牺牲名单
$SafeList = @'
msedge,chrome,firefox,brave,opera,qq,weixin,wechatappex,dingtalk,telegram,discord,tim,wework,onedrive,baidunetdisk,aliyundrive,thunder,acrobat,acrobatnotificationclient,ccxprocess,ccxservice,ccapp,winword,excel,powerpnt,outlook,onenote,msaccess,publisher,doubao,cherry studio,potplayermini64,qqlive,iqiyi,vlc
'@ -split ','

$SafeWildcards = @('*updater*','*update*','*setup*','*installer*')

# ---------- 基础工具 ----------
function Write-Log {
  param([string]$Text, [string]$Color = 'Gray')
  try { Write-Host $Text -ForegroundColor $Color } catch { Write-Host $Text }
  $script:LogBuf.Add($Text) | Out-Null
}

function Get-FreeMB {
  $os = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue
  if($os -and $os.FreePhysicalMemory){ return [int]($os.FreePhysicalMemory / 1024) }
  return -1
}

function Test-Admin {
  $id = [Security.Principal.WindowsIdentity]::GetCurrent()
  $pr = New-Object Security.Principal.WindowsPrincipal($id)
  return $pr.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-RelaunchArgs {
  param([switch]$Sta)
  $a = New-Object System.Collections.Generic.List[string]
  $a.Add('-NoProfile'); $a.Add('-ExecutionPolicy'); $a.Add('Bypass')
  if($Sta){ $a.Add('-STA') }
  $a.Add('-File'); $a.Add(('"' + $PSCommandPath + '"'))
  foreach($k in $script:OrigParams.Keys){
    $v = $script:OrigParams[$k]
    if($v -is [System.Management.Automation.SwitchParameter]){
      if($v.IsPresent){ $a.Add('-' + $k) }
    } else {
      $a.Add('-' + $k); $a.Add([string]$v)
    }
  }
  return $a.ToArray()
}

function Ensure-Sta {
  $ap = [System.Threading.Thread]::CurrentThread.GetApartmentState()
  if($ap -eq 'STA'){ return }
  $exe = (Get-Process -Id $PID).Path
  $env:FREEMEM_NO_RELAUNCH = '1'
  $p = Start-Process -FilePath $exe -ArgumentList (Get-RelaunchArgs -Sta) -Wait -PassThru
  exit $p.ExitCode
}

# ---------- Win32 ----------
if(-not ('FreeMemWin32' -as [type])){
  Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class FreeMemWin32 {
  [DllImport("user32.dll")] public static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
}
'@
}

function Get-ForegroundPid {
  try {
    $h = [FreeMemWin32]::GetForegroundWindow()
    if($h -eq [IntPtr]::Zero){ return 0 }
    $pid2 = 0
    [void][FreeMemWin32]::GetWindowThreadProcessId($h, [ref]$pid2)
    return [int]$pid2
  } catch { return 0 }
}

function Send-CtrlF1 {
  [FreeMemWin32]::keybd_event(0x11, 0, 0, [UIntPtr]::Zero)   # Ctrl down
  Start-Sleep -Milliseconds 60
  [FreeMemWin32]::keybd_event(0x70, 0, 0, [UIntPtr]::Zero)   # F1 down
  Start-Sleep -Milliseconds 110
  [FreeMemWin32]::keybd_event(0x70, 0, 2, [UIntPtr]::Zero)   # F1 up
  Start-Sleep -Milliseconds 40
  [FreeMemWin32]::keybd_event(0x11, 0, 2, [UIntPtr]::Zero)   # Ctrl up
}

# ---------- 白名单 ----------
function Normalize-ProcName {
  param([string]$Name)
  if(-not $Name){ return '' }
  $n = $Name.Trim().ToLower()
  if($n.EndsWith('.exe')){ $n = $n.Substring(0, $n.Length - 4) }
  return $n
}

function Read-Whitelist {
  if(-not (Test-Path $script:WhitelistPath)){ return $null }
  $out = New-Object System.Collections.Generic.List[string]
  try {
    foreach($line in (Get-Content -LiteralPath $script:WhitelistPath -Encoding UTF8 -ErrorAction Stop)){
      $t = $line.Trim()
      if(-not $t){ continue }
      if($t.StartsWith('#') -or $t.StartsWith(';')){ continue }
      $n = Normalize-ProcName $t
      if($n -and -not $out.Contains($n)){ $out.Add($n) }
    }
  } catch { }
  return $out.ToArray()
}

function Save-Whitelist {
  param([string[]]$Names)
  $tmp = New-Object System.Collections.Generic.List[string]
  foreach($n in $Names){ $v = Normalize-ProcName $n; if($v -and -not $tmp.Contains($v)){ $tmp.Add($v) } }
  $sorted = $tmp.ToArray() | Sort-Object
  $head = @(
    '# 游戏前内存清理 — 白名单',
    '# 一行一个进程名（写成 xxx.exe 也可以），# 开头是注释。',
    '# 在这里加名字 = 永远不会被结束；删掉 = 下次会被结束。',
    '# 图形界面重选：FreeMemForGame.ps1 -EditWhitelist',
    ''
  )
  Set-Content -LiteralPath $script:WhitelistPath -Value ($head + $sorted) -Encoding UTF8
  Write-Log ('白名单已保存: ' + $script:WhitelistPath) 'Green'
}

function Get-UiItems {
  param([hashtable]$ProtectedSet, [string[]]$ExtraNames)
  $map = @{}
  $sess = [int](Get-Process -Id $PID).SessionId
  foreach($p in (Get-Process -ErrorAction SilentlyContinue)){
    try {
      if($p.SessionId -ne $sess){ continue }
      $n = Normalize-ProcName $p.Name
      if(-not $n){ continue }
      if($ProtectedSet.ContainsKey($n)){ continue }
      if($n -like '*deepseek*'){ continue }
      if(-not $map.ContainsKey($n)){ $map[$n] = @{ Name = $n; MB = 0; Count = 0; Title = '' } }
      $map[$n].MB = $map[$n].MB + [int]($p.WS / 1MB)
      $map[$n].Count = $map[$n].Count + 1
      if(-not $map[$n].Title -and $p.MainWindowTitle){ $map[$n].Title = $p.MainWindowTitle }
    } catch { }
  }
  $out = @()
  foreach($v in ($map.Values | Sort-Object -Property MB -Descending)){
    $disp = $v.Name + '.exe   ' + $v.MB + ' MB'
    if($v.Count -gt 1){ $disp = $disp + '   (' + $v.Count + ' 个进程)' }
    if($v.Title){ $disp = $disp + '   — ' + $v.Title }
    $out += [pscustomobject]@{ Name = $v.Name; MB = $v.MB; Display = $disp }
  }
  if($ExtraNames){
    foreach($en in $ExtraNames){
      $n2 = Normalize-ProcName $en
      if(-not $n2){ continue }
      if($ProtectedSet.ContainsKey($n2)){ continue }
      if($map.ContainsKey($n2)){ continue }
      $out += [pscustomobject]@{ Name = $n2; MB = 0; Display = ($n2 + '.exe   (当前未运行 — 已在白名单里)') }
    }
  }
  return $out
}

function Show-WhitelistEditor {
  param([hashtable]$ProtectedSet, [string[]]$PresetKeep)
  try {
    Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    Add-Type -AssemblyName System.Drawing -ErrorAction Stop
  } catch {
    Write-Log '无法加载 WinForms，跳过勾选界面，改用内置推荐名单。' 'Yellow'
    return $null
  }
  $items = Get-UiItems -ProtectedSet $ProtectedSet -ExtraNames $PresetKeep
  if(-not $items -or $items.Count -eq 0){ return @() }

  $form = New-Object System.Windows.Forms.Form
  $form.Text = '游戏前内存清理 — 勾选要【保留】的程序（勾上 = 不杀）'
  $form.Size = New-Object System.Drawing.Size(820, 640)
  $form.StartPosition = 'CenterScreen'
  $form.TopMost = $true
  $form.MinimumSize = New-Object System.Drawing.Size(760, 480)

  $hint = New-Object System.Windows.Forms.Label
  $hint.Dock = 'Top'
  $hint.Height = 52
  $hint.Padding = New-Object System.Windows.Forms.Padding(10, 8, 10, 0)
  $hint.Text = '勾选 = 打游戏前保留（写入白名单）。不勾 = 会被结束。系统关键进程、安全软件、显卡/鼠标驱动、输入法、DeepSeek Harness 不在列表里，永远不杀。以后想改：FreeMemForGame.ps1 -EditWhitelist'

  $filter = New-Object System.Windows.Forms.TextBox
  $filter.Dock = 'Top'
  $filter.Height = 28
  $filter.Font = New-Object System.Drawing.Font('Consolas', 10)
  $filter.Text = ''

  $clb = New-Object System.Windows.Forms.CheckedListBox
  $clb.Dock = 'Fill'
  $clb.CheckOnClick = $true
  $clb.IntegralHeight = $false
  $clb.Font = New-Object System.Drawing.Font('Consolas', 10)

  $panel = New-Object System.Windows.Forms.Panel
  $panel.Dock = 'Bottom'
  $panel.Height = 48

  $btnOk = New-Object System.Windows.Forms.Button
  $btnOk.Text = '保存白名单并继续'
  $btnOk.Width = 170
  $btnOk.Left = 12
  $btnOk.Top = 8
  $btnOk.DialogResult = 'OK'

  $btnCancel = New-Object System.Windows.Forms.Button
  $btnCancel.Text = '取消'
  $btnCancel.Width = 96
  $btnCancel.Left = 192
  $btnCancel.Top = 8
  $btnCancel.DialogResult = 'Cancel'

  $btnAll = New-Object System.Windows.Forms.Button
  $btnAll.Text = '全部保留'
  $btnAll.Width = 96
  $btnAll.Left = 300
  $btnAll.Top = 8

  $btnNone = New-Object System.Windows.Forms.Button
  $btnNone.Text = '全部不保留'
  $btnNone.Width = 110
  $btnNone.Left = 404
  $btnNone.Top = 8

  $btnReset = New-Object System.Windows.Forms.Button
  $btnReset.Text = '恢复推荐'
  $btnReset.Width = 96
  $btnReset.Left = 522
  $btnReset.Top = 8

  $panel.Controls.Add($btnOk)
  $panel.Controls.Add($btnCancel)
  $panel.Controls.Add($btnAll)
  $panel.Controls.Add($btnNone)
  $panel.Controls.Add($btnReset)

  $form.Controls.Add($hint)
  $form.Controls.Add($filter)
  $form.Controls.Add($panel)
  $form.Controls.Add($clb)

  $state = @{}
  $shown = New-Object System.Collections.Generic.List[string]
  $lastFilter = ''

  $snapshot = {
    for($i = 0; $i -lt $clb.Items.Count; $i++){
      $n = $shown[$i]
      $state[$n] = [bool]$clb.GetItemChecked($i)
    }
  }

  $rebuild = {
    $q = $filter.Text.Trim().ToLower()
    $clb.Items.Clear()
    $shown.Clear()
    foreach($it in $items){
      if($q){
        $hay = $it.Display.ToLower()
        if($hay.IndexOf($q) -lt 0){ continue }
      }
      [void]$clb.Items.Add($it.Display)
      $shown.Add($it.Name)
      $idx = $clb.Items.Count - 1
      if($state.ContainsKey($it.Name)){ $keep = [bool]$state[$it.Name] }
      else { $keep = $false; foreach($pk in $PresetKeep){ if((Normalize-ProcName $pk) -eq $it.Name){ $keep = $true; break } } }
      $state[$it.Name] = $keep
      $clb.SetItemChecked($idx, $keep)
    }
  }

  $filter.Add_TextChanged(({ & $snapshot; & $rebuild }).GetNewClosure())

  $btnAll.Add_Click({ & $snapshot; foreach($k in @($state.Keys)){ $state[$k] = $true }; & $rebuild }.GetNewClosure())
  $btnNone.Add_Click({ & $snapshot; foreach($k in @($state.Keys)){ $state[$k] = $false }; & $rebuild }.GetNewClosure())
  $btnReset.Add_Click({
    & $snapshot
    foreach($k in @($state.Keys)){ $state[$k] = $false }
    foreach($pk in $PresetKeep){ $n = Normalize-ProcName $pk; if($state.ContainsKey($n)){ $state[$n] = $true } }
    & $rebuild
  }.GetNewClosure())

  & $rebuild

  $rv = $form.ShowDialog()
  $picked = @()
  if($rv -eq [System.Windows.Forms.DialogResult]::OK){
    & $snapshot
    foreach($k in $state.Keys){ if($state[$k]){ $picked += $k } }
  } else {
    $picked = $null
  }
  $form.Dispose()
  return $picked
}

# ---------- 进程筛选 ----------
function Get-ProtectSet {
  param([switch]$Aggressive)
  $set = @{}
  foreach($n in $HardProtected){
    $v = Normalize-ProcName $n
    if(-not $v){ continue }
    if($Aggressive -and $v -eq 'explorer'){ continue }
    $set[$v] = $true
  }
  return $set
}

function Get-SelfPids {
  $set = New-Object System.Collections.Generic.HashSet[int]
  [void]$set.Add($PID)
  $cur = $PID
  for($i = 0; $i -lt 4; $i++){
    $cim = Get-CimInstance Win32_Process -Filter ("ProcessId=" + $cur) -ErrorAction SilentlyContinue
    if(-not $cim){ break }
    $pp = [int]$cim.ParentProcessId
    if($pp -le 4){ break }
    [void]$set.Add($pp)
    $cur = $pp
  }
  $fg = Get-ForegroundPid
  if($fg -gt 0){ [void]$set.Add($fg) }
  return $set
}

function Test-SafeCandidate {
  param([string]$Name)
  foreach($s in $SafeList){ if((Normalize-ProcName $s) -eq $Name){ return $true } }
  foreach($pat in $SafeWildcards){ if($Name -like $pat){ return $true } }
  return $false
}

function Get-KillCandidates {
  param([string[]]$Whitelist, [hashtable]$ProtectedSet, [switch]$SafeMode, [switch]$Aggressive)
  $wl = @{}
  if($Whitelist){ foreach($w in $Whitelist){ $v = Normalize-ProcName $w; if($v){ $wl[$v] = $true } } }
  $self = Get-SelfPids
  $sess = [int](Get-Process -Id $PID).SessionId
  $out = @()
  foreach($p in (Get-Process -ErrorAction SilentlyContinue)){
    try {
      if($p.SessionId -ne $sess){ continue }
      if($self.Contains([int]$p.Id)){ continue }
      $n = Normalize-ProcName $p.Name
      if(-not $n){ continue }
      if($n -like '*deepseek*'){ continue }
      if($ProtectedSet.ContainsKey($n)){ continue }
      if($wl.ContainsKey($n)){ continue }
      if($SafeMode -and -not (Test-SafeCandidate $n)){ continue }
      $out += $p
    } catch { }
  }
  return $out
}

function Format-ProcessRow {
  param($P)
  $mb = 0
  try { $mb = [int]($P.WS / 1MB) } catch { }
  $t = ''
  try { if($P.MainWindowTitle){ $t = ' — ' + $P.MainWindowTitle } } catch { }
  return ('  ' + $P.Name + '  (pid ' + $P.Id + ', ' + $mb + ' MB)' + $t)
}

# ---------- Mem Reduct ----------
function Get-MemReductIni {
  $r = @{ Exists = $false; HotkeyEnable = $true; Hotkey = 0 }
  if(-not (Test-Path $MR_INI)){ return $r }
  $r.Exists = $true
  try {
    $txt = Get-Content -LiteralPath $MR_INI -Raw -Encoding UTF8 -ErrorAction Stop
    $m1 = [regex]::Match($txt, 'HotkeyCleanEnable\s*=\s*(\w+)')
    if($m1.Success){ $r.HotkeyEnable = ($m1.Groups[1].Value -notmatch 'false|0') }
    $m2 = [regex]::Match($txt, 'HotkeyClean\s*=\s*(\d+)')
    if($m2.Success){ $r.Hotkey = [int]$m2.Groups[1].Value }
  } catch { }
  return $r
}

function Wait-CleanSignal {
  param([int]$BaseFree, [double]$BaseCpu, [int]$TimeoutMs = 6500)
  $sw = [System.Diagnostics.Stopwatch]::StartNew()
  $peak = $BaseFree
  while($sw.ElapsedMilliseconds -lt $TimeoutMs){
    Start-Sleep -Milliseconds 250
    $f = Get-FreeMB
    if($f -gt $peak){ $peak = $f }
    $cpu = 0
    foreach($mx in @(Get-Process -Name memreduct -ErrorAction SilentlyContinue)){ try { $cpu = $cpu + $mx.TotalProcessorTime.TotalMilliseconds } catch { } }
    $dFree = $peak - $BaseFree
    $dCpu = $cpu - $BaseCpu
    if($dCpu -ge 25){
      return @{ Ok = $true; Ms = [int]$sw.ElapsedMilliseconds; DFree = $dFree; DCpu = [int]$dCpu; HasProc = [bool]$mr }
    }
  }
  $hasProc = [bool](Get-Process -Name memreduct -ErrorAction SilentlyContinue)
  return @{ Ok = $false; Ms = [int]$sw.ElapsedMilliseconds; DFree = ($peak - $BaseFree); DCpu = 0; HasProc = $hasProc }
}

function Invoke-HotkeyTry {
  $f0 = Get-FreeMB
  $c0 = 0
  foreach($mx in @(Get-Process -Name memreduct -ErrorAction SilentlyContinue)){ try { $c0 = $c0 + $mx.TotalProcessorTime.TotalMilliseconds } catch { } }
  Send-CtrlF1
  return Wait-CleanSignal -BaseFree $f0 -BaseCpu $c0 -TimeoutMs 6500
}

function Invoke-MemReduct {
  param([string]$Mode)
  $res = @{ Ok = $false; Mode = ''; Ms = 0; DFree = 0; Reason = '' }
  if(-not (Test-Path $MR_EXE)){
    $res.Reason = ('找不到 ' + $MR_EXE + '，跳过 Mem Reduct 清理')
    return $res
  }
  if(-not (Get-Process -Name memreduct -ErrorAction SilentlyContinue)){
    Write-Log 'Mem Reduct 没在运行，正在启动（继承本脚本的管理员权限）...' 'Yellow'
    $startErr = ''
    try { Start-Process -FilePath $MR_EXE -ErrorAction Stop } catch { $startErr = $_.Exception.Message }
    Start-Sleep -Seconds 4
    if(-not (Get-Process -Name memreduct -ErrorAction SilentlyContinue)){
      $res.Reason = 'Mem Reduct 没在运行且启动失败'
      if($startErr){ $res.Reason = $res.Reason + '（' + $startErr + '）' }
      $res.Reason = $res.Reason + '。请用管理员身份启动一次 Mem Reduct，或手动点托盘里的 Clean Memory。'
      return $res
    }
  }
  $ini = Get-MemReductIni
  $hotkeyUsable = ($Mode -ne 'CLI')
  if($hotkeyUsable -and $ini.Exists){
    if(-not $ini.HotkeyEnable){
      Write-Log '警告: memreduct.ini 里 HotkeyCleanEnable=false（热键清理被关掉），改走命令行降级。' 'Yellow'
      $hotkeyUsable = $false
    } elseif($ini.Hotkey -ne $MR_HOTKEY_MOD){
      Write-Log ('警告: memreduct.ini 里 HotkeyClean=' + $ini.Hotkey + ' 不是 Ctrl+F1(624)，先按 Ctrl+F1 试一次。') 'Yellow'
    }
  }
  if($hotkeyUsable){
    Write-Log '触发 Mem Reduct 热键 Ctrl+F1 ...' 'Gray'
    $w = Invoke-HotkeyTry
    if($w.Ok){
      $res.Ok = $true; $res.Mode = '热键 Ctrl+F1'; $res.Ms = $w.Ms; $res.DFree = $w.DFree
      return $res
    }
    Write-Log ('热键没有生效（' + $w.Ms + 'ms 内 memreduct 只用了 ' + [int]$w.DCpu + 'ms CPU，可用内存变了 ' + $w.DFree + ' MB）。') 'Yellow'
    if(Test-Admin){
      Write-Log '自愈: Mem Reduct 的清理需要管理员权限，把可能由普通权限启动的实例重启一次（继承本脚本的提权）...' 'Yellow'
      Get-Process -Name memreduct -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
      Start-Sleep -Seconds 1
      try { Start-Process -FilePath $MR_EXE -ErrorAction Stop } catch { }
      Start-Sleep -Seconds 4
      if(Get-Process -Name memreduct -ErrorAction SilentlyContinue){
        $w2 = Invoke-HotkeyTry
        if($w2.Ok){
          $res.Ok = $true; $res.Mode = '热键 Ctrl+F1（重启实例后）'; $res.Ms = $w2.Ms; $res.DFree = $w2.DFree
          return $res
        }
        Write-Log '重启 Mem Reduct（提权）之后热键仍然无效。' 'Yellow'
      }
    }
  }
  if($Mode -ne 'Hotkey'){
    $f0 = Get-FreeMB
    $c0 = 0
    foreach($mx in @(Get-Process -Name memreduct -ErrorAction SilentlyContinue)){ try { $c0 = $c0 + $mx.TotalProcessorTime.TotalMilliseconds } catch { } }
    Write-Log '降级: 以 /clean 参数启动 memreduct.exe（可能会多出一个 memreduct 进程）...' 'Gray'
    try { Start-Process -FilePath $MR_EXE -ArgumentList '/clean' -ErrorAction Stop } catch { }
    $w3 = Wait-CleanSignal -BaseFree $f0 -BaseCpu $c0 -TimeoutMs 6000
    if($w3.Ok){
      $res.Ok = $true; $res.Mode = '命令行 /clean'; $res.Ms = $w3.Ms; $res.DFree = $w3.DFree
      return $res
    }
  }
  $res.Reason = '热键与命令行都没能让 Mem Reduct 真正清理（判据: memreduct 进程 CPU 时间 +25ms；可用内存变化不算数，避免内存漂移误判）'
  return $res
}

# ---------- 主流程 ----------
$admin = Test-Admin
$noRelaunch = ($env:FREEMEM_NO_RELAUNCH -eq '1')
$needUi = $EditWhitelist.IsPresent
if(-not $EditWhitelist -and -not $InitWhitelist -and -not (Test-Path $script:WhitelistPath) -and -not $Preview){ $needUi = $true }
if($Preview -and -not (Test-Path $script:WhitelistPath)){ $needUi = $false }

$protectSet = Get-ProtectSet -Aggressive:$Aggressive

# 1) -InitWhitelist
if($InitWhitelist){
  Save-Whitelist -Names $RecommendedKeep
  Write-Log ('已按推荐名单生成白名单（不改动就永远不再弹窗）。想重选: FreeMemForGame.ps1 -EditWhitelist') 'Cyan'
  exit 0
}

# 2) 提权（除 Preview / 白名单编辑 / 明确禁止）
if(-not $admin -and -not $Preview -and -not $EditWhitelist -and -not $NoElevate -and -not $noRelaunch){
  Write-Log '需要管理员权限来结束提权进程，正在请求 UAC ...' 'Yellow'
  $exe = (Get-Process -Id $PID).Path
  $env:FREEMEM_NO_RELAUNCH = '1'
  try {
    $p = Start-Process -FilePath $exe -ArgumentList (Get-RelaunchArgs) -Verb RunAs -Wait -PassThru -ErrorAction Stop
    exit $p.ExitCode
  } catch {
    Write-Log '提权被取消或失败（UAC 没点是）。可以先用 -Preview 看看会杀谁，再决定。' 'Red'
    exit 2
  }
}

# 3) STA + 白名单编辑器
$presetKeep = $RecommendedKeep
if(Test-Path $script:WhitelistPath){
  $existing = Read-Whitelist
  if($existing -and $existing.Count -gt 0){ $presetKeep = $existing }
}
if($needUi){
  Ensure-Sta
  Write-Log '第一次使用：请勾选要【保留】的程序（勾上 = 不杀）。' 'Cyan'
  $picked = Show-WhitelistEditor -ProtectedSet $protectSet -PresetKeep $presetKeep
  if($null -eq $picked){
    Write-Log '已取消，什么都没做。' 'Yellow'
    exit 2
  }
  Save-Whitelist -Names $picked
  if($EditWhitelist){ exit 0 }
}

$whitelist = Read-Whitelist
if($null -eq $whitelist){
  Write-Log '还没有 whitelist.txt，先按内置推荐名单走（只影响本次）。' 'Yellow'
  $whitelist = $RecommendedKeep
} else {
  Write-Log ('白名单: ' + $whitelist.Count + ' 项 (' + $script:WhitelistPath + ')') 'DarkGray'
}

# 4) 预览
$candidates = Get-KillCandidates -Whitelist $whitelist -ProtectedSet $protectSet -SafeMode:$Safe -Aggressive:$Aggressive
if($Preview){
  Write-Log '' 'Gray'
  Write-Log ('=== 预览: 将要结束 ' + $candidates.Count + ' 个进程 (模式: ' + $(if($Safe){'保守'}elseif($Aggressive){'激进'}else{'中等'}) + ') ===') 'Cyan'
  $sumMB = 0
  foreach($p in ($candidates | Sort-Object -Property WS -Descending)){ $sumMB += [int]($p.WS / 1MB); Write-Log (Format-ProcessRow $p) 'Gray' }
  Write-Log ('  合计约 ' + $sumMB + ' MB 工作集') 'Gray'
  Write-Log ('当前可用内存: ' + (Get-FreeMB) + ' MB') 'Gray'
  Write-Log '（-Preview 不会结束任何进程，也不会调用 Mem Reduct）' 'DarkGray'
  exit 0
}

# 5) 倒计时
if(-not $NoWait){
  Write-Log '' 'Gray'
  for($i = 3; $i -ge 1; $i--){
    Write-Log ('  ' + $i + ' 秒后开始清理（Ctrl+C 取消）...') 'Yellow'
    Start-Sleep -Seconds 1
  }
}

$freeBefore = Get-FreeMB
$beforeText = '可用内存(开始前): ' + $freeBefore + ' MB'
Write-Log ('==== 开始 ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + ' ====') 'Cyan'
Write-Log $beforeText 'Gray'

# 6) 结束进程
Write-Log '' 'Gray'
Write-Log ('--- 1/2 结束 ' + $candidates.Count + ' 个后台进程 ---') 'Cyan'
$killed = 0
$failed = 0
$freedWS = 0
foreach($p in ($candidates | Sort-Object -Property WS -Descending)){
  $mb = 0
  try { $mb = [int]($p.WS / 1MB) } catch { }
  $nm = $p.Name
  $id = $p.Id
  try {
    Stop-Process -Id $id -Force -ErrorAction Stop
    $killed += 1
    $freedWS += $mb
    Write-Log ('  [OK]  ' + $nm + ' (pid ' + $id + ', ' + $mb + ' MB)') 'Green'
  } catch {
    $msg = $_.Exception.Message
    if($msg -match '找不到|does not exist|cannot find|No process'){
      Write-Log ('  [已退出] ' + $nm + ' (pid ' + $id + ') 在我动手前自己退了') 'DarkGray'
    } else {
      $failed += 1
      Write-Log ('  [跳过] ' + $nm + ' (pid ' + $id + '): ' + $msg) 'DarkYellow'
    }
  }
}
Start-Sleep -Milliseconds 800
$freeAfterKill = Get-FreeMB

# explorer 被 -Aggressive 结束后拉起桌面
if($Aggressive){
  Start-Sleep -Seconds 2
  if(-not (Get-Process -Name explorer -ErrorAction SilentlyContinue)){
    Write-Log '重新拉起 explorer.exe ...' 'Yellow'
    try { Start-Process explorer.exe -ErrorAction Stop } catch { }
  }
}

# 7) Mem Reduct
$mrRes = $null
if($SkipMemReduct){
  Write-Log '' 'Gray'
  Write-Log '--- 2/2 Mem Reduct: 已按 -SkipMemReduct 跳过 ---' 'Yellow'
} else {
  Write-Log '' 'Gray'
  Write-Log '--- 2/2 Mem Reduct 清理 ---' 'Cyan'
  $mrRes = Invoke-MemReduct -Mode $Method
  if($mrRes.Ok){
    Write-Log ('  [OK] 方式=' + $mrRes.Mode + '  耗时=' + $mrRes.Ms + 'ms  可用内存 +' + $mrRes.DFree + ' MB') 'Green'
  } else {
    Write-Log ('  [失败] ' + $mrRes.Reason) 'Red'
    Write-Log '  → 手动方案: 右下角托盘里右键 Mem Reduct 图标 -> Clean Memory。' 'Yellow'
    Write-Log ('  → 若热键无效，检查 ' + $MR_INI + ' 里的 HotkeyCleanEnable / HotkeyClean(=624 表示 Ctrl+F1)。') 'Yellow'
  }
}

$freeAfter = Get-FreeMB
$total = $freeAfter - $freeBefore

# 8) 汇总
Write-Log '' 'Gray'
Write-Log '================ 结果 ================' 'Cyan'
Write-Log ('结束进程: ' + $killed + ' 个成功, ' + $failed + ' 个跳过, 工作集约 ' + $freedWS + ' MB') 'White'
if($mrRes){
  if($mrRes.Ok){ Write-Log ('Mem Reduct: 成功 (' + $mrRes.Mode + ', ' + $mrRes.Ms + 'ms, +' + $mrRes.DFree + ' MB)') 'White' }
  else { Write-Log 'Mem Reduct: 失败（见上面的提示）' 'Red' }
} else {
  Write-Log 'Mem Reduct: 已跳过' 'White'
}
Write-Log ('可用内存: ' + $freeBefore + ' MB -> ' + $freeAfter + ' MB   (净增 ' + $total + ' MB)') 'White'
Write-Log ('白名单: ' + $script:WhitelistPath + '   (改这里，或 -EditWhitelist)') 'DarkGray'
Write-Log '======================================' 'Cyan'

# 9) 写日志（保留最近 20 份）
try {
  if(-not (Test-Path $script:LogDir)){ New-Item -ItemType Directory -Path $script:LogDir -Force | Out-Null }
  $logName = (Get-Date -Format 'yyyyMMdd_HHmmss') + '.log'
  $logPath = Join-Path $script:LogDir $logName
  Set-Content -LiteralPath $logPath -Value ($script:LogBuf.ToArray()) -Encoding UTF8
  Write-Log ('日志: ' + $logPath) 'DarkGray'
  $all = @(Get-ChildItem -LiteralPath $script:LogDir -Filter '*.log' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime)
  if($all.Count -gt 20){
    $drop = $all[0..($all.Count - 21)]
    foreach($f in $drop){ Remove-Item -LiteralPath $f.FullName -Force -ErrorAction SilentlyContinue }
  }
} catch { }

exit 0
