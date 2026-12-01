param(
  [int]$SizeMB = 16384,
  [switch]$NoElevate
)
$ErrorActionPreference = 'Stop'
$log = Join-Path $PSScriptRoot 'set-result.log'
function L([string]$m) {
  $line = "{0} {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $m
  Add-Content -LiteralPath $log -Value $line -Encoding utf8
  Write-Host $line
}

$id = [Security.Principal.WindowsIdentity]::GetCurrent()
$isElevated = (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

if ((-not $isElevated) -and (-not $NoElevate)) {
  L ("not elevated -> relaunching with UAC, pid " + $PID)
  $argList = @('-NoProfile','-ExecutionPolicy','Bypass','-File', $PSCommandPath, '-SizeMB', $SizeMB, '-NoElevate')
  $p = Start-Process -FilePath 'pwsh' -Verb RunAs -Wait -PassThru -ArgumentList $argList
  L ("elevated child exit=" + $p.ExitCode)
  exit $p.ExitCode
}

try {
  $key = 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Memory Management'
  if ($SizeMB -lt 1024 -or $SizeMB -gt 262144) { L ("ABORT: SizeMB out of range: " + $SizeMB); exit 6 }
  $want = 'C:\pagefile.sys ' + $SizeMB + ' ' + $SizeMB
  L ("elevated=" + $isElevated + " user=" + $id.Name + " SizeMB=" + $SizeMB)
  if (-not $isElevated) { L 'ABORT: not elevated'; exit 2 }
  $prop = Get-ItemProperty -Path $key
  $old  = @($prop.PagingFiles)
  L ("old=" + ($old -join '; '))
  L ("AutomaticManagedPagefile=" + (Get-CimInstance Win32_ComputerSystem).AutomaticManagedPagefile)
  if ($old.Count -ne 1) { L 'ABORT: multiple pagefile entries, manual review needed'; exit 3 }
  $oldPath = ($old[0] -split '\s+')[0]
  $allow = ($oldPath -match '^[A-Za-z]:\\pagefile\.sys$')
  if (-not $allow) { L 'ABORT: unexpected old value (not C: pagefile, not known original)'; exit 4 }
  if ($old[0] -eq $want) {
    L 'already set, no write'
  } else {
    Set-ItemProperty -Path $key -Name PagingFiles -Value ([string[]]@($want)) -Type MultiString
    L ("wrote PagingFiles=" + $want)
  }
  $after = @((Get-ItemProperty -Path $key).PagingFiles)
  L ("after=" + ($after -join '; '))
  if ($after.Count -ne 1 -or $after[0] -ne $want) { L 'FAIL: readback mismatch'; exit 5 }
  L ("CrashDumpEnabled=" + ((Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\CrashControl').CrashDumpEnabled))
  L 'RESULT=OK (reboot required)'
  exit 0
} catch {
  L ("ERROR: " + $_.Exception.Message)
  exit 1
}
