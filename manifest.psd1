@{
    ProjectName        = 'windows-memory-tools'
    Version            = '1.0.0'
    Description        = 'Three independent PowerShell tools: memory sampling report, pre-game memory release, pagefile setup and inspection.'
    Author             = 'luosedebai'
    License            = 'MIT'
    ProjectUri         = 'https://github.com/luosedebai/windows-memory-tools'
    PowerShellVersion  = '5.1'
    Platform           = 'Windows 10, Windows 11'
    EntryPoints        = @{
        'memory-report' = 'Check-Memory.ps1'
        'free-memory'   = 'FreeMemForGame.ps1'
        'pagefile'      = 'Set-Pagefile.ps1'
    }
    Files              = @(
        'memory-report/Check-Memory.ps1'
        'memory-report/一键运行.cmd'
        'memory-report/一键详细运行.cmd'
        'free-memory/FreeMemForGame.ps1'
        'free-memory/whitelist.txt'
        'free-memory/游戏前内存清理.bat'
        'pagefile/Set-Pagefile.ps1'
        'pagefile/Verify-Pagefile.ps1'
        'pagefile/设置页面文件大小.cmd'
        'pagefile/页面文件状态.cmd'
        'README.md'
        'LICENSE'
    )
}
