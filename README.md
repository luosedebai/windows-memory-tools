# Windows 内存工具：占用报告、游戏前释放、页面文件

三个各自独立、都能单独使用的 PowerShell 工具：内存占用采样报告、游戏前释放内存、页面文件设置与查询。三块互不依赖，可以只拿走其中一个目录。

## 功能

### 1. `memory-report/` — 内存占用采样报告

- 连续采样 N 次（默认 5 次、每 2 秒一次），生成 `.docx` 报告 + 同名 `.csv` 原始数据。
- 报告五节：检查概要（内存总量、内存条、页面文件）、占用率统计（平均/最高/最低、采样期间变化）、采样明细、占用最高的 12 个进程、结论与建议（峰值 ≥85% 判为偏高）。
- `-Detailed`：列出全部进程（本机实测 363 个），报告转 A4 横向、9 列，并额外输出 `..._进程明细.csv`。
- 三个口径都给了：**工作集**（任务管理器「内存」那一列）、**私有内存**（扣掉共享部分，看泄漏更准）、**峰值工作集**（启动以来最高）。

### 2. `free-memory/` — 游戏前释放内存

- 结束白名单之外的后台进程，再让 Mem Reduct 清一波，最后报告实测省下多少 MB。
- 系统关键进程、安全软件、显卡与鼠标驱动、输入法、Mem Reduct 自己、以及 DSH 自身一律硬保护（写死在脚本里，白名单也解不开）。
- `-Preview` 只列会结束谁；`-Safe` 保守档；`-Aggressive` 连 explorer 一起关；`-EditWhitelist` 图形重选白名单。
- Mem Reduct 只有管理员实例才会真正清理：热键没反应时脚本会把它结束、以管理员权限重启再试（自愈）。
- 判断"到底清没清"看的是 Mem Reduct 进程的 CPU 时间增量，**不看可用内存**——刚杀完进程时可用内存本来就会虚高。

### 3. `pagefile/` — 页面文件设置与查询

- `Set-Pagefile.ps1`：把 C 盘页面文件设为固定大小（初值 = 最大值），`-SizeMB` 范围 1024–262144；自动提权；写注册表 `PagingFiles`（REG_MULTI_SZ）并回读校验。
- `Verify-Pagefile.ps1`：读注册表与系统信息，打印物理内存、提交上限、页面文件配置、现有文件、崩溃转储设置。
- 退出码：2 未提权、3 存在多条页面文件条目、4 旧值不符合预期、5 回读不一致。

## 用法

```powershell
# 1) 报告：双击 一键运行.cmd / 一键详细运行.cmd，或
.\Check-Memory.ps1 -Samples 30 -IntervalSeconds 5 -NoOpen
.\Check-Memory.ps1 -Detailed
.\Check-Memory.ps1 -Samples 60 -IntervalSeconds 30     # 采 30 分钟抓泄漏

# 2) 游戏前清理：双击 游戏前内存清理.bat，或
.\FreeMemForGame.ps1 -Preview
.\FreeMemForGame.ps1
.\FreeMemForGame.ps1 -EditWhitelist

# 3) 页面文件：管理员
.\Set-Pagefile.ps1 -SizeMB 16384
.\Verify-Pagefile.ps1
```

## 环境与安装

Windows 10/11。

- 报告工具：系统自带 PowerShell 5.1 即可，双击路径走的就是 5.1。
- 释放内存：推荐 PowerShell 7（`.bat` 先找 `pwsh`，找不到退回 5.1）；每次运行弹一次 UAC；Mem Reduct 需自行安装。
- 页面文件：设置需要 UAC + 重启；`Verify-Pagefile.ps1` 要求 PowerShell 7（`#Requires -Version 7`），5.1 下会因中文编码直接解析失败。

## 配置

- `free-memory/whitelist.txt`：进程名级白名单，一行一个（`.exe` 可写可不写），`#` 开头为注释；写进去就永不被结束。
- 环境变量 `MEMREDUCT_EXE`：Mem Reduct 可执行文件位置，默认 `%ProgramFiles%\Mem Reduct\memreduct.exe`。
- 报告参数：`-Samples`、`-IntervalSeconds`、`-OutDir`（默认 `报告\`）、`-Detailed`、`-NoOpen`。
- 页面文件参数：`-SizeMB`；`-NoElevate` 用于内部/调试，不自动提权。
- 生成的 `报告\`、`logs\`、`*.log` 都已在 `.gitignore` 中排除。

## 已知问题

- 「释放内存」只是把可回收的空闲页还给系统，物理内存总量不会变大，帧数也不会因此提高；报告里的数字是实测差值，不是承诺。
- Mem Reduct 是第三方 GPL-3.0 软件，本仓库不附带也不分发；不装就只能用"结束白名单外进程"这半功能。
- `.docx` 是脚本自己拼的 OOXML，**生成不需要装 Word**；只有"自动打开"那一步需要系统里有能打开 docx 的程序，用 `-NoOpen` 可跳过。
- 页面文件改动要重启才生效；重启前旧配置仍在用。存在多条页面文件条目时脚本直接拒绝（退出码 3），需手工处理。
- 少数机器读不到内存条型号，报告里那一行可能为空，不影响其它数据。
- 只做了 Windows，没有 Linux/macOS 版本，也没有做计划任务。
- `-Aggressive`（结束 explorer）从未实际执行过；"提权 + 批量结束进程"也没有作为一次完整流程跑过（提权那次用的是覆盖全部进程的白名单，实际 0 杀）。
