# install_codex_automation.ps1 - 一键把 OEM 投流日报/周报注册为「Codex 自动化」（侧边栏「已安排」）
# Author: Kirin (github.com/ruiyukirin)
#
# 说明：
#   在 Codex 的 automations 目录（~/.codex/automations/）新建一个自动化任务，让日报/周报出现在
#   Codex 侧边栏「已安排」中，可在 UI 里随时改时间/暂停/删除。
#   与 Windows 计划任务（setup_schedule.ps1）二选一，避免重复执行。
#
# 用法：
#   powershell -ExecutionPolicy Bypass -File <repo>\scripts\install_codex_automation.ps1              # 日报，默认取 config.json 的 daily_time（缺省 13:00）
#   powershell -ExecutionPolicy Bypass -File <repo>\scripts\install_codex_automation.ps1 -Time "08:00" -Name "我的日报"
#   powershell -ExecutionPolicy Bypass -File <repo>\scripts\install_codex_automation.ps1 -Weekly      # 周报，默认取 weekly_time（缺省 10:00）+ weekly_day（缺省 MON）
#   powershell -ExecutionPolicy Bypass -File <repo>\scripts\install_codex_automation.ps1 -Weekly -Time "09:00" -Day "FRI"
#   powershell -ExecutionPolicy Bypass -File <repo>\scripts\install_codex_automation.ps1 -DryRun      # 只预览不创建
#
# 参数：
#   -Time   运行时间（HH:mm）；日报默认取 config.json 的 schedule.daily_time（缺省 13:00），周报默认取 schedule.weekly_time（缺省 10:00）
#   -Day    仅周报：运行星期（MON/TUE/WED/THU/FRI/SAT/SUN），默认取 schedule.weekly_day（缺省 MON）
#   -Name   自动化名称，默认 "OEM投流日报" / "OEM投流周报"
#   -Model  Codex 模型，默认 deepseek-v4-flash（可在 UI 里改）
#   -Weekly 注册周报（否则注册日报）
#   -DryRun 只打印将写入的内容，不实际创建
param(
    [string]$Time = "",
    [string]$Day = "",
    [string]$Name = "",
    [string]$Model = "deepseek-v4-flash",
    [switch]$Weekly,
    [switch]$DryRun
)

$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot   # <repo> = 本文件所在 scripts\ 的上级目录

# 1) 读取 config.json 的 schedule（若存在）
$sched = $null
$cfgPath = Join-Path $root "config.json"
if (Test-Path $cfgPath) {
    try {
        $cfg = Get-Content $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json
        $sched = $cfg.schedule
    } catch { $sched = $null }
}

# 2) 确定运行时间 / 星期 / 名称 / 运行脚本
$day = ""
if ($Weekly) {
    if (-not $Name) { $Name = "OEM投流周报" }
    if (-not $Time) { $Time = if ($sched -and $sched.weekly_time) { [string]$sched.weekly_time } else { "10:00" } }
    if (-not $Day)  { $Day  = if ($sched -and $sched.weekly_day) { [string]$sched.weekly_day } else { "MON" } }
    $day = $Day.ToUpper()
    if ($day -notmatch '^(MON|TUE|WED|THU|FRI|SAT|SUN)$') {
        Write-Host "[install_codex_automation] 星期应为 MON/TUE/WED/THU/FRI/SAT/SUN，收到：$Day"
        exit 1
    }
    $runner = Join-Path $root "scripts\weekly_report.ps1"
} else {
    if (-not $Name) { $Name = "OEM投流日报" }
    if (-not $Time) { $Time = if ($sched -and $sched.daily_time) { [string]$sched.daily_time } else { "13:00" } }
    $runner = Join-Path $root "scripts\daily_report.ps1"
}

if ($Time -notmatch '^([01]?\d|2[0-3]):[0-5]\d$') {
    Write-Host "[install_codex_automation] 时间格式应为 HH:mm（如 13:00），收到：$Time"
    exit 1
}
$hour, $minute = $Time.Split(":")

# 3) rrule
if ($Weekly) {
    $rrule = "RRULE:FREQ=WEEKLY;BYDAY={0};BYHOUR={1};BYMINUTE={2}" -f $day, ([int]$hour), ([int]$minute)
} else {
    $rrule = "RRULE:FREQ=DAILY;BYHOUR={0};BYMINUTE={1}" -f ([int]$hour), ([int]$minute)
}

# 4) 提示词
$cmdLine = "powershell -ExecutionPolicy Bypass -File $runner"
$backtick = [string][char]96
if ($Weekly) {
    $prompt = "运行投流周报任务（douyin-oem-touliu-report 技能）：执行命令 " + $backtick + $cmdLine + $backtick + "。脚本会自动计算上周日（本周一运行时，上周日 = 今天 - 1），基于 history/metrics_history.json 与 archive/ 数据生成周报 docx 到 " + $root + "\报告，并发送成功/失败通知邮件。执行完成后简要汇报：是否成功、周报文件路径、本周核心结论摘要；若失败，给出错误摘要与建议。"
} else {
    $prompt = "运行投流日报任务（douyin-oem-touliu-report 技能）：执行命令 " + $backtick + $cmdLine + $backtick + "。它会自动采集昨天（前一天）的抖音三源数据（客资中心/计划级投放明细/视频分析）、分析并生成 docx 日报到 " + $root + "\报告，同时发送成功/失败通知邮件。执行完成后简要汇报：是否成功、报告文件路径、核心指标摘要（消耗/转化/留资）；若失败，给出错误摘要与建议。若采集环节需要登录或验证码，明确提示需要人工介入并停在等待，不要反复重试。"
}

# 5) 唯一 id 与目标目录
$baseId = if ($Weekly) { "oem-touliu-weekly" } else { "oem-touliu-daily" }
$id = $baseId
$codexHome = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $env:USERPROFILE ".codex" }
$autoRoot = Join-Path $codexHome "automations"
$i = 2
while (Test-Path (Join-Path $autoRoot $id)) { $id = "$baseId-$i"; $i++ }
$dir = Join-Path $autoRoot $id
$tomlPath = Join-Path $dir "automation.toml"
$ms = [DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()

# 6) TOML 内容（prompt 里的反斜杠需转义成 \\）
$promptToml = $prompt.Replace("\", "\\")
$lines = @(
    "version = 1",
    "id = `"$id`"",
    "kind = `"cron`"",
    "name = `"$Name`"",
    "prompt = `"$promptToml`"",
    "status = `"ACTIVE`"",
    "rrule = `"$rrule`"",
    "model = `"$Model`"",
    "reasoning_effort = `"high`"",
    "execution_environment = `"local`"",
    "target = { type = `"projectless`" }",
    "cwds = [`"~`"]",
    "created_at = $ms",
    "updated_at = $ms"
)
$content = $lines -join "`r`n"

if ($DryRun) {
    Write-Host "[install_codex_automation] (DryRun) 将写入：$tomlPath"
    Write-Host "-----"
    Write-Host $content
    Write-Host "-----"
    exit 0
}

New-Item -ItemType Directory -Force -Path $dir | Out-Null
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($tomlPath, $content, $utf8NoBom)

Write-Host "[install_codex_automation] 已创建自动化：$Name（id=$id）"
Write-Host "  运行时间：$Time（rrule: $rrule）"
Write-Host "  配置文件：$tomlPath"
Write-Host ""
Write-Host "下一步："
Write-Host "  1) 打开 Codex，在侧边栏「已安排」中查看该任务；如未出现，重启 Codex。"
Write-Host "  2) 在 UI 里可直接修改时间、暂停或删除。"
Write-Host "  3) 重要：与 Windows 计划任务（setup_schedule.ps1）二选一，避免重复执行；"
Write-Host "     若改用 Codex 自动化，请把 config.json 里对应的 _enabled 设为 false，"
Write-Host "     并重跑 setup_schedule.ps1 删除旧的计划任务。"