# OEM 投流日报定时任务 - 每天 10:00 跑前一天的报告
# Author: Kirin (github.com/ruiyukirin)
# 由 Windows Task Scheduler 调度。手动调用：
#   powershell -ExecutionPolicy Bypass -File <repo>\scripts\daily_report.ps1
$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot   # 自动定位 <repo>（本文件位于 <repo>\scripts\）
$py  = "python"   # 如使用虚拟环境，请改为 venv 的 python 路径
$log = Join-Path $root "runtime\daily.log"
$lock = Join-Path $root "runtime\pipeline.lock"
$dataDir = Join-Path $root "数据"
$reportDir = Join-Path $root "报告"

# 记录开始
$ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
Add-Content -Path $log -Value "[$ts] 定时任务启动"

# 检查锁文件（上次跑仍在跑则跳过）
if (Test-Path $lock) {
    $age = (Get-Date) - (Get-Item $lock).LastWriteTime
    if ($age.TotalMinutes -lt 120) {
        Add-Content -Path $log -Value "  检测到运行中锁文件（年龄 $("{0:N0}" -f $age.TotalMinutes) 分钟）、跳过本次运行"
        # 锁跳过也算"未跑"，发一封通知
        & $py (Join-Path $root "scripts\notify.py") failure "lock-skipped" "上一轮任务仍在运行（锁文件年龄 $("{0:N0}" -f $age.TotalMinutes) 分钟），本次跳过"
        exit 0
    }
}

# 计算前一天日期
$yesterday = (Get-Date).AddDays(-1).ToString("yyyy-MM-dd")
Add-Content -Path $log -Value "  本次报告日期：$yesterday"

# 调用 run.py
$runOutput = & $py (Join-Path $root "scripts\run.py") --date $yesterday 2>&1
$runOutput | ForEach-Object { Add-Content -Path $log -Value "  $_" }

$ts2 = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
$exitCode = $LASTEXITCODE

if ($exitCode -eq 0) {
    # 成功：直接给 Python 传日期，让 Python 自己拼路径
    Add-Content -Path $log -Value "  通知：发送成功邮件"
    "" | & $py (Join-Path $root "scripts\notify.py") success $yesterday

} else {
    # 失败：附上日志末尾 30 行，发送失败邮件
    Add-Content -Path $log -Value "  通知：发送失败邮件（退出码 $exitCode）"
    $tail = Get-Content $log -Tail 30
    $summary = "run.py 退出码 $exitCode"
    $tail | & $py (Join-Path $root "scripts\notify.py") failure $yesterday $summary
}

Add-Content -Path $log -Value "[$ts2] 定时任务结束，退出码 $exitCode"
exit $exitCode
