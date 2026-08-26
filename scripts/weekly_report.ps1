# OEM 投流周报定时任务 - 每周一 10:00 跑上周的周报
# 由 Windows Task Scheduler 调度。手动调用：
#   powershell -ExecutionPolicy Bypass -File D:\AIxiangmu\codex\touliu\scripts\weekly_report.ps1
$ErrorActionPreference = "Stop"

$root = "D:\AIxiangmu\codex\touliu"
$py   = "C:\Users\yuqil\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
$log  = Join-Path $root "runtime\weekly.log"
$lock = Join-Path $root "runtime\weekly.lock"

# 记录开始
$ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
Add-Content -Path $log -Value "[$ts] 周报定时任务启动"

# 检查锁文件（上次跑仍在跑则跳过）
if (Test-Path $lock) {
    $age = (Get-Date) - (Get-Item $lock).LastWriteTime
    if ($age.TotalMinutes -lt 120) {
        $ageStr = "{0:N0}" -f $age.TotalMinutes
        Add-Content -Path $log -Value ("  检测到运行中锁文件（年龄 " + $ageStr + " 分钟）、跳过本次运行")
        & $py (Join-Path $root "scripts\notify.py") failure "lock-skipped" ("周报：上一轮任务仍在运行（锁文件年龄 " + $ageStr + " 分钟），本次跳过")
        exit 0
    } else {
        Add-Content -Path $log -Value ("  检测到残留锁文件（年龄 " + ("{0:N0}" -f $age.TotalMinutes) + " 分钟）、覆盖并继续")
    }
}

# 创建新锁
Set-Content -Path $lock -Value ("pid=$PID`ntime=" + (Get-Date -Format "yyyy-MM-dd HH:mm:ss"))

try {
    # 计算上周日（今天是周一，所以上周日 = 今天 - 1）
    $lastSunday = (Get-Date).AddDays(-1).ToString("yyyy-MM-dd")
    Add-Content -Path $log -Value "  本次周报结束日期（上周日）：$lastSunday"

    # 调用 weekly_report.py
    $runOutput = & $py (Join-Path $root "scripts\weekly_report.py") --week-end $lastSunday 2>&1
    $runOutput | ForEach-Object { Add-Content -Path $log -Value "  $_" }

    $ts2 = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $exitCode = $LASTEXITCODE

    if ($exitCode -eq 0) {
        Add-Content -Path $log -Value "  通知：发送成功邮件"
        & $py (Join-Path $root "scripts\notify.py") success $lastSunday ("周报已生成（上周日 = " + $lastSunday + "）")
    } else {
        Add-Content -Path $log -Value "  通知：发送失败邮件（退出码 $exitCode）"
        $tail = Get-Content $log -Tail 30
        $summary = "weekly_report.py 退出码 $exitCode"
        $tail | & $py (Join-Path $root "scripts\notify.py") failure $lastSunday $summary
    }

    Add-Content -Path $log -Value "[$ts2] 周报定时任务结束，退出码 $exitCode"
    exit $exitCode
} finally {
    Remove-Item $lock -ErrorAction SilentlyContinue
}