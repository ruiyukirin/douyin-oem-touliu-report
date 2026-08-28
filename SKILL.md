---
name: douyin-oem-touliu-report
description: 采集抖音来客与巨量本地推三源投流数据，计算指标并生成 OEM 投流日报 docx。适用于抖音本地推 / 千川的代运营（OEM/贴牌）每日数据采集、深度分析与报告生成；不用于通用短视频数据分析或与 OEM 投流无关的报表。
metadata:
  short-description: 抖音本地推 OEM 投流日报自动化
  author: Kirin
---

# 抖音本地推 OEM 投流日报自动化

身份：数据分析师。目标：从三源采集当日投流数据，按既定口径计算指标，生成当日深度日报 docx，并（若环境有通知工具）推送结果。

## 一键全自动化（scripts/run.py）

```powershell
python scripts\run.py --date 2026-08-23
```

- **推荐用法**：`run.py` 一条命令跑完：阶段 1 采集三源 → 阶段 2 归档 → 阶段 3 分析 → 阶段 4 生成 docx 报告
- 落盘：`data/客资中心_2026-08-23.xlsx`、`data/计划级投放明细_2026-08-23.xlsx`、`data/视频分析_2026-08-23.xlsx`、`report/OEM投流数据日报_08.23.docx`
- 归档：`archive/2026-08-23/` 三份 xlsx
- 报告 docx：6 个表格（核心结论、8 天指标对比、环节流转、意向维度、素材标题、线索跟进）

### 推荐 vs 手工拆解

| 阶段 | 推荐 (`run.py`) | 手工拆解 |
|------|----------|----------|
| 采集 | ✅ 一条命令 | `python scripts\collect.py --browser edge --collect --date 2026-08-23` |
| 分析 | ✅ 自动 | `python scripts\analyze.py --date 2026-08-23 --data-dir data --out out\analysis.json` |
| 报告 | ✅ 自动 | `python scripts\build_report.py --analysis out\analysis.json --out report\OEM投流数据日报_08.23.docx` |

## 固定背景（占位符，请在 config.json 配置）

- 主体：通过 `config.json` 的 `company` 字段配置
- 广告主 ID：`config.json` 的 `advid` 字段
- 组织 ID：`config.json` 的 `groupid` 字段
- 主口径：在 `config.json` 的 `report_subtitle` 中描述
- 数据周期：报告主体日 = 前一日数据，对比前两天
- 配置：`config.json`（URL、目录、阈值）；历史指标库：`history/metrics_history.json`
- 导出记录页 URL：`config.json` 的 `urls.leads_export`（格式 `https://life.douyin.com/p/fulfillsettle/export_records/<TYPE_ID>?groupid=...&life_biz_view_id=...`，从浏览器导出记录页地址栏复制）

## 数据源与唯一登录入口

三源全部从抖音来客这一个入口进入，只登录一次，**不直接打开巨量本地推网址**：

- 登录入口：见 `config.json` 的 `urls.operation`
- 客资中心：登录页里点左侧「客资中心」进入。
- 计划级投放数据：回首页点「营销推广 → 本地推」，选总部账户后「确认前往」进入巨量本地推，再进「数据 → 标准投放」。
- 视频分析：巨量本地推里进「视频分析」，在「详细数据」层级内选日期。

| 数据源 | 落盘文件 |
| --- | --- |
| 客资中心（线索级） | `客资中心_YYYY-MM-DD.xlsx` |
| 计划级投放数据 | `计划级投放明细_YYYY-MM-DD.xlsx` |
| 视频分析（素材级） | `视频分析_YYYY-MM-DD.xlsx` |

浏览器采集由本项目内的 `scripts/collect.py` 完成：它用本机 Edge（Microsoft Edge）打开持久化浏览器档案，第一次运行只需输入手机号 + 验证码登录，之后复用登录态，不依赖外部浏览器。**不要直接用巨量本地推网址，所有入口都从抖音来客登录一次。**

## 采集流程（scripts/collect.py）

**自动化采集**（推荐走 `run.py` 一条命令；也可以直接调 `collect.py`）：

```powershell
python scripts\collect.py --browser edge --collect --date 2026-08-21
```

## 指标计算与报告生成

```powershell
python scripts\analyze.py --date 2026-08-20 --data-dir data --out out\analysis.json
python scripts\build_report.py --analysis out\analysis.json --out report\OEM投流数据日报_8.20.docx
```

- `--date` 是报告主体日（前一日）；历史默认从 `history/metrics_history.json` 读取，分析后自动回写。
- `analyze.py` 只做确定性计算：指标、环比、异常、线索分桶、P0 候选、素材排名、集中度与钱效错配。
  - 告警趋势化：单日波动标「观察（OBSERVE）」，连续 2 日升 P1，连续 3 日及以上升 P0；`config.json` 阈值只作辅助参考。
  - 素材钱效错配：计算每条素材 `|消耗占比 - 转化占比|`，超过 `material_mismatch`（默认 0.25）且「烧钱多、转化少」时标记异常。
- `build_report.py` 复刻 A4 版式（红头 `C0392B`、斑马纹 `F5F6FA`、告警行 `FDEAEA`、核心结论左蓝线），生成规则初稿。
  - 行动建议条件化：不再硬编码降价/提价幅度；连续超线才给具体比例，单日波动先观察、强调学习期待稳。
  - 默认在标题区标注「状态：草稿 · 待人工复核后发布」，作为发布门禁。

## 运行管线（scripts/run.py）

阶段流程：
1. **阶段 1：采集三源** — 调 `collect.py --collect --date`
2. **阶段 2：归档** — 复制 3 份 xlsx 到 `archive/<date>/`，已存在则跳过
3. **阶段 3：分析** — 调 `analyze.py` 生成 `out/analysis.json`
4. **阶段 4：报告** — 调 `build_report.py` 生成 `report/OEM投流数据日报_MM.DD.docx`

- 运行锁：项目 `runtime/pipeline.lock` 防止并发覆盖；锁文件超过 1 小时按残留处理并覆盖。
- 运行日志：`runtime/run.log` 记录 start / end / 状态 / 落盘文件。
- 原始文件归档：把三份源 xlsx 复制到 `archive/YYYY-MM-DD/`，不覆盖数据目录原文件，便于回查。

## 定时任务与邮件通知

### 定时任务（每天 13:00 自动跑前一天）

入口：`scripts\daily_report.ps1`（由 `scripts\run_daily_hidden.vbs` 隐藏窗口静默启动，不弹黑窗口）

```powershell
# 查看任务
schtasks /query /tn "OEM投流日报" /v /fo list

# 手动触发（立即模拟一次定时任务）
powershell -ExecutionPolicy Bypass -File <repo>\scripts\daily_report.ps1
wscript.exe <repo>\scripts\run_daily_hidden.vbs   # 静默版（无黑窗口）

# 重新创建任务（如需）
$Action = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "<repo>\scripts\run_daily_hidden.vbs"
$Trigger = New-ScheduledTaskTrigger -Daily -At "13:00"
$Principal = New-ScheduledTaskPrincipal -UserId "$env:USERNAME" -LogonType S4U -RunLevel Highest
$Settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable
Register-ScheduledTask -TaskName "OEM投流日报" -Action $Action -Trigger $Trigger -Principal $Principal -Settings $Settings -Force
```

- 任务名：`\OEM投流日报`
- 触发器：每天 13:00
- 静默：任务用 wscript.exe 隐藏窗口启动，不弹黑窗口；日志照常写 runtime\daily.log
- 锁文件 `runtime/pipeline.lock` 120 分钟内认为「上一轮还没跑完」，跳过本次并邮件告知
- 完整日志：`runtime\daily.log`

### 用 Codex 自动化调度（可选，替代 Windows 计划任务）

想让日报/周报出现在 Codex 侧边栏的「已安排」里、直接在 UI 改时间/暂停，可以用 Codex 自动化（automation）替代上面的 Windows 计划任务。**两种调度方式二选一，避免每天跑两次。**

方式一：一键注册（推荐）

```powershell
powershell -ExecutionPolicy Bypass -File <repo>\scripts\install_codex_automation.ps1                 # 默认取 config.json 的 schedule.daily_time（缺省 13:00）
powershell -ExecutionPolicy Bypass -File <repo>\scripts\install_codex_automation.ps1 -Weekly                     # 周报，默认每周一 config weekly_time（缺省 13:00）
powershell -ExecutionPolicy Bypass -File <repo>\scripts\install_codex_automation.ps1 -Time "08:00" -Name "我的日报"   # 自定义时间/名称
powershell -ExecutionPolicy Bypass -File <repo>\scripts\install_codex_automation.ps1 -DryRun         # 只预览不创建
```

脚本会在 `~\.codex\automations\` 下创建自动化，打开 Codex 后出现在「已安排」，之后可在 UI 直接改时间、暂停或删除。

方式二：在 Codex UI 手动创建

1. 侧边栏「已安排」→ 新建自动化；
2. 触发时间：日报选「每天」+ 时间（或填 `RRULE:FREQ=DAILY;BYHOUR=13;BYMINUTE=0`）；周报选「每周」+ 星期（如周一）+ 时间（或填 `RRULE:FREQ=WEEKLY;BYDAY=MON;BYHOUR=13;BYMINUTE=0`）；
3. 提示词填（日报）：

````
运行投流日报任务（douyin-oem-touliu-report 技能）：执行 PowerShell 命令 `powershell -ExecutionPolicy Bypass -File <repo>\scripts\daily_report.ps1`。它会自动采集昨天（前一天）的抖音三源数据（客资中心/计划级投放明细/视频分析）、分析并生成 docx 日报到 <repo>\报告，同时发送成功/失败通知邮件。执行完成后简要汇报：是否成功、报告文件路径、核心指标摘要（消耗/转化/留资）；若失败，给出错误摘要与建议。若采集环节需要登录或验证码，明确提示需要人工介入并停在等待，不要反复重试。
````

周报提示词：

````
运行投流周报任务（douyin-oem-touliu-report 技能）：执行 PowerShell 命令 `powershell -ExecutionPolicy Bypass -File <repo>\scripts\weekly_report.ps1`。脚本会自动计算上周日（本周一运行时，上周日 = 今天 - 1），基于 history/metrics_history.json 与 archive/ 数据生成周报 docx 到 <repo>\报告，并发送成功/失败通知邮件。执行完成后简要汇报：是否成功、周报文件路径、本周核心结论摘要；若失败，给出错误摘要与建议。
````

切换注意：

- Codex 自动化每次运行 = 一个 Codex 会话（消耗 token、需要 Codex 应用在运行）；Windows 计划任务免费、不依赖应用。
- 从计划任务切到 Codex 自动化：先删除旧的 Windows 计划任务（`schtasks /delete /tn "OEM投流日报" /f`、`schtasks /delete /tn "OEM投流周报" /f`），避免重复执行。

### 邮件通知（成功 / 失败 / 跳过）

模块：`scripts\notify.py`，从 `config\.env` 读取 QQ 邮箱 SMTP 凭据。

`config\.env` 内容（按需修改）：

```
QQ_SMTP_HOST=smtp.qq.com
QQ_SMTP_PORT=465
QQ_SMTP_USER=<your_email@qq.com>
QQ_SMTP_AUTH=<16位授权码>
QQ_SMTP_FROM_NAME=OEM投流日报
NOTIFY_TO=<recipient@example.com>
```

触发场景：

- **成功**：跑完后发邮件，主题 `[OEM投流日报] YYYY-MM-DD 已生成`
- **失败**：run.py 退出码非 0，发邮件，主题 `[OEM投流日报] YYYY-MM-DD 失败`，正文附 daily.log 末尾 30 行
- **跳过**：检测到锁文件 < 120 分钟，发邮件告知「上一轮还在跑，本次跳过」

CLI 手动测试：

```powershell
python scripts\notify.py success 2026-08-24
python scripts\notify.py failure 2026-08-24 "测试失败原因"
```

### ⚠️ 坑点记录

- **PowerShell 解析中文 ps1 必须带 UTF-8 BOM**，`daily_report.ps1` 文件开头有 BOM (`EF BB BF`)。
- **PowerShell stdout 是 GBK**，`notify.py` 里的 print 全部用 ASCII，避免 `'gbk' codec can't encode character` 异常。
- **QQ 邮箱 From 头必须 RFC 2047 编码** — 用 `email.utils.formataddr` + `email.header.Header`，否则会被 QQ 拒收（550 错误）。
- **daily.log 是混合编码**（PowerShell 写入 UTF-8，run.py 输出 GBK），邮件里附末尾 30 行时尝试 UTF-8 → GBK 回退。
- **凭据 .env 文件**在 `config/` 目录，独立于 `config.json`，不要提交到 git。

## 避坑规范（必须遵守）

- **不要绕过 picker 直接输入日期**：所有日期选择器都要先点开面板再双击目标日（间隔 5 秒，给 Vue/React picker state 同步时间）
- **不要把 picker 第一个匹配当正确**：双日同名时（如 8/23 与上周 7/23）取 `.nth(1)` 避免错位
- **不要用 `read_only=True` 读 xlsx**：用 openpyxl 普通模式
- **不要跳步**：leads 导出记录必须等「生成成功」状态，下到残留旧任务会失败
- **不要用 read_only**：picker 服务端可能延迟返回，用普通模式

## 边界与限制

| 日期 | 客资 | 计划 | 视频 | 报告 |
|------|------|------|------|------|
| 前 1-3 天 | ✅ | ✅ | ✅ | ✅ |
| 8 天左右 | ⚠️ picker 边界 | ⚠️ | ✅ | ⚠️ |
| 30 天以上 | ⚠️ 大概率 picker 可选但服务端没数据 | ⚠️ | ⚠️ | ⚠️ |

> **结论**：报告主体日 = 前一日（默认）。**前 3 天**全自动跑通。**8 天左右**开始 picker 边界紧张。**超过 30 天**需要手动选日期。

## 深度分析（LLM 复核出口）

脚本产出的叙事是初稿。发布前做人工/LLM 复核：

- 核心结论判断优先：先定性，再给关键数字，最后风险点。
- 每条波动走「波动 → 归因 → 业务解释 → 行动建议」。
- 双层留资口径：后台私信留资率 vs 客资端有效率，分开呈现并解释差异。
- 素材集中度预警：TOP1 消耗/转化占比高时，提示断崖风险并给 A/B 测试建议。
- P0 线索：结合跟进记录确认最高价值线索，给出回访时限。
- 行动建议 P0/P1/P2 必须带「动作 + 对象 + 参数 + 时限」。
- 禁止单指标下结论、禁止把量级稀释误报为质量下滑、禁止把周期性波动当异常、禁止只报风险不给动作。

## 周报（基于 history + archive 业务分析，不依赖浏览器）

触发时间：每周一 13:00（独立于日报时间，可在 config.json 的 weekly_time 单独调整）  
入口脚本：scripts\weekly_report.py  
入口 PS1：scripts\weekly_report.ps1（Windows 任务：OEM投流周报）  
数据来源：history\metrics_history.json（日级指标）+ archive\<date>\ 三类 xlsx（客资中心/视频分析/计划级）  
输出路径：报告\OEM投流周报_<start>_to_<end>.docx（如 OEM投流周报_2026-08-19_to_2026-08-25.docx）

### 一键跑周报

```powershell
python D:\AIxiangmu\codex\touliu\scripts\weekly_report.py --week-end 2026-08-25
```

`--week-end` 是上周日（YYYY-MM-DD），脚本自动算 [week_end-6, week_end] 7 天区间 + 上周 [week_end-13, week_end-7] 对照区间。

### 章节预览（12 章 · 抖音本地推负责人视角）

1. **本周定性（业务解释版）**：自动判定「量价齐升/齐跌/质量修复/平稳」+ 客资无效占比 + 钱效错配素材诊断
2. **预算执行**：周累计 + 日均 + 连续投放天数 + 风险提示
3. **核心指标速览**（表 1）：8 项核心 + 环比 + 健康线对照
4. **本周 vs 上周**（表 2）：6 指标周对比
5. **周内节奏（含业务解释）**：前低后高/前高后低/整体平稳 + 峰谷日期
6. **TOP 日 & 谷底日**（表 3）：含归因推测（周末人群精准度等）
7. **工作日 vs 周末**（表 4）：节奏差异对比
8. **素材表现 TOP 5**（表 5）：消耗/转化/CPL/5秒率/完播率/钱效错配
9. **客资质量分析**（表 6-8）：分类 + P0 候选名单 + 关键词 TOP（受限于原始数据是否填了搜索关键词）
10. **本周异常（带连续趋势）**（表 9）：4 列含「连续 2 周 / 新发」趋势标签
11. **下周行动（量化 + 时限）**（表 10）：P0/P1/P2 + 业务理由 + 时限
12. **附录：本周逐日明细**（表 11）：8 列 7 天逐日数据

### 依赖与限制

- 依赖 archive/YYYY-MM-DD/ 三类 xlsx + history；缺数据时 warning 不致命（除全缺外）
- 「搜索关键词 TOP」表依赖原始导出是否填写搜索关键词字段（实测 8 月份导出为空）
- 计划配额 history 不存，周报用「日均消耗」+「连续投放天数」评估执行

### 定时任务

```powershell
schtasks /create /tn "OEM投流周报" /tr "wscript.exe <repo>\scripts\run_weekly_hidden.vbs" /sc weekly /d MON /st 13:00
```

跟现有 OEM投流日报（每天13:00）并存。日志：runtime\weekly.log，锁文件：runtime\weekly.lock。同样用 wscript 静默启动，不弹黑窗口。