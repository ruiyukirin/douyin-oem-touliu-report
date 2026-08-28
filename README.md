# douyin-oem-touliu-report

> 抖音本地推 OEM 投流日报自动化：采集三源数据 → 计算指标 → 生成深度分析 docx → 邮件通知结果。

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Python 3.12+](https://img.shields.io/badge/python-3.12+-blue.svg)](https://www.python.org/)
[![Author: Kirin](https://img.shields.io/badge/Author-Kirin-blueviolet)](https://github.com/ruiyukirin)
## 这是什么

一个面向**抖音来客 / 巨量本地推**的 OEM 投流日报自动化项目。

每天 13:00 自动跑前一天的数据（时间可在 config.json 调整），输出：

- 📊 **3 份数据 xlsx**（客资中心、计划级投放明细、视频分析）
- 📄 **1 份日报 docx**（含 6 个表格：核心结论、8 天指标对比、环节流转、意向维度、素材标题、线索跟进）
- 📬 **邮件通知**（成功 / 失败均推送，含数据文件路径或日志末尾）

适用场景：抖音本地推 / 千川 / 巨量引擎的代运营（OEM/贴牌）场景，需要按日给客户出日报。

## ✨ 核心特性

| 特性 | 说明 |
|------|------|
| 🤖 一键全自动化 | `run.py` 一条命令跑完采集+分析+报告 |
| 📧 邮件通知 | QQ/163/Outlook SMTP，成功失败均推送 |
| ⏰ 定时任务 | Windows Task Scheduler 每天自动跑（默认 13:00），也可用 Codex 自动化（「已安排」）调度 |
| 🔒 登录态复用 | Playwright + Edge 持久化 profile，登录一次复用 |
| 📐 反推回架构 | 单一登录入口（抖音来客），三源全部从同一个入口跳转 |
| 🧠 智能异常 | 单日波动→观察，连续 2 日→P1，连续 3 日+→P0 |
| 📚 深度分析版 | 自动产出"核心结论 + 行动建议 P0/P1/P2" |

## 🏗️ 架构

![系统架构](docs/screenshots/architecture.svg)

详见 [docs/architecture.md](docs/architecture.md)。

## 🚀 快速开始

### 1. 准备

- Windows 10/11
- Python 3.12+（[bundled runtime](https://www.python.org/downloads/) 也行）
- Microsoft Edge（系统自带）

### 2. 安装

```powershell
# 克隆仓库
git clone https://github.com/<your-org>/douyin-oem-touliu-report.git
cd douyin-oem-touliu-report

# 创建虚拟环境（可选）
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# 安装依赖
pip install -r requirements.txt
playwright install msedge
```

### 3. 配置（首次必做）

```powershell
# 1. 复制配置模板
Copy-Item config\config.example.json config\config.json
Copy-Item config\.env.example config\.env

# 2. 编辑 config.json，把 <YOUR_xxx> 占位符改成你的实际值：
#    - company / advid / groupid / life_biz_view_id
#    - urls.*（登录入口 URL）
#    - data_dir / report_dir（绝对路径，建议用 D:\xxx\yyy 格式）
#    - report_subtitle（日报副标题）
#
# 3. 编辑 .env，填入 SMTP 凭据（QQ 邮箱需要先开 SMTP 服务拿授权码）
```

### 4. 登录（首次必做）

第一次跑会弹出浏览器让你扫码登录抖音来客，登录态会自动保存到 Edge profile：

```powershell
python scripts\collect.py --browser edge --login
```

### 5. 单次跑（手动验证）

```powershell
# 跑前一天的报告
python scripts\run.py --date 2026-08-24
```

跑完后看：

- 数据文件：`data\客资中心_2026-08-24.xlsx` 等 3 份
- 报告文件：`report\OEM投流数据日报_08.24.docx`
- 邮件：自动推到你的收件箱

### 6. 定时任务（生产部署）

```powershell
$Action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-ExecutionPolicy Bypass -File <repo>\scripts\daily_report.ps1"
$Trigger = New-ScheduledTaskTrigger -Daily -At "13:00"
$Principal = New-ScheduledTaskPrincipal -UserId "$env:USERNAME" -LogonType S4U -RunLevel Highest
$Settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable
Register-ScheduledTask -TaskName "OEM投流日报" -Action $Action -Trigger $Trigger -Principal $Principal -Settings $Settings -Force
```

之后每天 13:00 自动跑，邮件通知结果。

> 💡 **两种调度方式二选一**：① Windows 计划任务（本方案，零 token、不依赖 Codex）；② Codex 自动化（侧边栏「已安排」，每次运行消耗 token，可一键注册 `scripts\install_codex_automation.ps1`）。详见 [SKILL.md](SKILL.md)「用 Codex 自动化调度」一节。

## 📂 项目结构

```
.
├── scripts/
│   ├── collect.py            # Playwright 三源采集
│   ├── analyze.py            # 指标计算 + 异常检测
│   ├── build_report.py       # docx 生成
│   ├── run.py                # 一条命令全流程编排
│   ├── notify.py             # 邮件通知模块
│   ├── daily_report.ps1      # 定时任务入口
│   ├── install_codex_automation.ps1 # 一键注册 Codex 自动化（可选）
│   └── _inspect.py           # 调试工具
├── config/
│   ├── config.example.json   # 配置模板（脱敏）
│   └── .env.example          # 邮件凭据模板（脱敏）
├── data/                     # 数据落盘（gitignore）
├── report/                   # 报告落盘（gitignore）
├── archive/                  # 历史归档（gitignore）
├── runtime/                  # 运行时（gitignore）
├── docs/
│   ├── architecture.md       # 架构详解
│   ├── data-flow.md          # 数据流
│   └── screenshots/          # 示意图（脱敏）
├── SKILL.md                  # Codex skill 入口
├── AGENTS.md                 # 项目级指令
├── README.md                 # 本文件
├── LICENSE                   # MIT
├── CITATION.cff              # GitHub 引用信息
├── requirements.txt          # Python 依赖
└── .gitignore                # 隐私保护
```

## ⚠️ 安全与隐私

**本项目不收集任何用户数据**，但你需要：

- ❌ **不要把 `config/config.json` 提交到 git**（含真实公司名 / 账号 ID / 业务配置）
- ❌ **不要把 `config/.env` 提交到 git**（含 SMTP 密码）
- ❌ **不要把 `runtime/browser_profile_*/` 提交到 git**（含登录 cookie）

项目自带 `.gitignore` 已经把这些路径排除，**但请在第一次提交前确认 .gitignore 生效**。

## 🐛 故障排查

详见 [SKILL.md](SKILL.md) 末尾「避坑规范」。

## 👤 作者

> **Kirin** · GitHub: [@ruiyukirin](https://github.com/ruiyukirin)

## 📜 License

MIT — 见 [LICENSE](LICENSE)。
