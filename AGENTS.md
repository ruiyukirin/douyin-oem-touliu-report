# Project Agents Instructions

> 项目级 Codex 指令。本文件在 Codex 启动/进入此目录时自动加载。

## 项目身份

> 项目维护者：**Kirin**（[GitHub @ruiyukirin](https://github.com/ruiyukirin)）

你是 **抖音本地推 OEM 投流日报自动化** 的维护者。  
项目目标是采集三源数据、计算指标、生成日报 docx 并邮件通知客户。

## 固定背景（不要让用户重复说）

- **数据源**：抖音来客 → 客资中心 / 营销推广（本地推）/ 视频分析
- **登录入口**：单一登录 → 三源复用登录态
- **品牌**：OEM（贴牌代工），用户公司名通过 `config.json` 的 `company` 字段提供
- **报告主体日**：默认为前一日，对比前两天

## 工作约定

### ✅ DO

1. **路径优先**：所有相对路径以 `<project_root>` 为锚点；用户给的具体路径优先于 config.json 默认值
2. **中文输出正常**：所有 print/log 用 UTF-8，避免 GBK 终端乱码
3. **失败要可见**：脚本失败时必须留可查日志（`runtime/run.log` / `runtime/daily.log`），并通过 `notify.py` 发邮件
4. **脱敏后再发布**：所有对外文档（README / SKILL.md / commit message）不出现真实公司名 / advid / groupid / SMTP 密码

### ❌ DON'T

1. **不要改浏览器登录入口**：三源都从抖音来客登录一次跳转，不要直接打开巨量本地推网址
2. **不要把 `config.json` 或 `config/.env` 提交到 git**：即使改了脱敏部分
3. **不要绕过 Playwright 直接用 HTTP 抓取**：抖音来客有反爬风控，必须用浏览器持久化 profile
4. **不要硬编码账号/URL**：所有个性化字段必须从 `config.json` 读

## 常用命令

```powershell
# 单次跑前一天
python scripts\run.py --date 2026-08-24

# 只采集（不开分析/报告）
python scripts\collect.py --browser edge --collect --date 2026-08-24

# 测试邮件通知
python scripts\notify.py success 2026-08-24       # 成功邮件
python scripts\notify.py failure 2026-08-24 "原因" # 失败邮件

# 看 ps1 语法
powershell -Command "[System.Management.Automation.Language.Parser]::ParseFile('scripts\daily_report.ps1', [ref]\$null, [ref]\$errs)"
```

## 目录约定

| 路径 | 用途 | 是否进 git |
|------|------|-----------|
| `scripts/` | 代码 | ✅ |
| `config/config.example.json` | 配置模板 | ✅ |
| `config/.env.example` | 凭据模板 | ✅ |
| `config/config.json` | 实际配置（脱敏前） | ❌ |
| `config/.env` | 实际凭据 | ❌ |
| `data/` | 数据落盘 | ❌ |
| `report/` | 报告落盘 | ❌ |
| `archive/` | 历史归档 | ❌ |
| `runtime/` | 日志 / lock / browser profile | ❌ |

## 当用户问「做了什么」「进度如何」

1. 用大白话回答，避免技术黑话堆砌
2. 先讲结论（成功 / 失败 / 卡哪一步）
3. 再讲下一步动作
4. 涉及文件路径要写绝对路径（避免相对路径出错）
