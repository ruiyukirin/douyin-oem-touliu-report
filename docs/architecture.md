# 架构详解

## 系统总览

```mermaid
flowchart TB
    subgraph 用户环境[用户 Windows 环境]
        Edge[Microsoft Edge<br/>持久化 profile]
        Scheduler[Windows Task Scheduler<br/>每天 10:00]
    end

    subgraph 项目根[项目根目录]
        Collect[scripts/collect.py<br/>Playwright 三源采集]
        Analyze[scripts/analyze.py<br/>指标 + 异常]
        Build[scripts/build_report.py<br/>docx 生成]
        Notify[scripts/notify.py<br/>SMTP 邮件]
        Run[scripts/run.py<br/>编排器]
        PS1[scripts/daily_report.ps1<br/>定时入口]
    end

    subgraph 抖音生态[抖音生态]
        DC[抖音来客<br/>life.douyin.com]
        LP[巨量本地推<br/>localads.chengzijianzhan.cn]
    end

    subgraph 配置[配置]
        Cfg[config/config.json<br/>URLs + 公司 + 阈值]
        Env[config/.env<br/>SMTP 凭据]
    end

    subgraph 产物[产物]
        Data[data/<br/>3 份 xlsx]
        Report[report/<br/>docx 日报]
        Archive[archive/<br/>历史归档]
        Logs[runtime/<br/>日志 + lock]
    end

    subgraph 通知[通知]
        QQ[QQ 邮箱 SMTP<br/>smtp.qq.com:465]
    end

    Scheduler -->|触发| PS1
    PS1 -->|调起| Run
    Run -->|阶段1| Collect
    Collect -->|登录| Edge
    Edge -->|访问| DC
    DC -->|跳转| LP
    Collect -->|下载| Data
    Collect -.读取.-> Cfg
    Run -->|阶段2 归档| Archive
    Run -->|阶段3| Analyze
    Analyze -->|读| Data
    Analyze -->|写| Logs
    Run -->|阶段4| Build
    Build -->|读| Data
    Build -->|读| Cfg
    Build -->|写| Report
    PS1 --> Notify
    Notify -.读取.-> Env
    Notify -->|SMTP| QQ
    QQ -->|推送| User((用户))
```

## 关键设计

### 1. 单一登录入口

所有三源（客资中心 / 计划级 / 视频分析）都从**抖音来客**登录一次，复用同一个 Edge 持久化 profile。这样：

- 不用维护多套登录态
- 反爬风控只对抖音来客生效一次
- 跨账号切换通过「本地推 → 选账户 → 确认前往」完成

### 2. 数据流（采集 → 分析 → 报告）

```mermaid
sequenceDiagram
    autonumber
    participant User as 用户
    participant Sched as Task Scheduler
    participant PS1 as daily_report.ps1
    participant Run as run.py
    participant Coll as collect.py
    participant Edge as Edge Browser
    participant DC as 抖音来客
    participant LP as 巨量本地推
    participant Analy as analyze.py
    participant Build as build_report.py
    participant Notif as notify.py

    Sched->>PS1: 10:00 触发
    PS1->>Run: 调起（python run.py）
    Run->>Coll: 阶段1 采集三源
    Coll->>Edge: 启动持久化 profile
    Edge->>DC: 打开抖音来客
    DC->>LP: 跳转（点击菜单）
    LP-->>Edge: 数据页面
    Edge-->>Coll: xlsx 下载完成
    Coll-->>Run: 3 份 xlsx 落盘
    Run->>Run: 阶段2 归档到 archive/
    Run->>Analy: 阶段3 计算指标
    Analy-->>Run: out/analysis.json
    Run->>Build: 阶段4 生成 docx
    Build-->>Run: report/OEM...docx
    PS1->>Notif: 调用（成功）
    Notif->>User: 邮件通知
```

### 3. 反爬与登录态复用

- **持久化 profile** 路径：`runtime/browser_profile_edge/`
- 第一次跑需要手机号 + 验证码登录
- 后续跑直接复用 cookie，不重新登录
- profile 含在 `.gitignore` 里，不会被 git 提交

### 4. 邮件通知触发链

```mermaid
flowchart LR
    Start[daily_report.ps1<br/>启动] --> CheckLock{锁文件<br/>< 120分钟?}
    CheckLock -->|是| Skip[跳过本次<br/>发跳过邮件]
    CheckLock -->|否| Run[run.py]
    Run --> RunOK{退出码?}
    RunOK -->|0| Ok[send_success<br/>邮件]
    RunOK -->|≠0| Fail[send_failure<br/>邮件 + 日志末尾]
    Skip --> End([结束])
    Ok --> End
    Fail --> End
```

## 性能与可靠性

| 指标 | 实测值 |
|------|--------|
| 单次全流程耗时 | 2-3 分钟 |
| 三源采集 | ~90 秒 |
| 分析 | < 1 秒 |
| 报告生成 | < 1 秒 |
| 邮件发送 | < 1 秒 |
| 失败检测延迟 | 实时（每次跑结束） |
| 登录态有效期 | ~30 天（抖音来客 cookie） |
