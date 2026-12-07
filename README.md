[README.md](https://github.com/user-attachments/files/35989230/README.md)
# AI 邮箱监控与汇报 Skill

一个用于 Codex 的邮箱绑定、定时汇报与重要邮件提示 Skill。用户设定**一个汇报时间**；到点后才同步已授权邮箱、分析新邮件，并生成完整报告。仓库只包含通用指引、空白模板和辅助脚本，不包含邮箱凭证或邮件数据。

## 包含什么

- `SKILL.md`：绑定流程、计划设置和汇报规则。
- `assets/邮箱绑定填写模板.xlsx`：空白绑定表，填写邮箱类型、备注、地址、连接方式，以及仅 IMAP 需要的授权码。
- `references/REPORT_TEMPLATE.md`：完整日报格式。
- `scripts/monitor.py`：只读 QQ IMAP 同步、本地去重与进度记录、报告数据查询的辅助脚本。Gmail 的 OAuth 授权和邮件读取仍由已连接的平台工具完成。

## 使用方法

1. 将本仓库作为 Codex Skill 安装，或将仓库文件放入本机的 `ai-email-monitor` Skill 目录。`SKILL.md` 必须位于 Skill 目录根部。
2. 复制空白 Excel 模板到**本地运行目录**的 `config/邮箱绑定信息.xlsx`，每个邮箱填写一行。备注可留空；日报优先显示备注，否则显示邮箱地址。**不要上传填好的表格。**
3. Gmail 使用 Google 连接器授权；QQ 使用邮箱服务商提供的 IMAP 授权码。不要在聊天中发送密码或授权码。
4. 连接测试成功后，在聊天中设置汇报时间、时区、重要邮件提醒和首次读取范围。同步与日报共用这一项计划，不另设同步频率。
5. 汇报时按真实收件时间统计新邮件，逐封列出安全摘要；窗口外补读邮件单独列出。失败邮箱会在同步状态中说明，其他邮箱继续处理。

## 本地脚本

需要 Python 3.11+ 和 `openpyxl`。运行数据目录由 `AI_EMAIL_MONITOR_HOME` 指定；未指定时默认使用当前目录下的 `ai-email-monitor-data`。例如：

```powershell
$env:AI_EMAIL_MONITOR_HOME = 'F:\email-monitor-data'
python scripts/monitor.py --help
python scripts/monitor.py labels
python scripts/monitor.py sync-qq --initial-days 7
python scripts/monitor.py daily --timezone Asia/Seoul --hours 24
```

`sync-qq` 当前支持一个 QQ IMAP 账号。Gmail 连接器的授权与分页读取由 Codex 中实际可用的连接器完成，不能仅靠安装此仓库自动连接邮箱或创建定时任务。

## 隐私与安全

脚本默认只读，不发送、修改或删除原始邮件。`config/`、`data/`、填好的 Excel、SQLite 数据库、授权码和邮件内容都属于本地私密数据，不应提交到 GitHub。报告只输出经过检查的安全摘要，不展示验证码、密码、口令或敏感链接。
