# AI-Work AI 办公助手

FastAPI 单文件接口 + 后台管理界面。数据库 MySQL `AiWork`（自动建库建表）。

## 启动

```bash
cd D:/htdocs/Agent-Ai/Ai-work
python -m venv .venv
.venv/Scripts/python -m pip install -r requirements.txt
copy .env.example .env
python main.py
# 后台管理  http://127.0.0.1:8310/admin
# 接口文档  http://127.0.0.1:8310/docs
```

依赖已列在 `requirements.txt`。`start.bat` 在缺少依赖时也会自动安装。

## 环境变量

密钥统一放在 `.env`（已加入 .gitignore，不要提交）。改完重启 `start.bat` 生效。

| 变量 | 说明 | 默认 |
|---|---|---|
| `AIWORK_LLM_PROVIDER` | `deepseek` / `volution`(火山豆包) | deepseek |
| `DEEPSEEK_API_KEY` | DeepSeek 密钥 | 无则走降级模式(关键词分类) |
| `ARK_API_KEY` / `ARK_MODEL` | 火山引擎密钥/模型 | 当前账号可用 `doubao-seed-2-0-mini-260428` |
| `AIWORK_SMTP_HOST/PORT/USER/PASS/SSL` | 发信 SMTP（未配置为演练模式，只落库不真发） | 无 |
| `AIWORK_ATTACH_DIR` | 附件存储目录 | `./attachments` |
| `AIWORK_ATTACH_FILE_MAX` / `AIWORK_ATTACH_TOTAL_MAX` | 单文件 / 单封附件合计上限（字节） | 15MB / 20MB |
| `AIWORK_ATTACH_ALLOW` | 允许的附件扩展名（逗号分隔，留空=不限制白名单） | pdf/doc/xlsx/csv/图片/压缩包等 |
| `AIWORK_ATTACH_ORPHAN_DAYS` | 临时上传多久没被认领算可清理 | 7 |
| `AIWORK_ATTACH_CLEAN_HOURS` / `AIWORK_ATTACH_CLEAN_FIRST_SEC` | 自动清理间隔 / 启动后首次延迟 | 24 小时 / 300 秒 |

切换模型两种方式：改 `.env` 里的 `AIWORK_LLM_PROVIDER`，或启动时用环境变量覆盖
（环境变量优先级高于 `.env`）：

```bash
set AIWORK_LLM_PROVIDER=volution && python main.py   # 临时切到豆包
```

> 火山账号需在控制台「开通模型」后对应模型 id 才能调用；未开通会报 `ModelNotOpen`。

## 第一个功能：邮件助手（收发 + 人工确认门）

- **IMAP 自动收信**：服务启动时自动起后台轮询线程，按配置里的「轮询间隔」定时拉未读邮件 → AI 分析 → 入库 → 高危转人工；改配置（间隔/停用/换服务器）下一轮自动生效，无需重启。按 `Message-ID` 去重，**不会把邮件标为已读**
- `POST /email/fetch_now` 立即收一次；`GET /email/fetch_status` 查看轮询状态；后台收件箱有「📨 立即收信」按钮
- `POST /email/receive` 手动推送一封邮件入库（测试用）→ AI 摘要/分类/紧急度/起草回复；涉及金额、合同等自动标 `need_human`
- `POST /email/send_draft` / `POST /email/reply/{id}` 发信 → **先落 `emails` 表（`direction=out`）留痕**，再入 `pending_actions` 待确认队列
  - `EmailOut` 新增 `mailbox_id`：指定用哪个已配置邮箱发出（后台发信面板下拉选择）；`GET /mailbox/senders` 返回可选发件账号（启用 + 填了 SMTP）
- **垃圾邮件识别**：AI 分析输出 `is_spam` / `spam_reason`（仅推广营销、中奖诈骗、群发广告判为垃圾；账号安全提醒、验证码、账单、会议邀请**不算**垃圾）；命中后邮件 `status=closed` 且不建待办，`GET /email/list` 默认 `spam=0` 排除，`spam=1` 只看垃圾、`all` 全部
  - `POST /email/{id}/spam?value=1|0` 人工标记/恢复（标记时撤回其待审批）；`POST /email/rescan_spam?limit=` 对历史邮件补判（消耗 token，只处理未判过的）
- **AI 回复**：`POST /email/redraft/{id}`（note 可留空=直接起草）→ 起草后**自动创建/更新 `pending_actions` 待办**，直接进「人工确认」队列；一封邮件恒定一条活跃待办，反复起草不增殖
- `POST /actions/{id}/review` 人工 approve（可改稿）→ 才真正走 SMTP 发送；reject 驳回
- `POST /actions/{id}/resubmit` 改稿重提/编辑完善 — **waiting 和 rejected 都可以**，原地复用同一条待办；后台「✎ 完善」弹窗预填 AI 草稿直接编辑，可「💾 保存修改」或「✓ 保存并发送」
- `GET /actions?status=waiting|sent|rejected|all&limit=20&offset=0` — 待办按状态分页查询，返回 `{count,total,limit,offset,items}`；驳回原因存在 `review_note`
- `DELETE /actions/{id}` — 从确认队列删除一条待办。**只删待办记录，邮件本身保留在收件箱**；若删的是 `waiting`，关联邮件状态回落到「需人工」，之后仍可重新点 AI回复 起草
- `GET /email/list?status=&direction=in|out&spam=0|1|all&unread=1|0&limit=&offset=` — 分页列表，返回 `total` / `unread_total` / `is_read`
  - 已读规则：新收邮件 `is_read=0`，打开详情自动置已读；`POST /email/{id}/read?value=1|0` 手动切换
- `GET /email/{id}` / `GET /status`

### 邮件附件（收 + 发）

- **收信落盘**：`fetch_imap` 拉的本来就是整封原始报文（`BODY.PEEK[]`），现在会解析出带文件名的 part 存到 `attachments/<email_id>/`，并在 `email_attachments` 记一条；AI 分析时只喂附件**文件名**，不喂二进制
  - 限制：单文件 ≤15MB（`AIWORK_ATTACH_FILE_MAX`）、单封合计 ≤20MB（`AIWORK_ATTACH_TOTAL_MAX`）、类型白名单（`AIWORK_ATTACH_ALLOW`），`exe/bat/js/ps1/dll` 等可执行扩展名**一律拒绝**
  - 历史邮件补不回来（当时没存原始报文），只有改动后新收的邮件才有附件
- **发信附件**：前端 `FileReader` 读成 base64 → `POST /email/send_draft` / `/email/reply/{id}` 的 `attachments: [{filename, content_b64, mime}]` 字段（**不依赖 python-multipart**）；后端存盘后把 `attachment_ids` 记进待办 `payload`，审批通过时 `_smtp_send` 组成 `multipart/mixed` 发出（中文文件名用 RFC2231 编码）
- `POST /actions/{id}/resubmit` 带 `edited_payload.attachments` 可在「完善」时**追加**附件；原附件自动保留
- `GET /attachment/{aid}` 下载/预览；`DELETE /attachment/{aid}` 删除（会同步从待办 payload 里摘掉引用、无引用时删磁盘文件）
- `GET /email/list` 每行返回 `attach_count`；`GET /email/{id}` 返回 `attachments`；`GET /actions` 每行返回 `attachments`（含 id/文件名/大小，列表里可直接点开）

> 驳回的邮件**不会消失**：待办转 `rejected`（界面叫「待完善」）可在「人工确认 → 待完善」里改稿重提；对应邮件回到 `need_human`，在收件箱按「需人工」或「📤 发件」筛出。
>
> 完整闭环：收件箱点「🤖 AI回复」（可留空直接起草，也可填要求）→ 自动进人工确认 → 领导点「✎ 完善」写意见 → 回「收件箱」再点「🤖 AI回复」填这条意见 → AI 重写并回到同一条待办 → 通过才真正发出。

**邮箱配置（后台「系统设置 → 邮箱配置」，一个邮箱一条，收发同表单）**
- 配置项：名称、服务商下拉（QQ/腾讯企业邮/163/Gmail/Outlook/自定义，选中自动填收发参数）、账号、授权码、IMAP 区块（服务器/端口/SSL/轮询间隔）、SMTP 区块（服务器/端口/SSL）、启用开关
- `GET/POST /mailbox/config`、`PUT/DELETE /mailbox/config/{id}` — 增删改，授权码接口返回掩码 `******`，编辑留空/传 `******` 表示不修改
- `POST /mailbox/config/{id}/test?which=imap|smtp|both` — 连接测试（IMAP 返回未读数；已内置 163/QQ 要求的 IMAP ID 扩展命令）
- 优先级：数据库里 `enabled=1` 的配置 > `.env`；该协议服务器未填时自动回退。未配置 SMTP 时发信为演练模式
- 587 端口选「SSL 否」自动 STARTTLS

**支持的服务商**（下拉选中即自动填收发参数，并在表单下方给出该家的授权提示）

| 服务商 | IMAP | SMTP | 关键注意点 |
|---|---|---|---|
| QQ 邮箱 | imap.qq.com:993 SSL | smtp.qq.com:465 SSL | 授权码在「设置 → 账号 → POP3/IMAP/SMTP」生成 |
| 腾讯企业邮 | imap.exmail.qq.com:993 SSL | smtp.exmail.qq.com:465 SSL | 需管理员开启 IMAP/SMTP |
| 163 | imap.163.com:993 SSL | smtp.163.com:465 SSL | 授权码在「设置 → POP3/SMTP/IMAP」生成 |
| **Gmail** | imap.gmail.com:993 SSL | smtp.gmail.com:**587** STARTTLS | 必须开两步验证 → 生成**应用专用密码**（16位）填授权码；Gmail 设置里启用 IMAP；国内网络需能访问 Google |
| Outlook / Office365 | outlook.office365.com:993 SSL | smtp.office365.com:**587** STARTTLS | 开了两步验证的账号要用「应用密码」 |

> Gmail 已在支持列表里，代码侧无需改动（587 走 STARTTLS 的分支已实现）。登录失败时 `_auth_err_hint` 会把 `Application-specific password required` / `Invalid credentials` 翻译成 Gmail 专属排查步骤。

### 附件清理任务（孤儿文件）

附件会随邮件长期堆积（删除邮件时 DB 记录/磁盘文件不会自动级联），用清理任务兜底：

- **自动**：后台轮询线程兼作定时器，启动 `AIWORK_ATTACH_CLEAN_FIRST_SEC`（默认 300 秒）后跑第一次，之后每 `AIWORK_ATTACH_CLEAN_HOURS`（默认 24 小时）一次；结果记在 `/status.attach_stats`
- **手动**：收件箱工具栏「🧹 清理附件」→ 先预览（红色数字）→ 确认后执行
- `GET /attachments/cleanup` 预览（什么都不删）；`POST /attachments/cleanup` 真删
- 会清的：① 记录指向的邮件已不存在 ② `email_id` 为空且超过 `AIWORK_ATTACH_ORPHAN_DAYS`（默认 7 天）的临时上传 ③ 磁盘上无任何记录引用的文件（**只清 `ATTACH_DIR` 内、且 mtime 超过 1 小时**，避免误删正在上传/发送的文件）
- 只报告不删：记录还在但磁盘文件已丢失（可能是手工删的，留给人判断）

## 第二个功能：AI 测评（Token 消耗）

每次调用大模型都会自动记账落库 `llm_usage`（包括未配 Key 的降级调用与失败调用），后台左侧「AI 测评」下两个页面读取。

| 接口 | 说明 |
|---|---|
| `GET /ai/usage/summary?days=1\|7\|30\|0` | 汇总：总览卡片、按模型、按场景、按日期趋势、消耗最高邮件 TOP10 |
| `GET /ai/usage/detail?days=&scene=&model=&ok=&kw=&limit=&offset=` | 逐次调用明细（时间/场景/模型/关联邮件/输入/输出/合计/成本/耗时/状态） |
| `DELETE /ai/usage/clear?days=` | 清空记录（days>0 只清 N 天前的） |
| `POST /ai/usage/backfill` | 给记账上线前入库的历史邮件补「估算」记录（按正文字数推算，打 `estimated=1` 标记，幂等） |
| `GET /email/{id}/usage` | 某封邮件的 token 消耗明细（邮件详情弹窗里展示对应关系） |

- 记账点：`analyze_email`（收信分析 `email_analyze`、按意见重拟 `email_redraft`）；新场景只需给 `llm_chat` 传 `scene`
- 成本 = 输入 token × 单价 + 输出 token × 单价，单价（元/百万 token）可在 `.env` 覆盖：`DEEPSEEK_PRICE_IN/OUT`、`ARK_PRICE_IN/OUT`
- 记账失败不影响主流程（写库异常只打印，不抛错）
- 历史调用无法真实补记：可用 `POST /ai/usage/backfill` 按字数补「估算」记录（中文 1.5 字/token、英文 4 字符/token + 120 提示词开销），汇总页有「仅真实计费」开关排除估算数据
- 对应关系：每条记录通过 `ref_id` 指向 `emails.id`；收件箱列表显示每封邮件的累计消耗，邮件详情弹窗列出它名下的每一次调用
- 主动发信（out）的邮件正文由人工撰写，不经过 AI，因此没有 token 记录

后台页面：左侧功能菜单（工作台/收件箱/发信/人工确认 + AI 测评 + 预留菜单），右侧宽屏展示。工作台统计卡片口径：**「待人工确认」= 确认队列 `pending_actions` 中 `waiting` 的真实数量**（与人工确认页一致），「已回复」= `emails.status='replied'`，「已拦截垃圾」= `is_spam=1`；邮件上遗留的 `drafting`/`need_human` 历史状态不再作为卡片指标。

状态流转: pending → drafting(已起草) / need_human(需人工) → replied(已回复) → closed
