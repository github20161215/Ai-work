# -*- coding: utf-8 -*-
"""
AI 办公助手 - 唯一接口文件 (FastAPI)
=====================================
启动:
    cd D:/htdocs/Agent-Ai/AI-work
    python main.py
访问:
    后台管理界面  http://127.0.0.1:8310/admin
    接口文档      http://127.0.0.1:8310/docs

数据库: MySQL -> AiWork (自动建库建表)
第一个功能: 邮件助手 (智能收发 + 人工确认门)
    - 收件: /email/receive  模拟收信 -> AI 分类/摘要/紧急度/起草回复
    - 发信: AI 起草 -> 写入 pending_actions 等人工确认 -> /actions/{id}/approve 才真正发送
"""
import json
import os
import re
import smtplib
import ssl
import threading
import time
import hashlib
import base64
import mimetypes
import email as email_lib
from html.parser import HTMLParser
from datetime import datetime, timedelta
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email import encoders
from email.header import Header, decode_header, make_header
from email.utils import parseaddr, make_msgid
from email import policy
from typing import Optional

import pymysql
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel

# ============================================================
# 0. 配置区 (加载 .env -> 环境变量优先 -> 代码默认值)
# ============================================================
def load_dotenv(path: str = None):
    """极简 .env 加载器, 不引入额外依赖; 已存在的环境变量不会被覆盖"""
    path = path or os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")
    if not os.path.exists(path):
        return
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            k, v = k.strip(), v.strip().strip('"').strip("'")
            if k and k not in os.environ:
                os.environ[k] = v


load_dotenv()

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# 附件存储 (收到/待发送的附件都落在这个目录, 按 email_id 分子目录)
ATTACH_DIR = os.getenv("AIWORK_ATTACH_DIR") or os.path.join(BASE_DIR, "attachments")
# 单个附件上限 (默认 15MB; base64 传输膨胀后仍能容纳)
MAX_ATTACH_FILE = int(os.getenv("AIWORK_ATTACH_FILE_MAX", str(15 * 1024 * 1024)))
# 单封邮件附件合计上限 (163/QQ 一般限制 25MB, 留出安全余量)
MAX_ATTACH_TOTAL = int(os.getenv("AIWORK_ATTACH_TOTAL_MAX", str(20 * 1024 * 1024)))
# 允许收发的附件类型 (空字符串表示不限制); 可执行文件一律拒绝
ATTACH_ALLOW_EXT = os.getenv(
    "AIWORK_ATTACH_ALLOW",
    ".pdf,.doc,.docx,.xls,.xlsx,.csv,.ppt,.pptx,.txt,.md,.json,.xml,.zip,.rar,.7z,"
    ".jpg,.jpeg,.png,.gif,.bmp,.webp,.tif,.tiff,.ofd,.rtf",
)
ATTACH_BLOCK_EXT = {".exe", ".bat", ".cmd", ".com", ".scr", ".msi", ".vbs", ".js",
                    ".jse", ".wsf", ".ps1", ".sh", ".dll", ".jar", ".lnk", ".hta"}

DB = dict(
    host=os.getenv("AIWORK_DB_HOST", "127.0.0.1"),
    port=int(os.getenv("AIWORK_DB_PORT", "3306")),
    user=os.getenv("AIWORK_DB_USER", "root"),
    password=os.getenv("AIWORK_DB_PASS", ""),
    db=os.getenv("AIWORK_DB_NAME", "AiWork"),
    charset="utf8mb4",
    autocommit=True,
    cursorclass=pymysql.cursors.DictCursor,
)

# LLM 配置: 默认 DeepSeek, 支持切换火山豆包 (通过 AIWORK_LLM_PROVIDER=volution|deepseek)
LLM_PROVIDER = os.getenv("AIWORK_LLM_PROVIDER", "deepseek")
LLM_CONFIG = {
    "deepseek": {
        "url": "https://api.deepseek.com/chat/completions",
        "key": os.getenv("DEEPSEEK_API_KEY", ""),
        "model": os.getenv("DEEPSEEK_MODEL", "deepseek-chat"),
    },
    "volution": {  # 火山引擎(豆包)
        "url": os.getenv(
            "ARK_BASE_URL", "https://ark.cn-beijing.volces.com/api/v3/chat/completions"
        ),
        "key": os.getenv("ARK_API_KEY", ""),
        "model": os.getenv("ARK_MODEL", "doubao-1.5-pro-32k-250115"),
    },
}
# 计费单价 (元 / 百万 token), 可在 .env 里覆盖: DEEPSEEK_PRICE_IN / DEEPSEEK_PRICE_OUT 等
LLM_PRICE = {
    "deepseek": {
        "in": float(os.getenv("DEEPSEEK_PRICE_IN", "2")),
        "out": float(os.getenv("DEEPSEEK_PRICE_OUT", "8")),
    },
    "volution": {
        "in": float(os.getenv("ARK_PRICE_IN", "0.8")),
        "out": float(os.getenv("ARK_PRICE_OUT", "8")),
    },
}
# AI 场景中文名 (明细/汇总展示用)
SCENE_LABEL = {
    "email_analyze": "收信分析",
    "email_redraft": "AI 回复",
    "spam_check": "垃圾检测",
    "email_reply": "起草回复",
    "other": "其他",
}

# SMTP 发信配置 (确认后真正发送时使用; 未配置则只落库演练)
SMTP = dict(
    host=os.getenv("AIWORK_SMTP_HOST", ""),
    port=int(os.getenv("AIWORK_SMTP_PORT", "465")),
    user=os.getenv("AIWORK_SMTP_USER", ""),
    password=os.getenv("AIWORK_SMTP_PASS", ""),
    ssl=bool(int(os.getenv("AIWORK_SMTP_SSL", "1"))),
)

STATUS_PENDING = "pending"          # 待 AI 处理
STATUS_DRAFTING = "drafting"        # AI 起草完成待确认
STATUS_NEED_HUMAN = "need_human"    # 需人工介入
STATUS_REPLIED = "replied"          # 已回复
STATUS_CLOSED = "closed"            # 已关闭/归档
ACTION_WAITING = "waiting"
ACTION_SENT = "sent"
ACTION_REJECTED = "rejected"


# ============================================================
# 1. 数据库 (自动建库建表)
# ============================================================
def init_db():
    conn = pymysql.connect(
        host=DB["host"], port=DB["port"], user=DB["user"],
        password=DB["password"], charset="utf8mb4", autocommit=True,
    )
    with conn.cursor() as cur:
        cur.execute(
            f"CREATE DATABASE IF NOT EXISTS `{DB['db']}` "
            "DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci"
        )
        cur.execute(f"USE `{DB['db']}`")
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS emails (
              id BIGINT AUTO_INCREMENT PRIMARY KEY,
              message_id VARCHAR(255) UNIQUE,
              direction VARCHAR(10) NOT NULL DEFAULT 'in' COMMENT 'in收/out发',
              sender VARCHAR(255),
              recipients TEXT,
              subject VARCHAR(512),
              body MEDIUMTEXT,
              summary VARCHAR(1024),
              category VARCHAR(50),
              urgency VARCHAR(20) DEFAULT 'normal',
              ai_reply MEDIUMTEXT,
              status VARCHAR(20) NOT NULL DEFAULT 'pending',
              review_note VARCHAR(1024),
              created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
              updated_at DATETIME DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
              INDEX idx_status (status), INDEX idx_dir (direction)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS mailbox_config (
              id BIGINT AUTO_INCREMENT PRIMARY KEY,
              name VARCHAR(100) NOT NULL COMMENT '配置名称',
              provider VARCHAR(20) DEFAULT 'custom' COMMENT 'qq/exmail/163/gmail/outlook/custom',
              username VARCHAR(255) NOT NULL COMMENT '邮箱账号',
              password VARCHAR(512) NOT NULL COMMENT '授权码(非登录密码)',
              imap_host VARCHAR(255) DEFAULT '',
              imap_port INT DEFAULT 993,
              imap_ssl TINYINT(1) DEFAULT 1,
              poll_interval INT DEFAULT 60 COMMENT 'IMAP轮询间隔(秒)',
              smtp_host VARCHAR(255) DEFAULT '',
              smtp_port INT DEFAULT 465,
              smtp_ssl TINYINT(1) DEFAULT 1,
              enabled TINYINT(1) NOT NULL DEFAULT 0 COMMENT '1=启用',
              mark_read TINYINT(1) NOT NULL DEFAULT 0 COMMENT '1=收取后同步真实邮箱已读',
              remark VARCHAR(255),
              created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
              updated_at DATETIME DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
            """
        )
        # ---- emails 增加归属邮箱字段(多邮箱监控) ----
        cur.execute(
            "SELECT COUNT(*) FROM information_schema.COLUMNS "
            "WHERE TABLE_SCHEMA=%s AND TABLE_NAME='emails' AND COLUMN_NAME='mailbox_id'",
            (DB["db"],),
        )
        if not cur.fetchone()[0]:
            cur.execute(
                "ALTER TABLE emails ADD COLUMN mailbox_id INT DEFAULT NULL, "
                "ADD COLUMN owner VARCHAR(255) DEFAULT NULL COMMENT '收信邮箱账号'"
            )
        # ---- 旧版(单协议)表结构迁移: 一个邮箱一条, IMAP/SMTP 合并 ----
        with conn.cursor() as chk:
            chk.execute(
                "SELECT COUNT(*) FROM information_schema.COLUMNS "
                "WHERE TABLE_SCHEMA=%s AND TABLE_NAME='mailbox_config' AND COLUMN_NAME='protocol'",
                (DB["db"],),
            )
            if chk.fetchone()[0]:
                cur.execute(
                    "ALTER TABLE mailbox_config "
                    "ADD COLUMN provider VARCHAR(20) DEFAULT 'custom', "
                    "ADD COLUMN imap_host VARCHAR(255) DEFAULT '', "
                    "ADD COLUMN imap_port INT DEFAULT 993, "
                    "ADD COLUMN imap_ssl TINYINT(1) DEFAULT 1, "
                    "ADD COLUMN smtp_host VARCHAR(255) DEFAULT '', "
                    "ADD COLUMN smtp_port INT DEFAULT 465, "
                    "ADD COLUMN smtp_ssl TINYINT(1) DEFAULT 1"
                )
                cur.execute(
                    "UPDATE mailbox_config SET "
                    "imap_host=IF(protocol='imap',host,''), imap_port=IF(protocol='imap',port,993), "
                    "imap_ssl=IF(protocol='imap',use_ssl,1), "
                    "smtp_host=IF(protocol='smtp',host,''), smtp_port=IF(protocol='smtp',port,465), "
                    "smtp_ssl=IF(protocol='smtp',use_ssl,1)"
                )
                cur.execute(
                    "UPDATE mailbox_config SET provider = CASE "
                    "WHEN host LIKE 'imap.exmail%' OR host LIKE 'smtp.exmail%' THEN 'exmail' "
                    "WHEN host LIKE '%.163.com' THEN '163' "
                    "WHEN host LIKE '%.gmail.com' THEN 'gmail' "
                    "WHEN host LIKE '%office365.com' THEN 'outlook' "
                    "WHEN host LIKE '%qq.com' THEN 'qq' ELSE 'custom' END"
                )
                cur.execute(
                    "ALTER TABLE mailbox_config "
                    "DROP COLUMN protocol, DROP COLUMN host, DROP COLUMN port, DROP COLUMN use_ssl"
                )
                print("[init_db] mailbox_config 已迁移为合并结构 (IMAP+SMTP 同一条)")
        # ---- 收取后同步已读开关 ----
        cur.execute("SHOW COLUMNS FROM mailbox_config LIKE 'mark_read'")
        if not cur.fetchone():
            cur.execute("ALTER TABLE mailbox_config ADD COLUMN mark_read TINYINT(1) "
                        "NOT NULL DEFAULT 0 COMMENT '1=收取后同步真实邮箱已读' AFTER enabled")
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS pending_actions (
              id BIGINT AUTO_INCREMENT PRIMARY KEY,
              email_id BIGINT,
              action_type VARCHAR(30) NOT NULL COMMENT 'send_email等',
              payload MEDIUMTEXT,
              status VARCHAR(20) NOT NULL DEFAULT 'waiting' COMMENT 'waiting/sent/rejected',
              created_by VARCHAR(50) DEFAULT 'ai',
              reviewed_by VARCHAR(100),
              created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
              reviewed_at DATETIME NULL,
              INDEX idx_pstatus (status)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
            """
        )
        # ---- 兼容升级: pending_actions 增加 review_note (驳回/通过原因) ----
        cur.execute("SHOW COLUMNS FROM pending_actions LIKE 'review_note'")
        if not cur.fetchone():
            cur.execute("ALTER TABLE pending_actions ADD COLUMN review_note VARCHAR(1024) "
                        "AFTER reviewed_by")
        # ---- AI 测评: 每次大模型调用的 token 明细 ----
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS llm_usage (
              id BIGINT AUTO_INCREMENT PRIMARY KEY,
              provider VARCHAR(20) DEFAULT '',
              model VARCHAR(80) DEFAULT '',
              scene VARCHAR(40) DEFAULT 'other' COMMENT 'email_analyze/email_redraft/other',
              ref_type VARCHAR(20) DEFAULT '' COMMENT 'email/action',
              ref_id BIGINT DEFAULT NULL,
              ref_title VARCHAR(255) DEFAULT '',
              prompt_tokens INT DEFAULT 0,
              completion_tokens INT DEFAULT 0,
              total_tokens INT DEFAULT 0,
              cost DECIMAL(12,6) DEFAULT 0,
              latency_ms INT DEFAULT 0,
              ok TINYINT(1) DEFAULT 1 COMMENT '0=调用失败',
              fallback TINYINT(1) DEFAULT 0 COMMENT '1=未配Key, 本地降级',
              error VARCHAR(255) DEFAULT '',
              created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
              INDEX idx_created (created_at),
              INDEX idx_scene (scene),
              INDEX idx_model (model)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
            """
        )
        # ---- llm_usage 增加 estimated (估算补录标记) ----
        cur.execute("SHOW COLUMNS FROM llm_usage LIKE 'estimated'")
        if not cur.fetchone():
            cur.execute("ALTER TABLE llm_usage ADD COLUMN estimated TINYINT(1) DEFAULT 0 "
                        "COMMENT '1=按正文长度估算的历史补录' AFTER fallback")
        # ---- emails 增加垃圾邮件标记 ----
        cur.execute("SHOW COLUMNS FROM emails LIKE 'is_spam'")
        if not cur.fetchone():
            cur.execute("ALTER TABLE emails ADD COLUMN is_spam TINYINT(1) DEFAULT 0, "
                        "ADD COLUMN spam_reason VARCHAR(255) DEFAULT ''")
        # ---- emails 增加已读标记 (历史邮件按已读处理, 新收的显式写 0) ----
        cur.execute("SHOW COLUMNS FROM emails LIKE 'is_read'")
        if not cur.fetchone():
            cur.execute("ALTER TABLE emails ADD COLUMN is_read TINYINT(1) DEFAULT 1")
        # ---- 邮件附件 (收到的落盘 + 待发送的随邮件一起存) ----
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS email_attachments (
              id BIGINT AUTO_INCREMENT PRIMARY KEY,
              email_id BIGINT DEFAULT NULL,
              direction VARCHAR(10) DEFAULT 'in' COMMENT 'in=收到 out=待发送',
              filename VARCHAR(255) NOT NULL,
              mime VARCHAR(150) DEFAULT '',
              size BIGINT DEFAULT 0,
              path VARCHAR(500) NOT NULL,
              sha256 CHAR(64) DEFAULT '',
              created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
              INDEX idx_email (email_id)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
            """
        )
    conn.close()


_conn_local = threading.local()          # 每线程复用一个 MySQL 连接 (建连约70ms, 复用后<1ms)


def _get_conn():
    c = getattr(_conn_local, "conn", None)
    if c is not None:
        try:
            c.ping(reconnect=True)       # 断线自动重连
            return c
        except Exception:
            try:
                c.close()
            except Exception:
                pass
    c = pymysql.connect(**DB)
    _conn_local.conn = c
    return c


def db_exec(sql: str, args: tuple = (), *, lastrowid: bool = False):
    with _get_conn().cursor() as cur:
        cur.execute(sql, args)
        return cur.lastrowid if lastrowid else cur.rowcount


def db_query(sql: str, args: tuple = (), one: bool = False):
    with _get_conn().cursor() as cur:
        cur.execute(sql, args)
        return cur.fetchone() if one else cur.fetchall()


# ============================================================
# 2. LLM 调用 (DeepSeek / 火山豆包, 同一个 OpenAI 兼容协议)
# ============================================================
# 估算口径: 中文约 1.5 字/token, 英文/符号约 4 字符/token; 分析邮件的固定提示词开销
PROMPT_OVERHEAD = 120


def _est_tokens(text: str) -> int:
    """按字数粗略估算 token 数 (用于历史数据补录, 打 estimated 标记)"""
    t = text or ""
    cn = len(re.findall(r"[\u4e00-\u9fff]", t))
    return int(cn / 1.5 + (len(t) - cn) / 4)


def _log_usage(*, scene: str, ref_type: str = "", ref_id=None, ref_title: str = "",
               prompt_tokens: int = 0, completion_tokens: int = 0,
               latency_ms: int = 0, ok: int = 1, fallback: int = 0, error: str = "",
               estimated: int = 0, created_at: str = None):
    """把一次 LLM 调用写入 llm_usage; 记账失败绝不能影响主流程"""
    cfg = LLM_CONFIG[LLM_PROVIDER]
    price = LLM_PRICE.get(LLM_PROVIDER, {"in": 0, "out": 0})
    total = int(prompt_tokens) + int(completion_tokens)
    cost = (price["in"] * int(prompt_tokens) + price["out"] * int(completion_tokens)) / 1_000_000
    try:
        db_exec(
            "INSERT INTO llm_usage (provider,model,scene,ref_type,ref_id,ref_title,"
            "prompt_tokens,completion_tokens,total_tokens,cost,latency_ms,ok,fallback,"
            "error,estimated,created_at) "
            "VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
            (LLM_PROVIDER, cfg["model"], scene, ref_type, ref_id, (ref_title or "")[:255],
             int(prompt_tokens), int(completion_tokens), total, round(cost, 6),
             int(latency_ms), ok, fallback, (error or "")[:255], int(estimated),
             created_at or datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        )
    except Exception as e:
        print(f"[usage] 记录 token 失败: {e}")


def llm_chat(system: str, user: str, force_json: bool = True,
             scene: str = "other", ref_type: str = "", ref_id=None,
             ref_title: str = "") -> str:
    """统一入口, 无 KEY 时返回内置降级结果, 保证接口不炸
    每次调用都会把 token 消耗记进 llm_usage (AI 测评模块的数据来源)"""
    cfg = LLM_CONFIG[LLM_PROVIDER]
    t0 = time.time()
    if not cfg["key"]:
        _log_usage(scene=scene, ref_type=ref_type, ref_id=ref_id, ref_title=ref_title,
                   latency_ms=int((time.time() - t0) * 1000), fallback=1)
        return _fallback_reply(user, force_json)
    import httpx  # 延迟导入
    try:
        resp = httpx.post(
            cfg["url"],
            headers={"Authorization": f"Bearer {cfg['key']}"},
            json={
                "model": cfg["model"],
                "messages": [
                    {"role": "system", "content": system},
                    {"role": "user", "content": user},
                ],
                "temperature": 0.3,
                **({"response_format": {"type": "json_object"}} if force_json else {}),
            },
            timeout=60,
        )
        resp.raise_for_status()
    except Exception as e:
        _log_usage(scene=scene, ref_type=ref_type, ref_id=ref_id, ref_title=ref_title,
                   latency_ms=int((time.time() - t0) * 1000), ok=0, error=str(e)[:200])
        raise
    data = resp.json()
    u = data.get("usage") or {}
    p_tok = int(u.get("prompt_tokens") or 0)
    c_tok = int(u.get("completion_tokens") or 0)
    _log_usage(scene=scene, ref_type=ref_type, ref_id=ref_id, ref_title=ref_title,
               prompt_tokens=p_tok, completion_tokens=c_tok,
               latency_ms=int((time.time() - t0) * 1000))
    return data["choices"][0]["message"]["content"]


def _fallback_reply(user: str, force_json: bool) -> str:
    """无 API KEY 时的降级逻辑: 关键词分类 + 通用回复模板"""
    text = user.lower()
    if any(k in text for k in ["报账", "报销", "发票", "付款", "对账"]):
        cat, urgent = "财务报账", "high"
    elif any(k in text for k in ["合同", "法务", "违约", "条款"]):
        cat, urgent = "合同法务", "high"
    elif any(k in text for k in ["面试", "入职", "简历", "招聘"]):
        cat, urgent = "人事招聘", "normal"
    elif any(k in text for k in ["会议", "周报", "日报", "汇报"]):
        cat, urgent = "日常事务", "low"
    else:
        cat, urgent = "其他", "normal"
    result = {
        "summary": "(未配置API KEY, 降级处理) " + user.replace("\n", " ")[:200],
        "category": cat,
        "urgency": urgent,
        "need_human": urgent == "high",
        "ai_reply": (
            "您好，来信已收到。相关事项我们正在核实，"
            "会由专人在1个工作日内与您联系确认细节，感谢理解。"
        ),
    }
    return json.dumps(result, ensure_ascii=False)


def analyze_email(subject: str, body: str, feedback: str = None,
                  scene: str = "email_analyze", ref_id: int = None) -> dict:
    """AI 分析邮件: 摘要/分类/紧急度/是否需要人工/起草回复
    feedback: 人工驳回原因, 传入后 AI 据此重写草稿
    scene/ref_id: 用于 AI 测评记录 token 归属"""
    system = (
        "你是企业邮件助手。阅读邮件后输出 JSON, 字段: "
        "summary(50字内摘要), category(分类:合同法务/财务报账/人事招聘/项目进度/客户咨询/垃圾广告/其他), "
        "urgency(high/normal/low), need_human(bool, 涉及金额承诺/合同签署/投诉纠纷等必须 true), "
        "is_spam(bool, 只有「推广营销/订阅提醒/中奖诈骗/群发广告」这类完全无需人处理的邮件才为 true; "
        "来自真实同事或客户、需要回复或决策的邮件为 false; "
        "账号安全提醒/验证码/账单订单通知/会议邀请这类虽然是系统发送但需要用户知悉的邮件, 也为 false), "
        "spam_reason(判为垃圾的简短理由, 非垃圾则空字符串), "
        "ai_reply(中文回复草稿, 语气专业礼貌, 不做超出授权的承诺; 判为垃圾时给空字符串)。只输出 JSON。"
    )
    if feedback:
        system += (
            f"\n补充说明: 你上一版草稿被人工审核驳回, 驳回原因是「{feedback}」。"
            "请务必针对该问题重写 ai_reply, 不要重复同样的错误。"
        )
    raw = llm_chat(system, f"主题: {subject}\n正文:\n{body}",
                   scene=scene, ref_type="email", ref_id=ref_id, ref_title=subject[:200])
    try:
        data = json.loads(raw)
    except Exception:
        try:
            data = json.loads(raw[raw.index("{"): raw.rindex("}") + 1])
        except Exception:
            data = json.loads(_fallback_reply(body, True))
    for k, dft in [("summary", ""), ("category", "其他"), ("urgency", "normal"),
                   ("need_human", False), ("ai_reply", ""),
                   ("is_spam", False), ("spam_reason", "")]:
        data.setdefault(k, dft)
    data["is_spam"] = bool(data["is_spam"])
    return data


# ============================================================
# 3. FastAPI 应用 + 接口
# ============================================================
app = FastAPI(title="AI 办公助手 API", version="0.1.0")
app.add_middleware(
    CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"]
)


@app.on_event("startup")
def _startup():
    init_db()
    os.makedirs(ATTACH_DIR, exist_ok=True)      # 附件目录
    threading.Thread(target=_imap_worker, daemon=True).start()
    IMAP_STATE["running"] = True
    print(f"[startup] IMAP 轮询线程已启动, 附件目录: {ATTACH_DIR}")


# ---------- 3.1 页面 ----------
@app.get("/admin", include_in_schema=False)
def admin_page():
    return FileResponse(os.path.join(os.path.dirname(__file__), "admin.html"))


@app.get("/", include_in_schema=False)
def root():
    return {"msg": "AI 办公助手 API 运行中", "admin": "/admin", "docs": "/docs"}


# ---------- 3.2 邮件助手 ----------
class EmailIn(BaseModel):
    sender: str
    subject: str
    body: str
    message_id: Optional[str] = None


class AttachIn(BaseModel):
    """前端用 FileReader 读成 base64 上传 (不依赖 python-multipart)"""
    filename: str
    content_b64: str = ""
    mime: str = ""


class EmailOut(BaseModel):
    to: str
    subject: str
    body: str
    need_human: bool = True
    mailbox_id: Optional[int] = None    # 用哪个邮箱发 (对应 mailbox_config.id)
    attachments: Optional[list] = None  # [{filename, content_b64, mime}] 新增的附件


class ReviewIn(BaseModel):
    action: str                 # approve / reject
    reviewer: str = "admin"
    note: Optional[str] = None
    edited_payload: Optional[EmailOut] = None   # 人工可改后再发


@app.post("/email/receive")
def email_receive(m: EmailIn):
    """收件入口: 落库 -> AI 分析(分类/摘要/紧急度/草稿) -> 高风险转人工"""
    row = db_query(
        "SELECT id FROM emails WHERE message_id=%s", (m.message_id or "",), one=True
    )
    if row:
        raise HTTPException(400, "该邮件已处理过 (message_id 重复)")

    # 先落库拿到 id, 再让 AI 分析: 这样 token 记录能关联到具体邮件
    email_id = db_exec(
        "INSERT INTO emails (message_id,direction,sender,subject,body,status,is_read) "
        "VALUES (%s,'in',%s,%s,%s,%s,0)",
        (m.message_id, m.sender, m.subject[:512], m.body, STATUS_PENDING),
        lastrowid=True,
    )
    try:
        ai = analyze_email(m.subject, m.body, scene="email_analyze", ref_id=email_id)
        status = (STATUS_CLOSED if ai["is_spam"]
                  else STATUS_NEED_HUMAN if ai["need_human"] else STATUS_DRAFTING)
        db_exec(
            "UPDATE emails SET summary=%s,category=%s,urgency=%s,ai_reply=%s,status=%s,"
            "is_spam=%s,spam_reason=%s WHERE id=%s",
            (ai["summary"], ai["category"], ai["urgency"], ai["ai_reply"], status,
             int(ai["is_spam"]), (ai.get("spam_reason") or "-")[:255], email_id),
        )
    except Exception as e:
        status = STATUS_PENDING
        ai = {"error": str(e)[:200]}
        print(f"[ai] 分析失败(email #{email_id}): {e}")
    return {
        "email_id": email_id, "status": status,
        "analysis": ai,
        "hint": "need_human=true 表示 AI 建议转人工确认, 详见 GET /email/list",
    }


@app.post("/email/send_draft")
def email_send_draft(m: EmailOut):
    """主动发信 -> 先落邮件表(out) 留痕, 再进 pending_actions 待确认, 不直接发送
    mailbox_id: 指定用哪个已配置邮箱发; 不传则用第一个可用的 SMTP 配置"""
    cfg = get_mailbox_cfg("smtp", m.mailbox_id)
    sender = (cfg or {}).get("username") or ""
    # 未指定/指定无效时退回默认发信号, 保证 payload 里的 mailbox_id 与实际发信账号一致
    mid = (cfg or {}).get("mailbox_id") or m.mailbox_id
    # 先建邮件记录: 这样即使被驳回也有据可查, 不会凭空消失
    eid = db_exec(
        "INSERT INTO emails (direction,sender,recipients,subject,body,ai_reply,status,"
        "mailbox_id,owner) VALUES ('out',%s,%s,%s,%s,%s,%s,%s,%s)",
        (sender, m.to, m.subject[:512], m.body, m.body, STATUS_DRAFTING,
         mid, sender),
        lastrowid=True,
    )
    payload = m.model_dump(exclude={"attachments"})
    payload["mailbox_id"] = mid
    payload["attachment_ids"] = _persist_uploads(eid, m.attachments)

    if not m.need_human:
        # 直接发送: 不进确认队列, 发完把邮件标记为已发送
        atts = _attach_files(payload["attachment_ids"])
        result = _smtp_send(m.to, m.subject, m.body, cfg, atts)
        db_exec("UPDATE emails SET status=%s WHERE id=%s", (STATUS_REPLIED, eid))
        action_id = db_exec(
            "INSERT INTO pending_actions "
            "(email_id,action_type,status,payload,reviewed_by,reviewed_at,review_note) "
            "VALUES (%s,'send_email',%s,%s,'auto',%s,%s)",
            (eid, ACTION_SENT, json.dumps(payload, ensure_ascii=False),
             datetime.now(), f"直接发送: {result}"),
            lastrowid=True,
        )
        return {"status": ACTION_SENT, "action_id": action_id, "email_id": eid,
                "sender": sender, "result": result,
                "attachments": len(payload["attachment_ids"])}

    action_id = db_exec(
        "INSERT INTO pending_actions (email_id,action_type,payload) "
        "VALUES (%s,'send_email',%s)",
        (eid, json.dumps(payload, ensure_ascii=False)),
        lastrowid=True,
    )
    return {
        "action_id": action_id, "email_id": eid, "status": ACTION_WAITING,
        "sender": sender, "attachments": len(payload["attachment_ids"]),
        "hint": "邮件已排队, 请到后台『人工确认』里审批; 驳回后可在『已完善』里找到并重新提交",
    }


@app.post("/email/reply/{email_id}")
def email_reply(email_id: int, m: EmailOut):
    """对某封收件信起草回复; need_human=True 走人工确认门, False 直接发送"""
    mail = db_query("SELECT * FROM emails WHERE id=%s", (email_id,), one=True)
    if not mail:
        raise HTTPException(404, "邮件不存在")
    payload = m.model_dump(exclude={"attachments"})
    # 回复沿用原邮件的收发邮箱, 附件为本次新上传的
    payload["mailbox_id"] = m.mailbox_id or mail.get("mailbox_id")
    payload["attachment_ids"] = _persist_uploads(email_id, m.attachments)

    if m.need_human:
        action_id = db_exec(
            "INSERT INTO pending_actions (email_id,action_type,payload) "
            "VALUES (%s,'send_email',%s)",
            (email_id, json.dumps(payload, ensure_ascii=False)),
            lastrowid=True,
        )
        db_exec("UPDATE emails SET status=%s WHERE id=%s", (STATUS_DRAFTING, email_id))
        return {"action_id": action_id, "status": ACTION_WAITING,
                "attachments": len(payload["attachment_ids"])}

    # 直接发送: 用「这封邮件是哪个邮箱收的」对应的 SMTP 发回
    cfg = get_mailbox_cfg("smtp", payload["mailbox_id"]) or get_mailbox_cfg("smtp")
    atts = _attach_files(payload["attachment_ids"])
    result = _smtp_send(payload["to"], payload["subject"], payload["body"], cfg, atts)
    db_exec("UPDATE emails SET status=%s WHERE id=%s", (STATUS_REPLIED, email_id))
    # 留一条已发送记录, 便于追溯
    action_id = db_exec(
        "INSERT INTO pending_actions "
        "(email_id,action_type,status,payload,reviewed_by,reviewed_at,review_note) "
        "VALUES (%s,'send_email',%s,%s,'auto',%s,%s)",
        (email_id, ACTION_SENT, json.dumps(payload, ensure_ascii=False),
         datetime.now(), f"直接发送: {result}"),
        lastrowid=True,
    )
    return {"status": ACTION_SENT, "action_id": action_id, "result": result,
            "attachments": len(payload["attachment_ids"])}


def _cfg_from_row(row: dict, protocol: str) -> Optional[dict]:
    """把配置行转成协议参数; 该协议没填服务器则返回 None"""
    if not row or not (row.get(f"{protocol}_host") or "").strip():
        return None
    return dict(host=row[f"{protocol}_host"], port=row[f"{protocol}_port"] or
                (993 if protocol == "imap" else 465),
                username=row["username"], password=row["password"],
                use_ssl=int(row[f"{protocol}_ssl"]),
                poll_interval=row.get("poll_interval") or 60,
                mailbox_id=row["id"],
                mark_read=int(row.get("mark_read") or 0))


def get_mailbox_cfg(protocol: str, mailbox_id: Optional[int] = None) -> Optional[dict]:
    """取邮箱配置。
    mailbox_id 不为空 -> 只取该条(用哪个邮箱收的就用哪个邮箱回);
    否则遍历所有启用配置, 取第一条该协议可用的 —— 不再只看 id 最大的那条,
    避免「新增一条没配该协议的配置」把原有可用配置顶掉。
    """
    if mailbox_id:
        # 显式指定时也要是启用状态, 停用的配置不参与发信
        row = db_query("SELECT * FROM mailbox_config WHERE id=%s AND enabled=1",
                       (mailbox_id,), one=True)
        return _cfg_from_row(row, protocol)
    # 默认账号取「最先配置的」(id ASC): 后加的邮箱不会悄悄顶掉已在用的发信号码
    rows = db_query("SELECT * FROM mailbox_config WHERE enabled=1 ORDER BY id ASC") or []
    for row in rows:
        cfg = _cfg_from_row(row, protocol)
        if cfg:
            return cfg
    if protocol == "smtp" and SMTP["host"]:
        return dict(host=SMTP["host"], port=SMTP["port"], username=SMTP["user"],
                    password=SMTP["password"], use_ssl=int(SMTP["ssl"]), mailbox_id=None)
    return None


def _smtp_send(to: str, subject: str, body: str, cfg: Optional[dict] = None,
               attachments: Optional[list] = None):
    """真正发信; attachments=[{filename,path,mime}] -> 组装 multipart/mixed"""
    cfg = cfg or get_mailbox_cfg("smtp")
    atts = [a for a in (attachments or [])
            if a.get("path") and os.path.exists(a["path"])]
    if not cfg:
        if atts:
            return (f"演练模式: 未配置 SMTP, 内容未真正发出 "
                    f"(含 {len(atts)} 个附件: {', '.join(a['filename'] for a in atts)})")
        return "演练模式: 未配置 SMTP, 内容未真正发出"
    if atts:
        msg = MIMEMultipart()
        msg.attach(MIMEText(body, "plain", "utf-8"))
        for a in atts:
            with open(a["path"], "rb") as f:
                data = f.read()
            mime = (a.get("mime") or mimetypes.guess_type(a["filename"])[0]
                    or "application/octet-stream")
            maintype, _, subtype = mime.partition("/")
            part = MIMEBase(maintype or "application", subtype or "octet-stream")
            part.set_payload(data)
            encoders.encode_base64(part)
            # RFC2231 编码, 中文文件名在各家客户端都能正常显示
            part.add_header("Content-Disposition", "attachment",
                            filename=("utf-8", "", a["filename"]))
            msg.attach(part)
    else:
        msg = MIMEText(body, "plain", "utf-8")
    msg["Subject"] = Header(subject, "utf-8")
    msg["From"] = cfg["username"]
    msg["To"] = to
    msg["Message-ID"] = make_msgid()
    if cfg["use_ssl"]:  # 465 直连 SSL
        server = smtplib.SMTP_SSL(cfg["host"], cfg["port"], context=ssl.create_default_context())
    else:               # 587 需 STARTTLS 升级
        server = smtplib.SMTP(cfg["host"], cfg["port"])
        server.starttls(context=ssl.create_default_context())
    with server:
        server.login(cfg["username"], cfg["password"])
        server.sendmail(cfg["username"], [to], msg.as_string())
    return f"已发送 ({cfg['host']})" + (f", 含 {len(atts)} 个附件" if atts else "")


# ---------- 3.4 邮箱配置 (一个邮箱一条, 含 IMAP 收信 + SMTP 发信) ----------
import re

_EMAIL_RE = re.compile(r"^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$")


def _auth_err_hint(e: Exception) -> str:
    """把 IMAP/SMTP 登录类报错翻译成中文排查提示"""
    s = f"{type(e).__name__}: {e}"
    low = s.lower()
    # Gmail 专属: 密码必须是「应用专用密码」, 且要先开两步验证
    if ("application-specific password" in low or "invalid credentials" in low
            or "username and password not accepted" in low):
        return (s + " ← Gmail 排查: ①先在 Google 账号开「两步验证」 ②再生成「应用专用密码」"
                    "(16 位, 填在授权码处, 不是 Google 登录密码) ③Google 账号设置里开启 IMAP "
                    "④国内网络需能访问 imap.gmail.com")
    if "login fail" in low or "password is incorrect" in low or "auth" in low and "fail" in low:
        return (s + " ← 排查: ①账号是否写错(注意逗号/句号) ②必须填「授权码」不是登录密码 "
                "③邮箱设置里要先开启 IMAP/SMTP 服务 ④短时间反复失败会被临时限流, 等10分钟再试")
    if "unsafe login" in low:
        return s + " ← 服务器要求客户端身份声明, 请联系开发者"
    if "refer to" in low or "web login" in low:
        return s + " ← 可能需要先在邮箱网页版完成一次安全验证"
    if "timed out" in low or "getaddrinfo" in low or "connection refused" in low:
        return s + " ← 网络不通: 检查主机/端口, 国内访问 Gmail 需代理"
    return s


class MailboxCfg(BaseModel):
    name: str
    provider: str = "custom"       # qq/exmail/163/gmail/outlook/custom
    username: str
    password: str                  # 授权码; 传 ****** 表示不修改
    imap_host: str = ""
    imap_port: int = 993
    imap_ssl: bool = True
    poll_interval: int = 60
    smtp_host: str = ""
    smtp_port: int = 465
    smtp_ssl: bool = True
    enabled: bool = False
    mark_read: bool = False          # 收取后把真实邮箱里的邮件标为已读
    remark: Optional[str] = None


def _mask(rows):
    for r in rows:
        r["password"] = "******" if r.get("password") else ""
        r["created_at"] = str(r["created_at"])
        r["updated_at"] = str(r["updated_at"])
    return rows


@app.get("/mailbox/config")
def mailbox_list():
    rows = _mask(db_query("SELECT * FROM mailbox_config ORDER BY id DESC") or [])
    return {"count": len(rows), "items": rows}


@app.post("/mailbox/config")
def mailbox_create(c: MailboxCfg):
    if not (c.imap_host or c.smtp_host):
        raise HTTPException(400, "IMAP 和 SMTP 至少要配一个")
    if not _EMAIL_RE.match(c.username.strip()):
        raise HTTPException(400, f"邮箱账号格式不对: 「{c.username}」— 应形如 name@qq.com (检查是否把 . 打成了 ,)")
    cid = db_exec(
        "INSERT INTO mailbox_config (name,provider,username,password,imap_host,imap_port,"
        "imap_ssl,poll_interval,smtp_host,smtp_port,smtp_ssl,enabled,mark_read,remark) "
        "VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
        (c.name, c.provider, c.username, c.password, c.imap_host, c.imap_port,
         int(c.imap_ssl), c.poll_interval, c.smtp_host, c.smtp_port,
         int(c.smtp_ssl), int(c.enabled), int(c.mark_read), c.remark),
        lastrowid=True,
    )
    return {"id": cid, "msg": "已新增"}


@app.put("/mailbox/config/{cid}")
def mailbox_update(cid: int, c: MailboxCfg):
    old = db_query("SELECT * FROM mailbox_config WHERE id=%s", (cid,), one=True)
    if not old:
        raise HTTPException(404, "配置不存在")
    if not _EMAIL_RE.match(c.username.strip()):
        raise HTTPException(400, f"邮箱账号格式不对: 「{c.username}」— 应形如 name@qq.com (检查是否把 . 打成了 ,)")
    pwd = old["password"] if c.password in ("******", "") else c.password
    db_exec(
        "UPDATE mailbox_config SET name=%s,provider=%s,username=%s,password=%s,"
        "imap_host=%s,imap_port=%s,imap_ssl=%s,poll_interval=%s,"
        "smtp_host=%s,smtp_port=%s,smtp_ssl=%s,enabled=%s,mark_read=%s,remark=%s WHERE id=%s",
        (c.name, c.provider, c.username, pwd, c.imap_host, c.imap_port,
         int(c.imap_ssl), c.poll_interval, c.smtp_host, c.smtp_port,
         int(c.smtp_ssl), int(c.enabled), int(c.mark_read), c.remark, cid),
    )
    return {"id": cid, "msg": "已保存"}


@app.delete("/mailbox/config/{cid}")
def mailbox_delete(cid: int):
    if not db_exec("DELETE FROM mailbox_config WHERE id=%s", (cid,)):
        raise HTTPException(404, "配置不存在")
    return {"msg": "已删除"}


# ---------- 3.5 IMAP 自动收信 ----------
IMAP_STATE = {"running": False}          # 全局: 仅记录线程是否启动
MAILBOX_STATES: dict = {}                # 每个邮箱一条: {mailbox_id: {...}}
ATTACH_STATE = {"last_run": None, "last_report": None, "last_error": None}  # 清理任务状态


def _decode_str(s) -> str:
    if not s:
        return ""
    try:
        return str(make_header(decode_header(str(s))))
    except Exception:
        return str(s)


class _HTML2Text(HTMLParser):
    """把 HTML 邮件转成可读纯文本: 去标签/注释/script/style, 块级元素换行, 实体自动解码"""
    BLOCK = {"p", "div", "br", "tr", "table", "thead", "tbody", "ul", "ol", "li",
             "h1", "h2", "h3", "h4", "h5", "h6", "blockquote", "section", "hr", "pre"}
    IGNORE = {"script", "style", "head", "title", "o:p"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts = []
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in self.IGNORE:
            self._skip += 1
        elif tag in self.BLOCK:
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in self.IGNORE:
            if self._skip:
                self._skip -= 1
        elif tag in self.BLOCK:
            self.parts.append("\n")

    def handle_data(self, data):
        if not self._skip:
            self.parts.append(data)

    def text(self) -> str:
        t = "".join(self.parts)
        t = re.sub(r"[ \t\xa0]+", " ", t)
        t = re.sub(r"\n\s*\n+", "\n\n", t)
        return t.strip()


def _html_to_text(html: str) -> str:
    try:
        p = _HTML2Text()
        p.feed(html)
        p.close()
        return p.text()
    except Exception:
        return re.sub(r"<[^>]+>", " ", html)


_JUNK_LINE = re.compile(r"^\s*(<!--.*?-->|<!--\[\s*if[^\n]*|<!\[endif\]-->)\s*$", re.I)


def _clean_text(t: str) -> str:
    """清理纯文本: 去掉整行的 HTML 条件注释(如 <!--[if !mso]><!--> / <!--[if mso]> / <![endif]-->), 压缩连续空行"""
    lines = [ln for ln in t.splitlines() if not _JUNK_LINE.match(ln)]
    t = "\n".join(lines)
    t = re.sub(r"\n\s*\n+", "\n\n", t)
    return t.strip()


def _extract_body(msg) -> str:
    """取邮件正文: 优先 text/plain; plain 带模板垃圾(mso 条件注释)或缺失时, 用 text/html 转纯文本"""
    def _dec(part):
        try:
            return part.get_payload(decode=True).decode(
                part.get_content_charset() or "utf-8", "ignore")
        except Exception:
            return ""
    def _disp(part):
        return str(part.get("Content-Disposition") or "")

    plain = html = None
    for part in (msg.walk() if msg.is_multipart() else [msg]):
        if "attachment" in _disp(part):
            continue
        if part.get_content_type() == "text/plain" and plain is None:
            plain = _dec(part)
        elif part.get_content_type() == "text/html" and html is None:
            html = _dec(part)

    if plain and "<!--" not in plain and "[if " not in plain:
        return _clean_text(plain)
    if html:
        t = _html_to_text(html)
        if t:
            return t
    return _clean_text(plain or "")


def _safe_filename(name: str, fallback: str = "attachment.bin") -> str:
    """净化文件名: 只保留最后一段, 去控制字符, 防目录穿越; 中文原样保留"""
    n = (name or "").replace("\\", "/").split("/")[-1]
    n = re.sub(r'[\x00-\x1f<>:"|?*]', "_", n).strip().strip(".")
    if not n:
        n = fallback
    if len(n) > 120:
        stem, ext = os.path.splitext(n)
        n = stem[:max(1, 120 - len(ext))] + ext
    return n


def _ext_check(filename: str):
    """类型黑/白名单校验 -> (是否通过, 拒绝原因)"""
    ext = os.path.splitext(filename or "")[1].lower()
    if ext in ATTACH_BLOCK_EXT:
        return False, f"出于安全考虑, 不允许收发 {ext} 文件"
    if ATTACH_ALLOW_EXT.strip():
        allow = {e.strip().lower() for e in ATTACH_ALLOW_EXT.split(",") if e.strip()}
        if ext not in allow:
            return False, f"不支持的附件类型 {ext or '(无扩展名)'}"
    return True, ""


def _attach_save(data: bytes, filename: str, *, email_id=None,
                 direction: str = "in", mime: str = "") -> dict:
    """附件落盘 + 入库; 同名不同内容自动加 hash 后缀, 同名同内容复用文件"""
    name = _safe_filename(filename)
    digest = hashlib.sha256(data).hexdigest()
    folder = os.path.join(ATTACH_DIR, str(email_id or "tmp"))
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, name)
    if os.path.exists(path):
        try:
            with open(path, "rb") as f:
                same = hashlib.sha256(f.read()).hexdigest() == digest
        except Exception:
            same = False
        if not same:                      # 同名不同内容 -> 加 hash 前缀避免覆盖
            stem, ext = os.path.splitext(name)
            path = os.path.join(folder, f"{stem}_{digest[:8]}{ext}")
    if not os.path.exists(path):
        with open(path, "wb") as f:
            f.write(data)
    mime = mime or mimetypes.guess_type(name)[0] or "application/octet-stream"
    aid = db_exec(
        "INSERT INTO email_attachments (email_id,direction,filename,mime,size,path,sha256) "
        "VALUES (%s,%s,%s,%s,%s,%s,%s)",
        (email_id, direction, name, mime, len(data), path, digest),
        lastrowid=True,
    )
    return {"id": aid, "filename": name, "mime": mime, "size": len(data)}


def _extract_attachments(msg) -> list:
    """从邮件对象里取出附件 -> [(filename, bytes, mime)], 超限/类型不允许的跳过"""
    out, total, skipped = [], 0, []
    for part in msg.walk():
        if part.get_content_maintype() == "multipart":
            continue
        fname = part.get_filename()
        if not fname:
            continue                      # 没有文件名 = 正文段落, 不是附件
        try:
            data = part.get_payload(decode=True) or b""
        except Exception:
            continue
        if not data:
            continue
        ok, why = _ext_check(fname)
        if not ok:
            skipped.append(f"{fname}({why})")
            continue
        if len(data) > MAX_ATTACH_FILE:
            skipped.append(f"{fname}(超过单文件 {MAX_ATTACH_FILE // 1048576}MB)")
            continue
        if total + len(data) > MAX_ATTACH_TOTAL:
            skipped.append(f"{fname}(超过单封合计 {MAX_ATTACH_TOTAL // 1048576}MB)")
            continue
        total += len(data)
        out.append((fname, data, part.get_content_type()))
    if skipped:
        print(f"[attach] 已跳过: {', '.join(skipped)}")
    return out


def _attachments_of(email_id: int) -> list:
    """某封邮件的附件清单 (不含磁盘路径)"""
    rows = db_query(
        "SELECT id,filename,mime,size,direction,created_at FROM email_attachments "
        "WHERE email_id=%s ORDER BY id", (email_id,)) or []
    for r in rows:
        r["created_at"] = str(r["created_at"]) if r["created_at"] else None
    return rows


def _persist_uploads(email_id, items) -> list:
    """把前端 base64 上传的附件存盘 + 入库, 返回附件 id 列表"""
    ids, total = [], 0
    for it in (items or []):
        get = (lambda k, d="": (it.get(k, d) if isinstance(it, dict)
                                else getattr(it, k, d) or d))
        fname = get("filename")
        try:
            raw = base64.b64decode(get("content_b64") or "", validate=False)
        except Exception:
            raise HTTPException(400, f"附件「{fname}」内容解析失败")
        if not raw:
            continue
        ok, why = _ext_check(fname)
        if not ok:
            raise HTTPException(400, f"{fname}: {why}")
        if len(raw) > MAX_ATTACH_FILE:
            raise HTTPException(400, f"{fname} 超过单文件上限 {MAX_ATTACH_FILE // 1048576}MB")
        total += len(raw)
        if total > MAX_ATTACH_TOTAL:
            raise HTTPException(400, f"附件合计超过 {MAX_ATTACH_TOTAL // 1048576}MB")
        rec = _attach_save(raw, fname, email_id=email_id, direction="out",
                           mime=get("mime"))
        ids.append(rec["id"])
    return ids


def _attach_files(ids) -> list:
    """附件 id -> 发信用的 [{filename,path,mime}] (文件已不存在则跳过)"""
    ids = [int(i) for i in (ids or []) if str(i).isdigit()]
    if not ids:
        return []
    ph = ",".join(["%s"] * len(ids))
    rows = db_query(
        f"SELECT id,filename,mime,path FROM email_attachments WHERE id IN ({ph})",
        tuple(ids)) or []
    out = []
    for r in rows:
        if r["path"] and os.path.exists(r["path"]):
            out.append({"filename": r["filename"], "mime": r["mime"], "path": r["path"]})
        else:
            print(f"[attach] 附件文件已丢失, 跳过: {r['filename']}")
    return out


def _fmt_bytes(n) -> str:
    n = float(n or 0)
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.1f}{unit}" if unit != "B" else f"{int(n)}B"
        n /= 1024
    return f"{n:.1f}GB"


def _cleanup_attachments(dry_run: bool = True, days: int = None) -> dict:
    """清理孤儿附件 (默认只预览不删除)

    三类要清的:
      1) 记录指向的邮件已经不存在 (孤儿记录)
      2) 临时上传 (email_id 为空) 且超过 N 天没被认领
      3) 磁盘上有文件、但库里没有任何记录引用 (孤儿文件, 只清 ATTACH_DIR 内的)
    另外只报告不删除: 记录还在但磁盘文件丢失 (可能手工删了, 留给人工判断)
    """
    days = ATTACH_ORPHAN_DAYS if days is None else max(0, days)
    base = os.path.abspath(ATTACH_DIR)
    rows = db_query("SELECT id,email_id,filename,size,path,created_at "
                    "FROM email_attachments") or []
    dead_rows = [r for r in rows
                 if r["email_id"] is not None
                 and not db_query("SELECT 1 AS x FROM emails WHERE id=%s",
                                  (r["email_id"],), one=True)]
    cutoff = datetime.now() - timedelta(days=days)
    tmp_rows = [r for r in rows
                if r["email_id"] is None and r["created_at"] and r["created_at"] < cutoff]
    missing = [r for r in rows if not (r["path"] and os.path.exists(r["path"]))]

    # 磁盘文件 vs 库里引用
    referenced = {os.path.normcase(os.path.abspath(r["path"])) for r in rows if r["path"]}
    disk_files = []
    for root, _dirs, files in os.walk(base):
        for fn in files:
            fp = os.path.abspath(os.path.join(root, fn))
            if not os.path.normcase(fp).startswith(os.path.normcase(base)):
                continue
            disk_files.append(fp)
    # 刚写入的文件可能是正在上传/发送中的, 1 小时内不动
    fresh = datetime.now() - timedelta(hours=1)
    orphan_files = []
    for fp in disk_files:
        if os.path.normcase(fp) in referenced:
            continue
        try:
            if datetime.fromtimestamp(os.path.getmtime(fp)) > fresh:
                continue
        except Exception:
            pass
        orphan_files.append(fp)

    to_del_rows = dead_rows + tmp_rows
    report = {
        "dry_run": bool(dry_run),
        "days": days,
        "rows": len(rows),
        "rows_bytes": sum(int(r["size"] or 0) for r in rows),
        "disk_files": len(disk_files),
        "dead_rows": len(dead_rows),
        "dead_bytes": sum(int(r["size"] or 0) for r in dead_rows),
        "tmp_rows": len(tmp_rows),
        "orphan_files": len(orphan_files),
        "orphan_files_bytes": sum(os.path.getsize(f) for f in orphan_files
                                  if os.path.exists(f)),
        "missing_files": len(missing),
        "samples": [r["filename"] for r in (to_del_rows[:5])] +
                   [os.path.basename(f) for f in orphan_files[:5]],
    }
    if dry_run:
        report["msg"] = (f"预览: 可清理 {len(to_del_rows)} 条记录 + "
                         f"{len(orphan_files)} 个孤儿文件")
        return report

    for r in to_del_rows:
        db_exec("DELETE FROM email_attachments WHERE id=%s", (r["id"],))
        if not db_query("SELECT COUNT(*) c FROM email_attachments WHERE path=%s",
                        (r["path"],), one=True).get("c"):
            try:
                if os.path.exists(r["path"]):
                    os.remove(r["path"])
            except Exception as e:
                print(f"[clean] 删文件失败 {r['path']}: {e}")
    for fp in orphan_files:
        try:
            os.remove(fp)
        except Exception as e:
            print(f"[clean] 删孤儿文件失败 {fp}: {e}")
    # 顺手清空的邮件子目录
    for d in os.listdir(base):
        p = os.path.join(base, d)
        if os.path.isdir(p) and not os.listdir(p):
            try:
                os.rmdir(p)
            except Exception:
                pass
    report["deleted_rows"] = len(to_del_rows)
    report["deleted_files"] = len(orphan_files)
    report["msg"] = (f"已清理 {len(to_del_rows)} 条记录、{len(orphan_files)} 个孤儿文件")
    print(f"[clean] {report['msg']}")
    return report


ATTACH_ORPHAN_DAYS = max(0, int(os.getenv("AIWORK_ATTACH_ORPHAN_DAYS", "7")))
ATTACH_CLEAN_INTERVAL = max(3600, int(os.getenv("AIWORK_ATTACH_CLEAN_HOURS", "24")) * 3600)
# 启动后多久跑第一次清理 (默认 5 分钟, 留出启动/收信的平稳期)
ATTACH_CLEAN_FIRST = max(5, int(os.getenv("AIWORK_ATTACH_CLEAN_FIRST_SEC", "300")))


def fetch_imap(limit: int = 20, cfg: dict = None, mailbox_id: int = None) -> dict:
    """拉取未读邮件 -> AI 分析 -> 入库 (按 Message-ID 去重, 不标已读)
    cfg/mailbox_id 不传时自动取一条启用的 IMAP 配置"""
    if cfg is None:
        cfg = get_mailbox_cfg("imap")
        if cfg:
            row = db_query("SELECT id FROM mailbox_config WHERE enabled=1 "
                           "AND imap_host<>'' ORDER BY id DESC LIMIT 1", (), one=True)
            mailbox_id = row["id"] if row else None
    if not cfg:
        return {"fetched": 0, "unread": None, "msg": "未配置 IMAP, 无法收信", "items": []}
    import imaplib
    if cfg["use_ssl"]:
        s = imaplib.IMAP4_SSL(cfg["host"], cfg["port"])
    else:
        s = imaplib.IMAP4(cfg["host"], cfg["port"])
        s.starttls(ssl.create_default_context())
    s.login(cfg["username"], cfg["password"])
    if "ID" not in imaplib.Commands:          # 163/QQ 要求
        imaplib.Commands["ID"] = ("AUTH", "SELECTED")
    try:
        s._simple_command("ID", '("name" "AIWork" "version" "0.1")')
        s._untagged_response(typ="OK", typ2=None, name="ID")
    except Exception:
        pass
    typ, _ = s.select("INBOX")
    if typ != "OK":
        s.logout()
        raise RuntimeError("打开收件箱失败")

    _, data = s.search(None, "UNSEEN")
    nums = data[0].split()[::-1][:limit]      # 最新的在前
    unread_total = len(data[0].split())       # 未读总数(不受 limit 影响)
    items = []
    def _mark_seen(num):
        # 「收取后同步已读」: 把真实邮箱里的这封标为已读 (失败不影响收信)
        if not cfg.get("mark_read"):
            return
        try:
            s.store(num, "+FLAGS", "(\\Seen)")
        except Exception as e:
            print(f"[imap] 同步已读失败({cfg['username']} #{num.decode()}): {e}")

    for num in nums:
        try:
            # 用 BODY.PEEK[] 而不是 RFC822: 后者会隐式把邮件标为已读, 影响用户邮箱
            typ, d = s.fetch(num, "(BODY.PEEK[])")
            if typ != "OK" or not d or not d[0]:
                continue
            msg = email_lib.message_from_bytes(d[0][1], policy=policy.default)
            mid = (msg.get("Message-ID") or f"{cfg['username']}-{num.decode()}").strip()
            if db_query("SELECT id FROM emails WHERE message_id=%s", (mid,), one=True):
                _mark_seen(num)           # 已收过; 开关开着时补标已读
                continue
            _mark_seen(num)               # 新邮件: 入库前就标, 避免下轮重复
            subject = _decode_str(msg.get("Subject")) or "(无主题)"
            sender = parseaddr(str(msg.get("From") or ""))[1] or cfg["username"]
            body = _extract_body(msg)
            # 先插后分析: 保证 token 记录能挂到这封邮件上
            eid = db_exec(
                "INSERT INTO emails (message_id,direction,sender,subject,body,status,"
                "mailbox_id,owner,is_read) VALUES (%s,'in',%s,%s,%s,%s,%s,%s,0)",
                (mid, sender, subject[:512], body, STATUS_PENDING,
                 mailbox_id, cfg["username"]),
                lastrowid=True,
            )
            # 附件落盘 (只有新收到的邮件才有原始报文, 历史邮件补不回来)
            atts = []
            try:
                for fname, data, mime in _extract_attachments(msg):
                    atts.append(_attach_save(data, fname, email_id=eid,
                                             direction="in", mime=mime))
            except Exception as e:
                print(f"[attach] 附件保存失败(email #{eid}): {e}")
            if atts:
                print(f"[attach] email #{eid} 存下 {len(atts)} 个附件: "
                      f"{[a['filename'] for a in atts]}")
            # 让 AI 知道有附件 (只喂文件名, 不喂二进制)
            ai_body = body
            if atts:
                ai_body += "\n\n[附件] " + ", ".join(a["filename"] for a in atts)
            ai = analyze_email(subject, ai_body, scene="email_analyze", ref_id=eid)
            # 垃圾邮件直接归档: 不进待办, 也不出现在收件箱列表
            status = (STATUS_CLOSED if ai["is_spam"]
                      else STATUS_NEED_HUMAN if ai["need_human"] else STATUS_DRAFTING)
            db_exec(
                "UPDATE emails SET summary=%s,category=%s,urgency=%s,ai_reply=%s,status=%s,"
                "is_spam=%s,spam_reason=%s WHERE id=%s",
                (ai["summary"], ai["category"], ai["urgency"], ai["ai_reply"], status,
                 int(ai["is_spam"]), (ai.get("spam_reason") or "-")[:255], eid),
            )
            if ai["is_spam"]:
                print(f"[imap] 已判断为垃圾邮件并归档: {subject[:40]}")
            items.append({"email_id": eid, "subject": subject, "category": ai["category"],
                          "urgency": ai["urgency"], "status": status,
                          "attachments": atts})
        except Exception as e:
            print(f"[imap] 解析邮件失败: {e}")
    try:
        s.logout()
    except Exception:
        pass
    return {"fetched": len(items), "unread": unread_total,
            "msg": f"本次收取 {len(items)} 封新邮件", "items": items}


def _active_imap_cfgs() -> list:
    """所有启用且填了 IMAP 的邮箱配置"""
    return db_query(
        "SELECT * FROM mailbox_config WHERE enabled=1 AND imap_host<>'' ORDER BY id"
    ) or []


def _cfg_of(row: dict) -> dict:
    return dict(host=row["imap_host"], port=row["imap_port"], username=row["username"],
                password=row["password"], use_ssl=int(row["imap_ssl"]),
                poll_interval=row.get("poll_interval") or 60,
                mark_read=int(row.get("mark_read") or 0))


def _imap_worker():
    """后台轮询线程: 支持多个邮箱, 每个按自己的间隔跑; 配置改动下一轮自动生效
    顺便当清理定时器: 每 ATTACH_CLEAN_INTERVAL 秒清一次孤儿附件 (启动 5 分钟后首次)"""
    next_run = {}
    next_clean = time.time() + ATTACH_CLEAN_FIRST
    while True:
        # --- 孤儿附件定期清理 (只清确定的垃圾, 1 小时内的新文件不动) ---
        if time.time() >= next_clean:
            next_clean = time.time() + ATTACH_CLEAN_INTERVAL
            try:
                rep = _cleanup_attachments(dry_run=False)
                ATTACH_STATE.update(last_run=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                    last_report=rep)
            except Exception as e:
                print(f"[clean] 定期清理失败: {e}")
                ATTACH_STATE.update(last_error=str(e)[:200])
        rows = _active_imap_cfgs()
        active = {r["id"] for r in rows}
        for r in rows:
            st = MAILBOX_STATES.setdefault(
                r["id"], {"mailbox_id": r["id"], "mailbox": r["name"],
                          "account": r["username"], "last_run": None, "last_fetched": 0,
                          "unread": None, "last_msg": "待机中", "last_error": None,
                          "total": 0, "interval": r.get("poll_interval") or 60})
            st.update(mailbox=r["name"], account=r["username"],
                      interval=r.get("poll_interval") or 60)
            if time.time() < next_run.get(r["id"], 0):
                continue
            next_run[r["id"]] = time.time() + (r.get("poll_interval") or 60)
            try:
                res = fetch_imap(cfg=_cfg_of(r), mailbox_id=r["id"])
                st.update(last_run=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                          last_fetched=res["fetched"], last_msg=res["msg"],
                          unread=res.get("unread"), last_error=None)
                st["total"] += res["fetched"]
            except Exception as e:
                st.update(last_run=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                          last_error=_auth_err_hint(e), last_msg="收取失败")
                print(f"[imap#{r['id']}] {st['last_error']}")
        for k in list(MAILBOX_STATES):          # 清理已删除/停用的邮箱
            if k not in active:
                MAILBOX_STATES.pop(k, None)
                next_run.pop(k, None)
        time.sleep(5)


@app.post("/email/fetch_now")
def email_fetch_now(limit: int = 20, mailbox_id: Optional[int] = None):
    """立即收信: 不传 mailbox_id 则收所有启用邮箱"""
    rows = [r for r in _active_imap_cfgs()
            if mailbox_id is None or r["id"] == mailbox_id]
    if not rows:
        return {"fetched": 0, "unread": None, "msg": "没有启用且配置了 IMAP 的邮箱", "items": []}
    all_items, fetched = [], 0
    for r in rows:
        try:
            res = fetch_imap(limit, cfg=_cfg_of(r), mailbox_id=r["id"])
            st = MAILBOX_STATES.setdefault(
                r["id"], {"mailbox_id": r["id"], "mailbox": r["name"], "account": r["username"],
                          "last_run": None, "last_fetched": 0, "unread": None,
                          "last_msg": "", "last_error": None, "total": 0,
                          "interval": r.get("poll_interval") or 60})
            st.update(last_run=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                      last_fetched=res["fetched"], last_msg=res["msg"],
                      unread=res.get("unread"), last_error=None)
            st["total"] += res["fetched"]
            fetched += res["fetched"]
            all_items += res["items"]
        except Exception as e:
            raise HTTPException(500, f"邮箱「{r['name']}」收信失败: {_auth_err_hint(e)}")
    return {"fetched": fetched, "unread": sum(s.get("unread") or 0
            for s in MAILBOX_STATES.values()), "msg": f"本次共收取 {fetched} 封新邮件",
            "items": all_items}


@app.get("/email/fetch_status")
def email_fetch_status():
    """每个邮箱各自的轮询状态 + 汇总"""
    mbs = list(MAILBOX_STATES.values())
    return {
        "running": IMAP_STATE["running"], "mailbox_count": len(mbs),
        "unread": sum(m.get("unread") or 0 for m in mbs),
        "imap_configured": bool(mbs), "mailboxes": mbs,
        "last_run": max((m["last_run"] for m in mbs if m["last_run"]), default=None),
        "interval": min((m["interval"] for m in mbs), default=60),
    }


def _probe(protocol: str, cfg: dict) -> dict:
    """单协议连接测试"""
    try:
        if protocol == "imap":
            import imaplib
            if cfg["use_ssl"]:
                s = imaplib.IMAP4_SSL(cfg["host"], cfg["port"])
            else:
                s = imaplib.IMAP4(cfg["host"], cfg["port"])
                s.starttls(ssl.create_default_context())
            s.login(cfg["username"], cfg["password"])
            # 163/QQ 等要求客户端发送 ID 扩展命令, 否则后续操作会被拒绝
            if "ID" not in imaplib.Commands:
                imaplib.Commands["ID"] = ("AUTH", "SELECTED")
            try:
                s._simple_command("ID", '("name" "AIWork" "version" "0.1")')
                s._untagged_response(typ="OK", typ2=None, name="ID")
            except Exception:
                pass
            typ, _ = s.select("INBOX")
            if typ != "OK":
                raise RuntimeError(f"打开收件箱失败: {_}")
            _, data = s.search(None, "UNSEEN")
            unread = len(data[0].split()) if data and data[0] else 0
            s.logout()
            return {"protocol": "imap", "ok": True, "msg": f"IMAP 连接成功, 收件箱未读 {unread} 封"}
        else:
            if cfg["use_ssl"]:
                s = smtplib.SMTP_SSL(cfg["host"], cfg["port"], context=ssl.create_default_context())
            else:
                s = smtplib.SMTP(cfg["host"], cfg["port"])
                s.starttls(context=ssl.create_default_context())
            s.login(cfg["username"], cfg["password"])
            s.quit()
            return {"protocol": "smtp", "ok": True, "msg": "SMTP 连接成功, 可以发信"}
    except Exception as e:
        return {"protocol": protocol, "ok": False,
                "msg": f"{protocol.upper()} 连接失败: {type(e).__name__}: {e}"}


@app.post("/mailbox/config/{cid}/test")
def mailbox_test(cid: int, which: str = "both"):
    """测试连接: which = imap / smtp / both (默认两个都测)"""
    cfg = db_query("SELECT * FROM mailbox_config WHERE id=%s", (cid,), one=True)
    if not cfg:
        raise HTTPException(404, "配置不存在")
    results = []
    if which in ("imap", "both") and cfg.get("imap_host"):
        results.append(_probe("imap", dict(host=cfg["imap_host"], port=cfg["imap_port"],
                                           username=cfg["username"], password=cfg["password"],
                                           use_ssl=int(cfg["imap_ssl"]))))
    if which in ("smtp", "both") and cfg.get("smtp_host"):
        results.append(_probe("smtp", dict(host=cfg["smtp_host"], port=cfg["smtp_port"],
                                           username=cfg["username"], password=cfg["password"],
                                           use_ssl=int(cfg["smtp_ssl"]))))
    if not results:
        return {"ok": False, "msg": "该协议未配置服务器地址", "results": []}
    return {"ok": all(r["ok"] for r in results),
            "msg": " | ".join(r["msg"] for r in results), "results": results}


class RedraftIn(BaseModel):
    note: str = ""          # 驳回原因/修改意见


@app.get("/mailbox/senders")
def mailbox_senders():
    """发信时可选用的发件邮箱 (启用 + 填了 SMTP 的配置)"""
    rows = db_query(
        "SELECT id, name, username, provider FROM mailbox_config "
        "WHERE enabled=1 AND smtp_host<>'' ORDER BY id") or []
    return {"count": len(rows), "items": rows}


@app.post("/email/{email_id}/spam")
def email_mark_spam(email_id: int, value: int = 1, reason: str = ""):
    """人工标记/取消垃圾邮件。标记=从收件箱列表移出并归档; 取消=回到待确认"""
    mail = db_query("SELECT id FROM emails WHERE id=%s", (email_id,), one=True)
    if not mail:
        raise HTTPException(404, "邮件不存在")
    is_spam = 1 if value else 0
    db_exec(
        "UPDATE emails SET is_spam=%s, spam_reason=%s, status=%s WHERE id=%s",
        (is_spam,
         (reason or ("人工标记为垃圾" if is_spam else "-"))[:255],
         STATUS_CLOSED if is_spam else STATUS_DRAFTING, email_id),
    )
    # 被标为垃圾的邮件不该还挂在待审批队列里
    if is_spam:
        db_exec("UPDATE pending_actions SET status=%s WHERE email_id=%s AND status=%s",
                (ACTION_REJECTED, email_id, ACTION_WAITING))
    return {"email_id": email_id, "is_spam": is_spam,
            "msg": "已移入垃圾邮件(不进列表)" if is_spam else "已恢复为正常邮件"}


@app.post("/email/rescan_spam")
def email_rescan_spam(limit: int = 20):
    """对历史邮件补跑一次垃圾判断 (只处理还没判过的, 会消耗 token)"""
    rows = db_query(
        "SELECT id, subject, body FROM emails WHERE direction='in' AND IFNULL(is_spam,0)=0 "
        "AND (spam_reason IS NULL OR spam_reason='') ORDER BY id DESC LIMIT %s",
        (min(limit, 100),)) or []
    spam_hit = 0
    for m in rows:
        ai = analyze_email(m["subject"] or "", m["body"] or "",
                           scene="spam_check", ref_id=m["id"])
        if ai["is_spam"]:
            spam_hit += 1
            db_exec(
                "UPDATE emails SET is_spam=1, spam_reason=%s, status=%s WHERE id=%s",
                ((ai.get("spam_reason") or "AI 判定为垃圾")[:255], STATUS_CLOSED, m["id"]))
            db_exec("UPDATE pending_actions SET status=%s WHERE email_id=%s AND status=%s",
                    (ACTION_REJECTED, m["id"], ACTION_WAITING))
        else:
            db_exec("UPDATE emails SET spam_reason='-' WHERE id=%s", (m["id"],))
    return {"checked": len(rows), "spam": spam_hit,
            "msg": f"已检测 {len(rows)} 封, 判定为垃圾 {spam_hit} 封"}


@app.post("/email/redraft/{email_id}")
def email_redraft(email_id: int, r: RedraftIn):
    """AI 回复: 起草/重写回复, 并直接进入人工确认队列
    note 可留空 —— 留空=直接起草, 有值=按人工意见改写(走"完善"闭环)"""
    mail = db_query("SELECT * FROM emails WHERE id=%s", (email_id,), one=True)
    if not mail:
        raise HTTPException(404, "邮件不存在")
    feedback = (r.note or "").strip()
    ai = analyze_email(mail["subject"], mail["body"], feedback=feedback or None,
                       scene="email_redraft", ref_id=email_id)
    status = STATUS_NEED_HUMAN if ai["need_human"] else STATUS_DRAFTING
    db_exec(
        "UPDATE emails SET ai_reply=%s, summary=%s, category=%s, urgency=%s, "
        "status=%s, review_note=%s WHERE id=%s",
        (ai["ai_reply"], ai["summary"], ai["category"], ai["urgency"], status,
         (f"按意见重拟: {feedback}" if feedback else "AI 起草回复")[:1024], email_id),
    )
    # 拟人回复直接进人工确认队列: 已有待办就地更新, 没有就新建 —— 一封邮件恒定一条活跃待办
    subj = mail["subject"] or ""
    payload = {
        "to": mail["sender"] or "",
        "subject": subj if subj.lower().startswith("re:") else "Re: " + subj,
        "body": ai["ai_reply"], "need_human": True,
        "mailbox_id": mail.get("mailbox_id"),
    }
    act = db_query("SELECT id, payload FROM pending_actions WHERE email_id=%s AND status=%s",
                   (email_id, ACTION_WAITING), one=True)
    if act:
        # 重拟只改正文, 之前挂上的附件要保留
        try:
            old = json.loads(act["payload"] or "{}")
        except Exception:
            old = {}
        if old.get("attachment_ids"):
            payload["attachment_ids"] = old["attachment_ids"]
        db_exec("UPDATE pending_actions SET payload=%s, review_note=%s, "
                "reviewed_by=NULL, reviewed_at=NULL WHERE id=%s",
                (json.dumps(payload, ensure_ascii=False),
                 (feedback or "AI 重新起草")[:1024], act["id"]))
        action_id = act["id"]
        msg = f"已更新待办 #{action_id}"
    else:
        action_id = db_exec(
            "INSERT INTO pending_actions (email_id,action_type,payload,review_note) "
            "VALUES (%s,'send_email',%s,%s)",
            (email_id, json.dumps(payload, ensure_ascii=False),
             (feedback or "AI 起草回复")[:1024]), lastrowid=True)
        msg = f"已进入人工确认队列 #{action_id}"
    return {"email_id": email_id, "status": status, "ai_reply": ai["ai_reply"],
            "action_id": action_id,
            "msg": msg + ", 到『人工确认』审批后才会真正发出"}


@app.get("/email/list")
def email_list(status: Optional[str] = None, limit: int = 20, offset: int = 0,
               direction: Optional[str] = None, spam: str = "0",
               unread: Optional[str] = None):
    """direction: in 收件 / out 发件 / 不传=全部
    spam: '0' 排除垃圾邮件(默认) / '1' 只看垃圾邮件 / 'all' 全部
    unread: '1' 只看未读 / '0' 只看已读 / 不传=全部
    每行附带这封邮件累计消耗的 AI token (用于和「Token 消耗明细」对照)"""
    where = " FROM emails e WHERE 1=1"
    args: list = []
    if spam == "0":
        where += " AND IFNULL(e.is_spam,0)=0"
    elif spam == "1":
        where += " AND e.is_spam=1"
    if status:
        where += " AND e.status=%s"
        args.append(status)
    if direction in ("in", "out"):
        where += " AND e.direction=%s"
        args.append(direction)
    if unread == "1":
        where += " AND IFNULL(e.is_read,1)=0"
    elif unread == "0":
        where += " AND IFNULL(e.is_read,1)=1"
    total = (db_query("SELECT COUNT(*) c" + where, tuple(args), one=True) or {}).get("c", 0)
    unread_cnt = (db_query(
        "SELECT COUNT(*) c" + where + " AND IFNULL(e.is_read,1)=0",
        tuple(args), one=True) or {}).get("c", 0)
    sql = (
        "SELECT e.*, "
        "(SELECT COUNT(*) FROM llm_usage u WHERE u.ref_type='email' AND u.ref_id=e.id) ai_calls, "
        "(SELECT COALESCE(SUM(u.total_tokens),0) FROM llm_usage u "
        " WHERE u.ref_type='email' AND u.ref_id=e.id) ai_tokens, "
        "(SELECT COALESCE(SUM(u.cost),0) FROM llm_usage u "
        " WHERE u.ref_type='email' AND u.ref_id=e.id) ai_cost, "
        "(SELECT COUNT(*) FROM email_attachments t WHERE t.email_id=e.id) attach_count "
        + where + " ORDER BY e.id DESC LIMIT %s OFFSET %s"
    )
    lim = max(1, min(limit, 200))
    rows = db_query(sql, (*args, lim, max(0, offset))) or []
    for r in rows:
        r["created_at"] = str(r["created_at"])
        r["updated_at"] = str(r["updated_at"])
        r["ai_tokens"] = int(r.get("ai_tokens") or 0)
        r["ai_calls"] = int(r.get("ai_calls") or 0)
        r["ai_cost"] = _f(r.get("ai_cost"), 4)
        r["attach_count"] = int(r.get("attach_count") or 0)
        r["is_read"] = int(r.get("is_read") if r.get("is_read") is not None else 1)
    return {"count": len(rows), "total": int(total), "unread_total": int(unread_cnt),
            "limit": lim, "offset": max(0, offset), "items": rows}


@app.post("/email/{email_id}/read")
def email_mark_read(email_id: int, value: int = 1):
    """手动标记已读/未读 (点详情时会自动置为已读)"""
    if not db_query("SELECT id FROM emails WHERE id=%s", (email_id,), one=True):
        raise HTTPException(404, "邮件不存在")
    db_exec("UPDATE emails SET is_read=%s WHERE id=%s", (1 if value else 0, email_id))
    return {"email_id": email_id, "is_read": 1 if value else 0}


@app.get("/email/{email_id}")
def email_detail(email_id: int):
    mail = db_query("SELECT * FROM emails WHERE id=%s", (email_id,), one=True)
    if not mail:
        raise HTTPException(404, "邮件不存在")
    mail["created_at"] = str(mail["created_at"])
    mail["updated_at"] = str(mail["updated_at"])
    mail["pending_actions"] = db_query(
        "SELECT * FROM pending_actions WHERE email_id=%s ORDER BY id DESC", (email_id,)
    ) or []
    mail["attachments"] = _attachments_of(email_id)
    # 打开详情即视为已读
    if not mail.get("is_read"):
        db_exec("UPDATE emails SET is_read=1 WHERE id=%s", (email_id,))
        mail["is_read"] = 1
    return mail


@app.get("/actions")
def action_list(status: str = ACTION_WAITING, limit: int = 20, offset: int = 0):
    """status 可传 waiting / sent / rejected / all; 返回分页信息"""
    base = " FROM pending_actions a LEFT JOIN emails e ON a.email_id=e.id"
    where, args = "", ()
    if status and status != "all":
        where = " WHERE a.status=%s"
        args = (status,)
    total = (db_query("SELECT COUNT(*) c" + base + where, args, one=True) or {}).get("c", 0)
    lim = max(1, min(limit, 200))
    off = max(0, offset)
    sql = ("SELECT a.*, e.subject AS email_subject, e.direction AS email_direction"
           + base + where + " ORDER BY a.id DESC LIMIT %s OFFSET %s")
    rows = db_query(sql, (*args, lim, off)) or []
    for r in rows:
        r["created_at"] = str(r["created_at"])
        r["reviewed_at"] = str(r["reviewed_at"]) if r["reviewed_at"] else None
        try:
            r["payload"] = json.loads(r["payload"])
        except Exception:
            pass
        # 待办上挂的附件 (列表里直接显示文件名, 方便审批时确认)
        r["attachments"] = _attach_meta((r["payload"] or {}).get("attachment_ids")
                                        if isinstance(r["payload"], dict) else None)
    return {"count": len(rows), "total": int(total), "limit": lim, "offset": off,
            "items": rows}


def _attach_meta(ids) -> list:
    """附件 id -> 展示用元信息"""
    ids = [int(i) for i in (ids or []) if str(i).isdigit()]
    if not ids:
        return []
    ph = ",".join(["%s"] * len(ids))
    return db_query(
        f"SELECT id,filename,mime,size FROM email_attachments WHERE id IN ({ph})",
        tuple(ids)) or []


@app.get("/attachments/stats")
def attachment_stats():
    """附件占用 + 可清理项预览 (不删任何东西)"""
    return _cleanup_attachments(dry_run=True)


@app.get("/attachments/cleanup")
def attachment_cleanup_preview(days: int = None):
    """预览可清理的孤儿附件 (不删任何东西)"""
    return _cleanup_attachments(dry_run=True, days=days)


@app.post("/attachments/cleanup")
def attachment_cleanup(days: int = None):
    """真删: 邮件已删除的孤儿记录 / 超期未被认领的临时上传 / 无人引用的磁盘文件
    记录还在但文件丢失的只报告, 不删除"""
    return _cleanup_attachments(dry_run=False, days=days)


@app.get("/attachment/{aid}")
def attachment_download(aid: int):
    """下载/预览附件"""
    row = db_query("SELECT * FROM email_attachments WHERE id=%s", (aid,), one=True)
    if not row:
        raise HTTPException(404, "附件不存在")
    if not os.path.exists(row["path"]):
        raise HTTPException(410, "附件文件已丢失 (可能被手工删除)")
    return FileResponse(row["path"], filename=row["filename"],
                        media_type=row["mime"] or "application/octet-stream")


@app.delete("/attachment/{aid}")
def attachment_delete(aid: int):
    """删除附件 (待发附件可在审批前移除)"""
    row = db_query("SELECT * FROM email_attachments WHERE id=%s", (aid,), one=True)
    if not row:
        raise HTTPException(404, "附件不存在")
    db_exec("DELETE FROM email_attachments WHERE id=%s", (aid,))
    left = db_query("SELECT COUNT(*) c FROM email_attachments WHERE path=%s",
                    (row["path"],), one=True) or {}
    if not left.get("c"):
        try:
            os.remove(row["path"])
        except Exception:
            pass
    # 同步清理待办 payload 里对它的引用, 别留下指向已删附件的 id
    for act in db_query("SELECT id,payload FROM pending_actions WHERE status=%s",
                        (ACTION_WAITING,)) or []:
        try:
            p = json.loads(act["payload"] or "{}")
        except Exception:
            continue
        ids = p.get("attachment_ids") or []
        if str(aid) in [str(x) for x in ids]:
            p["attachment_ids"] = [x for x in ids if str(x) != str(aid)]
            db_exec("UPDATE pending_actions SET payload=%s WHERE id=%s",
                    (json.dumps(p, ensure_ascii=False), act["id"]))
    return {"deleted": aid, "filename": row["filename"], "msg": "附件已删除"}


@app.delete("/actions/{action_id}")
def action_delete(action_id: int):
    """从确认队列删除一条待办 (邮件本身保留在收件箱)"""
    act = db_query("SELECT * FROM pending_actions WHERE id=%s", (action_id,), one=True)
    if not act:
        raise HTTPException(404, "待办不存在")
    db_exec("DELETE FROM pending_actions WHERE id=%s", (action_id,))
    # 待确认的被删掉 -> 邮件回到「需人工」, 之后还能重新点 AI回复 起草
    if act["email_id"] and act["status"] == ACTION_WAITING:
        db_exec("UPDATE emails SET status=%s WHERE id=%s",
                (STATUS_NEED_HUMAN, act["email_id"]))
    return {"deleted": action_id,
            "msg": "已从确认队列删除, 邮件仍保留在收件箱"} 


@app.post("/actions/{action_id}/review")
def action_review(action_id: int, m: ReviewIn):
    """人工确认门: approve 才真正发信, reject 归档"""
    act = db_query("SELECT * FROM pending_actions WHERE id=%s", (action_id,), one=True)
    if not act:
        raise HTTPException(404, "待办不存在")
    if act["status"] != ACTION_WAITING:
        raise HTTPException(400, f"该待办已处理: {act['status']}")

    payload = m.edited_payload.model_dump(exclude={"attachments"}) if m.edited_payload \
        else json.loads(act["payload"] or "{}")
    if m.edited_payload:                      # 改稿不影响原有附件; 新上传的追加在后面
        old = json.loads(act["payload"] or "{}")
        payload["attachment_ids"] = list(old.get("attachment_ids") or [])
        payload["mailbox_id"] = m.edited_payload.mailbox_id or old.get("mailbox_id")
        if m.edited_payload.attachments:
            payload["attachment_ids"] += _persist_uploads(act["email_id"],
                                                          m.edited_payload.attachments)

    if m.action == "approve":
        # 用「这封邮件是哪个邮箱收的」对应的 SMTP 发回, 避免用错账号
        src = (db_query("SELECT mailbox_id FROM emails WHERE id=%s",
                        (act["email_id"],), one=True) if act["email_id"] else None) or {}
        cfg = get_mailbox_cfg("smtp", src.get("mailbox_id")) or get_mailbox_cfg("smtp")
        atts = _attach_files(payload.get("attachment_ids"))
        result = _smtp_send(payload["to"], payload["subject"], payload["body"], cfg, atts)
        db_exec(
            "UPDATE pending_actions SET status=%s, reviewed_by=%s, reviewed_at=%s, "
            "review_note=%s, payload=%s WHERE id=%s",
            (ACTION_SENT, m.reviewer, datetime.now(), m.note,
             json.dumps(payload, ensure_ascii=False), action_id),
        )
        if act["email_id"]:
            db_exec(
                "UPDATE emails SET status=%s, ai_reply=%s, review_note=%s WHERE id=%s",
                (STATUS_REPLIED, payload["body"], m.note, act["email_id"]),
            )
        return {"action_id": action_id, "status": ACTION_SENT, "send_result": result}
    elif m.action == "reject":
        db_exec(
            "UPDATE pending_actions SET status=%s, reviewed_by=%s, reviewed_at=%s, "
            "review_note=%s WHERE id=%s",
            (ACTION_REJECTED, m.reviewer, datetime.now(), m.note, action_id),
        )
        # 邮件回到「需人工」待处理, 绝不从列表里消失; 发信件(direction=out)同理
        if act["email_id"]:
            db_exec(
                "UPDATE emails SET status=%s, review_note=%s WHERE id=%s",
                (STATUS_NEED_HUMAN, m.note, act["email_id"]),
            )
        return {"action_id": action_id, "status": ACTION_REJECTED,
                "email_id": act["email_id"] or None,
                "hint": "已标记「待完善」, 邮件保留在『需人工』里; 可到『人工确认 → 待完善』改稿重提, "
                        "或回收件箱点『AI回复』让 AI 按这条意见重写"}
    raise HTTPException(400, "action 只能是 approve / reject")


@app.post("/actions/{action_id}/resubmit")
def action_resubmit(action_id: int, m: ReviewIn):
    """改稿重提/人工编辑完善: 原地复用同一条记录 (rejected=被完善的, waiting=审批前直接改)
    历史轨迹记在邮件 review_note"""
    act = db_query("SELECT * FROM pending_actions WHERE id=%s", (action_id,), one=True)
    if not act:
        raise HTTPException(404, "待办不存在")
    if act["status"] not in (ACTION_REJECTED, ACTION_WAITING):
        raise HTTPException(400, f"只有「待完善/待确认」的才能编辑 (当前: {act['status']})")
    payload = m.edited_payload.model_dump(exclude={"attachments"}) if m.edited_payload \
        else json.loads(act["payload"] or "{}")
    if m.edited_payload:
        old = json.loads(act["payload"] or "{}")
        payload["attachment_ids"] = list(old.get("attachment_ids") or [])
        payload["mailbox_id"] = m.edited_payload.mailbox_id or old.get("mailbox_id")
        if m.edited_payload.attachments:      # 完善时可以补传附件
            payload["attachment_ids"] += _persist_uploads(act["email_id"],
                                                          m.edited_payload.attachments)
    # 原地复活: 状态回 waiting, 覆盖 payload, 清空审批字段 —— 始终一条待办对应一封邮件
    db_exec(
        "UPDATE pending_actions SET status=%s, payload=%s, review_note=%s, "
        "reviewed_by=NULL, reviewed_at=NULL WHERE id=%s",
        (ACTION_WAITING, json.dumps(payload, ensure_ascii=False), m.note, action_id),
    )
    if act["email_id"]:
        db_exec(
            "UPDATE emails SET status=%s, recipients=%s, subject=%s, body=%s, "
            "ai_reply=%s, review_note=%s WHERE id=%s",
            (STATUS_DRAFTING, payload.get("to", ""), (payload.get("subject") or "")[:512],
             payload.get("body", ""), payload.get("body", ""),
             m.note or "重新提交", act["email_id"]),
        )
    return {"action_id": action_id, "status": ACTION_WAITING,
            "email_id": act["email_id"] or None,
            "hint": "已在原待办上重新提交, 等待审批"}


# ---------- 3.3 AI 测评 (Token 消耗) ----------
def _usage_filters(days: int = 0, scene: str = None, model: str = None,
                   ok: str = None, kw: str = None, real: int = 0):
    """拼装 llm_usage 的查询条件; days<=0 表示不限制时间, real=1 只看真实计费记录"""
    w, a = [], []
    if days and days > 0:
        w.append("created_at >= %s")
        a.append((datetime.now() - timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S"))
    if real:
        w.append("estimated=0")
    if scene:
        w.append("scene=%s"); a.append(scene)
    if model:
        w.append("model=%s"); a.append(model)
    if ok in ("1", "0"):
        w.append("ok=%s"); a.append(int(ok))
    if kw:
        w.append("(ref_title LIKE %s OR scene LIKE %s OR model LIKE %s)")
        a += [f"%{kw}%"] * 3
    return (" AND ".join(w) if w else "1=1"), tuple(a)


def _f(x, n: int = 2) -> float:
    """Decimal -> float, 避免 JSON 序列化报错"""
    try:
        return round(float(x or 0), n)
    except Exception:
        return 0.0


@app.get("/ai/usage/summary")
def ai_usage_summary(days: int = 7, real: int = 0):
    """小项1: Token 消耗汇总 (总览 / 按模型 / 按场景 / 按日期 / 消耗最高的邮件)
    real=1 时只看真实计费记录, 排除按字数估算的历史补录"""
    where, args = _usage_filters(days, real=real)
    ov = db_query(
        "SELECT COUNT(*) calls, COALESCE(SUM(prompt_tokens),0) p_tok, "
        "COALESCE(SUM(completion_tokens),0) c_tok, COALESCE(SUM(total_tokens),0) t_tok, "
        "COALESCE(SUM(cost),0) cost, COALESCE(AVG(latency_ms),0) lat, "
        "SUM(CASE WHEN ok=0 THEN 1 ELSE 0 END) fails, "
        "SUM(fallback) fallbacks, SUM(estimated) estimates "
        "FROM llm_usage WHERE " + where, args, one=True) or {}
    by_model = db_query(
        "SELECT model, provider, COUNT(*) calls, COALESCE(SUM(prompt_tokens),0) p_tok, "
        "COALESCE(SUM(completion_tokens),0) c_tok, COALESCE(SUM(total_tokens),0) t_tok, "
        "COALESCE(SUM(cost),0) cost, COALESCE(AVG(latency_ms),0) lat, "
        "SUM(estimated) ests "
        "FROM llm_usage WHERE " + where + " GROUP BY model, provider ORDER BY t_tok DESC",
        args) or []
    by_scene = db_query(
        "SELECT scene, COUNT(*) calls, COALESCE(SUM(prompt_tokens),0) p_tok, "
        "COALESCE(SUM(completion_tokens),0) c_tok, COALESCE(SUM(total_tokens),0) t_tok, "
        "COALESCE(SUM(cost),0) cost, COALESCE(AVG(latency_ms),0) lat, "
        "SUM(CASE WHEN ok=0 THEN 1 ELSE 0 END) fails, SUM(estimated) ests "
        "FROM llm_usage WHERE " + where + " GROUP BY scene ORDER BY t_tok DESC",
        args) or []
    by_day = db_query(
        "SELECT DATE(created_at) d, COUNT(*) calls, "
        "COALESCE(SUM(total_tokens),0) t_tok, COALESCE(SUM(cost),0) cost "
        "FROM llm_usage WHERE " + where + " GROUP BY DATE(created_at) ORDER BY d",
        args) or []
    top = db_query(
        "SELECT ref_id, ref_title, scene, COUNT(*) calls, "
        "COALESCE(SUM(total_tokens),0) t_tok, COALESCE(SUM(cost),0) cost "
        "FROM llm_usage WHERE " + where + " AND ref_type='email' AND ref_id IS NOT NULL "
        "GROUP BY ref_id, ref_title, scene ORDER BY t_tok DESC LIMIT 10", args) or []
    cfg = LLM_CONFIG[LLM_PROVIDER]
    pack = lambda r, extra=None: dict(
        calls=int(r.get("calls") or 0),
        prompt_tokens=int(r.get("p_tok") or 0),
        completion_tokens=int(r.get("c_tok") or 0),
        total_tokens=int(r.get("t_tok") or 0),
        cost=_f(r.get("cost"), 4),
        avg_latency_ms=int(r.get("lat") or 0),
        **(extra or {}))
    return {
        "range_days": days,
        "provider": LLM_PROVIDER,
        "model": cfg["model"],
        "key_configured": bool(cfg["key"]),
        "price": LLM_PRICE.get(LLM_PROVIDER, {"in": 0, "out": 0}),
        "overview": {
            "calls": int(ov.get("calls") or 0),
            "prompt_tokens": int(ov.get("p_tok") or 0),
            "completion_tokens": int(ov.get("c_tok") or 0),
            "total_tokens": int(ov.get("t_tok") or 0),
            "cost": _f(ov.get("cost"), 4),
            "avg_latency_ms": int(ov.get("lat") or 0),
            "fail_calls": int(ov.get("fails") or 0),
            "fallback_calls": int(ov.get("fallbacks") or 0),
            "estimated_calls": int(ov.get("estimates") or 0),
            "avg_tokens_per_call": int(
                (ov.get("t_tok") or 0) // (ov.get("calls") or 1)),
        },
        "by_model": [pack(r, {"model": r["model"], "provider": r["provider"],
                              "estimated_calls": int(r.get("ests") or 0)})
                     for r in by_model],
        "by_scene": [pack(r, {"scene": r["scene"],
                              "scene_label": SCENE_LABEL.get(r["scene"], r["scene"]),
                              "fail_calls": int(r.get("fails") or 0),
                              "estimated_calls": int(r.get("ests") or 0)})
                     for r in by_scene],
        "by_day": [{"day": str(r["d"]), "calls": int(r["calls"]),
                    "total_tokens": int(r["t_tok"]), "cost": _f(r["cost"], 4)}
                   for r in by_day],
        "top_emails": [{"email_id": r["ref_id"], "subject": r["ref_title"],
                        "scene": r["scene"], "calls": int(r["calls"]),
                        "total_tokens": int(r["t_tok"]), "cost": _f(r["cost"], 4)}
                       for r in top],
    }


@app.post("/ai/usage/backfill")
def ai_usage_backfill():
    """给记账上线前入库的历史邮件补一条「估算」记录 (按正文字数推算 token)"""
    cfg = LLM_CONFIG[LLM_PROVIDER]
    rows = db_query(
        "SELECT id, subject, body, ai_reply, created_at FROM emails "
        "WHERE direction='in' AND (ai_reply IS NULL OR ai_reply<>'') ORDER BY id") or []
    added, skipped = 0, 0
    for m in rows:
        # 只跳过"已经补过分析记录"的邮件; 被重拟过的邮件仍要补它那次收信分析
        if db_query("SELECT id FROM llm_usage WHERE ref_type='email' AND ref_id=%s "
                    "AND scene='email_analyze'", (m["id"],), one=True):
            skipped += 1
            continue
        p_tok = _est_tokens(f"主题: {m['subject']}\n正文:\n{m['body']}") + PROMPT_OVERHEAD
        c_tok = _est_tokens(m["ai_reply"] or "")
        created = (m.get("created_at") or datetime.now()).strftime("%Y-%m-%d %H:%M:%S")
        _log_usage(scene="email_analyze", ref_type="email", ref_id=m["id"],
                   ref_title=(m["subject"] or "")[:200], prompt_tokens=p_tok,
                   completion_tokens=c_tok, estimated=1, created_at=created)
        added += 1
    return {"added": added, "skipped": skipped, "model": cfg["model"],
            "msg": f"已补录 {added} 条估算记录 (跳过已有记录的 {skipped} 封)"}


@app.get("/email/{email_id}/usage")
def email_usage(email_id: int):
    """某一封邮件的 token 消耗明细 (邮件详情里展示对应关系)"""
    rows = db_query(
        "SELECT scene, prompt_tokens, completion_tokens, total_tokens, cost, "
        "estimated, ok, latency_ms, "
        "DATE_FORMAT(created_at,'%%m-%%d %%H:%%i') created_at "
        "FROM llm_usage WHERE ref_type='email' AND ref_id=%s ORDER BY id",
        (email_id,)) or []
    return {
        "email_id": email_id,
        "calls": len(rows),
        "total_tokens": sum(int(r["total_tokens"] or 0) for r in rows),
        "cost": _f(sum(r["cost"] or 0 for r in rows), 4),
        "items": [{"scene": r["scene"],
                   "scene_label": SCENE_LABEL.get(r["scene"], r["scene"]),
                   "prompt_tokens": int(r["prompt_tokens"] or 0),
                   "completion_tokens": int(r["completion_tokens"] or 0),
                   "total_tokens": int(r["total_tokens"] or 0),
                   "cost": _f(r["cost"], 4), "estimated": int(r["estimated"] or 0),
                   "ok": int(r["ok"]), "latency_ms": int(r["latency_ms"] or 0),
                   "created_at": r["created_at"]} for r in rows],
    }


@app.get("/ai/usage/detail")
def ai_usage_detail(days: int = 7, scene: str = None, model: str = None,
                    ok: str = None, kw: str = None, limit: int = 50, offset: int = 0,
                    real: int = 0, export: int = 0):
    """小项2: Token 消耗明细 (逐次调用), 支持场景/模型/状态/关键词筛选"""
    where, args = _usage_filters(days, scene, model, ok, kw, real=real)
    total = (db_query("SELECT COUNT(*) c FROM llm_usage WHERE " + where, args,
                      one=True) or {}).get("c", 0)
    agg = db_query(
        "SELECT COUNT(*) calls, COALESCE(SUM(total_tokens),0) t_tok, "
        "COALESCE(SUM(cost),0) cost FROM llm_usage WHERE " + where, args, one=True) or {}
    lim = 5000 if export else max(1, min(int(limit), 500))
    rows = db_query(
        "SELECT id, provider, model, scene, ref_type, ref_id, ref_title, prompt_tokens, "
        "completion_tokens, total_tokens, cost, latency_ms, ok, fallback, estimated, "
        "error, DATE_FORMAT(created_at,'%%Y-%%m-%%d %%H:%%i:%%s') created_at "
        "FROM llm_usage WHERE " + where + " ORDER BY id DESC LIMIT %s OFFSET %s",
        args + (lim, max(0, int(offset)))) or []
    items = [{
        "id": r["id"], "provider": r["provider"], "model": r["model"],
        "scene": r["scene"], "scene_label": SCENE_LABEL.get(r["scene"], r["scene"]),
        "ref_type": r["ref_type"], "ref_id": r["ref_id"], "ref_title": r["ref_title"],
        "prompt_tokens": int(r["prompt_tokens"] or 0),
        "completion_tokens": int(r["completion_tokens"] or 0),
        "total_tokens": int(r["total_tokens"] or 0),
        "cost": _f(r["cost"], 6),
        "latency_ms": int(r["latency_ms"] or 0),
        "ok": int(r["ok"]), "fallback": int(r["fallback"] or 0),
        "estimated": int(r["estimated"] or 0),
        "error": r["error"] or "", "created_at": r["created_at"],
    } for r in rows]
    return {
        "items": items, "total": int(total), "limit": lim, "offset": int(offset),
        "stat": {"calls": int(agg.get("calls") or 0),
                 "total_tokens": int(agg.get("t_tok") or 0),
                 "cost": _f(agg.get("cost"), 4)},
    }


@app.delete("/ai/usage/clear")
def ai_usage_clear(days: int = 0):
    """清空 token 明细 (days>0 时只清 N 天前的记录)"""
    if days and days > 0:
        n = db_exec(
            "DELETE FROM llm_usage WHERE created_at < %s",
            (datetime.now() - timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S"))
    else:
        n = db_exec("DELETE FROM llm_usage")
    return {"deleted": n, "msg": f"已删除 {n} 条记录"}


# ---------- 3.4 系统状态 ----------
@app.get("/status")
def sys_status():
    cfg = LLM_CONFIG[LLM_PROVIDER]
    return {
        "db": f"{DB['host']}:{DB['port']}/{DB['db']}",
        "llm_provider": LLM_PROVIDER,
        "llm_model": cfg["model"],
        "llm_key_configured": bool(cfg["key"]),
        "smtp_configured": bool(cfg_smtp := get_mailbox_cfg("smtp")),
        "smtp_account": (cfg_smtp or {}).get("username"),
        "imap_accounts": [r["username"] for r in _active_imap_cfgs()],
        "mailbox_total": (db_query("SELECT COUNT(*) c FROM mailbox_config", (), one=True) or {}).get("c", 0),
        "mailbox_enabled": (db_query("SELECT COUNT(*) c FROM mailbox_config WHERE enabled=1",
                                     (), one=True) or {}).get("c", 0),
        "imap_configured": bool(_active_imap_cfgs()),
        "imap_polling": IMAP_STATE["running"],
        "imap_mailbox_count": len(MAILBOX_STATES),
        "imap_last_run": max((m["last_run"] for m in MAILBOX_STATES.values()
                              if m.get("last_run")), default=None),
        "imap_last_msg": " | ".join(
            f"{m['mailbox']}:{m['last_msg']}" for m in MAILBOX_STATES.values()) or "未配置 IMAP",
        "imap_unread": sum(m.get("unread") or 0 for m in MAILBOX_STATES.values()),
        "spam_blocked": (db_query("SELECT COUNT(*) c FROM emails WHERE is_spam=1",
                                  (), one=True) or {}).get("c", 0),
        "email_stats": {
            r["status"]: r["c"] for r in db_query(
                "SELECT status, COUNT(*) c FROM emails GROUP BY status"
            ) or []
        },
        # 确认队列里真实待办数 (工作台卡片以队列为准, 与人工确认页口径一致)
        "actions_waiting": (db_query(
            "SELECT COUNT(*) c FROM pending_actions WHERE status=%s",
            (ACTION_WAITING,), one=True) or {}).get("c", 0),
        "token_today": _today_usage(),
        "attach_stats": _attach_stats(),
    }


def _attach_stats() -> dict:
    """附件占用概览 + 上次清理结果 (查库失败不抛异常)"""
    try:
        r = db_query("SELECT COUNT(*) c, COALESCE(SUM(size),0) bytes "
                     "FROM email_attachments", (), one=True) or {}
        return {"rows": int(r.get("c") or 0),
                "bytes": int(r.get("bytes") or 0),
                "last_clean": ATTACH_STATE.get("last_run"),
                "last_error": ATTACH_STATE.get("last_error"),
                "interval_hours": ATTACH_CLEAN_INTERVAL // 3600}
    except Exception:
        return {"rows": 0, "bytes": 0, "last_clean": None, "last_error": None,
                "interval_hours": 24}


def _today_usage() -> dict:
    """今日 token 消耗 (顶部信息条用, 查库失败不抛异常)"""
    try:
        r = db_query(
            "SELECT COUNT(*) calls, COALESCE(SUM(total_tokens),0) tokens, "
            "COALESCE(SUM(cost),0) cost FROM llm_usage WHERE created_at >= %s",
            (datetime.now().strftime("%Y-%m-%d 00:00:00"),), one=True) or {}
        return {"calls": int(r.get("calls") or 0), "tokens": int(r.get("tokens") or 0),
                "cost": _f(r.get("cost"), 4)}
    except Exception:
        return {"calls": 0, "tokens": 0, "cost": 0.0}


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="127.0.0.1", port=8310)
