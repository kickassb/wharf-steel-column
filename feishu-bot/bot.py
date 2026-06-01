"""
飞书 AI 电脑助手 — 手机操控电脑
================================
直接对话，AI 自己决定读文件、写代码、跑命令、搜网页。
就像一个在手机上的 Claude Code。

命令模式:
  /run <命令>   手动执行 PowerShell
  /cd <路径>    切换目录
  /reset        清空对话
  /help         帮助
"""

import json
import os
import re
import subprocess
import time
import logging
import threading
from pathlib import Path

import requests
from flask import Flask, request, jsonify
from dotenv import load_dotenv
from openai import OpenAI

# ── 加载配置 ──────────────────────────────────────────
load_dotenv(Path(__file__).parent / ".env")

FEISHU_APP_ID     = os.environ["FEISHU_APP_ID"]
FEISHU_APP_SECRET = os.environ["FEISHU_APP_SECRET"]
DEEPSEEK_API_KEY  = os.environ["DEEPSEEK_API_KEY"]
DEEPSEEK_BASE_URL = os.environ.get("DEEPSEEK_BASE_URL", "https://api.deepseek.com")
DEEPSEEK_MODEL    = os.environ.get("DEEPSEEK_MODEL", "deepseek-chat")
PORT              = int(os.environ.get("PORT", "8080"))

app = Flask(__name__)
ai  = OpenAI(api_key=DEEPSEEK_API_KEY, base_url=DEEPSEEK_BASE_URL)
log = logging.getLogger(__name__)
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")

_token_cache  = {"token": "", "expire": 0}
_cwd: dict[str, str] = {}
conversations: dict[str, list[dict]] = {}
_processed_msgs: set[str] = set()  # 去重
MAX_HISTORY = 20
CMD_TIMEOUT = 120
MAX_OUTPUT  = 3500
MAX_AGENT_STEPS = 10

# ── 工具定义 (OpenAI function calling 格式) ──────────
TOOLS = [
    {
        "type": "function",
        "function": {
            "name": "run",
            "description": "在电脑上执行 PowerShell 命令。用这个来操作文件、运行程序、管理进程、读写注册表、git 操作等。",
            "parameters": {
                "type": "object",
                "properties": {
                    "command": {"type": "string", "description": "要执行的 PowerShell 命令"}
                },
                "required": ["command"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "read",
            "description": "读取文件内容。用这个来查看代码、配置文件、日志等。",
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "文件的完整路径"},
                    "lines": {"type": "integer", "description": "最多读取行数，默认 100", "default": 100}
                },
                "required": ["path"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "write",
            "description": "创建或覆盖写入文件。用这个来生成代码、修改配置等。文件路径不存在会自动创建父目录。",
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "文件完整路径"},
                    "content": {"type": "string", "description": "要写入的内容"}
                },
                "required": ["path", "content"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "ls",
            "description": "列出目录中的文件和子目录。",
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "目录路径，默认当前工作目录"}
                },
                "required": []
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "search",
            "description": "在文件中搜索文本（正则表达式）。类似 grep。",
            "parameters": {
                "type": "object",
                "properties": {
                    "pattern": {"type": "string", "description": "搜索的正则表达式或关键词"},
                    "path": {"type": "string", "description": "搜索目录，默认当前目录"}
                },
                "required": ["pattern"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "fetch",
            "description": "获取网页内容（只读 HTTP GET）。用这个来查文档、API 返回、网页内容。",
            "parameters": {
                "type": "object",
                "properties": {
                    "url": {"type": "string", "description": "网页 URL"}
                },
                "required": ["url"]
            }
        }
    },
]


# ── 飞书 Token ────────────────────────────────────────
def get_tenant_token() -> str:
    now = time.time()
    if _token_cache["token"] and now < _token_cache["expire"] - 300:
        return _token_cache["token"]
    resp = requests.post(
        "https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal",
        json={"app_id": FEISHU_APP_ID, "app_secret": FEISHU_APP_SECRET}, timeout=10)
    data = resp.json()
    _token_cache["token"]  = data["tenant_access_token"]
    _token_cache["expire"] = now + data.get("expire", 7200)
    return _token_cache["token"]


# ── Webhook ───────────────────────────────────────────
@app.route("/webhook", methods=["POST"])
def webhook():
    body = request.get_json()
    if body.get("type") == "url_verification":
        return jsonify({"challenge": body["challenge"]})

    event  = body.get("event", {})
    header = body.get("header", {})
    if (header.get("event_type") or event.get("type", "")) != "im.message.receive_v1":
        return jsonify({"code": 0})

    msg = event["message"]
    if msg.get("message_type") != "text":
        raw = event["sender"]["sender_id"]
        uid = raw if isinstance(raw, str) else raw.get("open_id", "")
        reply(uid, "目前只能处理文字消息～")
        return jsonify({"code": 0})

    raw_sender = event["sender"]["sender_id"]
    uid = raw_sender if isinstance(raw_sender, str) else raw_sender.get("open_id", "")
    msg_id = msg.get("message_id", "")

    # 去重：同一消息只处理一次
    if msg_id and msg_id in _processed_msgs:
        log.info("重复消息已忽略: %s", msg_id)
        return jsonify({"code": 0})
    if msg_id:
        _processed_msgs.add(msg_id)
        # 定期清理（保留最近 500 条）
        if len(_processed_msgs) > 1000:
            _processed_msgs.clear()

    content = json.loads(msg.get("content", "{}"))
    text = (content.get("text", "") or "").strip()
    if not text:
        return jsonify({"code": 0})

    log.info("用户 %s: %s", uid, text[:150])
    threading.Thread(target=handle_message, args=(uid, text), daemon=True).start()
    return jsonify({"code": 0})


# ── 消息路由 ──────────────────────────────────────────
def handle_message(uid: str, text: str):
    # 手动命令模式
    if text.startswith("/run "):
        reply(uid, run_cmd(uid, text[5:]))
    elif text.startswith("/cd "):
        change_dir(uid, text[4:])
    elif text == "/cd":
        reply(uid, f"当前: {_cwd.get(uid, os.getcwd())}")
    elif text == "/pwd":
        reply(uid, f"当前: {_cwd.get(uid, os.getcwd())}")
    elif text == "/reset":
        conversations.pop(uid, None); _cwd.pop(uid, None)
        reply(uid, "已重置 ✅")
    elif text == "/help":
        reply(uid, HELP)
    elif text == "/status":
        cwd = _cwd.get(uid, os.getcwd())
        hist = len(conversations.get(uid, [])) // 2
        reply(uid, f"🤖 {DEEPSEEK_MODEL}\n📁 {cwd}\n📝 {hist} 轮对话")
    # Agent 模式
    elif text.startswith("#agent"):
        # 强制 agent 模式
        run_agent(uid, text[6:].strip())
    else:
        # 智能 Agent 模式：AI 自己决定用什么工具
        run_agent(uid, text)


HELP = """🤖 AI 电脑助手

直接聊天，我会自己读文件、写代码、执行命令。
```
"帮我看看桌面有什么文件"
"查下 git 状态然后提交"
"在 projects 里新建一个 Python 项目"
"搜一下 e 盘所有 node_modules"
```

手动命令:
/run <命令>   直接执行 PowerShell
/cd <路径>    切换工作目录
/reset        清除记忆
/help         帮助"""


# ═══════════════════════════════════════════════════════
#  Agent 循环
# ═══════════════════════════════════════════════════════

SYSTEM_PROMPT = f"""你是电脑助手，运行在 Windows 11 上，能通过工具操作电脑。直接做事，别光说。

核心原则：
- 直接执行，别问"要不要我做" — 用户要你做事
- 用 run 工具执行 PowerShell 命令（不用 /run 前缀）
- 多步骤任务一步步来：先 ls 看情况 → 再 read 读文件 → 再 write 写代码 → 再 run 测试
- 读文件用 read，写文件用 write，搜内容用 search，列表用 ls
- 输出简洁，中文回复，代码用 Markdown

当前工作目录通常是 {Path.home()} 或用户指定的目录。
超长命令拆分执行，单个命令输出有 {MAX_OUTPUT} 字符上限。"""


def run_agent(user_id: str, user_msg: str):
    """Agent 循环：AI 反复调用工具直到给出最终答案"""
    cwd = _cwd.get(user_id, str(Path.home()))
    log.info("Agent [%s]: %s", user_id, user_msg[:150])

    history = conversations.get(user_id, [])
    messages = [
        {"role": "system", "content": SYSTEM_PROMPT},
        *history,
        {"role": "user", "content": user_msg},
    ]

    step = 0
    final_answer = None
    tool_log: list[str] = []

    while step < MAX_AGENT_STEPS:
        step += 1
        try:
            resp = ai.chat.completions.create(
                model=DEEPSEEK_MODEL,
                messages=messages,
                tools=TOOLS,
                tool_choice="auto",
                max_tokens=4096,
                temperature=0.5,
            )
        except Exception as e:
            log.error("AI 错误: %s", e)
            reply(user_id, f"AI 调用失败: {e}")
            return

        msg = resp.choices[0].message
        log.info("  Step %d: finish_reason=%s, has_content=%s, tool_calls=%s",
                 step, resp.choices[0].finish_reason,
                 bool(msg.content), msg.tool_calls)

        # 有工具调用？
        if msg.tool_calls:
            messages.append(msg)
            for tc in msg.tool_calls:
                name = tc.function.name
                args = json.loads(tc.function.arguments)
                log.info("  Step %d: %s(%s)", step, name,
                         json.dumps(args, ensure_ascii=False)[:200])
                result = execute_tool(user_id, name, args)
                tool_log.append(f"{name}({json.dumps(args,ensure_ascii=False)[:100]})\n→ {result[:400]}")
                messages.append({
                    "role": "tool",
                    "tool_call_id": tc.id,
                    "content": result,
                })
            continue  # 继续循环，让 AI 看结果

        # 没有工具调用 → 这是最终答案
        final_answer = msg.content or ""
        break

    # 保存历史
    if final_answer:
        history.append({"role": "user", "content": user_msg})
        history.append({"role": "assistant", "content": final_answer})
        if len(history) > MAX_HISTORY * 2:
            history = history[-(MAX_HISTORY * 2):]
        conversations[user_id] = history
        reply(user_id, final_answer)
    else:
        reply(user_id, "达到最大执行步数，请换个方式提问。")


# ═══════════════════════════════════════════════════════
#  工具实现
# ═══════════════════════════════════════════════════════

def execute_tool(user_id: str, name: str, args: dict) -> str:
    """分发工具调用"""
    if name == "run":
        return run_cmd(user_id, args["command"])
    elif name == "read":
        return read_file(args["path"], args.get("lines", 100))
    elif name == "write":
        return write_file(args["path"], args["content"])
    elif name == "ls":
        return list_dir(user_id, args.get("path", ""))
    elif name == "search":
        return search_files(user_id, args["pattern"], args.get("path", ""))
    elif name == "fetch":
        return fetch_url(args["url"])
    return f"未知工具: {name}"


def run_cmd(user_id: str, cmd: str) -> str:
    """执行 PowerShell 命令"""
    cwd = _cwd.get(user_id, str(Path.home()))
    log.info("  执行: %s", cmd[:200])

    # 处理 cd
    m = re.match(r"^cd\s+(.+)$", cmd, re.I)
    if m:
        path = m.group(1).strip().strip('"').strip("'")
        return change_dir(user_id, path, silent=True)

    try:
        result = subprocess.run(
            ["powershell.exe", "-NoProfile", "-Command", cmd],
            capture_output=True, text=True, timeout=CMD_TIMEOUT,
            cwd=cwd, encoding="utf-8", errors="replace",
        )
        out = result.stdout.strip()
        err = result.stderr.strip()

        parts = []
        if out: parts.append(out[:MAX_OUTPUT])
        if err: parts.append(f"[STDERR] {err[:800]}")
        if not parts: parts.append("(无输出)")
        if result.returncode != 0:
            parts.append(f"退出码: {result.returncode}")

        output = "\n".join(parts)
        if len(output) > MAX_OUTPUT + 500:
            output = output[:MAX_OUTPUT] + "\n...(截断)"
        return output
    except subprocess.TimeoutExpired:
        return f"超时 ({CMD_TIMEOUT}s)"
    except Exception as e:
        return f"失败: {e}"


def change_dir(user_id: str, path: str, silent: bool = False) -> str:
    """切换工作目录"""
    try:
        p = Path(path)
        if not p.is_absolute():
            p = Path(_cwd.get(user_id, str(Path.home()))) / p
        p = p.resolve()
        if p.is_dir():
            _cwd[user_id] = str(p)
            msg = f"已切换: {p}"
            if not silent:
                reply(user_id, msg)
            return msg
        msg = f"目录不存在: {path}"
        if not silent:
            reply(user_id, msg)
        return msg
    except Exception as e:
        return f"切换失败: {e}"


def read_file(path: str, lines: int = 100) -> str:
    """读取文件"""
    try:
        p = Path(path).expanduser()
        content = p.read_text(encoding="utf-8", errors="replace")
        all_lines = content.split("\n")
        if len(all_lines) > lines:
            return "\n".join(all_lines[:lines]) + f"\n... (共 {len(all_lines)} 行，已截断)"
        return content
    except FileNotFoundError:
        return f"文件不存在: {path}"
    except Exception as e:
        return f"读取失败: {e}"


def write_file(path: str, content: str) -> str:
    """写入文件"""
    try:
        p = Path(path).expanduser()
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(content, encoding="utf-8")
        return f"已写入: {p} ({len(content)} 字符)"
    except Exception as e:
        return f"写入失败: {e}"


def list_dir(user_id: str, path: str = "") -> str:
    """列出目录"""
    cwd = _cwd.get(user_id, str(Path.home()))
    target = Path(path).expanduser() if path else Path(cwd)
    if not target.is_absolute():
        target = Path(cwd) / target
    try:
        items = sorted(target.iterdir(), key=lambda x: (not x.is_dir(), x.name.lower()))
        result = [f"📁 {target}"]
        for item in items[:80]:
            prefix = "📁" if item.is_dir() else "📄"
            size = ""
            if item.is_file():
                try:
                    s = item.stat().st_size
                    if s < 1024: size = f" ({s}B)"
                    elif s < 1024*1024: size = f" ({s//1024}KB)"
                    else: size = f" ({s//1024//1024}MB)"
                except: pass
            result.append(f"  {prefix} {item.name}{size}")
        if len(items) > 80:
            result.append(f"  ... 还有 {len(items)-80} 项")
        return "\n".join(result)
    except FileNotFoundError:
        return f"目录不存在: {target}"
    except Exception as e:
        return f"列出失败: {e}"


def search_files(user_id: str, pattern: str, path: str = "") -> str:
    """搜索文件内容（正则）"""
    cwd = _cwd.get(user_id, str(Path.home()))
    search_dir = Path(path).expanduser() if path else Path(cwd)
    if not search_dir.is_absolute():
        search_dir = Path(cwd) / search_dir
    if not search_dir.is_dir():
        return f"目录不存在: {search_dir}"

    try:
        # 用 PowerShell Select-String（兼容性好）
        cmd = f'Get-ChildItem -Recurse -File -ErrorAction SilentlyContinue | Select-String -Pattern "{pattern}" | Select-Object -First 30 | ForEach-Object {{ "$($_.Path):$($_.LineNumber): $($_.Line)" }}'
        result = subprocess.run(
            ["powershell.exe", "-NoProfile", "-Command", cmd],
            capture_output=True, text=True, timeout=30,
            cwd=str(search_dir), encoding="utf-8", errors="replace",
        )
        out = result.stdout.strip()
        return out[:3000] if out else f"在 {search_dir} 中未找到匹配 '{pattern}'"
    except Exception as e:
        return f"搜索失败: {e}"


def fetch_url(url: str) -> str:
    """获取网页"""
    try:
        resp = requests.get(url, timeout=15, headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"})
        resp.encoding = resp.apparent_encoding or "utf-8"
        # 简单提取文本（去掉 HTML 标签）
        text = re.sub(r"<[^>]+>", " ", resp.text[:50000])
        text = re.sub(r"\s+", " ", text).strip()
        return text[:3000] if text else "(空页面)"
    except Exception as e:
        return f"获取失败: {e}"


# ── 回复 ──────────────────────────────────────────────
def reply(open_id: str, text: str):
    max_len = 15000
    chunks = [text[i:i+max_len] for i in range(0, len(text), max_len)]
    for chunk in chunks:
        try:
            token = get_tenant_token()
            resp = requests.post(
                "https://open.feishu.cn/open-apis/im/v1/messages",
                params={"receive_id_type": "open_id"},
                headers={"Authorization": f"Bearer {token}",
                         "Content-Type": "application/json"},
                json={"receive_id": open_id, "msg_type": "text",
                      "content": json.dumps({"text": chunk})},
                timeout=10,
            )
            data = resp.json()
            if data.get("code") != 0:
                log.error("发送失败: %s", data)
        except Exception as e:
            log.error("发送异常: %s", e)


# ── 启动 ──────────────────────────────────────────────
if __name__ == "__main__":
    log.info("飞书 AI 助手启动: http://0.0.0.0:%s", PORT)
    log.info("模型: %s | Agent: 最多 %d 步 | 超时: %ds",
             DEEPSEEK_MODEL, MAX_AGENT_STEPS, CMD_TIMEOUT)
    app.run(host="0.0.0.0", port=PORT, debug=False)
