"""
SOLIDWORKS 操作介面（本機網頁）
===============================
雙擊 ui.bat 啟動，瀏覽器會自動打開 http://127.0.0.1:8765

  - 左邊：特徵樹與尺寸（尺寸可以直接點兩下修改）
  - 中間：SOLIDWORKS 目前的畫面（截圖），或可以用滑鼠轉動的 3D 預覽（STL）
  - 右邊：AI 指令（用中文講）或工具表單（不用 AI，直接填參數執行）

所有 SOLIDWORKS 操作都直接呼叫 server.py 裡同一套工具函式，所以 VS Code 的 MCP 和這個介面
功能完全一樣；兩邊也可以同時開，操作的都是同一個 SOLIDWORKS 視窗。

AI 指令有兩種來源（在「設定」切換）：
  - Anthropic API 金鑰：直接呼叫 Claude API（需要 console.anthropic.com 的 API 金鑰，依用量計費）
  - Claude Code：用你電腦上已登入的 claude 指令（不用金鑰，用你原本的 Claude 方案）
"""

from __future__ import annotations

import argparse
import asyncio
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlparse

import server  # 共用 server.py 的工具與 COM 執行緒
import updater

HERE = Path(__file__).resolve().parent
WEB = HERE / "web"
CONFIG_PATH = HERE / "ui_config.json"  # 存 API 金鑰等設定，不會上傳 GitHub、更新時也不會被覆蓋
TMP = Path(tempfile.gettempdir()) / "solidworks-mcp-ui"
TMP.mkdir(exist_ok=True)

DEFAULT_CONFIG = {
    "backend": "auto",  # auto / api / claude_code / none
    "api_key": "",
    "model": "claude-opus-5-5",
    "effort": "medium",
}
MODELS = ["claude-opus-5-5", "claude-sonnet-5-5", "claude-haiku-5-5"]
AI_HIDDEN_TOOLS = {"update_server"}  # 更新要使用者自己按按鈕，不讓 AI 自己呼叫
MAX_AI_STEPS = 40

# swStandardViews_e
VIEWS = {"front": 1, "back": 2, "left": 3, "right": 4, "top": 5, "bottom": 6, "iso": 7}
# 特徵樹裡不用顯示的系統資料夾
HIDDEN_FEATURE_TYPES = {
    "CommentsFolder", "FavoriteFolder", "HistoryFolder", "SelectionSetFolder", "SensorFolder",
    "DocsFolder", "DetailCabinet", "SurfaceBodyFolder", "SolidBodyFolder", "EqnFolder",
    "MaterialFolder", "AmbientLight", "DirectionLight", "PointLight", "SpotLight",
    "CameraFolder", "LiveSectionFolder", "MateReferenceGroupFolder", "MarkupFolder",
    "BlockFolder", "SketchHolesFolder", "RefAxisFolder", "ProfileFeatureFolder",
    "EnvFolder", "InkMarkupFolder", "DisplayStateFolder", "GridDetailFolder", "TableFolder",
    "AnnotationViewFolder",
}


# ==========================================================================
# 設定
# ==========================================================================


def load_config() -> dict[str, Any]:
    cfg = dict(DEFAULT_CONFIG)
    try:
        cfg.update(json.loads(CONFIG_PATH.read_text(encoding="utf-8")))
    except FileNotFoundError:
        pass
    except Exception:  # noqa: BLE001
        print("ui_config.json 格式錯誤，改用預設值")
    return cfg


def save_config(cfg: dict[str, Any]) -> None:
    CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def api_key(cfg: dict[str, Any]) -> str:
    return cfg.get("api_key") or os.environ.get("ANTHROPIC_API_KEY", "")


def claude_cli() -> str | None:
    return shutil.which("claude")


def resolve_backend(cfg: dict[str, Any]) -> str:
    b = cfg.get("backend", "auto")
    if b != "auto":
        return b
    if api_key(cfg):
        return "api"
    if claude_cli():
        return "claude_code"
    return "none"


# ==========================================================================
# 事件紀錄（網頁每秒輪詢 /api/events 取得新訊息）
# ==========================================================================


class EventLog:
    def __init__(self) -> None:
        self.lock = threading.Lock()
        self.items: list[dict[str, Any]] = []
        self.model_rev = 0  # 每次模型可能改變就 +1，網頁看到就重新抓畫面與特徵樹
        self.busy = ""  # 目前在做什麼（空字串 = 閒置）

    def add(self, kind: str, text: str, **extra: Any) -> None:
        with self.lock:
            self.items.append({"id": len(self.items) + 1, "kind": kind, "text": text, "ts": time.time(), **extra})

    def changed(self) -> None:
        with self.lock:
            self.model_rev += 1

    def since(self, after: int) -> dict[str, Any]:
        with self.lock:
            return {"events": self.items[after:], "model_rev": self.model_rev, "busy": self.busy}


LOG = EventLog()
_job_lock = threading.Lock()  # 一次只跑一個指令 / AI 對話


# ==========================================================================
# 工具（直接用 server.py 的 MCP 工具清單）
# ==========================================================================


def _list_tools() -> list[dict[str, Any]]:
    tools = asyncio.run(server.mcp.list_tools())
    out = []
    for t in tools:
        schema = getattr(t, "input_schema", None) or getattr(t, "inputSchema", None) or {}
        out.append({"name": t.name, "description": t.description or "", "input_schema": schema})
    return out


TOOLS = _list_tools()
TOOL_NAMES = {t["name"] for t in TOOLS}

# 改變模型的工具執行後要刷新畫面；只是讀資料的就不用
READ_ONLY_TOOLS = {"get_model_info", "list_edges", "check_update", "connect"}


def call_tool(name: str, args: dict[str, Any]) -> str:
    """執行 server.py 裡的工具。com_tool 已經會把錯誤轉成文字，不會丟例外。"""
    if name not in TOOL_NAMES:
        return f"錯誤 / Error: 沒有這個工具 {name}"
    fn = getattr(server, name)
    try:
        result = fn(**(args or {}))
    except TypeError as e:  # 參數名稱或數量不對
        result = f"錯誤 / Error: 參數不對：{e}"
    if name not in READ_ONLY_TOOLS:
        LOG.changed()
    return str(result)


def on_com(fn: Any, *args: Any) -> Any:
    """在 server.py 的 COM 專用執行緒上跑（跟工具同一條，避免 COM 跨執行緒問題）。"""
    return server._executor.submit(fn, *args).result()


# ==========================================================================
# 畫面、特徵樹（介面專用，不是 MCP 工具）
# ==========================================================================


def _active_doc() -> Any:
    return server.sw().ActiveDoc


def _snapshot(width: int, height: int) -> Path:
    model = _active_doc()
    if model is None:
        raise RuntimeError("目前沒有開啟的文件")
    path = TMP / "view.bmp"
    if path.exists():
        path.unlink()
    ok = model.SaveBMP(str(path), width, height)
    if not ok or not path.exists():
        raise RuntimeError("SaveBMP 失敗")
    return path


def _export_stl() -> Path:
    model = _active_doc()
    if model is None:
        raise RuntimeError("目前沒有開啟的文件")
    if model.GetType() != server.SW_DOC_PART and model.GetType() != server.SW_DOC_ASSEMBLY:
        raise RuntimeError("只有零件或組合件可以 3D 預覽")
    path = TMP / "preview.stl"
    if path.exists():
        path.unlink()
    # swSaveAsOptions_Silent(1) | swSaveAsOptions_Copy(2)：另存複本，不改變目前文件的檔名
    model.SaveAs3(str(path), 0, 3)
    if not path.exists():
        raise RuntimeError("匯出 STL 失敗（模型可能還沒有實體）")
    return path


def _show_view(view: str) -> str:
    model = _active_doc()
    if model is None:
        raise RuntimeError("目前沒有開啟的文件")
    if view == "fit":
        model.ViewZoomtofit2()
    else:
        model.ShowNamedView2("", VIEWS[view])
        model.ViewZoomtofit2()
    return "ok"


def _dim_entry(disp: Any) -> dict[str, Any] | None:
    dim = disp.GetDimension2(0)
    if dim is None:
        return None
    val = dim.SystemValue
    is_angle = False
    try:
        is_angle = dim.GetType() == 2  # swDimensionParamTypeDoubleAngular
    except Exception:  # noqa: BLE001
        pass
    return {
        "full_name": dim.FullName,
        "name": dim.Name,
        "value": round(val / server.DEG if is_angle else val / server.MM, 4),
        "unit": "°" if is_angle else "mm",
        "is_angle": is_angle,
    }


def _state() -> dict[str, Any]:
    """文件名稱、特徵樹、尺寸、包絡範圍。"""
    app = server.sw()
    model = app.ActiveDoc
    info: dict[str, Any] = {"connected": True, "sw_version": str(app.RevisionNumber()), "doc": None}
    if model is None:
        return info
    info["doc"] = model.GetTitle()
    info["path"] = model.GetPathName()
    info["doc_type"] = {1: "part", 2: "assembly", 3: "drawing"}.get(model.GetType(), "other")
    info["dirty"] = bool(model.GetSaveFlag())
    feats = []
    feat = model.FirstFeature()
    while feat is not None:
        ftype = feat.GetTypeName2()
        if ftype not in HIDDEN_FEATURE_TYPES:
            dims = []
            disp = feat.GetFirstDisplayDimension()
            while disp is not None:
                try:
                    d = _dim_entry(disp)
                    if d:
                        dims.append(d)
                except Exception:  # noqa: BLE001
                    pass
                disp = feat.GetNextDisplayDimension(disp)
            suppressed = False
            try:
                suppressed = bool(feat.IsSuppressed())
            except Exception:  # noqa: BLE001
                pass
            feats.append({"name": feat.Name, "type": ftype, "dims": dims, "suppressed": suppressed})
        feat = feat.GetNextFeature()
    info["features"] = feats
    try:
        box = model.GetPartBox(True)
        if box:
            info["box"] = [round(v / server.MM, 2) for v in box]
    except Exception:  # noqa: BLE001
        pass
    return info


def safe_state() -> dict[str, Any]:
    try:
        return on_com(_state)
    except Exception as e:  # noqa: BLE001
        return {"connected": False, "error": str(e)}


# ==========================================================================
# AI：Anthropic API
# ==========================================================================

SYSTEM_PROMPT = (
    "你是 SOLIDWORKS 建模助手，透過工具直接操作使用者電腦上的 SOLIDWORKS。"
    "使用者用中文描述要做的零件或修改，你用工具完成，最後用繁體中文簡短說明做了什麼、結果如何。\n"
    "規則：長度一律 mm，角度用度。不確定目前模型狀態時，先呼叫 get_model_info（特徵、尺寸、包絡範圍），"
    "選邊前可以先 list_edges。工具回傳「錯誤 / Error」時，先想原因（方向、選面點、草圖是否封閉）再修正重試，"
    "不要一直重複同一個呼叫；真的做不到就說明原因。不要呼叫 save_part 覆蓋使用者的檔案，除非使用者要求存檔。\n\n"
    "工具使用說明：\n" + (getattr(server.mcp, "instructions", None) or "")
)


class ApiChat:
    def __init__(self) -> None:
        self.messages: list[Any] = []

    def reset(self) -> None:
        self.messages = []

    def run(self, text: str, cfg: dict[str, Any]) -> None:
        try:
            import anthropic
        except ImportError:
            LOG.add("error", "還沒安裝 anthropic 套件：請雙擊 update.bat（或 setup.bat）重新安裝套件。")
            return
        client = anthropic.Anthropic(api_key=api_key(cfg))
        tools = [
            {"name": t["name"], "description": t["description"], "input_schema": t["input_schema"]}
            for t in TOOLS if t["name"] not in AI_HIDDEN_TOOLS
        ]
        tools[-1]["cache_control"] = {"type": "ephemeral"}  # 工具說明很長，快取起來省錢
        self.messages.append({"role": "user", "content": text})
        model = cfg.get("model") or DEFAULT_CONFIG["model"]
        for _ in range(MAX_AI_STEPS):
            kwargs = dict(
                model=model,
                max_tokens=16000,
                system=SYSTEM_PROMPT,
                tools=tools,
                messages=self.messages,
                output_config={"effort": cfg.get("effort") or "medium"},
            )
            try:
                resp = self._create(client, kwargs, fallback=not model.startswith("claude-haiku"))
            except anthropic.AuthenticationError:
                LOG.add("error", "API 金鑰無效，請到「設定」重新輸入。")
                self.messages.pop()
                return
            except anthropic.RateLimitError:
                LOG.add("error", "API 使用量超過限制，請稍後再試。")
                return
            except anthropic.APIStatusError as e:
                LOG.add("error", f"API 錯誤 {e.status_code}：{e.message}")
                return
            except anthropic.APIConnectionError as e:
                LOG.add("error", f"連不到 Anthropic API：{e}")
                return
            self.messages.append({"role": "assistant", "content": resp.content})
            for block in resp.content:
                if block.type == "text" and block.text.strip():
                    LOG.add("assistant", block.text)
            if resp.stop_reason == "refusal":
                LOG.add("error", "Claude 拒絕了這個要求。")
                return
            if resp.stop_reason == "max_tokens":
                LOG.add("error", "回應太長被截斷了，請把指令拆小一點再試。")
                return
            if resp.stop_reason == "pause_turn":
                continue
            uses = [b for b in resp.content if b.type == "tool_use"]
            if not uses:
                return
            results = []
            for u in uses:
                args = u.input if isinstance(u.input, dict) else {}
                LOG.add("tool", f"{u.name}({_fmt_args(args)})", tool=u.name)
                out = call_tool(u.name, args)
                is_err = out.startswith("錯誤")
                LOG.add("error" if is_err else "result", out)
                results.append({"type": "tool_result", "tool_use_id": u.id, "content": out, "is_error": is_err})
            self.messages.append({"role": "user", "content": results})
        LOG.add("error", f"已經連續呼叫 {MAX_AI_STEPS} 輪工具，先停下來。可以說「繼續」讓它接著做。")

    @staticmethod
    def _create(client: Any, kwargs: dict[str, Any], fallback: bool) -> Any:
        # 被安全機制拒絕時，自動改用其他模型接手（新版 SDK 才支援，舊版就用一般呼叫）
        if not fallback:
            return client.messages.create(**kwargs)
        try:
            return client.beta.messages.create(
                betas=["server-side-fallback-2026-07-01"], fallbacks="default", **kwargs
            )
        except TypeError:
            return client.messages.create(**kwargs)


def _fmt_args(args: dict[str, Any]) -> str:
    s = ", ".join(f"{k}={json.dumps(v, ensure_ascii=False)}" for k, v in args.items())
    return s if len(s) < 300 else s[:300] + "…"


# ==========================================================================
# AI：Claude Code（用使用者已登入的 claude 指令，不需要 API 金鑰）
# ==========================================================================


class ClaudeCodeChat:
    def __init__(self) -> None:
        self.session_id: str | None = None

    def reset(self) -> None:
        self.session_id = None

    def run(self, text: str, cfg: dict[str, Any]) -> None:
        exe = claude_cli()
        if not exe:
            LOG.add("error", "找不到 claude 指令。請先安裝 Claude Code，或到「設定」改用 API 金鑰。")
            return
        mcp_cfg = TMP / "mcp_config.json"
        mcp_cfg.write_text(json.dumps({"mcpServers": {"solidworks": {
            "command": sys.executable, "args": [str(HERE / "server.py")],
        }}}), encoding="utf-8")
        cmd = [
            exe, "-p", "--output-format", "stream-json", "--verbose",
            "--mcp-config", str(mcp_cfg), "--strict-mcp-config",
            "--allowedTools", "mcp__solidworks",
        ]
        if self.session_id:
            cmd += ["--resume", self.session_id]
        else:  # 第一輪把規則放在訊息前面（不用命令列參數，避免 Windows 引號/換行問題）
            text = f"<instructions>\n{SYSTEM_PROMPT}\n</instructions>\n\n{text}"
        env = dict(os.environ, PYTHONIOENCODING="utf-8")
        proc = subprocess.Popen(
            cmd, cwd=str(HERE), stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            env=env, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        assert proc.stdin and proc.stdout and proc.stderr
        proc.stdin.write(text.encode("utf-8"))
        proc.stdin.close()
        for raw in proc.stdout:
            line = raw.decode("utf-8", "replace").strip()
            if not line:
                continue
            try:
                ev = json.loads(line)
            except json.JSONDecodeError:
                continue
            self._handle(ev)
        proc.wait()
        if proc.returncode:
            err = proc.stderr.read().decode("utf-8", "replace").strip()
            LOG.add("error", f"Claude Code 結束碼 {proc.returncode}：{err[-1500:] or '(沒有訊息)'}")
        LOG.changed()

    def _handle(self, ev: dict[str, Any]) -> None:
        t = ev.get("type")
        if ev.get("session_id"):
            self.session_id = ev["session_id"]
        if t == "assistant":
            for b in ev.get("message", {}).get("content", []):
                if b.get("type") == "text" and b.get("text", "").strip():
                    LOG.add("assistant", b["text"])
                elif b.get("type") == "tool_use":
                    name = b.get("name", "").removeprefix("mcp__solidworks__")
                    LOG.add("tool", f"{name}({_fmt_args(b.get('input') or {})})", tool=name)
        elif t == "user":
            for b in ev.get("message", {}).get("content", []):
                if isinstance(b, dict) and b.get("type") == "tool_result":
                    c = b.get("content")
                    if isinstance(c, list):
                        c = "\n".join(x.get("text", "") for x in c if isinstance(x, dict))
                    c = str(c or "")
                    LOG.add("error" if b.get("is_error") or c.startswith("錯誤") else "result", c)
                    LOG.changed()
        elif t == "result" and ev.get("is_error"):
            LOG.add("error", str(ev.get("result") or ev.get("subtype")))


API_CHAT = ApiChat()
CC_CHAT = ClaudeCodeChat()


def run_job(label: str, fn: Any, *args: Any) -> bool:
    """在背景執行一件工作；已經有工作在跑就回傳 False。"""
    if not _job_lock.acquire(blocking=False):
        return False
    LOG.busy = label

    def work() -> None:
        try:
            fn(*args)
        except Exception as e:  # noqa: BLE001
            LOG.add("error", f"{e}\n{traceback.format_exc(limit=3)}")
        finally:
            LOG.busy = ""
            LOG.changed()
            _job_lock.release()

    threading.Thread(target=work, daemon=True).start()
    return True


def chat(text: str) -> None:
    cfg = load_config()
    backend = resolve_backend(cfg)
    if backend == "api":
        if not api_key(cfg):
            LOG.add("error", "還沒設定 API 金鑰，請按右上角「設定」。")
            return
        API_CHAT.run(text, cfg)
    elif backend == "claude_code":
        CC_CHAT.run(text, cfg)
    else:
        LOG.add("error", "還沒設定 AI：請按「設定」輸入 Anthropic API 金鑰，或安裝 Claude Code。"
                         "不用 AI 也可以在「工具表單」直接填參數操作。")


def direct_tool(name: str, args: dict[str, Any]) -> None:
    LOG.add("tool", f"{name}({_fmt_args(args)})", tool=name, manual=True)
    out = call_tool(name, args)
    LOG.add("error" if out.startswith("錯誤") else "result", out)


# ==========================================================================
# HTTP
# ==========================================================================


class Handler(BaseHTTPRequestHandler):
    server_version = "SolidworksUI"

    def log_message(self, fmt: str, *args: Any) -> None:  # 安靜一點
        pass

    # ---- 共用 ----
    def _host_ok(self) -> bool:
        # 只接受 localhost，避免其他網站透過 DNS rebinding 操作你的 SOLIDWORKS
        host = (self.headers.get("Host") or "").split(":")[0]
        return host in ("127.0.0.1", "localhost")

    def _send(self, code: int, body: bytes, ctype: str) -> None:
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, data: Any, code: int = 200) -> None:
        self._send(code, json.dumps(data, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def _body(self) -> dict[str, Any]:
        n = int(self.headers.get("Content-Length") or 0)
        if not n:
            return {}
        return json.loads(self.rfile.read(n).decode("utf-8"))

    # ---- GET ----
    def do_GET(self) -> None:  # noqa: N802
        if not self._host_ok():
            return self._send(403, b"forbidden", "text/plain")
        url = urlparse(self.path)
        q = {k: v[0] for k, v in parse_qs(url.query).items()}
        try:
            if url.path in ("/", "/index.html"):
                return self._send(200, (WEB / "index.html").read_bytes(), "text/html; charset=utf-8")
            if url.path == "/api/info":
                cfg = load_config()
                return self._json({
                    "version": server.VERSION,
                    "backend": resolve_backend(cfg),
                    "backend_setting": cfg.get("backend"),
                    "has_key": bool(api_key(cfg)),
                    "key_from_env": not cfg.get("api_key") and bool(os.environ.get("ANTHROPIC_API_KEY")),
                    "has_claude_cli": bool(claude_cli()),
                    "model": cfg.get("model"),
                    "models": MODELS,
                    "effort": cfg.get("effort"),
                    "tools": TOOLS,
                })
            if url.path == "/api/events":
                return self._json(LOG.since(int(q.get("after", 0))))
            if url.path == "/api/state":
                return self._json(safe_state())
            if url.path == "/api/snapshot":
                w, h = int(q.get("w", 0)), int(q.get("h", 0))
                try:
                    p = on_com(_snapshot, w, h)
                except Exception as e:  # noqa: BLE001
                    return self._send(503, str(e).encode("utf-8"), "text/plain; charset=utf-8")
                return self._send(200, p.read_bytes(), "image/bmp")
            if url.path == "/api/stl":
                try:
                    p = on_com(_export_stl)
                except Exception as e:  # noqa: BLE001
                    return self._send(503, str(e).encode("utf-8"), "text/plain; charset=utf-8")
                return self._send(200, p.read_bytes(), "model/stl")
            return self._send(404, b"not found", "text/plain")
        except (ConnectionError, BrokenPipeError):
            pass

    # ---- POST ----
    def do_POST(self) -> None:  # noqa: N802
        if not self._host_ok():
            return self._send(403, b"forbidden", "text/plain")
        if "application/json" not in (self.headers.get("Content-Type") or ""):
            return self._send(415, b"json only", "text/plain")
        url = urlparse(self.path)
        try:
            body = self._body()
        except Exception:  # noqa: BLE001
            return self._json({"ok": False, "error": "JSON 格式錯誤"}, 400)

        if url.path == "/api/chat":
            text = (body.get("text") or "").strip()
            if not text:
                return self._json({"ok": False, "error": "空白指令"}, 400)
            LOG.add("user", text)
            ok = run_job("AI 處理中…", chat, text)
            return self._json({"ok": ok, "error": None if ok else "上一個指令還在執行，請稍候"})
        if url.path == "/api/chat/reset":
            API_CHAT.reset()
            CC_CHAT.reset()
            LOG.add("info", "已開始新對話（AI 不會記得之前講過的話，但模型本身不變）")
            return self._json({"ok": True})
        if url.path == "/api/tool":
            name = body.get("name", "")
            if name not in TOOL_NAMES:
                return self._json({"ok": False, "error": f"沒有這個工具 {name}"}, 400)
            ok = run_job(f"執行 {name}…", direct_tool, name, body.get("args") or {})
            return self._json({"ok": ok, "error": None if ok else "上一個指令還在執行，請稍候"})
        if url.path == "/api/view":
            view = body.get("view", "iso")
            if view != "fit" and view not in VIEWS:
                return self._json({"ok": False, "error": "未知的視角"}, 400)
            try:
                on_com(_show_view, view)
            except Exception as e:  # noqa: BLE001
                return self._json({"ok": False, "error": str(e)})
            return self._json({"ok": True})
        if url.path == "/api/config":
            cfg = load_config()
            for k in ("backend", "model", "effort"):
                if k in body and body[k]:
                    cfg[k] = body[k]
            if "api_key" in body and body["api_key"] is not None:
                cfg["api_key"] = body["api_key"].strip()
            save_config(cfg)
            return self._json({"ok": True})
        if url.path == "/api/update":
            def do_update() -> None:
                LOG.add("info", updater.update(deps="auto")
                        + "\n更新後請關掉這個視窗的黑色命令列，再重新雙擊 ui.bat。")
            ok = run_job("更新中…", do_update)
            return self._json({"ok": ok})
        if url.path == "/api/check_update":
            try:
                loc, rem, newer = updater.check(timeout=8)
                return self._json({"ok": True, "local": loc, "latest": rem, "newer": newer})
            except Exception as e:  # noqa: BLE001
                return self._json({"ok": False, "error": str(e)})
        return self._json({"ok": False, "error": "not found"}, 404)


def main() -> int:
    ap = argparse.ArgumentParser(description="SOLIDWORKS 操作介面")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--no-browser", action="store_true", help="不要自動開瀏覽器")
    args = ap.parse_args()
    try:
        httpd = ThreadingHTTPServer(("127.0.0.1", args.port), Handler)
    except OSError:
        url = f"http://127.0.0.1:{args.port}"
        print(f"連接埠 {args.port} 已被使用：介面可能已經開著了，直接打開 {url}")
        if not args.no_browser:
            webbrowser.open(url)
        return 1
    url = f"http://127.0.0.1:{args.port}"
    print(f"SOLIDWORKS 操作介面 v{server.VERSION}：{url}")
    print("關掉這個視窗就會停止介面。")
    LOG.add("info", f"介面已啟動（v{server.VERSION}）。可以在右邊用中文下指令，或切到「工具表單」直接操作。")
    if not args.no_browser:
        threading.Timer(0.8, webbrowser.open, (url,)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
