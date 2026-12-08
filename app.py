#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
智学网年度报告 · 免安装一键桌面可视化版（入口程序）
==================================================
双击运行后自动启动本地 Web 控制台并在默认浏览器中打开，
引导同学完成「登录智学网 -> 一键抓取并生成双版本年度报告」。
"""

from __future__ import annotations

import argparse
import io
import json
import os
import re
import socket
import subprocess
import sys
import threading
import time
import traceback
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from types import SimpleNamespace
from typing import Any, Dict, List, Optional

import cdp_login
import ui_template
import zhixue_core


def get_app_dir() -> Path:
    if getattr(sys, "frozen", False):
        if sys.platform == "darwin":
            # Avoid writing inside a macOS .app bundle or translocated read-only path
            desktop = Path.home() / "Desktop"
            return desktop if desktop.exists() else Path.home()
        exe_dir = Path(sys.executable).resolve().parent
        try:
            probe = exe_dir / ".write_test.tmp"
            probe.write_text("ok", encoding="utf-8")
            probe.unlink(missing_ok=True)
            return exe_dir
        except Exception:
            desktop = Path.home() / "Desktop"
            return desktop if desktop.exists() else Path.home()
    return Path(__file__).resolve().parent


APP_DIR = get_app_dir()
OUTPUT_DIR = APP_DIR / "智学网年度报告_输出"
CACHE_DIR = OUTPUT_DIR / "_cache"
PROFILE_DIR = CACHE_DIR / "browser_profile"

AUTH_FILE = CACHE_DIR / "auth.json"
RAW_CACHE_FILE = CACHE_DIR / "raw_export_data.json"
EXCEL_FILE = OUTPUT_DIR / "智学网全部历史成绩总表.xlsx"
REPORT_HTML_FILE = OUTPUT_DIR / "智学网高中三年年度总结报告.html"
WRAPPED_HTML_FILE = OUTPUT_DIR / "智学网三年活力年度报告_Wrapped版.html"


def pick_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def open_local_folder(path: Path) -> None:
    path.mkdir(parents=True, exist_ok=True)
    if sys.platform == "win32":
        os.startfile(str(path))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


class _StreamCapturer(io.TextIOBase):
    """Redirects print() lines from zhixue_core into AppState live logs + progress."""

    _PROGRESS_RE = re.compile(r"进度:\s*(\d+)/(\d+)")

    def __init__(self, state: "AppState", orig_stream: Any) -> None:
        self._state = state
        self._orig = orig_stream
        self._buf = ""

    def write(self, s: str) -> int:
        if not s:
            return 0
        if self._orig:
            try:
                self._orig.write(s)
            except Exception:
                pass
        self._buf += s
        while "\n" in self._buf:
            line, self._buf = self._buf.split("\n", 1)
            line = line.strip()
            if line:
                self._handle_line(line)
        return len(s)

    def flush(self) -> None:
        if self._buf.strip():
            self._handle_line(self._buf.strip())
            self._buf = ""
        if self._orig:
            try:
                self._orig.flush()
            except Exception:
                pass

    def _handle_line(self, line: str) -> None:
        pct: Optional[int] = None
        text: Optional[str] = None

        if "步骤 1/4" in line:
            pct, text = 8, "步骤 1/4：获取用户信息与学年列表..."
        elif "步骤 2/4" in line:
            pct, text = 16, "步骤 2/4：拉取全部学年考试清单..."
        elif "步骤 3/4" in line:
            pct, text = 26, "步骤 3/4：并发抓取单科试卷与精准排名趋势图..."
        elif "步骤 4/4" in line:
            pct, text = 82, "步骤 4/4：汇总原始数据与精准位次..."
        elif "[阶段 2/3]" in line:
            pct, text = 90, "正在执行四级数据清洗与多维学业分析..."
        elif "[阶段 3/3]" in line:
            pct, text = 95, "正在渲染双版本离线 HTML 报告..."
        else:
            m = self._PROGRESS_RE.search(line)
            if m:
                done_n = int(m.group(1))
                total_n = max(1, int(m.group(2)))
                pct = min(84, 26 + int((done_n / total_n) * 58))
                text = f"正在抓取与解析趋势图 ({done_n}/{total_n})..."

        self._state.append_log(line, pct=pct, text=text)


class AppState:
    def __init__(self) -> None:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        CACHE_DIR.mkdir(parents=True, exist_ok=True)
        self.lock = threading.Lock()
        self.last_heartbeat = time.time()
        self.shutdown_requested = False

        self.login_state = "logged_in" if AUTH_FILE.exists() else "idle"
        self.login_message = (
            "检测到本地已有上次保存的智学网登录态，可直接点击第 3 步开始生成（如提示过期再重新登录即可）。"
            if AUTH_FILE.exists()
            else ""
        )

        self.gen_state = "idle"  # idle | running | done | error
        self.progress_pct = 0
        self.progress_text = ""
        self.logs: List[str] = []
        self.result_summary = ""

        self.login_session = cdp_login.BrowserLoginSession(
            profile_dir=PROFILE_DIR,
            auth_file=AUTH_FILE,
            on_update=self.update_login_fields,
        )

    def touch_heartbeat(self) -> None:
        with self.lock:
            self.last_heartbeat = time.time()

    def update_login_fields(self, fields: Dict[str, Any]) -> None:
        with self.lock:
            if "login_state" in fields:
                self.login_state = fields["login_state"]
            if "login_message" in fields:
                self.login_message = fields["login_message"]

    def append_log(self, line: str, pct: Optional[int] = None, text: Optional[str] = None) -> None:
        with self.lock:
            self.logs.append(line)
            if len(self.logs) > 250:
                self.logs = self.logs[-250:]
            if pct is not None and pct >= self.progress_pct:
                self.progress_pct = pct
            if text is not None:
                self.progress_text = text

    def snapshot(self) -> Dict[str, Any]:
        with self.lock:
            return {
                "output_dir": str(OUTPUT_DIR),
                "login_state": self.login_state,
                "login_message": self.login_message,
                "has_auth": AUTH_FILE.exists(),
                "has_cache": RAW_CACHE_FILE.exists(),
                "has_excel": EXCEL_FILE.exists(),
                "has_reports": REPORT_HTML_FILE.exists() and WRAPPED_HTML_FILE.exists(),
                "gen_state": self.gen_state,
                "progress_pct": self.progress_pct,
                "progress_text": self.progress_text,
                "logs": list(self.logs[-120:]),
                "result_summary": self.result_summary,
            }

    def start_login(self) -> tuple[bool, str]:
        ok, msg = self.login_session.start()
        with self.lock:
            self.login_state = "waiting" if ok else "error"
            self.login_message = msg
        return ok, msg

    def check_login_now(self) -> tuple[bool, str]:
        ok, msg = self.login_session.check_now()
        with self.lock:
            if not ok and self.login_state != "logged_in":
                self.login_message = msg
        return ok, msg

    def start_generate(
        self,
        mode: str,
        name: Optional[str],
        hide_school: bool,
        fast: bool,
    ) -> tuple[bool, str]:
        with self.lock:
            if self.gen_state == "running":
                return False, "当前已有任务正在运行，请稍候..."
            if mode == "full" and not AUTH_FILE.exists():
                return False, "请先完成第 1 步登录智学网！"
            if mode == "excel" and not (EXCEL_FILE.exists() or RAW_CACHE_FILE.exists()):
                return False, "未找到本地 Excel 或成绩缓存，请先联网抓取一次。"

            self.gen_state = "running"
            self.progress_pct = 3
            self.progress_text = "正在初始化任务..."
            self.logs = []
            self.result_summary = ""

        t = threading.Thread(
            target=self._run_pipeline,
            args=(mode, name, hide_school, fast),
            daemon=True,
        )
        t.start()
        return True, "已启动生成任务"

    def _run_pipeline(
        self,
        mode: str,
        name: Optional[str],
        hide_school: bool,
        fast: bool,
    ) -> None:
        orig_stdout = sys.stdout
        capturer = _StreamCapturer(self, orig_stdout)
        sys.stdout = capturer
        t0 = time.time()

        try:
            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
            CACHE_DIR.mkdir(parents=True, exist_ok=True)

            # Redirect zhixue_core module globals safely into OUTPUT_DIR / CACHE_DIR
            zhixue_core.AUTH_FILE = AUTH_FILE
            zhixue_core.RAW_CACHE_FILE = RAW_CACHE_FILE
            zhixue_core.EXCEL_FILE = EXCEL_FILE
            zhixue_core.REPORT_HTML_FILE = REPORT_HTML_FILE
            zhixue_core.WRAPPED_HTML_FILE = WRAPPED_HTML_FILE

            # Step 1: Fetch / build Excel
            if mode == "excel":
                if EXCEL_FILE.exists():
                    print(f"[阶段 1/3] 复用本地成绩总表：{EXCEL_FILE.name}", flush=True)
                    self.append_log("跳过联网抓取，直接基于本地成绩表重生成报告...", pct=65, text="读取本地成绩总表...")
                else:
                    print(f"[阶段 1/3] 从本地缓存重建 Excel：{RAW_CACHE_FILE.name}", flush=True)
                    raw_payload = json.loads(RAW_CACHE_FILE.read_text(encoding="utf-8"))
                    zhixue_core.build_excel(raw_payload, EXCEL_FILE)
            else:
                print("[阶段 1/3] 开始全量抓取智学网历史成绩与趋势图精准位次...", flush=True)
                client = zhixue_core.ZhixueClient(AUTH_FILE, delay=0.02)
                raw_payload = zhixue_core.fetch_all_data(
                    client,
                    include_diagnostics=not fast,
                    workers=8,
                )
                print("正在写入 5-Sheet Excel 成绩总表...", flush=True)
                zhixue_core.build_excel(raw_payload, EXCEL_FILE)

            # Step 2: Clean & analyze
            print(f"[阶段 2/3] 正在读取成绩总表并执行四级清洗与多维学业分析：{EXCEL_FILE.name}", flush=True)
            raw_data = zhixue_core.load_workbook_data(EXCEL_FILE)
            cleaned = zhixue_core.clean_and_classify(raw_data)
            args_ns = SimpleNamespace(name=name, school=None, hide_school=hide_school)
            base_payload = zhixue_core.compute_analytics(cleaned, args_ns)

            c = base_payload["cleaning"]
            m = base_payload["meta"]
            print(
                f"  - 跨度 {m['start_date']} ~ {m['end_date']}（{m['span_days']} 天）| "
                f"有效考试 {c['clean_exam_count']} 场 | 多科大考 {c['major_exam_count']} 场",
                flush=True,
            )

            # Step 3: Render dual HTML reports
            print("[阶段 3/3] 正在生成双版本离线 HTML 年度报告...", flush=True)
            report_html = zhixue_core.render_html(base_payload)
            REPORT_HTML_FILE.write_text(report_html, encoding="utf-8")
            print(f"  [OK] 暗夜星轨年鉴版：{REPORT_HTML_FILE.name}（{REPORT_HTML_FILE.stat().st_size / 1024:.1f} KB）", flush=True)

            wrapped_payload = zhixue_core.compute_wrapped_payload(cleaned, base_payload)
            wrapped_html = zhixue_core.render_wrapped_html(wrapped_payload)
            WRAPPED_HTML_FILE.write_text(wrapped_html, encoding="utf-8")
            print(f"  [OK] Replay / Wrapped 活力版：{WRAPPED_HTML_FILE.name}（{WRAPPED_HTML_FILE.stat().st_size / 1024:.1f} KB）", flush=True)

            elapsed = time.time() - t0
            summary = (
                f"总耗时 {elapsed:.1f} 秒 | 跨度 {m['start_date']} ~ {m['end_date']}（{m['span_days']} 天）| "
                f"有效考试 {c['clean_exam_count']} 场 | 年度人格：{wrapped_payload['persona']['title']}"
            )
            print(f"全部完成！{summary}", flush=True)
            with self.lock:
                self.gen_state = "done"
                self.progress_pct = 100
                self.progress_text = "全部完成！"
                self.result_summary = summary
        except Exception as exc:
            err_msg = str(exc)
            print(f"[错误] 生成失败：{err_msg}", flush=True)
            print(traceback.format_exc(), flush=True)
            with self.lock:
                self.gen_state = "error"
                self.progress_text = f"生成出错：{err_msg}"
                if "认证失败" in err_msg or "登录态" in err_msg or "401" in err_msg or "403" in err_msg:
                    self.login_state = "error"
                    self.login_message = "智学网登录态已过期，请重新点击「打开浏览器登录智学网」后再生成。"
        finally:
            capturer.flush()
            sys.stdout = orig_stdout


def make_handler(state: AppState, server_ref: List[Optional[ThreadingHTTPServer]]):
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: Any) -> None:
            return  # keep console clean

        def _send_json(self, obj: Any, status: int = 200) -> None:
            data = json.dumps(obj, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(data)

        def _send_html(self, html_bytes: bytes, status: int = 200) -> None:
            self.send_response(status)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(html_bytes)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(html_bytes)

        def _read_body(self, max_bytes: int = 120 * 1024 * 1024) -> bytes:
            length = int(self.headers.get("Content-Length") or "0")
            if length <= 0:
                return b""
            if length > max_bytes:
                raise ValueError("上传文件过大")
            return self.rfile.read(length)

        def do_GET(self) -> None:
            state.touch_heartbeat()
            path = self.path.split("?", 1)[0]

            if path == "/" or path == "/index.html":
                self._send_html(ui_template.UI_HTML.encode("utf-8"))
                return
            if path == "/api/status":
                self._send_json(state.snapshot())
                return
            if path == "/reports/star":
                if REPORT_HTML_FILE.exists():
                    self._send_html(REPORT_HTML_FILE.read_bytes())
                else:
                    self._send_html("<h3>尚未生成暗夜星轨年鉴报告</h3>".encode("utf-8"), 404)
                return
            if path == "/reports/wrapped":
                if WRAPPED_HTML_FILE.exists():
                    self._send_html(WRAPPED_HTML_FILE.read_bytes())
                else:
                    self._send_html("<h3>尚未生成 Wrapped 活力报告</h3>".encode("utf-8"), 404)
                return

            self.send_error(HTTPStatus.NOT_FOUND, "Not Found")

        def do_POST(self) -> None:
            state.touch_heartbeat()
            path = self.path.split("?", 1)[0]

            try:
                if path == "/api/heartbeat":
                    self._send_json({"ok": True})
                    return

                if path == "/api/login/start":
                    ok, msg = state.start_login()
                    self._send_json({"ok": ok, "message": msg})
                    return

                if path == "/api/login/check":
                    ok, msg = state.check_login_now()
                    self._send_json({"ok": ok, "message": msg})
                    return

                if path == "/api/upload-har":
                    body = self._read_body()
                    ok, payload, msg = cdp_login.parse_har_bytes_to_auth(body)
                    if ok and payload:
                        AUTH_FILE.parent.mkdir(parents=True, exist_ok=True)
                        AUTH_FILE.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
                        state.update_login_fields({"login_state": "logged_in", "login_message": msg})
                    else:
                        state.update_login_fields({"login_state": "error", "login_message": msg})
                    self._send_json({"ok": ok, "message": msg})
                    return

                if path == "/api/upload-excel":
                    body = self._read_body()
                    if not body or not body[:2] == b"PK":
                        self._send_json({"ok": False, "message": "请上传有效的 .xlsx Excel 文件"})
                        return
                    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
                    EXCEL_FILE.write_bytes(body)
                    msg = f"已导入成绩表（{len(body) / 1024:.1f} KB），现在可直接点击第 3 步「仅修改设置重新生成（2 秒）」！"
                    state.update_login_fields({"login_message": msg})
                    self._send_json({"ok": True, "message": msg})
                    return

                if path == "/api/generate":
                    body = self._read_body(max_bytes=1024 * 1024)
                    req = json.loads(body.decode("utf-8")) if body else {}
                    ok, msg = state.start_generate(
                        mode=str(req.get("mode") or "full"),
                        name=req.get("name"),
                        hide_school=bool(req.get("hide_school", False)),
                        fast=bool(req.get("fast", False)),
                    )
                    self._send_json({"ok": ok, "message": msg})
                    return

                if path == "/api/open-folder":
                    open_local_folder(OUTPUT_DIR)
                    self._send_json({"ok": True})
                    return

                if path == "/api/shutdown":
                    self._send_json({"ok": True})
                    state.shutdown_requested = True
                    state.login_session.stop(close_browser=True)
                    srv = server_ref[0]
                    if srv is not None:
                        threading.Thread(target=srv.shutdown, daemon=True).start()
                    return

                self.send_error(HTTPStatus.NOT_FOUND, "Not Found")
            except Exception as exc:
                self._send_json({"ok": False, "message": str(exc)}, status=500)

    return Handler


def main() -> None:
    zhixue_core.configure_console_encoding()

    parser = argparse.ArgumentParser(description="智学网年度报告 · 一键可视化桌面工具")
    parser.add_argument("--port", type=int, default=0, help="指定本地端口（默认自动分配）")
    parser.add_argument("--no-browser", action="store_true", help="启动时不自动打开浏览器")
    args = parser.parse_args()

    port = args.port or pick_free_port()
    state = AppState()
    server_ref: List[Optional[ThreadingHTTPServer]] = [None]
    server = ThreadingHTTPServer(("127.0.0.1", port), make_handler(state, server_ref))
    server_ref[0] = server
    url = f"http://127.0.0.1:{port}/"

    # Idle auto-shutdown watchdog (15 minutes without heartbeat & no active task)
    def watchdog() -> None:
        while not state.shutdown_requested:
            time.sleep(10)
            with state.lock:
                idle_sec = time.time() - state.last_heartbeat
                busy = state.gen_state == "running" or state.login_state == "waiting"
            if not busy and idle_sec > 900:
                state.login_session.stop(close_browser=True)
                server.shutdown()
                return

    threading.Thread(target=watchdog, daemon=True).start()

    if not args.no_browser:
        threading.Timer(0.4, lambda: webbrowser.open(url)).start()

    print(f"智学网年度报告一键工具已启动：{url}", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        state.login_session.stop(close_browser=True)
        server.server_close()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        log_path = APP_DIR / "启动错误日志.txt"
        try:
            log_path.write_text(traceback.format_exc(), encoding="utf-8")
        except Exception:
            pass
        raise
