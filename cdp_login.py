#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
零 Playwright 依赖的智学网一键登录模块
======================================
自动探测本机已安装的 Microsoft Edge / Google Chrome，以独立临时用户目录启动
Remote Debugging 窗口访问智学网；同学正常登录（含扫码/验证码）后，自动通过
Chrome DevTools Protocol (CDP) 提取 zhixue.com Cookie 并换取 XToken，保存为
auth.json，全程纯本地运行、无需手动抓包。

同时内置 HAR 离线解析备用函数。
"""

from __future__ import annotations

import base64
import hashlib
import json
import os
import shutil
import socket
import struct
import subprocess
import sys
import threading
import time
import uuid
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple
from urllib.parse import urlparse

import requests

BASE_URL = "https://www.zhixue.com"
AUTH_SECRET = "iflytek!@#123student"
AUTH_BIZ_CODE = "0001"


def find_system_browser() -> Optional[Tuple[str, str]]:
    """Return (display_name, executable_path) for an installed Edge/Chrome browser."""
    candidates: List[Tuple[str, str]] = []

    if sys.platform == "win32":
        local_app = os.environ.get("LOCALAPPDATA", "")
        prog_x86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
        prog = os.environ.get("ProgramFiles", r"C:\Program Files")
        candidates = [
            ("Microsoft Edge", os.path.join(prog_x86, "Microsoft", "Edge", "Application", "msedge.exe")),
            ("Microsoft Edge", os.path.join(prog, "Microsoft", "Edge", "Application", "msedge.exe")),
            ("Google Chrome", os.path.join(prog, "Google", "Chrome", "Application", "chrome.exe")),
            ("Google Chrome", os.path.join(prog_x86, "Google", "Chrome", "Application", "chrome.exe")),
            ("Google Chrome", os.path.join(local_app, "Google", "Chrome", "Application", "chrome.exe")),
            ("Microsoft Edge", os.path.join(local_app, "Microsoft", "Edge", "Application", "msedge.exe")),
        ]
        for label, cmd in [("Microsoft Edge", "msedge"), ("Google Chrome", "chrome")]:
            found = shutil.which(cmd)
            if found:
                candidates.append((label, found))
    elif sys.platform == "darwin":
        candidates = [
            ("Google Chrome", "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
            ("Microsoft Edge", "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
            ("Chromium", "/Applications/Chromium.app/Contents/MacOS/Chromium"),
        ]
    else:
        for label, cmd in [
            ("Google Chrome", "google-chrome"),
            ("Microsoft Edge", "microsoft-edge"),
            ("Chromium", "chromium"),
            ("Chromium", "chromium-browser"),
        ]:
            found = shutil.which(cmd)
            if found:
                candidates.append((label, found))

    for name, path in candidates:
        if path and os.path.isfile(path):
            return name, path
    return None


def pick_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


class _MinimalWebSocket:
    """Tiny RFC 6455 client using Python stdlib only (no proxy interference)."""

    def __init__(self, ws_url: str, timeout: float = 6.0) -> None:
        parsed = urlparse(ws_url)
        host = parsed.hostname or "127.0.0.1"
        port = parsed.port or 80
        path = parsed.path or "/"
        if parsed.query:
            path += "?" + parsed.query

        self.sock = socket.create_connection((host, port), timeout=timeout)
        self.sock.settimeout(timeout)
        self._buf = bytearray()

        key = base64.b64encode(os.urandom(16)).decode("ascii")
        req = (
            f"GET {path} HTTP/1.1\r\n"
            f"Host: {host}:{port}\r\n"
            f"Upgrade: websocket\r\n"
            f"Connection: Upgrade\r\n"
            f"Sec-WebSocket-Key: {key}\r\n"
            f"Sec-WebSocket-Version: 13\r\n"
            f"\r\n"
        ).encode("utf-8")
        self.sock.sendall(req)

        # Read HTTP handshake response
        header_end = -1
        while header_end == -1:
            chunk = self.sock.recv(4096)
            if not chunk:
                raise ConnectionError("WebSocket 握手失败：连接已关闭")
            self._buf.extend(chunk)
            header_end = self._buf.find(b"\r\n\r\n")
            if len(self._buf) > 65536:
                raise ConnectionError("WebSocket 握手响应过大")

        header_bytes = bytes(self._buf[:header_end])
        del self._buf[: header_end + 4]
        first_line = header_bytes.split(b"\r\n", 1)[0].decode("latin1", errors="replace")
        if "101" not in first_line:
            raise ConnectionError(f"WebSocket 握手被拒绝: {first_line}")

    def _read_exact(self, n: int) -> bytes:
        while len(self._buf) < n:
            chunk = self.sock.recv(max(4096, n - len(self._buf)))
            if not chunk:
                raise EOFError("WebSocket 连接已断开")
            self._buf.extend(chunk)
        out = bytes(self._buf[:n])
        del self._buf[:n]
        return out

    def _send_frame(self, opcode: int, payload: bytes) -> None:
        mask = os.urandom(4)
        length = len(payload)
        header = bytearray([0x80 | (opcode & 0x0F)])
        if length < 126:
            header.append(0x80 | length)
        elif length < 65536:
            header.append(0x80 | 126)
            header.extend(struct.pack("!H", length))
        else:
            header.append(0x80 | 127)
            header.extend(struct.pack("!Q", length))
        header.extend(mask)
        masked = bytes(b ^ mask[i & 3] for i, b in enumerate(payload))
        self.sock.sendall(bytes(header) + masked)

    def send_text(self, text: str) -> None:
        self._send_frame(0x1, text.encode("utf-8"))

    def recv_text(self) -> str:
        fragments: List[bytes] = []
        while True:
            b1, b2 = self._read_exact(2)
            fin = (b1 & 0x80) != 0
            opcode = b1 & 0x0F
            masked = (b2 & 0x80) != 0
            length = b2 & 0x7F
            if length == 126:
                length = struct.unpack("!H", self._read_exact(2))[0]
            elif length == 127:
                length = struct.unpack("!Q", self._read_exact(8))[0]
            mask_key = self._read_exact(4) if masked else b""
            payload = self._read_exact(length)
            if masked:
                payload = bytes(b ^ mask_key[i & 3] for i, b in enumerate(payload))

            if opcode == 0x8:  # Close
                raise EOFError("WebSocket 收到关闭帧")
            if opcode == 0x9:  # Ping
                self._send_frame(0xA, payload)
                continue
            if opcode == 0xA:  # Pong
                continue
            if opcode in (0x0, 0x1, 0x2):
                fragments.append(payload)
                if fin:
                    return b"".join(fragments).decode("utf-8", errors="replace")

    def close(self) -> None:
        try:
            self._send_frame(0x8, b"")
        except Exception:
            pass
        try:
            self.sock.close()
        except Exception:
            pass


def _local_get_json(port: int, path: str, timeout: float = 3.0) -> Any:
    """HTTP GET against 127.0.0.1 bypassing all system proxies."""
    sess = requests.Session()
    sess.trust_env = False
    resp = sess.get(f"http://127.0.0.1:{port}{path}", timeout=timeout)
    resp.raise_for_status()
    return resp.json()


def _cdp_call(ws_url: str, method: str, params: Optional[dict] = None, timeout: float = 6.0) -> dict:
    ws = _MinimalWebSocket(ws_url, timeout=timeout)
    try:
        req_id = 1
        ws.send_text(json.dumps({"id": req_id, "method": method, "params": params or {}}))
        deadline = time.time() + timeout
        while time.time() < deadline:
            raw = ws.recv_text()
            msg = json.loads(raw)
            if msg.get("id") == req_id:
                if "error" in msg:
                    raise RuntimeError(f"CDP 错误: {msg['error']}")
                return msg.get("result") or {}
        raise TimeoutError(f"CDP {method} 响应超时")
    finally:
        ws.close()


def fetch_zhixue_cookies_via_cdp(port: int) -> List[Dict[str, Any]]:
    """Fetch all zhixue.com cookies from a running CDP-enabled browser."""
    cookies: List[Dict[str, Any]] = []

    # 1) Try browser-level Storage.getCookies first
    try:
        ver = _local_get_json(port, "/json/version", timeout=2.5)
        ws_url = ver.get("webSocketDebuggerUrl")
        if ws_url:
            res = _cdp_call(ws_url, "Storage.getCookies", timeout=5.0)
            cookies = res.get("cookies") or []
    except Exception:
        cookies = []

    # 2) Fallback: page-level Network.getAllCookies
    if not cookies:
        targets = _local_get_json(port, "/json", timeout=2.5)
        for t in targets:
            ws_url = t.get("webSocketDebuggerUrl")
            if ws_url and t.get("type") == "page":
                try:
                    res = _cdp_call(ws_url, "Network.getAllCookies", timeout=5.0)
                    cookies = res.get("cookies") or []
                    if cookies:
                        break
                except Exception:
                    continue

    zhixue_cookies: List[Dict[str, Any]] = []
    for c in cookies:
        domain = str(c.get("domain") or "").lower()
        name = c.get("name")
        value = c.get("value")
        if name and "zhixue.com" in domain:
            zhixue_cookies.append(
                {
                    "name": str(name),
                    "value": str(value or ""),
                    "domain": str(c.get("domain") or ".zhixue.com"),
                    "path": str(c.get("path") or "/"),
                }
            )
    return zhixue_cookies


def _make_signed_headers(xtoken: str) -> dict[str, str]:
    guid = str(uuid.uuid4())
    ts = str(int(time.time() * 1000))
    sig = hashlib.md5(f"{guid}{ts}{AUTH_SECRET}".encode("utf-8")).hexdigest()
    return {
        "XToken": xtoken,
        "token": xtoken,
        "authbizcode": AUTH_BIZ_CODE,
        "authguid": guid,
        "authtimestamp": ts,
        "authtoken": sig,
    }


def verify_and_build_auth_payload(
    cookies: List[Dict[str, Any]],
    existing_xtoken: str = "",
) -> Tuple[bool, Optional[Dict[str, Any]], str]:
    """
    Validate zhixue.com cookies by exchanging for XToken and verifying getUserInfo.
    Returns (ok, auth_payload, status_message).
    """
    if not cookies:
        return False, None, "尚未检测到智学网 Cookie"

    # Deduplicate by cookie name (prefer more specific or latest)
    dedup: Dict[str, Dict[str, Any]] = {}
    for c in cookies:
        if c.get("name"):
            dedup[c["name"]] = c
    cookie_list = list(dedup.values())
    cookie_str = "; ".join(f"{c['name']}={c['value']}" for c in cookie_list)

    sess = requests.Session()
    sess.trust_env = False
    sess.headers.update(
        {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/132.0.0.0 Safari/537.36"
            ),
            "Referer": "https://www.zhixue.com/",
            "Accept": "application/json, text/plain, */*",
            "Accept-Language": "zh-CN,zh;q=0.9",
            "role": "student",
            "Cookie": cookie_str,
        }
    )

    xtoken = existing_xtoken
    try:
        r = sess.get(f"{BASE_URL}/addon/error/book/index", timeout=8)
        if r.status_code == 200:
            data = r.json()
            if data.get("errorCode") == 0 and data.get("result"):
                xtoken = str(data["result"])
    except Exception:
        pass

    if not xtoken:
        return False, None, "请先在浏览器中完成智学网账号登录"

    # Verify student session works against academicYear or getUserInfo
    display_label = "已登录智学网"
    try:
        u = sess.get(
            f"{BASE_URL}/zhixuebao/base/common/getUserInfo",
            headers=_make_signed_headers(xtoken),
            timeout=8,
        )
        if u.status_code == 200:
            uj = u.json()
            if uj.get("errorCode") == 0 and isinstance(uj.get("result"), dict):
                utype = uj["result"].get("userType") or "STUDENT"
                display_label = f"已登录智学网（身份：{utype}）"
            else:
                return False, None, "登录态尚未就绪，请进入成绩页面后再试"
        else:
            return False, None, f"验证登录态失败（HTTP {u.status_code}）"
    except Exception as exc:
        return False, None, f"验证登录态时网络异常：{exc}"

    payload = {
        "cookies": cookie_list,
        "auth_headers_found": ["Cookie", "XToken"],
        "has_cookie": True,
        "raw_auth_headers": {
            "Cookie": cookie_str,
            "XToken": xtoken,
        },
        "verified_at": time.strftime("%Y-%m-%d %H:%M:%S"),
    }
    return True, payload, display_label


def parse_har_bytes_to_auth(har_bytes: bytes) -> Tuple[bool, Optional[Dict[str, Any]], str]:
    """Parse an uploaded .har file and extract verified zhixue.com auth.json payload."""
    try:
        har_data = json.loads(har_bytes.decode("utf-8", errors="replace"))
    except Exception as exc:
        return False, None, f"HAR 文件解析失败（不是有效的 JSON）：{exc}"

    entries = har_data.get("log", {}).get("entries", [])
    cookie_map: Dict[str, Dict[str, Any]] = {}
    xtoken = ""
    raw_cookie_header = ""

    for entry in entries:
        req = entry.get("request", {})
        url = req.get("url", "")
        host = (urlparse(url).hostname or "").lower()
        if "zhixue.com" not in host:
            continue
        for c in req.get("cookies", []):
            cname = c.get("name")
            if cname:
                cookie_map[cname] = {
                    "name": cname,
                    "value": c.get("value", ""),
                    "domain": ".zhixue.com",
                    "path": "/",
                }
        for h in req.get("headers", []):
            hname = (h.get("name") or "").lower()
            hval = h.get("value") or ""
            if hname in ("xtoken", "x-token", "token") and hval:
                xtoken = hval
            elif hname == "cookie" and len(hval) > len(raw_cookie_header):
                raw_cookie_header = hval

    if not cookie_map and raw_cookie_header:
        for part in raw_cookie_header.split(";"):
            part = part.strip()
            if "=" in part:
                k, v = part.split("=", 1)
                cookie_map[k.strip()] = {
                    "name": k.strip(),
                    "value": v.strip(),
                    "domain": ".zhixue.com",
                    "path": "/",
                }

    if not cookie_map:
        return False, None, "HAR 文件中未找到 zhixue.com 的登录 Cookie，请确认已在智学网登录状态下导出 HAR。"

    ok, payload, msg = verify_and_build_auth_payload(list(cookie_map.values()), existing_xtoken=xtoken)
    if ok:
        return True, payload, f"HAR 导入成功！{msg}"

    # Even if offline or token check temporarily failed, return cookie payload with warning if xtoken exists
    if xtoken:
        cookie_list = list(cookie_map.values())
        cookie_str = "; ".join(f"{c['name']}={c['value']}" for c in cookie_list)
        fallback = {
            "cookies": cookie_list,
            "auth_headers_found": ["Cookie", "XToken"],
            "has_cookie": True,
            "raw_auth_headers": {"Cookie": cookie_str, "XToken": xtoken},
            "verified_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        }
        return True, fallback, "已从 HAR 提取登录态（离线模式）"

    return False, None, f"HAR 中的登录态可能已过期：{msg}"


class BrowserLoginSession:
    """Manages launching system Edge/Chrome and polling until zhixue.com login completes."""

    def __init__(self, profile_dir: Path, auth_file: Path, on_update: Callable[[dict], None]) -> None:
        self.profile_dir = profile_dir
        self.auth_file = auth_file
        self.on_update = on_update
        self._lock = threading.Lock()
        self._proc: Optional[subprocess.Popen] = None
        self._port: Optional[int] = None
        self._stop_event = threading.Event()
        self._thread: Optional[threading.Thread] = None
        self._browser_name: str = ""

    def is_running(self) -> bool:
        with self._lock:
            return self._proc is not None and self._proc.poll() is None

    def start(self) -> Tuple[bool, str]:
        with self._lock:
            if self._proc is not None and self._proc.poll() is None:
                return True, f"登录窗口（{self._browser_name}）已在运行，请在弹出的浏览器中登录智学网。"

            found = find_system_browser()
            if not found:
                return False, "未检测到 Microsoft Edge 或 Google Chrome 浏览器，请使用下方的「备用：导入 HAR 文件」功能。"

            self._browser_name, browser_exe = found
            self._port = pick_free_port()
            self.profile_dir.mkdir(parents=True, exist_ok=True)
            self._stop_event.clear()

            cmd = [
                browser_exe,
                f"--remote-debugging-port={self._port}",
                "--remote-allow-origins=*",
                f"--user-data-dir={str(self.profile_dir)}",
                "--no-first-run",
                "--no-default-browser-check",
                "--window-size=1220,820",
                "https://www.zhixue.com/",
            ]
            creationflags = 0
            if sys.platform == "win32":
                creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)

            try:
                self._proc = subprocess.Popen(
                    cmd,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    creationflags=creationflags,
                )
            except Exception as exc:
                self._proc = None
                return False, f"启动 {self._browser_name} 失败：{exc}"

            self._thread = threading.Thread(target=self._poll_loop, daemon=True)
            self._thread.start()
            return True, f"已为你打开 {self._browser_name}，请在弹出窗口中登录智学网（登录成功后会自动检测，无需手动关窗）。"

    def check_now(self) -> Tuple[bool, str]:
        port = self._port
        if not port or not self.is_running():
            return False, "当前没有打开登录浏览器窗口。"
        try:
            cookies = fetch_zhixue_cookies_via_cdp(port)
            ok, payload, msg = verify_and_build_auth_payload(cookies)
            if ok and payload:
                self._save_and_finish(payload, msg)
                return True, msg
            return False, msg
        except Exception as exc:
            return False, f"检测登录态时出现临时错误，请稍后再试：{exc}"

    def _save_and_finish(self, payload: Dict[str, Any], msg: str) -> None:
        self.auth_file.parent.mkdir(parents=True, exist_ok=True)
        self.auth_file.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        self.on_update(
            {
                "login_state": "logged_in",
                "login_message": f"登录成功！{msg}（已自动安全保存在本地）",
            }
        )
        self.stop(close_browser=True)

    def _poll_loop(self) -> None:
        port = self._port
        if not port:
            return

        # Wait up to 15s for CDP endpoint to come up
        cdp_ready = False
        for _ in range(30):
            if self._stop_event.is_set() or not self.is_running():
                return
            try:
                _local_get_json(port, "/json/version", timeout=1.5)
                cdp_ready = True
                break
            except Exception:
                time.sleep(0.5)

        if not cdp_ready:
            self.on_update(
                {
                    "login_state": "error",
                    "login_message": "浏览器调试端口未能启动，请关闭已打开的浏览器重试，或使用下方的 HAR 备用导入。",
                }
            )
            return

        # Poll every 2s until login succeeds or browser closes
        while not self._stop_event.is_set():
            if not self.is_running():
                self.on_update(
                    {
                        "login_state": "idle",
                        "login_message": "登录窗口已关闭，如需继续请重新点击「打开浏览器登录智学网」。",
                    }
                )
                return
            try:
                cookies = fetch_zhixue_cookies_via_cdp(port)
                if cookies:
                    ok, payload, msg = verify_and_build_auth_payload(cookies)
                    if ok and payload:
                        self._save_and_finish(payload, msg)
                        return
            except Exception:
                pass
            self._stop_event.wait(2.0)

    def stop(self, close_browser: bool = True) -> None:
        self._stop_event.set()
        with self._lock:
            proc = self._proc
            self._proc = None
            self._port = None
        if close_browser and proc is not None and proc.poll() is None:
            try:
                proc.terminate()
                proc.wait(timeout=3)
            except Exception:
                try:
                    proc.kill()
                except Exception:
                    pass
