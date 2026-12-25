# -*- coding: utf-8 -*-
"""
消费与宏观数据看板 — 本地后端服务 (server.py)
纯 Python 标准库（零第三方依赖），支持：
- 托管前端静态页面（web/）
- GET  /api/dashboard/latest  返回最新看板全量快照 JSON（带 ETag / 304 + Gzip）
- GET  /api/settings          读取持久化阈值设置（data/settings.json）
- PUT  /api/settings          保存阈值设置（校验 0–10 范围 + version 递增）
- POST /api/refresh           后台触发一次全量免费数据源采集 + Excel 合并
- GET  /api/refresh/status    查询采集任务运行状态与最近一次采集日志
"""
import argparse
import datetime
import gzip
import hashlib
import json
import mimetypes
import os
import sys
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
WEB_DIR = os.path.join(BASE_DIR, "web")
DATA_DIR = os.path.join(BASE_DIR, "data")
SNAPSHOT_PATH = os.path.join(DATA_DIR, "dashboard_data.json")
BASELINE_PATH = os.path.join(DATA_DIR, "baseline_snapshot.json")
SETTINGS_PATH = os.path.join(DATA_DIR, "settings.json")
LOG_PATH = os.path.join(DATA_DIR, "last_fetch_log.json")

DEFAULT_SETTINGS = {"dividendThreshold": 3.0, "alertPct": 5.0, "version": 1, "updatedAt": ""}

settings_lock = threading.Lock()
refresh_lock = threading.Lock()
refresh_state = {
    "running": False,
    "lastStartedAt": None,
    "lastFinishedAt": None,
    "lastError": None,
    "lastSummary": None,
}


def load_settings():
    with settings_lock:
        if os.path.exists(SETTINGS_PATH):
            try:
                with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
                    obj = json.load(f)
                if isinstance(obj, dict) and isinstance(obj.get("dividendThreshold"), (int, float)):
                    return obj
            except Exception:
                pass
        return dict(DEFAULT_SETTINGS)


def save_settings(payload):
    with settings_lock:
        cur = {}
        if os.path.exists(SETTINGS_PATH):
            try:
                with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
                    cur = json.load(f)
            except Exception:
                cur = {}
        th = payload.get("dividendThreshold")
        if not isinstance(th, (int, float)) or isinstance(th, bool) or th < 0 or th > 10:
            raise ValueError("股息利差阈值需为 0–10 之间的有效数字")
        nxt = {
            "dividendThreshold": round(float(th), 4),
            "alertPct": float(payload.get("alertPct", cur.get("alertPct", 5.0))),
            "version": int(cur.get("version", 0)) + 1,
            "updatedAt": datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).isoformat(timespec="seconds"),
        }
        os.makedirs(DATA_DIR, exist_ok=True)
        tmp = SETTINGS_PATH + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(nxt, f, ensure_ascii=False, indent=2)
        os.replace(tmp, SETTINGS_PATH)
        return nxt


def run_refresh_worker():
    import fetch_data
    try:
        summary = fetch_data.run_fetch()
        with refresh_lock:
            refresh_state["running"] = False
            refresh_state["lastFinishedAt"] = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).isoformat(timespec="seconds")
            refresh_state["lastError"] = None
            refresh_state["lastSummary"] = summary
    except Exception as exc:
        with refresh_lock:
            refresh_state["running"] = False
            refresh_state["lastFinishedAt"] = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).isoformat(timespec="seconds")
            refresh_state["lastError"] = str(exc)


class DashboardHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt, *args):
        ts = datetime.datetime.now().strftime("%H:%M:%S")
        print(f"[{ts}] {self.address_string()} {fmt % args}")

    def send_json(self, obj, status=200, extra_headers=None):
        raw = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_bytes(raw, "application/json; charset=utf-8", status=status, extra_headers=extra_headers)

    def send_bytes(self, raw, content_type, status=200, extra_headers=None):
        use_gzip = "gzip" in (self.headers.get("Accept-Encoding") or "").lower() and len(raw) > 1024
        body = gzip.compress(raw, compresslevel=5) if use_gzip else raw
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-cache")
        if use_gzip:
            self.send_header("Content-Encoding", "gzip")
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path

        if path == "/api/dashboard/latest":
            target = SNAPSHOT_PATH if os.path.exists(SNAPSHOT_PATH) else BASELINE_PATH
            if not os.path.exists(target):
                self.send_json({"error": "数据快照不存在，请先运行采集"}, status=404)
                return
            with open(target, "rb") as f:
                raw = f.read()
            etag = 'W/"' + hashlib.sha256(raw).hexdigest()[:24] + '"'
            if self.headers.get("If-None-Match") == etag:
                self.send_response(304)
                self.send_header("ETag", etag)
                self.send_header("Content-Length", "0")
                self.end_headers()
                return
            self.send_bytes(raw, "application/json; charset=utf-8", status=200, extra_headers={"ETag": etag})
            return

        if path == "/api/settings":
            self.send_json(load_settings())
            return

        if path == "/api/refresh/status":
            with refresh_lock:
                st = dict(refresh_state)
            if st["lastSummary"] is None and os.path.exists(LOG_PATH):
                try:
                    with open(LOG_PATH, "r", encoding="utf-8") as f:
                        st["lastSummary"] = json.load(f)
                except Exception:
                    pass
            self.send_json(st)
            return

        # Static files under web/
        rel = "index.html" if path in ("/", "") else path.lstrip("/")
        safe_path = os.path.normpath(os.path.join(WEB_DIR, rel))
        if not safe_path.startswith(os.path.normpath(WEB_DIR)) or not os.path.isfile(safe_path):
            self.send_json({"error": "Not found"}, status=404)
            return
        ctype, _ = mimetypes.guess_type(safe_path)
        if not ctype:
            ctype = "application/octet-stream"
        if ctype.startswith("text/") or ctype in ("application/javascript", "application/json"):
            ctype += "; charset=utf-8"
        with open(safe_path, "rb") as f:
            raw = f.read()
        cache = "public, max-age=86400" if rel == "echarts.min.js" else "no-cache"
        self.send_bytes(raw, ctype, status=200, extra_headers={"Cache-Control": cache})

    def do_PUT(self):
        path = urlparse(self.path).path
        if path != "/api/settings":
            self.send_json({"error": "Not found"}, status=404)
            return
        try:
            length = int(self.headers.get("Content-Length") or "0")
            body = self.rfile.read(min(length, 65536)).decode("utf-8")
            payload = json.loads(body or "{}")
            saved = save_settings(payload)
            self.send_json(saved, status=200)
        except ValueError as ve:
            self.send_json({"error": str(ve)}, status=400)
        except Exception as exc:
            self.send_json({"error": f"保存失败: {exc}"}, status=500)

    def do_POST(self):
        path = urlparse(self.path).path
        if path == "/api/refresh":
            with refresh_lock:
                if refresh_state["running"]:
                    self.send_json({"started": False, "running": True, "message": "已有采集任务正在执行"}, status=202)
                    return
                refresh_state["running"] = True
                refresh_state["lastStartedAt"] = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).isoformat(timespec="seconds")
                refresh_state["lastError"] = None
            t = threading.Thread(target=run_refresh_worker, daemon=True)
            t.start()
            self.send_json({"started": True, "running": True}, status=202)
            return
        self.send_json({"error": "Not found"}, status=404)


def main():
    parser = argparse.ArgumentParser(description="消费与宏观数据看板本地服务")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--open", action="store_true", help="启动后自动打开浏览器")
    parser.add_argument("--fetch-on-start", action="store_true", help="启动前先拉取一次最新数据")
    args = parser.parse_args()

    if args.fetch_on_start or not os.path.exists(SNAPSHOT_PATH):
        print("正在首次采集最新数据并合并手工底稿...")
        import fetch_data
        fetch_data.run_fetch()

    server = ThreadingHTTPServer((args.host, args.port), DashboardHandler)
    url = f"http://{args.host}:{args.port}/"
    print("=" * 60)
    print(f"消费与宏观数据看板已启动：{url}")
    print(f"手工底稿路径：{os.path.join(BASE_DIR, 'manual_data.xlsx')}")
    print("按 Ctrl+C 可停止服务")
    print("=" * 60)
    if args.open:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n服务已停止。")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
