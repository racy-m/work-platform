#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""建设公司作业看板 · 本地服务（仅标准库）

功能：
  GET  /                     静态看板（index.html）
  GET  /api/health           服务状态 + 已有数据的日期列表
  GET  /api/data?date=...    读取已生成的 data_YYYYMMDD.json
  POST /api/fetch {date}     调取平台该日期全部作业（电子票 + 非电子票 + 真实导出）并生成汇总数据/看板/Excel
  POST /api/export {date,module,review}
                             生成并下载模板 Excel：
                               module=construction -> 建设公司作业点汇总（日间）YYYY.MM.DD.xlsx
                               module=install      -> 安装公司作业点汇总（日间）YYYY.MM.DD.xlsx
                               module=other        -> 炼油区其他分公司作业点汇总（日间）YYYY.MM.DD.xlsx
  POST /api/review {date,id,decision,jobName,jobContent,dept,unit}
                             记录一次「是否计入安装公司作业」的人工确认 / 改判 / 撤回，
                             写入人工确认记忆库并自动总结同类作业规则（decision=undo 表示撤回）
  GET  /api/memory           记忆库摘要（案例数 / 规则数 / 总结）
  GET  /api/session          当前登录会话状态（账号 / 是否已登录）
  POST /api/login {account,password} 用石化平台账号密码登录（SM2 加密，返回会话 token，不落明文密码）
  POST /api/logout           退出登录（清除会话 token）
  GET  /api/share            读取团队共享数据（花名册/派工/记忆）
  POST /api/share {data}     写入团队共享数据（可用 SHARED_DATA_DIR 指向网盘同步目录）

用法：python server.py [--port 8765]
"""
import argparse
import datetime
import json
import mimetypes
import os
import re
import subprocess
import sys
import tempfile
import threading
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

BASE = os.path.dirname(os.path.abspath(__file__))
if BASE not in sys.path:
    sys.path.insert(0, BASE)
import build as B  # noqa: E402
import fetch_platform as FP  # noqa: E402
import learn_review as LR  # noqa: E402
import auth as AUTH  # noqa: E402  用户名密码登录（SM2）

LOCK = threading.Lock()
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
DATA_RE = re.compile(r"^data_(\d{4})(\d{2})(\d{2})\.json$")

# ===== 登录会话：token 只存内存 + 本地会话文件（不存明文密码）=====
SESSION_FILE = os.path.join(BASE, ".session.json")   # {account, accessToken, loginAt}；密码绝不落盘
SHARE_FILE = os.path.join(BASE, "共享数据.json")     # 团队共享数据层（花名册/派工/记忆），可放网盘同步目录
_token_cache = {"token": "", "account": ""}


def _load_session():
    try:
        if os.path.exists(SESSION_FILE):
            d = json.load(open(SESSION_FILE, encoding="utf-8"))
            _token_cache["token"] = str(d.get("accessToken") or "")
            _token_cache["account"] = str(d.get("account") or "")
    except Exception:
        pass


def _save_session(account, token):
    _token_cache["account"] = account
    _token_cache["token"] = token
    with open(SESSION_FILE, "w", encoding="utf-8") as f:
        json.dump({"account": account, "accessToken": token,
                   "loginAt": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")},
                  f, ensure_ascii=False, indent=2)


def _current_token():
    return _token_cache.get("token") or ""


def _share_dir():
    """团队共享目录：优先环境变量 SHARED_DATA_DIR，其次 config.json 的 shared_data_dir。
    指向网盘同步目录即可让多台电脑共享同一份花名册/派工/记忆。"""
    env = os.environ.get("SHARED_DATA_DIR", "")
    if env:
        return env
    try:
        cfg = json.load(open(os.path.join(BASE, "config.json"), encoding="utf-8"))
        d = str(cfg.get("shared_data_dir") or "").strip()
        if d and os.path.isdir(d):
            return d
    except Exception:
        pass
    return ""


def _share_path():
    d = _share_dir()
    return os.path.join(d, "共享数据.json") if d else SHARE_FILE


_load_session()


def data_path(date_str):
    return os.path.join(BASE, "data_%s.json" % date_str.replace("-", ""))


def available_dates():
    out = []
    for fn in os.listdir(BASE):
        m = DATA_RE.match(fn)
        if m:
            out.append("%s-%s-%s" % m.groups())
    return sorted(out)


def run_build(date_str, input_paths, query_path):
    cmd = [sys.executable, os.path.join(BASE, "build.py"), "--date", date_str]
    if input_paths:
        cmd += ["--input", ",".join(input_paths)]
    if query_path:
        cmd += ["--query-json", query_path]
    r = subprocess.run(cmd, cwd=BASE, capture_output=True, text=True,
                       encoding="utf-8", errors="replace", timeout=300)
    if r.returncode != 0:
        raise RuntimeError((r.stderr or r.stdout or "构建失败").strip()[-800:])
    with open(data_path(date_str), encoding="utf-8") as f:
        return json.load(f)


class Handler(BaseHTTPRequestHandler):
    server_version = "WorkPlatformBoard/1.0"

    def log_message(self, fmt, *args):
        sys.stderr.write("[server] " + (fmt % args) + "\n")

    # ---------- helpers ----------
    def _cors(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Private-Network", "true")
        self.send_header("Access-Control-Expose-Headers", "Content-Disposition")

    def _send_json(self, obj, status=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self._cors()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _read_json(self):
        try:
            n = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            n = 0
        raw = self.rfile.read(n) if n > 0 else b"{}"
        try:
            return json.loads(raw.decode("utf-8"))
        except Exception:
            return {}

    def _send_file(self, path):
        if not os.path.isfile(path):
            self._send_json({"ok": False, "error": "文件不存在"}, 404)
            return
        ctype = mimetypes.guess_type(path)[0] or "application/octet-stream"
        if path.endswith(".html"):
            ctype = "text/html; charset=utf-8"
        elif path.endswith(".json"):
            ctype = "application/json; charset=utf-8"
        with open(path, "rb") as f:
            body = f.read()
        self.send_response(200)
        self._cors()
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    # ---------- verbs ----------
    def do_OPTIONS(self):
        self.send_response(204)
        self._cors()
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_GET(self):
        u = urllib.parse.urlparse(self.path)
        qs = urllib.parse.parse_qs(u.query)
        try:
            if u.path == "/api/health":
                self._send_json({"ok": True, "dates": available_dates(),
                                 "token": os.path.exists(os.path.join(BASE, ".token")),
                                 "port": self.server.server_port})
                return
            if u.path == "/api/memory":
                self._send_json({"ok": True, "memory": LR.status()})
                return
            if u.path == "/api/session":
                self._send_json({"ok": True, "loggedIn": bool(_current_token()),
                                 "account": _token_cache.get("account", ""),
                                 "apiBase": FP.API_BASE})
                return
            if u.path == "/api/share":
                # 团队共享数据层：花名册/派工/记忆。文件可在网盘同步目录实现多电脑共享。
                path = _share_path()
                if os.path.exists(path):
                    try:
                        d = json.load(open(path, encoding="utf-8"))
                    except Exception:
                        d = {}
                else:
                    d = {}
                self._send_json({"ok": True, "shared": bool(_share_dir()), "path": path, "data": d})
                return
            if u.path == "/api/data":
                date_str = (qs.get("date") or [""])[0]
                if not DATE_RE.match(date_str):
                    self._send_json({"ok": False, "error": "日期格式应为 YYYY-MM-DD"}, 400)
                    return
                p = data_path(date_str)
                if not os.path.exists(p):
                    self._send_json({"ok": False, "error": "该日期尚未调取"}, 404)
                    return
                with open(p, encoding="utf-8") as f:
                    d = json.load(f)
                self._send_json({"ok": True, "data": d})
                return
            if u.path.startswith("/api/"):
                self._send_json({"ok": False, "error": "未知接口"}, 404)
                return
            rel = urllib.parse.unquote(u.path.lstrip("/")) or "index.html"
            target = os.path.realpath(os.path.join(BASE, rel))
            root = os.path.realpath(BASE)
            if not (target == root or target.startswith(root + os.sep)):
                self._send_json({"ok": False, "error": "禁止访问"}, 403)
                return
            self._send_file(target)
        except Exception as e:  # noqa: BLE001
            self._send_json({"ok": False, "error": "服务异常：%s" % e}, 500)

    def do_POST(self):
        u = urllib.parse.urlparse(self.path)
        try:
            if u.path == "/api/login":
                body = self._read_json()
                account = str(body.get("account") or "").strip()
                password = str(body.get("password") or "")
                try:
                    res = AUTH.login(account, password)  # 明文密码只在内存用一次
                except AUTH.LoginError as e:
                    self._send_json({"ok": False, "error": str(e), "need_captcha": e.need_captcha}, 401)
                    return
                _save_session(account, res["accessToken"])
                self._send_json({"ok": True, "account": account,
                                 "loginAt": datetime.datetime.now().strftime("%Y-%m-%d %H:%M")})
                return

            if u.path == "/api/logout":
                _token_cache["token"] = ""
                _token_cache["account"] = ""
                try:
                    os.remove(SESSION_FILE)
                except OSError:
                    pass
                self._send_json({"ok": True})
                return

            if u.path == "/api/share":
                # 写入共享数据层（整体覆盖，带时间戳）；前端提交花名册/派工/记忆
                body = self._read_json()
                data = body.get("data") if isinstance(body.get("data"), dict) else {}
                path = _share_path()
                with LOCK:
                    data["_updatedAt"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    with open(path, "w", encoding="utf-8") as f:
                        json.dump(data, f, ensure_ascii=False, indent=2)
                self._send_json({"ok": True, "path": path})
                return

            if u.path == "/api/fetch":
                body = self._read_json()
                date_str = str(body.get("date") or "")
                if not DATE_RE.match(date_str):
                    self._send_json({"ok": False, "error": "日期格式应为 YYYY-MM-DD"}, 400)
                    return
                token = str(body.get("token") or "") or _current_token()
                with LOCK:
                    fetched = FP.fetch_date(date_str, token=token or None)
                    data = run_build(date_str, fetched["exports"], fetched["query_json"])
                m = data.get("meta") or {}
                self._send_json({"ok": True, "data": data, "fetch": {
                    "electronic": fetched["electronic"], "paper": fetched["paper"],
                    "export_errors": fetched["export_errors"],
                    "construction_count": m.get("construction_count"),
                    "install_count": m.get("install_count"),
                }})
                return

            if u.path == "/api/export":
                body = self._read_json()
                date_str = str(body.get("date") or "")
                module = str(body.get("module") or "construction")
                review = body.get("review") if isinstance(body.get("review"), dict) else {}
                fills = body.get("fills") if isinstance(body.get("fills"), dict) else {}
                if not DATE_RE.match(date_str):
                    self._send_json({"ok": False, "error": "日期格式应为 YYYY-MM-DD"}, 400)
                    return
                if module not in ("construction", "install", "other"):
                    self._send_json({"ok": False, "error": "module 仅支持 construction / install / other"}, 400)
                    return
                p = data_path(date_str)
                if not os.path.exists(p):
                    self._send_json({"ok": False, "error": "该日期尚未调取，请先调取当日作业"}, 404)
                    return
                with open(p, encoding="utf-8") as f:
                    data = json.load(f)
                review = {str(k): v for k, v in review.items() if v in ("confirm", "exclude")}
                # 看板本机派工填报的人数/名单注入记录，Excel 按名单统计写入
                B.apply_fills(data, fills)
                modules = B.modules_with_review(data, review)
                dot = date_str.replace("-", ".")
                if module == "construction":
                    filename = "建设公司作业点汇总（日间）%s.xlsx" % dot
                elif module == "install":
                    filename = "安装公司作业点汇总（日间）%s.xlsx" % dot
                else:
                    filename = "炼油区其他分公司作业点汇总（日间）%s.xlsx" % dot
                fd, tmp = tempfile.mkstemp(prefix="wb_export_", suffix=".xlsx")
                os.close(fd)
                try:
                    with LOCK:
                        if module == "construction":
                            B.make_excel(tmp, date_str, modules)
                        elif module == "install":
                            B.make_install_excel(tmp, date_str, modules)
                        else:
                            B.make_other_excel(tmp, date_str, modules)
                    with open(tmp, "rb") as f:
                        blob = f.read()
                finally:
                    try:
                        os.remove(tmp)
                    except OSError:
                        pass
                self.send_response(200)
                self._cors()
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition",
                                 "attachment; filename=\"export.xlsx\"; filename*=UTF-8''%s"
                                 % urllib.parse.quote(filename))
                self.send_header("Content-Length", str(len(blob)))
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                self.wfile.write(blob)
                return

            if u.path == "/api/review":
                body = self._read_json()
                date_str = str(body.get("date") or "")
                rid = str(body.get("id") or "")
                decision = str(body.get("decision") or "")
                if not DATE_RE.match(date_str) or not rid:
                    self._send_json({"ok": False, "error": "date / id 不能为空"}, 400)
                    return
                if decision == "undo":
                    removed = LR.remove_case(date_str, rid, op_case={
                        "date": date_str, "id": rid,
                        "jobName": str(body.get("jobName") or ""),
                        "jobContent": str(body.get("jobContent") or ""),
                        "dept": str(body.get("dept") or ""),
                        "unit": str(body.get("unit") or ""),
                    })
                    self._send_json({"ok": True, "removed": removed, "memory": LR.status()})
                    return
                if decision not in ("confirm", "exclude"):
                    self._send_json({"ok": False, "error": "decision 仅支持 confirm / exclude / undo"}, 400)
                    return
                before = LR.status().get("rules", 0)
                LR.add_case({
                    "date": date_str, "id": rid, "decision": decision,
                    "jobName": str(body.get("jobName") or ""),
                    "jobContent": str(body.get("jobContent") or ""),
                    "dept": str(body.get("dept") or ""),
                    "unit": str(body.get("unit") or ""),
                    "at": str(body.get("at") or ""),
                })
                mem = LR.status()
                self._send_json({"ok": True, "memory": mem, "new_rules": mem.get("rules", 0) - before})
                return

            self._send_json({"ok": False, "error": "未知接口"}, 404)
        except FP.PlatformError as e:
            self._send_json({"ok": False, "error": str(e), "need_login": bool(getattr(e, "need_login", False))}, 502)
        except Exception as e:  # noqa: BLE001
            self._send_json({"ok": False, "error": "处理失败：%s" % e}, 500)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=8765, help="监听端口（默认 8765）")
    ap.add_argument("--host", default="127.0.0.1")
    args = ap.parse_args()
    httpd = ThreadingHTTPServer((args.host, args.port), Handler)
    print("看板服务已启动：http://%s:%d/index.html" % (args.host, args.port), flush=True)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
