# -*- coding: utf-8 -*-
"""从安全风险智能化管控平台拉取指定日期的真实数据：
- 综合查询全量：POST /api/jobTicket/basePage（电子票 + 非电子票，翻完所有分页）
- 平台「导出」按钮同源接口：POST /api/JobTicket/BasePageExport（真实 xlsx）
仅调用平台真实接口，不构造任何示例数据。
"""
import datetime
import json
import os
import shutil
import subprocess

BASE = os.path.dirname(os.path.abspath(__file__))
API_BASE = os.environ.get("PLATFORM_API_BASE", "http://10.112.207.125:8001")
ORG_ID = 1300000000101


class PlatformError(Exception):
    def __init__(self, msg, need_login=False):
        super().__init__(msg)
        self.need_login = need_login


def get_token(token_override=None):
    # 会话 token 优先（用户名密码登录所得）
    if token_override:
        return token_override
    for p in (os.environ.get("WB_TOKEN"), os.path.join(BASE, ".token"), "/tmp/tok.txt"):
        if p and os.path.exists(p):
            try:
                t = open(p, encoding="utf-8").read().strip()
            except OSError:
                t = ""
            if t:
                return t
    raise PlatformError("未找到平台登录令牌，请先在页面用账号密码登录", need_login=True)


def _post(path, payload, token, accept="application/json", raw=False, timeout=120):
    """用系统 curl 调平台（本机 Python urllib 会被平台网关 503 拦截，curl 正常）。"""
    curl = shutil.which("curl")
    if not curl:
        raise PlatformError("本机未找到 curl，无法调用平台接口")
    args = [curl, "-sS", "--max-time", str(int(timeout)), "-X", "POST", API_BASE + path,
            "-H", "Authorization: Bearer " + token,
            "-H", "Content-Type: application/json-patch+json",
            "-H", "Accept: " + accept,
            "-w", "\n%{http_code}"]
    if raw:
        args += ["-d", json.dumps(payload), "-o", "-"]
    else:
        args += ["-d", json.dumps(payload)]
    r = subprocess.run(args, capture_output=True, timeout=timeout + 15)
    if r.returncode != 0:
        raise PlatformError("无法连接平台接口（%s）：%s"
                            % (path, (r.stderr or b"").decode("utf-8", "replace").strip()[:160]))
    if raw:
        out = r.stdout
        if out.endswith(b"\n200"):
            out = out[:-4]
        elif out.endswith(b"\n"):
            out = out[:-1]
        if out[-3:] in (b"401", b"403"):
            raise PlatformError("平台登录态失效（HTTP %s），需人工登录一次" % out[-3:].decode(),
                                need_login=True)
        if not out.startswith(b"PK"):
            raise PlatformError("平台导出接口未返回 Excel 文件")
        return out
    text = r.stdout.decode("utf-8", "replace")
    body, _, http_code = text.rpartition("\n")
    if http_code in ("401", "403"):
        raise PlatformError("平台登录态失效（HTTP %s），需人工登录一次" % http_code, need_login=True)
    if http_code != "200":
        raise PlatformError("平台接口返回 HTTP %s：%s" % (http_code or "无响应", path))
    try:
        d = json.loads(body)
    except Exception:
        raise PlatformError("平台返回非 JSON 内容：%s" % path)
    code = d.get("code")
    if code not in (200, 0, "200", "0", None):
        msg = d.get("message") or str(d)[:160]
        raise PlatformError("平台接口返回错误（%s）：%s" % (code, msg),
                            need_login=code in (401, 403, "401", "403"))
    return d


def _query(token, date_str, elec):
    payload = {"orgId": ORG_ID, "jobStartDate": date_str, "jobEndDate": date_str,
               "isElectronicTicket": elec, "page": 1, "pageSize": 100, "total": 0}
    d = _post("/api/jobTicket/basePage", payload, token)
    r = d.get("result") or {}
    items = list(r.get("items") or [])
    total = int(r.get("total") or len(items))
    pages = int(r.get("totalPages") or 1)
    page = 1
    while page < pages and page < 50:
        page += 1
        payload["page"] = page
        d2 = _post("/api/jobTicket/basePage", payload, token)
        r2 = d2.get("result") or {}
        items.extend(r2.get("items") or [])
    return {"query_time": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "date": date_str, "isElectronicTicket": elec, "pageSize": 100,
            "total": total, "totalPages": pages, "items": items, "raw": d}


def _export(token, date_str, elec, out_path):
    payload = {"orgId": ORG_ID, "jobStartDate": date_str, "jobEndDate": date_str,
               "isElectronicTicket": elec, "page": 1, "pageSize": 100, "total": 0}
    body = _post("/api/JobTicket/BasePageExport", payload, token,
                 accept="*/*", raw=True, timeout=180)
    if not body or body[:2] != b"PK":
        raise PlatformError("平台导出接口未返回 Excel 文件")
    with open(out_path, "wb") as f:
        f.write(body)
    return out_path


def fetch_date(date_str, token=None):
    """调取指定日期全部作业（电子票 + 非电子票）并保存综合查询 JSON 与真实导出 xlsx。
    token: 可选，来自当前登录会话；不传则回退到 .token 文件。"""
    token = get_token(token)
    grp = {}
    for elec, key in ((True, "electronic"), (False, "paper")):
        grp[key] = _query(token, date_str, elec)
    fdate = date_str.replace("-", "")
    q_path = os.path.join(BASE, "查询全量_%s.json" % fdate)
    data = {"date": date_str,
            "fetched_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "electronic": grp["electronic"], "paper": grp["paper"]}
    with open(q_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    exports, export_errors = [], []
    for elec, key, name in ((True, "electronic", "平台导出_电子票_%s.xlsx" % fdate),
                            (False, "paper", "平台导出_非电子票_%s.xlsx" % fdate)):
        p = os.path.join(BASE, name)
        try:
            _export(token, date_str, elec, p)
            exports.append(p)
        except PlatformError as e:
            export_errors.append("%s：%s" % (key, e))
    return {
        "date": date_str, "query_json": q_path, "exports": exports,
        "export_errors": export_errors,
        "electronic": len(grp["electronic"]["items"]),
        "paper": len(grp["paper"]["items"]),
        "electronic_total": grp["electronic"]["total"],
        "paper_total": grp["paper"]["total"],
    }
