#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""人工确认记忆库 · 建设公司作业口径

职责：
  1) 记录应用过程中的每一次操作（确认 / 改判 / 撤回），区分「我们的作业（安装公司）」
     与「别人的作业（清洗工程公司 / 电仪安装公司 / 土木工程公司等）」；
  2) 自动总结：从确认案例归纳「同类作业」判别短语规则，并汇总归属统计；
  3) build.py 判定时复用规则，同样的作业或同类作业不再需要重复人工确认。

存储：人工确认记忆库.json（工作目录，UTF-8）
  {updated_at, cases:[...], operations:[...], rules:[...], owner_stats:{...}, summary:"..."}

case:       {date, id, decision(confirm|exclude), jobName, jobContent, dept, unit, at}
operation:  {at, date, id, action(confirm|exclude|undo), owner, unit, jobName, jobContent, dept}
rule:       {pattern, decision, unit, kind(phrase), cases, examples, created_at}
"""
import datetime
import json
import os
import re
import threading

BASE = os.path.dirname(os.path.abspath(__file__))
MEMORY_FILE = os.path.join(BASE, "人工确认记忆库.json")
LOCK = threading.Lock()
MAX_CASES = 3000
MAX_OPERATIONS = 5000
MAX_RULES_PER_DECISION = 60
_CACHE = {"mtime": -1, "rules": []}

OUR_UNIT = "安装公司（我们的）"
OTHER_UNKNOWN_UNIT = "其他分公司（别人的）"


def owner_of(decision, unit=""):
    """把一次判定结论翻译成归属：我们的作业 / 别人的作业（具体到实施单位）。"""
    if decision == "confirm":
        return OUR_UNIT
    if decision == "exclude":
        return str(unit or "").strip() or OTHER_UNKNOWN_UNIT
    return "恢复自动判定"

CJK = re.compile(r"[\u4e00-\u9fa5]{2,}")

# 通用词：完全由这些词拼接而成的短语没有判别力，不归纳成规则
GENERIC_WORDS = [
    "日常检维修", "检维修", "预知维修", "隐患治理", "工程项目", "区域级作业", "公司级作业",
    "作业名称", "作业内容", "作业主要内容", "工作介质", "施工内容", "必要性", "现场隐患",
    "管理体系", "监督审核", "问题整改", "影响装置平稳运行", "平稳运行", "拆除前准备",
    "现场框架", "报废罐区", "管理体系监督审核", "隐患整治", "到期检定", "定期校验",
    "作业", "施工", "项目", "装置", "现场", "改造", "实施", "公司", "中心", "车间",
    "维护", "检查", "清理", "整改", "处理", "准备", "检修", "单元", "区域", "日常",
    "介质", "框架", "罐区", "实施项目", "现场整治", "检修前", "作业项目", "检维修项目",
    "影响装置", "装置平稳", "平稳运行", "运行", "常检维修", "检维修项", "日常检维修项",
    "拆除前准备", "前准备", "到期检", "期检定", "管理体系", "监督审核问题",
]

# 业务判别词：归纳出的规则短语必须包含至少一个业务词，避免「影响装置平稳运行」这类噪声
BUSINESS_WORDS = [
    # 计入安装公司作业
    "装剂", "卸剂", "装卸剂", "人孔", "催化剂装填", "卸催化剂", "装填", "卸料", "装料",
    "管线改造", "蒸汽线改造", "线改造", "管道改造", "管线更换", "管线更新", "改线",
    "流量计", "调节阀", "送检", "检定", "校验", "拆装", "焊接", "管道", "脚手架",
    "消漏", "盲板", "短节", "静设备", "塔器", "容器", "储罐", "换热器", "设备安装",
    # 其他分公司实施
    "接地", "静电", "静电仪", "防静电", "静电接地", "人体", "电气", "仪表", "电缆", "布线",
    "储罐清洗", "清罐", "清洗罐", "清理罐底", "进罐清渣", "清渣转运",
    "土建", "地面切割", "地面平整", "破碎", "管沟", "土方", "开挖", "回填", "混凝土",
    "浇筑", "基础", "围挡", "钢筋", "机泵", "压缩机", "风机", "机组", "动设备",
]


def _now():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def load():
    if not os.path.exists(MEMORY_FILE):
        return {"updated_at": _now(), "cases": [], "operations": [], "rules": [],
                "owner_stats": {}, "summary": ""}
    try:
        with open(MEMORY_FILE, encoding="utf-8") as f:
            d = json.load(f)
        d.setdefault("cases", [])
        d.setdefault("operations", [])
        d.setdefault("rules", [])
        d.setdefault("owner_stats", {})
        d.setdefault("summary", "")
        return d
    except Exception:
        return {"updated_at": _now(), "cases": [], "operations": [], "rules": [],
                "owner_stats": {}, "summary": ""}


def save(d):
    d["updated_at"] = _now()
    tmp = MEMORY_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=2)
    os.replace(tmp, MEMORY_FILE)


def _text_of(c):
    return (str(c.get("jobName") or "") + " " + str(c.get("jobContent") or "")).strip()


def _append_operation(d, case, action):
    """把一次应用操作追加进操作日志（只增不删，撤回也留痕），用于回溯「哪些是我们的、哪些是别人的」。"""
    case = dict(case or {})
    decision = str(case.get("decision") or "")
    if action in ("confirm", "exclude"):
        decision = action
    op = {
        "at": _now(),
        "date": str(case.get("date") or ""),
        "id": str(case.get("id") or ""),
        "action": action,
        "decision": decision if decision in ("confirm", "exclude") else "",
        "owner": owner_of(decision, case.get("unit")),
        "unit": str(case.get("unit") or ""),
        "jobName": str(case.get("jobName") or ""),
        "jobContent": str(case.get("jobContent") or ""),
        "dept": str(case.get("dept") or ""),
    }
    ops = d.setdefault("operations", [])
    ops.append(op)
    d["operations"] = ops[-MAX_OPERATIONS:]
    return op


def log_operation(case, action, do_summarize=False):
    """对外接口：单独记录一次操作（撤回时即使没有对应案例也留痕）。"""
    with LOCK:
        d = load()
        op = _append_operation(d, case, action)
        if do_summarize:
            summarize(d)
        save(d)
        return op


def _is_business(p):
    """短语必须含业务判别词，且只比该词长不超过 6 字（保留泛化能力、抑制噪声）。"""
    hits = [w for w in BUSINESS_WORDS if w in p]
    if not hits:
        return False
    best = max(hits, key=len)
    return len(p) - len(best) <= 6


def _phrases(text):
    """提取 2..8 字中文判别短语（只保留有业务判别力的，长词优先输出）。"""
    out = set()
    for seg in CJK.findall(text or ""):
        n = len(seg)
        for size in (8, 7, 6, 5, 4, 3, 2):
            if n < size:
                continue
            for i in range(0, n - size + 1):
                p = seg[i:i + size]
                if _is_business(p) and not _is_generic(p):
                    out.add(p)
    return out


def _is_generic(p):
    if p in GENERIC_WORDS:
        return True
    # 能否被通用词完全覆盖（贪心最长匹配）
    rest = p
    changed = True
    while rest and changed:
        changed = False
        for w in sorted(GENERIC_WORDS, key=len, reverse=True):
            if rest.startswith(w):
                rest = rest[len(w):]
                changed = True
                break
    return not rest


def summarize(d):
    """从 cases 自动总结规则：同一短语只出现在某一类结论中、且不在相反结论中出现。"""
    by = {"confirm": [], "exclude": []}
    for c in d["cases"]:
        if c.get("decision") in by:
            by[c["decision"]].append(c)
    neg_text = {
        "confirm": " ".join(_text_of(c) for c in by["exclude"]),
        "exclude": " ".join(_text_of(c) for c in by["confirm"]),
    }
    rules = []
    for dec, cases in by.items():
        if not cases:
            continue
        pos = {}
        for c in cases:
            for p in _phrases(_text_of(c)):
                if len(p) < 2 or _is_generic(p):
                    continue
                if p in neg_text[dec]:
                    continue
                pos.setdefault(p, []).append(c)
        cand = [(len(p), len(cs), p, cs) for p, cs in pos.items()]
        cand.sort(key=lambda x: (-x[0], -x[1], x[2]))
        used = []
        for L, n, p, cs in cand:
            if any(p in u for u in used):
                continue
            used.append(p)
            rules.append({
                "pattern": p,
                "decision": dec,
                "unit": (cs[0].get("unit") or ""),
                "kind": "phrase",
                "cases": n,
                "examples": [str(c.get("jobName") or "")[:60] for c in cs[:3]],
                "created_at": _now(),
            })
            if len(used) >= MAX_RULES_PER_DECISION:
                break
    d["rules"] = rules
    # 归属统计：我们的作业（安装公司） / 别人的作业（按实施单位拆分）
    others = {}
    for c in by["exclude"]:
        u = str(c.get("unit") or "").strip() or OTHER_UNKNOWN_UNIT
        others[u] = others.get(u, 0) + 1
    d["owner_stats"] = {
        "our": len(by["confirm"]),
        "other": len(by["exclude"]),
        "by_unit": others,
        "operations": len(d.get("operations") or []),
    }
    detail = "、".join("%s %d 条" % (k, v) for k, v in sorted(others.items(), key=lambda x: -x[1]))
    d["summary"] = ("共记录 %d 次操作 / %d 条确认案例：我们的作业（计入安装公司作业）%d 条，别人的作业 %d 条（%s）；"
                    "自动归纳同类作业判别规则 %d 条，build.py 判定「待确认」作业时复用，同类作业不再重复人工确认。最后总结：%s"
                    % (len(d.get("operations") or []), len(d["cases"]), len(by["confirm"]),
                       len(by["exclude"]), detail or "无", len(rules), _now()))
    return d


def add_case(case, do_summarize=True):
    """追加/更新一条人工确认案例（同 date+id 覆盖旧结论），并自动总结。"""
    with LOCK:
        d = load()
        key = (str(case.get("date") or ""), str(case.get("id") or ""))
        cases = [c for c in d["cases"]
                 if (str(c.get("date") or ""), str(c.get("id") or "")) != key]
        case = dict(case)
        case.setdefault("at", _now())
        case.setdefault("decision", "confirm")
        cases.append(case)
        d["cases"] = cases[-MAX_CASES:]
        _append_operation(d, case, str(case.get("decision")))
        if do_summarize:
            summarize(d)
        save(d)
        return d


def remove_case(date_str, rid, do_summarize=True, op_case=None):
    """撤回：删除该条案例并重新总结（撤回后规则立即失效），操作日志仍保留撤回痕迹。"""
    with LOCK:
        d = load()
        before = len(d["cases"])
        gone = [c for c in d["cases"]
                if str(c.get("date") or "") == str(date_str) and str(c.get("id") or "") == str(rid)]
        d["cases"] = [c for c in d["cases"]
                      if not (str(c.get("date") or "") == str(date_str) and str(c.get("id") or "") == str(rid))]
        base = dict(op_case or (gone[0] if gone else {"date": date_str, "id": rid}))
        base["date"], base["id"] = str(date_str), str(rid)
        _append_operation(d, base, "undo")
        if do_summarize:
            summarize(d)
        save(d)
        return before - len(d["cases"])


def ingest_review_file(path):
    """导入看板导出的 人工确认_YYYYMMDD.json（含 decisions 与可选 cases）。"""
    if not path or not os.path.exists(path):
        return 0
    try:
        with open(path, encoding="utf-8") as f:
            obj = json.load(f)
    except Exception:
        return 0
    date_str = str(obj.get("date") or "")
    cases = obj.get("cases") if isinstance(obj.get("cases"), list) else []
    if not cases:
        return 0
    n = 0
    for c in cases:
        c = dict(c)
        c.setdefault("date", date_str)
        if c.get("decision") in ("confirm", "exclude") and c.get("id"):
            add_case(c, do_summarize=False)
            n += 1
    if n:
        with LOCK:
            d = load()
            summarize(d)
            save(d)
    return n


def match_rule(text):
    """返回命中的记忆规则（长短语优先），未命中返回 None。按文件 mtime 缓存规则列表。"""
    try:
        mt = os.path.getmtime(MEMORY_FILE) if os.path.exists(MEMORY_FILE) else -1
        if mt != _CACHE["mtime"]:
            d = load()
            _CACHE["rules"] = sorted(d.get("rules") or [],
                                    key=lambda r: -len(str(r.get("pattern") or "")))
            _CACHE["mtime"] = mt
        for r in _CACHE["rules"]:
            p = str(r.get("pattern") or "")
            if p and p in (text or ""):
                return r
    except Exception:
        return None
    return None


def status():
    d = load()
    stats = d.get("owner_stats") or {}
    return {"cases": len(d.get("cases") or []), "rules": len(d.get("rules") or []),
            "operations": len(d.get("operations") or []),
            "owner_stats": {"our": stats.get("our", 0), "other": stats.get("other", 0),
                            "by_unit": stats.get("by_unit", {})},
            "summary": d.get("summary", ""), "updated_at": d.get("updated_at", "")}


if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1 and sys.argv[1] == "--summary":
        print(json.dumps(status(), ensure_ascii=False, indent=2))
    else:
        with LOCK:
            d = load()
            summarize(d)
            save(d)
        print(json.dumps(status(), ensure_ascii=False, indent=2))
