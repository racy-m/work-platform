#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
建设公司作业调阅与部署平台 · 每日生成脚本

用途：把平台「综合查询」真实导出的 xlsx，转换成
  1) data_YYYYMMDD.json     结构化数据（含建设公司判定 / 安装专业判定 / 标红依据）
  2) 建设公司作业点汇总（日间）YYYY.MM.DD.xlsx  按用户模板的汇总表（三模块）
  3) index.html             刷新后的工作台（由 index.template.html 注入）

规则集中在本文件，是唯一口径来源。每日自动化只需：
  真实查询导出 xlsx -> python build.py --date YYYY-MM-DD --input <导出文件.xlsx>

用法：
  python build.py --date 2026-12-19 --input 原始导出_1219.xlsx
  python build.py                       # 默认：次日日期 + 目录内最新的 原始导出*.xlsx
"""
import argparse
import datetime
import glob
import json
import os
import re
import sys
from copy import copy

import openpyxl
from openpyxl.styles import Font, PatternFill

BASE = os.path.dirname(os.path.abspath(__file__))
if BASE not in sys.path:
    sys.path.insert(0, BASE)
import learn_review as L  # 人工确认记忆库：同类作业自动复用，不再重复人工确认

# ===================== 可配置口径 =====================
# 作业单位严格等于「建设公司」（用户明确指定，不加入其它单位或全称）
CONSTRUCTION_COMPANIES = ["建设公司"]
COMPANY_DISPLAY = "建设公司"

# 安装公司负责的四个运行部（用户指定，按此顺序）
FOUR_DEPTS = ["炼油一部", "炼油二部", "炼油三部", "油品调合中心"]

# 静设备安装专业常识分类
# 用户 2026-12-18 调整：剔除动设备、电气、仪表类，只保留静设备本体及安装动作
STATIC_EQUIP_WORDS = [
    "静设备", "塔器", "塔盘", "塔内件", "容器", "储罐", "换热器", "冷换",
    "反应器", "分离器", "过滤器", "空冷器", "加热炉", "炉管", "锅炉", "储槽",
    "球罐", "气柜", "罐体", "设备安装", "设备拆除", "设备检修", "设备更换",
    "设备吊装", "设备就位",
]

# 动设备上的管线/短节/盲板拆装：用户明确全部保留为安装专业
KEEP_INSTALL_WORDS = ["管线拆装", "短节拆装", "盲板拆装"]
KEEP_INSTALL_RE = re.compile(
    r"(?:管线|短节|盲板)[^。；;，,\n、]{0,6}(?:拆装|拆除|拆卸|加装|加|拆|更换)"
    r"|(?:拆装|拆除|拆卸|加装|加|拆|更换)(?:[、和及]?(?:拆|加|装)){0,2}[^。；;，,\n、]{0,8}(?:管线|短节|盲板)")

# 脚手架：用户 2026-12-18 明确按安装专业统计，不计入土建
SCAFFOLD_WORDS = ["脚手架"]

# 消漏：用户 2026-12-18 明确「作业内容中包含消漏的，都统计到安装公司作业中」
LEAK_WORDS = ["消漏", "消除漏点"]

# ===== 其他专业单位实施（明确不计入安装公司作业，用户 2026-12-18/19 指定） =====
WASH_UNIT = "清洗工程公司"
ELEC_UNIT = "电仪安装公司"
CIVIL_UNIT = "土木工程公司"

# 用户 2026-12-19 新增：装剂、卸剂、人孔打开等作业由安装公司实施，计入「安装公司作业」
CATALYST_WORDS = [
    "装剂", "卸剂", "装卸剂", "装填剂", "催化剂装填", "卸催化剂", "装催化剂",
    "人孔打开", "人孔拆装", "打开人孔", "人孔", "装填", "卸料", "装料",
]

# 用户 2026-12-19 新增：类似「395罐前蒸汽线改造」的管线改造，全部计入安装公司
PIPE_REFORM_RE = re.compile(
    r"(?:管线|管道|蒸汽线|工艺线|伴热线|酸线|碱线|油线|水线|风线|氮线|气线|线)"
    r"[^，。；;、\n]{0,8}(?:改造|更新|更换)"
    r"|(?:管线|管道|蒸汽线)[^，。；;、\n]{0,8}改线"
    r"|[^，。；;、\n]{0,6}线改造")

# 用户 2026-12-19 新增：流量计、调节阀的拆装、送检全部计入安装公司
INSTRUMENT_SERVICE_RE = re.compile(
    r"(?:流量计|调节阀)[^，。；;、\n]{0,10}(?:拆装|拆卸|拆除|安装|送检|检定|校验|定期校验|到期检定|更换)"
    r"|(?:拆装|拆卸|送检|检定|校验|更换)[^，。；;、\n]{0,6}(?:流量计|调节阀)")

# 1) 储罐清洗类 -> 清洗工程公司（如：储罐清洗罐-146人工清理罐底 / 28号罐清罐 / 进罐清渣）
TANK_CLEAN_WORDS = [
    "储罐清洗", "清洗罐", "清罐", "洗罐", "清理罐底", "罐底清理",
    "进罐清渣", "罐内清渣", "人工清罐", "清渣转运", "清罐底", "清罐作业",
]
TANK_CLEAN_RE = re.compile(
    r"(?:储罐|罐区|罐)[^，。；;、\n]{0,12}(?:清洗|清罐|清渣|清底|清理|洗罐)")

# 2) 电气仪表主专业 / 动设备布线 -> 电仪安装公司
#    （如：8#路照明电路维护、铺设电缆、焊接支架；机泵风机在线监测系统布线；流量计校验；电机更换）
ELECTRIC_WORDS = [
    "电气", "照明", "电路", "配电", "开关柜", "变压器", "电缆", "变电所",
    "仪表", "流量计", "液位计", "变送器", "调节阀", "分析仪", "在线监测",
    "布线", "接线", "电机", "弱电", "自控", "DCS", "PLC", "继电保护",
    # 2026-12-19 新增：静电接地整改、人体静电仪移位等接地/静电仪作业由电仪安装公司实施
    "接地", "静电", "静电仪", "防静电", "静电接地", "人体静电",
]

# 动设备本体（不含电仪特征时仍转疑似待人工确认）
MOTION_WORDS = ["机泵", "压缩机", "风机", "机组", "动设备"]

# 强安装特征：命中即判定为安装专业，不标红（不含泛词「安装」，其单独处理）
HARD_INSTALL_WORDS = ["焊接", "管道"] + STATIC_EQUIP_WORDS + KEEP_INSTALL_WORDS + SCAFFOLD_WORDS

# 安装专业强特征词
INSTALL_WORDS = [
    "安装", "焊接", "敷设", "管道", "管线", "雨排管", "阀门", "垫片", "钢结构",
    "防腐", "保温", "除锈", "抛丸", "试压", "组对", "吊装", "就位",
    "预制", "更换", "拆卸", "检修", "设备", "焊口", "探伤", "脚手架",
]
# 土建 / 非安装主导词（脚手架不在此表，按安装专业统计）
CIVIL_WORDS = [
    "土建", "地面切割", "地面平整", "地坪切割", "破碎", "管沟", "土方", "开挖",
    "降水", "回填", "夯实", "围挡", "钻孔", "勘察", "混凝土", "浇筑",
    "钢筋", "绑扎", "支护", "基础", "划线", "拉运", "基坑", "清理", "地面",
]

# 平台真实导出表头（读取用）
HEADERS = [
    "施工类型", "单位名称", "车间", "装置名称", "作业名称", "施工进度-计划共X天",
    "施工进度-第X天", "施工单位名称", "施工单位人数", "设备类型", "作业类型",
    "作业主要内容", "作业地点", "项目实施管理部门", "涉及到的风险作业", "作业时间",
    "负责人", "属地单位区长", "作业单位区长", "状态",
]

# ===================== 用户输出模板 =====================
# 用户提供的真实模板文件（工作区底稿，不改原件）
TEMPLATE_FILE = os.path.join(BASE, "模板_建设公司作业点汇总（日间）.xlsx")
# 模板主表名与 4 个 sheet 的名称，严格沿用
TEMPLATE_SHEET = "日间作业"
TEMPLATE_SHEETS = ["日间作业", "焊工号、架子工号", "员工编号", "作业名称"]
# 主表第 3 行表头（A:O，O 列无表头但数据列有内容）
TEMPLATE_COLS = ["序号", "工作内容", "作业地点（装置）", "运行部及区域", "作业日期",
                 "作业时间", "作业人数", "作业人员", "区长", "值班领导",
                 "分公司/项目部", "作业类别及危险作业分级", "完成情况", "备注"]
TEMPLATE_LAST_COL = 15          # O 列，含无表头的「车间联系人/班组」列
TEMPLATE_TITLE_ROW = 1          # A1:O1 合并「建设公司施工作业点汇总表（日间）」
TEMPLATE_DATE_ROW = 2           # A2:O2 合并 日期
TEMPLATE_HEAD_ROW = 3
TEMPLATE_FIRST_DATA_ROW = 4
# 三个写表模块 -> (sheet 名, 分公司/项目部列取值, 数据 key)
# 原「疑似安装」不再单列 sheet，也不单列 KPI / 页签：
#   安装公司作业 = 判定为安装专业的作业 + 人工确认/改判计入的作业
#   炼油区其他分公司作业 = 清洗工程公司/电仪安装公司等实施的其他单位作业 + 待确认·不确定作业（标红待确认）
MODULES = [
    ("日间作业", "建设公司", "construction"),          # 建设公司作业：涵盖所有运行部，不区分专业、不标红
    ("安装公司作业", "安装公司", "install"),           # 4 个运行部内建设公司作业中计入安装的部分
    ("炼油区其他分公司作业", "其他分公司", "other_branch"),  # 其他单位实施 + 待确认·不确定（不计入安装公司作业）
]
# 平台导出无对应字段、按模板列名保留待人工填写的列（1-based 列号）
BLANK_COLS = [8, 10, 13, 15]     # 作业人员 / 值班领导 / 完成情况 / 车间联系人·班组


def dedup_hits(hits):
    """去掉互为子串的关键词，只保留更具体的长词，避免重复计分。"""
    out = []
    for w in sorted(set(hits), key=lambda x: -len(x)):
        if not any(w in o for o in out):
            out.append(w)
    return out


def _find(words, text):
    """子串命中（ASCII 词忽略大小写）。"""
    up = None
    out = []
    for w in words:
        if w in text:
            out.append(w)
        elif w.isascii():
            up = up if up is not None else text.upper()
            if w.upper() in up:
                out.append(w)
    return dedup_hits(out)


def _tank_clean_hits(text):
    direct = dedup_hits([w for w in TANK_CLEAN_WORDS if w in text])
    if direct:
        return sorted(direct, key=lambda w: text.find(w))
    m = TANK_CLEAN_RE.search(text)
    return [m.group(0)] if m else []


def _keep_install_hits(text):
    hits = [w for w in KEEP_INSTALL_WORDS if w in text]
    m = KEEP_INSTALL_RE.search(text)
    if m:
        hits.append(m.group(0))
    return dedup_hits(hits)


def judge_major(r):
    """判定作业归属。返回 (major, reason, a, b, red, category, other_unit)。
    内部 category: install=计入安装公司作业 | other=其他专业单位实施(明确不计入)
                   | suspect=待确认·不确定（仅涂红，旧分类名称已废止）。
    优先级（用户 2026-12-19 最新口径）：
      储罐清洗(清洗工程公司) > 装剂/卸剂/人孔打开(计入安装) > 流量计/调节阀拆装送检(计入安装)
      > 管线改造(计入安装) > 消漏(计入安装) > 电仪主专业含接地/静电仪(电仪安装公司)
      > 管线/短节/盲板拆装保留 > 安装强特征 > 纯土建(土木工程公司)
      > 人工确认记忆规则(同类作业自动复用) > 动设备本体/无明确特征(仅涂红) > 泛安装 > 弱特征计分
    """
    text = " ".join(str(r.get(k) or "") for k in
                    ["作业名称", "作业主要内容", "作业类型", "施工类型", "装置名称"])
    a = _find(INSTALL_WORDS, text)
    b = _find(CIVIL_WORDS, text)
    hard = _find(HARD_INSTALL_WORDS, text)
    motion = _find(MOTION_WORDS, text)
    keep = _keep_install_hits(text)
    leak = _find(LEAK_WORDS, text)
    tank = _tank_clean_hits(text)
    elec = _find(ELECTRIC_WORDS, text)
    catalyst = _find(CATALYST_WORDS, text)
    pipe_reform = PIPE_REFORM_RE.search(text)
    instr = INSTRUMENT_SERVICE_RE.search(text)
    learned = L.match_rule(text)

    def uncertain(why):
        """剩余不确定内容：只涂红待人工确认；若已有同类作业的人工确认记忆则自动复用。"""
        if learned:
            pat = str(learned.get("pattern") or "")
            if learned.get("decision") == "confirm":
                return ("安装专业",
                        "依据人工确认记忆（同类作业已确认计入安装公司作业，命中「%s」）：%s" % (pat, why),
                        a, b, False, "install", "")
            return ("其他分公司实施",
                    "依据人工确认记忆（同类作业已确认不计入安装公司作业，命中「%s」）：%s" % (pat, why),
                    a, b, False, "other", str(learned.get("unit") or ""))
        return ("待确认（不确定）", why + "，仅涂红待人工确认", a, b, True, "suspect", "")

    # 1) 储罐清洗类：清洗工程公司实施，不计入安装公司作业
    if tank:
        return ("其他分公司实施",
                "作业内容涉及储罐清洗（" + "、".join(tank[:4]) + "），由清洗工程公司实施，不计入安装公司作业",
                a, b, False, "other", WASH_UNIT)

    # 2) 装剂/卸剂/人孔打开等：安装公司实施，计入安装公司作业（2026-12-19）
    if catalyst:
        return ("安装专业",
                "涉及装剂/卸剂/人孔打开等（" + "、".join(catalyst[:4]) + "），由安装公司实施，计入安装公司作业",
                a, b, False, "install", "")

    # 3) 流量计、调节阀的拆装、送检：全部计入安装公司（2026-12-19，优先于电仪判定）
    if instr:
        return ("安装专业",
                "流量计/调节阀拆装、送检（" + instr.group(0) + "），全部计入安装公司作业",
                a, b, False, "install", "")

    # 4) 管线改造类：全部计入安装公司（2026-12-19，如「395罐前蒸汽线改造」）
    if pipe_reform:
        return ("安装专业",
                "管线/蒸汽线改造类作业（" + pipe_reform.group(0) + "），全部计入安装公司作业",
                a, b, False, "install", "")

    # 5) 消漏：作业内容包含消漏即计入安装公司作业
    if leak:
        return ("安装专业",
                "作业内容包含消漏（" + "、".join(leak) + "），按安装公司作业统计",
                a, b, False, "install", "")

    # 6) 电气仪表主专业（含接地、静电仪）/ 动设备布线：电仪安装公司实施
    #    即使夹带支架焊接等配套内容，只要电仪特征占优（或无强安装特征）即判电仪；
    #    动设备上有管线/短节/盲板拆装时按保留规则优先
    if elec and not keep and (not hard or len(elec) > len(hard)):
        unit_hint = "主专业为电气仪表/接地静电"
        if motion or "布线" in elec or "在线监测" in elec:
            unit_hint = "为动设备布线/电气仪表主专业"
        extra = "；焊接/支架等为电仪配套内容，不改变主专业" if hard else ""
        return ("其他分公司实施",
                unit_hint + "（" + "、".join(elec[:4]) + "），由电仪安装公司实施，不计入安装公司作业" + extra,
                a, b, False, "other", ELEC_UNIT)

    # 7) 动设备上的管线/短节/盲板拆装：保留为安装专业
    if keep:
        return ("安装专业",
                "命中动设备上的管线/短节/盲板拆装保留规则（" + "、".join(keep[:3]) + "），判为安装专业不标红",
                a, b, False, "install", "")

    # 8) 安装强特征
    if hard:
        return ("安装专业", "命中安装专业强特征（焊接/管道/静设备/脚手架）：" + "、".join(hard) + "，判为安装专业不标红", a, b, False, "install", "")

    # 9) 纯土建：土木工程公司实施，不再计入「待确认·不确定」（2026-12-19）
    if b and not a:
        return ("其他分公司实施",
                "纯土建作业（" + "、".join(b[:4]) + "），由土木工程公司实施，不计入安装公司作业",
                a, b, False, "other", CIVIL_UNIT)

    # 10) 动设备本体（无电仪特征、无安装强特征）：无明确归属，仅涂红
    if motion:
        return uncertain("动设备本体（" + "、".join(motion) + "），无明确归属")

    # 11) 泛安装
    if "安装" in text:
        return ("安装专业", "命中安装，且无动设备/电气/仪表排除词，判为安装专业不标红", a, b, False, "install", "")

    # 12) 弱特征计分：无明确特征 / 土建与安装混合且非纯土建 -> 仅涂红；安装特征占优 -> 安装
    if not a and not b:
        return uncertain("无明确安装特征")
    if b and len(b) >= len(a):
        return uncertain("土建/非安装特征占优（%d）≥安装特征（%d）" % (len(b), len(a)))
    return ("安装专业", "安装特征（%d）占优" % len(a), a, b, False, "install", "")


def is_construction(r):
    return str(r.get("施工单位名称") or "").strip() in CONSTRUCTION_COMPANIES


def read_export(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    rows = [r for r in rows if any(c not in (None, "") for c in r)]
    hdr = [str(c).strip() if c is not None else "" for c in rows[0]]
    out = []
    for r in rows[1:]:
        d = {}
        for k, v in zip(hdr, r):
            d[k] = str(v).strip() if v is not None else ""
        for k in HEADERS:
            d.setdefault(k, "")
        out.append(d)
    return hdr, out


def _fmt_md_hm(s):
    """'2026-12-19 09:00:00' -> '12月19日 09:00'（与平台导出「作业时间」同格式）。"""
    m = re.match(r"\d{4}-(\d{1,2})-(\d{1,2})[ T](\d{1,2}):(\d{2})", str(s or ""))
    if not m:
        return str(s or "").strip()
    return "%d月%d日 %s:%s" % (int(m.group(1)), int(m.group(2)), m.group(3), m.group(4))


def query_item_to_record(it):
    """把综合查询接口 item（camelCase）转成平台导出 20 列中文表头结构（真实字段，不编造）。"""
    risks = []
    for c in (it.get("childList") or []):
        t = str(c.get("ticketType") or "").strip()
        if t and t not in risks:
            risks.append(t)
    device = it.get("deviceType")
    if isinstance(device, (list, tuple)):
        device = ",".join(str(x) for x in device if x not in (None, ""))
    st, et = it.get("jobStartTime") or "", it.get("jobEndTime") or ""
    worktime = (_fmt_md_hm(st) + "至" + _fmt_md_hm(et)) if (st or et) else ""
    r = {
        "施工类型": "",
        "单位名称": str(it.get("localDeptName") or "").strip(),
        "车间": str(it.get("localUnitName") or it.get("workZoneName") or "").strip(),
        "装置名称": str(it.get("workZoneName") or it.get("deviceCodeName") or "").strip(),
        "作业名称": str(it.get("jobName") or "").strip(),
        "施工进度-计划共X天": str(it.get("plannedDays") if it.get("plannedDays") is not None else "").strip(),
        "施工进度-第X天": str(it.get("days") if it.get("days") is not None else "").strip(),
        "施工单位名称": str(it.get("constructionUnitName") or "").strip(),
        "施工单位人数": str(it.get("jobPersonNum") if it.get("jobPersonNum") is not None else "").strip(),
        "设备类型": str(device or "").strip(),
        "作业类型": str(it.get("jobTypeName") or "").strip(),
        "作业主要内容": str(it.get("jobContent") or "").strip(),
        "作业地点": str(it.get("workLocation") or "").strip(),
        "项目实施管理部门": str(it.get("manageDept") or "").strip(),
        "涉及到的风险作业": ",".join(risks),
        "作业时间": worktime,
        "负责人": str(it.get("personInChargePositionCode") or "").strip(),
        "属地单位区长": str(it.get("localUnitHeadName") or "").strip(),
        "作业单位区长": str(it.get("constructionUnitHeadName") or "").strip(),
        "状态": str(it.get("ticketProcessStatus") or "").strip(),
        "_isElectronic": bool(it.get("isElectronicTicket")),
        "_appointNum": str(it.get("appointNum") or ""),
        "_ticketStatus": str(it.get("ticketStatus") if it.get("ticketStatus") is not None else ""),
        "_ticketNo": str(it.get("ticketNo") or ""),
        "_inExport": False,
        "_origin": "query",
    }
    return r


def read_query_json(path):
    """读取综合查询全量 JSON（电子票 + 非电子票），返回记录列表与统计。"""
    with open(path, encoding="utf-8") as f:
        d = json.load(f)
    out = []
    stat = {"electronic": 0, "paper": 0, "electronic_total": 0, "paper_total": 0,
            "fetched_at": d.get("fetched_at", "")}
    for key in ("electronic", "paper"):
        g = d.get(key) or {}
        items = g.get("items") or []
        stat[key] = len(items)
        stat[key + "_total"] = int(g.get("total") or len(items))
        for it in items:
            out.append(query_item_to_record(it))
    return out, stat


def merge_export_into_query(q_records, exp_records):
    """把平台真实导出 xlsx 的字段覆盖/补齐到查询记录（按 单位名称+作业名称 多重匹配）。
    导出未包含的查询记录保留并标记 _inExport=False（看板标注「仅查询」）；导出有而查询无的记录也保留。"""
    pool = list(exp_records)
    for r in q_records:
        key = (r.get("单位名称", ""), r.get("作业名称", ""))
        for i, e in enumerate(pool):
            if (e.get("单位名称", ""), e.get("作业名称", "")) == key:
                for k, v in e.items():
                    if v not in (None, ""):
                        r[k] = v
                r["_inExport"] = True
                pool.pop(i)
                break
    for e in pool:
        o = dict(e)
        o["_inExport"] = True
        o["_isElectronic"] = None
        o["_appointNum"] = ""
        o["_ticketStatus"] = ""
        o["_origin"] = "export"
        q_records.append(o)
    return q_records


def enrich(records):
    """给每条记录附加判定字段；不删任何一条记录。"""
    out = []
    for i, r in enumerate(records, 1):
        o = {k: v for k, v in r.items() if k in HEADERS or k.startswith("_")}
        for k in HEADERS:
            o.setdefault(k, "")
        major, reason, a, b, red, category, other_unit = judge_major(o)
        o["_id"] = "R" + str(i)
        o["_isConstruction"] = is_construction(o)
        o["_companyGroup"] = COMPANY_DISPLAY if o["_isConstruction"] else o["施工单位名称"]
        o["_deptOK"] = o["单位名称"] in FOUR_DEPTS
        o["_major"] = major
        o["_red"] = red
        o["_reason"] = reason
        o["_category"] = category          # install / other / suspect
        o["_otherUnit"] = other_unit       # 清洗工程公司 / 电仪安装公司
        o["_installHits"] = a
        o["_civilHits"] = b
        o["_hitText"] = ("安装：" + ("、".join(a) or "无") + "；土建/非安装：" + ("、".join(b) or "无")
                         + (("；其他专业单位：" + other_unit) if other_unit else ""))
        if o.get("_isElectronic") is True:
            o["_elecLabel"] = "电子票"
        elif o.get("_isElectronic") is False:
            o["_elecLabel"] = "非电子票"
        else:
            o["_elecLabel"] = "未标注"
        o.setdefault("_inExport", None)
        o.setdefault("_appointNum", "")
        o.setdefault("_ticketStatus", "")
        out.append(o)
    return out


# ===================== 模板列映射 =====================
# 平台导出 20 列 -> 用户模板 A:O 共 15 列；列名与行列对应关系严格按模板
TPL_MAP = {
    1:  ("序号", "自增序号"),
    2:  ("工作内容", "作业名称 + 作业主要内容"),
    3:  ("作业地点（装置）", "装置名称 / 作业地点"),
    4:  ("运行部及区域", "单位名称 + 车间"),
    5:  ("作业日期", "查询的作业日期"),
    6:  ("作业时间", "作业时间（解析起止时段）"),
    7:  ("作业人数", "施工单位人数"),
    8:  ("作业人员", "平台导出无此字段，保留待部署填写"),
    9:  ("区长", "属地单位区长 / 作业单位区长 / 负责人"),
    10: ("值班领导", "平台导出无此字段，保留待部署填写"),
    11: ("分公司/项目部", "按模块：建设公司 / 安装公司"),
    12: ("作业类别及危险作业分级", "涉及到的风险作业"),
    13: ("完成情况", "平台导出无此字段，保留待部署填写"),
    14: ("备注", "施工类型 / 状态"),
    15: ("(无表头) 车间联系人·班组", "平台导出无此字段，保留待部署填写"),
}


def tpl_values(r, idx, date_str, company_label):
    """把一条真实记录映射到模板 A:O 的 15 个单元格值（纯函数）。

    作业人数 / 作业人员只按本机派工填报的名单统计：
      - 有名单：人数 = 有效姓名条数，作业人员 = 姓名(工种) 顿号连接；
      - 未派工：两列留空，绝不取平台 jobPersonNum（用户要求不编造人数）。
    """
    def g(k):
        return str(r.get(k) or "").strip()

    times = re.findall(r"\d{1,2}:\d{2}", g("作业时间"))
    worktime = (times[0] + "-" + times[1]) if len(times) >= 2 else g("作业时间")

    dept, area = g("单位名称"), g("车间")
    region = dept + area if area and area not in dept else dept

    risk = "\n".join([s.strip() for s in re.split(r"[,，、]", g("涉及到的风险作业")) if s.strip()])
    name, content = g("作业名称"), g("作业主要内容")
    work = name if (not content or content == name) else (name + "\n" + content)
    chief = g("属地单位区长") or g("作业单位区长") or g("负责人")
    remark = g("施工类型") or g("状态")

    # 派工填报：人数按名单统计，名单写入「作业人员」列
    fill = r.get("_fill") or {}
    workers = [w for w in (fill.get("workers") or []) if isinstance(w, dict) and str(w.get("name") or "").strip()]
    person_count = str(len(workers)) if workers else ""
    worker_names = "、".join(
        str(w["name"]).strip() + ("(" + str(w["trade"]).strip() + ")" if str(w.get("trade") or "").strip() else "")
        for w in workers
    )
    guardian = str(fill.get("guardian") or "").strip()
    worker_cell = (guardian + "（监护）、" + worker_names) if (guardian and worker_names) else (worker_names or "")
    leader = guardian or str(fill.get("leader") or "").strip()
    finish = str(fill.get("finish") or "").strip()
    if str(fill.get("remark") or "").strip():
        remark = str(fill.get("remark", "")).strip()

    return [
        idx, work, g("装置名称") or g("作业地点"), region,
        date_str.replace("-", "."), worktime, person_count, worker_cell,
        chief, leader, company_label, risk, finish, remark, "",
    ]


def fill_sheet(ws, rows, date_str, company_label, ref_styles, red_mode="auto"):
    """在模板同构表页里写入真实数据：清空旧数据区，复用模板数据行样式。
    red_mode: none=不涂红（建设公司作业）| all=整行标红 | auto=按 _red 且未人工确认（疑似安装）"""
    # 清空模板示例数据区
    for rr in range(TEMPLATE_FIRST_DATA_ROW, ws.max_row + 1):
        for c in range(1, TEMPLATE_LAST_COL + 1):
            ws.cell(rr, c).value = None
    # 日期按模板点分格式
    ws.cell(TEMPLATE_DATE_ROW, 1).value = date_str.replace("-", ".")

    for i, r in enumerate(rows):
        rr = TEMPLATE_FIRST_DATA_ROW + i
        vals = tpl_values(r, i + 1, date_str, company_label)
        for c, v in enumerate(vals, 1):
            cell = ws.cell(rr, c)
            cell.value = v
            cell._style = copy(ref_styles[c - 1])
        ws.row_dimensions[rr].height = 75
        dec = r.get("_review")
        mark_red = (red_mode == "all") or (red_mode == "auto" and r["_red"] and dec not in ("confirm", "exclude"))
        if mark_red:
            for c in range(1, TEMPLATE_LAST_COL + 1):
                cell = ws.cell(rr, c)
                f = copy(cell.font)
                f.color = "FFC0392B"
                f.bold = True
                cell.font = f
                cell.fill = PatternFill("solid", fgColor="FDECEA")
            # 标红备注：在「备注」列加批注写明专业判定依据（不改单元格内容）
            from openpyxl.comments import Comment
            note = "标红备注：" + (r.get("_reason") or "")
            try:
                ws.cell(rr, 14).comment = Comment(note, "build.py")
            except Exception:
                pass
        elif red_mode == "auto" and r["_red"] and dec == "confirm":
            # 人工确认为安装公司作业：不涂红，仅在备注列批注留痕（原疑似依据）
            from openpyxl.comments import Comment
            note = "人工确认：安装公司作业（已取消标红）；原疑似判定依据：" + (r.get("_reason") or "")
            try:
                ws.cell(rr, 14).comment = Comment(note, "build.py")
            except Exception:
                pass
        elif red_mode == "auto" and r.get("_category") == "other" and dec == "confirm":
            # 其他专业单位实施的作业经人工改判计入：不涂红，批注留痕
            from openpyxl.comments import Comment
            note = "人工改判：原判定为「%s」，经人工确认计入安装公司作业" % (
                r.get("_major") or "其他专业单位实施")
            try:
                ws.cell(rr, 14).comment = Comment(note, "build.py")
            except Exception:
                pass
    # 多余行：清除样式与行高，避免留下空表格行
    for rr in range(TEMPLATE_FIRST_DATA_ROW + len(rows), ws.max_row + 1):
        for c in range(1, TEMPLATE_LAST_COL + 1):
            ws.cell(rr, c)._style = openpyxl.styles.cell_style.StyleArray()
        ws.row_dimensions[rr].height = 13.5


def make_excel(path, date_str, modules):
    """以用户模板文件为底稿，严格保留 4 个 sheet 名称/合并/表头/字典内容；三模块按模板列输出。"""
    wb = openpyxl.load_workbook(TEMPLATE_FILE)
    assert wb.sheetnames == TEMPLATE_SHEETS, "模板 sheet 名称与预期不一致：%s" % wb.sheetnames
    main = wb[TEMPLATE_SHEET]
    # 样式基准取自未经改动的原始模板数据行，避免复制表页继承已标红样式
    ref_styles = [copy(main.cell(TEMPLATE_FIRST_DATA_ROW, c)._style)
                  for c in range(1, TEMPLATE_LAST_COL + 1)]
    # 先在原始状态复制出同构表页
    copies = {}
    for sheet_name, label, key in MODULES[1:]:
        ws = wb.copy_worksheet(main)
        ws.title = sheet_name
        copies[sheet_name] = ws
    # 1) 主表「日间作业」= 建设公司作业（涵盖所有运行部）：全部列出、不区分专业、不涂红
    fill_sheet(main, modules["construction"], date_str, "建设公司", ref_styles, red_mode="none")
    # 2) 安装公司作业 = 四部门内建设公司全部作业；仅待确认·不确定行整行标红并备注判定依据
    for sheet_name, label, key in MODULES[1:]:
        fill_sheet(copies[sheet_name], modules[key], date_str, label, ref_styles, red_mode="auto")
    wb.save(path)


def make_install_excel(path, date_str, modules):
    """安装公司作业单独导出：以模板为底稿，首 sheet 为「安装公司作业」（仅计入安装的作业），
    保留模板三个字典 sheet；A1/A2 合并、14 列表头原样。"""
    _make_module_excel(path, date_str, modules, "安装公司作业", "安装公司", "install")


def make_other_excel(path, date_str, modules):
    """炼油区其他分公司作业单独导出：首 sheet 为「炼油区其他分公司作业」
    （其他专业单位实施 + 待确认·不确定标红待确认），保留模板三个字典 sheet。"""
    _make_module_excel(path, date_str, modules, "炼油区其他分公司作业", "其他分公司", "other_branch")


def _make_module_excel(path, date_str, modules, sheet_title, label, key):
    wb = openpyxl.load_workbook(TEMPLATE_FILE)
    assert wb.sheetnames == TEMPLATE_SHEETS, "模板 sheet 名称与预期不一致：%s" % wb.sheetnames
    main = wb[TEMPLATE_SHEET]
    ref_styles = [copy(main.cell(TEMPLATE_FIRST_DATA_ROW, c)._style)
                  for c in range(1, TEMPLATE_LAST_COL + 1)]
    ws = wb.copy_worksheet(main)
    ws.title = sheet_title
    fill_sheet(ws, modules[key], date_str, label, ref_styles, red_mode="auto")
    # 放到最前并移除模板主表，字典 sheet 保持原样
    wb.move_sheet(ws, offset=-(len(wb.sheetnames) - 1))
    del wb[TEMPLATE_SHEET]
    wb.save(path)


def install_included(r, decision=""):
    """该条作业是否计入「安装公司作业」。
    install：默认计入；suspect（待确认·不确定）/ other（清洗工程公司、电仪安装公司实施）：
    默认不计入，仅人工确认 / 改判 confirm 后计入。"""
    cat = r.get("_category")
    if cat == "install":
        return True
    return decision == "confirm"


def other_branch_included(r, decision=""):
    """该条作业是否计入「炼油区其他分公司作业」。
    suspect（待确认·不确定）与 other（其他专业单位实施）默认计入；
    人工 confirm 后移入「安装公司作业」，不再计入本模块。"""
    cat = r.get("_category")
    if cat in ("suspect", "other"):
        return decision != "confirm"
    return False


def modules_with_review(data, review):
    """按看板当前人工确认结果（{记录ID: confirm|exclude}）重算各模块写入行。
    人工选择对「疑似（suspect）」与「其他专业单位实施（other）」两类生效；
    review 为空时沿用 data 内已烘焙的 _review。"""
    review = review or {}
    seed = [dict(r) for r in (data.get("seed") or [])]
    for r in seed:
        if r.get("_category") in ("suspect", "other"):
            d = review.get(r["_id"], r.get("_review"))
            if d in ("confirm", "exclude"):
                r["_review"] = d
            else:
                r.pop("_review", None)
    install = [r for r in seed if install_included(r, r.get("_review") or "")]
    other_branch = [r for r in seed if other_branch_included(r, r.get("_review") or "")]
    return {"construction": data.get("construction") or [], "seed": seed,
            "install": install, "other_branch": other_branch,
            "red": [r for r in seed if r.get("_category") == "suspect"]}


def apply_fills(data, fills):
    """把看板本机派工填报（{记录ID: {workers,guardian,...}}）注入 data 的记录，
    供导出 Excel 时写入作业人数 / 作业人员 / 值班领导等模板列。仅内存修改，不落盘 data json。"""
    fills = fills or {}
    if not isinstance(fills, dict) or not fills:
        return 0
    # 需要写入的记录集合：construction + seed（modules_with_review 由 seed 生成 install/other_branch）
    buckets = []
    for key in ("construction", "seed", "all_records"):
        v = data.get(key)
        if isinstance(v, list):
            buckets.append(v)
    n = 0
    for rows in buckets:
        for r in rows:
            if not isinstance(r, dict):
                continue
            rid = r.get("_id")
            if rid is None:
                continue
            if rid in fills:
                # 每个 bucket 里的记录是独立对象，都要注入（modules_with_review 由 seed 派生 install/other_branch）
                r["_fill"] = fills[rid]
                n += 1
    return n


def load_review(path):
    """读取看板导出的「人工确认_YYYYMMDD.json」：{date, decisions:{R1:"confirm"|"exclude"}}"""
    with open(path, encoding="utf-8") as f:
        d = json.load(f)
    dec = d.get("decisions", d) if isinstance(d, dict) else {}
    return {str(k): v for k, v in (dec or {}).items() if v in ("confirm", "exclude")}


def write_html(date_str, meta, construction, install_rows, red_rows, other_rows=None):
    tpl = os.path.join(BASE, "index.template.html")
    with open(tpl, encoding="utf-8") as f:
        html = f.read()
    html = html.replace("__META__", json.dumps(meta, ensure_ascii=False))
    html = html.replace("__CONSTRUCTION__", json.dumps(construction, ensure_ascii=False))
    html = html.replace("__INSTALL__", json.dumps(install_rows, ensure_ascii=False))
    html = html.replace("__RED__", json.dumps(red_rows, ensure_ascii=False))
    html = html.replace("__OTHER__", json.dumps(other_rows or [], ensure_ascii=False))
    html = html.replace("__DATELABEL__", date_str[5:].replace("-", "月") + "日")
    html = html.replace("__DATE__", date_str)
    with open(os.path.join(BASE, "index.html"), "w", encoding="utf-8") as f:
        f.write(html)


def main():
    today = datetime.date.today()
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", default=str(today + datetime.timedelta(days=1)),
                    help="作业日期 YYYY-MM-DD，默认次日")
    ap.add_argument("--input", default=None, help="平台真实导出 xlsx 路径（多个用逗号分隔）")
    ap.add_argument("--query-json", default=None, help="综合查询全量 JSON（电子票+非电子票，真实接口返回）")
    ap.add_argument("--no-excel", action="store_true", help="只刷新看板（data json + index.html），不写汇总 xlsx")
    ap.add_argument("--source", default="http://10.112.207.19/#/jobticket/basepage 综合查询导出")
    ap.add_argument("--page-count", type=int, default=0, help="平台页面显示的记录数（可选）")
    ap.add_argument("--review", default=None, help="看板导出的人工确认 JSON（默认自动找 人工确认_YYYYMMDD.json）")
    ap.add_argument("--confirm", default="", help="直接指定确认为安装公司作业的疑似记录ID，逗号分隔（如 R1,R3）")
    ap.add_argument("--exclude", default="", help="直接指定剔除的疑似记录ID，逗号分隔")
    args = ap.parse_args()

    fdate = args.date.replace("-", "")
    dot_date = args.date.replace("-", ".")

    # 人工确认：看板导出 JSON（或命令行 --confirm / --exclude）
    review_path = args.review
    if review_path and not os.path.exists(review_path):
        cand = os.path.join(BASE, review_path)
        if os.path.exists(cand):
            review_path = cand
    if not review_path:
        cand = os.path.join(BASE, "人工确认_%s.json" % fdate)
        if os.path.exists(cand):
            review_path = cand
    if review_path and not os.path.exists(review_path):
        sys.exit("人工确认 JSON 不存在：" + review_path)
    decisions = load_review(review_path) if review_path else {}
    for rid in [x.strip() for x in args.confirm.split(",") if x.strip()]:
        decisions[rid] = "confirm"
    for rid in [x.strip() for x in args.exclude.split(",") if x.strip()]:
        decisions[rid] = "exclude"
    # 人工确认记忆：导入看板确认/改判案例并自动总结，本次判定即可复用同类作业规则
    ingested = L.ingest_review_file(review_path) if review_path else 0

    # 导出文件：平台「导出」按钮真实 xlsx
    exp_paths = []
    if args.input:
        for p in str(args.input).split(","):
            p = p.strip()
            if p:
                exp_paths.append(p if os.path.isabs(p) else os.path.join(BASE, p))
    else:
        cand = [os.path.join(BASE, n) for n in ("平台导出_电子票_%s.xlsx" % fdate,
                                                 "平台导出_非电子票_%s.xlsx" % fdate)]
        exp_paths = [p for p in cand if os.path.exists(p)]
        if not exp_paths:
            exp_paths = sorted(glob.glob(os.path.join(BASE, "平台导出*_%s.xlsx" % fdate)))
    if not exp_paths:
        cand = sorted(glob.glob(os.path.join(BASE, "原始导出*.xlsx")), key=os.path.getmtime, reverse=True)
        exp_paths = cand[:1] if cand else []
    for p in exp_paths:
        if not os.path.exists(p):
            sys.exit("导出文件不存在：" + p)

    # 综合查询全量 JSON（电子票 + 非电子票）
    q_path = args.query_json
    if not q_path:
        cand = os.path.join(BASE, "查询全量_%s.json" % fdate)
        q_path = cand if os.path.exists(cand) else None
    elif not os.path.exists(q_path):
        sys.exit("查询 JSON 不存在：" + q_path)

    if not exp_paths and not q_path:
        sys.exit("找不到真实导出文件或查询 JSON，请用 --input / --query-json 指定")
    if not os.path.exists(TEMPLATE_FILE):
        sys.exit("模板底稿不存在：" + TEMPLATE_FILE)

    exp_records, exphdr = [], HEADERS[:]
    for p in exp_paths:
        h, recs = read_export(p)
        exphdr = h
        exp_records.extend(recs)

    q_stat = {"electronic": 0, "paper": 0, "electronic_total": 0, "paper_total": 0, "fetched_at": ""}
    if q_path:
        q_records, q_stat = read_query_json(q_path)
        records = merge_export_into_query(q_records, exp_records) if exp_records else q_records
    else:
        records = exp_records

    enriched = enrich(records)
    construction = [r for r in enriched if r["_isConstruction"]]
    seed = [r for r in construction if r["_deptOK"]]
    order = {n: i for i, n in enumerate(FOUR_DEPTS)}
    construction.sort(key=lambda r: (order.get(r["单位名称"], 99), r["_id"]))
    seed.sort(key=lambda r: (order.get(r["单位名称"], 99), r["_id"]))
    # 分类（自动判定）：install=安装公司作业 / suspect=待确认·不确定(标红待确认) / other=其他专业单位实施(不计入)
    auto_install = [r for r in seed if r.get("_category") == "install"]
    auto_red = [r for r in seed if r.get("_category") == "suspect"]
    other_rows = [r for r in seed if r.get("_category") == "other"]
    # 应用人工确认：对四部门内建设公司的疑似（suspect）与其他专业单位实施（other）记录生效
    candidate_ids = {r["_id"] for r in auto_red} | {r["_id"] for r in other_rows}
    applied_review = {}
    for r in seed:
        if r.get("_category") in ("suspect", "other"):
            d = decisions.get(r["_id"])
            if d in ("confirm", "exclude"):
                r["_review"] = d
                applied_review[r["_id"]] = d
    unknown_review = sorted(k for k in decisions if k not in candidate_ids)
    pending_red = [r for r in auto_red if not r.get("_review")]
    confirmed_rows = [r for r in auto_red if r.get("_review") == "confirm"]
    excluded_rows = [r for r in auto_red if r.get("_review") == "exclude"]
    other_confirmed = [r for r in other_rows if r.get("_review") == "confirm"]
    other_excluded = [r for r in other_rows if r.get("_review") != "confirm"]
    # 安装公司作业写入行 = install 全部 + suspect/other 中人工确认计入的
    install_rows = [r for r in seed if install_included(r, r.get("_review") or "")]
    # 炼油区其他分公司作业写入行 = 其他专业单位实施（other）+ 待确认·不确定（suspect），人工确认计入安装的移出
    other_branch_rows = [r for r in seed if other_branch_included(r, r.get("_review") or "")]

    export_missing = [{"appointNum": r.get("_appointNum", ""), "dept": r.get("单位名称", ""),
                       "jobName": r.get("作业名称", ""), "ticketStatus": r.get("_ticketStatus", ""),
                       "isElectronic": r.get("_isElectronic")}
                      for r in enriched if r.get("_inExport") is False]
    exp_elec = sum(1 for r in enriched if r.get("_inExport") is True and r.get("_isElectronic") is True)
    exp_paper = sum(1 for r in enriched if r.get("_inExport") is True and r.get("_isElectronic") is False)

    mem_status = L.status()
    mem_owner = mem_status.get("owner_stats") or {}
    meta = {
        "date": args.date,
        "source": args.source,
        "query_file": os.path.basename(q_path) if q_path else "",
        "input_file": "、".join(os.path.basename(p) for p in exp_paths),
        "input_files": [os.path.basename(p) for p in exp_paths],
        "query_fetched_at": q_stat.get("fetched_at", ""),
        "page_count": args.page_count or (q_stat.get("electronic_total", 0) + q_stat.get("paper_total", 0)) or len(records),
        "export_count": len(exp_records),
        "records_total": len(enriched),
        "query_electronic_count": q_stat.get("electronic", 0),
        "query_paper_count": q_stat.get("paper", 0),
        "query_electronic_total": q_stat.get("electronic_total", 0),
        "query_paper_total": q_stat.get("paper_total", 0),
        "export_electronic_count": exp_elec,
        "export_paper_count": exp_paper,
        "export_missing": export_missing,
        "depts": FOUR_DEPTS,
        "companies": CONSTRUCTION_COMPANIES,
        "construction_count": len(construction),
        "construction_electronic_count": sum(1 for r in construction if r.get("_isElectronic") is True),
        "construction_paper_count": sum(1 for r in construction if r.get("_isElectronic") is False),
        "seed_count": len(seed),
        "install_count": len(install_rows),
        "other_branch_count": len(other_branch_rows),
        "other_branch_suspect_count": sum(1 for r in other_branch_rows if r.get("_category") == "suspect"),
        "other_branch_other_count": sum(1 for r in other_branch_rows if r.get("_category") == "other"),
        "red_count": len(pending_red),
        "auto_install_count": len(auto_install),
        "auto_red_count": len(auto_red),
        "other_count": len(other_rows),
        "other_uncounted_count": len(other_excluded),
        "other_wash_count": sum(1 for r in other_branch_rows if r.get("_otherUnit") == WASH_UNIT),
        "other_elec_count": sum(1 for r in other_branch_rows if r.get("_otherUnit") == ELEC_UNIT),
        "other_confirmed_count": len(other_confirmed),
        "other_civil_count": sum(1 for r in other_branch_rows if r.get("_otherUnit") == CIVIL_UNIT),
        "leak_install_count": sum(1 for r in auto_install if "消漏" in (r.get("_reason") or "")),
        "memory_cases": mem_status.get("cases", 0),
        "memory_rules": mem_status.get("rules", 0),
        "memory_operations": mem_status.get("operations", 0),
        "memory_our_count": mem_owner.get("our", 0),
        "memory_other_count": mem_owner.get("other", 0),
        "memory_by_unit": mem_owner.get("by_unit", {}),
        "memory_owner_stats": mem_owner,
        "memory_summary": mem_status.get("summary", ""),
        "memory_ingested": ingested,
        "review_confirm_count": len(confirmed_rows),
        "review_exclude_count": len(excluded_rows),
        "review_pending_count": len(pending_red),
        "review_other_confirm_count": len(other_confirmed),
        "review_unknown": unknown_review,
        "review_file": os.path.basename(review_path) if review_path else "",
        "review_decisions": applied_review,
        "all_depts": sorted({r["单位名称"] for r in construction}),
        "template_file": os.path.basename(TEMPLATE_FILE),
        "template_sheet": TEMPLATE_SHEET,
        "template_sheets": TEMPLATE_SHEETS,
        "template_cols": TEMPLATE_COLS,
        "tpl_map": {str(k): v[1] for k, v in TPL_MAP.items()},
        "modules": [m[0] for m in MODULES],
        "generated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
    }

    modules = {"construction": construction, "seed": seed, "install": install_rows,
               "other_branch": other_branch_rows, "red": auto_red}
    data = {"meta": meta, "headers": exphdr, "all_records": enriched,
            "construction": construction, "seed": seed,
            "auto_install_rows": auto_install, "auto_red_rows": auto_red,
            "other_rows": other_rows, "other_uncounted_rows": other_excluded,
            "other_confirmed_rows": other_confirmed,
            "other_branch_rows": other_branch_rows,
            "pending_red_rows": pending_red, "confirmed_rows": confirmed_rows,
            "excluded_rows": excluded_rows, "install_rows": install_rows,
            "red_rows": auto_red, "modules": modules}
    json_path = os.path.join(BASE, "data_%s.json" % fdate)
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    # 文件名严格按用户模板命名规则：建设公司作业点汇总（日间）YYYY.MM.DD.xlsx（--no-excel 时跳过）
    xlsx_path = os.path.join(BASE, "建设公司作业点汇总（日间）%s.xlsx" % dot_date)
    install_xlsx_path = os.path.join(BASE, "安装公司作业点汇总（日间）%s.xlsx" % dot_date)
    other_xlsx_path = os.path.join(BASE, "炼油区其他分公司作业点汇总（日间）%s.xlsx" % dot_date)
    if not args.no_excel:
        make_excel(xlsx_path, args.date, modules)
        make_install_excel(install_xlsx_path, args.date, modules)
        make_other_excel(other_xlsx_path, args.date, modules)

    # 看板注入：INSTALL/RED/OTHER 用自动判定全量，人工确认结果由 meta.review_decisions 带入（本机 localStorage 优先）
    write_html(args.date, meta, construction, auto_install, auto_red, other_rows)

    print("日期:", args.date, "| 查询:", os.path.basename(q_path) if q_path else "-",
          "| 导出:", "、".join(os.path.basename(p) for p in exp_paths) or "-")
    print("综合查询全量:", len(records), "条（电子票", q_stat.get("electronic", 0), "+ 非电子票",
          q_stat.get("paper", 0), "）| 平台导出:", len(exp_records), "条 | 导出未含:", len(export_missing), "条")
    print("建设公司（所有运行部）:", len(construction), "条（电子票", meta["construction_electronic_count"],
          "+ 非电子票", meta["construction_paper_count"], "）| 4部门∩建设公司:", len(seed), "条")
    print("模块：日间作业(建设公司作业) %d 条 | 安装公司作业 %d 条（自动安装 %d + 人工确认计入 %d）"
          % (len(construction), len(install_rows), len(auto_install), len(confirmed_rows) + len(other_confirmed)))
    print("炼油区其他分公司作业 %d 条（其他专业单位实施 %d 条：清洗工程公司 %d、电仪安装公司 %d、土木工程公司 %d；待确认·不确定仅涂红 %d 条；人工改判计入安装公司 %d 条）："
          % (len(other_branch_rows), meta["other_branch_other_count"], meta["other_wash_count"],
             meta["other_elec_count"], meta["other_civil_count"], meta["other_branch_suspect_count"], len(other_confirmed)))
    for r in other_rows:
        tagtxt = "（已人工改判计入安装公司作业）" if r.get("_review") == "confirm" else ""
        print("   %s | %s | %s | %s%s" % (r["_id"], r["单位名称"], r["_otherUnit"], r["作业名称"][:44], tagtxt))
    for r in auto_red:
        st = {"confirm": "（已人工改判计入安装公司作业）", "exclude": "（已人工确认不计入安装公司作业）"}.get(r.get("_review"), "（待确认·不确定，仅涂红）")
        print("   %s | %s | 待确认 | %s%s" % (r["_id"], r["单位名称"], r["作业名称"][:44], st))
    print("人工确认记忆：案例 %d 条 | 已归纳同类作业规则 %d 条 | 本次导入 %d 条（同类作业自动复用，不再重复人工确认）"
          % (meta["memory_cases"], meta["memory_rules"], ingested))
    if review_path:
        print("人工确认文件:", os.path.basename(review_path),
              "| 生效:", len(applied_review), "条 | 确认安装:", len(confirmed_rows),
              "条 | 剔除:", len(excluded_rows), "条 | 待确认:", len(pending_red), "条")
    else:
        print("人工确认文件: 无（未指定 --review，也未找到 人工确认_%s.json；按自动判定输出）" % fdate)
    if unknown_review:
        print("人工确认中未匹配到疑似记录（已忽略）:", "、".join(unknown_review))
    print("覆盖运行部:", "、".join(meta["all_depts"]))
    print("输出模板:", " | ".join(TEMPLATE_SHEETS), "| 主表", len(TEMPLATE_COLS), "列 + 1 无表头列")
    if export_missing:
        print("导出未含记录（仅查询可见）：")
        for m in export_missing:
            print("   %s | %s | ticketStatus=%s | %s" % (m["appointNum"], m["dept"], m["ticketStatus"], m["jobName"][:40]))
    print("产出:")
    out_paths = [json_path, os.path.join(BASE, "index.html")]
    if not args.no_excel:
        out_paths.insert(1, xlsx_path)
        out_paths.insert(2, install_xlsx_path)
        out_paths.insert(3, other_xlsx_path)
    for p in out_paths:
        print("  ", p)


if __name__ == "__main__":
    main()
