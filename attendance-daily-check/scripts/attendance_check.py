# -*- coding: utf-8 -*-
"""
考勤日报校验与清洗（通用版）

原则：
- 只做校验、去重、格式规范化、汇总统计；
- 不补打卡、不生成出勤、不编造加班、不修改真实工时；
- 所有规则阈值来自用户配置（references/校验规则配置示例.json），不内置任何公司口径。
"""
import csv
import datetime
import json
import os
import re
import sys
from collections import defaultdict

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- 默认通用配置
DEFAULT_CONFIG = {
    "标准日工时": 8,
    "标准周工时": 44,
    "日最大总工时": 12,
    "周加班上限": 36,
    "月加班上限": 36,
    "每周最少休息天数": 1,
    "连续工作天数上限": 6,
    "周末": ["星期六", "星期日"],
    "法定节假日": [],
    "夜班": {"适用班制": [], "最小时长": 8, "补贴标准": None},
    "餐费": {"标准": None},
    "_说明": "以上为通用默认值，请按所在地区法规与公司制度在配置文件中修改；金额类标准为 null 时只统计不校验。",
}

# 列名别名（尽量兼容常见考勤导出）
ALIASES = {
    "eid": ["工号", "员工编号", "员工工号", "职工号", "人员编号", "工号ID"],
    "name": ["姓名", "员工姓名", "人员姓名"],
    "date": ["日期", "考勤日期", "打卡日期", "出勤日期"],
    "dept": ["组织名称", "部门", "部门名称", "组织", "所属部门"],
    "title": ["职务", "岗位", "职位", "岗位名称"],
    "shift": ["班制", "班次", "班次代码"],
    "calendar": ["行事历", "日期类型", "工作日/休息日", "日历"],
    "weekday": ["星期", "周几"],
    "attendance": ["出勤小时", "出勤工时", "正班工时", "正班小时", "计薪工时", "正常工时", "出勤时数"],
    "ot_normal": ["平时加班", "平时", "工作日加班", "平时加班小时"],
    "ot_weekend": ["周末加班", "周末", "休息日加班", "周末加班小时"],
    "ot_holiday": ["法定节假日加班", "法定加班", "节假日加班", "法定节假日加班小时"],
    "night_pay": ["夜班补贴", "夜班津贴", "夜补"],
    "meal": ["餐费", "伙食费", "餐补"],
    "comp_time": ["存休时间", "存休", "调休工时", "调休时间"],
}

LEAVE_ALIASES = {
    "eid": ["工号", "员工编号", "员工工号", "人员编号"],
    "name": ["姓名", "员工姓名"],
    "type": ["请假类型", "假别", "类型"],
    "start": ["开始日期", "开始时间", "起始日期", "请假开始日期"],
    "end": ["结束日期", "结束时间", "终止日期", "请假结束日期"],
    "hours": ["请假时长", "时长", "请假小时", "时长(小时)", "请假时长(小时)", "小时数"],
    "status": ["状态", "审批状态"],
}

ROSTER_ALIASES = {
    "eid": ["工号", "员工编号", "员工工号", "人员编号"],
    "name": ["姓名", "员工姓名"],
    "dept": ["组织名称", "部门", "部门名称"],
    "hire": ["入职日期", "入职时间"],
    "leave": ["离职日期", "离职时间"],
}

REQUIRED_COLS = ["eid", "date", "attendance"]


def norm(v):
    if v is None:
        return ""
    return str(v).strip()


def parse_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        try:
            return (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=float(v))).date()
        except Exception:
            return None
    s = norm(v)
    if not s:
        return None
    m = re.match(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", s)
    if m:
        try:
            return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = re.match(r"^(\d{4})(\d{2})(\d{2})$", s)
    if m:
        try:
            return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def parse_time(v):
    """返回当天分钟数；次日时间加 1440。无法解析返回 None。"""
    if v is None or v == "":
        return None
    if isinstance(v, datetime.datetime):
        return v.hour * 60 + v.minute
    if isinstance(v, datetime.time):
        return v.hour * 60 + v.minute
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        frac = float(v) % 1
        return int(round(frac * 1440)) % 1440
    s = norm(v)
    if not s:
        return None
    nxt = s.startswith("+") or s.startswith("＋") or s.startswith("次日")
    s = s.lstrip("+＋").replace("次日", "").strip()
    m = re.match(r"^(\d{1,2})[:：](\d{1,2})", s)
    if not m:
        return None
    return int(m.group(1)) * 60 + int(m.group(2)) + (1440 if nxt else 0)


def fmt_time(m):
    if m is None:
        return ""
    if m >= 1440:
        m2 = m - 1440
        return "+%02d:%02d" % (m2 // 60, m2 % 60)
    return "%02d:%02d" % (m // 60, m % 60)


def parse_num(v):
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = norm(v).replace(",", "").replace("，", "")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def num0(v):
    x = parse_num(v)
    return 0.0 if x is None else x


def read_table(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        ws = wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    elif ext == ".csv":
        rows = None
        for enc in ("utf-8-sig", "utf-8", "gbk", "gb18030"):
            try:
                with open(path, encoding=enc, newline="") as f:
                    rows = [r for r in csv.reader(f)]
                break
            except UnicodeDecodeError:
                continue
        if rows is None:
            raise RuntimeError("CSV 编码无法识别，请另存为 UTF-8 或 xlsx")
    else:
        raise RuntimeError("仅支持 .xlsx / .xlsm / .csv 文件：" + path)
    while rows and all(v is None or norm(v) == "" for v in rows[-1]):
        rows.pop()
    if not rows:
        return [], []
    headers = [norm(h) for h in rows[0]]
    return headers, rows[1:]


def pick_col(headers, aliases):
    hs = [re.sub(r"\s+", "", h) for h in headers]
    for a in aliases:
        for i, h in enumerate(hs):
            if h == a:
                return i
    for a in aliases:
        for i, h in enumerate(hs):
            if a and a in h:
                return i
    return None


def detect_columns(headers):
    cols = {}
    for key, aliases in ALIASES.items():
        cols[key] = pick_col(headers, aliases)
    # 打卡列：按出现顺序配对
    pairs = []
    pending = None
    for i, h in enumerate(headers):
        hh = re.sub(r"\s+", "", h)
        if not hh:
            continue
        is_in = bool(re.match(r"^(上班|签到|上班打卡|签到时间)(\d+)?$", hh))
        is_out = bool(re.match(r"^(下班|签退|下班打卡|签退时间)(\d+)?$", hh))
        if is_in:
            if pending is not None:
                pairs.append((pending, None))
            pending = i
        elif is_out and pending is not None:
            pairs.append((pending, i))
            pending = None
    if pending is not None:
        pairs.append((pending, None))
    cols["punch_pairs"] = pairs
    return cols


def load_config(path):
    cfg = dict(DEFAULT_CONFIG)
    if path and os.path.exists(path):
        with open(path, encoding="utf-8-sig") as f:
            user = json.load(f)
        for k, v in user.items():
            if isinstance(v, dict) and isinstance(cfg.get(k), dict):
                merged = dict(cfg[k])
                merged.update(v)
                cfg[k] = merged
            else:
                cfg[k] = v
    return cfg


class Anomalies:
    LEVEL_ORDER = {"错误": 0, "警告": 1, "提示": 2}

    def __init__(self):
        self.items = []

    def add(self, level, typ, msg, eid="", name="", date="", row=""):
        self.items.append({
            "级别": level, "类型": typ, "工号": eid, "姓名": name,
            "日期": date, "行号": row, "说明": msg,
        })

    def counts(self):
        c = {"错误": 0, "警告": 0, "提示": 0}
        for it in self.items:
            c[it["级别"]] = c.get(it["级别"], 0) + 1
        return c


def day_type(d, calendar, cfg):
    iso = d.isoformat()
    if iso in set(cfg.get("法定节假日") or []):
        return "法定节假日"
    cal = norm(calendar)
    if cal:
        if any(k in cal for k in ("节假日", "法定")):
            return "法定节假日"
        if any(k in cal for k in ("休息", "休", "周末")):
            return "休息日"
        if any(k in cal for k in ("工作", "班")):
            return "工作日"
    # 没有行事历时按周一至周五 / 周六周日判断
    return "休息日" if d.weekday() >= 5 else "工作日"


def week_key(d):
    iso = d.isocalendar()
    return (iso[0], iso[1])


def read_leave(path):
    headers, body = read_table(path)
    idx = {k: pick_col(headers, v) for k, v in LEAVE_ALIASES.items()}
    out = []
    for n, r in enumerate(body, start=2):
        def g(k):
            i = idx.get(k)
            return r[i] if i is not None and i < len(r) else None
        eid = norm(g("eid"))
        if not eid:
            continue
        sd = parse_date(g("start"))
        ed = parse_date(g("end")) or sd
        out.append({
            "row": n, "eid": eid, "name": norm(g("name")),
            "type": norm(g("type")), "start": sd, "end": ed,
            "hours": parse_num(g("hours")), "status": norm(g("status")),
        })
    return out


def read_roster(path):
    headers, body = read_table(path)
    idx = {k: pick_col(headers, v) for k, v in ROSTER_ALIASES.items()}
    out = {}
    for r in body:
        def g(k):
            i = idx.get(k)
            return r[i] if i is not None and i < len(r) else None
        eid = norm(g("eid"))
        if not eid:
            continue
        out[eid] = {
            "name": norm(g("name")), "dept": norm(g("dept")),
            "hire": parse_date(g("hire")), "leave": parse_date(g("leave")),
        }
    return out


def validate(att_path, leave_path=None, roster_path=None, config_path=None, out_dir=None, ym=None):
    cfg = load_config(config_path)
    headers, body = read_table(att_path)
    cols = detect_columns(headers)
    missing = [k for k in REQUIRED_COLS if cols.get(k) is None]
    if missing:
        cn = {"eid": "工号", "date": "日期", "attendance": "出勤小时"}
        raise RuntimeError("考勤日报缺少必需列：" + "、".join(cn[m] for m in missing) + "；现有列：" + "、".join(headers))

    an = Anomalies()
    records = []
    raw_rows = []

    for n, r in enumerate(body, start=2):
        def g(k):
            i = cols.get(k)
            return r[i] if i is not None and i < len(r) else None

        eid = norm(g("eid"))
        name = norm(g("name"))
        d = parse_date(g("date"))
        att = parse_num(g("attendance"))
        otn = num0(g("ot_normal"))
        otw = num0(g("ot_weekend"))
        oth = num0(g("ot_holiday"))
        night = num0(g("night_pay"))
        meal = num0(g("meal"))
        comp = num0(g("comp_time"))
        punches = []
        for (ci, co) in cols["punch_pairs"]:
            tin = parse_time(r[ci]) if ci is not None and ci < len(r) else None
            tout = parse_time(r[co]) if co is not None and co < len(r) else None
            if tin is not None or tout is not None:
                punches.append((tin, tout))
        rec = {
            "row": n, "eid": eid, "name": name, "date": d, "raw": list(r),
            "dept": norm(g("dept")), "title": norm(g("title")), "shift": norm(g("shift")),
            "calendar": norm(g("calendar")), "attendance": att,
            "ot_normal": otn, "ot_weekend": otw, "ot_holiday": oth,
            "night_pay": night, "meal": meal, "comp_time": comp,
            "punches": punches,
        }
        records.append(rec)
        raw_rows.append(list(r))

        if not eid:
            an.add("错误", "工号缺失", "该行没有工号", eid, name, d.isoformat() if d else "", n)
        if d is None:
            an.add("错误", "日期非法", "日期为空或无法解析", eid, name, "", n)
        if att is None:
            an.add("警告", "出勤小时缺失", "出勤小时为空或不是数字", eid, name, d.isoformat() if d else "", n)
        else:
            if att < 0 or att > 24:
                an.add("错误", "出勤小时越界", "出勤小时=%s，应在 0~24 之间" % att, eid, name, d.isoformat() if d else "", n)
            if att + otn + otw + oth > 24.0001:
                an.add("错误", "单日总工时越界", "出勤+加班=%.2f，超过 24 小时" % (att + otn + otw + oth), eid, name, d.isoformat() if d else "", n)
            elif att + otn + otw + oth > float(cfg.get("日最大总工时", 12)) + 0.0001:
                an.add("警告", "单日总工时偏高", "出勤+加班=%.2f，超过配置上限 %.1f" % (att + otn + otw + oth, float(cfg.get("日最大总工时", 12))), eid, name, d.isoformat() if d else "", n)
        for k, label in (("ot_normal", "平时加班"), ("ot_weekend", "周末加班"), ("ot_holiday", "法定节假日加班")):
            v = rec[k]
            if v < 0:
                an.add("错误", "加班工时为负", "%s=%s" % (label, v), eid, name, d.isoformat() if d else "", n)
        if night < 0 or meal < 0:
            an.add("错误", "金额为负", "夜班补贴或餐费为负数", eid, name, d.isoformat() if d else "", n)

        # 打卡检查
        pc = sum(1 for p in punches for t in p if t is not None)
        if att is not None and att > 0 and pc == 0:
            an.add("警告", "有出勤无打卡", "出勤 %.1fh 但没有任何打卡记录" % att, eid, name, d.isoformat() if d else "", n)
        if att is not None and att == 0 and pc > 0:
            an.add("警告", "无出勤有打卡", "出勤 0h 但存在打卡记录", eid, name, d.isoformat() if d else "", n)
        if pc % 2 == 1:
            an.add("警告", "打卡未配对", "打卡次数为奇数（%d 次），存在未配对打卡" % pc, eid, name, d.isoformat() if d else "", n)
        for pi, (tin, tout) in enumerate(punches, start=1):
            if tin is not None and tout is not None and tin > tout:
                an.add("警告", "打卡顺序异常", "第 %d 对打卡上班 %s 晚于下班 %s" % (pi, fmt_time(tin), fmt_time(tout)), eid, name, d.isoformat() if d else "", n)
        prev_out = None
        for pi, (tin, tout) in enumerate(punches, start=1):
            if prev_out is not None and tin is not None and tin < prev_out:
                an.add("警告", "打卡时间段重叠", "第 %d 对上班 %s 早于上一段下班 %s" % (pi, fmt_time(tin), fmt_time(prev_out)), eid, name, d.isoformat() if d else "", n)
            if tout is not None:
                prev_out = tout

    # 重复行
    exact_dup_rows = set()
    seen_exact = {}
    groups = defaultdict(list)
    for rec in records:
        if rec["eid"] and rec["date"]:
            groups[(rec["eid"], rec["date"])].append(rec)
    for key, recs in groups.items():
        if len(recs) > 1:
            first = recs[0]
            for other in recs[1:]:
                if other["raw"] == first["raw"]:
                    exact_dup_rows.add(other["row"])
                    an.add("提示", "完全重复行", "同一员工同一天存在完全相同的重复行，清洗时已去重", other["eid"], other["name"], other["date"].isoformat(), other["row"])
                else:
                    an.add("警告", "同人同日多条记录", "同一员工同一天有 %d 条内容不同的记录，请人工确认" % len(recs), other["eid"], other["name"], other["date"].isoformat(), other["row"])

    # 只保留非完全重复行用于统计
    kept = [r for r in records if r["row"] not in exact_dup_rows]

    # 加班规则 & 休息
    emp_weeks = defaultdict(lambda: {"days": set(), "ot": 0.0})
    emp_months = defaultdict(float)
    emp_dates = defaultdict(set)
    for rec in kept:
        if rec["date"] is None:
            continue
        dt = day_type(rec["date"], rec["calendar"], cfg)
        dstr = rec["date"].isoformat()
        if rec["ot_normal"] > 0 and dt != "工作日":
            an.add("警告", "加班日期类型异常", "平时加班填在%s" % dt, rec["eid"], rec["name"], dstr, rec["row"])
        if rec["ot_weekend"] > 0 and dt != "休息日":
            an.add("警告", "加班日期类型异常", "周末加班填在%s" % dt, rec["eid"], rec["name"], dstr, rec["row"])
        if rec["ot_holiday"] > 0 and cfg.get("法定节假日") and dt != "法定节假日":
            an.add("警告", "加班日期类型异常", "法定节假日加班填在%s" % dt, rec["eid"], rec["name"], dstr, rec["row"])
        wk = week_key(rec["date"])
        g = emp_weeks[(rec["eid"], wk)]
        worked = (rec["attendance"] or 0) > 0 or any(t is not None for p in rec["punches"] for t in p)
        if worked:
            g["days"].add(rec["date"])
            emp_dates[rec["eid"]].add(rec["date"])
        g["ot"] += rec["ot_normal"] + rec["ot_weekend"] + rec["ot_holiday"]
        emp_months[rec["eid"]] += rec["ot_normal"] + rec["ot_weekend"] + rec["ot_holiday"]

    wk_cap = float(cfg.get("周加班上限", 36))
    mo_cap = float(cfg.get("月加班上限", 36))
    max_work_days = 7 - int(cfg.get("每周最少休息天数", 1))
    for (eid, wk), g in emp_weeks.items():
        if g["ot"] > wk_cap + 0.0001:
            an.add("警告", "周加班超限", "第 %d 周加班合计 %.1fh，超过上限 %.1fh" % (wk[1], g["ot"], wk_cap), eid)
        if len(g["days"]) > max_work_days:
            an.add("警告", "周出勤天数过多", "第 %d 周出勤 %d 天，超过上限 %d 天" % (wk[1], len(g["days"]), max_work_days), eid)
    for eid, ot in emp_months.items():
        if ot > mo_cap + 0.0001:
            an.add("警告", "月加班超限", "本月加班合计 %.1fh，超过上限 %.1fh" % (ot, mo_cap), eid)
    # 连续工作天数
    limit = int(cfg.get("连续工作天数上限", 6))
    for eid, dates in emp_dates.items():
        ds = sorted(dates)
        if not ds:
            continue
        cur = 1
        start = ds[0]
        for i in range(1, len(ds)):
            if (ds[i] - ds[i - 1]).days == 1:
                cur += 1
            else:
                cur = 1
                start = ds[i]
            if cur > limit:
                an.add("警告", "连续工作天数超限", "从 %s 起连续工作 %d 天，超过上限 %d 天" % (start.isoformat(), cur, limit), eid, "", ds[i].isoformat())
                break

    # 夜班补贴校验（仅在配置了标准时）
    night_cfg = cfg.get("夜班") or {}
    night_codes = set(str(x) for x in (night_cfg.get("适用班制") or []))
    night_amount = night_cfg.get("补贴标准")
    if night_codes and night_amount is not None:
        min_h = float(night_cfg.get("最小时长", 8))
        for rec in kept:
            if rec["date"] is None:
                continue
            qualifies = rec["shift"] in night_codes and (rec["attendance"] or 0) >= min_h
            expected = float(night_amount) if qualifies else 0.0
            if abs(rec["night_pay"] - expected) > 0.01:
                an.add("警告", "夜班补贴金额异常", "按配置应为 %.2f，实际填报 %.2f" % (expected, rec["night_pay"]), rec["eid"], rec["name"], rec["date"].isoformat(), rec["row"])

    # 请假核对
    leave_records = read_leave(leave_path) if leave_path else []
    leave_days = defaultdict(set)  # (eid, date) -> set(types)
    leave_summary = []
    if leave_path:
        att_by_key = {(r["eid"], r["date"]): r for r in kept if r["eid"] and r["date"]}
        all_eids = {r["eid"] for r in kept if r["eid"]}
        for lv in leave_records:
            eid = lv["eid"]
            if eid not in all_eids:
                an.add("警告", "请假人员不在考勤表", "请假记录中的工号在考勤日报中找不到", eid, lv["name"], "", lv["row"])
                leave_summary.append([eid, lv["name"], lv["type"], lv["start"], lv["end"], 0, 0, "工号不在考勤日报"])
                continue
            if lv["start"] is None:
                an.add("警告", "请假日期非法", "请假开始日期为空或无法解析", eid, lv["name"], "", lv["row"])
                continue
            sd, ed = lv["start"], lv["end"] or lv["start"]
            if ed < sd:
                an.add("警告", "请假日期区间异常", "结束日期早于开始日期", eid, lv["name"], sd.isoformat(), lv["row"])
                continue
            total_days = (ed - sd).days + 1
            conflict = 0
            cur = sd
            while cur <= ed:
                leave_days[(eid, cur)].add(lv["type"] or "请假")
                rec = att_by_key.get((eid, cur))
                if rec is None:
                    an.add("警告", "请假日无考勤记录", "请假日期在考勤日报中找不到对应行", eid, lv["name"], cur.isoformat(), lv["row"])
                else:
                    has_punch = any(t is not None for p in rec["punches"] for t in p)
                    if (rec["attendance"] or 0) > 0 or has_punch:
                        conflict += 1
                        an.add("警告", "请假期间仍有出勤", "请假类型=%s，但当天出勤 %.1fh / 有打卡" % (lv["type"] or "请假", rec["attendance"] or 0), eid, lv["name"], cur.isoformat(), rec["row"])
                cur += datetime.timedelta(days=1)
            leave_summary.append([eid, lv["name"], lv["type"], sd.isoformat(), ed.isoformat(), total_days, conflict, "有冲突" if conflict else "正常"])

        # 工作日无出勤且无请假
        for rec in kept:
            if rec["date"] is None or not rec["eid"]:
                continue
            dt = day_type(rec["date"], rec["calendar"], cfg)
            has_punch = any(t is not None for p in rec["punches"] for t in p)
            if dt == "工作日" and (rec["attendance"] or 0) == 0 and not has_punch and (rec["eid"], rec["date"]) not in leave_days:
                an.add("警告", "工作日无出勤无请假", "工作日既无出勤也无请假记录", rec["eid"], rec["name"], rec["date"].isoformat(), rec["row"])

    # 花名册核对
    roster = read_roster(roster_path) if roster_path else {}
    if roster_path:
        att_eids = {r["eid"] for r in kept if r["eid"]}
        for eid in sorted(att_eids - set(roster)):
            an.add("警告", "花名册无此人", "考勤日报中的工号不在花名册中", eid)
        for eid, info in roster.items():
            if eid not in att_eids:
                an.add("警告", "花名册人员无考勤", "花名册中的员工本月没有任何考勤记录", eid, info["name"])
            elif info["name"]:
                names = {r["name"] for r in kept if r["eid"] == eid and r["name"]}
                if names and info["name"] not in names:
                    an.add("提示", "姓名不一致", "花名册姓名=%s，考勤日报姓名=%s" % (info["name"], "/".join(sorted(names))), eid, info["name"])

    # 汇总
    emp = {}
    for rec in kept:
        e = emp.setdefault(rec["eid"], {
            "eid": rec["eid"], "name": rec["name"], "dept": rec["dept"],
            "days": set(), "att": 0.0, "otn": 0.0, "otw": 0.0, "oth": 0.0,
            "night": 0.0, "meal": 0.0, "comp": 0.0, "anom": 0,
        })
        if rec["name"] and not e["name"]:
            e["name"] = rec["name"]
        if rec["dept"] and not e["dept"]:
            e["dept"] = rec["dept"]
        if rec["date"] is not None:
            e["days"].add(rec["date"])
        e["att"] += rec["attendance"] or 0
        e["otn"] += rec["ot_normal"]
        e["otw"] += rec["ot_weekend"]
        e["oth"] += rec["ot_holiday"]
        e["night"] += rec["night_pay"]
        e["meal"] += rec["meal"]
        e["comp"] += rec["comp_time"]

    for it in an.items:
        if it["工号"] in emp:
            emp[it["工号"]]["anom"] += 1

    dates = sorted({r["date"] for r in kept if r["date"]})
    if ym:
        y, m = [int(x) for x in str(ym).split("-")[:2]]
    elif dates:
        y, m = dates[0].year, dates[0].month
    else:
        y, m = datetime.date.today().year, datetime.date.today().month

    if out_dir is None:
        out_dir = os.path.join(os.path.dirname(os.path.abspath(att_path)), "产出_考勤校验_%04d%02d" % (y, m))
    os.makedirs(out_dir, exist_ok=True)

    cleaned_path = os.path.join(out_dir, "考勤日报_清洗后.xlsx")
    report_path = os.path.join(out_dir, "考勤校验报告.xlsx")

    write_cleaned(cleaned_path, headers, kept, exact_dup_rows, cols)
    write_report(report_path, y, m, len(body), len(kept), len(emp), kept, emp, an, cfg, leave_summary, leave_path, roster_path)

    counts = an.counts()
    summary = {
        "期间": "%04d-%02d" % (y, m),
        "原始行数": len(body),
        "清洗后行数": len(kept),
        "员工数": len(emp),
        "出勤工时合计": round(sum(e["att"] for e in emp.values()), 2),
        "平时加班合计": round(sum(e["otn"] for e in emp.values()), 2),
        "周末加班合计": round(sum(e["otw"] for e in emp.values()), 2),
        "法定加班合计": round(sum(e["oth"] for e in emp.values()), 2),
        "夜班补贴合计": round(sum(e["night"] for e in emp.values()), 2),
        "餐费合计": round(sum(e["meal"] for e in emp.values()), 2),
        "存休合计": round(sum(e["comp"] for e in emp.values()), 2),
        "错误": counts.get("错误", 0),
        "警告": counts.get("警告", 0),
        "提示": counts.get("提示", 0),
        "清洗后文件": cleaned_path,
        "校验报告": report_path,
    }
    return summary, an.items, emp


def write_cleaned(path, headers, kept, exact_dup_rows, cols):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "清洗后日报"
    ws.append(headers)
    for rec in kept:
        r = list(rec["raw"])
        # 规范化日期列
        di = cols.get("date")
        if di is not None and di < len(r) and rec["date"] is not None:
            r[di] = rec["date"].isoformat()
        # 规范化打卡列
        for (ci, co) in cols["punch_pairs"]:
            if ci is not None and ci < len(r) and r[ci] not in (None, ""):
                t = parse_time(r[ci])
                r[ci] = fmt_time(t) if t is not None else r[ci]
            if co is not None and co < len(r) and r[co] not in (None, ""):
                t = parse_time(r[co])
                r[co] = fmt_time(t) if t is not None else r[co]
        ws.append(r)
    style_sheet(ws)

    ws2 = wb.create_sheet("清洗日志")
    ws2.append(["项目", "数量/说明"])
    ws2.append(["原始数据行数", len(kept) + len(exact_dup_rows)])
    ws2.append(["完全重复行去重数", len(exact_dup_rows)])
    ws2.append(["去重行号", "、".join(str(x) for x in sorted(exact_dup_rows))])
    ws2.append(["日期格式", "统一规范为 YYYY-MM-DD 文本"])
    ws2.append(["打卡时间格式", "统一规范为 HH:MM，次日时间以 + 开头"])
    ws2.append(["未改动内容", "出勤小时、加班、夜班补贴、餐费、存休等原始数值均未修改"])
    style_sheet(ws2)
    wb.save(path)


def write_report(path, y, m, raw_count, kept_count, emp_count, kept, emp, an, cfg, leave_summary, leave_path, roster_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "概览"
    counts = an.counts()
    ws.append(["%04d年%02d月 考勤日报校验报告" % (y, m)])
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:B1")
    ws.append([])
    rows = [
        ("原始数据行数", raw_count),
        ("清洗后行数", kept_count),
        ("员工人数", emp_count),
        ("出勤工时合计", round(sum(e["att"] for e in emp.values()), 2)),
        ("平时加班合计", round(sum(e["otn"] for e in emp.values()), 2)),
        ("周末加班合计", round(sum(e["otw"] for e in emp.values()), 2)),
        ("法定节假日加班合计", round(sum(e["oth"] for e in emp.values()), 2)),
        ("夜班补贴合计", round(sum(e["night"] for e in emp.values()), 2)),
        ("餐费合计", round(sum(e["meal"] for e in emp.values()), 2)),
        ("存休时间合计", round(sum(e["comp"] for e in emp.values()), 2)),
        ("错误数", counts.get("错误", 0)),
        ("警告数", counts.get("警告", 0)),
        ("提示数", counts.get("提示", 0)),
        ("请假管理文件", "已读取" if leave_path else "未提供（跳过请假核对）"),
        ("花名册文件", "已读取" if roster_path else "未提供（跳过花名册核对）"),
        ("校验说明", "本报告只做校验与提示，不修改真实出勤/加班数据；请逐条人工确认。"),
    ]
    for k, v in rows:
        ws.append([k, v])
    style_sheet(ws)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 80

    ws2 = wb.create_sheet("异常明细")
    ws2.append(["级别", "类型", "工号", "姓名", "日期", "行号", "说明"])
    order = {"错误": 0, "警告": 1, "提示": 2}
    for it in sorted(an.items, key=lambda x: (order.get(x["级别"], 9), x["工号"], x["日期"])):
        ws2.append([it["级别"], it["类型"], it["工号"], it["姓名"], it["日期"], it["行号"], it["说明"]])
    style_sheet(ws2)
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = ws2.dimensions
    fills = {"错误": "FFC7CE", "警告": "FFEB9C", "提示": "DDEBF7"}
    for row in ws2.iter_rows(min_row=2, max_row=ws2.max_row):
        lv = row[0].value
        if lv in fills:
            row[0].fill = PatternFill("solid", fgColor=fills[lv])
    for col, w in zip("ABCDEFG", [8, 18, 12, 12, 12, 8, 70]):
        ws2.column_dimensions[col].width = w

    ws3 = wb.create_sheet("员工汇总")
    ws3.append(["工号", "姓名", "部门", "出勤天数", "出勤工时", "平时加班", "周末加班", "法定加班", "夜班补贴", "餐费", "存休时间", "异常数"])
    for e in sorted(emp.values(), key=lambda x: x["eid"]):
        ws3.append([e["eid"], e["name"], e["dept"], len(e["days"]), round(e["att"], 2), round(e["otn"], 2),
                    round(e["otw"], 2), round(e["oth"], 2), round(e["night"], 2), round(e["meal"], 2),
                    round(e["comp"], 2), e["anom"]])
    style_sheet(ws3)
    ws3.freeze_panes = "A2"
    ws3.auto_filter.ref = ws3.dimensions
    for col, w in zip("ABCDEFGHIJKL", [12, 12, 16, 10, 10, 10, 10, 10, 10, 10, 10, 8]):
        ws3.column_dimensions[col].width = w

    ws4 = wb.create_sheet("每日汇总")
    ws4.append(["日期", "类型", "出勤人数", "出勤工时", "平时加班", "周末加班", "法定加班", "异常数"])
    daily = defaultdict(lambda: {"n": 0, "att": 0.0, "otn": 0.0, "otw": 0.0, "oth": 0.0, "dt": ""})
    for rec in kept:
        if rec["date"] is None:
            continue
        d = rec["date"].isoformat()
        x = daily[d]
        x["dt"] = day_type(rec["date"], rec["calendar"], cfg)
        x["n"] += 1
        x["att"] += rec["attendance"] or 0
        x["otn"] += rec["ot_normal"]
        x["otw"] += rec["ot_weekend"]
        x["oth"] += rec["ot_holiday"]
    for d in sorted(daily):
        x = daily[d]
        ws4.append([d, x["dt"], x["n"], round(x["att"], 2), round(x["otn"], 2), round(x["otw"], 2), round(x["oth"], 2), ""])
    style_sheet(ws4)
    ws4.freeze_panes = "A2"
    for col, w in zip("ABCDEFGH", [12, 12, 10, 10, 10, 10, 10, 8]):
        ws4.column_dimensions[col].width = w

    if leave_path:
        ws5 = wb.create_sheet("请假核对")
        ws5.append(["工号", "姓名", "请假类型", "开始日期", "结束日期", "覆盖天数", "冲突天数", "结论"])
        for r in leave_summary:
            ws5.append(r)
        style_sheet(ws5)
        ws5.freeze_panes = "A2"
        for col, w in zip("ABCDEFGH", [12, 12, 12, 12, 12, 10, 10, 20]):
            ws5.column_dimensions[col].width = w

    ws6 = wb.create_sheet("配置说明")
    ws6.append(["配置项", "当前值"])
    for k in ("标准日工时", "标准周工时", "日最大总工时", "周加班上限", "月加班上限", "每周最少休息天数", "连续工作天数上限", "法定节假日", "夜班"):
        v = cfg.get(k)
        if isinstance(v, (list, dict)):
            v = json.dumps(v, ensure_ascii=False)
        ws6.append([k, v])
    ws6.append(["说明", "以上为本次运行实际使用的阈值；可在配置文件中修改后重跑。"])
    style_sheet(ws6)
    ws6.column_dimensions["A"].width = 24
    ws6.column_dimensions["B"].width = 80

    wb.save(path)


def style_sheet(ws):
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E79")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows():
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)
