# -*- coding: utf-8 -*-
"""
工资表核算与校验（通用版）

原则：
- 只使用用户上传的真实考勤、请假、花名册、薪资标准与用户自己的规则配置；
- 不内置任何公司/地区/薪资档位；不自动生成身份证号、银行卡号、公积金账号、历史个税；
- 缺少必需资料或规则时，输出「待补清单」并停止/标注未计算，不编造数据。
"""
import csv
import datetime
import json
import os
import re
from collections import defaultdict

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- 读取工具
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
            raise RuntimeError("CSV 编码无法识别，请另存为 UTF-8 或 xlsx：" + path)
    else:
        raise RuntimeError("仅支持 .xlsx / .xlsm / .csv：" + path)
    while rows and all(v is None or norm(v) == "" for v in rows[-1]):
        rows.pop()
    if not rows:
        return [], []
    return [norm(h) for h in rows[0]], rows[1:]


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


def to_records(path, aliases, required=None, label=""):
    headers, body = read_table(path)
    idx = {k: pick_col(headers, v) for k, v in aliases.items()}
    if required:
        miss = [k for k in required if idx.get(k) is None]
        if miss:
            cn = {k: (aliases[k][0] if aliases.get(k) else k) for k in miss}
            raise RuntimeError("%s缺少必需列：%s；现有列：%s" % (label, "、".join(cn[m] for m in miss), "、".join(headers)))
    out = []
    for n, r in enumerate(body, start=2):
        def g(k):
            i = idx.get(k)
            return r[i] if i is not None and i < len(r) else None
        rec = {k: g(k) for k in aliases}
        rec["_row"] = n
        out.append(rec)
    return out


# ---------------------------------------------------------------- 列别名
ATT_ALIASES = {
    "eid": ["工号", "员工编号", "员工工号", "职工号", "人员编号"],
    "name": ["姓名", "员工姓名"],
    "date": ["日期", "考勤日期", "打卡日期"],
    "dept": ["组织名称", "部门", "部门名称", "组织"],
    "calendar": ["行事历", "日期类型", "工作日/休息日", "日历"],
    "attendance": ["出勤小时", "出勤工时", "正班工时", "正班小时", "计薪工时", "正常工时"],
    "ot_normal": ["平时加班", "平时", "工作日加班"],
    "ot_weekend": ["周末加班", "周末", "休息日加班"],
    "ot_holiday": ["法定节假日加班", "法定加班", "节假日加班"],
    "night_pay": ["夜班补贴", "夜班津贴", "夜补"],
    "meal": ["餐费", "伙食费"],
    "comp_time": ["存休时间", "存休", "调休工时"],
}
ROSTER_ALIASES = {
    "eid": ["工号", "员工编号", "员工工号", "人员编号"],
    "name": ["姓名", "员工姓名"],
    "dept": ["组织名称", "部门", "部门名称"],
    "grade": ["职等", "职务等级", "职级", "等级"],
    "pay_type": ["计时方式", "薪资方式", "计薪方式", "工资类型"],
    "hire": ["入职日期", "入职时间"],
    "leave": ["离职日期", "离职时间"],
}
SALARY_ALIASES = {
    "eid": ["工号", "员工编号", "员工工号", "人员编号"],
    "grade": ["职等", "职务等级", "职级", "等级"],
    "base": ["标准工资", "基本工资", "月薪", "固定工资"],
    "post": ["岗位津贴", "岗位补贴", "职级津贴"],
    "perf": ["绩效基数", "绩效工资", "绩效奖金"],
    "attendance_bonus": ["全勤奖", "全勤奖金"],
    "hourly": ["时薪", "小时工资", "计时工资", "小时单价"],
    "other_allowance": ["其他补贴", "其他津贴", "补贴"],
}
MASTER_ALIASES = {
    "eid": ["工号", "员工编号", "员工工号", "人员编号"],
    "idcard": ["身份证号", "身份证号码", "证件号"],
    "bank": ["银行卡号", "工资卡号", "银行账号"],
}
TAX_ALIASES = {
    "eid": ["工号", "员工编号", "员工工号", "人员编号"],
    "income": ["累计收入", "累计工资收入", "累计应纳税所得额前收入"],
    "social": ["累计社保个人", "累计个人社保", "累计社保"],
    "fund": ["累计公积金个人", "累计个人公积金", "累计公积金"],
    "special": ["累计专项附加扣除", "累计专项附加", "专项附加扣除"],
    "tax_paid": ["累计已预扣税额", "累计已缴税额", "累计已预扣", "已预扣税额"],
    "months": ["累计减除费用月数", "任职月数", "累计月份", "已任职月数"],
}
UTIL_ALIASES = {
    "eid": ["工号", "员工编号", "员工工号", "人员编号"],
    "utility": ["个人实扣水电", "水电费", "个人水电", "实扣水电"],
}
LEAVE_ALIASES = {
    "eid": ["工号", "员工编号", "员工工号", "人员编号"],
    "type": ["请假类型", "假别", "类型"],
    "start": ["开始日期", "开始时间", "起始日期"],
    "end": ["结束日期", "结束时间", "终止日期"],
    "hours": ["请假时长", "时长", "请假小时", "时长(小时)", "请假时长(小时)"],
}

DEFAULT_CONFIG = {
    "期间": "auto",
    "文件": {},
    "薪资标准类型": "按员工",
    "规则": {
        "标准日工时": 8,
        "月计薪天数": 21.75,
        "加班倍数": {"平时": 1.5, "周末": 2.0, "法定": 3.0},
        "加班基数口径": "标准工资",
        "绩效按出勤折算": True,
        "全薪假类型": [],
        "当月标准工时": None,
        "社保": {"个人比例": None, "单位比例": None, "基数下限": None, "基数上限": None, "基数口径": "标准工资"},
        "公积金": {"个人比例": None, "单位比例": None, "基数下限": None, "基数上限": None, "基数口径": "标准工资"},
        "个税": {
            "起征点": 5000,
            "税率表": [
                [36000, 0.03, 0], [144000, 0.10, 2520], [300000, 0.20, 16920],
                [420000, 0.25, 31920], [660000, 0.30, 52920], [960000, 0.35, 85920],
                [999999999999, 0.45, 181920],
            ],
        },
        "全勤奖条件": "计薪工时>=标准工时",
    },
    "输出目录": "output",
}


def deep_merge(base, extra):
    out = dict(base)
    for k, v in (extra or {}).items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = v
    return out


def clamp(v, lo, hi):
    if lo is not None and v < lo:
        v = lo
    if hi is not None and v > hi:
        v = hi
    return v


def r2(x):
    return round(float(x) + 1e-9, 2)


def is_workday(d, calendar):
    cal = norm(calendar)
    if cal:
        if any(k in cal for k in ("节假日", "法定")):
            return False
        if any(k in cal for k in ("休息", "休", "周末")):
            return False
        if any(k in cal for k in ("工作", "班")):
            return True
    return d.weekday() < 5


class MissingInputs(Exception):
    def __init__(self, items):
        self.items = items
        super().__init__("缺少必需资料：" + "、".join(x["项目"] for x in items))


def load_config(path):
    with open(path, encoding="utf-8-sig") as f:
        user = json.load(f)
    cfg = deep_merge(DEFAULT_CONFIG, user)
    base = os.path.dirname(os.path.abspath(path))
    files = {}
    for k, v in (cfg.get("文件") or {}).items():
        if isinstance(v, str) and v and not os.path.isabs(v):
            v = os.path.normpath(os.path.join(base, v))
        files[k] = v
    cfg["文件"] = files
    out = cfg.get("输出目录") or "output"
    if not os.path.isabs(out):
        out = os.path.normpath(os.path.join(base, out))
    cfg["输出目录"] = out
    cfg["_config_dir"] = base
    return cfg


def write_pending(path, items, note=""):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "待补清单"
    ws.append(["项目", "影响", "建议"])
    for it in items:
        ws.append([it.get("项目", ""), it.get("影响", ""), it.get("建议", "")])
    if note:
        ws.append([])
        ws.append(["说明", note, ""])
    style_sheet(ws)
    for col, w in zip("ABC", [24, 60, 60]):
        ws.column_dimensions[col].width = w
    wb.save(path)


def style_sheet(ws, header_fill="1F4E79"):
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=header_fill)
        c.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows():
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)


def run(config_path):
    cfg = load_config(config_path)
    files = cfg.get("文件") or {}
    rules = cfg.get("规则") or {}
    out_dir = cfg["输出目录"]
    os.makedirs(out_dir, exist_ok=True)

    pending = []
    required = [("考勤日报", "无法统计出勤/加班"), ("花名册", "无法确认员工与职等/计时方式"), ("薪资标准", "无法计算工资")]
    missing_req = []
    for key, impact in required:
        p = files.get(key)
        if not p or not os.path.exists(p):
            item = {"项目": key, "影响": impact, "建议": "请上传 %s（xlsx/csv）并在配置中填写路径" % key}
            pending.append(item)
            missing_req.append(item)
    if missing_req:
        write_pending(os.path.join(out_dir, "待补清单.xlsx"), pending, "缺少必需资料，未开始计算。")
        raise MissingInputs(missing_req)

    # ---- 读取考勤
    att = to_records(files["考勤日报"], ATT_ALIASES, required=["eid", "date", "attendance"], label="考勤日报")
    # 去重：同一员工同一天且所有字段完全相同的行只保留一条（不修改任何数值）
    _seen = {}
    _deduped = []
    dup_count = 0
    for r in att:
        _key = tuple(norm(r.get(k)) for k in sorted(ATT_ALIASES.keys()))
        if _key in _seen:
            dup_count += 1
            continue
        _seen[_key] = True
        _deduped.append(r)
    att = _deduped
    _by_day = defaultdict(list)
    for r in att:
        _by_day[(norm(r["eid"]), norm(r["date"]))].append(r)
    dup_conflicts = [k for k, v in _by_day.items() if len(v) > 1]
    # ---- 读取花名册
    roster = {}
    for r in to_records(files["花名册"], ROSTER_ALIASES, required=["eid"], label="花名册"):
        eid = norm(r["eid"])
        if eid:
            roster[eid] = {
                "name": norm(r["name"]), "dept": norm(r["dept"]), "grade": norm(r["grade"]),
                "pay_type": norm(r["pay_type"]), "hire": parse_date(r["hire"]), "leave": parse_date(r["leave"]),
            }
    # ---- 读取薪资标准
    std_type = cfg.get("薪资标准类型", "按员工")
    salary_by_eid, salary_by_grade = {}, {}
    sal_rows = to_records(files["薪资标准"], SALARY_ALIASES, required=["eid"] if std_type == "按员工" else ["grade"], label="薪资标准")
    for r in sal_rows:
        d = {
            "base": parse_num(r["base"]) or 0.0, "post": parse_num(r["post"]) or 0.0,
            "perf": parse_num(r["perf"]) or 0.0, "attendance_bonus": parse_num(r["attendance_bonus"]) or 0.0,
            "hourly": parse_num(r["hourly"]), "other_allowance": parse_num(r["other_allowance"]) or 0.0,
        }
        if std_type == "按员工":
            eid = norm(r["eid"])
            if eid:
                salary_by_eid[eid] = d
        else:
            grade = norm(r["grade"])
            if grade:
                salary_by_grade[grade] = d

    # ---- 可选：员工主数据 / 个税历史 / 水电费 / 请假
    master = {}
    if files.get("员工主数据") and os.path.exists(files["员工主数据"]):
        for r in to_records(files["员工主数据"], MASTER_ALIASES, required=["eid"], label="员工主数据"):
            eid = norm(r["eid"])
            if eid:
                master[eid] = {"idcard": norm(r["idcard"]), "bank": norm(r["bank"])}
    else:
        pending.append({"项目": "员工主数据", "影响": "工资表中身份证号/银行卡号留空（不会自动生成）", "建议": "如需带出，请上传含工号、身份证号、银行卡号的员工主数据表"})

    tax_hist = {}
    if files.get("个税历史") and os.path.exists(files["个税历史"]):
        for r in to_records(files["个税历史"], TAX_ALIASES, required=["eid"], label="个税历史"):
            eid = norm(r["eid"])
            if eid:
                tax_hist[eid] = {
                    "income": parse_num(r["income"]) or 0.0, "social": parse_num(r["social"]) or 0.0,
                    "fund": parse_num(r["fund"]) or 0.0, "special": parse_num(r["special"]) or 0.0,
                    "tax_paid": parse_num(r["tax_paid"]) or 0.0, "months": int(parse_num(r["months"]) or 0),
                }
    else:
        pending.append({"项目": "个税历史", "影响": "个税无法按累计预扣法计算，工资表个税留空并标注「未计算」", "建议": "如需计算个税，请上传含累计收入、累计社保个人、累计公积金个人、累计专项附加扣除、累计已预扣税额、累计月数的个税历史表"})

    utility = {}
    if files.get("水电费") and os.path.exists(files["水电费"]):
        for r in to_records(files["水电费"], UTIL_ALIASES, required=["eid"], label="水电费"):
            eid = norm(r["eid"])
            if eid:
                utility[eid] = parse_num(r["utility"]) or 0.0
    else:
        pending.append({"项目": "水电费", "影响": "水电代扣按 0 处理", "建议": "如有水电代扣，请上传含工号、个人实扣水电的台账"})

    # 请假（可选，仅当配置了全薪假类型时计算全薪假工时）
    paid_leave_types = set(str(x) for x in (rules.get("全薪假类型") or []))
    paid_leave_hours = defaultdict(float)
    if files.get("请假管理") and os.path.exists(files["请假管理"]):
        for r in to_records(files["请假管理"], LEAVE_ALIASES, required=["eid"], label="请假管理"):
            eid = norm(r["eid"])
            ltype = norm(r["type"])
            if eid and ltype in paid_leave_types:
                h = parse_num(r["hours"])
                if h is None:
                    sd, ed = parse_date(r["start"]), parse_date(r["end"]) or parse_date(r["start"])
                    if sd and ed and ed >= sd:
                        h = (ed - sd).days + 1
                paid_leave_hours[eid] += h or 0.0
    else:
        pending.append({"项目": "请假管理", "影响": "无法核对请假，也无法计算全薪假工时（如有）", "建议": "如需核对请假或折算全薪假，请上传请假管理表"})

    # ---- 聚合考勤
    emp = {}
    dates = set()
    for r in att:
        eid = norm(r["eid"])
        d = parse_date(r["date"])
        if not eid:
            continue
        e = emp.setdefault(eid, {
            "eid": eid, "name": norm(r["name"]), "dept": norm(r["dept"]),
            "days": set(), "att": 0.0, "otn": 0.0, "otw": 0.0, "oth": 0.0,
            "night": 0.0, "meal": 0.0, "comp": 0.0,
        })
        if norm(r["name"]) and not e["name"]:
            e["name"] = norm(r["name"])
        if norm(r["dept"]) and not e["dept"]:
            e["dept"] = norm(r["dept"])
        if d:
            e["days"].add(d)
            dates.add(d)
        e["att"] += num0(r["attendance"])
        e["otn"] += num0(r["ot_normal"])
        e["otw"] += num0(r["ot_weekend"])
        e["oth"] += num0(r["ot_holiday"])
        e["night"] += num0(r["night_pay"])
        e["meal"] += num0(r["meal"])
        e["comp"] += num0(r["comp_time"])

    if not emp:
        pending.append({"项目": "考勤日报", "影响": "没有任何有效考勤记录", "建议": "请检查考勤日报是否包含工号、日期、出勤小时"})
        write_pending(os.path.join(out_dir, "待补清单.xlsx"), pending, "未读取到有效考勤记录，未开始计算。")
        raise MissingInputs([{"项目": "考勤日报", "影响": "无有效记录", "建议": "检查文件内容"}])

    # 期间
    period = cfg.get("期间", "auto")
    if isinstance(period, str) and period.lower() == "auto":
        ds = sorted(dates)
        y, m = ds[0].year, ds[0].month
    elif isinstance(period, str):
        mm = re.match(r"^(\d{4})[-/.](\d{1,2})", period.strip())
        if not mm:
            raise RuntimeError("配置「期间」格式应为 auto 或 YYYY-MM")
        y, m = int(mm.group(1)), int(mm.group(2))
    else:
        y, m = int(period[0]), int(period[1])
    month_days = [d for d in dates if d.year == y and d.month == m]

    # 标准工时
    std_day = float(rules.get("标准日工时", 8))
    std_hours = rules.get("当月标准工时")
    std_note = ""
    if std_hours is not None:
        std_hours = float(std_hours)
        std_note = "取配置「当月标准工时」= %.2f" % std_hours
    else:
        # 优先用行事历判断工作日
        cal_by_date = {}
        for r in att:
            d = parse_date(r["date"])
            if d and norm(r["calendar"]):
                cal_by_date[d] = norm(r["calendar"])
        if cal_by_date:
            work_dates = {d for d, c in cal_by_date.items() if is_workday(d, c)}
            std_hours = len(work_dates) * std_day
            std_note = "由考勤日报「行事历」识别工作日 %d 天 × %.1fh" % (len(work_dates), std_day)
        else:
            holidays = set(str(x) for x in (rules.get("法定节假日") or []))
            work_days = 0
            d = datetime.date(y, m, 1)
            while d.month == m:
                if d.weekday() < 5 and d.isoformat() not in holidays:
                    work_days += 1
                d += datetime.timedelta(days=1)
            std_hours = work_days * std_day
            std_note = "未提供行事历，按当月周一至周五 %d 天 × %.1fh 推算（可在配置中填写「当月标准工时」覆盖）" % (work_days, std_day)
    if std_hours <= 0:
        std_hours = 1.0
        std_note += "；标准工时异常，暂按 1 处理，请检查"

    # 规则参数
    month_pay_days = float(rules.get("月计薪天数", 21.75))
    mult = rules.get("加班倍数") or {}
    m_normal = float(mult.get("平时", 1.5))
    m_weekend = float(mult.get("周末", 2.0))
    m_holiday = float(mult.get("法定", 3.0))
    ot_base_mode = rules.get("加班基数口径", "标准工资")
    perf_prorate = bool(rules.get("绩效按出勤折算", True))
    si = rules.get("社保") or {}
    hf = rules.get("公积金") or {}
    tax_cfg = rules.get("个税") or {}
    tax_free = float(tax_cfg.get("起征点", 5000))
    tax_table = tax_cfg.get("税率表") or DEFAULT_CONFIG["规则"]["个税"]["税率表"]

    rows = []
    for eid in sorted(emp):
        e = emp[eid]
        info = roster.get(eid, {})
        name = info.get("name") or e["name"]
        dept = info.get("dept") or e["dept"]
        grade = info.get("grade", "")
        # 薪资标准
        sal = salary_by_eid.get(eid) if std_type == "按员工" else salary_by_grade.get(grade)
        pay_type_raw = info.get("pay_type", "")
        if not sal:
            rows.append({
                "eid": eid, "name": name, "dept": dept, "grade": grade, "pay_type": pay_type_raw,
                "std_hours": std_hours, "att": e["att"], "paid_leave": paid_leave_hours.get(eid, 0.0),
                "pay_hours": e["att"] + paid_leave_hours.get(eid, 0.0),
                "otn": e["otn"], "otw": e["otw"], "oth": e["oth"],
                "base_pay": None, "post_pay": None, "ot_pay": None, "perf_pay": None,
                "att_bonus": None, "night": e["night"], "other": None, "gross": None,
                "si_p": None, "si_u": None, "hf_p": None, "hf_u": None, "tax": None,
                "meal": e["meal"], "other_ded": utility.get(eid, 0.0), "ded_total": None, "net": None,
                "idcard": master.get(eid, {}).get("idcard", ""), "bank": master.get(eid, {}).get("bank", ""),
                "uncalc": "缺少薪资标准", "note": "未计算：薪资标准中找不到该员工/职等",
            })
            pending.append({"项目": "薪资标准：%s %s" % (eid, name), "影响": "该员工工资未计算", "建议": "请在薪资标准表中补充该员工（或对应职等）的标准工资/时薪等数据"})
            continue

        # 计时方式：优先花名册，其次看薪资标准是否只有时薪
        if pay_type_raw:
            pay_type = "时薪" if any(k in pay_type_raw for k in ("时薪", "计时", "小时", "时工")) else "月薪"
        elif sal.get("hourly") is not None and not sal.get("base"):
            pay_type = "时薪"
        else:
            pay_type = "月薪"

        pay_hours = e["att"] + paid_leave_hours.get(eid, 0.0)
        ratio = pay_hours / std_hours if std_hours else 0.0
        if pay_type == "时薪" and sal.get("hourly") is not None:
            base_pay = sal["hourly"] * pay_hours
        else:
            base_pay = sal["base"] * ratio
        post_pay = sal["post"] * ratio
        if perf_prorate:
            perf_pay = sal["perf"] * min(1.0, ratio)
        else:
            perf_pay = sal["perf"]
        att_bonus = sal["attendance_bonus"] if pay_hours >= std_hours - 1e-6 else 0.0
        ot_base = sal["base"] + (sal["post"] if ot_base_mode == "标准工资+岗位津贴" else 0.0)
        if pay_type == "时薪" and sal.get("hourly") is not None:
            hourly_base = sal["hourly"]
        else:
            hourly_base = ot_base / month_pay_days / std_day if month_pay_days and std_day else 0.0
        ot_pay = hourly_base * (m_normal * e["otn"] + m_weekend * e["otw"] + m_holiday * e["oth"])
        gross = base_pay + post_pay + perf_pay + att_bonus + ot_pay + e["night"] + sal["other_allowance"]

        # 社保 / 公积金
        def calc_insurance(c):
            rate_p = c.get("个人比例")
            if rate_p is None:
                return None, None
            base_src = c.get("基数口径", "标准工资")
            base_val = gross if base_src == "应发" else (sal["base"] + sal["post"])
            base_val = clamp(base_val, c.get("基数下限"), c.get("基数上限"))
            p = base_val * float(rate_p)
            u = base_val * float(c.get("单位比例")) if c.get("单位比例") is not None else None
            return r2(p), (r2(u) if u is not None else None)

        si_p, si_u = calc_insurance(si)
        hf_p, hf_u = calc_insurance(hf)

        # 个税（累计预扣法，需个税历史）
        tax = None
        tax_note = ""
        th = tax_hist.get(eid)
        if th and si_p is not None and hf_p is not None:
            cum_income = th["income"] + gross
            cum_si = th["social"] + si_p
            cum_hf = th["fund"] + hf_p
            cum_months = th["months"] + 1
            cum_taxable = max(0.0, cum_income - cum_si - cum_hf - tax_free * cum_months - th["special"])
            cum_tax = 0.0
            for limit, rate, quick in tax_table:
                if cum_taxable <= float(limit):
                    cum_tax = cum_taxable * float(rate) - float(quick)
                    break
            tax = r2(max(0.0, cum_tax - th["tax_paid"]))
        else:
            tax_note = "个税未计算（缺个税历史或社保/公积金未配置）"

        parts = [v for v in (si_p, hf_p, tax, e["meal"], utility.get(eid, 0.0)) if v is not None]
        ded_total = sum(parts)
        net = gross - ded_total
        uncalc = []
        if si_p is None:
            uncalc.append("社保")
        if hf_p is None:
            uncalc.append("公积金")
        if tax is None:
            uncalc.append("个税")
        rows.append({
            "eid": eid, "name": name, "dept": dept, "grade": grade, "pay_type": pay_type,
            "std_hours": std_hours, "att": e["att"], "paid_leave": paid_leave_hours.get(eid, 0.0),
            "pay_hours": pay_hours, "otn": e["otn"], "otw": e["otw"], "oth": e["oth"],
            "base_pay": r2(base_pay), "post_pay": r2(post_pay), "ot_pay": r2(ot_pay),
            "perf_pay": r2(perf_pay), "att_bonus": r2(att_bonus), "night": r2(e["night"]),
            "other": r2(sal["other_allowance"]), "gross": r2(gross),
            "si_p": si_p, "si_u": si_u, "hf_p": hf_p, "hf_u": hf_u, "tax": tax,
            "meal": r2(e["meal"]), "other_ded": r2(utility.get(eid, 0.0)),
            "ded_total": r2(ded_total), "net": r2(net),
            "idcard": master.get(eid, {}).get("idcard", ""), "bank": master.get(eid, {}).get("bank", ""),
            "uncalc": "、".join(uncalc), "note": tax_note,
        })

    # 未配置社保/公积金提醒
    if si.get("个人比例") is None:
        pending.append({"项目": "社保规则", "影响": "社保个人/单位金额未计算（工资表留空）", "建议": "请在配置「规则.社保」填写个人比例、单位比例、基数上下限与基数口径"})
    if hf.get("个人比例") is None:
        pending.append({"项目": "公积金规则", "影响": "公积金个人/单位金额未计算（工资表留空）", "建议": "请在配置「规则.公积金」填写个人比例、单位比例、基数上下限与基数口径"})

    # 写入工作簿
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "工资表"
    title = "%04d年%02d月 工资表（通用版）" % (y, m)
    ws.append([title])
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=29)
    headers = ["序号", "工号", "姓名", "部门", "职等", "计时方式", "标准工时", "出勤工时", "全薪假工时", "计薪工时",
               "标准工资折算", "岗位津贴折算", "平时加班", "周末加班", "法定加班", "加班费", "绩效", "全勤奖",
               "夜班补贴", "其他补贴", "应付合计", "社保个人", "社保单位", "公积金个人", "公积金单位", "个税",
               "餐费", "其他代扣", "代扣合计", "实发合计", "身份证号", "银行卡号", "未计算项", "备注"]
    ws.append(headers)
    for i, r in enumerate(rows, start=1):
        def v(x):
            return "" if x is None else x
        ws.append([i, r["eid"], r["name"], r["dept"], r["grade"], r["pay_type"], r2(r["std_hours"]), r2(r["att"]),
                   r2(r["paid_leave"]), r2(r["pay_hours"]), v(r["base_pay"]), v(r["post_pay"]), r2(r["otn"]), r2(r["otw"]),
                   r2(r["oth"]), v(r["ot_pay"]), v(r["perf_pay"]), v(r["att_bonus"]), v(r["night"]), v(r["other"]),
                   v(r["gross"]), v(r["si_p"]), v(r["si_u"]), v(r["hf_p"]), v(r["hf_u"]), v(r["tax"]), v(r["meal"]),
                   v(r["other_ded"]), v(r["ded_total"]), v(r["net"]), r["idcard"], r["bank"], r["uncalc"], r["note"]])
    # 合计行
    def s(key):
        vals = [r[key] for r in rows if r.get(key) is not None]
        return r2(sum(vals)) if vals else None
    total = ["合计", "", "", "", "", "", "", s("att"), s("paid_leave"), s("pay_hours"), s("base_pay"), s("post_pay"),
             s("otn"), s("otw"), s("oth"), s("ot_pay"), s("perf_pay"), s("att_bonus"), s("night"), s("other"),
             s("gross"), s("si_p"), s("si_u"), s("hf_p"), s("hf_u"), s("tax"), s("meal"), s("other_ded"),
             s("ded_total"), s("net"), "", "", "", ""]
    ws.append(total)
    style_sheet(ws)
    ws.freeze_panes = "C3"
    ws.auto_filter.ref = "A2:AH%d" % (2 + len(rows))
    widths = [6, 12, 12, 14, 8, 8, 8, 8, 8, 8, 11, 11, 8, 8, 8, 10, 9, 8, 9, 9, 11, 10, 10, 10, 10, 9, 8, 9, 10, 11, 18, 18, 14, 24]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # 校验报告
    ws2 = wb.create_sheet("校验报告")
    ws2.append(["项目", "结果", "说明"])
    checks = []
    n = len(rows)
    ok = sum(1 for r in rows if r["gross"] is not None)
    checks.append(("人数", "通过" if n == len(emp) else "异常", "工资表 %d 行 = 考勤日报去重员工 %d 人" % (n, len(emp))))
    checks.append(("重复记录", "警告" if (dup_count or dup_conflicts) else "通过",
                   "完全重复行已去重 %d 行；同一员工同一天内容不同的记录 %d 组%s" % (
                       dup_count, len(dup_conflicts),
                       ("：" + "、".join("%s/%s" % (a, b) for a, b in dup_conflicts[:10])) if dup_conflicts else "")))
    att_sum = r2(sum(e["att"] for e in emp.values()))
    pay_sum = r2(sum(r["pay_hours"] for r in rows))
    checks.append(("工时交叉", "通过" if abs(att_sum - sum(r["att"] for r in rows)) < 0.05 else "异常",
                   "考勤日报出勤合计 %.2fh；工资表出勤合计 %.2fh；计薪工时（含全薪假）%.2fh" % (att_sum, sum(r["att"] for r in rows), pay_sum)))
    bad = []
    for r in rows:
        if r["gross"] is None:
            continue
        parts = [r[k] for k in ("base_pay", "post_pay", "ot_pay", "perf_pay", "att_bonus", "night", "other") if r.get(k) is not None]
        if abs(sum(parts) - r["gross"]) > 0.02:
            bad.append(r["eid"])
        if r["net"] is not None and abs(r["gross"] - r["ded_total"] - r["net"]) > 0.02:
            bad.append(r["eid"])
    checks.append(("行级恒等式", "通过" if not bad else "异常", "应付=各分项之和；实发=应付-代扣" + ("；异常工号：" + "、".join(bad[:10]) if bad else "")))
    checks.append(("已计算人数", "提示" if ok < n else "通过", "已计算 %d 人；未计算 %d 人" % (ok, n - ok)))
    neg = [r["eid"] for r in rows if r["net"] is not None and r["net"] < 0]
    checks.append(("实发为负", "警告" if neg else "通过", "、".join(neg[:20]) if neg else "无"))
    low = [r["eid"] for r in rows if r["pay_hours"] < std_hours * 0.4]
    checks.append(("出勤明显偏低", "警告" if low else "通过", "、".join(low[:20]) if low else "无"))
    checks.append(("标准工时", "提示", std_note))
    checks.append(("缺数据/未计算", "警告" if pending else "通过", "见「待补清单」共 %d 项" % len(pending)))
    for c in checks:
        ws2.append(list(c))
    ws2.append([])
    ws2.append(["合计", "金额", ""])
    for label, key in (("应付合计", "gross"), ("社保个人", "si_p"), ("公积金个人", "hf_p"), ("个税", "tax"),
                       ("餐费", "meal"), ("其他代扣", "other_ded"), ("代扣合计", "ded_total"), ("实发合计", "net")):
        ws2.append([label, s(key)])
    style_sheet(ws2)
    ws2.column_dimensions["A"].width = 18
    ws2.column_dimensions["B"].width = 14
    ws2.column_dimensions["C"].width = 80

    # 待补清单
    ws3 = wb.create_sheet("待补清单")
    ws3.append(["项目", "影响", "建议"])
    for it in pending:
        ws3.append([it.get("项目", ""), it.get("影响", ""), it.get("建议", "")])
    style_sheet(ws3)
    ws3.column_dimensions["A"].width = 26
    ws3.column_dimensions["B"].width = 60
    ws3.column_dimensions["C"].width = 60

    out_path = os.path.join(out_dir, "%04d年%02d月工资表_通用版.xlsx" % (y, m))
    wb.save(out_path)

    summary = {
        "期间": "%04d-%02d" % (y, m),
        "员工数": n,
        "已计算人数": ok,
        "未计算人数": n - ok,
        "出勤工时合计": att_sum,
        "计薪工时合计": pay_sum,
        "应付合计": s("gross"),
        "社保个人合计": s("si_p"),
        "公积金个人合计": s("hf_p"),
        "个税合计": s("tax"),
        "代扣合计": s("ded_total"),
        "实发合计": s("net"),
        "待补项数": len(pending),
        "输出文件": out_path,
        "标准工时说明": std_note,
    }
    return summary, pending
