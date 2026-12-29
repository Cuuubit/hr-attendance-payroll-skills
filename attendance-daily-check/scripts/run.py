# -*- coding: utf-8 -*-
"""命令行入口：考勤日报校验与清洗（通用版）

用法：
  python scripts/run.py --att 考勤日报.xlsx [--leave 请假管理.xlsx] [--roster 花名册.xlsx]
                        [--config references/校验规则配置示例.json] [--out 输出目录] [--ym 2026-10]
"""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from attendance_check import validate  # noqa: E402


def main():
    ap = argparse.ArgumentParser(description="考勤日报校验与清洗（通用版，只校验不造假）")
    ap.add_argument("--att", required=True, help="考勤日报 xlsx/csv 路径")
    ap.add_argument("--leave", default=None, help="请假管理 xlsx/csv 路径（可选，用于核对请假冲突）")
    ap.add_argument("--roster", default=None, help="花名册 xlsx/csv 路径（可选，用于人员核对）")
    ap.add_argument("--config", default=None, help="校验规则配置 JSON（可选，不传使用通用默认值）")
    ap.add_argument("--out", default=None, help="输出目录（可选）")
    ap.add_argument("--ym", default=None, help="强制指定月份，如 2026-10（可选）")
    a = ap.parse_args()

    for p, label in ((a.att, "考勤日报"), (a.leave, "请假管理"), (a.roster, "花名册"), (a.config, "配置文件")):
        if p and not os.path.exists(p):
            print("错误：%s 文件不存在：%s" % (label, p), file=sys.stderr)
            sys.exit(2)

    try:
        summary, anomalies, emp = validate(
            att_path=a.att, leave_path=a.leave, roster_path=a.roster,
            config_path=a.config, out_dir=a.out, ym=a.ym,
        )
    except Exception as e:
        print("运行失败：%s" % e, file=sys.stderr)
        sys.exit(2)

    print("\n=========== 考勤日报校验完成 ===========")
    for k in ("期间", "原始行数", "清洗后行数", "员工数", "出勤工时合计", "平时加班合计",
              "周末加班合计", "法定加班合计", "夜班补贴合计", "餐费合计", "存休合计",
              "错误", "警告", "提示"):
        print("%s：%s" % (k, summary[k]))
    print("\n输出文件：")
    print("  清洗后日报：%s" % summary["清洗后文件"])
    print("  校验报告：%s" % summary["校验报告"])
    if anomalies:
        print("\n前 10 条异常：")
        for it in anomalies[:10]:
            print("  [%s] %s | %s %s %s | %s" % (it["级别"], it["类型"], it["工号"], it["姓名"], it["日期"], it["说明"]))
    print("\n提示：本工具只做校验与格式清洗，不补打卡、不生成出勤、不修改真实工时；请逐条人工确认异常。")


if __name__ == "__main__":
    main()
