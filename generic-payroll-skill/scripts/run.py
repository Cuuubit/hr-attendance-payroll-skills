# -*- coding: utf-8 -*-
"""命令行入口：工资表核算与校验（通用版）

用法：
  python scripts/run.py --config config/配置.json
"""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from payroll_calc import MissingInputs, run  # noqa: E402


def main():
    ap = argparse.ArgumentParser(description="工资表核算与校验（通用版）")
    ap.add_argument("--config", required=True, help="配置文件路径（JSON）")
    a = ap.parse_args()

    if not os.path.exists(a.config):
        print("错误：配置文件不存在：%s" % a.config, file=sys.stderr)
        sys.exit(2)

    try:
        summary, pending = run(a.config)
    except MissingInputs as e:
        print("缺少必需资料，未开始计算：", file=sys.stderr)
        for it in e.items:
            print("  - %s：%s（%s）" % (it["项目"], it["影响"], it["建议"]), file=sys.stderr)
        print("已生成「待补清单.xlsx」，请补齐资料后重跑。", file=sys.stderr)
        sys.exit(2)
    except Exception as e:
        print("运行失败：%s" % e, file=sys.stderr)
        sys.exit(2)

    print("\n=========== 工资表核算完成 ===========")
    for k in ("期间", "员工数", "已计算人数", "未计算人数", "出勤工时合计", "计薪工时合计",
              "应付合计", "社保个人合计", "公积金个人合计", "个税合计", "代扣合计", "实发合计", "待补项数"):
        print("%s：%s" % (k, summary[k]))
    print("标准工时说明：%s" % summary["标准工时说明"])
    print("输出文件：%s" % summary["输出文件"])
    if pending:
        print("\n待补/未计算事项（共 %d 项）：" % len(pending))
        for it in pending[:12]:
            print("  - %s：%s" % (it["项目"], it["影响"]))
        if len(pending) > 12:
            print("  ... 其余见输出文件的「待补清单」表")
    print("\n提示：本工具不生成身份证号、银行卡号、公积金账号或历史个税；缺数据一律留空并列入待补清单，请补齐真实资料后重跑。")


if __name__ == "__main__":
    main()
