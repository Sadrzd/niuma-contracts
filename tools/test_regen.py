# -*- coding: utf-8 -*-
"""回测：用 2026.10.27 堰桥灯项目的数据重新生成，并与原文件逐段比对。"""
import os
import sys
import tempfile
import difflib
from datetime import date

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

from core.docxfiller import dump_text
from core.models import Item, ProjectData
from core import generator

ORIG = r"G:\水务维修养护\维护\2026.10.27堰桥灯维修"
REF = os.path.join(ROOT, "_ref")

PAIRS = [
    ("2、核算申请单堰桥灯口.docx", "2、核算申请单堰桥灯口.docx"),
    (os.path.join(REF, "招标任务书.docx"), "3、招标任务书-河道养护-堰桥灯口.docx"),
    ("2026年堰桥灯口维修合同.docx", "2026年堰桥灯口维修合同.docx"),
    ("6、承诺书.docx", "6、承诺书.docx"),
    (os.path.join(REF, "承诺书7.docx"), "7、承诺书.docx"),
    (os.path.join(REF, "联合承诺8.docx"), "8、联合承诺.docx"),
    ("补充协议.docx", "补充协议.docx"),
    ("景观河道招标文件盖章申请.docx", "景观河道招标文件盖章申请.docx"),
]


def main():
    p = ProjectData(
        parent_name="景观河道绿化养管及水面保洁项目",
        project_name="2026年北运河（前进道-老米店闸）路灯灯泡维修工程",
        short_name="堰桥灯口",
        location_input="北运河（前进道-老米店闸）",
        contractor="天津宇珂电力工程有限公司",
        amount=6630,
        tax_rate="9",
        sign_date=date(2026, 11, 13),
        start_date=date(2026, 11, 13),
        end_date=date(2026, 11, 18),
        warranty="无",
        duration="签订合同后5天内完工。",
        bid_method="谈判",
        cost_date=date(2026, 11, 6),
        pm_name="任杰",
        pm_phone="13752520949",
        pm_id="12022219920304751X",
        payment="工程竣工验收合格，且结算完成，付清全部工程款。",
        seal_date=date(2026, 11, 12),
        audit_date="2026.10.27",
        folder_name="2026.10.27堰桥灯维修",
        items=[
            Item("钠灯", "250瓦", "个", 26, "含人工及车辆", 70),
            Item("触发器", "CD-2a", "个", 26, "含人工及车辆", 25),
            Item("镇流器", "250瓦", "个", 26, "轧带漏丝等", 160),
        ],
    )
    out = os.path.join(tempfile.gettempdir(), "regen_test")
    if os.path.isdir(out):
        import shutil
        shutil.rmtree(out, ignore_errors=True)
    made = generator.generate_all(p, out, contract_file="2026年堰桥灯口维修合同.docx")
    print("生成文件：")
    for m in made:
        print("   ", m, os.path.exists(os.path.join(out, m)))

    print("\n" + "=" * 100)
    print("文字比对（“-”=原文有、新生成没有；“+”=新生成多出来的）")
    print("=" * 100)
    for a, b in PAIRS:
        pa = os.path.join(ORIG, a)
        pb = os.path.join(out, b)
        if not os.path.exists(pa):
            print(f"!! 缺原文件 {pa}")
            continue
        if not os.path.exists(pb):
            print(f"!! 缺生成文件 {pb}")
            continue
        ta, tb = dump_text(pa), dump_text(pb)
        diffs = list(difflib.unified_diff(ta, tb, fromfile="原", tofile="新", lineterm="", n=0))
        print(f"\n### {b}")
        if not diffs:
            print("   完全相同")
        else:
            for line in diffs[2:]:
                print("   " + line[:220])
    print("\n输出目录：", out)


if __name__ == "__main__":
    main()
