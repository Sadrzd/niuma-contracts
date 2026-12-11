# -*- coding: utf-8 -*-
"""测试：三种合同 + Excel 导入 + 中文大写。"""
import os
import sys
import tempfile
import shutil
from datetime import date

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

from core import generator
from core.importers import import_xlsx, parse_tsv
from core.models import Item, ProjectData

OUT = os.path.join(tempfile.gettempdir(), "contract_test")


def base_items():
    return [
        Item("慢步绿道立牌", "500*2000mm，木塑板亚克力+4*4方管", "项", 1, "含安装", 2360),
        Item("宣传牌", "800*1200mm，车贴亮膜+铝塑板", "块", 4, "含安装", 260),
    ]


def test_material():
    p = ProjectData(
        parent_name="景观河道绿化养管及水面保洁项目",
        project_name="2026年天津郊野公园展牌采购",
        short_name="郊野公园展牌",
        location_input="天津郊野公园内",
        contract_type="材料采购合同",
        contractor="天津市武清区天成彩苑图文工作室",
        amount=3400, tax_rate="1",
        sign_date=date(2026, 9, 21),
        start_date=date(2026, 9, 21), end_date=date(2026, 9, 22),
        delivery_start=date(2026, 9, 21), delivery_end=date(2026, 9, 22),
        warranty_days=365, warranty_start=date(2026, 9, 23),
        purchase_content="展牌",
        pm_name="任杰", pm_id="12022219920304751X",
        audit_date="2026.9.18",
        items=base_items(),
    )
    d = os.path.join(OUT, "material")
    shutil.rmtree(d, ignore_errors=True)
    f = generator.gen_contract(p, d)
    from core.docxfiller import dump_text
    print("== 材料采购合同 ==", f)
    for line in dump_text(os.path.join(d, f)):
        if any(k in line for k in ("采购", "金额", "大写", "交货", "质保", "订立", "工程名称",
                                   "供货方", "立牌", "宣传牌", "合计")):
            print("   ", line)
    return d


def test_service():
    p = ProjectData(
        parent_name="景观河道绿化养管及水面保洁项目",
        project_name="2026北运河（京津高速桥-振华桥）段灯光排查服务",
        short_name="北运河灯光排查",
        location_input="北运河（京津高速桥-振华桥）",
        contract_type="服务合同",
        contractor="天津江河建设工程有限公司",
        amount=37500, tax_rate="6",
        sign_date=date(2026, 10, 30),
        start_date=date(2026, 10, 31), end_date=date(2026, 11, 14),
        work_days=15,
        pm_name="任杰", pm_id="12022219920304751X", pm_phone="13752520949",
        duration="2026年10月31日-2026年11月14日",
        audit_date="2026.10.23",
        items=[Item("灯光排查", "", "项", 1, "含人工及车辆", 37500)],
    )
    d = os.path.join(OUT, "service")
    shutil.rmtree(d, ignore_errors=True)
    f = generator.gen_contract(p, d)
    from core.docxfiller import dump_text
    print("\n== 服务合同 ==", f)
    for line in dump_text(os.path.join(d, f)):
        if any(k in line for k in ("项目名称", "服务内容", "签订", "乙方", "工程名称",
                                   "地点", "开工日期", "日历天数", "合同总价", "大写")):
            print("   ", line)
    return d


def test_import():
    print("\n== Excel 导入 ==")
    files = [
        r"G:\水务维修养护\维护\2026.10.27堰桥灯维修\联合承诺后附清单.xlsx",
        r"G:\水务维修养护\维护\2026.10.15堰桥灯口维修\单价(1).xlsx",
        r"G:\水务维修养护\维护\2026.10.15堰桥灯口维修\维修报价.xlsx",
        r"G:\水务维修养护\维护\2026.10.27堰桥灯维修\合同与承诺书后附清单.xlsx",
        r"G:\水务维修养护\设施维修-模版\1、设施维修单（养护部提出申请）.xlsx",
    ]
    for f in files:
        if not os.path.exists(f):
            print("   跳过", f)
            continue
        items, info = import_xlsx(f)
        print(f"   {os.path.basename(f):<32} -> {len(items)} 行  ({info})")
        for it in items[:3]:
            print("        ", it.name, "|", it.model, "|", it.unit, "|", it.qty, "|", it.price)
    tsv = "序号\t名称\t型号\t单位\t数量\t备注\t单价\n1\t钠灯\t250瓦\t个\t26\t含人工\t70\n2\t触发器\tCD-2a\t个\t26\t\t25\n"
    items, _ = parse_tsv(tsv)
    print(f"   剪贴板粘贴 -> {len(items)} 行：", [(i.name, i.qty, i.price) for i in items])


if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    test_material()
    test_service()
    test_import()
