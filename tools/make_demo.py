# -*- coding: utf-8 -*-
"""生成一份示例项目，方便对照查看效果。"""
import os
import shutil
import sys
from datetime import date

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

from core import generator
from core.models import Item, ProjectData

DEMO = os.path.join(ROOT, "示例输出")


def main():
    shutil.rmtree(DEMO, ignore_errors=True)
    p = ProjectData(
        parent_name="景观河道绿化养管及水面保洁项目",
        project_name="2026年北运河（前进道-老米店闸）路灯灯泡维修工程",
        short_name="2026年北运河（前进道-老米店闸）路灯灯泡维修工程",
        location_input="北运河（前进道-老米店闸）",
        contractor="天津宇珂电力工程有限公司",
        amount=6630, tax_rate="9",
        sign_date=date(2026, 11, 13),
        start_date=date(2026, 11, 13), end_date=date(2026, 11, 18),
        cost_date=date(2026, 11, 6),
        pm_name="任杰", pm_phone="13752520949", pm_id="12022219920304751X",
        seal_date=date(2026, 11, 12),
        audit_date="2026.10.27",
        duration="签订合同后5天内完工。",
        folder_name="2026.10.27北运河（前进道-老米店闸）路灯灯泡维修工程",
        items=[
            Item("钠灯", "250瓦", "个", 26, "含人工及车辆", 70),
            Item("触发器", "CD-2a", "个", 26, "含人工及车辆", 25),
            Item("镇流器", "250瓦", "个", 26, "轧带漏丝等", 160),
        ],
    )
    out = os.path.join(DEMO, p.folder_name)
    made = generator.generate_all(p, out)
    print("示例已生成：", out)
    for m in made:
        print("   ", m)
    # 另附三种合同对照
    for t, sub in (("材料采购合同", "合同类型对照_材料采购"), ("服务合同", "合同类型对照_服务")):
        q = ProjectData.from_dict(p.to_dict())
        q.contract_type = t
        if t == "材料采购合同":
            q.project_name = "2026年天津郊野公园展牌采购"
            q.short_name = q.project_name
            q.location_input = "天津郊野公园内"
            q.contractor = "天津市武清区天成彩苑图文工作室"
            q.amount = 3400
            q.tax_rate = "1"
            q.delivery_start = date(2026, 9, 21)
            q.delivery_end = date(2026, 9, 22)
            q.warranty_days = 365
            q.warranty_start = date(2026, 9, 23)
            q.purchase_content = "展牌"
            q.items = [Item("慢步绿道立牌", "500*2000mm，木塑板亚克力+4*4方管", "项", 1, "含安装", 2360),
                       Item("宣传牌", "800*1200mm，车贴亮膜+铝塑板", "块", 4, "含安装", 260)]
        else:
            q.project_name = "2026北运河（京津高速桥-振华桥）段灯光排查服务"
            q.short_name = q.project_name
            q.location_input = "北运河（京津高速桥-振华桥）"
            q.contractor = "天津江河建设工程有限公司"
            q.amount = 37500
            q.tax_rate = "6"
            q.work_days = 15
            q.start_date = date(2026, 10, 31)
            q.end_date = date(2026, 11, 14)
            q.duration = "2026年10月31日-2026年11月14日"
            q.content = "含2026年北运河（京津高速桥-振华桥）段景观灯、带状灯、草坪灯的灯光排查服务等工程范围内全部工作内容且包含施工所需全部安措费"
            q.items = [Item("灯光排查", "", "项", 1, "含人工及车辆", 37500)]
        d = os.path.join(DEMO, sub)
        print("   ", generator.gen_contract(q, d))


if __name__ == "__main__":
    main()
