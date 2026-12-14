# -*- coding: utf-8 -*-
"""GUI 冒烟测试：能否正常构建窗口、切换步骤、生成文件。"""
import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

import ui  # noqa: E402


def main():
    ui.enable_dpi()
    app = ui.App()
    app.update()
    print("窗口构建 OK")

    for key, _, _ in ui.STEPS:
        app._show_step(key)
        app.update()
        print("  切换到", key, "OK")

    # 填一份数据
    app.v["parent_name"].set("景观河道绿化养管及水面保洁项目")
    app.v["project_name"].set("2026年测试项目施工工程")
    app.v["location_input"].set("北运河试验段")
    app.v["audit_date"].set("2026.11.17")
    app._auto_folder()
    print("  文件夹名 =", app.v["folder_name"].get())
    print("  合同类型 =", app.v["contract_type"].get())
    print("  项目地点 =", app._ui_to_data().short_location)
    app.v["contractor"].set("天津宇珂电力工程有限公司")
    app.v["amount"].set("1234.5")
    app.v["sign_date"].set("2026-11-17")
    app.v["start_date"].set("2026-11-18")
    app.v["end_date"].set("2026-11-25")
    app.v["seal_date"].set("2026-11-17")
    app.v["cost_date"].set("2026-11-10")
    app.v["pm_name"].set("任杰")
    app._on_pm_pick()
    print("  项目经理身份证 =", app.v["pm_id"].get())
    app._update_upper()
    app.update()

    from core.models import Item
    app.items = [Item("钠灯", "250瓦", "个", 10, "含人工", 70),
                 Item("触发器", "CD-2a", "个", 10, "含人工", 25)]
    app._refresh_items()
    app._refresh_price_tree()
    app.update()
    print("  清单合计 =", app.lbl_total.cget("text"))

    tmp = os.path.join(tempfile.gettempdir(), "gui_smoke")
    app.v["root"].set(tmp)
    app.v["target_total"].set("950")
    app._spread_prices()
    print("  折算后 =", app.lbl_price_total.cget("text"))

    p = app._ui_to_data()
    from core import generator
    out = generator.project_dir(tmp, p)
    made = generator.generate_all(p, out)
    print("  生成", len(made), "个文件 ->", out)
    for m in made:
        assert os.path.exists(os.path.join(out, m)), m
    print("全部存在 OK")

    # ---- 界面回归：第⑦步日期联动 ----
    app._show_step("rest")
    app.v["seal_bid_date"].set("2026-11-25")
    app.v["apply_date_mode"].set("中标通知书当天")
    app._sync_apply_dates()
    app.update()
    assert app.v["seal_date"].get() == "2026-11-25", app.v["seal_date"].get()
    assert app.v["tender_seal_date"].get() == "2026-11-25", app.v["tender_seal_date"].get()
    app.v["apply_date_mode"].set("中标次日")
    app._sync_apply_dates()
    app.update()
    assert app.v["seal_date"].get() == "2026-11-26"
    app.v["apply_date_mode"].set("手动填写")
    app._sync_apply_dates()
    app.update()
    assert app.v["seal_date"].get() == "" and app.v["tender_seal_date"].get() == ""
    app.v["seal_date"].set("2026-12-08")
    app.update()
    assert app.v["tender_seal_date"].get() == "2026-12-08", "手动模式两格没联动"
    assert app.v["seal_bid_date"].get() == "2026-11-25", "中标日期被改坏了"
    print("  第⑦步日期联动 OK")

    # ---- 界面回归：新建项目要清干净 ----
    app.v["contractor"].set("某某公司")
    app.v["payment"].set("验收后付")
    app.v["pm_name"].set("任杰")
    app._created_dir = r"C:\old_dir"
    app._reset_project()
    app.update()
    assert app.v["contractor"].get() == "", "承包方没清"
    assert app.v["payment"].get() == "", "付款方式没清"
    assert app.v["pm_name"].get() == "", "项目经理没清"
    assert app.v["seal_bid_date"].get() == "", "中标日期没清"
    assert app._created_dir == "", "新建项目没清 _created_dir"
    assert app.project_file is None, "新建项目没清 project_file"
    print("  新建项目清空 OK")

    # ---- 界面回归：竣工 = 开工 + 工期 - 1 ----
    from datetime import date
    app.v["sign_date"].set("2026-12-01")
    app.v["start_date"].set("2026-12-02")
    app.v["end_date"].set("")
    app.v["duration"].set("签订合同后10天内完工")
    app._fill_defaults()
    app.update()
    assert app.v["end_date"].get() == "2026-12-11", app.v["end_date"].get()
    print("  竣工日期 = 开工+工期-1 OK")

    # ---- 界面回归：seal_bid_date 为空时不拿签订日期兜底 ----
    from core.models import ProjectData
    app.data = ProjectData(sign_date=date(2026, 12, 1), seal_bid_date=None)
    app._sync_ui_from_data()
    app.update()
    assert app.v["seal_bid_date"].get() == "", app.v["seal_bid_date"].get()
    assert app._ui_to_data().valid_sign == date(2026, 12, 1), "seal_bid_date 兜底污染了 valid_sign"
    print("  seal_bid_date 空值不兜底 OK")

    # ---- 界面回归：默认项目经理电话 11 位 ----
    app.data.pm_phone = ""
    app.settings["pm_phone"] = ""
    app._sync_ui_from_data()
    app.update()
    assert app.v["pm_phone"].get() == "13642101276", app.v["pm_phone"].get()
    print("  默认项目经理电话 11 位 OK")

    # ---- 界面回归：_ui_to_data 不污染 manual、不硬塞工期 ----
    app._loading = True
    app.v["start_date"].set("")
    app.v["end_date"].set("")
    app.v["sign_date"].set("2026-12-01")
    app.v["duration"].set("尽快")
    app.manual.discard("start_date")
    app.manual.discard("end_date")
    app._loading = False
    p = app._ui_to_data()
    assert "start_date" not in app.manual, "开工日期被 _ui_to_data 锁进 manual"
    assert "end_date" not in app.manual, "竣工日期被 _ui_to_data 锁进 manual"
    assert p.chain_end is None, "工期认不出来时竣工日期应为空：%r" % (p.chain_end,)
    app._loading = True
    app.v["sign_date"].set("2026-12-03")
    app.v["duration"].set("5天内完工")
    app._loading = False
    p = app._ui_to_data()
    assert p.chain_start == date(2026, 12, 4), p.chain_start
    assert p.chain_end == date(2026, 12, 8), p.chain_end
    print("  _ui_to_data 不污染 manual OK")

    # ---- 界面回归：工程地点优先从标题猜，不拿路段列第一行 ----
    # （北运河清单：路段列 7 个不同河段，第一行是京津公路-光明桥；
    #  标题才是整个工程范围，地点应为北运河（振华桥—京津高速））
    from core.models import Item as _Item
    app._reset_project()
    app.items = [
        _Item("弱电箱", "1200*600*600", "个", 2,
              "京津公路-光明桥(河道西侧）；更换不锈钢箱", 0),
        _Item("摄像机", "世友室外枪机", "个", 16,
              "光明桥-雍阳桥(河道西侧）；更换海康400万像素室外枪机", 0),
    ]
    app.v["project_name"].set("")
    app.v["location_input"].set("")
    app._autofill_from_list(
        "2026年北运河（振华桥—京津高速）监控维修工程.xls",
        "2026年北运河（振华桥—京津高速）监控维修工程")
    app.update()
    assert app.v["location_input"].get() == "北运河（振华桥—京津高速）", \
        app.v["location_input"].get()
    print("  工程地点优先标题 OK")

    # ---- 界面回归：标题里没有地点就不填，等手填 ----
    app._reset_project()
    app.items = [
        _Item("弱电箱", "1200*600*600", "个", 2,
              "京津公路-光明桥(河道西侧）；更换不锈钢箱", 0),
    ]
    app.v["project_name"].set("2026年测试项目施工工程")
    app.v["location_input"].set("")
    app._autofill_from_list("测试项目.xls", "2026年测试项目施工工程")
    app.update()
    assert app.v["location_input"].get() == "", app.v["location_input"].get()
    print("  标题无地点时留空手填 OK")

    # ---- 界面回归：手填的地点不被自动填充覆盖 ----
    app._reset_project()
    app.items = [
        _Item("弱电箱", "1200*600*600", "个", 2,
              "京津公路-光明桥(河道西侧）；更换不锈钢箱", 0),
    ]
    app.v["project_name"].set("")
    app.v["location_input"].set("北运河（前进道-老米店闸）")
    app._autofill_from_list(
        "2026年北运河（振华桥—京津高速）监控维修工程.xls",
        "2026年北运河（振华桥—京津高速）监控维修工程")
    app.update()
    assert app.v["location_input"].get() == "北运河（前进道-老米店闸）", \
        app.v["location_input"].get()
    print("  手填地点不被覆盖 OK")

    # ---- 界面回归：日期链自动刷新开工/竣工 ----
    app.v["sign_date"].set("2026-12-15")
    app.v["duration"].set("签订合同后 45 天内完工")
    app.v["seal_bid_date"].set("2026-12-10")
    app.v["start_date"].set("2026-12-07")     # 旧值
    app.v["end_date"].set("2026-12-09")
    app.manual.discard("start_date")
    app.manual.discard("end_date")
    app._show_step("contract")
    app.update()
    assert app.v["start_date"].get() == "2026-12-16", app.v["start_date"].get()
    assert app.v["end_date"].get() == "2027-01-29", app.v["end_date"].get()
    print("  日期链自动刷新界面 OK")

    # 手改开工后不再被覆盖
    app.v["start_date"].set("2026-12-25")
    app.update()
    app.v["sign_date"].set("2026-12-28")
    app.update()
    app._sync_chain_dates()
    app.update()
    assert app.v["start_date"].get() == "2026-12-25", "手改的开工日期被覆盖了"
    print("  手改开工不被覆盖 OK")

    app.destroy()
    print("\n冒烟测试通过")


if __name__ == "__main__":
    main()
