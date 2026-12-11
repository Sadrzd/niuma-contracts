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
    app._reset_project()
    app.update()
    assert app.v["contractor"].get() == "", "承包方没清"
    assert app.v["payment"].get() == "", "付款方式没清"
    assert app.v["pm_name"].get() == "", "项目经理没清"
    assert app.v["seal_bid_date"].get() == "", "中标日期没清"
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

    app.destroy()
    print("\n冒烟测试通过")


if __name__ == "__main__":
    main()
