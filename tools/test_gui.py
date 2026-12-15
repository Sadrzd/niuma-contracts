# -*- coding: utf-8 -*-
"""GUI 冒烟测试：能否正常构建窗口、切换步骤、生成文件。"""
import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

import ui  # noqa: E402


def _stub_dialogs():
    """把弹框全部打桩，避免测试挂住。"""
    from tkinter import messagebox
    messagebox.showinfo = lambda *a, **k: None
    messagebox.showwarning = lambda *a, **k: None
    messagebox.showerror = lambda *a, **k: None
    messagebox.askyesno = lambda *a, **k: True
    messagebox.askokcancel = lambda *a, **k: True
    ui.messagebox = messagebox


def main():
    _stub_dialogs()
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

    # ---- 界面回归：合同进打印队列（3 份，排最前）----
    _pr = os.path.join(tempfile.gettempdir(), "gui_print")
    import shutil as _sh
    _sh.rmtree(_pr, ignore_errors=True)
    app.v["root"].set(_pr)
    app.v["project_name"].set("2026年打印测试工程")
    app._on_project_name_change()
    app.v["short_name"].set("打印测试")
    app.v["audit_date"].set("2026.12.14")
    app._auto_folder()
    _, pout = app._out_dir()
    os.makedirs(pout, exist_ok=True)
    assert app._find_contract_file(pout) == "", "空目录不该找到合同"
    cpath = os.path.join(pout, "2026年打印测试工程合同.docx")
    open(cpath, "w", encoding="utf-8").write("x")
    open(os.path.join(pout, "合同与承诺书后附清单.xlsx"), "w", encoding="utf-8").write("x")
    found = app._find_contract_file(pout)
    assert found == cpath, "没找到合同或找错了：%r" % (found,)
    assert "合同与承诺书后附清单" not in found
    print("  合同进打印队列 OK")

    # ---- 界面回归：后附清单直接用原件 ----
    from core.models import Item as _Item
    _at = os.path.join(tempfile.gettempdir(), "gui_att")
    import shutil as _sh2
    _sh2.rmtree(_at, ignore_errors=True)
    app.v["root"].set(_at)
    app.v["project_name"].set("2026年后附清单测试")
    app._on_project_name_change()
    app.v["short_name"].set("后附清单")
    app.v["audit_date"].set("2026.12.14")
    app._auto_folder()
    src_dir = os.path.join(tempfile.gettempdir(), "gui_att_src")
    os.makedirs(src_dir, exist_ok=True)
    lf = os.path.join(src_dir, "清单原件.xlsx")
    pf = os.path.join(src_dir, "综合单价原件.xlsx")
    # 清单原件做成真的 xlsx（两个表），才能验证“几个表出几个表”
    import openpyxl as _ox
    _wb = _ox.Workbook()
    _wb.remove(_wb.active)
    for _i in range(2):
        _s = _wb.create_sheet("表%d" % (_i + 1))
        _s.cell(1, 1, "测试标题")
        for _j, _h in enumerate(["序号", "位置", "设施类别", "问题描述",
                                 "单位", "工程量", "维修内容", "现场照片"], 1):
            _s.cell(2, _j, _h)
        _s.cell(3, 1, 1); _s.cell(3, 2, "位置A"); _s.cell(3, 3, "设施A")
        _s.cell(3, 4, "问题"); _s.cell(3, 5, "m"); _s.cell(3, 6, 12.5)
        _s.cell(3, 7, "维修内容A")
    _wb.save(lf)
    open(pf, "w", encoding="utf-8").write("PRICE-ORIG")
    app.source_files = [lf]
    app._price_file = pf
    app._create_project_folder()
    app.items = [_Item("钠灯", "250W", "个", 2, "换", 70)]
    app._refresh_items()
    app._show_step("rest")
    app._gen("rest")
    _, aout = app._out_dir()
    got = {}
    for fn in os.listdir(aout):
        if "后附清单" in fn:
            got[fn] = open(os.path.join(aout, fn), encoding="utf-8", errors="replace").read()[:16]
    _att = os.path.join(aout, "合同与承诺书后附清单.xlsx")
    assert os.path.exists(_att), "后附清单没生成"
    import openpyxl as _ox2
    _awb = _ox2.load_workbook(_att)
    assert len(_awb.sheetnames) == 2, "原件两个表，生成也应该是两个：%r" % (_awb.sheetnames,)
    _ws = _awb[_awb.sheetnames[0]]
    _hdr = [_ws.cell(2, c).value for c in range(1, 7)]
    assert _hdr == ["序号", "名称", "规格型号", "单位", "数量", "备注"], _hdr
    assert _ws.cell(3, 2).value == "设施A"
    assert _ws.cell(3, 3).value == "维修内容A"
    assert got.get("联合承诺后附清单.xlsx") == "PRICE-ORIG", got
    print("  后附清单用原件 OK")

    # ---- 界面回归：打印顺序与份数 ----
    assert app._print_rank("景观河道工程维护合同用章申请.xlsx") == 1
    assert app._print_rank("景观河道招标文件盖章申请.docx") == 2
    assert app._print_rank("2026年某某工程合同.docx") == 3
    assert app._print_rank("合同与承诺书后附清单.xlsx") == 4
    assert app._print_rank("补充协议.docx") == 5
    assert app._print_rank("8、联合承诺.docx") == 6
    assert app._print_rank("联合承诺后附清单.xlsx") == 7
    assert app._print_rank("6、承诺书.docx") == 8
    assert app._copies_for("联合承诺后附清单.xlsx") == 3
    assert app._copies_for("合同与承诺书后附清单.xlsx") == 6
    print("  打印顺序与份数 OK")

    # ---- 界面回归：只打勾选的文件 ----
    app._show_step("rest")
    app.update()
    rows = app.tree_others.get_children()
    assert rows and rows[0] == "contract", "合同那一行应该在表格最上面"
    assert app.print_contract.get() is True
    for it in app._others:
        it["on"] = ("后附清单" in it.get("name", ""))
    app._refresh_others()
    app.update()
    _n = sum(1 for it in app._others if it.get("on"))
    assert _n == 2, _n
    print("  只打勾选的文件 OK")

    app.destroy()
    print("\n冒烟测试通过")


if __name__ == "__main__":
    main()
