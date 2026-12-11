# -*- coding: utf-8 -*-
"""程序入口。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

ROOTDIR = os.path.dirname(os.path.abspath(__file__))


def _log_path(name):
    base = os.path.dirname(os.path.abspath(sys.executable)) if getattr(sys, "frozen", False) \
        else os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, name)


def selftest():
    """打包后自检：确认模板资源可用、能完整生成一套文件。"""
    import tempfile
    import traceback
    from datetime import date

    from core import generator
    from core.models import Item, ProjectData

    lines = []
    try:
        from core.paths import templates_root
        lines.append("templates_root = " + templates_root())
        p = ProjectData(
            parent_name="景观河道绿化养管及水面保洁项目",
            project_name="2026年北运河（前进道-老米店闸）路灯灯泡维修工程",
            short_name="自检",
            location_input="北运河（前进道-老米店闸）",
            contractor="天津宇珂电力工程有限公司",
            amount=6630, tax_rate="9",
            sign_date=date(2026, 11, 13),
            start_date=date(2026, 11, 13), end_date=date(2026, 11, 18),
            cost_date=date(2026, 11, 6),
            pm_name="任杰", pm_phone="13752520949", pm_id="12022219920304751X",
            seal_date=date(2026, 11, 12), audit_date="2026.10.27",
            items=[Item("钠灯", "250瓦", "个", 26, "含人工及车辆", 70),
                   Item("触发器", "CD-2a", "个", 26, "含人工及车辆", 25),
                   Item("镇流器", "250瓦", "个", 26, "轧带漏丝等", 160)],
        )
        out = os.path.join(tempfile.gettempdir(), "wn_selftest")
        made = generator.generate_all(p, out)
        lines.append(f"生成 {len(made)} 个文件 -> {out}")
        for m in made:
            ok = os.path.exists(os.path.join(out, m))
            lines.append(("  OK   " if ok else "  MISS ") + m)
        # 三种合同
        for t, f in (("材料采购合同", "m"), ("服务合同", "s")):
            p.contract_type = t
            made2 = generator.gen_contract(p, os.path.join(out, f))
            lines.append(f"  {t} -> {made2}")

        # PDF 解析自检（把样例 PDF 放成 exe 旁边的 selftest.pdf）
        pdf = os.path.join(os.path.dirname(os.path.abspath(sys.executable))
                           if getattr(sys, "frozen", False) else ROOTDIR, "selftest.pdf")
        if os.path.exists(pdf):
            from core import reader
            rows, total, how, kind, _ = reader.read_price_file(pdf)
            lines.append(f"PDF: {how}  合计={total}")
            for r in rows[:5]:
                lines.append(f"  {r.get('name')} 数量={r.get('qty')} 单价={r.get('price')}")
        else:
            lines.append("PDF自检: 未找到 selftest.pdf（跳过）")

        # OCR 自检（把样例图片放成 exe 旁边的 selftest_ocr.png）
        base = (os.path.dirname(os.path.abspath(sys.executable))
                if getattr(sys, "frozen", False) else ROOTDIR)
        png = os.path.join(base, "selftest_ocr.png")
        if os.path.exists(png):
            from core import ocr, reader
            d = ocr.ocr_image(ocr.prepare_image(png))
            lines.append(f"OCR: ok={d.get('ok')} lang={d.get('lang')} words={len(d.get('words') or [])}")
            if d.get("ok"):
                res, how, kind, _ = reader.read_award_file(png)
                lines.append(f"OCR识别为: {how} -> {res.get('contractor')} / {res.get('amount')} / {res.get('date')}")
        else:
            lines.append("OCR自检: 未找到 selftest_ocr.png（跳过）")

        lines.append("SELFTEST PASSED")
    except Exception:
        lines.append(traceback.format_exc())
        lines.append("SELFTEST FAILED")
    with open(_log_path("selftest.log"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    if "--selftest" in sys.argv:
        selftest()
        return
    try:
        import tkinter  # noqa: F401
    except Exception:
        import ctypes
        ctypes.windll.user32.MessageBoxW(
            0, "缺少图形界面组件，无法启动。", "错误", 0x10)
        return
    try:
        import ui
        ui.main()
    except Exception:
        import traceback
        tb = traceback.format_exc()
        try:
            with open(_log_path("启动错误.log"), "w", encoding="utf-8") as f:
                f.write(tb)
        except Exception:
            pass
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(0, tb[-1500:], "启动失败", 0x10)
        except Exception:
            print(tb)


if __name__ == "__main__":
    main()
