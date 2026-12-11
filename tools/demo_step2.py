# -*- coding: utf-8 -*-
"""演示：打开第②步（用于截图）。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import ui  # noqa: E402

ui.enable_dpi()
app = ui.App()
app.v["project_name"].set("2026年北运河（前进道-老米店闸）路灯灯泡维修工程")
app._on_project_name_change()
app._show_step("audit")
app.geometry("+100+50")
app.mainloop()
