# -*- coding: utf-8 -*-
"""演示：打开项目管理窗口（用于截图）。"""
import sys
import os

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import ui  # noqa: E402

ui.enable_dpi()
app = ui.App()
app.update()
b = ui.ProjectBrowser(app, r"G:\水务维修养护\维护", lambda info: None)
b.geometry("920x540+140+80")
app.mainloop()
