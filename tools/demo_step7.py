import os, sys
sys.path.insert(0, r'F:\deep\工作\水务维修养护生成器')
import ui
ui.enable_dpi()
app = ui.App()
app.v['project_name'].set('2026年北运河（前进道-老米店闸）路灯灯泡维修工程')
app._on_project_name_change()
app._show_step('rest')
app.geometry('+80+40')
app.mainloop()