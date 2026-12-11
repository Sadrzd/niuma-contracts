# -*- coding: utf-8 -*-
"""模板/配置目录定位（兼容源码运行、PyInstaller 打包、无写权限的安装目录）。"""
import os
import shutil
import sys

APP_NAME = "牛马合同生成器"


def app_dir() -> str:
    """exe 所在目录（源码运行时是项目根目录）。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def resource_dir() -> str:
    if getattr(sys, "frozen", False):
        return getattr(sys, "_MEIPASS", app_dir())
    return app_dir()


def _can_write(folder: str) -> bool:
    """能不能往这个目录里写文件（Program Files 之类通常不行）。"""
    try:
        os.makedirs(folder, exist_ok=True)
        probe = os.path.join(folder, ".write_test")
        with open(probe, "w", encoding="utf-8") as f:
            f.write("1")
        os.remove(probe)
        return True
    except Exception:
        return False


_WRITABLE_DIR = None


def data_dir() -> str:
    """放 config.json / templates 的目录。

    优先 exe 旁边（便携）；写不进去就退到 %APPDATA%\\牛马合同生成器。
    """
    global _WRITABLE_DIR
    if _WRITABLE_DIR:
        return _WRITABLE_DIR
    base = app_dir()
    if _can_write(base):
        _WRITABLE_DIR = base
        return base
    appdata = os.environ.get("APPDATA") or os.path.expanduser("~")
    fallback = os.path.join(appdata, APP_NAME)
    os.makedirs(fallback, exist_ok=True)
    _WRITABLE_DIR = fallback
    return fallback


def is_portable() -> bool:
    """配置是不是跟在 exe 旁边。"""
    return os.path.normpath(data_dir()) == os.path.normpath(app_dir())


def templates_root() -> str:
    """优先用可编辑的 templates 目录，否则用内置的。"""
    for base in (data_dir(), app_dir()):
        if os.path.isdir(os.path.join(base, "templates", "docx")):
            return os.path.join(base, "templates")
    return os.path.join(resource_dir(), "templates")


def tpl_docx(name: str) -> str:
    return os.path.join(templates_root(), "docx", name)


def tpl_xlsx(name: str) -> str:
    return os.path.join(templates_root(), "xlsx", name)


def tpl_static(name: str) -> str:
    return os.path.join(templates_root(), "static", name)


def writable_templates_root() -> str:
    """要改模板时用这个：保证有一份可写的 templates。"""
    ext = os.path.join(data_dir(), "templates")
    if not os.path.isdir(os.path.join(ext, "docx")):
        src = os.path.join(resource_dir(), "templates")
        try:
            if os.path.isdir(src):
                shutil.copytree(src, ext, dirs_exist_ok=True)
        except Exception:
            pass
    return ext if os.path.isdir(os.path.join(ext, "docx")) else templates_root()


def settings_path() -> str:
    return os.path.join(data_dir(), "config.json")
