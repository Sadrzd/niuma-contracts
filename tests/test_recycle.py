# -*- coding: utf-8 -*-
"""send_to_recycle_bin：临时文件 / 临时子目录 / 不存在路径。

Windows 回收站需要 PowerShell；Linux 上无 PowerShell 时，文件/文件夹
删除走不到回收站，只验“明确失败且不删原文件”的契约，完整行为需 Windows 实测。
"""
import os
import shutil
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
for p in (HERE, ROOT):
    if p not in sys.path:
        sys.path.insert(0, p)

from core.recycle import send_to_recycle_bin, _ps_exe


def _mk_tmp():
    d = tempfile.mkdtemp(prefix="shuiwu_recycle_test_")
    f = os.path.join(d, "a.txt")
    with open(f, "w", encoding="utf-8") as fh:
        fh.write("x")
    sub = os.path.join(d, "sub")
    os.makedirs(sub)
    return d, f, sub


def test_recycle_nonexistent_path():
    ok, msg = send_to_recycle_bin(
        os.path.join(tempfile.gettempdir(), "shuiwu_no_such_file_12345.txt"))
    assert ok is False, (ok, msg)
    assert isinstance(msg, str) and msg


def test_recycle_file_and_dir():
    d, f, sub = _mk_tmp()
    try:
        if not _ps_exe():
            # 非 Windows 环境：无 PowerShell，应明确失败且不删除原文件
            ok, msg = send_to_recycle_bin(f)
            assert ok is False and "PowerShell" in msg, (ok, msg)
            assert os.path.exists(f), "Linux 下无 PowerShell 不应删掉原文件"
            return
        ok, msg = send_to_recycle_bin(f)
        assert ok is True, msg
        assert not os.path.exists(f), "文件没进回收站"
        ok, msg = send_to_recycle_bin(sub)
        assert ok is True, msg
        assert not os.path.exists(sub), "文件夹没进回收站"
    finally:
        shutil.rmtree(d, ignore_errors=True)


def test_recycle_returns_tuple():
    """_delete_step 依赖 (ok, err) 二元组，别改成单个布尔。"""
    d, f, sub = _mk_tmp()
    try:
        r = send_to_recycle_bin(os.path.join(d, "nope.txt"))
        assert isinstance(r, tuple) and len(r) == 2, r
        assert r[0] is False
    finally:
        shutil.rmtree(d, ignore_errors=True)
