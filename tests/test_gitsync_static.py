# -*- coding: utf-8 -*-
"""GitHub 同步的静态安全检查（不联网）。"""
import io
import os

from core import gitsync

HERE = os.path.dirname(os.path.abspath(__file__))
SRC_PATH = os.path.join(os.path.dirname(HERE), "core", "gitsync.py")


def _src():
    return io.open(SRC_PATH, encoding="utf-8").read()


def test_gitignore_excludes_secrets():
    gi = gitsync.GITIGNORE
    assert "config.json" in gi, "config.json 里有 API Key，必须忽略"
    assert "*.key" in gi
    assert "*.pem" in gi


def test_no_force_push_in_source():
    src = _src()
    assert '"-f"' not in src, "不允许无条件强推"
    assert "'-f'" not in src, "不允许无条件强推"
    assert "--force" not in src, "不允许无条件强推"


def test_remote_url_carries_no_token():
    src = _src()
    assert 'repo.strip()' in src, "远程地址应该是裸 URL"
    assert "GIT_ASKPASS" in src, "token 应该走 askpass 而不是写进配置"


def test_pull_backs_up_before_reset():
    src = _src()
    assert "备份_" in src, "对齐远端之前必须留本地备份分支"
    assert ".patch" in src, "本地改动要导成 patch"
