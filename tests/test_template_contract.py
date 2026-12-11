# -*- coding: utf-8 -*-
import os
import re

from docx import Document

from core.models import ProjectData
from core.paths import templates_root

TOKEN_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")


def _tokens_of(path):
    found = set()
    doc = Document(path)
    for p in doc.paragraphs:
        found |= set(TOKEN_RE.findall(p.text or ""))
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    found |= set(TOKEN_RE.findall(p.text or ""))
    return found


def test_every_template_token_is_known():
    known = set(ProjectData().tokens().keys())
    base = os.path.join(templates_root(), "docx")
    assert os.path.isdir(base), "找不到模板目录：%s" % base
    unknown = {}
    for name in sorted(os.listdir(base)):
        if not name.endswith(".docx"):
            continue
        bad = _tokens_of(os.path.join(base, name)) - known
        if bad:
            unknown[name] = sorted(bad)
    assert not unknown, "模板里有代码不认识的占位符：%r" % (unknown,)


def test_none_value_token_is_dropped():
    from core.docxfiller import token_values
    got = token_values({"a": None, "b": "x"})
    assert "{{a}}" not in got and got.get("{{b}}") == "x"
