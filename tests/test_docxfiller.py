# -*- coding: utf-8 -*-
import os
import tempfile

from docx import Document

from core.docxfiller import fill_docx


def _make_doc(path, token="工程名称", underline=True):
    d = Document()
    p = d.add_paragraph()
    p.add_run("项目名称：")
    r = p.add_run("{{%s}}" % token)
    r.font.underline = underline
    d.save(path)
    return path


def _text_of(path):
    doc = Document(path)
    return "".join(r.text for r in doc.paragraphs[0].runs)


def test_fill_replaces_token():
    tmp = tempfile.mkdtemp()
    src = _make_doc(os.path.join(tmp, "a.docx"))
    dst = os.path.join(tmp, "b.docx")
    fill_docx(src, dst, {"工程名称": "景观河道项目"})
    text = _text_of(dst)
    assert "景观河道项目" in text
    assert "{{" not in text and "}}" not in text


def test_fill_keeps_underline():
    tmp = tempfile.mkdtemp()
    src = _make_doc(os.path.join(tmp, "c.docx"))
    dst = os.path.join(tmp, "d.docx")
    fill_docx(src, dst, {"工程名称": "景观河道项目"})
    runs = Document(dst).paragraphs[0].runs
    hit = [r for r in runs if "景观河道项目" in (r.text or "")]
    assert hit, "填进去的值没找到"
    assert any(r.font.underline for r in hit), "填进去的值丢了"


def test_missing_token_cleared_without_shell():
    tmp = tempfile.mkdtemp()
    src = _make_doc(os.path.join(tmp, "e.docx"), token="不存在的键")
    dst = os.path.join(tmp, "f.docx")
    fill_docx(src, dst, {"工程名称": "x"})
    text = _text_of(dst)
    assert "{{" not in text, "残留了 {{，实际：%r" % (text,)
    assert "}}" not in text


def test_token_with_spaces():
    tmp = tempfile.mkdtemp()
    p = os.path.join(tmp, "g.docx")
    d = Document()
    d.add_paragraph().add_run("{{ 工程名称 }}")
    d.save(p)
    dst = os.path.join(tmp, "h.docx")
    fill_docx(p, dst, {"工程名称": "景观河道项目"})
    text = _text_of(dst)
    assert "景观河道项目" in text, "带空格的占位符没替换：%r" % (text,)
