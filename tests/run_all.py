# -*- coding: utf-8 -*-
"""不带 pytest 也能跑：  python tests/run_all.py"""
import importlib
import os
import sys
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
for p in (HERE, ROOT):
    if p not in sys.path:
        sys.path.insert(0, p)

MODULES = ["test_date_chain", "test_money", "test_reader_regex",
           "test_docxfiller", "test_template_contract", "test_gitsync_static",
           "test_recycle", "test_rebuild"]


def main():
    total = ok = 0
    fails = []
    for m in MODULES:
        mod = importlib.import_module(m)
        for fn in sorted(n for n in dir(mod) if n.startswith("test_")):
            total += 1
            try:
                getattr(mod, fn)()
                ok += 1
            except Exception as e:
                fails.append((m, fn, str(e), traceback.format_exc()))
    print("=" * 64)
    for m, f, e, tb in fails:
        print("FAIL  %s.%s" % (m, f))
        print("      " + e.replace("\n", " ")[:200])
    print("=" * 64)
    print("通过 %d / %d，失败 %d" % (ok, total, len(fails)))
    return 0 if not fails else 1


if __name__ == "__main__":
    sys.exit(main())
