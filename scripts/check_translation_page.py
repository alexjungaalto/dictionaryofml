#!/usr/bin/env python3
"""
check_translation_page.py — the German method page describes the pipeline
that runs (author's rule, 2026-12-03: every change to the translation
scripts is reflected on /de/wie-sie-entsteht.html).

The page is built from translate_entries.PIPELINE, a list in which every
step of the translation names the functions and flags it covers and the
German sentence the page prints for it. This screen asks, with no API key
and no build:

  PAGEEXAMPLE a manifest step whose worked before/after pair no longer
              holds when its own repairs are run on the "before": the
              German sentence has stopped describing what the code does
  PIPEGAP     a repair in _repair_all or a command-line flag of
              translate_entries.py that no pipeline step covers, or a step
              that covers something that no longer exists (translate_entries
              .pipeline_gaps());
  PAGEDRIFT   a step's sentence missing from the rendered page, or the
              page's numbers (chunk and request limits) differing from the
              module's constants -- the page is rendered in memory by
              export_term_site.german_method_page();
  PAGECODE    a function or flag the page names in its step list that the
              module does not define.

A finding is a defect: the site build refuses the same gaps, so an
unreported PIPEGAP would surface as a failed deploy instead.

  python3 scripts/check_translation_page.py            # the three screens
  python3 scripts/check_translation_page.py --selftest # pins the behaviour
"""
import html
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import translate_entries as T   # noqa: E402

TE = os.path.join(HERE, "translate_entries.py")
ES = os.path.join(HERE, "export_term_site.py")


def findings():
    out = []
    for g in T.pipeline_gaps():
        out.append(("PIPEGAP", TE, g))
    # a step whose worked pair no longer holds: the German sentence is
    # describing something the code has stopped doing
    for sid, why in T.pipeline_examples():
        out.append(("PAGEEXAMPLE", TE, f"step '{sid}': {why}"))
    import export_term_site as E
    page = html.unescape(E.german_method_page(0))
    flat = " ".join(page.split())
    for sid, covers, text in T.pipeline_manifest():
        if " ".join(text.split()) not in flat:
            out.append(("PAGEDRIFT", ES, f"step '{sid}' is not on the rendered page"))
        for c in covers:
            if c.startswith("--"):
                if f'add_argument("{c}"' not in open(TE, encoding="utf-8").read():
                    out.append(("PAGECODE", TE, f"step '{sid}' names flag {c}, which the module lacks"))
            elif not hasattr(T, c):
                out.append(("PAGECODE", TE, f"step '{sid}' names {c}, which the module lacks"))
    m = re.search(r"höchstens (\d+) Zeichen geteilt.*?höchstens (\d+) Zeichen und (\d+) Querverweise", flat)
    if not m or tuple(int(x) for x in m.groups()) != (T.CHUNK, T.CALL, T.GLS_PER_CALL):
        out.append(("PAGEDRIFT", ES, "the page's chunk and request limits differ from the module's constants"))
    return out


def selftest():
    # a repair added to _repair_all without a manifest step is a PIPEGAP
    saved = list(T.PIPELINE)
    try:
        T.PIPELINE[:] = [s for s in saved if "_fix_compounds" not in s[1]]
        gaps = T.pipeline_gaps()
        assert any("_fix_compounds" in g for g in gaps), gaps
        # a step that names a flag that does not exist is a PIPEGAP too
        T.PIPELINE[:] = saved + [("ghost", ["--no-such-flag"], "x")]
        gaps = T.pipeline_gaps()
        assert any("--no-such-flag" in g for g in gaps), gaps
    finally:
        T.PIPELINE[:] = saved
    assert not T.pipeline_gaps(), T.pipeline_gaps()
    print("selftest ok")


def main():
    if "--selftest" in sys.argv:
        selftest()
        return 0
    f = findings()
    for code, path, msg in f:
        print(f"{os.path.relpath(path)}:1: {code} {msg}")
    print(f"{len(f)} finding(s): the German method page against the translation pipeline")
    return 1 if f else 0


if __name__ == "__main__":
    sys.exit(main())
