#!/usr/bin/env python3
"""
translate_entries.py — translate glossary entries at the TeX source level.

    python3 scripts/translate_entries.py --lang de --key pca
    python3 scripts/translate_entries.py --lang de --all
    python3 scripts/translate_entries.py --lang de --check     # no API calls
    python3 scripts/translate_entries.py --lang de --stale     # what changed

Why the TeX source and not the markdown: translating the exported markdown
or HTML gets the prose and loses the figures, the captions, the index and
the PDF. Translating the \\newglossaryentry block gets all of them, at the
price of a translator that must leave every macro, key and math span alone
— which is what the structural guard below checks, entry by entry.

What is translated, and by whom
-------------------------------
The term table assets/terms_<lang>.csv is the authority for every NAME:
`name`, `first`, `firstplural`, `plural` and `text` are built from its
name/abbr/gender/plural columns, never from the model. The model sees the
row and translates only the two prose fields, `abstract` and
`description`, so that the article and case it writes around a \\gls call
agree with the gender the table declares. Every other field (`type` above
all) is copied through untouched.

The cache
---------
One file per entry, translations/<lang>/<key>.tex, holding a complete
\\newglossaryentry block plus a header comment with the sha256 of the
ENGLISH entry's raw source. An entry whose English source has not moved is
never retranslated; a revised entry falls out of cache and comes back for
one call. Committed like the demo CSVs, so the translation is reviewable
in a diff and a build needs no API key.

The guard
---------
A translation is accepted only when its structural signature EQUALS the
English one: the same \\gls keys, the same citation keys, the same labels
and refs, the same math spans, the same book macros, the same
environments, the same demo CSV paths. A model that helpfully germanizes
\\featurevec, drops an \\eqref or rewrites a formula is rejected here
rather than at build time. --check re-runs the guard over the cache with
no API calls, which is what CI would run.

Not done yet (the next steps, in order)
---------------------------------------
* Chunking. One call per entry with a large budget; the ai-api-v2 gateway
  cuts at ~100 s, so the longest entries will need the paragraph-splitting
  that check_claims.py --chunk does.
* The compile gate. --compile reuses export_terms' generate_tex and
  compile_and_clean, but the standalone TEMPLATE has English section
  headings and no babel; HEADINGS below is where that gets fixed.
* DeepL for abstracts, per the plan. The abstract is the retrieval snippet
  and deserves the better translator; the hook is translate_abstract().

Translation memory (2026-12-20). translations/<lang>/memory.json keeps the
accepted answer for every English segment, keyed by the segment's text and
the German names it links; a retranslation sends only the changed segments
to the model and reuses the rest byte for byte. Written on acceptance only;
--force retranslates every segment and overwrites it, --no-memory ignores
it. See load_memory, segment_hash and the "memory" step of PIPELINE.
"""
from __future__ import annotations

import argparse
import csv
import datetime
import difflib
import glob
import hashlib
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
sys.path.insert(0, HERE)

import export_terms as et          # noqa: E402  the entry parser and compiler
from llm_client import (           # noqa: E402
    BASE_URL, MODEL, default_api_key, llm_call, NO_KEY_MSG,
)

TRANSLATIONS = os.path.join(REPO, "translations")
MACROS_FILE = os.path.join(REPO, "assets", "ml_macros.tex")

# Fields the term table owns, the two the model translates, and everything
# else, which is copied through. `type` must survive verbatim: it is the
# glossary the entry belongs to, not prose.
TABLE_FIELDS = ("name", "first", "firstplural", "plural", "text")
PROSE_FIELDS = ("abstract", "description")

# Section headings of the standalone export, for --compile. The template in
# export_terms.py is English; a German build substitutes these.
HEADINGS = {
    "de": {"Author and editors": "Autor und Herausgeber",
           "Synonyms": "Synonyme",
           "Abstract": "Zusammenfassung",
           "Definition": "Definition",
           "Cross References": "Querverweise",
           "References": "Literatur"},
}

BABEL = {"de": "ngerman"}

LANG_NAME = {"de": "German", "el": "Greek", "es": "Spanish",
             "fr": "French", "it": "Italian"}


# --------------------------------------------------------------- term table

def load_term_table(lang):
    """Return {key: row} from assets/terms_<lang>.csv.

    The table is also the list of what gets translated: it was drafted
    against the published set, so a key in it is an entry with a settled
    target-language name. A key that no longer names an entry is reported
    rather than skipped silently — it means the table has gone stale
    against a rename.
    """
    path = os.path.join(REPO, "assets", f"terms_{lang}.csv")
    if not os.path.isfile(path):
        sys.exit(f"no term table at {os.path.relpath(path, REPO)}")
    rows = {}
    with open(path, encoding="utf-8") as fh:
        for row in csv.DictReader(fh):
            key = (row.get("key") or "").strip()
            if key:
                rows[key] = {k: (v or "").strip() for k, v in row.items()}
    return rows


def table_name_fields(row, lang, english):
    """Build the name/first/text/plural fields from one term-table row.

    Mirrors the house rule for an abbreviated term: name = first =
    "full name (ABBR)", text = "ABBR", and never first={ABBR}. An entry
    with no abbreviation in the table gets the plain name in all three,
    exactly as the English entry does.
    """
    name = row.get(f"name_{lang}") or ""
    abbr = row.get(f"abbr_{lang}") or ""
    plural = row.get(f"plural_{lang}") or ""
    if not name:
        return {}
    # a term whose German name IS its abbreviation (DBSCAN, Momentum,
    # ML-System: ten rows) rendered "DBSCAN (DBSCAN)" on first use (issue
    # #40, findings 3, 6 and 19); the parenthesis says nothing then
    if abbr == name:
        abbr = ""
    # a parenthetical in the name with no abbreviation beside it is a
    # DISAMBIGUATOR, not an abbreviation: "Policy (bestärkendes Lernen)",
    # "Fairness (maschinelles Lernen)". The English side has this rule
    # already -- its policy entry sets first and text to "policy" and
    # leaves the qualifier to the heading, and check_parenthetical_names
    # enforces it -- while the German table had no counterpart, so the
    # qualifier rendered in running prose 14 times on one page: "Die
    # Aktionen werden durch eine Policy (bestärkendes Lernen) $\pi$
    # gewählt" (companion issue #69, finding 5).
    qualifier = ""
    if not abbr:
        m = re.fullmatch(r"(.+?)\s*\(([^()]+)\)\s*", name)
        if m and not m.group(2).isupper():
            name, qualifier = m.group(1).strip(), m.group(2).strip()
    full = f"{name} ({abbr})" if abbr else (f"{name} ({qualifier})" if qualifier else name)
    fields = {"name": full, "first": name if qualifier else full,
              "text": abbr or name}
    # Every German entry states its plural and its first-use plural: the
    # glossaries default is text + "s", English morphology ("Varianzs"),
    # and an English firstplural left in the entry rendered "sind deep
    # nets" on the ann page (2026-11-26). A row without a plural keeps the
    # singular (Cluster, Modell).
    pl = plural or name
    fields["plural"] = pl
    fields["firstplural"] = f"{pl} ({abbr})" if abbr else pl
    # The oblique forms travel with the entry, not with the running text
    # (author's decision, 2026-12-21): user1 is the genitive singular and
    # user2 the dative plural, and \glsgen / \glsdatpl render them. Before
    # this the German spelled the form into a \glslink, so a model could
    # invent an ending and a table change never reached the cache.
    gen = (row.get(f"genitive_{lang}") or "").strip()
    datpl = (row.get(f"datpl_{lang}") or "").strip()
    if gen:
        fields["user1"] = gen
    if datpl:
        fields["user2"] = datpl
    return fields


def table_fields_fresh(fields, row, lang, english):
    """The cached entry's name fields rebuilt from the current table row,
    so a table change (a renamed term, an abbreviation equal to its name)
    reaches the cache with --rerepair instead of waiting for a
    retranslation (issue #40)."""
    if not row:
        return fields
    out = dict(fields)
    out.update(table_name_fields(row, lang, english))
    return out


# -------------------------------------------------------- structural guard

def _book_macros():
    """Macro names defined in assets/ml_macros.tex."""
    try:
        text = open(MACROS_FILE, encoding="utf-8").read()
    except OSError:
        return set()
    pat = re.compile(r"\\(?:newcommand|renewcommand|DeclareMathOperator)\*?"
                     r"\s*\{?\\([A-Za-z@]+)\}?")
    return {m.group(1) for m in pat.finditer(text)}


BOOK_MACROS = _book_macros()

GLS_CMDS = ("gls", "glspl", "Gls", "Glspl", "glsdisp", "glslink",
             # the case commands of the German edition (2026-12-21):
             # the form comes from the entry's user1/user2 field, which
             # the term table fills, so no inflected form is ever spelled
             # in the running text
             "glsgen", "Glsgen", "glsdatpl", "Glsdatpl")
CITE_CMDS = ("citep", "citet", "citealp", "citealt", "cite", "citeauthor")
REF_CMDS = ("label", "ref", "eqref", "autoref", "pageref")

_MATH_ENVS = ("equation", "equation*", "align", "align*", "gather",
              "gather*", "multline", "multline*")


def _counter(items):
    out = {}
    for it in items:
        out[it] = out.get(it, 0) + 1
    return out


def _arg_keys(tex, cmds):
    """Multiset of the mandatory arguments of the given commands."""
    out = []
    pat = re.compile(r"\\(" + "|".join(cmds) + r")\b\s*(\[[^\]]*\])?\s*\{([^}]*)\}")
    for m in pat.finditer(tex):
        for part in m.group(3).split(","):
            part = part.strip()
            if part:
                out.append(part)
    return _counter(out)


def _unescape_mask(tex):
    """The text with every TeX double backslash replaced by two NULs, same
    length, so that (?<!\\) sees "\\$" as a line break followed by an
    unescaped dollar and "\\[1mm]" as a line break with an optional
    argument. deepnet writes "affine map\\$\mW ...$" inside a TikZ node:
    the lookbehind alone took that dollar for an escaped one, every later
    dollar paired with the wrong partner, and the prose between them became
    "math spans" that no translation could match (run 3 of 2026-11-25)."""
    return tex.replace("\\\\", "\x00\x00")


def _math_spans(tex):
    """Normalized math spans: $...$, \\[...\\] and the display environments.

    The argument of \\text{} is blanked, since that is exactly the place
    where a translation is supposed to differ — "\\text{if } x > 0" becomes
    "\\text{falls } x > 0" and the formula is unchanged.
    """
    spans = []
    # $$...$$ first, and cut out of the text: the single-dollar scan below
    # otherwise pairs the second dollar of a display with the first dollar
    # of the next inline formula, and the prose between them becomes a
    # "span" that can never match across languages (ann, 2026-11-25).
    def _take(m):
        spans.append(m.group(1)); return " "
    tex = _unescape_mask(tex)
    tex = re.sub(r"(?<!\\)\$\$(.*?)\$\$", _take, tex, flags=re.S)
    # (?<!\\) on both delimiters: a line break with an optional argument,
    # \\[1mm] between two stacked tikzpictures, is not an opening \[ and
    # once read as one it swallowed a whole caption into a "span" that the
    # translation could never match (covmtx, run 2 of 2026-11-25)
    tex = re.sub(r"(?<!\\)\\\[(.*?)(?<!\\)\\\]", _take, tex, flags=re.S)
    for m in re.finditer(r"(?<!\\)\$([^$]+)\$", tex):
        spans.append(m.group(1))
    for env in _MATH_ENVS:
        pat = re.compile(r"\\begin\{" + re.escape(env) + r"\}(.*?)\\end\{"
                         + re.escape(env) + r"\}", re.S)
        for m in pat.finditer(tex):
            spans.append(m.group(1))
    norm = []
    for s in spans:
        s = s.replace("\x00\x00", "\\\\")
        s = re.sub(r"\\text\s*\{[^}]*\}", r"\\text{}", s)
        s = re.sub(r"\s+", " ", s).strip()
        # Math mode ignores spaces, so a translation that drops or adds
        # one has not changed the formula and must not be rejected for
        # it. sqerrloss was rejected twice over exactly this: it lost
        # "\\weights^{\\top} \\featurevec" and gained
        # "\\weights^{\\top}\\featurevec", which typeset identically
        # (run of 2026-11-30). The one space that matters terminates a
        # control word before a LETTER -- "\\alpha beta" is not
        # "\\alphabeta" -- and a digit cannot continue a control word,
        # so "\\log 2" and "\\log2" are the same. The \\text argument
        # is already blanked above, so no significant space is inside
        # what remains.
        s = re.sub(r"(?<=[A-Za-z]) (?=[A-Za-z])", "\x01", s)
        s = s.replace(" ", "").replace("\x01", " ")
        norm.append(s)
    return _counter(norm)


def _fix_math_decimals(tex):
    """Decimal commas the model wrote inside math become points again.

    The prompt says numbers inside math are untouched; the model still
    writes 0,85 for 0.85 (accuracy, the first run of 2026-11-25), and the
    guard then rejects an otherwise correct translation. The book's math
    is language-independent, so the repair is always right inside $...$,
    $$...$$, \\[...\\] and the display environments; prose is left alone.
    """
    def fix(m):
        return re.sub(r"(\d),(\d)", r"\1.\2", m.group(0))
    tex = _unescape_mask(tex)
    tex = re.sub(r"(?<!\\)\$\$.*?\$\$", fix, tex, flags=re.S)
    tex = re.sub(r"(?<!\\)\\\[.*?(?<!\\)\\\]", fix, tex, flags=re.S)
    for env in _MATH_ENVS:
        tex = re.sub(r"\\begin\{" + re.escape(env) + r"\}.*?\\end\{"
                     + re.escape(env) + r"\}", fix, tex, flags=re.S)
    tex = re.sub(r"(?<!\\)\$[^$]+\$", fix, tex)
    return tex.replace("\x00\x00", "\\\\")


def _math_span_positions(tex):
    """(start, end, inner) of every math span, in text order, same classes
    as _math_spans but with positions, so a span can be substituted."""
    pats = [r"(?<!\\)\$\$(.*?)\$\$", r"(?<!\\)\\\[(.*?)(?<!\\)\\\]"]
    pats += [r"\\begin\{" + re.escape(e) + r"\}(.*?)\\end\{" + re.escape(e) + r"\}"
             for e in _MATH_ENVS]
    found = []
    masked = _unescape_mask(tex)
    # the span text is cut from the ORIGINAL, since _restore_math pastes it
    # into the translation and a matrix row separator must stay "\\"
    for pat in pats:
        for m in re.finditer(pat, masked, re.S):
            found.append((m.start(), m.end(), tex[m.start():m.end()]))
            masked = masked[:m.start()] + " " * (m.end() - m.start()) + masked[m.end():]
    for m in re.finditer(r"(?<!\\)\$[^$]+\$", masked):
        found.append((m.start(), m.end(), tex[m.start():m.end()]))
    return sorted(found)


def _restore_math(english, translated):
    """Put the English math back where the translation changed only a
    decimal separator.

    The model writes 0,85 for 0.85 inside math despite the prompt (accuracy,
    2026-11-25). A blanket comma-to-point repair broke TikZ coordinates,
    ($(a)+(0,0.5)$) (ann), so the repair is driven by the source: the k-th
    math span of the translation is replaced by the k-th span of the English
    exactly when the two differ only by commas between digits. Spans whose
    difference is anything else, and translations with a different number of
    spans, are left for the guard to judge."""
    en, tr = _math_span_positions(english), _math_span_positions(translated)
    def dec(t):
        # the German ways of writing a decimal inside math, 0,85 and 0{,}85,
        # and a sentence-ending period the model pulled into the span
        t = re.sub(r"(\d)\{,\}(\d)", r"\1.\2", t)
        t = re.sub(r"(\d),(\d)", r"\1.\2", t)
        # and whitespace, which the guard ignores too: the English source
        # wraps a formula over two lines and the model writes it on one
        t = re.sub(r"\s+", " ", t)
        # "\ algomap" for "\algomap" (kfoldcv) and "82\,\%" for "82\%"
        # (hypothesis), run 4 of 2026-11-25: the English span is pasted back
        t = re.sub(r"\\ (?=[A-Za-z])", r"\\", t).replace("\\,", "")
        return re.sub(r"\.\s*(\$+)$", r"\1", t.rstrip())
    # pair the spans by position when the counts agree, else by content:
    # a translation that dropped or split one span (run 2 of 2026-11-25:
    # clustercentroid lost a dollar and every later 0,4 stayed German) still
    # gets its decimal points back wherever the normalized spans line up
    # always by content: equal counts do not mean equal positions once the
    # model has moved one dollar (dob, run 3 of 2026-11-25: 126 spans on
    # both sides, the positional pairing off by one from the middle on, and
    # 16,0 stayed German). A brace the model pulled into a span,
    # "$\nodeidx = 1, \ldots, \nrnodes}$" for "$...\nrnodes$}" (edgeweight),
    # is put back outside the closing dollar.
    sm = difflib.SequenceMatcher(None, [dec(e[2]) for e in en],
                                 [dec(t[2]).rstrip("$").rstrip("}") + "$"
                                  if dec(t[2]).endswith("}$") else dec(t[2])
                                  for t in tr], autojunk=False)
    pairs = [(en[i + k], tr[j + k]) for i, j, n in sm.get_matching_blocks()
             for k in range(n)]
    # German word order moves a formula past its neighbours ("ein Messwert
    # von $16,0$ Grad um $06{:}00$" for "at $06{:}00$ ... of $16.0$"; dob,
    # run 3 of 2026-11-25), so a span the sequence alignment left unmatched
    # is paired with an unmatched English span of the same normalized
    # content, as the guard compares multisets and does not mind the order
    paired_en = {id(e) for e, _ in pairs}
    paired_tr = {id(t) for _, t in pairs}
    pool = {}
    for e in en:
        if id(e) not in paired_en:
            pool.setdefault(dec(e[2]), []).append(e)
    for t in tr:
        if id(t) in paired_tr:
            continue
        cands = pool.get(dec(t[2]))
        if cands:
            pairs.append((cands.pop(0), t))
    pairs.sort(key=lambda p: p[1][0])
    out, shift = translated, 0
    for (ea, eb, e), (a, b, t) in pairs:
        if t == e:
            continue
        if dec(t) == dec(e):
            rep = e
        elif dec(t) == dec(e)[:-1] + "}$":
            # a brace inside the span is either one the model pulled in from
            # right after the English span (edgeweight: "$...\nrnodes$}") or
            # one it invented ("$\dataset}$" for "$\dataset$,", bootstrap,
            # run 5 of 2026-11-25, "Too many }'s" at compile time). The
            # English decides: it goes back outside only when the English
            # has one there and the translation has none yet
            follows_en = english[eb:eb + 1] == "}"
            follows_tr = out[b + shift:b + shift + 1] == "}"
            rep = e + "}" if follows_en and not follows_tr else e
        else:
            continue
        out = out[:a + shift] + rep + out[b + shift:]
        shift += len(rep) - (b - a)
    return out


def _repair_gls(english, translated, table, lang, known):
    """Undo the two things the model does to a \\gls key despite the prompt.

    It translates the key itself, \\gls{dataset} -> \\gls{Datensatz} or an
    inflected \\gls{Datensatzes}, and it links a noun the English left plain,
    one \\gls{cluster} too many (both in run 2 of 2026-11-25, each rejected
    twice). Both are mechanical. A translated key is put back from the
    English: the calls of both texts are aligned on the keys the model
    kept, and inside each gap between two kept keys a call whose argument
    is no key at all takes the English argument at the same position,
    provided the gap has as many of them as the English has calls there (so
    a gap where the model also dropped a call is left alone). A surplus
    call to a known key is replaced by the table's plain name, surplus
    counted from the end so the English first-use expansion stays where it
    was. Anything else is left for the guard."""
    pat = re.compile(r"\\(" + "|".join(GLS_CMDS) + r")\b(\[[^\]]*\])?\{([^}]*)\}")
    want = _arg_keys(english, GLS_CMDS)
    # First by name. A translated key usually spells the table's name, the
    # key itself in another case (ERM, Minimum), an inflected form of either
    # (Datenpunkts, orthonormale) or a run-together compound
    # (symmetrischeMatrix): normalize both sides to letters and digits and
    # take an exact match, else the closest name at ratio 0.8 or better,
    # keys the English entry links first. A call that resolves to a key
    # the English never links is a link the model added, and becomes the
    # plain text it was wrapped around (eigenvector, run 3 of 2026-11-25:
    # 13 translated keys, 1 surplus, and the positional pass alone could
    # not place them).
    def norm(x):
        return re.sub(r"[^a-z0-9äöüß]", "", (x or "").lower())
    names = {}
    def add(nm, key):
        n = norm(nm)
        if n and n not in names:
            names[n] = key
    for key in want:
        add(key, key)
    for key, row in table.items():
        for col in (f"name_{lang}", f"plural_{lang}", f"abbr_{lang}", "name_en"):
            add(row.get(col, ""), key)
    for key in known:
        add(key, key)
    want_norms = [n for n, k in names.items() if k in want]
    def resolve(arg):
        n = norm(arg)
        if n in names:
            return names[n]
        close = difflib.get_close_matches(n, want_norms, n=1, cutoff=0.8)
        if close:
            return names[close[0]]
        close = difflib.get_close_matches(n, list(names), n=1, cutoff=0.9)
        return names[close[0]] if close else None
    def by_name(m):
        arg = m.group(3).strip()
        if arg in known:
            return m.group(0)
        key = resolve(arg)
        if key is None:
            return m.group(0)
        if key in want:
            return "\\%s%s{%s}" % (m.group(1), m.group(2) or "", key)
        row = table.get(key, {})
        plain = row.get(f"plural_{lang}" if m.group(1).lower() == "glspl"
                        else f"name_{lang}") or row.get(f"name_{lang}") or arg
        return plain
    translated = pat.sub(by_name, translated)
    en_calls = [m.group(3).strip() for m in pat.finditer(english)]
    tr_m = list(pat.finditer(translated))
    tr_calls = [m.group(3).strip() for m in tr_m]
    if any(a not in known for a in tr_calls):
        sm = difflib.SequenceMatcher(
            None, en_calls, [a if a in known else None for a in tr_calls],
            autojunk=False)
        fix, ei, ti = {}, 0, 0
        for i, j, n in sm.get_matching_blocks():
            gap_en = en_calls[ei:i]
            unknown = [t for t in range(ti, j) if tr_calls[t] not in known]
            if unknown and len(unknown) == len(gap_en):
                fix.update(zip(unknown, gap_en))
            ei, ti = i + n, j + n
        for t in sorted(fix, reverse=True):
            m = tr_m[t]
            translated = (translated[:m.start()] + "\\%s%s{%s}"
                          % (m.group(1), m.group(2) or "", fix[t])
                          + translated[m.end():])
    have = _arg_keys(translated, GLS_CMDS)
    for key, n in have.items():
        extra = n - want.get(key, 0)
        row = table.get(key) or {}
        fallback = known.get(key, key) if isinstance(known, dict) else key
        if extra <= 0 or key not in known:
            continue
        calls = [m for m in pat.finditer(translated) if m.group(3).strip() == key]
        for m in reversed(calls[-extra:]):
            if m.group(1) == "glslink":
                # \glslink{key}{text}: the surplus call becomes its text
                mt = re.match(r"\{([^{}]*)\}", translated[m.end():])
                plain = mt.group(1) if mt else fallback
                end = m.end() + (mt.end() if mt else 0)
            else:
                plain = (row.get(f"plural_{lang}" if m.group(1).lower() == "glspl"
                                 else f"name_{lang}") or row.get(f"name_{lang}")
                         or fallback)
                end = m.end()
            translated = translated[:m.start()] + plain + translated[end:]
    return translated


def _outside_math(tex):
    """Character mask: True where the position is outside every math span."""
    mask = [True] * len(tex)
    for a, b, _ in _math_span_positions(tex):
        for i in range(a, b):
            mask[i] = False
    return mask


def _rewrap_gls(english, translated, table, lang):
    """A \gls call the model dropped comes back around the plain word it
    wrote instead: for every key the translation is short of, the table's
    singular or plural, standing as a whole word outside math and outside
    any braces, is wrapped once (backpropagation, run 3 of 2026-11-25:
    one \gls{layer} became "Schicht", rejected twice)."""
    want, have = _arg_keys(english, GLS_CMDS), _arg_keys(translated, GLS_CMDS)
    for key, n in want.items():
        short = n - have.get(key, 0)
        row = table.get(key)
        if short <= 0 or not row or not row.get(f"name_{lang}"):
            continue
        forms = [(row[f"name_{lang}"], "gls")]
        if row.get(f"plural_{lang}") and row[f"plural_{lang}"] != row[f"name_{lang}"]:
            forms.append((row[f"plural_{lang}"], "glspl"))
        for word, cmd in forms:
            if short <= 0:
                break
            mask = _outside_math(translated)
            for m in re.finditer(r"(?<![\w{\\])" + re.escape(word) + r"(?![\w}])",
                                 translated):
                if not all(mask[m.start():m.end()]):
                    continue
                translated = (translated[:m.start()] + "\\%s{%s}" % (cmd, key)
                              + translated[m.end():])
                short -= 1
                break
    return translated


def _rewrap_numbers(english, translated):
    """A number the English sets in math and the model wrote plain, "$2024$"
    become "2024", is wrapped again at its first plain occurrence outside
    math (bootstrap, run 3 of 2026-11-25)."""
    en = _counter(t for _, _, t in _math_span_positions(english)
                  if re.fullmatch(r"\$\s*-?\d+(\.\d+)?\s*\$", t))
    tr = _counter(t for _, _, t in _math_span_positions(translated))
    # never inside a figure, algorithm or table block: "1mm" in a TikZ
    # option became "$1$mm" and matrix failed to compile (run 9,
    # 2026-11-26); and a digit glued to a letter is a unit, not a number
    blocks = [False] * len(translated)
    for bm in re.finditer(r"\\begin\{(figure|algorithm|table)\}.*?\\end\{\1\}", translated, re.S):
        for i in range(bm.start(), bm.end()):
            blocks[i] = True
    for span, n in en.items():
        short = n - tr.get(span, 0)
        num = span.strip("$ ")
        while short > 0:
            mask = _outside_math(translated)
            hit = None
            for m in re.finditer(r"(?<![\w.,{\\$-])" + re.escape(num) + r"(?![\w.,}])",
                                 translated):
                if all(mask[m.start():m.end()]) and not any(blocks[m.start():m.end()]):
                    hit = m
                    break
            if hit is None:
                break
            translated = (translated[:hit.start()] + "$" + num + "$"
                          + translated[hit.end():])
            short -= 1
    return translated


def _trim_index(english, translated):
    """An \index call the model added is dropped, last ones first; the
    English entry's own calls are the count to keep (clustering, run 3 of
    2026-11-25: the model indexed the German term a second time)."""
    want = len(re.findall(r"\\index\{", english))
    calls = list(re.finditer(r"\\index\{[^}]*\}", translated))
    for m in reversed(calls[want:]):
        translated = translated[:m.start()] + translated[m.end():]
    return translated


def _macro_names(tex):
    """Multiset of the BOOK macros used (ml_macros.tex names only).

    Restricted to the book's own macros on purpose: a translation may
    legitimately gain an \\emph or lose a \\textit, but it may never gain,
    lose or rename a \\featurevec.
    """
    used = [m.group(1) for m in re.finditer(r"\\([A-Za-z@]+)", tex)
            if m.group(1) in BOOK_MACROS]
    return _counter(used)


def _environments(tex):
    return _counter(re.findall(r"\\begin\{([^}]*)\}", tex))


def _data_paths(tex):
    """CSV/PNG paths a figure reads — a translated caption must not move one."""
    return _counter(re.findall(r"\{((?:pythondemos|assets|\.\./[^}]*?)/[^}]*?"
                               r"\.(?:csv|png|jpg|pdf))\}", tex))


def signature(tex):
    return {
        "gls keys": _arg_keys(tex, GLS_CMDS),
        "citation keys": _arg_keys(tex, CITE_CMDS),
        "labels and refs": _arg_keys(tex, REF_CMDS),
        "math spans": _math_spans(tex),
        "book macros": _macro_names(tex),
        "environments": _environments(tex),
        "data files": _data_paths(tex),
        "index entries": {"count": len(re.findall(r"\\index\{", tex))},
    }


def _dollar_parity(tex):
    return len(re.findall(r"(?<!\\)\$", _unescape_mask(tex))) % 2


# articles whose gender or number is unambiguous in German, checked against
# the table's gender of the linked term: "zum \\gls{output}" with output =
# Ausgabe (f) rendered "zum Ausgabe" on the ann page (author, 2026-11-26)
_ARTICLE_GENDER = {"zur": {"f"}, "zum": {"m", "n"}, "vom": {"m", "n"}, "im": {"m", "n"},
                   "am": {"m", "n"}, "beim": {"m", "n"}, "das": {"n"}, "eine": {"f"},
                   "einen": {"m"}, "ein": {"m", "n"}, "jede": {"f"}, "jedes": {"n"},
                   "jeder": {"m", "f"}, "diese": {"f", "pl"}, "dieses": {"n"}, "dieser": {"m", "f", "pl"}}


def article_findings(translated, table, lang):
    """Articles that contradict the table's gender of the term they precede,
    and a definite article before a name that opens on a strong-form
    adjective ("das \\gls{deepnet}" renders "das tiefes Netz": German wants
    the weak form after der/die/das, which a \\gls cannot supply, so the
    sentence has to be built without the article, "ein tiefes Netz", or
    with the noun alone)."""
    out = []
    for m in re.finditer(r"\b([A-Za-zÄÖÜäöü]+)\s+\\([Gg]ls(?:pl)?)\{([\w-]+)\}", translated):
        art, cmd, key = m.group(1).lower(), m.group(2), m.group(3)
        row = table.get(key)
        if not row:
            continue
        gender = row.get("gender", "")
        plural = "pl" in cmd
        name = row.get(f"name_{lang}", "")
        shown = row.get(f"plural_{lang}") or name if plural else name
        after = translated[m.end():m.end() + 1]
        if after and (after == "-" or after.isalpha()):
            continue
        # "aus dieser einen \\gls{probability}" is the weakly inflected numeral
        # "ein" after a determiner (dative feminine), not a masculine
        # accusative article: the gender sits on the determiner, which the
        # repairs inflect (_inflect_weak_numeral). Reading the word before the
        # link alone refused the whole bootstrap translation twice
        # (2026-12-31).
        prev_words = translated[:m.start()].rstrip().split()
        prev = prev_words[-1].lower().strip("\u201e\u201c\"'(,") if prev_words else ""
        if art in ("ein", "eine", "einen", "einem", "eines") and prev in _WEAK_NUM_DETS:
            continue
        if art in _ARTICLE_GENDER and gender and not plural and gender not in _ARTICLE_GENDER[art]:
            out.append(f"'{m.group(1)} \\{cmd}{{{key}}}' renders '{m.group(1)} {name}', but {name} is {gender}: "
                       f"use the article of that gender, or write \\glslink{{{key}}}{{{name} in the needed case}}")
    return out


_WEAK = {"das": "e", "dem": "en", "den": "en", "des": "en", "diesem": "en", "diesen": "en", "dieses": "e",
         "jedem": "en", "jeden": "en", "jedes": "e", "einem": "en", "einen": "en", "eines": "en",
         "keinem": "en", "keinen": "en", "keines": "en", "zum": "en", "vom": "en", "im": "en", "am": "en", "beim": "en"}


# "während" is NOT here, and that is the point: it is a genitive
# preposition ("während des Trainings") and a conjunction ("während
# Boosting sie nacheinander trainiert"). In the prepositional reading a
# genitive determiner stands between it and the noun and does the
# licensing on its own, so the only occurrences this list would catch are
# the conjunction ones, where the noun is the SUBJECT of the clause and
# must stay nominative. It stood here until 2026-12-21 and turned
# "\\gls{boosting} sie nacheinander trainiert" into
# "\\glslink{boosting}{Boostings} sie nacheinander trainiert" on the
# published baselearner page; the reader gate proposed the right fix and
# the acceptance test refused it, because _repair_all would have undone
# it (author's proofreading, 2026-12-21).
_GEN_DET = ("des", "eines", "dieses", "jedes", "keines", "seines", "ihres", "unseres", "meines", "welches",
            "trotz", "wegen", "mittels", "anhand", "aufgrund", "innerhalb", "außerhalb", "statt", "anstelle")
_DAT_SG_DET = ("dem", "einem", "diesem", "jedem", "keinem", "seinem", "ihrem", "unserem", "welchem", "zum", "vom", "im", "am", "beim")
_ACC_SG_DET = ("den", "einen", "diesen", "jeden", "keinen", "seinen", "ihren", "unseren", "welchen")
# a bare number word is NOT in this list: "zwei", "drei", "vier" stood here
# until 2026-12-05, and a number word alone never marks the dative ("Zwei
# Datenpunkten", "bilden drei Clustern", "besitzt zwei Modellparametern" on
# the gd, gmm and gradient pages, issue #40; "die vier Datenpunkten", #38)
_DAT_PL_DET = ("den", "allen", "diesen", "jenen", "keinen", "ihren", "seinen", "unseren", "vielen", "wenigen",
               "einigen", "mehreren", "beiden", "von", "aus", "mit", "zu", "bei", "nach",
               "seit", "gegenüber", "samt", "nebst", "zwischen", "unter")


_NUMBER_WORDS = {"zwei", "drei", "vier", "fünf", "sechs", "sieben", "acht", "neun", "zehn",
                 "elf", "zwölf", "zwanzig", "dreißig", "vierzig", "fünfzig", "sechzig",
                 "siebzig", "achtzig", "neunzig", "hundert", "tausend"}
# an article right before a preposition makes the prepositional phrase an
# attribute ("die mit $2/m$ skalierten Singulärwerte"): the article's case holds
_ATTR_ARTICLES = {"die", "der", "das", "diese", "jene", "alle", "welche", "eine", "ein",
                  "keine", "jede", "jeder", "jedes"}
# adverbs that may stand between a preposition and the adjective of its phrase
_ADVERBS_OK = {"bereits", "schon", "noch", "bisher", "bislang", "nur", "erst", "zuvor",
               "ebenfalls", "jeweils",
               # manner adverbs before a participle: "eines zufällig
               # ausgewählten \gls{batch}" stayed in the nominative because
               # "zufällig" is neither an adjective ending nor a numeral
               # (stochGD caption, companion issue #106, finding 3)
               "zufällig", "gleichmäßig", "unabhängig", "paarweise",
               "stückweise", "lediglich", "ausschließlich"}
# the plural quantifiers that are dative only when nothing marks the case
# before them: "allen Merkmalen" is dative, "der beiden Merkmale" genitive
# and "die beiden Merkmale" nominative or accusative -- the word BEFORE the
# quantifier decides (featlearn published "der beiden neuen Merkmalen" and
# "die beiden gelernten Merkmalen", issue #36)
_PL_QUANT = {"beiden", "vielen", "wenigen", "einigen", "mehreren", "allen"}
# dative-plural determiners the bare-number rule must respect ("denselben
# zehn Datenpunkten", decisionregion; "ebendiesen drei", overfitting)
_DAT_PL_LEADS = {"denselben", "ebendiesen", "denjenigen", "solchen", "manchen", "welchen", "sämtlichen", "jenen"}
_PRONOUNS_EN = {"dessen", "deren", "denen", "ihren", "seinen", "meinen", "deinen", "unseren", "euren",
                "welchen", "jenen", "solchen", "manchen", "keinen", "einen"}
# the words after which an undetermined adjective + plural noun can only be
# dative: a preposition (no article between it and the adjective) or a
# conjunction joining it to a phrase in the same case
_BARE_LEADS = {"auf", "an", "in", "aus", "bei", "mit", "nach", "von", "zu", "über", "unter",
               "vor", "hinter", "neben", "zwischen", "seit", "gegenüber", "samt", "oder", "und",
               "sowie", "wie", "etwa", "beziehungsweise", "bzw."}
# a possessive determiner takes the MIXED declension: "seine euklidische
# Abstände" (gmm, issue #40, finding 9) needs "euklidischen" in the plural,
# while "seine empirische Verteilung" and "kein lineares Modell" are right
_POSSESSIVE = re.compile(r"(?:sein|ihr|unser|mein|dein|eur|euer|kein)(e|en|em|er|es)?$")
_POSS_FORMS = {st + e for st in ("sein", "ihr", "unser", "mein", "dein", "eur", "kein")
               for e in ("", "e", "en", "em", "er", "es")}
_ALL_DETS = _POSS_FORMS | set(_GEN_DET) | set(_DAT_SG_DET) | set(_ACC_SG_DET) | set(_DAT_PL_DET) | set(_WEAK) | {
    "beide", "alle", "viele", "einige", "mehrere", "wenige",
    "der", "die", "das", "dieser", "diese", "jeder", "jede", "eine", "keine", "einer", "keiner",
    "ihrer", "seiner", "unserer", "welcher", "welche", "solche", "ein", "kein"}
# group 6 is a case ending the model glued to the call ("\\glspl{feature}n",
# "\\gls{datapoint}s"); a rewrite to an inflected \\glslink drops it, since the
# link's text carries the ending. Until 2026-11-28 it survived the rewrite
# ("\\glslink{feature}{Merkmalen}n", 52 caches, rendered "Merkmalenn").
_LINK_PAT = re.compile(r"\b([A-Za-zÄÖÜäöü]+)((?:\s+(?:\$[^$]+\$|\d+|[a-zäöüß]+))*)\s+([A-Za-zÄÖÜäöüß]+-)?\\([Gg]ls(?:pl)?)\{([\w-]+)\}([a-zäöüß]{1,2})?(?![\w])")
_GLUED_PAT = re.compile(r"\\glslink\{([\w-]+)\}\{([^{}]*)\}([a-zäöüß]{1,2})(?![\w])")


_DP_FORMS = r"(?:\\gls\{datapoint\}|\\glslink\{datapoint\}\{[^{}]*\}|Datenpunkt(?:e|en|es|s)?)"
_CALQUE_HEAD = (r"(?:Verlust|Fehler|Vorhersage|Prognose|Verlustfunktion|"
                r"\\gls\{(?:loss|prediction|sqerrloss|zerooneloss|logloss|"
                r"hingeloss|lossfunc)\}[a-z]*)")
_CALQUE_PAT = re.compile(
    r"(" + _CALQUE_HEAD + r"[^.;:]{0,60}?)\bauf (einem|dem|diesem|jedem|einen|den|diesen|jeden) ("
    + _DP_FORMS + ")")
# the same calque with no determiner at all, which the pattern above cannot
# see: "der erwartete Verlust auf Datenpunkte, die gezogen werden"
# (overfitting, companion issue #61, finding 9). Only the loss family gates
# it, because only there has the German form been settled; after a verb the
# case is the verb's and both occur in this book ("abbilden auf" and
# "anwenden auf" take the accusative, "sich verhalten auf" the dative), so
# a bare "auf \glspl{datapoint}" is left alone outside this family.
_CALQUE_BARE_PAT = re.compile(
    r"(" + _CALQUE_HEAD + r"[^.;:]{0,60}?)\bauf (\\glspl\{datapoint\})(?![\w])")
_FUER = {"einem": "einen", "dem": "den", "diesem": "diesen", "jedem": "jeden",
         "einen": "einen", "den": "den", "diesen": "diesen", "jeden": "jeden"}


# The determiner forms whose CASE is unambiguous, and the form the same
# case takes for another gender. A German article carries gender, number
# and case at once, so only the forms that pin the case can be repaired:
# "einen" is accusative singular masculine and nothing else, so before a
# feminine name it becomes "eine". "eine" before a masculine name is left
# alone -- it could be nominative ("ein") or accusative ("einen"), and the
# sentence, not the table, decides which.
# which genders each fixable form is itself compatible with (the detector's
# _ARTICLE_GENDER covers only the forms it reports on, which is a smaller set)
_FIX_OK_GENDER = {
    "einen": {"m"}, "einem": {"m", "n"}, "eines": {"m", "n"}, "ein": {"m", "n"},
    "den": {"m"}, "dem": {"m", "n"}, "des": {"m", "n"}, "das": {"n"},
    "jedes": {"n"}, "jeden": {"m"}, "jedem": {"m", "n"},
    "dieses": {"n"}, "diesen": {"m"}, "diesem": {"m", "n"},
    "zum": {"m", "n"}, "vom": {"m", "n"}, "im": {"m", "n"}, "beim": {"m", "n"},
}

_DAT_PREPS = {"mit", "nach", "aus", "zu", "von", "bei", "seit", "gegenüber", "außer", "entgegen", "samt"}
# which genders "der"/"die"/"jeder"/"dieser" are right for in the NOMINATIVE
# (used only on a sentence-initial, capitalized form)
_NOM_OK = {"der": {"m"}, "die": {"f"}, "jeder": {"m"}, "dieser": {"m"}}
# the nominative singular of a determiner family, by gender
_NOM_BY_GENDER = {
    "das": {"m": "der", "f": "die"}, "der": {"n": "das", "f": "die"}, "die": {"m": "der", "n": "das"},
    "ein": {"f": "eine"}, "eine": {"m": "ein", "n": "ein"},
    "jede": {"m": "jeder", "n": "jedes"}, "jeder": {"f": "jede", "n": "jedes"}, "jedes": {"m": "jeder", "f": "jede"},
    "diese": {"m": "dieser", "n": "dieses"}, "dieser": {"f": "diese", "n": "dieses"}, "dieses": {"m": "dieser", "f": "diese"},
}
_ACC_PREPS = {"durch", "für", "gegen", "ohne", "um", "wider"}
# the two-way prepositions: dative for a place, accusative for a direction
# or, as this book uses them, for "via"/"about" ("über den Margin")
_TWOWAY_PREPS = {"in", "an", "auf", "über", "unter", "vor", "hinter", "neben", "zwischen"}
# plural determiners that are nominative, accusative or genitive and never
# dative, so a dative plural after them (with or without a number word) is
# wrong: "alle drei Datenpunkten", "Die drei Datenpunkten" (trainset,
# logloss, issue #48, findings 17 and 20)
_PL_NOM_LEADS = {"alle", "beide", "diese", "jene", "die", "der", "sämtliche", "welche", "keine"}

_ARTICLE_FIX = {
    # form  -> {target gender: corrected form}
    "einen": {"f": "eine", "n": "ein"},      # acc sg m
    "einem": {"f": "einer"},                 # dat sg m/n
    "eines": {"f": "einer"},                 # gen sg m/n
    "ein":   {"f": "eine"},                  # nom m / nom-acc n; f nom = f acc
    "den":   {"f": "die", "n": "das"},       # acc sg m
    "dem":   {"f": "der"},                   # dat sg m/n
    "des":   {"f": "der"},                   # gen sg m/n
    "das":   {"f": "die"},                   # nom-acc sg n
    # lowercase "der" and "die" before a NEUTER singular: no case of a neuter
    # noun takes either ("und der \gls{sgd} die nichtglatte Zielfunktion",
    # Subgradientenverfahren is neuter; linclass, issue #48, finding 7). The
    # same forms before a masculine noun stay: "der" is its nominative, "die"
    # could be "der" or "den" and the sentence decides
    "der":   {"n": "das"},
    "die":   {"n": "das"},
    "jedes": {"f": "jede"},
    "jeden": {"f": "jede"},
    "jedem": {"f": "jeder"},
    "dieses": {"f": "diese"},
    "diesen": {"f": "diese"},
    "diesem": {"f": "dieser"},
    "zum":   {"f": "zur"},                   # dat sg m/n
    "vom":   {"f": "von der"},
    "im":    {"f": "in der"},
    "beim":  {"f": "bei der"},
}


def _fix_article_gender(translated, table, lang):
    """A determiner whose gender contradicts the table's, rewritten.

    `article_findings` reports these and the entry goes back to the model,
    which is a coin toss on a long entry: bootstrap failed four times
    across three model samples on one "einen \\gls{probability}", where
    Wahrscheinlichkeit is feminine (2026-12-03). The repair is the same
    kind the case and adjective passes already do -- deterministic, from
    the table -- because a wrong-gender article still names its case, and
    the table names the gender. Only the forms in _ARTICLE_FIX are
    touched; an ambiguous one ("eine" before a masculine name, "der"
    before a neuter one) is left for the model and the report.
    """
    def fix(m):
        art, cmd, key = m.group(1), m.group(2), m.group(3)
        row = table.get(key)
        if not row or "pl" in cmd:
            return m.group(0)
        gender = row.get("gender", "")
        if not gender or gender not in ("m", "f", "n"):
            return m.group(0)
        lower = art.lower()
        ok = _FIX_OK_GENDER.get(lower) or _ARTICLE_GENDER.get(lower) or _NOM_OK.get(lower)
        before0 = translated[max(0, m.start() - 40):m.start()]
        prev0 = re.search(r"([A-Za-zÄÖÜäöüß]+)\s*$", before0)
        prev0 = prev0.group(1).lower() if prev0 else ""
        # "über der \gls{margin}" with a masculine Margin: "der" before a
        # masculine noun is its nominative, which no preposition governs, so
        # here the preposition decides -- dative "dem" after a dative one,
        # accusative "den" after an accusative one and after "über", which
        # the entries use for "via" (logloss, issue #48, finding 15); the
        # other two-way prepositions take the dative, their usual reading in
        # a mathematical text ("in dem Merkmalsraum", "auf dem Datenpunkt")
        prep_der = (lower == "der" and gender == "m"
                    and (prev0 in _DAT_PREPS or prev0 in _ACC_PREPS or prev0 in _TWOWAY_PREPS)
                    and not re.search(r",\s*$", before0))
        if (not ok or gender in ok) and not prep_der:
            return m.group(0)
        # the hyphen check below must run before the preposition decides:
        # "mit der \gls{batch}-Größe" agrees with Größe, not with Batch
        after0 = translated[m.end():m.end() + 1]
        if prep_der and after0 and (after0 == "-" or after0.isalpha()):
            return m.group(0)
        if prep_der:
            if prev0 in _DAT_PREPS or (prev0 in _TWOWAY_PREPS and prev0 != "über"):
                return m.group(0).replace(art, "dem", 1)
            return m.group(0).replace(art, "den", 1)
        # "der"/"die" before a neuter noun is corrected only where the word
        # before cannot be a head the article belongs to or a clause the
        # pronoun continues: not after a noun or a \gls call ("die Summe der
        # \gls{weight}" is a plural meant and a singular call, which
        # _restore_plural owns), not after a preposition, and after
        # "und"/"oder" only when a comma stands before the conjunction
        # ("Regression, und der \gls{sgd}" opens a clause; "liefert und die
        # \gls{lime} anpasst" continues a relative clause, sobolevspace)
        if lower in ("der", "die") and gender == "n":
            raw_prev0 = re.search(r"([A-Za-zÄÖÜäöüß]+)\s*$", before0)
            if not raw_prev0 or re.search(r"\}\s*$", before0):
                return m.group(0)
            pw = raw_prev0.group(1)
            if pw[:1].isupper() or pw.lower() in _DAT_PREPS or pw.lower() in _ACC_PREPS \
                    or pw.lower() in _TWOWAY_PREPS or pw.lower() in _GEN_DET:
                return m.group(0)
            if pw.lower() in ("und", "oder") and not re.search(r",\s*(?:und|oder)\s*$", before0):
                return m.group(0)
        # "den \gls{label}-Wert", "des \gls{datasetsize}s": a hyphen or a
        # glued letter after the call makes the term a modifier, and the
        # article agrees with the head noun ("Wert", m), not with the term
        # (book-wide run of 2026-12-03: eight such articles "repaired" wrong)
        after = translated[m.end():m.end() + 1]
        if after and (after == "-" or after.isalpha()):
            return m.group(0)
        before = translated[max(0, m.start() - 40):m.start()]
        # "der Ratio-Cut, den \gls{specclustering} minimiert": after a comma
        # the word is a relative pronoun agreeing with the noun BEFORE it, not
        # an article of the term after it (clustering, book-wide run of
        # 2026-12-03)
        if re.search(r",\s*$", before):
            return m.group(0)
        # a governing preposition decides the case, not the wrong article:
        # "gegenüber den \gls{x}" with a neuter x is dative ("dem"), and the
        # accusative reading of "den" gave "gegenüber das"
        prev = re.search(r"([A-Za-zÄÖÜäöüß]+)\s*$", before)
        prev = prev.group(1).lower() if prev else ""
        definite = lower in ("den", "dem", "das", "der", "die")
        indefinite = lower in ("ein", "eine", "einen", "einem", "einer", "eines")
        # A capitalized determiner that opens the sentence is its subject,
        # so the case is the nominative and the right form follows from the
        # gender alone: "Das \gls{rkhs} ist" -> "Der", "Eine \gls{counterfactual}"
        # -> "Ein", "Jede \gls{featurevec}" -> "Jeder". The lowercase forms stay
        # ambiguous (nominative or accusative) and are left to the reader.
        sentence_start = art[:1].isupper() and re.search(r"(?:^|[.!?:]\s+|\n\s*\n|\\\\\s*|\{\s*)$", before)
        if sentence_start and lower in _NOM_BY_GENDER:
            corrected = _NOM_BY_GENDER[lower].get(gender)
        elif prev in _DAT_PREPS and (definite or indefinite):
            corrected = {"m": "dem", "n": "dem", "f": "der"}[gender] if definite \
                else {"m": "einem", "n": "einem", "f": "einer"}[gender]
        elif prev in _ACC_PREPS and (definite or indefinite):
            corrected = {"m": "den", "n": "das", "f": "die"}[gender] if definite \
                else {"m": "einen", "n": "ein", "f": "eine"}[gender]
        else:
            corrected = _ARTICLE_FIX.get(lower, {}).get(gender)
        if not corrected or corrected == lower:
            return m.group(0)
        if art[:1].isupper():
            corrected = corrected[:1].upper() + corrected[1:]
        return m.group(0).replace(art, corrected, 1)

    return re.sub(r"\b([A-Za-zÄÖÜäöü]+)(?=\s)\s+\\([Gg]ls(?:pl)?)\{([\w-]+)\}",
                  fix, translated)


def _fix_compounds(translated, table, lang):
    """"\\gls{ml}-Methode" is English word order in a German hyphen: the
    page read "einer maschinellen Lernen-Methode" (explainability, issue
    #36, finding 1). German puts the head noun first and the linked term in
    the genitive after it, "Methode des maschinellen Lernens", which the
    table's genitive_de supplies; a feminine or plural term has no genitive
    ending and takes "der" with its nominative. A term without gender in the
    table is left alone, and so is a prefix the entry glued on purpose
    ("Wetter-\\gls{dataset}"), which _LINK_PAT handles."""
    def fix(m):
        call, key, link_text, noun = m.group(1), m.group(2), m.group(3), m.group(4)
        row = table.get(key)
        if not row:
            return m.group(0)
        g = row.get("gender", ""); gen = row.get("genitive_de", "")
        if " " not in (row.get(f"name_{lang}") or ""):
            return m.group(0)
        if g in ("m", "n") and gen:
            return f"{noun} des \\glslink{{{key}}}{{{gen}}}"
        if g in ("f", "pl"):
            # the bare call, so the adjective pass can give a name that
            # opens on an adjective its genitive ending after "der":
            # "Lösung der kleinsten Quadrate", not "der kleinste Quadrate"
            return f"{noun} der \\{'glspl' if g == 'pl' else 'gls'}{{{key}}}"
        return m.group(0)
    return re.sub(r"(\\[Gg]ls\{([\w-]+)\}|\\glslink\{([\w-]+)\}\{[^{}]*\})-([A-ZÄÖÜ][a-zäöüß]+)(?![\w-])",
                  lambda m: fix(_norm_compound(m)), translated)


class _norm_compound:
    """Give _fix_compounds one shape for both call forms."""
    def __init__(self, m):
        self._m = m
    def group(self, i):
        m = self._m
        if i == 1: return m.group(1)
        if i == 2: return m.group(2) or m.group(3)
        if i == 3: return ""
        if i == 4: return m.group(4)
        return m.group(0)


# Keys that were merged into another entry. A cached translation still
# carries the retired key, and since no entry defines it any more the
# German page prints the key itself: "Return, statevaluefunction," stood
# in the See-also line of /de/terms/policy.html the day the state-value
# entry was merged into valuefunction (2026-12-16). The English side fails
# loudly, because an unknown \gls breaks the book build; the German side
# fails quietly, which is why it needs a rule of its own. Add a row when an
# entry is merged, and --rerepair carries it into every cache without a
# model call.
RETIRED_KEYS = {"statevaluefunction": "valuefunction"}


def _fix_retired_keys(translated):
    """A \\gls call on a key that was merged into another entry."""
    out = translated
    for gone, now in RETIRED_KEYS.items():
        out = re.sub(r"(\\[Gg]ls(?:pl)?|\\glslink)\{" + re.escape(gone) + r"\}",
                     lambda m, n=now: m.group(1) + "{" + n + "}", out)
    return out


def _fix_link_genitive(translated, table, lang):
    """A \\glslink after a genitive determiner whose text is the nominative.

    "eines \\glslink{softclustering}{weichen Clustering}" (mvndist,
    companion issue #61, finding 2): the determiner is genitive, the link
    carries the table's name instead of its genitive, and the case pass
    cannot help because that pass writes a \\gls call into a \\glslink and
    leaves an existing link's text alone by design.

    The rule fires only when the text and the table's genitive differ in
    their last word alone, and that last word is a prefix of the genitive's
    ("Clustering" of "Clusterings"), so an adjective already inflected
    inside the link is kept and a link carrying a different name entirely
    is not touched.
    """
    def fix(m):
        det, key, text = m.group(1), m.group(2), m.group(3)
        row = table.get(key)
        gen = (row or {}).get(f"genitive_{lang}") or ""
        if not gen or text == gen:
            return m.group(0)
        a, b = text.split(), gen.split()
        if len(a) != len(b) or a[:-1] != b[:-1]:
            return m.group(0)
        if not b[-1].startswith(a[-1]) or b[-1] == a[-1]:
            return m.group(0)
        return f"{det} \\glslink{{{key}}}{{{gen}}}"
    # a hyphen or a glued continuation after the call marks a compound whose
    # genitive belongs to the HEAD noun, not to this element: "des
    # \glslink{label}{Label}-\glslink{vector}{Vektors}" is right and
    # "des Labels-Vektors" is not, and the same holds for the glued form
    # "\glslink{mean}{Mittelwert}\glslink{vector}{vektors}" and for a plain
    # hyphen compound such as "des Cluster-Index". The first draft of this
    # rule rewrote all three (2026-12-16).
    return re.sub(r"\b(eines|des)\s+\\glslink\{([\w-]+)\}\{([^{}]+)\}"
                  r"(?![-\w]|\\[Gg]ls)", fix, translated)


def _fix_adverb_adjective_case(translated):
    """A capitalized adjective between an adverb and a linked noun.

    "ein grob Fehlgemessenes \\gls{label}" (outlier, companion issue #61,
    finding 7): the adjective is a modifier, not a noun, so it is written
    small. The adverb before it is what tells the two apart, since a
    capitalized word in that position is otherwise a noun of its own.
    """
    return re.sub(r"\b((?:grob|stark|leicht|sehr|besonders|deutlich|knapp|"
                  r"fein|schwach|gering|hoch|weit|falsch|gut|schlecht)\s+)"
                  r"([A-ZÄÖÜ][a-zäöüß]+(?:e|en|em|er|es))(\s+\\[Gg]ls)",
                  lambda m: m.group(1) + m.group(2)[0].lower() + m.group(2)[1:]
                  + m.group(3), translated)


def _fix_calques(translated):
    """"der Verlust auf einem Datenpunkt" is an English calque; German says
    "für einen Datenpunkt" (author, 2026-11-28, zerooneloss). The dative
    link form "Datenpunkten"/"Datenpunkte" after "auf den" becomes the plural
    nominative/accusative, which \\glspl renders. The bare plural with no
    determiner is the same calque and is caught too, which is finding 9 of
    companion issue #61."""
    def fix(m):
        head, det, dp = m.group(1), m.group(2), m.group(3)
        if det == "den" and re.search(r"Datenpunkte", dp):
            return f"{head}für die \\glspl{{datapoint}}"
        if re.fullmatch(r"\\glslink\{datapoint\}\{Datenpunkt\}", dp):
            dp = "\\gls{datapoint}"
        if " für " in translated[max(0, m.start() - 40):m.end(1)]:   # "der 1 für eine falsche Vorhersage ..." keeps one für
            return f"{head}{'beim' if det == 'dem' else 'bei ' + det} {dp}"
        return f"{head}für {_FUER[det]} {dp}"
    out = _CALQUE_PAT.sub(fix, translated)
    out = _CALQUE_BARE_PAT.sub(lambda m: f"{m.group(1)}für {m.group(2)}", out)
    # the participle form: "der auf diesem Datenpunkt entstandene Verlust"
    out = re.sub(r"\bauf (einem|dem|diesem|jedem) (" + _DP_FORMS + r") (entstandene|anfallende|gemessene|erzielte|erreichte)",
                 lambda m: f"für {_FUER[m.group(1)]} {m.group(2)} {m.group(3)}", out)
    # "linear least squares", plain text since the key was merged into
    # leastsquares (2026-12-09), comes back as "lineare Methode der kleinsten
    # Quadrate", a compound no German textbook uses; the attested name is
    # "lineare Ausgleichsrechnung" (author's choice, 2026-12-09; the
    # numerics chapters title it so). The adjective keeps its ending.
    return re.sub(r"\b([Ll]ineare[nr]?) Methode der kleinsten Quadrate", r"\1 Ausgleichsrechnung", out)


_GLUED_CALL_PAT = re.compile(r"\\([Gg]ls(pl)?)\{([\w-]+)\}([a-zäöüß]{1,2})(?![\w])")


def _fix_projection_matrix(translated):
    """"The orthogonal projection matrix" is the matrix OF the orthogonal
    projection; the model's "orthogonale Matrix der Projektion" names an
    orthogonal matrix, which a projection of rank d' is not (rpca, issue
    #71, finding 1). The adjective moves to the projection, with the weak
    ending the genitive article gives it."""
    return re.sub(r"\borthogonale[nrms]?\s+(\\[Gg]ls\{matrix\}|\\glslink\{matrix\}\{[^{}]*\})\s+der\s+(\\gls\{projection\})",
                  r"\1 der orthogonalen \2", translated)


def _fix_spellings(translated, english=""):
    """Two slips of the German routine's sixth report (companion issue #50,
    2026-12-10). The model hyphenates the adjective made from a name,
    "der Gauß-sche Kernel" (kernelmethod, three times): Duden writes
    "Gaußsche", with any ending. And after a comma, "anhand der" followed
    by an article is a relative construction and takes the genitive
    pronoun, "die Metrik, anhand derer die Bildsegmentierung bewertet
    wird" (iou); "anhand der Kurve", with a noun after the article, is a
    plain prepositional phrase and stays."""
    out = re.sub(r"\bGauß-sch(e|en|em|er|es)\b", r"Gaußsch\1", translated)
    # "derecht zwischen $0$ und $1$" for "which lies strictly between"
    # (ridgeregression, issue #69, finding 8): two words run together
    out = re.sub(r"\bderecht\b", "der echt", out)
    # "Halbwertsbreite" for "half-width" (valset, relay #117, finding 4):
    # a Halbwertsbreite is the full width at half maximum, a different
    # quantity. The same page says "halbe Breite" correctly three times,
    # so the caption is the outlier. Gated on the English, since a real
    # Halbwertsbreite would be written that way in English too.
    if "half-width" in re.sub(r"\s+", " ", english).lower():
        out = re.sub(r"\bder\s+Halbwertsbreite\b", "der halben Breite", out)
        out = re.sub(r"\bdie\s+Halbwertsbreite\b", "die halbe Breite", out)
    # "Daten erzeugte mit" for "Data generated by" (trainset, relay #119):
    # "erzeugte" is the preterite or the attributive adjective, never the
    # participle this caption needs. One page in the edition against 56
    # that write "Daten erzeugt mit", so it is a slip, not a variant; and
    # it predates the memory, so --forget has nothing to drop.
    out = re.sub(r"\bDaten erzeugte(\s+(?:mit|durch))", r"Daten erzeugt\1", out)
    # "median absolute deviation" is the MEDIAN of the absolute deviations.
    # The model renders it "die mittlere absolute Abweichung", which is the
    # MEAN absolute deviation, a different statistic, and it does so on a
    # fresh translation too, so --forget cannot answer it (relay #117,
    # finding 3, variance). Gated on the English, since the mean absolute
    # deviation is a real quantity this book also names.
    if "median absolute deviation" in re.sub(r"\s+", " ", english).lower():
        out = re.sub(r"\bdie mittlere\s+absolute Abweichung(\s+vom Median)?",
                     "der Median der absoluten Abweichungen", out)
    # "Faktorenanalye" (ppca abstract, issue #63, finding 3): the model
    # drops the s of "Faktorenanalyse" and did so again when retranslated
    out = re.sub(r"\bFaktorenanaly(e|en)\b", r"Faktorenanalys\1", out)
    # "Decision Stumps" left standing in the German (boosting, relay #123,
    # finding 1). The term is not keyed, so it has no row in the term table
    # and its English is no recorded naming decision; and the same entry
    # writes "beim ersten Stumpf" for "for the first stump", so the German
    # word is the page's own already. A decision stump is an
    # "Entscheidungsstumpf", plural "Entscheidungsstümpfe", dative plural
    # "Entscheidungsstümpfen" -- and both occurrences of the plural stand
    # after a dative lead ("wie etwa den", "mit"), the apposition to a
    # hypothesis space and the AdaBoost run.
    if "decision stump" in re.sub(r"\s+", " ", english).lower():
        leads = "|".join(sorted(_DAT_PL_DET, key=len, reverse=True))
        out = re.sub(r"(?<![\w-])((?:" + leads + r")\s+)Decision Stumps(?![\w])",
                     r"\1Entscheidungsstümpfen", out)
        out = re.sub(r"(?<![\w-])Decision Stumps(?![\w])", "Entscheidungsstümpfe", out)
        out = re.sub(r"(?<![\w-])Decision Stump(?![\w])", "Entscheidungsstumpf", out)
    # The Synonyms line of sensattr (relay #102, finding 2, the author's
    # decision of 2026-12-30). The English names two, "protected attribute,
    # protected characteristic", and the model fills the second slot with a
    # variant of the entry's own name, "sensitives Merkmal" -- which is no
    # rendering of "protected characteristic" and carries the adjective the
    # table rejected (its note records "sensitiv 0" in the source it cites).
    # German has ONE word for both: Strotherm/Mueller/Hammer/Paassen,
    # "Fairness in KI-Systemen" (Springer, DOI 10.1007/978-3-658-43816-6_9),
    # writes "ein sensibles bzw. geschuetztes Merkmal", joining the two, and
    # never "geschuetzte Eigenschaft". So the German line names one synonym,
    # the same collapse the mean entry already makes for "expectation,
    # expected value" -> "Erwartungswert". A forced retranslation with the
    # reader gate reproduced the wrong line, so this is a rule, not a retry.
    if "protected attribute, protected characteristic" in re.sub(r"\s+", " ", english):
        out = re.sub(r"Synonyme:\s*[^.]*\.", "Synonyme: geschütztes Merkmal.", out)
    return re.sub(r",(\s+)anhand der (?=(?:die|der|das|ein|eine|einen|einem|einer|eines|jede|jeder|jedes|alle|\\gls)\b)",
                  r",\1anhand derer ", out)


_TEX_ACCENTS = {
    '\\"{a}': "ä", '\\"{o}': "ö", '\\"{u}': "ü",
    '\\"{A}': "Ä", '\\"{O}': "Ö", '\\"{U}': "Ü",
    '\\"a': "ä", '\\"o': "ö", '\\"u': "ü",
    '\\"A': "Ä", '\\"O': "Ö", '\\"U': "Ü",
    "{\\ss}": "ß", "\\ss{}": "ß",
}


def _fix_tex_accents(translated):
    """An umlaut the model wrote as a TeX escape, not as the letter.

    The LapMat retranslation of 2026-12-29 came back with 14 of them,
    `betr\\"{a}gt der gr\\"{o}{\\ss}te`, where every other cache in the
    edition carries the letters themselves. The structural guard cannot
    see it: `\\"` and `\\ss` are not book macros, so the signature is the
    same either way, and the PDF typesets correctly. What breaks is the
    site build: the accent's own braces close a link text early, so
    `\\glslink{connected}{zusammenh\\"{a}ngenden}` left `\\glslink`
    unconverted and the whole German page was dropped with "unconverted
    LaTeX commands". One page lost for one umlaut, and silently, since the
    English twin builds either way.
    """
    for esc, ch in _TEX_ACCENTS.items():
        translated = translated.replace(esc, ch)
    # "\\ss " before a letter: the space is the macro's terminator and goes
    return re.sub(r"\\ss(?=[a-zäöüß])", "ß", translated)


def _fold_glued_call(translated, table, lang):
    """A case ending the model glued to a bare call, "\\glspl{vector}n" for a
    dative plural, is folded into the table's form. The call renders the
    table's name or plural and the letter prints after it: "Vektorenn" on
    the featuremtx page (issue #38), "Zufallsvariablenn", "Labelsn" in
    five other caches, while "\\glspl{datapoint}n" happened to read right.
    The case pass leaves such a call alone whenever the table's dative
    plural equals the plural, and _strip_glued knows only \\glslink. A
    plural call with any ending becomes the dative plural; a singular call
    with -s or -es the genitive, with -n or -en the weak masculine form;
    an ending the table has no form for is dropped (2026-12-04)."""
    def fix(m):
        cmd, pl, key, end = m.group(1), m.group(2), m.group(3), m.group(4)
        row = table.get(key)
        if not row:
            return m.group(0)
        name = row.get(f"name_{lang}", ""); plural = row.get(f"plural_{lang}", "")
        gen = row.get("genitive_de", ""); datpl = row.get("datpl_de", "")
        cap = cmd[0] == "G"
        # the table's form where it has one; the model's own ending where the
        # table is silent ("des \\gls{decoder}s" -> "Decoders", no genitive
        # row) and the ending is a possible one; dropped only when the form
        # already ends in it ("Vektoren" + n) or it is no case ending at all
        if not row.get("gender"):
            # an adjective term ("eines \\gls{measurable}en Raums"): the
            # ending is the adjective inflection and stays, as link text; a
            # bare -n after a consonant is the model's slip for -en
            # ("diagonalisierbarn")
            if end == "n" and not name.endswith("e"):
                end = "en"
            form = name + end
        elif pl:
            if datpl and datpl != plural:
                form = datpl
            elif end in ("n", "en") and plural and (plural.endswith("e") or plural.endswith(("er", "el"))):
                form = plural + end          # the one safe dative rule: -e/-er/-el take -n
            else:
                form = ""                    # "Labels" + n, "Vektoren" + n: no such form
        else:
            weak = bool(gen) and row.get("gender") == "m" and gen.endswith("n") and gen != name
            if end in ("s", "es"):
                form = gen if gen and gen != name else (name + end if name and not name.endswith("s") else "")
            elif end in ("n", "en"):
                form = gen if weak else ""
            else:
                form = ""
        if not form:
            return f"\\{cmd}{{{key}}}"
        form = form[:1].upper() + form[1:] if cap else form
        return f"\\glslink{{{key}}}{{{form}}}"
    return _GLUED_CALL_PAT.sub(fix, translated)


def _strip_glued(translated):
    """A case ending the model glued after a \\glslink ("\\glslink{datapoint}
    {Datenpunkts}s", "\\glslink{undirectedgraph}{ungerichteten Graph}en") is
    folded into the link's text: dropped when the text already ends with it
    or with the genitive -s it duplicates, "n" alone after a final -e
    ("Abstände" + "en" = "Abständen" up to the umlaut the model chose),
    appended otherwise. An earlier rewrite left 52 caches with the ending
    standing behind the brace, rendered "Merkmalenn" (2026-11-28)."""
    def fix(m):
        key, text, end = m.groups()
        if text.endswith(end) or (end in ("s", "es") and text.endswith("s")):
            pass
        elif end == "en" and text.endswith("e"):
            text += "n"
        else:
            text += end
        return f"\\glslink{{{key}}}{{{text}}}"
    return _GLUED_PAT.sub(fix, translated)


def _between_tokens(between):
    """The words between a determiner and the call, a math span counting as
    one token whatever it contains."""
    return re.findall(r"\$[^$]+\$|\S+", between)


def _split_det(m):
    """(determiner, text between it and the call, prefix, cmd, key) from a
    _LINK_PAT match, the determiner being the last known one among the
    words before the call; None when there is none."""
    # a math span is one token however many spaces it holds: "von
    # $\nrcategories - 1$ \glspl{halfspace}" split into three words that
    # matched nothing and the dative was never written ("von $K - 1$
    # Halbräume", linclass, issue #48, finding 8)
    words = [m.group(1)] + _between_tokens(m.group(2))
    idx = max((i for i, w in enumerate(words)
               if w.lower() in _ALL_DETS and w.lower() not in _NUMBER_WORDS), default=None)
    if idx is None:
        return None
    between = words[idx + 1:]
    # every word between must be a numeral (digits or a number word), a math
    # span, or an adjective already in a weak form, -e or -en: "das
    # trainierte \gls{deepnet}" and "allen vierzig rohen \glspl{feature}"
    # were both refused here until the German routine's first report
    # quoted "das trainierte tiefes Netz" and "allen vierzig rohen
    # Merkmale" (companion issue #36, 2026-12-03)
    # an adverb between the preposition and the adjective ("aus bereits
    # vorhandenen \glspl{feature}", issue #38) does not open a new phrase
    if not all(re.fullmatch(r"\$[^$]+\$|\d+|[a-zäöüß]+en?", w) or w in _NUMBER_WORDS
               or w in _ADVERBS_OK for w in between):
        return None
    # a numeral AFTER an adjective opens a new phrase: "aus den vierzig rohen
    # zwei neue \glspl{feature}" is "aus den vierzig rohen [Messwerten]" and
    # then an accusative "zwei neue Merkmale", which went dative on the first
    # run (featlearn, 2026-12-03)
    seen_adj = False
    for w in between:
        if w in _ADVERBS_OK:
            continue
        is_num = w.isdigit() or w in _NUMBER_WORDS
        if is_num and seen_adj:
            return None
        if not is_num and not w.startswith("$"):
            seen_adj = True
    return words[idx], between, m.group(3) or "", m.group(4), m.group(5)


def _rebuild(m, art, between, link):
    """The matched text with everything from the determiner on replaced:
    words before the determiner stay, the determiner and the between words
    are kept, the call becomes the link."""
    # Everything before the call (a glued prefix included) stays as written,
    # line breaks and all; the call and a glued case ending become the link.
    # Until 2026-11-28 the determiner was located by rfind on a single-spaced
    # copy of the words, which fails across a line break ("den\n\t\t
    # vollständigen \\gls{graph}") and then spliced the link into the call
    # itself: "\\gls{graphden vollständigen \\glslink{graph}{Graphen}", 17
    # caches on 2026-11-27, 17 German pages lost from the site.
    orig = m.group(0)
    call_abs = m.start(3) if m.group(3) else m.start(4) - 1
    head = orig[:call_abs - m.start(0)].rstrip()
    return head + " " + link


# a hyphen and a head right after a call: "\gls{ensemble}-Verfahrens",
# "\gls{token}-basierten", "\gls{label}-\gls{vector}"
_HYPHEN_HEAD = re.compile(r"-(?:[A-ZÄÖÜ]|[a-zäöüß]{3,}|\\[Gg]ls)")


def _inflect_cases(translated, table, lang):
    """The oblique cases a \\gls cannot render, written as \\glslink from the
    table's genitive_de and datpl_de (de.wiktionary, 2026-11-26): "eines
    \\gls{randomvector}" -> "eines \\glsgen{randomvector}",
    "den \\glspl{datapoint}" -> "den \\glslink{datapoint}{Datenpunkten}", and
    a weak masculine noun (genitive = name + n/en: Gradient) in the
    accusative and dative singular, "den \\glslink{gradient}{Gradienten}".
    A hyphenated prefix glued to the call ("Wetter-\\gls{dataset}") goes into
    the link's text. The adjective repair runs after this one and leaves a
    \\glslink alone."""
    def fix(m):
        sd = _split_det(m)
        if not sd:
            return m.group(0)
        art, between, prefix, cmd, key = sd
        row = table.get(key)
        if not row:
            return m.group(0)
        # the first element of a hyphen compound never inflects, its head
        # does: "eines \gls{ensemble}-Verfahrens" keeps the bare call,
        # where a genitive here rendered "eines Ensembles-Verfahrens"
        # (baselearner, relay #121, finding 4). A genitive that is also
        # the linking form of the compound ("Gewichts-Vektor") is the
        # exception the glue pass already makes
        if (_HYPHEN_HEAD.match(translated[m.end():])
                and (row.get("genitive_de") or "") not in _GLUE_PREFIXES):
            return m.group(0)
        a = art.lower(); plural = "pl" in cmd; g = row.get("gender", "")
        # "die mit $2/m$ skalierten quadrierten \glspl{singularvalue} sind":
        # an article right before the preposition makes the prepositional
        # phrase an attribute of the noun, whose case the ARTICLE sets
        # (nominative plural here); the preposition governs only the words
        # between (issue #38, featuremtx)
        # Only when the preposition's object is a math span: "die aus denselben
        # zehn \glspl{datapoint} gelernt wurden" is a relative clause whose
        # dative is right, and a first version of this rule undid it
        # ... and only when an adjective or participle stands between the
        # math and the noun: "ein Durchschnitt von $K - 1$ \glspl{halfspace}"
        # has the noun as the preposition's own object (dative), while "die
        # mit $2/m$ skalierten \glspl{singularvalue}" wraps the phrase in
        # the article's noun (linclass, issue #48, finding 8)
        if (a in _DAT_PREPS or a in _ACC_PREPS) and len(between) >= 2 and between[0].startswith("$"):
            words = [m.group(1)] + _between_tokens(m.group(2))
            idx = max(k for k, w in enumerate(words) if w == art)
            prev_word = (words[idx - 1] if idx > 0
                         else (re.search(r"([A-Za-zÄÖÜäöüß]+)\s*$",
                                         translated[max(0, m.start() - 30):m.start()]) or [None, ""])[1])
            if (prev_word or "").lower() in _ATTR_ARTICLES:
                return m.group(0)
            # the article may stand further back in the same phrase: "Die
            # zwei durch spektrales Clustering mit $k = 2$ gefundenen
            # \glspl{cluster} sind" is nominative (specclustering). Walk back
            # over adjectives, nouns, number words and prepositions; a verb
            # or punctuation ends the phrase
            if True:
                back = re.findall(r"\\[A-Za-z]+(?:\{[^{}]*\})*|[A-Za-zÄÖÜäöüß]+|[.,;:()]",
                                  translated[max(0, m.start() - 120):m.start()]) + words[:idx]
                for w in reversed(back[-8:]):
                    lw = w.lower()
                    if lw in _ATTR_ARTICLES:
                        return m.group(0)
                    if w in ".,;:()" or w.startswith("\\"):
                        break
                    if (lw in _DAT_PREPS or lw in _ACC_PREPS or lw in _TWOWAY_PREPS
                            or lw in _NUMBER_WORDS or w[:1].isupper()
                            or re.fullmatch(r"[a-zäöüß]+(?:e|en|er|es|em)", lw)):
                        continue
                    break
        name = row.get(f"name_{lang}", ""); gen = row.get("genitive_de", ""); datpl = row.get("datpl_de", "")
        # "dieses Minimums", "jedes Merkmals": for a NEUTER noun these forms
        # are also nominative and accusative ("dieses Minimum beträgt"), so
        # the genitive is inferred for a masculine noun only (issue #36)
        if a in ("dieses", "jedes", "welches") and g != "m":
            return m.group(0)
        # a plural quantifier right after die/der is nominative, accusative
        # or genitive plural, never dative: leave the \glspl as it is
        if plural and a in _PL_QUANT:
            # the window must end at the QUANTIFIER, which is rarely the
            # first word of the match: with "die Summe der \\glspl{variance}
            # der beiden \\glspl{feature}" it ended after "der" and the
            # guard never fired, so a genitive plural went dative. It did no
            # visible harm while a later pass undid the \\glslink; the case
            # commands of 2026-12-21 are stable, so the guard has to be
            # right.
            det_at = m.start() + m.group(0).find(art)
            before = translated[max(0, det_at - 12):det_at + len(art)]
            # case-insensitively: "Die beiden \\glspl{eigenvalue} summieren
            # sich" opens a sentence, and a capital D slipped past the guard
            if re.search(r"\b(die|der|diese|jene)\s+" + re.escape(art) + r"$",
                         before, re.IGNORECASE):
                return m.group(0)
        form = None
        if plural:
            if a in _DAT_PL_DET and datpl and datpl != (row.get(f"plural_{lang}") or ""):
                form = datpl
        else:
            weak = bool(gen) and g == "m" and gen.endswith(("en", "n")) and gen != name and re.sub(r"e?n$", "", gen) == name.rstrip("e")
            if a in _GEN_DET and gen and g in ("m", "n"):
                form = gen
            elif (a in _DAT_SG_DET or a in _ACC_SG_DET) and weak:
                form = gen
        if not form:
            return m.group(0)
        # the case command carries the form from the entry's own field; a
        # glued prefix ("Wetter-\\gls{dataset}") still needs a literal link
        which = "gen" if form == gen else "datpl"
        if not prefix:
            out = ("Gls" if cmd[0] == "G" else "gls") + which
            return _rebuild(m, art, between, f"\\{out}{{{key}}}")
        if cmd[0] == "G":
            form = form[:1].upper() + form[1:]
        return _rebuild(m, art, between, f"\\glslink{{{key}}}{{{prefix}{form}}}")
    return _LINK_PAT.sub(fix, translated)


# a genitive form right after a subordinating conjunction is the SUBJECT of
# that clause, never a genitive attribute: "während Boostings sie trainiert".
# Coordinators are deliberately absent, since "des Hypothesenraums oder
# Modells" keeps the genitive of the first conjunct (6 such places in the
# caches, 2026-12-21).
_SUBORD = {"während", "als", "wenn", "weil", "dass", "ob", "obwohl", "damit",
           "sobald", "bevor", "nachdem", "falls", "solange", "indem", "sofern",
           "wohingegen", "sodass"}


def _case_commands(translated, table, lang):
    """Two jobs, both about the case commands of the German edition.

    First the migration: a \\glslink whose text is exactly the table's
    genitive or dative plural becomes \\glsgen or \\glsdatpl, so the form
    is looked up in the entry instead of standing in the text. Then the
    audit the commands make possible: a genitive standing right after a
    subordinating conjunction is a subject, so it goes back to \\gls.
    """
    if lang != "de":
        return translated

    def to_command(m):
        key, txt = m.group(1), m.group(2)
        row = table.get(key) or {}
        name = (row.get("name_de") or "").strip()
        plural = (row.get("plural_de") or "").strip()
        datpl = (row.get("datpl_de") or "").strip()
        gen = (row.get("genitive_de") or "").strip()
        for field, which in (("genitive_de", "gen"), ("datpl_de", "datpl")):
            form = (row.get(field) or "").strip()
            if not form or form == name:
                continue
            # only a form unique to that case may be renamed into a case
            # command. "Zufallsvariablen" is the plural AND the dative
            # plural of a feminine, and the model writes it as the oblique
            # singular too, so calling it a dative plural would be a label
            # the text does not support: variance came back with ten of
            # them (2026-12-21). An ambiguous form keeps its \\glslink,
            # where the text itself carries the word.
            # the test is symmetric: "gewichteten Graphen" is the genitive
            # singular AND the dative plural of a masculine weak noun, so
            # neither command may claim it (weightedgraph, 2026-12-23)
            if which == "gen" and gen in (plural, datpl):
                continue
            if which == "datpl" and datpl in (plural, gen):
                continue
            if txt == form:
                return f"\\gls{which}{{{key}}}"
            if txt == form[:1].upper() + form[1:]:
                return f"\\Gls{which}{{{key}}}"
        return m.group(0)
    translated = re.sub(r"\\glslink\{([\w-]+)\}\{([^{}]*)\}", to_command, translated)

    def genitive_slot(m):
        """The mirror audit: a dative plural standing right after a
        genitive-SINGULAR determiner is a genitive, whatever the table once
        said. "ein \\gls{unbiasedest} des \\glsdatpl{risk}" came from a row
        whose dative-plural cell held the genitive (randomexperiment,
        2026-12-23); the row is corrected, and this keeps the cache right."""
        key = m.group(3)
        if not ((table.get(key) or {}).get("genitive_de") or "").strip():
            return m.group(0)
        return f"{m.group(1)}\\{'Glsgen' if m.group(2)[0] == 'G' else 'glsgen'}{{{key}}}"
    translated = re.sub(r"((?<![\w])(?:des|eines|dieses|jedes|seines|ihres|unseres|dessen)\s+)"
                        r"\\([Gg]lsdatpl)\{([\w-]+)\}", genitive_slot, translated)

    def to_link(m):
        """The reverse, for a cache migrated before the ambiguity rule: a
        case command whose form is not unique to that case says more than
        the text supports, so it goes back to a link that carries the word
        itself."""
        cmd, key = m.group(1), m.group(2)
        row = table.get(key) or {}
        name = (row.get("name_de") or "").strip()
        plural = (row.get("plural_de") or "").strip()
        datpl = (row.get("datpl_de") or "").strip()
        gen = (row.get("genitive_de") or "").strip()
        want_gen = cmd.lower().endswith("gen")
        form = gen if want_gen else datpl
        ambiguous = (gen in (plural, datpl)) if want_gen else (datpl in (plural, gen))
        if not form or not ambiguous:
            return m.group(0)
        if cmd[0] == "G":
            form = form[:1].upper() + form[1:]
        return f"\\glslink{{{key}}}{{{form}}}"
    translated = re.sub(r"\\([Gg]lsgen|[Gg]lsdatpl)\{([\w-]+)\}", to_link, translated)

    def unlicensed(m):
        before = re.findall(r"[A-Za-zÄÖÜäöüß]+", translated[max(0, m.start() - 40):m.start()])
        if before and before[-1].lower() in _SUBORD:
            return ("\\Gls" if m.group(1)[0] == "G" else "\\gls") + "{" + m.group(2) + "}"
        return m.group(0)
    return re.sub(r"\\([Gg]lsgen)\{([\w-]+)\}", unlicensed, translated)


def _fix_bogus_gls(text):
    """A command the model made up by merging two it knows, \\glspllink{k}{t}
    for \\glslink{k}{t}, becomes the real one. The 3 Dec translation of
    randomexperiment carried two; the structural guard counted neither (no
    known command matches) and the site build failed on the page
    ("unconverted LaTeX commands"), the first German page lost that way
    (2026-12-04)."""
    return re.sub(r"\\[Gg]lspllink\{", r"\\glslink{", text)


_FEM_GEN_ART = {"des": "der", "eines": "einer", "dieses": "dieser", "jedes": "jeder",
                "keines": "keiner"}


def _undo_feminine_genitive(translated, table, lang):
    """A feminine noun never takes a genitive -s: "des \\glslink{datasetsize}
    {Datensatzgrößes}" and "des \\gls{datasetsize}s" (featurevec, issue #38)
    go back to the nominative call with the feminine article, "der
    \\gls{datasetsize}". Masculine and neuter names are left alone, since
    there the form is a legitimate genitive."""
    def fix(m):
        art, key, text, glued = m.group(1), m.group(2), m.group(3), m.group(4)
        row = table.get(key)
        if not row or row.get("gender") != "f":
            return m.group(0)
        name = row.get(f"name_{lang}", "")
        if text is not None and text not in (name + "s", name + "es"):
            return m.group(0)
        if text is None and glued not in ("s", "es"):
            return m.group(0)
        return f"{_FEM_GEN_ART[art.lower()]} \\gls{{{key}}}"
    return re.sub(r"\b(des|eines|dieses|jedes|keines)\s+(?:\\glslink\{([\w-]+)\}\{([^{}]+)\}"
                  r"|\\gls\{([\w-]+)\}([a-z]{1,2})(?![\w]))",
                  lambda m: fix(_FemMatch(m)), translated)


class _FemMatch:
    """Normalize the two alternatives of _undo_feminine_genitive's pattern to
    (article, key, link text or None, glued ending or None)."""
    def __init__(self, m):
        self._m = m
        self.groups_ = (m.group(1), m.group(2) or m.group(4), m.group(3), m.group(5))
    def group(self, i=0):
        return self._m.group(0) if i == 0 else self.groups_[i - 1]




_ADJ_KEY_PREPS = {"von", "mit", "aus", "bei", "nach", "zu", "seit", "gegenüber", "samt", "zwischen"}


def _adjective_ending(a, g, plural):
    """The ending an adjective takes after determiner `a` before a noun of
    gender `g`; None where the determiner does not pin it."""
    if a in _WEAK or a in ("einer", "keiner", "ihrer", "seiner", "unserer", "welcher"):
        return _WEAK.get(a, "en")
    if a in ("der", "dieser", "jeder"):
        return "e" if (g == "m" and not plural) else "en"
    if a in ("die", "diese", "jede", "eine", "keine", "welche", "solche"):
        return "en" if plural else "e"
    pm = _POSSESSIVE.fullmatch(a)
    if pm and pm.group(1) == "e":
        return "en" if plural else "e"       # "seine euklidischen Abstände", "seine empirische Verteilung"
    if pm and pm.group(1) in ("en", "em", "er", "es"):
        return "en"
    if a in ("ein", "kein") and not plural:
        return {"m": "er", "n": "es", "f": "e"}.get(g)
    if a in ("beide", "alle", "sämtliche") and plural:
        return "en"
    if a in ("viele", "einige", "mehrere", "wenige", "andere", "manche") and plural:
        return "e"                        # the strong ending after an indefinite quantifier
    if plural and a in _ADJ_KEY_PREPS:
        return "en"                       # dative plural without an article
    return None


def _inflect_adjective_keys(translated, table, lang):
    """An adjective that is itself a linked term, between a determiner and a
    linked noun: "eines \\gls{connected} \\gls{graph}" renders "eines
    zusammenhängend Graph" (graphclustering, issue #40, finding 16), since
    an adjective row has no gender and a \\gls renders the bare form. The
    determiner gives the adjective its ending and the noun its case from the
    table ("eines zusammenhängenden Graphen", "ein konvexes
    Optimierungsproblem", "von orthonormalen Vektoren"); a multi-word
    adjective row (unabhängig und identisch verteilt) is left alone."""
    def fix(m):
        art, acmd, akey, ncmd, nkey = m.group(1), m.group(2), m.group(3), m.group(4), m.group(5)
        arow, nrow = table.get(akey), table.get(nkey)
        if not arow or not nrow or arow.get("gender") or not nrow.get("gender"):
            return m.group(0)
        adj = arow.get(f"name_{lang}", "")
        if not adj or " " in adj or "-" in adj or not adj[0].islower():
            return m.group(0)
        a = art.lower(); plural = "pl" in ncmd; g = nrow.get("gender", "")
        end = _adjective_ending(a, g, plural)
        if end is None:
            return m.group(0)
        adj_text = (adj[:-1] if adj.endswith("e") else adj) + end
        if acmd[0] == "G":
            adj_text = adj_text[:1].upper() + adj_text[1:]
        name = nrow.get(f"name_{lang}", ""); gen = nrow.get("genitive_de", ""); datpl = nrow.get("datpl_de", "")
        form = None
        if plural:
            if (a in _DAT_PL_DET or a in _ADJ_KEY_PREPS) and datpl and datpl != (nrow.get(f"plural_{lang}") or ""):
                form = datpl
        else:
            weak = bool(gen) and g == "m" and gen.endswith(("en", "n")) and gen != name
            if a in _GEN_DET and gen and g in ("m", "n"):
                form = gen
            elif (a in _DAT_SG_DET or a in _ACC_SG_DET) and weak:
                form = gen
        if form and ncmd[0] == "G":
            form = form[:1].upper() + form[1:]
        noun = f"\\glslink{{{nkey}}}{{{form}}}" if form else f"\\{ncmd}{{{nkey}}}"
        return f"{art} \\glslink{{{akey}}}{{{adj_text}}} {noun}"
    out = re.sub(r"\b([A-Za-zÄÖÜäöü]+)\s+\\([Gg]ls)\{([\w-]+)\}\s+\\([Gg]ls(?:pl)?)\{([\w-]+)\}(?![\w-])",
                 fix, translated)

    # A multi-word adjective row before a linked plural with NO determiner:
    # "setzen \gls{iid} \glspl{rv} voraus" rendered "unabhängig und
    # identisch verteilt (u.i.v.) Zufallsvariablen" (samplesize, issue #71,
    # finding 5). The lead word fixes the ending of the row's last word: a
    # dative preposition takes -en and the noun's dative plural, an
    # accusative preposition or a lowercase word (a verb, an adverb, a
    # conjunction) the strong -e, a capitalized word, i.e. a noun the phrase
    # is an attribute of ("Realisierungen u.i.v. Zufallsvariablen"), the
    # genitive -er. A determiner is left to the rule above, a two-way
    # preposition alone, since the governing word decides there. The first
    # occurrence keeps the abbreviation the bare call would have printed.
    def multi(m):
        lead, acmd, akey, ncmd, nkey = m.groups()
        arow, nrow = table.get(akey), table.get(nkey)
        if not arow or not nrow or arow.get("gender") or not nrow.get("gender"):
            return m.group(0)
        adj = arow.get(f"name_{lang}", "")
        if not adj or " " not in adj or "-" in adj or not adj[0].islower():
            return m.group(0)
        l = lead.lower()
        if l in _ALL_DETS or l in _TWOWAY_PREPS or l in _NUMBER_WORDS:
            return m.group(0)
        form = None
        if l in _DAT_PREPS or l in _ADJ_KEY_PREPS:
            end = "en"
            datpl = nrow.get("datpl_de", "")
            if datpl and datpl != (nrow.get(f"plural_{lang}") or ""):
                form = datpl
        elif l in _ACC_PREPS or not lead[0].isupper():
            end = "e"
        else:
            end = "er"
        head, last = adj.rsplit(" ", 1)
        last = (last[:-1] if last.endswith("e") else last) + end
        text = f"{head} {last}"
        abbr = arow.get(f"abbr_{lang}", "")
        if abbr and not re.search(r"\\[Gg]ls(?:pl)?\{" + re.escape(akey) + r"\}|\\glslink\{" + re.escape(akey) + r"\}",
                                  m.string[:m.start()]):
            text += f" ({abbr})"
        if acmd[0] == "G":
            text = text[:1].upper() + text[1:]
        if form and ncmd[0] == "G":
            form = form[:1].upper() + form[1:]
        noun = f"\\glslink{{{nkey}}}{{{form}}}" if form else f"\\{ncmd}{{{nkey}}}"
        return f"{lead} \\glslink{{{akey}}}{{{text}}} {noun}"
    out = re.sub(r"(?<![\w-])([A-Za-zÄÖÜäöüß]+)\s+\\([Gg]ls)\{([\w-]+)\}\s+\\([Gg]lspl)\{([\w-]+)\}(?![\w-])",
                 multi, out)

    # the same row already linked in the weak -en form right after a noun or
    # a plural call, where the phrase is a genitive attribute: "$20$
    # \\glspl{realization} \\glslink{iid}{unabhängig und identisch verteilten}
    # \\glspl{rv}" needs "verteilter" (probdist, issue #63, finding 4);
    # "von ... verteilten" keeps its dative
    def weak_after_noun(m):
        lead, akey, text, tail = m.groups()
        arow = table.get(akey)
        adj = (arow or {}).get(f"name_{lang}", "")
        if not arow or arow.get("gender") or " " not in adj:
            return m.group(0)
        last = adj.rsplit(" ", 1)[1]
        stem = last[:-1] if last.endswith("e") else last
        tm = re.fullmatch(re.escape(adj.rsplit(" ", 1)[0]) + r" " + re.escape(stem) + r"en((?: \([^()]*\))?)", text)
        if not tm:
            return m.group(0)
        return f"{lead} \\glslink{{{akey}}}{{{adj.rsplit(' ', 1)[0]} {stem}er{tm.group(1)}}}{tail}"
    return re.sub(r"((?:\\[Gg]lspl\{[\w-]+\}|(?<![\w-])[A-ZÄÖÜ][a-zäöüß]+))\s+\\glslink\{([\w-]+)\}\{([^{}]+)\}(\s+\\[Gg]lspl\{[\w-]+\})",
                  weak_after_noun, out)


_ECHO_LEAD = r"(?:als\s+)?(?:(?:ein|eine|einer|eines|einem|einen|der|die|das|des|dem|den)\s+)?(?:[a-zäöüß]+(?:er|es|en|e)\s+)*"


def _fold_echo(translated, table, lang):
    """A linked term the German compound already contains, parked by the model
    in a parenthesis or after "als": "den Funktionswert (\\gls{function})",
    "der \\gls{em} (als iterativer \\gls{algorithm})", "der \\gls{em} als
    \\gls{algorithm}", "einer Faltungsschicht (\\gls{layer})" (issues #38
    and #40). The structural guard obliges the model to keep every key of
    the English, and "EM-Algorithmus" has already used the word that
    \\gls{algorithm} would render, so the model has nowhere to put it. The
    repair gives the key to the word that absorbed it -- the word becomes
    the link, or an invisible \\glslink{key}{} follows a call -- and drops
    the parenthesis with its article and adjectives, which the English does
    not have ("the EM algorithm"); text after the key inside the parenthesis
    is kept in the sentence ("Der EM-Algorithmus zum Lernen der
    Modellparameter eines GMM reduziert sich"). A call before the parenthesis
    is written out in full, since "der EM" is the abbreviation the English
    also uses but German does not read as a noun phrase."""
    def last_word(name):
        return re.split(r"[\s-]+", name.strip())[-1].lower() if name else ""

    def rendered(x):
        mm = re.match(r"\\([Gg]ls(pl)?)\{([\w-]+)\}$", x)
        if mm:
            row = table.get(mm.group(3), {})
            return ((row.get(f"plural_{lang}") or row.get(f"name_{lang}", "")) if mm.group(2)
                    else row.get(f"name_{lang}", ""))
        mm = re.match(r"\\glslink\{([\w-]+)\}\{([^{}]*)\}$", x)
        if mm:
            return mm.group(2)
        return x

    def as_link(x):
        mm = re.match(r"\\([Gg]ls(pl)?)\{([\w-]+)\}$", x)
        if mm:
            full = rendered(x)
            if mm.group(1)[0] == "G":
                full = full[:1].upper() + full[1:]
            return f"\\glslink{{{mm.group(3)}}}{{{full}}}"
        return x

    def fix(m):
        x, inner, als_key = m.group(1), m.group(2), m.group(3)
        if inner is not None:
            # the key may already be an inflected link, "(eines speziellen
            # \glslink{algorithm}{Algorithmus})" after the case pass (gmm)
            mk = re.match(r"\s*" + _ECHO_LEAD + r"\\(?:[Gg]ls(?:pl)?\{([\w-]+)\}|glslink\{([\w-]+)\}\{[^{}]*\})(.*)$",
                          inner, re.S)
            if not mk:
                return m.group(0)
            key, tail = mk.group(1) or mk.group(2), mk.group(3)
        else:
            key, tail = als_key, ""
        row = table.get(key)
        if not row:
            return m.group(0)
        if inner is not None and re.match(r"\s*(?:siehe|vgl\.?|s\.)\s", inner):
            return m.group(0)        # a cross-reference the English has too
        name = row.get(f"name_{lang}", "")
        if " " in name.strip():
            # "biometrische Daten als personenbezogene Daten" shares a head
            # noun and is a statement, not an echo: one-word names only
            return m.group(0)
        word = last_word(name)
        host = rendered(x).lower()
        if (len(word) < 4 or word not in host
                or re.search(r"\\(?:[Gg]ls(?:pl)?|glslink)\{" + re.escape(key) + r"\}", x)):
            return m.group(0)
        tail = tail.strip()
        if tail and not re.match(r"[a-zäöüß\\]", tail):
            return m.group(0)        # a comma, a citation, a semicolon: not a gloss
        if re.match(r"\\[Gg]ls", x):
            out = as_link(x) + f"\\glslink{{{key}}}{{}}"
        elif x.startswith("\\glslink"):
            out = x + f"\\glslink{{{key}}}{{}}"
        else:
            out = f"\\glslink{{{key}}}{{{x}}}"
        return out + (" " + tail if tail else "")
    pat = re.compile(r"((?:\\[Gg]ls(?:pl)?\{[\w-]+\}|\\glslink\{[\w-]+\}\{[^{}]*\}|(?<![\w\\-])[A-Za-zÄÖÜäöüß]+))"
                     r"(?:\s+\(((?:[^()\\]|\\[Gg]ls(?:pl)?\{[\w-]+\}|\\glslink\{[\w-]+\}\{[^{}]*\})*?)\)"
                     r"|\s+als\s+\\gls\{([\w-]+)\})(?![\w-])")
    return pat.sub(fix, translated)


def _fold_distant_echo(translated, table, lang):
    """The echo of _fold_echo parked at the END of the clause instead of
    beside the compound: "der \\gls{em} ist der Weg, der diesen Schritt
    umgeht (\\gls{algorithm})" for "the EM algorithm is the route that
    avoids it" (ppca, issue #63, finding 2). A parenthesis holding one bare
    call whose single-word name is part of the name of a call earlier in
    the same sentence ("EM-Algorithmus" holds "Algorithmus") is dropped,
    and the key becomes the invisible link \\glslink{key}{} right after
    that call, so the guard still counts it."""
    out = translated
    pat = re.compile(r"\s*\(\\gls\{([\w-]+)\}\)")
    pos = 0
    while True:
        m = pat.search(out, pos)
        if not m:
            return out
        key = m.group(1)
        name = (table.get(key) or {}).get(f"name_{lang}", "")
        head = out[:m.start()]
        sent = re.split(r"(?<=[.;:!?])\s", head)[-1]
        host = None
        if name and " " not in name:
            for c in re.finditer(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}|\\glslink\{([\w-]+)\}\{[^{}]*\}", sent):
                k = c.group(1) or c.group(2)
                n = (table.get(k) or {}).get(f"name_{lang}", "")
                if k != key and n.lower() != name.lower() and re.search(r"(?<![a-zäöüß])" + re.escape(name.lower()), n.lower()):
                    host = c
        if host is None:
            pos = m.end()
            continue
        at = len(head) - len(sent) + host.end()
        out = out[:at] + f"\\glslink{{{key}}}{{}}" + out[at:m.start()] + out[m.end():]
        pos = at


# German prefix stems that form one word with a linked head noun: "Einheits-
# \gls{matrix}" is "Einheitsmatrix" (gmm, issue #40, finding 11). A proper
# name (Gram-Matrix, Frobenius-Norm) or an English part (Query-Token,
# Log-Likelihood) keeps its hyphen, so the stems are a list, not a rule.
_GLUE_PREFIXES = {
    "Einheits", "Spalten", "Zeilen", "Rausch", "Bewertungs", "Aktualisierungs", "Null", "Stütz",
    "Bild", "Ersatz", "Kandidaten", "Indikator", "Richtungs", "Standard", "Singulär", "Konfidenz",
    "Temperatur", "Wetter", "Stichproben", "Diagonal", "Gewichts", "Ausgabe", "Eingabe", "Audio",
    "Test", "Trainings", "Validierungs", "Koeffizienten", "Schritt", "Sommer", "Winter",
    "Übergangs", "Anfrage", "Schlüssel", "Zufalls", "Mittel", "Ziel", "Kanten", "Knoten",
    "Merkmals", "Modell", "Daten", "Verlust", "Fehler", "Lern", "Vorhersage", "Gradienten",
    "Kern", "Rand", "Zeit", "Tages", "Basis", "Grund", "Haupt", "Neben", "Teil", "Gesamt",
    "Rest", "Start", "Schätz", "Mess", "Roh", "Hilfs", "Straf", "Rück", "Zwischen",
}
# noun suffixes that always take a linking -s in a compound: "\gls{imagesegmentation}-Methode"
# is "Bildsegmentierungsmethode" (graphclustering, issue #40, finding 18)
# -ion only in its German shapes: "Attention" is the English word kept as the
# term and "Attentionswerte" is not German; not -tum either ("Momentum")
_FUGEN_S = re.compile(r"(?:ung|heit|keit|schaft|ation|ession|ision|ension|ktion|ption|ution|tät)$")
# single-word names that take the linking -s without one of those suffixes:
# "Gradientenabstieg-Schritt" and "Training-Verfahren" (matrix, issue #54,
# finding 8) are "Gradientenabstiegsschritt" and "Trainingsverfahren"
_FUGEN_S_WORDS = {"Gradientenabstieg", "Training", "Abstieg", "Aufstieg", "Betrieb", "Verlust"}


def _glue_compounds(translated, table, lang):
    """Three hyphen compounds on a single-word term, written as the one German
    word they are. (1) A German prefix stem before the call: "Einheits-
    \\gls{matrix}" -> "\\glslink{matrix}{Einheitsmatrix}", also around an
    inflected link ("des Null-\\glslink{vector}{Vektors}" ->
    "Nullvektors"), so this runs after the case repairs. (2) A head noun
    after a term whose name ends in -ung/-heit/-keit/-schaft/-ion/-tät,
    which always take the linking -s: "\\gls{imagesegmentation}-Methode" ->
    "Bildsegmentierungsmethode". (3) A term named for a property used
    attributively: "\\gls{Lipschitz}-\\gls{continuous}" and "\\gls{Lipschitz}-
    stetigem" rendered "Lipschitz-Stetigkeit-stetig" (gd, issue #40,
    finding 1); the stem before "-Stetigkeit" is the link text."""
    def single(row):
        n = row.get(f"name_{lang}", "")
        return n if n and " " not in n and "-" not in n else ""

    def prefix(m):
        pre, cmd, pl, key, lkey, ltext = m.groups()
        key = key or lkey
        row = table.get(key)
        if not row or not single(row):
            return m.group(0)
        if ltext is not None:
            head = ltext
        else:
            head = (row.get(f"plural_{lang}") or row.get(f"name_{lang}")) if pl else row.get(f"name_{lang}")
        if not head or " " in head or "-" in head:
            return m.group(0)
        return f"\\glslink{{{key}}}{{{pre}{head[:1].lower()}{head[1:]}}}"
    out = re.sub(r"(?<![\w-])(" + "|".join(sorted(_GLUE_PREFIXES, key=len, reverse=True)) + r")-"
                 r"(?:\\([Gg]ls(pl)?)\{([\w-]+)\}|\\glslink\{([\w-]+)\}\{([^{}]*)\})(?![\w-])",
                 prefix, translated)

    def suffix(m):
        cmd, key, lkey, ltext, word = m.groups()
        key = key or lkey
        row = table.get(key)
        if not row or not single(row):
            return m.group(0)
        head = ltext if ltext is not None else row.get(f"name_{lang}")
        if not head or not (_FUGEN_S.search(head) or head in _FUGEN_S_WORDS):
            return m.group(0)
        if cmd and cmd[0] == "G":
            head = head[:1].upper() + head[1:]
        return f"\\glslink{{{key}}}{{{head}s{word[:1].lower()}{word[1:]}}}"
    out = re.sub(r"(?:\\([Gg]ls)\{([\w-]+)\}|\\glslink\{([\w-]+)\}\{([^{}]*)\})-([A-ZÄÖÜ][a-zäöüß]+)(?![\w-])",
                 suffix, out)

    def attributive(m):
        key, adj = m.group(1), m.group(2)
        row = table.get(key)
        mm = re.match(r"(.+)-[Ss]tetigkeit$", (row or {}).get(f"name_{lang}", ""))
        if not mm:
            return m.group(0)
        if adj.startswith("\\"):
            adj = "\\glslink{continuous}{stetig}"
        return f"\\glslink{{{key}}}{{{mm.group(1)}}}-{adj}"
    out = re.sub(r"\\gls\{([\w-]+)\}-(\\gls\{continuous\}|stetig[a-z]*)(?![\w-])",
                 attributive, out)

    # (4) In a hyphen compound only the head declines, so a case form on the
    # first element is no German form: "\glslink{label}{Labels}-Werts" and
    # "\glslink{cluster}{Clusters}-Index" put the genitive on the first half
    # (lda four times, kmeans once, issue #46, findings 8 and 11). The
    # trigger is a case form OF THE TABLE, so a linking -s that belongs to
    # the name itself ("Merkmalsraum") is never touched.
    def first_element(m):
        key, text, head = m.groups()
        row = table.get(key)
        name = (row or {}).get(f"name_{lang}", "")
        if not row or not name or text == name:
            return m.group(0)
        if text not in {row.get("genitive_de", ""), row.get("datpl_de", "")}:
            return m.group(0)
        # "Trainings-Datenpunkt": a genitive that is also the linking form of
        # the compound (the prefix list knows these stems) is kept
        if text in _GLUE_PREFIXES:
            return m.group(0)
        return f"\\glslink{{{key}}}{{{name}}}-{head}"
    # the head may itself be a link: "\glslink{label}{Labels}-\glslink
    # {vector}{Vektors}" rendered "Labels-Vektors" (linreg, issue #48,
    # finding 12), and it may be a lowercase adjective or participle:
    # "\glslink{token}{Tokens}-basierten" for "Token-basierten", since no
    # first element of a hyphen compound is inflected, whatever the head's
    # part of speech (transformer, 2026-12-23)
    out = re.sub(r"\\glslink\{([\w-]+)\}\{([^{}]+)\}-([A-ZÄÖÜ][A-Za-zÄÖÜäöüß]*|[a-zäöüß]{3,}|\\[Gg]ls(?:pl)?\{[\w-]+\}|\\glslink\{[\w-]+\}\{[^{}]*\})",
                 first_element, out)
    # the same first element as a case command, "eines
    # \glsgen{ensemble}-Verfahrens" (baselearner, relay #121, finding 4);
    # a genitive that is the linking form ("\glsgen{weight}-\glspl{vector}",
    # "Gewichts-Vektoren") stays, as in first_element
    def first_command(m):
        row = table.get(m.group(2)) or {}
        if (row.get("genitive_de") or "") in _GLUE_PREFIXES:
            return m.group(0)
        return f"\\{m.group(1)}ls{{{m.group(2)}}}"
    out = re.sub(r"\\([Gg])ls(?:gen|datpl)\{([\w-]+)\}(?=-(?:[A-ZÄÖÜ]|[a-zäöüß]{3,}|\\[Gg]ls))",
                 first_command, out)

    # (5) The model also glues the stem onto the call itself, with no
    # hyphen to glue across: "Normalen\gls{vector}", "Einheits\gls{norm}",
    # "Innerklassen-Streu\gls{matrix}" render "NormalenVektor",
    # "EinheitsNorm" and "Innerklassen-StreuMatrix", because a \gls sets the
    # capitalized nominative (lda, kmeans, issue #46, finding 9). The word is
    # already one word here, so the only thing wrong is the capital at the
    # join; the prefix list of (1) does not apply, since the decision to glue
    # has already been made -- "Normalen" and "Streu" are not in it.
    def glued_stem(m):
        stem, cmd, pl, key, lkey, ltext = m.groups()
        key = key or lkey
        row = table.get(key)
        if not row or not single(row):
            return m.group(0)
        if ltext is not None:
            head = ltext
        else:
            head = (row.get(f"plural_{lang}") or row.get(f"name_{lang}")) if pl \
                else row.get(f"name_{lang}")
        if not head or " " in head or "-" in head or not head[:1].isupper():
            return m.group(0)
        return f"\\glslink{{{key}}}{{{stem}{head[:1].lower()}{head[1:]}}}"
    out = re.sub(r"(?<![\w\\-])([A-ZÄÖÜ][A-Za-zÄÖÜäöüß]*(?:-[A-ZÄÖÜ][A-Za-zÄÖÜäöüß]*)*)"
                 r"(?:\\([Gg]ls(pl)?)\{([\w-]+)\}"
                 r"|\\glslink\{([\w-]+)\}\{([^{}]*)\})(?![\w-])",
                 glued_stem, out)

    # (6) The stem may be a link of its own: "\glslink{weight}{Gewichts}
    # \gls{vector}" rendered "GewichtsVektor", "\glslink{regularization}
    # {Regularisierungs}\gls{parameter}" "RegularisierungsParameter"
    # (linclass, issue #48, finding 6). The two links stay, the head loses
    # its capital, as the genitive on the same page already had it
    # ("{Gewichts}\glslink{vector}{vektors}").
    def linked_stem(m):
        k1, stem, cmd, pl, key, lkey, ltext = m.groups()
        key = key or lkey
        row = table.get(key)
        if not row or not single(row) or not stem or not stem[-1:].isalpha():
            return m.group(0)
        if ltext is not None:
            head = ltext
        else:
            head = (row.get(f"plural_{lang}") or row.get(f"name_{lang}")) if pl \
                else row.get(f"name_{lang}")
        if not head or " " in head or "-" in head or not head[:1].isupper():
            return m.group(0)
        return f"\\glslink{{{k1}}}{{{stem}}}\\glslink{{{key}}}{{{head[:1].lower()}{head[1:]}}}"
    out = re.sub(r"\\glslink\{([\w-]+)\}\{([A-ZÄÖÜ][A-Za-zÄÖÜäöüß]*)\}"
                 r"(?:\\([Gg]ls(pl)?)\{([\w-]+)\}|\\glslink\{([\w-]+)\}\{([^{}]*)\})(?![\w-])",
                 linked_stem, out)

    # (7) A feminine term in -e whose plural adds -n takes that -n as the
    # linking element: "\gls{hypothesis}-Abbildung" is "Hypothesenabbildung",
    # as the edition writes it elsewhere, not "Hypothese-Abbildung" (llm,
    # issue #48, finding 14). The plural is the table's, so "Vektor-Raum"
    # (plural Vektoren) is not touched.
    def linking_n(m):
        cmd, key, lkey, ltext, word = m.groups()
        key = key or lkey
        row = table.get(key)
        name = (row or {}).get(f"name_{lang}", "")
        if not row or not single(row) or row.get("gender") != "f":
            return m.group(0)
        plural = row.get(f"plural_{lang}", "")
        # -ie, -yse and -ee take no linking -n in a compound
        # ("Kreuzentropiefehlerfunktion", "Analysemethode", "Ideengeber" aside)
        if name not in _LINKING_N or plural != name + "n":
            return m.group(0)
        head = plural
        if cmd and cmd[0] == "G":
            head = head[:1].upper() + head[1:]
        return f"\\glslink{{{key}}}{{{head}{word[:1].lower()}{word[1:]}}}"
    # (7) A feminine in -e as the FIRST element of a hyphen compound carries
    # its linking -n too, the hyphen kept: "\gls{sample}-\gls{covmtx}"
    # rendered "Stichprobe-Kovarianzmatrix" where the entry's own name is
    # "Stichproben-Kovarianzmatrix" (samplecovmtx, issue #71, finding 3).
    # The list _LINKING_N says which names take it.
    def linking_first(m):
        cmd, key, head = m.groups()
        row = table.get(key)
        name = (row or {}).get(f"name_{lang}", "")
        if not name or name not in _LINKING_N:
            return m.group(0)
        return f"\\glslink{{{key}}}{{{name}n}}-{head}"
    out = re.sub(r"\\([Gg]ls)\{([\w-]+)\}-((?:\\[Gg]ls(?:pl)?\{[\w-]+\}|\\glslink\{[\w-]+\}\{[^{}]*\}|[A-ZÄÖÜ][A-Za-zÄÖÜäöüß]+))(?![\w-])",
                 linking_first, out)

    return re.sub(r"(?:\\([Gg]ls)\{([\w-]+)\}|\\glslink\{([\w-]+)\}\{([^{}]*)\})-([A-ZÄÖÜ][a-zäöüß]+)(?![\w-])",
                  linking_n, out)


_ACC_LEADS = {"für", "durch", "gegen", "ohne", "um", "in", "auf", "an", "über", "unter",
              "vor", "hinter", "neben", "zwischen"}


def _undo_initial_genitive(translated, table, lang):
    """"Jedes Ereignisses ... zu kontrollieren", "Dieses Optimierungsproblems
    ist", "Jedes Kantengewichts drückt" (generalization, gmm,
    graphclustering, issue #40, findings 5, 7 and 14): for a neuter noun
    the forms jedes/dieses are nominative and accusative as well as
    genitive, and the case pass leaves them alone for that reason (issue
    #36). Two positions do decide it: a capitalized Jedes/Dieses opens the
    sentence and is its subject, and jedes/dieses after a preposition that
    takes the accusative ("für jedes Token", attention, issue #32) is an
    object. Both go back to the plain call. So does a lowercase jedes/dieses
    after any other lowercase word or a comma: a genitive attribute follows
    its head noun ("die Skalierung jedes Merkmals", "mit einer Kopie jedes
    Neurons"), which is capitalized, so after a verb, a conjunction or a
    pronoun ("und jedes Arrays enthält", featurevec caption, issue #38;
    "verschiebt jedes Clusterzentrums", "da jedes Labels") the phrase is a
    subject or object; only a genitive preposition (wegen, mittels, ...)
    keeps the genitive. 39 sites at introduction, 2026-12-06."""
    def fix(m):
        lead, det, key, text, ws = m.group(1) or "", m.group(2), m.group(3), m.group(4), m.group(5)
        row = table.get(key)
        if not row or row.get("gender") != "n" or text != (row.get("genitive_de") or ""):
            return m.group(0)
        lower_lead = bool(lead) and lead[0].islower() and lead.lower() not in _GEN_DET and lead.lower() not in _ALL_DETS
        if not det[0].isupper() and lead.lower() not in _ACC_LEADS and not lower_lead and lead:
            return m.group(0)
        return f"{lead}{ws}{det} \\gls{{{key}}}"
    return re.sub(r"(?:\b([A-Za-zÄÖÜäöüß]+)|^|(?<=[.,;:!?{(]))(\s*)\b(Jedes|Dieses|Welches|jedes|dieses|welches)\s+"
                  r"\\glslink\{([\w-]+)\}\{([^{}]+)\}",
                  lambda m: fix(_LeadMatch(m)), translated, flags=re.M)


_MONTHS_EN = ("January", "February", "March", "April", "May", "June", "July",
              "August", "September", "October", "November", "December")
_MONTHS_DE = ("Januar", "Februar", "März", "April", "Mai", "Juni", "Juli",
              "August", "September", "Oktober", "November", "Dezember")


_SEEALSO_CALL = r"\\[Gg]ls(?:pl|link)?\{([\w-]+)\}"


def _fix_seealso_links(translated, english):
    """The "Siehe auch" block is a list of cross-references and nothing
    else, so it is taken from the English block whenever the model returns
    a reference as a bare word: spectraldecomp's block came back with
    "Eigenwert" for \\gls{eigenvalue} (companion issue #102, finding 8),
    the guard let it pass because the key occurs in the body too, and the
    page's chip row linked one term fewer. The English block must consist
    of calls and separators alone, else nothing is touched; a German block
    whose key sequence already matches is left as it is."""
    if not english:
        return translated
    m_en = re.search(r"See also:\s*(.*?)\.\s*$", english, re.S)
    m_de = re.search(r"(Siehe auch:\s*)(.*?)(\.\s*)$", translated, re.S)
    if not m_en or not m_de:
        return translated
    body_en = m_en.group(1)
    if re.sub(_SEEALSO_CALL, "", body_en).strip(" ,\n\t"):
        return translated                       # not a pure list of calls
    keys_en = re.findall(_SEEALSO_CALL, body_en)
    keys_de = re.findall(_SEEALSO_CALL, m_de.group(2))
    if keys_en == keys_de:
        return translated
    calls = re.findall(r"\\[Gg]ls(?:pl)?\{[\w-]+\}", body_en)
    return (translated[:m_de.start(2)] + ", ".join(calls)
            + translated[m_de.end(2):])


def _fix_ordinals(translated, english):
    """The ordinal dot the model drops: the English "every $18$th day", "$20$
    January" and "September $28$" came back as "jeden $18$ Tag", "$20$
    Januar" and "$28$~September" (graphclustering, hardclustering, issue
    #40, finding 20). The English fixes which numbers are ordinals -- a
    number with an ordinal suffix, or a day number beside a month -- and
    only those get the dot in German, after jeder/jeden/jedes/jedem, before
    a month name, or after an article before "der"/"des"/"Tag" ("Jeder
    $18$. der $365$ Tage"). "der $20$ Partitionen" keeps its cardinal."""
    if not english:
        return translated
    ords = set(re.findall(r"\$(\d+)\$(?:th|st|nd|rd)\b", english))
    mon = "|".join(_MONTHS_EN)
    days = (set(re.findall(r"(?:" + mon + r")\s+\$(\d{1,2})\$", english))
            | set(re.findall(r"\$(\d{1,2})\$\s+(?:" + mon + r")", english)))
    if not ords and not days:
        return translated
    de_mon = "|".join(_MONTHS_DE)
    # a TikZ body is English and never translated ("one day: $2$ November"
    # in an axis label of zerooneloss): hold it back
    tikz = re.compile(r"\\begin\{tikzpicture\}.*?\\end\{tikzpicture\}", re.S)
    held = []
    out = tikz.sub(lambda m: held.append(m.group(0)) or f"\x00TIKZ{len(held) - 1}\x00", translated)
    # the model's own ordinal spellings, "$15$-te", "$19$te", "$92$-ste",
    # all become the dot (scatterplot, decisiontree, trainerr)
    ORD_SUFFIX = r"(?:-?(?:te|ten|tem|ter|tes|ste|sten|stem|ster|stes))?"
    if days:
        nums = "|".join(sorted(days))
        out = re.sub(r"\$(" + nums + r")\$(?!\.)((?:~|\s)+)(" + de_mon + r")\b", r"$\1$.\2\3", out)
        out = re.sub(r"\b(" + de_mon + r")(?:~|\s)+\$(" + nums + r")\$(?!\.)", r"$\2$.~\1", out)
    if ords:
        nums = "|".join(sorted(ords))
        out = re.sub(r"\b([Jj]ede[rnms]?)(\s+)\$(" + nums + r")\$(?!\.)" + ORD_SUFFIX + r"(?![A-Za-zäöüß])",
                     r"\1\2$\3$.", out)
        out = re.sub(r"\b(der|den|dem|des|am|vom|zum)(\s+)\$(" + nums + r")\$(?!\.)" + ORD_SUFFIX
                     + r"(\s+)(der|des|Tag|Tages)\b", r"\1\2$\3$.\4\5", out)
        out = re.sub(r"(\$\d+\$)\.\.", r"\1.", out)     # "jeden $15$-ten." -> the ordinal dot closes the sentence
    for i, blk in enumerate(held):
        out = out.replace(f"\x00TIKZ{i}\x00", blk)

    return out


# names the table retired, by key: a link in a cache that still carries one of
# them is reset to the plain call. A general "text no longer names the term"
# rule was tried first on 2026-12-05 and would have reset 46 links, most of
# them right ("maximaler Likelihood" for Maximum-Likelihood-Schätzung,
# "Entscheidungsgrenze" for a decision \gls{boundary}, the attributive
# "Lipschitz"), so the list is explicit: add the old name when renaming a row.
_RETIRED_NAMES = {
    # -> Strategie (bestärkendes Lernen) (author, 2026-12-31): de.wikipedia's
    # article writes Strategie, where "Policy" rested on the author's own
    # English lecture deck and had no German reference work behind it. All
    # nine cached links read \glslink{policy}{Policy}, so the last-word test
    # reaches every one of them.
    "policy": ["Policy"],
    "highdimregime": ["hochdimensionales Regime"],                                   # -> hochdimensionaler Fall (author, 2026-12-05)
    "banachfixedpoint": ["Banachscher Fixpunktsatz"],                                # -> Fixpunktsatz von Banach (2026-12-05)
    "lime": ["lokale interpretierbare modellunabhängige Erklärungen"],               # -> LIME (2026-12-05)
    "abserr": ["absoluter Verlust"],                                                 # -> absolute Verlustfunktion (author, 2026-12-06)
    "counterfactual": ["Kontrafaktum"],                                              # -> kontrafaktische Erklärung (author, 2026-12-06)
    # 2026-12-07: five rows renamed to the attested German form, 31 rows
    # without a German literature anchor keep the English name (author's
    # decision: "for those terms without any good german literature anchor
    # keep the english term")
    "constrainedoptprob": ["eingeschränktes Optimierungsproblem"],                   # -> Optimierungsproblem mit Nebenbedingungen
    "dataminprinc": ["Datensparsamkeitsprinzip"],                                    # -> Grundsatz der Datenminimierung (DSGVO Art. 5)
    "sgd": ["Subgradientenabstieg"],                                                 # -> Subgradientenverfahren
    "diffentropy": ["Differentialentropie"],                                         # -> differentielle Entropie
    "stdnormvec": ["Standardnormal-Zufallsvektor"],                                  # -> standardnormalverteilter Zufallsvektor
    "algconn": ["algebraische Konnektivität"],
    "classactivationmap": ["Klassenaktivierungskarte"],
    "contentprovenance": ["Inhaltsprovenienz"],
    "contextualbandit": ["kontextueller Bandit"],
    "cvxclustering": ["konvexes Clustering"],
    "diffpriv": ["differenzielle Privatheit"],
    "eerm": ["erklärbare empirische Risikominimierung"],
    "featurestandardization": ["Merkmalsstandardisierung"],
    "flnetwork": ["föderiertes Lernnetzwerk"],
    "flowbasedclustering": ["flussbasiertes Clustering"],
    "gbdt": ["Gradienten-Boosting-Entscheidungsbaum"],
    "gtv": ["verallgemeinerte totale Variation"],
    "gtvmin": ["verallgemeinerte Totalvariationsminimierung"],
    "huberloss": ["Huber-Verlust"],
    "huberreg": ["Huber-Regression"],
    "ladregression": ["Kleinste-Absolute-Abweichungs-Regression"],
    "localdataset": ["Local Dataset"],                                               # -> lokaler Datensatz (2026-12-29)
    "majmin": ["Majorisierungs-Minimierungs-Algorithmus"],
    "mechanisticinterpretability": ["mechanistische Interpretierbarkeit"],
    "modelpruning": ["Modellpruning"],
    "networklasso": ["Netzwerk-Lasso"],
    "onlineGD": ["Online-Gradientenabstieg", "Online Gradient Descent"],
    "onlinemirrordescent": ["Online-Mirror-Descent"],
    "postvar": ["Posterior-Varianz"],
    "privattack": ["Datenschutzangriff"],
    "privleakage": ["Datenschutzleckage"],
    "rerm": ["regularisierte empirische Risikominimierung"],
    "sampleweighting": ["Stichprobenwichtung"],
    "testsetcontamination": ["Testdatensatzkontamination"],
    "widematrix": ["breite Matrix"],
    "zerogradientcondition": ["Nullgradientenbedingung"],
}


def _stem(word):
    w = word.lower().replace("ä", "a").replace("ö", "o").replace("ü", "u").replace("ß", "ss")
    return re.sub(r"(?:en|er|el|es|s|e|n)$", "", w)


def _reset_renamed_links(translated, table, lang):
    """A \\glslink that still carries a name the table retired: after
    "hochdimensionales Regime" became "hochdimensionaler Fall" (author's
    decision, 2026-12-05), ridgeregression still linked "hochdimensionalen
    Regime", since the repairs leave a link's text alone by design. A link
    whose last word is a form of the retired name's last word goes back to
    the plain call, and the article and case passes then inflect the
    current name ("im hochdimensionalen Fall"). The retired names are an
    explicit list, _RETIRED_NAMES, kept with the table."""
    def fix(m):
        key, text = m.group(1), m.group(2)
        old = _RETIRED_NAMES.get(key)
        if not old or not text:
            return m.group(0)
        last_raw = re.split(r"[\s-]+", text.strip())[-1]
        last = _stem(last_raw)
        if not any(last == _stem(re.split(r"[\s-]+", n)[-1]) for n in old):
            return m.group(0)
        # the reset has to keep the NUMBER, which it dropped until
        # 2026-12-29: edgeweight's genitive plural "ihrer lokalen
        # Datensätze" came back as a singular call and the adjective pass
        # then wrote "ihrer lokalen Datensatz" (relay #114). The link's
        # last word decides, against the row's own plural forms.
        row = table.get(key) or {}
        plural_tails = {re.split(r"[\s-]+", w.strip())[-1].lower()
                        for w in (row.get(f"plural_{lang}") or "",
                                  row.get("datpl_de") or "") if w.strip()}
        # the retired name's own plural too, which the list does not store:
        # "Local Datasets" is the retired "Local Dataset" plus a plural
        # ending, and the row's German plural cannot recognize it
        olds = {re.split(r"[\s-]+", n.strip())[-1].lower() for n in old}
        plural_tails |= {w + e for w in olds for e in ("s", "n", "en", "e")}
        cmd = "glspl" if last_raw.lower() in plural_tails else "gls"
        return f"\\{cmd}{{{key}}}"
    return re.sub(r"\\glslink\{([\w-]+)\}\{([^{}]*)\}", fix, translated)


def _reset_acronym_links(translated, table, lang):
    """A term whose German name IS its abbreviation (LIME, DBSCAN, SHAP) has
    no inflected forms, so a \\glslink carrying one is a leftover from an
    earlier name of the row: when `lime` was renamed from "lokale
    interpretierbare modellunabhängige Erklärungen" to "LIME" (2026-12-05,
    after Kraus & Ganschow 2022, Schmid 2024 and Hurst et al. 2024 all keep
    the English name), two caches still linked the old words. Such a link
    goes back to the plain call, which renders the table's current name.
    Only a name written in capitals and digits counts: "ML-System", "Lasso"
    and "Momentum" are their own abbreviation in the table too, and decline
    ("des ML-Systems", "von Hochrisiko-ML-Systemen"); the first version of
    this rule stripped those forms from seven caches (2026-12-05)."""
    def fix(m):
        key, text = m.group(1), m.group(2)
        row = table.get(key)
        if not row:
            return m.group(0)
        name = row.get(f"name_{lang}", "")
        if (not name or row.get("abbr_de", "") != name or text == name or not text
                or not re.fullmatch(r"[A-Z][A-Z0-9]+", name)):
            return m.group(0)
        return f"\\gls{{{key}}}"
    return re.sub(r"\\glslink\{([\w-]+)\}\{([^{}]*)\}", fix, translated)


def _drop_echoed_adjective(translated, table, lang):
    """An adjective the model writes once more before a term whose German
    name already carries it: "die partiellen \\glspl{partialderivative}" for
    "the \\glspl{partialderivative}" rendered "die partiellen partiellen
    Ableitungen" (matrix, issue #54, finding 7). The same echo on a whole
    term, "EM-Algorithmus (als Algorithmus)", is what _fold_echo folds; here
    the outer adjective is dropped when its stem equals the stem of the
    first word of the link's text or of the table's name. Stems of fewer
    than four letters never match, so an article is never taken for an
    echo."""
    def stem(w):
        return re.sub(r"(?:e|en|em|er|es|n|s)$", "", w.lower())
    def fix(m):
        adj, call = m.group(1), m.group(3)
        key = re.search(r"\{([\w-]+)\}", call).group(1)
        text = re.match(r"\\glslink\{[\w-]+\}\{([^{}]*)\}", call)
        name = text.group(1) if text else (table.get(key) or {}).get(f"name_{lang}", "")
        first = name.split()[0] if name else ""
        if first and len(stem(adj)) >= 4 and stem(first) == stem(adj):
            return call
        return m.group(0)
    return re.sub(r"(?<![\w\\{}-])([A-Za-zÄÖÜäöüß]+)(\s+)"
                  r"((?:\\[Gg]ls(?:pl)?\{[\w-]+\}|\\glslink\{[\w-]+\}\{[^{}]*\}))",
                  fix, translated)


def _fix_display_period(translated):
    """A display that the English closes with \\text{.} and that the German
    sentence continues after, with its verb: "$$h(x) = w^T x + b \\text{.}$$
    schreiben. Die Abbildung ..." (linclass, issue #52, finding 4). When the
    prose after the display starts with a lowercase letter, the sentence is
    not over and the period inside the display is dropped; the structural
    guard blanks the argument of \\text{}, so the signature is unchanged."""
    return re.sub(r"\\text\{\.\}(\s*(?:\\\]|\$\$|\\end\{(?:equation|align|gather|multline)\*?\}))"
                  r"(\s*)(?=[a-zäöüß])", r"\\text{}\1\2", translated)


def _fix_figure_abbrev(translated):
    """A cross-reference word the model left in English inside a German
    caption or sentence: "Wie der Angriff aus Fig.~\\ref{...} besser wird"
    (membershipinferenceattack, issue #56, finding 4). The \\ref itself is
    untouched, so the signature is unchanged."""
    text = re.sub(r"\bFigs?\.(~|\s+)(?=\\ref\{)", r"Abb.\1", translated)
    text = re.sub(r"\bTables?(~|\s+)(?=\\ref\{)", lambda m: ("Tabelle" if m.group(0)[5] != "s" else "Tabellen") + m.group(1), text)
    text = re.sub(r"\bAlgorithms?(~|\s+)(?=\\ref\{)", lambda m: ("Algorithmus" if not m.group(0).startswith("Algorithms") else "Algorithmen") + m.group(1), text)
    return re.sub(r"\bEqs?\.(~|\s+)(?=\\(?:eq)?ref\{)", r"Gl.\1", text)


def _fix_ellipsis_compound(translated):
    """The English ellipsis "X and Y of Z" that the model renders as a German
    hyphen ellipsis across a genitive: "Anwendungen des maschinellen Lernens
    und -Methoden" (loss, issue #54, finding 2) is "Anwendungen und Methoden
    des maschinellen Lernens"."""
    return re.sub(r"\b(\w+) (des|der) (\\glslink\{[\w-]+\}\{[^{}]*\}|\\gls\{[\w-]+\}) und -([A-ZÄÖÜ]\w*)",
                  r"\1 und \4 \2 \3", translated)


def _fix_minimum_adjective(translated, table, lang):
    """The noun "Minimum" where the adjective is meant: "Vorhersagen mit
    Minimum Verlust" (loss, issue #54, finding 1) is "mit minimalem Verlust".
    After a dative preposition the ending is -em, -er for a feminine term of
    the table; after an accusative preposition -en, -e, -es by gender."""
    dat = ("mit", "bei", "von", "zu", "aus", "nach")
    def fix(m):
        prep, noun = m.group(1), m.group(2)
        key = re.search(r"\{([\w-]+)\}", noun) if noun.startswith("\\") else None
        g = (table.get(key.group(1)) or {}).get("gender", "") if key else ""
        if prep in dat:
            end = "er" if g == "f" else "em"
        else:
            end = "e" if g == "f" else ("es" if g == "n" else "en")
        return f"{prep} minimal{end} {noun}"
    return re.sub(r"\b(mit|bei|von|zu|aus|nach|für|ohne|um) Minimum "
                  r"(\\[Gg]ls(?:pl)?\{[\w-]+\}|\\glslink\{[\w-]+\}\{[^{}]*\}|[A-ZÄÖÜ][a-zäöüß]+)",
                  fix, translated)


def _fix_stray_escapes(translated):
    """A character escape the model wrote instead of the letter.

    gemini-4-argon occasionally answers with "enth\\u00e4lt" for "enthält",
    and the unescaping leaves a NUL byte followed by the two hex digits
    ("enth<NUL>e4lt"); the same run produced "gr<NUL>f6<NUL>dfte" for
    "größte". A NUL has no business in a cache -- grep reads the file as
    binary and says nothing, so the fault hides (clustercentroid,
    2026-12-31). Both forms are decoded back to the character here rather
    than sent to the model again, since the escape is a transport artefact
    and not a wrong word. Only the German letters and only these two forms:
    a general "\\x.." rule rewrote the TikZ macro "\\xcf" of xaiterm to "Ï".
    """
    out = re.sub(r"\x00([0-9a-fA-F]{2})", lambda m: chr(int(m.group(1), 16)), translated)
    # only the German letters, and never a bare "\\x.." form: "\\xcf" is the
    # name of a TikZ macro in xaiterm, and a general rule rewrote it to "Ï"
    # on the book-wide pass (2026-12-31)
    return re.sub(r"\\u00(c4|d6|dc|df|e4|f6|fc)",
                  lambda m: chr(int(m.group(1), 16)), out)


def _fix_number_and_case_slips(translated, table, lang):
    """Three slips the determiner passes cannot see, each from the German
    page review.

    (1) The contracted datives "vom", "zum", "im", "am", "beim" are
    "von/zu/in/an/bei + dem" and SINGULAR by definition, so a plural call
    after one is wrong in number: "die vom \\glspl{mean} gestartete
    Weiszfeld-Iteration" published "vom Mittelwerte" (clustercentroid, relay
    #125, finding 2).

    (2) A genitive call whose determiner follows a relative pronoun with no
    noun between them is the OBJECT of the relative clause, not an attribute
    of anything: "die \\glspl{modelparam} der linearen \\gls{hypothesis}, die
    dieses \\glsgen{risk} erreicht" published "dieses Risikos" where the verb
    wants "dieses Risiko" (covmtx, relay #127, finding 1).

    Rule (3) was tried and dropped: "jedes" after a determiner and a noun
    USUALLY opens a genitive attribute ("den \\gls{median} jedes
    \\glsgen{feature}"), but "wenn ein \\gls{linclass} jedes \\gls{label}
    korrekt vorhersagt" has the same shape with the phrase as the accusative
    OBJECT, and both clauses end in their verb. What separates them is
    whether the verb already has an object, which no regex can see, so the
    clustercentroid finding stays open (relay #125, finding 1).
    """
    def sg_after_contraction(m):
        lead, cmd, key = m.group(1), m.group(2), m.group(3)
        row = table.get(key)
        if not row or not row.get(f"name_{lang}"):
            return m.group(0)
        return f"{lead}\\gls{{{key}}}"
    out = re.sub(r"\b((?:vom|zum|im|am|beim)\s+)\\(glspl|glsdatpl)\{([\w-]+)\}(?![\w])",
                 sg_after_contraction, translated)

    def rel_object(m):
        lead, det, key = m.group(1), m.group(2), m.group(3)
        row = table.get(key)
        if not row or not row.get("genitive_de"):
            return m.group(0)
        if not _clause_is_verb_final(m.string[m.end():]):
            return m.group(0)
        return f"{lead}{det} \\gls{{{key}}}"
    out = re.sub(r"(,\s*(?:die|der|das|den)\s+)(dieses|diesen|diesem|jedes)\s+"
                 r"\\glsgen\{([\w-]+)\}(?![\w])", rel_object, out)

    return out


def _repair_all(text, table, lang, english=""):
    """Every deterministic repair, in the order the translation path applies
    them. One definition, so --rerepair cannot drift from a fresh pass.
    `english` is the same field of the source, for the repairs that read
    it (the ordinal dot); the English is never changed."""
    text = _fix_stray_escapes(text)
    text = _fix_bogus_gls(text)
    text = _fix_tex_accents(text)
    text = _fix_retired_keys(text)
    text = _fix_seealso_links(text, english)
    text = _restore_plural(text, english, table, lang)
    text = _reset_renamed_links(text, table, lang)
    text = _drop_echoed_adjective(text, table, lang)
    text = _fix_article_gender(text, table, lang)
    text = _fix_relative_pronoun(text, table, lang)
    text = _fix_compounds(text, table, lang)
    text = _fold_echo(text, table, lang)
    text = _fold_distant_echo(text, table, lang)
    text = _undo_initial_genitive(text, table, lang)
    text = _inflect_adjective_keys(text, table, lang)
    text = _inflect_cases(text, table, lang)
    text = _inflect_nested_phrase(text, table, lang)
    # after the bare-plural pass, not before it: that pass sends a dative
    # plural behind a bare numeral back to \glspl unless a preposition or a
    # dative determiner stands immediately before the numeral, and in "bei
    # mehr als zwei Merkmalen" the word before the numeral is "als", so it
    # undid this repair when the two ran the other way round
    text = _inflect_bare_plural(text, table, lang)
    text = _inflect_prepositional_plural(text, table, lang)
    text = _inflect_weak_numeral(text, table, lang)
    text = _inflect_dative_verb_object(text, table, lang)
    text = _fix_genitive_article(text, table, lang)
    text = _fix_number_and_case_slips(text, table, lang)
    text = _inflect_adjectives(text, table, lang)
    text = _fold_glued_call(text, table, lang)
    text = _strip_glued(text)
    text = _undo_feminine_genitive(text, table, lang)
    text = _glue_compounds(text, table, lang)
    text = _reset_acronym_links(text, table, lang)
    text = _fix_link_genitive(text, table, lang)
    text = _case_commands(text, table, lang)
    text = _fix_adverb_adjective_case(text)
    text = _fix_calques(text)
    text = _fix_projection_matrix(text)
    text = _fix_spellings(text, english)
    text = _fix_ellipsis_compound(text)
    text = _fix_figure_abbrev(text)
    text = _fix_minimum_adjective(text, table, lang)
    text = _fix_display_period(text)
    text = _fix_ordinals(text, english)
    return text


def _restore_plural(translated, english, table=None, lang="de"):
    """A \\glspl of the English that came back as \\gls: "The \\glspl
    {modelparam} $\\weights$ are learned" became "Der \\gls{modelparam}
    $\\weights$ werden" (linreg, issue #48, finding 9; the ridgeregression
    abstract too). The guard counts keys, not number, so the lost plural
    passed. Per key: when the German has more bare singular calls than the
    English and fewer plural ones, the surplus singulars are made plural --
    all of them where the English has no singular call at all, else those a
    plural verb follows or a plural quantifier precedes; a sentence-initial
    "Der"/"Das" before such a call becomes "Die". Nothing is changed where
    the choice would be a guess."""
    if not english:
        return translated
    out = translated
    for key in sorted(set(re.findall(r"\\[Gg]lspl\{([\w-]+)\}", english))):
        k = re.escape(key)
        en_pl = len(re.findall(r"\\[Gg]lspl\{" + k + r"\}", english))
        en_sg = len(re.findall(r"\\[Gg]ls\{" + k + r"\}", english))
        de_pl = len(re.findall(r"\\[Gg]lspl\{" + k + r"\}", out))
        de_sg = len(re.findall(r"\\[Gg]ls\{" + k + r"\}", out))
        de_link = len(re.findall(r"\\glslink\{" + k + r"\}", out))
        surplus, lost = de_sg - en_sg, en_pl - de_pl - de_link
        n = min(surplus, lost)
        if n <= 0:
            continue
        calls = list(re.finditer(r"\\([Gg])ls\{" + k + r"\}(?![\w])", out))
        if en_sg == 0:
            chosen = calls
        else:
            chosen = []
            for c in calls:
                after = out[c.end():c.end() + 60]
                after = re.sub(r"^\s*\$[^$]*\$", "", after)
                before = out[max(0, c.start() - 30):c.start()]
                verb = re.match(r"\s+(?:[a-zäöüß]+\s+){0,2}(werden|sind|wurden|waren|bleiben|haben|hängen|lauten|liegen|ergeben|bilden)\b", after)
                quant = re.search(r"\b(alle|beide|viele|mehrere|einige|wenige|sämtliche|zwei|drei|vier|fünf|sechs|sieben|acht|neun|zehn|\d+)\s+(?:[a-zäöüß]+\s+)?$", before)
                # "die \gls{modelparam}" with a masculine or neuter term: "die"
                # fits no singular case of it, so the call is the plural
                # ("lernt sie die \gls{modelparam} $\weights$", linreg)
                g = (table or {}).get(key, {}).get("gender", "")
                art_pl = g in ("m", "n") and re.search(r"\b[Dd]ie\s+(?:[a-zäöüß]+\s+)?$", before)
                if verb or quant or art_pl:
                    chosen.append(c)
            if len(chosen) > n:
                chosen = []
        for c in reversed(chosen):
            new = "\\" + c.group(1) + "lspl{" + key + "}"
            start = c.start()
            head = out[:start]
            art = re.search(r"\b(Der|Das|der|das)(\s+)$", head)
            if art and (art.group(1)[0].isupper() or re.match(r"\s+(?:[a-zäöüß]+\s+){0,2}(werden|sind|wurden|waren|bleiben|haben)\b",
                                                             re.sub(r"^\s*\$[^$]*\$", "", out[c.end():c.end() + 60]))):
                head = head[:art.start(1)] + ("Die" if art.group(1)[0].isupper() else "die") + art.group(2)
            out = head + new + out[c.end():]
    return out


_REL_FIX = {"f": {"das": "die", "den": "die"}, "m": {"das": "der"},
            "n": {"die": "das", "der": "das", "den": "das"}}
# feminine names in -e whose compounds take the plural -n as the linking
# element: "Hypothesenabbildung", "Klassenanzahl", "Stichprobenvarianz".
# A list and not a rule, because "Ausgabe", "Eingabe", "Frage", "Sprache" and
# "Grenze" drop it or the -e ("Ausgabetext", "Sprachmodell", "Grenzwert")
_LINKING_N = {"Hypothese", "Klasse", "Methode", "Kurve", "Ebene", "Stichprobe", "Größe",
              "Summe", "Variable", "Konstante", "Gerade", "Menge", "Reihe", "Folge",
              "Spalte", "Zeile", "Kante", "Schranke", "Matrize", "Komponente", "Gruppe"}
_REL_DETS = r"(?:die|der|das|eine|ein|einen|einem|einer|eines|diese|dieser|dieses|jede|jeder|jedes|Die|Der|Das|Eine|Ein|Diese|Dieser|Dieses|Jede|Jeder|Jedes)"


def _fix_relative_pronoun(translated, table, lang):
    """A relative pronoun against the gender of the term right before the
    comma: "die \\gls{finetuning}, das einen kleinen Datensatz verwendet"
    (Feinabstimmung is feminine; llm, issue #48, finding 13). Only where the
    term stands directly after its own determiner, so no other noun can be
    the antecedent, and only the pronoun forms no case of that gender takes
    ("das" after a feminine or masculine noun, "die"/"der" after a neuter
    one); "der" after a feminine noun may be its dative and stays."""
    def fix(m):
        det, call, key, lkey, math, pron = m.group(1), m.group(2), m.group(3), m.group(4), m.group(5), m.group(6)
        row = table.get(key or lkey)
        g = (row or {}).get("gender", "")
        new = _REL_FIX.get(g, {}).get(pron)
        if not new:
            return m.group(0)
        # the term must be the head of its own phrase: after a noun or a
        # call ("Methode eines Ensembles, die", "Attribut eines Datenpunkts,
        # das") the pronoun belongs to that noun, and after a preposition
        # ("Technik für ein Ensemble, die") to the noun the phrase modifies
        before = translated[max(0, m.start() - 40):m.start()]
        pw = re.search(r"([A-Za-zÄÖÜäöüß]+)\s*$", before)
        # after a call or a comma the term is one item of a list or an
        # attribute chain, and the pronoun belongs to the whole
        if re.search(r"[},]\s*$", before):
            return m.group(0)
        if pw:
            w = pw.group(1).lower()
            if (pw.group(1)[:1].isupper() or w in _DAT_PREPS or w in _ACC_PREPS
                    or w in _TWOWAY_PREPS or w in _GEN_DET):
                return m.group(0)
            # "Merkmale und das \gls{label}, die gemeinsam gezogen werden":
            # after a conjunction the antecedent may be the whole pair
            if w in ("und", "oder", "sowie", "bzw."):
                return m.group(0)
        # not "das heißt", and not an apposition ("das Label, die optimale
        # Lenkrichtung", "das empirische Risiko, der mittlere \gls{loss}"):
        # an adjective followed by a capitalized noun or a call
        after = translated[m.end():m.end() + 60]
        if re.match(r"heißt\b", after) or re.match(r"[a-zäöüß]+(?:e|en|er|es|em)\s+(?:[A-ZÄÖÜ]|\\)", after):
            return m.group(0)
        return f"{det}{call}{math}, {new} "
    return re.sub(r"\b(" + _REL_DETS + r"\s+)(\\gls\{([\w-]+)\}|\\glslink\{([\w-]+)\}\{[^{}]*\})((?:\s+\$[^$]+\$)?),\s+(der|die|das|den)\s+(?=[a-zäöüß])",
                  fix, translated)


def _fix_genitive_article(translated, table, lang):
    """An accusative article before a link that already carries the table's
    genitive: "von der Größe den \\glslink{margin}{Margins}" (logloss, issue
    #48, finding 16) is "des Margins". After an accusative preposition the
    link is what is wrong, and it goes back to the bare call ("für den
    \\glslink{x}{Xs}" -> "für den \\gls{x}")."""
    def fix(m):
        art, key, text = m.group(1), m.group(2), m.group(3)
        row = table.get(key)
        if not row or row.get("gender") not in ("m", "n"):
            return m.group(0)
        # "den \glslink{weight}{Gewichts}\gls{vector}": the text is a
        # compound stem, not a case form, when a call, a letter or a hyphen
        # follows the link
        nxt = translated[m.end():m.end() + 1]
        if nxt and (nxt == "\\" or nxt == "-" or nxt.isalpha()):
            return m.group(0)
        gen = row.get("genitive_de", "")
        if not gen or text != gen or gen in (row.get(f"name_{lang}", ""), row.get("datpl_de", "")):
            return m.group(0)
        weak = gen.endswith(("en", "n")) and re.sub(r"e?n$", "", gen) == row.get(f"name_{lang}", "").rstrip("e")
        if weak:
            return m.group(0)      # "den Gradienten" is the accusative itself
        before = translated[max(0, m.start() - 30):m.start()]
        prev_raw = re.search(r"([A-Za-zÄÖÜäöüß]+)\s*$", before)
        prev = prev_raw.group(1).lower() if prev_raw else ""
        # a loanword's genitive can equal its plural ("Margins"): then "den
        # Margins" is read as the genitive only after a capitalized noun,
        # the attribute position ("Größe den Margins"), else it may be a
        # dative plural and stays
        if gen == row.get(f"plural_{lang}", "") and not (prev_raw and prev_raw.group(1)[:1].isupper()):
            return m.group(0)
        if prev in _ACC_PREPS:
            return f"{art} \\gls{{{key}}}"
        return f"{'des' if art.lower() == 'den' else 'eines'} \\glslink{{{key}}}{{{text}}}"
    return re.sub(r"\b(den|einen)\s+\\glslink\{([\w-]+)\}\{([^{}]+)\}", fix, translated)


_PP_NOUN = r"(?:\\[Gg]ls(?:pl)?\{[\w-]+\}|\\glslink\{[\w-]+\}\{[^{}]*\}|[A-ZÄÖÜ][A-Za-zÄÖÜäöüß]+)"


# the comparatives that stand between a preposition and its noun without
# changing the case: "bei weniger als $d+1$ Datenpunkten", "bei mehr als
# zwei Merkmalen" (companion issues #61 and #63)
_COMPARATIVES = {"mehr", "weniger", "höchstens", "mindestens", "maximal",
                 "minimal", "genau", "etwa", "rund", "über", "unter"}
# the prepositions that take the dative whatever follows, so a plural after
# one of them is dative with no reading of the sentence required. The
# two-way prepositions are deliberately absent: "auf Datenpunkte" needs the
# governing noun to decide, which a pattern cannot supply.
_ALWAYS_DAT_PREPS = ("von", "aus", "mit", "zu", "bei", "nach", "seit",
                     "gegenüber", "außer", "entgegen", "samt", "binnen")


def _inflect_prepositional_plural(translated, table, lang):
    """A dative plural governed by a preposition with no determiner between.

    Three shapes from the German routine's reports of 2026-12-14 and
    2026-12-15 (companion issues #61 and #63), none of which the
    determiner-based pass can see, because `_split_det` needs a determiner
    and there is none:

    (a) a comparative and a math span, "bei weniger als $d + 1$
        \\glspl{datapoint}" (mvndist);
    (b) a comparative and a numeral, "bei mehr als zwei \\glspl{feature}"
        (outlier);
    (c) the second element of a coordination, "von \\glspl{lossfunc} und
        \\glspl{regularizer}" (norm), where the preposition governs every
        element and only the first one carries it visibly.

    Only the prepositions that always take the dative are used. A two-way
    preposition is left alone on purpose: "auf Datenpunkte, die gezogen
    werden" is decided by the noun that governs it, not by the pattern.
    """
    # a sentence-initial preposition is capitalized ("Bei mehr als zwei
    # Merkmalen" opens the outlier abstract), so both forms are matched
    forms = {w for p_ in _ALWAYS_DAT_PREPS for w in (p_, p_[:1].upper() + p_[1:])}
    preps = "|".join(sorted(forms, key=len, reverse=True))
    comps = "|".join(sorted(_COMPARATIVES, key=len, reverse=True))
    nums = "|".join(sorted(_NUMBER_WORDS, key=len, reverse=True))

    def dative(key, cmd):
        row = table.get(key)
        datpl = (row or {}).get("datpl_de", "")
        if not datpl or datpl == (row.get(f"plural_{lang}") or ""):
            return None
        return datpl[:1].upper() + datpl[1:] if cmd[0] == "G" else datpl

    # (a) and (b): preposition, an optional comparative with "als", an
    # optional numeral or math span, then the call -- which may carry a
    # hyphenated prefix glued to it, "von Nicht-Konzept-\\glspl{datapoint}"
    # (cav, relay #123, findings 3 and 4). The prefix is the first element
    # of the compound and the call its head, so the head takes the dative
    # plural and the prefix stays as written; the next sentence of the same
    # entry, "von zufällig gezogenen \\glsdatpl{datapoint}", had been right
    # all along, which is what made the compound the outlier. The whitespace
    # after the preposition is carried over rather than rewritten as one
    # space, since it is a line break here (the lesson of _rebuild).
    def direct(m):
        lead, ws, mid, prefix, cmd, key = m.groups()
        form = dative(key, cmd)
        if form is None:
            return m.group(0)
        return f"{lead}{ws}{mid}{prefix or ''}\\glslink{{{key}}}{{{form}}}"

    out = re.sub(r"(?<![\w-])((?:" + preps + r"))(\s+)"
                 r"((?:(?:" + comps + r")\s+als\s+)?"
                 r"(?:(?:\$[^$]+\$|\d+(?:[.,]\d+)?|" + nums + r")\s+)?)"
                 r"((?:[A-ZÄÖÜ][A-Za-zÄÖÜäöüß]*-)+)?"
                 r"\\([Gg]lspl)\{([\w-]+)\}(?![\w])",
                 direct, translated)

    # (c) the second element of a coordination. The first element is a noun
    # or a link, nothing between carries a comma or a verb, and the whole
    # phrase stays short, so "von Verlustfunktionen und Regularisierungstermen"
    # is reached while a new clause after "und" is not.
    def coordinated(m):
        lead, first, conj, cmd, key = m.groups()
        form = dative(key, cmd)
        if form is None:
            return m.group(0)
        return f"{lead} {first}{conj} \\glslink{{{key}}}{{{form}}}"

    return re.sub(r"(?<![\w-])((?:" + preps + r"))\s+"
                  r"((?:" + _PP_NOUN + r"|\\[Gg]lspl\{[\w-]+\})\s+)"
                  r"(und|oder|sowie)\s+"
                  r"\\([Gg]lspl)\{([\w-]+)\}(?![\w])",
                  coordinated, out)


_WEAK_NUM_DETS = ("der", "die", "das", "dem", "den", "des", "dieser", "diese",
                  "dieses", "diesem", "diesen", "jener", "jene", "jenes",
                  "jenem", "jenen")


def _inflect_weak_numeral(translated, table, lang):
    """The numeral "ein" between a determiner and a linked noun declines
    weak: "that one \\gls{probability}" is "dieser EINEN Wahrscheinlichkeit",
    and the German read "folgt allein aus dieser eine \\gls{probability}"
    (bootstrap, relay #123, finding 2). No pass reached it, because
    `_split_det` takes the LAST known determiner before the call and "eine"
    is one: it is read as the article of the phrase, and an article is never
    inflected.

    Only after a preposition that always governs the dative, where the weak
    ending is -en in every gender and number, so neither the table nor the
    gender is consulted. And only with no comma before the preposition: ",
    mit der ein \\gls{linclass} $\\sensattr$ vorhersagt" (sensattr) is a
    prepositional relative clause, where the article belongs to the pronoun
    and the numeral opens a phrase of its own in the nominative. Those are
    the other five occurrences of the shape in the edition, all of them
    relative clauses, all of them introduced by that comma."""
    if lang != "de":
        return translated
    preps = "|".join(sorted((w for p in _ALWAYS_DAT_PREPS
                             for w in (p, p[:1].upper() + p[1:])),
                            key=len, reverse=True))
    dets = "|".join(sorted(_WEAK_NUM_DETS, key=len, reverse=True))

    def fix(m):
        if re.search(r",\s*$", m.string[:m.start()]):
            return m.group(0)
        return m.group(1) + m.group(2) + m.group(3) + m.group(4) + "einen" + m.group(6)

    return re.sub(r"(?<![\w-])((?:" + preps + r"))(\s+)((?:" + dets + r"))(\s+)"
                  r"(ein|eine|einen|einem|einer|eines)(\s+)"
                  r"(?=\\[Gg]ls(?:pl)?\{[\w-]+\})",
                  fix, translated)


# verbs that govern the dative, in the forms the entries use; "gleichen",
# "dienen" and "folgen" are left out, since a bare plural before them is as
# often their subject ("Merkmale gleichen Typs", "daraus folgen Schranken")
_DATIVE_VERBS = ("zugrunde liegen", "zugrunde liegt", "zugrunde lag", "zugrunde lagen",
                 "zugrunde liegend", "zugrunde liegende", "zugrunde liegenden",
                 "entsprechen", "entspricht", "entsprach", "entsprachen",
                 "ähneln", "ähnelt", "widersprechen", "widerspricht",
                 "unterliegen", "unterliegt", "zugutekommen", "zugutekommt",
                 "entgegenwirken", "entgegenwirkt", "vorausgehen", "vorausgeht",
                 "innewohnen", "innewohnt", "zugeordnet", "zugewiesen", "hinzugefügt")


def _inflect_dative_verb_object(translated, table, lang):
    """A bare plural that is the object of a dative-governing verb inside a
    relative clause: "Architekturen, die modernen \\glspl{llm} zugrunde
    liegen" rendered "die modernen große Sprachmodelle zugrunde liegen"
    (ann, relay #121, finding 2). The relative pronoun is the subject, so
    the plural before the verb is the object and takes the dative; a bare
    adjective before it in -e goes to -en. Only this shape: a comma, the
    pronoun, at most one lowercase adjective, the call and the verb. With
    a determiner of its own ("die den modernen \\glspl{llm} zugrunde
    liegen") the case pass has already decided."""
    if lang != "de":
        return translated
    verbs = "|".join(re.escape(v) for v in sorted(_DATIVE_VERBS, key=len, reverse=True))

    def fix(m):
        lead, adj, cmd, key, tail = m.groups()
        row = table.get(key)
        datpl = (row or {}).get("datpl_de", "")
        if not datpl or datpl == (row.get(f"plural_{lang}") or ""):
            return m.group(0)
        if adj:
            adj = re.sub(r"e(\s+)$", r"en\1", adj)
        return f"{lead}{adj or ''}\\glslink{{{key}}}{{{datpl}}}{tail}"
    return re.sub(r"(,\s*(?:die|der|das|welche|welcher|welches)\s+)"
                  r"((?:[a-zäöüß]+(?:e|en)\s+)?)"
                  r"\\([g]lspl)\{([\w-]+)\}"
                  r"(\s+(?:" + verbs + r")(?![\w]))", fix, translated)


def _inflect_nested_phrase(translated, table, lang):
    """A dative plural whose determiner is separated from the noun by a
    participial phrase with its own object: "auf den für das Training
    verwendeten \\glspl{datapoint}" (trainset, issue #48, finding 19), "bei
    mehreren an einer Wetterstation aufgezeichneten \\glspl{datapoint}"
    (kfoldcv, issue #46, finding 6). The determiner-based pass stops at the
    capitalized object; here the lead must be a dative-plural determiner or
    a dative preposition (with an optional quantifier), so the case is not in
    doubt, and the word before the noun must be a participle in -en."""
    def fix(m):
        lead, quant, pp, part, call = m.groups()
        mm = re.match(r"\\([Gg]lspl)\{([\w-]+)\}$", call) or \
            re.match(r"\\(glslink)\{([\w-]+)\}\{([^{}]*)\}$", call)
        if not mm:
            return m.group(0)
        cmd, key = mm.group(1), mm.group(2)
        text = mm.group(3) if cmd == "glslink" else None
        row = table.get(key)
        datpl = (row or {}).get("datpl_de", "")
        plural = (row or {}).get(f"plural_{lang}") or ""
        if not datpl or datpl == plural:
            return m.group(0)
        if lead.lower() not in _DAT_PL_DET and lead.lower() not in _DAT_PREPS:
            return m.group(0)
        if text is not None:
            # the model wrote a compound of the term as the link text, a form
            # no table field holds: "mit den durch den anderen Baum
            # gelabelten \glslink{feature}{Testmerkmale}"
            # (transferlearning, relay #114, finding 1, in its second
            # shape). The compound's head is the term, so the head takes
            # the table's dative plural and the prefix stays.
            if not plural or not text.lower().endswith(plural.lower()) or text == plural:
                return m.group(0)
            prefix = text[:len(text) - len(plural)]
            # the head of a compound is lowercase ("Testmerkmalen"), while
            # the table's form opens on a capital, as a German noun does
            form = prefix + (datpl[:1].lower() + datpl[1:] if prefix else datpl)
        else:
            form = datpl[:1].upper() + datpl[1:] if cmd[0] == "G" else datpl
        return f"{lead} {quant}{pp}{part} \\glslink{{{key}}}{{{form}}}"
    # the contracted forms too: the participial phrase's own preposition does
    # not decide the outer noun's case, and "mit den vom anderen Baum
    # gelabelten \\glspl{feature}" left the nominative plural standing
    # (transferlearning, relay #114, finding 1)
    preps = "|".join(sorted(_DAT_PREPS | _ACC_PREPS | _TWOWAY_PREPS
                            | {"vom", "zum", "zur", "beim", "im", "am",
                               "ins", "ans", "aufs", "fürs", "durchs", "ums"}))
    # the quantifier slot also takes a dative-plural determiner, and the
    # participial phrase may carry its own determiner, numeral, math span
    # and genitive tail: "mit den aus den $365$ Tagen des Jahres 2023
    # gelernten \glspl{modelparam}" (ppca, companion issue #63, finding 1)
    inner = (r"(?:(?:" + preps + r")\s+"
             r"(?:(?:den|der|des|dem|die|das|einem|einer|eines)\s+)?"
             r"(?:(?:\$[^$]+\$|\d+(?:[.,]\d+)?)\s+){0,2}"
             r"(?:[a-zäöüß]+\s+)?" + _PP_NOUN + r"\s+"
             r"(?:(?:des|der)\s+" + _PP_NOUN + r"\s+(?:\$?\d+\$?\s+)?){0,1}"
             r"(?:(?:und|mit|aus|für)\s+(?:allen\s+)?(?:[a-zäöüß]+\s+)?"
             + _PP_NOUN + r"\s+){0,1})")
    return re.sub(r"\b([A-Za-zÄÖÜäöüß]+)\s+"
                  r"((?:(?:beiden|allen|vielen|wenigen|einigen|mehreren|den)\s+)?)"
                  + "(" + inner + ")"
                  r"([a-zäöüß]+(?:ten|nen|enen|ierten|essen|enden))\s+"
                  r"(\\[Gg]lspl\{[\w-]+\}|\\glslink\{[\w-]+\}\{[^{}]*\})(?![\w])",
                  fix, translated)


# words after which a two-way preposition names a direction and takes the
# accusative: the nouns and participles of reducing, mapping, projecting,
# restricting, extending, embedding, splitting and transforming, as words
# or as the linked terms the entries write them with
_DIRECTION_WORDS = ("Reduktion", "Dimensionsreduktion", "Abbildung", "Projektion", "Einschränkung",
                    "Beschränkung", "Erweiterung", "Einbettung", "Zerlegung", "Aufteilung",
                    "Transformation", "reduziert", "abgebildet", "projiziert", "eingeschränkt",
                    "beschränkt", "erweitert", "eingebettet", "zerlegt", "aufgeteilt", "angewandt",
                    "angewendet", "übertragen")
_DIRECTION_KEYS = ("dimred", "projection", "map", "linearmap", "featuremap", "featuretransformation",
                   "embedding", "orthogonalprojection")
_DIRECTION_BEFORE = re.compile(r"(?:\b(?:" + "|".join(_DIRECTION_WORDS) + r")|\\[Gg]ls(?:pl)?\{(?:"
                               + "|".join(_DIRECTION_KEYS) + r")\}|\\glslink\{(?:"
                               + "|".join(_DIRECTION_KEYS) + r")\}\{[^{}]*\})\s*$")


def _inflect_bare_plural(translated, table, lang):
    """Two plural forms the determiner-based pass cannot see.

    (1) No determiner at all, an adjective in the strong -en form, then a
    \\glspl: in German the strong plural ending -en is dative and nothing
    else (nominative and accusative take -e, genitive -er), so "auf
    ungelabelten \\glspl{datapoint}" and "flachen \\glspl{decisiontree}"
    need the table's dative plural -- "Datenpunkten", "Entscheidungsbäumen"
    (issue #36, findings 6 and 10). (2) The converse: a \\glslink already
    holding the dative plural right after "die/der + beiden/allen/..." is
    nominative, accusative or genitive plural and goes back to \\glspl
    ("der beiden neuen Merkmalen" -> "Merkmale", findings 9 and 14).
    """
    def dative(m):
        lead, adj, cmd, key = m.group(1), m.group(2), m.group(3), m.group(4)
        row = table.get(key)
        if not row:
            return m.group(0)
        datpl = row.get("datpl_de", "")
        if not datpl or datpl == (row.get(f"plural_{lang}") or ""):
            return m.group(0)
        if lead.lower() not in _BARE_LEADS:
            return m.group(0)          # a determiner may stand further back
        # "und dessen \glspl{fixedpoint} sind": a pronoun in -en is not an
        # adjective, and the noun after it is the subject (sqerrloss, 2026-12-03)
        if adj.lower() in _ALL_DETS or adj.lower() in _PRONOUNS_EN:
            return m.group(0)
        form = datpl[:1].upper() + datpl[1:] if cmd[0] == "G" else datpl
        return f"{lead} {adj} \\glslink{{{key}}}{{{form}}}"
    out = re.sub(r"(?<![\w-])([A-Za-zÄÖÜäöüß]+)\s+([a-zäöüß]+en)\s+\\([Gg]lspl)\{([\w-]+)\}(?![\w])",
                 dative, translated)

    def back(m):
        key, text = m.group(3), m.group(4)
        row = table.get(key)
        datpl, plural = row.get("datpl_de") or "", row.get(f"plural_{lang}") or ""
        if not row or not datpl or datpl == plural:
            return m.group(0)
        if text == datpl:
            return f"{m.group(1)} {m.group(2)}\\glspl{{{key}}}"
        # the dative plural behind a hyphenated prefix inside the link text:
        # "für die beiden \glslink{feature}{Temperatur-Merkmalen}" (lda,
        # issue #46, finding 10) keeps its prefix and goes back to the plural
        pm = re.match(r"([A-ZÄÖÜ][A-Za-zÄÖÜäöüß]*-)" + re.escape(datpl) + r"$", text)
        if pm:
            return f"{m.group(1)} {m.group(2)}\\glslink{{{key}}}{{{pm.group(1)}{plural}}}"
        return m.group(0)
    # "die vier \glslink{datapoint}{Datenpunkten} allein" is nominative
    # (finetuning, issue #38): a number word counts like a quantifier
    # ... and so is "die mit $2/m$ skalierten quadrierten \glslink{singularvalue}
    # {Singulärwerten}": the prepositional phrase after the article is an
    # attribute, and an earlier pass had inflected the noun to the dative
    # of its preposition (featuremtx, issue #38); the optional group takes
    # one preposition with a MATH object only -- "die aus denselben zehn
    # Datenpunkten gelernt wurden" is a relative clause and keeps its dative
    preps = "|".join(sorted(_DAT_PREPS | _ACC_PREPS))
    # the determiner in either case: "Die drei Datenpunkten des Beispiels"
    # opens a caption (logloss, issue #48, finding 17); "alle"/"beide"/
    # "sämtliche" are nominative or accusative plural themselves, so "durch
    # alle drei Datenpunkten" goes back to the plural (trainset, finding 20)
    out = re.sub(r"\b([Dd]ie|[Dd]er|[Dd]iese|[Jj]ene|[Aa]lle|[Bb]eide|[Ss]ämtliche)\s+((?:(?:" + preps + r")\s+\$[^$]+\$\s+)?"
                 r"(?:(?:beiden|allen|vielen|wenigen|einigen|mehreren|"
                 + "|".join(sorted(_NUMBER_WORDS)) + r"|[a-zäöüß]+en|\d+)\s+)+)\\glslink\{([\w-]+)\}\{([^{}]+)\}",
                 back, out)

    # (2b) "viele gelabelten \\glspl{datapoint}" (label, issue #46, finding
    # 7): after the bare quantifiers viele/einige/mehrere/wenige/andere/manche,
    # nominative or accusative plural, an adjective takes the strong ending
    # -e; "-en" after them would be the dative, which the quantifier itself
    # would then carry ("vielen gelabelten")
    out = re.sub(r"\b(viele|einige|mehrere|wenige|andere|manche|Viele|Einige|Mehrere|Wenige)\s+([a-zäöüß]+)en(\s+\\glspl\{[\w-]+\})",
                 lambda m: f"{m.group(1)} {m.group(2)}e{m.group(3)}", out)
    # the same after a quantifier when the adjective sits inside the link:
    # "viele \glslink{labeleddatapoint}{gelabelten Datenpunkte}" differs
    # from the table's plural "gelabelte Datenpunkte" only in the adjective
    # ending, so the bare \glspl, which renders the plural, replaces it
    def quant_link(m):
        key, text = m.group(2), m.group(3)
        row = table.get(key)
        plural = (row or {}).get(f"plural_{lang}") or ""
        if plural and text != plural and re.sub(r"en\b", "e", text) == plural:
            return f"{m.group(1)} \\glspl{{{key}}}"
        return m.group(0)
    out = re.sub(r"\b(viele|einige|mehrere|wenige|andere|manche|Viele|Einige|Mehrere|Wenige)\s+\\glslink\{([\w-]+)\}\{([^{}]+)\}",
                 quant_link, out)

    # (3) a bare number word before a dative plural: "Zwei Datenpunkten"
    # (caption), "bilden drei Clustern", "besitzt zwei Modellparametern"
    # (issue #40, findings 4, 8 and 12). A number word carries no case; only
    # a preposition or a dative determiner before it does ("mit zwei
    # Datenpunkten" stays), and a capitalized number word opens the sentence
    def numeral(m):
        lead, num, key, text, ws = m.group(1) or "", m.group(2), m.group(3), m.group(4), m.group(5)
        row = table.get(key)
        if not row or text != (row.get("datpl_de") or "") or text == (row.get(f"plural_{lang}") or ""):
            return m.group(0)
        l = lead.lower()
        # a nominative/accusative plural determiner or an accusative
        # preposition before the number word rules the dative out ("alle
        # drei", "durch drei"); a dative one or a two-way preposition keeps it
        dative_lead = (l in _BARE_LEADS or l in _DAT_PL_DET or l in _ALL_DETS
                       or l in _PRONOUNS_EN or l in _DAT_PL_LEADS)
        if l in _PL_NOM_LEADS or l in _ACC_PREPS:
            dative_lead = False
        # a two-way preposition takes the accusative after a word of
        # direction: "Reduktion auf zwei Merkmale", "abgebildet auf zwei
        # Merkmale" (scatterplot, issue #71, finding 7, three times); the
        # word may be a linked term (\gls{dimred} auf)
        if l in _TWOWAY_PREPS and _DIRECTION_BEFORE.search(m.string[:m.start()]):
            dative_lead = False
        if not num[0].isupper() and dative_lead:
            return m.group(0)
        return f"{lead}{ws}{num} \\glspl{{{key}}}"
    # ")" belongs in the lead class for the panel markers of a caption:
    # "(a) Vier \glslink{datapoint}{Datenpunkten}" is nominative and was
    # missed because the character before the numeral is ")" (kfoldcv,
    # issue #46, finding 5)
    out = re.sub(r"(?:([A-Za-zÄÖÜäöüß]+)|^|(?<=[.;:!?{()\]]))(\s*)\b(" + "|".join(sorted(_NUMBER_WORDS))
                 + "|" + "|".join(w.capitalize() for w in sorted(_NUMBER_WORDS))
                 + r")\s+\\glslink\{([\w-]+)\}\{([^{}]+)\}",
                 lambda m: numeral(_LeadMatch(m)), out, flags=re.M)

    # (4) a bare plural right before a participle that governs the dative:
    # "Knoten verschiedenen \glspl{cluster} zugeordnet werden" needs
    # "Clustern" (graphclustering, issue #40, finding 17). The lead here is
    # a noun, which rule (1) rightly refuses, since "die von der Wetterstation
    # aufgezeichneten Datenpunkte" has a noun before its participle too; the
    # verb decides instead. An article, pronoun or strong -e adjective before
    # the plural marks a subject or object and is left alone ("größere
    # \glspl{weight} zugewiesen" is the accusative object).
    def governed(m):
        lead, adj, key, ws, part = m.group(1) or "", m.group(2) or "", m.group(3), m.group(4), m.group(5)
        row = table.get(key)
        datpl = (row or {}).get("datpl_de", "")
        if not datpl or datpl == (row.get(f"plural_{lang}") or ""):
            return m.group(0)
        before = adj.strip() or lead
        if before.lower() in _ALL_DETS or before.lower() in _PRONOUNS_EN:
            return m.group(0)
        if not adj and re.fullmatch(r"[a-zäöüß]+(?:e|er|es)", lead):
            return m.group(0)
        return f"{lead}{m.group(6)}{adj}\\glslink{{{key}}}{{{datpl}}}{ws}{part}"
    return re.sub(r"([A-Za-zÄÖÜäöüß]+)(\s+)((?:[a-zäöüß]+en\s+)?)\\glspl\{([\w-]+)\}(\s+)"
                  r"(zugeordnet|zugewiesen|zugeteilt|zugeschrieben|zugerechnet|hinzugefügt|angehängt|gegenübergestellt)\b",
                  lambda m: governed(_GovMatch(m)), out)


class _GovMatch:
    """(lead, adjective with its space, key, whitespace, participle, space
    after the lead) from the governed-dative pattern."""
    def __init__(self, m):
        self._m = m
    def group(self, i=0):
        m = self._m
        return (m.group(0), m.group(1), m.group(3), m.group(4), m.group(5), m.group(6), m.group(2))[i]


class _LeadMatch:
    """(lead word or None, determiner or number word, key, link text,
    whitespace) from a pattern "(lead)(ws)(word) \\glslink{key}{text}"."""
    def __init__(self, m):
        self._m = m
    @property
    def string(self):
        return self._m.string
    def start(self):
        return self._m.start()
    def group(self, i=0):
        m = self._m
        return (m.group(0), m.group(1), m.group(3), m.group(4), m.group(5), m.group(2))[i]


# the adjective suffixes that let a CAPITALIZED first word of a name count as
# an adjective: "Gaußsches Mischmodell", "Spektrales Clustering", "Künstliche
# Intelligenz", "Finnisches Meteorologisches Institut" take the weak ending
# after an article like a lowercase adjective does ("das Gaußsches
# Mischmodell", 3 caches; "der Künstliche Intelligenz", xaiterm, issue #32).
# "Sparse PCA", "Message Passing" and "Edge Computing" end in -e too and are
# no adjectives, which is what the suffix list is for.
_ADJ_SUFFIX = re.compile(r"(?:sch|isch|lich|al|ell|iv|är|ig|bar|haft|los|sam|end|ert|iert)(?:es|er|e)$")


def _is_adjective_form(w):
    return bool(re.match(r"[a-zäöü]\w*(?:es|er|e)$", w)
                or (re.match(r"[A-ZÄÖÜ]", w) and _ADJ_SUFFIX.search(w) and "-" not in w))


def _opens_on_adjective(name):
    return bool(name and " " in name and _is_adjective_form(name.split()[0]))


# "in dem beide lineare Abbildungen sind": a relative pronoun right before
# "beide" and a copula right after the call make "beide" the subject and
# the name its predicate (autoencoder, relay #121, finding 3)
_REL_BEFORE_BEIDE = re.compile(r"(?:^|[\s,])(?:dem|denen|der|die|das|welchem|welchen|welcher)\s*$")
_COPULA_AFTER = re.compile(r"\s+(?:sind|ist|waren|war|seien|wären|sein|bleiben|bleibt)(?![\w])")
# the auxiliaries too, for a passive or a perfect: "Ihre beiden
# \glsdatpl{modelparam} WERDEN aus ... berechnet" (covmtx, relay #127)
_FINITE_AFTER = re.compile(r"\s+(?:sind|ist|waren|war|seien|wären|sein|bleiben|bleibt"
                           r"|werden|wird|wurden|wurde|haben|hat|hatten|hatte)(?![\w])")
# the nominative and accusative plural determiners that take the WEAK
# "beiden": after them the ending says nothing about the case
_NOM_ACC_PL_DET = {"die", "diese", "jene", "alle", "keine", "welche",
                   "ihre", "seine", "unsere", "meine", "deine", "eure"}


def _clause_is_verb_final(rest):
    """Does the clause that follows end in a finite verb? The last word
    before the next ".", ";" or "," is lowercase, ends in a verb ending and
    is no determiner or preposition -- "näherungsweise minimiert." yes, "und
    den \\glspl{testset}." no."""
    # a citation or a math span at the end of the clause is not its verb,
    # and "\citep[Abschn.~5]{X}" even carries a period of its own
    clean = re.sub(r"\\[A-Za-z]+(?:\[[^\]]*\])?(?:\{[^{}]*\})*", " ", rest)
    clean = re.sub(r"\$[^$]*\$", " ", clean)
    seg = re.split(r"[.;,]", clean, 1)[0]
    words = re.findall(r"[A-Za-zÄÖÜäöüß]+", seg)
    if not words:
        return False
    w = words[-1].lower()
    if w in _ALL_DETS or w in _DAT_PREPS or w in _ACC_PREPS or w in _PRONOUNS_EN:
        return False
    return bool(re.search(r"(?:t|te|ten|et|en)$", w)) and words[-1][0].islower()


def _inflect_adjectives(translated, table, lang):
    """A German name that opens on adjectives takes the WEAK or MIXED ending
    after a determiner, which a \\gls cannot supply: "das \\gls{deepnet}"
    renders "das tiefes Netz", "einer \\gls{mvndist}" "einer multivariate
    Normalverteilung". The call is rewritten as \\glslink{key}{inflected
    name} with the ending the determiner dictates — "das tiefe Netz", "dem
    linearen Modell", "einer multivariaten Normalverteilung", "die
    künstlichen Neuronen" — deterministically from the table, since
    neither flash nor argon wrote the \\glslink form when asked (ann,
    2026-11-26). der/die are resolved by gender and number."""
    def fix(m):
        sd = _split_det(m)
        if not sd:
            return m.group(0)
        art, between, prefix, cmd, key = sd
        row = table.get(key)
        if not row:
            return m.group(0)
        plural = "pl" in cmd
        name = (row.get(f"plural_{lang}") or row.get(f"name_{lang}", "")) if plural else row.get(f"name_{lang}", "")
        if not _opens_on_adjective(name):
            return m.group(0)
        a = art.lower(); g = row.get("gender", "")
        pm = _POSSESSIVE.fullmatch(a)
        # "die" after a comma is a relative pronoun, and the name after it a
        # bare predicate or object with no article of its own: "Merkmale,
        # die \glspl{gaussrv} sind" is "Gaußsche Zufallsvariablen", the
        # strong form, not "die Gaußschen" (samplesize, issue #71, finding 6)
        am = re.search(r"(?<![\w-])" + re.escape(art) + r"(?![\w-])", m.group(0))
        head = translated[:m.start()] + (m.group(0)[:am.start()] if am else "")
        # "welche" after a comma is a relative pronoun only when a noun
        # stands before the comma ("Neuronen, welche"); after a verb it is
        # the interrogative determiner of an indirect question and the
        # adjective is weak: "legen fest, welche künstlichen Neuronen"
        # (ann, relay #121, finding 1)
        rel_welche = (a in ("welche", "welcher", "welches")
                      and re.search(r"(?:[A-ZÄÖÜ][A-Za-zÄÖÜäöüß]*|\}|\$|\))\s*,\s*$", head))
        # "den" after a comma is the ACCUSATIVE relative pronoun, and the
        # term after it the subject of a verb-final relative clause: "der
        # Ratio-Cut, den \gls{specclustering} näherungsweise minimiert"
        # rendered "den Spektralen Clustering" because "den" was read as the
        # term's own article (clustering, relay #125, finding 3). "den" after
        # a comma can also be a real article in an apposition ("zwei Mengen,
        # den \gls{trainset} und ..."), so the clause must end in a finite
        # verb for this to fire.
        rel_den = (a == "den" and re.search(r",\s*$", head)
                   and _clause_is_verb_final(translated[m.end():]))
        if (a in ("die", "der", "das") and re.search(r",\s*$", head)) or rel_welche or rel_den:
            end = "e" if plural else {"m": "er", "f": "e", "n": "es"}.get(g, "")
            if not end:
                return m.group(0)
        elif a in _WEAK or a in ("einer", "keiner", "ihrer", "seiner", "unserer", "welcher"):
            end = _WEAK.get(a, "en")
        elif a in ("der", "dieser", "jeder"):
            end = "e" if (g == "m" and not plural) else "en"
        elif a in ("die", "diese", "jede", "eine", "keine", "welche", "solche"):
            # "welche" and "solche" decline like "diese": "welche
            # künstlichen Neuronen" rendered "welche künstliche" because
            # the word sat in no branch (ann, relay #121, finding 1)
            end = "en" if plural else "e"
        elif a in ("beide", "alle", "sämtliche") and plural:
            # "beide lineare Abbildungen" -> "beide linearen Abbildungen"
            # (issue #36, finding 13): beide and alle decline like the
            # definite article
            end = "en"
            # ... when "beide" is the determiner. After a relative pronoun
            # and before a copula it is the SUBJECT and the name its
            # predicate, which has no determiner and takes the strong
            # form: "in dem beide lineare Abbildungen sind", not
            # "linearen" (autoencoder, relay #121, finding 3)
            if (a == "beide" and _REL_BEFORE_BEIDE.search(head)
                    and _COPULA_AFTER.match(translated[m.end():])):
                end = "e"
        elif a in ("viele", "einige", "mehrere", "wenige", "andere", "manche") and plural:
            # the indefinite quantifiers take the strong ending: "viele
            # gelabelte Datenpunkte", not "gelabelten" (label, issue #46,
            # finding 7; until 2026-12-10 this branch sat with beide/alle)
            end = "e"
        elif a in ("beiden", "allen", "vielen", "einigen", "mehreren", "wenigen") and plural:
            # "die beiden lineare Abbildungen" -> "die beiden linearen
            # Abbildungen": the quantifier after die/der is the determiner
            # _split_det finds, and it was in no branch (inverse, issue #44)
            end = "en"
        elif pm and pm.group(1) == "e":
            # a possessive in -e: feminine singular keeps the strong -e, the
            # plural takes -en ("seine euklidischen Abstände", gmm, #40)
            end = "en" if plural else "e"
        elif pm and pm.group(1) in ("en", "em", "er", "es"):
            end = "en"
        else:
            return m.group(0)
        out = []
        for w in name.split():
            if _is_adjective_form(w) and all(_is_adjective_form(x) for x in out):
                out.append(re.sub(r"(es|er|e)$", end, w))
            else:
                out.append(w)
        text = " ".join(out)
        if text == name:
            return m.group(0)        # the strong form is the right one: keep the call and its first-use expansion
        if cmd[0] == "G":
            text = text[:1].upper() + text[1:]
        return _rebuild(m, art, between, f"\\glslink{{{key}}}{{{prefix}{text}}}")
    out = _LINK_PAT.sub(fix, translated)

    # the same after the fact, for a cache that already carries the weak
    # form as a link: ", die \glslink{gaussrv}{Gaußschen Zufallsvariablen}
    # sind" goes back to the bare plural call when the text differs from the
    # table's plural only by that ending (so --rerepair reaches it)
    def rel_link(m):
        lead, key, text = m.group(1), m.group(2), m.group(3)
        row = table.get(key)
        plural = (row or {}).get(f"plural_{lang}") or ""
        tw, pw = text.split(), plural.split()
        if (plural and text != plural and len(tw) == len(pw)
                and all(t == w or (w.endswith("e") and t == w + "n") for t, w in zip(tw, pw))):
            return f"{lead}\\glspl{{{key}}}"
        return m.group(0)
    out = re.sub(r"(,\s*die\s+)\\glslink\{([\w-]+)\}\{([^{}]+)\}", rel_link, out)

    # the same for the ACCUSATIVE relative pronoun and a SINGULAR name that
    # an earlier pass inflected weakly: ", den \glslink{specclustering}
    # {Spektralen Clustering} näherungsweise minimiert" is the subject of the
    # relative clause and takes the strong form, "Spektrales Clustering"
    # (clustering, relay #125, finding 3). The clause must end in a finite
    # verb, so an apposition keeps its article.
    def rel_den_link(m):
        lead, key, text = m.group(1), m.group(2), m.group(3)
        row = table.get(key) or {}
        name = row.get(f"name_{lang}", "")
        if not name or text == name or not _opens_on_adjective(name):
            return m.group(0)
        g = row.get("gender", "")
        strong = {"m": "er", "f": "e", "n": "es"}.get(g, "")
        head, rest = name.split(" ", 1) if " " in name else (name, "")
        want = re.sub(r"(?:e|es|em|en|er)$", "", head) + strong + (" " + rest if rest else "")
        if text != want and re.sub(r"\s+", " ", text) != want:
            # only undo an ending, never rename
            tw, ww = text.split(), want.split()
            if len(tw) != len(ww) or any(a[:4] != b[:4] for a, b in zip(tw, ww)):
                return m.group(0)
        if not _clause_is_verb_final(m.string[m.end():]):
            return m.group(0)
        return f"{lead}\\glslink{{{key}}}{{{want}}}"
    out = re.sub(r"(,\s*den\s+)\\glslink\{([\w-]+)\}\{([^{}]+)\}", rel_den_link, out)

    # and the predicate after "beide" as subject, for a cache that carries
    # the weak form as a dative-plural command or a link: "in dem beide
    # \glsdatpl{linearmap} sind" goes back to the bare plural call
    # (autoencoder, relay #121, finding 3)
    def beide_pred(m):
        lead, key, text = m.group(1), m.group(2) or m.group(3), m.group(4)
        row = table.get(key) or {}
        if text is not None and text != (row.get("datpl_de") or ""):
            return m.group(0)
        if not _REL_BEFORE_BEIDE.search(m.string[:m.start()]):
            return m.group(0)
        return f"{lead}\\glspl{{{key}}}"
    out = re.sub(r"(beide\s+)(?:\\glsdatpl\{([\w-]+)\}|\\glslink\{([\w-]+)\}\{([^{}]+)\})"
                 r"(?=" + _COPULA_AFTER.pattern + r")", beide_pred, out)

    # "Ihre beiden \glsdatpl{modelparam} werden aus ... berechnet": after a
    # possessive or a nominative/accusative plural determiner, the "-en" of
    # "beiden" is the WEAK ending, not a dative, and a finite auxiliary right
    # after the call shows the phrase is the subject. The plural forms of the
    # nominative and the accusative coincide, so the bare \glspl is right for
    # either (covmtx, relay #127, finding 2)
    def poss_beiden(m):
        det, key, text = m.group(1), m.group(3) or m.group(4), m.group(5)
        if m.group(2).lower() not in _NOM_ACC_PL_DET:
            return m.group(0)
        row = table.get(key) or {}
        if text is not None and text != (row.get("datpl_de") or ""):
            return m.group(0)
        return f"{det}\\glspl{{{key}}}"
    return re.sub(r"((\w+)\s+beiden\s+)"
                  r"(?:\\glsdatpl\{([\w-]+)\}|\\glslink\{([\w-]+)\}\{([^{}]+)\})"
                  r"(?=" + _FINITE_AFTER.pattern + r")", poss_beiden, out)

# ------------------------------------------------------------ grammar pass
# LanguageTool, run locally (Java; the language_tool_python package fetches
# LanguageTool 6.8 once into ~/.cache). On the four German faults the author
# met on the ann page (2026-11-26) it flagged all four — "zum Ausgabe"
# (ZUM_FEM_NOMEN), "einem tiefes Netz" and "eines Zufallsvektor"
# (DE_AGREEMENT), "das tiefes Netz" (DEF_ARTIKEL_INDEF_ADJ) — and passed the
# corrected sentence. It reads the German PROSE as a reader would see it:
# \gls calls rendered to the table's names, \glslink to its text, math and
# citations removed, so an article that disagrees with a rendered name is
# caught where the structural guard cannot see it.
_LT = None
_LT_NOISE = ("WHITESPACE", "COMMA_PARENTHESIS", "UPPERCASE_SENTENCE_START",
             "PUNCTUATION_PARAGRAPH_END", "LEERZEICHEN", "ABKUERZUNG", "TYPOGRAFISCHE",
             "GERMAN_SPELLER_RULE", "MORFOLOGIK", "DOPPELTE_SATZZEICHEN", "ZAHL_IM_WORT")


def _languagetool(lang):
    global _LT
    if _LT is None:
        try:
            import language_tool_python
        except ImportError:
            sys.exit("--grammar needs the language_tool_python package: run as\n"
                     "  uv run --with language_tool_python python3 scripts/translate_entries.py ...")
        _LT = language_tool_python.LanguageTool({"de": "de-DE"}.get(lang, lang))
    return _LT


def plain_german(text, table, lang):
    """The translated prose as the reader sees it, for a grammar checker."""
    t = re.sub(r"\\begin\{(figure|algorithm|table)\}.*?\\end\{\1\}", " ", text, flags=re.S)
    t = re.sub(r"(?m)%.*$", "", t)
    t = re.sub(r"\\\[.*?\\\]|\\begin\{(?:equation|align|gather)\*?\}.*?\\end\{(?:equation|align|gather)\*?\}", ".", t, flags=re.S)
    t = re.sub(r"(?<!\\)\$[^$]*\$", "", t)
    t = re.sub(r"\\glslink\{[\w-]+\}\{([^{}]*)\}", r"\1", t)
    def gls(m):
        cmd, key = m.group(1), m.group(2)
        row = table.get(key, {})
        name = (row.get(f"plural_{lang}") or row.get(f"name_{lang}") or key) if "pl" in cmd else (row.get(f"name_{lang}") or key)
        return name[:1].upper() + name[1:] if cmd[0] == "G" else name
    t = re.sub(r"\\([Gg]ls(?:pl)?)\{([\w-]+)\}", gls, t)
    t = re.sub(r"\\(?:citep|citet|citealp|cite)\s*(?:\[[^\]]*\])*\{[^}]*\}", "", t)
    t = re.sub(r"\\(?:ref|eqref|label|index)\{[^}]*\}", "1", t)
    t = re.sub(r"\\(?:emph|textbf|textit|texttt)\{([^{}]*)\}", r"\1", t)
    t = re.sub(r"\\\\", " ", t)
    t = re.sub(r"~", " ", t)
    t = re.sub(r"\\[A-Za-z]+\*?(\{[^{}]*\})*", "", t)
    t = re.sub(r"[{}]", "", t)
    t = re.sub(r"\s*\(\s*\)", "", t)
    t = re.sub(r"\s+([,.;:])", r"\1", t)
    return re.sub(r"\s+", " ", t).strip()


def _plain_with_links(text, table, lang):
    """plain_german with a map of every rendered link: [(plain_start,
    plain_end, tex_start, tex_end, key, cmd, rendered)] over the
    intermediate TeX in which only the link calls remain."""
    t = re.sub(r"\\begin\{(figure|algorithm|table)\}.*?\\end\{\1\}", lambda m: " " * len(m.group(0)), text, flags=re.S)
    t = re.sub(r"(?m)%.*$", lambda m: " " * len(m.group(0)), t)
    t = re.sub(r"\\\[.*?\\\]|\\begin\{(?:equation|align|gather)\*?\}.*?\\end\{(?:equation|align|gather)\*?\}",
               lambda m: "." + " " * (len(m.group(0)) - 1), t, flags=re.S)
    t = re.sub(r"(?<!\\)\$[^$]*\$", lambda m: " " * len(m.group(0)), t)
    t = re.sub(r"\\(?:citep|citet|citealp|cite)\s*(?:\[[^\]]*\])*\{[^}]*\}", lambda m: " " * len(m.group(0)), t)
    t = re.sub(r"\\(?:ref|eqref|label|index)\{[^}]*\}", lambda m: "1" + " " * (len(m.group(0)) - 1), t)
    t = re.sub(r"\\(?:emph|textbf|textit|texttt)\{([^{}]*)\}", lambda m: " " * (len(m.group(0)) - len(m.group(1)) - 1) + m.group(1) + " ", t)
    t = t.replace("\\\\", "  ").replace("~", " ")
    # the link calls stay; everything else that is a macro goes
    keep = re.compile(r"\\(?:[Gg]ls(?:pl)?\{[\w-]+\}|glslink\{[\w-]+\}\{[^{}]*\})")
    out, links, i = [], [], 0
    pos = 0  # plain length so far
    for m in keep.finditer(t):
        chunk = t[i:m.start()]
        chunk = re.sub(r"\\[A-Za-z]+\*?(\{[^{}]*\})*", " ", chunk).replace("{", " ").replace("}", " ")
        out.append(chunk); pos += len(chunk)
        call = m.group(0)
        if call.startswith("\\glslink"):
            mm = re.match(r"\\glslink\{([\w-]+)\}\{([^{}]*)\}", call); key, rendered, cmd = mm.group(1), mm.group(2), "glslink"
        else:
            mm = re.match(r"\\([Gg]ls(?:pl)?)\{([\w-]+)\}", call); cmd, key = mm.group(1), mm.group(2)
            row = table.get(key, {})
            rendered = (row.get(f"plural_{lang}") or row.get(f"name_{lang}") or key) if "pl" in cmd else (row.get(f"name_{lang}") or key)
            if cmd[0] == "G":
                rendered = rendered[:1].upper() + rendered[1:]
        links.append((pos, pos + len(rendered), m.start(), m.end(), key, cmd, rendered))
        out.append(rendered); pos += len(rendered)
        i = m.end()
    chunk = re.sub(r"\\[A-Za-z]+\*?(\{[^{}]*\})*", " ", t[i:]).replace("{", " ").replace("}", " ")
    out.append(chunk)
    return "".join(out), links, t


_REPAIR_RULES = ("DE_AGREEMENT", "DE_AGREEMENT2", "EINES_GENITIV", "ART_ADJ_SOL", "PRAEP_DAT",
                 "DEF_ARTIKEL_INDEF_ADJ", "SIMPLE_AGREEMENT_MAS", "MEIN_KLEIN_HAUS", "UEBER_EIN_MANGEL",
                 "MEINES_NICHT_GENITIV", "ZUM_FEM_NOMEN", "ZUR_MAS_NEUT_NOMEN", "ART_IND_ADJ_SUB")


def grammar_repair(text, table, lang):
    """LanguageTool's first suggestion applied where it concerns a linked
    term: an article or adjective ending before the rendered name, or the
    name's own case ending. "das Gradient" -> "der Gradient" / "den
    Gradienten", "eine Ensemble" -> "ein Ensemble", "eines Zufallsvektor"
    -> "eines Zufallsvektors" (run 10 rejected 40 entries on exactly these,
    which neither gemini-4-argon nor gemini-2.5-pro corrected when asked;
    2026-11-26). The rendered name becomes \\glslink{key}{form} when the
    suggestion inflects it, stays \\gls when only the words before it
    change. Anything the suggestion changes outside that window is left to
    the model."""
    plain, links, tex = _plain_with_links(text, table, lang)
    if not plain.strip():
        return text
    edits = []  # (tex_start, tex_end, replacement)
    for m in _languagetool(lang).check(plain):
        rid = m.rule_id or ""
        if not any(rid.startswith(r) for r in _REPAIR_RULES) or not m.replacements:
            continue
        a, b = m.offset, m.offset + m.error_length
        hit = [l for l in links if l[0] < b and l[1] > a]        # links the error span touches
        if len(hit) != 1:
            continue
        ps, pe, ts, te, key, cmd, rendered = hit[0]
        if a > ps or b < pe:                                       # the span must cover the whole name
            continue
        before = plain[a:ps]; after = plain[pe:b]
        if after.strip():
            continue
        row = table.get(key, {})
        forms = {row.get(f"name_{lang}", ""), row.get(f"plural_{lang}", ""), row.get("genitive_de", ""), row.get("datpl_de", "")}
        forms = {f for f in forms if f}
        cands = [r for r in m.replacements[:5] if r]
        # the article is what the model gets wrong; the name's case is the
        # case repair's job, so a suggestion that keeps the name comes first
        det = before.strip().lower()
        keep_det = [r for r in cands if r.lower().startswith(det + " ")] if det else []
        if det in _GEN_DET and keep_det:
            new = keep_det[0]                         # "eines Zufallsvektors", not "einen Zufallsvektor"
        else:
            new = next((r for r in cands if r.endswith(rendered)), None) or \
                  next((r for r in cands if any(r.endswith(f) for f in forms)), None) or cands[0]
        if not new.endswith(rendered):
            # the name itself inflected: the suggestion must end on a form of it
            form = next((f for f in sorted(forms, key=len, reverse=True) if new.endswith(f)), None)
            if form is None:
                # a one-word name with a new ending (Gradienten, Datensatzes)
                mm = re.match(r"^(.*?)(\S+)$", new)
                if not mm or not mm.group(2).startswith(rendered.split()[-1][:4]) or " " in rendered:
                    continue
                form = mm.group(2)
            head = new[:len(new) - len(form)]
            link = f"\\glslink{{{key}}}{{{form}}}"
        else:
            head = new[:len(new) - len(rendered)]
            link = tex[ts:te]
        if before.strip() == "" and head.strip() == "":
            continue
        # TeX span: from the determiner before the call to the end of the call
        tex_before = tex[:ts]
        bm = re.search(re.escape(before.strip()) + r"\s*$", tex_before) if before.strip() else None
        start = bm.start() if bm else ts
        if before.strip() and not bm:
            continue
        edits.append((start, te, head + link))
    # apply from the end on the ORIGINAL text through the intermediate's positions:
    # the intermediate keeps positions outside blocks/math equal to the original
    out = text
    for start, end, repl in sorted(edits, key=lambda e: -e[0]):
        if tex[start:end] != text[start:end]:
            continue
        out = out[:start] + repl + out[end:]
    return out


def grammar_findings(text, table, lang):
    """LanguageTool's grammar findings on the rendered German prose, each as
    'rule: message | <context> -> suggestion'. Spelling and typography are
    left out (technical vocabulary and TeX residue would drown them)."""
    plain = plain_german(text, table, lang)
    if not plain:
        return []
    out = []
    for m in _languagetool(lang).check(plain):
        rid = m.rule_id or ""
        if m.category not in ("GRAMMAR", "MISC") or any(n in rid for n in _LT_NOISE):
            continue
        a, b = m.offset, m.offset + m.error_length
        ctx = plain[max(0, a - 40):b + 30].replace("\n", " ")
        out.append(f"grammar {rid}: {m.message[:80]} | ...{ctx}... -> {', '.join(m.replacements[:2]) or '?'}")
    return out


def guard(english, translated):
    """Return a list of human-readable differences; empty means accepted."""
    findings = []
    # a \gls-family command glossaries does not define cannot be counted
    # by the signature and fails the site build instead; name it here
    for cmd in sorted(set(re.findall(r"\\([Gg]ls[A-Za-z]*)\b", translated)) - set(GLS_CMDS)):
        findings.append(f"unknown command \\{cmd}: not one of "
                        + ", ".join("\\" + c for c in GLS_CMDS))
    sig_en, sig_tr = signature(english), signature(translated)
    if _dollar_parity(translated) != _dollar_parity(english):
        # one dropped dollar shifts every later pairing (featuremtx, run 4
        # of 2026-11-25: 200 span findings for one missing $); name the
        # cause so the retry is asked for the one repair that fixes it
        sig_tr = dict(sig_tr)
        sig_tr["math spans"] = sig_en["math spans"]
        findings.append("an unpaired $: the translation has an odd number of "
                        "dollar signs where the source has an even one (or "
                        "the reverse); every $ of the source must come back")
    # a plural call that came back singular: the key count is unchanged, the
    # number is not ("Der Modellparameter werden", linreg, issue #48). The
    # German may hold an English plural as an inflected link, so a link
    # counts as a plural kept
    for key in sorted(set(re.findall(r"\\[Gg]lspl\{([\w-]+)\}", english))):
        k = re.escape(key)
        en_pl = len(re.findall(r"\\[Gg]lspl\{" + k + r"\}", english))
        en_sg = len(re.findall(r"\\[Gg]ls\{" + k + r"\}", english))
        de_pl = len(re.findall(r"\\[Gg]lspl\{" + k + r"\}", translated))
        de_sg = len(re.findall(r"\\[Gg]ls\{" + k + r"\}", translated))
        de_link = len(re.findall(r"\\glslink\{" + k + r"\}", translated))
        if de_sg > en_sg and en_pl > de_pl + de_link:
            findings.append(f"gls keys: \\glspl{{{key}}} came back as \\gls{{{key}}} "
                            f"({de_sg - en_sg}x, plural lost)")
    # the Synonyms line is translated item by item; a synonym the English
    # does not list is the model's addition ("Erwartungswert, arithmetisches
    # Mittel" for "expectation, expected value", mean, issue #56). Two
    # English synonyms may share one German word, so fewer items pass
    def _syn_items(text, label):
        m = re.search(label + r":\s*(.*?)\.?\s*(?:\\\\|See also:|Siehe auch:|$)", text, re.S)
        return [x for x in re.split(r",\s*", m.group(1).strip()) if x] if m else []
    n_en = len(_syn_items(english, "Synonyms"))
    n_de = len(_syn_items(translated, "Synonyme") or _syn_items(translated, "Synonyms"))
    if n_de > n_en:
        findings.append(f"synonyms: {n_de} listed where the source lists {n_en}; "
                        "translate the Synonyms line item by item and add none")
    for kind in sig_en:
        a, b = sig_en[kind], sig_tr[kind]
        if a == b:
            continue
        missing = {k: a[k] - b.get(k, 0) for k in a if a[k] > b.get(k, 0)}
        added = {k: b[k] - a.get(k, 0) for k in b if b[k] > a.get(k, 0)}
        for k, n in sorted(missing.items()):
            findings.append(f"{kind}: lost {n}x {k!r}")
        for k, n in sorted(added.items()):
            findings.append(f"{kind}: gained {n}x {k!r}")
    return findings


# ------------------------------------------------------------- the cache

CACHE_HEADER = ("%% generated by scripts/translate_entries.py "
                "- do not hand-edit\n"
                "%% lang: {lang}\n"
                "%% source-hash: {hash}\n"
                "%% model: {model}\n"
                "%% date: {date}\n")


def source_hash(fields):
    return hashlib.sha256(fields["_raw"].encode("utf-8")).hexdigest()


def cache_path(lang, key):
    return os.path.join(TRANSLATIONS, lang, f"{key}.tex")


# ------------------------------------------------- the translation memory
# One translated segment per English segment, keyed by the hash of the
# segment's text and of the German names it links (author's decision,
# 2026-12-20): a revision of one paragraph then retranslates that paragraph
# and reuses every other one byte for byte, so the German text of an entry
# no longer changes wholesale when one English sentence does, a diff of the
# cache shows the paragraph that changed, and the structural guard rolls
# the dice over one paragraph instead of the whole entry. The memory holds
# the model's answer after the math is restored and before the repairs,
# so the repairs run on reused text exactly as on fresh text. It is
# written only when the entry's translation was accepted, and read unless
# --force or --no-memory says otherwise. The record names the model that
# produced a segment; the hash does not include it, so a model change
# touches only the paragraphs that change afterwards (a deliberate full
# retranslation is --force --all).
MEMORY_VERSION = 1


def memory_path(lang):
    return os.path.join(TRANSLATIONS, lang, "memory.json")


def load_memory(lang):
    try:
        with open(memory_path(lang), encoding="utf-8") as fh:
            return json.load(fh).get("segments", {})
    except (OSError, ValueError):
        return {}


def save_memory(lang, segments):
    os.makedirs(os.path.join(TRANSLATIONS, lang), exist_ok=True)
    with open(memory_path(lang), "w", encoding="utf-8") as fh:
        json.dump({"_about": "translation memory of scripts/translate_entries.py: "
                             "one model answer per English segment, keyed by the "
                             "segment and the linked names; never hand-edit",
                   "version": MEMORY_VERSION, "segments": segments},
                  fh, ensure_ascii=False, indent=0, sort_keys=True)
        fh.write("\n")


def _segment_glossary(text, table, lang):
    """The German name, gender, plural and genitive of every term the
    segment links, in one line per key: part of the memory key, since a
    renamed term must retranslate the paragraphs that use it."""
    keys = sorted(set(re.findall(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}", text)))
    lines = []
    for k in keys:
        r = table.get(k) or {}
        lines.append(f"{k}={r.get(f'name_{lang}', '')}|{r.get('gender', '')}|"
                     f"{r.get(f'plural_{lang}', '')}|{r.get('genitive_de', '')}")
    return "\n".join(lines)


def segment_hash(text, table, lang):
    norm = re.sub(r"\s+", " ", text).strip()
    payload = f"{MEMORY_VERSION}\n{lang}\n{norm}\n{_segment_glossary(text, table, lang)}"
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def read_cache(lang, key):
    """Return (source_hash, fields) of the cached translation, or (None, {})."""
    path = cache_path(lang, key)
    if not os.path.isfile(path):
        return None, {}
    text = open(path, encoding="utf-8").read()
    m = re.search(r"^%% source-hash:\s*([0-9a-f]+)\s*$", text, re.M)
    cached_hash = m.group(1) if m else None
    body = text[text.index("\\newglossaryentry"):] if \
        "\\newglossaryentry" in text else ""
    fields = {}
    if body:
        start = body.index("{", body.index("}") + 1)
        end = et._find_matching_brace(body, start)
        if end > 0:
            fields = et._parse_fields(body[start + 1:end])
    return cached_hash, fields


def render_entry(key, fields, order):
    """Serialize a field dict back into a \\newglossaryentry block.

    `description={` stays on one line with its opening brace, because
    export_terms' _parse_fields skips spaces and tabs after a field name
    but not a newline — the fault that exported stochGD with an empty
    Definition while lualatex stayed happy.
    """
    lines = [f"\\newglossaryentry{{{key}}}"]
    parts = []
    for name in order:
        if name.startswith("_") or name not in fields:
            continue
        parts.append(f"{name}={{{fields[name]}}}")
    lines.append("{" + ",\n ".join(parts) + "\n}")
    return "\n".join(lines) + "\n"


def write_cache(lang, key, fields, order, src_hash, model):
    os.makedirs(os.path.join(TRANSLATIONS, lang), exist_ok=True)
    header = CACHE_HEADER.format(
        lang=lang, hash=src_hash, model=model,
        date=datetime.date.today().isoformat())
    with open(cache_path(lang, key), "w", encoding="utf-8") as fh:
        fh.write(header + "\n" + render_entry(key, fields, order))


# ------------------------------------------------------------ the translator

SYSTEM = """\
You translate one entry of a machine-learning dictionary from English into \
{language}. The input and the output are LaTeX source.

These are absolute, and a violation makes the translation unusable:
* NEVER translate, rename or drop a macro. \\featurevec stays \\featurevec.
* NEVER change the key inside \\gls{{...}}, \\glspl{{...}}, \\citep{{...}} or \
\\label{{...}}/\\ref{{...}}/\\eqref{{...}}. The keys are English identifiers, \
never translated, never inflected, never recapitalized, never given a \
German ending inside the braces (an ending goes after the closing brace, \
as in \\gls{{randomvector}}s); \
not words. Translate the prose AROUND them.
* NEVER translate inside math. Every $...$, \\[...\\] and equation \
environment must come back byte for byte, with one exception: the argument \
of \\text{{...}} inside math IS translated.
* NEVER add or remove a figure, an equation, an \\item or a sentence. The \
translation has the same structure as the source.
* A \\gls call renders the NOMINATIVE of the German name. Where the sentence \
needs another case or the weak adjective form after an article -- "dem tiefen \
Netz", "das lineare Modell", "eines künstlichen neuronalen Netzes" -- write \
\\glslink{{key}}{{inflected German name}} with the SAME key instead: the link \
stays, the words inflect. Keep \\gls where the nominative fits, and keep the \
article's gender equal to the table's (Ausgabe is f: "zur Ausgabe"). \
* An English noun phrase with a linked term as modifier, "\\gls{{ml}} method", \
"\\gls{{feature}} matrix", "\\gls{{training}} error", is NOT rendered as a \
hyphenated compound with the link ("maschinelles Lernen-Methode"): write the \
German construction, "Methode des \\glslink{{ml}}{{maschinellen Lernens}}", or the \
compound the table has when it is itself a linked term (\\gls{{featuremtx}}, \
\\gls{{trainerr}}). \
* NEVER add a \\gls{{...}} call the source does not have, and NEVER add \
spacing commands (\\quad, \\,) or line breaks inside math. Keep every \\index call.
* Translate the argument of \\index{{...}} — it is the back-of-book index \
term — and keep exactly one \\index call per source call.
* Keep the demo file paths in \\addplot table[...] exactly as they are.
* A \\TRBLOCK{{n}} token stands for a figure, algorithm or table that is \
translated separately; copy every such token exactly where it is.
* A segment named alttext.N is the alt text of a figure, the words a screen \
reader speaks: plain words with no macro, no \\gls and no math; indices are \
spoken ("x Index 1" for the English "x subscript 1"); keep its length and \
its sentences.
* A segment named figtextN.B is a label inside a figure -- an axis label, a \
legend entry, a table header or a note beside a brace: translate it as a short \
label, keep its \\gls calls and its math, add no sentence-final period, and keep \
it about as long as the English, since it has to fit the drawing.
* File paths in \\texttt{{...}} and {{pythondemos/...}} are copied byte for byte, \
underscores included.

Style:
* Impersonal register, as in the source. No "wir", no address to the reader.
* Use the given target-language term for the entry's own name, and let the \
declared gender decide every article and case you write around a \\gls call.
* A \\gls call renders the target-language term, so the article before it \
follows that term's gender, not the English one.
* Keep the house blocks: "Synonyms:" and "See also:" become their \
target-language headings, with the \\gls calls untouched. Translate the \
Synonyms line item by item and never add a synonym the English does not \
list; where two English synonyms share one target-language word, write it \
once.
* A loss, an error or a prediction "on a data point" is "für einen \
Datenpunkt" (für + accusative), never "auf einem Datenpunkt", which is \
an English calque (author, 2026-11-28).
* Standard target-language typography (quotation marks, decimal comma in \
prose; numbers inside math are untouched and keep the decimal POINT, 0.85 \
never 0,85).
"""

USER_HEADER = """\
Entry key: {key}
Target-language name: {name}
Gender: {gender}
Plural: {plural}
Translator's note from the term table: {note}

Translate every segment below into {language}. Answer with the SAME markers, \
one <<<SEGMENT name>>> line before each translated segment, in the same order, \
and <<<END>>> after the last one. Nothing else: no JSON, no code fences, no \
commentary.
"""

SCHEMA = {
    "type": "object",
    "properties": {"abstract": {"type": "string"},
                   "description": {"type": "string"}},
    "required": ["abstract", "description"],
    "additionalProperties": False,
}


BLOCK_ENVS = ("figure", "algorithm", "table")
PLACEHOLDER = "\\TRBLOCK{%d}"
# A request's burden is the number of \gls calls at least as much as its
# length: bootstrap (17965 characters, 130 calls) went in one or two
# requests at the old limits and came back twice having dropped links --
# 5x \gls{datapoint} and 1x \gls{decisiontree} on the second attempt,
# with a \mathcal{A} invented on top (2026-12-03). The limits are now
# small enough that a long entry is translated a few paragraphs at a
# time, and a request closes on EITHER limit. A chunk boundary is always
# a paragraph break, so no sentence is ever split, and the linked-term
# glossary rides in the header of every request, so terminology and
# gender stay pinned across the parts.
CHUNK = 4000       # characters of prose per segment
CALL = 4500        # characters of source per request
GLS_PER_CALL = 40  # \gls calls per request
# the models of the first and the second attempt, read by the German
# method page so that it names the model that runs rather than one typed
# into the page (gemini-4-argon as the first attempt: author, "use
# stronger models", 2026-11-26)
DEFAULT_MODEL = "gemini-4-argon"
RETRY_MODEL = "gemini-4-argon"


def _protect(text):
    """Replace every figure/algorithm/table block by a placeholder.

    The model never sees TikZ or an algorithmic body: the first run of
    2026-11-25 lost three `table[...]{...csv}` clauses of autoencoder's plots
    and inserted \\quad into backpropagation's displays. Only the captions of
    the blocks are translated, as segments of their own."""
    blocks = []
    def take(m):
        blocks.append(m.group(0))
        return PLACEHOLDER % (len(blocks) - 1)
    pat = re.compile(r"\\begin\{(" + "|".join(BLOCK_ENVS) + r")\}.*?\\end\{\1\}",
                     re.S)
    return pat.sub(take, text), blocks


# The prose commands of a protected block whose argument the model
# translates: the caption, and since relay issue #101 the figure's alt text
# (\alttext{...}, next to the caption; assets/ml_macros.tex prints nothing
# for it, the site build reads it as the <img alt>). The German page thus
# gets a German alt text under its German caption, and the structural guard
# accepts the body because the macro itself stays and only its words change.
# ... and since relay #127 the words inside a figure: \figtext{...} around an
# axis label, a legend entry, a table header or a note beside a brace
# (assets/ml_macros.tex prints the argument unchanged). A block may carry
# many, so each becomes a segment of its own, figtextN.B, and the German
# page compiles the figure with the German words. Numbers, units and UTC
# times are not wrapped: they read the same in both languages.
TEXT_CMDS = ("caption", "alttext", "figtext")


def _text_span(block, cmd):
    """(start, end) of the translatable argument of the first \\<cmd>{...}
    in the block: the balanced argument without a trailing \\label{...}."""
    i = block.find("\\" + cmd + "{")
    if i < 0:
        return None
    j = i + len(cmd) + 2
    depth, k = 1, j
    while k < len(block) and depth:
        depth += {"{": 1, "}": -1}.get(block[k], 0)
        k += 1
    inner = block[j:k - 1]
    m = re.search(r"\s*\\label\{[^}]*\}\s*$", inner)
    return j, j + (m.start() if m else len(inner))


def _caption_span(block):
    """(start, end) of the translatable part of \\caption{...}."""
    return _text_span(block, "caption")


def _all_text_spans(block, cmd):
    """(start, end) of EVERY \\<cmd>{...} argument of the block, in document
    order -- a figure carries one caption but many \\figtext calls."""
    spans, i = [], 0
    while True:
        i = block.find("\\" + cmd + "{", i)
        if i < 0:
            return spans
        j = i + len(cmd) + 2
        depth, k = 1, j
        while k < len(block) and depth:
            depth += {"{": 1, "}": -1}.get(block[k], 0)
            k += 1
        spans.append((j, k - 1))
        i = k


def _span_by_tag(block, tag):
    """The span a _text_spans tag names in another block of the same
    shape: "caption", "alttext", or "figtextN" (the N-th \\figtext)."""
    m = re.fullmatch(r"figtext(\d+)", tag)
    if not m:
        return _text_span(block, tag)
    spans = _all_text_spans(block, "figtext")
    n = int(m.group(1))
    return spans[n] if n < len(spans) else None


def _text_spans(block):
    """[(tag, start, end)] for every TEXT_CMDS argument of the block, in
    DESCENDING start order, so that substituting them one after another
    keeps the remaining offsets valid. The tag is the command name, or
    figtextN for the N-th \\figtext of the block."""
    spans = []
    for cmd in TEXT_CMDS:
        if cmd == "figtext":
            for n, (s0, s1) in enumerate(_all_text_spans(block, cmd)):
                spans.append((f"figtext{n}", s0, s1))
            continue
        sp = _text_span(block, cmd)
        if sp:
            spans.append((cmd, sp[0], sp[1]))
    return sorted(spans, key=lambda x: -x[1])


def _chunk(prose, limit=CHUNK):
    parts = re.split(r"(\n[ \t]*\\\\[ \t]*\n)", prose)
    chunks, cur = [], ""
    for part in parts:
        if cur and len(cur) + len(part) > limit:
            chunks.append(cur)
            cur = ""
        cur += part
    if cur:
        chunks.append(cur)
    return chunks


def _segments(english):
    """Ordered (name, text) units the model translates."""
    segs = []
    if english.get("abstract"):
        segs.append(("abstract", english["abstract"]))
    prose, blocks = _protect(english.get("description", ""))
    for n, chunk in enumerate(_chunk(prose)):
        segs.append((f"description.{n}", chunk))
    for b, blk in enumerate(blocks):
        for cmd, s0, s1 in reversed(_text_spans(blk)):     # document order
            segs.append((f"{cmd}.{b}", blk[s0:s1]))
    return segs, prose, blocks


def _unescape_paths(text):
    """A model that writes \\_ inside a file path or a \\texttt{} argument has
    not changed it; put the underscores back."""
    def fix(m):
        return m.group(0).replace("\\_", "_")
    text = re.sub(r"\{(?:pythondemos|assets)/[^}]*\}", fix, text)
    text = re.sub(r"\\texttt\{[^}]*\}", fix, text)
    return text


_SEG_RE = re.compile(r"<<<SEGMENT ([A-Za-z0-9.]+)>>>\n(.*?)(?=\n<<<SEGMENT [A-Za-z0-9.]+>>>|\n<<<END>>>|\Z)",
                     re.S)


def _parse_segments(answer):
    out = {}
    for m in _SEG_RE.finditer(answer):
        out[m.group(1)] = m.group(2).strip("\n")
    return out


def _linked_glossary(english, table, lang):
    """The German name, gender and plural of every term the entry links,
    for the request: the model otherwise guesses the gender of a \\gls it
    cannot see rendered — run 13 (2026-11-26) rejected entries on "der
    \\gls{cluster}" (n in the table), "die \\gls{mean}" (m), "das
    \\gls{loss}" (m) — and the glossary is what lets it write the article
    the structural guard then accepts."""
    keys = []
    for f in PROSE_FIELDS:
        for k in re.findall(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}", english.get(f, "")):
            if k not in keys:
                keys.append(k)
    lines = []
    for k in keys:
        r = table.get(k)
        if not r or not r.get(f"name_{lang}"):
            continue
        g = r.get("gender", "") or "adj"
        pl = r.get(f"plural_{lang}", "")
        gen = r.get("genitive_de", "")
        lines.append(f"  \\gls{{{k}}} = {r[f'name_{lang}']} ({g}" + (f", Pl. {pl}" if pl else "") + (f", Gen. {gen}" if gen else "") + ")")
    if not lines:
        return ""
    return ("\nLinked terms, as a \\gls call renders them (gender decides every article "
            "and adjective you write before the call; a case other than the nominative "
            "is written as \\glslink{{key}}{{inflected name}}):\n" + "\n".join(lines) + "\n")


def translate(key, english, row, lang, base_url, api_key, model, dry_run,
              feedback="", memory=None, use_memory=True):
    """Return {'abstract':…, 'description':…} in the target language.

    The exchange is delimited plain text, not JSON: the payload is LaTeX,
    and a model that forgets to double a backslash hands the JSON repair
    a \\gls to strip (attention lost 46 \\gls{token} calls that way on
    2026-11-25). Figures, algorithms and tables never travel; only their
    captions do, and the blocks are put back verbatim."""
    language = LANG_NAME.get(lang, lang)
    system = SYSTEM.format(language=language)
    header = USER_HEADER.format(
        key=key, language=language,
        name=row.get(f"name_{lang}", ""),
        gender=row.get("gender", "") or "(not given)",
        plural=row.get(f"plural_{lang}", "") or "(regular)",
        note=row.get("note", "") or "(none)") + _linked_glossary(english, load_term_table(lang), lang) + feedback
    segs, prose, blocks = _segments(english)
    table = load_term_table(lang)
    hashes = {name: segment_hash(text, table, lang) for name, text in segs}
    got, new = {}, {}
    if memory and use_memory and not dry_run:
        for name, text in segs:
            rec = memory.get(hashes[name])
            if rec and rec.get("de"):
                got[name] = rec["de"]
        if got:
            print(f"    {key}: {len(got)} of {len(segs)} segment(s) from the "
                  f"translation memory")
    # group the segments the memory did not supply into requests of at most
    # CALL characters and GLS_PER_CALL \gls calls, whichever limit comes first
    batches, cur, size, links = [], [], 0, 0
    for name, text in segs:
        if name in got:
            continue
        n_gls = len(re.findall(r"\\[Gg]ls(?:pl)?\{", text))
        if cur and (size + len(text) > CALL or links + n_gls > GLS_PER_CALL):
            batches.append(cur)
            cur, size, links = [], 0, 0
        cur.append((name, text))
        size += len(text)
        links += n_gls
    if cur:
        batches.append(cur)
    if not dry_run and len(batches) > 1:
        print(f"    {key}: {len(segs) - len(got)} segment(s) in {len(batches)} request(s)")
    for batch in batches:
        body = "".join(f"<<<SEGMENT {n}>>>\n{x}\n" for n, x in batch) + "<<<END>>>\n"
        user = header + body
        if dry_run:
            print("=" * 70)
            print(system)
            print("-" * 70)
            print(user)
            continue
        answer = llm_call(base_url, api_key, model, system, user,
                          "entry_translation", None, max_tokens=16000,
                          tag=f"translate:{lang}:{key}", raw=True)
        if not answer:
            return None
        parsed = _parse_segments(answer)
        for n, x in batch:
            if n not in parsed:
                print(f"    ! segment {n} missing from the answer")
                return None
            tr = parsed[n]
            tr = re.sub(r"\\\((.*?)\\\)", r"$\1$", tr, flags=re.S)
            tr = _unescape_paths(tr)
            tr = _restore_math(x, tr)
            got[n] = tr
            new[hashes[n]] = {"de": tr, "key": key, "segment": n, "model": model,
                              "date": datetime.date.today().isoformat()}
    if dry_run:
        return None
    # reassemble: prose chunks, then the blocks with translated captions
    # and alt texts (last span first, so the earlier offsets stay valid)
    desc = "".join(got[f"description.{n}"]
                   for n in range(len([s for s in segs if s[0].startswith("description.")])))
    for b, blk in enumerate(blocks):
        for cmd, s0, s1 in _text_spans(blk):
            if f"{cmd}.{b}" in got:
                blk = blk[:s0] + got[f"{cmd}.{b}"] + blk[s1:]
        ph = PLACEHOLDER % b
        if ph not in desc:
            print(f"    ! placeholder for block {b} lost in the translation")
            return None
        desc = desc.replace(ph, blk, 1)
    return {"abstract": got.get("abstract", ""), "description": desc,
            "_memory_new": new}


READER_SYSTEM = """You are a careful reviewer of German text that was machine-translated from English.
The text is LaTeX source: \\gls{key} and \\glspl{key} render the German name of a term in the NOMINATIVE
(singular / plural), \\glslink{key}{text} renders the given text as that term's link, $...$ is mathematics,
\\citep{...} and \\citealp{...} are citations. You see the German source, the English source it was
translated from, and the German name, gender and plural of every linked term.

Find ONLY the following defects, and only where you are sure:
- a wrong article, adjective ending or noun case around a linked term or any other noun (case, number, gender agreement);
- a German noun compound built with a hyphen on a linked term where German word order needs a genitive;
- an English word or phrase left standing in the German prose (not inside \\texttt, not a proper name, not a term whose German name is itself the loanword);
- a misspelled German word;
- a number, symbol or citation that differs from the English;
- a sentence or clause of the English that the German does not carry, or German that the English does not say.

Not defects, never report: a citation pinpoint written in German (Abschn., Kap., Satz, Gl., Abb. for Sect., Ch.,
Thm., Eq., Fig.) -- that is correct; a word choice you would make differently; a sentence you find long. The
article belongs OUTSIDE a \\glslink, never inside its braces.

For each defect give `quote`, an EXACT substring of the German source, at most twelve words, containing the whole
word or phrase to change (never cut a \\gls{...} or $...$ in half), and `replacement`, the corrected substring. The
replacement must keep every \\gls, \\glslink, \\glsgen, \\glsdatpl, \\cite..., $...$ and macro exactly, with one
exception: a \\gls{key} may become \\glsgen{key} and a \\glspl{key} may become \\glsdatpl{key} when the sentence
needs the genitive singular or the dative plural, and either may go back to \\gls{key} or \\glspl{key} when the
case is wrong. \\glsgen and \\glsdatpl are commands of this edition: they print the genitive and the dative
plural from the entry's own fields, so never write the inflected form into the text yourself, and never report
them as unknown macros. Never rewrite for style, never change
terminology, never translate a citation, never touch mathematics. If nothing is wrong, return an empty list."""

READER_SCHEMA = {
    "type": "object",
    "properties": {
        "findings": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "kind": {"type": "string",
                             "enum": ["article", "case", "adjective", "compound", "english",
                                      "spelling", "number", "omission"]},
                    "quote": {"type": "string"},
                    "replacement": {"type": "string"},
                    "note": {"type": "string"},
                },
                "required": ["kind", "quote", "replacement", "note"],
                "additionalProperties": False,
            },
        },
    },
    "required": ["findings"],
    "additionalProperties": False,
}

READER_APPLIES = ("article", "case", "adjective", "compound", "english", "spelling")
_READER_DETS = {"der", "die", "das", "den", "dem", "des", "ein", "eine", "einen", "einem", "einer", "eines",
                "kein", "keine", "keinen", "keinem", "keiner", "keines", "dieser", "diese", "dieses", "diesen",
                "diesem", "jeder", "jede", "jedes", "jeden", "jedem", "zum", "zur", "vom", "im", "am", "beim",
                "ins", "ans"}


def _small_edit(quote, repl, table, lang):
    """True when the correction changes endings and articles only.

    The first trial of the reader (featlearn, 2026-12-03) applied a
    correction that swapped the TERM -- "quadratischen Verlust" to
    "quadratischen Verlustfunktion" -- which the prompt forbids and the
    guard cannot see, since the link key stayed. So a correction is applied
    only when it has the same number of words as its quote and every word
    it changes is a determiner or keeps the first three letters of the
    original; a \\gls{k} may become \\glslink{k}{...} and back, with the
    same key. Anything larger is reported and left to the author."""
    def toks(t):
        return re.sub(r"\\glslink\{([\w-]+)\}\{([^{}]*)\}", r"\\gls{\1}~\2", t).split()
    a, b = toks(quote), toks(repl)
    if len(a) != len(b):
        return False
    for x, y in zip(a, b):
        if x == y:
            continue
        if x.lower() in _READER_DETS and y.lower() in _READER_DETS:
            continue
        xk = re.match(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}(?:~(.*))?$", x)
        yk = re.match(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}(?:~(.*))?$", y)
        if xk or yk:
            if not (xk and yk and xk.group(1) == yk.group(1)):
                return False
            # a link text may only be re-inflected, never renamed: every word
            # of the new text keeps the first four letters of the table's
            # name (or plural) at that position
            new_text = yk.group(2)
            if new_text:
                row = table.get(xk.group(1), {})
                names = [n for n in (row.get(f"name_{lang}", ""), row.get(f"plural_{lang}", "")) if n]
                ok = False
                for n in names:
                    nw, tw = n.split(), new_text.split()
                    if len(nw) == len(tw) and all(a[:4].lower() == b[:4].lower() for a, b in zip(nw, tw)):
                        ok = True
                if not ok:
                    return False
            continue
        if x[:3].lower() != y[:3].lower():
            return False
    return True


def _noop_link(quote, repl, table, lang):
    """A correction whose ONLY change is a \\gls written out as a \\glslink
    of the term's own nominative changes nothing a reader sees; the model
    offered one for 'durch ein \\gls{linmodel}'. The same link beside a
    changed article is a real correction and passes."""
    def norm(t):
        def back(m):
            k, txt = m.group(1), m.group(2)
            row = table.get(k, {})
            if txt == row.get(f"name_{lang}", ""):
                return f"\\gls{{{k}}}"
            if txt == row.get(f"plural_{lang}", ""):
                return f"\\glspl{{{k}}}"
            return m.group(0)
        return re.sub(r"\\glslink\{([\w-]+)\}\{([^{}]*)\}", back, t)
    return norm(repl) == norm(quote)


def reader_pass(key, english, german, table, lang, base_url, api_key, model):
    """The German-reader gate: (repaired text, findings left).

    The structural guard proves the translation kept every link, formula
    and citation; it cannot read German. The routine that reads the
    published page against its English twin found 18 agreement errors on
    six pages the guard and LanguageTool had passed (issue #36, 2026-12-03),
    so the same reading now happens here, before a page is built. The model
    answers with exact substrings and their corrections; a correction is
    applied only when its quote occurs exactly once and the structural
    signature is unchanged by it, which keeps the pass from rewriting
    anything but endings, articles and a left-over English word. A number
    or omission finding is never applied, only reported -- that is for the
    English source or a retranslation."""
    out = {}
    findings = []
    glossary = _linked_glossary(english, table, lang)
    for f in PROSE_FIELDS:
        text = german.get(f, "")
        out[f] = text
        if not text.strip():
            continue
        # the model reads the PROSE: figures, algorithm boxes and tables are
        # TikZ and never translated, and the first trial reported their
        # English node text as "English left standing"
        prose, blocks = _protect(text)
        en_prose, _ = _protect(english.get(f, ""))
        for chunk in _chunk(prose):
            user = (f"Entry key: {key}. Field: {f}.\n{glossary}\n"
                    f"=== GERMAN (review this) ===\n{chunk}\n\n"
                    f"=== ENGLISH (the source) ===\n{en_prose}\n")
            v = llm_call(base_url, api_key, model, READER_SYSTEM, user, "german_reader",
                         READER_SCHEMA, tag=f"reader:{lang}:{key}")
            if not v or not isinstance(v.get("findings"), list):
                findings.append(f"reader: no parseable verdict for {f}")
                continue
            for fd in v["findings"]:
                # a JSON answer doubles the backslashes now and then
                q = fd.get("quote", "").replace("\\\\", "\\")
                r = fd.get("replacement", "").replace("\\\\", "\\")
                kind = fd.get("kind", "")
                if not q.strip() or q == r:
                    continue
                # the quote is matched across the source's line breaks
                pat = r"\s+".join(re.escape(w) for w in q.split())
                hits = list(re.finditer(pat, prose))
                if kind not in READER_APPLIES or len(hits) != 1 \
                        or not _small_edit(q, r, table, lang) or _noop_link(q, r, table, lang):
                    findings.append(f"reader/{kind}: '{q}' -> '{r}' ({fd.get('note', '')})")
                    continue
                m = hits[0]
                trial = prose[:m.start()] + r + prose[m.end():]
                if f == "description" and guard(en_prose, trial):
                    findings.append(f"reader/{kind} not applied (structure): '{q}' -> '{r}'")
                    continue
                # An edit the table-driven repairs would undo is wrong by
                # construction and is dropped whole: the reader turned "aus
                # diesen \\glslink{datapoint}{Datenpunkten} gelernte" into
                # "aus diesen \\glspl{datapoint} gelernten" (sobolevspace,
                # 2026-12-03), and the repair pass would have put the dative
                # back while the adjective stayed wrong. The cache is never
                # corrected by hand (author's rule, 2026-12-03); a wrong edit
                # is prevented here, in the script.
                if (_repair_all(trial, table, lang, en_prose) != trial
                        and _repair_all(prose, table, lang, en_prose) == prose):
                    findings.append(f"reader/{kind} not applied (table contradicts it): '{q}' -> '{r}'")
                    continue
                prose = trial
                print(f"    reader/{kind}: '{q}' -> '{r}'")
        # The captions are read too, each against its English caption: an
        # addition inside a caption ("im Vergleich zu seinem Merkmalsvektor",
        # logreg, issue #54, finding 10) is invisible to the structural guard
        # and was invisible to the reader while the figures were placeholders.
        # The alt text of a figure (\alttext, relay #101) is read the same
        # way, as its own segment against the English alt text.
        en_blocks = _protect(english.get(f, ""))[1]
        for b, blk in enumerate(blocks):
          for cmd, s0, s1 in _text_spans(blk):            # last span first
            span = (s0, s1)
            en_span = _span_by_tag(en_blocks[b], cmd) if b < len(en_blocks) else None
            what = {"caption": "caption", "alttext": "alt text"}.get(cmd, "figure text")
            if span and en_span:
                cap, en_cap = blk[span[0]:span[1]], en_blocks[b][en_span[0]:en_span[1]]
                user = (f"Entry key: {key}. Field: {f}, figure {what} {b + 1}.\n{glossary}\n"
                        f"=== GERMAN (review this) ===\n{cap}\n\n"
                        f"=== ENGLISH (the source) ===\n{en_cap}\n")
                v = llm_call(base_url, api_key, model, READER_SYSTEM, user, "german_reader",
                             READER_SCHEMA, tag=f"reader:{lang}:{key}:{cmd}{b + 1}")
                if v and isinstance(v.get("findings"), list):
                    for fd in v["findings"]:
                        q = fd.get("quote", "").replace("\\\\", "\\")
                        r = fd.get("replacement", "").replace("\\\\", "\\")
                        kind = fd.get("kind", "")
                        if not q.strip() or q == r:
                            continue
                        pat = r"\s+".join(re.escape(w) for w in q.split())
                        hits = list(re.finditer(pat, cap))
                        if kind not in READER_APPLIES or len(hits) != 1 \
                                or not _small_edit(q, r, table, lang) or _noop_link(q, r, table, lang):
                            findings.append(f"reader/{kind} ({what} {b + 1}): '{q}' -> '{r}' ({fd.get('note', '')})")
                            continue
                        m = hits[0]
                        trial = cap[:m.start()] + r + cap[m.end():]
                        if signature(trial) != signature(cap):
                            findings.append(f"reader/{kind} not applied (structure, {what} {b + 1}): '{q}' -> '{r}'")
                            continue
                        if (_repair_all(trial, table, lang) != trial
                                and _repair_all(cap, table, lang) == cap):
                            findings.append(f"reader/{kind} not applied (table contradicts it, {what} {b + 1}): '{q}' -> '{r}'")
                            continue
                        cap = trial
                        print(f"    reader/{kind} ({what} {b + 1}): '{q}' -> '{r}'")
                blk = blk[:span[0]] + cap + blk[span[1]:]
          prose = prose.replace(PLACEHOLDER % b, blk, 1)
        # the deterministic repairs have the last word: a reader edit that
        # contradicts the table ("aus diesen \\glspl{datapoint}", sobolevspace,
        # 2026-12-03) is re-inflected here
        out[f] = _repair_all(prose, table, lang, en_prose)
    return out, findings


# ------------------------------------------------------- the pipeline, by itself
#
# Every step of the translation names itself here, in the order it runs, with
# the German sentence the method page prints for it and the functions and
# flags it covers. The page /de/wie-sie-entsteht.html is BUILT from this
# list, and pipeline_gaps() refuses a repair function in _repair_all or a
# command-line flag that no step covers -- so a change to the translation
# that is not described here fails the site build and check_translation_page,
# instead of leaving the page describing last month's pipeline (author's
# rule, 2026-12-03: every change to these scripts is reflected on the page).
# {CHUNK}, {CALL} and {GLS_PER_CALL} are filled from the constants at render.

PIPELINE = [
    ("table", ["--lang"],
     "Die Begriffstabelle assets/terms_<lang>.csv liefert jeden deutschen Namen mit Genus, "
     "Plural, Genitiv und Dativ Plural; aus ihr werden die Namensfelder des Eintrags gebaut, "
     "das Modell übersetzt nur die Zusammenfassung und die Definition. Ein Name, der seine "
     "eigene Abkürzung ist (DBSCAN), wird beim ersten Vorkommen nicht in Klammern wiederholt. "
     "Ein Begriff, dessen englischer Name nach Entscheidung des Autors bleibt (Huber Loss, Soft "
     "Label), trägt in der Tabelle den Status „english“, und der Kasten zur Benennung sagt es."),
    ("protect", [],
     "Abbildungen, Algorithmus-Boxen und Tabellen werden durch Platzhalter ersetzt; nur ihre "
     "Bildunterschriften, die Alternativtexte der Abbildungen (\\alttext, die Wörter, die ein "
     "Bildschirmleser vorliest) und die mit \\figtext markierten Beschriftungen in den "
     "Abbildungen selbst (Achsenbeschriftungen, Legenden, Tabellenköpfe) gehen in den "
     "Auftrag, jede Beschriftung als eigener Abschnitt; die Blöcke kommen sonst unverändert "
     "zurück, und die deutsche Seite setzt die Abbildung mit den deutschen Wörtern."),
    ("chunk", [],
     "Die Prosa wird an Absatzgrenzen in Abschnitte von höchstens {CHUNK} Zeichen geteilt; ein "
     "Auftrag an das Modell fasst höchstens {CALL} Zeichen und {GLS_PER_CALL} Querverweise, "
     "nie wird ein Satz geteilt."),
    ("memory", ["--no-memory", "--force", "--forget"],
     "Ein Übersetzungsspeicher (translations/de/memory.json) bewahrt zu jedem englischen "
     "Abschnitt die angenommene Übersetzung, geschlüsselt nach dem Abschnitt und den Namen der "
     "darin verlinkten Begriffe. Wird ein Eintrag nach einer Änderung neu übersetzt, geht nur "
     "der geänderte Abschnitt an das Modell; jeder andere kommt Zeichen für Zeichen aus dem "
     "Speicher, sodass sich der deutsche Text nicht an anderer Stelle mitverändert. "
     "--force übersetzt jeden Abschnitt neu und überschreibt den Speicher, --no-memory liest "
     "ihn nicht, und --forget vergisst die Abschnitte, deren deutscher Text eine angegebene "
     "Zeichenfolge enthält, und übersetzt genau diese neu (so wird ein einzelner verunglückter "
     "Absatz berichtigt, ohne die Datei von Hand zu ändern)."),
    ("translate", ["--model", "--retry-model", "--base-url", "--api-key", "--dry-run"],
     "Ein Sprachmodell übersetzt jeden Auftrag; jeder Auftrag nennt alle verlinkten Begriffe mit "
     "Genus, Plural und Genitiv. Nach einer Ablehnung bekommt ein zweiter Versuch die Befunde als "
     "Auflage, wahlweise auf einem stärkeren Modell."),
    ("takebacks", ["_restore_math", "_repair_gls", "_rewrap_gls", "_rewrap_numbers",
                   "_trim_index", "_unescape_paths", "_fix_bogus_gls"],
     "Acht regelmäßige Fehler des Modells werden automatisch rückgängig gemacht, je mit "
     "Beispiel: ein Dezimalkomma in einer Formel ($0,85$ für $0.85$), ein übersetzter oder "
     "gebeugter Schlüssel (\\gls{Datensatzes} für \\gls{dataset}), ein verlorener Querverweis "
     "(„Schicht“ für \\gls{layer}), ein hinzugefügter (\\gls{cluster}, wo das Englische keinen "
     "hat), eine Zahl ohne Dollarzeichen (2024 für $2024$), ein zweiter \\index-Eintrag, ein "
     "als \\_ geschriebener Unterstrich in einem Dateipfad, ein aus zwei bekannten Befehlen "
     "zusammengezogener Befehl (\\glspllink für \\glslink)."),
    ("repair:escapes", ["_fix_stray_escapes"],
     "Schreibt das Modell einen Zeichen-Escape statt des Buchstabens („enth\\u00e4lt“ "
     "für „enthält“), so bleibt nach dem Entschlüsseln ein Nullbyte mit den beiden "
     "Hexziffern stehen. Diese Form wird in das Zeichen zurückverwandelt, denn sie ist "
     "ein Übertragungsfehler und kein falsches Wort."),
    ("repair:accents", ["_fix_tex_accents"],
     "Einen Umlaut, den das Modell als TeX-Befehl statt als Buchstaben schreibt "
     "(„betr\\\"{a}gt der gr\\\"{o}{\\ss}te“), ersetzt ein eigener Schritt durch den "
     "Buchstaben. Die Strukturprüfung sieht das nicht, denn \\\" und \\ss sind keine "
     "Makros des Buches, und der Buchsatz stimmt ohnehin; der Seitenbau aber bricht daran, "
     "weil die Klammer des Umlauts einen Verweistext vorzeitig schließt "
     "(„\\glslink{connected}{zusammenh\\\"{a}ngenden}“ ließ \\glslink unübersetzt und "
     "die ganze deutsche Seite entfiel)."),
    ("repair:seealso", ["_fix_seealso_links"],
     "Der Block „Siehe auch“ besteht nur aus Querverweisen und wird aus dem englischen Block "
     "übernommen, sobald das Modell einen Verweis als bloßes Wort zurückgibt („Eigenwert“ für "
     "\\gls{eigenvalue}); sonst verlinkt die Zeile der Querverweise am Seitenanfang einen "
     "Begriff weniger."),
    ("repair:plural", ["_restore_plural"],
     "Ein Plural des Englischen, den das Modell als Singular zurückgibt („Der Modellparameter "
     "werden gelernt“ für „The \\glspl{modelparam} are learned“), wird wieder \\glspl, und ein "
     "„Der“ oder „Das“ davor „Die“: alle überzähligen Singulare, wenn das Englische gar keinen "
     "Singular des Begriffs hat, sonst nur die, denen ein Pluralverb folgt oder ein "
     "Mengenwort vorangeht; wo die Wahl ein Raten wäre, bleibt der Text, und die "
     "Strukturprüfung meldet den verlorenen Plural."),
    ("repair:article", ["_fix_article_gender"],
     "Ein Artikel gegen das Genus der Tabelle wird berichtigt, wo seine Form den Fall festlegt "
     "(„einen“ ist Akkusativ Maskulinum und sonst nichts; „der“ und „die“ vor einem Neutrum "
     "sind keine Form des Neutrums, „und der Subgradientenverfahren“ wird „das“, außer nach "
     "einem Substantiv, wo „der“ ein Genitiv Plural sein kann); eine regierende Präposition "
     "entscheidet stattdessen („über der Margin“ mit maskulinem Margin wird „über den“, nach "
     "einer Dativpräposition „dem“), ein Komma davor zeigt ein Relativpronomen, ein Bindestrich oder "
     "angeklebter Buchstabe danach ein Kompositum, ein großgeschriebener Satzanfang den Nominativ."),
    ("repair:relpron", ["_fix_relative_pronoun"],
     "Ein Relativpronomen gegen das Genus des Begriffs unmittelbar vor dem Komma („die "
     "Feinabstimmung, das einen kleinen Datensatz verwendet“) wird berichtigt, wenn der Begriff "
     "direkt nach seinem eigenen Artikel steht und die Form in keinem Fall zu dem Genus passt; "
     "„der“ nach einem Femininum kann Dativ sein und bleibt."),
    ("repair:compound", ["_fix_compounds"],
     "Ein Bindestrich-Kompositum auf einem mehrwortigen Begriff („\\gls{ml}-Methode“) wird zu "
     "Kopfnomen plus Genitiv des Begriffs („Methode des maschinellen Lernens“)."),
    ("repair:echo", ["_fold_echo", "_fold_distant_echo"],
     "Ein verlinkter Begriff, den das deutsche Kompositum schon enthält und den das Modell in "
     "eine Klammer oder hinter „als“ gestellt hat („der EM (als iterativer Algorithmus)“, „den "
     "Funktionswert (Funktion)“), wird dem Wort zugeschlagen, das ihn enthält: „der "
     "EM-Algorithmus“, „den Funktionswert“; der Schlüssel bleibt als unsichtbarer Verweis "
     "\\glslink{algorithm}{} erhalten, Text hinter dem Begriff in der Klammer bleibt im Satz; "
     "steht die Klammer am Ende des Satzteils statt neben dem Kompositum („der EM-Algorithmus ist "
     "der Weg, der diesen Schritt umgeht (Algorithmus)“), wird sie ebenso dem Kompositum "
     "desselben Satzes zugeschlagen."),
    ("repair:adjkeys", ["_inflect_adjective_keys"],
     "Ein Adjektiv, das selbst ein verlinkter Begriff ist, erhält zwischen Artikel und "
     "verlinktem Substantiv seine Endung und das Substantiv seinen Fall: „eines "
     "zusammenhängenden Graphen“ für „eines \\gls{connected} \\gls{graph}“, das „eines "
     "zusammenhängend Graph“ setzte; ein mehrwortiges Adjektiv ohne Artikel vor einem "
     "verlinkten Plural erhält die starke Endung -e, nach einer Dativpräposition -en, nach "
     "einem Substantiv den Genitiv -er, und beim ersten Vorkommen seine Abkürzung "
     "(„unabhängig und identisch verteilte (u.i.v.) Zufallsvariablen“ für „\\gls{iid} "
     "\\glspl{rv}“, das „verteilt (u.i.v.) Zufallsvariablen“ setzte); ein solcher Verweis, den "
     "das Modell nach einem Substantiv schon schwach gebeugt hat („Realisierungen unabhängig und "
     "identisch verteilten Zufallsvariablen“), wird zum Genitiv „verteilter“."),
    ("repair:cases", ["_inflect_cases", "_inflect_nested_phrase"],
     "Genitiv und Dativ Plural, die ein \\gls nicht setzen kann, werden als \\glsgen und "
     "\\glsdatpl gesetzt, deren Form aus den Feldern user1 und user2 des Eintrags kommt; nur "
     "ein angeklebtes Präfix („Wetter-\\gls{dataset}“) braucht weiterhin ein \\glslink mit "
     "ausgeschriebener Form. Ein Zahlwort trägt keinen Fall, ein Quantor nach die/der ist "
     "nicht Dativ, dieses/jedes ist Genitiv nur vor einem Maskulinum, ein Adverb zwischen "
     "Präposition und Adjektiv („aus bereits vorhandenen“) unterbricht die Phrase nicht, und "
     "ein Artikel vor der Präposition („die mit $2/m$ skalierten“) macht sie zum Attribut, "
     "dessen Fall der Artikel bestimmt; eine Formel zwischen Präposition und Begriff zählt als "
     "ein Wort, wie viele Leerzeichen sie auch enthält („von $K - 1$ Halbräumen“). Steht "
     "zwischen einem Dativartikel oder einer Dativpräposition und dem Plural ein Partizip mit "
     "eigenem Objekt („auf den für das Training verwendeten Datenpunkten“, „bei mehreren an "
     "einer Wetterstation aufgezeichneten Datenpunkten“), setzt ein eigener Schritt den Dativ "
     "über die Phrase hinweg, auch wenn die Phrase einen eigenen Artikel, eine Formel oder "
     "einen Genitiv trägt („mit den aus den $365$ Tagen des Jahres 2023 gelernten "
     "Modellparametern“). Hat das Modell statt des Begriffs ein Kompositum auf ihm als "
     "Verweistext geschrieben („den gelabelten Testmerkmale“), erhält dessen Kopf den Dativ "
     "Plural der Tabelle und der Vorsatz bleibt („Testmerkmalen“)."),
    ("repair:casecmd", ["_case_commands"],
     "Die Fallbefehle selbst: ein \\glslink, dessen Text genau der Genitiv oder der Dativ "
     "Plural der Tabelle ist, wird zu \\glsgen oder \\glsdatpl, damit die Form im Eintrag "
     "nachgeschlagen und nicht im Text buchstabiert wird; danach prüft derselbe Schritt, was "
     "die Befehle überhaupt erst prüfbar machen: ein Genitiv unmittelbar nach einer "
     "unterordnenden Konjunktion ist das Subjekt des Nebensatzes und wird wieder \\gls "
     "(„während \\gls{boosting} sie nacheinander trainiert“, Korrekturlesen des Autors, "
     "2026-12-21). Nebenordnende Konjunktionen stehen bewusst nicht in dieser Liste, da "
     "„des Hypothesenraums oder Modells“ den Genitiv des ersten Glieds fortführt."),
    ("repair:bareplural", ["_inflect_bare_plural"],
     "Ein Adjektiv in der starken Endung -en vor einem Plural ohne Artikel ist Dativ "
     "(„auf ungelabelten Datenpunkten“); nach die/der plus Quantor oder Zahlwort („die vier“) "
     "geht ein Dativ Plural zurück in den Plural, ebenso nach einem bloßen Zahlwort ohne "
     "Präposition davor („bilden drei Cluster“, „Zwei Datenpunkte“ am Satzanfang, „(a) Vier "
     "Datenpunkte“ nach der Panel-Marke einer Bildunterschrift, „Die drei Datenpunkte“ mit "
     "großem Artikel, „durch alle drei Datenpunkte“ nach einer Akkusativpräposition oder "
     "nach alle/beide/sämtliche, auch wenn der Verweis einen Bindestrich-Vorsatz trägt, „für die "
     "beiden Temperatur-Merkmale“); nach einer Wechselpräposition entscheidet das regierende "
     "Wort: nach Reduktion, Abbildung, Projektion, Einschränkung, Erweiterung, Einbettung, "
     "Zerlegung, Aufteilung, Transformation und ihren Partizipien steht der Akkusativ "
     "(„Reduktion auf zwei Merkmale“, nicht „Merkmalen“), sonst bleibt der Dativ; vor einem "
     "Partizip, das den Dativ regiert, wird ein Plural ohne Artikel Dativ („verschiedenen "
     "Clustern zugeordnet“)."),
    ("repair:prepplural", ["_inflect_prepositional_plural"],
     "Fehlt der Artikel ganz, entscheidet die Präposition. Nach einer Präposition, die "
     "immer den Dativ regiert, steht der Plural im Dativ, auch hinter einem Vergleich "
     "(„bei weniger als $d + 1$ Datenpunkten“, „bei mehr als zwei Merkmalen“) und als "
     "zweites Glied einer Aufzählung („von Verlustfunktionen und Regularisierungstermen“). "
     "Dieser Schritt läuft nach dem vorigen, der einen Dativ Plural hinter einem bloßen "
     "Zahlwort zurücknimmt und ihn sonst wieder entfernen würde. Die Wechselpräpositionen "
     "bleiben ausgenommen, weil dort erst das regierende Substantiv den Fall entscheidet. "
     "Trägt der Verweis einen angeklebten Bindestrich-Vorsatz („von "
     "Nicht-Konzept-\\glspl{datapoint}“), so ist er der Kopf des Kompositums und erhält den "
     "Dativ, der Vorsatz bleibt stehen."),
    ("repair:weaknumeral", ["_inflect_weak_numeral"],
     "Das Zahlwort „ein“ zwischen einem Artikel und einem verlinkten Substantiv ist ein "
     "Adjektiv und wird schwach gebeugt: nach einer Präposition, die immer den Dativ regiert, "
     "lautet die Endung in jedem Genus und Numerus -en („folgt allein aus dieser einen "
     "Wahrscheinlichkeit“). Steht vor der Präposition ein Komma, so ist der Artikel ein "
     "Relativpronomen und das Zahlwort beginnt eine eigene Phrase im Nominativ („die "
     "Genauigkeit, mit der ein linearer Klassifikator vorhersagt“), und der Text bleibt."),
    ("repair:numberslips", ["_fix_number_and_case_slips"],
     "Die zusammengezogenen Dative „vom“, „zum“, „im“, „am“ und „beim“ enthalten den "
     "Artikel „dem“ und stehen daher immer im Singular: ein Plural dahinter wird zum "
     "Singular („die vom Mittelwert gestartete Iteration“). Folgt der Artikel eines "
     "Genitivverweises unmittelbar auf ein Relativpronomen, so ist die Phrase das Objekt "
     "des Relativsatzes und kein Attribut, und der Genitiv entfällt („die Hypothese, die "
     "dieses Risiko erreicht“). Der Umkehrfall, „jedes“ als Genitivattribut, lässt sich "
     "nicht regelhaft erkennen und bleibt dem Modell überlassen."),
    ("repair:dativeverb", ["_inflect_dative_verb_object"],
     "Fehlt der Artikel und regiert ein Verb den Dativ, entscheidet das Verb: in einem "
     "Relativsatz, dessen Pronomen das Subjekt ist, steht der bloße Plural vor „zugrunde "
     "liegen“, „entsprechen“ oder „widersprechen“ im Dativ („Architekturen, die modernen "
     "großen Sprachmodellen zugrunde liegen“, nicht „große Sprachmodelle“), und ein bloßes "
     "Adjektiv davor erhält -en."),
    ("repair:genart", ["_fix_genitive_article"],
     "Ein Akkusativartikel vor einem Verweis, der schon den Genitiv der Tabelle trägt („von der "
     "Größe den Margins“), wird Genitiv („des Margins“); nach einer Akkusativpräposition geht "
     "stattdessen der Verweis in den Nominativ zurück („für den Margin“)."),
    ("repair:adjectives", ["_inflect_adjectives"],
     "Ein Name, der mit Adjektiven beginnt, erhält nach dem Artikel die schwache oder gemischte "
     "Endung („das tiefe Netz“, „beide linearen Abbildungen“, „die beiden linearen Abbildungen“), auch wenn das Adjektiv "
     "großgeschrieben ist und auf -sch, -isch, -lich oder -al endet („das Gaußsche "
     "Mischmodell“, „der Künstlichen Intelligenz“); nach einem Possessivartikel gilt die "
     "gemischte Deklination („seine euklidischen Abstände“, „seine empirische Verteilung“); nach "
     "alle/beide die schwache („alle linearen Abbildungen“), nach den unbestimmten Quantoren "
     "viele/einige/mehrere/wenige die starke („viele gelabelte Datenpunkte“); nach einem "
     "„die“, „der“ oder „das“ hinter einem Komma, einem Relativpronomen, steht der Name als "
     "Prädikat oder Objekt ohne eigenen Artikel und erhält die starke Endung („Merkmale, die "
     "Gaußsche Zufallsvariablen sind“, nicht „Gaußschen“), auch nachträglich für einen schon "
     "gebeugten Verweis. Dasselbe gilt für „welche“ und „solche“, die wie „diese“ gebeugt "
     "werden („welche künstlichen Neuronen“), und für „beide“ als Subjekt vor einer Kopula, "
     "dem der Name als Prädikat ohne Artikel folgt („in dem beide lineare Abbildungen sind“, "
     "nicht „linearen“), auch nachträglich."),
    ("repair:glued", ["_fold_glued_call", "_strip_glued"],
     "Eine Endung, die das Modell an einen Verweis geklebt hat, wird in die Form der Tabelle "
     "überführt: „\\glspl{vector}n“ (gesetzt „Vektorenn“) wird zum Dativ Plural, ein "
     "angeklebtes -s am Singular zum Genitiv, eine Endung ohne Tabellenform entfällt; hinter "
     "einem \\glslink wird sie entfernt."),
    ("repair:femgen", ["_undo_feminine_genitive"],
     "Ein Genitiv-s an einem femininen Namen („des Datensatzgrößes“) ist keine deutsche Form: "
     "der Verweis geht zurück in den Nominativ und der Artikel wird feminin („der "
     "Datensatzgröße“)."),
    ("repair:initialgen", ["_undo_initial_genitive"],
     "Jedes/dieses vor einem Neutrum ist am Satzanfang, nach einer Präposition mit Akkusativ und "
     "nach einem Verb, einer Konjunktion oder einem Komma kein Genitiv: „Jedes Ereignis“, „für "
     "jedes Token“, „und jedes Array enthält“ statt „Jedes Ereignisses“, „für jedes Tokens“, „und "
     "jedes Arrays enthält“; nur nach einem großgeschriebenen Kopfnomen („die Skalierung jedes "
     "Merkmals“) oder einer Genitivpräposition bleibt der Genitiv."),
    ("repair:glue", ["_glue_compounds"],
     "Acht Komposita auf einem einwortigen Begriff werden ein deutsches Wort: ein deutscher "
     "Vorsatz aus einer festen Liste („Einheits-\\gls{matrix}“ zu „Einheitsmatrix“; „Gram-Matrix“ "
     "behält den Bindestrich), ein Kopfnomen nach -ung, -heit, -keit, -schaft, -ion oder -tät "
     "oder nach einem der Wörter Gradientenabstieg und Training mit Fugen-s "
     "(„Bildsegmentierungsmethode“, „Gradientenabstiegsschritt“, „Trainingsverfahren“), "
     "eine als Attribut gebrauchte Eigenschaft "
     "(„\\gls{Lipschitz}-stetig“ zu „Lipschitz-stetig“ statt „Lipschitz-Stetigkeit-stetig“), "
     "ein Bindestrich-Kompositum, dessen erstes Glied gebeugt ist („Labels-Werts“ zu "
     "„Label-Werts“, „Clusters-Index“ zu „Cluster-Index“, „Labels-Vektors“ zu „Label-Vektors“, "
     "„Ensembles-Verfahrens“ zu „Ensemble-Verfahrens“, denn nur der Kopf wird gebeugt, und "
     "der Kasusschritt lässt einen Verweis vor einem Bindestrich-Kopf von vornherein ungebeugt), "
     "ein Vorsatz, den das Modell ohne Bindestrich an den Verweis geklebt hat "
     "(„Normalen\\gls{vector}“ gesetzt „NormalenVektor“, jetzt „Normalenvektor“), derselbe "
     "Vorsatz als eigener Verweis („\\glslink{weight}{Gewichts}\\gls{vector}“ gesetzt "
     "„GewichtsVektor“, jetzt „Gewichtsvektor“ mit beiden Verweisen), und ein Femininum auf -e, "
     "dessen Plural ein -n anhängt, mit diesem -n als Fugenelement („\\gls{hypothesis}-Abbildung“ "
     "zu „Hypothesenabbildung“), nach einer festen Liste solcher Namen, denn „Ausgabe-Text“ ist "
     "„Ausgabetext“ und „Vektor-Raum“ bleibt, und dasselbe Femininum als erstes Glied eines "
     "Bindestrich-Kompositums, das den Bindestrich behält („\\gls{sample}-\\gls{covmtx}“ gesetzt "
     "„Stichprobe-Kovarianzmatrix“, jetzt „Stichproben-Kovarianzmatrix“ wie der Name des "
     "Eintrags); ein gebeugtes erstes Glied, das zugleich die "
     "Fugenform ist („Trainings-Datenpunkt“), bleibt ebenfalls."),
    ("repair:renamed", ["_reset_renamed_links"],
     "Ein \\glslink, der noch einen von der Tabelle zurückgezogenen Namen trägt („hochdimensionalen "
     "Regime“ nach der Umbenennung in „hochdimensionaler Fall“), geht zurück in den einfachen "
     "Verweis, den die Artikel- und Fallregeln dann neu beugen („im hochdimensionalen Fall“); die "
     "zurückgezogenen Namen stehen in einer Liste im Skript, die bei jeder Umbenennung wächst."),
    ("repair:acronym", ["_reset_acronym_links"],
     "Ein Begriff, dessen deutscher Name ein Akronym in Großbuchstaben ist (LIME, DBSCAN, "
     "SHAP), hat keine gebeugten Formen: ein \\glslink mit einem älteren Namen der "
     "Tabellenzeile geht zurück in den einfachen Verweis, der den aktuellen Namen setzt; "
     "„ML-System“ und „Lasso“ werden weiter gebeugt."),
    ("repair:retired", ["_fix_retired_keys"],
     "Wird ein Eintrag in einen anderen überführt, trägt der Zwischenspeicher weiter den "
     "alten Schlüssel; da ihn kein Eintrag mehr definiert, druckt die deutsche Seite den "
     "Schlüssel selbst („Return, statevaluefunction,“ in der Siehe-auch-Zeile von "
     "/de/terms/policy.html, als der Eintrag „Zustandswertfunktion“ in „Wertfunktion“ "
     "aufging). Ein eigener Schritt schreibt ihn auf den neuen Schlüssel um. Die englische "
     "Seite meldet so etwas laut, weil ein unbekanntes \\gls den Buchsatz abbricht; die "
     "deutsche schweigt, und darum braucht sie diese Regel."),
    ("repair:linkgen", ["_fix_link_genitive"],
     "Ein \\glslink nach einem Genitivartikel, dessen Text den Nominativ trägt, erhält den "
     "Genitiv der Tabelle („eines weichen Clustering“ wird „eines weichen Clusterings“). Der "
     "Fallschritt kann das nicht, weil er einen \\gls-Aufruf in ein \\glslink umschreibt und "
     "einen vorhandenen Linktext bewusst unangetastet lässt. Folgt dem Aufruf ein Bindestrich "
     "oder ein angeklebter Aufruf, bleibt er stehen: dann ist er das Vorderglied einer "
     "Zusammensetzung und der Genitiv gehört dem Kopf („des Label-Vektors“, nicht „des "
     "Labels-Vektors“)."),
    ("repair:adverbadj", ["_fix_adverb_adjective_case"],
     "Ein großgeschriebenes Adjektiv zwischen einem Adverb und einem verlinkten Substantiv "
     "wird kleingeschrieben („ein grob Fehlgemessenes Label“ wird „ein grob fehlgemessenes "
     "Label“). Das Adverb davor unterscheidet das Adjektiv von einem Substantiv, das an "
     "derselben Stelle großgeschrieben bliebe."),
    ("repair:calques", ["_fix_calques"],
     "Die Lehnübersetzung „Verlust auf einem Datenpunkt“ wird zu „für einen Datenpunkt“, auch "
     "ohne Artikel („der erwartete Verlust auf Datenpunkte“ wird „für Datenpunkte“); nur nach "
     "einem Wort der Verlust-Familie, denn sonst bestimmt das regierende Verb den Fall, und "
     "dieses Buch kennt beide Richtungen („abbilden auf“ und „anwenden auf“ mit dem Akkusativ, "
     "„sich verhalten auf“ mit dem Dativ). Weiter wird "
     "„lineare Methode der kleinsten Quadrate“, die das Modell für das englische „linear least "
     "squares“ bildet, zu „lineare Ausgleichsrechnung“, dem Namen der deutschen Numerik-Lehrbücher."),
    ("repair:projmatrix", ["_fix_projection_matrix"],
     "„Die orthogonale Matrix der Projektion“, die das Modell für „the orthogonal projection "
     "matrix“ bildet, nennt eine orthogonale Matrix, was eine Projektion vom Rang d' nicht ist; "
     "das Adjektiv wandert zur Projektion: „die Matrix der orthogonalen Projektion“."),
    ("repair:spelling", ["_fix_spellings"],
     "Das Adjektiv zu einem Namen schreibt das Modell mit Bindestrich („der Gauß-sche Kernel“), "
     "der Duden ohne („Gaußsche“, mit jeder Endung); und „anhand der“ nach einem Komma vor einem "
     "Artikel ist ein Relativanschluss im Genitiv („die Metrik, anhand derer die Segmentierung "
     "bewertet wird“), während „anhand der Kurve“ eine Präpositionalphrase ist und bleibt; "
     "zwei zusammengelaufene Wörter, „derecht zwischen $0$ und $1$“ für „which lies strictly "
     "between“, werden „der echt“, und „Faktorenanalye“, das dem Modell auch beim zweiten "
     "Übersetzen unterläuft, „Faktorenanalyse“. Ein englischer Fachausdruck, den das Modell "
     "stehen lässt, obwohl er kein Begriff der Tabelle ist und also keine Namensentscheidung "
     "hinter sich hat, wird übersetzt, wenn das Englische ihn nennt: „Decision Stumps“ wird "
     "„Entscheidungsstümpfe“, nach einem Dativwort „Entscheidungsstümpfen“, wie es derselbe "
     "Eintrag mit „beim ersten Stumpf“ ohnehin schon schreibt. Nennt das Englische zwei "
     "Synonyme, für die das Deutsche nur ein Wort hat („protected attribute, protected "
     "characteristic“), so nennt die Synonymzeile dieses eine Wort („Synonyme: geschütztes "
     "Merkmal“); das Modell füllte die zweite Stelle sonst mit einer Abwandlung des "
     "Eintragsnamens („sensitives Merkmal“), auch nach einer erzwungenen Neuübersetzung."),
    ("repair:echo-adjective", ["_drop_echoed_adjective"],
     "Ein Adjektiv, das der Name des Begriffs schon trägt und das das Modell davor noch einmal "
     "schreibt („die partiellen partiellen Ableitungen“ für „the partial derivatives“), fällt "
     "weg, sobald sein Stamm mit dem ersten Wort des Namens übereinstimmt."),
    ("repair:display-period", ["_fix_display_period"],
     "Schließt eine abgesetzte Formel im Englischen den Satz mit \\text{.} und setzt das Deutsche "
     "den Satz danach mit seinem Verb fort („... + b \\text{.} schreiben.“), wird der Punkt in der "
     "Formel getilgt; die Strukturprüfung blendet das Argument von \\text{} aus, die Signatur "
     "bleibt gleich."),
    ("repair:figure-abbrev", ["_fix_figure_abbrev"],
     "Ein englisches Verweiswort vor einem \\ref, das das Modell stehen ließ („aus Fig.~1“ in "
     "einer deutschen Bildunterschrift), wird zu „Abb.“, „Tabelle“, „Algorithmus“ bzw. „Gl.“; "
     "der \\ref-Befehl selbst bleibt unverändert."),
    ("repair:ellipsis", ["_fix_ellipsis_compound"],
     "Die englische Ellipse „X and Y of Z“, die das Modell als Bindestrich-Ellipse über einen "
     "Genitiv setzt („Anwendungen des maschinellen Lernens und -Methoden“), wird aufgelöst zu "
     "„Anwendungen und Methoden des maschinellen Lernens“."),
    ("repair:minimum", ["_fix_minimum_adjective"],
     "Das Substantiv „Minimum“ vor einem Nomen, wo das Adjektiv gemeint ist („Vorhersagen mit "
     "Minimum Verlust“), wird „mit minimalem Verlust“, mit der Endung nach Präposition und dem "
     "Genus der Tabelle."),
    ("repair:ordinals", ["_fix_ordinals"],
     "Der Ordnungspunkt, den das Modell fallen lässt, kommt aus dem Englischen zurück: „every "
     "$18$th day“ und „$20$ January“ werden „jeden $18$. Tag“ und „$20$. Januar“, und nur Zahlen, "
     "die im Englischen Ordnungszahl oder Tagesdatum sind, erhalten den Punkt („der $20$ "
     "Partitionen“ bleibt)."),
    ("guard", ["--check"],
     "Die Strukturprüfung vergleicht die Signatur mit der englischen: dieselben "
     "Querverweis-, Zitier- und Label-Schlüssel in derselben Zahl, dieselben Formeln, Makros, "
     "Umgebungen und Datendateien, ebenso viele Registereinträge; ein \\gls-Befehl, den das "
     "Paket glossaries nicht kennt, ist ein Befund, und ebenso ein Plural des Englischen "
     "(\\glspl), der als Singular (\\gls) zurückkam und den die Pluralreparatur nicht "
     "zuordnen konnte; auch eine Synonymzeile mit mehr Einträgen als die englische ist ein "
     "Befund, denn ein Synonym, das der englische Eintrag nicht nennt, hat das Modell "
     "hinzugefügt."),
    ("articles", [],
     "Ein Artikel, der dem Genus der Tabelle widerspricht und nicht berichtigt werden konnte, "
     "ist ein Befund."),
    ("grammar", ["--grammar"],
     "Wahlweise liest LanguageTool die gesetzte Prosa; es findet die Artikelfehler, aber nicht "
     "die Kongruenzfehler der Leseprüfung."),
    ("reader", ["--reader", "--reader-model"],
     "Die Leseprüfung: ein Modell liest die deutsche Prosa neben der englischen und meldet "
     "genaue Textstellen mit Korrektur; übernommen wird nur, was einmal vorkommt, allein Artikel "
     "und Endungen ändert, die Struktur unverändert lässt und was die Reparaturen aus der "
     "Tabelle nicht sofort rückgängig machen würden. Jede Bildunterschrift wird gesondert "
     "neben ihrer englischen gelesen, da ein Zusatz in einer Bildunterschrift („im Vergleich zu "
     "seinem Merkmalsvektor“, wo das Englische nur „as a function of the hypothesis value“ sagt) "
     "weder der Strukturprüfung noch der Prosalesung auffällt."),
    ("rebuild", ["--rebuild-model"],
     "Ein Lauf über alle Einträge, deren Datei im Kopf ein anderes Modell nennt als das "
     "aktuelle, übersetzt sie neu: die mit den abgelösten Modellen gebauten Seiten trugen die "
     "meisten Grammatikbefunde der täglichen Durchsicht."),
    ("cache", ["--key", "--all", "--everything", "--stale", "--force", "--recheck", "--compile",
               "--recompile"],
     "Die angenommene Übersetzung liegt als translations/<lang>/<key>.tex mit dem Hash der "
     "englischen Quelle und dem Modell im Kopf; ein Eintrag, dessen Quelle sich nicht geändert "
     "hat, wird nie neu übersetzt, und die Datei wird nie von Hand bearbeitet."),
    ("rerepair", ["--rerepair"],
     "Eine Reparaturregel, die nach einer Übersetzung hinzukommt, erreicht den Bestand durch "
     "einen Lauf über alle Dateien ohne Modell; verändert wird nur, was die Strukturprüfung "
     "danach besteht oder was danach keinen Befund trägt, den es nicht schon vorher trug. Derselbe Lauf erneuert die Namensfelder jedes Eintrags aus der Tabelle, "
     "sodass ein geänderter Name ohne Übersetzung die Seite erreicht."),
]


def _repair_run_order():
    """The repairs in the order _repair_all applies them, read from it."""
    src = open(__file__, encoding="utf-8").read()
    body = src[src.index("def _repair_all("):]
    body = body[:body.index("\n    return text")]
    return re.findall(r"= (_[a-z_]+)\(text", body)


def pipeline_in_run_order(steps=None):
    """PIPELINE with the repair steps in the order the code runs them.

    The page says the steps run in the order it lists, so the order has to
    come from the code rather than from the manifest's own order, the way
    its numbers already come from the artefacts. Only the steps that name a
    repair of _repair_all are reordered, and they are placed back into the
    positions those steps already occupy, so the page's narrative -- table,
    protect, chunk, translate, the repairs, guard, reader -- is untouched.

    Added 2026-12-16, after a reordering inside _repair_all left the page
    stating the reverse of what runs: _inflect_bare_plural has to run before
    _inflect_prepositional_plural, since it sends a dative plural behind a
    bare numeral back to \glspl and would otherwise undo it (companion
    issues #61 and #63). Coverage alone cannot see a swap, and most of the
    repair steps were out of order by then.
    """
    steps = list(PIPELINE if steps is None else steps)
    order = {fn: i for i, fn in enumerate(_repair_run_order())}
    slots = [i for i, s in enumerate(steps) if any(x in order for x in s[1])]
    movable = [steps[i] for i in slots]
    movable.sort(key=lambda s: min(order[x] for x in s[1] if x in order))
    for i, step in zip(slots, movable):
        steps[i] = step
    return steps


def pipeline_manifest():
    """[(id, covers, German text with the constants filled in)], the repair
    steps in the order _repair_all applies them."""
    # explicit replacement, not str.format: the texts carry \gls{...} braces
    def fill(t):
        for k, v in (("CHUNK", CHUNK), ("CALL", CALL), ("GLS_PER_CALL", GLS_PER_CALL)):
            t = t.replace("{" + k + "}", str(v))
        return t
    return [(i, c, fill(t)) for i, c, t in pipeline_in_run_order()]


# A worked pair per step: the "before", what the step's own repairs
# make of it, and the English the step reads where it needs one. The
# checker runs the step on the before and compares, so a sentence that
# stops describing what the code does fails here rather than at the
# next audit (author's request, 2026-12-16). Every pair below was
# produced by running the step, most of them on the example its own
# docstring already carried.
PIPELINE_EXAMPLES = {
    'repair:retired': ('Siehe auch: \\gls{statevaluefunction}, \\gls{policy}.', 'Siehe auch: \\gls{valuefunction}, \\gls{policy}.'),
    'repair:linkgen': ('eines \\glslink{softclustering}{weichen Clustering} ein', 'eines \\glslink{softclustering}{weichen Clusterings} ein'),
    'repair:adverbadj': ('auf ein grob Fehlgemessenes \\gls{label} reagiert', 'auf ein grob fehlgemessenes \\gls{label} reagiert'),
    'takebacks': ('die \\glspllink{outcome}{Ergebnissen} eines Versuchs', 'die \\glslink{outcome}{Ergebnissen} eines Versuchs'),
    'repair:escapes': ('enth\\u00e4lt', 'enthält'),
    'repair:accents': ('betr\\"{a}gt der gr\\"{o}{\\ss}te \\gls{eigenvalue}', 'beträgt der größte \\gls{eigenvalue}'),
    'repair:seealso': ('Siehe auch: \\gls{evd}, Eigenwert, \\gls{psd}.', 'Siehe auch: \\gls{evd}, \\gls{eigenvalue}, \\gls{psd}.', 'See also: \\gls{evd}, \\gls{eigenvalue}, \\gls{psd}.'),
    'repair:plural': ('Der \\gls{modelparam} werden gelernt', 'Die \\glspl{modelparam} werden gelernt', 'The \\glspl{modelparam} are learned'),
    'repair:article': ('einen \\gls{probability}', 'eine \\gls{probability}'),
    'repair:relpron': ('die \\gls{finetuning}, das einen kleinen Datensatz verwendet', 'die \\gls{finetuning}, die einen kleinen Datensatz verwendet'),
    'repair:compound': ('\\gls{ml}-Methode', 'Methode des \\glslink{ml}{maschinellen Lernens}'),
    'repair:echo': ('den Funktionswert (\\gls{function})', 'den \\glslink{function}{Funktionswert}'),
    'repair:adjkeys': ('eines \\gls{connected} \\gls{graph}', 'eines \\glslink{connected}{zusammenhängenden} \\glslink{graph}{Graphen}'),
    'repair:cases': ('eines \\gls{randomvector}', 'eines \\glsgen{randomvector}'),
    'repair:casecmd': ('während \\glslink{boosting}{Boostings} sie trainiert',
                       'während \\gls{boosting} sie trainiert'),
    'repair:bareplural': ('auf ungelabelten \\glspl{datapoint}', 'auf ungelabelten \\glslink{datapoint}{Datenpunkten}'),
    'repair:prepplural': ('bei weniger als $d + 1$ \\glspl{datapoint}', 'bei weniger als $d + 1$ \\glslink{datapoint}{Datenpunkten}'),
    'repair:numberslips': ('die vom \\glspl{mean} gestartete Iteration', 'die vom \\gls{mean} gestartete Iteration'),
    'repair:weaknumeral': ('folgt allein aus dieser eine \\gls{probability}', 'folgt allein aus dieser einen \\gls{probability}'),
    'repair:genart': ('von der Größe den \\glslink{margin}{Margins}', 'von der Größe des \\glslink{margin}{Margins}'),
    'repair:adjectives': ('das \\gls{deepnet}', 'das \\glslink{deepnet}{tiefe Netz}'),
    'repair:glued': ('\\glspl{vector}n', '\\glspl{vector}'),
    'repair:femgen': ('des \\gls{datasetsize}s', 'der \\gls{datasetsize}'),
    'repair:initialgen': ('Jedes \\glslink{event}{Ereignisses} ist messbar', 'Jedes \\gls{event} ist messbar'),
    'repair:glue': ('des Null-\\glslink{vector}{Vektors}', 'des \\glslink{vector}{Nullvektors}'),
    'repair:acronym': ('die \\glslink{lime}{lokalen interpretierbaren Erklärungen} zeigen', 'die \\gls{lime} zeigen'),
    'repair:calques': ('der Verlust auf einem \\gls{datapoint}', 'der Verlust für einen \\gls{datapoint}'),
    'repair:projmatrix': ('die orthogonale \\gls{matrix} der \\gls{projection} auf den', 'die \\gls{matrix} der orthogonalen \\gls{projection} auf den'),
    'repair:spelling': ('der Gauß-sche Kernel', 'der Gaußsche Kernel'),
    'repair:echo-adjective': ('die partiellen \\glspl{partialderivative}', 'die \\glspl{partialderivative}'),
    'repair:figure-abbrev': ('Wie der Angriff aus Fig.~\\ref{fig_x} besser wird', 'Wie der Angriff aus Abb.~\\ref{fig_x} besser wird'),
    'repair:ellipsis': ('Anwendungen des \\glslink{ml}{maschinellen Lernens} und -Methoden', 'Anwendungen und Methoden des \\glslink{ml}{maschinellen Lernens}'),
}


def _repair_args(fn, text, table, lang, english):
    """Call one repair with the arguments _repair_all gives it."""
    import inspect
    names = list(inspect.signature(fn).parameters)
    if names == ["text"] or len(names) == 1:
        return fn(text)
    if "english" in names and "table" in names:
        return fn(text, english, table, lang)
    if "english" in names:
        return fn(text, english)
    return fn(text, table, lang)


def pipeline_examples(table=None, lang="de"):
    """Run each step's own repairs on its worked "before" and compare.

    A step of the manifest may carry a fourth element, a (before, after)
    pair. The repairs the step names are applied to `before`, in the order
    _repair_all applies them, and the result must equal `after`. That is
    what keeps the German sentence honest: coverage says the step exists,
    the order check says it runs where the page says, and the pair says the
    sentence still describes what the code does. A sentence that stops
    being true fails here as soon as the behaviour changes.

    Returns [(step id, what went wrong)], empty when every pair holds.
    Added 2026-12-16 at the author's request, after the page's numbers and
    its step order had both been made derived and the text was the one part
    still only asserted.
    """
    if table is None:
        table = load_term_table(lang)
    order = {fn: i for i, fn in enumerate(_repair_run_order())}
    out = []
    for sid, covers, _text in PIPELINE:
        if sid not in PIPELINE_EXAMPLES:
            continue
        before, after, *maybe_en = PIPELINE_EXAMPLES[sid]
        english = maybe_en[0] if maybe_en else ""
        fns = sorted((c for c in covers if c in order), key=lambda c: order[c])
        if not fns:
            out.append((sid, "carries an example but names no repair to run"))
            continue
        got = before
        for name in fns:
            try:
                got = _repair_args(globals()[name], got, table, lang, english)
            except Exception as e:                        # noqa: BLE001
                out.append((sid, f"{name} raised {e!r}"))
                break
        else:
            if got != after:
                out.append((sid, f"{' then '.join(fns)} produced\n"
                                 f"      {got!r}\n    and the manifest says\n"
                                 f"      {after!r}"))
    return out


def pipeline_example_coverage():
    """(steps with a worked pair, steps that could carry one)."""
    order = set(_repair_run_order())
    runnable = [s for s in PIPELINE if any(c in order for c in s[1])]
    withex = [s for s in runnable if s[0] in PIPELINE_EXAMPLES]
    return len(withex), len(runnable)


def pipeline_gaps():
    """What the manifest does not cover, or covers wrongly -- empty when the
    page describes the pipeline that runs."""
    src = open(__file__, encoding="utf-8").read()
    covered = {x for _, c, _ in PIPELINE for x in c}
    gaps = []
    # every repair _repair_all applies
    body = src[src.index("def _repair_all("):]
    body = body[:body.index("\n    return text")]
    for fn in sorted(set(re.findall(r"= (_[a-z_]+)\(text", body))):
        if fn not in covered:
            gaps.append(f"repair {fn} runs in _repair_all but no pipeline step describes it")
    # every command-line flag
    flags = set(re.findall(r'add_argument\("(--[a-z-]+)"', src))
    for fl in sorted(flags):
        if fl not in covered:
            gaps.append(f"flag {fl} exists but no pipeline step describes it")
    # nothing stale in the manifest
    for x in sorted(covered):
        if x.startswith("--") and x not in flags:
            gaps.append(f"pipeline step covers flag {x}, which no longer exists")
        if x.startswith("_") and f"def {x}(" not in src:
            gaps.append(f"pipeline step covers {x}, which no longer exists")
    # the page lists the steps in manifest order and says they run in that
    # order, so the manifest must agree with the order _repair_all applies
    # them. Coverage alone does not catch a reordering, and the order is
    # sometimes the whole point: _inflect_bare_plural sends a dative plural
    # behind a bare numeral back to \glspl, so it has to run BEFORE
    # _inflect_prepositional_plural writes that dative, or the repair is
    # undone (companion issues #61 and #63, 2026-12-16).
    runs = [fn for fn in re.findall(r"= (_[a-z_]+)\(text", body)]
    listed = [x for _t, c, _s in pipeline_in_run_order() for x in c if x in runs]
    in_run_order = [fn for fn in runs if fn in listed]
    if listed != in_run_order:
        for want, got in zip(in_run_order, listed):
            if want != got:
                gaps.append(
                    f"pipeline lists {got} where _repair_all runs {want}: "
                    f"one step names repairs that run in two separate places, "
                    f"so no single position states the order truthfully")
                break
    return gaps


def translate_abstract(text, lang):
    """Hook for the DeepL route the plan reserves for abstracts.

    The abstract is the retrieval snippet — it is published verbatim as the
    entry's line in llms.txt and opens the terms.json record — so it is the
    one field worth a dedicated translator. Not wired up yet; the LLM pass
    above currently does both fields.
    """
    raise NotImplementedError("DeepL route not wired up yet")


# ------------------------------------------------------------- compile gate

def localize_lookup(gls_lookup, table, entries, lang):
    """The glossary lookup with the term table's names where it has them.

    The standalone compile expands every \\gls call through this lookup, so
    without the substitution a German entry renders "korrekter predictions,
    die von einer hypothesis" (accuracy, first compiled 2026-11-25). Keys the
    table does not cover keep their English name, which is what the reader
    then sees — the table has to grow to the keys the entries link to."""
    out = {k: dict(v) for k, v in gls_lookup.items()}
    for key, row in table.items():
        f = table_name_fields(row, lang, entries.get(key, {}))
        if not f or key not in out:
            continue
        singular = f["text"]
        # no "+s" for a row without a plural: that is English morphology
        # (glossaries' \glspluralsuffix) and gives "Varianzs"; the singular
        # is right for Cluster, Modell, Daten and at worst lacks an ending
        plural = f.get("plural") or singular
        out[key].update({"name": f["name"], "first": f["first"],
                         "singular": singular, "plural": plural,
                         "firstplural": f.get("firstplural") or plural})
    return out


_BIB_CACHE = None


def _bib_index():
    """{bib key: rendered German citation} from assets/Literature.bib.

    A language-specific source for a German NAME cannot live in the entry's
    own \\citep list: that list is shared with the English page, so a
    German-only work would be published there too. Before 2026-12-01 the
    note column therefore carried the whole citation as free text, which
    meant one work was spelled out once per row -- Stocker/Steinke went into
    41 rows -- with no single definition to correct, no DOI that any screen
    could check, and no path to the refs/ verification the English citations
    get. A note segment may now be a BIB KEY with a pinpoint, as in
    "StockerSteinke2016, S. 26", and this resolves it. Author's request.
    """
    global _BIB_CACHE
    if _BIB_CACHE is not None:
        return _BIB_CACHE
    path = os.path.join(REPO, "assets", "Literature.bib")
    out = {}
    if os.path.isfile(path):
        text = open(path, encoding="utf-8", errors="replace").read()
        # Brace counting, not a regex for the whole entry: this bib closes
        # most entries on the same line as the last field ("year = {2010}}"),
        # and a pattern anchored on a newline before "}" found 14 of 2158.
        for m in re.finditer(r"@\w+\s*\{\s*([^,\s{}]+)\s*,", text):
            i, depth = m.end(), 1
            while i < len(text) and depth:
                depth += {"{": 1, "}": -1}.get(text[i], 0)
                i += 1
            body, f = text[m.end():i - 1], {}
            for fm in re.finditer(r"(\w+)\s*=\s*\{(.*?)\}\s*(?:,\s*\n|,?\s*$)",
                                  body, re.S):
                f[fm.group(1).lower()] = " ".join(
                    fm.group(2).replace("{", "").replace("}", "").split())
            out[m.group(1).strip()] = f
    _BIB_CACHE = out
    return out


def _bib_citation(key):
    """One German citation line for a bib key, or None if the key is unknown.

    Surnames only, joined by "/", which is how the German pages already read.
    """
    f = _bib_index().get(key)
    if not f:
        return None
    def surname(a):
        a = a.strip()
        # "Hastie, T." gives the surname before the comma; "C. M. Bishop",
        # which this bib also uses, gives the last token
        return a.split(",")[0].strip() if "," in a else a.split()[-1] if a else ""
    src = f.get("author") or f.get("editor", "")
    names = [surname(a) for a in re.split(r"\s+and\s+", src) if a.strip()]
    who = "/".join(n for n in names if n)
    bits = [b for b in (who, f.get("title", "")) if b]
    where = " ".join(x for x in (f.get("publisher") or f.get("journal")
                                 or f.get("booktitle") or "", f.get("year", "")) if x)
    if where:
        bits.append(where)
    if f.get("doi"):
        bits.append("DOI " + f["doi"])
    return ", ".join(bits)


def _publishable_tail(tail):
    """Is what a source "writes" a name, or the author's tally?

    The note is shorthand written for the author, and the box publishes
    only what reads as evidence. A tail that counts occurrences
    ("schwache Klassifikatoren (8), ... Basislerner 0", "Kern 0 uses",
    "Stützvektormaschine 6 to 1") or that records a decision
    ("Alternative: schwacher Lerner (m)") is not evidence a reader can
    use, and it published raw English inside a German sentence on four
    pages (author's proofreading of baselearner, 2026-12-21). The name
    itself stays, so the box still says which article was consulted.
    """
    tail = (tail or "").strip()
    if not tail:
        return False
    if re.search(r"[Aa]lternative:", tail):
        return False
    if re.search(r"\(\d+\)", tail):                     # "(8)", a count
        return False
    if re.search(r"(?<![\w-])\d+\s+(?:uses|to\s+\d+)\b", tail):
        return False
    if re.search(r"[A-Za-zÄÖÜäöüß]\s+\d+(?![\d./-])", tail):   # "Basislerner 0"
        return False
    return True


def benennung_lines(row):
    """(name, status, source lines) behind the German name of a term, from
    the term table's note — the English shorthand written for the author,
    rendered as German source lines (author's rule, 2026-11-27: every
    German entry names the reference its name rests on). Shared by the
    German page (export_term_site) and the German PDF (below)."""
    if not row or not row.get("name_de"):
        return "", "", []
    # split on "; ", then re-join a piece whose quote the next piece closes:
    # "DIN 22989 'Convolutional Neural Network; faltendes neuronales Netz
    # (CNN)'" is one source, not two (issue #36). Parity over the whole note
    # cannot decide it -- the same note carries an unclosed quote further on.
    raw = [x.strip() for x in re.split(r";\s+(?![^()]*\))", row.get("note", "")) if x.strip()]
    segs = []
    for piece in raw:
        if segs and segs[-1].count("'") % 2 == 1 and (segs[-1] + "; " + piece).count("'") % 2 == 0:
            segs[-1] = segs[-1] + "; " + piece
        else:
            segs.append(piece)
    lines, seen, scripts = [], set(), []
    def add(x):
        if x and x not in seen:
            seen.add(x); lines.append(x)
    for seg in segs:
        # a bib key with an optional pinpoint, "StockerSteinke2016, S. 26":
        # the work is defined once in assets/Literature.bib and rendered from
        # there, so a corrected DOI is one edit rather than one per row
        m = re.match(r"([A-Za-z][\w:./-]*\d[\w:./-]*)(?:,\s*(.+))?$", seg)
        if m:
            cite = _bib_citation(m.group(1))
            if cite:
                add(cite + (", " + m.group(2).strip() if m.group(2) else ""))
                continue
            if re.match(r"[A-Z][A-Za-z]+\d{4}[a-z]?$", m.group(1)):
                print(f"WARNING: note cites '{m.group(1)}', which is not a key "
                      f"in assets/Literature.bib", file=sys.stderr)
        m = re.match(r"DIN EN ISO/IEC 22989:2024-09 (?:Abschnitt |Clause |Kap\. )?([\d.]+)(?: heading)?\s*'([^']+)'(.*)", seg)
        if m:
            tail = re.sub(r"\s*\([^()]*\)\s*$", "", m.group(3)).strip()   # an English aside in parentheses stays in the table
            add(f"DIN EN ISO/IEC 22989:2024-09, {'Kapitel' if 'Kap.' in seg else 'Abschnitt'} {m.group(1)}: „{m.group(2)}“" + (" " + tail if tail else "")); continue
        m = re.match(r"DIN-TERM online en->de: (.+)", seg)
        if m and "no entry" not in m.group(1):
            add("DIN-TERM online: " + re.sub(r"'([^']*)'", r"„\1“", m.group(1))); continue
        if seg.startswith("DIN-TERM online"):
            continue
        m = re.match(r"de\.wikipedia (?:article|title) '([^']+)'(.*)", seg)
        if m:
            tail = m.group(2).strip()
            # "(Stützvektormaschine redirects)" is evidence, and the box
            # printed the English verb inside a German sentence (relay
            # #108, finding 2)
            red = re.fullmatch(r"\(([^()]+?)\s+redirects\)", tail)
            if red:
                add(f"de.wikipedia: Artikel „{m.group(1)}“, „{red.group(1)}“ "
                    f"leitet dorthin weiter"); continue
            if tail and not _publishable_tail(tail):
                _UNPUBLISHED.append((row.get("key", "?"), tail))
                tail = ""
            add(f"de.wikipedia: Artikel „{m.group(1)}“" + (" " + tail if tail else "")); continue
        # the shorthand forms of the same evidence: "de.wikipedia 'Bestärkendes
        # Lernen'", "... 'Autoencoder' writes Decoder", "... 'Titel': Aktion"
        m = re.match(r"de\.wikipedia '([^']+)'(?:\s*(?:writes|:)\s*'?([^']+?)'?)?\s*$", seg)
        if m:
            tail = m.group(2) if m.group(2) and _publishable_tail(m.group(2)) else ""
            if m.group(2) and not tail:
                _UNPUBLISHED.append((row.get("key", "?"), m.group(2).strip()))
            add(f"de.wikipedia: Artikel „{m.group(1)}“" + (f", schreibt „{tail.strip()}“" if tail else "")); continue
        # a DIN clause given by number alone, "DIN EN ISO/IEC 22989:2024-09 3.1 KI 'künstliche Intelligenz'"
        m = re.match(r"DIN EN ISO/IEC 22989:2024-09 ([\d.]+)\s+(?:[A-ZÄÖÜ][\w-]*\s+)?'([^']+)'(.*)", seg)
        if m:
            add(f"DIN EN ISO/IEC 22989:2024-09, Abschnitt {m.group(1)}: „{m.group(2)}“"); continue
        # a lecture script named with the word it uses, "Simon 49 (Kernel)",
        # "Behrends 8, Simon 2 (Abstand)", "Dickhaus 'Statistische Lerntheorie' 1"
        m = re.match(r"((?:[A-ZÄÖÜ][\wäöüß]+(?: '[^']+')? \d+(?:, |$))+)\s*(?:\(([^()]+)\))?$", seg)
        if m:
            scripts.append(m.group(1).strip().rstrip(",") + (f" ({m.group(2)})" if m.group(2) else "")); continue
        m = re.match(r"de\.wikipedia redirects '([^']+)' to '([^']+)'", seg)
        if m:
            add(f"de.wikipedia: „{m.group(1)}“ leitet auf „{m.group(2)}“ weiter"); continue
        if seg.startswith("de.wikipedia no article") or seg == "scripts 0" or seg.startswith("Wiktionary: no German noun"):
            continue
        # a coinage is a status, not a source (issue #31, 2026-11-29): the
        # table carries it in its coinage/coinage_reason columns, which stay
        # internal; a leftover segment in an old note is not printed either
        if re.match(r"(?:alternative )?coinage\b|unattested\b", seg):
            continue
        m = re.match(r"Wiktionary \('([^']+)'\): (.+)", seg)
        if m:
            add(f"Wiktionary („{m.group(1)}“): {m.group(2)}"); continue
        m = re.match(r"(?:ref: )?(Lehrbuch|Zeitschrift|Buch): (.+)", seg)
        if m:
            for part in m.group(2).split(" | "):
                # a Crossref record without an author was imported as
                # "(None), 'Title'" (model, issue #56, finding 10)
                part = re.sub(r"^\(None\),\s*", "", part.strip())
                add(f"{m.group(1)}: {part}")
            continue
        m = re.match(r"alternatives?: (.+)", seg)
        if m:
            # a parenthetical holds the author's aside and may itself carry
            # commas ("Kodierer (de.wikipedia redirect target for 'Encoder';
            # Doell, Kruse, Vorlesung Neuronale Netze, Univ. Magdeburg)"), so
            # it goes before the split, not after it
            body = re.sub(r"\([^()]*(?:\([^()]*\)[^()]*)*\)?", "", m.group(1))
            alts = []
            for a in body.split(","):
                a = re.sub(r"\s*\(.*$", "", a)
                a = re.sub(r"\s+(?:for|in|as|used|per)\s+.*$", "", a)   # an English aside
                a = a.strip().strip("'\"")
                if a and _publishable_tail(a):
                    alts.append(a)
                elif a:
                    _UNPUBLISHED.append((row.get("key", "?"), a))
            if alts:
                add("Alternativen: " + ", ".join(alts))
            continue
        m = re.match(r"Fraunhofer IAIS 2018 (?:writes\s+)?(.+)", seg)
        if m:
            if not _publishable_tail(m.group(1)):
                _UNPUBLISHED.append((row.get("key", "?"), seg))
                add("Fraunhofer IAIS, Leitfaden Maschinelles Lernen (2018)")
                continue
            add("Fraunhofer IAIS, Leitfaden Maschinelles Lernen (2018): " + m.group(1)); continue
        if re.match(r"((?:[A-ZÄÖÜ][\wäöüß]+(?: [A-Z]{2}| Stoch)? \d+(?:, |$))+)$", seg):
            scripts.append(seg); continue
        # the short forms the author's notes use for the two sources most
        # rows cite: "DIN 22989 'Aktivierungsfunktion'" and "AI Act Art. 15"
        m = re.match(r"DIN 22989 '([^']+)'(.*)", seg)
        if m:
            add(f"DIN EN ISO/IEC 22989:2024-09: „{m.group(1)}“"); continue
        m = re.match(r"AI Act(?: \(DE\))? Art\. ([\d]+(?: \(\d+\))?)(?:\s+'([^']+)')?", seg)
        if m:
            add(f"KI-Verordnung (AI Act), Art. {m.group(1)}" + (f": „{m.group(2)}“" if m.group(2) else "")); continue
        # the GDPR's German text, "DSGVO Art. 5 Abs. 1 lit. c 'Datenminimierung'"
        # (author's instruction, 2026-12-07: the regulation is the source)
        m = re.match(r"DSGVO Art\. (\d+(?: Abs\. \d+)?(?: lit\. [a-z])?)(?:\s+'([^']+)')?$", seg)
        if m:
            add(f"Datenschutz-Grundverordnung (DSGVO), Art. {m.group(1)}" + (f": „{m.group(2)}“" if m.group(2) else "")); continue
        # Anything else is the author's shorthand to the author -- "KNN is
        # the common textbook abbreviation", "GENDER DIFFERS: table n,
        # Wiktionary m" -- and does not belong on the page: the German
        # routine's first report quoted three such lines as English in a
        # German box (issue #36, finding 20). It stays in the table and is
        # named on stderr once per build, so a line worth publishing can be
        # given a recognized form above.
        _UNPUBLISHED.append((row.get("key", "?"), seg))
    scripts = [s for s in scripts if not re.search(r"(?<![\w-])0(?![\d])", s)]
    if scripts:
        add("Vorlesungsskripte, Vorkommen des Namens: " + ", ".join(scripts))
    return row["name_de"], row.get("status", ""), lines


_UNPUBLISHED = []   # (key, note segment) the page did not print; see benennung_lines


def _tex_escape(t):
    return (t.replace("\\", "\\textbackslash{}").replace("&", "\\&").replace("%", "\\%")
             .replace("#", "\\#").replace("_", "\\_").replace("~", "\\textasciitilde{}")
             .replace("^", "\\textasciicircum{}").replace("$", "\\$"))


def benennung_tex(row):
    """The Benennung section of the German PDF."""
    name, status, lines = benennung_lines(row)
    if not name:
        return ""
    head = f"Deutsche Benennung: „{_tex_escape(name)}“" + (" — englischer Name beibehalten, Entscheidung des Autors" if status == "english" else "") + (" — Vorschlag, vom Autor noch nicht bestätigt" if status == "draft" else "") + "."
    if lines:
        body = " Quellen der Wahl:\n\\begin{itemize}\n" + "\n".join(f"  \\item {_tex_escape(x)}" for x in lines) + "\n\\end{itemize}"
    else:
        body = " Die Benennung folgt dem englischen Namen; eine deutsche Quelle, die sie belegt, ist noch nicht eingetragen."
    return "\\subsection{Benennung}\n" + head + body + "\n\n"


def compile_check(key, fields, lang, bib_db, gls_lookup):
    """Compile the translated entry standalone. Returns (ok, errors).

    Reuses export_terms' own generator and compiler by pointing its OUT_DIR
    at translations/<lang>/build, the way build_one_term.py reuses them for
    a preview — so a translation is compiled exactly as the published form
    of the entry is.
    """
    out = os.path.join(TRANSLATIONS, lang, "build")
    os.makedirs(out, exist_ok=True)
    saved, et.OUT_DIR = et.OUT_DIR, out
    try:
        # the generator lifts the closing blocks by their ENGLISH markers;
        # the German cache writes "Synonyme:" and "Siehe auch:", which left
        # the Querverweise section empty and the See-also line inside the
        # definition of every German PDF until 2026-11-27
        f2 = dict(fields)
        # The standalone export resolves the \\gls family in Python and does
        # not load glossaries for the entry body, so the case commands are
        # materialized here, from the same table the fields came from: the
        # PDF shows the form, the cache keeps the command.
        if lang == "de":
            tbl = load_term_table(lang)

            def _materialize(s):
                def rep(m):
                    cmd, k = m.group(1), m.group(2)
                    field = "genitive_de" if cmd.lower().endswith("gen") else "datpl_de"
                    row = tbl.get(k) or {}
                    form = (row.get(field) or row.get(f"name_{lang}") or k)
                    if cmd[0] == "G":
                        form = form[:1].upper() + form[1:]
                    return f"\\glslink{{{k}}}{{{form}}}"
                return re.sub(r"\\([Gg]lsgen|[Gg]lsdatpl)\{([\w-]+)\}", rep, s)
            for fld in ("description", "abstract", "name", "first", "text"):
                if fld in f2:
                    f2[fld] = _materialize(f2[fld])
        if "description" in f2:
            f2["description"] = (f2["description"].replace("Siehe auch:", "See also:")
                                 .replace("Synonyme:", "Synonyms:"))
        tex = et.generate_tex(key, f2, bib_db, gls_lookup)
        row = load_term_table(lang).get(key)
        ben = benennung_tex(row) if lang == "de" else ""
        if ben:
            tex = tex.replace("\\subsection{Cross References}", ben + "\\subsection{Cross References}", 1)
        babel = BABEL.get(lang)
        if babel:
            tex = tex.replace(r"\usepackage[utf8]{inputenc}",
                              r"\usepackage[utf8]{inputenc}" "\n"
                              rf"\usepackage[{babel}]{{babel}}")
        for en, tr in HEADINGS.get(lang, {}).items():
            tex = tex.replace(f"{{{en}}}", f"{{{tr}}}")
        # the generator writes paths for termdrafts/ (one level below the
        # repo); translations/<lang>/build is three levels below it
        tex = tex.replace("{../", "{" + REPO + "/")
        with open(os.path.join(out, f"{key}.tex"), "w", encoding="utf-8") as fh:
            fh.write(tex)
        ok, errors, _ = et.compile_and_clean(key)
        return ok, errors
    finally:
        et.OUT_DIR = saved


# --------------------------------------------------------------------- main

def published_keys():
    """Keys of the entries the last site build published (termsite/terms.json);
    empty when there is no build. The term table now also names the keys the
    published entries merely LINK to (merged 2026-11-25), so that \\gls renders
    German; those entries are not translated unless --everything says so."""
    path = os.path.join(REPO, "termsite", "terms.json")
    if not os.path.exists(path):
        return set()
    with open(path, encoding="utf-8") as fh:
        data = json.load(fh)
    terms = data.get("terms", data)
    return set(terms.keys()) if isinstance(terms, dict) else {t["key"] for t in terms}


def english_entries():
    entries = {}
    for chapter in sorted(glob.glob(et.CHAPTER_GLOB)):
        for key, fields in et.extract_entries(chapter):
            entries[key] = fields
    return entries


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--lang", default="de", help="target language code")
    ap.add_argument("--key", action="append", default=[],
                    help="translate one entry (repeatable)")
    ap.add_argument("--all", action="store_true",
                    help="every published entry the term table names")
    ap.add_argument("--everything", action="store_true",
                    help="with --all/--check/--stale: every key of the term table, "
                         "not only the published entries")
    ap.add_argument("--check", action="store_true",
                    help="re-run the structural guard over the cache, no API")
    ap.add_argument("--stale", action="store_true",
                    help="list the entries whose English source moved")
    ap.add_argument("--recompile", action="store_true",
                    help="compile every cached translation again, no model "
                         "calls (after a change to the PDF template)")
    ap.add_argument("--grammar", action="store_true",
                    help="run LanguageTool over the rendered German prose; a "
                         "grammar finding counts like a structural one")
    ap.add_argument("--reader", action="store_true",
                    help="after the structural guard, have a model read the German "
                         "against the English and apply its exact-substring corrections "
                         "to endings, articles, compounds and left-over English; a number "
                         "or omission finding is reported, not applied")
    ap.add_argument("--reader-model", default=os.environ.get("TRANSLATE_READER_MODEL", "gemini-2.5-flash"))
    ap.add_argument("--rebuild-model", action="store_true",
                    help="retranslate every cached entry whose header names another "
                         "model than --model (the pages built with the superseded "
                         "models carried most of the grammar findings, issue #54)")
    ap.add_argument("--rerepair", action="store_true",
                    help="re-apply the deterministic repairs (article gender, "
                         "compounds, cases, adjective endings) to every cached "
                         "translation and rewrite the ones that change -- no "
                         "model calls, the source hash and model header stay")
    ap.add_argument("--recheck", action="store_true",
                    help="retranslate the cached entries the CURRENT guard "
                         "rejects (a structural slip or an article against the "
                         "table's gender), leaving the rest alone")
    ap.add_argument("--force", action="store_true",
                    help="retranslate even when the cache is current, every "
                         "segment fresh from the model (the memory is rewritten)")
    ap.add_argument("--no-memory", action="store_true",
                    help="do not reuse segments from translations/<lang>/memory.json")
    ap.add_argument("--forget", default="",
                    help="drop from the memory every segment whose German "
                         "contains this text and retranslate those segments "
                         "(the rest still come from the memory): the way to "
                         "answer a model defect in one paragraph, since the "
                         "memory is never hand-edited")
    ap.add_argument("--compile", action="store_true",
                    help="also compile each translated entry standalone")
    ap.add_argument("--dry-run", action="store_true",
                    help="print the prompts and exit, no API key needed")
    ap.add_argument("--base-url", default=BASE_URL)
    # gemini-4-argon as the first attempt (author: "use stronger models",
    # 2026-11-26): on the gateway it answered a test sentence in 3 s with
    # the full translation, where gemini-2.5-pro and gemini-3.8-flash spent
    # the small budget on thinking tokens; the retry keeps gemini-2.5-pro,
    # which cleared six rejections with the 16000-token budget
    ap.add_argument("--model", default=os.environ.get("TRANSLATE_MODEL", DEFAULT_MODEL))
    ap.add_argument("--retry-model", default=os.environ.get("TRANSLATE_RETRY_MODEL", RETRY_MODEL),
                    help="model for the second attempt after a rejection "
                         "(the first attempt's slips are named in the request; "
                         "a stronger model clears the ones the first repeats, "
                         "such as two links merged into one German compound). "
                         "Empty string: retry on --model.")
    ap.add_argument("--api-key", default=None)
    args = ap.parse_args()

    lang = args.lang
    table = load_term_table(lang)
    entries = english_entries()

    pub = published_keys()
    scope = sorted(table) if (args.everything or not pub) else sorted(k for k in table if k in pub)
    keys = args.key or (scope if (args.all or args.check or args.stale or args.rerepair
                                  or args.rebuild_model)
                        else [])
    if not keys:
        ap.error("name --key <k>, or --all / --check / --stale")

    unknown = [k for k in keys if k not in entries]
    for k in unknown:
        print(f"{k}: in the term table, but no such glossary entry "
              f"(renamed?)", file=sys.stderr)
    keys = [k for k in keys if k in entries]

    if args.rebuild_model:
        sel = []
        for key in keys:
            p = cache_path(lang, key)
            if not os.path.exists(p):
                continue
            m = re.search(r"^%% model:\s*(.+)$", open(p, encoding="utf-8").read(), re.M)
            if m and m.group(1).strip() != args.model:
                sel.append((key, m.group(1).strip()))
        for key, mdl in sel:
            print(f"{key}: built with {mdl}")
        print(f"\n{len(sel)} cached translation(s) built with another model than {args.model}")
        keys = [k for k, _ in sel]
        args.force = True
        if not keys:
            return 0

    if args.stale:
        n = 0
        for key in keys:
            cached, _ = read_cache(lang, key)
            if cached != source_hash(entries[key]):
                print(f"{key}: {'no translation yet' if cached is None else 'English source moved'}")
                n += 1
        print(f"\n{n} of {len(keys)} entries need a translation pass")
        return 0

    if args.rerepair:
        # A repair added after an entry was translated reaches its cached
        # text only through this: the page is built from the cache, and
        # retranslating 150 accepted entries to pick up one new rule would
        # cost a model call each and a fresh set of slips (issue #36 led to
        # four new rules at once, 2026-12-03).
        changed = 0
        for key in keys:
            cached, fields = read_cache(lang, key)
            if cached is None:
                continue
            new = {f: _repair_all(fields.get(f, ""), table, lang, entries[key].get(f, ""))
                   if f in PROSE_FIELDS else v for f, v in fields.items()}
            # the name fields follow the table (a renamed term, an abbreviation
            # equal to its name); the prose is the model's and is only repaired
            new = table_fields_fresh(new, table.get(key), lang, entries[key])
            if args.reader:
                api_key = args.api_key or default_api_key(args.base_url)
                read, left = reader_pass(key, entries[key], new, table, lang,
                                         args.base_url, api_key, args.reader_model)
                new.update(read)
                for f in left:
                    print(f"    ! {f}")
            if all(new.get(f) == fields.get(f) for f in PROSE_FIELDS + TABLE_FIELDS):
                continue
            findings = guard(entries[key].get("description", ""), new.get("description", ""))
            # a cache that fails the guard today is still improved by a
            # repair that removes findings and adds none: compare the
            # kinds, not the counts ("2x" may become "1x")
            kind = lambda f: re.sub(r"\(\d+x, ", "(", f)
            old_kinds = {kind(f) for f in guard(entries[key].get("description", ""),
                                                fields.get("description", ""))}
            if findings and not {kind(f) for f in findings} <= old_kinds:
                print(f"{key}: repaired text fails the guard, cache left alone")
                for f in findings:
                    print(f"    ! {f}")
                continue
            text = open(cache_path(lang, key), encoding="utf-8").read()
            m = re.search(r"^%% model:\s*(.+)$", text, re.M)
            write_cache(lang, key, new, list(fields), cached, m.group(1).strip() if m else "")
            changed += 1
            print(f"{key}: repaired")
        print(f"\n{changed} of {len(keys)} cached translations rewritten")
        return 0

    if args.check:
        bad = 0
        for key in keys:
            cached, fields = read_cache(lang, key)
            if cached is None:
                continue
            findings = guard(entries[key].get("description", ""),
                             fields.get("description", ""))
            for f in PROSE_FIELDS:
                findings += article_findings(fields.get(f, ""), table, lang)
                if args.grammar:
                    findings += grammar_findings(fields.get(f, ""), table, lang)
            if args.reader:
                api_key = args.api_key or default_api_key(args.base_url)
                read, left = reader_pass(key, entries[key], fields, table, lang,
                                         args.base_url, api_key, args.reader_model)
                findings += left + [f"reader would change {f}" for f in PROSE_FIELDS
                                    if read.get(f) != fields.get(f)]
            if findings:
                bad += 1
                print(f"{key}:")
                for f in findings:
                    print(f"    ! {f}")
        print(f"\n{bad} cached translations fail the structural guard")
        return 1 if bad else 0

    api_key = args.api_key or default_api_key(args.base_url)
    if not api_key and not args.dry_run:
        sys.exit(NO_KEY_MSG)

    bib_db, gls_lookup = None, None
    if args.compile:
        bib_db = et.parse_bib(et.BIB_FILE)
        gls_lookup = et.build_glossary_lookup(sorted(glob.glob(et.CHAPTER_GLOB)))
        gls_lookup = localize_lookup(gls_lookup, table, entries, lang)

    rc = 0
    if args.recompile:
        if bib_db is None:
            bib_db = et.parse_bib(et.BIB_FILE)
            gls_lookup = localize_lookup(et.build_glossary_lookup(sorted(glob.glob(et.CHAPTER_GLOB))), table, entries, lang)
        n_ok = 0
        for key in keys:
            _, cached_fields = read_cache(lang, key)
            if not cached_fields:
                continue
            ok, errors = compile_check(key, cached_fields, lang, bib_db, gls_lookup)
            n_ok += ok
            print(f"{key}: {'compiled' if ok else 'FAILED to compile'}" + ("" if ok else " " + "; ".join(errors[:2])))
        print(f"{n_ok} German PDF(s) compiled")
        return 0
    # key -> English name, for a surplus link to a key the table lacks
    names_en = {k: (v.get("name") or k) for k, v in entries.items()}
    memory = load_memory(lang)
    forgot = 0
    if args.forget:
        # a garbled word has no repair class, so the answer is a fresh
        # translation of THAT paragraph; dropping its record is what makes
        # the "never hand-edit translations/" rule operable
        # (transformer's "einender positionsweises MLP", relay #114)
        for h, rec in list(memory.items()):
            if args.forget in (rec.get("de") or ""):
                del memory[h]
                forgot += 1
        print(f"forgot {forgot} memory segment(s) containing {args.forget!r}")
        if not forgot:
            return 1
    for key in keys:
        english = entries[key]
        row = table.get(key, {})
        src = source_hash(english)
        cached, cached_fields = read_cache(lang, key)
        if cached == src and not args.force and not forgot:
            if args.recheck and cached_fields:
                repaired = {f: _repair_all(cached_fields.get(f, ""), table, lang, english.get(f, ""))
                            for f in PROSE_FIELDS if cached_fields.get(f)}
                if args.grammar:
                    repaired = {f: grammar_repair(v, table, lang) for f, v in repaired.items()}
                stale_findings = guard(english.get("description", ""),
                                       repaired.get("description", cached_fields.get("description", "")))
                for f in PROSE_FIELDS:
                    stale_findings += article_findings(repaired.get(f, ""), table, lang)
                    if args.grammar:
                        stale_findings += grammar_findings(repaired.get(f, ""), table, lang)
                if stale_findings:
                    # the repairs are improvements whether or not the model
                    # can be reached afterwards: a cache the repairs changed
                    # is rewritten first (run 11, 2026-11-26: 87 entries kept
                    # their unrepaired text because the gateway was down)
                    if any(repaired[f] != cached_fields.get(f, "") for f in repaired):
                        fields = dict(cached_fields); fields.update(repaired)
                        fields.update(table_name_fields(row, lang, english))
                        order = [f for f in ("name", "abstract", "description", "first",
                                             "firstplural", "plural", "text", "type", "sort")
                                 if f in fields] + [f for f in fields if f not in
                                 ("name", "abstract", "description", "first", "firstplural",
                                  "plural", "text", "type", "sort")]
                        mdl = re.search(r"%% model: (.+)", open(cache_path(lang, key), encoding="utf-8").read())
                        write_cache(lang, key, fields, order, src, mdl.group(1).strip() if mdl else args.model)
                        print(f"{key}: cache rewritten (repairs); still "
                              f"{len(stale_findings)} finding(s) - retranslating")
                    else:
                        print(f"{key}: cached translation fails the current guard "
                              f"({len(stale_findings)} finding(s)) - retranslating")
                else:
                    # the deterministic weak-ending repair applies to a cached
                    # translation too: no model call, the file is rewritten
                    # with the same header
                    inflected = repaired
                    names_now = table_name_fields(row, lang, english)
                    names_changed = any(cached_fields.get(k) != v for k, v in names_now.items())
                    if names_changed or any(inflected[f] != cached_fields.get(f, "") for f in inflected):
                        fields = dict(cached_fields); fields.update(inflected); fields.update(names_now)
                        order = [f for f in ("name", "abstract", "description", "first",
                                             "firstplural", "plural", "text", "type", "sort")
                                 if f in fields] + [f for f in fields if f not in
                                 ("name", "abstract", "description", "first", "firstplural",
                                  "plural", "text", "type", "sort")]
                        mdl = re.search(r"%% model: (.+)", open(cache_path(lang, key), encoding="utf-8").read())
                        write_cache(lang, key, fields, order, src, mdl.group(1).strip() if mdl else args.model)
                        print(f"{key}: current; cache rewritten ({'name fields from the table' if names_changed else 'adjective endings after articles'})")
                    else:
                        print(f"{key}: current")
                    continue
            else:
                print(f"{key}: current")
                continue
        if not row.get(f"name_{lang}"):
            print(f"{key}: no {lang} name in the term table - skipped")
            rc = 1
            continue

        out, findings, used_model = None, [], args.model
        for attempt in range(2):
            # the first run of 2026-11-25 rejected half of the entries on a
            # one-character slip each (a brace moved, a macro lost); the
            # second request names the slips and usually comes back clean
            feedback = ("" if not findings else
                        "\nYour previous attempt changed the structure; keep these "
                        "exactly as in the source: " + "; ".join(findings) + "\n")
            # the second attempt goes to the stronger model (author's
            # decision, 2026-11-26): run 5 showed the flash model repeating
            # its own slip when asked to fix it
            used_model = (args.retry_model or args.model) if attempt else args.model
            try:
                out = translate(key, english, row, lang, args.base_url, api_key,
                                used_model, args.dry_run, feedback=feedback,
                                memory=memory,
                                use_memory=not (args.force or args.no_memory))
            except SystemExit as exc:
                # llm_call exits the process on a gateway error; one 502 on
                # onlinelearning ended run 4 of 2026-11-25 with 50 entries
                # to go. The entry is reported and the run goes on; a dead
                # key (401) would fail every entry and still end with rc 1.
                print(f"{key}: FAILED - {exc}")
                out = None
                break
            if args.dry_run or not out:
                break
            memory_new = out.pop("_memory_new", {})
            for f in PROSE_FIELDS:
                if out.get(f):
                    out[f] = re.sub(r"\\\((.*?)\\\)", r"$\1$", out[f], flags=re.S)
                    out[f] = _restore_math(english.get(f, ""), out[f])
                    out[f] = _repair_gls(english.get(f, ""), out[f], table,
                                         lang, names_en)
                    out[f] = _rewrap_gls(english.get(f, ""), out[f], table, lang)
                    # the one list of repairs, shared with --rerepair and
                    # --recheck (until 2026-12-05 this path named them one by
                    # one and had fallen three repairs behind)
                    out[f] = _repair_all(out[f], table, lang, english.get(f, ""))
                    if args.grammar:
                        out[f] = grammar_repair(out[f], table, lang)
                    out[f] = _rewrap_numbers(english.get(f, ""), out[f])
                    out[f] = _trim_index(english.get(f, ""), out[f])
            findings = guard(english.get("description", ""),
                             out.get("description", ""))
            for f in PROSE_FIELDS:
                findings += article_findings(out.get(f, ""), table, lang)
                if args.grammar:
                    findings += grammar_findings(out.get(f, ""), table, lang)
            if not findings and args.reader:
                read, left = reader_pass(key, english, out, table, lang,
                                         args.base_url, api_key, args.reader_model)
                out.update(read)
                # what the reader could not apply is advice to the author,
                # not a rejection: an "omission" it reports is as often the
                # model misreading the English half of its prompt as a real
                # gap (samplecovmtx was rejected on one, 2026-12-03), and
                # the structural guard above has already passed
                for f in left:
                    print(f"    reader (advisory): {f}")
            if not findings:
                break
            print(f"{key}: attempt {attempt + 1} changed the structure"
                  + (" - retrying with the findings" if attempt == 0 else ""))
        if args.dry_run:
            continue
        if not out:
            print(f"{key}: FAILED - no parseable answer")
            rc = 1
            continue

        grammar_only = bool(findings) and all(f.startswith("grammar ") for f in findings)
        if grammar_only:
            # the structure and the articles are right; what LanguageTool still
            # flags after the repairs and one retry is left for the author's
            # proofreading rather than costing the German page (run 16,
            # 2026-11-27: 33 agreement findings on otherwise accepted text)
            print(f"{key}: accepted with {len(findings)} open grammar finding(s)")
            for f in findings[:3]:
                print(f"    ~ {f}")
            open_grammar = findings
            findings = []
        else:
            open_grammar = []
        if findings:
            print(f"{key}: REJECTED - the translation changed the structure")
            for f in findings:
                print(f"    ! {f}")
            rej = os.path.join(TRANSLATIONS, lang, "rejected")
            os.makedirs(rej, exist_ok=True)
            with open(os.path.join(rej, f"{key}.tex"), "w", encoding="utf-8") as fh:
                fh.write(out.get("abstract", "") + "\n\n%% ---- description\n" + out.get("description", ""))
            rc = 1
            continue

        fields = dict(english)
        fields.update(table_name_fields(row, lang, english))
        for f in PROSE_FIELDS:
            if out.get(f):
                fields[f] = out[f]
        order = [f for f in ("name", "abstract", "description", "first",
                             "firstplural", "type", "text", "plural")
                 if f in fields]

        if args.compile:
            ok, errors = compile_check(key, fields, lang, bib_db, gls_lookup)
            if not ok:
                print(f"{key}: REJECTED - does not compile")
                for e in errors:
                    print(f"    ! {e}")
                rc = 1
                continue

        write_cache(lang, key, fields, order, src, used_model
                    + (f"\n%% grammar-open: {len(open_grammar)}" if open_grammar else ""))
        if memory_new or forgot:
            memory.update(memory_new)
            save_memory(lang, memory)
        print(f"{key}: translated -> "
              f"{os.path.relpath(cache_path(lang, key), REPO)}"
              + (f" ({len(memory_new)} segment(s) added to the memory)" if memory_new else ""))
    return rc


if __name__ == "__main__":
    sys.exit(main())
