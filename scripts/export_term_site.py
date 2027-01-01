#!/usr/bin/env python3
"""
export_term_site.py — publish dictionary terms to dictionaryofml.org.

Publishes the terms listed in the Springer submission pipeline
(TermsSpringer.xlsx) to the openly licensed course-edition site served
from the Hetzner box (nginx, static root /var/www/dictionaryofml.org/html):

  * one HTML page per term at  terms/<key>.html  — the full entry
    rendered as real HTML: prose with \\gls cross-references turned into
    hyperlinks (first use expands to the full term, later uses render
    the abbreviated form, mirroring the book), math left in TeX and
    rendered client-side by MathJax with a macro table auto-generated
    from assets/ml_macros.tex, TikZ/pgfplots figures compiled to SVG
    (cached by content hash), citations formatted from
    assets/Literature.bib with a per-page reference list in which each
    reference carries its DOI (or, failing that, its arXiv or publisher
    URL) as a link, plus a
    "cite this entry" BibTeX box and schema.org DefinedTerm JSON-LD;
  * the per-term PDF from termdrafts/<key>.pdf at  terms/<key>.pdf
    (linked from every page as the authoritative typeset version);
  * the per-term LaTeX source from atspringer/<key>.zip at terms/<key>.tex
    (the fidelity surface the lossy terms.json description points at);
  * the numerical companion pythondemos/<key>.py at  terms/<key>.py
    (raw download) together with a notebook-style page at
    terms/<key>-demo.html — every term page links it, so each claim
    the entry makes can be re-run by the reader. The demo is published
    one cell per block: the block's line from the docstring, its code,
    and the output that block printed when the page was built (the
    script is run once, in a throwaway directory, and its stdout is
    split by the tags the checks print). Blocks are read from whichever
    banner family the demo uses — "# ---- [B-name]"/"# ---- [P-name]"
    tags, banners that NUMBER the paragraphs they belong to
    ("# [P4-P6] Matrix form, normal equations"), or, for the demos
    written before either convention, plain ruled section comments
    ("# ---- kernel method"). Each block gets an anchor, and a term
    page carries a small link beside every paragraph a block belongs
    to. That mapping is exact where the demo states it — numbered
    paragraphs, or a promise of "one block per paragraph" with the
    counts agreeing — and otherwise aligns the two sequences in order,
    scoring each pair by the words its block description shares with
    the paragraph, weighted by their rarity WITHIN the entry. A weak
    pairing is dropped rather than shown;
  * the landing page  index.html  — an alphabetical index of the terms
    THIS RUN wrote. It used to list everything present in the build dir,
    so pages accumulated across runs and a term dropped from the pipeline
    stayed indexed and served, frozen at its last build;
  * symbols.html — the book's List of Symbols rendered as one page:
    every row of ListSymbols_English.tex (symbol as MathJax math,
    description with \\gls cross-references as hyperlinks into the
    published term pages, See-also line, citations collected into one
    reference list), grouped under the List's own section headings.
    Rebuilt on every run from the current .tex and stamped
    "Generated on <date>" with the date of that run (2026-09-28; the
    author's choice over a source date — the page is the List as of its
    latest compilation, unlike a term page, whose "Updated on" is the
    date the entry's own text last changed).
    Parsed from the .tex at build time, so a List revision reaches the
    site on the next run without a hand edit;
  * how-it-is-made.html — "How this book is built": opens with the
    book's Introduction (the basic ML picture — fit a hypothesis from a
    hypothesis space to data by minimizing average loss; the core
    challenge is generalization), rendered from the master document's
    LaTeX source including the intro figure compiled to SVG, followed
    by the account of how entries are written and checked;
  * sitemap.xml for the same set of pages.

It also refreshes one page of a DIFFERENT site: the Seminar-Baukasten at
alexjung.at/baukasten/ (repo MachineLearningForAll/alexjung.at, checkout ~/alexjungat), whose
checkboxes are terms published here, deep-linked to their pages. Which
audience a term serves and what the German heading says are curated in
assets/baukasten.json; the labels, the links and the published set come
from this build, so a term published today appears there without a hand
edit, and a term not yet published is left out rather than linked to a
404. Only the block between the two markers in baukasten/index.html is
written — the prose, styling and mail-composing script are the site's own.
The checkout is left dirty for inspection; committing and pushing it stays
manual. --no-baukasten skips this.

It also refreshes the companion GitHub checkout (~/dictionaryofml, repo
github.com/alexjungaalto/dictionaryofml) via scripts/sync_companion.py:
the notebooks this build wrote plus a regenerated mldict.sty. A --deploy
run passes --push, committing and pushing the checkout, because the
deployed demo pages' "Open in Colab" links resolve against that repo; a
plain build only refreshes the working tree. --no-companion skips this.

It also rebuilds The ML Cookbook (~/mlcookbook, mlcookbook.org), which is
derived from the published entries and never edited by hand:
scripts/export_cookbook.py harvests the symbols the entries use, their
numbered equations and their algorithm boxes into the cookbook's
cookbook.json and refs.bib, and the cookbook's build.py runs the numpy
checks and typesets the PDF. A --deploy run also commits the cookbook
repo and rsyncs its two served files to the box; a plain build leaves the
checkout dirty. --no-cookbook skips this; a failure warns, never fails.

Graceful degradation: if HTML conversion of an entry fails, the page
falls back to the previous PDF-embed layout — the site never regresses.

Usage:
    python3 scripts/export_term_site.py            # rebuild changed terms
    python3 scripts/export_term_site.py --deploy   # rebuild changed + rsync
    python3 scripts/export_term_site.py --all      # rebuild every term
    python3 scripts/export_term_site.py --dry-run  # report changed terms
    python3 scripts/export_term_site.py --keys innerproduct,convex

Stdlib only (lualatex + pdftocairo are invoked for figure SVGs).
"""

import argparse
import glob
import hashlib
import html
import json
import math
import os
import re
import shutil
import subprocess
import sys
import unicodedata
import time
import unicodedata
import tempfile
import zipfile
import zipfile
from datetime import date

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(ROOT, "TermsSpringer.xlsx")
TERMS_TXT = os.path.join(ROOT, "terms.txt")
TERMDRAFTS = os.path.join(ROOT, "termdrafts")
ATSPRINGER = os.path.join(ROOT, "atspringer")
PYDEMOS = os.path.join(ROOT, "pythondemos")
BIB = os.path.join(ROOT, "assets", "Literature.bib")
MACROS_TEX = os.path.join(ROOT, "assets", "ml_macros.tex")
MASTER_TEX = os.path.join(ROOT, "DictionaryAppliedML.tex")
SYMBOLS_TEX = os.path.join(ROOT, "ListSymbols_English.tex")
BUILD_DIR = os.path.join(ROOT, "termsite")
FIGCACHE = os.path.join(BUILD_DIR, ".figcache")
CHAPTER_GLOB = [f for f in os.listdir(ROOT)
                if f.startswith("chapter_") and f.endswith(".tex")]

SITE_URL = "https://dictionaryofml.org"
# The MCP endpoint served from the same host (unit dictml-mcp.service on the
# box, proxied by the site's own vhost, so the site certificate covers it).
MCP_URL = f"{SITE_URL}/mcp"
# The name the server carries in the official MCP registry
# (registry.modelcontextprotocol.io), published from the companion repo's
# server.json. Named on /mcp.html and in the JSON-LD there, so a crawler that
# finds either side can tie it to the other.
MCP_REGISTRY_NAME = "org.dictionaryofml/dictionary"
# Bumped to 1.2.0 with the prompts capability of the companion
# mcp/server.py (2026-12-20). The registry stores one record per
# version, so a change to server.json needs the bump to publish.
MCP_SERVER_VERSION = "1.2.0"
# The registry record's description, which it caps at 100 characters
# (`mcp-publisher validate` answers 422 past that, which is how a 406-character
# first attempt was caught before publishing). Directory search is a keyword
# match over this one string, so within the budget it names what a reader
# searches for -- glossary, definitions, notation, symbols, cross-references --
# and leaves the name to `title` and the domain to `websiteUrl`. It goes to the
# registry record (companion server.json), /.well-known/mcp.json and
# terms.json. Keep it in step with server.json by hand: nothing syncs the
# companion repo's copy.
MCP_DESCRIPTION = ("Machine-learning glossary: definitions, notation, "
                   "symbols, cross-references, reading orders.")
# The same server described at length, where no cap applies: the JSON-LD of
# /mcp.html, which is what a crawler reads.
MCP_ABOUT = (
    "Machine-learning glossary and notation reference: look up the precise "
    "definition of an ML term and the symbols it uses, search the entries, "
    "follow their cross-references and citations, and get the curated "
    "reading orders for teaching a topic. The open course edition of the "
    "Dictionary of Applied Machine Learning (dictionaryofml.org), maintained "
    "by Alexander Jung at Aalto University. Read-only, no account.")
MCP_TOOLS = ("list_all_terms", "lookup_term", "search_terms",
             "get_related_terms", "list_learning_paths", "get_learning_path")
# Domain proof for the MCP registry: the registry fetches this record from
# /.well-known/mcp-registry-auth and checks that a publish was signed by the
# matching private key, which is root-only on the box
# (/etc/dictml/mcp-registry-key.hex). The public half is not a secret. It is
# written by the build so a docroot rebuild cannot silently drop it: the
# deploy rsync has no --delete, so a hand-placed file survives, but nothing
# would recreate it.
# Rotated 2026-11-09: the previous private half was printed to a terminal by
# an `ssh ... sudo cat` of /etc/dictml/mcp-registry-key.hex and pasted into a
# chat transcript, so it is treated as compromised. The old public half was
# p=5mGZBvRDlu21R8x6XojzsX7cDBtNeYbvDpqackh1ECE=; it stops being accepted the
# moment this file is deployed, which is the point of the rotation. Never read
# the private half back to a terminal: pass it to `mcp-publisher login` from a
# shell variable, or run the login on the box where it already lives.
MCP_REGISTRY_PROOF = ("v=MCPv1; k=ed25519; "
                      "p=OaA1FJkraTX4NlhaMpvG6xg/ZmnW4bTb62QmLZGaC4o=")
# Domain proof for the mcptry directory (mcptry.com), which lists the servers
# of the official MCP registry and checks the remote ones every half hour once
# a listing is claimed. Its file method wants the claim value as one line of
# plain text at /.well-known/mcptry-verify.txt. Written by the build for the
# same reason as the record above: the deploy rsync has no --delete, so a
# hand-placed file survives a deploy, but nothing would recreate it if the
# docroot were ever rebuilt. The value appears on the claim page only after
# signing in, so it is pasted here by the author; empty means the file is not
# written at all, which is better than serving a placeholder.
MCPTRY_VERIFY = "mcptry-verify=4QuOuU4wQbS8BC_oqJkBrzxAS-dc85Ip"
# No client-side analytics on the term/demo pages: every page is served by
# nginx on the box, so its access log already records each term fetch, and the
# GoAccess report (dictionaryofml.org/stats-<token>/) tallies them per URL
# (filter "Requested Files" by /terms/). A JS pixel would only duplicate that
# for internal navigation and undercount DNT/JS-off readers -- the client-side
# counter is reserved for the fight-the-academic-bullies page, where the
# meaningful clicks are OUTBOUND links that never reach the box. Briefly added
# and reverted 2026-08-26 (0d03d15 -> revert).
# The box is the Hetzner host behind the ssh alias below (~/.ssh/config maps
# it to the hetzner_ed25519 key). nginx serves REMOTE_ROOT, whose PARENT
# /var/www/dictionaryofml.org/ is root-owned — writing there needs
# `--rsync-path="sudo rsync"`, while html/ itself is writable by the alias,
# which is why this deploy needs no sudo. Recorded here because it used to
# live in the deploy.sh of a separate landing-page repo, now deleted: every
# page of the site, index.html and how-it-is-made.html included, is generated
# by this script.
SSH_HOST = "dictionaryofml"
REMOTE_ROOT = "/var/www/dictionaryofml.org/html"
ISBN = "978-952-64-3013-3"
CONCEPT_DOI = "10.5281/zenodo.21569296"   # resolves to the latest Zenodo version
AUTHOR = "Alexander Jung"
# Author and editors for the citation surfaces (Scholar meta tags, bibbox,
# CITATION.cff, .zenodo.json), "Last, First". Alexander Jung writes the
# entries; Konstantina Olioumtsevits and Ekkehard Schnoor edit them, so they
# are editors on every surface that can express the distinction rather than
# co-authors. Keep export_terms.py DEFAULT_AUTHORS in step.
SCHOLAR_AUTHORS = ("Jung, Alexander",)
SCHOLAR_EDITORS = ("Olioumtsevits, Konstantina", "Schnoor, Ekkehard")
# The year the citation surfaces claim. Pinned, not date.today().year: the
# URL of a term page is stable, so a build in January must not turn the same
# entry into a different work by dating it a year later. Google Scholar
# merges versions on title + authors + year, and a year that drifts is one
# of the three keys drifting. Edit deliberately, never automatically.
PUB_YEAR = 2026
# The Springer reference work. It is a LIVING reference work: entries go
# online one at a time, each with its own versioned DOI, where the "-1"
# suffix is version 1 and a revision becomes "-2". Springer asks that the
# versioned DOI be cited, so that is what the surfaces below carry.
#
# SPRINGER_DOIS is a citation-pooling device, not decoration. Scholar models
# one work per page and merges the SpringerLink entry with the page here only
# when it can see they are the same work, so a key listed here puts its
# Springer DOI into citation_doi, into the BibTeX box (as @incollection, the
# form a citer copies) and into the JSON-LD sameAs. Without that the two
# accrue citations as two records, and the loser is the Springer one, which
# is the permanent, publisher-fed record. Read off Crossref 2026-11-01; add a
# row when an entry goes live (api.crossref.org/works?query.container-title=
# Dictionary+of+Applied+Machine+Learning lists what is registered).
#
# The table is DATA, in assets/springer_entries.json, not a literal here: it
# was a hand-kept dict and it drifted, missing kernelmethod for the three
# days between Springer registering that entry and anyone noticing. The JSON
# carries every entry that has been through proofs, with the entry number the
# proof was returned under and a flag for whether Crossref has it yet;
# scripts/check_springer_dois.py refreshes the flags and reports a title that
# disagrees with the proof, which is how a wrong entry number would surface.
SPRINGER_BOOK = "Dictionary of Applied Machine Learning"
SPRINGER_BOOK_DOI = "10.1007/978-981-92-2012-0"
SPRINGER_URL = f"https://link.springer.com/referencework/{SPRINGER_BOOK_DOI}"
SPRINGER_PUBLISHER = "Springer Nature Singapore"
SPRINGER_ISBN = "978-981-92-2012-0"
SPRINGER_YEAR = 2026
SPRINGER_MAP_FILE = os.path.join(ROOT, "assets", "springer_entries.json")


def _load_springer_entries():
    """{key: (doi, version)} for the entries Crossref has registered.

    An entry that is through proofs but not yet registered is carried in the
    JSON with registered false and skipped here: linking a DOI that does not
    resolve yet would publish a dead link on the one surface whose whole job
    is to be resolvable.
    """
    try:
        with open(SPRINGER_MAP_FILE, encoding="utf-8") as fh:
            data = json.load(fh)
    except (OSError, ValueError):
        return {}
    work = data.get("work_doi", SPRINGER_BOOK_DOI)
    out = {}
    for key, rec in data.get("entries", {}).items():
        if rec.get("registered"):
            # (doi, version, title, pages, date) -- the last three are what
            # the published record says about itself, carried so the page can
            # describe the same work in the same words; see scholar_head.
            out[key] = (f"{work}_{rec['number']}-{rec['version']}",
                        rec["version"], rec.get("title"), rec.get("pages"),
                        rec.get("published"))
    return out


SPRINGER_ENTRIES = _load_springer_entries()
SPRINGER_DOIS = {k: v[0] for k, v in SPRINGER_ENTRIES.items()}


def springer_doi(key):
    """The DOI of the entry's published version at SpringerLink, or None."""
    return SPRINGER_DOIS.get(key)


def springer_record(key):
    """{title, pages, date} of the published version, empty when unpublished.

    Scholar merges two records of one work by what they say about it, so for
    a registered entry the page's citation_* tags repeat SpringerLink's own
    title, page range and date rather than the course edition's. The visible
    page keeps the house spelling: the lower-case name is this dictionary's
    style, "Dataset" is how the publisher set it, and only the metadata has
    to agree with the publisher."""
    rec = SPRINGER_ENTRIES.get(key)
    if not rec:
        return {}
    return {"title": rec[2], "pages": rec[3], "date": rec[4]}


def artifact_checksums(terms_dir, key):
    """{filename: sha256} for the published artifacts of one term.

    The Springer entry DOI pins the prose, so a digest adds nothing there.
    It does add something for what Springer does not carry: the markdown and
    TeX exports, the demo script, the notebook, and the demo's CSV inputs.
    Those are what a reader re-runs rather than reads, and a truncated
    download or a stale mirror is the realistic failure. Hashing the files
    the site actually serves is what makes the digest checkable: a reader
    runs sha256sum on the download and compares.
    """
    out = {}
    for name in sorted(os.listdir(terms_dir)):
        stem, dot, ext = name.partition(".")
        if not dot or stem != key or ext not in ("md", "tex", "py", "ipynb"):
            continue
        path = os.path.join(terms_dir, name)
        if not os.path.isfile(path):
            continue
        h = hashlib.sha256()
        with open(path, "rb") as fh:
            for chunk in iter(lambda: fh.read(65536), b""):
                h.update(chunk)
        out[name] = h.hexdigest()
    return out


def springer_version(key):
    """The Springer version number of the entry, or None.

    The suffix after the hyphen in the entry DOI. A revision published by
    Springer increments it and the previous DOI keeps resolving, so this is
    the number that says which text a citation refers to.
    """
    rec = SPRINGER_ENTRIES.get(key)
    return rec[1] if rec else None
# Public companion repo on GitHub: notebook mirrors of the demos (Colab can
# only open notebooks hosted on GitHub or Drive, so the .ipynb served here
# is duplicated there), the mldict notation package, and the MCP server.
COMPANION_REPO = "alexjungaalto/dictionaryofml"
COMPANION_URL = f"https://github.com/{COMPANION_REPO}"
# Raw file host, for the one place a URL must resolve to the file itself
# rather than to its GitHub page: the `uv run <url>` install line of
# mcp.html. It cannot be a path on this site, since nginx proxies every
# /mcp* prefix to the MCP service.
COMPANION_RAW = f"https://raw.githubusercontent.com/{COMPANION_REPO}/main"
# The translation scripts the German method page names. sync_companion.py
# mirrors them into the companion's scripts/ folder, so the page can link
# each name to a file a reader can open (author's request, 2026-12-03).
TRANSLATION_SCRIPTS = ("translate_entries.py", "export_term_site.py",
                       "check_translation_page.py")


def script_link(name):
    """<a><code>scripts/name</code></a> into the companion's scripts/ mirror."""
    return (f'<a href="{COMPANION_URL}/blob/main/scripts/{name}" '
            f'rel="noopener"><code>scripts/{name}</code></a>')
ORCID = "https://orcid.org/0000-0001-7538-0990"
YOUTUBE_URL = "https://www.youtube.com/@alexjung111"
# Other places the SAME work appears. Google sees the Google Books record and
# the YouTube clips as separate entities from this site and ranks them ahead
# of it on the dictionary's own name; sameAs is what says they are one thing.
# Verified identifiers only. The Books volume id was read off the live search
# result and checked against its own page, which titles it "Dictionary of
# Applied Machine Learning - Alexander Jung, Ekkehard Schnoor, Konstantina
# Olioumtsevits"; a guessed id would assert a false identity.
GOOGLE_BOOKS_URL = ("https://books.google.com/books/about/"
                    "Dictionary_of_Applied_Machine_Learning.html?id=JLGT0QEACAAJ")
SAME_AS = [f"https://doi.org/{CONCEPT_DOI}", GOOGLE_BOOKS_URL,
           COMPANION_URL, YOUTUBE_URL]


def colab_url(key):
    return (f"https://colab.research.google.com/github/{COMPANION_REPO}"
            f"/blob/main/notebooks/{key}.ipynb")

FIG_PREAMBLE = r"""\documentclass[border=4pt]{standalone}
\usepackage{amsmath,amssymb,bm,graphicx}
\usepackage{algorithm,algpseudocode}
\usepackage{tikz}
\usepackage{pgfplots}
\pgfplotsset{compat=1.18}
\usepgfplotslibrary{groupplots,fillbetween}
% patterns: the hatched cells of iou's bitmaps and the postaction fills of
% exp3, featuremtx, gaussrv, hedge, interpretability, secureaggregation and
% spca. Missing here until 2026-12-08, while the master document and the
% per-term export preamble both had it, so a figure using a pattern failed
% to compile to SVG and the page silently fell back to an embedded PDF --
% the third preamble of the same family to be caught short of a library.
\usetikzlibrary{arrows.meta,positioning,calc,fit,backgrounds,matrix,shapes,
  shadows,intersections,trees,shapes.geometric,patterns}
\definecolor{darkgreen}{rgb}{0.0, 0.5, 0.0}
\definecolor{aaltoBlue}{RGB}{0, 51, 102}
\definecolor{pinegreen}{cmyk}{0.92,0,0.59,0.25}
\definecolor{royalblue}{cmyk}{1,0.50,0,0}
\definecolor{lavander}{cmyk}{0,0.48,0,0}
\definecolor{violet}{cmyk}{0.79,0.88,0,0}
\definecolor{lightblue}{RGB}{173, 216, 230}
\input{assets/ml_macros.tex}
\begin{document}
"""

CSS = """
  :root { color-scheme: light dark; }
  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto,
         Helvetica, Arial, sans-serif; max-width: 46rem; margin: 0 auto;
         padding: 3rem 1.5rem; line-height: 1.65; }
  h1 { font-size: 1.8rem; margin-bottom: .25rem; }
  h2 { font-size: 1.15rem; margin-top: 2.2rem; }
  .sub { color: #666; margin-top: 0; }
  .sub a { text-decoration: underline; text-underline-offset: .15em; }
  /* funding appears under the h1 on the landing page and inside the footer on
     every other page, so it carries its own colour and size. rem, not em, so
     it does not compound against the footer's own .85rem */
  .funding { color: #666; font-size: .85rem; margin: .6rem 0 1rem;
    line-height: 1.45; }
  /* landing page: acknowledgement text left, funder logos right. Both are
     flex items that wrap, so on a phone the logos drop below the text
     instead of squeezing it. */
  .fundrow { display: flex; flex-wrap: wrap; align-items: flex-start;
    justify-content: space-between; gap: 1rem 1.5rem; margin: .6rem 0 1.2rem; }
  .fundrow .funding { flex: 1 1 20rem; margin: 0; }
  /* two logos per row, so the third (Jane and Aatos Erkko Foundation) sits
     below the first two rather than stretching the strip across the whole
     column. A grid rather than a wrapping flex row because the break must
     not depend on how wide the logos happen to render. */
  .fundlogos { display: grid; grid-template-columns: repeat(2, auto);
    justify-content: start; justify-items: start; align-items: center;
    gap: .9rem; }
  .fundlogos img { height: 34px; width: auto; display: block; }
  .funding a { color: inherit; }
  .updated { color: #666; font-size: .85rem; margin: 0 0 .6rem; }
  .readiness { color: #666; font-size: .85rem; margin: 0 0 .6rem; }
  .readiness b { color: #555; font-weight: 600; }
  /* linters page: rule table and one card per checker */
  .lintrules { border-top: 1px solid rgba(128,128,128,.25); font-size: .92rem; }
  .lintgroup { font-weight: 600; margin: 1rem 0 .3rem; }
  .lintrow { display: grid; grid-template-columns: minmax(10rem, 16rem) 1fr;
    gap: .2rem 1.2rem; padding: .35rem 0;
    border-bottom: 1px solid rgba(128,128,128,.18); }
  @media (max-width: 40rem) { .lintrow { grid-template-columns: 1fr; } }
  h3.lintsec { margin-top: 2.4rem; font-size: 1.05rem; }
  .linter { margin: 1.2rem 0; padding-top: .8rem;
    border-top: 1px solid rgba(128,128,128,.25); }
  .linter h4 { margin: 0 0 .3rem; font-size: 1rem; }
  .linter p { margin: .35rem 0; font-size: .93rem; }
  .linter .lintdoc { font-weight: 600; }
  .linter .lintfacts { color: #888; font-size: .85rem; }
  .kind { font: 600 .7rem/1.4 -apple-system, BlinkMacSystemFont, "Segoe UI",
    Roboto, sans-serif; letter-spacing: .04em; text-transform: uppercase;
    padding: .1rem .45rem; border-radius: .3rem; margin-left: .4rem;
    vertical-align: middle; border: 1px solid rgba(128,128,128,.45); }
  .kind.llm { background: rgba(20,140,90,.14); }
  .kind.hybrid { background: rgba(200,140,20,.16); }
  /* People: portrait left, text right; the portrait keeps its aspect and
     drops above the text on a phone. */
  .person { display: flex; gap: 1.4rem; align-items: flex-start;
    margin: 1.8rem 0; padding-top: 1.2rem;
    border-top: 1px solid rgba(128,128,128,.25); }
  .person .portrait { flex: 0 0 180px; width: 180px; height: auto;
    border-radius: 6px; }
  .person h2 { margin-top: 0; }
  .person .sub { margin-bottom: .6rem; }
  .person .plinks { font-size: .9rem; }
  @media (max-width: 40rem) { .person { flex-direction: column; }
    .person .portrait { flex-basis: auto; } }
  a { color: #0066cc; text-decoration: none; }
  a:hover { text-decoration: underline; }
  ul.index { padding-left: 1.2rem; column-width: 16rem; column-gap: 2.5rem; }
  ul.index li { break-inside: avoid; }
  p.lead { font-size: 1.02rem; }
  figure { margin: 1.6rem 0; text-align: center; }
  figure img { max-width: 100%; height: auto; }
  figure.wide { overflow-x: auto; }
  figcaption { font-size: .85rem; color: #666; text-align: left;
               margin-top: .5rem; }
  figcaption a { text-decoration: underline; text-underline-offset: .15em; }
  object.pdf { width: 100%; height: 70vh; border: 1px solid #ccc;
               margin-top: 1rem; }
  pre.cite { background: rgba(128,128,128,.12); padding: .8rem 1rem;
             overflow-x: auto; font-size: .8rem; border-radius: 4px; }
  p.pubversion { margin: .2rem 0 .6rem; font-size: .95rem;
                 border-left: 3px solid rgba(128,128,128,.45);
                 padding-left: .7rem; }
  p.mtnote { margin: 1.6rem 0 .4rem; font-size: .95rem; font-weight: 600;
             border: 1px solid rgba(128,128,128,.5); border-radius: 4px;
             padding: .7rem .8rem; }
  h3.cell { font: 600 .82rem/1.4 ui-monospace, SFMono-Regular, Menlo, monospace;
    letter-spacing: .04em; text-transform: none; margin: 2rem 0 .3rem; }
  h3.cell a { text-decoration: none; }
  p.celldoc { margin: .1rem 0 .5rem; opacity: .78; font-size: .95rem; }
  pre.out { background: rgba(20,140,90,.10); padding: .7rem 1rem;
    border-left: 3px solid rgba(20,140,90,.55); overflow-x: auto;
    font-size: .86rem; margin: .35rem 0 0; }
  p.hasdemo { position: relative; }
  a.demotag { position: absolute; left: 100%; top: .2rem; margin-left: .9rem;
    white-space: nowrap;
    font: 600 .72rem/1.5 ui-monospace, SFMono-Regular, Menlo, monospace;
    padding: .1rem .45rem; border: 1px solid rgba(128,128,128,.45);
    border-radius: .3rem; text-decoration: none; }
  a.demotag:hover { border-color: currentColor; }
  /* no margin to sit in on a narrow screen: fall back to a line of its own */
  @media (max-width: 62rem) {
    p.hasdemo { position: static; }
    a.demotag { position: static; display: inline-block;
      margin: 0 0 .3rem; }
  }
  pre.code { background: rgba(128,128,128,.10); padding: .9rem 1rem;
             overflow-x: auto; font-size: .78rem; line-height: 1.45;
             border-radius: 4px; }
  p.runbox { background: rgba(128,128,128,.10); padding: .7rem 1rem;
             border-radius: 4px; font-size: .9rem; }
  /* List of Symbols: one grid row per symbol; the symbol column takes its
     natural width up to a cap, the description the rest. On a phone the
     description drops below the symbol instead of squeezing beside it. */
  .symrow { display: grid; grid-template-columns: minmax(6rem, 14rem) 1fr;
    gap: .2rem 1.2rem; padding: .55rem 0;
    border-top: 1px solid rgba(128,128,128,.25); }
  .symrow .sym { overflow-x: auto; }
  .symrow .symdesc p { margin: 0 0 .4rem; }
  .symrow .symdesc p:last-child { margin-bottom: 0; }
  .symrow .synsee { font-size: .88rem; color: #888; }
  @media (max-width: 40rem) { .symrow { grid-template-columns: 1fr; } }
  ol.refs { font-size: .9rem; padding-left: 1.4rem; }
  ol.refs a.doi { overflow-wrap: anywhere; }
  .synsee { font-size: .95rem; }
  /* term-page junction: the page is the landing page for nearly every
     visitor (GoAccess, Oct 2026: 1.3 term pages per visit, next to no
     home-page entries), so the demo, the PDF, the citation and the See-also
     terms sit in the first screen rather than at the end. */
  .toolrow { display: flex; flex-wrap: wrap; gap: .5rem .6rem;
    align-items: center; margin: .6rem 0 .4rem; }
  a.btn { display: inline-block; padding: .35rem .8rem; border-radius: .4rem;
    border: 1px solid rgba(128,128,128,.45); font-size: .9rem;
    text-decoration: none; }
  a.btn:hover, button.btn:hover { border-color: currentColor; text-decoration: none; }
  button.btn { font: inherit; color: inherit; background: none; cursor: pointer;
    display: inline-block; padding: .35rem .8rem; border-radius: .4rem;
    border: 1px solid rgba(0,0,0,.18); }
  button.btn[aria-pressed="true"] { border-color: currentColor; font-weight: 600; }
  a.btn.demo { background: rgba(20,140,90,.14); font-weight: 600; }
  .toolrow .minor { color: #888; font-size: .85rem; }
  figure.abstractaudio { margin: .6rem 0 1rem; }
  figure.abstractaudio audio { display: block; width: 100%; max-width: 32rem; }
  figure.abstractaudio figcaption { margin-top: .3rem; }
  .chips { margin: .3rem 0 1rem; font-size: .9rem; line-height: 2; }
  .chips .lbl { color: #666; margin-right: .3rem; }
  a.chip { display: inline-block; padding: 0 .55rem; margin: 0 .15rem .15rem 0;
    border-radius: 999px; border: 1px solid rgba(128,128,128,.4);
    text-decoration: none; line-height: 1.6; }
  a.chip:hover { border-color: currentColor; }
  /* lecture clip: the YouTube icon alone, in the tool row; title and
     notation note in the tooltip */
  a.ytbtn { display: inline-flex; align-items: center; padding: .3rem .45rem;
    border-radius: .4rem; border: 1px solid rgba(128,128,128,.45); line-height: 0; }
  a.ytbtn:hover { border-color: currentColor; }
  a.ytbtn svg.yt { width: 20px; height: 20px; }
  /* search over search.json, loaded on first focus */
  .search { position: relative; margin: .4rem 0 .8rem; max-width: 28rem; }
  .search input { width: 100%; box-sizing: border-box; padding: .4rem .6rem;
    font: inherit; border: 1px solid rgba(128,128,128,.45);
    border-radius: .4rem; background: transparent; color: inherit; }
  .search ul { position: absolute; left: 0; right: 0; z-index: 5; margin: 0;
    padding: .2rem 0; list-style: none; background: Canvas; color: CanvasText;
    border: 1px solid rgba(128,128,128,.45); border-radius: .4rem;
    box-shadow: 0 4px 14px rgba(0,0,0,.12); }
  .search li a { display: block; padding: .3rem .7rem; text-decoration: none; }
  .search li a:hover, .search li a:focus { background: rgba(128,128,128,.15); }
  .search li .hook { display: block; color: #888; font-size: .8rem;
    white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  ul.index a.demomark { font: 600 .68rem/1.4 ui-monospace, SFMono-Regular,
    Menlo, monospace; padding: 0 .3rem; margin-left: .35rem;
    border: 1px solid rgba(128,128,128,.45); border-radius: .3rem;
    text-decoration: none; opacity: .8; vertical-align: middle; }
  ul.index a.demomark:hover { opacity: 1; border-color: currentColor; }
  /* a displayed equation wider than a phone screen scrolls inside its own
     box instead of widening the page */
  mjx-container[display="true"] { overflow-x: auto; overflow-y: hidden;
    max-width: 100%; }
  /* the demo's output figure on the term page: a thumbnail-sized plate */
  figure.demopreview { margin: 1rem 0 1.4rem; }
  figure.demopreview img { max-height: 17rem; width: auto; max-width: 100%; }
  /* demos index: one card per demo, thumbnails in a wrapping grid */
  .demogrid { display: grid; grid-template-columns: repeat(auto-fill,
    minmax(13rem, 1fr)); gap: 1.2rem 1.4rem; padding: 0; list-style: none; }
  .demogrid li { break-inside: avoid; }
  .demogrid img { width: 100%; height: auto; display: block;
    border: 1px solid rgba(128,128,128,.25); border-radius: 4px; }
  .demogrid .dname { display: block; font-weight: 600; margin: .4rem 0 .1rem; }
  .demogrid .dpurpose { font-size: .85rem; color: #888; margin: 0 0 .2rem; }
  .demogrid .dlinks { font-size: .82rem; }
  /* start-here: numbered reading path, one block per stage */
  ol.path { padding-left: 1.4rem; }
  ol.path > li { margin: 1.1rem 0; }
  ol.path .stage { font-weight: 600; }
  ol.path .note { color: #888; font-size: .9rem; margin: .1rem 0 .3rem; }
  footer a { text-decoration: underline; text-underline-offset: .15em; }
  footer { margin-top: 3rem; font-size: .85rem; color: #666;
           border-top: 1px solid #ddd; padding-top: 1rem; }
  @media (prefers-color-scheme: dark) { figure img, .demogrid img {
    background: #fff; padding: 6px; border-radius: 4px; }
    /* funder logos are supplied on a light ground and several are dark-ink
       wordmarks, so they need the same white plate the figures get */
    .fundlogos img { background: #fff; padding: 4px; border-radius: 3px; } }
"""

FEEDBACK_EMAIL = "contact@dictionaryofml.org"

def footer_html(funding=True):
    """The footer. On a term page the funding acknowledgement is its last
    block, after the invitation to send corrections -- under the term name it
    would stand between the reader and the entry. The landing page prints it
    under the title instead, and passes funding=False so it is not shown
    twice."""
    return (f'<footer>Maintained by <a href="{ORCID}" rel="author">'
          f'{AUTHOR}</a>, Aalto University · '
          f'<a href="/people.html">people</a> · '
          f'ISBN {ISBN} · DOI <a href="https://doi.org/{CONCEPT_DOI}">'
          f'{CONCEPT_DOI}</a> · CC\u00a0BY\u00a04.0 · course edition, distinct from '
          f'the copyrighted Springer <em>Dictionary of Applied Machine '
          f'Learning</em><br>'
          f'Corrections and suggestions are welcome: '
          f'<a href="mailto:{FEEDBACK_EMAIL}?subject='
          f'Dictionary%20of%20Applied%20ML">{FEEDBACK_EMAIL}</a>'
          f'{funding_html() if funding else ""}</footer>')



# ------------------------------------------------------------------- funding
# Project identifiers taken from the project records, not from filenames: the
# Aalto internal codes (212000 for FLAIG, 700276 for the Erkko grant) are NOT
# the funders' numbers, and 212000 was nearly published as one. Business
# Finland's record number appears on the Co-Research interim report,
# 7360/31/2023; the Research Council decision number 363624 appears on the
# grant correspondence and on the application file. The Erkko decision number
# A835 and its project title come from the funder's own record on research.fi,
# supplied by the author -- NOT from the Aalto code 700276 that names every
# file in the folder, which is the same trap 212000 set for FLAIG.
#
# Links go to the funder's record where one is reachable. research.fi keys its
# project pages by an internal id rather than by the decision number and its
# search is a JS app, so a record cannot be resolved from a decision number
# alone; where none is at hand the agency home page is used and the identifier
# is given in the text for anyone looking the award up.
#
# The last field names a logo file in assets/. A funder whose file is absent
# contributes no image and is acknowledged by the text alone, so the strip
# never shows a broken image and adding a logo later needs no code change.
# The logos are the funders' trademarks: they are reproduced to acknowledge
# the grants, and the site's CC BY 4.0 does not extend to them.
FUNDING = [
    ("Forward-Looking AI Governance in Banking and Insurance (FLAIG)",
     "Business Finland", "record no. 7360/31/2023",
     "https://www.businessfinland.fi/en/", "businessfinland_logo.png"),
    ("A Mathematical Theory of Trustworthy Federated Learning",
     "Research Council of Finland", "decision no. 363624",
     "https://www.aka.fi/en/", "rcf_logo.png"),
    ("A Mathematical Theory of Federated Learning (TRUST-FELT)",
     "Jane and Aatos Erkko Foundation", "decision no. A835",
     "https://research.fi/en/results/funding/81021", "erkko_logo.png"),
]

ASSETS_DIR = os.path.join(ROOT, "assets")


def funding_logo_files():
    """[(agency, url, filename)] for the funders whose logo file exists."""
    return [(agency, url, fn) for _, agency, _, url, fn in FUNDING
            if fn and os.path.exists(os.path.join(ASSETS_DIR, fn))]


def funding_logos_html(prefix=""):
    """The logo strip, or "" when no logo file is present."""
    items = funding_logo_files()
    if not items:
        return ""
    imgs = "".join(
        f'<a href="{url}" rel="noopener">'
        f'<img src="{prefix}assets/{fn}" alt="{html.escape(agency)}" '
        f'loading="lazy"></a>'
        for agency, url, fn in items)
    return f'<div class="fundlogos">{imgs}</div>'


def funding_html():
    """The funding line, identical on the index and on every term page."""
    items = []
    for project, agency, ident, url, _logo in FUNDING:
        tail = f", {ident}" if ident else ""
        items.append(f'<em>{html.escape(project)}</em> '
                     f'(<a href="{url}" rel="noopener">'
                     f'{html.escape(agency)}</a>{html.escape(tail)})')
    return ('<p class="funding">Supported by ' + "; ".join(items) + ".</p>")


# --------------------------------------------------------------- pipeline xlsx
def xlsx_term_names():
    """First-column values of TermsSpringer.xlsx (skipping the header row)."""
    z = zipfile.ZipFile(XLSX)
    sheet = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
    strings = []
    if "xl/sharedStrings.xml" in z.namelist():
        ss = z.read("xl/sharedStrings.xml").decode("utf-8")
        strings = [re.sub(r"<.*?>", "", s)
                   for s in re.findall(r"<si>(.*?)</si>", ss, re.S)]
    names = []
    for rnum, rxml in re.findall(r'<row[^>]*r="(\d+)"[^>]*>(.*?)</row>',
                                 sheet, re.S):
        if int(rnum) == 1:
            continue
        m = re.search(r'<c ([^>]*?)>(?:<is><t[^>]*?>(.*?)</t></is>'
                      r'|<v>(.*?)</v>)</c>', rxml)
        if not m:
            continue
        attrs, inline, v = m.groups()
        if inline is not None:
            names.append(html.unescape(inline))
        elif v is not None and 't="s"' in attrs and strings:
            names.append(html.unescape(strings[int(v)]))
    return names


def norm(name):
    return re.sub(r"\s+", " ", re.sub(r"\([^)]*\)", " ", name).strip().lower())


def terms_txt_scores():
    """key -> readiness score (0-100) from terms.txt; see
    scripts/update_readiness.py for how the score is computed."""
    scores = {}
    for line in open(TERMS_TXT, encoding="utf-8"):
        m = re.match(r"\[IN DRAFT\]\s+\[\s*(\d+)/100\]\s+.*\(([A-Za-z0-9]+)\)\s*$", line)
        if m:
            scores[m.group(2)] = int(m.group(1))
    return scores


def terms_txt_map():
    mapping = {}
    for line in open(TERMS_TXT, encoding="utf-8"):
        m = re.match(r"\[(?:IN DRAFT|TO ADD)\]\s+(?:\[[^\]]*\]\s+)?(.*)\s+"
                     r"\(([a-zA-Z0-9]+)\)\s*$", line)
        if m:
            mapping[norm(m.group(1))] = m.group(2)
    return mapping


# ----------------------------------------------------------- glossary entries
def field(body, fname):
    """Value of  fname={...}  with balanced braces, or ''."""
    m = re.search(r"(?<![a-zA-Z])" + fname + r"\s*=\s*\{", body)
    if not m:
        return ""
    depth, i = 1, m.end()
    while i < len(body) and depth:
        depth += {"{": 1, "}": -1}.get(body[i], 0)
        i += 1
    return body[m.end():i - 1].strip()


_SPOKEN_MARK = re.compile(r"@@SPK(\d+)@@")


# words after which a following "the ..." is not an apposition but the
# object or the subject itself: a preposition, a conjunction, an auxiliary,
# a determiner, or the "Let" that opens a definition
_NO_APPOSITION = {
    "of", "for", "by", "with", "to", "in", "on", "at", "from", "into", "onto",
    "over", "under", "between", "among", "against", "about", "across",
    "through", "within", "without", "than", "as", "and", "or", "but", "nor",
    "that", "which", "where", "when", "while", "if", "let", "be", "is", "are",
    "was", "were", "been", "being", "gives", "give", "yields", "returns",
    "the", "a", "an", "its", "their", "his", "her", "our", "your", "this",
    "these", "those", "both", "each", "every", "all", "any", "some", "no",
    "not", "then", "so", "thus", "hence", "also", "only", "just", "up",
}


def spoken_tex(tex, entries):
    """plain_tex, with the mathematics read as words instead of symbols.

    The `description` of a terms.json record transliterates inline math
    ("$\\featurevec^{(\\sampleidx)}$" -> "x(r)") and keeps a display as raw
    TeX, which is the right trade for a human skimming the field and the
    wrong one for the machine readers that are its actual audience: 116 of
    the published records carry at least one collapsed span. This renders
    the same prose with every span spoken through scripts/speech_forms.py,
    whose table is built on the book's own macros, so the field reads "the
    r-th feature vector" where the transliteration reads "x(r)".

    Each span is held aside with its delimiters BEFORE plain_tex runs,
    because plain_tex is what numbers the float references, renders the
    citations and flattens the \\gls links, and it would transliterate the
    math away before this function could see it. A span inside a figure is
    held too and then vanishes with the figure, which is correct: a float's
    TeX is drawn, not read.
    """
    held = []

    def hold(m):
        held.append(m.group(0))
        return f" @@SPK{len(held) - 1}@@ "

    def hold_math(chunk):
        chunk = re.sub(r"\\begin\{(equation\*?|align\*?|gather\*?|multline\*?)\}"
                       r".*?\\end\{\1\}", hold, chunk, flags=re.S)
        chunk = re.sub(r"\\\[.*?\\\]", hold, chunk, flags=re.S)
        chunk = re.sub(r"(?<!\\)\$\$.*?\$\$", hold, chunk, flags=re.S)
        return re.sub(r"(?<!\\)(?<!\$)\$(?!\$)[^$]+\$", hold, chunk)

    # A float is left exactly as it is, markers and all: plain_tex numbers
    # the floats before dropping them, so "Fig.~\\ref{}" can become "Fig. 1",
    # and a marker inside one stopped it from recognizing the float at all
    # (deepnet, featlearn, onlinelearning, randomexperiment published a raw
    # \\begin{figure} into the spoken field on the first run).
    pieces, pos = [], 0
    for m in re.finditer(r"\\begin\{(figure|table|algorithm)\*?\}.*?"
                         r"\\end\{\1\*?\}", tex, re.S):
        pieces.append(hold_math(tex[pos:m.start()]))
        pieces.append(m.group(0))
        pos = m.end()
    pieces.append(hold_math(tex[pos:]))
    t = "".join(pieces)
    out = plain_tex(t, entries)
    # The book names a symbol in apposition to its noun ("a learned
    # \\gls{hypothesis} $\\learnthypothesis$"), and speaking the symbol as
    # its own phrase then says the noun twice: "a learned hypothesis the
    # learned hypothesis". Where the words just said already name the
    # concept, the span is silent, which is what a lecturer does.
    speech = _speech_forms()
    parts, pos = [], 0
    for m in _SPOKEN_MARK.finditer(out):
        parts.append(out[pos:m.start()])
        pos = m.end()
        phrase = speech.speak_span(held[int(m.group(1))])
        bare = re.sub(r"^(?:the|a|an)\s+", "", phrase).lower()
        before = "".join(parts).rstrip().rstrip(",").lower()
        head = bare.split()[-1] if bare else ""
        # the whole phrase just said, or its head noun ("the hypothesis
        # $\\learnthypothesis$" -> "the hypothesis the learned hypothesis")
        if bare and (before.endswith(bare)
                     or (len(head) > 3 and re.match(r"^(?:the|a|an)\s", phrase)
                         and before.endswith(head))):
            continue
        # The span may carry more than the symbol ("the \\gls{trainset}
        # $\\trainset = \\{\\ldots\\}$"): then only its leading noun phrase is
        # the apposition, and the rest is new.
        m2 = re.match(r"^(?:the|a|an)\s+(.+?)\s+(in|of|equals|from|to|at|over|"
                      r"under|with|on|is)\b(.*)$", phrase, re.S)
        if m2 and (before.endswith(m2.group(1).lower())
                   or (len(m2.group(1).split()[-1]) > 3
                       and before.endswith(m2.group(1).split()[-1].lower()))):
            parts.append(", " + m2.group(2) + m2.group(3))
            continue
        # an apposition that does add something ("the model $\\hypospace$")
        # is spoken as one, with the comma a reader would pause on. Only
        # after a noun, though: the symbol is the subject or an object after
        # a function word just as often, and the comma then breaks the
        # sentence. "Let $\\truelabel$ be a real-valued \\gls{rv}" was
        # spoken "Let, the label be ...", and "the variance of
        # $\\truelabel$" as "the variance of, the label" (1765 places over
        # the published entries, author, 2026-12-21).
        tail = re.search(r"([A-Za-z]+)\s*$", "".join(parts).rstrip())
        if (parts and tail and tail.group(1).lower() not in _NO_APPOSITION
                and re.match(r"^(?:the|a|an)\s", phrase)):
            parts.append(", ")
        parts.append(phrase)
    parts.append(out[pos:])
    text = "".join(parts)
    text = re.sub(r"\s+([,.;:)])", r"\1", text)
    # "$k$-means" put a space where the compound binds: the span becomes a
    # word and the hyphen belongs to it, "k -means" (author, 2026-12-21).
    # A minus never reaches here as a hyphen, it is the word "minus".
    text = re.sub(r"(?<=\w)\s+-(?=\w)", "-", text)
    text = re.sub(r"\(\s+", "(", text)
    return re.sub(r"\s{2,}", " ", text).strip()


_SPEECH = None


def _speech_forms():
    """scripts/speech_forms.py, imported on first use (stdlib only)."""
    global _SPEECH
    if _SPEECH is None:
        import speech_forms
        _SPEECH = speech_forms
    return _SPEECH


_GLOSSARY = None


def glossary_entries():
    """Every \newglossaryentry of the chapter files, parsed once a build.

    The parse walks all nine chapter files, so it is not free, and it was
    being repeated per published entry once the spoken script started
    asking for it: a full build went from minutes to 80 of them
    (2026-12-21). The chapter files do not change while a build runs, so
    one parse is one parse. Callers read the dict and never write to it.
    """
    global _GLOSSARY
    if _GLOSSARY is None:
        _GLOSSARY = _parse_glossary_entries()
    return _GLOSSARY


def _parse_glossary_entries():
    entries = {}
    for ch in CHAPTER_GLOB:
        src = open(os.path.join(ROOT, ch), encoding="utf-8").read()
        for m in re.finditer(r"\\newglossaryentry\{([\w-]+)\}", src):
            key, start = m.group(1), m.end()
            nxt = re.search(r"\\newglossaryentry\{", src[start:])
            body = src[start:start + nxt.start()] if nxt else src[start:]
            entries[key] = {
                "name": field(body, "name"),
                "first": field(body, "first") or field(body, "name"),
                "text": field(body, "text") or field(body, "name"),
                "plural": field(body, "plural"),
                "firstplural": field(body, "firstplural"),
                "abstract": field(body, "abstract"),
                "description": field(body, "description"),
            }
    return entries


_UPDATED = {}
_DEMO_UPDATED = {}


def last_updated(key):
    """The date the ENTRY last changed, as YYYY-MM-DD, or None.

    Not the build date: every page is rewritten on every run, so a build stamp
    would claim each term was updated today. `git log -L` restricts the history
    to the entry's own line span inside its chapter file, so a term is dated by
    the commit that last touched that term. Returns None outside a git checkout
    or for an entry with no commit yet, and the caller then omits the line
    rather than printing a date it cannot support."""
    if key in _UPDATED:
        return _UPDATED[key]
    _UPDATED[key] = None
    for ch in CHAPTER_GLOB:
        path = os.path.join(ROOT, ch)
        src = open(path, encoding="utf-8").read()
        m = re.search(r"\\newglossaryentry\{" + re.escape(key) + r"\}", src)
        if not m:
            continue
        nxt = re.search(r"\\newglossaryentry\{", src[m.end():])
        end_off = m.end() + nxt.start() if nxt else len(src)
        start = src[:m.start()].count("\n") + 1
        end = start + src[m.start():end_off].count("\n")
        try:
            out = subprocess.run(
                ["git", "log", "-1", "--no-patch", "--format=%cs",
                 f"-L{start},{end}:{ch}"],
                cwd=ROOT, capture_output=True, text=True, timeout=30)
        except (OSError, subprocess.SubprocessError):
            break
        if out.returncode == 0 and out.stdout.strip():
            _UPDATED[key] = out.stdout.strip().splitlines()[0].strip()
        break
    return _UPDATED[key]


def page_source_last_updated(func_name, *extra_paths):
    """The date a generated page's SOURCE last changed, or None.

    A page such as how-it-is-made.html or the German method page has no
    file of its own: it is a function of this script, plus for the German
    page the pipeline manifest of scripts/translate_entries.py, whose every
    change the page must reflect. So the stamp is the latest of the last
    commit touching that function's line span (git log -L, as last_updated
    does for a term) and the last commit touching each extra path. Not the
    build date, for the same reason as last_updated(): the page is rewritten
    on every run. None outside a git checkout, and the caller then omits the
    line rather than printing a date it cannot support."""
    me = os.path.abspath(__file__)
    try:
        src = open(me, encoding="utf-8").read()
    except OSError:
        return None
    m = re.search(r"^def " + re.escape(func_name) + r"\(", src, re.M)
    if not m:
        return None
    nxt = re.search(r"^def ", src[m.end():], re.M)
    start = src[:m.start()].count("\n") + 1
    end = start + src[m.start():m.end() + (nxt.start() if nxt else 0)].count("\n")
    argvs = [["git", "log", "-1", "--no-patch", "--format=%cs",
              f"-L{start},{end}:{os.path.relpath(me, ROOT)}"]]
    argvs += [["git", "log", "-1", "--format=%cs", "--", path]
              for path in extra_paths]
    dates = []
    for argv in argvs:
        try:
            out = subprocess.run(argv, cwd=ROOT, capture_output=True,
                                 text=True, timeout=30)
        except (OSError, subprocess.SubprocessError):
            return None
        if out.returncode == 0 and out.stdout.strip():
            dates.append(out.stdout.strip().splitlines()[0].strip())
    return max(dates) if dates else None


def german_method_last_updated():
    return page_source_last_updated(
        "german_method_page", os.path.join("scripts", "translate_entries.py"))


def demo_last_updated(key):
    """The date the Python demo last changed, as YYYY-MM-DD, or None.

    As for term pages, use the source's Git history instead of the build date.
    The demo page is therefore dated by pythondemos/<key>.py, even though it
    is regenerated on every site build.  Omit the date outside a Git checkout
    or when the demo has not yet been committed.
    """
    if key in _DEMO_UPDATED:
        return _DEMO_UPDATED[key]
    _DEMO_UPDATED[key] = None
    relpath = os.path.join("pythondemos", f"{key}.py")
    if not os.path.exists(os.path.join(ROOT, relpath)):
        return None
    try:
        out = subprocess.run(
            ["git", "log", "-1", "--format=%cs", "--", relpath],
            cwd=ROOT, capture_output=True, text=True, timeout=30)
    except (OSError, subprocess.SubprocessError):
        return None
    if out.returncode == 0 and out.stdout.strip():
        _DEMO_UPDATED[key] = out.stdout.strip().splitlines()[0].strip()
    return _DEMO_UPDATED[key]


def key_chapter():
    """{key: chapter file} — the chapter a term lives in, which is what the
    Baukasten curation groups new terms by."""
    out = {}
    for ch in CHAPTER_GLOB:
        src = open(os.path.join(ROOT, ch), encoding="utf-8").read()
        for m in re.finditer(r"\\newglossaryentry\{([\w-]+)\}", src):
            out[m.group(1)] = ch
    return out


# -------------------------------------------------------------- bib formatting
_BIB_STRINGS = {}


def split_authors(authors):
    """Surnames from a BibTeX author field.

    A brace group is one name that BibTeX must not take apart, which is how
    corporate authors are written: "{Finnish Meteorological Institute}" is a
    single author whose whole name is the surname, not a Mr Institute with
    two forenames. Splitting on " and " or taking the last word mangles those
    (and "{Department of Industry, Science, Energy and Resources}" would even
    become two authors), so brace groups are kept whole and the separator is
    only honoured at brace depth zero.
    """
    parts, buf, depth = [], [], 0
    i = 0
    while i < len(authors):
        c = authors[i]
        if c == "{":
            depth += 1
        elif c == "}":
            depth = max(0, depth - 1)
        if depth == 0 and authors[i:i + 5].lower() == " and " :
            parts.append("".join(buf))
            buf = []
            i += 5
            continue
        buf.append(c)
        i += 1
    parts.append("".join(buf))
    out = []
    for a in parts:
        a = a.strip()
        if not a:
            continue
        if a.startswith("{") and a.endswith("}"):
            out.append(a[1:-1].strip())        # corporate author, kept whole
        elif "," in a:
            out.append(a.split(",")[0].strip())
        else:
            out.append(a.split()[-1])
    return out


_BIB_CACHE = {}


def shared_bib():
    """The parsed bib, cached, for the text exports: plain_tex renders
    \\citet by author name and so needs the same data the term pages use."""
    if not _BIB_CACHE:
        _BIB_CACHE.update(parse_bib())
    return _BIB_CACHE


def parse_bib():
    """{key: {surnames, year, title, venue}} — minimal BibTeX reader."""
    src = open(BIB, encoding="utf-8").read()
    # @string{mcgraw = {McGraw-Hill}} — abbreviations used as bare field
    # values. export_terms.py resolves them; without the same table this
    # reader published the token instead of the publisher.
    global _BIB_STRINGS
    _BIB_STRINGS = {sm.group(1).lower(): sm.group(2).strip()
                    for sm in re.finditer(
                        r"@string\{(\w+)\s*=\s*"
                        r"\{((?:[^{}]|\{[^{}]*\})*)\}\s*\}", src,
                        re.IGNORECASE)}
    out = {}
    for m in re.finditer(r"@\w+\s*\{\s*([^,\s]+)\s*,", src):
        key, start = m.group(1), m.end()
        if key.lower().startswith("string"):
            continue
        depth, i = 1, start
        while i < len(src) and depth:
            depth += {"{": 1, "}": -1}.get(src[i], 0)
            i += 1
        body = src[start:i - 1]
        f = {}
        for fm in re.finditer(r"(\w+)\s*=\s*", body):
            fn, j = fm.group(1).lower(), fm.end()
            if j < len(body) and body[j] in "{\"":
                close, d, k = ("}" if body[j] == "{" else "\""), 1, j + 1
                while k < len(body) and d:
                    if body[j] == "{":
                        d += {"{": 1, "}": -1}.get(body[k], 0)
                    else:
                        d -= body[k] == "\""
                    k += 1
                f[fn] = body[j + 1:k - 1]
            else:
                # A bare value is a BibTeX @string macro reference, e.g.
                # "publisher = mcgraw". Taking the token verbatim publishes
                # "mcgraw" where the PDF export, which resolves the table,
                # publishes "McGraw-Hill".
                raw = re.match(r"[^,\n]*", body[j:]).group(0).strip()
                f[fn] = _BIB_STRINGS.get(raw.lower(), raw)
        authors = f.get("author", "")
        # TeX-escaped punctuation of a .bib field ("Chapman \\& Hall",
        # "Computational Statistics \\& Data Analysis") is text here, not
        # TeX: the term pages, the markdown and llms-full.txt printed the
        # backslash (daily review 2026-10-28: kfoldcv, bootstrap,
        # explanation, xaiterm).
        def untex(t):
            # Font and text wrappers keep their content and lose the command:
            # the bib keeps "vol. 2" upright in the book's italic titles with
            # \textnormal{, vol. 2}, which the site's reference list printed
            # verbatim (daily review 2026-11-04, onlinelearning). Looped, so a
            # wrapper inside a wrapper unwraps too.
            for _ in range(3):
                t = re.sub(r"\\(?:textnormal|textrm|textit|textbf|textsc|"
                           r"texttt|textsf|emph|mbox)\s*\{([^{}]*)\}", r"\1", t)
            # Zero-argument text symbols: the bib writes "Foundations and
            # Trends{\textregistered}", debrace drops the braces, and the
            # command itself reached the reference list verbatim (published
            # site review 2026-11-10, tee). The lookahead keeps the match
            # from stopping inside a longer command name, and an empty
            # argument group ("\textregistered{}") is absorbed too.
            for cmd, ch in (("textregistered", "\u00ae"),
                            ("texttrademark", "\u2122"),
                            ("textcopyright", "\u00a9"),
                            ("textdegree", "\u00b0"),
                            ("textbullet", "\u2022"),
                            ("textemdash", "\u2014"),
                            ("textendash", "\u2013")):
                t = re.sub(r"\\" + cmd + r"(?![A-Za-z])(?:\{\})?", ch, t)
            # LaTeX control space, as the bib abbreviates venues
            # ("Proc.\ Int.\ Conf.\ Machine Learning"). None of the
            # entries carrying one is published yet, so this is a guard
            # rather than a fix for a live page.
            t = re.sub(r"\\(?=\s)", "", t)
            for esc, ch in (("\\&", "&"), ("\\%", "%"), ("\\_", "_"),
                            ("\\#", "#"), ("\\$", "$")):
                t = t.replace(esc, ch)
            return t
        surnames = [untex(debrace(deaccent(s)))
                    for s in split_authors(authors)]
        # BibTeX writes an abridged author list as "A and B and others",
        # where "others" is the convention for et al. and not a surname:
        # the transformer page cited "Grattafiori and others, 2024" in
        # English and "Grattafiori und others" in German (relay #114,
        # finding 4). Six entries of the bib are written that way. Marking
        # the list abridged is enough, since cite_names already prints
        # "et al." for three or more authors.
        if surnames and surnames[-1].strip().lower().rstrip(".") in ("others", "et al"):
            surnames = surnames[:-1]
            while len(surnames) < 3:
                surnames.append(ET_AL)
        year = re.search(r"\d{4}", f.get("year", "") or f.get("date", "") or "")
        out[key] = {
            "surnames": surnames,
            "year": year.group(0) if year else "n.d.",
            "title": untex(debrace(deaccent(f.get("title", "")))),
            "venue": untex(debrace(deaccent(f.get("journal", "")
                                            or f.get("booktitle", "")
                                            or f.get("publisher", "")))),
            "link": entry_link(f),
        }
    return out


def entry_link(f):
    """Resolve a BibTeX entry to one canonical URL, or None.

    DOIs are recorded three inconsistent ways in Literature.bib — a proper
    `doi` field, a `note = {doi: ...}`, and a `url` already pointing at
    doi.org — so all three are normalised to https://doi.org/<doi>.
    Failing that, an arXiv `eprint` becomes an arxiv.org/abs link, and
    otherwise a plain `url` is used as it stands.  A DOI is preferred over a
    publisher or repository URL because it is the stable identifier.
    """
    def clean(v):
        return re.sub(r"[{}\s]+", "", re.sub(r"\\[a-zA-Z]+|\\", "", v or ""))

    doi = clean(f.get("doi", ""))
    if not doi:                                   # note = {doi: 10.xxxx/yyyy}
        m = re.search(r"doi:?\s*(10\.\S+)", f.get("note", "") or "", re.I)
        doi = clean(m.group(1)) if m else ""
    if not doi:                                   # url = {https://doi.org/10.x}
        m = re.search(r"doi\.org/(10\.\S+)", f.get("url", "") or "", re.I)
        doi = clean(m.group(1)) if m else ""
    doi = doi.removeprefix("https://doi.org/").removeprefix("http://doi.org/")
    doi = doi.rstrip(".,;")
    if doi.startswith("10."):
        return "https://doi.org/" + doi

    eprint = clean(f.get("eprint", ""))
    if eprint and "arxiv" in (f.get("archiveprefix", "") or "").lower():
        return "https://arxiv.org/abs/" + eprint

    url = clean(f.get("url", ""))
    return url if url.startswith("http") else None


def debrace(s):
    """BibTeX case-protection braces -> plain text: '{R}eal' -> 'Real',
    '{McGraw-Hill}' -> 'McGraw-Hill', '{Brier}, Glenn' -> 'Brier, Glenn'.
    Only protective braces are dropped — a pair that is TeX syntax stays:
    one inside math ($a_{1}$) or one forming a command argument
    (\\textnormal{...}), both load-bearing for the client-side rendering."""
    out, keep, math = [], [], False
    for i, ch in enumerate(s):
        if ch == "$":
            math = not math
            out.append(ch)
        elif ch == "{":
            arg = math or bool(re.search(r"\\[A-Za-z]+\s*$", s[:i]))
            keep.append(arg)
            if arg:
                out.append(ch)
        elif ch == "}":
            if keep.pop() if keep else math:
                out.append(ch)
        else:
            out.append(ch)
    return "".join(out)


ET_AL = "\u0000etal"   # a placeholder author, so cite_names prints "et al."


def cite_names(surnames, lang="en"):
    """The author part of an author-year citation.

    The conjunction follows the PAGE, not the cited work: a German sentence
    reads "von Johnson und Lindenstrauss (1984) bewiesen", and leaving the
    English "and" there is the same class as leaving "Sect." where the page
    says "Abschn." (companion issue #69, finding 2). "et al." is Latin and
    is kept in both."""
    if not surnames:
        return "Anon."
    if len(surnames) == 1:
        return surnames[0]
    if len(surnames) == 2 and ET_AL not in surnames:
        return f"{surnames[0]} {'und' if lang == 'de' else 'and'} {surnames[1]}"
    real = [s for s in surnames if s != ET_AL]
    return f"{real[0]} et al."


def reference_records(keys):
    """[{key, authors, year, title, venue, url}] for the works an entry
    cites.

    terms.json renders its citations as author-year text (2026-12-02), so
    the record has to resolve those pointers itself: without a reference
    list "(Bishop, 2006, Sect. 12.2.1)" names a work the reader of the
    record cannot look up.
    """
    out = []
    for k in dict.fromkeys(keys):
        b = shared_bib().get(k)
        if not b:
            continue
        rec = {"key": k,
               "authors": list(b["surnames"]),
               "year": b["year"],
               "title": detex_meta(b["title"])}
        if b.get("venue"):
            rec["venue"] = detex_meta(b["venue"])
        if b.get("link"):
            rec["url"] = b["link"]
        out.append(rec)
    return out


LOCATOR_DE = [
    (r"\bSects?\.", "Abschn."), (r"\bSections?\b", "Abschnitt"),
    (r"\bChs?\.", "Kap."), (r"\bChapters?\b", "Kapitel"),
    (r"\bThms?\.", "Satz"), (r"\bTheorems?\b", "Satz"),
    (r"\bEqs?\.", "Gl."), (r"\bEquations?\b", "Gleichung"),
    (r"\bFigs?\.", "Abb."), (r"\bFigures?\b", "Abbildung"),
    (r"\bCor\.", "Kor."), (r"\bCorollary\b", "Korollar"),
    (r"\bProp\.", "Prop."), (r"\bDef\.", "Def."), (r"\bLemma\b", "Lemma"),
    (r"\bExamples?\b", "Beispiel"), (r"\bEx\.", "Bsp."),
    (r"\bAlg\.", "Alg."), (r"\bAlgorithms?\b", "Algorithmus"),
    (r"\bTables?\b", "Tabelle"), (r"\bTab\.", "Tab."),
    (r"\bpp?\.", "S."), (r"\bpages?\b", "S."),
    # the rest of the locator vocabulary the published entries use; "Remark
    # 2.44" survived on the gradient page (issue #40, finding 13)
    (r"\bRemarks?\b", "Bemerkung"), (r"\bRem\.", "Bem."),
    (r"\bFacts?\b", "Fakt"),
    (r"\bAppendix\b", "Anhang"), (r"\bApp\.", "Anh."),
    # the AI Act is cited by annex, and "Annex III" stood in German
    # (relay #114, finding 5)
    (r"\bAnnex(?:es)?\b", "Anhang"), (r"\bAnn\.", "Anh."),
    (r"\bExercises?\b", "Aufgabe"), (r"\bProblems?\b", "Aufgabe"),
    (r"\bParts?\b", "Teil"),
    # the plural before the singular: "Assumptions 4.1--4.4" of the Du et al.
    # bound in pretraining would otherwise read "Annahme 4.1--4.4"
    (r"\bAssumptions\b", "Annahmen"), (r"\bAssumption\b", "Annahme"),
    (r"\bObs\.", "Beob."), (r"\bObservations?\b", "Beobachtung"),
    (r"\bChaps\.", "Kap."), (r"\bArts\.", "Art."),
    (r"\bAbstract\b", "Zusammenfassung"), (r"\bFootnote\b", "Fußnote"),
    (r"\bProof\b", "Beweis"), (r"\bNotes?\b", "Anmerkung"),
    (r"\bpart\b", "Teil"),      # "Thm. 3.11, part (a)" (hilbertspace, issue #42)
    (r"\band\b", "und"),
]


def localize_locator(locator, lang):
    """A citation pinpoint in the page's language: "Sect. 7.2" -> "Abschn.
    7.2", "Thm. 1" -> "Satz 1", "Eq. (2.6)" -> "Gl. (2.6)". The numbers and
    the parentheses stay; a pinpoint the translator already wrote in German
    passes through unchanged."""
    if lang != "de" or not locator:
        return locator
    for pat, repl in LOCATOR_DE:
        locator = re.sub(pat, repl, locator)
    return locator


def cite_textual(b, locator="", lang="en"):
    """The \\citet form: the author name belongs to the sentence and only
    the year is parenthesized, "Tukey (1960, Sect. 2)". Rendering it like
    \\citep leaves the prose ungrammatical ("goes back to (Tukey, 1960)",
    "the proportions of (Hastie et al., 2009, Sect. 7.2)") — found
    2026-10-19 by the daily review on testset, with 19 occurrences across
    12 published entries."""
    tail = f", {locator}" if locator else ""
    return f"{cite_names(b['surnames'], lang)} ({b['year']}{tail})"


# ------------------------------------------------------- MathJax macro table
def mathjax_macros():
    """{name: body | [body, nargs]} from assets/ml_macros.tex."""
    src = open(MACROS_TEX, encoding="utf-8").read()
    src = re.sub(r"(?<!\\)%.*", "", src)          # strip comments
    macros = {}
    for m in re.finditer(
            r"\\(?:re)?newcommand\{\\(\w+)\}(?:\[(\d)\])?(?:\[[^\]]*\])?\{",
            src):
        name, nargs, i = m.group(1), m.group(2), m.end()
        depth = 1
        while i < len(src) and depth:
            depth += {"{": 1, "}": -1}.get(src[i], 0)
            i += 1
        body = src[m.end():i - 1].strip()
        if re.search(r"\\(tikz|draw|gls|includegraphics|input)", body):
            continue                              # not math-safe
        body = body.replace("\\bf ", "\\mathbf ")
        # mleftright- and bm-package commands are unknown to MathJax
        body = body.replace("\\mleft", "\\left").replace("\\mright", "\\right")
        body = re.sub(r"\\bm(?![a-zA-Z])", r"\\boldsymbol", body)
        macros[name] = [body, int(nargs)] if nargs else body
    # \bm is a bm-package command unknown to MathJax; the boldsymbol package
    # (loaded below) provides \boldsymbol, so map \bm onto it. This covers
    # \bm written directly in entry math (e.g. {\bm \mu}), which the
    # macro-body substitution above never sees.
    macros["bm"] = "\\boldsymbol"
    for op, star in [("rank", True), ("supp", False),
                     ("argmax", True), ("argmin", True)]:
        disp = {"argmax": "arg\\,max", "argmin": "arg\\,min"}.get(op, op)
        macros[op] = ("\\mathop{\\mathrm{%s}}" % disp) if star \
            else ("\\operatorname{%s}" % disp)
    return macros


_EXPAND_TABLE = None


def _brace_group(s, i):
    """(content, end) for the brace group at/after i, else (None, i).

    Only whitespace may stand between i and the opening brace, so a macro
    written without its argument is left alone rather than given the next
    group in the formula.
    """
    j = i
    while j < len(s) and s[j] in " \t\n":
        j += 1
    if j >= len(s) or s[j] != "{":
        return None, i
    depth, k = 1, j + 1
    while k < len(s) and depth:
        if s[k] == "\\":
            k += 2
            continue
        depth += {"{": 1, "}": -1}.get(s[k], 0)
        k += 1
    if depth:
        return None, i                     # unbalanced: leave it as written
    return s[j + 1:k - 1], k


# A control sequence name left dangling at the end of what has been
# emitted: the next letter would fuse onto it. 40 characters is more
# than any macro name in the table needs.
_CS_TAIL = re.compile(r"\\[a-zA-Z]+$")
_CS_TAIL_WINDOW = 40


def expand_macros(tex, rounds=12):
    r"""Book macros in a math span -> standard LaTeX, still as TeX.

    The published math is written in the book's own macros, so the TeX that
    leaves this build reads "\learnthypothesis \in \argmin_{\hypothesis \in
    \hypospace}". A browser resolves that (MathJax is handed the same table),
    but nothing else does: a crawler that runs no JavaScript, an LLM reading
    terms.json or the markdown export, and anyone consuming the MCP server
    all see private names where the formula should be. 68 of the 107
    published terms.json records carried at least one, "\samplesize" alone
    38 times.

    detex_meta solves the neighbouring problem -- inline math as readable
    text -- and cannot be reused here: it transliterates to Unicode and
    drops structure, which is right for a title or a meta description and
    wrong for a formula meant to stay a formula. This expands instead, from
    the same ml_macros.tex table, leaving standard LaTeX that any reader
    (MathJax included) resolves on its own.

    The scan is driven by the macro NAMES, not by a pattern for a macro
    call: matching calls with a regex let an unknown macro swallow its
    arguments, so every book macro inside the argument of a \frac or a
    \left...\right was skipped (74 occurrences survived, among them every
    \dob in gmm and every \covmtx in em). Macros whose body the table skips
    as unsafe for math (tikz, \gls, \includegraphics) stay unexpanded, as
    they are today: MathJax never had them either.
    """
    global _EXPAND_TABLE
    if _EXPAND_TABLE is None:
        table = {}
        for name, body in mathjax_macros().items():
            if isinstance(body, str):
                table[name] = (body, 0)
            else:
                table[name] = (body[0], int(body[1]))
        _EXPAND_TABLE = table
    table = _EXPAND_TABLE

    pat = re.compile(r"\\([a-zA-Z]+)")
    t = tex
    for _ in range(rounds):
        out, i, changed, tail = [], 0, False, ""

        def put(piece):
            """Append piece, keeping a control sequence from eating a letter.

            TeX tokenizes before it expands, so "\\Delta\\truelabel" is two
            control sequences and the second expands to y on its own. This
            scanner works on text instead, so appending the body "y" right
            after the name "\\Delta" produced "\\Deltay", an undefined
            control sequence. The same fused "\\featurevec\\truelabel" into
            "\\vxy", since \\featurevec expands to \\vx. Both reached the
            published site, where they rendered as red MathJax errors, ran
            raw into the markdown export, and in one case made terms.json
            drop the argument entirely (companion issue #3, 2026-11-03).
            A space is what TeX would have consumed anyway, so putting one
            back changes nothing that was already correct.
            """
            nonlocal tail
            if piece and piece[0].isalpha() and _CS_TAIL.search(tail):
                out.append(" ")
                tail = " "
            if not piece:
                return
            out.append(piece)
            tail = (tail + piece)[-_CS_TAIL_WINDOW:]

        while True:
            m = pat.search(t, i)
            if not m:
                put(t[i:])
                break
            entry = table.get(m.group(1))
            if entry is None:
                put(t[i:m.end()])
                i = m.end()
                continue
            body, nargs = entry
            args, pos, ok = [], m.end(), True
            for _n in range(nargs):
                arg, pos = _brace_group(t, pos)
                if arg is None:
                    ok = False
                    break
                args.append(arg)
            if not ok:
                put(t[i:m.end()])
                i = m.end()
                continue
            for n, arg in enumerate(args, 1):
                body = body.replace(f"#{n}", arg)
            put(t[i:m.start()])
            put(body)
            i = pos
            changed = True
        t = "".join(out)
        if not changed:
            return t
    return t


MATHJAX_CONFIG_URL = "/assets/mathjax-config.js"


def mathjax_config_js():
    """The window.MathJax configuration, as a standalone script file.

    The macro table is ~13 KB and identical on every page, so inlining it
    put a third of each term page's bytes into its <head> and sent them
    again on every crawl. As one file it is fetched once and served from
    cache for the rest of the site."""
    cfg = {"tex": {"inlineMath": [["$", "$"], ["\\(", "\\)"]],
                   "tags": "ams", "macros": mathjax_macros(),
                   "packages": {"[+]": ["ams", "boldsymbol"]}},
           "loader": {"load": ["[tex]/boldsymbol"]},
           "svg": {"fontCache": "global"}}
    return "window.MathJax = %s;\n" % json.dumps(cfg)


_MATHJAX_CONFIG_VERSION = None


def mathjax_config_version():
    """A short content hash of the config file, appended to its URL as a
    query string. The file is served with a one-day cache lifetime (it is
    identical on every page, so that is the right policy for it), but a
    browser that cached yesterday's table then renders a page built with a
    macro added today as raw TeX: the page is fresh, the macro table is
    not. Found 2026-11-06 on symbols.html, where \\contfrac and \\boundary
    showed as red macro names until the cache expired. A hash in the URL
    makes every page fetch exactly the table it was built against."""
    global _MATHJAX_CONFIG_VERSION
    if _MATHJAX_CONFIG_VERSION is None:
        _MATHJAX_CONFIG_VERSION = hashlib.sha1(
            mathjax_config_js().encode("utf-8")).hexdigest()[:10]
    return _MATHJAX_CONFIG_VERSION


LISTEN_URL = "/assets/listen.js"
_LISTEN_VERSION = None


_ENTRY_SPEECH = {}
_ABBR_MAP = None


def abbreviation_map(entries):
    """The glossary's abbreviation table, built once per build."""
    global _ABBR_MAP
    if _ABBR_MAP is None:
        import speaking_script
        _ABBR_MAP = speaking_script.abbreviation_map(entries)
    return _ABBR_MAP


def abstract_speech(abstract, entries):
    """The abstract as the words a reader would speak.

    spoken_tex alone renders the field as the page prints it, so a later
    use of an abbreviated term reaches the voice as "ERM" (30 of the 154
    published abstracts, 2026-12-21). The recording of the same abstract
    says "empirical risk minimization", because scripts/speak_abstracts.py
    goes through scripts/speaking_script.py. The button now takes the same
    route: one text, whichever way a reader listens.
    """
    if not (abstract or "").strip():
        return ""
    try:
        import speaking_script as ss
        return ss.tidy(ss.expand(ss.drop_citations(spoken_tex(abstract, entries)),
                                 abbreviation_map(entries)))
    except Exception as e:                                # noqa: BLE001
        print(f"warning: abstract script fell back to the page form: {e}",
              file=sys.stderr)
        return spoken_tex(abstract, entries)


def entry_speech(key):
    """The whole entry as the words a reader would speak, or "" on failure.

    The same script scripts/speaking_script.py writes for the synthesized
    audio, which is the point: a listener must hear one text, whichever
    button is pressed. Reading the rendered page instead (what this did
    until 2026-12-21) speaks every abbreviation as the print shows it, so
    the entry on the data point said "ML" aloud while its audio said
    "machine learning". The script also drops the parenthesized citations
    and speaks the synonyms and see-also lines as sentences.

    German pages get nothing here and keep the DOM route: the script
    generator is English-only.
    """
    if key not in _ENTRY_SPEECH:
        text = ""
        try:
            import speaking_script
            text = speaking_script.speaking_script(
                key, site=sys.modules[__name__])
        except Exception as e:                            # noqa: BLE001
            print(f"warning: no spoken script for {key}: {e}",
                  file=sys.stderr)
        _ENTRY_SPEECH[key] = text
    return _ENTRY_SPEECH[key]


def listen_js():
    """The listen buttons: the browser's own voice, no audio file, no server.

    Two scopes. The abstract is read from the button's data-spoken
    attribute, built at export time by scripts/speech_forms.py, so the
    voice hears "the r-th feature vector" where a generic engine would
    say "bold x superscript open paren r close paren". The whole entry is
    read from its own data-spoken, the script of scripts/speaking_script.py,
    so the button and the recording speak one text, abbreviations expanded
    on every use. Where that attribute is absent, on a German page, the
    reader falls back to walking the DOM: every math span carries its
    spoken form as an aria-label, and what nobody wants read aloud
    (figures, the demo tags, the reference list, the BibTeX box) is
    skipped.

    One utterance per block, not one for the whole entry: Chrome stops a
    long utterance after about fifteen seconds, and a queue of blocks is
    also what makes Stop responsive on an eight-minute read.
    """
    return """/* Read an entry aloud. The spoken form of each formula is written
   into aria-label at export time by scripts/speech_forms.py. */
(function () {
  var buttons = document.querySelectorAll("button.listen");
  if (!buttons.length) { return; }
  /* A button with data-audio plays that recording (the author's own reading
     of the summary, post-processed); the browser voice is the fallback. */
  var canSpeak = ("speechSynthesis" in window);
  if (!canSpeak) {
    Array.prototype.forEach.call(buttons, function (b) {
      if (!b.getAttribute("data-audio")) { b.hidden = true; }
    });
  }
  var player = null;
  var SKIP = "figure,figcaption,pre,table,.refs,.chips,.toolrow,.synsee," +
             ".sub,.updated,.readiness,.search,.demopreview,.demotag," +
             ".benennung,script,style";
  var speaking = null;

  function collect(root) {
    var blocks = [], buf = [];
    function flush() {
      var t = buf.join(" ").replace(/\s+/g, " ").trim();
      if (t) { blocks.push(t); }
      buf = [];
    }
    (function walk(node) {
      if (node.nodeType === 3) { buf.push(node.nodeValue); return; }
      if (node.nodeType !== 1) { return; }
      if (node.matches && node.matches(SKIP)) { return; }
      var label = node.getAttribute && node.getAttribute("aria-label");
      if (label && node.getAttribute("role") === "math") {
        /* The book names a symbol in apposition to its noun ("a learned
           hypothesis $\\widehat{h}$"), so speaking the label after the
           words that just named the concept says it twice. */
        var before = buf.join(" ").replace(/\s+/g, " ").toLowerCase()
                        .replace(/[\s,;:(]+$/, "");
        var bare = label.toLowerCase().replace(/^(the|a|an)\s+/, "");
        var head = bare.split(" ").pop();
        if (bare && (before.slice(-bare.length) === bare ||
                     (head.length > 3 && /^(the|a|an)\s/i.test(label) &&
                      before.slice(-head.length) === head))) {
          return;
        }
        buf.push(label);
        return;                      /* never read the TeX underneath */
      }
      var block = /^(P|H1|H2|H3|LI|DIV)$/.test(node.tagName);
      if (block) { flush(); }
      for (var c = node.firstChild; c; c = c.nextSibling) { walk(c); }
      if (block) { flush(); }
    })(root);
    flush();
    return blocks;
  }

  function paragraphs(text) {
    var out = [], parts = text.split("\n");
    for (var i = 0; i < parts.length; i++) {
      var t = parts[i].replace(/\s+/g, " ").trim();
      if (t) { out.push(t); }
    }
    return out;
  }

  function entryText() {
    var parts = [];
    var lead = document.querySelector(".lead");
    if (lead) { parts = parts.concat(collect(lead)); }
    var h = document.querySelector("h2");
    while (h) {
      var title = (h.textContent || "").trim();
      if (/^(Cross References|References|Cite this entry|Literatur|Querverweise|Diesen Eintrag)/.test(title)) { break; }
      if (/^Definition/.test(title)) {
        for (var n = h.nextElementSibling; n && n.tagName !== "H2"; n = n.nextElementSibling) {
          parts = parts.concat(collect(n));
        }
        break;
      }
      h = h.nextElementSibling;
      while (h && h.tagName !== "H2") { h = h.nextElementSibling; }
    }
    return parts;
  }

  function stop(btn) {
    if (canSpeak) { window.speechSynthesis.cancel(); }
    if (player) { player.pause(); player.currentTime = 0; }
    if (speaking) {
      speaking.textContent = speaking.getAttribute("data-idle");
      speaking.setAttribute("aria-pressed", "false");
    }
    speaking = null;
  }

  function speak(btn, blocks) {
    var i = 0;
    btn.setAttribute("data-idle", btn.textContent);
    btn.textContent = "Stop";
    btn.setAttribute("aria-pressed", "true");
    speaking = btn;
    (function next() {
      if (i >= blocks.length) { stop(btn); return; }
      var u = new SpeechSynthesisUtterance(blocks[i++]);
      u.lang = document.documentElement.lang || "en";
      u.onend = next;
      u.onerror = function () { stop(btn); };
      window.speechSynthesis.speak(u);
    })();
  }

  function playRecording(btn, url) {
    if (!player) { player = new Audio(); player.preload = "none"; }
    player.src = url;
    btn.setAttribute("data-idle", btn.textContent);
    btn.textContent = "Stop";
    btn.setAttribute("aria-pressed", "true");
    speaking = btn;
    player.onended = function () { stop(btn); };
    player.onerror = function () { stop(btn); };
    player.play();
  }

  Array.prototype.forEach.call(buttons, function (btn) {
    btn.addEventListener("click", function () {
      var busy = (canSpeak && (window.speechSynthesis.speaking ||
                               window.speechSynthesis.pending)) ||
                 (player && !player.paused);
      if (busy) {
        var was = speaking;
        stop(btn);
        if (was === btn) { return; }   /* same button: it was a Stop */
      }
      var url = btn.getAttribute("data-audio");
      if (url) { playRecording(btn, url); return; }
      if (!canSpeak) { return; }
      var blocks;
      if (btn.getAttribute("data-scope") === "entry") {
        var script = btn.getAttribute("data-spoken");
        blocks = script ? paragraphs(script) : entryText();
      } else {
        blocks = [btn.getAttribute("data-spoken") || ""];
      }
      if (blocks.length) { speak(btn, blocks); }
    });
  });
  window.addEventListener("pagehide", function () {
    if (canSpeak) { window.speechSynthesis.cancel(); }
    if (player) { player.pause(); }
  });
})();
"""


def listen_version():
    global _LISTEN_VERSION
    if _LISTEN_VERSION is None:
        _LISTEN_VERSION = hashlib.sha1(
            listen_js().encode("utf-8")).hexdigest()[:10]
    return _LISTEN_VERSION


def listen_head():
    return (f'<script defer src="{LISTEN_URL}?v={listen_version()}">'
            f"</script>\n")


def mathjax_head():
    """The two script tags every page with math needs. The config must be
    loaded before MathJax itself, so it is not deferred."""
    return (f'<script src="{MATHJAX_CONFIG_URL}?v={mathjax_config_version()}"></script>\n'
            '<script defer src="https://cdn.jsdelivr.net/npm/mathjax@3/'
            'es5/tex-svg.js"></script>\n')


# --------------------------------------------------------- figure compilation
def equation_numbers(displays):
    """{label -> equation number} for the AMS displays of one entry.

    MathJax runs with tags: "ams", so it numbers every unstarred AMS display
    on the page in document order, one number per row of a multi-row
    environment. Reproducing that numbering here lets a figure, which is
    compiled as its own document, print the number the reader sees.
    """
    nums, n = {}, 0
    for d in displays:
        m = re.match(r"\\begin\{([a-zA-Z]+?)(\*?)\}(.*)\\end\{", d, re.S)
        if not m or m.group(2):            # starred displays are unnumbered
            continue
        env, inner = m.group(1), m.group(3)
        rows = [inner] if env in ("equation", "multline") \
            else inner.split(r"\\")
        for row in rows:
            n += 1
            for lm in re.finditer(r"\\label\{([^}]*)\}", row):
                nums.setdefault(lm.group(1), n)
    return nums


def compile_figure(inner, out_svg):
    """Compile figure/table inner LaTeX to SVG (content-hash cached).

    The figure is lifted out of a \\newglossaryentry, whose options are stored
    by a macro definition, so a tikz/pgfplots style parameter is written '##1'
    there (a bare '#' fails the book build with "Illegal parameter number").
    Here it is a standalone document, where TeX never halves the doubling, so
    undo it. Found 2026-10-18: doubling transformer's patch-boundary '#1' to
    fix `make` turned its figure into a PDF-embed fallback on the site."""
    inner = inner.replace("##", "#")
    tex = FIG_PREAMBLE + inner + "\n\\end{document}\n"
    # The key covers the data files the figure reads as well as its TeX:
    # a pgfplots `table{...csv}` or an `\includegraphics{...}` changes the
    # picture without touching the source, and a key on the TeX alone
    # served distshift's Fig. 1 from the cache for a day after its plot
    # CSV was corrected (2026-11-25). A figure that reads no file keeps
    # the key it had, so the cache is not invalidated wholesale.
    h = hashlib.sha1(tex.encode())
    for ref in sorted(set(re.findall(
            r"\{([^{}\s]+\.(?:csv|dat|txt|png|jpe?g|pdf))\}", inner))):
        path = os.path.join(ROOT, ref)
        if os.path.isfile(path):
            with open(path, "rb") as fh:
                h.update(b"\0" + ref.encode() + b"\0" + fh.read())
    sha = h.hexdigest()[:16]
    cached = os.path.join(FIGCACHE, sha + ".svg")
    if not os.path.exists(cached):
        os.makedirs(FIGCACHE, exist_ok=True)
        with tempfile.TemporaryDirectory() as tmp:
            texfile = os.path.join(tmp, "fig.tex")
            open(texfile, "w", encoding="utf-8").write(tex)
            r = subprocess.run(
                ["lualatex", "-interaction=batchmode",
                 "-output-directory", tmp, texfile],
                cwd=ROOT, capture_output=True)
            pdf = os.path.join(tmp, "fig.pdf")
            if r.returncode or not os.path.exists(pdf):
                raise RuntimeError("figure compilation failed")
            subprocess.run(["pdftocairo", "-svg", pdf, cached], check=True)
    shutil.copy2(cached, out_svg)
    return sha


# A static file is served with "public, max-age=86400" (the nginx block of
# impact/nginx-static-cache.conf) and keeps its path across deploys, so a
# browser that holds yesterday's copy shows it for up to a day while the
# HTML around it, served no-cache, is already the new one. That is how the
# revised `mean` entry came to show its old figures under its new captions
# (author, 2026-12-13). The cure is the one mathjax_config_version already
# uses for the macro table: put the content hash in the URL, so a changed
# file is a changed URL and an unchanged one still hits the cache.
_FILE_VERSIONS = {}


def file_version(path):
    """Short content hash of a static file, or "" when it cannot be read."""
    try:
        with open(path, "rb") as fh:
            return hashlib.sha1(fh.read()).hexdigest()[:12]
    except OSError:
        return ""


def remember_version(name, path):
    """Record the version of a static file under its base name, for vsrc."""
    v = file_version(path)
    if v:
        _FILE_VERSIONS[os.path.basename(name)] = v
    return name


def vsrc(name):
    """`name` with its content version appended, when one is known."""
    v = _FILE_VERSIONS.get(os.path.basename(name))
    return f"{name}?v={v}" if v else name


# ------------------------------------------------------ read-aloud audio
SPEECH_DIR = os.path.join(ROOT, "speech")
PODCAST_URL = "/podcast.xml"
_SPEECH_MANIFEST = None


def speech_manifest():
    """speech/abstracts.json, written by scripts/speak_abstracts.py: per key
    the duration, size and date of the synthesized abstract."""
    global _SPEECH_MANIFEST
    if _SPEECH_MANIFEST is None:
        p = os.path.join(SPEECH_DIR, "abstracts.json")
        try:
            with open(p, encoding="utf-8") as fh:
                _SPEECH_MANIFEST = json.load(fh)
        except (OSError, ValueError):
            _SPEECH_MANIFEST = {}
    return _SPEECH_MANIFEST


VOICEOVER_DIR = os.path.join(ROOT, "voiceover")


def human_voiceover(key):
    """voiceover/<key>/final.m4a, the author's own reading of the abstract
    (scripts/teleprompter.py, then scripts/postprocess_voiceover.py), or
    None. A human reading outranks the synthesized one."""
    p = os.path.join(VOICEOVER_DIR, key, "final.m4a")
    return p if os.path.exists(p) else None


def abstract_audio(key, terms_dir):
    """Publish the entry's read-aloud abstract as terms/<key>-abstract.m4a
    and return its file name, or None when there is none. The author's own
    reading (voiceover/<key>/final.m4a) comes first, the synthesized one
    (speech/<key>.m4a, scripts/speak_abstracts.py) otherwise. The audio
    covers the abstract only (author's decision, 2026-12-18); a missing
    file is not an error, the page simply has no player yet."""
    src = human_voiceover(key) or os.path.join(SPEECH_DIR, f"{key}.m4a")
    if not os.path.exists(src):
        return None
    name = f"{key}-abstract.m4a"
    dst = os.path.join(terms_dir, name)
    if not os.path.exists(dst) or os.path.getmtime(dst) < os.path.getmtime(src):
        shutil.copy2(src, dst)
    remember_version(name, dst)
    return name


def audio_seconds(key):
    """Duration of the entry's published abstract audio, from the human
    take's report or the synthesis manifest."""
    if human_voiceover(key):
        try:
            with open(os.path.join(VOICEOVER_DIR, key, "final.json"), encoding="utf-8") as fh:
                return json.load(fh).get("seconds")
        except (OSError, ValueError):
            return None
    return (speech_manifest().get(key) or {}).get("seconds")


def audio_player_html(key, audio):
    secs = audio_seconds(key)
    length = (f"{int(round(secs / 60))} min" if secs and secs >= 90
              else f"{int(round(secs))} s" if secs else "")
    length = f" ({length})" if length else ""
    voice = ("read by the author" if human_voiceover(key) else
             "in a synthetic voice cloned from the author\'s lecture recordings "
             "and watermarked as such")
    return (f'<figure class="abstractaudio">'
            f'<audio controls preload="none" src="{vsrc(audio)}"></audio>'
            f'<figcaption>The summary read aloud{length}, {voice}. '
            f'<a href="{PODCAST_URL}">All summaries as a podcast feed</a>'
            f'</figcaption></figure>')


def rfc2822(iso_date):
    d = date.fromisoformat(iso_date)
    return d.strftime("%a, %d %b %Y 00:00:00 +0000")


def podcast_feed(published, entries, terms_dir):
    """RSS 2.0 with the iTunes namespace: one item per entry whose abstract
    has been synthesized, enclosure the m4a, description the entry's first
    sentence, link the term page. The disclosure that the voice is
    synthetic sits in the channel description and in every item."""
    dates, newest = term_lastmod()
    manifest = speech_manifest()
    items = []
    for _name, key in published:
        audio = abstract_audio(key, terms_dir)
        if not audio:
            continue
        rec = {} if human_voiceover(key) else manifest.get(key, {})
        human = bool(human_voiceover(key))
        name = html.escape(strip_abbr(entries[key].get("name") or key))
        url = f"{SITE_URL}/terms/{key}.html"
        enclosure = f"{SITE_URL}/terms/{audio}"
        size = rec.get("bytes") or os.path.getsize(os.path.join(terms_dir, audio))
        secs = audio_seconds(key)
        desc = html.escape(one_liner(key, entries))
        voice = ("Read by the author." if human else
                 "Synthetic voice, cloned from the author's lecture recordings.")
        items.append(
            "  <item>\n"
            f"    <title>{name}</title>\n"
            f"    <link>{url}</link>\n"
            f"    <guid isPermaLink=\"false\">{enclosure}</guid>\n"
            f"    <pubDate>{rfc2822(rec.get('made') or dates.get(key) or newest)}</pubDate>\n"
            f"    <description>{desc} {voice} Full entry: {url}</description>\n"
            f"    <enclosure url=\"{enclosure}\" length=\"{size}\" type=\"audio/mp4\"/>\n"
            + (f"    <itunes:duration>{int(secs)}</itunes:duration>\n" if secs else "")
            + "    <itunes:explicit>false</itunes:explicit>\n"
            "  </item>")
    channel_desc = ("The one-paragraph summaries of the Dictionary of Applied "
                    "Machine Learning (dictionaryofml.org), read aloud. The voice "
                    "is synthetic: a clone of the author's voice from his lecture "
                    "recordings, with the generator's watermark left in. Every "
                    "episode links the full entry, with its figure, demo and "
                    "citations.")
    return ('<?xml version="1.0" encoding="UTF-8"?>\n'
            '<rss version="2.0" xmlns:itunes="http://www.itunes.com/dtds/podcast-1.0.dtd" '
            'xmlns:atom="http://www.w3.org/2005/Atom">\n<channel>\n'
            '  <title>Dictionary of Applied Machine Learning: the summaries, read aloud</title>\n'
            f'  <link>{SITE_URL}/</link>\n'
            f'  <atom:link href="{SITE_URL}{PODCAST_URL}" rel="self" type="application/rss+xml"/>\n'
            f'  <description>{channel_desc}</description>\n'
            '  <language>en</language>\n'
            '  <itunes:author>Alexander Jung</itunes:author>\n'
            f'  <itunes:summary>{channel_desc}</itunes:summary>\n'
            '  <itunes:explicit>false</itunes:explicit>\n'
            '  <itunes:category text="Education"/>\n'
            f'  <itunes:image href="{SITE_URL}/apple-touch-icon.png"/>\n'
            + "\n".join(items) + "\n</channel>\n</rss>\n"), len(items)


# --------------------------------------------------------- LaTeX -> HTML core
DISPLAY_ENVS = r"equation\*?|align\*?|eqnarray\*?|gather\*?"
# anchor/file prefix per float kind. Each kind carries its own counter,
# as in LaTeX: a shared one numbered a table after a figure as though it
# were a second figure, and algorithms would have compounded that.
FLOAT_ANCHOR = {"figure": "fig", "table": "tab", "algorithm": "alg"}


class MathJaxPrerender:
    """Render every formula of a page to SVG at build time, through
    scripts/mathjax_prerender.mjs (mathjax-full under node, the same macro
    table and delimiters the browser config carries).

    Before 2026-12-18 every page loaded 515 KB of MathJax from a CDN and
    typeset itself in the browser: 420 ms of main-thread blocking and 5.7 s
    to interactive on a term page (Lighthouse, mobile), and a crawler that
    runs no JavaScript read raw TeX. Pre-rendered, a page carries its
    formulas as inline SVG (about 45 KB gzipped for a 150-formula page
    against 12 KB plus the script), needs no MathJax at all, and reads the
    same to every client. One node process serves the whole build over
    stdin/stdout; results are cached under termsite/.mjxcache by the hash
    of the fragment and the config, so an unchanged page costs nothing on
    the next build.

    If node or the package is missing the page falls back to the browser
    scripts, once with a warning, so a build never fails on this."""

    SCRIPT = os.path.join(ROOT, "scripts", "mathjax_prerender.mjs")
    PKG_DIR = os.path.join(ROOT, "scripts", "mathjax")
    CACHE_DIR = os.path.join(BUILD_DIR, ".mjxcache")

    def __init__(self):
        self.proc = None
        self.disabled = False
        self.seq = 0
        self.rendered = 0
        self.cached = 0

    def _start(self):
        if self.proc is not None or self.disabled:
            return
        node = shutil.which("node")
        if node is None:
            self._give_up("node is not installed")
            return
        if not os.path.isdir(os.path.join(self.PKG_DIR, "node_modules", "mathjax-full")):
            npm = shutil.which("npm")
            if npm is None:
                self._give_up("npm is not installed and scripts/mathjax/node_modules is missing")
                return
            print("installing mathjax-full for the pre-renderer (scripts/mathjax)...",
                  file=sys.stderr)
            r = subprocess.run([npm, "install", "--silent", "--no-audit", "--no-fund"],
                               cwd=self.PKG_DIR, capture_output=True, text=True)
            if r.returncode != 0:
                self._give_up("npm install failed: " + r.stderr.strip()[:300])
                return
        os.makedirs(self.CACHE_DIR, exist_ok=True)
        cfg = os.path.join(self.CACHE_DIR, "mathjax-config.js")
        with open(cfg, "w", encoding="utf-8") as fh:
            fh.write(mathjax_config_js())
        self.proc = subprocess.Popen([node, self.SCRIPT, cfg], stdin=subprocess.PIPE,
                                     stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                     text=True, encoding="utf-8", bufsize=1)

    def script_version(self):
        """Hash of the renderer itself: a change to how it labels or
        structures the SVG must not be served from the old cache."""
        with open(self.SCRIPT, "rb") as fh:
            return hashlib.sha1(fh.read()).hexdigest()[:10]

    def _give_up(self, why):
        self.disabled = True
        print(f"warning: MathJax pre-rendering off ({why}); pages keep the "
              "browser-side MathJax scripts", file=sys.stderr)

    def render(self, fragment):
        """(html, head) with the formulas of the fragment as inline SVG and
        the stylesheet they need, or None when pre-rendering is off."""
        self._start()
        if self.disabled:
            return None
        key = hashlib.sha1((mathjax_config_version() + "\n" + self.script_version()
                            + "\n" + fragment).encode("utf-8")).hexdigest()
        cache = os.path.join(self.CACHE_DIR, key + ".json")
        if os.path.exists(cache):
            with open(cache, encoding="utf-8") as fh:
                out = json.load(fh)
            self.cached += 1
            return out["html"], out["head"]
        self.seq += 1
        try:
            self.proc.stdin.write(json.dumps({"id": self.seq, "html": fragment}) + "\n")
            self.proc.stdin.flush()
            line = self.proc.stdout.readline()
        except (BrokenPipeError, OSError) as e:
            self._give_up(f"the renderer died: {e}")
            return None
        if not line:
            err = self.proc.stderr.read()[:300] if self.proc.stderr else ""
            self._give_up("the renderer answered nothing: " + err)
            return None
        out = json.loads(line)
        if out.get("error"):
            print("warning: MathJax pre-rendering failed on one page: "
                  + out["error"][:200], file=sys.stderr)
            return None
        for e in out.get("errors", []):
            print(f"warning: MathJax error in a formula: {e}", file=sys.stderr)
        with open(cache, "w", encoding="utf-8") as fh:
            json.dump({"html": out["html"], "head": out["head"]}, fh)
        self.rendered += 1
        return out["html"], out["head"]

    def close(self):
        if self.proc is not None:
            try:
                self.proc.stdin.close()
                self.proc.wait(timeout=10)
            except Exception:                                  # noqa: BLE001
                self.proc.kill()
            self.proc = None


PRERENDER = MathJaxPrerender()
import atexit  # noqa: E402
atexit.register(PRERENDER.close)


def prerender_math(body, extra_head):
    """If the head asks for MathJax, typeset the body now and drop the
    request: returns (body, extra_head) with the formulas as SVG and the
    MathJax stylesheet in place of the two script tags. Pages without math
    pass through untouched."""
    scripts = mathjax_head()
    if scripts not in extra_head:
        return body, extra_head
    out = PRERENDER.render(body)
    if out is None:
        return body, extra_head
    html_out, head_out = out
    return html_out, extra_head.replace(scripts, head_out + "\n")


def mathjax_fix(t):
    """Normalize TeX constructs MathJax cannot parse. MathJax has no starred
    \\hspace/\\vspace — the star is read as the argument and renders the
    error text 'Missing dimension or its units for \\hspace' into the page
    (seen on the List of Symbols' weighted-node-degree row). Discardability
    at a line break has no meaning on a web page, so drop the star."""
    return re.sub(r"\\(hspace|vspace)\*", r"\\\1", t)


# ----------------------------------------------------------------- alt texts
# A figure's alt text lives inside its environment as \alttext{...}, next to
# the \caption, and the macro prints nothing in the book and the per-term PDF
# (assets/ml_macros.tex; relay issue #101, author's design 2026-12-18). The
# build reads it here for the <img alt> of the term page (English and
# German), the image of the Markdown export, the `figure_alts` list of
# terms.json and, for the demo preview, its twin ALT_TEXT in
# pythondemos/<key>.py. A figure without one keeps the placeholder the site
# emitted before, so the roll-out breaks nothing. The macro is stripped from
# a float before anything else reads it: its words must never reach the
# caption or the compiled SVG.
_ALTTEXT_OPEN = re.compile(r"\\alttext\s*\{")


def alttext_of(figtex):
    r"""The \alttext{...} argument of a float as plain words, or ''.

    TeX's own typography is undone (``quotes'', ~, \%, \&, \_) and the
    whitespace collapsed; anything else the author wrote stays, since
    check_figures ALTTEX is the screen for TeX in an alt text."""
    m = _ALTTEXT_OPEN.search(figtex)
    if not m:
        return ""
    body, _end = _brace_group(figtex, m.end() - 1)
    t = body or ""
    t = re.sub(r"``|''", '"', t).replace("~", " ")
    t = t.replace("\\%", "%").replace("\\&", "&").replace("\\_", "_")
    return re.sub(r"\s+", " ", t).strip()


def strip_alttext(figtex):
    r"""The float's source without its \alttext{...} macro(s)."""
    while True:
        m = _ALTTEXT_OPEN.search(figtex)
        if not m:
            return figtex
        body, end = _brace_group(figtex, m.end() - 1)
        if body is None:                       # unbalanced: leave it alone
            return figtex
        figtex = figtex[:m.start()] + figtex[end:]


def float_alt_records(key, entry):
    r"""[{"figure": "Figure 1", "svg": url, "alt": text}] for every float of
    the entry that carries an \alttext, in the order the page numbers them
    (per kind, abstract first, as term_markdown and the page do); [] when no
    float has one, so a terms.json record changes only once an alt text is
    written."""
    out, counts = [], {}
    text = ((entry.get("abstract") or "") + "\n"
            + (entry.get("description") or ""))
    for fm in re.finditer(r"\\begin\{(figure|table|algorithm)\}.*?\\end\{\1\}",
                          text, re.S):
        kind = fm.group(1)
        counts[kind] = counts.get(kind, 0) + 1
        alt = alttext_of(fm.group(0))
        if alt:
            word = {"figure": "Figure", "table": "Table",
                    "algorithm": "Algorithm"}[kind]
            out.append({"figure": f"{word} {counts[kind]}",
                        "svg": f"{SITE_URL}/terms/fig/{key}-"
                               f"{FLOAT_ANCHOR[kind]}{counts[kind]}.svg",
                        "alt": alt})
    return out


_DEMO_ALT = {}


def demo_alt_text(key):
    """The module constant ALT_TEXT of pythondemos/<key>.py, or ''.

    Read from the source with ast, never by running the demo: the build
    must not execute a script to learn what its figure shows. A plain
    string constant at module level (implicit concatenation included,
    which ast folds) is the one shape read; whitespace is collapsed."""
    if key in _DEMO_ALT:
        return _DEMO_ALT[key]
    import ast
    text = ""
    path = os.path.join(PYDEMOS, f"{key}.py")
    try:
        tree = ast.parse(open(path, encoding="utf-8").read())
    except (OSError, SyntaxError):
        tree = None
    for node in (tree.body if tree else ()):
        if isinstance(node, ast.Assign):
            targets, value = node.targets, node.value
        elif isinstance(node, ast.AnnAssign):
            targets, value = [node.target], node.value
        else:
            continue
        if any(isinstance(t, ast.Name) and t.id == "ALT_TEXT"
               for t in targets) \
                and isinstance(value, ast.Constant) \
                and isinstance(value.value, str):
            text = re.sub(r"\s+", " ", value.value).strip()
    _DEMO_ALT[key] = text
    return text


def strip_caption_heading(text):
    r"""Drop the hand-set heading of the book's Roman-numbered table style.

    That style writes the heading inside a starred caption,
    `\caption*{\centering \scshape TABLE \thetable \\[0.5ex] \scshape
    Relation (or Table) Representing a Dataset of Cows}`, because the
    counter is stepped by hand. Every rendered form already prints its own
    "Table 1:", so the prefix and its formatting commands are dropped.

    Shared by the HTML and the Markdown writers deliberately: the HTML path
    gained this on 2026-10-23, after a daily review found dataset's Table 1
    published with an empty caption, and the Markdown path did not, so the
    same table published the raw commands in dataset.md and in
    llms-full.txt (daily review 2026-11-20).
    """
    text = re.sub(r"\\label\{[^}]*\}", "", text).strip()
    text = re.sub(r"\\(?:centering|scshape)\b", "", text)
    text = re.sub(r"(?:TABLE|FIGURE)\s*\\the(?:table|figure)\s*"
                  r"(?:\\\\(?:\[[^\]]*\])?)?", "", text)
    return text.strip()


class Converter:
    def __init__(self, entries, bib, published_keys):
        self.entries, self.bib, self.published = entries, bib, published_keys
        # the German build sets both: the float heading words of the page,
        # and the entry table used for \gls calls INSIDE a figure, which it
        # keeps English so a figure whose axis labels and node texts are
        # English (TikZ is never translated) does not come out half German
        # ("shaded: the Varianzen of x1", covmtx, 2026-11-26)
        self.float_names = {"figure": "Figure", "table": "Table",
                            "algorithm": "Algorithm"}
        # The rest of a float's alt text. It sat hardcoded in English
        # inside the img tag, so every German page described its
        # figures as "Abbildung 1 of the entry accuracy" -- 311 such
        # strings over 146 pages, and that is what a screen reader
        # reads out (companion issue #32, finding 5). Set beside
        # float_names, by whoever sets the locale.
        self.alt_of = "of the entry"
        # The locale of the PAGE, for the one piece of a citation that is
        # prose: the pinpoint. "Sect. VIII", "Thm. 1", "Eq. (2.6)" are the
        # English source's abbreviations and were published inside German
        # sentences, while the translator had turned some of them into
        # "Abschn." and not others (issue #36, finding 19). The renderer
        # maps them, so the model need not touch a pinpoint at all.
        self.locale = "en"
        # A figure whose source fails to compile falls back to this
        # callable: (key, kind, num) -> raw float source, or None. Set
        # by the German build to the English entry's own float. A
        # cached translation can carry a figure that reads a data
        # column since renamed -- randomexperiment's German cache asked
        # pgfplots for t06/t15 after the demo moved to t12/t18, and the
        # whole page died with "could not retrieve column" (found
        # 2026-12-01). A figure body is not translated prose, so the
        # English source is the right stand-in and is current by
        # construction; the caption sits outside it and stays German.
        self.fig_fallback = None
        self.fig_entries = entries

    # ---- math / figure protection -----------------------------------------
    def protect(self, tex, store, pattern, token):
        def repl(m):
            store.append(m.group(0))
            return f"\u0000{token}{len(store) - 1}\u0000"
        return re.sub(pattern, repl, tex, flags=re.S)

    def convert(self, key, tex):
        """description/abstract LaTeX -> (html, cited_keys, figures)."""
        self.key, self.seen, self.cited, self.figs = key, set(), [], []
        self.mstore = []

        # 0. LaTeX comments are not content: a commented-out line of "mean"
        # ("%%% otherwise, P(\vx) is a push-forward measure ...") otherwise
        # reaches the leftover check and drops the whole page to a PDF embed
        # A whole-line comment must vanish WITH its line. Blanking it leaves
        # an empty line, which is a \par -- and a \par inside a TikZ option
        # list ends the picture: "Paragraph ended before \tikz@picture was
        # complete", which the caller reports only as "figure compilation
        # failed". Trailing comments are blanked as before.
        tex = re.sub(r"(?m)^[ \t]*%.*\n", "", tex)
        tex = re.sub(r"(?<!\\)%.*", "", tex)

        # 1. figures & tables out first (their tikz code must stay intact)
        figstore = []
        tex = self.protect(
            tex, figstore,
            r"\\begin\{(figure|table|algorithm)\}.*?\\end\{\1\}", "FIG")

        # 2. math out (display first, then inline)
        tex = self.protect(tex, self.mstore,
                           r"\\begin\{(?:%s)\}.*?\\end\{(?:%s)\}"
                           % (DISPLAY_ENVS, DISPLAY_ENVS), "M")
        # the AMS display environments, in document order: the order
        # MathJax numbers them in on the page (tags: ams)
        n_disp = len(self.mstore)
        tex = self.protect(tex, self.mstore, r"\\\[.*?\\\]", "M")
        tex = self.protect(tex, self.mstore, r"\$\$.*?\$\$", "M")
        tex = self.protect(tex, self.mstore, r"(?<!\\)\$[^$]+\$", "M")

        # 3. label map for Fig./Table references (numbered by appearance)
        labels, counts, floatnum = {}, {}, []
        for fig in figstore:
            kind = re.match(r"\\begin\{(figure|table|algorithm)\}",
                            fig).group(1)
            counts[kind] = counts.get(kind, 0) + 1
            floatnum.append((kind, counts[kind]))
            for lm in re.finditer(r"\\label\{([^}]*)\}", fig):
                labels[lm.group(1)] = (kind, counts[kind])

        eqlabels = equation_numbers(self.mstore[:n_disp])

        # 4. prose
        body_html = self.prose(tex, labels)

        # 5. restore math
        def unmath(m):
            # expand_macros leaves standard LaTeX in the served HTML: a
            # crawler or an LLM that runs no JavaScript reads the formula
            # instead of "\\learnthypothesis \\in \\hypospace", and MathJax,
            # which is handed the same table, renders it unchanged.
            raw = self.mstore[int(m.group(1))]
            t = expand_macros(mathjax_fix(raw))
            if t.startswith("$$"):
                t = "\\[" + t[2:-2] + "\\]"
            out = html.escape(t, quote=False)
            # A screen reader is handed the words, not the glyphs: an
            # aria-label on a role="math" element replaces what it would
            # otherwise read out of the typeset formula.
            #
            # On a GERMAN page the words are still the English ones, because
            # the spoken table has no German column yet (relay #64). That is
            # deliberate and it is not the worse half of the choice: this
            # branch read `self.locale == "en"` until 2026-12-30, so a German
            # page wrote no span at all and the label fell through to the one
            # mathjax_prerender puts on the SVG, which is the TeX itself --
            # /de/terms/overfitting.html read out
            # "backslash widehat open brace L close brace" on 71 spans, and
            # gd and valset on about 130 each. A German voice reading "the
            # empirical risk of the learned hypothesis on the training set"
            # is imperfect; reading the TeX is unusable. The German column
            # replaces the phrase here and nothing else (author's decision,
            # 2026-12-30).
            # The German column of SPOKEN falls back to the English phrase
            # per key (relay #64), so a /de/ page speaks German wherever the
            # column has a row and English for the rest.
            spoken = _speech_forms().speak_span(raw, lang=self.locale)
            if spoken:
                return (f'<span class="m" role="math" aria-label='
                        f'"{html.escape(spoken)}">{out}</span>')
            return out
        body_html = re.sub("\u0000M(\\d+)\u0000", unmath, body_html)

        # 6. restore figures as <figure> + compiled SVG
        def unfig(m):
            n = int(m.group(1))
            kind, num = floatnum[n]
            return self.figure_html(figstore[n], kind, num, labels,
                                    eqlabels)
        body_html = re.sub("\u0000FIG(\\d+)\u0000", unfig, body_html)
        return body_html

    # ---- prose ------------------------------------------------------------
    def prose(self, tex, labels):
        t = tex
        t = re.sub(r"\\index\{[^}]*\}", "", t)
        t = t.replace("\\&", "&").replace("\\%", "%").replace("\\_", "_")
        t = html.escape(t, quote=False)

        # \eqref works via MathJax (tags: ams) when wrapped as inline math
        t = re.sub(r"\\eqref\{([^}]*)\}", r"\\(\\eqref{\1}\\)", t)
        # enumerate label options like [label=\arabic*)] have no HTML meaning
        t = re.sub(r"(\\begin\{enumerate\})\s*\[[^\]]*\]", r"\1", t)

        # cross-references to figures/tables
        def ref(m):
            lab = m.group(1)
            if lab not in labels:
                return m.group(0)
            kind, num = labels[lab]
            return f'<a href="#{FLOAT_ANCHOR[kind]}-{num}">{num}</a>'

        t = re.sub(r"\\ref\{([^}]*)\}", ref, t)

        # glossary links: first use expands (like the book), later uses text
        def gls(m):
            macro, k = m.group(1), m.group(2)
            e = self.entries.get(k)
            if not e:
                return k
            plural = "pl" in macro
            if k not in self.seen:
                self.seen.add(k)
                txt = (e["firstplural"] or e["first"] + "s") if plural \
                    else e["first"]
            else:
                txt = (e["plural"] or e["text"] + "s") if plural \
                    else e["text"]
            if macro[0] == "G":
                txt = txt[:1].upper() + txt[1:]
            # a term name may itself carry math ("$\sigma$-algebra"): it is
            # injected AFTER the page-level math protection, so protect it
            # here or the leftover-command guard trips on its macros
            txt = self.protect(txt, self.mstore, r"(?<!\\)\$[^$]+\$", "M")
            txt = html.escape(txt, quote=False)
            return (f'<a href="{k}.html">{txt}</a>'
                    if k in self.published and k != self.key else txt)
        t = re.sub(r"\\([Gg]ls(?:pl)?)\{([\w-]+)\}", gls, t)
        # \glslink{key}{text}: the German translation writes a linked term in
        # an inflected form this way (dem tiefen Netz); the key is linked,
        # the text shown as written, and the key counts as used
        def glslink(m):
            k, txt = m.group(1), m.group(2)
            self.seen.add(k)
            # \glslink{key}{} is the translator's invisible link: the key is
            # kept for the structural guard where the German compound has
            # absorbed its word ("EM-Algorithmus" for "EM algorithm", issue
            # #40); nothing is drawn, not even an empty anchor
            if not txt:
                return ""
            txt = self.protect(txt, self.mstore, r"(?<!\\)\$[^$]+\$", "M")
            txt = html.escape(txt, quote=False)
            return (f'<a href="{k}.html">{txt}</a>'
                    if k in self.published and k != self.key else txt)
        t = re.sub(r"\\glslink\{([\w-]+)\}\{([^{}]*)\}", glslink, t)

        # \glsgen{key} and \glsdatpl{key}: the case commands of the German
        # edition (2026-12-21). The genitive and the dative plural live in
        # the entry's user1 and user2 fields, which the term table fills, so
        # the running text names a case and never spells a form.
        def glscase(m):
            macro, k = m.group(1), m.group(2)
            e = self.entries.get(k) or {}
            self.seen.add(k)
            field = "user1" if macro.lower().endswith("gen") else "user2"
            txt = e.get(field) or e.get("text") or e.get("first") or k
            if macro[0] == "G":
                txt = txt[:1].upper() + txt[1:]
            txt = self.protect(txt, self.mstore, r"(?<!\\)\$[^$]+\$", "M")
            txt = html.escape(txt, quote=False)
            return (f'<a href="{k}.html">{txt}</a>'
                    if k in self.published and k != self.key else txt)
        t = re.sub(r"\\([Gg]lsgen|[Gg]lsdatpl)\{([\w-]+)\}", glscase, t)

        # citations
        def cite(m):
            macro = m.group(1)
            locator = (m.group(2) or "").replace("~", " ")
            if self.locale == "de":
                locator = localize_locator(locator, "de")
            keys = [k.strip() for k in m.group(3).split(",")]
            parts = []
            for i, k in enumerate(keys):
                b = self.bib.get(k)
                if not b:
                    parts.append(k)
                    continue
                if k not in self.cited:
                    self.cited.append(k)
                if macro == "citet":
                    parts.append(cite_textual(
                        b, locator if i == len(keys) - 1 else "", self.locale))
                else:
                    parts.append(
                        f"{cite_names(b['surnames'], self.locale)}, {b['year']}")
            if macro == "citet":
                return "; ".join(parts)
            inner = "; ".join(parts) + (f", {locator}" if locator else "")
            return inner if macro == "citealp" else f"({inner})"
        t = re.sub(r"\\(citep|citet|cite|citealp)(?:\[([^\]]*)\])?"
                   r"(?:\[[^\]]*\])?\{([^}]*)\}", cite, t)

        # formatting
        t = re.sub(r"\\url\{([^}]*)\}",
                   lambda m: '<a href="{0}">{0}</a>'.format(
                       m.group(1).replace("\\#", "#").replace("\\&", "&amp;")),
                   t)
        t = re.sub(r"\\texttt\{([^}]*)\}", r"<code>\1</code>", t)
        t = re.sub(r"\\emph\{([^}]*)\}", r"<em>\1</em>", t)
        t = re.sub(r"\\textbf\{([^}]*)\}", r"<strong>\1</strong>", t)
        t = re.sub(r"\\textit\{([^}]*)\}", r"<em>\1</em>", t)

        # lists
        t = re.sub(r"\\begin\{itemize\}", "<ul>", t)
        t = re.sub(r"\\end\{itemize\}", "</li></ul>", t)
        t = re.sub(r"\\begin\{enumerate\}", "<ol>", t)
        t = re.sub(r"\\end\{enumerate\}", "</li></ol>", t)
        t = re.sub(r"(<[uo]l>)\s*\\item\s*", r"\1<li>", t)
        t = re.sub(r"\\item\s*", "</li><li>", t)
        # strip a vestigial TeX grouping brace wrapping an item's lead term
        # (\item {binary RVs} -> <li>{binary RVs}); \gls/macros are already
        # expanded by now, so the group carries no nested braces and would
        # otherwise reach the page as literal "{...}"
        t = re.sub(r"(<li>)\s*\{([^{}]*)\}", r"\1\2", t)

        # LaTeX accents and escaped specials -> Unicode, in running prose
        # (math is already protected as placeholders). These are backslash +
        # NON-letter sequences (\'e, \&, ...), so the leftover-command guard
        # below -- which matches only \word -- never sees them and they would
        # otherwise reach the page verbatim (e.g. "Mat\'ern", "Law \& Tech").
        # Run before the ~ -> space rule below so a \~ accent survives it.
        _comb = {"'": "\u0301", "`": "\u0300", "^": "\u0302", '"': "\u0308",
                 "~": "\u0303", "=": "\u0304", ".": "\u0307"}
        t = re.sub(r"""\\(['`^"~=.])\{?([A-Za-z])\}?""",
                   lambda m: unicodedata.normalize(
                       "NFC", m.group(2) + _comb[m.group(1)]), t)
        # letter-form accents (\H{o}, \v{s}, \c{c}, ...) reach prose through
        # glossary and bib names ("Erd\H{o}s"). Braced form only, so a stray
        # \r or \u macro in prose is never mistaken for an accent.
        _lcomb = {"H": "̋", "v": "̌", "c": "̧", "u": "̆",
                  "k": "̨", "r": "̊", "d": "̣", "b": "̱"}
        t = re.sub(r"\\([Hvcukrdb])\{([A-Za-z])\}",
                   lambda m: unicodedata.normalize(
                       "NFC", m.group(2) + _lcomb[m.group(1)]), t)
        for _esc, _ch in (("\\&", "&amp;"), ("\\#", "#"), ("\\%", "%"),
                          ("\\_", "_"), ("\\{", "{"), ("\\}", "}"),
                          ("\\$", "$")):
            t = t.replace(_esc, _ch)

        t = t.replace("---", "\u2014").replace("--", "\u2013")
        t = t.replace("~", " ").replace("\\,", " ")
        # LaTeX control space "\ " (backslash followed by whitespace, as in
        # "Fig.\ 1", "cf.\ Bishop", "i.i.d.\ assumption") reaches running prose,
        # but the leftover-command guard below matches only "\word", so it slips
        # through and renders as a literal backslash. Collapse it to a single
        # space. The negative lookbehind leaves paragraph breaks ("\\") intact,
        # and matching one whitespace char also handles the line-end form
        # ("See Fig.\" wrapped onto the next line).
        t = re.sub(r"(?<!\\)\\[ \t\r\n]", " ", t)
        t = re.sub(r"\\(?:noindent|centering|smallskip|medskip|bigskip)\b",
                   "", t)
        t = re.sub(r"``|''", '"', t)

        # paragraph breaks: top-level \\ separators
        paras = [p.strip() for p in re.split(r"\\\\", t) if p.strip()]
        out = "\n".join(f"<p>{p}</p>" if not p.startswith("\u0000FIG")
                        else p for p in paras)
        leftovers = re.findall(r"\\[a-zA-Z]+", re.sub(
            "\u0000(?:M|FIG)\\d+\u0000", "", out))
        allowed = {"\\item", "\\eqref"}
        bad = [c for c in leftovers if c not in allowed]
        if bad:
            raise RuntimeError(f"unconverted LaTeX commands: "
                               f"{sorted(set(bad))[:6]}")
        return out

    # ---- figures ----------------------------------------------------------
    def float_inner(self, figtex):
        """Split a float's source into (inner, caption).

        The caption is lifted out, the float and center wrappers and
        every \\label dropped, and the glossary calls in node text
        flattened to the term's own words, which is what a figure
        compiled as its own document can typeset. Shared with the
        fallback path, so an English stand-in figure is prepared
        exactly as the translation's own would have been.
        """
        m = re.search(r"\\caption\*?\s*\{", figtex)
        capttext = ""
        if m:
            depth, i = 1, m.end()
            while i < len(figtex) and depth:
                depth += {"{": 1, "}": -1}.get(figtex[i], 0)
                i += 1
            capttext = figtex[m.end():i - 1]
            inner = figtex[:m.start()] + figtex[i:]
        else:
            inner = figtex
        inner = re.sub(r"\\label\{[^}]*\}", "", inner)
        capttext = strip_caption_heading(capttext)
        inner = re.sub(r"\\begin\{(figure|table|algorithm)\}(\[[^\]]*\])?",
                       "", inner)
        inner = re.sub(r"\\end\{(figure|table|algorithm)\}", "", inner)
        inner = re.sub(r"\\begin\{center\}|\\end\{center\}|\\centering",
                       "", inner).strip()
        # strip any remaining \caption{...} groups (balanced braces)
        while True:
            cm = re.search(r"\\caption\*?\s*\{", inner)
            if not cm:
                break
            depth, j = 1, cm.end()
            while j < len(inner) and depth:
                depth += {"{": 1, "}": -1}.get(inner[j], 0)
                j += 1
            inner = inner[:cm.start()] + inner[j:]
        # figures may use glossary links in node text: resolve to plain text
        def figls(m):
            # fig_names, when set, carries the names the FIGURE prints: the
            # German converter sets it to the German link entries, while
            # fig_entries stays the English table it is elsewhere (the
            # See-also chips read the ENGLISH description from it). Before
            # this a German page compiled its figures with the English
            # names and the SVG was byte-identical to the English one
            # (relay #127, finding 3; 2027-01-01)
            e = (getattr(self, "fig_names", None) or self.fig_entries).get(m.group(2))
            if not e:
                return m.group(2)
            txt = (e["plural"] or e["text"] + "s") if "pl" in m.group(1) \
                else e["text"]
            if m.group(1)[0] == "G":
                txt = txt[:1].upper() + txt[1:]
            return txt
        inner = re.sub(r"\\([Gg]ls(?:pl)?)\{([\w-]+)\}", figls, inner)
        inner = re.sub(r"\\glslink\{[\w-]+\}\{([^{}]*)\}", r"\1", inner)
        # \figtext{words} prints its argument; the standalone figure preamble
        # does not load ml_macros.tex for it, and after figls the argument
        # holds no braces, so the wrapper comes off here. The German
        # translation has already put the German words inside it.
        inner = re.sub(r"\\figtext\{([^{}]*)\}", r"\1", inner)
        return inner, capttext

    def figure_html(self, figtex, kind, num, labels, eqlabels=None):
        env = self.float_names[kind]
        # the alt text first, then the float without it: nothing below may
        # see the macro's words (relay #101). A German figure carries the
        # translated \alttext, so the German page gets a German alt.
        alt_text = alttext_of(figtex)
        figtex = strip_alttext(figtex)
        cap = field(figtex, r"caption\s*") or ""
        # \caption*{} too: the Roman-numbered table style hand-sets its
        # heading inside a starred caption ("\scshape TABLE \thetable \\
        # Relation ... Representing a Dataset of Cows"), and dataset's
        # Table 1 was published with an empty figcaption (daily review
        # 2026-10-23). The heading prefix is dropped, since the figcaption
        # already prints "Table 1:".
        inner, capttext = self.float_inner(figtex)

        # A figure is compiled as its own document, so \eqref inside it has
        # no target and LaTeX typesets "(??)" -- which is what the arrows of
        # learnrate's gradient-step figure showed on the live site. Resolve
        # it to the number the page itself displays: MathJax numbers the
        # entry's unstarred AMS displays in document order, and
        # equation_numbers reproduces that numbering.
        def figref(m):
            kind, lab = m.group(1), m.group(2)
            if (eqlabels or {}).get(lab):
                return ("(%d)" if kind == "eqref" else "%d") % eqlabels[lab]
            if lab in labels:
                return str(labels[lab][1])
            return m.group(0)
        inner = re.sub(r"\\(eqref|ref)\{([^}]*)\}", figref, inner)

        if kind == "algorithm":
            # algorithmic is a list environment, and a standalone document
            # gives a list no line width to lay out against: lualatex fails
            # with "Something's wrong--perhaps a missing \\item". A minipage
            # supplies the width the list needs.
            inner = ("\\begin{minipage}{12cm}\n" + inner.strip()
                     + "\n\\end{minipage}")

        svg_rel = f"fig/{self.key}-{FLOAT_ANCHOR[kind]}{num}.svg"
        out_svg = os.path.join(self.out_terms_dir, svg_rel)
        os.makedirs(os.path.dirname(out_svg), exist_ok=True)
        try:
            fig_sha = compile_figure(inner, out_svg)
        except Exception as err:
            en_fig = (self.fig_fallback(self.key, kind, num)
                      if self.fig_fallback else None)
            if en_fig is None:
                raise
            print(f"WARNING: {self.key} {kind} {num} did not compile from "
                  f"this translation ({err}); using the English figure",
                  file=sys.stderr)
            en_inner, _en_cap = self.float_inner(strip_alttext(en_fig))
            fig_sha = compile_figure(en_inner, out_svg)

        # caption through the same prose pipeline (math re-protected);
        # this runs after the page-level math restore, so restore locally
        cap_tex = self.protect(capttext, self.mstore,
                               r"(?<!\\)\$[^$]+\$", "M")
        cap_html = self.prose(cap_tex, labels)
        cap_html = re.sub(r"^<p>|</p>$", "", cap_html)
        cap_html = re.sub("\u0000M(\\d+)\u0000",
                          lambda m: html.escape(self.mstore[int(m.group(1))],
                                                quote=False), cap_html)
        # the author's alt text where the figure has one, else the
        # placeholder every figure carried before relay #101
        alt_attr = (html.escape(alt_text, quote=True) if alt_text
                    else f"{env} {num} {self.alt_of} {self.key}")
        return (f'<figure id="{FLOAT_ANCHOR[kind]}-{num}">'
                f'<img src="{svg_rel}?v={fig_sha}" '
                f'alt="{alt_attr}" loading="lazy">'
                f"<figcaption>{env} {num}: {cap_html}</figcaption></figure>")


# ------------------------------------------------------------------ rendering
# The tab icon, the 180 px iOS home-screen icon and the legacy /favicon.ico
# that every browser requests unasked: 926 failed favicon requests and 30 for
# the touch icon in the 25-day GoAccess window to 2026-10-17, on a site a
# quarter of whose visitors read on iOS. The drawing is the main ML picture,
# three data points and a hypothesis line (assets/favicon.svg, .ico, .png).
ICON_FILES = ("favicon.svg", "favicon.ico", "apple-touch-icon.png")
ICON_LINKS = ('<link rel="alternate" type="application/rss+xml" '
              'title="The summaries, read aloud" href="/podcast.xml">\n'
              '<link rel="icon" href="/favicon.svg" type="image/svg+xml">\n'
              '<link rel="icon" href="/favicon.ico" sizes="32x32">\n'
              '<link rel="apple-touch-icon" href="/apple-touch-icon.png">\n')


# Cookieless page counter (GoatCounter), self-hosted on the same box that
# serves the site, so a page view never reaches a third party and no request
# goes to a CDN -- no cookies, no personal data, hence no consent banner. Emitted
# into every page() shell; the redirect stubs below deliberately skip it, since a
# stub only runs location.replace() and its target does the counting.
COUNTER = ('<script data-goatcounter="https://stats.dictionaryofml.org/count"\n'
           '        async src="https://stats.dictionaryofml.org/count.js"></script>\n')


def page(title, body, extra_head="", footer_funding=True):
    """footer_funding=False for a page that already carries the funding
    acknowledgement in its body -- the landing page prints it under the title,
    and printing it in the footer as well would show it twice."""
    body, extra_head = prerender_math(body, extra_head)
    return (f'<!DOCTYPE html>\n<html lang="en">\n<head>\n<meta charset="utf-8">\n'
            f'<meta name="viewport" content="width=device-width, initial-scale=1">\n'
            f"{ICON_LINKS}"
            f"<title>{html.escape(title)}</title>\n{extra_head}"
            f"<style>{CSS}</style>\n{COUNTER}</head>\n<body>\n<main>\n{body}\n</main>\n"
            f"{footer_html(funding=footer_funding)}\n"
            f"</body>\n</html>\n")


def strip_abbr(name):
    return re.sub(r"\s*\([^)]*\)\s*$", "", name)


def title_name(entry, key=""):
    """The term as its typeset PDF titles it: the whole name= field, the
    trailing parenthetical included -- "independent and identically
    distributed (i.i.d.)", not "independent and identically distributed".
    export_terms.py takes the PDF title from name= untouched, so a page
    that strips the parenthetical disagrees with the PDF it links to, and
    with the BibTeX box beside it. strip_abbr stays for the places where
    the abbreviation would be noise: a term named inside running prose, a
    See-also link, a plural built from the name."""
    name = (entry.get("name") or key) if isinstance(entry, dict) else entry
    # LaTeX spacing commands print as a space, so the PDF title of iidasspt
    # reads "(i.i.d. assumption)". The page must not show the backslash that
    # produced it; strip_abbr used to hide this by dropping the whole
    # parenthetical. Math stays as it is -- MathJax renders the h1.
    name = re.sub(r"\\[,;:!]|\\(?= )", "", name).replace("~", " ")
    return re.sub(r"\s{2,}", " ", name).strip()


def deaccent(s):
    """LaTeX accents -> Unicode, for term names used OUTSIDE the prose
    pipeline (See-also lines, symbol-page cross-references): "Erd\\H{o}s"
    otherwise reaches the page verbatim. Math in a name ($\\sigma$-algebra)
    is left alone — MathJax renders it client-side."""
    _comb = {"'": "́", "`": "̀", "^": "̂", '"': "̈",
             "~": "̃", "=": "̄", ".": "̇",
             "H": "̋", "v": "̌", "c": "̧", "u": "̆",
             "k": "̨", "r": "̊", "d": "̣", "b": "̱"}
    s = re.sub(
        r"""\\(['`^"~=.])\{?([A-Za-z])\}?|\\([Hvcukrdb])\{([A-Za-z])\}""",
        lambda m: unicodedata.normalize(
            "NFC", (m.group(2) or m.group(4)) + _comb[m.group(1) or
                                                      m.group(3)]), s)
    # Letter macros that are not an accent over a letter, so the pattern above
    # cannot reach them ("Gau\\ss", "J\\o rgensen"). A duplicate deaccent with
    # a table for these sat earlier in this file and was shadowed by this one,
    # which silently dropped the coverage; the lookahead keeps \\operatorname
    # and \\lambda out of it.
    _letters = {"ss": "ß", "aa": "å", "AA": "Å", "o": "ø", "O": "Ø",
                "l": "ł", "L": "Ł", "ae": "æ", "AE": "Æ",
                "oe": "œ", "OE": "Œ"}
    # "\\o rgensen": LaTeX ends the macro on the space and prints none, so the
    # brace pair or a single space/tab terminator is consumed with it.
    return re.sub(r"\\(ss|aa|AA|ae|AE|oe|OE|o|O|l|L)(?![A-Za-z])(\{\}|[ \t])?",
                  lambda m: _letters[m.group(1)], s)


def name_text(s):
    """Term name for a non-prose surface (See-also and Synonyms lines,
    symbol-page cross-references). deaccent covers the accents; this adds
    the dash and spacing macros the prose converter applies and this path
    bypasses, so "Ljung--Box test" no longer reaches the page with the
    double hyphen visible. Seven glossary names carry the LaTeX en dash
    (Mann--Whitney, Kruskal--Wallis, Johnson--Lindenstrauss, ...), so the
    fault is not specific to one entry. Math stays as it is -- MathJax
    renders it client-side."""
    s = deaccent(s)
    s = s.replace("---", "\u2014").replace("--", "\u2013")
    s = re.sub(r"\\[,;:!]|\\(?= )", "", s).replace("~", " ")
    return re.sub(r"\s{2,}", " ", s).strip()


_DETEX_MACROS = None
_DETEX_MACROS1 = None
_DETEX_MACROSN = None


# One level of brace nesting inside a macro argument: "\mvnormal{\mu}
# {\sigma^{2}}" has "{2}" inside its second argument, and a [^{}]* argument
# pattern cannot match it, so the macro fell through to the leftover sweep
# and gaussrv published "μσ2" (daily review 2026-10-26).
_NEST = r"(?:[^{}]|\{[^{}]*\})*"


def _balanced_arg(t, i):
    """The body of the brace group starting at t[i], and the index after it.

    Returns (None, i) when t[i] is not "{" or the group never closes.
    """
    if i >= len(t) or t[i] != "{":
        return None, i
    depth = 0
    for j in range(i, len(t)):
        if t[j] == "{":
            depth += 1
        elif t[j] == "}":
            depth -= 1
            if depth == 0:
                return t[i + 1:j], j + 1
    return None, i


def _braced_macro(t, name, nargs, tpl):
    """Rewrite every "\\name" and its NARGS braced arguments as TPL.

    TPL carries the arguments as "#1" and "#2", as the macro tables do.

    _NEST reaches one level of nesting only, so a "[^{}]*" argument pattern
    misses an argument that itself carries a brace group, and the macro then
    falls through to the leftover-command sweep, which drops the name and
    keeps the argument: "$\\sqrt{\\ln(2/\\delta)/(2|\\mathcal{D}^{(\\rm test)}|)}$"
    was published without its square root, so terms.json gave the Hoeffding
    bounds of testset, trainerr and valerr as the quantity under the root
    (daily review 2026-10-30).  Reading the arguments as balanced groups is
    what no fixed nesting depth can do.
    """
    out, i = [], 0
    pat = re.compile(r"\\" + name + r"(?![a-zA-Z])\s*")
    while True:
        m = pat.search(t, i)
        if not m:
            break
        args, k = [], m.end()
        for _ in range(nargs):
            while k < len(t) and t[k].isspace():
                k += 1
            body, k2 = _balanced_arg(t, k)
            if body is None:
                break
            args.append(body)
            k = k2
        if len(args) < nargs:
            out.append(t[i:m.end()])      # no argument to read: leave as is
            i = m.end()
            continue
        out.append(t[i:m.start()])
        rep = tpl
        for n, arg in enumerate(args, start=1):
            rep = rep.replace(f"#{n}", arg)
        out.append(rep)
        i = k
    out.append(t[i:])
    return "".join(out)


_ACCENT_MARKS = {"'": "\u0301", "`": "\u0300", "^": "\u0302",
                 '"': "\u0308", "~": "\u0303", "=": "\u0304",
                 ".": "\u0307"}
# Accent commands whose name is a LETTER (\c{c} cedilla, \H{o} double acute,
# \v{s} caron). These are only recognizable in their braced form, because the
# name is also the first letter of ordinary macros: an unbraced rule turns
# \cdot into "ḑot", \caption into "a̧ption", \circ into "i̧rc". The HTML path
# has always required the braces (see the _lcomb rule in the detex of the page
# body); plain_prose did not, and the daily published-site review of
# 2026-11-01 found the result in the terms.json export — 27 corruptions across
# 17 entries, among them hilbertspace, kernelmethod, innerproduct and logloss.
# Math decorations, as the combining mark each one leaves on the symbol it
# decorates. Deliberately disjoint from _LETTER_ACCENTS below: a mark from
# that table surviving in an exported field means an accent command misfired,
# which is what check_export_surfaces screens as MANGLED, while a mark from
# this one is a hat or a bar the export is supposed to carry.
_MATH_DECORATIONS = {"widehat": "\u0302", "hat": "\u0302",
                     "widetilde": "\u0303", "tilde": "\u0303",
                     "overline": "\u0304", "bar": "\u0304",
                     "vec": "\u20d7", "dot": "\u0307", "ddot": "\u0308"}


_DECORATION_WORDS = {"overline": "bar", "bar": "bar", "widehat": "hat",
                     "hat": "hat", "widetilde": "tilde", "tilde": "tilde",
                     "vec": "vec", "dot": "dot", "ddot": "ddot"}


def _functional_decoration(t, words=None):
    """\\overline{\\innerprod{v}{u}} -> bar(⟨ v, u ⟩), for a decoration the
    combining-mark pass cannot place because its argument is not a single
    character. Dropping the command instead loses the only thing the bar
    said, which is what published a false claim of conjugate symmetry."""
    words = words or _DECORATION_WORDS
    pat = re.compile(r"\\(" + "|".join(sorted(words, key=len, reverse=True))
                     + r")\s*\{")
    out, pos = [], 0
    for m in pat.finditer(t):
        if m.start() < pos:
            continue
        depth, i = 1, m.end()
        while i < len(t) and depth:
            depth += (t[i] == "{") - (t[i] == "}")
            i += 1
        if depth:
            continue
        out.append(t[pos:m.start()])
        out.append(f"{words[m.group(1)]}({t[m.end():i - 1]})")
        pos = i
    out.append(t[pos:])
    return "".join(out)


def _decorate(m):
    """\\widehat{v} -> v̂ : the mark on the first character, NFC-composed
    where a precomposed form exists (â), left combining where none does
    (x̂)."""
    inner = m.group(2)
    if not inner:
        return inner
    return (unicodedata.normalize("NFC", inner[0] + _MATH_DECORATIONS[m.group(1)])
            + inner[1:])


_LETTER_ACCENTS = {"H": "\u030b", "v": "\u030c", "c": "\u0327",
                   "u": "\u0306", "k": "\u0328", "r": "\u030a",
                   "d": "\u0323", "b": "\u0331"}


def detex_meta(s):
    """Plain-text form of TeX prose for contexts where no MathJax runs:
    <title>, meta description, Open Graph and citation_* tags, JSON-LD,
    the landing-page index and the Baukasten labels. "$k$-means" was
    reaching browser tabs and search snippets verbatim, dollars and all.
    Math spans are reduced to readable text: book macros are expanded via
    the same ml_macros.tex table MathJax uses ("$\\nrcluster$" -> "k"),
    formatting wrappers are unwrapped (\\mathcal{D} -> D), and leftover
    commands, braces and script markers are dropped."""
    global _DETEX_MACROS
    if _DETEX_MACROS is None:
        _DETEX_MACROS = {}
        global _DETEX_MACROS1, _DETEX_MACROS2, _DETEX_MACROSN
        _DETEX_MACROS1 = {}
        _DETEX_MACROS2 = {}
        # Arity 3 and up, keyed by arity. The builder used to stop at two,
        # so a macro of three arguments was in no table at all: the
        # leftover-command sweep dropped its name and the brace strip
        # flattened its arguments into one run. terms.json published
        # kernelridgeregression's \innerprodgeneric{h}{\phi(x)}{H} as
        # "hφ(x)H" and kmeans's \bregmandiv{x}{h(x)}{\phi} as "xh(x)φ",
        # both reported by the published-site review of 2026-11-26
        # (companion issue #29). ml_macros.tex defines twelve such
        # macros, \mdp taking five.
        _DETEX_MACROSN = {}
        for k, v in mathjax_macros().items():
            if isinstance(v, str):
                _DETEX_MACROS[k] = v
            elif isinstance(v, list) and v[1] == 0:  # zero-arg list form
                _DETEX_MACROS[k] = v[0]
            elif isinstance(v, list) and v[1] == 1:  # one-arg list form
                _DETEX_MACROS1[k] = v[0]
            elif isinstance(v, list) and v[1] == 2:  # two-arg list form
                _DETEX_MACROS2[k] = v[0]
            elif isinstance(v, list) and isinstance(v[1], int) and v[1] > 2:
                _DETEX_MACROSN.setdefault(v[1], {})[k] = v[0]
        _DETEX_MACROS.update({          # base-TeX symbols the table lacks
            "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ",
            "epsilon": "ε", "varepsilon": "ε", "eta": "η", "theta": "θ",
            "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν", "pi": "π",
            "rho": "ρ", "sigma": "σ", "tau": "τ", "phi": "φ", "psi": "ψ",
            "omega": "ω", "Delta": "Δ", "Gamma": "Γ", "Lambda": "Λ",
            "Sigma": "Σ", "Theta": "Θ", "Omega": "Ω", "Phi": "Φ",
            "ell": "ℓ", "infty": "∞", "times": "×", "cdot": "·",
            "to": "→", "rightarrow": "→", "in": "∈", "sim": "~",
            "leq": "≤", "geq": "≥", "ldots": "…", "dots": "…",
            # \cdots is the one the chains write ("H(1) ⊆ ⋯ ⊆ H(C)", modelsel;
            # issue #30): without it the relation stood twice with nothing between
            "cdots": "⋯", "vdots": "⋮", "ddots": "⋱",
            # \le and \ge are the spellings the chapters mostly use, and
            # without them the leftover-command sweep dropped the relation
            # itself: gd's description published "each step decreases the
            # function value, f(w(t+1)) f(w(t))" (daily review 2026-10-26).
            "le": "≤", "ge": "≥", "ll": "≪", "gg": "≫", "ne": "≠"})
        # Named operators must survive as their own names. The leftover-
        # command sweep below drops any macro this table does not carry,
        # and dropping an operator leaves its arguments reading as a
        # different expression: "$\log 2$" published as "2" (so
        # logloss's abstract said "Divided by 2 it is an upper bound",
        # which is false), and "$\exp(-\eta^{2}/2)$" as "(-η2/2)".
        _DETEX_MACROS.update({op: op for op in (
            "log", "exp", "ln", "sin", "cos", "tan", "sinh", "cosh",
            "tanh", "arcsin", "arccos", "arctan", "min", "max", "inf",
            "sup", "lim", "limsup", "liminf", "det", "dim", "deg",
            "ker", "gcd", "Pr", "arg", "argmin", "argmax", "sgn",
            "sign", "rank", "tr", "diag", "softmax", "relu")})
        # Symbols whose loss changes the mathematics rather than the
        # prettiness: "$\mA^{\top}$" was published as "A" (257 spans
        # across the descriptions terms.json carries), "$f \circ g$" as
        # "f g", "$\sum_{r} x$" as "r x".
        _DETEX_MACROS.update({
            "top": "ᵀ", "circ": "∘", "sum": "Σ", "prod": "Π", "int": "∫",
            "nabla": "∇", "partial": "∂", "pm": "±", "mp": "∓",
            "approx": "≈", "neq": "≠", "equiv": "≡", "propto": "∝",
            "subset": "⊂", "subseteq": "⊆", "supseteq": "⊇",
            "cup": "∪", "cap": "∩", "mid": "|", "forall": "∀",
            "exists": "∃", "notin": "∉", "emptyset": "∅",
            "iff": "⟺", "Longleftrightarrow": "⟺", "longleftrightarrow": "⟷",
            "implies": "⟹", "Longrightarrow": "⟹", "longrightarrow": "⟶",
            "impliedby": "⟸", "Longleftarrow": "⟸", "leftrightarrow": "↔",
            "Leftarrow": "⇐", "nmid": "∤", "parallel": "∥", "angle": "∠",
            "langle": "⟨", "rangle": "⟩", "lvert": "|", "rvert": "|",
            # Set difference carries the meaning of the line it sits on:
            # kfoldcv's "D(train) := D \\setminus D(b)" published as
            # "D(train) := D D(b)", which reads as a product of the two
            # sets (companion issue #29).
            "setminus": "∖", "backslash": "\\",
            # \norm expands to "\Vert {#1} \Vert", so without these the
            # norm bars were dropped too and "$\norm{\weights} \leq 1$"
            # published as "w ≤ 1" -- the same loss of the mathematics.
            "lVert": "‖", "rVert": "‖", "Vert": "‖", "vert": "|", "mapsto": "↦", "leftarrow": "←",
            "Rightarrow": "⇒", "Leftrightarrow": "⇔", "ast": "*",
            "star": "⋆", "oplus": "⊕", "otimes": "⊗", "perp": "⊥",
            # The colon of a map's signature and the big operators: without
            # them "$h\\colon\\mathcal{X}\\rightarrow\\mathcal{Y}$" published as
            # "h→Y" and "$\\bigcup_{\\hat{y}} \\partial R$" as "ŷ ∂ R" (decisionboundary,
            # decisionregion; companion issue #55). The colon was lost twice
            # over: unknown, and then glued to the unwrapped "X" so the
            # leftover sweep took both -- see the guard before the unwrap.
            "colon": ":", "bigcup": "⋃", "bigcap": "⋂", "bigoplus": "⨁",
            "bigotimes": "⨂", "bigvee": "⋁", "bigwedge": "⋀", "coprod": "∐",
            "iint": "∬", "oint": "∮", "bigsqcup": "⨆"})

    def plain_math(tex):
        # An escaped brace is a LITERAL brace of the mathematics, not a
        # grouping brace, and the brace strip at the end of this function
        # removed it with the rest: the set "$\\{-1, +1\\}$" published as
        # "-1, +1" and a min over a two-element set as "min|x - x'|, 24 -
        # |x - x'|", so a set read as a list and a min as a bare term
        # (companion issue #29). They are held aside here rather than at
        # the end, so the argument balancing in between cannot mistake one
        # for a group either.
        t = tex.replace("\\{", "\x01").replace("\\}", "\x02")
        # \\complexconjugate expands to \\overline, and from there the two
        # meanings of the book's bar are indistinguishable. It is turned
        # into a function call before the expansion, so the transliteration
        # says conj(...) where the mathematics says a conjugate.
        t = _functional_decoration(t, {"complexconjugate": "conj"})
        # One-argument book macros first: the leftover-command sweep below
        # drops the macro name and keeps its argument, so "$\covmtx{\featurevec}$"
        # (\mathbf{C}^{(\mathbf{x})}) was published as "x" and covmtx's
        # positive-semidefiniteness read "vᵀ x v ≥ 0" (daily review
        # 2026-10-23). Substituting #1 keeps the symbol: "C(x)".
        # Two-argument macros go first, for the same reason: dropping
        # \mvnormal{\mu}{\sigma^{2}} (\mathcal{N}\left(#1,#2\right))
        # left its arguments reading as a product, so gaussrv published
        # "denoted by μσ2" (daily review 2026-10-26).
        for nargs in sorted(_DETEX_MACROSN, reverse=True):
            for _ in range(4):
                t2 = t
                for name, tpl in _DETEX_MACROSN[nargs].items():
                    if "\\" + name in t2:
                        t2 = _braced_macro(t2, name, nargs, tpl)
                if t2 == t:
                    break
                t = t2
        for _ in range(4):
            t2 = t
            for name, tpl in _DETEX_MACROS2.items():
                if "\\" + name in t2:
                    t2 = _braced_macro(t2, name, 2, tpl)
            if t2 == t:
                break
            t = t2
        for _ in range(4):
            t2 = t
            for name, tpl in _DETEX_MACROS1.items():
                if "\\" + name in t2:
                    t2 = _braced_macro(t2, name, 1, tpl)
            if t2 == t:
                break
            t = t2
        for _ in range(8):                    # zero-arg macro expansion
            t2 = re.sub(r"\\([a-zA-Z]+)",
                        lambda m: _DETEX_MACROS.get(m.group(1), m.group(0)),
                        t)
            if t2 == t:
                break
            t = t2
        for _ in range(4):                    # symbols carrying arguments
            t2 = _braced_macro(t, "sqrt", 1, "\u221a(#1)")
            t2 = _braced_macro(t2, "frac", 2, "(#1)/(#2)")
            # \tfrac and \dfrac are \frac in another size, and without them
            # the leftover-command sweep dropped the name and juxtaposed the
            # arguments: onlinelearning's "\tfrac{3}{2} DG\sqrt{T}" published
            # as "32 DG√(T)", a bound 21 times too large (published-site
            # review 2026-12-01, companion issue #33)
            t2 = _braced_macro(t2, "tfrac", 2, "(#1)/(#2)")
            t2 = _braced_macro(t2, "dfrac", 2, "(#1)/(#2)")
            t2 = _braced_macro(t2, "binom", 2, "C(#1,#2)")
            t2 = _braced_macro(t2, "tbinom", 2, "C(#1,#2)")
            t2 = _braced_macro(t2, "dbinom", 2, "C(#1,#2)")
            if t2 == t:
                break
            t = t2
        # An unknown command directly before a wrapper would be glued to the
        # wrapper's unwrapped argument ("\\colon\\mathcal{X}" -> "\\colonX") and
        # the leftover sweep would then drop the argument with it (issue #55)
        t = re.sub(r"(\\[a-zA-Z]+)(?=\\(?:mathbf|mathcal|mathbb|mathrm|mathsf|mathit|"
                   r"mathfrak|boldsymbol|bm|text|textrm|operatorname|underline)\s*\{)",
                   r"\1 ", t)
        for _ in range(4):                    # unwrap formatting commands
            t = re.sub(r"\\(?:mathbf|mathcal|mathbb|mathrm|mathsf|mathit|"
                       r"mathfrak|boldsymbol|bm|text|textrm|operatorname|"
                       r"underline)"
                       r"\s*\{([^{}]*)\}", r"\1", t)
            # the same commands written without braces ("\mathbf v"), so a
            # decoration wrapping one still finds a bare symbol underneath
            t = re.sub(r"\\(?:mathbf|mathcal|mathbb|mathrm|mathsf|mathit|"
                       r"mathfrak|boldsymbol|bm)\s*(?=[A-Za-z0-9])", "", t)
            # A decoration is NOT formatting. Unwrapping \widehat{v} to "v"
            # deletes the only thing that told it apart from the v beside
            # it, and innerproduct published "the approximation error v - v
            # is orthogonal" (daily review, 2026-11-02). Each decoration is
            # carried over as its combining mark, on the first character of
            # what it decorates.
            # a macro of the book expands through an alias to a braced
            # group ("\\weights" -> "\\vw" -> "{\\mathbf w}"), so the
            # decoration below would face "\\widehat{{w}}"
            t = re.sub(r"\{\s*\{([^{}]*)\}\s*\}", r"{\1}", t)
            t = re.sub(r"\\(widehat|hat|widetilde|tilde|overline|bar|vec|"
                       r"ddot|dot)\s*\{([^{}\\]*)\}", _decorate, t)
            # A decoration whose argument is not a bare symbol has no
            # character to carry the mark, and the leftover sweep below
            # then deleted the command and kept the argument: the
            # innerproduct record read "conjugate symmetry, ⟨u,v⟩ =
            # ⟨v,u⟩", which is the REAL symmetry it is supposed to
            # replace (relay #111, 2026-12-21). It becomes a function
            # call instead, which says what the bar said. It runs after
            # the loop, so a decorated Greek letter or macro ("\\widehat{
            # \\mu}") has become a character by then and still gets its
            # mark; only what cannot carry one becomes a call.
        t = _functional_decoration(t)
        t = re.sub(r"\\[,;:!\s]", " ", t)     # spacing macros
        t = re.sub(r"\\[a-zA-Z]+\s*", "", t)  # leftover commands
        t = re.sub(r"[{}\\]", "", t)
        t = re.sub(r"[_^]", "", t)            # keep script content, drop marker
        t = t.replace("\x01", "{").replace("\x02", "}")
        return re.sub(r"\s+", " ", t).strip()

    def plain_prose(t):
        """TeX that never reaches MathJax either, because it is prose.

        detex_meta used to touch only math spans, so emphasis wrappers,
        accents and escaped punctuation travelled verbatim into the
        retrieval surfaces: terms.json carried "\\emph{model}" twice in
        'model', "Mat\\'ern" in 'sobolevspace', and the thin space of
        "(i.i.d.\\ assumption)" in 'iidasspt'. Found 2026-10-27, by the
        LLM pass of check_abstract_hook reading a snippet cold.
        """
        for _ in range(4):                # emphasis and font wrappers
            t2 = re.sub(r"\\(?:emph|textit|textbf|texttt|textsc|textsf|"
                        r"textnormal|underline)\s*\{(" + _NEST + r")\}",
                        r"\1", t)
            if t2 == t:
                break
            t = t2
        def accent(m):                    # \'e -> e + combining acute -> é
            mark = _ACCENT_MARKS[m.group(1)]
            return unicodedata.normalize("NFC", m.group(2) + mark)
        # A control symbol does not gobble the spaces after it, so "\\. For"
        # is not an accented F. Reading it as one fused two sentences in the
        # iid export ("without being i.i.d.Ḟor jointly Gaussian RVs"), which
        # is why the \s* is gone.
        t = re.sub(r"\\([`'^\"~=.])\{?([A-Za-z])\}?", accent, t)
        t = re.sub(r"\\([Hvcukrdb])\{([A-Za-z])\}",
                   lambda m: unicodedata.normalize(
                       "NFC", m.group(2) + _LETTER_ACCENTS[m.group(1)]), t)
        t = re.sub(r"\\([&%_#\$])", r"\1", t)   # escaped punctuation
        t = re.sub(r"(?<!\\)\\[,;:!]", " ", t)   # thin and negative spaces
        t = re.sub(r"(?<!\\)\\ ", " ", t)       # escaped space
        return t

    out = re.sub(r"\$([^$]*)\$", lambda m: plain_math(m.group(1)), s)
    out = re.sub(r"\\\((.*?)\\\)", lambda m: plain_math(m.group(1)), out)
    out = plain_prose(out)
    return re.sub(r"\s+", " ", out).strip()


def snippet(text, limit=160):
    """A description cut at a sentence boundary, never mid-word.

    Google renders roughly 155-160 characters of a meta description. The
    head used to take a blind character slice, which cut 103 of the 105
    term pages mid-word and ended the JSON-LD description on an open
    parenthesis. Whole sentences are taken while they fit; the first one is
    always kept, since by house style it is the self-contained definition
    the entry is found by, and a word-boundary cut with an ellipsis is the
    last resort for a first sentence longer than the limit."""
    text = re.sub(r"\s+", " ", text or "").strip()
    if not text:
        return ""
    sentences = re.split(r"(?<=[.!?])\s+(?=[A-Z$\\(])", text)
    out = sentences[0]
    for nxt in sentences[1:]:
        if len(out) + 1 + len(nxt) > limit:
            break
        out = out + " " + nxt
    if len(out) > limit:
        cut = out[:limit].rsplit(" ", 1)[0].rstrip(" ,;:")
        return cut + "\u2026"
    return out


def og_html(title, desc, url, image=None, kind="article"):
    """Open Graph / Twitter card tags. Without these a shared link renders
    as a bare URL in social feeds and chat apps, which suppresses
    click-through on every share. og:image must be an absolute URL to a
    raster image — scrapers do not render SVG, so the demo preview PNG is
    the one usable image the site has."""
    tags = [f'<meta property="og:type" content="{kind}">',
            '<meta property="og:site_name" content="Dictionary of Applied '
            'Machine Learning">',
            f'<meta property="og:title" content="{html.escape(title)}">',
            f'<meta property="og:url" content="{url}">']
    if desc:
        tags.append(f'<meta property="og:description" '
                    f'content="{html.escape(snippet(desc, 200))}">')
    if image:
        tags.append(f'<meta property="og:image" content="{image}">')
        tags.append('<meta name="twitter:card" content="summary_large_image">')
    else:
        tags.append('<meta name="twitter:card" content="summary">')
    return "\n".join(tags) + "\n"


def scholar_head(title, *, pdf_url=None, journal=None, isbn=None, doi=None,
                 year=PUB_YEAR, pages=None):
    """Google Scholar 'Highwire' citation_* meta tags. Scholar crawls these to
    index a page and link it as a source, so they are what makes
    dictionaryofml.org appear on the dictionary's Scholar record. Scholar
    models one work per page: the landing page carries the dictionary's DOI so
    Scholar merges it into the existing (Zenodo-DOI) record; each term page is
    a standalone entry grouped under the dictionary via citation_journal_title
    and pointed at its typeset PDF (Scholar strongly prefers a PDF).

    citation_journal_title beside citation_isbn reads as a contradiction —
    an entry in a reference work is a chapter in a book — and the obvious
    repair is citation_inbook_title. Do not make it: Scholar's inclusion
    guidelines document citation_journal_title, citation_conference_title,
    citation_dissertation_institution and citation_technical_report_*, and
    no tag at all for a book chapter (checked 2026-11-01). Swapping in an
    undocumented tag would leave the term pages with no venue Scholar
    reads, and the live index shows the current pair working: the indexed
    pages are credited "Dictionary of Applied Machine Learning, 2026". The
    entry is typed as a chapter where a citer actually copies it, in the
    @incollection cite box. The year is a parameter rather than today's,
    see PUB_YEAR."""
    tags = [f'<meta name="citation_title" content="{html.escape(title)}">']
    tags += [f'<meta name="citation_author" content="{html.escape(a)}">'
             for a in SCHOLAR_AUTHORS]
    tags += [f'<meta name="citation_editor" content="{html.escape(e)}">'
             for e in SCHOLAR_EDITORS]
    tags.append('<meta name="citation_publication_date" '
                f'content="{year}">')
    if journal:
        tags.append('<meta name="citation_journal_title" '
                    f'content="{html.escape(journal)}">')
    if isbn:
        tags.append(f'<meta name="citation_isbn" content="{isbn}">')
    if doi:
        tags.append(f'<meta name="citation_doi" content="{doi}">')
    if pages:
        # "1-3" as SpringerLink and Crossref carry it. Scholar reads the pair
        # and shows it beside the venue, which is how a merged record is
        # recognisable on a profile ("Dictionary of Applied ML, 1-3").
        first, _, last = str(pages).partition("-")
        if first:
            tags.append('<meta name="citation_firstpage" '
                        f'content="{html.escape(first)}">')
        if last:
            tags.append('<meta name="citation_lastpage" '
                        f'content="{html.escape(last)}">')
    if pdf_url:
        tags.append(f'<meta name="citation_pdf_url" content="{pdf_url}">')
    return "\n".join(tags) + "\n"


def term_og_image(key):
    """Absolute URL of the term's demo preview PNG, or None. The build
    publishes the committed pythondemos/<key>.png as terms/<key>-demo.png
    (demo_preview), so its existence is known before that copy happens."""
    if os.path.exists(os.path.join(PYDEMOS, f"{key}.png")):
        return f"{SITE_URL}/terms/{key}-demo.png"
    return None


def meta_and_ld(key, name, abstract_text):
    name = detex_meta(name)
    abstract_text = detex_meta(abstract_text)
    # The author node is written out in full on every term page rather than
    # referenced by @id: a term page is what search hands the reader, and a
    # crawler that never fetches the homepage @graph cannot resolve an @id
    # defined only there. The @id is the ORCID, so the author of an entry is
    # named by an identifier that survives an affiliation change.
    ld = {"@context": "https://schema.org", "@type": "DefinedTerm",
          "name": name, "url": f"{SITE_URL}/terms/{key}.html",
          "author": {"@type": "Person", "@id": ORCID, "name": AUTHOR,
                     "sameAs": [ORCID],
                     "affiliation": {"@type": "Organization",
                                     "name": "Aalto University"}},
          "inDefinedTermSet": {"@type": "DefinedTermSet",
                               "name": SPRINGER_BOOK,
                               "url": SITE_URL}}
    published = springer_doi(key)
    springer = springer_record(key)
    if published:
        # the machine-readable statement that the page here and the entry at
        # SpringerLink are one work, so a crawler consolidates them instead
        # of counting two
        ld["sameAs"] = [f"https://doi.org/{published}"]
    stamp = last_updated(key)
    if stamp:
        # the date the ENTRY changed, not the build date (last_updated reads
        # the entry's own line span out of git), so freshness is a claim the
        # history backs
        ld["dateModified"] = stamp
    if abstract_text:
        ld["description"] = snippet(abstract_text, 500)
    # BreadcrumbList beside the DefinedTerm: Google's Rich Results Test
    # reports only the types it renders as rich results, and DefinedTerm is
    # not one of them (tested 2026-10-17 on iid.html: "No items detected"
    # with the DefinedTerm present and valid). The breadcrumb is the one
    # supported type a term page honestly carries, and it is what puts the
    # site name under the result instead of a bare URL.
    crumbs = {"@context": "https://schema.org", "@type": "BreadcrumbList",
              "itemListElement": [
                  {"@type": "ListItem", "position": 1,
                   "name": "Dictionary of Applied Machine Learning",
                   "item": f"{SITE_URL}/"},
                  {"@type": "ListItem", "position": 2, "name": name,
                   "item": f"{SITE_URL}/terms/{key}.html"}]}
    return (f'<meta name="description" content="'
            f'{html.escape(snippet(abstract_text))}">\n'
            f'<link rel="canonical" href="{SITE_URL}/terms/{key}.html">\n'
            + (f'<link rel="alternate" type="text/html" '
               f'title="Published version (SpringerLink)" '
               f'href="https://doi.org/{published}">\n' if published else "")
            + scholar_head(springer.get("title") or name,
                           pdf_url=f"{SITE_URL}/terms/{key}.pdf",
                           journal=SPRINGER_BOOK,
                           isbn=SPRINGER_ISBN if published else ISBN,
                           doi=published,
                           year=(springer.get("date") or SPRINGER_YEAR)
                           if published else PUB_YEAR,
                           pages=springer.get("pages"))
            + og_html(f"{name} — Dictionary of Applied ML", abstract_text,
                      f"{SITE_URL}/terms/{key}.html", term_og_image(key))
            + f'<script type="application/ld+json">{json.dumps(ld)}</script>\n'
            + f'<script type="application/ld+json">{json.dumps(crumbs)}'
              f'</script>\n')


def springer_note(key):
    """The visible counterpart of the @incollection box: a reader who lands
    on an entry that is already out at SpringerLink should be told so and
    sent there, not left to cite the course edition by default."""
    doi = springer_doi(key)
    if not doi:
        return ""
    ver = springer_version(key)
    # The version is the pin. Springer increments it on a revision and keeps
    # the previous DOI resolving, so naming it here tells a reader which text
    # this page corresponds to, which no digest published beside the content
    # could tell them.
    vtext = (f' This page corresponds to version\u00a0{ver} of that entry.'
             if ver else '')
    return (f'<p class="pubversion">Published version: '
            f'<a href="https://doi.org/{doi}">doi.org/{doi}</a>, in '
            f'{html.escape(SPRINGER_BOOK)} ({SPRINGER_PUBLISHER}). '
            f'Please cite that version.{vtext}</p>')


def bibbox(key, name):
    """The BibTeX a reader copies. Once an entry is published in the Springer
    reference work, the box must cite THAT version: a citer who copies the
    course edition instead sends the citation to a record Springer does not
    feed, and the two versions then split what the entry earns. Hence
    @incollection with the versioned Springer DOI for a published key, and
    the course edition's @misc for every other."""
    published = springer_doi(key)
    if published:
        return (f"@incollection{{dictml_{key},\n"
                f"  author = {{{' and '.join(SCHOLAR_AUTHORS)}}},\n"
                f"  editor = {{{' and '.join(SCHOLAR_EDITORS)}}},\n"
                f"  title = {{{name}}},\n"
                f"  booktitle = {{{SPRINGER_BOOK}}},\n"
                f"  publisher = {{{SPRINGER_PUBLISHER}}},\n"
                f"  year = {{{SPRINGER_YEAR}}},\n"
                f"  doi = {{{published}}},\n"
                f"  isbn = {{{SPRINGER_ISBN}}},\n"
                f"  url = {{https://doi.org/{published}}}\n}}")
    today = date.today().isoformat()
    return (f"@misc{{dictml_{key},\n"
            f"  author = {{{' and '.join(SCHOLAR_AUTHORS)}}},\n"
            f"  editor = {{{' and '.join(SCHOLAR_EDITORS)}}},\n"
            f"  title = {{{name}}},\n"
            f"  howpublished = {{Dictionary of Applied Machine Learning "
            f"(course edition)}},\n  year = {{{PUB_YEAR}}},\n"
            f"  doi = {{{CONCEPT_DOI}}},\n"
            f"  note = {{ISBN {ISBN}, CC BY 4.0, retrieved {today}}},\n"
            f"  url = {{{SITE_URL}/terms/{key}.html}}\n}}")


def _cut_block(desc, label):
    """(remaining_desc, block_text) for a trailing "Label: ..." block.

    The template introduces the block with a "\\\\" break, but an entry whose
    block follows \\end{figure} must NOT carry one — that is the FIGBREAK
    fault that fails the book build (check_parbreaks.py) — so any structural
    close introduces the block just as well: an environment end (figure,
    table, itemize, align) or a display-math close (\\], $$). 126 entries are
    built that way, and requiring the break left their See-also line inline
    in the description instead of its own block on the page.

    Only the break is consumed. The structural close stays in the body:
    cutting there would drop the figure or the list from the page.
    """
    m = re.search(rf"{label}:\s*(.*?)\s*$", desc, re.S)
    if not m:
        return desc, ""
    before = desc[:m.start()]
    # A %-comment eats its newline, so a comment after the break (or on its own
    # line) does not separate break from block: "\\\\ %todo" + "See also:" is
    # correctly broken (algconn). Blank comments to SPACES so offsets into
    # `before` still map 1:1 and the cut below lands on the real break.
    probe = re.sub(r"(?<!\\)%[^\n]*", lambda mm: " " * len(mm.group(0)), before)
    stripped = probe.rstrip()
    if re.search(r"\\\\(\[[^\]]*\])?$", stripped):
        before = before[:stripped.rindex("\\\\")]
    elif not re.search(r"(\\end\{[A-Za-z*]+\}|\\\]|\$\$)$", stripped):
        # Neither introducer: not a template block (or the break is missing,
        # which check_parenthetical_names flags as BLOCKBREAK). Leave it in
        # the body rather than guess.
        return desc, ""
    return before, m.group(1).rstrip(". \n\t")


def split_syn_seealso(desc):
    """Return (body, synonyms_tex, seealso_tex)."""
    desc, see = _cut_block(desc, "See also")
    desc, syn = _cut_block(desc, "Synonyms")
    return desc, syn, see


def index_aliases(entry, display_name):
    """The \\index{} terms of an entry, other than the entry's own name.

    The printed book's back-of-book index names sub-terms that have no
    glossary key and therefore no page: `pretraining` indexes "pretext task"
    and "downstream task", `distshift` indexes "covariate shift" and "label
    shift", `contaminationmodel` indexes "Huber contamination". The site used
    to strip every \\index call, so a reader searching dictionaryofml.org for
    "downstream task" found nothing, although the dictionary defines it.
    These become search aliases of the entry that defines them (author's
    request, 2026-12-01).

    An index entry may carry a sort key, `supportvector@support vector
    machine (SVM)`; the displayed half is what a reader types, so the part
    after the "@" is what travels. The entry's own name is dropped: it is
    already the record's name.
    """
    out, seen = [], {name_text(strip_abbr(detex_meta(display_name))).lower()}
    for field in ("description", "abstract"):
        for raw in re.findall(r"\\index\{([^}]*)\}", entry.get(field) or ""):
            term = raw.split("@")[-1].strip()
            # an index term may carry math and font macros, as zerooneloss
            # does with "$\\bf 0/1$ loss"; a reader types "0/1 loss", so the
            # alias goes through the same cleaner as every other exported
            # field rather than carrying raw TeX into search.json
            term = name_text(strip_abbr(detex_meta(term))).strip()
            if not term:
                continue
            low = term.lower()
            if low in seen:
                continue
            seen.add(low)
            out.append(term)
    return out


def search_html(prefix="", placeholder="Search the dictionary…"):
    """A search box over search.json (key, name, first sentence), fetched on
    first focus so the page itself stays as light as before. prefix is the
    path from the page to the site root ("" on the landing page, "../" on a
    term page). On a page with the term list (id="terms", the landing page)
    typing also filters that list in place: a quarter of visitors read on a
    phone, where a list of 110 terms is a long scroll."""
    return f"""<div class="search"><input id="q" type="search" autocomplete="off"
 placeholder="{placeholder}" aria-label="{placeholder}">
<ul id="qr" hidden></ul></div>
<script>(function(){{var q=document.getElementById('q'),r=document.getElementById('qr'),d=null;
function norm(s){{return s.toLowerCase();}}
function show(){{var v=norm(q.value.trim());r.innerHTML='';if(!d||v.length<2){{r.hidden=true;return;}}
function alias(t,v){{if(!t.a)return null;for(var i=0;i<t.a.length;i++){{if(norm(t.a[i]).indexOf(v)>=0)return t.a[i];}}return null;}}
var hits=d.filter(function(t){{return norm(t.n).indexOf(v)>=0||norm(t.h).indexOf(v)>=0||alias(t,v);}});
hits.sort(function(a,b){{var x=norm(a.n).indexOf(v)>=0?0:1,y=norm(b.n).indexOf(v)>=0?0:1;return x-y||a.n.localeCompare(b.n);}});
hits.slice(0,8).forEach(function(t){{var li=document.createElement('li'),a=document.createElement('a');
a.href='{prefix}terms/'+t.k+'.html';a.textContent=t.n;var h=document.createElement('span');h.className='hook';
var al=norm(t.n).indexOf(v)>=0?null:alias(t,v);
h.textContent=al?al+' — '+t.h:t.h;a.appendChild(h);li.appendChild(a);r.appendChild(li);}});
r.hidden=hits.length===0;}}
function load(){{if(d)return;fetch('{prefix}search.json').then(function(x){{return x.json();}}).then(function(j){{d=j;show();}}).catch(function(){{}});}}
var idx=document.getElementById('terms');
function filter(){{if(!idx)return;var v=norm(q.value.trim());Array.prototype.forEach.call(idx.children,function(li){{li.hidden=v.length>0&&norm(li.textContent).indexOf(v)<0;}});}}
q.addEventListener('focus',load);q.addEventListener('input',function(){{load();show();filter();}});
document.addEventListener('click',function(e){{if(!r.contains(e.target)&&e.target!==q)r.hidden=true;}});}})();</script>"""


LECTURE_CLIPS = os.path.join(ASSETS_DIR, "lectureclips.json")


def lecture_clips():
    """assets/lectureclips.json: {key: [{id, start, end, title, note}]} —
    timestamped segments of the author's own lecture recordings, curated by
    hand; a key starting with "_" is documentation and ignored. Every clip
    carries a note mapping the lecture's notation to the entry's where they
    differ, which is what makes a mismatch harmless."""
    if not os.path.exists(LECTURE_CLIPS):
        return {}
    with open(LECTURE_CLIPS, encoding="utf-8") as f:
        data = json.load(f)
    return {k: v for k, v in data.items() if not k.startswith("_") and v}


def clip_url(clip):
    return (f"https://www.youtube.com/watch?v={clip['id']}"
            f"&t={int(clip.get('start', 0))}s")


def clip_mmss(sec):
    sec = int(sec)
    return f"{sec // 60}:{sec % 60:02d}"


YT_ICON = ('<svg class="yt" viewBox="0 0 24 24" width="18" height="18" aria-hidden="true">'
           '<path fill="#FF0000" d="M23.5 6.2a3 3 0 0 0-2.1-2.1C19.5 3.6 12 3.6 12 3.6s-7.5 0-9.4.5A3 3 0 0 0 .5 6.2 31 31 0 0 0 0 12a31 31 0 0 0 .5 5.8 3 3 0 0 0 2.1 2.1c1.9.5 9.4.5 9.4.5s7.5 0 9.4-.5a3 3 0 0 0 2.1-2.1A31 31 0 0 0 24 12a31 31 0 0 0-.5-5.8z"/>'
           '<path fill="#fff" d="M9.6 15.6V8.4l6.2 3.6z"/></svg>')


def clips_html(key, clips):
    """The clip buttons of one term page: the YouTube icon alone, one per
    clip, in the tool row; the clip's title and notation note travel in the
    tooltip. Each goes through go/yt/<key>-<n>.html, a static page on this
    server that forwards to YouTube: nginx logs the hit, so GoAccess counts
    clip clicks the way it counts demo pages, with no tracker on the page."""
    items = []
    for n, c in enumerate(clips or [], 1):
        tip = c.get("title", "Lecture clip on YouTube")
        if c.get("note"):
            tip += " \u2014 " + c["note"]
        items.append(f'<a class="ytbtn" href="../go/yt/{key}-{n}.html" rel="noopener" '
                     f'title="{html.escape(tip)}" aria-label="Lecture clip on YouTube">'
                     f'{YT_ICON}</a>')
    return "".join(items)


def redirect_page_html(url, title):
    """A static forwarding page: meta refresh plus a script, and the link in
    the body for anything that follows neither. noindex, so search engines
    index the term page and YouTube, not this hop."""
    u = html.escape(url)
    return (f'<!DOCTYPE html>\n<html lang="en">\n<head>\n<meta charset="utf-8">\n'
            f'<meta name="robots" content="noindex,nofollow">\n'
            f'<meta http-equiv="refresh" content="0; url={u}">\n'
            f'<title>{html.escape(title)}</title>\n'
            f'<script>location.replace("{u}");</script>\n</head>\n<body>\n'
            f'<p>Forwarding to <a href="{u}">{u}</a></p>\n</body>\n</html>\n')


def write_clip_redirects(build_dir, clips_by_key, entries):
    out_dir = os.path.join(build_dir, "go", "yt")
    n_written = 0
    for key, clips in clips_by_key.items():
        if key not in entries:
            print(f"WARNING: lectureclips.json names an unknown key: {key}",
                  file=sys.stderr)
            continue
        os.makedirs(out_dir, exist_ok=True)
        for n, c in enumerate(clips, 1):
            with open(os.path.join(out_dir, f"{key}-{n}.html"), "w",
                      encoding="utf-8") as f:
                f.write(redirect_page_html(clip_url(c), c.get("title", key)))
            n_written += 1
    return n_written


def term_has_demo(key):
    """Whether pythondemos/<key>.py exists."""
    return os.path.exists(os.path.join(PYDEMOS, f"{key}.py"))


def term_title(name, has_demo):
    """The <title> of a term page.

    The title is the whole of what a searcher reads before the description,
    and "<term> - Dictionary of Applied ML" named the site without giving
    any reason to prefer the page over the glossaries it competes with. The
    entry's three distinguishing parts — a definition, a figure, and a demo
    that recomputes what it states — are exactly what those competitors
    lack, so they go in the title instead. Tails are tried longest first
    against the ~60 characters Google renders, which keeps a long term name
    from pushing the useful half out of view."""
    tails = ([" — definition, figure and Python demo",
              " — definition and Python demo",
              " — definition and figure",
              " — definition"] if has_demo else
             [" — definition and figure", " — definition"])
    for tail in tails:
        if len(name) + len(tail) <= 60:
            return name + tail
    # a name too long for any tail still takes the shortest one: going a few
    # characters past the rendered width costs nothing, losing the whole tail
    # costs the only reason to click
    return name + tails[-1] if len(name) <= 60 else name


def term_page_html(key, entry, conv, entries, preview=None):
    name = title_name(entry, key)
    body_tex, syn, see = split_syn_seealso(entry["description"])
    conv.out_terms_dir = conv.terms_dir
    abstract_html = conv.convert(key, entry["abstract"]) \
        if entry["abstract"] else ""
    conv.seen = set()                       # body restarts first-use tracking
    body_html = conv.convert(key, body_tex)
    demo_src = os.path.join(PYDEMOS, f"{key}.py")
    if os.path.exists(demo_src):
        body_html = with_demo_links(
            body_html,
            demo_paragraph_map(key, body_html,
                               open(demo_src, encoding="utf-8").read(),
                               body_tex), key)

    # Nearly every visitor lands here from a search, not on the home page
    # (GoAccess, Sept-Oct 2026: 984 home-page visitors against 4925 on term
    # pages), so the first line says what the site is and where the rest of
    # it is.
    # The German twin is reachable from here by a visible link, not only by
    # the hreflang pair: hreflang tells a search engine which page serves
    # which language once both are known, and passes no crawl signal, so
    # before this the German edition had no inbound link from the English
    # one at all (the German page has linked back since it was built).
    # Named in its own language, which is what a German reader scans for.
    de_link = (f' · <a href="{DE_SITE}/terms/{key}.html" hreflang="de" '
               f'title="this entry in German, a machine translation of the '
               f'English one">Deutsch</a>' if key in GERMAN_KEYS else "")
    parts = [f'<p class="sub"><a href="{SITE_URL}/">Dictionary of Applied '
             f"Machine Learning</a>: {len(conv.published)} machine-learning "
             f"terms, each with a definition, a figure, citations and a "
             f"Python demo · "
             f'<a href="{SITE_URL}/#terms">All terms</a> · '
             f'<a href="{SITE_URL}/demos.html">Demos</a> · '
             f'<a href="{SITE_URL}/start-here.html">Start here</a>'
             f'{de_link}</p>',
             search_html("../"),
             f"<h1>{html.escape(name)}</h1>"]
    stamp = last_updated(key)
    if stamp:
        parts.append(f'<p class="updated">Updated on {stamp}</p>')
    score = terms_txt_scores().get(key)
    if score is not None:
        parts.append(
            f'<p class="readiness" title="editorial readiness of this entry, '
            f'0 to 100: the author\'s assessment, raised by annotation review '
            f'rounds and lowered by linter defects (scripts/update_readiness.py)">'
            f'Readiness <b>{score}/100</b></p>')
    has_demo = os.path.exists(os.path.join(PYDEMOS, f"{key}.py"))
    tools = []
    if has_demo:
        tools.append(f'<a class="btn demo" href="{key}-demo.html" '
                     f'title="a script that recomputes what this entry states '
                     f'and prints one line per check">&#9654;&nbsp;Run the Python demo</a>')
        tools.append(f'<a class="btn" href="{html.escape(colab_url(key))}" '
                     f'rel="noopener" title="the same demo as a notebook, run '
                     f'in the browser">Open in Colab</a>')
    tools.append(f'<a class="btn" href="{key}.pdf" title="the authoritative '
                 f'form of this entry">Typeset PDF</a>')
    if os.path.exists(os.path.join(conv.terms_dir, f"{key}.tex")):
        tools.append(f'<a class="btn" href="{key}.tex" title="this entry as '
                     f'LaTeX: displays, figures and equation labels intact, '
                     f'macro definitions inlined">LaTeX source</a>')
    tools.append(f'<a class="btn" href="{key}.md" title="this entry as '
                 f'Markdown: the prose with its math as LaTeX, macros '
                 f'expanded">Markdown</a>')
    spoken_abstract = abstract_speech(entry.get("abstract") or "", entries)
    audio = abstract_audio(key, conv.terms_dir)
    # the author's own post-processed reading, when it exists, is what the
    # Listen button plays (author's rule, 2026-12-18); the browser voice
    # reads the summary otherwise, and the synthesized recording stays in
    # the player below the tool row with its disclosure
    own_reading = (f' data-audio="{vsrc(audio)}"'
                   if audio and human_voiceover(key) else "")
    if spoken_abstract:
        # the visible entry point the feature needs: the two machine-reader
        # surfaces added on 2026-10-27 drew almost no traffic in 48 days
        # because nothing a reader follows pointed at them
        tools.append(f'<button class="btn listen" type="button" '
                     f'aria-pressed="false" data-scope="abstract" '
                     + (f'title="Play the summary, read by the author"'
                        if own_reading else
                        f'title="Read the summary aloud, mathematics included"')
                     + own_reading
                     + f' data-spoken="{html.escape(spoken_abstract)}">'
                     f'Listen</button>')
        # the whole entry carries its spoken script, so the button and the
        # recording say the same words; reading the page instead spoke
        # every abbreviation as the print shows it (datapoint said "ML",
        # 2026-12-21). A page without the attribute walks the DOM.
        script = entry_speech(key)
        tools.append('<button class="btn listen" type="button" '
                     'aria-pressed="false" data-scope="entry" '
                     'title="Read the whole entry aloud, mathematics '
                     'included"'
                     + (' data-spoken="'
                        + html.escape(script).replace("\n", "&#10;") + '"'
                        if script else "")
                     + '>Listen to the entry</button>')
    tools.append('<a class="btn" href="#cite">Cite this entry</a>')
    tools.append(clips_html(key, lecture_clips().get(key, [])))
    parts.append('<div class="toolrow">' + "\n".join(t for t in tools if t) + "</div>")
    if audio:
        parts.append(audio_player_html(key, audio))
    see_keys = [k for k in re.findall(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}", see or "")
                if k in conv.published]
    if see_keys:
        chips = " ".join(
            f'<a class="chip" href="{k}.html">'
            f'{html.escape(name_text(strip_abbr(entries[k]["name"])))}</a>'
            for k in see_keys)
        parts.append(f'<p class="chips"><span class="lbl">See also</span> '
                     f"{chips}</p>")
    if abstract_html:
        parts.append(f'<div class="lead">{abstract_html}</div>')
    if preview:
        # the demo's output figure, on the term page itself: demo pages
        # drew 70% of the term-page traffic in Sept-Oct 2026, and the figure
        # is the one thing a competing glossary cannot show
        # the demo's ALT_TEXT where the script declares one (relay #101),
        # else the placeholder
        demo_alt = demo_alt_text(key) or (f"Figure produced by the Python "
                                          f"demo of the entry {detex_meta(name)}")
        parts.append(
            f'<figure class="demopreview"><a href="{key}-demo.html">'
            f'<img src="{vsrc(preview)}" loading="lazy" '
            f'alt="{html.escape(demo_alt, quote=True)}">'
            f'</a><figcaption>Figure written by the entry\'s Python demo '
            f'<code>{key}.py</code>, which recomputes what the entry states: '
            f'<a href="{key}-demo.html">the script block by block</a> · '
            f'<a href="{html.escape(colab_url(key))}" rel="noopener">open in '
            f'Colab</a></figcaption></figure>')
    if abstract_html:
        parts.append("<h2>Definition</h2>")
    parts.append(body_html)
    if syn:
        parts.append(f'<p class="synsee"><strong>Synonyms:</strong> '
                     f"{html.escape(syn)}.</p>")
    if see:
        conv2 = re.sub(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}", lambda m: (
            f'<a href="{m.group(1)}.html">'
            f'{html.escape(name_text(strip_abbr(entries[m.group(1)]["name"])))}</a>'
            if m.group(1) in conv.published else
            html.escape(name_text(strip_abbr(
                entries.get(m.group(1), {"name": m.group(1)})["name"])))), see)
        parts.append(f'<p class="synsee"><strong>See also:</strong> '
                     f"{conv2}.</p>")
    if conv.cited:
        refs = []
        for k in conv.cited:
            b = conv.bib[k]
            venue = f" <em>{html.escape(b['venue'])}</em>." if b["venue"] else ""
            link = ""
            if b.get("link"):
                shown = re.sub(r"^https?://", "", b["link"])
                link = (f' <a class="doi" href="{html.escape(b["link"])}"'
                        f' rel="noopener">{html.escape(shown)}</a>')
            refs.append(f"<li>{html.escape(cite_names(b['surnames']))} "
                        f"({b['year']}). {html.escape(b['title'])}.{venue}"
                        f"{link}</li>")
        parts.append("<h2>References</h2>\n<ol class=\"refs\">\n"
                     + "\n".join(refs) + "\n</ol>")
    parts += ['<h2 id="cite">Cite this entry</h2>',
              springer_note(key),
              f'<pre class="cite">{html.escape(bibbox(key, name))}</pre>']
    abstract_text = re.sub(r"<[^>]+>", "", abstract_html)
    if not abstract_text.strip():
        # a short entry carries no abstract; the meta description, the
        # OpenGraph summary and the DefinedTerm JSON-LD then fall back on
        # the same first sentence that llms.txt and terms.json already use
        abstract_text = one_liner(key, entries)
    head = (meta_and_ld(key, name, abstract_text)
            + f'<link rel="alternate" type="text/markdown" '
              f'href="{key}.md" title="this entry as Markdown">\n'
            + hreflang_links(key)
            + (listen_head() if spoken_abstract else "")
            + mathjax_head())
    return page(term_title(detex_meta(name), term_has_demo(key)),
                "\n".join(parts), head)


def term_page_pdf(key, entry, entries, conv):
    """Fallback: previous PDF-embed layout."""
    name = title_name(entry, key)
    abstract = ""
    if entry["abstract"]:
        try:
            conv.out_terms_dir = conv.terms_dir
            abstract = conv.convert(key, entry["abstract"])
        except Exception:
            abstract = ""
    body = [f'<p class="sub"><a href="{SITE_URL}/">Dictionary of Applied '
            f"Machine Learning</a></p>",
            f"<h1>{html.escape(name)}</h1>"]
    if abstract:
        body.append(abstract)
    if os.path.exists(os.path.join(PYDEMOS, f"{key}.py")):
        body.append(f'<p class="sub"><a href="{key}-demo.html">Python demo'
                    f'</a> — a script that recomputes what the entry '
                    f'states</p>')
    body += [f'<p><a href="{key}.pdf">Full entry (PDF)</a> — definition, '
             f"figures, worked examples, and references.</p>",
             f'<object class="pdf" data="{key}.pdf" '
             f'type="application/pdf"><p><a href="{key}.pdf">Open the PDF'
             f"</a></p></object>",
             "<h2>Cite this entry</h2>",
             springer_note(key),
             f'<pre class="cite">{html.escape(bibbox(key, name))}</pre>']
    abstract_text = re.sub(r"<[^>]+>", "", abstract)
    if not abstract_text.strip():
        abstract_text = one_liner(key, entries)        # see term_page_html
    head = meta_and_ld(key, name, abstract_text) + mathjax_head()
    return page(term_title(detex_meta(name), term_has_demo(key)),
                "\n".join(body), head)


# ------------------------------------------------------- demo notebook blocks
# A demo marks its blocks with a banner comment, "# ---- [B-name]" or
# "# ---- [P-name]".  The [P-...] spelling carries a promise the demos state in
# their own docstrings: one block per paragraph of the entry, in order.  That
# is what lets a term page put a link beside each paragraph, and what makes the
# demo page readable as a notebook: one cell per block, its code and the output
# that block produced.
#
# The demos predate that convention, and two older ones are read as well rather
# than rewritten.  linreg/lasso/ridgeregression NUMBER the paragraphs they
# belong to ("# [P4-P6] Matrix form, normal equations, ..."), which is the most
# reliable marker of the three: it needs no matching at all.  Everything else
# is cut at its ruled section banners ("# ---- data", "# -- Tokenize ... --"),
# whose text then stands in for a block description.  Only one family is used
# per demo, the most explicit one it has.
# box-drawing characters included: the banners of acc/attention/adam use them
RULE = r"[-=~_─-╿]{2,}"
BLOCK_RE = re.compile(
    rf"^#[ \t]*(?:{RULE})?[ \t]*\[([BP]-[\w.-]+)\][ \t]*(.*)$", re.M)
PARA_RE = re.compile(
    rf"^#[ \t]*(?:{RULE})?[ \t]*\[(P\d+(?:[-/,][ \t]*P?\d+)*)\][ \t]*(.*)$",
    re.M)
BANNER_RE = re.compile(
    rf"^#[ \t]*(?:{RULE}[ \t]*(?P<a>[^\n]*?)|(?P<b>[^\n]*?)[ \t]*{RULE})"
    rf"[ \t]*(?:{RULE})?[ \t]*$", re.M)
BANNER_MAX = 80          # a banner names a section; longer is a prose comment


def _slug(text):
    words = re.findall(r"[A-Za-z][\w']*", text.lower())[:3]
    return "-".join(words) or "block"


def demo_marks(src):
    """[(start, end, tag, text)] of the block banners, most explicit family
    first: [B-/P-name] tags, then [P3]/[P4-P6] paragraph numbers, then ruled
    section banners."""
    for regex in (BLOCK_RE, PARA_RE):
        marks = [(m.start(), m.end(), m.group(1),
                  re.sub(rf"^{RULE}|{RULE}$", "", m.group(2).strip()).strip())
                 for m in regex.finditer(src)]
        if marks:
            return marks
    marks, seen = [], {}
    for m in BANNER_RE.finditer(src):
        text = re.sub(r"\s+", " ", (m.group("a") or m.group("b") or "")).strip()
        text = text.strip(" \t:")
        if not text or len(text) > BANNER_MAX or not re.search(r"[A-Za-z]", text):
            continue
        tag = "S-" + _slug(text)
        seen[tag] = seen.get(tag, 0) + 1          # tags are page anchors
        if seen[tag] > 1:
            tag = f"{tag}-{seen[tag]}"
        marks.append((m.start(), m.end(), tag, text))
    return marks


def anchor(tag):
    """Fragment id for a block tag ("P1/P2" -> "P1-P2")."""
    return re.sub(r"[^\w.-]+", "-", tag)


def demo_cells(src):
    """[(tag_or_None, code)] — the code before the first marker comes first."""
    cuts = demo_marks(src)
    if not cuts:
        return [(None, src)]
    cells = [(None, src[:cuts[0][0]])]
    for i, (start, end, tag, _text) in enumerate(cuts):
        stop = cuts[i + 1][0] if i + 1 < len(cuts) else len(src)
        cells.append((tag, src[end:stop]))
    return [(t, c.strip("\n")) for t, c in cells if c.strip()]


def banner_docs(src):
    """{tag: the text of its banner}, for the demos that describe a block
    there rather than in the docstring ("# [P-descent] plain GD with eta =
    1/L", "# ---- kernel method")."""
    return {tag: text for _s, _e, tag, text in demo_marks(src) if text}


def demo_block_docs(src):
    """{tag: one-line description} from the docstring's "Blocks" section,
    plus whatever the block's own banner comment adds."""
    m = re.search(r"\n\s*Blocks\s*\n\s*-{3,}\s*\n(.*?)(?:\n\s*\n[A-Z]|\Z)",
                  src, re.S)
    if not m:
        return {}
    docs, tag = {}, None
    for line in m.group(1).split("\n"):
        head = re.match(r"\s*\[([BP]-[\w.-]+)\]\s*(.*)", line)
        if head:
            tag = head.group(1)
            docs[tag] = head.group(2).strip()
        elif tag and line.strip():
            docs[tag] += " " + line.strip()
    out = {t: re.sub(r"\s+", " ", d).strip() for t, d in docs.items()}
    for tag, text in banner_docs(src).items():
        out.setdefault(tag, text)     # the banner only fills a gap: appending
    return out                        # it repeats the docstring line verbatim


_DEMO_PYTHON = None


def demo_python():
    """The interpreter the demos run under: one whose numpy and matplotlib
    match the pins of pythondemos/requirements.txt.

    The committed CSVs and preview PNGs are a byte baseline under those
    pins, and a demo anchored to Path(__file__).parent writes INTO
    pythondemos/ whatever the working directory is, so a build launched from
    an unpinned python3 rewrote 136 previews and 13 CSVs (2026-10-22,
    matplotlib 3.10.8 / numpy 2.4.3 against the 3.10.7 / 2.3.4 baseline).
    Candidates, in order: $DEMO_PYTHON, the interpreter running this build,
    and the project's pinned conda environment. The first whose versions
    match wins; with no match the build's own interpreter is used and a
    warning says that the demo outputs will differ from the baseline.
    """
    global _DEMO_PYTHON
    if _DEMO_PYTHON is not None:
        return _DEMO_PYTHON
    pins = demo_pins()
    want = {k: v.split("==", 1)[1] for k, v in pins.items() if "==" in v}
    probe = ("import json, numpy, matplotlib; print(json.dumps({'numpy': "
             "numpy.__version__, 'matplotlib': matplotlib.__version__}))")
    candidates = [os.environ.get("DEMO_PYTHON"), sys.executable,
                  os.path.expanduser("~/anaconda3/envs/adictml-np2/bin/python3")]
    for exe in candidates:
        if not exe or not os.path.exists(exe):
            continue
        try:
            r = subprocess.run([exe, "-c", probe], capture_output=True,
                               text=True, timeout=60)
            have = json.loads(r.stdout) if r.returncode == 0 else {}
        except (OSError, subprocess.SubprocessError, ValueError):
            continue
        if all(have.get(k) == v for k, v in want.items()):
            _DEMO_PYTHON = exe
            return exe
    print("warning: no interpreter matches pythondemos/requirements.txt "
          f"({', '.join(f'{k}=={v}' for k, v in want.items())}); demos run "
          f"under {sys.executable} and their committed outputs will differ "
          "from the baseline -- set DEMO_PYTHON", file=sys.stderr)
    _DEMO_PYTHON = sys.executable
    return _DEMO_PYTHON


def demo_command(script):
    """The command that reproduces the committed demo outputs.

    Since 2026-11-03 (11b59409) the baseline is what "uv run --script"
    produces from the PEP 723 pins: PyPI wheels, whose matplotlib bundles
    freetype 2.6.1 and whose numpy links Apple Accelerate. The anaconda
    environment carries the same version numbers with a different freetype
    and BLAS, so demo_python()'s version probe accepts it and every site
    build then rewrote 119 previews and 10 CSVs with conda bytes (found
    2026-11-06, when the tree showed them modified before any demo was
    touched). With uv on PATH the demos run through it; the version probe
    is the fallback for a machine without uv."""
    uv = shutil.which("uv")
    if uv:
        return [uv, "run", "--script", os.path.abspath(script)]
    return [demo_python(), os.path.abspath(script)]


def demo_env():
    """The environment for a demo run: the conda variables are cleared so
    uv resolves the pins instead of the active conda environment."""
    env = {k: v for k, v in os.environ.items()
           if k not in ("CONDA_PREFIX", "CONDA_DEFAULT_ENV", "PYTHONPATH")}
    return env


def demo_run(key, tags):
    """{tag_or_None: printed output} from one run of the script.

    The script runs under demo_python() -- the interpreter matching the
    pins of pythondemos/requirements.txt -- so a demo that writes its CSVs
    and preview next to itself (the HARDPATH rule, Path(__file__).parent)
    reproduces the committed bytes instead of dirtying them. The throwaway
    working directory only catches a demo whose paths start with
    "pythondemos/". Output is attributed by walking the lines in order: a
    line naming a known tag opens that block, everything after it belongs
    to that block until the next tag appears.
    """
    script = os.path.join(PYDEMOS, f"{key}.py")
    try:
        with tempfile.TemporaryDirectory() as tmp:
            os.makedirs(os.path.join(tmp, "pythondemos"), exist_ok=True)
            r = subprocess.run(demo_command(script),
                               cwd=tmp, timeout=300, text=True,
                               stdout=subprocess.PIPE,
                               stderr=subprocess.STDOUT,
                               env=demo_env())
            out = r.stdout or ""
    except Exception:
        return {}
    per, cur = {}, None
    for line in out.split("\n"):
        for t in tags:
            if f"[{t}]" in line:
                cur = t
                break
        per.setdefault(cur, []).append(line)
    return {t: "\n".join(v).strip("\n") for t, v in per.items()
            if "".join(v).strip()}


def html_paragraphs(body_html):
    """Content words of each <p> of the rendered entry, in order.

    Deliberately read off the HTML rather than the TeX: with_demo_links puts a
    label before the n-th <p>, so the n-th entry of this list has to be that
    same paragraph. Counting paragraphs in the source instead needs a private
    copy of every rule the converter applies, and got it wrong twice — a
    paragraph that merely CONTAINS a figure still becomes a <p>, and a "\\\\"
    inside an align environment is a line break, not a paragraph.
    """
    out = []
    for chunk in re.split(r"<p>", body_html)[1:]:
        text = chunk.split("</p>")[0]
        text = re.sub(r"<[^>]+>|\$[^$]*\$|\\\([^)]*\\\)", " ", text)
        out.append(set(re.findall(r"[a-z]{4,}", text.lower())))
    return out


def tex_paragraph_index(body_tex):
    """[html paragraph index of each source paragraph, or None if it renders
    no <p>].

    The demos that number their paragraphs count them in the SOURCE, and two
    kinds of source paragraph reach the page without a <p> of their own: one
    that opens with a figure, and a continuation line of a display equation
    (a "\\\\" inside an align environment is a line break, not a paragraph).
    """
    out, seen = [], 0
    for part in [p.strip() for p in re.split(r"\\\\", body_tex) if p.strip()]:
        renders = not part.startswith(("&", "\\end{", "\\begin{figure}",
                                       "\\begin{algorithm}"))
        out.append(seen if renders else None)
        seen += renders
    return out


def demo_paragraph_map(key, body_html, src, body_tex=None):
    """{prose paragraph index -> block tag} for the side labels.

    Blocks and paragraphs both run in document order, and a demo is written by
    walking the entry, so the mapping between them is order preserving. That
    is a far stronger prior than picking each block's best paragraph
    independently, which is what an earlier version did: it produced three
    labels on an entry with twelve paragraphs, and put two of them on the
    wrong ones.

    So the two sequences are ALIGNED, by the usual dynamic program: every pair
    scores the words its block description shares with the paragraph, weighted
    by how rare each word is ACROSS THE PARAGRAPHS OF THIS ENTRY (in the
    inner-product entry every paragraph says "inner" and "product", so those
    settle nothing), and the alignment maximizes the total score while
    skipping whatever it must on either side. A [P-...] demo that promises one
    block per paragraph and has the matching count skips the scoring
    altogether: the mapping is positional and exact. So does a demo whose
    banners name their paragraphs ("[P4-P6]"), where the author has already
    written the mapping down.
    """
    cells = [t for t, _ in demo_cells(src) if t]
    if not cells:
        return {}
    prose = html_paragraphs(body_html)
    if not prose:
        return {}
    promised = re.search(r"(?i)one block per paragraph", src) is not None
    if (promised and all(t.startswith("P-") for t in cells)
            and len(cells) == len(prose)):
        return dict(enumerate(cells))

    # banners that name their paragraphs: "[P3]", "[P1/P2]", "[P4-P6]". The
    # numbers are 1-based over the prose paragraphs, and a stale one (the entry
    # has been revised since) would put a label on the wrong paragraph, so the
    # whole set is dropped rather than trusted in part.
    if all(re.fullmatch(r"P\d+(?:[-/,][ \t]*P?\d+)*", t) for t in cells):
        src_index = tex_paragraph_index(body_tex or "")
        out, ok = {}, sum(i is not None for i in src_index) == len(prose)
        for tag in cells:
            nums = [int(x) for x in re.findall(r"\d+", tag)]
            span = (range(nums[0], nums[-1] + 1) if "-" in tag else nums)
            for num in span:
                if not 1 <= num <= len(src_index):
                    ok = False
                elif src_index[num - 1] is not None:
                    out[src_index[num - 1]] = tag
        if ok:
            return out
        print(f"  note: {key} demo numbers its paragraphs, but they do not "
              f"reconcile with the {len(prose)} rendered ones; matching "
              f"instead", file=sys.stderr)

    docs = demo_block_docs(src)
    n = len(prose)
    df = {}
    for words in prose:
        for w in words:
            df[w] = df.get(w, 0) + 1
    # smoothed, so it stays positive: log(n/df) is zero for EVERY word when the
    # entry is a single paragraph, which left seven pages with no label at all
    idf = {w: math.log((n + 1) / (1 + c)) + 1.0 for w, c in df.items()}
    words = [set(re.findall(r"[a-z]{4,}", docs.get(t, t[2:]).lower()))
             for t in cells]
    score = [[sum(idf.get(w, 0.0) for w in words[i] & prose[j])
              for j in range(n)] for i in range(len(cells))]

    # longest-common-subsequence style alignment: best[i][j] is the best total
    # over the first i blocks and first j paragraphs
    GAP = 0.0            # skipping costs nothing; a zero-score pair gains
    best = [[0.0] * (n + 1) for _ in range(len(cells) + 1)]
    for i in range(1, len(cells) + 1):
        for j in range(1, n + 1):
            best[i][j] = max(best[i - 1][j] - GAP, best[i][j - 1] - GAP,
                             best[i - 1][j - 1] + score[i - 1][j - 1])
    # A positive score is a low bar: the alignment then labels a paragraph that
    # merely shares a word or two with the block, which on "convex" put the
    # epigraph block beside the paragraph on convex SETS. A label is emitted
    # only where the order-preserving choice also agrees with what that block
    # matches best on its own.
    KEEP = 0.6
    out, i, j = {}, len(cells), n
    while i > 0 and j > 0:
        if best[i][j] == best[i - 1][j - 1] + score[i - 1][j - 1]:
            row = score[i - 1]
            if row[j - 1] > 0 and row[j - 1] >= KEEP * max(row):
                out[j - 1] = cells[i - 1]
            i, j = i - 1, j - 1
        elif best[i][j] == best[i - 1][j]:
            i -= 1
        else:
            j -= 1
    return out


def with_demo_links(body_html, mapping, key):
    """Put a link to its demo block beside each mapped paragraph."""
    if not mapping:
        return body_html
    out, n = [], 0
    for chunk in re.split(r"(<p>)", body_html):
        if chunk == "<p>":
            tag = mapping.get(n)
            n += 1
            out.append('<p>' if not tag else
                       f'<p class="hasdemo"><a class="demotag" '
                       f'href="{key}-demo.html#{anchor(tag)}" '
                       f'title="the block of the Python demo that checks this '
                       f'paragraph">{html.escape(tag)}</a>')
            continue
        out.append(chunk)
    return "".join(out)


def demo_pins():
    """The pinned third-party versions from pythondemos/requirements.txt."""
    out = {}
    req = os.path.join(PYDEMOS, "requirements.txt")
    for line in open(req, encoding="utf-8"):
        line = line.split("#")[0].strip()
        if line:
            out[re.split(r"[=<>!~]", line, 1)[0]] = line
    return out


def published_demo_source(key):
    """Contents of pythondemos/<key>.py with its PEP 723 header.

    The repository copies carry the header themselves since
    scripts/sync_demo_headers.py, so the usual path here is to pass the
    source through untouched. Adding a second block would make the file
    invalid for uv, which rejects a script with more than one.
    """
    src = open(os.path.join(PYDEMOS, f"{key}.py"), encoding="utf-8").read()
    if re.search(r"^# /// script$", src, re.M):
        return src
    pins = demo_pins()
    deps = [pins["numpy"]] if "numpy" in pins else []
    if "matplotlib" in src and "matplotlib" in pins:
        deps.append(pins["matplotlib"])
    block = ("\n# /// script\n"
             '# requires-python = ">=3.10"\n'
             "# dependencies = [%s]\n"
             "# ///\n" % ", ".join('"%s"' % d for d in deps))
    m = re.match(r'\s*(?:"""|\'\'\')(?:.*?)(?:"""|\'\'\')', src, re.S)
    at = m.end() if m else 0
    return src[:at] + block + src[at:]


def publish_demo_source(key, dst):
    """Copy pythondemos/<key>.py to the site with a PEP 723 header.

    The header lets a reader run the published script with no setup and no
    flags -- "uv run https://dictionaryofml.org/terms/<key>.py" -- and it
    carries the same pins as requirements.txt, which are load-bearing: the
    committed CSVs and preview PNGs are a byte baseline under those
    versions.  The repository copy stays plain, so nothing else changes.
    """
    with open(dst, "w", encoding="utf-8") as fh:
        fh.write(published_demo_source(key))


def demo_assets(keys):
    """{name -> source path} for every input file the published demos fetch.

    A demo names its inputs through demo_asset("<name>"), which uses the
    committed copy inside the repository and otherwise downloads the file
    from the site.  This collects those names so the build can serve them.
    """
    found = {}
    for key in keys:
        path = os.path.join(PYDEMOS, f"{key}.py")
        if not os.path.exists(path):
            continue
        src = open(path, encoding="utf-8").read()
        for name in re.findall(r'demo_asset\(\s*"([^"]+)"', src):
            for cand in (os.path.join(PYDEMOS, name),
                         os.path.join(ASSETS_DIR, name)):
                if os.path.exists(cand):
                    found[name] = cand
                    break
            else:
                print(f"  WARNING: demo asset {name} not found for {key}",
                      file=sys.stderr)
    return found


def demo_info(key):
    """Return {src, purpose, needs_root, needs_matplotlib} for the term's
    numerical companion, or None when the term has no demo script."""
    path = os.path.join(PYDEMOS, f"{key}.py")
    if not os.path.exists(path):
        return None
    src = open(path, encoding="utf-8").read()
    m = re.match(r'\s*(?:"""|\'\'\')(.*?)(?:"""|\'\'\')', src, re.S)
    doc = m.group(1) if m else ""
    purpose = ""
    pm = re.search(r"Purpose\s*\n-+\n(.*?)(?:\n\s*\n|\Z)", doc, re.S)
    if pm:
        purpose = pm.group(1)
    else:                                   # fall back to the first paragraph
        paras = [p.strip() for p in doc.split("\n\n") if p.strip()]
        # skip a bare "<key>.py — ..." title line if a real paragraph follows
        purpose = paras[1] if len(paras) > 1 and len(paras[0]) < 120 else (
            paras[0] if paras else "")
    purpose = re.sub(r"\s+", " ", purpose).strip()
    # Where do the script's output files land?  Classify by real path
    # literals and write calls, never by prose: a docstring that merely
    # mentions "pythondemos/" says nothing about where the files go.
    writes = re.search(r"""\bopen\s*\([^)]*["']w["']|savefig\s*\(|to_csv\s*\(""",
                       src)
    if re.search(r"""["']pythondemos/""", src):
        where = "root"          # paths carry the prefix: run from repo root
    elif writes:
        where = "cwd"           # writes into the current directory
    else:
        where = "none"          # prints only
    return {"src": src,
            "purpose": purpose,
            "writes": where,
            "needs_matplotlib": "matplotlib" in src}


def demo_preview(key, terms_dir, force=False):
    """Publish the demo's matplotlib preview as terms/<key>-demo.png and
    return its filename, or None when there is none.

    Preferred source is the committed pythondemos/<key>.png (the demos
    whose paths carry the prefix write it there). The rest write their
    preview into the working directory, so the script is run once in a
    throwaway directory to obtain it. Any failure — a demo that needs
    the network, a missing matplotlib, a timeout — is not an error: the
    page simply carries no image.
    """
    dst = os.path.join(terms_dir, f"{key}-demo.png")
    committed = os.path.join(PYDEMOS, f"{key}.png")
    if os.path.exists(committed):
        shutil.copy2(committed, dst)
        return os.path.basename(dst)
    if os.path.exists(dst) and not force:   # cached from an earlier build
        return os.path.basename(dst)
    if force and os.path.exists(dst):
        os.remove(dst)                      # do not retain a stale preview
    script = os.path.join(PYDEMOS, f"{key}.py")
    try:
        with tempfile.TemporaryDirectory() as tmp:
            subprocess.run([sys.executable, script], cwd=tmp, timeout=300,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            made = os.path.join(tmp, f"{key}.png")
            if not os.path.exists(made):
                return None
            shutil.copy2(made, dst)
            return os.path.basename(dst)
    except Exception:
        return None


def figure_block(src):
    """Tag of the block that writes the preview figure, or None.

    Every demo in the book draws exactly one preview, so the block holding the
    savefig call is where the figure belongs: a reader who has just read the
    code that produced it should not have to scroll back to the top of the
    page to see it.
    """
    for tag, code in demo_cells(src):
        if tag and re.search(r"\bsavefig\s*\(", code):
            return tag
    return None


def demo_notebook(key, name, info):
    """The demo as a Jupyter notebook (nbformat 4): one markdown cell per
    block description, one code cell per block, plus a shim cell up front.

    The shim exists because the scripts resolve their output paths relative
    to __file__ (the HARDPATH rule of check_demo_plots), which a notebook
    kernel does not define — without it the first OUT_DIR line raises
    NameError in Colab. It also creates pythondemos/ for the older demos
    whose path literals carry that prefix. The notebook is served for
    download next to the demo page and mirrored to the companion GitHub
    repo, which is what the "Open in Colab" link points at (Colab only
    opens notebooks hosted on GitHub or Drive)."""
    def md(text):
        return {"cell_type": "markdown", "metadata": {}, "source": text}

    def code(src):
        return {"cell_type": "code", "metadata": {}, "execution_count": None,
                "outputs": [], "source": src}

    plain = detex_meta(name)
    deps = "NumPy and Matplotlib" if info["needs_matplotlib"] else "NumPy"
    cells = [md(f"# {plain} — Python demo\n\n"
                f"Numerical companion to the entry "
                f"[{plain}]({SITE_URL}/terms/{key}.html) of the "
                f"[Dictionary of Applied Machine Learning]({SITE_URL}/): "
                f"it recomputes what the entry states and prints one line "
                f"per check."
                + (f"\n\n{info['purpose']}" if info["purpose"] else "")
                + f"\n\nRequires {deps} only, and uses fixed seeds, so the "
                f"printed numbers reproduce exactly. Generated from "
                f"[`pythondemos/{key}.py`]({SITE_URL}/terms/{key}.py); "
                f"CC BY 4.0."
                + (f"\n\n{scan_note(key, markdown=True)}"
                   if scan_note(key, markdown=True) else "")),
             code(f'# Notebook shim: the script resolves output paths '
                  f'relative to __file__,\n# which a notebook kernel does '
                  f'not define; everything lands in the\n# working '
                  f'directory instead.\nimport os\n'
                  f'__file__ = os.path.join(os.getcwd(), "{key}.py")\n'
                  f'os.makedirs("pythondemos", exist_ok=True)')]
    docs = demo_block_docs(info["src"])
    for tag, block in demo_cells(info["src"]):
        if tag:
            cells.append(md(f"**[{tag}]** {docs.get(tag, '')}".strip()))
        cells.append(code(block))
    return {"nbformat": 4, "nbformat_minor": 5,
            "metadata": {"kernelspec": {"name": "python3",
                                        "display_name": "Python 3",
                                        "language": "python"},
                         "language_info": {"name": "python"},
                         "colab": {"name": f"{key}.ipynb"}},
            "cells": cells}


BANDIT_TESTS = "B102,B307,B602,B605"   # exec, eval and shell classes: the
# repository's own demo gate (CLAUDE.md), chosen because bandit's full
# profile flags every GeoSphere urlopen and every self-check assert, which a
# reader cannot triage


def bandit_findings(key):
    """[(test_id, line)] that bandit's restricted profile reports on the demo,
    or None when bandit is not installed or fails -- the page then makes no
    claim at all rather than an unverified one."""
    exe = shutil.which("bandit")
    if not exe:
        return None
    try:
        out = subprocess.run(
            [exe, "-q", "-f", "json", "-t", BANDIT_TESTS,
             os.path.join(PYDEMOS, f"{key}.py")],
            capture_output=True, text=True, timeout=120)
        data = json.loads(out.stdout)
    except (OSError, subprocess.TimeoutExpired, ValueError):
        return None
    return [(r["test_id"], r["line_number"]) for r in data.get("results", [])]


def scan_note(key, markdown=False):
    """One sentence telling the reader how to scan the script before running
    it, with the result the scan gives on this demo -- computed at build
    time, so the page never claims a clean scan it did not see."""
    findings = bandit_findings(key)
    if findings is None:
        return ""
    cmd = f"uvx bandit -q -t {BANDIT_TESTS} {key}.py"
    if not findings:
        result = ("reports nothing: the script runs no shell command and "
                  "evaluates no generated code")
    else:
        where = ", ".join(f"{t} at line {n}" for t, n in findings)
        result = (f"reports {len(findings)} finding"
                  f"{'s' if len(findings) > 1 else ''} ({where}); the script "
                  f"does this on purpose, and its docstring says why")
    if markdown:
        return (f"Before running a downloaded copy, scan it: `{cmd}` "
                f"({BANDIT_TESTS} are the exec, eval and shell checks of "
                f"[bandit](https://bandit.readthedocs.io/)) {result}.")
    return (f'<p class="runbox">Before running a downloaded copy, scan it: '
            f'<code>{html.escape(cmd)}</code> ({BANDIT_TESTS} are the exec, '
            f'eval and shell checks of <a href="https://bandit.readthedocs.io/" '
            f'rel="noopener">bandit</a>) {html.escape(result)}.</p>')


def demo_page_html(key, name, info, preview=None):
    run = {
        "root": "python3 pythondemos/%s.py</code>, from the repository root "
                "— it writes its data files under "
                "<code>pythondemos/</code>" % key,
        "cwd": "python3 %s.py</code>, from any directory — it writes its "
               "output files into the current directory" % key,
        "none": "python3 %s.py</code>, from any directory — it writes no "
                "files and only prints its checks" % key,
    }[info["writes"]]
    deps = ("NumPy and Matplotlib" if info["needs_matplotlib"] else "NumPy")
    parts = [f'<p class="sub"><a href="{SITE_URL}/">Dictionary of Applied '
             f"Machine Learning</a> · "
             f'<a href="{key}.html">{html.escape(name)}</a></p>',
             f"<h1>{html.escape(name)} — Python demo</h1>"]
    stamp = demo_last_updated(key)
    if stamp:
        parts.append(f'<p class="updated">Updated on {stamp}</p>')
    parts.append(f'<p class="sub">Numerical companion to the entry '
                 f'<a href="{key}.html">{html.escape(name)}</a>: it '
                 f'recomputes what the entry states and prints one line per '
                 f'check</p>')
    if info["purpose"]:
        parts.append(f'<p class="lead">{html.escape(info["purpose"])}</p>')
    parts.append(
        f'<p class="runbox">Run it without installing anything:<br>'
        f'<code>uv run {SITE_URL}/terms/{key}.py</code><br>'
        f'<a href="https://docs.astral.sh/uv/" rel="noopener">uv</a> '
        f'downloads this script and the pinned {deps} it needs, then runs '
        f'it; the script fetches any input file it uses. To keep the output '
        f'files, download {key}.py into a folder and run '
        f'<code>uv run {key}.py</code> there. With {deps} already '
        f'installed, <code>{run}. '
        f'Fixed seeds, so the printed numbers reproduce exactly. '
        f'<a href="{key}.py">Download {key}.py</a> · '
        f'<a href="{key}.ipynb">Notebook</a> · '
        f'<a href="{html.escape(colab_url(key))}" rel="noopener">'
        f'Open in Colab</a></p>')
    scan = scan_note(key)
    if scan:
        parts.append(scan)
    figblock = figure_block(info["src"]) if preview else None

    def figure_html(tag=None):
        where = (f"the block <code>{html.escape(tag)}</code> writes when the "
                 f"script runs" if tag else "the script writes when it runs")
        alt = demo_alt_text(key) or f"Preview figure produced by {key}.py"
        return (f'<figure><img src="{vsrc(preview)}" '
                f'alt="{html.escape(alt, quote=True)}"><figcaption>The '
                f"preview figure {where}</figcaption></figure>")

    if preview and not figblock:
        parts.append(figure_html())
    cells = demo_cells(info["src"])
    if len(cells) > 1:
        docs = demo_block_docs(info["src"])
        outputs = demo_run(key, [t for t, _ in cells if t])
        parts.append("<h2>The script, block by block</h2>")
        parts.append('<p class="sub">One cell per block of the script: the '
                     "code, and what that code printed when it last ran "
                     "here</p>")
        for tag, code in cells:
            if tag:
                parts.append(f'<h3 id="{html.escape(anchor(tag))}" class="cell">'
                             f'<a href="#{html.escape(tag)}">'
                             f'{html.escape(tag)}</a></h3>')
                if docs.get(tag):
                    parts.append(f'<p class="celldoc">'
                                 f'{html.escape(docs[tag])}</p>')
            else:
                parts.append('<h3 class="cell">setup</h3>')
            parts.append(f'<pre class="code">{html.escape(code)}</pre>')
            got = outputs.get(tag)
            if got:
                parts.append(f'<pre class="out">{html.escape(got)}</pre>')
            if tag and tag == figblock:
                parts.append(figure_html(tag))
        tail = outputs.get(None) if cells[0][0] else None
        if tail and cells[0][0] is not None:
            parts.append(f'<pre class="out">{html.escape(tail)}</pre>')
    else:
        parts.append("<h2>Source</h2>")
        parts.append(f'<pre class="code">{html.escape(info["src"])}</pre>')
    plain = detex_meta(name)
    head = (f'<link rel="canonical" href="{SITE_URL}/terms/{key}-demo.html">\n'
            f'<meta name="description" content="Python demo verifying the '
            f'claims of the dictionary entry {html.escape(plain)}.">\n'
            + og_html(f"{plain} — Python demo",
                      f"Python demo verifying the claims of the dictionary "
                      f"entry {plain}.",
                      f"{SITE_URL}/terms/{key}-demo.html", term_og_image(key)))
    return page(f"{plain} — Python demo — Dictionary of Applied ML",
                "\n".join(parts), head)


def name_html(n):
    """Term name for pages without MathJax: math spans become <i>…</i>
    ("$k$-means" -> "<i>k</i>-means"), so the index shows the italic k of
    the typeset name instead of plain text (or, before detex_meta, raw
    dollars)."""
    parts = re.split(r"\$([^$]*)\$", n)
    return "".join(
        f"<i>{html.escape(detex_meta('$' + p + '$'))}</i>" if i % 2
        else html.escape(p)
        for i, p in enumerate(parts))


def home_jsonld():
    """schema.org identity for the site, as one @graph.

    The dictionary loses its own name in search to the Google Books record
    and the YouTube clips of the same work, which outrank it on domain
    authority. Those are not competitors, they are the same thing, and
    sameAs is the statement that lets a crawler consolidate them with this
    site as the entity's home. The homepage carried no structured data at
    all before this; every term page declared a DefinedTerm, but nothing
    declared the set they belong to."""
    site = {"@type": "WebSite", "@id": f"{SITE_URL}/#website",
            "name": "Dictionary of Applied Machine Learning",
            "url": f"{SITE_URL}/", "inLanguage": "en",
            "license": "https://creativecommons.org/licenses/by/4.0/",
            "author": {"@id": ORCID}, "sameAs": SAME_AS,
            "about": {"@id": f"{SITE_URL}/#book"}}
    book = {"@type": "Book", "@id": f"{SITE_URL}/#book",
            "name": "Dictionary of Applied Machine Learning",
            "isbn": ISBN, "url": f"{SITE_URL}/", "inLanguage": "en",
            "author": {"@id": ORCID}, "sameAs": SAME_AS}
    person = {"@type": "Person", "@id": ORCID, "name": AUTHOR,
              "sameAs": [ORCID],
              "affiliation": {"@type": "Organization",
                              "name": "Aalto University"}}
    graph = {"@context": "https://schema.org",
             "@graph": [site, book, person]}
    return (f'<script type="application/ld+json">'
            f"{json.dumps(graph)}</script>\n")


def index_page(published, demo_keys=(), topics=()):
    # letters-only collation matches the book glossary's sort={kmeans}:
    # "kernel method" < "k-means", the hyphen does not sort the term first
    demo_keys = set(demo_keys)
    items = "\n".join(
        f'    <li><a href="terms/{k}.html">{name_html(n)}</a>'
        + (f' <a class="demomark" href="terms/{k}-demo.html" '
           f'title="Python demo">py</a>' if k in demo_keys else "")
        + "</li>"
        for n, k in sorted(
            published,
            key=lambda p: re.sub(r"[^a-z0-9]", "", detex_meta(p[0]).lower())))
    # the German edition, where it exists, is linked like any other page:
    # see the note in term_page_html on why the hreflang pair is not a link
    de_nav = (f' · <a href="{GERMAN_DIR}/" hreflang="de" title="die '
              f'deutsche Ausgabe, {len(GERMAN_KEYS)} übersetzte '
              f'Einträge">Deutsch</a>' if GERMAN_KEYS else "")
    # The glossary hubs, largest first (topic_pages() sorts them), so the
    # index is not the only page from which a term page is reachable. Empty
    # when a build writes no hubs, and the row disappears with it.
    topic_nav = ('  <p class="sub">By glossary: ' + " · ".join(
        f'<a href="{fn}" title="{n} terms">{html.escape(title)}</a>'
        for fn, title, n, _html in topics) + "</p>\n") if topics else ""
    body = f"""  <h1>Dictionary of Applied Machine Learning</h1>
  <div class="fundrow">
{funding_html()}
{funding_logos_html()}
  </div>
  <p class="sub">Course edition, CC&nbsp;BY&nbsp;4.0. Each term links a
  typeset PDF and a Python script that recomputes what the entry states;
  <span class="demomark-note"><code>py</code> marks a term whose demo runs in
  the browser via Colab</span>.</p>
{search_html("")}
{topic_nav}  <p class="sub"><a href="start-here.html">Start here</a> ·
  <a href="demos.html">Demos</a> ·
  <a href="how-it-is-made.html">How this book is built</a> ·
  <a href="symbols.html">List of symbols</a> ·
  <a href="for-instructors.html">For instructors</a> ·
  <a href="mcp.html">MCP server</a> ·
  <a href="linters.html">The linters</a> ·
  <a href="people.html">People</a>{de_nav}</p>
  <ul class="index" id="terms">
{items}
  </ul>"""
    desc = ("Dictionary of Applied Machine Learning (course edition, "
            "CC BY 4.0): definitions of machine-learning terms, each with "
            "citations, figures and a Python script.")
    head = (f'<link rel="canonical" href="{SITE_URL}/">\n'
            f'<meta name="description" content="{desc}">\n'
            + scholar_head("Dictionary of Applied Machine Learning",
                           isbn=ISBN, doi=CONCEPT_DOI)
            + og_html("Dictionary of Applied Machine Learning", desc,
                      f"{SITE_URL}/", kind="website")
            + home_jsonld())
    return page("Dictionary of Applied Machine Learning", body, head,
                footer_funding=False)


def book_intro_tex():
    """The book's Introduction — the basic ML picture — as it stands in the
    master document, between \\section*{Introduction} and the \\newpage that
    closes it. Blank-line paragraph breaks become the \\\\ separators the
    Converter splits paragraphs on, but only OUTSIDE figure environments:
    a \\par inside a TikZ option list ends the picture."""
    src = open(MASTER_TEX, encoding="utf-8").read()
    m = re.search(r"\\section\*\{Introduction\}(.*?)\\newpage", src, re.S)
    if not m:
        raise RuntimeError("no Introduction section in the master document")
    body = m.group(1)
    body = re.sub(r"\\addcontentsline\{[^}]*\}\{[^}]*\}\{[^}]*\}", "", body)
    parts = re.split(r"(\\begin\{figure\}.*?\\end\{figure\})", body,
                     flags=re.S)
    parts = [p if p.startswith("\\begin{figure}")
             else re.sub(r"\n[ \t]*\n", "\n\\\\\\\\\n", p) for p in parts]
    return "".join(parts)


def method_page(conv, build_dir):
    """How this book is built: the basic ML picture the dictionary is
    organized around — the book's own Introduction, rendered from its LaTeX
    source — followed by the account of how the entries are checked. The
    site shows the output; this page says what stands behind it."""
    try:
        conv.out_terms_dir = build_dir
        intro_html = conv.convert("intro", book_intro_tex())
    except Exception as exc:
        print(f"WARNING: Introduction not rendered on how-it-is-made.html "
              f"({exc})", file=sys.stderr)
        intro_html = ""
    intro_block = f"""
  <h2>The basic ML picture</h2>
  <p class="sub">The book's Introduction, rendered from its LaTeX
  source — the idea every entry elaborates.</p>
{intro_html}
  <p>The notation these entries share is collected in the
  <a href="symbols.html">List of symbols</a>.</p>
""" if intro_html else """
  <p>The notation the entries share is collected in the
  <a href="symbols.html">List of symbols</a>.</p>
"""
    stamp = page_source_last_updated("method_page")
    updated = (f'\n  <p class="updated">Updated on {stamp}</p>' if stamp else "")
    body = f"""  <h1>How this book is built</h1>{updated}
  <p class="sub">The idea the dictionary is organized around, the practices
  applied to each entry, and the checks run over it.</p>
{intro_block}
  <h2>From one LaTeX entry to every output</h2>
  <p>Each term is one <code>\\newglossaryentry</code> in a LaTeX chapter
  file of the book, and that entry is the single source of everything the
  term appears in. Its <code>description</code> is the definition: prose
  with every technical noun linked to its own entry by <code>\\gls</code>,
  displayed equations written with the book's macros (one macro per
  quantity, so the feature vector, the training set and the learning rate
  render the same way in every entry), TikZ or pgfplots figures, citations
  into one shared bibliography, an optional block of synonyms, and a
  closing "See also" list. Its <code>abstract</code> is a self-contained
  summary of four to eight sentences whose first sentence is written to be
  read alone. The remaining fields fix how the term renders when another
  entry links it: the full form on first use, the abbreviation afterwards,
  and the plural.</p>
  <pre class="code">\\newglossaryentry{{key}}
{{name={{full name (ABBR)}},
    description={{First sentence defines the term. ... \\gls{{otherterm}} ...
        \\\\
        See also: \\gls{{relatedterm1}}, \\gls{{relatedterm2}}.}},
    abstract={{Four to eight sentences, the first a standalone definition.}},
    first={{full name (ABBR)}}, text={{ABBR}},
    type=CHAPTER_TYPE
}}</pre>
  <p>From that source, scripts derive every output; no second copy of the
  text exists anywhere. The book itself is typeset by LuaLaTeX with the glossaries
  package. <code>export_terms.py</code> typesets each entry as a standalone
  publication — title, abstract, definition, cross references, the
  reference list resolved from the shared bibliography — and skips entries
  whose source has not changed, so a revision rebuilds one PDF. This site
  is produced by <code>export_term_site.py</code>, which converts the same
  LaTeX to HTML: prose and links directly, mathematics typeset to SVG at
  build time by MathJax so that no script runs in the reader's browser,
  figures compiled by LuaLaTeX into SVG and cached by content, and the
  reference list into a numbered bibliography with DOIs. The same run
  writes the retrieval surfaces — <code>llms.txt</code>, a JSON export of
  all terms, and schema.org metadata on each page — and the notebooks and
  the LaTeX macro package of the public companion repository.</p>
  <p>Where an entry states something that can be computed, a Python script
  named after the term computes it: fixed seeds, NumPy and Matplotlib only,
  its results written to CSV files that the entry's pgfplots figures read
  directly, so a figure in the PDF and its preview on the term page show
  the same numbers. The script is cut into blocks that the term page
  publishes as notebook cells beside the paragraphs they back. Each script
  ends in explicit checks of the numbers the entry quotes, and the checks
  are written against what the entry says rather than what the script
  computes. The reason is one failure: for three days the entry on
  distribution shift showed a scatterplot whose caption described the
  summer days after deployment while the plotted rows were winter days. Every quoted
  number was correct, because it was computed on the right array; only the
  file written for the plot came from the wrong one, and no check read that
  file. The check that would have caught it compares the plotted feature
  values with the winter maximum, and every plot file now carries one.
  Every revision of an entry is one commit that names the term, so the
  history of a definition is one search of the log, and reviews arrive as
  annotated PDFs whose marks are extracted and answered one by one.</p>
  <p>The same source also speaks. A script turns an entry's abstract into
  the words a reader would say, every abbreviation spelled out and every
  formula read as words, and a text-to-speech model synthesizes it in the
  author's voice, cloned from eighteen seconds of a published lecture
  recording; the audio opens with a spoken disclosure that the voice is
  synthetic, and the generator's watermark is left in place so that a
  cloned voice of a named person stays detectable. The synthesis runs on
  the Triton cluster of Aalto Science-IT as a separate job, never as part
  of the build, which publishes whatever audio exists: the player under
  the entry's tool row and the podcast feed. Where the author has read an
  abstract himself, that recording replaces the synthesized one and the
  page says so.</p>

  <h2>How an entry is shaped</h2>
  <p>Every entry follows the same four beats, in order. It opens on a
  <strong>problem</strong>, stated concretely enough for a first-year
  student to picture before any formalism arrives — most often a day of
  weather at Krems an der Donau in Austria, from the public records of
  GeoSphere Austria, or a patch of an aerial photograph of the Wachau, so
  that numbers in one entry can be compared with numbers in another. It
  then gives <strong>the answer</strong> the term names: the definition and
  the mechanism behind it. It reports <strong>the result on that
  problem</strong>, with the numbers the entry's own script computes. And
  it closes on <strong>where the method fails and what to use
  instead</strong>: not a verdict on the method, but what it costs and
  what it gives in return.</p>
  <p>The last beat is the one a dictionary usually leaves out, and it is
  the one a reader deciding between two methods needs. The entry on the
  mean squared error, for example, ends by saying that squaring lets a
  single mismeasured value dominate a year of data, that the mean absolute
  error does not, and that the difference is visible in the constant each
  one prefers: the mean of the values against their median. An entry about
  a mathematical object rather than a method is the exception, since a
  limitation attaches to a claim and not to the object — an eigenvector has
  none, while the statement that eigenvectors are orthogonal has one, that
  the matrix be symmetric.</p>

  <h2>Evidence for the statements</h2>
  <p>A statement in an entry is backed by a citation, by a figure or
  derivation in the entry, or by a numerical experiment. Where the backing
  is an experiment, the script is published beside the term, so the
  computation can be repeated. A checker, <code>check_claims</code>, reads
  the entry sentence by sentence and lists statements for which it finds
  none of these. A second pass of the same checker asks of every sentence
  what it means precisely, and flags wrong quantifiers, glosses that
  conflict with the formal definition, and referents that are never named:
  "the iterates converge" without saying to what, or "methods of the same
  form" where no form was named. A third pass reads the cited works
  themselves: it retrieves the passages of the source closest to the
  sentence and flags a claim the retrieved passages do not carry. Its test
  case was a planted sentence saying that Grad-CAM keeps the largest
  gradient over the grid; the cited paper averages the gradients over the
  grid, and the pass reported the sentence as unsupported. Each list is a
  working list: it records what has not been backed yet, not a guarantee
  that nothing remains.</p>

  <h2>Citation pinpoints</h2>
  <p>A citation names a location in a work: a section, a numbered result,
  an example. A citation can name the right work and the wrong location in
  it, which a check of the bibliography does not detect. A checker,
  <code>check_ref_accuracy</code>, therefore locates the pinpoint in the
  text of the source, and the passage found there is compared with the
  statement it supports. Three corrections made this way:
  an identity displayed in Sect.&nbsp;2.3.1 of Boyd and Vandenberghe had
  been cited to 2.5.1, where it is proved rather than stated; a definition
  of completeness had been cited to the Hilbert-space chapter of Bauschke
  and Combettes, which assumes it, rather than to Sect.&nbsp;1.12, which
  states it; and the definition of the validation error had been cited to
  Sect.&nbsp;1.3 of Bishop, which introduces the validation set but never
  the error computed on it. The last one shows the common fault: a
  pinpoint that resolves, reads plausibly, and still does not state the
  claim it was attached to, so the checker reports a passage that only
  implies a claim separately from one that contradicts it. A complementary checker, <code>check_canonical_refs</code>,
  asks the question the others cannot: it names the most authoritative
  works for the concept — the paper that coined the term, the standard
  textbook, a survey — and reports which of them the entry does not
  cite.</p>

  <h2>Automated checks</h2>
  <p>More than forty checkers run over an entry, and one command runs the
  whole suite and renders the findings as one page per term, defects
  first. Every checker, every house rule and the checker that enforces it,
  are listed on <a href="linters.html">the linters page</a>, generated from
  the project's manifest at each build. Most of them exist because a
  reviewer found the fault once; each is named here with the fault it
  catches.</p>
  <ul>
  <li><code>check_articles</code>: the article before an abbreviation,
  which depends on what is rendered. A term's first use in an entry
  expands ("a large language model"), every later use abbreviates ("an
  LLM"), so the same source can need "a" in one place and "an" in the
  next. The checker reads the typeset PDF to decide.</li>
  <li><code>check_plurals</code>: a plural made by appending "s" to a
  linked term, which renders the abbreviation's parenthesis inside the
  word, "floating-point operation (FLOP)s".</li>
  <li><code>check_figures</code>: a figure without a caption or never
  referenced in the prose, a legend drawn with a box, a gridded plot, a
  caption that names "the dashed arrows" over arrows that are solid, and
  two curves that differ only in color, which a grayscale print cannot
  tell apart.</li>
  <li><code>check_macros</code> and <code>check_raw_notation</code>: a
  quantity written out where the book has a macro for it,
  <code>\\mathbf{{x}}</code> for the feature vector instead of
  <code>\\featurevec</code>, which would let one entry typeset it
  differently from all others.</li>
  <li><code>check_margins</code>: a line of the typeset entry running
  into the margin, usually a long formula or URL.</li>
  <li><code>check_bullshit</code>: filler vocabulary ("paradigm",
  "leverage"), vague intensifiers ("very large", "roughly"), and a
  comparison whose second term is never named ("methods of the same
  form").</li>
  <li><code>check_circular</code>: a sentence that argues for what the text
  already granted, "three examples of Hilbert spaces are ... the first is
  complete and is therefore a Hilbert space".</li>
  <li><code>check_types</code>: a property the book does not define for
  that object, "the hypothesis space is too rich", where the book measures
  a hypothesis space by its size.</li>
  <li><code>check_jargon</code>, with a language model: a metaphor that
  carries no claim a student could check ("the workhorse of
  optimization", "under the hood"), as against one that does ("the penalty
  term shrinks the parameters").</li>
  <li><code>check_figures</code>, second pass, with a language model:
  grayscale renders of every figure, judged for whether every distinction
  the caption makes survives without color.</li>
  </ul>
  <p>Most checkers are advisory: they report candidates, and the decision
  stays with the author.</p>

  <h2>Composition</h2>
  <p>Three checkers judge quality rather than correctness, reviewing each
  entry against named doctrines of technical writing.
  <code>check_bertsekas</code> applies Bertsekas's rules for mathematical
  writing: organize in segments, keep notation and nomenclature consistent,
  give examples and counterexamples, visualize.
  <code>check_winston</code> applies Winston's heuristics for memorable
  teaching: one key idea that recurs, a fence against confusable neighbors,
  a near miss, and a handle — the symbol, slogan, or story by which a
  reader retrieves the entry. <code>check_mcenerney</code> applies
  McEnerney's doctrine of reader value: name the problem the entry
  resolves, and its cost, before the solution. Two word-level checkers,
  <code>check_register</code> and <code>check_pruning</code>, flag padding
  ("one way to do this is", "note that", "makes use of" for "uses",
  "clearly") and sentences whose deletion loses nothing, with a stricter
  standard for abstracts, where every sentence must carry an essential
  point. These three doctrines are applied more loosely than the other
  checks: they are adapted to the entry form (an entry has no
  introduction in which to preview itself, and cross-references stand in
  for a chapter's development), and house style overrides them where they
  conflict; the publisher's impersonal voice wins over Bertsekas's advice
  to write "we". What remains is a reviewer that asks, for every entry,
  what the reader gains, which neighboring concept they might confuse it
  with, and which sentence they will remember it by.</p>

  <h2>Terminology</h2>
  <p>One word per concept. Where the literature uses one word for two
  concepts, the entries separate them: a <em>feature transformation</em>
  maps the feature vector of a data point to another feature vector, while a
  <em>feature map</em> is the grid of activations produced by one channel of
  a convolutional layer. Both names are standard in their own literature,
  which is why the distinction is recorded. Two checkers enforce it:
  <code>check_wording_consistency</code> flags an entry that mixes variants
  of one concept (<em>sample</em>, <em>instance</em> and
  <em>observation</em> for data point), and
  <code>check_word_repetition</code> the same word repeated within a few
  lines — except for a term's own name, which is repeated deliberately
  instead of varied.</p>

  <h2>Licence</h2>
  <p>The course edition is licensed CC&nbsp;BY&nbsp;4.0. It is distinct from
  the <em>Dictionary of Applied Machine Learning</em> to be published by
  Springer. Each term page carries a citation block, a typeset PDF, and the
  Python script for that term.</p>

  <p class="sub"><a href="./">Back to the index</a></p>"""
    desc = ("How the Dictionary of Applied Machine Learning is built: the "
            "basic ML picture its entries elaborate, evidence for its "
            "statements, citation pinpoints located in the sources, and "
            "more than forty automated checkers per entry.")
    head = (f'<link rel="canonical" href="{SITE_URL}/how-it-is-made.html">\n'
            f'<meta name="description" content="{desc}">\n'
            + og_html("How this book is built — Dictionary of Applied ML",
                      desc, f"{SITE_URL}/how-it-is-made.html")
            + mathjax_head())
    return page("How this book is built — Dictionary of Applied ML",
                body, head)


# ------------------------------------------------------------ German edition
# The German edition lives under /de/ of this site (decided with the author
# 2026-11-16/17; kiwoerterbuch.de and its siblings redirect there). Its term
# pages are not built yet: translate_entries.py fills translations/de/ and
# compiles each accepted entry into a standalone PDF, and wiring that cache
# into the HTML pipeline is the next step. What the build writes under /de/
# today is the holding page (deploy/site-de/index.html, copied so that it is
# a built file and not a hand-placed one) and the German counterpart of
# how-it-is-made.html, which says how the translation is made rather than
# how the book is — the author's request of 2026-11-25: the English page
# explains the entries' evidence and checks, and a German reader landing on
# a machine-translated entry needs to know what was translated by what,
# which names were fixed by whom, and what the English source still decides.
GERMAN_DIR = "de"
GERMAN_METHOD_PAGE = "wie-sie-entsteht.html"
# a copy of the term table beside the method page, which links it (author's
# request, 2026-12-09); the two coinage columns stay internal by the
# author's decision of 2026-11-29 (companion issue #31)
GERMAN_TABLE_PUBLIC = "terms_de.csv"
GERMAN_TABLE_INTERNAL = ("coinage", "coinage_reason")
GERMAN_HOLDING_SRC = os.path.join(ROOT, "deploy", "site-de", "index.html")


def footer_html_de():
    return (f'<footer>Betreut von <a href="{ORCID}" rel="author">'
            f'{AUTHOR}</a>, Aalto-Universität · '
            f'<a href="/people.html">Mitwirkende</a> · '
            f'ISBN {ISBN} · DOI <a href="https://doi.org/{CONCEPT_DOI}">'
            f'{CONCEPT_DOI}</a> · CC BY 4.0 · Kursausgabe, zu '
            f'unterscheiden vom urheberrechtlich geschützten '
            f'<em>Dictionary of Applied Machine Learning</em> bei Springer<br>'
            f'Korrekturen und Vorschläge sind willkommen: '
            f'<a href="mailto:{FEEDBACK_EMAIL}?subject='
            f'Dictionary%20of%20Applied%20ML%20(deutsche%20Ausgabe)">'
            f'{FEEDBACK_EMAIL}</a>'
            f'{funding_html()}</footer>')


CSS_DE = ("<style>p.benennung{font-size:.92em;color:#444;margin-top:1.4em}"
          "ul.benennung{font-size:.88em;color:#555;margin-top:.2em}"
          "ul.benennung li{margin:.15em 0}</style>\n")


def page_de(title, body, extra_head=""):
    """page() with lang="de" and the German footer; same CSS, icons and
    counter, so the two editions look like one site."""
    body, extra_head = prerender_math(body, extra_head)
    return (f'<!DOCTYPE html>\n<html lang="de">\n<head>\n<meta charset="utf-8">\n'
            f'<meta name="viewport" content="width=device-width, initial-scale=1">\n'
            f"{ICON_LINKS}"
            f"<title>{html.escape(title)}</title>\n{extra_head}"
            f"<style>{CSS}</style>\n{CSS_DE}{COUNTER}</head>\n<body>\n<main>\n{body}\n</main>\n"
            f"{footer_html_de()}\n</body>\n</html>\n")


def german_translation_facts(n_published=None):
    """The numbers the German method page states, read from the artefacts
    rather than typed in: the term table and the evidence its notes name,
    the translation cache and the models recorded in its headers."""
    import csv as _csv
    facts = {"n_terms": 0, "n_din": 0, "n_wiki": 0, "n_aiact": 0,
             "n_fraunhofer": 0, "n_textbook": 0, "n_cached": 0, "models": [],
             "n_published": n_published or 0}
    notes = []
    table = os.path.join(ROOT, "assets", "terms_de.csv")
    if os.path.isfile(table):
        with open(table, encoding="utf-8") as fh:
            rows = list(_csv.DictReader(fh))
        notes = [(r.get("note") or "") for r in rows]
        facts["n_terms"] = len(rows)
        facts["n_din"] = sum("DIN" in n for n in notes)
        facts["n_wiki"] = sum("wikipedia" in n.lower() for n in notes)
        facts["n_aiact"] = sum(bool(re.search(r"AI Act|KI-Verordnung", n))
                               for n in notes)
        facts["n_fraunhofer"] = sum("Fraunhofer" in n for n in notes)
        facts["n_textbook"] = sum("Lehrbuch:" in n for n in notes)
    # the request limits are the translator's constants, not a number typed
    # into the page: it still said "neuntausend Zeichen" after they changed
    # (2026-12-03)
    facts["chunk"], facts["call"], facts["gls_per_call"] = 0, 0, 0
    facts["model_now"], facts["retry_model"] = "", ""
    try:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import translate_entries as _tr
        facts["chunk"] = getattr(_tr, "CHUNK", 0)
        facts["call"] = getattr(_tr, "CALL", 0)
        facts["gls_per_call"] = getattr(_tr, "GLS_PER_CALL", 0)
        facts["model_now"] = getattr(_tr, "DEFAULT_MODEL", "")
        facts["retry_model"] = getattr(_tr, "RETRY_MODEL", "")
    except Exception:
        pass
    cache = glob.glob(os.path.join(ROOT, "translations", "de", "*.tex"))
    # only the cached translations of PUBLISHED entries count, else the
    # page said "von den 152 ... sind 155 übersetzt" (2026-12-03)
    tj = os.path.join(ROOT, "termsite", "terms.json")
    published = None
    if os.path.isfile(tj):
        try:
            with open(tj, encoding="utf-8") as fh:
                published = {t["key"] for t in json.load(fh).get("terms", [])}
        except Exception:
            published = None
    facts["n_cached"] = (sum(os.path.basename(fn)[:-4] in published for fn in cache)
                         if published is not None else len(cache))
    models = set()
    for fn in cache:
        with open(fn, encoding="utf-8") as fh:
            for line in fh:
                if line.startswith("%% model:"):
                    models.add(line.split(":", 1)[1].strip())
                if not line.startswith("%%"):
                    break
    facts["models"] = sorted(models)
    facts["models_old"] = [m for m in facts["models"] if m != facts["model_now"]]
    # the inflected links the case step wrote, the German PDFs compiled, and
    # the translations older than their English source -- counted over the
    # PUBLISHED caches, as n_cached is (the page said "rund zweitausend"
    # gebeugte Verweise while the caches held 4800, 2026-12-09)
    pub_cache = [fn for fn in cache
                 if published is None or os.path.basename(fn)[:-4] in published]
    n_links = 0
    for fn in pub_cache:
        with open(fn, encoding="utf-8") as fh:
            src = fh.read()
            n_links += sum(1 for t in re.findall(r"\\glslink\{[^}]*\}\{([^}]*)\}",
                                                 src) if t.strip())
            # the case commands are inflected links too, since 2026-12-21
            n_links += len(re.findall(r"\\[Gg]ls(?:gen|datpl)\{[^}]*\}", src))
    facts["n_links"] = n_links
    facts["n_pdf"] = sum(os.path.isfile(os.path.join(
        GERMAN_PDF_BUILD, os.path.basename(fn)[:-4] + ".pdf")) for fn in pub_cache)
    try:
        facts["n_stale"] = sum(1 for k, e in german_entries().items()
                               if e.get("stale") and (published is None or k in published))
    except Exception:
        facts["n_stale"] = 0
    if not facts["n_published"]:
        tj = os.path.join(ROOT, "termsite", "terms.json")
        if os.path.isfile(tj):
            try:
                with open(tj, encoding="utf-8") as fh:
                    facts["n_published"] = len(json.load(fh).get("terms", []))
            except Exception:
                pass
    return facts


def german_method_page(n_published=None):
    """Wie entsteht diese Übersetzung?: the German counterpart of
    how-it-is-made.html. The English page explains the book; this one
    explains the translation, since that is what stands between a German
    reader and the checked English source."""
    f = german_translation_facts(n_published)
    if f["model_now"]:
        models = f'derzeit <code>{f["model_now"]}</code>' + (
            "; ältere Übersetzungen stammen von "
            + ", ".join(f"<code>{m}</code>" for m in f["models_old"])
            if f["models_old"] else "")
    else:
        models = ", ".join(f"<code>{m}</code>" for m in f["models"]) or "ein großes Sprachmodell"
    retry_note = (", derzeit dasselbe Modell" if f["retry_model"] == f["model_now"]
                  else f', derzeit <code>{f["retry_model"]}</code>') if f["retry_model"] else ""
    n_links_text = (f'rund {round(f["n_links"] / 100) * 100}' if f["n_links"] >= 1000
                    else str(f["n_links"]))
    stale_note = f' (derzeit {f["n_stale"]})' if f["n_stale"] else " (derzeit keiner)"
    pdf_text = (f'Zu allen {f["n_cached"]}' if f["n_pdf"] == f["n_cached"]
                else f'Zu {f["n_pdf"]} der {f["n_cached"]}')
    # the pipeline's own description; a step the manifest misses stops the build
    tr = _translate_entries_module()
    gaps = tr.pipeline_gaps()
    if gaps:
        raise RuntimeError("translate_entries.py changed without its page: " + "; ".join(gaps))
    steps = "\n".join(
        f'  <li>{html.escape(text)}'
        + (" <code>" + "</code>, <code>".join(html.escape(c) for c in covers) + "</code>" if covers else "")
        + "</li>"
        for _, covers, text in tr.pipeline_manifest())
    stale_stand = (f', {f["n_stale"]} davon aus einer Übersetzung, die älter ist '
                   f'als ihre heutige englische Quelle.' if f["n_stale"] else ".")
    stand = (f'Von den {f["n_published"]} veröffentlichten Einträgen sind '
             f'{f["n_cached"]} übersetzt und durch die Strukturprüfung gekommen'
             + stale_stand
             if f["n_published"] else
             f'{f["n_cached"]} Einträge sind übersetzt und durch die '
             f'Strukturprüfung gekommen' + stale_stand)
    link_tr = script_link("translate_entries.py")
    link_ex = script_link("export_term_site.py")
    link_ck = script_link("check_translation_page.py")
    stamp = german_method_last_updated()
    updated = (f'\n  <p class="updated">Zuletzt geändert am {stamp}</p>'
               if stamp else "")
    body = f"""  <h1>Wie entsteht diese Übersetzung?</h1>{updated}
  <p class="sub">Die deutsche Ausgabe wird aus der englischen abgeleitet:
  jeder Eintrag wird auf der Ebene seines LaTeX-Quelltexts übersetzt, mit
  einer vom Autor festgelegten Terminologie, und nur angenommen, wenn seine
  Struktur unverändert geblieben ist. Wie die englischen Einträge selbst
  entstehen und geprüft werden, sagt die Seite
  <a href="{SITE_URL}/how-it-is-made.html" hreflang="en">How this book is
  built</a>.</p>

  <h2>Im Überblick: Eingabe, Programme, Ausgabe</h2>
  <p><strong>Eingabe</strong> sind die LaTeX-Kapiteldateien der englischen
  Ausgabe, <code>chapter_*.tex</code>. Darin steht jeder Begriff als ein
  <code>\\newglossaryentry</code>-Block, und dieser Block ist der ganze
  Quelltext des Eintrags: Abstract, Definition, Formeln, Abbildungen,
  Literaturverweise. Dazu kommt die Begriffstabelle
  <a href="{GERMAN_TABLE_PUBLIC}"><code>assets/terms_de.csv</code></a>,
  die festlegt, wie jeder Fachbegriff auf Deutsch heißt.</p>
  <p><strong>Ausgabe</strong> ist die HTML-Seite, auf der Sie einen Begriff
  lesen, etwa <code>/de/terms/&lt;Schlüssel&gt;.html</code>, dazu das
  deutsche Verzeichnis, der Suchindex und die Sitemap. Zu vielen Einträgen
  kommt ein deutsches PDF.</p>
  <p><strong>Dazwischen laufen zwei Programme, und zwar zu verschiedenen
  Zeitpunkten.</strong></p>
  <ol>
  <li>{link_tr} liest den englischen Block, übersetzt ihn, wendet die unten
  beschriebenen Reparaturen an, prüft die Struktur und legt das Ergebnis als
  <code>translations/de/&lt;Schlüssel&gt;.tex</code> ab. Dieser
  Zwischenspeicher ist die eigentliche Übersetzung. Das Programm läuft
  <em>nicht</em> automatisch: es wird von Hand gestartet, für einen Eintrag,
  dessen englische Quelle sich geändert hat. Derzeit sind {f["n_cached"]}
  Übersetzungen gespeichert.</li>
  <li>{link_ex} baut daraus die Seiten. Es übersetzt nichts, sondern liest
  den Zwischenspeicher, setzt die Namen aus der Begriffstabelle ein,
  verlinkt die Begriffe untereinander und schreibt das HTML. Dieses Programm
  läuft bei jedem Aufbau der Website, also auch dann, wenn sich an der
  Übersetzung nichts geändert hat.</li>
  </ol>
  <p>Ein drittes Programm, {link_ck}, übersetzt ebenfalls nichts: es
  vergleicht diese Seite hier mit dem Programmcode und meldet, wenn ein
  Schritt beschrieben wird, den es nicht mehr gibt, wenn ein Schritt fehlt,
  oder wenn ein Beispiel unten nicht mehr das ergibt, was dort steht.</p>
  <p>Weil die Übersetzung im Zwischenspeicher liegt und der Seitenaufbau sie
  nur liest, kann eine deutsche Seite älter sein als ihre englische Quelle:
  nämlich dann, wenn der englische Eintrag geändert, der
  Übersetzungslauf aber noch nicht gestartet wurde{stale_note}.</p>

  <h2>Eine Quelle, zwei Sprachen</h2>
  <p>Jeder Begriff ist ein <code>\\newglossaryentry</code> in einer
  LaTeX-Kapiteldatei des Buchs, und dieser eine Eintrag ist die Quelle
  von allem, worin der Begriff erscheint: der gedruckte Band, das PDF des
  einzelnen Eintrags, die englische Seite, das Python-Notebook und die
  Exporte für Suchmaschinen und Sprachmodelle. Die deutsche Ausgabe ist
  eine weitere Ableitung aus derselben Quelle und wird nie von Hand
  bearbeitet. Eine Korrektur geht in den englischen Eintrag, in die
  Begriffstabelle oder in die Regeln des Übersetzungsprogramms; danach
  wird der Eintrag neu übersetzt oder, nach einer Änderung an Tabelle oder
  Regeln, ohne Modell aus der gespeicherten Übersetzung neu gesetzt.</p>
  <p>Übersetzt wird der Quelltext, nicht die exportierte HTML- oder
  Markdown-Fassung. Nur so bleiben Abbildungen, Bildunterschriften,
  Formeln, Literaturverweise, Registereinträge und das typografisch gesetzte
  PDF erhalten. Eine Übersetzung der fertigen HTML-Seite würde nur den
  Fließtext erfassen und alles andere verlieren.</p>

  <h2>Die Fachbegriffe</h2>
  <p>Welcher deutsche Name für welchen Begriff steht, entscheidet nicht das
  Sprachmodell, sondern eine Tabelle,
  <a href="{GERMAN_TABLE_PUBLIC}"><code>assets/terms_de.csv</code></a>,
  mit derzeit {f["n_terms"]} Begriffen (die verlinkte Kopie ist die
  Tabelle ohne ihre zwei internen Spalten zur Wortprägung). Jede Zeile
  nennt den deutschen Namen, die Abkürzung, das Genus, den Plural und,
  soweit das Deutsche dort eine eigene Form hat, den Genitiv Singular und
  den Dativ Plural (die beiden Formen, die ein deutscher Satz über den
  Nominativ hinaus verlangt), und den Beleg, auf den sich
  die Wahl stützt: die Norm DIN EN ISO/IEC 22989:2024-09 (Abschnitt 3,
  <em>Begriffe</em>) für {f["n_din"]} Begriffe, die deutsche Fassung der
  KI-Verordnung für {f["n_aiact"]}, der Leitfaden des Fraunhofer IAIS zum
  maschinellen Lernen für {f["n_fraunhofer"]}, die deutschsprachige
  Wikipedia für {f["n_wiki"]}, deutsche Lehrbücher, über Crossref mit
  Kapitel, Verlag und DOI belegt, für {f["n_textbook"]}, und für die
  mathematischen Begriffe deutsche Vorlesungsskripte zur linearen Algebra,
  Statistik und Optimierung; viele Zeilen nennen mehrere Belege. Wo die
  Quellen auseinandergehen, hält die Notiz der Zeile
  fest, warum ein Name den anderen vorgezogen wurde: <em>Trainingsdatensatz</em>
  statt <em>Trainingsmenge</em>, weil die Norm, die KI-Verordnung und die
  Wikipedia so sprechen und keine der Quellen <em>Trainingsmenge</em>
  schreibt; <em>Datenpunkt</em> statt <em>Beispiel</em>, weil das Buch ein
  Wort je Begriff führt und <em>Beispiel</em> daneben in seinem
  gewöhnlichen Sinn gebraucht wird; <em>Stützvektormaschine</em>, weil die
  Norm und der Fraunhofer-Leitfaden so schreiben, obwohl die Wikipedia den
  englischen Titel führt; <em>Data Leakage</em> unübersetzt, weil
  <em>Datenleck</em> im Deutschen eine Datenpanne meint.</p>
  <p>Aus der Tabelle werden alle Namensfelder eines Eintrags gebaut, auch
  die Form bei Erstnennung mit Abkürzung und der Plural. Das Sprachmodell
  sieht die Zeile, damit Artikel und Fall um einen verlinkten Begriff zum
  festgelegten Genus passen, aber es wählt keinen Namen.</p>

  <h2>Die Übersetzung</h2>
  <p>Ein großes Sprachmodell ({models}) übersetzt genau zwei Felder des
  Eintrags, die Zusammenfassung (<code>abstract</code>) und die
  Definition (<code>description</code>). Abbildungen, Algorithmus-Boxen
  und Tabellen werden vorher durch Platzhalter ersetzt und nur ihre
  Bildunterschriften zur Übersetzung gegeben. Die Prosa wird an
  Absatzgrenzen in Abschnitte von höchstens {f["chunk"]} Zeichen
  geteilt, und ein Auftrag an das Modell fasst so viele Abschnitte
  zusammen, wie zusammen unter {f["call"]} Zeichen und
  {f["gls_per_call"]} Querverweisen bleiben; ein langer Eintrag wird also
  in mehreren Aufträgen übersetzt.
  Geteilt wird nur an einer Absatzgrenze, nie innerhalb eines Satzes,
  und jeder Auftrag nennt dieselben verwiesenen Begriffe, so dass
  Benennung und Genus über die Teile hinweg gleich bleiben. Die Grenzen
  sind klein, weil das Modell in einem langen Auftrag Querverweise
  weglässt. Formeln, die Makros des
  Buchs (ein Makro je Größe, so dass der Merkmalsvektor in jedem Eintrag
  gleich gesetzt wird), die Schlüssel der Querverweise, die
  Zitierschlüssel, Labels und die Pfade zu den Datendateien der
  Abbildungen müssen Zeichen für Zeichen erhalten bleiben.</p>
  <p>Jeder Auftrag nennt dem Modell außerdem alle Begriffe, auf die der
  Eintrag verweist, mit deutschem Namen, Genus, Plural und Genitiv aus
  der Begriffstabelle. Denn ein Querverweis <code>\gls{{key}}</code>
  wird beim Setzen durch den Namen der Tabelle im Nominativ ersetzt;
  welcher Artikel und welche Adjektivendung davor stehen, entscheidet das
  Modell, und das kann es nur, wenn es das Genus kennt.</p>

  <h2>Fälle und Endungen</h2>
  <p>An einer Stelle verlangt das Deutsche mehr als das Englische. Der englische Quelltext schreibt jeden verlinkten Begriff als
  <code>\gls{{key}}</code>, und im Englischen ist das immer richtig, weil
  ein Substantiv dort keine Fälle hat. Im Deutschen rendert derselbe
  Aufruf stets den Nominativ, der Satz braucht aber oft eine andere Form:
  <em>des Datenpunkts</em>, <em>aus den 40 Datenpunkten</em>, <em>das tiefe
  Netz</em> (schwache Adjektivendung nach dem Artikel), <em>eines
  künstlichen neuronalen Netzes</em>. Die Begriffstabelle führt dafür zu
  jedem Substantiv neben Nominativ und Plural den Genitiv Singular und
  den Dativ Plural, aus dem deutschen Wiktionary übernommen oder, wo die
  Form regelmäßig ist, nach dessen Mustern gebildet (ein einwortiger
  Plural auf <em>-e</em>, <em>-er</em> oder <em>-el</em> erhält im Dativ
  ein <em>-n</em>); die
  übrigen Formen fallen im Deutschen mit dem Nominativ zusammen, bis auf
  die schwachen Maskulina (<em>den Gradienten</em>), deren Form aus dem
  Genitiv folgt, und die Adjektivendungen innerhalb eines mehrteiligen
  Namens, die sich regelmäßig aus dem Artikel ergeben.</p>
  <p>Welche Form ein Satz braucht, steht erst nach der Übersetzung fest:
  der Artikel oder die Präposition vor dem Verweis sagt den Fall. Ein
  Programmschritt liest deshalb die übersetzte Prosa und schreibt den
  Verweis um, wo ein Fall oder eine schwache Endung verlangt ist, in die
  Standardform <code>\glslink{{key}}{{flektierter Name}}</code> des
  Pakets <code>glossaries</code>: der Link zum Eintrag bleibt, das Wort
  wird gebeugt. Aus <code>aus den $40$ \glspl{{datapoint}}</code> wird so
  <code>aus den $40$ \glslink{{datapoint}}{{Datenpunkten}}</code>, aus
  <code>das \gls{{deepnet}}</code> wird
  <code>das \glslink{{deepnet}}{{tiefe Netz}}</code>. Das geschieht
  deterministisch aus der Tabelle, nicht durch das Modell, das diese
  Form auch auf Aufforderung nicht schreibt. Die Übersetzungen der
  veröffentlichten Einträge enthalten derzeit {n_links_text} solcher
  gebeugten Verweise.</p>

  <h2>Grammatikprüfung</h2>
  <p>Wahlweise (<code>--grammar</code>) liest LanguageTool, ein freies
  Grammatikprüfprogramm, die deutsche Prosa so, wie der Leser sie sieht:
  mit den Namen der Tabelle an jedem Verweis, ohne Formeln und Zitate. Es
  prüft die Übereinstimmung von Artikel, Adjektiv und Substantiv in Genus,
  Zahl und Fall und erkennt die Fehler, die ein Sprachmodell mit geratenem
  Genus macht: <em>zum Ausgabe</em>, <em>einem tiefes Netz</em>, <em>eines
  Zufallsvektor</em>. Wo sein Vorschlag nur den Artikel oder die Endung
  vor einem verlinkten Begriff betrifft, wird er übernommen (<em>der
  Gradient</em> statt <em>das Gradient</em>); jeder übrige Befund geht
  als Auflage in den zweiten Übersetzungsauftrag. Was danach bleibt, wird
  im Kopf der gespeicherten Übersetzung gezählt und gemeldet, lässt den
  Eintrag aber nicht scheitern: bis zum 27. November 2026 tat es das, und
  ein Lauf hielt so 33 Befunde zu sonst angenommenem Text zurück.
  Rechtschreib- und Typografieregeln sind
  ausgenommen, weil sie bei Fachwörtern und TeX-Befehlen fast nur
  Fehlmeldungen geben. Die meisten Fehler, die ein Leser findet, sieht
  LanguageTool nicht: ein Dativ Plural ohne Artikel (<em>auf
  ungelabelten Datenpunkte</em>), ein Genitiv nach einem Zahlwort, eine
  Adjektivendung nach <em>beide</em>. Auf fünf solcher Sätze aus der
  ersten Durchsicht der deutschen Ausgabe meldete es keinen einzigen.
  Diese Fehlerarten werden deshalb mit festen Regeln aus der Tabelle
  berichtigt (siehe oben); den Rest findet die Leseprüfung.</p>

  <h2>Die Leseprüfung</h2>
  <p>Die Strukturprüfung belegt, dass die Übersetzung jeden Verweis, jede
  Formel und jedes Zitat behalten hat; Deutsch lesen kann sie nicht. Eine
  tägliche Durchsicht der veröffentlichten Seiten neben ihren englischen
  Vorlagen, seit dem 2. Dezember 2026, fand an ihrem ersten Tag
  einundzwanzig Befunde auf sechs Seiten, achtzehn davon zu Artikel, Fall
  oder Endung oder zu stehengebliebenem Englisch (zum Beispiel <em>auf
  ungelabelten Datenpunkte</em>, <em>beide lineare Abbildungen</em>), die
  Strukturprüfung und LanguageTool nicht gemeldet hatten. Ein Befund wird
  als Regel beantwortet, nicht als Einzelkorrektur: die Regel geht in das
  Übersetzungsprogramm oder in die Tabelle und wird auf alle gespeicherten
  Übersetzungen angewendet. Dieselbe Lesung ist seither ein Schritt der
  Übersetzung selbst (<code>--reader</code>): ein Sprachmodell liest die
  deutsche Prosa neben der englischen, mit der Namensliste der
  verlinkten Begriffe, und meldet jeden Befund als genaue Textstelle mit
  Korrektur. Übernommen wird eine Korrektur nur, wenn ihre Textstelle
  genau einmal vorkommt, wenn sie nichts als Artikel und Endungen
  ändert – gleiche Wortzahl, jedes geänderte Wort ein Artikel oder mit
  denselben Anfangsbuchstaben wie zuvor, ein Verweis darf gebeugt, aber
  nicht umbenannt werden –, wenn die strukturelle Signatur danach
  unverändert ist und wenn die festen Regeln aus der Tabelle sie nicht
  sogleich rückgängig machen würden. Ein Befund zu einer Zahl oder einem fehlenden Satz wird
  nie übernommen, sondern gemeldet: er betrifft die englische Quelle oder
  verlangt eine neue Übersetzung.</p>

  <h2>Die Strukturprüfung</h2>
  <p>Eine Übersetzung wird nur angenommen, wenn ihre strukturelle Signatur
  der englischen gleicht: dieselben Querverweis-Schlüssel in derselben
  Zahl (ein <code>\glslink</code> zählt als Verwendung seines Schlüssels),
  dieselben Zitierschlüssel, dieselben Labels und Verweise, dieselben
  Formeln (bis auf die Wörter in <code>\\text{{}}</code>, die übersetzt
  werden dürfen), dieselben Makros, dieselben Umgebungen, dieselben
  Datendateien, ebenso viele Registereinträge. Eine Übersetzung, die
  einen Schlüssel übersetzt, einen Verweis weglässt oder eine Formel
  ändert, wird hier abgewiesen, bevor sie gesetzt wird.</p>
  <p>Sechs Fehler macht das Modell so regelmäßig, dass sie vor der
  Prüfung automatisch rückgängig gemacht werden. Je ein Beispiel aus den
  Übersetzungsläufen:</p>
  <ul>
  <li><strong>Dezimalkomma in einer Formel.</strong> Für
  <code>$0.85$</code> schreibt das Modell <code>$0,85$</code>, obwohl
  Formeln unverändert bleiben sollen. Jede Formel, die sich von der
  englischen nur durch solche Kommas unterscheidet, wird durch die
  englische ersetzt.</li>
  <li><strong>Übersetzter Schlüssel.</strong> Ein Querverweis hat einen
  festen englischen Schlüssel: <code>\\gls{{dataset}}</code>. Das Modell
  schreibt daraus <code>\\gls{{Datensatz}}</code> oder, nach dem Satz
  gebeugt, <code>\\gls{{Datensatzes}}</code>. Beides ist kein Schlüssel
  mehr; der englische wird aus der Vorlage zurückgesetzt.</li>
  <li><strong>Verlorener Querverweis.</strong> Aus
  <code>\\gls{{layer}}</code> wird das bloße Wort <em>Schicht</em>, und
  der Link zum Eintrag ist weg. Das Wort wird wieder zu
  <code>\\gls{{layer}}</code>.</li>
  <li><strong>Hinzugefügter Querverweis.</strong> Das Modell verlinkt ein
  Wort, das die englische Vorlage nicht verlinkt: ein
  <code>\\gls{{cluster}}</code> zu viel. Der überzählige Verweis wird zum
  bloßen Namen <em>Cluster</em>.</li>
  <li><strong>Zahl ohne Formelzeichen.</strong> Die Vorlage setzt eine
  Jahreszahl als Formel, <code>$2024$</code>; das Modell schreibt
  <em>2024</em> ohne die Dollarzeichen. Die Zahl wird wieder als Formel
  gesetzt.</li>
  <li><strong>Zweiter Registereintrag.</strong> Jeder Eintrag hat genau
  einen <code>\\index{{...}}</code> für das Buchregister; das Modell fügt
  einen zweiten für den deutschen Namen hinzu. Er wird entfernt.</li>
  </ul>
  <p>Dazu kommen zwei, die nicht die Sprache, sondern LaTeX betreffen. In
  einem Dateipfad wie <code>pythondemos/linreg_fit.csv</code> schreibt
  das Modell den Unterstrich als <code>\\_</code>, wie es in Fließtext
  richtig wäre; im Pfad wird die Datei dann nicht gefunden, und der
  Unterstrich wird zurückgesetzt. Und es zieht zwei bekannte Befehle zu
  einem zusammen, den es nicht gibt,
  <code>\\glspllink{{outcome}}{{Ergebnissen}}</code> aus
  <code>\\glspl</code> und <code>\\glslink</code>. Der Befehl wird zu
  <code>\\glslink</code>, und jeden <code>\\gls</code>-Befehl, den das
  Paket <code>glossaries</code> nicht kennt, meldet die Strukturprüfung
  seit dem 4. Dezember 2026 mit Namen, nachdem der erste durch sie
  hindurch bis in den Aufbau der Seite gelangt war.</p>
  <p>Scheitert die Prüfung trotzdem, wird die Übersetzung ein zweites Mal
  angefordert, mit den gefundenen Abweichungen im Auftrag und wahlweise
  von einem stärkeren Modell (<code>--retry-model</code>{retry_note}).
  Scheitert sie wieder, bleibt der Eintrag unübersetzt, die abgewiesene
  Fassung wird unter <code>translations/de/rejected/</code> abgelegt, und
  der Eintrag wird gemeldet.</p>
  <p>Mit <code>--compile</code> wird eine angenommene Übersetzung
  anschließend wie ein englischer Eintrag als eigenständiges PDF gesetzt,
  mit deutschen Überschriften und deutscher Silbentrennung, und mit den
  deutschen Namen aus der Tabelle an jedem Querverweis; ein Eintrag, der
  nicht fehlerfrei durch LuaLaTeX kommt, wird dann ebenfalls nicht
  angenommen. {pdf_text} übersetzten veröffentlichten Einträgen liegt
  ein solches PDF neben der Seite.</p>

  <h2>Nachführung</h2>
  <p>Zu jedem übersetzten Eintrag liegt eine Datei
  <code>translations/de/&lt;key&gt;.tex</code> mit dem vollständigen
  deutschen Eintrag und, in ihrem Kopf, dem SHA-256-Hash des englischen
  Quelltexts. Ein Eintrag, dessen englische Quelle sich nicht geändert
  hat, wird nie neu übersetzt; ein geänderter Eintrag gilt als veraltet,
  seine Seite wird weiter aus der alten Übersetzung gebaut, und der
  Aufbau sagt, wie viele Einträge so warten{stale_note}. Die Übersetzung
  läuft nie von selbst: kein Aufbau der Seite und kein Zeitplan ruft sie
  auf; der Autor stößt sie nach einer Änderung des englischen Eintrags
  von Hand an, mit der Leseprüfung, und übernimmt das Ergebnis in die
  Versionsverwaltung, so dass jeder Lauf gesehen wird. Die Dateien werden
  wie die Daten der Abbildungen in die Versionsverwaltung übernommen, so
  dass jede Änderung an der Übersetzung als Unterschied lesbar ist und
  ein Aufbau der Seite kein Sprachmodell braucht. Die Strukturprüfung
  kann jederzeit ohne Modell über alle gespeicherten Übersetzungen
  wiederholt werden, und ebenso die festen Reparaturregeln: eine Regel,
  die nach einer Übersetzung hinzukommt, wird in einem Lauf auf alle
  Dateien angewendet, statt {f["n_cached"]} Einträge neu zu übersetzen.</p>
  <p>Drei Programme tun die Arbeit, und ihr Quelltext liegt offen im
  <a href="{COMPANION_URL}" rel="noopener">Begleit-Repositorium</a>:
  {script_link("translate_entries.py")} übersetzt einen Eintrag,
  beugt die Verweise, prüft die Struktur und schreibt den Cache;
  {script_link("export_term_site.py")} baut daraus die deutschen
  Seiten, den Index, die Suchdaten und diese Seite;
  {script_link("check_translation_page.py")} prüft ohne einen Aufbau,
  dass diese Seite und das Übersetzungsprogramm übereinstimmen.</p>

  <h2>Die Schritte im Einzelnen</h2>
  <p>Diese Liste ist kein Text über das Programm, sondern aus ihm erzeugt:
  jeder Schritt von {script_link("translate_entries.py")} beschreibt
  sich selbst, in der Reihenfolge, in der er läuft, und ein Schritt ohne
  Beschreibung lässt den Aufbau dieser Seite scheitern. Was hier steht,
  ist deshalb, was läuft.</p>
  <ol class="pipeline">
{steps}
  </ol>

  <h2>Was gleich bleibt</h2>
  <p>Zahlen, Abbildungen und Daten sind in beiden Ausgaben dieselben: das
  Wetter in Krems an der Donau vom GeoSphere-Archiv und das Luftbild der
  Wachau, die Python-Demos, die sie berechnen, und die Ergebnisse, die die
  Einträge daraus zitieren. Die Demos selbst, ihr Code und ihre
  Kommentare, bleiben englisch. Die Literaturverweise sind dieselben
  Werke, und das <a href="symbols.html">Symbolverzeichnis</a> ist Zeile für Zeile
  auf dieselbe Weise übersetzt (die Symbole selbst sind das TeX des Buchs).</p>

  <h2>Stand</h2>
  <p>{stand} Jeder übersetzte Eintrag hat seine Seite unter
  <a href="./">dictionaryofml.org/de/</a>; für die übrigen wird vorerst
  auf die englische Fassung verwiesen. Die deutsche Prosa ist eine maschinelle
  Übersetzung der geprüften englischen Fassung und noch nicht Satz für
  Satz gegengelesen; maßgeblich ist der englische Eintrag. Hinweise auf
  Fehler sind willkommen.</p>

  <h2>Lizenz</h2>
  <p>Die Kursausgabe steht wie die englische unter CC&nbsp;BY&nbsp;4.0.
  Sie ist zu unterscheiden vom <em>Dictionary of Applied Machine
  Learning</em>, das bei Springer erscheint.</p>

  <p class="sub"><a href="./">Zur deutschen Startseite</a> &middot;
  <a href="{SITE_URL}/" hreflang="en">Zur englischen Ausgabe</a></p>"""
    desc = ("Wie die deutsche Ausgabe des Dictionary of Applied Machine "
            "Learning entsteht: Übersetzung auf der Ebene des LaTeX-Quelltexts, "
            "eine vom Autor festgelegte Terminologie nach DIN EN ISO/IEC 22989, "
            "und eine Strukturprüfung, die nur unveränderte Formeln, Verweise "
            "und Abbildungen annimmt.")
    url = f"{SITE_URL}/{GERMAN_DIR}/{GERMAN_METHOD_PAGE}"
    head = (f'<link rel="canonical" href="{url}">\n'
            f'<link rel="alternate" hreflang="en" '
            f'href="{SITE_URL}/how-it-is-made.html">\n'
            f'<meta name="description" content="{desc}">\n'
            + og_html("Wie entsteht diese Übersetzung? — Wörterbuch des "
                      "angewandten maschinellen Lernens", desc, url))
    return page_de("Wie entsteht diese Übersetzung? — Wörterbuch des "
                   "angewandten maschinellen Lernens", body, head)


def write_german_pages(build_dir, n_published=None, de_keys=()):
    """The /de/ pages that are not term pages: the method page always, and
    the holding page from deploy/site-de/ only while no German term page
    exists (build_german_site writes the real index otherwise)."""
    de = os.path.join(build_dir, GERMAN_DIR)
    os.makedirs(de, exist_ok=True)
    if not de_keys:
        if os.path.isfile(GERMAN_HOLDING_SRC):
            shutil.copyfile(GERMAN_HOLDING_SRC, os.path.join(de, "index.html"))
        else:
            print(f"WARNING: no {os.path.relpath(GERMAN_HOLDING_SRC, ROOT)}, "
                  f"the German holding page is not written", file=sys.stderr)
    with open(os.path.join(de, GERMAN_METHOD_PAGE), "w",
              encoding="utf-8") as fh:
        fh.write(german_method_page(n_published))
    publish_german_table(de)


def publish_german_table(de_dir):
    """/de/terms_de.csv: the term table the method page links (author's
    request, 2026-12-09), without the two coinage columns -- the flag and
    its reason are internal by the author's decision of 2026-11-29
    (companion issue #31); the page shows only the evidence for the
    alternatives, and so does this copy."""
    import csv as _csv
    src = os.path.join(ROOT, "assets", "terms_de.csv")
    if not os.path.isfile(src):
        print("WARNING: no assets/terms_de.csv, the German term table is "
              "not published", file=sys.stderr)
        return
    with open(src, encoding="utf-8", newline="") as fh:
        rows = list(_csv.reader(fh))
    keep = [i for i, c in enumerate(rows[0]) if c not in GERMAN_TABLE_INTERNAL]
    with open(os.path.join(de_dir, GERMAN_TABLE_PUBLIC), "w",
              encoding="utf-8", newline="") as fh:
        w = _csv.writer(fh)
        for r in rows:
            w.writerow([r[i] for i in keep if i < len(r)])


# ------------------------------------------------------- German term pages
# The German term pages are built from the translation cache, one page per
# accepted translation of a published entry, under /de/terms/<key>.html with
# the same key as the English page. Decided with the author 2026-11-26:
# build under /de/ first, keep the brand domains as redirects while the
# edition is new. What is shared with the English edition and only linked:
# the demo page and notebook, the preview figure, the symbols page, the
# cookbook. What is German: the prose, the figure captions, the glossary
# link names (from the translation for a translated key, from
# assets/terms_de.csv for a key without a page, English as the last
# resort), the page chrome, the index, search.json and the sitemap. The
# English page of a translated term carries the hreflang pair and so does
# the German one; the canonical of each is itself.
GERMAN_TRANSLATIONS = os.path.join(ROOT, "translations", "de")
GERMAN_PDF_BUILD = os.path.join(GERMAN_TRANSLATIONS, "build")
GERMAN_KEYS = set()      # set by main() before any term page is written
DE_SITE = f"{SITE_URL}/{GERMAN_DIR}"
DE_TITLE = "Wörterbuch des angewandten maschinellen Lernens"


def hreflang_links(key):
    """The hreflang pair for a term that exists in both editions, written
    into both pages (Google requires the pair to be mutual)."""
    if key not in GERMAN_KEYS:
        return ""
    return (f'<link rel="alternate" hreflang="en" '
            f'href="{SITE_URL}/terms/{key}.html">\n'
            f'<link rel="alternate" hreflang="de" '
            f'href="{DE_SITE}/terms/{key}.html">\n'
            f'<link rel="alternate" hreflang="x-default" '
            f'href="{SITE_URL}/terms/{key}.html">\n')


def _translate_entries_module():
    scripts_dir = os.path.dirname(os.path.abspath(__file__))
    if scripts_dir not in sys.path:
        sys.path.insert(0, scripts_dir)
    import translate_entries
    return translate_entries


def german_entries():
    """{key: fields} of the accepted German translations, parsed from
    translations/de/<key>.tex exactly as glossary_entries parses a chapter,
    plus "model" and "stale" (the English source moved since) from the
    cache header."""
    T = _translate_entries_module()
    english = T.english_entries()
    out = {}
    for fn in sorted(glob.glob(os.path.join(GERMAN_TRANSLATIONS, "*.tex"))):
        src = open(fn, encoding="utf-8").read()
        m = re.search(r"\\newglossaryentry\{([\w-]+)\}", src)
        if not m:
            continue
        key, body = m.group(1), src[m.end():]
        e = {"name": field(body, "name"),
             "first": field(body, "first") or field(body, "name"),
             "text": field(body, "text") or field(body, "name"),
             "plural": field(body, "plural"),
             "firstplural": field(body, "firstplural"),
             "abstract": field(body, "abstract"),
             "description": field(body, "description")}
        h = re.search(r"%% source-hash: (\w+)", src)
        mm = re.search(r"%% model: (.+)", src)
        e["model"] = mm.group(1).strip() if mm else ""
        e["stale"] = bool(h and key in english
                          and T.source_hash(english[key]) != h.group(1))
        out[key] = e
    return out


def german_link_entries(entries_en, entries_de):
    """The converter's entry table for the German pages: a translated entry
    carries its German names; a key without a translation gets its names
    from the term table; a key in neither keeps its English names, which
    is what the German PDF does too."""
    T = _translate_entries_module()
    table = T.load_term_table("de")
    out = {k: dict(v) for k, v in entries_en.items()}
    for key, row in table.items():
        if key in out:
            out[key].update(T.table_name_fields(row, "de", out[key]))
    for key, e in entries_de.items():
        out[key] = dict(out.get(key, {}), **e)
    # The term table is the ONLY permanent artefact of the German edition
    # (author's rule, 2026-12-17): everything else is derived and must be
    # reproducible from it. A cached translation stores name, first, text
    # and plural of its own, written when it was translated, and those
    # fields were overriding the table here -- so a table change reached
    # the pages only after a re-repair rewrote 153 cache files, and until
    # then the site showed the old name. That is a second authority for
    # the same fact. The table is re-applied last, so it wins, and the
    # cache's copies are inert.
    for key, row in table.items():
        if key in out:
            out[key].update(T.table_name_fields(row, "de", out[key]))
    # the converter builds a missing plural as text + "s", which is English
    # morphology: "Varianzs" on the first German pages (2026-11-26). A German
    # entry without a plural of its own takes the table's, else the singular
    # unchanged (Cluster, Modell, Daten already read as plurals in context)
    for key, e in out.items():
        if key in entries_de or key in table:
            row = table.get(key, {})
            if not e.get("plural"):
                e["plural"] = row.get("plural_de") or e.get("text") or e.get("name", key)
            # the English entry's own firstplural ("deep nets", "layers")
            # must not survive into the German table: a first-use plural
            # rendered "sind deep nets" on the ann page (2026-11-26). A
            # translated entry's firstplural (the abbreviation form from the
            # table) is kept; otherwise the German plural serves
            de_fp = (entries_de.get(key) or {}).get("firstplural", "")
            if de_fp == (entries_en.get(key) or {}).get("firstplural", ""):
                de_fp = ""          # the English value, copied through
            e["firstplural"] = de_fp or e["plural"]
    return out


def _cut_block_lenient(desc, label):
    """_cut_block, and if the introducing break is missing the block is
    cut at the label on its own line anyway: the German text is derived,
    so the FIGBREAK concern that makes _cut_block strict does not apply,
    and the translator drops the \\\\ between the two blocks now and
    then (dob, 2026-11-26: the See-also line reached the page as raw
    \\gls calls)."""
    rest, block = _cut_block(desc, label)
    if block:
        return rest, block
    m = re.search(rf"(?m)^[ \t]*{label}:\s*(.*?)\s*$", desc, re.S)
    if not m:
        return desc, ""
    return desc[:m.start()].rstrip(), m.group(1).strip().rstrip(".")


def split_syn_seealso_de(desc):
    """The German translation writes the closing blocks as "Synonyme:" and
    "Siehe auch:"; the English markers are accepted as a fallback."""
    desc, see = _cut_block_lenient(desc, "Siehe auch")
    if not see:
        desc, see = _cut_block_lenient(desc, "See also")
    desc, syn = _cut_block_lenient(desc, "Synonyme")
    if not syn:
        desc, syn = _cut_block_lenient(desc, "Synonyms")
    return desc, syn, see


SPRINGER_BOOK_URL = f"https://link.springer.com/referencework/{SPRINGER_BOOK_DOI}"


def bibbox_de(key, name_en, name_de):
    """The BibTeX a reader of the German page copies: the Springer reference
    work, never a German record (author's decision, 2026-11-29). A page is a
    machine translation of the English entry, so the citable work is that
    entry -- its own versioned Springer DOI where it is published, the
    reference work as a whole otherwise -- under the SAME key as the English
    page, so a citer of both editions gets one record. The German page and
    name travel in the note."""
    published = springer_doi(key)
    note = (f"Deutsche Fassung (maschinelle Übersetzung): {DE_SITE}/terms/{key}.html, "
            f"deutscher Name: {name_de}")
    if published:
        return (f"@incollection{{dictml_{key},\n"
                f"  author = {{{' and '.join(SCHOLAR_AUTHORS)}}},\n"
                f"  editor = {{{' and '.join(SCHOLAR_EDITORS)}}},\n"
                f"  title = {{{name_en}}},\n"
                f"  booktitle = {{{SPRINGER_BOOK}}},\n"
                f"  publisher = {{{SPRINGER_PUBLISHER}}},\n"
                f"  year = {{{SPRINGER_YEAR}}},\n"
                f"  doi = {{{published}}},\n"
                f"  isbn = {{{SPRINGER_ISBN}}},\n"
                f"  url = {{https://doi.org/{published}}},\n"
                f"  note = {{{note}}}\n}}")
    return (f"@incollection{{dictml_{key},\n"
            f"  author = {{{' and '.join(SCHOLAR_AUTHORS)}}},\n"
            f"  editor = {{{' and '.join(SCHOLAR_EDITORS)}}},\n"
            f"  title = {{{name_en}}},\n"
            f"  booktitle = {{{SPRINGER_BOOK}}},\n"
            f"  publisher = {{{SPRINGER_PUBLISHER}}},\n"
            f"  year = {{{SPRINGER_YEAR}}},\n"
            f"  doi = {{{SPRINGER_BOOK_DOI}}},\n"
            f"  isbn = {{{SPRINGER_ISBN}}},\n"
            f"  url = {{{SPRINGER_BOOK_URL}}},\n"
            f"  note = {{{note}}}\n}}")


def benennung_html(key, table_row):
    """The sources behind the German name of the entry (translate_entries.
    benennung_lines, shared with the German PDF)."""
    name, status, lines = _translate_entries_module().benennung_lines(table_row)
    if not name:
        return ""
    head = (f'<p class="benennung"><strong>Benennung:</strong> „{html.escape(name)}“'
            + (' — englischer Name beibehalten, Entscheidung des Autors' if status == "english" else "")
            + (' — Vorschlag, vom Autor noch nicht bestätigt' if status == "draft" else "") + ".")
    if lines:
        items = "".join(f"<li>{html.escape(x)}</li>" for x in lines)
        head += f' Quellen der Wahl:</p><ul class="benennung">{items}</ul>'
    else:
        head += (" Die Benennung folgt dem englischen Namen; eine deutsche Quelle, die sie"
                 " belegt, ist noch nicht eingetragen.</p>")
    return head


def term_page_html_de(key, entry, conv, entries, preview, n_en, n_de):
    name = title_name(entry, key)
    body_tex, syn, see = split_syn_seealso_de(entry["description"])
    conv.out_terms_dir = conv.terms_dir
    abstract_html = conv.convert(key, entry["abstract"]) \
        if entry["abstract"] else ""
    conv.seen = set()
    body_html = conv.convert(key, body_tex)
    has_demo = os.path.exists(os.path.join(PYDEMOS, f"{key}.py"))
    en_url = f"{SITE_URL}/terms/{key}.html"
    parts = [f'<p class="sub"><a href="{DE_SITE}/">{DE_TITLE}</a>: '
             f'deutsche Ausgabe des <em>Dictionary of Applied Machine '
             f'Learning</em>, {n_de} von {n_en} Einträgen übersetzt · '
             f'<a href="{DE_SITE}/#terms">Alle Begriffe</a> · '
             f'<a href="{en_url}" hreflang="en">Englische Fassung</a></p>',
             search_html("../", "Im Wörterbuch suchen…"),
             f"<h1>{html.escape(name)}</h1>"]
    stamp = last_updated(key)
    if stamp:
        parts.append(f'<p class="updated">Englische Quelle zuletzt geändert '
                     f'am {stamp}</p>')
    score = terms_txt_scores().get(key)
    if score is not None:
        parts.append(
            f'<p class="readiness" title="redaktionelle Reife des englischen '
            f'Eintrags, 0 bis 100: Einschätzung des Autors, erhöht durch '
            f'Durchsichten, gesenkt durch Prüfbefunde">'
            f'Reife <b>{score}/100</b></p>')
    tools = []
    if has_demo:
        tools.append(f'<a class="btn demo" href="{SITE_URL}/terms/{key}-demo.html" '
                     f'title="das Skript, das nachrechnet, was der Eintrag '
                     f'behauptet (englisch)">&#9654;&nbsp;Python-Demo</a>')
        tools.append(f'<a class="btn" href="{html.escape(colab_url(key))}" '
                     f'rel="noopener" title="dieselbe Demo als Notebook im '
                     f'Browser">In Colab öffnen</a>')
    if os.path.exists(os.path.join(conv.terms_dir, f"{key}.pdf")):
        tools.append(f'<a class="btn" href="{key}.pdf" title="dieser Eintrag '
                     f'gesetzt, deutsche Fassung">PDF</a>')
    tools.append(f'<a class="btn" href="{en_url}" hreflang="en" title="der '
                 f'geprüfte englische Eintrag, aus dem diese Seite übersetzt '
                 f'ist">Englische Fassung</a>')
    tools.append('<a class="btn" href="#cite">Zitieren</a>')
    parts.append('<div class="toolrow">' + "\n".join(tools) + "</div>")
    # the chip row follows the ENGLISH See-also block, the authority on the
    # cross-references: a translation that returns one of them as a bare
    # word ("Eigenwert" for \gls{eigenvalue}, spectraldecomp, companion
    # issue #102) would otherwise lose its chip while the list at the end
    # of the entry still names the term
    see_src = see or ""
    en_entry = (getattr(conv, "fig_entries", None) or {}).get(key)
    if en_entry:
        _b, _s, see_en = split_syn_seealso(en_entry.get("description", ""))
        see_src = see_en or see_src
    see_keys = [k for k in re.findall(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}", see_src)
                if k in conv.published and k in entries]
    if see_keys:
        chips = " ".join(
            f'<a class="chip" href="{k}.html">'
            f'{html.escape(name_text(strip_abbr(entries[k]["name"])))}</a>'
            for k in see_keys)
        parts.append(f'<p class="chips"><span class="lbl">Siehe auch</span> '
                     f"{chips}</p>")
    if abstract_html:
        parts.append(f'<div class="lead">{abstract_html}</div>')
    if preview:
        # the demo's ALT_TEXT is English and shared (the demo page is), so
        # the German page carries it too rather than the placeholder
        demo_alt = demo_alt_text(key) or (f"Abbildung der Python-Demo zum "
                                          f"Eintrag {detex_meta(name)}")
        parts.append(
            f'<figure class="demopreview"><a href="{SITE_URL}/terms/{key}-demo.html">'
            f'<img src="{SITE_URL}/terms/{vsrc(preview)}" loading="lazy" '
            f'alt="{html.escape(demo_alt, quote=True)}">'
            f'</a><figcaption>Abbildung aus der Python-Demo des Eintrags, '
            f'<code>{key}.py</code>, die nachrechnet, was der Eintrag '
            f'behauptet: <a href="{SITE_URL}/terms/{key}-demo.html">das Skript '
            f'Block für Block</a> (englisch) · '
            f'<a href="{html.escape(colab_url(key))}" rel="noopener">in Colab '
            f'öffnen</a></figcaption></figure>')
    if abstract_html:
        parts.append("<h2>Definition</h2>")
    parts.append(body_html)
    if syn:
        # the model may gloss a synonym, "Gewichtsabbau (engl.\ \emph{weight
        # decay})", and the English line never carries markup, so the two
        # commands it uses are rendered rather than escaped (ridgeregression,
        # issue #69, finding 9)
        syn_html = re.sub(r"\\emph\{([^{}]*)\}", r"<em>\1</em>", html.escape(syn))
        syn_html = re.sub(r"\\(?=[ ,.])", "", syn_html)
        parts.append(f'<p class="synsee"><strong>Synonyme:</strong> '
                     f"{syn_html}.</p>")
    if see:
        conv2 = re.sub(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}", lambda m: (
            f'<a href="{m.group(1)}.html">'
            f'{html.escape(name_text(strip_abbr(entries[m.group(1)]["name"])))}</a>'
            if m.group(1) in conv.published else
            html.escape(name_text(strip_abbr(
                entries.get(m.group(1), {"name": m.group(1)})["name"])))), see)
        # one line in the HTML: the paragraph keeps the cache's line breaks
        # otherwise, and a line-based reader took the first line for the
        # whole list ("cut short after 3 of 16", mse, issue #56)
        conv2 = re.sub(r"[ \t]*\n[ \t]*", " ", conv2)
        parts.append(f'<p class="synsee"><strong>Siehe auch:</strong> '
                     f"{conv2}.</p>")
    if conv.cited:
        refs = []
        for k in conv.cited:
            b = conv.bib[k]
            venue = f" <em>{html.escape(b['venue'])}</em>." if b["venue"] else ""
            link = ""
            if b.get("link"):
                shown = re.sub(r"^https?://", "", b["link"])
                link = (f' <a class="doi" href="{html.escape(b["link"])}"'
                        f' rel="noopener">{html.escape(shown)}</a>')
            refs.append(f"<li>{html.escape(cite_names(b['surnames']))} "
                        f"({b['year']}). {html.escape(b['title'])}.{venue}"
                        f"{link}</li>")
        parts.append("<h2>Literatur</h2>\n<ol class=\"refs\">\n"
                     + "\n".join(refs) + "\n</ol>")
    stale = (" Der englische Eintrag wurde seither geändert; diese Seite "
             "wird beim nächsten Übersetzungslauf nachgeführt."
             if entry.get("stale") else "")
    parts.append(
        f'<p class="pubversion">Maschinelle Übersetzung des geprüften '
        f'englischen Eintrags (<a href="{en_url}" hreflang="en">englische '
        f'Fassung</a>), erzeugt mit {html.escape(entry.get("model") or "einem Sprachmodell")}, '
        f'Fachbegriffe nach der Begriffstabelle der deutschen Ausgabe; '
        f'maßgeblich ist die englische Fassung.{stale} '
        f'<a href="../{GERMAN_METHOD_PAGE}">Wie entsteht diese '
        f'Übersetzung?</a></p>')
    parts.append(benennung_html(key, (_translate_entries_module().load_term_table("de")).get(key)))
    parts += ['<h2 id="cite">Diesen Eintrag zitieren</h2>',
              f'<p>Zitiert wird der englische Eintrag im Springer-Nachschlagewerk '
              f'<a href="{SPRINGER_BOOK_URL}"><em>{SPRINGER_BOOK}</em></a>; diese Seite '
              f'ist seine maschinelle Übersetzung und wird in der Notiz genannt.</p>',
              f'<pre class="cite">{html.escape(bibbox_de(key, entries[key].get("name") or key, name))}</pre>']
    # The author's wording, verbatim and last on the page (2026-12-08): the
    # note above states the facts of the run, this states the standing
    # caveat, and a reader who scrolls to the end of a German entry must
    # meet it without having to read the fine print of the note.
    parts.append(
        '<p class="mtnote">Das ist eine automatisch generierte Übersetzung '
        'des entsprechenden englischen Wörterbuch-Eintrags. Die '
        'Übersetzungsmethode wird kontinuierlich weiterentwickelt, kann aber '
        'noch immer fehlerbehaftet sein. '
        f'<a href="../{GERMAN_METHOD_PAGE}">Wie entsteht diese '
        'Übersetzung?</a></p>')
    abstract_text = re.sub(r"<[^>]+>", "", abstract_html)
    if not abstract_text.strip():
        abstract_text = one_liner(key, entries)
    desc = detex_meta(abstract_text)
    ld = {"@context": "https://schema.org", "@type": "DefinedTerm",
          "name": detex_meta(name), "url": f"{DE_SITE}/terms/{key}.html",
          "inLanguage": "de",
          "author": {"@type": "Person", "@id": ORCID, "name": AUTHOR,
                     "sameAs": [ORCID]},
          "inDefinedTermSet": {"@type": "DefinedTermSet",
                               "name": DE_TITLE, "url": f"{DE_SITE}/"}}
    if desc:
        ld["description"] = snippet(desc, 500)
    head = (f'<meta name="description" content="{html.escape(snippet(desc))}">\n'
            f'<link rel="canonical" href="{DE_SITE}/terms/{key}.html">\n'
            + hreflang_links(key)
            + og_html(f"{detex_meta(name)} — {DE_TITLE}", desc,
                      f"{DE_SITE}/terms/{key}.html", term_og_image(key))
            + f'<script type="application/ld+json">{json.dumps(ld, ensure_ascii=False)}</script>\n'
            + mathjax_head())
    title = f"{detex_meta(name)} — Definition" + (" und Python-Demo" if has_demo else "")
    return page_de(title, "\n".join(parts), head)


def index_page_de(published_de, n_en, demo_keys=()):
    demo_keys = set(demo_keys)
    def collate(name):
        t = detex_meta(name).lower()
        for a, b in (("ä", "a"), ("ö", "o"), ("ü", "u"), ("ß", "ss")):
            t = t.replace(a, b)
        return re.sub(r"[^a-z0-9]", "", t)
    items = "\n".join(
        f'    <li><a href="terms/{k}.html">{name_html(n)}</a>'
        + (f' <a class="demomark" href="{SITE_URL}/terms/{k}-demo.html" '
           f'title="Python-Demo (englisch)">py</a>' if k in demo_keys else "")
        + "</li>"
        for n, k in sorted(published_de, key=lambda p: collate(p[0])))
    body = f"""  <h1>{DE_TITLE}</h1>
  <p class="sub">Deutsche Ausgabe des <em>Dictionary of Applied Machine
  Learning</em> (Kursausgabe, CC&nbsp;BY&nbsp;4.0). {len(published_de)} der
  {n_en} veröffentlichten Einträge sind übersetzt; die übrigen folgen.
  Jeder Eintrag verweist auf die englische Fassung, die maßgeblich ist,
  und auf das Python-Skript, das nachrechnet, was der Eintrag behauptet
  (<span class="demomark-note"><code>py</code></span>).</p>
{search_html("", "Im Wörterbuch suchen…")}
  <p class="sub"><a href="{GERMAN_METHOD_PAGE}">Wie entsteht diese Übersetzung?</a> ·
  <a href="{SITE_URL}/" hreflang="en">Englische Ausgabe</a> ·
  <a href="symbols.html">Symbolverzeichnis</a> ·
  <a href="{SITE_URL}/demos.html" hreflang="en">Demos</a></p>
  <ul class="index" id="terms">
{items}
  </ul>"""
    desc = (f"{DE_TITLE}: deutsche Ausgabe des Dictionary of Applied Machine "
            f"Learning, Definitionen von Begriffen des maschinellen Lernens "
            f"mit Abbildungen, Literatur und Python-Demos.")
    head = (f'<link rel="canonical" href="{DE_SITE}/">\n'
            f'<meta name="description" content="{desc}">\n'
            f'<link rel="alternate" hreflang="en" href="{SITE_URL}/">\n'
            f'<link rel="alternate" hreflang="de" href="{DE_SITE}/">\n'
            + og_html(DE_TITLE, desc, f"{DE_SITE}/", kind="website"))
    return page_de(DE_TITLE, body, head)


def sitemap_de(de_keys):
    urls = [f"{DE_SITE}/", f"{DE_SITE}/{GERMAN_METHOD_PAGE}", f"{DE_SITE}/symbols.html"]
    urls += [f"{DE_SITE}/terms/{k}.html" for k in de_keys]
    body = "\n".join(f"  <url><loc>{html.escape(u)}</loc></url>" for u in urls)
    return ('<?xml version="1.0" encoding="UTF-8"?>\n'
            '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n'
            + body + "\n</urlset>\n")


def symbols_page_de(conv, link_entries, entries_en):
    """/de/symbols.html: the List of Symbols with the German rows from
    translations/de/symbols.json (translate_symbols.py), the English row
    where no German one is cached yet, the section titles from
    translate_symbols.SECTION_TITLES. Links go to the German term pages;
    the symbol column is the book's TeX, untranslated."""
    import translate_symbols as TS
    cache = TS.load_cache("de")
    titles = TS.SECTION_TITLES["de"]
    sections = symbol_sections()
    conv.out_terms_dir = conv.terms_dir
    cited, nrows, ngerman = [], 0, 0
    parts = [f'<p class="sub"><a href="{DE_SITE}/">{DE_TITLE}</a> · '
             f'<a href="{SITE_URL}/symbols.html" hreflang="en">Englische Fassung</a></p>',
             "<h1>Symbolverzeichnis</h1>",
             f'<p class="updated">Erzeugt am {time.strftime("%Y-%m-%d")} aus dem aktuellen '
             f'Symbolverzeichnis des Buchs</p>',
             '<p class="sub">Die Notation aller Einträge, in den Abschnitten des '
             'Symbolverzeichnisses des Buchs. Jeder Querverweis führt zu dem Eintrag, '
             'der den Begriff definiert. Eine Zeile ohne deutsche Fassung zeigt die '
             'englische.</p>',
             '<p class="sub">' + " · ".join(f'<a href="#{anchor(t)}">{html.escape(titles.get(t, t))}</a>'
                                            for t, _ in sections) + "</p>"]
    for title, rows in sections:
        parts.append(f'<h2 id="{anchor(title)}">{html.escape(titles.get(title, title))}</h2>')
        for sym, desc in rows:
            c = cache.get(TS.row_id(sym, desc))
            german = bool(c)
            text = c["description"] if c else desc
            desc_tex, _syn, see = (split_syn_seealso_de(text) if german else split_syn_seealso(text))
            try:
                desc_html = conv.convert("symbols", desc_tex)
                cited += [k for k in conv.cited if k not in cited]
                desc_html = re.sub(r'href="([\w-]+)\.html"', r'href="terms/\1.html"', desc_html)
            except Exception as exc:
                desc_html = f"<p><code>{html.escape(desc_tex)}</code></p>"
            if see:
                see_html = re.sub(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}", lambda m: (
                    f'<a href="terms/{m.group(1)}.html">'
                    f'{html.escape(name_text(strip_abbr(link_entries[m.group(1)]["name"])))}</a>'
                    if m.group(1) in conv.published else html.escape(name_text(strip_abbr(
                        link_entries.get(m.group(1), {"name": m.group(1)})["name"])))), see)
                desc_html += f'<p class="synsee"><strong>Siehe auch:</strong> {see_html}.</p>'
            if not german:
                desc_html += '<p class="synsee"><em>(englische Fassung; deutsche folgt)</em></p>'
            parts.append(f'<div class="symrow"><div class="sym">'
                         f"\\({html.escape(mathjax_fix(sym), quote=False)}\\)</div>"
                         f'<div class="symdesc">{desc_html}</div></div>')
            nrows += 1; ngerman += german
    if cited:
        refs = []
        for k in cited:
            b = conv.bib.get(k)
            if not b:
                continue
            venue = f" <em>{html.escape(b['venue'])}</em>." if b["venue"] else ""
            link = (f' <a class="doi" href="{html.escape(b["link"])}" rel="noopener">'
                    f'{html.escape(re.sub(r"^https?://", "", b["link"]))}</a>') if b.get("link") else ""
            refs.append(f"<li>{html.escape(cite_names(b['surnames']))} ({b['year']}). "
                        f"{html.escape(b['title'])}.{venue}{link}</li>")
        parts.append("<h2>Literatur</h2>\n<ol class=\"refs\">\n" + "\n".join(refs) + "\n</ol>")
    parts.append('<p class="sub"><a href="./">Zur deutschen Startseite</a></p>')
    print(f"German symbols page: {ngerman} of {nrows} rows in German")
    desc = "Symbolverzeichnis des Wörterbuchs des angewandten maschinellen Lernens: die Notation aller Einträge, mit Querverweisen auf die definierenden Begriffe."
    head = (f'<link rel="canonical" href="{DE_SITE}/symbols.html">\n'
            f'<meta name="description" content="{desc}">\n'
            f'<link rel="alternate" hreflang="en" href="{SITE_URL}/symbols.html">\n'
            f'<link rel="alternate" hreflang="de" href="{DE_SITE}/symbols.html">\n'
            + og_html("Symbolverzeichnis — " + DE_TITLE, desc, f"{DE_SITE}/symbols.html")
            + mathjax_head())
    return page_de("Symbolverzeichnis — " + DE_TITLE, "\n".join(parts), head)


def build_german_site(build_dir, entries_en, bib, buildable, demo_keys=()):
    """Write /de/: one term page per accepted translation of a published
    entry, the German PDF beside it where translate_entries --compile left
    one, the index, search.json, the sitemap and the method page. Returns
    the keys that got a page."""
    entries_de = german_entries()
    de_keys = [k for k in buildable if k in entries_de]
    de_dir = os.path.join(build_dir, GERMAN_DIR)
    terms_de = os.path.join(de_dir, "terms")
    os.makedirs(terms_de, exist_ok=True)
    link_entries = german_link_entries(entries_en, entries_de)
    conv = Converter(link_entries, bib, set(de_keys))
    conv.terms_dir = terms_de
    conv.float_names = {"figure": "Abbildung", "table": "Tabelle",
                        "algorithm": "Algorithmus"}
    conv.alt_of = "aus dem Eintrag"
    conv.locale = "de"

    def english_float(key, kind, num):
        """The num-th `kind` float of the ENGLISH entry, raw source.

        Used only when the translation's own figure fails to compile.
        """
        e = entries_en.get(key)
        if not e:
            return None
        pat = re.compile(r"\\begin\{" + kind + r"\}.*?\\end\{" + kind + r"\}",
                         re.S)
        found = pat.findall(e.get("description") or "")
        return found[num - 1] if 0 < num <= len(found) else None

    conv.fig_fallback = english_float
    conv.fig_entries = entries_en        # the English table: See-also chips read it
    conv.fig_names = link_entries        # the names a German FIGURE prints
    ok, failed = [], []
    for key in de_keys:
        pdf = os.path.join(GERMAN_PDF_BUILD, f"{key}.pdf")
        if os.path.exists(pdf):
            shutil.copy2(pdf, os.path.join(terms_de, f"{key}.pdf"))
        preview = (f"{key}-demo.png" if os.path.exists(
            os.path.join(build_dir, "terms", f"{key}-demo.png")) else None)
        if preview:
            remember_version(preview, os.path.join(build_dir, "terms", preview))
        try:
            out = term_page_html_de(key, entries_de[key], conv, link_entries,
                                    preview, len(buildable), len(de_keys))
        except Exception as exc:
            failed.append(f"{key} ({exc})")
            continue
        with open(os.path.join(terms_de, f"{key}.html"), "w",
                  encoding="utf-8") as fh:
            fh.write(out)
        ok.append(key)
    published_de = [(entries_de[k]["name"], k) for k in ok]
    with open(os.path.join(de_dir, "index.html"), "w", encoding="utf-8") as fh:
        fh.write(index_page_de(published_de, len(buildable), demo_keys))
    search = [{"k": k, "n": name_text(strip_abbr(entries_de[k]["name"])),
               "h": one_liner(k, link_entries)} for k in ok]
    with open(os.path.join(de_dir, "search.json"), "w", encoding="utf-8") as fh:
        json.dump(search, fh, ensure_ascii=False, separators=(",", ":"))
    with open(os.path.join(de_dir, "symbols.html"), "w", encoding="utf-8") as fh:
        fh.write(symbols_page_de(conv, link_entries, entries_en))
    with open(os.path.join(de_dir, "sitemap.xml"), "w", encoding="utf-8") as fh:
        fh.write(sitemap_de(ok))
    write_german_pages(build_dir, len(buildable), ok)
    stale = sum(1 for k in ok if entries_de[k].get("stale"))
    print(f"German pages: {len(ok)} of {len(buildable)} published terms "
          f"under /{GERMAN_DIR}/ ({stale} from a translation older than the "
          f"English source)" + (f"; FAILED: {', '.join(failed)}" if failed else ""))
    return ok


def symbol_sections():
    """[(section_title, [(symbol_tex, desc_tex)])] parsed from
    ListSymbols_English.tex. A section is a \\subsection* heading and its
    align block; a row is  &SYMBOL &\\quad &\\parbox{..}{DESCRIPTION}  and
    rows are separated by \\hline. The parbox body is read by balanced-brace
    scan, so nested groups in a description survive."""
    src = open(SYMBOLS_TEX, encoding="utf-8").read()
    src = re.sub(r"(?m)^[ \t]*%.*\n", "", src)
    src = re.sub(r"(?<!\\)%.*", "", src)
    sections = []
    for sec in re.finditer(
            r"\\subsection\*\{([^}]*)\}(.*?)\\end\{align\}", src, re.S):
        title, block = sec.group(1).strip(), sec.group(2)
        if "\\begin{align}" not in block:
            continue
        block = block.split("\\begin{align}", 1)[1]
        rows = []
        for chunk in re.split(r"\\hline", block):
            m = re.search(r"&\s*(.*?)\s*&\s*\\quad\s*&\s*"
                          r"\\parbox\s*\{[^{}]*\}\s*\{", chunk, re.S)
            if not m:
                continue
            depth, i = 1, m.end()
            while i < len(chunk) and depth:
                depth += {"{": 1, "}": -1}.get(chunk[i], 0)
                i += 1
            rows.append((m.group(1).strip(), chunk[m.end():i - 1].strip()))
        if rows:
            sections.append((title, rows))
    return sections


def symbols_page(conv, entries):
    """The List of Symbols as one page: the book's sections, one grid row
    per symbol. Descriptions run through the same LaTeX->HTML converter as
    the entries, so \\gls references become links into the published term
    pages (rewritten with the terms/ prefix — this page lives at the site
    root) and citations are collected into one reference list."""
    sections = symbol_sections()
    conv.out_terms_dir = os.path.dirname(conv.terms_dir)
    cited, failed, nrows = [], [], 0
    parts = [f'<p class="sub"><a href="{SITE_URL}/">Dictionary of Applied '
             f"Machine Learning</a></p>",
             "<h1>List of symbols</h1>"]
    parts.append(f'<p class="updated">Generated on '
                 f'{time.strftime("%Y-%m-%d")} from the current List of '
                 f'Symbols</p>')
    parts += ['<p class="sub">The notation used throughout the entries, in '
             "the sections of the book's own List of Symbols. Each "
             "cross-reference links the term that defines the concept.</p>",
             '<p class="sub">'
             + " · ".join(f'<a href="#{anchor(t)}">{html.escape(t)}</a>'
                          for t, _ in sections) + "</p>"]
    for title, rows in sections:
        parts.append(f'<h2 id="{anchor(title)}">{html.escape(title)}</h2>')
        for sym, desc in rows:
            desc_tex, _syn, see = split_syn_seealso(desc)
            try:
                desc_html = conv.convert("symbols", desc_tex)
                cited += [k for k in conv.cited if k not in cited]
                desc_html = re.sub(r'href="([\w-]+)\.html"',
                                   r'href="terms/\1.html"', desc_html)
            except Exception as exc:
                failed.append(f"{sym[:40]} ({exc})")
                desc_html = f"<p><code>{html.escape(desc_tex)}</code></p>"
            if see:
                see_html = re.sub(
                    r"\\[Gg]ls(?:pl)?\{([\w-]+)\}", lambda m: (
                        f'<a href="terms/{m.group(1)}.html">'
                        f'{html.escape(name_text(strip_abbr(entries[m.group(1)]["name"])))}</a>'
                        if m.group(1) in conv.published else html.escape(
                            name_text(strip_abbr(entries.get(
                                m.group(1), {"name": m.group(1)})["name"])))),
                    see)
                desc_html += (f'<p class="synsee"><strong>See also:</strong> '
                              f"{see_html}.</p>")
            parts.append(f'<div class="symrow"><div class="sym">'
                         f"\\({html.escape(mathjax_fix(sym), quote=False)}\\)</div>"
                         f'<div class="symdesc">{desc_html}</div></div>')
            nrows += 1
    if cited:
        refs = []
        for k in cited:
            b = conv.bib.get(k)
            if not b:
                continue
            venue = f" <em>{html.escape(b['venue'])}</em>." if b["venue"] \
                else ""
            link = ""
            if b.get("link"):
                shown = re.sub(r"^https?://", "", b["link"])
                link = (f' <a class="doi" href="{html.escape(b["link"])}"'
                        f' rel="noopener">{html.escape(shown)}</a>')
            refs.append(f"<li>{html.escape(cite_names(b['surnames']))} "
                        f"({b['year']}). {html.escape(b['title'])}.{venue}"
                        f"{link}</li>")
        parts.append("<h2>References</h2>\n<ol class=\"refs\">\n"
                     + "\n".join(refs) + "\n</ol>")
    parts.append('<p class="sub"><a href="./">Back to the index</a></p>')
    if failed:
        print(f"WARNING: {len(failed)} symbol row(s) shown as raw LaTeX:",
              file=sys.stderr)
        for line in failed:
            print(f"  {line}", file=sys.stderr)
    print(f"symbols page: {nrows} row(s) in {len(sections)} section(s)")
    head = (f'<link rel="canonical" href="{SITE_URL}/symbols.html">\n'
            f'<meta name="description" content="List of symbols of the '
            f'Dictionary of Applied Machine Learning: the notation used '
            f'throughout the entries, each symbol linked to the terms that '
            f'define it.">\n' + mathjax_head())
    return page("List of symbols — Dictionary of Applied ML",
                "\n".join(parts), head)


# Who does what, with the biographies and portraits the Aalto Machine
# Learning Research Group publishes on ml4bigdata.github.io (mirrored here
# at the author's request, 2026-09-19). Emails are left to the group site.
PEOPLE_GROUP_URL = "https://ml4bigdata.github.io/"
PEOPLE = [
    {"name": "Alexander Jung",
     "role": "Author and editor",
     "photo": "people_jung.jpg",
     "profile": "https://ml4bigdata.github.io/alex_jung/",
     "does": ("Writes the entries: the definitions, the figures, the Python "
              "demos, and the revisions that follow each review pass."),
     "bio": ("Tenured Associate Professor in Machine Learning at the "
             "Department of Computer Science, Aalto University, and head of "
             "the Aalto Machine Learning Research Group. He obtained his "
             "Ph.D. (with <em>sub auspiciis</em>) in electrical engineering "
             "from the Technical University of Vienna in 2012, held "
             "postdoctoral positions at ETH Zurich and TU Vienna, and joined "
             "Aalto University in 2015. His research focuses on trustworthy "
             "federated learning, explainable AI, and scalable machine "
             "learning systems. He is the author of the textbooks "
             "<a href=\"https://mlbook.aalto.fi\">Machine Learning: The "
             "Basics</a> (Springer, 2022) and <a "
             "href=\"https://flbook.aalto.fi\">Federated Learning: From "
             "Theory to Practice</a> (Springer, 2026)."),
     "links": [("ORCID", ORCID),
               ("Group profile", "https://ml4bigdata.github.io/alex_jung/"),
               ("GitHub", "https://github.com/alexjungaalto"),
               ("LinkedIn", "https://www.linkedin.com/in/aljung"),
               ("YouTube", "https://www.youtube.com/@alexjung111")]},
    {"name": "Konstantina Olioumtsevits",
     "role": "Editor",
     "photo": "people_olioumtsevits.jpg",
     "profile": "https://ml4bigdata.github.io/konstantina_olioumtsevits/",
     "does": ("Reviews the entries, sentence by sentence, across the whole "
              "dictionary. Many of the revisions recorded in the project "
              "history answer comments from this review."),
     "bio": ("Postdoctoral researcher in the Aalto Machine Learning Research "
             "Group, with a background in linguistics. She completed her "
             "Ph.D. at the Aristotle University of Thessaloniki, Greece, "
             "specializing in second language learning and teaching in "
             "populations with a migrant and refugee background. At Aalto "
             "she develops and translates the dictionary as a specialized "
             "reference, learning, and teaching resource, with the aim of "
             "making machine learning accessible and understandable."),
     "links": [("ORCID", "https://orcid.org/0000-0003-2697-8659"),
               ("Group profile",
                "https://ml4bigdata.github.io/konstantina_olioumtsevits/"),
               ("GitHub", "https://github.com/konol20"),
               ("LinkedIn",
                "https://www.linkedin.com/in/konstantina-olioumtsevits-phd-73b4001b6/")]},
    {"name": "Ekkehard Schnoor",
     "role": "Editor",
     "photo": "people_schnoor.jpg",
     "profile": "https://ml4bigdata.github.io/ekkehard_schnoor/",
     "does": ("Reviews selected entries, contributing review passes "
              "alongside the continuous review."),
     "bio": ("Postdoctoral researcher in the Aalto Machine Learning Research "
             "Group. He obtained his Ph.D. in mathematics from RWTH Aachen "
             "University under the supervision of Holger Rauhut, with a "
             "dissertation in statistical learning theory at the "
             "intersection of compressive sensing and deep learning, and "
             "was a member of the Explainable AI group at Fraunhofer HHI "
             "before joining Aalto. His research combines generalization "
             "and explainability in machine learning, from Rademacher "
             "complexity and random matrix theory to concept activation "
             "vectors and sparse autoencoders for large language models, "
             "using tools from high-dimensional probability."),
     "links": [("ORCID", "https://orcid.org/0000-0001-8252-1499"),
               ("Group profile",
                "https://ml4bigdata.github.io/ekkehard_schnoor/"),
               ("Google Scholar",
                "https://scholar.google.de/citations?user=s1qhNzIAAAAJ&hl=de"),
               ("GitHub", "https://github.com/ekki25"),
               ("LinkedIn", "https://www.linkedin.com/in/ekkehard-schnoor/")]},
]


def people_photo_files():
    """Portrait files that exist in assets/, in page order."""
    return [p["photo"] for p in PEOPLE
            if os.path.exists(os.path.join(ASSETS_DIR, p["photo"]))]


def people_page():
    """Who does what: role in the dictionary, the biography and portrait
    from the group site, and the person's public profiles."""
    cards = []
    for p in PEOPLE:
        photo = ""
        if os.path.exists(os.path.join(ASSETS_DIR, p["photo"])):
            photo = (f'    <img class="portrait" src="assets/{p["photo"]}" '
                     f'alt="{html.escape(p["name"])}" width="180" '
                     f'loading="lazy">\n')
        links = " &middot; ".join(
            f'<a href="{html.escape(u)}">{html.escape(t)}</a>'
            for t, u in p["links"])
        cards.append(
            f'  <section class="person">\n{photo}'
            f'    <div class="persontext">\n'
            f'      <h2>{html.escape(p["name"])}</h2>\n'
            f'      <p class="sub">{html.escape(p["role"])}</p>\n'
            f'      <p><strong>In the dictionary.</strong> {p["does"]}</p>\n'
            f'      <p>{p["bio"]}</p>\n'
            f'      <p class="plinks">{links}</p>\n'
            f'    </div>\n'
            f'  </section>')
    body = ("  <h1>People</h1>\n"
            "  <p class=\"sub\">Who writes and reviews the entries.</p>\n"
            f"  <p>The dictionary is written and edited in the <a "
            f"href=\"{PEOPLE_GROUP_URL}\">Aalto Machine Learning Research "
            f"Group</a> at Aalto University, Finland. Biographies and "
            f"portraits are those of the group's pages.</p>\n"
            + "\n".join(cards) + "\n"
            "  <p>How a review comment becomes a revision &mdash; and which "
            "automated checks run over every entry &mdash; is described in\n"
            "  <a href=\"how-it-is-made.html\">how this book is built</a>.</p>\n"
            "\n  <p class=\"sub\"><a href=\"./\">Back to the index</a></p>")
    desc = ("Who writes and reviews the Dictionary of Applied Machine "
            "Learning: Alexander Jung (author and editor), Konstantina "
            "Olioumtsevits and Ekkehard Schnoor (editors), Aalto University.")
    head = (f'<link rel="canonical" href="{SITE_URL}/people.html">\n'
            f'<meta name="description" content="{desc}">\n'
            + og_html("People — Dictionary of Applied ML", desc,
                      f"{SITE_URL}/people.html"))
    return page("People — Dictionary of Applied ML", body, head)


# ---------------------------------------------------------------- linters
# linters.html lists every checker of scripts/, generated at build time from
# scripts/LINTERS.txt (the manifest and the per-checker blocks, which are
# the authoritative documentation) and from the scripts themselves (their
# docstring, their flags, whether they call the LLM gateway). Nothing on the
# page is typed twice: a checker added to scripts/ with its LINTERS.txt row
# appears on the next build, and one removed disappears.
LINTERS_TXT = os.path.join(ROOT, "scripts", "LINTERS.txt")
_LINT_SKIP_SECTIONS = ("SIBLING SUITE",)     # internal paths, not for the site
_CODE_STOP = {"LLM", "PDF", "CSV", "HTML", "TEX", "URL", "API", "ERM", "RKHS",
              "RERM", "SVM", "GD", "SGD", "ADMM", "MDP", "RV", "ML", "XAI",
              "CAV", "GP", "AI", "NOT", "ONE", "ANY", "THE", "AND", "FOR",
              "WILL", "ONLY", "FIX", "TODO", "MSE", "EVD", "SVD", "PCA",
              "NLP", "CNN", "ANN", "LIME", "SHAP", "TCAV", "UDHR", "CLAUDE",
              "README", "LINTERS", "MANIFEST", "MAP", "CHECKS", "STYLE",
              "RULES", "PROSE", "TEXT", "GATE", "SOURCE", "PASS", "DB",
              "IP", "JSON", "NIPS", "ICML", "MIT", "FL", "RL", "ID", "CC",
              "BY", "DOI", "PMLR", "ABBR", "GDPR", "US", "BE", "AE", "OK",
              "AST", "LSP", "CTAN", "OK"}


def _lint_sections(lines):
    """[(title, first_line_index, end_index)] for every 'TITLE' line that is
    underlined by a line of dashes; the text before the first one is the
    file's own introduction."""
    heads = [i - 1 for i in range(1, len(lines))
             if re.fullmatch(r"-{3,}", lines[i]) and lines[i - 1].strip()
             and not lines[i - 1][0].isspace()]
    out = []
    for n, h in enumerate(heads):
        end = heads[n + 1] if n + 1 < len(heads) else len(lines)
        out.append((lines[h].strip(), h + 2, end))
    return out


def _lint_blocks(lines):
    """[(checker_name, text)] for the 'check_x.py  description' blocks of
    one section; continuation lines are the indented ones."""
    blocks, cur = [], None
    for l in lines:
        m = re.match(r"^(check_[a-z_]+)\.py\s*(.*)$", l)
        if m:
            cur = [m.group(1), [m.group(2).strip()]]
            blocks.append(cur)
        elif cur is not None and (l.startswith(" ") or not l.strip()):
            cur[1].append(l.strip())
        else:
            cur = None
    out = []
    for name, ls in blocks:
        paras, buf = [], []
        for t in ls:
            if t:
                buf.append(t)
            elif buf:
                paras.append(" ".join(buf)); buf = []
        if buf:
            paras.append(" ".join(buf))
        # a sentence naming a private checkout (~/...) stays off the site
        paras = [re.sub(r"[^.]*~/[^.]*\.\s*", "", q).strip() for q in paras]
        out.append((name, [q for q in paras if q]))
    return out


def _lint_manifest(lines):
    """The RULE -> CHECKER MANIFEST as [(group, rule, screen)]: a rule row is
    'rule ....... screen', a deeper-indented line without dots continues the
    screen, an indented all-caps line opens a group."""
    rows, group, intro = [], "", []
    for l in lines:
        m = re.match(r"^(\s+)(.+?) \.{2,} ?(.*)$", l)
        if m:
            rows.append([group, m.group(2).strip(), m.group(3).strip()])
        elif re.fullmatch(r"\s{2,}[A-Z][A-Z /&-]+", l):
            group = l.strip()
        elif rows and l.startswith(" " * 20) and l.strip():
            rows[-1][2] += " " + l.strip()
        elif not rows and l.strip():
            intro.append(l.strip())
    return " ".join(intro), rows


def _lint_script_meta():
    """{name: {doc, flags, llm}} read from scripts/check_*.py: the first
    paragraph of the module docstring, the argparse flags, and whether the
    script can call the LLM gateway."""
    import ast
    import glob
    meta = {}
    for f in sorted(glob.glob(os.path.join(ROOT, "scripts", "check_*.py"))):
        src = open(f, encoding="utf-8").read()
        try:
            tree = ast.parse(src)
        except SyntaxError:
            continue
        doc = (ast.get_docstring(tree) or "").strip()
        first = doc.split("\n\n")[0].replace("\n", " ")
        first = re.sub(r"^check_[a-z_]+\.py\s*[—–-]+\s*", "", first)
        flags = sorted({str(a.value) for n in ast.walk(tree)
                        if isinstance(n, ast.Call)
                        and getattr(n.func, "attr", "") == "add_argument"
                        for a in n.args if isinstance(a, ast.Constant)
                        and str(a.value).startswith("--")})
        llm = bool(re.search(r"\bllm_call\b|from llm_client|import llm_client",
                             src))
        # finding codes are the ALL-CAPS string literals the script prints
        lits = {str(n.value) for n in ast.walk(tree)
                if isinstance(n, ast.Constant) and isinstance(n.value, str)
                and re.fullmatch(r"[A-Z][A-Z_]{2,}", n.value)}
        meta[os.path.basename(f)[:-3]] = {"doc": first, "flags": flags,
                                          "llm": llm, "codes": lits}
    return meta


def _lint_kinds(meta):
    """{name: 'deterministic' | 'hybrid' | 'LLM'} — hybrid = calls the
    gateway but also runs book-wide without a key, which run_linters knows
    from its job list."""
    kinds = {n: ("hybrid" if m["llm"] else "deterministic")
             for n, m in meta.items()}
    try:
        sys.path.insert(0, os.path.join(ROOT, "scripts"))
        import argparse as _ap
        import run_linters
        ns = _ap.Namespace(key=None, pdf=True, no_llm=False, llm=True,
                           bib=True)
        for name, cmd, why in run_linters.build_jobs(ns):
            if name in kinds and cmd is None and why and "per-entry" in why:
                kinds[name] = "LLM"
    except Exception as exc:                                # noqa: BLE001
        print(f"WARNING: linters page: run_linters job list unavailable "
              f"({exc}); LLM-only checkers shown as hybrid", file=sys.stderr)
    return kinds


def _lint_html(text, names):
    """Escape a LINTERS.txt paragraph; checker names become anchors, finding
    codes and flags <code>."""
    t = html.escape(text)
    t = re.sub(r"\b(check_[a-z_]+)(?:\.py)?\b",
               lambda m: (f'<a href="#{m.group(1)}">{m.group(1)}</a>'
                          if m.group(1) in names else m.group(1)), t)
    t = re.sub(r"(?<![\w-])(--[a-z][a-z-]*)", r"<code>\1</code>", t)
    return t


def _lint_codes(paras, literals):
    """Finding codes named in the manifest block AND printed by the script
    (a string literal there), so an emphasized word in capitals is not
    mistaken for a code."""
    seen, out = set(), []
    for tok in re.findall(r"\b[A-Z][A-Z_]{3,}\b", " ".join(paras)):
        if tok in literals and tok not in _CODE_STOP and tok not in seen:
            seen.add(tok); out.append(tok)
    return out


def linters_data():
    """Everything linters_page() renders, from LINTERS.txt + the scripts."""
    lines = open(LINTERS_TXT, encoding="utf-8").read().split("\n")
    secs = _lint_sections(lines)
    intro = [l.strip() for l in lines[2:secs[0][1] - 2]]
    intro_paras, buf = [], []
    for t in intro:
        if t:
            buf.append(t)
        elif buf:
            intro_paras.append(" ".join(buf)); buf = []
    if buf:
        intro_paras.append(" ".join(buf))
    meta = _lint_script_meta()
    kinds = _lint_kinds(meta)
    manifest_intro, manifest = "", []
    groups, verbatim = [], []
    for title, a, b in secs:
        body = lines[a:b]
        if title.startswith("RULE"):
            manifest_intro, manifest = _lint_manifest(body)
        elif any(title.startswith(x) for x in _LINT_SKIP_SECTIONS):
            continue
        else:
            blocks = _lint_blocks(body)
            # text before the first checker block (the sweep commands sit
            # above a stray check_spelling row) stays a verbatim section
            pre = []
            for l in body:
                if re.match(r"^check_[a-z_]+\.py", l):
                    break
                pre.append(l)
            if "".join(pre).strip():
                # paragraphs naming a private checkout (~/...) stay off the site
                paras = re.split(r"\n\s*\n", "\n".join(pre).strip("\n"))
                paras = [q for q in paras if "~/" not in q]
                verbatim.append((title, "\n\n".join(paras)))
            if blocks:
                gtitle = title if "CHECKS" in title else "OTHER CHECKS"
                for g in groups:
                    if g[0] == gtitle:
                        g[1].extend(blocks); break
                else:
                    groups.append((gtitle, list(blocks)))
    documented = {n for _, bl in groups for n, _ in bl}
    undocumented = sorted(set(meta) - documented)
    return {"intro": intro_paras, "manifest_intro": manifest_intro,
            "manifest": manifest, "groups": groups, "verbatim": verbatim,
            "meta": meta, "kinds": kinds, "undocumented": undocumented}


def linters_page(data=None):
    d = data or linters_data()
    meta, kinds = d["meta"], d["kinds"]
    names = set(meta)
    n = len(meta)
    counts = {k: sum(1 for v in kinds.values() if v == k)
              for k in ("deterministic", "hybrid", "LLM")}
    parts = [f"  <h1>The linters</h1>",
             f"  <p class=\"sub\">The {n} checkers that screen every entry: "
             f"{counts['deterministic']} deterministic, {counts['hybrid']} "
             f"hybrid (a deterministic gate book-wide plus a language-model "
             f"pass per entry), {counts['LLM']} language-model reviews per "
             f"entry. This page is generated from the manifest "
             f"<code>scripts/LINTERS.txt</code> and from the scripts "
             f"themselves at every build.</p>"]
    for t in d["intro"]:
        parts.append(f"  <p>{_lint_html(t, names)}</p>")
    # how they run
    for title, text in d["verbatim"]:
        if title.startswith(("RUNNING", "TYPICAL", "THE DASHBOARD")):
            parts.append(f"  <h2>{html.escape(title.title())}</h2>")
            parts.append(f'  <pre class="code">{html.escape(text)}</pre>')
    # rules -> screens
    if d["manifest"]:
        parts.append("  <h2>Every rule and its screen</h2>")
        parts.append(f"  <p>{_lint_html(d['manifest_intro'], names)}</p>")
        parts.append('  <div class="lintrules">')
        group = None
        for g, rule, screen in d["manifest"]:
            if g != group:
                group = g
                parts.append(f'    <div class="lintgroup">{html.escape(g.title())}</div>')
            parts.append(f'    <div class="lintrow"><div class="lintrule">'
                         f'{html.escape(rule)}</div><div class="lintscreen">'
                         f'{_lint_html(screen, names)}</div></div>')
        parts.append("  </div>")
    # the checkers
    parts.append("  <h2>The checkers</h2>")
    parts.append("  <p>Grouped as the manifest groups them. Each checker is "
                 "listed with what it flags (from its own docstring), its "
                 "kind, its command-line flags, the finding codes it "
                 "prints, and the documentation of the manifest. Findings "
                 "are advisory unless the text says otherwise: they name "
                 "candidates, and the decision stays with the author.</p>")
    toc = []
    for title, blocks in d["groups"]:
        toc.append(f'<a href="#sec-{re.sub(r"[^a-z]+", "-", title.lower())}">'
                   f'{html.escape(title.split("(")[0].strip().title())}</a> '
                   f'({len(blocks)})')
    parts.append('  <p class="sub">' + " &middot; ".join(toc) + "</p>")
    for title, blocks in d["groups"]:
        sid = re.sub(r"[^a-z]+", "-", title.lower())
        parts.append(f'  <h3 id="sec-{sid}" class="lintsec">{html.escape(title)}</h3>')
        for name, paras in blocks:
            m = meta.get(name, {"doc": "", "flags": [], "llm": False})
            kind = kinds.get(name, "deterministic")
            codes = _lint_codes(paras, m.get("codes", set()))
            parts.append(f'  <section class="linter" id="{name}">')
            parts.append(f'    <h4><code>{name}</code> '
                         f'<span class="kind {kind.lower()}">{kind}</span></h4>')
            if m["doc"]:
                parts.append(f'    <p class="lintdoc">{html.escape(m["doc"])}</p>')
            facts = []
            if m["flags"]:
                facts.append("flags: " + " ".join(f"<code>{html.escape(f)}</code>"
                                                  for f in m["flags"]))
            if codes:
                facts.append("codes: " + " ".join(f"<code>{c}</code>" for c in codes))
            if facts:
                parts.append('    <p class="lintfacts">' + " &middot; ".join(facts) + "</p>")
            for t in paras:
                parts.append(f"    <p>{_lint_html(t, names)}</p>")
            parts.append("  </section>")
    for title, text in d["verbatim"]:
        if title.startswith("BERTSEKAS"):
            parts.append("  <h2>The Bertsekas map</h2>")
            parts.append(f'  <pre class="code">{html.escape(text)}</pre>')
    if d["undocumented"]:
        parts.append("  <p class=\"sub\">In scripts/ but without a manifest row: "
                     + ", ".join(f"<code>{x}</code>" for x in d["undocumented"])
                     + ".</p>")
    parts.append('  <p class="sub"><a href="how-it-is-made.html">How this book '
                 'is built</a> &middot; <a href="./">Back to the index</a></p>')
    body = "\n".join(parts)
    desc = (f"The {n} automated checkers of the Dictionary of Applied Machine "
            f"Learning, with every house rule mapped to the screen that "
            f"enforces it, generated from the project's linter manifest.")
    head = (f'<link rel="canonical" href="{SITE_URL}/linters.html">\n'
            f'<meta name="description" content="{desc}">\n'
            + og_html("The linters — Dictionary of Applied ML", desc,
                      f"{SITE_URL}/linters.html"))
    return page("The linters — Dictionary of Applied ML", body, head)


# ------------------------------------------------------- Seminar-Baukasten
# alexjung.at/baukasten/ lets a prospective seminar host tick the terms that
# matter to their organization; the ticks become a mail with the topic list.
# Every checkbox is a term published here, deep-linked to its page, so the
# page has to follow this site: a term whose page does not exist would be a
# link into a 404, and a term published after the page was hand-written would
# never appear on it. The two things the dictionary cannot know — which
# audience a term serves and what the German heading says — are curated in
# assets/baukasten.json; the labels, links and the published set come from
# here. The page's prose, styling and mail-composing script are the site's
# own and are not touched: only the block between the two markers is written.
# NOTE: the page's script also holds a TERMS_DE map (German display names for
# its DE/EN toggle), keyed by the exact labels written here. Renaming a term
# or a section here therefore needs the matching key renamed in the page's
# TERMS_DE / section maps; a label without an entry silently falls back to
# its English name, so nothing breaks — it just stops being translated.
BAUKASTEN_JSON = os.path.join(ROOT, "assets", "baukasten.json")
BAUKASTEN_SITE = os.path.expanduser("~/alexjungat")   # checkout of MachineLearningForAll/alexjung.at
BAUKASTEN_PAGE = os.path.join("baukasten", "index.html")
BAUKASTEN_BEGIN = ("<!-- BEGIN generated by dictionaryappliedml/scripts/"
                   "export_term_site.py — curation in assets/baukasten.json,"
                   " edits here are overwritten -->")
BAUKASTEN_END = "<!-- END generated -->"


def baukasten_label(entry, key):
    """The term as the configurator names it: the full term, and its
    abbreviation when the abbreviation is one — "large language model (LLM)".
    A short form that still reads as words ("interpretable ML" for
    interpretable machine learning) adds nothing for this audience and is
    dropped, leaving the full term."""
    name = detex_meta(entry.get("name") or key)
    full = strip_abbr(name) or name
    abbr = detex_meta((entry.get("text") or "").strip())
    if abbr and abbr != full and abbr == abbr.upper() and abbr.isascii():
        return f"{full} ({abbr})"
    return full


def baukasten_sections(published_keys, entries, chapter_of):
    """[(title, note, [(label, key)])] — curated order, published terms only.

    Pinned keys come first in their curated order, then whatever else the
    section's chapters have published since, alphabetically. Returns the
    sections that have at least one term, plus the published keys no section
    claims."""
    spec = json.load(open(BAUKASTEN_JSON, encoding="utf-8"))
    # a key pinned anywhere stays where it is pinned: an earlier section's
    # chapter claim must not take a term a later section names by hand
    pinned_all = {k for sec in spec["sections"] for k in sec.get("keys", [])}
    out, claimed = [], set()
    for sec in spec["sections"]:
        pinned = [k for k in sec.get("keys", []) if k in published_keys]
        claimed.update(pinned)
        rest = sorted(
            (k for k in published_keys
             if k not in claimed and k not in pinned_all
             and chapter_of.get(k) in set(sec.get("chapters", []))),
            key=lambda k: baukasten_label(entries[k], k).lower())
        claimed.update(rest)
        terms = [(baukasten_label(entries[k], k), k) for k in pinned + rest]
        if terms:
            # data-section names the topic in the mail the page composes, out
            # of the page's context, so it may need more than the legend does
            out.append((sec["title"], sec.get("mail") or sec["title"],
                        sec["note"], terms, sec["id"]))
    return out, sorted(set(published_keys) - claimed)


def learning_paths(published_keys, entries, chapter_of):
    """The Baukasten's sections as data: the curated reading orders.

    This is the one thing about the dictionary an assistant cannot derive
    from the entries — which published terms belong to which audience, and
    in which order — and until 2026-10-28 it lived only in the checkboxes of
    alexjung.at/baukasten/. Published in terms.json as "paths" so the MCP
    server (which reads terms.json) can answer "what should I read to
    understand X" with the author's sequence instead of improvising one.
    """
    sections, _unclaimed = baukasten_sections(published_keys, entries,
                                              chapter_of)
    paths = []
    for title, mail, note, terms, sec_id in sections:
        paths.append({
            "id": sec_id,
            "title": title,                 # German, as alexjung.at shows it
            "topic": mail,                  # the topic as the mail names it
            "audience": note,
            "terms": [{"key": key, "name": detex_meta(strip_abbr(entries[key]["name"])),
                       "url": f"{SITE_URL}/terms/{key}.html"}
                      for _label, key in terms],
        })
    return paths


def baukasten_html(sections):
    parts = []
    for title, mail, note, terms, _sec_id in sections:
        rows = "\n".join(
            f'        <label class="term"><input type="checkbox" '
            f'value="{html.escape(label, quote=True)}" data-key="{key}"> {html.escape(label)}'
            f' <a class="ref" target="_blank" rel="noopener" '
            f'href="{SITE_URL}/terms/{key}.html" '
            f'title="im Wörterbuch ansehen">↗</a></label>'
            for label, key in terms)
        parts.append(
            f'    <fieldset data-section="{html.escape(mail, quote=True)}">\n'
            f'      <legend>{html.escape(title)} '
            f'<small>— {html.escape(note)}</small></legend>\n'
            f'      <div class="terms">\n{rows}\n'
            f'      </div>\n    </fieldset>')
    return "\n\n".join(parts)


def update_baukasten(published_keys, entries, chapter_of, site=None):
    """Rewrite the checkbox block of the site's baukasten page in place."""
    path = os.path.join(site or BAUKASTEN_SITE, BAUKASTEN_PAGE)
    if not os.path.exists(path):
        print(f"WARNING: no {path}, Baukasten not updated", file=sys.stderr)
        return
    old = open(path, encoding="utf-8").read()
    if BAUKASTEN_BEGIN not in old or BAUKASTEN_END not in old:
        print(f"WARNING: {path} carries no generated block "
              f"(expected the marker {BAUKASTEN_BEGIN[:60]}...), "
              f"Baukasten not updated", file=sys.stderr)
        return
    sections, unclaimed = baukasten_sections(published_keys, entries,
                                             chapter_of)
    head, rest = old.split(BAUKASTEN_BEGIN, 1)
    _, tail = rest.split(BAUKASTEN_END, 1)
    new = (head + BAUKASTEN_BEGIN + "\n\n" + baukasten_html(sections) +
           "\n\n    " + BAUKASTEN_END + tail)
    n = sum(len(s[-1]) for s in sections)
    if new == old:
        print(f"Baukasten unchanged: {n} term(s) in {len(sections)} section(s)")
    else:
        open(path, "w", encoding="utf-8").write(new)
        print(f"Baukasten updated: {n} term(s) in {len(sections)} section(s) "
              f"-> {path}")
    if unclaimed:
        print(f"WARNING: published but in no Baukasten section (add them to "
              f"assets/baukasten.json): {', '.join(unclaimed)}",
              file=sys.stderr)


# ------------------------------------------------- machine-readable exports
# llms.txt (llmstxt.org) and terms.json exist for the retrieval channel:
# "what is X in ML" is increasingly answered by an assistant with web access,
# and the sources such an assistant can actually read are the ones it names.
# llms.txt is the curated index those crawlers fetch first; terms.json is the
# full dictionary as one structured file, so a tool (or the companion MCP
# server) can use the content without scraping HTML.


# a/an exceptions, kept in step with scripts/check_articles.py WORD_A/WORD_AN:
# vowel LETTER but consonant SOUND, and the reverse.
ARTICLE_A = {"university", "universal", "unique", "unicorn", "unit", "unary",
             "european", "one", "once", "useful", "user", "use", "ubiquitous",
             "uniform", "uniformly", "unified", "euclidean", "unitary",
             "unitarily", "ukrainian", "eulogy", "ewe", "unicellular",
             "uniformity", "union", "unifying"}
ARTICLE_AN = {"hour", "hourly", "honest", "honestly", "honor", "honour",
              "honorary", "honourable", "heir", "heiress"}


def publish_source(key, terms_dir):
    """Publish the entry's LaTeX source as terms/<key>.tex, taken from the
    standalone that export_terms.py already builds (atspringer/<key>.zip).

    The JSON export is lossy by design — inline math transliterated, figures
    dropped, \\gls flattened — so a consumer who wanted the math had nothing
    faithful to read: the \\eqref in the prose named a \\label that
    plain_tex strips, and the macros were nowhere. The standalone keeps the
    displays, the TikZ figures and the labels its \\eqref call, and inlines
    the macro definitions it uses, so the file is self-describing. It is the
    same flattening of \\gls links as the PDF, not the raw
    \\newglossaryentry block, and plot data (the demo's CSVs) is not shipped
    with it; the entry's Python demo regenerates that. Returns True when a
    source file was written."""
    zip_path = os.path.join(ATSPRINGER, f"{key}.zip")
    if not os.path.exists(zip_path):
        return False
    try:
        with zipfile.ZipFile(zip_path) as z:
            src = z.read(f"{key}.tex")
    except (KeyError, zipfile.BadZipFile) as exc:
        print(f"WARNING: no LaTeX source published for {key}: {exc}",
              file=sys.stderr)
        return False
    with open(os.path.join(terms_dir, f"{key}.tex"), "wb") as f:
        f.write(src)
    return True


ITEM = "\u0000ITEM\u0000"            # marks an item's text in flatten_lists


def flatten_lists(s):
    """itemize/enumerate/description -> plain text, for the prose exports.

    Numbers the items of an enumerate, dashes those of an itemize, and
    prints an optional \\item[label] before its text. Runs innermost-first,
    so a nested list is flattened before the list holding it."""
    env = re.compile(r"\\begin\{(itemize|enumerate|description)\}"
                     r"(?:\[[^\]]*\])?"
                     r"((?:(?!\\begin\{(?:itemize|enumerate|description)\}).)*?)"
                     r"\\end\{\1\}", re.S)

    def one(m):
        kind, body = m.group(1), m.group(2)
        items, n = [], 0
        for part in re.split(r"\\item\b", body)[1:]:
            label = ""
            lm = re.match(r"\s*\[([^\]]*)\]", part)
            if lm:
                label, part = lm.group(1).strip(), part[lm.end():]
            text = part.strip()
            # a vestigial TeX group around the item's lead term, as in
            # "\\item {Model pruning:} shrink ..."
            text = re.sub(r"^\{([^{}]*)\}", r"\1", text).strip()
            if not text and not label:
                continue
            n += 1
            # ITEM marks where an item's text starts, so the brace strip
            # after the \\gls pass can find a group that wraps the lead
            # term without matching a minus sign inside math
            if label:
                items.append(f"{label}: {ITEM}{text}" if text else f"{label}.")
            elif kind == "enumerate":
                items.append(f"({n}) {ITEM}{text}")
            else:
                items.append(f"- {ITEM}{text}")
        return " " + " ".join(items) + " "

    prev = None
    while prev != s:
        prev = s
        s = env.sub(one, s)
    return s


def plain_tex(s, entries):
    """LaTeX prose -> readable text for the exports: figures dropped, \\gls
    links replaced by the linked term's name, index/label/citation commands
    removed, inline math reduced by detex_meta. Display environments keep
    their TeX — the consumers here read LaTeX better than a lossy
    transliteration of it."""
    # Number the floats before dropping them, the way term_page_html does, so
    # that "Fig.~\ref{fig_acc_dict}" becomes "Fig. 1" instead of leaking the
    # raw control sequence into terms.json and llms.txt. Found 2026-10-18 by
    # the daily review: all 107 descriptions carried an unresolved \ref.
    # LaTeX comments first: the term pages strip them, this export did not,
    # so two author notes ("need to recheck if indeed chap.4 ... cite sth
    # more specific") were published inside the terms.json descriptions of
    # baseline and hypospace (2026-10-19).
    s = re.sub(r"(?<!\\)%.*", "", s)
    # A display keeps its TeX and is held back further down, before the
    # rule that turns "\\\\" into a paragraph break (issue #30). An INLINE
    # matrix ("$\\mA = \\begin{pmatrix} 1.3 & 0.8 \\\\ 0.4 & 0.9 \\end{pmatrix}$",
    # evd, characteristicpolynomial) has no readable transliteration --
    # detex_meta gave "pmatrix 1.3 & 0.8 0.4 & 0.9 pmatrix" -- so such a
    # span is held back HERE, before the inline math is reduced, and keeps
    # its TeX like a display does.
    held = []
    def _hold(m):
        # the \\label goes, as it always did on this surface (the eqref was
        # numbered above); the row separators are tokenized and restored
        held.append(re.sub(r"\\label\{[^}]*\}", "", m.group(0)).replace("\\\\", "\u0000ROW\u0000"))
        return "\u0000DISP%d\u0000" % (len(held) - 1)
    def _hold_inline(m):
        return _hold(m) if re.search(r"\\begin\{(?:[pbvV]?matrix|smallmatrix|cases|aligned|array)\}", m.group(0)) else m.group(0)
    s = re.sub(r"(?<!\\)(?<!\$)\$(?!\$)[^$]+\$", _hold_inline, s)
    # List environments: the HTML writer turns them into <ul>/<ol> and the
    # markdown writer tokenizes them before calling this, but the terms.json
    # and llms.txt path comes here directly, so \begin{itemize} and \item
    # used to survive raw into the published record -- nine descriptions
    # carried them (daily site review 2026-11-22, regularization and rv
    # among them, and the MCP server serves this field). Flatten them to
    # readable text instead: enumerate items are numbered, itemize items
    # take a dash, and a description label is printed before its item.
    s = flatten_lists(s)
    # \eqref names a \label that this export strips, so it reached
    # terms.json raw: 25 of the 114 descriptions carried one (daily review,
    # 2026-11-02). Number the AMS displays the way the term page does and
    # print that number. A starred or unnumbered display has none, so name
    # it in words rather than leak a label that resolves to nothing here.
    eqnums = equation_numbers(
        re.findall(r"\\begin\{(?:%s)\}.*?\\end\{(?:%s)\}"
                   % (DISPLAY_ENVS, DISPLAY_ENVS), s, re.S))
    s = re.sub(r"\\eqref\{([^}]*)\}",
               lambda m: (f"Eq. ({eqnums[m.group(1)]})"
                          if m.group(1) in eqnums else "the display"), s)
    labels, counts = {}, {}
    for fm in re.finditer(r"\\begin\{(figure|table|algorithm)\}.*?"
                          r"\\end\{\1\}", s, flags=re.S):
        kind = fm.group(1)
        counts[kind] = counts.get(kind, 0) + 1
        for lm in re.finditer(r"\\label\{([^}]*)\}", fm.group(0)):
            labels[lm.group(1)] = counts[kind]
    # figures and tables are dropped alike: a table left in carried its
    # tabular LaTeX with the row breaks stripped, so the dataset record's
    # three cow rows ran together (routine finding, 2026-11-17)
    # A "\\\\" is a paragraph break in the prose and a ROW separator inside a
    # display: without the guard every pmatrix, cases and aligned of the
    # export collapsed into one row (21 environments in 17 entries, matrix
    # and spectraldecomp among them; published-site review 2026-11-28,
    # companion issue #30). The displays keep their TeX, so the separators
    # inside them are held back here, after the equation numbering above
    # has read their labels and before the "Fig.\\ 1" and escaped-space rules
    # below eat the second backslash of a "\\\\ 0.4" row separator, and put
    # back at the very end, after the inline math is reduced.
    s = re.sub(r"\$\$.*?\$\$|\\\[.*?\\\]|\\begin\{(%s)\*?\}.*?\\end\{\1\*?\}" % DISPLAY_ENVS,
               _hold, s, flags=re.S)
    # The algorithm float goes the way of the figure and the table: left in,
    # it published its environment commands raw -- "Algorithm 1 collects the
    # computation. \\begin{algorithm}[H] ... \\Statex Input: ..." in 18 records
    # (published-site review 2026-12-02, companion issue #34). The float is
    # numbered just above, so a \\ref to it still resolves to "Algorithm 1",
    # and the box itself lives on the term page and in the .tex surface.
    s = re.sub(r"\\begin\{(figure|table|algorithm)\}.*?\\end\{\1\}", " ", s,
               flags=re.S)
    s = re.sub(r"\\ref\{([^}]*)\}",
               lambda m: str(labels.get(m.group(1), m.group(1))), s)
    s = re.sub(r"\\ (?=\d)", " ", s)        # "Fig.\ 1" -> "Fig. 1"

    def gname(m, plural=False):
        """The linked term's name. \\Gls/\\Glspl capitalize it, the way the
        book and the term pages do: without that a sentence opening on
        \\Gls{pretraining} opened lowercase in terms.json (2026-10-19)."""
        key = m.group(3)
        e = entries.get(key)
        if not e:
            return key
        stem = strip_abbr(e["name"])
        # The headword can carry a qualifier the running prose never uses:
        # Lipschitz is name="Lipschitz continuity", text="Lipschitz", so
        # flattening to the name published "L-Lipschitz continuity
        # continuous" in gd, gaussrv, logreg, sobolevspace and svm (daily
        # review 2026-10-26). Where text is the head of the name, it is
        # what the PDF and the term pages render, so follow them. Three
        # entries match: Lipschitz, graphoffunction, reinforce.
        txt = (e.get("text") or "").strip()
        if txt and txt != stem and stem.startswith(txt + " "):
            stem = txt
        name = (e.get("plural") or stem + "s") if plural else stem
        return name[:1].upper() + name[1:] if m.group(2) == "G" else name
    def article_for(word):
        """'a' or 'an' for the word a \\gls is about to expand to. The source
        picks its article for the TERM-WISE rendering, where a later \\gls{ml}
        is "an ML"; flattening every \\gls to the full name turns that into
        "an machine learning". 45 such mismatches were published before this
        was fixed (2026-10-18), 26 of them "an machine learning"."""
        w = re.sub(r"[^A-Za-z].*", "", word).lower()
        if w in ARTICLE_A:
            return "a"
        if w in ARTICLE_AN:
            return "an"
        return "an" if w[:1] in "aeiou" else "a"

    def gls_with_article(m, plural=False):
        name = gname(m, plural=plural)
        art = m.group(1)
        if not art:
            return name
        fixed = article_for(name)
        if art[:1].isupper():
            fixed = fixed.capitalize()
        return f"{fixed} {name}"

    s = re.sub(r"(?:\b([Aa]n?)\s+)?\\([Gg])lspl\{([\w-]+)\}",
               lambda m: gls_with_article(m, plural=True), s)
    s = re.sub(r"(?:\b([Aa]n?)\s+)?\\([Gg])ls\{([\w-]+)\}",
               gls_with_article, s)
    # The German writes an inflected term as \\glslink{key}{form} and its
    # oblique cases as \\glsgen / \\glsdatpl, and this function knew none of
    # them: 113 of the 154 German search snippets carried the raw commands
    # ("das \\glslink{emprisk}{empirische Risiko}", "\\glsgen{ml}") into
    # /de/search.json (relay #113, 2026-12-23). The link text is what the
    # sentence says, and an empty one is the invisible link that keeps a
    # key counted and draws nothing.
    def _case_form(m):
        key, field = m.group(2), "user1" if m.group(1)[1:] == "lsgen" else "user2"
        e = entries.get(key) or {}
        word = (e.get(field) or e.get("plural" if field == "user2" else "text")
                or strip_abbr(e.get("name", key)) or key)
        return word[:1].upper() + word[1:] if m.group(1)[0] == "G" else word
    s = re.sub(r"\\([Gg]lsgen|[Gg]lsdatpl)\{([\w-]+)\}", _case_form, s)
    s = re.sub(r"\\gls(?:link|disp)\{([\w-]+)\}\{([^{}]*)\}",
               lambda m: m.group(2), s)
    s = re.sub(r"\\(?:index|label)\{[^}]*\}", "", s)
    # \citet puts the author name in the sentence, so dropping it leaves a
    # hole where the subject was ("Data leakage is formalized by , who also
    # give methods"): 7 such sentences across 6 published entries in the
    # terms.json of 2026-10-19. Render it the way the term pages do, and
    # drop only the parenthetical forms.
    def citet(m):
        locator = (m.group(1) or "").replace("~", " ")
        keys = [k.strip() for k in m.group(2).split(",")]
        out = []
        for i, k in enumerate(keys):
            b = shared_bib().get(k)
            out.append(cite_textual(b, locator if i == len(keys) - 1 else "")
                       if b else k)
        return "; ".join(out)

    s = re.sub(r"\\citet(?:\[([^\]]*)\])?(?:\[[^\]]*\])?\{([^}]*)\}",
               citet, s)
    # An escaped inter-word space ("i.i.d.\ \citep{...}") has to become a
    # real space BEFORE the strip below eats the whitespace in front of the
    # citation. Otherwise the backslash is left standing against the sentence
    # period, and the accent rules downstream read that "\." as a dot-above
    # on the next word: "without being i.i.d.Ḟor jointly Gaussian RVs", found
    # by the daily published-site review on 2026-11-01.

    s = re.sub(r"\\ ", " ", s)
    s = re.sub(r"[ \t]*\\(?:citep|citealp|citealt|cite|citeyear|citeauthor)"
               r"\s*(?:\[[^\]]*\])*\s*\{[^}]*\}", "", s)
    # The abbreviation keeps its own period, so dropping the citation after it
    # leaves two ("i.i.d.." from "i.i.d.\ \citep{...}."). An ellipsis is
    # left alone.
    s = re.sub(r"(?<!\.)\.[ \t]*\.(?!\.)", ".", s)
    # A multi-work citation group writes its own parentheses and semicolons,
    # "(\citealp{A}; \citealp{B})". With the commands gone those survive as a
    # literal "(; )", so a sentence that cited two works reads as a typo —
    # 48 entries on 2026-10-18. Drop a group left holding only separators,
    # and an orphan separator at the head of one that still has content.
    s = re.sub(r"\s*\(\s*(?:see\s+)?[;,\s]*\)", "", s)
    s = re.sub(r"\(\s*[;,]\s*", "(", s)
    # A group that still HAS content keeps one separator per dropped work:
    # probdist's "(see Fig.~\\ref{..}; \\citealp{A}; \\citealp{B};
    # \\citealp{C})" published as "(see Fig. 2;;; )" (companion issue #34).
    # Collapse the run, then drop a separator left against the closing
    # parenthesis or the sentence period.
    # the separators are divided by the source's line breaks, so the run is
    # matched across whitespace, not only across spaces
    s = re.sub(r"(?:\s*[;,]){2,}", ";", s)
    s = re.sub(r"\s*[;,](?=\s*[).])", "", s)
    # "(see Fig. 2 )" -- the space the dropped citation left behind
    s = re.sub(r"\(\s+(?=\S)", "(", s)
    s = re.sub(r"(?<=\S)[ \t]*\n?[ \t]*\)", ")", s)
    s = re.sub(r"(?<!\\)\\\\", " ", s)
    # The tie of "Fig.~1" is punctuation only TeX reads; 110 of the 114
    # descriptions published it verbatim (daily review, 2026-11-02). The
    # markdown export already does this. A "\\~" accent keeps its tilde.
    s = re.sub(r"(?<!\\)~", " ", s)
    # "--" and "---" are TeX for the en and em dash, and this surface
    # published them raw: "Johnson--Lindenstrauss lemma" in randomprojection,
    # "the feature--label plane" in probdist, 14 records in all (companion
    # issue #34). The markdown export has done this since 2026-09-24. An
    # inline formula is matched first and passes through untouched, so a
    # "--" inside math keeps its TeX.
    s = re.sub(r"(?<!\\)\$[^$]*\$|---|--",
               lambda m: {"---": "\u2014", "--": "\u2013"}.get(m.group(0),
                                                               m.group(0)), s)
    s = re.sub(r"\s+([.,;:])(?=\s|$)", r"\1", s)
    # A TeX group wrapping a flattened item's lead term, as in
    # "\\item {\\Gls{modelpruning}:}". flatten_lists strips the plain case
    # before the \\gls pass, but a group holding a command still had its
    # braces then, so regularization published "(1) {Model pruning:}" and rv
    # "- {discrete RVs}" (2026-11-22, after the first fix). The strip is
    # anchored to the ITEM sentinel: anchored to the marker text instead, a
    # "-" matched inside display math and "{\\mathbf X} - {\\mathbf y}" lost
    # the braces of its second group (same day, after the second fix).
    s = re.sub(re.escape(ITEM) + r"\s*\{([^{}]*)\}", r"\1", s)
    s = s.replace(ITEM, "")
    # Display math keeps its TeX here, and until 2026-10-27 it kept the
    # book's private macros with it: 68 of the 107 records carried at least
    # one, so the formula a model read said "\\samplesize" where the reader
    # sees m. Inline math is transliterated by detex_meta below and needs
    # no expansion.
    for pat in (r"\\begin\{(?:%s)\}.*?\\end\{(?:%s)\}"
                % (DISPLAY_ENVS, DISPLAY_ENVS),
                r"\\\[.*?\\\]", r"\$\$.*?\$\$"):
        s = re.sub(pat, lambda m: expand_macros(m.group(0)), s, flags=re.S)
    # the held displays and inline matrices come back AFTER the inline math
    # is reduced, so their TeX survives detex_meta untouched
    out = detex_meta(s)
    # the book's macros leave this surface as standard LaTeX (the pass over
    # the displays above no longer sees them, they are tokens by then)
    out = re.sub(r"\u0000DISP(\d+)\u0000", lambda m: expand_macros(held[int(m.group(1))]), out)
    return out.replace("\u0000ROW\u0000", "\\\\")


def one_liner(key, entries, limit=240):
    """First sentence of the entry's abstract (or, failing that, of its
    description), as plain text."""
    entry = entries[key]
    src = entry.get("abstract") or split_syn_seealso(entry["description"])[0]
    text = plain_tex(src, entries)
    first = re.split(r"(?<=[.!?]) (?=[A-Z\\$])", text)[0]
    return first[:limit].strip()


MD_MATH_TOKEN = "\u0000MD"


def _cite_paren(b, locator=""):
    """"(Surname and Surname, 2020, Sect. 2)" for a parenthetical citation."""
    loc = (", " + locator.replace("~", " ").strip()) if locator else ""
    year = b.get("year") or "n.d."
    return f"{cite_names(b['surnames'])}, {year}{loc}"


def _md_citations(s):
    r"""Parenthetical citation commands -> author-year text, and the keys.

    plain_tex drops \citep outright, which no surface wants: an entry
    whose attributions are deleted makes claims on no evidence. Both text
    exports call this first -- the markdown since it was written, terms.json
    since 2026-12-02 -- and each carries the works it returns as a reference
    list of its own. \citet is left alone: plain_tex renders it, because it
    puts the author's name in the sentence.
    """
    cited = []

    def repl(m):
        cmd, locator, keys = m.group(1), m.group(2) or "", m.group(3)
        out = []
        for i, k in enumerate([k.strip() for k in keys.split(",") if k.strip()]):
            b = shared_bib().get(k)
            if not b:
                out.append(k)
                continue
            cited.append(k)
            out.append(_cite_paren(b, locator if i == 0 else ""))
        if not out:
            return ""
        text = "; ".join(out)
        # \citealp is the no-parenthesis form, and a multi-work group writes
        # its own: "(\citealp{A}; \citealp{B})". Adding a pair per command
        # published "( (Hastie et al., 2009); (Murphy, 2012) )".
        return text if cmd == "citealp" else "(" + text + ")"

    # The leading space the pattern eats is put back only where one belongs:
    # inside a group the entry opened itself, "(\citealp{A}; ...", a space
    # after the parenthesis reads as a typo.
    src = s

    def spaced(m):
        text = repl(m)
        if not text:
            return ""
        open_paren = src[:m.start()].rstrip(" \t\n").endswith("(")
        return text if open_paren else " " + text

    s = re.sub(r"\s*\\(citep|citealp|citealt|cite)\s*(?:\[([^\]]*)\])?"
               r"\s*(?:\[[^\]]*\])?\s*\{([^}]*)\}", spaced, s)

    # The year-only and author-only forms. A second work by the same author
    # is cited compactly as "(\citealp{A}, \citeyear{B})" -- softmax cites
    # Bridle 1989 and 1990 that way, convergence two Rudin volumes -- and
    # neither command was handled, so the record published the raw
    # \citeyear (companion issue #34, found in the scan of 2026-12-02).
    def _year(m):
        k = m.group(1).strip()
        b = shared_bib().get(k)
        if not b:
            return k
        cited.append(k)
        return b["year"]

    def _author(m):
        k = m.group(1).strip()
        b = shared_bib().get(k)
        if not b:
            return k
        cited.append(k)
        return cite_names(b["surnames"])

    s = re.sub(r"\\citeyear\s*\{([^}]*)\}", _year, s)
    s = re.sub(r"\\citeauthor\s*\{([^}]*)\}", _author, s)
    for m in re.finditer(r"\\citet(?:\[[^\]]*\])?(?:\[[^\]]*\])?\{([^}]*)\}", s):
        cited += [k.strip() for k in m.group(1).split(",") if k.strip()]
    return s, cited


def term_markdown(key, entry, entries, published, demo_keys=(),
                  source_keys=()):
    r"""One entry as Markdown: the prose with its math kept as LaTeX.

    The third form of each entry, beside the HTML page and the typeset PDF,
    and the one written for a machine reader. The page needs MathJax to
    resolve the book's macros, and terms.json transliterates inline math to
    Unicode, which loses structure ("x^{(r)}" -> "x(r)"); here every math
    span keeps its TeX and expand_macros leaves standard LaTeX, so a model
    reading the file sees the formula the reader sees. Linked from the page
    head as rel="alternate", from the tool row, and from llms.txt.

    Everything that carries structure is taken out before the prose is
    cleaned and put back after: floats, math, the "\\" paragraph breaks and
    the list items. Order matters -- protecting math before the floats let
    an inline span pair a "$" inside a figure with the next one after it,
    which swallowed the "\end{figure}" and published the TikZ source of 17
    entries.
    """
    name = title_name(entry, key)
    body_tex, syn, see = split_syn_seealso(entry["description"])
    abstract_tex = entry.get("abstract") or ""
    FLOAT_WORD = {"figure": "Figure", "table": "Table",
                  "algorithm": "Algorithm"}

    eqnums = equation_numbers(
        re.findall(r"\\begin\{(?:%s)\}.*?\\end\{(?:%s)\}"
                   % (DISPLAY_ENVS, DISPLAY_ENVS),
                   abstract_tex + "\n" + body_tex, re.S))
    # Floats are numbered per kind over the whole entry, as on the page.
    floatnums, floatlabels = {}, {}
    counts = {}
    for fm in re.finditer(r"\\begin\{(figure|table|algorithm)\}.*?"
                          r"\\end\{\1\}", abstract_tex + "\n" + body_tex,
                          re.S):
        kind = fm.group(1)
        counts[kind] = counts.get(kind, 0) + 1
        floatnums[fm.group(0)] = (kind, counts[kind])
        for lm in re.finditer(r"\\label\{([^}]*)\}", fm.group(0)):
            floatlabels[lm.group(1)] = counts[kind]

    def caption_of(figtex):
        m = re.search(r"\\caption\*?\s*\{", figtex)
        if not m:
            return ""
        cap, _end = _brace_group(figtex, m.end() - 1)
        return strip_caption_heading(cap or "")

    def inline_md(tex):
        """Emphasis commands as Markdown, before the prose pass unwraps
        them to nothing. Math is already protected, so a \\text{\\emph{}}
        inside a formula is untouched."""
        for _ in range(4):
            t2 = re.sub(r"\\(?:textbf|textsc)\s*\{(" + _NEST + r")\}",
                        r"**\1**", tex)
            t2 = re.sub(r"\\(?:emph|textit)\s*\{(" + _NEST + r")\}",
                        r"*\1*", t2)
            if t2 == tex:
                break
            tex = t2
        return tex

    def clean(tex, store):
        """Citations, math and emphasis handled; the rest to plain_tex."""
        tex, cited = _md_citations(tex)

        def keep(m):
            store.append(m.group(0))
            return f"\u0000MDM{len(store) - 1}\u0000"

        tex = re.sub(r"\\begin\{(?:%s)\}.*?\\end\{(?:%s)\}"
                     % (DISPLAY_ENVS, DISPLAY_ENVS), keep, tex, flags=re.S)
        tex = re.sub(r"\\\[.*?\\\]", keep, tex, flags=re.S)
        tex = re.sub(r"\$\$.*?\$\$", keep, tex, flags=re.S)
        tex = re.sub(r"(?<!\\)\$[^$]+\$", keep, tex)
        tex = re.sub(r"\\eqref\{([^}]*)\}",
                     lambda m: (f"Eq. ({eqnums[m.group(1)]})"
                                if m.group(1) in eqnums else "the display"),
                     tex)
        tex = re.sub(r"\\ref\{([^}]*)\}",
                     lambda m: str(floatlabels.get(m.group(1), m.group(1))),
                     tex)
        tex = inline_md(tex)
        # paragraph breaks and list items, as tokens: detex_meta collapses
        # every run of whitespace, so a break left as a newline is gone by
        # the time the text comes back
        tex = re.sub(r"(?<!\\)\\\\", "\u0000MDP\u0000", tex)
        tex = re.sub(r"\\begin\{(?:itemize|enumerate|description)\}"
                     r"(?:\[[^\]]*\])?", "\u0000MDP\u0000", tex)
        tex = re.sub(r"\\end\{(?:itemize|enumerate|description)\}",
                     "\u0000MDP\u0000", tex)
        tex = re.sub(r"\\item\s*(?:\[([^\]]*)\])?",
                     lambda m: "\u0000MDI\u0000" + (
                         f"**{m.group(1)}** " if m.group(1) else ""), tex)
        text = plain_tex(tex, entries)
        # TeX grouping braces, left where the group held a command the prose
        # pass flattened: "\\item {\\Gls{modelpruning}:}" comes back as
        # "{Model pruning:}". The page drops them too (the <li> carries the
        # text). Math is still tokenized here, so a brace of a formula is
        # untouched, and a group whose content still holds a backslash is
        # left alone rather than hidden.
        for _ in range(3):
            t2 = re.sub(r"\{([^{}\\$]*)\}", r"\1", text)
            if t2 == text:
                break
            text = t2
        return text, cited

    def restore(text, store):
        # TeX punctuation that only means something to TeX: the tie of
        # "Fig.~1" and the -- / --- dashes. Done before the math goes back,
        # so a tie inside a formula is left alone.
        text = text.replace("~", " ")
        text = text.replace("---", "\u2014").replace("--", "\u2013")

        def math(m):
            t = expand_macros(store[int(m.group(1))])
            # \gls inside math is flattened like everywhere else: MathJax
            # cannot resolve it either, so it reaches no reader as a link.
            t = re.sub(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}",
                       lambda g: strip_abbr(entries.get(
                           g.group(1), {}).get("name", g.group(1))), t)
            t = re.sub(r"\s*\\(?:citep|citealp|citet|cite)"
                       r"(?:\[[^\]]*\])*\{[^}]*\}", "", t)
            t = re.sub(r"\\label\{([^}]*)\}",
                       lambda l: (f"\\tag{{{eqnums[l.group(1)]}}}"
                                  if l.group(1) in eqnums else ""), t)
            if t.startswith("$$"):
                t = "\\[" + t[2:-2] + "\\]"
            if t.startswith("\\["):
                return "\n\n$$\n" + t[2:-2].strip() + "\n$$\n\n"
            if t.startswith("\\begin"):
                return "\n\n" + t.strip() + "\n\n"
            return t
        text = re.sub("\u0000MDM(\\d+)\u0000", math, text)
        text = text.replace("\u0000MDP\u0000", "\n\n")
        text = text.replace("\u0000MDI\u0000", "\n- ")
        text = re.sub(r"[ \t]*\n[ \t]*", "\n", text)
        text = re.sub(r"\n{3,}", "\n\n", text)
        text = re.sub(r"[ \t]{2,}", " ", text)
        return text.strip()

    def float_md(figtex):
        kind, num = floatnums[figtex]
        word = FLOAT_WORD[kind]
        store = []
        cap, cited = clean(caption_of(figtex), store)
        cap = restore(cap, store).replace("\n", " ")
        # the \alttext as the image's text where the figure has one
        # (relay #101), else the placeholder; a bracket would end the alt
        alt = (alttext_of(figtex).replace("[", "(").replace("]", ")")
               or f"{word} {num} of the entry {key}")
        img = (f"![{alt}]"
               f"({SITE_URL}/terms/fig/{key}-{FLOAT_ANCHOR[kind]}{num}.svg)")
        return (f"\u0000MDP\u0000{img}\u0000MDP\u0000*{word} {num}: {cap}*"
                f"\u0000MDP\u0000"), cited

    def section(tex):
        """One prose field -> Markdown, floats included."""
        figs, cited = [], []
        def take(m):
            md, cite = float_md(m.group(0))
            cited.extend(cite)
            figs.append(md)
            return f"\u0000MDF{len(figs) - 1}\u0000"
        tex = re.sub(r"\\begin\{(figure|table|algorithm)\}.*?\\end\{\1\}",
                     take, tex, flags=re.S)
        store = []
        text, cited2 = clean(tex, store)
        text = re.sub("\u0000MDF(\\d+)\u0000",
                      lambda m: figs[int(m.group(1))], text)
        return restore(text, store), cited + cited2

    abstract_md, cited = section(abstract_tex) if abstract_tex else ("", [])
    body_md, cited2 = section(body_tex)
    cited = list(dict.fromkeys(cited + cited2))

    stamp = last_updated(key)
    links = [f"[HTML]({SITE_URL}/terms/{key}.html)",
             f"[typeset PDF]({SITE_URL}/terms/{key}.pdf)"]
    if key in source_keys:
        links.append(f"[LaTeX]({SITE_URL}/terms/{key}.tex)")
    if key in demo_keys:
        links.append(f"[Python demo]({SITE_URL}/terms/{key}.py)")
        links.append(f"[notebook]({SITE_URL}/terms/{key}.ipynb)")

    out = [f"# {detex_meta(name)}", ""]
    out.append(f"*Entry of the [Dictionary of Applied Machine Learning]"
               f"({SITE_URL}) (course edition), by {AUTHOR}, Aalto "
               f"University. CC BY 4.0."
               + (f" Updated {stamp}." if stamp else "")
               + " " + " \u00b7 ".join(links) + "*")
    out += ["", "Math is LaTeX with the book's macros expanded, so no "
                "notation package is needed to read it.", ""]
    if abstract_md:
        out += ["## Abstract", "", abstract_md, "", "## Definition", "",
                body_md, ""]
    else:
        out += ["## Definition", "", body_md, ""]
    if syn:
        out += [f"**Synonyms:** {detex_meta(syn)}.", ""]
    if see:
        keys = re.findall(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}", see)
        items = []
        for k in dict.fromkeys(keys):
            nm = name_text(strip_abbr(entries.get(k, {"name": k})["name"]))
            items.append(f"[{nm}]({SITE_URL}/terms/{k}.html)"
                         if k in published else nm)
        if items:
            out += ["**See also:** " + ", ".join(items) + ".", ""]
    if cited:
        out += ["## References", ""]
        for k in cited:
            b = shared_bib().get(k)
            if not b:
                continue
            venue = f" *{b['venue']}*." if b["venue"] else ""
            link = f" <{b['link']}>" if b.get("link") else ""
            out.append(f"- {cite_names(b['surnames'])} ({b['year']}). "
                       f"{b['title']}.{venue}{link}")
        out.append("")
    out += ["## Cite this entry", "", "```bibtex", bibbox(key, name), "```",
            ""]
    return "\n".join(out)


def llms_full_txt(published, entries, demo_keys=(), source_keys=()):
    """Every published entry in one file, the llms.txt convention's
    companion. llms.txt lists the terms and one sentence each; a reader that
    wants the content then has to fetch 107 pages, which a crawler with a
    budget does not do. This is the same content in one request."""
    keys = [k for _n, k in sorted(published, key=lambda p: p[1])]
    head = [
        "# Dictionary of Applied Machine Learning — full text",
        "",
        f"> Every published entry ({len(keys)} terms) of the open course "
        f"edition, in full: definition, math (LaTeX, macros expanded), "
        f"synonyms, cross-references and references. Maintained by "
        f"{AUTHOR}, Aalto University. CC BY 4.0, cite as DOI {CONCEPT_DOI} "
        f"(ISBN {ISBN}). Index: {SITE_URL}/llms.txt. Structured form: "
        f"{SITE_URL}/terms.json. Per-entry markdown: "
        f"{SITE_URL}/terms/<key>.md",
        "",
        "Each entry below is the file at "
        f"{SITE_URL}/terms/<key>.md, in alphabetical order by key.",
        "",
        "---",
        "",
    ]
    parts = [term_markdown(k, entries[k], entries, {kk for _n, kk in published},
                           demo_keys, source_keys) for k in keys]
    return "\n".join(head) + "\n\n---\n\n".join(parts) + "\n"


def llms_txt(published, entries, demo_keys):
    lines = [
        "# Dictionary of Applied Machine Learning",
        "",
        f"> Open (CC BY 4.0) course edition of the Dictionary of Applied "
        f"Machine Learning: {len(published)} terms, each defined precisely "
        f"and cross-referenced, with citations, a typeset PDF, and (for "
        f"most terms) a Python demo that recomputes what the entry states. "
        f"Maintained by {AUTHOR}, Aalto University. "
        f"DOI {CONCEPT_DOI}, ISBN {ISBN}.",
        "",
        f"Full text in one request: [llms-full.txt]"
        f"({SITE_URL}/llms-full.txt) — every entry below, in full. "
        f"Structured form: [terms.json]({SITE_URL}/terms.json) (one JSON "
        f"file, every entry). Single entry as Markdown: "
        f"{SITE_URL}/terms/<key>.md, where <key> is the last path segment "
        f"of the term's URL. In all three, math is LaTeX with the book's "
        f"macros expanded to standard LaTeX. Each term page carries a "
        f"\"Cite this entry\" BibTeX block. Companion code (notebooks, "
        f"LaTeX notation package, MCP server): {COMPANION_URL}",
        "",
        f"Live MCP server (Model Context Protocol, streamable HTTP): "
        f"{MCP_URL} — read-only, no authentication. Six tools: "
        f"list_all_terms, lookup_term, search_terms, get_related_terms, "
        f"list_learning_paths (the author's curated reading orders per "
        f"topic and audience), get_learning_path. Three prompts: "
        f"define_for_a_lecture, reading_path, check_terminology. "
        f"Add it as a custom connector, or "
        f"`claude mcp add --transport http dictionaryofml {MCP_URL}`. "
        f"Named {MCP_REGISTRY_NAME} in the Model Context Protocol registry; "
        f"the same record is served at {SITE_URL}/.well-known/mcp.json. "
        f"Documented at {SITE_URL}/mcp.html",
        "",
        "## Terms",
        "",
    ]
    for n, k in sorted(published, key=lambda p: p[1]):
        lines.append(f"- [{detex_meta(n)}]({SITE_URL}/terms/{k}.html): "
                     f"{one_liner(k, entries)}")
    lines += [
        "",
        "## Meta",
        "",
        f"- [List of symbols]({SITE_URL}/symbols.html): the book's notation, "
        f"one row per symbol",
        f"- [How this book is built]({SITE_URL}/how-it-is-made.html): the "
        f"basic ML picture the entries share, and the editorial pipeline",
        f"- [The linters]({SITE_URL}/linters.html): every automated checker "
        f"and the house rule it screens, generated from the manifest",
        f"- [MCP server]({SITE_URL}/mcp.html): connect the dictionary to "
        f"an AI assistant over the Model Context Protocol; endpoint "
        f"{MCP_URL}, read-only, no account.",
        f"- [For instructors]({SITE_URL}/for-instructors.html): using the "
        f"dictionary in a course",
        "",
    ]
    return "\n".join(lines)


def terms_json_doc(published, entries, demo_keys, source_keys=(),
                   chapter_of=None, terms_dir=None):
    terms = []
    scores = terms_txt_scores()
    for n, k in sorted(published, key=lambda p: p[1]):
        entry = entries[k]
        body, syn, see = split_syn_seealso(entry["description"])
        # Citations are rendered as author-year text here, as the markdown
        # export does, instead of being deleted (author's decision,
        # 2026-12-02). Deleting them left the record making claims on no
        # evidence -- and it was inconsistent, since plain_tex renders
        # \citet, so whether a work survived depended on which command the
        # sentence used. It was also the source of a class of defects: the
        # "(; )" and "(see Fig. 2;;; )" leftovers are separators whose
        # citations were removed from under them.
        abs_tex, abs_cited = _md_citations(entry.get("abstract") or "")
        body_tex, body_cited = _md_citations(body)
        rec = {"key": k,
               "name": detex_meta(n),
               "url": f"{SITE_URL}/terms/{k}.html",
               "pdf": f"{SITE_URL}/terms/{k}.pdf",
               "abstract": plain_tex(abs_tex, entries),
               "description": plain_tex(body_tex, entries),
               # the same two fields with the mathematics spoken, for a
               # machine reader: the transliteration above loses structure
               # ("x(r)"), and this is what the read-aloud layer says
               "spoken": {"abstract": spoken_tex(abs_tex, entries),
                          "description": spoken_tex(body_tex, entries)},
               "synonyms": [s.strip() for s in syn.split(",") if s.strip()],
               "see_also": re.findall(r"\\[Gg]ls(?:pl)?\{([\w-]+)\}", see)}
        refs = reference_records(abs_cited + body_cited)
        if refs:
            rec["references"] = refs
        if k in scores:
            rec["readiness"] = scores[k]
        rec["markdown"] = f"{SITE_URL}/terms/{k}.md"
        if springer_doi(k):
            # an assistant answering "how do I cite this" out of terms.json
            # must hand over the published version, not the course edition
            rec["springer_doi"] = springer_doi(k)
            rec["published_url"] = f"https://doi.org/{springer_doi(k)}"
            # the suffix after the hyphen in the DOI: which text the
            # citation refers to, since a Springer revision increments it
            rec["springer_version"] = springer_version(k)
        if k in source_keys:
            rec["latex"] = f"{SITE_URL}/terms/{k}.tex"
        # figures are not records of their own here (the description drops
        # them), so their alt texts travel as a list in figure order; absent
        # while no float of the entry carries an \alttext (relay #101)
        alts = float_alt_records(k, entry)
        if alts:
            rec["figure_alts"] = alts
        if k in demo_keys:
            rec["demo"] = f"{SITE_URL}/terms/{k}.py"
            rec["notebook"] = f"{SITE_URL}/terms/{k}.ipynb"
            if demo_alt_text(k):
                rec["demo_alt"] = demo_alt_text(k)
        if terms_dir:
            sums = artifact_checksums(terms_dir, k)
            if sums:
                rec["sha256"] = sums
        terms.append(rec)
    return json.dumps(
        {"name": "Dictionary of Applied Machine Learning (course edition)",
         "url": SITE_URL,
         "license": "CC BY 4.0",
         "doi": CONCEPT_DOI,
         "isbn": ISBN,
         "authors": list(SCHOLAR_AUTHORS),
         "editors": list(SCHOLAR_EDITORS),
         "note": "Definitions are lightly cleaned LaTeX: inline math is "
                 "transliterated, display math kept as TeX, glossary links "
                 "replaced by the linked term's name, citations rendered as "
                 "author and year, figures dropped. That cleaning is lossy, "
                 "so each term also carries a 'latex' field: the same entry "
                 "as a compilable standalone, keeping its displays, TikZ "
                 "figures and the equation labels its \\eqref calls name, "
                 "with the macro definitions it uses inlined, and a "
                 "'markdown' field: the same entry with every math span "
                 "kept as LaTeX, the book's macros expanded to standard "
                 "LaTeX, floats as figure links and captions. Display math "
                 "in the fields below is expanded the same way. Where the "
                 "source carries alt texts, 'figure_alts' lists them per "
                 "figure (number, SVG, text) and 'demo_alt' describes the "
                 "demo's preview figure. The typeset PDF is the "
                 "authoritative form of each entry.",
         "retrieved_format_docs": f"{SITE_URL}/llms.txt",
         # The curated reading orders of the Seminar-Baukasten, see
         # learning_paths(): an interface for the MCP server's path tools.
         "paths": learning_paths([k for _n, k in published], entries,
                                 chapter_of or key_chapter()),
         "mcp": {"url": MCP_URL,
                 "transport": "streamable-http",
                 "authentication": "none",
                 "registry_name": MCP_REGISTRY_NAME,
                 "tools": list(MCP_TOOLS),
                 "docs": f"{SITE_URL}/mcp.html"},
         "terms": terms},
        indent=1, ensure_ascii=False)


def dict_bibbox():
    return (f"@misc{{dictml,\n"
            f"  author = {{{' and '.join(SCHOLAR_AUTHORS)}}},\n"
            f"  editor = {{{' and '.join(SCHOLAR_EDITORS)}}},\n"
            f"  title = {{Dictionary of Applied Machine Learning "
            f"(course edition)}},\n"
            f"  year = {{{PUB_YEAR}}},\n"
            f"  doi = {{{CONCEPT_DOI}}},\n"
            f"  note = {{ISBN {ISBN}, CC BY 4.0}},\n"
            f"  url = {{{SITE_URL}}}\n}}")


def demos_page(published, entries, previews, purposes):
    """Index of every published demo: the output figure as thumbnail, the
    term, the demo's stated purpose and the three ways to run it. Demo pages
    drew 3550 visitors against 4925 on term pages in Sept-Oct 2026 while the
    landing page marked them with a two-letter tag."""
    cards = []
    for n, k in sorted(published, key=lambda p: re.sub(
            r"[^a-z0-9]", "", detex_meta(p[0]).lower())):
        if k not in purposes:
            continue
        card_alt = html.escape(demo_alt_text(k) or f"Figure produced by {k}.py",
                               quote=True)
        img = (f'<a href="terms/{k}-demo.html"><img src="terms/{vsrc(previews[k])}" '
               f'loading="lazy" alt="{card_alt}"></a>'
               if k in previews else "")
        purpose = purposes.get(k, "")
        first = re.split(r"(?<=[.!?])\s", purpose, 1)[0] if purpose else ""
        cards.append(
            f"    <li>{img}"
            f'<a class="dname" href="terms/{k}.html">{name_html(n)}</a>'
            + (f'<p class="dpurpose">{html.escape(first)}</p>' if first else "")
            + f'<p class="dlinks"><a href="terms/{k}-demo.html">script block '
              f'by block</a> · <a href="{html.escape(colab_url(k))}" '
              f'rel="noopener">Colab</a> · <a href="terms/{k}.ipynb">'
              f"notebook</a></p></li>")
    body = f"""  <p class="sub"><a href="{SITE_URL}/">Dictionary of Applied
  Machine Learning</a></p>
  <h1>Python demos</h1>
  <p class="lead">Every entry below ships a self-contained Python script
  that recomputes what the entry states, with fixed seeds, and prints one
  line per check. The figure is what the script draws when it runs. Each
  script runs in the browser via Colab, as a notebook, or locally with
  <code>uv run</code>; the demo page shows it block by block with the
  output it printed.</p>
  <ul class="demogrid">
{chr(10).join(cards)}
  </ul>"""
    desc = ("Python demos of the Dictionary of Applied Machine Learning: one "
            "self-contained script per term, recomputing what the entry "
            "states, runnable in Colab.")
    head = (f'<link rel="canonical" href="{SITE_URL}/demos.html">\n'
            f'<meta name="description" content="{desc}">\n'
            + og_html("Python demos — Dictionary of Applied ML", desc,
                      f"{SITE_URL}/demos.html", kind="website"))
    return page("Python demos — Dictionary of Applied ML", body, head)


START_PATH = os.path.join(ASSETS_DIR, "startpath.json")


def glossary_titles():
    """{glossary type: printed title} from the master document's
    \\newglossary* lines, which is where the nine glossaries are named. Read
    rather than copied: a glossary renamed in the book renames its hub page
    on the next build."""
    src = open(MASTER_TEX, encoding="utf-8").read()
    return {m.group(1): m.group(2).strip() for m in
            re.finditer(r"\\newglossary\*\{(\w+)\}\{([^}]+)\}", src)}


def chapter_glossary():
    """{chapter file: glossary type}. An entry names its glossary in its
    `type=` field, and every entry of a chapter names the same one, so the
    chapter's type is read off its entries. chapter_ml_core.tex names none:
    those entries fall into the book's default glossary, the Basic Terms."""
    out = {}
    for ch in CHAPTER_GLOB:
        src = open(os.path.join(ROOT, ch), encoding="utf-8").read()
        types = set(re.findall(r"\btype=(\w+)", src))
        out[ch] = types.pop() if len(types) == 1 else "basic"
    return out


def topic_slug(title):
    return re.sub(r"[^a-z0-9]+", "-", title.lower()).strip("-") + ".html"


def topic_pages(published, entries, demo_keys=(), chapter_of=None):
    """One hub page per glossary: every published term of that glossary with
    its one-sentence definition.

    The landing page is a flat A-Z of every published term, so the only
    structure a crawler could see was the alphabet, and a term page was
    reachable only from it. The Search Console reading of 2026-12-18 found
    49 term pages unknown to Google, among them the head terms (linear
    regression, SVM, supervised learning, generalization, SVD), while the
    long tail was indexed: an authority and structure problem, not a crawl
    path one. A hub per glossary gives each term a second internal link from
    a page about its topic, and gives the site nine pages that answer a
    topical query ("explainability terms", "mathematics of machine
    learning") rather than a single-term one.

    The German edition has no hubs: its pages are machine translations whose
    own indexing is the open question of the day (94 of 153 never shown), so
    nothing here links into it."""
    chapter_of = chapter_of or key_chapter()
    titles, by_type = glossary_titles(), chapter_glossary()
    demo_keys = set(demo_keys)
    groups = {}
    for n, k in published:
        ch = chapter_of.get(k)
        if ch is None:
            continue
        groups.setdefault(by_type.get(ch, "basic"), []).append((n, k))
    # A glossary with a handful of published terms does not make a page worth
    # crawling: the published set has one federated-learning term and two each
    # of theory and regulation, and a four-link page is what Search Console
    # files under "Crawled - currently not indexed" while spending the budget
    # the term pages need. Those terms keep the index and their own
    # cross-references. The floor is published terms, not entries, so a
    # glossary crosses it when enough of its entries are published.
    MIN_HUB = 5
    small = {t: len(ts) for t, ts in groups.items() if len(ts) < MIN_HUB}
    if small:
        print("glossary hubs: no page for "
              + ", ".join(f"{titles.get(t, t)} ({n} published)"
                          for t, n in sorted(small.items(), key=lambda p: -p[1]))
              + f" — under {MIN_HUB} published terms", file=sys.stderr)
    groups = {t: ts for t, ts in groups.items() if len(ts) >= MIN_HUB}
    pages = []
    for gtype, terms in groups.items():
        title = titles.get(gtype, gtype)
        fn = topic_slug(title)
        items = "\n".join(
            f'    <li><a href="terms/{k}.html">{name_html(title_name(entries[k], k))}</a>'
            + (f' <a class="demomark" href="terms/{k}-demo.html" '
               f'title="Python demo">py</a>' if k in demo_keys else "")
            + f' — {html.escape(one_liner(k, entries))}</li>'
            for n, k in sorted(terms, key=lambda p: p[1]))
        others = " ·\n  ".join(
            f'<a href="{topic_slug(titles.get(t, t))}">'
            f'{html.escape(titles.get(t, t))}</a>'
            for t in sorted(groups) if t != gtype)
        body = f"""  <p class="sub"><a href="{SITE_URL}/">Dictionary of Applied
  Machine Learning</a></p>
  <h1>{html.escape(title)}</h1>
  <p class="lead">The {len(terms)} published entries of the
  {html.escape(title)} glossary, each with the first sentence of its
  definition. Every entry links its typeset PDF and, where it has one, the
  Python script that recomputes what it states.</p>
  <ul class="index">
{items}
  </ul>
  <p class="sub">Other glossaries: {others}</p>
  <p class="sub"><a href="start-here.html">Start here</a> is a reading path
  through the basics; the <a href="{SITE_URL}/">full index</a> lists every
  published term.</p>"""
        desc = (f"{title} in the Dictionary of Applied Machine Learning: "
                f"{len(terms)} terms, each defined in one sentence and "
                f"linked to its full entry, typeset PDF and Python demo.")
        crumbs = {"@context": "https://schema.org",
                  "@type": "BreadcrumbList",
                  "itemListElement": [
                      {"@type": "ListItem", "position": 1,
                       "name": "Dictionary of Applied Machine Learning",
                       "item": f"{SITE_URL}/"},
                      {"@type": "ListItem", "position": 2, "name": title,
                       "item": f"{SITE_URL}/{fn}"}]}
        collection = {"@context": "https://schema.org",
                      "@type": "CollectionPage",
                      "name": f"{title} — Dictionary of Applied ML",
                      "url": f"{SITE_URL}/{fn}",
                      "isPartOf": {"@id": f"{SITE_URL}/#website"},
                      "about": {"@id": f"{SITE_URL}/#book"},
                      "inLanguage": "en",
                      "license": "https://creativecommons.org/licenses/by/4.0/"}
        head = (f'<link rel="canonical" href="{SITE_URL}/{fn}">\n'
                f'<meta name="description" content="{desc}">\n'
                + og_html(f"{title} — Dictionary of Applied ML", desc,
                          f"{SITE_URL}/{fn}", kind="website")
                + f'<script type="application/ld+json">'
                  f'{json.dumps(crumbs, ensure_ascii=False)}</script>\n'
                + f'<script type="application/ld+json">'
                  f'{json.dumps(collection, ensure_ascii=False)}</script>\n')
        pages.append((fn, title, len(terms),
                      page(f"{title} — Dictionary of Applied ML", body, head)))
    return sorted(pages, key=lambda p: -p[2])


def startpath_page(published_keys, entries, demo_keys):
    """A reading path through the published terms for a first course,
    curated in assets/startpath.json (stage heading, note, keys) the way
    the Baukasten is curated in baukasten.json: labels and links are
    derived, an unpublished key is omitted rather than linked to a 404 and
    reported on stderr. Motivated by the Sept-Oct 2026 access pattern: the
    most-read pages were the course basics, and the i.i.d. page was re-read
    like assigned reading."""
    spec = json.load(open(START_PATH, encoding="utf-8"))
    pub = set(published_keys)
    stages, dropped = [], []
    for st in spec["stages"]:
        items = []
        for k in st["keys"]:
            if k not in pub:
                dropped.append(k)
                continue
            nm = name_html(title_name(entries[k], k))
            items.append(
                f'<a href="terms/{k}.html">{nm}</a>'
                + (f' <a class="demomark" href="terms/{k}-demo.html" '
                   f'title="Python demo">py</a>' if k in demo_keys else ""))
        if not items:
            continue
        stages.append(
            f'    <li><span class="stage">{html.escape(st["heading"])}</span>'
            + (f'<p class="note">{html.escape(st["note"])}</p>'
               if st.get("note") else "")
            + f'<p class="chips">{" ".join(items)}</p></li>')
    if dropped:
        print(f"start-here: {len(dropped)} key(s) in startpath.json not "
              f"published, omitted: {', '.join(dropped)}", file=sys.stderr)
    body = f"""  <p class="sub"><a href="{SITE_URL}/">Dictionary of Applied
  Machine Learning</a></p>
  <h1>Start here</h1>
  <p class="lead">{html.escape(spec["intro"])}</p>
  <ol class="path">
{chr(10).join(stages)}
  </ol>
  <p class="sub">Instructors assembling their own list: the
  <a href="for-instructors.html">instructors page</a> and the
  <a href="https://alexjung.at/baukasten/" rel="noopener">Seminar-Baukasten</a>
  configurator.</p>"""
    desc = ("A reading path through the Dictionary of Applied Machine "
            "Learning for a first course: data, models, training, "
            "validation, and the methods built on them.")
    head = (f'<link rel="canonical" href="{SITE_URL}/start-here.html">\n'
            f'<meta name="description" content="{desc}">\n'
            + og_html("Start here — Dictionary of Applied ML", desc,
                      f"{SITE_URL}/start-here.html", kind="website"))
    return page("Start here — Dictionary of Applied ML", body, head)


def instructors_page(n_terms):
    body = f"""  <p class="sub"><a href="{SITE_URL}/">Dictionary of Applied
  Machine Learning</a></p>
  <h1>For instructors</h1>
  <p class="lead">The dictionary is an open (CC&nbsp;BY&nbsp;4.0) course
  resource: {n_terms} machine-learning terms, each defined precisely,
  cross-referenced, and shipped with a typeset PDF and, for most terms, a
  Python script that recomputes what the entry states. Everything below can
  be used in a course without asking; attribution is the only condition.
  It is the open course edition of the Springer reference work of the same
  name, <a href="{SPRINGER_URL}" rel="noopener">{SPRINGER_BOOK}</a>
  (Springer Nature Singapore), whose entries are published one at a
  time.</p>

  <h2>Build a reading list</h2>
  <p>The <a href="https://alexjung.at/baukasten/" rel="noopener">
  Seminar-Baukasten</a> is a configurator over the published terms: pick the
  terms a seminar needs and it assembles the deep links. Alternatively, link
  terms directly — every page has a stable URL of the form
  <code>{SITE_URL}/terms/&lt;term&gt;.html</code> — or hand out the per-term
  PDFs, which are the authoritative typeset form of each entry.</p>

  <h2>Exercises from the demos</h2>
  <p>Most terms carry a self-contained Python demo (NumPy/Matplotlib only,
  fixed seeds): it states one check per claim of the entry and prints one
  line per check. Each demo page offers the script, a generated notebook,
  and an "Open in Colab" link, so students can run and modify it without
  installing anything. A natural exercise form: break a check, explain why
  it fails. Before release, every demo is screened with
  <a href="https://docs.astral.sh/ruff/" rel="noopener">ruff</a>
  (correctness rules) and
  <a href="https://bandit.readthedocs.io/" rel="noopener">bandit</a>
  (exec/eval/shell checks) on top of its own assertions and the project's
  figure-style linters: screens, not proofs of correctness.</p>

  <h2>Use the notation</h2>
  <p>The book's notation — one macro per concept, one meaning per symbol —
  is packaged as <a href="{COMPANION_URL}" rel="noopener">
  <code>mldict.sty</code></a>: <code>\\usepackage{{mldict}}</code> in course
  slides or theses gives the same symbols the dictionary uses, and the
  <a href="symbols.html">List of symbols</a> is the reference for what each
  one means.</p>

  <h2>Plug it into AI assistants</h2>
  <p>The full dictionary is machine-readable: <a href="terms.json">
  terms.json</a> (one structured file, every entry) and
  <a href="llms.txt">llms.txt</a> (a curated index for LLM crawlers). The
  <a href="{COMPANION_URL}" rel="noopener">companion repository</a> carries
  an MCP server exposing lookup, search and related-term tools, so Claude
  Code, VS Code Copilot and similar assistants can consult the dictionary
  in context — useful for enforcing consistent terminology in student
  projects.</p>

  <h2>Cite it</h2>
  <p>The work of record is the Springer reference work,
  <a href="{SPRINGER_URL}" rel="noopener">{SPRINGER_BOOK}</a>
  (Springer Nature Singapore, ISBN&nbsp;{SPRINGER_ISBN}). It is a living
  reference work: each entry appears with its own versioned DOI, and an
  entry already published there should be cited by that DOI rather than by
  this site. The term pages of those entries carry it in their "Cite this
  entry" block, which is an <code>@incollection</code> pointing at
  Springer. For an entry not yet published there, and for the course
  edition as a whole:</p>
  <pre class="cite">{html.escape(dict_bibbox())}</pre>

  <h2>Adopting it in a course?</h2>
  <p>Corrections, suggestions and adoption notes are welcome:
  <a href="mailto:{FEEDBACK_EMAIL}?subject=Dictionary%20in%20teaching">
  {FEEDBACK_EMAIL}</a>. Knowing where the dictionary is used helps keep it
  funded and maintained.</p>"""
    desc = ("Using the Dictionary of Applied Machine Learning in teaching: "
            "reading lists, per-term PDFs, Colab demos, the mldict notation "
            "package, and machine-readable exports. CC BY 4.0.")
    head = (f'<link rel="canonical" href="{SITE_URL}/for-instructors.html">\n'
            f'<meta name="description" content="{desc}">\n'
            + og_html("For instructors — Dictionary of Applied ML", desc,
                      f"{SITE_URL}/for-instructors.html", kind="website"))
    return page("For instructors — Dictionary of Applied Machine Learning",
                body, head)


def mcp_page(n_terms):
    """The connector page. The endpoint was published with its URL written
    down nowhere, so nothing could find it: llms.txt named only the
    companion repo, and no built page carried the address."""
    body = f"""  <p class="sub"><a href="{SITE_URL}/">Dictionary of Applied
  Machine Learning</a></p>
  <h1>MCP server</h1>
  <p class="lead">The dictionary answers questions directly inside an AI
  assistant, over the
  <a href="https://modelcontextprotocol.io">Model Context Protocol</a>.
  The server is read-only and needs no account: it serves the same
  {n_terms} published entries as this site.</p>
  <h2>Endpoint</h2>
  <p><code>{MCP_URL}</code> &mdash; streamable HTTP, no authentication.
  In the official
  <a href="https://registry.modelcontextprotocol.io">Model Context Protocol
  registry</a> the server is named
  <code>{MCP_REGISTRY_NAME}</code>, and the same record is served here as
  <a href="{SITE_URL}/.well-known/mcp.json">/.well-known/mcp.json</a>.</p>
  <h2>Connecting</h2>
  <p>In a client that takes a URL (claude.ai and other assistants that
  support custom connectors), add the address above. In Claude Code:</p>
  <pre><code>claude mcp add --transport http dictionaryofml {MCP_URL}</code></pre>
  <p>To run it on your own machine instead, over stdio, there is nothing to
  install either: the server carries its dependencies as inline script
  metadata (<a href="https://peps.python.org/pep-0723/">PEP&nbsp;723</a>), so
  <a href="https://docs.astral.sh/uv/">uv</a> resolves them into an ephemeral
  environment and runs the published file.</p>
  <pre><code>claude mcp add --scope user dictionaryofml -- \\
  uv run {COMPANION_RAW}/mcp/server.py</code></pre>
  <p>That URL tracks the companion repository's main branch, so the client
  starts the current version; point it at a tag or a checkout to pin one. The
  <a href="{COMPANION_URL}/tree/main/mcp">companion repository</a> carries the
  same lines for other clients.</p>
  <h2>Tools</h2>
  <ul>
    <li><code>list_all_terms</code> &mdash; every term, name and key.</li>
    <li><code>list_learning_paths</code> &mdash; the curated reading orders
      (topic, audience, terms in order) behind the
      <a href="https://alexjung.at/baukasten/">Seminar-Baukasten</a>.</li>
    <li><code>get_learning_path</code> &mdash; one reading order by topic, or
      the entries for an explicit list of term keys, in order.</li>
    <li><code>lookup_term</code> &mdash; one entry in full, by key or name.</li>
    <li><code>search_terms</code> &mdash; keyword search over names and
      definitions.</li>
    <li><code>get_related_terms</code> &mdash; the entry's cross-references,
      with their abstracts.</li>
  </ul>
  <h2>Prompts</h2>
  <p>A client lists these in its own prompt picker. Each one fills itself from
  the published entries, so the model receives the text and not an instruction
  to go and find it.</p>
  <ul>
    <li><code>define_for_a_lecture</code> &mdash; one entry explained for a
      given audience, its definition and notation kept as they stand.</li>
    <li><code>reading_path</code> &mdash; a teaching outline built from the
      curated reading order for a topic.</li>
    <li><code>check_terminology</code> &mdash; a passage checked against the
      entries: one word per concept, one meaning per symbol, and properties
      that fit their object.</li>
  </ul>
  <h2>Without a client</h2>
  <p>The same content is a plain file:
  <a href="{SITE_URL}/terms.json">terms.json</a> holds every entry, and
  <a href="{SITE_URL}/llms.txt">llms.txt</a> is the curated index for
  crawlers.</p>"""
    desc = (f"MCP server for the Dictionary of Applied Machine Learning: "
            f"{n_terms} entries in your AI assistant over the Model Context "
            f"Protocol, read-only and without an account.")
    # A WebAPI node, not just a page: the registry record and this page are
    # the two sides a crawler can land on, and "identifier" is what ties them
    # together. featureList carries the tool names, which is what a directory
    # search matches on.
    ld = {"@context": "https://schema.org",
          "@type": ["WebAPI", "SoftwareApplication"],
          "@id": f"{MCP_URL}#api",
          "name": "Dictionary of Applied Machine Learning MCP server",
          "identifier": MCP_REGISTRY_NAME,
          "softwareVersion": MCP_SERVER_VERSION,
          "applicationCategory": "DeveloperApplication",
          "description": MCP_ABOUT,
          "url": f"{SITE_URL}/mcp.html",
          "documentation": f"{SITE_URL}/mcp.html",
          "serviceType": "Model Context Protocol (streamable HTTP)",
          "endpointUrl": MCP_URL,
          "featureList": list(MCP_TOOLS),
          "isAccessibleForFree": True,
          "license": "https://creativecommons.org/licenses/by/4.0/",
          "provider": {"@type": "Person", "@id": ORCID, "name": AUTHOR},
          "about": {"@id": f"{SITE_URL}/#book"},
          "sameAs": [f"{SITE_URL}/.well-known/mcp.json",
                     f"https://registry.modelcontextprotocol.io/v0/servers"
                     f"?search={MCP_REGISTRY_NAME}"]}
    head = (f'<link rel="canonical" href="{SITE_URL}/mcp.html">\n'
            f'<meta name="description" content="{desc}">\n'
            + og_html("MCP server — Dictionary of Applied ML", desc,
                      f"{SITE_URL}/mcp.html", kind="website")
            + f'<script type="application/ld+json">'
              f'{json.dumps(ld, ensure_ascii=False)}</script>\n')
    return page("MCP server — Dictionary of Applied Machine Learning",
                body, head)


def mcp_record():
    """/.well-known/mcp.json — the registry record, served from the domain.

    Not required by the protocol: a client reaches the server through its URL
    and a directory through registry.modelcontextprotocol.io. It exists
    because some directory crawlers probe the path, and because a record on
    the domain itself is the one copy that cannot go stale against the
    endpoint it describes. Same shape as the companion repo's server.json,
    which is what `mcp-publisher` sends to the registry; keep the two in step
    (MCP_DESCRIPTION is the shared text)."""
    return json.dumps(
        {"$schema": "https://static.modelcontextprotocol.io/schemas/"
                    "2025-12-11/server.schema.json",
         "name": MCP_REGISTRY_NAME,
         "title": "Dictionary of Applied Machine Learning",
         "description": MCP_DESCRIPTION,
         "version": MCP_SERVER_VERSION,
         "websiteUrl": SITE_URL,
         "icons": [{"src": f"{SITE_URL}/apple-touch-icon.png",
                    "mimeType": "image/png", "sizes": ["180x180"]},
                   {"src": f"{SITE_URL}/favicon.svg",
                    "mimeType": "image/svg+xml", "sizes": ["any"]}],
         "repository": {"url": COMPANION_URL, "source": "github"},
         "remotes": [{"type": "streamable-http", "url": MCP_URL}]},
        indent=1, ensure_ascii=False) + "\n"


def term_lastmod():
    """{glossary key -> ISO date} of the commit that last revised the term.

    A <lastmod> that moves on every build is worse than none: a crawler
    learns to distrust it. The commit-message convention of this repo (one
    commit per term change, subject "add|revise entry/entries: <key>[, ...]")
    carries the real date, so one git log over the chapter files is enough.
    A bare --grep for the key would be too loose; "erm" matches any commit
    body that spells out empirical risk minimization. Keys named in no
    commit subject fall back to the newest chapter-file commit."""
    try:
        out = subprocess.run(
            ["git", "log", "--format=%cs%x09%s", "--", "chapter_*.tex"],
            cwd=ROOT, capture_output=True, text=True, timeout=120, check=True
        ).stdout
    except (subprocess.SubprocessError, OSError):
        return {}, None
    dates, newest = {}, None
    for line in out.splitlines():
        date, _, subject = line.partition("\t")
        if not subject:
            continue
        newest = newest or date
        m = re.match(r"(?:add|revise)\s+entr(?:y|ies):\s*([^\u2014]+)", subject)
        if not m:
            continue
        for key in re.split(r"[,;]| and ", m.group(1)):
            key = key.strip().strip(".")
            # [A-Za-z0-9]+, not [a-z0-9]+: most keys are all lowercase, but
            # stochGD is not, and a lowercase-only filter dropped it here
            # while sitemap()'s lastmod() dropped it again on the other side,
            # so it silently fell back to the newest chapter commit. The
            # space-free shape is what keeps prose out of the key list.
            if re.fullmatch(r"[A-Za-z0-9]+", key):
                dates.setdefault(key, date)       # log is newest-first
    return dates, newest


def sitemap_pdfs(published, pdf_keys=()):
    """The per-term PDFs, in a sitemap of their own (2026-12-20).

    They came out of sitemap.xml on 2026-12-18, when the first Search Console
    reading showed them drawing 13,199 impressions against 42,796 for the
    pages and outranking their own page for 26 of 148 terms. That fixed web
    search and broke the other channel: the PDF is what citation_pdf_url
    names, so it is the file Google Scholar indexes, and with no sitemap the
    only path to it is a link on the page. Scholar has 5 of the 21 Springer
    entries and about 30 course-edition pages after eight months, while 49
    term pages are unknown to Google at all.

    Its own file, not rows back in sitemap.xml, for three reasons: Search
    Console reports submitted and indexed counts per sitemap, so the gain in
    Scholar coverage and the cost in web-search cannibalisation can be read
    separately; withdrawing it is deleting one Sitemap line; and the page
    sitemap keeps saying what it said. English only -- the German PDFs are
    machine translations of the English entries, which is not what Scholar
    should be fed, and listing them would double the crawl for nothing. The
    canonical Link header nginx sends on every PDF still names the page, so a
    searcher who lands on a file is pointed back at the entry.
    """
    pdf_keys = set(pdf_keys)
    dates, newest = term_lastmod()
    rows = []
    for _name, key in published:
        if key not in pdf_keys:
            continue
        d = dates.get(key) or newest
        rows.append(f"  <url><loc>{SITE_URL}/terms/{key}.pdf</loc>"
                    + (f"<lastmod>{d}</lastmod>" if d else "")
                    + "</url>")
    return ('<?xml version="1.0" encoding="UTF-8"?>\n'
            '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n'
            + "\n".join(rows) + "\n</urlset>\n")


def sitemap(published, demo_keys=(), pdf_keys=(), md_keys=(), topics=()):
    demo_keys, pdf_keys = set(demo_keys), set(pdf_keys)
    md_keys = set(md_keys)
    urls = [f"{SITE_URL}/", f"{SITE_URL}/how-it-is-made.html",
            f"{SITE_URL}/linters.html",
            f"{SITE_URL}/symbols.html",
            f"{SITE_URL}/people.html",
            f"{SITE_URL}/for-instructors.html",
            f"{SITE_URL}/mcp.html",
            f"{SITE_URL}/demos.html",
            f"{SITE_URL}/start-here.html"] + \
        [f"{SITE_URL}/{fn}" for fn in topics] + \
        [f"{SITE_URL}/terms/{k}.html"
                               for _, k in published] + \
        [f"{SITE_URL}/terms/{k}-demo.html"
                               for _, k in published if k in demo_keys]
    # HTML pages only, as of 2026-12-18. The first reading through the
    # Search Console API (scripts/search_console.py, report of that day)
    # showed the per-term PDFs drawing 13,199 impressions against 42,796 for
    # the pages and outranking their own page for 26 of 148 terms, the .md
    # files drawing nothing measurable, and 49 of 306 term pages unknown to
    # Google. The PDFs and .md stay published and linked from every page,
    # and nginx now sends a canonical Link header on them that names the
    # page; the sitemap no longer invites a crawl of 307 copies. pdf_keys
    # and md_keys are kept in the signature so the call site is unchanged.
    # llms-full.txt and the per-term .md WERE listed, from 2026-11-08, at the
    # author's instruction: both were written for machine readers on
    # 2026-10-27 and neither was reachable from anything a crawler follows,
    # so in the 48 days to 2026-11-07 each drew fewer than twelve hits while
    # the MCP endpoint took 3,909. Listing them trades crawl budget for
    # discovery, the opposite trade from the 2026-10-26 one below; if the
    # term pages fall back into "Discovered - currently not indexed", these
    # two lines are the first thing to drop.
    # Demo pages and per-term PDFs ARE listed, as of 2026-10-26; the .tex,
    # .ipynb and .py surfaces were not until 2026-11-08, and robots.txt kept
    # crawlers off them outright. Both halves answered one Search Console
    # finding: 38 of the 39
    # URLs in "Crawled - currently not indexed" were .tex/.ipynb/.py source
    # files, every one fetched 22-24 Oct, two days after the .tex surface
    # shipped — while 72 term pages sat in "Discovered - currently not
    # indexed", never crawled once since 5 Sept. Budget spent on files no
    # search engine will index is budget taken from the pages that matter.
    # Dropping the demo pages (2026-09) had cut that queue from 126 to 72;
    # blocking the three source surfaces frees ~321 URLs more, and the demo
    # pages and PDFs are real content, so they go back in. Only published
    # terms are listed: termsite/terms/ also holds pages built under --keys
    # that `published` deliberately omits.
    dates, newest = term_lastmod()

    def lastmod(u):
        m = re.search(r"/terms/([A-Za-z0-9]+)(?:-demo)?\.(?:html|pdf|md)$", u)
        d = dates.get(m.group(1)) if m else None
        return d or newest

    rows = []
    for u in urls:
        d = lastmod(u)
        rows.append(f"  <url><loc>{u}</loc>"
                    + (f"<lastmod>{d}</lastmod>" if d else "")
                    + "</url>")
    body = "\n".join(rows)
    return ('<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns='
            '"http://www.sitemaps.org/schemas/sitemap/0.9">\n'
            f"{body}\n</urlset>\n")


# ----------------------------------------------------------------------- main
# Terms published beyond TermsSpringer.xlsx. --keys publishes a term for ONE
# build, so a term published that way silently disappears from the index, from
# llms.txt/terms.json/the sitemap and from the Baukasten on the next build that
# omits the flag — while its page stays on the server, because the deploy rsync
# has no --delete. That is how iid.html came to be live and unindexed, and why
# iidasspt's See-also line printed "i.i.d." as plain text instead of a link.
# A term that should stay published belongs here, not in a flag.
EXTRA_PUBLISHED = ("iid", "leastsquares")


def term_needs_rebuild(key, terms_dir):
    """Whether a term's source artifacts differ from its site outputs.

    ``export_terms.py`` is the authoritative incremental exporter for the
    glossary source: when an entry changes, it refreshes that term's PDF and
    source zip.  Comparing those artifacts, plus the optional demo source and
    committed preview, keeps this exporter incremental without confusing an
    unrelated edit elsewhere in the same large chapter file for a change to
    every term in that chapter.
    """
    pdf = os.path.join(TERMDRAFTS, f"{key}.pdf")
    zip_path = os.path.join(ATSPRINGER, f"{key}.zip")
    demo_py = os.path.join(PYDEMOS, f"{key}.py")
    demo_png = os.path.join(PYDEMOS, f"{key}.png")
    outputs = [os.path.join(terms_dir, f"{key}.{ext}")
               for ext in ("html", "md", "pdf")]
    if os.path.exists(zip_path):
        outputs.append(os.path.join(terms_dir, f"{key}.tex"))
    if os.path.exists(demo_py):
        outputs.extend(os.path.join(terms_dir, name) for name in
                       (f"{key}.py", f"{key}.ipynb",
                        f"{key}-demo.html"))
    if os.path.exists(demo_png):
        outputs.append(os.path.join(terms_dir, f"{key}-demo.png"))

    if not os.path.exists(pdf) or any(not os.path.exists(p) for p in outputs):
        return True
    # A synthesized abstract (speech/<key>.m4a, scripts/speak_abstracts.py)
    # is page content too: the player appears only when the page is rebuilt
    # after the file exists, and the first deploy after the first recording
    # rebuilt nothing (2026-12-18).
    audio_src = human_voiceover(key) or os.path.join(SPEECH_DIR, f"{key}.m4a")
    page_path = os.path.join(terms_dir, f"{key}.html")
    if os.path.exists(audio_src) and (
            not os.path.exists(os.path.join(terms_dir, f"{key}-abstract.m4a"))
            or os.path.getmtime(audio_src) > os.path.getmtime(page_path)):
        return True

    # The Springer DOI of a term is page content that comes from
    # assets/springer_entries.json, not from the term's own artifacts, so a
    # flag flipped by check_springer_dois.py changed no artifact and left
    # the page stale: the 2026-11-19 deploy rebuilt 12 pages and wrote none
    # of the five DOI links it was run for. Compare the page with the table.
    with open(os.path.join(terms_dir, f"{key}.html"), encoding="utf-8") as fh:
        page = fh.read()
    doi = SPRINGER_DOIS.get(key)
    if doi and doi not in page:
        return True
    if not doi and f"{SPRINGER_BOOK_DOI}_" in page:
        return True
    # the hreflang pair is page content that comes from translations/de/,
    # not from the term's own artifacts: a German twin that appeared or
    # vanished since the page was written must rewrite the page
    if (key in GERMAN_KEYS) != ('hreflang="de"' in page):
        return True
    # A page that fell back to term_page_pdf is not a finished page, it is
    # the record of a failed render, so it is stale until it renders. The
    # two checks above teach this predicate about an input it cannot see;
    # this one is the other direction, evidence that the OUTPUT is
    # defective. Without it a fallback outlives the fix for its own cause:
    # on 2026-12-08 a figure using the patterns library failed because
    # FIG_PREAMBLE lacked it, and the build after the preamble was mended
    # reported "rebuilding 0 changed" and kept the embed page, since the
    # term's artifacts had not moved and the renderer is not one of them.
    if '<object class="pdf"' in page:
        return True

    def same_bytes(a, b):
        if not os.path.exists(a) or not os.path.exists(b):
            return False
        if os.path.getsize(a) != os.path.getsize(b):
            return False
        with open(a, "rb") as left, open(b, "rb") as right:
            return hashlib.sha256(left.read()).digest() == \
                hashlib.sha256(right.read()).digest()

    # copy2 preserves timestamps, while running some demos can touch their
    # committed PNG without changing a byte. Content comparisons avoid both
    # timestamp traps.
    if not same_bytes(pdf, os.path.join(terms_dir, f"{key}.pdf")):
        return True
    if os.path.exists(zip_path):
        try:
            with zipfile.ZipFile(zip_path) as archive:
                source_tex = archive.read(f"{key}.tex")
            with open(os.path.join(terms_dir, f"{key}.tex"), "rb") as fh:
                if source_tex != fh.read():
                    return True
        except (KeyError, OSError, zipfile.BadZipFile):
            return True
    if os.path.exists(demo_py):
        demo_outputs = [os.path.join(terms_dir, name) for name in
                        (f"{key}.py", f"{key}.ipynb",
                         f"{key}-demo.html")]
        try:
            published_py = open(demo_outputs[0], encoding="utf-8").read()
        except OSError:
            return True
        if published_py != published_demo_source(key):
            return True
    if os.path.exists(demo_png) and not same_bytes(
            demo_png, os.path.join(terms_dir, f"{key}-demo.png")):
        return True
    return False


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[1])
    ap.add_argument("--deploy", action="store_true")
    ap.add_argument("--all", action="store_true",
                    help="rebuild every published term instead of only "
                         "terms whose source artifacts changed")
    ap.add_argument("--dry-run", action="store_true",
                    help="report which term pages would be rebuilt and exit")
    ap.add_argument("--keys", default="",
                    help="comma-separated extra glossary keys to publish")
    ap.add_argument("--build-dir", default=BUILD_DIR)
    ap.add_argument("--baukasten", default=BAUKASTEN_SITE, metavar="SITE_REPO",
                    help="checkout of MachineLearningForAll/alexjung.at whose "
                         "baukasten/index.html is refreshed from the published "
                         f"terms (default {BAUKASTEN_SITE})")
    ap.add_argument("--no-baukasten", action="store_true",
                    help="leave the alexjung.at Baukasten page alone")
    ap.add_argument("--no-companion", action="store_true",
                    help="leave the companion GitHub checkout "
                         "(~/dictionaryofml) alone")
    ap.add_argument("--no-cookbook", action="store_true",
                    help="do not rebuild The ML Cookbook (~/mlcookbook)")
    ap.add_argument("--no-german", action="store_true",
                    help="do not build the German term pages under /de/")
    args = ap.parse_args()

    entries = glossary_entries()
    name2key = terms_txt_map()
    bib = parse_bib()

    wanted, missing = [], []
    for name in xlsx_term_names():
        key = name2key.get(norm(name))
        if key and key in entries:
            wanted.append(key)
        else:
            missing.append(name)
    for key in EXTRA_PUBLISHED + tuple(filter(None, args.keys.split(","))):
        (wanted if key in entries else missing).append(key)
    if missing:
        print(f"WARNING: no glossary key found for: {', '.join(missing)}",
              file=sys.stderr)
    wanted = list(dict.fromkeys(wanted))

    terms_dir = os.path.join(args.build_dir, "terms")
    os.makedirs(terms_dir, exist_ok=True)

    # funder logos for the landing page; only the files that exist are copied,
    # matching what funding_logos_html() will reference
    logos = funding_logo_files()
    if logos:
        assets_out = os.path.join(args.build_dir, "assets")
        os.makedirs(assets_out, exist_ok=True)
        for _agency, _url, fn in logos:
            shutil.copy2(os.path.join(ASSETS_DIR, fn),
                         os.path.join(assets_out, fn))
    for fn in ICON_FILES:
        src_icon = os.path.join(ASSETS_DIR, fn)
        if os.path.exists(src_icon):
            shutil.copy2(src_icon, os.path.join(args.build_dir, fn))
        else:
            print(f"WARNING: assets/{fn} missing; pages link an icon that "
                  f"is not there", file=sys.stderr)
    # portraits for the People page (people_page() skips a missing file)
    portraits = people_photo_files()
    if portraits:
        assets_out = os.path.join(args.build_dir, "assets")
        os.makedirs(assets_out, exist_ok=True)
        for fn in portraits:
            shutil.copy2(os.path.join(ASSETS_DIR, fn),
                         os.path.join(assets_out, fn))
    absent = [agency for _, agency, _, _, fn in FUNDING
              if fn and not os.path.exists(os.path.join(ASSETS_DIR, fn))]
    if absent:
        print(f"WARNING: no logo file in assets/ for: {', '.join(absent)}; "
              f"acknowledged by text only", file=sys.stderr)

    # A term is linkable exactly when this run will write its page. Taking the
    # union with a listing of terms_dir instead made stale pages linkable: a
    # \gls{} to a term that had left the pipeline became a hyperlink kept alive
    # by nothing but a leftover file.
    skipped = [k for k in wanted
               if not os.path.exists(os.path.join(TERMDRAFTS, f"{k}.pdf"))]
    buildable = [k for k in wanted if k not in set(skipped)]
    global GERMAN_KEYS
    GERMAN_KEYS = (set() if args.no_german else
                   {k for k in german_entries() if k in buildable})
    rebuild = (buildable if args.all else
               [k for k in buildable if term_needs_rebuild(k, terms_dir)])
    # The term-page banner carries the published count, so a page whose
    # own sources are unchanged still goes stale when a term joins or
    # leaves the set: the banner read 115 on 115 pages the morning after
    # ridge regression made it 116 (routine finding, 2026-11-17).
    count_file = os.path.join(args.build_dir, ".published_count")
    prev_count = (open(count_file, encoding="utf-8").read().strip()
                  if os.path.exists(count_file) else None)
    if not args.all and prev_count != str(len(buildable)):
        print(f"published count {prev_count} -> {len(buildable)}: "
              f"rebuilding every term page for the banner")
        rebuild = buildable
    with open(count_file, "w", encoding="utf-8") as fh:
        fh.write(f"{len(buildable)}\n")
    print(f"term pages: rebuilding {len(rebuild)} changed of "
          f"{len(buildable)} published term(s)"
          + (" (--all)" if args.all else ""))
    if args.dry_run:
        if rebuild:
            print("changed terms: " + ", ".join(rebuild))
        return
    conv = Converter(entries, bib, set(buildable))
    conv.terms_dir = terms_dir

    ok, fell_back, written, no_source = [], [], [], []
    no_demo, with_preview = [], []
    previews, purposes = {}, {}
    infos = {key: demo_info(key) for key in buildable}
    with_demo = [key for key in buildable if infos[key]]
    for key in with_demo:
        purposes[key] = infos[key]["purpose"]
        cached_preview = os.path.join(terms_dir, f"{key}-demo.png")
        if os.path.exists(cached_preview):
            previews[key] = remember_version(
                os.path.basename(cached_preview), cached_preview)
            with_preview.append(key)

    for key in rebuild:
        pdf = os.path.join(TERMDRAFTS, f"{key}.pdf")
        shutil.copy2(pdf, os.path.join(terms_dir, f"{key}.pdf"))
        if not publish_source(key, terms_dir):
            no_source.append(key)
        info = infos[key]
        preview = demo_preview(key, terms_dir, force=True) if info else None
        if preview:
            remember_version(preview, os.path.join(terms_dir, preview))
        try:
            html_out = term_page_html(key, entries[key], conv, entries,
                                      preview)
            ok.append(key)
        except Exception as exc:
            html_out = term_page_pdf(key, entries[key], entries, conv)
            fell_back.append(f"{key} ({exc})")
        with open(os.path.join(terms_dir, f"{key}.html"), "w",
                  encoding="utf-8") as f:
            f.write(html_out)
        has_src = os.path.exists(os.path.join(terms_dir, f"{key}.tex"))
        with open(os.path.join(terms_dir, f"{key}.md"), "w",
                  encoding="utf-8") as f:
            f.write(term_markdown(key, entries[key], entries,
                                  set(buildable),
                                  {key} if info else set(),
                                  {key} if has_src else set()))
        written.append(key)

        if info:
            publish_demo_source(key, os.path.join(terms_dir, f"{key}.py"))
            nm = title_name(entries[key], key)
            if preview:
                if key not in with_preview:
                    with_preview.append(key)
                previews[key] = preview
            else:
                previews.pop(key, None)
                if key in with_preview:
                    with_preview.remove(key)
            with open(os.path.join(terms_dir, f"{key}-demo.html"), "w",
                      encoding="utf-8") as f:
                f.write(demo_page_html(key, nm, info, preview))
            with open(os.path.join(terms_dir, f"{key}.ipynb"), "w",
                      encoding="utf-8") as f:
                json.dump(demo_notebook(key, nm, info), f, indent=1)
        else:
            no_demo.append(key)

    # the input files the published demos fetch when run outside the repo
    assets = demo_assets(with_demo)
    if assets:
        asset_dir = os.path.join(args.build_dir, "demoassets")
        os.makedirs(asset_dir, exist_ok=True)
        for name, src_path in sorted(assets.items()):
            shutil.copy2(src_path, os.path.join(asset_dir, name))
        total = sum(os.path.getsize(v) for v in assets.values())
        print(f"demo inputs: {len(assets)} file(s), "
              f"{total / 1e6:.1f} MB -> demoassets/")

    if skipped:
        print(f"WARNING: no termdrafts PDF, skipped: {', '.join(skipped)}",
              file=sys.stderr)
    if no_source:
        # The zip comes from export_terms.py, so a gap here usually means it
        # has not run since the term was added. check_export_surfaces reports
        # the same gap as SRC-MISSING against the built site.
        print(f"WARNING: no atspringer/<key>.zip, so no LaTeX source "
              f"published: {', '.join(no_source)}", file=sys.stderr)
    if no_demo:
        print(f"WARNING: no pythondemos/<key>.py, term page has no demo "
              f"link: {', '.join(no_demo)}", file=sys.stderr)
    if fell_back:
        print("PDF-embed fallback used for:", file=sys.stderr)
        for line in fell_back:
            print(f"  {line}", file=sys.stderr)

    # The index, the sitemap and the Baukasten all describe what this run
    # wrote. They used to be built by listing terms_dir instead, which meant a
    # term dropped from the pipeline kept its last-built page: still indexed,
    # still served, frozen at whatever it said when it was last generated, and
    # missing every later template change. cav, explanation and sobolevspace
    # sat that way until they were put back on the list in 6cb9239.
    published = [(title_name(entries.get(k, {}), k), k)
                 for k in sorted(buildable)]

    # A page this run did not write is now unreachable from the index, but the
    # file is still on disk and rsync deploys without --delete, so it also
    # stays on the server. Name it rather than delete it: removing published
    # pages is an editorial decision, not a build step.
    orphans = sorted({fn[:-5] for fn in os.listdir(terms_dir)
                      if fn.endswith(".html")
                      and not fn.endswith("-demo.html")}
                     - set(buildable))
    if orphans:
        print(f"WARNING: {len(orphans)} page(s) in {terms_dir} not written by "
              f"this run and no longer indexed; delete them here and on the "
              f"server to retire them: {', '.join(orphans)}", file=sys.stderr)

    # One hub page per glossary, written before the index so its nav can
    # name them, and collected for the sitemap below.
    topics = topic_pages(published, entries, with_demo)
    for fn, title, n_terms, page_html in topics:
        open(os.path.join(args.build_dir, fn), "w",
             encoding="utf-8").write(page_html)
    print(f"glossary hubs: {len(topics)} page(s) -> "
          + ", ".join(f"{fn} ({n})" for fn, _t, n, _h in topics))
    open(os.path.join(args.build_dir, "index.html"), "w",
         encoding="utf-8").write(index_page(published, with_demo, topics))
    # search.json feeds the search box on every page: key, plain name and
    # the abstract's first sentence, nothing else, so it stays small
    search = []
    for _n, k in published:
        # detex_meta on the NAME too: the published search.json carried
        # "$k$-means", "$k$-fold cross-validation" and "$\\bf 0/1$ loss", so
        # the plain substring matcher never hit them and the dropdown showed
        # raw TeX as the link text (found 2026-12-01, while adding aliases)
        rec = {"k": k, "n": name_text(strip_abbr(detex_meta(entries[k]["name"]))),
               "h": one_liner(k, entries, 160)}
        al = index_aliases(entries[k], entries[k]["name"])
        if al:                       # omitted when empty, to keep the file small
            rec["a"] = al
        search.append(rec)
    with open(os.path.join(args.build_dir, "search.json"), "w",
              encoding="utf-8") as f:
        json.dump(search, f, ensure_ascii=False, separators=(",", ":"))
    clips = lecture_clips()
    n_clips = write_clip_redirects(args.build_dir, clips, entries)
    if n_clips:
        print(f"lecture clips: {n_clips} redirect page(s) under go/yt/ for "
              f"{len(clips)} term(s)")
    open(os.path.join(args.build_dir, "how-it-is-made.html"), "w",
         encoding="utf-8").write(method_page(conv, args.build_dir))
    if args.no_german:
        write_german_pages(args.build_dir, len(buildable))
    else:
        build_german_site(args.build_dir, entries, bib, buildable, with_demo)
    open(os.path.join(args.build_dir, "symbols.html"), "w",
         encoding="utf-8").write(symbols_page(conv, entries))
    open(os.path.join(args.build_dir, "people.html"), "w",
         encoding="utf-8").write(people_page())
    open(os.path.join(args.build_dir, "linters.html"), "w",
         encoding="utf-8").write(linters_page())
    # The MathJax macro configuration, shared by every page that carries
    # math. Written before the pages are deployed so no page can reference a
    # file that is not there.
    mj_dir = os.path.join(args.build_dir, "assets")
    os.makedirs(mj_dir, exist_ok=True)
    open(os.path.join(mj_dir, "mathjax-config.js"), "w",
         encoding="utf-8").write(mathjax_config_js())
    open(os.path.join(mj_dir, "listen.js"), "w",
         encoding="utf-8").write(listen_js())

    # robots.txt is PER AGENT as of 2026-11-08: the search engines are kept
    # off the per-term source surfaces, every other crawler may read them.
    # Why each half exists. The three Disallow lines were added 2026-10-26,
    # when Search Console showed 38 of the 39 URLs in "Crawled - currently
    # not indexed" to be .tex/.ipynb/.py files fetched 22-24 Oct, while 72
    # term pages sat in "Discovered - currently not indexed", uncrawled since
    # 5 Sept: budget spent on files no search engine indexes is budget taken
    # from the entries. They do not apply to everyone, because the .tex is the
    # fidelity surface an LLM crawler needs, the one form that keeps the
    # displays, the labels an \\eqref names and the macro definitions, and
    # barring every crawler from it defeats what it was published for.
    # The semantics this relies on: a crawler obeys the ONE group whose
    # user-agent token matches it most specifically and ignores the others, so
    # Googlebot and bingbot never read the "*" group. Google-Extended, GPTBot,
    # ClaudeBot, PerplexityBot and CCBot are their own tokens, match none of
    # the named groups, and so fall to "*" and get the source. Within a group
    # the longest matching path wins, so "/terms/*.tex$" beats "Allow: /".
    # Search engines other than Google discover the sitemap only through the
    # Sitemap line, which is site-wide and belongs to no group; its absence
    # was a plain 404 until 2026-08-31. The sitemap does NOT list the three
    # source surfaces, which is the same decision seen from the other side.
    source_disallow = ("Disallow: /terms/*.tex$\n"
                       "Disallow: /terms/*.ipynb$\n"
                       "Disallow: /terms/*.py$\n")
    # The MCP endpoint answers JSON-RPC over POST and returns 406 to the
    # plain GET a crawler makes, which Search Console reported on 2026-11-09
    # as "Blocked due to other 4xx issue". It is an API, not a page, and
    # nothing is lost by keeping crawlers off it. The "$" anchors the rule to
    # the exact path: without it the prefix match would take /mcp.html too,
    # which is the human-readable page and should stay indexable. The rule
    # goes in every group, since a crawler reads only the one that matches it.
    endpoint_disallow = "Disallow: /mcp$\n"
    open(os.path.join(args.build_dir, "robots.txt"), "w",
         encoding="utf-8").write(
        "# Search engines: the per-term source files are not indexable, and\n"
        "# crawling them costs the term pages their budget.\n"
        "User-agent: Googlebot\nAllow: /\n"
        + source_disallow + endpoint_disallow +
        "\nUser-agent: bingbot\nAllow: /\n"
        + source_disallow + endpoint_disallow +
        "\n# Everyone else, LLM crawlers included: the .tex is the published\n"
        "# form of an entry, with its displays, labels and macros intact.\n"
        "# The MCP endpoint is for MCP clients, which do not read robots.txt.\n"
        "User-agent: *\nAllow: /\n" + endpoint_disallow +
        f"\nSitemap: {SITE_URL}/sitemap.xml\n"
        # The per-term PDFs, listed apart from the pages since 2026-12-20 so
        # Search Console reports their crawl separately; see sitemap_pdfs().
        f"Sitemap: {SITE_URL}/sitemap-pdfs.xml\n"
        f"Sitemap: {SITE_URL}/{GERMAN_DIR}/sitemap.xml\n")
    # Google Search Console ownership proof (HTML-file method) for the
    # property https://dictionaryofml.org/. Generated by the build so no
    # redeploy can drop it — Search Console re-checks it and unverifies
    # the property when the file disappears.
    # Two tokens: the author's (googleb86b...) and, since 2026-12-18, the
    # one of the service account dictml-search-console@fl2027 that
    # scripts/search_console.py reads the property with (verified through
    # the Site Verification API, since the UI cannot invite a mailbox-less
    # account). Dropping either file unverifies that owner.
    for token_file in ("googleb86b15ad74da6f5c.html",
                       "googleb8350a7006aace4a.html"):
        open(os.path.join(args.build_dir, token_file), "w",
             encoding="utf-8").write(f"google-site-verification: {token_file}")
    demo_keys = {fn[:-len("-demo.html")] for fn in os.listdir(terms_dir)
                 if fn.endswith("-demo.html")}
    source_keys = {fn[:-len(".tex")] for fn in os.listdir(terms_dir)
                   if fn.endswith(".tex")}
    pdf_keys = {fn[:-len(".pdf")] for fn in os.listdir(terms_dir)
                if fn.endswith(".pdf")}
    md_keys = {fn[:-len(".md")] for fn in os.listdir(terms_dir)
               if fn.endswith(".md")}
    open(os.path.join(args.build_dir, "sitemap.xml"), "w",
         encoding="utf-8").write(sitemap(published, demo_keys, pdf_keys,
                                         md_keys,
                                         [fn for fn, _t, _n, _h in topics]))
    open(os.path.join(args.build_dir, "sitemap-pdfs.xml"), "w",
         encoding="utf-8").write(sitemap_pdfs(published, pdf_keys))
    print(f"sitemap-pdfs.xml: {len([k for _n, k in published if k in pdf_keys])}"
          f" per-term PDF(s) listed for Scholar")
    feed, n_audio = podcast_feed(published, entries, terms_dir)
    open(os.path.join(args.build_dir, "podcast.xml"), "w",
         encoding="utf-8").write(feed)
    print(f"read-aloud: {n_audio} abstract(s) with audio -> podcast.xml")
    open(os.path.join(args.build_dir, "for-instructors.html"), "w",
         encoding="utf-8").write(instructors_page(len(published)))
    open(os.path.join(args.build_dir, "mcp.html"), "w",
         encoding="utf-8").write(mcp_page(len(published)))
    wk = os.path.join(args.build_dir, ".well-known")
    os.makedirs(wk, exist_ok=True)
    open(os.path.join(wk, "mcp-registry-auth"), "w",
         encoding="utf-8").write(MCP_REGISTRY_PROOF + "\n")
    open(os.path.join(wk, "mcp.json"), "w",
         encoding="utf-8").write(mcp_record())
    if MCPTRY_VERIFY:
        open(os.path.join(wk, "mcptry-verify.txt"), "w",
             encoding="utf-8").write(MCPTRY_VERIFY + "\n")
    open(os.path.join(args.build_dir, "demos.html"), "w",
         encoding="utf-8").write(demos_page(published, entries, previews,
                                            purposes))
    open(os.path.join(args.build_dir, "start-here.html"), "w",
         encoding="utf-8").write(
        startpath_page([k for _, k in published], entries, set(with_demo)))
    # Machine-readable exports for the LLM-retrieval channel; the companion
    # MCP server reads terms.json, so its schema is an interface, not an
    # implementation detail.
    open(os.path.join(args.build_dir, "llms.txt"), "w",
         encoding="utf-8").write(llms_txt(published, entries, demo_keys))
    # llms.txt lists the terms and one sentence each; a crawler that wants
    # the content would have to fetch 107 pages, which a crawler with a
    # budget does not do. llms-full.txt is the same content in one request.
    full = llms_full_txt(published, entries, demo_keys, source_keys)
    open(os.path.join(args.build_dir, "llms-full.txt"), "w",
         encoding="utf-8").write(full)
    print(f"retrieval exports: llms.txt, llms-full.txt "
          f"({len(full) / 1024:.0f} KB), terms.json, "
          f"{len(published)} per-term .md")
    open(os.path.join(args.build_dir, "terms.json"), "w",
         encoding="utf-8").write(terms_json_doc(published, entries,
                                                demo_keys, source_keys,
                                                key_chapter(), terms_dir))

    if not args.no_baukasten:
        update_baukasten([k for _, k in published], entries, key_chapter(),
                         args.baukasten)

    print(f"rebuilt {len(ok)} full-HTML page(s), "
          f"{len(fell_back)} fallback(s); site has "
          f"{len(with_demo)} demo page(s) ({len(with_preview)} with a "
          f"preview image); "
          f"index lists {len(published)} term(s)  ->  {args.build_dir}/")

    if args.deploy:
        cmd = ["rsync", "-av", "--exclude=.figcache", "--exclude=.mjxcache",
               args.build_dir + "/",
               f"{SSH_HOST}:{REMOTE_ROOT}/"]
        print("deploying:", " ".join(cmd))
        subprocess.run(cmd, check=True)
        print(f"deployed to {SITE_URL}/")

    # The companion GitHub repo hosts the notebooks the "Open in Colab"
    # links resolve against, so it moves with the site: every build
    # refreshes the checkout, a deploy also commits and pushes it. A
    # failure warns rather than fails the build — the site is already
    # live, and a stale companion is repaired by rerunning the sync.
    if not args.no_companion:
        cmd = [sys.executable,
               os.path.join(ROOT, "scripts", "sync_companion.py")]
        if args.deploy:
            cmd.append("--push")
        if subprocess.run(cmd).returncode != 0:
            print("WARNING: companion sync failed; run "
                  "scripts/sync_companion.py --push manually to keep the "
                  "Colab links current", file=sys.stderr)

    if not args.no_cookbook:
        if not build_cookbook(deploy=args.deploy):
            print("WARNING: cookbook build failed; run "
                  "scripts/export_cookbook.py and ~/mlcookbook/build.py by "
                  "hand (deploy.sh there deploys)", file=sys.stderr)


COOKBOOK_REPO = os.path.expanduser("~/mlcookbook")
COMPANION_CHECKOUT = os.path.expanduser("~/dictionaryofml")
COOKBOOK_REMOTE_ROOT = "/var/www/mlcookbook.org/html"


def build_cookbook(deploy: bool) -> bool:
    """Derive The ML Cookbook from the published entries and typeset it;
    on deploy, commit the cookbook checkout, push it and rsync the served
    files. Returns False on any failure (the caller warns)."""
    if not os.path.isdir(COOKBOOK_REPO):
        print(f"no cookbook checkout at {COOKBOOK_REPO}; cookbook not "
              "rebuilt", file=sys.stderr)
        return False
    steps = [
        [sys.executable, os.path.join(ROOT, "scripts", "export_cookbook.py"),
         "--out", os.path.join(COOKBOOK_REPO, "cookbook.json"),
         "--bib", os.path.join(COOKBOOK_REPO, "refs.bib")],
        ["cp", os.path.join(COMPANION_CHECKOUT, "mldict", "mldict.sty"),
         os.path.join(COOKBOOK_REPO, "mldict.sty")],
        [sys.executable, os.path.join(COOKBOOK_REPO, "build.py")],
    ]
    for cmd in steps:
        if subprocess.run(cmd, cwd=COOKBOOK_REPO).returncode != 0:
            return False
    if not deploy:
        print("cookbook rebuilt; checkout left dirty at " + COOKBOOK_REPO)
        return True
    git = ["git", "-C", COOKBOOK_REPO]
    subprocess.run(git + ["add", "cookbook.json", "refs.bib", "mldict.sty",
                          "mlcookbook.tex", "mlcookbook.pdf"], check=False)
    if subprocess.run(git + ["diff", "--cached", "--quiet"]).returncode != 0:
        stamp = date.today().isoformat()
        subprocess.run(git + ["commit", "-q", "-m",
                              f"build: derive from the dictionary ({stamp})"],
                       check=False)
        if subprocess.run(git + ["push", "-q"]).returncode != 0:
            print("WARNING: cookbook push failed", file=sys.stderr)
    served = [os.path.join(COOKBOOK_REPO, "site", "index.html"),
              os.path.join(COOKBOOK_REPO, "site", "googleb86b15ad74da6f5c.html"),
              os.path.join(COOKBOOK_REPO, "mlcookbook.pdf")]
    cmd = ["rsync", "-a"] + served + [f"{SSH_HOST}:{COOKBOOK_REMOTE_ROOT}/"]
    if subprocess.run(cmd).returncode != 0:
        return False
    print("deployed The ML Cookbook to https://mlcookbook.org/")
    return True


if __name__ == "__main__":
    main()
