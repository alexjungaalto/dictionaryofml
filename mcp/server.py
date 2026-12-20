# /// script
# requires-python = ">=3.10"
# dependencies = [
#     "mcp>=1.0,<2",
#     "uvicorn",
# ]
# ///
# Inline script metadata (PEP 723), so the server runs with no install and no
# package of its own: `uv run <this file or its URL>` resolves the two
# dependencies into an ephemeral environment. The pins are the ones
# requirements.txt carries and for the same reason -- mcp 2.x dropped the
# low-level Server.list_tools()/call_tool() decorators this server is built on.
"""
Dictionary of Applied Machine Learning — MCP server.

Exposes the dictionary (https://dictionaryofml.org) to AI assistants via
the Model Context Protocol: look up a term, search the definitions, walk
the cross-reference graph. The content is fetched from the site's
machine-readable export, https://dictionaryofml.org/terms.json, and cached
on disk for a day, so the server always serves the latest published
edition and works offline once warmed.

Two transports, one tool set. The tools, the cache and the formatting
below do not know which is in use: the Model Context Protocol carries the
same JSON-RPC messages either way.

    stdio (default)   The client launches this file as a child process and
                      talks over its stdin/stdout. Local clients only.
    streamable HTTP   This file runs as a server and the client POSTs to a
                      URL, so a remote client (claude.ai connectors, a
                      phone) can reach it. Served at /mcp.

Usage:
    uv run server.py                      # stdio, no install (PEP 723 above)
    uv run server.py --http [--host H] [--port P]

    pip install -r requirements.txt       # the same, without uv
    python server.py

Register with Claude Code, from the published copy and with no checkout:
    claude mcp add --scope user dictionaryofml -- uv run \\
      https://raw.githubusercontent.com/alexjungaalto/dictionaryofml/main/mcp/server.py
"""

import json
import os
import sys
import time
import urllib.request
from difflib import SequenceMatcher

import argparse
import asyncio
import contextlib
import mcp.server.stdio
import mcp.types as types
from mcp.server import Server

TERMS_URL = os.environ.get("DICTML_TERMS_URL",
                           "https://dictionaryofml.org/terms.json")
# DICTML_CACHE lets a service unit put the cache somewhere writable: run
# under a system user with ProtectHome=true there is no usable ~/.cache.
CACHE = os.environ.get(
    "DICTML_CACHE",
    os.path.join(os.path.expanduser("~"), ".cache", "dictionaryofml",
                 "terms.json"))
CACHE_TTL = 24 * 3600


def load_terms():
    """The terms.json document, from the day-old cache or the site."""
    try:
        if (os.path.exists(CACHE)
                and time.time() - os.path.getmtime(CACHE) < CACHE_TTL):
            return json.load(open(CACHE, encoding="utf-8"))
    except Exception:
        pass
    try:
        with urllib.request.urlopen(TERMS_URL, timeout=30) as r:
            doc = json.loads(r.read().decode("utf-8"))
        os.makedirs(os.path.dirname(CACHE), exist_ok=True)
        json.dump(doc, open(CACHE, "w", encoding="utf-8"))
        return doc
    except Exception:
        if os.path.exists(CACHE):          # stale cache beats no dictionary
            return json.load(open(CACHE, encoding="utf-8"))
        raise


def by_key(doc):
    return {t["key"]: t for t in doc["terms"]}


def resolve_detail(doc, term):
    """Find a term record by key, by display name, or (fuzzily) by either.

    Returns (record, exact). `exact` is False only when the record came
    from the similarity fallback, and a caller that prints the record
    must then say so: an unpublished key scores well against its
    published neighbour, so "spca" (a draft, with no record here)
    matched "pca" at 0.857 and lookup_term answered with the pca entry
    as though spca had been asked for. Reported by the author while
    checking the dictionary citations of a course session (companion
    issue #21).

    A natural-language query is NOT the fallback case. "principal
    component analysis" is the display name "principal component
    analysis (PCA)" without its parenthetical, so it is matched by
    containment and reported as exact; warning about it would be noise.
    """
    terms = by_key(doc)
    q = term.strip().lower()
    if q in terms:
        return terms[q], True
    for t in doc["terms"]:
        if t["name"].lower() == q:
            return t, True
    # A name query that is a phrase of the display name, or the display
    # name a phrase of the query. Among those, the most similar name
    # wins -- NOT the shortest, which answered "gradient descent" with
    # the `gradient` entry because that name is contained in the query
    # and is shorter than "gradient descent (GD)".
    if len(q) >= 4:
        hits = [t for t in doc["terms"]
                if q in t["name"].lower() or t["name"].lower() in q]
        if hits:
            return max(hits, key=lambda t: SequenceMatcher(
                None, q, t["name"].lower()).ratio()), True
    best, score = None, 0.0
    for t in doc["terms"]:
        sc = max(SequenceMatcher(None, q, t["name"].lower()).ratio(),
                 SequenceMatcher(None, q, t["key"]).ratio())
        if sc > score:
            best, score = t, sc
    return (best, False) if score > 0.6 else (None, False)


def resolve(doc, term):
    """The record alone, for callers that do not report the match."""
    return resolve_detail(doc, term)[0]


def fmt(t, full=True):
    lines = [f"# {t['name']}  (key: {t['key']})", ""]
    if t.get("abstract"):
        lines += [t["abstract"], ""]
    if full and t.get("description"):
        lines += ["## Definition", t["description"], ""]
    if t.get("synonyms"):
        lines.append("Synonyms: " + ", ".join(t["synonyms"]))
    if t.get("see_also"):
        lines.append("See also: " + ", ".join(t["see_also"]))
    lines.append(f"Page: {t['url']}  ·  typeset PDF: {t['pdf']}")
    if t.get("demo"):
        lines.append(f"Python demo: {t['demo']}")
    return "\n".join(lines)


INSTRUCTIONS = (
    "The Dictionary of Applied Machine Learning (dictionaryofml.org), an "
    "open course edition maintained by Alexander Jung at Aalto University. "
    "Each entry defines one machine-learning term precisely, with "
    "cross-references, citations and, for most terms, a Python demo that "
    "recomputes what the entry states.\n\n"
    "Consult it when a question turns on what a machine-learning term "
    "means, how two terms differ, or which notation a definition uses: the "
    "entries are written to be quoted, and lookup_term returns one in full. "
    "search_terms finds entries by keyword when the exact term is unknown, "
    "and get_related_terms walks the cross-reference graph. When someone "
    "asks what to read, learn, or teach about a topic, list_learning_paths "
    "gives the author's curated reading orders (topic, audience, terms in "
    "order) and get_learning_path returns one of them, or the entries for "
    "an explicit list of terms in that order. Entries are citable; each "
    "term page carries a BibTeX block.")

# Keep version in step with server.json: with no version the SDK reports its
# own package version in serverInfo, so clients saw 1.30.0 where the registry
# entry says 1.1.0. 1.2.0 adds the prompts below.
server = Server("dictionaryofml", version="1.2.0", instructions=INSTRUCTIONS,
                website_url="https://dictionaryofml.org")


@server.list_resources()
async def list_resources():
    """Every entry as a resource, so a client can browse the dictionary and
    not only query it: tools are for doing, resources are for reading, and
    several clients surface resources in their own UI."""
    doc = load_terms()
    paths = [
        types.Resource(
            uri=f"dictml://path/{p['id']}",
            name=f"Reading order: {p.get('topic') or p['title']}",
            description=f"{p.get('audience', '')} — {len(p.get('terms', []))} terms",
            mimeType="text/markdown",
        )
        for p in doc.get("paths", [])
    ]
    return paths + [
        types.Resource(
            uri=f"dictml://term/{t['key']}",
            name=t.get("name", t["key"]),
            description=(t.get("abstract") or t.get("description", ""))
                        .strip().split(". ")[0][:200],
            mimeType="text/markdown",
        )
        for t in doc.get("terms", [])
    ]


@server.read_resource()
async def read_resource(uri):
    """One entry, in the same Markdown the lookup tool returns."""
    key = str(uri).split("/")[-1]
    doc = load_terms()
    if str(uri).startswith("dictml://path/"):
        path = next((p for p in doc.get("paths", []) if p["id"] == key), None)
        if path is None:
            raise ValueError(f"no such path: {key}")
        return fmt_path(path, doc)
    t = by_key(doc).get(key)
    if t is None:
        raise ValueError(f"no such term: {key}")
    return fmt(t, full=True)


@server.list_prompts()
async def list_prompts():
    """Prompts are the third surface after tools and resources, and the one a
    person sees: a client lists them in its own prompt picker, so a reader who
    has never typed a tool name can still reach the dictionary. Each prompt
    below fills itself from the published export, so what the model receives
    is the entry text and not an instruction to go and find it."""
    return [
        types.Prompt(
            name="define_for_a_lecture",
            description="Explain one dictionary term for a given audience, "
                        "from the published entry: its definition, notation, "
                        "the neighbouring terms it is confused with, and "
                        "where the method fails.",
            arguments=[
                types.PromptArgument(
                    name="term", required=True,
                    description="Term name or key, e.g. 'overfitting' or "
                                "'featuremtx'."),
                types.PromptArgument(
                    name="audience", required=False,
                    description="Who the explanation is for, e.g. "
                                "'first-year students', 'a seminar of "
                                "practitioners'. Default: first-year "
                                "students."),
            ]),
        types.Prompt(
            name="reading_path",
            description="Build a session or course outline from the "
                        "author's curated reading order for a topic, with "
                        "the entries in the order to read them.",
            arguments=[
                types.PromptArgument(
                    name="topic", required=True,
                    description="Topic of the reading order, e.g. "
                                "'clustering', 'explainability'. Any value "
                                "lists the available orders when none "
                                "matches."),
            ]),
        types.Prompt(
            name="check_terminology",
            description="Check a passage against the dictionary's usage: "
                        "terms used for a second meaning, a symbol that "
                        "names two things, and claims the entries state "
                        "differently.",
            arguments=[
                types.PromptArgument(
                    name="text", required=True,
                    description="The passage to check."),
            ]),
    ]


@server.get_prompt()
async def get_prompt(name, arguments):
    args = arguments or {}
    doc = load_terms()
    if name == "define_for_a_lecture":
        term = (args.get("term") or "").strip()
        if not term:
            raise ValueError("define_for_a_lecture needs a term")
        t, exact = resolve_detail(doc, term)
        if t is None:
            raise ValueError(f"no entry for {term!r}; call search_terms to "
                             f"find the published name")
        audience = (args.get("audience") or "first-year students").strip()
        note = "" if exact else (
            f"\n(No entry is named {term!r}. The closest published entry "
            f"follows; say so before using it.)\n")
        text = (
            f"Explain the following dictionary entry to {audience}.{note}\n\n"
            f"{fmt(t, full=True)}\n\n"
            "Keep the dictionary's definition and notation exactly as they "
            "stand, including which symbol names what. Open with the problem "
            "the term answers, then the definition, then one worked example, "
            "and close with where the method fails and what to use instead. "
            "Name the neighbouring terms a reader confuses it with, and call "
            "get_related_terms if you need their definitions. Cite the entry "
            f"by its page, {t['url']}.")
    elif name == "reading_path":
        topic = (args.get("topic") or "").strip()
        if not topic:
            raise ValueError("reading_path needs a topic")
        text = (
            f"Here is the curated reading order for {topic!r} from the "
            f"Dictionary of Applied Machine Learning.\n\n"
            f"{learning_path_text(doc, topic=topic)}\n\n"
            "Turn it into an outline for teaching the topic in this order: "
            "one line per entry saying what it adds and what it assumes from "
            "the entries before it. Keep the order as given, since it is the "
            "author's. Call lookup_term for any entry whose definition you "
            "need in full, and do not add terms the order does not name.")
    elif name == "check_terminology":
        text_in = (args.get("text") or "").strip()
        if not text_in:
            raise ValueError("check_terminology needs a text")
        text = (
            "Check the passage below against the Dictionary of Applied "
            "Machine Learning.\n\n"
            "For every machine-learning term it uses, call search_terms or "
            "lookup_term and compare the passage's usage with the published "
            "entry. Report, per finding: the sentence, the entry it "
            "conflicts with, and the smallest rewrite that fixes it. The "
            "dictionary's own rules are that one word names one concept and "
            "one symbol one meaning ('model' is the hypothesis space, never "
            "the trained predictor), that a claim about generalization names "
            "what it quantifies over, and that a property fits its object (a "
            "hypothesis space has a size, a hypothesis does not). Report "
            "nothing where the passage and the entry agree.\n\n"
            f"---\n{text_in}\n---")
    else:
        raise ValueError(f"no such prompt: {name}")
    return types.GetPromptResult(
        messages=[types.PromptMessage(
            role="user", content=types.TextContent(type="text", text=text))])


@server.list_tools()
async def list_tools():
    # Every argument carries a description, and every tool an annotation
    # block: an agent picks a tool from the schema alone, without reading
    # this file. All six only read the published terms.json, so none of
    # them is destructive and each is idempotent; the data is the closed
    # set of published terms, so none reaches an open world.
    READ_ONLY = types.ToolAnnotations(readOnlyHint=True,
                                      destructiveHint=False,
                                      idempotentHint=True,
                                      openWorldHint=False)
    TERM_ARG = {
        "type": "string",
        "description": "A term, given either as its key (the lowercase "
                       "one-word identifier, e.g. 'erm', 'gradientdescent') "
                       "or as its display name (e.g. 'empirical risk "
                       "minimization'). Matching is case-insensitive and "
                       "tolerates small differences in spelling; an input "
                       "that resembles no published term returns a message "
                       "saying so rather than a wrong entry.",
    }
    return [
        types.Tool(
            name="list_all_terms",
            title="List every term",
            description="List every term of the Dictionary of Applied "
                        "Machine Learning, one per line, as its display "
                        "name followed by its key. Takes no arguments. Use "
                        "it to find the key for a term before calling one "
                        "of the tools that takes one.",
            annotations=READ_ONLY,
            inputSchema={"type": "object", "properties": {},
                         "additionalProperties": False}),
        types.Tool(
            name="lookup_term",
            title="Read one entry",
            description="The full dictionary entry for one term: its "
                        "abstract, its definition, the works it cites and "
                        "its cross-references. Use it when a specific term "
                        "is already known; use search_terms when it is not.",
            annotations=READ_ONLY,
            inputSchema={"type": "object",
                         "properties": {"term": TERM_ARG},
                         "required": ["term"],
                         "additionalProperties": False}),
        types.Tool(
            name="search_terms",
            title="Search the dictionary",
            description="Search the term names, abstracts and definitions "
                        "for a keyword or phrase and return the best "
                        "matches, each with its abstract. Use it when the "
                        "right term is not known in advance.",
            annotations=READ_ONLY,
            inputSchema={"type": "object",
                         "properties": {
                             "query": {
                                 "type": "string",
                                 "description": "The words to search for, "
                                                "e.g. 'overfitting' or "
                                                "'gradient step size'. "
                                                "Matching is "
                                                "case-insensitive; a term "
                                                "whose name contains the "
                                                "query ranks above one "
                                                "where only the definition "
                                                "does.",
                                 "minLength": 1},
                             "limit": {
                                 "type": "integer",
                                 "description": "How many matches to "
                                                "return, best first. "
                                                "Defaults to 8.",
                                 "default": 8,
                                 "minimum": 1,
                                 "maximum": 50}},
                         "required": ["query"],
                         "additionalProperties": False}),
        types.Tool(
            name="get_related_terms",
            title="Follow the cross-references",
            description="The terms one entry cross-references, its See-also "
                        "list, each with its abstract. Use it to widen a "
                        "topic by one step from a term already in hand.",
            annotations=READ_ONLY,
            inputSchema={"type": "object",
                         "properties": {"term": TERM_ARG},
                         "required": ["term"],
                         "additionalProperties": False}),
        types.Tool(
            name="list_learning_paths",
            title="List the reading orders",
            description="The author's curated reading orders through the "
                        "dictionary: one per topic (how ChatGPT works, AI "
                        "foundations, explainable and trustworthy AI, "
                        "mathematics of AI, ...), each with its audience "
                        "and its terms in the order to read them. Takes no "
                        "arguments. Use when someone asks what to learn, "
                        "read, or teach about a topic, or how to structure "
                        "a course or seminar, so the answer follows the "
                        "author's order instead of an improvised one.",
            annotations=READ_ONLY,
            inputSchema={"type": "object", "properties": {},
                         "additionalProperties": False}),
        types.Tool(
            name="get_learning_path",
            title="Read one reading order",
            description="One reading order with the abstract of every term "
                        "in it, in the order to read them. Give either "
                        "`topic` or `terms`; giving neither returns the "
                        "list of available reading orders.",
            annotations=READ_ONLY,
            inputSchema={"type": "object",
                         "properties": {
                             "topic": {
                                 "type": "string",
                                 "description": "Which reading order to "
                                                "return: a path id "
                                                "(e.g. 'llm', 'grundlagen', "
                                                "'mathematik') or words "
                                                "from its title or its "
                                                "audience note. Matching is "
                                                "case-insensitive.",
                                 "minLength": 1},
                             "terms": {
                                 "type": "array",
                                 "description": "An explicit reading order "
                                                "instead of a curated one: "
                                                "term keys or display "
                                                "names, kept in the given "
                                                "order. This is the form a "
                                                "selection on "
                                                "alexjung.at/baukasten/ "
                                                "takes, whose URL fragment "
                                                "reads "
                                                "'#terms=llm,transformer'.",
                                 "items": {"type": "string"},
                                 "minItems": 1}},
                         "additionalProperties": False}),
    ]


@server.call_tool()
async def call_tool(name, args):
    doc = load_terms()
    if name == "list_all_terms":
        text = "\n".join(f"- {t['name']}  (key: {t['key']})"
                         for t in doc["terms"])
    elif name == "lookup_term":
        t, exact = resolve_detail(doc, args["term"])
        if not t:
            text = f"No term matching {args['term']!r}."
        elif exact:
            text = fmt(t)
        else:
            text = (f"No entry is published under {args['term']!r}. The "
                    f"closest published entry is {t['name']!r}, shown "
                    f"below; it may not be the term that was asked for.\n\n"
                    + fmt(t))
    elif name == "search_terms":
        q = args["query"].lower()
        limit = int(args.get("limit", 8))
        scored = []
        for t in doc["terms"]:
            hay = " ".join([t["name"], t.get("abstract", ""),
                            t.get("description", "")]).lower()
            s = 3 * (q in t["name"].lower()) + (q in hay) \
                + SequenceMatcher(None, q, t["name"].lower()).ratio()
            if s > 0.4:
                scored.append((s, t))
        scored.sort(key=lambda p: -p[0])
        text = "\n\n".join(fmt(t, full=False) for _, t in scored[:limit]) \
            or f"No matches for {args['query']!r}."
    elif name == "get_related_terms":
        t, exact = resolve_detail(doc, args["term"])
        if not t:
            text = f"No term matching {args['term']!r}."
        else:
            terms = by_key(doc)
            out = []
            for k in t.get("see_also", []):
                r = terms.get(k)
                out.append(f"- {r['name']} (key: {k}): "
                           f"{r.get('abstract', '')[:300]}" if r
                           else f"- {k} (not in the published set)")
            head = ("" if exact else
                    f"No entry is published under {args['term']!r}; "
                    f"showing the closest published entry instead.\n")
            text = head + f"Terms related to {t['name']}:\n" + "\n".join(out)
    elif name == "list_learning_paths":
        paths = doc.get("paths", [])
        if not paths:
            text = "The published terms.json carries no reading orders yet."
        else:
            text = "Curated reading orders (Seminar-Baukasten):\n" + "\n".join(
                f"- {p.get('topic') or p['title']} (id: {p['id']}; "
                f"{p.get('audience', '')}): "
                + ", ".join(t["key"] for t in p.get("terms", []))
                for p in paths)
    elif name == "get_learning_path":
        text = learning_path_text(doc, args.get("topic"), args.get("terms"))
    else:
        text = f"Unknown tool {name!r}."
    return [types.TextContent(type="text", text=text)]


def fmt_path(path, doc):
    """One reading order as Markdown: the topic, the audience, then every
    term in order with its abstract and link."""
    terms = by_key(doc)
    lines = [f"# {path.get('topic') or path['title']}",
             f"Audience: {path.get('audience', '')}",
             f"Seminar-Baukasten: https://alexjung.at/baukasten/#terms="
             + ",".join(t["key"] for t in path.get("terms", [])), ""]
    for i, entry in enumerate(path.get("terms", []), 1):
        t = terms.get(entry["key"])
        abstract = (t or {}).get("abstract") or (t or {}).get("description", "")
        lines.append(f"{i}. **{entry.get('name', entry['key'])}** "
                     f"(key: {entry['key']}) — {abstract[:400]}\n   {entry['url']}")
    return "\n".join(lines)


def learning_path_text(doc, topic=None, term_list=None):
    """The answer of get_learning_path: a curated path by topic, or the
    entries for an explicit list of terms, in the order given."""
    if term_list:
        found, missing = [], []
        for name in term_list:
            t = resolve(doc, str(name))
            (found if t else missing).append(t or name)
        path = {"id": "selection", "title": "Selected terms", "topic": "Selected terms",
                "audience": "as selected", "terms": [
                    {"key": t["key"], "name": t["name"], "url": t["url"]}
                    for t in found if isinstance(t, dict)]}
        text = fmt_path(path, doc)
        if missing:
            text += "\n\nNot in the published set: " + ", ".join(map(str, missing))
        return text
    paths = doc.get("paths", [])
    if not paths:
        return "The published terms.json carries no reading orders yet."
    q = (topic or "").lower().strip()
    if not q:
        return ("Name a topic. Available: "
                + "; ".join(f"{p['id']} ({p.get('topic') or p['title']})" for p in paths))
    # A bare similarity score must not qualify a path, only rank one. The
    # curated orders are the Baukasten sections, so a topic the author has
    # not curated (clustering, say) matches none of them -- but
    # SequenceMatcher put "clustering" at 0.438 against "Reinforcement
    # Learning" on their shared letters, over the old 0.4 floor, and the tool
    # answered a clustering question with the RL reading order. A wrong
    # reading order reads as authoritative, so acceptance now needs the id,
    # a containment hit, or a ratio high enough to be a spelling variant.
    best, best_score, best_hit = None, 0.0, False
    for p in paths:
        hay = " ".join([p["id"], p["title"], p.get("topic", ""), p.get("audience", "")]).lower()
        ratio = SequenceMatcher(
            None, q, (p.get("topic") or p["title"]).lower()).ratio()
        score = 3 * (q == p["id"]) + 2 * (q in hay) + ratio
        if score > best_score:
            best, best_score = p, score
            best_hit = q == p["id"] or q in hay or ratio >= 0.65
    if best is None or not best_hit:
        return ("No reading order matches "
                f"{topic!r}. Available: "
                + "; ".join(f"{p['id']} ({p.get('topic') or p['title']})" for p in paths))
    return fmt_path(best, doc)


async def main():
    """stdio: the client owns the process and speaks over its pipes."""
    async with mcp.server.stdio.stdio_server() as (read, write):
        await server.run(read, write,
                         server.create_initialization_options())


def http_app():
    """The same server as an ASGI app, mounted at /mcp.

    Stateless: every request stands on its own, with no Mcp-Session-Id to
    keep. The tools here only read a cached copy of terms.json, so there is
    no session state worth carrying, and a stateless endpoint survives a
    restart of this process without stranding a client mid-session.
    """
    from mcp.server.streamable_http_manager import StreamableHTTPSessionManager
    from starlette.applications import Starlette
    from starlette.routing import Mount
    from starlette.responses import PlainTextResponse
    from starlette.routing import Route

    manager = StreamableHTTPSessionManager(app=server, stateless=True)

    async def handle(scope, receive, send):
        await manager.handle_request(scope, receive, send)

    async def health(_request):
        doc = load_terms()
        return PlainTextResponse(f"ok {len(by_key(doc))} terms\n")

    @contextlib.asynccontextmanager
    async def lifespan(_app):
        async with manager.run():
            yield

    # The manager is mounted as the catch-all, after /healthz: mounting it
    # at "/mcp" makes Starlette answer a POST to the bare /mcp with a 307
    # to /mcp/ (a client that does not re-POST sees nothing), and turning
    # redirect_slashes off makes that same request a 404 instead. nginx
    # proxies only /mcp through to this app, so the catch-all is scoped
    # there in production and accepts /mcp locally.
    return Starlette(routes=[Route("/healthz", health), Mount("/", handle)],
                     lifespan=lifespan)


def selftest():
    """Pin how a term is resolved, with no network and no MCP runtime.

    The cases that matter are the two kinds of inexact query: a key that
    is not published (must be reported as a nearest match, never served
    silently) and a display name written without its parenthetical
    abbreviation (must be served as the term asked for).
    """
    doc = load_terms()
    cases = [("pca", "pca", True),
             ("PCA", "pca", True),
             ("principal component analysis", "pca", True),
             ("gradient descent", "gd", True),
             ("gradient", "gradient", True),
             ("k-means", "kmeans", True),
             ("linear regression", "linreg", True),
             ("stochastic gradient descent", "stochGD", True),
             ("spca", "pca", False),          # a draft: nearest, not the term
             ("privprot", None, False),
             ("zzzznothing", None, False)]
    bad = 0
    for q, want_key, want_exact in cases:
        rec, exact = resolve_detail(doc, q)
        got = rec["key"] if rec else None
        ok = exact == want_exact and (want_key is None or got == want_key)
        bad += not ok
        print(f"  {'ok ' if ok else 'BAD'} {q!r:32} -> {got!r:14} "
              f"exact={exact}" + ("" if ok else
              f"   want {want_key!r} exact={want_exact}"))
    print(f"\n{len(cases) - bad}/{len(cases)} resolution case(s) as intended")
    return 1 if bad else 0


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--http", action="store_true",
                    help="serve streamable HTTP instead of stdio")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=8777)
    ap.add_argument("--selftest", action="store_true",
                    help="pin term resolution and exit")
    args = ap.parse_args()
    if args.selftest:
        raise SystemExit(selftest())
    if args.http:
        import uvicorn
        uvicorn.run(http_app(), host=args.host, port=args.port,
                    log_level="info")
    else:
        asyncio.run(main())
