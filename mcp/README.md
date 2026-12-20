# Dictionary of Applied ML — MCP server

Exposes [dictionaryofml.org](https://dictionaryofml.org) as a
[Model Context Protocol](https://modelcontextprotocol.io/) server, so AI
assistants can look up, search, and explore the dictionary's terms in
context. Content comes from the site's
[terms.json](https://dictionaryofml.org/terms.json) export, cached locally
for a day — the server always serves the latest published edition.

## Tools

| Tool | Description |
|---|---|
| `list_all_terms` | Every term (name and key) |
| `lookup_term` | Full entry by key or display name (fuzzy) |
| `search_terms` | Keyword search across names and definitions |
| `get_related_terms` | The entry's See-also cross-references, with abstracts |
| `list_learning_paths` | The author's curated reading orders (topic, audience, terms in order) behind the [Seminar-Baukasten](https://alexjung.at/baukasten/) |
| `get_learning_path` | One reading order by topic, or the entries for an explicit list of terms, in order |

## Prompts

A client lists these in its own prompt picker; each one fills itself from
the published export, so the model receives the entry text and not an
instruction to go and find it.

| Prompt | Arguments | What it asks for |
|---|---|---|
| `define_for_a_lecture` | `term`, optional `audience` | The entry explained for that audience, keeping its definition and notation, closing on where the method fails |
| `reading_path` | `topic` | A teaching outline built from the curated reading order for that topic |
| `check_terminology` | `text` | A passage checked against the entries: one word per concept, one meaning per symbol, properties that fit their object |

## Setup

The server carries its dependencies as inline script metadata
([PEP 723](https://peps.python.org/pep-0723/)), so with
[uv](https://docs.astral.sh/uv/) there is nothing to install: `uv run`
resolves them into an ephemeral environment.

```bash
uv run server.py              # stdio
```

Without uv:

```bash
pip install -r requirements.txt
python server.py
```

## Hosted endpoint

The server also runs on the site itself, so a remote client needs no local
install:

    https://dictionaryofml.org/mcp

Add that URL as a custom connector (claude.ai, and anything else that speaks
streamable HTTP). It is read-only and unauthenticated, serving the same
public `terms.json` as the pages.

To run it yourself over HTTP instead of stdio:

```bash
python server.py --http --host 127.0.0.1 --port 8777
```

## Local install (stdio)

**Claude Code**, from the published copy, with no checkout and no install:

```bash
claude mcp add --scope user dictionaryofml -- \
  uv run https://raw.githubusercontent.com/alexjungaalto/dictionaryofml/main/mcp/server.py
```

uv downloads the script, reads the inline metadata and runs it in an
ephemeral environment. The URL tracks `main`, so the client starts the
current version; point it at a tag or a local path to pin one. With a
checkout and uv installed:

```bash
claude mcp add --scope user dictionaryofml -- uv run /path/to/mcp/server.py
```

Without uv, after `pip install -r requirements.txt`:

```bash
claude mcp add --scope user dictionaryofml -- python /path/to/mcp/server.py
```

**VS Code (Copilot):** add to your MCP config file
(`~/Library/Application Support/Code/User/mcp.json` on macOS):

```json
{
  "servers": {
    "dictionaryofml": {
      "type": "stdio",
      "command": "uv",
      "args": ["run", "/path/to/mcp/server.py"]
    }
  }
}
```

Set `DICTML_TERMS_URL` to point the server at a different terms.json
(e.g. a local build).
