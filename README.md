# DCC Buddy for Word

<picture>
  <source media="(max-width: 540px) and (prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/word/icon-dark.svg" width="32" height="32">
  <source media="(max-width: 540px)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/word/icon-light.svg" width="32" height="32">
  <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/word/lockup-dark.svg">
  <img src="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/word/lockup-light.svg" alt="DCC Buddy for Word" width="600">
</picture>

Word adapter for the DCC-MCP ecosystem — thin application layer over
[dcc-mcp-office](https://github.com/dcc-mcp/dcc-mcp-office).

**Status: v0.1.2 — headless compile path live.** Word IR → Open XML compile →
read-back verification runs end to end with **no Word installation**, and the
gate runs headless in CI. Field/TOC refresh, document reflow and
track-changes inspection are `host_limited`: declared, graded, and never
claimed as verified.

> The old blocker note ("blocked on the `dcc-mcp-office` M1 release") is
> **stale and removed**. `dcc-mcp-office` shipped M1 in v0.2.0 (2026-08-16)
> and has since released newer versions; the Word IR (`crates/office-ir`, `pub mod word`,
> proposal §13.3) and the `WordBackend.cs` COM backend have been present
> since then. The three placeholder repos stalled on an unreviewed blocker
> note, not on a technical wall.

<!-- dcc-mcp-coverage-pointer:start -->
<!-- Generated from dcc-mcp-catalog.yml by scripts/generate_adapter_pointer.py in dcc-mcp/dcc-mcp-core. Do not edit by hand. -->
## Part of the DCC Buddy host matrix

**dcc-mcp-word** — Word adapter for DCC Buddy — headless Word IR to DOCX compile with
read-back verification over the dcc-mcp-office runtime.

It is one of **49 host adapters** in the DCC Buddy catalog. Every adapter speaks the
same MCP protocol and builds on the same core runtime contract; each one exposes the
tools its own host needs on top of that.

- [All host adapters and install metadata](https://dcc-mcp.github.io/ecosystem)
- [Host matrix on the core README](https://github.com/dcc-mcp/dcc-mcp-core#readme)
- [Showcase](https://dcc-mcp.github.io/showcase)

This block is generated from the catalog entry in
[`dcc-mcp-catalog.yml`](https://github.com/dcc-mcp/dcc-mcp-core/blob/main/dcc-mcp-catalog.yml).
Re-run the generator after changing the catalog.
<!-- dcc-mcp-coverage-pointer:end -->

## Capabilities

| Capability | Grade | Meaning |
|---|---|---|
| `word.document.compile` | `verified` | Word IR → DOCX, headless, CI-green |
| `word.document.read_back` | `verified` | Reopen the artifact; compare every paragraph and table cell |
| `word.paragraphs.write`, `word.lists.write`, `word.tables.write` | `verified` | Structured content writes |
| `word.headers_footers.write`, `word.fields.write` | `verified` | Per-section headers/footers; real Word field instructions |
| `word.fields.update`, `word.toc.rebuild` | `host_limited` | Word computes field results — needs the desktop app |
| `word.document.reflow`, `word.track_changes.inspect` | `host_limited` | Needs the Word COM object model |
| `word.content_controls.fill`, `word.figures.inline` | `unimplemented` | Parsed and validated by the IR, not emitted by the writer |

Run `dcc-mcp-word capabilities` for the machine-readable report, or
`dcc-mcp-word preflight` for the per-machine self-check.

## Install

<p>
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/word/icon-dark.svg">
    <img src="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/word/icon-light.svg" width="32" height="32" alt="" align="middle">
  </picture>
  Use <code>dcc-mcp-word serve</code> to expose the skill packs. Headless compilation and read-back require no desktop Word add-in.
</p>

The official `dccmcp` CLI (also available under the compatibility name
`dcc-mcp-cli`) from the
[DCC Buddy CLI distribution](https://github.com/dcc-mcp/dcc-mcp-cli) is the
standard installation and activation path. Resolve and install `dcc-mcp-word`
from the official release catalog:

```bash
dccmcp dcc-types
dccmcp install --dcc-type word --json             # review the SHA-256-verified plan
dccmcp install --dcc-type word --execute --json   # execute after consent
```

Pass `--python <path>` if you want the adapter installed into a specific
Python interpreter. The two bundled skills — `word-document` (compile,
validate, and inspect documents) and `word-capabilities` (grading report and
host preflight) — ship inside the wheel and require no separate marketplace
install.

Use `marketplace` only if you want optional community skill packages for Word:

```bash
dccmcp marketplace search --dcc word
dccmcp marketplace install <package-name> --dcc word
```

For Python-only or host-side environments that do not use the shared CLI,
the wheel remains available as a supplement:

```bash
pip install dcc-mcp-word              # adapter only (stdlib + dcc-mcp-core)
pip install "dcc-mcp-word[headless]"  # + python-docx, for the compile path
```

`python-docx` is an **opt-in extra**, matching how `dcc-mcp-excel` treats
`openpyxl`: importing the package never pulls it, so the adapter stays
installable inside DCCs that pin their own version. A test enforces this
(`tests/test_runtime_purity.py`).

## Enable

Installing the package stages files only — it does **not** start a live
session. Start the adapter server (for example `dcc-mcp-word serve`, or your
host sidecar) so it registers in the shared FileRegistry, then verify and
activate it through the shared CLI:

```bash
dccmcp doctor
dccmcp list
dccmcp wait-ready --dcc-type word
dccmcp reload-skills --dcc-type word
```

`doctor` reports CLI/server defaults and registry diagnostics, `list` confirms
the live `word` instance is registered, `wait-ready --dcc-type word` waits
until the instance reports readiness, and `reload-skills --dcc-type word`
re-scans skill paths after adding optional community skills. Once ready, list
or search callable tools with `dccmcp search --dcc-type word`.

For local adapter self-checks without a running gateway or registry:

```bash
dcc-mcp-word capabilities
dcc-mcp-word preflight
```

`capabilities` prints the machine-readable grading report. `preflight`
checks the host matrix and exits non-zero when a required component is
missing. Host-limited features need desktop Word and the optional Office
host sidecar; the headless compile path does not.

## Quick start

```bash
# 1. a Word IR envelope (office-ir/1.0, kind: word)
cat > call-sheet.json <<'JSON'
{
  "schema_version": "office-ir/1.0",
  "kind": "word",
  "document_id": "fpt:call-sheet-2026-10-07",
  "metadata": {"title": "Call sheet — 2026-10-07", "author": "pipeline"},
  "document": {
    "sections": [{"title": "Schedule", "paragraphs": [{"text": "Call 07:00"}]}],
    "tables": [{"header": true, "rows": [["Shot", "Status"], ["sh010", "ip"]]}],
    "footers": [{"section_index": 0, "text": "Page"}],
    "fields": [{"kind": "toc"}, {"kind": "page"}]
  }
}
JSON

# 2. compile + read back
python -m dcc_mcp_word.skills.word-document.scripts.generate_document \
  --input call-sheet.json --out output
```

The script prints JSON: artifact path, read-back verdict (paragraphs and
cells checked, mismatches), validation checks and warnings.

## Input contract

The adapter mirrors the Rust `dcc-mcp-office-ir` word schema 1:1 — styles,
sections, paragraphs, lists, tables, figures, content controls,
headers/footers, fields and review policy. See
[`src/dcc_mcp_word/word_ir.py`](src/dcc_mcp_word/word_ir.py) for the
annotated contract, or `word-document/SKILL.md` for the agent-facing guide.

## The honest boundary

python-docx writes a valid DOCX but has **no layout engine**. That is why the
two halves of `word.document.reflow` are graded separately:

- *Compiling* (IR → DOCX) is headless and `verified`.
- *Reflowing, re-paginating, and refreshing field results* needs Word, and is
  `host_limited`.

A `TOC` field is written as a real field instruction. Its entries require a
field refresh in Word; opening the document alone does not establish that they
were refreshed. In the recorded COM example, the TOC shows its placeholder
before `Fields.Update()` and `Schedule→1, Safety→2` afterward. See
[`examples/com-verification.json`](examples/com-verification.json). This record
does not establish the Word version or verify the adapter's host-limited path.

## Test

```bash
pip install -e ".[dev]"
pytest
ruff check src tests
```

The headless gate must stay green **without Word installed** — that is the
proof the adapter does not depend on a desktop Word installation.

## Upstream

- `dcc-mcp-office` — protocol, IR, C# COM runtime, jobs, security policy
- `dcc-mcp-core` — gateway, skills runtime, sidecar lifecycle

## License

MIT
