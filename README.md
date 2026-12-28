# DOCX Review MCP

A lossless `.docx` Track Changes and Word Comments toolkit written in [Blood](https://github.com/anomalyco/blood) (`v0.0.25`). It pairs a local `stdio` Model Context Protocol (MCP) server for AI-assisted Word document review with a native desktop Track Changes diff viewer.

Every write operation preserves the compressed payload and compression method of each untouched ZIP entry, patches `word/document.xml` and comment parts via exact byte-span splicing, and refuses to overwrite input files or cross protected structures such as Zotero citations, complex fields, bookmarks, drawings, equations, or existing revisions.

## Repository Layout

```text
.
├── mcp/                    # Local stdio MCP server (docx-mcp) + Blood & Node tests
├── ui/                     # Native desktop Track Changes diff viewer (docx-ui)
└── docs/
    └── OOXML_INVARIANTS.md # OOXML & Word Track Changes compatibility invariants
```

- **[`mcp/README.md`](mcp/README.md)** — MCP server build, tests, tool reference, stdio registration, and error handling.
- **[`ui/README.md`](ui/README.md)** — Desktop diff viewer build, controls, and Linux graphics setup.
- **[`docs/OOXML_INVARIANTS.md`](docs/OOXML_INVARIANTS.md)** — WordprocessingML invariants enforced by `mcp/` and `ui/`.

## Prerequisites

- Install [Blood v0.0.25](https://github.com/anomalyco/blood/releases/tag/v0.0.25). Linux builds require Clang 16 or newer. Add Blood to `PATH`:
  ```sh
  export PATH="$HOME/.blood/bin:$PATH"
  blood --version
  ```
- **Node.js** (18+) to run the end-to-end `stdio` JSON-RPC 2.0 test suite in `mcp/`.
- **Optional (Linux GUI):** `wgpu-native` v29 headers/libraries installed under `/usr/local` for GPU-accelerated window rendering in `ui/` (headless tests and builds work without it; see [`ui/README.md`](ui/README.md)).

## Quick Start

### Build and Test the MCP Server (`mcp/`)

```sh
cd mcp
blood pkg fetch
blood build -o docx-mcp
blood check && blood lint
blood test

npm ci
node --test test_stdio_mcp.mjs
```

### Build and Test the Diff Viewer (`ui/`)

```sh
cd ui
blood pkg fetch
blood test
blood check && blood lint
blood build -o docx-ui

# Launch with built-in synthetic sample or a real .docx file
./docx-ui
./docx-ui path/to/reviewed.docx
```

## Local `stdio` MCP Registration

Register the built `mcp/docx-mcp` binary as a local `stdio` MCP server in any MCP-compatible client:

- **Command:** `/path/to/docx-review-mcp/mcp/docx-mcp`
- **Transport:** `stdio`
- **Args:** *(none)*

Example client configuration:

```json
{
  "mcpServers": {
    "docx-mcp": {
      "command": "/path/to/docx-review-mcp/mcp/docx-mcp",
      "args": []
    }
  }
}
```

## Word Review and Feedback Workflow

`docx-mcp` is designed for iterative, non-destructive review rounds between an AI assistant and a human author working in Microsoft Word:

1. **Inspect the document** — Call `docx_outline` to see headings, paragraph counts, bookmarks, Zotero fields, and existing revisions, then read target sections with `docx_read` (which renders protected elements as opaque `⟦...⟧` barrier placeholders).
2. **Propose edits and comments to a new file** — Call `docx_suggest_changes` to emit native Word Track Changes (`w:del` / `w:ins`) and `docx_add_comments` to attach anchored comments or threaded replies. Always use a consistent `author` name (for example, `"Editorial Assistant"`) and write to a new `output_path` (for example, `manuscript-r1.docx`).
3. **Validate before handoff** — Call `docx_validate` on `manuscript-r1.docx` to verify ZIP CRCs/sizes, required OPC parts, XML well-formedness, unique `w:id`s, balanced complex fields, intact Zotero fields, and `REF` bookmark targets.
4. **Preview or review in Microsoft Word** — Optionally inspect the diff locally with `./docx-ui manuscript-r1.docx`, then open `manuscript-r1.docx` in Word to accept/reject Track Changes, edit prose, and reply to or add comments. Save the reviewed copy as `manuscript-r1-reviewed.docx`.
5. **Read back Word feedback** — Call `docx_read_feedback` with `path: "manuscript-r1-reviewed.docx"`, `previous_path: "manuscript-r1.docx"`, and `agent_author: "Editorial Assistant"`. The server summarizes comment threads, separates human comments from agent threads, lists remaining open Track Changes, and classifies each prior Track Change as `pending`, `accepted`, `rejected`, or `modified`.
6. **Iterate cleanly** — Update or revert your own open Track Changes with `docx_update_change`, reply to or edit your own comments with `docx_add_comments` / `docx_edit_comment`, and write the next revision to `manuscript-r2.docx`, followed by `docx_validate`.

## Native Diff Viewer (`ui/`)

`docx-ui` opens a `.docx` file and displays its Track Changes in a dark-mode split-pane window:

- **Sidebar** listing every extracted change with paragraph index, author, change type (`REPLACE`, `DEL`, `INS`), and a short preview.
- **`Focused` view** showing `BEFORE`, `AFTER`, and a `SIMPLE PREVIEW` with surrounding paragraph context.
- **`All` view** stacking all changes in one scrollable feed.
- **Navigation** via `Prev`/`Next` buttons, `Up`/`Down` arrow keys, and `Escape` to quit.

See [`ui/README.md`](ui/README.md) for full details.

## Current Limits

- **Top-level body paragraphs only:** `docx_read`, `docx_suggest_changes`, `docx_list_changes`, `docx_update_change`, and comment anchoring operate on top-level paragraphs in the main document body. Tables, headers, footers, footnotes, endnotes, and textboxes are not edited.
- **Protected inline barriers:** Edits cannot cross fields (`w:fldChar`, `w:fldSimple`), Zotero citations/bibliographies, bookmarks, comments, existing tracked revisions, drawings, equations (`m:oMath`), footnote/endnote references, `w:customXml`, or runs with formatting revisions (`w:rPrChange`).
- **Transitional OOXML with `w:` prefix only:** OOXML Strict packages (`http://purl.oclc.org/ooxml/`) and documents binding WordprocessingML to a prefix other than `w` are rejected cleanly.
- **Author-scoped mutations:** `docx_update_change` and `docx_edit_comment` only modify or revert revisions/comments owned by the matching `author`.
- **Read-only diff UI:** `docx-ui` is a viewer only (accept/reject and saving are performed in Word or via `docx-mcp`). It extracts text and move revisions (`w:del`, `w:ins`, `w:moveFrom`, `w:moveTo`) and reports formatting/structural revisions (`w:rPrChange`, `w:pPrChange`, etc.) as a summary count rather than rendering them inline.
