# `docx-mcp` — Lossless `.docx` MCP Server

A local `stdio` Model Context Protocol (MCP) server written in Blood (`v0.0.25`) that inspects `.docx` manuscripts, writes native Microsoft Word Track Changes (`w:del` / `w:ins`) and Word Comments, reads back human review feedback across document versions, and validates `.docx` archives—without modifying input files in place or corrupting untouched ZIP entries, XML namespaces, bookmarks, or Zotero fields.

See [`../docs/OOXML_INVARIANTS.md`](../docs/OOXML_INVARIANTS.md) for the full set of OOXML and Word-compatibility invariants enforced by this server.

## Prerequisites

- Install [Blood v0.0.25](https://github.com/anomalyco/blood/releases/tag/v0.0.25). Linux builds require Clang 16 or newer. Add Blood to `PATH`:
  ```sh
  export PATH="$HOME/.blood/bin:$PATH"
  blood --version
  ```
- **Node.js** (18+) to run the end-to-end `stdio` JSON-RPC 2.0 test suite (`test_stdio_mcp.mjs`).

## Build, Check, and Test

Run all commands from the `mcp/` directory:

```sh
export PATH="$HOME/.blood/bin:$PATH"

# Fetch the locked dependencies
blood pkg fetch

# Build the native MCP binary
blood build -o docx-mcp

# Type-check and lint
blood check && blood lint

# Run Blood unit tests
blood test

# Install Node dev dependency (adm-zip) and run the end-to-end stdio test suite
npm ci
node --test test_stdio_mcp.mjs
```

`test_stdio_mcp.mjs` spawns `./docx-mcp` over `stdio`, builds synthetic `.docx` fixtures in a temporary directory, and exercises all 10 MCP tools end-to-end over JSON-RPC 2.0.

## Local `stdio` Registration

Register the compiled binary as a local `stdio` MCP server in your MCP client:

- **Command:** `/path/to/docx-review-mcp/mcp/docx-mcp`
- **Transport:** `stdio`
- **Args:** *(none)*

Example JSON configuration:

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

## Available MCP Tools

| Tool | Description | Arguments |
| --- | --- | --- |
| `docx_outline` | Inspect headings, paragraph count, bookmarks, Zotero fields, and existing tracked revisions. | `path` (string, required): Input `.docx` path. |
| `docx_read` | Read top-level body paragraphs with opaque `⟦...⟧` barrier placeholders for protected inline elements (fields, bookmarks, comments, revisions, drawings, math). | `path` (string, required); `start_p` (integer ≥ 0, optional, default `0`); `end_p` (integer ≥ 0, optional, default `min(paragraph_count - 1, start_p + 49)`). |
| `docx_suggest_changes` | Apply exact byte-span Word Track Changes (`w:del`/`w:ins`) to a copy of a `.docx` file while preserving untouched ZIP entries, namespaces, Zotero fields, and bookmarks. Never overwrites `path`. | `path` (string, required); `output_path` (string, required, must differ from `path`); `author` (string, required); `changes` (non-empty array of `{ paragraph_index, before, after }`, required). |
| `docx_validate` | Validate ZIP CRC-32/sizes, required OPC parts, XML well-formedness, unique `w:id` values, balanced `w:fldChar` fields, intact Zotero fields, and `REF` bookmark targets. | `path` (string, required): `.docx` path to validate. |
| `docx_read_comments` | Read all Word comments with author, date, text, threading (`parent_id`), resolved status (`done`), paragraph index, and anchor text. | `path` (string, required): Input `.docx` path. |
| `docx_add_comments` | Add anchored Word comments and/or threaded replies to a copy of a `.docx` file (creating `word/comments.xml`, `[Content_Types].xml` override, and `.rels` entry if absent). | `path`, `output_path`, `author` (strings, required); `comments` (non-empty array of `{ paragraph_index?, anchor_text?, reply_to_comment_id?, text }`, required). |
| `docx_edit_comment` | Replace text or delete an existing Word comment owned by `author` in a copy of a `.docx` file. | `path`, `output_path`, `comment_id`, `author` (strings, required); `action` (`"replace"` \| `"delete"`, required); `new_text` (string, optional, required for `"replace"`). |
| `docx_list_changes` | List open top-level Word Track Changes (pairing adjacent `w:del`/`w:ins` into `replace` entries) with `change_id`, `author`, `date`, `before`, and `after` text. | `path` (string, required): Input `.docx` path. |
| `docx_update_change` | Replace the `after` text or revert an existing Word Track Change owned by `author` in a copy of a `.docx` file. | `path`, `output_path`, `change_id`, `author` (strings, required); `action` (`"replace"` \| `"revert"`, required); `new_after` (string, optional; empty string converts a replace into a delete). |
| `docx_read_feedback` | Summarize comment threads, user comments, open Track Changes, and (when `previous_path` is provided) dispositions of prior Track Changes (`pending`, `accepted`, `rejected`, `modified`, `unknown`). | `path` (string, required); `previous_path` (string, optional); `agent_author` (string, optional). |

## Word Review and Feedback Workflow

A typical multi-round review loop using synthetic paths:

1. **Survey and read**
   - Call `docx_outline` on `manuscript.docx`.
   - Call `docx_read` in windows (for example, `start_p: 0, end_p: 49`) to inspect paragraph text and locate any `⟦...⟧` barrier placeholders.
2. **Write Track Changes and comments**
   - Call `docx_suggest_changes` with `path: "manuscript.docx"`, `output_path: "manuscript-r1.docx"`, `author: "AI Reviewer"`, and exact `{ paragraph_index, before, after }` entries.
   - Optionally call `docx_add_comments` to explain non-obvious edits or raise questions, writing to a new output file (or chaining onto `manuscript-r1-comments.docx`).
3. **Validate**
   - Call `docx_validate` on the output `.docx` before handing it to a human reviewer.
4. **Review in Microsoft Word**
   - The human reviewer opens `manuscript-r1.docx` in Word, accepts or rejects Track Changes, edits text, and replies to or adds comments, saving the result as `manuscript-r1-reviewed.docx`.
5. **Ingest feedback and revise**
   - Call `docx_read_feedback` with:
     ```json
     {
       "path": "manuscript-r1-reviewed.docx",
       "previous_path": "manuscript-r1.docx",
       "agent_author": "AI Reviewer"
     }
     ```
   - Inspect `agent_comment_threads`, `user_comments`, `open_agent_changes`, `open_user_changes`, and `previous_change_dispositions` (`pending`, `accepted`, `rejected`, `modified`, `unknown`).
   - Treat `unknown` as a request for manual review. A rewritten paragraph or a removed change inside an open parent revision can leave too little evidence to infer the outcome.
   - Use `docx_update_change` to adjust or revert open changes owned by `"AI Reviewer"`, `docx_edit_comment` to update or remove owned comments, and `docx_add_comments` (with `reply_to_comment_id`) to reply to threads.
   - Write to `manuscript-r2.docx` and verify with `docx_validate`.

## Safety Model and Error Handling

- **Non-destructive writes:** Every mutating tool requires `output_path` to differ from `path` and uses exclusive file creation so existing files are never silently overwritten (`overwrite_refused`).
- **Byte-span splicing:** Only the targeted XML spans are rewritten; the compressed payload and method of each untouched ZIP entry are preserved. ZIP metadata such as timestamps, extra fields, and entry comments may change.
- **Pre- and post-patch validation:** Outputs are validated before being finalized (`post_patch_validation_failed`).
- **Comment validation:** Comment writes check the input comment parts, references, and relationships before patching. Invalid input is reported as an input error.
- **Structured error codes:** Invalid or unsafe requests fail cleanly with descriptive codes including:
  - `overwrite_refused` — `output_path` matches `path` or already exists.
  - `barrier_crossing` / `contains_protected_content` — Edit or anchor crosses a protected inline barrier (Zotero field, bookmark, comment range, existing revision, drawing, math, `w:customXml`, or `w:rPrChange`).
  - `ambiguous_match` / `not_found` — Target `before` or `anchor_text` matches multiple places or does not match within the paragraph.
  - `overlapping_changes` / `overlapping_comments` — Multiple requested spans overlap in the same paragraph.
  - `author_mismatch` — `docx_update_change` or `docx_edit_comment` targeted a revision or comment owned by a different author.
  - `has_replies` — Attempted to delete a comment that still has threaded replies.
  - `forbidden_control_char` — Replacement or comment text contains XML-illegal control characters.
  - `strict_ooxml_unsupported` / `unsupported_namespace` — Input uses OOXML Strict or binds WordprocessingML to a prefix other than `w`.

## Current Limits

- **Main body paragraphs only:** Reading, suggesting changes, listing/updating changes, and anchoring comments target top-level body paragraphs (`w:body/w:p`). Tables, headers, footers, footnotes, endnotes, and textboxes are not modified.
- **No edits across barriers:** Any text inside or spanning a `⟦...⟧` placeholder (fields, Zotero citations/bibliographies, bookmarks, comment anchors, existing tracked changes, drawings, equations, or formatting revisions) cannot be edited with `docx_suggest_changes`.
- **Single-author ownership checks:** `docx_update_change` and `docx_edit_comment` require `author` to match the existing revision/comment owner.
- **Transitional OOXML (`w:` prefix) only:** OOXML Strict documents and documents using non-`w` prefixes for WordprocessingML are rejected.
- **Author length limit:** Word requires `w:author` to be non-empty and at most 255 characters.
