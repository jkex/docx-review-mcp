# OOXML & Word Track Changes Invariants

Reference rules distilled from Microsoft's official public implementations — [`dotnet/Open-XML-SDK`](https://github.com/dotnet/Open-XML-SDK) (`431ab05`), [`OfficeDev/Open-Xml-PowerTools`](https://github.com/OfficeDev/Open-Xml-PowerTools) (`5881422`), and [MS-OI29500](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/) / [MS-DOCX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/) — governing `mcp/` (`docx-mcp`) and `ui/` (`docx-ui`).

---

## 1. Core Architectural Rule: Lossless Byte-Span Patching

- **Edit original XML in place** via byte-span splicing; preserve all untouched compressed payloads and compression methods (`into_entries()` + `put_entry()`).
- **Never use `MarkupSimplifier` or `WmlComparer`-style rewrites on a write path:** `Open-Xml-PowerTools`'s `WmlComparer` strips bookmarks, comments, content controls, fields, and hyperlinks, and accepts existing revisions before comparing.
- **Preserve root `xmlns:*` and `mc:Ignorable` verbatim:** `Open-XML-SDK` fails validation if any prefix listed in `mc:Ignorable` lacks a matching `xmlns` declaration.

---

## 2. Revision Markup (`w:ins`, `w:del`, `w:moveFrom`, `w:moveTo`, `w:rPrChange`, `w:pPrChange`)

| Rule | Source | Implementation in `mcp/` / `ui/` |
|---|---|---|
| **No same-type nesting** | MS-OI29500 (`w:ins`, `w:del`) — Word-compatibility policy | While ECMA-376 schema allows nesting, desktop Word does not support `w:ins` inside `w:ins` or `w:del` inside `w:del`. Validator flags same-type nesting as a Word-compatibility error. Mixed nesting (`w:ins > w:del`) is valid and preserved in `ui/`'s revision stack. |
| **Revision `w:id` range & uniqueness** | MS-OI29500 (`ST_MarkupId`), Open-XML-SDK `schematrons.json` | Required non-negative signed 32-bit integer (`0..=2147483647`); **never `-1`** (Word rejects `-1`). Allocate strictly above all existing numeric `w:id`s (including `mc:Fallback`). Never renumber existing IDs because range ends pair by ID. |
| **`w:author` required & ≤ 255 chars** | MS-OI29500, Open-XML-SDK schema | Reject empty or `> 255`-character authors at the MCP boundary. |
| **`w:date` format** | `xsd:dateTime` / MS-DOCX | Emit UTC whole seconds: `YYYY-MM-DDTHH:MM:SSZ`. In `ui/`, prefer `w16du:dateUtc` when present because `w:date` is not guaranteed UTC. |
| **Deleted text & deleted field codes** | Open-XML-SDK `FieldCode` | Inside `<w:del>`, text must be `<w:delText>` (never `<w:t>`) and field codes must be `<w:delInstrText>` (never `<w:instrText>`). Validator rejects `<w:t>` and `<w:instrText>` inside `<w:del>`. |
| **No inline `w:customXml` inside revisions** | MS-OI29500 | Word fails to load a document with inline `w:customXml` inside `w:ins`, `w:del`, `w:moveFrom`, or `w:moveTo`. Treat `w:customXml` as an edit barrier. |
| **No revisions in `comments.xml`** | MS-OI29500 | Never emit tracked changes inside comment parts. |
| **Formatting revisions (`w:rPrChange`, `w:pPrChange`)** | `RevisionProcessor.cs` | Hold the complete **old** properties (not a delta). `mcp/` treats runs with `w:rPrChange` as protected barriers so splitting never destroys or duplicates formatting history; `ui/` counts unsupported formatting/structural revisions explicitly. |
| **Paragraph-mark revisions** | MS-OI29500 (`w:pPr/w:rPr/w:ins\|w:del`) | Mark paragraph splits/merges (not content deletion). Never treat them as body text revisions. |
| **Moves (`w:moveFrom` / `w:moveTo`)** | MS-OI29500 | Read and display moves in `ui/`; emit standard `w:del` + `w:ins` in `mcp/`. |

---

## 3. Run Splitting, Whitespace, and Barriers

- **Transparent (regenerable) elements:** `w:proofErr`, `w:lastRenderedPageBreak`, `w:rsid*` — safe to match across; only dropped inside a rewritten span.
- **Preserved formatting hints:** `w:noProof` inside `<w:rPr>` — preserved verbatim.
- **Explicit content elements:** `w:tab`, `w:br`, `w:cr`, `w:noBreakHyphen`, `w:softHyphen`, `w:sym` — never silently dropped; emitted with visible markers in `docx_read` and non-editable in `mcp/`.
- **Hard edit barriers:** `w:fldChar` complex fields, `w:fldSimple`, `ZOTERO_*` bookmarks, `w:bookmarkStart`/`w:bookmarkEnd`, `w:commentRangeStart`/`End`, `w:ins`/`w:del`/`w:moveFrom`/`w:moveTo`, `w:drawing`/`w:pict`/`mc:AlternateContent`, `m:oMath`/`m:oMathPara`, `w:footnoteReference`/`w:endnoteReference`, `w:customXml`, `w:rPrChange`.
- **`xml:space="preserve"`:** Always write `xml:space="preserve"` on every emitted `<w:t>` and `<w:delText>` (valid on `t`, `delText`, `instrText`, `delInstrText`; covers spaces, tabs, and newlines).
- **CDATA:** Append `.Cdata` tokens literally without entity-decoding so `<w:t><![CDATA[A &amp; B]]></w:t>` round-trips losslessly.

---

## 4. Complex Fields & Zotero Protection

- **Story-wide field stack:** Track `w:fldChar` (`begin` → optional `separate` → `end`) across the entire document story (complex fields frequently span paragraphs, e.g., `ADDIN ZOTERO_BIBL`).
- **Join split instructions first:** Concatenate all `w:instrText` (and `w:delInstrText` for deleted fields) within a field before testing for `ADDIN ZOTERO_ITEM CSL_CITATION`, `ADDIN ZOTERO_BIBL`, or `REF <bookmark>`.
- **Zotero bookmark mode:** Treat `ZOTERO_BREF_*` (and any `ZOTERO_*` bookmark) as a cross-paragraph span barrier tracked by `w:id`.
- **Preserve `w:fldData` verbatim:** Never drop or rewrite `w:fldData`.
- **Never edit inside Zotero results:** Partial edits inside citation display text are overwritten on Zotero Refresh; reject barrier-crossing edits cleanly.

---

## 5. OPC Packaging, Namespaces, and `mc:AlternateContent`

- **Resolve main document part via `_rels/.rels`:** Match the transitional `officeDocument` relationship (`http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument`) instead of hardcoding `word/document.xml`.
- **Reject OOXML Strict clearly:** Detect `http://purl.oclc.org/ooxml/` relationship or namespace URIs and fail with a clear `strict_ooxml_unsupported` error rather than silently misparsing.
- **Namespace-alias guard:** Reject documents that bind WordprocessingML (`http://schemas.openxmlformats.org/wordprocessingml/2006/main`) to a prefix other than `w` before allowing edits.
- **`mc:AlternateContent`:**
  - On **read (`ui/`):** Skip `mc:Fallback` so textbox content is never counted twice.
  - On **write (`mcp/`):** Preserve both `mc:Choice` and `mc:Fallback` verbatim and refuse edits inside `mc:AlternateContent`.
- **Avoiding Word's repair dialog:**
  - Verify CRCs/sizes of all untouched ZIP entries before copying their compressed payloads.
  - Use exclusive file creation (`OpenHow.CreateNew` / `O_CREAT | O_EXCL`) and clean up on write failure.
  - Validate input and patched output XML before publishing (no new errors introduced, no protected structure lost).
