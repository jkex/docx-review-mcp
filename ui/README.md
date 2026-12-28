# `docx-ui` — Native `.docx` Track Changes Diff Viewer

A minimal native desktop GUI diff viewer for `.docx` Track Changes built with Blood (`v0.0.25`), `pkg/ui`, `pkg/ui/app`, `ui.kit`, `pkg/zip`, and `pkg/xml`.

See [`../docs/OOXML_INVARIANTS.md`](../docs/OOXML_INVARIANTS.md) for the OOXML parsing and revision-handling rules shared with `mcp/`.

## Features

- **Dark-mode split-pane layout:** Scrollable change list in the sidebar paired with a detail pane.
- **Two view modes:**
  - **`Focused`** — Shows the selected change's `BEFORE` and `AFTER` blocks plus a `SIMPLE PREVIEW` with surrounding paragraph context.
  - **`All`** — Displays all extracted changes stacked in a single scrollable view.
- **Keyboard and button navigation:** `Prev` / `Next` toolbar buttons, `Up` / `Down` arrow keys to step through changes, and `Escape` to quit.
- **Revision-type awareness:** Pairs adjacent `<w:del>` / `<w:ins>` (and handles `<w:moveFrom>` / `<w:moveTo>`), decodes XML entities, skips `mc:Fallback` to avoid duplicate textbox text, and surfaces a `+N formatting/structural` badge when non-text revisions (`w:rPrChange`, `w:pPrChange`, etc.) are present.
- **Built-in synthetic demo:** Launching with no arguments opens a built-in synthetic academic manuscript preview with 3 sample Track Changes.

## Files

- `package.blood` — Package manifest (`caps: [.Fs, .Env]`).
- `diff_extract.blood` — Pure `.docx` Track Changes extractor (`<w:del>`/`<w:ins>` pairing, XML entity decoding, paragraph context, unsupported revision counting, and `sample_changes()`).
- `main.blood` — Native desktop viewer UI (`Focused` and `All` views, sidebar, toolbar, and keybindings).
- `ui_tests.blood` — Headless extraction and UI interaction tests (`ui.Scene.open`, `ui.FakeShell`, `ui.OutlineText`).

## Prerequisites

- Install [Blood v0.0.25](https://github.com/anomalyco/blood/releases/tag/v0.0.25). Linux builds require Clang 16 or newer. Add Blood to `PATH`:
  ```sh
  export PATH="$HOME/.blood/bin:$PATH"
  blood --version
  ```

## Build, Check, and Test

Run all commands from the `ui/` directory:

```sh
export PATH="$HOME/.blood/bin:$PATH"

# Fetch the locked dependencies
blood pkg fetch

# Run headless extraction and UI interaction tests
blood test

# Type-check and lint
blood check && blood lint

# Build the native binary
blood build -o docx-ui
```

## Running

```sh
# Open the built-in synthetic sample preview (3 Track Changes)
./docx-ui

# Inspect a .docx file
./docx-ui path/to/reviewed.docx
```

## Linux Graphics Setup (`wgpu-native` v29)

On Linux, `pkg/ui` links against standard desktop libraries (Wayland, XCB, `xkbcommon`, HarfBuzz, Fontconfig, FreeType, and D-Bus) plus optional `wgpu_native`. Headless tests (`blood test`) and `blood build` succeed even when `libwgpu_native` is not installed.

For full GPU-accelerated native window rendering on Linux:

1. Install the development packages for your distribution's windowing and text stack (Wayland/XCB, `libxkbcommon`, HarfBuzz, Fontconfig, FreeType, D-Bus).
2. Download the upstream **`wgpu-native` v29** release archive for your Linux architecture from [`gfx-rs/wgpu-native` releases](https://github.com/gfx-rs/wgpu-native/releases).
3. Install the headers and shared library into `/usr/local` (external package C sources look under system include/library roots such as `/usr/local/include` and `/usr/local/lib`):
   ```sh
   sudo cp -r <extracted-wgpu-native>/include/* /usr/local/include/
   sudo cp -r <extracted-wgpu-native>/lib/* /usr/local/lib/
   sudo ldconfig
   ```
4. Rebuild and run `docx-ui` from `ui/`:
   ```sh
   blood build -o docx-ui
   ./docx-ui
   ```

## Current Limits

- **Read-only viewer:** `docx-ui` inspects Track Changes only; it does not accept/reject revisions or write `.docx` files.
- **Text and move revisions only:** Displays `<w:del>`, `<w:ins>`, `<w:moveFrom>`, and `<w:moveTo>` in the main document part. Formatting and structural revisions (such as `<w:rPrChange>` and `<w:pPrChange>`) are counted in the toolbar badge rather than rendered as visual diffs.
- **No comments pane:** Word comments are inspected and managed via `docx-mcp` rather than `docx-ui`.
- **Transitional OOXML only:** OOXML Strict packages (`http://purl.oclc.org/ooxml/`) are rejected with an explicit load error.
