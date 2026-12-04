# Changelog

All notable changes to this fork of Better Markdown for SharePoint.
Upstream: https://github.com/npapadacis/better-markdown-webpart (MIT, Copyright (c) 2025 Nath Papadacis).

## 1.0.4 - 2026-12-03

### Fixed

- Mermaid diagrams render, then break a moment later or after a page refresh, showing
  "Syntax error in text" or "Maximum text size in diagram exceeded" (upstream issue #2).
  Cause: diagrams were emitted as `<pre class="mermaid">`, the selector any other Mermaid
  instance on the page (SharePoint loads its own, 10.9.3) sweeps with `mermaid.run()`. That
  sweep re-rendered the web part's finished SVG as if it were diagram text. Small diagrams
  failed as a syntax error; diagrams whose SVG exceeds 50,000 characters failed the size limit.
  - Mermaid blocks are now emitted as `<pre class="bm-mermaid">`, out of reach of page-wide sweeps.
  - The diagram source is kept in `data-mermaid-source`; every render reads it, never the
    element's current HTML.
  - A rendered diagram is marked `data-bm-rendered="true"` and is never rendered twice.
  - Mermaid's temporary render node is removed when a render fails.

### Unchanged

- Solution ID and web part ID are unchanged, so this package replaces 1.0.3.0 in an app catalog
  and existing pages keep working without being edited.
