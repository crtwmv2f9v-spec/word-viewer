---
name: word-viewer
description: Open and read Microsoft Word (.docx, .doc) files directly in the Antigravity side panel, including large manuscripts (>10 MiB) via open_word_reader.
---

# Word Viewer

This plugin automatically takes over `.docx` and `.doc` files opened in the Antigravity side panel (`file` entrypoint).

When the user asks you to open a specific local Word file on the right side (especially manuscripts or reports larger than 10 MiB), call the `open_word_reader` tool on the `word-viewer_word-viewer` MCP server with `{ "path": "/absolute/path/to/file.docx" }`.
