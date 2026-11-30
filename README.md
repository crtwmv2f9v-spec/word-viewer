# Word Viewer (Antigravity Plugin)

Native side-panel reader for Microsoft Word (`.docx` and `.doc`) files inside Antigravity.

## Features
- **Automatic File Viewer (`file` entrypoint)**: Claims `.docx` and `.doc` extensions so opening Word files anywhere in Antigravity renders directly in the side panel.
- **Dual Layout**: Switch between **流式 (Flow)** for narrow side panels and **分页 (Paged)** with auto-fit zoom.
- **Outline & Review Inspector**: Extracts Heading 1–6 outline, Word comments (with anchor text and resolved state), and Track Changes (`w:ins` / `w:del`) with one-click toggle between markup and clean final text.
- **Quote-to-Chat**: Select any text or click any comment to attach it to the conversation context or send it directly to Antigravity.
- **LibreOffice 100% Fidelity PDF Mode**: One-click conversion (with SHA-256 disk cache) for exact print layout verification and legacy `.doc` files, plus direct handoff to Antigravity's built-in PDF viewer.
- **Large File Support (>10 MiB)**: Open manuscripts of any size via the `Word Reader` side-panel tab (`open_word_reader` tool) or drag-and-drop.

## Rebuild
```bash
npm install && npm run build
```
