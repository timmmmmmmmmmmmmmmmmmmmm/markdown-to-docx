# 0001: Mermaid diagram rendering via external CLI

Mermaid code blocks (` ```mermaid `) in Markdown are rendered to PNG via the `mermaid-cli` (`mmdc`) Node.js package rather than a browser-based or online API approach. The converter detects `mmdc` at runtime; if absent it emits a warning and an inline placeholder. This keeps the core Python package free of Node dependencies while producing high-quality offline diagram output.

**Considered Options**:
- **Browser rendering** (Playwright/Selenium) — heavier dependency, slower startup
- **Online API** (mermaid.ink) — requires network, raises privacy/availability concerns
- **Built-in mermaid renderer** — no mature Python-native mermaid renderer exists

**Consequences**:
- Users who want diagram support must `npm install -g @mermaid-js/mermaid-cli` separately
- Diagrams are raster PNGs, not editable shapes in Word
