# markdown-to-docx

Convert Markdown files to Word (.docx) documents — a modern, cross-platform alternative to Pandoc for the common case.

[![PyPI version](https://img.shields.io/pypi/v/markdown-to-docx)](https://pypi.org/project/markdown-to-docx/)
[![Python Versions](https://img.shields.io/pypi/pyversions/markdown-to-docx)](https://pypi.org/project/markdown-to-docx/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

## Installation

```bash
pip install markdown-to-docx
```

## Usage

### Convert a single file

```bash
md2docx convert document.md
```

### Convert all .md files in the current directory

```bash
md2docx convert
```

### Pipe mode

```bash
cat document.md | md2docx convert
```

### Python API

```python
from markdown_to_docx import MdToDocx

converter = MdToDocx("document.md")
docx_path = converter.convert()
print(f"Created: {docx_path}")
```

## Features

| Feature | Supported |
|---------|:---------:|
| Headings (H1–H6) | ✅ |
| Bold / Italic / Inline code | ✅ |
| Code blocks (grey background, monospace) | ✅ |
| Ordered / Unordered lists (incl. nested) | ✅ |
| Tables | ✅ |
| Blockquotes (left border) | ✅ |
| Hyperlinks (clickable in Word) | ✅ |
| Local images (auto-embedded) | ✅ |
| ~~Strikethrough~~ | ✅ |
| LaTeX math (`$...$`, `$$...$$`) | ✅ |
| YAML frontmatter (auto-stripped) | ✅ |
| Mermaid diagrams | ⚡ (requires `mermaid-cli`) |
| Custom styles / templates | 🚧 (planned) |

## Developer Setup

```bash
git clone https://github.com/markdown-to-docx/markdown-to-docx
cd markdown-to-docx
pip install -e ".[dev]"
pytest
```

## License

MIT — see [LICENSE](LICENSE).
