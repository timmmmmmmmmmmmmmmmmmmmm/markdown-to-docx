# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/),
and this project adheres to [Semantic Versioning](https://semver.org/).

## [Unreleased]

### Added

- Initial release as a proper Python package (`markdown-to-docx`)
- CLI entry point (`md2docx`) with subcommands (`convert`, `init`)
- Pipe support: `cat file.md | md2docx convert`
- Cross-platform font detection (Windows, macOS, Linux)
- LaTeX math support via Word native `\(...\)` / `\[...\]` syntax
- Strikethrough support (`~~text~~`)
- Mermaid diagram placeholder (requires `mermaid-cli`)
- YAML frontmatter stripping
- MIT License
