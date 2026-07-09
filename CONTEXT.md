# Markdown to DOCX

A CLI tool that converts Markdown files into Word (.docx) documents, designed for both interactive use and automated pipelines.

## Language

**Converter**:
The core engine that parses Markdown and produces a Word document tree.
_Avoid_: Transformer, renderer, generator

**Subcommand**:
A CLI verb that selects the conversion mode (e.g. `convert`, `watch`, `init`).
_Avoid_: Mode, verb, action

**Mermaid Diagram**:
A code block with the `mermaid` language tag that renders as a raster image via an external CLI tool.
_Avoid_: Chart, graph, diagram block

**LaTeX Math**:
Inline (`$...$`) or display (`$$...$$`) formula syntax, embedded as `\(...\)` / `\[...\]` OMML fragments for Word's native math renderer.
_Avoid_: Formula, equation, KaTeX block

**Docx**:
A Word Open XML document (.docx) produced as the output artifact.
_Avoid_: Word file, output file, document

**Preprocessor**:
A stage that rewrites the Markdown source before parsing, used to inject syntax not natively handled by the Markdown library (e.g. strikethrough `~~...~~`).
_Avoid_: Filter, hook, transform
