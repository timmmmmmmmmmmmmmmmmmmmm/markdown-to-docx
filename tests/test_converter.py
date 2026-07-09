"""Tests for MdToDocx converter."""

from pathlib import Path

import pytest

from markdown_to_docx import MdToDocx

FIXTURES = Path(__file__).parent / 'fixtures'


def _check_docx(path: Path) -> None:
    """Verify a .docx was created and has content."""
    assert path.exists(), f'{path} was not created'
    assert path.stat().st_size > 0, f'{path} is empty'


class TestSimpleConversion:
    """Core conversion smoke tests."""

    def test_simple_markdown(self, tmp_path):
        """A basic Markdown file produces a valid .docx."""
        src = FIXTURES / 'simple.md'
        converter = MdToDocx(src)
        dst = converter.convert(tmp_path / 'out.docx')
        _check_docx(dst)
        assert not converter.warnings

    def test_conversion_with_default_name(self, tmp_path):
        """When no output path is given, uses .md file's stem."""
        src = tmp_path / 'test_default.md'
        src.write_text('# Hello', encoding='utf-8')
        converter = MdToDocx(src)
        dst = converter.convert()
        assert dst.name == 'test_default.docx'
        _check_docx(dst)

    def test_advanced_features(self, tmp_path):
        """Strikethrough, LaTeX, ordered lists."""
        src = FIXTURES / 'advanced.md'
        converter = MdToDocx(src)
        dst = converter.convert(tmp_path / 'advanced.docx')
        _check_docx(dst)
        assert not converter.warnings


class TestDocumentStructure:
    """Verify structural elements in the output."""

    def test_headings(self, tmp_path):
        """H1 and H2 produce distinct levels."""
        src = tmp_path / 'headings.md'
        src.write_text('# Level 1\n\n## Level 2\n\n### Level 3', encoding='utf-8')
        converter = MdToDocx(src)
        dst = converter.convert(tmp_path / 'headings.docx')

        from docx import Document
        doc = Document(str(dst))
        styles = [p.style.name for p in doc.paragraphs if p.style.name.startswith('Heading')]
        assert 'Heading 1' in styles
        assert 'Heading 2' in styles

    def test_lists(self, tmp_path):
        """Unordered list produces bullet items."""
        src = tmp_path / 'list.md'
        src.write_text('- Alpha\n- Beta\n- Gamma', encoding='utf-8')
        converter = MdToDocx(src)
        dst = converter.convert(tmp_path / 'list.docx')

        from docx import Document
        doc = Document(str(dst))
        texts = [p.text for p in doc.paragraphs]
        bullets = [t for t in texts if 'Alpha' in t or 'Beta' in t or 'Gamma' in t]
        assert len(bullets) == 3

    def test_code_block(self, tmp_path):
        """Fenced code block appears in output."""
        src = tmp_path / 'code.md'
        src.write_text('```python\nx = 1\n```', encoding='utf-8')
        converter = MdToDocx(src)
        dst = converter.convert(tmp_path / 'code.docx')

        from docx import Document
        doc = Document(str(dst))
        combined = ' '.join(p.text for p in doc.paragraphs)
        assert 'x = 1' in combined

    def test_table(self, tmp_path):
        """Simple table produces table in docx."""
        src = tmp_path / 'table.md'
        src.write_text('| A | B |\n|---|---|\n| 1 | 2 |', encoding='utf-8')
        converter = MdToDocx(src)
        dst = converter.convert(tmp_path / 'table.docx')

        from docx import Document
        doc = Document(str(dst))
        assert len(doc.tables) == 1
        assert doc.tables[0].rows[0].cells[0].text == 'A'

    def test_hyperlink(self, tmp_path):
        """Markdown link produces a hyperlink."""
        src = tmp_path / 'link.md'
        src.write_text('[Example](https://example.com)', encoding='utf-8')
        converter = MdToDocx(src)
        dst = converter.convert(tmp_path / 'link.docx')

        from docx import Document
        doc = Document(str(dst))
        combined = ' '.join(p.text for p in doc.paragraphs)
        assert 'Example' in combined


class TestPreprocessing:
    """Preprocessor transforms before Markdown parsing."""

    def test_strikethrough(self, tmp_path):
        """~~text~~ becomes <del>text</del>."""
        src = tmp_path / 'strike.md'
        src.write_text('~~deleted~~', encoding='utf-8')
        converter = MdToDocx(src)
        dst = converter.convert(tmp_path / 'strike.docx')

        from docx import Document
        doc = Document(str(dst))
        combined = ' '.join(p.text for p in doc.paragraphs)
        assert 'deleted' in combined

    def test_latex_math(self, tmp_path):
        """$...$ and $$...$$ are preserved."""
        src = tmp_path / 'math.md'
        src.write_text('Inline $E=mc^2$ and display $$\\sum i$$', encoding='utf-8')
        converter = MdToDocx(src)
        dst = converter.convert(tmp_path / 'math.docx')

        from docx import Document
        doc = Document(str(dst))
        combined = ' '.join(p.text for p in doc.paragraphs)
        assert 'E=mc^2' in combined


class EdgeCases:
    """Edge-case handling."""

    def test_empty_file(self, tmp_path):
        """Empty .md produces a minimal .docx."""
        src = tmp_path / 'empty.md'
        src.write_text('', encoding='utf-8')
        MdToDocx(src).convert(tmp_path / 'empty.docx')

    def test_no_yaml(self, tmp_path):
        """YAML frontmatter is stripped."""
        src = tmp_path / 'yaml.md'
        src.write_text('---\ntitle: Test\n---\n\n# Hello', encoding='utf-8')
        converter = MdToDocx(src)
        dst = converter.convert(tmp_path / 'yaml.docx')

        from docx import Document
        doc = Document(str(dst))
        texts = [p.text for p in doc.paragraphs]
        assert not any('title' in t.lower() for t in texts)

    def test_missing_image(self, tmp_path):
        """Missing image produces a warning, not a crash."""
        src = tmp_path / 'img.md'
        src.write_text('![alt](missing.png)', encoding='utf-8')
        converter = MdToDocx(src)
        dst = converter.convert(tmp_path / 'img.docx')
        assert converter.warnings
