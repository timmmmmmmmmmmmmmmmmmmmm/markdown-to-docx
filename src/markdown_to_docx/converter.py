"""Core Markdown-to-DOCX converter."""

import re
from pathlib import Path

from markdown import markdown as md_to_html
from bs4 import BeautifulSoup, NavigableString, Tag
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement
from docx.opc.constants import RELATIONSHIP_TYPE as RT

from .font_utils import CN_FONT, CODE_FONT

# ── Visual constants ──────────────────────────────────────────
CODE_BG = 'F5F5F5'
LINK_COLOR = RGBColor(0x05, 0x63, 0xC1)
CODE_COLOR = RGBColor(0xC7, 0x25, 0x4E)
META_COLOR = RGBColor(0x66, 0x66, 0x66)


class MdToDocx:
    """Convert a single Markdown file to a Word (.docx) document.

    Usage::

        converter = MdToDocx("readme.md")
        docx_path = converter.convert()
        # or specify output:
        converter.convert("output.docx")
    """

    MD_EXTENSIONS = ['extra', 'codehilite', 'toc', 'tables', 'fenced_code', 'sane_lists']

    def __init__(self, md_path: str | Path):
        self.md_path = Path(md_path)
        self.base_dir = self.md_path.parent
        self._warnings: list[str] = []

    # ── Public API ──────────────────────────────────────────

    def convert(self, docx_path: str | Path | None = None) -> Path:
        """Run the conversion, return the output ``.docx`` path."""
        self._warnings = []
        out = Path(docx_path) if docx_path else self.md_path.with_suffix('.docx')

        source = self._read_source()
        source = self._preprocess(source)
        html = md_to_html(
            source,
            extensions=self.MD_EXTENSIONS,
            extension_configs={'codehilite': {'guess_lang': False, 'noclasses': True}},
        )
        soup = BeautifulSoup(html, 'html.parser')
        doc = self._build_document(soup)

        out.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(out))
        return out

    @property
    def warnings(self) -> list[str]:
        return list(self._warnings)

    def _warn(self, message: str) -> None:
        self._warnings.append(message)

    # ── Source reading & preprocessing ──────────────────────

    def _read_source(self) -> str:
        raw = self.md_path.read_text(encoding='utf-8')
        # Strip YAML frontmatter
        raw = re.sub(r'^---\n.*?\n---\n', '', raw, flags=re.DOTALL)
        return raw

    @staticmethod
    def _preprocess(raw: str) -> str:
        """Pre-rewrite source before the Markdown parser.

        Handles syntax the ``markdown`` library doesn't natively support:
          - ``~~strikethrough~~``  →  ``<del>strikethrough</del>``
          - LaTeX math: ``$...$`` and ``$$...$$`` → Word-native
            ``\\(...\\)`` / ``\\[...\\]`` (note: backslashes in the
            replacement are literal ``\\\\`` in the docx XML context; the
            actual LaTeX delimiter in Word is ``\\(`` for inline and
            ``\\[`` for display, so we emit those as plain text so the
            Markdown parser doesn't mangle them).
        """
        # Protect code blocks/spans from regex transforms
        protected: list[str] = []
        def _protect(m: re.Match) -> str:
            protected.append(m.group(0))
            return f"\x00PROTECT{len(protected)-1}\x00"

        raw = re.sub(r'```[\s\S]*?```', _protect, raw)
        raw = re.sub(r'`[^`\n]+`', _protect, raw)

        # 1) Strikethrough  ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
        raw = re.sub(r'~~(.+?)~~', r'<del>\1</del>', raw)

        # 2) Display math  $$...$$  →  \[ ... \]
        raw = re.sub(r'\$\$(.+?)\$\$', r'\\\[\1\\\]', raw, flags=re.DOTALL)
        # 3) Inline math    $...$    →  \( ... \)
        raw = re.sub(r'(?<!\$)\$(.+?)\$(?!\$)', r'\\\(\1\\\)', raw)

        # Restore protected content
        for i, snippet in enumerate(protected):
            raw = raw.replace(f"\x00PROTECT{i}\x00", snippet)

        return raw

    # ── Document setup ──────────────────────────────────────

    def _build_document(self, soup: BeautifulSoup) -> Document:
        doc = Document()
        self._set_style(doc.styles['Normal'], CN_FONT, Pt(11),
                        space_after=Pt(6), line_spacing=1.35)
        for level in range(1, 7):
            sn = f'Heading {level}'
            if sn in doc.styles:
                self._set_style(doc.styles[sn], CN_FONT)
                doc.styles[sn].font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
        body = soup.body if soup.body else soup
        self._walk(body, doc)
        return doc

    @staticmethod
    def _set_style(style, font_name: str, size=None, **pf_kw):
        style.font.name = font_name
        style.element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
        if size:
            style.font.size = size
        for k, v in pf_kw.items():
            setattr(style.paragraph_format, k, v)

    # ── HTML tree walk ──────────────────────────────────────

    _BLOCK = {
        'h1', 'h2', 'h3', 'h4', 'h5', 'h6',
        'p', 'ul', 'ol', 'pre', 'blockquote',
        'table', 'hr', 'img', 'div',
    }

    def _walk(self, parent, doc, para=None):
        for child in parent.children:
            if isinstance(child, NavigableString):
                t = str(child)
                if not t.strip():
                    continue
                if para is not None:
                    self._add_text_runs(para, t)
                else:
                    self._add_para(doc).add_run(t.strip())
            elif isinstance(child, Tag):
                self._tag(child, doc, para)

    def _tag(self, tag, doc, para=None):
        name = tag.name
        if name in self._BLOCK:
            getattr(self, f'_tag_{name}', self._tag_div)(tag, doc)
        else:
            if para is not None:
                self._inline_tag(tag, para)
            else:
                p = self._add_para(doc)
                self._inline_tag(tag, p)

    # ── Block-level handlers ────────────────────────────────

    def _tag_h1(self, t, d): self._heading(t, d, 1)
    def _tag_h2(self, t, d): self._heading(t, d, 2)
    def _tag_h3(self, t, d): self._heading(t, d, 3)
    def _tag_h4(self, t, d): self._heading(t, d, 4)
    def _tag_h5(self, t, d): self._heading(t, d, 5)
    def _tag_h6(self, t, d): self._heading(t, d, 6)

    def _heading(self, tag, doc, level: int):
        p = doc.add_heading(level=level)
        for child in tag.children:
            if isinstance(child, NavigableString):
                t = str(child).strip()
                if t:
                    p.add_run(t)
            elif isinstance(child, Tag):
                self._walk_inline(child, p)

    def _tag_p(self, tag, doc):
        p = self._add_para(doc)
        self._walk(tag, doc, para=p)

    def _tag_ul(self, tag, doc):
        self._list(tag, doc, ordered=False)

    def _tag_ol(self, tag, doc):
        self._list(tag, doc, ordered=True)

    def _list(self, tag, doc, ordered: bool):
        for i, li in enumerate(tag.find_all('li', recursive=False), 1):
            self._list_item(li, doc, ordered, i, Cm(1.0))

    def _list_item(self, li, doc, ordered: bool, idx: int, indent):
        block_ps = [c for c in li.children if isinstance(c, Tag) and c.name == 'p']
        nested = [c for c in li.children if isinstance(c, Tag) and c.name in ('ul', 'ol')]

        marker = f'{idx}. ' if ordered else '• '
        p = self._add_para(doc, indent=indent, sp_before=Pt(1), sp_after=Pt(1))
        mr = p.add_run(marker)
        mr.font.name = CN_FONT

        if block_ps:
            self._walk_inline(block_ps[0], p)
            for bp in block_ps[1:]:
                p = self._add_para(doc, indent=indent, sp_before=Pt(1), sp_after=Pt(1))
                self._walk_inline(bp, p)
        else:
            for child in li.children:
                if isinstance(child, NavigableString):
                    self._add_text_runs(p, str(child))
                elif isinstance(child, Tag) and child.name in ('ul', 'ol'):
                    break
                elif isinstance(child, Tag):
                    self._walk_inline(child, p)

        for nested_list in nested:
            self._list(nested_list, doc, ordered=(nested_list.name == 'ol'))

    def _tag_pre(self, tag, doc):
        code_tag = tag.find('code')
        text = (code_tag.get_text() if code_tag else tag.get_text())
        text = text.replace('\r\n', '\n').strip('\n')
        lines = text.split('\n') if text else ['']

        for i, line in enumerate(lines):
            p = self._add_para(
                doc,
                sp_before=Pt(6 if i == 0 else 0),
                sp_after=Pt(6 if i == len(lines) - 1 else 0),
                left_indent=Cm(0.5),
            )
            pPr = p.paragraph_format.element.get_or_add_pPr()
            pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{CODE_BG}" w:val="clear"/>'))
            run = p.add_run(line)
            run.font.name = CODE_FONT
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

    def _tag_blockquote(self, tag, doc):
        block_ps = tag.find_all('p', recursive=False)
        targets = block_ps if block_ps else [tag]
        for block in targets:
            p = self._add_para(doc, left_indent=Cm(1.0),
                               sp_before=Pt(4), sp_after=Pt(4))
            self._add_left_border(p, '999999')
            self._walk(block, doc, para=p)

    def _tag_table(self, tag, doc):
        rows = tag.find_all('tr')
        if not rows:
            return
        cols = max(len(r.find_all(['th', 'td'])) for r in rows)
        table = doc.add_table(rows=len(rows), cols=cols)
        table.style = 'Table Grid'
        for i, row in enumerate(rows):
            cells = row.find_all(['th', 'td'])
            for j, cell in enumerate(cells):
                if j >= cols:
                    break
                self._fill_table_cell(table.rows[i].cells[j], cell)

    def _tag_hr(self, tag, doc):
        p = self._add_para(doc, sp_before=Pt(6), sp_after=Pt(6))
        self._add_bottom_border(p, '999999')

    def _tag_img(self, tag, doc):
        src = tag.get('src', '')
        alt = tag.get('alt', '')
        p = self._add_para(doc, align=WD_ALIGN_PARAGRAPH.CENTER)
        if self._insert_picture(p, src):
            if alt:
                cap = self._add_para(doc, align=WD_ALIGN_PARAGRAPH.CENTER)
                r = cap.add_run(f'图: {alt}')
                r.font.size = Pt(9)
                r.font.color.rgb = META_COLOR
            return
        r = p.add_run(f'[图片] {alt or src}')
        r.font.size = Pt(9)
        r.font.color.rgb = META_COLOR

    def _tag_div(self, tag, doc):
        classes = tag.get('class') or []
        if 'codehilite' in classes:
            pre = tag.find('pre')
            if pre:
                self._tag_pre(pre, doc)
                return
        if 'toc' in classes:
            return
        self._walk(tag, doc)

    # ── Inline handlers ─────────────────────────────────────

    _INLINE = {
        'strong': {'bold': True},
        'b':      {'bold': True},
        'em':     {'italic': True},
        'i':      {'italic': True},
        'del':    {'strike': True},
        's':      {'strike': True},
    }

    def _walk_inline(self, parent, para):
        for child in parent.children:
            if isinstance(child, NavigableString):
                self._add_text_runs(para, str(child))
            elif isinstance(child, Tag):
                self._inline_tag(child, para)

    def _inline_tag(self, tag, para, styles=None):
        styles = dict(styles or {})
        name = tag.name

        if name in self._INLINE:
            styles.update(self._INLINE[name])
            for child in tag.children:
                if isinstance(child, NavigableString):
                    self._apply_run_style(para.add_run(str(child)), styles)
                elif isinstance(child, Tag):
                    self._inline_tag(child, para, styles)
            return

        if name == 'code':
            r = para.add_run(tag.get_text())
            r.font.name = CODE_FONT
            r.font.size = Pt(9)
            r.font.color.rgb = CODE_COLOR

        elif name == 'a':
            href = tag.get('href', '')
            text = tag.get_text() or href
            if href:
                self._add_hyperlink(para, href, text)
            else:
                r = para.add_run(text)
                r.font.color.rgb = LINK_COLOR
                r.underline = True

        elif name == 'img':
            src = tag.get('src', '')
            alt = tag.get('alt', '')
            if not self._insert_picture(para, src):
                r = para.add_run(f'[图片] {alt or src}')
                r.font.size = Pt(9)
                r.font.color.rgb = META_COLOR

        elif name == 'br':
            para.add_run().add_break()

        elif name in ('sup', 'sub'):
            r = para.add_run(tag.get_text())
            r.font.superscript = (name == 'sup')
            r.font.subscript = (name == 'sub')

        elif name == 'span':
            self._walk_inline(tag, para)

        else:
            self._walk_inline(tag, para)

    # ── Table cell helper ───────────────────────────────────

    def _fill_table_cell(self, cell_docx, html_cell):
        p_tags = [c for c in html_cell.children if isinstance(c, Tag) and c.name == 'p']
        blocks = p_tags if p_tags else [html_cell]

        for i, block in enumerate(blocks):
            para = cell_docx.paragraphs[0] if i == 0 else cell_docx.add_paragraph()
            if i == 0:
                self._clear_paragraph(para)
            if block.name == 'p':
                self._walk_inline(block, para)
            else:
                for child in block.children:
                    if isinstance(child, NavigableString):
                        self._add_text_runs(para, str(child))
                    elif isinstance(child, Tag):
                        self._walk_inline(child, para)

        if html_cell.name == 'th':
            for para in cell_docx.paragraphs:
                for run in para.runs:
                    run.bold = True

    # ── Utilities ───────────────────────────────────────────

    @staticmethod
    def _clear_paragraph(para):
        for run in list(para.runs):
            run._element.getparent().remove(run._element)

    @staticmethod
    def _apply_run_style(run, styles: dict):
        for key, value in styles.items():
            setattr(run, key, value)

    def _insert_picture(self, para, src: str, width=Inches(5.0)) -> bool:
        if not src or src.startswith(('http://', 'https://', 'data:')):
            if src:
                self._warn(f'Skipped remote/inline image: {src}')
            return False
        img_path = (self.base_dir / src).resolve()
        if not img_path.exists():
            self._warn(f'Image not found: {src}')
            return False
        try:
            if not str(img_path).startswith(str(self.base_dir.resolve())):
                self._warn(f'Unsafe image path, skipped: {src}')
                return False
            para.add_run().add_picture(str(img_path), width=width)
            return True
        except Exception as exc:
            self._warn(f'Failed to insert image ({src}): {exc}')
            return False

    @staticmethod
    def _add_text_runs(para, text: str):
        """Add *text* to *para*, splitting newlines into Word line breaks."""
        parts = text.split('\n')
        for i, part in enumerate(parts):
            if part:
                para.add_run(part)
            if i < len(parts) - 1:
                para.add_run().add_break()

    @staticmethod
    def _add_hyperlink(para, url: str, text: str):
        part = para.part
        r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
        hyperlink = OxmlElement('w:hyperlink')
        hyperlink.set(qn('r:id'), r_id)

        new_run = OxmlElement('w:r')
        r_pr = OxmlElement('w:rPr')

        color = OxmlElement('w:color')
        color.set(qn('w:val'), '0563C1')
        r_pr.append(color)

        underline = OxmlElement('w:u')
        underline.set(qn('w:val'), 'single')
        r_pr.append(underline)

        r_fonts = OxmlElement('w:rFonts')
        r_fonts.set(qn('w:ascii'), CN_FONT)
        r_fonts.set(qn('w:hAnsi'), CN_FONT)
        r_fonts.set(qn('w:eastAsia'), CN_FONT)
        r_pr.append(r_fonts)

        new_run.append(r_pr)
        text_elem = OxmlElement('w:t')
        text_elem.set(qn('xml:space'), 'preserve')
        text_elem.text = text
        new_run.append(text_elem)
        hyperlink.append(new_run)
        para._p.append(hyperlink)

    # ── Paragraph helpers ───────────────────────────────────

    @staticmethod
    def _add_para(doc, align=None, indent=None, left_indent=None,
                  sp_before=None, sp_after=None):
        p = doc.add_paragraph()
        if align:
            p.alignment = align
        if indent:
            p.paragraph_format.left_indent = indent
        if left_indent:
            p.paragraph_format.left_indent = left_indent
        if sp_before:
            p.paragraph_format.space_before = sp_before
        if sp_after:
            p.paragraph_format.space_after = sp_after
        return p

    @staticmethod
    def _add_left_border(para, color: str):
        pPr = para.paragraph_format.element.get_or_add_pPr()
        bdr = OxmlElement('w:pBdr')
        left = OxmlElement('w:left')
        left.set(qn('w:val'), 'single')
        left.set(qn('w:sz'), '12')
        left.set(qn('w:space'), '10')
        left.set(qn('w:color'), color)
        bdr.append(left)
        pPr.append(bdr)

    @staticmethod
    def _add_bottom_border(para, color: str):
        pPr = para.paragraph_format.element.get_or_add_pPr()
        bdr = OxmlElement('w:pBdr')
        bot = OxmlElement('w:bottom')
        bot.set(qn('w:val'), 'single')
        bot.set(qn('w:sz'), '6')
        bot.set(qn('w:space'), '1')
        bot.set(qn('w:color'), color)
        bdr.append(bot)
        pPr.append(bdr)
