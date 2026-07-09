# 0002: LaTeX math via Word native OMML

Inline (`$...$`) and display (`$$...$$`) math expressions are embedded as `\(...\)` / `\[...\]` LaTeX fragments in the Word XML rather than being pre-rendered or converted to OMML syntax. Word 365 and Office 2019+ interpret these fragments natively via its built-in LaTeX-to-OMML converter.

**Considered Options**:
- **pylatexenc → OMML XML** — limited formula coverage, fragile
- **pandoc as subprocess** — requires pandoc installation, adds a heavyweight dependency
- **Pre-render to images** — loses searchability, looks bad on print

**Consequences**:
- Requires Word 2019+ or Office 365 for native rendering; earlier versions may show raw LaTeX
- No extra dependencies needed in the Python package
- Math is fully editable in Word after conversion
