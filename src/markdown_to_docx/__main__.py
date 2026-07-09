"""Allow ``python -m markdown_to_docx``."""

from .cli import main

if __name__ == '__main__':
    import sys
    sys.exit(main())
