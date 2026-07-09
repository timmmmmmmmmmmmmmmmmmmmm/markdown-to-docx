"""Command-line interface for markdown-to-docx."""

import argparse
import sys
from pathlib import Path

from . import __version__
from .converter import MdToDocx


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog='md2docx',
        description='Convert Markdown files to Word (.docx) documents.',
    )
    parser.add_argument(
        '--version', '-V',
        action='version',
        version=f'md2docx {__version__}',
    )

    sub = parser.add_subparsers(dest='command', required=False)
    sub.add_parser(
        'init',
        help='Create sample project files (future)',
    )

    convert = sub.add_parser(
        'convert',
        help='Convert Markdown file(s) to DOCX',
        aliases=['c'],
    )
    convert.add_argument(
        'files',
        metavar='FILE',
        nargs='*',
        help='One or more .md files (default: all .md in current dir)',
    )
    convert.add_argument(
        '-o', '--output',
        metavar='DIR',
        help='Output directory (default: same as input)',
    )
    convert.add_argument(
        '-w', '--watch',
        action='store_true',
        help='Watch for file changes (future)',
    )

    return parser


def _convert_files(files: list[str], output_dir: str | None) -> int:
    """Run the converter over *files*. Returns exit code (0=all OK)."""
    success = fail = 0

    for f in sorted(files):
        name = Path(f).name
        print(f"  [MD] {name} ... ", end='', flush=True)
        try:
            converter = MdToDocx(f)
            dst = converter.convert()
            success += 1
            print(f"OK -> {dst.name}")
            for w in converter.warnings:
                print(f"       warning: {w}")
        except Exception as e:
            print(f"FAIL: {e}")
            fail += 1

    if success:
        print(f"\n  OK: {success}", end='')
    if fail:
        print(f"  FAIL: {fail}", end='')
    if success or fail:
        print()

    return 1 if fail else 0


def main(argv: list[str] | None = None) -> int:
    """CLI entry point. Returns exit code."""
    parser = _build_parser()
    args = parser.parse_args(argv)

    # No subcommand or "convert" with `-` file → pipe mode
    if args.command in (None, 'convert'):
        files: list[str] = []

        if args.command == 'convert' and args.files:
            # Expand globs on Windows
            for pat in args.files:
                if '*' in pat or '?' in pat:
                    import glob
                    files.extend(glob.glob(pat))
                else:
                    files.append(pat)

        if not files:
            # Stdin pipe mode?
            if not sys.stdin.isatty():
                content = sys.stdin.read()
                if content.strip():
                    import tempfile
                    tmp = tempfile.NamedTemporaryFile(
                        suffix='.md', delete=False, mode='w', encoding='utf-8',
                    )
                    tmp.write(content)
                    tmp.close()
                    converter = MdToDocx(tmp.name)
                    dst = converter.convert()
                    print(f"OK -> {dst.name}")
                    Path(tmp.name).unlink(missing_ok=True)
                    return 0

            # Fall back to all .md in CWD
            files = sorted(Path().resolve().glob('*.md'))

        if not files:
            print("No .md files found. Pass files or pipe Markdown content in.")
            return 1

        return _convert_files([str(f) for f in files], args.output)

    if args.command == 'init':
        print("'init' subcommand is not yet implemented.")
        return 0

    parser.print_help()
    return 0


if __name__ == '__main__':
    sys.exit(main())
