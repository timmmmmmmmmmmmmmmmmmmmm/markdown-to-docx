# Contributing

Thanks for your interest in `markdown-to-docx`!

## Getting Started

```bash
git clone <your-fork>
cd markdown-to-docx
pip install -e ".[dev]"
```

## Running Tests

```bash
pytest
```

To run with coverage:

```bash
pytest --cov=markdown_to_docx
```

## Code Style

- Target Python 3.9+
- Use type annotations for all public functions
- Keep functions small and focused
- Write tests for new features

## Pull Request Process

1. Create a feature branch from `main`
2. Add tests for your changes
3. Ensure all tests pass
4. Update `CHANGELOG.md` under the `Unreleased` section
5. Open a PR with a clear description of the change

## Release Process

Maintainers can publish a new release by tagging:

```bash
# After merging to main
git tag v0.x.x
git push --tags
```

CI will automatically build and publish to PyPI.
