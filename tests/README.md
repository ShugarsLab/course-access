# Tests

Automated tests of the scripts in [tools](../tools/README.md), and of the links between this repository's pages. They are for anyone changing a script. To use the scripts, you don't need them.

They build their own small decks, Word files, and PDFs, so they need no course materials. GitHub runs them on every push and pull request.

## Running them

From the repository's top folder:

```
python3 -m pip install -r tools/requirements.txt
python3 -m unittest discover tests
```

They take a minute or two, and end with "OK". To run one file, name it: `python3 -m unittest tests.test_checks`.

A few tests need programs that aren't Python packages: poppler, LibreOffice, and Tesseract. Without them, those tests are skipped, and the last line says how many.

## Adding one

Each file is named for what it tests, and says at the top what it covers. Two files hold no tests: `decks.py` and `papers.py` build the small decks and PDFs that the tests use.

When you change a script, add a test that fails without your change. [Contributing](../CONTRIBUTING.md) has the rest.
