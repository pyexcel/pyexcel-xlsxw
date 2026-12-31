# Memory: pyexcel-xlsxw

Read with [AGENT.md](AGENT.md), including its existing changelog and version-bump rules. This package registers a pyexcel-io writer, not a reader.

## Architecture and behavior
- `pyexcel_xlsxw/__init__.py` registers `xlsxw.XLSXWriter` for binary xlsx file/memory locations using `IOPluginInfoChainV2`; `save_data` delegates to pyexcel-io and defaults streams to xlsx. Although README and project description mention xlsm, this registration lists only xlsx. Other installed plugins can affect writer selection.
- `xlsxw.py` currently imports `Book` from `libxlsxwpy`, opens the destination, creates worksheets and writes rows, then closes the book to save. The declared runtime requirements instead list `XlsxWriter>=0.9.3` and `pyexcel-io>=0.6.2`, while the docstring describes xlsxwriter; `libxlsxwpy` is not declared there. Verify the backend and environment before assuming installation or README examples work.
- The writer accepts `constant_memory`, `default_date_format` and other keywords but does not pass them to `Book`; it removes `single_sheet_in_book`. `write_row` checks `int`/`float` before `bool` (so Python booleans take the numeric branch), and stringifies other values. `create_sheet` currently prints the sheet name. Check these actual semantics before changing type handling or options.

## Tests and maintenance
- `tests/` covers native writing, pyexcel integration, multiple sheets, streams, formatters and regressions. Fixtures occur in both `tests/fixtures/` and `tests/test-fixtures/`; tests rely on reader plugins such as `pyexcel-xls` and `pyexcel-xlsx` and may create files in the working directory. `tests/requirements.txt` includes these plugins, `pyexcel` and pytest. `test.sh` runs pytest and doctest modules under coverage from the repository root.
- `.moban.yml` imports shared pyexcel-mobans configuration and explicitly maps `README.rst`, `setup.py`, `docs/source/conf.py`, `MANIFEST.in`, `.gitignore` and `tests/requirements.txt`. Check `.moban.d/`, `pyexcel-xlsxw.yml` and shared configuration before editing generated outputs; inherited targets may exist. Existing [AGENT.md](AGENT.md) restrictions on version bumps remain in force.