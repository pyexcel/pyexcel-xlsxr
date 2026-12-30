# Memory: pyexcel-xlsxr

Read with [AGENT.md](AGENT.md). This is a read-only pyexcel-io plugin for xlsx using partial XML parsing, not the openpyxl-based `pyexcel-xlsx` plugin.

## Architecture and behavior
- `pyexcel_xlsxr/__init__.py` registers binary xlsx/xlsm readers via `IOPluginInfoChainV2`: `xlsxr.XLSXBook` for file/memory and `XLSXBookInContent` for raw content, with file types `xlsx` and `xlsm`. `get_data` delegates to pyexcel-io and defaults streams to xlsx. No writer is declared here; plugin selection matters when alternatives are installed.
- `xlsxr.py` adapts tables to pyexcel-io `IReader`/`ISheet`, builds `NamedContent` entries, and converts numeric strings using pyexcel-io detection options. `XLSXBookInContent` wraps bytes in `BytesIO`; closing the book closes the parser's ZIP.
- `messy_xlsx.py` opens the ZIP, reads styles, workbook properties and optional shared strings, then finds worksheet files, reads their XML and uses regex extraction plus lxml parsing for rows and cells. It pads gaps between cell references and interprets selected styles, dates/times, numbers and shared strings. Worksheet names and order come from workbook.xml, with internal worksheet targets resolved through workbook.xml.rels. Archives without that part fall back to numeric filename order. File-like input is copied into memory, and sheet XML is read into memory, so do not assume fully streaming behavior.
- Runtime requirements declare `lxml>=3.4.4` and `pyexcel-io>=0.6.2`. Project metadata says Python >=3.6, but `messy_xlsx.py` imports `functools.cache`, introduced in Python 3.9; verify actual compatibility before relying on the metadata.

## Tests and maintenance
- Row parsing counts values already emitted, including implicit cells. A reference up to XFD can add leading or internal blanks. Rows are not padded past the last recorded cell.
- `tests/test_messy_xlsx.py` exercises XML helpers and column references. `tests/test_sheet_order.py` checks reordered tabs and numeric fallback order. Other tests cover readers, detection, filters, streams and regressions using `tests/fixtures/`. Test dependencies include `pyexcel` and `pyexcel-xlsxw`; the project metadata lists pytest. `test.sh` runs pytest under coverage from the repository root; some tests create workbook files.
- `.moban.yml` imports shared pyexcel-mobans configuration and explicitly maps `README.rst`, `setup.py` and `pyexcel_xlsxr/_version.py`. Check `.moban.d/`, `pyexcel-xlsxr.yml` and the shared configuration before changing generated files; inherited targets may exist.