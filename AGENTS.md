# TableDiff Studio maintenance

This local application compares two table snapshots by key and produces an audit that can be read offline.

| Entry or module | Responsibility |
|---|---|
| Launch-TableDiff.ps1 and Launch-TableDiff.cmd | Local startup and runtime checks |
| tablediff_studio/server.py | Loopback HTTP session, bounded uploads and downloads |
| tablediff_studio/engine.py | Parse tables, suggest and map keys, compare cells and rank contributions |
| tablediff_studio/export.py | Spreadsheet-safe CSV, annotated workbook and printable HTML |
| tablediff_studio/static/ and tablediff_studio/examples/ | Offline interface and original garden budget samples |

## Windows PowerShell 5.1

Run from the project root. Stop the local server with Ctrl+C before continuing to the tests. Install the optional Excel extra to exercise all workbook tests.

~~~powershell
.\Launch-TableDiff.ps1 -DryCheck
.\Launch-TableDiff.ps1 -NoBrowser -Port 0
python -B -X utf8 -m unittest discover -s tests -v
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-Entrypoints.ps1
~~~

## Privacy and release checks

Keep uploads in memory and bind only to 127.0.0.1. Use original synthetic examples. Keep the public tree free of private names, machine paths, email addresses and real records. Preserve the complete source hygiene tests in tests/test_release.py.

Keep duplicate keys isolated on both sides. Preserve leading zeros in keys and leave percentage change blank when the baseline is zero. Rank each measure against its own total absolute movement before applying the display limit. Run the complete suite after changes and verify spreadsheet comments, source fingerprints and printable reports. For UI changes, run the local browser smoke test with a screenshot destination outside the source tree.
