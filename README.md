# TableDiff Studio

Find out which records changed between two snapshots, then see which keys account for the largest movements. The studio runs in your browser and processes both files on your own computer.

[中文说明](README_ZH.md) · [MIT License](LICENSE)

## Start

Requires Python 3.10 or later. From a source checkout:

```sh
python -m tablediff_studio
```

On Windows, double-click `Launch-TableDiff.cmd`. The studio opens the browser on 127.0.0.1, starting at port 8765 and trying the next port if occupied. Use `--no-browser` for a terminal-only launch, `--port 0` for an ephemeral port or `--dry-check` to inspect available formats. Stop the terminal process to end the session.

For an installed command use `python -m pip install .`, then `tablediff-studio`. CSV and TSV need only Python. Install the optional Excel extra with `python -m pip install ".[excel]"` for XLSX input and annotated workbooks. In an offline environment supply dependencies from a local wheel directory.

## First comparison

1. Click **Load demo pair** for an original community garden budget, or drop a file onto each source card. Supported text encodings are UTF-8, UTF-8 with BOM and GBK. The first row contains column names. Excel workbooks offer a sheet selector.
2. Open **Column mapping** to pair renamed headers, ignore a column, choose one or more key fields, and select numeric measures. The suggestion favors uniquely identifying text dimensions or ID columns. Confirm its business meaning before use.
3. Click **Compare tables**. The overview counts rows. The ledger shows a record per changed field for matched keys and the mapped fields of added or removed keys. Filter the ledger independently of the overview. The report lists unmapped column counts.
4. Select the chart metric to inspect its contributors. **Export audit** downloads a complete CSV, a highlighted Excel audit with comments and key warnings, or a single-page HTML summary. Open the downloaded HTML and print using A4; it contains its own chart and source fingerprints.

## Accounting rules

Keys use the original cell text; leading zeros, spaces and case matter. Any blank key component excludes that row. If a key repeats on either side, the whole key is excluded on both sides; source row numbers are available in the warning panel. Counts exclude those records. Order does not affect matching.

Numeric measures use decimal arithmetic. Numerically equal representations compare equal. Other columns compare as text. Numeric delta is current minus baseline; the absolute delta is its magnitude. Percentage change is delta divided by the absolute baseline, times 100. Zero baseline, structurally new/removed rows and missing or nonnumeric operands have no percentage. Blank cells stay blank. Added/removed rows contribute their signed value against structural zero. For each measure separately, contribution is absolute delta divided by the sum of **all** eligible absolute deltas, before Top-N truncation. Missing operands are counted separately. Different units never share a denominator.

Excel formulas are read as literal expressions; the studio does not calculate them. Untrusted text remains text in Excel exports. CSV export prefixes formula-like text with an apostrophe. Dates in Excel use ISO representations. Headers must be unique and nonempty. Each input is limited to 8 MiB, 20,000 data rows, 100 columns and 200,000 cells including headers. Numeric measures support ordinary decimal strings and comma thousands separators, up to 40 characters. Select formatted percentages, scientific notation or identifiers as text unless normalized first.

## Privacy and verification

Uploads use the loopback connection. The server stores up to four comparisons in memory for up to 30 minutes of access; expired entries are discarded on the next operation. Closing the process releases all results. Downloads are written only by the browser. Inputs are never overwritten. No analytics, CDNs, remote fonts or network services are required. The local session is intended for one user on a trusted machine.

```sh
python -B -m unittest discover -s tests -v
```

The test suite uses original fixtures and temporary data. Excel tests require the optional extra. Windows acceptance is available in `tests/Test-Entrypoints.ps1`; `node tests/browser-smoke.mjs <screenshot.png>` exercises installed Edge with Node 22+ and produces a screenshot. Package files, both sample tables and the static UI are included in the wheel.

## Batch audits

Choose a worksheet for each workbook as soon as it loads. To automate the same comparison, run the command below with a new or empty output directory. Reports are written before the process exits. With `--fail-on-diff`, exit code 2 means records changed. Inspect excluded keys in `summary.json` separately.

```sh
python -m tablediff_studio diff baseline.csv current.csv --keys id --metrics amount --out audit --fail-on-diff
python -m tablediff_studio diff budget.xlsx actual.xlsx --baseline-sheet Plan --current-sheet Actual --keys id --metrics amount --out audit-excel
```

![TableDiff Studio](docs/studio.png)
