"""Local server and batch comparison entry points."""
import argparse
import json
import sys
from importlib.util import find_spec
from pathlib import Path
from tempfile import TemporaryDirectory

from .engine import MAX_BYTES, compare, read_table, recommend
from .export import csv_bytes, excel_bytes, printable


def load(path, sheet):
    with path.open("rb") as source:
        return read_table(path.name, source.read(MAX_BYTES + 1), sheet)


def diff(args):
    a = load(args.baseline, args.baseline_sheet)
    b = load(args.current, args.current_sheet)
    plan = recommend(a, b)
    for name in ("keys", "metrics"):
        values = getattr(args, name)
        if values is not None:
            plan[name] = [part.strip() for value in values for part in value.split(",")]
    result = compare(a, b, **plan)
    summary = {key: value for key, value in result.items() if key != "detail"}
    csv = csv_bytes(result)
    html = printable(result, next(iter(plan["metrics"]), "")).encode()
    files = {"diff_detail.csv": csv, "audit_report.html": html,
             "summary.json": json.dumps(summary, ensure_ascii=False, indent=2).encode()}
    if find_spec("openpyxl"):
        files["diff_audit.xlsx"] = excel_bytes(result)
    # Publish a complete new directory. Existing source and output files stay intact.
    dest = args.out.absolute()
    if dest.exists():
        if not dest.is_dir() or any(dest.iterdir()):
            raise ValueError("Choose a new or empty output directory.")
    dest.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=dest.parent) as temp:
        stage = Path(temp) / "reports"
        stage.mkdir()
        for name, data in files.items():
            (stage / name).write_bytes(data)
        if dest.exists():
            dest.rmdir()
        stage.rename(dest)
    counts = result["counts"]
    print(json.dumps(counts))
    return 2 if args.fail_on_diff and any(counts[k] for k in ("added","removed","modified")) else 0


def main():
    if sys.argv[1:2] != ["diff"]:
        from .server import main as launch
        return launch()
    parser = argparse.ArgumentParser(prog="tablediff-studio diff")
    for name in ("baseline", "current"):
        parser.add_argument(name, type=Path)
        parser.add_argument("--" + name + "-sheet")
    parser.add_argument("--keys", nargs="+")
    parser.add_argument("--metrics", nargs="*")
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--fail-on-diff", action="store_true")
    try:
        return diff(parser.parse_args(sys.argv[2:]))
    except (OSError, ValueError) as exc:
        print(str(exc), file=sys.stderr)
        return 1
