"""Run against a source checkout supplied as the first argument."""
import hashlib
import json
import statistics
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(sys.argv[1]).resolve()))
from tablediff_studio.engine import compare, read_table, recommend

for suffix, sep in [("csv", ","), ("tsv", "\t")]:
    def sample(current):
        lines = [sep.join(("id", "category", "amount"))]
        for i in range(20000):
            lines.append(sep.join((str(i), "Garden supplies", str(i + int(current and i % 20 == 0)))))
        return "\n".join(lines).encode()

    inputs = [sample(False), sample(True)]
    times = []
    for n in range(6):
        start = time.perf_counter()
        a, b = [read_table(f"{i}.{suffix}", data) for i, data in enumerate(inputs)]
        result = compare(a, b, **recommend(a, b))
        times.append((time.perf_counter() - start) * 1000)
        del result["timestamp"]
        fingerprint = hashlib.sha256(json.dumps(result, sort_keys=True).encode()).hexdigest()
        if n:
            assert fingerprint == previous
        previous = fingerprint
    print(suffix, round(statistics.median(times[1:]), 2), fingerprint)
