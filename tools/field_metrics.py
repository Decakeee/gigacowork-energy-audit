"""Считает точность каждой колонки по скачанным книгам одной серии GigaCowork."""
import argparse
from collections import Counter, defaultdict
from hashlib import sha256
import json
from pathlib import Path

from verify import DATASETS, ROOT, score


def measure(folder):
    plan = json.loads((folder / "plan.json").read_bytes())
    receipts = json.loads((folder / "collection.json").read_bytes())
    if [(r["dataset"], r["run"]) for r in receipts] != [(s["dataset"], s["run"]) for s in plan["slots"]]:
        raise ValueError("Список полученных книг расходится с планом серии.")
    columns = defaultdict(Counter)
    sizes = Counter()
    fingerprints = defaultdict(set)
    exact = rows = invented = 0
    for slot, receipt in zip(plan["slots"], receipts):
        group = slot["dataset"]
        gold = ROOT / "fixtures" / DATASETS[group] / "Эталон.xlsx"
        book = folder / group / f"run-{slot['run']}" / "Сверка.xlsx"
        if (sha256(book.read_bytes()).hexdigest() != receipt["source_sha256"]
                or sha256(gold.read_bytes()).hexdigest() != slot["gold_sha256"]):
            raise ValueError(f"{group}/{slot['run']}: изменились отчёт или эталон.")
        scored = score(book, gold)
        if not scored["schema"]:
            raise ValueError(f"{book.name}: " + ", ".join(scored["schema_errors"]))
        for sheet, fields in scored["fields"].items():
            n = scored["rows"][sheet]
            sizes[sheet] += n
            for name, fraction in fields.items():
                columns[sheet][name] += round(fraction * n)
        fingerprints[group].add(scored["sha256"])
        exact += scored["exact"]
        rows += scored["total"]
        invented += scored["invented"]
    return {"series": plan["series"], "agent_zip_sha256": plan["agent_zip_sha256"],
            "runs": len(receipts), "rows": rows, "exact_rows": exact, "invented": invented,
            "distinct_results_per_dataset": {k: len(v) for k, v in fingerprints.items()},
            "sheets": {sheet: {"rows": n, "matches_by_column": dict(columns[sheet])}
                       for sheet, n in sizes.items()}}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("series", type=Path)
    dest = parser.add_mutually_exclusive_group(required=True)
    dest.add_argument("--out", type=Path)
    dest.add_argument("--check", type=Path)
    args = parser.parse_args()
    result = measure(args.series)
    if args.check:
        if result != json.loads(args.check.read_bytes()):
            parser.exit(1, "Метрики полей расходятся со скачанными книгами.\n")
    else:
        args.out.write_bytes((json.dumps(result, ensure_ascii=False, indent=2) + "\n").encode())
