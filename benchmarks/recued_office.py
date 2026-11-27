"""Prepare pinned public Office fixtures and check saved workbooks independently."""

import argparse
from collections import defaultdict
from contextlib import closing
import hashlib
import json
from pathlib import Path
import shutil
import tarfile
import tempfile
from urllib.request import urlopen

import openpyxl


BENCHMARKS = Path(__file__).resolve().parent
DEFINITION = BENCHMARKS / "fixtures/public-office-v1.json"
INVENTORY_UPCS = ("901153373247", "567219040266", "217313054556", "875218534223", "375301052429")


def digest(path):
    checksum = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(256 << 10), b""):
            checksum.update(chunk)
    return checksum.hexdigest()


def save_json(path, data):
    path.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def load_assets(directory, assets, source_cache):
    directory.mkdir()
    for name, pin in assets.items():
        path = directory / name
        if source_cache:
            shutil.copyfile(source_cache / name, path)
        else:
            with urlopen(pin["url"], timeout=60) as incoming:
                path.write_bytes(incoming.read(pin["size"] + 1))
        if path.stat().st_size != pin["size"] or digest(path) != pin["sha256"]:
            raise ValueError(f"public source changed: {name}")


def get_rows(path, sheet=None, *, data_only=False):
    with closing(openpyxl.load_workbook(path, read_only=True, data_only=data_only)) as book:
        worksheet = book.active if sheet is None else book[sheet]
        return [list(row) for row in worksheet.values]


def prepare_roster(root, assets):
    inputs = root / "inputs/roster"
    inputs.mkdir()
    name = "CS161_Class_Roster.xlsx"
    shutil.copyfile(assets / name, inputs / name)
    task = json.loads((assets / "officebench-task.json").read_text(encoding="utf-8"))
    total, seniors = map(int, task["evaluation"][0]["args"]["keywords"])
    return {
        "total-students.xlsx": [["students"], [total]],
        "senior-students.xlsx": [["students"], [seniors]],
    }


MONTHLY_HEADER = ["month", "item_id", "quantity"]


def write_month(path, rows):
    with closing(openpyxl.Workbook()) as book:
        book.active.title = "Quantities"
        book.active.append(MONTHLY_HEADER)
        for row in rows:
            book.active.append(row)
        book.save(path)


def prepare_monthly(root, assets):
    base = root / "inputs/monthly-initial"
    base.mkdir()
    archive = assets / "spreadsheetbench_verified_400.tar.gz"
    members = "spreadsheetbench_verified_400/spreadsheet/267-21/1_267-21"
    archived = []
    with tarfile.open(archive, "r:gz") as package:
        for suffix in ("init", "golden"):
            filename = f"{members}_{suffix}.xlsx"
            saved = assets / Path(filename).name
            with package.extractfile(filename) as source, saved.open("wb") as target:
                shutil.copyfileobj(source, target)
            archived.append(saved)
    original, gold = archived
    for number, sheet in enumerate(("SH1", "RP1"), start=1):
        values = get_rows(original, sheet)
        if values[0] != ["ITEM", "ID", "QTY"]:
            raise ValueError(f"unexpected SpreadsheetBench headings in {sheet}")
        write_month(base / f"month-{number:02}.xlsx", [(f"MONTH{number}", item, qty) for _, item, qty in values[1:]])
    expected = []
    for row in get_rows(gold, "merging", data_only=True)[1:]:
        for number, qty in enumerate(row[2:4], start=1):
            if qty not in (None, "-"):
                expected.append([f"MONTH{number}", row[1], qty])
    extended = root / "inputs/monthly-extended"
    shutil.copytree(base, extended)
    next_month = [["MONTH3", "C-ZER", 44], ["MONTH3", "VB 145** SS TF HJK", 2], ["MONTH3", "NEW-ITEM", 19]]
    write_month(extended / "month-03.xlsx", next_month)
    return (
        {"monthly-quantities.xlsx": [MONTHLY_HEADER, *sorted(expected)]},
        {"monthly-quantities.xlsx": [MONTHLY_HEADER, *sorted(expected + next_month)]},
    )


def prepare_inventory(root, assets):
    inputs = root / "inputs/inventory"
    inputs.mkdir()
    name = "Reference Inventory.xlsx"
    shutil.copyfile(assets / name, inputs / name)
    (inputs / "requested-upcs.csv").write_text("upc\n" + "\n".join(INVENTORY_UPCS) + "\n", encoding="utf-8")
    # Derive the expected counts by store from the raw workbook with a reader
    # separate from OfficeRoutines. Keep the public answer alongside any mismatch.
    headers, *records = get_rows(assets / name, "DATA")
    upc, store, quantity = (headers.index(header) for header in ("UPC", "Store Number", "Current Week Inv"))
    observed = defaultdict(dict)
    for row in records:
        item, store_id, on_hand = (row[index] for index in (upc, store, quantity))
        if item in INVENTORY_UPCS:
            if not store_id or type(on_hand) is not int or store_id in observed[item]:
                raise ValueError("unexpected missing or duplicate GDPval store record")
            observed[item][store_id] = on_hand
    # The reference workbook uses formulas. Read their cached answers here.
    reference = get_rows(assets / "Inventory final.xlsx", "Summary", data_only=True)
    gold = {str(row[1]): row[6:8] for row in reference[4:]}
    rows = [["upc", "stores", "right_upc", "right_out_of_stock"]]
    differences = []
    for item in sorted(INVENTORY_UPCS):
        stores = observed[item]
        if not stores:
            raise ValueError(f"GDPval source has no records for {item}")
        counts = [len(stores), sum(value == 0 for value in stores.values())]
        rows.append([item, counts[0], item, counts[1]])
        if counts != gold[item]:
            differences.append({"upc": item, "source": counts, "published": gold[item]})
    return {"inventory-counts.xlsx": rows}, differences


def prepare(destination, source_cache, coverage=False, officecli=None):
    destination = destination.resolve()
    if destination.exists():
        raise ValueError("choose a new fixture directory")
    destination.parent.mkdir(parents=True, exist_ok=True)
    suite = json.loads(DEFINITION.read_text(encoding="utf-8"))
    with tempfile.TemporaryDirectory(dir=destination.parent, prefix=".office-fixtures-") as staging:
        root = Path(staging) / "fixture"
        root.mkdir()
        assets = root / "sources"
        load_assets(assets, suite["assets"], source_cache)
        (root / "inputs").mkdir()
        (root / "jobs").mkdir()
        for name in suite["jobs"]:
            shutil.copyfile(BENCHMARKS / "jobs" / f"{name}.json", root / "jobs" / f"{name}.json")
        roster = prepare_roster(root, assets)
        monthly, next_month = prepare_monthly(root, assets)
        inventory, differences = prepare_inventory(root, assets)
        save_json(root / "expected.json", {
            "officebench-roster": roster,
            "spreadsheetbench-monthly": monthly,
            "spreadsheetbench-next-month": next_month,
            "gdpval-inventory": inventory,
        })
        if coverage:
            from office_coverage import prepare_coverage

            prepare_coverage(root, suite, officecli)
        suite["inventory_reference_differences"] = differences
        suite["input_sha256"] = {
            path.relative_to(root).as_posix(): digest(path)
            for path in sorted(root.rglob("*")) if path.is_file()
        }
        save_json(root / "suite.json", suite)
        root.rename(destination)
    return {"fixture": str(destination), "cases": len(suite["cases"]), "inventory_reference_differences": differences}


def check(root, case, output):
    suite = json.loads((root / "suite.json").read_text(encoding="utf-8"))
    entry = next((entry for entry in suite["cases"] if entry["id"] == case), None)
    if entry is None and suite["version"] == 2:
        routing = json.loads((BENCHMARKS / "fixtures/public-office-routing-v1.json").read_text(encoding="utf-8"))
        entry = next((entry for entry in routing["cases"] if entry["id"] == case), None)
    if entry is None:
        raise ValueError(f"unknown case: {case}")
    for name, sha in suite["input_sha256"].items():
        if digest(root / name) != sha:
            raise ValueError(f"fixture input changed: {name}")
    expected = json.loads((root / "expected.json").read_text(encoding="utf-8")).get(case)
    if expected is None:
        from office_coverage import check_coverage

        check_coverage(root, entry, output)
        artifacts = {}
        for path in sorted(output.rglob("*")):
            if path.is_symlink():
                raise ValueError(f"expected a saved artifact, got a symlink: {path.name}")
            if path.is_file():
                artifacts[path.relative_to(output).as_posix()] = digest(path)
        return {"case": case, "verified": True, "artifacts": artifacts}
    if output.is_symlink() or not output.is_dir() or {path.name for path in output.iterdir()} != set(expected):
        raise ValueError(f"expected these saved workbooks in {output}: {', '.join(expected)}")
    workbooks = {}
    for name, rows in expected.items():
        path = output / name
        if path.is_symlink() or not path.is_file():
            raise ValueError(f"expected a regular saved workbook: {name}")
        actual = get_rows(path)
        # Typed, unordered data comparison preserves exact ID text and detects
        # duplicates, formula strings, extra rows, and incorrect headings.
        if not actual or actual[0] != rows[0] or sorted(map(json.dumps, actual[1:])) != sorted(map(json.dumps, rows[1:])):
            raise ValueError(f"{name} has different saved rows from the reference")
        workbooks[name] = {"rows": len(actual) - 1, "sha256": digest(path)}
    return {"case": case, "verified": True, "workbooks": workbooks}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    preparation = commands.add_parser("prepare")
    preparation.add_argument("--out", type=Path, required=True)
    preparation.add_argument("--sources", type=Path, help="reuse a directory of pinned downloads")
    preparation.add_argument("--coverage", action="store_true", help="include the workflow and recipe coverage cases")
    preparation.add_argument("--officecli", type=Path, help="OfficeCLI executable for preparing coverage fixtures")
    verification = commands.add_parser("check")
    verification.add_argument("--fixture", type=Path, required=True)
    verification.add_argument("--case", required=True)
    verification.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    try:
        if args.command == "prepare" and args.coverage and args.officecli is None:
            parser.error("--coverage requires --officecli")
        result = (prepare(args.out, args.sources, args.coverage, args.officecli) if args.command == "prepare"
                  else check(args.fixture, args.case, args.output))
    except (OSError, ValueError, KeyError, RuntimeError) as error:
        parser.exit(1, f"{error}\n")
    print(json.dumps(result, ensure_ascii=False))


if __name__ == "__main__":
    main()
