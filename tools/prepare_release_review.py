"""Prepare private runtime inputs from the Release Review handoff archive."""

import argparse
import json
from pathlib import Path
import shutil
from zipfile import ZipFile


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archive", type=Path)
    parser.add_argument("destination", type=Path, help="Private directory outside the Git checkout")
    args = parser.parse_args()
    destination = args.destination.resolve()
    if any((path / ".git").exists() for path in (destination, *destination.parents)):
        parser.error("Use a private directory outside a Git checkout.")
    destination.mkdir(parents=True, exist_ok=True)
    if any((destination / name).exists() for name in ("seed.json", "poster.jpg", "achievements.mp4")):
        parser.error("Choose a destination without existing Release Review inputs.")
    fields = ("legacy_key", "product", "title", "brief")
    with ZipFile(args.archive) as archive:
        handoff = json.loads(archive.read("epr-release-review-seed.json"))
        normalized = []
        for feature in handoff["features"]:
            row = {field: feature[field] for field in fields}
            row["recorded_date_ranges"] = [interval[:2] for interval in feature["recorded_date_ranges"]]
            normalized.append(row)
        with (destination / "seed.json").open("x", encoding="utf-8") as output:
            json.dump(normalized, output, ensure_ascii=False, indent=2)
        for source, target in (("achievements-poster.jpg", "poster.jpg"),
                               ("achievements-since-september.mp4", "achievements.mp4")):
            with archive.open(source) as read, (destination / target).open("xb") as write:
                shutil.copyfileobj(read, write)
    print(f"Prepared the private overview and {len(normalized)} features in {destination}")


if __name__ == "__main__":
    main()
