"""Copy one complete, checksum-matched recording per feature into managed_folder."""
import argparse
from concurrent.futures import ThreadPoolExecutor
from hashlib import file_digest
import json
from pathlib import Path
import shutil
import tempfile

PRODUCTS = {"OmniConnect", "Fintech Fuel", "Digital Log", "OmniChat", "OmniDocs"}


def digest(path):
    with path.open("rb") as video:
        return file_digest(video, "sha256").hexdigest()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("originals", type=Path)
    parser.add_argument("private_inputs", type=Path)
    args = parser.parse_args()
    root = args.originals.resolve()
    inputs = args.private_inputs.resolve()
    inventory = json.loads((inputs / "source-inventory.json").read_text(encoding="utf8"))
    destination = root / "managed_folder"
    destination.mkdir(exist_ok=True)

    def copy(item):
        key, original, relative, checksum = item
        parent = destination / relative.parent
        parent.mkdir(exist_ok=True)
        target = parent.resolve() / relative.name
        if not target.resolve().is_relative_to(destination.resolve()):
            raise ValueError("Managed video path escaped its folder.")
        if not target.exists():
            with tempfile.NamedTemporaryFile(dir=inputs, suffix=".part", delete=False) as scratch:
                temporary = Path(scratch.name)
            try:
                shutil.copyfile(original, temporary)
                if digest(temporary) != checksum:
                    raise ValueError(f"Check the original recording for {key}.")
                temporary.rename(target)
            finally:
                temporary.unlink(missing_ok=True)
        elif digest(target) != checksum:
            raise FileExistsError(f"An existing recording for {key} differs from the selected original.")
        return key, {"path": relative.as_posix(), "bytes": target.stat().st_size, "sha256": checksum}

    overview = inputs / "achievements.mp4"
    jobs = [("overview", overview, Path("Overview") / "Achievements since September.mp4", digest(overview))]
    for feature in inventory["features"]:
        if feature["mapping"] != "candidate" or feature["product"] not in PRODUCTS:
            continue
        candidates = [item for item in feature["sources"] if item.get("sha256")]
        if not candidates:
            continue
        candidates.sort(key=lambda item: (item.get("codecs", {}).get("video") != "h264",
                                          item.get("codecs", {}).get("audio") not in ("aac", None),
                                          item["path"].startswith("0 - INTERNAL")))
        selected = candidates[0]
        original = (root / selected["path"]).resolve()
        if not original.is_relative_to(root) or original.suffix.lower() != ".mp4":
            raise ValueError("Invalid source recording path.")
        key = feature["key"]
        relative = Path(feature["product"]) / f"{key} - {original.stem[:90].rstrip()}.mp4"
        jobs.append((key, original, relative, selected["sha256"]))
    with ThreadPoolExecutor(5) as workers:
        manifest = dict(workers.map(copy, jobs))
    (inputs / "managed-media.json").write_text(json.dumps(manifest, indent=2), encoding="utf8")
    print(f"Verified {len(manifest)} copies, including the overview, under {destination}")


if __name__ == "__main__":
    main()
