"""Upload the processed folder to Hugging Face. Unchanged files are skipped.

    py src/upload_hf.py --dry-run
    py src/upload_hf.py -m "added xyz"
"""
from __future__ import annotations

import argparse
import subprocess
from pathlib import Path

import yaml


def files_to_send(out_dir: Path) -> list[str]:
    # everything git would track, plus the images
    res = subprocess.run(["git", "-C", str(out_dir), "ls-files", "--cached", "--others", "--exclude-standard"],
                         capture_output=True, text=True, encoding="utf-8", check=True)
    files = {f for f in res.stdout.splitlines() if f and not f.startswith("images/") and (out_dir / f).is_file()}
    files |= {p.relative_to(out_dir).as_posix() for p in (out_dir / "images").rglob("*") if p.is_file()}
    return sorted(files)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("-m", "--message", default="update")
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args()

    cfg_path = Path(__file__).resolve().parent / "config.yaml"
    cfg = yaml.safe_load(cfg_path.read_text(encoding="utf-8"))
    out_dir = (cfg_path.parent / cfg["paths"]["output_dir"]).resolve()
    repo_id, branch = cfg["huggingface"]["repo_id"], cfg["huggingface"]["branch"]

    files = files_to_send(out_dir)
    print(f"{repo_id}: {len(files)} files")
    if args.dry_run:
        print("\n".join(f for f in files if not f.startswith("images/")))
        return

    from huggingface_hub import HfApi
    HfApi().upload_folder(folder_path=str(out_dir), repo_id=repo_id, repo_type="dataset",
                          revision=branch, allow_patterns=files, commit_message=args.message)
    print("done")


if __name__ == "__main__":
    main()
