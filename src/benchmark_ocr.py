"""Time OCR on this machine and check it agrees with the cached results.

    python src/benchmark_ocr.py            # 5 images per dataset
    python src/benchmark_ocr.py -n 3

Uses images from the --limit 20 test sample, so their original-resolution OCR is
already in cache/ocr_<dataset>.jsonl. Prints seconds per image (model loading
excluded) and how closely the new text matches the cached text. Writes nothing.
"""
from __future__ import annotations

import argparse
import random
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from common import JsonlCache, load_config, sha1_file, similarity  # noqa: E402
from dataset_io import enumerate_images  # noqa: E402
from imaging import load_clean  # noqa: E402
from ocr import OCREngine  # noqa: E402


class _NullLog:
    def __getattr__(self, _):
        return lambda *a, **k: None


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument("-n", type=int, default=5, help="images per dataset")
    ap.add_argument("--config", default=None)
    args = ap.parse_args()

    import torch

    cfg = load_config(args.config)
    p = cfg["processing"]
    print(f"torch {torch.__version__} | CUDA available: {torch.cuda.is_available()}"
          + (f" | {torch.cuda.get_device_name(0)}" if torch.cuda.is_available() else ""))
    engine = OCREngine(p["ocr"]["gpu"], p["ocr"]["paragraph_x_ths"], p["ocr"]["paragraph_y_ths"])
    print(f"OCR device: {engine.device}\n")

    for ds in cfg["datasets"]:
        items = enumerate_images(ds, cfg, _NullLog())
        rng = random.Random(f"{p['sample_seed']}-{ds['code']}")
        sample = sorted(rng.sample(items, min(20, len(items))), key=lambda it: it.number)[: args.n]
        cache = JsonlCache(cfg["_output_dir"] / "cache" / f"ocr_{ds['name']}.jsonl")
        cache.close()
        langs = list(ds["ocr_languages"])

        # warm-up: model load is not counted
        engine.read(load_clean(sample[0].src)[0], langs)

        times, sims = [], []
        for it in sample:
            rgb, _ = load_clean(it.src)
            t0 = time.perf_counter()
            res = engine.read(rgb, langs)
            dt = time.perf_counter() - t0
            cached = cache.get(f"orig|{'+'.join(langs)}|{sha1_file(it.src)}")
            sim = similarity(res["text"], cached["text"]) if cached else None
            times.append(dt)
            if sim is not None:
                sims.append(sim)
            print(f"  {ds['name']:<8} {it.new_name}  {rgb.width}x{rgb.height}  {dt:6.2f} s"
                  f"  agreement with cached CPU text: {sim if sim is not None else 'n/a'}")
        mean = sum(times) / len(times)
        est_h = mean * 2 * len(items) / 3600  # two OCR passes; the 240 px pass is much cheaper, so this is an upper bound
        print(f"  {ds['name']}: mean {mean:.2f} s/image (original resolution)"
              f"  -> full dataset upper bound ~{est_h:.1f} h for {len(items)} images"
              + (f"  | mean agreement {sum(sims) / len(sims):.3f}" if sims else "") + "\n")
    if engine.cpu_fallbacks:
        print(f"{engine.cpu_fallbacks} image(s) ran out of GPU memory and were retried on CPU")


if __name__ == "__main__":
    main()
