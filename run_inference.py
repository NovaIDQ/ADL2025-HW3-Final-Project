"""Step 1: batch-rewrite every prompt in the dataset.

Usage
-----
    python run_inference.py --algo paraphrase
    python run_inference.py --algo structured --limit 20 --config config.json

Outputs
-------
    results/<algo>/rewritten.jsonl   one record per prompt (resumable)
    results/<algo>/errors.jsonl     failed samples, if any
    results/<algo>/run_meta.json    config snapshot + runtime statistics
"""

from __future__ import annotations

import argparse
import json
import traceback
from pathlib import Path
from typing import Any, Dict, List, Set

from algorithms import get_rewriter, list_algorithms
from utils import (
    Timer,
    append_jsonl,
    ensure_dir,
    load_config,
    read_jsonl,
    set_seed,
    setup_logging,
    write_json,
)

import logging

LOG = logging.getLogger("run_inference")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Batch prompt rewriting for ADL 2025 final project")
    parser.add_argument("--config", default="config.json")
    parser.add_argument("--algo", default=None, help="Rewriter name, e.g. paraphrase/structured")
    parser.add_argument("--input", default=None, help="Override dataset path")
    parser.add_argument("--limit", type=int, default=None, help="Only process the first N prompts")
    parser.add_argument("--output-dir", default=None, help="Override results directory")
    parser.add_argument("--resume", action="store_true", help="Skip ids already present in rewritten.jsonl")
    return parser.parse_args()


def load_dataset(path: str, limit: int = 0) -> List[Dict[str, Any]]:
    records = read_jsonl(path)
    prepared: List[Dict[str, Any]] = []
    for index, record in enumerate(records):
        prompt = record.get("prompt") or record.get("question") or record.get("text")
        if not prompt or not str(prompt).strip():
            LOG.warning("Skip record #%d: empty prompt", index)
            continue
        prepared.append(
            {
                "id": str(record.get("id", index)),
                "prompt": str(prompt),
                "difficulty": float(record.get("difficulty", record.get("weight", 3)) or 3),
                "category": record.get("category", "unknown"),
            }
        )
    if limit > 0:
        prepared = prepared[:limit]
    return prepared


def main() -> None:
    args = parse_args()
    setup_logging()
    config = load_config(args.config)
    algo = args.algo or config.get("algorithms", {}).get("active", "paraphrase")
    if algo not in list_algorithms():
        raise SystemExit(f"Unknown algo '{algo}'. Available: {list_algorithms()}")

    dataset_path = args.input or config["dataset"]["path"]
    limit = args.limit if args.limit is not None else int(config["dataset"].get("limit", 0))
    output_root = Path(args.output_dir or config.get("output_dir", "results"))
    output_dir = ensure_dir(output_root / algo)
    rewritten_path = output_dir / "rewritten.jsonl"
    errors_path = output_dir / "errors.jsonl"

    set_seed(int(config.get("seed", 42)))
    rewriter = get_rewriter(algo, config)
    dataset = load_dataset(dataset_path, limit)
    LOG.info("Algo=%s | dataset=%s | samples=%d | backend=%s",
             algo, dataset_path, len(dataset), config.get("rewriter", {}).get("backend"))

    done_ids: Set[str] = set()
    if args.resume and rewritten_path.exists():
        for record in read_jsonl(str(rewritten_path)):
            done_ids.add(str(record.get("id")))
        LOG.info("Resume mode: %d samples already finished", len(done_ids))

    max_runtime = float(config.get("limits", {}).get("max_runtime_seconds", 14400))
    checkpoint_every = int(config.get("limits", {}).get("checkpoint_every", 20))
    timer = Timer()
    processed = 0
    truncated = 0
    failures = 0

    for sample in dataset:
        if str(sample["id"]) in done_ids:
            continue
        if timer.exceeded(max_runtime * 0.95):
            LOG.warning("Runtime budget nearly exhausted after %s; stopping early.", timer.human())
            break

        try:
            rewritten = rewriter.safe_rewrite(sample["prompt"])
            record = {
                "id": sample["id"],
                "algo": algo,
                "original_prompt": sample["prompt"],
                "rewritten_prompt": rewritten,
                "difficulty": sample["difficulty"],
                "category": sample["category"],
                "original_chars": len(sample["prompt"]),
                "rewritten_chars": len(rewritten),
                "truncated": rewriter.last_truncated,
            }
            append_jsonl(str(rewritten_path), record)
            processed += 1
            truncated += int(record["truncated"])
            if processed % checkpoint_every == 0:
                LOG.info("Progress %d/%d | elapsed %s", processed, len(dataset), timer.human())
        except Exception as exc:
            failures += 1
            append_jsonl(
                str(errors_path),
                {"id": sample["id"], "error": repr(exc), "trace": traceback.format_exc(limit=3)},
            )
            LOG.error("Sample %s failed: %s", sample["id"], exc)

    meta = {
        "algo": algo,
        "dataset": dataset_path,
        "rewriter_backend": config.get("rewriter", {}).get("backend"),
        "rewriter_model": config.get("rewriter", {}).get("name"),
        "seed": config.get("seed", 42),
        "total_samples": len(dataset),
        "processed_this_run": processed,
        "failures": failures,
        "truncated": truncated,
        "elapsed_seconds": round(timer.elapsed, 2),
        "elapsed_human": timer.human(),
        "max_runtime_seconds": max_runtime,
        "max_prompt_chars": config.get("limits", {}).get("max_prompt_chars", 8000),
        "config_snapshot": config,
    }
    write_json(str(output_dir / "run_meta.json"), meta)
    LOG.info("Done. processed=%d failures=%d truncated=%d elapsed=%s",
             processed, failures, truncated, timer.human())
    LOG.info("Output: %s", rewritten_path)


if __name__ == "__main__":
    main()
