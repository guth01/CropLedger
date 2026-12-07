#!/usr/bin/env python
"""Update the product catalogue from a farmer delivery extract.

Examples
    python update_catalogue.py                         # paths from config.yaml
    python update_catalogue.py --farmer "new extract.xlsx"
    python update_catalogue.py --dry-run               # preview, nothing written except the report
    python update_catalogue.py --no-llm                # rules only
"""
from __future__ import annotations

import argparse
import logging
import sys
from collections import Counter
from pathlib import Path

import yaml

from catalogue_sync.excel_io import InputError
from catalogue_sync.pipeline import run

BASE = Path(__file__).resolve().parent


def load_config(path: Path) -> dict:
    if not path.exists():
        raise InputError(f"Config file not found: {path}")
    with open(path, encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--products", type=Path, help="catalogue workbook (default: config paths.products)")
    ap.add_argument("--farmer", type=Path, help="farmer extract workbook (default: config paths.farmer)")
    ap.add_argument("--out-dir", type=Path, help="output folder (default: config paths.output_dir)")
    ap.add_argument("--config", type=Path, default=BASE / "config.yaml")
    ap.add_argument("--no-llm", action="store_true", help="disable Gemini; rules-only matching")
    ap.add_argument("--dry-run", action="store_true", help="write the report only, not the updated catalogue")
    ap.add_argument("--force", action="store_true", help="allow re-applying an extract that was applied before")
    ap.add_argument("-v", "--verbose", action="store_true")
    args = ap.parse_args(argv)

    try:
        from dotenv import load_dotenv

        load_dotenv(BASE / ".env")
    except ImportError:
        pass

    try:
        cfg = load_config(args.config)
        base = args.config.resolve().parent
        out_dir = args.out_dir or base / cfg["paths"]["output_dir"]
        out_dir.mkdir(parents=True, exist_ok=True)
        logging.basicConfig(
            level=logging.DEBUG if args.verbose else logging.INFO,
            format="%(asctime)s %(levelname)-7s %(message)s",
            datefmt="%H:%M:%S",
            handlers=[logging.StreamHandler(sys.stdout),
                      logging.FileHandler(out_dir / "run.log", encoding="utf-8")],
        )
        for noisy in ("httpx", "google_genai", "urllib3"):
            logging.getLogger(noisy).setLevel(logging.WARNING)

        res = run(
            cfg,
            products_path=args.products or base / cfg["paths"]["products"],
            farmer_path=args.farmer or base / cfg["paths"]["farmer"],
            out_dir=out_dir,
            use_llm=not args.no_llm,
            dry_run=args.dry_run,
            force=args.force,
            base_dir=base,
        )
    except InputError as exc:
        logging.getLogger().error("%s", exc) if logging.getLogger().handlers else print(f"ERROR: {exc}")
        return 2

    counts = Counter(d.status for d in res.decisions)
    print("\n" + "=" * 64)
    for d in res.decisions:
        target = f"-> {d.product.parent_name}" if d.product else ""
        if d.variant:
            target += f" [{d.variant.quantity:g} {d.variant.unit}, row {d.variant.excel_row}]"
        print(f"  {d.status:<9} {d.item.name:<22} {target}  ({d.method})")
    print("=" * 64)
    print(f"Updated {counts['UPDATED']} | Review {counts['REVIEW']} | Unmatched {counts['UNMATCHED']}"
          f" | Skipped {counts['SKIPPED']}   LLM: {res.llm_status}")
    if res.updated_path:
        print(f"Updated catalogue : {res.updated_path}")
    print(f"Report            : {res.report_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
