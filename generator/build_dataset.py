"""One-command scalable DCFEval benchmark builder (zero manual participation).

Usage:
  python -m generator.build_dataset --n 12 --seed 2026 --out DCFEval
  python -m generator.build_dataset --n 50 --seed 2026 --out DCFEval_50 --no-verify
  python -m generator.build_dataset --refresh-corpus --source sec --n 12 --out DCFEval
"""

from __future__ import annotations

import argparse
import json
import shutil
import time
from pathlib import Path
from typing import Literal

from generator.archetypes import synthesize_task_spec
from generator.corpus_fetcher import fetch_corpus
from generator.dcf_engine import solve_dcf
from generator.harbor_packager import package_harbor_task


def _tier_schedule(n: int) -> list[Literal[1, 2, 3]]:
    """Assign balanced high-difficulty tier distribution (~25% Tier 1, ~42% Tier 2, ~33% Tier 3)."""
    tiers: list[Literal[1, 2, 3]] = []
    n_t1 = max(1, round(n * 0.25))
    n_t2 = max(1, round(n * 0.42))
    n_t3 = max(1, n - n_t1 - n_t2)
    # Rebalance exact sum to n
    while n_t1 + n_t2 + n_t3 > n:
        n_t2 -= 1
    while n_t1 + n_t2 + n_t3 < n:
        n_t3 += 1
    tiers.extend([1] * n_t1)
    tiers.extend([2] * n_t2)
    tiers.extend([3] * n_t3)
    return tiers


def build_dataset(
    n: int = 12,
    seed: int = 2026,
    out_dir: Path = Path("DCFEval"),
    corpus_path: Path = Path("generator/corpus/real_company_baselines.json"),
    refresh_corpus: bool = False,
    source: str = "auto",
    proxy: str | None = None,
    verify_oracle_locally: bool = True,
    clean: bool = True,
) -> list[dict[str, object]]:
    t0 = time.time()
    if refresh_corpus or not corpus_path.exists():
        fetch_corpus(corpus_path, source=source, proxy=proxy, limit=max(15, min(n, 15)))

    corpus_data = json.loads(corpus_path.read_text())
    companies = corpus_data["companies"]
    if not companies:
        raise RuntimeError(f"Corpus file {corpus_path} contains no companies")

    if clean and out_dir.exists():
        shutil.rmtree(out_dir, ignore_errors=True)
    out_dir.mkdir(parents=True, exist_ok=True)

    tiers = _tier_schedule(n)
    manifest_rows: list[dict[str, object]] = []

    for idx in range(n):
        baseline = companies[idx % len(companies)]
        tier = tiers[idx]
        spec = synthesize_task_spec(baseline=baseline, index=idx, tier=tier, seed=seed)
        truth = solve_dcf(spec)
        row = package_harbor_task(
            spec=spec,
            truth=truth,
            output_root=out_dir,
            verify_oracle_locally=verify_oracle_locally,
        )
        manifest_rows.append(row)
        print(
            f"[build_dataset] ({idx + 1:02d}/{n:02d}) {row['slug']:28s} | T{tier} | "
            f"WACC={row['wacc']:.2%} | EV_PGM={row['ev_pgm']:9.1f} | Px={row['pgm_share_price_out']:6.2f} | "
            f"Gate={row['local_oracle_reward']}"
        )

    manifest_path = out_dir.parent / "dcfeval_manifest.json"
    manifest_path.write_text(
        json.dumps(
            {
                "generated_at": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
                "n_tasks": n,
                "seed": seed,
                "elapsed_sec": round(time.time() - t0, 2),
                "tasks": manifest_rows,
            },
            indent=2,
        )
        + "\n"
    )
    for ad_file in out_dir.rglob("._*"):
        ad_file.unlink(missing_ok=True)
    print(f"[build_dataset] Done! Generated {n} Harbor tasks in {out_dir} ({time.time() - t0:.1f}s).")
    print(f"[build_dataset] Manifest saved to {manifest_path}")
    return manifest_rows


def main() -> None:
    parser = argparse.ArgumentParser(description="Programmatically build DCFEval Harbor benchmark")
    parser.add_argument("--n", type=int, default=12, help="Number of DCF tasks to generate (must be >= 10)")
    parser.add_argument("--seed", type=int, default=2026, help="Master random seed for reproducibility")
    parser.add_argument("--out", type=Path, default=Path("DCFEval"), help="Output Harbor dataset directory")
    parser.add_argument("--corpus", type=Path, default=Path("generator/corpus/real_company_baselines.json"))
    parser.add_argument("--refresh-corpus", action="store_true", help="Re-fetch real company corpus via API")
    parser.add_argument("--source", choices=["auto", "sec", "fmp"], default="auto")
    parser.add_argument("--proxy", type=str, default=None)
    parser.add_argument("--no-verify", action="store_true", help="Skip local LibreOffice self-verification gate")
    parser.add_argument("--no-clean", action="store_true", help="Do not delete existing output dir before building")
    args = parser.parse_args()

    build_dataset(
        n=args.n,
        seed=args.seed,
        out_dir=args.out,
        corpus_path=args.corpus,
        refresh_corpus=args.refresh_corpus,
        source=args.source,
        proxy=args.proxy,
        verify_oracle_locally=not args.no_verify,
        clean=not args.no_clean,
    )


if __name__ == "__main__":
    main()
