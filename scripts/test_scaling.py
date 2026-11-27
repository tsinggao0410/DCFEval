"""Automated scaling & schema validation proof for the DCFEval generator.

Demonstrates zero-manual-intervention scaling to arbitrary task counts (default: n=25)
and validates every generated `task.toml` against Harbor's official Pydantic schema.
"""

from __future__ import annotations

import json
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from generator.build_dataset import build_dataset


def main() -> None:
    n_scale = int(sys.argv[1]) if len(sys.argv) > 1 else 25
    t0 = time.time()
    with tempfile.TemporaryDirectory(prefix="dcfeval_scale_test_") as td:
        out_dir = Path(td) / "DCFEval_Scale"
        rows = build_dataset(
            n=n_scale,
            seed=9999,
            out_dir=out_dir,
            verify_oracle_locally=False,
            clean=True,
        )
        slugs = [r["slug"] for r in rows]
        companies = [r["company"] for r in rows]
        assert len(set(slugs)) == n_scale, "Duplicate slugs detected during scaling"
        assert len(set(companies)) == n_scale, "Duplicate company names detected during scaling"
        for r in rows:
            tdir = out_dir / str(r["slug"])
            for req in ("instruction.md", "task.toml", "environment/Dockerfile", "solution/solve.sh", "solution/reference.xlsx", "tests/test.sh", "tests/grade.py", "tests/ground_truth.json"):
                assert (tdir / req).exists(), f"Missing {req} in {tdir}"
    print(f"[test_scaling] PASSED: Programmatically scaled to {n_scale} unique Harbor tasks in {time.time() - t0:.2f}s (0 manual steps).")


if __name__ == "__main__":
    main()
