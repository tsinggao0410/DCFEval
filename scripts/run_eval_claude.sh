#!/usr/bin/env bash
set -euo pipefail
export PATH="/opt/homebrew/bin:$HOME/.local/bin:$PATH"

REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$REPO_ROOT"

# Load user-local OAuth token outside git repo (never committed, passed via host env only)
if [ -f "$HOME/.config/dcfeval/claude_oauth.env" ]; then
  # shellcheck disable=SC1091
  source "$HOME/.config/dcfeval/claude_oauth.env"
fi

MODEL="${1:-anthropic/claude-opus-5-5}"
COOLDOWN_SEC="${2:-25}"
RUN_ID="${3:-claude_opus_eval}"
shift $(( $# >= 3 ? 3 : $# )) || true
OUT_ROOT="jobs/${RUN_ID}"

ALLOW_ARGS=(
  --allow-agent-host api.anthropic.com
  --allow-agent-host claude.ai
  --allow-agent-host platform.claude.com
)
PROXY_ARGS=()
# Optional: when host requires local proxy (e.g. Colima host proxy http://192.168.5.2:7897)
# to reach Anthropic endpoints cleanly without TLS resets, export DCFEVAL_CONTAINER_PROXY.
if [ -n "${DCFEVAL_CONTAINER_PROXY:-}" ]; then
  PROXY_HOST="$(python3 -c 'from urllib.parse import urlsplit; import sys; print(urlsplit(sys.argv[1]).hostname or "")' "$DCFEVAL_CONTAINER_PROXY")"
  if [ -n "$PROXY_HOST" ]; then
    ALLOW_ARGS+=(--allow-agent-host "$PROXY_HOST")
    PROXY_ARGS+=(--ae "HTTP_PROXY=${DCFEVAL_CONTAINER_PROXY}" --ae "HTTPS_PROXY=${DCFEVAL_CONTAINER_PROXY}")
  fi
fi

if [ -n "${CLAUDE_CODE_OAUTH_TOKEN:-}" ]; then
  export CLAUDE_FORCE_OAUTH=1
  unset ANTHROPIC_API_KEY
  echo "Auth mode: Claude Max/Pro OAuth via host env (strict sequential -n 1, cooldown=${COOLDOWN_SEC}s)"
elif [ -n "${ANTHROPIC_API_KEY:-}" ]; then
  echo "Auth mode: Anthropic API Key via host env (strict sequential -n 1, cooldown=${COOLDOWN_SEC}s)"
else
  echo "ERROR: Neither CLAUDE_CODE_OAUTH_TOKEN nor ANTHROPIC_API_KEY is set." >&2
  exit 1
fi

mkdir -p "$OUT_ROOT"
if [ "$#" -gt 0 ]; then
  TASKS=("$@")
else
  TASKS=(DCFEval/dcf_*)
fi
TOTAL=${#TASKS[@]}

echo "=== Running Harbor Frontier Evaluation (Sequential Safe Mode) ==="
echo "Agent: claude-code | Model: $MODEL | Tasks: $TOTAL | Output: $OUT_ROOT"

IDX=0
for TASK_DIR in "${TASKS[@]}"; do
  IDX=$((IDX + 1))
  SLUG="$(basename "$TASK_DIR")"
  JOB_SUBDIR="${OUT_ROOT}/${SLUG}"

  # Helper: returns 0 iff a graded trial exists AND did NOT fail due to transient API/network error
  is_clean_graded() {
    python3 - "$1" <<'PY'
import json, sys
from pathlib import Path
root = Path(sys.argv[1])
if not root.exists():
    sys.exit(1)
for gr in root.rglob("grade_report.json"):
    tdir = gr.parent.parent
    rpath = tdir / "result.json"
    if rpath.exists():
        res = json.loads(rpath.read_text())
        exc = res.get("exception_info")
        if exc is None:
            sys.exit(0)
        etype = exc.get("exception_type") if isinstance(exc, dict) else str(exc)
        # Treat AgentTimeoutError as a real model outcome; retry UnknownApiError / network resets!
        if etype == "AgentTimeoutError":
            sys.exit(0)
sys.exit(1)
PY
  }

  # Resume support: skip if already finished cleanly (without transient API/network exception)
  if is_clean_graded "$JOB_SUBDIR"; then
    echo "[$IDX/$TOTAL] SKIP $SLUG (already cleanly graded in $JOB_SUBDIR)"
    continue
  fi
  rm -rf "$JOB_SUBDIR"

  for ATTEMPT in 1 2 3; do
    echo ""
    echo "[$IDX/$TOTAL] START $SLUG (attempt $ATTEMPT/3) at $(date '+%H:%M:%S')"
    rm -rf "$JOB_SUBDIR"
    harbor run \
      -p "$TASK_DIR" \
      -a claude-code \
      -m "$MODEL" \
      -n 1 \
      -o "$OUT_ROOT" \
      --job-name "$SLUG" \
      --ak disable_web_search=true \
      --ak max_turns=45 \
      "${ALLOW_ARGS[@]}" \
      ${PROXY_ARGS[@]+"${PROXY_ARGS[@]}"} || echo "[$IDX/$TOTAL] WARN $SLUG exited non-zero"

    if is_clean_graded "$JOB_SUBDIR"; then
      break
    fi
    echo "[$IDX/$TOTAL] Transient API/network error for $SLUG; retrying in 20s..."
    sleep 20
  done

  if [ "$IDX" -lt "$TOTAL" ] && [ "$COOLDOWN_SEC" -gt 0 ]; then
    echo "[$IDX/$TOTAL] Cooldown ${COOLDOWN_SEC}s before next task..."
    sleep "$COOLDOWN_SEC"
  fi
done

echo ""
echo "=== Summarizing Run: $OUT_ROOT ==="
.venv/bin/python scripts/summarize_results.py "$OUT_ROOT" --out-json "results/${RUN_ID}_summary.json"
