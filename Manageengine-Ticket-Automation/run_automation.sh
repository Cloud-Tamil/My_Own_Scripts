#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PY_SCRIPT="${ROOT_DIR}/python/sdp_automation.py"

if ! command -v python3 >/dev/null 2>&1; then
  echo "Error: python3 is required (Python 3.9+)." >&2
  exit 1
fi

usage() {
  cat <<'EOF'
ManageEngine ServiceDesk Plus v3 Automation (Python / Bash)

Usage:
  ./run_automation.sh extract [--excel MyTickets.xlsx]
  ./run_automation.sh validate [--excel MyTickets.xlsx]
  ./run_automation.sh add-row --operation CREATE --account "J&B Medicals" --subject "..."
  ./run_automation.sh test-connection
  ./run_automation.sh discover
  ./run_automation.sh export-sdp [--limit 100] [--subject "Health Check"]
  ./run_automation.sh dry-run [--excel MyTickets.xlsx]
  ./run_automation.sh create [--excel MyTickets.xlsx]
  ./run_automation.sh lifecycle --approve-destructive --approval-reference "CHG-2026-0412"
  ./run_automation.sh run --mode FULL_EXECUTION --approve-destructive --approval-reference "CHG-2026-0412"

Environment:
  export SDP_API_TOKEN="your-manageengine-api-token"
EOF
}

if [[ $# -lt 1 ]]; then
  usage
  exit 1
fi

CMD="$1"
shift

case "$CMD" in
  extract)
    python3 "$PY_SCRIPT" extract "$@"
    ;;
  validate)
    python3 "$PY_SCRIPT" validate "$@"
    ;;
  add-row)
    python3 "$PY_SCRIPT" add-row "$@"
    ;;
  test-connection)
    python3 "$PY_SCRIPT" test-connection "$@"
    ;;
  discover)
    python3 "$PY_SCRIPT" discover "$@"
    ;;
  export-sdp)
    python3 "$PY_SCRIPT" export-sdp "$@"
    ;;
  dry-run)
    python3 "$PY_SCRIPT" run --mode DRY_RUN "$@"
    ;;
  create)
    python3 "$PY_SCRIPT" run --mode CREATE_ONLY "$@"
    ;;
  lifecycle)
    python3 "$PY_SCRIPT" run --mode CREATE_AND_LIFECYCLE "$@"
    ;;
  run)
    python3 "$PY_SCRIPT" run "$@"
    ;;
  -h|--help|help)
    usage
    ;;
  *)
    echo "Unknown command: $CMD" >&2
    usage
    exit 1
    ;;
esac
