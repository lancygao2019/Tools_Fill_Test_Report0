#!/usr/bin/env bash
# One-click: remote pytest on Linux test server -> download log -> fill Excel -> Word report
#
# For Windows: use Git Bash (comes with Git for Windows) or WSL.
#
# First-time setup:
#   1. cp run_and_report.config.example run_and_report.config
#   2. Edit run_and_report.config (REMOTE_HOST, TARGET_IP, EXCEL_FILE, ...)
#   3. export OPENWRT_SSH_PASSWORD=your_password
#   4. Ensure SSH key login works: ssh REMOTE_USER@REMOTE_HOST
#
# Usage:
#   ./run_and_report.sh
#   ./run_and_report.sh --config my.config
#   ./run_and_report.sh --test-module tests/network/wifi/test_wps.py
#   ./run_and_report.sh --skip-test          # only generate report from existing log
#   ./run_and_report.sh --skip-report        # only run remote test and download log

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"

CONFIG_FILE="$SCRIPT_DIR/run_and_report.config"
SKIP_TEST=0
SKIP_REPORT=0

usage() {
  cat <<'EOF'
Usage: ./run_and_report.sh [options]

Options:
  --config FILE       Config file (default: run_and_report.config)
  --test-module PATH  Override TEST_MODULE for this run
  --target IP         Override TARGET_IP for this run
  --run-name NAME     Override RUN_NAME for this run
  --skip-test         Skip remote pytest; use existing local log
  --skip-report       Skip Excel/report generation; only run remote test
  -h, --help          Show this help
EOF
}

while [[ $# -gt 0 ]]; do
  case "$1" in
    --config)
      CONFIG_FILE="$2"
      shift 2
      ;;
    --test-module)
      TEST_MODULE_OVERRIDE="$2"
      shift 2
      ;;
    --target)
      TARGET_IP_OVERRIDE="$2"
      shift 2
      ;;
    --run-name)
      RUN_NAME_OVERRIDE="$2"
      shift 2
      ;;
    --skip-test)
      SKIP_TEST=1
      shift
      ;;
    --skip-report)
      SKIP_REPORT=1
      shift
      ;;
    -h|--help)
      usage
      exit 0
      ;;
    *)
      echo "Unknown option: $1" >&2
      usage
      exit 1
      ;;
  esac
done

if [[ ! -f "$CONFIG_FILE" ]]; then
  echo "Config not found: $CONFIG_FILE" >&2
  echo "Copy run_and_report.config.example to run_and_report.config and edit it." >&2
  exit 1
fi

# shellcheck disable=SC1090
source "$CONFIG_FILE"

TEST_MODULE="${TEST_MODULE_OVERRIDE:-$TEST_MODULE}"
TARGET_IP="${TARGET_IP_OVERRIDE:-$TARGET_IP}"
RUN_NAME="${RUN_NAME_OVERRIDE:-$RUN_NAME}"
REMOTE_LOG_PATH="${REMOTE_LOG_DIR%/}/$(basename "$LOG_FILE")"
LOCAL_LOG_PATH="$SCRIPT_DIR/$LOG_FILE"
LOCAL_EXCEL_PATH="$SCRIPT_DIR/$EXCEL_FILE"
REMOTE_SCRIPT_LOCAL="$SCRIPT_DIR/remote/run_tests.sh"
REMOTE_SCRIPT_REMOTE="/tmp/wl_run_tests_$$.sh"

require_cmd() {
  if ! command -v "$1" >/dev/null 2>&1; then
    echo "Required command not found: $1" >&2
    exit 1
  fi
}

run_remote_test() {
  require_cmd ssh
  require_cmd scp

  if [[ -z "${OPENWRT_SSH_PASSWORD:-}" ]]; then
    echo "OPENWRT_SSH_PASSWORD is not set." >&2
    echo "Example: export OPENWRT_SSH_PASSWORD=your_password" >&2
    exit 1
  fi

  if [[ ! -f "$REMOTE_SCRIPT_LOCAL" ]]; then
    echo "Missing remote script: $REMOTE_SCRIPT_LOCAL" >&2
    exit 1
  fi

  echo "[1/4] Upload remote test script..."
  scp -q "$REMOTE_SCRIPT_LOCAL" "${REMOTE_USER}@${REMOTE_HOST}:${REMOTE_SCRIPT_REMOTE}"

  echo "[2/4] Run pytest on ${REMOTE_USER}@${REMOTE_HOST} (this may take hours)..."
  ssh "${REMOTE_USER}@${REMOTE_HOST}" \
    "REMOTE_TEST_DIR='${REMOTE_TEST_DIR}' \
     TEST_MODULE='${TEST_MODULE}' \
     TARGET_IP='${TARGET_IP}' \
     PLATFORM='${PLATFORM}' \
     TIMEOUT='${TIMEOUT}' \
     LOG_CLI_LEVEL='${LOG_CLI_LEVEL}' \
     REMOTE_LOG_PATH='${REMOTE_LOG_PATH}' \
     OPENWRT_SSH_USER='${OPENWRT_SSH_USER}' \
     OPENWRT_SSH_PASSWORD='${OPENWRT_SSH_PASSWORD}' \
     bash '${REMOTE_SCRIPT_REMOTE}'; \
     rm -f '${REMOTE_SCRIPT_REMOTE}'"

  echo "[3/4] Download log to ${LOCAL_LOG_PATH}..."
  scp -q "${REMOTE_USER}@${REMOTE_HOST}:${REMOTE_LOG_PATH}" "$LOCAL_LOG_PATH"
}

run_local_report() {
  require_cmd python3

  if [[ ! -f "$LOCAL_LOG_PATH" ]]; then
    echo "Log file not found: $LOCAL_LOG_PATH" >&2
    exit 1
  fi
  if [[ ! -f "$LOCAL_EXCEL_PATH" ]]; then
    echo "Excel template not found: $LOCAL_EXCEL_PATH" >&2
    echo "Copy your .xlsx template into: $SCRIPT_DIR" >&2
    exit 1
  fi

  echo "[4/4] Generate Excel + report..."
  python3 -c "import openpyxl, docx" 2>/dev/null || pip3 install -r "$SCRIPT_DIR/requirements.txt"

  ARGS=(
    "$SCRIPT_DIR/fill_test_results.py"
    -l "$LOCAL_LOG_PATH"
    -e "$LOCAL_EXCEL_PATH"
    --run-name "$RUN_NAME"
  )

  if [[ -n "${OUTPUT_EXCEL:-}" ]]; then
    ARGS+=(-o "$SCRIPT_DIR/$OUTPUT_EXCEL")
  fi
  if [[ -n "${OUTPUT_REPORT:-}" ]]; then
    ARGS+=(-r "$SCRIPT_DIR/$OUTPUT_REPORT")
  fi

  python3 "${ARGS[@]}"
}

echo "========================================"
echo " run_and_report (Windows Git Bash / WSL)"
echo "========================================"
echo "Remote : ${REMOTE_USER}@${REMOTE_HOST}"
echo "Target : ${TARGET_IP}"
echo "Module : ${TEST_MODULE}"
echo "Log    : ${LOG_FILE}"
echo "Excel  : ${EXCEL_FILE}"
echo "Run    : ${RUN_NAME}"
echo "========================================"

if [[ "$SKIP_TEST" -eq 0 ]]; then
  run_remote_test
else
  echo "[skip] Remote test skipped (--skip-test)"
fi

if [[ "$SKIP_REPORT" -eq 0 ]]; then
  run_local_report
else
  echo "[skip] Report generation skipped (--skip-report)"
fi

echo ""
echo "Done."
echo "  Log   : $LOCAL_LOG_PATH"
if [[ "$SKIP_REPORT" -eq 0 ]]; then
  if [[ -n "${OUTPUT_REPORT:-}" ]]; then
    echo "  Report: $SCRIPT_DIR/$OUTPUT_REPORT"
  else
    stem="${LOG_FILE%.txt}"
    echo "  Report: $SCRIPT_DIR/${stem}_${RUN_NAME}_Test_Report.docx"
  fi
fi
