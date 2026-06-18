#!/usr/bin/env bash
# Runs on the remote Linux test server via SSH.
# Do not run this directly on Windows.

set -euo pipefail

: "${REMOTE_TEST_DIR:?REMOTE_TEST_DIR is required}"
: "${TEST_MODULE:?TEST_MODULE is required}"
: "${TARGET_IP:?TARGET_IP is required}"
: "${PLATFORM:?PLATFORM is required}"
: "${TIMEOUT:?TIMEOUT is required}"
: "${REMOTE_LOG_PATH:?REMOTE_LOG_PATH is required}"
: "${OPENWRT_SSH_USER:?OPENWRT_SSH_USER is required}"
: "${OPENWRT_SSH_PASSWORD:?OPENWRT_SSH_PASSWORD is required}"

LOG_CLI_LEVEL="${LOG_CLI_LEVEL:-DEBUG}"
mkdir -p "$(dirname "$REMOTE_LOG_PATH")"

cd "$REMOTE_TEST_DIR"

if [[ ! -x ./dpytest ]]; then
  echo "ERROR: dpytest not found or not executable in $REMOTE_TEST_DIR" >&2
  exit 1
fi

echo "=== Remote test run started ==="
echo "Host     : $(hostname)"
echo "Directory: $REMOTE_TEST_DIR"
echo "Target   : $TARGET_IP"
echo "Module   : $TEST_MODULE"
echo "Log file : $REMOTE_LOG_PATH"
echo "=============================="

export OPENWRT_SSH_USER OPENWRT_SSH_PASSWORD

./dpytest "$TEST_MODULE" \
  --timeout="$TIMEOUT" \
  --target "$TARGET_IP" \
  --platform "$PLATFORM" \
  -s -vv \
  --log-cli-level="$LOG_CLI_LEVEL" \
  2>&1 | tee "$REMOTE_LOG_PATH"

echo "=== Remote test run finished ==="
echo "Log saved to: $REMOTE_LOG_PATH"
