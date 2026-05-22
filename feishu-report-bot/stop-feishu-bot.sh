#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
CODEX_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
PID_FILE="$CODEX_DIR/.feishu-report-bot.pid"

if [[ ! -f "$PID_FILE" ]]; then
  echo "百事通机器人服务未记录 PID。"
  exit 0
fi

pid="$(cat "$PID_FILE")"
if [[ -z "$pid" ]] || ! kill -0 "$pid" 2>/dev/null; then
  echo "百事通机器人服务未运行。"
  rm -f "$PID_FILE"
  exit 0
fi

kill "$pid"
rm -f "$PID_FILE"
echo "百事通机器人服务已停止，PID: $pid"
