#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
CODEX_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
PID_FILE="$CODEX_DIR/.feishu-report-bot.pid"
LOG_FILE="$CODEX_DIR/feishu-report-bot.log"

if [[ -f "$PID_FILE" ]]; then
  pid="$(cat "$PID_FILE")"
  if [[ -n "$pid" ]] && kill -0 "$pid" 2>/dev/null; then
    echo "百事通机器人服务运行中，PID: $pid"
  else
    echo "百事通机器人服务未运行，但 PID 文件存在。"
  fi
else
  echo "百事通机器人服务未运行。"
fi

echo "本地健康检查:"
curl -s http://127.0.0.1:8787/health || true
echo
echo "日志: $LOG_FILE"
