#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
CODEX_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
BOT_DIR="$CODEX_DIR/feishu-report-bot"
PID_FILE="$CODEX_DIR/.feishu-report-bot.pid"
LOG_FILE="$CODEX_DIR/feishu-report-bot.log"

if [[ -f "$PID_FILE" ]]; then
  old_pid="$(cat "$PID_FILE")"
  if [[ -n "$old_pid" ]] && kill -0 "$old_pid" 2>/dev/null; then
    echo "百事通机器人服务已在运行，PID: $old_pid"
    echo "日志: $LOG_FILE"
    exit 0
  fi
fi

cd "$BOT_DIR"
nohup python3 "$BOT_DIR/feishu_report_bot.py" > "$LOG_FILE" 2>&1 &
pid="$!"
echo "$pid" > "$PID_FILE"
sleep 1

if kill -0 "$pid" 2>/dev/null; then
  echo "百事通机器人服务已启动，PID: $pid"
  echo "本地地址: http://127.0.0.1:8787"
  echo "健康检查: http://127.0.0.1:8787/health"
  echo "日志: $LOG_FILE"
else
  echo "启动失败，请查看日志: $LOG_FILE"
  exit 1
fi
