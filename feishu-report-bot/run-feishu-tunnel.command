#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
CODEX_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
LOG_FILE="$CODEX_DIR/feishu-cloudflared-tunnel.log"

echo "启动百事通机器人 HTTPS 临时隧道..."
echo "本地服务: http://127.0.0.1:8787"
echo "日志: $LOG_FILE"
echo "关闭这个窗口会停止 HTTPS 隧道。"
echo

cloudflared tunnel --url http://127.0.0.1:8787 2>&1 | tee "$LOG_FILE"
