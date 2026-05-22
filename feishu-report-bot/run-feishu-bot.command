#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"
echo "启动百事通机器人飞书回调服务..."
echo "本地地址: http://127.0.0.1:8787"
echo "健康检查: http://127.0.0.1:8787/health"
echo "关闭这个窗口会停止服务。"
echo
python3 "$SCRIPT_DIR/feishu_report_bot.py"
