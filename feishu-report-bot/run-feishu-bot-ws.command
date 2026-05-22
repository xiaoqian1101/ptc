#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"
echo "启动百事通机器人长连接服务..."
echo "此模式不需要 cloudflared，不需要公网回调地址。"
echo "飞书后台订阅方式请选择：使用长连接接收事件。"
echo "关闭这个窗口会停止机器人服务。"
echo
python3 "$SCRIPT_DIR/feishu_report_bot_ws.py"
