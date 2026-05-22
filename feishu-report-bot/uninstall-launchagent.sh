#!/usr/bin/env bash
set -euo pipefail

UID_VALUE="$(id -u)"
TARGET_PLIST="$HOME/Library/LaunchAgents/com.xiaoqian.feishu-report-bot.plist"

launchctl bootout "gui/$UID_VALUE" "$TARGET_PLIST" 2>/dev/null || true
rm -f "$TARGET_PLIST"
echo "LaunchAgent 已卸载。"
