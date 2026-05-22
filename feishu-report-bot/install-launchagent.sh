#!/usr/bin/env bash
set -euo pipefail

UID_VALUE="$(id -u)"
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
CODEX_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
TARGET_DIR="$HOME/Library/LaunchAgents"
TARGET_PLIST="$TARGET_DIR/com.xiaoqian.feishu-report-bot.plist"

mkdir -p "$TARGET_DIR"
cat > "$TARGET_PLIST" <<PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key>
  <string>com.xiaoqian.feishu-report-bot</string>
  <key>ProgramArguments</key>
  <array>
    <string>/usr/bin/env</string>
    <string>python3</string>
    <string>${CODEX_DIR}/feishu-report-bot/feishu_report_bot.py</string>
  </array>
  <key>WorkingDirectory</key>
  <string>${CODEX_DIR}/feishu-report-bot</string>
  <key>RunAtLoad</key>
  <true/>
  <key>KeepAlive</key>
  <true/>
  <key>EnvironmentVariables</key>
  <dict>
    <key>PYTHONUNBUFFERED</key>
    <string>1</string>
    <key>CODEX_REPORT_HOME</key>
    <string>${CODEX_DIR}</string>
  </dict>
  <key>StandardOutPath</key>
  <string>${CODEX_DIR}/feishu-report-bot.log</string>
  <key>StandardErrorPath</key>
  <string>${CODEX_DIR}/feishu-report-bot.err.log</string>
</dict>
</plist>
PLIST

launchctl bootout "gui/$UID_VALUE" "$TARGET_PLIST" 2>/dev/null || true
launchctl bootstrap "gui/$UID_VALUE" "$TARGET_PLIST"
launchctl enable "gui/$UID_VALUE/com.xiaoqian.feishu-report-bot"
launchctl kickstart -k "gui/$UID_VALUE/com.xiaoqian.feishu-report-bot"

echo "LaunchAgent 已安装并启动。"
echo "服务地址: http://127.0.0.1:8787"
echo "日志: $CODEX_DIR/feishu-report-bot.log"
echo "错误日志: $CODEX_DIR/feishu-report-bot.err.log"
