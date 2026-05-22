#!/bin/zsh
set -eu

SERVICE="${1:-Wi-Fi}"
LOG_FILE="$HOME/Library/Logs/codex-cvte-proxy-bypass.log"

DOMAINS=(
  "127.0.0.1"
  "192.168.0.0/16"
  "10.0.0.0/8"
  "172.16.0.0/12"
  "localhost"
  "*.local"
  "*.crashlytics.com"
  "<local>"
  "ptc.gz.cvte.cn"
  "*.gz.cvte.cn"
  "*.cvte.cn"
)

/usr/sbin/networksetup -setautoproxystate "$SERVICE" off
/usr/sbin/networksetup -setproxybypassdomains "$SERVICE" "${DOMAINS[@]}"

{
  /bin/date "+%Y-%m-%d %H:%M:%S"
  /bin/echo "Applied CVTE/PTC proxy bypass for $SERVICE"
  /usr/sbin/networksetup -getproxybypassdomains "$SERVICE"
  /bin/echo "---"
} >> "$LOG_FILE" 2>&1
