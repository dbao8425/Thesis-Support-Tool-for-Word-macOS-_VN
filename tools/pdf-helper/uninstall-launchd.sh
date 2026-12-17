#!/bin/bash
# Gỡ bỏ dịch vụ nền xuất PDF HSK trên macOS.

set -euo pipefail

APP_DIR="$HOME/Library/Application Support/DuyBao-HSK-PDF-Helper"
PLIST="$HOME/Library/LaunchAgents/com.duybao.hsk-pdf-helper.plist"

launchctl bootout "gui/$(id -u)" "$PLIST" 2>/dev/null || true
rm -f "$PLIST"
rm -rf "$APP_DIR"
echo "Đã gỡ dịch vụ xuất PDF HSK."
