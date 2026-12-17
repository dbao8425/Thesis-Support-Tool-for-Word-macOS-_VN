#!/bin/bash
# Cài đặt dịch vụ nền xuất PDF A4 cho Word Add-in "Soạn bài HSK" trên macOS.
# Sao chép server.js vào ~/Library/Application Support để chạy độc lập (không phụ thuộc ổ đĩa ngoài).

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
APP_DIR="$HOME/Library/Application Support/DuyBao-HSK-PDF-Helper"
PLIST="$HOME/Library/LaunchAgents/com.duybao.hsk-pdf-helper.plist"
LABEL="com.duybao.hsk-pdf-helper"
NODE_BIN="$(command -v node || true)"

if [ -z "$NODE_BIN" ]; then
    echo "Lỗi: Không tìm thấy Node.js (node). Hãy cài Node.js trước."
    exit 1
fi

mkdir -p "$APP_DIR" "$HOME/Library/LaunchAgents"
cp "$SCRIPT_DIR/server.js" "$APP_DIR/server.js"
chmod +x "$APP_DIR/server.js"

cat > "$PLIST" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>Label</key>
    <string>$LABEL</string>
    <key>ProgramArguments</key>
    <array>
        <string>$NODE_BIN</string>
        <string>$APP_DIR/server.js</string>
    </array>
    <key>RunAtLoad</key>
    <true/>
    <key>KeepAlive</key>
    <true/>
    <key>StandardOutPath</key>
    <string>$APP_DIR/helper.log</string>
    <key>StandardErrorPath</key>
    <string>$APP_DIR/helper.err.log</string>
</dict>
</plist>
EOF

launchctl bootout "gui/$(id -u)" "$PLIST" 2>/dev/null || true
launchctl bootstrap "gui/$(id -u)" "$PLIST"
sleep 1

if curl -fsS "http://127.0.0.1:18425/health" >/dev/null 2>&1; then
    echo "Đã cài và bật dịch vụ xuất PDF HSK thành công!"
    curl -fsS "http://127.0.0.1:18425/health"
    echo ""
else
    echo "Cảnh báo: Đã cài LaunchAgent nhưng chưa kết nối được /health. Xem log tại $APP_DIR/helper.err.log"
    exit 1
fi
