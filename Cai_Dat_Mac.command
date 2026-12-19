#!/bin/bash
# Cài / cập nhật add-in "Duy Bảo - Word Tools" cho Word trên macOS.
# Tải manifest.xml mới nhất từ GitHub Pages vào thư mục add-in của Word rồi mở lại Word.

URL="https://dbao8425.github.io/Thesis-Support-Tool-for-Word-macOS-_VN/manifest.xml"
WEF="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"

echo "Đang tải manifest mới nhất…"
mkdir -p "$WEF"
if ! curl -fsSL "$URL?t=$(date +%s)" -o "$WEF/manifest.xml.tmp"; then
    echo "Không tải được manifest. Kiểm tra kết nối mạng rồi chạy lại."
    read -r -p "Nhấn Enter để đóng…" _
    exit 1
fi
mv "$WEF/manifest.xml.tmp" "$WEF/manifest.xml"
rm -f "$WEF/manifest-hsk-test.xml"
echo "Đã cài manifest vào $WEF"

if pgrep -x "Microsoft Word" >/dev/null; then
    echo "Đang khởi động lại Word…"
    osascript -e 'quit app "Microsoft Word"'
    while pgrep -x "Microsoft Word" >/dev/null; do sleep 1; done
fi
open -a "Microsoft Word"
echo "Xong. Mở tab Duy Bảo trong Word."
