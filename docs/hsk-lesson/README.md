# Soạn bài HSK

Nút **Soạn bài HSK** trên tab **Duy Bảo** mở bảng chuẩn hóa bài học. Tính năng đã chạy ổn trong Word cho Mac (17/12/2026). Bảng này chuyển markdown thô của Gemini (đã dán vào Word bằng Cmd+V) thành bài học trình bày theo mẫu 学习资料.

## Cách dùng

1. Trong Google AI Studio, bấm biểu tượng sao chép của câu trả lời, rồi dán vào Word bằng **Cmd+V**.
2. Bấm **Soạn bài HSK** → **Chuẩn hóa bài học**. Không cần bôi đen.
3. Nếu chưa ưng kết quả, bấm **Cmd+Z** để hoàn tác.

Hướng dẫn chi tiết cho người tiếp nhận: [HANDOFF.md](HANDOFF.md).

## Mã nguồn

| File | Vai trò |
|---|---|
| `src/hsk/mdParser.js` | Đọc markdown thành danh sách đoạn (kiểu, danh sách, đậm/nghiêng) và xác định vùng của từng bài. Không phụ thuộc Word. |
| `src/hsk/ooxmlBuilder.js` | Tạo OOXML: styles, numbering (mỗi danh sách một `w:num` riêng nên tự đánh lại từ 1) và nội dung. |
| `src/hsk/hsk.js`, `hsk.html`, `hsk.css` | Task pane và phần làm việc với Word (tìm bài, `insertOoxml`, sửa kiểu, khổ giấy). |
| `scripts/hsk-test.js` | Kiểm thử bằng Node trên `sample_gemini_output.md` (`npm run test:hsk`). |
| `scripts/make-test-manifest.js` | Tạo `manifest-hsk-test.xml` cho bản thử ở `gh-pages/hsk-test/`. |

## Dữ liệu mẫu

- `sample_gemini_output.md`: output thật của Gemini (bài 1, cuốn 2).
- `reference_lesson.docx`: kết quả mẫu cần đạt.

## Khác với reference_lesson.docx

- Ký hiệu đầu dòng theo đặc tả: `•`, `o`, `▪`. Bản mẫu dùng `•`, `–`, `•`.
- Mục danh sách dùng kiểu **List Paragraph**, đoạn thường dùng **Normal**. Bản mẫu dùng Compact, Body Text và First Paragraph.
- **List Paragraph căn trái** chứ không căn đều. Bản mẫu bật tùy chọn tương thích "không giãn chữ ở dòng kết thúc bằng Shift+Enter", mà add-in không bật được tùy chọn này. Nếu căn đều, dòng tiếng Trung trước ngắt dòng mềm sẽ bị giãn chữ rất thưa.
- Heading 3 có bật keep with next (theo đặc tả). Bản mẫu thì không bật.
