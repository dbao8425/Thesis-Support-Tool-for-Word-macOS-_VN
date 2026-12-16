# Bàn giao: tính năng "Soạn bài HSK"

Tài liệu này dành cho AI agent tiếp nhận (Antigravity hoặc agent khác). Cập nhật ngày 16/12/2026.

## 1. Tính năng làm gì

Người dùng học giáo trình 《新HSK教程》. Mỗi bài, họ cho Gemini (Google AI Studio) soạn tài liệu học và nhận về **markdown thô**. Họ dán markdown này vào Word trên Mac bằng Cmd+V, rồi bấm nút **Soạn bài HSK → Chuẩn hóa bài học**. Công cụ chuyển markdown thành bài học trình bày theo mẫu 学习资料 (xem `reference_lesson.docx`).

Đặc tả đầy đủ (do người dùng viết) có các phần: luồng sử dụng, định dạng đầu vào, bảng kiểu, quy tắc chuyển đổi, các bẫy đã gặp, kiểm thử. Bản tóm tắt nằm ở mục 4 bên dưới. Dữ liệu mẫu:
- `docs/hsk-lesson/sample_gemini_output.md`: đầu vào thật (bài 1, cuốn 2).
- `docs/hsk-lesson/reference_lesson.docx`: kết quả mẫu cần đạt.

## 2. Hiện trạng

| Hạng mục | Trạng thái |
|---|---|
| Code tính năng | Đã merge vào `main` (PR #1) |
| Bản chạy thật | Đã deploy lên nhánh `gh-pages` (thư mục gốc), manifest `Version 1.1.0.0` |
| Bản thử | `gh-pages/hsk-test/` cùng `manifest-hsk-test.xml` (Id riêng, tab "Duy Bảo (thử)"). Có thể xóa khi không cần nữa |
| Test Node | `npm run test:hsk`: 31/31 đạt |
| So với bản mẫu | Đã render bằng LibreOffice. Hai bản đều 11 trang, bố cục khớp |
| **Chạy trong Word thật** | **Chưa kiểm thử.** Mới chỉ chạy với Office.js giả lập |
| PR #2 | Đang mở: `Cai_Dat_Mac.command` (cài manifest một bước) và hướng dẫn trong README. Chưa chạy thử trên Mac |

Việc cần làm trước tiên là chạy trong Word thật trên Mac theo mục 6, rồi sửa những gì lệch.

## 3. Kiến trúc

Add-in là Office.js task pane, viết bằng JavaScript thuần, build bằng webpack và host trên GitHub Pages. Không có VBA hay AppleScript.

```
manifest.xml                 Ribbon tab "Duy Bảo": Format Tables | Cập nhật Add-in | Soạn bài HSK
src/taskpane/                Trang định dạng bảng (có sẵn từ trước, không sửa)
src/hsk/mdParser.js          Markdown → danh sách block; xác định vùng bài (không phụ thuộc Word)
src/hsk/ooxmlBuilder.js      Block → OOXML (styles.xml, numbering.xml, document.xml)
src/hsk/hsk.js               Task pane: đọc đoạn văn, insertOoxml, sửa kiểu, đặt trang, báo cáo
src/hsk/hsk.html, hsk.css    Giao diện (dùng chung taskpane.css)
assets/hsk-*.png             Icon nút
scripts/hsk-test.js          Test Node
scripts/make-test-manifest.js Tạo manifest-hsk-test.xml
webpack.config.js            Có thêm entry "hsk"
```

### Luồng xử lý (`hsk.js` → `normalizeLessons`)

1. Đọc mọi đoạn văn trong body: `text`, `styleBuiltIn`, `tableNestingLevel`.
2. Gọi `findRegions()` để tìm vùng bài:
   - Đoạn `# 第…课` mở một vùng mới. Vùng kéo dài đến dòng `# 第…课` có tiêu đề **khác**, hoặc đến một đoạn Heading 1 dạng `第…课`, hoặc đến hết tài liệu.
   - Dòng `# 第…课` có **cùng** tiêu đề với bài đang xét là tên bài lặp: không mở vùng mới, parser sẽ xóa nó.
   - Markdown bắt đầu bằng `##` nằm sau một bài đã chuẩn hóa thì là vùng `continuation` (phần tiếp của bài đó). Người dùng đã duyệt quy tắc này.
   - Markdown bắt đầu bằng `##` khi phía trên chưa có bài nào thì là `orphan` và báo thiếu tên bài.
3. Không có vùng nào thì hiện một trong ba thông báo:
   - Thiếu tên bài: "Không tìm thấy tên bài (# 第…课)…".
   - Không có markdown: "Không tìm thấy markdown…".
   - Không còn bài chưa chuẩn hóa.
4. Phân tích **toàn bộ** các vùng trước khi sửa. Nếu một vùng có hơn 3 dòng mà không có ký hiệu markdown nào thì báo "không có markdown" và dừng.
5. Đi từ dưới lên, mỗi vùng chạy một lệnh `range.insertOoxml(pkg, "Replace")`. Phần nội dung vì vậy chỉ tốn một bước Undo.
6. Dọn đoạn trống thừa do `insertOoxml` để lại. Riêng đoạn cuối tài liệu thì không xóa mà chỉ đưa về kiểu Normal.
7. Gọi `applyStyles()` để đặt lại thông số kiểu bằng Style API (xem mục 5).
8. Gọi `applyPageSetup()` để đặt A4 (595×842 pt) và lề 42,55 pt.
9. Hiện báo cáo: số từ, số dòng hội thoại, số điểm ngữ pháp, số bài tập, cặp ví dụ bị lẻ, và ghi chú về font.

### Mô hình block (`mdParser.parseLesson`)

```js
{ style: "Heading1"|"Heading2"|"Heading3"|"IntenseQuote"|"Normal"|"ListParagraph"|"Hoithoai",
  list: null | { kind: "num"|"bullet", numId, level: 0..2 },
  runs: [ { t, b, i } | { br: true } ] }
```
- `numId = 1`: danh sách gạch đầu dòng dùng chung (•, o, ▪).
- `numId ≥ 2`: mỗi danh sách đánh số có một `w:num` riêng với `startOverride = 1`. Nhờ vậy mỗi Heading 3 hay mỗi nhãn tự đánh lại từ 1.
- Parser chạy theo từng dòng. Trạng thái gồm phần hiện tại (`vocab`, `text`, `grammar`, `exercise`, `answer`), từ đang học, nhãn đang mở và cặp ví dụ đang mở. Cấp được xác định theo **nhãn**, không theo số gõ tay hay độ thụt (bẫy 1 và 2 trong đặc tả).

## 4. Quy tắc chuyển đổi đã cài (tóm tắt đặc tả)

- `**x**` thành đậm, `*x*` thành nghiêng, `***x***` thành đậm nghiêng, `` `x` `` thành đậm. Dấu `*` hoặc `` ` `` đứng lẻ (không có cặp) được giữ nguyên là chữ.
- Bỏ dấu `>` ở đầu dòng, bỏ `---`, bỏ dòng trống. Không tạo đường kẻ ngang ở đâu cả.
- **Tên bài:** Heading 1. Dòng thường ngay sau là Intense Quote. Tên bài lặp lại thì xóa cả dòng nghĩa đi kèm.
- **生词:**
  - Mỗi từ là một mục đánh số cấp 1, bỏ số gõ tay, chữ Hán của từ in đậm.
  - Mỗi nhãn là gạch đầu dòng cấp 2, nhãn đậm nghiêng.
  - Mỗi cặp ví dụ là một gạch đầu dòng cấp 3: câu Trung, ngắt dòng mềm, câu Việt in nghiêng. Từ đang học được in đậm trong câu Trung.
  - Mỗi dòng cụm từ hoặc khung câu là gạch đầu dòng cấp 3.
  - Khung "📌 Danh từ riêng": nhãn là đoạn thường, mỗi dòng là gạch đầu dòng cấp 1.
- **课文:**
  - Xóa phiên bản luyện tập và dòng "Phiên bản gốc:".
  - Dòng thoại dùng kiểu "Hội thoại", chỉ tên người nói in đậm.
  - Đoạn văn liền khối là đoạn thường.
  - 口语练习 là danh sách đánh số.
- **语法:**
  - Nhãn Lý thuyết, Lưu ý, Ví dụ là đoạn thường đậm nghiêng.
  - Lưu ý là danh sách đánh số. Dòng con thụt `   - ` là gạch đầu dòng cấp 2.
  - Mỗi cặp ví dụ là một mục đánh số.
- **练习 / 答案:** mỗi câu `N.` là một mục đánh số. Dòng thụt ≥ 2 dấu cách được nối vào cùng mục bằng ngắt dòng mềm. Giữ nguyên `____` và khoảng trắng toàn góc.
- **Không đổi chữ:** chỉ cắt dấu cách ASCII, không bao giờ cắt khoảng trắng toàn góc U+3000.
- **Cặp ví dụ bị lẻ:** vẫn tạo mục, để trống dòng còn thiếu, ghi lại để báo cáo.

## 5. Kiểu (style) và các giới hạn của Office.js

| Kiểu | Thông số |
|---|---|
| Normal | Times New Roman và chữ Hán KaiTi (hoặc Kaiti SC), 10,5 pt, giãn dòng 1,3 (`lineSpacing` 15,6), căn đều |
| Heading 1 | 28 pt, màu FF0000, căn giữa, trước 18 sau 4, keep with next |
| Heading 2 | Đậm, 20 pt, màu 196B24, trước 8 sau 4, keep with next |
| Heading 3 | Đậm, 10,5 pt, màu BF4E14, trước 8 sau 4, keep with next |
| Intense Quote | Nghiêng, màu 0F4761, thụt 43,2 pt, căn giữa, trước và sau 18, viền trên và dưới (chỉ có trong OOXML) |
| List Paragraph | Contextual spacing, **căn trái** |
| Hội thoại (`Hoithoai`) | Dựa trên Normal, thụt trái 1 cm, giãn dòng 1,1, trước và sau 2 pt, căn trái |

Những điều cần biết:
- `insertOoxml` **giữ định nghĩa kiểu cũ** của tài liệu khi trùng tên. Vì vậy `applyStyles()` phải sửa lại bằng Style API (WordApi 1.5). Tên kiểu được lấy từ chính các đoạn vừa chèn (`paragraph.style`), để chạy được cả khi Word không dùng tiếng Anh.
- Font chữ Hán của kiểu được đặt bằng `font.nameFarEast`, cần **WordApiDesktop 1.3**. Khổ giấy dùng `section.pageSetup`, cũng cần WordApiDesktop 1.3. Nếu Word không hỗ trợ, code chỉ ghi chú vào báo cáo chứ không báo lỗi.
- Viền của Intense Quote không đặt bằng API mà dựa vào kiểu mặc định của Word, vốn đã giống bản mẫu.
- Không có cách gộp nhiều thao tác thành một bước Undo. Phần nội dung là một bước, phần sửa kiểu có thể tốn thêm bước.
- Font được kiểm tra bằng cách đo chữ trên canvas trong task pane: thử KaiTi, rồi Kaiti SC, rồi STKaiti.

## 6. Việc còn lại

1. **Kiểm thử trong Word thật trên Mac** theo mục 8 của đặc tả:
   - Dán sample rồi chuẩn hóa. So với bản mẫu: 14 từ, 3 điểm ngữ pháp, đánh số đúng trong từng bài tập, chỉ còn phiên bản gốc, không có đường kẻ.
   - Thêm một bản sao dòng tên bài trước `## 语法`. Kết quả phải chỉ còn một tên bài.
   - Chạy hai lần liên tiếp. Lần hai phải báo không còn bài để xử lý.
   - Để một bài đã chuẩn hóa ở trên và dán bài mới ở dưới. Chỉ bài mới được xử lý.
2. Các điểm cần quan sát kỹ:
   - Có còn đoạn trống thừa sau khi chèn không.
   - Số có bắt đầu lại từ 1 dưới mỗi Heading 3 sau khi chèn vào tài liệu thật không. Word có thể gộp danh sách.
   - Chữ Hán có đúng font không.
   - Heading 1, 2, 3 có đổi đúng màu và cỡ không, trong trường hợp tài liệu đã có sẵn các kiểu này.
   - Undo hoạt động thế nào.
3. Review và merge PR #2, rồi chạy thử `Cai_Dat_Mac.command` trên Mac.
4. Tùy chọn: xóa `gh-pages/hsk-test/` và `manifest-hsk-test.xml` khi không còn cần.

## 7. Khác với reference_lesson.docx (người dùng đã duyệt hoặc đã biết)

- Ký hiệu đầu dòng •/o/▪ theo đặc tả. Bản mẫu dùng •/–/•.
- Dùng List Paragraph và Normal thay cho Compact, Body Text và First Paragraph của bản mẫu (vốn sinh ra từ pandoc).
- List Paragraph căn trái. Bản mẫu bật tùy chọn tương thích `doNotExpandShiftReturn`, mà Office.js không bật được. Nếu căn đều, câu đứng trước ngắt dòng mềm sẽ bị giãn chữ rất thưa.
- Heading 3 có keep with next, theo đặc tả.

## 8. Build, test, deploy

```bash
npm ci
npm run test:hsk            # test parser + OOXML
npm run build               # build vào dist/ (dist/ được commit vào repo)
npm run build:hsk-test      # tạo manifest thử rồi build
node scripts/hsk-test.js --dump /tmp/hsk/parts   # ghi các phần .docx để render và xem thử
```

Deploy bản chạy thật: chép `dist/*` vào thư mục gốc của nhánh `gh-pages`, bỏ `manifest-hsk-test.xml`, rồi push. Bản thử thì chép vào `gh-pages/hsk-test/` (không kèm `manifest.xml`).

Cài trên Mac: chép `manifest.xml` vào `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` rồi mở lại Word, hoặc dùng `Cai_Dat_Mac.command` (PR #2). Khi đổi ribbon thì tăng `<Version>` trong manifest, và người dùng phải cài lại manifest. Khi chỉ đổi code thì nút "Cập nhật Add-in" là đủ.

## 9. Lưu ý về repo

- Repo đang **public**. Đừng commit thông tin cá nhân, đường dẫn máy hay token.
- Không có CI. Kiểm thử bằng `npm run test:hsk` trước khi push.
- Mọi chữ hiển thị cho người dùng đều bằng tiếng Việt.
