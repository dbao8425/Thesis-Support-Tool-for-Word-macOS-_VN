/*
 * Test cho bộ chuẩn hóa bài HSK (không cần Word).
 *
 *   node scripts/hsk-test.js              # chạy kiểm thử
 *   node scripts/hsk-test.js --dump DIR   # ghi thêm các phần .docx vào DIR để xem thử
 *
 * Dữ liệu: docs/hsk-lesson/sample_gemini_output.md
 */

"use strict";

const fs = require("fs");
const path = require("path");
const assert = require("assert");
const P = require("../src/hsk/mdParser");
const Wb = require("../src/hsk/workbookParser");
const B = require("../src/hsk/ooxmlBuilder");
const PdfExport = require("../src/hsk/pdfExport");

const root = path.join(__dirname, "..");
const sample = fs.readFileSync(path.join(root, "docs/hsk-lesson/sample_gemini_output.md"), "utf8");
const lines = sample.split(/\r?\n/);

let failures = 0;
function check(name, fn) {
    try {
        fn();
        console.log("  ✓ " + name);
    } catch (e) {
        failures++;
        console.log("  ✗ " + name + "\n      " + e.message);
    }
}

const txt = (b) => P.runsText(b.runs);

/* ---------------- 1. Chuyển đổi bài mẫu ---------------- */
console.log("1. Bài mẫu sample_gemini_output.md");
const { blocks, report } = P.parseLesson(lines);

check("một tên bài Heading 1 + một dòng nghĩa Intense Quote", () => {
    const h1 = blocks.filter(b => b.style === "Heading1");
    assert.strictEqual(h1.length, 1);
    assert.strictEqual(txt(h1[0]), "第一课：她请我们吃了北京烤鸭");
    assert.strictEqual(blocks[1].style, "IntenseQuote");
    assert.strictEqual(txt(blocks[1]), "Cô ấy mời chúng tôi ăn vịt quay Bắc Kinh");
});

check("5 tiêu đề phần (生词 课文 语法 练习 答案)", () => {
    assert.deepStrictEqual(blocks.filter(b => b.style === "Heading2").map(txt), ["生词", "课文", "语法", "练习", "答案"]);
});

check("23 tiêu đề mục (Heading 3) như bản mẫu", () => {
    assert.strictEqual(blocks.filter(b => b.style === "Heading3").length, 23);
});

check("14 mục từ vựng, đánh số tự động trong một danh sách", () => {
    const words = blocks.filter(b => b.list && b.list.kind === "num" && b.list.level === 0 && b.runs[0].b && /\//.test(txt(b)) && blocks.indexOf(b) < blocks.findIndex(x => txt(x) === "课文"));
    assert.strictEqual(words.length, 14);
    assert.strictEqual(new Set(words.map(w => w.list.numId)).size, 1);
    assert.strictEqual(report.words, 14);
    assert.ok(!/^\d/.test(txt(words[9])), "không còn số gõ tay");
    assert.strictEqual(words[0].runs[0].t, "就");
});

check("3 điểm ngữ pháp", () => assert.strictEqual(report.grammarPoints, 3));
check("7 bài tập trong 练习", () => assert.strictEqual(report.exercises, 7));

check("课文: chỉ còn phiên bản gốc, 18 dòng Hội thoại, không còn 'Phiên bản'", () => {
    assert.strictEqual(blocks.filter(b => b.style === "Hoithoai").length, 18);
    assert.ok(!blocks.some(b => /Phiên bản|Speaker \d/.test(txt(b))));
    const d = blocks.find(b => b.style === "Hoithoai");
    assert.strictEqual(d.runs[0].t, "白家月：");
    assert.ok(d.runs[0].b && !d.runs[1].b);
    assert.ok(!d.list);
});

check("không còn ký hiệu markdown (# > ** ` ---) trong văn bản", () => {
    for (const b of blocks) {
        const t = txt(b);
        assert.ok(!/^#|^>|\*\*|`|^---/.test(t), "còn markdown: " + t.slice(0, 60));
    }
});

check("ví dụ 生词: cấp 3, câu Trung + ngắt dòng mềm + câu Việt nghiêng, từ đang học in đậm", () => {
    const i = blocks.findIndex(b => txt(b).startsWith("那个人就是我们的汉语老师"));
    const b = blocks[i];
    assert.deepStrictEqual(b.list, { kind: "bullet", numId: 1, level: 2 });
    const br = b.runs.findIndex(r => r.br);
    assert.ok(br > 0);
    assert.ok(b.runs.slice(br + 1).every(r => r.i));
    assert.ok(b.runs.some(r => r.t === "就" && r.b));
    assert.strictEqual(blocks[i - 1].list.level, 1);
    assert.deepStrictEqual(blocks[i - 1].runs[0], { t: "Ví dụ:", b: true, i: true });
});

check("nhãn Lượng từ: cấp 2, giá trị chữ thường cùng dòng", () => {
    const b = blocks.find(x => txt(x).startsWith("Lượng từ:"));
    assert.strictEqual(b.list.level, 1);
    assert.strictEqual(txt(b), "Lượng từ: 个 (gè)");
    assert.ok(!b.runs[b.runs.length - 1].b);
});

check("cụm từ: cấp 3, bỏ số, pinyin nghiêng", () => {
    const b = blocks.find(x => txt(x).startsWith("让我想想"));
    assert.strictEqual(b.list.level, 2);
    assert.ok(b.runs.some(r => r.t === "(ràng wǒ xiǎngxiang)" && r.i));
});

check("danh từ riêng: nhãn đậm + gạch đầu dòng cấp 1", () => {
    const i = blocks.findIndex(x => txt(x).includes("Danh từ riêng trong bài"));
    assert.strictEqual(blocks[i].style, "Normal");
    assert.deepStrictEqual(blocks[i + 1].list, { kind: "bullet", numId: 1, level: 0 });
});

check("语法: nhãn là đoạn thường đậm nghiêng, ví dụ đánh số bắt đầu lại", () => {
    const labels = blocks.filter(b => /^(Lý thuyết|Lưu ý|Ví dụ):$/.test(txt(b)) && b.style === "Normal");
    assert.strictEqual(labels.length, 9);
    labels.forEach(l => assert.ok(l.runs[0].b && l.runs[0].i && !l.list));
    const ex = blocks.filter(b => b.list && b.list.kind === "num" && b.runs.some(r => r.br) && !/^A: |^Lỗi sai/.test(txt(b)) && blocks.indexOf(b) > blocks.findIndex(x => txt(x) === "语法") && blocks.indexOf(b) < blocks.findIndex(x => txt(x) === "练习"));
    assert.strictEqual(ex.length, 15);
    assert.strictEqual(new Set(ex.map(e => e.list.numId)).size, 3);
});

check("语法 Lưu ý: dòng thụt '   - ' là gạch đầu dòng cấp 2 dưới mục số", () => {
    const i = blocks.findIndex(b => txt(b).startsWith("Vị trí của tân ngữ"));
    assert.strictEqual(blocks[i].list.kind, "num");
    assert.deepStrictEqual(blocks[i + 1].list, { kind: "bullet", numId: 1, level: 1 });
    assert.deepStrictEqual(blocks[i + 2].list, { kind: "bullet", numId: 1, level: 1 });
});

check("语法 Lý thuyết: gạch đầu dòng cấp 1, Công thức là đoạn thường", () => {
    const f = blocks.find(b => txt(b).startsWith("Công thức:"));
    assert.strictEqual(f.style, "Normal");
    const k = blocks.find(b => txt(b).startsWith("Khẳng định:"));
    assert.deepStrictEqual(k.list, { kind: "bullet", numId: 1, level: 0 });
});

check("练习: mỗi Heading 3 có danh sách riêng, dòng thụt nối cùng mục", () => {
    const i = blocks.findIndex(b => txt(b).startsWith("练习 D.2.1"));
    const items = [];
    for (let j = i + 1; blocks[j].style !== "Heading3"; j++) items.push(blocks[j]);
    assert.strictEqual(items.length, 5);
    assert.strictEqual(new Set(items.map(x => x.list.numId)).size, 1);
    assert.strictEqual(txt(items[0]), "A: 听说小王去医院了，他生病了（ ）？\nB: 对，他发烧了，今天不能来上课。\nA. 呢　　B. 吧　　C. 了　　D. 的");
    const prev = blocks.slice(0, i).reverse().find(b => b.list && b.list.kind === "num");
    assert.notStrictEqual(prev.list.numId, items[0].list.numId);
});

check("口语练习: danh sách đánh số", () => {
    const b = blocks.find(x => txt(x).startsWith("白家月和安妮是来北京做什么的"));
    assert.strictEqual(b.list.kind, "num");
});

check("không có cặp ví dụ bị lẻ trong bài mẫu", () => assert.deepStrictEqual(report.oddPairs, []));

check("giữ nguyên chữ: toàn bộ chữ Hán của output có trong markdown gốc", () => {
    const strip = (s) => s.replace(/[\s*`>#\-]/g, "");
    const src = strip(sample);
    for (const b of blocks) {
        for (const seg of txt(b).split("\n")) {
            const s = strip(seg);
            if (s) assert.ok(src.includes(s), "chữ bị đổi: " + seg.slice(0, 60));
        }
    }
});

/* ---------------- 2. Tên bài bị lặp ---------------- */
console.log("2. Tên bài lặp lại trước ## 语法");
{
    const dup = lines.slice();
    const at = dup.findIndex(l => l.startsWith("## 语法"));
    dup.splice(at, 0, "# 第一课：她请我们吃了北京烤鸭", "Cô ấy mời chúng tôi ăn vịt quay Bắc Kinh", "");
    const r = P.parseLesson(dup);
    check("chỉ còn một tên bài, dòng nghĩa lặp cũng bị xóa", () => {
        assert.strictEqual(r.blocks.filter(b => b.style === "Heading1").length, 1);
        assert.strictEqual(r.blocks.filter(b => b.style === "IntenseQuote").length, 1);
        assert.strictEqual(r.report.duplicateTitlesRemoved, 1);
    });
    const regions = P.findRegions(dup.map(t => ({ text: t, isHeading1: false })));
    check("tên bài lặp không tách bài thành hai vùng", () => assert.strictEqual(regions.regions.length, 1));
}

/* ---------------- 3. Xác định vùng bài ---------------- */
console.log("3. Xác định vùng bài trong tài liệu");
{
    const normalized = [
        { text: "第一课：她请我们吃了北京烤鸭", isHeading1: true },
        { text: "Cô ấy mời chúng tôi ăn vịt quay Bắc Kinh", isHeading1: false },
        { text: "生词", isHeading1: false }
    ];
    check("chỉ có bài đã chuẩn hóa → không có vùng nào", () => {
        const r = P.findRegions(normalized);
        assert.strictEqual(r.regions.length, 0);
        assert.strictEqual(r.orphan, false);
    });
    check("bài đã chuẩn hóa ở trên + bài markdown mới ở dưới → chỉ xử lý bài mới", () => {
        const paras = normalized.concat(lines.map(t => ({ text: t, isHeading1: false })));
        const r = P.findRegions(paras);
        assert.strictEqual(r.regions.length, 1);
        assert.strictEqual(r.regions[0].start, normalized.length);
        assert.strictEqual(r.regions[0].kind, "titled");
    });
    check("hai bài markdown → hai vùng", () => {
        const second = lines.map(l => l.replace("第一课：她请我们吃了北京烤鸭", "第二课：测试"));
        const paras = lines.concat(second).map(t => ({ text: t, isHeading1: false }));
        const r = P.findRegions(paras);
        assert.strictEqual(r.regions.length, 2);
        assert.strictEqual(r.regions[1].start, lines.length);
    });
    check("dán riêng phần 课文 dưới bài đã chuẩn hóa → vùng tiếp nối", () => {
        const part = ["", "## 课文", "### 课文一：x", "> **A：** 你好"];
        const r = P.findRegions(normalized.concat(part.map(t => ({ text: t, isHeading1: false }))));
        assert.strictEqual(r.regions.length, 1);
        assert.strictEqual(r.regions[0].kind, "continuation");
        assert.strictEqual(r.regions[0].start, normalized.length + 1);
    });
    check("markdown không có tên bài và không có bài nào ở trên → báo thiếu tên bài", () => {
        const r = P.findRegions(["## 课文", "> x"].map(t => ({ text: t, isHeading1: false })));
        assert.strictEqual(r.regions.length, 0);
        assert.strictEqual(r.orphan, true);
    });
    check("chạy lại trên kết quả đã chuẩn hóa → không còn bài nào để xử lý", () => {
        const after = blocks.map(b => ({ text: txt(b).replace(/\n/g, "\u000b"), isHeading1: b.style === "Heading1" }));
        const r = P.findRegions(after);
        assert.strictEqual(r.regions.length, 0);
        assert.strictEqual(r.orphan, false);
        assert.ok(!after.some(p => P.looksLikeMarkdown(p.text)), "kết quả không bị coi là markdown");
    });
}

/* ---------------- 4. Trường hợp đặc biệt ---------------- */
console.log("4. Trường hợp đặc biệt");
check("cặp ví dụ bị lẻ: vẫn tạo mục, để trống dòng dịch, ghi lại vị trí", () => {
    const r = P.parseLesson([
        "# 第九课：测试", "Thử", "## 生词",
        "**1. 就 /jiù/ - phó từ**", "* **Ví dụ:**",
        "> 1. 我就来。", "> 2. 他就是老师。", "> Anh ấy chính là thầy giáo."
    ]);
    assert.strictEqual(r.report.oddPairs.length, 1);
    assert.ok(/ví dụ 1/.test(r.report.oddPairs[0]));
    const first = r.blocks.find(b => txt(b).startsWith("我就来"));
    assert.ok(first.runs[first.runs.length - 1].br);
});
check("số thứ tự ≥ 10 và nhãn sát danh sách vẫn đúng cấp", () => {
    const r = P.parseLesson([
        "# 第九课：测试", "## 生词",
        "**10. 那 /nà/ - liên từ**", "* **Các khung câu hay dùng:**", "> 1. ……，那好吧 *(nà hǎo ba)*: vậy cũng được",
        "**11. 懂 /dǒng/ - động từ**", "* **Ví dụ:**", "> 1. 我懂了。", "> Tôi hiểu rồi.",
        "* **Lượng từ:** 个 (gè)"
    ]);
    const words = r.blocks.filter(b => b.list && b.list.kind === "num");
    assert.strictEqual(words.length, 2);
    const lt = r.blocks.find(b => txt(b).startsWith("Lượng từ"));
    assert.strictEqual(lt.list.level, 1);
});
check("không đổi dấu câu tiếng Trung và khoảng trắng toàn góc", () => {
    const r = P.parseLesson(["# 第九课：测试", "## 练习", "### 练习 1", "1. 他（ ）？", "   A. 呢　　B. 吧"]);
    assert.strictEqual(txt(r.blocks[r.blocks.length - 1]), "他（ ）？\nA. 呢　　B. 吧");
});

/* ---------------- 5. OOXML ---------------- */
console.log("5. OOXML");
const pkg = B.buildPackage(blocks, { eastAsiaFont: "KaiTi" });
check("gói OOXML có styles, numbering, không có đường kẻ ngang", () => {
    assert.ok(pkg.includes('pkg:name="/word/styles.xml"'));
    assert.ok(pkg.includes('pkg:name="/word/numbering.xml"'));
    const doc = pkg.match(/<w:body>[\s\S]*<\/w:body>/)[0];
    assert.ok(!/w:pBdr|<w:pict|w:hr/.test(doc));
    assert.ok(!/<w:(rFonts|sz|color|jc|spacing|ind)\b/.test(doc), "không định dạng thủ công trong nội dung");
});

/* ---------------- 6. Lọc theo số hiệu bài ---------------- */
console.log("6. Lọc theo số hiệu bài");
check("trích xuất số hiệu bài từ chữ Hán và chữ số Ả Rập", () => {
    assert.strictEqual(P.extractLessonNumber("# 第一课：她请我们吃了北京烤鸭"), 1);
    assert.strictEqual(P.extractLessonNumber("第十课：测试"), 10);
    assert.strictEqual(P.extractLessonNumber("第十一课：测试"), 11);
    assert.strictEqual(P.extractLessonNumber("第二十课：测试"), 20);
    assert.strictEqual(P.extractLessonNumber("第二十五课：测试"), 25);
    assert.strictEqual(P.extractLessonNumber("# 第 12 课：测试"), 12);
    assert.strictEqual(P.extractLessonNumber("第一百零一课：测试"), 101);
    assert.strictEqual(P.extractLessonNumber("không phải tên bài"), null);
});

check("phân tích ô nhập số hiệu bài (trống, đơn, danh sách, khoảng, chữ Hán)", () => {
    assert.strictEqual(P.parseLessonFilter("").all, true);
    assert.strictEqual(P.parseLessonFilter("   ").all, true);

    const f1 = P.parseLessonFilter("1, 3, 5-7");
    assert.strictEqual(f1.error, null);
    assert.strictEqual(f1.all, false);
    assert.deepStrictEqual(f1.ordered, [1, 3, 5, 6, 7]);

    const f2 = P.parseLessonFilter("Bài 2, 第十二课, 4 - 5");
    assert.strictEqual(f2.error, null);
    assert.deepStrictEqual(f2.ordered, [2, 12, 4, 5]);

    assert.ok(P.parseLessonFilter("abc").error);
    assert.ok(P.parseLessonFilter("5-2").error);
    assert.ok(P.parseLessonFilter("0").error);
});

check("lọc đúng vùng bài và vùng tiếp nối theo số hiệu", () => {
    const paras = [
        { text: "第一课：已格式化", isHeading1: true },
        { text: "## 课文", isHeading1: false },
        { text: "> **A：** 你好", isHeading1: false },
        { text: "# 第二课：测试二", isHeading1: false },
        { text: "## 生词", isHeading1: false },
        { text: "# 第3课：测试三", isHeading1: false },
        { text: "## 生词", isHeading1: false }
    ];
    const { regions } = P.findRegions(paras);
    assert.strictEqual(regions.length, 3);
    assert.deepStrictEqual(regions.map(r => r.lessonNumber), [1, 2, 3]);

    const res2 = P.filterRegions(regions, P.parseLessonFilter("2"));
    assert.strictEqual(res2.matched.length, 1);
    assert.strictEqual(res2.matched[0].lessonNumber, 2);
    assert.deepStrictEqual(res2.missing, []);

    const res1and5 = P.filterRegions(regions, P.parseLessonFilter("1, 5"));
    assert.strictEqual(res1and5.matched.length, 1);
    assert.strictEqual(res1and5.matched[0].kind, "continuation");
    assert.deepStrictEqual(res1and5.missing, [5]);
    assert.deepStrictEqual(res1and5.available, [1, 2, 3]);
});

/* ---------------- 7. Xuất PDF (Heading 1 / Heading 2) ---------------- */
console.log("7. Xuất PDF (Heading 1 / Heading 2)");
check("quét cấu trúc bài (Heading 1) và các phần (Heading 2)", () => {
    const paras = [
        { text: "第一课：测试", styleBuiltIn: "Heading1" },
        { text: "Nghĩa bài 1", styleBuiltIn: "IntenseQuote" },
        { text: "生词", styleBuiltIn: "Heading2" },
        { text: "就 /jiù/", styleBuiltIn: "ListParagraph" },
        { text: "课文", styleBuiltIn: "Heading2" },
        { text: "白家月：你好", styleBuiltIn: "Normal" },
        { text: "第二课：测试二", styleBuiltIn: "Heading1" },
        { text: "语法", styleBuiltIn: "Heading2" },
        { text: "Nội dung ngữ pháp", styleBuiltIn: "Normal" }
    ];
    const { lessons } = PdfExport.scanDocumentStructure(paras);
    assert.strictEqual(lessons.length, 2);
    assert.strictEqual(lessons[0].title, "第一课：测试");
    assert.strictEqual(lessons[0].headerEnd, 1);
    assert.deepStrictEqual(lessons[0].sections.map(s => s.title), ["生词", "课文"]);
    assert.strictEqual(lessons[0].sections[0].start, 2);
    assert.strictEqual(lessons[0].sections[0].end, 3);
    assert.strictEqual(lessons[1].sections.length, 1);
});

check("đọc OOXML giữ đậm/nghiêng/ngắt dòng mềm và dựng HTML A4 GoodNotes", () => {
    const ooxml = `<w:body><w:p><w:pPr><w:pStyle w:val="ListParagraph"/></w:pPr>` +
        `<w:r><w:rPr><w:b/></w:rPr><w:t>就</w:t></w:r>` +
        `<w:r><w:t> /jiù/</w:t><w:br/></w:r>` +
        `<w:r><w:rPr><w:i/></w:rPr><w:t>Nghĩa tiếng Việt</w:t></w:r></w:p></w:body>`;
    const parsed = PdfExport.parseOoxmlParagraphs(ooxml);
    assert.strictEqual(parsed.length, 1);
    const itemHtml = PdfExport.renderParagraphHtml(
        { text: "就 /jiù/\nNghĩa tiếng Việt", styleBuiltIn: "ListParagraph", isListItem: true, listLevel: 0, listString: "1." },
        parsed[0]
    );
    assert.ok(itemHtml.includes("<strong>就</strong>"));
    assert.ok(itemHtml.includes("<br>"));
    assert.ok(itemHtml.includes("<em>Nghĩa tiếng Việt</em>"));
    assert.ok(itemHtml.includes("1."));

    const html = PdfExport.buildPrintHtml({
        title: "第一课：测试",
        headerHtmls: ['<h1 class="hsk-h1">第一课：测试</h1>'],
        sections: [
            { title: "生词", htmls: ['<h2 class="hsk-h2">生词</h2>', itemHtml] },
            { title: "课文", htmls: ['<h2 class="hsk-h2">课文</h2>'] }
        ],
        options: { fontSizePt: 14, wideLineSpacing: true, pageBreakPerSection: true, includeLessonTitle: false }
    });
    assert.ok(html.includes("size: A4 portrait"));
    assert.ok(html.includes("font-size: 14pt"));
    assert.ok(html.includes("line-height: 1.85"));
    assert.ok(html.includes('class="hsk-section page-break"'));
    assert.ok(!html.includes('<header class="hsk-lesson-header">'), "không kèm tiêu đề bài khi includeLessonTitle=false");
    assert.strictEqual(PdfExport.buildPdfFilename("第一课：她请我们吃了北京烤鸭", ["生词", "课文"]), "第一课_生词_课文.pdf");
});

/* ---------------- 8. Bài tập & Bài thi (Workbook / Exam) ---------------- */
console.log("8. Bài tập & Bài thi (Workbook / Exam)");
check("tách câu trắc nghiệm A/B/C/D và không tách nhầm chọn vị trí hay hội thoại", () => {
    const m4 = Wb.splitMcqOptions("你今天＿＿＿很高兴？　A 看见　B 看上去　C 看到　D 看一看");
    assert.ok(m4);
    assert.strictEqual(m4.stem, "你今天＿＿＿很高兴？");
    assert.strictEqual(m4.options.length, 4);
    assert.strictEqual(m4.options[1].letter, "B");
    assert.strictEqual(m4.options[1].text, "看上去");

    const m3 = Wb.splitMcqOptions("他们为什么等了很久？　A 飞机晚点了　B 白家月在找护照　C 去错了地方");
    assert.ok(m3);
    assert.strictEqual(m3.options.length, 3);

    const mOnly = Wb.splitMcqOptions("A 我的一个好朋友　B 好我的一个朋友　C 我的好一个朋友　D 一个好朋友我的");
    assert.ok(mOnly);
    assert.strictEqual(mOnly.stem, "");
    assert.strictEqual(mOnly.options.length, 4);

    assert.strictEqual(Wb.splitMcqOptions("这个 A 小区 B 很 C 安静 D 。（看上去）"), null, "không tách câu chọn vị trí");
    assert.strictEqual(Wb.splitMcqOptions("A：你觉得怎么样？　B：很好。"), null, "không tách câu hội thoại");
});

check("tìm vùng Bài tập (第N章 / 专题) và Bài thi (测试) độc lập", () => {
    const paras = [
        { text: "## 第1章　我们去机场接你们", isHeading1: false },
        { text: "1. 测试", isHeading1: false },
        { text: "## 专题三　程度补语", isHeading1: false },
        { text: "1. 测试", isHeading1: false },
        { text: "## 测试一　HSK3（第1—9课）", isHeading1: false },
        { text: "1. 测试", isHeading1: false },
        { text: "## 测试十二　总复习", isHeading1: false },
        { text: "1. 测试", isHeading1: false }
    ];
    const ex = Wb.findWorkbookRegions(paras, "exercise");
    assert.strictEqual(ex.regions.length, 2);
    assert.deepStrictEqual(ex.regions.map(r => r.lessonNumber), [1, 3]);

    const tm = Wb.findWorkbookRegions(paras, "exam");
    assert.strictEqual(tm.regions.length, 2);
    assert.deepStrictEqual(tm.regions.map(r => r.lessonNumber), [1, 12]);
});

check("parse Bài tập: bảng dữ liệu, bảng trắc nghiệm không viền, callout, ngắt trang đáp án", () => {
    const sampleWb = [
        "## 第1章　我们去机场接你们",
        "**Chương 1: Chúng tôi ra sân bay đón các bạn** · 《新HSK教程3》第1课 · 148题",
        "### 语法点一　固定短语",
        "#### 语法小结",
        "| 疑问代词 | 意思 | 例句 |",
        "| --- | --- | --- |",
        "| 谁 | 某个人 | 外面有谁。 |",
        "#### 一、选择正确答案",
        "1. 你今天＿＿＿很高兴？　A 看见　B 看上去　C 看到　D 看一看",
        "9. 这个 A 小区 B 很 C 安静 D 。（看上去）",
        "### 第1章 答案与解析 · Đáp án và giải thích",
        "**一、选择：** 1 B",
        "> Lưu ý cho người Việt: không cần dịch chữ đó."
    ];
    const res = Wb.parseWorkbookUnit(sampleWb);
    assert.strictEqual(res.report.questions, 2);
    assert.strictEqual(res.report.mcqTables, 1);
    assert.strictEqual(res.report.dataTables, 1);
    assert.strictEqual(res.report.callouts, 1);
    assert.strictEqual(res.report.hasAnswers, true);

    const ansH2 = res.blocks.find(b => b.style === "Heading2" && /答案/.test(txt(b)));
    assert.ok(ansH2 && ansH2.pageBreakBefore === true, "đáp án tự ngắt trang mới");

    const wbPkg = B.buildPackage(res.blocks, { eastAsiaFont: "KaiTi" });
    assert.ok(wbPkg.includes('<w:tblLayout w:type="fixed"/>'), "bảng trắc nghiệm chia đều cột cố định");
    assert.ok(wbPkg.includes('<w:pStyle w:val="McqOption"/>'));
    assert.ok(wbPkg.includes('<w:tblHeader/>'), "bảng dữ liệu có header row");
    assert.ok(wbPkg.includes('<w:pStyle w:val="Callout"/>'));
    assert.ok(wbPkg.includes('<w:pageBreakBefore/>'));

    // Kiểm tra PdfExport đọc lại được cả bảng trắc nghiệm + bảng dữ liệu từ OOXML
    const nodes = PdfExport.parseOoxmlNodes(wbPkg);
    const tbls = nodes.filter(n => n.kind === "table");
    assert.strictEqual(tbls.length, 2);
    assert.strictEqual(tbls[0].mcq, false);
    assert.strictEqual(tbls[1].mcq, true);
    assert.ok(PdfExport.renderTableHtml(tbls[1]).includes('class="hsk-mcq-table"'));
    assert.ok(PdfExport.renderTableHtml(tbls[0]).includes('class="hsk-data-table"'));
});

check("PdfExport phân loại đúng Bài học / Bài tập / Chuyên đề / Bài thi", () => {
    const { lessons } = PdfExport.scanDocumentStructure([
        { text: "第一课：她请我们吃了北京烤鸭", styleBuiltIn: "Heading1" },
        { text: "生词", styleBuiltIn: "Heading2" },
        { text: "第1章　我们去机场接你们", styleBuiltIn: "Heading1" },
        { text: "语法点一", styleBuiltIn: "Heading2" },
        { text: "专题一　“把”字句（全部类型）", styleBuiltIn: "Heading1" },
        { text: "知识梳理", styleBuiltIn: "Heading2" },
        { text: "测试一　HSK3（第1—9课）", styleBuiltIn: "Heading1" },
        { text: "一、阅读", styleBuiltIn: "Heading2" }
    ]);
    assert.deepStrictEqual(lessons.map(l => [l.category, l.number]), [
        ["lesson", 1],
        ["exercise", 1],
        ["topic", 1],
        ["exam", 1]
    ]);
});

check("Bài thi & Chuyên đề: mỗi heading sang trang mới, ★ xuống dòng mới, gom đáp án ghép câu 2 cột, nhận 专题一/二 (###)", () => {
    const examSample = [
        "## 测试一　HSK3（第1—9课）",
        "**Đề 1 · HSK3 · 40题**",
        "### 一、阅读",
        "#### 第一部分：为每个句子找到对应的回答",
        "**（一）1—5题**",
        "A 没关系，我也刚到。\\",
        "B 是啊，我已经在这儿住了五年了。\\",
        "C 不太远，坐公共汽车二十分钟就到了。\\",
        "D 他去图书馆借书了，一会儿就回来。\\",
        "E 好的，我已经把它放在桌子上了。\\",
        "F 我也觉得，下次我们再来这家饭馆吧。",
        "1. 对不起，我来晚了。（　）",
        "#### 第三部分：阅读短文",
        "21. 我每天早上七点起床，先跑半个小时步。★ 他每天早上先做什么？　A 吃早饭　B 跑步　C 骑自行车",
        "### 二、书写",
        "31. 被　我的　弟弟　吃了　蛋糕"
    ];
    const ex = Wb.parseWorkbookUnit(examSample);
    // Heading đầu (H1, H2 đầu, H3 đầu) không tạo trang trắng; H3 tiếp theo và H2 tiếp theo phải ngắt trang
    const h3Second = ex.blocks.find(b => b.style === "Heading3" && txt(b).includes("第三部分"));
    const h2Second = ex.blocks.find(b => b.style === "Heading2" && txt(b).includes("二、书写"));
    assert.strictEqual(h3Second.pageBreakBefore, true, "H3 tiếp theo ngắt trang mới");
    assert.strictEqual(h2Second.pageBreakBefore, true, "H2 tiếp theo ngắt trang mới");

    // 6 dòng A..F dài được gom thành bảng 2 cột x 3 hàng
    const bankTbl = ex.blocks.find(b => b.kind === "table" && b.mcq && b.rows.length === 3 && b.rows[0].length === 2);
    assert.ok(bankTbl, "gom 6 phương án ghép câu dài thành bảng 2 cột x 3 hàng");

    // Câu 21 có ★ xuống dòng mới (soft break trước ★)
    const q21 = ex.blocks.find(b => b.style === "ExerciseItem" && txt(b).startsWith("21."));
    assert.ok(q21 && q21.runs.some(r => r.br), "chèn ngắt dòng mềm trước ★");
    assert.ok(txt(q21).includes("\n★ 他每天早上先做什么？"));

    // Chuyên đề cấp ### (专题一) vẫn được nhận và đẩy lên Heading 1 / Heading 2
    const topicParas = [
        { text: "### 专题一　“把”字句（全部类型）", isHeading1: false },
        { text: "**Chuyên đề 1** · 45题", isHeading1: false },
        { text: "#### 知识梳理", isHeading1: false },
        { text: "#### 一、选择正确答案", isHeading1: false },
        { text: "1. 测试", isHeading1: false }
    ];
    const found = Wb.findWorkbookRegions(topicParas, "topic");
    assert.strictEqual(found.regions.length, 1);
    assert.strictEqual(found.regions[0].lessonNumber, 1);
    assert.strictEqual(found.regions[0].rootLevel, 3);
    const parsedTopic = Wb.parseWorkbookUnit(topicParas.map(p => p.text), { rootLevel: 3 });
    assert.strictEqual(parsedTopic.blocks[0].style, "Heading1");
    assert.strictEqual(parsedTopic.blocks[2].style, "Heading2");
});

if (process.argv.includes("--dump")) {
    const dir = process.argv[process.argv.indexOf("--dump") + 1];
    const parts = B.buildDocxParts(blocks, { eastAsiaFont: process.env.EA_FONT || "KaiTi" });
    for (const [name, data] of Object.entries(parts)) {
        const f = path.join(dir, name);
        fs.mkdirSync(path.dirname(f), { recursive: true });
        fs.writeFileSync(f, data);
    }
    fs.writeFileSync(path.join(dir, "..", "package.xml"), pkg);
    console.log("Đã ghi các phần .docx vào " + dir);
}

console.log(failures ? `\n${failures} kiểm thử lỗi` : "\nTất cả kiểm thử đều đạt");
process.exit(failures ? 1 : 0);
