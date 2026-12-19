/**
 * Soạn bài HSK – task pane
 * Chuyển markdown thô của Gemini (đã dán vào Word) thành bài học 学习资料.
 */

/* global Office, Word */

const Parser = require("./mdParser");
const WorkbookParser = require("./workbookParser");
const Builder = require("./ooxmlBuilder");
const PdfExport = require("./pdfExport");

const PDF_HELPER_ENDPOINTS = [
    "https://localhost:18426",
    "http://127.0.0.1:18425"
];

const MSG_NO_TITLE = "Không tìm thấy tên bài (# 第…课). Hãy kiểm tra lại output của lệnh 词语.";
const MSG_NO_MARKDOWN = "Không tìm thấy markdown. Hãy dùng biểu tượng sao chép của AI Studio rồi dán lại.";
const MSG_NOTHING_TO_DO = "Không tìm thấy bài chưa chuẩn hóa nào. Các bài đã chuẩn hóa được giữ nguyên.";

// pt
const PAGE = { width: 595, height: 842, margin: 42.55 };

Office.onReady((info) => {
    initAddinReloadListener();
    initTabs();
    if (info.host === Office.HostType.Word) {
        document.getElementById("btn-hsk-normalize").onclick = normalizeLessons;
        bindEnter("hsk-lesson-filter", "btn-hsk-normalize", normalizeLessons);

        document.getElementById("btn-exercise-normalize").onclick = () => normalizeWorkbook("exercise");
        bindEnter("hsk-exercise-filter", "btn-exercise-normalize", () => normalizeWorkbook("exercise"));

        document.getElementById("btn-exam-normalize").onclick = () => normalizeWorkbook("exam");
        bindEnter("hsk-exam-filter", "btn-exam-normalize", () => normalizeWorkbook("exam"));

        initPdfExportUi();
        scanLessonsForPdf({ silent: true });
    } else {
        showStatus("Trang này chỉ chạy trong Microsoft Word.", "warning");
    }
});

function bindEnter(inputId, btnId, handler) {
    const input = document.getElementById(inputId);
    const btn = document.getElementById(btnId);
    if (!input) return;
    input.addEventListener("keydown", (e) => {
        if (e.key === "Enter" && (!btn || !btn.disabled)) {
            handler();
        }
    });
}

function initTabs() {
    const tabs = Array.from(document.querySelectorAll(".hsk-tab"));
    const panels = {
        lesson: document.getElementById("panel-lesson"),
        exercise: document.getElementById("panel-exercise"),
        exam: document.getElementById("panel-exam"),
        pdf: document.getElementById("panel-pdf")
    };
    const activate = (name) => {
        for (const t of tabs) {
            const on = t.dataset.tab === name;
            t.classList.toggle("active", on);
            t.setAttribute("aria-selected", on ? "true" : "false");
        }
        for (const [k, el] of Object.entries(panels)) {
            if (el) el.classList.toggle("active", k === name);
        }
        if (name === "pdf") {
            scanLessonsForPdf({ silent: true });
        }
    };
    for (const t of tabs) {
        t.onclick = () => activate(t.dataset.tab);
    }
}

/* ---------------------------------------------------------------- *
 * Giao diện
 * ---------------------------------------------------------------- */

function showStatus(message, type = "info") {
    const box = document.getElementById("status-box");
    const icons = { info: "⏳", success: "✅", warning: "⚠️", error: "❌" };
    box.className = `status-box ${type}`;
    document.getElementById("status-icon").textContent = icons[type] || "ℹ️";
    document.getElementById("status-message").textContent = message;
    box.style.display = "flex";
}

function showReport(html) {
    const el = document.getElementById("hsk-report");
    if (!html) {
        el.style.display = "none";
        el.innerHTML = "";
        return;
    }
    el.innerHTML = html;
    el.style.display = "block";
}

function esc(s) {
    return String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;" }[c]));
}

function setBusy(busy) {
    document.getElementById("btn-hsk-normalize").disabled = busy;
    const filterInput = document.getElementById("hsk-lesson-filter");
    if (filterInput) filterInput.disabled = busy;
}

/* ---------------------------------------------------------------- *
 * Font chữ Hán
 * ---------------------------------------------------------------- */

// Kiểm tra font có trên máy bằng cách đo chiều rộng chữ so với font dự phòng.
function isFontAvailable(name) {
    try {
        const canvas = document.createElement("canvas");
        const ctx = canvas.getContext("2d");
        const sample = "mmmmmmmmmlliWWW0123456789 abcxyz 永和九年";
        const fallbacks = ["monospace", "serif", "sans-serif"];
        return fallbacks.some((fb) => {
            ctx.font = `40px ${fb}`;
            const base = ctx.measureText(sample).width;
            ctx.font = `40px "${name}", ${fb}`;
            return Math.abs(ctx.measureText(sample).width - base) > 0.5;
        });
    } catch (e) {
        return false;
    }
}

function pickEastAsiaFont() {
    if (isFontAvailable("KaiTi")) return { font: "KaiTi", note: null };
    if (isFontAvailable("Kaiti SC")) {
        return { font: "Kaiti SC", note: "Máy không có font KaiTi nên chữ Hán dùng font Kaiti SC (có sẵn trên macOS)." };
    }
    if (isFontAvailable("STKaiti")) {
        return { font: "STKaiti", note: "Máy không có KaiTi và Kaiti SC nên chữ Hán dùng font STKaiti." };
    }
    return {
        font: "Kaiti SC",
        note: "Không tìm thấy KaiTi hay Kaiti SC trên máy. Đã đặt font chữ Hán là Kaiti SC. Nếu chữ Hán chưa hiện đúng, hãy mở Font Book và tải font Kaiti SC."
    };
}

/* ---------------------------------------------------------------- *
 * Kiểu (style) và trang
 * ---------------------------------------------------------------- */

function styleDefinitions(eaFont) {
    const lat = Builder.SPEC.latinFont;
    return [
        {
            key: "Normal",
            font: { name: lat, nameFarEast: eaFont, size: 10.5, bold: false, italic: false },
            pf: { alignment: "Justified", lineSpacing: 15.6, spaceBefore: 0, spaceAfter: 0, firstLineIndent: 0, leftIndent: 0, rightIndent: 0 }
        },
        {
            key: "Heading1",
            font: { name: lat, nameFarEast: eaFont, size: 28, bold: false, italic: false, color: "#FF0000" },
            pf: { alignment: "Centered", spaceBefore: 18, spaceAfter: 4, keepWithNext: true }
        },
        {
            key: "Heading2",
            font: { name: lat, nameFarEast: eaFont, size: 20, bold: true, italic: false, color: "#196B24" },
            pf: { spaceBefore: 8, spaceAfter: 4, keepWithNext: true }
        },
        {
            key: "Heading3",
            font: { name: lat, nameFarEast: eaFont, size: 10.5, bold: true, italic: false, color: "#BF4E14" },
            pf: { spaceBefore: 8, spaceAfter: 4, keepWithNext: true }
        },
        {
            key: "IntenseQuote",
            font: { italic: true, color: "#0F4761" },
            pf: { alignment: "Centered", leftIndent: 43.2, rightIndent: 43.2, spaceBefore: 18, spaceAfter: 18 }
        },
        {
            key: "ListParagraph",
            font: {},
            pf: { alignment: "Left" }
        },
        {
            key: "Hoithoai",
            custom: true,
            font: {},
            pf: { alignment: "Left", leftIndent: 28.35, firstLineIndent: 0, lineSpacing: 13.2, spaceBefore: 2, spaceAfter: 2 }
        }
    ];
}

function isSet(name, ver) {
    try {
        return Office.context.requirements.isSetSupported(name, ver);
    } catch (e) {
        return false;
    }
}

/**
 * Đặt lại thông số các kiểu. Cần thiết vì khi chèn OOXML, kiểu đã có sẵn trong
 * tài liệu (Normal, Heading 1…) giữ định nghĩa cũ.
 * @param styleNames  map khóa kiểu → tên kiểu trong tài liệu (lấy từ đoạn vừa chèn)
 */
async function applyStyles(context, styleNames, eaFont, notes) {
    if (!isSet("WordApi", "1.5")) {
        notes.push("Word này chưa hỗ trợ sửa kiểu bằng add-in (WordApi 1.5). Kiểu mới được tạo từ OOXML, nhưng kiểu đã có sẵn trong tài liệu giữ thông số cũ. Hãy cập nhật Word.");
        return;
    }
    const farEastOK = isSet("WordApiDesktop", "1.3");
    if (!farEastOK) {
        notes.push("Word này chưa cho add-in đặt font chữ Hán cho kiểu (WordApiDesktop 1.3). Nếu chữ Hán chưa là " + eaFont + ", hãy đặt thủ công cho kiểu Normal.");
    }

    const defs = styleDefinitions(eaFont);
    const styles = context.document.getStyles();
    const entries = defs.map((d) => {
        const name = styleNames[d.key] || Builder.STYLE_NAMES[d.key];
        const obj = name ? styles.getByNameOrNullObject(name) : null;
        if (obj) obj.load("nameLocal");
        return { d, name, obj };
    });
    await context.sync();

    for (const { d, name, obj } of entries) {
        let style = obj;
        if (!style || style.isNullObject) {
            if (d.custom && name) {
                style = context.document.addStyle(name, Word.StyleType.paragraph);
                style.baseStyle = styleNames.Normal || "Normal";
            } else {
                continue;
            }
        }
        const f = d.font;
        if (f.name !== undefined) style.font.name = f.name;
        if (f.nameFarEast !== undefined && farEastOK) style.font.nameFarEast = f.nameFarEast;
        if (f.size !== undefined) style.font.size = f.size;
        if (f.bold !== undefined) style.font.bold = f.bold;
        if (f.italic !== undefined) style.font.italic = f.italic;
        if (f.color !== undefined) style.font.color = f.color;
        const pf = style.paragraphFormat;
        for (const [k, v] of Object.entries(d.pf)) pf[k] = v;
    }
    await context.sync();
}

async function applyPageSetup(context, notes) {
    if (!isSet("WordApiDesktop", "1.3")) {
        notes.push("Word này chưa cho add-in đặt khổ giấy. Hãy đặt A4, lề 1,5 cm thủ công (Layout → Size / Margins).");
        return;
    }
    const sections = context.document.sections;
    sections.load("items");
    await context.sync();
    for (const s of sections.items) {
        const ps = s.pageSetup;
        ps.pageWidth = PAGE.width;
        ps.pageHeight = PAGE.height;
        ps.topMargin = PAGE.margin;
        ps.bottomMargin = PAGE.margin;
        ps.leftMargin = PAGE.margin;
        ps.rightMargin = PAGE.margin;
    }
    await context.sync();
}

/* ---------------------------------------------------------------- *
 * Chuẩn hóa
 * ---------------------------------------------------------------- */

async function normalizeLessons() {
    const filterEl = document.getElementById("hsk-lesson-filter");
    const filter = Parser.parseLessonFilter(filterEl ? filterEl.value : "");
    if (filter.error) {
        showReport("");
        showStatus(filter.error, "error");
        return;
    }

    setBusy(true);
    showReport("");
    showStatus("Đang tìm bài học trong tài liệu…", "info");
    try {
        await Word.run(async (context) => {
            const body = context.document.body;
            const paras = body.paragraphs;
            paras.load("items/text,items/styleBuiltIn,items/tableNestingLevel");
            await context.sync();

            const info = paras.items.map((p) => ({
                text: p.text || "",
                isHeading1: p.styleBuiltIn === "Heading1",
                inTable: (p.tableNestingLevel || 0) > 0
            }));
            const { regions, orphan } = Parser.findRegions(info);

            if (!regions.length) {
                if (orphan || info.some((p) => !p.inTable && Parser.looksLikeMarkdown(p.text))) {
                    showStatus(MSG_NO_TITLE, "error");
                } else if (info.some((p) => Parser.looksLikeRichPaste(p.text) || (!p.isHeading1 && Parser.isLessonTitleText(Parser.trimAscii(p.text))))) {
                    showStatus(MSG_NO_MARKDOWN, "error");
                } else {
                    showStatus(MSG_NOTHING_TO_DO, "info");
                }
                return;
            }

            const { matched: targetRegions, missing, available } = Parser.filterRegions(regions, filter);
            if (!targetRegions.length) {
                const availMsg = available.length
                    ? ` Trong tài liệu đang có bài chưa chuẩn hóa số: ${available.join(", ")}.`
                    : "";
                showStatus(`Không tìm thấy bài chưa chuẩn hóa số ${filter.ordered.join(", ")}.${availMsg}`, "warning");
                return;
            }

            // Phân tích tất cả trước khi sửa, để lỗi không làm hỏng một nửa tài liệu
            const font = pickEastAsiaFont();
            const jobs = targetRegions.map((r) => {
                const texts = info.slice(r.start, r.end + 1).map((p) => p.text);
                const parsed = Parser.parseLesson(texts);
                const nonEmpty = texts.filter((t) => Parser.trimAscii(t)).length;
                return { r, parsed, nonEmpty };
            });
            if (jobs.some((j) => !j.parsed.report.markdownFound && j.nonEmpty > 3)) {
                showStatus(MSG_NO_MARKDOWN, "error");
                return;
            }

            showStatus("Đang trình bày bài học…", "info");
            const lastIndex = paras.items.length - 1;
            const inserted = [];
            // Xử lý từ dưới lên để chỉ số đoạn phía trên không đổi
            for (let k = jobs.length - 1; k >= 0; k--) {
                const { r, parsed } = jobs[k];
                if (!parsed.blocks.length) continue;
                const pkg = Builder.buildPackage(parsed.blocks, { eastAsiaFont: font.font });
                const range = paras.items[r.start].getRange("Whole").expandTo(paras.items[r.end].getRange("Whole"));
                const out = range.insertOoxml(pkg, "Replace");
                inserted.unshift({ range: out, atEnd: r.end === lastIndex, job: jobs[k] });
            }
            await context.sync();

            // Dọn đoạn trống thừa mà insertOoxml có thể để lại
            const checks = inserted.map((x) => {
                const lastP = x.range.paragraphs.getLast();
                lastP.load("text");
                const nextP = lastP.getNextOrNullObject();
                nextP.load("text,styleBuiltIn");
                const ps = x.range.paragraphs;
                ps.load("items/style,items/styleBuiltIn");
                return { x, lastP, nextP, ps };
            });
            await context.sync();

            const styleNames = {};
            const builtinKey = {
                Normal: "Normal", Heading1: "Heading1", Heading2: "Heading2", Heading3: "Heading3",
                IntenseQuote: "IntenseQuote", ListParagraph: "ListParagraph"
            };
            for (const c of checks) {
                if (c.lastP.text === "" && !c.nextP.isNullObject) {
                    c.lastP.delete();
                } else if (c.x.atEnd && !c.nextP.isNullObject && c.nextP.text === "") {
                    // đoạn cuối tài liệu: không xóa được, chỉ đưa về kiểu Normal
                    c.nextP.styleBuiltIn = Word.BuiltInStyleName.normal;
                }
                for (const p of c.ps.items) {
                    const key = builtinKey[p.styleBuiltIn];
                    if (key && !styleNames[key]) styleNames[key] = p.style;
                    if (p.styleBuiltIn === "Other" && !styleNames.Hoithoai) styleNames.Hoithoai = p.style;
                }
            }
            if (!styleNames.Normal) styleNames.Normal = "Normal";
            await context.sync();

            const notes = [];
            if (missing.length) {
                notes.push(`Không tìm thấy bài chưa chuẩn hóa số: ${missing.join(", ")}.`);
            }
            if (font.note) notes.push(font.note);
            try {
                await applyStyles(context, styleNames, font.font, notes);
            } catch (e) {
                notes.push("Không cập nhật được kiểu: " + (e.message || e));
            }
            try {
                await applyPageSetup(context, notes);
            } catch (e) {
                notes.push("Không đặt được khổ giấy A4: " + (e.message || e));
            }

            showStatus(`Đã chuẩn hóa ${jobs.length} bài học.`, "success");
            showReport(renderReport(jobs, notes));
        });
        scanLessonsForPdf({ silent: true });
    } catch (error) {
        console.error(error);
        showStatus("Lỗi: " + (error.message || error), "error");
    } finally {
        setBusy(false);
    }
}

function renderReport(jobs, notes) {
    let html = "";
    for (const { r, parsed } of jobs) {
        const rep = parsed.report;
        const title = rep.title || (r.kind === "continuation" ? "Phần tiếp theo của bài phía trên" : "Bài học");
        html += `<h3>${esc(title)}</h3><ul>`;
        if (rep.words) html += `<li>生词: ${rep.words} từ</li>`;
        if (rep.dialogueLines) html += `<li>课文: ${rep.dialogueLines} dòng hội thoại (đã bỏ ${rep.practiceLinesRemoved} dòng bản luyện tập)</li>`;
        if (rep.grammarPoints) html += `<li>语法: ${rep.grammarPoints} điểm ngữ pháp</li>`;
        if (rep.exercises) html += `<li>练习: ${rep.exercises} bài tập</li>`;
        if (rep.duplicateTitlesRemoved) html += `<li>Đã xóa ${rep.duplicateTitlesRemoved} tên bài bị lặp</li>`;
        html += `</ul>`;
        if (rep.oddPairs.length) {
            html += `<p class="warn">Cặp ví dụ bị lẻ (đã để trống dòng còn thiếu):</p><ul class="warn">`;
            for (const o of rep.oddPairs) html += `<li>${esc(o)}</li>`;
            html += `</ul>`;
        }
    }
    if (notes.length) {
        html += `<h3>Lưu ý</h3><ul class="warn">`;
        for (const n of notes) html += `<li>${esc(n)}</li>`;
        html += `</ul>`;
    }
    return html;
}

/* ---------------------------------------------------------------- *
 * Chuẩn hóa Bài tập (第N章 / 专题N) và Bài thi (测试N)
 * ---------------------------------------------------------------- */

function wbUi(mode) {
    const isExam = mode === "exam";
    return {
        label: isExam ? "đề thi" : "chương bài tập",
        filterId: isExam ? "hsk-exam-filter" : "hsk-exercise-filter",
        btnId: isExam ? "btn-exam-normalize" : "btn-exercise-normalize",
        boxId: isExam ? "exam-status-box" : "exercise-status-box",
        iconId: isExam ? "exam-status-icon" : "exercise-status-icon",
        msgId: isExam ? "exam-status-message" : "exercise-status-message",
        reportId: isExam ? "exam-report" : "exercise-report"
    };
}

function showWbStatus(mode, message, type = "info") {
    const ui = wbUi(mode);
    const box = document.getElementById(ui.boxId);
    if (!box) return;
    const icons = { info: "⏳", success: "✅", warning: "⚠️", error: "❌" };
    box.className = `status-box ${type}`;
    document.getElementById(ui.iconId).textContent = icons[type] || "ℹ️";
    document.getElementById(ui.msgId).textContent = message;
    box.style.display = "flex";
}

function showWbReport(mode, html) {
    const ui = wbUi(mode);
    const el = document.getElementById(ui.reportId);
    if (!el) return;
    if (!html) {
        el.style.display = "none";
        el.innerHTML = "";
        return;
    }
    el.innerHTML = html;
    el.style.display = "block";
}

function setWbBusy(mode, busy) {
    const ui = wbUi(mode);
    const btn = document.getElementById(ui.btnId);
    const input = document.getElementById(ui.filterId);
    if (btn) btn.disabled = busy;
    if (input) input.disabled = busy;
    if (mode === "exercise") {
        const kindEl = document.getElementById("hsk-exercise-kind");
        if (kindEl) kindEl.disabled = busy;
    }
}

function renderWorkbookReport(jobs, notes) {
    let html = "";
    for (const { parsed } of jobs) {
        const rep = parsed.report;
        html += `<h3>${esc(rep.title || "Mục đã chuẩn hóa")}</h3><ul>`;
        if (rep.grammarPoints) html += `<li>Điểm ngữ pháp: ${rep.grammarPoints}</li>`;
        if (rep.questions) html += `<li>Số câu hỏi: ${rep.questions} câu</li>`;
        if (rep.mcqTables) html += `<li>Bảng trắc nghiệm A/B/C/D: ${rep.mcqTables} bảng</li>`;
        if (rep.dataTables) html += `<li>Bảng dữ liệu: ${rep.dataTables} bảng</li>`;
        if (rep.callouts) html += `<li>Khung lưu ý: ${rep.callouts}</li>`;
        if (rep.hasAnswers) html += `<li>Đã tách sang trang mới cho phần đáp án</li>`;
        html += `</ul>`;
    }
    if (notes.length) {
        html += `<h3>Lưu ý</h3><ul class="warn">`;
        for (const n of notes) html += `<li>${esc(n)}</li>`;
        html += `</ul>`;
    }
    return html;
}

async function normalizeWorkbook(mode) {
    const ui = wbUi(mode);
    const filterEl = document.getElementById(ui.filterId);
    const filter = Parser.parseLessonFilter(filterEl ? filterEl.value : "");
    if (filter.error) {
        showWbReport(mode, "");
        showWbStatus(mode, filter.error, "error");
        return;
    }

    setWbBusy(mode, true);
    showWbReport(mode, "");
    showWbStatus(mode, `Đang tìm ${ui.label} trong tài liệu…`, "info");

    try {
        await Word.run(async (context) => {
            const body = context.document.body;
            const paras = body.paragraphs;
            paras.load("items/text,items/styleBuiltIn,items/tableNestingLevel");
            await context.sync();

            const info = paras.items.map((p) => ({
                text: p.text || "",
                isHeading1: p.styleBuiltIn === "Heading1",
                inTable: (p.tableNestingLevel || 0) > 0
            }));
            const kindEl = mode === "exercise" ? document.getElementById("hsk-exercise-kind") : null;
            const searchMode = (kindEl && kindEl.value) ? kindEl.value : mode;
            const { regions } = WorkbookParser.findWorkbookRegions(info, searchMode);

            if (!regions.length) {
                const hint = mode === "exam"
                    ? "Không tìm thấy đề thi chưa chuẩn hóa (## 测试…). Các đề đã chuẩn hóa được giữ nguyên."
                    : (searchMode === "topic"
                        ? "Không tìm thấy chuyên đề chưa chuẩn hóa (专题一–十二). Các chuyên đề đã chuẩn hóa được giữ nguyên."
                        : "Không tìm thấy bài tập chưa chuẩn hóa (## 第N章… hoặc 专题…). Các mục đã chuẩn hóa được giữ nguyên.");
                showWbStatus(mode, hint, "info");
                return;
            }

            const { matched: targetRegions, missing, available } = Parser.filterRegions(regions, filter);
            if (!targetRegions.length) {
                const availMsg = available.length
                    ? ` Trong tài liệu đang có số hiệu chưa chuẩn hóa: ${available.join(", ")}.`
                    : "";
                showWbStatus(mode, `Không tìm thấy ${ui.label} số ${filter.ordered.join(", ")}.${availMsg}`, "warning");
                return;
            }

            const font = pickEastAsiaFont();
            const jobs = targetRegions.map((r, idx) => {
                const texts = info.slice(r.start, r.end + 1).map((p) => p.text);
                const parsed = WorkbookParser.parseWorkbookUnit(texts, {
                    rootLevel: r.rootLevel,
                    pageBreakBefore: idx > 0 || r.start > 0
                });
                return { r, parsed };
            });

            showWbStatus(mode, `Đang trình bày ${jobs.length} ${ui.label}…`, "info");
            const lastIndex = paras.items.length - 1;
            const inserted = [];
            for (let k = jobs.length - 1; k >= 0; k--) {
                const { r, parsed } = jobs[k];
                if (!parsed.blocks.length) continue;
                const pkg = Builder.buildPackage(parsed.blocks, { eastAsiaFont: font.font });
                const range = paras.items[r.start].getRange("Whole").expandTo(paras.items[r.end].getRange("Whole"));
                const out = range.insertOoxml(pkg, "Replace");
                inserted.unshift({ range: out, atEnd: r.end === lastIndex, job: jobs[k] });
            }
            await context.sync();

            const checks = inserted.map((x) => {
                const lastP = x.range.paragraphs.getLast();
                lastP.load("text");
                const nextP = lastP.getNextOrNullObject();
                nextP.load("text,styleBuiltIn");
                const ps = x.range.paragraphs;
                ps.load("items/style,items/styleBuiltIn");
                return { x, lastP, nextP, ps };
            });
            await context.sync();

            const styleNames = {};
            const builtinKey = {
                Normal: "Normal", Heading1: "Heading1", Heading2: "Heading2", Heading3: "Heading3",
                IntenseQuote: "IntenseQuote", ListParagraph: "ListParagraph"
            };
            for (const c of checks) {
                if (c.lastP.text === "" && !c.nextP.isNullObject) {
                    c.lastP.delete();
                } else if (c.x.atEnd && !c.nextP.isNullObject && c.nextP.text === "") {
                    c.nextP.styleBuiltIn = Word.BuiltInStyleName.normal;
                }
                for (const p of c.ps.items) {
                    const key = builtinKey[p.styleBuiltIn];
                    if (key && !styleNames[key]) styleNames[key] = p.style;
                }
            }
            if (!styleNames.Normal) styleNames.Normal = "Normal";
            await context.sync();

            const notes = [];
            if (missing.length) {
                notes.push(`Không tìm thấy ${ui.label} chưa chuẩn hóa số: ${missing.join(", ")}.`);
            }
            if (font.note) notes.push(font.note);
            try {
                await applyStyles(context, styleNames, font.font, notes);
            } catch (e) {
                notes.push("Không cập nhật được kiểu: " + (e.message || e));
            }
            try {
                await applyPageSetup(context, notes);
            } catch (e) {
                notes.push("Không đặt được khổ giấy A4: " + (e.message || e));
            }

            showWbStatus(mode, `Đã chuẩn hóa ${jobs.length} ${ui.label}.`, "success");
            showWbReport(mode, renderWorkbookReport(jobs, notes));
        });
        scanLessonsForPdf({ silent: true });
    } catch (error) {
        console.error(error);
        showWbStatus(mode, "Lỗi: " + (error.message || error), "error");
    } finally {
        setWbBusy(mode, false);
    }
}

/* ---------------------------------------------------------------- *
 * Xuất PDF các phần Heading 2 cho GoodNotes iPad (qua macOS Helper)
 * ---------------------------------------------------------------- */

let pdfLessonsCache = [];

function showPdfStatus(message, type = "info") {
    const box = document.getElementById("pdf-status-box");
    if (!box) return;
    if (!message) {
        box.style.display = "none";
        return;
    }
    const icons = { info: "⏳", success: "✅", warning: "⚠️", error: "❌" };
    box.className = `status-box ${type}`;
    document.getElementById("pdf-status-icon").textContent = icons[type] || "ℹ️";
    document.getElementById("pdf-status-message").textContent = message;
    box.style.display = "flex";
}

function setPdfBusy(busy) {
    const ids = ["btn-pdf-scan", "pdf-type-select", "pdf-lesson-select", "btn-pdf-toggle-all", "btn-pdf-export", "pdf-font-size", "btn-pdf-font-dec", "btn-pdf-font-inc"];
    for (const id of ids) {
        const el = document.getElementById(id);
        if (el) el.disabled = busy;
    }
    if (!busy) updatePdfExportButtonState();
}

function getPdfFontSize() {
    const input = document.getElementById("pdf-font-size");
    const v = parseFloat(input ? input.value : "14");
    if (isNaN(v)) return 14;
    return Math.max(12, Math.min(18, Math.round(v * 2) / 2));
}

function setPdfFontSize(val) {
    const input = document.getElementById("pdf-font-size");
    if (!input) return;
    const clamped = Math.max(12, Math.min(18, Math.round(val * 2) / 2));
    input.value = String(clamped);
}

function initPdfExportUi() {
    const btnScan = document.getElementById("btn-pdf-scan");
    const typeSelect = document.getElementById("pdf-type-select");
    const lessonSelect = document.getElementById("pdf-lesson-select");
    const btnToggleAll = document.getElementById("btn-pdf-toggle-all");
    const btnExport = document.getElementById("btn-pdf-export");
    const btnDec = document.getElementById("btn-pdf-font-dec");
    const btnInc = document.getElementById("btn-pdf-font-inc");
    const fontInput = document.getElementById("pdf-font-size");

    if (btnScan) btnScan.onclick = () => scanLessonsForPdf({ silent: false });
    if (typeSelect) typeSelect.onchange = () => renderPdfLessonDropdown();
    if (lessonSelect) lessonSelect.onchange = () => renderPdfSectionsForLesson(Number(lessonSelect.value));
    if (btnToggleAll) {
        btnToggleAll.onclick = () => {
            const boxes = Array.from(document.querySelectorAll("#pdf-sections-list input[type=checkbox]"));
            const allChecked = boxes.length > 0 && boxes.every((b) => b.checked);
            boxes.forEach((b) => { b.checked = !allChecked; });
            updatePdfExportButtonState();
        };
    }
    if (btnExport) btnExport.onclick = exportSelectedPdf;
    if (btnDec) btnDec.onclick = () => setPdfFontSize(getPdfFontSize() - 0.5);
    if (btnInc) btnInc.onclick = () => setPdfFontSize(getPdfFontSize() + 0.5);
    if (fontInput) fontInput.onchange = () => setPdfFontSize(getPdfFontSize());
}

function updatePdfExportButtonState() {
    const boxes = Array.from(document.querySelectorAll("#pdf-sections-list input[type=checkbox]"));
    const checkedCount = boxes.filter((b) => b.checked).length;
    const btnExport = document.getElementById("btn-pdf-export");
    const btnToggleAll = document.getElementById("btn-pdf-toggle-all");
    if (btnExport) btnExport.disabled = checkedCount === 0;
    if (btnToggleAll) {
        btnToggleAll.disabled = boxes.length === 0;
        btnToggleAll.textContent = (boxes.length > 0 && checkedCount === boxes.length) ? "Bỏ chọn" : "Chọn tất cả";
    }
}

function renderPdfSectionsForLesson(lessonIdx) {
    const listEl = document.getElementById("pdf-sections-list");
    if (!listEl) return;
    const lesson = pdfLessonsCache[lessonIdx];
    listEl.innerHTML = "";
    if (!lesson || !lesson.sections.length) {
        listEl.innerHTML = `<span class="pdf-empty">Bài này chưa có mục Heading 2 nào.</span>`;
        updatePdfExportButtonState();
        return;
    }
    for (const sec of lesson.sections) {
        const label = document.createElement("label");
        label.className = "pdf-sec-chip";
        const cb = document.createElement("input");
        cb.type = "checkbox";
        cb.value = String(sec.index);
        cb.checked = true;
        cb.onchange = updatePdfExportButtonState;
        const span = document.createElement("span");
        span.textContent = sec.title;
        label.appendChild(cb);
        label.appendChild(span);
        listEl.appendChild(label);
    }
    updatePdfExportButtonState();
}

function formatPdfOptionLabel(l) {
    const prefixMap = { lesson: "Bài", exercise: "Chương", topic: "Chuyên đề", exam: "Đề" };
    const prefix = prefixMap[l.category];
    const numTag = (prefix && l.number != null) ? `[${prefix} ${l.number}] ` : "";
    return `${numTag}${l.title} (${l.sections.length} phần)`;
}

function renderPdfLessonDropdown() {
    const typeEl = document.getElementById("pdf-type-select");
    const selectEl = document.getElementById("pdf-lesson-select");
    const listEl = document.getElementById("pdf-sections-list");
    if (!selectEl || !listEl) return;

    const chosenType = typeEl ? typeEl.value : "all";
    const prevTitle = selectEl.selectedOptions && selectEl.selectedOptions[0]
        ? selectEl.selectedOptions[0].dataset.title
        : null;

    const filtered = pdfLessonsCache
        .map((l, idx) => ({ l, idx }))
        .filter(({ l }) => chosenType === "all" || l.category === chosenType);

    selectEl.innerHTML = "";
    if (!filtered.length) {
        selectEl.disabled = true;
        const opt = document.createElement("option");
        opt.value = "";
        opt.textContent = pdfLessonsCache.length
            ? "Không có mục nào thuộc loại đã chọn"
            : "Chưa có mục đã chuẩn hóa (Heading 1 / 2)";
        selectEl.appendChild(opt);
        listEl.innerHTML = `<span class="pdf-empty">${pdfLessonsCache.length ? "Hãy đổi loại nội dung hoặc quét lại." : "Hãy chuẩn hóa bài trước rồi bấm Quét."}</span>`;
        updatePdfExportButtonState();
        return;
    }

    selectEl.disabled = false;
    let chosenIdx = filtered[0].idx;
    for (const { l, idx } of filtered) {
        const opt = document.createElement("option");
        opt.value = String(idx);
        opt.dataset.title = l.title;
        opt.textContent = formatPdfOptionLabel(l);
        selectEl.appendChild(opt);
        if (prevTitle && l.title === prevTitle) chosenIdx = idx;
    }
    selectEl.value = String(chosenIdx);
    renderPdfSectionsForLesson(chosenIdx);
}

async function scanLessonsForPdf({ silent = false } = {}) {
    const selectEl = document.getElementById("pdf-lesson-select");
    const listEl = document.getElementById("pdf-sections-list");
    if (!selectEl || !listEl) return;

    if (!silent) showPdfStatus("Đang quét danh sách mục…", "info");
    try {
        await Word.run(async (context) => {
            const paras = context.document.body.paragraphs;
            paras.load("items/text,items/styleBuiltIn,items/tableNestingLevel");
            await context.sync();

            const info = paras.items.map((p) => ({
                text: p.text || "",
                styleBuiltIn: p.styleBuiltIn || "",
                inTable: (p.tableNestingLevel || 0) > 0
            }));
            const { lessons } = PdfExport.scanDocumentStructure(info);
            pdfLessonsCache = lessons;

            renderPdfLessonDropdown();
            if (!silent) {
                if (lessons.length) showPdfStatus(`Đã tìm thấy ${lessons.length} mục.`, "success");
                else showPdfStatus("Chưa tìm thấy mục Heading 1 / Heading 2 nào trong tài liệu.", "warning");
            }
        });
    } catch (err) {
        console.error(err);
        if (!silent) showPdfStatus("Lỗi khi quét bài: " + (err.message || err), "error");
    }
}

async function postToPdfHelper(payload) {
    let lastError = null;
    for (const base of PDF_HELPER_ENDPOINTS) {
        try {
            const res = await fetch(`${base}/export-pdf`, {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify(payload)
            });
            const data = await res.json().catch(() => ({}));
            if (!res.ok || !data.ok) {
                throw new Error(data.error || `HTTP ${res.status}`);
            }
            return data;
        } catch (err) {
            lastError = err;
        }
    }
    throw lastError || new Error("Không kết nối được tới dịch vụ xuất PDF cục bộ.");
}

async function exportSelectedPdf() {
    const selectEl = document.getElementById("pdf-lesson-select");
    const lessonIdx = Number(selectEl ? selectEl.value : -1);
    const cachedLesson = pdfLessonsCache[lessonIdx];
    if (!cachedLesson) {
        showPdfStatus("Hãy bấm Quét bài và chọn một bài học trước.", "warning");
        return;
    }

    const selectedSecIndices = Array.from(document.querySelectorAll("#pdf-sections-list input[type=checkbox]:checked"))
        .map((cb) => Number(cb.value));
    if (!selectedSecIndices.length) {
        showPdfStatus("Hãy chọn ít nhất 1 phần (Heading 2) để xuất PDF.", "warning");
        return;
    }

    const selectedSecTitles = selectedSecIndices
        .map((i) => cachedLesson.sections[i] && cachedLesson.sections[i].title)
        .filter(Boolean);

    const options = {
        fontSizePt: getPdfFontSize(),
        wideLineSpacing: !!(document.getElementById("pdf-opt-wide") && document.getElementById("pdf-opt-wide").checked),
        pageBreakPerSection: !!(document.getElementById("pdf-opt-pagebreak") && document.getElementById("pdf-opt-pagebreak").checked),
        includeLessonTitle: !!(document.getElementById("pdf-opt-title") && document.getElementById("pdf-opt-title").checked)
    };

    setPdfBusy(true);
    showPdfStatus("Đang trích xuất nội dung từ Word…", "info");

    try {
        let html = "";
        let filename = "";

        await Word.run(async (context) => {
            const paras = context.document.body.paragraphs;
            paras.load("items/text,items/styleBuiltIn,items/style,items/isListItem,items/tableNestingLevel");
            await context.sync();

            const info = paras.items.map((p) => ({
                text: p.text || "",
                styleBuiltIn: p.styleBuiltIn || "",
                style: p.style || "",
                isListItem: !!p.isListItem,
                inTable: (p.tableNestingLevel || 0) > 0
            }));

            const { lessons } = PdfExport.scanDocumentStructure(info);
            const lesson = lessons.find((l) => l.title === cachedLesson.title) || lessons[lessonIdx];
            if (!lesson) {
                throw new Error("Không tìm thấy bài đã chọn. Hãy bấm Quét bài lại.");
            }

            const targetSections = selectedSecTitles
                .map((t, idx) => lesson.sections.find((s) => s.title === t) || lesson.sections[selectedSecIndices[idx]])
                .filter(Boolean);
            if (!targetSections.length) {
                throw new Error("Không tìm thấy các phần Heading 2 đã chọn. Hãy bấm Quét bài lại.");
            }

            // Gom các dải đoạn cần đọc: tiêu đề bài (nếu chọn) + các phần Heading 2
            const slices = [];
            if (options.includeLessonTitle && lesson.headerEnd >= lesson.start) {
                slices.push({ kind: "header", title: lesson.title, start: lesson.start, end: lesson.headerEnd });
            }
            for (const sec of targetSections) {
                slices.push({ kind: "section", title: sec.title, start: sec.start, end: sec.end });
            }

            // Nạp OOXML cho từng dải + thông tin listItem cho các đoạn danh sách
            const listItems = new Map();
            const ooxmlReqs = slices.map((sl) => {
                for (let i = sl.start; i <= sl.end; i++) {
                    if (!info[i].inTable && info[i].isListItem && !listItems.has(i)) {
                        const li = paras.items[i].listItemOrNullObject;
                        li.load("level,listString");
                        listItems.set(i, li);
                    }
                }
                const range = paras.items[sl.start].getRange("Whole").expandTo(paras.items[sl.end].getRange("Whole"));
                return { sl, ooxml: range.getOoxml() };
            });
            await context.sync();

            let headerHtmls = [];
            const sectionsOut = [];

            for (const { sl, ooxml } of ooxmlReqs) {
                const nodes = PdfExport.parseOoxmlNodes(ooxml.value);
                const outsideIndices = [];
                for (let i = sl.start; i <= sl.end; i++) {
                    if (!info[i].inTable) outsideIndices.push(i);
                }
                const htmls = [];
                let pCursor = 0;
                for (const node of nodes) {
                    if (node.kind === "table") {
                        const th = PdfExport.renderTableHtml(node);
                        if (th) htmls.push(th);
                        continue;
                    }
                    const idx = outsideIndices[pCursor++];
                    if (idx === undefined) {
                        const h = PdfExport.renderParagraphHtml({ text: "", styleBuiltIn: "", style: "", isListItem: false }, node);
                        if (h) htmls.push(h);
                        continue;
                    }
                    const li = listItems.get(idx);
                    const meta = {
                        text: info[idx].text,
                        styleBuiltIn: info[idx].styleBuiltIn,
                        style: info[idx].style,
                        isListItem: info[idx].isListItem,
                        listLevel: (li && !li.isNullObject) ? li.level : 0,
                        listString: (li && !li.isNullObject) ? li.listString : "•"
                    };
                    const h = PdfExport.renderParagraphHtml(meta, node);
                    if (h) htmls.push(h);
                }
                if (sl.kind === "header") {
                    headerHtmls = htmls;
                } else {
                    sectionsOut.push({ title: sl.title, htmls });
                }
            }

            filename = PdfExport.buildPdfFilename(lesson.title, targetSections.map((s) => s.title));
            html = PdfExport.buildPrintHtml({
                title: lesson.title,
                headerHtmls,
                sections: sectionsOut,
                options
            });
        });

        showPdfStatus("Đang tạo file PDF A4…", "info");
        const result = await postToPdfHelper({ html, filename, revealInFinder: true });
        showPdfStatus(`Đã xuất PDF: ${result.displayPath || result.filename}`, "success");
    } catch (err) {
        console.error(err);
        const msg = String(err && err.message || err);
        if (/Failed to fetch|Load failed|NetworkError|Không kết nối/i.test(msg)) {
            showPdfStatus("Chưa chạy helper xuất PDF trên Mac. Chạy tools/pdf-helper/install-launchd.sh để bật dịch vụ nền.", "error");
        } else {
            showPdfStatus("Lỗi xuất PDF: " + msg, "error");
        }
    } finally {
        setPdfBusy(false);
    }
}

/* ---------------------------------------------------------------- *
 * Nhận tín hiệu từ nút "Cập nhật Add-in" (giống trang định dạng bảng)
 * ---------------------------------------------------------------- */

async function forceReloadTaskpane() {
    try {
        if ("caches" in window) {
            const keys = await caches.keys();
            await Promise.all(keys.map((k) => caches.delete(k)));
        }
    } catch (e) { /* bỏ qua */ }
    try {
        const url = new URL(window.location.href);
        url.searchParams.set("_v", String(Date.now()));
        window.location.replace(url.toString());
    } catch (e) {
        window.location.reload();
    }
}

function initAddinReloadListener() {
    if (window.__hskReloadBound) return;
    window.__hskReloadBound = true;
    window.addEventListener("storage", (e) => {
        if (e.key === "thesis_addin_force_reload") forceReloadTaskpane();
    });
    try {
        if (typeof BroadcastChannel !== "undefined") {
            const ch = new BroadcastChannel("thesis_addin_channel");
            ch.onmessage = (msg) => {
                if (msg && msg.data === "force_reload") forceReloadTaskpane();
            };
        }
    } catch (e) { /* bỏ qua */ }
}
