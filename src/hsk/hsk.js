/**
 * Soạn bài HSK – task pane
 * Chuyển markdown thô của Gemini (đã dán vào Word) thành bài học 学习资料.
 */

/* global Office, Word */

const Parser = require("./mdParser");
const Builder = require("./ooxmlBuilder");

const MSG_NO_TITLE = "Không tìm thấy tên bài (# 第…课). Hãy kiểm tra lại output của lệnh 词语.";
const MSG_NO_MARKDOWN = "Không tìm thấy markdown. Hãy dùng biểu tượng sao chép của AI Studio rồi dán lại.";
const MSG_NOTHING_TO_DO = "Không tìm thấy bài chưa chuẩn hóa nào. Các bài đã chuẩn hóa được giữ nguyên.";

// pt
const PAGE = { width: 595, height: 842, margin: 42.55 };

Office.onReady((info) => {
    initAddinReloadListener();
    if (info.host === Office.HostType.Word) {
        document.getElementById("btn-hsk-normalize").onclick = normalizeLessons;
        const filterInput = document.getElementById("hsk-lesson-filter");
        if (filterInput) {
            filterInput.addEventListener("keydown", (e) => {
                if (e.key === "Enter" && !document.getElementById("btn-hsk-normalize").disabled) {
                    normalizeLessons();
                }
            });
        }
    } else {
        showStatus("Trang này chỉ chạy trong Microsoft Word.", "warning");
    }
});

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
