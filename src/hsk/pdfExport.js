/*
 * Soạn bài HSK – xuất PDF khổ A4 cho GoodNotes iPad.
 *
 * Không phụ thuộc Office.js để có thể test bằng Node.
 * Chuyển đổi cấu trúc bài (Heading 1 / Heading 2) và OOXML đoạn văn từ Word
 * thành HTML in A4 sắc nét (Chrome headless --print-to-pdf).
 */

"use strict";

const Md = require("./mdParser");
const Wb = require("./workbookParser");

function escHtml(s) {
    return String(s || "").replace(/[&<>"]/g, (c) => ({
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        "\"": "&quot;"
    }[c]));
}

function trimStr(s) {
    return String(s || "").replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, "");
}

function classifyHeadingTitle(title) {
    const t = trimStr(title);
    if (Md.isLessonTitleText(t)) {
        return { category: "lesson", number: Md.extractLessonNumber(t) };
    }
    if (Wb.isWorkbookHeadingText(t, "exam")) {
        return { category: "exam", number: Wb.extractWorkbookNumber(t, "exam") };
    }
    if (Wb.isWorkbookHeadingText(t, "topic")) {
        return { category: "topic", number: Wb.extractWorkbookNumber(t, "topic") };
    }
    if (Wb.isWorkbookHeadingText(t, "chapter")) {
        return { category: "exercise", number: Wb.extractWorkbookNumber(t, "chapter") };
    }
    return { category: "other", number: null };
}

/**
 * Quét danh sách đoạn văn trong tài liệu Word thành cấu trúc Bài (Heading 1) -> Phần (Heading 2).
 * @param {{text:string, styleBuiltIn:string, style?:string, inTable?:boolean}[]} paras
 */
function scanDocumentStructure(paras) {
    const lessons = [];
    let curLesson = null;
    let curSection = null;

    const closeSection = (endIdx) => {
        if (curSection) {
            curSection.end = endIdx;
            if (curSection.end >= curSection.start) {
                curLesson.sections.push(curSection);
            }
            curSection = null;
        }
    };

    const closeLesson = (endIdx) => {
        closeSection(endIdx);
        if (curLesson) {
            curLesson.end = endIdx;
            lessons.push(curLesson);
            curLesson = null;
        }
    };

    for (let i = 0; i < paras.length; i++) {
        const p = paras[i];
        if (p.inTable) continue;
        const text = trimStr(p.text);
        if (!text) continue;

        if (p.styleBuiltIn === "Heading1") {
            closeLesson(i - 1);
            const cls = classifyHeadingTitle(text);
            curLesson = {
                index: lessons.length,
                title: text,
                category: cls.category,
                number: cls.number,
                start: i,
                end: i,
                headerEnd: i,
                sections: []
            };
            continue;
        }

        if (p.styleBuiltIn === "Heading2") {
            if (!curLesson) {
                curLesson = {
                    index: lessons.length,
                    title: "Tài liệu hiện tại",
                    category: "other",
                    number: null,
                    start: i,
                    end: i,
                    headerEnd: i - 1,
                    sections: []
                };
            }
            closeSection(i - 1);
            curSection = {
                index: curLesson.sections.length,
                title: text,
                start: i,
                end: i
            };
            continue;
        }

        // Đoạn nằm ngay sau Heading 1, trước Heading 2 đầu tiên (VD: dòng nghĩa Intense Quote)
        if (curLesson && !curSection && curLesson.sections.length === 0) {
            curLesson.headerEnd = i;
        }
    }

    closeLesson(paras.length - 1);
    return { lessons };
}

/**
 * Giải mã thực thể XML cơ bản.
 */
function unescapeXml(s) {
    return String(s || "")
        .replace(/&lt;/g, "<")
        .replace(/&gt;/g, ">")
        .replace(/&quot;/g, "\"")
        .replace(/&apos;/g, "'")
        .replace(/&amp;/g, "&");
}

function parseSingleParagraphXml(pXml) {
    const styleM = pXml.match(/<w:pStyle\b[^>]*w:val="([^"]+)"/);
    const styleId = styleM ? styleM[1] : "";

    const runs = [];
    const rMatches = pXml.match(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g) || [];
    for (const rXml of rMatches) {
        const rPrM = rXml.match(/<w:rPr\b[^>]*>([\s\S]*?)<\/w:rPr>/);
        const rPr = rPrM ? rPrM[1] : "";
        const bold = /<w:b\b(?![^>]*w:val="(?:0|false)")/.test(rPr);
        const italic = /<w:i\b(?![^>]*w:val="(?:0|false)")/.test(rPr);

        const tokenRe = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<w:br\b[^>]*\/>|<w:cr\b[^>]*\/>|<w:tab\b[^>]*\/>/g;
        let m;
        while ((m = tokenRe.exec(rXml)) !== null) {
            const full = m[0];
            if (full.startsWith("<w:br") || full.startsWith("<w:cr")) {
                runs.push({ br: true });
            } else if (full.startsWith("<w:tab")) {
                runs.push({ t: "    ", b: bold, i: italic });
            } else {
                const text = unescapeXml(m[1]);
                if (text) runs.push({ t: text, b: bold, i: italic });
            }
        }
    }
    return { styleId, runs };
}

function parseSingleTableXml(tblXml) {
    const isMcq = /w:val="McqOption"/.test(tblXml) || (/<w:top\b[^>]*w:val="none"/.test(tblXml) && /<w:insideV\b[^>]*w:val="none"/.test(tblXml));
    const trMatches = tblXml.match(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g) || [];
    const rows = trMatches.map((trXml) => {
        const isHeader = /<w:tblHeader\b/.test(trXml);
        const tcMatches = trXml.match(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g) || [];
        const cells = tcMatches.map((tcXml) => {
            const pMatches = tcXml.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>|<w:p\b[^>]*\/>/g) || [];
            return pMatches.map(parseSingleParagraphXml);
        });
        return { isHeader, cells };
    });
    return { kind: "table", mcq: isMcq, rows };
}

/**
 * Tách OOXML thành chuỗi node cấp thân (<w:p> và <w:tbl>) giữ đúng thứ tự.
 */
function parseOoxmlNodes(ooxml) {
    const xml = String(ooxml || "");
    const bodyMatch = xml.match(/<w:body\b[^>]*>([\s\S]*?)<\/w:body>/);
    const body = bodyMatch ? bodyMatch[1] : xml;

    const nodes = [];
    const re = /<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>|<w:p\b[^>]*>[\s\S]*?<\/w:p>|<w:p\b[^>]*\/>/g;
    let m;
    while ((m = re.exec(body)) !== null) {
        const chunk = m[0];
        if (chunk.startsWith("<w:tbl")) {
            nodes.push(parseSingleTableXml(chunk));
        } else {
            nodes.push(Object.assign({ kind: "p" }, parseSingleParagraphXml(chunk)));
        }
    }
    return nodes;
}

/**
 * Tách một chuỗi OOXML thành danh sách các đoạn <w:p> ngoài bảng (tương thích ngược).
 */
function parseOoxmlParagraphs(ooxml) {
    return parseOoxmlNodes(ooxml).filter((n) => n.kind === "p");
}

function renderTableHtml(tblNode) {
    const rows = tblNode.rows || [];
    if (!rows.length) return "";

    if (tblNode.mcq) {
        const bodyRows = rows.map((row) => {
            const tds = row.cells.map((cellParas) => {
                const textHtml = cellParas.map((p) => renderRunsHtml(p.runs, "")).join("<br>");
                return `<td><div class="hsk-mcq-cell">${textHtml}</div></td>`;
            }).join("");
            return `<tr>${tds}</tr>`;
        }).join("");
        return `<table class="hsk-mcq-table"><tbody>${bodyRows}</tbody></table>`;
    }

    const bodyRows = rows.map((row, rIdx) => {
        const tag = (row.isHeader || rIdx === 0) ? "th" : "td";
        const cells = row.cells.map((cellParas) => {
            const textHtml = cellParas.map((p) => renderRunsHtml(p.runs, "")).join("<br>");
            return `<${tag}>${textHtml}</${tag}>`;
        }).join("");
        return `<tr>${cells}</tr>`;
    }).join("");
    return `<table class="hsk-data-table"><tbody>${bodyRows}</tbody></table>`;
}

function renderRunsHtml(runs, fallbackText) {
    if (!runs || !runs.length) {
        return escHtml(fallbackText || "").replace(/\u000b|\n/g, "<br>");
    }
    let out = "";
    for (const r of runs) {
        if (r.br) {
            out += "<br>";
            continue;
        }
        let chunk = escHtml(r.t);
        if (r.b && r.i) chunk = `<strong><em>${chunk}</em></strong>`;
        else if (r.b) chunk = `<strong>${chunk}</strong>`;
        else if (r.i) chunk = `<em>${chunk}</em>`;
        out += chunk;
    }
    return out;
}

function classifyParagraph(meta, ooxmlPara) {
    const sb = meta.styleBuiltIn || "";
    const sn = String(meta.style || "").toLowerCase();
    const sid = String((ooxmlPara && ooxmlPara.styleId) || "").toLowerCase();

    if (sb === "Heading1" || sid === "heading1") return "h1";
    if (sb === "Heading2" || sid === "heading2") return "h2";
    if (sb === "Heading3" || sid === "heading3") return "h3";
    if (sb === "IntenseQuote" || sid === "intensequote") return "quote";
    if (sn.includes("hội thoại") || sn.includes("hoithoai") || sid.includes("hoithoai")) return "dialogue";
    if (sn.includes("ghi chú") || sid === "callout") return "callout";
    if (sn.includes("câu hỏi") || sid === "exerciseitem") return "exercise";
    if (meta.isListItem || sb === "ListParagraph" || sid === "listparagraph") return "list";
    return "normal";
}

function renderParagraphHtml(meta, ooxmlPara) {
    const runs = ooxmlPara ? ooxmlPara.runs : null;
    const inner = renderRunsHtml(runs, meta.text);
    if (!trimStr(meta.text) && !inner) return "";

    const kind = classifyParagraph(meta, ooxmlPara);
    if (kind === "h1") return `<h1 class="hsk-h1">${inner}</h1>`;
    if (kind === "h2") return `<h2 class="hsk-h2">${inner}</h2>`;
    if (kind === "h3") return `<h3 class="hsk-h3">${inner}</h3>`;
    if (kind === "quote") return `<div class="hsk-quote">${inner}</div>`;
    if (kind === "dialogue") return `<p class="hsk-dialogue">${inner}</p>`;
    if (kind === "callout") return `<div class="hsk-callout">${inner}</div>`;
    if (kind === "exercise") return `<p class="hsk-exercise">${inner}</p>`;

    if (meta.isListItem) {
        const level = Math.max(0, Math.min(4, Number(meta.listLevel || 0)));
        const marker = trimStr(meta.listString || "•");
        return `<div class="hsk-list level-${level}"><span class="hsk-marker">${escHtml(marker)}</span><div class="hsk-list-body">${inner}</div></div>`;
    }

    return `<p class="hsk-p">${inner}</p>`;
}

/**
 * Tạo HTML hoàn chỉnh khổ A4 cho GoodNotes iPad.
 * @param {object} data
 * @param {string} data.title             Tiêu đề tài liệu (cho <title>)
 * @param {string[]} data.headerHtmls     Các đoạn tiêu đề bài (Heading 1 + dòng nghĩa)
 * @param {{title:string, htmls:string[]}[]} data.sections  Các phần Heading 2 đã chọn
 * @param {object} [data.options]
 * @param {number} [data.options.fontSizePt=14]
 * @param {boolean} [data.options.wideLineSpacing=true]
 * @param {boolean} [data.options.pageBreakPerSection=true]
 * @param {boolean} [data.options.includeLessonTitle=false]
 */
function buildPrintHtml(data) {
    const opts = Object.assign({
        fontSizePt: 14,
        wideLineSpacing: true,
        pageBreakPerSection: true,
        includeLessonTitle: false
    }, data.options || {});

    const basePt = Math.max(12, Math.min(18, Number(opts.fontSizePt) || 14));
    const h1Pt = Math.round(basePt * 2.0 * 10) / 10;
    const h2Pt = Math.round(basePt * 1.55 * 10) / 10;
    const h3Pt = Math.round(basePt * 1.05 * 10) / 10;
    const lineHeight = opts.wideLineSpacing ? 1.85 : 1.45;
    const paraGap = opts.wideLineSpacing ? Math.round(basePt * 0.55) : Math.round(basePt * 0.25);
    const dialogueLineHeight = opts.wideLineSpacing ? 1.75 : 1.35;

    let bodyHtml = "";
    const hasHeader = opts.includeLessonTitle && data.headerHtmls && data.headerHtmls.length > 0;
    if (hasHeader) {
        bodyHtml += `<header class="hsk-lesson-header">${data.headerHtmls.join("\n")}</header>\n`;
    }

    const sections = data.sections || [];
    sections.forEach((sec, idx) => {
        const cls = (opts.pageBreakPerSection && idx > 0) ? "hsk-section page-break" : "hsk-section";
        bodyHtml += `<section class="${cls}">\n${(sec.htmls || []).join("\n")}\n</section>\n`;
    });

    return `<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="UTF-8">
<title>${escHtml(data.title || "HSK Lesson")}</title>
<style>
@page {
    size: A4 portrait;
    margin: 15mm 15mm 16mm 15mm;
}
* {
    box-sizing: border-box;
}
html, body {
    margin: 0;
    padding: 0;
    background: #ffffff;
    color: #111111;
    font-family: "Times New Roman", "KaiTi", "Kaiti SC", "STKaiti", "Songti SC", serif;
    font-size: ${basePt}pt;
    line-height: ${lineHeight};
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
}
.hsk-lesson-header {
    margin-bottom: ${Math.round(basePt * 0.8)}pt;
}
.hsk-section.page-break {
    break-before: page;
    page-break-before: always;
}
.hsk-h1 {
    font-size: ${h1Pt}pt;
    font-weight: 400;
    color: #FF0000;
    text-align: center;
    margin: 0 0 ${Math.round(basePt * 0.45)}pt 0;
    line-height: 1.3;
    break-after: avoid;
    page-break-after: avoid;
}
.hsk-quote {
    font-style: italic;
    color: #0F4761;
    text-align: center;
    margin: ${Math.round(basePt * 0.6)}pt 28pt ${Math.round(basePt * 0.8)}pt 28pt;
    padding: ${Math.round(basePt * 0.45)}pt 6pt;
    border-top: 0.75pt solid #0F4761;
    border-bottom: 0.75pt solid #0F4761;
    line-height: 1.5;
}
.hsk-h2 {
    font-size: ${h2Pt}pt;
    font-weight: 700;
    color: #196B24;
    margin: ${Math.round(basePt * 0.6)}pt 0 ${Math.round(basePt * 0.45)}pt 0;
    line-height: 1.3;
    break-after: avoid;
    page-break-after: avoid;
}
.hsk-section > .hsk-h2:first-child {
    margin-top: 0;
}
.hsk-h3 {
    font-size: ${h3Pt}pt;
    font-weight: 700;
    color: #BF4E14;
    margin: ${Math.round(basePt * 0.7)}pt 0 ${Math.round(basePt * 0.3)}pt 0;
    line-height: 1.35;
    break-after: avoid;
    page-break-after: avoid;
}
.hsk-p {
    margin: 0 0 ${paraGap}pt 0;
    text-align: justify;
}
.hsk-dialogue {
    margin: 0 0 ${Math.round(paraGap * 0.85)}pt 0;
    padding-left: 10mm;
    line-height: ${dialogueLineHeight};
    text-align: left;
}
.hsk-list {
    display: flex;
    align-items: flex-start;
    margin: 0 0 ${paraGap}pt 0;
    text-align: left;
}
.hsk-list.level-0 { padding-left: 4mm; }
.hsk-list.level-1 { padding-left: 11mm; }
.hsk-list.level-2 { padding-left: 18mm; }
.hsk-list.level-3 { padding-left: 25mm; }
.hsk-list.level-4 { padding-left: 32mm; }
.hsk-marker {
    flex: 0 0 auto;
    min-width: 1.55em;
    padding-right: 0.35em;
    text-align: left;
}
.hsk-list-body {
    flex: 1 1 auto;
    min-width: 0;
}
.hsk-exercise {
    margin: 0 0 ${Math.round(paraGap * 0.7)}pt 0;
    padding-left: 2em;
    text-indent: -2em;
    text-align: left;
}
.hsk-callout {
    margin: ${Math.round(basePt * 0.4)}pt 0 ${Math.round(basePt * 0.55)}pt 0;
    padding: ${Math.round(basePt * 0.35)}pt ${Math.round(basePt * 0.6)}pt;
    border-left: 2.5pt solid #0F4761;
    background: #F4F8FA;
    color: #0F4761;
    font-style: italic;
    text-align: left;
}
.hsk-mcq-table {
    width: calc(100% - 1.6em);
    margin: 0 0 ${Math.round(paraGap * 0.85)}pt 1.6em;
    border-collapse: collapse;
    table-layout: fixed;
    break-inside: avoid;
}
.hsk-mcq-table td {
    vertical-align: top;
    padding: 0 8pt 2pt 0;
    border: none;
}
.hsk-mcq-cell {
    padding-left: 1.5em;
    text-indent: -1.5em;
    text-align: left;
    line-height: ${dialogueLineHeight};
}
.hsk-data-table {
    width: 100%;
    margin: ${Math.round(basePt * 0.4)}pt 0 ${Math.round(basePt * 0.65)}pt 0;
    border-collapse: collapse;
    font-size: ${Math.max(11, Math.round((basePt - 1) * 10) / 10)}pt;
    line-height: 1.45;
}
.hsk-data-table th, .hsk-data-table td {
    border: 0.6pt solid #CBD5E1;
    padding: 4pt 6pt;
    text-align: left;
    vertical-align: top;
}
.hsk-data-table th {
    background: #F1F5F9;
    font-weight: 700;
}
strong { font-weight: 700; }
em { font-style: italic; }
</style>
</head>
<body>
${bodyHtml}
</body>
</html>`;
}

/**
 * Tạo tên file PDF gọn gàng từ tên bài và danh sách phần đã chọn.
 */
function buildPdfFilename(lessonTitle, sectionTitles) {
    const clean = (s) => trimStr(s)
        .replace(/[\\/:*?"<>|]/g, "")
        .replace(/\s+/g, "_")
        .slice(0, 40);
    const shortLesson = clean(String(lessonTitle || "HSK").split(/[：:]/)[0]);
    const secs = (sectionTitles || []).map(clean).filter(Boolean);
    const secPart = secs.length > 0 && secs.length <= 3 ? "_" + secs.join("_") : (secs.length > 3 ? `_${secs.length}phan` : "");
    return `${shortLesson || "HSK"}${secPart}.pdf`;
}

const api = {
    scanDocumentStructure,
    classifyHeadingTitle,
    parseOoxmlNodes,
    parseOoxmlParagraphs,
    renderParagraphHtml,
    renderTableHtml,
    buildPrintHtml,
    buildPdfFilename
};

if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
}
