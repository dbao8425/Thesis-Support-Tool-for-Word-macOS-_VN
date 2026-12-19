/*
 * Soạn bài HSK – tạo OOXML từ các block do mdParser sinh ra.
 *
 * - buildPackage(): gói Flat OPC (pkg:package) để chèn bằng range.insertOoxml().
 * - buildDocxParts(): các phần của một file .docx hoàn chỉnh (dùng cho test).
 *
 * Định dạng đặt hoàn toàn bằng kiểu (style); đoạn văn chỉ mang pStyle + numPr.
 * Run chỉ mang đậm / nghiêng (định dạng nội dòng của markdown).
 */

"use strict";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

// Thông số theo tài liệu 学习资料 gốc (twip = 1/20 pt; cỡ chữ = nửa pt)
const SPEC = {
    pageW: 11900,
    pageH: 16840,
    margin: 851,
    latinFont: "Times New Roman",
    defaultEastAsiaFont: "KaiTi"
};

const STYLE_NAMES = {
    Normal: "Normal",
    Heading1: "Heading 1",
    Heading2: "Heading 2",
    Heading3: "Heading 3",
    IntenseQuote: "Intense Quote",
    ListParagraph: "List Paragraph",
    Hoithoai: "Hội thoại",
    ExerciseItem: "Câu hỏi",
    McqOption: "Đáp án trắc nghiệm",
    Callout: "Ghi chú",
    TableCellText: "Nội dung bảng"
};

function esc(s) {
    return String(s)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
}

/* ---------------------------------------------------------------- *
 * styles.xml
 * ---------------------------------------------------------------- */

function buildStylesXml(eastAsiaFont) {
    const ea = esc(eastAsiaFont || SPEC.defaultEastAsiaFont);
    const lat = esc(SPEC.latinFont);
    const fonts = `<w:rFonts w:ascii="${lat}" w:hAnsi="${lat}" w:eastAsia="${ea}" w:cs="${lat}"/>`;
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="${W_NS}">
<w:docDefaults><w:rPrDefault><w:rPr>${fonts}<w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>
 <w:pPr><w:spacing w:before="0" w:after="0" w:line="312" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr>
 <w:rPr>${fonts}<w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:eastAsia="zh-CN"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>
 <w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="360" w:after="80"/><w:jc w:val="center"/><w:outlineLvl w:val="0"/></w:pPr>
 <w:rPr>${fonts}<w:b w:val="0"/><w:i w:val="0"/><w:color w:val="FF0000"/><w:sz w:val="56"/><w:szCs w:val="56"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/>
 <w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="160" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr>
 <w:rPr>${fonts}<w:b/><w:bCs/><w:i w:val="0"/><w:color w:val="196B24"/><w:sz w:val="40"/><w:szCs w:val="40"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/>
 <w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="160" w:after="80"/><w:outlineLvl w:val="2"/></w:pPr>
 <w:rPr>${fonts}<w:b/><w:bCs/><w:i w:val="0"/><w:color w:val="BF4E14"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="IntenseQuote"><w:name w:val="Intense Quote"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="30"/><w:qFormat/>
 <w:pPr><w:pBdr><w:top w:val="single" w:sz="4" w:space="10" w:color="0F4761"/><w:bottom w:val="single" w:sz="4" w:space="10" w:color="0F4761"/></w:pBdr>
 <w:spacing w:before="360" w:after="360"/><w:ind w:left="864" w:right="864"/><w:jc w:val="center"/></w:pPr>
 <w:rPr><w:i/><w:iCs/><w:color w:val="0F4761"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/>
 <w:pPr><w:contextualSpacing/><w:jc w:val="left"/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="Hoithoai"><w:name w:val="${esc(STYLE_NAMES.Hoithoai)}"/><w:basedOn w:val="Normal"/><w:qFormat/>
 <w:pPr><w:spacing w:before="40" w:after="40" w:line="264" w:lineRule="auto"/><w:ind w:left="567" w:firstLine="0"/><w:jc w:val="left"/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="ExerciseItem"><w:name w:val="${esc(STYLE_NAMES.ExerciseItem)}"/><w:basedOn w:val="Normal"/><w:qFormat/>
 <w:pPr><w:spacing w:before="20" w:after="40" w:line="300" w:lineRule="auto"/><w:ind w:left="420" w:hanging="420"/><w:jc w:val="left"/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="McqOption"><w:name w:val="${esc(STYLE_NAMES.McqOption)}"/><w:basedOn w:val="Normal"/><w:qFormat/>
 <w:pPr><w:spacing w:before="0" w:after="20" w:line="276" w:lineRule="auto"/><w:ind w:left="300" w:hanging="300"/><w:jc w:val="left"/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="Callout"><w:name w:val="${esc(STYLE_NAMES.Callout)}"/><w:basedOn w:val="Normal"/><w:qFormat/>
 <w:pPr><w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="0F4761"/></w:pBdr>
 <w:shd w:val="clear" w:color="auto" w:fill="F4F8FA"/>
 <w:spacing w:before="80" w:after="80" w:line="288" w:lineRule="auto"/><w:ind w:left="240" w:right="120"/><w:jc w:val="left"/></w:pPr>
 <w:rPr><w:i/><w:iCs/><w:color w:val="0F4761"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="TableCellText"><w:name w:val="${esc(STYLE_NAMES.TableCellText)}"/><w:basedOn w:val="Normal"/><w:qFormat/>
 <w:pPr><w:spacing w:before="20" w:after="20" w:line="264" w:lineRule="auto"/><w:jc w:val="left"/></w:pPr></w:style>
</w:styles>`;
}

/* ---------------------------------------------------------------- *
 * numbering.xml
 * ---------------------------------------------------------------- */

const ABS_BULLET = 9101;
const ABS_DECIMAL = 9102;

function lvl(ilvl, fmt, text, font) {
    const left = 720 * (ilvl + 1);
    const rpr = font ? `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr>` : "";
    return `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/>` +
        `<w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr>${rpr}</w:lvl>`;
}

function buildNumberingXml(numIds) {
    const bulletLvls = [
        lvl(0, "bullet", "•", "Times New Roman"),
        lvl(1, "bullet", "o", "Courier New"),
        lvl(2, "bullet", "▪", "Times New Roman")
    ];
    for (let i = 3; i < 9; i++) bulletLvls.push(lvl(i, "bullet", "•", "Times New Roman"));
    const decLvls = [];
    for (let i = 0; i < 9; i++) decLvls.push(lvl(i, "decimal", `%${i + 1}.`, null));

    let xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="${W_NS}">
<w:abstractNum w:abstractNumId="${ABS_BULLET}"><w:multiLevelType w:val="hybridMultilevel"/>${bulletLvls.join("")}</w:abstractNum>
<w:abstractNum w:abstractNumId="${ABS_DECIMAL}"><w:multiLevelType w:val="hybridMultilevel"/>${decLvls.join("")}</w:abstractNum>
`;
    for (const id of numIds) {
        if (id === 1) {
            xml += `<w:num w:numId="1"><w:abstractNumId w:val="${ABS_BULLET}"/></w:num>\n`;
        } else {
            // mỗi danh sách đánh số là một w:num riêng, bắt đầu lại từ 1
            let ov = "";
            for (let i = 0; i < 9; i++) ov += `<w:lvlOverride w:ilvl="${i}"><w:startOverride w:val="1"/></w:lvlOverride>`;
            xml += `<w:num w:numId="${id}"><w:abstractNumId w:val="${ABS_DECIMAL}"/>${ov}</w:num>\n`;
        }
    }
    xml += `</w:numbering>`;
    return xml;
}

/* ---------------------------------------------------------------- *
 * Nội dung
 * ---------------------------------------------------------------- */

function runXml(r) {
    if (r.br) return `<w:r><w:br/></w:r>`;
    let rpr = "";
    if (r.b) rpr += "<w:b/><w:bCs/>";
    if (r.i) rpr += "<w:i/><w:iCs/>";
    if (rpr) rpr = `<w:rPr>${rpr}</w:rPr>`;
    return `<w:r>${rpr}<w:t xml:space="preserve">${esc(r.t)}</w:t></w:r>`;
}

function paragraphXml(block) {
    let ppr = `<w:pStyle w:val="${block.style}"/>`;
    if (block.pageBreakBefore) {
        ppr += `<w:pageBreakBefore/>`;
    }
    if (block.list) {
        ppr += `<w:numPr><w:ilvl w:val="${block.list.level}"/><w:numId w:val="${block.list.numId}"/></w:numPr>`;
    }
    return `<w:p><w:pPr>${ppr}</w:pPr>${block.runs.map(runXml).join("")}</w:p>`;
}

function tableXml(block) {
    const rows = block.rows || [];
    if (!rows.length) return "";
    const numCols = Math.max(1, ...rows.map((r) => r.length));
    const printableW = SPEC.pageW - 2 * SPEC.margin; // 10198 dxa

    if (block.mcq) {
        const ind = 360;
        const tblW = printableW - ind;
        const baseW = Math.floor(tblW / numCols);
        const colWidths = Array.from({ length: numCols }, (_, i) => (
            i === numCols - 1 ? tblW - baseW * (numCols - 1) : baseW
        ));
        const gridCols = colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join("");
        const tblPr = `<w:tblPr>` +
            `<w:tblW w:w="${tblW}" w:type="dxa"/>` +
            `<w:tblInd w:w="${ind}" w:type="dxa"/>` +
            `<w:tblBorders>` +
            `<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
            `<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
            `<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
            `<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
            `<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
            `<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
            `</w:tblBorders>` +
            `<w:tblLayout w:type="fixed"/>` +
            `<w:tblCellMar><w:top w:w="20" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>` +
            `</w:tblPr>`;

        const trXml = rows.map((row) => {
            const tcs = colWidths.map((w, cIdx) => {
                const runs = row[cIdx] || [];
                return `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>` +
                    `<w:p><w:pPr><w:pStyle w:val="McqOption"/></w:pPr>${runs.map(runXml).join("")}</w:p></w:tc>`;
            }).join("");
            return `<w:tr><w:trPr><w:cantSplit/></w:trPr>${tcs}</w:tr>`;
        }).join("");

        return `<w:tbl>${tblPr}<w:tblGrid>${gridCols}</w:tblGrid>${trXml}</w:tbl>`;
    }

    // Bảng dữ liệu markdown (语法小结 / 学习小结)
    const baseW = Math.floor(printableW / numCols);
    const colWidths = Array.from({ length: numCols }, (_, i) => (
        i === numCols - 1 ? printableW - baseW * (numCols - 1) : baseW
    ));
    const gridCols = colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join("");
    const bdr = `w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"`;
    const tblPr = `<w:tblPr>` +
        `<w:tblW w:w="${printableW}" w:type="dxa"/>` +
        `<w:tblBorders><w:top ${bdr}/><w:left ${bdr}/><w:bottom ${bdr}/><w:right ${bdr}/><w:insideH ${bdr}/><w:insideV ${bdr}/></w:tblBorders>` +
        `<w:tblLayout w:type="autofit"/>` +
        `<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>` +
        `</w:tblPr>`;

    const trXml = rows.map((row, rIdx) => {
        const isHeader = Boolean(block.header && rIdx === 0);
        const trPr = isHeader ? `<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>` : `<w:trPr><w:cantSplit/></w:trPr>`;
        const tcs = colWidths.map((w, cIdx) => {
            const rawRuns = row[cIdx] || [];
            const runs = isHeader ? rawRuns.map((r) => (r.br ? r : Object.assign({}, r, { b: true }))) : rawRuns;
            const shd = isHeader ? `<w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>` : "";
            return `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${shd}</w:tcPr>` +
                `<w:p><w:pPr><w:pStyle w:val="TableCellText"/></w:pPr>${runs.map(runXml).join("")}</w:p></w:tc>`;
        }).join("");
        return `<w:tr>${trPr}${tcs}</w:tr>`;
    }).join("");

    return `<w:tbl>${tblPr}<w:tblGrid>${gridCols}</w:tblGrid>${trXml}</w:tbl>`;
}

function blockXml(block) {
    if (block.kind === "table") return tableXml(block);
    return paragraphXml(block);
}

function usedNumIds(blocks) {
    const ids = new Set([1]);
    for (const b of blocks) if (b.list) ids.add(b.list.numId);
    return Array.from(ids).sort((a, b) => a - b);
}

function bodyXml(blocks) {
    return blocks.map(blockXml).join("");
}

function sectPrXml() {
    const m = SPEC.margin;
    return `<w:sectPr><w:pgSz w:w="${SPEC.pageW}" w:h="${SPEC.pageH}"/>` +
        `<w:pgMar w:top="${m}" w:right="${m}" w:bottom="${m}" w:left="${m}" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>`;
}

function documentXml(blocks, withSectPr) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${bodyXml(blocks)}${withSectPr ? sectPrXml() : ""}</w:body></w:document>`;
}

const RELS_ROOT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;

const RELS_DOC = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>`;

function stripDecl(xml) {
    return xml.replace(/^<\?xml[^>]*\?>\s*/, "");
}

/**
 * Gói Flat OPC cho Range.insertOoxml().
 */
function buildPackage(blocks, opts) {
    opts = opts || {};
    const parts = [
        ["/_rels/.rels", "application/vnd.openxmlformats-package.relationships+xml", RELS_ROOT],
        ["/word/_rels/document.xml.rels", "application/vnd.openxmlformats-package.relationships+xml", RELS_DOC],
        ["/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", documentXml(blocks, false)],
        ["/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml", buildStylesXml(opts.eastAsiaFont)],
        ["/word/numbering.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml", buildNumberingXml(usedNumIds(blocks))]
    ];
    let xml = `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">`;
    for (const [name, type, data] of parts) {
        xml += `<pkg:part pkg:name="${name}" pkg:contentType="${type}"><pkg:xmlData>${stripDecl(data)}</pkg:xmlData></pkg:part>`;
    }
    xml += `</pkg:package>`;
    return xml;
}

/**
 * Các phần của một file .docx độc lập (để test / so sánh).
 */
function buildDocxParts(blocks, opts) {
    opts = opts || {};
    return {
        "[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>`,
        "_rels/.rels": RELS_ROOT,
        "word/_rels/document.xml.rels": RELS_DOC,
        "word/document.xml": documentXml(blocks, true),
        "word/styles.xml": buildStylesXml(opts.eastAsiaFont),
        "word/numbering.xml": buildNumberingXml(usedNumIds(blocks))
    };
}

const api = { buildPackage, buildDocxParts, buildStylesXml, buildNumberingXml, SPEC, STYLE_NAMES };

if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
}
