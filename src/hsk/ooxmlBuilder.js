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
    Hoithoai: "Hội thoại"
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
    if (block.list) {
        ppr += `<w:numPr><w:ilvl w:val="${block.list.level}"/><w:numId w:val="${block.list.numId}"/></w:numPr>`;
    }
    return `<w:p><w:pPr>${ppr}</w:pPr>${block.runs.map(runXml).join("")}</w:p>`;
}

function usedNumIds(blocks) {
    const ids = new Set([1]);
    for (const b of blocks) if (b.list) ids.add(b.list.numId);
    return Array.from(ids).sort((a, b) => a - b);
}

function bodyXml(blocks) {
    return blocks.map(paragraphXml).join("");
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
