/*
 * Soạn bài HSK – bộ đọc markdown cho Bài tập (第N章 / 专题N) và Bài thi (测试N).
 *
 * Không phụ thuộc Office.js để test trực tiếp bằng Node.
 * Tái sử dụng parseInline, trimAscii, parseLessonFilter từ mdParser.js.
 */

"use strict";

const Md = require("./mdParser");

const BULLET_NUM_ID = 1;
const RE_HR = /^\s*([-*_])\s*\1\s*\1[\s\-*_]*$/;
const RE_BULLET = /^[-*•]\s+(.*)$/;
const RE_NUM = /^(\d+)\.\s+(.*)$/;

const ZH_DIGITS = {
    "〇": 0, "零": 0, "一": 1, "二": 2, "两": 2, "兩": 2,
    "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9
};

function parseZhOrNum(str) {
    const s = Md.trimAscii(String(str || ""));
    if (!s) return null;
    if (/^\d+$/.test(s)) {
        const n = parseInt(s, 10);
        return n > 0 ? n : null;
    }
    let total = 0;
    let cur = 0;
    let hasUnit = false;
    let prevDigit = false;
    for (let i = 0; i < s.length; i++) {
        const ch = s[i];
        if (ch in ZH_DIGITS) {
            const d = ZH_DIGITS[ch];
            cur = prevDigit ? cur * 10 + d : d;
            prevDigit = true;
        } else if (ch === "十") {
            total += (prevDigit ? cur : 1) * 10;
            cur = 0;
            prevDigit = false;
            hasUnit = true;
        } else if (ch === "百") {
            if (!prevDigit) return null;
            total += cur * 100;
            cur = 0;
            prevDigit = false;
            hasUnit = true;
        } else {
            return null;
        }
    }
    total += cur;
    if (!hasUnit && total === 0) return null;
    return total > 0 ? total : null;
}

function normHeading(text) {
    return Md.trimAscii(String(text || "").replace(/^#+\s*/, ""))
        .replace(/[*`]/g, "")
        .replace(/[ \t]+/g, " ");
}

function extractWorkbookNumber(title, mode) {
    const t = normHeading(title);
    if (mode === "exam") {
        const m = t.match(/^测试\s*([0-9〇零一二两兩三四五六七八九十百]+)/);
        return m ? parseZhOrNum(m[1]) : null;
    }
    // exercise: 第1章 / 第一章 / 专题三
    const mCh = t.match(/^第\s*([0-9〇零一二两兩三四五六七八九十百]+)\s*章/);
    if (mCh) return parseZhOrNum(mCh[1]);
    const mSp = t.match(/^专题\s*([0-9〇零一二两兩三四五六七八九十百]+)/);
    if (mSp) return parseZhOrNum(mSp[1]);
    return null;
}

function isWorkbookHeadingText(s, mode) {
    const t = Md.trimAscii(String(s || ""));
    if (mode === "exam") {
        return /^测试\s*[0-9〇零一二两兩三四五六七八九十百]+/.test(t);
    }
    return /^第\s*[0-9〇零一二两兩三四五六七八九十百]+\s*章/.test(t) ||
        /^专题\s*[0-9〇零一二两兩三四五六七八九十百]+/.test(t);
}

function isRawWorkbookHeading(text, mode) {
    const t = Md.trimAscii(text || "");
    const m = t.match(/^#{1,2}\s+(.*)$/);
    return !!(m && isWorkbookHeadingText(Md.trimAscii(m[1]), mode));
}

function isAnyRawTopBoundary(text) {
    const t = Md.trimAscii(text || "");
    return /^#{1,2}\s+\S/.test(t);
}

/**
 * Tìm các vùng Bài tập (## 第N章 / ## 专题N) hoặc Bài thi (## 测试N) chưa chuẩn hóa.
 * @param {{text:string, isHeading1:boolean, inTable?:boolean}[]} paras
 * @param {"exercise"|"exam"} mode
 */
function findWorkbookRegions(paras, mode) {
    const regions = [];
    let cur = null;

    const close = (endIdx) => {
        if (cur) {
            cur.end = endIdx;
            if (cur.end >= cur.start) regions.push(cur);
            cur = null;
        }
    };

    for (let i = 0; i < paras.length; i++) {
        const p = paras[i];
        if (p.inTable) continue;
        const text = p.text || "";

        if (isRawWorkbookHeading(text, mode)) {
            close(i - 1);
            const t = normHeading(text);
            cur = {
                start: i,
                end: i,
                kind: mode,
                title: t,
                lessonNumber: extractWorkbookNumber(t, mode)
            };
            continue;
        }

        // Bất kỳ tiêu đề cấp 1/2 khác hoặc Heading 1 đã chuẩn hóa sẽ khép vùng đang mở
        if (cur && (p.isHeading1 || isAnyRawTopBoundary(text))) {
            close(i - 1);
        }
    }
    close(paras.length - 1);
    return { regions };
}

/**
 * Tách câu trắc nghiệm dạng:
 *   "<câu hỏi>　A <optA>　B <optB>　C <optC>[　D <optD>]"
 * hoặc chỉ có phương án:
 *   "A <optA>　B <optB>　C <optC>[　D <optD>]"
 *
 * KHÔNG tách câu chọn vị trí ("这个 A 小区 B 很 C 安静 D 。")
 * và KHÔNG tách hội thoại ("A：...　B：...").
 */
function splitMcqOptions(text) {
    const s = String(text || "");
    // Tìm vị trí bắt đầu của "A " (đầu chuỗi hoặc đứng ngay sau khoảng trắng toàn góc U+3000 / >=2 dấu cách)
    const startRe = /(?:^|[\u3000]|[ \t]{2,})A(?:\.|[ \t]+)(?!：|:)/;
    const mStart = startRe.exec(s);
    if (!mStart) return null;

    const aOffset = mStart.index + (mStart[0].startsWith("A") ? 0 : mStart[0].search(/A/));
    const stem = Md.trimAscii(s.slice(0, mStart.index).replace(/\u3000+$/, ""));
    const tail = s.slice(aOffset);

    // Tách theo dấu phân cách U+3000 hoặc >=2 dấu cách trước B, C, D
    const parts = tail.split(/(?:\u3000+|[ \t]{2,})(?=[B-D](?:\.|[ \t]+)(?!：|:))/);
    if (parts.length < 3 || parts.length > 4) return null;

    const expected = ["A", "B", "C", "D"];
    const options = [];
    for (let i = 0; i < parts.length; i++) {
        const m = parts[i].match(/^([A-D])(?:\.[ \t]*|[ \t]+)(.*)$/);
        if (!m || m[1] !== expected[i]) return null;
        const val = Md.trimAscii(m[2].replace(/\u3000+$/, ""));
        if (!val) return null;
        options.push({ letter: m[1], text: val });
    }
    return { stem, options };
}

function isTableLine(line) {
    const t = Md.trimAscii(line || "");
    return t.startsWith("|") && t.endsWith("|") && t.length >= 3;
}

function isTableSepLine(line) {
    const t = Md.trimAscii(line || "");
    if (!isTableLine(t)) return false;
    const cells = t.slice(1, -1).split("|").map((c) => Md.trimAscii(c));
    return cells.length > 0 && cells.every((c) => /^:?-{2,}:?$/.test(c));
}

function parseTableCells(line) {
    const t = Md.trimAscii(line || "");
    return t.slice(1, -1).split("|").map((c) => Md.parseInline(Md.trimAscii(c)));
}

function stripTrailingBackslash(s) {
    return String(s || "").replace(/[ \t]*\\$/, "");
}

/**
 * Chuyển đổi 1 chương Bài tập hoặc 1 Đề thi từ mảng dòng markdown thành danh sách block.
 */
function parseWorkbookUnit(lines, opts) {
    opts = opts || {};
    const blocks = [];
    let nextNumId = 2;
    let curNumListId = null;

    const report = {
        title: "",
        grammarPoints: 0,
        questions: 0,
        mcqTables: 0,
        dataTables: 0,
        callouts: 0,
        hasAnswers: false,
        markdownFound: false
    };

    let afterTopHeading = false;
    let inSummary = false;
    let inAnswers = false;

    const push = (style, runs, extra) => {
        const b = Object.assign({ style, list: null, runs }, extra || {});
        blocks.push(b);
        return b;
    };

    const resetNumList = () => {
        curNumListId = null;
    };

    const getNumListId = () => {
        if (!curNumListId) curNumListId = nextNumId++;
        return curNumListId;
    };

    for (let idx = 0; idx < lines.length; idx++) {
        const raw = stripTrailingBackslash(lines[idx] || "");
        const trimmed = Md.trimAscii(raw);
        if (!trimmed) {
            resetNumList();
            continue;
        }
        if (RE_HR.test(trimmed)) {
            report.markdownFound = true;
            resetNumList();
            continue;
        }

        // Bảng markdown
        if (isTableLine(trimmed)) {
            report.markdownFound = true;
            resetNumList();
            const rows = [];
            let hasHeader = false;
            while (idx < lines.length && isTableLine(Md.trimAscii(lines[idx] || ""))) {
                const tLine = Md.trimAscii(lines[idx]);
                if (isTableSepLine(tLine)) {
                    if (rows.length === 1) hasHeader = true;
                } else {
                    rows.push(parseTableCells(tLine));
                }
                idx++;
            }
            idx--; // bù lại vòng for
            if (rows.length) {
                blocks.push({ kind: "table", bordered: true, header: hasHeader, rows });
                report.dataTables++;
            }
            afterTopHeading = false;
            continue;
        }

        // Tiêu đề cấp chương/đề (# hoặc ##) -> Heading 1
        const h12 = trimmed.match(/^#{1,2}\s+(.*)$/);
        if (h12) {
            report.markdownFound = true;
            resetNumList();
            const titleText = Md.trimAscii(h12[1]).replace(/[*`]/g, "");
            if (!report.title) report.title = titleText;
            push("Heading1", [{ t: titleText }], opts.pageBreakBefore && blocks.length === 0 ? { pageBreakBefore: true } : null);
            afterTopHeading = true;
            inSummary = false;
            inAnswers = false;
            continue;
        }

        // Tiêu đề khối chính (###) -> Heading 2
        const h3 = trimmed.match(/^###\s+(.*)$/);
        if (h3) {
            report.markdownFound = true;
            resetNumList();
            afterTopHeading = false;
            const titleText = Md.trimAscii(h3[1]).replace(/[*`]/g, "");
            const isAns = /答案/.test(titleText);
            if (/语法点/.test(titleText)) report.grammarPoints++;
            if (isAns) {
                report.hasAnswers = true;
                inAnswers = true;
            } else {
                inAnswers = false;
            }
            inSummary = false;
            push("Heading2", [{ t: titleText }], isAns ? { pageBreakBefore: true } : null);
            continue;
        }

        // Tiêu đề tiểu mục (####) -> Heading 3
        const h4 = trimmed.match(/^####\s+(.*)$/);
        if (h4) {
            report.markdownFound = true;
            resetNumList();
            afterTopHeading = false;
            const titleText = Md.trimAscii(h4[1]).replace(/[*`]/g, "");
            inSummary = /语法小结|使用说明/.test(titleText);
            push("Heading3", [{ t: titleText }]);
            continue;
        }

        // Dòng metadata ngay sau tên chương/đề -> Intense Quote
        if (afterTopHeading) {
            afterTopHeading = false;
            const cleanMeta = trimmed.replace(/\*\*/g, "");
            if (/\*\*/.test(trimmed)) report.markdownFound = true;
            push("IntenseQuote", [{ t: cleanMeta }]);
            continue;
        }

        // Blockquote (> Lưu ý... / > Mẹo dịch...) -> Callout
        const bq = trimmed.match(/^>\s?(.*)$/);
        if (bq) {
            report.markdownFound = true;
            resetNumList();
            push("Callout", Md.parseInline(Md.trimAscii(bq[1])));
            report.callouts++;
            continue;
        }

        if (/\*\*|\*[^*]+\*|`[^`]+`/.test(trimmed)) report.markdownFound = true;

        // Danh sách gạch đầu dòng (- ...)
        const indent = (raw.match(/^[ \t]*/) || [""])[0].replace(/\t/g, "    ").length;
        const bm = trimmed.match(RE_BULLET);
        if (bm && !/^\*\*/.test(trimmed)) {
            report.markdownFound = true;
            resetNumList();
            push("ListParagraph", Md.parseInline(bm[1]), {
                list: { kind: "bullet", numId: BULLET_NUM_ID, level: Math.min(2, Math.floor(indent / 2)) }
            });
            continue;
        }

        // Dòng đánh số "N. ..."
        const nm = trimmed.match(RE_NUM);
        if (nm) {
            const numStr = nm[1];
            const rest = nm[2];
            if (inSummary) {
                push("ListParagraph", Md.parseInline(rest), {
                    list: { kind: "num", numId: getNumListId(), level: 0 }
                });
                continue;
            }
            resetNumList();
            report.questions++;
            const mcq = !inAnswers ? splitMcqOptions(rest) : null;
            if (mcq) {
                const stemRuns = mcq.stem
                    ? [{ t: `${numStr}. `, b: true }, ...Md.parseInline(mcq.stem)]
                    : [{ t: `${numStr}.`, b: true }];
                push("ExerciseItem", stemRuns);
                const optRow = mcq.options.map((o) => [{ t: `${o.letter}. `, b: true }, ...Md.parseInline(o.text)]);
                blocks.push({ kind: "table", mcq: true, bordered: false, header: false, rows: [optRow] });
                report.mcqTables++;
            } else {
                push("ExerciseItem", [{ t: `${numStr}. `, b: true }, ...Md.parseInline(rest)]);
            }
            continue;
        }

        resetNumList();

        // Nhãn đứng riêng (**结构**, **注意**) hoặc nhãn đầu dòng (**用法：** ..., **一、选择：** ...)
        const onlyBoldLabel = trimmed.match(/^\*\*([^*]+)\*\*$/);
        if (onlyBoldLabel && onlyBoldLabel[1].length <= 20) {
            push("Normal", [{ t: onlyBoldLabel[1], b: true, i: true }]);
            continue;
        }
        const prefixLabel = trimmed.match(/^\*\*([^*]+[:：])\*\*\s*(.*)$/);
        if (prefixLabel) {
            const runs = [{ t: prefixLabel[1], b: true, i: true }];
            if (prefixLabel[2]) runs.push(...Md.parseInline(" " + prefixLabel[2]));
            push("Normal", runs);
            continue;
        }

        // Đoạn văn thường
        push("Normal", Md.parseInline(trimmed));
    }

    return { blocks, report, nextNumId };
}

const api = {
    extractWorkbookNumber,
    isWorkbookHeadingText,
    isRawWorkbookHeading,
    findWorkbookRegions,
    splitMcqOptions,
    parseWorkbookUnit
};

if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
}
