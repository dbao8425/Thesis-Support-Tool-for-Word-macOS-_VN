/*
 * Soạn bài HSK – bộ đọc markdown cho:
 *   - Bài tập theo chương (## 第N章…)
 *   - Chuyên đề ôn tập (### 专题一/二 và ## 专题三–十二)
 *   - Bài thi thử (## 测试一–十二)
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

function headingLevel(text) {
    const m = Md.trimAscii(text || "").match(/^(#{1,6})\s+/);
    return m ? m[1].length : 0;
}

function extractWorkbookNumber(title, mode) {
    const t = normHeading(title);
    if (mode === "exam") {
        const m = t.match(/^测试\s*([0-9〇零一二两兩三四五六七八九十百]+)/);
        return m ? parseZhOrNum(m[1]) : null;
    }
    if (mode === "topic") {
        const mSp = t.match(/^专题\s*([0-9〇零一二两兩三四五六七八九十百]+)/);
        return mSp ? parseZhOrNum(mSp[1]) : null;
    }
    if (mode === "chapter") {
        const mCh = t.match(/^第\s*([0-9〇零一二两兩三四五六七八九十百]+)\s*章/);
        return mCh ? parseZhOrNum(mCh[1]) : null;
    }
    // exercise: cả chương và chuyên đề
    const mCh = t.match(/^第\s*([0-9〇零一二两兩三四五六七八九十百]+)\s*章/);
    if (mCh) return parseZhOrNum(mCh[1]);
    const mSp = t.match(/^专题\s*([0-9〇零一二两兩三四五六七八九十百]+)/);
    if (mSp) return parseZhOrNum(mSp[1]);
    return null;
}

function isWorkbookHeadingText(s, mode) {
    const t = Md.trimAscii(String(s || ""));
    if (isAnswerHeading(t)) return false;
    if (mode === "exam") {
        return /^测试\s*[0-9〇零一二两兩三四五六七八九十百]+/.test(t);
    }
    if (mode === "topic") {
        return /^专题\s*[0-9〇零一二两兩三四五六七八九十百]+/.test(t);
    }
    if (mode === "chapter") {
        return /^第\s*[0-9〇零一二两兩三四五六七八九十百]+\s*章/.test(t);
    }
    return /^第\s*[0-9〇零一二两兩三四五六七八九十百]+\s*章/.test(t) ||
        /^专题\s*[0-9〇零一二两兩三四五六七八九十百]+/.test(t);
}

function isRawWorkbookHeading(text, mode) {
    const t = Md.trimAscii(text || "");
    // 专题一 và 专题二 trong file dùng ### (cấp 3), còn 专题三–十二 và 第N章 / 测试N dùng ## (cấp 2)
    const m = t.match(/^(#{1,3})\s+(.*)$/);
    if (!m) return false;
    const lvl = m[1].length;
    const body = Md.trimAscii(m[2]);
    if (lvl === 3) {
        return (mode === "topic" || mode === "exercise") && isWorkbookHeadingText(body, "topic");
    }
    return isWorkbookHeadingText(body, mode);
}

/**
 * Tìm các vùng Bài tập (chapter / topic / exercise) hoặc Bài thi (exam) chưa chuẩn hóa.
 * @param {{text:string, isHeading1:boolean, inTable?:boolean}[]} paras
 * @param {"exercise"|"chapter"|"topic"|"exam"} mode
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
            const lvl = headingLevel(text);
            const subKind = isWorkbookHeadingText(t, "exam")
                ? "exam"
                : (isWorkbookHeadingText(t, "topic") ? "topic" : "chapter");
            cur = {
                start: i,
                end: i,
                kind: subKind,
                rootLevel: lvl,
                title: t,
                lessonNumber: extractWorkbookNumber(t, subKind)
            };
            continue;
        }

        if (cur) {
            const lvl = headingLevel(text);
            // Khép vùng nếu gặp Heading 1 đã chuẩn hóa, hoặc gặp heading markdown cùng cấp / cao hơn cấp gốc của vùng
            if (p.isHeading1 || (lvl > 0 && lvl <= cur.rootLevel)) {
                close(i - 1);
            }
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
    const startRe = /(?:^|[\u3000：:]|[ \t]{2,})A(?:\.|[ \t]+)(?!：|:)/;
    const mStart = startRe.exec(s);
    if (!mStart) return null;

    const aOffset = mStart.index + (mStart[0].startsWith("A") ? 0 : mStart[0].search(/A/));
    const stemRaw = s.slice(0, aOffset);
    const stem = Md.trimAscii(stemRaw.replace(/\u3000+$/, ""));
    const tail = s.slice(aOffset);

    const parts = tail.split(/(?:\u3000+|[ \t]{2,})(?=[B-H](?:\.|[ \t]+)(?!：|:))/);
    if (parts.length < 3 || parts.length > 8) return null;

    const expected = ["A", "B", "C", "D", "E", "F", "G", "H"];
    const options = [];
    for (let i = 0; i < parts.length; i++) {
        const m = parts[i].match(/^([A-H])(?:\.[ \t]*|[ \t]+)(.*)$/);
        if (!m || m[1] !== expected[i]) return null;
        const val = Md.trimAscii(m[2].replace(/\u3000+$/, ""));
        if (!val) return null;
        options.push({ letter: m[1], text: val });
    }
    return { stem, options };
}

/**
 * Tách một dòng ngân hàng phương án rời (VD: "A 没关系，我也刚到。" hoặc "A. ...").
 */
function parseStandaloneOptionLine(line) {
    const t = Md.trimAscii(stripTrailingBackslash(line || ""));
    const m = t.match(/^([A-H])(?:\.[ \t]*|[ \t]+)(?!：|:)(.+)$/);
    if (!m) return null;
    return { letter: m[1], text: Md.trimAscii(m[2]) };
}

/**
 * Xếp danh sách phương án (A..F) thành bảng nhiều cột gọn (không viền, chia đều cột):
 * - Nếu tất cả phương án ngắn (≤ 6 ký tự, VD chọn từ điền chỗ trống): 1 hàng tối đa 6 cột.
 * - Nếu là câu dài (ghép câu / hội thoại): 2 cột (A|B, C|D, E|F) để tiết kiệm nửa số dòng.
 */
function buildOptionBankTable(options) {
    const maxLen = Math.max(...options.map((o) => o.text.length));
    let cols;
    if (options.length <= 4) {
        cols = options.length;
    } else if (maxLen <= 6) {
        cols = options.length; // 5 hoặc 6 từ ngắn trên 1 hàng
    } else if (maxLen <= 12) {
        cols = 3; // 2 hàng x 3 cột
    } else {
        cols = 2; // 2 cột gọn cho câu ghép dài
    }

    const rows = [];
    for (let i = 0; i < options.length; i += cols) {
        const row = [];
        for (let c = 0; c < cols; c++) {
            const opt = options[i + c];
            if (opt) {
                row.push([{ t: `${opt.letter}. `, b: true }, ...Md.parseInline(opt.text)]);
            } else {
                row.push([]);
            }
        }
        rows.push(row);
    }
    return { kind: "table", mcq: true, bordered: false, header: false, rows };
}

/**
 * Parse inline đồng thời chèn ngắt dòng mềm trước mỗi ký tự "★" (nếu không ở đầu đoạn).
 */
function parseInlineWithStars(text) {
    const s = String(text || "");
    if (!s.includes("★")) return Md.parseInline(s);
    const segments = s.split(/[ \t\u3000]*★/);
    const runs = [];
    for (let i = 0; i < segments.length; i++) {
        const seg = segments[i];
        if (i === 0) {
            const cleaned = seg.replace(/[ \t\u3000]+$/, "");
            if (cleaned) runs.push(...Md.parseInline(cleaned));
        } else {
            if (runs.length > 0) runs.push({ br: true });
            runs.push(...Md.parseInline("★" + seg));
        }
    }
    return runs;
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

function isAnswerHeading(titleText) {
    return /答案与|参考答案|^\s*答案\s*$|[\s　]答案(?:\s|$)/.test(titleText) && !/选择正确答案/.test(titleText);
}

/**
 * Chuyển đổi 1 chương Bài tập, 1 Chuyên đề hoặc 1 Đề thi từ mảng dòng markdown thành danh sách block.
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

    // Xác định cấp # gốc của mục (thường là 2 cho ## 第1章 / ## 测试一 / ## 专题三, hoặc 3 cho ### 专题一/二)
    let rootDepth = opts.rootLevel || 2;
    for (const l of lines) {
        const lvl = headingLevel(l);
        if (lvl > 0) {
            rootDepth = lvl;
            break;
        }
    }

    let afterTopHeading = false;
    let inSummary = false;
    let inAnswers = false;
    // Theo dõi để không tạo trang trắng chỉ có tiêu đề H1 + H2 đầu tiên
    let hasContentSinceLastBreak = false;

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
            idx--;
            if (rows.length) {
                blocks.push({ kind: "table", bordered: true, header: hasHeader, rows });
                report.dataTables++;
                hasContentSinceLastBreak = true;
            }
            afterTopHeading = false;
            continue;
        }

        // Tiêu đề markdown (ánh xạ theo độ sâu tương đối so với rootDepth)
        const hm = trimmed.match(/^(#{1,6})\s+(.*)$/);
        if (hm) {
            report.markdownFound = true;
            resetNumList();
            const depth = hm[1].length;
            const rel = depth - rootDepth;
            const titleText = Md.trimAscii(hm[2]).replace(/[*`]/g, "");

            if (rel <= 0) {
                // Heading 1 (tên chương / chuyên đề / đề thi)
                if (!report.title) report.title = titleText;
                const needBreak = Boolean((opts.pageBreakBefore && blocks.length === 0) || hasContentSinceLastBreak);
                push("Heading1", [{ t: titleText }], needBreak ? { pageBreakBefore: true } : null);
                afterTopHeading = true;
                inSummary = false;
                inAnswers = false;
                hasContentSinceLastBreak = false;
            } else if (rel === 1) {
                // Heading 2 (khối chính: 语法点一 / 本章综合练习 / 学习小结 / 答案与解析 / 一、阅读 / 二、书写 / 知识梳理...)
                afterTopHeading = false;
                const isAns = isAnswerHeading(titleText);
                if (/语法点/.test(titleText)) report.grammarPoints++;
                if (isAns) {
                    report.hasAnswers = true;
                    inAnswers = true;
                } else {
                    inAnswers = false;
                }
                inSummary = /语法小结|知识梳理|使用说明/.test(titleText);
                const needBreak = hasContentSinceLastBreak || isAns;
                push("Heading2", [{ t: titleText }], needBreak ? { pageBreakBefore: true } : null);
                hasContentSinceLastBreak = false;
            } else {
                // Heading 3 (tiểu mục: 一、选择正确答案 / 第一部分 / 语法小结...)
                afterTopHeading = false;
                const isAns = isAnswerHeading(titleText);
                if (isAns) {
                    report.hasAnswers = true;
                    inAnswers = true;
                }
                inSummary = /语法小结|知识梳理|使用说明/.test(titleText);
                const needBreak = hasContentSinceLastBreak || isAns;
                push("Heading3", [{ t: titleText }], needBreak ? { pageBreakBefore: true } : null);
                hasContentSinceLastBreak = false;
            }
            continue;
        }

        // Dòng metadata ngay sau tên chương/đề/chuyên đề -> Intense Quote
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
            hasContentSinceLastBreak = true;
            continue;
        }

        if (/\*\*|\*[^*]+\*|`[^`]+`/.test(trimmed)) report.markdownFound = true;

        // Gom nhiều dòng lựa chọn ghép câu liên tiếp (A ... \n B ... \n C ... \n D ...) thành bảng 2 cột gọn
        if (!inAnswers) {
            const firstOpt = parseStandaloneOptionLine(trimmed);
            if (firstOpt && firstOpt.letter === "A") {
                const bank = [firstOpt];
                const expectedLetters = "ABCDEFGH";
                let j = idx + 1;
                while (j < lines.length && bank.length < expectedLetters.length) {
                    const nextOpt = parseStandaloneOptionLine(lines[j]);
                    if (nextOpt && nextOpt.letter === expectedLetters[bank.length]) {
                        bank.push(nextOpt);
                        j++;
                    } else {
                        break;
                    }
                }
                if (bank.length >= 3) {
                    resetNumList();
                    blocks.push(buildOptionBankTable(bank));
                    report.mcqTables++;
                    hasContentSinceLastBreak = true;
                    idx = j - 1;
                    continue;
                }
            }
        }

        // Danh sách gạch đầu dòng (- ...)
        const indent = (raw.match(/^[ \t]*/) || [""])[0].replace(/\t/g, "    ").length;
        const bm = trimmed.match(RE_BULLET);
        if (bm && !/^\*\*/.test(trimmed)) {
            report.markdownFound = true;
            resetNumList();
            push("ListParagraph", Md.parseInline(bm[1]), {
                list: { kind: "bullet", numId: BULLET_NUM_ID, level: Math.min(2, Math.floor(indent / 2)) }
            });
            hasContentSinceLastBreak = true;
            continue;
        }

        // Dòng đánh số "N. ..."
        const nm = trimmed.match(RE_NUM);
        if (nm) {
            const numStr = nm[1];
            const rest = nm[2];
            hasContentSinceLastBreak = true;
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
                    ? [{ t: `${numStr}. `, b: true }, ...parseInlineWithStars(mcq.stem)]
                    : [{ t: `${numStr}.`, b: true }];
                push("ExerciseItem", stemRuns);
                blocks.push(buildOptionBankTable(mcq.options));
                report.mcqTables++;
            } else {
                push("ExerciseItem", [{ t: `${numStr}. `, b: true }, ...parseInlineWithStars(rest)]);
            }
            continue;
        }

        resetNumList();
        hasContentSinceLastBreak = true;

        // Dòng ngân hàng từ chọn điền chỗ trống cùng dòng với nhãn:
        // VD: "**（一）11—15题**　A 除了　B 越来越　C 被　D 一边　E 声音　F 着急"
        // hoặc "第一组：A 看起来　B 什么　C 哪儿　D 以为　E 新买的　F 好像"
        if (!inAnswers) {
            const bankLine = splitMcqOptions(trimmed);
            if (bankLine && bankLine.options.length >= 4) {
                if (bankLine.stem) {
                    push("Normal", Md.parseInline(bankLine.stem));
                }
                blocks.push(buildOptionBankTable(bankLine.options));
                report.mcqTables++;
                continue;
            }
        }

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

        // Đoạn văn thường (cũng hỗ trợ ★ xuống dòng mới)
        push("Normal", parseInlineWithStars(trimmed));
    }

    return { blocks, report, nextNumId };
}

const api = {
    extractWorkbookNumber,
    isWorkbookHeadingText,
    isRawWorkbookHeading,
    findWorkbookRegions,
    splitMcqOptions,
    parseStandaloneOptionLine,
    buildOptionBankTable,
    parseInlineWithStars,
    parseWorkbookUnit
};

if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
}
