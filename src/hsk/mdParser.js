/*
 * Soạn bài HSK – bộ đọc markdown của Gemini.
 *
 * Không phụ thuộc Office.js để có thể chạy test bằng Node.
 * Đầu vào: mảng dòng văn bản (mỗi đoạn Word là một dòng).
 * Đầu ra: danh sách "block" (đoạn văn) mô tả kiểu, danh sách và các run chữ.
 *
 *   block = {
 *     style: "Heading1" | "Heading2" | "Heading3" | "IntenseQuote" | "Normal" | "ListParagraph" | "Hoithoai",
 *     list:  null | { kind: "num" | "bullet", numId: number, level: 0..2 },
 *     runs:  [ { t: string, b?: bool, i?: bool } | { br: true } ]
 *   }
 *
 * Quy tắc: chỉ bỏ ký hiệu markdown, không đổi chữ.
 */

"use strict";

/* ---------------------------------------------------------------- *
 * Tiện ích chung
 * ---------------------------------------------------------------- */

// Chỉ cắt dấu cách ASCII và tab, KHÔNG cắt khoảng trắng toàn góc (U+3000).
function trimAscii(s) {
    return s.replace(/^[ \t]+/, "").replace(/[ \t]+$/, "");
}

function leadingSpaces(s) {
    const m = s.match(/^[ \t]*/);
    return m ? m[0].replace(/\t/g, "    ").length : 0;
}

const CJK_RE = /[㐀-䶿一-鿿豈-﫿]/;

function hasCjk(s) {
    return CJK_RE.test(s);
}

// Chữ có dấu tiếng Việt (không có trong tiếng Trung)
const VI_RE = /[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]/i;

function isLessonTitleText(s) {
    // "第一课：…", "第 1 课 …" (đã bỏ dấu #)
    return /^第[^课\n]{1,8}课/.test(s);
}

// Dòng tiêu đề bài chưa chuẩn hóa: "# 第…课…"
function isRawLessonTitle(text) {
    const t = trimAscii(text || "");
    const m = t.match(/^#\s+(.*)$/);
    return !!(m && isLessonTitleText(trimAscii(m[1])));
}

function normTitle(text) {
    return trimAscii(String(text || "").replace(/^#+\s*/, ""))
        .replace(/[*`]/g, "")
        .replace(/\s+/g, " ");
}

const ZH_DIGITS = {
    "〇": 0, "零": 0, "一": 1, "二": 2, "两": 2, "兩": 2,
    "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9
};

function parseChineseNumber(str) {
    const s = trimAscii(String(str || ""));
    if (!s) return null;
    if (/^\d+$/.test(s)) {
        const n = parseInt(s, 10);
        return n > 0 ? n : null;
    }
    // Hỗ trợ 1..999: 一..九, 十, 十一..十九, 二十..九十九, 一百..九百九十九
    let total = 0;
    let cur = 0;
    let hasUnit = false;
    let prevDigit = false;
    for (let i = 0; i < s.length; i++) {
        const ch = s[i];
        if (ch in ZH_DIGITS) {
            const d = ZH_DIGITS[ch];
            if (prevDigit) {
                // Dạng ghép chữ số từng con, VD "一二" -> 12
                cur = cur * 10 + d;
            } else {
                cur = d;
                prevDigit = true;
            }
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

function extractLessonNumber(title) {
    if (!title) return null;
    const t = normTitle(title);
    const m = t.match(/^第\s*([^课\n]{1,8}?)\s*课/);
    if (!m) return null;
    return parseChineseNumber(m[1]);
}

function parseSingleLessonToken(token) {
    let s = trimAscii(String(token || ""));
    if (!s) return null;
    // Cho phép "第1课", "第一课", "Bài 1", "bài 12"
    const mZh = s.match(/^第\s*([^课\n]{1,8}?)\s*课$/);
    if (mZh) s = mZh[1];
    else {
        const mVi = s.match(/^b[aà]i\s+(\S+)$/i);
        if (mVi) s = mVi[1];
    }
    return parseChineseNumber(s);
}

/**
 * Phân tích ô nhập số hiệu bài:
 *   ""             -> { all: true, numbers: null, ordered: [], error: null }
 *   "1, 3, 5-7"    -> { all: false, numbers: Set([1,3,5,6,7]), ordered: [1,3,5,6,7], error: null }
 */
function parseLessonFilter(input) {
    const raw = trimAscii(String(input || ""));
    if (!raw) return { all: true, numbers: null, ordered: [], error: null };

    // Gộp khoảng trắng quanh dấu gạch nối để "2 - 4" thành "2-4", bỏ tiền tố "Bài "
    const normalized = raw
        .replace(/\bb[aà]i\s+/gi, "")
        .replace(/\s*[-–—]\s*/g, "-");
    const tokens = normalized.split(/[,;，、\s]+/).filter(Boolean);
    const numbers = new Set();
    const ordered = [];

    for (const tok of tokens) {
        if (tok.includes("-")) {
            const parts = tok.split("-");
            if (parts.length !== 2) {
                return { all: false, numbers: null, ordered: [], error: `Khoảng bài không hợp lệ: "${tok}". Ví dụ đúng: 2-4.` };
            }
            const a = parseSingleLessonToken(parts[0]);
            const b = parseSingleLessonToken(parts[1]);
            if (a === null || b === null || a > b) {
                return { all: false, numbers: null, ordered: [], error: `Khoảng bài không hợp lệ: "${tok}". Ví dụ đúng: 2-4.` };
            }
            if (b - a > 200) {
                return { all: false, numbers: null, ordered: [], error: `Khoảng bài quá lớn: "${tok}".` };
            }
            for (let n = a; n <= b; n++) {
                if (!numbers.has(n)) {
                    numbers.add(n);
                    ordered.push(n);
                }
            }
        } else {
            const n = parseSingleLessonToken(tok);
            if (n === null) {
                return { all: false, numbers: null, ordered: [], error: `Số hiệu bài không hợp lệ: "${tok}". Ví dụ đúng: 1 hoặc 1, 3, 5-7.` };
            }
            if (!numbers.has(n)) {
                numbers.add(n);
                ordered.push(n);
            }
        }
    }

    return { all: false, numbers, ordered, error: null };
}

function filterRegions(regions, filter) {
    const availableSet = new Set();
    for (const r of regions) {
        if (r.lessonNumber != null) availableSet.add(r.lessonNumber);
    }
    const available = Array.from(availableSet).sort((a, b) => a - b);

    if (!filter || filter.all) {
        return { matched: regions, missing: [], available };
    }
    const matched = regions.filter((r) => r.lessonNumber != null && filter.numbers.has(r.lessonNumber));
    const matchedSet = new Set(matched.map((r) => r.lessonNumber));
    const missing = filter.ordered.filter((n) => !matchedSet.has(n));
    return { matched, missing, available };
}

/* ---------------------------------------------------------------- *
 * Markdown nội dòng: **đậm**, *nghiêng*, ***đậm nghiêng***, `code` → đậm
 * ---------------------------------------------------------------- */

function parseInline(text, base) {
    base = base || {};
    const runs = [];
    let bold = false;
    let italic = false;
    let code = false;
    let buf = "";

    // Đếm số lượng để không xử lý dấu * lẻ (không có cặp) như ký hiệu.
    const starRuns = (text.match(/\*+/g) || []);
    let singles = 0;
    let doubles = 0;
    for (const r of starRuns) {
        if (r.length === 1) singles++;
        else if (r.length === 2) doubles++;
        else if (r.length === 3) { singles++; doubles++; }
    }
    const allowItalic = singles % 2 === 0;
    const allowBold = doubles % 2 === 0;
    const allowCode = ((text.match(/`/g) || []).length % 2) === 0;

    const flush = () => {
        if (buf) {
            runs.push({
                t: buf,
                b: !!(base.b || bold || code),
                i: !!(base.i || italic)
            });
            buf = "";
        }
    };

    let i = 0;
    while (i < text.length) {
        const ch = text[i];
        // ký tự thoát của markdown: \* \` \_ \# \>
        if (ch === "\\" && i + 1 < text.length && /[*`_#>\\[\]\-]/.test(text[i + 1])) {
            buf += text[i + 1];
            i += 2;
            continue;
        }
        if (ch === "`" && allowCode) {
            flush();
            code = !code;
            i++;
            continue;
        }
        if (ch === "*" && !code) {
            let n = 0;
            while (text[i + n] === "*") n++;
            if (n === 3 && allowBold && allowItalic) {
                flush();
                bold = !bold;
                italic = !italic;
                i += 3;
                continue;
            }
            if (n === 2 && allowBold) {
                flush();
                bold = !bold;
                i += 2;
                continue;
            }
            if (n === 1 && allowItalic) {
                flush();
                italic = !italic;
                i += 1;
                continue;
            }
            buf += text.substr(i, n);
            i += n;
            continue;
        }
        buf += ch;
        i++;
    }
    flush();
    return mergeRuns(runs);
}

function mergeRuns(runs) {
    const out = [];
    for (const r of runs) {
        const last = out[out.length - 1];
        if (last && !last.br && !r.br && !!last.b === !!r.b && !!last.i === !!r.i) {
            last.t += r.t;
        } else {
            out.push(Object.assign({}, r));
        }
    }
    return out;
}

function runsText(runs) {
    return runs.map(r => (r.br ? "\n" : r.t)).join("");
}

// In đậm mọi lần xuất hiện của `word` trong các run (không đụng run xuống dòng).
function boldWord(runs, word) {
    if (!word) return runs;
    const out = [];
    for (const r of runs) {
        if (r.br || r.b || r.t.indexOf(word) < 0) {
            out.push(r);
            continue;
        }
        const parts = r.t.split(word);
        parts.forEach((p, idx) => {
            if (p) out.push({ t: p, b: false, i: r.i });
            if (idx < parts.length - 1) out.push({ t: word, b: true, i: r.i });
        });
    }
    return mergeRuns(out);
}

function setItalic(runs) {
    return runs.map(r => (r.br ? r : Object.assign({}, r, { i: true })));
}

/* ---------------------------------------------------------------- *
 * Nhận dạng dòng
 * ---------------------------------------------------------------- */

const RE_HR = /^\s*(?:-{3,}|\*{3,}|_{3,})\s*$/;
const RE_HEADING = /^(#{1,6})\s+(.*)$/;
const RE_NUM = /^(\d{1,3})[.)、]\s+(.*)$/;
const RE_BULLET = /^[-*+•]\s+(.*)$/;
// * **Nhãn:** phần còn lại
const RE_LABEL = /^[-*+]\s+\*\*([^*]+?)\*\*\s*(.*)$/;
const RE_LABEL_NOBULLET = /^\*\*\s*(Ví dụ|Lý thuyết|Lưu ý|Lượng từ|Các từ ghép[^*]*|Các khung câu[^*]*|Cụm từ[^*]*)\s*[:：]?\s*\*\*\s*(.*)$/i;
// **12. 就 /jiù/ - … **
const RE_WORD = /^\*\*\s*(\d{1,3})[.)、]\s*(.+?)\s*\*\*\s*$/;
const RE_WORD_PLAIN = /^(\d{1,3})[.)、]\s+([^\s/]+)\s+\/[^/]+\/.*$/;

function labelKind(label) {
    const l = label.toLowerCase().replace(/[:：\s]+$/, "").trim();
    if (l.startsWith("ví dụ")) return "examples";
    if (l.startsWith("lý thuyết")) return "theory";
    if (l.startsWith("lưu ý")) return "notes";
    if (l.startsWith("lượng từ")) return "inline";
    return "list";
}

function sectionKind(title) {
    const t = title.replace(/[*`]/g, "");
    if (/生词|词语/.test(t)) return "vocab";
    if (/课文/.test(t)) return "text";
    if (/语法/.test(t)) return "grammar";
    if (/答案/.test(t)) return "answer";
    if (/练习/.test(t)) return "exercise";
    return "other";
}

/* ---------------------------------------------------------------- *
 * Bộ đọc một bài
 * ---------------------------------------------------------------- */

/**
 * @param {string[]} paragraphTexts  văn bản các đoạn thuộc vùng bài
 * @param {object}   opts            { numIdStart?: number }
 * @returns {{ blocks: object[], report: object, nextNumId: number }}
 */
function parseLesson(paragraphTexts, opts) {
    opts = opts || {};
    // Tách thêm theo ngắt dòng mềm / xuống dòng nếu có
    const lines = [];
    for (const p of paragraphTexts) {
        String(p).split(/\r\n|[\r\n\u000b\u2028]/).forEach(l => lines.push(l.replace(/\u00a0/g, " ")));
    }

    const BULLET_NUM_ID = 1;
    let nextNumId = Math.max(2, opts.numIdStart || 2);
    const newNumList = () => nextNumId++;

    const blocks = [];
    const report = {
        title: null,
        duplicateTitlesRemoved: 0,
        words: 0,
        grammarPoints: 0,
        exercises: 0,
        dialogueLines: 0,
        practiceLinesRemoved: 0,
        oddPairs: [],
        markdownFound: false
    };

    // ---- trạng thái ----
    let section = null;       // vocab | text | grammar | exercise | answer | other
    let h3 = "";
    let lessonTitle = null;
    let expectMeaning = false;
    let skipMeaning = false;

    let wordListId = null;    // danh sách đánh số các từ trong 生词
    let wordCount = 0;
    let curWord = null;       // { head }
    let labelMode = null;     // examples | list | inline | theory | notes | null
    let numListId = null;     // danh sách đánh số đang mở (bị đặt lại ở H2/H3/nhãn)
    let pair = null;          // { block, hasTranslation, index }
    let pairIndex = 0;
    let dialogMode = null;    // practice | original | null
    let lastItem = null;      // mục danh sách để nối dòng thụt (练习/答案)

    const push = (style, runs, list) => {
        const b = { style, list: list || null, runs };
        blocks.push(b);
        return b;
    };

    const closePair = () => {
        if (pair && !pair.hasTranslation) {
            pair.block.runs.push({ br: true });
            report.oddPairs.push(describePair(pair));
        }
        pair = null;
    };

    const describePair = (p) => {
        const where = section === "vocab"
            ? `生词 – từ ${wordCount}${curWord ? " (" + curWord.head + ")" : ""}`
            : `${h3 || section || ""}`;
        const what = p.missing === "chinese" ? "thiếu câu tiếng Trung" : "thiếu dòng dịch";
        return `${where}, ví dụ ${p.index}: ${what}`;
    };

    const resetLabel = () => {
        closePair();
        labelMode = null;
        numListId = null;
        pairIndex = 0;
        lastItem = null;
    };

    const ensureNumList = () => {
        if (numListId == null) numListId = newNumList();
        return numListId;
    };

    // Một dòng ví dụ (cặp Trung – Việt)
    const handleExampleLine = (content, listFor) => {
        const num = content.match(RE_NUM);
        let body = num ? num[2] : content;
        body = body.replace(/^[-*+]\s+/, "");
        const startPair = (runs, missing) => {
            closePair();
            pairIndex++;
            const blk = push("ListParagraph", runs, listFor());
            pair = { block: blk, hasTranslation: false, index: pairIndex, missing };
        };
        if (num) {
            startPair(boldWord(parseInline(body), curWord && section === "vocab" ? curWord.head : null), "translation");
            return;
        }
        if (pair && !pair.hasTranslation) {
            pair.block.runs.push({ br: true });
            pair.block.runs.push(...setItalic(parseInline(body)));
            pair.hasTranslation = true;
            return;
        }
        // Dòng không số và không có câu Trung đứng trước
        if (hasCjk(body) && !VI_RE.test(body)) {
            startPair(boldWord(parseInline(body), curWord && section === "vocab" ? curWord.head : null), "translation");
        } else {
            closePair();
            pairIndex++;
            const blk = push("ListParagraph", [{ br: true }].concat(setItalic(parseInline(body))), listFor());
            report.oddPairs.push(describePair({ index: pairIndex, missing: "chinese" }));
            void blk;
        }
    };

    for (let li = 0; li < lines.length; li++) {
        const raw = lines[li].replace(/\s+$/, "");
        if (!trimAscii(raw)) continue;
        if (RE_HR.test(raw)) { report.markdownFound = true; continue; }

        // ---- bỏ dấu > ----
        let quoted = false;
        let content = raw;
        const indentRaw = leadingSpaces(raw);
        let stripped = trimAscii(raw);
        if (/^>/.test(stripped)) {
            quoted = true;
            report.markdownFound = true;
            stripped = stripped.replace(/^(>\s?)+/, "");
        }
        const indent = quoted ? leadingSpaces(stripped) : indentRaw;
        content = trimAscii(stripped);
        if (!content) continue;
        if (/[*`]|^#|^- /.test(content)) report.markdownFound = true;

        // ---- tiêu đề # ----
        const hm = content.match(RE_HEADING);
        if (hm && !quoted) {
            const level = hm[1].length;
            const text = trimAscii(hm[2]).replace(/\s#+$/, "");
            if (level === 1) {
                const nt = normTitle(text);
                if (lessonTitle !== null && nt === lessonTitle) {
                    // tên bài lặp lại: bỏ cả dòng nghĩa đi kèm
                    report.duplicateTitlesRemoved++;
                    skipMeaning = true;
                    expectMeaning = false;
                    continue;
                }
                resetLabel();
                if (lessonTitle === null && isLessonTitleText(nt)) {
                    lessonTitle = nt;
                    report.title = nt;
                }
                push("Heading1", parseInline(text));
                expectMeaning = true;
                skipMeaning = false;
                section = null;
                continue;
            }
            expectMeaning = false;
            skipMeaning = false;
            if (level === 2) {
                resetLabel();
                section = sectionKind(text);
                h3 = "";
                curWord = null;
                dialogMode = null;
                if (section === "vocab") wordListId = null;
                push("Heading2", parseInline(text));
                continue;
            }
            // ### trở xuống
            resetLabel();
            h3 = normTitle(text);
            dialogMode = null;
            curWord = section === "vocab" ? curWord : null;
            if (section === "grammar" && /^[A-Z]\d+[.．、]/.test(h3)) report.grammarPoints++;
            if (section === "exercise") report.exercises++;
            push("Heading3", parseInline(text));
            continue;
        }

        // ---- dòng nghĩa của tên bài ----
        if (expectMeaning || skipMeaning) {
            const looksMd = quoted || RE_NUM.test(content) || RE_BULLET.test(content) || /^\*\*/.test(content);
            const wasSkip = skipMeaning;
            expectMeaning = false;
            skipMeaning = false;
            if (!looksMd) {
                if (!wasSkip) push("IntenseQuote", parseInline(content));
                continue;
            }
        }

        /* ======================= 生词 ======================= */
        if (section === "vocab") {
            const wm = !quoted && (content.match(RE_WORD) || content.match(RE_WORD_PLAIN));
            if (wm) {
                resetLabel();
                const inner = content.match(RE_WORD) ? content.match(RE_WORD)[2] : content.replace(RE_NUM, "$2");
                const headM = inner.match(/^(\S+?)\s*(\/.*|-.*|\s.*)?$/);
                const head = headM ? headM[1] : inner;
                const rest = inner.slice(head.length);
                if (wordListId == null) wordListId = newNumList();
                wordCount++;
                report.words++;
                curWord = { head: head.replace(/[*`]/g, "") };
                push("ListParagraph",
                    [{ t: curWord.head, b: true, i: false }].concat(parseInline(rest)),
                    { kind: "num", numId: wordListId, level: 0 });
                continue;
            }
            const lm = !quoted && (content.match(RE_LABEL) || content.match(RE_LABEL_NOBULLET));
            if (lm) {
                resetLabel();
                const label = trimAscii(lm[1]);
                const rest = lm[2] || "";
                labelMode = labelKind(label);
                const runs = [{ t: label, b: true, i: true }];
                if (rest) runs.push(...parseInline(" " + rest));
                push("ListParagraph", mergeRuns(runs), { kind: "bullet", numId: BULLET_NUM_ID, level: curWord ? 1 : 0 });
                continue;
            }
            if (curWord && labelMode === "examples") {
                handleExampleLine(content, () => ({ kind: "bullet", numId: BULLET_NUM_ID, level: 2 }));
                continue;
            }
            if (curWord && labelMode) {
                // cụm từ / khung câu / dòng con khác
                const body = content.replace(RE_NUM, "$2").replace(RE_BULLET, "$1");
                push("ListParagraph", parseInline(body), { kind: "bullet", numId: BULLET_NUM_ID, level: 2 });
                continue;
            }
            // Khung danh từ riêng hoặc dòng khác trước từ đầu tiên
            const bm = content.match(RE_BULLET);
            if (bm) {
                push("ListParagraph", parseInline(bm[1]), { kind: "bullet", numId: BULLET_NUM_ID, level: Math.min(2, Math.floor(indent / 2)) });
                continue;
            }
            push("Normal", parseInline(content));
            continue;
        }

        /* ======================= 课文 ======================= */
        if (section === "text") {
            const plain = content.replace(/[*`]/g, "").replace(/^[-+]\s+/, "");
            if (/^Phiên bản luyện tập\s*[:：]?\s*$/i.test(plain)) {
                dialogMode = "practice";
                continue;
            }
            if (/^Phiên bản gốc\s*[:：]?\s*$/i.test(plain)) {
                dialogMode = "original";
                continue;
            }
            if (dialogMode === "practice") {
                report.practiceLinesRemoved++;
                continue;
            }
            const nm = content.match(RE_NUM);
            if (nm) {
                lastItem = push("ListParagraph", parseInline(nm[2]), { kind: "num", numId: ensureNumList(), level: 0 });
                continue;
            }
            const body = content.replace(/^[-*+]\s+(?!\*)/, "").replace(/^[-+]\s+/, "");
            const speakerBold = /^\*\*[^*]{1,40}?[:：]\s*\*\*/.test(body) || /^\*\*[^*]{1,40}?\*\*\s*[:：]/.test(body);
            if (dialogMode === "original" || speakerBold) {
                let runs = parseInline(body);
                if (!runs.some(r => r.b)) {
                    // tên người nói chưa đậm: đậm phần trước dấu :
                    const m = body.match(/^([^:：]{1,40}[:：])(.*)$/);
                    if (m && !/[。？！.?!]/.test(m[1])) {
                        runs = [{ t: m[1], b: true, i: false }].concat(parseInline(m[2]));
                    }
                }
                push("Hoithoai", mergeRuns(runs));
                report.dialogueLines++;
                continue;
            }
            const bm = content.match(RE_BULLET);
            if (bm && !/^\*\*/.test(content)) {
                push("ListParagraph", parseInline(bm[1]), { kind: "bullet", numId: BULLET_NUM_ID, level: Math.min(2, Math.floor(indent / 2)) });
                continue;
            }
            push("Normal", parseInline(content));
            continue;
        }

        /* ======================= 语法 ======================= */
        if (section === "grammar") {
            const lm = !quoted && (content.match(RE_LABEL) || content.match(RE_LABEL_NOBULLET));
            if (lm) {
                resetLabel();
                const label = trimAscii(lm[1]);
                labelMode = labelKind(label);
                const runs = [{ t: label, b: true, i: true }];
                if (lm[2]) runs.push(...parseInline(" " + lm[2]));
                push("Normal", mergeRuns(runs));
                continue;
            }
            if (labelMode === "examples") {
                if (numListId == null) numListId = newNumList();
                const id = numListId;
                handleExampleLine(content, () => ({ kind: "num", numId: id, level: 0 }));
                continue;
            }
            const nm = content.match(RE_NUM);
            if (nm) {
                lastItem = push("ListParagraph", parseInline(nm[2]), { kind: "num", numId: ensureNumList(), level: 0 });
                continue;
            }
            const bm = content.match(RE_BULLET);
            if (bm && !/^\*\*/.test(content)) {
                const lvl = indent >= 2 ? (labelMode === "notes" ? 1 : Math.min(2, Math.floor(indent / 2))) : 0;
                push("ListParagraph", parseInline(bm[1]), { kind: "bullet", numId: BULLET_NUM_ID, level: lvl });
                continue;
            }
            push("Normal", parseInline(content));
            continue;
        }

        /* ================= 练习 / 答案 / khác ================= */
        // dòng thụt ≥ 2 dấu cách ngay sau một câu → cùng mục, ngắt dòng mềm
        if (lastItem && !quoted && indentRaw >= 2 && !RE_NUM.test(content)) {
            lastItem.runs.push({ br: true });
            lastItem.runs.push(...parseInline(content));
            continue;
        }
        if (quoted && lastItem && indent >= 2 && !RE_NUM.test(content)) {
            lastItem.runs.push({ br: true });
            lastItem.runs.push(...parseInline(content));
            continue;
        }
        const nm = content.match(RE_NUM);
        if (nm) {
            lastItem = push("ListParagraph", parseInline(nm[2]), { kind: "num", numId: ensureNumList(), level: 0 });
            continue;
        }
        const lm = !quoted && content.match(RE_LABEL);
        if (lm) {
            resetLabel();
            const runs = [{ t: trimAscii(lm[1]), b: true, i: true }];
            if (lm[2]) runs.push(...parseInline(" " + lm[2]));
            push("Normal", mergeRuns(runs));
            continue;
        }
        const bm = content.match(RE_BULLET);
        if (bm && !/^\*\*/.test(content)) {
            lastItem = null;
            push("ListParagraph", parseInline(bm[1]), { kind: "bullet", numId: BULLET_NUM_ID, level: Math.min(2, Math.floor(indent / 2)) });
            continue;
        }
        lastItem = null;
        push("Normal", parseInline(content));
    }
    closePair();

    return { blocks, report, nextNumId };
}

/* ---------------------------------------------------------------- *
 * Xác định vùng các bài trong tài liệu
 * ---------------------------------------------------------------- */

/**
 * @param {{text:string, isHeading1:boolean, inTable?:boolean}[]} paras
 * @returns {{ regions: {start:number,end:number,kind:string,title:string|null}[], orphan: boolean }}
 *   kind = "titled"       – bắt đầu bằng "# 第…课"
 *          "continuation" – markdown dán sau một bài đã chuẩn hóa (không có tên bài)
 */
function findRegions(paras) {
    const regions = [];
    let cur = null;
    let seenNormalized = false;
    let lastNormalizedTitle = null;
    let orphan = false;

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
        if (isRawLessonTitle(text)) {
            const t = normTitle(text);
            if (cur && cur.kind === "titled" && cur.title === t) continue; // tên bài lặp lại
            close(i - 1);
            cur = { start: i, end: i, kind: "titled", title: t, lessonNumber: extractLessonNumber(t) };
            continue;
        }
        if (p.isHeading1 && isLessonTitleText(trimAscii(text))) {
            close(i - 1);
            seenNormalized = true;
            lastNormalizedTitle = normTitle(text);
            continue;
        }
        if (!cur && /^\s*#{2,6}\s+\S/.test(text)) {
            if (seenNormalized) {
                cur = {
                    start: i,
                    end: i,
                    kind: "continuation",
                    title: null,
                    parentTitle: lastNormalizedTitle,
                    lessonNumber: extractLessonNumber(lastNormalizedTitle)
                };
            } else {
                orphan = true;
            }
        }
    }
    close(paras.length - 1);
    return { regions, orphan };
}

function looksLikeMarkdown(text) {
    const t = trimAscii(text || "");
    return /^(#{1,6}\s|>|[-*]\s+\*\*|\*\*)/.test(t) || /\*\*[^*]+\*\*/.test(t) || RE_HR.test(t);
}

function looksLikeRichPaste(text) {
    const t = trimAscii(text || "");
    return /^Phiên bản (luyện tập|gốc)\s*[:：]?$/i.test(t) || /^Speaker \d/.test(t);
}

const api = {
    parseLesson,
    parseInline,
    findRegions,
    filterRegions,
    extractLessonNumber,
    parseLessonFilter,
    isRawLessonTitle,
    isLessonTitleText,
    looksLikeMarkdown,
    looksLikeRichPaste,
    runsText,
    trimAscii
};

if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
}
