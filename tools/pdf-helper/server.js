#!/usr/bin/env node
/**
 * Dịch vụ cục bộ trên macOS hỗ trợ xuất PDF A4 từ Word Add-in "Soạn bài HSK".
 * Chỉ lắng nghe trên 127.0.0.1 (không mở ra mạng ngoài).
 *
 * - HTTP:  http://127.0.0.1:18425
 * - HTTPS: https://localhost:18426 (tự bật nếu có cert trong ~/.office-addin-dev-certs/)
 *
 * PDF xuất ra được lưu tại ~/Downloads/HSK-PDF/ và mở chọn sẵn trong Finder.
 */

"use strict";

const http = require("http");
const https = require("https");
const fs = require("fs");
const path = require("path");
const os = require("os");
const crypto = require("crypto");
const { execFile } = require("child_process");

const HTTP_PORT = Number(process.env.HSK_PDF_HTTP_PORT || 18425);
const HTTPS_PORT = Number(process.env.HSK_PDF_HTTPS_PORT || 18426);
const OUTPUT_DIR = process.env.HSK_PDF_OUTPUT_DIR || path.join(os.homedir(), "Downloads", "HSK-PDF");
const MAX_BODY_BYTES = 20 * 1024 * 1024; // 20 MB

const ALLOWED_ORIGINS = new Set([
    "https://dbao8425.github.io",
    "https://localhost:3000",
    "http://localhost:3000"
]);

const CHROME_CANDIDATES = [
    process.env.CHROME_PATH,
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
    "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
    "/Applications/Chromium.app/Contents/MacOS/Chromium"
].filter(Boolean);

function findChromeBinary() {
    for (const p of CHROME_CANDIDATES) {
        try {
            if (fs.existsSync(p)) return p;
        } catch {}
    }
    return null;
}

function sanitizeFilename(name) {
    let base = String(name || "HSK_Lesson.pdf")
        .replace(/[\u0000-\u001f]/g, "")
        .replace(/[\\/:*?"<>|]/g, "_")
        .replace(/^\.+/, "")
        .trim();
    if (!base) base = "HSK_Lesson";
    if (!/\.pdf$/i.test(base)) base += ".pdf";
    return base.slice(0, 120);
}

function setCorsHeaders(req, res) {
    const origin = req.headers.origin;
    if (origin && ALLOWED_ORIGINS.has(origin)) {
        res.setHeader("Access-Control-Allow-Origin", origin);
        res.setHeader("Vary", "Origin");
    } else if (!origin) {
        res.setHeader("Access-Control-Allow-Origin", "*");
    }
    res.setHeader("Access-Control-Allow-Methods", "GET, POST, OPTIONS");
    res.setHeader("Access-Control-Allow-Headers", "Content-Type");
    res.setHeader("Access-Control-Allow-Private-Network", "true");
}

function sendJson(res, status, obj) {
    const body = JSON.stringify(obj);
    res.writeHead(status, {
        "Content-Type": "application/json; charset=utf-8",
        "Content-Length": Buffer.byteLength(body)
    });
    res.end(body);
}

function readJsonBody(req) {
    return new Promise((resolve, reject) => {
        const chunks = [];
        let total = 0;
        req.on("data", (chunk) => {
            total += chunk.length;
            if (total > MAX_BODY_BYTES) {
                reject(new Error("Dữ liệu quá lớn."));
                req.destroy();
                return;
            }
            chunks.push(chunk);
        });
        req.on("end", () => {
            try {
                const text = Buffer.concat(chunks).toString("utf8");
                resolve(text ? JSON.parse(text) : {});
            } catch (e) {
                reject(new Error("JSON không hợp lệ."));
            }
        });
        req.on("error", reject);
    });
}

function renderHtmlToPdf(chromeBin, html, outPdfPath) {
    return new Promise((resolve, reject) => {
        const id = crypto.randomBytes(8).toString("hex");
        const tmpHtml = path.join(os.tmpdir(), `hsk-pdf-${id}.html`);
        const tmpPdf = path.join(os.tmpdir(), `hsk-pdf-${id}.pdf`);
        const tmpProfile = path.join(os.tmpdir(), `hsk-chrome-${id}`);

        const cleanup = () => {
            try { fs.rmSync(tmpHtml, { force: true }); } catch {}
            try { fs.rmSync(tmpPdf, { force: true }); } catch {}
            try { fs.rmSync(tmpProfile, { recursive: true, force: true }); } catch {}
        };

        try {
            fs.writeFileSync(tmpHtml, html, "utf8");
        } catch (err) {
            cleanup();
            return reject(err);
        }

        const args = [
            "--headless=new",
            "--disable-gpu",
            "--no-first-run",
            "--no-default-browser-check",
            `--user-data-dir=${tmpProfile}`,
            "--no-pdf-header-footer",
            `--print-to-pdf=${tmpPdf}`,
            `file://${tmpHtml}`
        ];

        execFile(chromeBin, args, { timeout: 60000 }, (err, _stdout, stderr) => {
            if (err) {
                cleanup();
                return reject(new Error(`Chrome lỗi khi xuất PDF: ${stderr || err.message}`));
            }
            try {
                if (!fs.existsSync(tmpPdf) || fs.statSync(tmpPdf).size === 0) {
                    cleanup();
                    return reject(new Error("Không tạo được file PDF."));
                }
                fs.mkdirSync(path.dirname(outPdfPath), { recursive: true });
                fs.copyFileSync(tmpPdf, outPdfPath);
                cleanup();
                resolve(outPdfPath);
            } catch (copyErr) {
                cleanup();
                reject(copyErr);
            }
        });
    });
}

async function handleRequest(req, res) {
    setCorsHeaders(req, res);

    if (req.method === "OPTIONS") {
        res.writeHead(204);
        res.end();
        return;
    }

    const urlPath = (req.url || "/").split("?")[0];

    if (req.method === "GET" && urlPath === "/health") {
        const chrome = findChromeBinary();
        return sendJson(res, 200, {
            ok: true,
            chrome: Boolean(chrome),
            outputDir: OUTPUT_DIR
        });
    }

    if (req.method === "POST" && urlPath === "/export-pdf") {
        const chrome = findChromeBinary();
        if (!chrome) {
            return sendJson(res, 500, {
                ok: false,
                error: "Không tìm thấy Google Chrome (hoặc Edge/Brave) trên máy để xuất PDF."
            });
        }
        try {
            const body = await readJsonBody(req);
            if (!body || typeof body.html !== "string" || !body.html.trim()) {
                return sendJson(res, 400, { ok: false, error: "Thiếu nội dung HTML để xuất PDF." });
            }
            const filename = sanitizeFilename(body.filename);
            const outPath = path.join(OUTPUT_DIR, filename);
            await renderHtmlToPdf(chrome, body.html, outPath);

            if (body.revealInFinder !== false) {
                execFile("open", ["-R", outPath], () => {});
            }

            const displayPath = outPath.startsWith(os.homedir())
                ? "~" + outPath.slice(os.homedir().length)
                : outPath;

            return sendJson(res, 200, {
                ok: true,
                filename,
                path: outPath,
                displayPath
            });
        } catch (err) {
            return sendJson(res, 500, { ok: false, error: err.message || String(err) });
        }
    }

    sendJson(res, 404, { ok: false, error: "Not found" });
}

function start() {
    const httpServer = http.createServer(handleRequest);
    httpServer.listen(HTTP_PORT, "127.0.0.1", () => {
        console.log(`[HSK PDF Helper] HTTP listening on http://127.0.0.1:${HTTP_PORT}`);
    });

    const certDir = path.join(os.homedir(), ".office-addin-dev-certs");
    const certPath = path.join(certDir, "localhost.crt");
    const keyPath = path.join(certDir, "localhost.key");
    if (fs.existsSync(certPath) && fs.existsSync(keyPath)) {
        try {
            const httpsServer = https.createServer({
                cert: fs.readFileSync(certPath),
                key: fs.readFileSync(keyPath)
            }, handleRequest);
            httpsServer.listen(HTTPS_PORT, "127.0.0.1", () => {
                console.log(`[HSK PDF Helper] HTTPS listening on https://localhost:${HTTPS_PORT}`);
            });
        } catch (err) {
            console.warn("[HSK PDF Helper] Không khởi động được HTTPS:", err.message);
        }
    }
}

start();
