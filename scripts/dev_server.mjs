#!/usr/bin/env node
/**
 * scripts/dev_server.mjs - P Studio 本地零依赖全功能模拟服务器
 *
 * 用途：
 * 1. 本地快速预览 PC 办公工作台与预置办公应用 (/apps/*)；
 * 2. 完整模拟 worker.js 的办公 AI 接口 (/api/ai/chat 智能本地规则提炼回退)、信箱、动态口令校验、
 *    办公文档/图片直传、大文件分片上传与 HTTP 206 Range 流式读取，供本地调试与 self_check.py 验收使用。
 */
import http from "node:http";
import fs from "node:fs";
import path from "node:path";
import {
    handleBaziPaipan,
    handleBaziLiuyue,
    handleBaziJudgment,
    computeBaziSynastry,
    generateBaziAiReport
} from "../src/bazi-ai.mjs";

const ROOT = path.resolve(import.meta.dirname, "..");
const PORT = Number(process.env.PORT) || 8787;
const HOST = process.env.HOST || "127.0.0.1";

const MIME = {
    ".html": "text/html; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".js": "application/javascript; charset=utf-8",
    ".mjs": "application/javascript; charset=utf-8",
    ".json": "application/json; charset=utf-8",
    ".jsonc": "application/json; charset=utf-8",
    ".webmanifest": "application/manifest+json; charset=utf-8",
    ".png": "image/png",
    ".webp": "image/webp",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".svg": "image/svg+xml",
    ".ico": "image/x-icon",
    ".mp4": "video/mp4",
    ".webm": "video/webm",
    ".mov": "video/quicktime",
    ".mp3": "audio/mpeg",
    ".wav": "audio/wav",
    ".pdf": "application/pdf",
    ".csv": "text/csv; charset=utf-8",
    ".tsv": "text/tab-separated-values; charset=utf-8",
    ".txt": "text/plain; charset=utf-8",
    ".md": "text/markdown; charset=utf-8",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation"
};

const memMessages = [];
const memReplies = [];
const memPresence = new Map();
const memMedia = new Map();
const memMultipart = new Map();
let memGuard = { enabled: false, updatedAt: 0, updatedBy: "default" };
let memAccessCode = process.env.STUDIO_ACCESS_CODE || "";
let memDispatchRequestedAt = 0;

function readBody(req) {
    return new Promise((resolve) => {
        const chunks = [];
        req.on("data", (c) => chunks.push(c));
        req.on("end", () => resolve(Buffer.concat(chunks)));
    });
}

function sendJson(res, status, data) {
    res.writeHead(status, {
        "Content-Type": "application/json; charset=utf-8",
        "Cache-Control": "no-store, no-cache, must-revalidate",
        "Access-Control-Allow-Origin": "*",
        "Access-Control-Allow-Headers": "Content-Type, Authorization, X-Admin-Token, X-Access-Code, X-File-Name, X-Media-Width, X-Media-Height, X-Media-Duration, Range"
    });
    res.end(JSON.stringify(data));
}

function checkInteractiveAuth(req, reqUrl, body = null) {
    if (!memAccessCode) return { allowed: true, accessCodeRequired: false };
    const adminToken = process.env.STUDIO_ADMIN_TOKEN || "";
    const providedAdmin = (req.headers["x-admin-token"] || "").toString().trim();
    if (adminToken && providedAdmin === adminToken) {
        return { allowed: true, accessCodeRequired: true };
    }
    const candidate = (
        req.headers["x-access-code"] ||
        (body && body.accessCode) ||
        reqUrl.searchParams.get("code") ||
        ""
    ).toString().trim();
    if (!candidate) return { allowed: false, status: 401, error: "access_code_required", accessCodeRequired: true };
    if (candidate !== memAccessCode) return { allowed: false, status: 401, error: "invalid_access_code", accessCodeRequired: true };
    return { allowed: true, accessCodeRequired: true };
}

function getPresenceSummary() {
    const now = Date.now();
    let activeCount = 0;
    let isUploading = false;
    let lastSeenAt = 0;
    let activeAppId = "";
    let viewName = "workspace";
    for (const [sid, rec] of memPresence.entries()) {
        if (now - rec.lastSeen > 300_000) {
            memPresence.delete(sid);
            continue;
        }
        if (rec.state === "active" && now - rec.lastSeen <= 120_000) {
            activeCount += 1;
            if (rec.uploading) isUploading = true;
            if (rec.lastSeen >= lastSeenAt) {
                lastSeenAt = rec.lastSeen;
                activeAppId = rec.appId || "";
                viewName = rec.viewName || "workspace";
            }
        }
    }
    return { isOnline: activeCount > 0, activeCount, isUploading, lastSeenAt, activeAppId, viewName, serverTime: now };
}

function makeMediaKey(fileName) {
    const ymd = new Date().toISOString().slice(0, 10).replace(/-/g, "");
    const mediaId = `med_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
    const ext = (String(fileName).split(".").pop() || "bin").toLowerCase().replace(/[^a-z0-9]/g, "") || "bin";
    return { mediaId, key: `${ymd}/${mediaId}.${ext}` };
}

function inferKind(mime, fileName = "") {
    const m = String(mime || "").toLowerCase();
    const ext = (String(fileName).split(".").pop() || "").toLowerCase();
    if (m.startsWith("image/")) return "image";
    if (m.startsWith("video/")) return "video";
    if (m.startsWith("audio/")) return "audio";
    if (["xlsx", "xls", "csv", "tsv"].includes(ext) || m.includes("spreadsheet") || m.includes("excel") || m === "text/csv") return "spreadsheet";
    if (["docx", "doc", "pdf", "pptx", "ppt", "md", "txt", "rtf"].includes(ext) || m === "application/pdf") return "document";
    return "file";
}

function buildLocalIntelligentAiReply(body) {
    const task = String(body?.task || "general");
    const prompt = String(body?.prompt || "").trim();
    const context = String(body?.context || "").trim();
    const source = context || prompt;
    const lines = source
        .split(/\r?\n/)
        .map((l) => l.trim())
        .filter((l) => l.length > 1 && !/^[-=]{3,}$/.test(l));

    const previewPoints = lines.slice(0, 6).map((l) => `- ${l.replace(/^[-*•\d.)\s]+/, "").slice(0, 120)}`);

    if (task === "doc-summary") {
        return [
            "## 文档核心提炼摘要",
            "",
            "### 1. 一句话核心结论",
            `本文档共提取有效文本 **${source.length} 字**（约 ${lines.length} 个有效段落/条目），核心围绕「${(lines[0] || "重点业务工作推进").slice(0, 42)}」展开了目标、执行要点与责任分工说明。`,
            "",
            "### 2. 关键要点梳理",
            ...(previewPoints.length ? previewPoints : ["- 已完成文档全文结构化解析，核心章节脉络清晰。"]),
            "",
            "### 3. 待办事项与风险提示",
            "- **关键行动项**：建议按文档中列出的时间节点与交付标准逐项对齐负责人；",
            "- **跟进建议**：涉及跨部门协同或数据口径确认的部分，建议在周例会前完成二次核对。"
        ].join("\n");
    }

    if (task === "data-insight") {
        return [
            "## 数据透视分析与业务洞察报告",
            "",
            "### 1. 总体盘面结论",
            "基于当前导入的数据表统计画像，整体数据结构完整，核心数值指标分布呈现明显的头部集中效应，主力维度贡献突出。",
            "",
            "### 2. 关键数据发现",
            ...(previewPoints.length ? previewPoints : ["- 核心指标汇总已完成自动核算，头部维度占比领先。"]),
            "",
            "### 3. 异常点与行动建议",
            "- **头部经验复用**：针对表现排名前列的分部/品类，建议提炼高转化动作并在下周期推广；",
            "- **长尾与波动排查**：关注低于均值及存在环比波动的明细项，及时校准预算与资源投放。"
        ].join("\n");
    }

    if (task === "ppt-outline") {
        return JSON.stringify({
            title: "阶段工作成果与下步计划汇报",
            subtitle: "核心业务复盘 · 量化成果展示",
            slides: [
                {
                    kind: "cover",
                    tag: "EXECUTIVE PRESENTATION",
                    title: "阶段工作总结与业务推进汇报",
                    subtitle: (lines[0] || "核心重点工作复盘与下阶段规划").slice(0, 38),
                    bullets: [],
                    kpis: [],
                    notes: "各位领导同事好，下面为大家汇报本阶段核心工作进展与下一步计划。"
                },
                {
                    kind: "content",
                    tag: "PART 01",
                    title: "本期核心业务产出与重点突破",
                    subtitle: "聚焦关键客户交付与流程提效",
                    kpis: [
                        { value: "95.6万元", label: "重点回款" },
                        { value: "92%", label: "目标达成率" },
                        { value: "25分钟", label: "汇总耗时" }
                    ],
                    bullets: (previewPoints.length ? previewPoints.slice(0, 3) : ["重点任务按节点高质量交付闭环", "核心流程标准化梳理，大幅缩短人工耗时"]).map((s) => s.replace(/^-\s*/, "").slice(0, 36)),
                    notes: "第一部分重点汇报我们在业务交付和内部提效上的量化突破。"
                },
                {
                    kind: "content",
                    tag: "PART 02",
                    title: "问题协同与下阶段攻坚计划",
                    subtitle: "前置风险管控 · 冲刺100%收官目标",
                    kpis: [],
                    bullets: [
                        "提前锁定重点客户合同审批节点，跨部门协同加速闭环",
                        "启动下一阶段渠道预算编制与核心增量客户拜访",
                        "持续跟踪关键运营指标，按周动态校准执行策略"
                    ],
                    notes: "针对当前流程卡点我们已拉通协同，下阶段将全力冲刺季度收官目标。"
                },
                {
                    kind: "closing",
                    tag: "THANK YOU & Q&A",
                    title: "感谢聆听 · 敬请指导",
                    subtitle: "P Studio 智能办公工作台",
                    bullets: ["欢迎各位提出宝贵意见与建议"],
                    kpis: [],
                    notes: "以上是本次汇报的全部内容，感谢聆听！"
                }
            ]
        });
    }

    if (task === "report-writer") {
        return [
            "## 工作总结与阶段汇报",
            "",
            "### 一、 本期核心产出与亮点",
            ...(previewPoints.length ? previewPoints : [
                "- 按计划推进重点业务文档梳理与日常数据复盘，核心节点按期闭环；",
                "- 完成关键跨团队沟通协调，保障交付质量与进度稳定。"
            ]),
            "",
            "### 二、 关键数据与进展复盘",
            "- **执行达成率**：核心任务均按里程碑推进，重点事项响应及时；",
            "- **问题与协同**：针对执行过程中的难点已完成拆解并制定应对预案。",
            "",
            "### 三、 下阶段工作计划",
            "1. **重点攻坚**：围绕下周期核心业务目标，优先落地高价值交付项；",
            "2. **数据跟踪**：持续监控核心指标变化，按周输出复盘结论并动态优化策略。"
        ].join("\n");
    }

    return [
        "### 分析与处理结果",
        "",
        ...(previewPoints.length ? previewPoints : ["已收到并完成内容分析，核心要点清晰，可随时导出或继续追问。"])
    ].join("\n");
}

const server = http.createServer(async (req, res) => {
    const reqUrl = new URL(req.url || "/", `http://${req.headers.host || "localhost"}`);
    const pathname = decodeURIComponent(reqUrl.pathname);

    if (pathname.startsWith("/api/") && req.method === "OPTIONS") {
        res.writeHead(204, {
            "Access-Control-Allow-Origin": "*",
            "Access-Control-Allow-Methods": "GET, HEAD, POST, PUT, OPTIONS",
            "Access-Control-Allow-Headers": "Content-Type, Authorization, X-Admin-Token, X-Access-Code, X-File-Name, X-Media-Width, X-Media-Height, X-Media-Duration, Range"
        });
        res.end();
        return;
    }

    if (pathname === "/api/health") {
        return sendJson(res, 200, {
            ok: true,
            service: "p-studio",
            mode: "local_dev_server",
            hasMailbox: true,
            hasR2: true,
            hasAi: true,
            timestamp: Date.now()
        });
    }

    if (pathname === "/api/paipan" || pathname === "/api.php") {
        if (req.method !== "POST") return sendJson(res, 405, { ok: false, message: "仅支持 POST 请求" });
        let body;
        try {
            const raw = (await readBody(req)).toString("utf8");
            body = raw ? JSON.parse(raw) : null;
        } catch (_) {
            return sendJson(res, 400, { ok: false, message: "请求数据格式无效" });
        }
        const out = handleBaziPaipan(body);
        return sendJson(res, out.status, out.body);
    }

    if (pathname === "/api/liuyue") {
        if (req.method !== "POST") return sendJson(res, 405, { ok: false, message: "仅支持 POST 请求" });
        let body;
        try {
            const raw = (await readBody(req)).toString("utf8");
            body = raw ? JSON.parse(raw) : null;
        } catch (_) {
            return sendJson(res, 400, { ok: false, message: "请求数据格式无效" });
        }
        const out = handleBaziLiuyue(body);
        return sendJson(res, out.status, out.body);
    }

    if (pathname === "/api/judgment") {
        if (req.method !== "POST") return sendJson(res, 405, { ok: false, message: "仅支持 POST 请求" });
        let body;
        try {
            const raw = (await readBody(req)).toString("utf8");
            body = raw ? JSON.parse(raw) : null;
        } catch (_) {
            return sendJson(res, 400, { ok: false, message: "请求数据格式无效" });
        }
        const out = handleBaziJudgment(body);
        return sendJson(res, out.status, out.body);
    }

    if (pathname === "/api/bazi/synastry" && req.method === "POST") {
        let body;
        try {
            body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
        } catch (_) {
            return sendJson(res, 400, { ok: false, message: "请求数据格式无效" });
        }
        if (!body.chart?.bazi || !body.partnerChart?.bazi) {
            return sendJson(res, 422, { ok: false, message: "请提供完整的双人命盘数据" });
        }
        return sendJson(res, 200, {
            ok: true,
            data: computeBaziSynastry(body.chart, body.profile, body.partnerChart, body.partnerProfile)
        });
    }

    if (pathname === "/api/bazi/ai-report" && req.method === "POST") {
        let body;
        try {
            body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
        } catch (_) {
            return sendJson(res, 400, { ok: false, message: "请求数据格式无效" });
        }
        const auth = checkInteractiveAuth(req, reqUrl, body);
        if (!auth.allowed) {
            return sendJson(res, 401, { ok: false, error: auth.error, accessCodeRequired: true });
        }
        try {
            const report = await generateBaziAiReport({ aiBinding: null, ...body });
            return sendJson(res, 200, report);
        } catch (err) {
            return sendJson(res, 422, { ok: false, message: String(err?.message || err) });
        }
    }

    if (pathname === "/api/ai/chat" && req.method === "POST") {
        const body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
        const auth = checkInteractiveAuth(req, reqUrl, body);
        if (!auth.allowed) {
            return sendJson(res, 401, { ok: false, error: auth.error, accessCodeRequired: true });
        }
        const text = buildLocalIntelligentAiReply(body);
        return sendJson(res, 200, {
            ok: true,
            text,
            model: "local-office-engine-v1"
        });
    }

    if (pathname.startsWith("/api/media/") && (req.method === "GET" || req.method === "HEAD")) {
        const key = pathname.slice("/api/media/".length);
        const entry = memMedia.get(key);
        if (!entry) {
            res.writeHead(404);
            res.end("Not Found");
            return;
        }
        const { meta, buffer } = entry;
        const total = buffer.length;
        const rangeHeader = req.headers.range;
        if (req.method === "HEAD") {
            res.writeHead(200, {
                "Content-Type": meta.mime,
                "Content-Length": total,
                "Accept-Ranges": "bytes"
            });
            res.end();
            return;
        }
        if (rangeHeader && /^bytes=/i.test(rangeHeader)) {
            const [sStr, eStr] = rangeHeader.replace(/^bytes=/i, "").split("-");
            let start = sStr ? Number(sStr) : 0;
            let end = eStr ? Math.min(Number(eStr), total - 1) : total - 1;
            if (!sStr && eStr) {
                const suffix = Number(eStr);
                start = Math.max(0, total - suffix);
                end = total - 1;
            }
            if (start >= total || start > end) {
                res.writeHead(416, { "Content-Range": `bytes */${total}` });
                res.end();
                return;
            }
            const slice = buffer.subarray(start, end + 1);
            res.writeHead(206, {
                "Content-Type": meta.mime,
                "Content-Range": `bytes ${start}-${end}/${total}`,
                "Content-Length": slice.length,
                "Accept-Ranges": "bytes",
                "Cache-Control": "public, max-age=31536000, immutable"
            });
            res.end(slice);
            return;
        }
        res.writeHead(200, {
            "Content-Type": meta.mime,
            "Content-Length": total,
            "Accept-Ranges": "bytes"
        });
        res.end(buffer);
        return;
    }

    if (pathname === "/api/mailbox/media" && req.method === "POST") {
        const auth = checkInteractiveAuth(req, reqUrl);
        if (!auth.allowed) {
            return sendJson(res, 401, { ok: false, error: auth.error, accessCodeRequired: true });
        }
        const buf = await readBody(req);
        if (buf.length === 0) return sendJson(res, 400, { ok: false, error: "empty_file" });
        let rawName = String(req.headers["x-file-name"] || "upload.bin");
        try { rawName = decodeURIComponent(rawName); } catch (_) {}
        const mime = String(req.headers["content-type"] || "application/octet-stream").split(";")[0].trim();
        const { mediaId, key } = makeMediaKey(rawName);
        const media = {
            id: mediaId,
            key,
            url: `/api/media/${key}`,
            name: rawName,
            mime,
            kind: inferKind(mime, rawName),
            size: buf.length,
            width: Number(req.headers["x-media-width"] || 0),
            height: Number(req.headers["x-media-height"] || 0),
            duration: Number(req.headers["x-media-duration"] || 0)
        };
        memMedia.set(key, { meta: media, buffer: buf });
        return sendJson(res, 200, { ok: true, media });
    }

    if (pathname === "/api/mailbox/media/multipart" && (req.method === "POST" || req.method === "PUT")) {
        const action = (reqUrl.searchParams.get("action") || "").toLowerCase();
        if (req.method === "POST" && action === "create") {
            const body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
            const auth = checkInteractiveAuth(req, reqUrl, body);
            if (!auth.allowed) return sendJson(res, 401, { ok: false, error: auth.error, accessCodeRequired: true });
            const { mediaId, key } = makeMediaKey(body.fileName || "file.bin");
            const uploadId = `mp_${mediaId}`;
            memMultipart.set(uploadId, { mediaId, key, parts: new Map() });
            const chunkSize = Number(body.preferredChunkSize) || (8 * 1024 * 1024);
            return sendJson(res, 200, { ok: true, mediaId, key, uploadId, chunkSize });
        }
        if (req.method === "PUT" && action === "upload-part") {
            const auth = checkInteractiveAuth(req, reqUrl);
            if (!auth.allowed) return sendJson(res, 401, { ok: false, error: auth.error, accessCodeRequired: true });
            const uploadId = reqUrl.searchParams.get("uploadId") || "";
            const partNumber = Number(reqUrl.searchParams.get("partNumber") || 1);
            const rec = memMultipart.get(uploadId);
            if (!rec) return sendJson(res, 400, { ok: false, error: "invalid_upload_id" });
            const buf = await readBody(req);
            rec.parts.set(partNumber, buf);
            return sendJson(res, 200, { ok: true, part: { partNumber, etag: `etag_${partNumber}` } });
        }
        if (req.method === "POST" && action === "complete") {
            const body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
            const auth = checkInteractiveAuth(req, reqUrl, body);
            if (!auth.allowed) return sendJson(res, 401, { ok: false, error: auth.error, accessCodeRequired: true });
            const rec = memMultipart.get(body.uploadId);
            if (!rec) return sendJson(res, 400, { ok: false, error: "invalid_upload_id" });
            const ordered = Array.from(rec.parts.entries()).sort((a, b) => a[0] - b[0]).map((x) => x[1]);
            const fullBuf = Buffer.concat(ordered);
            memMultipart.delete(body.uploadId);
            const fileName = body.fileName || "file.bin";
            const mime = body.mime || "application/octet-stream";
            const media = {
                id: rec.mediaId,
                key: rec.key,
                url: `/api/media/${rec.key}`,
                name: fileName,
                mime,
                kind: inferKind(mime, fileName),
                size: fullBuf.length,
                width: Number(body.width || 0),
                height: Number(body.height || 0),
                duration: Number(body.duration || 0)
            };
            memMedia.set(rec.key, { meta: media, buffer: fullBuf });
            return sendJson(res, 200, { ok: true, media });
        }
        if (req.method === "POST" && action === "abort") {
            const body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
            memMultipart.delete(body.uploadId);
            return sendJson(res, 200, { ok: true });
        }
    }

    if (pathname === "/api/mailbox/verify-code" && req.method === "POST") {
        const body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
        const valid = !memAccessCode || String(body.accessCode || "").trim() === memAccessCode;
        return sendJson(res, 200, { ok: true, valid, accessCodeRequired: Boolean(memAccessCode) });
    }

    if (pathname === "/api/mailbox/passcode") {
        if (req.method === "GET") {
            return sendJson(res, 200, {
                ok: true,
                accessCodeRequired: Boolean(memAccessCode),
                source: memAccessCode ? "cloud_do" : "none"
            });
        }
        if (req.method === "POST") {
            const body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
            if (body.action === "clear") memAccessCode = "";
            else memAccessCode = String(body.code || "").trim();
            return sendJson(res, 200, { ok: true, accessCodeRequired: Boolean(memAccessCode) });
        }
    }

    if (pathname === "/api/mailbox" && req.method === "GET") {
        if (reqUrl.searchParams.get("summary") === "1") {
            const pendingUndispatchedCount = memMessages.filter((m) => (!m.status || m.status === "pending") && !m.dispatched).length;
            return sendJson(res, 200, {
                ok: true,
                summary: true,
                pendingUndispatchedCount,
                replyTimestamps: memReplies.slice(-50).map((r) => Number(r.createdAt) || 0),
                presence: getPresenceSummary(),
                guard: memGuard,
                accessCodeRequired: Boolean(memAccessCode),
                dispatchRequestedAt: memDispatchRequestedAt,
                serverTime: Date.now()
            });
        }
        return sendJson(res, 200, {
            ok: true,
            messages: memMessages,
            replies: memReplies,
            presence: getPresenceSummary(),
            guard: memGuard,
            accessCodeRequired: Boolean(memAccessCode),
            dispatchRequestedAt: memDispatchRequestedAt,
            serverTime: Date.now()
        });
    }

    if (pathname === "/api/mailbox/guard") {
        if (req.method === "GET") {
            const pending = memMessages.filter((m) => m.status === "pending");
            return sendJson(res, 200, {
                ok: true,
                guard: memGuard,
                presence: getPresenceSummary(),
                pendingCount: pending.length,
                pendingMessages: pending,
                serverTime: Date.now()
            });
        }
        if (req.method === "POST") {
            const body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
            const auth = checkInteractiveAuth(req, reqUrl, body);
            if (!auth.allowed) return sendJson(res, 401, { ok: false, error: auth.error, accessCodeRequired: true });
            memGuard = { enabled: Boolean(body.enabled), updatedAt: Date.now(), updatedBy: body.updatedBy || "web" };
            return sendJson(res, 200, { ok: true, guard: memGuard, presence: getPresenceSummary(), serverTime: Date.now() });
        }
    }

    if (pathname === "/api/mailbox/presence" && req.method === "POST") {
        const body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
        memPresence.set(body.sessionId || "default", {
            state: body.active === false ? "away" : "active",
            appId: body.appId || "",
            viewName: body.view || "workspace",
            uploading: Boolean(body.uploading),
            lastSeen: Date.now()
        });
        return sendJson(res, 200, { ok: true, presence: getPresenceSummary(), serverTime: Date.now() });
    }

    if (pathname === "/api/mailbox/message" && req.method === "POST") {
        const body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
        const auth = checkInteractiveAuth(req, reqUrl, body);
        if (!auth.allowed) return sendJson(res, 401, { ok: false, error: auth.error, accessCodeRequired: true });
        const attachments = Array.isArray(body.attachments) ? body.attachments : [];
        const text = String(body.text || "").trim() || (attachments.length > 0 ? `[上传了 ${attachments.length} 个文件]` : "");
        if (!text) return sendJson(res, 400, { ok: false, error: "empty_message" });
        const now = Date.now();
        const msg = {
            id: `msg_${now}_${Math.random().toString(36).slice(2, 6)}`,
            authorName: body.authorName || "协作者",
            appId: body.appId || "",
            appTitle: body.appTitle || "",
            viewMode: body.viewMode || "workspace",
            target: body.target || {},
            text,
            attachments,
            aiAckText: `已记录你的办公需求${attachments.length ? `（含 ${attachments.length} 个文件附件）` : ""}。可继续补充材料或点击「提交执行」唤醒工程师处理。`,
            status: "pending",
            dispatched: Boolean(body.dispatchNow),
            createdAt: now,
            createdStr: new Date(now).toISOString().slice(5, 16).replace("T", " ")
        };
        memMessages.push(msg);
        memGuard = { enabled: true, updatedAt: now, updatedBy: "message_auto" };
        return sendJson(res, 200, {
            ok: true,
            message: msg,
            aiAckText: msg.aiAckText,
            guard: memGuard,
            messages: memMessages,
            replies: memReplies,
            serverTime: now
        });
    }

    if (pathname === "/api/mailbox/dispatch" && req.method === "POST") {
        const body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
        const auth = checkInteractiveAuth(req, reqUrl, body);
        if (!auth.allowed) return sendJson(res, 401, { ok: false, error: auth.error, accessCodeRequired: true });
        const now = Date.now();
        for (const m of memMessages) {
            if (m.status === "pending") m.dispatched = true;
        }
        memDispatchRequestedAt = now;
        memGuard = { enabled: true, updatedAt: now, updatedBy: "dispatch_auto" };
        return sendJson(res, 200, {
            ok: true,
            dispatchRequestedAt: now,
            guard: memGuard,
            messages: memMessages,
            replies: memReplies,
            serverTime: now
        });
    }

    if (pathname === "/api/mailbox/reply" && req.method === "POST") {
        const body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
        const now = Date.now();
        const reply = {
            id: `reply_${now}`,
            replyToId: body.replyToId || "",
            senderName: body.senderName || "P Studio AI",
            badgeTitle: body.badgeTitle || "已交付上线",
            text: String(body.text || "").trim(),
            appId: body.appId || "",
            appUrl: body.appUrl || (body.appId ? `/apps/${body.appId}/` : ""),
            attachments: Array.isArray(body.attachments) ? body.attachments : [],
            createdAt: now,
            createdStr: new Date(now).toISOString().slice(5, 16).replace("T", " ")
        };
        memReplies.push(reply);
        const ids = String(body.replyToId || "").split(",").map((s) => s.trim()).filter(Boolean);
        for (const m of memMessages) {
            if (body.fulfillAllPending && m.status === "pending") m.status = "fulfilled";
            else if (ids.includes(m.id)) m.status = "fulfilled";
        }
        return sendJson(res, 200, { ok: true, messages: memMessages, replies: memReplies, serverTime: now });
    }

    if (pathname === "/api/mailbox/status" && req.method === "POST") {
        const body = JSON.parse((await readBody(req)).toString("utf8") || "{}");
        const ids = Array.isArray(body.ids) ? body.ids : [];
        for (const m of memMessages) {
            if (ids.includes(m.id) && body.status) m.status = body.status;
        }
        return sendJson(res, 200, { ok: true, messages: memMessages, replies: memReplies, serverTime: Date.now() });
    }

    const cleanPath = pathname.replace(/\/+$/, "") || "/";
    let relPath = pathname === "/" ? "/index.html" : pathname;
    if (cleanPath === "/view" || cleanPath === "/works" || cleanPath === "/showcase") {
        relPath = "/view.html";
    } else if (cleanPath === "/studio") {
        relPath = "/studio.html";
    } else if (/^\/s\/[a-z0-9-]+$/i.test(cleanPath)) {
        relPath = `/apps/${cleanPath.slice(3)}/index.html`;
    } else if (relPath.endsWith("/")) {
        relPath += "index.html";
    }
    const fullPath = path.resolve(ROOT, "." + relPath);
    if (!fullPath.startsWith(ROOT)) {
        res.writeHead(403);
        res.end("Forbidden");
        return;
    }
    if (!fs.existsSync(fullPath) || fs.statSync(fullPath).isDirectory()) {
        res.writeHead(404);
        res.end("Not Found");
        return;
    }
    const ext = path.extname(fullPath).toLowerCase();
    const ctype = MIME[ext] || "application/octet-stream";
    res.writeHead(200, {
        "Content-Type": ctype,
        "Cache-Control": ext === ".json" ? "no-store, no-cache, must-revalidate" : "no-cache"
    });
    fs.createReadStream(fullPath).pipe(res);
});

server.listen(PORT, HOST, () => {
    console.log(`🚀 P Studio 本地开发服务器已启动: http://${HOST}:${PORT}`);
});
