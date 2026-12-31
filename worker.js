/**
 * worker.js - P Studio Cloudflare Worker 服务端
 *
 * 核心职责：
 * 1. 日常办公实时云端 AI 推理接口 (/api/ai/chat)：
 *    基于 Cloudflare Workers AI 驱动「文档解读提炼」「Excel/CSV 数据透视总结」「周报/工作总结撰写」三大办公套件及后续扩展应用；
 *    支持结构化 System Prompt、多模型高可用自动降级与双层口令权限校验。
 * 2. 办公文档与多媒体上传及流式分发 (/api/mailbox/media, /api/mailbox/media/multipart, /api/media/*)：
 *    完整支持 Word (.docx/.doc)、Excel (.xlsx/.xls/.csv/.tsv)、PPT (.pptx)、PDF、Markdown/TXT、高清截图与长视频；
 *    优先存入 Cloudflare R2 (MEDIA_BUCKET)，未绑定 R2 时自动回退至 SQLite DO 分块存储；支持 HTTP 206 Range 流式读取。
 * 3. 实时多模态 AI 协作信箱 (/api/mailbox*)：
 *    SQLite Durable Object (StudioMailboxDO) 持久化办公需求、文档/表格/截图/视频附件、交付回信、在线状态与值守开关；
 *    提供 WebSocket (/api/mailbox/ws) 毫秒级唤醒本地零 Token 哨兵，自动将原文档/表格/图片/视频拉取至本地 .mailbox-cache/ 供 Antigravity 深度处理或定制开发。
 * 4. 语音转文字 (/api/mailbox/transcribe) 与双层权限控制：
 *    浏览工作台及本地文档解析免密公开可用；调用云端 AI、上传办公文件、发协作消息支持动态口令校验 (STUDIO_ACCESS_CODE 或云端动态口令)。
 */
import { DurableObject } from "cloudflare:workers";
import {
    handleBaziPaipan,
    handleBaziLiuyue,
    handleBaziJudgment,
    computeBaziSynastry,
    generateBaziAiReport
} from "./src/bazi-ai.mjs";

const MAX_JSON_BODY_BYTES = 2_097_152; // 2 MB JSON metadata, Bazi chart replay & document context limit
const MAX_DIRECT_MEDIA_BYTES = 95 * 1024 * 1024; // 95 MB single request limit
const MULTIPART_CHUNK_BYTES = 8 * 1024 * 1024; // 8 MB per part (>= R2 5MB minimum)
const DO_FALLBACK_SLICE_BYTES = 512 * 1024; // 512 KB per SQLite chunk in fallback mode
const EDGE_RATE_LIMITS = new Map();

const AI_MODEL_CHAIN = [
    "@cf/qwen/qwen3-30b-a3b-fp8",
    "@cf/google/gemma-3-12b-it",
    "@cf/meta/llama-3.3-70b-instruct-fp8-fast",
    "@cf/meta/llama-3.1-8b-instruct"
];

const SAFE_INLINE_MIMES = new Set([
    "image/png",
    "image/jpeg",
    "image/webp",
    "image/gif",
    "image/avif",
    "video/mp4",
    "video/webm",
    "video/quicktime",
    "video/ogg",
    "audio/mpeg",
    "audio/mp4",
    "audio/wav",
    "audio/webm",
    "audio/ogg",
    "application/pdf",
    "text/plain",
    "text/markdown",
    "text/csv"
]);

const EXT_BY_MIME = {
    "image/png": "png",
    "image/jpeg": "jpg",
    "image/webp": "webp",
    "image/gif": "gif",
    "image/avif": "avif",
    "image/svg+xml": "svg",
    "video/mp4": "mp4",
    "video/quicktime": "mov",
    "video/webm": "webm",
    "video/ogg": "ogv",
    "audio/mpeg": "mp3",
    "audio/mp4": "m4a",
    "audio/wav": "wav",
    "audio/webm": "weba",
    "audio/ogg": "ogg",
    "application/pdf": "pdf",
    "application/zip": "zip",
    "application/json": "json",
    "text/plain": "txt",
    "text/csv": "csv",
    "text/tab-separated-values": "tsv",
    "text/markdown": "md",
    "application/rtf": "rtf",
    "application/msword": "doc",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "docx",
    "application/vnd.ms-excel": "xls",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "xlsx",
    "application/vnd.ms-powerpoint": "ppt",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": "pptx"
};

function isAllowedBrowserOrigin(request, url) {
    const origin = request.headers.get("Origin");
    if (!origin) return true;
    if (origin === url.origin) return true;
    return /^https?:\/\/(localhost|127\.0\.0\.1)(:\d+)?$/i.test(origin);
}

function getCorsHeaders(request, url) {
    const origin = request.headers.get("Origin");
    const headers = {
        "Access-Control-Allow-Methods": "GET, HEAD, POST, PUT, OPTIONS",
        "Access-Control-Allow-Headers": "Content-Type, Authorization, X-Admin-Token, X-Access-Code, X-File-Name, X-Media-Width, X-Media-Height, X-Media-Duration, Range",
        "Access-Control-Expose-Headers": "Content-Length, Content-Range, Accept-Ranges",
        "Vary": "Origin"
    };
    if (origin && isAllowedBrowserOrigin(request, url)) {
        headers["Access-Control-Allow-Origin"] = origin;
    }
    return headers;
}

function jsonResponse(data, status = 200, corsHeaders = {}) {
    return new Response(JSON.stringify(data), {
        status,
        headers: {
            "Content-Type": "application/json; charset=utf-8",
            "Cache-Control": "no-store, no-cache, must-revalidate",
            ...corsHeaders
        }
    });
}

function cleanStr(val, maxLen = 600) {
    if (val === undefined || val === null) return "";
    return String(val).trim().slice(0, maxLen);
}

function getClientIp(request) {
    const cfIp = request.headers.get("CF-Connecting-IP");
    if (cfIp) return cfIp.trim().slice(0, 64);
    const xff = request.headers.get("X-Forwarded-For");
    if (xff) return xff.split(",")[0].trim().slice(0, 64);
    return "local";
}

function checkRateLimit(map, key, limit, windowMs = 60_000) {
    const now = Date.now();
    if (map.size > 500) {
        for (const [k, rec] of map.entries()) {
            if (now >= rec.resetAt) map.delete(k);
        }
    }
    const existing = map.get(key);
    if (!existing || now >= existing.resetAt) {
        map.set(key, { count: 1, resetAt: now + windowMs });
        return true;
    }
    if (existing.count >= limit) {
        return false;
    }
    existing.count += 1;
    return true;
}

function safeTokenEqual(a, b) {
    const sa = String(a || "");
    const sb = String(b || "");
    const len = Math.max(sa.length, sb.length);
    let diff = sa.length ^ sb.length;
    for (let i = 0; i < len; i++) {
        diff |= (sa.charCodeAt(i) || 0) ^ (sb.charCodeAt(i) || 0);
    }
    return diff === 0;
}

function extractAdminToken(request, url) {
    const authHeader = request.headers.get("Authorization") || "";
    if (/^Bearer\s+/i.test(authHeader)) {
        return authHeader.replace(/^Bearer\s+/i, "").trim();
    }
    const xToken = request.headers.get("X-Admin-Token");
    if (xToken) return xToken.trim();
    return url.searchParams.get("token") || "";
}

function extractAccessCode(request, url, body = null) {
    const headerCode = request.headers.get("X-Access-Code");
    if (headerCode) return headerCode.trim();
    if (body && typeof body.accessCode === "string" && body.accessCode.trim()) {
        return body.accessCode.trim();
    }
    return (url.searchParams.get("code") || "").trim();
}

function hasValidAdminToken(request, url, env) {
    const secret = cleanStr(env?.STUDIO_ADMIN_TOKEN, 128);
    if (!secret) {
        return { configured: false, authorized: true };
    }
    const provided = extractAdminToken(request, url);
    if (!provided) {
        return { configured: true, authorized: false };
    }
    return { configured: true, authorized: safeTokenEqual(provided, secret) };
}

async function readJsonBounded(request, maxBytes = MAX_JSON_BODY_BYTES, strict = false) {
    const cl = Number(request.headers.get("Content-Length") || 0);
    if (Number.isFinite(cl) && cl > maxBytes) {
        return { ok: false, status: 413, error: "payload_too_large" };
    }
    const rawText = await request.text().catch(() => "");
    const byteLen = new TextEncoder().encode(rawText).byteLength;
    if (byteLen > maxBytes) {
        return { ok: false, status: 413, error: "payload_too_large" };
    }
    let body = {};
    try {
        body = rawText ? JSON.parse(rawText) : (strict ? null : {});
    } catch (_) {
        if (strict) return { ok: false, status: 400, error: "invalid_json" };
        body = {};
    }
    return { ok: true, body };
}

function normalizeMime(rawMime, fileName = "") {
    const base = cleanStr(rawMime, 140).split(";")[0].trim().toLowerCase();
    const ext = (String(fileName).split(".").pop() || "").toLowerCase();
    const map = {
        png: "image/png",
        jpg: "image/jpeg",
        jpeg: "image/jpeg",
        webp: "image/webp",
        gif: "image/gif",
        avif: "image/avif",
        svg: "image/svg+xml",
        mp4: "video/mp4",
        mov: "video/quicktime",
        webm: "video/webm",
        ogv: "video/ogg",
        mp3: "audio/mpeg",
        m4a: "audio/mp4",
        wav: "audio/wav",
        ogg: "audio/ogg",
        pdf: "application/pdf",
        zip: "application/zip",
        json: "application/json",
        csv: "text/csv",
        tsv: "text/tab-separated-values",
        md: "text/markdown",
        txt: "text/plain",
        rtf: "application/rtf",
        doc: "application/msword",
        docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        xls: "application/vnd.ms-excel",
        xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ppt: "application/vnd.ms-powerpoint",
        pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    };
    if (base && base !== "application/octet-stream") return base;
    return map[ext] || base || "application/octet-stream";
}

function inferMediaKind(mime, fileName = "") {
    const m = String(mime || "").toLowerCase();
    const ext = (String(fileName).split(".").pop() || "").toLowerCase();
    if (m.startsWith("image/")) return "image";
    if (m.startsWith("video/")) return "video";
    if (m.startsWith("audio/")) return "audio";
    if (["xlsx", "xls", "csv", "tsv"].includes(ext) || m.includes("spreadsheet") || m.includes("excel") || m === "text/csv") {
        return "spreadsheet";
    }
    if (["docx", "doc", "pdf", "pptx", "ppt", "md", "txt", "rtf"].includes(ext) || m === "application/pdf" || m.includes("wordprocessingml") || m.includes("presentationml")) {
        return "document";
    }
    return "file";
}

function sanitizeFileName(rawName, mime) {
    let decoded = cleanStr(rawName, 180);
    try {
        decoded = decodeURIComponent(decoded);
    } catch (_) {}
    decoded = decoded.replace(/[/\\?%*:|"<>]/g, "_").trim();
    const fallbackExt = EXT_BY_MIME[mime] || "bin";
    if (!decoded) return `upload.${fallbackExt}`;
    if (!decoded.includes(".")) return `${decoded}.${fallbackExt}`;
    return decoded.slice(0, 140);
}

function generateMediaKey(fileName, mime) {
    const now = new Date();
    const ymd = now.toISOString().slice(0, 10).replace(/-/g, "");
    const rand = Math.random().toString(36).slice(2, 9);
    const mediaId = `med_${Date.now()}_${rand}`;
    const rawExt = (String(fileName).split(".").pop() || "").toLowerCase().replace(/[^a-z0-9]/g, "");
    const ext = (rawExt && rawExt.length <= 8) ? rawExt : (EXT_BY_MIME[mime] || "bin");
    return {
        mediaId,
        key: `${ymd}/${mediaId}.${ext}`
    };
}

function isValidMediaKey(key) {
    return /^[0-9]{8}\/med_[0-9]+_[a-z0-9]+\.[a-z0-9]{1,8}$/.test(String(key || ""));
}

function parseHttpRange(rangeHeader, totalSize) {
    if (!rangeHeader || !/^bytes=/i.test(rangeHeader)) return null;
    const spec = rangeHeader.replace(/^bytes=/i, "").split(",")[0].trim();
    const match = /^(\d*)-(\d*)$/.exec(spec);
    if (!match) return null;
    const [, startStr, endStr] = match;
    if (!startStr && !endStr) return null;

    if (!startStr && endStr) {
        const suffixLen = Number(endStr);
        if (!Number.isFinite(suffixLen) || suffixLen <= 0) return null;
        if (typeof totalSize === "number") {
            const len = Math.min(suffixLen, totalSize);
            const start = Math.max(0, totalSize - len);
            return { start, end: totalSize - 1, length: len, r2Range: { suffix: suffixLen } };
        }
        return { suffix: suffixLen, r2Range: { suffix: suffixLen } };
    }

    const start = Number(startStr);
    if (!Number.isFinite(start) || start < 0) return null;

    if (endStr) {
        const end = Number(endStr);
        if (!Number.isFinite(end) || end < start) return null;
        if (typeof totalSize === "number") {
            if (start >= totalSize) return { unsatisfiable: true, totalSize };
            const clampedEnd = Math.min(end, totalSize - 1);
            return {
                start,
                end: clampedEnd,
                length: clampedEnd - start + 1,
                r2Range: { offset: start, length: clampedEnd - start + 1 }
            };
        }
        return {
            start,
            end,
            length: end - start + 1,
            r2Range: { offset: start, length: end - start + 1 }
        };
    }

    if (typeof totalSize === "number") {
        if (start >= totalSize) return { unsatisfiable: true, totalSize };
        return {
            start,
            end: totalSize - 1,
            length: totalSize - start,
            r2Range: { offset: start }
        };
    }
    return { start, end: null, r2Range: { offset: start } };
}

function buildMediaHeaders(meta, cors = {}, isPartial = false, rangeInfo = null) {
    const mime = normalizeMime(meta.mime, meta.name || meta.key);
    const isInline = SAFE_INLINE_MIMES.has(mime);
    const safeName = encodeURIComponent(meta.name || "media");
    const headers = {
        "Content-Type": mime.startsWith("text/") ? `${mime}; charset=utf-8` : mime,
        "Accept-Ranges": "bytes",
        "X-Content-Type-Options": "nosniff",
        "Cache-Control": "public, max-age=31536000, immutable",
        "Content-Disposition": isInline
            ? `inline; filename*=UTF-8''${safeName}`
            : `attachment; filename*=UTF-8''${safeName}`,
        ...cors
    };
    if (!isInline) {
        headers["Content-Security-Policy"] = "sandbox";
    }
    if (meta.etag) {
        headers["ETag"] = meta.etag;
    }
    if (isPartial && rangeInfo) {
        headers["Content-Range"] = `bytes ${rangeInfo.start}-${rangeInfo.end}/${rangeInfo.total}`;
        headers["Content-Length"] = String(rangeInfo.length);
    } else if (typeof meta.size === "number" && meta.size >= 0) {
        headers["Content-Length"] = String(meta.size);
    }
    return headers;
}

function base64ToUint8Array(b64) {
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) {
        bytes[i] = bin.charCodeAt(i);
    }
    return bytes;
}

function uint8ToBase64(u8) {
    let binary = "";
    const chunkSize = 0x8000;
    for (let i = 0; i < u8.length; i += chunkSize) {
        binary += String.fromCharCode.apply(null, u8.subarray(i, i + chunkSize));
    }
    return btoa(binary);
}

function cleanWhisperTranscript(raw) {
    if (!raw) return "";
    let s = String(raw).trim();
    if (!s) return "";
    if (/^(字幕|谢谢观看|感谢观看|请不吝点赞|订阅|简体中文普通话|Amara\.org|Subtitles by|Thank you for watching)/i.test(s) && s.length < 24) {
        return "";
    }
    return s.slice(0, 1200);
}

async function transcribeAudioFast(aiBinding, { rawBytes = null, audioBase64 = "", contentType = "audio/webm" } = {}) {
    if (!aiBinding || typeof aiBinding.run !== "function") {
        throw new Error("ai_binding_unavailable");
    }

    let bytes = rawBytes;
    let cleanB64 = String(audioBase64 || "").replace(/^data:audio\/[^;]+;base64,/i, "").trim();

    if (bytes && bytes.byteLength > 0) {
        if (bytes.byteLength > 6_000_000) throw new Error("audio_too_large");
        cleanB64 = uint8ToBase64(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
    } else if (cleanB64) {
        if (cleanB64.length > 8_000_000) throw new Error("audio_too_large");
        bytes = base64ToUint8Array(cleanB64);
    }

    if (!cleanB64 || cleanB64.length < 64) {
        return { text: "", model: "empty" };
    }

    try {
        const res = await aiBinding.run("@cf/openai/whisper-large-v3-turbo", {
            audio: cleanB64,
            language: "zh",
            task: "transcribe",
            beam_size: 5,
            condition_on_previous_text: false,
            vad_filter: false,
            initial_prompt: "简体中文日常办公、文档总结、数据分析、周报汇报与需求沟通。"
        });
        const txt = cleanWhisperTranscript(res?.text ?? res?.result?.text ?? "");
        if (txt) {
            return { text: txt, model: "@cf/openai/whisper-large-v3-turbo" };
        }
    } catch (_) {}

    if (bytes && bytes.byteLength > 64) {
        try {
            const dgRes = await aiBinding.run("@cf/deepgram/nova-3", {
                audio: {
                    body: bytes,
                    contentType: contentType || "audio/webm"
                },
                language: "zh-CN",
                smart_format: true
            });
            const dgTxt = cleanWhisperTranscript(
                dgRes?.text ??
                dgRes?.results?.channels?.[0]?.alternatives?.[0]?.transcript ??
                ""
            );
            if (dgTxt) {
                return { text: dgTxt, model: "@cf/deepgram/nova-3" };
            }
        } catch (_) {}
    }

    const arrBytes = bytes instanceof Uint8Array ? bytes : base64ToUint8Array(cleanB64);
    const res2 = await aiBinding.run("@cf/openai/whisper", {
        audio: Array.from(arrBytes)
    });
    const txt2 = cleanWhisperTranscript(res2?.text ?? res2?.result?.text ?? "");
    return { text: txt2, model: "@cf/openai/whisper" };
}

function extractModelContent(res) {
    if (!res) return "";
    if (typeof res === "string") return res;
    if (typeof res.response === "string" && res.response.trim()) return res.response;
    if (Array.isArray(res.choices) && res.choices[0]?.message?.content) {
        const c = res.choices[0].message.content;
        if (typeof c === "string") return c;
        if (Array.isArray(c)) return c.map((part) => part?.text || "").join("");
    }
    if (res.result && typeof res.result.response === "string") return res.result.response;
    return "";
}

function stripThinkingTags(raw) {
    if (!raw) return "";
    return String(raw)
        .replace(/<think>[\s\S]*?<\/think>/gi, "")
        .replace(/<\/?think>/gi, "")
        .trim();
}

function sanitizeAiAckText(raw) {
    let s = stripThinkingTags(raw)
        .replace(/[*#`~_>]/g, "")
        .replace(/\n{2,}/g, " ")
        .replace(/\s+/g, " ")
        .trim();
    if ((s.startsWith("“") && s.endsWith("”")) || (s.startsWith('"') && s.endsWith('"'))) {
        s = s.slice(1, -1).trim();
    }
    return s.slice(0, 240);
}

/**
 * Office AI Real-Time Processing Endpoint Helper (/api/ai/chat)
 */
async function runOfficeAiCompletion(aiBinding, { task = "general", system = "", prompt = "", context = "", messages: customMessages = null, maxTokens = 1600, temperature = 0.35 } = {}) {
    if (!aiBinding || typeof aiBinding.run !== "function") {
        throw new Error("ai_binding_unavailable");
    }

    const defaultSystemByTask = {
        "doc-summary": "你是资深商业与办公文档分析专家。请基于用户提供的文档内容，严格依据原文事实进行提炼总结，使用清晰的 Markdown 层级结构（标题、要点列表、必要时的表格），不编造原文没有的数据，表达干练精准。",
        "data-insight": "你是首席数据分析师与业务运营顾问。请基于用户提供的数据表统计画像与分组汇总数据，输出专业、量化、结论先行的 Markdown 数据洞察报告（包含：核心结论、关键指标亮点、异常或短板提醒、可执行业务建议）。严禁捏造未提供的数字。",
        "report-writer": "你是资深职场汇报与公文写作专家。请根据用户提供的碎片工作记录、项目素材与汇报要求，撰写结构清晰、重点突出、量化导向、可直接用于正式汇报或发送的 Markdown 工作总结/周报。",
        "ppt-outline": "你是首席高管述职 PPT 演示架构师。请将用户提供的工作记录或文档转化为结构精炼的 JSON 演示文稿结构（仅输出合法的 JSON 对象，不要附加多余解释），格式严格为：{\"title\":\"总标题\",\"subtitle\":\"副标题\",\"slides\":[{\"kind\":\"cover\",\"tag\":\"EXECUTIVE REPORT\",\"title\":\"封面大标题\",\"subtitle\":\"部门与周期\",\"bullets\":[],\"kpis\":[],\"notes\":\"开场演讲词\"},{\"kind\":\"content\",\"tag\":\"PART 01\",\"title\":\"单页核心观点标题\",\"subtitle\":\"章节副标题\",\"kpis\":[{\"value\":\"95.6万元\",\"label\":\"累计回款\"}],\"bullets\":[\"精炼要点1（不超过28字）\",\"精炼要点2\",\"精炼要点3\"],\"notes\":\"本页口播提词\"},{\"kind\":\"closing\",\"tag\":\"THANK YOU\",\"title\":\"感谢聆听 · 敬请指导\",\"subtitle\":\"\",\"bullets\":[\"欢迎交流与指正\"],\"kpis\":[],\"notes\":\"结束语\"}]}。严禁编造原文未提供的数字。",
        "general": "你是 P Studio 的专业日常办公 AI 助手，擅长处理办公文档、总结业务数据与撰写高质量工作汇报。回复清晰、准确、干练。"
    };

    const sysPrompt = cleanStr(system, 4000) || defaultSystemByTask[task] || defaultSystemByTask.general;
    const finalMessages = [{ role: "system", content: sysPrompt }];

    if (Array.isArray(customMessages) && customMessages.length > 0) {
        for (const m of customMessages.slice(-10)) {
            const role = m?.role === "assistant" ? "assistant" : "user";
            const content = cleanStr(m?.content, 48_000);
            if (content) finalMessages.push({ role, content });
        }
    } else {
        const ctxStr = cleanStr(context, 48_000);
        const pStr = cleanStr(prompt, 12_000);
        const combined = ctxStr
            ? `${pStr || "请根据以下材料进行分析总结："}\n\n---\n【材料内容】\n${ctxStr}`
            : pStr;
        if (!combined) {
            throw new Error("empty_prompt");
        }
        finalMessages.push({ role: "user", content: combined });
    }

    const boundedTokens = Math.min(2800, Math.max(200, Math.floor(Number(maxTokens) || 1600)));
    const temp = Math.min(1.0, Math.max(0.05, Number(temperature) || 0.35));
    const errors = [];

    for (const modelId of AI_MODEL_CHAIN) {
        try {
            const payload = {
                messages: finalMessages,
                max_tokens: boundedTokens,
                temperature: temp
            };
            if (modelId.includes("qwen3")) {
                payload.chat_template_kwargs = { enable_thinking: false };
            }
            const rawRes = await aiBinding.run(modelId, payload);
            const content = stripThinkingTags(extractModelContent(rawRes));
            if (content && content.length >= 4) {
                return { text: content, model: modelId };
            }
        } catch (err) {
            errors.push(`${modelId}: ${err?.message || err}`);
        }
    }

    throw new Error(`ai_completion_failed (${errors.join("; ")})`);
}

async function generateStudioAckReply(aiBinding, { appTitle, text, attachments = [], recentTurns = [] }) {
    if (!aiBinding || typeof aiBinding.run !== "function") {
        return null;
    }

    const scopeLine = appTitle
        ? `当前关联办公工具：【${appTitle}】。`
        : "当前处于【P Studio 办公工作台全局】（可能是深度处理复杂文档/数据，或定制新的办公工具）。";

    const mediaSummary = attachments.length > 0
        ? `本次消息附带了 ${attachments.length} 个文件（${attachments.map((a) => `${a.kind}:${a.name}`).join(", ")}）。`
        : "本次消息无文件附件。";

    const systemPrompt = [
        "你是 P Studio 的全栈办公效能工程师助理（负责在云端先行接收并确认用户的办公文档深度处理、复杂数据定制分析或新工具开发需求，随后主工程师 Antigravity 会下载原文件并完成深度交付或上线新功能）。",
        scopeLine,
        mediaSummary,
        "回复准则：",
        "1. 采用成熟、干练、专业的办公技术合伙人语气，简洁自然。",
        "2. 简短确认你已理解的需求要点及收到的文档/表格/截图附件；如缺少关键口径可顺带提 1 个简短问题，否则提示可继续补充文件或点击「提交执行」立即唤醒主工程师处理。",
        "3. 字数控制在 30～100 字，纯文本无 Markdown 符号，不输出思考过程。"
    ].join("\n");

    const messages = [{ role: "system", content: systemPrompt }];
    for (const turn of recentTurns.slice(-4)) {
        if (turn.text) {
            messages.push({ role: "user", content: turn.text });
        }
        if (turn.aiAckText) {
            messages.push({ role: "assistant", content: turn.aiAckText });
        }
    }
    messages.push({
        role: "user",
        content: text || `[已上传文件：${attachments.map((a) => a.name).join(", ")}]`
    });

    for (const modelId of AI_MODEL_CHAIN) {
        try {
            const payload = {
                messages,
                max_tokens: 220,
                temperature: 0.5
            };
            if (modelId.includes("qwen3")) {
                payload.chat_template_kwargs = { enable_thinking: false };
            }
            const rawRes = await aiBinding.run(modelId, payload);
            const cleaned = sanitizeAiAckText(extractModelContent(rawRes));
            if (cleaned && cleaned.length >= 4) {
                return { text: cleaned, model: modelId };
            }
        } catch (_) {}
    }
    return null;
}

function sanitizeAttachmentsInput(rawList) {
    if (!Array.isArray(rawList)) return [];
    const out = [];
    for (const item of rawList.slice(0, 20)) {
        if (!item || typeof item !== "object") continue;
        const key = cleanStr(item.key, 180);
        const url = cleanStr(item.url, 260) || (key ? `/api/media/${key}` : "");
        if (!url) continue;
        const rawName = item.name || key.split("/").pop() || "file";
        const mime = normalizeMime(item.mime, rawName);
        const safeName = sanitizeFileName(rawName, mime);
        out.push({
            id: cleanStr(item.id, 80) || `att_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
            key,
            url,
            name: safeName,
            mime,
            kind: cleanStr(item.kind, 20) || inferMediaKind(mime, safeName),
            size: Math.max(0, Math.floor(Number(item.size) || 0)),
            width: Math.max(0, Math.floor(Number(item.width) || 0)),
            height: Math.max(0, Math.floor(Number(item.height) || 0)),
            duration: Math.max(0, Math.round((Number(item.duration) || 0) * 10) / 10)
        });
    }
    return out;
}

function buildFallbackAttachmentSummary(attachments) {
    const counts = { document: 0, spreadsheet: 0, image: 0, video: 0, audio: 0, file: 0 };
    for (const a of attachments) {
        counts[a.kind in counts ? a.kind : "file"] += 1;
    }
    const parts = [];
    if (counts.document > 0) parts.push(`${counts.document} 份文档`);
    if (counts.spreadsheet > 0) parts.push(`${counts.spreadsheet} 张数据表`);
    if (counts.image > 0) parts.push(`${counts.image} 张图片`);
    if (counts.video > 0) parts.push(`${counts.video} 段视频`);
    if (counts.audio > 0) parts.push(`${counts.audio} 段音频`);
    if (counts.file > 0) parts.push(`${counts.file} 个文件`);
    return parts.length > 0 ? `[上传了 ${parts.join("、")}]` : "[上传了附件]";
}

function getMailboxStub(env) {
    if (!env || !env.STUDIO_MAILBOX) return null;
    const id = env.STUDIO_MAILBOX.idFromName("p-studio-room-v1");
    return env.STUDIO_MAILBOX.get(id);
}

async function checkInteractiveAccess(request, url, env, body = null) {
    const adminAuth = hasValidAdminToken(request, url, env);
    if (adminAuth.configured && adminAuth.authorized && Boolean(extractAdminToken(request, url))) {
        return { allowed: true, via: "admin" };
    }
    const code = extractAccessCode(request, url, body);
    const stub = getMailboxStub(env);
    if (!stub) {
        const envCode = cleanStr(env?.STUDIO_ACCESS_CODE, 128);
        if (!envCode) return { allowed: true, accessCodeRequired: false };
        if (!code) return { allowed: false, status: 401, error: "access_code_required", accessCodeRequired: true };
        return safeTokenEqual(code, envCode)
            ? { allowed: true, accessCodeRequired: true }
            : { allowed: false, status: 401, error: "invalid_access_code", accessCodeRequired: true };
    }
    const checkResp = await stub.fetch("https://do.internal/internal/check-access", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ accessCode: code })
    });
    const data = await checkResp.json().catch(() => ({ allowed: false, error: "access_check_failed" }));
    return data;
}

export class StudioMailboxDO extends DurableObject {
    constructor(ctx, env) {
        super(ctx, env);
        this.env = env;
        this.rateLimits = new Map();
        ctx.blockConcurrencyWhile(async () => {
            this.ctx.storage.sql.exec(`
                CREATE TABLE IF NOT EXISTS client_messages (
                    id TEXT PRIMARY KEY,
                    author_name TEXT NOT NULL,
                    app_id TEXT DEFAULT '',
                    app_title TEXT DEFAULT '',
                    view_mode TEXT DEFAULT 'workspace',
                    target_json TEXT DEFAULT '{}',
                    text TEXT NOT NULL,
                    attachments_json TEXT DEFAULT '[]',
                    ai_ack_text TEXT DEFAULT '',
                    status TEXT DEFAULT 'pending',
                    dispatched INTEGER DEFAULT 0,
                    created_at INTEGER NOT NULL,
                    created_str TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS builder_replies (
                    id TEXT PRIMARY KEY,
                    reply_to_id TEXT DEFAULT '',
                    sender_name TEXT DEFAULT 'P Studio AI',
                    badge_title TEXT DEFAULT '已交付上线',
                    text TEXT NOT NULL,
                    app_id TEXT DEFAULT '',
                    app_url TEXT DEFAULT '',
                    attachments_json TEXT DEFAULT '[]',
                    created_at INTEGER NOT NULL,
                    created_str TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS media_files (
                    id TEXT PRIMARY KEY,
                    r2_key TEXT UNIQUE NOT NULL,
                    file_name TEXT NOT NULL,
                    mime TEXT NOT NULL,
                    kind TEXT NOT NULL,
                    size INTEGER NOT NULL,
                    width INTEGER DEFAULT 0,
                    height INTEGER DEFAULT 0,
                    duration REAL DEFAULT 0,
                    storage_backend TEXT DEFAULT 'r2',
                    created_at INTEGER NOT NULL
                );
                CREATE TABLE IF NOT EXISTS media_chunks (
                    r2_key TEXT NOT NULL,
                    chunk_index INTEGER NOT NULL,
                    data BLOB NOT NULL,
                    PRIMARY KEY (r2_key, chunk_index)
                );
                CREATE TABLE IF NOT EXISTS studio_presence (
                    session_id TEXT PRIMARY KEY,
                    state TEXT NOT NULL,
                    app_id TEXT DEFAULT '',
                    view_name TEXT DEFAULT 'workspace',
                    uploading INTEGER DEFAULT 0,
                    last_seen INTEGER NOT NULL
                );
                CREATE TABLE IF NOT EXISTS studio_settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL,
                    updated_at INTEGER NOT NULL
                );
            `);
        });
        if (typeof WebSocketRequestResponsePair === "function" && typeof this.ctx.setWebSocketAutoResponse === "function") {
            this.ctx.setWebSocketAutoResponse(new WebSocketRequestResponsePair("ping", "pong"));
        }
    }

    _getSetting(key, fallback = null) {
        const rows = this.ctx.storage.sql.exec(
            `SELECT value, updated_at AS updatedAt FROM studio_settings WHERE key = ? LIMIT 1`,
            key
        ).toArray();
        if (rows.length > 0 && rows[0]?.value !== undefined) {
            try {
                return JSON.parse(rows[0].value);
            } catch (_) {
                return rows[0].value;
            }
        }
        return fallback;
    }

    _setSetting(key, val) {
        const now = Date.now();
        this.ctx.storage.sql.exec(
            `INSERT INTO studio_settings (key, value, updated_at)
             VALUES (?, ?, ?)
             ON CONFLICT(key) DO UPDATE SET
                value = excluded.value,
                updated_at = excluded.updated_at`,
            key,
            JSON.stringify(val),
            now
        );
        return val;
    }

    _getEffectiveAccessCode() {
        const stored = this._getSetting("access_code", null);
        if (stored && typeof stored === "object" && typeof stored.code === "string") {
            if (stored.cleared === true) {
                return "";
            }
            if (stored.code.trim()) {
                return stored.code.trim();
            }
        }
        return cleanStr(this.env?.STUDIO_ACCESS_CODE, 128);
    }

    _verifyAccessCode(providedCode) {
        const effective = this._getEffectiveAccessCode();
        if (!effective) {
            return { allowed: true, accessCodeRequired: false };
        }
        const candidate = cleanStr(providedCode, 128);
        if (!candidate) {
            return { allowed: false, status: 401, error: "access_code_required", accessCodeRequired: true };
        }
        if (!safeTokenEqual(candidate, effective)) {
            return { allowed: false, status: 401, error: "invalid_access_code", accessCodeRequired: true };
        }
        return { allowed: true, accessCodeRequired: true };
    }

    _checkRequestInteractiveAuth(request, url, body = null) {
        const adminAuth = hasValidAdminToken(request, url, this.env);
        if (adminAuth.configured && adminAuth.authorized && Boolean(extractAdminToken(request, url))) {
            return { allowed: true, accessCodeRequired: Boolean(this._getEffectiveAccessCode()), via: "admin" };
        }
        const provided = extractAccessCode(request, url, body);
        return this._verifyAccessCode(provided);
    }

    _parseJsonSafe(raw, fallback) {
        if (!raw || typeof raw !== "string") return fallback;
        try {
            return JSON.parse(raw);
        } catch (_) {
            return fallback;
        }
    }

    _readAll() {
        const msgRows = this.ctx.storage.sql.exec(
            `SELECT id, author_name AS authorName, app_id AS appId, app_title AS appTitle,
                    view_mode AS viewMode, target_json AS targetJson, text,
                    attachments_json AS attachmentsJson, ai_ack_text AS aiAckText,
                    status, dispatched, created_at AS createdAt, created_str AS createdStr
             FROM client_messages
             ORDER BY created_at ASC
             LIMIT 250`
        ).toArray();

        const messages = msgRows.map((r) => ({
            id: r.id,
            authorName: r.authorName,
            appId: r.appId || "",
            appTitle: r.appTitle || "",
            viewMode: r.viewMode || "workspace",
            target: this._parseJsonSafe(r.targetJson, {}),
            text: r.text,
            attachments: this._parseJsonSafe(r.attachmentsJson, []),
            aiAckText: r.aiAckText || "",
            status: r.status || "pending",
            dispatched: Boolean(r.dispatched),
            createdAt: Number(r.createdAt) || 0,
            createdStr: r.createdStr || ""
        }));

        const replyRows = this.ctx.storage.sql.exec(
            `SELECT id, reply_to_id AS replyToId, sender_name AS senderName,
                    badge_title AS badgeTitle, text, app_id AS appId, app_url AS appUrl,
                    attachments_json AS attachmentsJson, created_at AS createdAt, created_str AS createdStr
             FROM builder_replies
             ORDER BY created_at ASC
             LIMIT 250`
        ).toArray();

        const replies = replyRows.map((r) => ({
            id: r.id,
            replyToId: r.replyToId || "",
            senderName: r.senderName || "P Studio AI",
            badgeTitle: r.badgeTitle || "已交付上线",
            text: r.text,
            appId: r.appId || "",
            appUrl: r.appUrl || "",
            attachments: this._parseJsonSafe(r.attachmentsJson, []),
            createdAt: Number(r.createdAt) || 0,
            createdStr: r.createdStr || ""
        }));

        return { messages, replies };
    }

    _insertMessage(raw) {
        const now = Date.now();
        const id = cleanStr(raw.id, 80) || `msg_${now}_${Math.random().toString(36).slice(2, 7)}`;
        const authorName = cleanStr(raw.authorName, 40) || "协作者";
        const appId = cleanStr(raw.appId, 64);
        const appTitle = cleanStr(raw.appTitle, 80);
        const viewMode = cleanStr(raw.viewMode, 32) || "workspace";
        const targetObj = (raw.target && typeof raw.target === "object") ? raw.target : {};
        const attachments = sanitizeAttachmentsInput(raw.attachments);
        const text = cleanStr(raw.text, 6000) || (attachments.length > 0 ? buildFallbackAttachmentSummary(attachments) : "");
        if (!text) return null;
        const aiAckText = cleanStr(raw.aiAckText, 800);
        const dispatched = raw.dispatched ? 1 : 0;
        const createdAt = Number(raw.createdAt) > 0 ? Math.floor(Number(raw.createdAt)) : now;
        const createdStr = cleanStr(raw.createdStr, 32) || new Date(createdAt).toISOString().slice(5, 16).replace("T", " ");

        this.ctx.storage.sql.exec(
            `INSERT INTO client_messages
                (id, author_name, app_id, app_title, view_mode, target_json, text, attachments_json, ai_ack_text, status, dispatched, created_at, created_str)
             VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'pending', ?, ?, ?)
             ON CONFLICT(id) DO UPDATE SET
                ai_ack_text = CASE WHEN excluded.ai_ack_text != '' THEN excluded.ai_ack_text ELSE client_messages.ai_ack_text END,
                dispatched = MAX(client_messages.dispatched, excluded.dispatched)`,
            id,
            authorName,
            appId,
            appTitle,
            viewMode,
            JSON.stringify(targetObj),
            text,
            JSON.stringify(attachments),
            aiAckText,
            dispatched,
            createdAt,
            createdStr
        );

        this.ctx.storage.sql.exec(
            `DELETE FROM client_messages WHERE id NOT IN (
                SELECT id FROM client_messages ORDER BY created_at DESC LIMIT 250
            )`
        );

        return {
            id,
            authorName,
            appId,
            appTitle,
            viewMode,
            target: targetObj,
            text,
            attachments,
            aiAckText,
            status: "pending",
            dispatched: Boolean(dispatched),
            createdAt,
            createdStr
        };
    }

    _getPresenceSummary(now = Date.now()) {
        this.ctx.storage.sql.exec(`DELETE FROM studio_presence WHERE last_seen < ?`, now - 300_000);
        const rows = this.ctx.storage.sql.exec(
            `SELECT session_id AS sessionId, state, app_id AS appId, view_name AS viewName, uploading, last_seen AS lastSeen
             FROM studio_presence
             WHERE state = 'active' AND last_seen >= ?
             ORDER BY last_seen DESC`,
            now - 120_000
        ).toArray();
        const isUploading = rows.some((r) => Boolean(r.uploading) && now - Number(r.lastSeen) <= 45_000);
        return {
            isOnline: rows.length > 0,
            activeCount: rows.length,
            isUploading,
            lastSeenAt: rows[0]?.lastSeen || 0,
            activeAppId: rows[0]?.appId || "",
            viewName: rows[0]?.viewName || "workspace",
            serverTime: now
        };
    }

    _upsertPresence(raw) {
        if (!raw || typeof raw !== "object") return this._getPresenceSummary();
        const sessionId = cleanStr(raw.sessionId, 80) || "default";
        const state = raw.active === false ? "away" : "active";
        const appId = cleanStr(raw.appId, 64);
        const viewName = cleanStr(raw.view || raw.viewName, 32) || "workspace";
        const uploading = raw.uploading ? 1 : 0;
        const now = Date.now();

        this.ctx.storage.sql.exec(
            `INSERT INTO studio_presence (session_id, state, app_id, view_name, uploading, last_seen)
             VALUES (?, ?, ?, ?, ?, ?)
             ON CONFLICT(session_id) DO UPDATE SET
                state = excluded.state,
                app_id = excluded.app_id,
                view_name = excluded.view_name,
                uploading = excluded.uploading,
                last_seen = excluded.last_seen`,
            sessionId,
            state,
            appId,
            viewName,
            uploading,
            now
        );
        return this._getPresenceSummary(now);
    }

    _getGuardState() {
        const parsed = this._getSetting("guard_state", null);
        if (parsed && typeof parsed === "object") {
            return {
                enabled: Boolean(parsed.enabled),
                updatedAt: Number(parsed.updatedAt || 0),
                updatedBy: cleanStr(parsed.updatedBy, 32) || "web"
            };
        }
        return { enabled: false, updatedAt: 0, updatedBy: "default" };
    }

    _setGuardState(enabled, updatedBy = "web") {
        const now = Date.now();
        const next = {
            enabled: Boolean(enabled),
            updatedAt: now,
            updatedBy: cleanStr(updatedBy, 32) || "web"
        };
        this._setSetting("guard_state", next);
        if (!next.enabled) {
            this.ctx.storage.sql.exec(`UPDATE studio_presence SET state = 'away', uploading = 0`);
        }
        return next;
    }

    _getDispatchRequestedAt() {
        const rec = this._getSetting("dispatch_state", null);
        return Number(rec?.requestedAt || 0);
    }

    _setDispatchRequestedAt(ts) {
        this._setSetting("dispatch_state", { requestedAt: Number(ts) || 0 });
    }

    _buildWatcherSnapshot() {
        const { messages, replies } = this._readAll();
        const pendingMessages = messages.filter((m) => !m.status || m.status === "pending");
        const dispatchedCount = pendingMessages.filter((m) => m.dispatched).length;
        const latestPendingAt = pendingMessages.reduce((mx, m) => Math.max(mx, Number(m.createdAt) || 0), 0);
        const presence = this._getPresenceSummary();
        const guard = this._getGuardState();
        const dispatchRequestedAt = this._getDispatchRequestedAt();
        return {
            pendingCount: pendingMessages.length,
            dispatchedCount,
            latestPendingAt,
            dispatchRequestedAt,
            pendingMessages,
            totalMessages: messages.length,
            totalReplies: replies.length,
            presence,
            guard,
            accessCodeRequired: Boolean(this._getEffectiveAccessCode()),
            serverTime: Date.now()
        };
    }

    _broadcastToWatchers(payload) {
        if (typeof this.ctx.getWebSockets !== "function") return;
        const msg = JSON.stringify(payload);
        for (const ws of this.ctx.getWebSockets("watcher")) {
            try {
                ws.send(msg);
            } catch (_) {
                try { ws.close(1011, "send_failed"); } catch (_) {}
            }
        }
    }

    webSocketMessage(ws, message) {
        const text = typeof message === "string"
            ? message
            : new TextDecoder().decode(message);
        if (text === "ping") {
            try { ws.send("pong"); } catch (_) {}
            return;
        }
        if (text === "status") {
            try {
                ws.send(JSON.stringify({ type: "status", ...this._buildWatcherSnapshot() }));
            } catch (_) {}
        }
    }

    webSocketClose(ws, code) {
        try { ws.close(code || 1000, "closed"); } catch (_) {}
    }

    webSocketError(ws) {
        try { ws.close(1011, "error"); } catch (_) {}
    }

    async fetch(request) {
        const url = new URL(request.url);
        const pathname = url.pathname;
        const cors = getCorsHeaders(request, url);
        const clientIp = getClientIp(request);

        if (request.method === "OPTIONS") {
            return new Response(null, { status: 204, headers: cors });
        }

        try {
            if (url.hostname === "do.internal") {
                if (request.method === "POST" && pathname === "/internal/check-access") {
                    const body = await request.json().catch(() => ({}));
                    return jsonResponse(this._verifyAccessCode(body.accessCode));
                }

                if (request.method === "POST" && pathname === "/internal/media-register") {
                    const m = await request.json();
                    this.ctx.storage.sql.exec(
                        `INSERT INTO media_files
                            (id, r2_key, file_name, mime, kind, size, width, height, duration, storage_backend, created_at)
                         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                         ON CONFLICT(r2_key) DO UPDATE SET
                            size = excluded.size,
                            mime = excluded.mime,
                            storage_backend = excluded.storage_backend`,
                        m.id,
                        m.key,
                        m.name,
                        m.mime,
                        m.kind,
                        Number(m.size) || 0,
                        Number(m.width) || 0,
                        Number(m.height) || 0,
                        Number(m.duration) || 0,
                        m.storageBackend || "r2",
                        Date.now()
                    );
                    return jsonResponse({ ok: true });
                }

                if (request.method === "PUT" && pathname === "/internal/media-chunk") {
                    const key = url.searchParams.get("key") || "";
                    const baseIdx = Number(url.searchParams.get("index") || 0);
                    const ab = await request.arrayBuffer();
                    const bytes = new Uint8Array(ab);
                    let subIdx = 0;
                    for (let offset = 0; offset < bytes.byteLength; offset += DO_FALLBACK_SLICE_BYTES) {
                        const slice = bytes.subarray(offset, Math.min(bytes.byteLength, offset + DO_FALLBACK_SLICE_BYTES));
                        this.ctx.storage.sql.exec(
                            `INSERT INTO media_chunks (r2_key, chunk_index, data)
                             VALUES (?, ?, ?)
                             ON CONFLICT(r2_key, chunk_index) DO UPDATE SET data = excluded.data`,
                            key,
                            baseIdx + subIdx,
                            slice
                        );
                        subIdx += 1;
                    }
                    return jsonResponse({ ok: true, chunksWritten: subIdx });
                }

                if (request.method === "GET" && pathname === "/internal/media-meta") {
                    const key = url.searchParams.get("key") || "";
                    const rows = this.ctx.storage.sql.exec(
                        `SELECT id, r2_key AS key, file_name AS name, mime, kind, size, width, height, duration, storage_backend AS storageBackend
                         FROM media_files WHERE r2_key = ? LIMIT 1`,
                        key
                    ).toArray();
                    return jsonResponse({ ok: rows.length > 0, meta: rows[0] || null });
                }

                if (request.method === "GET" && pathname === "/internal/media-read") {
                    const key = url.searchParams.get("key") || "";
                    const start = Math.max(0, Number(url.searchParams.get("start") || 0));
                    const end = Number(url.searchParams.get("end") ?? -1);
                    const metaRows = this.ctx.storage.sql.exec(
                        `SELECT size, mime, file_name AS name FROM media_files WHERE r2_key = ? LIMIT 1`,
                        key
                    ).toArray();
                    if (metaRows.length === 0) {
                        return new Response("Not Found", { status: 404 });
                    }
                    const total = Number(metaRows[0].size) || 0;
                    const actualEnd = end >= 0 ? Math.min(end, total - 1) : total - 1;
                    if (total === 0 || actualEnd < start) {
                        return new Response(new Uint8Array(0), { status: 200 });
                    }
                    const firstChunk = Math.floor(start / DO_FALLBACK_SLICE_BYTES);
                    const lastChunk = Math.floor(actualEnd / DO_FALLBACK_SLICE_BYTES);
                    const sql = this.ctx.storage.sql;
                    let curChunk = firstChunk;
                    const stream = new ReadableStream({
                        pull(controller) {
                            if (curChunk > lastChunk) {
                                controller.close();
                                return;
                            }
                            const rows = sql.exec(
                                `SELECT data FROM media_chunks WHERE r2_key = ? AND chunk_index = ? LIMIT 1`,
                                key,
                                curChunk
                            ).toArray();
                            const chunkStart = curChunk * DO_FALLBACK_SLICE_BYTES;
                            curChunk += 1;
                            if (rows.length > 0 && rows[0].data) {
                                const buf = new Uint8Array(rows[0].data);
                                const sliceFrom = Math.max(0, start - chunkStart);
                                const sliceTo = Math.min(buf.byteLength, actualEnd - chunkStart + 1);
                                if (sliceTo > sliceFrom) {
                                    controller.enqueue(buf.slice(sliceFrom, sliceTo));
                                }
                            }
                        }
                    });
                    return new Response(stream, { status: 200 });
                }
            }

            if (request.method === "GET" && pathname === "/api/mailbox/ws") {
                const auth = hasValidAdminToken(request, url, this.env);
                if (!auth.authorized) {
                    return jsonResponse({ ok: false, error: "unauthorized" }, 401, cors);
                }
                if ((request.headers.get("Upgrade") || "").toLowerCase() !== "websocket") {
                    return jsonResponse({ ok: false, error: "upgrade_required" }, 426, cors);
                }
                const pair = new WebSocketPair();
                const [client, server] = Object.values(pair);
                this.ctx.acceptWebSocket(server, ["watcher"]);
                server.send(JSON.stringify({ type: "hello", ...this._buildWatcherSnapshot() }));
                return new Response(null, { status: 101, webSocket: client });
            }

            if (request.method === "POST" && pathname === "/api/mailbox/verify-code") {
                if (!checkRateLimit(this.rateLimits, `verify:${clientIp}`, 25)) {
                    return jsonResponse({ ok: false, error: "rate_limited" }, 429, cors);
                }
                const parsed = await readJsonBounded(request);
                if (!parsed.ok) return jsonResponse({ ok: false, error: parsed.error }, parsed.status, cors);
                const res = this._verifyAccessCode(parsed.body?.accessCode);
                return jsonResponse({
                    ok: true,
                    valid: Boolean(res.allowed),
                    accessCodeRequired: Boolean(res.accessCodeRequired)
                }, 200, cors);
            }

            if (pathname === "/api/mailbox/passcode") {
                const auth = hasValidAdminToken(request, url, this.env);
                if (!auth.authorized) {
                    return jsonResponse({ ok: false, error: "unauthorized" }, 401, cors);
                }
                if (request.method === "GET") {
                    const stored = this._getSetting("access_code", null);
                    const effective = this._getEffectiveAccessCode();
                    return jsonResponse({
                        ok: true,
                        accessCodeRequired: Boolean(effective),
                        source: (stored && stored.code) ? "cloud_do" : (stored?.cleared ? "cleared" : (this.env?.STUDIO_ACCESS_CODE ? "env_secret" : "none"))
                    }, 200, cors);
                }
                if (request.method === "POST") {
                    const parsed = await readJsonBounded(request);
                    if (!parsed.ok) return jsonResponse({ ok: false, error: parsed.error }, parsed.status, cors);
                    const action = cleanStr(parsed.body?.action, 24) || "set";
                    if (action === "clear") {
                        this._setSetting("access_code", { code: "", cleared: true, updatedAt: Date.now() });
                    } else {
                        const nextCode = cleanStr(parsed.body?.code, 128);
                        if (!nextCode) {
                            return jsonResponse({ ok: false, error: "empty_code" }, 400, cors);
                        }
                        this._setSetting("access_code", { code: nextCode, cleared: false, updatedAt: Date.now() });
                    }
                    const effective = this._getEffectiveAccessCode();
                    this._broadcastToWatchers({ type: "passcode_updated", ...this._buildWatcherSnapshot() });
                    return jsonResponse({
                        ok: true,
                        accessCodeRequired: Boolean(effective)
                    }, 200, cors);
                }
            }

            if (request.method === "GET" && pathname === "/api/mailbox/guard") {
                return jsonResponse({ ok: true, ...this._buildWatcherSnapshot() }, 200, cors);
            }

            if (request.method === "POST" && pathname === "/api/mailbox/guard") {
                if (!checkRateLimit(this.rateLimits, `guard:${clientIp}`, 40)) {
                    return jsonResponse({ ok: false, error: "rate_limited" }, 429, cors);
                }
                const parsed = await readJsonBounded(request);
                if (!parsed.ok) return jsonResponse({ ok: false, error: parsed.error }, parsed.status, cors);
                const body = parsed.body;
                const access = this._checkRequestInteractiveAuth(request, url, body);
                if (!access.allowed) {
                    return jsonResponse({ ok: false, error: access.error, accessCodeRequired: true }, access.status || 401, cors);
                }
                const desired = typeof body.enabled === "boolean" ? body.enabled : Boolean(body.enabled);
                const guard = this._setGuardState(desired, body.updatedBy || "web");
                if (guard.enabled && body.sessionId) {
                    this._upsertPresence({
                        sessionId: body.sessionId,
                        active: true,
                        appId: body.appId || "",
                        view: body.view || "workspace"
                    });
                }
                const snapshot = this._buildWatcherSnapshot();
                this._broadcastToWatchers({ type: "guard", ...snapshot });
                return jsonResponse({
                    ok: true,
                    guard,
                    presence: snapshot.presence,
                    serverTime: Date.now()
                }, 200, cors);
            }

            if (request.method === "GET" && pathname === "/api/mailbox/presence") {
                return jsonResponse({ ok: true, ...this._buildWatcherSnapshot() }, 200, cors);
            }

            if (request.method === "POST" && pathname === "/api/mailbox/presence") {
                if (!isAllowedBrowserOrigin(request, url)) {
                    return jsonResponse({ ok: false, error: "forbidden_origin" }, 403, cors);
                }
                if (!checkRateLimit(this.rateLimits, `presence:${clientIp}`, 60)) {
                    return jsonResponse({ ok: false, error: "rate_limited" }, 429, cors);
                }
                const parsed = await readJsonBounded(request);
                if (!parsed.ok) return jsonResponse({ ok: false, error: parsed.error }, parsed.status, cors);
                const prev = this._getPresenceSummary();
                const presence = this._upsertPresence(parsed.body);
                if (
                    presence.isOnline !== prev.isOnline ||
                    presence.isUploading !== prev.isUploading ||
                    (presence.isOnline && presence.activeAppId !== prev.activeAppId)
                ) {
                    this._broadcastToWatchers({ type: "presence", ...this._buildWatcherSnapshot() });
                }
                return jsonResponse({ ok: true, presence, serverTime: Date.now() }, 200, cors);
            }

            if (request.method === "GET" && (pathname === "/api/mailbox" || pathname === "/api/mailbox/")) {
                const presence = this._getPresenceSummary();
                const guard = this._getGuardState();
                if (url.searchParams.get("summary") === "1") {
                    const cntRow = this.ctx.storage.sql.exec(
                        `SELECT COUNT(*) AS cnt FROM client_messages WHERE (status IS NULL OR status = 'pending') AND dispatched = 0`
                    ).toArray()[0];
                    const replyRows = this.ctx.storage.sql.exec(
                        `SELECT created_at AS createdAt FROM builder_replies ORDER BY created_at DESC LIMIT 50`
                    ).toArray();
                    return jsonResponse({
                        ok: true,
                        summary: true,
                        pendingUndispatchedCount: Number(cntRow?.cnt || 0),
                        replyTimestamps: replyRows.map((r) => Number(r.createdAt) || 0),
                        presence,
                        guard,
                        accessCodeRequired: Boolean(this._getEffectiveAccessCode()),
                        dispatchRequestedAt: this._getDispatchRequestedAt(),
                        serverTime: Date.now()
                    }, 200, cors);
                }
                const { messages, replies } = this._readAll();
                return jsonResponse({
                    ok: true,
                    messages,
                    replies,
                    presence,
                    guard,
                    accessCodeRequired: Boolean(this._getEffectiveAccessCode()),
                    dispatchRequestedAt: this._getDispatchRequestedAt(),
                    serverTime: Date.now()
                }, 200, cors);
            }

            if (request.method === "POST" && pathname === "/api/mailbox/message") {
                if (!checkRateLimit(this.rateLimits, `msg:${clientIp}`, 25)) {
                    return jsonResponse({ ok: false, error: "rate_limited" }, 429, cors);
                }
                const parsed = await readJsonBounded(request);
                if (!parsed.ok) return jsonResponse({ ok: false, error: parsed.error }, parsed.status, cors);
                const body = parsed.body;
                const access = this._checkRequestInteractiveAuth(request, url, body);
                if (!access.allowed) {
                    return jsonResponse({ ok: false, error: access.error, accessCodeRequired: true }, access.status || 401, cors);
                }

                const rawText = cleanStr(body.text, 6000);
                const attachments = sanitizeAttachmentsInput(body.attachments);
                if (!rawText && attachments.length === 0) {
                    return jsonResponse({ ok: false, error: "empty_message" }, 400, cors);
                }

                const appTitle = cleanStr(body.appTitle, 80);
                const prevData = this._readAll();

                let aiAckText = "";
                let aiGenerated = false;
                let aiModel = "";

                if (body.skipAiAck !== true) {
                    const aiRes = await generateStudioAckReply(this.env?.AI, {
                        appTitle,
                        text: rawText,
                        attachments,
                        recentTurns: prevData.messages.slice(-4)
                    });
                    if (aiRes && aiRes.text) {
                        aiAckText = aiRes.text;
                        aiGenerated = true;
                        aiModel = aiRes.model;
                    } else {
                        const attNote = attachments.length > 0 ? `（含 ${attachments.length} 个文件附件）` : "";
                        aiAckText = `已收到你的需求${attNote}。你可继续补充文档、表格、截图或说明，确认完整后点击「提交执行」即可唤醒工程师处理。`;
                    }
                }

                const saved = this._insertMessage({
                    ...body,
                    text: rawText,
                    attachments,
                    aiAckText,
                    dispatched: Boolean(body.dispatchNow)
                });

                if (body.dispatchNow) {
                    this.ctx.storage.sql.exec(`UPDATE client_messages SET dispatched = 1 WHERE status = 'pending'`);
                    this._setDispatchRequestedAt(Date.now());
                }

                if (!this._getGuardState().enabled) {
                    this._setGuardState(true, "message_auto");
                }
                this._upsertPresence({
                    sessionId: body.sessionId || "collaborator",
                    active: true,
                    appId: body.appId || "",
                    view: "collaborator",
                    uploading: false
                });

                const snap = this._buildWatcherSnapshot();
                this._broadcastToWatchers({
                    type: body.dispatchNow ? "dispatch_requested" : "message_created",
                    ...snap
                });

                const { messages, replies } = this._readAll();
                return jsonResponse({
                    ok: true,
                    message: saved,
                    aiGenerated,
                    aiModel,
                    aiAckText,
                    guard: snap.guard,
                    dispatchRequestedAt: snap.dispatchRequestedAt,
                    messages,
                    replies,
                    serverTime: Date.now()
                }, 200, cors);
            }

            if (request.method === "POST" && pathname === "/api/mailbox/dispatch") {
                if (!checkRateLimit(this.rateLimits, `dispatch:${clientIp}`, 30)) {
                    return jsonResponse({ ok: false, error: "rate_limited" }, 429, cors);
                }
                const parsed = await readJsonBounded(request);
                if (!parsed.ok) return jsonResponse({ ok: false, error: parsed.error }, parsed.status, cors);
                const body = parsed.body;
                const access = this._checkRequestInteractiveAuth(request, url, body);
                if (!access.allowed) {
                    return jsonResponse({ ok: false, error: access.error, accessCodeRequired: true }, access.status || 401, cors);
                }

                const now = Date.now();
                this.ctx.storage.sql.exec(`UPDATE client_messages SET dispatched = 1 WHERE status = 'pending'`);
                this._setDispatchRequestedAt(now);
                if (!this._getGuardState().enabled) {
                    this._setGuardState(true, "dispatch_auto");
                }
                const snap = this._buildWatcherSnapshot();
                this._broadcastToWatchers({
                    type: "dispatch_requested",
                    ...snap
                });
                const { messages, replies } = this._readAll();
                return jsonResponse({
                    ok: true,
                    dispatchRequestedAt: now,
                    pendingCount: snap.pendingCount,
                    guard: snap.guard,
                    messages,
                    replies,
                    serverTime: now
                }, 200, cors);
            }

            if (request.method === "POST" && pathname === "/api/mailbox/reply") {
                const auth = hasValidAdminToken(request, url, this.env);
                if (!auth.authorized) {
                    return jsonResponse({ ok: false, error: "unauthorized" }, 401, cors);
                }
                const parsed = await readJsonBounded(request);
                if (!parsed.ok) return jsonResponse({ ok: false, error: parsed.error }, parsed.status, cors);
                const body = parsed.body;
                const text = cleanStr(body.text, 4000);
                if (!text) {
                    return jsonResponse({ ok: false, error: "empty_reply_text" }, 400, cors);
                }
                const now = Date.now();
                const id = cleanStr(body.id, 80) || `reply_${now}`;
                const replyToId = cleanStr(body.replyToId, 500);
                const senderName = cleanStr(body.senderName, 40) || "P Studio AI";
                const badgeTitle = cleanStr(body.badgeTitle, 48) || "已交付上线";
                const appId = cleanStr(body.appId, 64);
                const appUrl = cleanStr(body.appUrl, 240) || (appId ? `/apps/${appId}/` : "");
                const attachments = sanitizeAttachmentsInput(body.attachments);
                const createdAt = Number(body.createdAt) > 0 ? Math.floor(Number(body.createdAt)) : now;
                const createdStr = cleanStr(body.createdStr, 32) || new Date(createdAt).toISOString().slice(5, 16).replace("T", " ");

                this.ctx.storage.sql.exec(
                    `INSERT INTO builder_replies
                        (id, reply_to_id, sender_name, badge_title, text, app_id, app_url, attachments_json, created_at, created_str)
                     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                     ON CONFLICT(id) DO UPDATE SET
                        reply_to_id = excluded.reply_to_id,
                        badge_title = excluded.badge_title,
                        text = excluded.text,
                        app_id = excluded.app_id,
                        app_url = excluded.app_url,
                        attachments_json = excluded.attachments_json`,
                    id,
                    replyToId,
                    senderName,
                    badgeTitle,
                    text,
                    appId,
                    appUrl,
                    JSON.stringify(attachments),
                    createdAt,
                    createdStr
                );

                if (body.fulfillAllPending) {
                    this.ctx.storage.sql.exec(`UPDATE client_messages SET status = 'fulfilled' WHERE status = 'pending'`);
                } else if (replyToId) {
                    const ids = replyToId.split(",").map((s) => s.trim()).filter(Boolean);
                    for (const mid of ids) {
                        this.ctx.storage.sql.exec(`UPDATE client_messages SET status = 'fulfilled' WHERE id = ?`, mid);
                    }
                }

                const snap = this._buildWatcherSnapshot();
                if (snap.pendingCount === 0) {
                    this._setDispatchRequestedAt(0);
                }
                this._broadcastToWatchers({ type: "reply_created", ...this._buildWatcherSnapshot() });

                const { messages, replies } = this._readAll();
                return jsonResponse({ ok: true, messages, replies, serverTime: Date.now() }, 200, cors);
            }

            if (request.method === "POST" && pathname === "/api/mailbox/status") {
                const auth = hasValidAdminToken(request, url, this.env);
                if (!auth.authorized) {
                    return jsonResponse({ ok: false, error: "unauthorized" }, 401, cors);
                }
                const parsed = await readJsonBounded(request);
                if (!parsed.ok) return jsonResponse({ ok: false, error: parsed.error }, parsed.status, cors);
                const body = parsed.body;
                const status = cleanStr(body.status, 24);
                if (Array.isArray(body.ids) && ["pending", "processing", "read", "fulfilled"].includes(status)) {
                    for (const mid of body.ids.slice(0, 100)) {
                        this.ctx.storage.sql.exec(`UPDATE client_messages SET status = ? WHERE id = ?`, status, cleanStr(mid, 80));
                    }
                }
                if (Array.isArray(body.deleteIds)) {
                    for (const mid of body.deleteIds.slice(0, 100)) {
                        this.ctx.storage.sql.exec(`DELETE FROM client_messages WHERE id = ?`, cleanStr(mid, 80));
                    }
                }
                const snap = this._buildWatcherSnapshot();
                if (snap.pendingCount === 0) {
                    this._setDispatchRequestedAt(0);
                }
                this._broadcastToWatchers({ type: "status_updated", ...this._buildWatcherSnapshot() });
                const { messages, replies } = this._readAll();
                return jsonResponse({ ok: true, messages, replies, serverTime: Date.now() }, 200, cors);
            }

            return jsonResponse({ ok: false, error: "not_found" }, 404, cors);
        } catch (err) {
            return jsonResponse({ ok: false, error: String(err && err.message ? err.message : err) }, 500, cors);
        }
    }
}

async function handleDirectMediaUpload(request, url, env, cors) {
    const access = await checkInteractiveAccess(request, url, env);
    if (!access.allowed) {
        return jsonResponse({ ok: false, error: access.error || "unauthorized", accessCodeRequired: true }, access.status || 401, cors);
    }

    const cl = Number(request.headers.get("Content-Length") || 0);
    if (Number.isFinite(cl) && cl > MAX_DIRECT_MEDIA_BYTES) {
        return jsonResponse({ ok: false, error: "file_too_large_use_multipart" }, 413, cors);
    }

    const rawName = request.headers.get("X-File-Name") || url.searchParams.get("name") || "upload";
    const mime = normalizeMime(request.headers.get("Content-Type"), rawName);
    const safeName = sanitizeFileName(rawName, mime);
    const kind = inferMediaKind(mime, safeName);
    const width = Math.max(0, Math.floor(Number(request.headers.get("X-Media-Width") || url.searchParams.get("width") || 0)));
    const height = Math.max(0, Math.floor(Number(request.headers.get("X-Media-Height") || url.searchParams.get("height") || 0)));
    const duration = Math.max(0, Math.round((Number(request.headers.get("X-Media-Duration") || url.searchParams.get("duration") || 0)) * 10) / 10);

    const ab = await request.arrayBuffer();
    if (!ab || ab.byteLength === 0) {
        return jsonResponse({ ok: false, error: "empty_file" }, 400, cors);
    }
    if (ab.byteLength > MAX_DIRECT_MEDIA_BYTES) {
        return jsonResponse({ ok: false, error: "file_too_large_use_multipart" }, 413, cors);
    }

    const { mediaId, key } = generateMediaKey(safeName, mime);
    let storageBackend = "r2";

    if (env && env.MEDIA_BUCKET) {
        await env.MEDIA_BUCKET.put(key, ab, {
            httpMetadata: { contentType: mime },
            customMetadata: {
                name: safeName,
                kind,
                width: String(width),
                height: String(height),
                duration: String(duration)
            }
        });
    } else {
        storageBackend = "do_chunks";
        const stub = getMailboxStub(env);
        if (!stub) {
            return jsonResponse({ ok: false, error: "storage_unavailable" }, 503, cors);
        }
        await stub.fetch(`https://do.internal/internal/media-chunk?key=${encodeURIComponent(key)}&index=0`, {
            method: "PUT",
            body: ab
        });
    }

    const media = {
        id: mediaId,
        key,
        url: `/api/media/${key}`,
        name: safeName,
        mime,
        kind,
        size: ab.byteLength,
        width,
        height,
        duration,
        storageBackend
    };

    const stub = getMailboxStub(env);
    if (stub) {
        await stub.fetch("https://do.internal/internal/media-register", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(media)
        });
    }

    return jsonResponse({ ok: true, media }, 200, cors);
}

async function handleMultipartMediaUpload(request, url, env, cors) {
    const action = (url.searchParams.get("action") || "").toLowerCase();

    if (request.method === "POST" && action === "create") {
        const parsed = await readJsonBounded(request);
        if (!parsed.ok) return jsonResponse({ ok: false, error: parsed.error }, parsed.status, cors);
        const body = parsed.body;
        const access = await checkInteractiveAccess(request, url, env, body);
        if (!access.allowed) {
            return jsonResponse({ ok: false, error: access.error || "unauthorized", accessCodeRequired: true }, access.status || 401, cors);
        }

        const mime = normalizeMime(body.mime, body.fileName);
        const safeName = sanitizeFileName(body.fileName, mime);
        const kind = inferMediaKind(mime, safeName);
        const { mediaId, key } = generateMediaKey(safeName, mime);

        if (env && env.MEDIA_BUCKET) {
            const mp = await env.MEDIA_BUCKET.createMultipartUpload(key, {
                httpMetadata: { contentType: mime },
                customMetadata: {
                    name: safeName,
                    kind,
                    width: String(Math.floor(Number(body.width) || 0)),
                    height: String(Math.floor(Number(body.height) || 0)),
                    duration: String(Number(body.duration) || 0)
                }
            });
            return jsonResponse({
                ok: true,
                mediaId,
                key,
                uploadId: mp.uploadId,
                chunkSize: MULTIPART_CHUNK_BYTES,
                backend: "r2"
            }, 200, cors);
        }

        return jsonResponse({
            ok: true,
            mediaId,
            key,
            uploadId: `do_mp_${mediaId}`,
            chunkSize: MULTIPART_CHUNK_BYTES,
            backend: "do_chunks"
        }, 200, cors);
    }

    if (request.method === "PUT" && action === "upload-part") {
        const access = await checkInteractiveAccess(request, url, env);
        if (!access.allowed) {
            return jsonResponse({ ok: false, error: access.error || "unauthorized", accessCodeRequired: true }, access.status || 401, cors);
        }
        const key = url.searchParams.get("key") || "";
        const uploadId = url.searchParams.get("uploadId") || "";
        const partNumber = Math.floor(Number(url.searchParams.get("partNumber") || 0));
        if (!isValidMediaKey(key) || !uploadId || partNumber < 1 || partNumber > 2000) {
            return jsonResponse({ ok: false, error: "invalid_multipart_params" }, 400, cors);
        }

        const ab = await request.arrayBuffer();
        if (!ab || ab.byteLength === 0) {
            return jsonResponse({ ok: false, error: "empty_part" }, 400, cors);
        }

        if (env && env.MEDIA_BUCKET && !uploadId.startsWith("do_mp_")) {
            const mp = env.MEDIA_BUCKET.resumeMultipartUpload(key, uploadId);
            const uploadedPart = await mp.uploadPart(partNumber, ab);
            return jsonResponse({
                ok: true,
                part: {
                    partNumber: uploadedPart.partNumber,
                    etag: uploadedPart.etag
                }
            }, 200, cors);
        }

        const stub = getMailboxStub(env);
        if (!stub) {
            return jsonResponse({ ok: false, error: "storage_unavailable" }, 503, cors);
        }
        const slicesPerPart = Math.floor(MULTIPART_CHUNK_BYTES / DO_FALLBACK_SLICE_BYTES);
        const baseSliceIndex = (partNumber - 1) * slicesPerPart;
        await stub.fetch(`https://do.internal/internal/media-chunk?key=${encodeURIComponent(key)}&index=${baseSliceIndex}`, {
            method: "PUT",
            body: ab
        });
        return jsonResponse({
            ok: true,
            part: { partNumber, etag: `do_etag_${partNumber}_${ab.byteLength}` }
        }, 200, cors);
    }

    if (request.method === "POST" && action === "complete") {
        const parsed = await readJsonBounded(request);
        if (!parsed.ok) return jsonResponse({ ok: false, error: parsed.error }, parsed.status, cors);
        const body = parsed.body;
        const access = await checkInteractiveAccess(request, url, env, body);
        if (!access.allowed) {
            return jsonResponse({ ok: false, error: access.error || "unauthorized", accessCodeRequired: true }, access.status || 401, cors);
        }

        const key = cleanStr(body.key, 180);
        const uploadId = cleanStr(body.uploadId, 240);
        const mediaId = cleanStr(body.mediaId, 80) || key.split("/").pop()?.split(".")[0] || `med_${Date.now()}`;
        if (!isValidMediaKey(key) || !uploadId || !Array.isArray(body.parts) || body.parts.length === 0) {
            return jsonResponse({ ok: false, error: "invalid_complete_payload" }, 400, cors);
        }

        const mime = normalizeMime(body.mime, body.fileName || key);
        const safeName = sanitizeFileName(body.fileName || key.split("/").pop(), mime);
        const kind = inferMediaKind(mime, safeName);
        let totalSize = Math.max(0, Math.floor(Number(body.size) || 0));
        let storageBackend = "r2";

        if (env && env.MEDIA_BUCKET && !uploadId.startsWith("do_mp_")) {
            const mp = env.MEDIA_BUCKET.resumeMultipartUpload(key, uploadId);
            const r2Obj = await mp.complete(body.parts.map((p) => ({
                partNumber: Number(p.partNumber),
                etag: String(p.etag)
            })));
            if (r2Obj && typeof r2Obj.size === "number") {
                totalSize = r2Obj.size;
            }
        } else {
            storageBackend = "do_chunks";
        }

        const media = {
            id: mediaId,
            key,
            url: `/api/media/${key}`,
            name: safeName,
            mime,
            kind,
            size: totalSize,
            width: Math.max(0, Math.floor(Number(body.width) || 0)),
            height: Math.max(0, Math.floor(Number(body.height) || 0)),
            duration: Math.max(0, Math.round((Number(body.duration) || 0) * 10) / 10),
            storageBackend
        };

        const stub = getMailboxStub(env);
        if (stub) {
            await stub.fetch("https://do.internal/internal/media-register", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify(media)
            });
        }

        return jsonResponse({ ok: true, media }, 200, cors);
    }

    if (request.method === "POST" && action === "abort") {
        const parsed = await readJsonBounded(request);
        if (!parsed.ok) return jsonResponse({ ok: false, error: parsed.error }, parsed.status, cors);
        const body = parsed.body;
        const access = await checkInteractiveAccess(request, url, env, body);
        if (!access.allowed) {
            return jsonResponse({ ok: false, error: access.error || "unauthorized", accessCodeRequired: true }, access.status || 401, cors);
        }
        const key = cleanStr(body.key, 180);
        const uploadId = cleanStr(body.uploadId, 240);
        if (env && env.MEDIA_BUCKET && isValidMediaKey(key) && uploadId && !uploadId.startsWith("do_mp_")) {
            try {
                const mp = env.MEDIA_BUCKET.resumeMultipartUpload(key, uploadId);
                await mp.abort();
            } catch (_) {}
        }
        return jsonResponse({ ok: true }, 200, cors);
    }

    return jsonResponse({ ok: false, error: "invalid_multipart_action" }, 400, cors);
}

async function handleMediaServe(request, url, env, cors) {
    const key = decodeURIComponent(url.pathname.slice("/api/media/".length));
    if (!isValidMediaKey(key)) {
        return jsonResponse({ ok: false, error: "invalid_media_key" }, 400, cors);
    }

    const rangeHeader = request.headers.get("Range") || "";

    if (env && env.MEDIA_BUCKET) {
        if (request.method === "HEAD") {
            const headObj = await env.MEDIA_BUCKET.head(key);
            if (!headObj) return new Response("Not Found", { status: 404, headers: cors });
            const headers = buildMediaHeaders({
                key,
                name: headObj.customMetadata?.name || key.split("/").pop(),
                mime: headObj.httpMetadata?.contentType,
                size: headObj.size,
                etag: headObj.httpEtag
            }, cors);
            return new Response(null, { status: 200, headers });
        }

        if (rangeHeader) {
            const headObj = await env.MEDIA_BUCKET.head(key);
            if (!headObj) return new Response("Not Found", { status: 404, headers: cors });
            const parsedRange = parseHttpRange(rangeHeader, headObj.size);
            if (parsedRange?.unsatisfiable) {
                return new Response(null, {
                    status: 416,
                    headers: {
                        "Content-Range": `bytes */${headObj.size}`,
                        ...cors
                    }
                });
            }
            if (parsedRange) {
                const obj = await env.MEDIA_BUCKET.get(key, { range: parsedRange.r2Range });
                if (!obj) return new Response("Not Found", { status: 404, headers: cors });
                const headers = buildMediaHeaders({
                    key,
                    name: obj.customMetadata?.name || key.split("/").pop(),
                    mime: obj.httpMetadata?.contentType,
                    size: obj.size,
                    etag: obj.httpEtag
                }, cors, true, {
                    start: parsedRange.start,
                    end: parsedRange.end,
                    length: parsedRange.length,
                    total: obj.size
                });
                return new Response(obj.body, { status: 206, headers });
            }
        }

        const obj = await env.MEDIA_BUCKET.get(key);
        if (obj) {
            const headers = buildMediaHeaders({
                key,
                name: obj.customMetadata?.name || key.split("/").pop(),
                mime: obj.httpMetadata?.contentType,
                size: obj.size,
                etag: obj.httpEtag
            }, cors);
            return new Response(obj.body, { status: 200, headers });
        }
    }

    const stub = getMailboxStub(env);
    if (stub) {
        const metaResp = await stub.fetch(`https://do.internal/internal/media-meta?key=${encodeURIComponent(key)}`);
        const metaData = await metaResp.json().catch(() => ({ ok: false }));
        if (metaData.ok && metaData.meta) {
            const meta = metaData.meta;
            const totalSize = Number(meta.size) || 0;
            if (request.method === "HEAD") {
                return new Response(null, {
                    status: 200,
                    headers: buildMediaHeaders(meta, cors)
                });
            }
            if (rangeHeader) {
                const parsedRange = parseHttpRange(rangeHeader, totalSize);
                if (parsedRange?.unsatisfiable) {
                    return new Response(null, {
                        status: 416,
                        headers: { "Content-Range": `bytes */${totalSize}`, ...cors }
                    });
                }
                if (parsedRange) {
                    const readResp = await stub.fetch(
                        `https://do.internal/internal/media-read?key=${encodeURIComponent(key)}&start=${parsedRange.start}&end=${parsedRange.end}`
                    );
                    const headers = buildMediaHeaders(meta, cors, true, {
                        start: parsedRange.start,
                        end: parsedRange.end,
                        length: parsedRange.length,
                        total: totalSize
                    });
                    return new Response(readResp.body, { status: 206, headers });
                }
            }
            const readResp = await stub.fetch(
                `https://do.internal/internal/media-read?key=${encodeURIComponent(key)}&start=0&end=${Math.max(0, totalSize - 1)}`
            );
            return new Response(readResp.body, {
                status: 200,
                headers: buildMediaHeaders(meta, cors)
            });
        }
    }

    return new Response("Not Found", { status: 404, headers: cors });
}

export default {
    async fetch(request, env) {
        const url = new URL(request.url);
        const cors = getCorsHeaders(request, url);
        const clientIp = getClientIp(request);

        if (url.pathname.startsWith("/api/") && request.method === "OPTIONS") {
            return new Response(null, { status: 204, headers: cors });
        }

        if (url.pathname === "/api/health" && request.method === "GET") {
            return jsonResponse({
                ok: true,
                service: "p-studio",
                hasMailbox: Boolean(env && env.STUDIO_MAILBOX),
                hasR2: Boolean(env && env.MEDIA_BUCKET),
                hasAi: Boolean(env && env.AI),
                adminAuthEnabled: Boolean(env && env.STUDIO_ADMIN_TOKEN),
                envAccessCodeConfigured: Boolean(env && env.STUDIO_ACCESS_CODE),
                timestamp: Date.now()
            }, 200, cors);
        }

        // Blind-School Bazi Paipan, LiuYue, Judgment & AI Deep Reading APIs
        if (url.pathname === "/api/paipan" || url.pathname === "/api.php") {
            if (request.method !== "POST") {
                return jsonResponse({ ok: false, message: "仅支持 POST 请求" }, 405, cors);
            }
            if (!checkRateLimit(EDGE_RATE_LIMITS, `paipan:${clientIp}`, 180)) {
                return jsonResponse({ ok: false, message: "请求过于频繁，请稍后再试" }, 429, cors);
            }
            const parsed = await readJsonBounded(request, MAX_JSON_BODY_BYTES, true);
            if (!parsed.ok) {
                return jsonResponse({ ok: false, message: parsed.status === 413 ? "请求数据过大" : "请求数据格式无效" }, parsed.status, cors);
            }
            const out = handleBaziPaipan(parsed.body);
            return jsonResponse(out.body, out.status, cors);
        }

        if (url.pathname === "/api/liuyue") {
            if (request.method !== "POST") {
                return jsonResponse({ ok: false, message: "仅支持 POST 请求" }, 405, cors);
            }
            const parsed = await readJsonBounded(request, MAX_JSON_BODY_BYTES, true);
            if (!parsed.ok) {
                return jsonResponse({ ok: false, message: "请求数据格式无效" }, parsed.status, cors);
            }
            const out = handleBaziLiuyue(parsed.body);
            return jsonResponse(out.body, out.status, cors);
        }

        if (url.pathname === "/api/judgment") {
            if (request.method !== "POST") {
                return jsonResponse({ ok: false, message: "仅支持 POST 请求" }, 405, cors);
            }
            const parsed = await readJsonBounded(request, MAX_JSON_BODY_BYTES, true);
            if (!parsed.ok) {
                return jsonResponse({ ok: false, message: parsed.status === 413 ? "请求数据过大" : "请求数据格式无效" }, parsed.status, cors);
            }
            const out = handleBaziJudgment(parsed.body);
            return jsonResponse(out.body, out.status, cors);
        }

        if (url.pathname === "/api/bazi/synastry" && request.method === "POST") {
            const parsed = await readJsonBounded(request, MAX_JSON_BODY_BYTES, true);
            if (!parsed.ok) {
                return jsonResponse({ ok: false, message: "请求数据格式无效" }, parsed.status, cors);
            }
            const b = parsed.body || {};
            if (!b.chart?.bazi || !b.partnerChart?.bazi) {
                return jsonResponse({ ok: false, message: "请提供完整的双人命盘数据" }, 422, cors);
            }
            const synastry = computeBaziSynastry(b.chart, b.profile, b.partnerChart, b.partnerProfile);
            return jsonResponse({ ok: true, data: synastry }, 200, cors);
        }

        if (url.pathname === "/api/bazi/ai-report" && request.method === "POST") {
            if (!checkRateLimit(EDGE_RATE_LIMITS, `baziai:${clientIp}`, 40)) {
                return jsonResponse({ ok: false, message: "请求过于频繁，请稍后再试" }, 429, cors);
            }
            const parsed = await readJsonBounded(request);
            if (!parsed.ok) {
                return jsonResponse({ ok: false, message: parsed.error }, parsed.status, cors);
            }
            const access = await checkInteractiveAccess(request, url, env, parsed.body);
            if (!access.allowed) {
                return jsonResponse({ ok: false, error: access.error || "unauthorized", accessCodeRequired: true }, access.status || 401, cors);
            }
            try {
                const report = await generateBaziAiReport({
                    aiBinding: env?.AI,
                    modelChain: AI_MODEL_CHAIN,
                    ...(parsed.body || {})
                });
                return jsonResponse(report, 200, cors);
            } catch (err) {
                return jsonResponse({
                    ok: false,
                    message: String(err && err.message ? err.message : err)
                }, 422, cors);
            }
        }

        // Office AI Completion API (/api/ai/chat) for Doc Copilot, Data Insight, Report Writer & custom apps
        if (url.pathname === "/api/ai/chat" && request.method === "POST") {
            if (!checkRateLimit(EDGE_RATE_LIMITS, `aichat:${clientIp}`, 40)) {
                return jsonResponse({ ok: false, error: "rate_limited" }, 429, cors);
            }
            const parsed = await readJsonBounded(request);
            if (!parsed.ok) return jsonResponse({ ok: false, error: parsed.error }, parsed.status, cors);
            const access = await checkInteractiveAccess(request, url, env, parsed.body);
            if (!access.allowed) {
                return jsonResponse({ ok: false, error: access.error || "unauthorized", accessCodeRequired: true }, access.status || 401, cors);
            }
            try {
                const res = await runOfficeAiCompletion(env?.AI, parsed.body || {});
                return jsonResponse({
                    ok: true,
                    text: res.text,
                    model: res.model
                }, 200, cors);
            } catch (err) {
                return jsonResponse({
                    ok: false,
                    error: String(err && err.message ? err.message : err)
                }, 500, cors);
            }
        }

        if (url.pathname.startsWith("/api/media/") && (request.method === "GET" || request.method === "HEAD")) {
            return handleMediaServe(request, url, env, cors);
        }

        if (url.pathname === "/api/mailbox/media" && request.method === "POST") {
            if (!checkRateLimit(EDGE_RATE_LIMITS, `media:${clientIp}`, 60)) {
                return jsonResponse({ ok: false, error: "rate_limited" }, 429, cors);
            }
            try {
                return await handleDirectMediaUpload(request, url, env, cors);
            } catch (err) {
                return jsonResponse({ ok: false, error: String(err?.message || err) }, 500, cors);
            }
        }

        if (url.pathname === "/api/mailbox/media/multipart" && (request.method === "POST" || request.method === "PUT")) {
            if (!checkRateLimit(EDGE_RATE_LIMITS, `mediamp:${clientIp}`, 240)) {
                return jsonResponse({ ok: false, error: "rate_limited" }, 429, cors);
            }
            try {
                return await handleMultipartMediaUpload(request, url, env, cors);
            } catch (err) {
                return jsonResponse({ ok: false, error: String(err?.message || err) }, 500, cors);
            }
        }

        if (url.pathname.startsWith("/api/mailbox")) {
            if (request.method === "POST" && url.pathname === "/api/mailbox/transcribe") {
                if (!checkRateLimit(EDGE_RATE_LIMITS, `transcribe:${clientIp}`, 20)) {
                    return jsonResponse({ ok: false, error: "rate_limited" }, 429, cors);
                }
                const access = await checkInteractiveAccess(request, url, env);
                if (!access.allowed) {
                    return jsonResponse({ ok: false, error: access.error || "unauthorized", accessCodeRequired: true }, access.status || 401, cors);
                }
                try {
                    const ctype = (request.headers.get("content-type") || "").toLowerCase();
                    let result;
                    if (ctype.includes("application/json")) {
                        const body = await request.json().catch(() => ({}));
                        result = await transcribeAudioFast(env?.AI, { audioBase64: body.audioBase64 });
                    } else {
                        const ab = await request.arrayBuffer();
                        result = await transcribeAudioFast(env?.AI, {
                            rawBytes: new Uint8Array(ab),
                            contentType: ctype || "audio/webm"
                        });
                    }
                    return jsonResponse({ ok: true, text: result.text, model: result.model }, 200, cors);
                } catch (err) {
                    return jsonResponse({
                        ok: false,
                        error: String(err && err.message ? err.message : err)
                    }, 500, cors);
                }
            }

            const stub = getMailboxStub(env);
            if (stub) {
                return stub.fetch(request);
            }
            return jsonResponse({ ok: false, error: "mailbox_binding_unavailable" }, 503, cors);
        }

        if (env && env.ASSETS) {
            let assetReq = request;
            const cleanPath = url.pathname.replace(/\/+$/, "") || "/";

            if (cleanPath === "/works" || cleanPath === "/showcase" || url.pathname === "/view/") {
                const targetUrl = new URL("/view" + url.search, url.origin);
                assetReq = new Request(targetUrl.toString(), request);
            } else if (url.pathname === "/studio/") {
                const targetUrl = new URL("/studio" + url.search, url.origin);
                assetReq = new Request(targetUrl.toString(), request);
            } else if (/^\/s\/[a-z0-9-]+$/i.test(cleanPath)) {
                const appId = cleanPath.slice(3);
                const targetUrl = new URL(`/apps/${appId}/` + url.search, url.origin);
                assetReq = new Request(targetUrl.toString(), request);
            }

            let assetResp = await env.ASSETS.fetch(assetReq);
            if ((assetResp.status === 307 || assetResp.status === 308) && cleanPath !== url.pathname) {
                const loc = assetResp.headers.get("Location");
                if (loc) {
                    assetResp = await env.ASSETS.fetch(new Request(new URL(loc, url.origin).toString(), request));
                }
            }
            if (url.pathname === "/version.json" || url.pathname === "/apps/manifest.json" || url.pathname.endsWith(".json")) {
                const headers = new Headers(assetResp.headers);
                headers.set("Cache-Control", "no-store, no-cache, must-revalidate");
                return new Response(assetResp.body, {
                    status: assetResp.status,
                    statusText: assetResp.statusText,
                    headers
                });
            }
            if (
                /^\/apps\/[^/]+\/(assets|vendor)\//.test(url.pathname) ||
                (/\.(js|mjs|css|webp|png|jpg|jpeg|mp3|mp4|woff2)$/i.test(url.pathname) && url.searchParams.has("v"))
            ) {
                const headers = new Headers(assetResp.headers);
                headers.set("Cache-Control", "public, max-age=604800, stale-while-revalidate=2592000");
                return new Response(assetResp.body, {
                    status: assetResp.status,
                    statusText: assetResp.statusText,
                    headers
                });
            }
            return assetResp;
        }

        return new Response("Not Found", { status: 404 });
    }
};
