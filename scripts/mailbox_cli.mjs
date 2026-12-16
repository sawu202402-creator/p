#!/usr/bin/env node
/**
 * scripts/mailbox_cli.mjs - P Studio 本地办公协作信箱 CLI & 零 Token 哨兵
 *
 * 核心能力：
 *   1. 配置线上地址与可选管理密钥：
 *      node scripts/mailbox_cli.mjs set-url https://p.52shuxue.cc
 *      node scripts/mailbox_cli.mjs set-token <STUDIO_ADMIN_TOKEN>
 *   2. 管理网页对话框互动口令（无需重部署即可生效）：
 *      node scripts/mailbox_cli.mjs passcode [status | set <口令> | clear]
 *   3. 查看或切换值守状态：
 *      node scripts/mailbox_cli.mjs guard [status | on | off]
 *   4. 拉取需求消息并自动下载办公文档(.docx/.xlsx/.pdf/.csv)/图片/视频到本地 .mailbox-cache/：
 *      node scripts/mailbox_cli.mjs pull [--pending] [--download] [--url https://...]
 *   5. 零 Token WebSocket 实时守候（支持「提交执行」秒级唤醒 + 连发防抖 + 上传中防打断 + 自动下载附件）：
 *      node scripts/mailbox_cli.mjs watch [--exit-on-guard-off] [--debounce-sec 35] [--test-connect]
 *   6. 发送正式交付回信：
 *      node scripts/mailbox_cli.mjs reply --to <msgId1,msgId2> [--all-pending] [--app <appId>] [--badge "已交付上线"] --text "回信说明..."
 *   7. 标记纯咨询/闲聊消息已阅：
 *      node scripts/mailbox_cli.mjs mark-read --id <msgId1,msgId2>
 */
import fs from "node:fs";
import path from "node:path";

const ROOT = path.resolve(import.meta.dirname, "..");
const CONFIG_FILE = path.join(ROOT, ".mailbox-config.json");
const CACHE_DIR = path.join(ROOT, ".mailbox-cache");

function loadConfig() {
    try {
        if (fs.existsSync(CONFIG_FILE)) {
            return JSON.parse(fs.readFileSync(CONFIG_FILE, "utf8"));
        }
    } catch (_) {}
    return { baseUrl: "https://p.52shuxue.cc" };
}

function saveConfig(cfg) {
    fs.writeFileSync(CONFIG_FILE, JSON.stringify(cfg, null, 2) + "\n", "utf8");
}

function parseArgs(argv) {
    const out = { _: [] };
    for (let i = 0; i < argv.length; i++) {
        const a = argv[i];
        if (a.startsWith("--")) {
            const key = a.slice(2);
            const next = argv[i + 1];
            if (next && !next.startsWith("--")) {
                out[key] = next;
                i++;
            } else {
                out[key] = true;
            }
        } else {
            out._.push(a);
        }
    }
    return out;
}

function normalizeUrl(u) {
    if (!u) return "";
    let s = String(u).trim().replace(/\/+$/, "");
    if (!/^https?:\/\//i.test(s)) s = "https://" + s;
    return s;
}

function requireBaseUrl(args) {
    const cfg = loadConfig();
    const baseUrl = normalizeUrl(args.url || process.env.MAILBOX_URL || cfg.baseUrl);
    if (!baseUrl) {
        console.error("❌ 尚未配置线上工作台网址！请先运行：\n   node scripts/mailbox_cli.mjs set-url https://p.52shuxue.cc");
        process.exit(1);
    }
    return baseUrl;
}

function getAdminToken(args) {
    const cfg = loadConfig();
    return String(args.token || process.env.STUDIO_ADMIN_TOKEN || cfg.adminToken || "").trim();
}

function buildAuthHeaders(args, extra = {}) {
    const token = getAdminToken(args);
    const headers = { ...extra };
    if (token) {
        headers.Authorization = `Bearer ${token}`;
        headers["X-Admin-Token"] = token;
    }
    return headers;
}

function sanitizeLocalName(name) {
    return String(name || "attachment")
        .replace(/[/\\?%*:|"<>]/g, "_")
        .replace(/\s+/g, "_")
        .slice(0, 100);
}

function formatBytes(bytes) {
    const b = Number(bytes) || 0;
    if (b < 1024) return `${b} B`;
    if (b < 1024 * 1024) return `${(b / 1024).toFixed(1)} KB`;
    return `${(b / (1024 * 1024)).toFixed(2)} MB`;
}

async function downloadAttachmentsForMessages(messages, baseUrl, args = {}) {
    const localMap = new Map();
    for (const msg of messages) {
        const atts = Array.isArray(msg.attachments) ? msg.attachments : [];
        if (atts.length === 0) continue;

        const msgDir = path.join(CACHE_DIR, sanitizeLocalName(msg.id));
        fs.mkdirSync(msgDir, { recursive: true });

        for (let i = 0; i < atts.length; i++) {
            const att = atts[i];
            const rawUrl = String(att.url || "");
            if (!rawUrl) continue;
            const fullUrl = /^https?:\/\//i.test(rawUrl) ? rawUrl : `${baseUrl}${rawUrl.startsWith("/") ? "" : "/"}${rawUrl}`;
            const fileName = `${String(i + 1).padStart(2, "0")}_${sanitizeLocalName(att.name || path.basename(rawUrl))}`;
            const destPath = path.join(msgDir, fileName);

            try {
                if (fs.existsSync(destPath)) {
                    const st = fs.statSync(destPath);
                    if (st.size > 0 && (!att.size || st.size === Number(att.size))) {
                        localMap.set(`${msg.id}:${i}`, destPath);
                        continue;
                    }
                }
                const resp = await fetch(fullUrl, {
                    headers: buildAuthHeaders(args)
                });
                if (!resp.ok) {
                    console.warn(`   ⚠️ 下载附件失败 (${resp.status}): ${fullUrl}`);
                    continue;
                }
                const ab = await resp.arrayBuffer();
                fs.writeFileSync(destPath, Buffer.from(ab));
                localMap.set(`${msg.id}:${i}`, destPath);
            } catch (err) {
                console.warn(`   ⚠️ 下载附件异常 (${att.name}):`, err.message || err);
            }
        }
    }
    return localMap;
}

function formatMessagesOutput(messages, localMap = new Map()) {
    for (const m of messages) {
        const statusLabel = m.status === "fulfilled"
            ? "✅[已交付]"
            : (m.status === "read" ? "👀[已阅]" : (m.dispatched ? "🚀[已提交执行]" : "📝[待处理]"));
        const scope = m.appTitle || m.appId ? `项目:${m.appTitle || m.appId}` : "全局/新建工具或办公需求";
        console.log(`${statusLabel} [${m.createdStr || ""}] (${scope}) [ID: ${m.id}]`);
        console.log(`   需求内容: ${m.text}`);

        const atts = Array.isArray(m.attachments) ? m.attachments : [];
        if (atts.length > 0) {
            console.log(`   办公与媒体附件 (${atts.length}):`);
            for (let i = 0; i < atts.length; i++) {
                const a = atts[i];
                const dim = (a.width && a.height) ? ` ${a.width}x${a.height}` : "";
                const dur = a.duration ? ` ${a.duration}s` : "";
                const localPath = localMap.get(`${m.id}:${i}`);
                console.log(`     - [${a.kind || "file"}] ${a.name} (${formatBytes(a.size)}${dim}${dur})`);
                if (localPath) {
                    console.log(`       LOCAL_FILE: ${localPath}`);
                } else {
                    console.log(`       REMOTE_URL: ${a.url}`);
                }
            }
        }
        if (m.aiAckText) {
            console.log(`   云端回执: ${m.aiAckText}`);
        }
        console.log("");
    }
}

async function fetchMailboxSnapshot(baseUrl, args = {}) {
    const res = await fetch(`${baseUrl}/api/mailbox?t=${Date.now()}`, {
        headers: buildAuthHeaders(args, { Accept: "application/json", "Cache-Control": "no-store" })
    });
    if (!res.ok) {
        throw new Error(`HTTP ${res.status}: ${await res.text()}`);
    }
    const data = await res.json();
    const allMessages = Array.isArray(data.messages) ? data.messages : [];
    const pendingMessages = allMessages.filter((m) => !m.status || m.status === "pending");
    const dispatchedCount = pendingMessages.filter((m) => m.dispatched).length;
    const latestPendingAt = pendingMessages.reduce((mx, m) => Math.max(mx, Number(m.createdAt) || 0), 0);
    const replies = Array.isArray(data.replies) ? data.replies : [];

    return {
        allMessages,
        pendingMessages,
        pendingCount: pendingMessages.length,
        dispatchedCount,
        latestPendingAt,
        dispatchRequestedAt: Number(data.dispatchRequestedAt || 0),
        replies,
        presence: data.presence || null,
        guard: data.guard || null,
        accessCodeRequired: Boolean(data.accessCodeRequired),
        serverTime: Number(data.serverTime) || Date.now()
    };
}

async function cmdPull(args) {
    const baseUrl = requireBaseUrl(args);
    const snap = await fetchMailboxSnapshot(baseUrl, args);
    const onlyPending = Boolean(args.pending);
    const targetList = onlyPending ? snap.pendingMessages : snap.allMessages;
    const shouldDownload = Boolean(args.download || args.pending);

    console.log(`\n📡 P Studio 云端办公协作舱同步成功 (${baseUrl})`);
    console.log(`   总消息 ${snap.allMessages.length} 条 · 待处理 ${snap.pendingCount} 条 · 已交付回信 ${snap.replies.length} 封`);
    if (snap.guard) {
        console.log(`   协作值守: ${snap.guard.enabled ? "🟢 开启" : "🌙 休眠"} (来源: ${snap.guard.updatedBy || "default"})`);
    }
    console.log(`   互动口令: ${snap.accessCodeRequired ? "🔒 已启用对话框口令验证" : "🔓 未启用口令"}`);
    if (snap.presence) {
        const upStr = snap.presence.isUploading ? " · ⏳ 正在上传文件" : "";
        console.log(`   页面在线: ${snap.presence.isOnline ? `🟢 在线 (${snap.presence.activeCount || 1})${upStr}` : "⚪ 离线"}`);
    }
    console.log(`PENDING_COUNT=${snap.pendingCount}\n`);

    if (targetList.length === 0) {
        console.log(onlyPending ? "📭 当前没有待处理的新需求。" : "📭 当前暂无任何消息记录。");
        return;
    }

    let localMap = new Map();
    if (shouldDownload) {
        localMap = await downloadAttachmentsForMessages(targetList, baseUrl, args);
    }
    formatMessagesOutput(targetList, localMap);
}

async function cmdGuard(args) {
    const baseUrl = requireBaseUrl(args);
    const action = String(args._[1] || "status").trim().toLowerCase();

    if (action === "status" || action === "get") {
        const res = await fetch(`${baseUrl}/api/mailbox/guard?t=${Date.now()}`, {
            headers: buildAuthHeaders(args, { Accept: "application/json", "Cache-Control": "no-store" })
        });
        if (!res.ok) throw new Error(`HTTP ${res.status}: ${await res.text()}`);
        const data = await res.json();
        const enabled = Boolean(data.guard && data.guard.enabled);
        console.log(`协作值守状态: ${enabled ? "🟢 已开启" : "🌙 已休眠"} (来源: ${data.guard?.updatedBy || "default"})`);
        console.log(`在线会话: ${data.presence?.activeCount || 0} · 待处理需求: ${data.pendingCount || 0}`);
        console.log(`GUARD_ENABLED=${enabled}`);
        return;
    }

    let desired;
    if (["on", "1", "true", "start", "enable"].includes(action)) desired = true;
    else if (["off", "0", "false", "stop", "disable"].includes(action)) desired = false;
    else {
        console.error(`❌ 未知 guard 操作 "${action}"，请使用: status | on | off`);
        process.exit(1);
    }

    const res = await fetch(`${baseUrl}/api/mailbox/guard`, {
        method: "POST",
        headers: buildAuthHeaders(args, { "Content-Type": "application/json" }),
        body: JSON.stringify({ enabled: desired, updatedBy: "antigravity" })
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}: ${await res.text()}`);
    const data = await res.json();
    const enabled = Boolean(data.guard && data.guard.enabled);
    console.log(enabled ? `🟢 已开启 P Studio 云端协作值守 (${baseUrl})` : `🌙 已关闭协作值守，进入静默休眠 (${baseUrl})`);
    console.log(`GUARD_ENABLED=${enabled}`);
}

async function cmdPasscode(args) {
    const baseUrl = requireBaseUrl(args);
    const sub = String(args._[1] || "status").trim().toLowerCase();

    if (sub === "status" || sub === "get") {
        const res = await fetch(`${baseUrl}/api/mailbox/passcode?t=${Date.now()}`, {
            headers: buildAuthHeaders(args, { Accept: "application/json" })
        });
        if (!res.ok) throw new Error(`HTTP ${res.status}: ${await res.text()}`);
        const data = await res.json();
        console.log(`互动口令状态: ${data.accessCodeRequired ? "🔒 已启用" : "🔓 未设置"} (配置源: ${data.source || "none"})`);
        return;
    }

    if (sub === "clear" || sub === "off") {
        const res = await fetch(`${baseUrl}/api/mailbox/passcode`, {
            method: "POST",
            headers: buildAuthHeaders(args, { "Content-Type": "application/json" }),
            body: JSON.stringify({ action: "clear" })
        });
        if (!res.ok) throw new Error(`HTTP ${res.status}: ${await res.text()}`);
        console.log(`🔓 已清除互动访问口令 (${baseUrl})`);
        return;
    }

    if (sub === "set") {
        const code = String(args._[2] || args.code || "").trim();
        if (!code) {
            console.error("❌ 请提供要设置的口令，例如: node scripts/mailbox_cli.mjs passcode set <口令>");
            process.exit(1);
        }
        const res = await fetch(`${baseUrl}/api/mailbox/passcode`, {
            method: "POST",
            headers: buildAuthHeaders(args, { "Content-Type": "application/json" }),
            body: JSON.stringify({ action: "set", code })
        });
        if (!res.ok) throw new Error(`HTTP ${res.status}: ${await res.text()}`);
        console.log(`🔒 已更新云端互动访问口令！网页端调用 AI、发送需求或上传办公文件时将自动弹出对话框验证 (${baseUrl})`);
        return;
    }

    console.error(`❌ 未知 passcode 子命令 "${sub}"，请使用: status | set <口令> | clear`);
    process.exit(1);
}

async function wakeAntigravityWithPending(pendingMessages, baseUrl, args, triggerReason) {
    console.log(`\n🔔 [NEW_REQUEST_READY] 收到新的协作需求 (${triggerReason}) -> ${baseUrl}`);
    console.log(`PENDING_COUNT=${pendingMessages.length}\n`);
    const localMap = await downloadAttachmentsForMessages(pendingMessages, baseUrl, args);
    formatMessagesOutput(pendingMessages, localMap);
    console.log("[ACTION] 请先读取上方所有 LOCAL_FILE 文档/表格/图片/视频附件，再按 GEMINI.md 规范完成深度分析或开发、自检、部署与回信。");
    process.exit(0);
}

function isSnapReadyToWake(snap, debounceSec) {
    if (!snap || snap.pendingCount <= 0) return { ready: false };
    if (snap.presence?.isUploading) {
        return { ready: false, waitMs: 5000, reason: "uploading_in_progress" };
    }
    const dispatchedExplicit =
        snap.dispatchedCount > 0 ||
        (snap.dispatchRequestedAt > 0 && snap.dispatchRequestedAt >= snap.latestPendingAt);
    if (dispatchedExplicit) {
        return { ready: true, reason: "用户已点击「提交执行」" };
    }
    const serverNow = Number(snap.serverTime) || Date.now();
    const quietSec = snap.latestPendingAt > 0
        ? Math.max(0, (serverNow - snap.latestPendingAt) / 1000)
        : debounceSec;
    if (quietSec >= debounceSec) {
        return { ready: true, reason: `连续输入静默满 ${Math.round(quietSec)}s 自动触发` };
    }
    const remainMs = Math.max(1500, Math.ceil((debounceSec - quietSec) * 1000));
    return { ready: false, waitMs: remainMs, reason: "debouncing" };
}

async function cmdWatch(args) {
    const baseUrl = requireBaseUrl(args);
    const exitOnGuardOff = Boolean(args["exit-on-guard-off"]);
    const testConnect = Boolean(args["test-connect"]);
    const debounceSec = Math.max(0, Number(args["debounce-sec"] ?? 35));
    const onlinePollMs = Math.max(6, Number(args["online-poll"]) || 15) * 1000;
    const token = getAdminToken(args);

    let wsUrl = baseUrl.replace(/^https:\/\//i, "wss://").replace(/^http:\/\//i, "ws://") + "/api/mailbox/ws";
    if (token) {
        wsUrl += `?token=${encodeURIComponent(token)}`;
    }

    let ws = null;
    let pingTimer = null;
    let onlinePollTimer = null;
    let debounceTimer = null;
    let reconnectTimer = null;
    let connectTimeout = null;
    let guardEnabled = false;
    let clientOnline = false;
    let backoffMs = 5000;
    let finished = false;

    function clearTimers() {
        if (pingTimer) { clearInterval(pingTimer); pingTimer = null; }
        if (onlinePollTimer) { clearInterval(onlinePollTimer); onlinePollTimer = null; }
        if (debounceTimer) { clearTimeout(debounceTimer); debounceTimer = null; }
        if (connectTimeout) { clearTimeout(connectTimeout); connectTimeout = null; }
    }

    function shutdownAndExit(code = 0) {
        if (finished) return;
        finished = true;
        clearTimers();
        if (reconnectTimer) { clearTimeout(reconnectTimer); reconnectTimer = null; }
        try { if (ws) ws.close(1000, "done"); } catch (_) {}
        process.exit(code);
    }

    async function evaluateSnapshotAndMaybeWake(incomingSnap) {
        if (finished || !incomingSnap) return;
        if (incomingSnap.guard && typeof incomingSnap.guard.enabled === "boolean") {
            guardEnabled = incomingSnap.guard.enabled;
            if (exitOnGuardOff && !guardEnabled) {
                console.log("🌙 [GUARD_OFF] 协作值守已关闭，本地哨兵自动退出。");
                shutdownAndExit(0);
                return;
            }
        }
        if (incomingSnap.presence) {
            clientOnline = Boolean(incomingSnap.presence.isOnline);
        }
        refreshOnlineSafetyPoll();

        const check = isSnapReadyToWake(incomingSnap, debounceSec);
        if (check.ready) {
            let freshPending = incomingSnap.pendingMessages;
            try {
                const latest = await fetchMailboxSnapshot(baseUrl, args);
                freshPending = latest.pendingMessages;
            } catch (_) {}
            if (!Array.isArray(freshPending) || freshPending.length === 0) {
                return;
            }
            finished = true;
            clearTimers();
            try { if (ws) ws.close(1000, "wake"); } catch (_) {}
            await wakeAntigravityWithPending(freshPending, baseUrl, args, check.reason);
            return;
        }

        if (debounceTimer) {
            clearTimeout(debounceTimer);
            debounceTimer = null;
        }
        if (incomingSnap.pendingCount > 0 && check.waitMs) {
            debounceTimer = setTimeout(async () => {
                debounceTimer = null;
                if (finished) return;
                try {
                    const fresh = await fetchMailboxSnapshot(baseUrl, args);
                    await evaluateSnapshotAndMaybeWake(fresh);
                } catch (_) {}
            }, check.waitMs);
        }
    }

    function refreshOnlineSafetyPoll() {
        const shouldPoll = !testConnect && guardEnabled && clientOnline;
        if (shouldPoll && !onlinePollTimer) {
            onlinePollTimer = setInterval(async () => {
                if (finished) return;
                try {
                    const snap = await fetchMailboxSnapshot(baseUrl, args);
                    await evaluateSnapshotAndMaybeWake(snap);
                } catch (_) {}
            }, onlinePollMs);
        } else if (!shouldPoll && onlinePollTimer) {
            clearInterval(onlinePollTimer);
            onlinePollTimer = null;
        }
    }

    if (!testConnect) {
        try {
            const initSnap = await fetchMailboxSnapshot(baseUrl, args);
            await evaluateSnapshotAndMaybeWake(initSnap);
        } catch (err) {
            console.warn("⚠️ 初始同步暂未就绪，继续连接 WebSocket:", err.message || err);
        }
    }

    function connectWs() {
        if (finished) return;
        try {
            ws = new WebSocket(wsUrl);
        } catch (err) {
            if (testConnect) {
                console.error("❌ WebSocket 初始化失败:", err.message || err);
                shutdownAndExit(1);
            }
            scheduleReconnect();
            return;
        }

        if (testConnect) {
            connectTimeout = setTimeout(() => {
                console.error("❌ WebSocket 握手超时（未收到 hello）");
                shutdownAndExit(1);
            }, 10000);
        }

        ws.addEventListener("open", () => {
            backoffMs = 5000;
            if (pingTimer) clearInterval(pingTimer);
            pingTimer = setInterval(() => {
                try {
                    if (ws && ws.readyState === WebSocket.OPEN) ws.send("ping");
                } catch (_) {}
            }, 45000);
        });

        ws.addEventListener("message", async (ev) => {
            if (finished) return;
            const raw = typeof ev.data === "string" ? ev.data : "";
            if (!raw || raw === "pong") return;
            let msg;
            try { msg = JSON.parse(raw); } catch (_) { return; }

            if (testConnect && msg.type === "hello") {
                const gOn = Boolean(msg.guard && msg.guard.enabled);
                const pOn = Boolean(msg.presence && msg.presence.isOnline);
                const pCnt = Number(msg.pendingCount || 0);
                console.log(`WS_OK guardEnabled=${gOn} isOnline=${pOn} pendingCount=${pCnt}`);
                shutdownAndExit(0);
                return;
            }

            await evaluateSnapshotAndMaybeWake(msg);
        });

        ws.addEventListener("close", () => {
            clearTimers();
            if (finished) return;
            if (testConnect) {
                console.error("❌ WebSocket 连接被关闭");
                shutdownAndExit(1);
                return;
            }
            scheduleReconnect();
        });

        ws.addEventListener("error", () => {
            if (testConnect) {
                console.error("❌ WebSocket 连接失败");
                shutdownAndExit(1);
            }
        });
    }

    function scheduleReconnect() {
        if (finished || reconnectTimer) return;
        const waitMs = backoffMs;
        backoffMs = Math.min(60000, backoffMs * 2);
        reconnectTimer = setTimeout(async () => {
            reconnectTimer = null;
            if (finished) return;
            try {
                const snap = await fetchMailboxSnapshot(baseUrl, args);
                await evaluateSnapshotAndMaybeWake(snap);
            } catch (_) {}
            connectWs();
        }, waitMs);
    }

    connectWs();
}

async function cmdReply(args) {
    const text = String(args.text || "").trim();
    if (!text) {
        console.error('❌ 请提供 --text "交付回信内容"');
        process.exit(1);
    }
    const baseUrl = requireBaseUrl(args);
    const payload = {
        replyToId: String(args.to || "").trim(),
        fulfillAllPending: Boolean(args["all-pending"]),
        senderName: String(args.sender || "P Studio AI").trim(),
        badgeTitle: String(args.badge || "已交付上线").trim(),
        appId: String(args.app || "").trim(),
        appUrl: String(args["app-url"] || "").trim(),
        text
    };

    const res = await fetch(`${baseUrl}/api/mailbox/reply`, {
        method: "POST",
        headers: buildAuthHeaders(args, { "Content-Type": "application/json" }),
        body: JSON.stringify(payload)
    });
    if (!res.ok) {
        throw new Error(`HTTP ${res.status}: ${await res.text()}`);
    }
    console.log(`✅ 已推送交付回信至 P Studio (${baseUrl})`);
}

async function cmdMarkRead(args) {
    const rawIds = String(args.id || args.ids || "").trim();
    if (!rawIds) {
        console.error("❌ 请提供 --id <msgId1,msgId2>");
        process.exit(1);
    }
    const baseUrl = requireBaseUrl(args);
    const ids = rawIds.split(",").map((s) => s.trim()).filter(Boolean);
    const res = await fetch(`${baseUrl}/api/mailbox/status`, {
        method: "POST",
        headers: buildAuthHeaders(args, { "Content-Type": "application/json" }),
        body: JSON.stringify({ ids, status: "read" })
    });
    if (!res.ok) {
        throw new Error(`HTTP ${res.status}: ${await res.text()}`);
    }
    console.log(`✅ 已将 ${ids.length} 条消息标记为已阅`);
}

async function main() {
    const args = parseArgs(process.argv.slice(2));
    const cmd = String(args._[0] || "pull").toLowerCase();

    if (cmd === "set-url") {
        const u = normalizeUrl(args._[1] || args.url);
        if (!u) {
            console.error("❌ 请提供网址，例如: node scripts/mailbox_cli.mjs set-url https://p.52shuxue.cc");
            process.exit(1);
        }
        const cfg = loadConfig();
        saveConfig({ ...cfg, baseUrl: u });
        console.log(`✅ 已绑定 P Studio 线上地址: ${u}`);
        return;
    }

    if (cmd === "set-token") {
        const t = String(args._[1] || args.token || "").trim();
        const cfg = loadConfig();
        if (!t) {
            delete cfg.adminToken;
            saveConfig(cfg);
            console.log("🔓 已清除本地保存的 STUDIO_ADMIN_TOKEN");
        } else {
            saveConfig({ ...cfg, adminToken: t });
            console.log("🔑 已保存 STUDIO_ADMIN_TOKEN 到 .mailbox-config.json");
        }
        return;
    }

    if (cmd === "pull") return await cmdPull(args);
    if (cmd === "guard") return await cmdGuard(args);
    if (cmd === "passcode") return await cmdPasscode(args);
    if (cmd === "watch") return await cmdWatch(args);
    if (cmd === "reply") return await cmdReply(args);
    if (cmd === "mark-read" || cmd === "read") return await cmdMarkRead(args);

    console.error(`❌ 未知子命令: "${cmd}"\n支持命令: pull | watch | guard | passcode | reply | mark-read | set-url | set-token`);
    process.exit(1);
}

main().catch((err) => {
    console.error("❌ 执行失败:", err.message || err);
    process.exit(1);
});
