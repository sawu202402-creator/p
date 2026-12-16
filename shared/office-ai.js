/**
 * shared/office-ai.js - P Studio 办公套件公共 SDK
 *
 * 提供：
 * 1. callOfficeAi(): 调用 /api/ai/chat 云端推理，自动共享工作台口令 (p_studio_access_code)，若需口令则内联弹窗验证；
 * 2. renderMarkdownHtml(): 安全、清爽的 GitHub 风格 Markdown 渲染器（支持各级标题、加粗、代码、引用、有序/无序列表、GFM 表格）；
 * 3. exportAsWordDoc() / exportAsMarkdown() / exportAsCsv() / copyTextToClipboard()：PC 日常办公一键导出 Word / MD / Excel-CSV；
 * 4. sendToStudioCollaborator(): 子应用一键将复杂需求与上下文转交右侧「AI 协作舱」唤醒 Antigravity 深度处理或定制新功能；
 * 5. initSubAppThemeSync(): 自动与主工作台同步浅色/深色主题。
 */

export const STORAGE_CODE_KEY = "p_studio_access_code";
export const STORAGE_THEME_KEY = "p_studio_theme";

export function initSubAppThemeSync() {
    const applyTheme = (theme) => {
        const next = theme === "dark" ? "dark" : "light";
        document.documentElement.dataset.theme = next;
    };

    try {
        const saved = localStorage.getItem(STORAGE_THEME_KEY);
        applyTheme(saved || "light");
    } catch (_) {
        applyTheme("light");
    }

    window.addEventListener("storage", (ev) => {
        if (ev.key === STORAGE_THEME_KEY) {
            applyTheme(ev.newValue || "light");
        }
    });

    window.addEventListener("message", (ev) => {
        if (ev.data && ev.data.type === "p-studio:theme") {
            applyTheme(ev.data.theme);
        }
    });
}

function getStoredPasscode() {
    try {
        return localStorage.getItem(STORAGE_CODE_KEY) || "";
    } catch (_) {
        return "";
    }
}

function setStoredPasscode(code) {
    try {
        if (code) localStorage.setItem(STORAGE_CODE_KEY, code);
        else localStorage.removeItem(STORAGE_CODE_KEY);
    } catch (_) {}
}

function promptInlinePasscodeModal() {
    return new Promise((resolve, reject) => {
        let overlay = document.getElementById("__pStudioInlinePasscodeModal");
        if (overlay) overlay.remove();

        overlay = document.createElement("div");
        overlay.id = "__pStudioInlinePasscodeModal";
        overlay.style.cssText = "position:fixed;inset:0;z-index:9999;background:rgba(15,23,42,0.48);backdrop-filter:blur(4px);display:flex;align-items:center;justify-content:center;padding:16px;";

        const card = document.createElement("div");
        card.style.cssText = "width:100%;max-width:400px;background:var(--surface,#fff);color:var(--text,#0f172a);border:1px solid var(--border,#e2e8f0);border-radius:14px;padding:22px;box-shadow:0 20px 45px rgba(15,23,42,0.2);font-family:inherit;";
        card.innerHTML = `
            <div style="font-size:16px;font-weight:700;margin-bottom:6px;">输入办公 AI 访问口令</div>
            <div style="font-size:13px;color:var(--text-secondary,#64748b);margin-bottom:14px;line-height:1.5;">当前工作台已开启互动保护。验证一次后本机将自动记住口令。</div>
            <form id="__pInlineCodeForm">
                <input id="__pInlineCodeInput" type="password" placeholder="请输入访问口令" style="width:100%;padding:9px 12px;border-radius:8px;border:1px solid var(--border-strong,#cbd5e1);background:var(--bg,#f8fafc);color:inherit;font-size:14px;margin-bottom:8px;outline:none;" />
                <div id="__pInlineCodeErr" style="color:#dc2626;font-size:12.5px;margin-bottom:10px;display:none;"></div>
                <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:6px;">
                    <button type="button" id="__pInlineCodeCancel" style="padding:7px 14px;border-radius:8px;border:1px solid var(--border,#e2e8f0);background:transparent;color:inherit;cursor:pointer;">取消</button>
                    <button type="submit" style="padding:7px 16px;border-radius:8px;border:none;background:#2563eb;color:#fff;font-weight:600;cursor:pointer;">验证并继续</button>
                </div>
            </form>
        `;
        overlay.appendChild(card);
        document.body.appendChild(overlay);

        const input = card.querySelector("#__pInlineCodeInput");
        const errEl = card.querySelector("#__pInlineCodeErr");
        const form = card.querySelector("#__pInlineCodeForm");
        const cancelBtn = card.querySelector("#__pInlineCodeCancel");

        setTimeout(() => input.focus(), 20);

        const cleanup = () => overlay.remove();
        cancelBtn.addEventListener("click", () => {
            cleanup();
            reject(new Error("已取消口令验证"));
        });

        form.addEventListener("submit", async (ev) => {
            ev.preventDefault();
            const val = (input.value || "").trim();
            if (!val) {
                errEl.textContent = "请输入访问口令";
                errEl.style.display = "block";
                return;
            }
            try {
                const r = await fetch("/api/mailbox/verify-code", {
                    method: "POST",
                    headers: { "Content-Type": "application/json" },
                    body: JSON.stringify({ accessCode: val })
                });
                const d = await r.json();
                if (!d.valid) {
                    errEl.textContent = "访问口令不正确，请重试";
                    errEl.style.display = "block";
                    input.select();
                    return;
                }
                setStoredPasscode(val);
                cleanup();
                resolve(val);
            } catch (_) {
                errEl.textContent = "网络异常，请稍后重试";
                errEl.style.display = "block";
            }
        });
    });
}

/**
 * 调用 P Studio 云端办公 AI 接口 (/api/ai/chat)
 */
export async function callOfficeAi({ task = "general", system = "", prompt = "", context = "", messages = null, maxTokens = 1600, temperature = 0.35 } = {}) {
    const doPost = (code) => fetch("/api/ai/chat", {
        method: "POST",
        headers: {
            "Content-Type": "application/json",
            ...(code ? { "X-Access-Code": code } : {})
        },
        body: JSON.stringify({ task, system, prompt, context, messages, maxTokens, temperature })
    });

    let res = await doPost(getStoredPasscode());
    if (res.status === 401) {
        const errData = await res.clone().json().catch(() => ({}));
        if (errData.accessCodeRequired) {
            setStoredPasscode("");
            const freshCode = await promptInlinePasscodeModal();
            res = await doPost(freshCode);
        }
    }

    const data = await res.json().catch(() => ({ ok: false, error: `HTTP ${res.status}` }));
    if (!res.ok || !data.ok) {
        throw new Error(data.error || `AI 服务暂时不可用 (${res.status})`);
    }
    return data;
}

export function escapeHtml(raw) {
    return String(raw ?? "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
}

function formatInlineMd(escapedLine) {
    return escapedLine
        .replace(/`([^`]+)`/g, "<code>$1</code>")
        .replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>")
        .replace(/\*([^*]+)\*/g, "<em>$1</em>");
}

/**
 * 安全、轻量 GFM Markdown 转 HTML（支持标题、列表、表格、引用、代码块）
 */
export function renderMarkdownHtml(markdown) {
    const src = String(markdown || "").replace(/\r\n/g, "\n").trim();
    if (!src) return "";

    const lines = src.split("\n");
    const html = [];
    let inCode = false;
    let codeBuf = [];
    let listType = "";
    let tableRows = [];

    const flushList = () => {
        if (listType) {
            html.push(`</${listType}>`);
            listType = "";
        }
    };

    const flushTable = () => {
        if (tableRows.length === 0) return;
        const parseRow = (line) => line.replace(/^\||\|$/g, "").split("|").map((c) => formatInlineMd(escapeHtml(c.trim())));
        const headerCells = parseRow(tableRows[0]);
        let startBody = 1;
        if (tableRows[1] && /^[\s|:-]+$/.test(tableRows[1])) {
            startBody = 2;
        }
        const thead = `<thead><tr>${headerCells.map((c) => `<th>${c}</th>`).join("")}</tr></thead>`;
        const bodyHtml = tableRows.slice(startBody).map((r) => `<tr>${parseRow(r).map((c) => `<td>${c}</td>`).join("")}</tr>`).join("");
        html.push(`<div class="md-table-wrap"><table>${thead}<tbody>${bodyHtml}</tbody></table></div>`);
        tableRows = [];
    };

    for (let i = 0; i < lines.length; i++) {
        const rawLine = lines[i];
        const trimmed = rawLine.trim();

        if (trimmed.startsWith("```")) {
            flushList();
            flushTable();
            if (!inCode) {
                inCode = true;
                codeBuf = [];
            } else {
                html.push(`<pre><code>${escapeHtml(codeBuf.join("\n"))}</code></pre>`);
                inCode = false;
            }
            continue;
        }

        if (inCode) {
            codeBuf.push(rawLine);
            continue;
        }

        if (trimmed.startsWith("|") && trimmed.endsWith("|") && trimmed.length > 2) {
            flushList();
            tableRows.push(trimmed);
            continue;
        } else {
            flushTable();
        }

        if (!trimmed) {
            flushList();
            continue;
        }

        if (/^---+$/.test(trimmed)) {
            flushList();
            html.push("<hr />");
            continue;
        }

        const hMatch = /^(#{1,4})\s+(.+)$/.exec(trimmed);
        if (hMatch) {
            flushList();
            const lv = hMatch[1].length;
            html.push(`<h${lv}>${formatInlineMd(escapeHtml(hMatch[2]))}</h${lv}>`);
            continue;
        }

        if (trimmed.startsWith(">")) {
            flushList();
            html.push(`<blockquote>${formatInlineMd(escapeHtml(trimmed.replace(/^>\s?/, "")))}</blockquote>`);
            continue;
        }

        const ulMatch = /^[-*•]\s+(.+)$/.exec(trimmed);
        if (ulMatch) {
            if (listType !== "ul") {
                flushList();
                listType = "ul";
                html.push("<ul>");
            }
            html.push(`<li>${formatInlineMd(escapeHtml(ulMatch[1]))}</li>`);
            continue;
        }

        const olMatch = /^\d+[.)、]\s*(.+)$/.exec(trimmed);
        if (olMatch) {
            if (listType !== "ol") {
                flushList();
                listType = "ol";
                html.push("<ol>");
            }
            html.push(`<li>${formatInlineMd(escapeHtml(olMatch[1]))}</li>`);
            continue;
        }

        flushList();
        html.push(`<p>${formatInlineMd(escapeHtml(trimmed))}</p>`);
    }

    flushList();
    flushTable();
    if (inCode) {
        html.push(`<pre><code>${escapeHtml(codeBuf.join("\n"))}</code></pre>`);
    }
    return html.join("\n");
}

function triggerBlobDownload(blob, fileName) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
}

/**
 * 导出为兼容 Microsoft Word / WPS 直接打开排版的 .doc 文档
 */
export function exportAsWordDoc(title, markdownText) {
    const bodyHtml = renderMarkdownHtml(markdownText);
    const safeTitle = (title || "办公文档输出").replace(/[/\\?%*:|"<>]/g, "_");
    const wordDoc = `<!DOCTYPE html>
<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" lang="zh-CN">
<head>
<meta charset="UTF-8" />
<title>${escapeHtml(safeTitle)}</title>
<style>
  body { font-family: "Microsoft YaHei", "PingFang SC", SimSun, sans-serif; font-size: 11pt; line-height: 1.7; color: #1e293b; }
  h1 { font-size: 18pt; color: #0f172a; border-bottom: 1.5pt solid #2563eb; padding-bottom: 6pt; }
  h2 { font-size: 14pt; color: #1e3a8a; margin-top: 14pt; }
  h3 { font-size: 12pt; color: #0f172a; margin-top: 10pt; }
  p, li { margin: 4pt 0; }
  table { border-collapse: collapse; width: 100%; margin: 10pt 0; }
  th, td { border: 1pt solid #cbd5e1; padding: 6pt 8pt; font-size: 10pt; text-align: left; }
  th { background-color: #f1f5f9; font-weight: bold; }
  blockquote { border-left: 3pt solid #2563eb; padding-left: 10pt; color: #475569; margin: 8pt 0; }
</style>
</head>
<body>
  <h1>${escapeHtml(title || "文档报告")}</h1>
  ${bodyHtml}
</body>
</html>`;
    const blob = new Blob(["\uFEFF" + wordDoc], { type: "application/msword;charset=utf-8" });
    triggerBlobDownload(blob, `${safeTitle}.doc`);
}

export function exportAsMarkdown(title, markdownText) {
    const safeTitle = (title || "办公输出").replace(/[/\\?%*:|"<>]/g, "_");
    const blob = new Blob([markdownText], { type: "text/markdown;charset=utf-8" });
    triggerBlobDownload(blob, `${safeTitle}.md`);
}

export function exportAsCsv(title, headers, rows) {
    const safeTitle = (title || "数据汇总").replace(/[/\\?%*:|"<>]/g, "_");
    const esc = (v) => {
        const s = String(v ?? "");
        if (/[",\r\n]/.test(s)) return `"${s.replace(/"/g, '""')}"`;
        return s;
    };
    const lines = [
        headers.map(esc).join(","),
        ...rows.map((r) => headers.map((h) => esc(Array.isArray(r) ? r[headers.indexOf(h)] : r[h])).join(","))
    ];
    // UTF-8 BOM so Windows Excel opens Chinese characters with zero mojibake
    const blob = new Blob(["\uFEFF" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
    triggerBlobDownload(blob, `${safeTitle}.csv`);
}

export async function copyTextToClipboard(text) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(text);
        return true;
    }
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.appendChild(ta);
    ta.select();
    document.execCommand("copy");
    ta.remove();
    return true;
}

/**
 * 一键联动主工作台右侧「AI 协作舱」（向你 / Antigravity 提定制需求或深度处理诉求）
 */
export function sendToStudioCollaborator({ appId = "", promptText = "" } = {}) {
    if (window.parent && window.parent !== window) {
        window.parent.postMessage({
            type: "p-studio:collaborate",
            appId,
            promptText
        }, "*");
        return true;
    }
    const targetUrl = `/?collab=1${appId ? `&app=${encodeURIComponent(appId)}` : ""}#app=${encodeURIComponent(appId)}`;
    window.open(targetUrl, "_blank", "noopener");
    return false;
}
