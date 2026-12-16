/**
 * shared/collaborator.js - P Studio PC 办公多模态 AI 协作舱前端控制器
 *
 * 功能：
 * 1. 支持文字、语音转文字、Ctrl+V 剪贴板粘贴截图、拖拽上传办公文档 (.docx/.xlsx/.csv/.pdf/.pptx) 与图片/大视频（>20MB 自动走 R2 分片上传）；
 * 2. 按需弹出对话框验证访问口令（p_studio_access_code，与三大办公应用共享口令，验证一次全局生效）；
 * 3. 支持 PC 宽屏侧栏展开 (430px <-> 580px)、多条需求暂存补充 + 一键「提交执行」唤醒本地 Antigravity；
 * 4. 内置办公文档格式徽标下载卡片、图片高清灯箱与支持拖动进度条的 HTML5 视频播放器。
 */

const DIRECT_UPLOAD_THRESHOLD = 20 * 1024 * 1024;
const STORAGE_CODE_KEY = "p_studio_access_code";
const STORAGE_SESSION_KEY = "p_studio_session_id";
const STORAGE_SEEN_REPLY_KEY = "p_studio_seen_reply_at";

function getOrCreateSessionId() {
    try {
        let sid = localStorage.getItem(STORAGE_SESSION_KEY);
        if (!sid) {
            sid = `sess_${Date.now()}_${Math.random().toString(36).slice(2, 9)}`;
            localStorage.setItem(STORAGE_SESSION_KEY, sid);
        }
        return sid;
    } catch (_) {
        return `sess_${Date.now()}`;
    }
}

function formatBytes(bytes) {
    const b = Number(bytes) || 0;
    if (b < 1024) return `${b} B`;
    if (b < 1024 * 1024) return `${(b / 1024).toFixed(1)} KB`;
    if (b < 1024 * 1024 * 1024) return `${(b / (1024 * 1024)).toFixed(1)} MB`;
    return `${(b / (1024 * 1024 * 1024)).toFixed(2)} GB`;
}

function formatDuration(sec) {
    const s = Math.round(Number(sec) || 0);
    if (s <= 0) return "";
    const m = Math.floor(s / 60);
    const r = s % 60;
    return `${m}:${String(r).padStart(2, "0")}`;
}

function getOfficeBadgeLabel(fileName, mime = "") {
    const ext = (String(fileName || "").split(".").pop() || "").toLowerCase();
    const map = {
        docx: "WORD",
        doc: "WORD",
        xlsx: "EXCEL",
        xls: "EXCEL",
        csv: "CSV",
        tsv: "TSV",
        pdf: "PDF",
        pptx: "PPT",
        ppt: "PPT",
        md: "MD",
        txt: "TXT",
        json: "JSON",
        zip: "ZIP"
    };
    if (map[ext]) return map[ext];
    if (String(mime).startsWith("video/")) return "VIDEO";
    if (String(mime).startsWith("audio/")) return "AUDIO";
    return (ext.slice(0, 5) || "FILE").toUpperCase();
}

async function inspectLocalMediaFile(file) {
    const mime = (file.type || "").toLowerCase();
    if (mime.startsWith("image/") && mime !== "image/svg+xml") {
        return new Promise((resolve) => {
            const blobUrl = URL.createObjectURL(file);
            const img = new Image();
            const timer = setTimeout(() => {
                resolve({ width: 0, height: 0, duration: 0, previewUrl: blobUrl });
            }, 3000);
            img.onload = () => {
                clearTimeout(timer);
                resolve({
                    width: img.naturalWidth || 0,
                    height: img.naturalHeight || 0,
                    duration: 0,
                    previewUrl: blobUrl
                });
            };
            img.onerror = () => {
                clearTimeout(timer);
                resolve({ width: 0, height: 0, duration: 0, previewUrl: "" });
            };
            img.src = blobUrl;
        });
    }

    if (mime.startsWith("video/")) {
        return new Promise((resolve) => {
            const blobUrl = URL.createObjectURL(file);
            const video = document.createElement("video");
            video.preload = "metadata";
            video.muted = true;
            video.playsInline = true;
            const timer = setTimeout(() => {
                resolve({ width: 0, height: 0, duration: 0, previewUrl: "" });
            }, 4000);
            video.onloadedmetadata = () => {
                clearTimeout(timer);
                const meta = {
                    width: video.videoWidth || 0,
                    height: video.videoHeight || 0,
                    duration: Number.isFinite(video.duration) ? Math.round(video.duration * 10) / 10 : 0,
                    previewUrl: ""
                };
                URL.revokeObjectURL(blobUrl);
                resolve(meta);
            };
            video.onerror = () => {
                clearTimeout(timer);
                URL.revokeObjectURL(blobUrl);
                resolve({ width: 0, height: 0, duration: 0, previewUrl: "" });
            };
            video.src = blobUrl;
        });
    }

    return { width: 0, height: 0, duration: 0, previewUrl: "" };
}

function xhrUploadBinary({ url, method = "POST", headers = {}, body, onProgress }) {
    return new Promise((resolve, reject) => {
        const xhr = new XMLHttpRequest();
        xhr.open(method, url, true);
        for (const [k, v] of Object.entries(headers)) {
            if (v !== undefined && v !== null && v !== "") {
                xhr.setRequestHeader(k, String(v));
            }
        }
        if (xhr.upload && typeof onProgress === "function") {
            xhr.upload.onprogress = (ev) => {
                if (ev.lengthComputable) {
                    onProgress(ev.loaded, ev.total);
                }
            };
        }
        xhr.onload = () => {
            let parsed = null;
            try {
                parsed = JSON.parse(xhr.responseText || "{}");
            } catch (_) {
                parsed = { ok: false, error: `HTTP ${xhr.status}` };
            }
            resolve({ status: xhr.status, data: parsed });
        };
        xhr.onerror = () => reject(new Error("network_upload_failed"));
        xhr.onabort = () => reject(new Error("upload_aborted"));
        xhr.send(body);
    });
}

export class CollaboratorController {
    constructor({ getApps, getActiveContext, onOpenApp }) {
        this.getApps = getApps;
        this.getActiveContext = getActiveContext;
        this.onOpenApp = onOpenApp;

        this.sessionId = getOrCreateSessionId();
        this.isOpen = false;
        this.isWide = false;
        this.messages = [];
        this.replies = [];
        this.guard = { enabled: false, updatedBy: "default" };
        this.accessCodeRequired = false;
        this.accessCodeVerified = false;
        this.stagedItems = [];
        this.activeUploads = 0;

        this._pollTimer = null;
        this._presenceTimer = null;
        this._passcodeWaiters = [];
        this._mediaRecorder = null;
        this._recordChunks = [];
        this._isRecording = false;
        this._hasFullHistory = false;
        this._timelineWindowSize = 30;
        this._lastTimelineSig = "";
        this._summaryPendingUndispatched = -1;
        this._summaryReplyTimestamps = [];

        this._bindElements();
        this._bindEvents();
    }

    _bindElements() {
        this.appRoot = document.getElementById("studioApp");
        this.panel = document.getElementById("collabPanel");
        this.toggleBtn = document.getElementById("collabToggleBtn");
        this.expandBtn = document.getElementById("expandCollabBtn");
        this.closeBtn = document.getElementById("closeCollabBtn");
        this.refreshBtn = document.getElementById("refreshMailboxBtn");
        this.unreadBadge = document.getElementById("collabUnreadBadge");
        this.syncHint = document.getElementById("collabSyncHint");

        this.guardBtn = document.getElementById("guardToggleBtn");
        this.guardLabel = document.getElementById("guardToggleLabel");
        this.passcodeBtn = document.getElementById("passcodeBtn");

        this.targetSelect = document.getElementById("targetScopeSelect");
        this.dispatchBanner = document.getElementById("dispatchBanner");
        this.dispatchText = document.getElementById("dispatchPendingText");
        this.dispatchBtn = document.getElementById("dispatchNowBtn");

        this.timeline = document.getElementById("chatTimeline");
        this.stagingTray = document.getElementById("stagingTray");
        this.composer = document.getElementById("collabComposer");
        this.chatInput = document.getElementById("chatInput");
        this.fileInput = document.getElementById("mediaFileInput");
        this.attachBtn = document.getElementById("attachMediaBtn");
        this.voiceBtn = document.getElementById("voiceInputBtn");
        this.voiceBtnLabel = document.getElementById("voiceBtnLabel");
        this.sendBtn = document.getElementById("sendMsgBtn");
        this.dropOverlay = document.getElementById("dropZoneOverlay");

        this.passcodeModal = document.getElementById("passcodeModal");
        this.passcodeForm = document.getElementById("passcodeForm");
        this.passcodeInput = document.getElementById("passcodeInput");
        this.passcodeError = document.getElementById("passcodeErrorMsg");
        this.closePasscodeBtn = document.getElementById("closePasscodeModalBtn");
        this.cancelPasscodeBtn = document.getElementById("cancelPasscodeBtn");

        this.lightbox = document.getElementById("mediaLightbox");
        this.lightboxTitle = document.getElementById("lightboxTitle");
        this.lightboxBody = document.getElementById("lightboxBody");
        this.lightboxDownload = document.getElementById("lightboxDownloadLink");
        this.closeLightboxBtn = document.getElementById("closeLightboxBtn");
    }

    _bindEvents() {
        this.toggleBtn.addEventListener("click", () => {
            if (this.isOpen) this.close();
            else this.open();
        });
        if (this.expandBtn) {
            this.expandBtn.addEventListener("click", () => {
                this.isWide = !this.isWide;
                this.appRoot.dataset.collabWide = this.isWide ? "1" : "0";
            });
        }
        this.closeBtn.addEventListener("click", () => this.close());
        this.refreshBtn.addEventListener("click", () => this.syncNow({ forceFull: true }));

        this.guardBtn.addEventListener("click", () => this.toggleGuard());
        this.passcodeBtn.addEventListener("click", () => this.promptPasscodeDialog({ forceOpen: true }).catch(() => {}));

        this.attachBtn.addEventListener("click", () => this.fileInput.click());
        this.fileInput.addEventListener("change", () => {
            if (this.fileInput.files && this.fileInput.files.length > 0) {
                this.enqueueFiles(Array.from(this.fileInput.files));
                this.fileInput.value = "";
            }
        });

        window.addEventListener("paste", (ev) => {
            const items = ev.clipboardData?.items;
            if (!items) return;
            const files = [];
            for (const item of items) {
                if (item.kind === "file") {
                    const f = item.getAsFile();
                    if (f) files.push(f);
                }
            }
            if (files.length > 0) {
                ev.preventDefault();
                if (!this.isOpen) this.open();
                this.enqueueFiles(files);
            }
        });

        let dragDepth = 0;
        const bindDropTarget = (el) => {
            if (!el) return;
            el.addEventListener("dragenter", (ev) => {
                if (!ev.dataTransfer?.types?.includes("Files")) return;
                ev.preventDefault();
                dragDepth += 1;
                if (!this.isOpen) this.open();
                this.dropOverlay.classList.remove("is-hidden");
            });
            el.addEventListener("dragover", (ev) => {
                if (!ev.dataTransfer?.types?.includes("Files")) return;
                ev.preventDefault();
            });
            el.addEventListener("dragleave", () => {
                dragDepth = Math.max(0, dragDepth - 1);
                if (dragDepth === 0) this.dropOverlay.classList.add("is-hidden");
            });
            el.addEventListener("drop", (ev) => {
                ev.preventDefault();
                dragDepth = 0;
                this.dropOverlay.classList.add("is-hidden");
                const files = Array.from(ev.dataTransfer?.files || []);
                if (files.length > 0) {
                    if (!this.isOpen) this.open();
                    this.enqueueFiles(files);
                }
            });
        };
        bindDropTarget(this.panel);
        bindDropTarget(document.getElementById("workspaceHomeView"));

        this.chatInput.addEventListener("keydown", (ev) => {
            if (ev.key === "Enter" && !ev.shiftKey && !ev.isComposing) {
                ev.preventDefault();
                this.handleSend();
            }
        });

        this.composer.addEventListener("submit", (ev) => {
            ev.preventDefault();
            this.handleSend();
        });

        this.dispatchBtn.addEventListener("click", () => this.handleDispatch());
        this.voiceBtn.addEventListener("click", () => this.toggleVoiceRecording());

        this.passcodeForm.addEventListener("submit", (ev) => {
            ev.preventDefault();
            this._submitPasscodeDialog();
        });
        const cancelModal = () => this._cancelPasscodeDialog();
        this.closePasscodeBtn.addEventListener("click", cancelModal);
        this.cancelPasscodeBtn.addEventListener("click", cancelModal);

        this.closeLightboxBtn.addEventListener("click", () => this.closeLightbox());
        this.lightbox.addEventListener("click", (ev) => {
            if (ev.target === this.lightbox || ev.target === this.lightboxBody) {
                this.closeLightbox();
            }
        });

        document.addEventListener("keydown", (ev) => {
            if (ev.key === "Escape") {
                if (!this.lightbox.classList.contains("is-hidden")) this.closeLightbox();
                else if (!this.passcodeModal.classList.contains("is-hidden")) this._cancelPasscodeDialog();
            }
        });

        document.addEventListener("visibilitychange", () => {
            if (document.visibilityState === "visible" && (this.isOpen || this.guard.enabled)) {
                this.syncNow();
            }
        });
    }

    async init() {
        this.refreshTargetOptions();
        await this.syncNow();
        if (this.accessCodeRequired && this._getStoredCode()) {
            await this._verifyCodeSilently(this._getStoredCode());
        }
        this._refreshBackgroundTimers();
    }

    _getStoredCode() {
        try {
            return localStorage.getItem(STORAGE_CODE_KEY) || "";
        } catch (_) {
            return "";
        }
    }

    _setStoredCode(code) {
        try {
            if (code) localStorage.setItem(STORAGE_CODE_KEY, code);
            else localStorage.removeItem(STORAGE_CODE_KEY);
        } catch (_) {}
    }

    _buildHeaders(extra = {}) {
        const headers = { ...extra };
        const code = this._getStoredCode();
        if (code) {
            headers["X-Access-Code"] = code;
        }
        return headers;
    }

    async _verifyCodeSilently(code) {
        try {
            const res = await fetch("/api/mailbox/verify-code", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ accessCode: code })
            });
            const data = await res.json();
            this.accessCodeRequired = Boolean(data.accessCodeRequired);
            this.accessCodeVerified = Boolean(data.valid);
            if (!data.valid && data.accessCodeRequired) {
                this._setStoredCode("");
            }
            this._renderPasscodeButton();
            return this.accessCodeVerified;
        } catch (_) {
            return false;
        }
    }

    _renderPasscodeButton() {
        if (!this.accessCodeRequired) {
            this.passcodeBtn.classList.add("is-hidden");
            return;
        }
        this.passcodeBtn.classList.remove("is-hidden");
        this.passcodeBtn.classList.toggle("is-unlocked", this.accessCodeVerified);
        this.passcodeBtn.title = this.accessCodeVerified
            ? "访问口令已验证（点击可更换口令）"
            : "点击输入协作访问口令";
    }

    promptPasscodeDialog({ forceOpen = false } = {}) {
        if (!forceOpen && (!this.accessCodeRequired || (this.accessCodeVerified && this._getStoredCode()))) {
            return Promise.resolve(this._getStoredCode());
        }
        this.passcodeError.classList.add("is-hidden");
        this.passcodeInput.value = "";
        this.passcodeModal.classList.remove("is-hidden");
        setTimeout(() => this.passcodeInput.focus(), 30);

        return new Promise((resolve, reject) => {
            this._passcodeWaiters.push({ resolve, reject });
        });
    }

    async _submitPasscodeDialog() {
        const candidate = (this.passcodeInput.value || "").trim();
        if (!candidate) {
            this.passcodeError.textContent = "请输入访问口令";
            this.passcodeError.classList.remove("is-hidden");
            return;
        }
        try {
            const res = await fetch("/api/mailbox/verify-code", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ accessCode: candidate })
            });
            const data = await res.json();
            this.accessCodeRequired = Boolean(data.accessCodeRequired);
            if (!data.valid) {
                this.passcodeError.textContent = "访问口令不正确，请重新输入";
                this.passcodeError.classList.remove("is-hidden");
                this.passcodeInput.select();
                return;
            }
            this._setStoredCode(candidate);
            this.accessCodeVerified = true;
            this._renderPasscodeButton();
            this.passcodeModal.classList.add("is-hidden");
            const waiters = this._passcodeWaiters.splice(0);
            for (const w of waiters) w.resolve(candidate);
        } catch (_) {
            this.passcodeError.textContent = "网络请求失败，请稍后重试";
            this.passcodeError.classList.remove("is-hidden");
        }
    }

    _cancelPasscodeDialog() {
        this.passcodeModal.classList.add("is-hidden");
        const waiters = this._passcodeWaiters.splice(0);
        for (const w of waiters) w.reject(new Error("passcode_cancelled"));
    }

    async _fetchWithAccessRetry(url, initFactory) {
        if (this.accessCodeRequired && !this._getStoredCode()) {
            await this.promptPasscodeDialog();
        }
        let res = await fetch(url, initFactory(this._getStoredCode()));
        if (res.status === 401) {
            const errData = await res.clone().json().catch(() => ({}));
            if (errData.accessCodeRequired) {
                this.accessCodeRequired = true;
                this.accessCodeVerified = false;
                this._setStoredCode("");
                this._renderPasscodeButton();
                const freshCode = await this.promptPasscodeDialog({ forceOpen: true });
                res = await fetch(url, initFactory(freshCode));
            }
        }
        return res;
    }

    open({ focusInput = true, triggerUpload = false } = {}) {
        this.isOpen = true;
        this.panel.classList.remove("is-hidden");
        this.appRoot.dataset.collab = "open";
        this.refreshTargetOptions();
        if (this._hasFullHistory) {
            this._renderTimeline();
            this._markRepliesSeen();
        }
        this.syncNow({ forceFull: true });
        this._refreshBackgroundTimers();
        if (focusInput) {
            setTimeout(() => this.chatInput.focus(), 40);
        }
        if (triggerUpload) {
            this.fileInput.click();
        }
    }

    close() {
        this.isOpen = false;
        this.panel.classList.add("is-hidden");
        this.appRoot.dataset.collab = "closed";
        this._refreshBackgroundTimers();
    }

    refreshTargetOptions() {
        const apps = typeof this.getApps === "function" ? this.getApps() : [];
        const ctx = typeof this.getActiveContext === "function" ? this.getActiveContext() : { appId: "" };
        const prevVal = this.targetSelect.value;

        this.targetSelect.innerHTML = "";
        const globalOpt = document.createElement("option");
        globalOpt.value = "";
        globalOpt.textContent = "新建定制工具 / 综合办公处理";
        this.targetSelect.appendChild(globalOpt);

        for (const app of apps) {
            const opt = document.createElement("option");
            opt.value = app.id;
            opt.textContent = `关联工具：${app.title || app.id}`;
            this.targetSelect.appendChild(opt);
        }

        if (ctx.appId && apps.some((a) => a.id === ctx.appId)) {
            this.targetSelect.value = ctx.appId;
        } else if (prevVal && apps.some((a) => a.id === prevVal)) {
            this.targetSelect.value = prevVal;
        } else {
            this.targetSelect.value = "";
        }
    }

    _refreshBackgroundTimers() {
        if (this._pollTimer) {
            clearInterval(this._pollTimer);
            this._pollTimer = null;
        }
        if (this._presenceTimer) {
            clearInterval(this._presenceTimer);
            this._presenceTimer = null;
        }

        const shouldPoll = this.isOpen || this.guard.enabled;
        if (shouldPoll) {
            this._pollTimer = setInterval(() => {
                if (document.hidden) return;
                this.syncNow();
            }, 8000);
        }

        if (this.guard.enabled) {
            this._presenceTimer = setInterval(() => {
                if (document.hidden) return;
                this._sendPresenceHeartbeat();
            }, 30000);
        }
    }

    async _sendPresenceHeartbeat() {
        const ctx = typeof this.getActiveContext === "function" ? this.getActiveContext() : { appId: "", view: "workspace" };
        try {
            await fetch("/api/mailbox/presence", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    sessionId: this.sessionId,
                    active: !document.hidden,
                    appId: ctx.appId || "",
                    view: this.isOpen ? "collaborator" : (ctx.view || "workspace"),
                    uploading: this.activeUploads > 0
                })
            });
        } catch (_) {}
    }

    async syncNow({ forceFull = false } = {}) {
        try {
            const wantSummary = !this.isOpen && !forceFull;
            const url = wantSummary
                ? `/api/mailbox?summary=1&t=${Date.now()}`
                : `/api/mailbox?t=${Date.now()}`;
            const res = await fetch(url, { cache: "no-store" });
            if (!res.ok) return;
            const data = await res.json();
            if (!data || !data.ok) return;
            this._applyMailboxData(data);
        } catch (_) {
            this.syncHint.textContent = "连接重试中...";
        }
    }

    _applyMailboxData(data) {
        const isSummary = Boolean(data.summary);
        if (isSummary) {
            this._summaryPendingUndispatched = Number(data.pendingUndispatchedCount || 0);
            this._summaryReplyTimestamps = Array.isArray(data.replyTimestamps) ? data.replyTimestamps : [];
        } else {
            if (Array.isArray(data.messages)) this.messages = data.messages;
            if (Array.isArray(data.replies)) this.replies = data.replies;
            this._hasFullHistory = true;
            this._summaryPendingUndispatched = -1;
        }
        if (data.guard) {
            const prevGuard = this.guard.enabled;
            this.guard = data.guard;
            this._renderGuardPill();
            if (prevGuard !== this.guard.enabled) {
                this._refreshBackgroundTimers();
            }
        }
        if (typeof data.accessCodeRequired === "boolean") {
            this.accessCodeRequired = data.accessCodeRequired;
            this._renderPasscodeButton();
        }
        this.syncHint.textContent = this.guard.enabled ? "在线协作已开启" : "云端已同步";
        this._renderDispatchBanner();
        if (!isSummary && this.isOpen) {
            this._renderTimeline();
        } else if (!isSummary) {
            this._lastTimelineSig = "";
        }
        this._updateUnreadBadge();
    }

    _renderGuardPill() {
        const on = Boolean(this.guard && this.guard.enabled);
        this.guardBtn.setAttribute("aria-pressed", on ? "true" : "false");
        this.guardLabel.textContent = on ? "在线协作中" : "协作休眠";
    }

    async toggleGuard() {
        const desired = !this.guard.enabled;
        const ctx = typeof this.getActiveContext === "function" ? this.getActiveContext() : { appId: "", view: "workspace" };
        try {
            const res = await this._fetchWithAccessRetry("/api/mailbox/guard", (code) => ({
                method: "POST",
                headers: {
                    "Content-Type": "application/json",
                    ...(code ? { "X-Access-Code": code } : {})
                },
                body: JSON.stringify({
                    enabled: desired,
                    updatedBy: "web",
                    sessionId: this.sessionId,
                    appId: ctx.appId || "",
                    view: ctx.view || "workspace"
                })
            }));
            const data = await res.json();
            if (data && data.ok && data.guard) {
                this.guard = data.guard;
                this._renderGuardPill();
                this._refreshBackgroundTimers();
            }
        } catch (_) {}
    }

    _renderDispatchBanner() {
        const count = this._summaryPendingUndispatched >= 0
            ? this._summaryPendingUndispatched
            : this.messages.filter((m) => (!m.status || m.status === "pending") && !m.dispatched).length;
        if (count === 0) {
            this.dispatchBanner.classList.add("is-hidden");
            return;
        }
        this.dispatchText.textContent = `已暂存 ${count} 条需求，可继续补充文档或说明，确认后点右侧立即执行`;
        this.dispatchBanner.classList.remove("is-hidden");
    }

    _markRepliesSeen() {
        const latestFromReplies = this.replies.reduce((mx, r) => Math.max(mx, Number(r.createdAt) || 0), 0);
        const latestFromSummary = (this._summaryReplyTimestamps || []).reduce((mx, ts) => Math.max(mx, Number(ts) || 0), 0);
        const latest = Math.max(latestFromReplies, latestFromSummary);
        if (latest > 0) {
            try {
                localStorage.setItem(STORAGE_SEEN_REPLY_KEY, String(latest));
            } catch (_) {}
        }
        this.unreadBadge.classList.add("is-hidden");
    }

    _updateUnreadBadge() {
        if (this.isOpen) {
            this._markRepliesSeen();
            return;
        }
        let seenAt = 0;
        try {
            seenAt = Number(localStorage.getItem(STORAGE_SEEN_REPLY_KEY) || 0);
        } catch (_) {}
        const unread = this._hasFullHistory
            ? this.replies.filter((r) => (Number(r.createdAt) || 0) > seenAt).length
            : (this._summaryReplyTimestamps || []).filter((ts) => (Number(ts) || 0) > seenAt).length;
        if (unread > 0) {
            this.unreadBadge.textContent = String(unread);
            this.unreadBadge.classList.remove("is-hidden");
        } else {
            this.unreadBadge.classList.add("is-hidden");
        }
    }

    async enqueueFiles(files) {
        if (!files || files.length === 0) return;
        if (this.accessCodeRequired && (!this.accessCodeVerified || !this._getStoredCode())) {
            try {
                await this.promptPasscodeDialog();
            } catch (_) {
                return;
            }
        }

        for (const file of files) {
            const localId = `st_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
            const item = {
                localId,
                file,
                name: file.name || "upload",
                size: file.size || 0,
                mime: file.type || "application/octet-stream",
                status: "uploading",
                progress: 0,
                previewUrl: "",
                media: null,
                error: ""
            };
            this.stagedItems.push(item);
            this._renderStagingTray();
            this._uploadSingleStagedItem(item);
        }
    }

    async _uploadSingleStagedItem(item) {
        this.activeUploads += 1;
        this._updateSendBtnState();
        this._sendPresenceHeartbeat();

        try {
            const localMeta = await inspectLocalMediaFile(item.file);
            item.previewUrl = localMeta.previewUrl || "";
            this._renderStagingTray();

            const file = item.file;
            if (file.size > DIRECT_UPLOAD_THRESHOLD) {
                item.media = await this._uploadFileMultipart(item, localMeta);
            } else {
                item.media = await this._uploadFileDirect(item, localMeta);
            }
            item.status = "done";
            item.progress = 100;
        } catch (err) {
            item.status = "error";
            item.error = err?.message === "passcode_cancelled" ? "未输入访问口令" : "上传失败，请移除后重试";
        } finally {
            this.activeUploads = Math.max(0, this.activeUploads - 1);
            this._renderStagingTray();
            this._updateSendBtnState();
            this._sendPresenceHeartbeat();
        }
    }

    async _uploadFileDirect(item, localMeta) {
        const doAttempt = async (code) => {
            return xhrUploadBinary({
                url: "/api/mailbox/media",
                method: "POST",
                headers: {
                    "Content-Type": item.file.type || "application/octet-stream",
                    "X-File-Name": encodeURIComponent(item.name),
                    "X-Media-Width": localMeta.width || 0,
                    "X-Media-Height": localMeta.height || 0,
                    "X-Media-Duration": localMeta.duration || 0,
                    ...(code ? { "X-Access-Code": code } : {})
                },
                body: item.file,
                onProgress: (loaded, total) => {
                    item.progress = Math.min(99, Math.round((loaded / Math.max(1, total)) * 100));
                    this._updateStageItemProgressDom(item);
                }
            });
        };

        let res = await doAttempt(this._getStoredCode());
        if (res.status === 401 && res.data?.accessCodeRequired) {
            this.accessCodeRequired = true;
            this.accessCodeVerified = false;
            this._setStoredCode("");
            this._renderPasscodeButton();
            const code = await this.promptPasscodeDialog({ forceOpen: true });
            res = await doAttempt(code);
        }
        if (res.status >= 400 || !res.data?.ok || !res.data?.media) {
            throw new Error(res.data?.error || "direct_upload_failed");
        }
        return res.data.media;
    }

    async _uploadFileMultipart(item, localMeta) {
        const initResp = await this._fetchWithAccessRetry("/api/mailbox/media/multipart?action=create", (code) => ({
            method: "POST",
            headers: {
                "Content-Type": "application/json",
                ...(code ? { "X-Access-Code": code } : {})
            },
            body: JSON.stringify({
                fileName: item.name,
                mime: item.file.type || "application/octet-stream",
                size: item.file.size,
                width: localMeta.width || 0,
                height: localMeta.height || 0,
                duration: localMeta.duration || 0
            })
        }));
        const initData = await initResp.json();
        if (!initResp.ok || !initData?.ok) {
            throw new Error(initData?.error || "multipart_init_failed");
        }

        const { mediaId, key, uploadId, chunkSize } = initData;
        const totalSize = item.file.size;
        const parts = [];
        let partNumber = 1;

        try {
            for (let offset = 0; offset < totalSize; offset += chunkSize) {
                const end = Math.min(totalSize, offset + chunkSize);
                const slice = item.file.slice(offset, end);
                const partUrl = `/api/mailbox/media/multipart?action=upload-part&key=${encodeURIComponent(key)}&uploadId=${encodeURIComponent(uploadId)}&partNumber=${partNumber}`;
                const partRes = await xhrUploadBinary({
                    url: partUrl,
                    method: "PUT",
                    headers: {
                        "Content-Type": "application/octet-stream",
                        ...this._buildHeaders()
                    },
                    body: slice,
                    onProgress: (loaded) => {
                        const overall = offset + loaded;
                        item.progress = Math.min(99, Math.round((overall / Math.max(1, totalSize)) * 100));
                        this._updateStageItemProgressDom(item);
                    }
                });
                if (partRes.status >= 400 || !partRes.data?.ok || !partRes.data?.part) {
                    throw new Error(partRes.data?.error || `part_${partNumber}_failed`);
                }
                parts.push(partRes.data.part);
                partNumber += 1;
            }

            const compResp = await this._fetchWithAccessRetry("/api/mailbox/media/multipart?action=complete", (code) => ({
                method: "POST",
                headers: {
                    "Content-Type": "application/json",
                    ...(code ? { "X-Access-Code": code } : {})
                },
                body: JSON.stringify({
                    mediaId,
                    key,
                    uploadId,
                    parts,
                    fileName: item.name,
                    mime: item.file.type || "application/octet-stream",
                    size: totalSize,
                    width: localMeta.width || 0,
                    height: localMeta.height || 0,
                    duration: localMeta.duration || 0
                })
            }));
            const compData = await compResp.json();
            if (!compResp.ok || !compData?.ok || !compData?.media) {
                throw new Error(compData?.error || "multipart_complete_failed");
            }
            return compData.media;
        } catch (err) {
            fetch("/api/mailbox/media/multipart?action=abort", {
                method: "POST",
                headers: this._buildHeaders({ "Content-Type": "application/json" }),
                body: JSON.stringify({ key, uploadId })
            }).catch(() => {});
            throw err;
        }
    }

    _updateStageItemProgressDom(item) {
        const row = this.stagingTray.querySelector(`[data-local-id="${item.localId}"]`);
        if (!row) return;
        const fill = row.querySelector(".progress-fill");
        const sub = row.querySelector(".stage-sub");
        if (fill) fill.style.width = `${item.progress}%`;
        if (sub) sub.textContent = `上传中 ${item.progress}% · ${formatBytes(item.size)}`;
    }

    _renderStagingTray() {
        if (this.stagedItems.length === 0) {
            this.stagingTray.classList.add("is-hidden");
            this.stagingTray.innerHTML = "";
            return;
        }
        this.stagingTray.classList.remove("is-hidden");
        this.stagingTray.innerHTML = "";

        for (const item of this.stagedItems) {
            const row = document.createElement("div");
            row.className = "stage-item";
            row.dataset.localId = item.localId;

            if (item.previewUrl) {
                const img = document.createElement("img");
                img.className = "stage-thumb";
                img.src = item.previewUrl;
                img.alt = item.name;
                row.appendChild(img);
            } else {
                const badge = document.createElement("div");
                badge.className = "stage-thumb";
                badge.textContent = getOfficeBadgeLabel(item.name, item.mime);
                row.appendChild(badge);
            }

            const info = document.createElement("div");
            info.className = "stage-info";

            const nameEl = document.createElement("div");
            nameEl.className = "stage-name";
            nameEl.textContent = item.name;
            info.appendChild(nameEl);

            const subEl = document.createElement("div");
            subEl.className = "stage-sub" + (item.status === "error" ? " is-error" : "");
            if (item.status === "uploading") {
                subEl.textContent = `上传中 ${item.progress}% · ${formatBytes(item.size)}`;
            } else if (item.status === "done") {
                const dur = item.media?.duration ? ` · ${formatDuration(item.media.duration)}` : "";
                subEl.textContent = `已就绪 · ${formatBytes(item.size)}${dur}`;
            } else {
                subEl.textContent = item.error || "上传失败";
            }
            info.appendChild(subEl);

            if (item.status === "uploading") {
                const track = document.createElement("div");
                track.className = "progress-track";
                const fill = document.createElement("div");
                fill.className = "progress-fill";
                fill.style.width = `${item.progress}%`;
                track.appendChild(fill);
                info.appendChild(track);
            }

            row.appendChild(info);

            const rmBtn = document.createElement("button");
            rmBtn.type = "button";
            rmBtn.className = "stage-remove-btn";
            rmBtn.title = "移除此文件";
            rmBtn.textContent = "✕";
            rmBtn.addEventListener("click", () => {
                if (item.previewUrl) URL.revokeObjectURL(item.previewUrl);
                this.stagedItems = this.stagedItems.filter((x) => x.localId !== item.localId);
                this._renderStagingTray();
                this._updateSendBtnState();
            });
            row.appendChild(rmBtn);

            this.stagingTray.appendChild(row);
        }
    }

    _updateSendBtnState() {
        this.sendBtn.disabled = this.activeUploads > 0;
        this.sendBtn.textContent = this.activeUploads > 0 ? "文件上传中..." : "发送";
    }

    async handleSend() {
        if (this.activeUploads > 0) return;
        const text = (this.chatInput.value || "").trim();
        const readyAttachments = this.stagedItems
            .filter((x) => x.status === "done" && x.media)
            .map((x) => x.media);

        if (!text && readyAttachments.length === 0) {
            this.chatInput.focus();
            return;
        }

        const apps = typeof this.getApps === "function" ? this.getApps() : [];
        const selectedAppId = this.targetSelect.value || "";
        const selectedApp = apps.find((a) => a.id === selectedAppId);
        const ctx = typeof this.getActiveContext === "function" ? this.getActiveContext() : { view: "workspace" };

        this.sendBtn.disabled = true;
        this.sendBtn.textContent = "发送中...";

        try {
            const res = await this._fetchWithAccessRetry("/api/mailbox/message", (code) => ({
                method: "POST",
                headers: {
                    "Content-Type": "application/json",
                    ...(code ? { "X-Access-Code": code } : {})
                },
                body: JSON.stringify({
                    text,
                    attachments: readyAttachments,
                    appId: selectedAppId,
                    appTitle: selectedApp ? (selectedApp.title || selectedAppId) : "",
                    viewMode: ctx.view || "workspace",
                    sessionId: this.sessionId
                })
            }));
            const data = await res.json();
            if (!res.ok || !data?.ok) {
                return;
            }
            this.chatInput.value = "";
            for (const item of this.stagedItems) {
                if (item.previewUrl) URL.revokeObjectURL(item.previewUrl);
            }
            this.stagedItems = [];
            this._renderStagingTray();
            this._applyMailboxData(data);
        } catch (_) {
        } finally {
            this._updateSendBtnState();
        }
    }

    async handleDispatch() {
        this.dispatchBtn.disabled = true;
        this.dispatchBtn.textContent = "提交中...";
        try {
            const res = await this._fetchWithAccessRetry("/api/mailbox/dispatch", (code) => ({
                method: "POST",
                headers: {
                    "Content-Type": "application/json",
                    ...(code ? { "X-Access-Code": code } : {})
                },
                body: JSON.stringify({ sessionId: this.sessionId })
            }));
            const data = await res.json();
            if (res.ok && data?.ok) {
                this._applyMailboxData(data);
            }
        } catch (_) {
        } finally {
            this.dispatchBtn.disabled = false;
            this.dispatchBtn.textContent = "提交执行";
        }
    }

    async toggleVoiceRecording() {
        if (this._isRecording && this._mediaRecorder) {
            this._mediaRecorder.stop();
            return;
        }
        if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
            alert("当前浏览器环境不支持麦克风录音");
            return;
        }
        if (this.accessCodeRequired && (!this.accessCodeVerified || !this._getStoredCode())) {
            try {
                await this.promptPasscodeDialog();
            } catch (_) {
                return;
            }
        }

        try {
            const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
            this._recordChunks = [];
            const recorder = new MediaRecorder(stream);
            this._mediaRecorder = recorder;
            this._isRecording = true;
            this.voiceBtn.classList.add("is-recording");
            this.voiceBtnLabel.textContent = "完成";

            recorder.ondataavailable = (ev) => {
                if (ev.data && ev.data.size > 0) this._recordChunks.push(ev.data);
            };
            recorder.onstop = async () => {
                stream.getTracks().forEach((t) => t.stop());
                this._isRecording = false;
                this.voiceBtn.classList.remove("is-recording");
                this.voiceBtnLabel.textContent = "转写中...";
                this.voiceBtn.disabled = true;

                try {
                    const blob = new Blob(this._recordChunks, { type: recorder.mimeType || "audio/webm" });
                    const res = await this._fetchWithAccessRetry("/api/mailbox/transcribe", (code) => ({
                        method: "POST",
                        headers: {
                            "Content-Type": blob.type || "audio/webm",
                            ...(code ? { "X-Access-Code": code } : {})
                        },
                        body: blob
                    }));
                    const data = await res.json();
                    if (res.ok && data?.ok && data.text) {
                        const cur = this.chatInput.value;
                        this.chatInput.value = cur ? `${cur.trim()} ${data.text}` : data.text;
                        this.chatInput.focus();
                    }
                } catch (_) {
                } finally {
                    this.voiceBtn.disabled = false;
                    this.voiceBtnLabel.textContent = "语音";
                }
            };
            recorder.start();
        } catch (_) {
            this._isRecording = false;
            this.voiceBtn.classList.remove("is-recording");
            this.voiceBtnLabel.textContent = "语音";
        }
    }

    _renderTimeline({ force = false, preserveScroll = false } = {}) {
        const lastM = this.messages[this.messages.length - 1];
        const lastR = this.replies[this.replies.length - 1];
        const recentStateSig = this.messages
            .slice(-16)
            .map((m) => `${m.id}:${m.status || "p"}:${m.dispatched ? 1 : 0}:${(m.aiAckText || "").length}`)
            .join("|");
        const sig = `${this.messages.length}:${lastM?.id || ""}:${recentStateSig}::${this.replies.length}:${lastR?.id || ""}:${this._timelineWindowSize}`;
        if (!force && sig === this._lastTimelineSig) {
            return;
        }
        this._lastTimelineSig = sig;

        const prevScrollHeight = this.timeline.scrollHeight;
        const prevScrollTop = this.timeline.scrollTop;

        const events = [];
        for (const m of this.messages) {
            events.push({ kind: "message", ts: Number(m.createdAt) || 0, item: m });
        }
        for (const r of this.replies) {
            events.push({ kind: "reply", ts: Number(r.createdAt) || 0, item: r });
        }
        events.sort((a, b) => a.ts - b.ts);

        this.timeline.innerHTML = "";

        if (events.length === 0) {
            const empty = document.createElement("div");
            empty.className = "chat-empty-hint";
            const strong = document.createElement("strong");
            strong.textContent = "随时直接与我沟通办公需求";
            const p = document.createElement("div");
            p.textContent = "支持拖入 Word、Excel、CSV、PDF、PPT、粘贴截图（Ctrl+V）或上传录屏。你可以连续发送多份材料，补充完整后点击「提交执行」即可唤醒我深度处理或定制开发新工具。";
            empty.append(strong, p);
            this.timeline.appendChild(empty);
            return;
        }

        const winSize = Math.max(20, this._timelineWindowSize || 30);
        const startIdx = Math.max(0, events.length - winSize);
        const hiddenCount = startIdx;
        const frag = document.createDocumentFragment();

        if (hiddenCount > 0) {
            const moreBtn = document.createElement("button");
            moreBtn.type = "button";
            moreBtn.className = "ghost-btn btn-sm";
            moreBtn.style.cssText = "display:block;margin:4px auto 10px;font-size:12px;";
            moreBtn.textContent = `查看更早的 ${hiddenCount} 条协作记录`;
            moreBtn.addEventListener("click", () => {
                this._timelineWindowSize = (this._timelineWindowSize || 30) + 40;
                this._renderTimeline({ force: true, preserveScroll: true });
            });
            frag.appendChild(moreBtn);
        }

        for (let i = startIdx; i < events.length; i++) {
            const ev = events[i];
            if (ev.kind === "message") {
                frag.appendChild(this._createMessageDom(ev.item));
            } else {
                frag.appendChild(this._createReplyDom(ev.item));
            }
        }
        this.timeline.appendChild(frag);

        if (preserveScroll) {
            this.timeline.scrollTop = Math.max(0, this.timeline.scrollHeight - prevScrollHeight + prevScrollTop);
        } else {
            this.timeline.scrollTop = this.timeline.scrollHeight;
        }
    }

    _createMessageDom(m) {
        const group = document.createElement("div");
        group.className = "msg-group";

        const card = document.createElement("div");
        card.className = "msg-card is-user";

        const meta = document.createElement("div");
        meta.className = "msg-meta";

        const leftSpan = document.createElement("span");
        if (m.appTitle || m.appId) {
            leftSpan.className = "msg-scope-tag";
            leftSpan.textContent = m.appTitle || m.appId;
        } else {
            leftSpan.textContent = m.createdStr || "";
        }

        const statusSpan = document.createElement("span");
        statusSpan.className = "msg-status-tag";
        if (m.status === "fulfilled") {
            statusSpan.classList.add("is-fulfilled");
            statusSpan.textContent = "已交付";
        } else if (m.status === "read") {
            statusSpan.textContent = "已阅";
        } else if (m.dispatched) {
            statusSpan.classList.add("is-dispatched");
            statusSpan.textContent = "已提交执行";
        } else {
            statusSpan.textContent = "待提交";
        }
        meta.append(leftSpan, statusSpan);
        card.appendChild(meta);

        if (m.text) {
            const textEl = document.createElement("div");
            textEl.className = "msg-text";
            textEl.textContent = m.text;
            card.appendChild(textEl);
        }

        if (Array.isArray(m.attachments) && m.attachments.length > 0) {
            card.appendChild(this._createAttachmentsDom(m.attachments));
        }

        group.appendChild(card);

        if (m.aiAckText) {
            const ack = document.createElement("div");
            ack.className = "msg-card is-ack";
            ack.textContent = m.aiAckText;
            group.appendChild(ack);
        }

        return group;
    }

    _createReplyDom(r) {
        const card = document.createElement("div");
        card.className = "msg-card is-reply";

        const meta = document.createElement("div");
        meta.className = "msg-meta";

        const badge = document.createElement("span");
        badge.className = "reply-badge";
        badge.textContent = r.badgeTitle || "已交付上线";

        const timeEl = document.createElement("span");
        timeEl.textContent = r.createdStr || "";

        meta.append(badge, timeEl);
        card.appendChild(meta);

        const textEl = document.createElement("div");
        textEl.className = "msg-text";
        textEl.textContent = r.text || "";
        card.appendChild(textEl);

        if (Array.isArray(r.attachments) && r.attachments.length > 0) {
            card.appendChild(this._createAttachmentsDom(r.attachments));
        }

        if (r.appId && typeof this.onOpenApp === "function") {
            const btn = document.createElement("button");
            btn.type = "button";
            btn.className = "btn-primary btn-sm reply-open-btn";
            btn.textContent = "打开该工具 →";
            btn.addEventListener("click", () => this.onOpenApp(r.appId));
            card.appendChild(btn);
        }

        return card;
    }

    _createAttachmentsDom(attachments) {
        const wrap = document.createElement("div");
        wrap.className = "msg-attachments";

        const images = attachments.filter((a) => a.kind === "image" && a.mime !== "image/svg+xml");
        const others = attachments.filter((a) => !(a.kind === "image" && a.mime !== "image/svg+xml"));

        if (images.length > 0) {
            const grid = document.createElement("div");
            grid.className = "att-image-grid";
            for (const imgAtt of images) {
                const btn = document.createElement("button");
                btn.type = "button";
                btn.className = "att-img-btn";
                btn.title = `${imgAtt.name} (${formatBytes(imgAtt.size)})`;
                const img = document.createElement("img");
                img.src = imgAtt.url;
                img.alt = imgAtt.name;
                img.loading = "lazy";
                btn.appendChild(img);
                btn.addEventListener("click", () => this.openLightbox(imgAtt));
                grid.appendChild(btn);
            }
            wrap.appendChild(grid);
        }

        for (const att of others) {
            if (att.kind === "video") {
                const box = document.createElement("div");
                box.className = "att-video-box";
                const video = document.createElement("video");
                video.src = att.url;
                video.controls = true;
                video.playsInline = true;
                video.preload = "none";
                box.appendChild(video);

                const cap = document.createElement("div");
                cap.className = "att-video-caption";
                const nameSpan = document.createElement("span");
                nameSpan.textContent = att.name;
                const infoParts = [formatBytes(att.size)];
                if (att.duration) infoParts.push(formatDuration(att.duration));
                const sizeSpan = document.createElement("span");
                sizeSpan.textContent = infoParts.join(" · ");
                cap.append(nameSpan, sizeSpan);
                box.appendChild(cap);
                wrap.appendChild(box);
            } else if (att.kind === "audio") {
                const audio = document.createElement("audio");
                audio.src = att.url;
                audio.controls = true;
                audio.style.width = "100%";
                wrap.appendChild(audio);
            } else {
                const link = document.createElement("a");
                link.className = "att-file-pill";
                link.href = att.url;
                link.target = "_blank";
                link.rel = "noopener";
                link.download = att.name;

                const left = document.createElement("span");
                left.className = "att-file-left";

                const extBadge = document.createElement("span");
                extBadge.className = "att-ext-badge";
                extBadge.textContent = getOfficeBadgeLabel(att.name, att.mime);

                const n = document.createElement("span");
                n.className = "att-file-name";
                n.textContent = att.name;

                left.append(extBadge, n);

                const s = document.createElement("span");
                s.className = "att-file-size";
                s.textContent = formatBytes(att.size);

                link.append(left, s);
                wrap.appendChild(link);
            }
        }

        return wrap;
    }

    openLightbox(att) {
        this.lightboxTitle.textContent = `${att.name} (${formatBytes(att.size)})`;
        this.lightboxDownload.href = att.url;
        this.lightboxDownload.download = att.name;
        this.lightboxBody.innerHTML = "";
        if (att.kind === "video") {
            const v = document.createElement("video");
            v.src = att.url;
            v.controls = true;
            v.autoplay = true;
            v.playsInline = true;
            this.lightboxBody.appendChild(v);
        } else {
            const img = document.createElement("img");
            img.src = att.url;
            img.alt = att.name;
            this.lightboxBody.appendChild(img);
        }
        this.lightbox.classList.remove("is-hidden");
    }

    closeLightbox() {
        this.lightbox.classList.add("is-hidden");
        this.lightboxBody.innerHTML = "";
    }
}
