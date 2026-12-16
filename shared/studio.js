/**
 * shared/studio.js - P Studio PC 智能办公工作台主控制器
 *
 * 职责：
 * 1. 清爽浅色 / 护眼深色双主题切换，并实时同步给内嵌子应用 iframe；
 * 2. 管理办公工具库（分类筛选与搜索）及内嵌应用运行视图（桌面宽屏/手机预览切换、独立全屏链接打开）；
 * 3. 接收子应用 postMessage ("p-studio:collaborate")，一键唤起右侧「AI 协作舱」并填入上下文与关联目标；
 * 4. 每 3 秒轮询 /version.json，发现新版本或新定制工具后原地热更新工作台与当前画面；
 * 5. 管理版本交付历史抽屉与历史快照时光机预览。
 */
import { CollaboratorController } from "/shared/collaborator.js?v=1.2.0";

const STORAGE_THEME_KEY = "p_studio_theme";

class PStudioApp {
    constructor() {
        this.versionData = null;
        this.currentBuildKey = null;
        this.apps = [];
        this.activeAppId = "";
        this.activeSnapshotVer = "";
        this.selectedCategory = "all";
        this.searchQuery = "";
        this.theme = document.documentElement.getAttribute("data-theme") === "dark" ? "dark" : "light";
        this._versionTimer = null;
        this._versionInFlight = false;
        this._pendingFrameFiles = null;

        this._bindElements();
        this.collaborator = new CollaboratorController({
            getApps: () => this.apps,
            getActiveContext: () => ({
                appId: this.activeAppId,
                view: this.activeAppId ? "stage" : "workspace"
            }),
            onOpenApp: (appId) => this.openApp(appId)
        });
        this._syncThemeIcons();
        this._bindEvents();
    }

    _bindElements() {
        this.appRoot = document.getElementById("studioApp");
        this.backBtn = document.getElementById("backToWorkspaceBtn");
        this.activeSub = document.getElementById("activeAppSubtitle");
        this.stageToolbar = document.getElementById("stageToolbar");
        this.vpDesktopBtn = document.getElementById("vpDesktopBtn");
        this.vpMobileBtn = document.getElementById("vpMobileBtn");
        this.standaloneLink = document.getElementById("openStandaloneLink");
        this.reloadAppBtn = document.getElementById("reloadAppBtn");

        this.themeToggleBtn = document.getElementById("themeToggleBtn");
        this.themeIconSun = document.getElementById("themeIconSun");
        this.themeIconMoon = document.getElementById("themeIconMoon");

        this.versionBtn = document.getElementById("versionBtn");
        this.versionLabel = document.getElementById("versionLabel");

        this.workspacePane = document.getElementById("workspacePane");
        this.workspaceDropOverlay = document.getElementById("workspaceDropOverlay");
        this.wsDropToAiTarget = document.getElementById("wsDropToAiTarget");
        this.workspaceQuickDrop = document.getElementById("workspaceQuickDrop");
        this.workspaceDirectFileInput = document.getElementById("workspaceDirectFileInput");
        this.wsQuickOpenBtn = document.getElementById("wsQuickOpenBtn");
        this.wsQuickToAiBtn = document.getElementById("wsQuickToAiBtn");

        this.workspaceHomeView = document.getElementById("workspaceHomeView");
        this.emptyState = document.getElementById("emptyWorkspaceState");
        this.projectsGridState = document.getElementById("projectsGridState");
        this.projectsCountBadge = document.getElementById("projectsCountBadge");
        this.searchInput = document.getElementById("appSearchInput");
        this.newProjectReqBtn = document.getElementById("newProjectReqBtn");
        this.bannerAskAiBtn = document.getElementById("bannerAskAiBtn");
        this.bannerUploadDocBtn = document.getElementById("bannerUploadDocBtn");
        this.categoryBar = document.getElementById("categoryBar");
        this.appsGrid = document.getElementById("appsGrid");

        this.heroStartChatBtn = document.getElementById("heroStartChatBtn");
        this.heroQuickUploadBtn = document.getElementById("heroQuickUploadBtn");

        this.stageContainer = document.getElementById("stageContainer");
        this.stageFrameWrap = document.getElementById("stageFrameWrap");
        this.appFrame = document.getElementById("appFrame");

        this.rollbackBanner = document.getElementById("rollbackBanner");
        this.rollbackBannerText = document.getElementById("rollbackBannerText");
        this.exitRollbackBtn = document.getElementById("exitRollbackBtn");

        this.updateToast = document.getElementById("updateToast");
        this.updateToastBadge = document.getElementById("updateToastBadge");
        this.updateToastMsg = document.getElementById("updateToastMsg");
        this.dismissToastBtn = document.getElementById("dismissToastBtn");
        this.toastOpenAppBtn = document.getElementById("toastOpenAppBtn");

        this.drawerBackdrop = document.getElementById("drawerBackdrop");
        this.historyDrawer = document.getElementById("historyDrawer");
        this.closeHistoryBtn = document.getElementById("closeHistoryBtn");
        this.snapshotsSection = document.getElementById("snapshotsSection");
        this.snapshotList = document.getElementById("snapshotList");
        this.historyList = document.getElementById("historyList");
    }

    _bindEvents() {
        this.backBtn.addEventListener("click", () => this.showWorkspaceHome());
        this.themeToggleBtn.addEventListener("click", () => this.toggleTheme());

        this.heroStartChatBtn.addEventListener("click", () => {
            this.collaborator.open({ focusInput: true });
        });
        this.heroQuickUploadBtn.addEventListener("click", () => {
            this.collaborator.open({ focusInput: false, triggerUpload: true });
        });
        this.newProjectReqBtn.addEventListener("click", () => {
            this.collaborator.open({ focusInput: true });
            this.collaborator.targetSelect.value = "";
        });
        this.bannerAskAiBtn.addEventListener("click", () => {
            this.collaborator.open({ focusInput: true });
            this.collaborator.targetSelect.value = "";
        });
        this.bannerUploadDocBtn.addEventListener("click", () => {
            this.collaborator.open({ focusInput: false, triggerUpload: true });
        });

        this.vpDesktopBtn.addEventListener("click", () => this.setViewport("desktop"));
        this.vpMobileBtn.addEventListener("click", () => this.setViewport("mobile"));
        this.reloadAppBtn.addEventListener("click", () => this.reloadActiveFrame());

        this.appFrame.addEventListener("load", () => {
            this._broadcastThemeToFrame();
        });

        this._bindWorkspaceFileDropEvents();

        this.searchInput.addEventListener("input", () => {
            this.searchQuery = (this.searchInput.value || "").trim().toLowerCase();
            this._renderAppsGrid();
        });

        this.exitRollbackBtn.addEventListener("click", () => {
            if (this.activeAppId) {
                this.openApp(this.activeAppId, { snapshotVersion: "" });
            }
        });

        this.dismissToastBtn.addEventListener("click", () => {
            this.updateToast.classList.add("is-hidden");
        });

        this.versionBtn.addEventListener("click", () => this.openHistoryDrawer());
        this.closeHistoryBtn.addEventListener("click", () => this.closeHistoryDrawer());
        this.drawerBackdrop.addEventListener("click", () => this.closeHistoryDrawer());

        window.addEventListener("hashchange", () => this._syncFromHash());

        // Keyboard shortcut Alt + C to toggle AI Collaborator Panel on PC
        document.addEventListener("keydown", (ev) => {
            if (ev.altKey && (ev.key === "c" || ev.key === "C")) {
                ev.preventDefault();
                if (this.collaborator.isOpen) this.collaborator.close();
                else this.collaborator.open({ focusInput: true });
            }
        });

        // Sub-app -> Host Studio AI Collaborator escalation & ready handshake bridge
        window.addEventListener("message", (ev) => {
            if (!ev.data) return;
            if (ev.data.type === "p-studio:subapp-ready") {
                this._flushPendingFilesToFrame();
                return;
            }
            if (ev.data.type !== "p-studio:collaborate") return;
            this.collaborator.open({ focusInput: true });
            if (ev.data.appId && this.apps.some((a) => a.id === ev.data.appId)) {
                this.collaborator.targetSelect.value = ev.data.appId;
            }
            if (ev.data.promptText) {
                this.collaborator.chatInput.value = ev.data.promptText;
                this.collaborator.chatInput.focus();
            }
        });

        document.addEventListener("visibilitychange", () => {
            if (document.visibilityState === "visible") {
                this._checkVersionOnce();
            }
        });
    }

    _bindWorkspaceFileDropEvents() {
        const hasFiles = (ev) => {
            const types = ev.dataTransfer?.types;
            return Boolean(types && Array.from(types).includes("Files"));
        };

        if (this.workspaceQuickDrop && this.workspaceDirectFileInput) {
            this.workspaceQuickDrop.addEventListener("click", (ev) => {
                if (ev.target.closest("#wsQuickToAiBtn")) return;
                this.workspaceDirectFileInput.click();
            });
            if (this.wsQuickOpenBtn) {
                this.wsQuickOpenBtn.addEventListener("click", (ev) => {
                    ev.stopPropagation();
                    this.workspaceDirectFileInput.click();
                });
            }
            if (this.wsQuickToAiBtn) {
                this.wsQuickToAiBtn.addEventListener("click", (ev) => {
                    ev.stopPropagation();
                    this.collaborator.open({ focusInput: false, triggerUpload: true });
                });
            }
            this.workspaceDirectFileInput.addEventListener("change", () => {
                const files = Array.from(this.workspaceDirectFileInput.files || []);
                this.workspaceDirectFileInput.value = "";
                if (files.length > 0) {
                    this.routeDroppedWorkspaceFiles(files);
                }
            });
        }

        if (!this.workspacePane || !this.workspaceDropOverlay) return;

        let dragDepth = 0;
        const hideWsDrop = () => {
            dragDepth = 0;
            this.workspaceDropOverlay.classList.add("is-hidden");
            if (this.wsDropToAiTarget) this.wsDropToAiTarget.classList.remove("is-hover");
            document.querySelectorAll(".app-card.is-drop-hover").forEach((el) => el.classList.remove("is-drop-hover"));
        };

        this.workspacePane.addEventListener("dragenter", (ev) => {
            if (!hasFiles(ev)) return;
            ev.preventDefault();
            dragDepth += 1;
            this.workspaceDropOverlay.classList.remove("is-hidden");
        });

        this.workspacePane.addEventListener("dragover", (ev) => {
            if (!hasFiles(ev)) return;
            ev.preventDefault();
            if (ev.dataTransfer) ev.dataTransfer.dropEffect = "copy";
            this.workspaceDropOverlay.classList.remove("is-hidden");

            const card = ev.target.closest?.(".app-card");
            document.querySelectorAll(".app-card.is-drop-hover").forEach((el) => {
                if (el !== card) el.classList.remove("is-drop-hover");
            });
            if (card) card.classList.add("is-drop-hover");
        });

        this.workspacePane.addEventListener("dragleave", (ev) => {
            if (!hasFiles(ev)) return;
            dragDepth = Math.max(0, dragDepth - 1);
            if (dragDepth === 0 || !this.workspacePane.contains(ev.relatedTarget)) {
                hideWsDrop();
            }
        });

        if (this.wsDropToAiTarget) {
            this.wsDropToAiTarget.addEventListener("dragenter", () => this.wsDropToAiTarget.classList.add("is-hover"));
            this.wsDropToAiTarget.addEventListener("dragleave", () => this.wsDropToAiTarget.classList.remove("is-hover"));
            this.wsDropToAiTarget.addEventListener("drop", (ev) => {
                if (!hasFiles(ev)) return;
                ev.preventDefault();
                ev.stopPropagation();
                hideWsDrop();
                const files = Array.from(ev.dataTransfer?.files || []);
                if (files.length > 0) {
                    this.collaborator.open({ focusInput: true });
                    this.collaborator.enqueueFiles(files);
                }
            });
        }

        this.workspacePane.addEventListener("drop", (ev) => {
            if (!hasFiles(ev)) return;
            ev.preventDefault();
            const targetCard = ev.target.closest?.(".app-card");
            const explicitAppId = targetCard?.dataset?.appId || "";
            hideWsDrop();
            const files = Array.from(ev.dataTransfer?.files || []);
            if (files.length > 0) {
                this.routeDroppedWorkspaceFiles(files, explicitAppId);
            }
        });
    }

    async routeDroppedWorkspaceFiles(files, explicitAppId = "") {
        const list = Array.from(files || []).filter(Boolean);
        if (list.length === 0) return;

        // If user dropped directly onto a specific office app card, open that app with the file(s)
        if (explicitAppId && this.apps.some((a) => a.id === explicitAppId)) {
            await this.openAppWithFiles(explicitAppId, list);
            return;
        }

        // Infer best office tool from primary file extension
        const first = list[0];
        const ext = (String(first.name || "").split(".").pop() || "").toLowerCase();
        const mime = String(first.type || "").toLowerCase();

        if (["xlsx", "csv", "tsv"].includes(ext) && this.apps.some((a) => a.id === "data-insight")) {
            await this.openAppWithFiles("data-insight", list);
            return;
        }

        if (["docx", "pptx", "pdf", "md", "txt", "html", "htm", "json"].includes(ext) && this.apps.some((a) => a.id === "doc-copilot")) {
            await this.openAppWithFiles("doc-copilot", list);
            return;
        }

        // Images, videos, audio, archives (.zip), or legacy binary (.doc/.xls) -> upload straight into AI Collaborator!
        if (mime.startsWith("image/") || mime.startsWith("video/") || mime.startsWith("audio/") || true) {
            this.collaborator.open({ focusInput: true });
            this.collaborator.enqueueFiles(list);
        }
    }

    async openAppWithFiles(appId, files) {
        const serialized = [];
        for (const f of files) {
            try {
                const ab = await f.arrayBuffer();
                serialized.push({
                    name: f.name || "file",
                    mime: f.type || "application/octet-stream",
                    buffer: ab
                });
            } catch (_) {}
        }
        this._pendingFrameFiles = { targetAppId: appId, files: serialized };
        if (this.activeAppId === appId && this.appRoot.dataset.view === "stage") {
            this._flushPendingFilesToFrame();
        } else {
            this.openApp(appId);
        }
    }

    _flushPendingFilesToFrame() {
        if (!this._pendingFrameFiles || !Array.isArray(this._pendingFrameFiles.files)) return;
        if (!this.appFrame || !this.appFrame.contentWindow) return;
        if (this.activeAppId !== this._pendingFrameFiles.targetAppId) return;
        const payload = this._pendingFrameFiles.files;
        this._pendingFrameFiles = null;
        try {
            this.appFrame.contentWindow.postMessage({
                type: "p-studio:open-files",
                files: payload
            }, "*");
        } catch (_) {}
    }

    toggleTheme() {
        this.theme = this.theme === "dark" ? "light" : "dark";
        document.documentElement.setAttribute("data-theme", this.theme);
        try {
            localStorage.setItem(STORAGE_THEME_KEY, this.theme);
        } catch (_) {}
        this._syncThemeIcons();
        this._broadcastThemeToFrame();
    }

    _syncThemeIcons() {
        const isDark = this.theme === "dark";
        this.themeIconSun.classList.toggle("is-hidden", !isDark);
        this.themeIconMoon.classList.toggle("is-hidden", isDark);
    }

    _broadcastThemeToFrame() {
        try {
            if (this.appFrame && this.appFrame.contentWindow) {
                this.appFrame.contentWindow.postMessage({ type: "p-studio:theme", theme: this.theme }, "*");
            }
        } catch (_) {}
    }

    async init() {
        await Promise.all([this._loadManifest(), this._checkVersionOnce({ initial: true })]);
        this._syncFromHash();

        const urlParams = new URLSearchParams(window.location.search);
        if (urlParams.get("collab") === "1") {
            this.collaborator.open({ focusInput: true });
        }

        this._startVersionWatcher();
        this.collaborator.init().catch(() => {});
    }

    async _loadManifest() {
        try {
            const res = await fetch(`/apps/manifest.json?t=${Date.now()}`, { cache: "no-store" });
            if (!res.ok) return;
            const data = await res.json();
            this.apps = Array.isArray(data?.apps) ? data.apps : [];
            this._renderWorkspaceHome();
            this.collaborator.refreshTargetOptions();
        } catch (_) {}
    }

    _startVersionWatcher() {
        if (this._versionTimer) clearInterval(this._versionTimer);
        this._versionTimer = setInterval(() => {
            if (document.hidden) return;
            this._checkVersionOnce();
        }, 3000);
    }

    async _checkVersionOnce({ initial = false } = {}) {
        if (this._versionInFlight) return;
        this._versionInFlight = true;
        try {
            const res = await fetch(`/version.json?t=${Date.now()}`, { cache: "no-store" });
            if (!res.ok) {
                this.versionBtn.classList.remove("is-connected");
                return;
            }
            const data = await res.json();
            this.versionBtn.classList.add("is-connected");
            if (!data || !data.version) return;

            const nextKey = `${data.version}:${data.build ?? 0}`;
            this.versionData = data;
            this.versionLabel.textContent = `v${data.version}`;

            if (initial || this.currentBuildKey === null) {
                this.currentBuildKey = nextKey;
                this._renderHistoryDrawer();
                return;
            }

            if (nextKey !== this.currentBuildKey) {
                this.currentBuildKey = nextKey;
                await this._handleHotUpdate(data);
            }
        } catch (_) {
            this.versionBtn.classList.remove("is-connected");
        } finally {
            this._versionInFlight = false;
        }
    }

    async _handleHotUpdate(vData) {
        await this._loadManifest();
        this._renderHistoryDrawer();
        this.collaborator.syncNow();

        if (this.activeAppId && !this.activeSnapshotVer) {
            this.reloadActiveFrame();
        }

        if (vData.silent === true) {
            return;
        }

        const msg = vData.announcement || vData.summary || `工作台已热更新至 v${vData.version}`;
        const targetId = vData.activeAppId || "";
        const targetApp = this.apps.find((a) => a.id === targetId);

        this.updateToastBadge.textContent = `新版本 v${vData.version} 已上线`;
        this.updateToastMsg.textContent = msg;
        if (targetApp) {
            this.toastOpenAppBtn.classList.remove("is-hidden");
            this.toastOpenAppBtn.textContent = `打开「${targetApp.title}」`;
            this.toastOpenAppBtn.onclick = () => {
                this.updateToast.classList.add("is-hidden");
                this.openApp(targetApp.id);
            };
        } else {
            this.toastOpenAppBtn.classList.add("is-hidden");
        }
        this.updateToast.classList.remove("is-hidden");
    }

    _syncFromHash() {
        const hash = window.location.hash.replace(/^#/, "");
        const params = new URLSearchParams(hash);
        const appId = params.get("app") || "";
        if (appId && this.apps.some((a) => a.id === appId)) {
            if (appId !== this.activeAppId) {
                this.openApp(appId, { updateHash: false });
            }
        } else if (this.activeAppId) {
            this.showWorkspaceHome({ updateHash: false });
        }
    }

    _renderWorkspaceHome() {
        if (this.apps.length === 0) {
            this.emptyState.classList.remove("is-hidden");
            this.projectsGridState.classList.add("is-hidden");
            return;
        }

        this.emptyState.classList.add("is-hidden");
        this.projectsGridState.classList.remove("is-hidden");
        this.projectsCountBadge.textContent = `${this.apps.length} 款工具`;

        this._renderCategories();
        this._renderAppsGrid();
    }

    _renderCategories() {
        const catMap = new Map();
        for (const app of this.apps) {
            const cid = app.category || "office";
            const label = app.categoryLabel || cid;
            if (!catMap.has(cid)) catMap.set(cid, label);
        }

        this.categoryBar.innerHTML = "";
        if (catMap.size <= 1) {
            this.categoryBar.classList.add("is-hidden");
            return;
        }
        this.categoryBar.classList.remove("is-hidden");

        const makeChip = (id, label) => {
            const btn = document.createElement("button");
            btn.type = "button";
            btn.className = "cat-chip" + (this.selectedCategory === id ? " is-active" : "");
            btn.textContent = label;
            btn.addEventListener("click", () => {
                this.selectedCategory = id;
                this._renderCategories();
                this._renderAppsGrid();
            });
            return btn;
        };

        this.categoryBar.appendChild(makeChip("all", "全部工具"));
        for (const [cid, label] of catMap.entries()) {
            this.categoryBar.appendChild(makeChip(cid, label));
        }
    }

    _renderAppsGrid() {
        const filtered = this.apps.filter((app) => {
            if (this.selectedCategory !== "all" && (app.category || "office") !== this.selectedCategory) {
                return false;
            }
            if (this.searchQuery) {
                const hay = `${app.title || ""} ${app.description || ""} ${app.categoryLabel || ""}`.toLowerCase();
                if (!hay.includes(this.searchQuery)) return false;
            }
            return true;
        });

        this.appsGrid.innerHTML = "";
        for (const app of filtered) {
            const card = document.createElement("article");
            card.className = "app-card";
            card.dataset.appId = app.id;

            const top = document.createElement("div");
            top.className = "app-card-top";

            const icon = document.createElement("div");
            icon.className = "app-card-icon";
            icon.textContent = app.icon || (app.title || "P").slice(0, 1);

            const badges = document.createElement("div");
            badges.className = "app-card-badges";
            const catSpan = document.createElement("span");
            catSpan.className = "app-cat-pill";
            catSpan.textContent = app.categoryLabel || "办公效率";
            const verSpan = document.createElement("span");
            verSpan.className = "app-ver-pill";
            verSpan.textContent = app.version ? `v${app.version}` : "";
            badges.append(catSpan, verSpan);

            top.append(icon, badges);
            card.appendChild(top);

            const body = document.createElement("div");
            body.className = "app-card-body";

            const title = document.createElement("h3");
            title.className = "app-card-title";
            title.textContent = app.title || app.id;
            body.appendChild(title);

            const desc = document.createElement("p");
            desc.className = "app-card-desc";
            desc.textContent = app.description || "";
            body.appendChild(desc);

            const actions = document.createElement("div");
            actions.className = "app-card-actions";

            const openBtn = document.createElement("button");
            openBtn.type = "button";
            openBtn.className = "btn-primary btn-sm";
            openBtn.textContent = "进入工作区";
            openBtn.addEventListener("click", () => this.openApp(app.id));

            const extLink = document.createElement("a");
            extLink.className = "icon-btn";
            extLink.href = app.entry || `/apps/${app.id}/`;
            extLink.target = "_blank";
            extLink.rel = "noopener";
            extLink.title = "在新标签页全屏打开（可分享）";
            extLink.textContent = "↗";

            actions.append(openBtn, extLink);
            body.appendChild(actions);
            card.appendChild(body);
            this.appsGrid.appendChild(card);
        }
    }

    openApp(appId, { snapshotVersion = "", updateHash = true } = {}) {
        const app = this.apps.find((a) => a.id === appId);
        if (!app) return;

        this.activeAppId = app.id;
        this.activeSnapshotVer = snapshotVersion || "";
        this.appRoot.dataset.view = "stage";

        this.workspaceHomeView.classList.add("is-hidden");
        this.stageContainer.classList.remove("is-hidden");
        this.backBtn.classList.remove("is-hidden");
        this.stageToolbar.classList.remove("is-hidden");
        this.activeSub.textContent = app.title || app.id;
        this.activeSub.classList.remove("is-hidden");

        let entryUrl = app.entry || `/apps/${app.id}/index.html`;
        if (this.activeSnapshotVer) {
            const cleanVer = this.activeSnapshotVer.replace(/^v/i, "");
            entryUrl = `/apps/${app.id}/snapshots/v${cleanVer}/index.html`;
            this.rollbackBannerText.textContent = `历史快照预览：${app.title} (v${cleanVer})`;
            this.rollbackBanner.classList.remove("is-hidden");
        } else {
            this.rollbackBanner.classList.add("is-hidden");
        }

        const sep = entryUrl.includes("?") ? "&" : "?";
        const verKey = encodeURIComponent(this.activeSnapshotVer || app.version || "1");
        const buildKey = encodeURIComponent(this.versionData?.build ?? 1);
        const bustSuffix = this._forceReloadNonce ? `&_r=${this._forceReloadNonce}` : "";
        this._forceReloadNonce = 0;
        this.appFrame.src = `${entryUrl}${sep}v=${verKey}&b=${buildKey}${bustSuffix}`;
        this.standaloneLink.href = app.entry || `/apps/${app.id}/`;

        if (updateHash) {
            history.replaceState(null, "", `#app=${encodeURIComponent(app.id)}`);
        }

        this.collaborator.refreshTargetOptions();
        this._renderHistoryDrawer();
    }

    showWorkspaceHome({ updateHash = true } = {}) {
        this.activeAppId = "";
        this.activeSnapshotVer = "";
        this.appRoot.dataset.view = "workspace";

        this.stageContainer.classList.add("is-hidden");
        this.rollbackBanner.classList.add("is-hidden");
        this.backBtn.classList.add("is-hidden");
        this.stageToolbar.classList.add("is-hidden");
        this.activeSub.classList.add("is-hidden");
        this.workspaceHomeView.classList.remove("is-hidden");
        this.appFrame.src = "about:blank";

        if (updateHash && window.location.hash) {
            history.replaceState(null, "", window.location.pathname + window.location.search);
        }

        this.collaborator.refreshTargetOptions();
        this._renderHistoryDrawer();
    }

    setViewport(vp) {
        const mode = vp === "mobile" ? "mobile" : "desktop";
        this.stageFrameWrap.dataset.viewport = mode;
        this.vpDesktopBtn.classList.toggle("is-active", mode === "desktop");
        this.vpMobileBtn.classList.toggle("is-active", mode === "mobile");
    }

    reloadActiveFrame() {
        if (!this.activeAppId) return;
        this._forceReloadNonce = Date.now();
        this.openApp(this.activeAppId, {
            snapshotVersion: this.activeSnapshotVer,
            updateHash: false
        });
    }

    openHistoryDrawer() {
        this._renderHistoryDrawer();
        this.drawerBackdrop.classList.remove("is-hidden");
        this.historyDrawer.classList.remove("is-hidden");
    }

    closeHistoryDrawer() {
        this.drawerBackdrop.classList.add("is-hidden");
        this.historyDrawer.classList.add("is-hidden");
    }

    _renderHistoryDrawer() {
        const activeApp = this.apps.find((a) => a.id === this.activeAppId);
        const snapshots = Array.isArray(activeApp?.versions) ? activeApp.versions : [];
        if (activeApp && snapshots.length > 0) {
            this.snapshotsSection.classList.remove("is-hidden");
            this.snapshotList.innerHTML = "";
            for (const snap of snapshots) {
                const item = document.createElement("div");
                item.className = "history-item";
                const head = document.createElement("div");
                head.className = "history-item-head";
                const ver = document.createElement("span");
                ver.className = "history-item-ver";
                ver.textContent = `v${String(snap.version).replace(/^v/i, "")} · ${snap.label || ""}`;
                const previewBtn = document.createElement("button");
                previewBtn.type = "button";
                previewBtn.className = "ghost-btn btn-sm";
                previewBtn.textContent = "预览此版本";
                previewBtn.addEventListener("click", () => {
                    this.closeHistoryDrawer();
                    this.openApp(activeApp.id, { snapshotVersion: snap.version });
                });
                head.append(ver, previewBtn);
                item.appendChild(head);

                if (snap.note) {
                    const desc = document.createElement("div");
                    desc.className = "history-item-desc";
                    desc.textContent = snap.note;
                    item.appendChild(desc);
                }
                this.snapshotList.appendChild(item);
            }
        } else {
            this.snapshotsSection.classList.add("is-hidden");
        }

        const history = Array.isArray(this.versionData?.history) ? this.versionData.history : [];
        this.historyList.innerHTML = "";
        for (const h of history) {
            const item = document.createElement("div");
            item.className = "history-item";
            const head = document.createElement("div");
            head.className = "history-item-head";
            const ver = document.createElement("span");
            ver.className = "history-item-ver";
            ver.textContent = `v${h.version}`;
            const ts = document.createElement("span");
            ts.textContent = (h.updatedAt || "").slice(0, 16).replace("T", " ");
            head.append(ver, ts);
            item.appendChild(head);

            const desc = document.createElement("div");
            desc.className = "history-item-desc";
            desc.textContent = h.summary || "";
            item.appendChild(desc);
            this.historyList.appendChild(item);
        }
    }
}

window.addEventListener("DOMContentLoaded", () => {
    const app = new PStudioApp();
    window.__P_STUDIO__ = app;
    app.init();
});
