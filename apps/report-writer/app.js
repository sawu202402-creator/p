/**
 * apps/report-writer/app.js - 工作总结与 PPT 演示中心主逻辑 (v1.1.0)
 *
 * 新增能力：
 * - 一键将碎片记录、导入的 Word/Excel 文档或已生成的周报转化为 16:9 商务 PPT 幻灯片；
 * - 支持 4 套商务主题配色（深海蓝、极简白、政务红、暗夜金）、自动提取量化数字 KPI 卡片、单页在线编辑、口播提词；
 * - 支持 PC 全屏演示放映（键盘左右键翻页）及纯本地零依赖导出标准可编辑 PowerPoint (.pptx) 文件。
 */
import { parseAnyOfficeDocumentFile } from "/shared/office-parser.js?v=1.1.0";
import {
    initSubAppThemeSync,
    callOfficeAi,
    renderMarkdownHtml,
    escapeHtml,
    exportAsWordDoc,
    exportAsMarkdown,
    copyTextToClipboard,
    sendToStudioCollaborator,
    bindFullPageDropzone,
    initHostFileReceiver
} from "/shared/office-ai.js?v=1.2.0";
import {
    PPT_THEMES,
    markdownToSlideDeck,
    parseAiSlideResponse,
    exportDeckAsPptx
} from "/shared/office-pptx.js?v=1.1.0";

initSubAppThemeSync();

const STORAGE_SCRATCH_KEY = "p_studio_report_scratchpad_v1";
const STORAGE_ARCHIVE_KEY = "p_studio_report_archive_v1";

const SAMPLE_NOTES = {
    dept: "业务运营与客户交付组",
    period: "2026年第50周（12.10 - 12.16）",
    notes: `1. 重点客户签约与回款：本周完成华东区星海制造、远东科技 2 家老客户年度续约合同盖章，累计回款到账 95.6 万元，Q4 回款目标达成率推升至 92%。
2. 经营分析效率优化：梳理并统一了 5 个业务大区的周度销售台账口径，将每周五手工汇总耗时从 3.5 小时压缩至 25 分钟。
3. 跨部门问题协同：联合研发团队定位并解决了大客户批量账单导出超时问题，客户满意度回访评分达 4.9/5.0。
4. 存在风险与待协调：年底财务封账临近，仍有 3 家客户付款审批卡在对方采购流程中，需法务协助加急确认补充协议。
5. 下周重点计划：启动 2027 Q1 核心渠道预算编制；完成剩余 6 家待续约客户一对一拜访，冲刺季度 100% 收官目标。`
};

const TEMPLATE_SPECS = {
    weekly: "【标准工作周报】：请包含「一、本周核心工作成果与亮点」「二、关键业务数据与指标进展」「三、问题风险与跨部门协同」「四、下周重点工作计划」四个清晰章节。",
    monthly: "【月度/季度述职总结】：请包含「一、阶段目标达成总览」「二、重点项目与核心突破」「三、不足复盘与改进措施」「四、下一阶段核心目标与策略规划」。",
    project: "【专项项目复盘报告】：请包含「一、项目背景与核心目标」「二、交付成果与关键指标对比」「三、核心经验沉淀与方法论」「四、遗留事项与后续行动表」。",
    exec_brief: "【高管向上汇报简报】：请严格采用结论先行（金字塔原理），开篇用 3 条以内核心结论概括全局，随后列出「核心进展与量化结果」及「需管理层拍板/支持的事项」，篇幅紧凑精炼。",
    daily: "【精简工作日报】：请包含「今日已完成事项（突出结果）」「当前推进中与风险点」「明日重点安排」，列表清晰简洁，适合直接粘贴发送至工作群。"
};

const TONE_SPECS = {
    concise: "采用干练高管风：结论先行、拒绝空话套话、多用短句与动词开头。",
    quant: "采用数据业绩风：重点突出所有金额、比例、效率提升幅度、达成率等量化指标（加粗核心数字），严禁编造原文未提供的数值。",
    formal: "采用稳重公文风：措辞严谨规范、层次分明、逻辑周密，符合正式述职汇报与书面公文标准。"
};

class ReportWriterApp {
    constructor() {
        this.currentDraftMd = "";
        this.isEditMode = false;
        this.activeView = "doc"; // "doc" | "ppt"
        this.archives = this._loadArchives();

        // PPT State
        this.pptTheme = "ocean";
        this.deck = null;
        this.activeSlideIdx = 0;
        this.isSlideEditing = false;
        this.isFullscreen = false;
        this.fsShowNotes = false;

        this._bindElements();
        this._restoreScratchpad();
        this._renderArchiveOptions();
        this._initDefaultDeckPreview();
        this._bindEvents();
    }

    _bindElements() {
        this.tplSelect = document.getElementById("tplSelect");
        this.toneSelect = document.getElementById("toneSelect");
        this.authorDeptInput = document.getElementById("authorDeptInput");
        this.periodInput = document.getElementById("periodInput");
        this.rawNotesInput = document.getElementById("rawNotesInput");
        this.autoSaveTag = document.getElementById("autoSaveTag");
        this.clearNotesBtn = document.getElementById("clearNotesBtn");
        this.generateBtn = document.getElementById("generateReportBtn");
        this.generatePptDirectBtn = document.getElementById("generatePptDirectBtn");

        this.sampleBtn = document.getElementById("sampleReportBtn");
        this.importFileBtn = document.getElementById("importFileBtn");
        this.reportDropBox = document.getElementById("reportDropBox");
        this.dropBoxPickBtn = document.getElementById("dropBoxPickBtn");
        this.fileInput = document.getElementById("materialFileInput");
        this.escalateBtn = document.getElementById("escalateReportBtn");

        this.viewTabDoc = document.getElementById("viewTabDoc");
        this.viewTabPpt = document.getElementById("viewTabPpt");
        this.slideCountBadge = document.getElementById("slideCountBadge");
        this.docViewContainer = document.getElementById("docViewContainer");
        this.pptViewContainer = document.getElementById("pptViewContainer");

        this.refineShortenBtn = document.getElementById("refineShortenBtn");
        this.refineQuantBtn = document.getElementById("refineQuantBtn");
        this.refinePlanBtn = document.getElementById("refinePlanBtn");
        this.convertDocToPptBtn = document.getElementById("convertDocToPptBtn");
        this.toggleEditBtn = document.getElementById("toggleEditBtn");

        this.notice = document.getElementById("reportNotice");
        this.draftEmpty = document.getElementById("draftEmpty");
        this.draftProse = document.getElementById("draftProse");
        this.draftEditor = document.getElementById("draftEditor");

        this.saveArchiveBtn = document.getElementById("saveArchiveBtn");
        this.archiveSelect = document.getElementById("archiveSelect");
        this.copyBtn = document.getElementById("copyReportBtn");
        this.exportWordBtn = document.getElementById("exportReportWordBtn");
        this.exportMdBtn = document.getElementById("exportReportMdBtn");

        // PPT Studio Elements
        this.pptThemeSelect = document.getElementById("pptThemeSelect");
        this.aiRebuildPptBtn = document.getElementById("aiRebuildPptBtn");
        this.editSlideBtn = document.getElementById("editSlideBtn");
        this.addSlideBtn = document.getElementById("addSlideBtn");
        this.presentFullscreenBtn = document.getElementById("presentFullscreenBtn");
        this.exportPptxBtn = document.getElementById("exportPptxBtn");

        this.slideThumbRail = document.getElementById("slideThumbRail");
        this.slideCanvas = document.getElementById("slideCanvas");
        this.prevSlideBtn = document.getElementById("prevSlideBtn");
        this.nextSlideBtn = document.getElementById("nextSlideBtn");
        this.slidePageIndicator = document.getElementById("slidePageIndicator");
        this.speakerNotesText = document.getElementById("speakerNotesText");

        // Single Slide Editor
        this.slideEditorBox = document.getElementById("slideEditorBox");
        this.editSlideTitle = document.getElementById("editSlideTitle");
        this.editSlideSubtitle = document.getElementById("editSlideSubtitle");
        this.editSlideKpis = document.getElementById("editSlideKpis");
        this.editSlideBullets = document.getElementById("editSlideBullets");
        this.editSlideNotes = document.getElementById("editSlideNotes");
        this.deleteSlideBtn = document.getElementById("deleteSlideBtn");
        this.closeSlideEditorBtn = document.getElementById("closeSlideEditorBtn");

        // Fullscreen Player
        this.fsOverlay = document.getElementById("fullscreenOverlay");
        this.fsSlideCanvas = document.getElementById("fsSlideCanvas");
        this.fsNotesPanel = document.getElementById("fsNotesPanel");
        this.fsPrevBtn = document.getElementById("fsPrevBtn");
        this.fsNextBtn = document.getElementById("fsNextBtn");
        this.fsPageLabel = document.getElementById("fsPageLabel");
        this.fsToggleNotesBtn = document.getElementById("fsToggleNotesBtn");
        this.fsExitBtn = document.getElementById("fsExitBtn");
    }

    _initDefaultDeckPreview() {
        const notes = (this.rawNotesInput.value || "").trim();
        if (notes) {
            this.deck = markdownToSlideDeck(notes, this._getMeta());
        } else {
            this.deck = markdownToSlideDeck(SAMPLE_NOTES.notes, {
                title: "阶段工作总结与成果汇报",
                dept: SAMPLE_NOTES.dept,
                period: SAMPLE_NOTES.period
            });
        }
        this._renderPptStudio();
    }

    _getMeta() {
        const dept = (this.authorDeptInput.value || "").trim();
        const period = (this.periodInput.value || "").trim();
        const tplName = this.tplSelect.options[this.tplSelect.selectedIndex]?.text.split("（")[0] || "工作汇报";
        return {
            title: [dept, tplName].filter(Boolean).join(" · ") || "工作总结与阶段汇报",
            dept,
            period
        };
    }

    _bindEvents() {
        const saveScratch = () => this._persistScratchpad();
        this.rawNotesInput.addEventListener("input", saveScratch);
        this.authorDeptInput.addEventListener("input", saveScratch);
        this.periodInput.addEventListener("input", saveScratch);

        this.clearNotesBtn.addEventListener("click", () => {
            this.rawNotesInput.value = "";
            this._persistScratchpad();
        });

        this.viewTabDoc.addEventListener("click", () => this.switchView("doc"));
        this.viewTabPpt.addEventListener("click", () => {
            if (this.currentDraftMd) {
                this.deck = markdownToSlideDeck(this.currentDraftMd, this._getMeta());
                this.activeSlideIdx = 0;
                this._renderPptStudio();
            } else if ((this.rawNotesInput.value || "").trim()) {
                this.deck = markdownToSlideDeck(this.rawNotesInput.value, this._getMeta());
                this.activeSlideIdx = 0;
                this._renderPptStudio();
            }
            this.switchView("ppt");
        });

        this.convertDocToPptBtn.addEventListener("click", () => {
            if (!this.currentDraftMd) return;
            this.deck = markdownToSlideDeck(this.currentDraftMd, this._getMeta());
            this.activeSlideIdx = 0;
            this._renderPptStudio();
            this.switchView("ppt");
        });

        this.sampleBtn.addEventListener("click", () => {
            this.authorDeptInput.value = SAMPLE_NOTES.dept;
            this.periodInput.value = SAMPLE_NOTES.period;
            this.rawNotesInput.value = SAMPLE_NOTES.notes;
            this._persistScratchpad();
            if (this.activeView === "ppt") {
                this.generatePptWithAi();
            } else {
                this.generateReport();
            }
        });

        this.importFileBtn.addEventListener("click", () => this.fileInput.click());
        if (this.reportDropBox) {
            this.reportDropBox.addEventListener("click", () => this.fileInput.click());
        }
        if (this.dropBoxPickBtn) {
            this.dropBoxPickBtn.addEventListener("click", (ev) => {
                ev.stopPropagation();
                this.fileInput.click();
            });
        }
        this.fileInput.addEventListener("change", async () => {
            const files = Array.from(this.fileInput.files || []);
            if (files.length === 0) return;
            this.fileInput.value = "";
            await this.importMaterialFiles(files);
        });

        bindFullPageDropzone({
            onFiles: (files) => this.importMaterialFiles(files),
            title: "松开鼠标，直接将文档/表格导入总结与 PPT 工作区",
            subtitle: "支持 Word (.docx)、Excel (.xlsx/.csv)、PPT (.pptx)、PDF、Markdown 与 TXT"
        });

        initHostFileReceiver((files) => this.importMaterialFiles(files));

        this.generateBtn.addEventListener("click", () => {
            this.switchView("doc");
            this.generateReport();
        });

        this.generatePptDirectBtn.addEventListener("click", () => {
            this.generatePptWithAi();
        });

        this.aiRebuildPptBtn.addEventListener("click", () => {
            this.generatePptWithAi();
        });

        // Document Refinements
        this.refineShortenBtn.addEventListener("click", () => {
            this.refineDraft("请在保留核心结论与关键量化数字的前提下，将以下汇报正文进一步精简浓缩约 30%，使表达更加干练紧凑：");
        });
        this.refineQuantBtn.addEventListener("click", () => {
            this.refineDraft("请优化以下汇报的业务价值与量化呈现（加粗核心成果与指标、强化动作带来的业务结果，但不编造未出现的新数字）：");
        });
        this.refinePlanBtn.addEventListener("click", () => {
            this.refineDraft("请基于当前汇报的上下文，重点扩充和细化「下一阶段工作计划」章节，拆解出具体可落地的推进步骤与预期目标：");
        });

        this.toggleEditBtn.addEventListener("click", () => {
            if (!this.currentDraftMd) return;
            this.isEditMode = !this.isEditMode;
            if (this.isEditMode) {
                this.draftEditor.value = this.currentDraftMd;
                this.draftProse.classList.add("is-hidden");
                this.draftEditor.classList.remove("is-hidden");
                this.toggleEditBtn.textContent = "完成编辑";
                this.draftEditor.focus();
            } else {
                this.currentDraftMd = this.draftEditor.value;
                this.draftEditor.classList.add("is-hidden");
                this.draftProse.classList.remove("is-hidden");
                this.draftProse.innerHTML = renderMarkdownHtml(this.currentDraftMd);
                this.toggleEditBtn.textContent = "编辑正文";
            }
        });

        this.draftEditor.addEventListener("input", () => {
            this.currentDraftMd = this.draftEditor.value;
        });

        this.saveArchiveBtn.addEventListener("click", () => {
            if (!this.currentDraftMd) return;
            const label = (this.periodInput.value || "").trim() || new Date().toISOString().slice(0, 16).replace("T", " ");
            const tplName = this.tplSelect.options[this.tplSelect.selectedIndex]?.text.split("（")[0] || "总结";
            const entry = {
                id: `rep_${Date.now()}`,
                title: `${label} · ${tplName}`,
                markdown: this.currentDraftMd,
                savedAt: Date.now()
            };
            this.archives.unshift(entry);
            this.archives = this.archives.slice(0, 30);
            this._saveArchives();
            this._renderArchiveOptions();
            this.archiveSelect.value = entry.id;
            this._showNotice(`✅ 已存入本机历史记录：「${entry.title}」`);
        });

        this.archiveSelect.addEventListener("change", () => {
            const id = this.archiveSelect.value;
            if (!id) return;
            const found = this.archives.find((a) => a.id === id);
            if (found) {
                this._applyDraftResult(found.markdown);
            }
        });

        this.copyBtn.addEventListener("click", async () => {
            if (!this.currentDraftMd) return;
            await copyTextToClipboard(this.currentDraftMd);
            const orig = this.copyBtn.textContent;
            this.copyBtn.textContent = "已复制 ✓";
            setTimeout(() => { this.copyBtn.textContent = orig; }, 1500);
        });

        this.exportWordBtn.addEventListener("click", () => {
            if (!this.currentDraftMd) return;
            exportAsWordDoc(this._buildDocTitle(), this.currentDraftMd);
        });

        this.exportMdBtn.addEventListener("click", () => {
            if (!this.currentDraftMd) return;
            exportAsMarkdown(this._buildDocTitle(), this.currentDraftMd);
        });

        // PPT Studio Controls
        this.pptThemeSelect.addEventListener("change", () => {
            this.pptTheme = this.pptThemeSelect.value;
            this._renderPptStudio();
        });

        this.prevSlideBtn.addEventListener("click", () => this.goSlide(this.activeSlideIdx - 1));
        this.nextSlideBtn.addEventListener("click", () => this.goSlide(this.activeSlideIdx + 1));

        this.editSlideBtn.addEventListener("click", () => {
            this.isSlideEditing = !this.isSlideEditing;
            this._syncSlideEditorForm();
        });

        this.closeSlideEditorBtn.addEventListener("click", () => {
            this.isSlideEditing = false;
            this.slideEditorBox.classList.add("is-hidden");
        });

        const applyLiveSlideEdits = () => {
            const slide = this.deck?.slides?.[this.activeSlideIdx];
            if (!slide) return;
            slide.title = this.editSlideTitle.value;
            slide.subtitle = this.editSlideSubtitle.value;
            slide.kpis = (this.editSlideKpis.value || "")
                .split("\n")
                .map((l) => l.trim())
                .filter(Boolean)
                .slice(0, 3)
                .map((line) => {
                    const [val, lbl] = line.split("|");
                    return { value: (val || "").trim(), label: (lbl || "核心指标").trim() };
                })
                .filter((k) => k.value);
            slide.bullets = (this.editSlideBullets.value || "")
                .split("\n")
                .map((l) => l.trim())
                .filter(Boolean);
            slide.notes = this.editSlideNotes.value;
            this._renderPptStudio({ keepEditorOpen: true });
        };

        this.editSlideTitle.addEventListener("input", applyLiveSlideEdits);
        this.editSlideSubtitle.addEventListener("input", applyLiveSlideEdits);
        this.editSlideKpis.addEventListener("input", applyLiveSlideEdits);
        this.editSlideBullets.addEventListener("input", applyLiveSlideEdits);
        this.editSlideNotes.addEventListener("input", applyLiveSlideEdits);

        this.addSlideBtn.addEventListener("click", () => {
            if (!this.deck) return;
            const insertAt = Math.min(this.deck.slides.length, this.activeSlideIdx + 1);
            this.deck.slides.splice(insertAt, 0, {
                id: `sl_custom_${Date.now()}`,
                kind: "content",
                tag: `PART ${String(insertAt).padStart(2, "0")}`,
                title: "新增汇报页面标题",
                subtitle: this._getMeta().dept || "重点事项说明",
                kpis: [],
                bullets: ["在此填写第一条汇报要点", "在此填写第二条汇报要点"],
                notes: "本页补充演讲口播说明。"
            });
            this.activeSlideIdx = insertAt;
            this.isSlideEditing = true;
            this._renderPptStudio({ keepEditorOpen: true });
            this._syncSlideEditorForm();
        });

        this.deleteSlideBtn.addEventListener("click", () => {
            if (!this.deck || this.deck.slides.length <= 1) return;
            this.deck.slides.splice(this.activeSlideIdx, 1);
            this.activeSlideIdx = Math.max(0, Math.min(this.activeSlideIdx, this.deck.slides.length - 1));
            this.isSlideEditing = false;
            this._renderPptStudio();
        });

        this.exportPptxBtn.addEventListener("click", () => {
            if (!this.deck) return;
            exportDeckAsPptx(this.deck, this.pptTheme, this._buildDocTitle());
            this._showNotice(`✅ 已导出 PowerPoint 文件《${this._buildDocTitle()}.pptx》，可直接用 Office / WPS 打开编辑与放映。`);
        });

        // Fullscreen Presentation Events
        this.presentFullscreenBtn.addEventListener("click", () => this.enterFullscreenPresentation());
        this.fsPrevBtn.addEventListener("click", () => this.goSlide(this.activeSlideIdx - 1));
        this.fsNextBtn.addEventListener("click", () => this.goSlide(this.activeSlideIdx + 1));
        this.fsToggleNotesBtn.addEventListener("click", () => {
            this.fsShowNotes = !this.fsShowNotes;
            this.fsNotesPanel.classList.toggle("is-hidden", !this.fsShowNotes);
            this.fsToggleNotesBtn.textContent = this.fsShowNotes ? "隐藏提词" : "显示提词";
        });
        this.fsExitBtn.addEventListener("click", () => this.exitFullscreenPresentation());

        document.addEventListener("keydown", (ev) => {
            if (this.isFullscreen) {
                if (ev.key === "ArrowRight" || ev.key === " " || ev.key === "PageDown") {
                    ev.preventDefault();
                    this.goSlide(this.activeSlideIdx + 1);
                } else if (ev.key === "ArrowLeft" || ev.key === "PageUp") {
                    ev.preventDefault();
                    this.goSlide(this.activeSlideIdx - 1);
                } else if (ev.key === "Escape") {
                    ev.preventDefault();
                    this.exitFullscreenPresentation();
                }
            }
        });

        this.escalateBtn.addEventListener("click", () => {
            sendToStudioCollaborator({
                appId: "report-writer",
                promptText: "你好，我想在「工作总结与 PPT 演示中心」里进一步定制专属的 PPT 版式或上传公司母版参考文件："
            });
        });
    }

    async importMaterialFiles(files) {
        const list = Array.from(files || []).filter(Boolean);
        if (list.length === 0) return;

        const names = list.map((f) => f.name).join("、");
        this._showNotice(`正在从《${names}》提取内容素材...`);
        try {
            const blocks = [];
            for (const f of list) {
                const profile = await parseAnyOfficeDocumentFile(f);
                blocks.push(list.length > 1 ? `## 素材：${f.name}\n${profile.text.slice(0, 8000)}` : profile.text.slice(0, 10000));
            }
            const combined = blocks.join("\n\n");
            const cur = (this.rawNotesInput.value || "").trim();
            this.rawNotesInput.value = cur && list.length === 1 && cur.length < 3000
                ? `${cur}\n\n【导入文档：${list[0].name}】\n${combined}`
                : combined;
            this._persistScratchpad();

            const deckTitle = list[0].name.replace(/\.[^.]+$/, "");
            this.deck = markdownToSlideDeck(combined, {
                ...this._getMeta(),
                title: deckTitle
            });
            this.activeSlideIdx = 0;
            this._renderPptStudio();
            this._showNotice(`✅ 已将《${names}》导入工作区，可直接点击左下方「一键生成 PPT 演示」或切换至右侧「PPT 幻灯片演示」查看！`);
        } catch (err) {
            this._showNotice(`导入失败：${err.message || err}`, true);
        }
    }

    switchView(view) {
        this.activeView = view === "ppt" ? "ppt" : "doc";
        this.viewTabDoc.classList.toggle("is-active", this.activeView === "doc");
        this.viewTabPpt.classList.toggle("is-active", this.activeView === "ppt");
        this.docViewContainer.classList.toggle("is-hidden", this.activeView !== "doc");
        this.pptViewContainer.classList.toggle("is-hidden", this.activeView !== "ppt");
    }

    async generatePptWithAi() {
        let sourceText = (this.rawNotesInput.value || "").trim() || this.currentDraftMd;
        if (!sourceText) {
            this.authorDeptInput.value = SAMPLE_NOTES.dept;
            this.periodInput.value = SAMPLE_NOTES.period;
            this.rawNotesInput.value = SAMPLE_NOTES.notes;
            this._persistScratchpad();
            sourceText = SAMPLE_NOTES.notes;
        }

        const meta = this._getMeta();
        // Immediate local 0ms preview first so the user sees instant slides while AI polishes!
        this.deck = markdownToSlideDeck(this.currentDraftMd || sourceText, meta);
        this.activeSlideIdx = 0;
        this.switchView("ppt");
        this._renderPptStudio();

        this.generatePptDirectBtn.disabled = true;
        this.aiRebuildPptBtn.disabled = true;
        this._showNotice("正在使用 AI 提炼演讲级 PPT 标题、核心数字卡片与口播提词...");

        try {
            const tonePrompt = TONE_SPECS[this.toneSelect.value] || TONE_SPECS.concise;
            const res = await callOfficeAi({
                task: "ppt-outline",
                prompt: `请将以下工作内容提炼为 5～8 页逻辑严密的 16:9 述职汇报 PPT JSON 结构（含封面页 cover、各章节内容页 content、结束页 closing）。风格要求：${tonePrompt}。标题：${meta.title}，副标题/周期：${[meta.dept, meta.period].filter(Boolean).join(" | ") || "工作汇报"}。`,
                context: sourceText.slice(0, 32_000),
                maxTokens: 2000,
                temperature: 0.3
            });
            this.deck = parseAiSlideResponse(res.text, meta);
            this.activeSlideIdx = 0;
            this._renderPptStudio();
            this._showNotice(`✅ 已生成 ${this.deck.slides.length} 页 16:9 汇报 PPT，支持右侧全屏放映或导出 PowerPoint (.pptx)。`);
        } catch (err) {
            // Keep our instant local structured slide deck if offline/cancelled
            this._showNotice(`已按本地结构生成 ${this.deck.slides.length} 页 PPT 幻灯片（云端精炼提示：${err.message || err}）`);
        } finally {
            this.generatePptDirectBtn.disabled = false;
            this.aiRebuildPptBtn.disabled = false;
        }
    }

    goSlide(nextIdx) {
        const slides = this.deck?.slides || [];
        if (!slides.length) return;
        this.activeSlideIdx = Math.max(0, Math.min(slides.length - 1, nextIdx));
        this._renderPptStudio({ keepEditorOpen: this.isSlideEditing });
        if (this.isSlideEditing) this._syncSlideEditorForm();
        if (this.isFullscreen) this._renderFullscreenSlide();
    }

    _syncSlideEditorForm() {
        if (!this.isSlideEditing || !this.deck?.slides?.[this.activeSlideIdx]) {
            this.slideEditorBox.classList.add("is-hidden");
            return;
        }
        const sl = this.deck.slides[this.activeSlideIdx];
        this.editSlideTitle.value = sl.title || "";
        this.editSlideSubtitle.value = sl.subtitle || "";
        this.editSlideKpis.value = (sl.kpis || []).map((k) => `${k.value}|${k.label}`).join("\n");
        this.editSlideBullets.value = (sl.bullets || []).join("\n");
        this.editSlideNotes.value = sl.notes || "";
        this.slideEditorBox.classList.remove("is-hidden");
    }

    _buildSlideInnerDomHtml(slide, idx, total, theme) {
        const isCoverOrEnd = slide.kind === "cover" || slide.kind === "closing";
        if (isCoverOrEnd) {
            return `
                <div class="slide-cover-wrap" style="border-left-color:#${theme.coverAccent};color:#${theme.coverText};">
                    <div class="slide-eyebrow" style="color:#${theme.coverAccent};">${escapeHtml(slide.tag || "EXECUTIVE PRESENTATION")}</div>
                    <h2 class="slide-cover-title" style="color:#${theme.coverText};">${escapeHtml(slide.title)}</h2>
                    <div class="slide-cover-sub" style="color:#${theme.coverSub};">${escapeHtml(slide.subtitle || "")}</div>
                </div>
            `;
        }

        const kpis = Array.isArray(slide.kpis) ? slide.kpis.slice(0, 3) : [];
        const kpiHtml = kpis.length > 0
            ? `<div class="slide-kpi-row">
                ${kpis.map((k) => `
                    <div class="slide-kpi-card" style="background:#${theme.kpiBg};border-color:#${theme.border};">
                        <span class="slide-kpi-val" style="color:#${theme.primary};">${escapeHtml(k.value)}</span>
                        <span class="slide-kpi-lbl" style="color:#${theme.textSub};">${escapeHtml(k.label)}</span>
                    </div>
                `).join("")}
               </div>`
            : "";

        const bullets = Array.isArray(slide.bullets) && slide.bullets.length > 0
            ? slide.bullets
            : [slide.subtitle || "核心事项按计划推进。"];

        const bulletsHtml = bullets.map((b) => `
            <div class="slide-bullet-item" style="color:#${theme.text};">
                <span class="slide-bullet-dot" style="background:#${theme.accent};"></span>
                <span>${escapeHtml(b)}</span>
            </div>
        `).join("");

        return `
            <div class="slide-top-strip" style="background:#${theme.primary};"></div>
            <div class="slide-content-head">
                <div class="slide-eyebrow" style="color:#${theme.accent};">${escapeHtml(slide.tag || `PART 0${idx}`)}</div>
                <h2 class="slide-content-title" style="color:#${theme.text};">${escapeHtml(slide.title)}</h2>
            </div>
            ${kpiHtml}
            <div class="slide-bullets-card" style="background:#${theme.cardBg};border-color:#${theme.border};">
                ${bulletsHtml}
            </div>
            <div class="slide-footer-row" style="color:#${theme.muted};">
                <span>${escapeHtml(slide.subtitle || "P Studio 智能办公工作台")}</span>
                <span>${idx + 1} / ${total}</span>
            </div>
        `;
    }

    _renderPptStudio({ keepEditorOpen = false } = {}) {
        const slides = this.deck?.slides || [];
        if (!slides.length) return;
        const theme = PPT_THEMES[this.pptTheme] || PPT_THEMES.ocean;
        this.slideCountBadge.textContent = `${slides.length} 页`;

        this.slideThumbRail.innerHTML = "";
        slides.forEach((sl, idx) => {
            const btn = document.createElement("button");
            btn.type = "button";
            btn.className = "slide-thumb-item" + (idx === this.activeSlideIdx ? " is-active" : "");
            btn.innerHTML = `
                <span class="thumb-idx">${String(idx + 1).padStart(2, "0")} · ${escapeHtml(sl.kind === "cover" ? "封面" : (sl.kind === "closing" ? "结语" : (sl.kind === "agenda" ? "目录" : "正文")))}</span>
                <span class="thumb-title">${escapeHtml(sl.title)}</span>
            `;
            btn.addEventListener("click", () => this.goSlide(idx));
            this.slideThumbRail.appendChild(btn);
        });

        const cur = slides[this.activeSlideIdx] || slides[0];
        const isCoverOrEnd = cur.kind === "cover" || cur.kind === "closing";
        this.slideCanvas.style.background = `#${isCoverOrEnd ? theme.coverBg : theme.slideBg}`;
        this.slideCanvas.innerHTML = this._buildSlideInnerDomHtml(cur, this.activeSlideIdx, slides.length, theme);

        this.slidePageIndicator.textContent = `${this.activeSlideIdx + 1} / ${slides.length}`;
        this.prevSlideBtn.disabled = this.activeSlideIdx <= 0;
        this.nextSlideBtn.disabled = this.activeSlideIdx >= slides.length - 1;
        this.speakerNotesText.textContent = cur.notes || "本页暂无口播备注，可点击上方「编辑本页」添加提词。";

        if (!keepEditorOpen) {
            this.slideEditorBox.classList.add("is-hidden");
            this.isSlideEditing = false;
        }
    }

    enterFullscreenPresentation() {
        if (!this.deck?.slides?.length) return;
        this.isFullscreen = true;
        this.fsOverlay.classList.remove("is-hidden");
        this._renderFullscreenSlide();
        if (this.fsOverlay.requestFullscreen) {
            this.fsOverlay.requestFullscreen().catch(() => {});
        }
    }

    exitFullscreenPresentation() {
        this.isFullscreen = false;
        this.fsOverlay.classList.add("is-hidden");
        if (document.fullscreenElement && document.exitFullscreen) {
            document.exitFullscreen().catch(() => {});
        }
    }

    _renderFullscreenSlide() {
        const slides = this.deck?.slides || [];
        if (!slides.length) return;
        const theme = PPT_THEMES[this.pptTheme] || PPT_THEMES.ocean;
        const cur = slides[this.activeSlideIdx] || slides[0];
        const isCoverOrEnd = cur.kind === "cover" || cur.kind === "closing";

        this.fsSlideCanvas.style.background = `#${isCoverOrEnd ? theme.coverBg : theme.slideBg}`;
        this.fsSlideCanvas.innerHTML = this._buildSlideInnerDomHtml(cur, this.activeSlideIdx, slides.length, theme);
        this.fsPageLabel.textContent = `${this.activeSlideIdx + 1} / ${slides.length}`;
        this.fsNotesPanel.textContent = `【口播提词】${cur.notes || "暂无备注"}`;
    }

    _buildDocTitle() {
        const dept = (this.authorDeptInput.value || "").trim();
        const period = (this.periodInput.value || "").trim();
        const tplName = this.tplSelect.options[this.tplSelect.selectedIndex]?.text.split("（")[0] || "工作汇报";
        return [dept, period, tplName].filter(Boolean).join(" - ") || "工作总结汇报";
    }

    _restoreScratchpad() {
        try {
            const raw = localStorage.getItem(STORAGE_SCRATCH_KEY);
            if (!raw) return;
            const parsed = JSON.parse(raw);
            if (parsed.notes) this.rawNotesInput.value = parsed.notes;
            if (parsed.dept) this.authorDeptInput.value = parsed.dept;
            if (parsed.period) this.periodInput.value = parsed.period;
        } catch (_) {}
    }

    _persistScratchpad() {
        try {
            localStorage.setItem(STORAGE_SCRATCH_KEY, JSON.stringify({
                notes: this.rawNotesInput.value || "",
                dept: this.authorDeptInput.value || "",
                period: this.periodInput.value || ""
            }));
            this.autoSaveTag.textContent = "（已自动保存）";
        } catch (_) {}
    }

    _loadArchives() {
        try {
            const raw = localStorage.getItem(STORAGE_ARCHIVE_KEY);
            return raw ? JSON.parse(raw) : [];
        } catch (_) {
            return [];
        }
    }

    _saveArchives() {
        try {
            localStorage.setItem(STORAGE_ARCHIVE_KEY, JSON.stringify(this.archives));
        } catch (_) {}
    }

    _renderArchiveOptions() {
        this.archiveSelect.innerHTML = "";
        const head = document.createElement("option");
        head.value = "";
        head.textContent = `历史已存总结 (${this.archives.length})`;
        this.archiveSelect.appendChild(head);

        for (const item of this.archives) {
            const opt = document.createElement("option");
            opt.value = item.id;
            opt.textContent = item.title;
            this.archiveSelect.appendChild(opt);
        }
    }

    async generateReport() {
        const notes = (this.rawNotesInput.value || "").trim();
        if (!notes) {
            this._showNotice("请先在左侧输入几条工作记录、导入文件素材，或点击右上角「载入汇报示例」。", true);
            this.rawNotesInput.focus();
            return;
        }

        const tplPrompt = TEMPLATE_SPECS[this.tplSelect.value] || TEMPLATE_SPECS.weekly;
        const tonePrompt = TONE_SPECS[this.toneSelect.value] || TONE_SPECS.concise;
        const dept = (this.authorDeptInput.value || "").trim();
        const period = (this.periodInput.value || "").trim();

        const headerMeta = [
            dept ? `汇报团队/岗位：${dept}` : "",
            period ? `汇报周期：${period}` : ""
        ].filter(Boolean).join(" | ");

        const prompt = [
            "请根据下方提供的碎片工作记录与素材，撰写一份可直接用于正式发送或汇报的高质量文档。",
            `模板结构要求：${tplPrompt}`,
            `行文风格要求：${tonePrompt}`,
            headerMeta ? `文档头部信息：${headerMeta}` : ""
        ].filter(Boolean).join("\n");

        await this._runWriterAi({
            prompt,
            context: notes.slice(0, 36_000),
            loadingMsg: "正在为你整合并撰写结构化工作总结..."
        });
    }

    async refineDraft(instruction) {
        if (!this.currentDraftMd) return;
        await this._runWriterAi({
            prompt: instruction,
            context: this.currentDraftMd,
            loadingMsg: "正在按要求精修汇报正文..."
        });
    }

    async _runWriterAi({ prompt, context, loadingMsg }) {
        this.generateBtn.disabled = true;
        this.refineShortenBtn.disabled = true;
        this.refineQuantBtn.disabled = true;
        this.refinePlanBtn.disabled = true;
        this._showNotice(loadingMsg);

        try {
            const res = await callOfficeAi({
                task: "report-writer",
                prompt,
                context,
                maxTokens: 2000,
                temperature: 0.38
            });
            this._applyDraftResult(res.text);
            this._hideNotice();
        } catch (err) {
            this._showNotice(`生成未完成：${err.message || err}`, true);
        } finally {
            this.generateBtn.disabled = false;
            const hasDraft = Boolean(this.currentDraftMd);
            this.refineShortenBtn.disabled = !hasDraft;
            this.refineQuantBtn.disabled = !hasDraft;
            this.refinePlanBtn.disabled = !hasDraft;
        }
    }

    _applyDraftResult(mdText) {
        this.currentDraftMd = mdText;
        this.isEditMode = false;
        this.draftEmpty.classList.add("is-hidden");
        this.draftEditor.classList.add("is-hidden");
        this.draftProse.classList.remove("is-hidden");
        this.draftProse.innerHTML = renderMarkdownHtml(mdText);
        this.toggleEditBtn.textContent = "编辑正文";

        this.refineShortenBtn.disabled = false;
        this.refineQuantBtn.disabled = false;
        this.refinePlanBtn.disabled = false;
        this.convertDocToPptBtn.disabled = false;
        this.toggleEditBtn.disabled = false;
        this.saveArchiveBtn.disabled = false;
        this.copyBtn.disabled = false;
        this.exportWordBtn.disabled = false;
        this.exportMdBtn.disabled = false;

        // Also sync PPT deck automatically
        this.deck = markdownToSlideDeck(mdText, this._getMeta());
        this.activeSlideIdx = 0;
        this._renderPptStudio();
    }

    _showNotice(msg, isError = false) {
        this.notice.textContent = msg;
        this.notice.classList.toggle("is-error", isError);
        this.notice.classList.remove("is-hidden");
    }

    _hideNotice() {
        this.notice.classList.add("is-hidden");
    }
}

window.addEventListener("DOMContentLoaded", () => {
    new ReportWriterApp();
});
