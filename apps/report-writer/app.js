/**
 * apps/report-writer/app.js - 工作总结与周报撰写中心主逻辑
 */
import { parseAnyOfficeDocumentFile } from "/shared/office-parser.js?v=1.0.0";
import {
    initSubAppThemeSync,
    callOfficeAi,
    renderMarkdownHtml,
    exportAsWordDoc,
    exportAsMarkdown,
    copyTextToClipboard,
    sendToStudioCollaborator
} from "/shared/office-ai.js?v=1.0.0";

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
        this.archives = this._loadArchives();

        this._bindElements();
        this._restoreScratchpad();
        this._renderArchiveOptions();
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

        this.sampleBtn = document.getElementById("sampleReportBtn");
        this.importFileBtn = document.getElementById("importFileBtn");
        this.fileInput = document.getElementById("materialFileInput");
        this.escalateBtn = document.getElementById("escalateReportBtn");

        this.refineShortenBtn = document.getElementById("refineShortenBtn");
        this.refineQuantBtn = document.getElementById("refineQuantBtn");
        this.refinePlanBtn = document.getElementById("refinePlanBtn");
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

        this.sampleBtn.addEventListener("click", () => {
            this.authorDeptInput.value = SAMPLE_NOTES.dept;
            this.periodInput.value = SAMPLE_NOTES.period;
            this.rawNotesInput.value = SAMPLE_NOTES.notes;
            this._persistScratchpad();
            this.generateReport();
        });

        this.importFileBtn.addEventListener("click", () => this.fileInput.click());
        this.fileInput.addEventListener("change", async () => {
            const file = this.fileInput.files?.[0];
            if (!file) return;
            this.fileInput.value = "";
            this._showNotice(`正在从《${file.name}》提取工作素材...`);
            try {
                const profile = await parseAnyOfficeDocumentFile(file);
                const cur = (this.rawNotesInput.value || "").trim();
                const snippet = profile.text.slice(0, 6000);
                this.rawNotesInput.value = cur
                    ? `${cur}\n\n【导入附件素材：${file.name}】\n${snippet}`
                    : `【导入附件素材：${file.name}】\n${snippet}`;
                this._persistScratchpad();
                this._showNotice(`✅ 已将《${file.name}》内容导入左侧素材框，点击下方按钮即可合成总结。`);
            } catch (err) {
                this._showNotice(`导入失败：${err.message || err}`, true);
            }
        });

        this.generateBtn.addEventListener("click", () => this.generateReport());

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
            const title = this._buildDocTitle();
            exportAsWordDoc(title, this.currentDraftMd);
        });

        this.exportMdBtn.addEventListener("click", () => {
            if (!this.currentDraftMd) return;
            exportAsMarkdown(this._buildDocTitle(), this.currentDraftMd);
        });

        this.escalateBtn.addEventListener("click", () => {
            sendToStudioCollaborator({
                appId: "report-writer",
                promptText: "你好，我想在「工作总结与周报中心」里定制我们团队/公司固定格式的工作汇报模板（我可以上传一份以前的 Word/Excel 周报样表给你参考）："
            });
        });
    }

    _buildDocTitle() {
        const dept = (this.authorDeptInput.value || "").trim();
        const period = (this.periodInput.value || "").trim();
        const tplName = this.tplSelect.options[this.tplSelect.selectedIndex]?.text.split("（")[0] || "工作总结";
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
            this._showNotice("请先在左侧输入几条工作记录、导入文件素材，或点击右上角「载入碎片记录示例」。", true);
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
        this.toggleEditBtn.disabled = false;
        this.saveArchiveBtn.disabled = false;
        this.copyBtn.disabled = false;
        this.exportWordBtn.disabled = false;
        this.exportMdBtn.disabled = false;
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
