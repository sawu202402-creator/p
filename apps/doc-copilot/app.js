/**
 * apps/doc-copilot/app.js - 文档智能解读与提炼主逻辑
 */
import {
    parseAnyOfficeDocumentFile,
    buildDocumentProfile
} from "/shared/office-parser.js?v=1.0.0";
import {
    initSubAppThemeSync,
    callOfficeAi,
    renderMarkdownHtml,
    exportAsWordDoc,
    exportAsMarkdown,
    copyTextToClipboard,
    sendToStudioCollaborator,
    bindFullPageDropzone,
    initHostFileReceiver
} from "/shared/office-ai.js?v=1.2.0";
import {
    markdownToSlideDeck,
    exportDeckAsPptx
} from "/shared/office-pptx.js?v=1.1.0";

initSubAppThemeSync();

const SAMPLES = {
    meeting: {
        name: "Q4核心产品上线与渠道推广周例会纪要.docx",
        text: `# Q4 核心企业版产品上线与渠道推广跨部门周例会纪要

会议时间：2026年12月15日 14:00 - 15:30
参会部门：产品研发部、市场运营部、大客户销售部、客户成功部

## 一、 核心进度通报
1. **企业工作台 v2.4 研发进度**：核心权限模块与批量账单导出已于 12月14日 完成联调测试，整体缺陷率下降 38%，预计 **12月20日 22:00** 正式灰度上线。
2. **首批种子客户试用反馈**：华东区 12 家试点企业连续两周周活留存达 **86.5%**，客户重点好评「Excel 自动汇总」与「一键导出周报」两项能力；同时有 4 家制造业客户提出希望增加多部门合并审批表导出。

## 二、 关键决策与待办事项分工
- **研发部（负责人：林工）**：12月18日下班前完成大文件导入内存优化（目标支持 50MB 明细表不卡顿），并提供线上应急回滚预案。
- **市场部（负责人：周经理）**：12月19日前输出新版《企业办公提效白皮书》及 3 支 60 秒功能演示短视频，专项投放预算控制在 **18.5 万元** 以内。
- **销售与客成部（负责人：陈总监）**：针对 Q4 待续约的 26 家重点客户，于 12月25日前完成一轮一对一上门回访，目标季度净续约金额达 **320 万元**。

## 三、 潜在风险提示
- 年底财务封账窗口期临近（12月28日截止付款审批），部分国企客户采购走流程周期较长，需销售团队提前 7 个工作日锁定合同盖章件。`
    },
    contract: {
        name: "年度企业数据咨询与软件定制技术服务协议.docx",
        text: `# 年度企业数据咨询与软件定制技术服务协议（核心条款摘录）

甲方：华辰智造科技股份有限公司
乙方：云启数智软件技术有限公司

## 第一条 服务范围与交付标准
1.1 乙方为甲方提供年度经营分析看板定制、日常文档自动化工具开发及季度数据治理驻场支持服务。
1.2 核心一期系统须于合同签订后 **30 个自然日** 内完成部署上线；验收标准以双方签字确认的《功能验收清单》为准，系统月度可用性不得低于 **99.5%**。

## 第二条 合同金额与付款节点
2.1 本协议含税总金额为人民币 **480,000.00 元**（大写：肆拾捌万元整，含 6% 增值税专用发票）。
2.2 付款分三期执行：
- 首付款（40%，即 192,000 元）：合同双方法定代表人或授权代表签章后 10 个工作日内支付；
- 上线款（40%，即 192,000 元）：一期系统上线试运行满 15 日且无重大阻塞性故障后 10 个工作日内支付；
- 尾款（20%，即 96,000 元）：年度服务期满并通过终验后 15 个工作日内结清。

## 第三条 保密义务与违约责任
3.1 未经甲方书面许可，乙方不得将甲方任何业务经营数据、财务报表或员工信息留存于非授权第三方服务器，保密期限自本协议终止后延续 **5 年**。
3.2 若乙方逾期交付超过 10 个工作日，每逾期一日按合同总额的 **0.1%** 向甲方支付违约金；逾期超过 30 日，甲方有权单方解除协议并要求退还已付款项。
3.3 争议解决条款：双方协商不成的，提交甲方所在地人民法院诉讼解决。（注：目前尚未明确约定免费维保期满后的次年续费折扣上限）`
    }
};

const MODE_PROMPTS = {
    executive: {
        title: "核心高管摘要",
        prompt: "请对以下文档进行高管级精炼总结，输出包含：\n1. **一句话核心主旨**；\n2. **核心要点提炼（3～6条，保留原文关键数字、百分比、金额与时间节点）**；\n3. **核心结论与建议关注点**。"
    },
    actions: {
        title: "待办与责任拆解",
        prompt: "请从以下文档中提取所有具体的行动项、分工、交付物与时间节点，使用 **Markdown 表格**（列包含：事项名称 | 责任部门/人 | 截止时间/节点 | 交付标准/目标）输出，并在表格下方列出需跨部门协同对齐的重点事项。"
    },
    risk: {
        title: "风险与关键条款核查",
        prompt: "请站在专业法务与业务风控视角审阅以下文档，结构化输出：\n1. **关键权利义务与核心金额/期限指标**；\n2. **潜在执行风险、模糊口径或缺失条款提醒**；\n3. **具体的修改或跟进核实建议**。"
    },
    polish: {
        title: "正式公文与汇报润色",
        prompt: "请将以下文档内容重写润色为一篇结构严谨、逻辑清晰、措辞专业得体的正式职场汇报文档（保留全部核心事实与数据，优化段落层次与小标题）。"
    }
};

class DocCopilotApp {
    constructor() {
        this.currentMode = "executive";
        this.currentFileName = "未命名文档";
        this.lastResultMd = "";
        this._debounceTimer = null;

        this._bindElements();
        this._bindEvents();
    }

    _bindElements() {
        this.dropBox = document.getElementById("fileDropBox");
        this.fileInput = document.getElementById("docFileInput");
        this.pickBtn = document.getElementById("pickDocBtn");
        this.sourceInput = document.getElementById("docSourceInput");
        this.clearBtn = document.getElementById("clearSourceBtn");

        this.statFileName = document.getElementById("statFileName");
        this.statChars = document.getElementById("statChars");
        this.statParas = document.getElementById("statParas");
        this.statReadTime = document.getElementById("statReadTime");

        this.structureBox = document.getElementById("structureBox");
        this.outlineWrap = document.getElementById("outlineWrap");
        this.outlineChips = document.getElementById("outlineChips");
        this.keywordsWrap = document.getElementById("keywordsWrap");
        this.keywordChips = document.getElementById("keywordChips");

        this.modeTabs = Array.from(document.querySelectorAll(".mode-tab"));
        this.runBtn = document.getElementById("runAnalyzeBtn");
        this.copyBtn = document.getElementById("copyResultBtn");
        this.exportWordBtn = document.getElementById("exportWordBtn");
        this.exportPptxDocBtn = document.getElementById("exportPptxDocBtn");
        this.exportMdBtn = document.getElementById("exportMdBtn");

        this.statusNotice = document.getElementById("statusNotice");
        this.resultEmpty = document.getElementById("resultEmpty");
        this.resultProse = document.getElementById("resultProse");

        this.qaForm = document.getElementById("qaForm");
        this.qaInput = document.getElementById("qaInput");
        this.qaSubmitBtn = document.getElementById("qaSubmitBtn");

        this.sampleMeetingBtn = document.getElementById("sampleMeetingBtn");
        this.sampleContractBtn = document.getElementById("sampleContractBtn");
        this.escalateBtn = document.getElementById("escalateDocBtn");
    }

    _bindEvents() {
        this.pickBtn.addEventListener("click", (ev) => {
            ev.stopPropagation();
            this.fileInput.click();
        });
        this.dropBox.addEventListener("click", () => this.fileInput.click());

        this.fileInput.addEventListener("change", () => {
            if (this.fileInput.files && this.fileInput.files.length > 0) {
                this.handleFilesImport(Array.from(this.fileInput.files));
                this.fileInput.value = "";
            }
        });

        bindFullPageDropzone({
            onFiles: (files) => this.handleFilesImport(files),
            title: "松开鼠标，直接上传并解析办公文档",
            subtitle: "支持 Word (.docx)、PPT (.pptx)、PDF、Excel (.xlsx/.csv)、Markdown 与 TXT"
        });

        initHostFileReceiver((files) => this.handleFilesImport(files));

        this.sourceInput.addEventListener("input", () => {
            clearTimeout(this._debounceTimer);
            this._debounceTimer = setTimeout(() => {
                this.refreshLocalProfile(this.currentFileName === "未命名文档" ? "手动粘贴文本" : this.currentFileName);
            }, 180);
        });

        this.clearBtn.addEventListener("click", () => {
            this.sourceInput.value = "";
            this.currentFileName = "未命名文档";
            this.refreshLocalProfile("未导入文件（可直接粘贴）");
            this._hideNotice();
        });

        this.sampleMeetingBtn.addEventListener("click", () => {
            this.currentFileName = SAMPLES.meeting.name;
            this.sourceInput.value = SAMPLES.meeting.text;
            this.refreshLocalProfile(this.currentFileName);
            this.runAnalysis();
        });

        this.sampleContractBtn.addEventListener("click", () => {
            this.currentFileName = SAMPLES.contract.name;
            this.sourceInput.value = SAMPLES.contract.text;
            this.refreshLocalProfile(this.currentFileName);
            this.selectMode("risk");
            this.runAnalysis();
        });

        for (const tab of this.modeTabs) {
            tab.addEventListener("click", () => {
                this.selectMode(tab.dataset.mode);
            });
        }

        this.runBtn.addEventListener("click", () => this.runAnalysis());

        this.qaForm.addEventListener("submit", (ev) => {
            ev.preventDefault();
            const q = (this.qaInput.value || "").trim();
            if (!q) {
                this.qaInput.focus();
                return;
            }
            this.runCustomQuestion(q);
        });

        this.copyBtn.addEventListener("click", async () => {
            if (!this.lastResultMd) return;
            await copyTextToClipboard(this.lastResultMd);
            const orig = this.copyBtn.textContent;
            this.copyBtn.textContent = "已复制 ✓";
            setTimeout(() => { this.copyBtn.textContent = orig; }, 1500);
        });

        this.exportWordBtn.addEventListener("click", () => {
            if (!this.lastResultMd) return;
            const base = this.currentFileName.replace(/\.[^.]+$/, "") || "文档解读报告";
            exportAsWordDoc(`${base} - ${MODE_PROMPTS[this.currentMode]?.title || "智能提炼"}`, this.lastResultMd);
        });

        this.exportPptxDocBtn.addEventListener("click", () => {
            if (!this.lastResultMd) return;
            const base = this.currentFileName.replace(/\.[^.]+$/, "") || "文档汇报演示";
            const deck = markdownToSlideDeck(this.lastResultMd, {
                title: base,
                period: MODE_PROMPTS[this.currentMode]?.title || "智能解读汇报"
            });
            exportDeckAsPptx(deck, "ocean", `${base}_PPT汇报`);
        });

        this.exportMdBtn.addEventListener("click", () => {
            if (!this.lastResultMd) return;
            const base = this.currentFileName.replace(/\.[^.]+$/, "") || "文档解读报告";
            exportAsMarkdown(`${base}_提炼结果`, this.lastResultMd);
        });

        this.escalateBtn.addEventListener("click", () => {
            const snippet = (this.sourceInput.value || "").trim().slice(0, 180);
            const hint = snippet
                ? `我有一份文档《${this.currentFileName}》（开头摘要：${snippet.replace(/\s+/g, " ")}...），希望请你帮我深度处理 / 定制一个专属文档处理功能：`
                : "你好，我有一批日常办公文档需要深度处理或定制专属解析模板，具体需求如下：";
            sendToStudioCollaborator({
                appId: "doc-copilot",
                promptText: hint
            });
        });
    }

    selectMode(mode) {
        if (!MODE_PROMPTS[mode]) return;
        this.currentMode = mode;
        for (const tab of this.modeTabs) {
            tab.classList.toggle("is-active", tab.dataset.mode === mode);
        }
    }

    async handleFilesImport(files) {
        const list = Array.from(files || []).filter(Boolean);
        if (list.length === 0) return;
        if (list.length === 1) {
            return await this.handleFileImport(list[0]);
        }

        this._showNotice(`正在批量解析 ${list.length} 份办公文档...`);
        try {
            const blocks = [];
            let totalTables = 0;
            for (const f of list) {
                const p = await parseAnyOfficeDocumentFile(f);
                totalTables += p.tables.length;
                blocks.push(`# 文档：${f.name}\n\n${p.text}`);
            }
            const mergedText = blocks.join("\n\n---\n\n");
            const label = `${list[0].name} 等 ${list.length} 份文档`;
            this.currentFileName = label;
            this.sourceInput.value = mergedText;
            const mergedProfile = buildDocumentProfile(mergedText, { fileName: label });
            this._applyProfileToDom(mergedProfile);
            this._showNotice(`✅ 已合并导入 ${list.length} 份文档（共 ${mergedProfile.charCount} 字${totalTables ? `，含 ${totalTables} 张表格` : ""}）`);
        } catch (err) {
            this._showNotice(`解析失败：${err.message || err}`, true);
        }
    }

    async handleFileImport(file) {
        this._showNotice(`正在本地解析《${file.name}》...`);
        try {
            const profile = await parseAnyOfficeDocumentFile(file);
            this.currentFileName = file.name;
            this.sourceInput.value = profile.text;
            this._applyProfileToDom(profile);
            this._showNotice(`✅ 已解析 ${profile.format}《${file.name}》（共 ${profile.charCount} 字${profile.tables.length ? `，含 ${profile.tables.length} 张表格` : ""}）`);
        } catch (err) {
            this._showNotice(`解析失败：${err.message || err}`, true);
        }
    }

    refreshLocalProfile(labelName) {
        const raw = this.sourceInput.value || "";
        if (!raw.trim()) {
            this.statFileName.textContent = labelName || "未导入文件";
            this.statChars.textContent = "0";
            this.statParas.textContent = "0";
            this.statReadTime.textContent = "0 分钟";
            this.structureBox.classList.add("is-hidden");
            return;
        }
        const profile = buildDocumentProfile(raw, { fileName: labelName });
        this._applyProfileToDom(profile);
    }

    _applyProfileToDom(profile) {
        this.statFileName.textContent = profile.fileName;
        this.statChars.textContent = profile.charCount.toLocaleString();
        this.statParas.textContent = String(profile.paragraphCount);
        this.statReadTime.textContent = `约 ${profile.readingMinutes} 分钟`;

        const hasOutline = profile.outline.length > 0;
        const hasKeywords = profile.keywords.length > 0;

        if (!hasOutline && !hasKeywords) {
            this.structureBox.classList.add("is-hidden");
            return;
        }
        this.structureBox.classList.remove("is-hidden");

        this.outlineWrap.classList.toggle("is-hidden", !hasOutline);
        this.outlineChips.innerHTML = "";
        for (const item of profile.outline.slice(0, 8)) {
            const chip = document.createElement("button");
            chip.type = "button";
            chip.className = "mini-chip";
            chip.textContent = item.title.slice(0, 26);
            chip.title = "点击围绕该章节提问";
            chip.addEventListener("click", () => {
                this.qaInput.value = `请重点提炼「${item.title}」这一部分的要点与细节`;
                this.qaInput.focus();
            });
            this.outlineChips.appendChild(chip);
        }

        this.keywordsWrap.classList.toggle("is-hidden", !hasKeywords);
        this.keywordChips.innerHTML = "";
        for (const kw of profile.keywords.slice(0, 10)) {
            const chip = document.createElement("button");
            chip.type = "button";
            chip.className = "mini-chip";
            chip.textContent = `${kw.word} (${kw.count})`;
            chip.title = "点击询问该关键词相关内容";
            chip.addEventListener("click", () => {
                this.qaInput.value = `文档中关于「${kw.word}」提到了哪些具体要求或数据？`;
                this.qaInput.focus();
            });
            this.keywordChips.appendChild(chip);
        }
    }

    async runAnalysis() {
        const content = (this.sourceInput.value || "").trim();
        if (!content) {
            this._showNotice("请先在左侧拖入办公文档、粘贴正文，或点击右上角「载入示例」体验。", true);
            this.sourceInput.focus();
            return;
        }

        const cfg = MODE_PROMPTS[this.currentMode] || MODE_PROMPTS.executive;
        await this._executeAiTask({
            prompt: cfg.prompt,
            context: content.slice(0, 42_000),
            loadingText: `正在执行「${cfg.title}」分析...`
        });
    }

    async runCustomQuestion(question) {
        const content = (this.sourceInput.value || "").trim();
        if (!content) {
            this._showNotice("请先在左侧导入或粘贴需要提问的文档内容。", true);
            return;
        }
        await this._executeAiTask({
            prompt: `请严格依据下方提供的文档原文，准确、清晰地回答以下问题（如原文未提及请如实说明）：\n\n【用户提问】：${question}`,
            context: content.slice(0, 42_000),
            loadingText: `正在检索全文回答：「${question.slice(0, 28)}」...`
        });
        this.qaInput.value = "";
    }

    async _executeAiTask({ prompt, context, loadingText }) {
        this.runBtn.disabled = true;
        this.qaSubmitBtn.disabled = true;
        this._showNotice(loadingText);

        try {
            const res = await callOfficeAi({
                task: "doc-summary",
                prompt,
                context,
                maxTokens: 1800,
                temperature: 0.3
            });
            this.lastResultMd = res.text;
            this.resultEmpty.classList.add("is-hidden");
            this.resultProse.classList.remove("is-hidden");
            this.resultProse.innerHTML = renderMarkdownHtml(res.text);

            this.copyBtn.disabled = false;
            this.exportWordBtn.disabled = false;
            this.exportPptxDocBtn.disabled = false;
            this.exportMdBtn.disabled = false;
            this._hideNotice();
        } catch (err) {
            this._showNotice(`处理未完成：${err.message || err}`, true);
        } finally {
            this.runBtn.disabled = false;
            this.qaSubmitBtn.disabled = false;
        }
    }

    _showNotice(msg, isError = false) {
        this.statusNotice.textContent = msg;
        this.statusNotice.classList.toggle("is-error", isError);
        this.statusNotice.classList.remove("is-hidden");
    }

    _hideNotice() {
        this.statusNotice.classList.add("is-hidden");
    }
}

window.addEventListener("DOMContentLoaded", () => {
    new DocCopilotApp();
});
