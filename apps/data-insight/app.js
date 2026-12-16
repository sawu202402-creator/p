/**
 * apps/data-insight/app.js - 表格数据透视与智能总结主逻辑
 */
import {
    parseAnySpreadsheetFile,
    parseDelimitedText
} from "/shared/office-parser.js?v=1.0.0";
import {
    initSubAppThemeSync,
    callOfficeAi,
    renderMarkdownHtml,
    escapeHtml,
    exportAsWordDoc,
    exportAsMarkdown,
    exportAsCsv,
    copyTextToClipboard,
    sendToStudioCollaborator
} from "/shared/office-ai.js?v=1.0.0";

initSubAppThemeSync();

const SAMPLE_DATASETS = {
    sales: {
        name: "2026年Q4各区域销售签约与回款明细表.csv",
        csv: `签约日期,所属区域,产品线,销售负责人,客户名称,签约金额,已回款金额,毛利率(%)
2026-10-08,华东大区,企业旗舰版,张明远,星海精密制造,380000,380000,72.5
2026-10-15,华南大区,数智专业版,李思涵,粤港跨境物流,245000,220000,68.0
2026-10-22,华北大区,企业旗舰版,王泽宇,京华能源集团,520000,416000,74.2
2026-11-03,华东大区,协同标准版,陈佳琪,江南纺织服饰,128000,128000,64.0
2026-11-11,华东大区,企业旗舰版,张明远,沪上新材科技,460000,460000,73.8
2026-11-18,西南大区,数智专业版,赵一鸣,蜀都医药连锁,195000,156000,66.5
2026-11-26,华南大区,企业旗舰版,李思涵,鹏城智能硬件,410000,369000,71.0
2026-12-02,华北大区,数智专业版,王泽宇,北方重工装备,285000,228000,67.4
2026-12-07,华东大区,数智专业版,陈佳琪,苏杭电商供应链,268000,268000,69.5
2026-12-11,华中大区,协同标准版,刘畅,江城汽车零部件,142000,113600,63.2
2026-12-14,华南大区,协同标准版,李思涵,珠江食品饮料,156000,156000,65.0
2026-12-15,华东大区,企业旗舰版,张明远,远东半导体科技,640000,576000,76.0`
    },
    budget: {
        name: "各部门月度费用预算执行对比表.csv",
        csv: `月份,预算部门,费用科目,月度预算额,实际发生额,审批笔数
2026-10,产品研发部,云资源与算力,120000,114500,14
2026-10,市场运营部,渠道获客投放,180000,196400,28
2026-10,大客户销售部,差旅与业务招待,95000,88200,42
2026-10,职能管理部,办公行政与培训,45000,41800,19
2026-11,产品研发部,云资源与算力,120000,118900,16
2026-11,市场运营部,渠道获客投放,180000,212000,33
2026-11,大客户销售部,差旅与业务招待,95000,104500,51
2026-11,职能管理部,办公行政与培训,45000,43200,17
2026-12,产品研发部,云资源与算力,130000,126800,15
2026-12,市场运营部,渠道获客投放,200000,194200,29
2026-12,大客户销售部,差旅与业务招待,110000,106800,47
2026-12,职能管理部,办公行政与培训,50000,46500,21`
    }
};

function parseCleanNumber(raw) {
    if (typeof raw === "number") return Number.isFinite(raw) ? raw : NaN;
    const s = String(raw ?? "").trim();
    if (!s) return NaN;
    const cleaned = s.replace(/[¥$€£,，\s%]/g, "");
    if (!/^[-+]?\d*(\.\d+)?$/.test(cleaned) || cleaned === "" || cleaned === "-" || cleaned === "+") {
        return NaN;
    }
    return Number(cleaned);
}

function formatNum(n) {
    if (!Number.isFinite(n)) return "--";
    if (Math.abs(n) >= 10000 && Number.isInteger(Math.round(n * 100) / 100)) {
        return n.toLocaleString("zh-CN", { maximumFractionDigits: 2 });
    }
    return n.toLocaleString("zh-CN", { maximumFractionDigits: 2 });
}

class DataInsightApp {
    constructor() {
        this.workbook = null;
        this.activeSheetIdx = 0;
        this.chartType = "bar";
        this.tableView = "pivot"; // "pivot" | "raw"
        this.pivotRows = [];
        this.currentStats = null;
        this.lastInsightMd = "";

        this._bindElements();
        this._bindEvents();
        window.addEventListener("resize", () => this.drawChart());
        window.addEventListener("message", (ev) => {
            if (ev.data?.type === "p-studio:theme") {
                setTimeout(() => this.drawChart(), 30);
            }
        });
    }

    _bindElements() {
        this.dropZone = document.getElementById("dataDropZone");
        this.fileInput = document.getElementById("sheetFileInput");
        this.pickBtn = document.getElementById("pickSheetBtn");
        this.datasetTitle = document.getElementById("datasetTitle");
        this.datasetMeta = document.getElementById("datasetMeta");
        this.sheetTabs = document.getElementById("sheetTabs");

        this.kpiRows = document.getElementById("kpiRows");
        this.kpiRowsSub = document.getElementById("kpiRowsSub");
        this.kpiSumLabel = document.getElementById("kpiSumLabel");
        this.kpiSum = document.getElementById("kpiSum");
        this.kpiSumSub = document.getElementById("kpiSumSub");
        this.kpiAvg = document.getElementById("kpiAvg");
        this.kpiMedianSub = document.getElementById("kpiMedianSub");
        this.kpiTopGroup = document.getElementById("kpiTopGroup");
        this.kpiTopShare = document.getElementById("kpiTopShare");

        this.dimSelect = document.getElementById("dimSelect");
        this.metricSelect = document.getElementById("metricSelect");
        this.aggSelect = document.getElementById("aggSelect");
        this.chartBtns = Array.from(document.querySelectorAll(".chart-btn"));
        this.canvas = document.getElementById("pivotCanvas");

        this.tabPivotTable = document.getElementById("tabPivotTable");
        this.tabRawTable = document.getElementById("tabRawTable");
        this.downloadChartBtn = document.getElementById("downloadChartBtn");
        this.exportPivotCsvBtn = document.getElementById("exportPivotCsvBtn");
        this.tableScrollBox = document.getElementById("tableScrollBox");

        this.generateInsightBtn = document.getElementById("generateInsightBtn");
        this.customFocusInput = document.getElementById("customFocusInput");
        this.aiNotice = document.getElementById("aiNotice");
        this.aiEmptyState = document.getElementById("aiEmptyState");
        this.aiReportProse = document.getElementById("aiReportProse");
        this.copyInsightBtn = document.getElementById("copyInsightBtn");
        this.exportInsightWordBtn = document.getElementById("exportInsightWordBtn");
        this.exportInsightMdBtn = document.getElementById("exportInsightMdBtn");

        this.sampleSalesBtn = document.getElementById("sampleSalesBtn");
        this.sampleBudgetBtn = document.getElementById("sampleBudgetBtn");
        this.openPasteModalBtn = document.getElementById("openPasteModalBtn");
        this.escalateDataBtn = document.getElementById("escalateDataBtn");

        this.pasteModal = document.getElementById("pasteModal");
        this.pasteTextarea = document.getElementById("pasteTextarea");
        this.closePasteModalBtn = document.getElementById("closePasteModalBtn");
        this.cancelPasteBtn = document.getElementById("cancelPasteBtn");
        this.confirmPasteBtn = document.getElementById("confirmPasteBtn");
    }

    _bindEvents() {
        this.pickBtn.addEventListener("click", (ev) => {
            ev.stopPropagation();
            this.fileInput.click();
        });
        this.dropZone.addEventListener("click", (ev) => {
            if (ev.target.closest(".sheet-tabs")) return;
            this.fileInput.click();
        });

        this.fileInput.addEventListener("change", () => {
            if (this.fileInput.files && this.fileInput.files[0]) {
                this.loadSpreadsheetFile(this.fileInput.files[0]);
                this.fileInput.value = "";
            }
        });

        this.dropZone.addEventListener("dragover", (ev) => {
            ev.preventDefault();
            this.dropZone.classList.add("is-dragover");
        });
        this.dropZone.addEventListener("dragleave", () => {
            this.dropZone.classList.remove("is-dragover");
        });
        this.dropZone.addEventListener("drop", (ev) => {
            ev.preventDefault();
            this.dropZone.classList.remove("is-dragover");
            const f = ev.dataTransfer?.files?.[0];
            if (f) this.loadSpreadsheetFile(f);
        });

        this.sampleSalesBtn.addEventListener("click", () => this.loadSample("sales"));
        this.sampleBudgetBtn.addEventListener("click", () => this.loadSample("budget"));

        this.openPasteModalBtn.addEventListener("click", () => {
            this.pasteModal.classList.remove("is-hidden");
            setTimeout(() => this.pasteTextarea.focus(), 30);
        });
        const closePaste = () => this.pasteModal.classList.add("is-hidden");
        this.closePasteModalBtn.addEventListener("click", closePaste);
        this.cancelPasteBtn.addEventListener("click", closePaste);
        this.confirmPasteBtn.addEventListener("click", () => {
            const raw = (this.pasteTextarea.value || "").trim();
            if (!raw) return;
            try {
                const sheet = parseDelimitedText(raw, { sheetName: "剪贴板粘贴数据" });
                this.applyWorkbook({
                    fileName: "剪贴板粘贴数据表",
                    format: "粘贴数据",
                    sheets: [sheet]
                });
                closePaste();
            } catch (err) {
                alert(`粘贴解析失败：${err.message || err}`);
            }
        });

        this.dimSelect.addEventListener("change", () => this.recomputePivot());
        this.metricSelect.addEventListener("change", () => this.recomputePivot());
        this.aggSelect.addEventListener("change", () => this.recomputePivot());

        for (const btn of this.chartBtns) {
            btn.addEventListener("click", () => {
                this.chartType = btn.dataset.chart;
                for (const b of this.chartBtns) b.classList.toggle("is-active", b === btn);
                this.drawChart();
            });
        }

        this.tabPivotTable.addEventListener("click", () => {
            this.tableView = "pivot";
            this.tabPivotTable.classList.add("is-tab-on");
            this.tabRawTable.classList.remove("is-tab-on");
            this.renderTable();
        });
        this.tabRawTable.addEventListener("click", () => {
            this.tableView = "raw";
            this.tabRawTable.classList.add("is-tab-on");
            this.tabPivotTable.classList.remove("is-tab-on");
            this.renderTable();
        });

        this.downloadChartBtn.addEventListener("click", () => {
            const url = this.canvas.toDataURL("image/png");
            const a = document.createElement("a");
            a.href = url;
            a.download = `${(this.workbook?.fileName || "数据透视图").replace(/\.[^.]+$/, "")}_图表.png`;
            a.click();
        });

        this.exportPivotCsvBtn.addEventListener("click", () => {
            if (!this.pivotRows.length) return;
            const dim = this.dimSelect.value;
            const met = this.metricSelect.value;
            const headers = ["排名", dim, `${met} (${this.aggSelect.value.toUpperCase()})`, "记录笔数", "占比(%)"];
            const rows = this.pivotRows.map((r, idx) => [
                idx + 1,
                r.group,
                Math.round(r.value * 100) / 100,
                r.count,
                (r.share * 100).toFixed(1) + "%"
            ]);
            exportAsCsv(`${(this.workbook?.fileName || "数据汇总").replace(/\.[^.]+$/, "")}_按${dim}透视`, headers, rows);
        });

        this.generateInsightBtn.addEventListener("click", () => this.runAiDataSummary());

        this.copyInsightBtn.addEventListener("click", async () => {
            if (!this.lastInsightMd) return;
            await copyTextToClipboard(this.lastInsightMd);
            const orig = this.copyInsightBtn.textContent;
            this.copyInsightBtn.textContent = "已复制 ✓";
            setTimeout(() => { this.copyInsightBtn.textContent = orig; }, 1500);
        });

        this.exportInsightWordBtn.addEventListener("click", () => {
            if (!this.lastInsightMd) return;
            const title = `${(this.workbook?.fileName || "业务数据").replace(/\.[^.]+$/, "")} - 数据分析总结报告`;
            exportAsWordDoc(title, this.lastInsightMd);
        });

        this.exportInsightMdBtn.addEventListener("click", () => {
            if (!this.lastInsightMd) return;
            const title = `${(this.workbook?.fileName || "业务数据").replace(/\.[^.]+$/, "")}_数据总结`;
            exportAsMarkdown(title, this.lastInsightMd);
        });

        this.escalateDataBtn.addEventListener("click", () => {
            const summaryLine = this.currentStats
                ? `我当前正在分析《${this.workbook?.fileName}》（共 ${this.currentStats.rowCount} 行，按「${this.dimSelect.value}」汇总「${this.metricSelect.value}」总计 ${formatNum(this.currentStats.sum)}），希望请你帮我定制一个专属数据看板或处理规则：`
                : "你好，我有一份日常业务 Excel / CSV 数据表希望发给你帮我做深度合并处理或定制专属可视化看板：";
            sendToStudioCollaborator({
                appId: "data-insight",
                promptText: summaryLine
            });
        });

        // Default load Sales sample on initial boot so desktop charts & KPIs look alive immediately
        this.loadSample("sales", { silentAi: true });
    }

    loadSample(key, { silentAi = false } = {}) {
        const s = SAMPLE_DATASETS[key];
        if (!s) return;
        const sheet = parseDelimitedText(s.csv, { sheetName: key === "sales" ? "区域销售明细" : "预算执行明细" });
        this.applyWorkbook({
            fileName: s.name,
            format: "内置示例数据表",
            sheets: [sheet]
        });
        if (!silentAi) {
            this.runAiDataSummary();
        }
    }

    async loadSpreadsheetFile(file) {
        try {
            const wb = await parseAnySpreadsheetFile(file);
            this.applyWorkbook(wb);
        } catch (err) {
            this._showNotice(`导入失败：${err.message || err}`, true);
        }
    }

    applyWorkbook(wb) {
        this.workbook = wb;
        this.activeSheetIdx = 0;
        this.renderSheetTabs();
        this.setupActiveSheet();
    }

    renderSheetTabs() {
        const sheets = this.workbook?.sheets || [];
        if (sheets.length <= 1) {
            this.sheetTabs.classList.add("is-hidden");
            this.sheetTabs.innerHTML = "";
            return;
        }
        this.sheetTabs.classList.remove("is-hidden");
        this.sheetTabs.innerHTML = "";
        sheets.forEach((sh, idx) => {
            const btn = document.createElement("button");
            btn.type = "button";
            btn.className = "sheet-tab-btn" + (idx === this.activeSheetIdx ? " is-active" : "");
            btn.textContent = sh.name;
            btn.addEventListener("click", (ev) => {
                ev.stopPropagation();
                this.activeSheetIdx = idx;
                this.renderSheetTabs();
                this.setupActiveSheet();
            });
            this.sheetTabs.appendChild(btn);
        });
    }

    setupActiveSheet() {
        const sheet = this.workbook?.sheets?.[this.activeSheetIdx];
        if (!sheet) return;

        this.datasetTitle.textContent = `${this.workbook.fileName} · 工作表「${sheet.name}」`;
        this.datasetMeta.textContent = `${this.workbook.format} · 共 ${sheet.rows.length} 行有效记录，${sheet.headers.length} 个字段`;

        const numericCols = [];
        const dimCols = [];

        for (const h of sheet.headers) {
            let numCount = 0;
            let nonEmpty = 0;
            for (const r of sheet.rows.slice(0, 120)) {
                const raw = String(r[h] ?? "").trim();
                if (!raw) continue;
                nonEmpty++;
                if (Number.isFinite(parseCleanNumber(raw))) numCount++;
            }
            if (nonEmpty > 0 && numCount / nonEmpty >= 0.7) {
                numericCols.push(h);
            } else {
                dimCols.push(h);
            }
        }

        const allDims = dimCols.length > 0 ? dimCols : sheet.headers;
        const allMetrics = numericCols.length > 0 ? numericCols : sheet.headers;

        this.dimSelect.innerHTML = "";
        for (const d of allDims) {
            const opt = document.createElement("option");
            opt.value = d;
            opt.textContent = d;
            this.dimSelect.appendChild(opt);
        }
        // Prefer category column (like 所属区域 / 预算部门) over pure date column as initial dimension
        const preferredDim = allDims.find((d) => !/(日期|时间|date|编号|客户名称)/i.test(d)) || allDims[0];
        if (preferredDim) this.dimSelect.value = preferredDim;

        this.metricSelect.innerHTML = "";
        for (const m of allMetrics) {
            const opt = document.createElement("option");
            opt.value = m;
            opt.textContent = m;
            this.metricSelect.appendChild(opt);
        }
        if (numericCols.length === 0) {
            this.aggSelect.value = "count";
        }

        this.generateInsightBtn.disabled = false;
        this.downloadChartBtn.disabled = false;
        this.exportPivotCsvBtn.disabled = false;

        this.recomputePivot();
    }

    recomputePivot() {
        const sheet = this.workbook?.sheets?.[this.activeSheetIdx];
        if (!sheet) return;

        const dim = this.dimSelect.value;
        const met = this.metricSelect.value;
        const agg = this.aggSelect.value;

        const allNums = [];
        const groups = new Map();

        for (const row of sheet.rows) {
            const gKey = String(row[dim] ?? "").trim() || "(未填写)";
            const num = parseCleanNumber(row[met]);
            if (Number.isFinite(num)) allNums.push(num);

            if (!groups.has(gKey)) {
                groups.set(gKey, { group: gKey, sum: 0, count: 0, numCount: 0, max: -Infinity, min: Infinity });
            }
            const g = groups.get(gKey);
            g.count += 1;
            if (Number.isFinite(num)) {
                g.sum += num;
                g.numCount += 1;
                if (num > g.max) g.max = num;
                if (num < g.min) g.min = num;
            }
        }

        const sortedNums = [...allNums].sort((a, b) => a - b);
        const totalSum = allNums.reduce((a, b) => a + b, 0);
        const avg = allNums.length ? totalSum / allNums.length : 0;
        const median = sortedNums.length
            ? (sortedNums.length % 2 === 1
                ? sortedNums[(sortedNums.length - 1) / 2]
                : (sortedNums[sortedNums.length / 2 - 1] + sortedNums[sortedNums.length / 2]) / 2)
            : 0;

        const outRows = [];
        for (const g of groups.values()) {
            let val = 0;
            if (agg === "sum") val = g.sum;
            else if (agg === "avg") val = g.numCount ? g.sum / g.numCount : 0;
            else if (agg === "count") val = g.count;
            else if (agg === "max") val = Number.isFinite(g.max) ? g.max : 0;
            outRows.push({ ...g, value: val });
        }

        outRows.sort((a, b) => b.value - a.value);
        const positiveTotal = outRows.reduce((acc, r) => acc + Math.max(0, r.value), 0) || 1;
        for (const r of outRows) {
            r.share = Math.max(0, r.value) / positiveTotal;
        }

        this.pivotRows = outRows;
        this.currentStats = {
            rowCount: sheet.rows.length,
            colCount: sheet.headers.length,
            dim,
            met,
            agg,
            sum: totalSum,
            avg,
            median,
            min: sortedNums[0] ?? 0,
            max: sortedNums[sortedNums.length - 1] ?? 0,
            groupCount: outRows.length
        };

        this.kpiRows.textContent = `${sheet.rows.length} 行 × ${sheet.headers.length} 列`;
        this.kpiRowsSub.textContent = `按「${dim}」聚合为 ${outRows.length} 个分组`;
        this.kpiSumLabel.textContent = `「${met}」累计总和`;
        this.kpiSum.textContent = allNums.length ? formatNum(totalSum) : `${sheet.rows.length} 笔`;
        this.kpiSumSub.textContent = allNums.length ? `单笔极值：${formatNum(this.currentStats.min)} ~ ${formatNum(this.currentStats.max)}` : "文本计数模式";
        this.kpiAvg.textContent = allNums.length ? formatNum(avg) : "--";
        this.kpiMedianSub.textContent = allNums.length ? `中位数：${formatNum(median)}` : "无数值分布";

        const top1 = outRows[0];
        if (top1) {
            this.kpiTopGroup.textContent = top1.group;
            this.kpiTopShare.textContent = `${formatNum(top1.value)}（占比 ${(top1.share * 100).toFixed(1)}%）`;
        } else {
            this.kpiTopGroup.textContent = "--";
            this.kpiTopShare.textContent = "--";
        }

        this.drawChart();
        this.renderTable();
    }

    drawChart() {
        const canvas = this.canvas;
        if (!canvas) return;
        const rect = canvas.parentElement.getBoundingClientRect();
        const dpr = window.devicePixelRatio || 1;
        const W = Math.max(280, Math.floor(rect.width - 16));
        const H = Math.max(190, Math.floor(rect.height - 16));
        canvas.width = W * dpr;
        canvas.height = H * dpr;
        const ctx = canvas.getContext("2d");
        ctx.scale(dpr, dpr);
        ctx.clearRect(0, 0, W, H);

        const isDark = document.documentElement.dataset.theme === "dark";
        const textColor = isDark ? "#cbd5e1" : "#334155";
        const mutedColor = isDark ? "#64748b" : "#94a3b8";
        const gridColor = isDark ? "rgba(148,163,184,0.14)" : "#e2e8f0";
        const palette = ["#2563eb", "#059669", "#7c3aed", "#d97706", "#0891b2", "#db2777", "#4f46e5", "#65a30d"];

        const topItems = this.pivotRows.slice(0, 10);
        if (topItems.length === 0) return;

        if (this.chartType === "donut") {
            const cx = Math.min(W * 0.34, H * 0.55);
            const cy = H / 2;
            const rOuter = Math.min(cx - 18, H * 0.4);
            const rInner = rOuter * 0.56;
            let angle = -Math.PI / 2;
            const sliceItems = this.pivotRows.slice(0, 7);
            const totalVal = sliceItems.reduce((s, x) => s + Math.max(0, x.value), 0) || 1;

            sliceItems.forEach((item, idx) => {
                const sweep = (Math.max(0, item.value) / totalVal) * Math.PI * 2;
                ctx.beginPath();
                ctx.arc(cx, cy, rOuter, angle, angle + sweep);
                ctx.arc(cx, cy, rInner, angle + sweep, angle, true);
                ctx.closePath();
                ctx.fillStyle = palette[idx % palette.length];
                ctx.fill();
                angle += sweep;
            });

            // Legend on right
            const lx = cx + rOuter + 28;
            let ly = Math.max(24, cy - (sliceItems.length * 22) / 2);
            ctx.font = "12px sans-serif";
            sliceItems.forEach((item, idx) => {
                ctx.fillStyle = palette[idx % palette.length];
                ctx.fillRect(lx, ly - 9, 10, 10);
                ctx.fillStyle = textColor;
                const label = `${item.group.slice(0, 12)}  ${formatNum(item.value)} (${(item.share * 100).toFixed(1)}%)`;
                ctx.fillText(label, lx + 16, ly);
                ly += 22;
            });
            return;
        }

        const padL = 64;
        const padR = 20;
        const padT = 24;
        const padB = 42;
        const plotW = W - padL - padR;
        const plotH = H - padT - padB;
        const maxVal = Math.max(...topItems.map((x) => x.value), 1);

        ctx.strokeStyle = gridColor;
        ctx.lineWidth = 1;
        ctx.font = "11px sans-serif";
        ctx.fillStyle = mutedColor;

        for (let step = 0; step <= 4; step++) {
            const y = padT + plotH - (step / 4) * plotH;
            ctx.beginPath();
            ctx.moveTo(padL, y);
            ctx.lineTo(W - padR, y);
            ctx.stroke();

            const tickVal = (maxVal * step) / 4;
            const label = tickVal >= 10000 ? `${(tickVal / 10000).toFixed(1)}w` : formatNum(tickVal);
            ctx.textAlign = "right";
            ctx.fillText(label, padL - 8, y + 4);
        }

        const slotW = plotW / topItems.length;

        if (this.chartType === "bar") {
            const barW = Math.min(42, Math.max(12, slotW * 0.54));
            topItems.forEach((item, idx) => {
                const h = Math.max(2, (Math.max(0, item.value) / maxVal) * plotH);
                const x = padL + idx * slotW + (slotW - barW) / 2;
                const y = padT + plotH - h;

                ctx.fillStyle = palette[0];
                ctx.beginPath();
                ctx.roundRect(x, y, barW, h, [5, 5, 0, 0]);
                ctx.fill();

                ctx.fillStyle = textColor;
                ctx.textAlign = "center";
                ctx.font = "11px sans-serif";
                ctx.fillText(formatNum(item.value), x + barW / 2, y - 6);
                ctx.fillText(item.group.slice(0, 7), x + barW / 2, padT + plotH + 18);
            });
        } else {
            ctx.strokeStyle = palette[0];
            ctx.lineWidth = 2.5;
            ctx.beginPath();
            const pts = topItems.map((item, idx) => ({
                x: padL + idx * slotW + slotW / 2,
                y: padT + plotH - (Math.max(0, item.value) / maxVal) * plotH,
                item
            }));
            pts.forEach((p, i) => {
                if (i === 0) ctx.moveTo(p.x, p.y);
                else ctx.lineTo(p.x, p.y);
            });
            ctx.stroke();

            pts.forEach((p) => {
                ctx.fillStyle = "#ffffff";
                ctx.strokeStyle = palette[0];
                ctx.lineWidth = 2.5;
                ctx.beginPath();
                ctx.arc(p.x, p.y, 4, 0, Math.PI * 2);
                ctx.fill();
                ctx.stroke();

                ctx.fillStyle = textColor;
                ctx.textAlign = "center";
                ctx.font = "11px sans-serif";
                ctx.fillText(formatNum(p.item.value), p.x, p.y - 9);
                ctx.fillText(p.item.group.slice(0, 7), p.x, padT + plotH + 18);
            });
        }
    }

    renderTable() {
        const sheet = this.workbook?.sheets?.[this.activeSheetIdx];
        if (!sheet) return;

        if (this.tableView === "pivot") {
            const dim = escapeHtml(this.dimSelect.value);
            const met = escapeHtml(this.metricSelect.value);
            const aggLabel = this.aggSelect.value.toUpperCase();

            const rowsHtml = this.pivotRows.map((r, idx) => {
                const pct = (r.share * 100).toFixed(1);
                return `<tr>
                    <td>#${idx + 1}</td>
                    <td><strong>${escapeHtml(r.group)}</strong></td>
                    <td>${formatNum(r.value)}</td>
                    <td>${r.count}</td>
                    <td>
                        <div class="share-bar-wrap">
                            <div class="share-bar-track"><div class="share-bar-fill" style="width:${pct}%"></div></div>
                            <span>${pct}%</span>
                        </div>
                    </td>
                </tr>`;
            }).join("");

            this.tableScrollBox.innerHTML = `
                <table class="data-table">
                    <thead>
                        <tr>
                            <th>排名</th>
                            <th>${dim}</th>
                            <th>${met} (${aggLabel})</th>
                            <th>记录笔数</th>
                            <th>占比分布</th>
                        </tr>
                    </thead>
                    <tbody>${rowsHtml}</tbody>
                </table>
            `;
        } else {
            const headers = sheet.headers;
            const previewRows = sheet.rows.slice(0, 100);
            const headHtml = headers.map((h) => `<th>${escapeHtml(h)}</th>`).join("");
            const bodyHtml = previewRows.map((r, idx) => {
                const tds = headers.map((h) => `<td>${escapeHtml(r[h] ?? "")}</td>`).join("");
                return `<tr><td>${idx + 1}</td>${tds}</tr>`;
            }).join("");

            this.tableScrollBox.innerHTML = `
                <table class="data-table">
                    <thead><tr><th>#</th>${headHtml}</tr></thead>
                    <tbody>${bodyHtml}</tbody>
                </table>
            `;
        }
    }

    async runAiDataSummary() {
        if (!this.currentStats || !this.workbook) return;
        const st = this.currentStats;
        const sheet = this.workbook.sheets[this.activeSheetIdx];
        const focus = (this.customFocusInput.value || "").trim();

        const topLines = this.pivotRows.slice(0, 10).map((r, idx) =>
            `${idx + 1}. ${r.group}：${st.met}(${st.agg.toUpperCase()}) = ${formatNum(r.value)}（共 ${r.count} 笔，占比 ${(r.share * 100).toFixed(1)}%）`
        ).join("\n");

        const otherMetricsSummary = [];
        for (const h of sheet.headers) {
            if (h === st.met) continue;
            const vals = sheet.rows.map((r) => parseCleanNumber(r[h])).filter(Number.isFinite);
            if (vals.length >= Math.max(2, sheet.rows.length * 0.6)) {
                const s = vals.reduce((a, b) => a + b, 0);
                otherMetricsSummary.push(`- 指标「${h}」：总计 ${formatNum(s)}，均值 ${formatNum(s / vals.length)}`);
            }
        }

        const profileContext = [
            `数据集名称：${this.workbook.fileName}（工作表：${sheet.name}）`,
            `数据规模：共 ${st.rowCount} 行有效记录，包含字段：${sheet.headers.join("、")}`,
            `当前核心透视口径：按「${st.dim}」分组统计「${st.met}」（聚合方式：${st.agg.toUpperCase()}）`,
            `「${st.met}」全局统计：累计总和 = ${formatNum(st.sum)}，均值 = ${formatNum(st.avg)}，中位数 = ${formatNum(st.median)}，最小值 = ${formatNum(st.min)}，最大值 = ${formatNum(st.max)}`,
            ...(otherMetricsSummary.length ? ["其他关联数值字段统计：", ...otherMetricsSummary] : []),
            `按「${st.dim}」分组排名明细（前 10 项）：`,
            topLines
        ].join("\n");

        const userPrompt = focus
            ? `请基于下方精确计算的数据统计画像撰写业务数据分析报告，并重点回应用户关注点：【${focus}】`
            : "请基于下方精确计算的数据统计画像，输出一份面向日常工作汇报的结构化数据分析总结报告（包含：1. 核心盘面结论；2. 头部亮点与结构特征；3. 短板/差距提醒；4. 下一步跟进建议）。";

        this.generateInsightBtn.disabled = true;
        this._showNotice("正在结合透视统计指标生成数据分析报告...");

        try {
            const res = await callOfficeAi({
                task: "data-insight",
                prompt: userPrompt,
                context: profileContext,
                maxTokens: 1600,
                temperature: 0.3
            });

            this.lastInsightMd = res.text;
            this.aiEmptyState.classList.add("is-hidden");
            this.aiReportProse.classList.remove("is-hidden");
            this.aiReportProse.innerHTML = renderMarkdownHtml(res.text);

            this.copyInsightBtn.disabled = false;
            this.exportInsightWordBtn.disabled = false;
            this.exportInsightMdBtn.disabled = false;
            this._hideNotice();
        } catch (err) {
            this._showNotice(`生成失败：${err.message || err}`, true);
        } finally {
            this.generateInsightBtn.disabled = false;
        }
    }

    _showNotice(msg, isError = false) {
        this.aiNotice.textContent = msg;
        this.aiNotice.classList.toggle("is-error", isError);
        this.aiNotice.classList.remove("is-hidden");
    }

    _hideNotice() {
        this.aiNotice.classList.add("is-hidden");
    }
}

window.addEventListener("DOMContentLoaded", () => {
    new DataInsightApp();
});
