/**
 * shared/office-pptx.js - P Studio 原生 16:9 幻灯片编排与标准 OOXML (.pptx) 导出引擎
 *
 * 能力：
 * 1. markdownToSlideDeck(): 将工作总结/周报/方案 Markdown 秒级拆解为结构化 16:9 演示文稿（含封面、目录、自动提取 KPI 数字卡片的内容页、结语页与演讲备注）；
 * 2. parseAiSlideJsonOrMd(): 解析 AI 生成的演讲级幻灯片结构；
 * 3. buildPptxUint8Array() / exportDeckAsPptx(): 纯前端零外部依赖生成 100% 符合 ECMA-376 标准的 Microsoft PowerPoint (.pptx) 文件，
 *    PowerPoint / WPS / Keynote 双击直接打开并可自由编辑每个文本框、形状与 KPI 卡片。
 */

export const PPT_THEMES = {
    ocean: {
        id: "ocean",
        name: "深海蓝商务风",
        coverBg: "0F2942",
        coverAccent: "38BDF8",
        coverText: "FFFFFF",
        coverSub: "BAE6FD",
        slideBg: "F8FAFC",
        cardBg: "FFFFFF",
        kpiBg: "EFF6FF",
        border: "CBD5E1",
        primary: "1D4ED8",
        accent: "0284C7",
        text: "0F172A",
        textSub: "475569",
        muted: "64748B"
    },
    minimal: {
        id: "minimal",
        name: "极简科技白",
        coverBg: "FFFFFF",
        coverAccent: "2563EB",
        coverText: "0F172A",
        coverSub: "475569",
        slideBg: "FFFFFF",
        cardBg: "F8FAFC",
        kpiBg: "F1F5F9",
        border: "E2E8F0",
        primary: "0F172A",
        accent: "2563EB",
        text: "0F172A",
        textSub: "334155",
        muted: "64748B"
    },
    crimson: {
        id: "crimson",
        name: "稳重政务红",
        coverBg: "7F1D1D",
        coverAccent: "FBBF24",
        coverText: "FFFFFF",
        coverSub: "FDE68A",
        slideBg: "FFFDF9",
        cardBg: "FFFFFF",
        kpiBg: "FEF2F2",
        border: "FECACA",
        primary: "991B1B",
        accent: "D97706",
        text: "1C1917",
        textSub: "44403C",
        muted: "78716C"
    },
    darkgold: {
        id: "darkgold",
        name: "高管暗夜金",
        coverBg: "090D16",
        coverAccent: "F59E0B",
        coverText: "F8FAFC",
        coverSub: "FCD34D",
        slideBg: "0F172A",
        cardBg: "1E293B",
        kpiBg: "172554",
        border: "334155",
        primary: "F59E0B",
        accent: "38BDF8",
        text: "F8FAFC",
        textSub: "CBD5E1",
        muted: "94A3B8"
    }
};

function cleanMdInline(s) {
    return String(s || "")
        .replace(/\*\*([^*]+)\*\*/g, "$1")
        .replace(/\*([^*]+)\*/g, "$1")
        .replace(/`([^`]+)`/g, "$1")
        .replace(/^[-*•]\s+/, "")
        .trim();
}

/**
 * 从段落/列表中自动提取亮眼的量化指标（金额、百分比、数量、时长、评分）用于 PPT KPI 高亮卡片
 */
function extractKpisFromLines(lines) {
    const kpis = [];
    const seenVals = new Set();
    const joined = lines.join("；");
    const regex = /([\u4e00-\u9fa5A-Za-z]{2,10})[：:为达至约超\s]*([+-]?\d+(?:\.\d+)?\s*(?:万元|亿元|元|%|倍|家|人|天|小时|分钟|件|笔|单|分(?:\/\d+(?:\.\d+)?)?))/g;
    let m;
    while ((m = regex.exec(joined)) !== null && kpis.length < 3) {
        const label = m[1].replace(/^(累计|共计|其中|达到|推升|压缩|提升|完成)/, "").trim() || "关键指标";
        const val = m[2].replace(/\s+/g, "");
        if (seenVals.has(val)) continue;
        seenVals.add(val);
        kpis.push({ value: val, label: label.slice(-8) });
    }

    if (kpis.length === 0) {
        const numOnlyRe = /([+-]?\d+(?:\.\d+)?\s*(?:万元|亿元|%|家|小时|分钟|倍))/g;
        let nm;
        while ((nm = numOnlyRe.exec(joined)) !== null && kpis.length < 3) {
            const val = nm[1].replace(/\s+/g, "");
            if (seenVals.has(val)) continue;
            seenVals.add(val);
            const start = Math.max(0, nm.index - 10);
            const ctx = joined.slice(start, nm.index).replace(/[^\u4e00-\u9fa5A-Za-z]/g, "").slice(-6) || "核心数据";
            kpis.push({ value: val, label: ctx });
        }
    }
    return kpis;
}

/**
 * 将 Markdown 工作总结/汇报自动转换为结构化 16:9 幻灯片 Deck
 */
export function markdownToSlideDeck(markdown, { title = "工作总结与阶段汇报", dept = "", period = "" } = {}) {
    const src = String(markdown || "").replace(/\r\n/g, "\n").trim();
    const lines = src.split("\n").map((l) => l.trim()).filter(Boolean);

    let deckTitle = title;
    const rawSections = [];
    let currentSec = null;

    for (const line of lines) {
        if (/^---+$/.test(line)) continue;
        const h1 = /^#\s+(.+)$/.exec(line);
        if (h1) {
            deckTitle = cleanMdInline(h1[1]);
            continue;
        }
        const h23 = /^(#{2,4})\s+(.+)$/.exec(line);
        if (h23) {
            const secTitle = cleanMdInline(h23[2]).replace(/^[一二三四五六七八九十\d]+[、.)．]\s*/, "");
            currentSec = { title: secTitle, items: [] };
            rawSections.push(currentSec);
            continue;
        }
        const cnHeader = /^([一二三四五六七八九十]+、\s*.+)$/.exec(line);
        if (cnHeader && line.length <= 36) {
            const secTitle = cleanMdInline(cnHeader[1]).replace(/^[一二三四五六七八九十]+、\s*/, "");
            currentSec = { title: secTitle, items: [] };
            rawSections.push(currentSec);
            continue;
        }

        if (line.startsWith("|") && /^[\s|:-]+$/.test(line)) continue;

        let cleaned = cleanMdInline(line.replace(/^\d+[.)、]\s*/, ""));
        if (cleaned.startsWith("|") && cleaned.endsWith("|")) {
            cleaned = cleaned.replace(/^\||\|$/g, "").split("|").map((c) => c.trim()).filter(Boolean).join("  ·  ");
        }
        if (!cleaned) continue;

        if (!currentSec) {
            currentSec = { title: "核心工作要点", items: [] };
            rawSections.push(currentSec);
        }
        currentSec.items.push(cleaned);
    }

    if (rawSections.length === 0) {
        rawSections.push({
            title: "核心工作汇报",
            items: ["已完成阶段核心目标梳理与重点任务闭环推进。", "关键指标稳步达成，跨团队协同顺畅。", "下一阶段将持续聚焦高价值交付与效率提升。"]
        });
    }

    const subtitleParts = [dept, period].filter(Boolean);
    const todayStr = new Date().toISOString().slice(0, 10);
    const coverSubtitle = subtitleParts.length > 0 ? subtitleParts.join("  |  ") : `汇报日期：${todayStr}`;

    const slides = [];

    // 1. Cover Slide
    slides.push({
        id: `sl_${Date.now()}_cover`,
        kind: "cover",
        tag: "EXECUTIVE PRESENTATION",
        title: deckTitle,
        subtitle: coverSubtitle,
        bullets: [],
        kpis: [],
        notes: `开场问候：各位领导、同事大家好，下面由我代表${dept || "团队"}汇报《${deckTitle}》（${period || todayStr}）。`
    });

    // 2. Agenda Slide (when >= 2 sections)
    if (rawSections.length >= 2) {
        slides.push({
            id: `sl_${Date.now()}_agenda`,
            kind: "agenda",
            tag: "CONTENTS · 汇报目录",
            title: "目录总览",
            subtitle: `共 ${rawSections.length} 个核心部分`,
            bullets: rawSections.slice(0, 6).map((s, idx) => `0${idx + 1}  ${s.title}`),
            kpis: [],
            notes: `本次汇报主要分为以下 ${rawSections.length} 个部分：${rawSections.map((s) => s.title).join("、")}。`
        });
    }

    // 3. Content Slides (auto-paginate max 4 bullets per slide for clean executive visual density)
    let partCounter = 1;
    for (const sec of rawSections) {
        const items = sec.items.length > 0 ? sec.items : ["本章节重点工作按计划稳步推进并达成预期节点。"];
        const secKpis = extractKpisFromLines(items);
        const chunkSize = 4;

        for (let offset = 0; offset < items.length; offset += chunkSize) {
            const slice = items.slice(offset, offset + chunkSize);
            const isCont = offset > 0;
            const slideTitle = isCont ? `${sec.title}（续）` : sec.title;
            slides.push({
                id: `sl_${Date.now()}_${partCounter}_${offset}`,
                kind: "content",
                tag: `PART ${String(partCounter).padStart(2, "0")}`,
                title: slideTitle,
                subtitle: isCont ? "重点事项补充说明" : (dept || period || "关键进展与核心成果"),
                bullets: slice,
                kpis: isCont ? [] : secKpis,
                notes: `关于「${slideTitle}」：${slice.join("；")}`
            });
        }
        partCounter += 1;
    }

    // 4. Closing Slide
    slides.push({
        id: `sl_${Date.now()}_end`,
        kind: "closing",
        tag: "THANK YOU & Q&A",
        title: "感谢聆听 · 敬请指导",
        subtitle: coverSubtitle,
        bullets: ["欢迎各位提出宝贵意见与建议"],
        kpis: [],
        notes: "以上就是本次汇报的全部内容，感谢各位聆听，欢迎大家批评指正与交流提问。"
    });

    return {
        title: deckTitle,
        subtitle: coverSubtitle,
        slides
    };
}

/**
 * 解析 AI 返回的 JSON 或 Markdown 幻灯片结构
 */
export function parseAiSlideResponse(aiText, fallbackMeta = {}) {
    const raw = String(aiText || "").trim();
    const jsonMatch = /```(?:json)?\s*(\{[\s\S]*?\})\s*```/.exec(raw) || /(\{\s*"slides"\s*:[\s\S]*\})/.exec(raw);
    if (jsonMatch) {
        try {
            const parsed = JSON.parse(jsonMatch[1]);
            if (Array.isArray(parsed.slides) && parsed.slides.length >= 2) {
                const slides = parsed.slides.map((s, idx) => ({
                    id: `sl_ai_${Date.now()}_${idx}`,
                    kind: s.kind || (idx === 0 ? "cover" : (idx === parsed.slides.length - 1 ? "closing" : "content")),
                    tag: String(s.tag || (idx === 0 ? "PRESENTATION" : `PART 0${idx}`)).slice(0, 32),
                    title: String(s.title || `第 ${idx + 1} 页`).slice(0, 60),
                    subtitle: String(s.subtitle || fallbackMeta.period || "").slice(0, 80),
                    bullets: Array.isArray(s.bullets) ? s.bullets.map((b) => cleanMdInline(b)).filter(Boolean).slice(0, 5) : [],
                    kpis: Array.isArray(s.kpis)
                        ? s.kpis.slice(0, 3).map((k) => ({
                            value: String(k.value || "").slice(0, 18),
                            label: String(k.label || "关键指标").slice(0, 14)
                        })).filter((k) => k.value)
                        : [],
                    notes: String(s.notes || "").slice(0, 300)
                }));
                return {
                    title: String(parsed.title || slides[0]?.title || fallbackMeta.title || "工作汇报演示"),
                    subtitle: String(parsed.subtitle || fallbackMeta.period || ""),
                    slides
                };
            }
        } catch (_) {}
    }
    return markdownToSlideDeck(raw, fallbackMeta);
}

/* ==================== OOXML (.pptx) 纯原生二进制打包引擎 ==================== */

function xmlEsc(str) {
    return String(str ?? "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&apos;");
}

const CRC32_TABLE = (() => {
    const tbl = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
        let c = i;
        for (let k = 0; k < 8; k++) {
            c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
        }
        tbl[i] = c >>> 0;
    }
    return tbl;
})();

function crc32Bytes(u8) {
    let crc = 0xffffffff;
    for (let i = 0; i < u8.length; i++) {
        crc = CRC32_TABLE[(crc ^ u8[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
}

/**
 * 构建标准 ZIP 字节流（STORE 无损存储，100% 兼容所有版本 Office PowerPoint / WPS / macOS / Python zipfile）
 */
function createZipBytes(fileEntries) {
    const enc = new TextEncoder();
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (const entry of fileEntries) {
        const nameBytes = enc.encode(entry.path);
        const dataBytes = entry.data instanceof Uint8Array ? entry.data : enc.encode(String(entry.data));
        const crc = crc32Bytes(dataBytes);
        const size = dataBytes.byteLength;

        // Local File Header (30 bytes + name)
        const lh = new Uint8Array(30 + nameBytes.byteLength);
        const lhv = new DataView(lh.buffer);
        lhv.setUint32(0, 0x04034b50, true);
        lhv.setUint16(4, 20, true); // version needed 2.0
        lhv.setUint16(6, 0x0800, true); // UTF-8 filename flag
        lhv.setUint16(8, 0, true); // method 0 (STORE)
        lhv.setUint16(10, 0x4000, true); // time
        lhv.setUint16(12, 0x5990, true); // date
        lhv.setUint32(14, crc, true);
        lhv.setUint32(18, size, true);
        lhv.setUint32(22, size, true);
        lhv.setUint16(26, nameBytes.byteLength, true);
        lhv.setUint16(28, 0, true);
        lh.set(nameBytes, 30);

        localParts.push(lh, dataBytes);

        // Central Directory File Header (46 bytes + name)
        const cd = new Uint8Array(46 + nameBytes.byteLength);
        const cdv = new DataView(cd.buffer);
        cdv.setUint32(0, 0x02014b50, true);
        cdv.setUint16(4, 20, true);
        cdv.setUint16(6, 20, true);
        cdv.setUint16(8, 0x0800, true);
        cdv.setUint16(10, 0, true);
        cdv.setUint16(12, 0x4000, true);
        cdv.setUint16(14, 0x5990, true);
        cdv.setUint32(16, crc, true);
        cdv.setUint32(20, size, true);
        cdv.setUint32(24, size, true);
        cdv.setUint16(28, nameBytes.byteLength, true);
        cdv.setUint16(30, 0, true);
        cdv.setUint16(32, 0, true);
        cdv.setUint16(34, 0, true);
        cdv.setUint16(36, 0, true);
        cdv.setUint32(38, 0, true);
        cdv.setUint32(42, offset, true);
        cd.set(nameBytes, 46);

        centralParts.push(cd);
        offset += lh.byteLength + size;
    }

    const cdStart = offset;
    const cdSize = centralParts.reduce((s, b) => s + b.byteLength, 0);

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, fileEntries.length, true);
    ev.setUint16(10, fileEntries.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, cdStart, true);
    ev.setUint16(20, 0, true);

    const totalLen = offset + cdSize + 22;
    const out = new Uint8Array(totalLen);
    let ptr = 0;
    for (const part of localParts) {
        out.set(part, ptr);
        ptr += part.byteLength;
    }
    for (const part of centralParts) {
        out.set(part, ptr);
        ptr += part.byteLength;
    }
    out.set(eocd, ptr);
    return out;
}

function makeShapeXml({ id, name, x, y, cx, cy, fillHex = "", borderHex = "", geom = "rect", paragraphs = [], valign = "t", pad = 91440 }) {
    const fillXml = fillHex
        ? `<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>`
        : `<a:noFill/>`;
    const lnXml = borderHex
        ? `<a:ln w="12700"><a:solidFill><a:srgbClr val="${borderHex}"/></a:solidFill></a:ln>`
        : `<a:ln><a:noFill/></a:ln>`;

    const pXml = (paragraphs.length > 0 ? paragraphs : [{ text: "" }]).map((p) => {
        const align = p.align || "l";
        const sz = Math.round((p.fontSize || 16) * 100);
        const bold = p.bold ? ' b="1"' : "";
        const color = p.color || "0F172A";
        const spcBefore = p.spaceBeforePt ? `<a:spcBef><a:spcPts val="${Math.round(p.spaceBeforePt * 100)}"/></a:spcBef>` : "";
        const spcAfter = p.spaceAfterPt ? `<a:spcAft><a:spcPts val="${Math.round(p.spaceAfterPt * 100)}"/></a:spcAft>` : "";
        if (!p.text) {
            return `<a:p><a:pPr algn="${align}"/></a:p>`;
        }
        return `<a:p>
          <a:pPr algn="${align}"><a:lnSpc><a:spcPct val="130000"/></a:lnSpc>${spcBefore}${spcAfter}</a:pPr>
          <a:r>
            <a:rPr lang="zh-CN" altLang="en-US" sz="${sz}"${bold} dirty="0">
              <a:solidFill><a:srgbClr val="${color}"/></a:solidFill>
              <a:latin typeface="Segoe UI"/>
              <a:ea typeface="Microsoft YaHei"/>
            </a:rPr>
            <a:t>${xmlEsc(p.text)}</a:t>
          </a:r>
        </a:p>`;
    }).join("");

    return `<p:sp>
      <p:nvSpPr>
        <p:cNvPr id="${id}" name="${xmlEsc(name)}"/>
        <p:cNvSpPr/>
        <p:nvPr/>
      </p:nvSpPr>
      <p:spPr>
        <a:xfrm><a:off x="${Math.round(x)}" y="${Math.round(y)}"/><a:ext cx="${Math.round(cx)}" cy="${Math.round(cy)}"/></a:xfrm>
        <a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>
        ${fillXml}
        ${lnXml}
      </p:spPr>
      <p:txBody>
        <a:bodyPr wrap="square" lIns="${pad}" tIns="${pad}" rIns="${pad}" bIns="${pad}" anchor="${valign}"/>
        <a:lstStyle/>
        ${pXml}
      </p:txBody>
    </p:sp>`;
}

function buildSlideXml(slide, idx, totalSlides, theme) {
    // 16:9 Widescreen EMU dimensions: W = 12,192,000 (13.333"), H = 6,858,000 (7.5")
    const W = 12192000;
    const H = 6858000;
    const isCoverOrEnd = slide.kind === "cover" || slide.kind === "closing";
    const bgHex = isCoverOrEnd ? theme.coverBg : theme.slideBg;
    const shapes = [];
    let shapeId = 2;

    if (isCoverOrEnd) {
        // Left decorative accent bar
        shapes.push(makeShapeXml({
            id: shapeId++,
            name: "CoverAccentBar",
            x: 820000,
            y: 1850000,
            cx: 110000,
            cy: 3000000,
            fillHex: theme.coverAccent
        }));

        // Eyebrow Tag
        shapes.push(makeShapeXml({
            id: shapeId++,
            name: "CoverTag",
            x: 1120000,
            y: 1820000,
            cx: 9800000,
            cy: 450000,
            paragraphs: [{ text: slide.tag || "EXECUTIVE REPORT", fontSize: 13, bold: true, color: theme.coverAccent }]
        }));

        // Main Cover Title
        shapes.push(makeShapeXml({
            id: shapeId++,
            name: "CoverTitle",
            x: 1120000,
            y: 2350000,
            cx: 10000000,
            cy: 1550000,
            paragraphs: [{ text: slide.title, fontSize: 36, bold: true, color: theme.coverText }]
        }));

        // Cover Subtitle
        shapes.push(makeShapeXml({
            id: shapeId++,
            name: "CoverSubtitle",
            x: 1120000,
            y: 4050000,
            cx: 9800000,
            cy: 750000,
            paragraphs: [{ text: slide.subtitle || "", fontSize: 16, color: theme.coverSub }]
        }));
    } else {
        // Content / Agenda Slide
        // Top decorative strip
        shapes.push(makeShapeXml({
            id: shapeId++,
            name: "TopBar",
            x: 0,
            y: 0,
            cx: W,
            cy: 90000,
            fillHex: theme.primary
        }));

        // Tag pill
        shapes.push(makeShapeXml({
            id: shapeId++,
            name: "PartTag",
            x: 680000,
            y: 360000,
            cx: 2400000,
            cy: 340000,
            paragraphs: [{ text: slide.tag || `PART 0${idx}`, fontSize: 11, bold: true, color: theme.accent }],
            pad: 0
        }));

        // Slide Title
        shapes.push(makeShapeXml({
            id: shapeId++,
            name: "SlideTitle",
            x: 680000,
            y: 680000,
            cx: 10800000,
            cy: 680000,
            paragraphs: [{ text: slide.title, fontSize: 26, bold: true, color: theme.text }],
            pad: 0
        }));

        let bodyTop = 1520000;
        const kpis = Array.isArray(slide.kpis) ? slide.kpis.slice(0, 3) : [];

        if (kpis.length > 0) {
            const gap = 240000;
            const totalW = 10832000;
            const cardW = Math.floor((totalW - gap * (kpis.length - 1)) / kpis.length);
            kpis.forEach((kpi, kIdx) => {
                shapes.push(makeShapeXml({
                    id: shapeId++,
                    name: `KpiCard_${kIdx + 1}`,
                    x: 680000 + kIdx * (cardW + gap),
                    y: bodyTop,
                    cx: cardW,
                    cy: 1120000,
                    fillHex: theme.kpiBg,
                    borderHex: theme.border,
                    geom: "roundRect",
                    valign: "ctr",
                    pad: 110000,
                    paragraphs: [
                        { text: kpi.value, fontSize: 24, bold: true, color: theme.primary, spaceAfterPt: 3 },
                        { text: kpi.label, fontSize: 12, color: theme.textSub }
                    ]
                }));
            });
            bodyTop += 1340000;
        }

        // Main Bullet Content Card
        const cardH = Math.max(1800000, 6220000 - bodyTop);
        const bullets = Array.isArray(slide.bullets) && slide.bullets.length > 0
            ? slide.bullets
            : [slide.subtitle || "核心事项按计划推进。"];

        const bulletParas = bullets.map((b, bIdx) => ({
            text: slide.kind === "agenda" ? b : `■  ${b}`,
            fontSize: slide.kind === "agenda" ? 18 : 16,
            bold: slide.kind === "agenda",
            color: theme.text,
            spaceBeforePt: bIdx === 0 ? 2 : 8,
            spaceAfterPt: 6
        }));

        shapes.push(makeShapeXml({
            id: shapeId++,
            name: "MainContentBox",
            x: 680000,
            y: bodyTop,
            cx: 10832000,
            cy: cardH,
            fillHex: theme.cardBg,
            borderHex: theme.border,
            geom: "roundRect",
            pad: 220000,
            paragraphs: bulletParas
        }));

        // Footer & Page Number
        shapes.push(makeShapeXml({
            id: shapeId++,
            name: "SlideFooter",
            x: 680000,
            y: 6380000,
            cx: 10832000,
            cy: 320000,
            pad: 0,
            paragraphs: [{
                text: `${slide.subtitle || "P Studio 智能办公工作台"}    ·    ${idx + 1} / ${totalSlides}`,
                fontSize: 10,
                align: "r",
                color: theme.muted
            }]
        }));
    }

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg>
      <p:bgPr>
        <a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm>
      </p:grpSpPr>
      ${shapes.join("\n")}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;
}

/**
 * 生成完整合规的 .pptx 二进制字节流 (Uint8Array)
 */
export function buildPptxUint8Array(deck, themeKey = "ocean") {
    const theme = PPT_THEMES[themeKey] || PPT_THEMES.ocean;
    const slides = Array.isArray(deck?.slides) && deck.slides.length > 0
        ? deck.slides
        : markdownToSlideDeck("暂无内容").slides;

    const entries = [];

    const slideOverrides = slides.map((_, i) =>
        `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
    ).join("");

    entries.push({
        path: "[Content_Types].xml",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>
  <Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>
  <Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>
  ${slideOverrides}
</Types>`
    });

    entries.push({
        path: "_rels/.rels",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`
    });

    const sldIdXml = slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rIdSlide${i + 1}"/>`).join("");
    entries.push({
        path: "ppt/presentation.xml",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster1"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIdXml}</p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  <p:defaultTextStyle/>
</p:presentation>`
    });

    const presSlideRels = slides.map((_, i) =>
        `<Relationship Id="rIdSlide${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`
    ).join("");
    entries.push({
        path: "ppt/_rels/presentation.xml.rels",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rIdTheme1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rIdPresProps" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>
  <Relationship Id="rIdViewProps" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>
  <Relationship Id="rIdTableStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>
  ${presSlideRels}
</Relationships>`
    });

    entries.push({
        path: "ppt/presProps.xml",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presProps xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`
    });

    entries.push({
        path: "ppt/viewProps.xml",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:viewProps xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`
    });

    entries.push({
        path: "ppt/tableStyles.xml",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`
    });

    entries.push({
        path: "ppt/theme/theme1.xml",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="PStudioOfficeTheme">
  <a:themeElements>
    <a:clrScheme name="PStudio">
      <a:dk1><a:srgbClr val="0F172A"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1E293B"/></a:dk2>
      <a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1>
      <a:accent2><a:srgbClr val="059669"/></a:accent2>
      <a:accent3><a:srgbClr val="D97706"/></a:accent3>
      <a:accent4><a:srgbClr val="7C3AED"/></a:accent4>
      <a:accent5><a:srgbClr val="0891B2"/></a:accent5>
      <a:accent6><a:srgbClr val="DB2777"/></a:accent6>
      <a:hlink><a:srgbClr val="2563EB"/></a:hlink>
      <a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="PStudioFonts">
      <a:majorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface="Segoe UI"/></a:majorFont>
      <a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface="Segoe UI"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="PStudioFmt">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`
    });

    entries.push({
        path: "ppt/slideMasters/slideMaster1.xml",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rIdLayout1"/></p:sldLayoutIdLst>
</p:sldMaster>`
    });

    entries.push({
        path: "ppt/slideMasters/_rels/slideMaster1.xml.rels",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdLayout1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rIdTheme1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`
    });

    entries.push({
        path: "ppt/slideLayouts/slideLayout1.xml",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`
    });

    entries.push({
        path: "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`
    });

    slides.forEach((sl, idx) => {
        entries.push({
            path: `ppt/slides/slide${idx + 1}.xml`,
            data: buildSlideXml(sl, idx, slides.length, theme)
        });
        entries.push({
            path: `ppt/slides/_rels/slide${idx + 1}.xml.rels`,
            data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdLayout1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`
        });
    });

    return createZipBytes(entries);
}

export function exportDeckAsPptx(deck, themeKey = "ocean", rawFileName = "工作汇报演示") {
    const u8 = buildPptxUint8Array(deck, themeKey);
    const safeTitle = String(rawFileName || deck?.title || "工作汇报演示").replace(/[/\\?%*:|"<>]/g, "_");
    const blob = new Blob([u8], {
        type: "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = safeTitle.endsWith(".pptx") ? safeTitle : `${safeTitle}.pptx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
}
