/**
 * shared/office-parser.js - P Studio 纯前端零依赖办公文档与表格解析引擎
 *
 * 特点：
 * - 100% 浏览器原生运行（基于 Web DecompressionStream + DOMParser），零海外 CDN 依赖、文件本地毫秒级解析；
 * - 原生支持：
 *   1. Word 文档 (.docx)：解析段落、各级标题大纲、项目列表及内嵌表格；
 *   2. Excel 工作簿 (.xlsx)：解析多工作表 (Sheets)、共享字符串表、行列坐标与数值指标；
 *   3. PowerPoint 演示文稿 (.pptx)：按幻灯片页码提取全部文本内容；
 *   4. 数据表格 (.csv / .tsv / .json / 从 Excel 或飞书直接复制粘贴的制表符数据)；
 *   5. PDF 文档 (.pdf)：原生 FlateDecode 流解压与 PDF 文本指令提取；
 *   6. 纯文本 / Markdown / HTML (.txt / .md / .html / .log)。
 */

const UTF8_DECODER = new TextDecoder("utf-8", { fatal: false });
const UTF16BE_DECODER = new TextDecoder("utf-16be", { fatal: false });
const GBK_DECODER = (() => {
    try {
        return new TextDecoder("gb18030", { fatal: false });
    } catch (_) {
        return UTF8_DECODER;
    }
})();

export function decodeSmartText(uint8) {
    const bytes = uint8 instanceof Uint8Array ? uint8 : new Uint8Array(uint8);
    if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
        return UTF8_DECODER.decode(bytes.subarray(3));
    }
    if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
        return UTF16BE_DECODER.decode(bytes.subarray(2));
    }
    try {
        const strictUtf8 = new TextDecoder("utf-8", { fatal: true });
        return strictUtf8.decode(bytes);
    } catch (_) {
        return GBK_DECODER.decode(bytes);
    }
}

async function inflateBytes(compressedBytes, format = "deflate-raw") {
    if (typeof DecompressionStream === "undefined") {
        throw new Error("当前浏览器不支持原生 DecompressionStream 解压");
    }
    const ds = new DecompressionStream(format);
    const writer = ds.writable.getWriter();
    writer.write(compressedBytes).catch(() => {});
    writer.close().catch(() => {});

    const reader = ds.readable.getReader();
    const chunks = [];
    let total = 0;
    while (true) {
        const { value, done } = await reader.read();
        if (done) break;
        if (value) {
            chunks.push(value);
            total += value.byteLength;
        }
    }
    const out = new Uint8Array(total);
    let offset = 0;
    for (const c of chunks) {
        out.set(c, offset);
        offset += c.byteLength;
    }
    return out;
}

/**
 * 读取 ZIP 归档（用于 .docx / .xlsx / .pptx 等 OOXML 办公格式）
 * 返回 Map<entryPath, Uint8Array>
 */
export async function unzipArchive(arrayBuffer) {
    const bytes = arrayBuffer instanceof Uint8Array ? arrayBuffer : new Uint8Array(arrayBuffer);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

    // 定位 End of Central Directory (EOCD: 0x06054b50)
    let eocdOffset = -1;
    const minSearch = Math.max(0, bytes.byteLength - 65558);
    for (let i = bytes.byteLength - 22; i >= minSearch; i--) {
        if (view.getUint32(i, true) === 0x06054b50) {
            eocdOffset = i;
            break;
        }
    }
    if (eocdOffset < 0) {
        throw new Error("文件不是有效的 ZIP / Office OOXML 格式（如为旧版二进制 .doc/.xls，请另存为 .docx/.xlsx 或直接发至右侧 AI 协作舱处理）");
    }

    const totalEntries = view.getUint16(eocdOffset + 10, true);
    const cdOffset = view.getUint32(eocdOffset + 16, true);
    const entries = new Map();

    let ptr = cdOffset;
    for (let idx = 0; idx < totalEntries && ptr + 46 <= bytes.byteLength; idx++) {
        const sig = view.getUint32(ptr, true);
        if (sig !== 0x02014b50) break;

        const method = view.getUint16(ptr + 10, true);
        const compSize = view.getUint32(ptr + 20, true);
        const nameLen = view.getUint16(ptr + 28, true);
        const extraLen = view.getUint16(ptr + 30, true);
        const commentLen = view.getUint16(ptr + 32, true);
        const localHeaderOffset = view.getUint32(ptr + 42, true);

        const nameBytes = bytes.subarray(ptr + 46, ptr + 46 + nameLen);
        const entryName = UTF8_DECODER.decode(nameBytes).replace(/^\/+/, "");
        ptr += 46 + nameLen + extraLen + commentLen;

        if (entryName.endsWith("/")) continue;
        if (localHeaderOffset + 30 > bytes.byteLength) continue;
        if (view.getUint32(localHeaderOffset, true) !== 0x04034b50) continue;

        const lNameLen = view.getUint16(localHeaderOffset + 26, true);
        const lExtraLen = view.getUint16(localHeaderOffset + 28, true);
        const dataStart = localHeaderOffset + 30 + lNameLen + lExtraLen;
        const rawSlice = bytes.subarray(dataStart, Math.min(bytes.byteLength, dataStart + compSize));

        if (method === 0) {
            entries.set(entryName, rawSlice);
        } else if (method === 8) {
            try {
                const inflated = await inflateBytes(rawSlice, "deflate-raw");
                entries.set(entryName, inflated);
            } catch (_) {
                // Ignore corrupted non-essential entry
            }
        }
    }
    return entries;
}

function parseXmlDoc(xmlStr) {
    const parser = new DOMParser();
    return parser.parseFromString(xmlStr, "application/xml");
}

function getElementsByLocal(root, localName) {
    const out = [];
    const all = root.getElementsByTagName("*");
    for (let i = 0; i < all.length; i++) {
        if (all[i].localName === localName) out.push(all[i]);
    }
    return out;
}

function getDirectChildrenByLocal(parent, localName) {
    const out = [];
    const kids = parent.children || parent.childNodes;
    for (let i = 0; i < kids.length; i++) {
        if (kids[i].nodeType === 1 && kids[i].localName === localName) {
            out.push(kids[i]);
        }
    }
    return out;
}

function getAttrByLocal(el, localAttr) {
    if (!el || !el.attributes) return "";
    for (let i = 0; i < el.attributes.length; i++) {
        const a = el.attributes[i];
        if (a.localName === localAttr || a.name === localAttr || a.name.endsWith(`:${localAttr}`)) {
            return a.value;
        }
    }
    return "";
}

/**
 * 解析 Word (.docx) 文档：提取标题大纲、正文段落与内嵌表格
 */
export async function parseDocxBuffer(arrayBuffer, fileName = "document.docx") {
    const zip = await unzipArchive(arrayBuffer);
    const docEntry = zip.get("word/document.xml");
    if (!docEntry) {
        throw new Error("未在 .docx 文件中找到 word/document.xml");
    }

    const xmlStr = UTF8_DECODER.decode(docEntry);
    const doc = parseXmlDoc(xmlStr);
    const body = getElementsByLocal(doc, "body")[0] || doc.documentElement;

    const blocks = [];
    const outline = [];
    const tables = [];

    const extractParagraphText = (pEl) => {
        let text = "";
        const runs = pEl.getElementsByTagName("*");
        for (let i = 0; i < runs.length; i++) {
            const node = runs[i];
            if (node.localName === "t") {
                text += node.textContent || "";
            } else if (node.localName === "tab") {
                text += "\t";
            } else if (node.localName === "br" || node.localName === "cr") {
                text += "\n";
            }
        }
        return text.trim();
    };

    const children = body.children || body.childNodes;
    for (let i = 0; i < children.length; i++) {
        const el = children[i];
        if (el.nodeType !== 1) continue;

        if (el.localName === "p") {
            const text = extractParagraphText(el);
            if (!text) continue;

            let headingLevel = 0;
            const pPr = getDirectChildrenByLocal(el, "pPr")[0];
            if (pPr) {
                const pStyle = getDirectChildrenByLocal(pPr, "pStyle")[0];
                const styleVal = getAttrByLocal(pStyle, "val");
                const hm = /^(?:Heading|标题|\s*H)(\d)$/i.exec(styleVal) || /^([1-4])$/.exec(styleVal);
                if (hm) headingLevel = Math.min(4, Math.max(1, Number(hm[1])));
                const outlineLvl = getDirectChildrenByLocal(pPr, "outlineLvl")[0];
                if (!headingLevel && outlineLvl) {
                    const lv = Number(getAttrByLocal(outlineLvl, "val"));
                    if (Number.isFinite(lv) && lv >= 0 && lv <= 3) headingLevel = lv + 1;
                }
            }

            if (!headingLevel && text.length <= 42 && /^(第[一二三四五六七八九十\d]+[章节部分条]|[一二三四五六七八九十]+、|\d+\.\s+\S+)/.test(text)) {
                headingLevel = 2;
            }

            if (headingLevel > 0) {
                outline.push({ level: headingLevel, title: text });
                blocks.push(`${"#".repeat(headingLevel)} ${text}`);
            } else {
                blocks.push(text);
            }
        } else if (el.localName === "tbl") {
            const trEls = getDirectChildrenByLocal(el, "tr");
            const rows = [];
            for (const tr of trEls) {
                const tcEls = getDirectChildrenByLocal(tr, "tc");
                const rowCells = tcEls.map((tc) => {
                    const ps = getElementsByLocal(tc, "p");
                    return ps.map(extractParagraphText).filter(Boolean).join(" / ").replace(/\|/g, "｜");
                });
                if (rowCells.some((c) => c !== "")) {
                    rows.push(rowCells);
                }
            }
            if (rows.length > 0) {
                tables.push(rows);
                const colCount = Math.max(...rows.map((r) => r.length));
                const normRows = rows.map((r) => {
                    const copy = [...r];
                    while (copy.length < colCount) copy.push("");
                    return copy;
                });
                const mdHeader = `| ${normRows[0].join(" | ")} |`;
                const mdSep = `| ${normRows[0].map(() => "---").join(" | ")} |`;
                const mdBody = normRows.slice(1).map((r) => `| ${r.join(" | ")} |`);
                blocks.push([mdHeader, mdSep, ...mdBody].join("\n"));
            }
        }
    }

    const fullText = blocks.join("\n\n");
    return buildDocumentProfile(fullText, {
        fileName,
        format: "Word 文档 (.docx)",
        outline,
        tables
    });
}

/**
 * 解析 PowerPoint (.pptx) 演示文稿
 */
export async function parsePptxBuffer(arrayBuffer, fileName = "slides.pptx") {
    const zip = await unzipArchive(arrayBuffer);
    const slideEntries = Array.from(zip.keys())
        .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
        .sort((a, b) => {
            const na = Number((/slide(\d+)\.xml/i.exec(a) || [])[1] || 0);
            const nb = Number((/slide(\d+)\.xml/i.exec(b) || [])[1] || 0);
            return na - nb;
        });

    if (slideEntries.length === 0) {
        throw new Error("未在 .pptx 中找到幻灯片页面");
    }

    const blocks = [];
    const outline = [];
    for (let idx = 0; idx < slideEntries.length; idx++) {
        const xmlStr = UTF8_DECODER.decode(zip.get(slideEntries[idx]));
        const doc = parseXmlDoc(xmlStr);
        const pEls = getElementsByLocal(doc, "p");
        const lines = [];
        for (const p of pEls) {
            const ts = getElementsByLocal(p, "t").map((t) => t.textContent || "").join("").trim();
            if (ts) lines.push(ts);
        }
        if (lines.length > 0) {
            const slideTitle = `第 ${idx + 1} 页：${lines[0].slice(0, 48)}`;
            outline.push({ level: 2, title: slideTitle });
            blocks.push(`## ${slideTitle}\n${lines.slice(1).map((l) => `- ${l}`).join("\n")}`);
        }
    }

    return buildDocumentProfile(blocks.join("\n\n"), {
        fileName,
        format: `PPT 演示文稿 (${slideEntries.length} 页)`,
        outline,
        tables: []
    });
}

function colLettersToIndex(letters) {
    let idx = 0;
    const up = letters.toUpperCase();
    for (let i = 0; i < up.length; i++) {
        idx = idx * 26 + (up.charCodeAt(i) - 64);
    }
    return idx - 1;
}

/**
 * 解析 Excel (.xlsx) 工作簿：返回多工作表结构 [{ name, headers, rows }]
 */
export async function parseXlsxBuffer(arrayBuffer, fileName = "workbook.xlsx") {
    const zip = await unzipArchive(arrayBuffer);

    // 1. 读取 sharedStrings.xml
    const sharedStrings = [];
    const sstBytes = zip.get("xl/sharedStrings.xml");
    if (sstBytes) {
        const sstDoc = parseXmlDoc(UTF8_DECODER.decode(sstBytes));
        const siEls = getElementsByLocal(sstDoc, "si");
        for (const si of siEls) {
            const ts = getElementsByLocal(si, "t").map((t) => t.textContent || "").join("");
            sharedStrings.push(ts);
        }
    }

    // 2. 读取 workbook.xml 与 workbook.xml.rels 获取工作表名称与路径映射
    const relMap = new Map();
    const relBytes = zip.get("xl/_rels/workbook.xml.rels");
    if (relBytes) {
        const relDoc = parseXmlDoc(UTF8_DECODER.decode(relBytes));
        const relEls = getElementsByLocal(relDoc, "Relationship");
        for (const r of relEls) {
            const id = r.getAttribute("Id") || "";
            let target = (r.getAttribute("Target") || "").replace(/^\/+/, "");
            if (target && !target.startsWith("xl/")) target = `xl/${target}`;
            if (id && target) relMap.set(id, target);
        }
    }

    const sheetDefs = [];
    const wbBytes = zip.get("xl/workbook.xml");
    if (wbBytes) {
        const wbDoc = parseXmlDoc(UTF8_DECODER.decode(wbBytes));
        const sheetEls = getElementsByLocal(wbDoc, "sheet");
        for (let i = 0; i < sheetEls.length; i++) {
            const s = sheetEls[i];
            const name = s.getAttribute("name") || `Sheet${i + 1}`;
            const rid = getAttrByLocal(s, "id");
            const target = relMap.get(rid) || `xl/worksheets/sheet${i + 1}.xml`;
            if (zip.has(target)) {
                sheetDefs.push({ name, path: target });
            }
        }
    }

    if (sheetDefs.length === 0) {
        const fallbackKeys = Array.from(zip.keys())
            .filter((k) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k))
            .sort();
        fallbackKeys.forEach((k, idx) => sheetDefs.push({ name: `Sheet${idx + 1}`, path: k }));
    }

    if (sheetDefs.length === 0) {
        throw new Error("未在 .xlsx 文件中找到有效工作表");
    }

    const sheets = [];
    for (const def of sheetDefs) {
        const xmlStr = UTF8_DECODER.decode(zip.get(def.path));
        const doc = parseXmlDoc(xmlStr);
        const rowEls = getElementsByLocal(doc, "row");
        const matrix = [];
        let maxCols = 0;

        for (const rEl of rowEls) {
            const cEls = getDirectChildrenByLocal(rEl, "c");
            const rowArr = [];
            let nextCol = 0;

            for (const cEl of cEls) {
                const ref = cEl.getAttribute("r") || "";
                const m = /^([A-Z]+)\d+$/i.exec(ref);
                const colIdx = m ? colLettersToIndex(m[1]) : nextCol;
                nextCol = colIdx + 1;

                const cellType = cEl.getAttribute("t") || "";
                let val = "";

                if (cellType === "inlineStr") {
                    val = getElementsByLocal(cEl, "t").map((t) => t.textContent || "").join("");
                } else {
                    const vEl = getDirectChildrenByLocal(cEl, "v")[0];
                    const rawV = vEl ? (vEl.textContent || "") : "";
                    if (cellType === "s") {
                        const sIdx = Number(rawV);
                        val = Number.isFinite(sIdx) && sharedStrings[sIdx] !== undefined ? sharedStrings[sIdx] : rawV;
                    } else if (cellType === "b") {
                        val = rawV === "1" ? "TRUE" : "FALSE";
                    } else {
                        val = rawV;
                    }
                }

                while (rowArr.length <= colIdx) rowArr.push("");
                rowArr[colIdx] = String(val ?? "").trim();
            }

            if (rowArr.some((cell) => cell !== "")) {
                maxCols = Math.max(maxCols, rowArr.length);
                matrix.push(rowArr);
            }
        }

        if (matrix.length > 0) {
            const normalized = matrix.map((r) => {
                const copy = [...r];
                while (copy.length < maxCols) copy.push("");
                return copy;
            });
            sheets.push(matrixToSheetObject(def.name, normalized));
        }
    }

    if (sheets.length === 0) {
        throw new Error("Excel 工作表为空，未读取到有效数据行");
    }

    return {
        fileName,
        format: "Excel 工作簿 (.xlsx)",
        sheets
    };
}

/**
 * 解析 CSV / TSV / 剪贴板粘贴的 Excel 制表符文本
 */
export function parseDelimitedText(rawText, { sheetName = "数据表", preferredDelimiter = "" } = {}) {
    const text = String(rawText || "").replace(/^\uFEFF/, "").trim();
    if (!text) {
        throw new Error("输入表格内容为空");
    }

    const firstLines = text.split(/\r?\n/).slice(0, 6).join("\n");
    let delimiter = preferredDelimiter;
    if (!delimiter) {
        const tabCount = (firstLines.match(/\t/g) || []).length;
        const commaCount = (firstLines.match(/,/g) || []).length;
        const semiCount = (firstLines.match(/;/g) || []).length;
        if (tabCount > 0 && tabCount >= commaCount) delimiter = "\t";
        else if (semiCount > commaCount && commaCount === 0) delimiter = ";";
        else delimiter = ",";
    }

    const rows = [];
    let curRow = [];
    let curField = "";
    let inQuotes = false;

    for (let i = 0; i < text.length; i++) {
        const ch = text[i];
        const next = text[i + 1];

        if (inQuotes) {
            if (ch === '"' && next === '"') {
                curField += '"';
                i++;
            } else if (ch === '"') {
                inQuotes = false;
            } else {
                curField += ch;
            }
        } else {
            if (ch === '"') {
                inQuotes = true;
            } else if (ch === delimiter) {
                curRow.push(curField.trim());
                curField = "";
            } else if (ch === "\r" && next === "\n") {
                curRow.push(curField.trim());
                if (curRow.some((c) => c !== "")) rows.push(curRow);
                curRow = [];
                curField = "";
                i++;
            } else if (ch === "\n" || ch === "\r") {
                curRow.push(curField.trim());
                if (curRow.some((c) => c !== "")) rows.push(curRow);
                curRow = [];
                curField = "";
            } else {
                curField += ch;
            }
        }
    }
    curRow.push(curField.trim());
    if (curRow.some((c) => c !== "")) rows.push(curRow);

    if (rows.length === 0) {
        throw new Error("未能从文本中解析出有效数据行");
    }

    const maxCols = Math.max(...rows.map((r) => r.length));
    const normalized = rows.map((r) => {
        const copy = [...r];
        while (copy.length < maxCols) copy.push("");
        return copy;
    });

    return matrixToSheetObject(sheetName, normalized);
}

function matrixToSheetObject(name, matrix) {
    const rawHeaders = matrix[0] || [];
    const seen = new Map();
    const headers = rawHeaders.map((h, idx) => {
        const base = String(h || "").trim() || `列${idx + 1}`;
        const count = seen.get(base) || 0;
        seen.set(base, count + 1);
        return count === 0 ? base : `${base}_${count + 1}`;
    });

    const dataRows = matrix.slice(1).map((cells) => {
        const obj = {};
        for (let i = 0; i < headers.length; i++) {
            obj[headers[i]] = cells[i] ?? "";
        }
        return obj;
    });

    return {
        name,
        headers,
        rows: dataRows,
        rawMatrix: matrix
    };
}

/**
 * 原生轻量 PDF 文本流提取（支持 FlateDecode 压缩流与 UTF-16BE / 括号文本算子）
 */
export async function parsePdfBuffer(arrayBuffer, fileName = "document.pdf") {
    const bytes = arrayBuffer instanceof Uint8Array ? arrayBuffer : new Uint8Array(arrayBuffer);
    const latin1 = new TextDecoder("latin1").decode(bytes);

    const decodedStreams = [];
    const streamRegex = /<<([\s\S]*?)>>\s*stream\r?\n/g;
    let match;

    while ((match = streamRegex.exec(latin1)) !== null) {
        const dictStr = match[1];
        const startIdx = match.index + match[0].length;
        const endIdx = latin1.indexOf("endstream", startIdx);
        if (endIdx < 0) break;

        let endTrim = endIdx;
        if (bytes[endTrim - 1] === 0x0a) endTrim--;
        if (bytes[endTrim - 1] === 0x0d) endTrim--;
        if (endTrim <= startIdx) continue;

        if (/\/Subtype\s*\/Image/.test(dictStr)) continue;

        const slice = bytes.subarray(startIdx, endTrim);
        if (/\/FlateDecode/.test(dictStr)) {
            try {
                const inflated = await inflateBytes(slice, "deflate");
                decodedStreams.push(new TextDecoder("latin1").decode(inflated));
            } catch (_) {
                try {
                    const inflatedRaw = await inflateBytes(slice.subarray(2), "deflate-raw");
                    decodedStreams.push(new TextDecoder("latin1").decode(inflatedRaw));
                } catch (_2) {}
            }
        } else if (!/\/Filter/.test(dictStr)) {
            decodedStreams.push(new TextDecoder("latin1").decode(slice));
        }
    }

    const chunks = [];
    const decodePdfLiteral = (lit) => {
        const outBytes = [];
        for (let i = 0; i < lit.length; i++) {
            const c = lit[i];
            if (c === "\\") {
                const n = lit[++i];
                if (n === "n") outBytes.push(10);
                else if (n === "r") outBytes.push(13);
                else if (n === "t") outBytes.push(9);
                else if (/[0-7]/.test(n || "")) {
                    let oct = n;
                    if (/[0-7]/.test(lit[i + 1] || "")) oct += lit[++i];
                    if (/[0-7]/.test(lit[i + 1] || "")) oct += lit[++i];
                    outBytes.push(parseInt(oct, 8));
                } else if (n) {
                    outBytes.push(n.charCodeAt(0));
                }
            } else {
                outBytes.push(c.charCodeAt(0) & 0xff);
            }
        }
        return decodeSmartText(new Uint8Array(outBytes));
    };

    const decodePdfHex = (hex) => {
        const clean = hex.replace(/\s+/g, "");
        const padded = clean.length % 2 === 1 ? clean + "0" : clean;
        const arr = new Uint8Array(padded.length / 2);
        for (let i = 0; i < arr.length; i++) {
            arr[i] = parseInt(padded.slice(i * 2, i * 2 + 2), 16) || 0;
        }
        if (arr.length >= 2 && arr[0] === 0xfe && arr[1] === 0xff) {
            return UTF16BE_DECODER.decode(arr.subarray(2));
        }
        if (arr.length >= 2 && arr.length % 2 === 0 && arr[0] !== 0) {
            return decodeSmartText(arr);
        }
        return UTF16BE_DECODER.decode(arr);
    };

    for (const s of decodedStreams) {
        const btBlocks = s.match(/BT[\s\S]*?ET/g) || [];
        for (const bt of btBlocks) {
            const tokenRe = /\((?:\\.|[^\\()])*\)|<[0-9A-Fa-f\s]{2,}>/g;
            let tm;
            let lineBuf = "";
            while ((tm = tokenRe.exec(bt)) !== null) {
                const tok = tm[0];
                if (tok.startsWith("(")) {
                    lineBuf += decodePdfLiteral(tok.slice(1, -1));
                } else if (tok.startsWith("<")) {
                    lineBuf += decodePdfHex(tok.slice(1, -1));
                }
            }
            const cleaned = lineBuf.replace(/\x00/g, "").trim();
            if (cleaned) chunks.push(cleaned);
        }
    }

    const fullText = chunks.join("\n").replace(/[ \t]{2,}/g, " ").trim();
    const isScannedHint = fullText.length < 20;
    const finalText = isScannedHint
        ? `[提示：该 PDF 文件 (${fileName}) 主要由扫描图片或自定义字库编码组成，浏览器本地提取到 ${fullText.length} 个字符。如需高精度图文 OCR 解析，可点击右上方「发至 AI 协作舱深度处理」直接传给主工程师。]\n${fullText}`.trim()
        : fullText;

    return buildDocumentProfile(finalText, {
        fileName,
        format: "PDF 文档 (.pdf)",
        outline: [],
        tables: [],
        isScannedHint
    });
}

/**
 * 构建统一的文档统计与章节大纲画像
 */
export function buildDocumentProfile(rawText, { fileName = "未命名文档", format = "文本文档", outline = [], tables = [], isScannedHint = false } = {}) {
    const text = String(rawText || "").replace(/\r\n/g, "\n").trim();
    const paragraphs = text
        .split(/\n{2,}|\n/)
        .map((p) => p.trim())
        .filter((p) => p.length > 0);

    const charCount = text.replace(/\s+/g, "").length;
    const readingMinutes = Math.max(1, Math.ceil(charCount / 450));

    // 自动提取 Markdown 或中文序号标题大纲（如果原始解析未带 outline）
    const finalOutline = [...outline];
    if (finalOutline.length === 0) {
        for (const p of paragraphs) {
            const mdMatch = /^(#{1,4})\s+(.+)$/.exec(p);
            if (mdMatch) {
                finalOutline.push({ level: mdMatch[1].length, title: mdMatch[2].trim().slice(0, 60) });
                continue;
            }
            if (p.length <= 46 && /^(第[一二三四五六七八九十\d]+[章节部分条]|[一二三四五六七八九十]+、|【.+】|\d+\.\s+\S+)/.test(p)) {
                finalOutline.push({ level: 2, title: p });
            }
        }
    }

    // 高频关键词提取（中文双字以上词组及英文术语）
    const stopWords = new Set(["以及", "或者", "可以", "进行", "通过", "目前", "需要", "已经", "工作", "相关", "其中", "我们", "情况", "方面", "主要", "重点", "完成", "推进", "对于", "如果", "因为", "所以", "一个", "这个", "没有", "以下", "内容", "文件", "文档"]);
    const freq = new Map();
    const tokens = text.match(/[\u4e00-\u9fa5]{2,6}|[A-Za-z][A-Za-z0-9_-]{2,18}/g) || [];
    for (const t of tokens) {
        if (stopWords.has(t)) continue;
        freq.set(t, (freq.get(t) || 0) + 1);
    }
    const keywords = Array.from(freq.entries())
        .filter(([, cnt]) => cnt >= 2)
        .sort((a, b) => b[1] - a[1])
        .slice(0, 12)
        .map(([word, count]) => ({ word, count }));

    return {
        fileName,
        format,
        text,
        charCount,
        paragraphCount: paragraphs.length,
        readingMinutes,
        outline: finalOutline.slice(0, 40),
        tables,
        keywords,
        isScannedHint
    };
}

/**
 * 统一入口：根据文件后缀自动分派解析器（供文档助手与周报助手一键导入任意办公文件）
 */
export async function parseAnyOfficeDocumentFile(file) {
    const name = file.name || "document.txt";
    const ext = (name.split(".").pop() || "").toLowerCase();
    const ab = await file.arrayBuffer();

    if (ext === "docx") {
        return await parseDocxBuffer(ab, name);
    }
    if (ext === "pptx") {
        return await parsePptxBuffer(ab, name);
    }
    if (ext === "pdf") {
        return await parsePdfBuffer(ab, name);
    }
    if (ext === "xlsx") {
        const wb = await parseXlsxBuffer(ab, name);
        const mdBlocks = wb.sheets.map((s) => {
            const preview = s.rawMatrix.slice(0, 40);
            const head = `| ${(preview[0] || []).join(" | ")} |`;
            const sep = `| ${(preview[0] || []).map(() => "---").join(" | ")} |`;
            const body = preview.slice(1).map((r) => `| ${r.join(" | ")} |`);
            return `## 工作表：${s.name}（共 ${s.rows.length} 行）\n\n${[head, sep, ...body].join("\n")}`;
        });
        return buildDocumentProfile(mdBlocks.join("\n\n"), {
            fileName: name,
            format: `Excel 表格 (${wb.sheets.length} 个工作表)`,
            tables: wb.sheets.map((s) => s.rawMatrix)
        });
    }
    if (ext === "csv" || ext === "tsv") {
        const raw = decodeSmartText(new Uint8Array(ab));
        const sheet = parseDelimitedText(raw, { sheetName: name });
        const preview = sheet.rawMatrix.slice(0, 50);
        const head = `| ${(preview[0] || []).join(" | ")} |`;
        const sep = `| ${(preview[0] || []).map(() => "---").join(" | ")} |`;
        const body = preview.slice(1).map((r) => `| ${r.join(" | ")} |`);
        return buildDocumentProfile([head, sep, ...body].join("\n"), {
            fileName: name,
            format: ext.toUpperCase() + " 数据表",
            tables: [sheet.rawMatrix]
        });
    }

    const rawText = decodeSmartText(new Uint8Array(ab));
    if (ext === "html" || ext === "htm") {
        const doc = new DOMParser().parseFromString(rawText, "text/html");
        const clean = (doc.body?.innerText || doc.body?.textContent || rawText).trim();
        return buildDocumentProfile(clean, { fileName: name, format: "HTML 网页文档" });
    }
    if (ext === "json") {
        try {
            const pretty = JSON.stringify(JSON.parse(rawText), null, 2);
            return buildDocumentProfile(pretty, { fileName: name, format: "JSON 结构文件" });
        } catch (_) {}
    }

    return buildDocumentProfile(rawText, {
        fileName: name,
        format: ext === "md" ? "Markdown 文档" : "纯文本文档"
    });
}

/**
 * 统一入口：解析任意表格文件（.xlsx / .csv / .tsv / .json）返回标准工作簿 { fileName, sheets }
 */
export async function parseAnySpreadsheetFile(file) {
    const name = file.name || "data.csv";
    const ext = (name.split(".").pop() || "").toLowerCase();
    const ab = await file.arrayBuffer();

    if (ext === "xlsx") {
        return await parseXlsxBuffer(ab, name);
    }

    const rawText = decodeSmartText(new Uint8Array(ab));
    if (ext === "json") {
        const parsed = JSON.parse(rawText);
        const arr = Array.isArray(parsed) ? parsed : (Array.isArray(parsed?.data) ? parsed.data : (Array.isArray(parsed?.rows) ? parsed.rows : null));
        if (!arr || arr.length === 0 || typeof arr[0] !== "object") {
            throw new Error("JSON 文件需为对象数组格式（例如 [{...}, {...}]）");
        }
        const headers = Array.from(new Set(arr.flatMap((item) => Object.keys(item || {}))));
        const matrix = [headers, ...arr.map((item) => headers.map((h) => String(item?.[h] ?? "")))];
        return {
            fileName: name,
            format: "JSON 数据集",
            sheets: [matrixToSheetObject("JSON 数据", matrix)]
        };
    }

    const sheet = parseDelimitedText(rawText, {
        sheetName: name.replace(/\.[^.]+$/, ""),
        preferredDelimiter: ext === "tsv" ? "\t" : ""
    });
    return {
        fileName: name,
        format: ext === "tsv" ? "TSV 数据表" : "CSV 数据表",
        sheets: [sheet]
    };
}
