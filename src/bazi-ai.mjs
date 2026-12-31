/**
 * src/bazi-ai.mjs — 盲派八字排盘 API 处理器、双人合盘引擎与云端 AI 深度命书解读模块
 *
 * 运行环境：零 Node 原生依赖纯 ESM，同时兼容 Cloudflare Workers (worker.js) 与本地 Node 服务 (scripts/dev_server.mjs)。
 */
import { computePaipan, LocalChartAdapter, BlindJudgmentEngine } from "./bazi-engine.mjs";

const VALID_DAY_STEMS = "甲乙丙丁戊己庚辛壬癸";

const STEM_META = {
    "甲": { el: "木", yy: "阳" },
    "乙": { el: "木", yy: "阴" },
    "丙": { el: "火", yy: "阳" },
    "丁": { el: "火", yy: "阴" },
    "戊": { el: "土", yy: "阳" },
    "己": { el: "土", yy: "阴" },
    "庚": { el: "金", yy: "阳" },
    "辛": { el: "金", yy: "阴" },
    "壬": { el: "水", yy: "阳" },
    "癸": { el: "水", yy: "阴" }
};

const BRANCH_EL = {
    "子": "水", "丑": "土", "寅": "木", "卯": "木",
    "辰": "土", "巳": "火", "午": "火", "未": "土",
    "申": "金", "酉": "金", "戌": "土", "亥": "水"
};

const STEM_HE_PAIRS = {
    "甲己": "甲己中正之合（化土倾向，重信守诺）",
    "己甲": "甲己中正之合（化土倾向，重信守诺）",
    "乙庚": "乙庚仁义之合（化金倾向，刚柔相济）",
    "庚乙": "乙庚仁义之合（化金倾向，刚柔相济）",
    "丙辛": "丙辛威制之合（化水倾向，外敛内明）",
    "辛丙": "丙辛威制之合（化水倾向，外敛内明）",
    "丁壬": "丁壬淫昵之合（化木倾向，情感细腻共鸣强）",
    "壬丁": "丁壬淫昵之合（化木倾向，情感细腻共鸣强）",
    "戊癸": "戊癸无情之合（化火倾向，务实互补）",
    "癸戊": "戊癸无情之合（化火倾向，务实互补）"
};

const STEM_CHONG_PAIRS = new Set(["甲庚", "庚甲", "乙辛", "辛乙", "丙壬", "壬丙", "丁癸", "癸丁"]);

const BRANCH_LIUHE = {
    "子丑": "子丑六合", "丑子": "子丑六合",
    "寅亥": "寅亥六合", "亥寅": "寅亥六合",
    "卯戌": "卯戌六合", "戌卯": "卯戌六合",
    "辰酉": "辰酉六合", "酉辰": "辰酉六合",
    "巳申": "巳申六合", "申巳": "巳申六合",
    "午未": "午未六合", "未午": "午未六合"
};

const BRANCH_CHONG = {
    "子午": "子午相冲", "午子": "子午相冲",
    "丑未": "丑未相冲", "未丑": "丑未相冲",
    "寅申": "寅申相冲", "申寅": "寅申相冲",
    "卯酉": "卯酉相冲", "酉卯": "卯酉相冲",
    "辰戌": "辰戌相冲", "戌辰": "辰戌相冲",
    "巳亥": "巳亥相冲", "亥巳": "巳亥相冲"
};

const BRANCH_SANHE_GROUPS = [
    { set: new Set(["申", "子", "辰"]), label: "申子辰水局半合/三合" },
    { set: new Set(["亥", "卯", "未"]), label: "亥卯未木局半合/三合" },
    { set: new Set(["寅", "午", "戌"]), label: "寅午戌火局半合/三合" },
    { set: new Set(["巳", "酉", "丑"]), label: "巳酉丑金局半合/三合" }
];

const BRANCH_HAI = new Set([
    "子未", "未子", "丑午", "午丑", "寅巳", "巳寅",
    "卯辰", "辰卯", "申亥", "亥申", "酉戌", "戌酉"
]);

const EL_GENERATES = { "木": "火", "火": "土", "土": "金", "金": "水", "水": "木" };
const EL_CONTROLS = { "木": "土", "土": "水", "水": "火", "火": "金", "金": "木" };

export function handleBaziPaipan(input) {
    if (!input || typeof input !== "object" || Array.isArray(input)) {
        return { status: 400, body: { ok: false, message: "请求数据格式无效" } };
    }
    const out = computePaipan(input);
    return { status: out.ok ? 200 : 422, body: out };
}

export function handleBaziLiuyue(input) {
    const year = Number(input?.year);
    const dayStem = String(input?.day_stem ?? input?.dayStem ?? "").trim();
    if (!Number.isInteger(year) || year < 1600 || year > 2200) {
        return { status: 422, body: { ok: false, message: "流年年份应在 1600—2200 之间" } };
    }
    if (!VALID_DAY_STEMS.includes(dayStem) || dayStem.length !== 1) {
        return { status: 422, body: { ok: false, message: "缺少有效日主天干" } };
    }
    try {
        const adapter = new LocalChartAdapter();
        return {
            status: 200,
            body: {
                ok: true,
                data: {
                    year,
                    months: adapter.buildFlowMonths(year, dayStem),
                    rule: "十二节令切换 · 五虎遁月干 · 流月只作月份定位"
                }
            }
        };
    } catch (e) {
        return { status: 422, body: { ok: false, message: e?.message ?? String(e) } };
    }
}

export function handleBaziJudgment(input) {
    const chart = input?.chart ?? input?.data ?? input;
    if (!chart || typeof chart !== "object" || Array.isArray(chart) || !chart.bazi) {
        return { status: 422, body: { ok: false, message: "缺少有效命盘数据" } };
    }
    try {
        const engine = new BlindJudgmentEngine();
        const nowRaw = input?.now ?? input?.at ?? null;
        const options = {};
        if (nowRaw) {
            const dt = new Date(nowRaw);
            if (Number.isNaN(dt.getTime())) {
                return { status: 422, body: { ok: false, message: "岁运定位时间格式无效" } };
            }
            options.now = dt.toISOString();
        }
        return { status: 200, body: { ok: true, data: engine.analyze(chart, options) } };
    } catch (e) {
        return { status: 422, body: { ok: false, message: e?.message ?? String(e) } };
    }
}

function getPillarStr(p) {
    if (!p) return "";
    if (typeof p === "string") return p;
    return `${p.heavenly_stem || ""}${p.earthly_branch || ""}`;
}

export function extractChartCore(chart, profile = {}) {
    const bazi = chart?.bazi || {};
    const yp = getPillarStr(bazi.year_pillar);
    const mp = getPillarStr(bazi.month_pillar);
    const dp = getPillarStr(bazi.day_pillar);
    const hp = getPillarStr(bazi.hour_pillar);

    const genderRaw = String(profile?.gender ?? chart?.gender ?? "male").toLowerCase();
    const isFemale = genderRaw === "female" || genderRaw === "1" || genderRaw === "女";
    const genderLabel = isFemale ? "女命（坤造）" : "男命（乾造）";
    const name = String(profile?.name || "命主").trim() || "命主";

    const dm = chart?.day_master || {};
    const dmStem = dm.stem || dp.slice(0, 1) || "丙";
    const dmEl = dm.element || STEM_META[dmStem]?.el || "火";
    const dmYY = dm.yin_yang || STEM_META[dmStem]?.yy || "阳";
    const strength = chart?.day_master_strength || {};

    const wx = chart?.wu_xing_score || { "木": 20, "火": 20, "土": 20, "金": 20, "水": 20 };
    const wxEntries = Object.entries(wx).map(([k, v]) => [k, Number(v) || 0]).sort((a, b) => b[1] - a[1]);
    const strongestEl = wxEntries[0]?.[0] || dmEl;
    const secondEl = wxEntries[1]?.[0] || dmEl;
    const weakestEl = wxEntries[wxEntries.length - 1]?.[0] || "水";

    let bj = chart?.blind_judgment;
    if (!bj || !bj.ok) {
        try {
            bj = new BlindJudgmentEngine().analyze(chart);
        } catch (_) {
            bj = {};
        }
    }
    const pres = bj?.presentation || {};
    const shiShen = chart?.shi_shen || {};
    const daYun = Array.isArray(chart?.da_yun) ? chart.da_yun : [];
    const tombStates = Array.isArray(bj?.timing?.tomb_states) ? bj.timing.tomb_states : [];
    const futureYears = Array.isArray(bj?.timing?.future) ? bj.timing.future : [];

    return {
        name,
        isFemale,
        genderLabel,
        yp,
        mp,
        dp,
        hp,
        fourPillarsText: `${yp} ${mp} ${dp} ${hp}`.trim(),
        dmStem,
        dmEl,
        dmYY,
        dayBranch: dp.slice(1, 2) || "",
        monthBranch: mp.slice(1, 2) || "",
        strength,
        wx,
        wxEntries,
        strongestEl,
        secondEl,
        weakestEl,
        shiShen,
        nayin: chart?.nayin || {},
        kongWang: chart?.kong_wang || {},
        shenSha: chart?.shen_sha || {},
        pres,
        bj,
        daYun,
        tombStates,
        futureYears,
        solarDate: chart?.solar_date || profile?.birthday || "",
        trueSolarTime: chart?.true_solar_time || chart?.effective_time || ""
    };
}

export function buildBaziChartDigest(chart, profile = {}) {
    const c = extractChartCore(chart, profile);
    const ss = c.shiShen;
    const dyLines = c.daYun.slice(0, 8).map((d) => {
        const sp = d.stem_phase ? `${d.stem_phase.name}(${d.stem_phase.start_age}-${d.stem_phase.end_age}岁)` : "";
        const bp = d.branch_phase ? `${d.branch_phase.name}(${d.branch_phase.start_age}-${d.branch_phase.end_age}岁)` : "";
        return `${d.pillar}[${d.start_age}-${d.end_age}岁/${d.start_year}年起 | 十神:${d.stem_shi_shen || ""}/${d.branch_shi_shen || ""} | 分运:${sp}→${bp}]`;
    });
    const tombLines = c.tombStates
        .filter((t) => t && t.detail)
        .slice(0, 4)
        .map((t) => t.detail);
    const futureLines = c.futureYears
        .slice(0, 5)
        .map((f) => `${f.year}${f.ganzhi}(${f.dayun_phase || f.dayun || ""}): ${Array.isArray(f.labels) && f.labels.length ? f.labels.join("、") : "平顺推进"}`);

    return [
        `【命主档案】${c.name} | ${c.genderLabel} | 公历/真太阳时：${c.trueSolarTime || c.solarDate || "四柱直排"}`,
        `【四柱八字】年柱:${c.yp}(${ss.year_stem || ""}/${ss.year_branch || ""}, 纳音:${c.nayin.year || ""}) | 月柱:${c.mp}(${ss.month_stem || ""}/${ss.month_branch || ""}, 纳音:${c.nayin.month || ""}) | 日柱:${c.dp}(日元${c.dmStem}${c.dmEl}/夫妻宫:${c.dayBranch}·${ss.day_branch || ""}, 纳音:${c.nayin.day || ""}) | 时柱:${c.hp}(${ss.hour_stem || ""}/${ss.hour_branch || ""}, 纳音:${c.nayin.hour || ""})`,
        `【日主与五行】日主：${c.dmYY}${c.dmEl}(${c.dmStem}) | 同党得分:${c.strength.self_score ?? "-"} / 异党得分:${c.strength.other_score ?? "-"} | 五行分布：${c.wxEntries.map(([k, v]) => `${k}${v}`).join("、")}（最旺:${c.strongestEl}，偏弱:${c.weakestEl}）`,
        `【盲派第一主功（确定性引擎结论）】主线：${c.pres.title || "气势流通与宫位取象"}（${c.pres.type_label || "结构做功"} · ${c.pres.status_label || "待岁运引动"} · 等级:${c.pres.gong_level_label || "-"}）`,
        `【做功节点与宾主】施功方：${c.pres.actor?.label || "-"}（${c.pres.actor?.position || "-"}） → 受功目标：${c.pres.target?.label || "-"}（${c.pres.target?.position || "-"}） | 枢纽：${c.pres.bridge?.label || "直接作用"} | 成果归属：${c.pres.ownership_label || "-"} | 方向：${c.pres.gong_direction_label || "-"} | 气势：${c.pres.qishi_label || "-"}`,
        c.pres.secondary?.title ? `【次要辅助做功】${c.pres.secondary.title}（${c.pres.secondary.type_label || ""}）` : "",
        tombLines.length ? `【墓库与根气快照】${tombLines.join("；")}` : "",
        `【关键神煞】年:${(c.shenSha.year || []).slice(0, 4).join("、") || "无"} | 月:${(c.shenSha.month || []).slice(0, 4).join("、") || "无"} | 日:${(c.shenSha.day || []).slice(0, 4).join("、") || "无"} | 时:${(c.shenSha.hour || []).slice(0, 4).join("、") || "无"}`,
        `【盲派大运干支分运】${dyLines.join("；")}`,
        futureLines.length ? `【近五年流年应期线索】${futureLines.join("；")}` : ""
    ].filter(Boolean).join("\n");
}

export function computeBaziSynastry(chartA, profileA, chartB, profileB) {
    const a = extractChartCore(chartA, profileA);
    const b = extractChartCore(chartB, profileB);

    let score = 74;
    const highlights = [];
    const cautions = [];
    const pillarComparisons = [];

    // 1. 日主天干关系
    const dmPair = `${a.dmStem}${b.dmStem}`;
    let dmRelation = "";
    if (STEM_HE_PAIRS[dmPair]) {
        score += 10;
        dmRelation = STEM_HE_PAIRS[dmPair];
        highlights.push(`日主天干五合：${a.dmStem}与${b.dmStem}成「${dmRelation}」，天然具备强吸引力与默契感。`);
    } else if (EL_GENERATES[a.dmEl] === b.dmEl || EL_GENERATES[b.dmEl] === a.dmEl) {
        score += 6;
        const giver = EL_GENERATES[a.dmEl] === b.dmEl ? `${a.name}(${a.dmStem}${a.dmEl})` : `${b.name}(${b.dmStem}${b.dmEl})`;
        const receiver = EL_GENERATES[a.dmEl] === b.dmEl ? `${b.name}(${b.dmStem}${b.dmEl})` : `${a.name}(${a.dmStem}${b.dmEl})`;
        dmRelation = `${giver}生助${receiver}（五行相生）`;
        highlights.push(`日主五行相生：${dmRelation}，日常沟通包容度较高，易形成自然扶持。`);
    } else if (a.dmEl === b.dmEl) {
        score += 4;
        dmRelation = a.dmYY !== b.dmYY ? `同属${a.dmEl}行且阴阳互补` : `同属${a.dmStem}${a.dmEl}比和同频`;
        highlights.push(`日主同气共振：双方${dmRelation}，三观底色接近，容易理解彼此想法。`);
    } else if (STEM_CHONG_PAIRS.has(dmPair)) {
        score -= 3;
        dmRelation = `${a.dmStem}${b.dmStem}天干相激（张力型互补）`;
        cautions.push(`日主处事节奏差异明显（${a.dmStem}与${b.dmStem}对冲），遇到重大决策宜先对齐目标再分工，忌硬碰硬争对错。`);
    } else {
        score += 2;
        dmRelation = `${a.dmEl}与${b.dmEl}克中有制（互补磨合）`;
    }

    // 2. 四柱逐宫互动（尤其日支婚姻宫与月支价值观门户）
    const slots = [
        { key: "year", label: "年柱（家庭背景与早年根基）", pa: a.yp, pb: b.yp, weight: 2 },
        { key: "month", label: "月柱（生活习惯与处事门户）", pa: a.mp, pb: b.mp, weight: 4 },
        { key: "day", label: "日柱（核心亲密关系与婚姻宫）", pa: a.dp, pb: b.dp, weight: 7 },
        { key: "hour", label: "时柱（远期愿景与晚年归宿）", pa: a.hp, pb: b.hp, weight: 3 }
    ];

    for (const s of slots) {
        const sa = s.pa.slice(0, 1);
        const sb = s.pb.slice(0, 1);
        const ba = s.pa.slice(1, 2);
        const bb = s.pb.slice(1, 2);
        const bPair = `${ba}${bb}`;
        const notes = [];

        if (STEM_HE_PAIRS[`${sa}${sb}`]) {
            notes.push(`${sa}${sb}天干相合`);
            score += Math.ceil(s.weight * 0.5);
        }
        if (BRANCH_LIUHE[bPair]) {
            notes.push(BRANCH_LIUHE[bPair]);
            score += s.weight;
            if (s.key === "day") highlights.push(`婚姻宫六合：双方日支「${ba}」与「${bb}」六合，亲密关系黏性与生活协同度极佳。`);
        } else {
            const sanhe = BRANCH_SANHE_GROUPS.find((g) => ba !== bb && g.set.has(ba) && g.set.has(bb));
            if (sanhe) {
                notes.push(sanhe.label);
                score += Math.ceil(s.weight * 0.8);
                if (s.key === "day") highlights.push(`婚姻宫半合：双方日支「${ba}${bb}」构成${sanhe.label}，共同应对外部事务时默契顺畅。`);
            }
        }

        if (BRANCH_CHONG[bPair]) {
            notes.push(BRANCH_CHONG[bPair]);
            score -= Math.ceil(s.weight * 0.7);
            if (s.key === "day") {
                cautions.push(`夫妻宫存在「${ba}${bb}相冲」：情绪激动时容易话赶话，建议保留适度个人空间或聚少离多式弹性节奏化解。`);
            } else if (s.key === "month") {
                cautions.push(`月支「${ba}${bb}相冲」：消费观或日常作息节奏有差异，适合建立清晰的财务与家务分工。`);
            }
        } else if (BRANCH_HAI.has(bPair)) {
            notes.push(`${ba}${bb}相穿/害`);
            score -= Math.ceil(s.weight * 0.4);
            if (s.key === "day") cautions.push(`日支「${ba}${bb}相害」：需防小事猜忌或外部亲友意见干扰二人核心信任。`);
        }

        if (notes.length === 0) {
            const ela = BRANCH_EL[ba] || "";
            const elb = BRANCH_EL[bb] || "";
            if (ela && elb && (EL_GENERATES[ela] === elb || EL_GENERATES[elb] === ela)) {
                notes.push(`地支${ela}${elb}相生`);
                score += 2;
            } else if (ela && ela === elb) {
                notes.push(`地支${ela}气同频`);
                score += 1;
            } else {
                notes.push("平和独立");
            }
        }

        pillarComparisons.push({
            slot: s.key,
            label: s.label,
            pillarA: s.pa,
            pillarB: s.pb,
            relation: notes.join(" · ")
        });
    }

    // 3. 五行互补度检验
    if (b.strongestEl === a.weakestEl || b.secondEl === a.weakestEl) {
        score += 5;
        highlights.push(`五行精准互补：${b.name}盘中旺盛的「${a.weakestEl}」恰好补足${a.name}原局相对偏弱的一环。`);
    }
    if (a.strongestEl === b.weakestEl || a.secondEl === b.weakestEl) {
        score += 5;
        highlights.push(`能量双向滋养：${a.name}盘中充沛的「${b.weakestEl}」亦能有效平衡${b.name}的五行急需。`);
    }

    const boundedScore = Math.max(62, Math.min(97, Math.round(score)));
    const levelLabel = boundedScore >= 88
        ? "天作良缘 · 深度互补"
        : boundedScore >= 79
            ? "良性契合 · 携手共进"
            : boundedScore >= 70
                ? "张力互补 · 需重磨合"
                : "课题伴侣 · 求同存异";

    if (highlights.length === 0) {
        highlights.push(`双方做功主线分别为「${a.pres.title || "稳健求进"}」与「${b.pres.title || "顺势而为"}」，格局互不倾轧，适合在明确分工下合作共处。`);
    }
    if (cautions.length === 0) {
        cautions.push(`双方命局并无剧烈刑冲硬伤，主要留意流年逢「${a.dayBranch}」「${b.dayBranch}」被引动年份的情绪换位沟通即可。`);
    }

    return {
        score: boundedScore,
        levelLabel,
        dmRelation,
        personA: {
            name: a.name,
            genderLabel: a.genderLabel,
            fourPillars: a.fourPillarsText,
            dayMaster: `${a.dmStem}${a.dmEl}`,
            mainline: a.pres.title || "原局气势平衡",
            wx: a.wx
        },
        personB: {
            name: b.name,
            genderLabel: b.genderLabel,
            fourPillars: b.fourPillarsText,
            dayMaster: `${b.dmStem}${b.dmEl}`,
            mainline: b.pres.title || "原局气势平衡",
            wx: b.wx
        },
        pillarComparisons,
        highlights,
        cautions
    };
}

function buildDeterministicBaziReport({ topic, chart, profile, partnerChart, partnerProfile, question, synastry }) {
    const c = extractChartCore(chart, profile);
    const mainlineTitle = c.pres.title || `${c.dmStem}${c.dmEl}日主顺势取象`;
    const actorText = c.pres.actor ? `${c.pres.actor.position}「${c.pres.actor.label}」` : `日主「${c.dmStem}${c.dmEl}」`;
    const targetText = c.pres.target ? `${c.pres.target.position}「${c.pres.target.label}」` : `月令「${c.mp}」`;
    const bridgeText = c.pres.bridge ? `，并借${c.pres.bridge.position}「${c.pres.bridge.label}」衔接枢纽` : "";
    const ownershipText = c.pres.ownership_label || "主位得用";
    const qishiText = c.pres.qishi_label || `${c.strongestEl}、${c.secondEl}气势较集中`;

    const dyOverview = c.daYun.slice(0, 6).map((d) => {
        const sp = d.stem_phase ? `${d.stem_phase.name}(${d.stem_phase.start_age}—${d.stem_phase.end_age}岁)` : "";
        const bp = d.branch_phase ? `${d.branch_phase.name}(${d.branch_phase.start_age}—${d.branch_phase.end_age}岁)` : "";
        return `- **${d.pillar}大运（${d.start_age}—${d.end_age}岁，${d.start_year}年起）**：十神为「${d.stem_shi_shen || ""} / ${d.branch_shi_shen || ""}」，盲派分运按 **${sp} → ${bp}** 递进，重点引动${d.nayin || ""}气机。`;
    }).join("\n");

    const futureList = c.futureYears.slice(0, 5).map((f) => {
        const tags = Array.isArray(f.labels) && f.labels.length ? f.labels.join("；") : "适合稳扎稳打、蓄力深耕";
        return `- **${f.year} ${f.ganzhi}年（${f.dayun_phase || f.dayun || "当前运"}）**：${tags}。`;
    }).join("\n");

    if (topic === "hepan" && partnerChart) {
        const syn = synastry || computeBaziSynastry(chart, profile, partnerChart, partnerProfile);
        return [
            `## 缘书 · 双人关系合盘深度报告（契合指数：${syn.score} 分 · ${syn.levelLabel}）`,
            "",
            `### 一、 双方命局底色对照`,
            `- **${syn.personA.name}（${syn.personA.genderLabel}）**：四柱 **${syn.personA.fourPillars}**，日主 **${syn.personA.dayMaster}**，盲派主功「**${syn.personA.mainline}**」。`,
            `- **${syn.personB.name}（${syn.personB.genderLabel}）**：四柱 **${syn.personB.fourPillars}**，日主 **${syn.personB.dayMaster}**，盲派主功「**${syn.personB.mainline}**」。`,
            `- **日元核心关系**：**${syn.dmRelation}**。`,
            "",
            `### 二、 缘分共振亮点`,
            ...syn.highlights.map((h) => `- ${h}`),
            "",
            `### 三、 四柱宫位互动拆解`,
            ...syn.pillarComparisons.map((p) => `- **${p.label}**：${syn.personA.name}「${p.pillarA}」对照 ${syn.personB.name}「${p.pillarB}」 → **${p.relation}**`),
            "",
            `### 四、 现实磨合提醒与长久经营建议`,
            ...syn.cautions.map((x) => `- ${x}`),
            `- **长期相处心法**：尊重彼此原局做功主线的差异，把对方的强势五行视为团队与家庭的外部铠甲，在重大置业、婚育或合作节点优先选择双方夫妻宫不受剧烈冲克的平顺流年推进。`
        ].join("\n");
    }

    if (topic === "guide") {
        return [
            `## 人生指南 · 优势放大与关键破局策略`,
            "",
            `### 一、 你的底层核心优势`,
            `- **命盘锚点**：${c.genderLabel} **${c.fourPillarsText}**，日元 **${c.dmStem}${c.dmEl}** 坐 **${c.dayBranch}（${c.shiShen.day_branch || "夫妻宫"}）**。`,
            `- **第一核心长板**：原局确立「**${mainlineTitle}**」（${c.pres.type_label || "核心做功"} · ${c.pres.status_label || "成立"}）。由${actorText}向${targetText}发力${bridgeText}，成果呈现「**${ownershipText}**」。这意味着你在面对复杂现实任务时，擅长通过结构化借力达成结果，而非单纯靠体力硬扛。`,
            `- **气势加成**：盘面 **${qishiText}**，在顺应主流五行能量的环境中极易脱颖而出。`,
            "",
            `### 二、 容易内耗的性格盲区`,
            `- **五行短板留意**：原局 **${c.strongestEl}** 气偏盛（${c.wx[c.strongestEl]}），而 **${c.weakestEl}** 气相对偏弱（${c.wx[c.weakestEl]}）。当压力集中时，容易在「过度思虑追求完美」与「急于一步到位」之间摇摆。`,
            c.tombStates.length ? `- **墓库收放课题**：${c.tombStates[0].detail}。平时擅长沉淀积累，但需避免把压力闷在心里，逢冲开/引动之年才是集中兑现期。` : `- **宾主节奏平衡**：年柱「${c.yp}」与月柱「${c.mp}」代表外部平台与早年环境，日时「${c.dp} ${c.hp}」代表自身内核，切忌为迎合外部评价而透支主位精力。`,
            "",
            `### 三、 近五年行动节奏参考`,
            futureList || `- 结合当前大运干支分运节奏，建议把核心资源聚焦在主功关联的专业能力与长期资产上。`,
            "",
            `### 四、 日常借势微习惯`,
            `1. **决策准则**：凡事检验是否契合「${mainlineTitle}」这一做功闭环——有明确抓手与转化路径的事果断深耕，纯消耗情绪的无效社交果断做减法；`,
            `2. **能量调和**：日常办公与生活空间可适度补充与「${c.weakestEl}」相关的沉静习惯（如规律复盘、阶段性断舍离），让旺相之气更有章法地输出。`
        ].join("\n");
    }

    if (topic === "talent") {
        return [
            `## 天赋觉醒 · 事业赛道与财富格局解析`,
            "",
            `### 一、 盲派取财官路径（怎么赚钱最顺）`,
            `- **原局做功主轴**：**${mainlineTitle}**（等级：**${c.pres.gong_level_label || "核心级"}**，${ownershipText}）。`,
            `- **路径拆解**：命局以${actorText}为发力点，作用至${targetText}${bridgeText}。盲派看财富与事业重在「做功效率」而非死看身强身弱——你的命局气势在于 **${qishiText}**，最适合依靠**专业壁垒、资源整合或体系化交付**获取回报，而不适合纯拼低价或无门槛的零散劳务。`,
            "",
            `### 二、 适合角色定位：独当一面 vs 借船出海`,
            `- **宾主结构提示**：月柱门户「**${c.mp}**（${c.shiShen.month_stem || ""}/${c.shiShen.month_branch || ""}）」连接日时主位「**${c.dp} ${c.hp}**」，方向属于「**${c.pres.gong_direction_label || "宾主联动做功"}**」。`,
            `- **职场与创业建议**：前期非常适合依托成熟平台、行业头部机构或强专业团队快速积累信用背书（借宾位之势）；待进入主功得地的大运分运阶段，再以核心合伙人、独立工作室或专项负责人身份掌握分配权。`,
            "",
            `### 三、 财富守成与风险风控`,
            `- **进财窗口**：逢引动「${c.pres.actor?.label?.slice(0, 1) || c.dmStem}」「${c.pres.target?.label?.slice(0, 1) || c.dayBranch}」做功闭环的流年，往往伴随职位跃迁、大单落地或资产增值。`,
            `- **守财铁律**：原局空亡在「日空 ${c.kongWang.day || "-"} / 时空 ${c.kongWang.hour || "-"}」，对于不熟悉的高杠杆投机或熟人情面担保务必保持克制，把现金流转化为长期稳健资产最为有利。`
        ].join("\n");
    }

    if (topic === "love") {
        const spouseStarHint = c.isFemale
            ? "女命以正官、七杀观察异性缘与伴侣互动，同时重看日支夫妻宫之向背"
            : "男命以正财、偏财观察异性缘与伴侣互动，同时重看日支夫妻宫之向背";
        return [
            `## 爱情图鉴 · 夫妻宫、正缘画像与婚恋经营`,
            "",
            `### 一、 夫妻宫（日柱 ${c.dp}）底层结构`,
            `- **宫位落点**：日元 **${c.dmStem}${c.dmEl}** 坐下夫妻宫为 **「${c.dayBranch}」（${c.shiShen.day_branch || "核心宫位"}）**，日柱纳音「${c.nayin.day || ""}」。${spouseStarHint}。`,
            `- **亲密关系需求**：日支居「${c.shiShen.day_branch || "主位"}」，说明你在感情里看重精神同频与现实担当并重，表面理性克制，一旦认定则会把对方纳入自己的人生主线规划之中。`,
            "",
            `### 二、 正缘伴侣画像与吸引模式`,
            `- **气质特征**：结合日支「${c.dayBranch}」藏干与月日互动，正缘多具备务实干练、有独立主见或一技之长的特质，并非浮夸虚荣之人；相识场景多与工作业务交集、专业圈层或熟人信赖推荐有关。`,
            `- **关系做功联动**：在原局「${mainlineTitle}」结构中，日柱主位参与度高，意味着好的伴侣关系往往能直接促进你的事业稳定与心性成熟。`,
            "",
            `### 三、 相处之道与感情波动防范`,
            `- **沟通关键**：当流年地支与夫妻宫「${c.dayBranch}」发生冲、合、刑变化时，往往是关系推进（定情、同居、婚嫁、添丁）或生活环境变动的节点。`,
            `- **经营建议**：未婚者宜在流年引动夫妻宫或配偶星透干之年主动拓展优质社交圈；已婚或有稳定伴侣者，建议在重大财务与家庭决策上多用商量替代替对方做决定，保持温暖正向反馈。`
        ].join("\n");
    }

    if (topic === "kline") {
        return [
            `## 人生 K 线 · 盲派大运干支分运全周期批注`,
            "",
            `> 盲派岁运核心法则：**大运十年一柱，前五年重看天干，后五年重看地支（五年一交、十年两交）**；流年干支则在对应阶段门打开时触发具体应期。`,
            "",
            `### 一、 大运阶段走势逐程拆解`,
            dyOverview || "- 当前命局大运序列平稳铺开，可点击上方 K 线节点查看逐年流年干支详情。",
            "",
            `### 二、 近五年流年关键拐点提示`,
            futureList || "- 近期流年整体平稳过渡，按原局主线稳步积累即可。",
            "",
            `### 三、 周期操盘建议`,
            `- **上升波段（主功得助期）**：当大运分运与原局「${mainlineTitle}」同向发力时，宜果断扩大事业半径、争取核心岗位或推进关键人生大事；`,
            `- **盘整蓄力期（交运转换年）**：凡逢「交运年」（节气交接换运前后），外部环境与个人心境易有切换感，策略上宜稳健过渡、深耕内功，待新运势能明朗后再加速发力。`
        ].join("\n");
    }

    if (topic === "qa") {
        return [
            `## 命盘专项推演解答`,
            "",
            `> **针对提问**：${question || "当前命局整体发展建议"}`,
            "",
            `### 一、 结合原局结构定位`,
            `你的命盘四柱为 **${c.fourPillarsText}**（${c.genderLabel}，日主 **${c.dmStem}${c.dmEl}**），确定性盲派引擎识别的第一主功为 **「${mainlineTitle}」**（${c.pres.status_label || "结构清晰"}，${ownershipText}），盘面气势集中于 **${qishiText}**。`,
            "",
            `### 二、 岁运应期与具体研判`,
            futureList || `- 当前阶段宜紧扣日时主位优势稳步推进。`,
            "",
            `### 三、 可执行行动建议`,
            `1. **顺主功而行**：评估该事项是否有利于强化「${actorText} → ${targetText}」的价值闭环，契合主功的选择往往事半功倍；`,
            `2. **择节点而动**：遇到交运换挡期先做小步验证，逢主线引动之年再集中资源全力突破。`
        ].join("\n");
    }

    // Default: ming_shu (先天命书 · 人生命理通鉴)
    return [
        `## 先天命书 · 盲派四柱命理通鉴`,
        "",
        `### 一、 命局总纲与日元气象`,
        `- **四柱干支**：**${c.yp}**（年） · **${c.mp}**（月） · **${c.dp}**（日） · **${c.hp}**（时） —— ${c.genderLabel}`,
        `- **日元本色**：日主 **${c.dmStem}${c.dmEl}**（${c.dmYY}${c.dmEl}），生于 **${c.mp}** 月令，坐下 **${c.dayBranch}（${c.shiShen.day_branch || ""}）**，时归 **${c.hp}**。五行能量分布为 **${c.wxEntries.map(([k, v]) => `${k} ${v}`).join(" / ")}**，整体呈现 **${qishiText}** 之象。`,
        "",
        `### 二、 盲派第一主功与格局层次`,
        `- **核心做功主线**：**${mainlineTitle}**（${c.pres.type_label || "主线做功"} · ${c.pres.status_label || "有效成立"} · 结构层级 **${c.pres.gong_level_label || "主力格局"}**）。`,
        `- **做功机理**：${c.pres.summary || `命局通过${actorText}对${targetText}形成明确作用关系${bridgeText}。`}`,
        `- **宾主与成果归属**：施功位于 **${c.pres.actor?.position || "原局核心位"}**，受功落于 **${c.pres.target?.position || "目标宫位"}**，最终判定为「**${ownershipText}**」（${c.pres.gong_direction_label || "宾主协同"}）。${c.pres.secondary?.title ? `同时辅以次要结构「**${c.pres.secondary.title}**」，层次更加立体。` : ""}`,
        "",
        `### 三、 四柱宫位人生意象`,
        `- **年柱 ${c.yp}（祖基与早年远方）**：天干${c.shiShen.year_stem || ""}、地支${c.shiShen.year_branch || ""}，纳音${c.nayin.year || ""}，主早年眼界开阔，适合向更大平台借势发展。`,
        `- **月柱 ${c.mp}（门户与青年事业盘）**：天干${c.shiShen.month_stem || ""}、地支${c.shiShen.month_branch || ""}，月令门户是社会立身之本，直接参与核心做功，青年至中年事业驱动力充足。`,
        `- **日柱 ${c.dp}（自身内核与婚姻宫）**：日坐${c.shiShen.day_branch || ""}，主内心有定力与底线，关键时刻能拿主意。`,
        `- **时柱 ${c.hp}（晚景归宿与长期资产/子女宫）**：天干${c.shiShen.hour_stem || ""}、地支${c.shiShen.hour_branch || ""}，晚年归宿稳健，重长期价值沉淀。`,
        "",
        `### 四、 大运走势与近五年岁运前瞻`,
        dyOverview,
        "",
        futureList ? `### 五、 近五年流年关注重点\n${futureList}` : ""
    ].filter(Boolean).join("\n");
}

const TOPIC_PROMPTS = {
    ming_shu: "请撰写《先天命书 · 盲派四柱命理通鉴》，包含：1.命局总纲与日元气象；2.盲派第一主功与宾主格局深度拆解（必须紧扣提供的确定性做功主线、施功受功节点与成果归属）；3.四柱宫位（年月日時）人生意象；4.一生大运干支分运阶段脉络总结。",
    guide: "请撰写《人生指南 · 优势放大与破局策略》，包含：1.命局最大的3个天赋长板（结合盲派做功主线与气势）；2.性格与决策中容易内耗的盲区（结合五行偏颇或墓库/冲合特征）；3.近五年流年行动节奏与关键窗口；4.日常工作生活借势微建议。",
    talent: "请撰写《天赋觉醒 · 事业赛道与财富格局解析》，包含：1.盲派取财官做功路径（靠什么方式创造价值最顺）；2.适合的行业属性与职场角色定位（独当一面还是借平台之力，结合宾主宫位）；3.大运事业黄金期与财富守成风控建议。",
    love: "请撰写《爱情图鉴 · 婚恋正缘与相处之道》，包含：1.日柱夫妻宫与配偶星结构深度剖析；2.正缘伴侣性格气质画像与相识机缘；3.亲密关系中的相处雷区与磨合心法；4.值得把握的感情推进流年线索。",
    kline: "请结合盲派『大运十年一柱、干支各管五年（五年一交）』规则，撰写《人生 K 线 · 大运流年全周期批注》，按早年、青年发力期、中年中坚期、晚年守成期逐段点评关键大运走势及交运转换注意事项。",
    hepan: "请基于双方八字档案与确定性合盘结论，撰写《缘书 · 双人关系合盘深度解读》，包含：1.双方日主与盲派格局底色对照；2.核心吸引力与默契来源（结合天干地支合化与五行互补）；3.婚姻宫与日常相处潜在摩擦点；4.让关系长久稳固的现实经营建议。",
    qa: "请针对用户提出的专项问题，严格依据该命盘的四柱干支、盲派第一主功、墓库根气及大运流年分运事实，给出条理清晰、客观务实、有具体行动参考价值的命理推演解答。"
};

export async function generateBaziAiReport({
    aiBinding,
    modelChain = [],
    topic = "ming_shu",
    chart,
    profile = {},
    partnerChart = null,
    partnerProfile = {},
    question = ""
}) {
    if (!chart || typeof chart !== "object" || !chart.bazi) {
        throw new Error("缺少有效命盘数据");
    }

    const cleanTopic = Object.prototype.hasOwnProperty.call(TOPIC_PROMPTS, topic) ? topic : "ming_shu";
    const synastry = (cleanTopic === "hepan" && partnerChart && partnerChart.bazi)
        ? computeBaziSynastry(chart, profile, partnerChart, partnerProfile)
        : null;

    const digestA = buildBaziChartDigest(chart, profile);
    let userPayload = `【命盘确定性排盘与盲派判盘档案】\n${digestA}`;

    if (cleanTopic === "hepan" && partnerChart && synastry) {
        const digestB = buildBaziChartDigest(partnerChart, partnerProfile);
        userPayload += `\n\n【第二人（合盘对象）确定性档案】\n${digestB}\n\n【确定性合盘引擎核算结果】\n契合指数：${synastry.score}分（${synastry.levelLabel}）\n日元关系：${synastry.dmRelation}\n四柱对照：${synastry.pillarComparisons.map((p) => `${p.label}:${p.pillarA} vs ${p.pillarB}(${p.relation})`).join("；")}\n共振亮点：${synastry.highlights.join("；")}\n磨合提醒：${synastry.cautions.join("；")}`;
    }

    if (question && String(question).trim()) {
        userPayload += `\n\n【用户具体追问】\n${String(question).trim().slice(0, 1200)}`;
    }

    const systemPrompt = [
        "你是精通传统子平与盲派命理（重宾主、做功主线、气势、墓库、大运干支五年分运）的资深命理研究学者与现代人生规划顾问。",
        "铁律要求：",
        "1. 100% 忠于下方提供的【确定性排盘与盲派判盘档案】中的四柱干支、十神、五行分数、盲派第一主功和大运年龄，严禁自行编造或篡改任何天干地支、节气或年份！",
        "2. 语言风格专业沉稳、通俗透彻、现代理性，用非专业人士也能读懂的清晰逻辑解释盲派做功结论背后的现实人生含义；严禁恐吓宿命论，严禁出现任何编程或技术词汇。",
        "3. 使用结构优美的 Markdown 排版（二级标题 `##`、三级标题 `###`、加粗重点与条理列表），篇幅充实（约 700～1200 字），直接输出正文，不要寒暄客套。"
    ].join("\n");

    const taskInstruction = TOPIC_PROMPTS[cleanTopic] || TOPIC_PROMPTS.ming_shu;

    if (aiBinding && typeof aiBinding.run === "function" && Array.isArray(modelChain) && modelChain.length > 0) {
        const messages = [
            { role: "system", content: systemPrompt },
            { role: "user", content: `${taskInstruction}\n\n${userPayload}` }
        ];
        for (const modelId of modelChain) {
            try {
                const payload = {
                    messages,
                    max_tokens: 2200,
                    temperature: 0.38
                };
                if (modelId.includes("qwen3")) {
                    payload.chat_template_kwargs = { enable_thinking: false };
                }
                const rawRes = await aiBinding.run(modelId, payload);
                let text = "";
                if (typeof rawRes === "string") text = rawRes;
                else if (typeof rawRes?.response === "string") text = rawRes.response;
                else if (Array.isArray(rawRes?.choices) && rawRes.choices[0]?.message?.content) {
                    const c = rawRes.choices[0].message.content;
                    text = typeof c === "string" ? c : Array.isArray(c) ? c.map((p) => p?.text || "").join("") : "";
                } else if (typeof rawRes?.result?.response === "string") {
                    text = rawRes.result.response;
                }
                text = String(text || "")
                    .replace(/<think>[\s\S]*?<\/think>/gi, "")
                    .replace(/<\/?think>/gi, "")
                    .trim();
                if (text.length >= 120) {
                    return {
                        ok: true,
                        topic: cleanTopic,
                        text,
                        model: modelId,
                        synastry
                    };
                }
            } catch (_) {
                // 自动降级尝试下一个模型或回退至确定性盲派引擎报告
            }
        }
    }

    const fallbackText = buildDeterministicBaziReport({
        topic: cleanTopic,
        chart,
        profile,
        partnerChart,
        partnerProfile,
        question,
        synastry
    });

    return {
        ok: true,
        topic: cleanTopic,
        text: fallbackText,
        model: "blind-judgment-deterministic-v2",
        synastry
    };
}
