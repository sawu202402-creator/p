/**
 * assets/bazi-deep.js — 云端 AI 深度命书解读、交互式人生 K 线图与双人关系合盘工作台
 */
(function () {
  'use strict';

  const PASSCODE_STORAGE_KEY = 'p_studio_access_code';
  const SAVED_LIST_KEY = 'baziSavedProfilesV2';

  const TOPIC_META = {
    ming_shu: { kicker: 'CLOUD AI · 先天命书', title: '先天命书 · 盲派四柱命理通鉴' },
    guide: { kicker: 'CLOUD AI · 人生指南', title: '人生指南 · 优势盲区与关键破局策略' },
    talent: { kicker: 'CLOUD AI · 天赋觉醒', title: '天赋觉醒 · 事业赛道与财富格局解析' },
    love: { kicker: 'CLOUD AI · 爱情图鉴', title: '爱情图鉴 · 夫妻宫、正缘画像与婚恋经营' },
    kline: { kicker: 'DESTINY K-LINE · 岁运曲线', title: '人生 K 线 · 大运干支分运全周期批注' },
    hepan: { kicker: 'SYNASTRY · 缘书合盘', title: '缘书 · 双人关系合盘深度报告' },
    qa: { kicker: 'CUSTOM Q&A · 专项推演', title: '命盘专项追问推演解答' }
  };

  const STEM_EL = { '甲': '木', '乙': '木', '丙': '火', '丁': '火', '戊': '土', '己': '土', '庚': '金', '辛': '金', '壬': '水', '癸': '水' };
  const BRANCH_EL = { '子': '水', '丑': '土', '寅': '木', '卯': '木', '辰': '土', '巳': '火', '午': '火', '未': '土', '申': '金', '酉': '金', '戌': '土', '亥': '水' };
  const EL_GEN = { '木': '火', '火': '土', '土': '金', '金': '水', '水': '木' };

  let activeTopic = 'ming_shu';
  let currentMarkdown = '';
  let currentChart = null;
  let currentProfile = {};
  let klinePoints = [];
  let activeKlineIndex = 0;
  let lastPartnerChart = null;
  let lastPartnerProfile = null;
  let reqCounter = 0;

  function $(id) { return document.getElementById(id); }

  function escHtml(v) {
    return String(v ?? '').replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function formatInlineMd(escaped) {
    return escaped
      .replace(/`([^`]+)`/g, '<code>$1</code>')
      .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
      .replace(/\*([^*]+)\*/g, '<em>$1</em>');
  }

  function renderMarkdown(md) {
    const lines = String(md || '').replace(/\r\n/g, '\n').trim().split('\n');
    const out = [];
    let listTag = '';
    const closeList = function () {
      if (listTag) { out.push('</' + listTag + '>'); listTag = ''; }
    };
    for (let i = 0; i < lines.length; i++) {
      const line = lines[i].trim();
      if (!line) { closeList(); continue; }
      if (/^---+$/.test(line)) { closeList(); out.push('<hr>'); continue; }
      const hm = /^(#{1,4})\s+(.+)$/.exec(line);
      if (hm) {
        closeList();
        const lv = Math.min(3, Math.max(2, hm[1].length));
        out.push('<h' + lv + '>' + formatInlineMd(escHtml(hm[2])) + '</h' + lv + '>');
        continue;
      }
      if (line.startsWith('>')) {
        closeList();
        out.push('<blockquote>' + formatInlineMd(escHtml(line.replace(/^>\s?/, ''))) + '</blockquote>');
        continue;
      }
      const ul = /^[-*•]\s+(.+)$/.exec(line);
      if (ul) {
        if (listTag !== 'ul') { closeList(); listTag = 'ul'; out.push('<ul>'); }
        out.push('<li>' + formatInlineMd(escHtml(ul[1])) + '</li>');
        continue;
      }
      const ol = /^\d+[.)、]\s+(.+)$/.exec(line);
      if (ol) {
        if (listTag !== 'ol') { closeList(); listTag = 'ol'; out.push('<ol>'); }
        out.push('<li>' + formatInlineMd(escHtml(ol[1])) + '</li>');
        continue;
      }
      closeList();
      out.push('<p>' + formatInlineMd(escHtml(line)) + '</p>');
    }
    closeList();
    return out.join('\n');
  }

  function chartCachePrefix(chart, profile) {
    const b = chart?.bazi || {};
    const pStr = ['year_pillar', 'month_pillar', 'day_pillar', 'hour_pillar']
      .map(function (k) { return (b[k]?.heavenly_stem || '') + (b[k]?.earthly_branch || ''); })
      .join('');
    return 'baziAiV2:' + pStr + ':' + (profile?.gender || 'male') + ':';
  }

  function compactChartForApi(chart) {
    if (!chart || typeof chart !== 'object') return null;
    return {
      input_mode: chart.input_mode,
      solar_date: chart.solar_date,
      true_solar_time: chart.true_solar_time,
      bazi: chart.bazi,
      day_master: chart.day_master,
      day_master_strength: chart.day_master_strength,
      wu_xing_score: chart.wu_xing_score,
      shi_shen: chart.shi_shen,
      nayin: chart.nayin,
      kong_wang: chart.kong_wang,
      shen_sha: chart.shen_sha,
      blind_judgment: chart.blind_judgment ? {
        ok: chart.blind_judgment.ok,
        presentation: chart.blind_judgment.presentation,
        timing: chart.blind_judgment.timing ? {
          tomb_states: chart.blind_judgment.timing.tomb_states,
          future: chart.blind_judgment.timing.future
        } : undefined
      } : undefined,
      da_yun: Array.isArray(chart.da_yun) ? chart.da_yun.slice(0, 10).map(function (d) {
        return {
          index: d.index,
          pillar: d.pillar,
          heavenly_stem: d.heavenly_stem,
          earthly_branch: d.earthly_branch,
          start_age: d.start_age,
          end_age: d.end_age,
          start_year: d.start_year,
          stem_shi_shen: d.stem_shi_shen,
          branch_shi_shen: d.branch_shi_shen,
          nayin: d.nayin,
          stem_phase: d.stem_phase ? { name: d.stem_phase.name, start_age: d.stem_phase.start_age, end_age: d.stem_phase.end_age } : null,
          branch_phase: d.branch_phase ? { name: d.branch_phase.name, start_age: d.branch_phase.start_age, end_age: d.branch_phase.end_age } : null
        };
      }) : []
    };
  }

  async function postWithPasscode(url, payload) {
    let code = '';
    try { code = localStorage.getItem(PASSCODE_STORAGE_KEY) || ''; } catch (_) {}
    const doFetch = function (c) {
      const headers = { 'Content-Type': 'application/json' };
      if (c) headers['X-Access-Code'] = c;
      return fetch(url, { method: 'POST', headers: headers, body: JSON.stringify(payload) });
    };
    let res = await doFetch(code);
    if (res.status === 401) {
      const errJson = await res.clone().json().catch(function () { return {}; });
      if (errJson.accessCodeRequired) {
        const entered = window.prompt('当前站点已开启云端 AI 访问口令，请输入口令解锁：') || '';
        if (!entered.trim()) throw new Error('需要输入访问口令后才能调用云端 AI');
        try { localStorage.setItem(PASSCODE_STORAGE_KEY, entered.trim()); } catch (_) {}
        res = await doFetch(entered.trim());
      }
    }
    const data = await res.json().catch(function () { return { ok: false, message: '服务响应异常' }; });
    if (!res.ok || !data.ok) {
      throw new Error(data.message || data.error || '解读生成失败');
    }
    return data;
  }

  // Deterministic Blind-School Destiny K-Line Builder
  function buildKlineSeries(chart) {
    const daYun = Array.isArray(chart?.da_yun) ? chart.da_yun.slice(0, 9) : [];
    if (!daYun.length) return [];
    const wx = chart?.wu_xing_score || { '木': 20, '火': 20, '土': 20, '金': 20, '水': 20 };
    const dmStem = chart?.day_master?.stem || chart?.bazi?.day_pillar?.heavenly_stem || '丙';
    const dmEl = chart?.day_master?.element || STEM_EL[dmStem] || '火';
    const strong = Boolean(chart?.day_master_strength?.strong);
    const pres = chart?.blind_judgment?.presentation || {};
    const actorChar = (pres.actor?.label || '').slice(0, 1);
    const targetChar = (pres.target?.label || '').slice(0, 1);
    const bridgeChar = (pres.bridge?.label || '').slice(0, 1);
    const curYear = new Date().getFullYear();

    // Favored elements heuristic combining WuXing balance + blind-school mainline participation
    const wxSorted = Object.entries(wx).map(function (kv) { return [kv[0], Number(kv[1]) || 20]; }).sort(function (a, b) { return a[1] - b[1]; });
    const needEl1 = wxSorted[0]?.[0] || '木';
    const needEl2 = wxSorted[1]?.[0] || '水';
    const excessEl = wxSorted[wxSorted.length - 1]?.[0] || '土';

    function scoreChar(ch) {
      const el = STEM_EL[ch] || BRANCH_EL[ch] || '';
      let s = 0;
      if (!el) return 0;
      if (ch === actorChar || ch === bridgeChar) s += 11;
      if (ch === targetChar) s += 6;
      if (el === needEl1) s += 9;
      else if (el === needEl2) s += 6;
      else if (el === excessEl) s -= 6;
      if (!strong && (el === dmEl || EL_GEN[el] === dmEl)) s += 5;
      if (strong && (EL_GEN[dmEl] === el)) s += 5;
      return s;
    }

    let prevClose = 68;
    return daYun.map(function (dy, idx) {
      const stemDelta = scoreChar(dy.heavenly_stem);
      const branchDelta = scoreChar(dy.earthly_branch);
      const open = Math.max(46, Math.min(92, Math.round(prevClose * 0.55 + (68 + stemDelta) * 0.45)));
      const close = Math.max(46, Math.min(94, Math.round(68 + stemDelta * 0.4 + branchDelta * 0.75)));
      const liuNian = Array.isArray(dy.liu_nian) ? dy.liu_nian : [];
      let peakYear = liuNian[0]?.year || dy.start_year || '';
      let peakGz = liuNian[0]?.ganzhi || dy.pillar;
      let maxSub = Math.max(open, close) + 4;
      let minSub = Math.min(open, close) - 4;
      let isCurrent = false;

      liuNian.forEach(function (ln) {
        if (Number(ln.year) === curYear) isCurrent = true;
        const yScore = Math.round((open + close) / 2 + (scoreChar(ln.heavenly_stem) + scoreChar(ln.earthly_branch)) * 0.38);
        if (yScore > maxSub) {
          maxSub = Math.min(97, yScore);
          peakYear = ln.year;
          peakGz = ln.ganzhi;
        }
        if (yScore < minSub) {
          minSub = Math.max(40, yScore);
        }
      });

      prevClose = close;
      const ageLabel = dy.start_age != null ? (dy.start_age + '—' + dy.end_age + '岁') : ('第' + (idx + 1) + '运');
      const sp = dy.stem_phase ? (dy.stem_phase.name + '(' + dy.stem_phase.start_age + '-' + dy.stem_phase.end_age + '岁)') : ('前五年' + (dy.heavenly_stem || '') + '运');
      const bp = dy.branch_phase ? (dy.branch_phase.name + '(' + dy.branch_phase.start_age + '-' + dy.branch_phase.end_age + '岁)') : ('后五年' + (dy.earthly_branch || '') + '运');

      return {
        index: idx,
        pillar: dy.pillar || '—',
        ageLabel: ageLabel,
        startYear: dy.start_year || '',
        shiShen: (dy.stem_shi_shen || '') + ' / ' + (dy.branch_shi_shen || ''),
        splitText: sp + ' → ' + bp,
        open: open,
        close: close,
        high: Math.min(98, Math.max(open, close, maxSub)),
        low: Math.max(38, Math.min(open, close, minSub)),
        peakText: peakYear ? (peakYear + ' ' + peakGz + '年') : peakGz,
        isCurrent: isCurrent,
        rising: close >= open
      };
    });
  }

  function drawKlineCanvas() {
    const canvas = $('baziKlineCanvas');
    if (!canvas || !klinePoints.length) return;
    const dpr = Math.min(window.devicePixelRatio || 1, 2);
    const rect = canvas.getBoundingClientRect();
    const cssW = Math.max(280, Math.floor(rect.width || 600));
    const cssH = 250;
    canvas.width = cssW * dpr;
    canvas.height = cssH * dpr;
    const ctx = canvas.getContext('2d');
    ctx.scale(dpr, dpr);
    ctx.clearRect(0, 0, cssW, cssH);

    const padL = 36, padR = 14, padT = 22, padB = 46;
    const plotW = cssW - padL - padR;
    const plotH = cssH - padT - padB;
    const minVal = 35, maxVal = 100;
    const yOf = function (v) { return padT + plotH * (1 - (v - minVal) / (maxVal - minVal)); };

    // Grid lines
    ctx.strokeStyle = '#e9e2d4';
    ctx.lineWidth = 1;
    ctx.font = '10px -apple-system,BlinkMacSystemFont,"PingFang SC",sans-serif';
    ctx.fillStyle = '#9b9283';
    ctx.textAlign = 'right';
    [40, 60, 80, 95].forEach(function (tick) {
      const y = Math.round(yOf(tick)) + 0.5;
      ctx.beginPath();
      ctx.moveTo(padL, y);
      ctx.lineTo(cssW - padR, y);
      ctx.stroke();
      ctx.fillText(String(tick), padL - 6, y + 3);
    });

    const n = klinePoints.length;
    const stepW = plotW / n;
    const barW = Math.max(12, Math.min(28, Math.floor(stepW * 0.46)));

    // Highlight selected column
    if (activeKlineIndex >= 0 && activeKlineIndex < n) {
      const hx = padL + activeKlineIndex * stepW;
      ctx.fillStyle = 'rgba(182, 146, 82, 0.11)';
      ctx.fillRect(hx + 2, padT, stepW - 4, plotH);
    }

    // Candlesticks
    const avgCoords = [];
    klinePoints.forEach(function (pt, i) {
      const cx = padL + i * stepW + stepW / 2;
      const yOpen = yOf(pt.open);
      const yClose = yOf(pt.close);
      const yHigh = yOf(pt.high);
      const yLow = yOf(pt.low);
      const color = pt.rising ? '#c84b31' : '#3a7d68';

      // Current luck marker
      if (pt.isCurrent) {
        ctx.fillStyle = '#9e7835';
        ctx.font = '700 9.5px -apple-system,BlinkMacSystemFont,"PingFang SC",sans-serif';
        ctx.textAlign = 'center';
        ctx.fillText('当前运', cx, padT - 6);
      }

      ctx.strokeStyle = color;
      ctx.lineWidth = 1.6;
      ctx.beginPath();
      ctx.moveTo(cx, yHigh);
      ctx.lineTo(cx, yLow);
      ctx.stroke();

      const top = Math.min(yOpen, yClose);
      const bh = Math.max(4, Math.abs(yClose - yOpen));
      ctx.fillStyle = color;
      ctx.fillRect(cx - barW / 2, top, barW, bh);

      avgCoords.push([cx, yOf((pt.open + pt.close) / 2)]);

      // X-axis labels
      ctx.fillStyle = i === activeKlineIndex ? '#181612' : '#5e564b';
      ctx.font = (i === activeKlineIndex ? '700 ' : '600 ') + '12px "Songti SC","Noto Serif CJK SC",serif';
      ctx.textAlign = 'center';
      ctx.fillText(pt.pillar, cx, cssH - 24);
      ctx.fillStyle = '#988f82';
      ctx.font = '9.5px -apple-system,BlinkMacSystemFont,"PingFang SC",sans-serif';
      ctx.fillText(pt.ageLabel.replace('岁', ''), cx, cssH - 9);
    });

    // Golden trend curve
    if (avgCoords.length > 1) {
      ctx.strokeStyle = '#b88f44';
      ctx.lineWidth = 2;
      ctx.beginPath();
      avgCoords.forEach(function (xy, idx) {
        if (idx === 0) ctx.moveTo(xy[0], xy[1]);
        else ctx.lineTo(xy[0], xy[1]);
      });
      ctx.stroke();
      avgCoords.forEach(function (xy, idx) {
        ctx.fillStyle = idx === activeKlineIndex ? '#181612' : '#fffdf8';
        ctx.strokeStyle = '#b88f44';
        ctx.lineWidth = 1.8;
        ctx.beginPath();
        ctx.arc(xy[0], xy[1], idx === activeKlineIndex ? 4.2 : 3, 0, Math.PI * 2);
        ctx.fill();
        ctx.stroke();
      });
    }
  }

  function updateKlineInspector(idx) {
    if (!klinePoints.length) return;
    activeKlineIndex = Math.max(0, Math.min(klinePoints.length - 1, idx));
    const pt = klinePoints[activeKlineIndex];
    const box = $('baziKlineInspector');
    if (box && pt) {
      box.innerHTML = [
        ['所选大运', pt.pillar + '（' + pt.ageLabel + (pt.startYear ? ' · ' + pt.startYear + '起' : '') + '）'],
        ['大运十神', pt.shiShen],
        ['盲派干支分运', pt.splitText],
        ['阶段势能 / 峰值年', pt.open + ' → ' + pt.close + ' 分（高点 ' + pt.peakText + '）']
      ].map(function (kv) {
        return '<div class="bazi-kline-stat"><small>' + escHtml(kv[0]) + '</small><b>' + escHtml(kv[1]) + '</b></div>';
      }).join('');
    }
    const stepsWrap = $('baziKlineSteps');
    if (stepsWrap) {
      stepsWrap.querySelectorAll('[data-kline-idx]').forEach(function (b) {
        b.classList.toggle('is-active', Number(b.dataset.klineIdx) === activeKlineIndex);
      });
    }
    drawKlineCanvas();
  }

  function renderKlineSection() {
    const sec = $('baziKlineSection');
    if (!sec) return;
    if (activeTopic !== 'kline') {
      sec.hidden = true;
      return;
    }
    sec.hidden = false;
    klinePoints = buildKlineSeries(currentChart);
    const curIdx = klinePoints.findIndex(function (p) { return p.isCurrent; });
    activeKlineIndex = curIdx >= 0 ? curIdx : 0;
    const stepsWrap = $('baziKlineSteps');
    if (stepsWrap) {
      stepsWrap.innerHTML = klinePoints.map(function (pt, idx) {
        return '<button type="button" class="bazi-kline-step' + (idx === activeKlineIndex ? ' is-active' : '') + '" data-kline-idx="' + idx + '">' + escHtml(pt.pillar) + ' · ' + escHtml(pt.ageLabel) + '</button>';
      }).join('');
    }
    requestAnimationFrame(function () { updateKlineInspector(activeKlineIndex); });
  }

  function populateSavedPartnerSelect() {
    const sel = $('hepanSavedSelect');
    if (!sel) return;
    let list = [];
    try {
      const parsed = JSON.parse(localStorage.getItem(SAVED_LIST_KEY) || '[]');
      if (Array.isArray(parsed)) list = parsed;
    } catch (_) {}
    sel.innerHTML = '<option value="">— 手动输入生辰，或从本地已保存命盘载入 —</option>' +
      list.slice(0, 30).map(function (item, idx) {
        const label = (item.name || '未命名') + '（' + (item.gender === 'female' ? '女' : '男') + ' · ' + (item.displayBirth || item.birthday || '四柱') + '）';
        return '<option value="' + idx + '">' + escHtml(label) + '</option>';
      }).join('');
  }

  function renderSynastryCard(syn) {
    const box = $('baziSynastrySummary');
    if (!box) return;
    if (!syn) { box.hidden = true; return; }
    box.hidden = false;
    box.innerHTML =
      '<div class="bazi-synastry-score-row">' +
        '<div><small style="display:block;font-size:11px;color:#c9bfa9">盲派双人合盘契合指数</small><strong>' + escHtml(syn.score) + ' 分</strong></div>' +
        '<span>' + escHtml(syn.levelLabel) + '</span>' +
      '</div>' +
      '<div style="font-size:12.5px;color:#e7dfd0;line-height:1.7">' +
        '<div>甲方：<b>' + escHtml(syn.personA.name) + '</b>（' + escHtml(syn.personA.fourPillars) + ' · 主功：' + escHtml(syn.personA.mainline) + '）</div>' +
        '<div>乙方：<b>' + escHtml(syn.personB.name) + '</b>（' + escHtml(syn.personB.fourPillars) + ' · 主功：' + escHtml(syn.personB.mainline) + '）</div>' +
        '<div style="margin-top:4px;color:#e7c580">日元配对：' + escHtml(syn.dmRelation) + '</div>' +
      '</div>' +
      '<div class="bazi-synastry-pillars">' +
        (syn.pillarComparisons || []).map(function (p) {
          return '<div class="bazi-synastry-slot"><small>' + escHtml(p.label) + '</small><b>' + escHtml(p.pillarA) + ' ↔ ' + escHtml(p.pillarB) + '</b> · ' + escHtml(p.relation) + '</div>';
        }).join('') +
      '</div>';
  }

  async function requestAiReport(topic, opts) {
    opts = opts || {};
    if (!currentChart?.bazi) {
      $('baziReportBody').innerHTML = '<p style="color:#8c8376">请先在首页完成排盘，系统将基于真实四柱与盲派做功主线为您生成深度解读。</p>';
      return;
    }

    const meta = TOPIC_META[topic] || TOPIC_META.ming_shu;
    $('baziReportKicker').textContent = meta.kicker;
    $('baziReportTitle').textContent = meta.title;

    const cacheKey = chartCachePrefix(currentChart, currentProfile) + topic + (opts.cacheSuffix || '');
    if (!opts.force && topic !== 'qa') {
      try {
        const cached = JSON.parse(sessionStorage.getItem(cacheKey) || 'null');
        if (cached && cached.text) {
          currentMarkdown = cached.text;
          $('baziReportStatus').textContent = cached.model && cached.model.includes('@cf/') ? '云端大模型已生成' : '盲派规则精算已就绪';
          $('baziReportBody').innerHTML = renderMarkdown(cached.text);
          if (topic === 'hepan' && cached.synastry) renderSynastryCard(cached.synastry);
          return;
        }
      } catch (_) {}
    }

    const seq = ++reqCounter;
    $('baziReportStatus').textContent = '正在结合原局主功深度推演…';
    $('baziReportBody').innerHTML = '<div class="bazi-ai-loading"><div class="spinner"></div><div>正在依据四柱干支、盲派第一主功与大运分运推演报告…</div></div>';

    try {
      const res = await postWithPasscode('./api/bazi/ai-report', {
        topic: topic,
        chart: compactChartForApi(currentChart),
        profile: currentProfile,
        partnerChart: opts.partnerChart ? compactChartForApi(opts.partnerChart) : null,
        partnerProfile: opts.partnerProfile || null,
        question: opts.question || ''
      });
      if (seq !== reqCounter) return;
      currentMarkdown = res.text || '';
      const isCloudModel = String(res.model || '').startsWith('@cf/');
      $('baziReportStatus').textContent = isCloudModel ? '云端 AI 实时推演完成' : '盲派确定性引擎深度推演';
      $('baziReportBody').innerHTML = renderMarkdown(currentMarkdown);
      if (topic === 'hepan' && res.synastry) {
        renderSynastryCard(res.synastry);
      }
      if (topic !== 'qa') {
        try {
          sessionStorage.setItem(cacheKey, JSON.stringify({
            text: currentMarkdown,
            model: res.model,
            synastry: res.synastry || null
          }));
        } catch (_) {}
      }
    } catch (err) {
      if (seq !== reqCounter) return;
      $('baziReportStatus').textContent = '推演提示';
      $('baziReportBody').innerHTML = '<p style="color:#b84a39">' + escHtml(err?.message || '生成失败，请点击右上角「重新生成」重试') + '</p>';
    }
  }

  async function runHepanSubmit() {
    if (!currentChart?.bazi) return;
    const sel = $('hepanSavedSelect');
    const savedIdx = sel && sel.value !== '' ? Number(sel.value) : -1;
    let partnerPayload = null;

    if (savedIdx >= 0) {
      try {
        const list = JSON.parse(localStorage.getItem(SAVED_LIST_KEY) || '[]');
        if (list[savedIdx]) partnerPayload = { ...list[savedIdx] };
      } catch (_) {}
    }

    if (!partnerPayload) {
      const name = ($('hepanName')?.value || '').trim() || '合盘伴侣';
      const gender = $('hepanGender')?.value || 'female';
      const bday = ($('hepanBirthday')?.value || '').trim();
      const btime = ($('hepanTime')?.value || '').trim() || '12:00';
      if (!/^\d{4}-\d{2}-\d{2}$/.test(bday)) {
        window.alert('请填写有效的公历出生日期（如 1993-06-15）');
        return;
      }
      partnerPayload = {
        name: name,
        gender: gender,
        input_mode: 'datetime',
        is_lunar: false,
        birthday: bday,
        birth_time: btime,
        use_true_solar_time: false
      };
    }

    const btn = $('hepanSubmitBtn');
    if (btn) { btn.disabled = true; btn.textContent = '合盘推演中…'; }
    try {
      const r = await fetch('./api/paipan', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(partnerPayload)
      });
      const pj = await r.json();
      if (!pj.ok || !pj.data) throw new Error(pj.message || '合盘对象排盘失败');
      lastPartnerChart = pj.data;
      lastPartnerProfile = { name: partnerPayload.name || '合盘伴侣', gender: partnerPayload.gender || 'female', birthday: partnerPayload.birthday || '' };
      const suffix = ':' + (lastPartnerProfile.name || '') + ':' + (pj.data.solar_date || '') + ':' + (pj.data.bazi?.day_pillar?.heavenly_stem || '') + (pj.data.bazi?.day_pillar?.earthly_branch || '');
      await requestAiReport('hepan', {
        partnerChart: lastPartnerChart,
        partnerProfile: lastPartnerProfile,
        cacheSuffix: suffix,
        force: true
      });
    } catch (e) {
      $('baziReportBody').innerHTML = '<p style="color:#b84a39">' + escHtml(e?.message || '合盘失败') + '</p>';
    } finally {
      if (btn) { btn.disabled = false; btn.textContent = '开始双人合盘推演'; }
    }
  }

  function exportReportWord() {
    if (!currentMarkdown) return;
    const title = ($('baziReportTitle')?.textContent || '盲派八字命书解读').trim();
    const name = (currentProfile?.name || '命主').trim();
    const htmlDoc = '<!DOCTYPE html><html><head><meta charset="utf-8"><title>' + escHtml(title) + '</title>' +
      '<style>body{font-family:"Songti SC","SimSun",serif;color:#1d1b18;line-height:1.8;max-width:760px;margin:32px auto;padding:0 24px}h1,h2{color:#181510;border-bottom:1px solid #e5dccb;padding-bottom:6px}h3{color:#7d5b22;margin-top:18px}blockquote{border-left:3px solid #c49e58;padding:8px 14px;background:#faf6ee}</style></head><body>' +
      '<h1>' + escHtml(name + ' · ' + title) + '</h1>' +
      renderMarkdown(currentMarkdown) +
      '</body></html>';
    const blob = new Blob(['\uFEFF' + htmlDoc], { type: 'application/msword;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = name + '-' + title.replace(/\s+/g, '') + '.doc';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 2500);
  }

  function selectTopic(topic) {
    activeTopic = topic;
    document.querySelectorAll('[data-ai-topic]').forEach(function (btn) {
      btn.classList.toggle('is-active', btn.dataset.aiTopic === topic);
    });
    renderKlineSection();
    const hepanSec = $('baziHepanSection');
    if (hepanSec) {
      hepanSec.hidden = topic !== 'hepan';
      if (topic === 'hepan') populateSavedPartnerSelect();
    }
    if (topic === 'hepan') {
      if (lastPartnerChart) {
        requestAiReport('hepan', { partnerChart: lastPartnerChart, partnerProfile: lastPartnerProfile });
      } else {
        $('baziReportKicker').textContent = TOPIC_META.hepan.kicker;
        $('baziReportTitle').textContent = TOPIC_META.hepan.title;
        $('baziReportStatus').textContent = '等待录入合盘对象';
        $('baziReportBody').innerHTML = '<p style="color:#6f675c">请在上方选择本地已保存的第二份命盘，或填写对方的公历出生日期与时间，点击<strong>「开始双人合盘推演」</strong>即可生成双人四柱对照与关系解读。</p>';
      }
      return;
    }
    requestAiReport(topic);
  }

  function bindEvents() {
    document.querySelectorAll('[data-ai-topic]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        selectTopic(btn.dataset.aiTopic);
      });
    });

    $('baziKlineSteps')?.addEventListener('click', function (e) {
      const b = e.target.closest('[data-kline-idx]');
      if (b) updateKlineInspector(Number(b.dataset.klineIdx));
    });

    const canvas = $('baziKlineCanvas');
    if (canvas) {
      const onPointer = function (ev) {
        if (!klinePoints.length) return;
        const rect = canvas.getBoundingClientRect();
        const x = (ev.touches ? ev.touches[0].clientX : ev.clientX) - rect.left;
        const padL = 36, padR = 14;
        const plotW = Math.max(1, rect.width - padL - padR);
        const idx = Math.floor(((x - padL) / plotW) * klinePoints.length);
        if (idx >= 0 && idx < klinePoints.length && idx !== activeKlineIndex) {
          updateKlineInspector(idx);
        }
      };
      canvas.addEventListener('click', onPointer);
      canvas.addEventListener('mousemove', onPointer);
    }

    window.addEventListener('resize', function () {
      if (activeTopic === 'kline' && !$('baziKlineSection')?.hidden) {
        drawKlineCanvas();
      }
    }, { passive: true });

    $('hepanSavedSelect')?.addEventListener('change', function (e) {
      const idx = e.target.value;
      if (idx === '') return;
      try {
        const list = JSON.parse(localStorage.getItem(SAVED_LIST_KEY) || '[]');
        const item = list[Number(idx)];
        if (item) {
          if ($('hepanName')) $('hepanName').value = item.name || '';
          if ($('hepanGender')) $('hepanGender').value = item.gender === 'female' ? 'female' : 'male';
          if ($('hepanBirthday') && item.birthday) $('hepanBirthday').value = item.birthday;
          if ($('hepanTime') && item.birth_time) $('hepanTime').value = item.birth_time;
        }
      } catch (_) {}
    });

    $('hepanSubmitBtn')?.addEventListener('click', runHepanSubmit);

    $('baziRegenBtn')?.addEventListener('click', function () {
      if (activeTopic === 'hepan') {
        if (lastPartnerChart) runHepanSubmit();
        return;
      }
      requestAiReport(activeTopic, { force: true });
    });

    $('baziCopyBtn')?.addEventListener('click', async function () {
      if (!currentMarkdown) return;
      try {
        await navigator.clipboard.writeText(currentMarkdown);
        $('baziCopyBtn').textContent = '已复制 ✓';
        setTimeout(function () { $('baziCopyBtn').textContent = '复制报告'; }, 1400);
      } catch (_) {}
    });

    $('baziExportWordBtn')?.addEventListener('click', exportReportWord);

    document.querySelectorAll('[data-qa-prompt]').forEach(function (chip) {
      chip.addEventListener('click', function () {
        const inp = $('baziQaInput');
        if (inp) {
          inp.value = chip.dataset.qaPrompt || '';
          $('baziQaSendBtn')?.click();
        }
      });
    });

    $('baziQaSendBtn')?.addEventListener('click', function () {
      const q = ($('baziQaInput')?.value || '').trim();
      if (!q) return;
      requestAiReport('qa', { question: q, force: true });
    });

    $('baziQaInput')?.addEventListener('keydown', function (e) {
      if (e.key === 'Enter') {
        e.preventDefault();
        $('baziQaSendBtn')?.click();
      }
    });
  }

  let initialized = false;
  let autoLoadedOnce = false;

  window.BAZI_DEEP_WORKBENCH = {
    init: function (chart, profile) {
      currentChart = chart || null;
      currentProfile = profile || {};
      if (!initialized) {
        bindEvents();
        initialized = true;
      }
      const partnerDefaultGender = currentProfile?.gender === 'female' ? 'male' : 'female';
      if ($('hepanGender')) $('hepanGender').value = partnerDefaultGender;
      if ($('deepView')?.classList.contains('active') && currentChart?.bazi && !autoLoadedOnce) {
        autoLoadedOnce = true;
        selectTopic(activeTopic);
      }
    },
    onActivateDeep: function () {
      if (!currentChart?.bazi) return;
      if (!autoLoadedOnce) {
        autoLoadedOnce = true;
        selectTopic(activeTopic);
      } else if (activeTopic === 'kline') {
        requestAnimationFrame(drawKlineCanvas);
      }
    }
  };
})();
