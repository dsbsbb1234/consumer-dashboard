/* 消费与宏观数据看板 — 1:1 复刻核心前端逻辑（全量修复原版 11 项实测缺陷） */
(function () {
  "use strict";

  const CACHE_KEY = "consumer_macro_dashboard_cache_v2";
  const LOCAL_SETTINGS_KEY = "consumer_macro_dashboard_settings_v2";
  const SECTION_ORDER = ["macro", "market", "industry", "cost"];
  const SECTION_DESCRIPTIONS = {
    macro: "社零、物价、国债收益率、美联储政策利率、出口、地产销售、国际金价与人民币汇率的月度/日度跟踪。",
    market: "行业涨跌幅、消费估值、消费ETF资金与股息利差。",
    industry: "白酒、酒店、美护宠物潮玩、餐饮茶饮、量贩零食门店、快递、航空与宠物进出口。",
    cost: "原油、PET、大豆、白糖、生鲜乳、生猪、铜、铝的价格与敏感板块。"
  };
  const DEFAULT_SETTINGS = { alertPct: 5, dividendThreshold: 3.0 };
  const FOCUS_ITEMS = [
    { module: "treasury_yields", metric: "treasury_10y", tag: "利率锚", series: "treasury_10y_30d", key: "treasury_10y" },
    { module: "prices", metric: "ppi_cpi_spread", tag: "价格剪刀差", series: "prices_trend", key: "diff" },
    { module: "retail_sales", metric: "retail_total_yoy", tag: "社零需求", series: null, key: null },
    { module: "consumer_valuation", metric: "consumer_pb_percentile", tag: "估值水位", series: "consumer_pb_history", key: "pb" },
    { module: "dividend_spread", metric: "dividend_spread", tag: "股债性价比", series: "dividend_spread_history", key: "spread" },
    { module: "consumer_etf_flow", metric: "etf_total_shares_change", tag: "消费ETF资金", series: "consumer_etf_total_series", key: "total_shares" },
    { module: "baijiu_price", metric: "baijiu_feitian_price", tag: "白酒风向", series: null, key: null },
    { module: "cost_crude_oil", metric: "cost_crude_brent", tag: "成本端", series: "series_crude_brent", key: "BZUSD" }
  ];
  // 需要 BP 级 4 位小数精度的利率与汇率指标（修复 BUG-10）
  const FOUR_DEC_METRICS = new Set(["treasury_1y", "treasury_10y", "treasury_30y", "usdcny"]);

  const state = {
    rawData: null,
    viewData: null,
    settings: Object.assign({}, DEFAULT_SETTINGS),
    etag: null,
    charts: [],
    stale: false,
    cacheTime: "",
    isStaticMode: false,
    openBeforeRender: new Set()
  };

  function isKnownStaticHost() {
    const h = (location.hostname || "").toLowerCase();
    return location.protocol === "file:" ||
      h.endsWith(".github.io") ||
      h.endsWith(".pages.dev") ||
      h.endsWith(".edgeone.app") ||
      h.endsWith(".vercel.app") ||
      h.endsWith(".netlify.app");
  }

  function applyHostingModeUI() {
    const fetchBtn = $("#fetch-live-btn");
    if (fetchBtn) fetchBtn.classList.toggle("hidden", state.isStaticMode);
    const sub = $("#settings-section .panel-sub");
    if (sub && state.isStaticMode) {
      sub.textContent = "这里只调整页面判断规则，不改动原始数据。股息利差阈值保存在你的当前浏览器中，不会影响其他访客，保存后立即重算全页信号。";
    }
  }

  const $ = (sel, root) => (root || document).querySelector(sel);
  const $$ = (sel, root) => Array.from((root || document).querySelectorAll(sel));

  function esc(value) {
    return String(value == null ? "" : value)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
  }
  function isNum(v) { return typeof v === "number" && Number.isFinite(v); }

  function fmt(v, unit, metricId) {
    if (!isNum(v)) return "—";
    const u = String(unit || "");
    let digits = 2;
    if (metricId && FOUR_DEC_METRICS.has(metricId)) digits = 4;
    else if (u.indexOf("人民币/美元") >= 0) digits = 4;
    else if (u.indexOf("元/吨") >= 0) digits = 0;
    else if (Math.abs(v) >= 1000 && Math.abs(v) < 100000) digits = 1;
    else if (u.indexOf("%") >= 0 || u.indexOf("百分点") >= 0) digits = 2;
    return v.toLocaleString("zh-CN", { minimumFractionDigits: 0, maximumFractionDigits: digits });
  }

  function fmtSigned(v, digits) {
    if (!isNum(v)) return "—";
    const d = isNum(digits) ? digits : 2;
    return (v > 0 ? "+" : "") + v.toFixed(d);
  }

  function fmtTime(iso) {
    if (!iso) return "—";
    const d = new Date(iso);
    if (isNaN(d.getTime())) return String(iso);
    try {
      return new Intl.DateTimeFormat("zh-CN", {
        timeZone: "Asia/Shanghai", year: "numeric", month: "2-digit", day: "2-digit",
        hour: "2-digit", minute: "2-digit", hour12: false
      }).format(d).replace(/\//g, "-");
    } catch (e) { return String(iso).slice(0, 16).replace("T", " "); }
  }

  // 自动将来源中的 URL 渲染为可点击外链（修复 BUG-06）
  function renderSourceHtml(src) {
    if (!src) return "—";
    const text = String(src);
    const urlMatch = text.match(/(https?:\/\/[^\s；;]+)/);
    if (!urlMatch) return esc(text);
    const url = urlMatch[1];
    const cleanText = text.replace(url, "").replace(/[；;]\s*$/, "").trim();
    const linkLabel = url.toLowerCase().endsWith(".pdf") ? "查看公告 PDF ↗" : "查看原文 ↗";
    return (cleanText ? esc(cleanText) + " " : "")
      + '<a class="source-link" href="' + esc(url) + '" target="_blank" rel="noopener noreferrer">' + linkLabel + '</a>';
  }

  function normalizeFreq(freq) {
    const map = { monthly: "月度", weekly: "每周", daily: "每日", quarterly: "季度" };
    return map[String(freq || "").toLowerCase()] || freq || "";
  }

  function statusText(status) {
    return status === "ok" ? "数据完整" : status === "partial" ? "部分待更新" : "未获取";
  }
  function signalClass(sig) {
    return ["positive", "negative", "neutral", "none", "unknown"].indexOf(sig) >= 0 ? sig : "unknown";
  }
  function signalLabel(sig, label) {
    if (label) return label;
    return ({ positive: "利好", negative: "利空", neutral: "中性", none: "只展示", unknown: "待更新" })[sig] || "待更新";
  }
  function signalBadge(sig, label, strength) {
    const s = signalClass(sig);
    const st = (s === "positive" || s === "negative") ? (strength || 2) : "";
    return '<span class="signal signal-' + s + (st ? " strength-" + st : "") + '"><span class="dot" aria-hidden="true"></span>' + esc(signalLabel(s, label)) + "</span>";
  }
  function signalStrength(m) {
    const s = signalClass(m && m.signal);
    if (s !== "positive" && s !== "negative") return 2;
    if (m && isNum(m.change_pct) && Math.abs(m.change_pct) >= 2) return 3;
    return 2;
  }

  function metricMap(mod) {
    const out = {};
    (mod.metrics || []).forEach(m => { if (m && m.id) out[m.id] = m; });
    return out;
  }
  function moduleMap(data) {
    const out = {};
    (data.modules || []).forEach(m => { if (m && m.id) out[m.id] = m; });
    return out;
  }
  function seriesValues(mod, seriesId, key) {
    if (!mod || !seriesId || !key) return [];
    const s = (mod.series || []).find(x => x && x.id === seriesId);
    if (!s) return [];
    const out = [];
    (s.points || []).forEach(p => { if (p && p.values && isNum(p.values[key])) out.push(p.values[key]); });
    return out;
  }

  function sparklineSvg(values, sig) {
    if (!values || values.length < 2) return "";
    let arr = values.slice();
    if (arr.length > 48) {
      const step = (arr.length - 1) / 47;
      arr = Array.from({ length: 48 }, (_, i) => arr[Math.round(i * step)]);
    }
    const w = 94, h = 38, pad = 3;
    const min = Math.min.apply(null, arr), max = Math.max.apply(null, arr);
    const range = (max - min) || 1;
    const pts = arr.map((v, i) => [
      pad + i * (w - pad * 2) / (arr.length - 1),
      h - pad - ((v - min) / range) * (h - pad * 2)
    ]);
    const line = pts.map((p, i) => (i ? "L" : "M") + p[0].toFixed(1) + " " + p[1].toFixed(1)).join(" ");
    const area = line + " L " + (w - pad).toFixed(1) + " " + (h - pad) + " L " + pad + " " + (h - pad) + " Z";
    const color = sig === "positive" ? "#96433e" : sig === "negative" ? "#537665" : sig === "neutral" ? "#718e9e" : "#8c928b";
    const last = pts[pts.length - 1];
    return '<svg class="focus-spark" viewBox="0 0 ' + w + " " + h + '" preserveAspectRatio="none" aria-hidden="true">'
      + '<path d="' + area + '" fill="' + color + '" opacity=".10"/>'
      + '<path d="' + line + '" fill="none" stroke="' + color + '" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" vector-effect="non-scaling-stroke"/>'
      + '<circle cx="' + last[0].toFixed(1) + '" cy="' + last[1].toFixed(1) + '" r="2.2" fill="' + color + '"/></svg>';
  }

  function computeLatestDate(data) {
    if (data && data.meta && data.meta.latest_data_date) return data.meta.latest_data_date;
    let best = "";
    ((data && data.modules) || []).forEach(mod => {
      (mod.metrics || []).forEach(m => { if (m.data_date && String(m.data_date) > best) best = String(m.data_date); });
      if (mod.as_of && String(mod.as_of) > best) best = String(mod.as_of);
    });
    return best;
  }

  function applyViewRules(raw, settings) {
    const data = JSON.parse(JSON.stringify(raw));
    const threshold = Number(settings.dividendThreshold);
    if (isNum(threshold)) {
      (data.modules || []).forEach(mod => {
        if (mod.id !== "dividend_spread") return;
        let chosen = null;
        (mod.metrics || []).forEach(m => {
          const label = String(m.label || "") + " " + String(m.id || "");
          if (isNum(m.value) && (label.indexOf("利差") >= 0 || label.indexOf("spread") >= 0)) {
            m.label = String(m.label || "").replace(/（默认阈值[^）]*）/g, "").replace(/（阈值[^）]*）/g, "");
            const positive = m.value > threshold;
            m.signal = positive ? "positive" : "neutral";
            m.signal_label = positive ? "利好" : "中性";
            m.signal_rule = "利差高于 " + fmt(threshold, "百分点") + " 个百分点为利好，否则为中性（阈值可在页面调整）";
            m.signal_basis = "当前 " + fmt(m.value, m.unit) + " 个百分点，比较阈值 " + fmt(threshold, "百分点") + " 个百分点";
            if (!chosen || String(m.label || "").indexOf("股息利差") >= 0) chosen = m;
          }
        });
        if (chosen) {
          mod.signal = chosen.signal;
          mod.signal_label = chosen.signal_label;
          mod.signal_rule = chosen.signal_rule;
          mod.signal_basis = chosen.signal_basis;
        }
      });
    }
    return data;
  }

  function changeHtml(m, showPrefix) {
    if (!m || !m.has_previous || !isNum(m.value) || !isNum(m.previous_value)) return "";
    if (isNum(m.change) && Math.abs(m.change) < 1e-12) return "";
    let text = "", cls = "change-flat";
    if (isNum(m.change_pct)) {
      text = fmtSigned(m.change_pct, 2) + "%";
      cls = m.change_pct > 0 ? "change-up" : m.change_pct < 0 ? "change-down" : "change-flat";
    } else if (isNum(m.change)) {
      const dec = (m.id && FOUR_DEC_METRICS.has(m.id)) ? 4 : 2;
      const unitStr = m.unit === "%" ? "pp" : (m.unit || "");
      text = fmtSigned(m.change, dec) + unitStr;
      cls = m.change > 0 ? "change-up" : m.change < 0 ? "change-down" : "change-flat";
    } else return "";
    const arrow = (isNum(m.change) ? m.change : 0) > 0 ? "▲" : (isNum(m.change) ? m.change : 0) < 0 ? "▼" : "—";
    const title = "上期 " + fmt(m.previous_value, m.unit, m.id) + (m.unit || "") + "（" + (m.previous_data_date || "上期") + "）";
    return '<span class="change ' + cls + '" title="' + esc(title) + '">' + arrow + " " + (showPrefix ? "较上期 " : "") + esc(text) + "</span>";
  }

  function metricSignalForHome(mod, m) {
    if (m && m.signal && m.signal !== "none") return { sig: m.signal, label: m.signal_label };
    if (m && m.value == null) return { sig: "unknown", label: "待更新" };
    return { sig: "none", label: "只展示" };
  }

  function renderSignalSummary(data) {
    const box = $("#signal-summary");
    if (!box) return;
    const mods = (data && data.modules) || [];
    const cnt = { positive: 0, neutral: 0, negative: 0, none: 0, unknown: 0 };
    mods.forEach(m => { const k = signalClass(m && m.signal); cnt[k] = (cnt[k] || 0) + 1; });
    const total = mods.length || 1;
    const defs = [
      { key: "positive", cls: "pos", label: "利好", color: "var(--up)" },
      { key: "neutral", cls: "neu", label: "中性", color: "var(--neutral)" },
      { key: "negative", cls: "neg", label: "利空", color: "var(--down)" },
      { key: "none", cls: "non", label: "只展示", color: "#c1bdb2" },
      { key: "unknown", cls: "unk", label: "待更新", color: "#d8d4ca" }
    ];
    const segs = defs.filter(d => cnt[d.key] > 0)
      .map(d => '<span class="pulse-seg ' + d.cls + '" style="width:' + (cnt[d.key] / total * 100).toFixed(2) + '%"></span>').join("");
    const legend = defs.map(d => '<span class="pulse-item"><i style="background:' + d.color + '"></i>' + d.label + " <strong>" + cnt[d.key] + "</strong></span>").join("");
    box.innerHTML = '<div class="pulse-head"><span>模块信号分布</span><strong>' + mods.length + " 个模块</strong></div>"
      + '<div class="pulse-bar" role="img" aria-label="模块信号分布">' + segs + "</div>"
      + '<div class="pulse-legend">' + legend + "</div>";
  }

  function renderHeader(data) {
    $("#last-updated").textContent = data && data.generated_at ? fmtTime(data.generated_at) + "（北京时间）" : "—";
    $("#data-asof").textContent = computeLatestDate(data) || "—";
    const mods = (data && data.modules) || [];
    const ok = mods.filter(m => m.status === "ok").length;
    const partial = mods.filter(m => m.status === "partial").length;
    const missing = mods.filter(m => m.status === "unavailable" || !m.status).length;
    const liveNote = (data && data.meta && data.meta.live_sources_ok)
      ? (" · 已联通 " + data.meta.live_sources_ok + "/" + data.meta.live_sources_total + " 路数据源")
      : "";
    $("#coverage-line").textContent = mods.length
      ? ("模块覆盖：" + ok + " 个完整 · " + partial + " 个部分待更新 · " + missing + " 个未获取" + liveNote)
      : "模块覆盖：—";
    const countNote = $("#module-count-note");
    if (countNote) countNote.textContent = (mods.length ? mods.length + " 个模块 · " : "") + "点击名称展开明细";
    renderSignalSummary(data);
    $("#overview-stats").innerHTML = [
      '<span class="stat-pill">模块总数 <strong>' + mods.length + "</strong></span>",
      '<span class="stat-pill">数据完整 <strong>' + ok + "</strong></span>",
      '<span class="stat-pill">部分待更新 <strong>' + partial + "</strong></span>"
    ].join("");
    const banner = $("#cache-banner");
    if (state.stale) {
      banner.classList.remove("hidden");
      banner.innerHTML = "<span>本次数据读取失败，当前展示本地缓存（更新于 " + esc(fmtTime(state.cacheTime)) + '）。</span><button type="button" id="banner-retry">重试</button>';
      const b = $("#banner-retry");
      if (b) b.addEventListener("click", () => loadData().then(renderAll));
    } else {
      banner.classList.add("hidden");
      banner.innerHTML = "";
    }
  }

  function renderFocus(data) {
    const grid = $("#focus-grid");
    if (!grid) return;
    const mods = moduleMap(data);
    const cards = FOCUS_ITEMS.map(item => {
      const mod = mods[item.module];
      if (!mod) return "";
      const m = metricMap(mod)[item.metric];
      if (!m) return "";
      const sig = metricSignalForHome(mod, m);
      const st = signalStrength(m);
      const svg = item.series ? sparklineSvg(seriesValues(mod, item.series, item.key), sig.sig) : "";
      const change = changeHtml(m, false);
      return '<article class="focus-card sig-' + sig.sig + " strength-" + st + '" role="button" tabindex="0" data-jump="module-' + esc(mod.id) + '">'
        + '<div class="focus-top"><span class="focus-tag">' + esc(item.tag) + "</span>" + signalBadge(sig.sig, sig.label, st) + "</div>"
        + '<div class="focus-label">' + esc(m.label) + "</div>"
        + '<div class="focus-main"><div class="focus-value-wrap"><span class="focus-value">' + esc(fmt(m.value, m.unit, m.id)) + "</span>"
        + (m.unit ? '<span class="focus-unit">' + esc(m.unit) + "</span>" : "") + "</div>" + svg + "</div>"
        + '<div class="focus-foot"><span>' + esc(m.data_date || "日期待更新") + (change ? " · " + change : "") + "</span>"
        + (m.source ? '<span class="focus-src" title="' + esc(m.source) + '">' + esc(m.source) + "</span>" : "") + "</div>"
        + "</article>";
    }).join("");
    grid.innerHTML = cards || '<div class="empty-state">核心指标暂时无法读取。</div>';
  }

  function renderOverview(data) {
    const container = $("#overview-content");
    if (!data || !Array.isArray(data.modules) || !data.modules.length) {
      if ($("#focus-grid")) $("#focus-grid").innerHTML = '<div class="empty-state">暂无可用数据。</div>';
      container.innerHTML = '<div class="empty-state">暂无可用数据。请点击上方「采集最新数据」。</div>';
      return;
    }
    renderFocus(data);
    const bySection = {};
    data.modules.forEach(m => { (bySection[m.section] = bySection[m.section] || []).push(m); });
    container.innerHTML = SECTION_ORDER.map(sec => {
      const mods = bySection[sec] || [];
      if (!mods.length) return "";
      return '<div class="overview-block"><div class="block-head"><h3 class="overview-heading">' + esc(mods[0].section_name || sec) + '</h3><span class="block-note">' + mods.length + ' 个模块</span></div><div class="overview-grid">'
        + mods.map(mod => {
          const mm = metricMap(mod);
          const ids = (mod.home_metric_ids || []).slice(0, 2);
          let keyMetrics = ids.map(id => mm[id]).filter(Boolean);
          if (!keyMetrics.length) keyMetrics = (mod.metrics || []).slice(0, 2);
          if (mod.signal && mod.signal !== "none" && (!keyMetrics[0] || keyMetrics[0].signal !== mod.signal)) {
            const match = (mod.metrics || []).find(m => m.signal === mod.signal && isNum(m.value));
            if (match) keyMetrics = [match, keyMetrics.find(x => x.id !== match.id) || null].filter(Boolean);
          }
          const modSig = signalClass(mod.signal);
          const st = signalStrength(keyMetrics[0] || { signal: mod.signal });
          const parts = [];
          parts.push('<article class="module-card sig-' + modSig + " strength-" + st + '">');
          parts.push('<div class="card-top"><span class="card-section">' + esc(mod.section_name || sec) + '</span><span class="summary-meta">' + esc(normalizeFreq(mod.frequency)) + "</span></div>");
          parts.push('<div class="card-head"><button type="button" class="card-title" data-jump="module-' + esc(mod.id) + '">' + esc(mod.name) + "</button>" + signalBadge(mod.signal, mod.signal_label, st) + "</div>");
          if (keyMetrics.length) {
            const m0 = keyMetrics[0];
            const change0 = changeHtml(m0, true);
            parts.push('<div class="card-primary"><div class="key-main"><span class="key-val">' + esc(fmt(m0.value, m0.unit, m0.id)) + "</span>"
              + (m0.unit ? '<span class="key-unit">' + esc(m0.unit) + "</span>" : "") + "</div>"
              + '<div class="key-label">' + esc(m0.label) + "</div>"
              + '<div class="key-meta"><span>' + esc(m0.data_date || "日期待更新") + "</span>" + (change0 ? "<span>" + change0 + "</span>" : "") + "</div></div>");
            if (keyMetrics[1]) {
              const m1 = keyMetrics[1];
              const sig1 = metricSignalForHome(mod, m1);
              const showSig1 = !(sig1.sig === modSig && sig1.label === signalLabel(mod.signal, mod.signal_label));
              parts.push('<div class="card-secondary"><span class="card-sec-label" title="' + esc(m1.label + " · 数据日期 " + (m1.data_date || "—")) + '">' + esc(m1.label) + '</span><span class="card-sec-val">'
                + esc(fmt(m1.value, m1.unit, m1.id)) + (m1.unit ? "<small>" + esc(m1.unit) + "</small>" : "")
                + (showSig1 ? signalBadge(sig1.sig, sig1.label, signalStrength(m1)) : "") + "</span></div>");
            }
          } else {
            parts.push('<div class="empty-state" style="padding:9px 6px;text-align:left;font-size:12px">未获取 / 待更新</div>');
          }
          parts.push('<div class="card-foot"><span>' + esc(mod.as_of ? "数据期 " + mod.as_of : "数据期待更新") + "</span>"
            + (mod.source ? '<span title="' + esc(mod.source) + '">' + esc(mod.source) + "</span>" : "") + "</div>");
          parts.push("</article>");
          return parts.join("");
        }).join("") + "</div></div>";
    }).join("");
  }

  function metricRow(mod, m, hasSource) {
    const sig = signalClass(m.signal);
    const isFlag = m.id === "treasury_10y_new_low_flag" || String(m.label || "").indexOf("新低标记") >= 0;
    let valueHtml;
    if (isFlag) valueHtml = "<span>" + (m.value ? "是" : "否") + "</span>";
    else if (isNum(m.value)) valueHtml = "<span>" + esc(fmt(m.value, m.unit, m.id)) + "</span>";
    else valueHtml = '<span class="missing">' + (m.signal_label === "只展示" ? "待更新" : "未获取") + "</span>";

    const signalBasis = m.signal_basis ? '<span class="signal-basis">' + esc(m.signal_basis) + "</span>" : "";
    const note = m.note ? '<span class="metric-note">' + esc(m.note) + "</span>" : "";
    return '<tr class="metric-row sig-' + sig + '">'
      + '<td><div class="metric-label">' + esc(m.label) + (m.entity ? '<span class="entity">' + esc(m.entity) + "</span>" : "") + "</div>" + note + "</td>"
      + '<td class="num">' + valueHtml + "</td>"
      + "<td>" + esc(isFlag ? "—" : (m.unit || "—")) + "</td>"
      + "<td>" + esc(m.data_date || "—") + "</td>"
      + (hasSource ? "<td>" + renderSourceHtml(m.source) + "</td>" : "")
      + "<td>" + signalBadge(m.signal, m.signal_label, signalStrength(m)) + signalBasis + "</td>"
      + "<td>" + (m.has_previous ? (changeHtml(m, false) || '<span style="color:var(--muted)">持平</span>') : '<span style="color:var(--muted)">—</span>') + "</td>"
      + "</tr>";
  }

  function renderTrendTable(t) {
    if (!t || !Array.isArray(t.columns) || !Array.isArray(t.rows) || !t.rows.length || t.columns.length < 2) return "";
    const head = t.columns.map((c, i) => '<th scope="col"' + (i === 0 ? ' class="trend-brand-col"' : "") + ">" + esc(c || "") + "</th>").join("");
    const body = t.rows.map(r => {
      const cells = (r && Array.isArray(r.cells) ? r.cells : []).map(raw => {
        const cell = (raw && typeof raw === "object") ? raw : { text: raw, tone: "flat" };
        const tone = ["up", "down", "flat", "na"].indexOf(cell.tone) >= 0 ? cell.tone : "flat";
        return '<td class="trend-cell tone-' + tone + '">' + esc(cell.text == null || cell.text === "" ? "—" : cell.text) + "</td>";
      }).join("");
      return '<tr><th scope="row" class="trend-brand-col">' + esc((r && r.label) || "") + "</th>" + cells + "</tr>";
    }).join("");
    const out = ['<div class="trend-block">'];
    if (t.title) out.push('<h4 class="trend-title">' + esc(t.title) + "</h4>");
    if (t.description) out.push('<p class="trend-desc">' + esc(t.description) + "</p>");
    out.push('<div class="table-wrap trend-wrap"><table class="trend-table"><thead><tr>' + head + "</tr></thead><tbody>" + body + "</tbody></table></div>");
    const meta = [];
    if (t.data_date) meta.push("数据期 " + t.data_date);
    if (t.source) meta.push("来源：" + t.source);
    if (meta.length) out.push('<div class="trend-meta">' + esc(meta.join(" · ")) + "</div>");
    if (t.note) out.push('<p class="trend-note">' + esc(t.note) + "</p>");
    out.push("</div>");
    return out.join("");
  }

  function renderModule(mod) {
    const mm = metricMap(mod);
    const hasSource = (mod.metrics || []).some(m => m && m.source);
    const openAttr = state.openBeforeRender.has(mod.id) ? " open" : "";
    const parts = [];
    parts.push('<details class="module-detail sig-' + signalClass(mod.signal) + '" id="module-' + esc(mod.id) + '" data-module="' + esc(mod.id) + '"' + openAttr + ">");
    const preview = ((mod.home_metric_ids || []).map(id => mm[id]).filter(Boolean)[0]) || (mod.metrics || [])[0] || null;
    const previewHtml = preview && isNum(preview.value)
      ? '<span class="summary-kpi">' + esc(fmt(preview.value, preview.unit, preview.id)) + (preview.unit ? "<small>" + esc(preview.unit) + "</small>" : "") + "</span>"
      : "";
    const summarySt = signalStrength(preview || { signal: mod.signal });
    parts.push('<summary><span class="summary-left"><svg class="summary-chevron" viewBox="0 0 16 16" fill="none" aria-hidden="true"><path d="M6 3.5L10.5 8L6 12.5" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg><span class="summary-name">' + esc(mod.name) + '</span><span class="summary-meta">' + esc(normalizeFreq(mod.frequency)) + (mod.as_of ? " · 数据期 " + esc(mod.as_of) : " · 数据期待更新") + "</span></span>");
    parts.push('<span class="summary-right">' + signalBadge(mod.signal, mod.signal_label, summarySt) + previewHtml + '<span class="status-tag ' + esc(mod.status || "") + '">' + esc(statusText(mod.status)) + "</span>" + (mod.source ? '<span class="summary-meta">' + esc(mod.source) + "</span>" : "") + "</span></summary>");
    parts.push('<div class="module-body">');
    if (mod.summary) parts.push('<p class="module-summary">' + esc(mod.summary) + "</p>");
    if (mod.signal_rule || mod.signal_basis) {
      parts.push('<div class="rule-line"><strong>规则</strong><span class="rule-text">' + esc(mod.signal_rule || "—") + (mod.signal_basis ? "；当前依据：" + esc(mod.signal_basis) : "") + "</span></div>");
    }
    const seriesList = (mod.series || []).filter(s => s && s.points && s.points.length);
    if (seriesList.length) {
      const multi = seriesList.length > 1;
      const wideList = seriesList.map(s => ((s.keys || []).length >= 4) || (s.points || []).length > 160);
      const anyWide = wideList.some(Boolean);
      const chartBlocks = seriesList.map((s, si) => {
        const cid = "chart-" + mod.id + "-" + s.id;
        const wide = !multi || wideList[si] || anyWide;
        return '<div class="chart-block' + (wide ? " span-2" : "") + '"><h4 class="chart-title">' + esc(s.title || "") + "</h4>"
          + (s.description ? '<p class="chart-desc">' + esc(s.description) + "</p>" : "")
          + '<div class="chart" id="' + esc(cid) + '" data-module="' + esc(mod.id) + '" data-series="' + esc(s.id) + '"></div></div>';
      }).join("");
      parts.push('<div class="chart-section-head">走势图</div><div class="charts-grid' + (multi ? (seriesList.length === 3 ? " triple" : "") : " single") + '">' + chartBlocks + "</div>");
    }
    let rendered = 0;
    (mod.groups || []).forEach(g => {
      const rows = (g.metric_ids || []).map(id => mm[id]).filter(Boolean);
      if (!rows.length) return;
      rendered += rows.length;
      parts.push('<div class="group-block"><h4 class="group-title">' + esc(g.title || "指标明细") + "</h4>" + (g.description ? '<p class="group-desc">' + esc(g.description) + "</p>" : ""));
      parts.push('<div class="table-wrap"><table class="metric-table"><thead><tr><th>指标</th><th class="num">数值</th><th>单位</th><th>数据日期</th>' + (hasSource ? "<th>来源</th>" : "") + "<th>规则信号</th><th>较上期</th></tr></thead><tbody>");
      parts.push(rows.map(m => metricRow(mod, m, hasSource)).join(""));
      parts.push("</tbody></table></div></div>");
    });
    if (!rendered && mod.metrics && mod.metrics.length) {
      parts.push('<div class="group-block"><h4 class="group-title">指标明细</h4><div class="table-wrap"><table class="metric-table"><thead><tr><th>指标</th><th class="num">数值</th><th>单位</th><th>数据日期</th>' + (hasSource ? "<th>来源</th>" : "") + "<th>规则信号</th><th>较上期</th></tr></thead><tbody>" + mod.metrics.map(m => metricRow(mod, m, hasSource)).join("") + "</tbody></table></div></div>");
    }
    (mod.tables || []).forEach(t => {
      const html = renderTrendTable(t);
      if (html) parts.push(html);
    });
    const notes = (mod.notes || []).filter(Boolean);
    const gaps = (mod.errors || []).filter(Boolean);
    if (notes.length || gaps.length) {
      parts.push('<div class="notes">');
      if (notes.length) parts.push("<h4>口径说明</h4><ul>" + notes.map(x => "<li>" + esc(x) + "</li>").join("") + "</ul>");
      if (gaps.length) parts.push("<h4>缺口说明</h4><ul>" + gaps.map(x => "<li>" + esc(x) + "</li>").join("") + "</ul>");
      parts.push("</div>");
    }
    parts.push("</div></details>");
    return parts.join("");
  }

  // 统一同步全局与各板块展开/收起按钮文案（修复 BUG-03）
  function syncToggleButtons() {
    const allDetails = $$("details.module-detail");
    const allBtn = $("#toggle-all-btn");
    if (allBtn && allDetails.length) {
      const anyClosed = allDetails.some(d => !d.open);
      allBtn.textContent = anyClosed ? "全部展开" : "全部收起";
    }
    $$("[data-toggle-section]").forEach(btn => {
      const sec = btn.getAttribute("data-toggle-section");
      const list = $$("#section-" + sec + " details.module-detail");
      if (!list.length) return;
      const anyClosed = list.some(d => !d.open);
      btn.textContent = anyClosed ? "展开本组" : "收起本组";
    });
  }

  function renderSections(data) {
    const container = $("#sections-container");
    if (!data || !Array.isArray(data.modules) || !data.modules.length) {
      container.innerHTML = "";
      return;
    }
    const bySection = {};
    data.modules.forEach(m => { (bySection[m.section] = bySection[m.section] || []).push(m); });
    container.innerHTML = SECTION_ORDER.map(sec => {
      const mods = bySection[sec] || [];
      if (!mods.length) return "";
      const name = mods[0].section_name || sec;
      const idx = SECTION_ORDER.indexOf(sec) + 1;
      return '<section class="section-block" id="section-' + esc(sec) + '" aria-labelledby="section-title-' + esc(sec) + '">'
        + '<div class="section-head"><div><span class="section-kicker">第 ' + idx + ' 板块</span><h2 class="section-title" id="section-title-' + esc(sec) + '">' + esc(name) + '</h2><p class="section-desc">' + esc(SECTION_DESCRIPTIONS[sec] || "") + "</p></div>"
        + '<div class="section-tools"><span class="stat-pill">' + mods.length + ' 个模块</span><button class="btn btn-ghost" type="button" data-toggle-section="' + esc(sec) + '">展开本组</button></div></div>'
        + mods.map(renderModule).join("")
        + "</section>";
    }).join("");

    $$("details.module-detail").forEach(d => {
      d.addEventListener("toggle", () => {
        if (d.open) {
          initChartsFor(d);
          state.openBeforeRender.add(d.dataset.module);
        } else {
          state.openBeforeRender.delete(d.dataset.module);
        }
        syncToggleButtons();
      });
    });
    $$("details.module-detail[open]").forEach(d => initChartsFor(d));
    syncToggleButtons();
    setupScrollSpy();
  }

  function initChartsFor(details) {
    if (!window.echarts) return;
    $$(".chart[data-series]", details).forEach(el => {
      if (el.dataset.chartInit === "1") return;
      const modId = el.dataset.module, sid = el.dataset.series;
      const data = state.viewData || state.rawData;
      const mod = ((data && data.modules) || []).find(m => m.id === modId);
      const s = mod && (mod.series || []).find(x => x.id === sid);
      if (!s || !s.points || !s.points.length) return;
      try {
        const chart = echarts.init(el);
        const colors = ["#96433e", "#537665", "#718e9e", "#ad8a5f", "#8a6f8e", "#7f8c6a"];
        const keys = s.keys || [];
        const withAlpha = (hex, a) => {
          const n = parseInt(hex.slice(1), 16);
          return "rgba(" + ((n >> 16) & 255) + "," + ((n >> 8) & 255) + "," + (n & 255) + "," + a + ")";
        };

        let option;
        // 专项修复 BUG-04：消费 ETF 合计份额与日变化采用双 Y 轴（左轴总份额折线 + 右轴日变化红绿柱状图）
        if (sid === "consumer_etf_total_series") {
          const labels = s.points.map(p => p.label);
          const shares = s.points.map(p => (p.values && isNum(p.values.total_shares)) ? p.values.total_shares : null);
          const changes = s.points.map(p => {
            const v = (p.values && isNum(p.values.total_change)) ? p.values.total_change : null;
            return v == null ? null : { value: v, itemStyle: { color: v >= 0 ? "rgba(169,79,73,.75)" : "rgba(99,138,116,.75)" } };
          });
          option = {
            animation: false,
            tooltip: {
              trigger: "axis", confine: true, backgroundColor: "rgba(255,253,249,.98)", borderColor: "#d2cdc1", borderWidth: 1,
              textStyle: { fontSize: 12.5, color: "#1e2622" }, padding: [8, 10],
              axisPointer: { type: "shadow" }
            },
            legend: { show: true, top: 2, left: 2, itemWidth: 14, itemHeight: 8, itemGap: 16, textStyle: { fontSize: 12, color: "#49534d" } },
            grid: { left: 14, right: 16, top: 58, bottom: 14, containLabel: true },
            xAxis: {
              type: "category", data: labels,
              axisLabel: { hideOverlap: true, fontSize: 11.5, color: "#58625c", margin: 10 },
              axisLine: { lineStyle: { color: "#bdb8ab" } }, axisTick: { show: false }
            },
            yAxis: [
              {
                type: "value", name: "合计份额(亿份)", scale: true,
                nameGap: 12,
                nameTextStyle: { fontSize: 11, color: "#58625c" },
                axisLabel: { fontSize: 11.5, color: "#58625c" },
                splitLine: { lineStyle: { color: "#e9e5db", type: "dashed" } }, axisLine: { show: false }, axisTick: { show: false }
              },
              {
                type: "value", name: "日变化(亿份)", scale: true,
                nameGap: 12,
                nameTextStyle: { fontSize: 11, color: "#58625c" },
                axisLabel: { fontSize: 11.5, color: "#58625c" },
                splitLine: { show: false }, axisLine: { show: false }, axisTick: { show: false }
              }
            ],
            series: [
              {
                name: "合计份额日变化（右轴）", type: "bar", yAxisIndex: 1, barMaxWidth: 14,
                itemStyle: { color: "#a94f49", borderRadius: [3, 3, 0, 0] }, data: changes
              },
              {
                name: "合计期末份额（左轴）", type: "line", yAxisIndex: 0, smooth: 0.18,
                symbol: "circle", symbolSize: 6, showSymbol: false,
                lineStyle: { width: 2.4, color: "#4f6c77" },
                itemStyle: { color: "#4f6c77", borderColor: "#fffdf9", borderWidth: 1.5 },
                data: shares
              }
            ]
          };
        } else {
          const single = keys.length === 1;
          const allNumeric = [];
          s.points.forEach(p => keys.forEach(k => { if (p && p.values && isNum(p.values[k.key])) allNumeric.push(p.values[k.key]); }));
          const crossesZero = s.unit === "%" && allNumeric.some(v => v < 0) && allNumeric.some(v => v > 0);
          option = {
            animation: false,
            color: colors,
            tooltip: {
              trigger: "axis", confine: true, backgroundColor: "rgba(255,253,249,.98)", borderColor: "#d2cdc1", borderWidth: 1,
              textStyle: { fontSize: 12.5, color: "#1e2622" }, padding: [8, 10],
              axisPointer: { type: "line", lineStyle: { color: "#969288", width: 1, type: "dashed" } }
            },
            legend: { show: !single, top: 4, left: 2, type: "scroll", icon: "roundRect", itemWidth: 16, itemHeight: 8, itemGap: 16, textStyle: { fontSize: 12, color: "#49534d" } },
            grid: { left: 12, right: 34, top: keys.length > 1 ? 44 : 24, bottom: 14, containLabel: true },
            xAxis: {
              type: "category", boundaryGap: false, data: s.points.map(p => p.label),
              axisLabel: { hideOverlap: true, fontSize: 11.5, color: "#58625c", margin: 10 },
              axisLine: { lineStyle: { color: "#bdb8ab" } }, axisTick: { show: false }
            },
            yAxis: {
              type: "value", scale: true,
              axisLabel: { fontSize: 11.5, color: "#58625c" },
              splitLine: { lineStyle: { color: "#e9e5db", type: "dashed" } }, axisLine: { show: false }, axisTick: { show: false }
            },
            series: keys.map((k, idx) => {
              const color = colors[idx % colors.length];
              return {
                name: k.label || k.key, type: "line", smooth: 0.18,
                symbol: "circle", symbolSize: 6, showSymbol: false, connectNulls: false,
                emphasis: { focus: "series", lineStyle: { width: 3 } },
                lineStyle: { width: 2.3, color: color },
                itemStyle: { color: color, borderColor: "#fffdf9", borderWidth: 1.5 },
                areaStyle: single ? {
                  color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [
                    { offset: 0, color: withAlpha(color, 0.30) }, { offset: 1, color: withAlpha(color, 0.02) }
                  ])
                } : undefined,
                markLine: (crossesZero && idx === 0) ? {
                  silent: true, symbol: "none",
                  lineStyle: { color: "#a9a59a", type: "dashed", width: 1 },
                  label: { show: false }, data: [{ yAxis: 0 }]
                } : undefined,
                data: s.points.map(p => (p && p.values && isNum(p.values[k.key])) ? p.values[k.key] : null)
              };
            })
          };
        }

        chart.setOption(option);
        state.charts.push(chart);
        el.dataset.chartInit = "1";
        if (typeof ResizeObserver !== "undefined") {
          const ro = new ResizeObserver(() => { try { chart.resize(); } catch (e) {} });
          ro.observe(el);
        }
      } catch (e) { /* ignore single chart error */ }
    });
  }

  function destroyCharts() {
    state.charts.forEach(c => { try { c.dispose(); } catch (e) {} });
    state.charts = [];
  }

  function renderSettings() {
    $("#dividend-threshold").value = String(state.settings.dividendThreshold);
  }

  function renderAll() {
    const raw = state.rawData;
    state.viewData = raw ? applyViewRules(raw, state.settings) : null;
    renderHeader(state.viewData);
    renderOverview(state.viewData);
    destroyCharts();
    renderSections(state.viewData);
    renderSettings();
    syncToggleButtons();
  }

  // 左侧导航当前可见板块高亮（修复 BUG-11）
  let scrollSpyObs = null;
  function setupScrollSpy() {
    if (scrollSpyObs) scrollSpyObs.disconnect();
    const ids = ["overview", "section-macro", "section-market", "section-industry", "section-cost", "settings-section"];
    const links = new Map($$(".nav a").map(a => [a.getAttribute("href"), a]));
    if (typeof IntersectionObserver === "undefined") return;
    scrollSpyObs = new IntersectionObserver(entries => {
      entries.forEach(entry => {
        if (entry.isIntersecting) {
          const href = "#" + entry.target.id;
          links.forEach((el, k) => el.classList.toggle("active", k === href));
        }
      });
    }, { rootMargin: "-15% 0px -70% 0px", threshold: 0 });
    ids.forEach(id => {
      const el = document.getElementById(id);
      if (el) scrollSpyObs.observe(el);
    });
  }

  async function loadPreferences() {
    if (!state.isStaticMode) {
      try {
        const r = await fetch("/api/settings", { cache: "no-store" });
        if (r.ok && (r.headers.get("content-type") || "").indexOf("json") >= 0) {
          const d = await r.json();
          if (isNum(Number(d.dividendThreshold)) && Number(d.dividendThreshold) >= 0) {
            state.settings.dividendThreshold = Number(d.dividendThreshold);
            try { localStorage.setItem(LOCAL_SETTINGS_KEY, JSON.stringify(state.settings)); } catch (e) {}
            return;
          }
        } else {
          state.isStaticMode = true;
          applyHostingModeUI();
        }
      } catch (e) {
        state.isStaticMode = true;
        applyHostingModeUI();
      }
    }
    try {
      const local = JSON.parse(localStorage.getItem(LOCAL_SETTINGS_KEY) || "null");
      if (local && isNum(Number(local.dividendThreshold)) && Number(local.dividendThreshold) >= 0) {
        state.settings.dividendThreshold = Number(local.dividendThreshold);
      }
    } catch (e) {}
  }

  async function fetchSnapshotFrom(url, useEtag) {
    const headers = {};
    if (useEtag && state.etag) headers["If-None-Match"] = state.etag;
    const r = await fetch(url, { headers, cache: "no-store" });
    if (r.status === 304 && state.rawData) return { notModified: true };
    if (!r.ok) throw new Error("HTTP " + r.status);
    const ct = (r.headers.get("content-type") || "").toLowerCase();
    if (ct.indexOf("html") >= 0) throw new Error("Not JSON");
    const payload = await r.json();
    if (!payload || !Array.isArray(payload.modules)) throw new Error("未取得有效数据");
    return { notModified: false, payload, etag: r.headers.get("ETag") };
  }

  async function loadData(forceBust) {
    $("#reload-btn").disabled = true;
    try {
      let res = null;
      if (!state.isStaticMode) {
        try {
          res = await fetchSnapshotFrom("/api/dashboard/latest", !forceBust);
        } catch (apiErr) {
          // 自动降级到纯静态托管模式（GitHub Pages / Cloudflare Pages / EdgeOne Pages）
          state.isStaticMode = true;
          applyHostingModeUI();
        }
      }
      if (state.isStaticMode) {
        const ts = forceBust ? ("?t=" + Date.now()) : ("?t=" + Math.floor(Date.now() / 60000));
        try {
          res = await fetchSnapshotFrom("./data/dashboard_data.json" + ts, false);
        } catch (e1) {
          res = await fetchSnapshotFrom("../data/dashboard_data.json" + ts, false);
        }
      }
      if (res && res.notModified) {
        state.stale = false;
        return;
      }
      if (res && res.etag) state.etag = res.etag;
      state.rawData = res.payload;
      state.stale = false;
      state.cacheTime = res.payload.generated_at || "";
      try { localStorage.setItem(CACHE_KEY, JSON.stringify(res.payload)); } catch (e) {}
    } catch (err) {
      let cached = null;
      try { cached = JSON.parse(localStorage.getItem(CACHE_KEY) || "null"); } catch (e) {}
      if (cached && Array.isArray(cached.modules)) {
        state.rawData = cached;
        state.cacheTime = cached.generated_at || "";
        state.stale = true;
      } else {
        state.rawData = null;
        state.stale = false;
      }
    } finally {
      $("#reload-btn").disabled = false;
    }
  }

  // 修复 BUG-01 与 BUG-02：严格校验空值 + 真持久化后端 & 浏览器 + 始终实时重算界面
  async function onSaveSettings(explicitValue) {
    const msg = $("#settings-message");
    const rawStr = explicitValue !== undefined ? String(explicitValue) : String($("#dividend-threshold").value || "");
    if (rawStr.trim() === "") {
      msg.textContent = "请输入 0–10 之间的有效数字";
      msg.className = "message error";
      return;
    }
    const dividendThreshold = Number(rawStr);
    if (!isNum(dividendThreshold) || dividendThreshold < 0 || dividendThreshold > 10) {
      msg.textContent = "股息利差阈值需在 0–10 之间";
      msg.className = "message error";
      return;
    }
    const next = { alertPct: state.settings.alertPct, dividendThreshold: dividendThreshold };
    msg.textContent = "正在保存…";
    msg.className = "message";

    let serverSaved = false;
    if (!state.isStaticMode) {
      try {
        const r = await fetch("/api/settings", {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(next)
        });
        if (r.ok) serverSaved = true;
      } catch (e) {}
    }

    try { localStorage.setItem(LOCAL_SETTINGS_KEY, JSON.stringify(next)); } catch (e) {}
    state.settings = next;
    renderAll();

    if (serverSaved) {
      msg.textContent = "已保存到本地服务端并立即应用（阈值 " + dividendThreshold + " 个百分点）";
      msg.className = "message ok";
    } else {
      msg.textContent = "已保存到当前浏览器并立即应用（阈值 " + dividendThreshold + " 个百分点）";
      msg.className = "message ok";
    }
  }

  // 在线一键触发后端全量采集 + Excel 合并
  async function onFetchLive() {
    const btn = $("#fetch-live-btn");
    const statusBox = $("#refresh-status-line");
    btn.disabled = true;
    statusBox.className = "refresh-status";
    statusBox.classList.remove("hidden");
    statusBox.textContent = "正在采集 24 路免费数据源并合并 manual_data.xlsx…";
    try {
      const r = await fetch("/api/refresh", { method: "POST" });
      if (!r.ok && r.status !== 202) throw new Error("触发采集失败 (HTTP " + r.status + ")");
      // 轮询采集状态
      for (let i = 0; i < 60; i++) {
        await new Promise(res => setTimeout(res, 700));
        const sr = await fetch("/api/refresh/status", { cache: "no-store" });
        const st = await sr.json();
        if (!st.running) {
          if (st.lastError) throw new Error(st.lastError);
          state.etag = null;
          await loadData();
          renderAll();
          const sum = st.lastSummary || {};
          statusBox.className = "refresh-status ok";
          statusBox.textContent = "采集完成！成功 " + (sum.ok_sources || 0) + "/" + (sum.total_sources || 0) + " 路数据源（已合并手工底稿）";
          return;
        }
      }
      throw new Error("采集等待超时，请稍后点重新读取");
    } catch (err) {
      statusBox.className = "refresh-status error";
      statusBox.textContent = "采集失败：" + String(err.message || err);
    } finally {
      btn.disabled = false;
    }
  }

  function bindEvents() {
    $("#fetch-live-btn").addEventListener("click", onFetchLive);
    $("#reload-btn").addEventListener("click", async () => {
      await loadData(true);
      renderAll();
    });
    $("#toggle-all-btn").addEventListener("click", () => {
      const details = $$("details.module-detail");
      const anyClosed = details.some(d => !d.open);
      details.forEach(d => {
        d.open = anyClosed;
        if (anyClosed) { state.openBeforeRender.add(d.dataset.module); initChartsFor(d); }
        else state.openBeforeRender.delete(d.dataset.module);
      });
      syncToggleButtons();
    });
    document.addEventListener("keydown", ev => {
      if (ev.key !== "Enter" && ev.key !== " ") return;
      const card = ev.target.closest && ev.target.closest("[data-jump][role='button']");
      if (!card) return;
      ev.preventDefault();
      card.click();
    });
    document.addEventListener("click", ev => {
      const jump = ev.target.closest("[data-jump]");
      if (jump) {
        const id = jump.getAttribute("data-jump");
        const details = document.getElementById(id);
        if (details && details.tagName === "DETAILS") {
          details.open = true;
          state.openBeforeRender.add(details.dataset.module);
          initChartsFor(details);
          syncToggleButtons();
          details.scrollIntoView({ behavior: "smooth", block: "start" });
        }
        return;
      }
      const secBtn = ev.target.closest("[data-toggle-section]");
      if (secBtn) {
        const sec = secBtn.getAttribute("data-toggle-section");
        const list = $$("#section-" + sec + " details.module-detail");
        const anyClosed = list.some(d => !d.open);
        list.forEach(d => {
          d.open = anyClosed;
          if (anyClosed) { state.openBeforeRender.add(d.dataset.module); initChartsFor(d); }
          else state.openBeforeRender.delete(d.dataset.module);
        });
        syncToggleButtons();
        return;
      }
    });
    $("#save-settings-btn").addEventListener("click", () => onSaveSettings());
    $("#reset-settings-btn").addEventListener("click", () => onSaveSettings(DEFAULT_SETTINGS.dividendThreshold));
    $("#back-to-top").addEventListener("click", () => window.scrollTo({ top: 0, behavior: "smooth" }));
    window.addEventListener("scroll", () => {
      const btn = $("#back-to-top");
      if (btn) btn.classList.toggle("hidden", window.scrollY < 500);
    }, { passive: true });
    window.addEventListener("resize", () => { state.charts.forEach(c => { try { c.resize(); } catch (e) {} }); });
  }

  async function boot() {
    if (isKnownStaticHost()) {
      state.isStaticMode = true;
      applyHostingModeUI();
    }
    bindEvents();
    await Promise.all([loadData(false), loadPreferences()]);
    applyHostingModeUI();
    renderAll();
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", boot);
  else boot();
})();
