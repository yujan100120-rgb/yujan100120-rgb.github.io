"""Generate an interactive animated Sankey diagram HTML page from 東亞移民.xlsx."""

import json
from pathlib import Path
import pandas as pd

INPUT_EXCEL = Path("東亞移民.xlsx")
OUTPUT_HTML = Path("east_asia_sankey.html")

COUNTRY_META = [
    {"key": "China", "label": "中國 China", "color": "#2563EB"},
    {"key": "Hong Kong", "label": "香港 Hong Kong", "color": "#0EA5E9"},
    {"key": "Japan", "label": "日本 Japan", "color": "#F59E0B"},
    {"key": "Korea (North & South)", "label": "韓國 Korea (北韓與南韓)", "color": "#10B981"},
    {"key": "Taiwan", "label": "台灣 Taiwan", "color": "#EF4444"},
]


def build_payload(excel_path: Path) -> dict:
    """Read 東亞移民.xlsx and prepare data for the animated Sankey diagram."""
    df = pd.read_excel(excel_path, sheet_name="東亞移民", index_col=0)
    periods = [str(col) for col in df.columns]

    series = {}
    for meta in COUNTRY_META:
        key = meta["key"]
        series[key] = [int(v) for v in df.loc[key].tolist()]

    east_asia_total = [int(v) for v in df.loc["東亞移民總和"].tolist()]
    all_total = [int(v) for v in df.loc["全體移民總和"].tolist()]

    return {
        "periods": periods,
        "countries": COUNTRY_META,
        "series": series,
        "east_asia_total": east_asia_total,
        "all_total": all_total,
    }


HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>1820–2022 東亞各國移入美國流量變化（桑基圖）</title>
  <style>
    :root {
      --bg: #f8fafc;
      --card: #ffffff;
      --text: #0f172a;
      --muted: #475569;
      --border: #e2e8f0;
      --accent: #1d4ed8;
      --accent-soft: #eff6ff;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      padding: 24px 20px 36px;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft JhengHei", "PingFang TC", sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.5;
    }
    .container {
      max-width: 1220px;
      margin: 0 auto;
    }
    .card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 16px;
      padding: 24px 28px;
      box-shadow: 0 4px 20px rgba(15, 23, 42, 0.05);
    }
    .header {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: flex-start;
      gap: 16px;
      margin-bottom: 18px;
    }
    h1 {
      margin: 0 0 6px;
      font-size: 1.5rem;
      font-weight: 700;
    }
    .subtitle {
      margin: 0;
      color: var(--muted);
      font-size: 0.94rem;
    }
    .scale-controls {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
    }
    .btn {
      border: 1px solid var(--border);
      background: #fff;
      color: var(--muted);
      padding: 8px 14px;
      border-radius: 999px;
      font-size: 0.86rem;
      font-weight: 600;
      cursor: pointer;
      transition: all 0.15s ease;
    }
    .btn:hover {
      border-color: var(--accent);
      color: var(--accent);
    }
    .btn.active {
      background: var(--accent);
      border-color: var(--accent);
      color: #fff;
    }
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
      gap: 12px;
      margin-bottom: 16px;
    }
    .kpi {
      background: #f8fafc;
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 12px 16px;
    }
    .kpi-label {
      font-size: 0.8rem;
      color: var(--muted);
      margin-bottom: 4px;
    }
    .kpi-value {
      font-size: 1.32rem;
      font-weight: 700;
      color: var(--text);
      font-variant-numeric: tabular-nums;
    }
    .kpi-value.highlight {
      color: var(--accent);
    }
    .sankey-wrap {
      width: 100%;
      overflow-x: auto;
      border: 1px solid var(--border);
      border-radius: 12px;
      background: #ffffff;
      padding: 8px 0;
    }
    svg {
      display: block;
      width: 100%;
      min-width: 880px;
      height: auto;
    }
    .flow-path {
      transition: fill-opacity 0.15s ease;
      cursor: pointer;
    }
    .flow-path:hover {
      fill-opacity: 0.82 !important;
    }
    /* Timeline Controls */
    .timeline-box {
      margin-top: 18px;
      padding: 16px 18px;
      background: #f1f5f9;
      border-radius: 12px;
      border: 1px solid var(--border);
    }
    .timeline-top {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 14px;
      margin-bottom: 12px;
    }
    .play-btn {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      border: none;
      background: var(--accent);
      color: #fff;
      padding: 9px 18px;
      border-radius: 999px;
      font-size: 0.92rem;
      font-weight: 700;
      cursor: pointer;
      box-shadow: 0 2px 8px rgba(29, 78, 216, 0.25);
      transition: background 0.15s ease, transform 0.1s ease;
      min-width: 110px;
      justify-content: center;
    }
    .play-btn:hover {
      background: #1e40af;
    }
    .play-btn.paused {
      background: #0f172a;
    }
    .play-btn.paused:hover {
      background: #334155;
    }
    .step-btn {
      border: 1px solid #cbd5e1;
      background: #fff;
      color: var(--text);
      padding: 7px 12px;
      border-radius: 8px;
      font-size: 0.84rem;
      font-weight: 600;
      cursor: pointer;
    }
    .step-btn:hover {
      border-color: var(--accent);
      color: var(--accent);
    }
    .speed-group {
      margin-left: auto;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      font-size: 0.84rem;
      color: var(--muted);
    }
    .speed-btn {
      border: 1px solid #cbd5e1;
      background: #fff;
      color: var(--muted);
      padding: 5px 10px;
      border-radius: 6px;
      font-size: 0.8rem;
      font-weight: 600;
      cursor: pointer;
    }
    .speed-btn.active {
      background: var(--accent-soft);
      border-color: var(--accent);
      color: var(--accent);
    }
    .slider-wrap {
      position: relative;
      padding: 4px 0 2px;
    }
    input[type="range"] {
      width: 100%;
      accent-color: var(--accent);
      cursor: pointer;
      height: 6px;
    }
    .tick-labels {
      display: grid;
      grid-template-columns: repeat(23, 1fr);
      gap: 2px;
      margin-top: 6px;
    }
    .tick {
      font-size: 0.68rem;
      color: var(--muted);
      text-align: center;
      cursor: pointer;
      padding: 2px 1px;
      border-radius: 4px;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      user-select: none;
    }
    .tick:hover {
      background: #e2e8f0;
      color: var(--text);
    }
    .tick.active {
      background: var(--accent);
      color: #fff;
      font-weight: 700;
    }
    .tooltip {
      position: fixed;
      pointer-events: none;
      z-index: 100;
      background: rgba(15, 23, 42, 0.95);
      color: #f8fafc;
      padding: 11px 14px;
      border-radius: 10px;
      font-size: 0.85rem;
      min-width: 230px;
      box-shadow: 0 10px 25px rgba(0, 0, 0, 0.25);
      opacity: 0;
      transition: opacity 0.1s ease;
    }
    .footer-note {
      margin-top: 16px;
      padding-top: 14px;
      border-top: 1px solid var(--border);
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      gap: 10px;
      font-size: 0.875rem;
      color: var(--muted);
    }
    .source-badge {
      font-weight: 700;
      color: var(--text);
    }
  </style>
</head>
<body>
  <div class="container">
    <div class="card">
      <div class="header">
        <div>
          <h1>1820–2022 東亞各國移入美國流量變化（桑基圖）</h1>
          <p class="subtitle">左側為東亞各最後居住國／地區，右側為美國；可切換絕對人數比例尺或各期 100% 相對比例，並透過下方時間軸播放與暫停。</p>
        </div>
        <div class="scale-controls" id="scaleControls">
          <button class="btn active" data-scale="absolute">絕對流量比例尺（呈現總量消長）</button>
          <button class="btn" data-scale="normalized">相對比例尺（每期滿版 100%）</button>
        </div>
      </div>

      <div class="kpi-grid">
        <div class="kpi">
          <div class="kpi-label">當前時間區間 / 年份</div>
          <div class="kpi-value highlight" id="kpiPeriod">-</div>
        </div>
        <div class="kpi">
          <div class="kpi-label">東亞移民總和</div>
          <div class="kpi-value" id="kpiEaTotal">-</div>
        </div>
        <div class="kpi">
          <div class="kpi-label">全體美國移民總和</div>
          <div class="kpi-value" id="kpiAllTotal">-</div>
        </div>
        <div class="kpi">
          <div class="kpi-label">東亞佔全體美國移民比例</div>
          <div class="kpi-value" id="kpiEaShare">-</div>
        </div>
      </div>

      <div class="sankey-wrap">
        <svg id="sankey" viewBox="0 0 1140 540" aria-label="東亞各國移入美國桑基圖"></svg>
      </div>

      <div class="timeline-box">
        <div class="timeline-top">
          <button class="play-btn" id="playPauseBtn">⏸ 暫停</button>
          <button class="step-btn" id="prevBtn">◀ 上一段</button>
          <button class="step-btn" id="nextBtn">下一段 ▶</button>
          <button class="step-btn" id="resetBtn">↺ 回到 1820</button>
          <div class="speed-group">
            <span>播放速度：</span>
            <button class="speed-btn" data-speed="2000">慢</button>
            <button class="speed-btn active" data-speed="1200">中</button>
            <button class="speed-btn" data-speed="650">快</button>
          </div>
        </div>
        <div class="slider-wrap">
          <input type="range" id="timeSlider" min="0" max="22" step="1" value="0" aria-label="時間軸滑桿" />
          <div class="tick-labels" id="tickLabels"></div>
        </div>
      </div>

      <div class="footer-note">
        <span class="source-badge">資料來源：美國國土安全部移民統計年鑑 2022</span>
        <span>註：Table 2 依最後居住國統計（1906 年前為原籍國）；Korea 包含北韓與南韓。</span>
      </div>
    </div>
  </div>

  <div class="tooltip" id="tooltip"></div>

  <script>
    const DATA = __DATA_JSON__;
    const MAX_EA_TOTAL = Math.max(...DATA.east_asia_total);
    const N_PERIODS = DATA.periods.length;

    let currentIdx = 0;
    let isPlaying = true;
    let scaleMode = "absolute"; // "absolute" | "normalized"
    let stepDurationMs = 1200;
    let timerId = null;
    let animFrameId = null;

    // Animated numerical state for smooth ribbon interpolation
    let displayCounts = DATA.countries.map((c) => DATA.series[c.key][0]);
    let displayEaTotal = DATA.east_asia_total[0];
    let displayAllTotal = DATA.all_total[0];

    const svg = document.getElementById("sankey");
    const tooltipEl = document.getElementById("tooltip");
    const playPauseBtn = document.getElementById("playPauseBtn");
    const timeSlider = document.getElementById("timeSlider");
    const tickLabelsEl = document.getElementById("tickLabels");
    const kpiPeriod = document.getElementById("kpiPeriod");
    const kpiEaTotal = document.getElementById("kpiEaTotal");
    const kpiAllTotal = document.getElementById("kpiAllTotal");
    const kpiEaShare = document.getElementById("kpiEaShare");

    function formatNumber(n) {
      return Math.round(n).toLocaleString("en-US");
    }

    function shortTickLabel(period) {
      if (period.includes(" to ")) {
        return period.split(" to ")[0];
      }
      return period;
    }

    function buildTicks() {
      tickLabelsEl.innerHTML = "";
      DATA.periods.forEach((p, idx) => {
        const div = document.createElement("div");
        div.className = "tick" + (idx === currentIdx ? " active" : "");
        div.textContent = shortTickLabel(p);
        div.title = p;
        div.addEventListener("click", () => {
          jumpToPeriod(idx);
        });
        tickLabelsEl.appendChild(div);
      });
    }

    function updateTimelineUI() {
      timeSlider.value = currentIdx;
      const ticks = tickLabelsEl.querySelectorAll(".tick");
      ticks.forEach((t, idx) => {
        t.classList.toggle("active", idx === currentIdx);
      });
      if (isPlaying) {
        playPauseBtn.textContent = "⏸ 暫停";
        playPauseBtn.classList.remove("paused");
      } else {
        playPauseBtn.textContent = currentIdx >= N_PERIODS - 1 ? "▶ 重新播放" : "▶ 播放";
        playPauseBtn.classList.add("paused");
      }
    }

    function showTooltip(evt, cIdx) {
      const c = DATA.countries[cIdx];
      const count = DATA.series[c.key][currentIdx];
      const eaTotal = DATA.east_asia_total[currentIdx];
      const allTotal = DATA.all_total[currentIdx];
      const eaPct = eaTotal > 0 ? (count / eaTotal) * 100 : 0;
      const allPct = allTotal > 0 ? (count / allTotal) * 100 : 0;

      tooltipEl.innerHTML = `
        <div style="font-weight:700;font-size:0.95rem;margin-bottom:6px;display:flex;align-items:center;gap:8px;">
          <span style="width:10px;height:10px;border-radius:2px;background:${c.color};display:inline-block;"></span>
          <span>${c.label} → 美國</span>
        </div>
        <div>時間區間：<strong>${DATA.periods[currentIdx]}</strong></div>
        <div>移入人數：<strong>${formatNumber(count)}</strong> 人</div>
        <div>佔東亞移民比例：<strong>${eaPct.toFixed(1)}%</strong></div>
        <div>佔全體美國移民比例：<strong>${allPct.toFixed(2)}%</strong></div>
      `;
      tooltipEl.style.opacity = "1";

      const pad = 16;
      const rect = tooltipEl.getBoundingClientRect();
      let left = evt.clientX + pad;
      let top = evt.clientY - rect.height / 2;
      if (left + rect.width > window.innerWidth - 10) left = evt.clientX - rect.width - pad;
      if (top < 10) top = 10;
      if (top + rect.height > window.innerHeight - 10) top = window.innerHeight - rect.height - 10;
      tooltipEl.style.left = left + "px";
      tooltipEl.style.top = top + "px";
    }

    function hideTooltip() {
      tooltipEl.style.opacity = "0";
    }

    function renderSankey() {
      const W = 1140;
      const H = 540;
      const topPad = 32;
      const botPad = 24;
      const usableH = H - topPad - botPad;

      const leftNodeX = 250;
      const nodeW = 24;
      const rightNodeX = 830;
      const minSlotH = 38;
      const slotGap = 14;

      // Update KPI cards
      const eaTotalActual = DATA.east_asia_total[currentIdx];
      const allTotalActual = DATA.all_total[currentIdx];
      const eaSharePct = allTotalActual > 0 ? (eaTotalActual / allTotalActual) * 100 : 0;

      kpiPeriod.textContent = DATA.periods[currentIdx];
      kpiEaTotal.textContent = formatNumber(displayEaTotal) + " 人";
      kpiAllTotal.textContent = formatNumber(displayAllTotal) + " 人";
      kpiEaShare.textContent = eaSharePct.toFixed(2) + "%";

      // Reserve space for minimum label slots so left nodes never overflow usableH
      const maxFlowH = usableH - (DATA.countries.length - 1) * (minSlotH + slotGap);
      const denom = scaleMode === "absolute" ? MAX_EA_TOTAL : Math.max(displayEaTotal, 1);

      const flowHeights = displayCounts.map((val) => {
        if (val <= 0.05) return 0;
        const raw = (val / denom) * maxFlowH;
        return Math.max(raw, 2.5);
      });

      // Left node heights ensure labels never collide even when flow is 0
      const leftHeights = flowHeights.map((fh) => Math.max(fh, minSlotH));
      const totalLeftStackH =
        leftHeights.reduce((a, b) => a + b, 0) + slotGap * (DATA.countries.length - 1);

      // Fit cleanly inside usableH if absolute overflows slightly due to minSlotH
      const leftStartY = topPad + (usableH - totalLeftStackH) / 2;
      const leftRects = [];
      let curY = leftStartY;
      for (let i = 0; i < DATA.countries.length; i++) {
        const nh = leftHeights[i];
        const fh = Math.min(flowHeights[i], nh);
        leftRects.push({
          y: curY,
          h: nh,
          flowTop: curY + (nh - fh) / 2,
          flowBot: curY + (nh + fh) / 2,
          fh: fh,
        });
        curY += nh + slotGap;
      }

      // Target node on the right: stack active flows seamlessly
      const totalFlowH = flowHeights.reduce((a, b) => a + b, 0);
      const targetH = Math.max(totalFlowH, 56);
      const targetTopY = topPad + (usableH - targetH) / 2;
      let targetCurY = targetTopY + (targetH - totalFlowH) / 2;

      const targetSegments = flowHeights.map((fh) => {
        const seg = { top: targetCurY, bot: targetCurY + fh };
        targetCurY += fh;
        return seg;
      });

      const ns = "http://www.w3.org/2000/svg";
      svg.innerHTML = "";

      // Subtle column header guides
      const leftTitle = document.createElementNS(ns, "text");
      leftTitle.setAttribute("x", leftNodeX + nodeW);
      leftTitle.setAttribute("y", 18);
      leftTitle.setAttribute("text-anchor", "end");
      leftTitle.setAttribute("font-size", "12.5");
      leftTitle.setAttribute("font-weight", "700");
      leftTitle.setAttribute("fill", "#64748b");
      leftTitle.textContent = "東亞最後居住國 / 地區";
      svg.appendChild(leftTitle);

      const rightTitle = document.createElementNS(ns, "text");
      rightTitle.setAttribute("x", rightNodeX);
      rightTitle.setAttribute("y", 18);
      rightTitle.setAttribute("text-anchor", "start");
      rightTitle.setAttribute("font-size", "12.5");
      rightTitle.setAttribute("font-weight", "700");
      rightTitle.setAttribute("fill", "#64748b");
      rightTitle.textContent = "目的地：美國 (United States)";
      svg.appendChild(rightTitle);

      // Draw Sankey ribbons first (behind node rectangles)
      const x0 = leftNodeX + nodeW;
      const x1 = rightNodeX;
      const cx = (x0 + x1) / 2;

      DATA.countries.forEach((c, i) => {
        const lr = leftRects[i];
        const tr = targetSegments[i];
        if (lr.fh <= 0) return;

        const d = [
          `M ${x0} ${lr.flowTop}`,
          `C ${cx} ${lr.flowTop}, ${cx} ${tr.top}, ${x1} ${tr.top}`,
          `L ${x1} ${tr.bot}`,
          `C ${cx} ${tr.bot}, ${cx} ${lr.flowBot}, ${x0} ${lr.flowBot}`,
          "Z",
        ].join(" ");

        const path = document.createElementNS(ns, "path");
        path.setAttribute("d", d);
        path.setAttribute("fill", c.color);
        path.setAttribute("fill-opacity", "0.52");
        path.setAttribute("class", "flow-path");
        path.addEventListener("mousemove", (evt) => showTooltip(evt, i));
        path.addEventListener("mouseleave", hideTooltip);
        svg.appendChild(path);
      });

      // Draw left country nodes & labels
      DATA.countries.forEach((c, i) => {
        const lr = leftRects[i];
        const count = displayCounts[i];
        const pct = displayEaTotal > 0 ? (count / displayEaTotal) * 100 : 0;

        const rect = document.createElementNS(ns, "rect");
        rect.setAttribute("x", leftNodeX);
        rect.setAttribute("y", lr.y);
        rect.setAttribute("width", nodeW);
        rect.setAttribute("height", lr.h);
        rect.setAttribute("rx", 4);
        rect.setAttribute("fill", c.color);
        rect.setAttribute("opacity", count > 0.5 ? "1" : "0.35");
        rect.style.cursor = "pointer";
        rect.addEventListener("mousemove", (evt) => showTooltip(evt, i));
        rect.addEventListener("mouseleave", hideTooltip);
        svg.appendChild(rect);

        const midY = lr.y + lr.h / 2;
        const nameTxt = document.createElementNS(ns, "text");
        nameTxt.setAttribute("x", leftNodeX - 12);
        nameTxt.setAttribute("y", midY - 3);
        nameTxt.setAttribute("text-anchor", "end");
        nameTxt.setAttribute("font-size", "13.5");
        nameTxt.setAttribute("font-weight", "700");
        nameTxt.setAttribute("fill", count > 0.5 ? "#0f172a" : "#94a3b8");
        nameTxt.textContent = c.label;
        svg.appendChild(nameTxt);

        const statTxt = document.createElementNS(ns, "text");
        statTxt.setAttribute("x", leftNodeX - 12);
        statTxt.setAttribute("y", midY + 14);
        statTxt.setAttribute("text-anchor", "end");
        statTxt.setAttribute("font-size", "11.5");
        statTxt.setAttribute("fill", count > 0.5 ? "#475569" : "#94a3b8");
        statTxt.textContent = `${formatNumber(count)} 人 (${pct.toFixed(1)}%)`;
        svg.appendChild(statTxt);
      });

      // Draw right target node (United States)
      const usRect = document.createElementNS(ns, "rect");
      usRect.setAttribute("x", rightNodeX);
      usRect.setAttribute("y", targetTopY);
      usRect.setAttribute("width", nodeW);
      usRect.setAttribute("height", targetH);
      usRect.setAttribute("rx", 5);
      usRect.setAttribute("fill", "#0f172a");
      svg.appendChild(usRect);

      const usMidY = targetTopY + targetH / 2;
      const usLabel = document.createElementNS(ns, "text");
      usLabel.setAttribute("x", rightNodeX + nodeW + 14);
      usLabel.setAttribute("y", usMidY - 14);
      usLabel.setAttribute("font-size", "15");
      usLabel.setAttribute("font-weight", "700");
      usLabel.setAttribute("fill", "#0f172a");
      usLabel.textContent = "美國 (United States)";
      svg.appendChild(usLabel);

      const usEaStat = document.createElementNS(ns, "text");
      usEaStat.setAttribute("x", rightNodeX + nodeW + 14);
      usEaStat.setAttribute("y", usMidY + 6);
      usEaStat.setAttribute("font-size", "12.5");
      usEaStat.setAttribute("font-weight", "600");
      usEaStat.setAttribute("fill", "#1d4ed8");
      usEaStat.textContent = `東亞移入：${formatNumber(displayEaTotal)} 人`;
      svg.appendChild(usEaStat);

      const usAllStat = document.createElementNS(ns, "text");
      usAllStat.setAttribute("x", rightNodeX + nodeW + 14);
      usAllStat.setAttribute("y", usMidY + 24);
      usAllStat.setAttribute("font-size", "12");
      usAllStat.setAttribute("fill", "#475569");
      usAllStat.textContent = `全體移民：${formatNumber(displayAllTotal)} 人`;
      svg.appendChild(usAllStat);
    }

    function animateToPeriod(targetIdx) {
      if (animFrameId) cancelAnimationFrame(animFrameId);
      currentIdx = targetIdx;
      updateTimelineUI();

      const startCounts = [...displayCounts];
      const startEa = displayEaTotal;
      const startAll = displayAllTotal;

      const endCounts = DATA.countries.map((c) => DATA.series[c.key][targetIdx]);
      const endEa = DATA.east_asia_total[targetIdx];
      const endAll = DATA.all_total[targetIdx];

      const duration = Math.min(480, stepDurationMs * 0.65);
      const startTime = performance.now();

      function step(now) {
        const t = Math.min(1, (now - startTime) / duration);
        // Smooth cubic ease-in-out
        const ease = t < 0.5 ? 4 * t * t * t : 1 - Math.pow(-2 * t + 2, 3) / 2;

        displayCounts = startCounts.map((s, i) => s + (endCounts[i] - s) * ease);
        displayEaTotal = startEa + (endEa - startEa) * ease;
        displayAllTotal = startAll + (endAll - startAll) * ease;

        renderSankey();

        if (t < 1) {
          animFrameId = requestAnimationFrame(step);
        } else {
          displayCounts = endCounts;
          displayEaTotal = endEa;
          displayAllTotal = endAll;
          renderSankey();
        }
      }

      animFrameId = requestAnimationFrame(step);
    }

    function scheduleNextTick() {
      if (timerId) clearTimeout(timerId);
      if (!isPlaying) return;
      timerId = setTimeout(() => {
        if (!isPlaying) return;
        if (currentIdx < N_PERIODS - 1) {
          animateToPeriod(currentIdx + 1);
          scheduleNextTick();
        } else {
          isPlaying = false;
          updateTimelineUI();
        }
      }, stepDurationMs);
    }

    function jumpToPeriod(idx) {
      animateToPeriod(idx);
      if (isPlaying) {
        scheduleNextTick();
      }
    }

    playPauseBtn.addEventListener("click", () => {
      if (isPlaying) {
        isPlaying = false;
        if (timerId) clearTimeout(timerId);
        updateTimelineUI();
      } else {
        if (currentIdx >= N_PERIODS - 1) {
          animateToPeriod(0);
        }
        isPlaying = true;
        updateTimelineUI();
        scheduleNextTick();
      }
    });

    document.getElementById("prevBtn").addEventListener("click", () => {
      isPlaying = false;
      if (timerId) clearTimeout(timerId);
      jumpToPeriod(Math.max(0, currentIdx - 1));
    });

    document.getElementById("nextBtn").addEventListener("click", () => {
      isPlaying = false;
      if (timerId) clearTimeout(timerId);
      jumpToPeriod(Math.min(N_PERIODS - 1, currentIdx + 1));
    });

    document.getElementById("resetBtn").addEventListener("click", () => {
      isPlaying = false;
      if (timerId) clearTimeout(timerId);
      jumpToPeriod(0);
    });

    timeSlider.addEventListener("input", (evt) => {
      isPlaying = false;
      if (timerId) clearTimeout(timerId);
      jumpToPeriod(parseInt(evt.target.value, 10));
    });

    document.getElementById("scaleControls").addEventListener("click", (evt) => {
      const btn = evt.target.closest("button[data-scale]");
      if (!btn) return;
      scaleMode = btn.dataset.scale;
      document.querySelectorAll("#scaleControls .btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      renderSankey();
    });

    document.querySelectorAll(".speed-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        stepDurationMs = parseInt(btn.dataset.speed, 10);
        document.querySelectorAll(".speed-btn").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        if (isPlaying) scheduleNextTick();
      });
    });

    buildTicks();
    updateTimelineUI();
    renderSankey();
    scheduleNextTick();
  </script>
</body>
</html>
"""


def main() -> None:
    payload = build_payload(INPUT_EXCEL)
    html_text = HTML_TEMPLATE.replace("__DATA_JSON__", json.dumps(payload, ensure_ascii=False))
    OUTPUT_HTML.write_text(html_text, encoding="utf-8")
    print(f"Generated {OUTPUT_HTML} successfully.")


if __name__ == "__main__":
    main()
