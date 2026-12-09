"""Generate an interactive stacked bar chart HTML page from 東亞移民.xlsx."""

import json
from pathlib import Path
import pandas as pd

INPUT_EXCEL = Path("東亞移民.xlsx")
OUTPUT_HTML = Path("east_asia_immigration.html")

COUNTRY_META = [
    {"key": "China", "label": "中國 (China)", "color": "#2563EB"},
    {"key": "Hong Kong", "label": "香港 (Hong Kong)", "color": "#0EA5E9"},
    {"key": "Japan", "label": "日本 (Japan)", "color": "#F59E0B"},
    {"key": "Korea (North & South)", "label": "韓國 (Korea: 北韓與南韓)", "color": "#10B981"},
    {"key": "Taiwan", "label": "台灣 (Taiwan)", "color": "#EF4444"},
]


def build_payload(excel_path: Path) -> dict:
    """Read 東亞移民.xlsx and prepare time periods, country counts, and totals."""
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
  <title>1820–2022 東亞各國移民至美國比例分布</title>
  <style>
    :root {
      --bg: #f8fafc;
      --card: #ffffff;
      --text: #0f172a;
      --muted: #475569;
      --border: #e2e8f0;
      --accent: #1d4ed8;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      padding: 28px 20px 40px;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft JhengHei", "PingFang TC", sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.5;
    }
    .container {
      max-width: 1240px;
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
      color: var(--text);
    }
    .subtitle {
      margin: 0;
      color: var(--muted);
      font-size: 0.95rem;
    }
    .controls {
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
      font-size: 0.875rem;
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
    .legend {
      display: flex;
      flex-wrap: wrap;
      gap: 14px 22px;
      margin: 10px 0 16px;
      padding: 10px 14px;
      background: #f1f5f9;
      border-radius: 10px;
    }
    .legend-item {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      font-size: 0.9rem;
      font-weight: 500;
      cursor: pointer;
      user-select: none;
    }
    .legend-item.dimmed { opacity: 0.4; }
    .swatch {
      width: 14px;
      height: 14px;
      border-radius: 4px;
      flex-shrink: 0;
    }
    .chart-wrap {
      position: relative;
      width: 100%;
      overflow-x: auto;
    }
    svg {
      display: block;
      width: 100%;
      min-width: 920px;
      height: auto;
    }
    .bar-rect {
      transition: opacity 0.15s ease;
      cursor: pointer;
    }
    .bar-rect:hover {
      stroke: #0f172a;
      stroke-width: 1.5;
    }
    .tooltip {
      position: fixed;
      pointer-events: none;
      z-index: 100;
      background: rgba(15, 23, 42, 0.95);
      color: #f8fafc;
      padding: 12px 14px;
      border-radius: 10px;
      font-size: 0.84rem;
      min-width: 240px;
      box-shadow: 0 10px 25px rgba(0, 0, 0, 0.25);
      opacity: 0;
      transition: opacity 0.1s ease;
    }
    .tooltip h4 {
      margin: 0 0 8px;
      font-size: 0.92rem;
      border-bottom: 1px solid rgba(255, 255, 255, 0.18);
      padding-bottom: 5px;
    }
    .tooltip-row {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 14px;
      margin: 3px 0;
    }
    .tooltip-name {
      display: inline-flex;
      align-items: center;
      gap: 6px;
    }
    .tooltip-dot {
      width: 9px;
      height: 9px;
      border-radius: 2px;
      display: inline-block;
    }
    .tooltip-footer {
      margin-top: 8px;
      padding-top: 6px;
      border-top: 1px solid rgba(255, 255, 255, 0.18);
      color: #cbd5e1;
      font-size: 0.8rem;
    }
    .footer-note {
      margin-top: 18px;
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
          <h1>1820–2022 東亞各國移民至美國人數比例（堆疊長條圖）</h1>
          <p class="subtitle">依最後居住國／地區統計（1906 年前為原籍國，1906 年起為最後居住國）；點選圖例可單獨顯示或隱藏特定國家。</p>
        </div>
        <div class="controls" id="modeControls">
          <button class="btn active" data-mode="ea_share">佔東亞移民總和比例 (100%)</button>
          <button class="btn" data-mode="all_share">佔全體美國移民比例 (%)</button>
          <button class="btn" data-mode="count">原始移民人數</button>
        </div>
      </div>

      <div class="legend" id="legend"></div>

      <div class="chart-wrap">
        <svg id="chart" viewBox="0 0 1160 540" aria-label="東亞各國移民美國堆疊長條圖"></svg>
      </div>

      <div class="footer-note">
        <span class="source-badge">資料來源：美國國土安全部移民統計年鑑 2022</span>
        <span>註：Table 2 原始「Korea」包含北韓與南韓；1820–2019 為十年區間，2020–2022 為單一財政年度。</span>
      </div>
    </div>
  </div>

  <div class="tooltip" id="tooltip"></div>

  <script>
    const DATA = __DATA_JSON__;
    let currentMode = "ea_share";
    const hiddenCountries = new Set();

    const svg = document.getElementById("chart");
    const legendEl = document.getElementById("legend");
    const tooltipEl = document.getElementById("tooltip");
    const controlsEl = document.getElementById("modeControls");

    function renderLegend() {
      legendEl.innerHTML = "";
      DATA.countries.forEach((c) => {
        const item = document.createElement("div");
        item.className = "legend-item" + (hiddenCountries.has(c.key) ? " dimmed" : "");
        item.innerHTML = `<span class="swatch" style="background:${c.color}"></span><span>${c.label}</span>`;
        item.addEventListener("click", () => {
          if (hiddenCountries.has(c.key)) {
            hiddenCountries.delete(c.key);
          } else if (hiddenCountries.size < DATA.countries.length - 1) {
            hiddenCountries.add(c.key);
          }
          renderLegend();
          renderChart();
        });
        legendEl.appendChild(item);
      });
    }

    function formatNumber(n) {
      return n.toLocaleString("en-US");
    }

    function formatPercent(v) {
      return v.toFixed(1) + "%";
    }

    function showTooltip(evt, periodIdx, activeKey) {
      const period = DATA.periods[periodIdx];
      const eaTotal = DATA.east_asia_total[periodIdx];
      const allTotal = DATA.all_total[periodIdx];

      let rowsHtml = "";
      DATA.countries.forEach((c) => {
        const count = DATA.series[c.key][periodIdx];
        const eaPct = eaTotal > 0 ? (count / eaTotal) * 100 : 0;
        const allPct = allTotal > 0 ? (count / allTotal) * 100 : 0;
        const boldStyle = c.key === activeKey ? "font-weight:700;color:#fff;" : "color:#e2e8f0;";
        rowsHtml += `
          <div class="tooltip-row" style="${boldStyle}">
            <span class="tooltip-name"><span class="tooltip-dot" style="background:${c.color}"></span>${c.key}</span>
            <span>${formatPercent(eaPct)}（佔全體 ${allPct.toFixed(2)}%｜${formatNumber(count)} 人）</span>
          </div>
        `;
      });

      const eaAllPct = allTotal > 0 ? (eaTotal / allTotal) * 100 : 0;
      tooltipEl.innerHTML = `
        <h4>時間區間：${period}</h4>
        ${rowsHtml}
        <div class="tooltip-footer">
          <div>東亞移民總和：<strong>${formatNumber(eaTotal)}</strong> 人（佔全體 ${eaAllPct.toFixed(2)}%）</div>
          <div>全體移民總和：<strong>${formatNumber(allTotal)}</strong> 人</div>
        </div>
      `;

      tooltipEl.style.opacity = "1";
      const pad = 16;
      const rect = tooltipEl.getBoundingClientRect();
      let left = evt.clientX + pad;
      let top = evt.clientY - rect.height / 2;
      if (left + rect.width > window.innerWidth - 10) {
        left = evt.clientX - rect.width - pad;
      }
      if (top < 10) top = 10;
      if (top + rect.height > window.innerHeight - 10) {
        top = window.innerHeight - rect.height - 10;
      }
      tooltipEl.style.left = left + "px";
      tooltipEl.style.top = top + "px";
    }

    function hideTooltip() {
      tooltipEl.style.opacity = "0";
    }

    function renderChart() {
      const W = 1160;
      const H = 540;
      const margin = { top: 24, right: 24, bottom: 105, left: 76 };
      const plotW = W - margin.left - margin.right;
      const plotH = H - margin.top - margin.bottom;

      const activeCountries = DATA.countries.filter((c) => !hiddenCountries.has(c.key));
      const nPeriods = DATA.periods.length;

      // Compute stacked values per period based on mode
      const periodStacks = DATA.periods.map((_, idx) => {
        const eaTotal = DATA.east_asia_total[idx];
        const allTotal = DATA.all_total[idx];
        const visibleSum = activeCountries.reduce((acc, c) => acc + DATA.series[c.key][idx], 0);

        return activeCountries.map((c) => {
          const count = DATA.series[c.key][idx];
          if (currentMode === "ea_share") {
            return visibleSum > 0 ? (count / visibleSum) * 100 : 0;
          }
          if (currentMode === "all_share") {
            return allTotal > 0 ? (count / allTotal) * 100 : 0;
          }
          return count;
        });
      });

      let yMax = 100;
      if (currentMode === "all_share") {
        const maxPct = Math.max(...periodStacks.map((arr) => arr.reduce((a, b) => a + b, 0)), 1);
        yMax = Math.ceil(maxPct / 2) * 2;
        if (yMax < 10) yMax = 10;
      } else if (currentMode === "count") {
        const maxCount = Math.max(...periodStacks.map((arr) => arr.reduce((a, b) => a + b, 0)), 1);
        const step = Math.pow(10, Math.floor(Math.log10(maxCount)));
        yMax = Math.ceil(maxCount / (step * 0.2)) * (step * 0.2);
      }

      const ns = "http://www.w3.org/2000/svg";
      svg.innerHTML = "";

      // Grid lines and Y-axis labels
      const ticks = 5;
      for (let i = 0; i <= ticks; i++) {
        const val = (yMax / ticks) * i;
        const y = margin.top + plotH - (val / yMax) * plotH;

        const line = document.createElementNS(ns, "line");
        line.setAttribute("x1", margin.left);
        line.setAttribute("x2", margin.left + plotW);
        line.setAttribute("y1", y);
        line.setAttribute("y2", y);
        line.setAttribute("stroke", i === 0 ? "#64748b" : "#e2e8f0");
        line.setAttribute("stroke-width", i === 0 ? "1.5" : "1");
        svg.appendChild(line);

        const label = document.createElementNS(ns, "text");
        label.setAttribute("x", margin.left - 10);
        label.setAttribute("y", y + 4);
        label.setAttribute("text-anchor", "end");
        label.setAttribute("font-size", "12");
        label.setAttribute("fill", "#475569");
        label.textContent = currentMode === "count" ? formatNumber(Math.round(val)) : val.toFixed(0) + "%";
        svg.appendChild(label);
      }

      // Y-axis title
      const yTitle = document.createElementNS(ns, "text");
      yTitle.setAttribute("transform", `translate(18, ${margin.top + plotH / 2}) rotate(-90)`);
      yTitle.setAttribute("text-anchor", "middle");
      yTitle.setAttribute("font-size", "13");
      yTitle.setAttribute("font-weight", "600");
      yTitle.setAttribute("fill", "#334155");
      yTitle.textContent =
        currentMode === "ea_share"
          ? "佔東亞移民比例 (%)"
          : currentMode === "all_share"
          ? "佔全體美國移民比例 (%)"
          : "移民人數 (人)";
      svg.appendChild(yTitle);

      // Bars
      const slotW = plotW / nPeriods;
      const barW = Math.max(18, slotW * 0.66);

      DATA.periods.forEach((period, pIdx) => {
        const x = margin.left + pIdx * slotW + (slotW - barW) / 2;
        let cumVal = 0;

        activeCountries.forEach((c, cIdx) => {
          const v = periodStacks[pIdx][cIdx];
          if (v <= 0) return;

          const yTop = margin.top + plotH - ((cumVal + v) / yMax) * plotH;
          const h = (v / yMax) * plotH;
          cumVal += v;

          const rect = document.createElementNS(ns, "rect");
          rect.setAttribute("x", x);
          rect.setAttribute("y", yTop);
          rect.setAttribute("width", barW);
          rect.setAttribute("height", Math.max(h, 0.8));
          rect.setAttribute("fill", c.color);
          rect.setAttribute("class", "bar-rect");

          rect.addEventListener("mousemove", (evt) => showTooltip(evt, pIdx, c.key));
          rect.addEventListener("mouseleave", hideTooltip);
          svg.appendChild(rect);

          // Show percentage label inside tall enough segments
          if (currentMode === "ea_share" && h >= 20) {
            const pctText = document.createElementNS(ns, "text");
            pctText.setAttribute("x", x + barW / 2);
            pctText.setAttribute("y", yTop + h / 2 + 4);
            pctText.setAttribute("text-anchor", "middle");
            pctText.setAttribute("font-size", "10.5");
            pctText.setAttribute("font-weight", "600");
            pctText.setAttribute("fill", "#ffffff");
            pctText.setAttribute("pointer-events", "none");
            pctText.textContent = v >= 10 ? v.toFixed(0) + "%" : v.toFixed(1) + "%";
            svg.appendChild(pctText);
          }
        });

        // X-axis label (rotated for readability)
        const xLabel = document.createElementNS(ns, "text");
        const lx = x + barW / 2;
        const ly = margin.top + plotH + 14;
        xLabel.setAttribute("transform", `translate(${lx}, ${ly}) rotate(-45)`);
        xLabel.setAttribute("text-anchor", "end");
        xLabel.setAttribute("font-size", "11.5");
        xLabel.setAttribute("fill", "#334155");
        xLabel.textContent = period;
        svg.appendChild(xLabel);
      });
    }

    controlsEl.addEventListener("click", (evt) => {
      const btn = evt.target.closest("button[data-mode]");
      if (!btn) return;
      currentMode = btn.dataset.mode;
      controlsEl.querySelectorAll(".btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      renderChart();
    });

    renderLegend();
    renderChart();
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
