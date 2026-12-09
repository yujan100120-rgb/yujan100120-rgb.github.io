"""Generate an interactive 3D Map Sankey HTML page from 東亞移民.xlsx."""

import json
from pathlib import Path
import pandas as pd

INPUT_EXCEL = Path("東亞移民.xlsx")
OUTPUT_HTML = Path("east_asia_3d_map.html")

COUNTRY_META = [
    {
        "key": "China",
        "label": "中國 China",
        "short": "中國",
        "color": "#3B82F6",
        "iso": ["156"],
        "lat": 35.0,
        "lon": 112.0,
    },
    {
        "key": "Hong Kong",
        "label": "香港 Hong Kong",
        "short": "香港",
        "color": "#06B6D4",
        "iso": [],
        "lat": 22.32,
        "lon": 114.17,
    },
    {
        "key": "Japan",
        "label": "日本 Japan",
        "short": "日本",
        "color": "#F59E0B",
        "iso": ["392"],
        "lat": 36.2,
        "lon": 138.25,
    },
    {
        "key": "Korea (North & South)",
        "label": "韓國 Korea (北韓與南韓)",
        "short": "韓國",
        "color": "#10B981",
        "iso": ["410", "408"],
        "lat": 37.57,
        "lon": 127.0,
    },
    {
        "key": "Taiwan",
        "label": "台灣 Taiwan",
        "short": "台灣",
        "color": "#EF4444",
        "iso": ["158"],
        "lat": 23.7,
        "lon": 120.96,
    },
]

USA_TARGET = {
    "label": "美國 United States",
    "iso": ["840"],
    "lat": 39.83,
    "lon": -98.58,
}


def build_payload(excel_path: Path) -> dict:
    """Read 東亞移民.xlsx and prepare data for the 3D Map Sankey visualization."""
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
        "target": USA_TARGET,
        "series": series,
        "east_asia_total": east_asia_total,
        "all_total": all_total,
    }


HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>1820–2022 東亞各國移入美國 3D 地圖桑基圖</title>
  <style>
    :root {
      --bg: #070d19;
      --panel: #0f172a;
      --panel-2: #1e293b;
      --text: #f8fafc;
      --muted: #94a3b8;
      --border: #334155;
      --accent: #38bdf8;
      --accent-2: #2563eb;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      padding: 20px 18px 32px;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft JhengHei", "PingFang TC", sans-serif;
      background: radial-gradient(circle at 50% 0%, #0f1f3d 0%, #070d19 70%);
      color: var(--text);
      line-height: 1.5;
    }
    .container {
      max-width: 1260px;
      margin: 0 auto;
    }
    .card {
      background: rgba(15, 23, 42, 0.92);
      border: 1px solid var(--border);
      border-radius: 18px;
      padding: 22px 24px;
      box-shadow: 0 20px 50px rgba(0, 0, 0, 0.45);
      backdrop-filter: blur(10px);
    }
    .header {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: flex-start;
      gap: 14px;
      margin-bottom: 14px;
    }
    h1 {
      margin: 0 0 6px;
      font-size: 1.45rem;
      font-weight: 700;
      letter-spacing: 0.01em;
    }
    .subtitle {
      margin: 0;
      color: var(--muted);
      font-size: 0.9rem;
    }
    .controls {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
    }
    .btn {
      border: 1px solid var(--border);
      background: var(--panel-2);
      color: #cbd5e1;
      padding: 7px 13px;
      border-radius: 999px;
      font-size: 0.83rem;
      font-weight: 600;
      cursor: pointer;
      transition: all 0.15s ease;
    }
    .btn:hover {
      border-color: var(--accent);
      color: var(--accent);
    }
    .btn.active {
      background: linear-gradient(135deg, #2563eb, #0284c7);
      border-color: transparent;
      color: #fff;
    }
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
      gap: 10px;
      margin-bottom: 14px;
    }
    .kpi {
      background: rgba(30, 41, 59, 0.65);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 10px 14px;
    }
    .kpi-label {
      font-size: 0.78rem;
      color: var(--muted);
      margin-bottom: 2px;
    }
    .kpi-value {
      font-size: 1.24rem;
      font-weight: 700;
      font-variant-numeric: tabular-nums;
    }
    .kpi-value.accent { color: var(--accent); }

    .stage-grid {
      display: grid;
      grid-template-columns: 1fr 290px;
      gap: 14px;
      align-items: stretch;
    }
    @media (max-width: 980px) {
      .stage-grid { grid-template-columns: 1fr; }
    }
    .map-box {
      position: relative;
      border: 1px solid var(--border);
      border-radius: 14px;
      overflow: hidden;
      background: radial-gradient(circle at 50% 45%, #0c1b33 0%, #040812 100%);
      height: 520px;
      cursor: grab;
      user-select: none;
    }
    .map-box:active { cursor: grabbing; }
    #globeCanvas {
      display: block;
      width: 100%;
      height: 100%;
    }
    .map-hint {
      position: absolute;
      left: 14px;
      top: 12px;
      background: rgba(15, 23, 42, 0.78);
      border: 1px solid rgba(148, 163, 184, 0.25);
      padding: 5px 10px;
      border-radius: 8px;
      font-size: 0.76rem;
      color: #cbd5e1;
      pointer-events: none;
    }
    .map-reset {
      position: absolute;
      right: 14px;
      top: 12px;
      background: rgba(15, 23, 42, 0.85);
      border: 1px solid rgba(148, 163, 184, 0.35);
      color: #e2e8f0;
      padding: 6px 11px;
      border-radius: 8px;
      font-size: 0.78rem;
      font-weight: 600;
      cursor: pointer;
    }
    .map-reset:hover {
      border-color: var(--accent);
      color: var(--accent);
    }

    .side-panel {
      background: rgba(30, 41, 59, 0.55);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 14px 16px;
      display: flex;
      flex-direction: column;
      gap: 10px;
    }
    .side-title {
      font-size: 0.92rem;
      font-weight: 700;
      padding-bottom: 8px;
      border-bottom: 1px solid var(--border);
      display: flex;
      justify-content: space-between;
      align-items: center;
    }
    .country-card {
      background: rgba(15, 23, 42, 0.65);
      border: 1px solid rgba(51, 65, 85, 0.8);
      border-radius: 10px;
      padding: 9px 11px;
      cursor: pointer;
      transition: all 0.15s ease;
    }
    .country-card:hover {
      border-color: var(--accent);
    }
    .country-card.dimmed {
      opacity: 0.38;
    }
    .country-head {
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 0.86rem;
      font-weight: 700;
      margin-bottom: 5px;
    }
    .country-name {
      display: inline-flex;
      align-items: center;
      gap: 7px;
    }
    .dot {
      width: 10px;
      height: 10px;
      border-radius: 3px;
      flex-shrink: 0;
    }
    .country-nums {
      font-size: 0.8rem;
      color: #cbd5e1;
      display: flex;
      justify-content: space-between;
      margin-bottom: 5px;
      font-variant-numeric: tabular-nums;
    }
    .bar-track {
      height: 6px;
      background: rgba(148, 163, 184, 0.18);
      border-radius: 999px;
      overflow: hidden;
    }
    .bar-fill {
      height: 100%;
      border-radius: 999px;
      transition: width 0.2s ease;
    }

    /* Timeline Bar */
    .timeline-box {
      margin-top: 14px;
      padding: 14px 16px;
      background: rgba(30, 41, 59, 0.65);
      border-radius: 14px;
      border: 1px solid var(--border);
    }
    .timeline-top {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 10px;
      margin-bottom: 10px;
    }
    .play-btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 7px;
      border: none;
      background: linear-gradient(135deg, #2563eb, #0ea5e9);
      color: #fff;
      padding: 8px 18px;
      border-radius: 999px;
      font-size: 0.9rem;
      font-weight: 700;
      cursor: pointer;
      min-width: 112px;
      box-shadow: 0 4px 14px rgba(14, 165, 233, 0.3);
    }
    .play-btn.paused {
      background: #334155;
      box-shadow: none;
    }
    .step-btn {
      border: 1px solid var(--border);
      background: var(--panel);
      color: #e2e8f0;
      padding: 6px 11px;
      border-radius: 8px;
      font-size: 0.82rem;
      font-weight: 600;
      cursor: pointer;
    }
    .step-btn:hover { border-color: var(--accent); color: var(--accent); }
    .speed-group {
      margin-left: auto;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      font-size: 0.82rem;
      color: var(--muted);
    }
    .speed-btn {
      border: 1px solid var(--border);
      background: var(--panel);
      color: var(--muted);
      padding: 4px 9px;
      border-radius: 6px;
      font-size: 0.78rem;
      font-weight: 600;
      cursor: pointer;
    }
    .speed-btn.active {
      background: rgba(56, 189, 248, 0.16);
      border-color: var(--accent);
      color: var(--accent);
    }
    input[type="range"] {
      width: 100%;
      accent-color: #38bdf8;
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
      font-size: 0.67rem;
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
    .tick:hover { background: #334155; color: #fff; }
    .tick.active { background: #0284c7; color: #fff; font-weight: 700; }

    .tooltip {
      position: fixed;
      pointer-events: none;
      z-index: 100;
      background: rgba(2, 6, 23, 0.94);
      border: 1px solid rgba(56, 189, 248, 0.45);
      color: #f8fafc;
      padding: 10px 13px;
      border-radius: 10px;
      font-size: 0.83rem;
      min-width: 220px;
      box-shadow: 0 12px 30px rgba(0, 0, 0, 0.45);
      opacity: 0;
      transition: opacity 0.1s ease;
    }
    .footer-note {
      margin-top: 14px;
      padding-top: 12px;
      border-top: 1px solid var(--border);
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      gap: 10px;
      font-size: 0.86rem;
      color: var(--muted);
    }
    .source-badge {
      font-weight: 700;
      color: #f8fafc;
    }
  </style>
</head>
<body>
  <div class="container">
    <div class="card">
      <div class="header">
        <div>
          <h1>1820–2022 東亞各國移入美國 3D 地圖桑基圖</h1>
          <p class="subtitle">在 3D 地球儀上以立體弧線粗細呈現東亞各國移入美國的比例與流量變化；可拖曳旋轉地球、滾輪縮放，並透過下方時間軸播放與暫停。</p>
        </div>
        <div class="controls" id="widthModeControls">
          <button class="btn active" data-mode="ea_share">線條粗細：佔東亞移民比例 (%)</button>
          <button class="btn" data-mode="absolute">線條粗細：絕對移入人數</button>
          <button class="btn" data-mode="all_share">線條粗細：佔全體美國移民比例 (%)</button>
        </div>
      </div>

      <div class="kpi-grid">
        <div class="kpi">
          <div class="kpi-label">當前時間區間 / 年份</div>
          <div class="kpi-value accent" id="kpiPeriod">-</div>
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

      <div class="stage-grid">
        <div class="map-box" id="mapBox">
          <canvas id="globeCanvas"></canvas>
          <div class="map-hint">拖曳可 360° 旋轉 3D 地球・滾輪縮放・滑鼠移至弧線可查看比例與人數</div>
          <button class="map-reset" id="resetViewBtn">↺ 重置太平洋視角</button>
        </div>

        <div class="side-panel">
          <div class="side-title">
            <span>東亞來源國比例明細</span>
            <span style="font-size:0.75rem;color:var(--muted);font-weight:500;">點擊可隱藏/顯示</span>
          </div>
          <div id="countryCards"></div>
        </div>
      </div>

      <div class="timeline-box">
        <div class="timeline-top">
          <button class="play-btn" id="playPauseBtn">⏸ 暫停</button>
          <button class="step-btn" id="prevBtn">◀ 上一段</button>
          <button class="step-btn" id="nextBtn">下一段 ▶</button>
          <button class="step-btn" id="resetTimeBtn">↺ 回到 1820</button>
          <div class="speed-group">
            <span>播放速度：</span>
            <button class="speed-btn" data-speed="2100">慢</button>
            <button class="speed-btn active" data-speed="1300">中</button>
            <button class="speed-btn" data-speed="700">快</button>
          </div>
        </div>
        <input type="range" id="timeSlider" min="0" max="22" step="1" value="0" aria-label="時間軸滑桿" />
        <div class="tick-labels" id="tickLabels"></div>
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
    const N_PERIODS = DATA.periods.length;
    const MAX_COUNTRY_COUNT = Math.max(
      ...DATA.countries.flatMap((c) => DATA.series[c.key])
    );

    // State
    let currentIdx = 0;
    let isPlaying = true;
    let widthMode = "ea_share"; // "ea_share" | "absolute" | "all_share"
    let stepDurationMs = 1300;
    let timerId = null;
    const hiddenCountries = new Set();

    // Smoothly interpolated counts for animation
    let displayCounts = DATA.countries.map((c) => DATA.series[c.key][0]);
    let targetCounts = [...displayCounts];
    let displayEaTotal = DATA.east_asia_total[0];
    let targetEaTotal = displayEaTotal;
    let displayAllTotal = DATA.all_total[0];
    let targetAllTotal = displayAllTotal;

    // 3D Globe Camera (Pacific-centered view showing East Asia <-> USA)
    const DEFAULT_CAM = { lon: -175, lat: 24, zoom: 1.08 };
    let camLon = DEFAULT_CAM.lon;
    let camLat = DEFAULT_CAM.lat;
    let camZoom = DEFAULT_CAM.zoom;
    let isDragging = false;
    let dragLastX = 0;
    let dragLastY = 0;
    let hoveredCountryIdx = -1;

    // World map polygons decoded from TopoJSON (loaded asynchronously with graceful fallback)
    let worldCountries = [];
    const highlightIsoSet = new Set([
      ...DATA.countries.flatMap((c) => c.iso),
      ...DATA.target.iso,
    ]);
    const isoToColor = {};
    DATA.countries.forEach((c) => {
      c.iso.forEach((id) => { isoToColor[id] = c.color; });
    });
    DATA.target.iso.forEach((id) => { isoToColor[id] = "#38bdf8"; });

    const canvas = document.getElementById("globeCanvas");
    const ctx = canvas.getContext("2d");
    const mapBox = document.getElementById("mapBox");
    const tooltipEl = document.getElementById("tooltip");
    const playPauseBtn = document.getElementById("playPauseBtn");
    const timeSlider = document.getElementById("timeSlider");
    const tickLabelsEl = document.getElementById("tickLabels");
    const countryCardsEl = document.getElementById("countryCards");

    const kpiPeriod = document.getElementById("kpiPeriod");
    const kpiEaTotal = document.getElementById("kpiEaTotal");
    const kpiAllTotal = document.getElementById("kpiAllTotal");
    const kpiEaShare = document.getElementById("kpiEaShare");

    // Screen-space cached segments for accurate hover hit-testing on 3D ribbons
    let renderedArcHitSegments = [];

    function formatNumber(n) {
      return Math.round(n).toLocaleString("en-US");
    }

    function shortTickLabel(period) {
      return period.includes(" to ") ? period.split(" to ")[0] : period;
    }

    // Minimal TopoJSON decoder (delta-encoded arcs -> GeoJSON rings)
    function decodeTopoJson(topology) {
      const { scale, translate } = topology.transform;
      const decodedArcs = topology.arcs.map((arc) => {
        let x = 0, y = 0;
        return arc.map(([dx, dy]) => {
          x += dx;
          y += dy;
          return [x * scale[0] + translate[0], y * scale[1] + translate[1]];
        });
      });

      function buildRing(indices) {
        const ring = [];
        indices.forEach((idx) => {
          const arc = idx >= 0 ? decodedArcs[idx] : decodedArcs[~idx].slice().reverse();
          for (let i = 0; i < arc.length; i++) {
            if (i === 0 && ring.length > 0) continue;
            ring.push(arc[i]);
          }
        });
        return ring;
      }

      const geoms = topology.objects.countries.geometries;
      const features = [];
      geoms.forEach((g) => {
        const id = g.id != null ? String(g.id).padStart(3, "0") : "";
        const rings = [];
        if (g.type === "Polygon") {
          g.arcs.forEach((r) => rings.push(buildRing(r)));
        } else if (g.type === "MultiPolygon") {
          g.arcs.forEach((poly) => poly.forEach((r) => rings.push(buildRing(r))));
        }
        if (rings.length > 0) features.push({ id, rings });
      });
      return features;
    }

    fetch("https://cdn.jsdelivr.net/npm/world-atlas@2/countries-110m.json")
      .then((res) => (res.ok ? res.json() : null))
      .then((topo) => {
        if (topo && topo.objects && topo.objects.countries) {
          worldCountries = decodeTopoJson(topo);
        }
      })
      .catch(() => {
        // Fallback: graticule + glowing hubs remain visible if offline
      });

    // 3D Spherical Projection Utilities
    const DEG2RAD = Math.PI / 180;

    function latLonToVec3(lat, lon, radius = 1) {
      const phi = lat * DEG2RAD;
      const lambda = lon * DEG2RAD;
      return [
        radius * Math.cos(phi) * Math.sin(lambda),
        radius * Math.sin(phi),
        radius * Math.cos(phi) * Math.cos(lambda),
      ];
    }

    function rotateVec3(v, centerLon, centerLat) {
      // Rotate around Y by -centerLon, then around X by +centerLat
      const yaw = -centerLon * DEG2RAD;
      const pitch = centerLat * DEG2RAD;

      const cosY = Math.cos(yaw), sinY = Math.sin(yaw);
      const x1 = v[0] * cosY + v[2] * sinY;
      const y1 = v[1];
      const z1 = -v[0] * sinY + v[2] * cosY;

      const cosX = Math.cos(pitch), sinX = Math.sin(pitch);
      const x2 = x1;
      const y2 = y1 * cosX - z1 * sinX;
      const z2 = y1 * sinX + z1 * cosX;

      return [x2, y2, z2];
    }

    function project3D(vRot, cx, cy, R) {
      // Exact 3D orthographic sphere projection (limb at z = 0, radius = R)
      return {
        x: cx + vRot[0] * R,
        y: cy - vRot[1] * R,
        z: vRot[2],
        scale: 0.85 + Math.max(0, vRot[2]) * 0.25,
        visible: vRot[2] >= 0,
      };
    }

    function slerpVec3(a, b, t) {
      const dot = Math.max(-1, Math.min(1, a[0] * b[0] + a[1] * b[1] + a[2] * b[2]));
      const omega = Math.acos(dot);
      if (omega < 1e-4) {
        return [
          a[0] + (b[0] - a[0]) * t,
          a[1] + (b[1] - a[1]) * t,
          a[2] + (b[2] - a[2]) * t,
        ];
      }
      const sinO = Math.sin(omega);
      const s0 = Math.sin((1 - t) * omega) / sinO;
      const s1 = Math.sin(t * omega) / sinO;
      return [
        a[0] * s0 + b[0] * s1,
        a[1] * s0 + b[1] * s1,
        a[2] * s0 + b[2] * s1,
      ];
    }

    function computeLineWidth(cIdx) {
      const count = displayCounts[cIdx];
      if (count <= 0.05) return 0;

      if (widthMode === "ea_share") {
        const visibleSum = DATA.countries.reduce(
          (acc, c, idx) => acc + (hiddenCountries.has(c.key) ? 0 : displayCounts[idx]),
          0
        );
        const share = visibleSum > 0 ? count / visibleSum : 0;
        return 2.0 + share * 26.0;
      }
      if (widthMode === "all_share") {
        const share = displayAllTotal > 0 ? count / displayAllTotal : 0;
        // East Asia max share of all US immigrants is ~13%, scale nicely to 2..28px
        return 2.0 + Math.min(1, share / 0.12) * 26.0;
      }
      // absolute count
      const ratio = Math.sqrt(count / MAX_COUNTRY_COUNT);
      return 2.0 + ratio * 26.0;
    }

    function resizeCanvas() {
      const dpr = window.devicePixelRatio || 1;
      const w = mapBox.clientWidth;
      const h = mapBox.clientHeight;
      if (canvas.width !== w * dpr || canvas.height !== h * dpr) {
        canvas.width = w * dpr;
        canvas.height = h * dpr;
      }
      return { w, h, dpr };
    }

    function drawFrame(nowMs) {
      const { w, h, dpr } = resizeCanvas();
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      ctx.clearRect(0, 0, w, h);

      // Smoothly ease displayed numbers toward target period
      const lerpRate = 0.14;
      for (let i = 0; i < displayCounts.length; i++) {
        displayCounts[i] += (targetCounts[i] - displayCounts[i]) * lerpRate;
      }
      displayEaTotal += (targetEaTotal - displayEaTotal) * lerpRate;
      displayAllTotal += (targetAllTotal - displayAllTotal) * lerpRate;

      updateSidePanel();

      const cx = w * 0.5;
      const cy = h * 0.53;
      const R = Math.min(w, h) * 0.42 * camZoom;

      // 1. Atmospheric outer glow
      const halo = ctx.createRadialGradient(cx, cy, R * 0.85, cx, cy, R * 1.25);
      halo.addColorStop(0, "rgba(56, 189, 248, 0.22)");
      halo.addColorStop(0.5, "rgba(37, 99, 235, 0.08)");
      halo.addColorStop(1, "rgba(7, 13, 25, 0)");
      ctx.fillStyle = halo;
      ctx.beginPath();
      ctx.arc(cx, cy, R * 1.25, 0, Math.PI * 2);
      ctx.fill();

      // 2. 3D Ocean Sphere
      const oceanGrad = ctx.createRadialGradient(cx - R * 0.3, cy - R * 0.3, R * 0.1, cx, cy, R);
      oceanGrad.addColorStop(0, "#132c52");
      oceanGrad.addColorStop(0.6, "#0b1b36");
      oceanGrad.addColorStop(1, "#050c1a");
      ctx.fillStyle = oceanGrad;
      ctx.beginPath();
      ctx.arc(cx, cy, R, 0, Math.PI * 2);
      ctx.fill();

      ctx.strokeStyle = "rgba(56, 189, 248, 0.35)";
      ctx.lineWidth = 1.5;
      ctx.stroke();

      // Clip interior of sphere for graticules & landmasses
      ctx.save();
      ctx.beginPath();
      ctx.arc(cx, cy, R, 0, Math.PI * 2);
      ctx.clip();

      // 3. Lat/Lon 3D Graticule
      ctx.strokeStyle = "rgba(148, 163, 184, 0.11)";
      ctx.lineWidth = 0.8;
      for (let lat = -60; lat <= 60; lat += 30) {
        ctx.beginPath();
        let started = false;
        for (let lon = -180; lon <= 180; lon += 6) {
          const rot = rotateVec3(latLonToVec3(lat, lon), camLon, camLat);
          if (rot[2] >= 0) {
            const p = project3D(rot, cx, cy, R);
            if (!started) { ctx.moveTo(p.x, p.y); started = true; }
            else ctx.lineTo(p.x, p.y);
          } else {
            started = false;
          }
        }
        ctx.stroke();
      }
      for (let lon = -180; lon < 180; lon += 30) {
        ctx.beginPath();
        let started = false;
        for (let lat = -84; lat <= 84; lat += 6) {
          const rot = rotateVec3(latLonToVec3(lat, lon), camLon, camLat);
          if (rot[2] >= 0) {
            const p = project3D(rot, cx, cy, R);
            if (!started) { ctx.moveTo(p.x, p.y); started = true; }
            else ctx.lineTo(p.x, p.y);
          } else {
            started = false;
          }
        }
        ctx.stroke();
      }

      // 4. Real World Country Polygons (back-hemisphere vertices clamped to exact horizon limb)
      worldCountries.forEach((feat) => {
        const isHighlighted = highlightIsoSet.has(feat.id);
        feat.rings.forEach((ring) => {
          let visiblePts = 0;
          const pts = ring.map(([lon, lat]) => {
            const rot = rotateVec3(latLonToVec3(lat, lon), camLon, camLat);
            if (rot[2] > 0) visiblePts++;
            if (rot[2] < 0) {
              const len = Math.hypot(rot[0], rot[1]) || 1;
              return project3D([rot[0] / len, rot[1] / len, 0], cx, cy, R);
            }
            return project3D(rot, cx, cy, R);
          });
          if (visiblePts === 0) return;

          ctx.beginPath();
          pts.forEach((p, idx) => {
            if (idx === 0) ctx.moveTo(p.x, p.y);
            else ctx.lineTo(p.x, p.y);
          });
          ctx.closePath();

          if (isHighlighted) {
            const cHex = isoToColor[feat.id] || "#38bdf8";
            ctx.fillStyle = cHex + "38";
            ctx.strokeStyle = cHex + "cc";
            ctx.lineWidth = 1.25;
            ctx.fill();
            ctx.stroke();
          } else {
            ctx.fillStyle = "rgba(30, 58, 95, 0.58)";
            ctx.strokeStyle = "rgba(100, 116, 139, 0.35)";
            ctx.lineWidth = 0.65;
            ctx.fill();
            ctx.stroke();
          }
        });
      });
      ctx.restore();

      // 5. 3D Elevated Sankey Flow Arcs (East Asia -> USA)
      const usVec = latLonToVec3(DATA.target.lat, DATA.target.lon);
      const usRot = rotateVec3(usVec, camLon, camLat);
      const usProj = project3D(usRot, cx, cy, R);

      const arcsToDraw = [];
      renderedArcHitSegments = [];

      DATA.countries.forEach((c, cIdx) => {
        if (hiddenCountries.has(c.key)) return;
        const count = displayCounts[cIdx];
        const width = computeLineWidth(cIdx);
        if (width <= 0) return;

        const srcVec = latLonToVec3(c.lat, c.lon);
        const steps = 44;
        const samples = [];
        let avgZ = 0;

        for (let s = 0; s <= steps; s++) {
          const t = s / steps;
          const base = slerpVec3(srcVec, usVec, t);
          // 3D arc elevation peaks at t=0.5 over the Pacific Ocean
          const elev = 1.0 + Math.sin(Math.PI * t) * 0.36;
          const v3 = [base[0] * elev, base[1] * elev, base[2] * elev];
          const rot = rotateVec3(v3, camLon, camLat);
          const p = project3D(rot, cx, cy, R);
          samples.push({ ...p, t });
          avgZ += rot[2];
        }
        avgZ /= samples.length;

        arcsToDraw.push({ c, cIdx, count, width, samples, avgZ });
      });

      // Depth-sort arcs back-to-front
      arcsToDraw.sort((a, b) => a.avgZ - b.avgZ);

      arcsToDraw.forEach(({ c, cIdx, width, samples }) => {
        const isHovered = hoveredCountryIdx === cIdx;
        const alphaBase = hoveredCountryIdx === -1 || isHovered ? 1.0 : 0.28;

        // Draw segmented 3D ribbon with subtle perspective scaling and glow
        for (let i = 0; i < samples.length - 1; i++) {
          const p0 = samples[i];
          const p1 = samples[i + 1];
          if (p0.z < -0.25 && p1.z < -0.25) continue;

          const frontFactor = p0.z > 0 ? 1.0 : 0.25;
          const segWidth = width * ((p0.scale + p1.scale) * 0.5) * (isHovered ? 1.15 : 1.0);

          // Outer glow
          ctx.beginPath();
          ctx.moveTo(p0.x, p0.y);
          ctx.lineTo(p1.x, p1.y);
          ctx.strokeStyle = c.color;
          ctx.globalAlpha = 0.22 * frontFactor * alphaBase;
          ctx.lineWidth = segWidth + 7;
          ctx.lineCap = "round";
          ctx.stroke();

          // Main 3D Sankey flow ribbon
          ctx.beginPath();
          ctx.moveTo(p0.x, p0.y);
          ctx.lineTo(p1.x, p1.y);
          ctx.strokeStyle = c.color;
          ctx.globalAlpha = 0.85 * frontFactor * alphaBase;
          ctx.lineWidth = segWidth;
          ctx.lineCap = "round";
          ctx.stroke();

          // Store hit segments for tooltip interaction
          renderedArcHitSegments.push({
            x0: p0.x, y0: p0.y, x1: p1.x, y1: p1.y,
            hitRadius: Math.max(8, segWidth * 0.65),
            cIdx,
          });
        }

        // Animated glowing flow particles along the 3D arc (East Asia -> USA)
        const particleCount = Math.max(2, Math.min(7, Math.round(width / 3.5)));
        const speed = 0.00032;
        for (let k = 0; k < particleCount; k++) {
          const t = ((nowMs * speed + k / particleCount) % 1);
          const idxF = t * (samples.length - 1);
          const i0 = Math.floor(idxF);
          const i1 = Math.min(samples.length - 1, i0 + 1);
          const frac = idxF - i0;
          const px = samples[i0].x + (samples[i1].x - samples[i0].x) * frac;
          const py = samples[i0].y + (samples[i1].y - samples[i0].y) * frac;
          const pz = samples[i0].z + (samples[i1].z - samples[i0].z) * frac;
          if (pz < -0.05) continue;

          ctx.globalAlpha = 0.95 * alphaBase;
          ctx.fillStyle = "#ffffff";
          ctx.beginPath();
          ctx.arc(px, py, Math.max(1.8, Math.min(4.2, width * 0.22)), 0, Math.PI * 2);
          ctx.fill();
        }
        ctx.globalAlpha = 1.0;
      });

      // 6. Draw 3D Country Hub Markers & Labels
      DATA.countries.forEach((c, cIdx) => {
        const rot = rotateVec3(latLonToVec3(c.lat, c.lon), camLon, camLat);
        if (rot[2] < -0.02) return;
        const p = project3D(rot, cx, cy, R);
        const count = displayCounts[cIdx];
        const active = !hiddenCountries.has(c.key) && count > 0.5;

        ctx.globalAlpha = active ? 1 : 0.4;
        ctx.fillStyle = c.color;
        ctx.beginPath();
        ctx.arc(p.x, p.y, active ? 5.5 : 3.5, 0, Math.PI * 2);
        ctx.fill();
        ctx.strokeStyle = "#ffffff";
        ctx.lineWidth = 1.3;
        ctx.stroke();

        // Offset labels slightly so China/Korea/Japan/Taiwan/HK stay crisp
        const labelOffsets = {
          "China": [-14, -10, "right"],
          "Hong Kong": [-14, 14, "right"],
          "Japan": [12, -8, "left"],
          "Korea (North & South)": [0, -16, "center"],
          "Taiwan": [12, 12, "left"],
        };
        const [ox, oy, align] = labelOffsets[c.key] || [10, 0, "left"];
        ctx.font = "700 12px 'Microsoft JhengHei', sans-serif";
        ctx.textAlign = align;
        ctx.fillStyle = "#020617";
        ctx.fillText(c.short, p.x + ox + 1, p.y + oy + 1);
        ctx.fillStyle = active ? "#f8fafc" : "#94a3b8";
        ctx.fillText(c.short, p.x + ox, p.y + oy);
        ctx.globalAlpha = 1;
      });

      // 7. Draw USA Target Node & Mini Stacked Proportion Bar
      if (usRot[2] > -0.02) {
        const pulse = 8 + Math.sin(nowMs * 0.004) * 2;
        ctx.fillStyle = "rgba(56, 189, 248, 0.22)";
        ctx.beginPath();
        ctx.arc(usProj.x, usProj.y, pulse + 6, 0, Math.PI * 2);
        ctx.fill();

        ctx.fillStyle = "#38bdf8";
        ctx.beginPath();
        ctx.arc(usProj.x, usProj.y, 7.5, 0, Math.PI * 2);
        ctx.fill();
        ctx.strokeStyle = "#ffffff";
        ctx.lineWidth = 2;
        ctx.stroke();

        ctx.font = "700 13px 'Microsoft JhengHei', sans-serif";
        ctx.textAlign = "left";
        ctx.fillStyle = "#020617";
        ctx.fillText("美國 (目的地)", usProj.x + 13, usProj.y - 4);
        ctx.fillStyle = "#f8fafc";
        ctx.fillText("美國 (目的地)", usProj.x + 12, usProj.y - 5);

        ctx.font = "600 11.5px 'Microsoft JhengHei', sans-serif";
        ctx.fillStyle = "#38bdf8";
        ctx.fillText(`東亞合計: ${formatNumber(displayEaTotal)} 人`, usProj.x + 12, usProj.y + 13);
      }

      requestAnimationFrame(drawFrame);
    }

    function buildCountryCards() {
      countryCardsEl.innerHTML = "";
      DATA.countries.forEach((c, idx) => {
        const card = document.createElement("div");
        card.className = "country-card";
        card.dataset.idx = idx;
        card.innerHTML = `
          <div class="country-head">
            <span class="country-name"><span class="dot" style="background:${c.color}"></span>${c.label}</span>
            <span id="cardPct_${idx}">0.0%</span>
          </div>
          <div class="country-nums">
            <span id="cardCount_${idx}">0 人</span>
            <span id="cardAllPct_${idx}" style="color:var(--muted)">佔全體 0.00%</span>
          </div>
          <div class="bar-track">
            <div class="bar-fill" id="cardBar_${idx}" style="width:0%;background:${c.color}"></div>
          </div>
        `;
        card.addEventListener("click", () => {
          if (hiddenCountries.has(c.key)) hiddenCountries.delete(c.key);
          else if (hiddenCountries.size < DATA.countries.length - 1) hiddenCountries.add(c.key);
          card.classList.toggle("dimmed", hiddenCountries.has(c.key));
        });
        card.addEventListener("mouseenter", () => { hoveredCountryIdx = idx; });
        card.addEventListener("mouseleave", () => { hoveredCountryIdx = -1; });
        countryCardsEl.appendChild(card);
      });
    }

    function updateSidePanel() {
      const eaActual = DATA.east_asia_total[currentIdx];
      const allActual = DATA.all_total[currentIdx];
      const eaAllPct = allActual > 0 ? (eaActual / allActual) * 100 : 0;

      kpiPeriod.textContent = DATA.periods[currentIdx];
      kpiEaTotal.textContent = formatNumber(displayEaTotal) + " 人";
      kpiAllTotal.textContent = formatNumber(displayAllTotal) + " 人";
      kpiEaShare.textContent = eaAllPct.toFixed(2) + "%";

      DATA.countries.forEach((c, idx) => {
        const val = displayCounts[idx];
        const eaPct = displayEaTotal > 0 ? (val / displayEaTotal) * 100 : 0;
        const allPct = displayAllTotal > 0 ? (val / displayAllTotal) * 100 : 0;

        document.getElementById(`cardPct_${idx}`).textContent = eaPct.toFixed(1) + "%";
        document.getElementById(`cardCount_${idx}`).textContent = formatNumber(val) + " 人";
        document.getElementById(`cardAllPct_${idx}`).textContent = `佔全體 ${allPct.toFixed(2)}%`;
        document.getElementById(`cardBar_${idx}`).style.width = `${Math.min(100, eaPct)}%`;
      });
    }

    function buildTicks() {
      tickLabelsEl.innerHTML = "";
      DATA.periods.forEach((p, idx) => {
        const div = document.createElement("div");
        div.className = "tick" + (idx === currentIdx ? " active" : "");
        div.textContent = shortTickLabel(p);
        div.title = p;
        div.addEventListener("click", () => {
          isPlaying = false;
          if (timerId) clearTimeout(timerId);
          setPeriod(idx);
        });
        tickLabelsEl.appendChild(div);
      });
    }

    function updateTimelineUI() {
      timeSlider.value = currentIdx;
      tickLabelsEl.querySelectorAll(".tick").forEach((t, idx) => {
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

    function setPeriod(idx) {
      currentIdx = idx;
      targetCounts = DATA.countries.map((c) => DATA.series[c.key][idx]);
      targetEaTotal = DATA.east_asia_total[idx];
      targetAllTotal = DATA.all_total[idx];
      updateTimelineUI();
    }

    function scheduleNextTick() {
      if (timerId) clearTimeout(timerId);
      if (!isPlaying) return;
      timerId = setTimeout(() => {
        if (!isPlaying) return;
        if (currentIdx < N_PERIODS - 1) {
          setPeriod(currentIdx + 1);
          scheduleNextTick();
        } else {
          isPlaying = false;
          updateTimelineUI();
        }
      }, stepDurationMs);
    }

    // Distance from point to line segment for arc hover detection
    function distToSeg(px, py, x0, y0, x1, y1) {
      const dx = x1 - x0, dy = y1 - y0;
      const lenSq = dx * dx + dy * dy;
      if (lenSq === 0) return Math.hypot(px - x0, py - y0);
      let t = ((px - x0) * dx + (py - y0) * dy) / lenSq;
      t = Math.max(0, Math.min(1, t));
      return Math.hypot(px - (x0 + t * dx), py - (y0 + t * dy));
    }

    // Mouse interactions on 3D Globe
    mapBox.addEventListener("mousedown", (e) => {
      if (e.target.closest("#resetViewBtn")) return;
      isDragging = true;
      dragLastX = e.clientX;
      dragLastY = e.clientY;
    });
    window.addEventListener("mouseup", () => { isDragging = false; });
    window.addEventListener("mousemove", (e) => {
      if (isDragging) {
        const dx = e.clientX - dragLastX;
        const dy = e.clientY - dragLastY;
        dragLastX = e.clientX;
        dragLastY = e.clientY;
        camLon -= dx * 0.35;
        camLat = Math.max(-75, Math.min(75, camLat + dy * 0.35));
        tooltipEl.style.opacity = "0";
        return;
      }

      const rect = canvas.getBoundingClientRect();
      const mx = e.clientX - rect.left;
      const my = e.clientY - rect.top;
      if (mx < 0 || my < 0 || mx > rect.width || my > rect.height) {
        hoveredCountryIdx = -1;
        tooltipEl.style.opacity = "0";
        return;
      }

      let bestIdx = -1;
      let bestDist = Infinity;
      for (const seg of renderedArcHitSegments) {
        const d = distToSeg(mx, my, seg.x0, seg.y0, seg.x1, seg.y1);
        if (d <= seg.hitRadius && d < bestDist) {
          bestDist = d;
          bestIdx = seg.cIdx;
        }
      }

      hoveredCountryIdx = bestIdx;
      if (bestIdx !== -1) {
        const c = DATA.countries[bestIdx];
        const count = DATA.series[c.key][currentIdx];
        const eaTotal = DATA.east_asia_total[currentIdx];
        const allTotal = DATA.all_total[currentIdx];
        const eaPct = eaTotal > 0 ? (count / eaTotal) * 100 : 0;
        const allPct = allTotal > 0 ? (count / allTotal) * 100 : 0;

        tooltipEl.innerHTML = `
          <div style="font-weight:700;margin-bottom:5px;display:flex;align-items:center;gap:7px;">
            <span style="width:10px;height:10px;border-radius:2px;background:${c.color};display:inline-block;"></span>
            <span>${c.label} → 美國</span>
          </div>
          <div>時間區間：<strong>${DATA.periods[currentIdx]}</strong></div>
          <div>移入人數：<strong>${formatNumber(count)}</strong> 人</div>
          <div>佔東亞移民比例：<strong>${eaPct.toFixed(1)}%</strong></div>
          <div>佔全體美國移民比例：<strong>${allPct.toFixed(2)}%</strong></div>
        `;
        tooltipEl.style.opacity = "1";
        tooltipEl.style.left = Math.min(window.innerWidth - 250, e.clientX + 16) + "px";
        tooltipEl.style.top = Math.max(10, e.clientY - 40) + "px";
      } else {
        tooltipEl.style.opacity = "0";
      }
    });

    mapBox.addEventListener("wheel", (e) => {
      e.preventDefault();
      camZoom = Math.max(0.7, Math.min(2.1, camZoom - e.deltaY * 0.0008));
    }, { passive: false });

    document.getElementById("resetViewBtn").addEventListener("click", () => {
      camLon = DEFAULT_CAM.lon;
      camLat = DEFAULT_CAM.lat;
      camZoom = DEFAULT_CAM.zoom;
    });

    // Timeline controls
    playPauseBtn.addEventListener("click", () => {
      if (isPlaying) {
        isPlaying = false;
        if (timerId) clearTimeout(timerId);
        updateTimelineUI();
      } else {
        if (currentIdx >= N_PERIODS - 1) setPeriod(0);
        isPlaying = true;
        updateTimelineUI();
        scheduleNextTick();
      }
    });

    document.getElementById("prevBtn").addEventListener("click", () => {
      isPlaying = false;
      if (timerId) clearTimeout(timerId);
      setPeriod(Math.max(0, currentIdx - 1));
    });

    document.getElementById("nextBtn").addEventListener("click", () => {
      isPlaying = false;
      if (timerId) clearTimeout(timerId);
      setPeriod(Math.min(N_PERIODS - 1, currentIdx + 1));
    });

    document.getElementById("resetTimeBtn").addEventListener("click", () => {
      isPlaying = false;
      if (timerId) clearTimeout(timerId);
      setPeriod(0);
    });

    timeSlider.addEventListener("input", (e) => {
      isPlaying = false;
      if (timerId) clearTimeout(timerId);
      setPeriod(parseInt(e.target.value, 10));
    });

    document.getElementById("widthModeControls").addEventListener("click", (e) => {
      const btn = e.target.closest("button[data-mode]");
      if (!btn) return;
      widthMode = btn.dataset.mode;
      document.querySelectorAll("#widthModeControls .btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
    });

    document.querySelectorAll(".speed-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        stepDurationMs = parseInt(btn.dataset.speed, 10);
        document.querySelectorAll(".speed-btn").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        if (isPlaying) scheduleNextTick();
      });
    });

    buildCountryCards();
    buildTicks();
    setPeriod(0);
    scheduleNextTick();
    requestAnimationFrame(drawFrame);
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
