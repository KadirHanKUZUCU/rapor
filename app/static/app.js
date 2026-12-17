/* Tilos Travel — Rapor AI Frontend Dashboard */

const fmt = new Intl.NumberFormat("tr-TR");
const fmtPct = (v) => `%${Number(v || 0).toFixed(1).replace(".", ",")}`;

const FIRM_COLORS = {
  "Tilos Travel": "#06B6D4",
  "Yeşil Marmaris": "#8B5CF6",
  "İdo akdeniz": "#F59E0B",
  "Dentur": "#F43F5E",
  "Meander Ptg": "#10B981",
  "Apollon": "#3B82F6",
  "İdo akdeniz Ptg": "#EC4899",
  "Meander": "#14B8A6",
  "Turyol": "#A855F7",
  "Asım Kaptan": "#EAB308",
};

const FALLBACK_PALETTE = [
  "#06B6D4", "#8B5CF6", "#F59E0B", "#F43F5E", "#10B981",
  "#3B82F6", "#EC4899", "#14B8A6", "#A855F7", "#EAB308", "#64748B",
];

function getFirmColor(name, idx = 0) {
  return FIRM_COLORS[name] || FALLBACK_PALETTE[idx % FALLBACK_PALETTE.length];
}

// Chart.js global dark styling
Chart.defaults.color = "#94A3B8";
Chart.defaults.font.family = "'Plus Jakarta Sans', -apple-system, sans-serif";
Chart.defaults.borderColor = "rgba(148, 163, 184, 0.12)";

const state = {
  data: null,
  rakipData: null,
  activeTab: "excel",
  highlightDiff: true,
  seferFilter: "",
  selectedRouteId: "all",
  trendMode: "line",
  charts: {
    trend: null,
    share: null,
    routeCompare: null,
    stackedRoute: null,
  },
};

function showToast(msg, isError = false) {
  const el = document.getElementById("toast");
  el.textContent = msg;
  el.style.borderColor = isError ? "#F43F5E" : "#06B6D4";
  el.classList.remove("hidden");
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => el.classList.add("hidden"), 3600);
}

async function fetchReport() {
  try {
    const [repRes, rakipRes] = await Promise.all([
      fetch("/api/report"),
      fetch("/api/rakip-analiz"),
    ]);
    if (!repRes.ok) {
      const err = await repRes.json().catch(() => ({}));
      throw new Error(err.detail || "Rapor verisi alınamadı");
    }
    state.data = await repRes.json();
    if (rakipRes.ok) {
      state.rakipData = await rakipRes.json();
    }
    state.selectedRouteId = "all";
    renderAll();
    renderRakipAnalizExcel();
  } catch (err) {
    showToast(`Hata: ${err.message}`, true);
  }
}

async function uploadExcelFile(file) {
  const fd = new FormData();
  fd.append("file", file);
  showToast(`"${file.name}" analiz ediliyor...`);
  try {
    const res = await fetch("/api/upload", { method: "POST", body: fd });
    const payload = await res.json();
    if (!res.ok) throw new Error(payload.detail || "Yükleme başarısız");
    state.data = payload;
    const rakipRes = await fetch("/api/rakip-analiz");
    if (rakipRes.ok) {
      state.rakipData = await rakipRes.json();
    }
    state.selectedRouteId = "all";
    renderAll();
    renderRakipAnalizExcel();
    showToast(`✓ "${file.name}" analiz edildi ve Rakip Analiz güncellendi!`);
  } catch (err) {
    showToast(`Hata: ${err.message}`, true);
  }
}

function getScopedData() {
  const d = state.data;
  if (state.selectedRouteId === "all") {
    return {
      isAll: true,
      title: "Tüm Hatlar (5 Hat)",
      gidis: d.meta.grand_gidis,
      gelis: d.meta.grand_gelis,
      toplam: d.meta.grand_toplam,
      tilos: d.meta.grand_tilos,
      rakip: d.meta.grand_rakip,
      tilosShare: d.meta.grand_tilos_share,
      monthly: d.monthly_totals,
      firms: d.firms_overall,
      peakMonth: { month: d.meta.peak_month, toplam: d.meta.peak_month_total },
      topRouteLabel: d.meta.top_route,
      topRouteVal: d.meta.top_route_total,
      topRouteShare: d.meta.top_route_share,
    };
  }
  const r = d.routes.find((x) => x.id === state.selectedRouteId);
  const peak = r.monthly.reduce((best, cur) => (cur.toplam > best.toplam ? cur : best), r.monthly[0]);
  return {
    isAll: false,
    route: r,
    title: r.display,
    gidis: r.gidis,
    gelis: r.gelis,
    toplam: r.toplam,
    tilos: r.tilos_toplam,
    rakip: r.rakip_toplam,
    tilosShare: r.tilos_share,
    monthly: r.monthly,
    firms: r.firms,
    peakMonth: peak,
    topRouteLabel: `${r.firms.length} Firma`,
    topRouteVal: r.toplam,
    topRouteShare: r.overall_share,
  };
}

function renderAll() {
  if (!state.data) return;
  const { meta } = state.data;
  document.getElementById("activeFileBadge").textContent =
    `${meta.filename} • ${meta.year} (${meta.month_count} Ay)`;

  renderRoutePills();
  renderKPIs();
  renderTrendChart();
  renderShareChart();
  renderRouteCompareChart();
  renderStackedRouteChart();
  renderRouteTables();
  renderMonthlyMatrix();
  renderFirmsOverallTable();
  renderAuditNotes();
}

function renderRoutePills() {
  const wrap = document.getElementById("routePills");
  const { routes } = state.data;
  const items = [
    { id: "all", label: `Tüm Hatlar (${routes.length})`, color: "#38BDF8" },
    ...routes.map((r) => ({ id: r.id, label: r.display, color: r.color })),
  ];
  wrap.innerHTML = items
    .map(
      (item) => `
      <button class="pill ${state.selectedRouteId === item.id ? "active" : ""}" data-route="${item.id}">
        <span class="pill-dot" style="background:${item.color}"></span>
        ${item.label}
      </button>`
    )
    .join("");

  wrap.querySelectorAll(".pill").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.selectedRouteId = btn.dataset.route;
      renderRoutePills();
      renderKPIs();
      renderTrendChart();
      renderShareChart();
      renderRouteTables();
      document.getElementById("filterStatus").textContent =
        state.selectedRouteId === "all"
          ? "12 Aylık Toplam Görünüm"
          : `Seçili Hat: ${getScopedData().title}`;
    });
  });
}

function renderKPIs() {
  const s = getScopedData();
  const rakipShare = s.toplam ? (100 - s.tilosShare) : 0;
  const gidisRatio = s.toplam ? ((s.gidis / s.toplam) * 100).toFixed(1).replace(".", ",") : "0,0";

  const cards = [
    {
      label: "Toplam Yolcu",
      tag: s.isAll ? "12 Ay • 5 Hat" : s.title,
      tagClass: "cyan",
      value: fmt.format(s.toplam),
      subLeft: `Gidiş: ${fmt.format(s.gidis)}`,
      subRight: `Geliş: ${fmt.format(s.gelis)}`,
      accent: "#38BDF8",
    },
    {
      label: "Tilos Travel",
      tag: fmtPct(s.tilosShare),
      tagClass: "good",
      value: fmt.format(s.tilos),
      subLeft: "Pazar Payı",
      subRight: fmtPct(s.tilosShare),
      progress: s.tilosShare,
      accent: "#06B6D4",
    },
    {
      label: "Rakipler Toplamı",
      tag: fmtPct(rakipShare),
      tagClass: "",
      value: fmt.format(s.rakip),
      subLeft: "Rakip Payı",
      subRight: `${s.firms.filter((f) => !f.is_tilos && f.toplam > 0).length} aktif rakip`,
      accent: "#8B5CF6",
    },
    {
      label: "Zirve Ay",
      tag: "Sezon Pik",
      tagClass: "amber",
      value: s.peakMonth.month,
      subLeft: `${fmt.format(s.peakMonth.toplam)} yolcu`,
      subRight: s.toplam ? fmtPct((s.peakMonth.toplam / s.toplam) * 100) : "%0",
      accent: "#F59E0B",
    },
    s.isAll
      ? {
          label: "En Yoğun Hat",
          tag: fmtPct(s.topRouteShare),
          tagClass: "cyan",
          value: s.topRouteLabel,
          subLeft: `${fmt.format(s.topRouteVal)} yolcu`,
          subRight: `Gidiş %${gidisRatio}`,
          accent: "#10B981",
        }
      : {
          label: "Genel Pay & Denge",
          tag: "Hat Payı",
          tagClass: "cyan",
          value: fmtPct(s.topRouteShare),
          subLeft: `Gidiş oranı: %${gidisRatio}`,
          subRight: s.topRouteLabel,
          accent: "#10B981",
        },
  ];

  document.getElementById("kpiGrid").innerHTML = cards
    .map(
      (c) => `
      <div class="kpi-card" style="--kpi-accent:${c.accent}">
        <div class="kpi-top">
          <span class="kpi-label">${c.label}</span>
          <span class="kpi-tag ${c.tagClass}">${c.tag}</span>
        </div>
        <div class="kpi-value mono">${c.value}</div>
        <div class="kpi-sub">
          <span>${c.subLeft}</span>
          <span class="mono">${c.subRight}</span>
        </div>
        ${
          c.progress !== undefined
            ? `<div class="progress-track"><div class="progress-fill" style="width:${Math.min(100, c.progress)}%"></div></div>`
            : ""
        }
      </div>`
    )
    .join("");
}

function renderTrendChart() {
  const s = getScopedData();
  document.getElementById("trendTitle").textContent =
    s.isAll ? "12 Aylık Sezon & Rekabet Trendi" : `${s.title} • 12 Aylık Trend`;
  document.getElementById("trendSubtitle").textContent =
    `${s.title} için Tilos Travel ve Rakipler aylık yolcu seyri`;

  const ctx = document.getElementById("trendChart").getContext("2d");
  if (state.charts.trend) state.charts.trend.destroy();

  const labels = s.monthly.map((m) => m.month);
  const tilosVals = s.monthly.map((m) => m.tilos);
  const rakipVals = s.monthly.map((m) => m.rakip);
  const totalVals = s.monthly.map((m) => m.toplam);

  const gradTilos = ctx.createLinearGradient(0, 0, 0, 310);
  gradTilos.addColorStop(0, "rgba(6, 182, 212, 0.42)");
  gradTilos.addColorStop(1, "rgba(6, 182, 212, 0.0)");

  const gradRakip = ctx.createLinearGradient(0, 0, 0, 310);
  gradRakip.addColorStop(0, "rgba(139, 92, 246, 0.34)");
  gradRakip.addColorStop(1, "rgba(139, 92, 246, 0.0)");

  const isBar = state.trendMode === "bar";

  const datasets = isBar
    ? [
        {
          label: "Tilos Travel",
          data: tilosVals,
          backgroundColor: "rgba(6, 182, 212, 0.85)",
          borderRadius: 6,
          stack: "s1",
        },
        {
          label: "Rakipler",
          data: rakipVals,
          backgroundColor: "rgba(139, 92, 246, 0.72)",
          borderRadius: 6,
          stack: "s1",
        },
      ]
    : [
        {
          label: "Toplam Yolcu",
          data: totalVals,
          borderColor: "rgba(148, 163, 184, 0.55)",
          borderDash: [5, 5],
          borderWidth: 1.8,
          pointRadius: 3,
          pointHoverRadius: 5,
          tension: 0.36,
          fill: false,
        },
        {
          label: "Tilos Travel",
          data: tilosVals,
          borderColor: "#06B6D4",
          backgroundColor: gradTilos,
          borderWidth: 2.8,
          pointBackgroundColor: "#06B6D4",
          pointRadius: 4,
          pointHoverRadius: 6,
          tension: 0.36,
          fill: true,
        },
        {
          label: "Rakipler",
          data: rakipVals,
          borderColor: "#8B5CF6",
          backgroundColor: gradRakip,
          borderWidth: 2.4,
          pointBackgroundColor: "#8B5CF6",
          pointRadius: 3.5,
          pointHoverRadius: 6,
          tension: 0.36,
          fill: true,
        },
      ];

  state.charts.trend = new Chart(ctx, {
    type: isBar ? "bar" : "line",
    data: { labels, datasets },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      interaction: { mode: "index", intersect: false },
      plugins: {
        legend: { position: "top", align: "end", labels: { boxWidth: 12, usePointStyle: true } },
        tooltip: {
          backgroundColor: "#0F172A",
          borderColor: "rgba(56, 189, 248, 0.35)",
          borderWidth: 1,
          padding: 12,
          callbacks: {
            label: (c) => ` ${c.dataset.label}: ${fmt.format(c.parsed.y)} yolcu`,
          },
        },
      },
      scales: {
        x: { grid: { display: false }, stacked: isBar },
        y: {
          stacked: isBar,
          beginAtZero: true,
          ticks: { callback: (v) => (v >= 1000 ? `${Math.round(v / 1000)}K` : v) },
        },
      },
    },
  });
}

function renderShareChart() {
  const s = getScopedData();
  document.getElementById("shareTitle").textContent =
    s.isAll ? "Genel Firma Pazar Payı" : `${s.title} • Firma Dağılımı`;
  document.getElementById("shareSubtitle").textContent =
    `${fmt.format(s.toplam)} toplam yolcu içindeki dağılım`;

  const activeFirms = s.firms.filter((f) => f.toplam > 0);
  const labels = activeFirms.map((f) => f.name);
  const values = activeFirms.map((f) => f.toplam);
  const colors = activeFirms.map((f, idx) => getFirmColor(f.name, idx));

  const ctx = document.getElementById("shareChart").getContext("2d");
  if (state.charts.share) state.charts.share.destroy();

  state.charts.share = new Chart(ctx, {
    type: "doughnut",
    data: {
      labels,
      datasets: [
        {
          data: values,
          backgroundColor: colors,
          borderColor: "#0F172A",
          borderWidth: 2,
          hoverOffset: 6,
        },
      ],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      cutout: "68%",
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: "#0F172A",
          borderColor: "rgba(56, 189, 248, 0.35)",
          borderWidth: 1,
          padding: 10,
          callbacks: {
            label: (c) => {
              const pct = s.toplam ? ((c.parsed / s.toplam) * 100).toFixed(1) : "0.0";
              return ` ${c.label}: ${fmt.format(c.parsed)} (%${pct.replace(".", ",")})`;
            },
          },
        },
      },
    },
  });

  document.getElementById("doughnutCenter").innerHTML = `
    <div class="dc-val">${fmtPct(s.tilosShare)}</div>
    <div class="dc-lbl">Tilos Payı</div>
  `;

  document.getElementById("shareLegend").innerHTML = activeFirms
    .map(
      (f, idx) => `
      <div class="legend-row ${f.is_tilos ? "tilos" : ""}">
        <span class="legend-swatch" style="background:${getFirmColor(f.name, idx)}"></span>
        <span class="legend-name" title="${f.name}">${f.name}</span>
        <span class="legend-num mono">${fmt.format(f.toplam)}</span>
        <span class="legend-pct mono">${fmtPct(f.share)}</span>
      </div>`
    )
    .join("");
}

function renderRouteCompareChart() {
  const routes = [...state.data.routes].sort((a, b) => b.toplam - a.toplam);
  const ctx = document.getElementById("routeCompareChart").getContext("2d");
  if (state.charts.routeCompare) state.charts.routeCompare.destroy();

  state.charts.routeCompare = new Chart(ctx, {
    type: "bar",
    data: {
      labels: routes.map((r) => `${r.display} (${fmtPct(r.tilos_share)})`),
      datasets: [
        {
          label: "Tilos Travel",
          data: routes.map((r) => r.tilos_toplam),
          backgroundColor: "#06B6D4",
          borderRadius: 6,
        },
        {
          label: "Rakipler",
          data: routes.map((r) => r.rakip_toplam),
          backgroundColor: "rgba(139, 92, 246, 0.72)",
          borderRadius: 6,
        },
      ],
    },
    options: {
      indexAxis: "y",
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { position: "top", align: "end", labels: { boxWidth: 12, usePointStyle: true } },
        tooltip: {
          backgroundColor: "#0F172A",
          borderColor: "rgba(56, 189, 248, 0.35)",
          borderWidth: 1,
          callbacks: {
            label: (c) => ` ${c.dataset.label}: ${fmt.format(c.parsed.x)} yolcu`,
          },
        },
      },
      scales: {
        x: {
          stacked: true,
          ticks: { callback: (v) => (v >= 1000 ? `${Math.round(v / 1000)}K` : v) },
        },
        y: { stacked: true, grid: { display: false } },
      },
    },
  });
}

function renderStackedRouteChart() {
  const { routes, monthly_totals } = state.data;
  const ctx = document.getElementById("stackedRouteChart").getContext("2d");
  if (state.charts.stackedRoute) state.charts.stackedRoute.destroy();

  const labels = monthly_totals.map((m) => m.month.slice(0, 3));
  const datasets = routes.map((r) => ({
    label: r.display,
    data: monthly_totals.map((m) => m.by_route[r.id]?.toplam || 0),
    backgroundColor: r.color,
    borderRadius: 4,
  }));

  state.charts.stackedRoute = new Chart(ctx, {
    type: "bar",
    data: { labels, datasets },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { position: "top", align: "end", labels: { boxWidth: 10, usePointStyle: true } },
        tooltip: {
          backgroundColor: "#0F172A",
          borderColor: "rgba(56, 189, 248, 0.35)",
          borderWidth: 1,
          callbacks: {
            label: (c) => ` ${c.dataset.label}: ${fmt.format(c.parsed.y)}`,
          },
        },
      },
      scales: {
        x: { stacked: true, grid: { display: false } },
        y: {
          stacked: true,
          ticks: { callback: (v) => (v >= 1000 ? `${Math.round(v / 1000)}K` : v) },
        },
      },
    },
  });
}

function renderRouteTables() {
  const grid = document.getElementById("routeTablesGrid");
  const routes =
    state.selectedRouteId === "all"
      ? state.data.routes
      : state.data.routes.filter((r) => r.id === state.selectedRouteId);

  grid.innerHTML = routes
    .map((r) => {
      const isWide = routes.length === 1 || r.firms.length >= 5;
      const rowsHtml = r.firms
        .map(
          (f) => `
          <tr class="${f.is_tilos ? "tilos-row" : ""}">
            <td>${f.name}</td>
            <td class="mono">${fmt.format(f.gidis)}</td>
            <td class="mono">${fmt.format(f.gelis)}</td>
            <td class="mono"><strong>${fmt.format(f.toplam)}</strong></td>
            <td>
              <div class="share-bar-cell">
                <span class="mini-bar"><span style="width:${Math.min(100, f.share)}%; background:${f.is_tilos ? "#06B6D4" : "#8B5CF6"}"></span></span>
                <span class="mono">${fmtPct(f.share)}</span>
              </div>
            </td>
          </tr>`
        )
        .join("");

      return `
        <article class="route-card ${isWide ? "wide" : ""}">
          <div class="rc-head">
            <div class="rc-title-wrap">
              <div class="rc-bar" style="background:${r.color}"></div>
              <div>
                <div class="rc-title">${r.display}</div>
                <div class="rc-meta">Genel hacmin ${fmtPct(r.overall_share)}'i • ${r.firms.length} firma</div>
              </div>
            </div>
            <div class="rc-badges">
              <span class="rc-badge">Tilos ${fmtPct(r.tilos_share)}</span>
            </div>
          </div>
          <div class="table-scroll">
            <table class="data-table">
              <thead>
                <tr>
                  <th>Firma</th>
                  <th>Gidiş</th>
                  <th>Geliş</th>
                  <th>Toplam</th>
                  <th>Hat Payı</th>
                </tr>
              </thead>
              <tbody>
                ${rowsHtml}
                <tr class="total-row">
                  <td>HAT TOPLAMI</td>
                  <td class="mono">${fmt.format(r.gidis)}</td>
                  <td class="mono">${fmt.format(r.gelis)}</td>
                  <td class="mono">${fmt.format(r.toplam)}</td>
                  <td class="mono">%100,0</td>
                </tr>
              </tbody>
            </table>
          </div>
        </article>`;
    })
    .join("");
}

function renderMonthlyMatrix() {
  const { routes, monthly_totals, meta } = state.data;
  const maxMonthVal = Math.max(...monthly_totals.map((m) => m.toplam), 1);

  const headCols = routes.map((r) => `<th>${r.display}</th>`).join("");
  const bodyRows = monthly_totals
    .map((m) => {
      const intensity = Math.min(0.28, (m.toplam / maxMonthVal) * 0.28);
      const routeCells = routes
        .map((r) => {
          const v = m.by_route[r.id]?.toplam || 0;
          return `<td class="mono">${v ? fmt.format(v) : '<span style="color:#475569">-</span>'}</td>`;
        })
        .join("");
      return `
        <tr>
          <td><strong>${m.month}</strong></td>
          ${routeCells}
          <td class="mono heat-cell" style="background:rgba(6,182,212,${intensity.toFixed(3)})"><strong>${fmt.format(m.toplam)}</strong></td>
          <td class="mono" style="color:#67E8F9">${fmt.format(m.tilos)}</td>
          <td class="mono">${fmtPct(m.tilos_share)}</td>
        </tr>`;
    })
    .join("");

  const totalRouteCells = routes.map((r) => `<td class="mono">${fmt.format(r.toplam)}</td>`).join("");

  document.getElementById("monthlyMatrixTable").innerHTML = `
    <thead>
      <tr>
        <th>Ay</th>
        ${headCols}
        <th>Ay Toplamı</th>
        <th>Tilos Travel</th>
        <th>Tilos Payı</th>
      </tr>
    </thead>
    <tbody>
      ${bodyRows}
      <tr class="total-row">
        <td>YILLIK TOPLAM</td>
        ${totalRouteCells}
        <td class="mono">${fmt.format(meta.grand_toplam)}</td>
        <td class="mono">${fmt.format(meta.grand_tilos)}</td>
        <td class="mono">${fmtPct(meta.grand_tilos_share)}</td>
      </tr>
    </tbody>`;
}

function renderFirmsOverallTable() {
  const { firms_overall, meta } = state.data;
  const rows = firms_overall
    .map(
      (f, idx) => `
      <tr class="${f.is_tilos ? "tilos-row" : ""}">
        <td>
          <span style="display:inline-block;width:9px;height:9px;border-radius:3px;background:${getFirmColor(f.name, idx)};margin-right:8px;"></span>
          ${f.name}
        </td>
        <td class="mono">${fmt.format(f.gidis)}</td>
        <td class="mono">${fmt.format(f.gelis)}</td>
        <td class="mono"><strong>${fmt.format(f.toplam)}</strong></td>
        <td class="mono">${fmtPct(f.share)}</td>
      </tr>`
    )
    .join("");

  document.getElementById("firmsOverallTable").innerHTML = `
    <thead>
      <tr>
        <th>Firma</th>
        <th>Gidiş</th>
        <th>Geliş</th>
        <th>Toplam</th>
        <th>Pazar Payı</th>
      </tr>
    </thead>
    <tbody>
      ${rows}
      <tr class="total-row">
        <td>GENEL TOPLAM</td>
        <td class="mono">${fmt.format(meta.grand_gidis)}</td>
        <td class="mono">${fmt.format(meta.grand_gelis)}</td>
        <td class="mono">${fmt.format(meta.grand_toplam)}</td>
        <td class="mono">%100,0</td>
      </tr>
    </tbody>`;
}

function renderAuditNotes() {
  const notes = state.data.audit_notes || [];
  document.getElementById("auditCount").textContent = notes.length;
  if (!notes.length) {
    document.getElementById("auditList").innerHTML = `
      <div class="audit-item info">
        <div class="audit-title">✓ Tüm çapraz kontroller temiz</div>
        <div class="audit-detail">12 ayın tamamında üst hat özetleri ile alt firma toplamları %100 uyuşuyor.</div>
      </div>`;
    return;
  }
  document.getElementById("auditList").innerHTML = notes
    .map(
      (n) => `
      <div class="audit-item ${n.severity}">
        <div class="audit-title">${n.severity === "warning" ? "⚠️" : "ℹ️"} ${n.title}</div>
        <div class="audit-detail">${n.detail}</div>
      </div>`
    )
    .join("");
}

function copyMatrixTSV() {
  const { routes, monthly_totals, meta } = state.data;
  const header = ["Ay", ...routes.map((r) => r.display), "Ay Toplamı", "Tilos Travel", "Tilos Payı %"].join("\t");
  const lines = monthly_totals.map((m) =>
    [
      m.month,
      ...routes.map((r) => m.by_route[r.id]?.toplam || 0),
      m.toplam,
      m.tilos,
      `${m.tilos_share.toFixed(1).replace(".", ",")}%`,
    ].join("\t")
  );
  const foot = [
    "YILLIK TOPLAM",
    ...routes.map((r) => r.toplam),
    meta.grand_toplam,
    meta.grand_tilos,
    `${meta.grand_tilos_share.toFixed(1).replace(".", ",")}%`,
  ].join("\t");

  navigator.clipboard.writeText([header, ...lines, foot].join("\n")).then(() => {
    showToast("✓ 12 Aylık matris panoya kopyalandı — doğrudan Excel'e yapıştırabilirsiniz!");
  });
}

// =========================================================================
// RAKİP ANALİZ — BİREBİR EXCEL ÇIKTISI RENDERER
// =========================================================================
function buildExcelTopBlockTable(block) {
  const hl = state.highlightDiff;
  const firmHeaders = block.firms.map((f) => `<th>${f.name}</th>`).join("");

  const cellHtml = (val, oldVal) => {
    const changed = val !== oldVal;
    const delta = val - oldVal;
    const cls = hl && changed ? "xl-changed" : "";
    const deltaTag =
      hl && changed
        ? `<span class="xl-cell-delta">${delta > 0 ? "+" : ""}${fmt.format(delta)}</span>`
        : "";
    return `<td class="mono ${cls}">${fmt.format(val)}${deltaTag}</td>`;
  };

  const gidisCells = block.firms.map((f) => cellHtml(f.gidis, f.old_gidis)).join("");
  const gelisCells = block.firms.map((f) => cellHtml(f.gelis, f.old_gelis)).join("");
  const topCells = block.firms.map((f) => cellHtml(f.toplam, f.old_toplam)).join("");

  return `
    <div class="xl-block-box">
      <div class="xl-table-wrap" style="border:none;border-radius:0;">
        <table class="xl-table">
          <thead>
            <tr>
              <th class="xl-route-col" rowspan="4">${block.label}</th>
              <th class="center">Yön</th>
              ${firmHeaders}
            </tr>
          </thead>
          <tbody>
            <tr>
              <td class="left"><strong>Gidiş</strong></td>
              ${gidisCells}
            </tr>
            <tr>
              <td class="left"><strong>Geliş</strong></td>
              ${gelisCells}
            </tr>
            <tr class="xl-total">
              <td class="left">Toplam</td>
              ${topCells}
            </tr>
          </tbody>
        </table>
      </div>
    </div>`;
}

function renderRakipAnalizExcel() {
  const rd = state.rakipData;
  if (!rd) return;
  const { meta } = rd;

  // 1. Senkronizasyon özet bandı
  const sign = (v) => (v > 0 ? `+${fmt.format(v)}` : fmt.format(v));
  document.getElementById("syncBanner").innerHTML = `
    <div class="sync-stat highlight">
      <div class="sync-stat-lbl">Tilos Travel (12 Ay)</div>
      <div class="sync-stat-val mono">${fmt.format(meta.new_tilos_total)} <span class="delta-badge">${sign(meta.tilos_delta)}</span></div>
      <div class="sync-stat-sub">Eski Rakip Analiz: ${fmt.format(meta.old_tilos_total)}</div>
    </div>
    <div class="sync-stat highlight">
      <div class="sync-stat-lbl">Genel Toplam Yolcu</div>
      <div class="sync-stat-val mono">${fmt.format(meta.new_grand_total)} <span class="delta-badge">${sign(meta.grand_delta)}</span></div>
      <div class="sync-stat-sub">Eski: ${fmt.format(meta.old_grand_total)} • 31. Gün dahil</div>
    </div>
    <div class="sync-stat">
      <div class="sync-stat-lbl">Güncellenen Üst Özet Hücresi</div>
      <div class="sync-stat-val mono">${meta.diff_count} hücre</div>
      <div class="sync-stat-sub">Çeşme–Sakız Gidiş (M9) & Toplam (M11)</div>
    </div>
    <div class="sync-stat">
      <div class="sync-stat-lbl">Korunan Diğer Sekmeler</div>
      <div class="sync-stat-val mono">${meta.preserved_sheets.length} / ${meta.preserved_sheets.length + 1} sekme</div>
      <div class="sync-stat-sub">Yalnızca "Rakip Analiz" yenilendi</div>
    </div>`;

  // 2. Excel sekme şeridi
  const allSheets = [
    ...meta.preserved_sheets.slice(0, 4),
    meta.sheet_name,
    ...meta.preserved_sheets.slice(4),
  ];
  document.getElementById("excelSheetTabs").innerHTML = allSheets
    .map(
      (s) =>
        `<span class="xl-sheet-tab ${s === meta.sheet_name ? "active" : ""}">${s}</span>`
    )
    .join("");

  // 3. A1 Başlık & Liman Notu
  document.getElementById("xlTitleBar").textContent = meta.title;
  document.getElementById("xlDisclaimer").textContent = meta.disclaimer;

  // 4. Üst 5 Hat Özet Blokları (Birebir Excel yerleşimi: [Fethiye, Kuşadası], [Bodrum-Kos, Çeşme], [Bodrum-Leros])
  const byId = Object.fromEntries(rd.top_blocks.map((b) => [b.id, b]));
  document.getElementById("xlTopRow1").innerHTML =
    buildExcelTopBlockTable(byId["fethiye-rodos"]) +
    buildExcelTopBlockTable(byId["kusadasi-samos"]);
  document.getElementById("xlTopRow2").innerHTML =
    buildExcelTopBlockTable(byId["bodrum-kos"]) +
    buildExcelTopBlockTable(byId["cesme-sakiz"]);
  document.getElementById("xlTopRow3").innerHTML =
    buildExcelTopBlockTable(byId["bodrum-leros"]);

  // 5. Günlük Firma Toplamları (1..31. Gün + Toplam)
  const dayHeaders = Array.from({ length: 31 }, (_, i) => `<th>${i + 1}. Gün</th>`).join("");
  document.getElementById("xlDailyBlocks").innerHTML = rd.daily_blocks
    .map((grp) => {
      const rowsHtml = grp.rows
        .map(
          (r) => `
          <tr class="${r.is_tilos ? "xl-tilos" : ""}">
            <td class="left xl-sticky-left">${r.firm}</td>
            ${r.days.map((v) => `<td class="mono">${v ? fmt.format(v) : "-"}</td>`).join("")}
            <td class="mono xl-sticky-right">${fmt.format(r.total)}</td>
          </tr>`
        )
        .join("");
      return `
        <div class="xl-daily-group">
          <div class="xl-table-wrap">
            <table class="xl-table xl-compact">
              <thead>
                <tr>
                  <th class="left xl-sticky-left" style="background:#1f4e78;color:#fff;min-width:145px;">${grp.label}</th>
                  ${dayHeaders}
                  <th class="xl-sticky-right" style="background:#1f4e78;color:#fff;">Toplam</th>
                </tr>
              </thead>
              <tbody>${rowsHtml}</tbody>
            </table>
          </div>
        </div>`;
    })
    .join("");

  // 6. 12 Aylık Firma Bazında Toplam
  const fRows = rd.firms_summary
    .map(
      (f) => `
      <tr class="${f.is_tilos ? "xl-tilos" : ""}">
        <td class="left">${f.name}</td>
        <td class="mono">${fmt.format(f.gidis)}</td>
        <td class="mono">${fmt.format(f.gelis)}</td>
        <td class="mono"><strong>${fmt.format(f.toplam)}</strong></td>
        <td class="mono">${fmtPct(f.share)}</td>
      </tr>`
    )
    .join("");
  document.getElementById("xlFirmsSummaryTable").innerHTML = `
    <thead>
      <tr>
        <th class="left">Firma</th>
        <th>Gidiş Toplam</th>
        <th>Geliş Toplam</th>
        <th>Genel Toplam</th>
        <th>Pay %</th>
      </tr>
    </thead>
    <tbody>${fRows}</tbody>`;

  // 7. Genel Kıyas 2026 Yıllık
  const kRows = rd.genel_kiyas
    .map(
      (k) => `
      <tr class="${k.is_total ? "xl-total" : ""}">
        <td class="left">${k.yon}</td>
        <td class="mono">${fmt.format(k.tilos)}</td>
        <td class="mono">${fmt.format(k.rakip)}</td>
        <td class="mono">${fmt.format(k.fark)}</td>
        <td class="mono"><strong>${fmtPct(k.tilos_share)}</strong></td>
      </tr>`
    )
    .join("");
  document.getElementById("xlGenelKiyasTable").innerHTML = `
    <thead>
      <tr>
        <th class="left">Yön</th>
        <th>Tilos Travel</th>
        <th>Rakipler Toplamı</th>
        <th>Fark (Tilos-Rakip)</th>
        <th>Tilos Pay %</th>
      </tr>
    </thead>
    <tbody>${kRows}</tbody>`;

  // Değişiklik detay listesi
  const diffItems = rd.diffs.length
    ? rd.diffs
        .map(
          (d) =>
            `<li><strong>${d.route} • ${d.firm} (${d.yon} — Hücre ${d.cell}):</strong> ${fmt.format(d.old)} → <strong>${fmt.format(d.new)}</strong> (${d.delta > 0 ? "+" : ""}${fmt.format(d.delta)})</li>`
        )
        .join("")
    : "<li>Üst hat özetlerinde tüm değerler kaynakla birebir uyumlu.</li>";
  document.getElementById("xlDiffDetails").innerHTML = `
    <h4>✓ Eski Rakip Analiz → Yeni Veri Güncelleme Özeti</h4>
    <ul>
      ${diffItems}
      <li><strong>31. Gün Sütunları (AF & AH):</strong> Eski dosyada eksik olan 31. gün verileri 12 aydan toplanarak eksiksiz eklendi.</li>
      <li><strong>12 Aylık Firma Toplamı (Tilos Travel):</strong> ${fmt.format(meta.old_tilos_total)} → <strong>${fmt.format(meta.new_tilos_total)}</strong> (${sign(meta.tilos_delta)})</li>
    </ul>`;

  // 8. 61 Satırlık Sefer Karşılaştırma Tablosu
  renderSeferTable();
}

function renderSeferTable() {
  const rd = state.rakipData;
  if (!rd) return;
  const q = state.seferFilter.trim().toLowerCase();
  const rows = rd.sefer_rows.filter(
    (r) =>
      !q ||
      r.hat.toLowerCase().includes(q) ||
      r.yon.toLowerCase().includes(q) ||
      r.firma.toLowerCase().includes(q)
  );
  const dayHeaders = Array.from({ length: 31 }, (_, i) => `<th>${i + 1}. Gün</th>`).join("");
  const body = rows
    .map(
      (r) => `
      <tr class="${r.firma.toLowerCase().includes("tilos") ? "xl-tilos" : ""}">
        <td class="left">${r.hat}</td>
        <td class="center">${r.yon}</td>
        <td class="left">${r.firma}</td>
        ${r.days.map((v) => `<td class="mono">${v ? fmt.format(v) : "-"}</td>`).join("")}
        <td class="mono xl-sticky-right">${fmt.format(r.total)}</td>
      </tr>`
    )
    .join("");

  document.getElementById("xlSeferTable").innerHTML = `
    <thead>
      <tr>
        <th class="left">Hat</th>
        <th class="center">Yön</th>
        <th class="left">Firma</th>
        ${dayHeaders}
        <th class="xl-sticky-right" style="background:#1f4e78;color:#fff;">31 Gün Toplam</th>
      </tr>
    </thead>
    <tbody>${body}</tbody>`;
}

// Ana sekme geçişleri
document.querySelectorAll("#mainTabs .main-tab").forEach((btn) => {
  btn.addEventListener("click", () => {
    const tab = btn.dataset.tab;
    state.activeTab = tab;
    document.querySelectorAll("#mainTabs .main-tab").forEach((b) => b.classList.remove("active"));
    btn.classList.add("active");
    document.getElementById("viewExcel").classList.toggle("hidden", tab !== "excel");
    document.getElementById("viewDashboard").classList.toggle("hidden", tab !== "dashboard");
    if (tab === "dashboard") {
      // Gizli iken oluşan chart'ları yeniden ölç
      setTimeout(() => {
        Object.values(state.charts).forEach((ch) => ch && ch.resize());
      }, 30);
    }
  });
});

document.getElementById("chkHighlightDiff").addEventListener("change", (e) => {
  state.highlightDiff = e.target.checked;
  renderRakipAnalizExcel();
});

document.getElementById("xlSeferSearch").addEventListener("input", (e) => {
  state.seferFilter = e.target.value;
  renderSeferTable();
});

document.getElementById("btnPrintExcel").addEventListener("click", () => {
  window.print();
});

// Event bindings
document.getElementById("btnUpload").addEventListener("click", () => {
  document.getElementById("excelInput").click();
});

document.getElementById("excelInput").addEventListener("change", (e) => {
  const file = e.target.files?.[0];
  if (file) uploadExcelFile(file);
  e.target.value = "";
});

document.getElementById("btnCopyMatrix").addEventListener("click", copyMatrixTSV);

document.querySelectorAll("#trendModeSwitch .seg-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    document.querySelectorAll("#trendModeSwitch .seg-btn").forEach((b) => b.classList.remove("active"));
    btn.classList.add("active");
    state.trendMode = btn.dataset.mode;
    renderTrendChart();
  });
});

// Global drag & drop Excel yükleme
let dragDepth = 0;
const overlay = document.getElementById("dropOverlay");

window.addEventListener("dragenter", (e) => {
  e.preventDefault();
  dragDepth++;
  overlay.classList.remove("hidden");
});

window.addEventListener("dragover", (e) => e.preventDefault());

window.addEventListener("dragleave", (e) => {
  e.preventDefault();
  dragDepth = Math.max(0, dragDepth - 1);
  if (dragDepth === 0) overlay.classList.add("hidden");
});

window.addEventListener("drop", (e) => {
  e.preventDefault();
  dragDepth = 0;
  overlay.classList.add("hidden");
  const file = e.dataTransfer?.files?.[0];
  if (file) uploadExcelFile(file);
});

// Başlat
fetchReport();
