const FILE_NAME = "PythonMajor.xlsx";
let fullData = [];
let charts = {};

const NUM_COLS = [
  "sleep_min",
  "fitness_min",
  "study_min",
  "coding_min",
  "class_min",
  "classes_attended",
  "other_activities_min",
  "total_tracked_min",
  "free_unaccounted_min",
];

const NUM_LABELS = {
  sleep_min: "Sleep (min)",
  fitness_min: "Fitness (min)",
  study_min: "Study (min)",
  coding_min: "Coding (min)",
  class_min: "Class (min)",
  classes_attended: "Classes Attended",
  other_activities_min: "Other Activities (min)",
  total_tracked_min: "Total Tracked (min)",
  free_unaccounted_min: "Free/Unaccounted (min)",
};

// 1. Directly fetch PythonMajor.xlsx from the same directory on page load
async function loadExcelDirectly() {
  try {
    const response = await fetch(`./${FILE_NAME}`);
    if (!response.ok) {
      throw new Error(`HTTP ${response.status} — Could not find ${FILE_NAME}`);
    }
    const arrayBuffer = await response.arrayBuffer();
    processWorkbook(arrayBuffer, FILE_NAME);
  } catch (err) {
    console.error("Error loading workbook:", err);
    document.getElementById("dashboardSubtitle").textContent =
      `Failed to load ${FILE_NAME}. Ensure it is in the root folder alongside index.html.`;
  }
}

// 2. Day Type filter listener
document.getElementById("dayTypeFilter").addEventListener("change", (e) => {
  const val = e.target.value;
  const filtered =
    val === "ALL" ? fullData : fullData.filter((r) => r.day_type === val);
  renderAll(filtered);
});

// Standardize column names identically to the Python script
function cleanColName(c) {
  return String(c)
    .trim()
    .toLowerCase()
    .replace(/\s+/g, "_")
    .replace(/\//g, "_")
    .replace(/'/g, "")
    .replace(/\(/g, "")
    .replace(/\)/g, "");
}

// 3. Parse workbook, select 'Daily Log', extract metadata & clean rows
function processWorkbook(arrayBuffer, fileName) {
  const workbook = XLSX.read(arrayBuffer, { type: "array", cellDates: true });

  const targetSheet =
    workbook.SheetNames.find((n) => n.trim().toLowerCase() === "daily log") ||
    workbook.SheetNames[0];

  const sheet = workbook.Sheets[targetSheet];
  const rows2D = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: "",
    raw: false,
  });

  // Locate header row containing 'Date'
  let headerRowIdx = 0;
  for (let i = 0; i < Math.min(15, rows2D.length); i++) {
    if (rows2D[i].some((cell) => String(cell).trim() === "Date")) {
      headerRowIdx = i;
      break;
    }
  }

  // Extract metadata (Name / Reg No) directly from inside the file
  extractMetadata(workbook, rows2D.slice(0, headerRowIdx), fileName, targetSheet);

  const rawHeaders = rows2D[headerRowIdx];
  const stdHeaders = rawHeaders.map((h, idx) =>
    String(h).trim() ? cleanColName(h) : `col_${idx}`
  );

  // Build cleaned records (drop blank separator rows where Date is empty)
  const seen = new Set();
  const cleaned = [];

  for (let i = headerRowIdx + 1; i < rows2D.length; i++) {
    const rowArr = rows2D[i];
    const obj = {};
    stdHeaders.forEach((col, idx) => {
      obj[col] = rowArr[idx] !== undefined ? String(rowArr[idx]).trim() : "";
    });

    if (!obj.date) continue;

    const sig = JSON.stringify(obj);
    if (seen.has(sig)) continue;
    seen.add(sig);

    NUM_COLS.forEach((col) => {
      const n = parseFloat(obj[col]);
      obj[col] = isNaN(n) ? 0 : n;
    });

    ["days_feeling", "satisfaction_level", "energy_level"].forEach((col) => {
      obj[col] = obj[col] ? String(obj[col]).trim() : "Neutral";
    });

    obj.day_type = obj.classes_attended > 0 ? "Class Day" : "No-Class Day";
    cleaned.push(obj);
  }

  fullData = cleaned;
  renderAll(fullData);
}

function extractMetadata(workbook, topRows, fileName, sheetName) {
  let lines = topRows
    .map((r) => r.map((c) => String(c).trim()).filter(Boolean).join(" — "))
    .filter((l) => l && !l.toLowerCase().startsWith("my data"));

  // Check secondary sheets (e.g., Profile / Student Info) if top rows don't contain name/ID
  if (!lines.length && workbook.SheetNames.length > 1) {
    for (const sName of workbook.SheetNames) {
      if (sName === sheetName) continue;
      const sRows = XLSX.utils.sheet_to_json(workbook.Sheets[sName], {
        header: 1,
        defval: "",
      });
      sRows.slice(0, 10).forEach((r) => {
        const joined = r.map((c) => String(c).trim()).filter(Boolean).join(" — ");
        if (joined) lines.push(joined);
      });
    }
  }

  const profileLine = lines.find((l) =>
    /(name|student|reg|id|\d{7,8})/i.test(l)
  );

  if (profileLine) {
    document.getElementById("dashboardTitle").textContent =
      `Daily Activity Dashboard — ${profileLine}`;
  }
  document.getElementById("dashboardSubtitle").textContent =
    `Sheet: "${sheetName}" | Source: ${fileName} (${workbook.SheetNames.length} sheets)`;
}

// ==========================================
// STATISTICAL HELPERS
// ==========================================
function quantile(sortedArr, q) {
  if (!sortedArr.length) return 0;
  const pos = (sortedArr.length - 1) * q;
  const base = Math.floor(pos);
  const rest = pos - base;
  return sortedArr[base + 1] !== undefined
    ? sortedArr[base] + rest * (sortedArr[base + 1] - sortedArr[base])
    : sortedArr[base];
}

function computeStats(arr) {
  const n = arr.length;
  if (!n) return { count: 0, mean: 0, median: 0, std: 0, min: 0, q25: 0, q50: 0, q75: 0, max: 0, outliers: 0 };
  const sorted = [...arr].sort((a, b) => a - b);
  const mean = arr.reduce((a, b) => a + b, 0) / n;
  const variance =
    n > 1 ? arr.reduce((acc, v) => acc + Math.pow(v - mean, 2), 0) / (n - 1) : 0;
  const std = Math.sqrt(variance);
  const q25 = quantile(sorted, 0.25);
  const median = quantile(sorted, 0.5);
  const q75 = quantile(sorted, 0.75);
  const iqr = q75 - q25;
  const low = q25 - 1.5 * iqr;
  const high = q75 + 1.5 * iqr;
  const outliers = arr.filter((v) => v < low || v > high).length;

  return {
    count: n,
    mean,
    median,
    std,
    min: sorted[0],
    q25,
    q50: median,
    q75,
    max: sorted[n - 1],
    outliers,
  };
}

function pearsonCorrelation(x, y) {
  const n = x.length;
  if (n < 2) return 0;
  const meanX = x.reduce((a, b) => a + b, 0) / n;
  const meanY = y.reduce((a, b) => a + b, 0) / n;
  let num = 0, denX = 0, denY = 0;
  for (let i = 0; i < n; i++) {
    const dx = x[i] - meanX;
    const dy = y[i] - meanY;
    num += dx * dy;
    denX += dx * dx;
    denY += dy * dy;
  }
  const den = Math.sqrt(denX * denY);
  return den === 0 ? 0 : num / den;
}

function destroyChart(id) {
  if (charts[id]) charts[id].destroy();
}

// ==========================================
// MASTER RENDER PIPELINE
// ==========================================
function renderAll(data) {
  updateKPIs(data);
  renderChart1Histogram(data);
  renderChart2Bar(data);
  renderChart3Spread(data);
  renderChart4Scatter(data);
  renderChart5Heatmap(data);
  renderChart6Countplot(data);
  renderStatsTable(data);
  renderGroupedTable(fullData);
  renderDataTable(data);
}

function updateKPIs(data) {
  const avg = (col) =>
    data.length
      ? (data.reduce((s, r) => s + r[col], 0) / data.length).toFixed(1)
      : "0";

  document.getElementById("kpiDays").textContent = data.length;
  document.getElementById("kpiSleep").textContent = avg("sleep_min");
  document.getElementById("kpiStudy").textContent = avg("study_min");
  document.getElementById("kpiCoding").textContent = avg("coding_min");
  document.getElementById("kpiFitness").textContent = avg("fitness_min");
  document.getElementById("kpiTracked").textContent = avg("total_tracked_min");
}

// Chart 1: Histogram of Daily Study Minutes (10 bins)
function renderChart1Histogram(data) {
  destroyChart("chart1");
  const vals = data.map((r) => r.study_min);
  if (!vals.length) return;

  const min = Math.min(...vals);
  const max = Math.max(...vals);
  const binCount = 10;
  const step = max === min ? 10 : (max - min) / binCount;
  const counts = new Array(binCount).fill(0);
  const labels = [];

  for (let i = 0; i < binCount; i++) {
    const start = min + i * step;
    const end = start + step;
    labels.push(`${Math.round(start)}-${Math.round(end)}`);
  }

  vals.forEach((v) => {
    let idx = Math.floor((v - min) / step);
    if (idx >= binCount) idx = binCount - 1;
    if (idx < 0) idx = 0;
    counts[idx]++;
  });

  charts["chart1"] = new Chart(document.getElementById("chart1Histogram"), {
    type: "bar",
    data: {
      labels,
      datasets: [
        {
          label: "Number of Days",
          data: counts,
          backgroundColor: "#4682b4",
          borderColor: "#1e293b",
          borderWidth: 1,
          barPercentage: 0.98,
          categoryPercentage: 0.98,
        },
      ],
    },
    options: {
      responsive: true,
      plugins: { legend: { labels: { color: "#e2e8f0" } } },
      scales: {
        x: {
          title: { display: true, text: "Study Duration (minutes)", color: "#94a3b8" },
          ticks: { color: "#94a3b8" },
          grid: { color: "#334155" },
        },
        y: {
          title: { display: true, text: "Number of Days", color: "#94a3b8" },
          ticks: { color: "#94a3b8", precision: 0 },
          grid: { color: "#334155" },
        },
      },
    },
  });
}

// Chart 2: Average Daily Activity Minutes: Class Days vs. No-Class Days
function renderChart2Bar(data) {
  destroyChart("chart2");
  const acts = ["sleep_min", "fitness_min", "study_min", "coding_min", "other_activities_min"];
  const actLabels = ["Sleep", "Fitness", "Study", "Coding", "Other Activities"];

  const meanFor = (dayType, col) => {
    const subset = data.filter((r) => r.day_type === dayType);
    return subset.length
      ? +(subset.reduce((s, r) => s + r[col], 0) / subset.length).toFixed(2)
      : 0;
  };

  charts["chart2"] = new Chart(document.getElementById("chart2Bar"), {
    type: "bar",
    data: {
      labels: actLabels,
      datasets: [
        {
          label: "Class Day",
          data: acts.map((c) => meanFor("Class Day", c)),
          backgroundColor: "#66c2a5",
        },
        {
          label: "No-Class Day",
          data: acts.map((c) => meanFor("No-Class Day", c)),
          backgroundColor: "#fc8d62",
        },
      ],
    },
    options: {
      responsive: true,
      plugins: { legend: { labels: { color: "#e2e8f0" } } },
      scales: {
        x: { ticks: { color: "#94a3b8" }, grid: { color: "#334155" } },
        y: {
          title: { display: true, text: "Average Duration (minutes)", color: "#94a3b8" },
          ticks: { color: "#94a3b8" },
          grid: { color: "#334155" },
        },
      },
    },
  });
}

// Chart 3: Duration Spread & Quartiles Across Activities
function renderChart3Spread(data) {
  destroyChart("chart3");
  const cols = ["sleep_min", "fitness_min", "study_min", "coding_min", "class_min", "other_activities_min"];
  const labels = ["Sleep", "Fitness", "Study", "Coding", "Class", "Other"];
  const stats = cols.map((c) => computeStats(data.map((r) => r[c])));

  charts["chart3"] = new Chart(document.getElementById("chart3Spread"), {
    type: "bar",
    data: {
      labels,
      datasets: [
        {
          label: "IQR Box (Q1 to Q3)",
          data: stats.map((s) => [s.q25, s.q75]),
          backgroundColor: "rgba(56, 189, 248, 0.7)",
          borderColor: "#38bdf8",
          borderWidth: 2,
          barThickness: 28,
        },
        {
          type: "line",
          label: "Median (50%)",
          data: stats.map((s) => s.median),
          borderColor: "#fbbf24",
          backgroundColor: "#fbbf24",
          pointRadius: 6,
          showLine: false,
        },
        {
          type: "line",
          label: "Max",
          data: stats.map((s) => s.max),
          borderColor: "#f87171",
          backgroundColor: "#f87171",
          pointStyle: "triangle",
          pointRadius: 6,
          showLine: false,
        },
      ],
    },
    options: {
      responsive: true,
      plugins: { legend: { labels: { color: "#e2e8f0" } } },
      scales: {
        x: { ticks: { color: "#94a3b8" }, grid: { color: "#334155" } },
        y: {
          title: { display: true, text: "Duration (minutes)", color: "#94a3b8" },
          ticks: { color: "#94a3b8" },
          grid: { color: "#334155" },
        },
      },
    },
  });
}

// Chart 4: Scatterplot of Study vs. Coding Minutes by Energy Level
function renderChart4Scatter(data) {
  destroyChart("chart4");
  const levels = [...new Set(data.map((r) => r.energy_level))];
  const palette = ["#e41a1c", "#377eb8", "#4daf4a", "#984ea3", "#ff7f00"];

  const datasets = levels.map((lvl, idx) => ({
    label: lvl,
    data: data
      .filter((r) => r.energy_level === lvl)
      .map((r) => ({ x: r.study_min, y: r.coding_min, dayType: r.day_type })),
    backgroundColor: palette[idx % palette.length],
    pointRadius: 6,
  }));

  charts["chart4"] = new Chart(document.getElementById("chart4Scatter"), {
    type: "scatter",
    data: { datasets },
    options: {
      responsive: true,
      plugins: {
        legend: { labels: { color: "#e2e8f0" } },
        tooltip: {
          callbacks: {
            label: (ctx) =>
              `${ctx.dataset.label} (${ctx.raw.dayType}): Study ${ctx.raw.x}m, Coding ${ctx.raw.y}m`,
          },
        },
      },
      scales: {
        x: {
          title: { display: true, text: "Study Duration (minutes)", color: "#94a3b8" },
          ticks: { color: "#94a3b8" },
          grid: { color: "#334155" },
        },
        y: {
          title: { display: true, text: "Coding Duration (minutes)", color: "#94a3b8" },
          ticks: { color: "#94a3b8" },
          grid: { color: "#334155" },
        },
      },
    },
  });
}

// Chart 5: Correlation Heatmap of Daily Time Allocation
function renderChart5Heatmap(data) {
  const corrCols = [
    "sleep_min",
    "fitness_min",
    "study_min",
    "coding_min",
    "class_min",
    "other_activities_min",
    "free_unaccounted_min",
  ];
  const labels = ["Sleep", "Fitness", "Study", "Coding", "Class", "Other", "Free Time"];

  const getColor = (r) => {
    if (r >= 0) {
      const alpha = Math.min(0.85, Math.abs(r) * 0.85 + 0.1);
      return `rgba(239, 68, 68, ${alpha.toFixed(2)})`;
    } else {
      const alpha = Math.min(0.85, Math.abs(r) * 0.85 + 0.1);
      return `rgba(59, 130, 246, ${alpha.toFixed(2)})`;
    }
  };

  let html = `<table class="heatmap-table"><thead><tr><th></th>`;
  labels.forEach((l) => (html += `<th>${l}</th>`));
  html += `</tr></thead><tbody>`;

  corrCols.forEach((rowCol, i) => {
    html += `<tr><th>${labels[i]}</th>`;
    const x = data.map((d) => d[rowCol]);
    corrCols.forEach((colCol) => {
      const y = data.map((d) => d[colCol]);
      const r = pearsonCorrelation(x, y);
      html += `<td style="background:${getColor(r)};color:#fff;">${r.toFixed(2)}</td>`;
    });
    html += `</tr>`;
  });

  html += `</tbody></table>`;
  document.getElementById("heatmapContainer").innerHTML = html;
}

// Chart 6: Countplot of Days by Feeling and Satisfaction Level
function renderChart6Countplot(data) {
  destroyChart("chart6");
  const order = ["Excellent", "Good", "Neutral"];
  const satLevels = [...new Set(data.map((r) => r.satisfaction_level))];
  const colors = ["#440154", "#21918c", "#fde725", "#3b528b"];

  const datasets = satLevels.map((sat, idx) => ({
    label: sat,
    data: order.map(
      (feel) =>
        data.filter((r) => r.days_feeling === feel && r.satisfaction_level === sat)
          .length
    ),
    backgroundColor: colors[idx % colors.length],
  }));

  charts["chart6"] = new Chart(document.getElementById("chart6Countplot"), {
    type: "bar",
    data: { labels: order, datasets },
    options: {
      responsive: true,
      plugins: { legend: { labels: { color: "#e2e8f0" } } },
      scales: {
        x: {
          title: { display: true, text: "Day's Feeling", color: "#94a3b8" },
          ticks: { color: "#94a3b8" },
          grid: { color: "#334155" },
        },
        y: {
          title: { display: true, text: "Number of Days", color: "#94a3b8" },
          ticks: { color: "#94a3b8", precision: 0 },
          grid: { color: "#334155" },
        },
      },
    },
  });
}

// ==========================================
// TABLES (DESCRIPTIVE STATS, GROUPED & LOG)
// ==========================================
function renderStatsTable(data) {
  const thead = document.querySelector("#statsTable thead");
  const tbody = document.querySelector("#statsTable tbody");
  thead.innerHTML = `<tr>
    <th>Metric</th><th>Count</th><th>Mean</th><th>Median</th><th>Std</th>
    <th>Min</th><th>25%</th><th>50%</th><th>75%</th><th>Max</th><th>IQR Outliers</th>
  </tr>`;

  tbody.innerHTML = NUM_COLS.map((col) => {
    const s = computeStats(data.map((r) => r[col]));
    return `<tr>
      <td><strong>${NUM_LABELS[col]}</strong></td>
      <td>${s.count}</td>
      <td>${s.mean.toFixed(2)}</td>
      <td>${s.median.toFixed(2)}</td>
      <td>${s.std.toFixed(2)}</td>
      <td>${s.min.toFixed(2)}</td>
      <td>${s.q25.toFixed(2)}</td>
      <td>${s.q50.toFixed(2)}</td>
      <td>${s.q75.toFixed(2)}</td>
      <td>${s.max.toFixed(2)}</td>
      <td>${s.outliers}</td>
    </tr>`;
  }).join("");
}

function renderGroupedTable(data) {
  const thead = document.querySelector("#groupedTable thead");
  const tbody = document.querySelector("#groupedTable tbody");
  const cols = ["sleep_min", "fitness_min", "study_min", "coding_min", "class_min", "other_activities_min"];

  thead.innerHTML = `<tr>
    <th>Day Type</th><th>Days</th><th>Sleep Avg</th><th>Fitness Avg</th>
    <th>Study Avg</th><th>Coding Avg</th><th>Class Avg</th><th>Other Avg</th>
  </tr>`;

  const types = ["Class Day", "No-Class Day"];
  tbody.innerHTML = types
    .map((t) => {
      const sub = data.filter((r) => r.day_type === t);
      const avgs = cols.map((c) =>
        sub.length ? (sub.reduce((s, r) => s + r[c], 0) / sub.length).toFixed(2) : "0.00"
      );
      return `<tr><td><strong>${t}</strong></td><td>${sub.length}</td>${avgs
        .map((v) => `<td>${v}</td>`)
        .join("")}</tr>`;
    })
    .join("");
}

function renderDataTable(data) {
  const thead = document.querySelector("#dataTable thead");
  const tbody = document.querySelector("#dataTable tbody");
  thead.innerHTML = "";
  tbody.innerHTML = "";
  if (!data.length) return;

  const cols = Object.keys(data[0]).filter((c) => !c.startsWith("col_"));
  thead.innerHTML = `<tr>${cols.map((c) => `<th>${c}</th>`).join("")}</tr>`;
  tbody.innerHTML = data
    .map(
      (row) =>
        `<tr>${cols.map((c) => `<td>${row[c] ?? ""}</td>`).join("")}</tr>`
    )
    .join("");
}

loadExcelDirectly();