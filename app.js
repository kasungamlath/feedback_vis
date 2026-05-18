const RATING_PREFIX = {
  q1: "Q1.",
  q3: "Q3.",
  q5: "Q5.",
  q6: "Q6.",
  q8: "Q8."
};

const COMMENT_PREFIX = {
  positive: "Q7.",
  improve: "Q9."
};

const THEME_COLORS = [
  "rgba(14, 116, 144, 0.8)",
  "rgba(217, 119, 6, 0.8)",
  "rgba(15, 118, 110, 0.8)",
  "rgba(190, 24, 93, 0.8)",
  "rgba(124, 58, 237, 0.8)"
];

const METRIC_DEFS = [
  { id: "q1", label: "Q1 Knowledge", prefix: RATING_PREFIX.q1, color: "rgba(13, 148, 136, 1)" },
  { id: "q3", label: "Q3 Clarity", prefix: RATING_PREFIX.q3, color: "rgba(22, 101, 52, 1)" },
  { id: "q5", label: "Q5 Availability", prefix: RATING_PREFIX.q5, color: "rgba(14, 116, 144, 1)" },
  { id: "q6", label: "Q6 Approachability", prefix: RATING_PREFIX.q6, color: "rgba(217, 119, 6, 1)" },
  { id: "q8", label: "Q8 Recommend", prefix: RATING_PREFIX.q8, color: "rgba(190, 24, 93, 1)" }
];

const STOP_WORDS = new Set([
  "the", "and", "for", "that", "this", "with", "very", "good", "more", "are", "was", "you", "your", "have",
  "has", "but", "can", "not", "nil", "na", "none", "its", "from", "all", "too", "able", "his", "her", "him",
  "she", "he", "would", "just", "really", "also", "when", "they", "their", "there", "about", "because", "out",
  "outside", "class", "classes", "lecture", "lectures", "instructor", "course", "students", "student", "recommend",
  "improve", "improvement", "suggestion", "suggestions"
]);

const IMPROVEMENT_STOP_WORDS = new Set([
  "could", "maybe", "perhaps", "might", "would", "should", "please", "more"
]);

let rows = [];
let charts = {
  historical: null,
  question: null,
  course: null,
  distribution: null,
  q7Theme: null,
  improvementTheme: null,
  sentimentRatio: null
};

const elements = {
  uploadInput: document.getElementById("uploadInput"),
  loadUploadBtn: document.getElementById("loadUploadBtn"),
  uploadStatus: document.getElementById("uploadStatus"),
  dashboardContent: document.getElementById("dashboardContent"),
  termFilter: document.getElementById("termFilter"),
  courseFilter: document.getElementById("courseFilter"),
  groupFilter: document.getElementById("groupFilter"),
  kpiGrid: document.getElementById("kpiGrid"),
  termQuestionHeatmap: document.getElementById("termQuestionHeatmap"),
  positiveWords: document.getElementById("positiveWords"),
  improvementWords: document.getElementById("improvementWords"),
  commentsList: document.getElementById("commentsList"),
  commentTypeFilter: document.getElementById("commentTypeFilter"),
  commentSearch: document.getElementById("commentSearch")
};

init().catch((error) => {
  console.error(error);
  document.body.innerHTML = `<main class=\"app-shell\"><section class=\"panel\" style=\"padding:1rem\">Unable to load feedback files. Make sure you are serving this folder through a local web server.</section></main>`;
});

async function init() {
  [elements.termFilter, elements.courseFilter, elements.groupFilter].forEach((el) => {
    el.addEventListener("change", render);
  });
  elements.commentTypeFilter.addEventListener("change", render);
  elements.commentSearch.addEventListener("input", render);
  elements.loadUploadBtn.addEventListener("click", handleUpload);
  elements.uploadInput.addEventListener("change", updateUploadSelectionStatus);

  hydrateSelect(elements.termFilter, ["All"]);
  hydrateSelect(elements.courseFilter, ["All"]);
  hydrateSelect(elements.groupFilter, ["All"]);
  setFilterControlsEnabled(false);
  setDashboardVisibility(false);
}

async function loadWorkbookRows(file) {
  const data = await file.arrayBuffer();
  const workbook = XLSX.read(data, { type: "array" });
  const firstSheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[firstSheetName];
  const jsonRows = XLSX.utils.sheet_to_json(sheet, { defval: null });

  const meta = parseMetaFromFileName(file.name);
  return jsonRows.map((row) => ({ ...row, ...meta, sourceFile: file.name }));
}

function updateUploadSelectionStatus() {
  const count = elements.uploadInput.files ? elements.uploadInput.files.length : 0;
  elements.uploadStatus.textContent = count
    ? `${count} file(s) selected. Click \"Load Uploaded Files\" to visualize.`
    : "No files selected.";
}

async function handleUpload() {
  const selectedFiles = Array.from(elements.uploadInput.files || []).filter((file) => /\.xlsx$/i.test(file.name));

  if (!selectedFiles.length) {
    elements.uploadStatus.textContent = "Please select one or more .xlsx files.";
    return;
  }

  elements.loadUploadBtn.disabled = true;
  elements.uploadStatus.textContent = "Loading uploaded files...";

  try {
    const workbooks = await Promise.all(selectedFiles.map(loadWorkbookRows));
    rows = workbooks.flat();

    if (!rows.length) {
      setDashboardVisibility(false);
      setFilterControlsEnabled(false);
      elements.uploadStatus.textContent = "Uploaded files were read, but no response rows were found.";
      return;
    }

    const filters = buildFilterValues(rows);
    hydrateSelect(elements.termFilter, ["All", ...filters.terms]);
    hydrateSelect(elements.courseFilter, ["All", ...filters.courses]);
    hydrateSelect(elements.groupFilter, ["All", ...filters.groups]);
    elements.commentTypeFilter.value = "All";
    elements.commentSearch.value = "";
    setFilterControlsEnabled(true);
    setDashboardVisibility(true);

    elements.uploadStatus.textContent = `Loaded ${selectedFiles.length} file(s), ${rows.length} response row(s).`;
    render();
  } catch (error) {
    console.error(error);
    rows = [];
    setDashboardVisibility(false);
    setFilterControlsEnabled(false);
    elements.uploadStatus.textContent = "Failed to parse one or more files. Please check the Excel format.";
  } finally {
    elements.loadUploadBtn.disabled = false;
  }
}

function setFilterControlsEnabled(enabled) {
  [elements.termFilter, elements.courseFilter, elements.groupFilter, elements.commentTypeFilter, elements.commentSearch].forEach(
    (el) => {
      el.disabled = !enabled;
    }
  );
}

function setDashboardVisibility(visible) {
  elements.dashboardContent.classList.toggle("hidden", !visible);
}

function parseMetaFromFileName(name) {
  const clean = name.replace(" (responses)", "").replace("_responses", "");

  const termMatch = clean.match(/AY\d{4}-\d{2}Term[ _]?\d/i);
  const courseMatch = clean.match(/(IS\d+|CS\d+|SE\d+|COR-IS\d+)/i);
  const groupMatch = clean.match(/_G(\d+)|\sG(\d+)/i);

  return {
    term: termMatch ? termMatch[0].replace("_", " ") : "Unknown",
    course: courseMatch ? courseMatch[0].toUpperCase() : "Unknown",
    group: groupMatch ? `G${groupMatch[1] || groupMatch[2]}` : "Unknown"
  };
}

function buildFilterValues(dataset) {
  const terms = uniqueSorted(dataset.map((r) => r.term));
  const courses = uniqueSorted(dataset.map((r) => r.course));
  const groups = uniqueSorted(dataset.map((r) => r.group));
  return { terms, courses, groups };
}

function uniqueSorted(arr) {
  return [...new Set(arr.filter(Boolean))].sort((a, b) => a.localeCompare(b));
}

function hydrateSelect(select, values) {
  select.innerHTML = values.map((value) => `<option value=\"${value}\">${value}</option>`).join("");
}

function getActiveRows() {
  const term = elements.termFilter.value;
  const course = elements.courseFilter.value;
  const group = elements.groupFilter.value;

  return rows.filter((row) => {
    const okTerm = term === "All" || row.term === term;
    const okCourse = course === "All" || row.course === course;
    const okGroup = group === "All" || row.group === group;
    return okTerm && okCourse && okGroup;
  });
}

function getHistoricalRows() {
  const course = elements.courseFilter.value;
  const group = elements.groupFilter.value;

  return rows.filter((row) => {
    const okCourse = course === "All" || row.course === course;
    const okGroup = group === "All" || row.group === group;
    return okCourse && okGroup;
  });
}

function parseRating(value) {
  if (typeof value === "number") {
    return value;
  }
  if (typeof value !== "string") {
    return null;
  }
  const trimmed = value.trim();
  if (!trimmed || /^na$/i.test(trimmed)) {
    return null;
  }
  const match = trimmed.match(/\d+(\.\d+)?/);
  return match ? Number(match[0]) : null;
}

function valueByPrefix(row, prefix) {
  const key = Object.keys(row).find((k) => typeof k === "string" && k.trim().startsWith(prefix));
  return key ? row[key] : null;
}

function average(values) {
  const valid = values.filter((v) => Number.isFinite(v));
  if (!valid.length) {
    return null;
  }
  return valid.reduce((sum, value) => sum + value, 0) / valid.length;
}

function termSortKey(termLabel) {
  const match = String(termLabel).match(/AY(\d{4})-(\d{2})Term\s?(\d+)/i);
  if (!match) {
    return Number.MAX_SAFE_INTEGER;
  }
  const year = Number(match[1]);
  const termNo = Number(match[3]);
  return year * 10 + termNo;
}

function render() {
  const historicalRows = getHistoricalRows();
  renderHistoricalChart(historicalRows);
  renderTermQuestionHeatmap(historicalRows);
  renderTextThemeCharts(historicalRows);
  renderSentimentRatioChart(historicalRows);

  const filteredRows = getActiveRows();

  renderKpis(filteredRows);
  renderQuestionChart(filteredRows);
  renderCourseChart(filteredRows);
  renderDistributionChart(filteredRows);
  renderWords(filteredRows);
  renderComments(filteredRows);
}

function renderHistoricalChart(dataset) {
  const byTerm = new Map();
  for (const row of dataset) {
    if (!byTerm.has(row.term)) {
      byTerm.set(row.term, []);
    }
    byTerm.get(row.term).push(row);
  }

  const terms = [...byTerm.keys()].sort((a, b) => termSortKey(a) - termSortKey(b));
  const rawSeries = METRIC_DEFS.map((metric) => ({
    label: metric.label,
    values: terms.map((term) => {
      const termRows = byTerm.get(term) || [];
      return average(termRows.map((r) => parseRating(valueByPrefix(r, metric.prefix))));
    }),
    color: metric.color
  }));

  const overallAverage = terms.map((_, index) => {
    const pointValues = rawSeries
      .map((series) => series.values[index])
      .filter((value) => Number.isFinite(value));
    return average(pointValues);
  });

  const datasets = rawSeries.map((series) => ({
    label: series.label,
    data: series.values,
    borderColor: series.color,
    backgroundColor: series.color,
    tension: 0.26,
    pointRadius: 3,
    pointHoverRadius: 5,
    spanGaps: true
  }));

  datasets.push({
    label: "Overall Average",
    data: overallAverage,
    borderColor: "rgba(21, 37, 37, 0.95)",
    backgroundColor: "rgba(21, 37, 37, 0.95)",
    borderDash: [6, 4],
    borderWidth: 2,
    tension: 0.26,
    pointRadius: 3,
    pointHoverRadius: 5,
    spanGaps: true
  });

  const allValues = [...rawSeries.flatMap((series) => series.values), ...overallAverage].filter((value) => Number.isFinite(value));
  const minValue = allValues.length ? Math.min(...allValues) : 0;
  const maxValue = allValues.length ? Math.max(...allValues) : 7;
  const paddedMin = Math.max(0, minValue - 0.2);
  const paddedMax = Math.min(7, maxValue + 0.2);
  const yMin = Math.floor(paddedMin * 10) / 10;
  const yMax = Math.ceil(paddedMax * 10) / 10;

  if (charts.historical) {
    charts.historical.destroy();
  }

  charts.historical = new Chart(document.getElementById("historicalChart"), {
    type: "line",
    data: {
      labels: terms,
      datasets
    },
    options: {
      responsive: true,
      scales: {
        y: {
          min: yMin,
          max: yMax
        }
      },
      plugins: {
        legend: {
          position: "bottom"
        }
      }
    }
  });
}

function renderTermQuestionHeatmap(dataset) {
  const byTerm = new Map();
  for (const row of dataset) {
    if (!byTerm.has(row.term)) {
      byTerm.set(row.term, []);
    }
    byTerm.get(row.term).push(row);
  }

  const terms = [...byTerm.keys()].sort((a, b) => termSortKey(a) - termSortKey(b));
  if (!terms.length) {
    elements.termQuestionHeatmap.innerHTML = "<p>No data for current filters.</p>";
    return;
  }

  const header = `<tr><th>Term</th>${METRIC_DEFS.map((m) => `<th>${m.label}</th>`).join("")}</tr>`;
  const rowsHtml = terms
    .map((term) => {
      const termRows = byTerm.get(term) || [];
      const cells = METRIC_DEFS.map((metric) => {
        const val = average(termRows.map((r) => parseRating(valueByPrefix(r, metric.prefix))));
        if (!Number.isFinite(val)) {
          return `<td title="No data">-</td>`;
        }
        return `<td style="background:${scoreColor(val)}" title="${val.toFixed(2)}">${val.toFixed(2)}</td>`;
      }).join("");
      return `<tr><td>${term}</td>${cells}</tr>`;
    })
    .join("");

  elements.termQuestionHeatmap.innerHTML = `<table class="heatmap-table"><thead>${header}</thead><tbody>${rowsHtml}</tbody></table>`;
}

function scoreColor(value) {
  const ratio = Math.max(0, Math.min(1, (value - 1) / 6));
  const hue = Math.round(10 + ratio * 130);
  return `hsla(${hue}, 72%, 78%, 0.9)`;
}

function renderDistributionChart(dataset) {
  const labels = METRIC_DEFS.map((m) => m.label);
  const bins = [1, 2, 3, 4, 5, 6, 7];
  const binColors = [
    "rgba(153, 27, 27, 0.75)",
    "rgba(194, 65, 12, 0.75)",
    "rgba(217, 119, 6, 0.75)",
    "rgba(161, 98, 7, 0.75)",
    "rgba(74, 124, 31, 0.75)",
    "rgba(14, 116, 144, 0.75)",
    "rgba(15, 118, 110, 0.75)"
  ];

  const matrix = METRIC_DEFS.map((metric) => {
    const values = dataset.map((row) => parseRating(valueByPrefix(row, metric.prefix))).filter((v) => Number.isFinite(v));
    const count = values.length || 1;
    const rowBins = bins.map(() => 0);
    for (const val of values) {
      const idx = Math.max(0, Math.min(6, Math.round(val) - 1));
      rowBins[idx] += 1;
    }
    return rowBins.map((c) => (c / count) * 100);
  });

  const datasets = bins.map((bin, binIndex) => ({
    label: `Rating ${bin}`,
    data: matrix.map((row) => row[binIndex]),
    backgroundColor: binColors[binIndex],
    borderColor: "rgba(255,255,255,0.3)",
    borderWidth: 1,
    stack: "distribution"
  }));

  if (charts.distribution) {
    charts.distribution.destroy();
  }

  charts.distribution = new Chart(document.getElementById("distributionChart"), {
    type: "bar",
    data: { labels, datasets },
    options: {
      responsive: true,
      scales: {
        x: { stacked: true },
        y: {
          stacked: true,
          beginAtZero: true,
          max: 100,
          ticks: {
            callback: (value) => `${value}%`
          }
        }
      },
      plugins: {
        legend: { position: "bottom" }
      }
    }
  });
}

function renderSentimentRatioChart(dataset) {
  const byTerm = new Map();
  for (const row of dataset) {
    if (!byTerm.has(row.term)) {
      byTerm.set(row.term, []);
    }
    byTerm.get(row.term).push(row);
  }
  const terms = [...byTerm.keys()].sort((a, b) => termSortKey(a) - termSortKey(b));

  const positiveRates = terms.map((term) => {
    const termRows = byTerm.get(term) || [];
    if (!termRows.length) {
      return null;
    }
    const count = termRows.filter((row) => isMeaningfulPositive(valueByPrefix(row, COMMENT_PREFIX.positive))).length;
    return (count / termRows.length) * 100;
  });

  const improveRates = terms.map((term) => {
    const termRows = byTerm.get(term) || [];
    if (!termRows.length) {
      return null;
    }
    const count = termRows.filter((row) => isMeaningfulImprove(valueByPrefix(row, COMMENT_PREFIX.improve))).length;
    return (count / termRows.length) * 100;
  });

  if (charts.sentimentRatio) {
    charts.sentimentRatio.destroy();
  }

  charts.sentimentRatio = new Chart(document.getElementById("sentimentRatioChart"), {
    type: "line",
    data: {
      labels: terms,
      datasets: [
        {
          label: "Positive Comment Rate",
          data: positiveRates,
          borderColor: "rgba(22, 101, 52, 1)",
          backgroundColor: "rgba(22, 101, 52, 1)",
          pointRadius: 3,
          tension: 0.3,
          spanGaps: true
        },
        {
          label: "Improvement Comment Rate",
          data: improveRates,
          borderColor: "rgba(217, 119, 6, 1)",
          backgroundColor: "rgba(217, 119, 6, 1)",
          pointRadius: 3,
          tension: 0.3,
          spanGaps: true
        }
      ]
    },
    options: {
      responsive: true,
      scales: {
        y: {
          beginAtZero: true,
          max: 100,
          ticks: {
            callback: (value) => `${value}%`
          }
        }
      },
      plugins: {
        legend: { position: "bottom" }
      }
    }
  });
}

function renderKpis(dataset) {
  const totalResponses = dataset.length;
  const avgRecommend = average(dataset.map((r) => parseRating(valueByPrefix(r, RATING_PREFIX.q8))));
  const avgClarity = average(dataset.map((r) => parseRating(valueByPrefix(r, RATING_PREFIX.q3))));
  const avgApproachability = average(dataset.map((r) => parseRating(valueByPrefix(r, RATING_PREFIX.q6))));

  const cards = [
    { label: "Responses", value: totalResponses.toString() },
    { label: "Recommend Avg", value: formatScore(avgRecommend) },
    { label: "Clarity Avg", value: formatScore(avgClarity) },
    { label: "Approachability Avg", value: formatScore(avgApproachability) }
  ];

  elements.kpiGrid.innerHTML = cards
    .map((card) => `<article class=\"panel kpi\"><h3>${card.label}</h3><div class=\"value\">${card.value}</div></article>`)
    .join("");
}

function renderQuestionChart(dataset) {
  const labels = ["Q1 Knowledge", "Q3 Clarity", "Q5 Availability", "Q6 Approachability", "Q8 Recommend"];
  const values = [RATING_PREFIX.q1, RATING_PREFIX.q3, RATING_PREFIX.q5, RATING_PREFIX.q6, RATING_PREFIX.q8].map((prefix) =>
    average(dataset.map((row) => parseRating(valueByPrefix(row, prefix))))
  );

  if (charts.question) {
    charts.question.destroy();
  }

  charts.question = new Chart(document.getElementById("questionChart"), {
    type: "bar",
    data: {
      labels,
      datasets: [
        {
          label: "Average Score",
          data: values,
          backgroundColor: "rgba(25, 133, 122, 0.65)",
          borderColor: "rgba(15, 118, 110, 1)",
          borderWidth: 1,
          borderRadius: 8
        }
      ]
    },
    options: {
      responsive: true,
      scales: {
        y: {
          beginAtZero: true,
          max: 7
        }
      },
      plugins: {
        legend: { display: false }
      }
    }
  });
}

function renderCourseChart(dataset) {
  const grouped = new Map();
  for (const row of dataset) {
    const key = row.course;
    if (!grouped.has(key)) {
      grouped.set(key, []);
    }
    grouped.get(key).push(parseRating(valueByPrefix(row, RATING_PREFIX.q8)));
  }

  const labels = [...grouped.keys()].sort((a, b) => a.localeCompare(b));
  const values = labels.map((label) => average(grouped.get(label)));

  if (charts.course) {
    charts.course.destroy();
  }

  charts.course = new Chart(document.getElementById("courseChart"), {
    type: "line",
    data: {
      labels,
      datasets: [
        {
          label: "Recommend Avg by Course",
          data: values,
          fill: true,
          tension: 0.3,
          backgroundColor: "rgba(73, 183, 169, 0.2)",
          borderColor: "rgba(16, 102, 96, 0.95)",
          pointBackgroundColor: "rgba(16, 102, 96, 0.95)",
          pointRadius: 4
        }
      ]
    },
    options: {
      responsive: true,
      scales: {
        y: {
          beginAtZero: true,
          max: 7
        }
      },
      plugins: {
        legend: { display: false }
      }
    }
  });
}

function tokenize(text) {
  return text
    .toLowerCase()
    .replace(/[^a-z\s]/g, " ")
    .split(/\s+/)
    .filter((word) => word.length > 2 && !STOP_WORDS.has(word));
}

function tokenizeForImprovement(text) {
  return tokenize(text).filter((word) => !IMPROVEMENT_STOP_WORDS.has(word));
}

function renderTextThemeCharts(dataset) {
  const byTerm = new Map();
  for (const row of dataset) {
    if (!byTerm.has(row.term)) {
      byTerm.set(row.term, []);
    }
    byTerm.get(row.term).push(row);
  }
  const terms = [...byTerm.keys()].sort((a, b) => termSortKey(a) - termSortKey(b));

  renderSingleThemeChart({
    dataset,
    byTerm,
    terms,
    chartKey: "q7Theme",
    canvasId: "q7ThemeChart",
    questionPrefix: COMMENT_PREFIX.positive,
    isMeaningfulFn: isMeaningfulPositive,
    tokenizeFn: tokenize
  });

  renderSingleThemeChart({
    dataset,
    byTerm,
    terms,
    chartKey: "improvementTheme",
    canvasId: "improvementThemeChart",
    questionPrefix: COMMENT_PREFIX.improve,
    isMeaningfulFn: isMeaningfulImprove,
    tokenizeFn: tokenizeForImprovement
  });
}

function renderSingleThemeChart(config) {
  const { dataset, byTerm, terms, chartKey, canvasId, questionPrefix, isMeaningfulFn, tokenizeFn } = config;

  const allTexts = dataset
    .map((row) => valueByPrefix(row, questionPrefix))
    .filter((text) => isMeaningfulFn(text));

  const themeFreq = new Map();
  for (const text of allTexts) {
    for (const token of tokenizeFn(text)) {
      themeFreq.set(token, (themeFreq.get(token) || 0) + 1);
    }
  }

  const topThemes = [...themeFreq.entries()]
    .sort((a, b) => b[1] - a[1])
    .slice(0, 5)
    .map(([word]) => word);

  const datasets = topThemes.map((theme, idx) => ({
    label: theme,
    data: terms.map((term) => {
      const termTexts = (byTerm.get(term) || [])
        .map((row) => valueByPrefix(row, questionPrefix))
        .filter((text) => isMeaningfulFn(text));
      return termTexts.reduce((sum, text) => {
        const tokens = tokenizeFn(text);
        return sum + tokens.filter((token) => token === theme).length;
      }, 0);
    }),
    backgroundColor: THEME_COLORS[idx % THEME_COLORS.length],
    borderWidth: 0,
    stack: "themes"
  }));

  if (charts[chartKey]) {
    charts[chartKey].destroy();
  }

  charts[chartKey] = new Chart(document.getElementById(canvasId), {
    type: "bar",
    data: { labels: terms, datasets },
    options: {
      responsive: true,
      scales: {
        x: { stacked: true },
        y: { stacked: true, beginAtZero: true }
      },
      plugins: {
        legend: { position: "bottom" }
      }
    }
  });
}

function topWords(texts, count = 18) {
  const freq = new Map();
  for (const text of texts) {
    if (typeof text !== "string" || !text.trim()) {
      continue;
    }
    for (const token of tokenize(text)) {
      freq.set(token, (freq.get(token) || 0) + 1);
    }
  }
  return [...freq.entries()]
    .sort((a, b) => b[1] - a[1])
    .slice(0, count);
}

function renderWords(dataset) {
  const positiveTerms = topWords(dataset.map((row) => valueByPrefix(row, COMMENT_PREFIX.positive)));
  const improveTerms = topWords(dataset.map((row) => valueByPrefix(row, COMMENT_PREFIX.improve)));

  elements.positiveWords.innerHTML = positiveTerms.map(([word, c]) => `<li>${word} (${c})</li>`).join("");
  elements.improvementWords.innerHTML = improveTerms.map(([word, c]) => `<li>${word} (${c})</li>`).join("");
}

function renderComments(dataset) {
  const commentType = elements.commentTypeFilter.value;
  const keyword = elements.commentSearch.value.trim();

  const comments = dataset
    .flatMap((row) => {
      const list = [];
      const positive = valueByPrefix(row, COMMENT_PREFIX.positive);
      const improve = valueByPrefix(row, COMMENT_PREFIX.improve);
      const timestamp = parseTimestamp(row.Timestamp);
      if (isMeaningfulPositive(positive)) {
        list.push({
          type: "Positive",
          text: positive,
          term: row.term,
          course: row.course,
          group: row.group,
          timestamp
        });
      }
      if (isMeaningfulImprove(improve)) {
        list.push({
          type: "Improve",
          text: improve,
          term: row.term,
          course: row.course,
          group: row.group,
          timestamp
        });
      }
      return list;
    })
    .filter((comment) => {
      const typeOk = commentType === "All" || comment.type === commentType;
      const keyOk = !keyword || comment.text.toLowerCase().includes(keyword.toLowerCase());
      return typeOk && keyOk;
    })
    .sort((a, b) => {
      if (a.timestamp && b.timestamp) {
        return b.timestamp - a.timestamp;
      }
      return 0;
    })
    .slice(0, 80);

  if (!comments.length) {
    elements.commentsList.innerHTML = "<article class=\"comment-card\">No comments matched current filters.</article>";
    return;
  }

  elements.commentsList.innerHTML = comments
    .map(
      (comment) =>
        `<article class="comment-card"><div class="comment-meta">${comment.type} | ${formatDate(comment.timestamp)} | ${comment.term} | ${comment.course} ${comment.group}</div><div class="comment-body">${highlightText(comment.text, keyword)}</div></article>`
    )
    .join("");
}

function isMeaningfulPositive(value) {
  return typeof value === "string" && value.trim() && !/^(nil|na|none)$/i.test(value.trim());
}

function isMeaningfulText(value) {
  return typeof value === "string" && value.trim() && !/^(nil|na|none|no|nope)$/i.test(value.trim());
}

function isMeaningfulImprove(value) {
  return typeof value === "string" && value.trim() && !/^(nil|na|none|no|nope)$/i.test(value.trim());
}

function parseTimestamp(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value;
  }
  if (typeof value === "number") {
    const date = new Date(Math.round((value - 25569) * 86400 * 1000));
    return Number.isNaN(date.getTime()) ? null : date;
  }
  if (typeof value === "string") {
    const date = new Date(value);
    return Number.isNaN(date.getTime()) ? null : date;
  }
  return null;
}

function formatDate(date) {
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) {
    return "Unknown date";
  }
  return date.toISOString().slice(0, 10);
}

function highlightText(text, keyword) {
  if (!keyword) {
    return escapeHtml(text);
  }
  const parts = String(text).split(new RegExp(`(${escapeRegExp(keyword)})`, "ig"));
  return parts
    .map((part) => {
      if (part.toLowerCase() === keyword.toLowerCase()) {
        return `<mark>${escapeHtml(part)}</mark>`;
      }
      return escapeHtml(part);
    })
    .join("");
}

function escapeRegExp(value) {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function formatScore(value) {
  if (!Number.isFinite(value)) {
    return "N/A";
  }
  return value.toFixed(2);
}

function escapeHtml(text) {
  const map = {
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#039;"
  };
  return String(text).replace(/[&<>"']/g, (m) => map[m]);
}
