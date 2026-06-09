const form = document.getElementById("upload-form");
const fileInput = document.getElementById("file-input");
const message = document.getElementById("message");
const results = document.getElementById("results");
const metaList = document.getElementById("meta-list");
const summaryText = document.getElementById("summary-text");
const previewText = document.getElementById("preview-text");
const reportPanel = document.getElementById("report-panel");
const reportFormatSelect = document.getElementById("report-format");
const generateReportButton = document.getElementById("generate-report-btn");
const downloadReportButton = document.getElementById("download-report-btn");
const reportStatus = document.getElementById("report-status");
const aiButton = document.getElementById("ai-summary-btn");
const aiNote = document.getElementById("ai-note");
const visualPanel = document.getElementById("visual-panel");
const chartPanel = document.getElementById("chart-panel");
const statsPanel = document.getElementById("stats-panel");
const aiPanel = document.getElementById("ai-panel");
const searchPanel = document.getElementById("search-panel");
const chatPanel = document.getElementById("chat-panel");
const visualNote = document.getElementById("visual-note");
const xAxisSelect = document.getElementById("x-axis-select");
const yAxisSelect = document.getElementById("y-axis-select");
const suggestionsBar = document.getElementById("suggestions-bar");
const statsGrid = document.getElementById("stats-grid");
const chartMeta = document.getElementById("chart-meta");
const chartScroll = document.getElementById("chart-scroll");
const chartSvg = document.getElementById("chart-svg");
const chartLegend = document.getElementById("chart-legend");
const chartTooltip = document.getElementById("chart-tooltip");
const chartTypeButtons = Array.from(document.querySelectorAll(".chart-type-btn"));
const expandChartButton = document.getElementById("expand-chart-btn");
const chartModal = document.getElementById("chart-modal");
const closeChartModalButton = document.getElementById("close-chart-modal-btn");
const chartModalMeta = document.getElementById("chart-modal-meta");
const chartModalSvg = document.getElementById("chart-modal-svg");
const chartModalLegend = document.getElementById("chart-modal-legend");
const chatStatus = document.getElementById("chat-status");
const chatHistory = document.getElementById("chat-history");
const chatForm = document.getElementById("chat-form");
const chatInput = document.getElementById("chat-input");
const chatSubmitButton = document.getElementById("chat-submit-btn");
const clearChatButton = document.getElementById("clear-chat-btn");
const searchForm = document.getElementById("search-form");
const searchInput = document.getElementById("search-input");
const searchStatus = document.getElementById("search-status");
const searchResults = document.getElementById("search-results");
const aiSearchButton = document.getElementById("ai-search-btn");
const maxUploadMb = Number(document.body.dataset.maxUploadMb || "10");
const maxUploadBytes = maxUploadMb * 1024 * 1024;

let currentContent = "";
let currentDocumentData = null;
let visualAnalysisState = null;
let currentChartType = "bar";
let chatMessages = [];
let ollamaAvailable = document.body.dataset.ollama === "true";
let currentReportBlob = null;
let currentReportFilename = "";

function setMessage(text, type = "") {
  message.textContent = text;
  message.className = `message ${type}`.trim();
}

function renderMeta(data) {
  const items = [
    ["Nombre", data.name],
    ["Tipo", data.type],
    ["Tamaño", data.size_human],
    [data.approx_count_label, data.approx_count],
  ];

  metaList.innerHTML = items
    .map(
      ([label, value]) => `
        <div>
          <dt>${label}</dt>
          <dd>${value}</dd>
        </div>
      `,
    )
    .join("");
}

function updateAiState(isAvailable, note = "") {
  ollamaAvailable = isAvailable;
  aiButton.classList.toggle("hidden", !isAvailable);
  aiNote.textContent = note;
}

function setVisualControlsEnabled(enabled) {
  xAxisSelect.disabled = !enabled;
  yAxisSelect.disabled = !enabled;
  chartTypeButtons.forEach((button) => {
    button.disabled = !enabled;
  });
}

function hideTooltip() {
  chartTooltip.classList.add("hidden");
}

function hideVisualAnalysis() {
  visualAnalysisState = null;
  currentDocumentData = null;
  document.body.classList.remove("analysis-focus");
  visualPanel.classList.add("hidden");
  chartPanel.classList.add("hidden");
  statsPanel.classList.add("hidden");
  expandChartButton.classList.add("hidden");
  searchPanel.classList.add("hidden");
  chatPanel.classList.add("hidden");
  xAxisSelect.innerHTML = "";
  yAxisSelect.innerHTML = "";
  suggestionsBar.innerHTML = "";
  statsGrid.innerHTML = "";
  chartMeta.textContent = "";
  chartSvg.innerHTML = "";
  chartSvg.style.minWidth = "1100px";
  chartLegend.innerHTML = "";
  chartModalMeta.textContent = "";
  chartModalSvg.innerHTML = "";
  chartModalLegend.innerHTML = "";
  setVisualControlsEnabled(false);
  hideTooltip();
  resetReportExport();
  resetChat();
  resetSearch();
}

function formatNumber(value) {
  return new Intl.NumberFormat("es-ES", {
    maximumFractionDigits: 2,
  }).format(value);
}

function truncateLabel(label, limit = 20) {
  return label.length > limit ? `${label.slice(0, limit - 1)}…` : label;
}

function compactCategoryLabel(label) {
  if (label.length <= 8) {
    return label;
  }
  return truncateLabel(label, 8);
}

function shouldShowXAxisLabel(index, total) {
  if (total <= 8) {
    return true;
  }
  const maxLabels = 8;
  const step = Math.ceil(total / maxLabels);
  return index % step === 0 || index === total - 1;
}

function renderLegend(items) {
  chartLegend.innerHTML = items
    .map(
      (item) => `
        <div class="chart-legend-item" title="${item.label}: ${formatNumber(item.value)}">
          <span class="chart-legend-swatch" style="background:${item.color}"></span>
          <span class="chart-legend-label">${item.label}</span>
        </div>
      `,
    )
    .join("");
}

function renderLegendInto(container, items) {
  container.innerHTML = items
    .map(
      (item) => `
        <div class="chart-legend-item" title="${item.label}: ${formatNumber(item.value)}">
          <span class="chart-legend-swatch" style="background:${item.color}"></span>
          <span class="chart-legend-label">${item.label}</span>
        </div>
      `,
    )
    .join("");
}

function renderChatHistory() {
  if (!chatMessages.length) {
    chatHistory.innerHTML = `<div class="chat-empty">Haz una pregunta sobre el archivo actual y la respuesta aparecerá aquí.</div>`;
    return;
  }

  chatHistory.innerHTML = chatMessages
    .map(
      (message) => `
        <div class="chat-message ${message.role}">
          <div class="chat-bubble">${message.content}</div>
        </div>
      `,
    )
    .join("");
  chatHistory.scrollTop = chatHistory.scrollHeight;
}

function resetChat() {
  chatMessages = [];
  chatStatus.textContent = "";
  if (chatInput) {
    chatInput.value = "";
  }
  renderChatHistory();
}

function setChatStatus(text) {
  chatStatus.textContent = text;
}

function setSearchStatus(text) {
  searchStatus.textContent = text;
}

function setReportStatus(text) {
  reportStatus.textContent = text;
}

function resetReportExport() {
  if (currentReportBlob) {
    URL.revokeObjectURL(currentReportBlob);
  }
  currentReportBlob = null;
  currentReportFilename = "";
  if (downloadReportButton) {
    downloadReportButton.classList.add("hidden");
  }
  if (reportPanel) {
    reportPanel.classList.add("hidden");
  }
  setReportStatus("");
}

function resetSearch() {
  if (searchInput) {
    searchInput.value = "";
  }
  setSearchStatus("");
  searchResults.innerHTML = `<div class="search-empty">Busca una palabra, frase o concepto para ver coincidencias aquí.</div>`;
}

function escapeHtml(value) {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

function sanitizeFilename(filename) {
  return filename.replace(/[^\w.-]+/g, "_");
}

function triggerBlobDownload(blobUrl, filename) {
  const link = document.createElement("a");
  link.href = blobUrl;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
}

function getCurrentChartExport() {
  const series = aggregateSelectedSeries();
  const svgMarkup = chartPanel.classList.contains("hidden") ? "" : chartSvg.outerHTML;

  return {
    type: currentChartType,
    meta: chartMeta.textContent || "",
    svg: svgMarkup,
    series: series?.points || [],
    x_axis: series?.xAxis || "",
    y_axis: series?.yAxis || "",
  };
}

function highlightMatch(text, query) {
  const safeText = escapeHtml(text);
  if (!query) {
    return safeText;
  }

  const escapedQuery = query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const regex = new RegExp(`(${escapedQuery})`, "gi");
  return safeText.replace(regex, '<span class="search-highlight">$1</span>');
}

function buildSearchMeta(entry, fileType) {
  if (fileType === "PDF" && entry.page) {
    return `Página ${entry.page}`;
  }

  if ((fileType === "CSV" || fileType === "XLSX") && entry.row) {
    const matchedColumns = Object.entries(entry.values || {})
      .filter(([, value]) => value && value.toLowerCase().includes((searchInput.value || "").trim().toLowerCase()))
      .map(([column]) => column);
    if (matchedColumns.length) {
      return `Fila ${entry.row} · ${matchedColumns.join(", ")}`;
    }
    return `Fila ${entry.row}`;
  }

  if (fileType === "TXT" && entry.line) {
    return `Línea ${entry.line}`;
  }

  return "Coincidencia";
}

function renderSearchResults(cards) {
  if (!cards.length) {
    searchResults.innerHTML = `<div class="search-empty">No se encontraron coincidencias para esa búsqueda.</div>`;
    return;
  }

  searchResults.innerHTML = cards
    .map(
      (card, index) => `
        <article class="search-card">
          <div class="search-card-header">
            <span class="search-card-meta">${card.meta}</span>
            <button class="secondary-btn copy-result-btn" data-result-index="${index}" type="button">Copiar resultado</button>
          </div>
          <p class="search-card-text">${card.html}</p>
        </article>
      `,
    )
    .join("");

  Array.from(searchResults.querySelectorAll(".copy-result-btn")).forEach((button) => {
    button.addEventListener("click", async () => {
      const index = Number(button.dataset.resultIndex);
      const card = cards[index];
      try {
        await navigator.clipboard.writeText(card.rawText);
        setSearchStatus("Resultado copiado al portapapeles.");
      } catch {
        setSearchStatus("No se pudo copiar el resultado.");
      }
    });
  });
}

function showTooltip(event, label, value) {
  chartTooltip.innerHTML = `<strong>${label}</strong><span>${formatNumber(value)}</span>`;
  chartTooltip.classList.remove("hidden");

  const rect = chartScroll.getBoundingClientRect();
  const x = event.clientX - rect.left + chartScroll.scrollLeft + 12;
  const y = event.clientY - rect.top + 12;

  chartTooltip.style.left = `${Math.max(12, x)}px`;
  chartTooltip.style.top = `${Math.max(12, Math.min(y, rect.height - 70))}px`;
}

function createSvgElement(tag, attrs = {}) {
  const element = document.createElementNS("http://www.w3.org/2000/svg", tag);
  Object.entries(attrs).forEach(([key, value]) => {
    element.setAttribute(key, value);
  });
  return element;
}

function renderStats(stats) {
  const items = [
    ["Media", stats.mean],
    ["Máximo", stats.max],
    ["Mínimo", stats.min],
    ["Suma", stats.sum],
    ["Registros", stats.count],
  ];

  statsGrid.innerHTML = items
    .map(
      ([label, value]) => `
        <div class="stat-card">
          <span>${label}</span>
          <strong>${formatNumber(value)}</strong>
        </div>
      `,
    )
    .join("");
}

function groupPoints(points, mode = "top") {
  if (points.length <= 15) {
    return {
      points,
      grouped: false,
      totalCategories: points.length,
    };
  }

  if (mode === "top") {
    const sorted = [...points].sort((a, b) => b.value - a.value);
    const visible = sorted.slice(0, 15);
    const rest = sorted.slice(15);
    const othersValue = rest.reduce((acc, point) => acc + point.value, 0);
    const result = othersValue > 0 ? [...visible, { label: "Otros", value: othersValue }] : visible;
    return {
      points: result,
      grouped: true,
      totalCategories: points.length,
    };
  }

  return {
    points: points.slice(0, 15),
    grouped: true,
    totalCategories: points.length,
  };
}

function aggregateSelectedSeries() {
  if (!visualAnalysisState) {
    return null;
  }

  const xAxis = xAxisSelect.value;
  const yAxis = yAxisSelect.value;
  const records = visualAnalysisState.records || [];
  const grouped = new Map();
  let numericCount = 0;

  records.forEach((record) => {
    const xValue = (record[xAxis] || "").toString().trim();
    const yValue = record[yAxis];
    if (!xValue || typeof yValue !== "number" || Number.isNaN(yValue)) {
      return;
    }

    numericCount += 1;
    grouped.set(xValue, (grouped.get(xValue) || 0) + yValue);
  });

  const rawPoints = Array.from(grouped.entries()).map(([label, value]) => ({
    label,
    value: Number(value.toFixed(4)),
  }));

  const aggregateMode = currentChartType === "line" ? "first" : "top";
  const limited = groupPoints(rawPoints, aggregateMode);
  const values = limited.points.map((point) => point.value);
  const stats = {
    mean: values.length ? values.reduce((acc, value) => acc + value, 0) / values.length : 0,
    max: values.length ? Math.max(...values) : 0,
    min: values.length ? Math.min(...values) : 0,
    sum: values.reduce((acc, value) => acc + value, 0),
    count: numericCount,
  };

  return {
    xAxis,
    yAxis,
    points: limited.points,
    rawPointsCount: rawPoints.length,
    grouped: limited.grouped,
    totalCategories: limited.totalCategories,
    stats,
  };
}

function renderSuggestionChips() {
  const suggestions = visualAnalysisState?.suggestions || [];
  suggestionsBar.innerHTML = suggestions
    .map(
      (item) => `
        <button
          type="button"
          class="suggestion-chip"
          data-x-axis="${item.x_axis}"
          data-y-axis="${item.y_axis}"
        >
          ${item.label}
        </button>
      `,
    )
    .join("");

  Array.from(suggestionsBar.querySelectorAll(".suggestion-chip")).forEach((button) => {
    button.addEventListener("click", () => {
      xAxisSelect.value = button.dataset.xAxis;
      yAxisSelect.value = button.dataset.yAxis;
      updateActiveSuggestion();
      renderVisualChart();
    });
  });
}

function updateActiveSuggestion() {
  Array.from(suggestionsBar.querySelectorAll(".suggestion-chip")).forEach((button) => {
    const active = button.dataset.xAxis === xAxisSelect.value && button.dataset.yAxis === yAxisSelect.value;
    button.classList.toggle("active", active);
  });
}

function setChartWidth(pointsLength, svgElement = chartSvg, minWidth = 1100, height = 520) {
  const width = Math.max(minWidth, 180 + pointsLength * 120);
  svgElement.style.minWidth = `${width}px`;
  svgElement.setAttribute("viewBox", `0 0 ${width} ${height}`);
  return width;
}

function axisLabelTransform(x, y, isLong) {
  if (isLong) {
    return `rotate(-18 ${x} ${y})`;
  }
  return "";
}

function renderAxes(svgElement, width, height, padding, maxValue, isLongLabels) {
  const innerHeight = height - padding.top - padding.bottom;
  svgElement.appendChild(createSvgElement("line", {
    x1: padding.left,
    y1: height - padding.bottom,
    x2: width - padding.right,
    y2: height - padding.bottom,
    class: "chart-axis",
  }));
  svgElement.appendChild(createSvgElement("line", {
    x1: padding.left,
    y1: padding.top,
    x2: padding.left,
    y2: height - padding.bottom,
    class: "chart-axis",
  }));

  for (let tick = 0; tick <= 4; tick += 1) {
    const y = padding.top + (innerHeight / 4) * tick;
    const value = maxValue - (maxValue / 4) * tick;

    svgElement.appendChild(createSvgElement("line", {
      x1: padding.left,
      y1: y,
      x2: width - padding.right,
      y2: y,
      class: "chart-grid-line",
    }));

    const label = createSvgElement("text", {
      x: padding.left - 10,
      y: y + 4,
      "text-anchor": "end",
      class: "chart-value-label",
    });
    label.textContent = formatNumber(value);
    svgElement.appendChild(label);
  }

  return isLongLabels;
}

function renderBarChart(points, options = {}) {
  const svgElement = options.svgElement || chartSvg;
  const legendElement = options.legendElement || chartLegend;
  const width = setChartWidth(points.length, svgElement, options.minWidth || 900, options.height || 430);
  const height = options.height || 430;
  const isLongLabels = points.some((point) => point.label.length > 10);
  const padding = { top: 20, right: 20, bottom: isLongLabels ? 82 : 68, left: 58 };
  const innerWidth = width - padding.left - padding.right;
  const innerHeight = height - padding.top - padding.bottom;
  const maxValue = Math.max(...points.map((point) => point.value), 1);
  const stepX = innerWidth / points.length;
  const barWidth = Math.max(stepX * 0.72, 28);
  const colors = points.map((_, index) => (index % 2 === 0 ? "rgba(125, 92, 255, 0.9)" : "rgba(0, 168, 255, 0.9)"));

  svgElement.setAttribute("viewBox", `0 0 ${width} ${height}`);
  svgElement.innerHTML = "";
  renderAxes(svgElement, width, height, padding, maxValue, isLongLabels);

  points.forEach((point, index) => {
    const x = padding.left + index * stepX + (stepX - barWidth) / 2;
    const barHeight = (point.value / maxValue) * innerHeight;
    const y = height - padding.bottom - barHeight;
    const color = colors[index];

    const rect = createSvgElement("rect", {
      x,
      y,
      width: barWidth,
      height: barHeight,
      rx: 8,
      fill: color,
      class: "chart-bar",
    });
    rect.addEventListener("mousemove", (event) => showTooltip(event, point.label, point.value));
    rect.addEventListener("mouseleave", hideTooltip);
    svgElement.appendChild(rect);

    if (shouldShowXAxisLabel(index, points.length)) {
      const label = createSvgElement("text", {
        x: x + barWidth / 2,
        y: height - padding.bottom + 18,
        "text-anchor": "middle",
        class: `chart-label${isLongLabels ? " long" : ""}`,
        transform: axisLabelTransform(x + barWidth / 2, height - padding.bottom + 18, isLongLabels),
      });
      label.textContent = compactCategoryLabel(point.label);
      svgElement.appendChild(label);
    }
  });

  renderLegendInto(legendElement, points.map((point, index) => ({ ...point, color: colors[index] })));
}

function renderLineChart(points, options = {}) {
  const svgElement = options.svgElement || chartSvg;
  const legendElement = options.legendElement || chartLegend;
  const width = setChartWidth(points.length, svgElement, options.minWidth || 900, options.height || 430);
  const height = options.height || 430;
  const isLongLabels = points.some((point) => point.label.length > 10);
  const padding = { top: 20, right: 20, bottom: isLongLabels ? 82 : 68, left: 58 };
  const innerWidth = width - padding.left - padding.right;
  const innerHeight = height - padding.top - padding.bottom;
  const maxValue = Math.max(...points.map((point) => point.value), 1);
  const stepX = points.length > 1 ? innerWidth / (points.length - 1) : innerWidth / 2;
  const colors = points.map((_, index) => (index % 2 === 0 ? "rgba(125, 92, 255, 0.9)" : "rgba(0, 168, 255, 0.9)"));

  svgElement.setAttribute("viewBox", `0 0 ${width} ${height}`);
  svgElement.innerHTML = "";
  renderAxes(svgElement, width, height, padding, maxValue, isLongLabels);

  const pathData = points
    .map((point, index) => {
      const x = padding.left + index * stepX;
      const y = padding.top + innerHeight - (point.value / maxValue) * innerHeight;
      return `${index === 0 ? "M" : "L"} ${x} ${y}`;
    })
    .join(" ");

  svgElement.appendChild(createSvgElement("path", {
    d: pathData,
    class: "chart-line",
  }));

  points.forEach((point, index) => {
    const x = padding.left + index * stepX;
    const y = padding.top + innerHeight - (point.value / maxValue) * innerHeight;

    const dot = createSvgElement("circle", {
      cx: x,
      cy: y,
      r: 5.5,
      fill: colors[index],
      class: "chart-line-point",
    });
    dot.addEventListener("mousemove", (event) => showTooltip(event, point.label, point.value));
    dot.addEventListener("mouseleave", hideTooltip);
    svgElement.appendChild(dot);

    if (shouldShowXAxisLabel(index, points.length)) {
      const label = createSvgElement("text", {
        x,
        y: height - padding.bottom + 18,
        "text-anchor": "middle",
        class: `chart-label${isLongLabels ? " long" : ""}`,
        transform: axisLabelTransform(x, height - padding.bottom + 18, isLongLabels),
      });
      label.textContent = compactCategoryLabel(point.label);
      svgElement.appendChild(label);
    }
  });

  renderLegendInto(legendElement, points.map((point, index) => ({ ...point, color: colors[index] })));
}

function polarToCartesian(centerX, centerY, radius, angleInDegrees) {
  const angleInRadians = ((angleInDegrees - 90) * Math.PI) / 180.0;
  return {
    x: centerX + radius * Math.cos(angleInRadians),
    y: centerY + radius * Math.sin(angleInRadians),
  };
}

function describeArc(x, y, radius, startAngle, endAngle) {
  const start = polarToCartesian(x, y, radius, endAngle);
  const end = polarToCartesian(x, y, radius, startAngle);
  const largeArcFlag = endAngle - startAngle <= 180 ? "0" : "1";
  return `M ${x} ${y} L ${start.x} ${start.y} A ${radius} ${radius} 0 ${largeArcFlag} 0 ${end.x} ${end.y} Z`;
}

function buildPiePoints(points) {
  if (points.length <= 6) {
    return points;
  }

  const sorted = [...points].sort((a, b) => b.value - a.value);
  const visible = sorted.slice(0, 6);
  const rest = sorted.slice(6);
  const othersValue = rest.reduce((acc, point) => acc + point.value, 0);
  return othersValue > 0 ? [...visible, { label: "Otros", value: othersValue }] : visible;
}

function renderPieChart(points, options = {}) {
  const svgElement = options.svgElement || chartSvg;
  const legendElement = options.legendElement || chartLegend;
  const width = options.width || 1100;
  const height = options.height || 520;
  const centerX = 550;
  const centerY = 240;
  const radius = 180;
  const total = points.reduce((acc, point) => acc + point.value, 0) || 1;
  let currentAngle = 0;
  const colors = [
    "rgba(125, 92, 255, 0.92)",
    "rgba(0, 168, 255, 0.9)",
    "rgba(104, 240, 177, 0.88)",
    "rgba(255, 123, 156, 0.88)",
    "rgba(255, 191, 71, 0.88)",
    "rgba(89, 214, 255, 0.85)",
    "rgba(154, 166, 196, 0.82)",
    "rgba(190, 120, 255, 0.82)",
    "rgba(76, 196, 169, 0.8)",
  ];

  svgElement.style.minWidth = `${width}px`;
  svgElement.setAttribute("viewBox", `0 0 ${width} ${height}`);
  svgElement.innerHTML = "";

  points.forEach((point, index) => {
    const sliceAngle = (point.value / total) * 360;
    const path = createSvgElement("path", {
      d: describeArc(centerX, centerY, radius, currentAngle, currentAngle + sliceAngle),
      fill: colors[index % colors.length],
      class: "chart-pie-slice",
    });
    path.addEventListener("mousemove", (event) => showTooltip(event, point.label, point.value));
    path.addEventListener("mouseleave", hideTooltip);
    svgElement.appendChild(path);

    currentAngle += sliceAngle;
  });

  renderLegendInto(legendElement, points.map((point, index) => ({ ...point, color: colors[index % colors.length] })));
}

function renderChartIntoModal(series) {
  chartModalMeta.textContent = chartMeta.textContent;
  chartModalSvg.innerHTML = "";
  chartModalLegend.innerHTML = "";

  if (currentChartType === "line") {
    renderLineChart(series.points, {
      svgElement: chartModalSvg,
      legendElement: chartModalLegend,
      minWidth: 1400,
      height: 650,
    });
    return;
  }

  if (currentChartType === "pie") {
    renderPieChart(buildPiePoints(series.points), {
      svgElement: chartModalSvg,
      legendElement: chartModalLegend,
      width: 1400,
      height: 650,
    });
    return;
  }

    renderBarChart(series.points, {
      svgElement: chartModalSvg,
      legendElement: chartModalLegend,
      minWidth: 1400,
      height: 650,
    });
}

function renderVisualChart() {
  const series = aggregateSelectedSeries();
  if (!series) {
    chartSvg.innerHTML = "";
    chartMeta.textContent = "";
    statsGrid.innerHTML = "";
    chartLegend.innerHTML = "";
    chartPanel.classList.add("hidden");
    statsPanel.classList.add("hidden");
    expandChartButton.classList.add("hidden");
    return;
  }

  if (!series.points.length) {
    chartSvg.innerHTML = "";
    chartMeta.textContent = "No hay datos suficientes para la combinación de ejes seleccionada.";
    statsGrid.innerHTML = "";
    chartLegend.innerHTML = "";
    chartPanel.classList.remove("hidden");
    statsPanel.classList.add("hidden");
    expandChartButton.classList.add("hidden");
    return;
  }

  document.body.classList.add("analysis-focus");
  chartPanel.classList.remove("hidden");
  statsPanel.classList.remove("hidden");
  expandChartButton.classList.remove("hidden");
  renderStats(series.stats);
  updateActiveSuggestion();

  const excludedDates = visualAnalysisState.excluded_date_columns || [];
  let meta = `${series.xAxis} vs ${series.yAxis}. Categorías visibles: ${series.points.length}.`;
  if (series.grouped) {
    meta += ` Se resumieron ${series.totalCategories} categorías para mantener la legibilidad.`;
  }
  if (excludedDates.length) {
    meta += ` Fechas excluidas del análisis numérico: ${excludedDates.join(", ")}.`;
  }
  chartMeta.textContent = meta;

  if (currentChartType === "line") {
    renderLineChart(series.points);
    return;
  }

  if (currentChartType === "pie") {
    renderPieChart(buildPiePoints(series.points));
    return;
  }

  renderBarChart(series.points);
}

function renderVisualAnalysis(visualAnalysis) {
  if (!visualAnalysis) {
    hideVisualAnalysis();
    return;
  }

  if (!visualAnalysis.available || !Array.isArray(visualAnalysis.records)) {
    visualAnalysisState = null;
    visualPanel.classList.remove("hidden");
    chartPanel.classList.add("hidden");
    statsPanel.classList.add("hidden");
    visualNote.textContent = visualAnalysis.message || "No hay datos visuales disponibles.";
    xAxisSelect.innerHTML = "";
    yAxisSelect.innerHTML = "";
    suggestionsBar.innerHTML = "";
    chartMeta.textContent = "";
    statsGrid.innerHTML = "";
    chartSvg.innerHTML = "";
    setVisualControlsEnabled(false);
    return;
  }

  visualAnalysisState = visualAnalysis;
  visualNote.textContent = visualAnalysis.message || "";

  xAxisSelect.innerHTML = visualAnalysis.categorical_columns
    .map((column) => `<option value="${column.name}">${column.name}</option>`)
    .join("");

  yAxisSelect.innerHTML = visualAnalysis.numeric_columns
    .map((column) => `<option value="${column.name}">${column.name}</option>`)
    .join("");

  const defaultSelection = visualAnalysis.default_selection || {};
  if (defaultSelection.x_axis) {
    xAxisSelect.value = defaultSelection.x_axis;
  }
  if (defaultSelection.y_axis) {
    yAxisSelect.value = defaultSelection.y_axis;
  }

  renderSuggestionChips();
  visualPanel.classList.remove("hidden");
  setVisualControlsEnabled(true);
  renderVisualChart();
}

form.addEventListener("submit", async (event) => {
  event.preventDefault();

  const file = fileInput.files[0];
  if (!file) {
    setMessage("Selecciona un archivo antes de analizar.", "error");
    return;
  }

  if (file.size > maxUploadBytes) {
    setMessage(`El archivo supera el límite de ${maxUploadMb} MB.`, "error");
    return;
  }

  const formData = new FormData();
  formData.append("file", file);

  setMessage("Analizando documento...", "");
  results.classList.add("hidden");
  updateAiState(false, "");
  hideVisualAnalysis();

  try {
    const response = await fetch("/api/analyze", {
      method: "POST",
      body: formData,
    });

    const data = await response.json();
    if (!response.ok) {
      throw new Error(data.error || "No se pudo procesar el archivo.");
    }

    renderMeta(data);
    summaryText.textContent = data.summary;
    previewText.textContent = data.preview;
    currentContent = data.raw_text || data.preview || "";
    currentDocumentData = {
      name: data.name,
      type: data.type,
      size_human: data.size_human,
      analyzed_at: data.analyzed_at,
      approx_count_label: data.approx_count_label,
      approx_count: data.approx_count,
      summary: data.summary,
      summary_source: "local",
      preview: data.preview,
      content: currentContent,
      table_headers: data.table_headers || [],
      table_rows: data.table_rows || [],
      visual_analysis: data.visual_analysis || null,
      search_entries: data.search_entries || [],
    };
    resetChat();
    resetSearch();
    if (data.ollama_available) {
      setChatStatus(`Modelo disponible para chat: ${data.ollama_model}`);
      setSearchStatus(`Búsqueda con IA disponible con ${data.ollama_model}`);
    } else {
      setChatStatus("Ollama no está activo. El chat con el documento no estará disponible.");
      setSearchStatus("Puedes usar búsqueda exacta local. La búsqueda con IA requiere Ollama activo.");
    }

    if (data.visual_analysis) {
      renderVisualAnalysis(data.visual_analysis);
    }

    if (data.ollama_available) {
      updateAiState(true, `Modelo disponible: ${data.ollama_model}`);
    } else {
      updateAiState(false, "Ollama no está activo. El resumen básico sigue disponible.");
    }

    aiPanel.classList.remove("hidden");
    reportPanel.classList.remove("hidden");
    searchPanel.classList.remove("hidden");
    chatPanel.classList.remove("hidden");
    results.classList.remove("hidden");
    setReportStatus("El informe está listo para generarse en PDF, TXT o HTML.");
    setMessage("Análisis completado.", "success");
  } catch (error) {
    hideVisualAnalysis();
    aiPanel.classList.add("hidden");
    reportPanel.classList.add("hidden");
    searchPanel.classList.add("hidden");
    chatPanel.classList.add("hidden");
    setMessage(error.message, "error");
  }
});

aiButton.addEventListener("click", async () => {
  if (!currentContent) {
    setMessage("No hay contenido para enviar a la IA local.", "error");
    return;
  }

  aiButton.disabled = true;
  aiButton.textContent = "Generando...";
  aiNote.textContent = "Consultando Ollama en localhost:11434";

  try {
    const response = await fetch("/api/ai-summary", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify({ content: currentContent }),
    });

    const data = await response.json();
    if (!response.ok) {
      throw new Error(data.error || "No se pudo generar el resumen con IA.");
    }

    summaryText.textContent = data.summary;
    if (currentDocumentData) {
      currentDocumentData.summary = data.summary;
      currentDocumentData.summary_source = "ollama";
    }
    aiNote.textContent = `Resumen generado con ${data.model}`;
  } catch (error) {
    aiNote.textContent = error.message;
  } finally {
    aiButton.disabled = false;
    aiButton.textContent = "Resumen con IA";
  }
});

xAxisSelect.addEventListener("change", renderVisualChart);
yAxisSelect.addEventListener("change", renderVisualChart);

chartTypeButtons.forEach((button) => {
  button.addEventListener("click", () => {
    currentChartType = button.dataset.chartType;
    chartTypeButtons.forEach((item) => item.classList.toggle("active", item === button));
    renderVisualChart();
  });
});

expandChartButton.addEventListener("click", () => {
  const series = aggregateSelectedSeries();
  if (!series || !series.points.length) {
    return;
  }
  chartModal.classList.remove("hidden");
  chartModal.setAttribute("aria-hidden", "false");
  renderChartIntoModal(series);
});

closeChartModalButton.addEventListener("click", () => {
  chartModal.classList.add("hidden");
  chartModal.setAttribute("aria-hidden", "true");
});

chartModal.addEventListener("click", (event) => {
  if (event.target === chartModal) {
    chartModal.classList.add("hidden");
    chartModal.setAttribute("aria-hidden", "true");
  }
});

chatForm.addEventListener("submit", async (event) => {
  event.preventDefault();

  const question = chatInput.value.trim();
  if (!currentDocumentData) {
    setChatStatus("Carga un archivo antes de usar el chat con el documento.");
    return;
  }

  if (!question) {
    setChatStatus("Escribe una pregunta antes de continuar.");
    return;
  }

  if (!ollamaAvailable) {
    setChatStatus("Ollama no está activo. Inícialo en localhost:11434 para usar el chat.");
    return;
  }

  chatMessages.push({ role: "user", content: question });
  renderChatHistory();
  chatInput.value = "";
  chatSubmitButton.disabled = true;
  setChatStatus("Consultando el documento con Ollama...");

  try {
    const response = await fetch("/api/chat", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        question,
        document: currentDocumentData,
      }),
    });

    const data = await response.json();
    if (!response.ok) {
      throw new Error(data.error || "No se pudo responder la pregunta.");
    }

    chatMessages.push({ role: "assistant", content: data.answer });
    renderChatHistory();
    setChatStatus(`Respuesta generada con ${data.model}`);
  } catch (error) {
    chatMessages.push({ role: "assistant", content: error.message });
    renderChatHistory();
    setChatStatus("No se pudo completar la consulta.");
  } finally {
    chatSubmitButton.disabled = false;
  }
});

clearChatButton.addEventListener("click", () => {
  resetChat();
  if (currentDocumentData) {
    setChatStatus("Chat limpio. Puedes hacer una nueva pregunta sobre el archivo.");
  }
});

searchForm.addEventListener("submit", (event) => {
  event.preventDefault();

  const query = searchInput.value.trim();
  if (!currentDocumentData) {
    setSearchStatus("Carga un archivo antes de buscar en el documento.");
    return;
  }

  if (!query) {
    setSearchStatus("Escribe una palabra, frase o concepto para buscar.");
    return;
  }

  const normalizedQuery = query.toLowerCase();
  const fileType = currentDocumentData.type;
  const entries = currentDocumentData.search_entries || [];
  const matches = entries
    .filter((entry) => String(entry.text || "").toLowerCase().includes(normalizedQuery))
    .slice(0, 20)
    .map((entry) => ({
      meta: buildSearchMeta(entry, fileType),
      html: highlightMatch(String(entry.text || ""), query),
      rawText: String(entry.text || ""),
    }));

  renderSearchResults(matches);
  if (matches.length) {
    setSearchStatus(`Se encontraron ${matches.length} coincidencias.`);
  } else {
    setSearchStatus("No se encontraron coincidencias exactas.");
  }
});

aiSearchButton.addEventListener("click", async () => {
  const query = searchInput.value.trim();
  if (!currentDocumentData) {
    setSearchStatus("Carga un archivo antes de buscar en el documento.");
    return;
  }

  if (!query) {
    setSearchStatus("Escribe una palabra, frase o concepto para buscar.");
    return;
  }

  if (!ollamaAvailable) {
    setSearchStatus("Ollama no está activo. La búsqueda con IA no está disponible.");
    return;
  }

  aiSearchButton.disabled = true;
  setSearchStatus("Buscando información relacionada con IA...");

  try {
    const response = await fetch("/api/ai-search", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        query,
        document: currentDocumentData,
      }),
    });

    const data = await response.json();
    if (!response.ok) {
      throw new Error(data.error || "No se pudo completar la búsqueda con IA.");
    }

    renderSearchResults([
      {
        meta: `Resultado IA · ${data.model}`,
        html: escapeHtml(data.answer),
        rawText: data.answer,
      },
    ]);
    setSearchStatus("Búsqueda con IA completada.");
  } catch (error) {
    setSearchStatus(error.message);
  } finally {
    aiSearchButton.disabled = false;
  }
});

generateReportButton.addEventListener("click", async () => {
  if (!currentDocumentData) {
    setReportStatus("Carga un archivo antes de generar el informe.");
    return;
  }

  const selectedFormat = reportFormatSelect.value;
  generateReportButton.disabled = true;
  downloadReportButton.classList.add("hidden");
  setReportStatus(`Generando informe en ${selectedFormat.toUpperCase()}...`);

  try {
    const response = await fetch("/api/report", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        format: selectedFormat,
        document: currentDocumentData,
        chart: getCurrentChartExport(),
      }),
    });

    if (!response.ok) {
      const data = await response.json();
      throw new Error(data.error || "No se pudo generar el informe.");
    }

    if (currentReportBlob) {
      URL.revokeObjectURL(currentReportBlob);
    }

    const blob = await response.blob();
    const disposition = response.headers.get("Content-Disposition") || "";
    const filenameMatch = disposition.match(/filename="?([^"]+)"?/i);
    currentReportFilename = filenameMatch?.[1] || `${sanitizeFilename(currentDocumentData.name)}_informe.${selectedFormat}`;
    currentReportBlob = URL.createObjectURL(blob);
    downloadReportButton.classList.remove("hidden");
    setReportStatus(`Informe ${selectedFormat.toUpperCase()} generado. Ya puedes descargarlo.`);
  } catch (error) {
    setReportStatus(error.message);
  } finally {
    generateReportButton.disabled = false;
  }
});

downloadReportButton.addEventListener("click", () => {
  if (!currentReportBlob || !currentReportFilename) {
    setReportStatus("Genera un informe antes de descargarlo.");
    return;
  }
  triggerBlobDownload(currentReportBlob, currentReportFilename);
});

hideVisualAnalysis();
aiPanel.classList.add("hidden");
reportPanel.classList.add("hidden");
searchPanel.classList.add("hidden");
chatPanel.classList.add("hidden");
