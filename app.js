const STOOQ_DOWNLOAD_URL = "https://stooq.com/q/d/l/";
const CORS_PROXY_URL = "https://api.allorigins.win/raw?url=";

const rangeConfig = {
  "5y": { years: 5 },
  "3y": { years: 3 },
  "1y": { years: 1 },
  "12m": { months: 12 },
  AIF: { ytd: true },
  "6m": { months: 6 },
  "3m": { months: 3 },
  "1m": { months: 1 },
  "1sem": { days: 7 },
  "5d": { days: 5 },
  "1d": { days: 1 },
  "24h": { days: 1 },
  "8h": { intraday: true, label: "8 horas" },
  "1h": { intraday: true, label: "1 hora" },
  "30m": { intraday: true, label: "30 minutos" },
  "15m": { intraday: true, label: "15 minutos" }
};

const knownSymbols = [
  ["apple", "AAPL.US", "Apple Inc."],
  ["microsoft", "MSFT.US", "Microsoft Corporation"],
  ["amazon", "AMZN.US", "Amazon.com Inc."],
  ["google", "GOOGL.US", "Alphabet Inc."],
  ["alphabet", "GOOGL.US", "Alphabet Inc."],
  ["meta", "META.US", "Meta Platforms Inc."],
  ["tesla", "TSLA.US", "Tesla Inc."],
  ["nvidia", "NVDA.US", "NVIDIA Corporation"],
  ["ecopetrol", "EC.US", "Ecopetrol S.A. ADR"],
  ["bancolombia", "CIB.US", "Bancolombia S.A. ADR"],
  ["coca cola", "KO.US", "The Coca-Cola Company"],
  ["jpmorgan", "JPM.US", "JPMorgan Chase & Co."]
];

const els = {
  form: document.querySelector("#downloadForm"),
  query: document.querySelector("#queryInput"),
  searchButton: document.querySelector("#searchButton"),
  results: document.querySelector("#results"),
  symbol: document.querySelector("#symbolInput"),
  priceField: document.querySelector("#priceField"),
  range: document.querySelector("#rangeSelect"),
  dateFormat: document.querySelector("#dateFormat"),
  apiKey: document.querySelector("#apiKeyInput"),
  startDate: document.querySelector("#startDate"),
  endDate: document.querySelector("#endDate"),
  previewButton: document.querySelector("#previewButton"),
  previewBody: document.querySelector("#previewBody"),
  summarySymbol: document.querySelector("#summarySymbol"),
  summaryRows: document.querySelector("#summaryRows"),
  summaryFrom: document.querySelector("#summaryFrom"),
  summaryTo: document.querySelector("#summaryTo"),
  sourceStatus: document.querySelector("#sourceStatus")
};

let lastRows = [];

els.apiKey.value = localStorage.getItem("stooqApiKey") || "";

els.searchButton.addEventListener("click", searchSymbols);
els.query.addEventListener("keydown", (event) => {
  if (event.key === "Enter") {
    event.preventDefault();
    searchSymbols();
  }
});
els.range.addEventListener("change", syncCustomDates);
els.previewButton.addEventListener("click", previewSeries);
els.form.addEventListener("submit", async (event) => {
  event.preventDefault();
  await downloadExcel();
});
["input", "change"].forEach((eventName) => {
  [els.symbol, els.priceField, els.range, els.dateFormat, els.apiKey, els.startDate, els.endDate].forEach((element) => {
    element.addEventListener(eventName, () => {
      lastRows = [];
    });
  });
});
els.apiKey.addEventListener("change", () => {
  els.apiKey.value = cleanApiKey(els.apiKey.value);
  localStorage.setItem("stooqApiKey", els.apiKey.value);
});

syncCustomDates();

function searchSymbols() {
  const query = els.query.value.trim();
  if (!query) return;

  const normalized = query.toLowerCase();
  const exactTicker = normalizeSymbol(query);
  const matches = knownSymbols
    .filter(([key, symbol, name]) => key.includes(normalized) || symbol.toLowerCase().includes(normalized) || name.toLowerCase().includes(normalized))
    .slice(0, 6);

  if (!matches.some(([, symbol]) => symbol === exactTicker)) {
    matches.unshift([normalized, exactTicker, "Usar este ticker"]);
  }

  els.results.innerHTML = "";
  matches.slice(0, 6).forEach(([, symbol, name]) => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "result-button";
    button.innerHTML = `
      <strong>${escapeHtml(symbol)}</strong>
      <span>${escapeHtml(name)}</span>
      <small>Stooq</small>
    `;
    button.addEventListener("click", () => {
      els.symbol.value = symbol;
      els.sourceStatus.textContent = symbol;
      lastRows = [];
    });
    els.results.appendChild(button);
  });
}

async function previewSeries() {
  try {
    const rows = await loadSeries();
    lastRows = rows;
    renderPreview(rows);
  } catch (error) {
    showPreviewError(error.message);
  }
}

async function downloadExcel() {
  try {
    const rows = await loadSeries();
    lastRows = rows;
    renderPreview(rows);

    if (!window.XLSX) {
      throw new Error("No se cargo la libreria de Excel. Revisa la conexion a internet.");
    }

    const worksheet = XLSX.utils.json_to_sheet(rows, {
      header: ["FECHA", "PRECIO", "YT"]
    });
    worksheet["!cols"] = [{ wch: 14 }, { wch: 16 }, { wch: 18 }];

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Serie");
    XLSX.writeFile(workbook, buildFileName());
  } catch (error) {
    showPreviewError(error.message);
  }
}

async function loadSeries() {
  const symbol = normalizeSymbol(els.symbol.value);
  if (!symbol) throw new Error("Indica una cotizacion o busca una empresa primero.");

  const selectedRange = els.range.value;
  if (rangeConfig[selectedRange]?.intraday) {
    throw new Error(`El rango ${rangeConfig[selectedRange].label} necesita datos intradia. En GitHub Pages se requiere una API con servidor/proxy para ese nivel de detalle.`);
  }

  const { start, end } = getDateRange(selectedRange);
  const csv = await fetchCsvWithFallback(buildStooqUrl(symbol, start, end));
  const rows = normalizeRows(parseCsv(csv), els.priceField.value);
  if (!rows.length) {
    throw new Error("La fuente no devolvio datos. Prueba formato AAPL.US para acciones de EE. UU. o revisa que el ticker exista en Stooq.");
  }

  els.symbol.value = symbol;
  els.sourceStatus.textContent = symbol;
  return rows;
}

async function fetchCsvWithFallback(url) {
  try {
    const response = await fetch(url);
    if (!response.ok) throw new Error("Respuesta no valida desde Stooq.");
    return await response.text();
  } catch (directError) {
    const proxyUrl = `${CORS_PROXY_URL}${encodeURIComponent(url.href)}`;
    const response = await fetch(proxyUrl);
    if (!response.ok) {
      throw new Error("No se pudo descargar la serie historica. El navegador bloqueo la fuente y el proxy no respondio.");
    }
    return await response.text();
  }
}

function buildStooqUrl(symbol, start, end) {
  const url = new URL(STOOQ_DOWNLOAD_URL);
  url.searchParams.set("s", symbol.toLowerCase());
  url.searchParams.set("d1", compactDate(start));
  url.searchParams.set("d2", compactDate(end));
  url.searchParams.set("i", "d");
  const apiKey = cleanApiKey(els.apiKey.value);
  if (apiKey) {
    url.searchParams.set("apikey", apiKey);
  }
  return url;
}

function getDateRange(selected) {
  if (selected === "custom") {
    if (!els.startDate.value || !els.endDate.value) throw new Error("Elige fecha inicial y fecha final.");
    const start = new Date(`${els.startDate.value}T00:00:00`);
    const end = new Date(`${els.endDate.value}T23:59:59`);
    if (end <= start) throw new Error("La fecha final debe ser posterior a la inicial.");
    return { start, end };
  }

  const end = new Date();
  const start = new Date(end);
  const config = rangeConfig[selected];

  if (config.ytd) {
    start.setMonth(0, 1);
    start.setHours(0, 0, 0, 0);
  } else if (config.years) {
    start.setFullYear(start.getFullYear() - config.years);
  } else if (config.months) {
    start.setMonth(start.getMonth() - config.months);
  } else if (config.days) {
    start.setDate(start.getDate() - config.days);
  }

  return { start, end };
}

function parseCsv(csv) {
  if (/get your apikey|apikey/i.test(csv)) {
    throw new Error("Stooq solicita una API key. Abre https://stooq.com/q/d/?s=aapl.us&get_apikey, copia la clave y pegala en el campo API key de Stooq.");
  }

  const lines = csv.trim().split(/\r?\n/);
  if (lines.length < 2 || lines[0].toLowerCase().includes("no data")) return [];

  const headers = lines[0].split(",").map((header) => header.trim().toLowerCase());
  return lines.slice(1).map((line) => {
    const values = line.split(",");
    return headers.reduce((row, header, index) => {
      row[header] = values[index];
      return row;
    }, {});
  });
}

function normalizeRows(records, field) {
  const key = field === "adjclose" ? "close" : field;
  const rawRows = records
    .map((record) => ({
      date: parseDate(record.date),
      price: Number(record[key])
    }))
    .filter((row) => row.date && Number.isFinite(row.price));

  return rawRows.map((row, index) => {
    const previous = rawRows[index - 1]?.price;
    const yt = previous && previous > 0 && row.price > 0 ? Math.log(row.price / previous) : "";
    return {
      FECHA: formatDate(row.date, els.dateFormat.value),
      PRECIO: Number(row.price.toFixed(6)),
      YT: yt === "" ? "" : Number(yt.toFixed(10))
    };
  });
}

function renderPreview(rows) {
  els.summarySymbol.textContent = els.symbol.value.trim().toUpperCase() || "-";
  els.summaryRows.textContent = String(rows.length);
  els.summaryFrom.textContent = rows[0]?.FECHA || "-";
  els.summaryTo.textContent = rows[rows.length - 1]?.FECHA || "-";

  els.previewBody.innerHTML = "";
  rows.slice(0, 12).forEach((row) => {
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td>${escapeHtml(row.FECHA)}</td>
      <td>${row.PRECIO}</td>
      <td>${row.YT}</td>
    `;
    els.previewBody.appendChild(tr);
  });
}

function showPreviewError(message) {
  els.previewBody.innerHTML = `<tr><td colspan="3">${escapeHtml(message)}</td></tr>`;
}

function syncCustomDates() {
  const custom = els.range.value === "custom";
  document.querySelectorAll(".custom-date").forEach((field) => {
    field.classList.toggle("is-hidden", !custom);
  });
}

function normalizeSymbol(value) {
  const symbol = value.trim().toUpperCase();
  if (!symbol) return "";
  if (symbol.startsWith("^") || symbol.includes(".") || symbol.includes("=")) return symbol;
  return `${symbol}.US`;
}

function cleanApiKey(value) {
  const raw = value.trim();
  if (!raw) return "";
  try {
    const url = new URL(raw);
    return url.searchParams.get("apikey") || raw;
  } catch {
    return raw;
  }
}

function parseDate(value) {
  if (!value) return null;
  const [year, month, day] = value.split("-").map(Number);
  if (!year || !month || !day) return null;
  return new Date(year, month - 1, day);
}

function compactDate(date) {
  const yyyy = String(date.getFullYear());
  const mm = String(date.getMonth() + 1).padStart(2, "0");
  const dd = String(date.getDate()).padStart(2, "0");
  return `${yyyy}${mm}${dd}`;
}

function formatDate(date, format) {
  const yyyy = String(date.getFullYear());
  const mm = String(date.getMonth() + 1).padStart(2, "0");
  const dd = String(date.getDate()).padStart(2, "0");

  if (format === "yyyy/mm/dd") return `${yyyy}/${mm}/${dd}`;
  if (format === "dd-mm-yyyy") return `${dd}-${mm}-${yyyy}`;
  if (format === "dd/mm/yyyy") return `${dd}/${mm}/${yyyy}`;
  return `${yyyy}-${mm}-${dd}`;
}

function buildFileName() {
  const symbol = els.symbol.value.trim().toUpperCase().replace(/[^A-Z0-9.-]/g, "_");
  const range = els.range.value.replace(/[^A-Za-z0-9]/g, "_");
  return `${symbol || "serie"}_${range}_historico.xlsx`;
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}
