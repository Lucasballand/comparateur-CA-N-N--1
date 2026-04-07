const state = {
  files: [],
  stores: new Map(),
  months: [],
  selectedStores: new Set(),
  selectedMonths: new Set(),
  familySearch: "",
  duplicateStores: new Map(),
  parseIssues: [],
};

const monthNames = [
  "Janvier", "Février", "Mars", "Avril", "Mai", "Juin",
  "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre"
];

const dom = {
  fileInput: document.getElementById("fileInput"),
  loadDemoBtn: document.getElementById("loadDemoBtn"),
  resetFiltersBtn: document.getElementById("resetFiltersBtn"),
  toggleAllStoresBtn: document.getElementById("toggleAllStoresBtn"),
  toggleAllMonthsBtn: document.getElementById("toggleAllMonthsBtn"),
  exportMonthlyCsvBtn: document.getElementById("exportMonthlyCsvBtn"),
  exportFamiliesCsvBtn: document.getElementById("exportFamiliesCsvBtn"),
  familySearchInput: document.getElementById("familySearchInput"),
  fileList: document.getElementById("fileList"),
  warningBox: document.getElementById("warningBox"),
  fileCount: document.getElementById("fileCount"),
  storeCount: document.getElementById("storeCount"),
  periodCount: document.getElementById("periodCount"),
  storeFilters: document.getElementById("storeFilters"),
  monthFilters: document.getElementById("monthFilters"),
  selectionSummary: document.getElementById("selectionSummary"),
  totalCurrent: document.getElementById("totalCurrent"),
  totalPrevious: document.getElementById("totalPrevious"),
  totalDelta: document.getElementById("totalDelta"),
  totalDeltaPct: document.getElementById("totalDeltaPct"),
  storeResultsBody: document.getElementById("storeResultsBody"),
  monthlyResultsBody: document.getElementById("monthlyResultsBody"),
  familyResultsBody: document.getElementById("familyResultsBody"),
  dropzone: document.querySelector(".dropzone"),
};

bootstrap();

function bootstrap() {
  dom.fileInput.addEventListener("change", async (event) => {
    const files = Array.from(event.target.files || []);
    await ingestFiles(files, false);
    dom.fileInput.value = "";
  });

  dom.loadDemoBtn.addEventListener("click", async () => {
    const demoPaths = [
      "./demo/CHOLET_CA_FAMILLE_mars_2026.xlsx",
      "./demo/BRETAGNE_CA_FAMILLE_mars_2026.xlsx",
    ];

    const demoFiles = [];
    for (const path of demoPaths) {
      const response = await fetch(path);
      if (!response.ok) {
        alert("Les fichiers de démo sont absents. Tu peux simplement charger tes propres exports Excel.");
        return;
      }
      const blob = await response.blob();
      const name = path.split("/").pop();
      demoFiles.push(new File([blob], name, { type: blob.type || "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    }

    await ingestFiles(demoFiles, true);
  });

  dom.resetFiltersBtn.addEventListener("click", () => {
    state.selectedStores = new Set(state.stores.keys());
    state.selectedMonths = new Set(state.months.map((month) => month.key));
    state.familySearch = "";
    dom.familySearchInput.value = "";
    renderAll();
  });

  dom.toggleAllStoresBtn.addEventListener("click", () => {
    toggleSelection(state.selectedStores, Array.from(state.stores.keys()));
    renderAll();
  });

  dom.toggleAllMonthsBtn.addEventListener("click", () => {
    toggleSelection(state.selectedMonths, state.months.map((month) => month.key));
    renderAll();
  });

  dom.familySearchInput.addEventListener("input", (event) => {
    state.familySearch = event.target.value.trim().toLowerCase();
    renderFamilyTable();
  });

  dom.exportMonthlyCsvBtn.addEventListener("click", () => {
    const rows = buildMonthlyRows();
    exportCsv("detail-mensuel-ca.csv", rows, ["Mois", "CA N", "CA N-1", "Écart", "Évolution %"]);
  });

  dom.exportFamiliesCsvBtn.addEventListener("click", () => {
    const rows = buildFamilyRows().map((item) => ({
      famille: item.family,
      current: round2(item.current),
      previous: round2(item.previous),
      delta: round2(item.delta),
      deltaPct: round2(item.deltaPct),
    }));
    exportCsv("detail-familles-ca.csv", rows, ["Famille", "CA N", "CA N-1", "Écart", "Évolution %"]);
  });

  setupDragAndDrop();
  renderAll();
}

function setupDragAndDrop() {
  ["dragenter", "dragover"].forEach((eventName) => {
    dom.dropzone.addEventListener(eventName, (event) => {
      event.preventDefault();
      dom.dropzone.classList.add("dragover");
    });
  });

  ["dragleave", "drop"].forEach((eventName) => {
    dom.dropzone.addEventListener(eventName, (event) => {
      event.preventDefault();
      dom.dropzone.classList.remove("dragover");
    });
  });

  dom.dropzone.addEventListener("drop", async (event) => {
    const files = Array.from(event.dataTransfer?.files || []).filter((file) => /\.xlsx?$/.test(file.name.toLowerCase()));
    await ingestFiles(files, false);
  });
}

async function ingestFiles(files, replaceExisting = false) {
  if (!files.length) {
    return;
  }

  if (typeof XLSX === "undefined") {
    alert("La librairie Excel n'est pas encore chargée. Recharge la page et réessaie.");
    return;
  }

  if (replaceExisting) {
    state.files = [];
    state.parseIssues = [];
  }

  const parsedFiles = [];

  for (const file of files) {
    try {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: "array" });
      const parsedFile = parseWorkbook(workbook, file.name);
      parsedFiles.push(parsedFile);

      if (!parsedFile.stores.length) {
        state.parseIssues.push(`Aucun magasin détecté dans ${file.name}. Vérifie la structure du fichier ou utilise la dernière version de l'outil.`);
      }
    } catch (error) {
      console.error(error);
      state.parseIssues.push(`Impossible de lire ${file.name}. Le fichier est peut-être corrompu ou dans un format non supporté.`);
    }
  }

  state.files = replaceExisting ? parsedFiles : [...state.files, ...parsedFiles];
  rebuildStateFromFiles();
  renderAll();
}

function parseWorkbook(workbook, fileName) {
  const stores = [];

  workbook.SheetNames.forEach((sheetName) => {
    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, {
      header: 1,
      raw: true,
      defval: null,
      blankrows: true,
    });

    if (!rows.length) return;

    const headerRowIndex = rows.findIndex((row) => {
      const first = normalizeCellText(row?.[0]).toUpperCase();
      const second = normalizeCellText(row?.[1]).toUpperCase();
      return first === "FAMILLE" && second === "SOUS-FAMILLE";
    });

    if (headerRowIndex === -1) {
      return;
    }

    const storeHeaderRowIndex = Math.max(0, headerRowIndex - 1);
    const storeHeaderRow = rows[storeHeaderRowIndex] || [];
    const typeHeaderRow = rows[headerRowIndex] || [];
    const maxColumns = Math.max(...rows.map((row) => row.length), 0);
    const storeStarts = [];

    for (let col = 0; col < maxColumns; col += 1) {
      const value = normalizeCellText(storeHeaderRow[col]).toUpperCase();
      if (value.startsWith("FLY ")) {
        storeStarts.push(col);
      }
    }

    storeStarts.forEach((startCol, index) => {
      const nextStart = storeStarts[index + 1] ?? maxColumns;
      const storeName = normalizeCellText(storeHeaderRow[startCol]);
      const monthColumns = [];

      for (let col = startCol + 2; col < nextStart; col += 2) {
        const header = normalizeCellText(storeHeaderRow[col]);
        const headerType = normalizeCellText(typeHeaderRow[col]).toUpperCase();
        if (!header || headerType !== "CA") continue;

        const parsedMonth = parseMonthHeader(header);
        if (!parsedMonth) continue;

        monthColumns.push({
          ...parsedMonth,
          currentCol: col,
          previousCol: col + 1,
        });
      }

      if (!storeName || !monthColumns.length) {
        return;
      }

      const families = [];

      for (let rowIndex = headerRowIndex + 1; rowIndex < rows.length; rowIndex += 1) {
        const row = rows[rowIndex] || [];
        const familyCell = normalizeCellText(row[0]);
        const subFamilyCell = normalizeCellText(row[1]);

        if (!familyCell || subFamilyCell) continue;
        if (!hasAnyNumericInRange(row, startCol, nextStart - 1)) continue;

        const monthValues = {};
        monthColumns.forEach((month) => {
          monthValues[month.key] = {
            current: toNumber(row[month.currentCol]),
            previous: toNumber(row[month.previousCol]),
          };
        });

        families.push({
          family: familyCell,
          totalCurrent: toNumber(row[startCol]),
          totalPrevious: toNumber(row[startCol + 1]),
          months: monthValues,
        });
      }

      if (!families.length) {
        return;
      }

      stores.push({
        fileName,
        sheetName,
        storeName,
        months: monthColumns.map(({ key, label, year, month }) => ({ key, label, year, month })),
        families,
      });
    });
  });

  return { fileName, stores };
}

function rebuildStateFromFiles() {
  const mergedStores = new Map();
  const monthMap = new Map();
  const duplicateStoreMap = new Map();

  state.files.forEach((file) => {
    file.stores.forEach((storeEntry) => {
      const storeName = storeEntry.storeName;
      const existing = mergedStores.get(storeName) || {
        name: storeName,
        sources: [],
        families: new Map(),
        months: new Map(),
      };

      existing.sources.push(`${storeEntry.fileName} / ${storeEntry.sheetName}`);

      if (existing.sources.length > 1) {
        duplicateStoreMap.set(storeName, existing.sources);
      }

      storeEntry.months.forEach((month) => {
        existing.months.set(month.key, month);
        if (!monthMap.has(month.key)) {
          monthMap.set(month.key, month);
        }
      });

      storeEntry.families.forEach((family) => {
        const familyEntry = existing.families.get(family.family) || {
          family: family.family,
          months: new Map(),
        };

        Object.entries(family.months).forEach(([monthKey, values]) => {
          const currentValues = familyEntry.months.get(monthKey) || { current: 0, previous: 0 };
          currentValues.current += toNumber(values.current);
          currentValues.previous += toNumber(values.previous);
          familyEntry.months.set(monthKey, currentValues);
        });

        existing.families.set(family.family, familyEntry);
      });

      mergedStores.set(storeName, existing);
    });
  });

  const sortedMonths = Array.from(monthMap.values()).sort((a, b) => a.key.localeCompare(b.key));

  state.stores = mergedStores;
  state.months = sortedMonths;
  state.duplicateStores = duplicateStoreMap;

  if (!state.selectedStores.size || Array.from(state.selectedStores).some((name) => !state.stores.has(name))) {
    state.selectedStores = new Set(state.stores.keys());
  }

  if (!state.selectedMonths.size || Array.from(state.selectedMonths).some((key) => !monthMap.has(key))) {
    state.selectedMonths = new Set(sortedMonths.map((month) => month.key));
  }
}

function renderAll() {
  renderUploadSummary();
  renderWarnings();
  renderStoreFilters();
  renderMonthFilters();
  renderSummaryCards();
  renderStoreTable();
  renderMonthlyTable();
  renderFamilyTable();
}

function renderUploadSummary() {
  dom.fileCount.textContent = String(state.files.length);
  dom.storeCount.textContent = String(state.stores.size);
  dom.periodCount.textContent = String(state.months.length);

  if (!state.files.length) {
    dom.fileList.className = "file-list empty-state";
    dom.fileList.textContent = "Aucun fichier chargé.";
    return;
  }

  dom.fileList.className = "file-list";
  dom.fileList.innerHTML = state.files.map((file) => {
    const storeCount = file.stores.length;
    return `<div class="file-chip"><strong>${escapeHtml(file.fileName)}</strong><small>${storeCount} magasin${storeCount > 1 ? "s" : ""}</small></div>`;
  }).join("");
}

function renderWarnings() {
  const duplicateItems = Array.from(state.duplicateStores.entries())
    .map(([storeName, sources]) => `<li><strong>${escapeHtml(storeName)}</strong> détecté dans ${sources.length} source(s) : ${escapeHtml(sources.join(" | "))}</li>`)
    .join("");

  const parseItems = state.parseIssues
    .map((message) => `<li>${escapeHtml(message)}</li>`)
    .join("");

  if (!duplicateItems && !parseItems) {
    dom.warningBox.classList.add("hidden");
    dom.warningBox.textContent = "";
    return;
  }

  dom.warningBox.classList.remove("hidden");
  dom.warningBox.innerHTML = `
    <strong>Points d'attention :</strong>
    <ul>
      ${duplicateItems}
      ${parseItems}
    </ul>
  `;
}

function renderStoreFilters() {
  if (!state.stores.size) {
    dom.storeFilters.className = "checkbox-grid empty-state small";
    dom.storeFilters.textContent = "Charge d'abord un fichier.";
    return;
  }

  dom.storeFilters.className = "checkbox-grid";
  dom.storeFilters.innerHTML = Array.from(state.stores.keys()).sort().map((storeName) => {
    const id = `store-${slugify(storeName)}`;
    const checked = state.selectedStores.has(storeName) ? "checked" : "";
    return `
      <div class="checkbox-chip">
        <input id="${id}" type="checkbox" value="${escapeHtml(storeName)}" ${checked} />
        <label for="${id}">${escapeHtml(storeName)}</label>
      </div>
    `;
  }).join("");

  dom.storeFilters.querySelectorAll("input[type='checkbox']").forEach((input) => {
    input.addEventListener("change", (event) => {
      const value = event.target.value;
      if (event.target.checked) {
        state.selectedStores.add(value);
      } else {
        state.selectedStores.delete(value);
      }
      renderAll();
    });
  });
}

function renderMonthFilters() {
  if (!state.months.length) {
    dom.monthFilters.className = "checkbox-grid empty-state small";
    dom.monthFilters.textContent = "Charge d'abord un fichier.";
    return;
  }

  dom.monthFilters.className = "checkbox-grid";
  dom.monthFilters.innerHTML = state.months.map((month) => {
    const id = `month-${month.key}`;
    const checked = state.selectedMonths.has(month.key) ? "checked" : "";
    return `
      <div class="checkbox-chip">
        <input id="${id}" type="checkbox" value="${month.key}" ${checked} />
        <label for="${id}">${escapeHtml(month.label)}</label>
      </div>
    `;
  }).join("");

  dom.monthFilters.querySelectorAll("input[type='checkbox']").forEach((input) => {
    input.addEventListener("change", (event) => {
      const value = event.target.value;
      if (event.target.checked) {
        state.selectedMonths.add(value);
      } else {
        state.selectedMonths.delete(value);
      }
      renderAll();
    });
  });
}

function renderSummaryCards() {
  const totals = computeSelectedTotals();
  const storeCount = state.selectedStores.size;
  const monthCount = state.selectedMonths.size;
  dom.selectionSummary.textContent = `${storeCount} magasin${storeCount > 1 ? "s" : ""} sélectionné${storeCount > 1 ? "s" : ""} · ${monthCount} mois sélectionné${monthCount > 1 ? "s" : ""}`;

  setMetric(dom.totalCurrent, formatCurrency(totals.current), totals.current - totals.previous);
  setMetric(dom.totalPrevious, formatCurrency(totals.previous));
  setMetric(dom.totalDelta, formatCurrency(totals.delta), totals.delta);
  setMetric(dom.totalDeltaPct, formatPercent(totals.deltaPct), totals.delta);
}

function renderStoreTable() {
  const rows = Array.from(state.stores.values())
    .filter((store) => state.selectedStores.has(store.name))
    .map((store) => {
      const totals = computeStoreTotals(store);
      return { store: store.name, ...totals };
    })
    .sort((a, b) => b.current - a.current);

  if (!rows.length) {
    dom.storeResultsBody.innerHTML = `<tr><td colspan="5" class="empty-state small">Aucune donnée disponible.</td></tr>`;
    return;
  }

  dom.storeResultsBody.innerHTML = rows.map((row) => `
    <tr>
      <td>${escapeHtml(row.store)}</td>
      <td>${formatCurrency(row.current)}</td>
      <td>${formatCurrency(row.previous)}</td>
      <td class="${row.delta >= 0 ? "delta-positive" : "delta-negative"}">${formatCurrency(row.delta)}</td>
      <td class="${row.delta >= 0 ? "delta-positive" : "delta-negative"}">${formatPercent(row.deltaPct)}</td>
    </tr>
  `).join("");
}

function renderMonthlyTable() {
  const rows = buildMonthlyRows();

  if (!rows.length) {
    dom.monthlyResultsBody.innerHTML = `<tr><td colspan="5" class="empty-state small">Aucune donnée disponible.</td></tr>`;
    return;
  }

  dom.monthlyResultsBody.innerHTML = rows.map((row) => `
    <tr>
      <td>${escapeHtml(row.label)}</td>
      <td>${formatCurrency(row.current)}</td>
      <td>${formatCurrency(row.previous)}</td>
      <td class="${row.delta >= 0 ? "delta-positive" : "delta-negative"}">${formatCurrency(row.delta)}</td>
      <td class="${row.delta >= 0 ? "delta-positive" : "delta-negative"}">${formatPercent(row.deltaPct)}</td>
    </tr>
  `).join("");
}

function renderFamilyTable() {
  const rows = buildFamilyRows();

  if (!rows.length) {
    dom.familyResultsBody.innerHTML = `<tr><td colspan="5" class="empty-state small">Aucune donnée disponible.</td></tr>`;
    return;
  }

  dom.familyResultsBody.innerHTML = rows.map((row) => `
    <tr>
      <td>${escapeHtml(row.family)}</td>
      <td>${formatCurrency(row.current)}</td>
      <td>${formatCurrency(row.previous)}</td>
      <td class="${row.delta >= 0 ? "delta-positive" : "delta-negative"}">${formatCurrency(row.delta)}</td>
      <td class="${row.delta >= 0 ? "delta-positive" : "delta-negative"}">${formatPercent(row.deltaPct)}</td>
    </tr>
  `).join("");
}

function buildMonthlyRows() {
  return state.months
    .filter((month) => state.selectedMonths.has(month.key))
    .map((month) => {
      let current = 0;
      let previous = 0;

      state.selectedStores.forEach((storeName) => {
        const store = state.stores.get(storeName);
        if (!store) return;

        store.families.forEach((family) => {
          const values = family.months.get(month.key);
          current += toNumber(values?.current);
          previous += toNumber(values?.previous);
        });
      });

      const delta = current - previous;
      return {
        key: month.key,
        label: month.label,
        current,
        previous,
        delta,
        deltaPct: previous === 0 ? 0 : (delta / previous) * 100,
      };
    });
}

function buildFamilyRows() {
  const familyMap = new Map();

  state.selectedStores.forEach((storeName) => {
    const store = state.stores.get(storeName);
    if (!store) return;

    store.families.forEach((family) => {
      const familyTotals = familyMap.get(family.family) || { family: family.family, current: 0, previous: 0 };
      state.selectedMonths.forEach((monthKey) => {
        const values = family.months.get(monthKey);
        familyTotals.current += toNumber(values?.current);
        familyTotals.previous += toNumber(values?.previous);
      });
      familyMap.set(family.family, familyTotals);
    });
  });

  return Array.from(familyMap.values())
    .map((item) => {
      const delta = item.current - item.previous;
      return {
        ...item,
        delta,
        deltaPct: item.previous === 0 ? 0 : (delta / item.previous) * 100,
      };
    })
    .filter((item) => {
      if (!state.familySearch) return true;
      return item.family.toLowerCase().includes(state.familySearch);
    })
    .sort((a, b) => b.current - a.current);
}

function computeSelectedTotals() {
  let current = 0;
  let previous = 0;

  state.selectedStores.forEach((storeName) => {
    const store = state.stores.get(storeName);
    if (!store) return;

    const totals = computeStoreTotals(store);
    current += totals.current;
    previous += totals.previous;
  });

  const delta = current - previous;
  return {
    current,
    previous,
    delta,
    deltaPct: previous === 0 ? 0 : (delta / previous) * 100,
  };
}

function computeStoreTotals(store) {
  let current = 0;
  let previous = 0;

  store.families.forEach((family) => {
    state.selectedMonths.forEach((monthKey) => {
      const values = family.months.get(monthKey);
      current += toNumber(values?.current);
      previous += toNumber(values?.previous);
    });
  });

  const delta = current - previous;
  return {
    current,
    previous,
    delta,
    deltaPct: previous === 0 ? 0 : (delta / previous) * 100,
  };
}

function parseMonthHeader(header) {
  const match = header.match(/(\d{4})\s+(\d{1,2})/);
  if (!match) return null;
  const year = Number(match[1]);
  const month = Number(match[2]);
  if (!Number.isInteger(year) || !Number.isInteger(month) || month < 1 || month > 12) {
    return null;
  }
  const key = `${year}-${String(month).padStart(2, "0")}`;
  return {
    key,
    year,
    month,
    label: `${monthNames[month - 1]} ${year}`,
  };
}

function hasAnyNumericInRange(row, startCol, endCol) {
  for (let col = startCol; col <= endCol; col += 1) {
    if (isNumericLike(row[col])) {
      return true;
    }
  }
  return false;
}

function isNumericLike(value) {
  if (value === null || value === undefined || value === "") return false;
  if (typeof value === "number") return Number.isFinite(value);
  const cleaned = String(value).replace(/\s/g, "").replace(/€/g, "").replace(/,/g, ".");
  if (!cleaned) return false;
  const parsed = Number(cleaned);
  return Number.isFinite(parsed);
}

function normalizeCellText(value) {
  if (value === null || value === undefined) return "";
  return String(value).replace(/\s+/g, " ").trim();
}

function toNumber(value) {
  if (value === null || value === undefined || value === "") return 0;
  if (typeof value === "number") return Number.isFinite(value) ? value : 0;
  const cleaned = String(value).replace(/\s/g, "").replace(/€/g, "").replace(/,/g, ".");
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : 0;
}

function round2(value) {
  return Math.round((value + Number.EPSILON) * 100) / 100;
}

function formatCurrency(value) {
  return new Intl.NumberFormat("fr-FR", { style: "currency", currency: "EUR" }).format(round2(value));
}

function formatPercent(value) {
  return `${new Intl.NumberFormat("fr-FR", { minimumFractionDigits: 1, maximumFractionDigits: 1 }).format(round2(value))} %`;
}

function toggleSelection(selectionSet, fullList) {
  if (selectionSet.size === fullList.length) {
    selectionSet.clear();
  } else {
    selectionSet.clear();
    fullList.forEach((item) => selectionSet.add(item));
  }
}

function setMetric(element, value, delta = null) {
  element.textContent = value;
  element.classList.remove("delta-positive", "delta-negative");
  if (delta === null) return;
  element.classList.add(delta >= 0 ? "delta-positive" : "delta-negative");
}

function exportCsv(fileName, rows, headers) {
  if (!rows.length) {
    alert("Aucune donnée à exporter avec la sélection actuelle.");
    return;
  }

  const mappedRows = rows.map((row) => Object.values(row));
  const csvLines = [headers.join(";"), ...mappedRows.map((values) => values.map(csvEscape).join(";"))];
  const blob = new Blob(["\uFEFF" + csvLines.join("\n")], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

function csvEscape(value) {
  const stringValue = String(value ?? "");
  if (/[";\n]/.test(stringValue)) {
    return `"${stringValue.replace(/"/g, '""')}"`;
  }
  return stringValue;
}

function slugify(value) {
  return value.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-z0-9]+/g, "-").replace(/(^-|-$)/g, "");
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}
