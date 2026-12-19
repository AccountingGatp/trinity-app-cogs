"use strict";

(() => {
  const fileInput = document.getElementById("source-file");
  const processButton = document.getElementById("process-button");
  const clearButton = document.getElementById("clear-button");
  const downloadButton = document.getElementById("download-button");
  const fileName = document.getElementById("file-name");
  const filePrompt = document.getElementById("file-prompt");
  const processStatus = document.getElementById("process-status");
  const resultsSection = document.getElementById("results-section");
  const validationPanel = document.getElementById("validation-panel");
  const tableContainer = document.getElementById("table-container");
  const tableSearch = document.getElementById("table-search");
  const billNoSearch = document.getElementById("billno-search");
  const billNoSearchControl = document.getElementById("billno-search-control");
  const billNoSearchClear = document.getElementById("billno-search-clear");
  const searchLabel = document.getElementById("search-label");
  const summaryDetail = document.getElementById("summary-detail");
  const classFilterPopover = document.getElementById("class-filter-popover");
  const classFilterSelectAll = document.getElementById("class-filter-select-all");
  const classFilterValues = ["Consolidated:FPCC", "Consolidated:Sagebrush Health", "Consolidated:Non 340B"];
  let pendingClassValues = new Set(classFilterValues);
  let appliedBillClasses = null;
  let appliedCreditClasses = null;
  let classFilterTrigger = null;

  const BILL_HEADERS = ["Bill Date", "Bill no", "Description", "Vendor name", "Class", "Account", "Amount"];
  const CREDIT_HEADERS = ["Credit Date", "Ref no", "Description", "Vendor name", "Class", "Account", "Amount"];
  const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
  const VENDOR_MAP = {
    fpcc: { vendor: "FPCC", className: "Consolidated:FPCC", account: "Medical Supplies" },
    sagebrush: { vendor: "SAGEBRUSH HEALTH", className: "Consolidated:Sagebrush Health", account: "Medical Supplies" }
  };
  let selectedFile = null;
  let result = null;
  let activeSheet = "bills";

  function isNull(value) {
    return value === null || value === undefined || String(value).trim() === "" || String(value).trim().toUpperCase() === "NULL";
  }

  function cleanText(value) {
    return isNull(value) ? "" : String(value).trim();
  }

  function isEmptyRow(row) {
    return !row || row.every(isNull);
  }

  function normalizeName(value) {
    return cleanText(value).toLowerCase().replace(/[\s_-]+/g, "");
  }

  function parseDate(value) {
    if (value instanceof Date && !Number.isNaN(value.getTime())) {
      return new Date(Date.UTC(value.getFullYear(), value.getMonth(), value.getDate()));
    }
    if (typeof value === "number" && Number.isFinite(value)) {
      const date = new Date(EXCEL_EPOCH + Math.round(value) * 86400000);
      return Number.isNaN(date.getTime()) ? null : date;
    }

    const text = cleanText(value);
    if (!text) return null;

    let match = text.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
    if (match) return makeDate(Number(match[1]), Number(match[2]), Number(match[3]));

    match = text.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/);
    if (match) {
      const year = normalizeYear(Number(match[3]));
      return makeDate(year, Number(match[1]), Number(match[2]));
    }

    const parsed = new Date(text);
    if (!Number.isNaN(parsed.getTime())) {
      return new Date(Date.UTC(parsed.getFullYear(), parsed.getMonth(), parsed.getDate()));
    }
    return null;
  }

  function normalizeYear(year) {
    return year < 100 ? (year < 50 ? 2000 + year : 1900 + year) : year;
  }

  function makeDate(year, month, day) {
    const date = new Date(Date.UTC(year, month - 1, day));
    if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return null;
    return date;
  }

  function excelSerial(date) {
    return Math.round((Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate()) - EXCEL_EPOCH) / 86400000);
  }

  function parseAmount(value) {
    if (isNull(value)) return 0;
    if (typeof value === "number" && Number.isFinite(value)) return value;
    let text = String(value).trim().replace(/[$,\s]/g, "");
    const negativeParens = /^\(.*\)$/.test(text);
    if (negativeParens) text = text.slice(1, -1);
    const amount = Number(text);
    if (!Number.isFinite(amount)) return null;
    return negativeParens ? -amount : amount;
  }

  function vendorFor(value) {
    const entity = cleanText(value);
    if (!entity) return { vendor: "AmeriSource", className: "Consolidated:Non 340B", account: "Medical Supplies" };
    const key = normalizeName(entity);
    if (key === "fpcc") return VENDOR_MAP.fpcc;
    if (key === "sagebrush") return VENDOR_MAP.sagebrush;
    return null;
  }

  function summaryOutputRow(date, rxNumber, description, coveredEntity, vendor, amount) {
    return {
      date,
      reference: date && rxNumber ? `${rxNumber}${excelSerial(date)}` : "",
      description,
      vendor: vendor ? vendor.vendor : coveredEntity,
      className: vendor ? vendor.className : "",
      account: vendor ? vendor.account : "",
      amount: Math.abs(amount)
    };
  }

  function headerRowIndex(rows) {
    for (let index = 0; index < Math.min(rows.length, 50); index += 1) {
      if (normalizeName(rows[index]?.[0]) === "datefilled") return index;
    }
    return -1;
  }

  function rowDateValue(date) {
    return date;
  }

  function sortRows(rows, dateProperty, numberProperty) {
    rows.sort((a, b) => a[dateProperty].getTime() - b[dateProperty].getTime()
      || a[numberProperty].localeCompare(b[numberProperty], undefined, { numeric: true }));
  }

  function money(value) {
    return Number(value).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function sum(rows) {
    return rows.reduce((total, row) => total + row.amount, 0);
  }

  function roundCents(value) {
    return Math.round((value + Number.EPSILON) * 100) / 100;
  }

  function processRows(rows) {
    const start = headerRowIndex(rows) + 1;
    const sourceRows = rows.map((row, index) => ({ row, index }))
      .slice(start)
      .filter(item => !isEmptyRow(item.row));
    const bills = [];
    const credits = [];
    const zeroCogsRows = [];
    const fpccUntaggedRows = [];
    const sagebrushRows = [];
    const errors = [];
    let sourceTotal = 0;
    let zeroCount = 0;
    let fpccUntagged = 0;
    let sagebrushCount = 0;

    sourceRows.forEach(item => {
      const row = item.row;
      const sourceRowNumber = item.index + 1;
      const date = parseDate(row[0]);
      const rxNumber = cleanText(row[1]);
      const description = cleanText(row[2]);
      const coveredEntity = cleanText(row[19]);
      const amount = parseAmount(row[21]);

      if (!date) errors.push(`Row ${sourceRowNumber}: DateFilled (column A) is missing or invalid.`);
      if (!rxNumber) errors.push(`Row ${sourceRowNumber}: Rxnumber (column B) is missing.`);
      if (amount === null) errors.push(`Row ${sourceRowNumber}: COGS (column V) is not a valid number.`);

      const vendor = vendorFor(coveredEntity);
      if (!vendor) errors.push(`Row ${sourceRowNumber}: unsupported CoveredEntity "${coveredEntity}" (column T).`);

      if (amount === null) return;
      sourceTotal += amount;
      if (amount === 0) {
        zeroCount += 1;
        zeroCogsRows.push({
          date,
          reference: date && rxNumber ? `${rxNumber}${excelSerial(date)}` : "",
          description,
          vendor: vendor ? vendor.vendor : coveredEntity,
          className: vendor ? vendor.className : "",
          account: vendor ? vendor.account : "",
          amount
        });
      }
      if (!coveredEntity && /FPCC|FPPC/i.test(description)) {
        fpccUntagged += 1;
        fpccUntaggedRows.push(summaryOutputRow(date, rxNumber, description, coveredEntity, vendor, amount));
      }
      if (normalizeName(coveredEntity) === "sagebrush") {
        sagebrushCount += 1;
        sagebrushRows.push(summaryOutputRow(date, rxNumber, description, coveredEntity, vendor, amount));
      }
      if (!date || !rxNumber || !vendor) return;

      const reference = `${rxNumber}${excelSerial(date)}`;
      const outputRow = {
        date: rowDateValue(date),
        reference,
        description,
        vendor: vendor.vendor,
        className: vendor.className,
        account: vendor.account,
        amount: Math.abs(amount),
        sourceAmount: amount
      };
      if (amount < 0) credits.push(outputRow);
      else bills.push(outputRow);
    });

    sortRows(bills, "date", "reference");
    sortRows(credits, "date", "reference");

    const seenReferences = new Set();
    const duplicateReferences = new Set();
    bills.forEach(row => {
      if (seenReferences.has(row.reference)) duplicateReferences.add(row.reference);
      else seenReferences.add(row.reference);
    });
    const billTotal = sum(bills);
    const creditTotal = sum(credits);
    const difference = roundCents(billTotal - creditTotal - sourceTotal);
    const vendorPairsValid = [...bills, ...credits].every(row =>
      (row.vendor === "AmeriSource" && row.className === "Consolidated:Non 340B")
      || (row.vendor === "FPCC" && row.className === "Consolidated:FPCC")
      || (row.vendor === "SAGEBRUSH HEALTH" && row.className === "Consolidated:Sagebrush Health"));

    return {
      bills, credits, zeroCogsRows, fpccUntaggedRows, sagebrushRows,
      sourceCount: sourceRows.length, sourceTotal, billTotal, creditTotal,
      difference, zeroCount, fpccUntagged, sagebrushCount, errors,
      duplicateReferences: [...duplicateReferences], vendorPairsValid
    };
  }

  async function loadWorkbook(file) {
    if (!window.XLSX) throw new Error("The spreadsheet reader did not load. Check your internet connection and reload the page.");
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array", cellDates: true, raw: true });
    const sheetName = workbook.SheetNames.find(name => name.trim().toLowerCase() === "trinity");
    if (!sheetName) {
      if (file.name.toLowerCase().endsWith(".csv")) {
        return XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { header: 1, raw: true, defval: null });
      }
      throw new Error('The Excel workbook does not contain a tab named "trinity".');
    }
    return XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, raw: true, defval: null });
  }

  function checkMarkup(label, passing, detail, warning) {
    const state = passing ? (warning ? "warn" : "pass") : "fail";
    const icon = passing ? (warning ? "!" : "✓") : "×";
    return `<div class="check-item ${state}"><span class="check-icon" aria-hidden="true">${icon}</span><span>${escapeHtml(label)}${detail ? ` — ${escapeHtml(detail)}` : ""}</span></div>`;
  }

  function escapeHtml(value) {
    return String(value).replace(/[&<>"']/g, character => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
    })[character]);
  }

  function renderSummaryCards() {
    const cards = [
      ["Bills", result.bills.length, `${money(result.billTotal)} total`],
      ["Vendor credits", result.credits.length, `${money(result.creditTotal)} total`],
      ["Source rows", result.sourceCount, `${result.zeroCount} with zero COGS`],
      ["Net tie-out", money(result.billTotal - result.creditTotal), `Difference ${money(result.difference)}`]
    ];
    document.getElementById("summary-cards").innerHTML = cards.map(([label, value, note]) =>
      `<div class="summary-card"><div class="card-label">${escapeHtml(label)}</div><div class="card-value">${escapeHtml(value)}</div><div class="card-note">${escapeHtml(note)}</div></div>`
    ).join("");
  }

  function renderChecks() {
    const outputCount = result.bills.length + result.credits.length;
    const checks = [
      checkMarkup("Row count: bills + credits equals source rows", outputCount === result.sourceCount, `${outputCount} output / ${result.sourceCount} source`),
      checkMarkup("COGS tie-out to the cent", result.difference === 0, `Difference ${money(result.difference)}; source ${money(result.sourceTotal)}`),
      checkMarkup("Bill numbers are unique", result.duplicateReferences.length === 0, result.duplicateReferences.length ? `${result.duplicateReferences.length} duplicate number(s)` : ""),
      checkMarkup("Vendor / class pairs follow SOP", result.vendorPairsValid && result.errors.every(error => !error.includes("unsupported CoveredEntity")), result.vendorPairsValid ? "" : "Resolve unsupported vendor tags"),
      result.fpccUntagged
        ? checkMarkup("FPCC / FPPC drug names with blank CoveredEntity", true, `${result.fpccUntagged} row(s) — request a tagged pull`, true)
        : checkMarkup("FPCC / FPPC drug names with blank CoveredEntity", true, "None found"),
      result.sagebrushCount
        ? checkMarkup("Sagebrush rows", true, `${result.sagebrushCount} row(s) — confirm vendor exists in QBO`, true)
        : checkMarkup("Sagebrush rows", true, "None found")
    ];
    if (result.errors.length) {
      checks.push(checkMarkup("Input data issues", false, `${result.errors.length} issue(s); see details below`));
      checks.push(`<div class="check-item fail"><span class="check-icon" aria-hidden="true">×</span><span>${result.errors.map(escapeHtml).join("<br>")}</span></div>`);
    }
    if (result.duplicateReferences.length) {
      checks.push(`<div class="check-item fail"><span class="check-icon" aria-hidden="true">×</span><span>Duplicate bill numbers: ${result.duplicateReferences.map(escapeHtml).join(", ")}</span></div>`);
    }
    validationPanel.innerHTML = checks.join("");
  }

  function displayDate(date) {
    const month = String(date.getUTCMonth() + 1).padStart(2, "0");
    const day = String(date.getUTCDate()).padStart(2, "0");
    const year = String(date.getUTCFullYear()).slice(-2);
    return `${month}-${day}-${year}`;
  }

  function summaryRecordTable(rows) {
    return `<div class="summary-zero-table-wrap"><table class="summary-zero-table"><thead><tr>${BILL_HEADERS.map(header => `<th>${escapeHtml(header)}</th>`).join("")}</tr></thead><tbody>${rows.map(row => {
      const values = [row.date ? displayDate(row.date) : "", row.reference, row.description, row.vendor, row.className, row.account, money(row.amount)];
      return `<tr>${values.map((cell, index) => `<td class="${index === 6 ? "amount" : ""}">${escapeHtml(cell)}</td>`).join("")}</tr>`;
    }).join("")}</tbody></table></div>`;
  }

  function renderRows(rows, headers, isCredit) {
    if (!rows.length) {
      tableContainer.innerHTML = `<div class="empty-state">${isCredit ? "No negative COGS rows — no vendor credit sheet is needed." : "No bill rows to display."}</div>`;
      return;
    }
    const headerMarkup = headers.map((header, index) => {
      if (index === 4) {
        return `<th class="class-filter-heading"><span>${escapeHtml(header)}</span><button class="class-filter-trigger" type="button" aria-label="Filter by Class" aria-expanded="false"><svg viewBox="0 0 16 16" fill="none" aria-hidden="true"><path d="M2.5 3.25h11L9.25 8v4.25l-2.5 1V8L2.5 3.25Z" stroke="currentColor" stroke-width="1.3" stroke-linejoin="round"/></svg></button></th>`;
      }
      return `<th class="${index === 6 ? "amount" : ""}">${escapeHtml(header)}</th>`;
    }).join("");
    const body = rows.map(row => {
      const values = [displayDate(row.date), row.reference, row.description, row.vendor, row.className, row.account, money(row.amount)];
      const searchable = values.join(" ").toLowerCase();
      const classAttribute = ` data-class="${escapeHtml(row.className)}"`;
      const billNoAttribute = !isCredit ? ` data-bill-no="${escapeHtml(row.reference)}"` : "";
      return `<tr data-search="${escapeHtml(searchable)}"${classAttribute}${billNoAttribute}>${values.map((value, index) =>
        `<td class="${index === 6 ? "amount" : ""}">${escapeHtml(value)}</td>`
      ).join("")}</tr>`;
    }).join("");
    tableContainer.innerHTML = `<table><thead><tr>${headerMarkup}</tr></thead><tbody>${body}</tbody></table>`;
    classFilterTrigger = tableContainer.querySelector(".class-filter-trigger");
    if (classFilterTrigger) {
      classFilterTrigger.addEventListener("click", toggleClassFilterPopover);
      updateClassFilterTrigger();
    }
    applySearch();
  }

  function renderSummaryDetail() {
    const zeroRows = result.zeroCogsRows;
    const fpccRows = result.fpccUntaggedRows;
    const sagebrushRows = result.sagebrushRows;
    const rows = [
      ["SQL source row count", result.sourceCount],
      ["Bills + vendor credits", result.bills.length + result.credits.length],
      ["Bill amount total", money(result.billTotal)],
      ["Vendor credit amount total", money(result.creditTotal)],
      ["Net output (bills − credits)", money(result.billTotal - result.creditTotal)],
      ["Source COGS total", money(result.sourceTotal)],
      ["Difference (must be 0.00)", money(result.difference)],
      ["Zero-COGS rows", result.zeroCount],
      ["Untagged FPCC / FPPC names", fpccRows.length],
      ["Sagebrush rows", sagebrushRows.length]
    ];
    document.getElementById("summary-tieout").innerHTML = `<h3>Tie-out &amp; summary</h3><table><tbody>${rows.map(([label, value]) =>
      label === "Zero-COGS rows"
        ? `<tr><th colspan="2"><button class="summary-zero-toggle" type="button" aria-expanded="false" aria-controls="summary-zero-detail"><span>${escapeHtml(label)}</span><span>${escapeHtml(value)}</span><span class="summary-zero-chevron" aria-hidden="true">▸</span></button></th></tr><tr id="summary-zero-detail" class="hidden"><td colspan="2">${summaryRecordTable(zeroRows)}</td></tr>`
        : label === "Untagged FPCC / FPPC names"
          ? `<tr><th colspan="2"><button class="summary-flag-toggle" type="button" aria-expanded="false" aria-controls="summary-fpcc-detail"><span>${escapeHtml(label)}</span><span>${escapeHtml(value)}</span><span class="summary-zero-chevron" aria-hidden="true">▸</span></button></th></tr><tr id="summary-fpcc-detail" class="hidden"><td colspan="2">${summaryRecordTable(fpccRows)}</td></tr>`
          : label === "Sagebrush rows"
            ? `<tr><th colspan="2"><button class="summary-flag-toggle" type="button" aria-expanded="false" aria-controls="summary-sagebrush-detail"><span>${escapeHtml(label)}</span><span>${escapeHtml(value)}</span><span class="summary-zero-chevron" aria-hidden="true">▸</span></button></th></tr><tr id="summary-sagebrush-detail" class="hidden"><td colspan="2">${summaryRecordTable(sagebrushRows)}</td></tr>`
        : `<tr><th>${escapeHtml(label)}</th><td>${escapeHtml(value)}</td></tr>`
    ).join("")}</tbody></table>`;
    const zeroToggle = document.querySelector(".summary-zero-toggle");
    zeroToggle.addEventListener("click", () => {
      const expanded = zeroToggle.getAttribute("aria-expanded") !== "true";
      zeroToggle.setAttribute("aria-expanded", String(expanded));
      document.getElementById("summary-zero-detail").classList.toggle("hidden", !expanded);
      zeroToggle.querySelector(".summary-zero-chevron").textContent = expanded ? "▾" : "▸";
    });
    document.querySelectorAll(".summary-flag-toggle").forEach(toggle => {
      toggle.addEventListener("click", () => {
        const expanded = toggle.getAttribute("aria-expanded") !== "true";
        toggle.setAttribute("aria-expanded", String(expanded));
        document.getElementById(toggle.getAttribute("aria-controls")).classList.toggle("hidden", !expanded);
        toggle.querySelector(".summary-zero-chevron").textContent = expanded ? "▾" : "▸";
      });
    });
  }

  function showSheet(sheet) {
    closeClassFilterPopover();
    activeSheet = sheet;
    document.querySelectorAll(".sheet-tab").forEach(button => {
      const selected = button.dataset.sheet === sheet;
      button.classList.toggle("active", selected);
      button.setAttribute("aria-selected", String(selected));
    });
    summaryDetail.classList.toggle("hidden", sheet !== "summary");
    tableContainer.classList.toggle("hidden", sheet === "summary");
    searchLabel.classList.toggle("hidden", sheet === "summary");
    billNoSearchControl.classList.toggle("hidden", sheet !== "bills");
    if (sheet === "summary") {
      document.getElementById("table-title").textContent = "Summary";
      document.getElementById("table-description").textContent = "Tie-out totals and SOP flags";
      renderSummaryDetail();
      return;
    }
    if (sheet === "bills") {
      document.getElementById("table-title").textContent = "Bills";
      document.getElementById("table-description").textContent = "Rows with COGS greater than or equal to zero";
      renderRows(result.bills, BILL_HEADERS, false);
    } else {
      document.getElementById("table-title").textContent = "Vendor Credits";
      document.getElementById("table-description").textContent = "Negative COGS rows shown with a positive credit amount";
      renderRows(result.credits, CREDIT_HEADERS, true);
    }
    applySearch();
  }

  function applySearch() {
    const query = tableSearch.value.trim().toLowerCase();
    const billNoQuery = activeSheet === "bills" ? billNoSearch.value.trim().toLowerCase() : "";
    const appliedClasses = activeSheet === "credits" ? appliedCreditClasses : appliedBillClasses;
    tableContainer.querySelectorAll("tbody tr").forEach(row => {
      const matchesSearch = !query || row.dataset.search.includes(query);
      const matchesBillNo = !billNoQuery || (row.dataset.billNo || "").toLowerCase().includes(billNoQuery);
      const matchesClass = !appliedClasses || appliedClasses.has(row.dataset.class);
      row.classList.toggle("hidden", !matchesSearch || !matchesBillNo || !matchesClass);
    });
  }

  function updateBillNoClearButton() {
    billNoSearchClear.classList.toggle("hidden", billNoSearch.value.length === 0);
  }

  function updateClassFilterCheckboxes() {
    classFilterPopover.querySelectorAll(".class-filter-options input").forEach(input => {
      input.checked = pendingClassValues.has(input.value);
    });
    classFilterSelectAll.checked = pendingClassValues.size === classFilterValues.length;
    classFilterSelectAll.indeterminate = pendingClassValues.size > 0 && pendingClassValues.size < classFilterValues.length;
  }

  function updateClassFilterTrigger() {
    if (!classFilterTrigger) return;
    const appliedClasses = activeSheet === "credits" ? appliedCreditClasses : appliedBillClasses;
    const active = appliedClasses !== null;
    classFilterTrigger.classList.toggle("active", active);
    classFilterTrigger.setAttribute("aria-expanded", String(!classFilterPopover.classList.contains("hidden")));
  }

  function positionClassFilterPopover() {
    if (!classFilterTrigger) return;
    const trigger = classFilterTrigger.getBoundingClientRect();
    const width = classFilterPopover.offsetWidth;
    const height = classFilterPopover.offsetHeight;
    const left = Math.max(8, Math.min(trigger.left, window.innerWidth - width - 8));
    const below = trigger.bottom + 5;
    const top = below + height <= window.innerHeight - 8
      ? below
      : Math.max(8, trigger.top - height - 5);
    classFilterPopover.style.left = `${left}px`;
    classFilterPopover.style.top = `${top}px`;
  }

  function closeClassFilterPopover() {
    classFilterPopover.classList.add("hidden");
    if (classFilterTrigger) classFilterTrigger.setAttribute("aria-expanded", "false");
  }

  function toggleClassFilterPopover() {
    if (!classFilterPopover.classList.contains("hidden")) {
      closeClassFilterPopover();
      return;
    }
    const appliedClasses = activeSheet === "credits" ? appliedCreditClasses : appliedBillClasses;
    pendingClassValues = appliedClasses ? new Set(appliedClasses) : new Set(classFilterValues);
    updateClassFilterCheckboxes();
    classFilterPopover.classList.remove("hidden");
    positionClassFilterPopover();
    updateClassFilterTrigger();
  }

  function validForExport() {
    return result && result.errors.length === 0
      && result.bills.length + result.credits.length === result.sourceCount
      && result.difference === 0
      && result.duplicateReferences.length === 0
      && result.vendorPairsValid;
  }

  function formatFilename() {
    const dates = [...result.bills, ...result.credits].map(row => row.date).sort((a, b) => a - b);
    if (!dates.length) return "Trinity_COGS_Export.xlsx";
    const first = dates[0];
    const last = dates[dates.length - 1];
    const month = first.toLocaleString("en-US", { month: "short", timeZone: "UTC" });
    const d1 = first.getUTCDate();
    const d2 = last.getUTCDate();
    const year = first.getUTCFullYear();
    return `Trinity_COGS_${month}_${d1}-${d2}_${year}.xlsx`;
  }

  function worksheet(rows, headers, dateHeader) {
    const data = rows.map(row => ({
      [dateHeader]: excelSerial(row.date),
      [headers[1]]: row.reference,
      [headers[2]]: row.description,
      [headers[3]]: row.vendor,
      [headers[4]]: row.className,
      [headers[5]]: row.account,
      [headers[6]]: row.amount
    }));
    const sheet = XLSX.utils.aoa_to_sheet([headers]);
    if (data.length) XLSX.utils.sheet_add_json(sheet, data, { origin: "A2", skipHeader: true, header: headers });
    const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:G1");
    for (let row = range.s.r + 1; row <= range.e.r; row += 1) {
      const dateCell = sheet[XLSX.utils.encode_cell({ r: row, c: 0 })];
      if (dateCell) dateCell.z = "mm-dd-yy";
      const referenceCell = sheet[XLSX.utils.encode_cell({ r: row, c: 1 })];
      if (referenceCell) { referenceCell.t = "s"; referenceCell.z = "@"; }
      const amountCell = sheet[XLSX.utils.encode_cell({ r: row, c: 6 })];
      if (amountCell) amountCell.z = "0.00";
    }
    sheet["!cols"] = [{ wch: 13 }, { wch: 20 }, { wch: 34 }, { wch: 23 }, { wch: 31 }, { wch: 20 }, { wch: 13 }];
    return sheet;
  }

  function summaryWorksheet() {
    const rows = [
      ["Trinity Pharmacy LLC — COGS Import Summary", ""],
      ["Source file", selectedFile.name],
      ["SQL source row count", result.sourceCount],
      ["Bills row count", result.bills.length],
      ["Vendor credits row count", result.credits.length],
      ["Bill amount total", result.billTotal],
      ["Vendor credit amount total", result.creditTotal],
      ["Net output (bills − credits)", result.billTotal - result.creditTotal],
      ["Source COGS total", result.sourceTotal],
      ["Tie-out difference", result.difference],
      ["Zero-COGS rows", result.zeroCount],
      ["FPCC / FPPC names with blank CoveredEntity", result.fpccUntagged],
      ["Sagebrush rows", result.sagebrushCount],
      ["Bill numbers unique", result.duplicateReferences.length === 0 ? "PASS" : "FAIL"],
      ["Vendor / class pairs valid", result.vendorPairsValid ? "PASS" : "FAIL"],
      ["Input issues", result.errors.length]
    ];
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    sheet["!cols"] = [{ wch: 48 }, { wch: 34 }];
    [5, 6, 7, 8, 9].forEach(row => {
      const cell = sheet[XLSX.utils.encode_cell({ r: row, c: 1 })];
      if (cell && typeof cell.v === "number") cell.z = "0.00";
    });
    return sheet;
  }

  function downloadWorkbook() {
    if (!validForExport()) return;
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet(result.bills, BILL_HEADERS, BILL_HEADERS[0]), "Bills");
    if (result.credits.length) {
      XLSX.utils.book_append_sheet(workbook, worksheet(result.credits, CREDIT_HEADERS, CREDIT_HEADERS[0]), "Vendor Credits");
    }
    XLSX.writeFile(workbook, formatFilename(), { compression: true });
  }

  function setSelectedFile(file) {
    selectedFile = file || null;
    fileName.textContent = file ? file.name : "No file selected";
    filePrompt.textContent = file ? "File ready to process" : "Choose a file or drag it here";
    processButton.disabled = !file;
    processStatus.textContent = "";
    billNoSearch.value = "";
    updateBillNoClearButton();
    closeClassFilterPopover();
    classFilterTrigger = null;
    resultsSection.classList.add("hidden");
    result = null;
    pendingClassValues = new Set(classFilterValues);
    appliedBillClasses = null;
    appliedCreditClasses = null;
    closeClassFilterPopover();
    classFilterTrigger = null;
  }

  async function processFile() {
    if (!selectedFile) return;
    processButton.disabled = true;
    processStatus.textContent = "Reading and validating source rows…";
    try {
      const rows = await loadWorkbook(selectedFile);
      if (!rows.length) throw new Error("The selected source file contains no rows.");
      result = processRows(rows);
      pendingClassValues = new Set(classFilterValues);
      appliedBillClasses = null;
      appliedCreditClasses = null;
      if (result.sourceCount === 0) throw new Error("No prescription rows were found in the selected tab.");
      renderSummaryCards();
      renderChecks();
      document.getElementById("bill-tab-count").textContent = result.bills.length;
      document.getElementById("credit-tab-count").textContent = result.credits.length;
      document.getElementById("result-file-label").textContent = `${selectedFile.name} · ${result.sourceCount} source rows`;
      downloadButton.disabled = !validForExport();
      tableSearch.value = "";
      billNoSearch.value = "";
      updateBillNoClearButton();
      resultsSection.classList.remove("hidden");
      showSheet("bills");
      processStatus.textContent = validForExport()
        ? "Processing complete. All export checks passed."
        : "Review the validation results; export is unavailable until blocking issues are resolved.";
      resultsSection.scrollIntoView({ behavior: "smooth", block: "start" });
    } catch (error) {
      result = null;
      resultsSection.classList.add("hidden");
      processStatus.textContent = error.message || "Unable to process the selected file.";
    } finally {
      processButton.disabled = !selectedFile;
    }
  }

  function clearApplication() {
    fileInput.value = "";
    setSelectedFile(null);
    resultsSection.classList.add("hidden");
    validationPanel.innerHTML = "";
    document.getElementById("summary-cards").innerHTML = "";
    tableContainer.innerHTML = "";
    summaryDetail.innerHTML = "";
    document.querySelectorAll(".nav-tab").forEach(button => {
      const active = button.dataset.section === "upload-section";
      button.classList.toggle("active", active);
      if (active) button.setAttribute("aria-current", "page");
      else button.removeAttribute("aria-current");
    });
  }

  fileInput.addEventListener("change", () => setSelectedFile(fileInput.files[0]));
  processButton.addEventListener("click", processFile);
  clearButton.addEventListener("click", clearApplication);
  downloadButton.addEventListener("click", downloadWorkbook);
  tableSearch.addEventListener("input", applySearch);
  billNoSearch.addEventListener("input", () => {
    updateBillNoClearButton();
    applySearch();
  });
  billNoSearchClear.addEventListener("click", () => {
    billNoSearch.value = "";
    updateBillNoClearButton();
    applySearch();
    billNoSearch.focus();
  });
  classFilterPopover.querySelectorAll(".class-filter-options input").forEach(input => {
    input.addEventListener("change", () => {
      if (input.checked) pendingClassValues.add(input.value);
      else pendingClassValues.delete(input.value);
      updateClassFilterCheckboxes();
    });
  });
  classFilterSelectAll.addEventListener("change", () => {
    pendingClassValues = classFilterSelectAll.checked ? new Set(classFilterValues) : new Set();
    updateClassFilterCheckboxes();
  });
  document.getElementById("class-filter-clear").addEventListener("click", () => {
    pendingClassValues = new Set(classFilterValues);
    updateClassFilterCheckboxes();
  });
  document.getElementById("class-filter-apply").addEventListener("click", () => {
    const appliedClasses = pendingClassValues.size === classFilterValues.length
      ? null
      : new Set(pendingClassValues);
    if (activeSheet === "credits") appliedCreditClasses = appliedClasses;
    else appliedBillClasses = appliedClasses;
    applySearch();
    closeClassFilterPopover();
    updateClassFilterTrigger();
  });

  document.addEventListener("pointerdown", event => {
    if (!classFilterPopover.classList.contains("hidden")
      && !classFilterPopover.contains(event.target)
      && !event.target.closest(".class-filter-trigger")) closeClassFilterPopover();
  });
  document.addEventListener("keydown", event => {
    if (event.key === "Escape" && !classFilterPopover.classList.contains("hidden")) closeClassFilterPopover();
  });
  window.addEventListener("scroll", closeClassFilterPopover, true);
  window.addEventListener("resize", closeClassFilterPopover);

  document.querySelectorAll(".nav-tab").forEach(button => {
    button.addEventListener("click", () => {
      document.querySelectorAll(".nav-tab").forEach(tab => {
        const active = tab === button;
        tab.classList.toggle("active", active);
        if (active) tab.setAttribute("aria-current", "page");
        else tab.removeAttribute("aria-current");
      });
      const target = document.getElementById(button.dataset.section);
      if (target) target.scrollIntoView({ behavior: "smooth", block: "start" });
    });
  });
  document.querySelectorAll(".sheet-tab").forEach(button => {
    button.addEventListener("click", () => showSheet(button.dataset.sheet));
  });

  const dropZone = document.querySelector(".upload-drop");
  ["dragenter", "dragover"].forEach(eventName => dropZone.addEventListener(eventName, event => {
    event.preventDefault();
    dropZone.classList.add("dragover");
  }));
  ["dragleave", "drop"].forEach(eventName => dropZone.addEventListener(eventName, event => {
    event.preventDefault();
    dropZone.classList.remove("dragover");
  }));
  dropZone.addEventListener("drop", event => {
    const file = event.dataTransfer.files[0];
    if (!file) return;
    const transfer = new DataTransfer();
    transfer.items.add(file);
    fileInput.files = transfer.files;
    setSelectedFile(file);
  });
})();
