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
  const tableContainer = document.getElementById("table-container");
  const tableSearch = document.getElementById("table-search");
  const outputDetail = document.getElementById("output-detail");
  const summaryDetail = document.getElementById("summary-detail");
  const validationPanel = document.getElementById("validation-panel");
  const classFilterPopover = document.getElementById("class-filter-popover");
  const classFilterSelectAll = document.getElementById("class-filter-select-all");
  const classFilterValues = ["Consolidated:Non 340B", "Consolidated:FPCC", "Consolidated:Sagebrush Health"];
  const billHeaders = ["Bill Date", "Bill no", "Description", "Vendor name", "Class", "Account", "Amount"];
  const creditHeaders = ["Credit Date", "Ref no", "Description", "Vendor name", "Class", "Account", "Amount"];
  const excelEpoch = Date.UTC(1899, 11, 30);
  const vendorMappings = {
    amerisource: { vendor: "AmeriSource", className: "Consolidated:Non 340B", account: "Purchase Medicines - Amerisource" },
    fpcc: { vendor: "FPCC", className: "Consolidated:FPCC", account: "Purchase Medicines - FPCC" },
    sagebrush: { vendor: "Sagebrush", className: "Consolidated:Sagebrush Health", account: "Purchase Medicines - Sagebrush" }
  };
  let selectedFile = null;
  let result = null;
  let activeSheet = "bills";
  let pendingClassValues = new Set(classFilterValues);
  let appliedBillClasses = null;
  let appliedCreditClasses = null;
  let classFilterTrigger = null;

  function isNull(value) {
    return value === null || value === undefined || String(value).trim() === "" || String(value).trim().toUpperCase() === "NULL";
  }

  function cleanText(value) {
    return isNull(value) ? "" : String(value).trim();
  }

  function isEmptyRow(row) {
    return !row || row.every(isNull);
  }

  function normalized(value) {
    return cleanText(value).toLowerCase().replace(/[\s_-]+/g, "");
  }

  function excelSerial(date) {
    return Math.round((Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate()) - excelEpoch) / 86400000);
  }

  function makeDate(year, month, day) {
    const date = new Date(Date.UTC(year, month - 1, day));
    if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return null;
    return date;
  }

  function parseDate(value) {
    if (value instanceof Date && !Number.isNaN(value.getTime())) {
      return makeDate(value.getFullYear(), value.getMonth() + 1, value.getDate());
    }
    if (typeof value === "number" && Number.isFinite(value)) {
      const date = new Date(excelEpoch + Math.floor(value) * 86400000);
      return Number.isNaN(date.getTime()) ? null : date;
    }

    const text = cleanText(value);
    if (!text) return null;
    let match = text.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s].*)?$/);
    if (match) return makeDate(Number(match[1]), Number(match[2]), Number(match[3]));
    match = text.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/);
    if (!match) return null;

    let year = Number(match[3]);
    if (year < 100) year += year < 50 ? 2000 : 1900;
    return makeDate(year, Number(match[1]), Number(match[2]));
  }

  function parseCents(value) {
    if (isNull(value)) return 0;
    let text = String(value).trim().replace(/[$,\s]/g, "");
    let sign = 1n;
    if (/^\(.*\)$/.test(text)) {
      sign = -1n;
      text = text.slice(1, -1);
    }
    const match = text.match(/^([+-]?)(\d*)(?:\.(\d*))?(?:[eE]([+-]?\d+))?$/);
    if (!match || (!match[2] && !match[3])) return null;
    if (match[1] === "-") sign *= -1n;
    const exponent = Number(match[4] || 0);
    if (!Number.isSafeInteger(exponent) || Math.abs(exponent) > 100) return null;

    const digits = BigInt((match[2] || "0") + (match[3] || ""));
    const decimalPlaces = (match[3] || "").length - exponent;
    const centsShift = 2 - decimalPlaces;
    let cents;
    if (centsShift >= 0) {
      cents = digits * (10n ** BigInt(centsShift));
    } else {
      const divisor = 10n ** BigInt(-centsShift);
      cents = (digits + divisor / 2n) / divisor;
    }
    const signedCents = cents * sign;
    const centsNumber = Number(signedCents);
    return Number.isSafeInteger(centsNumber) ? centsNumber : null;
  }

  function vendorFor(coveredEntity) {
    const entity = normalized(coveredEntity);
    if (!entity) return vendorMappings.amerisource;
    if (entity === "fpcc") return vendorMappings.fpcc;
    if (entity === "sagebrush") return vendorMappings.sagebrush;
    return null;
  }

  function findHeaderRow(rows) {
    for (let index = 0; index < Math.min(rows.length, 50); index += 1) {
      if (normalized(rows[index] && rows[index][0]) === "filldate") return index;
    }
    return -1;
  }

  function sortRows(rows) {
    rows.sort((a, b) => a.date.getTime() - b.date.getTime()
      || (a.reference < b.reference ? -1 : a.reference > b.reference ? 1 : 0));
  }

  function processRows(rows) {
    const headerIndex = findHeaderRow(rows);
    if (headerIndex < 0) throw new Error('The Wells source must include a header row beginning with "FillDate" in column A.');
    const sourceRows = rows.map((row, index) => ({ row, index }))
      .slice(headerIndex + 1)
      .filter(item => !isEmptyRow(item.row));
    const bills = [];
    const credits = [];
    const errors = [];
    const fpccUntaggedRows = [];
    const highCogsRows = [];
    const sagebrushRows = [];
    let sourceTotalCents = 0;

    sourceRows.forEach(({ row, index }) => {
      const sourceRowNumber = index + 1;
      const date = parseDate(row[0]);
      const rxNumber = cleanText(row[1]);
      const description = cleanText(row[2]);
      const coveredEntity = cleanText(row[19]);
      const saleCents = parseCents(row[20]);
      const amountCents = parseCents(row[21]);

      if (!date) errors.push(`Row ${sourceRowNumber}: FillDate (column A) is missing or invalid.`);
      if (!rxNumber) errors.push(`Row ${sourceRowNumber}: Rxnumber (column B) is missing.`);
      if (amountCents === null) errors.push(`Row ${sourceRowNumber}: COGS (column V) is not a valid amount.`);
      if (saleCents === null) errors.push(`Row ${sourceRowNumber}: Total (column U) is not a valid amount.`);

      const vendor = vendorFor(coveredEntity);
      if (!vendor) errors.push(`Row ${sourceRowNumber}: unsupported CoveredEntity "${coveredEntity}" (column T).`);
      if (amountCents === null || saleCents === null) return;

      sourceTotalCents += amountCents;
      if (!coveredEntity && /FPCC|FPPC/i.test(description)) fpccUntaggedRows.push({ row: sourceRowNumber, date, rxNumber, description, amountCents });
      if (amountCents > 2 * saleCents) highCogsRows.push({ row: sourceRowNumber, date, rxNumber, description, amountCents, saleCents });
      if (normalized(coveredEntity) === "sagebrush") sagebrushRows.push({ row: sourceRowNumber, date, rxNumber, description });
      if (!date || !rxNumber || !vendor) return;

      const outputRow = {
        date,
        reference: `${rxNumber}${excelSerial(date)}`,
        description,
        vendor: vendor.vendor,
        className: vendor.className,
        account: vendor.account,
        amountCents,
        sourceAmountCents: amountCents
      };
      if (amountCents < 0) {
        outputRow.amountCents = Math.abs(amountCents);
        credits.push(outputRow);
      } else {
        bills.push(outputRow);
      }
    });

    sortRows(bills);
    sortRows(credits);

    const duplicateReferences = [];
    const seenReferences = new Set();
    bills.forEach(row => {
      if (seenReferences.has(row.reference) && !duplicateReferences.includes(row.reference)) duplicateReferences.push(row.reference);
      seenReferences.add(row.reference);
    });
    const billTotalCents = bills.reduce((total, row) => total + row.amountCents, 0);
    const creditTotalCents = credits.reduce((total, row) => total + row.amountCents, 0);
    const differenceCents = billTotalCents - creditTotalCents - sourceTotalCents;
    const outputRows = bills.concat(credits);
    const vendorAccountsValid = outputRows.every(row =>
      (row.vendor === "AmeriSource" && row.account === "Purchase Medicines - Amerisource")
      || (row.vendor === "FPCC" && row.account === "Purchase Medicines - FPCC")
      || (row.vendor === "Sagebrush" && row.account === "Purchase Medicines - Sagebrush"));

    return {
      bills, credits, errors, fpccUntaggedRows, highCogsRows, sagebrushRows,
      sourceCount: sourceRows.length,
      sourceTotalCents, billTotalCents, creditTotalCents, differenceCents,
      duplicateReferences, vendorAccountsValid
    };
  }

  async function loadRows(file) {
    if (!window.XLSX) throw new Error("The spreadsheet reader did not load. Check your internet connection and reload the page.");
    const workbook = XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: true, raw: true });
    const isCsv = /\.csv$/i.test(file.name);
    const sheetName = isCsv
      ? workbook.SheetNames[0]
      : workbook.SheetNames.find(name => name.trim().toLowerCase() === "wells");
    if (!sheetName) throw new Error('The Excel workbook does not contain a tab named "wells".');
    return XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, raw: true, defval: null });
  }

  function money(cents) {
    return (cents / 100).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function escapeHtml(value) {
    return String(value).replace(/[&<>"']/g, character => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
    })[character]);
  }

  function displayDate(date) {
    const month = String(date.getUTCMonth() + 1).padStart(2, "0");
    const day = String(date.getUTCDate()).padStart(2, "0");
    const year = String(date.getUTCFullYear()).slice(-2);
    return `${month}-${day}-${year}`;
  }

  function checkMarkup(label, passing, detail, warning) {
    const state = passing ? (warning ? "warn" : "pass") : "fail";
    const icon = passing ? (warning ? "!" : "✓") : "×";
    return `<div class="check-item ${state}"><span class="check-icon" aria-hidden="true">${icon}</span><span>${escapeHtml(label)}${detail ? ` — ${escapeHtml(detail)}` : ""}</span></div>`;
  }

  function exportIsValid() {
    if (!result) return false;
    return result.errors.length === 0
      && result.bills.length + result.credits.length === result.sourceCount
      && result.differenceCents === 0
      && result.duplicateReferences.length === 0
      && result.vendorAccountsValid;
  }

  function outputRowsFor(sheet) {
    return sheet === "credits" ? result.credits : result.bills;
  }

  function appliedClassValues() {
    return activeSheet === "credits" ? appliedCreditClasses : appliedBillClasses;
  }

  function renderOutputTable() {
    closeClassFilterPopover();
    const creditMode = activeSheet === "credits";
    const rows = outputRowsFor(activeSheet);
    const headers = creditMode ? creditHeaders : billHeaders;
    document.getElementById("table-title").textContent = creditMode ? "Vendor Credits" : "Bills";
    document.getElementById("table-description").textContent = creditMode
      ? "Rows with negative source COGS; exported amounts are positive"
      : "Rows with COGS greater than or equal to zero";
    const query = tableSearch.value.trim().toLowerCase();
    const selectedClasses = appliedClassValues();
    const filteredRows = rows.filter(row => {
      const values = [displayDate(row.date), row.reference, row.description, row.vendor, row.className, row.account, money(row.amountCents)];
      const matchesSearch = values.some(value => String(value).toLowerCase().includes(query));
      const matchesClass = !selectedClasses || selectedClasses.has(row.className);
      return matchesSearch && matchesClass;
    });
    const head = headers.map((header, index) => {
      if (index === 4) {
        return `<th class="class-filter-heading"><span>${escapeHtml(header)}</span><button class="class-filter-trigger" type="button" aria-label="Filter by Class" aria-haspopup="true" aria-expanded="false" title="Filter by Class"><svg viewBox="0 0 16 16" fill="none" aria-hidden="true"><path d="M2.5 3.25h11L9.25 8v4.25l-2.5 1V8L2.5 3.25Z" stroke="currentColor" stroke-width="1.3" stroke-linejoin="round"/></svg></button></th>`;
      }
      return `<th${index === 6 ? ' class="amount"' : ""}>${escapeHtml(header)}</th>`;
    }).join("");
    const body = filteredRows.map(row => {
      const values = [displayDate(row.date), row.reference, row.description, row.vendor, row.className, row.account, money(row.amountCents)];
      return `<tr data-class="${escapeHtml(row.className)}">${values.map((value, index) => `<td${index === 6 ? ' class="amount"' : ""}>${escapeHtml(value)}</td>`).join("")}</tr>`;
    }).join("") || `<tr><td class="empty-state" colspan="${headers.length}">${rows.length
      ? "No rows match the current search or Class filter."
      : creditMode ? "No negative COGS rows — no Vendor Credits sheet is needed." : "No bill rows to display."}</td></tr>`;
    tableContainer.innerHTML = `<table><thead><tr>${head}</tr></thead><tbody>${body}</tbody></table>`;
    classFilterTrigger = tableContainer.querySelector(".class-filter-trigger");
    classFilterTrigger.addEventListener("click", toggleClassFilterPopover);
    updateClassFilterTrigger();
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
    classFilterTrigger.classList.toggle("active", appliedClassValues() !== null);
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
    updateClassFilterTrigger();
  }

  function toggleClassFilterPopover(event) {
    if (!classFilterPopover.classList.contains("hidden")) {
      closeClassFilterPopover();
      return;
    }
    classFilterTrigger = event.currentTarget;
    const selectedClasses = appliedClassValues();
    pendingClassValues = selectedClasses ? new Set(selectedClasses) : new Set(classFilterValues);
    updateClassFilterCheckboxes();
    classFilterPopover.classList.remove("hidden");
    positionClassFilterPopover();
    updateClassFilterTrigger();
  }

  function resetClassFilters() {
    appliedBillClasses = null;
    appliedCreditClasses = null;
    pendingClassValues = new Set(classFilterValues);
    closeClassFilterPopover();
  }

  function renderFlagTable(title, headers, rows, values) {
    if (!rows.length) return `<h3>${escapeHtml(title)}</h3><p class="muted">None found.</p>`;
    const head = headers.map(header => `<th>${escapeHtml(header)}</th>`).join("");
    const body = rows.map(row => `<tr>${values(row).map(value => `<td>${escapeHtml(value)}</td>`).join("")}</tr>`).join("");
    return `<h3>${escapeHtml(title)} (${rows.length})</h3><div class="table-container"><table><thead><tr>${head}</tr></thead><tbody>${body}</tbody></table></div>`;
  }

  function renderSummary() {
    const outputCount = result.bills.length + result.credits.length;
    const cards = [
      ["Bills", result.bills.length, `${money(result.billTotalCents)} total`],
      ["Vendor credits", result.credits.length, `${money(result.creditTotalCents)} total`],
      ["Source rows", result.sourceCount, `${outputCount} output rows`],
      ["Net tie-out", money(result.billTotalCents - result.creditTotalCents), `Difference ${money(result.differenceCents)}`]
    ];
    document.getElementById("summary-cards").innerHTML = cards.map(([label, value, note]) =>
      `<div class="summary-card"><div class="card-label">${escapeHtml(label)}</div><div class="card-value">${escapeHtml(value)}</div><div class="card-note">${escapeHtml(note)}</div></div>`
    ).join("");

    const checks = [
      checkMarkup("Bills + vendor credits equal SQL row count", outputCount === result.sourceCount, `${outputCount} output / ${result.sourceCount} source`),
      checkMarkup("Bills − vendor credits tie to source COGS", result.differenceCents === 0, `Difference ${money(result.differenceCents)}; source ${money(result.sourceTotalCents)}`),
      checkMarkup("Vendor / account pairs match SOP 4", result.vendorAccountsValid, result.vendorAccountsValid ? "" : "Resolve vendor/account mapping issues"),
      checkMarkup("Bill numbers are unique", result.duplicateReferences.length === 0, result.duplicateReferences.length ? `${result.duplicateReferences.length} duplicate number(s)` : ""),
      checkMarkup("FPCC / FPPC drug names with blank CoveredEntity", true, result.fpccUntaggedRows.length ? `${result.fpccUntaggedRows.length} row(s) — mapped to AmeriSource; request a tagged pull` : "None found", result.fpccUntaggedRows.length > 0),
      checkMarkup("Sagebrush vendor/account availability", true, result.sagebrushRows.length ? `${result.sagebrushRows.length} row(s) — mapped per SOP 4; vendor/account are not yet available in Wells` : "No Sagebrush rows", result.sagebrushRows.length > 0),
      checkMarkup("COGS greater than 2× sale Total", true, result.highCogsRows.length ? `${result.highCogsRows.length} row(s) listed for review` : "None found", result.highCogsRows.length > 0)
    ];
    if (result.errors.length) {
      checks.push(checkMarkup("Input data issues", false, `${result.errors.length} issue(s); see details below`));
      checks.push(`<div class="check-item fail"><span class="check-icon" aria-hidden="true">×</span><span>${result.errors.map(escapeHtml).join("<br>")}</span></div>`);
    }
    if (result.duplicateReferences.length) {
      checks.push(`<div class="check-item fail"><span class="check-icon" aria-hidden="true">×</span><span>Duplicate bill numbers: ${result.duplicateReferences.map(escapeHtml).join(", ")}</span></div>`);
    }
    validationPanel.innerHTML = checks.join("");

    const tieoutRows = [
      ["Bills total", money(result.billTotalCents)],
      ["Vendor credits total", money(result.creditTotalCents)],
      ["Net output (Bills − Vendor Credits)", money(result.billTotalCents - result.creditTotalCents)],
      ["Source COGS total", money(result.sourceTotalCents)],
      ["Difference", money(result.differenceCents)]
    ];
    const tieout = `<h3>COGS tie-out</h3><table><tbody>${tieoutRows.map(([label, value]) => `<tr><th>${escapeHtml(label)}</th><td class="amount">${escapeHtml(value)}</td></tr>`).join("")}</tbody></table>`;
    const fpccFlags = renderFlagTable("FPCC / FPPC drug names with blank CoveredEntity", ["Source row", "FillDate", "Rxnumber", "DrugName", "COGS"], result.fpccUntaggedRows,
      row => [row.row, displayDate(row.date), row.rxNumber, row.description, money(row.amountCents)]);
    const highCogsFlags = renderFlagTable("COGS greater than 2× sale Total", ["Source row", "FillDate", "Rxnumber", "DrugName", "COGS", "Total"], result.highCogsRows,
      row => [row.row, displayDate(row.date), row.rxNumber, row.description, money(row.amountCents), money(row.saleCents)]);
    const sagebrushFlags = renderFlagTable("Sagebrush rows — confirm vendor/account availability", ["Source row", "FillDate", "Rxnumber", "DrugName"], result.sagebrushRows,
      row => [row.row, displayDate(row.date), row.rxNumber, row.description]);
    document.getElementById("summary-tieout").innerHTML = `${tieout}${fpccFlags}${highCogsFlags}${sagebrushFlags}`;
  }

  function workbookDateSerial(date) {
    return excelSerial(date);
  }

  function makeWorksheet(rows, headers, dateFormat) {
    const values = [headers, ...rows.map(row => [
      workbookDateSerial(row.date),
      row.reference,
      row.description,
      row.vendor,
      row.className,
      row.account,
      row.amountCents / 100
    ])];
    const sheet = XLSX.utils.aoa_to_sheet(values);
    for (let row = 1; row < values.length; row += 1) {
      const dateCell = sheet[XLSX.utils.encode_cell({ r: row, c: 0 })];
      if (dateCell) dateCell.z = dateFormat;
      const referenceCell = sheet[XLSX.utils.encode_cell({ r: row, c: 1 })];
      if (referenceCell) { referenceCell.t = "s"; referenceCell.z = "@"; }
      const amountCell = sheet[XLSX.utils.encode_cell({ r: row, c: 6 })];
      if (amountCell) amountCell.z = "0.00";
    }
    sheet["!cols"] = [{ wch: 13 }, { wch: 20 }, { wch: 34 }, { wch: 23 }, { wch: 31 }, { wch: 34 }, { wch: 13 }];
    return sheet;
  }

  function exportFilename() {
    const dates = result.bills.concat(result.credits).map(row => row.date).sort((a, b) => a - b);
    if (!dates.length) return "Wells_COGS_Export.xlsx";
    const first = dates[0];
    const last = dates[dates.length - 1];
    const month = first.toLocaleString("en-US", { month: "short", timeZone: "UTC" });
    return `Wells_COGS_${month}_${first.getUTCDate()}-${last.getUTCDate()}_${first.getUTCFullYear()}.xlsx`;
  }

  function downloadWorkbook() {
    if (!exportIsValid()) return;
    try {
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, makeWorksheet(result.bills, billHeaders, "mm-dd-yy"), "Bills");
      if (result.credits.length) {
        XLSX.utils.book_append_sheet(workbook, makeWorksheet(result.credits, creditHeaders, "mm-dd-yy"), "Vendor Credits");
      }
      XLSX.writeFile(workbook, exportFilename(), { compression: true });
      processStatus.textContent = result.sagebrushRows.length
        ? "Excel downloaded. Sagebrush vendor/account availability must be confirmed before import."
        : "Excel downloaded.";
    } catch (error) {
      processStatus.textContent = `Unable to create the Excel file: ${error.message || error}`;
    }
  }

  function showSheet(sheet) {
    closeClassFilterPopover();
    activeSheet = sheet;
    document.querySelectorAll(".sheet-tab").forEach(button => {
      const active = button.dataset.sheet === sheet;
      button.classList.toggle("active", active);
      button.setAttribute("aria-selected", String(active));
    });
    const showSummary = sheet === "summary";
    outputDetail.classList.toggle("hidden", showSummary);
    summaryDetail.classList.toggle("hidden", !showSummary);
    if (!showSummary) {
      if (result) renderOutputTable();
      else tableContainer.innerHTML = "";
    }
  }

  function setSelectedFile(file) {
    resetClassFilters();
    selectedFile = file || null;
    fileName.textContent = file ? file.name : "No file selected";
    filePrompt.textContent = file ? "File ready to process" : "Choose a file or drag it here";
    processButton.disabled = !file;
    processStatus.textContent = "";
    resultsSection.classList.add("hidden");
    result = null;
  }

  async function processFile() {
    if (!selectedFile) return;
    processButton.disabled = true;
    processStatus.textContent = "Reading and validating source rows…";
    try {
      const rows = await loadRows(selectedFile);
      if (!rows.length) throw new Error("The selected source file contains no rows.");
      result = processRows(rows);
      if (result.sourceCount === 0) throw new Error("No prescription rows were found in the Wells tab.");
      renderSummary();
      document.getElementById("bill-tab-count").textContent = result.bills.length;
      document.getElementById("credit-tab-count").textContent = result.credits.length;
      document.getElementById("result-file-label").textContent = `${selectedFile.name} · ${result.sourceCount} source rows`;
      downloadButton.disabled = !exportIsValid();
      tableSearch.value = "";
      resultsSection.classList.remove("hidden");
      showSheet("bills");
      processStatus.textContent = exportIsValid()
        ? (result.sagebrushRows.length ? "Processing complete. Review Sagebrush availability before import." : "Processing complete. All export checks passed.")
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
    tableSearch.value = "";
    tableContainer.innerHTML = "";
    validationPanel.innerHTML = "";
    document.getElementById("summary-cards").innerHTML = "";
    document.getElementById("summary-tieout").innerHTML = "";
    showSheet("bills");
  }

  fileInput.addEventListener("change", () => setSelectedFile(fileInput.files[0]));
  processButton.addEventListener("click", processFile);
  clearButton.addEventListener("click", clearApplication);
  downloadButton.addEventListener("click", downloadWorkbook);
  tableSearch.addEventListener("input", renderOutputTable);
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
    if (activeSheet === "credits") appliedCreditClasses = null;
    else appliedBillClasses = null;
    updateClassFilterCheckboxes();
    closeClassFilterPopover();
    renderOutputTable();
  });
  document.getElementById("class-filter-apply").addEventListener("click", () => {
    const selectedClasses = pendingClassValues.size === classFilterValues.length
      ? null
      : new Set(pendingClassValues);
    if (activeSheet === "credits") appliedCreditClasses = selectedClasses;
    else appliedBillClasses = selectedClasses;
    closeClassFilterPopover();
    renderOutputTable();
  });
  document.addEventListener("pointerdown", event => {
    const target = event.target;
    if (target instanceof Element
      && !classFilterPopover.classList.contains("hidden")
      && !classFilterPopover.contains(target)
      && !target.closest(".class-filter-trigger")) closeClassFilterPopover();
  });
  document.addEventListener("keydown", event => {
    if (event.key === "Escape" && !classFilterPopover.classList.contains("hidden")) closeClassFilterPopover();
  });
  window.addEventListener("scroll", closeClassFilterPopover, true);
  window.addEventListener("resize", closeClassFilterPopover);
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
