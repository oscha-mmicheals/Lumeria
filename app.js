(() => {
  "use strict";

  const WORKBOOKS = [
    {
      id: "risk-register",
      label: "Enterprise Risk Register",
      filename: "Lumeria_AI_Enterprise_Risk_Register_NIST_800_30.xlsx",
      path: "./assets/Lumeria_AI_Enterprise_Risk_Register_NIST_800_30.xlsx"
    },
    {
      id: "iso-soa",
      label: "Statement of Applicability (SoA)",
      filename: "Lumeria_AI_ISO27001_Statement_of_Applicability.xlsx",
      path: "./assets/Lumeria_AI_ISO27001_Statement_of_Applicability.xlsx"
    }
  ];

  const BADGE_CLASSES = new Map([
    ["critical", "badge-critical"],
    ["very high", "badge-critical"],
    ["high", "badge-high"],
    ["moderate", "badge-moderate"],
    ["medium", "badge-moderate"],
    ["low", "badge-low"],
    ["very low", "badge-low"],
    ["applicable", "badge-low"],
    ["yes", "badge-low"],
    ["implemented", "badge-low"],
    ["not applicable", "badge-na"],
    ["no", "badge-na"],
    ["in progress", "badge-progress"],
    ["planned", "badge-planned"],
    ["open", "badge-open"]
  ]);

  const MONO_HEADER_PATTERNS = [
    /^risk id$/i,
    /^control id$/i,
    /^nist ai rmf/i,
    /^score$/i,
    /^likelihood/i,
    /^impact/i,
    /^inherent risk$/i,
    /^residual /i,
    /^count/i
  ];

  const WIDE_HEADER_PATTERNS = [
    /threat event/i,
    /vulnerability/i,
    /mitigating controls/i,
    /justification/i,
    /implementation details/i,
    /description/i,
    /example application/i,
    /^likelihood \(nist/i,
    /^impact \(nist/i
  ];

  const state = {
    activeWorkbookId: WORKBOOKS[0].id,
    activeSheetName: "",
    searchQuery: "",
    cache: new Map(),
    parsedSheet: { banner: "", headers: [], rows: [] }
  };

  const els = {
    workbookButtons: Array.from(document.querySelectorAll(".workbook-pill")),
    sheetTabs: document.getElementById("sheet-tabs"),
    searchInput: document.getElementById("table-search"),
    rowCount: document.getElementById("row-count"),
    toolbarDownload: document.getElementById("toolbar-download"),
    statusBox: document.getElementById("explorer-status"),
    sheetBanner: document.getElementById("sheet-banner"),
    tableHead: document.getElementById("table-head"),
    tableBody: document.getElementById("table-body")
  };

  function getWorkbookMeta(id) {
    return WORKBOOKS.find((wb) => wb.id === id) || WORKBOOKS[0];
  }

  function setStatusError(title, messageHtml) {
    els.statusBox.hidden = false;
    els.statusBox.innerHTML = "";
    const heading = document.createElement("strong");
    heading.textContent = title;
    const body = document.createElement("div");
    body.innerHTML = messageHtml;
    els.statusBox.append(heading, body);

    els.sheetTabs.innerHTML = "";
    els.sheetBanner.hidden = true;
    els.tableHead.innerHTML = "";
    els.tableBody.innerHTML = "";
    els.rowCount.textContent = "Workbook unavailable";
  }

  function clearStatusError() {
    els.statusBox.hidden = true;
    els.statusBox.innerHTML = "";
  }

  function updateDownloadLink(meta) {
    els.toolbarDownload.href = meta.path;
    els.toolbarDownload.setAttribute("download", meta.filename);
  }

  function updateWorkbookButtons() {
    els.workbookButtons.forEach((btn) => {
      const isActive = btn.dataset.workbookId === state.activeWorkbookId;
      btn.classList.toggle("is-active", isActive);
      btn.setAttribute("aria-pressed", String(isActive));
    });
  }

  async function loadWorkbook(meta) {
    if (state.cache.has(meta.id)) {
      return state.cache.get(meta.id);
    }

    if (typeof XLSX === "undefined") {
      throw new Error("SHEETJS_MISSING");
    }

    const response = await fetch(meta.path);
    if (!response.ok) {
      throw new Error(`HTTP_${response.status}`);
    }

    const buffer = await response.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });
    state.cache.set(meta.id, workbook);
    return workbook;
  }

  function parseSheet(sheet) {
    const rawGrid = XLSX.utils.sheet_to_json(sheet, {
      header: 1,
      defval: "",
      raw: false
    });

    const nonEmptyRows = rawGrid.filter((row) =>
      row.some((cell) => String(cell).trim() !== "")
    );

    if (nonEmptyRows.length === 0) {
      return { banner: "", headers: [], rows: [] };
    }

    // Determine rightmost column with content
    const maxColCount = nonEmptyRows.reduce((max, row) => {
      let lastNonEmpty = -1;
      for (let i = row.length - 1; i >= 0; i -= 1) {
        if (String(row[i]).trim() !== "") {
          lastNonEmpty = i;
          break;
        }
      }
      return Math.max(max, lastNonEmpty + 1);
    }, 0);

    const normalized = nonEmptyRows.map((row) =>
      Array.from({ length: maxColCount }, (_, idx) =>
        row[idx] !== undefined && row[idx] !== null ? String(row[idx]).trim() : ""
      )
    );

    // Detect if the first row is a merged or single-cell title banner
    let banner = "";
    let startIdx = 0;
    const firstRowFilled = normalized[0].filter((val) => val !== "");
    const merges = Array.isArray(sheet["!merges"]) ? sheet["!merges"] : [];
    const hasTopRowMerge = merges.some((m) => m.s.r === 0 && m.e.c > m.s.c);

    if (
      normalized.length > 1 &&
      maxColCount > 1 &&
      (hasTopRowMerge || firstRowFilled.length === 1)
    ) {
      banner = firstRowFilled[0] || "";
      startIdx = 1;
    }

    const headers = normalized[startIdx] || [];
    const rows = normalized.slice(startIdx + 1);

    return { banner, headers, rows };
  }

  function renderSheetTabs(sheetNames) {
    els.sheetTabs.innerHTML = "";

    sheetNames.forEach((name) => {
      const tab = document.createElement("button");
      tab.type = "button";
      tab.className = "sheet-tab";
      tab.role = "tab";
      tab.textContent = name;

      const isActive = name === state.activeSheetName;
      tab.classList.toggle("is-active", isActive);
      tab.setAttribute("aria-selected", String(isActive));

      tab.addEventListener("click", () => {
        if (state.activeSheetName === name) return;
        state.activeSheetName = name;
        state.searchQuery = "";
        els.searchInput.value = "";
        renderSheetTabs(sheetNames);
        renderActiveSheet();
      });

      els.sheetTabs.appendChild(tab);
    });
  }

  function getBadgeClass(cellText) {
    return BADGE_CLASSES.get(cellText.trim().toLowerCase()) || "";
  }

  function getColumnClass(headerText, cellText) {
    if (MONO_HEADER_PATTERNS.some((re) => re.test(headerText))) {
      return "cell-mono";
    }
    if (/^(RSK-\d+|\d+\.\d+)$/.test(cellText)) {
      return "cell-mono";
    }
    if (WIDE_HEADER_PATTERNS.some((re) => re.test(headerText))) {
      return "cell-wide";
    }
    if (cellText.length > 48) {
      return "cell-wide";
    }
    if (cellText.length > 22) {
      return "cell-medium";
    }
    return "cell-compact";
  }

  function isSubheaderRow(row, headers) {
    if (headers.length !== 2 || row.length !== 2) return false;
    return (
      row[0].toLowerCase() === "implementation status" &&
      row[1].toLowerCase() === "count"
    );
  }

  function renderTable() {
    const { banner, headers, rows } = state.parsedSheet;
    const query = state.searchQuery.trim().toLowerCase();

    if (banner) {
      els.sheetBanner.hidden = false;
      els.sheetBanner.textContent = banner;
    } else {
      els.sheetBanner.hidden = true;
      els.sheetBanner.textContent = "";
    }

    // Render header row
    els.tableHead.innerHTML = "";
    if (headers.length > 0) {
      const tr = document.createElement("tr");
      headers.forEach((header) => {
        const th = document.createElement("th");
        th.scope = "col";
        th.textContent = header || "—";
        tr.appendChild(th);
      });
      els.tableHead.appendChild(tr);
    }

    const filteredRows = query
      ? rows.filter((row) =>
          row.some((cell) => cell.toLowerCase().includes(query))
        )
      : rows;

    const totalCount = rows.length;
    const shownCount = filteredRows.length;
    const noun = totalCount === 1 ? "entry" : "entries";
    els.rowCount.textContent = `Showing ${shownCount} of ${totalCount} ${noun}`;

    els.tableBody.innerHTML = "";

    if (headers.length === 0) {
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.className = "empty-state";
      td.textContent = "This worksheet contains no tabular data.";
      tr.appendChild(td);
      els.tableBody.appendChild(tr);
      return;
    }

    if (filteredRows.length === 0) {
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.colSpan = headers.length;
      td.className = "empty-state";
      td.textContent = query
        ? `No matching entries found for "${state.searchQuery.trim()}".`
        : "No entries available in this worksheet.";
      tr.appendChild(td);
      els.tableBody.appendChild(tr);
      return;
    }

    const fragment = document.createDocumentFragment();

    filteredRows.forEach((row) => {
      const tr = document.createElement("tr");
      if (isSubheaderRow(row, headers)) {
        tr.className = "subhead-row";
      }

      row.forEach((cellText, colIdx) => {
        const td = document.createElement("td");
        const headerText = headers[colIdx] || "";
        const badgeClass = getBadgeClass(cellText);

        if (badgeClass && !tr.classList.contains("subhead-row")) {
          td.className = "cell-compact";
          const span = document.createElement("span");
          span.className = `badge ${badgeClass}`;
          span.textContent = cellText;
          td.appendChild(span);
        } else {
          td.className = getColumnClass(headerText, cellText);
          td.textContent = cellText || "—";
        }

        tr.appendChild(td);
      });

      fragment.appendChild(tr);
    });

    els.tableBody.appendChild(fragment);
  }

  function renderActiveSheet() {
    const workbook = state.cache.get(state.activeWorkbookId);
    if (!workbook) return;

    const sheet = workbook.Sheets[state.activeSheetName];
    if (!sheet) return;

    state.parsedSheet = parseSheet(sheet);
    renderTable();
  }

  async function selectWorkbook(workbookId) {
    state.activeWorkbookId = workbookId;
    state.searchQuery = "";
    els.searchInput.value = "";
    updateWorkbookButtons();

    const meta = getWorkbookMeta(workbookId);
    updateDownloadLink(meta);
    els.rowCount.textContent = "Loading workbook…";

    try {
      clearStatusError();
      const workbook = await loadWorkbook(meta);

      if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
        setStatusError(
          "Empty Workbook",
          `No worksheets were found inside <code>${meta.filename}</code>.`
        );
        return;
      }

      state.activeSheetName = workbook.SheetNames[0];
      renderSheetTabs(workbook.SheetNames);
      renderActiveSheet();
    } catch (err) {
      if (err && err.message === "SHEETJS_MISSING") {
        setStatusError(
          "Unable to load SheetJS parser",
          "The browser could not load the SheetJS library from CDN. Check your network connection or download the <code>.xlsx</code> workbooks directly using the buttons above."
        );
        return;
      }

      const isFileProtocol = window.location.protocol === "file:";
      const guidance = isFileProtocol
        ? "Browsers block reading local <code>.xlsx</code> files over <code>file://</code> URLs. Serve this directory over a local HTTP server (for example, run <code>python -m http.server 8000</code> and open <code>http://localhost:8000</code>) or view the deployed GitHub Pages site."
        : `Could not fetch <code>${meta.path}</code>. Ensure the file exists in <code>assets/</code> and is served over HTTP/HTTPS. You can still use the download buttons above.`;

      setStatusError("Unable to load workbook preview", guidance);
    }
  }

  function init() {
    els.workbookButtons.forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.dataset.workbookId;
        if (id && id !== state.activeWorkbookId) {
          selectWorkbook(id);
        }
      });
    });

    els.searchInput.addEventListener("input", (event) => {
      state.searchQuery = event.target.value;
      renderTable();
    });

    selectWorkbook(state.activeWorkbookId);
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
