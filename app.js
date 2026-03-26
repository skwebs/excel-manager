// ─── State ────────────────────────────────────────────────────────────────────
let parsedSheets = []; // [{ name, data: [{...}] }]
let activeSheetIdx = 0;
let importedFileName = "";

// ─── Demo data ────────────────────────────────────────────────────────────────
const DEMO_SHEETS = [
  {
    name: "Employees",
    data: [
      {
        ID: 1,
        Name: "Satish Sharma",
        Role: "Developer",
        Department: "Engineering",
        Salary: 85000,
      },
      {
        ID: 2,
        Name: "Anjali Verma",
        Role: "Designer",
        Department: "Product",
        Salary: 72000,
      },
      {
        ID: 3,
        Name: "Ravi Kumar",
        Role: "Manager",
        Department: "Operations",
        Salary: 95000,
      },
      {
        ID: 4,
        Name: "Priya Singh",
        Role: "QA Engineer",
        Department: "Engineering",
        Salary: 68000,
      },
    ],
  },
  {
    name: "Projects",
    data: [
      {
        ProjectID: "P001",
        Title: "School Portal",
        Status: "Live",
        Budget: 120000,
      },
      {
        ProjectID: "P002",
        Title: "Finance Ledger",
        Status: "In Progress",
        Budget: 45000,
      },
      {
        ProjectID: "P003",
        Title: "Mobile App",
        Status: "Planning",
        Budget: 80000,
      },
    ],
  },
];

// ─── Utility: Export workbook ─────────────────────────────────────────────────
function exportToExcel(sheets, filename) {
  const wb = XLSX.utils.book_new();

  sheets.forEach(({ name, data }) => {
    if (!data.length) return;

    const ws = XLSX.utils.json_to_sheet(data);

    // Auto-fit column widths
    const keys = Object.keys(data[0]);
    ws["!cols"] = keys.map((key) => ({
      wch:
        Math.max(key.length, ...data.map((r) => String(r[key] ?? "").length)) +
        2,
    }));

    // Bold + styled header row
    const range = XLSX.utils.decode_range(ws["!ref"]);
    for (let C = range.s.c; C <= range.e.c; C++) {
      const addr = XLSX.utils.encode_cell({ r: 0, c: C });
      if (ws[addr]) {
        ws[addr].s = {
          font: { bold: true, color: { rgb: "FFFFFF" } },
          fill: { fgColor: { rgb: "1A1A0E" } },
          alignment: { horizontal: "center" },
        };
      }
    }

    XLSX.utils.book_append_sheet(wb, ws, name);
  });

  XLSX.writeFile(wb, filename);
}

// ─── Utility: Render table ────────────────────────────────────────────────────
function renderTable(sheet) {
  const thead = document.getElementById("table-head");
  const tbody = document.getElementById("table-body");

  if (!sheet || !sheet.data.length) {
    thead.innerHTML = "";
    tbody.innerHTML =
      '<tr><td style="color:#606880;padding:20px">No data</td></tr>';
    return;
  }

  const headers = Object.keys(sheet.data[0]);

  thead.innerHTML =
    "<tr>" + headers.map((h) => `<th>${h}</th>`).join("") + "</tr>";

  tbody.innerHTML = sheet.data
    .map(
      (row, i) =>
        `<tr class="${i % 2 === 0 ? "even" : "odd"}">` +
        headers.map((h) => `<td>${row[h] ?? ""}</td>`).join("") +
        "</tr>",
    )
    .join("");
}

// ─── Utility: Render tabs ─────────────────────────────────────────────────────
function renderTabs() {
  const tabsEl = document.getElementById("sheet-tabs");
  tabsEl.innerHTML = parsedSheets
    .map(
      (s, i) =>
        `<button class="sheet-tab ${i === activeSheetIdx ? "active" : ""}" data-idx="${i}">
      📋 ${s.name}
      <span class="tab-badge">${s.data.length} rows</span>
    </button>`,
    )
    .join("");

  tabsEl.querySelectorAll(".sheet-tab").forEach((btn) => {
    btn.addEventListener("click", () => {
      activeSheetIdx = parseInt(btn.dataset.idx);
      renderTabs();
      renderTable(parsedSheets[activeSheetIdx]);
    });
  });
}

// ─── Read file ────────────────────────────────────────────────────────────────
async function readFile(file) {
  showError("");
  showStatus("");

  try {
    const buffer = await file.arrayBuffer();
    const wb = XLSX.read(buffer, { type: "array", cellStyles: true });

    parsedSheets = wb.SheetNames.map((name) => {
      const ws = wb.Sheets[name];
      const data = XLSX.utils.sheet_to_json(ws, { defval: "" });
      return { name, data };
    });

    importedFileName = file.name;
    activeSheetIdx = 0;

    // Update UI
    showStatus(
      `${file.name} — ${parsedSheets.length} sheet${parsedSheets.length > 1 ? "s" : ""} loaded`,
    );
    document.getElementById("import-actions").style.display = "flex";
    document.getElementById("preview-section").style.display = "block";

    renderTabs();
    renderTable(parsedSheets[0]);
  } catch (err) {
    showError(
      "⚠️ Failed to read file. Make sure it's a valid .xlsx, .xls, or .csv.",
    );
    console.error(err);
  }
}

// ─── UI helpers ───────────────────────────────────────────────────────────────
function showStatus(msg) {
  const el = document.getElementById("status");
  const txt = document.getElementById("status-text");
  if (msg) {
    txt.textContent = msg;
    el.classList.add("visible");
  } else {
    el.classList.remove("visible");
  }
}
function showError(msg) {
  const el = document.getElementById("error-box");
  el.textContent = msg;
  msg ? el.classList.add("visible") : el.classList.remove("visible");
}

// ─── Event: File input ────────────────────────────────────────────────────────
document.getElementById("fileInput").addEventListener("change", (e) => {
  if (e.target.files[0]) readFile(e.target.files[0]);
});

// ─── Event: Drag & Drop ───────────────────────────────────────────────────────
const dropzone = document.getElementById("dropzone");
dropzone.addEventListener("dragover", (e) => {
  e.preventDefault();
  dropzone.classList.add("over");
});
dropzone.addEventListener("dragleave", () => dropzone.classList.remove("over"));
dropzone.addEventListener("drop", (e) => {
  e.preventDefault();
  dropzone.classList.remove("over");
  const file = e.dataTransfer.files[0];
  if (file) readFile(file);
});

// ─── Event: Export imported ───────────────────────────────────────────────────
document.getElementById("btn-export-imported").addEventListener("click", () => {
  const name = importedFileName.replace(/\.[^/.]+$/, "") + "-export.xlsx";
  exportToExcel(parsedSheets, name);
});

// ─── Event: Export demo ───────────────────────────────────────────────────────
document.getElementById("btn-export-demo").addEventListener("click", () => {
  exportToExcel(DEMO_SHEETS, "demo-export.xlsx");
});

// ─── Event: Clear ─────────────────────────────────────────────────────────────
document.getElementById("btn-clear").addEventListener("click", () => {
  parsedSheets = [];
  importedFileName = "";
  activeSheetIdx = 0;
  showStatus("");
  showError("");
  document.getElementById("import-actions").style.display = "none";
  document.getElementById("preview-section").style.display = "none";
  document.getElementById("fileInput").value = "";
});
