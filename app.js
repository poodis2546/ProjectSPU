const fileInput = document.getElementById("fileInput");
const sheetSelect = document.getElementById("sheetSelect");
const searchInput = document.getElementById("searchInput");
const downloadBtn = document.getElementById("downloadBtn");
const table = document.getElementById("dataTable");
const thead = table.querySelector("thead");
const tbody = table.querySelector("tbody");
const emptyState = document.getElementById("emptyState");
const stats = document.getElementById("stats");

let workbook;
let rawRows = [];
let filteredRows = [];

function renderStats() {
  if (!rawRows.length) {
    stats.innerHTML = "";
    return;
  }

  const headers = Object.keys(rawRows[0] || {});
  const filled = rawRows.reduce((acc, row) => {
    const hasValue = Object.values(row).some((v) => String(v ?? "").trim() !== "");
    return acc + (hasValue ? 1 : 0);
  }, 0);

  stats.innerHTML = `
    <article class="stat"><div class="label">จำนวนคอลัมน์</div><div class="value">${headers.length}</div></article>
    <article class="stat"><div class="label">จำนวนแถวทั้งหมด</div><div class="value">${rawRows.length}</div></article>
    <article class="stat"><div class="label">แถวที่มีข้อมูล</div><div class="value">${filled}</div></article>
    <article class="stat"><div class="label">แถวหลังกรอง</div><div class="value">${filteredRows.length}</div></article>
  `;
}

function renderTable(rows) {
  tbody.innerHTML = "";
  thead.innerHTML = "";

  if (!rows.length) {
    table.style.display = "none";
    emptyState.style.display = "block";
    emptyState.textContent = "ไม่พบข้อมูลจากเงื่อนไขค้นหา";
    renderStats();
    return;
  }

  const headers = Object.keys(rows[0]);

  const trHead = document.createElement("tr");
  headers.forEach((h) => {
    const th = document.createElement("th");
    th.textContent = h;
    trHead.appendChild(th);
  });
  thead.appendChild(trHead);

  rows.forEach((row) => {
    const tr = document.createElement("tr");
    headers.forEach((h) => {
      const td = document.createElement("td");
      td.textContent = row[h] ?? "";
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });

  table.style.display = "table";
  emptyState.style.display = "none";
  renderStats();
}

function applyFilter() {
  const keyword = searchInput.value.trim().toLowerCase();
  filteredRows = rawRows.filter((row) =>
    Object.values(row).some((v) => String(v ?? "").toLowerCase().includes(keyword))
  );
  renderTable(filteredRows);
}

function loadSheet(sheetName) {
  const ws = workbook.Sheets[sheetName];
  rawRows = XLSX.utils.sheet_to_json(ws, { defval: "" });
  filteredRows = rawRows;
  searchInput.value = "";
  searchInput.disabled = false;
  downloadBtn.disabled = false;
  applyFilter();
}

fileInput.addEventListener("change", async (event) => {
  const file = event.target.files?.[0];
  if (!file) return;

  const arrayBuffer = await file.arrayBuffer();
  workbook = XLSX.read(arrayBuffer, { type: "array" });

  sheetSelect.innerHTML = "";
  workbook.SheetNames.forEach((sheetName) => {
    const option = document.createElement("option");
    option.value = sheetName;
    option.textContent = sheetName;
    sheetSelect.appendChild(option);
  });

  sheetSelect.disabled = false;
  loadSheet(workbook.SheetNames[0]);
});

sheetSelect.addEventListener("change", () => {
  if (!workbook) return;
  loadSheet(sheetSelect.value);
});

searchInput.addEventListener("input", applyFilter);

downloadBtn.addEventListener("click", () => {
  if (!filteredRows.length) return;

  const ws = XLSX.utils.json_to_sheet(filteredRows);
  const csv = XLSX.utils.sheet_to_csv(ws);
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = "filtered-data.csv";
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(link.href);
});
