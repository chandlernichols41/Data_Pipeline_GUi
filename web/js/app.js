/* DOM wiring for the SPR web scorer. All logic lives in spr-core.js — this
 * file just handles file selection/drag-drop, calling into that module, and
 * rendering results + the CSV download. No REDCap code here at all. */

const dropzone     = document.getElementById("dropzone");
const fileInput    = document.getElementById("fileInput");
const fileListEl   = document.getElementById("fileList");
const runBtn       = document.getElementById("runBtn");
const downloadBtn  = document.getElementById("downloadBtn");
const logEl        = document.getElementById("log");
const resultsPanel = document.getElementById("resultsPanel");
const tableWrap    = document.getElementById("tableWrap");

let selectedFiles = [];
let resultRows = [];

function setLog(text, cls) {
  logEl.textContent = text;
  logEl.className = cls || "";
}

function renderFileList() {
  fileListEl.textContent = selectedFiles.length
    ? `${selectedFiles.length} file(s): ${selectedFiles.map((f) => f.name).join(", ")}`
    : "";
  runBtn.disabled = selectedFiles.length === 0;
}

function addFiles(fileListLike) {
  const incoming = Array.from(fileListLike).filter((f) => f.name.toLowerCase().endsWith(".txt"));
  const existingNames = new Set(selectedFiles.map((f) => f.name));
  for (const f of incoming) {
    if (!existingNames.has(f.name)) selectedFiles.push(f);
  }
  renderFileList();
}

dropzone.addEventListener("click", () => fileInput.click());
fileInput.addEventListener("change", (e) => addFiles(e.target.files));

["dragenter", "dragover"].forEach((evt) =>
  dropzone.addEventListener(evt, (e) => {
    e.preventDefault();
    dropzone.classList.add("drag");
  })
);
["dragleave", "drop"].forEach((evt) =>
  dropzone.addEventListener(evt, (e) => {
    e.preventDefault();
    dropzone.classList.remove("drag");
  })
);
dropzone.addEventListener("drop", (e) => {
  if (e.dataTransfer && e.dataTransfer.files) addFiles(e.dataTransfer.files);
});

function readFileAsText(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(reader.error);
    reader.readAsText(file);
  });
}

function getHeaderLines() {
  const checked = document.querySelector('input[name="headerLines"]:checked');
  return parseInt(checked.value, 10);
}

function renderTable(rows) {
  if (rows.length === 0) {
    resultsPanel.style.display = "none";
    return;
  }
  const cols = MERGED_COLUMNS;
  const thead = `<thead><tr>${cols.map((c) => `<th>${c}</th>`).join("")}</tr></thead>`;
  const tbody = `<tbody>${rows
    .map((row) => `<tr>${cols.map((c) => `<td>${row[c]}</td>`).join("")}</tr>`)
    .join("")}</tbody>`;
  tableWrap.innerHTML = `<table>${thead}${tbody}</table>`;
  resultsPanel.style.display = "";
}

runBtn.addEventListener("click", async () => {
  runBtn.disabled = true;
  downloadBtn.disabled = true;
  setLog("Scoring…");
  resultRows = [];

  const headerLines = getHeaderLines();
  let skipped = 0;

  for (const file of selectedFiles) {
    try {
      const text = await readFileAsText(file);
      const metrics = analyzeSubject(file.name, text, headerLines);
      if (metrics) {
        resultRows.push(metrics);
      } else {
        skipped++;
      }
    } catch (err) {
      skipped++;
      console.error(`Failed to read ${file.name}:`, err);
    }
  }

  renderTable(resultRows);

  if (resultRows.length === 0) {
    setLog(
      "No valid trials found in any selected file. Double-check the " +
        "Header Lines to Skip setting (4 vs 8) and try again.",
      "err"
    );
  } else {
    const skipNote = skipped ? ` (${skipped} file(s) skipped — no valid trials found)` : "";
    setLog(`✔ Scored ${resultRows.length} subject(s)${skipNote}.`, "ok");
    downloadBtn.disabled = false;
  }

  runBtn.disabled = false;
});

downloadBtn.addEventListener("click", () => {
  if (resultRows.length === 0) return;
  const csv = buildMergedCsv(resultRows);
  const blob = new Blob([csv], { type: "text/csv" });
  const url = URL.createObjectURL(blob);
  const today = new Date().toISOString().slice(0, 10);
  const a = document.createElement("a");
  a.href = url;
  a.download = `merged_all_${today}.csv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
});
