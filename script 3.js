// script.js
// This is the part that makes the upload button "really" work:
// it actually reads the content of each file (instead of just storing the
// file name), using three free libraries loaded in index.html:
//   - pdf.js      -> reads text out of PDF files
//   - SheetJS/xlsx -> reads rows out of Excel files
//   - PapaParse   -> reads rows out of CSV files
// Everything is saved with localStorage, so it survives a page refresh,
// but it only lives in THIS browser (that's the GitHub Pages limitation —
// there's no server here to share data between visitors/devices).

// Point pdf.js at its worker file (must match the version in index.html)
pdfjsLib.GlobalWorkerOptions.workerSrc =
  "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";

const STORAGE_KEY = "accfin_documents";

function loadDocs() {
  try { return JSON.parse(localStorage.getItem(STORAGE_KEY)) || []; }
  catch (e) { return []; }
}
function saveDocs(docs) {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(docs));
}

// ---- helpers that guess useful fields out of raw text ----
function guessTotal(text) {
  const labeled = [...text.matchAll(/(?:total|amount due|grand total|net payable)[^\d\-]{0,15}([\d,]+\.?\d*)/gi)];
  if (labeled.length) return parseFloat(labeled[labeled.length - 1][1].replace(/,/g, ""));
  const nums = [...text.matchAll(/\d{1,3}(?:,\d{3})*(?:\.\d{2})?/g)].map(n => parseFloat(n[0].replace(/,/g, "")));
  return nums.length ? Math.max(...nums) : null;
}
function guessDate(text) {
  const m = text.match(/\b(\d{4}-\d{2}-\d{2})\b/) || text.match(/\b(\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4})\b/);
  return m ? m[1] : null;
}
function classify(name, text) {
  const s = (name + " " + text.slice(0, 300)).toLowerCase();
  if (/bank|statement/.test(s)) return "Bank statement";
  if (/invoice|inv[-_ ]?\d/.test(s)) return "Invoice";
  if (/receipt/.test(s)) return "Receipt";
  return "Other";
}

// ---- real readers for each file type ----
async function readPDF(file) {
  const buf = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
  let text = "";
  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const content = await page.getTextContent();
    text += content.items.map(it => it.str).join(" ") + "\n";
  }
  return text;
}

function readExcel(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false });
        resolve(rows.map(r => r.join(" | ")).join("\n"));
      } catch (err) { reject(err); }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

function readCSV(file) {
  return new Promise((resolve, reject) => {
    Papa.parse(file, {
      complete: (res) => resolve(res.data.map(r => r.join(" | ")).join("\n")),
      error: reject,
    });
  });
}

function readText(file) {
  return file.text();
}

async function readImage(file) {
  // No OCR library is loaded by default (OCR engines are large).
  // The file is still saved and previewable; text extraction returns empty.
  // To add real OCR later: include Tesseract.js from a CDN and call
  // Tesseract.recognize(file, 'eng') here instead of returning "".
  return "";
}

async function processFile(file) {
  const ext = file.name.split(".").pop().toLowerCase();
  let text = "";

  if (ext === "pdf") text = await readPDF(file);
  else if (ext === "xlsx" || ext === "xls") text = await readExcel(file);
  else if (ext === "csv") text = await readCSV(file);
  else if (ext === "txt") text = await readText(file);
  else if (["png", "jpg", "jpeg"].includes(ext)) text = await readImage(file);

  return {
    name: file.name,
    size: file.size,
    type: classify(file.name, text),
    date: guessDate(text),
    total: guessTotal(text),
    textPreview: text.slice(0, 1500),
    uploadedAt: new Date().toISOString(),
  };
}

// ---- UI wiring ----
const fileInput = document.getElementById("fileInput");
const uploadBtn = document.getElementById("uploadBtn");
const clearBtn = document.getElementById("clearBtn");
const fileBox = document.getElementById("fileBox");
const statusEl = document.getElementById("status");
const resultEl = document.getElementById("result");
const tbody = document.querySelector("#docsTable tbody");

// Files the user has picked but not uploaded yet. This array — not the raw
// <input> — is what "Upload & Read" will actually use, so removing one item
// here really removes it, and picking a new file never wipes the others out.
let selectedFiles = [];

function renderFileBox() {
  fileBox.innerHTML = selectedFiles.map((f, i) => `
    <li>
      <span>${f.name} (${(f.size / 1024).toFixed(1)} KB)</span>
      <button class="remove" title="Remove this file" onclick="removeSelectedFile(${i})">✕</button>
    </li>
  `).join("");
}

function removeSelectedFile(index) {
  selectedFiles.splice(index, 1);
  renderFileBox();
}
window.removeSelectedFile = removeSelectedFile; // needed for the inline onclick above

// Every time the file picker is used, ADD the new picks to the list instead
// of replacing it, skipping exact duplicates (same name + size already queued).
fileInput.addEventListener("change", () => {
  for (const f of fileInput.files) {
    const already = selectedFiles.some(s => s.name === f.name && s.size === f.size);
    if (!already) selectedFiles.push(f);
  }
  fileInput.value = ""; // reset so picking the same file again still fires "change"
  renderFileBox();
});

clearBtn.addEventListener("click", () => {
  selectedFiles = [];
  renderFileBox();
  statusEl.textContent = "";
  resultEl.textContent = "No file processed yet.";
});

function renderTable() {
  const docs = loadDocs();
  tbody.innerHTML = docs.map((d, i) => `
    <tr>
      <td>${d.name}</td>
      <td><span class="tag">${d.type}</span></td>
      <td>${d.date || "—"}</td>
      <td>${d.total ?? "—"}</td>
      <td><button onclick="deleteDoc(${i})" class="btn" style="padding:4px 9px;font-size:12px;background:#c0392b">Delete</button></td>
    </tr>
  `).join("") || `<tr><td colspan="5">No documents yet.</td></tr>`;
}

function deleteDoc(index) {
  const docs = loadDocs();
  docs.splice(index, 1);
  saveDocs(docs);
  renderTable();
}
window.deleteDoc = deleteDoc; // needed because the button above calls it inline

uploadBtn.addEventListener("click", async () => {
  if (!selectedFiles.length) { statusEl.textContent = "Choose at least one file first."; return; }

  statusEl.textContent = "Reading file(s)...";
  resultEl.textContent = "";
  const docs = loadDocs();

  for (const file of selectedFiles) {
    try {
      const parsed = await processFile(file);
      docs.push(parsed);
      resultEl.textContent += `--- ${parsed.name} ---\nType: ${parsed.type}\nGuessed date: ${parsed.date || "not found"}\nGuessed total: ${parsed.total ?? "not found"}\n\n${parsed.textPreview || "(no text extracted)"}\n\n`;
    } catch (err) {
      resultEl.textContent += `--- ${file.name} ---\nCould not read this file: ${err.message}\n\n`;
    }
  }

  saveDocs(docs);
  renderTable();
  statusEl.textContent = "Done.";

  // uploaded successfully — empty the file box so it's ready for the next batch
  selectedFiles = [];
  renderFileBox();
});

renderTable();
