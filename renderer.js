// ============================================================================
// renderer.js — UI logic for GBG Formatter
// ============================================================================

const dropZone = document.getElementById("dropZone");
const fileInfo = document.getElementById("fileInfo");
const fileIcon = document.getElementById("fileIcon");
const fileName = document.getElementById("fileName");
const fileExt = document.getElementById("fileExt");
const actions = document.getElementById("actions");
const btnFormat = document.getElementById("btnFormat");
const btnLogo = document.getElementById("btnLogo");
const logoStatus = document.getElementById("logoStatus");
const statusEl = document.getElementById("status");

let selectedFile = null;
let selectedLogo = null;

// ── Drop zone ───────────────────────────────────────────────────────────────

dropZone.addEventListener("click", async () => {
  const filePath = await window.api.selectFile();
  if (filePath) handleFileSelected(filePath);
});

dropZone.addEventListener("dragover", (e) => {
  e.preventDefault();
  e.stopPropagation();
  dropZone.classList.add("drag-over");
});

dropZone.addEventListener("dragleave", (e) => {
  e.preventDefault();
  e.stopPropagation();
  dropZone.classList.remove("drag-over");
});

dropZone.addEventListener("drop", (e) => {
  e.preventDefault();
  e.stopPropagation();
  dropZone.classList.remove("drag-over");

  const files = e.dataTransfer.files;
  if (files.length > 0) {
    const filePath = files[0].path;
    const ext = filePath.split(".").pop().toLowerCase();
    if (ext === "pptx" || ext === "docx") {
      handleFileSelected(filePath);
    } else {
      setStatus("Filtypen stöds inte. Använd .pptx eller .docx", "error");
    }
  }
});

function handleFileSelected(filePath) {
  selectedFile = filePath;
  const name = filePath.split(/[\\/]/).pop();
  const ext = name.split(".").pop().toLowerCase();

  fileName.textContent = name;
  fileExt.textContent = ext === "pptx" ? "PowerPoint-presentation" : "Word-dokument";
  fileIcon.textContent = ext === "pptx" ? "📊" : "📝";

  fileInfo.classList.add("visible");
  actions.classList.add("visible");
  setStatus("");
}

// ── Logo selection ──────────────────────────────────────────────────────────

btnLogo.addEventListener("click", async () => {
  const logoPath = await window.api.selectLogo();
  if (logoPath) {
    selectedLogo = logoPath;
    const name = logoPath.split(/[\\/]/).pop();
    logoStatus.textContent = name;
  }
});

// ── Format button ───────────────────────────────────────────────────────────

btnFormat.addEventListener("click", async () => {
  if (!selectedFile) return;

  // Determine default output name
  const name = selectedFile.split(/[\\/]/).pop();
  const ext = "." + name.split(".").pop().toLowerCase();
  const baseName = name.replace(new RegExp("\\" + ext + "$", "i"), "");
  const defaultOutput = selectedFile.replace(
    new RegExp("\\" + ext + "$", "i"),
    "_gbg" + ext
  );
  const defaultName = baseName + "_gbg" + ext;

  const outputPath = await window.api.selectOutput(defaultName);
  if (!outputPath) return;

  // Disable button, show spinner
  btnFormat.disabled = true;
  btnFormat.textContent = "Formaterar...";
  setStatus('<span class="spinner"></span> Bearbetar dokumentet...', "processing");

  const result = await window.api.formatDocument({
    inputPath: selectedFile,
    outputPath: outputPath,
    logoPath: selectedLogo,
  });

  btnFormat.disabled = false;
  btnFormat.textContent = "Formatera dokument";

  if (result.success) {
    const outName = result.outputPath.split(/[\\/]/).pop();
    setStatus("Klart! Sparat som: " + outName, "success");
  } else {
    setStatus("Fel: " + result.error, "error");
  }
});

// ── Helpers ─────────────────────────────────────────────────────────────────

function setStatus(html, cls) {
  statusEl.innerHTML = html;
  statusEl.className = "status" + (cls ? " " + cls : "");
}
