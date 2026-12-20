(() => {
  "use strict";

  const MAX_UPLOAD_BYTES = 50 * 1024 * 1024; // 50 MB client-side guard
  const XLSX_MIME =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

  const state = {
    inspected: null,
    outputBlob: null,
    outputFilename: null,
    busy: false,
  };

  const els = {
    dropzone: document.getElementById("dropzone"),
    fileInput: document.getElementById("fileInput"),
    fileRow: document.getElementById("fileRow"),
    fileName: document.getElementById("fileName"),
    fileSize: document.getElementById("fileSize"),
    fileBadge: document.getElementById("fileBadge"),
    removeBtn: document.getElementById("removeBtn"),
    globalError: document.getElementById("globalError"),
    conflictBox: document.getElementById("conflictBox"),
    conflictText: document.getElementById("conflictText"),
    replaceCheckbox: document.getElementById("replaceCheckbox"),
    replaceLabel: document.getElementById("replaceLabel"),
    transformBtn: document.getElementById("transformBtn"),
    statusBlock: document.getElementById("statusBlock"),
    statusCenter: document.getElementById("statusCenter"),
    statusPill: document.getElementById("statusPill"),
    statusSpinner: document.getElementById("statusSpinner"),
    statusPillText: document.getElementById("statusPillText"),
    statusDesc: document.getElementById("statusDesc"),
    warningsBox: document.getElementById("warningsBox"),
    downloadBlock: document.getElementById("downloadBlock"),
    downloadBtn: document.getElementById("downloadBtn"),
    outputFilename: document.getElementById("outputFilename"),
  };

  function formatBytes(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function showError(message) {
    els.globalError.textContent = message;
    els.globalError.classList.remove("hidden");
  }

  function clearError() {
    els.globalError.textContent = "";
    els.globalError.classList.add("hidden");
  }

  function setFileBadge(text, variant) {
    els.fileBadge.textContent = text;
    els.fileBadge.className = `status-chip chip-${variant}`;
  }

  function resetAll() {
    state.inspected = null;
    state.outputBlob = null;
    state.outputFilename = null;
    state.busy = false;
    els.fileInput.value = "";
    els.fileRow.classList.add("hidden");
    els.conflictBox.classList.add("hidden");
    els.statusBlock.classList.add("hidden");
    els.statusCenter.classList.remove("is-done");
    els.warningsBox.classList.add("hidden");
    els.downloadBlock.classList.add("hidden");
    els.replaceCheckbox.checked = false;
    els.transformBtn.disabled = true;
    clearError();
  }

  function setWorkingStatus(message, desc) {
    els.statusBlock.classList.remove("hidden");
    els.statusCenter.classList.remove("is-done");
    els.downloadBlock.classList.add("hidden");
    els.warningsBox.classList.add("hidden");
    els.statusPill.className = "status-pill pill-working";
    els.statusSpinner.classList.remove("hidden");
    els.statusPillText.textContent = message;
    els.statusDesc.textContent = desc || "";
  }

  function setCompleteStatus(result) {
    els.statusBlock.classList.remove("hidden");
    els.statusCenter.classList.add("is-done");
    els.statusPill.className = "status-pill pill-done";
    els.statusSpinner.classList.add("hidden");
    els.statusPillText.textContent = "✓ Transformation Complete";

    const names = result.sheetsCreated;
    els.statusDesc.textContent = `Generated ${names[0]}, ${names[1]}, and ${names[2]}.`;

    if (result.warnings && result.warnings.length > 0) {
      els.warningsBox.textContent = result.warnings.join(" • ");
      els.warningsBox.classList.remove("hidden");
    } else {
      els.warningsBox.classList.add("hidden");
    }

    els.outputFilename.textContent = `File: ${result.outputFilename}`;
    els.downloadBlock.classList.remove("hidden");
  }

  // Yield briefly so mobile browsers paint the spinner before heavy XML work
  function nextFrame() {
    return new Promise((resolve) => setTimeout(resolve, 20));
  }

  async function runTransformation(replaceExisting) {
    if (!state.inspected || state.busy) return;
    state.busy = true;
    els.transformBtn.disabled = true;
    els.conflictBox.classList.add("hidden");
    clearError();
    setWorkingStatus(
      "Transforming workbook...",
      "Building Object OSS note combination, Main Object list per type, and Numbers for PPT."
    );

    try {
      await nextFrame();
      const result = await window.SAPTransformer.transformInspected(state.inspected, {
        replaceExisting: Boolean(replaceExisting),
      });
      state.outputBlob = result.outputData;
      state.outputFilename = result.outputFilename;
      setFileBadge("✓ Ready", "ready");
      setCompleteStatus(result);
    } catch (err) {
      els.statusBlock.classList.add("hidden");
      els.statusCenter.classList.remove("is-done");
      setFileBadge("Failed", "error");
      showError(err && err.message ? err.message : "Unexpected error while transforming workbook.");
    } finally {
      state.busy = false;
      els.transformBtn.disabled = !els.replaceCheckbox.checked;
    }
  }

  async function handleFile(file) {
    if (!file || state.busy) return;
    resetAll();

    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      showError("Unsupported file format. Please upload a modern Excel (.xlsx) workbook.");
      return;
    }
    if (file.size === 0) {
      showError("Uploaded file is empty.");
      return;
    }
    if (file.size > MAX_UPLOAD_BYTES) {
      showError("File exceeds the 50 MB browser processing limit.");
      return;
    }

    state.busy = true;
    els.fileRow.classList.remove("hidden");
    els.fileName.textContent = file.name;
    els.fileSize.textContent = formatBytes(file.size);
    setFileBadge("Checking...", "warn");

    try {
      await nextFrame();
      const buffer = await file.arrayBuffer();
      const inspected = await window.SAPTransformer.inspectWorkbook(
        window.JSZip,
        buffer,
        file.name
      );

      state.inspected = inspected;
      const r = inspected.readiness;

      if (!r.ready) {
        setFileBadge("Action Required", "error");
        showError(r.errors.join(" ") || "Workbook is missing required sheets or columns.");
        state.busy = false;
        return;
      }

      if (r.targetSheetExists) {
        setFileBadge("Existing Sheets", "warn");
        const existing = r.existingTargetSheets.map((n) => `'${n}'`).join(", ");
        els.conflictText.textContent = `This workbook already contains ${existing}. Confirm below to replace them in the output copy.`;
        els.replaceLabel.textContent = `Replace existing sheet(s): ${existing}`;
        els.conflictBox.classList.remove("hidden");
        state.busy = false;
        return;
      }

      setFileBadge("✓ Ready", "ready");
      state.busy = false;
      await runTransformation(false);
    } catch (err) {
      state.busy = false;
      setFileBadge("Error", "error");
      showError(err && err.message ? err.message : "Unexpected error while reading workbook.");
    }
  }

  function triggerDownload() {
    if (!state.outputBlob || !state.outputFilename) return;
    // Always enforce the official .xlsx MIME type so mobile browsers don't rename it to .zip
    const xlsxBlob =
      state.outputBlob.type === XLSX_MIME
        ? state.outputBlob
        : new Blob([state.outputBlob], { type: XLSX_MIME });
    const url = URL.createObjectURL(xlsxBlob);
    const link = document.createElement("a");
    link.href = url;
    link.download = state.outputFilename;
    link.type = XLSX_MIME;
    link.rel = "noopener";
    document.body.appendChild(link);
    link.click();
    link.remove();
    // Generous delay for iOS Safari / mobile browsers to complete save
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }

  // Event bindings
  els.dropzone.addEventListener("click", () => els.fileInput.click());
  els.dropzone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      els.fileInput.click();
    }
  });
  els.fileInput.addEventListener("change", () => {
    if (els.fileInput.files && els.fileInput.files[0]) {
      handleFile(els.fileInput.files[0]);
    }
  });

  ["dragenter", "dragover"].forEach((evt) => {
    els.dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      els.dropzone.classList.add("dragover");
    });
  });
  ["dragleave", "drop"].forEach((evt) => {
    els.dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      els.dropzone.classList.remove("dragover");
    });
  });
  els.dropzone.addEventListener("drop", (e) => {
    const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (file) handleFile(file);
  });

  els.removeBtn.addEventListener("click", resetAll);
  els.replaceCheckbox.addEventListener("change", () => {
    els.transformBtn.disabled = !els.replaceCheckbox.checked;
  });
  els.transformBtn.addEventListener("click", () => {
    if (els.replaceCheckbox.checked) {
      runTransformation(true);
    }
  });
  els.downloadBtn.addEventListener("click", triggerDownload);
})();
