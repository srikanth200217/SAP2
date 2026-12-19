(() => {
  "use strict";

  const state = {
    sessionId: null,
    inspectData: null,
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
    state.sessionId = null;
    state.inspectData = null;
    state.busy = false;
    els.fileInput.value = "";
    els.fileRow.classList.add("hidden");
    els.conflictBox.classList.add("hidden");
    els.statusBlock.classList.add("hidden");
    els.statusPill.parentElement.classList.remove("is-done");
    els.warningsBox.classList.add("hidden");
    els.downloadBlock.classList.add("hidden");
    els.replaceCheckbox.checked = false;
    els.transformBtn.disabled = true;
    clearError();
  }

  function setWorkingStatus(message, desc) {
    els.statusBlock.classList.remove("hidden");
    els.downloadBlock.classList.add("hidden");
    els.warningsBox.classList.add("hidden");
    els.statusPill.className = "status-pill pill-working";
    els.statusPill.parentElement.classList.remove("is-done");
    els.statusSpinner.classList.remove("hidden");
    els.statusPillText.textContent = message;
    els.statusDesc.textContent = desc || "";
  }

  function setCompleteStatus(report) {
    els.statusBlock.classList.remove("hidden");
    els.statusPill.className = "status-pill pill-done";
    els.statusPill.parentElement.classList.add("is-done");
    els.statusSpinner.classList.add("hidden");
    els.statusPillText.textContent = "✓ Transformation Complete";

    const names = report.rule_reports.map((r) => r.target_sheet);
    if (names.length >= 2) {
      const last = names[names.length - 1];
      const lead = names.slice(0, -1).join(", ");
      els.statusDesc.textContent = `Generated ${lead}, and ${last}.`;
    } else if (names.length === 1) {
      els.statusDesc.textContent = `Generated ${names[0]}.`;
    } else {
      els.statusDesc.textContent = "Workbook updated successfully.";
    }

    if (report.warnings && report.warnings.length > 0) {
      els.warningsBox.textContent = report.warnings.join(" • ");
      els.warningsBox.classList.remove("hidden");
    } else {
      els.warningsBox.classList.add("hidden");
    }

    els.outputFilename.textContent = `File: ${report.output_filename}`;
    els.downloadBlock.classList.remove("hidden");
  }

  async function runTransformation(replaceExisting) {
    if (!state.sessionId || state.busy) return;
    state.busy = true;
    els.transformBtn.disabled = true;
    els.conflictBox.classList.add("hidden");
    clearError();
    setWorkingStatus(
      "Transforming workbook...",
      "Building Object OSS note combination, Main Object list per type, and Numbers for PPT."
    );

    try {
      const resp = await fetch(`/api/workbooks/${state.sessionId}/transform`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ replace_existing: Boolean(replaceExisting) }),
      });
      const data = await resp.json();
      if (!resp.ok) {
        throw new Error(data.detail || "Transformation failed.");
      }

      setFileBadge("✓ Ready", "ready");
      setCompleteStatus(data);
    } catch (err) {
      els.statusBlock.classList.add("hidden");
    els.statusPill.parentElement.classList.remove("is-done");
      setFileBadge("Failed", "error");
      showError(err.message || "Unexpected error while transforming workbook.");
    } finally {
      state.busy = false;
      els.transformBtn.disabled = !els.replaceCheckbox.checked;
    }
  }

  async function handleFile(file) {
    if (!file || state.busy) return;
    resetAll();

    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      showError("Unsupported file format. Please upload an Excel (.xlsx) workbook.");
      return;
    }

    state.busy = true;
    els.fileRow.classList.remove("hidden");
    els.fileName.textContent = file.name;
    els.fileSize.textContent = formatBytes(file.size);
    setFileBadge("Checking...", "warn");

    const formData = new FormData();
    formData.append("file", file);

    try {
      const resp = await fetch("/api/workbooks/inspect", {
        method: "POST",
        body: formData,
      });
      const data = await resp.json();
      if (!resp.ok) {
        throw new Error(data.detail || "Failed to inspect workbook.");
      }

      state.sessionId = data.session_id;
      state.inspectData = data;
      els.fileName.textContent = data.filename;
      els.fileSize.textContent = formatBytes(data.file_size_bytes);

      const r = data.readiness;
      if (!r.ready) {
        setFileBadge("Action Required", "error");
        showError(r.errors.join(" ") || "Workbook is missing required sheets or columns.");
        state.busy = false;
        return;
      }

      if (r.target_sheet_exists) {
        setFileBadge("Existing Sheets", "warn");
        const existing = (r.existing_target_sheets || []).map((n) => `'${n}'`).join(", ");
        els.conflictText.textContent = existing
          ? `This workbook already contains ${existing}. Confirm below to replace them in the output copy.`
          : "One or more output sheets already exist. Confirm below to replace them in the output copy.";
        els.replaceLabel.textContent = existing
          ? `Replace existing sheet(s): ${existing}`
          : "Replace existing output sheet(s)";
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
      showError(err.message || "Unexpected error while uploading file.");
    }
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
    if (els.fileInput.files?.[0]) handleFile(els.fileInput.files[0]);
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
    const file = e.dataTransfer?.files?.[0];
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
  els.downloadBtn.addEventListener("click", () => {
    if (!state.sessionId) return;
    window.location.href = `/api/workbooks/${state.sessionId}/download`;
  });
})();
