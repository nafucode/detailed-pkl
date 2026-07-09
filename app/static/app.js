// Client-side controller for the packing-list PDF tool.
(() => {
  const MAX_BYTES = 20 * 1024 * 1024;
  const state = {
    file: null,
    sheetName: null,
    parsed: null,
    pdfBlobUrl: null,
    pdfName: null,
  };

  const $ = (id) => document.getElementById(id);
  const dropzone = $("dropzone");
  const fileInput = $("fileInput");
  const filePreview = $("filePreview");
  const uploadError = $("uploadError");
  const genStatus = $("genStatus");

  function bytesToHuman(n) {
    if (n < 1024) return `${n} B`;
    if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
    return `${(n / (1024 * 1024)).toFixed(2)} MB`;
  }

  function showError(msg) {
    uploadError.hidden = !msg;
    uploadError.textContent = msg || "";
  }

  function resetPreview() {
    $("sheetsCard").hidden = true;
    $("previewCard").hidden = true;
    $("optionsCard").hidden = true;
    $("actionsCard").hidden = true;
    $("previewPdfCard").hidden = true;
    state.parsed = null;
    state.sheetName = null;
    if (state.pdfBlobUrl) {
      URL.revokeObjectURL(state.pdfBlobUrl);
      state.pdfBlobUrl = null;
    }
  }

  function acceptFile(file) {
    showError("");
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      showError("Unsupported file format. Only .xlsx workbooks are accepted.");
      return;
    }
    if (file.size > MAX_BYTES) {
      showError("File exceeds 20 MB.");
      return;
    }
    state.file = file;
    $("fileName").textContent = file.name;
    $("fileSize").textContent = bytesToHuman(file.size);
    $("fileStatus").textContent = "Uploading…";
    filePreview.hidden = false;
    document.querySelector(".dropzone__prompt").hidden = true;
    resetPreview();
    parseFile();
  }

  async function parseFile(sheetName) {
    if (!state.file) return;
    $("fileStatus").textContent = "Parsing…";
    showError("");
    const fd = new FormData();
    fd.append("file", state.file);
    if (sheetName) fd.append("sheet_name", sheetName);
    let resp;
    try {
      resp = await fetch("/api/parse", { method: "POST", body: fd });
    } catch (err) {
      $("fileStatus").textContent = "Failed";
      showError("Network error while uploading the file.");
      return;
    }
    let data;
    try {
      data = await resp.json();
    } catch {
      $("fileStatus").textContent = "Failed";
      showError("Server returned an unexpected response.");
      return;
    }
    if (!resp.ok || data.success === false) {
      $("fileStatus").textContent = "Failed";
      if (Array.isArray(data.sheets) && data.candidates && data.candidates.length > 1) {
        populateSheetSelect(data.candidates.length ? data.candidates : data.sheets);
        $("sheetsCard").hidden = false;
      }
      showError(data.error || data.detail || "Unable to parse the workbook.");
      return;
    }
    $("fileStatus").textContent = "Parsed";
    state.parsed = data;
    state.sheetName = data.document.sheet_name || null;
    renderPreview(data);
    if (Array.isArray(data.candidates) && data.candidates.length > 1) {
      populateSheetSelect(data.candidates, data.document.sheet_name);
      $("sheetsCard").hidden = false;
    } else {
      $("sheetsCard").hidden = true;
    }
    $("previewCard").hidden = false;
    $("optionsCard").hidden = false;
    $("actionsCard").hidden = false;
  }

  function populateSheetSelect(sheets, current) {
    const sel = $("sheetSelect");
    sel.innerHTML = "";
    for (const s of sheets) {
      const opt = document.createElement("option");
      opt.value = s;
      opt.textContent = s;
      if (s === current) opt.selected = true;
      sel.appendChild(opt);
    }
  }

  function renderPreview(data) {
    const doc = data.document;
    $("pvContract").textContent = doc.contract_no || "—";
    $("pvProject").textContent = doc.project_no || "—";
    $("pvManuf").textContent = doc.manufacturing_no || "—";
    $("pvModel").textContent = doc.elevator_model || "—";
    $("pvPackages").textContent = doc.package_count;
    $("pvItems").textContent = doc.item_count;
    $("pvSheet").textContent = doc.sheet_name || "—";
    const body = $("packageTableBody");
    body.innerHTML = "";
    for (const pkg of data.packages) {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td>${escapeHtml(pkg.package_no)}</td>
        <td>${escapeHtml(pkg.description)}</td>
        <td>${escapeHtml(pkg.status)}</td>
        <td>${pkg.item_count}</td>`;
      body.appendChild(tr);
    }
  }

  function escapeHtml(s) {
    return String(s || "").replace(/[&<>"']/g, (c) => (
      { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]
    ));
  }

  async function generate() {
    if (!state.file) {
      showError("Please upload an Excel file first.");
      return;
    }
    genStatus.hidden = false;
    genStatus.textContent = "Generating PDF, please wait…";
    $("generateBtn").disabled = true;
    $("downloadBtn").disabled = true;

    const fd = new FormData();
    fd.append("file", state.file);
    if (state.sheetName) fd.append("sheet_name", state.sheetName);
    fd.append("document_title", $("docTitle").value.trim() || "PACKING LIST");
    fd.append("company_name", $("companyName").value.trim());
    fd.append("primary_color", $("primaryColor").value);
    fd.append("include_cover", $("includeCover").checked ? "true" : "false");
    fd.append("include_footer", $("includeFooter").checked ? "true" : "false");
    fd.append("show_page_numbers", $("showPageNumbers").checked ? "true" : "false");
    fd.append("include_signature", $("includeSignature").checked ? "true" : "false");
    fd.append("include_remarks", $("includeRemarks").checked ? "true" : "false");
    fd.append("contract_label", $("contractLabel").value.trim() || "Customer Contract Number");
    fd.append("contract_no_override", $("contractNoOverride").value.trim());
    const logo = $("logoInput").files[0];
    if (logo) fd.append("logo", logo);

    let resp;
    try {
      resp = await fetch("/api/generate-pdf", { method: "POST", body: fd });
    } catch (err) {
      genStatus.textContent = "Network error while generating PDF.";
      $("generateBtn").disabled = false;
      return;
    }
    if (!resp.ok) {
      let msg = "PDF generation failed.";
      try {
        const data = await resp.json();
        msg = data.detail || data.error || msg;
      } catch { /* ignore */ }
      genStatus.textContent = msg;
      $("generateBtn").disabled = false;
      return;
    }
    const blob = await resp.blob();
    const url = URL.createObjectURL(blob);
    if (state.pdfBlobUrl) URL.revokeObjectURL(state.pdfBlobUrl);
    state.pdfBlobUrl = url;
    const disposition = resp.headers.get("Content-Disposition") || "";
    // 优先解析 RFC 5987 的 filename*=UTF-8''...，回退到 filename="..."。
    let filename = "packing-list.pdf";
    const starMatch = disposition.match(/filename\*=(?:UTF-8|utf-8)''([^;]+)/);
    if (starMatch) {
      try { filename = decodeURIComponent(starMatch[1]); } catch { /* ignore */ }
    } else {
      const match = disposition.match(/filename="?([^";]+)"?/);
      if (match) filename = match[1];
    }
    state.pdfName = filename;
    $("pdfPreview").src = url;
    $("previewPdfCard").hidden = false;
    $("previewPdfCard").scrollIntoView({ behavior: "smooth" });
    $("downloadBtn").disabled = false;
    $("generateBtn").disabled = false;
    genStatus.textContent = "PDF ready. Use the download button to save it.";
  }

  function downloadPdf() {
    if (!state.pdfBlobUrl) return;
    const a = document.createElement("a");
    a.href = state.pdfBlobUrl;
    a.download = state.pdfName || "packing-list.pdf";
    document.body.appendChild(a);
    a.click();
    a.remove();
  }

  function reset() {
    state.file = null;
    fileInput.value = "";
    filePreview.hidden = true;
    document.querySelector(".dropzone__prompt").hidden = false;
    resetPreview();
    showError("");
    genStatus.hidden = true;
  }

  // Event wiring
  dropzone.addEventListener("click", (e) => {
    if (e.target.tagName === "BUTTON") return;
    fileInput.click();
  });
  dropzone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") { e.preventDefault(); fileInput.click(); }
  });
  fileInput.addEventListener("change", () => acceptFile(fileInput.files[0]));
  ["dragenter", "dragover"].forEach((ev) =>
    dropzone.addEventListener(ev, (e) => { e.preventDefault(); dropzone.classList.add("dropzone--active"); })
  );
  ["dragleave", "drop"].forEach((ev) =>
    dropzone.addEventListener(ev, (e) => { e.preventDefault(); dropzone.classList.remove("dropzone--active"); })
  );
  dropzone.addEventListener("drop", (e) => {
    const f = e.dataTransfer?.files?.[0];
    acceptFile(f);
  });
  $("fileClear").addEventListener("click", (e) => { e.stopPropagation(); reset(); });
  $("reparseBtn").addEventListener("click", () => {
    state.sheetName = $("sheetSelect").value;
    parseFile(state.sheetName);
  });
  $("sheetSelect").addEventListener("change", () => {
    state.sheetName = $("sheetSelect").value;
  });
  $("generateBtn").addEventListener("click", generate);
  $("downloadBtn").addEventListener("click", downloadPdf);
  $("resetBtn").addEventListener("click", reset);
})();
