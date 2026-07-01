(function () {
  const dropzone = document.getElementById("dropzone");
  const fileInput = document.getElementById("fileInput");
  const fileListSection = document.getElementById("fileListSection");
  const fileListEl = document.getElementById("fileList");
  const optionsSection = document.getElementById("optionsSection");
  const mergeBtn = document.getElementById("mergeBtn");
  const statusEl = document.getElementById("status");
  const outputNameEl = document.getElementById("outputName");
  const addSourceColumnEl = document.getElementById("addSourceColumn");

  let files = []; // { file, id }
  let nextId = 1;

  function setStatus(message, kind) {
    statusEl.textContent = message;
    statusEl.className = kind || "";
  }

  function addFiles(fileArray) {
    for (const file of fileArray) {
      files.push({ file, id: nextId++ });
    }
    renderFileList();
  }

  function removeFile(id) {
    files = files.filter((entry) => entry.id !== id);
    renderFileList();
  }

  function renderFileList() {
    const hasFiles = files.length > 0;
    fileListSection.classList.toggle("hidden", !hasFiles);
    optionsSection.classList.toggle("hidden", !hasFiles);

    fileListEl.innerHTML = "";
    for (const entry of files) {
      const li = document.createElement("li");
      const sizeKb = (entry.file.size / 1024).toFixed(1);
      li.innerHTML = `<span>${escapeHtml(entry.file.name)} (${sizeKb} KB)</span>`;
      const removeBtn = document.createElement("button");
      removeBtn.className = "remove";
      removeBtn.textContent = "✕";
      removeBtn.title = "Remove";
      removeBtn.addEventListener("click", () => removeFile(entry.id));
      li.appendChild(removeBtn);
      fileListEl.appendChild(li);
    }
    setStatus("", "");
  }

  function escapeHtml(str) {
    const div = document.createElement("div");
    div.textContent = str;
    return div.innerHTML;
  }

  // Drag & drop wiring
  ["dragenter", "dragover"].forEach((evt) => {
    dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzone.classList.add("dragover");
    });
  });
  ["dragleave", "drop"].forEach((evt) => {
    dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzone.classList.remove("dragover");
    });
  });
  dropzone.addEventListener("drop", (e) => {
    const dropped = Array.from(e.dataTransfer.files).filter(isSupportedFile);
    addFiles(dropped);
  });

  fileInput.addEventListener("change", (e) => {
    const chosen = Array.from(e.target.files).filter(isSupportedFile);
    addFiles(chosen);
    fileInput.value = "";
  });

  function isSupportedFile(file) {
    return /\.(xlsx|xls|csv)$/i.test(file.name);
  }

  // Enable/disable "add source column" based on merge mode
  document.querySelectorAll('input[name="mergeMode"]').forEach((radio) => {
    radio.addEventListener("change", updateModeUi);
  });
  function updateModeUi() {
    const mode = document.querySelector('input[name="mergeMode"]:checked').value;
    addSourceColumnEl.disabled = mode !== "stack";
  }
  updateModeUi();

  mergeBtn.addEventListener("click", async () => {
    if (files.length === 0) {
      setStatus("Add at least one file first.", "error");
      return;
    }

    mergeBtn.disabled = true;
    setStatus("Reading files...", "");

    try {
      const mode = document.querySelector('input[name="mergeMode"]:checked').value;
      const workbooks = [];
      for (const entry of files) {
        const wb = await readWorkbook(entry.file);
        workbooks.push({ name: entry.file.name, wb });
      }

      setStatus("Merging...", "");
      const outputWb =
        mode === "stack" ? mergeStacked(workbooks, addSourceColumnEl.checked) : mergeSeparateSheets(workbooks);

      const baseName = (outputNameEl.value || "merged").trim() || "merged";
      XLSX.writeFile(outputWb, `${baseName}.xlsx`);
      setStatus(`Done — downloaded ${baseName}.xlsx`, "success");
    } catch (err) {
      console.error(err);
      setStatus(`Error: ${err.message}`, "error");
    } finally {
      mergeBtn.disabled = false;
    }
  });

  function readWorkbook(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target.result);
          const wb = XLSX.read(data, { type: "array" });
          resolve(wb);
        } catch (err) {
          reject(new Error(`Could not parse "${file.name}": ${err.message}`));
        }
      };
      reader.onerror = () => reject(new Error(`Could not read "${file.name}"`));
      reader.readAsArrayBuffer(file);
    });
  }

  // Combine the first sheet of every workbook into a single sheet, aligning columns by header name.
  function mergeStacked(workbooks, addSourceColumn) {
    const orderedColumns = [];
    const columnSeen = new Set();
    const rows = [];

    for (const { name, wb } of workbooks) {
      const sheetName = wb.SheetNames[0];
      if (!sheetName) continue;
      const ws = wb.Sheets[sheetName];
      const records = XLSX.utils.sheet_to_json(ws, { defval: "" });

      for (const record of records) {
        for (const key of Object.keys(record)) {
          if (!columnSeen.has(key)) {
            columnSeen.add(key);
            orderedColumns.push(key);
          }
        }
        const row = addSourceColumn ? { "Source File": name, ...record } : record;
        rows.push(row);
      }
    }

    const columns = addSourceColumn ? ["Source File", ...orderedColumns] : orderedColumns;
    const outWs = XLSX.utils.json_to_sheet(rows, { header: columns });
    const outWb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(outWb, outWs, "Merged");
    return outWb;
  }

  // Keep every sheet from every file, placed side by side in one workbook.
  function mergeSeparateSheets(workbooks) {
    const outWb = XLSX.utils.book_new();
    const usedNames = new Set();

    for (const { name, wb } of workbooks) {
      const baseLabel = name.replace(/\.(xlsx|xls|csv)$/i, "");
      for (const sheetName of wb.SheetNames) {
        const label = wb.SheetNames.length > 1 ? `${baseLabel}-${sheetName}` : baseLabel;
        const uniqueName = uniqueSheetName(label, usedNames);
        outWb.SheetNames.push(uniqueName);
        outWb.Sheets[uniqueName] = wb.Sheets[sheetName];
      }
    }
    return outWb;
  }

  function uniqueSheetName(label, usedNames) {
    let sanitized = label.replace(/[\\/?*[\]:]/g, "_").slice(0, 31) || "Sheet";
    let candidate = sanitized;
    let suffix = 1;
    while (usedNames.has(candidate)) {
      const suffixStr = `_${suffix++}`;
      candidate = sanitized.slice(0, 31 - suffixStr.length) + suffixStr;
    }
    usedNames.add(candidate);
    return candidate;
  }
})();
