(() => {
  "use strict";

  const dropzone = document.getElementById("dropzone");
  const fileInput = document.getElementById("file-input");
  const statusBanner = document.getElementById("status-banner");
  const resultsArea = document.getElementById("results-area");
  const resultHeading = document.getElementById("result-heading");
  const metaPills = document.getElementById("meta-pills");
  const scoreBeforeEl = document.getElementById("score-before");
  const scoreAfterEl = document.getElementById("score-after");
  const btnDownload = document.getElementById("btn-download");
  const downloadLabel = document.getElementById("download-label");
  const btnNewFile = document.getElementById("btn-new-file");
  const statsGrid = document.getElementById("stats-grid");
  const findingsList = document.getElementById("findings-list");
  const imagesSection = document.getElementById("images-section");
  const imagesList = document.getElementById("images-list");
  const btnSaveImages = document.getElementById("btn-save-images");
  const reprocessBar = document.getElementById("reprocess-bar");
  const btnReprocess = document.getElementById("btn-reprocess");
  const filterBtns = Array.from(document.querySelectorAll(".filter-btn"));

  let originalBytes = null;
  let originalFilename = "";
  let currentOverrides = {};
  let currentReport = null;
  let currentDownloadUrl = null;
  let activeFilter = "all";

  const OPTION_CHECKBOX_IDS = [
    "fix_language",
    "fix_title",
    "fix_fake_headings",
    "fix_heading_hierarchy",
    "fix_images",
    "fix_tables",
    "fix_lists",
    "fix_empty_paragraphs",
    "fix_contrast",
    "fix_hyperlinks",
    "fix_justify",
    "fix_min_font_size",
  ];

  function readOptions() {
    const opts = {
      language: document.getElementById("opt-language").value,
    };
    for (const key of OPTION_CHECKBOX_IDS) {
      const el = document.getElementById(`opt-${key}`);
      if (el) opts[key] = el.checked;
    }
    return opts;
  }

  function showStatus(message, kind = "loading") {
    statusBanner.hidden = false;
    statusBanner.className = `status-banner ${kind}`;
    statusBanner.textContent = message;
  }

  function updateDownloadBlob(fixedBytes, outputFilename) {
    if (currentDownloadUrl) {
      URL.revokeObjectURL(currentDownloadUrl);
      currentDownloadUrl = null;
    }
    const blob = new Blob([fixedBytes], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    currentDownloadUrl = URL.createObjectURL(blob);
    btnDownload.href = currentDownloadUrl;
    btnDownload.setAttribute("download", outputFilename);
    downloadLabel.textContent = `${outputFilename} herunterladen`;
  }

  async function processFile(file) {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".docx")) {
      showStatus(
        "Bitte wählen Sie eine gültige Word-Datei im .docx-Format (altes .doc vorher in Word als .docx speichern).",
        "error"
      );
      return;
    }

    showStatus(`Prüfe und repariere „${file.name}“ direkt im Browser …`, "loading");

    try {
      const arrayBuf = await file.arrayBuffer();
      originalBytes = new Uint8Array(arrayBuf);
      originalFilename = file.name;
      currentOverrides = {};

      const data = await window.WordA11yEngine.processDocx(
        originalBytes,
        originalFilename,
        readOptions(),
        currentOverrides
      );

      currentReport = data;
      reprocessBar.hidden = false;
      updateDownloadBlob(data.fixedBytes, data.output_filename);
      renderReport(data);

      const diff = data.score_after - data.score_before;
      const diffTxt = diff > 0 ? ` (+${diff} Punkte)` : "";
      showStatus(
        `Fertig! „${data.output_filename}“ steht zum Download bereit · Score: ${data.score_before} % → ${data.score_after} %${diffTxt}.`,
        "success"
      );
    } catch (err) {
      showStatus(err.message || "Unbekannter Fehler bei der Verarbeitung.", "error");
    }
  }

  async function reprocessCurrent(newOverrides = null) {
    if (!originalBytes) return;
    if (newOverrides !== null) {
      currentOverrides = newOverrides;
    }
    showStatus("Aktualisiere Dokument mit neuen Einstellungen …", "loading");
    try {
      const data = await window.WordA11yEngine.processDocx(
        originalBytes,
        originalFilename,
        readOptions(),
        currentOverrides
      );
      currentReport = data;
      updateDownloadBlob(data.fixedBytes, data.output_filename);
      renderReport(data);
      showStatus(
        `Aktualisiert! Neuer Barrierefreiheits-Score: ${data.score_after} %. Datei kann direkt heruntergeladen werden.`,
        "success"
      );
    } catch (err) {
      showStatus(err.message || "Fehler beim Aktualisieren.", "error");
    }
  }

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function renderReport(data) {
    resultsArea.hidden = false;
    resultHeading.textContent = data.filename;
    scoreBeforeEl.textContent = `${data.score_before} %`;
    scoreAfterEl.textContent = `${data.score_after} %`;

    metaPills.innerHTML = [
      `Titel: ${data.document_title || "–"}`,
      `Sprache: ${data.applied_language}`,
      `Absätze: ${data.stats.paragraphs}`,
      `Überschriften: ${data.stats.headings}`,
      `Tabellen: ${data.stats.tables}`,
      `Bilder: ${data.stats.images}`,
    ]
      .map((t) => `<span class="meta-pill">${escapeHtml(t)}</span>`)
      .join("");

    statsGrid.innerHTML = `
      <div class="stat-tile">
        <strong>${data.stats.fixed_rules}</strong>
        <span>Automatisch behoben</span>
      </div>
      <div class="stat-tile">
        <strong>${data.stats.manual_rules}</strong>
        <span>Zur Prüfung</span>
      </div>
      <div class="stat-tile">
        <strong>${data.stats.passed_rules}</strong>
        <span>Bereits konform</span>
      </div>
      <div class="stat-tile">
        <strong>${data.stats.total_issues_before} → ${data.stats.total_issues_after}</strong>
        <span>Offene Mängel</span>
      </div>
    `;

    renderImages(data.images || []);
    renderFindings(data.findings || []);

    resultsArea.scrollIntoView({ behavior: "smooth", block: "start" });
  }

  function renderImages(images) {
    if (!images.length) {
      imagesSection.hidden = true;
      return;
    }
    imagesSection.hidden = false;

    imagesList.innerHTML = images
      .map((img, i) => {
        const thumb = img.preview_data_url
          ? `<img src="${img.preview_data_url}" alt="Vorschau ${escapeHtml(img.name)}" />`
          : `<span>Keine Vorschau</span>`;
        const dims = img.width_px && img.height_px ? `${img.width_px}×${img.height_px} px` : "Größe unbekannt";
        const statusBadge = img.needs_review
          ? `<span class="badge badge-manual">Alt-Text fehlt</span>`
          : img.decorative
          ? `<span class="badge badge-fixed">Dekorativ</span>`
          : `<span class="badge badge-passed">OK</span>`;

        return `
          <div class="image-item ${img.needs_review ? "needs-review" : ""}" data-img-key="${escapeHtml(img.key)}">
            <div class="image-thumb">${thumb}</div>
            <div class="image-controls">
              <div class="image-meta">
                <strong>${escapeHtml(img.name)}</strong> · ${escapeHtml(img.location)} · ${dims} · ${statusBadge}
              </div>
              <label for="alt-input-${i}">Alternativtext (für Screenreader):</label>
              <input
                type="text"
                id="alt-input-${i}"
                class="alt-input"
                value="${escapeHtml(img.alt_text)}"
                placeholder="Kurze Beschreibung des Bildinhalts …"
                ${img.decorative ? "disabled" : ""}
              />
              <label class="checkbox-label">
                <input type="checkbox" class="dec-checkbox" ${img.decorative ? "checked" : ""} />
                <span>Als rein dekorativ markieren (Screenreader überspringt diese Grafik)</span>
              </label>
            </div>
          </div>
        `;
      })
      .join("");

    imagesList.querySelectorAll(".image-item").forEach((row) => {
      const cb = row.querySelector(".dec-checkbox");
      const input = row.querySelector(".alt-input");
      cb.addEventListener("change", () => {
        input.disabled = cb.checked;
      });
    });
  }

  function renderFindings(findings) {
    const order = { fixed: 0, manual: 1, passed: 2 };
    const sorted = [...findings].sort((a, b) => (order[a.status] ?? 9) - (order[b.status] ?? 9));
    const filtered = activeFilter === "all" ? sorted : sorted.filter((f) => f.status === activeFilter);

    if (!filtered.length) {
      findingsList.innerHTML = `<p class="section-sub">Keine Einträge in dieser Filter-Ansicht.</p>`;
      return;
    }

    const statusLabel = {
      fixed: "Automatisch behoben",
      manual: "Manuell prüfen",
      passed: "Bestanden",
    };

    findingsList.innerHTML = filtered
      .map((f) => {
        const detailsHtml =
          f.details && f.details.length
            ? `<ul class="finding-details">${f.details.map((d) => `<li>${escapeHtml(d)}</li>`).join("")}</ul>`
            : "";

        return `
          <article class="finding-card status-${escapeHtml(f.status)}">
            <div class="finding-head">
              <div class="finding-title-group">
                <span class="badge badge-${escapeHtml(f.status)}">${statusLabel[f.status] || f.status}</span>
                <h3 class="finding-title">${escapeHtml(f.title)}</h3>
              </div>
              <span class="standard-tag">${escapeHtml(f.standard)}</span>
            </div>
            <p class="finding-summary">${escapeHtml(f.summary)}</p>
            ${detailsHtml}
          </article>
        `;
      })
      .join("");
  }

  // Event Listeners
  dropzone.addEventListener("click", () => fileInput.click());
  dropzone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      fileInput.click();
    }
  });

  fileInput.addEventListener("change", () => {
    if (fileInput.files && fileInput.files[0]) {
      processFile(fileInput.files[0]);
      fileInput.value = "";
    }
  });

  ["dragenter", "dragover"].forEach((evt) => {
    dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzone.classList.add("drag-over");
    });
  });

  ["dragleave", "drop"].forEach((evt) => {
    dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzone.classList.remove("drag-over");
    });
  });

  dropzone.addEventListener("drop", (e) => {
    const file = e.dataTransfer?.files?.[0];
    if (file) processFile(file);
  });

  btnNewFile.addEventListener("click", () => fileInput.click());

  btnReprocess.addEventListener("click", () => reprocessCurrent(null));

  btnSaveImages.addEventListener("click", () => {
    const overrides = {};
    imagesList.querySelectorAll(".image-item").forEach((row) => {
      const key = row.dataset.imgKey;
      const alt = row.querySelector(".alt-input").value.trim();
      const decorative = row.querySelector(".dec-checkbox").checked;
      overrides[key] = { alt_text: alt, decorative };
    });
    reprocessCurrent(overrides);
  });

  filterBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      activeFilter = btn.dataset.filter;
      filterBtns.forEach((b) => b.classList.toggle("active", b === btn));
      if (currentReport) {
        renderFindings(currentReport.findings || []);
      }
    });
  });
})();
