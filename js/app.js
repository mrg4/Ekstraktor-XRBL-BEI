/*
 * IDX Financial Statement XBRL Extractor application controller.
 * Micro-interaction patterns adapted from Effect Atlas License 1.0 (PROJECT Y/O).
 */
(function () {
  'use strict';

  const C = window.IDXExtractor && window.IDXExtractor.Config;
  const P = window.IDXExtractor && window.IDXExtractor.Parser;
  const E = window.IDXExtractor && window.IDXExtractor.Export;

  const state = {
    files: [],
    selectedMetrics: new Set(),
    results: [],
    activeTab: 'results',
    isProcessing: false
  };

  const els = {};

  function cacheElements() {
    els.form = document.getElementById('extractionForm');
    els.dropzone = document.getElementById('dropzone');
    els.fileInput = document.getElementById('fileInput');
    els.fileList = document.getElementById('fileList');
    els.fileCount = document.getElementById('fileCount');
    els.clearFilesBtn = document.getElementById('clearFilesBtn');
    els.submitBtn = document.getElementById('submitBtn');
    els.btnLabel = document.getElementById('btnLabel');
    els.btnSpinner = document.getElementById('btnSpinner');
    els.progressWrap = document.getElementById('progressWrap');
    els.progressLabel = document.getElementById('progressLabel');
    els.progressText = document.getElementById('progressText');
    els.batchProgress = document.getElementById('batchProgress');
    els.statusArea = document.getElementById('statusArea');
    els.cdnWarningBanner = document.getElementById('cdnWarningBanner');
    els.unsupportedWarningBanner = document.getElementById('unsupportedWarningBanner');
    els.unsupportedWarningText = document.getElementById('unsupportedWarningText');
    els.metricsAccordion = document.getElementById('metricsAccordionContainer');
    els.metricSearch = document.getElementById('metricSearch');
    els.clearSearchBtn = document.getElementById('clearSearchBtn');
    els.selectAllBtn = document.getElementById('selectAllBtn');
    els.deselectAllBtn = document.getElementById('deselectAllBtn');
    els.selectedCount = document.getElementById('selectedCount');
    els.totalMetricsCount = document.getElementById('totalMetricsCount');
    els.resultsMeta = document.getElementById('resultsMeta');
    els.downloadBtn = document.getElementById('downloadBtn');
    els.tabIndicator = document.getElementById('tabIndicator');
    els.naTabCount = document.getElementById('naTabCount');
    els.tabs = Array.from(document.querySelectorAll('[role="tab"]'));
    els.panels = {
      results: document.getElementById('tabPanelResults'),
      na: document.getElementById('tabPanelNa'),
      notes: document.getElementById('tabPanelNotes'),
      validation: document.getElementById('tabPanelValidation')
    };
  }

  function formatBytes(bytes) {
    if (bytes >= 1024 * 1024) {
      return `${(bytes / (1024 * 1024)).toFixed(2).replace('.', ',')} MB`;
    }
    return `${Math.max(1, Math.round(bytes / 1024))} KB`;
  }

  function showStatus(type, message) {
    const div = document.createElement('div');
    div.className = `banner banner-${type}`;
    const label = document.createElement('span');
    label.className = 'banner-label';
    label.textContent = type === 'error' ? 'Gagal' : type === 'warn' ? 'Peringatan' : 'Selesai';
    const text = document.createElement('span');
    text.textContent = message;
    div.append(label, text);
    els.statusArea.append(div);
  }

  function clearStatus() {
    els.statusArea.textContent = '';
  }

  function checkXlsxLibrary() {
    const loaded = Boolean(window.XLSX && window.XLSX.read && window.XLSX.writeFile);
    els.cdnWarningBanner.hidden = loaded;
    return loaded;
  }

  function bindSplitFillButton(btn) {
    if (!btn) return;
    const isInteractive = () => !btn.disabled && !btn.classList.contains('is-gated');
    btn.addEventListener('pointerenter', (e) => {
      if (e.pointerType !== 'touch' && isInteractive()) btn.dataset.eaActive = 'true';
    });
    btn.addEventListener('pointerleave', () => {
      btn.dataset.eaActive = String(btn.matches(':focus-visible') && isInteractive());
    });
    btn.addEventListener('focus', () => {
      if (isInteractive()) btn.dataset.eaActive = 'true';
    });
    btn.addEventListener('blur', () => {
      btn.dataset.eaActive = 'false';
    });
  }

  function invalidateResultsOnQueueChange() {
    els.progressWrap.hidden = true;
    if (state.results.length > 0) {
      state.results = [];
      renderAllPreviews(null);
    }
  }

  function updateSubmitState() {
    const canRun = !state.isProcessing && state.files.length > 0 && state.selectedMetrics.size > 0;
    els.submitBtn.disabled = !canRun;
    els.clearFilesBtn.hidden = state.files.length === 0 || state.isProcessing;
    els.fileCount.textContent = String(state.files.length);
  }

  function renderFileList() {
    els.fileList.textContent = '';
    const frag = document.createDocumentFragment();
    state.files.forEach((file, idx) => {
      const li = document.createElement('li');
      li.className = 'file-item';

      const meta = document.createElement('div');
      meta.className = 'file-item-meta';

      const name = document.createElement('span');
      name.className = 'file-item-name';
      name.textContent = file.name;
      name.title = file.name;

      const size = document.createElement('span');
      size.className = 'file-item-size';
      size.textContent = formatBytes(file.size);

      meta.append(name, size);

      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'file-remove-btn';
      removeBtn.textContent = 'Hapus';
      removeBtn.setAttribute('aria-label', `Hapus ${file.name}`);
      removeBtn.disabled = state.isProcessing;
      removeBtn.addEventListener('click', () => {
        state.files.splice(idx, 1);
        invalidateResultsOnQueueChange();
        renderFileList();
        updateSubmitState();
      });

      li.append(meta, removeBtn);
      frag.append(li);
    });
    els.fileList.append(frag);
    updateSubmitState();
  }

  function addFiles(fileListLike) {
    clearStatus();
    const incoming = Array.from(fileListLike || []);
    if (!incoming.length) return;

    const rejected = [];
    const duplicates = [];
    let addedCount = 0;

    incoming.forEach((file) => {
      const lower = file.name.toLowerCase();
      if (!lower.endsWith('.xlsx') && !lower.endsWith('.xls')) {
        rejected.push(`${file.name} (bukan format .xlsx/.xls)`);
        return;
      }
      if (file.size > C.MAX_FILE_SIZE_BYTES) {
        rejected.push(`${file.name} (melebihi batas 50 MB)`);
        return;
      }
      const isDup = state.files.some(
        (existing) => existing.name === file.name && existing.size === file.size
      );
      if (isDup) {
        duplicates.push(file.name);
        return;
      }
      state.files.push(file);
      addedCount++;
    });

    if (addedCount > 0) {
      invalidateResultsOnQueueChange();
    }

    if (rejected.length > 0) {
      showStatus('error', `Berkas ditolak: ${rejected.join(', ')}.`);
    }
    if (duplicates.length > 0) {
      showStatus('warn', `Berkas duplikat dilewati: ${duplicates.join(', ')}.`);
    }
    renderFileList();
  }

  function renderMetricsAccordion() {
    els.metricsAccordion.textContent = '';
    els.totalMetricsCount.textContent = String(C.ALL_METRIC_KEYS.length);

    C.METRICS_CONFIG.forEach((cat, idx) => {
      const group = document.createElement('div');
      group.className = 'accordion-group';
      group.dataset.open = idx === 0 ? 'true' : 'false';
      group.dataset.catCode = cat.code;

      const header = document.createElement('div');
      header.className = 'accordion-header';

      const trigger = document.createElement('button');
      trigger.type = 'button';
      trigger.className = 'accordion-trigger';
      trigger.setAttribute('aria-expanded', idx === 0 ? 'true' : 'false');
      const panelId = `metrics-panel-${cat.code}`;
      trigger.setAttribute('aria-controls', panelId);

      const arrow = document.createElement('span');
      arrow.className = 'ea-arrow-slot';
      arrow.setAttribute('aria-hidden', 'true');
      arrow.innerHTML =
        '<svg viewBox="0 0 16 16" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 3l5 5-5 5"></path></svg>';

      const title = document.createElement('span');
      title.textContent = cat.category;

      const countSpan = document.createElement('span');
      countSpan.className = 'cat-count';
      countSpan.dataset.catCount = cat.code;

      trigger.append(arrow, title, countSpan);

      const catToggle = document.createElement('button');
      catToggle.type = 'button';
      catToggle.className = 'cat-toggle-btn';
      catToggle.dataset.catToggle = cat.code;

      header.append(trigger, catToggle);

      const panel = document.createElement('div');
      panel.className = 'accordion-panel';
      panel.id = panelId;
      panel.hidden = idx !== 0;

      cat.items.forEach((item) => {
        const label = document.createElement('label');
        label.className = 'metric-option';
        label.dataset.searchText = item.key.toLowerCase();

        const cb = document.createElement('input');
        cb.type = 'checkbox';
        cb.id = `metric_${item.id}`;
        cb.value = item.key;
        cb.checked = state.selectedMetrics.has(item.key);
        cb.dataset.catCode = cat.code;

        cb.addEventListener('change', () => {
          if (cb.checked) state.selectedMetrics.add(item.key);
          else state.selectedMetrics.delete(item.key);
          updateMetricCounts();
          updateSubmitState();
          if (state.results.length > 0) renderAllPreviews(null);
        });

        const text = document.createElement('span');
        text.className = 'metric-label-text';
        text.textContent = item.key;

        label.append(cb, text);
        panel.append(label);
      });

      trigger.addEventListener('click', () => {
        const isOpen = group.dataset.open === 'true';
        group.dataset.open = String(!isOpen);
        trigger.setAttribute('aria-expanded', String(!isOpen));
        panel.hidden = isOpen;
      });

      catToggle.addEventListener('click', () => {
        const allSelected = cat.items.every((item) => state.selectedMetrics.has(item.key));
        cat.items.forEach((item) => {
          const cb = document.getElementById(`metric_${item.id}`);
          if (allSelected) {
            state.selectedMetrics.delete(item.key);
            if (cb) cb.checked = false;
          } else {
            state.selectedMetrics.add(item.key);
            if (cb) cb.checked = true;
          }
        });
        updateMetricCounts();
        updateSubmitState();
        if (state.results.length > 0) renderAllPreviews(null);
      });

      group.append(header, panel);
      els.metricsAccordion.append(group);
    });

    updateMetricCounts();
  }

  function updateMetricCounts() {
    els.selectedCount.textContent = String(state.selectedMetrics.size);
    C.METRICS_CONFIG.forEach((cat) => {
      const checkedCount = cat.items.filter((item) => state.selectedMetrics.has(item.key)).length;
      const countEl = els.metricsAccordion.querySelector(`[data-cat-count="${cat.code}"]`);
      if (countEl) countEl.textContent = `${checkedCount}/${cat.items.length}`;
      const toggleEl = els.metricsAccordion.querySelector(`[data-cat-toggle="${cat.code}"]`);
      if (toggleEl) {
        toggleEl.textContent = checkedCount === cat.items.length ? 'Lepas' : 'Semua';
      }
    });
  }

  function applyMetricSearch() {
    const query = els.metricSearch.value.trim().toLowerCase();
    els.clearSearchBtn.hidden = query.length === 0;

    C.METRICS_CONFIG.forEach((cat) => {
      const group = els.metricsAccordion.querySelector(`.accordion-group[data-cat-code="${cat.code}"]`);
      if (!group) return;
      const panel = group.querySelector('.accordion-panel');
      const trigger = group.querySelector('.accordion-trigger');
      const labels = Array.from(panel.querySelectorAll('.metric-option'));
      let visibleInCat = 0;

      labels.forEach((label) => {
        const match = !query || label.dataset.searchText.includes(query);
        label.style.display = match ? 'flex' : 'none';
        if (match) visibleInCat++;
      });

      if (query) {
        group.style.display = visibleInCat > 0 ? '' : 'none';
        if (visibleInCat > 0) {
          group.dataset.open = 'true';
          trigger.setAttribute('aria-expanded', 'true');
          panel.hidden = false;
        }
      } else {
        group.style.display = '';
      }
    });
  }

  function setAllMetrics(selected) {
    C.METRICS_CONFIG.forEach((cat) => {
      cat.items.forEach((item) => {
        const cb = document.getElementById(`metric_${item.id}`);
        if (selected) state.selectedMetrics.add(item.key);
        else state.selectedMetrics.delete(item.key);
        if (cb) cb.checked = selected;
      });
    });
    updateMetricCounts();
    updateSubmitState();
    if (state.results.length > 0) renderAllPreviews(null);
  }

  function getOrderedSelectedMetrics() {
    return C.ALL_METRIC_KEYS.filter((key) => state.selectedMetrics.has(key));
  }

  function moveTabIndicator() {
    const activeBtn = els.tabs.find((btn) => btn.dataset.tab === state.activeTab);
    if (!activeBtn || !els.tabIndicator) return;
    els.tabIndicator.style.width = `${activeBtn.offsetWidth}px`;
    els.tabIndicator.style.transform = `translateX(${activeBtn.offsetLeft}px)`;
  }

  function switchTab(tabKey, focusTab) {
    state.activeTab = tabKey;
    els.tabs.forEach((btn) => {
      const active = btn.dataset.tab === tabKey;
      btn.setAttribute('aria-selected', String(active));
      btn.tabIndex = active ? 0 : -1;
      if (active && focusTab) btn.focus();
    });
    Object.entries(els.panels).forEach(([key, panel]) => {
      panel.hidden = key !== tabKey;
    });
    moveTabIndicator();
  }

  function renderAllPreviews(highlightNa) {
    const orderedMetrics = getOrderedSelectedMetrics();
    const naRows = E.buildNaRows(state.results, orderedMetrics);

    if (naRows.length > 0) {
      els.naTabCount.textContent = String(naRows.length);
      els.naTabCount.hidden = false;
    } else {
      els.naTabCount.hidden = true;
    }

    const unsupported = state.results.filter((r) => !r.isSupportedSector);
    if (unsupported.length > 0) {
      const summary = unsupported
        .map((r) => `${r.ticker} (sektor ${r.detectedPrefix})`)
        .join(', ');
      els.unsupportedWarningText.textContent = `Sektor belum didukung penuh pada ${summary}. Data diekstrak memakai routing Umum (1).`;
      els.unsupportedWarningBanner.hidden = false;
    } else {
      els.unsupportedWarningBanner.hidden = true;
    }

    E.renderResultsTable(els.panels.results, state.results, orderedMetrics, {
      onNavigateNa(resultIdx, _ticker, metric) {
        renderAllPreviews({ resultIdx, metric });
        switchTab('na', false);
        const metricIdx = orderedMetrics.indexOf(metric);
        const targetRow = document.getElementById(`na-row-${resultIdx}-${metricIdx}`);
        if (targetRow) {
          targetRow.scrollIntoView({ behavior: 'smooth', block: 'center' });
        }
      }
    });
    E.renderNaTable(els.panels.na, state.results, orderedMetrics, highlightNa || null);
    E.renderNotesTable(els.panels.notes, state.results);
    E.renderValidationTable(els.panels.validation, state.results);

    els.downloadBtn.disabled = state.results.length === 0 || orderedMetrics.length === 0;
    if (state.results.length > 0) {
      const okCount = state.results.filter((r) => r.validation.status === 'OK').length;
      const warnCount = state.results.filter((r) => r.validation.status === 'WASPADA').length;
      const failCount = state.results.filter((r) => r.validation.status === 'GAGAL').length;
      const parts = [`${state.results.length} emiten diproses`, `${okCount} OK`];
      if (warnCount > 0) parts.push(`${warnCount} Waspada`);
      if (failCount > 0) parts.push(`${failCount} Gagal`);
      els.resultsMeta.textContent = parts.join(' | ');
    } else {
      els.resultsMeta.textContent = 'Belum ada berkas yang diekstrak';
    }
  }

  function yieldToEventLoop() {
    return new Promise((resolve) => setTimeout(resolve, 0));
  }

  function yieldForInitialPaint() {
    if (typeof requestAnimationFrame === 'function' && !document.hidden) {
      return new Promise((resolve) => requestAnimationFrame(() => setTimeout(resolve, 0)));
    }
    return yieldToEventLoop();
  }

  async function processBatch() {
    if (state.isProcessing) return;
    clearStatus();
    if (!checkXlsxLibrary()) {
      showStatus('error', 'SheetJS belum dimuat dari CDN. Muat ulang halaman saat terhubung ke internet.');
      return;
    }
    if (state.files.length === 0) {
      showStatus('warn', 'Tambahkan minimal satu berkas Excel (.xlsx atau .xls).');
      return;
    }
    if (state.selectedMetrics.size === 0) {
      showStatus('warn', 'Pilih minimal satu metrik sebelum menjalankan ekstraksi.');
      return;
    }

    const totalFiles = state.files.length;
    state.isProcessing = true;
    state.results = [];
    els.btnSpinner.hidden = false;
    els.btnLabel.textContent = 'Memproses...';
    els.progressWrap.hidden = false;
    els.batchProgress.value = 0;
    els.batchProgress.max = totalFiles;
    els.progressText.textContent = `0 / ${totalFiles}`;
    updateSubmitState();
    renderFileList();

    // Allow the browser to paint the loading state before synchronous SheetJS work begins.
    await yieldForInitialPaint();

    const errors = [];

    // Strictly sequential one-by-one extraction with aggressive memory release per file.
    for (let i = 0; i < totalFiles; i++) {
      const file = state.files[i];
      const fileName = file && file.name ? file.name : `Berkas #${i + 1}`;
      els.progressLabel.textContent = `Membaca ${fileName}`;

      let buffer = null;
      let bytes = null;
      let wb = null;

      try {
        buffer = await file.arrayBuffer();
        bytes = new Uint8Array(buffer);
        buffer = null;

        wb = window.XLSX.read(bytes, P.XLSX_READ_OPTIONS);
        bytes = null;

        if (!wb || !Array.isArray(wb.SheetNames) || wb.SheetNames.length === 0) {
          throw new Error('Berkas Excel kosong atau tidak memiliki lembar kerja yang valid.');
        }

        const extracted = P.extractWorkbook(wb, fileName, window.XLSX);
        state.results.push(extracted);
      } catch (err) {
        const errMsg = err && err.message ? err.message : 'Gagal membaca berkas.';
        errors.push(`${fileName}: ${errMsg}`);
        if (typeof console !== 'undefined' && console.warn) {
          console.warn(`[BATCH SKIP] ${fileName}:`, err);
        }
      } finally {
        if (wb) {
          if (typeof P.releaseWorkbookMemory === 'function') {
            P.releaseWorkbookMemory(wb);
          }
          wb = null;
        }
        bytes = null;
        buffer = null;
      }

      els.batchProgress.value = i + 1;
      els.progressText.textContent = `${i + 1} / ${totalFiles}`;

      // Yield back to event loop after each file so UI updates paint and GC reclaims heap.
      await yieldToEventLoop();
    }

    state.isProcessing = false;
    els.btnSpinner.hidden = true;
    els.btnLabel.textContent = 'Ekstrak Laporan';
    els.progressLabel.textContent = 'Selesai';
    updateSubmitState();
    renderFileList();
    renderAllPreviews(null);

    if (state.results.length > 0) {
      showStatus(
        'ok',
        `${state.results.length} dari ${totalFiles} berkas berhasil diekstrak.`
      );
      switchTab('results', false);
    }
    if (errors.length > 0) {
      const previewErrors =
        errors.length > 6
          ? `${errors.slice(0, 6).join(' | ')} (+${errors.length - 6} berkas lainnya)`
          : errors.join(' | ');
      showStatus('error', `Berkas gagal diproses: ${previewErrors}`);
    }
  }

  function bindEvents() {
    els.dropzone.addEventListener('click', () => els.fileInput.click());
    els.dropzone.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        els.fileInput.click();
      }
    });

    ['dragenter', 'dragover'].forEach((evtName) => {
      els.dropzone.addEventListener(evtName, (e) => {
        e.preventDefault();
        e.stopPropagation();
        els.dropzone.classList.add('is-dragover');
      });
    });

    ['dragleave', 'drop'].forEach((evtName) => {
      els.dropzone.addEventListener(evtName, (e) => {
        e.preventDefault();
        e.stopPropagation();
        els.dropzone.classList.remove('is-dragover');
      });
    });

    els.dropzone.addEventListener('drop', (e) => {
      if (e.dataTransfer && e.dataTransfer.files) {
        addFiles(e.dataTransfer.files);
      }
    });

    els.fileInput.addEventListener('change', () => {
      addFiles(els.fileInput.files);
      els.fileInput.value = '';
    });

    els.clearFilesBtn.addEventListener('click', () => {
      state.files = [];
      clearStatus();
      invalidateResultsOnQueueChange();
      renderFileList();
    });

    els.form.addEventListener('submit', (e) => {
      e.preventDefault();
      processBatch();
    });

    els.metricSearch.addEventListener('input', applyMetricSearch);
    els.clearSearchBtn.addEventListener('click', () => {
      els.metricSearch.value = '';
      applyMetricSearch();
      els.metricSearch.focus();
    });

    els.selectAllBtn.addEventListener('click', () => setAllMetrics(true));
    els.deselectAllBtn.addEventListener('click', () => setAllMetrics(false));

    els.downloadBtn.addEventListener('click', () => {
      clearStatus();
      try {
        const qa = E.downloadExcel(state.results, getOrderedSelectedMetrics(), window.XLSX);
        if (qa.ok) {
          showStatus('ok', `Berkas ${C.OUTPUT_FILENAME} berhasil dibuat dan diunduh (${qa.naCount} penjelasan N/A tertaut).`);
        } else {
          showStatus('warn', `Berkas diunduh dengan catatan pemeriksaan: ${qa.errors.join(' | ')}`);
        }
      } catch (err) {
        showStatus('error', err && err.message ? err.message : 'Gagal membuat berkas Excel.');
      }
    });

    els.tabs.forEach((btn, idx) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab, false));
      btn.addEventListener('keydown', (e) => {
        let nextIdx = -1;
        if (e.key === 'ArrowRight') nextIdx = (idx + 1) % els.tabs.length;
        else if (e.key === 'ArrowLeft') nextIdx = (idx - 1 + els.tabs.length) % els.tabs.length;
        else if (e.key === 'Home') nextIdx = 0;
        else if (e.key === 'End') nextIdx = els.tabs.length - 1;
        if (nextIdx >= 0) {
          e.preventDefault();
          switchTab(els.tabs[nextIdx].dataset.tab, true);
        }
      });
    });

    window.addEventListener('resize', moveTabIndicator);
    bindSplitFillButton(els.submitBtn);
    bindSplitFillButton(els.downloadBtn);
  }

  function init() {
    if (!C || !P || !E) return;
    cacheElements();
    renderMetricsAccordion();
    renderAllPreviews(null);
    bindEvents();
    checkXlsxLibrary();
    requestAnimationFrame(moveTabIndicator);
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
