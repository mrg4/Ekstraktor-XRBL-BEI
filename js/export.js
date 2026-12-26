(function (global) {
  'use strict';

  const C =
    typeof module === 'object' && module.exports && typeof require === 'function'
      ? require('./config.js')
      : global.IDXExtractor.Config;

  const INT_FORMATTER = new Intl.NumberFormat('id-ID', {
    maximumFractionDigits: 0
  });

  const DEC_FORMATTER = new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 6
  });

  const PCT_FORMATTER = new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1
  });

  function escapeHtml(value) {
    return String(value ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function formatMetricValue(val, metricKey) {
    if (val === null || val === undefined || val === 'N/A') return 'N/A';
    if (typeof val !== 'number' || !Number.isFinite(val)) return String(val);
    if (metricKey === C.EPS_KEY || !Number.isInteger(val)) {
      return DEC_FORMATTER.format(val);
    }
    return INT_FORMATTER.format(val);
  }

  function computeYoYPercent(currentVal, priorVal) {
    if (
      typeof currentVal !== 'number' ||
      typeof priorVal !== 'number' ||
      !Number.isFinite(currentVal) ||
      !Number.isFinite(priorVal) ||
      priorVal === 0
    ) {
      return null;
    }
    return ((currentVal - priorVal) / Math.abs(priorVal)) * 100;
  }

  function buildNaRows(results, selectedMetrics) {
    const rows = [];
    let counter = 1;
    for (let r = 0; r < results.length; r++) {
      const item = results[r];
      for (let m = 0; m < selectedMetrics.length; m++) {
        const key = selectedMetrics[m];
        if (item.metrics[key] === 'N/A') {
          const info = item.naExplanations[key] || {
            jenisAlasan: 'Tidak ditemukan di laporan',
            penjelasan: `Pos ${key} tidak ditemukan pada laporan keuangan.`
          };
          rows.push({
            no: counter++,
            ticker: item.ticker,
            metric: key,
            jenisAlasan: info.jenisAlasan,
            penjelasan: info.penjelasan,
            resultIdx: r,
            metricIdx: m
          });
        }
      }
    }
    return rows;
  }

  function renderResultsTable(container, results, selectedMetrics, options) {
    const onNavigateNa = options && options.onNavigateNa;
    const yoyEnabled =
      selectedMetrics.includes(C.REVENUE_KEY) &&
      selectedMetrics.includes(C.REVENUE_PY_KEY);

    if (!results.length || !selectedMetrics.length) {
      container.innerHTML =
        '<div class="empty-state"><p>Belum ada hasil ekstraksi. Unggah berkas Excel laporan keuangan BEI lalu pilih metrik untuk mulai memproses.</p></div>';
      return;
    }

    const headCells = [
      '<th scope="col" class="sticky-col col-company">Nama Perusahaan</th>',
      '<th scope="col" class="col-ticker">Kode Perusahaan</th>',
      '<th scope="col" class="col-currency">Mata uang</th>'
    ];
    for (let m = 0; m < selectedMetrics.length; m++) {
      const key = selectedMetrics[m];
      headCells.push(`<th scope="col" class="col-num">${escapeHtml(key)}</th>`);
      if (yoyEnabled && key === C.REVENUE_PY_KEY) {
        headCells.push('<th scope="col" class="col-num col-yoy">YoY Pendapatan</th>');
      }
    }

    const bodyRows = [];
    for (let r = 0; r < results.length; r++) {
      const item = results[r];
      const cells = [
        `<td class="sticky-col col-company">${escapeHtml(item.companyName)}</td>`,
        `<td class="col-ticker"><span class="ticker-code">${escapeHtml(item.ticker)}</span></td>`,
        `<td class="col-currency">${escapeHtml(item.mataUang)}</td>`
      ];

      for (let m = 0; m < selectedMetrics.length; m++) {
        const key = selectedMetrics[m];
        const val = item.metrics[key];
        if (val === 'N/A' || val === null || val === undefined) {
          const reason = item.naExplanations[key]
            ? item.naExplanations[key].jenisAlasan
            : 'Tidak ditemukan di laporan';
          cells.push(
            `<td class="col-num cell-na"><button type="button" class="na-link" data-na-ticker="${escapeHtml(
              item.ticker
            )}" data-na-metric="${escapeHtml(key)}" data-na-row="${r}" title="${escapeHtml(
              reason
            )}">N/A</button></td>`
          );
        } else {
          const negClass = typeof val === 'number' && val < 0 ? ' is-negative' : '';
          cells.push(
            `<td class="col-num${negClass}">${escapeHtml(formatMetricValue(val, key))}</td>`
          );
        }

        if (yoyEnabled && key === C.REVENUE_PY_KEY) {
          const yoy = computeYoYPercent(
            item.metrics[C.REVENUE_KEY],
            item.metrics[C.REVENUE_PY_KEY]
          );
          if (yoy === null) {
            cells.push('<td class="col-num col-yoy muted-cell">-</td>');
          } else {
            const sign = yoy > 0 ? '+' : '';
            const cls = yoy > 0 ? 'yoy-pos' : yoy < 0 ? 'yoy-neg' : '';
            cells.push(
              `<td class="col-num col-yoy"><span class="yoy-badge ${cls}">${sign}${escapeHtml(
                PCT_FORMATTER.format(yoy)
              )}%</span></td>`
            );
          }
        }
      }

      bodyRows.push(`<tr>${cells.join('')}</tr>`);
    }

    container.innerHTML =
      `<div class="table-scroll" role="region" aria-label="Tabel hasil ekstraksi" tabindex="0">` +
      `<table class="data-table">` +
      `<thead><tr>${headCells.join('')}</tr></thead>` +
      `<tbody>${bodyRows.join('')}</tbody>` +
      `</table></div>`;

    if (typeof onNavigateNa === 'function') {
      const buttons = container.querySelectorAll('.na-link');
      buttons.forEach((btn) => {
        btn.addEventListener('click', () => {
          onNavigateNa(
            Number(btn.dataset.naRow),
            btn.dataset.naTicker,
            btn.dataset.naMetric
          );
        });
      });
    }
  }

  function renderNaTable(container, results, selectedMetrics, highlightTarget) {
    const naRows = buildNaRows(results, selectedMetrics);
    if (!naRows.length) {
      container.innerHTML =
        '<div class="empty-state"><p>Semua metrik yang dipilih memiliki nilai pada berkas yang diekstrak. Tidak ada catatan N/A.</p></div>';
      return;
    }

    const bodyRows = naRows.map((row) => {
      const isHighlighted =
        highlightTarget &&
        highlightTarget.resultIdx === row.resultIdx &&
        highlightTarget.metric === row.metric;
      const trId = `na-row-${row.resultIdx}-${row.metricIdx}`;
      return (
        `<tr id="${escapeHtml(trId)}" class="${isHighlighted ? 'is-highlighted' : ''}">` +
        `<td class="col-no">${row.no}</td>` +
        `<td class="col-ticker"><span class="ticker-code">${escapeHtml(row.ticker)}</span></td>` +
        `<td class="col-metric">${escapeHtml(row.metric)}</td>` +
        `<td class="col-reason">${escapeHtml(row.jenisAlasan)}</td>` +
        `<td class="col-explanation">${escapeHtml(row.penjelasan)}</td>` +
        `</tr>`
      );
    });

    container.innerHTML =
      `<div class="table-scroll" role="region" aria-label="Tabel penjelasan nilai N/A" tabindex="0">` +
      `<table class="data-table na-table">` +
      `<thead><tr>` +
      `<th scope="col" class="col-no">No</th>` +
      `<th scope="col" class="col-ticker">Kode Perusahaan</th>` +
      `<th scope="col" class="col-metric">Metrik</th>` +
      `<th scope="col" class="col-reason">Jenis Alasan</th>` +
      `<th scope="col" class="col-explanation">Penjelasan</th>` +
      `</tr></thead>` +
      `<tbody>${bodyRows.join('')}</tbody>` +
      `</table></div>`;
  }

  function renderNotesTable(container, results) {
    if (!results.length) {
      container.innerHTML =
        '<div class="empty-state"><p>Belum ada catatan emiten untuk ditampilkan.</p></div>';
      return;
    }

    const bodyRows = results.map((item) => {
      const multiplierLabel = `x${INT_FORMATTER.format(item.multiplier)}`;
      return (
        `<tr>` +
        `<td class="col-ticker"><span class="ticker-code">${escapeHtml(item.ticker)}</span></td>` +
        `<td class="col-meta">${escapeHtml(item.mataUang)}</td>` +
        `<td class="col-meta">${escapeHtml(item.pembulatan)} (${escapeHtml(multiplierLabel)})</td>` +
        `<td class="col-explanation">${escapeHtml(item.catatanEmiten)}</td>` +
        `</tr>`
      );
    });

    container.innerHTML =
      `<div class="table-scroll" role="region" aria-label="Tabel catatan emiten" tabindex="0">` +
      `<table class="data-table notes-table">` +
      `<thead><tr>` +
      `<th scope="col" class="col-ticker">Kode Perusahaan</th>` +
      `<th scope="col" class="col-meta">Mata Uang</th>` +
      `<th scope="col" class="col-meta">Satuan/Pembulatan (Pengali Satuan)</th>` +
      `<th scope="col" class="col-explanation">Catatan</th>` +
      `</tr></thead>` +
      `<tbody>${bodyRows.join('')}</tbody>` +
      `</table></div>`;
  }

  function renderValidationTable(container, results) {
    if (!results.length) {
      container.innerHTML =
        '<div class="empty-state"><p>Belum ada hasil validasi akuntansi untuk ditampilkan.</p></div>';
      return;
    }

    const bodyRows = results.map((item) => {
      const status = item.validation.status;
      const badgeClass =
        status === 'OK'
          ? 'status-ok'
          : status === 'WASPADA'
            ? 'status-warn'
            : 'status-fail';
      const detailParts = [item.validation.message];
      if (item.validation.warnings.length > 0) {
        detailParts.push(...item.validation.warnings);
      }
      if (item.validation.info.length > 0) {
        detailParts.push(...item.validation.info);
      }
      const sectorBadge = item.isSupportedSector
        ? `Sektor ${item.detectedPrefix} (${item.sectorName})`
        : `Sektor ${item.detectedPrefix} (fallback ke Umum 1)`;
      const modeLabel = item.isByNature ? 'Menurut sifat' : 'Menurut fungsi';
      return (
        `<tr>` +
        `<td class="col-ticker"><span class="ticker-code">${escapeHtml(item.ticker)}</span></td>` +
        `<td class="col-meta">${escapeHtml(sectorBadge)}</td>` +
        `<td class="col-meta">${escapeHtml(modeLabel)}</td>` +
        `<td class="col-status"><span class="status-tag ${badgeClass}">${escapeHtml(status)}</span></td>` +
        `<td class="col-explanation">${escapeHtml(detailParts.join(' | '))}</td>` +
        `</tr>`
      );
    });

    container.innerHTML =
      `<div class="table-scroll" role="region" aria-label="Tabel validasi akuntansi dan sektor" tabindex="0">` +
      `<table class="data-table validation-table">` +
      `<thead><tr>` +
      `<th scope="col" class="col-ticker">Kode Perusahaan</th>` +
      `<th scope="col" class="col-meta">Sektor Terdeteksi</th>` +
      `<th scope="col" class="col-meta">Penyajian Laba Rugi</th>` +
      `<th scope="col" class="col-status">Status</th>` +
      `<th scope="col" class="col-explanation">Rincian Validasi &amp; Catatan</th>` +
      `</tr></thead>` +
      `<tbody>${bodyRows.join('')}</tbody>` +
      `</table></div>`;
  }

  function applyHeaderStyle(ws, headerCount, xlsxLib) {
    for (let c = 0; c < headerCount; c++) {
      const addr = xlsxLib.utils.encode_cell({ r: 0, c });
      if (!ws[addr]) continue;
      ws[addr].s = {
        fill: { patternType: 'solid', fgColor: { rgb: '1B4F72' } },
        font: { name: 'Calibri', sz: 11, bold: true, color: { rgb: 'FFFFFF' } },
        alignment: { vertical: 'center', wrapText: true }
      };
    }
  }

  function applyZebraAndFormats(ws, rowCount, colCount, xlsxLib) {
    for (let r = 1; r <= rowCount; r++) {
      const isAlt = r % 2 === 0;
      for (let c = 0; c < colCount; c++) {
        const addr = xlsxLib.utils.encode_cell({ r, c });
        const cell = ws[addr];
        if (!cell) continue;
        if (cell.t === 'n') {
          cell.z = Number.isInteger(cell.v) ? '#,##0' : '#,##0.######';
        }
        cell.s = {
          font: { name: 'Calibri', sz: 11, color: { rgb: '17223B' } },
          fill: isAlt ? { patternType: 'solid', fgColor: { rgb: 'EBF5FB' } } : undefined
        };
      }
    }
  }

  function buildWorkbook(results, selectedMetrics, xlsxLib) {
    const mainHeaders = ['Nama Perusahaan', 'Kode Perusahaan', 'Mata uang', ...selectedMetrics];
    const mainJson = results.map((item) => {
      const obj = {
        'Nama Perusahaan': item.companyName,
        'Kode Perusahaan': item.ticker,
        'Mata uang': item.mataUang
      };
      for (let m = 0; m < selectedMetrics.length; m++) {
        const key = selectedMetrics[m];
        const val = item.metrics[key];
        obj[key] = val === null || val === undefined ? 'N/A' : val;
      }
      return obj;
    });

    const wsMain = xlsxLib.utils.json_to_sheet(mainJson, { header: mainHeaders });
    const naEntries = buildNaRows(results, selectedMetrics);

    const naJson = naEntries.map((entry) => ({
      No: entry.no,
      'Kode Perusahaan': entry.ticker,
      Metrik: entry.metric,
      'Jenis Alasan': entry.jenisAlasan,
      Penjelasan: entry.penjelasan,
      Kembali: 'Kembali ke sel'
    }));
    const naHeaders = ['No', 'Kode Perusahaan', 'Metrik', 'Jenis Alasan', 'Penjelasan', 'Kembali'];
    const wsNa = xlsxLib.utils.json_to_sheet(naJson, { header: naHeaders });

    const notesHeaders = ['Kode Perusahaan', 'Catatan'];
    const notesJson = results.map((item) => ({
      'Kode Perusahaan': item.ticker,
      Catatan: item.catatanEmiten || '-'
    }));
    const wsNotes = xlsxLib.utils.json_to_sheet(notesJson, { header: notesHeaders });

    // Bidirectional hyperlinks: Sheet 1 N/A -> 'Penjelasan NA'!E{row}, Sheet 2 Kembali -> 'Hasil Ekstraksi'!{coord}.
    const naLookup = new Map();
    for (let i = 0; i < naEntries.length; i++) {
      const entry = naEntries[i];
      const naExcelRow = i + 2;
      const mainExcelRow = entry.resultIdx + 2;
      const mainColIdx = 3 + entry.metricIdx;
      const mainAddr = xlsxLib.utils.encode_cell({ r: mainExcelRow - 1, c: mainColIdx });

      if (wsMain[mainAddr] && wsMain[mainAddr].v === 'N/A') {
        wsMain[mainAddr].l = {
          Target: `#'Penjelasan NA'!E${naExcelRow}`,
          Tooltip: entry.jenisAlasan
        };
      }

      const backAddr = xlsxLib.utils.encode_cell({ r: naExcelRow - 1, c: 5 });
      if (wsNa[backAddr]) {
        wsNa[backAddr].l = {
          Target: `#'Hasil Ekstraksi'!${mainAddr}`,
          Tooltip: `Kembali ke ${entry.ticker} - ${entry.metric}`
        };
      }

      naLookup.set(naExcelRow, {
        ticker: entry.ticker,
        metric: entry.metric,
        penjelasan: entry.penjelasan
      });
    }

    // Column widths matching Excel spec.
    wsMain['!cols'] = [
      { wch: 40 },
      { wch: 18 },
      { wch: 24 },
      ...selectedMetrics.map((h) => ({ wch: Math.max(20, Math.min(34, h.length + 3)) }))
    ];
    wsNa['!cols'] = [
      { wch: 6 },
      { wch: 16 },
      { wch: 34 },
      { wch: 34 },
      { wch: 78 },
      { wch: 16 }
    ];
    wsNotes['!cols'] = [{ wch: 16 }, { wch: 110 }];

    // Freeze header rows and enable autofilters.
    wsMain['!freeze'] = { xSplit: 0, ySplit: 1 };
    wsNa['!freeze'] = { xSplit: 0, ySplit: 1 };
    wsNotes['!freeze'] = { xSplit: 0, ySplit: 1 };

    const mainLastCol = xlsxLib.utils.encode_col(mainHeaders.length - 1);
    wsMain['!autofilter'] = { ref: `A1:${mainLastCol}${Math.max(1, results.length + 1)}` };
    wsNa['!autofilter'] = { ref: `A1:F${Math.max(1, naEntries.length + 1)}` };
    wsNotes['!autofilter'] = { ref: `A1:B${Math.max(1, results.length + 1)}` };

    applyHeaderStyle(wsMain, mainHeaders.length, xlsxLib);
    applyHeaderStyle(wsNa, naHeaders.length, xlsxLib);
    applyHeaderStyle(wsNotes, notesHeaders.length, xlsxLib);

    applyZebraAndFormats(wsMain, results.length, mainHeaders.length, xlsxLib);
    applyZebraAndFormats(wsNa, naEntries.length, naHeaders.length, xlsxLib);
    applyZebraAndFormats(wsNotes, results.length, notesHeaders.length, xlsxLib);

    const wb = xlsxLib.utils.book_new();
    xlsxLib.utils.book_append_sheet(wb, wsMain, 'Hasil Ekstraksi');
    xlsxLib.utils.book_append_sheet(wb, wsNa, 'Penjelasan NA');
    xlsxLib.utils.book_append_sheet(wb, wsNotes, 'Catatan Emiten');

    const qaCheck = verifyExportIntegrity(wb, results, selectedMetrics, xlsxLib, naLookup);
    return { wb, qaCheck };
  }

  function verifyExportIntegrity(wb, results, selectedMetrics, xlsxLib, naLookup) {
    const wsMain = wb.Sheets['Hasil Ekstraksi'];
    const wsNa = wb.Sheets['Penjelasan NA'];
    const errors = [];

    let naCellCount = 0;
    let numericHyperlinks = 0;
    let badHyperlinks = 0;

    for (let r = 1; r <= results.length; r++) {
      for (let m = 0; m < selectedMetrics.length; m++) {
        const c = 3 + m;
        const addr = xlsxLib.utils.encode_cell({ r, c });
        const cell = wsMain[addr];
        if (!cell) continue;
        if (cell.v === 'N/A') {
          naCellCount++;
          const target = cell.l && cell.l.Target ? String(cell.l.Target) : '';
          const match = target.match(/^#'Penjelasan NA'!E(\d+)$/);
          if (!match) {
            badHyperlinks++;
          } else {
            const targetRow = parseInt(match[1], 10);
            const expected = naLookup.get(targetRow);
            if (
              !expected ||
              expected.ticker !== results[r - 1].ticker ||
              expected.metric !== selectedMetrics[m]
            ) {
              badHyperlinks++;
            }
          }
        } else if (cell.t === 'n' && cell.l) {
          numericHyperlinks++;
        }
      }
    }

    const naRows = xlsxLib.utils.sheet_to_json(wsNa, { defval: '' });
    if (naCellCount !== naRows.length) {
      errors.push(`Jumlah sel N/A (${naCellCount}) tidak sama dengan baris Penjelasan NA (${naRows.length})`);
    }
    if (badHyperlinks > 0) {
      errors.push(`Ditemukan ${badHyperlinks} tautan N/A yang tidak valid ke kolom E`);
    }
    if (numericHyperlinks > 0) {
      errors.push(`Ditemukan ${numericHyperlinks} tautan pada sel numerik`);
    }

    const bannedHits = [];
    for (let i = 0; i < naRows.length; i++) {
      const text = String(naRows[i].Penjelasan || '').toLowerCase();
      for (let t = 0; t < C.BANNED_NA_TERMS.length; t++) {
        const term = C.BANNED_NA_TERMS[t];
        if (term === '0,0' ? text.includes(term) : new RegExp(`\\b${term}\\b`, 'i').test(text)) {
          bannedHits.push(`${naRows[i]['Kode Perusahaan']} / ${naRows[i].Metrik}: "${term}"`);
        }
      }
    }
    if (bannedHits.length > 0) {
      errors.push(`Istilah teknis terlarang pada Penjelasan NA: ${bannedHits.join(', ')}`);
    }

    return {
      ok: errors.length === 0,
      naCount: naCellCount,
      naSheetRows: naRows.length,
      numericHyperlinks,
      badHyperlinks,
      bannedHits,
      errors
    };
  }

  function downloadExcel(results, selectedMetrics, xlsxLib) {
    const lib = xlsxLib || (typeof window !== 'undefined' ? window.XLSX : null);
    if (!lib) {
      throw new Error(
        'Pustaka SheetJS (XLSX) belum berhasil dimuat dari CDN. Periksa koneksi internet lalu muat ulang halaman.'
      );
    }
    const { wb, qaCheck } = buildWorkbook(results, selectedMetrics, lib);
    if (!qaCheck.ok && typeof console !== 'undefined' && console.warn) {
      console.warn('[QA EXPORT WARNING]', qaCheck.errors);
    }
    lib.writeFile(wb, C.OUTPUT_FILENAME);
    return qaCheck;
  }

  const EXPORT = {
    formatMetricValue,
    computeYoYPercent,
    buildNaRows,
    renderResultsTable,
    renderNaTable,
    renderNotesTable,
    renderValidationTable,
    buildWorkbook,
    downloadExcel
  };

  if (typeof module === 'object' && module.exports) {
    module.exports = EXPORT;
  }
  global.IDXExtractor = global.IDXExtractor || {};
  global.IDXExtractor.Export = EXPORT;
})(typeof window !== 'undefined' ? window : globalThis);
