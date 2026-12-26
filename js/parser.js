(function (global) {
  'use strict';

  const C =
    typeof module === 'object' && module.exports && typeof require === 'function'
      ? require('./config.js')
      : global.IDXExtractor.Config;

  const XLSX_READ_OPTIONS = Object.freeze({
    type: 'array',
    cellFormula: false,
    cellHTML: false,
    cellStyles: false,
    cellNF: false,
    cellText: false
  });

  function releaseWorkbookMemory(wb) {
    if (!wb || typeof wb !== 'object') return;
    if (wb.Sheets && typeof wb.Sheets === 'object') {
      const sheetKeys = Object.keys(wb.Sheets);
      for (let i = 0; i < sheetKeys.length; i++) {
        const ws = wb.Sheets[sheetKeys[i]];
        if (ws && typeof ws === 'object') {
          const cellKeys = Object.keys(ws);
          for (let c = 0; c < cellKeys.length; c++) {
            delete ws[cellKeys[c]];
          }
        }
        delete wb.Sheets[sheetKeys[i]];
      }
      wb.Sheets = null;
    }
    if (Array.isArray(wb.SheetNames)) {
      wb.SheetNames.length = 0;
      wb.SheetNames = null;
    }
    wb.Strings = null;
    wb.SSF = null;
    wb.Styles = null;
    wb.Workbook = null;
    wb.Custprops = null;
    wb.Props = null;
  }

  function normalizeText(value) {
    if (value === null || value === undefined) return '';
    return String(value).replace(/\u00a0/g, ' ').trim().toLowerCase().replace(/\s+/g, ' ');
  }

  function normalizeCompact(text) {
    return normalizeText(text).replace(/\s*\(\s*/g, '(').replace(/\s*\)\s*/g, ')').replace(/\s+/g, '');
  }

  function isEmptyCell(value) {
    if (value === null || value === undefined) return true;
    const s = String(value).trim().toLowerCase();
    return s === '' || s === 'nan' || s === 'none' || s === '-';
  }

  function findValueInRow(row, startColIdx) {
    if (!Array.isArray(row)) return null;
    for (let i = startColIdx; i < row.length; i++) {
      const val = row[i];
      if (!isEmptyCell(val)) {
        return String(val).trim();
      }
    }
    return null;
  }

  function parseCellNumber(value) {
    if (value === null || value === undefined) return null;
    if (typeof value === 'number') return Number.isFinite(value) ? value : null;
    if (typeof value === 'boolean') return null;
    let raw = String(value).trim();
    if (!raw) return null;
    const isNegative = raw.startsWith('(') && raw.endsWith(')');
    raw = raw.replace(/^\(+|\)+$/g, '');
    raw = raw.replace(/[Rr][Pp]\.?\s*/g, '').replace(/[Uu][Ss]\$?\s*/g, '').trim();
    if (!raw || !/\d/.test(raw)) return null;

    // Handle scientific notation directly before separator stripping.
    if (/^[+-]?\d+(?:[.,]\d+)?[eE][+-]?\d+$/.test(raw)) {
      const sciNum = Number(raw.replace(',', '.'));
      return Number.isFinite(sciNum) ? (isNegative ? -sciNum : sciNum) : null;
    }

    const lastDot = raw.lastIndexOf('.');
    const lastComma = raw.lastIndexOf(',');
    let cleaned;
    if (lastDot > lastComma) {
      cleaned = raw.replace(/,/g, '');
    } else if (lastComma > lastDot) {
      cleaned = raw.replace(/\./g, '').replace(/,/g, '.');
    } else {
      cleaned = raw.replace(/\./g, '').replace(/,/g, '');
    }
    cleaned = cleaned.replace(/[^\d.\-]/g, '');
    if (!cleaned || cleaned === '-' || cleaned === '.') return null;
    const num = Number(cleaned);
    return Number.isFinite(num) ? (isNegative ? -num : num) : null;
  }

  // Gestalt Pattern Matching ratio mirroring Python difflib.SequenceMatcher(None, a, b).ratio().
  function sequenceMatcherRatio(a, b) {
    if (a === b) return 1.0;
    const lenA = a.length;
    const lenB = b.length;
    if (lenA === 0 || lenB === 0) return 0.0;

    function longestMatch(alo, ahi, blo, bhi) {
      let besti = alo;
      let bestj = blo;
      let bestsize = 0;
      let j2len = new Map();
      for (let i = alo; i < ahi; i++) {
        const newj2len = new Map();
        const ch = a.charCodeAt(i);
        for (let j = blo; j < bhi; j++) {
          if (b.charCodeAt(j) === ch) {
            const k = (j2len.get(j - 1) || 0) + 1;
            newj2len.set(j, k);
            if (k > bestsize) {
              besti = i - k + 1;
              bestj = j - k + 1;
              bestsize = k;
            }
          }
        }
        j2len = newj2len;
      }
      return [besti, bestj, bestsize];
    }

    let matches = 0;
    const queue = [[0, lenA, 0, lenB]];
    while (queue.length > 0) {
      const [alo, ahi, blo, bhi] = queue.pop();
      const [i, j, k] = longestMatch(alo, ahi, blo, bhi);
      if (k > 0) {
        matches += k;
        if (alo < i && blo < j) queue.push([alo, i, blo, j]);
        if (i + k < ahi && j + k < bhi) queue.push([i + k, ahi, j + k, bhi]);
      }
    }
    return (2.0 * matches) / (lenA + lenB);
  }

  function countDecimalPlaces(rawVal) {
    if (rawVal === null || rawVal === undefined) return 2;
    let s = String(rawVal).trim();
    if (!s) return 2;
    if (typeof rawVal === 'number') {
      s = String(rawVal);
    } else {
      const isNeg = s.startsWith('(') && s.endsWith(')');
      if (isNeg) s = s.slice(1, -1);
      s = s.replace(/[Rr][Pp]\.?\s*/g, '').replace(/[Uu][Ss]\$?\s*/g, '').trim();
    }
    const sciMatch = s.match(/^[+-]?(\d+)(?:[.,](\d+))?[eE]([+-]?\d+)$/);
    if (sciMatch) {
      const frac = (sciMatch[2] || '').replace(/0+$/, '');
      const exp = parseInt(sciMatch[3], 10);
      if (exp < 0) return frac.length + Math.abs(exp);
      return Math.max(0, frac.length - exp);
    }
    const num = parseCellNumber(rawVal);
    if (num === null) return 2;
    if (Number.isInteger(num)) return 0;
    const str = Math.abs(num).toString();
    const sMatch = str.match(/^\d+(?:\.(\d+))?e-(\d+)$/i);
    if (sMatch) {
      const frac = (sMatch[1] || '').replace(/0+$/, '');
      return frac.length + parseInt(sMatch[2], 10);
    }
    const parts = str.split('.');
    return parts[1] ? parts[1].replace(/0+$/, '').length : 0;
  }

  function normalizeSheetName(name) {
    return String(name ?? '').trim().toLowerCase().replace(/m$/i, '');
  }

  function getSheetRows(wb, sheetName, xlsxLib, sheetMap) {
    if (!sheetName) return [];
    const direct = wb.Sheets[sheetName];
    if (direct) {
      return xlsxLib.utils.sheet_to_json(direct, {
        header: 1,
        raw: true,
        defval: null
      });
    }
    const norm = normalizeSheetName(sheetName);
    const resolved = sheetMap ? sheetMap.get(norm) : null;
    if (!resolved || !wb.Sheets[resolved]) return [];
    return xlsxLib.utils.sheet_to_json(wb.Sheets[resolved], {
      header: 1,
      raw: true,
      defval: null
    });
  }

  function findSheetsByCode(sheetNames, code) {
    const normCode = normalizeSheetName(code);
    return sheetNames.filter((name) => normalizeSheetName(name).includes(normCode));
  }

  function getFirstSheetByCode(sheetNames, code) {
    const normCode = normalizeSheetName(code);
    for (let i = 0; i < sheetNames.length; i++) {
      if (normalizeSheetName(sheetNames[i]).includes(normCode)) return sheetNames[i];
    }
    return null;
  }

  function getIdentitySheets(sheetNames) {
    const normTargets = C.IDENTITY_SHEET_NAMES.map((n) => normalizeSheetName(n));
    const out = [];
    for (let i = 0; i < sheetNames.length; i++) {
      const name = sheetNames[i];
      const norm = normalizeSheetName(name);
      if (normTargets.includes(norm) || norm.includes('1000000')) {
        out.push(name);
      }
    }
    if (sheetNames.length > 0 && !out.includes(sheetNames[0])) {
      out.push(sheetNames[0]);
    }
    return out;
  }

  function detectSectorPrefix(sheetNames) {
    for (let i = 0; i < sheetNames.length; i++) {
      const norm = normalizeSheetName(sheetNames[i]);
      const match = norm.match(C.SECTOR_PREFIX_REGEX);
      if (match) return match[1];
    }
    return '1';
  }

  function extractTickerSymbol(wb, sheetNames, getRows) {
    const idSheets = getIdentitySheets(sheetNames);
    for (let s = 0; s < idSheets.length; s++) {
      const rows = getRows(idSheets[s]);
      const limit = Math.min(rows.length, 50);
      for (let r = 0; r < limit; r++) {
        const row = rows[r];
        if (!Array.isArray(row)) continue;
        for (let c = 0; c < row.length; c++) {
          const cell = row[c];
          if (cell === null || cell === undefined) continue;
          const text = String(cell).trim();
          if (!text) continue;
          for (let p = 0; p < C.TICKER_LABEL_PATTERNS.length; p++) {
            if (C.TICKER_LABEL_PATTERNS[p].test(text)) {
              const candidate = findValueInRow(row, c + 1);
              if (candidate) {
                const upper = candidate.toUpperCase();
                if (C.TICKER_VALUE_PATTERN.test(upper)) return upper;
              }
            }
          }
          const inlineMatch = text.match(C.TICKER_INLINE_PATTERN);
          if (inlineMatch) {
            const upper = inlineMatch[1].toUpperCase();
            if (C.TICKER_VALUE_PATTERN.test(upper)) return upper;
          }
        }
      }
    }
    return 'N/A';
  }

  function extractCompanyName(wb, sheetNames, getRows) {
    const idSheets = getIdentitySheets(sheetNames);
    for (let s = 0; s < idSheets.length; s++) {
      const rows = getRows(idSheets[s]);
      const limit = Math.min(rows.length, 50);
      for (let r = 0; r < limit; r++) {
        const row = rows[r];
        if (!Array.isArray(row)) continue;
        for (let c = 0; c < row.length; c++) {
          const cell = row[c];
          if (cell === null || cell === undefined) continue;
          const text = String(cell).trim();
          if (!text) continue;
          for (let p = 0; p < C.COMPANY_NAME_LABEL_PATTERNS.length; p++) {
            if (C.COMPANY_NAME_LABEL_PATTERNS[p].test(text)) {
              const candidate = findValueInRow(row, c + 1);
              if (candidate) return candidate.replace(/\s+/g, ' ');
            }
          }
        }
      }
      for (let r = 0; r < limit; r++) {
        const row = rows[r];
        if (!Array.isArray(row)) continue;
        for (let c = 0; c < row.length; c++) {
          const cell = row[c];
          if (cell === null || cell === undefined) continue;
          const match = String(cell).match(C.COMPANY_NAME_PATTERN);
          if (match) return match[1].replace(/\s+/g, ' ').trim();
        }
      }
    }
    return 'Tidak Terdeteksi';
  }

  function getPeriodeFromFilename(filename) {
    const m = String(filename || '').match(/(Q[1-4]\s+\d{4})/i);
    if (!m) return 'periode ini';
    const raw = m[1].toUpperCase();
    const parts = raw.split(/\s+/);
    const map = { Q1: 'triwulan I', Q2: 'triwulan II', Q3: 'triwulan III', Q4: 'triwulan IV' };
    return `${map[parts[0]] || parts[0]} ${parts[1] || ''}`.trim();
  }

  function extractDeiMetadata(sheetNames, getRows, filename) {
    let mataUang = 'IDR';
    let pembulatan = 'Satuan Penuh';
    let multiplier = 1;
    let periodeLabel = '';
    let periodeYear = '';

    const deiSheet = getFirstSheetByCode(sheetNames, '1000000');
    if (deiSheet) {
      const rows = getRows(deiSheet);
      const limit = Math.min(rows.length, 100);
      for (let r = 0; r < limit; r++) {
        const row = rows[r];
        if (!Array.isArray(row)) continue;
        for (let c = 0; c < row.length; c++) {
          const cell = row[c];
          if (cell === null || cell === undefined) continue;
          const val = normalizeText(cell);
          if (!val) continue;

          if (val === 'mata uang pelaporan' || val === 'mata uang penyajian') {
            const candidate = findValueInRow(row, c + 1);
            if (candidate) mataUang = candidate;
          }

          if (
            val.includes('tingkat pembulatan') ||
            val.includes('pembulatan yang digunakan')
          ) {
            const candidate = findValueInRow(row, c + 1);
            if (candidate) {
              const lower = candidate.toLowerCase().trim();
              if (lower.includes('miliar')) {
                pembulatan = 'Miliaran';
                multiplier = 1_000_000_000;
              } else if (lower.includes('juta')) {
                pembulatan = 'Jutaan';
                multiplier = 1_000_000;
              } else if (lower.includes('ribu')) {
                pembulatan = 'Ribuan';
                multiplier = 1_000;
              } else {
                pembulatan = 'Satuan Penuh';
                multiplier = 1;
              }
            }
          }

          if (val.includes('periode penyampaian laporan keuangan')) {
            const candidate = findValueInRow(row, c + 1);
            if (candidate) {
              const lower = candidate.toLowerCase();
              if (lower.includes('kuartal iv') || lower.includes('tahunan') || lower.includes('annual')) {
                periodeLabel = 'tahun penuh';
              } else if (lower.includes('kuartal iii') || lower.includes('third')) {
                periodeLabel = 'triwulan III';
              } else if (lower.includes('kuartal ii') || lower.includes('second')) {
                periodeLabel = 'triwulan II';
              } else if (lower.includes('kuartal i') || lower.includes('first')) {
                periodeLabel = 'triwulan I';
              }
            }
          }

          if (val.includes('tanggal akhir periode berjalan')) {
            const candidate = findValueInRow(row, c + 1);
            if (candidate) {
              const ym = candidate.match(/(\d{4})/);
              if (ym) periodeYear = ym[1];
            }
          }
        }
      }
    }

    let periode = 'periode ini';
    if (periodeLabel) {
      periode = periodeYear ? `${periodeLabel} ${periodeYear}` : periodeLabel;
    } else {
      periode = getPeriodeFromFilename(filename);
    }

    return { mataUang, pembulatan, multiplier, periode };
  }

  function detectActiveIncomeStatement(sheetNames, getRows) {
    let numFunc = -1;
    let numNat = -1;
    let countFunc = -1;
    let countNat = -1;
    let isSheetFunc = null;
    let isSheetNat = null;
    let eqSheet = null;

    function countPopulatedRows(rows) {
      let textCount = 0;
      let numericCount = 0;
      for (let r = 0; r < rows.length; r++) {
        const row = rows[r];
        if (!Array.isArray(row)) continue;
        if (row[1] !== null && row[1] !== undefined && row[1] !== '') {
          textCount++;
        }
        for (let c = 1; c < Math.min(row.length, 4); c++) {
          if (parseCellNumber(row[c]) !== null) {
            numericCount++;
            break;
          }
        }
      }
      return { textCount, numericCount };
    }

    for (let i = 0; i < sheetNames.length; i++) {
      const rawName = String(sheetNames[i]);
      const normName = normalizeSheetName(rawName);
      if (normName.includes('311000') || normName.includes('321000')) {
        const rows = getRows(rawName);
        const { textCount, numericCount } = countPopulatedRows(rows);
        if (numericCount > numFunc || (numericCount === numFunc && textCount > countFunc)) {
          numFunc = numericCount;
          countFunc = textCount;
          isSheetFunc = rawName;
        }
      } else if (normName.includes('312000') || normName.includes('322000')) {
        const rows = getRows(rawName);
        const { textCount, numericCount } = countPopulatedRows(rows);
        if (numericCount > numNat || (numericCount === numNat && textCount > countNat)) {
          numNat = numericCount;
          countNat = textCount;
          isSheetNat = rawName;
        }
      }
      if (normName.includes('410000') && !normName.endsWith('py') && !eqSheet) {
        eqSheet = rawName;
      }
    }

    const isByNature =
      isSheetNat !== null &&
      (numNat > numFunc || (numNat === numFunc && countNat > countFunc));
    const activeIsSheet = isByNature ? isSheetNat : isSheetFunc || isSheetNat;
    return { isByNature, activeIsSheet, isSheetFunc, isSheetNat, eqSheet, countFunc, countNat, numFunc, numNat };
  }

  function detectPriorYearColumn(rows) {
    const limit = Math.min(rows.length, 10);
    for (let r = 0; r < limit; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      for (let c = 0; c < row.length; c++) {
        const t = normalizeText(row[c]);
        if (
          t.includes('prioryearduration') ||
          t.includes('prioryearinstant') ||
          t.includes('prioryeartodate') ||
          t.includes('priorinterim')
        ) {
          return c;
        }
      }
    }
    return 2;
  }

  function readNumericAtCell(row, labelColIdx, explicitValueCol) {
    if (!Array.isArray(row)) return { value: null, raw: null };
    if (explicitValueCol !== null && explicitValueCol !== undefined) {
      const raw = row[explicitValueCol];
      return { value: parseCellNumber(raw), raw };
    }
    const nextRaw = row[labelColIdx + 1];
    const nextNum = parseCellNumber(nextRaw);
    if (nextNum !== null) return { value: nextNum, raw: nextRaw };
    // Sub-header rows may put a short non-numeric label before the numeric cell.
    if (nextRaw !== null && nextRaw !== undefined && String(nextRaw).trim() !== '') {
      const afterRaw = row[labelColIdx + 2];
      const afterNum = parseCellNumber(afterRaw);
      if (afterNum !== null) return { value: afterNum, raw: afterRaw };
    }
    return { value: null, raw: null };
  }

  function passesSubstringGuardrail(outputKey, target, normalizedText) {
    if (target === 'jumlah aset' && normalizedText.includes('lancar')) return false;
    if (target === 'total aset' && normalizedText.includes('lancar')) return false;
    if (
      target === 'jumlah liabilitas' &&
      (normalizedText.includes('lancar') ||
        normalizedText.includes('pendek') ||
        normalizedText.includes('panjang'))
    ) {
      return false;
    }
    if (
      target === 'total liabilitas' &&
      (normalizedText.includes('lancar') ||
        normalizedText.includes('pendek') ||
        normalizedText.includes('panjang'))
    ) {
      return false;
    }
    if (
      (target === 'jumlah ekuitas' || target === 'total ekuitas') &&
      (normalizedText.includes('diatribusikan') ||
        normalizedText.includes('induk') ||
        normalizedText.includes('pemilik'))
    ) {
      return false;
    }
    if (
      outputKey === 'Jumlah laba (rugi)' &&
      (normalizedText.includes('sebelum pajak') ||
        normalizedText.includes('operasi yang dilanjutkan') ||
        normalizedText.includes('operasi yang dihentikan') ||
        normalizedText.includes('komprehensif') ||
        normalizedText.includes('diatribusikan') ||
        normalizedText.includes('per saham'))
    ) {
      return false;
    }
    if (target.startsWith('utang') && normalizedText.startsWith('piutang')) return false;
    if (target.includes('selisih kurs') && normalizedText.includes('penjabaran')) return false;
    if (outputKey === 'Utang obligasi' && normalizedText.includes('jatuh tempo')) return false;
    if (
      outputKey === C.CAPEX_KEY &&
      (normalizedText.includes('uang muka') || normalizedText.startsWith('penerimaan'))
    ) {
      return false;
    }
    if (outputKey === C.SHARES_KEY && normalizedText.includes('modal saham')) return false;
    if (
      outputKey === C.EPS_KEY &&
      (!normalizedText.includes('saham') ||
        normalizedText.includes('dilusian') ||
        normalizedText.includes('diluted') ||
        normalizedText.includes('operasi yang dihentikan'))
    ) {
      return false;
    }
    if (
      outputKey === C.PROFIT_PARENT_KEY &&
      (normalizedText.includes('per saham') ||
        normalizedText.includes('ekuitas') ||
        normalizedText.includes('aset') ||
        normalizedText.includes('liabilitas') ||
        normalizedText.includes('komprehensif') ||
        normalizedText.includes('kepentingan non-pengendali') ||
        normalizedText.includes('kepentingan nonpengendali'))
    ) {
      return false;
    }
    if (
      outputKey === 'Bagian lancar atas liabilitas jangka panjang' &&
      normalizedText.includes('jatuh tempo dalam satu tahun atas')
    ) {
      return false;
    }
    return true;
  }

  function passesFuzzyGuardrail(outputKey, target, normalizedText) {
    if (target.includes('operasi') && !normalizedText.includes('operasi')) return false;
    if (target.includes('investasi') && !normalizedText.includes('investasi')) return false;
    if (target.includes('pendanaan') && !normalizedText.includes('pendanaan')) return false;
    if (outputKey === C.CAPEX_KEY && normalizedText.startsWith('penerimaan')) return false;
    if (target.includes('tidak lancar') && !normalizedText.includes('tidak lancar')) return false;
    if (target.includes('jangka panjang') && normalizedText.includes('jangka pendek')) return false;
    if (target.includes('jangka pendek') && normalizedText.includes('jangka panjang')) return false;
    if (target.startsWith('utang') && normalizedText.startsWith('piutang')) return false;
    if (
      outputKey === C.OPERATING_PROFIT_KEY &&
      !['usaha', 'operasi', 'operasional'].some((kw) => normalizedText.includes(kw))
    ) {
      return false;
    }
    if (
      (target === 'jumlah ekuitas' || target === 'total ekuitas') &&
      (normalizedText.includes('diatribusikan') || normalizedText.includes('induk'))
    ) {
      return false;
    }
    if (target.includes('selisih kurs') && normalizedText.includes('penjabaran')) return false;
    if (
      outputKey === 'Jumlah laba (rugi)' &&
      (normalizedText.includes('sebelum pajak') ||
        normalizedText.includes('operasi yang dilanjutkan') ||
        normalizedText.includes('operasi yang dihentikan') ||
        normalizedText.includes('komprehensif') ||
        normalizedText.includes('diatribusikan') ||
        normalizedText.includes('per saham'))
    ) {
      return false;
    }
    if (outputKey === C.SHARES_KEY && normalizedText.includes('modal saham')) return false;
    if (
      outputKey === C.EPS_KEY &&
      (!normalizedText.includes('saham') ||
        normalizedText.includes('dilusian') ||
        normalizedText.includes('diluted') ||
        normalizedText.includes('operasi yang dihentikan'))
    ) {
      return false;
    }
    if (
      outputKey === C.PROFIT_PARENT_KEY &&
      (normalizedText.includes('per saham') ||
        normalizedText.includes('ekuitas') ||
        normalizedText.includes('aset') ||
        normalizedText.includes('liabilitas') ||
        normalizedText.includes('komprehensif') ||
        normalizedText.includes('kepentingan non-pengendali') ||
        normalizedText.includes('kepentingan nonpengendali'))
    ) {
      return false;
    }
    if (
      outputKey === 'Bagian lancar atas liabilitas jangka panjang' &&
      normalizedText.includes('jatuh tempo dalam satu tahun atas')
    ) {
      return false;
    }
    return true;
  }

  function isTargetMatch(outputKey, targets, normalizedText) {
    for (let t = 0; t < targets.length; t++) {
      const target = normalizeText(targets[t]);
      if (target === normalizedText) return true;
      if (outputKey === C.OPERATING_PROFIT_KEY && normalizeCompact(target) === normalizeCompact(normalizedText)) {
        return true;
      }
    }
    if (C.STRICT_EXACT_ONLY_KEYS.includes(outputKey)) return false;

    for (let t = 0; t < targets.length; t++) {
      const target = normalizeText(targets[t]);
      if (normalizedText.includes(target) && passesSubstringGuardrail(outputKey, target, normalizedText)) {
        return true;
      }
    }

    for (let t = 0; t < targets.length; t++) {
      const target = normalizeText(targets[t]);
      if (!passesFuzzyGuardrail(outputKey, target, normalizedText)) continue;
      if (sequenceMatcherRatio(target, normalizedText) >= 0.85) return true;
    }
    return false;
  }

  function extractMetricsFromSheet(rows, mapping, skipKeys, rawTracker) {
    const found = {};
    const keys = Object.keys(mapping);
    for (let k = 0; k < keys.length; k++) found[keys[k]] = null;

    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      for (let c = 0; c < row.length; c++) {
        const cell = row[c];
        if (cell === null || cell === undefined) continue;
        if (typeof cell !== 'string') continue;
        const normalizedText = normalizeText(cell);
        if (!normalizedText) continue;

        for (let k = 0; k < keys.length; k++) {
          const outputKey = keys[k];
          if (skipKeys && skipKeys.has(outputKey)) continue;
          if (found[outputKey] !== null) continue;

          if (!isTargetMatch(outputKey, mapping[outputKey], normalizedText)) continue;

          if (
            C.NON_ZERO_SKIP_METRICS.includes(outputKey) &&
            C.MODIFIER_EXCLUDE_REGEX.test(normalizedText)
          ) {
            continue;
          }
          if (outputKey === C.SHARES_KEY && normalizedText.includes('modal saham')) {
            continue;
          }

          const { value, raw } = readNumericAtCell(row, c, null);
          if (value !== null) {
            if (C.NON_ZERO_SKIP_METRICS.includes(outputKey) && value === 0) {
              continue;
            }
            found[outputKey] = value;
            if (rawTracker && rawTracker[outputKey] === undefined) {
              rawTracker[outputKey] = raw;
            }
          }
        }
      }
    }
    return found;
  }

  function extractMetricsFromRoutedSheets(sheetNames, getRows, codes, mapping, skipKeys, rawTracker) {
    const result = {};
    const keys = Object.keys(mapping);
    for (let k = 0; k < keys.length; k++) result[keys[k]] = null;

    for (let i = 0; i < codes.length; i++) {
      const matchingSheets = findSheetsByCode(sheetNames, codes[i]);
      for (let s = 0; s < matchingSheets.length; s++) {
        const rows = getRows(matchingSheets[s]);
        const partial = extractMetricsFromSheet(rows, mapping, skipKeys, rawTracker);
        let allDone = true;
        for (let k = 0; k < keys.length; k++) {
          const key = keys[k];
          if (skipKeys && skipKeys.has(key)) continue;
          if (result[key] === null && partial[key] !== null) {
            result[key] = partial[key];
          }
          if (result[key] === null) allDone = false;
        }
        if (allDone) return result;
      }
    }
    return result;
  }

  function findFirstValueByLabels(rows, labels, explicitValueCol, exactOnly) {
    const normalizedLabels = labels.map((l) => normalizeText(l));
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      for (let c = 0; c < row.length; c++) {
        const cell = row[c];
        if (typeof cell !== 'string') continue;
        const text = normalizeText(cell);
        if (!text) continue;
        let matched = false;
        if (exactOnly) {
          matched = normalizedLabels.includes(text);
        } else {
          for (let i = 0; i < normalizedLabels.length; i++) {
            if (text === normalizedLabels[i] || text.includes(normalizedLabels[i])) {
              matched = true;
              break;
            }
          }
        }
        if (!matched) continue;
        const { value } = readNumericAtCell(row, c, explicitValueCol);
        if (value !== null) return value;
      }
    }
    return null;
  }

  function sumFirstByExactLabels(rows, labels, explicitValueCol) {
    const normalizedLabels = labels.map((l) => normalizeText(l));
    const matchedValues = new Map();
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      for (let c = 0; c < row.length; c++) {
        const cell = row[c];
        if (typeof cell !== 'string') continue;
        const text = normalizeText(cell);
        if (!text || !normalizedLabels.includes(text) || matchedValues.has(text)) continue;
        const { value } = readNumericAtCell(row, c, explicitValueCol);
        if (value !== null) matchedValues.set(text, value);
      }
    }
    if (matchedValues.size === 0) return null;
    let sum = 0;
    matchedValues.forEach((v) => {
      sum += v;
    });
    return sum;
  }

  function sumRowsByPrefixes(rows, prefixes, explicitValueCol) {
    const normPrefixes = prefixes.map((p) => normalizeText(p));
    let total = 0;
    let foundAny = false;
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      const colA = typeof row[0] === 'string' ? normalizeText(row[0]) : '';
      if (!colA) continue;
      if (normPrefixes.some((p) => colA.startsWith(p))) {
        const { value } = readNumericAtCell(row, 0, explicitValueCol);
        if (value !== null && value !== 0) {
          total += value;
          foundAny = true;
        }
      }
    }
    return foundAny ? total : null;
  }

  function calculateSumFromPrefixes(sheetNames, getRows, codes, prefixes) {
    const normPrefixes = prefixes.map((p) => normalizeText(p));
    for (let i = 0; i < codes.length; i++) {
      const matchingSheets = findSheetsByCode(sheetNames, codes[i]);
      for (let s = 0; s < matchingSheets.length; s++) {
        const rows = getRows(matchingSheets[s]);
        let total = 0;
        let foundAny = false;
        for (let r = 0; r < rows.length; r++) {
          const row = rows[r];
          if (!Array.isArray(row)) continue;
          for (let c = 0; c < Math.min(row.length, 2); c++) {
            const cell = row[c];
            if (typeof cell !== 'string') continue;
            const text = normalizeText(cell);
            if (!text) continue;
            if (normPrefixes.some((p) => text.startsWith(p))) {
              const { value } = readNumericAtCell(row, c, null);
              if (value !== null && value !== 0) {
                total += value;
                foundAny = true;
              }
              break;
            }
          }
        }
        if (foundAny) return total;
      }
    }
    return null;
  }

  function extractExactMetricWithRaw(rows, labels, explicitValueCol) {
    const normLabels = labels.map((l) => normalizeText(l));
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      for (let c = 0; c < row.length; c++) {
        const cell = row[c];
        if (typeof cell !== 'string') continue;
        const text = normalizeText(cell);
        if (!normLabels.includes(text)) continue;
        const { value, raw } = readNumericAtCell(row, c, explicitValueCol);
        if (value !== null) return { value, raw, label: text };
      }
    }
    return { value: null, raw: null, label: null };
  }

  function extractExactMetricFromSheet(rows, labels, explicitValueCol) {
    return extractExactMetricWithRaw(rows, labels, explicitValueCol).value;
  }

  function extractEpsComponent(rows, labels, requiredKeyword) {
    const exact = extractExactMetricWithRaw(rows, labels, null);
    if (exact.value !== null) return exact;
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      for (let c = 0; c < row.length; c++) {
        const cell = row[c];
        if (typeof cell !== 'string') continue;
        const text = normalizeText(cell);
        if (!text) continue;
        if (
          text.includes('per saham dasar') &&
          text.includes(requiredKeyword) &&
          !text.includes('dilusian') &&
          !text.includes('diluted')
        ) {
          const { value, raw } = readNumericAtCell(row, c, null);
          if (value !== null) return { value, raw, label: text };
        }
      }
    }
    return { value: null, raw: null, label: null };
  }

  function extractOmniSectorRevenueFromRows(rows, sectorPrefix, explicitValueCol) {
    const nonFinPrimary = [
      'penjualan dan pendapatan usaha',
      'pendapatan usaha',
      'pendapatan neto',
      'penjualan neto'
    ];

    if (sectorPrefix === '4') {
      const bankExact = extractExactMetricWithRaw(rows, C.FINANCIAL_REVENUE_TAXONOMY.banking, explicitValueCol);
      const shariaVal = extractExactMetricFromSheet(rows, C.FINANCIAL_REVENUE_TAXONOMY.sharia, explicitValueCol);
      const bankHit =
        bankExact.value !== null
          ? bankExact.value
          : findFirstValueByLabels(rows, C.FINANCIAL_REVENUE_TAXONOMY.banking, explicitValueCol, false);
      const bankAlreadyCombined = Boolean(bankExact.label && bankExact.label.includes('syariah'));
      const shariaHit = bankAlreadyCombined
        ? null
        : shariaVal !== null
          ? shariaVal
          : findFirstValueByLabels(rows, C.FINANCIAL_REVENUE_TAXONOMY.sharia, explicitValueCol, false);

      const insVal =
        extractExactMetricFromSheet(rows, C.FINANCIAL_REVENUE_TAXONOMY.insurance, explicitValueCol) ??
        findFirstValueByLabels(rows, C.FINANCIAL_REVENUE_TAXONOMY.insurance, explicitValueCol, false);
      const insInvVal =
        extractExactMetricFromSheet(rows, C.FINANCIAL_REVENUE_TAXONOMY.insurance_invest, explicitValueCol) ??
        findFirstValueByLabels(rows, C.FINANCIAL_REVENUE_TAXONOMY.insurance_invest, explicitValueCol, false);

      let multiSum = sumRowsByPrefixes(rows, C.MULTIFINANCE_PREFIXES, explicitValueCol);
      if (multiSum === null) {
        multiSum = findFirstValueByLabels(rows, C.FINANCIAL_REVENUE_TAXONOMY.multifinance, explicitValueCol, false);
      }

      const secHits = C.SECURITIES_GROUPS.map(
        (group) =>
          extractExactMetricFromSheet(rows, group, explicitValueCol) ??
          findFirstValueByLabels(rows, group, explicitValueCol, false)
      );
      const hasSecurities = secHits.some((v) => v !== null);

      if (bankHit !== null || shariaHit !== null) {
        return {
          value: (bankHit || 0) + (shariaHit || 0),
          note: 'pendapatan bunga dan syariah (proxy sektor keuangan)'
        };
      }
      if (insVal !== null) {
        return {
          value: insVal + (insInvVal || 0),
          note: 'pendapatan premi dan investasi (proxy asuransi)'
        };
      }
      if (multiSum !== null) {
        return {
          value: multiSum,
          note: 'akumulasi pendapatan pembiayaan (proxy multifinance)'
        };
      }
      if (hasSecurities) {
        return {
          value: secHits.reduce((acc, v) => acc + (v || 0), 0),
          note: 'akumulasi pendapatan komisi, penjamin emisi, dan manajer investasi'
        };
      }
      if (insInvVal !== null) {
        return { value: insInvVal, note: 'pendapatan investasi' };
      }
      const finOpFallback = extractExactMetricFromSheet(
        rows,
        ['jumlah pendapatan operasional', 'pendapatan operasional', 'pendapatan usaha'],
        explicitValueCol
      );
      if (finOpFallback !== null) {
        return { value: finOpFallback, note: 'pendapatan operasional (proxy sektor keuangan)' };
      }
      return { value: null, note: null };
    }

    if (sectorPrefix === '7') {
      const sewa =
        extractExactMetricFromSheet(rows, C.DIRE_REVENUE_TAXONOMY.sewa, explicitValueCol) ??
        findFirstValueByLabels(rows, C.DIRE_REVENUE_TAXONOMY.sewa, explicitValueCol, false);
      const dividen =
        extractExactMetricFromSheet(rows, C.DIRE_REVENUE_TAXONOMY.dividen, explicitValueCol) ??
        findFirstValueByLabels(rows, C.DIRE_REVENUE_TAXONOMY.dividen, explicitValueCol, false);
      const bunga =
        extractExactMetricFromSheet(rows, C.DIRE_REVENUE_TAXONOMY.bunga, explicitValueCol) ??
        findFirstValueByLabels(rows, C.DIRE_REVENUE_TAXONOMY.bunga, explicitValueCol, false);
      if (sewa !== null || dividen !== null || bunga !== null) {
        return {
          value: (sewa || 0) + (dividen || 0) + (bunga || 0),
          note: 'akumulasi pendapatan sewa, dividen, dan bunga (DIRE/KIK)'
        };
      }
      return { value: null, note: null };
    }

    const primaryVal = extractExactMetricFromSheet(rows, nonFinPrimary, explicitValueCol);
    if (primaryVal !== null) return { value: primaryVal, note: null };

    // Fuzzy/substring primary check excluding dividend/interest so Holding Tier 2 sum is preserved.
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      for (let c = 0; c < row.length; c++) {
        if (typeof row[c] !== 'string') continue;
        const text = normalizeText(row[c]);
        if (!text) continue;
        if (
          text.includes('penjualan dan pendapatan usaha') ||
          text.includes('pendapatan neto') ||
          text.includes('penjualan neto')
        ) {
          const { value } = readNumericAtCell(row, c, explicitValueCol);
          if (value !== null) return { value, note: null };
        }
      }
    }

    // Tier 1 fallback: exact match only so "Pendapatan dividen" cannot preempt Tier 2 Holding SUM.
    const tier1 = findFirstValueByLabels(rows, C.NON_FINANCIAL_REVENUE_FALLBACK, explicitValueCol, true);
    if (tier1 !== null) return { value: tier1, note: null };

    // Tier 2 fallback (Holding / Investment): sum all matching investment & dividend rows.
    const tier2 = sumFirstByExactLabels(rows, C.HOLDING_REVENUE_FALLBACK, explicitValueCol);
    if (tier2 !== null) {
      return { value: tier2, note: 'akumulasi keuntungan/kerugian investasi dan dividen (holding)' };
    }

    return { value: null, note: null };
  }

  function extractBankingCash(sheetNames, getRows, cfCodes) {
    for (let i = 0; i < cfCodes.length; i++) {
      const sheets = findSheetsByCode(sheetNames, cfCodes[i]);
      for (let s = 0; s < sheets.length; s++) {
        const rows = getRows(sheets[s]);
        const val =
          extractExactMetricFromSheet(rows, C.BANKING_CASH_TARGETS, null) ??
          findFirstValueByLabels(rows, C.BANKING_CASH_TARGETS, null, false);
        if (val !== null) return val;
      }
    }
    return null;
  }

  function scanBottomShares(sheetNames, getRows, bsCodes) {
    for (let i = 0; i < bsCodes.length; i++) {
      const sheets = findSheetsByCode(sheetNames, bsCodes[i]);
      for (let s = 0; s < sheets.length; s++) {
        const rows = getRows(sheets[s]);
        const start = Math.max(0, rows.length - 80);
        for (let r = rows.length - 1; r >= start; r--) {
          const row = rows[r];
          if (!Array.isArray(row)) continue;
          for (let c = 0; c < row.length; c++) {
            if (typeof row[c] !== 'string') continue;
            const text = normalizeText(row[c]);
            if (!text || text.includes('modal saham')) continue;
            if (
              text.includes('lembar saham beredar') ||
              text.includes('jumlah saham beredar') ||
              text === 'saham beredar'
            ) {
              const { value } = readNumericAtCell(row, c, null);
              if (value !== null && value > 0) return value;
            }
          }
        }
      }
    }
    return null;
  }

  function hasExactLabelInSheet(rows, labels) {
    const normLabels = labels.map((l) => normalizeText(l));
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      for (let c = 0; c < row.length; c++) {
        if (typeof row[c] !== 'string') continue;
        const text = normalizeText(row[c]);
        if (normLabels.includes(text)) return true;
      }
    }
    return false;
  }

  const EXPENSE_LINE_START_REGEX =
    /^(beban|biaya|pengeluaran|penyusutan|amortisasi|imbalan|gaji|upah)\b/i;
  const REVENUE_INCOME_POLARITY_REGEX =
    /\b(pendapatan|penjualan|penghasilan|keuntungan|laba|revenue|income|gain)\b/i;

  function isExpenseMetric(metric) {
    const norm = normalizeText(metric);
    return (
      norm.startsWith('beban ') ||
      norm.startsWith('biaya ') ||
      norm.includes('beban penjualan') ||
      norm.includes('beban umum') ||
      norm.includes('beban keuangan')
    );
  }

  function isCompatibleNatureCandidate(metric, normalizedLabel) {
    if (!normalizedLabel) return false;
    if (isExpenseMetric(metric)) {
      if (EXPENSE_LINE_START_REGEX.test(normalizedLabel)) return true;
      if (REVENUE_INCOME_POLARITY_REGEX.test(normalizedLabel)) return false;
    }
    return true;
  }

  function findClosestNatureRow(rows, keywords, multiplier, metric) {
    let best = null;
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      const label = typeof row[0] === 'string' ? row[0].trim() : '';
      if (!label) continue;
      const norm = normalizeText(label);
      if (metric && !isCompatibleNatureCandidate(metric, norm)) continue;
      if (keywords.some((kw) => norm.includes(kw))) {
        const { value } = readNumericAtCell(row, 0, null);
        if (value !== null && value !== 0) {
          const score = keywords.filter((kw) => norm.includes(kw)).length;
          if (!best || score > best.score) {
            best = { label, value: value * multiplier, score };
          }
        }
      }
    }
    return best;
  }

  function getMetricPresenceLabels(metric, sectorPrefix) {
    if (metric === C.REVENUE_PY_KEY) {
      if (sectorPrefix === '4') {
        return [
          ...C.FINANCIAL_REVENUE_TAXONOMY.banking,
          ...C.FINANCIAL_REVENUE_TAXONOMY.sharia,
          ...C.FINANCIAL_REVENUE_TAXONOMY.insurance,
          ...C.FINANCIAL_REVENUE_TAXONOMY.insurance_invest,
          ...C.FINANCIAL_REVENUE_TAXONOMY.multifinance,
          ...C.FINANCIAL_REVENUE_TAXONOMY.securities,
          'jumlah pendapatan operasional',
          'pendapatan operasional',
          'pendapatan usaha'
        ];
      }
      if (sectorPrefix === '7') {
        return [
          ...C.DIRE_REVENUE_TAXONOMY.sewa,
          ...C.DIRE_REVENUE_TAXONOMY.dividen,
          ...C.DIRE_REVENUE_TAXONOMY.bunga
        ];
      }
      return [
        ...(C.INCOME_STATEMENT_MAPPING[C.REVENUE_KEY] || []),
        ...C.NON_FINANCIAL_REVENUE_FALLBACK,
        ...C.HOLDING_REVENUE_FALLBACK
      ];
    }
    if (C.INCOME_STATEMENT_MAPPING[metric]) {
      return [...C.INCOME_STATEMENT_MAPPING[metric], metric];
    }
    if (C.CASH_FLOW_MAPPING[metric]) {
      return [...C.CASH_FLOW_MAPPING[metric], metric];
    }
    if (C.BALANCE_SHEET_MAPPING[metric]) {
      return [...C.BALANCE_SHEET_MAPPING[metric], metric];
    }
    return [metric];
  }

  function hasMetricLabelInRowsList(metric, rowsList, sectorPrefix) {
    if (!Array.isArray(rowsList) || rowsList.length === 0) return false;
    const labels = getMetricPresenceLabels(metric, sectorPrefix);
    const matchKey = metric === C.REVENUE_PY_KEY ? C.REVENUE_KEY : metric;
    for (let s = 0; s < rowsList.length; s++) {
      const rows = rowsList[s];
      if (!Array.isArray(rows) || rows.length === 0) continue;
      if (hasExactLabelInSheet(rows, labels)) return true;
      for (let r = 0; r < rows.length; r++) {
        const row = rows[r];
        if (!Array.isArray(row)) continue;
        for (let c = 0; c < row.length; c++) {
          if (typeof row[c] !== 'string') continue;
          const norm = normalizeText(row[c]);
          if (!norm) continue;
          if (isTargetMatch(matchKey, labels, norm)) return true;
        }
      }
    }
    return false;
  }

  function inspectEquityDividends(eqRows, multiplier) {
    if (!eqRows || eqRows.length < 5) {
      return { divParent: 0, divNci: 0, foundLabel: false };
    }
    const headerRow = eqRows[3] || [];
    let parentCol = -1;
    let nciCol = -1;
    for (let c = 0; c < headerRow.length; c++) {
      const h = normalizeText(headerRow[c]);
      if (!h) continue;
      if (parentCol === -1 && C.EQUITY_PARENT_HEADERS.some((kw) => h.includes(kw))) {
        parentCol = c;
      }
      if (nciCol === -1 && C.EQUITY_NCI_HEADERS.some((kw) => h.includes(kw))) {
        nciCol = c;
      }
    }

    let divParent = 0;
    let divNci = 0;
    let foundLabel = false;
    for (let r = 4; r < eqRows.length; r++) {
      const row = eqRows[r];
      if (!Array.isArray(row)) continue;
      const label = typeof row[0] === 'string' ? normalizeText(row[0]) : '';
      if (!label) continue;
      if (C.EQUITY_DIVIDEND_KEYWORDS.some((kw) => label.includes(kw))) {
        foundLabel = true;
        if (parentCol >= 0) {
          const pv = parseCellNumber(row[parentCol]);
          if (pv !== null && pv !== 0) divParent += Math.abs(pv) * multiplier;
        }
        if (nciCol >= 0) {
          const nv = parseCellNumber(row[nciCol]);
          if (nv !== null && nv !== 0) divNci += Math.abs(nv) * multiplier;
        }
      }
    }
    return { divParent, divNci, foundLabel };
  }

  function formatIdNumber(val, maxFrac) {
    return new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: 0,
      maximumFractionDigits: maxFrac
    }).format(val);
  }

  function fmtCurr(val, mataUang) {
    if (val === null || val === undefined || typeof val !== 'number' || !Number.isFinite(val)) {
      return 'nihil';
    }
    const absVal = Math.abs(val);
    const upperCurr = String(mataUang || 'IDR').toUpperCase();
    const prefix = upperCurr.includes('USD') || upperCurr.includes('DOLLAR') ? 'US$' : 'Rp';
    const sign = val < 0 ? '-' : '';
    if (absVal >= 1e12) {
      return `${sign}${prefix}${formatIdNumber(absVal / 1e12, 1)} triliun`;
    }
    if (absVal >= 1e9) {
      return `${sign}${prefix}${formatIdNumber(absVal / 1e9, 1)} miliar`;
    }
    if (absVal >= 1e6) {
      return `${sign}${prefix}${formatIdNumber(absVal / 1e6, 1)} juta`;
    }
    return `${sign}${prefix}${formatIdNumber(absVal, 0)}`;
  }

  function sanitizeExplanation(text) {
    let clean = String(text || '');
    const replacements = [
      [/\bxbrl\b/gi, 'laporan'],
      [/\bsheet\b/gi, 'bagian'],
      [/\btemplate\b/gi, 'format'],
      [/\bekstraktor\b/gi, 'aplikasi'],
      [/\bbaris\b/gi, 'pos'],
      [/\b0,0\b/g, 'nihil'],
      [/\bby nature\b/gi, 'menurut sifat'],
      [/\bby function\b/gi, 'menurut fungsi'],
      [/\bbuyback\b/gi, 'pembelian kembali']
    ];
    for (let i = 0; i < replacements.length; i++) {
      clean = clean.replace(replacements[i][0], replacements[i][1]);
    }
    return clean.replace(/\s+/g, ' ').trim();
  }

  function buildNaReason(metric, ctx) {
    const {
      sectorPrefix,
      isByNature,
      activeIsRows,
      primaryBsRows,
      bsRowsList,
      isRowsList,
      cfRowsList,
      normalized,
      capexNetValue,
      mataUang,
      periode,
      equityDiv,
      shareGalatPersen,
      ticker
    } = ctx;

    // R1: Sektor 4* (Perbankan / Keuangan)
    if (sectorPrefix === '4') {
      if (C.BANKING_NA_METRICS.includes(metric)) {
        return {
          jenisAlasan: 'Tidak berlaku untuk jenis usaha ini',
          penjelasan: sanitizeExplanation(
            `Emiten sektor keuangan tidak menyajikan pos ${metric} dalam format pelaporan industri keuangan.`
          )
        };
      }
      if (metric === 'Pinjaman bank jangka panjang') {
        return {
          jenisAlasan: 'Tidak berlaku untuk jenis usaha ini',
          penjelasan: sanitizeExplanation(
            'Laporan keuangan sektor keuangan tidak memisahkan pinjaman bank menurut jatuh tempo (jangka pendek dibandingkan jangka panjang).'
          )
        };
      }
      if (metric === 'Penerimaan kas dari pelanggan') {
        return {
          jenisAlasan: 'Disajikan dengan cara berbeda',
          penjelasan: sanitizeExplanation(
            `Emiten sektor keuangan menyajikan arus kas operasi berdasarkan penerimaan bunga, provisi, dan arus dana nasabah, bukan penerimaan dari pelanggan.`
          )
        };
      }
      if (metric === C.CAPEX_KEY) {
        const netText =
          typeof capexNetValue === 'number' ? fmtCurr(capexNetValue, mataUang) : 'nihil';
        return {
          jenisAlasan: 'Disajikan dengan cara berbeda',
          penjelasan: sanitizeExplanation(
            `Emiten sektor keuangan menyajikan aktivitas aset tetap secara neto (penerimaan dari penjualan atau perolehan aset tetap sebesar ${netText}), sehingga tidak dilaporkan sebagai pembayaran perolehan terpisah.`
          )
        };
      }
      if (metric === 'Keuntungan (kerugian) selisih kurs mata uang asing') {
        return {
          jenisAlasan: 'Tidak dilaporkan terpisah oleh emiten',
          penjelasan: sanitizeExplanation(
            `Emiten tidak memisahkan keuntungan atau kerugian selisih kurs mata uang asing pada laporan laba rugi ${periode}.`
          )
        };
      }
    }

    // R3: Penyajian laba rugi menurut sifat (By-Nature)
    if (isByNature && C.BY_NATURE_FUNCTION_METRICS.includes(metric)) {
      const labels = [
        ...(C.INCOME_STATEMENT_MAPPING[metric] || []),
        metric
      ];
      if (!hasExactLabelInSheet(activeIsRows, labels)) {
        const citeKeywords = C.BY_NATURE_CITE_KEYWORDS[metric];
        let detail = '';
        if (citeKeywords) {
          const hit = findClosestNatureRow(activeIsRows, citeKeywords, ctx.multiplier, metric);
          if (hit) {
            detail = ` Pos terdekat yang dilaporkan adalah "${hit.label}" sebesar ${fmtCurr(hit.value, mataUang)}.`;
          }
        }
        return {
          jenisAlasan: 'Disajikan dengan cara berbeda',
          penjelasan: sanitizeExplanation(
            `Laporan laba rugi ${periode} disusun berdasarkan sifat beban sehingga pos ${metric} tidak disajikan tersendiri.${detail}`
          )
        };
      }
    }

    // R4: Pos laba rugi (termasuk pendapatan periode pembanding) ada di laporan tetapi nilainya kosong
    if (metric === C.REVENUE_PY_KEY || C.INCOME_STATEMENT_MAPPING[metric]) {
      const targetIsList = isRowsList && isRowsList.length > 0 ? isRowsList : [activeIsRows];
      if (hasMetricLabelInRowsList(metric, targetIsList, sectorPrefix)) {
        const periodPhrase =
          metric === C.REVENUE_PY_KEY
            ? `periode pembanding untuk ${periode}`
            : periode;
        return {
          jenisAlasan: 'Pos ada tetapi kosong pada periode berjalan',
          penjelasan: sanitizeExplanation(
            `Pos ${metric} tercantum pada laporan laba rugi, tetapi nilainya kosong pada ${periodPhrase}.`
          )
        };
      }
    }

    // R5: Laba (rugi) usaha untuk non-bank
    if (metric === C.OPERATING_PROFIT_KEY && sectorPrefix !== '4') {
      return {
        jenisAlasan: 'Tidak tersedia dalam format laporan',
        penjelasan: sanitizeExplanation(
          `Emiten tidak menyajikan subtotal ${metric} dalam format laporan laba rugi ${periode}.`
        )
      };
    }

    // R6: Pos neraca tertentu ada labelnya namun kosong
    if (C.R6_BALANCE_SHEET_METRICS.includes(metric)) {
      const labels = [...(C.BALANCE_SHEET_MAPPING[metric] || []), metric];
      if (hasExactLabelInSheet(primaryBsRows, labels)) {
        return {
          jenisAlasan: 'Tidak ada saldo pada akhir periode',
          penjelasan: sanitizeExplanation(
            `Pos ${metric} tercantum pada posisi keuangan namun tidak memiliki saldo pada akhir ${periode}.`
          )
        };
      }
    }

    // R7: Pembayaran dividen
    if (metric === C.DIVIDEND_KEY) {
      let msg = `Tidak ada catatan pembayaran dividen kas pada laporan arus kas ${periode}.`;
      if (equityDiv.divParent > 0) {
        msg += ` Laporan perubahan ekuitas mencatat distribusi dividen kas kepada pemilik entitas induk sebesar ${fmtCurr(equityDiv.divParent, mataUang)}.`;
      } else if (equityDiv.divNci > 0) {
        msg += ` Laporan perubahan ekuitas mencatat distribusi dividen kas kepada kepentingan non-pengendali sebesar ${fmtCurr(equityDiv.divNci, mataUang)}.`;
      }
      return {
        jenisAlasan: 'Tidak ada transaksi pada periode ini',
        penjelasan: sanitizeExplanation(msg)
      };
    }

    // R8: Perkiraan jumlah saham beredar ditolak karena galat > 1%
    if (metric === C.SHARES_KEY && shareGalatPersen !== null && shareGalatPersen > 1.0) {
      const galatText = formatIdNumber(shareGalatPersen, 2);
      return {
        jenisAlasan: 'Perkiraan ditolak',
        penjelasan: sanitizeExplanation(
          `Jumlah saham beredar tidak dilaporkan langsung dan perkiraan dari laba bersih dibagi laba per saham ditolak karena galat sebesar ±${galatText}% melebihi batas 1%.`
        )
      };
    }

    // State B (Arus Kas): Pos arus kas ada di laporan tetapi kosong pada periode berjalan
    if (C.CASH_FLOW_MAPPING[metric]) {
      if (hasMetricLabelInRowsList(metric, cfRowsList, sectorPrefix)) {
        return {
          jenisAlasan: 'Pos ada tetapi kosong pada periode berjalan',
          penjelasan: sanitizeExplanation(
            `Pos ${metric} tercantum pada laporan arus kas, tetapi nilainya kosong pada ${periode}.`
          )
        };
      }
    }

    // State B (Neraca): Pos neraca lainnya ada di laporan tetapi kosong pada periode berjalan
    if (C.BALANCE_SHEET_MAPPING[metric]) {
      const targetBsList = bsRowsList && bsRowsList.length > 0 ? bsRowsList : [primaryBsRows];
      if (hasMetricLabelInRowsList(metric, targetBsList, sectorPrefix)) {
        return {
          jenisAlasan: 'Pos ada tetapi kosong pada periode berjalan',
          penjelasan: sanitizeExplanation(
            `Pos ${metric} tercantum pada laporan posisi keuangan, tetapi nilainya kosong pada ${periode}.`
          )
        };
      }
    }

    // State A: Pos tidak ada di laporan (label/pos tidak ditemukan pada laporan target)
    const missingMsg = sanitizeExplanation(
      `Pos ${metric} tidak ada pada laporan keuangan ${periode}.`
    );
    if (typeof console !== 'undefined' && console.info) {
      console.info(`[QA N/A LOG] ${ticker} - ${metric}: ${missingMsg}`);
    }
    return {
      jenisAlasan: 'Pos tidak ada di laporan',
      penjelasan: missingMsg
    };
  }

  function runValidations(rawMetrics, danaSyirkah, sectorPrefix, isSupportedSector, discontinuedOps) {
    const issues = [];
    const warnings = [];
    const info = [];
    const tol = 1.0;

    if (!isSupportedSector) {
      warnings.push(
        `Waspada: Sektor ${sectorPrefix} belum didukung penuh, memakai routing Umum (1)`
      );
    }

    const aset = rawMetrics['Jumlah aset'];
    const liab = rawMetrics['Jumlah liabilitas'];
    const eq = rawMetrics['Jumlah ekuitas'];
    if (aset !== null && liab !== null && eq !== null) {
      const diff = aset - (liab + eq + (danaSyirkah || 0));
      if (Math.abs(diff) > tol) {
        issues.push(
          `GAGAL (selisih Aset vs Liab+Ekuitas+Syirkah: ${formatIdNumber(diff, 2)})`
        );
      }
    }

    const al = rawMetrics['Jumlah aset lancar'];
    const atl = rawMetrics['Jumlah aset tidak lancar'];
    if (aset !== null && al !== null && atl !== null) {
      const diff = aset - (al + atl);
      if (Math.abs(diff) > tol) {
        issues.push(`GAGAL (selisih subtotal Aset: ${formatIdNumber(diff, 2)})`);
      }
    }

    const ljp = rawMetrics['Jumlah liabilitas jangka pendek'];
    const lpanjang = rawMetrics['Jumlah liabilitas jangka panjang'];
    if (liab !== null && ljp !== null && lpanjang !== null) {
      const diff = liab - (ljp + lpanjang);
      if (Math.abs(diff) > tol) {
        issues.push(`GAGAL (selisih subtotal Liabilitas: ${formatIdNumber(diff, 2)})`);
      }
    }

    const eqInduk = rawMetrics['Jumlah ekuitas yang diatribusikan kepada pemilik entitas induk'];
    const nci = rawMetrics['Kepentingan non-pengendali'];
    if (eq !== null && eqInduk !== null) {
      const diff = eq - (eqInduk + (nci || 0));
      if (Math.abs(diff) > tol) {
        issues.push(`GAGAL (selisih subtotal Ekuitas: ${formatIdNumber(diff, 2)})`);
      }
    }

    const labaBruto = rawMetrics[C.GROSS_PROFIT_KEY];
    const rev = rawMetrics[C.REVENUE_KEY];
    const cogs = rawMetrics['Beban pokok penjualan dan pendapatan'];
    if (labaBruto !== null && rev !== null && cogs !== null) {
      const d1 = Math.abs(labaBruto - (rev - cogs));
      const d2 = Math.abs(labaBruto - (rev + cogs));
      if (Math.min(d1, d2) > tol) {
        issues.push(`GAGAL (selisih subtotal Laba Bruto: ${formatIdNumber(Math.min(d1, d2), 2)})`);
      }
    }

    const laba = rawMetrics['Jumlah laba (rugi)'];
    const labaSblm = rawMetrics['Jumlah laba (rugi) sebelum pajak penghasilan'];
    const pajak = rawMetrics['Pendapatan (beban) pajak'];
    if (laba !== null && labaSblm !== null && pajak !== null) {
      const disc = typeof discontinuedOps === 'number' && Number.isFinite(discontinuedOps) ? discontinuedOps : 0;
      const d1 = Math.abs(laba - (labaSblm + pajak));
      const d2 = Math.abs(laba - (labaSblm - pajak));
      const d3 = Math.abs(laba - (labaSblm + pajak + disc));
      const d4 = Math.abs(laba - (labaSblm - pajak + disc));
      const minDiff = Math.min(d1, d2, d3, d4);
      if (minDiff > tol) {
        issues.push(`GAGAL (selisih subtotal Laba Bersih: ${formatIdNumber(minDiff, 2)})`);
      }
    }

    const akOps = rawMetrics['Jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas operasi'];
    const akInv = rawMetrics['Jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas investasi'];
    const akPen = rawMetrics['Jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas pendanaan'];
    const akKenaikan = rawMetrics['Jumlah kenaikan (penurunan) bersih kas dan setara kas'];
    if (akKenaikan !== null && akOps !== null && akInv !== null && akPen !== null) {
      const diff = akKenaikan - (akOps + akInv + akPen);
      if (Math.abs(diff) > tol) {
        issues.push(`GAGAL (selisih rekonsiliasi Arus Kas: ${formatIdNumber(diff, 2)})`);
      }
    }

    // Duplicate-column overlap check.
    for (let i = 0; i < C.DUPLICATE_OVERLAP_KEYS.length; i++) {
      for (let j = i + 1; j < C.DUPLICATE_OVERLAP_KEYS.length; j++) {
        const k1 = C.DUPLICATE_OVERLAP_KEYS[i];
        const k2 = C.DUPLICATE_OVERLAP_KEYS[j];
        const v1 = rawMetrics[k1];
        const v2 = rawMetrics[k2];
        if (v1 !== null && v2 !== null && v1 === v2 && v1 !== 0) {
          warnings.push(`Waspada: ${k1} = ${k2}`);
        }
      }
    }

    const status =
      issues.length > 0
        ? 'GAGAL'
        : warnings.length > 0
          ? 'WASPADA'
          : 'OK';

    const message =
      issues.length > 0
        ? issues.join('; ')
        : 'OK (Aset = Liabilitas + Syirkah + Ekuitas, serta uji sub-total terverifikasi)';

    return { status, message, issues, warnings, info };
  }

  function buildCatatanEmiten(ctx) {
    const notes = [];
    const {
      sectorPrefix,
      shareEstimated,
      shareGalatPersen,
      normalized,
      equityDiv,
      danaSyirkahNorm,
      mataUang,
      revenueNote,
      isSupportedSector,
      detectedPrefix
    } = ctx;

    if (!isSupportedSector) {
      notes.push(
        `Sektor ${detectedPrefix} belum didukung penuh; pengambilan data menggunakan routing sektor Umum (1).`
      );
    }

    if (shareEstimated && typeof normalized[C.SHARES_KEY] === 'number' && shareGalatPersen !== null) {
      notes.push(
        `Jumlah saham beredar adalah perkiraan (laba bersih induk dibagi laba per saham dasar) dengan galat ±${formatIdNumber(shareGalatPersen, 2)}%, bukan angka yang dilaporkan emiten.`
      );
    }

    const cashDiv = normalized[C.DIVIDEND_KEY];
    if (
      typeof cashDiv === 'number' &&
      cashDiv !== 0 &&
      equityDiv.divParent === 0 &&
      equityDiv.divNci > 0
    ) {
      notes.push(
        `Dividen yang dibayar berkaitan dengan pemegang saham non-pengendali entitas anak; laporan perubahan ekuitas tidak mencatat dividen kepada pemegang saham induk pada periode ini.`
      );
    } else if (
      (cashDiv === null || cashDiv === 0 || cashDiv === 'N/A') &&
      equityDiv.divParent > 0
    ) {
      notes.push(
        `Dividen kas sebesar ${fmtCurr(equityDiv.divParent, mataUang)} diumumkan pada periode ini, tetapi belum tampak sebagai kas keluar (nilai pembayaran dividen 0).`
      );
    }

    if (sectorPrefix === '4') {
      const parts = [
        'Proksi sektor keuangan: kas diambil dari saldo akhir arus kas',
        revenueNote ? `pendapatan memakai ${revenueNote}` : 'pendapatan memakai bunga dan syariah',
        'piutang memakai piutang nasabah atau kredit yang diberikan',
        'beban keuangan memakai beban bunga',
        'pembayaran perolehan aset tetap ditandai N/A karena disajikan neto'
      ];
      notes.push(`${parts.join('; ')}.`);
      if (danaSyirkahNorm && danaSyirkahNorm !== 0) {
        notes.push(
          `Selisih Aset dikurangi (Liabilitas + Ekuitas) setara Dana Syirkah Temporer sebesar ${fmtCurr(danaSyirkahNorm, mataUang)}.`
        );
      }
    } else if (sectorPrefix === '7' && revenueNote) {
      notes.push(`Pendapatan DIRE/KIK memakai ${revenueNote}.`);
    } else if (revenueNote) {
      notes.push(`Pendapatan memakai ${revenueNote}.`);
    }

    return notes.length > 0 ? notes.join(' ') : '-';
  }

  function extractWorkbook(wb, filename, xlsxLib) {
    const sheetNames = wb.SheetNames || [];
    const normalizedSheetMap = new Map();
    for (let i = 0; i < sheetNames.length; i++) {
      const rawName = sheetNames[i];
      const normName = normalizeSheetName(rawName);
      if (!normalizedSheetMap.has(normName)) {
        normalizedSheetMap.set(normName, rawName);
      }
    }

    const rowCache = new Map();
    const getRows = (name) => {
      if (!name) return [];
      const cacheKey = wb.Sheets[name] ? name : normalizedSheetMap.get(normalizeSheetName(name));
      if (!cacheKey) return [];
      if (!rowCache.has(cacheKey)) {
        rowCache.set(cacheKey, getSheetRows(wb, cacheKey, xlsxLib, normalizedSheetMap));
      }
      return rowCache.get(cacheKey);
    };

    try {
    const detectedPrefix = detectSectorPrefix(sheetNames);
    const isSupportedSector = C.SUPPORTED_SECTOR_PREFIXES.includes(detectedPrefix);
    const sectorPrefix = isSupportedSector ? detectedPrefix : '1';
    const routing = C.SECTOR_ROUTING[sectorPrefix];

    const ticker = extractTickerSymbol(wb, sheetNames, getRows);
    const companyName = extractCompanyName(wb, sheetNames, getRows);
    const dei = extractDeiMetadata(sheetNames, getRows, filename);
    const isDetect = detectActiveIncomeStatement(sheetNames, getRows);

    // Strictly scope Income Statement extraction to IS sheet codes (never Balance Sheet / Equity).
    const activeIsNorm = isDetect.activeIsSheet ? normalizeSheetName(isDetect.activeIsSheet) : null;
    const isCodeCandidates = activeIsNorm
      ? [activeIsNorm, ...routing.is.filter((c) => !activeIsNorm.includes(normalizeSheetName(c)))]
      : routing.is;
    const isCodes = isCodeCandidates.filter((c) =>
      /(311000|321000|312000|322000)/.test(normalizeSheetName(c))
    );

    const rawTracker = {};
    const bsMetrics = extractMetricsFromRoutedSheets(
      sheetNames,
      getRows,
      routing.bs,
      C.BALANCE_SHEET_MAPPING,
      null,
      rawTracker
    );

    // Always resolve REVENUE_KEY through the Omni-Sector engine so Holding/Financial/DIRE rules apply cleanly.
    const isSkipKeys = new Set([C.REVENUE_KEY]);

    const isMetrics = extractMetricsFromRoutedSheets(
      sheetNames,
      getRows,
      isCodes,
      C.INCOME_STATEMENT_MAPPING,
      isSkipKeys,
      rawTracker
    );

    const cfMetrics = extractMetricsFromRoutedSheets(
      sheetNames,
      getRows,
      routing.cf,
      C.CASH_FLOW_MAPPING,
      null,
      rawTracker
    );

    const rawMetrics = Object.assign({}, bsMetrics, isMetrics, cfMetrics);
    const infoFlags = [];

    // Resolve primary Balance Sheet and active Income Statement rows.
    let primaryBsRows = [];
    for (let i = 0; i < routing.bs.length; i++) {
      const sheet = getFirstSheetByCode(sheetNames, routing.bs[i]);
      if (sheet) {
        primaryBsRows = getRows(sheet);
        break;
      }
    }

    let activeIsSheetName = isDetect.activeIsSheet;
    if (!activeIsSheetName) {
      for (let i = 0; i < routing.is.length; i++) {
        const sheet = getFirstSheetByCode(sheetNames, routing.is[i]);
        if (sheet) {
          activeIsSheetName = sheet;
          break;
        }
      }
    }
    let activeIsRows = getRows(activeIsSheetName);
    let eqRows = getRows(isDetect.eqSheet);

    // Prefix-sum parent aggregations.
    if (!rawMetrics['Bagian lancar atas liabilitas jangka panjang']) {
      const curLt = calculateSumFromPrefixes(
        sheetNames,
        getRows,
        routing.bs,
        C.PREFIX_SUM_RULES.currentLongTermFallback
      );
      if (curLt !== null) rawMetrics['Bagian lancar atas liabilitas jangka panjang'] = curLt;
    }

    if (!rawMetrics['Jumlah saldo laba']) {
      const retained = calculateSumFromPrefixes(
        sheetNames,
        getRows,
        routing.bs,
        C.PREFIX_SUM_RULES.retainedEarningsFallback
      );
      if (retained !== null) rawMetrics['Jumlah saldo laba'] = retained;
    }

    const intangibleSum = calculateSumFromPrefixes(
      sheetNames,
      getRows,
      routing.bs,
      C.PREFIX_SUM_RULES.intangibleOverride
    );
    if (intangibleSum !== null) rawMetrics['Aset takberwujud'] = intangibleSum;

    const bondsSum = calculateSumFromPrefixes(
      sheetNames,
      getRows,
      routing.bs,
      C.PREFIX_SUM_RULES.bondsOverride
    );
    if (bondsSum !== null) rawMetrics['Utang obligasi'] = bondsSum;

    let danaSyirkah = 0;
    if (sectorPrefix === '4') {
      const syirkahSum = calculateSumFromPrefixes(
        sheetNames,
        getRows,
        routing.bs,
        C.PREFIX_SUM_RULES.danaSyirkah
      );
      if (syirkahSum !== null) danaSyirkah = syirkahSum;
    }

    // Bottom-of-BS share scan if primary match failed.
    if (rawMetrics[C.SHARES_KEY] === null) {
      const bottomShares = scanBottomShares(sheetNames, getRows, routing.bs);
      if (bottomShares !== null) rawMetrics[C.SHARES_KEY] = bottomShares;
    }

    // Omni-sector revenue (current period + PriorYearDuration), falling back across all IS sheets.
    let revenueNote = null;
    const isSheetCandidates = [];
    if (activeIsSheetName) isSheetCandidates.push(activeIsSheetName);
    for (let i = 0; i < isCodes.length; i++) {
      const matches = findSheetsByCode(sheetNames, isCodes[i]);
      for (let s = 0; s < matches.length; s++) {
        if (!isSheetCandidates.includes(matches[s])) isSheetCandidates.push(matches[s]);
      }
    }

    if (sectorPrefix === '4' || sectorPrefix === '7' || rawMetrics[C.REVENUE_KEY] === null) {
      for (let i = 0; i < isSheetCandidates.length; i++) {
        const candidateRows = getRows(isSheetCandidates[i]);
        const revHit = extractOmniSectorRevenueFromRows(candidateRows, sectorPrefix, null);
        if (revHit.value !== null) {
          rawMetrics[C.REVENUE_KEY] = revHit.value;
          revenueNote = revHit.note;
          break;
        }
      }
    }

    rawMetrics[C.REVENUE_PY_KEY] = null;
    for (let i = 0; i < isSheetCandidates.length; i++) {
      const candidateRows = getRows(isSheetCandidates[i]);
      const pyCol = detectPriorYearColumn(candidateRows);
      const revPyHit = extractOmniSectorRevenueFromRows(candidateRows, sectorPrefix, pyCol);
      if (revPyHit.value !== null) {
        rawMetrics[C.REVENUE_PY_KEY] = revPyHit.value;
        break;
      }
    }

    // Banking 4* overrides: ending cash from CF, CapEx N/A, null gross profit.
    // Explicit source zeros (e.g. Beban penjualan = 0, Selisih kurs = 0) are preserved as numeric 0.
    let capexNetValue = null;
    if (sectorPrefix === '4') {
      const bankCash = extractBankingCash(sheetNames, getRows, routing.cf);
      if (bankCash !== null) rawMetrics[C.CASH_KEY] = bankCash;

      rawMetrics[C.GROSS_PROFIT_KEY] = null;

      for (let i = 0; i < routing.cf.length; i++) {
        const cfSheet = getFirstSheetByCode(sheetNames, routing.cf[i]);
        if (!cfSheet) continue;
        const cfRows = getRows(cfSheet);
        const netCapex =
          extractExactMetricFromSheet(cfRows, C.BANKING_CAPEX_NET_LABELS, null) ??
          findFirstValueByLabels(cfRows, C.BANKING_CAPEX_NET_LABELS, null, false);
        if (netCapex !== null) {
          capexNetValue = netCapex * dei.multiplier;
          break;
        }
      }
      rawMetrics[C.CAPEX_KEY] = null;
    }

    // By-Nature gross profit must remain null (never back-calculated).
    if (isDetect.isByNature) {
      rawMetrics[C.GROSS_PROFIT_KEY] = null;
    }

    // Prioritize exact total 'Jumlah laba (rugi)' row over any earlier subtotal/variant.
    for (let i = 0; i < isSheetCandidates.length; i++) {
      const exactTotalProfit = extractExactMetricFromSheet(
        getRows(isSheetCandidates[i]),
        ['jumlah laba (rugi)'],
        null
      );
      if (exactTotalProfit !== null) {
        rawMetrics['Jumlah laba (rugi)'] = exactTotalProfit;
        break;
      }
    }

    // Extract discontinued operations profit/loss if present for net-income subtotal reconciliation.
    let discontinuedOpsProfit = null;
    for (let i = 0; i < isSheetCandidates.length; i++) {
      const discVal = extractExactMetricFromSheet(
        getRows(isSheetCandidates[i]),
        C.DISCONTINUED_OPS_PROFIT_LABELS,
        null
      );
      if (discVal !== null) {
        discontinuedOpsProfit = discVal;
        break;
      }
    }

    // Run accounting identity & subtotal validations on raw pre-normalized values.
    const validation = runValidations(
      rawMetrics,
      danaSyirkah,
      detectedPrefix,
      isSupportedSector,
      discontinuedOpsProfit
    );

    // Apply ABS sign convention on CapEx and Dividend outflow metrics.
    for (let i = 0; i < C.ABS_POSITIVE_METRICS.length; i++) {
      const k = C.ABS_POSITIVE_METRICS[i];
      const v = rawMetrics[k];
      if (typeof v === 'number' && v < 0) {
        rawMetrics[k] = Math.abs(v);
        infoFlags.push(`${k} bernilai negatif di sumber, diubah menjadi positif`);
      }
    }

    // EPS scaling sanity check & estimated share count fallback.
    // Convert unit-scaled EPS (e.g. TLKM 4.39e-8 on billions sheet -> 43.9) BEFORE rounding.
    // Preserve genuinely small USD decimals (e.g. 0.015 on thousands sheet).
    // Include discontinued operations EPS in effectiveEPS when estimating implied shares (Y3).
    let epsContinuingHit = { value: null, raw: null, label: null };
    let epsDiscontinuedHit = { value: null, raw: null, label: null };
    for (let i = 0; i < isSheetCandidates.length; i++) {
      const candidateRows = getRows(isSheetCandidates[i]);
      if (epsContinuingHit.value === null) {
        epsContinuingHit = extractEpsComponent(candidateRows, C.EPS_CONTINUING_LABELS, 'dilanjutkan');
      }
      if (epsDiscontinuedHit.value === null) {
        epsDiscontinuedHit = extractEpsComponent(candidateRows, C.EPS_DISCONTINUED_LABELS, 'dihentikan');
      }
      if (epsContinuingHit.value !== null && epsDiscontinuedHit.value !== null) break;
    }

    let eps = rawMetrics[C.EPS_KEY];
    let epsContinuing = epsContinuingHit.value !== null ? epsContinuingHit.value : eps;
    const epsContinuingRaw =
      epsContinuingHit.value !== null
        ? epsContinuingHit.raw
        : (rawTracker[C.EPS_KEY] ?? rawMetrics[C.EPS_KEY]);
    let epsDiscontinued = epsDiscontinuedHit.value !== null ? epsDiscontinuedHit.value : 0;
    const epsDiscontinuedRaw = epsDiscontinuedHit.value !== null ? epsDiscontinuedHit.raw : null;

    let effectiveEps =
      typeof epsContinuing === 'number'
        ? epsContinuing + (typeof epsDiscontinued === 'number' ? epsDiscontinued : 0)
        : epsDiscontinuedHit.value !== null
          ? epsDiscontinuedHit.value
          : null;

    const rawContDecimals = countDecimalPlaces(epsContinuingRaw);
    const rawDiscDecimals = epsDiscontinuedRaw !== null ? countDecimalPlaces(epsDiscontinuedRaw) : 0;
    let effectiveEpsDecimals =
      epsDiscontinuedRaw !== null && epsDiscontinued !== 0
        ? Math.max(rawContDecimals, rawDiscDecimals)
        : rawContDecimals;

    const labaInduk = rawMetrics[C.PROFIT_PARENT_KEY];
    const isUsd =
      String(dei.mataUang || '').toUpperCase().includes('USD') ||
      String(dei.mataUang || '').toUpperCase().includes('DOLLAR');
    let epsScaledByMultiplier = false;
    const scalingRefEps = typeof effectiveEps === 'number' && effectiveEps !== 0 ? effectiveEps : eps;

    if (typeof scalingRefEps === 'number' && scalingRefEps !== 0 && dei.multiplier > 1) {
      const inBand = (x) => x >= 100_000_000 && x <= 3_000_000_000_000;
      if (typeof labaInduk === 'number' && labaInduk !== 0) {
        const impliedShares = Math.abs((labaInduk * dei.multiplier) / scalingRefEps);
        if (!inBand(impliedShares)) {
          const scaledRef = scalingRefEps * dei.multiplier;
          const newImplied = Math.abs((labaInduk * dei.multiplier) / scaledRef);
          if (inBand(newImplied)) {
            if (typeof eps === 'number') eps = eps * dei.multiplier;
            if (typeof epsContinuing === 'number') epsContinuing = epsContinuing * dei.multiplier;
            if (typeof epsDiscontinued === 'number') epsDiscontinued = epsDiscontinued * dei.multiplier;
            if (typeof effectiveEps === 'number') effectiveEps = effectiveEps * dei.multiplier;
            epsScaledByMultiplier = true;
            infoFlags.push(`EPS disesuaikan dengan faktor pembulatan (${dei.pembulatan})`);
          } else {
            validation.warnings.push(
              `Waspada: Cek manual kewajaran EPS (Saham tersirat ${formatIdNumber(impliedShares, 0)})`
            );
            if (validation.status === 'OK') validation.status = 'WASPADA';
          }
        }
      } else if (!isUsd && Math.abs(scalingRefEps) < 1e-6) {
        if (typeof eps === 'number') eps = eps * dei.multiplier;
        if (typeof epsContinuing === 'number') epsContinuing = epsContinuing * dei.multiplier;
        if (typeof epsDiscontinued === 'number') epsDiscontinued = epsDiscontinued * dei.multiplier;
        if (typeof effectiveEps === 'number') effectiveEps = effectiveEps * dei.multiplier;
        epsScaledByMultiplier = true;
        infoFlags.push(`EPS disesuaikan dengan faktor pembulatan (${dei.pembulatan})`);
      }
    }

    if (epsScaledByMultiplier && dei.multiplier > 1) {
      const shift = Math.round(Math.log10(dei.multiplier));
      const adjCont = Math.max(0, rawContDecimals - shift);
      const adjDisc = epsDiscontinuedRaw !== null ? Math.max(0, rawDiscDecimals - shift) : 0;
      effectiveEpsDecimals =
        epsDiscontinuedRaw !== null && epsDiscontinued !== 0
          ? Math.max(adjCont, adjDisc)
          : adjCont;
    }

    if (typeof eps === 'number' && Number.isFinite(eps)) {
      if (Math.abs(eps) >= 1e-4) {
        eps = Math.round(eps * 1e6) / 1e6;
      }
      rawMetrics[C.EPS_KEY] = eps;
    }

    if (typeof effectiveEps === 'number' && Number.isFinite(effectiveEps) && Math.abs(effectiveEps) >= 1e-4) {
      effectiveEps = Math.round(effectiveEps * 1e6) / 1e6;
    }

    let shareEstimated = false;
    let shareGalatPersen = null;
    if (
      rawMetrics[C.SHARES_KEY] === null &&
      typeof effectiveEps === 'number' &&
      effectiveEps !== 0 &&
      typeof labaInduk === 'number' &&
      labaInduk !== 0
    ) {
      const netIncomeNorm = labaInduk * dei.multiplier;
      const estShares = Math.round(netIncomeNorm / effectiveEps);
      const epsHalfStep = 0.5 * Math.pow(10, -effectiveEpsDecimals);
      const galat =
        Math.round((((Math.abs(estShares) * epsHalfStep) / Math.abs(netIncomeNorm)) * 100) * 1e6) / 1e6;
      shareGalatPersen = galat;
      if (galat > 1.0) {
        rawMetrics[C.SHARES_KEY] = null;
        infoFlags.push(
          `Saham beredar N/A (Galat ${formatIdNumber(galat, 2)}% melebihi batas 1%)`
        );
      } else {
        rawMetrics[C.SHARES_KEY] = Math.abs(estShares);
        shareEstimated = true;
        infoFlags.push(
          epsDiscontinued !== 0
            ? 'Jumlah saham beredar (estimasi memakai EPS operasi dilanjutkan + dihentikan)'
            : 'Jumlah saham beredar (estimasi memakai EPS tertimbang)'
        );
      }
    }

    // Normalize monetary metrics in-place by multiplier (excluding EPS & Shares).
    const normalized = {};
    for (let i = 0; i < C.ALL_METRIC_KEYS.length; i++) {
      const key = C.ALL_METRIC_KEYS[i];
      const val = rawMetrics[key];
      if (val === null || val === undefined || !Number.isFinite(val)) {
        normalized[key] = 'N/A';
      } else if (C.EXCLUDED_FROM_NORM.has(key)) {
        normalized[key] = val;
      } else {
        normalized[key] = dei.multiplier > 1 ? val * dei.multiplier : val;
      }
    }

    const danaSyirkahNorm = danaSyirkah * dei.multiplier;
    const equityDiv = inspectEquityDividends(eqRows, dei.multiplier);

    const bsRowsList = [];
    for (let i = 0; i < routing.bs.length; i++) {
      const sheets = findSheetsByCode(sheetNames, routing.bs[i]);
      for (let s = 0; s < sheets.length; s++) {
        bsRowsList.push(getRows(sheets[s]));
      }
    }
    const isRowsList = isSheetCandidates.map((s) => getRows(s));
    const cfRowsList = [];
    for (let i = 0; i < routing.cf.length; i++) {
      const sheets = findSheetsByCode(sheetNames, routing.cf[i]);
      for (let s = 0; s < sheets.length; s++) {
        cfRowsList.push(getRows(sheets[s]));
      }
    }

    const naExplanations = {};
    const naCtx = {
      sectorPrefix,
      isByNature: isDetect.isByNature,
      activeIsRows,
      primaryBsRows,
      bsRowsList,
      isRowsList,
      cfRowsList,
      normalized,
      capexNetValue,
      mataUang: dei.mataUang,
      periode: dei.periode,
      multiplier: dei.multiplier,
      equityDiv,
      shareGalatPersen,
      ticker
    };
    for (let i = 0; i < C.ALL_METRIC_KEYS.length; i++) {
      const key = C.ALL_METRIC_KEYS[i];
      if (normalized[key] === 'N/A') {
        naExplanations[key] = buildNaReason(key, naCtx);
      }
    }

    const catatanEmiten = buildCatatanEmiten({
      sectorPrefix,
      shareEstimated,
      shareGalatPersen,
      normalized,
      equityDiv,
      danaSyirkahNorm,
      mataUang: dei.mataUang,
      revenueNote,
      isSupportedSector,
      detectedPrefix
    });

    validation.info = infoFlags;

    // Explicitly release temporary sheet row caches and references so GC reclaims RAM immediately.
    naCtx.activeIsRows = null;
    naCtx.primaryBsRows = null;
    naCtx.bsRowsList = null;
    naCtx.isRowsList = null;
    naCtx.cfRowsList = null;
    bsRowsList.length = 0;
    isRowsList.length = 0;
    cfRowsList.length = 0;
    primaryBsRows = null;
    activeIsRows = null;
    eqRows = null;
    isSheetCandidates.length = 0;
    rowCache.clear();
    normalizedSheetMap.clear();

    return {
      filename,
      companyName,
      ticker,
      mataUang: dei.mataUang,
      pembulatan: dei.pembulatan,
      multiplier: dei.multiplier,
      periode: dei.periode,
      detectedPrefix,
      sectorPrefix,
      sectorName: C.SECTOR_NAMES[sectorPrefix] || 'Umum / Holding',
      isSupportedSector,
      isByNature: isDetect.isByNature,
      activeIsSheet: activeIsSheetName || '-',
      danaSyirkah: danaSyirkahNorm,
      rawMetrics,
      metrics: normalized,
      naExplanations,
      catatanEmiten,
      validation
    };
    } finally {
      rowCache.clear();
      normalizedSheetMap.clear();
    }
  }

  function extractFromArrayBuffer(arrayBuffer, filename, xlsxLib) {
    const lib = xlsxLib || (typeof window !== 'undefined' ? window.XLSX : null);
    if (!lib) {
      throw new Error(
        'Pustaka SheetJS (XLSX) belum berhasil dimuat dari CDN. Periksa koneksi internet lalu muat ulang halaman.'
      );
    }
    let bytes = new Uint8Array(arrayBuffer);
    arrayBuffer = null;
    let wb = null;
    try {
      wb = lib.read(bytes, XLSX_READ_OPTIONS);
      bytes = null;
      if (!wb || !Array.isArray(wb.SheetNames) || wb.SheetNames.length === 0) {
        throw new Error('Berkas Excel kosong atau tidak memiliki lembar kerja yang valid.');
      }
      return extractWorkbook(wb, filename, lib);
    } finally {
      if (wb) {
        releaseWorkbookMemory(wb);
        wb = null;
      }
      bytes = null;
    }
  }

  const PARSER = {
    XLSX_READ_OPTIONS,
    releaseWorkbookMemory,
    normalizeText,
    normalizeCompact,
    normalizeSheetName,
    findValueInRow,
    parseCellNumber,
    sequenceMatcherRatio,
    countDecimalPlaces,
    detectSectorPrefix,
    detectActiveIncomeStatement,
    detectPriorYearColumn,
    extractOmniSectorRevenueFromRows,
    extractWorkbook,
    extractFromArrayBuffer,
    fmtCurr,
    sanitizeExplanation,
    formatIdNumber
  };

  if (typeof module === 'object' && module.exports) {
    module.exports = PARSER;
  }
  global.IDXExtractor = global.IDXExtractor || {};
  global.IDXExtractor.Parser = PARSER;
})(typeof window !== 'undefined' ? window : globalThis);
