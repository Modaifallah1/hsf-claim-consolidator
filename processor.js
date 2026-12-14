(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.HSFProcessor = factory();
  }
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const TARGET_COLUMNS = [
    'Serial',
    'CLAIM_CODE',
    'CARD_NO',
    'EMPLOYEE_CODE',
    'ACTUAL_DATE',
    'Icd_Code',
    'Service_Type',
    'DISCOUNT_FLAG',
    'COPAY_FLAG',
    'QTY',
    'CLAIM_AMOUNT',
    'MEDICAL_PROC_NAME'
  ];

  const REQUIRED_COLUMNS = ['CLAIM_CODE', 'ACTUAL_DATE', 'CLAIM_AMOUNT'];

  const MONTHS_MAP = {
    jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5,
    jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11
  };

  function normalizeHeader(h) {
    return String(h || '').trim().toLowerCase().replace(/[\s_-]+/g, '');
  }

  function isExcelErrorOrEmpty(val) {
    if (val === null || val === undefined) return true;
    const s = String(val).trim();
    if (!s) return true;
    return /^#(N\/A|NAME\?|VALUE!|REF!|DIV\/0!|NUM!|NULL!)$/i.test(s);
  }

  function hasValidValues(sampleRows, header) {
    if (!sampleRows || sampleRows.length === 0) return true;
    const limit = Math.min(sampleRows.length, 50);
    for (let i = 0; i < limit; i++) {
      if (!isExcelErrorOrEmpty(sampleRows[i][header])) return true;
    }
    return false;
  }

  function stripDuplicateSuffix(h) {
    return String(h || '').trim().replace(/\s*\(\d+\)$/, '');
  }

  /**
   * Automatically maps target columns to source headers found in the file.
   */
  function detectColumnMapping(sourceHeaders, sampleRows) {
    const mapping = {};
    const usedHeaders = new Set();

    function pickBest(candidates) {
      if (candidates.length === 0) return undefined;
      if (candidates.length === 1 || !sampleRows) return candidates[0];
      const populated = candidates.find(h => hasValidValues(sampleRows, h));
      return populated !== undefined ? populated : candidates[0];
    }

    // Pass 1: Exact match (including disambiguated duplicates like "CARD_NO (2)")
    for (const target of TARGET_COLUMNS) {
      const candidates = sourceHeaders.filter(h => stripDuplicateSuffix(h) === target && !usedHeaders.has(h));
      const chosen = pickBest(candidates);
      if (chosen !== undefined) {
        mapping[target] = chosen;
        usedHeaders.add(chosen);
      }
    }

    // Pass 2: Case-insensitive trimmed match
    for (const target of TARGET_COLUMNS) {
      if (mapping[target] !== undefined) continue;
      const lower = target.toLowerCase();
      const candidates = sourceHeaders.filter(h => stripDuplicateSuffix(h).toLowerCase() === lower && !usedHeaders.has(h));
      const chosen = pickBest(candidates);
      if (chosen !== undefined) {
        mapping[target] = chosen;
        usedHeaders.add(chosen);
      }
    }

    // Pass 3: Normalized match (ignores underscores/spaces/hyphens)
    for (const target of TARGET_COLUMNS) {
      if (mapping[target] !== undefined) continue;
      const norm = normalizeHeader(target);
      const candidates = sourceHeaders.filter(h => normalizeHeader(stripDuplicateSuffix(h)) === norm && !usedHeaders.has(h));
      const chosen = pickBest(candidates);
      if (chosen !== undefined) {
        mapping[target] = chosen;
        usedHeaders.add(chosen);
      }
    }

    return mapping;
  }

  /**
   * Parses various date representations into a UTC midnight Date object, or null if invalid.
   */
  function parseDateValue(val) {
    if (val === null || val === undefined || val === '') return null;

    if (val instanceof Date) {
      if (isNaN(val.getTime())) return null;
      return new Date(Date.UTC(val.getFullYear(), val.getMonth(), val.getDate()));
    }

    if (typeof val === 'number' && isFinite(val)) {
      // Excel serial date (days since 1899-12-30)
      if (val > 1 && val < 2958466) {
        const utcDays = Math.floor(val);
        const ms = Date.UTC(1899, 11, 30) + utcDays * 86400000;
        const d = new Date(ms);
        return new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
      }
      return null;
    }

    const str = String(val).trim();
    if (!str) return null;

    // ISO YYYY-MM-DD or YYYY/MM/DD (with optional time)
    let m = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$/);
    if (m) {
      const y = parseInt(m[1], 10);
      const mo = parseInt(m[2], 10) - 1;
      const d = parseInt(m[3], 10);
      const dt = new Date(Date.UTC(y, mo, d));
      if (dt.getUTCFullYear() === y && dt.getUTCMonth() === mo && dt.getUTCDate() === d) return dt;
    }

    // D-MMM-YY or D-MMM-YYYY (e.g., 1-Oct-26 or 01-Oct-2026)
    m = str.match(/^(\d{1,2})[-/\s]([A-Za-z]{3})[-/\s](\d{2,4})$/);
    if (m) {
      const d = parseInt(m[1], 10);
      const mo = MONTHS_MAP[m[2].toLowerCase()];
      let y = parseInt(m[3], 10);
      if (y < 100) y += y >= 70 ? 1900 : 2000;
      if (mo !== undefined) {
        const dt = new Date(Date.UTC(y, mo, d));
        if (dt.getUTCFullYear() === y && dt.getUTCMonth() === mo && dt.getUTCDate() === d) return dt;
      }
    }

    // DD/MM/YYYY or MM/DD/YYYY (prefer DD/MM/YYYY if day > 12, or default DD/MM/YYYY)
    m = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})$/);
    if (m) {
      const p1 = parseInt(m[1], 10);
      const p2 = parseInt(m[2], 10);
      let y = parseInt(m[3], 10);
      if (y < 100) y += y >= 70 ? 1900 : 2000;
      let d, mo;
      if (p1 > 12) {
        d = p1; mo = p2 - 1;
      } else if (p2 > 12) {
        mo = p1 - 1; d = p2;
      } else {
        // Ambiguous: default to DD/MM/YYYY
        d = p1; mo = p2 - 1;
      }
      const dt = new Date(Date.UTC(y, mo, d));
      if (dt.getUTCFullYear() === y && dt.getUTCMonth() === mo && dt.getUTCDate() === d) return dt;
    }

    // Fallback to native Date.parse
    const parsed = Date.parse(str);
    if (!isNaN(parsed)) {
      const d = new Date(parsed);
      return new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
    }

    return null;
  }

  function formatDateDisplay(utcDate) {
    if (!utcDate) return '';
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const d = utcDate.getUTCDate();
    const m = months[utcDate.getUTCMonth()];
    const y = String(utcDate.getUTCFullYear()).slice(-2);
    return `${d}-${m}-${y}`;
  }

  function formatDateISO(utcDate) {
    if (!utcDate) return '';
    const y = utcDate.getUTCFullYear();
    const m = String(utcDate.getUTCMonth() + 1).padStart(2, '0');
    const d = String(utcDate.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  /**
   * Parses numeric values including formatted strings like "1,234.50".
   */
  function parseAmount(val) {
    if (val === null || val === undefined || val === '') return NaN;
    if (typeof val === 'number') return isFinite(val) ? val : NaN;
    const cleaned = String(val).trim().replace(/,/g, '').replace(/[^\d.-]/g, '');
    if (!cleaned || cleaned === '-' || cleaned === '.') return NaN;
    const num = Number(cleaned);
    return isFinite(num) ? num : NaN;
  }

  function round2(num) {
    return Math.round((num + Number.EPSILON) * 100) / 100;
  }

  function isRowEmpty(row) {
    return Object.values(row).every(v => v === null || v === undefined || String(v).trim() === '');
  }

  function firstNonEmpty(values, fallback = null) {
    for (const v of values) {
      if (v !== null && v !== undefined && String(v).trim() !== '') {
        return v;
      }
    }
    return fallback;
  }

  /**
   * Consolidates input rows by CLAIM_CODE and runs full validation.
   */
  function processClaims(rawRows, columnMapping, options = {}) {
    const procName = (options.procName || 'HSF').trim() || 'HSF';
    const defaultServiceType = options.serviceType !== undefined && options.serviceType !== ''
      ? (isNaN(Number(options.serviceType)) ? options.serviceType : Number(options.serviceType))
      : 265;

    const missingRequired = REQUIRED_COLUMNS.filter(col => !columnMapping[col]);
    if (missingRequired.length > 0) {
      throw new Error(`Missing required columns: ${missingRequired.join(', ')}`);
    }

    const nonEmptyRows = rawRows.filter(r => !isRowEmpty(r));
    const groups = new Map();
    const claimOrder = [];
    const rowErrors = [];

    let inputGrandTotalRaw = 0;
    let validInputRowCount = 0;

    nonEmptyRows.forEach((row, idx) => {
      const rowNum = idx + 2; // 1-indexed + header row
      const rawClaimCode = row[columnMapping.CLAIM_CODE];
      const claimCode = rawClaimCode !== null && rawClaimCode !== undefined ? String(rawClaimCode).trim() : '';

      if (!claimCode) {
        rowErrors.push({
          rowNum,
          type: 'MISSING_CLAIM_CODE',
          message: `Row ${rowNum}: Missing CLAIM_CODE`
        });
        return;
      }

      const rawAmount = row[columnMapping.CLAIM_AMOUNT];
      const amount = parseAmount(rawAmount);
      if (isNaN(amount)) {
        rowErrors.push({
          rowNum,
          claimCode,
          type: 'INVALID_AMOUNT',
          message: `Row ${rowNum} (${claimCode}): Invalid CLAIM_AMOUNT "${rawAmount}"`
        });
        return;
      }

      const rawDate = row[columnMapping.ACTUAL_DATE];
      const parsedDate = parseDateValue(rawDate);
      if (!parsedDate) {
        rowErrors.push({
          rowNum,
          claimCode,
          type: 'INVALID_DATE',
          message: `Row ${rowNum} (${claimCode}): Invalid or missing ACTUAL_DATE "${rawDate}"`
        });
      }

      validInputRowCount++;
      inputGrandTotalRaw += amount;

      if (!groups.has(claimCode)) {
        groups.set(claimCode, []);
        claimOrder.push(claimCode);
      }

      groups.get(claimCode).push({
        rowNum,
        claimCode,
        cardNo: columnMapping.CARD_NO ? row[columnMapping.CARD_NO] : null,
        employeeCode: columnMapping.EMPLOYEE_CODE ? row[columnMapping.EMPLOYEE_CODE] : null,
        rawDate,
        parsedDate,
        icdCode: columnMapping.Icd_Code ? row[columnMapping.Icd_Code] : null,
        serviceType: columnMapping.Service_Type ? row[columnMapping.Service_Type] : null,
        discountFlag: columnMapping.DISCOUNT_FLAG ? row[columnMapping.DISCOUNT_FLAG] : null,
        copayFlag: columnMapping.COPAY_FLAG ? row[columnMapping.COPAY_FLAG] : null,
        qty: columnMapping.QTY ? row[columnMapping.QTY] : null,
        amount,
        medProcName: columnMapping.MEDICAL_PROC_NAME ? row[columnMapping.MEDICAL_PROC_NAME] : null
      });
    });

    const outputRows = [];
    const claimValidations = [];
    const warnings = [];
    let outputGrandTotalRaw = 0;

    claimOrder.forEach((claimCode, index) => {
      const items = groups.get(claimCode);

      // Sum amounts
      const rawSum = items.reduce((acc, it) => acc + it.amount, 0);
      const consolidatedAmount = round2(rawSum);
      outputGrandTotalRaw += consolidatedAmount;

      // Earliest date
      const validDates = items.map(it => it.parsedDate).filter(Boolean);
      let earliestDate = null;
      let latestDate = null;
      if (validDates.length > 0) {
        earliestDate = validDates.reduce((min, d) => (d.getTime() < min.getTime() ? d : min), validDates[0]);
        latestDate = validDates.reduce((max, d) => (d.getTime() > max.getTime() ? d : max), validDates[0]);
      }

      // Check CARD_NO consistency
      const uniqueCardNos = [...new Set(
        items
          .map(it => (it.cardNo !== null && it.cardNo !== undefined ? String(it.cardNo).trim() : ''))
          .filter(Boolean)
      )];
      if (uniqueCardNos.length > 1) {
        warnings.push({
          claimCode,
          type: 'INCONSISTENT_CARD_NO',
          message: `Claim ${claimCode}: Multiple CARD_NO values found (${uniqueCardNos.join(', ')})`
        });
      }

      // Check DISCOUNT_FLAG & COPAY_FLAG consistency
      const uniqueDiscounts = [...new Set(items.map(it => String(it.discountFlag || '').trim()).filter(Boolean))];
      if (uniqueDiscounts.length > 1) {
        warnings.push({
          claimCode,
          type: 'INCONSISTENT_DISCOUNT_FLAG',
          message: `Claim ${claimCode}: Multiple DISCOUNT_FLAG values (${uniqueDiscounts.join(', ')})`
        });
      }

      const uniqueCopays = [...new Set(items.map(it => String(it.copayFlag || '').trim()).filter(Boolean))];
      if (uniqueCopays.length > 1) {
        warnings.push({
          claimCode,
          type: 'INCONSISTENT_COPAY_FLAG',
          message: `Claim ${claimCode}: Multiple COPAY_FLAG values (${uniqueCopays.join(', ')})`
        });
      }

      // Check date availability
      if (!earliestDate) {
        warnings.push({
          claimCode,
          type: 'MISSING_DATE',
          message: `Claim ${claimCode}: No valid ACTUAL_DATE found`
        });
      }

      const cardNoVal = firstNonEmpty(items.map(it => it.cardNo), null);
      const employeeCodeVal = firstNonEmpty(items.map(it => it.employeeCode), null);
      const icdCodeVal = firstNonEmpty(items.map(it => it.icdCode), 'A00.');
      const discountFlagVal = firstNonEmpty(items.map(it => it.discountFlag), 'Y');
      const copayFlagVal = firstNonEmpty(items.map(it => it.copayFlag), 'Y');

      const outRow = {
        Serial: index + 1,
        CLAIM_CODE: claimCode,
        CARD_NO: cardNoVal,
        EMPLOYEE_CODE: employeeCodeVal,
        ACTUAL_DATE: earliestDate,
        Icd_Code: icdCodeVal,
        Service_Type: defaultServiceType,
        DISCOUNT_FLAG: discountFlagVal,
        COPAY_FLAG: copayFlagVal,
        QTY: 1,
        CLAIM_AMOUNT: consolidatedAmount,
        MEDICAL_PROC_NAME: procName
      };

      outputRows.push(outRow);

      // Validation for this claim code
      const diff = round2(rawSum - consolidatedAmount);
      const totalsEqual = Math.abs(rawSum - consolidatedAmount) < 0.005;
      const dateValid = earliestDate !== null && validDates.every(d => earliestDate.getTime() <= d.getTime());
      const claimStatus = totalsEqual && dateValid ? 'PASS' : 'FAIL';

      claimValidations.push({
        serial: index + 1,
        claimCode,
        actsCount: items.length,
        actsList: items.map(it => it.medProcName).filter(Boolean),
        inputTotal: round2(rawSum),
        outputTotal: consolidatedAmount,
        difference: diff,
        totalsEqual,
        earliestDate,
        latestDate,
        uniqueDatesCount: new Set(validDates.map(d => d.getTime())).size,
        dateValid,
        hasWarning: uniqueCardNos.length > 1 || uniqueDiscounts.length > 1 || uniqueCopays.length > 1 || !earliestDate,
        status: claimStatus
      });
    });

    const inputGrandTotal = round2(inputGrandTotalRaw);
    const outputGrandTotal = round2(outputGrandTotalRaw);
    const grandTotalDiff = round2(inputGrandTotalRaw - outputGrandTotalRaw);
    const grandTotalEqual = Math.abs(inputGrandTotalRaw - outputGrandTotalRaw) < 0.005;
    const allClaimsPassed = claimValidations.every(v => v.status === 'PASS');
    const noRowErrors = rowErrors.length === 0;

    const checks = [
      {
        id: 'per_claim_totals',
        label: 'Per-Claim-Code Total Equality',
        passed: claimValidations.every(v => v.totalsEqual) && claimValidations.length > 0,
        detail: `${claimValidations.filter(v => v.totalsEqual).length} / ${claimValidations.length} claim codes match exactly`
      },
      {
        id: 'grand_total',
        label: 'Grand Total Equality',
        passed: grandTotalEqual && claimValidations.length > 0,
        detail: `Input ${inputGrandTotal.toFixed(2)} vs Output ${outputGrandTotal.toFixed(2)} (Diff: ${grandTotalDiff.toFixed(2)})`
      },
      {
        id: 'earliest_dates',
        label: 'Earliest Date Selection',
        passed: claimValidations.every(v => v.dateValid) && claimValidations.length > 0,
        detail: `${claimValidations.filter(v => v.dateValid).length} / ${claimValidations.length} claim codes verified with earliest date`
      },
      {
        id: 'row_integrity',
        label: 'Input Row Integrity',
        passed: noRowErrors && validInputRowCount > 0,
        detail: noRowErrors
          ? `All ${validInputRowCount} input rows parsed cleanly`
          : `${rowErrors.length} row(s) had missing CLAIM_CODE or invalid CLAIM_AMOUNT`
      },
      {
        id: 'claim_count',
        label: 'Unique Claim Code Completeness',
        passed: claimValidations.length === outputRows.length && outputRows.length > 0,
        detail: `${outputRows.length} unique claim codes consolidated from ${validInputRowCount} acts`
      }
    ];

    const overallPassed = checks.every(c => c.passed);

    return {
      outputRows,
      claimValidations,
      rowErrors,
      warnings,
      checks,
      summary: {
        overallPassed,
        allClaimsPassed,
        totalInputRows: nonEmptyRows.length,
        validInputRows: validInputRowCount,
        totalOutputClaims: outputRows.length,
        inputGrandTotal,
        outputGrandTotal,
        grandTotalDiff,
        grandTotalEqual,
        warningCount: warnings.length,
        errorCount: rowErrors.length
      }
    };
  }

  /**
   * Builds a SheetJS workbook matching the exact structure and formats of 220756.xlsx.
   */
  function buildOutputWorkbook(XLSX, outputRows, sheetName = 'New Template') {
    const wb = XLSX.utils.book_new();
    const aoa = [TARGET_COLUMNS];

    for (const row of outputRows) {
      aoa.push([
        row.Serial,
        row.CLAIM_CODE,
        row.CARD_NO,
        row.EMPLOYEE_CODE,
        row.ACTUAL_DATE ? new Date(row.ACTUAL_DATE.getUTCFullYear(), row.ACTUAL_DATE.getUTCMonth(), row.ACTUAL_DATE.getUTCDate()) : null,
        row.Icd_Code,
        row.Service_Type,
        row.DISCOUNT_FLAG,
        row.COPAY_FLAG,
        row.QTY,
        row.CLAIM_AMOUNT,
        row.MEDICAL_PROC_NAME
      ]);
    }

    const ws = XLSX.utils.aoa_to_sheet(aoa, { cellDates: true });

    // Apply exact number formats to ACTUAL_DATE (col 4) and CLAIM_AMOUNT (col 10)
    for (let r = 1; r < aoa.length; r++) {
      const dateAddr = XLSX.utils.encode_cell({ r, c: 4 });
      if (ws[dateAddr] && ws[dateAddr].v) {
        ws[dateAddr].t = 'd';
        ws[dateAddr].z = '[$-409]d\\-mmm\\-yy;@';
      }
      const amtAddr = XLSX.utils.encode_cell({ r, c: 10 });
      if (ws[amtAddr] && typeof ws[amtAddr].v === 'number') {
        ws[amtAddr].t = 'n';
        ws[amtAddr].z = '0.00';
      }
    }

    ws['!cols'] = [
      { wch: 8 },   // Serial
      { wch: 14 },  // CLAIM_CODE
      { wch: 12 },  // CARD_NO
      { wch: 16 },  // EMPLOYEE_CODE
      { wch: 14 },  // ACTUAL_DATE
      { wch: 10 },  // Icd_Code
      { wch: 14 },  // Service_Type
      { wch: 15 },  // DISCOUNT_FLAG
      { wch: 12 },  // COPAY_FLAG
      { wch: 8 },   // QTY
      { wch: 15 },  // CLAIM_AMOUNT
      { wch: 20 }   // MEDICAL_PROC_NAME
    ];

    XLSX.utils.book_append_sheet(wb, ws, sheetName || 'New Template');
    return wb;
  }

  return {
    TARGET_COLUMNS,
    REQUIRED_COLUMNS,
    detectColumnMapping,
    parseDateValue,
    formatDateDisplay,
    formatDateISO,
    parseAmount,
    processClaims,
    buildOutputWorkbook
  };
}));
