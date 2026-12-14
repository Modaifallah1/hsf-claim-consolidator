(function () {
  'use strict';

  const P = window.HSFProcessor;

  // DOM Elements
  const dropZone = document.getElementById('dropZone');
  const fileInput = document.getElementById('fileInput');
  const loadSampleBtn = document.getElementById('loadSampleBtn');
  const resetBtn = document.getElementById('resetBtn');
  const sheetSelectGroup = document.getElementById('sheetSelectGroup');
  const sheetSelect = document.getElementById('sheetSelect');
  const procNameInput = document.getElementById('procNameInput');
  const serviceTypeInput = document.getElementById('serviceTypeInput');
  const outputSheetInput = document.getElementById('outputSheetInput');

  const errorAlert = document.getElementById('errorAlert');
  const mappingSection = document.getElementById('mappingSection');
  const mappingBadge = document.getElementById('mappingBadge');
  const mappingGrid = document.getElementById('mappingGrid');

  const resultsSection = document.getElementById('resultsSection');
  const validationBanner = document.getElementById('validationBanner');
  const bannerIcon = document.getElementById('bannerIcon');
  const bannerTitle = document.getElementById('bannerTitle');
  const bannerDetail = document.getElementById('bannerDetail');
  const downloadXlsxBtn = document.getElementById('downloadXlsxBtn');
  const downloadReportBtn = document.getElementById('downloadReportBtn');

  const kpiRows = document.getElementById('kpiRows');
  const kpiInputTotal = document.getElementById('kpiInputTotal');
  const kpiOutputTotal = document.getElementById('kpiOutputTotal');
  const kpiVariance = document.getElementById('kpiVariance');

  const tabButtons = document.querySelectorAll('.tab-btn');
  const tabPanels = document.querySelectorAll('.tab-panel');
  const tableControls = document.getElementById('tableControls');
  const searchInput = document.getElementById('searchInput');
  const statusFilter = document.getElementById('statusFilter');
  const checksCountBadge = document.getElementById('checksCountBadge');

  const validationTbody = document.getElementById('validationTbody');
  const previewTbody = document.getElementById('previewTbody');
  const checksPanel = document.getElementById('checksPanel');

  // State
  let currentWorkbook = null;
  let currentFileName = 'claims';
  let currentHeaders = [];
  let currentRows = [];
  let currentMapping = {};
  let currentResult = null;

  function showError(msg) {
    errorAlert.textContent = msg;
    errorAlert.classList.remove('hidden');
  }

  function clearError() {
    errorAlert.textContent = '';
    errorAlert.classList.add('hidden');
  }

  function formatMoney(n) {
    if (typeof n !== 'number' || isNaN(n)) return '0.00';
    return n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function escapeHtml(str) {
    if (str === null || str === undefined) return '';
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  // File reading
  function handleFile(file) {
    if (!file) return;
    clearError();
    currentFileName = file.name.replace(/\.[^.]+$/, '') || 'claims';

    const reader = new FileReader();
    reader.onload = function (e) {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: 'array', cellDates: true });
        loadWorkbook(wb, file.name);
      } catch (err) {
        showError('Failed to parse file: ' + err.message);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function loadWorkbook(wb, displayName) {
    currentWorkbook = wb;
    resetBtn.classList.remove('hidden');
    document.getElementById('dropTitle').textContent = `Loaded: ${displayName}`;

    if (wb.SheetNames.length > 1) {
      sheetSelect.innerHTML = '';
      wb.SheetNames.forEach(name => {
        const opt = document.createElement('option');
        opt.value = name;
        opt.textContent = name;
        sheetSelect.appendChild(opt);
      });
      sheetSelectGroup.classList.remove('hidden');
    } else {
      sheetSelectGroup.classList.add('hidden');
    }

    selectSheet(wb.SheetNames[0]);
  }

  function selectSheet(sheetName) {
    clearError();
    const ws = currentWorkbook.Sheets[sheetName];
    if (!ws) {
      showError(`Sheet "${sheetName}" not found.`);
      return;
    }

    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
    if (!aoa || aoa.length < 2) {
      showError('The selected sheet has no data rows.');
      mappingSection.classList.add('hidden');
      resultsSection.classList.add('hidden');
      return;
    }

    // Find header row (first non-empty row)
    let headerIdx = 0;
    while (headerIdx < aoa.length && aoa[headerIdx].every(c => c === null || String(c).trim() === '')) {
      headerIdx++;
    }

    const seenCounts = new Map();
    const rawHeaders = aoa[headerIdx].map((h, i) => {
      const base = h !== null && h !== undefined ? String(h).trim() : '';
      const name = base || `Column_${i + 1}`;
      const count = (seenCounts.get(name) || 0) + 1;
      seenCounts.set(name, count);
      return count === 1 ? name : `${name} (${count})`;
    });

    const rows = [];
    for (let r = headerIdx + 1; r < aoa.length; r++) {
      const rowArr = aoa[r];
      if (!rowArr || rowArr.every(c => c === null || String(c).trim() === '')) continue;
      const obj = {};
      rawHeaders.forEach((h, i) => {
        obj[h] = rowArr[i] !== undefined ? rowArr[i] : null;
      });
      rows.push(obj);
    }

    currentHeaders = rawHeaders;
    currentRows = rows;
    currentMapping = P.detectColumnMapping(rawHeaders, rows);

    renderMapping();
    runProcessing();
  }

  function renderMapping() {
    mappingSection.classList.remove('hidden');
    mappingGrid.innerHTML = '';

    let matchedCount = 0;
    let missingReq = 0;

    P.TARGET_COLUMNS.forEach(target => {
      const isReq = P.REQUIRED_COLUMNS.includes(target);
      const matchedHeader = currentMapping[target] || '';
      if (matchedHeader) matchedCount++;
      else if (isReq) missingReq++;

      const card = document.createElement('div');
      card.className = 'map-item ' + (matchedHeader ? 'matched' : (isReq ? 'missing-req' : ''));

      const top = document.createElement('div');
      top.className = 'map-item-top';
      top.innerHTML = `<span class="map-target">${escapeHtml(target)}</span>`;

      const tag = document.createElement('span');
      if (matchedHeader) {
        tag.className = 'map-tag ok';
        tag.textContent = 'Matched';
      } else if (isReq) {
        tag.className = 'map-tag req';
        tag.textContent = 'Required';
      } else {
        tag.className = 'map-tag opt';
        tag.textContent = 'Default';
      }
      top.appendChild(tag);

      const sel = document.createElement('select');
      sel.className = 'map-select';
      sel.setAttribute('aria-label', `Map ${target}`);

      const noneOpt = document.createElement('option');
      noneOpt.value = '';
      noneOpt.textContent = isReq ? '— Select column —' : '— Use default / blank —';
      sel.appendChild(noneOpt);

      currentHeaders.forEach(h => {
        const opt = document.createElement('option');
        opt.value = h;
        opt.textContent = h;
        if (h === matchedHeader) opt.selected = true;
        sel.appendChild(opt);
      });

      sel.addEventListener('change', () => {
        if (sel.value) currentMapping[target] = sel.value;
        else delete currentMapping[target];
        renderMapping();
        runProcessing();
      });

      card.appendChild(top);
      card.appendChild(sel);
      mappingGrid.appendChild(card);
    });

    mappingBadge.className = 'badge ' + (missingReq === 0 ? 'badge-pass' : 'badge-fail');
    mappingBadge.textContent = `${matchedCount} / ${P.TARGET_COLUMNS.length} matched`;
  }

  function runProcessing() {
    clearError();
    const missingReq = P.REQUIRED_COLUMNS.filter(c => !currentMapping[c]);
    if (missingReq.length > 0) {
      resultsSection.classList.add('hidden');
      showError(`Please map required columns to continue: ${missingReq.join(', ')}`);
      return;
    }

    try {
      currentResult = P.processClaims(currentRows, currentMapping, {
        procName: procNameInput.value,
        serviceType: serviceTypeInput.value
      });
      renderResults();
    } catch (err) {
      resultsSection.classList.add('hidden');
      showError(err.message);
    }
  }

  function renderResults() {
    if (!currentResult) return;
    resultsSection.classList.remove('hidden');

    const { summary, checks, rowErrors, warnings } = currentResult;

    // Banner
    validationBanner.className = 'validation-banner ' + (summary.overallPassed ? 'pass' : 'fail');
    bannerIcon.textContent = summary.overallPassed ? '✓' : '!';
    bannerTitle.textContent = summary.overallPassed
      ? `ALL VALIDATIONS PASSED — ${summary.totalOutputClaims} / ${summary.totalOutputClaims} Claim Codes Equal`
      : 'VALIDATION ISSUES DETECTED — Review Before Exporting';

    bannerDetail.textContent = summary.overallPassed
      ? `Grand total ${formatMoney(summary.inputGrandTotal)} matches consolidated HSF total ${formatMoney(summary.outputGrandTotal)} (Variance: 0.00).`
      : `${rowErrors.length} row error(s), ${warnings.length} warning(s), Grand total variance: ${formatMoney(summary.grandTotalDiff)}.`;

    // KPIs
    kpiRows.textContent = `${summary.validInputRows} → ${summary.totalOutputClaims}`;
    kpiInputTotal.textContent = formatMoney(summary.inputGrandTotal);
    kpiOutputTotal.textContent = formatMoney(summary.outputGrandTotal);
    kpiVariance.textContent = formatMoney(summary.grandTotalDiff);
    kpiVariance.className = 'kpi-value mono ' + (summary.grandTotalEqual ? 'ok' : 'bad');

    // Checks badge
    const issueCount = checks.filter(c => !c.passed).length + warnings.length + rowErrors.length;
    checksCountBadge.textContent = issueCount === 0 ? 'OK' : String(issueCount);

    renderTables();
    renderChecksPanel();
  }

  function renderTables() {
    if (!currentResult) return;
    const query = searchInput.value.trim().toLowerCase();
    const filter = statusFilter.value;

    const filteredValidations = currentResult.claimValidations.filter(v => {
      if (query && !v.claimCode.toLowerCase().includes(query)) return false;
      if (filter === 'pass' && v.status !== 'PASS') return false;
      if (filter === 'fail' && v.status !== 'FAIL') return false;
      if (filter === 'warn' && !v.hasWarning) return false;
      return true;
    });

    validationTbody.innerHTML = filteredValidations.map(v => {
      const earliestStr = v.earliestDate ? P.formatDateDisplay(v.earliestDate) : '—';
      const dateRangeStr = v.earliestDate && v.latestDate
        ? (v.earliestDate.getTime() === v.latestDate.getTime()
          ? `${earliestStr} (1 date)`
          : `${P.formatDateDisplay(v.earliestDate)} … ${P.formatDateDisplay(v.latestDate)} (${v.uniqueDatesCount} dates)`)
        : 'None';

      let badgeHtml = '';
      if (v.status === 'PASS' && !v.hasWarning) {
        badgeHtml = '<span class="badge badge-pass">PASS</span>';
      } else if (v.status === 'PASS' && v.hasWarning) {
        badgeHtml = '<span class="badge badge-warn">PASS (Warn)</span>';
      } else {
        badgeHtml = '<span class="badge badge-fail">FAIL</span>';
      }

      return `<tr>
        <td class="mono">${v.serial}</td>
        <td class="mono"><strong>${escapeHtml(v.claimCode)}</strong></td>
        <td class="num">${v.actsCount}</td>
        <td class="num">${formatMoney(v.inputTotal)}</td>
        <td class="num">${formatMoney(v.outputTotal)}</td>
        <td class="num">${formatMoney(v.difference)}</td>
        <td class="mono">${escapeHtml(earliestStr)}</td>
        <td>${escapeHtml(dateRangeStr)}</td>
        <td>${badgeHtml}</td>
      </tr>`;
    }).join('');

    const filteredCodes = new Set(filteredValidations.map(v => v.claimCode));
    const filteredOutput = currentResult.outputRows.filter(r => filteredCodes.has(r.CLAIM_CODE));

    previewTbody.innerHTML = filteredOutput.map(r => `<tr>
      <td class="mono">${r.Serial}</td>
      <td class="mono">${escapeHtml(r.CLAIM_CODE)}</td>
      <td class="mono">${escapeHtml(r.CARD_NO)}</td>
      <td class="mono">${escapeHtml(r.EMPLOYEE_CODE)}</td>
      <td class="mono">${escapeHtml(P.formatDateDisplay(r.ACTUAL_DATE))}</td>
      <td>${escapeHtml(r.Icd_Code)}</td>
      <td class="mono">${escapeHtml(r.Service_Type)}</td>
      <td>${escapeHtml(r.DISCOUNT_FLAG)}</td>
      <td>${escapeHtml(r.COPAY_FLAG)}</td>
      <td class="num">${r.QTY}</td>
      <td class="num">${formatMoney(r.CLAIM_AMOUNT)}</td>
      <td><strong>${escapeHtml(r.MEDICAL_PROC_NAME)}</strong></td>
    </tr>`).join('');
  }

  function renderChecksPanel() {
    if (!currentResult) return;
    const { checks, rowErrors, warnings } = currentResult;

    let html = '<div class="check-list">';
    checks.forEach(c => {
      html += `<div class="check-row ${c.passed ? 'pass' : 'fail'}">
        <div>
          <div class="check-title">${escapeHtml(c.label)}</div>
          <div class="check-detail">${escapeHtml(c.detail)}</div>
        </div>
        <span class="badge ${c.passed ? 'badge-pass' : 'badge-fail'}">${c.passed ? 'PASS' : 'FAIL'}</span>
      </div>`;
    });
    html += '</div>';

    if (rowErrors.length > 0) {
      html += `<div class="log-box">
        <h3>Row Errors (${rowErrors.length})</h3>
        <ul>${rowErrors.map(e => `<li>${escapeHtml(e.message)}</li>`).join('')}</ul>
      </div>`;
    }

    if (warnings.length > 0) {
      html += `<div class="log-box">
        <h3>Data Consistency Warnings (${warnings.length})</h3>
        <ul>${warnings.map(w => `<li>${escapeHtml(w.message)}</li>`).join('')}</ul>
      </div>`;
    }

    checksPanel.innerHTML = html;
  }

  // Downloads
  downloadXlsxBtn.addEventListener('click', () => {
    if (!currentResult || currentResult.outputRows.length === 0) return;
    const sheetName = outputSheetInput.value.trim() || 'New Template';
    const wb = P.buildOutputWorkbook(XLSX, currentResult.outputRows, sheetName);
    XLSX.writeFile(wb, `${currentFileName}_HSF_consolidated.xlsx`);
  });

  downloadReportBtn.addEventListener('click', () => {
    if (!currentResult) return;
    const headers = ['Serial', 'CLAIM_CODE', 'Input_Acts_Count', 'Input_Total', 'HSF_Output_Total', 'Difference', 'Earliest_Date', 'Status'];
    const lines = [headers.join(',')];
    currentResult.claimValidations.forEach(v => {
      lines.push([
        v.serial,
        `"${String(v.claimCode).replace(/"/g, '""')}"`,
        v.actsCount,
        v.inputTotal.toFixed(2),
        v.outputTotal.toFixed(2),
        v.difference.toFixed(2),
        P.formatDateISO(v.earliestDate),
        v.status
      ].join(','));
    });
    const blob = new Blob([lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${currentFileName}_validation_report.csv`;
    a.click();
    URL.revokeObjectURL(url);
  });

  // Sample data generator
  loadSampleBtn.addEventListener('click', () => {
    const sampleCsv = [
      'Serial,CLAIM_CODE,CARD_NO,EMPLOYEE_CODE,ACTUAL_DATE,Icd_Code,Service_Type,DISCOUNT_FLAG,COPAY_FLAG,QTY,CLAIM_AMOUNT,MEDICAL_PROC_NAME,EXTRA_IGNORED_COL',
      '1,220756-1,305355,,2026-10-05,A00.,101,Y,Y,1,300000.00,CONSULTATION,ignore_me_1',
      '2,220756-1,305355,,2026-10-01,A00.,102,Y,Y,1,200531.67,LAB TEST,ignore_me_2',
      '3,220756-1,305355,,2026-10-03,A00.,103,Y,Y,1,90000.00,RADIOLOGY,ignore_me_3',
      '4,220756-2,266980,,2026-10-01,A00.,101,Y,Y,1,5000.25,CONSULTATION,ignore_me_4',
      '5,220756-2,266980,,2026-10-04,A00.,104,Y,Y,1,3954.50,PHARMACY,ignore_me_5',
      '6,220756-3,266980,,2026-10-06,A00.,101,Y,Y,1,10170.59,SURGERY,ignore_me_6'
    ].join('\n');

    const wb = XLSX.read(sampleCsv, { type: 'string', cellDates: true });
    currentFileName = 'sample_claims';
    loadWorkbook(wb, 'sample_claims.csv');
  });

  // Reset
  resetBtn.addEventListener('click', () => {
    currentWorkbook = null;
    currentHeaders = [];
    currentRows = [];
    currentMapping = {};
    currentResult = null;
    fileInput.value = '';
    document.getElementById('dropTitle').textContent = 'Drop your CSV or Excel file here, or click to browse';
    sheetSelectGroup.classList.add('hidden');
    mappingSection.classList.add('hidden');
    resultsSection.classList.add('hidden');
    resetBtn.classList.add('hidden');
    clearError();
  });

  // Event listeners
  dropZone.addEventListener('click', () => fileInput.click());
  dropZone.addEventListener('keydown', e => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      fileInput.click();
    }
  });
  fileInput.addEventListener('change', e => handleFile(e.target.files[0]));

  dropZone.addEventListener('dragover', e => {
    e.preventDefault();
    dropZone.classList.add('drag-over');
  });
  dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
  dropZone.addEventListener('drop', e => {
    e.preventDefault();
    dropZone.classList.remove('drag-over');
    if (e.dataTransfer.files.length > 0) {
      handleFile(e.dataTransfer.files[0]);
    }
  });

  sheetSelect.addEventListener('change', () => selectSheet(sheetSelect.value));
  procNameInput.addEventListener('input', () => { if (currentRows.length) runProcessing(); });
  serviceTypeInput.addEventListener('input', () => { if (currentRows.length) runProcessing(); });
  searchInput.addEventListener('input', renderTables);
  statusFilter.addEventListener('change', renderTables);

  tabButtons.forEach(btn => {
    btn.addEventListener('click', () => {
      const target = btn.dataset.tab;
      tabButtons.forEach(b => {
        b.classList.toggle('active', b === btn);
        b.setAttribute('aria-selected', b === btn ? 'true' : 'false');
      });
      tabPanels.forEach(p => {
        p.classList.toggle('active', p.id === `tab-${target}`);
      });
      tableControls.classList.toggle('hidden', target === 'checks');
    });
  });
})();
