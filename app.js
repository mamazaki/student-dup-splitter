(function () {
  'use strict';

  var S = window.StudentDupSplitter;

  var state = {
    file: null,
    arrayBuffer: null,
    inspection: null,
    analysis: null,
    mode: 'area', // 'area' | 'affiliation'
    sheetIndex: 0,
    headerRow: 1,
    areaCol: 15,
    affiliationCol: 1,
    keepRefSheets: true,
    includeBlank: false,
    searchQuery: '',
    isBusy: false,
  };

  var el = {
    step3: document.getElementById('step-guide-3'),
    step4: document.getElementById('step-guide-4'),
    dropZone: document.getElementById('drop-zone'),
    fileInput: document.getElementById('file-input'),
    loadedFileBar: document.getElementById('loaded-file-bar'),
    fileName: document.getElementById('file-name'),
    fileStats: document.getElementById('file-stats'),
    btnChangeFile: document.getElementById('btn-change-file'),
    errorBanner: document.getElementById('error-banner'),
    loadingSection: document.getElementById('loading-section'),
    loadingText: document.getElementById('loading-text'),
    configSection: document.getElementById('config-section'),
    validationSummary: document.getElementById('validation-summary'),
    modeAreaBtn: document.getElementById('mode-area'),
    modeAffilBtn: document.getElementById('mode-affiliation'),
    modeAreaHint: document.getElementById('mode-area-hint'),
    modeAffilHint: document.getElementById('mode-affiliation-hint'),
    selectSheet: document.getElementById('select-sheet'),
    selectHeaderRow: document.getElementById('select-header-row'),
    selectAreaCol: document.getElementById('select-area-col'),
    selectAffilCol: document.getElementById('select-affiliation-col'),
    optKeepSheets: document.getElementById('opt-keep-sheets'),
    optIncludeBlank: document.getElementById('opt-include-blank'),
    blankWarning: document.getElementById('blank-warning'),
    metricTotalRows: document.getElementById('metric-total-rows'),
    metricGroupCount: document.getElementById('metric-group-count'),
    metricBlankRows: document.getElementById('metric-blank-rows'),
    metricDvCount: document.getElementById('metric-dv-count'),
    searchGroups: document.getElementById('search-groups'),
    btnDownloadZip: document.getElementById('btn-download-zip'),
    progressWrap: document.getElementById('progress-wrap'),
    progressFill: document.getElementById('progress-fill'),
    progressText: document.getElementById('progress-text'),
    thGroupName: document.getElementById('th-group-name'),
    groupsTbody: document.getElementById('groups-tbody'),
    emptySearch: document.getElementById('empty-search'),
  };

  function showError(msg) {
    el.errorBanner.textContent = msg;
    el.errorBanner.hidden = false;
  }

  function clearError() {
    el.errorBanner.textContent = '';
    el.errorBanner.hidden = true;
  }

  function formatBytes(bytes) {
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB';
    return (bytes / (1024 * 1024)).toFixed(2) + ' MB';
  }

  function formatNumber(n) {
    return Number(n || 0).toLocaleString('th-TH');
  }

  function triggerDownload(uint8Array, filename, mimeType) {
    var blob = new Blob([uint8Array], { type: mimeType });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 100);
  }

  function setLoading(isLoading, text) {
    el.loadingSection.hidden = !isLoading;
    if (text) el.loadingText.textContent = text;
  }

  function setBusy(busy) {
    state.isBusy = busy;
    el.btnDownloadZip.disabled = busy || !state.analysis || state.analysis.groups.length === 0;
    var rowButtons = el.groupsTbody.querySelectorAll('button[data-key]');
    rowButtons.forEach(function (btn) {
      btn.disabled = busy;
    });
  }

  function getActiveSplitCol() {
    return state.mode === 'area' ? state.areaCol : state.affiliationCol;
  }

  function getModeLabel() {
    return state.mode === 'area' ? 'เขตพื้นที่การศึกษา' : 'สังกัด';
  }

  function getModePrefix() {
    return '';
  }

  async function handleFileSelected(file) {
    clearError();
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.xlsx')) {
      showError('รองรับเฉพาะไฟล์ Excel นามสกุล .xlsx เท่านั้น (หากเป็นไฟล์ .xls กรุณาเปิดใน Excel แล้วบันทึกเป็น .xlsx ก่อน)');
      return;
    }

    state.file = file;
    el.configSection.hidden = true;
    el.dropZone.hidden = true;
    el.loadedFileBar.hidden = false;
    el.fileName.textContent = file.name;
    el.fileStats.textContent = 'ขนาด ' + formatBytes(file.size) + ' • กำลังวิเคราะห์...';
    setLoading(true, 'กำลังอ่านโครงสร้างไฟล์และตรวจสอบ Data Validation...');

    try {
      var buffer = await file.arrayBuffer();
      // Keep a fresh Uint8Array copy so repeated loads never encounter detached buffers
      state.arrayBuffer = new Uint8Array(buffer).buffer;

      var inspection = await S.inspectWorkbook(state.arrayBuffer.slice(0));
      state.inspection = inspection;
      state.sheetIndex = inspection.defaultSheetIndex || 0;

      var sheet = inspection.sheets[state.sheetIndex];
      state.headerRow = sheet.headerRow || 1;
      state.areaCol = sheet.suggestedAreaCol || 15;
      state.affiliationCol = sheet.suggestedAffiliationCol || 1;

      el.fileStats.textContent =
        'ขนาด ' +
        formatBytes(file.size) +
        ' • พบ ' +
        inspection.sheets.length +
        ' ชีต • Data Validation ' +
        sheet.dvCount +
        ' กฎ';

      el.step3.classList.add('is-done');
      populateSheetControls();
      await refreshGroups();

      setLoading(false);
      el.configSection.hidden = false;
    } catch (err) {
      console.error(err);
      setLoading(false);
      el.dropZone.hidden = false;
      el.loadedFileBar.hidden = true;
      showError('ไม่สามารถอ่านไฟล์ได้: ' + (err && err.message ? err.message : 'รูปแบบไฟล์ไม่ถูกต้อง'));
    }
  }

  function populateSheetControls() {
    var sheets = state.inspection.sheets;
    var activeSheet = sheets[state.sheetIndex];

    // Sheet dropdown
    el.selectSheet.innerHTML = '';
    sheets.forEach(function (s, idx) {
      var opt = document.createElement('option');
      opt.value = String(idx);
      opt.textContent = s.name + ' (' + formatNumber(s.rowCount) + ' แถว)';
      if (idx === state.sheetIndex) opt.selected = true;
      el.selectSheet.appendChild(opt);
    });

    // Header row dropdown (1..15)
    el.selectHeaderRow.innerHTML = '';
    var maxHeaderOpt = Math.min(15, Math.max(1, activeSheet.rowCount));
    for (var r = 1; r <= maxHeaderOpt; r++) {
      var hOpt = document.createElement('option');
      hOpt.value = String(r);
      hOpt.textContent = 'แถวที่ ' + r;
      if (r === state.headerRow) hOpt.selected = true;
      el.selectHeaderRow.appendChild(hOpt);
    }

    // Populate column dropdowns from current sheet columns
    populateColumnDropdowns(activeSheet.columns);

    // Update DV summary badge
    if (activeSheet.dvCount > 0) {
      var colsText = activeSheet.dvColumns.length > 0 ? ' (คอลัมน์ ' + activeSheet.dvColumns.join(', ') + ')' : '';
      var dnText = state.inspection.definedNameCount > 0 ? ' • Named Range ' + state.inspection.definedNameCount + ' รายการ' : '';
      el.validationSummary.textContent = 'ตรวจพบ Data Validation ' + activeSheet.dvCount + ' กฎ' + colsText + dnText;
      el.validationSummary.hidden = false;
    } else {
      el.validationSummary.textContent = 'ไม่พบ Data Validation ในชีตนี้';
      el.validationSummary.hidden = false;
    }

    el.metricDvCount.textContent = formatNumber(activeSheet.dvCount);
  }

  function populateColumnDropdowns(columns) {
    [
      { select: el.selectAreaCol, selected: state.areaCol },
      { select: el.selectAffilCol, selected: state.affiliationCol },
    ].forEach(function (cfg) {
      cfg.select.innerHTML = '';
      columns.forEach(function (col) {
        var opt = document.createElement('option');
        opt.value = String(col.index);
        opt.textContent = col.letter + ' — ' + col.header;
        if (col.index === cfg.selected) opt.selected = true;
        cfg.select.appendChild(opt);
      });
    });

    var areaColObj = columns.find(function (c) { return c.index === state.areaCol; });
    var affilColObj = columns.find(function (c) { return c.index === state.affiliationCol; });
    el.modeAreaHint.textContent = areaColObj
      ? 'คอลัมน์ ' + areaColObj.letter + ' (' + areaColObj.header + ')'
      : 'เลือกคอลัมน์';
    el.modeAffilHint.textContent = affilColObj
      ? 'คอลัมน์ ' + affilColObj.letter + ' (' + affilColObj.header + ')'
      : 'เลือกคอลัมน์';
  }

  async function refreshGroups() {
    if (!state.arrayBuffer || !state.inspection) return;
    clearError();

    var analysis = await S.analyzeGroups(state.arrayBuffer.slice(0), {
      sheetIndex: state.sheetIndex,
      headerRow: state.headerRow,
      splitCol: getActiveSplitCol(),
      includeBlank: state.includeBlank,
      modeLabel: getModeLabel(),
      filePrefix: getModePrefix(),
    });

    state.analysis = analysis;
    populateColumnDropdowns(analysis.columns);

    el.metricTotalRows.textContent = formatNumber(analysis.totalDataRows);
    el.metricGroupCount.textContent = formatNumber(analysis.groups.length);
    el.metricBlankRows.textContent = formatNumber(analysis.blankRows);
    el.thGroupName.textContent = getModeLabel();

    if (analysis.blankRows > 0) {
      var colLetter = S.colNumberToLetter(getActiveSplitCol());
      el.blankWarning.textContent =
        'พบ ' +
        formatNumber(analysis.blankRows) +
        ' แถวที่คอลัมน์ ' +
        colLetter +
        ' (' +
        getModeLabel() +
        ') ยังว่างอยู่' +
        (state.includeBlank
          ? ' — ระบบจะแยกแถวเหล่านี้เป็นไฟล์ “ไม่ระบุ' + getModeLabel() + '.xlsx”'
          : ' — ระบบจะข้ามแถวเหล่านี้ หรือติ๊กตัวเลือกด้านบนเพื่อรวมเป็นไฟล์แยก');
      el.blankWarning.hidden = false;
    } else {
      el.blankWarning.hidden = true;
    }

    el.btnDownloadZip.disabled = state.isBusy || analysis.groups.length === 0;
    renderGroupsTable();
  }

  function renderGroupsTable() {
    if (!state.analysis) return;
    var q = state.searchQuery.trim().toLowerCase();
    var filtered = state.analysis.groups.filter(function (g) {
      if (!q) return true;
      return (
        g.label.toLowerCase().indexOf(q) !== -1 ||
        g.filename.toLowerCase().indexOf(q) !== -1
      );
    });

    el.groupsTbody.innerHTML = '';

    if (filtered.length === 0) {
      el.emptySearch.hidden = false;
      return;
    }
    el.emptySearch.hidden = true;

    var frag = document.createDocumentFragment();
    filtered.forEach(function (group, idx) {
      var tr = document.createElement('tr');

      var tdIdx = document.createElement('td');
      tdIdx.className = 'col-index';
      tdIdx.textContent = String(idx + 1);
      tr.appendChild(tdIdx);

      var tdName = document.createElement('td');
      var nameText = document.createTextNode(group.label);
      tdName.appendChild(nameText);
      if (group.isBlank) {
        var badge = document.createElement('span');
        badge.className = 'badge-blank';
        badge.textContent = 'ค่าว่าง';
        tdName.appendChild(badge);
      }
      tr.appendChild(tdName);

      var tdCount = document.createElement('td');
      tdCount.className = 'col-count';
      tdCount.textContent = formatNumber(group.count);
      tr.appendChild(tdCount);

      var tdFile = document.createElement('td');
      tdFile.className = 'col-file';
      tdFile.textContent = group.filename;
      tr.appendChild(tdFile);

      var tdAction = document.createElement('td');
      tdAction.className = 'col-action';
      var btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'btn btn-secondary';
      btn.textContent = 'ดาวน์โหลด';
      btn.dataset.key = group.key;
      btn.disabled = state.isBusy;
      btn.addEventListener('click', function () {
        handleDownloadSingle(group, btn);
      });
      tdAction.appendChild(btn);
      tr.appendChild(tdAction);

      frag.appendChild(tr);
    });

    el.groupsTbody.appendChild(frag);
  }

  async function handleDownloadSingle(group, buttonEl) {
    if (state.isBusy || !state.arrayBuffer) return;
    clearError();
    setBusy(true);
    var origText = buttonEl.textContent;
    buttonEl.textContent = 'กำลังสร้าง...';

    try {
      var result = await S.generateSingleGroupFile(
        state.arrayBuffer.slice(0),
        state.inspection.xmlMeta,
        {
          sheetIndex: state.sheetIndex,
          headerRow: state.headerRow,
          splitCol: getActiveSplitCol(),
          groupKey: group.key,
          keepRefSheets: state.keepRefSheets,
        }
      );

      triggerDownload(
        result.data,
        group.filename,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      el.step4.classList.add('is-done');
    } catch (err) {
      console.error(err);
      showError('สร้างไฟล์ไม่สำเร็จ: ' + (err && err.message ? err.message : 'เกิดข้อผิดพลาด'));
    } finally {
      buttonEl.textContent = origText;
      setBusy(false);
    }
  }

  async function handleDownloadZip() {
    if (state.isBusy || !state.analysis || state.analysis.groups.length === 0) return;
    clearError();
    setBusy(true);
    el.progressWrap.hidden = false;
    el.progressFill.style.width = '0%';
    el.progressText.textContent = 'กำลังเตรียมสร้างไฟล์...';

    try {
      var groups = state.analysis.groups;
      var zipBytes = await S.generateZipBundle(
        state.arrayBuffer.slice(0),
        state.inspection.xmlMeta,
        groups,
        {
          sheetIndex: state.sheetIndex,
          headerRow: state.headerRow,
          splitCol: getActiveSplitCol(),
          keepRefSheets: state.keepRefSheets,
        },
        function (progress) {
          var pct = Math.round((progress.current / progress.total) * 100);
          el.progressFill.style.width = pct + '%';
          el.progressText.textContent =
            'กำลังสร้างไฟล์ ' +
            progress.current +
            '/' +
            progress.total +
            ': ' +
            progress.filename +
            ' (' +
            pct +
            '%)';
        }
      );

      var modeSuffix = state.mode === 'area' ? 'แยกตามเขตพื้นที่การศึกษา' : 'แยกตามสังกัด';
      var baseName = state.file ? state.file.name.replace(/\.xlsx$/i, '') : 'นักเรียนซ้ำซ้อน';
      var zipFilename = S.sanitizeFilename(baseName + '_' + modeSuffix) + '.zip';

      triggerDownload(zipBytes, zipFilename, 'application/zip');
      el.progressFill.style.width = '100%';
      el.progressText.textContent = 'เสร็จเรียบร้อย! สร้างไฟล์ทั้งหมด ' + formatNumber(groups.length) + ' ไฟล์';
      el.step4.classList.add('is-done');
    } catch (err) {
      console.error(err);
      showError('สร้างไฟล์ ZIP ไม่สำเร็จ: ' + (err && err.message ? err.message : 'เกิดข้อผิดพลาด'));
      el.progressWrap.hidden = true;
    } finally {
      setBusy(false);
    }
  }

  function setMode(newMode) {
    if (state.mode === newMode) return;
    state.mode = newMode;

    var isArea = newMode === 'area';
    el.modeAreaBtn.classList.toggle('active', isArea);
    el.modeAreaBtn.setAttribute('aria-checked', String(isArea));
    el.modeAffilBtn.classList.toggle('active', !isArea);
    el.modeAffilBtn.setAttribute('aria-checked', String(!isArea));

    el.progressWrap.hidden = true;
    refreshGroups().catch(function (err) {
      console.error(err);
      showError('ไม่สามารถวิเคราะห์กลุ่มข้อมูลได้: ' + err.message);
    });
  }

  // Event bindings
  el.dropZone.addEventListener('click', function () {
    el.fileInput.click();
  });

  el.dropZone.addEventListener('keydown', function (e) {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      el.fileInput.click();
    }
  });

  el.fileInput.addEventListener('change', function () {
    if (el.fileInput.files && el.fileInput.files[0]) {
      handleFileSelected(el.fileInput.files[0]);
    }
  });

  ['dragenter', 'dragover'].forEach(function (evtName) {
    el.dropZone.addEventListener(evtName, function (e) {
      e.preventDefault();
      e.stopPropagation();
      el.dropZone.classList.add('is-dragover');
    });
  });

  ['dragleave', 'drop'].forEach(function (evtName) {
    el.dropZone.addEventListener(evtName, function (e) {
      e.preventDefault();
      e.stopPropagation();
      el.dropZone.classList.remove('is-dragover');
    });
  });

  el.dropZone.addEventListener('drop', function (e) {
    var dt = e.dataTransfer;
    if (dt && dt.files && dt.files[0]) {
      handleFileSelected(dt.files[0]);
    }
  });

  el.btnChangeFile.addEventListener('click', function () {
    el.fileInput.value = '';
    el.fileInput.click();
  });

  el.modeAreaBtn.addEventListener('click', function () {
    setMode('area');
  });

  el.modeAffilBtn.addEventListener('click', function () {
    setMode('affiliation');
  });

  el.selectSheet.addEventListener('change', async function () {
    state.sheetIndex = Number(el.selectSheet.value) || 0;
    var activeSheet = state.inspection.sheets[state.sheetIndex];
    state.headerRow = activeSheet.headerRow || 1;
    state.areaCol = activeSheet.suggestedAreaCol || 15;
    state.affiliationCol = activeSheet.suggestedAffiliationCol || 1;
    populateSheetControls();
    await refreshGroups();
  });

  el.selectHeaderRow.addEventListener('change', async function () {
    state.headerRow = Number(el.selectHeaderRow.value) || 1;
    await refreshGroups();
  });

  el.selectAreaCol.addEventListener('change', async function () {
    state.areaCol = Number(el.selectAreaCol.value) || 15;
    if (state.mode === 'area') {
      await refreshGroups();
    } else {
      populateColumnDropdowns(state.analysis.columns);
    }
  });

  el.selectAffilCol.addEventListener('change', async function () {
    state.affiliationCol = Number(el.selectAffilCol.value) || 1;
    if (state.mode === 'affiliation') {
      await refreshGroups();
    } else {
      populateColumnDropdowns(state.analysis.columns);
    }
  });

  el.optKeepSheets.addEventListener('change', function () {
    state.keepRefSheets = el.optKeepSheets.checked;
  });

  el.optIncludeBlank.addEventListener('change', async function () {
    state.includeBlank = el.optIncludeBlank.checked;
    await refreshGroups();
  });

  el.searchGroups.addEventListener('input', function () {
    state.searchQuery = el.searchGroups.value;
    renderGroupsTable();
  });

  el.btnDownloadZip.addEventListener('click', handleDownloadZip);
})();
