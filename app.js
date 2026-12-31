(() => {
  'use strict';

  /**
   * State of uploaded files and parsed results.
   * Each entry in `uploadedFiles` stores `{ id, fileName, buffer, className, subjects, error }`.
   */
  const state = {
    uploadedFiles: [],
    classes: [],
    subjects: [], // Array of { key, name }
    matrix: new Map(), // `${subjectKey}__${className}` -> { hasData, filledCount, totalChecked, teacher, sheetName, sampleComments }
  };

  // DOM elements
  const dropZone = document.getElementById('dropZone');
  const fileInput = document.getElementById('fileInput');
  const browseBtn = document.getElementById('browseBtn');
  const gradeInput = document.getElementById('gradeInput');
  const schoolYearInput = document.getElementById('schoolYearInput');
  const semesterSelect = document.getElementById('semesterSelect');
  const checkColInput = document.getElementById('checkColInput');
  const startRowInput = document.getElementById('startRowInput');
  const autoDetectSizeChk = document.getElementById('autoDetectSizeChk');
  const endRowGroup = document.getElementById('endRowGroup');
  const endRowInput = document.getElementById('endRowInput');
  const markCharInput = document.getElementById('markCharInput');
  const rangeBadge = document.getElementById('rangeBadge');
  const reanalyzeBtn = document.getElementById('reanalyzeBtn');
  const clearAllBtn = document.getElementById('clearAllBtn');
  const fileListContainer = document.getElementById('fileListContainer');
  const fileCountLabel = document.getElementById('fileCountLabel');
  const fileChips = document.getElementById('fileChips');

  const kpiSection = document.getElementById('kpiSection');
  const kpiClasses = document.getElementById('kpiClasses');
  const kpiSubjects = document.getElementById('kpiSubjects');
  const kpiDone = document.getElementById('kpiDone');
  const kpiMissing = document.getElementById('kpiMissing');
  const kpiRate = document.getElementById('kpiRate');

  const tablePanel = document.getElementById('tablePanel');
  const emptyState = document.getElementById('emptyState');
  const subjectSearch = document.getElementById('subjectSearch');
  const statusFilter = document.getElementById('statusFilter');
  const highlightMissingChk = document.getElementById('highlightMissingChk');
  const showCountChk = document.getElementById('showCountChk');
  const matrixTable = document.getElementById('matrixTable');
  const matrixThead = document.getElementById('matrixThead');
  const matrixTbody = document.getElementById('matrixTbody');
  const matrixTfoot = document.getElementById('matrixTfoot');

  const exportExcelBtn = document.getElementById('exportExcelBtn');
  const copyTableBtn = document.getElementById('copyTableBtn');

  const detailModal = document.getElementById('detailModal');
  const modalTitle = document.getElementById('modalTitle');
  const modalBody = document.getElementById('modalBody');
  const modalCloseBtn = document.getElementById('modalCloseBtn');
  const toastEl = document.getElementById('toast');

  let toastTimer = null;
  let userEditedMeta = { grade: false, year: false, semester: false, cols: false };

  function showToast(message) {
    toastEl.textContent = message;
    toastEl.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      toastEl.hidden = true;
    }, 2800);
  }

  function getConfig() {
    const rawCols = (checkColInput.value || 'H')
      .toUpperCase()
      .split(/[\s,;]+/)
      .map((c) => c.replace(/[^A-Z]/g, ''))
      .filter(Boolean);
    const cols = Array.from(new Set(rawCols.length > 0 ? rawCols : ['H']));
    const colDisplay = cols.join(', ');

    let startRow = parseInt(startRowInput.value, 10);
    let endRow = parseInt(endRowInput.value, 10);
    if (!Number.isFinite(startRow) || startRow < 1) startRow = 9;
    if (!Number.isFinite(endRow) || endRow < startRow) endRow = Math.max(startRow, 50);

    const autoDetectSize = autoDetectSizeChk.checked;
    endRowGroup.hidden = autoDetectSize;

    checkColInput.value = colDisplay;
    startRowInput.value = startRow;
    endRowInput.value = endRow;

    const markChar = (markCharInput.value || 'x').trim() || 'x';
    rangeBadge.textContent = autoDetectSize
      ? `${colDisplay} (từ dòng ${startRow}, tự dò sĩ số)`
      : `${colDisplay} (dòng ${startRow}:${endRow})`;

    return { col: colDisplay, cols, startRow, endRow, autoDetectSize, markChar };
  }

  function normalizeText(str) {
    return String(str || '').replace(/\s+/g, ' ').trim();
  }

  function getCellText(sheet, cellAddress) {
    const cell = sheet[cellAddress];
    if (!cell || cell.v === undefined || cell.v === null) return '';
    return String(cell.v).trim();
  }

  function extractClassName(workbook, fileName) {
    for (const sheetName of workbook.SheetNames) {
      const sheet = workbook.Sheets[sheetName];
      if (!sheet) continue;

      // Primary cell A6: "Lớp: 6A1"
      const a6 = getCellText(sheet, 'A6');
      const matchA6 = a6.match(/lớp\s*:\s*(.+)/i);
      if (matchA6 && matchA6[1]) {
        return normalizeText(matchA6[1]);
      }

      // Fallback: scan rows 1..8 columns A..H
      for (let r = 1; r <= 8; r++) {
        for (const c of ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']) {
          const val = getCellText(sheet, `${c}${r}`);
          const m = val.match(/lớp\s*:\s*(.+)/i);
          if (m && m[1]) {
            return normalizeText(m[1]);
          }
        }
      }
    }

    // Fallback to filename without extension
    return fileName.replace(/\.(xlsx|xls)$/i, '').trim();
  }

  function extractSubjectInfo(sheet, sheetName) {
    const a5 = getCellText(sheet, 'A5');
    let subjectName = '';
    let teacherName = '';

    if (a5) {
      const subjMatch = a5.match(/môn(?:\s+học)?\s*:\s*([^\-\n]+)/i);
      if (subjMatch && subjMatch[1]) {
        subjectName = normalizeText(subjMatch[1]);
      }
      const gvMatch = a5.match(/gv\s*:\s*(.+)/i);
      if (gvMatch && gvMatch[1]) {
        teacherName = normalizeText(gvMatch[1]);
      }
    }

    if (!subjectName) {
      subjectName = normalizeText(sheetName);
    }

    return {
      key: subjectName.toLocaleUpperCase('vi-VN'),
      name: subjectName,
      teacher: teacherName,
    };
  }

  function getMetaInfo() {
    const grade = normalizeText(gradeInput.value) || '6';
    const schoolYear = normalizeText(schoolYearInput.value) || '2026-2027';
    const semester = normalizeText(semesterSelect.value) || 'I';
    return { grade, schoolYear, semester };
  }

  function extractWorkbookMeta(workbook) {
    let schoolYear = '';
    let semester = '';

    for (const sheetName of workbook.SheetNames) {
      const sheet = workbook.Sheets[sheetName];
      if (!sheet) continue;
      const a4 = getCellText(sheet, 'A4');
      if (a4) {
        const yMatch = a4.match(/năm\s*học\s*:\s*([0-9]{4}\s*-\s*[0-9]{4})/i);
        if (yMatch && yMatch[1]) {
          schoolYear = yMatch[1].replace(/\s+/g, '');
        }
        const sMatch = a4.match(/học\s*kỳ\s*:\s*([^\-\n]+)/i);
        if (sMatch && sMatch[1]) {
          const rawSem = normalizeText(sMatch[1]).toUpperCase();
          if (rawSem === 'II' || rawSem === '2' || rawSem === 'HK2') {
            semester = 'II';
          } else if (rawSem === 'I' || rawSem === '1' || rawSem === 'HK1') {
            semester = 'I';
          }
        }
      }

      if (!semester) {
        const f8 = getCellText(sheet, 'F8').toLowerCase();
        if (f8.includes('hk2')) semester = 'II';
        else if (f8.includes('hk1')) semester = 'I';
      }

      if (schoolYear || semester) break;
    }

    return { schoolYear, semester };
  }

  function getSheetMaxRow(sheet, startRow) {
    let maxRow = startRow;
    if (sheet['!ref']) {
      const decoded = XLSX.utils.decode_range(sheet['!ref']);
      maxRow = Math.max(maxRow, decoded.e.r + 1);
    }
    for (const key of Object.keys(sheet)) {
      if (key.startsWith('!')) continue;
      const m = key.match(/^[A-Z]+(\d+)$/);
      if (m) {
        const r = parseInt(m[1], 10);
        if (r > maxRow) maxRow = r;
      }
    }
    return Math.min(maxRow, 500);
  }

  function detectStudentRows(sheet, config) {
    if (!config.autoDetectSize) {
      const rows = [];
      for (let r = config.startRow; r <= config.endRow; r++) {
        rows.push({
          row: r,
          stt: getCellText(sheet, `A${r}`) || String(r - config.startRow + 1),
          name: getCellText(sheet, `C${r}`),
        });
      }
      return rows;
    }

    const maxRow = getSheetMaxRow(sheet, config.startRow);
    const studentRows = [];

    for (let r = config.startRow; r <= maxRow; r++) {
      const sttVal = getCellText(sheet, `A${r}`);
      const idVal = getCellText(sheet, `B${r}`);
      const nameVal = getCellText(sheet, `C${r}`);
      const dobVal = getCellText(sheet, `D${r}`);

      // Skip signature/footer rows
      if (/người lập biểu|ký và ghi rõ|hiệu trưởng|tổng cộng/i.test(`${sttVal} ${nameVal}`)) {
        continue;
      }

      const isStudent =
        (nameVal !== '' && (/^\d+$/.test(sttVal) || idVal !== '' || dobVal !== '')) ||
        (/^\d+$/.test(sttVal) && (nameVal !== '' || idVal !== ''));

      if (isStudent) {
        studentRows.push({
          row: r,
          stt: sttVal || String(studentRows.length + 1),
          name: nameVal,
        });
      }
    }

    if (studentRows.length === 0) {
      for (let r = config.startRow; r <= config.endRow; r++) {
        studentRows.push({
          row: r,
          stt: getCellText(sheet, `A${r}`) || String(r - config.startRow + 1),
          name: getCellText(sheet, `C${r}`),
        });
      }
    }

    return studentRows;
  }

  function parseWorkbookBuffer(buffer, fileName, config) {
    const workbook = XLSX.read(buffer, { type: 'array' });
    const className = extractClassName(workbook, fileName);
    const meta = extractWorkbookMeta(workbook);
    const subjects = [];
    let detectedClassSize = 0;

    for (const sheetName of workbook.SheetNames) {
      const sheet = workbook.Sheets[sheetName];
      if (!sheet) continue;

      const { key, name, teacher } = extractSubjectInfo(sheet, sheetName);
      const studentRows = detectStudentRows(sheet, config);
      const totalChecked = studentRows.length;
      if (totalChecked > detectedClassSize) {
        detectedClassSize = totalChecked;
      }

      let filledCount = 0;
      let anyDataCount = 0;
      const colCounts = {};
      config.cols.forEach((c) => {
        colCounts[c] = 0;
      });
      const sampleComments = [];
      const missingStudents = [];

      for (const stu of studentRows) {
        const filledInRow = [];
        const missingCols = [];
        for (const c of config.cols) {
          const val = getCellText(sheet, `${c}${stu.row}`);
          if (val !== '') {
            colCounts[c]++;
            filledInRow.push({ col: c, val });
          } else {
            missingCols.push(c);
          }
        }

        if (filledInRow.length > 0) {
          anyDataCount++;
        }

        if (filledInRow.length === config.cols.length) {
          filledCount++;
          if (sampleComments.length < 3) {
            const text =
              config.cols.length > 1
                ? filledInRow.map((item) => `[${item.col}] ${item.val}`).join(' | ')
                : filledInRow[0].val;
            sampleComments.push({ row: stu.row, text });
          }
        } else {
          missingStudents.push({ ...stu, missingCols });
        }
      }

      const isComplete = totalChecked > 0 && filledCount === totalChecked;
      const isPartial = anyDataCount > 0 && filledCount < totalChecked;

      subjects.push({
        key,
        name,
        teacher,
        sheetName,
        hasData: anyDataCount > 0,
        isComplete,
        isPartial,
        filledCount,
        colCounts,
        totalChecked,
        sampleComments,
        missingStudents,
      });
    }

    return { className, classSize: detectedClassSize, meta, subjects };
  }

  function rebuildAggregation() {
    const config = getConfig();
    const classSet = new Set();
    const subjectMap = new Map(); // key -> { key, name }
    const matrix = new Map();

    for (const fileEntry of state.uploadedFiles) {
      if (fileEntry.error) continue;
      classSet.add(fileEntry.className);

      for (const subj of fileEntry.subjects) {
        if (!subjectMap.has(subj.key)) {
          subjectMap.set(subj.key, { key: subj.key, name: subj.name });
        }

        const cellKey = `${subj.key}__${fileEntry.className}`;
        matrix.set(cellKey, {
          hasData: subj.hasData,
          isComplete: subj.isComplete,
          isPartial: subj.isPartial,
          filledCount: subj.filledCount,
          colCounts: subj.colCounts || {},
          totalChecked: subj.totalChecked,
          teacher: subj.teacher,
          sheetName: subj.sheetName,
          sampleComments: subj.sampleComments,
          missingStudents: subj.missingStudents || [],
          fileName: fileEntry.fileName,
        });
      }
    }

    state.classes = Array.from(classSet).sort((a, b) =>
      a.localeCompare(b, 'vi', { numeric: true, sensitivity: 'base' })
    );
    state.subjects = Array.from(subjectMap.values());
    state.matrix = matrix;
    state.config = config;
  }

  function reparseAllFiles() {
    const config = getConfig();
    for (const entry of state.uploadedFiles) {
      try {
        const parsed = parseWorkbookBuffer(entry.buffer, entry.fileName, config);
        entry.className = parsed.className;
        entry.classSize = parsed.classSize;
        entry.subjects = parsed.subjects;
        entry.error = null;
      } catch (err) {
        entry.error = err.message || 'Không thể đọc file';
      }
    }
    rebuildAggregation();
    renderAll();
  }

  async function handleFiles(fileList) {
    const files = Array.from(fileList || []).filter((f) =>
      /\.(xlsx|xls)$/i.test(f.name)
    );
    if (files.length === 0) {
      showToast('Vui lòng chọn file Excel (.xlsx hoặc .xls).');
      return;
    }

    const config = getConfig();
    let addedCount = 0;

    for (const file of files) {
      try {
        const buffer = await file.arrayBuffer();
        const parsed = parseWorkbookBuffer(buffer, file.name, config);

        // Replace if same className or same fileName already exists
        const existingIdx = state.uploadedFiles.findIndex(
          (item) =>
            item.fileName === file.name ||
            (!item.error && item.className === parsed.className)
        );

        const entry = {
          id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
          fileName: file.name,
          buffer,
          className: parsed.className,
          classSize: parsed.classSize,
          meta: parsed.meta,
          subjects: parsed.subjects,
          error: null,
        };

        // Auto-fill grade, schoolYear, semester from first valid file if user hasn't edited
        if (!userEditedMeta.grade) {
          const gradeMatch = parsed.className.match(/^(\d+)/);
          if (gradeMatch) gradeInput.value = gradeMatch[1];
        }
        if (!userEditedMeta.year && parsed.meta?.schoolYear) {
          schoolYearInput.value = parsed.meta.schoolYear;
        }

        if (existingIdx >= 0) {
          state.uploadedFiles[existingIdx] = entry;
        } else {
          state.uploadedFiles.push(entry);
        }
        addedCount++;
      } catch (err) {
        state.uploadedFiles.push({
          id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
          fileName: file.name,
          buffer: null,
          className: file.name,
          subjects: [],
          error: err.message || 'Lỗi đọc file Excel',
        });
      }
    }

    rebuildAggregation();
    renderAll();
    showToast(`Đã xử lý ${addedCount} file Excel.`);
    checkSemesterMismatch();
  }

  function checkSemesterMismatch() {
    const selectedSem = semesterSelect.value;
    const mismatches = state.uploadedFiles.filter(
      (f) => !f.error && f.meta?.semester && f.meta.semester !== selectedSem
    );
    if (mismatches.length === 0) return;

    const targetSem = mismatches[0].meta.semester;
    const semLabel = (s) => (s === 'II' ? 'Học kỳ II' : 'Học kỳ I');

    modalTitle.textContent = '⚠️ Cảnh báo nộp không đúng học kỳ';
    modalBody.innerHTML = `
      <div class="sample-box" style="margin-top:0;border-color:#fca5a5;background:#fef2f2;color:#991b1b;">
        <strong>Bạn đang chọn chế độ ${semLabel(selectedSem)}, nhưng có ${mismatches.length} file tải lên thuộc ${semLabel(targetSem)}:</strong>
        <ul style="margin:8px 0 0;padding-left:18px;max-height:160px;overflow:auto;">
          ${mismatches
            .map(
              (f) =>
                `<li><strong>${escapeHtml(f.className)}</strong> (${escapeHtml(f.fileName)}) — file của <strong>${semLabel(f.meta.semester)}</strong></li>`
            )
            .join('')}
        </ul>
      </div>
      <div style="display:flex;justify-content:flex-end;gap:10px;margin-top:16px;flex-wrap:wrap;">
        <button type="button" class="btn btn-secondary btn-sm" id="dismissWarnBtn">Đóng</button>
        <button type="button" class="btn btn-primary btn-sm" id="switchSemBtn">
          Chuyển sang ${semLabel(targetSem)} &amp; Quét lại
        </button>
      </div>
    `;
    detailModal.hidden = false;

    document.getElementById('dismissWarnBtn').addEventListener('click', () => {
      detailModal.hidden = true;
    });
    document.getElementById('switchSemBtn').addEventListener('click', () => {
      detailModal.hidden = true;
      semesterSelect.value = targetSem;
      if (!userEditedMeta.cols) {
        checkColInput.value = targetSem === 'II' ? 'H, K' : 'H';
      }
      getConfig();
      reparseAllFiles();
      showToast(`Đã chuyển sang ${semLabel(targetSem)} và quét lại.`);
    });
  }

  function removeFile(id) {
    state.uploadedFiles = state.uploadedFiles.filter((f) => f.id !== id);
    rebuildAggregation();
    renderAll();
  }

  function clearAllFiles() {
    state.uploadedFiles = [];
    rebuildAggregation();
    renderAll();
    showToast('Đã xóa tất cả file.');
  }

  function getFilteredSubjects() {
    const keyword = normalizeText(subjectSearch.value).toLocaleLowerCase('vi-VN');
    const filterMode = statusFilter.value;
    const totalClasses = state.classes.length;

    return state.subjects.filter((subj) => {
      if (keyword && !subj.name.toLocaleLowerCase('vi-VN').includes(keyword)) {
        return false;
      }

      if (filterMode === 'all' || totalClasses === 0) return true;

      let doneCount = 0;
      for (const cls of state.classes) {
        const cell = state.matrix.get(`${subj.key}__${cls}`);
        if (cell && cell.isComplete) doneCount++;
      }

      if (filterMode === 'complete') return doneCount === totalClasses;
      if (filterMode === 'incomplete') return doneCount < totalClasses;
      return true;
    });
  }

  function renderFileChips() {
    const count = state.uploadedFiles.length;
    fileListContainer.hidden = count === 0;
    reanalyzeBtn.disabled = count === 0;
    clearAllBtn.disabled = count === 0;

    fileCountLabel.textContent = `${count} file đã tải lên`;
    fileChips.innerHTML = '';

    for (const entry of state.uploadedFiles) {
      const chip = document.createElement('div');
      chip.className = `file-chip${entry.error ? ' has-error' : ''}`;

      const label = document.createElement('span');
      if (entry.error) {
        label.textContent = `${entry.fileName} (${entry.error})`;
      } else {
        const sizeLabel = entry.classSize ? `${entry.classSize} HS · ` : '';
        const wrongSem =
          entry.meta?.semester && entry.meta.semester !== semesterSelect.value
            ? ` · <strong style="color:#dc2626;">⚠️ Sai HK (HK${escapeHtml(entry.meta.semester)})</strong>`
            : '';
        label.innerHTML = `<span class="chip-class">${escapeHtml(entry.className)}</span> · ${escapeHtml(entry.fileName)} (${sizeLabel}${entry.subjects.length} môn)${wrongSem}`;
      }

      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'chip-remove';
      removeBtn.title = 'Gỡ file này';
      removeBtn.textContent = '×';
      removeBtn.addEventListener('click', () => removeFile(entry.id));

      chip.appendChild(label);
      chip.appendChild(removeBtn);
      fileChips.appendChild(chip);
    }
  }

  function renderKpis() {
    const hasData = state.classes.length > 0 && state.subjects.length > 0;
    kpiSection.hidden = !hasData;
    tablePanel.hidden = !hasData;
    emptyState.hidden = hasData;
    exportExcelBtn.disabled = !hasData;
    copyTableBtn.disabled = !hasData;

    if (!hasData) return;

    let totalCells = 0;
    let doneCells = 0;

    for (const subj of state.subjects) {
      for (const cls of state.classes) {
        const cell = state.matrix.get(`${subj.key}__${cls}`);
        if (cell) {
          totalCells++;
          if (cell.isComplete) doneCells++;
        }
      }
    }

    const missingCells = totalCells - doneCells;
    const rate = totalCells > 0 ? Math.round((doneCells / totalCells) * 100) : 0;

    kpiClasses.textContent = state.classes.length;
    kpiSubjects.textContent = state.subjects.length;
    kpiDone.textContent = doneCells;
    kpiMissing.textContent = missingCells;
    kpiRate.textContent = `${rate}%`;
  }

  function renderTable() {
    if (state.classes.length === 0 || state.subjects.length === 0) return;

    matrixTable.classList.toggle('highlight-missing', highlightMissingChk.checked);
    const showCount = showCountChk.checked;
    const markChar = state.config?.markChar || 'x';
    const filteredSubjects = getFilteredSubjects();

    // Header
    const headRow = document.createElement('tr');
    headRow.innerHTML = `
      <th class="col-stt">STT</th>
      <th class="col-subject">Môn học</th>
      ${state.classes.map((cls) => `<th>${escapeHtml(cls)}</th>`).join('')}
      <th class="col-summary">Đã nhập</th>
      <th class="col-summary">Tỷ lệ</th>
    `;
    matrixThead.innerHTML = '';
    matrixThead.appendChild(headRow);

    // Body
    matrixTbody.innerHTML = '';
    const classTotals = new Array(state.classes.length).fill(0);

    filteredSubjects.forEach((subj, idx) => {
      const tr = document.createElement('tr');

      const tdStt = document.createElement('td');
      tdStt.className = 'col-stt';
      tdStt.textContent = idx + 1;
      tr.appendChild(tdStt);

      const tdSubj = document.createElement('td');
      tdSubj.className = 'col-subject';
      tdSubj.textContent = subj.name;
      tr.appendChild(tdSubj);

      let rowDone = 0;
      let rowAvailable = 0;

      state.classes.forEach((cls, clsIdx) => {
        const td = document.createElement('td');
        const cell = state.matrix.get(`${subj.key}__${cls}`);

        if (!cell) {
          td.className = 'cell-status cell-na';
          td.textContent = '—';
          td.title = `Không tìm thấy sheet môn ${subj.name} ở lớp ${cls}`;
        } else {
          rowAvailable++;
          if (cell.isComplete) {
            rowDone++;
            classTotals[clsIdx]++;
            td.className = 'cell-status cell-done';
            td.textContent = showCount
              ? `${cell.filledCount}/${cell.totalChecked}`
              : markChar;
            td.title = `Lớp ${cls} - ${subj.name}: Đã nhập đủ ${cell.filledCount}/${cell.totalChecked} HS`;
          } else if (cell.isPartial) {
            td.className = 'cell-status cell-partial';
            td.textContent = `${cell.filledCount}/${cell.totalChecked}`;
            td.title = `Lớp ${cls} - ${subj.name}: Nhập sót! Mới có ${cell.filledCount}/${cell.totalChecked} HS (thiếu ${cell.totalChecked - cell.filledCount} HS)`;
          } else {
            td.className = 'cell-status cell-missing';
            td.textContent = '';
            td.title = `Lớp ${cls} - ${subj.name}: Chưa nhập dữ liệu (0/${cell.totalChecked} HS)`;
          }

          td.addEventListener('click', () => openCellDetail(subj.name, cls, cell));
        }

        tr.appendChild(td);
      });

      const tdDone = document.createElement('td');
      tdDone.className = 'col-summary';
      tdDone.textContent = `${rowDone}/${rowAvailable}`;
      tr.appendChild(tdDone);

      const tdRate = document.createElement('td');
      tdRate.className = 'col-summary';
      const pct = rowAvailable > 0 ? Math.round((rowDone / rowAvailable) * 100) : 0;
      const pillClass = pct === 100 ? 'rate-100' : pct >= 50 ? 'rate-mid' : 'rate-low';
      tdRate.innerHTML = `<span class="rate-pill ${pillClass}">${pct}%</span>`;
      tr.appendChild(tdRate);

      matrixTbody.appendChild(tr);
    });

    // Footer
    matrixTfoot.innerHTML = '';
    const footRow = document.createElement('tr');
    const totalSubjShown = filteredSubjects.length;
    let grandDone = 0;

    let footHtml = `
      <td class="col-stt"></td>
      <td class="col-subject">Tổng đã nhập theo lớp</td>
    `;
    classTotals.forEach((cnt) => {
      grandDone += cnt;
      footHtml += `<td>${cnt}/${totalSubjShown}</td>`;
    });

    const grandTotal = totalSubjShown * state.classes.length;
    const grandPct = grandTotal > 0 ? Math.round((grandDone / grandTotal) * 100) : 0;
    footHtml += `
      <td class="col-summary">${grandDone}/${grandTotal}</td>
      <td class="col-summary">${grandPct}%</td>
    `;
    footRow.innerHTML = footHtml;
    matrixTfoot.appendChild(footRow);
  }

  function renderAll() {
    renderFileChips();
    renderKpis();
    renderTable();
  }

  function openCellDetail(subjectName, className, cell) {
    const config = state.config || getConfig();
    modalTitle.textContent = `${subjectName} — Lớp ${className}`;

    const statusText = cell.isComplete
      ? '✅ Đã nhập đủ nhận xét'
      : cell.isPartial
        ? `⚠️ Nhập thiếu (${cell.filledCount}/${cell.totalChecked} HS)`
        : '❌ Chưa nhập nhận xét';

    let missingHtml = '';
    if (cell.missingStudents && cell.missingStudents.length > 0 && cell.hasData) {
      const preview = cell.missingStudents.slice(0, 15);
      const remain = cell.missingStudents.length - preview.length;
      missingHtml = `
        <div class="sample-box" style="border-color:#fcd34d;background:#fffbeb;">
          <strong>Danh sách học sinh còn thiếu nhận xét (${cell.missingStudents.length} HS):</strong>
          <ul style="margin:6px 0 0;padding-left:18px;max-height:160px;overflow:auto;">
            ${preview
              .map(
                (s) => {
                  const colNote =
                    s.missingCols && config.cols.length > 1
                      ? ` — <em>thiếu cột ${escapeHtml(s.missingCols.join(', '))}</em>`
                      : '';
                  return `<li>STT ${escapeHtml(s.stt)} (dòng ${s.row}): ${escapeHtml(s.name || 'Không rõ tên')}${colNote}</li>`;
                }
              )
              .join('')}
          </ul>
          ${remain > 0 ? `<div style="margin-top:6px;color:#92400e;">... và ${remain} học sinh khác.</div>` : ''}
        </div>
      `;
    }

    const samplesHtml =
      cell.sampleComments.length > 0
        ? `<div class="sample-box">
            <strong>Mẫu nhận xét ở cột ${config.col}:</strong>
            <ul style="margin:6px 0 0;padding-left:18px;">
              ${cell.sampleComments
                .map(
                  (s) =>
                    `<li>Dòng ${s.row}: ${escapeHtml(s.text)}</li>`
                )
                .join('')}
            </ul>
          </div>`
        : `<div class="sample-box">Cột <code>${config.col}</code> hiện đang trống toàn bộ (${cell.totalChecked} học sinh).</div>`;

    const colBreakdownHtml =
      cell.colCounts && Object.keys(cell.colCounts).length > 1
        ? `<div class="detail-row"><span>Chi tiết theo cột:</span><strong>${Object.entries(
            cell.colCounts
          )
            .map(([col, cnt]) => `Cột ${col}: ${cnt}/${cell.totalChecked}`)
            .join(' · ')}</strong></div>`
        : '';

    modalBody.innerHTML = `
      <div class="detail-list">
        <div class="detail-row"><span>Trạng thái:</span><strong>${statusText}</strong></div>
        <div class="detail-row"><span>Số HS đã nhập / Sĩ số:</span><strong>${cell.filledCount} / ${cell.totalChecked}</strong></div>
        ${colBreakdownHtml}
        <div class="detail-row"><span>Giáo viên (ô A5):</span><span>${escapeHtml(cell.teacher || 'Chưa ghi tên GV')}</span></div>
        <div class="detail-row"><span>Sheet nguồn:</span><span>${escapeHtml(cell.sheetName)}</span></div>
        <div class="detail-row"><span>File nguồn:</span><span>${escapeHtml(cell.fileName)}</span></div>
      </div>
      ${missingHtml}
      ${samplesHtml}
    `;
    detailModal.hidden = false;
  }

  function buildExportRows() {
    const markChar = state.config?.markChar || 'x';
    const showCount = showCountChk.checked;
    const filteredSubjects = getFilteredSubjects();
    const header = ['STT', 'Môn học', ...state.classes, 'Đã nhập', 'Tổng số lớp', 'Tỷ lệ (%)'];
    const rows = [header];

    const classTotals = new Array(state.classes.length).fill(0);

    filteredSubjects.forEach((subj, idx) => {
      const row = [idx + 1, subj.name];
      let rowDone = 0;
      let rowAvail = 0;

      state.classes.forEach((cls, cIdx) => {
        const cell = state.matrix.get(`${subj.key}__${cls}`);
        if (cell && cell.isComplete) {
          row.push(showCount ? `${cell.filledCount}/${cell.totalChecked}` : markChar);
          rowDone++;
          rowAvail++;
          classTotals[cIdx]++;
        } else if (cell && cell.isPartial) {
          row.push(`${cell.filledCount}/${cell.totalChecked}`);
          rowAvail++;
        } else {
          row.push('');
          if (cell) rowAvail++;
        }
      });

      const pct = rowAvail > 0 ? Math.round((rowDone / rowAvail) * 100) : 0;
      row.push(rowDone, rowAvail, `${pct}%`);
      rows.push(row);
    });

    const totalRow = ['', 'Tổng đã nhập', ...classTotals];
    const grandDone = classTotals.reduce((a, b) => a + b, 0);
    const grandAvail = filteredSubjects.length * state.classes.length;
    const grandPct = grandAvail > 0 ? Math.round((grandDone / grandAvail) * 100) : 0;
    totalRow.push(grandDone, grandAvail, `${grandPct}%`);
    rows.push(totalRow);

    return rows;
  }

  function exportToExcel() {
    const { grade, schoolYear, semester } = getMetaInfo();
    const rows = buildExportRows();
    const totalCols = rows[0].length;
    const lastColIdx = totalCols - 1;

    const borderThin = {
      top: { style: 'thin', color: { rgb: '64748B' } },
      bottom: { style: 'thin', color: { rgb: '64748B' } },
      left: { style: 'thin', color: { rgb: '64748B' } },
      right: { style: 'thin', color: { rgb: '64748B' } },
    };

    const semesterText =
      semester === 'I' || semester === 'II' ? `Học kỳ: ${semester}` : semester;

    // Build full sheet AoA: 5 header/spacer rows + table rows
    const sheetData = [
      ['TRƯỜNG THCS AN NHƠN'],
      [],
      [`THỐNG KÊ NHẬP NHẬN XÉT MÔN HỌC KHỐI ${grade.toUpperCase()}`],
      [`Năm học: ${schoolYear} - ${semesterText}`],
      [],
      ...rows,
    ];

    const ws = XLSX.utils.aoa_to_sheet(sheetData);

    // Merge title cells
    ws['!merges'] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: Math.min(3, lastColIdx) } }, // TRƯỜNG THCS AN NHƠN (top-left)
      { s: { r: 2, c: 0 }, e: { r: 2, c: lastColIdx } }, // Center main title
      { s: { r: 3, c: 0 }, e: { r: 3, c: lastColIdx } }, // Center school year & semester
    ];

    // Style top-left school name
    if (ws['A1']) {
      ws['A1'].s = {
        font: { name: 'Times New Roman', sz: 12, bold: true, color: { rgb: '0F172A' } },
        alignment: { horizontal: 'left', vertical: 'center' },
      };
    }

    // Style center title & subtitle
    if (ws['A3']) {
      ws['A3'].s = {
        font: { name: 'Times New Roman', sz: 15, bold: true, color: { rgb: '1E3A8A' } },
        alignment: { horizontal: 'center', vertical: 'center' },
      };
    }
    if (ws['A4']) {
      ws['A4'].s = {
        font: { name: 'Times New Roman', sz: 12, bold: true, italic: true, color: { rgb: '334155' } },
        alignment: { horizontal: 'center', vertical: 'center' },
      };
    }

    const tableStartRow = 5; // 0-indexed (row 6 in Excel)
    const tableEndRow = sheetData.length - 1;
    const classStartCol = 2;
    const classEndCol = 2 + state.classes.length - 1;
    const rateColIdx = lastColIdx;
    const highlightMissing = highlightMissingChk.checked;

    for (let r = tableStartRow; r <= tableEndRow; r++) {
      const isHeader = r === tableStartRow;
      const isFooter = r === tableEndRow;

      for (let c = 0; c < totalCols; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        if (!ws[addr]) {
          ws[addr] = { t: 's', v: '' };
        }

        const cellVal = ws[addr].v;

        if (isHeader) {
          ws[addr].s = {
            font: { name: 'Times New Roman', sz: 11, bold: true, color: { rgb: 'FFFFFF' } },
            fill: { fgColor: { rgb: '1E3A8A' } },
            alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
            border: borderThin,
          };
        } else if (isFooter) {
          ws[addr].s = {
            font: { name: 'Times New Roman', sz: 11, bold: true, color: { rgb: '0F172A' } },
            fill: { fgColor: { rgb: 'E2E8F0' } },
            alignment: {
              horizontal: c === 1 ? 'left' : 'center',
              vertical: 'center',
            },
            border: borderThin,
          };
        } else {
          // Body row
          let fillRgb = 'FFFFFF';
          let fontRgb = '1E293B';
          let isBold = c === 1;
          let horiz = c === 1 ? 'left' : 'center';

          if (c >= classStartCol && c <= classEndCol) {
            const txt = String(cellVal).trim();
            if (txt !== '') {
              const parts = txt.split('/');
              const isPartialCell =
                parts.length === 2 && Number(parts[0]) < Number(parts[1]);
              if (isPartialCell) {
                fillRgb = 'FEF3C7';
                fontRgb = 'B45309';
                isBold = true;
              } else {
                fillRgb = 'DCFCE7';
                fontRgb = '15803D';
                isBold = true;
              }
            } else if (highlightMissing) {
              fillRgb = 'FEF2F2';
              fontRgb = '991B1B';
            }
          } else if (c === rateColIdx) {
            const pctNum = parseInt(String(cellVal), 10);
            isBold = true;
            if (pctNum === 100) {
              fillRgb = 'DCFCE7';
              fontRgb = '15803D';
            } else if (pctNum >= 50) {
              fillRgb = 'FEF3C7';
              fontRgb = 'B45309';
            } else {
              fillRgb = 'FEE2E2';
              fontRgb = 'DC2626';
            }
          } else if (c > classEndCol) {
            fillRgb = 'F8FAFC';
            isBold = true;
          }

          ws[addr].s = {
            font: { name: 'Times New Roman', sz: 11, bold: isBold, color: { rgb: fontRgb } },
            fill: { fgColor: { rgb: fillRgb } },
            alignment: { horizontal: horiz, vertical: 'center' },
            border: borderThin,
          };
        }
      }
    }

    ws['!cols'] = [
      { wch: 6 },
      { wch: 28 },
      ...state.classes.map(() => ({ wch: 9 })),
      { wch: 10 },
      { wch: 12 },
      { wch: 11 },
    ];

    ws['!rows'] = [
      { hpt: 22 },
      { hpt: 8 },
      { hpt: 26 },
      { hpt: 20 },
      { hpt: 10 },
      { hpt: 26 },
      ...rows.slice(1).map(() => ({ hpt: 21 })),
    ];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Thong_ke_nhan_xet');

    const now = new Date();
    const dateStr = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
    XLSX.writeFile(wb, `Thong_ke_nhan_xet_Khoi_${grade}_${dateStr}.xlsx`);
    showToast('Đã xuất file Excel thống kê có định dạng màu sắc & kẻ ô.');
  }

  async function copyTableToClipboard() {
    const rows = buildExportRows();
    const tsv = rows.map((r) => r.join('\t')).join('\n');
    try {
      await navigator.clipboard.writeText(tsv);
      showToast('Đã sao chép bảng! Bạn có thể dán trực tiếp vào Excel.');
    } catch {
      showToast('Trình duyệt không cho phép sao chép tự động.');
    }
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  // Event Listeners
  browseBtn.addEventListener('click', (e) => {
    e.stopPropagation();
    fileInput.click();
  });

  dropZone.addEventListener('click', () => fileInput.click());
  dropZone.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      fileInput.click();
    }
  });

  dropZone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropZone.classList.add('drag-over');
  });

  dropZone.addEventListener('dragleave', () => {
    dropZone.classList.remove('drag-over');
  });

  dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropZone.classList.remove('drag-over');
    if (e.dataTransfer?.files?.length) {
      handleFiles(e.dataTransfer.files);
    }
  });

  fileInput.addEventListener('change', () => {
    if (fileInput.files?.length) {
      handleFiles(fileInput.files);
      fileInput.value = '';
    }
  });

  gradeInput.addEventListener('input', () => {
    userEditedMeta.grade = true;
  });
  schoolYearInput.addEventListener('input', () => {
    userEditedMeta.year = true;
  });
  semesterSelect.addEventListener('change', () => {
    userEditedMeta.semester = true;
    if (!userEditedMeta.cols) {
      checkColInput.value = semesterSelect.value === 'II' ? 'H, K' : 'H';
    }
    getConfig();
    if (state.uploadedFiles.length > 0) {
      reparseAllFiles();
      checkSemesterMismatch();
    }
  });
  checkColInput.addEventListener('input', () => {
    userEditedMeta.cols = true;
  });

  autoDetectSizeChk.addEventListener('change', () => {
    getConfig();
    if (state.uploadedFiles.length > 0) {
      reparseAllFiles();
    }
  });

  reanalyzeBtn.addEventListener('click', () => {
    reparseAllFiles();
    showToast('Đã quét lại dữ liệu theo cấu hình mới.');
  });

  clearAllBtn.addEventListener('click', clearAllFiles);
  subjectSearch.addEventListener('input', renderTable);
  statusFilter.addEventListener('change', renderTable);
  highlightMissingChk.addEventListener('change', renderTable);
  showCountChk.addEventListener('change', renderTable);
  exportExcelBtn.addEventListener('click', exportToExcel);
  copyTableBtn.addEventListener('click', copyTableToClipboard);

  modalCloseBtn.addEventListener('click', () => {
    detailModal.hidden = true;
  });

  detailModal.addEventListener('click', (e) => {
    if (e.target === detailModal) {
      detailModal.hidden = true;
    }
  });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !detailModal.hidden) {
      detailModal.hidden = true;
    }
  });

  // Init badge
  getConfig();
})();
