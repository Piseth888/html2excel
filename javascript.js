(() => {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const STORAGE_PREFIX = 'html2excel.records.v1.';
  const state = { workbook: null, sheetName: '', headers: [], rows: [], editingIndex: null, sourceLoaded: false };

  const escapeHtml = (value) => String(value ?? '').replace(/[&<>"']/g, (c) => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const storageKey = (name) => STORAGE_PREFIX + encodeURIComponent(name);
  const showToast = (message) => { const el = $('toast'); el.textContent = message; el.classList.add('show'); clearTimeout(showToast.timer); showToast.timer = setTimeout(() => el.classList.remove('show'), 2600); };
  const setStatus = (message, ready) => { $('dbStatus').textContent = message; $('dbStatusDot').classList.toggle('ready', !!ready); };

  async function loadWorkbook() {
    if (!window.XLSX) throw new Error('The Excel library did not load. Check your internet connection and reload.');
    const response = await fetch('./database.xlsx', { cache: 'no-store' });
    if (!response.ok) throw new Error(`Could not load ./database.xlsx (HTTP ${response.status}).`);
    const bytes = await response.arrayBuffer();
    state.workbook = XLSX.read(bytes, { type: 'array' });
    if (!state.workbook.SheetNames.length) throw new Error('The workbook has no worksheets.');
    $('totalSheets').textContent = state.workbook.SheetNames.length;
    $('sheetSelect').innerHTML = state.workbook.SheetNames.map(n => `<option value="${escapeHtml(n)}">${escapeHtml(n)}</option>`).join('');
    state.sheetName = state.workbook.SheetNames[0];
    loadSelectedSheet();
    state.sourceLoaded = true;
    setStatus('database.xlsx loaded', true);
  }

  function loadSelectedSheet() {
    state.sheetName = $('sheetSelect').value || state.sheetName;
    const sheet = state.workbook.Sheets[state.sheetName];
    const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    state.headers = (matrix[0] || []).map((h, i) => String(h || `Column ${i + 1}`));
    const fromWorkbook = matrix.slice(1).filter(row => row.some(v => v !== '' && v !== null && v !== undefined)).map(row => Object.fromEntries(state.headers.map((h, i) => [h, row[i] ?? ''])));
    const saved = localStorage.getItem(storageKey(state.sheetName));
    state.rows = saved === null ? fromWorkbook : JSON.parse(saved);
    render();
  }

  function persist() {
    localStorage.setItem(storageKey(state.sheetName), JSON.stringify(state.rows));
    render();
  }

  function render() {
    const query = $('searchInput').value.trim().toLowerCase();
    const filtered = state.rows.map((row, index) => ({row, index})).filter(({row}) => !query || state.headers.some(h => String(row[h] ?? '').toLowerCase().includes(query)));
    $('totalRecords').textContent = state.rows.length;
    $('recordCount').textContent = `Showing ${filtered.length} of ${state.rows.length} records`;
    $('tableHead').innerHTML = `<tr>${state.headers.map(h => `<th>${escapeHtml(h)}</th>`).join('')}<th>Actions</th></tr>`;
    $('tableBody').innerHTML = filtered.map(({row, index}) => `<tr>${state.headers.map(h => `<td>${escapeHtml(row[h])}</td>`).join('')}<td><div class="row-actions"><button class="text-action" data-edit="${index}" type="button">Edit</button><button class="text-action delete" data-delete="${index}" type="button">Delete</button></div></td></tr>`).join('');
    $('emptyState').hidden = filtered.length !== 0;
  }

  function openForm(index = null) {
    state.editingIndex = index;
    const editing = index !== null;
    $('formEyebrow').textContent = editing ? 'UPDATE ENTRY' : 'NEW ENTRY';
    $('formTitle').textContent = editing ? 'Edit record' : 'Add record';
    $('formFields').innerHTML = state.headers.map((h, i) => {
      const value = editing ? (state.rows[index][h] ?? '') : '';
      const isGender = h.toLowerCase() === 'gender';
      const control = isGender
        ? `<select name="field_${i}"><option value="">Select…</option>${['Male','Female','Other'].map(v => `<option ${String(value).toLowerCase() === v.toLowerCase() ? 'selected' : ''}>${v}</option>`).join('')}</select>`
        : `<input name="field_${i}" type="text" value="${escapeHtml(value)}" autocomplete="off">`;
      return `<label>${escapeHtml(h)}${control}</label>`;
    }).join('');
    $('recordDialog').showModal();
  }

  function saveRecord(event) {
    event.preventDefault();
    const formData = new FormData($('recordForm'));
    const record = Object.fromEntries(state.headers.map((h, i) => [h, String(formData.get(`field_${i}`) ?? '').trim()]));
    if (state.editingIndex === null) state.rows.push(record); else state.rows[state.editingIndex] = record;
    persist();
    $('recordDialog').close();
    showToast(state.editingIndex === null ? 'Record added and saved in this browser.' : 'Record updated and saved in this browser.');
  }

  function exportWorkbook() {
    const output = XLSX.utils.book_new();
    for (const name of state.workbook.SheetNames) {
      const saved = localStorage.getItem(storageKey(name));
      let data;
      if (name === state.sheetName) data = state.rows;
      else if (saved !== null) data = JSON.parse(saved);
      else {
        const matrix = XLSX.utils.sheet_to_json(state.workbook.Sheets[name], {header:1, defval:''});
        const headers = (matrix[0] || []).map((h, i) => String(h || `Column ${i+1}`));
        data = matrix.slice(1).filter(row => row.some(v => v !== '' && v !== null && v !== undefined)).map(row => Object.fromEntries(headers.map((h,i) => [h,row[i] ?? ''])));
      }
      const matrix = [name === state.sheetName ? state.headers : (XLSX.utils.sheet_to_json(state.workbook.Sheets[name], {header:1, defval:''})[0] || []), ...data.map(row => (name === state.sheetName ? state.headers : Object.keys(row)).map(h => row[h] ?? ''))];
      XLSX.utils.book_append_sheet(output, XLSX.utils.aoa_to_sheet(matrix), name);
    }
    XLSX.writeFile(output, 'database-updated.xlsx');
    showToast('Updated workbook exported.');
  }

  $('addRecordBtn').addEventListener('click', () => openForm());
  $('closeDialogBtn').addEventListener('click', () => $('recordDialog').close());
  $('cancelBtn').addEventListener('click', () => $('recordDialog').close());
  $('recordForm').addEventListener('submit', saveRecord);
  $('searchInput').addEventListener('input', render);
  $('sheetSelect').addEventListener('change', loadSelectedSheet);
  $('exportBtn').addEventListener('click', exportWorkbook);
  $('tableBody').addEventListener('click', (event) => {
    const edit = event.target.closest('[data-edit]');
    const del = event.target.closest('[data-delete]');
    if (edit) openForm(Number(edit.dataset.edit));
    if (del) {
      const index = Number(del.dataset.delete);
      if (confirm('Delete this record? This change will be saved in this browser.')) {
        state.rows.splice(index, 1); persist(); showToast('Record deleted.');
      }
    }
  });

  loadWorkbook().catch(error => {
    console.error(error);
    setStatus('Database could not be loaded', false);
    $('tableBody').innerHTML = '';
    $('emptyState').hidden = false;
    $('emptyState').querySelector('strong').textContent = 'Could not load database.xlsx';
    $('emptyState').querySelector('p').textContent = error.message + ' Open this project through your existing web server, not file://.';
  });
})();
