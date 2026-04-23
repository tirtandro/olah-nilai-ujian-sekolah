/**
 * app-praktik.js — UI Controller for Ujian Praktik
 */

document.addEventListener('DOMContentLoaded', () => {

  const dropzone = document.getElementById('dropzone');
  const fileInput = document.getElementById('file-input');
  const fileListSection = document.getElementById('file-list-section');
  const fileListContainer = document.getElementById('file-list');
  const fileCountBadge = document.getElementById('file-count');
  const btnProcess = document.getElementById('btn-process');
  const btnDownload = document.getElementById('btn-download');
  const btnClear = document.getElementById('btn-clear');
  const actionBar = document.getElementById('action-bar');
  const statsBar = document.getElementById('stats-bar');
  const statStudents = document.getElementById('stat-students');
  const statSubjects = document.getElementById('stat-subjects');
  const previewSection = document.getElementById('preview-section');
  const previewTable = document.getElementById('preview-table');
  const toastContainer = document.getElementById('toast-container');

  let uploadedFiles = [];
  let mergedData = null;

  // --- Dropzone ---
  dropzone.addEventListener('click', () => fileInput.click());
  dropzone.addEventListener('dragover', (e) => { e.preventDefault(); dropzone.classList.add('drag-over'); });
  dropzone.addEventListener('dragleave', () => dropzone.classList.remove('drag-over'));
  dropzone.addEventListener('drop', (e) => { e.preventDefault(); dropzone.classList.remove('drag-over'); handleFiles(e.dataTransfer.files); });
  fileInput.addEventListener('change', (e) => { handleFiles(e.target.files); fileInput.value = ''; });

  btnProcess.addEventListener('click', processFiles);
  btnDownload.addEventListener('click', downloadExcel);
  btnClear.addEventListener('click', clearAll);

  async function handleFiles(fileList) {
    const validExts = ['.xlsx', '.xls'];
    const files = Array.from(fileList);

    for (const file of files) {
      const ext = file.name.substring(file.name.lastIndexOf('.')).toLowerCase();
      if (!validExts.includes(ext)) {
        showToast(`⚠️ "${file.name}" bukan format Excel`, 'error');
        continue;
      }

      if (uploadedFiles.some(f => f.file.name === file.name && f.file.size === file.size)) {
        showToast(`"${file.name}" sudah ada`, 'info');
        continue;
      }

      const id = Date.now().toString() + Math.random().toString(36).substring(2, 8);
      const entry = { file, id, subject: null, records: null, status: 'pending', errorMsg: '' };

      try {
        entry.status = 'processing';
        uploadedFiles.push(entry);
        renderFileList();

        const result = await ExcelParserPraktik.parseFile(file);
        entry.records = result.records;

        if (result.needsColumns) {
          entry.status = 'needs_columns';
          entry.headers = result.headers;
          showToast(`⚠️ "${file.name}" — Pilih kolom Nama dan Nilai secara manual`, 'warning');
        } else if (!result.hasRecords) {
          entry.status = 'error';
          entry.errorMsg = 'Tidak ditemukan data (cek kolom NAMA/NILAI)';
          showToast(`❌ Tidak ada data di "${file.name}"`, 'error');
        } else if (result.subject) {
          entry.subject = result.subject;
          entry.status = 'success';
          showToast(`✅ "${file.name}" → ${result.subject} (${result.records.length} siswa)`, 'success');
        } else {
          entry.status = 'needs_subject';
          showToast(`⚠️ "${file.name}" — masukkan nama mata pelajaran`, 'info');
        }
      } catch (err) {
        entry.status = 'error';
        entry.errorMsg = err.message;
        showToast(`❌ ${err.message}`, 'error');
      }

      renderFileList();
    }
    updateUI();
  }

  async function setColumns(id) {
    const entry = uploadedFiles.find(f => f.id === id);
    if (!entry) return;
    
    const namaCol = parseInt(document.getElementById(`nama-col-${id}`).value, 10);
    const nilaiCol = parseInt(document.getElementById(`nilai-col-${id}`).value, 10);

    if (isNaN(namaCol) || isNaN(nilaiCol) || namaCol === nilaiCol) {
      showToast('⚠️ Pilih kolom Nama dan Nilai yang berbeda', 'error');
      return;
    }

    try {
      const manualCols = { rowIndex: entry.headers.rowIndex, namaCol, nilaiCol };
      const result = await ExcelParserPraktik.parseFile(entry.file, manualCols);
      entry.records = result.records;

      if (!result.hasRecords) {
        showToast(`❌ Masih tidak ditemukan data yang valid`, 'error');
      } else {
        if (result.subject) {
          entry.subject = result.subject;
          entry.status = 'success';
          showToast(`✅ "${entry.file.name}" → ${result.subject} (${result.records.length} siswa)`, 'success');
        } else {
          entry.status = 'needs_subject';
          showToast(`⚠️ "${entry.file.name}" — masukkan nama mapel`, 'info');
        }
      }
    } catch (err) {
      entry.status = 'error';
      entry.errorMsg = err.message;
      showToast(`❌ ${err.message}`, 'error');
    }
    
    resetMerge();
    renderFileList();
    updateUI();
  }
  window._setColumns = setColumns;

  function setSubject(id) {
    const input = document.getElementById(`subject-input-${id}`);
    if (!input) return;
    const val = input.value.trim().toUpperCase();
    if (!val) { showToast('⚠️ Nama mapel kosong', 'error'); input.focus(); return; }
    const entry = uploadedFiles.find(f => f.id === id);
    if (entry) {
      entry.subject = val;
      entry.status = 'success';
      showToast(`✅ "${entry.file.name}" → ${val}`, 'success');
      resetMerge();
      renderFileList();
      updateUI();
    }
  }
  window._setSubject = setSubject;

  function processFiles() {
    const pendingSub = uploadedFiles.filter(f => f.status === 'needs_subject');
    if (pendingSub.length > 0) { showToast(`⚠️ Masukkan nama mapel untuk semua file`, 'error'); return; }

    const validFiles = uploadedFiles.filter(f => f.status === 'success');
    if (validFiles.length === 0) { showToast('Tidak ada file valid', 'error'); return; }

    const parsedFiles = validFiles.map(f => ({ subject: f.subject, records: f.records }));
    mergedData = DataMergerPraktik.merge(parsedFiles);
    const stats = DataMergerPraktik.getStats(mergedData);

    statStudents.textContent = stats.totalStudents;
    statSubjects.textContent = stats.totalSubjects;

    statsBar.classList.remove('hidden');
    renderPreviewTable();
    previewSection.classList.remove('hidden');
    btnDownload.disabled = false;
    showToast(`🎉 Berhasil: ${stats.totalStudents} siswa, ${stats.totalSubjects} mapel`, 'success');
  }

  function downloadExcel() {
    if (!mergedData) return;
    try {
      const fn = DataMergerPraktik.exportToExcel(mergedData);
      showToast(`📥 "${fn}" berhasil dibuat`, 'success');
    } catch (err) {
      showToast(`❌ Gagal: ${err.message}`, 'error');
    }
  }

  function clearAll() {
    uploadedFiles = [];
    mergedData = null;
    renderFileList();
    resetMerge();
    updateUI();
    showToast('🗑️ Data dihapus', 'info');
  }

  function removeFile(id) {
    uploadedFiles = uploadedFiles.filter(f => f.id !== id);
    resetMerge();
    renderFileList();
    updateUI();
  }
  window._removeFile = removeFile;

  function resetMerge() {
    mergedData = null;
    statsBar.classList.add('hidden');
    previewSection.classList.add('hidden');
    previewTable.innerHTML = '';
    btnDownload.disabled = true;
  }

  function renderFileList() {
    if (uploadedFiles.length === 0) { fileListSection.classList.add('hidden'); return; }
    fileListSection.classList.remove('hidden');
    fileCountBadge.textContent = uploadedFiles.length;

    fileListContainer.innerHTML = uploadedFiles.map(f => {
      let statusHtml = '', metaHtml = '', inputHtml = '';

      if (f.status === 'success') {
        statusHtml = `<span class="file-status success">✅ ${f.records.length} siswa</span>`;
        metaHtml = `<span class="file-subject">${f.subject}</span> · ${fmtSize(f.file.size)}`;
      } else if (f.status === 'needs_columns') {
        statusHtml = `<span class="file-status warning">⚠️ Butuh Info Kolom</span>`;
        metaHtml = `Tidak dapat mendeteksi kolom otomatis · ${fmtSize(f.file.size)}`;
        
        let options = f.headers.columns.map(c => `<option value="${c.index}">${c.text}</option>`).join('');
        inputHtml = `
          <div class="column-input-row" style="margin-top: 8px; display: flex; gap: 8px; font-size: 0.85rem;">
            <div>
              <label>Kolom NAMA:</label>
              <select id="nama-col-${f.id}" class="subject-input" style="padding: 4px; border-radius: 4px;">
                <option value="">-- Pilih --</option>
                ${options}
              </select>
            </div>
            <div>
              <label>Kolom NILAI:</label>
              <select id="nilai-col-${f.id}" class="subject-input" style="padding: 4px; border-radius: 4px;">
                <option value="">-- Pilih --</option>
                ${options}
              </select>
            </div>
            <button class="btn btn-primary" style="padding: 4px 12px; font-size: 0.8rem; height: auto;" onclick="window._setColumns('${f.id}')">Simpan</button>
          </div>
        `;
      } else if (f.status === 'needs_subject') {
        statusHtml = `<span class="file-status warning">⚠️ Butuh Mapel</span>`;
        metaHtml = `${f.records.length} siswa terdeteksi · ${fmtSize(f.file.size)}`;
        inputHtml = `<div class="subject-input-row"><input type="text" id="subject-input-${f.id}" class="subject-input" placeholder="Nama Mapel..." onkeydown="if(event.key==='Enter') window._setSubject('${f.id}')"><button class="btn-confirm-subject" onclick="window._setSubject('${f.id}')">✓</button></div>`;
      } else if (f.status === 'error') {
        statusHtml = `<span class="file-status error">❌ Error</span>`;
        metaHtml = `<span style="color:var(--danger);font-size:.78rem">${f.errorMsg}</span>`;
      } else {
        statusHtml = `<span class="file-status processing">⏳...</span>`;
        metaHtml = fmtSize(f.file.size);
      }

      return `<div class="file-item"><span class="file-icon">📊</span><div class="file-info"><div class="file-name">${f.file.name}</div><div class="file-meta">${metaHtml}</div>${inputHtml}</div>${statusHtml}<button class="btn-remove" onclick="window._removeFile('${f.id}')">✕</button></div>`;
    }).join('');
  }

  function renderPreviewTable() {
    if (!mergedData) return;
    const { subjects, rows } = mergedData;
    let html = '<table class="data-table"><thead><tr><th class="th-no">NO</th><th class="th-kode">NAMA</th>';
    subjects.forEach(s => html += `<th class="th-subject">${s}</th>`);
    html += '</tr></thead><tbody>';

    rows.forEach((row, idx) => {
      html += `<tr><td class="td-no">${idx + 1}</td><td class="td-nama">${row.nama}</td>`;
      subjects.forEach(s => {
        const val = row.values[s];
        html += val !== undefined ? `<td>${Number(val).toFixed(2)}</td>` : `<td class="td-empty">—</td>`;
      });
      html += '</tr>';
    });
    previewTable.innerHTML = html + '</tbody></table>';
  }

  function updateUI() {
    const hasFiles = uploadedFiles.length > 0;
    actionBar.classList.toggle('hidden', !hasFiles);
    btnProcess.disabled = !uploadedFiles.some(f => f.status === 'success');
    btnDownload.disabled = !mergedData;
  }

  function showToast(msg, type = 'info') {
    const t = document.createElement('div');
    t.className = `toast toast-${type}`;
    t.innerHTML = `<span class="toast-message">${msg}</span>`;
    toastContainer.appendChild(t);
    setTimeout(() => { t.classList.add('toast-exit'); setTimeout(() => t.remove(), 300); }, 4000);
  }

  function fmtSize(b) {
    return b < 1024 ? b + ' B' : (b / 1024).toFixed(1) + ' KB';
  }
});
