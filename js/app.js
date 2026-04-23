/**
 * app.js — Main UI Controller
 */

document.addEventListener('DOMContentLoaded', () => {

  // --- DOM Elements ---
  const dropzone = document.getElementById('dropzone');
  const fileInput = document.getElementById('file-input');
  const fileListSection = document.getElementById('file-list-section');
  const fileListContainer = document.getElementById('file-list');
  const fileCountBadge = document.getElementById('file-count');
  const sortSection = document.getElementById('sort-section');
  const kodeSortContainer = document.getElementById('kode-sort-container');
  const btnProcess = document.getElementById('btn-process');
  const btnDownload = document.getElementById('btn-download');
  const btnClear = document.getElementById('btn-clear');
  const actionBar = document.getElementById('action-bar');
  const statsBar = document.getElementById('stats-bar');
  const statStudents = document.getElementById('stat-students');
  const statSubjects = document.getElementById('stat-subjects');
  const statKodes = document.getElementById('stat-kodes');
  const previewSection = document.getElementById('preview-section');
  const previewTable = document.getElementById('preview-table');
  const toastContainer = document.getElementById('toast-container');

  // --- State ---
  let uploadedFiles = []; // Array of { file, id, subject, records, status }
  let mergedData = null;
  let customKodeOrder = []; // Array of strings (e.g. ['R', 'S'])

  // --- Dropzone Events ---
  dropzone.addEventListener('click', () => fileInput.click());

  dropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropzone.classList.add('drag-over');
  });

  dropzone.addEventListener('dragleave', () => {
    dropzone.classList.remove('drag-over');
  });

  dropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropzone.classList.remove('drag-over');
    handleFiles(e.dataTransfer.files);
  });

  fileInput.addEventListener('change', (e) => {
    handleFiles(e.target.files);
    fileInput.value = '';
  });

  // --- Button Events ---
  btnProcess.addEventListener('click', processFiles);
  btnDownload.addEventListener('click', downloadExcel);
  btnClear.addEventListener('click', clearAll);

  // --- Handle uploaded files ---
  async function handleFiles(fileList) {
    const validExts = ['.xlsx', '.xls'];
    const files = Array.from(fileList);

    for (const file of files) {
      const ext = file.name.substring(file.name.lastIndexOf('.')).toLowerCase();
      if (!validExts.includes(ext)) {
        showToast(`⚠️ File "${file.name}" bukan format Excel`, 'error');
        continue;
      }

      if (uploadedFiles.some(f => f.file.name === file.name && f.file.size === file.size)) {
        showToast(`File "${file.name}" sudah ada`, 'info');
        continue;
      }

      const id = Date.now().toString() + Math.random().toString(36).substring(2, 8);
      const entry = { file, id, subject: null, records: null, status: 'pending', errorMsg: '' };

      try {
        entry.status = 'processing';
        uploadedFiles.push(entry);
        renderFileList();

        const result = await ExcelParser.parseFile(file);
        entry.records = result.records;

        if (!result.hasRecords) {
          entry.status = 'error';
          entry.errorMsg = 'Tidak ditemukan data nilai';
          showToast(`❌ Tidak ditemukan data nilai di "${file.name}"`, 'error');
        } else if (result.subject) {
          entry.subject = result.subject;
          entry.status = 'success';
          showToast(`✅ "${file.name}" → ${result.subject}`, 'success');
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

    updateDetectedKodes();
    updateUI();
  }

  // --- Detect unique KODEs and setup sorting UI ---
  function updateDetectedKodes() {
    const kodes = new Set();
    uploadedFiles.forEach(f => {
      if (f.records) {
        f.records.forEach(r => kodes.add(r.kode));
      }
    });

    const sortedDetected = Array.from(kodes).sort();
    
    // Maintain existing order if possible
    const newOrder = [];
    customKodeOrder.forEach(k => {
      if (sortedDetected.includes(k)) newOrder.push(k);
    });
    sortedDetected.forEach(k => {
      if (!newOrder.includes(k)) newOrder.push(k);
    });

    customKodeOrder = newOrder;
    renderSortUI();
  }

  let sortableInstance = null;

  function renderSortUI() {
    if (customKodeOrder.length <= 1) {
      sortSection.classList.add('hidden');
      return;
    }

    sortSection.classList.remove('hidden');
    kodeSortContainer.innerHTML = customKodeOrder.map((kode, index) => `
      <div class="kode-badge-item" data-kode="${kode}">
        <span class="index">${index + 1}</span>
        <span class="label">${kode}</span>
      </div>
    `).join('');

    // Inisialisasi SortableJS jika belum ada
    if (!sortableInstance) {
      sortableInstance = new Sortable(kodeSortContainer, {
        animation: 150,
        ghostClass: 'sortable-ghost',
        chosenClass: 'sortable-chosen',
        dragClass: 'sortable-drag',
        onEnd: function() {
          // Update order state berdasarkan urutan baru di DOM
          const items = kodeSortContainer.querySelectorAll('.kode-badge-item');
          customKodeOrder = Array.from(items).map(el => el.dataset.kode);
          
          // Render ulang untuk memperbarui nomor indeks
          renderSortUI();
          
          // Re-process preview jika sudah ada data
          if (mergedData) processFiles();
        }
      });
    }
  }

  // --- Set subject name manually ---
  function setSubject(id) {
    const input = document.getElementById(`subject-input-${id}`);
    if (!input) return;
    const val = input.value.trim().toUpperCase();
    if (!val) {
      showToast('⚠️ Nama mata pelajaran tidak boleh kosong', 'error');
      input.focus();
      return;
    }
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

  // --- Process / Merge ---
  function processFiles() {
    const validFiles = uploadedFiles.filter(f => f.status === 'success');
    const pendingSubject = uploadedFiles.filter(f => f.status === 'needs_subject');

    if (pendingSubject.length > 0) {
      showToast(`⚠️ Masukkan nama mapel untuk semua file dulu`, 'error');
      return;
    }

    if (validFiles.length === 0) {
      showToast('Tidak ada file valid untuk diproses', 'error');
      return;
    }

    const parsedFiles = validFiles.map(f => ({
      subject: f.subject,
      records: f.records
    }));

    mergedData = DataMerger.merge(parsedFiles, customKodeOrder);
    const stats = DataMerger.getStats(mergedData);

    statStudents.textContent = stats.totalStudents;
    statSubjects.textContent = stats.totalSubjects;
    statKodes.textContent = stats.kodes.join(', ');

    statsBar.classList.remove('hidden');
    renderPreviewTable();
    previewSection.classList.remove('hidden');
    btnDownload.disabled = false;
    showToast(`🎉 Berhasil menggabungkan data`, 'success');
  }

  // --- Download ---
  function downloadExcel() {
    if (!mergedData) return;
    try {
      const filename = DataMerger.exportToExcel(mergedData);
      showToast(`📥 File "${filename}" berhasil dibuat`, 'success');
    } catch (err) {
      console.error(err);
      showToast(`❌ Gagal download: ${err.message}`, 'error');
    }
  }

  // --- Clear ---
  function clearAll() {
    uploadedFiles = [];
    mergedData = null;
    customKodeOrder = [];
    renderFileList();
    renderSortUI();
    resetMerge();
    updateUI();
    showToast('🗑️ Semua data telah dihapus', 'info');
  }

  // --- Remove single file ---
  function removeFile(id) {
    uploadedFiles = uploadedFiles.filter(f => f.id !== id);
    updateDetectedKodes();
    resetMerge();
    renderFileList();
    updateUI();
  }

  function resetMerge() {
    mergedData = null;
    statsBar.classList.add('hidden');
    previewSection.classList.add('hidden');
    previewTable.innerHTML = '';
    btnDownload.disabled = true;
  }

  // --- Render file list ---
  function renderFileList() {
    if (uploadedFiles.length === 0) {
      fileListSection.classList.add('hidden');
      return;
    }
    fileListSection.classList.remove('hidden');
    fileCountBadge.textContent = uploadedFiles.length;

    fileListContainer.innerHTML = uploadedFiles.map(f => {
      let statusHtml = '';
      let metaHtml = '';
      let subjectInputHtml = '';

      if (f.status === 'success') {
        statusHtml = `<span class="file-status success">✅ ${f.records.length} data</span>`;
        metaHtml = `<span class="file-subject">${f.subject}</span> · ${formatFileSize(f.file.size)}`;
      } else if (f.status === 'needs_subject') {
        statusHtml = `<span class="file-status warning">⚠️ Butuh Mapel</span>`;
        metaHtml = formatFileSize(f.file.size);
        subjectInputHtml = `
          <div class="subject-input-row">
            <input type="text" id="subject-input-${f.id}" class="subject-input" placeholder="Nama Mapel..." onkeydown="if(event.key==='Enter') window._setSubject('${f.id}')">
            <button class="btn-confirm-subject" onclick="window._setSubject('${f.id}')">✓</button>
          </div>
        `;
      } else if (f.status === 'error') {
        statusHtml = `<span class="file-status error">❌ Error</span>`;
        metaHtml = `<span style="color:var(--danger);font-size:.78rem">${f.errorMsg}</span>`;
      } else {
        statusHtml = `<span class="file-status processing">⏳...</span>`;
        metaHtml = formatFileSize(f.file.size);
      }

      return `
        <div class="file-item">
          <span class="file-icon">📊</span>
          <div class="file-info">
            <div class="file-name">${f.file.name}</div>
            <div class="file-meta">${metaHtml}</div>
            ${subjectInputHtml}
          </div>
          ${statusHtml}
          <button class="btn-remove" onclick="window._removeFile('${f.id}')">✕</button>
        </div>
      `;
    }).join('');
  }
  window._removeFile = removeFile;

  // --- Render preview table ---
  function renderPreviewTable() {
    if (!mergedData) return;
    const { subjects, rows } = mergedData;
    let html = '<table class="data-table"><thead><tr>';
    html += '<th class="th-kode">KODE</th><th class="th-no">NO</th>';
    subjects.forEach(s => html += `<th class="th-subject">${s}</th>`);
    html += '</tr></thead><tbody>';

    let prevKode = '';
    rows.forEach(row => {
      const isNewKode = row.kode !== prevKode;
      const trClass = isNewKode ? ' class="kode-group-first"' : '';
      prevKode = row.kode;
      html += `<tr${trClass}><td class="td-kode">${row.kode}</td><td class="td-no">${row.no}</td>`;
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

  function showToast(message, type = 'info') {
    const toast = document.createElement('div');
    toast.className = `toast toast-${type}`;
    toast.innerHTML = `<span class="toast-message">${message}</span>`;
    toastContainer.appendChild(toast);
    setTimeout(() => {
      toast.classList.add('toast-exit');
      setTimeout(() => toast.remove(), 300);
    }, 4000);
  }

  function formatFileSize(bytes) {
    if (bytes < 1024) return bytes + ' B';
    return (bytes / 1024).toFixed(1) + ' KB';
  }
});
