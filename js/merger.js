/**
 * merger.js — Data Merge & Excel Export Engine
 */

const DataMerger = (() => {

  /**
   * Merge parsed results from multiple files into a unified wide-format table.
   * @param {Array<{subject: string, records: Array<{kode: string, no: number, nilai: number}>}>} parsedFiles
   * @param {string[]} kodeOrder - Urutan kustom untuk KODE
   * @returns {{subjects: string[], rows: Array<{kode: string, no: number, values: Object}>}}
   */
  function merge(parsedFiles, kodeOrder = []) {
    const subjects = parsedFiles.map(f => f.subject);
    const dataMap = new Map();

    for (const file of parsedFiles) {
      for (const record of file.records) {
        const key = `${record.kode}-${record.no}`;
        if (!dataMap.has(key)) {
          dataMap.set(key, { kode: record.kode, no: record.no, values: {} });
        }
        dataMap.get(key).values[file.subject] = record.nilai;
      }
    }

    // Sort logic
    const rows = Array.from(dataMap.values()).sort((a, b) => {
      // Jika ada urutan kustom
      if (kodeOrder && kodeOrder.length > 0) {
        const idxA = kodeOrder.indexOf(a.kode);
        const idxB = kodeOrder.indexOf(b.kode);
        
        // Jika keduanya ada di list urutan
        if (idxA !== -1 && idxB !== -1) {
          if (idxA !== idxB) return idxA - idxB;
          return a.no - b.no;
        }
        // Jika salah satu tidak ada, yang ada di list diutamakan
        if (idxA !== -1) return -1;
        if (idxB !== -1) return 1;
      }

      // Default: Alfabetis KODE, lalu Numerik NO
      if (a.kode < b.kode) return -1;
      if (a.kode > b.kode) return 1;
      return a.no - b.no;
    });

    return { subjects, rows };
  }

  /**
   * Export merged data to an Excel file (.xlsx) and trigger download.
   * @param {{subjects: string[], rows: Array}} mergedData
   */
  function exportToExcel(mergedData) {
    const { subjects, rows } = mergedData;

    // Build worksheet data
    const wsData = [];

    // Header Baris 1: Nama Mata Pelajaran
    // Kolom KODE dan NO dikosongkan di baris pertama agar Mapel sejajar dengan nilainya
    const header1 = ['', '', ...subjects];
    wsData.push(header1);

    // Header Baris 2: KODE, NO, dan label "NILAI" untuk tiap mapel
    const header2 = ['KODE', 'NO', ...subjects.map(() => 'NILAI')];
    wsData.push(header2);

    // Data rows
    for (const row of rows) {
      const dataRow = [
        row.kode,
        row.no,
        ...subjects.map(s => row.values[s] !== undefined ? row.values[s] : '')
      ];
      wsData.push(dataRow);
    }

    // Create workbook
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(wsData);

    // Merge cells untuk header Mata Pelajaran (opsional tapi lebih rapi)
    // Jika ingin digabung, bisa ditambahkan di sini, tapi AO_TO_SHEET sudah cukup untuk format wide dasar.

    // Set column widths
    const colWidths = [
      { wch: 10 },  // KODE
      { wch: 8 },   // NO
      ...subjects.map(s => ({ wch: Math.max(String(s).length + 2, 12) }))
    ];
    ws['!cols'] = colWidths;

    XLSX.utils.book_append_sheet(wb, ws, 'Rekap Nilai');

    // Generate filename
    const now = new Date();
    const dateStr = now.getFullYear() + '-' + String(now.getMonth() + 1).padStart(2, '0') + '-' + String(now.getDate()).padStart(2, '0');
    const filename = `Rekap_Nilai_Ujian_${dateStr}.xlsx`;

    // Download menggunakan SheetJS writeFile (pastikan parameter filename benar)
    try {
      XLSX.writeFile(wb, filename);
    } catch (e) {
      console.error("Gagal mendownload via writeFile, mencoba manual blob...", e);
      // Fallback: Manual Blob download
      const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'binary' });
      function s2ab(s) {
        const buf = new ArrayBuffer(s.length);
        const view = new Uint8Array(buf);
        for (let i = 0; i < s.length; i++) view[i] = s.charCodeAt(i) & 0xFF;
        return buf;
      }
      const blob = new Blob([s2ab(wbout)], { type: "application/octet-stream" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      setTimeout(() => {
        document.body.removeChild(a);
        window.URL.revokeObjectURL(url);
      }, 0);
    }

    return filename;
  }

  /**
   * Get statistics from merged data.
   */
  function getStats(mergedData) {
    const { subjects, rows } = mergedData;
    const uniqueKodes = new Set(rows.map(r => r.kode));

    return {
      totalStudents: rows.length,
      totalSubjects: subjects.length,
      totalKodes: uniqueKodes.size,
      kodes: Array.from(uniqueKodes).sort()
    };
  }

  return { merge, exportToExcel, getStats };

})();
