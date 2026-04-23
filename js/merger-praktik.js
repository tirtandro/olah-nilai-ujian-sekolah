/**
 * merger-praktik.js — Data Merge & Excel Export for Ujian Praktik
 * Merges by student NAME instead of KODE+NO.
 */

const DataMergerPraktik = (() => {

  /**
   * Merge parsed results using student name as primary key.
   */
  function merge(parsedFiles) {
    // Gunakan Set untuk memastikan tidak ada duplikat mata pelajaran
    const subjects = [...new Set(parsedFiles.map(f => f.subject))];
    const dataMap = new Map();

    for (const file of parsedFiles) {
      for (const record of file.records) {
        const key = record.nama;
        if (!dataMap.has(key)) {
          dataMap.set(key, { nama: record.nama, values: {} });
        }
        // Jika ada nilai ganda untuk mapel yang sama (dari file berbeda),
        // nilai ini akan ditimpa atau digabungkan ke kolom yang sama.
        dataMap.get(key).values[file.subject] = record.nilai;
      }
    }

    // Sort alphabetically by name
    const rows = Array.from(dataMap.values()).sort((a, b) =>
      a.nama.localeCompare(b.nama, 'id')
    );

    return { subjects, rows };
  }

  /**
   * Export to Excel with download.
   */
  function exportToExcel(mergedData) {
    const { subjects, rows } = mergedData;
    const wsData = [];

    // Header row 1: subject names (digeser 2 kolom untuk NO dan NAMA)
    wsData.push(['', '', ...subjects]);
    // Header row 2: NO, NAMA, NILAI labels
    wsData.push(['NO', 'NAMA', ...subjects.map(() => 'NILAI')]);

    // Data rows
    rows.forEach((row, idx) => {
      wsData.push([
        idx + 1,
        row.nama,
        ...subjects.map(s => row.values[s] !== undefined ? row.values[s] : '')
      ]);
    });

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(wsData);

    ws['!cols'] = [
      { wch: 6 },
      { wch: 30 },
      ...subjects.map(s => ({ wch: Math.max(String(s).length + 2, 12) }))
    ];

    XLSX.utils.book_append_sheet(wb, ws, 'Rekap Praktik');

    const now = new Date();
    const dateStr = now.getFullYear() + '-' + String(now.getMonth() + 1).padStart(2, '0') + '-' + String(now.getDate()).padStart(2, '0');
    const filename = `Rekap_Nilai_Praktik_${dateStr}.xlsx`;

    try {
      XLSX.writeFile(wb, filename);
    } catch (e) {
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
      setTimeout(() => { document.body.removeChild(a); URL.revokeObjectURL(url); }, 0);
    }

    return filename;
  }

  function getStats(mergedData) {
    return {
      totalStudents: mergedData.rows.length,
      totalSubjects: mergedData.subjects.length
    };
  }

  return { merge, exportToExcel, getStats };

})();
