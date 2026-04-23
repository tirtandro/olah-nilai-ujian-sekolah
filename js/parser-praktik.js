/**
 * parser-praktik.js — Excel Parsing Engine for Ujian Praktik
 * Parses Excel files using student NAME as primary key.
 * NILAI column position can vary between files.
 */

const ExcelParserPraktik = (() => {

  /**
   * Parse a single Excel file for praktik exam data.
   * @param {File} file
   * @param {{rowIndex: number, namaCol: number, nilaiCol: number}} manualCols
   * @returns {Promise<{subject: string|null, records: Array<{nama: string, nilai: number}>, hasRecords: boolean, needsColumns?: boolean, headers?: any}>}
   */
  async function parseFile(file, manualCols = null) {
    const data = await readFileAsArrayBuffer(file);
    const workbook = XLSX.read(data, { type: 'array' });
    
    let subject = null;
    let records = [];
    let allRawRows = [];
    let headers = null;

    // Loop melalui semua sheet
    for (const sheetName of workbook.SheetNames) {
      const sheet = workbook.Sheets[sheetName];
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      allRawRows = allRawRows.concat(rows); // Simpan untuk fallback manual

      // Coba deteksi mapel jika belum ketemu
      if (!subject) {
        subject = detectSubject(rows);
      }

      let sheetRecords = [];
      if (manualCols) {
        sheetRecords = extractRecordsManual(rows, manualCols);
      } else {
        sheetRecords = extractRecords(rows);
      }
      
      records = records.concat(sheetRecords);

      // Jika auto-detect gagal dan belum ada headers, cari dari sheet ini
      if (!manualCols && sheetRecords.length === 0 && !headers) {
        const potential = findPotentialHeaders(rows);
        if (potential && potential.columns.length > 2) {
            headers = potential;
        }
      }
    }

    if (records.length === 0) {
      // Jika di semua sheet tidak ada data, kembalikan info untuk manual select
      return { subject, records: [], hasRecords: false, needsColumns: true, headers, rawRows: allRawRows };
    }

    return { subject, records, hasRecords: true };
  }

  function readFileAsArrayBuffer(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => resolve(new Uint8Array(e.target.result));
      reader.onerror = () => reject(new Error('Gagal membaca file'));
      reader.readAsArrayBuffer(file);
    });
  }

  /**
   * Detect subject name — same logic, scan for "Mata Ujian : ..."
   */
  function detectSubject(rows) {
    for (let i = 0; i < rows.length; i++) {
      for (let j = 0; j < rows[i].length; j++) {
        const cell = String(rows[i][j]).trim();
        const match = cell.match(/mata\s*ujian\s*:\s*(.+)/i);
        if (match) return match[1].trim().toUpperCase();
      }
    }
    return null;
  }

  /**
   * Extract records by finding header rows with NAMA and NILAI columns.
   * Handles varying column positions between files.
   */
  function extractRecords(rows) {
    const records = [];
    let i = 0;

    while (i < rows.length) {
      const headerInfo = findHeaderRow(rows, i);
      if (!headerInfo) break;

      const { rowIndex, namaCol, nilaiCol } = headerInfo;
      let j = rowIndex + 1;

      while (j < rows.length) {
        const row = rows[j];
        if (!row || isBlankRow(row)) { j++; continue; }

        // Check if this is another header row (next block)
        if (isHeaderRow(row)) break;

        const nama = String(row[namaCol] || '').trim();
        const nilai = parseNumeric(row[nilaiCol]);

        // Valid row: has a non-empty name and a numeric value
        if (nama && nama.length > 1 && nilai !== null) {
          records.push({ nama: nama.toUpperCase(), nilai });
        } else if (!nama && nilai === null) {
          // Completely empty data row — might be end of block
          // Keep scanning for a few rows in case it's just a gap
        }

        j++;
      }

      i = j;
    }

    return records;
  }

  /**
   * Find header row containing NAMA and NILAI (or NILAI-like column).
   * Flexible matching for various column name variations.
   */
  function findHeaderRow(rows, start) {
    for (let i = start; i < rows.length; i++) {
      const row = rows[i];
      if (!row || row.length === 0) continue;

      let namaCol = -1, nilaiCol = -1;

      for (let j = 0; j < row.length; j++) {
        const val = String(row[j]).trim().toUpperCase();

        // Match NAMA variations
        if (val === 'NAMA' || val === 'NAMA SISWA' || val === 'NAMA PESERTA' || val === 'NAMA MURID') {
          namaCol = j;
        }

        // Match NILAI variations
        if (val === 'NILAI' || val === 'NILAI AKHIR' || val === 'NILAI PRAKTIK' || val === 'NA' || val === 'SKOR') {
          nilaiCol = j;
        }
      }

      // Must have both NAMA and NILAI
      if (namaCol >= 0 && nilaiCol >= 0) {
        return { rowIndex: i, namaCol, nilaiCol };
      }
    }
    return null;
  }

  function isHeaderRow(row) {
    if (!row) return false;
    const text = row.map(c => String(c).trim().toUpperCase()).join(' ');
    return text.includes('NAMA') && (text.includes('NILAI') || text.includes('SKOR') || text.includes('NA'));
  }

  function isBlankRow(row) {
    if (!row) return true;
    return row.every(cell => String(cell).trim() === '');
  }

  function parseNumeric(val) {
    if (val === '' || val === null || val === undefined) return null;
    const num = Number(val);
    return isNaN(num) ? null : num;
  }

  function extractRecordsManual(rows, manualCols) {
    const records = [];
    const { rowIndex, namaCol, nilaiCol } = manualCols;
    let j = rowIndex + 1;

    while (j < rows.length) {
      const row = rows[j];
      if (!row || isBlankRow(row)) { j++; continue; }

      // Check if this is another header row
      if (isHeaderRow(row)) break;

      const nama = String(row[namaCol] || '').trim();
      const nilai = parseNumeric(row[nilaiCol]);

      if (nama && nama.length > 1 && nilai !== null) {
        records.push({ nama: nama.toUpperCase(), nilai });
      }
      j++;
    }
    return records;
  }

  function findPotentialHeaders(rows) {
    let bestRowIndex = 0;
    let maxCols = 0;
    // Scan up to first 30 rows to find the row with the most text columns
    for (let i = 0; i < Math.min(rows.length, 30); i++) {
      const row = rows[i];
      if (!row) continue;
      const count = row.filter(c => typeof c === 'string' && c.trim() !== '').length;
      if (count > maxCols) {
        maxCols = count;
        bestRowIndex = i;
      }
    }
    const headerRow = rows[bestRowIndex] || [];
    return {
      rowIndex: bestRowIndex,
      columns: headerRow.map((c, i) => ({ index: i, text: String(c || `Kolom ${i+1}`).trim() }))
    };
  }

  // Export raw extract function as well so app.js can re-run it
  return { parseFile, extractRecordsManual };

})();
