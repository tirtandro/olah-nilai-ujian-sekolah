/**
 * parser.js — Excel Parsing Engine
 * Parses Excel files to extract subject name and score records.
 */

const ExcelParser = (() => {

  /**
   * Parse a single Excel file and extract subject + records.
   * @param {File} file
   * @returns {Promise<{subject: string, records: Array<{kode: string, no: number, nilai: number}>}>}
   */
  async function parseFile(file) {
    const data = await readFileAsArrayBuffer(file);
    const workbook = XLSX.read(data, { type: 'array' });

    // Only process the first sheet
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];

    // Convert to array of arrays (each row is an array of cell values)
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

    const subject = detectSubject(rows);
    const records = extractRecords(rows);

    return { subject, records, hasRecords: records.length > 0 };
  }

  /**
   * Read file as ArrayBuffer.
   */
  function readFileAsArrayBuffer(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => resolve(new Uint8Array(e.target.result));
      reader.onerror = () => reject(new Error('Gagal membaca file'));
      reader.readAsArrayBuffer(file);
    });
  }

  /**
   * Detect subject name from "Mata Ujian : ..." text.
   * Scans all rows and cells, returns the first match.
   */
  function detectSubject(rows) {
    for (let i = 0; i < rows.length; i++) {
      for (let j = 0; j < rows[i].length; j++) {
        const cell = String(rows[i][j]).trim();
        // Match variations: "Mata Ujian : X", "Mata Ujian: X", "Mata Ujian :X"
        const match = cell.match(/mata\s*ujian\s*:\s*(.+)/i);
        if (match) {
          return match[1].trim().toUpperCase();
        }
      }
    }
    return null;
  }

  /**
   * Extract all score records from the sheet.
   * Handles multiple table blocks (different KODE groups).
   */
  function extractRecords(rows) {
    const records = [];
    let i = 0;

    while (i < rows.length) {
      // Find the next header row containing KODE and NO
      const headerInfo = findHeaderRow(rows, i);
      if (!headerInfo) break;

      const { rowIndex, kodeCol, noCol, nilaiCol } = headerInfo;

      // Extract data rows after header
      let lastKode = '';
      let j = rowIndex + 1;

      while (j < rows.length) {
        const row = rows[j];

        // Check if NO column has a valid number
        const noVal = parseNumeric(row[noCol]);
        if (noVal === null || isNaN(noVal)) {
          // Not a data row — might be a gap or footer
          // Check if this could be another header (for next block)
          if (isHeaderRow(rows[j])) break;
          // Skip blank/footer rows
          j++;
          // If we've had data and hit multiple blanks, break out
          if (records.length > 0 && isBlankRow(row)) {
            j++;
            break;
          }
          continue;
        }

        // Get KODE — might be empty if merged cell
        let kode = String(row[kodeCol] || '').trim().toUpperCase();
        if (kode) {
          lastKode = kode;
        } else {
          kode = lastKode;
        }

        // Get NILAI
        const nilai = parseNumeric(row[nilaiCol]);

        if (kode && nilai !== null) {
          records.push({
            kode: kode,
            no: Math.round(noVal),
            nilai: nilai
          });
        }

        j++;
      }

      i = j;
    }

    return records;
  }

  /**
   * Find the next header row starting from index `start`.
   * Returns column indices for KODE, NO, NILAI.
   */
  function findHeaderRow(rows, start) {
    for (let i = start; i < rows.length; i++) {
      const row = rows[i];
      if (!row || row.length === 0) continue;

      let kodeCol = -1, noCol = -1, nilaiCol = -1;

      for (let j = 0; j < row.length; j++) {
        const val = String(row[j]).trim().toUpperCase();
        if (val === 'KODE') kodeCol = j;
        if (val === 'NO' || val === 'NO.') noCol = j;
        if (val === 'NILAI') nilaiCol = j;
      }

      // Must have at least KODE and NO and NILAI
      if (kodeCol >= 0 && noCol >= 0 && nilaiCol >= 0) {
        return { rowIndex: i, kodeCol, noCol, nilaiCol };
      }
    }
    return null;
  }

  /**
   * Check if a row looks like a header row.
   */
  function isHeaderRow(row) {
    if (!row) return false;
    const text = row.map(c => String(c).trim().toUpperCase()).join(' ');
    return text.includes('KODE') && (text.includes('NO') || text.includes('NO.'));
  }

  /**
   * Check if a row is blank.
   */
  function isBlankRow(row) {
    if (!row) return true;
    return row.every(cell => String(cell).trim() === '');
  }

  /**
   * Parse a numeric value from a cell. Returns null if not a number.
   */
  function parseNumeric(val) {
    if (val === '' || val === null || val === undefined) return null;
    const num = Number(val);
    return isNaN(num) ? null : num;
  }

  return { parseFile };

})();
