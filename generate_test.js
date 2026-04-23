/**
 * Generate test Excel files that mimic the real format.
 */
const XLSX = require('xlsx');
const path = require('path');
const fs = require('fs');

const testDir = path.join(__dirname, 'test_files');
if (!fs.existsSync(testDir)) fs.mkdirSync(testDir);

function createTestFile(subjectName, filename, kodesData) {
  const rows = [];

  for (const { kode, scores } of kodesData) {
    // Header block
    rows.push(['LEMBAR PENILAIAN US']);
    rows.push(['TAHUN AJARAN 2025 /2026']);
    rows.push([]);
    rows.push(['', '', `Mata Ujian : ${subjectName}`]);
    rows.push([]);
    rows.push(['KODE', 'NO.', 'KOREKTOR I', 'KOREKTOR II', 'NILAI']);

    for (let i = 0; i < scores.length; i++) {
      rows.push([kode, i + 1, scores[i], scores[i], scores[i]]);
    }

    // Footer
    rows.push([]);
    rows.push(['', '', 'WATES, 13 APRIL 2026']);
    rows.push(['', 'KOREKTOR I', '', 'KOREKTOR II']);
    rows.push([]);
    rows.push(['', 'Guru A, S.Pd.', '', 'Guru B, S.Pd., M.Pd.']);
    rows.push([]);
    rows.push([]);
  }

  const ws = XLSX.utils.aoa_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
  const filePath = path.join(testDir, filename);
  XLSX.writeFile(wb, filePath);
  console.log(`Created: ${filePath}`);
}

// File 1: Bahasa Indonesia
createTestFile('Bahasa Indonesia', 'Bahasa_Indonesia.xlsx', [
  { kode: 'R', scores: [97, 94, 95, 99, 95, 94, 90, 97, 91, 91, 94, 89, 88, 94, 97, 94, 99, 91] },
  { kode: 'S', scores: [97, 97, 99, 85, 92, 88, 90, 93, 95, 87] },
]);

// File 2: Agama
createTestFile('Agama', 'Agama.xlsx', [
  { kode: 'R', scores: [85, 90, 88, 92, 78, 95, 80, 87, 91, 82, 76, 89, 93, 84, 88, 90, 85, 79] },
  { kode: 'S', scores: [88, 92, 85, 90, 87, 93, 80, 84, 91, 86] },
]);

// File 3: PPKN
createTestFile('PPKN', 'PPKN.xlsx', [
  { kode: 'R', scores: [90, 85, 92, 88, 95, 80, 87, 91, 83, 89, 94, 86, 90, 82, 88, 93, 87, 91] },
  { kode: 'S', scores: [92, 88, 90, 85, 93, 87, 91, 80, 86, 94] },
]);

console.log('\nAll test files created successfully!');
