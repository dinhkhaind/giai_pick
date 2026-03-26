const XLSX = require('xlsx');
const path = require('path');

const FILE_PATH = path.join(__dirname, 'Tiền tham gia + ủng hộ giải .xlsx');

const workbook = XLSX.readFile(FILE_PATH);
const sheet = workbook.Sheets['Sheet1'];
const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

// Extract header and data rows (skip empty rows)
const [, ...dataRows] = rows;
const records = dataRows.filter((r) => r[0] !== '');

// Summary values are embedded in the first two data rows
const totalFund = rows[1][5];   // Tổng đóng quỹ
const totalDonate = rows[3][5]; // Tổng ủng hộ

// Print table
const COL_NAME = 25;
const COL_NUM = 14;

const line = '-'.repeat(COL_NAME + COL_NUM * 2 + 7);
const fmt = (v) => (v ? Number(v).toLocaleString('vi-VN') + ' đ' : '—');
const pad = (s, n) => String(s).padEnd(n);

console.log(line);
console.log(`| ${pad('Tên', COL_NAME)} | ${pad('Tiền tham gia', COL_NUM)} | ${pad('Ủng hộ', COL_NUM)} |`);
console.log(line);

records.forEach(([name, fee, donate]) => {
  console.log(`| ${pad(name, COL_NAME)} | ${pad(fmt(fee), COL_NUM)} | ${pad(fmt(donate), COL_NUM)} |`);
});

console.log(line);
console.log(`\nTổng đóng quỹ : ${Number(totalFund).toLocaleString('vi-VN')} đ`);
console.log(`Tổng ủng hộ   : ${Number(totalDonate).toLocaleString('vi-VN')} đ`);
console.log(`Tổng cộng     : ${(Number(totalFund) + Number(totalDonate)).toLocaleString('vi-VN')} đ`);
