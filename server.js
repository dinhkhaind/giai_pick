const express = require('express');
const XLSX = require('xlsx');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;
const FILE = path.join(__dirname, 'Tiền tham gia + ủng hộ giải .xlsx');

app.use(express.urlencoded({ extended: true }));
app.use(express.static(__dirname));

function getData() {
  const workbook = XLSX.readFile(FILE);
  const sheet = workbook.Sheets['Sheet1'];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
  const records = rows.slice(1).filter((r) => r[0] !== '');
  const totalFund = rows[1][5];
  const totalDonate = rows[3][5];
  return { records, totalFund, totalDonate, rows };
}

function saveRows(rows) {
  const workbook = XLSX.readFile(FILE);
  const totalFund = rows.slice(1).filter(r => r[0]).reduce((s, r) => s + (Number(r[1]) || 0), 0);
  const totalDonate = rows.slice(1).filter(r => r[0]).reduce((s, r) => s + (Number(r[2]) || 0), 0);
  rows[1][4] = 'Tổng đóng quỹ '; rows[1][5] = totalFund;
  rows[3][4] = 'Tổng ủng hộ ';   rows[3][5] = totalDonate;
  workbook.Sheets['Sheet1'] = XLSX.utils.aoa_to_sheet(rows);
  XLSX.writeFile(workbook, FILE);
}

const NAV = (active) => `
  <nav>
    <a href="/" class="${active === 'home' ? 'active' : ''}">🏠 Trang chủ</a>
    <a href="/dieu-le" class="${active === 'dieu-le' ? 'active' : ''}">📋 Điều lệ</a>
    <a href="/admin" class="${active === 'admin' ? 'active' : ''}">➕ Thêm người</a>
  </nav>`;

const BASE_CSS = `
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: 'Segoe UI', sans-serif; background: #f0f2f5; color: #333; }
  nav { background: #1a1a2e; padding: 0 24px; display: flex; gap: 4px; }
  nav a { color: #9ca3af; text-decoration: none; padding: 14px 18px; font-size: 0.9rem; display: block; transition: color 0.2s; }
  nav a:hover, nav a.active { color: #fff; border-bottom: 2px solid #4f8ef7; }
  .page { padding: 24px; }
  .container { max-width: 760px; margin: 0 auto; }
  h1 { margin-bottom: 20px; font-size: 1.4rem; color: #1a1a2e; }
  table { width: 100%; border-collapse: collapse; background: #fff; border-radius: 10px; overflow: hidden; box-shadow: 0 2px 12px rgba(0,0,0,0.08); }
  thead { background: #1a1a2e; color: #fff; }
  th, td { padding: 11px 14px; text-align: left; font-size: 0.88rem; }
  th:first-child, td:first-child { width: 36px; text-align: center; color: #9ca3af; }
  tbody tr:nth-child(even) { background: #f8f9fc; }
  tbody tr:hover { background: #eef1fb; }
  .paid { color: #16a34a; font-weight: 600; }
  .unpaid { color: #9ca3af; }
  .donated { color: #2563eb; font-weight: 600; }
  .summary { display: flex; gap: 14px; margin-top: 18px; flex-wrap: wrap; }
  .card { flex: 1; min-width: 160px; background: #fff; border-radius: 10px; padding: 16px 20px; box-shadow: 0 2px 12px rgba(0,0,0,0.08); }
  .card .label { font-size: 0.78rem; color: #6b7280; margin-bottom: 4px; }
  .card .value { font-size: 1.2rem; font-weight: 700; }
  .card.fund .value { color: #16a34a; }
  .card.donate .value { color: #2563eb; }
  .card.total .value { color: #1a1a2e; }
  .form-card { background: #fff; border-radius: 12px; padding: 28px; box-shadow: 0 2px 12px rgba(0,0,0,0.08); }
  .form-group { margin-bottom: 18px; }
  label { display: block; font-size: 0.83rem; font-weight: 600; color: #374151; margin-bottom: 5px; }
  input { width: 100%; padding: 9px 13px; border: 1px solid #d1d5db; border-radius: 8px; font-size: 0.93rem; outline: none; transition: border 0.2s; }
  input:focus { border-color: #2563eb; box-shadow: 0 0 0 3px rgba(37,99,235,0.1); }
  .hint { font-size: 0.73rem; color: #9ca3af; margin-top: 3px; }
  .btn { width: 100%; padding: 11px; background: #1a1a2e; color: #fff; border: none; border-radius: 8px; font-size: 0.95rem; font-weight: 600; cursor: pointer; transition: background 0.2s; }
  .btn:hover { background: #2d2d5e; }
  .btn-edit { padding: 4px 10px; background: #e0e7ff; color: #2563eb; border: none; border-radius: 6px; font-size: 0.8rem; cursor: pointer; }
  .btn-edit:hover { background: #c7d2fe; }
  .success { background: #dcfce7; color: #15803d; border-radius: 8px; padding: 11px 15px; margin-bottom: 18px; font-size: 0.88rem; }
`;

const fmt = (v) => (v ? Number(v).toLocaleString('vi-VN') + ' đ' : '—');

// ── HOME ─────────────────────────────────────────────────────────────────────
app.get('/', (req, res) => {
  const { records, totalFund, totalDonate } = getData();

  const tableRows = records.map(([name, fee, donate], i) => `
    <tr>
      <td>${i + 1}</td>
      <td>${name}</td>
      <td class="${fee ? 'paid' : 'unpaid'}">${fmt(fee)}</td>
      <td class="${donate ? 'donated' : ''}">${fmt(donate)}</td>
      <td><a href="/admin/edit/${i}"><button class="btn-edit">Sửa</button></a></td>
    </tr>`).join('');

  res.send(`<!DOCTYPE html><html lang="vi"><head>
  <meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Trang chủ</title><style>${BASE_CSS}</style></head><body>
  ${NAV('home')}
  <div class="page"><div class="container">
    <h1>Danh sách tham gia</h1>
    <table>
      <thead><tr><th>#</th><th>Tên</th><th>Tiền tham gia</th><th>Ủng hộ</th><th></th></tr></thead>
      <tbody>${tableRows}</tbody>
    </table>
    <div class="summary">
      <div class="card fund"><div class="label">Tổng đóng quỹ</div><div class="value">${Number(totalFund).toLocaleString('vi-VN')} đ</div></div>
      <div class="card donate"><div class="label">Tổng ủng hộ</div><div class="value">${Number(totalDonate).toLocaleString('vi-VN')} đ</div></div>
      <div class="card total"><div class="label">Tổng cộng</div><div class="value">${(Number(totalFund)+Number(totalDonate)).toLocaleString('vi-VN')} đ</div></div>
    </div>
  </div></div></body></html>`);
});

// ── REGULATIONS ──────────────────────────────────────────────────────────────
app.get('/dieu-le', (req, res) => {
  res.send(`<!DOCTYPE html><html lang="vi"><head>
  <meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Điều lệ</title>
  <style>
    ${BASE_CSS}
    .pdf-wrap { background:#fff; border-radius:10px; overflow:hidden; box-shadow:0 2px 12px rgba(0,0,0,0.08); height:80vh; }
    iframe { width:100%; height:100%; border:none; display:block; }
  </style></head><body>
  ${NAV('dieu-le')}
  <div class="page"><div class="container">
    <h1>Điều lệ</h1>
    <div class="pdf-wrap">
      <iframe src="/die_le.pdf"></iframe>
    </div>
  </div></div></body></html>`);
});

// ── ADD ───────────────────────────────────────────────────────────────────────
app.get('/admin', (req, res) => {
  const success = req.query.success === '1';
  res.send(adminForm({ title: 'Thêm người mới', action: '/admin', success, name: '', fee: '', donate: '' }));
});

app.post('/admin', (req, res) => {
  const { name, fee, donate } = req.body;
  if (!name?.trim()) return res.redirect('/admin');
  const { rows } = getData();
  let insertAt = 1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] !== '') insertAt = i + 1; else break;
  }
  rows.splice(insertAt, 0, [name.trim(), fee ? Number(fee) : '', donate ? Number(donate) : '', '', '', '']);
  saveRows(rows);
  res.redirect('/admin?success=1');
});

// ── EDIT ──────────────────────────────────────────────────────────────────────
app.get('/admin/edit/:idx', (req, res) => {
  const { records } = getData();
  const idx = Number(req.params.idx);
  const rec = records[idx];
  if (!rec) return res.redirect('/');
  res.send(adminForm({ title: `Sửa: ${rec[0]}`, action: `/admin/edit/${idx}`, success: false, name: rec[0], fee: rec[1] || '', donate: rec[2] || '' }));
});

app.post('/admin/edit/:idx', (req, res) => {
  const { name, fee, donate } = req.body;
  if (!name?.trim()) return res.redirect('/');
  const { rows } = getData();
  // Find the record in the full rows array (skip header row[0])
  let count = -1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] !== '') { count++; if (count === Number(req.params.idx)) {
      rows[i][0] = name.trim();
      rows[i][1] = fee ? Number(fee) : '';
      rows[i][2] = donate ? Number(donate) : '';
      break;
    }}
  }
  saveRows(rows);
  res.redirect('/');
});

// ── HELPERS ───────────────────────────────────────────────────────────────────
function adminForm({ title, action, success, name, fee, donate }) {
  return `<!DOCTYPE html><html lang="vi"><head>
  <meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
  <title>${title}</title><style>${BASE_CSS}</style></head><body>
  ${NAV('admin')}
  <div class="page"><div class="container" style="max-width:480px">
    <h1>${title}</h1>
    <div class="form-card">
      ${success ? '<div class="success">✓ Đã lưu thành công!</div>' : ''}
      <form method="POST" action="${action}">
        <div class="form-group">
          <label>Tên</label>
          <input type="text" name="name" value="${name}" placeholder="Nhập tên..." required />
        </div>
        <div class="form-group">
          <label>Tiền tham gia (đ)</label>
          <input type="number" name="fee" value="${fee}" placeholder="Ví dụ: 100000" min="0" />
          <div class="hint">Để trống nếu chưa đóng</div>
        </div>
        <div class="form-group">
          <label>Ủng hộ (đ)</label>
          <input type="number" name="donate" value="${donate}" placeholder="Ví dụ: 500000" min="0" />
          <div class="hint">Để trống nếu không ủng hộ</div>
        </div>
        <button class="btn" type="submit">Lưu</button>
      </form>
    </div>
  </div></div></body></html>`;
}

app.listen(PORT, () => console.log(`Server running at http://localhost:${PORT}`));
