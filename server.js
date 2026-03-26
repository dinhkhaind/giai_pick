const express = require('express');
const session = require('express-session');
const XLSX = require('xlsx');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;
const FILE = path.join(__dirname, 'Tiền tham gia + ủng hộ giải .xlsx');

const CREDENTIALS = { username: 'khaivd', password: '111111' };

app.use(express.urlencoded({ extended: true }));
app.use(session({
  secret: 'giai_pick_secret_2026',
  resave: false,
  saveUninitialized: false,
  cookie: { maxAge: 8 * 60 * 60 * 1000 }
}));

function requireLogin(req, res, next) {
  if (req.session.loggedIn) return next();
  res.redirect('/login?next=' + encodeURIComponent(req.originalUrl));
}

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

const NAV = (active, loggedIn) => `
  <nav>
    <div class="nav-links">
      <a href="/" class="${active === 'home' ? 'active' : ''}">🏠 Trang chủ</a>
      <a href="/dieu-le" class="${active === 'dieu-le' ? 'active' : ''}">📋 Điều lệ</a>
      ${loggedIn ? '<a href="/admin" class="' + (active === 'admin' ? 'active' : '') + '">➕ Thêm người</a>' : ''}
    </div>
    <div class="nav-auth">
      ${loggedIn
        ? '<span class="nav-user">👤 khaivd</span> <a href="/logout" class="nav-logout">Đăng xuất</a>'
        : '<a href="/login" class="nav-login">🔐 Đăng nhập</a>'
      }
    </div>
  </nav>`;

const BASE_CSS = `
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: 'Segoe UI', sans-serif; background: #f0f2f5; color: #333; }
  nav { background: #1a1a2e; padding: 0 24px; display: flex; justify-content: space-between; align-items: center; }
  .nav-links { display: flex; gap: 4px; }
  .nav-auth { display: flex; align-items: center; gap: 12px; }
  nav a { color: #9ca3af; text-decoration: none; padding: 14px 18px; font-size: 0.9rem; display: block; transition: color 0.2s; }
  nav a:hover, nav a.active { color: #fff; border-bottom: 2px solid #4f8ef7; }
  .nav-user { color: #9ca3af; font-size: 0.85rem; }
  .nav-logout { color: #f87171 !important; padding: 6px 12px !important; border: 1px solid #f87171; border-radius: 6px; font-size: 0.8rem !important; }
  .nav-logout:hover { background: #f87171; color: #fff !important; border-bottom: none !important; }
  .nav-login { color: #60a5fa !important; padding: 6px 12px !important; border: 1px solid #60a5fa; border-radius: 6px; font-size: 0.8rem !important; }
  .nav-login:hover { background: #60a5fa; color: #fff !important; border-bottom: none !important; }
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
  input[type=text], input[type=password], input[type=number] { width: 100%; padding: 9px 13px; border: 1px solid #d1d5db; border-radius: 8px; font-size: 0.93rem; outline: none; transition: border 0.2s; }
  input:focus { border-color: #2563eb; box-shadow: 0 0 0 3px rgba(37,99,235,0.1); }
  .hint { font-size: 0.73rem; color: #9ca3af; margin-top: 3px; }
  .btn { width: 100%; padding: 11px; background: #1a1a2e; color: #fff; border: none; border-radius: 8px; font-size: 0.95rem; font-weight: 600; cursor: pointer; }
  .btn:hover { background: #2d2d5e; }
  .btn-edit { padding: 4px 10px; background: #e0e7ff; color: #2563eb; border: none; border-radius: 6px; font-size: 0.8rem; cursor: pointer; text-decoration: none; }
  .btn-edit:hover { background: #c7d2fe; }
  .success { background: #dcfce7; color: #15803d; border-radius: 8px; padding: 11px 15px; margin-bottom: 18px; font-size: 0.88rem; }
  .error { background: #fee2e2; color: #b91c1c; border-radius: 8px; padding: 11px 15px; margin-bottom: 18px; font-size: 0.88rem; }
  .regulations { background: #fff; border-radius: 10px; padding: 32px; box-shadow: 0 2px 12px rgba(0,0,0,0.08); line-height: 1.8; font-size: 0.95rem; }
  .regulations h2 { font-size: 1.2rem; color: #1a1a2e; text-align: center; margin-bottom: 24px; }
  .regulations h3 { font-size: 1rem; color: #1a1a2e; margin: 20px 0 8px; border-left: 3px solid #4f8ef7; padding-left: 10px; }
  .regulations h4 { font-size: 0.93rem; color: #374151; margin: 14px 0 6px; }
  .regulations p { margin-bottom: 10px; color: #4b5563; }
  .regulations ul { margin: 6px 0 10px 20px; color: #4b5563; }
  .regulations li { margin-bottom: 4px; }
  .reg-table { width: 100%; border-collapse: collapse; margin: 10px 0; }
  .reg-table th { background: #1a1a2e; color: #fff; padding: 8px 12px; text-align: left; font-size: 0.85rem; }
  .reg-table td { padding: 7px 12px; border-bottom: 1px solid #e5e7eb; font-size: 0.85rem; }
  .reg-table tr:nth-child(even) td { background: #f8f9fc; }
  .badge { display: inline-block; padding: 2px 8px; border-radius: 4px; font-size: 0.75rem; font-weight: 600; }
  .badge-a { background: #fef3c7; color: #92400e; }
  .badge-b { background: #dbeafe; color: #1e40af; }
  .badge-nu { background: #fce7f3; color: #9d174d; }
`;

const fmt = (v) => (v ? Number(v).toLocaleString('vi-VN') + ' đ' : '—');

// ── LOGIN ─────────────────────────────────────────────────────────────────────
app.get('/login', (req, res) => {
  if (req.session.loggedIn) return res.redirect('/');
  const next = req.query.next || '/';
  res.send(`<!DOCTYPE html><html lang="vi"><head>
  <meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Đăng nhập</title><style>${BASE_CSS}
    body { display:flex; align-items:center; justify-content:center; min-height:100vh; }
    .login-box { width:100%; max-width:380px; }
    .login-box h1 { text-align:center; margin-bottom:24px; }
  </style></head><body>
  <div class="login-box">
    <h1>🔐 Đăng nhập</h1>
    <div class="form-card">
      ${req.query.err ? '<div class="error">Sai tên đăng nhập hoặc mật khẩu</div>' : ''}
      <form method="POST" action="/login">
        <input type="hidden" name="next" value="${next}" />
        <div class="form-group">
          <label>Tên đăng nhập</label>
          <input type="text" name="username" placeholder="khaivd" required autofocus />
        </div>
        <div class="form-group">
          <label>Mật khẩu</label>
          <input type="password" name="password" placeholder="••••••" required />
        </div>
        <button class="btn" type="submit">Đăng nhập</button>
      </form>
    </div>
  </div></body></html>`);
});

app.post('/login', (req, res) => {
  const { username, password, next } = req.body;
  if (username === CREDENTIALS.username && password === CREDENTIALS.password) {
    req.session.loggedIn = true;
    return res.redirect(next || '/');
  }
  res.redirect('/login?err=1&next=' + encodeURIComponent(next || '/'));
});

app.get('/logout', (req, res) => {
  req.session.destroy(() => res.redirect('/'));
});

// ── HOME ─────────────────────────────────────────────────────────────────────
app.get('/', (req, res) => {
  const { records, totalFund, totalDonate } = getData();
  const loggedIn = !!req.session.loggedIn;

  const tableRows = records.map(([name, fee, donate], i) => `
    <tr>
      <td>${i + 1}</td>
      <td>${name}</td>
      <td class="${fee ? 'paid' : 'unpaid'}">${fmt(fee)}</td>
      <td class="${donate ? 'donated' : ''}">${fmt(donate)}</td>
      ${loggedIn ? `<td><a class="btn-edit" href="/admin/edit/${i}">Sửa</a></td>` : '<td></td>'}
    </tr>`).join('');

  res.send(`<!DOCTYPE html><html lang="vi"><head>
  <meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Trang chủ</title><style>${BASE_CSS}</style></head><body>
  ${NAV('home', loggedIn)}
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
  const loggedIn = !!req.session.loggedIn;
  res.send(`<!DOCTYPE html><html lang="vi"><head>
  <meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Điều lệ</title><style>${BASE_CSS}</style></head><body>
  ${NAV('dieu-le', loggedIn)}
  <div class="page"><div class="container">
    <h1>Điều lệ</h1>
    <div class="regulations">
      <h2>ĐIỀU LỆ GIẢI PICKLEBALL<br>CLB SỐNG HOÀNG – T4/2026</h2>

      <h3>I. THÔNG TIN CHUNG</h3>
      <p><strong>Thời gian:</strong> Bắt đầu lễ Khai Mạc từ 14h30 ngày 5/4/2026 và dự kiến kết thúc lúc 19h00 cùng ngày.</p>
      <p><strong>Địa điểm:</strong> Sân CLB Sống Hoàng</p>
      <p><strong>Mục đích:</strong> Đây là giải đầu khai Xuân năm 2026 nhằm nâng cao tinh thần thể thao qua đó gắn kết các thành viên trong CLB để mọi người kết nối cộng đồng thể thao.</p>
      <p><strong>Đồng phục thi đấu:</strong> Áo của CLB Sống Hoàng</p>

      <h3>II. NỘI DUNG THI ĐẤU</h3>

      <h4>1. Thể thức thi đấu</h4>
      <p>CLB Sống Hoàng sẽ chia thành 2 team: <strong>Team A</strong> và <strong>Team B</strong>. Mỗi team tham gia sẽ cử VĐV theo các thể thức BTC quy định, theo thể thức đánh đôi quốc tế pickleball do PPA quy định.</p>
      <p>Cụ thể: Trong 1 trận đấu VĐV sẽ thi đấu theo hình thức đánh đôi chạm 7. VĐV của team nào giành được điểm số 7 trước (tức chạm 7) thì team đấy sẽ được 1 điểm. Đến hết thời gian thi đấu, team nào giành được nhiều điểm hơn sẽ là đội giành chiến thắng.</p>

      <h4>2. Phân loại nội dung thi đấu</h4>
      <ul>
        <li>Đôi Nam AA</li>
        <li>Đôi Nam BB</li>
        <li>Đôi Nam AB</li>
        <li>Đôi Nam Nữ (Cân trình)</li>
        <li>Đôi Nữ Nữ</li>
      </ul>

      <h4>3. Phân loại xếp hạng người chơi</h4>
      <table class="reg-table">
        <thead><tr><th>Hạng</th><th>Team A</th><th>Team B</th></tr></thead>
        <tbody>
          <tr><td><span class="badge badge-a">A</span></td><td>Cao Anh (Đội trưởng)</td><td>Phong (Đội trưởng)</td></tr>
          <tr><td><span class="badge badge-a">A</span></td><td>Hưng Xì</td><td>Tiến Đạt</td></tr>
          <tr><td><span class="badge badge-a">A</span></td><td>Tiến Anh</td><td>Quang Tuấn</td></tr>
          <tr><td><span class="badge badge-a">A</span></td><td>Hoàng Đinh</td><td>Hưng SS</td></tr>
          <tr><td><span class="badge badge-a">A</span></td><td>Thanh Hải</td><td>Việt Thắng</td></tr>
          <tr><td><span class="badge badge-b">B</span></td><td>Thành Lương</td><td>Văn Tiến</td></tr>
          <tr><td><span class="badge badge-b">B</span></td><td>Minh Tài</td><td>Minh Đức</td></tr>
          <tr><td><span class="badge badge-b">B</span></td><td>Bùi Long</td><td>Minh Quang</td></tr>
          <tr><td><span class="badge badge-b">B</span></td><td>Bạch Xuân Long</td><td>Kiên Lê</td></tr>
          <tr><td><span class="badge badge-b">B</span></td><td>Xuân Bình</td><td>Xuân Thao</td></tr>
          <tr><td><span class="badge badge-b">B</span></td><td>Hồng Quân</td><td>Đỗ Trường</td></tr>
          <tr><td><span class="badge badge-b">B</span></td><td>Mạnh Cường</td><td>Văn Thành</td></tr>
          <tr><td><span class="badge badge-b">B</span></td><td>Khải Hưng</td><td>Xuân Nghị</td></tr>
          <tr><td><span class="badge badge-nu">Nữ</span></td><td>Phương Hiền</td><td>Mạc Thanh</td></tr>
          <tr><td><span class="badge badge-nu">Nữ</span></td><td>Bác Lợi</td><td>Vân</td></tr>
          <tr><td><span class="badge badge-nu">Nữ</span></td><td>Phạm Trang</td><td>Mai Ngọc</td></tr>
          <tr><td><span class="badge badge-nu">Nữ</span></td><td>Huyền Anh</td><td>Thuỷ</td></tr>
        </tbody>
      </table>

      <h4>4. Luật lệ thi đấu</h4>
      <p>Dưới kết quả bốc thăm dựa theo trình độ, các đội đã có đủ thành viên và 1 đội trưởng.</p>
      <p>Đến ngày thi đấu, tùy theo nhân sự 2 bên, BTC sẽ lần lượt công bố nội dung thi đấu của từng trận. 2 đội trưởng sẽ phải cùng BTC chọn ra những tay vợt phù hợp, cân sức của 2 bên. (Ví dụ: Đôi Nam Nữ thì 2 đội phải cử VĐV nam nữ ngang trình).</p>
      <p><strong>Lưu ý:</strong> Chúng ta sẽ thi đấu lần lượt đến khi hết 1 vòng trong tổng số VĐV. Các đội trưởng lưu ý những VĐV nào đã tham gia thi đấu rồi thì sẽ phải ưu tiên những VĐV chưa tham gia (nhằm bảo đảm tất cả các thành viên ra sân). Đến vòng đấu thứ 2 khi mọi người hoàn thành vòng 1 sẽ được thi đấu tiếp.</p>
      <p>Sau khi hết vòng 1, 2 tay vợt cùng team đã đứng với nhau ở vòng trước sẽ không được đứng cùng nhau ở các vòng đấu sau (nhằm thay đổi Partner). Chúng ta sẽ thi đấu xoay vòng cho đến 19h00, đội nào nhiều điểm hơn sẽ là <strong>Team Vô Địch</strong>.</p>

      <h4>5. Các giải cá nhân ấn tượng</h4>
      <p>Nhằm tạo sân chơi vui vẻ, BTC có các giải cá nhân sau:</p>
      <ul>
        <li>🏆 VĐV nữ ấn tượng nhất</li>
        <li>🏆 VĐV nam ấn tượng nhất</li>
        <li>🏆 VĐV nam phong cách nhất</li>
        <li>🏆 Cặp đôi được yêu thích nhất</li>
      </ul>
    </div>
  </div></div></body></html>`);
});

// ── ADD (login required) ──────────────────────────────────────────────────────
app.get('/admin', requireLogin, (req, res) => {
  const success = req.query.success === '1';
  res.send(adminForm({ title: 'Thêm người mới', action: '/admin', success, name: '', fee: '', donate: '', loggedIn: true }));
});

app.post('/admin', requireLogin, (req, res) => {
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

// ── EDIT (login required) ─────────────────────────────────────────────────────
app.get('/admin/edit/:idx', requireLogin, (req, res) => {
  const { records } = getData();
  const idx = Number(req.params.idx);
  const rec = records[idx];
  if (!rec) return res.redirect('/');
  res.send(adminForm({ title: `Sửa: ${rec[0]}`, action: `/admin/edit/${idx}`, success: false, name: rec[0], fee: rec[1] || '', donate: rec[2] || '', loggedIn: true }));
});

app.post('/admin/edit/:idx', requireLogin, (req, res) => {
  const { name, fee, donate } = req.body;
  if (!name?.trim()) return res.redirect('/');
  const { rows } = getData();
  let count = -1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] !== '') {
      count++;
      if (count === Number(req.params.idx)) {
        rows[i] = [name.trim(), fee ? Number(fee) : '', donate ? Number(donate) : '', rows[i][3], rows[i][4], rows[i][5]];
        break;
      }
    }
  }
  saveRows(rows);
  res.redirect('/');
});

// ── HELPERS ───────────────────────────────────────────────────────────────────
function adminForm({ title, action, success, name, fee, donate, loggedIn }) {
  return `<!DOCTYPE html><html lang="vi"><head>
  <meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
  <title>${title}</title><style>${BASE_CSS}</style></head><body>
  ${NAV('admin', loggedIn)}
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
