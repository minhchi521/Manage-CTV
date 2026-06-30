const express = require('express');
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const app = express();
const PORT = process.env.PORT || 3000;
const DATA_FILE = path.join(__dirname, 'data.json');

app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

function loadData() {
  if (!fs.existsSync(DATA_FILE)) {
    return { config: null, days: {} };
  }
  try {
    return JSON.parse(fs.readFileSync(DATA_FILE, 'utf8'));
  } catch (e) {
    return { config: null, days: {} };
  }
}

function saveData(data) {
  fs.writeFileSync(DATA_FILE, JSON.stringify(data, null, 2), 'utf8');
}

// ---- API ----

// Get current config (schedule start date / number of days). adminPin is stripped for non-admin checks client-side.
app.get('/api/config', (req, res) => {
  const data = loadData();
  res.json(data.config || null);
});

// Create or update schedule config. Requires correct adminPin if config already exists.
app.post('/api/config', (req, res) => {
  const data = loadData();
  const { startDate, numDays, adminPin, providedPin } = req.body;

  if (!startDate || !numDays || numDays < 1) {
    return res.status(400).json({ error: 'Thiếu ngày bắt đầu hoặc số ngày không hợp lệ.' });
  }

  if (data.config && data.config.adminPin) {
    if (providedPin !== data.config.adminPin) {
      return res.status(403).json({ error: 'Mã PIN không đúng.' });
    }
    data.config.startDate = startDate;
    data.config.numDays = numDays;
  } else {
    if (!adminPin) {
      return res.status(400).json({ error: 'Cần đặt mã PIN quản trị khi tạo lịch lần đầu.' });
    }
    data.config = { startDate, numDays, adminPin };
  }

  saveData(data);
  res.json({ ok: true, config: { startDate: data.config.startDate, numDays: data.config.numDays } });
});

// Verify admin pin (for login)
app.post('/api/admin-login', (req, res) => {
  const data = loadData();
  const { pin } = req.body;
  if (!data.config || !data.config.adminPin) {
    return res.status(400).json({ error: 'Chưa có lịch nào được tạo.' });
  }
  if (pin === data.config.adminPin) {
    return res.json({ ok: true });
  }
  return res.status(403).json({ error: 'Mã PIN không đúng.' });
});

// Get all registrations for all days
app.get('/api/days', (req, res) => {
  const data = loadData();
  res.json(data.days || {});
});

// Add a registration to a slot
app.post('/api/days/:date/register', (req, res) => {
  const data = loadData();
  const { date } = req.params;
  const { slotKey, name, mssv, phone } = req.body;
  if (!slotKey || !name || !mssv || !phone) {
    return res.status(400).json({ error: 'Thiếu thông tin đăng ký.' });
  }
  if (!data.days[date]) data.days[date] = {};
  if (!data.days[date][slotKey]) data.days[date][slotKey] = [];
  data.days[date][slotKey].push({ name, mssv, phone, ts: Date.now() });
  saveData(data);
  res.json({ ok: true, days: data.days });
});

// Remove a registration (admin only, requires pin)
app.post('/api/days/:date/remove', (req, res) => {
  const data = loadData();
  const { date } = req.params;
  const { slotKey, index, pin } = req.body;
  if (!data.config || pin !== data.config.adminPin) {
    return res.status(403).json({ error: 'Cần quyền quản trị để xoá.' });
  }
  if (data.days[date] && data.days[date][slotKey]) {
    data.days[date][slotKey].splice(index, 1);
    saveData(data);
  }
  res.json({ ok: true, days: data.days });
});

// Export to xlsx
app.get('/api/export', (req, res) => {
  const data = loadData();
  if (!data.config) return res.status(400).send('Chưa có lịch để xuất.');

  const LOCATIONS = ['Sư Vạn Hạnh', 'Hóc Môn'];
  const SHIFTS = [
    { key: 'sang', label: 'Buổi sáng (08g00 - 12g00)' },
    { key: 'chieu', label: 'Buổi chiều (13g00/13g30 - 16g00/16g30)' }
  ];
  const DOW = ['Chủ nhật', 'Thứ 2', 'Thứ 3', 'Thứ 4', 'Thứ 5', 'Thứ 6', 'Thứ 7'];

  const start = new Date(data.config.startDate + 'T00:00:00');
  const rows = [['Ngày', 'Thứ', 'Cơ sở', 'Buổi', 'Họ tên', 'MSSV', 'Số điện thoại']];

  for (let i = 0; i < data.config.numDays; i++) {
    const d = new Date(start);
    d.setDate(start.getDate() + i);
    const y = d.getFullYear(), m = String(d.getMonth() + 1).padStart(2, '0'), day = String(d.getDate()).padStart(2, '0');
    const dateStr = `${y}-${m}-${day}`;
    const dateVN = `${day}/${m}/${y}`;

    LOCATIONS.forEach(loc => {
      SHIFTS.forEach(shift => {
        const slotKey = loc + '__' + shift.key;
        const regs = (data.days[dateStr] && data.days[dateStr][slotKey]) || [];
        if (regs.length === 0) {
          rows.push([dateVN, DOW[d.getDay()], loc, shift.label, 'Không có sinh viên trực', '', '']);
        } else {
          regs.forEach(r => {
            rows.push([dateVN, DOW[d.getDay()], loc, shift.label, r.name, r.mssv, r.phone]);
          });
        }
      });
    });
  }

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [{ wch: 12 }, { wch: 10 }, { wch: 14 }, { wch: 24 }, { wch: 24 }, { wch: 14 }, { wch: 14 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Lich truc');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });

  res.setHeader('Content-Disposition', 'attachment; filename="Lich_truc_VP.xlsx"');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

app.get('*', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.listen(PORT, () => {
  console.log(`Server running on port ${PORT}`);
});
