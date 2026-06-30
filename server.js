const express = require('express');
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

const app = express();
const PORT = process.env.PORT || 3000;
const DATA_FILE = path.join(__dirname, 'data.json');

const LOCATIONS = ['Sư Vạn Hạnh', 'Hóc Môn'];
const SHIFTS = [
  { key: 'sang', label: 'Buổi sáng' },
  { key: 'chieu', label: 'Buổi chiều' }
];
const DOW = ['Chủ nhật', 'Thứ 2', 'Thứ 3', 'Thứ 4', 'Thứ 5', 'Thứ 6', 'Thứ 7'];

function pad2(n){ return String(n).padStart(2,'0'); }
function fmtDateISO(d){ return `${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`; }
function fmtDateVN(d){ return `${pad2(d.getDate())}/${pad2(d.getMonth()+1)}/${d.getFullYear()}`; }

// Generates `count` working days (Mon-Fri only) starting from startDateStr, skipping Sat/Sun.
function getWorkdayDateList(startDateStr, count){
  const list = [];
  const cur = new Date(startDateStr + 'T00:00:00');
  while(list.length < count){
    const dow = cur.getDay();
    if(dow !== 0 && dow !== 6){
      list.push(new Date(cur));
    }
    cur.setDate(cur.getDate() + 1);
  }
  return list;
}

// Monday-aligned week key for grouping into "Tuần" blocks.
function mondayKey(d){
  const dow = d.getDay();
  const diff = dow === 0 ? -6 : 1 - dow;
  const monday = new Date(d);
  monday.setDate(d.getDate() + diff);
  return fmtDateISO(monday);
}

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

// Export to xlsx matching the official office-duty schedule layout
app.get('/api/export', async (req, res) => {
  const data = loadData();
  if (!data.config) return res.status(400).send('Chưa có lịch để xuất.');

  const dates = getWorkdayDateList(data.config.startDate, data.config.numDays);

  // group dates into weeks (Mon-aligned)
  const weeks = [];
  let curWeekKey = null;
  let curWeek = null;
  dates.forEach(d => {
    const wk = mondayKey(d);
    if (wk !== curWeekKey) {
      curWeekKey = wk;
      curWeek = [];
      weeks.push(curWeek);
    }
    curWeek.push(d);
  });

  const monthLabel = (() => {
    const first = dates[0] || new Date();
    return `THÁNG ${first.getMonth() + 1}/${first.getFullYear()}`;
  })();

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Lich truc', { views: [{ showGridLines: false }] });

  ws.columns = [
    { width: 8 },   // Tuần
    { width: 13 },  // Ngày trực
    { width: 12 },  // Cơ sở
    { width: 42 },  // Buổi sáng
    { width: 42 }   // Buổi chiều
  ];

  const thinBorder = { style: 'thin', color: { argb: 'FF999999' } };
  const allBorders = { top: thinBorder, left: thinBorder, bottom: thinBorder, right: thinBorder };
  const greenFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9EAD3' } };
  const headerFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3F3F3' } };

  // Title rows
  ws.mergeCells(1, 1, 1, 5);
  const titleCell = ws.getCell(1, 1);
  titleCell.value = 'LỊCH TRỰC VĂN PHÒNG PHÒNG CHÍNH TRỊ - CÔNG TÁC SINH VIÊN';
  titleCell.font = { bold: true, size: 13 };
  titleCell.alignment = { horizontal: 'center', vertical: 'middle' };

  ws.mergeCells(2, 1, 2, 5);
  const subTitleCell = ws.getCell(2, 1);
  subTitleCell.value = monthLabel;
  subTitleCell.font = { bold: true, size: 11 };
  subTitleCell.alignment = { horizontal: 'center', vertical: 'middle' };

  // Header row
  const headerRowIdx = 3;
  const headers = ['TUẦN', 'NGÀY TRỰC', 'CƠ SỞ', 'BUỔI SÁNG\n(từ 08g00 đến 12g00)', 'BUỔI CHIỀU\n(HM: từ 13g00 đến 16g00 / SVH: từ 13g30 đến 16g30)'];
  headers.forEach((h, i) => {
    const cell = ws.getCell(headerRowIdx, i + 1);
    cell.value = h;
    cell.font = { bold: true };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.fill = headerFill;
    cell.border = allBorders;
  });
  ws.getRow(headerRowIdx).height = 32;

  let rowIdx = headerRowIdx + 1;

  weeks.forEach((weekDates, weekIdx) => {
    const weekStartRow = rowIdx;

    weekDates.forEach(d => {
      const dateStartRow = rowIdx;
      const dateKey = fmtDateISO(d);

      LOCATIONS.forEach(loc => {
        const row = ws.getRow(rowIdx);
        row.getCell(3).value = loc;
        row.getCell(3).alignment = { horizontal: 'center', vertical: 'middle' };
        row.getCell(3).border = allBorders;

        SHIFTS.forEach((shift, shiftIdx) => {
          const slotKey = loc + '__' + shift.key;
          const regs = (data.days[dateKey] && data.days[dateKey][slotKey]) || [];
          const cell = row.getCell(4 + shiftIdx);
          cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
          cell.border = allBorders;
          if (regs.length === 0) {
            cell.value = 'Không có sinh viên trực';
            cell.fill = greenFill;
          } else {
            cell.value = regs.map(r => `${r.name} - ${r.mssv} - ${r.phone}`).join('\n');
          }
        });

        row.getCell(1).border = allBorders;
        row.getCell(2).border = allBorders;
        rowIdx++;
      });

      // merge "Ngày trực" cell across the 2 location rows for this date
      ws.mergeCells(dateStartRow, 2, rowIdx - 1, 2);
      const dateCell = ws.getCell(dateStartRow, 2);
      dateCell.value = fmtDateVN(d);
      dateCell.alignment = { horizontal: 'center', vertical: 'middle' };
      dateCell.font = { bold: true };
    });

    // merge "Tuần" cell across all rows of this week
    ws.mergeCells(weekStartRow, 1, rowIdx - 1, 1);
    const weekCell = ws.getCell(weekStartRow, 1);
    weekCell.value = weekIdx + 1;
    weekCell.alignment = { horizontal: 'center', vertical: 'middle' };
    weekCell.font = { bold: true };
  });

  res.setHeader('Content-Disposition', 'attachment; filename="Lich_truc_VP.xlsx"');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  await wb.xlsx.write(res);
  res.end();
});

app.get('*', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.listen(PORT, () => {
  console.log(`Server running on port ${PORT}`);
});
