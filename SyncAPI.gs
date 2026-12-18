/**
 * LV QLCT — Google Apps Script 2-Way Sync API (2026)
 * Google Sheet ID: 193Yk_PXDNL6JD96losv1KEh9DliykeOJSym0XGJDTmY
 * Primary Tab: TỔNG THU CHI (gid=1090558433)
 *
 * HƯỚNG DẪN CẬP NHẬT NHANH:
 * 1. Mở Google Sheet -> Extensions (Tiện ích mở rộng) -> Apps Script.
 * 2. Dán toàn bộ nội dung file này đè vào Code.gs -> Lưu (Ctrl/Cmd + S).
 * 3. Bấm Deploy -> Manage deployments -> Edit (biểu tượng bút chì) -> New version -> Deploy
 *    (Execute as: Me | Who has access: Anyone).
 *    Nếu tạo deployment mới và URL /exec đổi, cập nhật hằng số SCRIPT_URL trong index.html.
 */

const SPREADSHEET_ID = '193Yk_PXDNL6JD96losv1KEh9DliykeOJSym0XGJDTmY';
const SUMMARY_SHEET_NAME = 'TỔNG THU CHI';
const FALLBACK_LOG_SHEET = 'GIAO DỊCH';

const QLCT_CATEGORIES = [
  'Di chuyển',
  'Giải trí',
  'Mua sắm',
  'Chạy bộ',
  'Hóa đơn',
  'Giáo dục',
  'Ăn uống',
  'Sức khỏe & Chăm sóc',
  'Quà tặng'
];

const TRACKED_MONTHS = [5, 6, 7, 8, 9, 10, 11, 12];

function getSpreadsheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function parseNumber_(val) {
  if (typeof val === 'number') return isFinite(val) ? val : 0;
  if (val === null || val === undefined || val === '') return 0;
  const cleaned = String(val).replace(/[^\d\-]/g, '');
  const n = Number(cleaned);
  return isFinite(n) ? n : 0;
}

function findMonthSheet_(ss, monthNum) {
  const m = Number(monthNum);
  const candidates = [
    `Tháng ${m}`,
    `THÁNG ${m}`,
    `T${m}`,
    `Tháng 0${m}`,
    `THÁNG 0${m}`,
    `T0${m}`,
    `${m}`
  ];
  for (var i = 0; i < candidates.length; i++) {
    var sh = ss.getSheetByName(candidates[i]);
    if (sh) return sh;
  }
  const all = ss.getSheets();
  const re = new RegExp('^(th[aá]ng\\s*|t)?0?' + m + '(\\b|\\s|/|-)', 'i');
  for (var j = 0; j < all.length; j++) {
    var name = all[j].getName().trim();
    if (name !== SUMMARY_SHEET_NAME && re.test(name)) return all[j];
  }
  return null;
}

function normalizeCategory_(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  const low = s.toLowerCase();
  for (var i = 0; i < QLCT_CATEGORIES.length; i++) {
    if (QLCT_CATEGORIES[i].toLowerCase() === low) return QLCT_CATEGORIES[i];
  }
  if (low.indexOf('ăn') >= 0) return 'Ăn uống';
  if (low.indexOf('di chuyển') >= 0 || low.indexOf('xăng') >= 0) return 'Di chuyển';
  if (low.indexOf('giải trí') >= 0) return 'Giải trí';
  if (low.indexOf('mua sắm') >= 0) return 'Mua sắm';
  if (low.indexOf('chạy') >= 0) return 'Chạy bộ';
  if (low.indexOf('hóa đơn') >= 0) return 'Hóa đơn';
  if (low.indexOf('giáo dục') >= 0) return 'Giáo dục';
  if (low.indexOf('sức khỏe') >= 0 || low.indexOf('chăm sóc') >= 0) return 'Sức khỏe & Chăm sóc';
  if (low.indexOf('quà') >= 0) return 'Quà tặng';
  return s;
}

function formatDateCell_(val, fallbackMonth) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    const dd = ('0' + val.getDate()).slice(-2);
    const mm = ('0' + (val.getMonth() + 1)).slice(-2);
    return dd + '/' + mm;
  }
  const s = String(val || '').trim();
  if (!s) return '01/' + ('0' + fallbackMonth).slice(-2);
  return s;
}

/**
 * Đọc bảng TỔNG THU CHI và các tab tháng (T5 -> T12)
 */
function doGet(e) {
  try {
    const ss = getSpreadsheet_();
    const summarySheet = ss.getSheetByName(SUMMARY_SHEET_NAME) || ss.getSheets()[0];

    const monthlySummaryMap = {};
    const categoryByMonth = {};
    TRACKED_MONTHS.forEach(function(m) {
      monthlySummaryMap[m] = { month: m, income: 0, target: 0, expense: 0 };
      categoryByMonth[m] = {};
      QLCT_CATEGORIES.forEach(function(cat) { categoryByMonth[m][cat] = 0; });
    });

    let walletBalance = null;

    // 1. Parse tab TỔNG THU CHI (linh hoạt theo nhãn tháng & cột Thu / Target / Chi)
    if (summarySheet) {
      const vals = summarySheet.getDataRange().getValues();
      let incomeCol = -1, targetCol = -1, expenseCol = -1;

      for (var r = 0; r < vals.length; r++) {
        const row = vals[r];
        for (var c = 0; c < row.length; c++) {
          const cell = String(row[c] || '').trim().toLowerCase();
          if (!cell) continue;

          if ((cell.indexOf('ví hiện tại') >= 0 || cell.indexOf('số dư') >= 0) && c + 1 < row.length) {
            const candidate = parseNumber_(row[c + 1]);
            if (candidate !== 0 || walletBalance === null) walletBalance = candidate;
          }
          if (incomeCol < 0 && (cell === 'thu' || cell.indexOf('tổng thu') >= 0)) incomeCol = c;
          if (targetCol < 0 && (cell.indexOf('target') >= 0 || cell.indexOf('mục tiêu') >= 0 || cell.indexOf('hạn mức') >= 0)) targetCol = c;
          if (expenseCol < 0 && (cell === 'chi' || cell.indexOf('tổng chi') >= 0)) expenseCol = c;
        }

        // Detect month row (e.g. "T5", "Tháng 5", "5")
        const firstLabel = String(row[0] || row[1] || '').trim();
        const mMatch = firstLabel.match(/^(?:th[aá]ng\s*|t)?(\d{1,2})$/i);
        if (mMatch) {
          const mNum = Number(mMatch[1]);
          if (monthlySummaryMap[mNum]) {
            if (incomeCol >= 0) monthlySummaryMap[mNum].income = parseNumber_(row[incomeCol]);
            if (targetCol >= 0) monthlySummaryMap[mNum].target = parseNumber_(row[targetCol]);
            if (expenseCol >= 0) monthlySummaryMap[mNum].expense = parseNumber_(row[expenseCol]);
          }
        }
      }
    }

    // 2. Parse monthly transaction sheets (Tháng 5..12 / T5..T12) + fallback log sheet
    const transactions = [];
    TRACKED_MONTHS.forEach(function(m) {
      const sh = findMonthSheet_(ss, m);
      if (!sh) return;
      const rows = sh.getDataRange().getValues();
      if (rows.length < 2) return;

      // Auto-detect header columns (Ngày, Danh mục, Số tiền, Nguồn tiền, Đánh giá, Ghi chú)
      let headerRow = 0;
      let colDate = 0, colCat = 1, colAmt = 2, colPay = 3, colRate = 4, colNote = 5;
      for (var r = 0; r < Math.min(5, rows.length); r++) {
        const joined = rows[r].map(function(x) { return String(x || '').toLowerCase(); }).join('|');
        if (joined.indexOf('danh mục') >= 0 || joined.indexOf('số tiền') >= 0 || joined.indexOf('category') >= 0) {
          headerRow = r;
          rows[r].forEach(function(h, idx) {
            const k = String(h || '').trim().toLowerCase();
            if (k.indexOf('ngày') >= 0 || k === 'date') colDate = idx;
            else if (k.indexOf('danh mục') >= 0 || k.indexOf('loại') >= 0 || k === 'category') colCat = idx;
            else if (k.indexOf('số tiền') >= 0 || k === 'tiền' || k === 'amount') colAmt = idx;
            else if (k.indexOf('nguồn') >= 0 || k.indexOf('thanh toán') >= 0 || k === 'payment') colPay = idx;
            else if (k.indexOf('đánh giá') >= 0 || k === 'rating') colRate = idx;
            else if (k.indexOf('ghi chú') >= 0 || k.indexOf('nội dung') >= 0 || k === 'note') colNote = idx;
          });
          break;
        }
      }

      let monthSum = 0;
      for (var i = headerRow + 1; i < rows.length; i++) {
        const amt = parseNumber_(rows[i][colAmt]);
        const cat = normalizeCategory_(rows[i][colCat]);
        if (amt <= 0 || !cat) continue;

        monthSum += amt;
        if (categoryByMonth[m][cat] !== undefined) {
          categoryByMonth[m][cat] += amt;
        }
        transactions.push({
          date: formatDateCell_(rows[i][colDate], m),
          month: m,
          category: cat,
          amount: amt,
          payment: String(rows[i][colPay] || '').trim(),
          rating: String(rows[i][colRate] || '').trim(),
          note: String(rows[i][colNote] || '').trim()
        });
      }

      if (monthSum > 0 && monthlySummaryMap[m].expense === 0) {
        monthlySummaryMap[m].expense = monthSum;
      }
    });

    // Also include rows from fallback GIAO DỊCH sheet if present
    const logSheet = ss.getSheetByName(FALLBACK_LOG_SHEET);
    if (logSheet && logSheet.getLastRow() > 1) {
      const logRows = logSheet.getDataRange().getValues();
      for (var k = 1; k < logRows.length; k++) {
        const amt = parseNumber_(logRows[k][2]);
        const cat = normalizeCategory_(logRows[k][1]);
        const m = Number(logRows[k][6]) || 12;
        if (amt <= 0 || !cat) continue;
        if (categoryByMonth[m] && categoryByMonth[m][cat] !== undefined) {
          categoryByMonth[m][cat] += amt;
        }
        if (monthlySummaryMap[m]) {
          monthlySummaryMap[m].expense += amt;
        }
        transactions.push({
          date: formatDateCell_(logRows[k][0], m),
          month: m,
          category: cat,
          amount: amt,
          payment: String(logRows[k][3] || '').trim(),
          rating: String(logRows[k][4] || '').trim(),
          note: String(logRows[k][5] || '').trim()
        });
      }
    }

    const monthlySummary = TRACKED_MONTHS.map(function(m) { return monthlySummaryMap[m]; });
    const hasLiveSummary = monthlySummary.some(function(x) { return x.income > 0 || x.expense > 0; });

    return jsonOut_({
      ok: true,
      walletBalance: walletBalance,
      monthlySummary: hasLiveSummary ? monthlySummary : [],
      categoryByMonth: transactions.length > 0 ? categoryByMonth : null,
      transactions: transactions.reverse().slice(0, 120),
      updatedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

/**
 * Ghi thêm giao dịch mới từ web LV QLCT xuống Google Sheet an toàn (có LockService)
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const payload = JSON.parse(rawBody);

    const amount = parseNumber_(payload.amount);
    if (amount <= 0) {
      return jsonOut_({ ok: false, error: 'Số tiền phải lớn hơn 0.' });
    }

    const now = new Date();
    const month = Number(payload.month) || (now.getMonth() + 1);
    const dateStr = String(payload.date || formatDateCell_(now, month)).trim();
    const category = normalizeCategory_(payload.category || 'Ăn uống');
    const payment = String(payload.payment || 'Sacombank').trim();
    const rating = String(payload.rating || 'Bình Thường').trim();
    const note = String(payload.note || '').trim();

    const ss = getSpreadsheet_();
    let targetSheet = findMonthSheet_(ss, month);

    // Nếu chưa có tab tháng tương ứng, dùng (hoặc tự tạo) tab GIAO DỊCH để không làm hỏng công thức trong TỔNG THU CHI
    if (!targetSheet) {
      targetSheet = ss.getSheetByName(FALLBACK_LOG_SHEET);
      if (!targetSheet) {
        targetSheet = ss.insertSheet(FALLBACK_LOG_SHEET);
        targetSheet.appendRow(['Ngày', 'Danh mục', 'Số tiền', 'Nguồn tiền', 'Đánh giá', 'Ghi chú', 'Tháng', 'Thời gian ghi']);
        targetSheet.getRange(1, 1, 1, 8).setFontWeight('bold');
      }
    }

    const rowValues = [dateStr, category, amount, payment, rating, note, month, now];
    targetSheet.appendRow(rowValues);
    const newRowIndex = targetSheet.getLastRow();

    return jsonOut_({
      ok: true,
      sheetName: targetSheet.getName(),
      rowIndex: newRowIndex,
      transaction: { date: dateStr, month: month, category: category, amount: amount, payment: payment, rating: rating, note: note },
      updatedAt: now.toISOString()
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
