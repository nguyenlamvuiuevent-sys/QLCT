/**
 * LV QLCT — Google Apps Script 2-Way Sync API (Tab: TỔNG THU CHI)
 * Google Sheet ID: 193Yk_PXDNL6JD96losv1KEh9DliykeOJSym0XGJDTmY (gid=1090558433)
 *
 * CẤU TRÚC Ô & BẢNG ĐỌC TRỰC TIẾP TRÊN TAB "TỔNG THU CHI":
 * - Tổng thu nhập: Quét dải A1:F1 (bắt cụm số tiền có ₫/đ, bỏ qua "(2026)"; fallback = tổng Thu H5:L12)
 * - Ví tiền:       Quét dải A2:F2 (bắt cụm số tiền có ₫/đ, bỏ qua "(2026)")
 * - Tổng chi tiêu: Quét dải N1:X1 (bắt cụm số tiền có ₫/đ, bỏ qua "(2026)"; fallback = tổng Chi H5:L12)
 * - ANNUAL INCOME (Hàng 5–12, Cột H–L): H=Tháng, I=Số tiền (Thu), J=Target, K=Đã tiêu (Chi), L=Tiết kiệm
 * - EXPENSES IN DETAILS / MONTH (Hàng 5–12, Cột N–X; tiêu đề N4:X4): N=Tháng, O=Tổng Chi, P..X=9 danh mục
 * - HUSTLE LIFE (Hàng 5 trở đi, Cột A–F): STT, Tháng, Nghề, Số tiền, Ghi chú, Điểm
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

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function parseVndNumber_(val) {
  if (typeof val === 'number') return isFinite(val) ? val : 0;
  if (val === null || val === undefined || val === '') return 0;
  var str = String(val).trim();
  // Remove currency symbols, spaces, thousand separators (dots/commas) cleanly
  var negative = str.indexOf('-') === 0;
  var digits = str.replace(/[^\d]/g, '');
  if (!digits) return 0;
  var n = Number(digits);
  if (!isFinite(n)) return 0;
  return negative ? -n : n;
}

function parseMonthNum_(raw, fallbackMonth) {
  if (typeof raw === 'number' && raw >= 1 && raw <= 12) return Math.round(raw);
  var m = String(raw || '').match(/(\d{1,2})/);
  if (m) {
    var n = Number(m[1]);
    if (n >= 1 && n <= 12) return n;
  }
  return fallbackMonth;
}

function normalizeCategory_(raw) {
  var s = String(raw || '').trim();
  if (!s) return '';
  var low = s.toLowerCase();
  for (var i = 0; i < QLCT_CATEGORIES.length; i++) {
    if (QLCT_CATEGORIES[i].toLowerCase() === low) return QLCT_CATEGORIES[i];
  }
  if (low.indexOf('di chuyển') >= 0 || low.indexOf('xăng') >= 0) return 'Di chuyển';
  if (low.indexOf('giải trí') >= 0) return 'Giải trí';
  if (low.indexOf('mua sắm') >= 0) return 'Mua sắm';
  if (low.indexOf('chạy') >= 0) return 'Chạy bộ';
  if (low.indexOf('hóa đơn') >= 0) return 'Hóa đơn';
  if (low.indexOf('giáo dục') >= 0) return 'Giáo dục';
  if (low.indexOf('ăn') >= 0) return 'Ăn uống';
  if (low.indexOf('sức khỏe') >= 0 || low.indexOf('chăm sóc') >= 0) return 'Sức khỏe & Chăm sóc';
  if (low.indexOf('quà') >= 0) return 'Quà tặng';
  return s;
}

/**
 * Quét dải ô bị merge bằng getDisplayValues() + getValues() để bắt đúng số tiền có ₫/đ, bỏ qua năm (2026)
 */
function readCurrencyFromRange_(sheet, a1Notation, fallbackValue) {
  var range = sheet.getRange(a1Notation);
  var displayVals = range.getDisplayValues();
  var rawVals = range.getValues();

  // Ưu tiên 1: Bắt cụm số tiền kèm ký hiệu ₫ / đ trên chuỗi hiển thị (bỏ hẳn năm dạng (2026))
  for (var r = 0; r < displayVals.length; r++) {
    for (var c = 0; c < displayVals[r].length; c++) {
      var text = String(displayVals[r][c] || '').replace(/\(\s*20\d{2}\s*\)/g, '').trim();
      if (!text) continue;
      var currencyMatch = text.match(/(-?\s*\d[\d.,\s]*)\s*[₫đ]/i);
      if (currencyMatch && currencyMatch[1]) {
        return parseVndNumber_(currencyMatch[1]);
      }
    }
  }

  // Ưu tiên 2: Nếu ô lưu dạng số thuần (không chứa năm 2020-2035)
  for (var r2 = 0; r2 < rawVals.length; r2++) {
    for (var c2 = 0; c2 < rawVals[r2].length; c2++) {
      var raw = rawVals[r2][c2];
      if (typeof raw === 'number' && isFinite(raw) && !(raw >= 2020 && raw <= 2035)) {
        return raw;
      }
    }
  }

  // Ưu tiên 3: Quét chuỗi số có dấu phân cách nghìn (vd: 596,300 hoặc 32.950.000) sau khi bỏ (2026)
  for (var r3 = 0; r3 < displayVals.length; r3++) {
    for (var c3 = 0; c3 < displayVals[r3].length; c3++) {
      var cleaned = String(displayVals[r3][c3] || '').replace(/\(\s*20\d{2}\s*\)/g, '').trim();
      var sepMatch = cleaned.match(/-?\d{1,3}(?:[.,]\d{3})+/);
      if (sepMatch) return parseVndNumber_(sepMatch[0]);
    }
  }

  return fallbackValue !== undefined ? fallbackValue : 0;
}

function findMonthSheet_(ss, monthNum) {
  var m = Number(monthNum);
  var candidates = ['Tháng ' + m, 'THÁNG ' + m, 'T' + m, 'Tháng 0' + m, 'T0' + m, String(m)];
  for (var i = 0; i < candidates.length; i++) {
    var sh = ss.getSheetByName(candidates[i]);
    if (sh) return sh;
  }
  var all = ss.getSheets();
  var re = new RegExp('^(th[aá]ng\\s*|t)?0?' + m + '(\\b|\\s|/|-|$)', 'i');
  for (var j = 0; j < all.length; j++) {
    var name = all[j].getName().trim();
    if (name !== SUMMARY_SHEET_NAME && re.test(name)) return all[j];
  }
  return null;
}

function formatDateCell_(val, fallbackMonth) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return ('0' + val.getDate()).slice(-2) + '/' + ('0' + (val.getMonth() + 1)).slice(-2);
  }
  var s = String(val || '').trim();
  return s || ('01/' + ('0' + fallbackMonth).slice(-2));
}

/**
 * GET ?action=getData
 * Đọc trực tiếp tab "TỔNG THU CHI" (A1:F1, A2:F2, N1:X1, H5:L12, N4:X12, A5:F) + tab chi tiết nếu có
 */
function doGet(e) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
    if (!sheet) {
      return jsonResponse_({ success: false, ok: false, error: 'Không tìm thấy tab "' + SUMMARY_SHEET_NAME + '".' });
    }

    // 1. Đọc bảng "ANNUAL INCOME" (Hàng 5 -> 12, Cột H -> L: H=Tháng, I=Thu, J=Target, K=Chi, L=Tiết kiệm)
    var annualRows = sheet.getRange('H5:L12').getValues();
    var monthlySummary = [];
    var sumIncomeFromTable = 0;
    var sumExpenseFromTable = 0;
    for (var i = 0; i < annualRows.length; i++) {
      var row = annualRows[i];
      var mNum = parseMonthNum_(row[0], 5 + i);
      var inc = parseVndNumber_(row[1]);
      var tgt = parseVndNumber_(row[2]);
      var exp = parseVndNumber_(row[3]);
      var sav = (row[4] !== '' && row[4] !== null && row[4] !== undefined)
        ? parseVndNumber_(row[4])
        : (inc - exp);
      sumIncomeFromTable += inc;
      sumExpenseFromTable += exp;
      monthlySummary.push({
        month: mNum,
        income: inc,
        target: tgt,
        expense: exp,
        savings: sav
      });
    }

    // 2. Đọc các ô KPI hàng 1–2 bị merge bằng getDisplayValues() + regex ₫/đ (bỏ qua năm 2026)
    var totalIncomeValue = readCurrencyFromRange_(sheet, 'A1:F1', sumIncomeFromTable);
    if (!totalIncomeValue && sumIncomeFromTable > 0) totalIncomeValue = sumIncomeFromTable;

    var walletValue = readCurrencyFromRange_(sheet, 'A2:F2', 0);

    var totalExpenseValue = readCurrencyFromRange_(sheet, 'N1:X1', sumExpenseFromTable);
    if (!totalExpenseValue && sumExpenseFromTable > 0) totalExpenseValue = sumExpenseFromTable;

    // 3. Đọc bảng "EXPENSES IN DETAILS / MONTH" (Hàng 5 -> 12, Cột N -> X; tiêu đề ở N4:X4)
    // Cột N (idx 0)=Tháng, Cột O (idx 1)=TỔNG CHI, Cột P..X (idx 2..10)=9 danh mục
    var detailHeaderRow4 = sheet.getRange('N4:X4').getValues()[0];
    var detailRows = sheet.getRange('N5:X12').getValues();

    var catColIndex = {};
    for (var colIdx = 0; colIdx < detailHeaderRow4.length; colIdx++) {
      var h4 = normalizeCategory_(detailHeaderRow4[colIdx]);
      if (QLCT_CATEGORIES.indexOf(h4) >= 0) catColIndex[h4] = colIdx;
    }

    // Fallback chuẩn theo vị trí P..X (offset 2..10)
    for (var ci = 0; ci < QLCT_CATEGORIES.length; ci++) {
      var cname = QLCT_CATEGORIES[ci];
      if (catColIndex[cname] === undefined) {
        catColIndex[cname] = 2 + ci;
      }
    }

    var categoryByMonth = {};
    for (var r = 0; r < detailRows.length; r++) {
      var dRow = detailRows[r];
      var m = parseMonthNum_(dRow[0], 5 + r);
      var obj = {};
      for (var c = 0; c < QLCT_CATEGORIES.length; c++) {
        var catName = QLCT_CATEGORIES[c];
        var idx = catColIndex[catName];
        obj[catName] = (idx !== undefined && idx < dRow.length) ? parseVndNumber_(dRow[idx]) : 0;
      }
      categoryByMonth[m] = obj;
    }

    // 4. Đọc bảng "HUSTLE LIFE" (Hàng 5 -> hết, Cột A -> F: STT, Tháng, Nghề, Số tiền, Ghi chú, Điểm)
    var transactions = [];
    var lastRow = sheet.getLastRow();
    if (lastRow >= 5) {
      var hustleRows = sheet.getRange(5, 1, lastRow - 4, 6).getValues();
      for (var h = 0; h < hustleRows.length; h++) {
        var hr = hustleRows[h];
        var stt = hr[0];
        var hMonth = parseMonthNum_(hr[1], 12);
        var job = String(hr[2] || '').trim();
        var amt = parseVndNumber_(hr[3]);
        var note = String(hr[4] || '').trim();
        var score = hr[5] !== undefined && hr[5] !== null ? String(hr[5]).trim() : '';

        if (!job && amt <= 0 && !note) continue;
        transactions.push({
          stt: stt,
          month: hMonth,
          job: job,
          category: job || 'Hustle Life',
          amount: amt,
          note: note || job,
          score: score,
          date: 'T' + hMonth,
          type: 'income'
        });
      }
    }

    // Gộp thêm giao dịch chi tiêu có ngày cụ thể từ tab Tháng 12 / GIAO DỊCH (nếu có) để tô lịch 12/2026
    var decSheet = findMonthSheet_(ss, 12);
    if (decSheet && decSheet.getLastRow() > 1) {
      var decVals = decSheet.getDataRange().getValues();
      for (var d = 1; d < decVals.length; d++) {
        var dAmt = parseVndNumber_(decVals[d][2]);
        var dCat = normalizeCategory_(decVals[d][1]);
        if (dAmt <= 0 || !dCat) continue;
        transactions.push({
          date: formatDateCell_(decVals[d][0], 12),
          month: 12,
          category: dCat,
          amount: dAmt,
          payment: String(decVals[d][3] || '').trim(),
          rating: String(decVals[d][4] || '').trim(),
          note: String(decVals[d][5] || '').trim(),
          type: 'expense'
        });
      }
    }

    var logSheet = ss.getSheetByName(FALLBACK_LOG_SHEET);
    if (logSheet && logSheet.getLastRow() > 1) {
      var logVals = logSheet.getDataRange().getValues();
      for (var l = 1; l < logVals.length; l++) {
        var lAmt = parseVndNumber_(logVals[l][2]);
        var lCat = normalizeCategory_(logVals[l][1]);
        var lMonth = parseMonthNum_(logVals[l][6], 12);
        if (lAmt <= 0 || !lCat) continue;
        transactions.push({
          date: formatDateCell_(logVals[l][0], lMonth),
          month: lMonth,
          category: lCat,
          amount: lAmt,
          payment: String(logVals[l][3] || '').trim(),
          rating: String(logVals[l][4] || '').trim(),
          note: String(logVals[l][5] || '').trim(),
          type: 'expense'
        });
      }
    }

    return jsonResponse_({
      success: true,
      ok: true,
      wallet: walletValue,
      totalIncome: totalIncomeValue,
      totalExpense: totalExpenseValue,
      monthlySummary: monthlySummary,
      categoryByMonth: categoryByMonth,
      transactions: transactions.reverse().slice(0, 150),
      updatedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse_({
      success: false,
      ok: false,
      error: String(err && err.message ? err.message : err)
    });
  }
}

/**
 * Tìm dòng trống đầu tiên trong một vùng cột cụ thể (không bao giờ ghi đè dữ liệu sẵn có)
 */
function findFirstEmptyRowInCols_(sheet, startRow, startCol, numCols) {
  var maxR = Math.max(sheet.getLastRow(), startRow);
  var vals = sheet.getRange(startRow, startCol, maxR - startRow + 1, numCols).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    var hasAny = vals[i].some(function(cell) {
      return cell !== '' && cell !== null && cell !== undefined;
    });
    if (hasAny) return startRow + i + 1;
  }
  return startRow;
}

/**
 * POST — Ghi dòng giao dịch mới an toàn vào đúng phần Thu nhập (HUSTLE LIFE) hoặc Chi tiêu (tab tháng / GIAO DỊCH)
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    var rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    var payload = JSON.parse(rawBody);
    var amount = parseVndNumber_(payload.amount);
    if (amount <= 0) {
      return jsonResponse_({ success: false, ok: false, error: 'Số tiền phải lớn hơn 0.' });
    }

    var now = new Date();
    var month = parseMonthNum_(payload.month, now.getMonth() + 1);
    var dateStr = String(payload.date || formatDateCell_(now, month)).trim();
    var category = normalizeCategory_(payload.category || 'Ăn uống');
    var payment = String(payload.payment || 'Sacombank').trim();
    var rating = String(payload.rating || 'Bình Thường').trim();
    var note = String(payload.note || '').trim();
    var txType = String(payload.type || 'expense').toLowerCase();

    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var summarySheet = ss.getSheetByName(SUMMARY_SHEET_NAME);

    // Nhánh 1: Ghi vào bảng Thu nhập "HUSTLE LIFE" (Cột A -> F trên tab TỔNG THU CHI)
    if (txType === 'income' && summarySheet) {
      var nextRow = findFirstEmptyRowInCols_(summarySheet, 5, 1, 6);
      var nextStt = nextRow - 4;
      summarySheet.getRange(nextRow, 1, 1, 6).setValues([[
        nextStt,
        month,
        payload.job || category || 'Hustle',
        amount,
        note,
        payload.score || ''
      ]]);
      return jsonResponse_({
        success: true,
        ok: true,
        sheetName: SUMMARY_SHEET_NAME,
        rowIndex: nextRow,
        transaction: { stt: nextStt, month: month, job: payload.job || category, amount: amount, note: note, type: 'income' },
        updatedAt: now.toISOString()
      });
    }

    // Nhánh 2: Ghi Chi tiêu vào dòng trống cuối cùng của tab tháng tương ứng (hoặc tab GIAO DỊCH)
    var targetSheet = findMonthSheet_(ss, month);
    if (!targetSheet) {
      targetSheet = ss.getSheetByName(FALLBACK_LOG_SHEET);
      if (!targetSheet) {
        targetSheet = ss.insertSheet(FALLBACK_LOG_SHEET);
        targetSheet.getRange(1, 1, 1, 8).setValues([[
          'Ngày', 'Danh mục', 'Số tiền', 'Nguồn tiền', 'Đánh giá', 'Ghi chú', 'Tháng', 'Thời gian ghi'
        ]]).setFontWeight('bold');
      }
    }

    var appendRowIdx = findFirstEmptyRowInCols_(targetSheet, 2, 1, 6);
    targetSheet.getRange(appendRowIdx, 1, 1, 8).setValues([[
      dateStr, category, amount, payment, rating, note, month, now
    ]]);

    return jsonResponse_({
      success: true,
      ok: true,
      sheetName: targetSheet.getName(),
      rowIndex: appendRowIdx,
      transaction: { date: dateStr, month: month, category: category, amount: amount, payment: payment, rating: rating, note: note, type: 'expense' },
      updatedAt: now.toISOString()
    });
  } catch (err) {
    return jsonResponse_({
      success: false,
      ok: false,
      error: String(err && err.message ? err.message : err)
    });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
