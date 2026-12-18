/**
 * LV QLCT — Google Apps Script 2-Way Sync API (Tab: TỔNG THU CHI)
 * Google Sheet ID: 193Yk_PXDNL6JD96losv1KEh9DliykeOJSym0XGJDTmY (gid=1090558433)
 *
 * CẤU TRÚC Ô & BẢNG ĐỌC TRỰC TIẾP TRÊN TAB "TỔNG THU CHI":
 * - Tổng thu nhập: Ô C1
 * - Ví tiền:       Ô C2 (fallback B2)
 * - Tổng chi tiêu: Ô O1 (fallback P1)
 * - ANNUAL INCOME (Hàng 5–12, Cột I–M): Tháng, Số tiền (Thu), Target, Đã tiêu (Chi), Tiết kiệm
 * - EXPENSES IN DETAILS / MONTH (Hàng 5–12, Cột O–Y): Tháng, [Tổng Chi], 9 danh mục chi tiết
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

function readNumericCell_(sheet, primaryA1, fallbackA1) {
  var v1 = sheet.getRange(primaryA1).getValue();
  if (v1 !== '' && v1 !== null && v1 !== undefined) {
    var n1 = parseVndNumber_(v1);
    if (typeof v1 === 'number' || n1 !== 0) return n1;
  }
  if (fallbackA1) {
    var v2 = sheet.getRange(fallbackA1).getValue();
    return parseVndNumber_(v2);
  }
  return 0;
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
 * Đọc trực tiếp tab "TỔNG THU CHI" (C1, C2, O1, I5:M12, O4:Y12, A5:F) + tab chi tiết nếu có
 */
function doGet(e) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
    if (!sheet) {
      return jsonResponse_({ success: false, ok: false, error: 'Không tìm thấy tab "' + SUMMARY_SHEET_NAME + '".' });
    }

    // 1. Đọc đúng các ô tiêu đề KPI
    var totalIncomeValue = readNumericCell_(sheet, 'C1', 'B1');
    var walletValue = readNumericCell_(sheet, 'C2', 'B2');
    var totalExpenseValue = readNumericCell_(sheet, 'O1', 'P1');

    // 2. Đọc bảng "ANNUAL INCOME" (Hàng 5 -> 12, Cột I -> M: Tháng, Số tiền, Target, Đã tiêu, Tiết kiệm)
    var annualRows = sheet.getRange('I5:M12').getValues();
    var monthlySummary = [];
    for (var i = 0; i < annualRows.length; i++) {
      var row = annualRows[i];
      var mNum = parseMonthNum_(row[0], 5 + i);
      var inc = parseVndNumber_(row[1]);
      var tgt = parseVndNumber_(row[2]);
      var exp = parseVndNumber_(row[3]);
      var sav = (row[4] !== '' && row[4] !== null && row[4] !== undefined)
        ? parseVndNumber_(row[4])
        : (inc - exp);
      monthlySummary.push({
        month: mNum,
        income: inc,
        target: tgt,
        expense: exp,
        savings: sav
      });
    }

    // 3. Đọc bảng "EXPENSES IN DETAILS / MONTH" (Hàng 5 -> 12, Cột O -> Y)
    // Tự khớp tiêu đề ở hàng 4 (hoặc hàng 3) để xử lý chuẩn cả layout O..X (10 cột) và O..Y (11 cột có Tổng Chi)
    var detailHeaderRow4 = sheet.getRange('O4:Y4').getValues()[0];
    var detailHeaderRow3 = sheet.getRange('O3:Y3').getValues()[0];
    var detailRows = sheet.getRange('O5:Y12').getValues();

    var catColIndex = {};
    for (var colIdx = 0; colIdx < detailHeaderRow4.length; colIdx++) {
      var h4 = normalizeCategory_(detailHeaderRow4[colIdx]);
      var h3 = normalizeCategory_(detailHeaderRow3[colIdx]);
      if (QLCT_CATEGORIES.indexOf(h4) >= 0) catColIndex[h4] = colIdx;
      else if (QLCT_CATEGORIES.indexOf(h3) >= 0) catColIndex[h3] = colIdx;
    }

    // Fallback theo vị trí nếu tiêu đề khác tên: kiểm tra cột P có phải "Tổng Chi" không
    var colPHeader = String(detailHeaderRow4[1] || detailHeaderRow3[1] || '').toLowerCase();
    var startOffset = (colPHeader.indexOf('tổng') >= 0 || colPHeader.indexOf('total') >= 0) ? 2 : 1;
    for (var ci = 0; ci < QLCT_CATEGORIES.length; ci++) {
      var cname = QLCT_CATEGORIES[ci];
      if (catColIndex[cname] === undefined) {
        catColIndex[cname] = startOffset + ci;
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
