/**
 * ============================================================================
 *  جسر الربط الحي (Google Apps Script Web App Bridge) — هوية بيتك
 * ============================================================================
 *  طريقة التثبيت (مرة واحدة فقط):
 *  1. افتح أي شيت (يُفضّل شيت install هوية بيتك) -> Extensions -> Apps Script
 *  2. أضف ملف جديد باسم Bridge.gs (أو الصقه في مشروع مستقل)
 *  3. اختياري للأمان: ضع رمز سري داخل BRIDGE_SECRET (مثلاً "Hawiya2026") ثم اكتبه في إعدادات المنصة
 *  4. Deploy -> New deployment -> Type: Web app
 *     - Execute as: Me
 *     - Who has access: Anyone
 *  5. انسخ رابط الـ Web App وضعه في صفحة "الإعدادات" داخل منصة هوية بيتك
 * ============================================================================
 */

const DEFAULT_FACTORY_ID = '15jzhnQ3jv5U90C_rr6jkB7pG2dV8AHufyzOKJvAQ3Zg';
const DEFAULT_INSTALL_ID = '1JlEVifmJnsiDvieYlsfgJKO9nDJRq5CXjhBgRXFZRBM';
const DEFAULT_REPS_LOG_ID = '1XTJG0o99BLEe-Njcync4NXiU77Fhrv41yfSO-X8wLBc';

// اختياري: اتركه فارغاً '' إذا كنت لا تريد رمز حماية، أو اكتب كلمة سر تستخدمها في إعدادات المنصة
const BRIDGE_SECRET = '';

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function checkAuth(secret) {
  if (!BRIDGE_SECRET) return true;
  return String(secret || '') === String(BRIDGE_SECRET);
}

function getSpreadsheet(target, customIds) {
  customIds = customIds || {};
  let id = '';
  if (target === 'factory') id = customIds.factoryId || DEFAULT_FACTORY_ID;
  else if (target === 'install') id = customIds.installId || DEFAULT_INSTALL_ID;
  else if (target === 'repsLog') id = customIds.repsLogId || DEFAULT_REPS_LOG_ID;
  else id = target;
  return SpreadsheetApp.openById(id);
}

function serializeSheetData(sheet) {
  const range = sheet.getDataRange();
  const values = range.getValues();
  const tz = Session.getScriptTimeZone();
  const rows = values.map(row =>
    row.map(cell => {
      if (cell instanceof Date) {
        return Utilities.formatDate(cell, tz, 'yyyy-MM-dd HH:mm:ss');
      }
      return cell;
    })
  );
  return {
    sheetName: sheet.getName(),
    rowCount: rows.length,
    colCount: rows[0] ? rows[0].length : 0,
    headers: rows[0] || [],
    rows: rows.slice(1)
  };
}

function doGet(e) {
  try {
    const p = e.parameter || {};
    if (!checkAuth(p.secret)) return jsonResponse({ ok: false, error: 'رمز الحماية غير صحيح' });

    const action = p.action || 'ping';
    const customIds = {
      factoryId: p.factoryId,
      installId: p.installId,
      repsLogId: p.repsLogId
    };

    if (action === 'ping') {
      return jsonResponse({ ok: true, message: 'الاتصال بجسر Google Sheets ناجح ✅', timestamp: new Date().toISOString() });
    }

    if (action === 'listSheets') {
      const ss = getSpreadsheet(p.target || 'factory', customIds);
      const sheets = ss.getSheets().map(s => ({
        name: s.getName(),
        rows: s.getLastRow(),
        cols: s.getLastColumn()
      }));
      return jsonResponse({ ok: true, target: p.target, title: ss.getName(), sheets: sheets });
    }

    if (action === 'readSheet') {
      const ss = getSpreadsheet(p.target || 'factory', customIds);
      const sheet = p.sheet ? ss.getSheetByName(p.sheet) : ss.getSheets()[0];
      if (!sheet) return jsonResponse({ ok: false, error: 'التاب غير موجود: ' + p.sheet });
      return jsonResponse({ ok: true, data: serializeSheetData(sheet) });
    }

    if (action === 'readLightOrders') {
      const ss = getSpreadsheet('factory', customIds);
      const includeAllTabs = String(p.includeDaily || 'true') === 'true';
      const lightSet = {};
      const sheets = includeAllTabs ? ss.getSheets() : [ss.getSheets()[0]];
      sheets.forEach(sh => {
        const vals = sh.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) {
          const ord = vals[i][1];
          const kVal = vals[i][10];
          const isLight = kVal === true || String(kVal).trim().toUpperCase() === 'TRUE';
          if (ord && isLight) {
            lightSet[String(ord).trim().replace(/\.0$/, '')] = true;
          }
        }
      });
      return jsonResponse({ ok: true, orders: Object.keys(lightSet) });
    }

    return jsonResponse({ ok: false, error: 'إجراء GET غير معروف: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (!checkAuth(body.secret)) return jsonResponse({ ok: false, error: 'رمز الحماية غير صحيح' });

    const action = body.action;
    const customIds = body.ids || {};

    // 1. كتابة دفعة جديدة في شيت المصنع (factory هوية بيتك)
    if (action === 'writeFactoryBatch') {
      const ss = getSpreadsheet('factory', customIds);
      const sheetName = String(body.sheetName || '').trim();
      const rows = body.rows || []; // array of objects or arrays
      const mode = body.mode || 'create_or_append'; // 'create_or_append' | 'replace'
      const multiOrderRowColors = body.rowColors || [];
      const noteRowFlags = body.noteFlags || [];

      if (!sheetName) return jsonResponse({ ok: false, error: 'اسم التاب مطلوب' });
      if (!rows.length) return jsonResponse({ ok: false, error: 'لا توجد صفوف للإضافة' });

      const headers = ['12', 'order_number', 'address', 'design', 'count', 'type', 'n_order', 'date-of-factory', 'done', 'Column 1', 'light'];
      let sheet = ss.getSheetByName(sheetName);
      let startRow = 2;

      if (sheet && mode === 'replace') {
        sheet.clear();
        sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#1C2B45').setFontColor('#FFFFFF').setHorizontalAlignment('center');
        startRow = 2;
      } else if (!sheet) {
        sheet = ss.insertSheet(sheetName);
        sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#1C2B45').setFontColor('#FFFFFF').setHorizontalAlignment('center');
        startRow = 2;
      } else {
        startRow = sheet.getLastRow() + 1;
        if (startRow === 1) {
          sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#1C2B45').setFontColor('#FFFFFF').setHorizontalAlignment('center');
          startRow = 2;
        }
      }

      const valuesToWrite = rows.map((r, idx) => [
        r.seq != null && r.seq !== '' ? r.seq : (startRow - 1 + idx),
        r.order_number != null ? String(r.order_number) : '',
        r.address || '',
        r.design != null ? r.design : '',
        r.count != null ? Number(r.count) : 1,
        r.type || '',
        r.n_order || '',
        r.city || '',
        r.done === true ? true : false,
        r.phone ? "'" + String(r.phone) : '',
        r.light === true ? true : ''
      ]);

      const writeRange = sheet.getRange(startRow, 1, valuesToWrite.length, headers.length);
      writeRange.setValues(valuesToWrite);
      writeRange.setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);

      // تحويل عمود الجوال لنص لمنع تحوله لتاريخ أو صيغة علمية
      sheet.getRange(startRow, 10, valuesToWrite.length, 1).setNumberFormat('@');
      sheet.getRange(startRow, 2, valuesToWrite.length, 1).setNumberFormat('@');
      // checkboxes للـ done و light
      sheet.getRange(startRow, 9, valuesToWrite.length, 1).insertCheckboxes();
      sheet.getRange(startRow, 11, valuesToWrite.length, 1).insertCheckboxes();

      // تلوين الطلبات المتعددة والحدود الحمراء للملاحظات
      for (let i = 0; i < valuesToWrite.length; i++) {
        const rowRange = sheet.getRange(startRow + i, 1, 1, headers.length);
        if (multiOrderRowColors[i]) {
          rowRange.setBackground(multiOrderRowColors[i]);
        }
        if (noteRowFlags[i]) {
          rowRange.setBorder(true, true, true, true, null, null, '#CC0000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
        }
      }

      return jsonResponse({ ok: true, sheetName: sheetName, writtenRows: valuesToWrite.length, startRow: startRow });
    }

    // 2. إضافة طلبات الفرز إلى تاب install في شيت المتابعة والحسابات
    if (action === 'appendToInstall') {
      const ss = getSpreadsheet('install', customIds);
      const targetName = body.sheetName || 'install';
      const sheet = ss.getSheetByName(targetName) || ss.getSheets()[0];
      const rows = body.rows || [];
      if (!rows.length) return jsonResponse({ ok: false, error: 'لا توجد صفوف لإضافتها' });

      const headerRow = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 16)).getValues()[0];
      const hLower = headerRow.map(h => String(h).trim().toLowerCase());

      // تحديد آخر صف فعلي فيه رقم طلب أو عنوان
      const lastRowRaw = sheet.getLastRow();
      let appendAt = lastRowRaw + 1;
      if (lastRowRaw > 1) {
        const colB = sheet.getRange(2, 2, lastRowRaw - 1, 1).getValues();
        for (let i = colB.length - 1; i >= 0; i--) {
          if (String(colB[i][0]).trim() !== '') {
            appendAt = i + 3;
            break;
          }
          if (i === 0) appendAt = 2;
        }
      }

      const maxCols = Math.max(hLower.length, 16);
      const valuesToWrite = rows.map(r => {
        const out = new Array(maxCols).fill('');
        const setCol = (names, val) => {
          for (const n of names) {
            const idx = hLower.indexOf(n);
            if (idx !== -1) { out[idx] = val; return; }
          }
        };
        setCol(['n'], '');
        setCol(['order_number'], r.order_number != null ? String(r.order_number) : '');
        setCol(['address'], r.address || '');
        setCol(['design'], r.design != null ? r.design : '');
        setCol(['amount', 'count'], r.count != null ? Number(r.count) : 1);
        setCol(['type'], r.type || '');
        setCol(['name_of_installer', 'installer'], r.installer || '');
        setCol(['n_order'], r.n_order || '');
        setCol(['data_of_dis'], r.data_of_dis || new Date());
        setCol(['done'], false);
        setCol(['done_2'], false);
        if (r.light === true) out[15] = true;
        return out;
      });

      const writeRange = sheet.getRange(appendAt, 1, valuesToWrite.length, maxCols);
      writeRange.setValues(valuesToWrite);
      writeRange.setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);

      const colOrderIdx = hLower.indexOf('order_number');
      if (colOrderIdx !== -1) sheet.getRange(appendAt, colOrderIdx + 1, valuesToWrite.length, 1).setNumberFormat('@');
      const colDoneIdx = hLower.indexOf('done');
      if (colDoneIdx !== -1) sheet.getRange(appendAt, colDoneIdx + 1, valuesToWrite.length, 1).insertCheckboxes();
      const colDone2Idx = hLower.indexOf('done_2');
      if (colDone2Idx !== -1) sheet.getRange(appendAt, colDone2Idx + 1, valuesToWrite.length, 1).insertCheckboxes();

      return jsonResponse({ ok: true, sheetName: sheet.getName(), appendedRows: valuesToWrite.length, startRow: appendAt });
    }

    // 3. تحديث حسابات المناديب (cost / P / done sync / colors) في تاب محدد
    if (action === 'updateRepFeesInSheet') {
      const ss = getSpreadsheet('install', customIds);
      const sheetName = body.sheetName || 'install';
      const sheet = ss.getSheetByName(sheetName);
      if (!sheet) return jsonResponse({ ok: false, error: 'التاب غير موجود: ' + sheetName });

      const updates = body.updates || []; // [{rowIndex (1-based sheet row), cost, isLight, done, person, data_of_install, highlight}]
      if (!updates.length) return jsonResponse({ ok: false, error: 'لا توجد تحديثات' });

      const lastRow = sheet.getLastRow();
      const maxCols = Math.max(sheet.getLastColumn(), 16);
      const range = sheet.getRange(1, 1, lastRow, maxCols);
      const vals = range.getValues();
      const bgs = range.getBackgrounds();
      const headers = vals[0].map(h => String(h).trim().toLowerCase());

      const colDone = headers.indexOf('done');
      const colDate = headers.indexOf('data_of_install');
      const colPerson = headers.indexOf('person');
      const colCost = headers.indexOf('cost');
      const colP = 15;

      updates.forEach(u => {
        const idx = u.rowIndex - 1;
        if (idx < 1 || idx >= vals.length) return;
        if (colDone !== -1 && u.done !== undefined) vals[idx][colDone] = u.done;
        if (colPerson !== -1 && u.person !== undefined) vals[idx][colPerson] = u.person;
        if (colDate !== -1 && u.data_of_install !== undefined) vals[idx][colDate] = u.data_of_install;
        if (colCost !== -1) vals[idx][colCost] = u.cost;
        vals[idx][colP] = u.isLight ? true : '';
        if (colCost !== -1) bgs[idx][colCost] = u.highlight || '#ffffff';
      });

      range.setValues(vals);
      range.setBackgrounds(bgs);
      return jsonResponse({ ok: true, sheetName: sheetName, updatedCount: updates.length });
    }

    // 4. إقفال الشهر: إنشاء تاب باسم الشهر ونقل الصفوف المنجزة من install إليه وحذفها من الأساسي
    if (action === 'closeMonth') {
      const ss = getSpreadsheet('install', customIds);
      const sourceName = body.sourceSheet || 'install';
      const targetName = String(body.monthSheetName || '').trim();
      const accountMonthVal = body.accountMonthValue || '';
      const calcResultsMap = body.calcResults || null; // optional: {rowIndex (1-based): {cost, isLight, highlight}}

      if (!targetName) return jsonResponse({ ok: false, error: 'اسم تاب الشهر مطلوب (مثلاً شهر12)' });

      const srcSheet = ss.getSheetByName(sourceName);
      if (!srcSheet) return jsonResponse({ ok: false, error: 'التاب الأساسي غير موجود: ' + sourceName });

      const lastRow = srcSheet.getLastRow();
      const maxCols = Math.max(srcSheet.getLastColumn(), 16);
      if (lastRow < 2) return jsonResponse({ ok: false, error: 'لا توجد بيانات للنقل' });

      const range = srcSheet.getRange(1, 1, lastRow, maxCols);
      const vals = range.getValues();
      const bgs = range.getBackgrounds();
      const headers = vals[0];
      const hLower = headers.map(h => String(h).trim().toLowerCase());

      const colDone = hLower.indexOf('done');
      const colCost = hLower.indexOf('cost');
      const colMonth = hLower.indexOf('شهر الحساب');
      const colP = 15;

      const rowsToMove = [];
      const bgsToMove = [];
      const rowsToKeep = [];
      const bgsToKeep = [];

      for (let i = 1; i < vals.length; i++) {
        const row = vals[i];
        const bg = bgs[i];
        const isDone = colDone !== -1 && (row[colDone] === true || String(row[colDone]).trim().toUpperCase() === 'TRUE');
        const hasIdentity = String(row[1] || '').trim() !== '' || String(row[2] || '').trim() !== '';

        if (isDone && hasIdentity) {
          if (calcResultsMap && calcResultsMap[i + 1]) {
            const cr = calcResultsMap[i + 1];
            if (colCost !== -1 && cr.cost !== undefined) row[colCost] = cr.cost;
            row[colP] = cr.isLight ? true : '';
            if (colCost !== -1 && cr.highlight) bg[colCost] = cr.highlight;
          }
          if (colMonth !== -1 && accountMonthVal) row[colMonth] = accountMonthVal;
          rowsToMove.push(row);
          bgsToMove.push(bg);
        } else if (hasIdentity) {
          rowsToKeep.push(row);
          bgsToKeep.push(bg);
        }
      }

      if (!rowsToMove.length) {
        return jsonResponse({ ok: false, error: 'لا توجد صفوف بحالة done = TRUE للنقل' });
      }

      // إنشاء أو فتح تاب الشهر
      let monthSheet = ss.getSheetByName(targetName);
      let destStart = 2;
      if (!monthSheet) {
        monthSheet = ss.insertSheet(targetName);
        monthSheet.getRange(1, 1, 1, maxCols).setValues([headers]).setFontWeight('bold').setHorizontalAlignment('center');
        destStart = 2;
      } else {
        destStart = monthSheet.getLastRow() + 1;
      }

      monthSheet.getRange(destStart, 1, rowsToMove.length, maxCols).setValues(rowsToMove);
      monthSheet.getRange(destStart, 1, rowsToMove.length, maxCols).setBackgrounds(bgsToMove);
      monthSheet.getRange(destStart, 1, rowsToMove.length, maxCols).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
      if (colDone !== -1) monthSheet.getRange(destStart, colDone + 1, rowsToMove.length, 1).insertCheckboxes();
      const colDone2 = hLower.indexOf('done_2');
      if (colDone2 !== -1) monthSheet.getRange(destStart, colDone2 + 1, rowsToMove.length, 1).insertCheckboxes();

      // تنظيف التاب الأساسي وإبقاء الصفوف غير المنجزة فقط
      if (lastRow > 1) {
        srcSheet.getRange(2, 1, lastRow - 1, maxCols).clearContent().setBackground('#ffffff');
      }
      if (rowsToKeep.length) {
        srcSheet.getRange(2, 1, rowsToKeep.length, maxCols).setValues(rowsToKeep);
        srcSheet.getRange(2, 1, rowsToKeep.length, maxCols).setBackgrounds(bgsToKeep);
        if (colDone !== -1) srcSheet.getRange(2, colDone + 1, rowsToKeep.length, 1).insertCheckboxes();
        if (colDone2 !== -1) srcSheet.getRange(2, colDone2 + 1, rowsToKeep.length, 1).insertCheckboxes();
      }

      return jsonResponse({
        ok: true,
        monthSheetName: targetName,
        movedRows: rowsToMove.length,
        remainingInSource: rowsToKeep.length
      });
    }

    return jsonResponse({ ok: false, error: 'إجراء POST غير معروف: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}
