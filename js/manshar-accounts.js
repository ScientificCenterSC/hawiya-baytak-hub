/* ==========================================================================
   منشر — الخطوة 3: حساب رواتب المناديب (Audited_Detailed_Racks) + إقفال الشهر
   ========================================================================== */

window.HB = window.HB || {};

HB.MansharAccounts = {
  state: {
    headers: [],
    rawRows: [],
    sourceSheetName: 'Sheet1',
    calculatedRows: [],
    summaryRows: [],
    pendingFinanceByRep: {}
  },

  init() {
    if (!document.getElementById('btn-ms-acc-calc')) return;

    // Subtabs
    document.querySelectorAll('#view-manshar-accounts .subtab-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        document.querySelectorAll('#view-manshar-accounts .subtab-btn').forEach(b => b.classList.remove('active'));
        document.querySelectorAll('#view-manshar-accounts .subtab-panel').forEach(p => p.classList.remove('active'));
        btn.classList.add('active');
        document.getElementById(`ms-subtab-${btn.dataset.msSubtab}`).classList.add('active');
      });
    });

    HB.bindUploadBox('box-ms-acc-file', 'ms-acc-excel-file', 'lbl-ms-acc-file', async (file) => {
      if (!file) return;
      try {
        const wb = await HB.readSpreadsheetFile(file);
        const obj = HB.matrixToObjects(HB.sheetToMatrix(wb.Sheets[wb.SheetNames[0]]));
        this.state.headers = obj.headers;
        this.state.rawRows = obj.rows;
        this.state.sourceSheetName = wb.SheetNames[0];
        this.showLoadedInfo(`ملف محلي: ${file.name} (${obj.rows.length} صف — تاب "${wb.SheetNames[0]}")`);
        HB.toast(`تم تحميل ${obj.rows.length} صف للحسابات.`, 'success');
      } catch (err) {
        HB.toast('تعذّر قراءة ملف Excel/CSV.', 'error');
      }
    });

    HB.bindSelectWithCustom('ms-acc-sheet-name', 'ms-acc-sheet-custom');

    const monthNum = new Date().getMonth() + 1;
    const cmSel = document.getElementById('ms-cm-sheet-name');
    const cmAcc = document.getElementById('ms-cm-account-month');
    const monthAr = { 1: 'يناير', 2: 'فبراير', 3: 'مارس', 4: 'أبريل', 5: 'مايو', 6: 'يونيو', 7: 'يوليو', 8: 'أغسطس', 9: 'سبتمبر', 10: 'أكتوبر', 11: 'نوفمبر', 12: 'ديسمبر' };
    cmSel.innerHTML = Array.from({ length: 12 }, (_, i) => `<option value="شهر${i + 1}">شهر${i + 1} (${monthAr[i + 1]})</option>`).join('') + '<option value="__custom__">+ اسم آخر...</option>';
    cmSel.value = `شهر${monthNum}`;
    cmAcc.value = String(monthNum);
    HB.bindSelectWithCustom('ms-cm-sheet-name', 'ms-cm-sheet-custom', (val) => {
      const m = String(val || '').match(/شهر\s*(\d+)/);
      if (m) cmAcc.value = m[1];
    });

    document.getElementById('btn-ms-acc-load-tabs').addEventListener('click', () => this.loadDisTabs(true));
    document.getElementById('btn-ms-acc-fetch-sheet').addEventListener('click', () => this.fetchDisSheet());
    document.getElementById('btn-ms-acc-calc').addEventListener('click', () => this.calculate());
    document.getElementById('btn-ms-acc-download').addEventListener('click', () => this.downloadAuditedExcel());
    document.getElementById('btn-ms-acc-push').addEventListener('click', () => this.pushFeesLive());
    document.getElementById('btn-ms-cm-preview').addEventListener('click', () => this.previewCloseMonth());
    document.getElementById('btn-ms-cm-download').addEventListener('click', () => this.downloadCloseMonthExcel());
    document.getElementById('btn-ms-cm-execute').addEventListener('click', () => this.executeCloseMonthLive());
  },

  showLoadedInfo(text) {
    document.getElementById('ms-acc-loaded-info').innerHTML =
      `<div class="alert alert-success" style="margin-bottom:0;"><strong>البيانات المحمّلة:</strong> ${HB.escapeHtml(text)}</div>`;
  },

  async loadDisTabs(showFeedback = true) {
    try {
      const sheets = await HB.Bridge.listSheets('mansharDis');
      const exclude = new Set(['باسورد', 'password', 'نواقص', 'account_exports', 'account_exports_data', 'تقرير التركيبات', 'الطلبات_الإضافية', 'sheet11']);
      const count = HB.populateTabSelect('ms-acc-sheet-name', sheets, exclude);
      if (showFeedback) HB.toast(`تم تحديث القائمة لايف: ${count} تاب من شيت dis ✅`, 'success');
    } catch (err) {
      if (showFeedback) HB.toast(err.message || 'تعذّر تحديث التابات.', 'error');
    }
  },

  async fetchDisSheet() {
    const sheetName = HB.getSelectValue('ms-acc-sheet-name', 'ms-acc-sheet-custom') || 'Sheet1';
    HB.setLoading('ms-acc-loading', 'ms-acc-loading-text', true, `جاري جلب تاب "${sheetName}" من شيت dis...`);
    try {
      const data = await HB.Bridge.readSheet('mansharDis', sheetName);
      const obj = HB.matrixToObjects([data.headers, ...data.rows]);
      this.state.headers = obj.headers;
      this.state.rawRows = obj.rows;
      this.state.sourceSheetName = sheetName;
      this.showLoadedInfo(`شيت dis الحي → تاب "${sheetName}" (${obj.rows.length} صف)`);
      HB.toast(`تم جلب ${obj.rows.length} صف من dis → "${sheetName}" ✅`, 'success');
    } catch (err) {
      HB.toast(err.message || 'فشل جلب التاب.', 'error', 5000);
    } finally {
      HB.setLoading('ms-acc-loading', 'ms-acc-loading-text', false);
    }
  },

  async fetchPendingFinanceMap() {
    try {
      const data = await HB.Bridge.readSheet('mansharInstallLog', 'مراجعة_المالية');
      const obj = HB.matrixToObjects([data.headers, ...data.rows]);
      const byRep = {};
      for (const r of obj.rows) {
        const done = String(r['تم من شهد'] ?? '').trim().toUpperCase();
        if (done === 'TRUE' || done === '1') continue;
        const rep = String(r['المندوب'] || '').trim();
        const amt = parseFloat(String(r['المبلغ'] || '').replace(/,/g, '')) || 0;
        if (!rep) continue;
        if (!byRep[rep]) byRep[rep] = { amount: 0, count: 0 };
        byRep[rep].amount += amt;
        byRep[rep].count += 1;
      }
      this.state.pendingFinanceByRep = byRep;
    } catch (e) {
      this.state.pendingFinanceByRep = {};
    }
  },

  getColVal(row, aliases) {
    const keys = Object.keys(row);
    for (const a of aliases) {
      const found = keys.find(k => k.trim().toLowerCase() === a.toLowerCase());
      if (found) return row[found];
    }
    return '';
  },

  async calculate() {
    if (!this.state.rawRows.length) {
      HB.toast('اجلبي بيانات تاب من شيت dis أو ارفعي ملفاً أولاً.', 'warning');
      return;
    }
    HB.setLoading('ms-acc-loading', 'ms-acc-loading-text', true, 'جاري حساب رواتب منشر ومراجعة المعلّقات المالية...');
    try {
      await this.fetchPendingFinanceMap();

      const limitStr = document.getElementById('ms-acc-limit-date').value || '2026-07-20';
      const limitDate = new Date(`${limitStr}T00:00:00`);
      const syncDone = document.getElementById('ms-acc-sync-done').checked;

      // المرحلة الأولى: مزامنة الطلبات المكتملة
      const completedOrders = {};
      const parsed = this.state.rawRows.map(r => {
        const orderNum = HB.cleanOrderNum(this.getColVal(r, ['order_number', 'رقم الطلب']));
        const doneRaw = String(this.getColVal(r, ['done']) ?? '').trim().toLowerCase();
        const isDone = doneRaw === 'true' || doneRaw === '1' || doneRaw === '1.0' || doneRaw === 'yes';
        const dVal = HB.parseFlexibleDate(this.getColVal(r, ['data_of_install', 'date_of_install']));
        const person = String(this.getColVal(r, ['person', 'المندوب']) || '').trim();
        const amount = Math.max(1, parseInt(this.getColVal(r, ['amount', 'count', 'الكمية']), 10) || 1);
        const design = String(this.getColVal(r, ['design']) || '').trim().toLowerCase();
        const nOrder = String(this.getColVal(r, ['n_order']) || '').trim();
        if (syncDone && isDone && orderNum) {
          if (!completedOrders[orderNum]) {
            completedOrders[orderNum] = { date: dVal, person };
          }
        }
        return { raw: r, rowIndex: r.__rowIndex, orderNum, isDone, dVal, person, amount, design, nOrder };
      });

      // المرحلة الثانية: الحساب بنفس منطق rep_accounts_manshar_colab.py بالضبط
      const seenOrders = new Set();
      const calculatedRows = [];
      const repMap = {};

      for (const item of parsed) {
        let { isDone, dVal, person, orderNum, amount, design, nOrder } = item;
        if (syncDone && completedOrders[orderNum]) {
          isDone = true;
          if (completedOrders[orderNum].date) dVal = completedOrders[orderNum].date;
          if (completedOrders[orderNum].person) person = completedOrders[orderNum].person;
        }

        const isSandooq = design.includes('2') || design.includes('صندوق') || design.includes('ذكي');
        const isHadidi = design.includes('1') || design.includes('حديدي') || design.includes('مطور') || !isSandooq;
        const isAfter = Boolean(dVal && dVal > limitDate);
        const orderKey = `${orderNum}_${nOrder}`;

        let hFirst = 0, hRep = 0, sandooq = 0, oldCnt = 0;
        if (isDone && orderNum) {
          if (!isAfter) {
            oldCnt = amount;
            seenOrders.add(orderKey);
          } else if (!seenOrders.has(orderKey)) {
            if (isHadidi) { hFirst = 1; hRep = Math.max(0, amount - 1); }
            else { sandooq = amount; }
            seenOrders.add(orderKey);
          } else {
            if (isHadidi) hRep = amount;
            else sandooq = amount;
          }
        }

        const cost = (hFirst * 30) + (hRep * 20) + (sandooq * 20) + (oldCnt * 20);
        calculatedRows.push({
          rowIndex: item.rowIndex,
          order_number: orderNum,
          n_order: nOrder,
          design: item.design,
          amount,
          done: isDone,
          data_of_install: dVal ? HB.formatDateISO(dVal) : '',
          person,
          hFirst, hRep, sandooq, oldCnt,
          cost: isDone && orderNum ? cost : ''
        });

        if (isDone && person) {
          if (!repMap[person]) repMap[person] = { person, hFirst: 0, hRep: 0, sandooq: 0, oldCnt: 0 };
          repMap[person].hFirst += hFirst;
          repMap[person].hRep += hRep;
          repMap[person].sandooq += sandooq;
          repMap[person].oldCnt += oldCnt;
        }
      }

      const summaryRows = Object.values(repMap).map(r => {
        const hFirstTot = r.hFirst * 30;
        const hRepTot = r.hRep * 20;
        const sandooqTot = r.sandooq * 20;
        const oldTot = r.oldCnt * 20;
        const grand = hFirstTot + hRepTot + sandooqTot + oldTot;
        const pendingFin = this.state.pendingFinanceByRep[r.person] || { amount: 0, count: 0 };
        return {
          person: r.person,
          hFirst: r.hFirst, hFirstTot,
          hRep: r.hRep, hRepTot,
          sandooq: r.sandooq, sandooqTot,
          oldCnt: r.oldCnt, oldTot,
          grand,
          pendingFinAmt: pendingFin.amount,
          pendingFinCnt: pendingFin.count
        };
      }).sort((a, b) => b.grand - a.grand);

      this.state.calculatedRows = calculatedRows;
      this.state.summaryRows = summaryRows;

      const grandTotal = summaryRows.reduce((s, r) => s + r.grand, 0);
      const totalPieces = summaryRows.reduce((s, r) => s + r.hFirst + r.hRep + r.sandooq + r.oldCnt, 0);
      const pendingAll = Object.values(this.state.pendingFinanceByRep).reduce((s, x) => s + x.amount, 0);

      HB.renderKpis('ms-acc-kpis', [
        { label: 'عدد المناديب', value: summaryRows.length, variant: 'navy' },
        { label: 'إجمالي القطع المنجزة', value: totalPieces },
        { label: 'إجمالي الرواتب المستحقة', value: `${grandTotal.toLocaleString()} ر.س`, variant: 'success' },
        { label: 'معلّق مراجعة_المالية (FALSE)', value: `${pendingAll.toLocaleString()} ر.س`, variant: pendingAll ? 'warning' : 'success' }
      ]);

      const totalRowHtml = `<tr style="background:#BFDBFE;color:#1E3A8A;font-weight:800;">
        <td>الإجمالي الكلي للشركة</td>
        <td>${summaryRows.reduce((s, r) => s + r.hFirst, 0)}</td>
        <td>${summaryRows.reduce((s, r) => s + r.hFirstTot, 0).toLocaleString()}</td>
        <td>${summaryRows.reduce((s, r) => s + r.hRep, 0)}</td>
        <td>${summaryRows.reduce((s, r) => s + r.hRepTot, 0).toLocaleString()}</td>
        <td>${summaryRows.reduce((s, r) => s + r.sandooq, 0)}</td>
        <td>${summaryRows.reduce((s, r) => s + r.sandooqTot, 0).toLocaleString()}</td>
        <td>${summaryRows.reduce((s, r) => s + r.oldCnt, 0)}</td>
        <td>${summaryRows.reduce((s, r) => s + r.oldTot, 0).toLocaleString()}</td>
        <td>${grandTotal.toLocaleString()} ر.س</td>
        <td>${pendingAll ? `${pendingAll.toLocaleString()} ر.س` : '—'}</td>
      </tr>`;

      HB.renderTable(document.getElementById('ms-acc-summary-table'), [
        { key: 'person', label: 'اسم المندوب' },
        { key: 'hFirst', label: 'الحديدي أساسي (عدد)' },
        { key: 'hFirstTot', label: 'الحديدي أساسي (إجمالي)' },
        { key: 'hRep', label: 'الحديدي مكرر (عدد)' },
        { key: 'hRepTot', label: 'الحديدي مكرر (إجمالي)' },
        { key: 'sandooq', label: 'الصندوق (عدد)' },
        { key: 'sandooqTot', label: 'الصندوق (إجمالي)' },
        { key: 'oldCnt', label: 'قبل 21 يوليو (عدد)' },
        { key: 'oldTot', label: 'قبل 21 يوليو (إجمالي)' },
        { key: 'grand', label: 'الإجمالي المستحق', render: r => `<strong>${r.grand.toLocaleString()}</strong>` },
        { key: 'pendingFinAmt', label: 'معلّق مراجعة_المالية (للمعاينة)', render: r => r.pendingFinAmt ? `<span class="badge badge-warning">${r.pendingFinAmt.toLocaleString()} (${r.pendingFinCnt})</span>` : '—' }
      ], summaryRows, { totalRowHtml });

      document.getElementById('btn-ms-acc-download').disabled = false;
      document.getElementById('btn-ms-acc-push').disabled = false;
      HB.toast(`تم حساب رواتب ${summaryRows.length} مندوب بإجمالي ${grandTotal.toLocaleString()} ر.س ✅`, 'success');
    } catch (err) {
      HB.toast(err.message || 'خطأ أثناء حساب الرواتب.', 'error', 5000);
    } finally {
      HB.setLoading('ms-acc-loading', 'ms-acc-loading-text', false);
    }
  },

  async downloadAuditedExcel() {
    if (!this.state.summaryRows.length) return;
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('مراجعة حسابات المناشر', { views: [{ rightToLeft: true }] });

    const headers = [
      'اسم المندوب',
      'الحديدي أساسي (عدد)', 'الحديدي أساسي (إجمالي)',
      'الحديدي مكرر (عدد)', 'الحديدي مكرر (إجمالي)',
      'الصندوق (عدد)', 'الصندوق (إجمالي)',
      'قبل 21 يوليو (عدد)', 'قبل 21 يوليو (إجمالي)',
      'الإجمالي الكلي المستحق'
    ];
    ws.addRow(headers);
    ws.getRow(1).eachCell(c => {
      c.font = { name: 'Cairo', bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      c.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
    });

    this.state.summaryRows.forEach(r => {
      const row = ws.addRow([r.person, r.hFirst, r.hFirstTot, r.hRep, r.hRepTot, r.sandooq, r.sandooqTot, r.oldCnt, r.oldTot, r.grand]);
      row.eachCell(c => {
        c.font = { name: 'Cairo' };
        c.alignment = { horizontal: 'center', vertical: 'middle' };
        c.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
      });
    });

    const tot = ws.addRow([
      'الإجمالي الكلي للشركة',
      this.state.summaryRows.reduce((s, r) => s + r.hFirst, 0),
      this.state.summaryRows.reduce((s, r) => s + r.hFirstTot, 0),
      this.state.summaryRows.reduce((s, r) => s + r.hRep, 0),
      this.state.summaryRows.reduce((s, r) => s + r.hRepTot, 0),
      this.state.summaryRows.reduce((s, r) => s + r.sandooq, 0),
      this.state.summaryRows.reduce((s, r) => s + r.sandooqTot, 0),
      this.state.summaryRows.reduce((s, r) => s + r.oldCnt, 0),
      this.state.summaryRows.reduce((s, r) => s + r.oldTot, 0),
      this.state.summaryRows.reduce((s, r) => s + r.grand, 0)
    ]);
    tot.eachCell(c => {
      c.font = { name: 'Cairo', bold: true, color: { argb: 'FF1E3A8A' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFBFDBFE' } };
      c.alignment = { horizontal: 'center', vertical: 'middle' };
      c.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
    });

    // جدول دليل الأسعار الجانبي
    const pCol = 12;
    ws.getCell(1, pCol).value = 'النوع / التصنيف';
    ws.getCell(1, pCol + 1).value = 'السعر (ر.س)';
    [ws.getCell(1, pCol), ws.getCell(1, pCol + 1)].forEach(c => {
      c.font = { name: 'Cairo', bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF047857' } };
      c.alignment = { horizontal: 'center', vertical: 'middle' };
      c.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
    });
    [['الحديدي (أساسي)', 30], ['الحديدي (مكرر)', 20], ['الصندوق (فردي أو مكرر)', 20], ['أي طلب قبل 21/7', 20]].forEach((p, idx) => {
      const c1 = ws.getCell(idx + 2, pCol);
      const c2 = ws.getCell(idx + 2, pCol + 1);
      c1.value = p[0]; c2.value = p[1];
      [c1, c2].forEach(c => {
        c.font = { name: 'Cairo' };
        c.alignment = { horizontal: 'center', vertical: 'middle' };
        c.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
      });
    });

    HB.autoFitWorksheet(ws, 28);
    const buf = await wb.xlsx.writeBuffer();
    HB.downloadBlob(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), 'Audited_Detailed_Racks.xlsx');
    HB.toast('تم تحميل Audited_Detailed_Racks.xlsx ✅', 'success');
  },

  async pushFeesLive() {
    if (!this.state.calculatedRows.length) return;
    if (!HB.Bridge.isConfigured()) {
      HB.toast('ضعي رابط الجسر في الإعدادات أولاً.', 'warning', 5000);
      HB.navigate('settings');
      return;
    }
    if (!confirm(`سيتم تحديث عمود cost والمزامنة لـ ${this.state.calculatedRows.length} صف في dis → "${this.state.sourceSheetName}". متابعة؟`)) return;
    HB.setLoading('ms-acc-loading', 'ms-acc-loading-text', true, 'جاري تحديث الأجور في شيت dis...');
    try {
      const res = await HB.Bridge.post('updateMansharDisFees', {
        sheetName: this.state.sourceSheetName,
        updates: this.state.calculatedRows.map(r => ({
          rowIndex: r.rowIndex,
          cost: r.cost,
          done: r.done,
          person: r.person,
          data_of_install: r.data_of_install
        }))
      });
      HB.toast(`تم تحديث ${res.updatedCount} صف في dis بنجاح ✅`, 'success');
    } catch (err) {
      HB.toast(err.message || 'فشل التحديث.', 'error');
    } finally {
      HB.setLoading('ms-acc-loading', 'ms-acc-loading-text', false);
    }
  },

  previewCloseMonth() {
    if (!this.state.rawRows.length) {
      HB.toast('اجلبي تاب Sheet1 من شيت dis أولاً.', 'warning');
      return;
    }
    const doneRows = this.state.rawRows.filter(r => {
      const v = String(this.getColVal(r, ['done']) ?? '').trim().toUpperCase();
      return v === 'TRUE' || v === '1';
    });
    const keepRows = this.state.rawRows.length - doneRows.length;
    const monthName = HB.getSelectValue('ms-cm-sheet-name', 'ms-cm-sheet-custom') || 'شهر12';
    HB.renderKpis('ms-cm-kpis', [
      { label: `سيُنقل إلى "${monthName}"`, value: doneRows.length, variant: 'success' },
      { label: `سيبقى في "${this.state.sourceSheetName}"`, value: keepRows, variant: 'warning' },
      { label: 'إجمالي الصفوف', value: this.state.rawRows.length, variant: 'navy' }
    ]);
    document.getElementById('btn-ms-cm-download').disabled = !doneRows.length;
    document.getElementById('btn-ms-cm-execute').disabled = !doneRows.length;
  },

  async downloadCloseMonthExcel() {
    const monthName = HB.getSelectValue('ms-cm-sheet-name', 'ms-cm-sheet-custom') || 'شهر12';
    const accMonth = document.getElementById('ms-cm-account-month').value || '';
    const hdrs = this.state.headers;
    const doneRows = [], keepRows = [];
    this.state.rawRows.forEach(r => {
      const arr = hdrs.map(h => r[h] ?? '');
      const mIdx = hdrs.findIndex(h => h.trim() === 'شهر الحساب');
      const v = String(this.getColVal(r, ['done']) ?? '').trim().toUpperCase();
      if (v === 'TRUE' || v === '1') {
        if (mIdx !== -1 && accMonth) arr[mIdx] = accMonth;
        doneRows.push(arr);
      } else {
        keepRows.push(arr);
      }
    });
    const blob = await HB.buildGenericStyledWorkbook([
      { name: monthName, headerColor: '#3D2314', headers: hdrs, rows: doneRows },
      { name: this.state.sourceSheetName, headerColor: '#1C2B45', headers: hdrs, rows: keepRows }
    ]);
    HB.downloadBlob(blob, `منشر_إقفال_${monthName}.xlsx`);
    HB.toast(`تم تحميل منشر_إقفال_${monthName}.xlsx ✅`, 'success');
  },

  async executeCloseMonthLive() {
    const monthName = HB.getSelectValue('ms-cm-sheet-name', 'ms-cm-sheet-custom');
    if (!monthName) return;
    if (!HB.Bridge.isConfigured()) {
      HB.toast('ضعي رابط الجسر في الإعدادات أولاً.', 'warning', 5000);
      HB.navigate('settings');
      return;
    }
    if (!confirm(`تأكيد إقفال الشهر في منشر:\nنقل الصفوف المنجزة (done=TRUE) من "${this.state.sourceSheetName}" إلى "${monthName}" وإزالتها من الأساسي؟`)) return;
    HB.setLoading('ms-acc-loading', 'ms-acc-loading-text', true, `جاري إقفال الشهر (${monthName})...`);
    try {
      const calcMap = {};
      this.state.calculatedRows.forEach(r => { calcMap[r.rowIndex] = { cost: r.cost }; });
      const res = await HB.Bridge.post('closeMansharMonth', {
        sourceSheet: this.state.sourceSheetName,
        monthSheetName: monthName,
        accountMonthValue: document.getElementById('ms-cm-account-month').value || '',
        calcResults: Object.keys(calcMap).length ? calcMap : null
      });
      HB.toast(`تم إقفال "${res.monthSheetName}" — نُقل ${res.movedRows} صف وبقي ${res.remainingInSource} صف ✅`, 'success', 6000);
      HB.syncAllLiveTabs(false);
    } catch (err) {
      HB.toast(err.message || 'فشل إقفال الشهر.', 'error');
    } finally {
      HB.setLoading('ms-acc-loading', 'ms-acc-loading-text', false);
    }
  }
};
