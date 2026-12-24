/* ==========================================================================
   الخطوة 3: حساب أجور المناديب + ملخص الأعداد والمرتبات + إقفال الشهر
   ========================================================================== */

window.HB = window.HB || {};

HB.AccountsModule = {
  state: {
    headers: [],
    rawRows: [],
    sourceSheetName: 'install',
    factoryLightSet: null,
    calculatedRows: [],
    summaryData: null
  },

  init() {
    // Subtabs
    document.querySelectorAll('#view-accounts .subtab-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        document.querySelectorAll('#view-accounts .subtab-btn').forEach(b => b.classList.remove('active'));
        document.querySelectorAll('#view-accounts .subtab-panel').forEach(p => p.classList.remove('active'));
        btn.classList.add('active');
        document.getElementById(`subtab-${btn.dataset.subtab}`).classList.add('active');
      });
    });

    // Uploads
    HB.bindUploadBox('box-acc-file', 'acc-excel-file', 'lbl-acc-file', async (file) => {
      if (!file) return;
      try {
        const wb = await HB.readSpreadsheetFile(file);
        const ws = wb.Sheets[wb.SheetNames[0]];
        const obj = HB.matrixToObjects(HB.sheetToMatrix(ws));
        this.state.headers = obj.headers;
        this.state.rawRows = obj.rows;
        this.state.sourceSheetName = wb.SheetNames[0];
        this.showLoadedInfo(`ملف محلي: ${file.name} (${obj.rows.length} صف — تاب "${wb.SheetNames[0]}")`);
        HB.toast(`تم تحميل ${obj.rows.length} صف للحسابات.`, 'success');
      } catch (err) {
        HB.toast('تعذّر قراءة ملف العمليات.', 'error');
      }
    });

    HB.bindUploadBox('box-acc-factory-file', 'acc-factory-file', 'lbl-acc-factory-file', async (file) => {
      if (!file) return;
      try {
        const wb = await HB.readSpreadsheetFile(file);
        const set = new Set();
        const includeAll = document.getElementById('acc-include-daily-light').checked;
        const sheetNames = includeAll ? wb.SheetNames : [wb.SheetNames[0]];
        for (const sn of sheetNames) {
          const mat = HB.sheetToMatrix(wb.Sheets[sn]);
          for (let i = 1; i < mat.length; i++) {
            const ord = HB.cleanOrderNum(mat[i][1]);
            const k = String(mat[i][10] != null ? mat[i][10] : '').trim().toUpperCase();
            if (ord && (k === 'TRUE' || k === '1')) set.add(ord);
          }
        }
        this.state.factoryLightSet = set;
        HB.toast(`تم تحميل ${set.size} طلب إضاءة من ملف المصنع.`, 'success');
      } catch (err) {
        HB.toast('تعذّر قراءة ملف المصنع.', 'error');
      }
    });

    HB.bindSelectWithCustom('acc-sheet-name', 'acc-sheet-custom');

    document.getElementById('btn-acc-load-tabs').addEventListener('click', () => this.loadInstallTabs(true));
    document.getElementById('btn-acc-fetch-sheet').addEventListener('click', () => this.fetchInstallSheet());
    document.getElementById('btn-acc-calc-fees').addEventListener('click', () => this.calculateFees());
    document.getElementById('btn-acc-download-fees').addEventListener('click', () => this.downloadFeesExcel());
    document.getElementById('btn-acc-push-fees').addEventListener('click', () => this.pushFeesLive());
    document.getElementById('btn-acc-build-summary').addEventListener('click', () => this.buildSummary());
    document.getElementById('btn-acc-download-summary').addEventListener('click', () => this.downloadSummaryExcel());
    document.getElementById('btn-cm-preview').addEventListener('click', () => this.previewCloseMonth());
    document.getElementById('btn-cm-download-local').addEventListener('click', () => this.downloadCloseMonthExcel());
    document.getElementById('btn-cm-execute-live').addEventListener('click', () => this.executeCloseMonthLive());

    // قائمة الشهور لإقفال الشهر (شهر1..شهر12) + مزامنة عمود شهر الحساب
    const monthNum = new Date().getMonth() + 1;
    const cmSel = document.getElementById('cm-sheet-name');
    const cmAcc = document.getElementById('cm-account-month');
    const monthAr = { 1: 'يناير', 2: 'فبراير', 3: 'مارس', 4: 'أبريل', 5: 'مايو', 6: 'يونيو', 7: 'يوليو', 8: 'أغسطس', 9: 'سبتمبر', 10: 'أكتوبر', 11: 'نوفمبر', 12: 'ديسمبر' };
    cmSel.innerHTML = Array.from({ length: 12 }, (_, i) => `<option value="شهر${i + 1}">شهر${i + 1} (${monthAr[i + 1]})</option>`).join('') +
      '<option value="__custom__">+ اسم آخر...</option>';
    cmSel.value = `شهر${monthNum}`;
    cmAcc.value = String(monthNum);
    HB.bindSelectWithCustom('cm-sheet-name', 'cm-sheet-custom', (val) => {
      const m = String(val || '').match(/شهر\s*(\d+)/);
      if (m) cmAcc.value = m[1];
    });

    if (HB.Bridge.isConfigured()) this.loadInstallTabs(false);
  },

  showLoadedInfo(text) {
    document.getElementById('acc-loaded-info').innerHTML =
      `<div class="alert alert-success" style="margin-bottom:0;"><strong>البيانات المحمّلة:</strong> ${HB.escapeHtml(text)}</div>`;
  },

  async loadInstallTabs(showFeedback = true) {
    if (!HB.Bridge.isConfigured()) {
      if (showFeedback) HB.toast('القائمة جاهزة بالتابات المعروفة. لجلب أي تاب جديد أوتوماتيك اربطي جسر Google Sheets من الإعدادات (أو اختاري "+ تاب جديد / اسم آخر...").', 'info', 5200);
      return;
    }
    try {
      const sheets = await HB.Bridge.listSheets('install');
      const exclude = new Set(['باسورد', 'password', 'تباديل', 'نواقص']);
      const count = HB.populateTabSelect('acc-sheet-name', sheets, exclude);
      HB.populateTabSelect('qual-sheet-name', sheets, exclude);
      if (showFeedback) HB.toast(`تم تحديث القائمة: ${count} تاب من شيت install هوية بيتك ✅`, 'success');
    } catch (err) {
      if (showFeedback) HB.toast(err.message, 'error');
    }
  },

  async fetchInstallSheet() {
    const sheetName = HB.getSelectValue('acc-sheet-name', 'acc-sheet-custom') || 'install';
    HB.setLoading('acc-loading', 'acc-loading-text', true, `جاري جلب تاب "${sheetName}" من شيت الحسابات...`);
    try {
      const data = await HB.Bridge.readSheet('install', sheetName);
      const obj = HB.matrixToObjects([data.headers, ...data.rows]);
      this.state.headers = obj.headers;
      this.state.rawRows = obj.rows;
      this.state.sourceSheetName = sheetName;
      this.showLoadedInfo(`تاب حي "${sheetName}" (${obj.rows.length} صف)`);
      HB.toast(`تم جلب ${obj.rows.length} صف من تاب "${sheetName}" ✅`, 'success');
    } catch (err) {
      HB.toast(err.message || 'فشل جلب التاب.', 'error', 5000);
    } finally {
      HB.setLoading('acc-loading', 'acc-loading-text', false);
    }
  },

  findCol(headers, candidates) {
    const lowered = headers.map(h => String(h).trim().toLowerCase());
    for (const cand of candidates) {
      const idx = lowered.indexOf(cand.toLowerCase());
      if (idx !== -1) return headers[idx];
    }
    return null;
  },

  isTruthy(val) {
    if (val === true) return true;
    const s = String(val == null ? '' : val).trim().toUpperCase();
    return s === 'TRUE' || s === '1' || s === '1.0';
  },

  async ensureLightSet() {
    if (this.state.factoryLightSet) return this.state.factoryLightSet;
    const includeDaily = document.getElementById('acc-include-daily-light').checked;
    try {
      const set = await HB.Bridge.readLightOrders(includeDaily);
      this.state.factoryLightSet = set;
      return set;
    } catch (err) {
      HB.toast('تعذّر قراءة حقل الإضاءة من شيت المصنع الحي — سيتم استخدام عمود P الحالي إن وُجد.', 'warning', 4500);
      return new Set();
    }
  },

  async calculateFees() {
    if (!this.state.rawRows.length) {
      HB.toast('حمّل بيانات من شيت install هوية بيتك أو ارفع ملف Excel/CSV أولاً.', 'warning');
      return;
    }

    HB.setLoading('acc-loading', 'acc-loading-text', true, 'جاري قراءة الإضاءة وحساب أجور المناديب...');
    try {
      const lightSet = await this.ensureLightSet();
      const hdrs = this.state.headers;
      const colOrder = this.findCol(hdrs, ['order_number']);
      const colDone = this.findCol(hdrs, ['done']);
      const colDate = this.findCol(hdrs, ['data_of_install']);
      const colPerson = this.findCol(hdrs, ['person']);
      const colNOrder = this.findCol(hdrs, ['n_order']);
      const colCount = this.findCol(hdrs, ['amount', 'count']);
      const colCost = this.findCol(hdrs, ['cost']);
      const colP = hdrs[15] || this.findCol(hdrs, ['is_lighting', 'اضاءة', 'Column 1']);

      if (!colOrder || !colDone) throw new Error('الأعمدة الأساسية (order_number, done) غير موجودة.');

      const limitDateStr = document.getElementById('acc-limit-date').value || '2026-07-20';
      const limitDate = new Date(`${limitDateStr}T00:00:00`);
      const doSync = document.getElementById('acc-sync-done').checked;

      // Stage 1: sync completed orders by order_number
      const completedOrders = {};
      if (doSync) {
        for (const r of this.state.rawRows) {
          const ord = HB.cleanOrderNum(r[colOrder]);
          if (ord && this.isTruthy(r[colDone])) {
            if (!completedOrders[ord]) {
              completedOrders[ord] = {
                date: colDate ? r[colDate] : '',
                person: colPerson ? r[colPerson] : ''
              };
            }
          }
        }
      }

      // Stage 2: calculate cost + light flag + highlight
      const seenOrders = new Set();
      const firstNOrder = {};
      const results = [];

      let totalSar = 0;
      let doneCount = 0;
      let lightCount = 0;
      let repeatDiffBatch = 0;

      for (const r of this.state.rawRows) {
        const clone = { ...r };
        const ord = HB.cleanOrderNum(clone[colOrder]);
        if (!ord) continue;
        const nOrder = colNOrder ? String(clone[colNOrder] || '').trim() : '';

        if (doSync && completedOrders[ord]) {
          clone[colDone] = true;
          if (colDate && completedOrders[ord].date) clone[colDate] = completedOrders[ord].date;
          if (colPerson && completedOrders[ord].person) clone[colPerson] = completedOrders[ord].person;
        }

        const isRowDone = this.isTruthy(clone[colDone]);
        let cost = '';
        let isLight = false;
        let highlight = '';

        if (isRowDone) {
          doneCount++;
          if (firstNOrder[ord] === undefined) {
            firstNOrder[ord] = nOrder;
          } else if (firstNOrder[ord] !== nOrder) {
            highlight = '#b7e1cd';
            repeatDiffBatch++;
          }

          const dObj = colDate ? HB.parseFlexibleDate(clone[colDate]) : null;
          const isAfterLimit = Boolean(dObj && dObj > limitDate);
          const colPTrue = colP ? this.isTruthy(clone[colP]) : false;
          isLight = (lightSet.has(ord) || colPTrue) && isAfterLimit;
          if (isLight) lightCount++;

          let qty = 1;
          if (colCount && clone[colCount] !== '' && !Number.isNaN(Number(clone[colCount]))) {
            qty = Math.max(1, parseInt(clone[colCount], 10));
          }

          const key = `${ord}_${nOrder}`;
          if (!seenOrders.has(key)) {
            cost = isLight ? (25 + (qty - 1) * 20) : (20 + (qty - 1) * 10);
            seenOrders.add(key);
          } else {
            cost = isLight ? (qty * 20) : (qty * 10);
          }
          totalSar += cost;
        }

        if (colCost) clone[colCost] = cost;
        clone.__calcCost = cost;
        clone.__calcLight = isLight;
        clone.__calcDone = isRowDone;
        clone.__calcDate = colDate ? HB.formatDateISO(HB.parseFlexibleDate(clone[colDate])) || clone[colDate] : '';
        clone.__calcPerson = colPerson ? String(clone[colPerson] || '').trim() : '';
        clone.__highlight = highlight;
        clone.__orderNumClean = ord;
        clone.__nOrderClean = nOrder;
        results.push(clone);
      }

      this.state.calculatedRows = results;

      HB.renderKpis('fees-kpis', [
        { label: 'إجمالي الصفوف', value: results.length },
        { label: 'الطلبات المنجزة', value: doneCount, variant: 'success' },
        { label: 'إجمالي الأجور (ر.س)', value: totalSar.toLocaleString('en-US'), variant: 'gold' },
        { label: 'بتسعير الإضاءة (25/20)', value: lightCount, variant: 'success' },
        { label: 'تكرار بـ n_order مختلف', value: repeatDiffBatch }
      ]);

      const cols = [
        { label: 'رقم الطلب', key: '__orderNumClean' },
        { label: 'الدفعة', key: '__nOrderClean' },
        { label: 'المندوب الفعلي', key: '__calcPerson' },
        { label: 'تاريخ التركيب', key: '__calcDate' },
        { label: 'منجز', render: r => r.__calcDone ? '<span class="badge badge-light">TRUE</span>' : 'FALSE' },
        { label: 'إضاءة (P)', render: r => r.__calcLight ? '<span class="badge badge-light">TRUE</span>' : '' },
        {
          label: 'الأجر (ر.س)',
          key: '__calcCost',
          cellStyle: r => r.__highlight ? `background:${r.__highlight};font-weight:700;` : 'font-weight:700;'
        }
      ];
      HB.renderTable(document.getElementById('fees-preview-table'), cols, results, {
        totalRowHtml: `<tr class="total-row"><td colspan="6">الإجمالي الكلي للأجور</td><td>${totalSar.toLocaleString('en-US')} ر.س</td></tr>`
      });

      document.getElementById('btn-acc-download-fees').disabled = false;
      document.getElementById('btn-acc-push-fees').disabled = !HB.Bridge.isConfigured();
      HB.toast(`تم حساب أجور ${doneCount} طلب بإجمالي ${totalSar.toLocaleString('en-US')} ر.س ✅`, 'success');
    } catch (err) {
      console.error(err);
      HB.toast(err.message || 'خطأ في حساب الأجور.', 'error', 5000);
    } finally {
      HB.setLoading('acc-loading', 'acc-loading-text', false);
    }
  },

  async downloadFeesExcel() {
    if (!this.state.calculatedRows.length) return;
    const baseHeaders = [...this.state.headers];
    while (baseHeaders.length < 16) baseHeaders.push(`Column ${baseHeaders.length}`);
    const colCostIdx = baseHeaders.findIndex(h => String(h).trim().toLowerCase() === 'cost');
    const colDoneIdx = baseHeaders.findIndex(h => String(h).trim().toLowerCase() === 'done');
    const colPersonIdx = baseHeaders.findIndex(h => String(h).trim().toLowerCase() === 'person');
    const colDateIdx = baseHeaders.findIndex(h => String(h).trim().toLowerCase() === 'data_of_install');
    const colOrderIdx = baseHeaders.findIndex(h => String(h).trim().toLowerCase() === 'order_number');

    const rows = this.state.calculatedRows.map(r => {
      const arr = baseHeaders.map(h => (r[h] !== undefined ? r[h] : ''));
      if (colCostIdx !== -1) arr[colCostIdx] = r.__calcCost;
      if (colDoneIdx !== -1) arr[colDoneIdx] = r.__calcDone;
      if (colPersonIdx !== -1) arr[colPersonIdx] = r.__calcPerson;
      if (colDateIdx !== -1) arr[colDateIdx] = r.__calcDate;
      if (colOrderIdx !== -1) arr[colOrderIdx] = r.__orderNumClean;
      arr[15] = r.__calcLight ? true : '';
      return arr;
    });

    const bgs = this.state.calculatedRows.map(r => r.__highlight || null);
    const blob = await HB.buildGenericStyledWorkbook([{
      name: this.state.sourceSheetName || 'install',
      headers: baseHeaders,
      rows,
      textCols: colOrderIdx !== -1 ? [colOrderIdx + 1] : [],
      cellBgFn: (rowIdx, colNum) => (colCostIdx !== -1 && colNum === colCostIdx + 1 ? bgs[rowIdx] : null)
    }]);
    HB.downloadBlob(blob, `${this.state.sourceSheetName}_calculated_${HB.todayISO()}.xlsx`);
    HB.toast('تم تحميل الشيت المحسوب ✅', 'success');
  },

  async pushFeesLive() {
    if (!this.state.calculatedRows.length || !HB.Bridge.isConfigured()) return;
    HB.setLoading('acc-loading', 'acc-loading-text', true, 'جاري تحديث الحسابات مباشرة في Google Sheets...');
    try {
      const updates = this.state.calculatedRows.map(r => ({
        rowIndex: r.__rowIndex,
        done: r.__calcDone,
        person: r.__calcPerson,
        data_of_install: r.__calcDate,
        cost: r.__calcCost,
        isLight: r.__calcLight,
        highlight: r.__highlight || '#ffffff'
      }));
      const res = await HB.Bridge.post('updateRepFeesInSheet', {
        sheetName: this.state.sourceSheetName,
        updates
      });
      HB.toast(`تم تحديث ${res.updatedCount} صف في تاب "${res.sheetName}" مباشرة ✅`, 'success', 5000);
    } catch (err) {
      HB.toast(err.message, 'error', 5000);
    } finally {
      HB.setLoading('acc-loading', 'acc-loading-text', false);
    }
  },

  // ==================== ملخص الأعداد والمرتبات ====================
  buildSummary() {
    // استخدام الصفوف المحسوبة لو موجودة، وإلا الصفوف الخام
    const src = this.state.calculatedRows.length ? this.state.calculatedRows : this.state.rawRows;
    if (!src.length) {
      HB.toast('حمّل البيانات أولاً من أعلى الصفحة.', 'warning');
      return;
    }

    const hdrs = this.state.headers;
    const colPerson = this.findCol(hdrs, ['person']);
    const colCost = this.findCol(hdrs, ['cost']);
    const colLight = this.findCol(hdrs, ['is_lighting', 'اضاءة', 'P', 'Column 1']) || hdrs[15];

    const byPerson = {};
    for (const r of src) {
      const person = String(r.__calcPerson !== undefined ? r.__calcPerson : (colPerson ? r[colPerson] : '')).trim();
      if (!person) continue;
      const cost = Number(r.__calcCost !== undefined ? r.__calcCost : (colCost ? r[colCost] : 0)) || 0;
      const isLight = r.__calcLight !== undefined ? Boolean(r.__calcLight) : (colLight ? this.isTruthy(r[colLight]) : false);
      if (cost <= 0) continue;

      let singleNorm = 0, repNorm = 0, singleLight = 0, repLight = 0;
      if (cost >= 25 && (cost - 25) % 20 === 0) {
        singleLight = 1;
        repLight = (cost - 25) / 20;
      } else if (cost === 10) {
        repNorm = 1;
      } else if (cost % 10 === 0 && cost % 20 !== 0) {
        singleNorm = 1;
        repNorm = (cost - 20) / 10;
      } else if (cost % 20 === 0) {
        if (isLight) {
          singleLight = 0;
          repLight = cost / 20;
        } else {
          singleNorm = 1;
          repNorm = (cost - 20) / 10;
        }
      }

      if (!byPerson[person]) byPerson[person] = { person, sn: 0, rn: 0, sl: 0, rl: 0 };
      byPerson[person].sn += singleNorm;
      byPerson[person].rn += repNorm;
      byPerson[person].sl += singleLight;
      byPerson[person].rl += repLight;
    }

    const summaryRows = Object.values(byPerson).map(x => {
      const snTot = x.sn * 20;
      const rnTot = x.rn * 10;
      const slTot = x.sl * 25;
      const rlTot = x.rl * 20;
      return {
        person: x.person,
        sn: x.sn, snTot,
        rn: x.rn, rnTot,
        sl: x.sl, slTot,
        rl: x.rl, rlTot,
        grand: snTot + rnTot + slTot + rlTot
      };
    }).sort((a, b) => b.grand - a.grand);

    const totals = summaryRows.reduce((acc, r) => {
      acc.sn += r.sn; acc.snTot += r.snTot;
      acc.rn += r.rn; acc.rnTot += r.rnTot;
      acc.sl += r.sl; acc.slTot += r.slTot;
      acc.rl += r.rl; acc.rlTot += r.rlTot;
      acc.grand += r.grand;
      return acc;
    }, { person: 'الإجمالي الكلي', sn: 0, snTot: 0, rn: 0, rnTot: 0, sl: 0, slTot: 0, rl: 0, rlTot: 0, grand: 0 });

    this.state.summaryData = { rows: summaryRows, totals };

    HB.renderKpis('summary-kpis', [
      { label: 'عدد المناديب', value: summaryRows.length },
      { label: 'عادي (فردي + مكرر)', value: totals.sn + totals.rn },
      { label: 'إضاءة (فردي + مكرر)', value: totals.sl + totals.rl, variant: 'success' },
      { label: 'الإجمالي الكلي (ر.س)', value: totals.grand.toLocaleString('en-US'), variant: 'gold' }
    ]);

    HB.renderTable(document.getElementById('summary-preview-table'), [
      { label: 'اسم المندوب', key: 'person' },
      { label: 'عادي فردي (عدد)', key: 'sn' },
      { label: 'عادي فردي (ر.س)', key: 'snTot' },
      { label: 'عادي مكرر (عدد)', key: 'rn' },
      { label: 'عادي مكرر (ر.س)', key: 'rnTot' },
      { label: 'إضاءة فردي (عدد)', key: 'sl' },
      { label: 'إضاءة فردي (ر.س)', key: 'slTot' },
      { label: 'إضاءة مكرر (عدد)', key: 'rl' },
      { label: 'إضاءة مكرر (ر.س)', key: 'rlTot' },
      { label: 'الإجمالي (ر.س)', key: 'grand', cellStyle: () => 'font-weight:800;color:var(--navy);' }
    ], summaryRows, {
      totalRowHtml: `<tr style="background:#BFDBFE;color:#1E3A8A;font-weight:800;">
        <td>الإجمالي الكلي</td><td>${totals.sn}</td><td>${totals.snTot}</td>
        <td>${totals.rn}</td><td>${totals.rnTot}</td><td>${totals.sl}</td><td>${totals.slTot}</td>
        <td>${totals.rl}</td><td>${totals.rlTot}</td><td>${totals.grand.toLocaleString('en-US')}</td>
      </tr>`
    });

    document.getElementById('btn-acc-download-summary').disabled = !summaryRows.length;
    if (!summaryRows.length) HB.toast('لا توجد صفوف بقيمة cost > 0 — شغّلي "حساب أجور المناديب" أولاً.', 'warning');
    else HB.toast('تم تجهيز ملخص الأعداد والمرتبات ✅', 'success');
  },

  async downloadSummaryExcel() {
    if (!this.state.summaryData) return;
    const { rows, totals } = this.state.summaryData;
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('حسابات المناديب', { views: [{ rightToLeft: true }] });

    const headers = [
      'اسم المندوب',
      'Normal_Single_Count', 'Normal Single Total',
      'Normal_Repeated_Count', 'Normal Repeated Total',
      'Lighting_Single_Count', 'Lighting Single Total',
      'Lighting_Repeated_Count', 'Lighting Repeated Total',
      'Grand Total'
    ];
    const startPricingCol = headers.length + 2; // عمود فاصل واحد

    // Headers
    headers.forEach((h, i) => {
      const cell = ws.getCell(1, i + 1);
      cell.value = h;
      cell.font = { name: 'Cairo', bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
      cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
      cell.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
    });

    // Side pricing guide
    ['نوع اللوحة', 'السعر المعتمد (ر.س)'].forEach((h, i) => {
      const cell = ws.getCell(1, startPricingCol + i);
      cell.value = h;
      cell.font = { name: 'Cairo', bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF047857' } };
      cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
      cell.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
    });
    const pricingRows = [
      ['عادي (فردي)', 20],
      ['عادي (مكرر)', 10],
      ['إضاءة (فردي)', 25],
      ['إضاءة (مكرر)', 20]
    ];
    pricingRows.forEach((pr, idx) => {
      pr.forEach((v, c) => {
        const cell = ws.getCell(idx + 2, startPricingCol + c);
        cell.value = v;
        cell.font = { name: 'Cairo' };
        cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
        cell.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
      });
    });

    // Main data rows
    rows.forEach((r, idx) => {
      const vals = [r.person, r.sn, r.snTot, r.rn, r.rnTot, r.sl, r.slTot, r.rl, r.rlTot, r.grand];
      vals.forEach((v, c) => {
        const cell = ws.getCell(idx + 2, c + 1);
        cell.value = v;
        cell.font = { name: 'Cairo' };
        cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
        cell.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
      });
    });

    // Total row
    const tVals = [totals.person, totals.sn, totals.snTot, totals.rn, totals.rnTot, totals.sl, totals.slTot, totals.rl, totals.rlTot, totals.grand];
    tVals.forEach((v, c) => {
      const cell = ws.getCell(rows.length + 2, c + 1);
      cell.value = v;
      cell.font = { name: 'Cairo', bold: true, color: { argb: 'FF1E3A8A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFBFDBFE' } };
      cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
      cell.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
    });

    ws.getColumn(1).width = 22;
    for (let c = 2; c <= headers.length; c++) ws.getColumn(c).width = 14;
    ws.getColumn(startPricingCol).width = 18;
    ws.getColumn(startPricingCol + 1).width = 18;

    const buf = await wb.xlsx.writeBuffer();
    HB.downloadBlob(
      new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
      'Delegate_Accounts_Summary_Styled.xlsx'
    );
    HB.toast('تم تحميل Delegate_Accounts_Summary_Styled.xlsx ✅', 'success');
  },

  // ==================== إقفال الشهر ====================
  async previewCloseMonth() {
    if (!this.state.rawRows.length) {
      HB.toast('حمّل بيانات تاب install أولاً من أعلى الصفحة.', 'warning');
      return;
    }
    const applyFees = document.getElementById('cm-apply-fees').checked;
    if (applyFees && !this.state.calculatedRows.length) {
      await this.calculateFees();
    }
    const src = (applyFees && this.state.calculatedRows.length) ? this.state.calculatedRows : this.state.rawRows;
    const colDone = this.findCol(this.state.headers, ['done']);
    const toMove = src.filter(r => r.__calcDone !== undefined ? r.__calcDone : this.isTruthy(r[colDone]));
    const toKeep = src.filter(r => !(r.__calcDone !== undefined ? r.__calcDone : this.isTruthy(r[colDone])));
    const sumCost = toMove.reduce((s, r) => s + (Number(r.__calcCost || r['cost']) || 0), 0);

    HB.renderKpis('cm-preview-kpis', [
      { label: 'سيتم نقله لتاب الشهر', value: toMove.length, variant: 'success' },
      { label: 'سيبقى في install', value: toKeep.length, variant: 'gold' },
      { label: 'إجمالي أجور الشهر (ر.س)', value: sumCost.toLocaleString('en-US') }
    ]);

    document.getElementById('btn-cm-download-local').disabled = !toMove.length;
    document.getElementById('btn-cm-execute-live').disabled = !(toMove.length && HB.Bridge.isConfigured());
  },

  async downloadCloseMonthExcel() {
    const monthName = HB.getSelectValue('cm-sheet-name', 'cm-sheet-custom') || 'شهرجديد';
    const accountMonth = document.getElementById('cm-account-month').value.trim();
    const applyFees = document.getElementById('cm-apply-fees').checked;
    const src = (applyFees && this.state.calculatedRows.length) ? this.state.calculatedRows : this.state.rawRows;
    const hdrs = [...this.state.headers];
    while (hdrs.length < 16) hdrs.push(`Column ${hdrs.length}`);

    const colDone = this.findCol(hdrs, ['done']);
    const colCostIdx = hdrs.findIndex(h => String(h).trim().toLowerCase() === 'cost');
    const colMonthIdx = hdrs.findIndex(h => String(h).trim() === 'شهر الحساب');
    const colOrdIdx = hdrs.findIndex(h => String(h).trim().toLowerCase() === 'order_number');

    const mapRow = (r, isMoved) => {
      const arr = hdrs.map(h => r[h] !== undefined ? r[h] : '');
      if (colCostIdx !== -1 && r.__calcCost !== undefined) arr[colCostIdx] = r.__calcCost;
      if (colMonthIdx !== -1 && isMoved && accountMonth) arr[colMonthIdx] = accountMonth;
      if (r.__calcLight !== undefined) arr[15] = r.__calcLight ? true : '';
      return arr;
    };

    const moved = src.filter(r => r.__calcDone !== undefined ? r.__calcDone : this.isTruthy(r[colDone])).map(r => mapRow(r, true));
    const kept = src.filter(r => !(r.__calcDone !== undefined ? r.__calcDone : this.isTruthy(r[colDone]))).map(r => mapRow(r, false));

    const blob = await HB.buildGenericStyledWorkbook([
      { name: monthName, headers: hdrs, rows: moved, textCols: colOrdIdx !== -1 ? [colOrdIdx + 1] : [], headerColor: '#0F6E56' },
      { name: 'install (المتبقي)', headers: hdrs, rows: kept, textCols: colOrdIdx !== -1 ? [colOrdIdx + 1] : [], headerColor: '#1C2B45' }
    ]);
    HB.downloadBlob(blob, `اقفال_${monthName}_مع_المتبقي.xlsx`);
    HB.toast(`تم تحميل ملف ${monthName} + المتبقي من install ✅`, 'success');
  },

  async executeCloseMonthLive() {
    if (!HB.Bridge.isConfigured()) {
      HB.toast('اربط رابط الجسر أولاً من الإعدادات.', 'warning');
      return;
    }
    const monthName = HB.getSelectValue('cm-sheet-name', 'cm-sheet-custom');
    if (!monthName) {
      HB.toast('اكتبي اسم تاب الشهر الجديد (مثال: شهر12).', 'warning');
      return;
    }
    const ok = confirm(`تأكيد إقفال الشهر:\nسيتم إنشاء تاب "${monthName}" في شيت install هوية بيتك، ونقل كل الطلبات المنجزة (done = TRUE) إليه، وإزالتها من تاب "${this.state.sourceSheetName}". هل أنت متأكدة؟`);
    if (!ok) return;

    HB.setLoading('acc-loading', 'acc-loading-text', true, `جاري تنفيذ إقفال "${monthName}" في Google Sheets...`);
    try {
      const calcResults = {};
      if (document.getElementById('cm-apply-fees').checked && this.state.calculatedRows.length) {
        for (const r of this.state.calculatedRows) {
          calcResults[r.__rowIndex] = {
            cost: r.__calcCost,
            isLight: r.__calcLight,
            highlight: r.__highlight || '#ffffff'
          };
        }
      }
      const res = await HB.Bridge.post('closeMonth', {
        sourceSheet: this.state.sourceSheetName || 'install',
        monthSheetName: monthName,
        accountMonthValue: document.getElementById('cm-account-month').value.trim(),
        calcResults: Object.keys(calcResults).length ? calcResults : null
      });
      HB.toast(`تم إقفال الشهر! نُقل ${res.movedRows} صف إلى "${res.monthSheetName}" وبقي ${res.remainingInSource} صف في الأساسي ✅`, 'success', 6000);
    } catch (err) {
      HB.toast(err.message || 'فشل إقفال الشهر.', 'error', 5000);
    } finally {
      HB.setLoading('acc-loading', 'acc-loading-text', false);
    }
  }
};
