/* ==========================================================================
   منشر — الخطوة 4: المراجعة المالية (مراجعة_المالية — تم من شهد = FALSE)
   ========================================================================== */

window.HB = window.HB || {};

HB.MansharFinance = {
  state: {
    sheetName: 'مراجعة_المالية',
    rows: [],
    filter: 'pending'
  },

  init() {
    if (!document.getElementById('btn-ms-fin-fetch')) return;

    HB.bindSelectWithCustom('ms-fin-sheet-name', 'ms-fin-sheet-custom');
    document.getElementById('btn-ms-fin-load-tabs').addEventListener('click', () => this.loadTabs(true));
    document.getElementById('btn-ms-fin-fetch').addEventListener('click', () => this.fetch());
    document.getElementById('btn-ms-fin-export').addEventListener('click', () => this.exportExcel());
    document.getElementById('btn-ms-fin-mark-done').addEventListener('click', () => this.markFilteredDone());
    document.getElementById('ms-fin-search').addEventListener('input', () => this.render());

    document.querySelectorAll('#ms-fin-chips .chip').forEach(ch => {
      ch.addEventListener('click', () => {
        document.querySelectorAll('#ms-fin-chips .chip').forEach(x => x.classList.remove('active'));
        ch.classList.add('active');
        this.state.filter = ch.dataset.filter;
        this.render();
      });
    });
  },

  async loadTabs(showFeedback = true) {
    try {
      const sheets = await HB.Bridge.listSheets('mansharInstallLog');
      const finTabs = sheets.filter(s => ['مراجعة_المالية', 'Sheet7', 'التحصيل'].includes(s.name));
      HB.populateTabSelect('ms-fin-sheet-name', finTabs.length ? finTabs : sheets, new Set(['المستخدمين']));
      if (showFeedback) HB.toast('تم تحديث قائمة التابات لايف ✅', 'success');
    } catch (err) {
      if (showFeedback) HB.toast(err.message || 'تعذّر تحديث التابات.', 'error');
    }
  },

  async fetch() {
    const sheetName = HB.getSelectValue('ms-fin-sheet-name', 'ms-fin-sheet-custom') || 'مراجعة_المالية';
    this.state.sheetName = sheetName;
    HB.setLoading('ms-fin-loading', 'ms-fin-loading-text', true, `جاري جلب تاب "${sheetName}" من منشر شيت التركيب...`);
    try {
      const data = await HB.Bridge.readSheet('mansharInstallLog', sheetName);
      const obj = HB.matrixToObjects([data.headers, ...data.rows]);
      this.state.rows = obj.rows.map(r => {
        const doneRaw = String(r['تم من شهد'] ?? '').trim().toUpperCase();
        const isDone = doneRaw === 'TRUE' || doneRaw === '1';
        const amt = parseFloat(String(r['المبلغ'] || '').replace(/,/g, '')) || 0;
        return {
          ...r,
          __id: String(r['id'] || '').trim(),
          __rep: String(r['المندوب'] || '').trim(),
          __order: HB.cleanOrderNum(r['رقم_الطلب']),
          __amt: amt,
          __pay: String(r['طريقة_الدفع'] || r['الطريقة'] || '').trim(),
          __type: String(r['النوع'] || '').trim(),
          __done: isDone
        };
      });
      this.render();
      document.getElementById('ms-fin-results').classList.remove('hidden');
      document.getElementById('btn-ms-fin-export').disabled = false;
      document.getElementById('btn-ms-fin-mark-done').disabled = sheetName === 'التحصيل';
      HB.toast(`تم جلب ${this.state.rows.length} صف من "${sheetName}" ✅`, 'success');
    } catch (err) {
      HB.toast(err.message || 'فشل جلب التاب.', 'error');
    } finally {
      HB.setLoading('ms-fin-loading', 'ms-fin-loading-text', false);
    }
  },

  getFiltered() {
    const f = this.state.filter;
    const q = (document.getElementById('ms-fin-search').value || '').trim().toLowerCase();
    return this.state.rows.filter(r => {
      if (f === 'pending' && r.__done) return false;
      if (f === 'done' && !r.__done) return false;
      if (f === 'cash' && r.__pay !== 'كاش') return false;
      if (f === 'electronic' && r.__pay !== 'إلكتروني') return false;
      if (f === 'extra' && !r.__type.includes('إضافية')) return false;
      if (q && !`${r.__rep} ${r.__order} ${r.__id}`.toLowerCase().includes(q)) return false;
      return true;
    });
  },

  render() {
    const all = this.state.rows;
    const pendingAll = all.filter(r => !r.__done);
    const pendingSum = pendingAll.reduce((s, r) => s + r.__amt, 0);
    const doneAll = all.filter(r => r.__done);
    const doneSum = doneAll.reduce((s, r) => s + r.__amt, 0);
    const filtered = this.getFiltered();
    const filteredSum = filtered.reduce((s, r) => s + r.__amt, 0);

    HB.renderKpis('ms-fin-kpis', [
      { label: 'معلّق للخصم (FALSE)', value: `${pendingAll.length} (${pendingSum.toLocaleString()} ر.س)`, variant: pendingAll.length ? 'warning' : 'success' },
      { label: 'تم من شهد (TRUE)', value: `${doneAll.length} (${doneSum.toLocaleString()} ر.س)`, variant: 'success' },
      { label: 'المعروض حالياً', value: `${filtered.length} (${filteredSum.toLocaleString()} ر.س)`, variant: 'navy' }
    ]);

    // ملخص الخصومات حسب المندوب (لصفوف FALSE فقط)
    const byRep = {};
    pendingAll.forEach(r => {
      const k = r.__rep || 'غير محدد';
      if (!byRep[k]) byRep[k] = { rep: k, count: 0, total: 0 };
      byRep[k].count += 1;
      byRep[k].total += r.__amt;
    });
    const repRows = Object.values(byRep).sort((a, b) => b.total - a.total);
    HB.renderTable(document.getElementById('ms-fin-rep-table'), [
      { key: 'rep', label: 'المندوب' },
      { key: 'count', label: 'عدد الطلبات المعلّقة (FALSE)' },
      { key: 'total', label: 'إجمالي المبلغ المطلوب خصمه (ر.س)', render: r => `<strong style="color:var(--danger);">${r.total.toLocaleString()} ر.س</strong>` }
    ], repRows);

    // جدول التفاصيل
    HB.renderTable(document.getElementById('ms-fin-detail-table'), [
      { key: '__id', label: 'id' },
      { key: 'التاريخ', label: 'التاريخ' },
      { key: '__order', label: 'رقم الطلب' },
      { key: '__rep', label: 'المندوب' },
      { key: '__amt', label: 'المبلغ', render: r => `${r.__amt.toLocaleString()} ر.س` },
      { key: '__pay', label: 'طريقة الدفع' },
      { key: '__type', label: 'النوع' },
      { key: 'حالة_الفرز', label: 'الفرز' },
      { key: 'حالة_المصنع', label: 'المصنع' },
      { key: '__done', label: 'تم من شهد', render: r => r.__done ? '<span class="badge badge-success">TRUE</span>' : '<span class="badge badge-danger">FALSE</span>' }
    ], filtered);
  },

  async exportExcel() {
    const filtered = this.getFiltered();
    if (!filtered.length) return;
    const blob = await HB.buildGenericStyledWorkbook([{
      name: this.state.sheetName,
      headerColor: '#3D2314',
      headers: ['id', 'التاريخ', 'رقم_الطلب', 'المندوب', 'المبلغ', 'طريقة_الدفع', 'النوع', 'حالة_الفرز', 'حالة_المصنع', 'تم من شهد'],
      textCols: [3],
      rows: filtered.map(r => [r.__id, r['التاريخ'] || '', r.__order, r.__rep, r.__amt, r.__pay, r.__type, r['حالة_الفرز'] || '', r['حالة_المصنع'] || '', r.__done ? 'TRUE' : 'FALSE']),
      totalRow: ['الإجمالي', '', '', '', filtered.reduce((s, r) => s + r.__amt, 0), '', '', '', '', '']
    }]);
    HB.downloadBlob(blob, `منشر_${this.state.sheetName}_${HB.todayISO()}.xlsx`);
    HB.toast('تم تحميل ملف Excel ✅', 'success');
  },

  async markFilteredDone() {
    const pendingFiltered = this.getFiltered().filter(r => !r.__done && r.__id);
    if (!pendingFiltered.length) {
      HB.toast('لا توجد صفوف معلّقة (FALSE) ضمن الفلتر الحالي لتحديثها.', 'info');
      return;
    }
    if (!HB.Bridge.isConfigured()) {
      HB.toast('للتحديث المباشر في الشيت ضعي رابط الجسر في الإعدادات أولاً.', 'warning', 5000);
      HB.navigate('settings');
      return;
    }
    const sum = pendingFiltered.reduce((s, r) => s + r.__amt, 0);
    if (!confirm(`سيتم تعليم ${pendingFiltered.length} صف (بإجمالي ${sum.toLocaleString()} ر.س) في "${this.state.sheetName}" بـ «تم من شهد = TRUE». متابعة؟`)) return;
    HB.setLoading('ms-fin-loading', 'ms-fin-loading-text', true, 'جاري تحديث حالة الصفوف إلى TRUE...');
    try {
      const res = await HB.Bridge.post('markMansharFinanceDone', {
        sheetName: this.state.sheetName,
        ids: pendingFiltered.map(r => r.__id)
      });
      HB.toast(`تم تحديث ${res.updatedCount} صف إلى TRUE ✅`, 'success');
      await this.fetch();
    } catch (err) {
      HB.toast(err.message || 'فشل التحديث.', 'error');
    } finally {
      HB.setLoading('ms-fin-loading', 'ms-fin-loading-text', false);
    }
  }
};
