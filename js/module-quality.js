/* ==========================================================================
   الخطوة 4: تقرير الجودة (تقرير تركيب طلبات ما بعد الاعتماد)
   ========================================================================== */

window.HB = window.HB || {};

HB.QualityModule = {
  state: {
    rows: [],
    finalRows: [],
    totalSigns: 0,
    monthName: ''
  },

  init() {
    HB.bindUploadBox('box-qual-file', 'qual-excel-file', 'lbl-qual-file', async (file) => {
      if (!file) return;
      try {
        const wb = await HB.readSpreadsheetFile(file);
        const ws = wb.Sheets[wb.SheetNames[0]];
        const mat = HB.sheetToMatrix(ws);
        this.state.rows = mat.slice(1);
        HB.toast(`تم تحميل ${this.state.rows.length} صف لتقرير الجودة.`, 'success');
      } catch (err) {
        HB.toast('تعذّر قراءة الملف.', 'error');
      }
    });

    document.getElementById('btn-qual-run').addEventListener('click', () => this.runReport());
    document.getElementById('btn-qual-excel').addEventListener('click', () => this.downloadExcel());
    document.getElementById('btn-qual-pdf').addEventListener('click', () => this.printPdf());
  },

  cleanAddress(address) {
    if (!address) return '';
    let s = String(address);
    if (s.includes('+')) s = s.split('+')[0];
    if (s.includes(',')) {
      const parts = s.split(',');
      if (parts.length > 2) s = parts.slice(0, 2).join(',');
    }
    return s.trim();
  },

  runReport() {
    const monthName = document.getElementById('qual-month').value.trim();
    const startStr = document.getElementById('qual-start').value;
    const endStr = document.getElementById('qual-end').value;
    const designFilter = document.getElementById('qual-design').value.trim() || '1';

    if (!monthName || !startStr || !endStr) {
      HB.toast('أدخلي اسم الشهر وتاريخ البداية والنهاية.', 'warning');
      return;
    }

    let matrixRows = this.state.rows;
    if (!matrixRows.length && HB.AccountsModule.state.rawRows.length) {
      const hdrs = HB.AccountsModule.state.headers;
      matrixRows = HB.AccountsModule.state.rawRows.map(r => hdrs.map(h => r[h]));
    }
    if (!matrixRows.length) {
      HB.toast('ارفعي ملف إكسيل أو حمّلي البيانات من صفحة الحسابات أولاً.', 'warning');
      return;
    }

    const startDate = new Date(`${startStr}T00:00:00`);
    const endDate = new Date(`${endStr}T23:59:59`);

    const filtered = [];
    for (const r of matrixRows) {
      const addr = r[2]; // C
      const designRaw = String(r[3] != null ? r[3] : '').replace(/\.0+$/, '').trim(); // D
      const countVal = Number(r[4]) || 0; // E
      const dateObj = HB.parseFlexibleDate(r[10]); // K
      if (!dateObj) continue;
      if (dateObj >= startDate && dateObj <= endDate && designRaw === designFilter) {
        filtered.push({
          address: this.cleanAddress(addr),
          dateObj,
          dateStr: HB.formatDateISO(dateObj),
          count: countVal
        });
      }
    }

    filtered.sort((a, b) => a.dateObj - b.dateObj);
    const totalSigns = filtered.reduce((s, r) => s + r.count, 0);

    this.state.finalRows = filtered;
    this.state.totalSigns = totalSigns;
    this.state.monthName = monthName;

    HB.renderKpis('qual-kpis', [
      { label: 'عدد السجلات المطابقة', value: filtered.length },
      { label: 'إجمالي اللوحات', value: totalSigns, variant: 'gold' },
      { label: 'الشكل المعتمد', value: designFilter }
    ]);

    HB.renderTable(document.getElementById('qual-preview-table'), [
      { label: 'العنوان الوطني المختصر', key: 'address' },
      { label: 'تاريخ تركيب الطلب', key: 'dateStr' }
    ], filtered);

    document.getElementById('qual-results').classList.remove('hidden');
    document.getElementById('btn-qual-excel').disabled = !filtered.length;
    document.getElementById('btn-qual-pdf').disabled = !filtered.length;

    if (!filtered.length) HB.toast('لم يُعثر على بيانات مطابقة لهذا النطاق والشكل.', 'warning');
    else HB.toast(`تم تجهيز تقرير شهر ${monthName} (${totalSigns} لوحة) ✅`, 'success');
  },

  async downloadExcel() {
    if (!this.state.finalRows.length) return;
    const blob = await HB.buildGenericStyledWorkbook([{
      name: `تقرير ${this.state.monthName}`,
      headers: ['العنوان الوطني المختصر', 'تاريخ تركيب الطلب'],
      rows: this.state.finalRows.map(r => [r.address, r.dateStr]),
      headerColor: '#1F4E79'
    }]);
    HB.downloadBlob(blob, `تقرير الطلبات المركبة لشهر ${this.state.monthName}.xlsx`);
    HB.toast('تم تحميل ملف الإكسيل ✅', 'success');
  },

  async printPdf() {
    if (!this.state.finalRows.length) return;
    const logoUrl = await HB.loadLogoDataUrl();
    const logoTag = logoUrl ? `<img src="${logoUrl}" style="width:82px;height:82px;object-fit:contain;">` : '';
    const trs = this.state.finalRows.map(r => `<tr>
      <td>${HB.escapeHtml(r.address)}</td>
      <td>${HB.escapeHtml(r.dateStr)}</td>
    </tr>`).join('');

    const html = `
      <div style="display:flex;justify-content:space-between;align-items:flex-start;border-bottom:2px solid #1F4E79;padding-bottom:14px;margin-bottom:20px;">
        <div style="font-size:12px;line-height:1.65;color:#222;">
          <strong style="font-size:16px;color:#1F4E79;">${HB.COMPANY.name}</strong><br>
          ${HB.COMPANY.country}<br>
          ${HB.COMPANY.address}<br>
          ${HB.COMPANY.vat}<br>
          ${HB.COMPANY.email} · <span style="direction:ltr;display:inline-block;">${HB.COMPANY.phone}</span>
        </div>
        <div>${logoTag}</div>
      </div>
      <h2 style="text-align:center;color:#1F4E79;margin:0 0 6px;">تقرير تركيب طلبات ما بعد الاعتماد لشهر ${HB.escapeHtml(this.state.monthName)}</h2>
      <p style="text-align:center;color:#e36c0a;font-weight:800;font-size:15px;margin:0 0 18px;">إجمالي عدد اللوحات: ${this.state.totalSigns} لوحة</p>
      <table>
        <thead>
          <tr style="background:#1F4E79;color:#fff;">
            <th style="background:#1F4E79;">العنوان الوطني المختصر</th>
            <th style="background:#1F4E79;width:180px;">تاريخ تركيب الطلب</th>
          </tr>
        </thead>
        <tbody>${trs}</tbody>
      </table>
    `;
    HB.openPrintWindow(`تقرير الطلبات المركبة لشهر ${this.state.monthName}`, html, false);
  }
};
