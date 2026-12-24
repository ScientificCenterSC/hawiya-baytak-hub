/* ==========================================================================
   الخطوة 4: تقرير الجودة (مربوط مباشرة بشيت تركيبات المناديب والأسعار install هوية بيتك)
   ========================================================================== */

window.HB = window.HB || {};

HB.QualityModule = {
  state: {
    sheetName: '',
    finalRows: [],
    totalSigns: 0,
    monthName: '',
    dateSpan: ''
  },

  MONTH_NAMES: {
    1: 'يناير', 2: 'فبراير', 3: 'مارس', 4: 'أبريل',
    5: 'مايو', 6: 'يونيو', 7: 'يوليو', 8: 'أغسطس',
    9: 'سبتمبر', 10: 'أكتوبر', 11: 'نوفمبر', 12: 'ديسمبر'
  },

  init() {
    const sheetSelect = document.getElementById('qual-sheet-name');
    const customInput = document.getElementById('qual-sheet-custom');
    const monthInput = document.getElementById('qual-month');

    const syncMonthFromName = (name) => {
      const m = String(name || '').match(/شهر\s*(\d+)/);
      if (m && this.MONTH_NAMES[Number(m[1])]) {
        monthInput.value = this.MONTH_NAMES[Number(m[1])];
      } else if (name === 'Sheet8') {
        monthInput.value = 'يوليو';
      } else if (name === 'install') {
        const cur = new Date().getMonth() + 1;
        monthInput.value = this.MONTH_NAMES[cur] || '';
      }
    };

    sheetSelect.addEventListener('change', () => {
      const val = sheetSelect.value;
      if (val === '__custom__') {
        customInput.classList.remove('hidden');
        customInput.focus();
      } else {
        customInput.classList.add('hidden');
        syncMonthFromName(val);
      }
    });

    customInput.addEventListener('input', () => {
      syncMonthFromName(customInput.value.trim());
    });

    document.getElementById('btn-qual-load-tabs').addEventListener('click', () => this.loadTabs(true));
    document.getElementById('btn-qual-run').addEventListener('click', () => this.runReport());
    document.getElementById('btn-qual-excel').addEventListener('click', () => this.downloadExcel());
    document.getElementById('btn-qual-pdf').addEventListener('click', () => this.printPdf());

    // لو الجسر متصل، حمّل قائمة التابات تلقائياً في الخلفية
    if (HB.Bridge.isConfigured()) {
      this.loadTabs(false);
    }
  },

  getSelectedSheetName() {
    const sel = document.getElementById('qual-sheet-name');
    if (sel.value === '__custom__') {
      return document.getElementById('qual-sheet-custom').value.trim();
    }
    return sel.value.trim();
  },

  async loadTabs(showFeedback = true) {
    if (!HB.Bridge.isConfigured()) {
      if (showFeedback) {
        HB.toast('القائمة جاهزة بكل التابات المعروفة. لجلب أي تاب جديد أوتوماتيك، اربطي رابط جسر Google Sheets من الإعدادات (أو اختاري "+ تاب جديد / اسم آخر...").', 'info', 5500);
      }
      return;
    }
    try {
      const sheets = await HB.Bridge.listSheets('install');
      const excluded = new Set(['باسورد', 'password', 'تباديل', 'نواقص']);
      const usable = sheets.filter(s => !excluded.has(String(s.name).trim().toLowerCase()));
      const sel = document.getElementById('qual-sheet-name');
      const prev = sel.value;

      const optionsHtml = usable.map(s => {
        const label = `${s.name} (${s.rows} صف)`;
        return `<option value="${HB.escapeHtml(s.name)}">${HB.escapeHtml(label)}</option>`;
      }).join('') + '<option value="__custom__">+ تاب جديد / اسم آخر...</option>';

      sel.innerHTML = optionsHtml;
      if (usable.some(s => s.name === prev)) {
        sel.value = prev;
      } else if (usable.length) {
        sel.value = usable[0].name;
      }
      sel.dispatchEvent(new Event('change'));
      if (showFeedback) HB.toast(`تم تحديث القائمة: ${usable.length} تاب من شيت install هوية بيتك ✅`, 'success');
    } catch (err) {
      if (showFeedback) HB.toast(err.message || 'تعذّر جلب قائمة التابات.', 'error');
    }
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

  findIdx(headers, names, fallbackIdx) {
    const low = headers.map(h => String(h || '').trim().toLowerCase());
    for (const n of names) {
      const idx = low.indexOf(n.toLowerCase());
      if (idx !== -1) return idx;
    }
    return fallbackIdx;
  },

  async runReport() {
    const sheetName = this.getSelectedSheetName();
    const monthNameInput = document.getElementById('qual-month').value.trim();
    const startStr = document.getElementById('qual-start').value;
    const endStr = document.getElementById('qual-end').value;
    const designFilter = document.getElementById('qual-design').value.trim() || '1';

    if (!sheetName) {
      HB.toast('اختاري أو اكتبي اسم التاب من شيت install هوية بيتك أولاً.', 'warning');
      return;
    }

    const monthName = monthNameInput || sheetName;
    HB.setLoading('qual-loading', 'qual-loading-text', true, `جاري سحب تاب "${sheetName}" من شيت install هوية بيتك...`);

    try {
      const data = await HB.Bridge.readSheet('install', sheetName);
      const headers = data.headers || [];
      const rows = data.rows || [];

      if (!rows.length) {
        throw new Error(`التاب "${sheetName}" لا يحتوي على صفوف بيانات.`);
      }

      // الأعمدة القياسية: C(2) العنوان، D(3) الشكل، E(4) العدد، K(10) تاريخ التركيب
      const idxAddr = this.findIdx(headers, ['address'], 2);
      const idxDesign = this.findIdx(headers, ['design'], 3);
      const idxCount = this.findIdx(headers, ['amount', 'count'], 4);
      const idxDate = this.findIdx(headers, ['data_of_install'], 10);

      const startDate = startStr ? new Date(`${startStr}T00:00:00`) : null;
      const endDate = endStr ? new Date(`${endStr}T23:59:59`) : null;

      const filtered = [];
      let totalInSheet = 0;

      for (const r of rows) {
        if (!r || r.every(v => v === '' || v == null)) continue;
        totalInSheet++;

        const addr = r[idxAddr];
        const designRaw = String(r[idxDesign] != null ? r[idxDesign] : '').replace(/\.0+$/, '').trim();
        const countVal = Number(r[idxCount]) || 0;
        const dateObj = HB.parseFlexibleDate(r[idxDate]);

        if (designRaw !== designFilter) continue;
        if (!dateObj) continue;
        if (startDate && dateObj < startDate) continue;
        if (endDate && dateObj > endDate) continue;

        filtered.push({
          address: this.cleanAddress(addr),
          dateObj,
          dateStr: HB.formatDateISO(dateObj),
          count: countVal
        });
      }

      filtered.sort((a, b) => a.dateObj - b.dateObj);
      const totalSigns = filtered.reduce((s, r) => s + r.count, 0);
      const spanText = filtered.length
        ? `${filtered[0].dateStr} ← ${filtered[filtered.length - 1].dateStr}`
        : '—';

      this.state.sheetName = sheetName;
      this.state.finalRows = filtered;
      this.state.totalSigns = totalSigns;
      this.state.monthName = monthName;
      this.state.dateSpan = spanText;

      document.getElementById('qual-meta').innerHTML =
        `<div class="alert alert-success" style="margin-bottom:0;">المصدر الحي: تاب <strong><code>${HB.escapeHtml(sheetName)}</code></strong> من شيت <code>install هوية بيتك</code> (${totalInSheet} صف) · الفترة الفعلية: <strong>${HB.escapeHtml(spanText)}</strong></div>`;

      HB.renderKpis('qual-kpis', [
        { label: 'عدد السجلات المطابقة', value: filtered.length },
        { label: 'إجمالي اللوحات', value: totalSigns, variant: 'gold' },
        { label: 'الشكل المعتمد', value: designFilter },
        { label: 'التاب المصدر', value: sheetName, variant: 'success' }
      ]);

      HB.renderTable(document.getElementById('qual-preview-table'), [
        { label: 'العنوان الوطني المختصر', key: 'address' },
        { label: 'تاريخ تركيب الطلب', key: 'dateStr' }
      ], filtered);

      document.getElementById('qual-results').classList.remove('hidden');
      document.getElementById('btn-qual-excel').disabled = !filtered.length;
      document.getElementById('btn-qual-pdf').disabled = !filtered.length;

      if (!filtered.length) {
        HB.toast(`تم سحب "${sheetName}" لكن لم يُعثر على بيانات مطابقة للشكل ${designFilter} والنطاق المحدد.`, 'warning', 4500);
      } else {
        HB.toast(`تم سحب "${sheetName}" وتجهيز تقرير ${monthName} (${totalSigns} لوحة) ✅`, 'success');
      }
    } catch (err) {
      console.error(err);
      HB.toast(err.message || 'تعذّر سحب التاب من شيت install هوية بيتك.', 'error', 5500);
    } finally {
      HB.setLoading('qual-loading', 'qual-loading-text', false);
    }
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
