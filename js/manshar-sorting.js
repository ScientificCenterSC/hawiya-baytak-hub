/* ==========================================================================
   منشر — الخطوة 2: الفرز + ملخص المناشر + Master COD PDF + إضافة لـ dis
   ========================================================================== */

window.HB = window.HB || {};

HB.MansharSorting = {
  state: {
    allInputRows: [],
    inputRows: [],
    finalRows: [],
    missingRows: [],
    unassignedOrders: [],
    mainNOrder: 'بدون_رقم',
    pngItems: [],
    summaryPng: null,
    codPdfBlob: null,
    excelBlob: null,
    excelFilename: ''
  },

  init() {
    if (!document.getElementById('btn-ms-sort-run')) return;

    HB.bindUploadBox('box-ms-sort-file', 'ms-sort-excel-file', 'lbl-ms-sort-file', async (file) => {
      if (!file) return;
      try {
        const wb = await HB.readSpreadsheetFile(file);
        const obj = HB.matrixToObjects(HB.sheetToMatrix(wb.Sheets[wb.SheetNames[0]]));
        this.state.allInputHeaders = obj.headers;
        this.state.allInputRows = obj.rows;
        this.populateBatchFilter(obj.rows);
        HB.toast(`تم تحميل ${obj.rows.length} صف من الملف "${file.name}".`, 'success');
      } catch (err) {
        HB.toast('تعذّر قراءة ملف Excel/CSV.', 'error');
      }
    });

    HB.bindSelectWithCustom('ms-sort-sheet-name', 'ms-sort-sheet-custom');
    document.getElementById('ms-sort-batch-filter').addEventListener('change', () => this.applyBatchFilter());
    document.getElementById('btn-ms-sort-export-batch').addEventListener('click', () => this.exportFilteredBatch());

    document.getElementById('btn-ms-sort-load-tabs').addEventListener('click', () => this.loadAllDataTabs(true));
    document.getElementById('btn-ms-sort-fetch-sheet').addEventListener('click', () => this.fetchAllDataSheet());
    document.getElementById('btn-ms-sort-run').addEventListener('click', () => this.runSorting());
    document.getElementById('btn-ms-sort-clear').addEventListener('click', () => this.clear());
    document.getElementById('btn-ms-sort-download-zip').addEventListener('click', () => this.downloadAll(true));
    document.getElementById('btn-ms-sort-download-separate').addEventListener('click', () => this.downloadAll(false));
    document.getElementById('btn-ms-sort-push-dis').addEventListener('click', () => this.pushToDisSheet());
  },

  clear() {
    this.state.finalRows = [];
    this.state.missingRows = [];
    this.state.pngItems = [];
    this.state.summaryPng = null;
    this.state.codPdfBlob = null;
    this.state.excelBlob = null;
    document.getElementById('ms-sort-whatsapp-text').value = '';
    document.getElementById('ms-sort-results').classList.add('hidden');
    document.getElementById('ms-sort-png-previews').innerHTML = '';
  },

  populateBatchFilter(rows) {
    const sel = document.getElementById('ms-sort-batch-filter');
    const seen = [];
    rows.forEach(r => {
      const b = String(r['n_order'] || '').trim();
      if (b && !seen.includes(b)) seen.push(b);
    });
    const recent = [...seen].reverse();
    sel.innerHTML = `<option value="__all__">كل الصفوف (${rows.length} صف)</option>` +
      recent.map(b => {
        const cnt = rows.filter(r => String(r['n_order'] || '').trim() === b).length;
        return `<option value="${HB.escapeHtml(b)}">دفعة ${HB.escapeHtml(b)} (${cnt} صف)</option>`;
      }).join('');
    document.getElementById('btn-ms-sort-export-batch').disabled = !rows.length;
    this.applyBatchFilter();
  },

  applyBatchFilter() {
    const val = document.getElementById('ms-sort-batch-filter').value;
    if (val === '__all__') {
      this.state.inputRows = [...this.state.allInputRows];
    } else {
      this.state.inputRows = this.state.allInputRows.filter(r => String(r['n_order'] || '').trim() === val);
    }
  },

  async exportFilteredBatch() {
    if (!this.state.inputRows.length) {
      HB.toast('اجلبي بيانات من all data أو ارفعي ملفاً أولاً.', 'warning');
      return;
    }
    const selVal = document.getElementById('ms-sort-batch-filter').value;
    const label = selVal === '__all__' ? 'All' : selVal.replace(/[\\/*?:"<>|]/g, '-');
    const hdrs = this.state.allInputHeaders && this.state.allInputHeaders.length
      ? this.state.allInputHeaders
      : Object.keys(this.state.inputRows[0]).filter(k => !k.startsWith('__'));
    const rows = this.state.inputRows.map(r => hdrs.map(h => r[h] ?? ''));
    const blob = await HB.buildGenericStyledWorkbook([{
      name: `Filtered_${label}`.slice(0, 31),
      headerColor: '#3D2314',
      headers: hdrs,
      textCols: [2, 9],
      rows
    }]);
    HB.downloadBlob(blob, `Filtered_${label}.xlsx`);
    HB.toast(`تم تحميل Filtered_${label}.xlsx (${rows.length} صف) مباشرة بدون ملفات مؤقتة ✅`, 'success');
  },

  async loadAllDataTabs(showFeedback = true) {
    try {
      const sheets = await HB.Bridge.listSheets('mansharAllData');
      const count = HB.populateTabSelect('ms-sort-sheet-name', sheets);
      if (showFeedback) HB.toast(`تم تحديث القائمة لايف: ${count} تاب من all data ✅`, 'success');
    } catch (err) {
      if (showFeedback) HB.toast(err.message || 'تعذّر تحديث التابات.', 'error');
    }
  },

  async fetchAllDataSheet() {
    const sheetName = HB.getSelectValue('ms-sort-sheet-name', 'ms-sort-sheet-custom') || 'Sheet1';
    HB.setLoading('ms-sort-loading', 'ms-sort-loading-text', true, `جاري جلب تاب "${sheetName}" من all data...`);
    try {
      const data = await HB.Bridge.readSheet('mansharAllData', sheetName);
      const obj = HB.matrixToObjects([data.headers, ...data.rows]);
      this.state.allInputHeaders = obj.headers;
      this.state.allInputRows = obj.rows;
      this.populateBatchFilter(obj.rows);
      document.getElementById('lbl-ms-sort-file').textContent = `✓ تم الجلب لايف من all data → "${sheetName}" (${obj.rows.length} صف)`;
      document.getElementById('box-ms-sort-file').classList.add('has-file');
      HB.toast(`تم جلب ${obj.rows.length} صف من all data ✅`, 'success');
    } catch (err) {
      HB.toast(err.message || 'فشل جلب التاب.', 'error', 5000);
    } finally {
      HB.setLoading('ms-sort-loading', 'ms-sort-loading-text', false);
    }
  },

  parseWhatsAppText(rawText) {
    return HB.SortingModule.parseWhatsAppText(rawText);
  },

  getValByAliases(row, aliases) {
    const keys = Object.keys(row);
    for (const a of aliases) {
      const found = keys.find(k => k.trim().toLowerCase() === a.toLowerCase());
      if (found && row[found] !== undefined && row[found] !== '') return row[found];
    }
    return '';
  },

  async runSorting() {
    const rawText = document.getElementById('ms-sort-whatsapp-text').value;
    const assignments = this.parseWhatsAppText(rawText);
    if (!assignments.length) {
      HB.toast('الصقي رسالة الواتساب بصيغة صحيحة (المندوب ... / ايجكس ثم أرقام الطلبات).', 'warning');
      return;
    }
    if (!this.state.inputRows.length) {
      HB.toast('اجلبي البيانات من شيت all data أو ارفعي ملف Excel/CSV أولاً.', 'warning');
      return;
    }

    HB.setLoading('ms-sort-loading', 'ms-sort-loading-text', true, 'جاري المطابقة وتوليد الإكسيل والصور وتقرير COD...');
    try {
      // البحث داخل الدفعة المفلترة، أو كل الشيت إن لم يوجد تطابق؟ نحترم اختيار المستخدمة بدقة
      const src = this.state.inputRows.map((r, idx) => {
        const cleaned = {};
        Object.keys(r).forEach(k => {
          cleaned[k] = typeof r[k] === 'string' ? r[k].replace(/هوية بيتك/g, 'منشر') : r[k];
        });
        cleaned.__idx = idx;
        cleaned.__ordClean = HB.cleanOrderNum(this.getValByAliases(cleaned, ['order_number', 'رقم الطلب']));
        return cleaned;
      });

      const processedIdx = new Set();
      const combined = [];

      for (const { delegate, orders } of assignments) {
        for (const oid of orders) {
          const cleanId = String(oid).trim();
          for (const row of src) {
            if (processedIdx.has(row.__idx)) continue;
            if (row.__ordClean && row.__ordClean.includes(cleanId)) {
              combined.push({ ...row, installer_final: delegate });
              processedIdx.add(row.__idx);
            }
          }
        }
      }

      const remaining = src.filter(r => !processedIdx.has(r.__idx));
      remaining.forEach(r => combined.push({ ...r, installer_final: 'Not mentioned in list' }));

      // تحويل لبنية الفرز المعتمدة لـ منشر
      const finalRows = combined.map(r => {
        const isCod = Object.keys(r).some(k => !k.startsWith('__') && String(r[k] ?? '').trim().includes('نعم'));
        const countRaw = this.getValByAliases(r, ['count', 'amount', 'و ', 'العدد', 'كمية']);
        const count = Math.max(1, parseInt(countRaw, 10) || 1);
        const phoneRaw = this.getValByAliases(r, ['phone', 'column 1', 'جوال', 'هاتف', 'تليفون', 'mobile', 'contact']);
        return {
          cod_status: isCod ? 'دفع عند الاستلام' : '',
          amount_due: isCod ? count * 296 : '',
          order_number: r.__ordClean,
          design: String(this.getValByAliases(r, ['design', 'المنتج']) || '').trim(),
          count,
          type: String(this.getValByAliases(r, ['type', 'اللون']) || '').trim(),
          installer: r.installer_final,
          n_order: String(this.getValByAliases(r, ['n_order']) || '').trim(),
          phone_number: HB.formatPhone(phoneRaw),
          address: String(this.getValByAliases(r, ['address', 'العنوان']) || '').trim()
        };
      });

      const allIdsInFile = new Set(src.map(r => r.__ordClean).filter(Boolean));
      const missingRows = [];
      for (const { delegate, orders } of assignments) {
        for (const oid of orders) {
          const cleanId = String(oid).trim();
          const found = [...allIdsInFile].some(fId => fId.includes(cleanId));
          if (!found) missingRows.push({ Delegate: delegate, 'Missing Order': cleanId });
        }
      }

      const nOrders = [...new Set(finalRows.map(r => r.n_order).filter(Boolean))];
      const mainNOrder = nOrders.length ? nOrders[0].replace(/[\\/*?:"<>|]/g, '-') : 'بدون_رقم';

      this.state.finalRows = finalRows;
      this.state.missingRows = missingRows;
      this.state.unassignedOrders = remaining.map(r => r.__ordClean).filter(Boolean);
      this.state.mainNOrder = mainNOrder;
      this.state.excelFilename = `Delegates_Final_Report_${mainNOrder}.xlsx`;

      // بناء الإكسيل النهائي
      this.state.excelBlob = await HB.buildGenericStyledWorkbook([
        {
          name: 'Delegate Distribution',
          headerColor: '#3D2314',
          rtl: false,
          headers: ['حالة الدفع', 'المبلغ المطلوب', 'order_number', 'design', 'count', 'type', 'installer', 'n_order', 'phone_number'],
          textCols: [3, 9],
          rows: finalRows.map(r => [r.cod_status, r.amount_due, r.order_number, r.design, r.count, r.type, r.installer, r.n_order, r.phone_number]),
          cellBgFn: (idx) => finalRows[idx].cod_status === 'دفع عند الاستلام' ? '#FFEBCC' : null
        },
        {
          name: 'Missing Orders',
          headerColor: '#B42318',
          rtl: false,
          headers: missingRows.length ? ['Delegate', 'Missing Order'] : ['Info'],
          rows: missingRows.length ? missingRows.map(m => [m.Delegate, m['Missing Order']]) : [['All orders were found!']]
        }
      ]);

      // بناء صورة الملخص + صور المناديب + Master COD PDF
      await this.buildVisualOutputs();

      this.renderResults();
      document.getElementById('ms-sort-results').classList.remove('hidden');
      HB.toast(`تم فرز ${finalRows.length} صف وتوليد ${this.state.pngItems.length} فاتورة PNG + الملخص + تقرير COD ✅`, 'success');
    } catch (err) {
      HB.toast(err.message || 'حدث خطأ أثناء الفرز.', 'error', 5000);
    } finally {
      HB.setLoading('ms-sort-loading', 'ms-sort-loading-text', false);
    }
  },

  async buildVisualOutputs() {
    const logo = await HB.loadMansharLogoDataUrl();
    const logoHtml = logo ? `<img src="${logo}" style="max-height:68px;max-width:180px;object-fit:contain;">` : '<h3 style="color:#3D2314;">(منشر)</h3>';
    const delegates = [...new Set(this.state.finalRows.map(r => r.installer).filter(d => d && d !== 'Not mentioned in list'))];

    // 1. Delegates_Summary.png
    const sumRows = delegates.map(del => {
      const dr = this.state.finalRows.filter(r => r.installer === del);
      const getSum = (dp, tp) => dr.filter(r => dp.test(r.design) && tp.test(r.type)).reduce((s, r) => s + r.count, 0);
      const mB = getSum(/design-1|مطور|^1$/i, /black|اسود|أسود/i);
      const mW = getSum(/design-1|مطور|^1$/i, /white|ابيض|أبيض/i);
      const zB = getSum(/design-2|ذكي|^2$/i, /black|اسود|أسود/i);
      const zW = getSum(/design-2|ذكي|^2$/i, /white|ابيض|أبيض/i);
      return `<tr>
        <td style="border:1px solid #444;padding:10px;font-weight:700;">${HB.escapeHtml(del)}</td>
        <td style="border:1px solid #444;padding:10px;">${mB}</td>
        <td style="border:1px solid #444;padding:10px;">${mW}</td>
        <td style="border:1px solid #444;padding:10px;">${zB}</td>
        <td style="border:1px solid #444;padding:10px;">${zW}</td>
        <td style="border:1px solid #444;padding:10px;font-weight:800;color:#3D2314;background:#FAF4EE;">${mB + mW + zB + zW}</td>
      </tr>`;
    }).join('');
    const summaryHtml = `
      <div dir="rtl" style="font-family:'Cairo',sans-serif;padding:24px;background:#fff;">
        <div style="text-align:center;margin-bottom:14px;">${logoHtml}</div>
        <h2 style="text-align:center;color:#3D2314;margin:0 0 18px;font-size:24px;">ملخص أعداد المناشر لكل مندوب — دفعة ${HB.escapeHtml(this.state.mainNOrder)}</h2>
        <table style="width:100%;border-collapse:collapse;font-size:15px;text-align:center;">
          <thead>
            <tr style="background:#3D2314;color:#fff;">
              <th style="border:1px solid #3D2314;padding:11px;">اسم المندوب</th>
              <th style="border:1px solid #3D2314;padding:11px;">مطور أسود</th>
              <th style="border:1px solid #3D2314;padding:11px;">مطور أبيض</th>
              <th style="border:1px solid #3D2314;padding:11px;">ذكي أسود</th>
              <th style="border:1px solid #3D2314;padding:11px;">ذكي أبيض</th>
              <th style="border:1px solid #3D2314;padding:11px;">الإجمالي</th>
            </tr>
          </thead>
          <tbody>${sumRows}</tbody>
        </table>
      </div>`;
    const sumRes = await HB.htmlToPngBlob(summaryHtml, 1122);
    this.state.summaryPng = { name: 'Delegates_Summary.png', blob: sumRes.blob, dataUrl: sumRes.dataUrl };

    // 2. Per-delegate PNGs + Master COD HTML blocks
    const pngItems = [];
    const codBlocks = [];
    const ROWS_PER_PAGE = 15;

    for (const del of delegates) {
      const dfDel = this.state.finalRows.filter(r => r.installer === del);
      const totalBoards = dfDel.reduce((s, r) => s + r.count, 0);
      const delN = (dfDel.find(r => r.n_order)?.n_order || this.state.mainNOrder).replace(/[\\/*?:"<>|]/g, '-');
      const numPages = Math.ceil(dfDel.length / ROWS_PER_PAGE);

      for (let p = 0; p < numPages; p++) {
        const chunk = dfDel.slice(p * ROWS_PER_PAGE, (p + 1) * ROWS_PER_PAGE);
        const dispName = p > 0 ? `${del} ${p + 1}` : del;
        const trs = chunk.map(r => {
          const bg = r.cod_status === 'دفع عند الاستلام' ? '#ffebcc' : '#ffffff';
          return `<tr style="background:${bg};">
            <td>${HB.escapeHtml(r.cod_status)}</td><td>${HB.escapeHtml(r.amount_due)}</td><td>${HB.escapeHtml(r.order_number)}</td>
            <td>${HB.escapeHtml(r.design)}</td><td>${r.count}</td><td>${HB.escapeHtml(r.type)}</td>
            <td>${HB.escapeHtml(r.installer)}</td><td>${HB.escapeHtml(r.n_order)}</td><td>${HB.escapeHtml(r.phone_number)}</td>
          </tr>`;
        }).join('');

        const html = `
          <div dir="ltr" style="font-family:'Cairo',sans-serif;padding:24px;background:#fff;">
            <div style="display:flex;justify-content:space-between;align-items:center;border-bottom:2px solid #3D2314;padding-bottom:14px;margin-bottom:16px;">
              <div>${logoHtml}</div>
              <div style="text-align:center;">
                <h1 style="margin:0;color:#3D2314;font-size:24px;">فاتورة طلب</h1>
                <div style="color:#444;font-weight:700;font-size:14px;">المندوب: ${HB.escapeHtml(dispName)} | طلبية: ${HB.escapeHtml(delN)}</div>
              </div>
              <div style="border:2px solid #3D2314;padding:8px 18px;border-radius:8px;text-align:center;background:#FAF4EE;">
                <div style="font-size:12px;font-weight:700;color:#333;">إجمالي المناشر</div>
                <div style="font-size:22px;font-weight:800;color:#3D2314;">${totalBoards}</div>
              </div>
            </div>
            <table style="width:100%;border-collapse:collapse;font-size:12px;text-align:center;">
              <thead><tr style="background:#f2f2f2;color:#3D2314;">
                <th style="border:1px solid #444;padding:8px;">حالة الدفع</th>
                <th style="border:1px solid #444;padding:8px;">المبلغ المطلوب</th>
                <th style="border:1px solid #444;padding:8px;">order_number</th>
                <th style="border:1px solid #444;padding:8px;">design</th>
                <th style="border:1px solid #444;padding:8px;">count</th>
                <th style="border:1px solid #444;padding:8px;">type</th>
                <th style="border:1px solid #444;padding:8px;">installer</th>
                <th style="border:1px solid #444;padding:8px;">n_order</th>
                <th style="border:1px solid #444;padding:8px;">phone_number</th>
              </tr></thead>
              <tbody>${trs}</tbody>
            </table>
          </div>`.replace(/<td>/g, '<td style="border:1px solid #444;padding:8px;white-space:nowrap;">');
        const res = await HB.htmlToPngBlob(html, 1122);
        pngItems.push({ name: `${dispName}_${delN}.png`, blob: res.blob, dataUrl: res.dataUrl });
      }

      const dfCod = dfDel.filter(r => r.cod_status === 'دفع عند الاستلام');
      if (dfCod.length) {
        const totalCash = dfCod.reduce((s, r) => s + (Number(r.amount_due) || 0), 0);
        const codTrs = dfCod.map(r => `<tr style="background:#e6ffe6;">
          <td style="border:1px solid #444;padding:7px;">${HB.escapeHtml(r.cod_status)}</td>
          <td style="border:1px solid #444;padding:7px;font-weight:700;">${HB.escapeHtml(r.amount_due)}</td>
          <td style="border:1px solid #444;padding:7px;">${HB.escapeHtml(r.order_number)}</td>
          <td style="border:1px solid #444;padding:7px;">${HB.escapeHtml(r.design)}</td>
          <td style="border:1px solid #444;padding:7px;">${r.count}</td>
          <td style="border:1px solid #444;padding:7px;">${HB.escapeHtml(r.type)}</td>
          <td style="border:1px solid #444;padding:7px;">${HB.escapeHtml(r.phone_number)}</td>
        </tr>`).join('');
        codBlocks.push(`
          <div style="margin-bottom:36px;page-break-inside:avoid;">
            <div style="display:flex;justify-content:space-between;align-items:center;border-bottom:2px solid #0F6E56;padding-bottom:10px;margin-bottom:12px;">
              <div>${logoHtml}</div>
              <div style="text-align:center;">
                <h2 style="margin:0;color:#0F6E56;font-size:22px;">تقرير الدفع عند الاستلام</h2>
                <div style="font-weight:700;color:#444;">المندوب: ${HB.escapeHtml(del)}</div>
              </div>
              <div style="border:2px solid #0F6E56;padding:8px 18px;border-radius:8px;text-align:center;background:#EAF6F2;">
                <div style="font-size:12px;font-weight:700;">إجمالي المطلوب</div>
                <div style="font-size:22px;font-weight:800;color:#0F6E56;">${totalCash} ر.س</div>
              </div>
            </div>
            <table style="width:100%;border-collapse:collapse;font-size:12px;text-align:center;">
              <thead><tr style="background:#f2f2f2;color:#111;">
                <th style="border:1px solid #444;padding:7px;">حالة الدفع</th>
                <th style="border:1px solid #444;padding:7px;">المبلغ</th>
                <th style="border:1px solid #444;padding:7px;">order_number</th>
                <th style="border:1px solid #444;padding:7px;">design</th>
                <th style="border:1px solid #444;padding:7px;">count</th>
                <th style="border:1px solid #444;padding:7px;">type</th>
                <th style="border:1px solid #444;padding:7px;">phone_number</th>
              </tr></thead>
              <tbody>${codTrs}</tbody>
            </table>
          </div>`);
      }
    }

    this.state.pngItems = pngItems;
    if (codBlocks.length) {
      const codFullHtml = `<div dir="ltr" style="font-family:'Cairo',sans-serif;padding:20px;background:#fff;">${codBlocks.join('')}</div>`;
      this.state.codPdfBlob = await HB.htmlToPdfBlob(codFullHtml, 'landscape', 1122);
    } else {
      this.state.codPdfBlob = null;
    }
  },

  renderResults() {
    const codRows = this.state.finalRows.filter(r => r.cod_status === 'دفع عند الاستلام');
    const codTotal = codRows.reduce((s, r) => s + (Number(r.amount_due) || 0), 0);
    document.getElementById('ms-sort-summary-sub').textContent = `دفعة: ${this.state.mainNOrder} — ${this.state.excelFilename}`;

    HB.renderKpis('ms-sort-kpis', [
      { label: 'إجمالي الصفوف', value: this.state.finalRows.length, variant: 'navy' },
      { label: 'إجمالي المناشر', value: this.state.finalRows.reduce((s, r) => s + r.count, 0) },
      { label: 'طلبات دفع عند الاستلام', value: `${codRows.length} (${codTotal.toLocaleString()} ر.س)`, variant: codRows.length ? 'warning' : '' },
      { label: 'غير مذكورة بالرسالة', value: this.state.unassignedOrders.length, variant: this.state.unassignedOrders.length ? 'warning' : 'success' },
      { label: 'بالرسالة ومفقودة بالشيت', value: this.state.missingRows.length, variant: this.state.missingRows.length ? 'danger' : 'success' }
    ]);

    const alerts = [];
    if (this.state.unassignedOrders.length) {
      alerts.push(`<div class="alert alert-warning"><strong>طلبات موجودة بالشيت ومش في رسالة الواتساب (${this.state.unassignedOrders.length}):</strong><br><code>${HB.escapeHtml(this.state.unassignedOrders.join(' | '))}</code></div>`);
    }
    if (this.state.missingRows.length) {
      alerts.push(`<div class="alert alert-danger"><strong>طلبات في الرسالة ومش موجودة بالشيت (${this.state.missingRows.length}):</strong><br><code>${HB.escapeHtml(this.state.missingRows.map(m => `${m['Missing Order']} (${m.Delegate})`).join(' | '))}</code></div>`);
    }
    document.getElementById('ms-sort-report-alerts').innerHTML = alerts.join('');

    HB.renderTable(document.getElementById('ms-sort-preview-table'), [
      { key: 'cod_status', label: 'حالة الدفع', render: r => r.cod_status ? `<span class="badge badge-warning">${HB.escapeHtml(r.cod_status)}</span>` : '' },
      { key: 'amount_due', label: 'المبلغ' },
      { key: 'order_number', label: 'order_number' },
      { key: 'design', label: 'design' },
      { key: 'count', label: 'count' },
      { key: 'type', label: 'type' },
      { key: 'installer', label: 'installer' },
      { key: 'n_order', label: 'n_order' },
      { key: 'phone_number', label: 'phone_number' }
    ], this.state.finalRows, {
      rowBg: r => r.cod_status === 'دفع عند الاستلام' ? '#FFEBCC' : ''
    });

    const wrap = document.getElementById('ms-sort-png-previews');
    const allPreviews = [
      ...(this.state.summaryPng ? [this.state.summaryPng] : []),
      ...this.state.pngItems
    ];
    wrap.innerHTML = allPreviews.map((it, idx) => `
      <div class="preview-card">
        <img src="${it.dataUrl}" alt="${HB.escapeHtml(it.name)}">
        <div class="preview-card-footer">
          <span title="${HB.escapeHtml(it.name)}">${HB.escapeHtml(it.name)}</span>
          <button type="button" class="btn btn-secondary btn-sm" data-ms-dl-idx="${idx}">تحميل</button>
        </div>
      </div>`).join('');
    wrap.querySelectorAll('[data-ms-dl-idx]').forEach(btn => {
      btn.addEventListener('click', () => {
        const it = allPreviews[Number(btn.dataset.msDlIdx)];
        if (it) HB.downloadBlob(it.blob, it.name);
      });
    });
  },

  async downloadAll(asZip) {
    if (!this.state.excelBlob) return;
    const filesList = [
      { name: this.state.excelFilename, blob: this.state.excelBlob },
      ...(this.state.summaryPng ? [{ name: this.state.summaryPng.name, blob: this.state.summaryPng.blob }] : []),
      ...this.state.pngItems.map(i => ({ name: i.name, blob: i.blob })),
      ...(this.state.codPdfBlob ? [{ name: 'Master_COD_Report_All_Delegates.pdf', blob: this.state.codPdfBlob }] : [])
    ];
    if (asZip) {
      await HB.downloadZip(filesList, 'All_Reports.zip');
      HB.toast(`تم تحميل All_Reports.zip (${filesList.length} ملف) ✅`, 'success');
    } else {
      await HB.downloadFilesSequentially(filesList);
      HB.toast('تم تحميل الملفات بشكل منفصل ✅', 'success');
    }
  },

  async pushToDisSheet() {
    const rowsToPush = this.state.finalRows.filter(r => r.installer && r.installer !== 'Not mentioned in list');
    if (!rowsToPush.length) {
      HB.toast('لا توجد صفوف مُسندة لمناديب للإضافة.', 'warning');
      return;
    }
    if (!HB.Bridge.isConfigured()) {
      HB.toast('للكتابة المباشرة في شيت dis ضعي رابط الجسر في الإعدادات أولاً.', 'warning', 5000);
      HB.navigate('settings');
      return;
    }
    if (!confirm(`سيتم إضافة ${rowsToPush.length} صف إلى شيت dis (Sheet1). متابعة؟`)) return;
    HB.setLoading('ms-sort-loading', 'ms-sort-loading-text', true, 'جاري الإضافة لشيت dis...');
    try {
      const res = await HB.Bridge.post('appendMansharDis', {
        sheetName: 'Sheet1',
        rows: rowsToPush.map(r => ({
          order_number: r.order_number,
          address: r.address,
          design: r.design,
          count: r.count,
          type: r.type,
          installer: r.installer,
          n_order: r.n_order,
          pay_method: r.cod_status,
          data_of_dis: HB.todayISO()
        }))
      });
      HB.toast(`تمت إضافة ${res.appendedRows} صف في dis (من الصف ${res.startRow}) ✅`, 'success', 5000);
      HB.syncAllLiveTabs(false);
    } catch (err) {
      HB.toast(err.message || 'فشلت الإضافة إلى شيت dis.', 'error', 5000);
    } finally {
      HB.setLoading('ms-sort-loading', 'ms-sort-loading-text', false);
    }
  }
};
