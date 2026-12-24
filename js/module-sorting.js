/* ==========================================================================
   الخطوة 2: فرز هوية بيتك + صور فواتير المناديب + الإضافة التلقائية لـ install
   ========================================================================== */

window.HB = window.HB || {};

HB.SortingModule = {
  state: {
    inputRows: [],
    finalRows: [],
    missingRows: [],
    unassignedOrders: [],
    mainNOrder: 'بدون_رقم',
    pngItems: [],
    excelBlob: null,
    excelFilename: ''
  },

  init() {
    HB.bindUploadBox('box-sort-file', 'sort-excel-file', 'lbl-sort-file', async (file) => {
      if (!file) return;
      try {
        const wb = await HB.readSpreadsheetFile(file);
        const ws = wb.Sheets[wb.SheetNames[0]];
        const obj = HB.matrixToObjects(HB.sheetToMatrix(ws));
        this.state.inputRows = obj.rows;
        HB.toast(`تم تحميل ${obj.rows.length} صف من الملف "${file.name}".`, 'success');
      } catch (err) {
        HB.toast('تعذّر قراءة ملف الإكسيل/CSV.', 'error');
      }
    });

    HB.bindSelectWithCustom('sort-sheet-name', 'sort-sheet-custom');

    document.getElementById('btn-sort-load-tabs').addEventListener('click', () => this.loadFactoryTabs(true));
    document.getElementById('btn-sort-fetch-sheet').addEventListener('click', () => this.fetchFactorySheet());
    document.getElementById('btn-sort-run').addEventListener('click', () => this.runSorting());
    document.getElementById('btn-sort-clear').addEventListener('click', () => this.clear());
    document.getElementById('btn-sort-download-zip').addEventListener('click', () => this.downloadAll(true));
    document.getElementById('btn-sort-download-separate').addEventListener('click', () => this.downloadAll(false));
    document.getElementById('btn-sort-push-install').addEventListener('click', () => this.pushToInstallSheet());

    if (HB.Bridge.isConfigured()) this.loadFactoryTabs(false);
  },

  clear() {
    this.state.finalRows = [];
    this.state.missingRows = [];
    this.state.pngItems = [];
    this.state.excelBlob = null;
    document.getElementById('sort-whatsapp-text').value = '';
    document.getElementById('sort-results').classList.add('hidden');
    document.getElementById('sort-png-previews').innerHTML = '';
  },

  async loadFactoryTabs(showFeedback = true) {
    try {
      const sheets = await HB.Bridge.listSheets('factory');
      const ordered = [...sheets].sort((a, b) => {
        if (a.name === 'all') return 1;
        if (b.name === 'all') return -1;
        const na = Number(a.name), nb = Number(b.name);
        if (!Number.isNaN(na) && !Number.isNaN(nb)) return nb - na;
        return 0;
      });
      const count = HB.populateTabSelect('sort-sheet-name', ordered);
      HB._lastSyncTime = new Date().toTimeString().slice(0, 8);
      HB.updateBridgeStatusUI();
      if (showFeedback) HB.toast(`تم تحديث القائمة لايف: ${count} تاب من شيت المصنع ✅`, 'success');
    } catch (err) {
      if (showFeedback) HB.toast(err.message || 'تعذّر تحديث قائمة التابات.', 'error');
    }
  },

  async fetchFactorySheet() {
    const sheetName = HB.getSelectValue('sort-sheet-name', 'sort-sheet-custom');
    if (!sheetName) {
      HB.toast('اكتبي أو اختاري اسم التاب أولاً (مثل: 22).', 'warning');
      return;
    }
    HB.setLoading('sort-loading', 'sort-loading-text', true, `جاري جلب بيانات تاب "${sheetName}" من شيت المصنع...`);
    try {
      const data = await HB.Bridge.readSheet('factory', sheetName);
      const obj = HB.matrixToObjects([data.headers, ...data.rows]);
      this.state.inputRows = obj.rows;
      document.getElementById('lbl-sort-file').textContent = `✓ تم الجلب لايف من تاب "${sheetName}" (${obj.rows.length} صف)`;
      document.getElementById('box-sort-file').classList.add('has-file');
      HB.toast(`تم جلب ${obj.rows.length} صف من تاب "${sheetName}" ✅`, 'success');
    } catch (err) {
      HB.toast(err.message || 'فشل جلب التاب.', 'error', 5000);
    } finally {
      HB.setLoading('sort-loading', 'sort-loading-text', false);
    }
  },

  parseWhatsAppText(rawText) {
    const assignments = [];
    let currentDelegate = null;
    let currentOrders = [];

    for (const rawLine of rawText.split(/\r?\n/)) {
      const line = rawLine.trim();
      if (!line) continue;
      // Remove [timestamp] sender:
      const cleanLine = line.replace(/\[.*?\][^:]+:\s*/, '').trim();
      if (cleanLine.startsWith('تاريخ')) continue;

      if (cleanLine.includes('المندوب') || cleanLine.includes('ايجكس')) {
        if (currentDelegate && currentOrders.length) {
          assignments.push({ delegate: currentDelegate, orders: currentOrders });
          currentOrders = [];
        }
        currentDelegate = cleanLine.split('تاريخ')[0].trim();
      } else {
        const m = cleanLine.match(/([A-Za-z]{2}-\d+|\d{6,})/);
        if (m && currentDelegate !== null) currentOrders.push(m[1]);
      }
    }
    if (currentDelegate && currentOrders.length) {
      assignments.push({ delegate: currentDelegate, orders: currentOrders });
    }
    return assignments;
  },

  detectPhoneCol(headers) {
    const possible = ['column 1', 'phone', 'جوال', 'هاتف', 'تليفون', 'رقم', 'unnamed', 'mobile', 'contact'];
    for (const col of headers) {
      const low = String(col).toLowerCase().trim();
      if (low.includes('order') || low.includes('n_order')) continue;
      if (possible.some(p => low.includes(p))) return col;
    }
    return headers[headers.length - 1];
  },

  detectCountCol(headers) {
    for (const k of ['count', 'amount', 'و ', 'العدد', 'كمية']) {
      const found = headers.find(h => String(h).trim().toLowerCase() === k.trim().toLowerCase());
      if (found) return found;
    }
    return 'count';
  },

  async runSorting() {
    const rawText = document.getElementById('sort-whatsapp-text').value;
    const assignments = this.parseWhatsAppText(rawText);
    if (!assignments.length) {
      HB.toast('لم يُعثر على مناديب أو أرقام طلبات في رسالة الواتساب.', 'warning');
      return;
    }
    if (!this.state.inputRows.length) {
      HB.toast('اجلبي التاب من شيت المصنع أو ارفعي ملف Excel/CSV أولاً.', 'warning');
      return;
    }

    HB.setLoading('sort-loading', 'sort-loading-text', true, 'جاري المطابقة وتجهيز الإكسيل وصور الفواتير...');
    try {
      const input = this.state.inputRows.map((r, idx) => ({ ...r, __idx: idx }));
      const headers = Object.keys(input[0]).filter(k => k !== '__rowIndex' && k !== '__idx');
      if (!headers.includes('order_number')) {
        throw new Error('عمود order_number غير موجود في البيانات المختارة.');
      }
      const phoneCol = this.detectPhoneCol(headers);
      const countCol = this.detectCountCol(headers);
      const nOrderCol = headers.find(h => ['n_order', 'n_ordeer'].includes(String(h).toLowerCase().trim())) || 'n_order';
      const lightCol = headers.find(h => ['light', 'اضاءه', 'اضاءة', 'column 2'].includes(String(h).toLowerCase().trim()));
      const cityCol = headers.find(h => ['date-of-factory', 'date of factory', 'city'].includes(String(h).toLowerCase().trim()));

      const processedIdx = new Set();
      const matched = [];
      for (const { delegate, orders } of assignments) {
        for (const oid of orders) {
          const cleanId = String(oid).trim();
          for (const row of input) {
            if (processedIdx.has(row.__idx)) continue;
            const rowOrd = HB.cleanOrderNum(row['order_number']);
            if (rowOrd.includes(cleanId)) {
              matched.push({ row, installer: delegate });
              processedIdx.add(row.__idx);
            }
          }
        }
      }

      const remaining = input.filter(r => !processedIdx.has(r.__idx));
      const unassignedOrders = remaining.map(r => HB.cleanOrderNum(r['order_number'])).filter(Boolean);
      for (const row of remaining) {
        matched.push({ row, installer: 'Not mentioned in list' });
      }

      // Missing orders (in WhatsApp, not in sheet)
      const idsInSheet = new Set(input.map(r => HB.cleanOrderNum(r['order_number'])));
      const missingRows = [];
      for (const { delegate, orders } of assignments) {
        for (const oid of orders) {
          const cid = String(oid).trim();
          let found = false;
          for (const fId of idsInSheet) {
            if (fId.includes(cid)) { found = true; break; }
          }
          if (!found) missingRows.push({ delegate, order: cid });
        }
      }

      const finalRows = matched.map(({ row, installer }) => {
        const lRaw = lightCol ? String(row[lightCol] || '').trim().toUpperCase() : '';
        return {
          order_number: HB.cleanOrderNum(row['order_number']),
          address: String(row['address'] != null ? row['address'] : ''),
          design: row['design'] != null ? String(row['design']).replace(/\.0+$/, '') : '',
          count: parseInt(row[countCol], 10) || 1,
          type: String(row['type'] != null ? row['type'] : ''),
          installer,
          n_order: String(row[nOrderCol] != null ? row[nOrderCol] : ''),
          phone_number: HB.formatPhone(row[phoneCol]),
          city: cityCol ? String(row[cityCol] || '') : '',
          light: (lRaw === 'TRUE' || lRaw === '1')
        };
      });

      const firstNOrder = finalRows.map(r => r.n_order).find(x => x && x.trim()) || 'بدون_رقم';
      const safeNOrder = firstNOrder.replace(/[\\/*?:"<>|]/g, '-');

      this.state.finalRows = finalRows;
      this.state.missingRows = missingRows;
      this.state.unassignedOrders = unassignedOrders;
      this.state.mainNOrder = safeNOrder;

      // Build Excel report
      const excelHeaders = ['order_number', 'address', 'design', 'count', 'type', 'installer', 'n_order', 'phone_number'];
      const excelRows = finalRows.map(r => [r.order_number, r.address, r.design, r.count, r.type, r.installer, r.n_order, r.phone_number]);
      const missSheetRows = missingRows.length
        ? missingRows.map(m => [m.delegate, m.order])
        : [['All orders were found!', '']];

      this.state.excelFilename = `Delegates_Final_Report_${safeNOrder}.xlsx`;
      this.state.excelBlob = await HB.buildGenericStyledWorkbook([
        { name: 'Delegate Distribution', headers: excelHeaders, rows: excelRows, textCols: [1, 8], headerColor: '#1C2B45' },
        { name: 'Missing Orders', headers: ['Delegate', 'Missing Order'], rows: missSheetRows, textCols: [2], headerColor: '#B42318' }
      ]);

      // Build PNG invoices per delegate
      const logoUrl = await HB.loadLogoDataUrl();
      const delegates = [...new Set(finalRows.map(r => r.installer))].filter(d => d && d !== 'Not mentioned in list');
      const pngItems = [];

      for (const del of delegates) {
        const dRows = finalRows.filter(r => r.installer === del);
        const totalBoards = dRows.reduce((s, r) => s + (Number(r.count) || 0), 0);
        const delNOrder = (dRows.map(r => r.n_order).find(x => x && x.trim()) || safeNOrder).replace(/[\\/*?:"<>|]/g, '-');
        const perPage = 15;
        const pages = Math.ceil(dRows.length / perPage);

        for (let p = 0; p < pages; p++) {
          const chunk = dRows.slice(p * perPage, (p + 1) * perPage);
          const dispName = p > 0 ? `${del} ${p + 1}` : del;
          const html = this.buildInvoiceHtml(dispName, delNOrder, totalBoards, chunk, logoUrl);
          const rendered = await HB.htmlToPngBlob(html, 1122);
          pngItems.push({
            name: `${dispName}_${delNOrder}.png`,
            delegate: dispName,
            boards: totalBoards,
            blob: rendered.blob,
            dataUrl: rendered.dataUrl
          });
        }
      }

      this.state.pngItems = pngItems;
      this.renderResults(assignments);
      document.getElementById('sort-results').classList.remove('hidden');
      HB.toast(`تم فرز ${finalRows.length} طلب وإصدار ${pngItems.length} صورة فاتورة ✅`, 'success');
    } catch (err) {
      console.error(err);
      HB.toast(err.message || 'حدث خطأ أثناء الفرز.', 'error', 5000);
    } finally {
      HB.setLoading('sort-loading', 'sort-loading-text', false);
    }
  },

  buildInvoiceHtml(delegateName, nOrder, totalBoards, chunk, logoUrl) {
    const logoTag = logoUrl
      ? `<img src="${logoUrl}" style="max-height:76px;max-width:190px;">`
      : `<strong style="color:#1C2B45;">هوية بيتك</strong>`;

    const trs = chunk.map(r => `<tr>
      <td>${HB.escapeHtml(r.order_number)}</td>
      <td style="white-space:normal;max-width:280px;">${HB.escapeHtml(r.address)}</td>
      <td>${HB.escapeHtml(r.design)}</td>
      <td>${r.count}</td>
      <td>${HB.escapeHtml(r.type)}</td>
      <td>${HB.escapeHtml(r.installer)}</td>
      <td>${HB.escapeHtml(r.n_order)}</td>
      <td style="direction:ltr;">${HB.escapeHtml(r.phone_number)}</td>
    </tr>`).join('');

    return `<div style="font-family:'Cairo',sans-serif;direction:ltr;background:#fff;padding:24px;">
      <table style="width:100%;border-collapse:collapse;margin-bottom:16px;">
        <tr>
          <td style="width:28%;text-align:left;vertical-align:middle;">${logoTag}</td>
          <td style="width:44%;text-align:center;vertical-align:middle;">
            <div style="color:#1c2b45;font-size:28px;font-weight:800;">فاتورة طلب</div>
            <div style="color:#444;font-size:15px;font-weight:700;margin-top:4px;">المندوب: ${HB.escapeHtml(delegateName)} | طلبية: ${HB.escapeHtml(nOrder)}</div>
          </td>
          <td style="width:28%;text-align:right;vertical-align:middle;">
            <div style="border:2px solid #1c2b45;padding:10px 22px;border-radius:8px;text-align:center;display:inline-block;background:#f8f9fa;">
              <div style="font-size:13px;font-weight:700;color:#333;">إجمالي اللوحات المحددة</div>
              <div style="font-size:24px;font-weight:800;color:#1c2b45;margin-top:2px;">${totalBoards}</div>
            </div>
          </td>
        </tr>
      </table>
      <hr style="border:1.5px solid #1c2b45;margin:0 0 16px;">
      <table style="width:100%;border-collapse:collapse;font-size:12.5px;text-align:center;">
        <thead>
          <tr style="background:#f2f2f2;color:#1c2b45;">
            <th style="border:1px solid #444;padding:8px;">order_number</th>
            <th style="border:1px solid #444;padding:8px;">address</th>
            <th style="border:1px solid #444;padding:8px;">design</th>
            <th style="border:1px solid #444;padding:8px;">count</th>
            <th style="border:1px solid #444;padding:8px;">type</th>
            <th style="border:1px solid #444;padding:8px;">installer</th>
            <th style="border:1px solid #444;padding:8px;">n_order</th>
            <th style="border:1px solid #444;padding:8px;">phone_number</th>
          </tr>
        </thead>
        <tbody>${trs}</tbody>
      </table>
    </div>`;
  },

  renderResults(assignments) {
    const { finalRows, missingRows, unassignedOrders, pngItems } = this.state;
    const assignedCount = finalRows.filter(r => r.installer !== 'Not mentioned in list').length;

    document.getElementById('sort-summary-sub').textContent =
      `ملف التقرير: ${this.state.excelFilename} + ${pngItems.length} صورة PNG للمناديب`;

    HB.renderKpis('sort-kpis', [
      { label: 'الطلبات المفرّزة', value: assignedCount, variant: 'success' },
      { label: 'لم تُفرز (خارج الواتساب)', value: unassignedOrders.length, variant: unassignedOrders.length ? 'gold' : '' },
      { label: 'مفقودة (ليست في الشيت)', value: missingRows.length, variant: missingRows.length ? 'danger' : '' },
      { label: 'عدد صور الفواتير', value: pngItems.length }
    ]);

    let alerts = '';
    if (assignments.length) {
      alerts += `<div class="alert alert-info"><strong>توزيع الرسالة:</strong> ` +
        assignments.map(a => `${HB.escapeHtml(a.delegate)}: <b>${a.orders.length}</b>`).join(' · ') + `</div>`;
    }
    if (unassignedOrders.length) {
      alerts += `<div class="alert alert-warning"><strong>طلبات في الشيت ولم تُفرز (${unassignedOrders.length}):</strong> ${HB.escapeHtml(unassignedOrders.join(' | '))}</div>`;
    }
    if (missingRows.length) {
      alerts += `<div class="alert alert-danger"><strong>طلبات في رسالة الواتساب وليست في الشيت (${missingRows.length}):</strong> ${HB.escapeHtml(missingRows.map(m => `${m.order} (${m.delegate})`).join(' | '))}</div>`;
    }
    document.getElementById('sort-report-alerts').innerHTML = alerts;

    HB.renderTable(document.getElementById('sort-preview-table'), [
      { label: 'رقم الطلب', key: 'order_number' },
      { label: 'العنوان', key: 'address' },
      { label: 'التصميم', key: 'design' },
      { label: 'العدد', key: 'count' },
      { label: 'اللون', key: 'type' },
      {
        label: 'المندوب / الجهة',
        key: 'installer',
        render: r => r.installer === 'Not mentioned in list'
          ? `<span class="badge badge-danger">${HB.escapeHtml(r.installer)}</span>`
          : `<span class="badge badge-info">${HB.escapeHtml(r.installer)}</span>`
      },
      { label: 'الدفعة', key: 'n_order' },
      { label: 'الجوال', key: 'phone_number', render: r => `<span class="mono">${HB.escapeHtml(r.phone_number)}</span>` }
    ], finalRows);

    const previews = document.getElementById('sort-png-previews');
    previews.innerHTML = pngItems.map((it, idx) => `
      <div class="preview-item">
        <img src="${it.dataUrl}" alt="${HB.escapeHtml(it.name)}">
        <div class="preview-item-footer">
          <strong>${HB.escapeHtml(it.delegate)} (${it.boards})</strong>
          <button type="button" class="btn btn-secondary btn-sm" data-dl-png="${idx}">تحميل PNG</button>
        </div>
      </div>
    `).join('');

    previews.querySelectorAll('[data-dl-png]').forEach(btn => {
      btn.addEventListener('click', () => {
        const it = this.state.pngItems[Number(btn.dataset.dlPng)];
        if (it) HB.downloadBlob(it.blob, it.name);
      });
    });
  },

  async downloadAll(asZip) {
    if (!this.state.excelBlob) return;
    const files = [
      { name: this.state.excelFilename, blob: this.state.excelBlob },
      ...this.state.pngItems.map(p => ({ name: p.name, blob: p.blob }))
    ];
    if (asZip) {
      await HB.downloadZip(files, `Delegates_All_Files_${this.state.mainNOrder}.zip`);
      HB.toast('تم تحميل الملف المضغوط (الإكسيل + صور الفواتير) ✅', 'success');
    } else {
      await HB.downloadFilesSequentially(files);
      HB.toast('بدأ تحميل الملفات منفصلة ✅', 'success');
    }
  },

  async pushToInstallSheet() {
    const rowsToPush = this.state.finalRows.filter(r => r.installer !== 'Not mentioned in list');
    if (!rowsToPush.length) {
      HB.toast('لا توجد طلبات مفرّزة للإضافة.', 'warning');
      return;
    }
    if (!HB.Bridge.isConfigured()) {
      HB.toast('اربط رابط جسر Google Sheets أولاً من صفحة "الإعدادات".', 'warning', 5000);
      HB.navigate('settings');
      return;
    }
    HB.setLoading('sort-loading', 'sort-loading-text', true, `جاري إضافة ${rowsToPush.length} طلب إلى شيت المتابعة install...`);
    try {
      const today = HB.todayISO();
      const res = await HB.Bridge.post('appendToInstall', {
        sheetName: 'install',
        rows: rowsToPush.map(r => ({
          order_number: r.order_number,
          address: r.address,
          design: r.design,
          count: r.count,
          type: r.type,
          installer: r.installer,
          n_order: r.n_order,
          data_of_dis: today,
          light: r.light
        }))
      });
      HB.toast(`تمت إضافة ${res.appendedRows} طلب لتاب "${res.sheetName}" (بدايةً من صف ${res.startRow}) ✅`, 'success', 5000);
    } catch (err) {
      HB.toast(err.message || 'فشلت الإضافة لشيت المتابعة.', 'error', 5000);
    } finally {
      HB.setLoading('sort-loading', 'sort-loading-text', false);
    }
  }
};
