/* ==========================================================================
   الخطوة 1: تجهيز الطلبيات واستخراج ملفات المصنع الـ 10 (هوية بيتك)
   ========================================================================== */

window.HB = window.HB || {};

HB.OrdersModule = {
  state: {
    txtFile: null,
    xlsxFile: null,
    initialRows: [],
    processedRows: [],
    multiColorMap: {},
    dateISO: '',
    dayNum: '',
    dateColG: '',
    currentFilter: 'all',
    subCategories: [
      { name_ar: 'بلاك بإضاءة', color: 'black', light: true },
      { name_ar: 'بلاك بدون إضاءة', color: 'black', light: false },
      { name_ar: 'ذهبي بإضاءة', color: 'gold', light: true },
      { name_ar: 'ذهبي بدون إضاءة', color: 'gold', light: false },
      { name_ar: 'سلفر بإضاءة', color: 'silver', light: true },
      { name_ar: 'سلفر بدون إضاءة', color: 'silver', light: false }
    ]
  },

  init() {
    const dateInput = document.getElementById('ord-date');
    const sheetSelect = document.getElementById('ord-sheet-name');
    const today = HB.todayISO();
    dateInput.value = today;

    let opts = '';
    for (let d = 1; d <= 31; d++) {
      opts += `<option value="${d}">${d}</option>`;
    }
    opts += '<option value="all">all (الأرشيف)</option><option value="__custom__">+ تاب جديد / اسم آخر...</option>';
    sheetSelect.innerHTML = opts;
    sheetSelect.value = String(Number(today.split('-')[2]));
    HB.bindSelectWithCustom('ord-sheet-name', 'ord-sheet-custom');

    dateInput.addEventListener('change', () => {
      if (dateInput.value) {
        const dayStr = String(Number(dateInput.value.split('-')[2]));
        sheetSelect.value = dayStr;
        sheetSelect.dispatchEvent(new Event('change'));
      }
    });

    HB.bindUploadBox('box-ord-txt', 'ord-txt-file', 'lbl-ord-txt', (f) => { this.state.txtFile = f; });
    HB.bindUploadBox('box-ord-xlsx', 'ord-xlsx-file', 'lbl-ord-xlsx', (f) => { this.state.xlsxFile = f; });

    document.getElementById('btn-ord-process').addEventListener('click', () => this.process());
    document.getElementById('btn-ord-clear').addEventListener('click', () => this.clear());
    document.getElementById('btn-ord-download-zip').addEventListener('click', () => this.downloadAll(true));
    document.getElementById('btn-ord-download-separate').addEventListener('click', () => this.downloadAll(false));
    document.getElementById('btn-ord-push-sheet').addEventListener('click', () => this.pushToFactorySheet());
    document.getElementById('btn-ord-print-factory').addEventListener('click', () => this.printReport(false));
    document.getElementById('btn-ord-print-light').addEventListener('click', () => this.printReport(true));

    document.querySelectorAll('#ord-filter-chips .chip').forEach(ch => {
      ch.addEventListener('click', () => {
        document.querySelectorAll('#ord-filter-chips .chip').forEach(x => x.classList.remove('active'));
        ch.classList.add('active');
        this.state.currentFilter = ch.dataset.filter;
        this.renderPreview();
      });
    });
  },

  clear() {
    this.state.txtFile = null;
    this.state.xlsxFile = null;
    this.state.initialRows = [];
    this.state.processedRows = [];
    document.getElementById('ord-txt-file').value = '';
    document.getElementById('ord-xlsx-file').value = '';
    document.getElementById('box-ord-txt').classList.remove('has-file');
    document.getElementById('box-ord-xlsx').classList.remove('has-file');
    document.getElementById('lbl-ord-txt').textContent = 'اضغط أو اسحب ملف tab_grabber_export';
    document.getElementById('lbl-ord-xlsx').textContent = 'إكسيل سلة لتأكيد الجوالات (أو تيمبليت جاهز بدون txt)';
    document.getElementById('ord-results').classList.add('hidden');
  },

  isLabel(line) {
    const clean = String(line || '').replace(/[\s:؟?]+$/, '').trim();
    const labels = [
      'اختار لون اللوحة',
      'اكتب رمز العنوان الوطني',
      'رمز العنوانك الوطني او رقم واتساب',
      'رمز العنوان الوطني او رقم واتساب',
      'رقم الفلة او الباب او الشقة',
      'رقم الفله او البيت او الشقه',
      'الأسم',
      'الاسم',
      'اختار العبارة',
      'اضافه اضاءة طاقة شمسية',
      'اضافة اضاءة طاقة شمسية',
      'هل ترغب في تصميم خاص حسب طلبك',
      'تصميم خاص حسب طلبك'
    ];
    for (const lbl of labels) {
      if (clean === lbl || String(line).startsWith(lbl)) return lbl;
    }
    return null;
  },

  parseOrderProducts(tabText) {
    let idx = tabText.indexOf('المنتج\tالكمية');
    if (idx === -1) idx = tabText.indexOf('المنتجات');
    if (idx === -1) return [];
    let endIdx = tabText.indexOf('ملخص الطلب', idx);
    if (endIdx === -1) endIdx = tabText.length;
    const prodSection = tabText.slice(idx, endIdx);
    const lines = prodSection.split('\n').map(l => l.trim()).filter(Boolean).slice(1);

    const products = [];
    let currentLines = [];
    let prevTitle = '';
    for (const l of lines) {
      if (l.includes('الرقم المخزني SKU:')) {
        const title = currentLines.length ? currentLines.pop() : '';
        if (currentLines.length) products.push({ title: prevTitle, lines: currentLines });
        prevTitle = title;
        currentLines = [l];
      } else {
        currentLines.push(l);
      }
    }
    if (currentLines.length) products.push({ title: prevTitle, lines: currentLines });

    return products.map(({ title, lines: plines }) => {
      const item = { title, sku: '', qty: 1, color: '', code: '', villa: '', name: '', phrase: '', light: '', design_opt: '' };
      let i = 0;
      while (i < plines.length) {
        const line = plines[i];
        if (line.includes('الرقم المخزني SKU:')) {
          if (i + 1 < plines.length && !this.isLabel(plines[i + 1]) && !plines[i + 1].includes('\t')) {
            item.sku = plines[i + 1];
            i += 2;
            continue;
          } else {
            const sm = line.match(/SKU:\s*([\w.]+)/);
            if (sm) item.sku = sm[1];
            i += 1;
            continue;
          }
        }
        const qm = line.match(/^(\d+)\s*\t\s*[^\t]*كجم/);
        if (qm) {
          item.qty = parseInt(qm[1], 10) || 1;
          i += 1;
          continue;
        }
        const lbl = this.isLabel(line);
        if (lbl) {
          let val = '';
          if (i + 1 < plines.length && !this.isLabel(plines[i + 1]) && !/^\d+\s*\t/.test(plines[i + 1])) {
            val = plines[i + 1];
            i += 2;
          } else {
            i += 1;
          }
          if (lbl === 'اختار لون اللوحة') item.color = val;
          else if (lbl.includes('رمز العنوان')) item.code = val;
          else if (lbl.includes('رقم الفل')) item.villa = val;
          else if (lbl === 'الأسم' || lbl === 'الاسم') item.name = val;
          else if (lbl === 'اختار العبارة') item.phrase = val;
          else if (lbl.includes('اضا') && lbl.includes('اضاءة')) item.light = val;
          else if (lbl.includes('تصميم خاص')) item.design_opt = val;
          continue;
        }
        i += 1;
      }
      return item;
    });
  },

  extractCustomerNote(tabText) {
    const m = tabText.match(/ملاحظة العميل\s*[:\n]\s*([^\n]+)/);
    if (!m) return '';
    const note = m[1].trim();
    if (/^(لا يوجد|-|—)$/.test(note)) return '';
    return note;
  },

  async parseFromRawFiles(txtFile, xlsxFile) {
    const text = await HB.readTextFile(txtFile);
    const tabs = text.split('==================== Tab ');
    if (tabs.length < 2) throw new Error('تنسيق ملف التابات غير صحيح (يجب أن يحتوي على "==================== Tab ").');

    const ordersTab1 = [];
    for (const rawLine of tabs[1].split(/\r?\n/)) {
      const line = rawLine.trim();
      if (line.startsWith('#')) {
        const parts = line.split(/\s{2,}/);
        const ordNum = parts[0].replace('#', '').trim();
        const city = parts.length > 1 ? parts[1].trim() : '';
        if (ordNum) ordersTab1.push({ ordNum, city });
      }
    }
    if (!ordersTab1.length) throw new Error('لم يتم العثور على طلبات تبدأ بـ # داخل Tab 1.');

    const phoneMap = {};
    if (xlsxFile) {
      const wb = await HB.readSpreadsheetFile(xlsxFile);
      const ws = wb.Sheets[wb.SheetNames[0]];
      const obj = HB.matrixToObjects(HB.sheetToMatrix(ws));
      for (const r of obj.rows) {
        const ordKey = HB.cleanOrderNum(r['رقم الطلب'] ?? r['order_number'] ?? '');
        const ph = HB.formatPhone(r['رقم الجوال'] ?? r['phone'] ?? r['الجوال'] ?? '');
        if (ordKey && ph) phoneMap[ordKey] = ph;
      }
    }

    const tabDict = {};
    for (let i = 2; i < tabs.length; i++) {
      const t = tabs[i];
      const m = t.match(/طلب #(\d+)/) || t.match(/رقم الطلب\s*(\d+)/);
      if (m) tabDict[m[1]] = t;
    }

    const rows = [];
    const missingTabs = [];
    for (const { ordNum, city } of ordersTab1) {
      const tab = tabDict[ordNum];
      if (!tab) {
        missingTabs.push(ordNum);
        continue;
      }
      const pm = tab.match(/\+966(\d+)/);
      const phone = pm ? HB.formatPhone('966' + pm[1]) : (phoneMap[ordNum] || '');
      const custNote = this.extractCustomerNote(tab);
      const prods = this.parseOrderProducts(tab);
      if (!prods.length) {
        rows.push({
          n: '', order_number: ordNum, address: custNote || '(لم تُستخرج تفاصيل المنتج)',
          design: '', count: 1, type: '', n_order: this.state.dateColG, city, phone, light: '',
          __custNote: custNote || 'تحقق من المنتج يدوياً'
        });
        continue;
      }
      for (const p of prods) {
        const skuClean = String(p.sku || '').replace(/^[a-zA-Z0]+/, '').replace(/\.$/, '');
        let designVal = '';
        if (/^\d+$/.test(skuClean)) designVal = String(parseInt(skuClean, 10));
        else if (skuClean && !Number.isNaN(Number(skuClean))) designVal = String(Math.floor(Number(skuClean)));
        else designVal = skuClean;

        let colorAr = '';
        const cRaw = p.color || '';
        if (cRaw.includes('ذهبي')) colorAr = 'ذهبي';
        else if (cRaw.includes('فضي')) colorAr = 'فضي';
        else if (cRaw.includes('اسود') || cRaw.includes('أسود')) colorAr = 'اسود';

        const lRaw = p.light || '';
        const lightStr = lRaw.includes('نعم') ? 'نعم' : (lRaw.includes('لا') ? 'لا' : '');
        const desOpt = p.design_opt || '';
        const desStr = (!desOpt || desOpt.includes('النموذج المعروض')) ? 'الالتزام بالنماذج المعروضة' : desOpt;

        const addrParts = [p.code, p.name, p.phrase, p.villa, colorAr, lightStr, desStr].filter(Boolean);
        if (custNote) addrParts.push(`ملاحظة: ${custNote}`);

        rows.push({
          n: '',
          order_number: ordNum,
          address: addrParts.join(', '),
          design: designVal,
          count: Number(p.qty) || 1,
          type: colorAr,
          n_order: this.state.dateColG,
          city,
          phone,
          light: '',
          __custNote: custNote || (desOpt && !desOpt.includes('النموذج المعروض') ? desOpt : '')
        });
      }
    }
    return { rows, missingTabs };
  },

  async parseFromTemplateExcel(xlsxFile) {
    const wb = await HB.readSpreadsheetFile(xlsxFile);
    const ws = wb.Sheets[wb.SheetNames[0]];
    const matrix = HB.sheetToMatrix(ws);
    if (matrix.length < 2) throw new Error('ملف التيمبليت فارغ.');
    const rows = [];
    for (let i = 1; i < matrix.length; i++) {
      const r = matrix[i];
      if (!r || r.every(v => v === '' || v == null)) continue;
      const ord = HB.cleanOrderNum(r[1]);
      if (!ord) continue;
      rows.push({
        n: r[0] != null ? r[0] : '',
        order_number: ord,
        address: String(r[2] != null ? r[2] : ''),
        design: r[3] != null ? String(r[3]).trim() : '',
        count: Number(r[4]) || 1,
        type: String(r[5] != null ? r[5] : ''),
        n_order: String(r[6] != null ? r[6] : this.state.dateColG),
        city: String(r[7] != null ? r[7] : ''),
        phone: HB.formatPhone(r[8]),
        light: r[9] != null ? r[9] : '',
        __custNote: ''
      });
    }
    return { rows, missingTabs: [] };
  },

  applyProcessingRules(initialRows) {
    const wordsToRemoveC = ['الالتزام بالنماذج المعروضة', ', لا', 'فضي', 'ذهبي', 'اسود'];
    const wordsToRemoveD = ['a00', 'b00', 'design-'];

    const processed = initialRows.map(src => {
      const color = HB.normalizeColor(src.type, src.address);
      let addr = String(src.address || '');
      let jVal = src.light;
      const jStr = String(jVal == null ? '' : jVal).trim().toUpperCase();
      let isLight = !(['0', '0.0', 'NAN', 'NONE', 'FALSE', ''].includes(jStr));

      for (const w of wordsToRemoveC) addr = addr.split(w).join('');
      if (addr.includes('نعم')) {
        isLight = true;
        addr = addr.split('نعم').join('');
      }
      addr = addr.replace(/(,\s*){2,}/g, ', ').replace(/^[,\s]+|[,\s]+$/g, '').trim();

      // شرط الإضاءة العام
      if (addr.includes('تركيب في المدن المخدومة')) isLight = true;

      let dStr = String(src.design || '');
      for (const w of wordsToRemoveD) {
        dStr = dStr.replace(new RegExp(w, 'gi'), '');
      }
      const dNum = dStr.trim() !== '' && !Number.isNaN(Number(dStr)) ? Number(dStr) : null;

      return {
        n: '',
        order_number: src.order_number,
        address: addr,
        design: dNum != null ? String(Math.floor(dNum)) : dStr.trim(),
        __designSort: dNum != null ? dNum : 999999,
        count: parseInt(src.count, 10) || 1,
        type: color,
        n_order: this.state.dateColG,
        city: src.city || '',
        phone: HB.formatPhone(src.phone),
        light: isLight ? true : '',
        __hasNote: Boolean(src.__custNote) || HB.hasNoteOrCustomDesign(addr) || HB.hasNoteOrCustomDesign(src.address),
        __noteText: src.__custNote || ''
      };
    });

    // الترتيب تصاعدياً حسب رقم التصميم (D) ثم اللون (F)
    processed.sort((a, b) => {
      if (a.__designSort !== b.__designSort) return a.__designSort - b.__designSort;
      return String(a.type).localeCompare(String(b.type));
    });

    // تلوين الطلبات المتعددة الصفوف حسب حجم التكرار
    const ordCounts = {};
    for (const r of processed) {
      ordCounts[r.order_number] = (ordCounts[r.order_number] || 0) + 1;
    }
    const multiGroups = Object.keys(ordCounts).filter(k => ordCounts[k] > 1);
    const sizeToPalette = {};
    let pIdx = 0;
    const multiColorMap = {};
    for (const ord of multiGroups) {
      const sz = ordCounts[ord];
      if (!sizeToPalette[sz]) {
        sizeToPalette[sz] = HB.MULTI_ROW_PALETTE[pIdx % HB.MULTI_ROW_PALETTE.length];
        pIdx++;
      }
      multiColorMap[ord] = sizeToPalette[sz];
    }

    for (const r of processed) {
      r.__isMulti = ordCounts[r.order_number] > 1;
      r.__multiColor = r.__isMulti ? multiColorMap[r.order_number] : '';
    }

    this.state.multiColorMap = multiColorMap;
    return processed;
  },

  async process() {
    const dateVal = document.getElementById('ord-date').value;
    if (!dateVal) {
      HB.toast('اختاري تاريخ الطلبية أولاً.', 'warning');
      return;
    }
    if (!this.state.txtFile && !this.state.xlsxFile) {
      HB.toast('ارفعي ملف التابات (.txt) + إكسيل سلة، أو ملف تيمبليت جاهز (.xlsx).', 'warning');
      return;
    }

    const [y, m, d] = dateVal.split('-');
    this.state.dateISO = dateVal;
    this.state.dayNum = String(Number(d));
    this.state.dateColG = `${Number(d)}.${Number(m)}`;

    HB.setLoading('ord-loading', 'ord-loading-text', true, 'جاري قراءة الملفات وتطبيق قواعد هوية بيتك...');
    try {
      let parsed;
      if (this.state.txtFile) {
        parsed = await this.parseFromRawFiles(this.state.txtFile, this.state.xlsxFile);
      } else {
        parsed = await this.parseFromTemplateExcel(this.state.xlsxFile);
      }

      this.state.initialRows = parsed.rows;
      this.state.processedRows = this.applyProcessingRules(parsed.rows);

      this.renderResults(parsed.missingTabs);
      document.getElementById('ord-results').classList.remove('hidden');
      HB.toast(`تم تجهيز ${this.state.processedRows.length} صف بنجاح!`, 'success');
    } catch (err) {
      console.error(err);
      HB.toast(err.message || 'حدث خطأ أثناء المعالجة.', 'error', 5000);
    } finally {
      HB.setLoading('ord-loading', 'ord-loading-text', false);
    }
  },

  getCategoryRows(color, light) {
    return this.state.processedRows.filter(r =>
      String(r.type).toLowerCase().includes(color) && (light ? r.light === true : r.light !== true)
    );
  },

  sumCount(rows) {
    return rows.reduce((acc, r) => acc + (Number(r.count) || 0), 0);
  },

  renderResults(missingTabs = []) {
    const rows = this.state.processedRows;
    const totalSum = this.sumCount(rows);
    const lightRows = rows.filter(r => r.light === true);
    const lightSum = this.sumCount(lightRows);
    const uniqueOrders = new Set(rows.map(r => r.order_number)).size;
    const noteRows = rows.filter(r => r.__hasNote);
    const multiOrders = Object.keys(this.state.multiColorMap).length;
    const missingPhones = rows.filter(r => !r.phone);

    document.getElementById('ord-summary-sub').textContent =
      `طلبية يوم ${this.state.dayNum} (${this.state.dateISO}) — جاهزة بـ 10 ملفات (تيمبليت + ملف المصنع Excel/PDF + PDF الإضاءة + 6 تصنيفات)`;

    HB.renderKpis('ord-kpis', [
      { label: 'إجمالي اللوحات', value: totalSum },
      { label: 'عدد الصفوف', value: rows.length },
      { label: 'الطلبات الفريدة', value: uniqueOrders },
      { label: 'لوحات بإضاءة', value: lightSum, variant: 'success' },
      { label: 'طلبات متعددة الصفوف', value: multiOrders, variant: 'gold' },
      { label: 'صفوف بملاحظات / تصميم خاص', value: noteRows.length, variant: noteRows.length ? 'danger' : '' }
    ]);

    let alertsHtml = '';
    if (missingTabs.length) {
      alertsHtml += `<div class="alert alert-danger"><strong>طلبات في Tab 1 ولم يُعثر على تاب تفاصيلها:</strong> ${HB.escapeHtml(missingTabs.join(' | '))}</div>`;
    }
    if (missingPhones.length) {
      const mList = [...new Set(missingPhones.map(r => r.order_number))];
      alertsHtml += `<div class="alert alert-warning"><strong>طلبات بدون رقم جوال (${mList.length}):</strong> ${HB.escapeHtml(mList.join(' | '))}</div>`;
    }
    if (noteRows.length) {
      alertsHtml += `<div class="alert alert-danger"><strong>تنبيه — ${noteRows.length} صف يحتوي ملاحظات عميل أو طلب تصميم خاص (تم وضع إطار أحمر حولها):</strong><ul>` +
        noteRows.slice(0, 12).map(r => `<li><strong>#${HB.escapeHtml(r.order_number)}</strong>: ${HB.escapeHtml(r.__noteText || r.address)}</li>`).join('') +
        (noteRows.length > 12 ? `<li>... و${noteRows.length - 12} صفوف أخرى</li>` : '') +
        `</ul></div>`;
    }
    document.getElementById('ord-alerts').innerHTML = alertsHtml;

    this.renderPreview();
  },

  renderPreview() {
    const f = this.state.currentFilter;
    let rows = this.state.processedRows;
    if (f === 'light') rows = rows.filter(r => r.light === true);
    else if (f === 'black' || f === 'gold' || f === 'silver') rows = rows.filter(r => r.type === f);
    else if (f === 'notes') rows = rows.filter(r => r.__hasNote);
    else if (f === 'multi') rows = rows.filter(r => r.__isMulti);

    const total = this.sumCount(rows);
    const cols = [
      { label: 'رقم الطلب', key: 'order_number', render: r => `<span class="num">${HB.escapeHtml(r.order_number)}</span>` },
      { label: 'العنوان والملاحظات', key: 'address' },
      { label: 'التصميم', key: 'design' },
      { label: 'العدد', key: 'count' },
      {
        label: 'اللون',
        key: 'type',
        render: r => {
          const cls = r.type === 'black' ? 'badge-black' : (r.type === 'gold' ? 'badge-gold' : 'badge-silver');
          return `<span class="badge ${cls}">${HB.escapeHtml(r.type || '-')}</span>`;
        }
      },
      { label: 'التاريخ', key: 'n_order' },
      { label: 'المدينة', key: 'city' },
      { label: 'الجوال', key: 'phone', render: r => `<span class="mono">${HB.escapeHtml(r.phone)}</span>` },
      {
        label: 'إضاءة',
        key: 'light',
        render: r => r.light === true ? '<span class="badge badge-light">✓ إضاءة</span>' : ''
      }
    ];

    HB.renderTable(document.getElementById('ord-preview-table'), cols, rows, {
      rowClass: r => r.__hasNote ? 'note-row' : '',
      rowBg: r => r.__multiColor || '',
      totalRowHtml: rows.length ? `<tr class="total-row"><td colspan="3">الإجمالي العام للوحات</td><td>(${total})</td><td colspan="5"></td></tr>` : ''
    });
  },

  buildPdfHtml(rows, titleText) {
    const total = this.sumCount(rows);
    const trs = rows.map(r => {
      const bg = r.__multiColor ? `background:${r.__multiColor};` : '';
      const border = r.__hasNote ? 'border:2px solid #CC0000;' : '';
      return `<tr style="${bg}" class="${r.__hasNote ? 'note-row' : ''}">
        <td style="${border}">${HB.escapeHtml(r.order_number)}</td>
        <td style="${border}">${HB.escapeHtml(r.address)}</td>
        <td style="${border}">${HB.escapeHtml(r.design)}</td>
        <td style="${border}">${r.count}</td>
        <td style="${border}">${HB.escapeHtml(r.type)}</td>
        <td style="${border}">${HB.escapeHtml(r.n_order)}</td>
        <td style="${border}">${HB.escapeHtml(r.city)}</td>
        <td style="${border} direction:ltr;">${HB.escapeHtml(r.phone)}</td>
        <td style="${border}">${r.light === true ? '✓' : ''}</td>
      </tr>`;
    }).join('');

    return `<div style="font-family:'Cairo',sans-serif;direction:rtl;padding:12px;background:#fff;">
      <h2 style="text-align:center;color:#1C2B45;margin:0 0 8px;">${HB.escapeHtml(titleText)}</h2>
      <table style="width:100%;border-collapse:collapse;font-size:11px;text-align:center;">
        <thead>
          <tr style="background:#d9ead3;color:#1C2B45;">
            <th style="border:1px solid #444;padding:6px;">order_number</th>
            <th style="border:1px solid #444;padding:6px;">address</th>
            <th style="border:1px solid #444;padding:6px;">design</th>
            <th style="border:1px solid #444;padding:6px;">count</th>
            <th style="border:1px solid #444;padding:6px;">type</th>
            <th style="border:1px solid #444;padding:6px;">n_order</th>
            <th style="border:1px solid #444;padding:6px;">city</th>
            <th style="border:1px solid #444;padding:6px;">phone</th>
            <th style="border:1px solid #444;padding:6px;">اضاءه</th>
          </tr>
        </thead>
        <tbody>
          ${trs}
          <tr style="background:#f2f2f2;color:#cc0000;font-weight:bold;font-size:13px;">
            <td style="border:1px solid #444;padding:8px;" colspan="3">الإجمالي العام للوحات</td>
            <td style="border:1px solid #444;padding:8px;">(${total})</td>
            <td style="border:1px solid #444;padding:8px;" colspan="5"></td>
          </tr>
        </tbody>
      </table>
    </div>`;
  },

  printReport(lightOnly) {
    const rows = lightOnly ? this.state.processedRows.filter(r => r.light === true) : this.state.processedRows;
    if (!rows.length) {
      HB.toast('لا توجد صفوف للطباعة.', 'warning');
      return;
    }
    const total = this.sumCount(rows);
    const title = lightOnly
      ? `لوحة(${total}) - ${this.state.dateISO} - ملف الاضاءة`
      : `لوحة(${total}) - ${this.state.dateISO} - ملف المصنع`;
    HB.openPrintWindow(title, this.buildPdfHtml(rows, title), true);
  },

  async downloadAll(asZip) {
    if (!this.state.processedRows.length) return;
    HB.setLoading('ord-loading', 'ord-loading-text', true, 'جاري تجهيز الـ 10 ملفات (Excel + PDF)...');
    try {
      const df = this.state.dateISO;
      const day = this.state.dayNum;
      const rows = this.state.processedRows;
      const totalSum = this.sumCount(rows);
      const files = [];

      // 1. التيمبليت الأولي
      const tplBlob = await HB.buildStyledFactoryWorkbook([
        { name: 'per_day', rows: this.state.initialRows, includeTotal: false }
      ]);
      files.push({ name: `طلبية يوم ${day} - تيمبليت.xlsx`, blob: tplBlob });

      // 2. ملف المصنع الرئيسي (7 شيتات)
      const factorySheets = [{ name: `الطلبية الكاملة (${totalSum})`, rows }];
      for (const cat of this.state.subCategories) {
        const sub = this.getCategoryRows(cat.color, cat.light);
        factorySheets.push({ name: `${cat.name_ar} (${this.sumCount(sub)})`, rows: sub });
      }
      const factoryExcelBlob = await HB.buildStyledFactoryWorkbook(factorySheets);
      files.push({ name: `لوحة(${totalSum}) - ${df} - ملف المصنع.xlsx`, blob: factoryExcelBlob });

      // 3. ملف المصنع PDF
      const factoryPdfBlob = await HB.htmlToPdfBlob(
        this.buildPdfHtml(rows, `لوحة(${totalSum}) - ${df} - ملف المصنع`), 'landscape', 1122
      );
      files.push({ name: `لوحة(${totalSum}) - ${df} - ملف المصنع.pdf`, blob: factoryPdfBlob });

      // 4. ملف الإضاءة PDF
      const lightRows = rows.filter(r => r.light === true);
      const lightSum = this.sumCount(lightRows);
      const lightPdfBlob = await HB.htmlToPdfBlob(
        this.buildPdfHtml(lightRows, `لوحة(${lightSum}) - ${df} - ملف الاضاءة`), 'landscape', 1122
      );
      files.push({ name: `لوحة(${lightSum}) - ${df} - ملف الاضاءة.pdf`, blob: lightPdfBlob });

      // 5–10. الملفات الستة المستقلة
      for (const cat of this.state.subCategories) {
        const sub = this.getCategoryRows(cat.color, cat.light);
        const catSum = this.sumCount(sub);
        const blob = await HB.buildStyledFactoryWorkbook([{ name: `${cat.name_ar} (${catSum})`, rows: sub }]);
        files.push({ name: `لوحة(${catSum}) - ${df} - ملف ${cat.name_ar}.xlsx`, blob });
      }

      if (asZip) {
        await HB.downloadZip(files, `طلبية ${day} - هوية بيتك (${df}).zip`);
        HB.toast('تم تحميل الـ 10 ملفات مضغوطة في ZIP ✅', 'success');
      } else {
        await HB.downloadFilesSequentially(files);
        HB.toast('بدأ تحميل الـ 10 ملفات منفصلة ✅', 'success');
      }
    } catch (err) {
      console.error(err);
      HB.toast(err.message || 'خطأ أثناء تصدير الملفات.', 'error', 5000);
    } finally {
      HB.setLoading('ord-loading', 'ord-loading-text', false);
    }
  },

  async pushToFactorySheet() {
    if (!this.state.processedRows.length) return;
    if (!HB.Bridge.isConfigured()) {
      HB.toast('اربط رابط جسر Google Sheets أولاً من صفحة "الإعدادات".', 'warning', 5000);
      HB.navigate('settings');
      return;
    }
    const sheetName = HB.getSelectValue('ord-sheet-name', 'ord-sheet-custom');
    const mode = document.getElementById('ord-write-mode').value;
    if (!sheetName) {
      HB.toast('اكتبي اسم التاب المطلوب في شيت المصنع.', 'warning');
      return;
    }
    HB.setLoading('ord-loading', 'ord-loading-text', true, `جاري الإرسال إلى تاب "${sheetName}" في شيت المصنع...`);
    try {
      const res = await HB.Bridge.post('writeFactoryBatch', {
        sheetName,
        mode,
        rows: this.state.processedRows.map((r, i) => ({
          seq: i + 1,
          order_number: r.order_number,
          address: r.address,
          design: r.design,
          count: r.count,
          type: r.type,
          n_order: r.n_order,
          city: r.city,
          done: false,
          phone: r.phone,
          light: r.light === true
        })),
        rowColors: this.state.processedRows.map(r => r.__multiColor || ''),
        noteFlags: this.state.processedRows.map(r => Boolean(r.__hasNote))
      });
      HB.toast(`تم تسجيل ${res.writtenRows} صف في تاب "${res.sheetName}" بنفس التنسيق ✅`, 'success', 5000);
      HB.syncAllLiveTabs(false);
    } catch (err) {
      HB.toast(err.message || 'فشل الإرسال لشيت المصنع.', 'error', 5000);
    } finally {
      HB.setLoading('ord-loading', 'ord-loading-text', false);
    }
  }
};
