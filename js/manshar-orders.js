/* ==========================================================================
   منشر — الخطوة 1: تجهيز الطلبيات + سحب طلبات upload المعلّقة (FALSE)
   ========================================================================== */

window.HB = window.HB || {};

HB.MansharOrders = {
  state: {
    txtFile: null,
    xlsxFile: null,
    pendingUploadRows: [],
    initialRows: [],
    processedRows: [],
    multiColorMap: {},
    dateISO: '',
    dayNum: '',
    dateColG: '',
    currentFilter: 'all',
    pulledUploadRowIndices: []
  },

  init() {
    const dateInput = document.getElementById('ms-ord-date');
    if (!dateInput) return;
    dateInput.value = HB.todayISO();

    HB.bindUploadBox('box-ms-ord-txt', 'ms-ord-txt-file', 'lbl-ms-ord-txt', (f) => { this.state.txtFile = f; });
    HB.bindUploadBox('box-ms-ord-xlsx', 'ms-ord-xlsx-file', 'lbl-ms-ord-xlsx', (f) => { this.state.xlsxFile = f; });

    document.getElementById('btn-ms-ord-check-upload').addEventListener('click', () => this.fetchPendingUpload(true));
    document.getElementById('btn-ms-ord-process').addEventListener('click', () => this.process());
    document.getElementById('btn-ms-ord-clear').addEventListener('click', () => this.clear());
    document.getElementById('btn-ms-ord-download-zip').addEventListener('click', () => this.downloadAll(true));
    document.getElementById('btn-ms-ord-download-separate').addEventListener('click', () => this.downloadAll(false));
    document.getElementById('btn-ms-ord-push-sheet').addEventListener('click', () => this.pushToAllDataSheet());
    document.getElementById('btn-ms-ord-print-summary').addEventListener('click', () => this.printSummaryPdf());
    document.getElementById('btn-ms-ord-print-master').addEventListener('click', () => this.printMasterPdf());

    document.querySelectorAll('#ms-ord-filter-chips .chip').forEach(ch => {
      ch.addEventListener('click', () => {
        document.querySelectorAll('#ms-ord-filter-chips .chip').forEach(x => x.classList.remove('active'));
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
    this.state.pulledUploadRowIndices = [];
    document.getElementById('ms-ord-txt-file').value = '';
    document.getElementById('ms-ord-xlsx-file').value = '';
    document.getElementById('box-ms-ord-txt').classList.remove('has-file');
    document.getElementById('box-ms-ord-xlsx').classList.remove('has-file');
    document.getElementById('lbl-ms-ord-txt').textContent = 'اضغط أو اسحب ملف tab_grabber_export';
    document.getElementById('lbl-ms-ord-xlsx').textContent = 'إكسيل سلة لتأكيد الجوالات (أو تيمبليت جاهز بدون txt)';
    document.getElementById('ms-ord-results').classList.add('hidden');
  },

  async fetchPendingUpload(showFeedback = false) {
    const out = document.getElementById('ms-ord-upload-status');
    try {
      const data = await HB.Bridge.readSheet('mansharUpload', 'الطلبات');
      const obj = HB.matrixToObjects([data.headers, ...data.rows]);
      const pending = obj.rows.filter(r => {
        const status = String(r['حالة الطلب'] ?? '').trim().toUpperCase();
        const orderNum = HB.cleanOrderNum(r['رقم الطلب']);
        return orderNum && status !== 'TRUE' && status !== '1';
      });
      this.state.pendingUploadRows = pending;
      if (out) {
        if (pending.length) {
          out.innerHTML = `<div class="alert alert-warning" style="margin-top:12px;margin-bottom:0;">
            <strong>تم رصد ${pending.length} صف معلّق (<code>حالة الطلب = FALSE</code>) في شيت <code>upload → الطلبات</code></strong> — سيتم سحبها تلقائياً مع الطلبية (<code>تم الدفع ← لا</code> / غير ذلك ← <code>نعم</code>) ثم تعليمها <code>TRUE</code> عند الإرسال للشيت الحي.
          </div>`;
        } else {
          out.innerHTML = `<div class="alert alert-success" style="margin-top:12px;margin-bottom:0;">
            <strong>لا توجد طلبات معلّقة حالياً</strong> في شيت <code>upload → الطلبات</code> (كل الصفوف حالتها <code>TRUE</code>).
          </div>`;
        }
      }
      if (showFeedback) {
        HB.toast(pending.length ? `يوجد ${pending.length} طلب معلّق في upload` : 'كل طلبات upload مسحوبة بالفعل ✅', pending.length ? 'warning' : 'success');
      }
      return pending;
    } catch (err) {
      if (out) out.innerHTML = `<div class="alert alert-danger" style="margin-top:12px;margin-bottom:0;">تعذّر قراءة شيت <code>upload</code>: ${HB.escapeHtml(err.message)}</div>`;
      if (showFeedback) HB.toast(err.message || 'تعذّر قراءة upload', 'error');
      return [];
    }
  },

  mapUploadRows(pending, dateColG) {
    return pending.map(r => {
      const orderNum = HB.cleanOrderNum(r['رقم الطلب']);
      const payStatus = String(r['حالة الدفع'] || '').trim();
      // قاعدة منشر المعتمدة: إذا تم الدفع -> لا، والعكس -> نعم
      const payMethod = payStatus === 'تم الدفع' ? 'لا' : 'نعم';
      const detail = String(r['العنوان بالتفصيل'] || '').trim();
      const notes = String(r['ملاحظات'] || '').trim();
      const addr = [detail, notes].filter(Boolean).join(' - ');
      const designRaw = String(r['المنتج'] || '').trim().toLowerCase();
      const design = (designRaw.includes('2') || designRaw.includes('ذكي') || designRaw.includes('صندوق')) ? 'design-2' : 'design-1';
      const colorRaw = String(r['اللون'] || '').trim().toLowerCase();
      const type = (colorRaw.includes('white') || colorRaw.includes('ابيض') || colorRaw.includes('أبيض')) ? 'white' : 'black';
      const count = Math.max(1, parseInt(r['العدد'], 10) || 1);
      return {
        n: '',
        order_number: orderNum,
        address: addr,
        design,
        count,
        type,
        n_order: dateColG,
        city: String(r['المدينة'] || '').trim(),
        phone: HB.formatPhone(r['الجوال']),
        pay_method: payMethod,
        __fromUpload: true,
        __uploadRowIndex: r.__rowIndex,
        __hasNote: Boolean(notes) || HB.hasNoteOrCustomDesign(addr)
      };
    });
  },

  parseTabGrabber(txt, phoneMap, dateColG) {
    const tabs = txt.split('==================== Tab ');
    if (tabs.length < 2) return [];
    const tab1 = tabs[1];
    const ordersTab1 = [];
    for (const rawLine of tab1.split(/\r?\n/)) {
      const line = rawLine.trim();
      if (line.startsWith('#')) {
        const parts = line.split(/\s{2,}/);
        const ordNum = parts[0].replace('#', '').trim();
        const city = parts[1] ? parts[1].trim() : '';
        if (ordNum) ordersTab1.push({ ordNum, city });
      }
    }

    const tabsById = {};
    for (let i = 2; i < tabs.length; i++) {
      const t = tabs[i];
      const m = t.match(/طلب #(\d+)/) || t.match(/رقم الطلب\s*(\d+)/);
      if (m) tabsById[m[1]] = t;
    }

    const rows = [];
    for (const { ordNum, city } of ordersTab1) {
      const tabText = tabsById[ordNum] || '';
      const lines = tabText.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
      let startIdx = -1, endIdx = lines.length;
      for (let i = 0; i < lines.length; i++) {
        if (lines[i].includes('المنتج\tالكمية') || (lines[i] === 'المنتجات' && i > 15)) {
          startIdx = i + 1;
          break;
        }
      }
      if (startIdx !== -1) {
        for (let i = startIdx; i < lines.length; i++) {
          if (['ملخص الطلب', 'المنتجات المسترجعة', 'ملاحظة العميل', 'سجل الطلب'].some(s => lines[i].includes(s))) {
            endIdx = i;
            break;
          }
        }
      }
      // Check customer note
      let customerNote = '';
      const noteIdx = lines.findIndex(l => l.includes('ملاحظة العميل'));
      if (noteIdx !== -1 && lines[noteIdx + 1]) customerNote = lines[noteIdx + 1];

      const prodBlock = startIdx !== -1 ? lines.slice(startIdx, endIdx) : [];
      const items = [];
      let i = 0;
      while (i < prodBlock.length) {
        const line = prodBlock[i];
        if (line.includes('المنشر الجداري') || line.includes('منشر')) {
          let color = 'black';
          let qty = 1;
          let j = i + 1;
          while (j < prodBlock.length && !prodBlock[j].includes('المنشر الجداري')) {
            const sub = prodBlock[j];
            if (sub.includes('اسود') || sub.includes('أسود')) color = 'black';
            else if (sub.includes('ابيض') || sub.includes('أبيض')) color = 'white';
            const mq = sub.match(/^(\d+)\s*(\t|كجم|SAR)/);
            if (mq) qty = parseInt(mq[1], 10);
            else if (/^\d+$/.test(sub) && parseInt(sub, 10) < 50) qty = parseInt(sub, 10);
            j++;
          }
          const design = line.includes('المطور') ? 'design-1' : 'design-2';
          items.push({ design, color, qty });
          i = j;
        } else {
          i++;
        }
      }

      for (const it of items) {
        const addr = customerNote || '';
        rows.push({
          n: '',
          order_number: ordNum,
          address: addr,
          design: it.design,
          count: it.qty,
          type: it.color,
          n_order: dateColG,
          city,
          phone: phoneMap[ordNum] || '',
          pay_method: 'لا',
          __fromUpload: false,
          __hasNote: Boolean(customerNote) || HB.hasNoteOrCustomDesign(addr)
        });
      }
    }
    return rows;
  },

  normalizeDesignCode(d) {
    const s = String(d || '').toLowerCase().replace(/a00|b00|design-/g, '').trim();
    if (s.includes('2') || s.includes('ذكي') || s.includes('صندوق')) return '2';
    return '1';
  },

  normalizeDesignTag(d) {
    return this.normalizeDesignCode(d) === '2' ? 'design-2' : 'design-1';
  },

  normalizeColor(c) {
    const s = String(c || '').toLowerCase().trim();
    if (s.includes('ابيض') || s.includes('أبيض') || s.includes('white')) return 'white';
    return 'black';
  },

  cleanAddress(addr) {
    let s = String(addr || '');
    ['الالتزام بالنماذج المعروضة', ', لا', 'اسود', 'ابيض'].forEach(w => {
      s = s.split(w).join('');
    });
    return s.trim();
  },

  async process() {
    const dateVal = document.getElementById('ms-ord-date').value || HB.todayISO();
    const parts = dateVal.split('-');
    const dayNum = String(Number(parts[2]));
    const monthNum = String(Number(parts[1]));
    const dateColG = `${dayNum}.${monthNum}`;
    this.state.dateISO = dateVal;
    this.state.dayNum = dayNum;
    this.state.dateColG = dateColG;

    const pullUpload = document.getElementById('ms-ord-pull-upload').checked;
    if (!this.state.txtFile && !this.state.xlsxFile && !pullUpload) {
      HB.toast('ارفعي ملف txt/xlsx أو فعّلي سحب طلبات upload.', 'warning');
      return;
    }

    HB.setLoading('ms-ord-loading', 'ms-ord-loading-text', true, 'جاري استخراج طلبية منشر وتجهيز الملفات...');
    try {
      let rows = [];
      if (this.state.txtFile) {
        const phoneMap = {};
        if (this.state.xlsxFile) {
          const wb = await HB.readSpreadsheetFile(this.state.xlsxFile);
          const obj = HB.matrixToObjects(HB.sheetToMatrix(wb.Sheets[wb.SheetNames[0]]));
          obj.rows.forEach(r => {
            const id = HB.cleanOrderNum(r['رقم الطلب'] || r['order_number']);
            const p = HB.formatPhone(r['رقم الجوال'] || r['phone'] || r['الجوال']);
            if (id && p) phoneMap[id] = p;
          });
        }
        const txt = await HB.readTextFile(this.state.txtFile);
        rows = this.parseTabGrabber(txt, phoneMap, dateColG);
      } else if (this.state.xlsxFile) {
        const wb = await HB.readSpreadsheetFile(this.state.xlsxFile);
        const obj = HB.matrixToObjects(HB.sheetToMatrix(wb.Sheets[wb.SheetNames[0]]));
        rows = obj.rows.map(r => {
          const design = this.normalizeDesignTag(r['design'] || r['المنتج']);
          const type = this.normalizeColor(r['type'] || r['اللون']);
          const addr = String(r['address'] || r['العنوان'] || '');
          const pmRaw = String(r['pay_method'] || r['حالة الدفع'] || '').trim();
          const payMethod = pmRaw === 'نعم' ? 'نعم' : (pmRaw && pmRaw !== 'تم الدفع' && pmRaw !== 'لا' ? 'نعم' : 'لا');
          return {
            n: r['n'] || '',
            order_number: HB.cleanOrderNum(r['order_number'] || r['رقم الطلب']),
            address: addr,
            design,
            count: Math.max(1, parseInt(r['count'] || r['amount'] || r['العدد'], 10) || 1),
            type,
            n_order: String(r['n_order'] || dateColG).trim() || dateColG,
            city: String(r['city'] || r['المدينة'] || '').trim(),
            phone: HB.formatPhone(r['phone'] || r['الجوال'] || r['رقم الجوال']),
            pay_method: payMethod,
            __fromUpload: false,
            __hasNote: HB.hasNoteOrCustomDesign(addr)
          };
        }).filter(r => r.order_number);
      }

      // سحب طلبات upload المعلّقة (FALSE) ودمجها
      let pulledIndices = [];
      if (pullUpload) {
        const pending = await this.fetchPendingUpload(false);
        if (pending.length) {
          const mapped = this.mapUploadRows(pending, dateColG);
          rows = rows.concat(mapped);
          pulledIndices = mapped.map(m => m.__uploadRowIndex).filter(Boolean);
        }
      }
      this.state.pulledUploadRowIndices = pulledIndices;

      if (!rows.length) {
        HB.toast('لم يتم العثور على أي طلبات (لا في الملفات ولا طلبات معلّقة في upload).', 'warning');
        return;
      }

      // حفظ التيمبليت الأولي بنفس الترتيب الأصلي وبصيغة design-1/design-2 المطابقة لـ all data
      this.state.initialRows = rows.map(r => ({ ...r }));

      // معالجة وفرز نسخة المصنع/التقارير: ترتيب حسب رقم التصميم (1/2) ثم اللون (black/white)
      const processed = rows.map(r => ({
        ...r,
        address: this.cleanAddress(r.address),
        design_code: this.normalizeDesignCode(r.design),
        design: this.normalizeDesignTag(r.design),
        type: this.normalizeColor(r.type),
        n_order: dateColG
      })).sort((a, b) => {
        if (a.design_code !== b.design_code) return Number(a.design_code) - Number(b.design_code);
        return a.type.localeCompare(b.type);
      });

      // تمييز الطلبات متعددة الصفوف بألوان مختلفة
      const countsByOrder = {};
      processed.forEach(r => { countsByOrder[r.order_number] = (countsByOrder[r.order_number] || 0) + 1; });
      const multiColorMap = {};
      let cIdx = 0;
      processed.forEach(r => {
        if (countsByOrder[r.order_number] > 1 && !multiColorMap[r.order_number]) {
          multiColorMap[r.order_number] = HB.MULTI_ROW_PALETTE[cIdx % HB.MULTI_ROW_PALETTE.length];
          cIdx++;
        }
        r.__multiColor = multiColorMap[r.order_number] || '';
      });

      this.state.processedRows = processed;
      this.state.multiColorMap = multiColorMap;

      this.renderResults();
      document.getElementById('ms-ord-results').classList.remove('hidden');
      HB.toast(`تم تجهيز ${processed.length} صف (إجمالي ${this.getTotals().total} قطعة)${pulledIndices.length ? ` — شامل ${pulledIndices.length} من upload` : ''} ✅`, 'success');
    } catch (err) {
      HB.toast(err.message || 'حدث خطأ أثناء المعالجة.', 'error', 5000);
    } finally {
      HB.setLoading('ms-ord-loading', 'ms-ord-loading-text', false);
    }
  },

  getTotals() {
    const rows = this.state.processedRows;
    const d1Black = rows.filter(r => r.design_code === '1' && r.type === 'black').reduce((s, r) => s + r.count, 0);
    const d1White = rows.filter(r => r.design_code === '1' && r.type === 'white').reduce((s, r) => s + r.count, 0);
    const d2Black = rows.filter(r => r.design_code === '2' && r.type === 'black').reduce((s, r) => s + r.count, 0);
    const d2White = rows.filter(r => r.design_code === '2' && r.type === 'white').reduce((s, r) => s + r.count, 0);
    const black = d1Black + d2Black;
    const white = d1White + d2White;
    const cod = rows.filter(r => r.pay_method === 'نعم').length;
    const fromUpload = rows.filter(r => r.__fromUpload).length;
    return { d1Black, d1White, d1: d1Black + d1White, d2Black, d2White, d2: d2Black + d2White, black, white, total: black + white, cod, fromUpload };
  },

  renderResults() {
    const t = this.getTotals();
    document.getElementById('ms-ord-summary-sub').textContent = `طلبية منشر ليوم ${this.state.dateISO} (دفعة ${this.state.dateColG})`;
    HB.renderKpis('ms-ord-kpis', [
      { label: 'إجمالي القطع', value: t.total, variant: 'navy' },
      { label: 'ديزاين 1 (المطور)', value: `${t.d1} (⚫ ${t.d1Black} · ⚪ ${t.d1White})` },
      { label: 'ديزاين 2 (الذكي)', value: `${t.d2} (⚫ ${t.d2Black} · ⚪ ${t.d2White})` },
      { label: 'الأسود / الأبيض', value: `${t.black} / ${t.white}` },
      { label: 'دفع عند الاستلام (نعم)', value: t.cod, variant: t.cod ? 'warning' : '' },
      { label: 'مسحوب من upload', value: t.fromUpload, variant: t.fromUpload ? 'gold' : '' }
    ]);
    this.renderPreview();
  },

  renderPreview() {
    const f = this.state.currentFilter;
    let rows = this.state.processedRows;
    if (f === 'd1') rows = rows.filter(r => r.design_code === '1');
    else if (f === 'd2') rows = rows.filter(r => r.design_code === '2');
    else if (f === 'black') rows = rows.filter(r => r.type === 'black');
    else if (f === 'white') rows = rows.filter(r => r.type === 'white');
    else if (f === 'cod') rows = rows.filter(r => r.pay_method === 'نعم');
    else if (f === 'upload') rows = rows.filter(r => r.__fromUpload);

    HB.renderTable(document.getElementById('ms-ord-preview-table'), [
      { key: 'order_number', label: 'رقم الطلب' },
      { key: 'address', label: 'العنوان / ملاحظات' },
      { key: 'design', label: 'التصميم' },
      { key: 'count', label: 'الكمية' },
      { key: 'type', label: 'اللون', render: r => r.type === 'black' ? '<span class="badge badge-navy">black</span>' : '<span class="badge badge-gray">white</span>' },
      { key: 'n_order', label: 'الدفعة' },
      { key: 'city', label: 'المدينة' },
      { key: 'phone', label: 'الجوال' },
      { key: 'pay_method', label: 'دفع عند الاستلام', render: r => r.pay_method === 'نعم' ? '<span class="badge badge-warning">نعم</span>' : '<span class="badge badge-success">لا</span>' }
    ], rows, {
      rowBg: r => r.__multiColor || '',
      rowClass: r => r.__hasNote ? 'row-note-border' : ''
    });
  },

  async buildMansharExcel(sheetsSpec) {
    const headers = ['n', 'order_number', 'address', 'design', 'count', 'type', 'n_order', 'city', 'phone', 'pay_method'];
    return await HB.buildGenericStyledWorkbook(sheetsSpec.map(spec => ({
      name: spec.name,
      headerColor: '#3D2314',
      headers,
      textCols: [2, 9],
      rows: spec.rows.map(r => [
        r.n || '',
        String(r.order_number || ''),
        r.address || '',
        spec.useNumericDesign ? r.design_code : r.design,
        Number(r.count || 1),
        r.type || '',
        r.n_order || '',
        r.city || '',
        String(r.phone || ''),
        r.pay_method || 'لا'
      ]),
      totalRow: spec.includeTotal ? ['الإجمالي العام', '', '', '', spec.rows.reduce((s, r) => s + Number(r.count || 0), 0), '', '', '', '', ''] : null,
      cellBgFn: (rowIdx) => spec.rows[rowIdx]?.__multiColor || null
    })));
  },

  async buildSummaryReportHtml() {
    const logo = await HB.loadMansharLogoDataUrl();
    const t = this.getTotals();
    return `
      <div dir="rtl" style="font-family:'Cairo',sans-serif;padding:28px;color:#1F2937;background:#fff;">
        <div style="display:flex;justify-content:space-between;align-items:center;border-bottom:3px solid #3D2314;padding-bottom:14px;margin-bottom:22px;">
          <div>
            <h1 style="margin:0;color:#3D2314;font-size:26px;font-weight:800;">تقرير طلبية منشر</h1>
            <p style="margin:4px 0 0;color:#6B7280;font-weight:700;">التاريخ: ${HB.escapeHtml(this.state.dateISO)} | دفعة: ${HB.escapeHtml(this.state.dateColG)}</p>
          </div>
          ${logo ? `<img src="${logo}" style="height:68px;object-fit:contain;">` : '<strong style="color:#3D2314;font-size:22px;">منشر</strong>'}
        </div>

        <table style="width:100%;border-collapse:collapse;margin-bottom:20px;font-size:16px;text-align:center;">
          <thead>
            <tr style="background:#3D2314;color:#fff;">
              <th style="padding:12px;border:1px solid #3D2314;">ديزاين 1 — المطور (الحديدي)</th>
              <th style="padding:12px;border:1px solid #3D2314;">أسود</th>
              <th style="padding:12px;border:1px solid #3D2314;">أبيض</th>
              <th style="padding:12px;border:1px solid #3D2314;">الإجمالي</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td style="padding:14px;border:1px solid #CBD2DC;font-weight:700;">الكمية</td>
              <td style="padding:14px;border:1px solid #CBD2DC;font-weight:800;font-size:20px;">${t.d1Black}</td>
              <td style="padding:14px;border:1px solid #CBD2DC;font-weight:800;font-size:20px;">${t.d1White}</td>
              <td style="padding:14px;border:1px solid #CBD2DC;font-weight:800;font-size:22px;background:#FAF4EE;color:#3D2314;">${t.d1}</td>
            </tr>
          </tbody>
        </table>

        <table style="width:100%;border-collapse:collapse;margin-bottom:26px;font-size:16px;text-align:center;">
          <thead>
            <tr style="background:#6B4423;color:#fff;">
              <th style="padding:12px;border:1px solid #6B4423;">ديزاين 2 — الذكي (الصندوق)</th>
              <th style="padding:12px;border:1px solid #6B4423;">أسود</th>
              <th style="padding:12px;border:1px solid #6B4423;">أبيض</th>
              <th style="padding:12px;border:1px solid #6B4423;">الإجمالي</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td style="padding:14px;border:1px solid #CBD2DC;font-weight:700;">الكمية</td>
              <td style="padding:14px;border:1px solid #CBD2DC;font-weight:800;font-size:20px;">${t.d2Black}</td>
              <td style="padding:14px;border:1px solid #CBD2DC;font-weight:800;font-size:20px;">${t.d2White}</td>
              <td style="padding:14px;border:1px solid #CBD2DC;font-weight:800;font-size:22px;background:#FAF4EE;color:#3D2314;">${t.d2}</td>
            </tr>
          </tbody>
        </table>

        <div style="background:#FAF4EE;border:3px solid #3D2314;border-radius:14px;padding:22px;text-align:center;">
          <div style="font-size:18px;font-weight:700;color:#6B4423;">الإجمالي العام للطلبية</div>
          <div style="font-size:48px;font-weight:800;color:#3D2314;margin:6px 0;">${t.total} قطعة</div>
          <div style="font-size:14px;color:#4B5563;font-weight:600;">إجمالي الأسود: ${t.black} &nbsp;|&nbsp; إجمالي الأبيض: ${t.white} &nbsp;|&nbsp; دفع عند الاستلام: ${t.cod}</div>
        </div>
      </div>`;
  },

  async buildMasterTableHtml() {
    const logo = await HB.loadMansharLogoDataUrl();
    const t = this.getTotals();
    const rowsHtml = this.state.processedRows.map(r => `
      <tr style="background:${r.__multiColor || '#fff'};${r.__hasNote ? 'outline:2px solid #CC0000;' : ''}">
        <td>${HB.escapeHtml(r.order_number)}</td>
        <td>${HB.escapeHtml(r.address)}</td>
        <td>${HB.escapeHtml(r.design_code)}</td>
        <td>${r.count}</td>
        <td>${HB.escapeHtml(r.type)}</td>
        <td>${HB.escapeHtml(r.n_order)}</td>
        <td>${HB.escapeHtml(r.city)}</td>
        <td>${HB.escapeHtml(r.phone)}</td>
        <td>${HB.escapeHtml(r.pay_method)}</td>
      </tr>`).join('');
    return `
      <div dir="rtl" style="font-family:'Cairo',sans-serif;padding:18px;background:#fff;color:#111;">
        <div style="display:flex;justify-content:space-between;align-items:center;border-bottom:2px solid #3D2314;padding-bottom:10px;margin-bottom:14px;">
          <div>
            <h2 style="margin:0;color:#3D2314;font-size:20px;">الطلبية الشاملة — منشر (${t.total} قطعة)</h2>
            <div style="font-size:12px;color:#555;">التاريخ: ${HB.escapeHtml(this.state.dateISO)} | أسود: ${t.black} | أبيض: ${t.white}</div>
          </div>
          ${logo ? `<img src="${logo}" style="height:48px;">` : ''}
        </div>
        <table style="width:100%;border-collapse:collapse;font-size:11px;text-align:center;">
          <thead>
            <tr style="background:#3D2314;color:#fff;">
              <th style="border:1px solid #333;padding:6px;">order_number</th>
              <th style="border:1px solid #333;padding:6px;">address</th>
              <th style="border:1px solid #333;padding:6px;">design</th>
              <th style="border:1px solid #333;padding:6px;">count</th>
              <th style="border:1px solid #333;padding:6px;">type</th>
              <th style="border:1px solid #333;padding:6px;">n_order</th>
              <th style="border:1px solid #333;padding:6px;">city</th>
              <th style="border:1px solid #333;padding:6px;">phone</th>
              <th style="border:1px solid #333;padding:6px;">pay_method</th>
            </tr>
          </thead>
          <tbody>
            ${rowsHtml}
            <tr style="background:#F2F2F2;color:#CC0000;font-weight:800;">
              <td colspan="3" style="border:1px solid #333;padding:7px;">الإجمالي العام</td>
              <td style="border:1px solid #333;padding:7px;">(${t.total})</td>
              <td colspan="5" style="border:1px solid #333;padding:7px;"></td>
            </tr>
          </tbody>
        </table>
      </div>`;
  },

  async printSummaryPdf() {
    if (!this.state.processedRows.length) return;
    const html = await this.buildSummaryReportHtml();
    const w = window.open('', '_blank');
    w.document.write(`<!DOCTYPE html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><title>تقرير طلبية منشر</title><link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;700;800&display=swap" rel="stylesheet"><style>@page{size:A4 portrait;margin:10mm;}body{margin:0;}</style></head><body>${html}<script>window.onload=()=>setTimeout(()=>window.print(),400);<\/script></body></html>`);
    w.document.close();
  },

  async printMasterPdf() {
    if (!this.state.processedRows.length) return;
    const html = await this.buildMasterTableHtml();
    const w = window.open('', '_blank');
    w.document.write(`<!DOCTYPE html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><title>الطلبية الشاملة - منشر</title><link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;700;800&display=swap" rel="stylesheet"><style>@page{size:A4 landscape;margin:8mm;}body{margin:0;}td,th{border:1px solid #333;padding:5px;}</style></head><body>${html}<script>window.onload=()=>setTimeout(()=>window.print(),400);<\/script></body></html>`);
    w.document.close();
  },

  async downloadAll(asZip) {
    if (!this.state.processedRows.length) return;
    HB.setLoading('ms-ord-loading', 'ms-ord-loading-text', true, 'جاري إنشاء الـ 6 ملفات...');
    try {
      const t = this.getTotals();
      const d = this.state.dateISO;
      const blackRows = this.state.processedRows.filter(r => r.type === 'black');
      const whiteRows = this.state.processedRows.filter(r => r.type === 'white');

      const filesList = [];
      filesList.push({
        name: `طلبية منشر يوم ${this.state.dayNum} - تيمبليت.xlsx`,
        blob: await this.buildMansharExcel([{ name: 'Sheet1', rows: this.state.initialRows, useNumericDesign: false, includeTotal: false }])
      });
      filesList.push({
        name: `تقرير_طلبية_منشر_${d}.pdf`,
        blob: await HB.htmlToPdfBlob(await this.buildSummaryReportHtml(), 'portrait', 794)
      });
      filesList.push({
        name: `منشر(${t.total}) - ${d} - الطلبية الشاملة.xlsx`,
        blob: await this.buildMansharExcel([
          { name: 'الطلبية الكاملة', rows: this.state.processedRows, useNumericDesign: true, includeTotal: true },
          { name: 'أسود', rows: blackRows, useNumericDesign: true, includeTotal: true },
          { name: 'أبيض', rows: whiteRows, useNumericDesign: true, includeTotal: true }
        ])
      });
      filesList.push({
        name: `منشر(${t.total}) - ${d} - الطلبية الشاملة.pdf`,
        blob: await HB.htmlToPdfBlob(await this.buildMasterTableHtml(), 'landscape', 1122)
      });
      if (blackRows.length) {
        filesList.push({
          name: `منشر(${t.black}) - ${d} - أسود.xlsx`,
          blob: await this.buildMansharExcel([{ name: 'أسود', rows: blackRows, useNumericDesign: true, includeTotal: true }])
        });
      }
      if (whiteRows.length) {
        filesList.push({
          name: `منشر(${t.white}) - ${d} - أبيض.xlsx`,
          blob: await this.buildMansharExcel([{ name: 'أبيض', rows: whiteRows, useNumericDesign: true, includeTotal: true }])
        });
      }

      if (asZip) {
        await HB.downloadZip(filesList, `طلبية_منشر_${this.state.dayNum}_${d}.zip`);
        HB.toast('تم تحميل ملف ZIP للطلبية (6 ملفات) ✅', 'success');
      } else {
        await HB.downloadFilesSequentially(filesList);
        HB.toast('تم تحميل الملفات بشكل منفصل ✅', 'success');
      }
    } catch (err) {
      HB.toast(err.message || 'تعذّر تصدير الملفات.', 'error');
    } finally {
      HB.setLoading('ms-ord-loading', 'ms-ord-loading-text', false);
    }
  },

  async pushToAllDataSheet() {
    if (!this.state.initialRows.length) return;
    if (!HB.Bridge.isConfigured()) {
      HB.toast('للكتابة المباشرة في Google Sheets ضعي رابط الجسر في صفحة الإعدادات أولاً.', 'warning', 5000);
      HB.navigate('settings');
      return;
    }
    const pulledCount = this.state.pulledUploadRowIndices.length;
    const msg = pulledCount
      ? `سيتم تسجيل ${this.state.initialRows.length} صف في شيت all data (Sheet1) وتحويل ${pulledCount} صف في شيت upload إلى TRUE. متابعة؟`
      : `سيتم تسجيل ${this.state.initialRows.length} صف في شيت all data (Sheet1). متابعة؟`;
    if (!confirm(msg)) return;

    HB.setLoading('ms-ord-loading', 'ms-ord-loading-text', true, 'جاري التسجيل في all data وتحديث upload...');
    try {
      const res = await HB.Bridge.post('appendMansharAllData', {
        sheetName: 'Sheet1',
        rows: this.state.initialRows.map(r => ({
          order_number: r.order_number,
          address: r.address,
          design: r.design,
          count: r.count,
          type: r.type,
          n_order: r.n_order,
          city: r.city,
          phone: r.phone,
          pay_method: r.pay_method
        })),
        uploadRowIndices: this.state.pulledUploadRowIndices
      });
      this.state.pulledUploadRowIndices = [];
      HB.toast(`تم تسجيل ${res.appendedRows} صف في all data${res.markedUploadRows ? ` وتحديث ${res.markedUploadRows} صف في upload إلى TRUE` : ''} ✅`, 'success', 5500);
      HB.syncAllLiveTabs(false);
    } catch (err) {
      HB.toast(err.message || 'فشل التسجيل المباشر.', 'error', 5500);
    } finally {
      HB.setLoading('ms-ord-loading', 'ms-ord-loading-text', false);
    }
  }
};
