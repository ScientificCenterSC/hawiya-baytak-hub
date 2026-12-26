/* ==========================================================================
   الحسابات المجمّعة (كومبو: هوية بيتك + منشر)
   تقرير واحد موحّد + كشف تفصيلي لكل مندوب (Excel + PDF شامل + ZIP منفرد)
   مع تلوين الطلبات المكررة بنفس اللون، ومقارنة الشيت، ومطابقة أسماء المناديب
   ========================================================================== */

window.HB = window.HB || {};

HB.ComboAccounts = {
  ALIAS_KEY: 'hub_combo_rep_aliases_v1',

  // 12 لون باستيل هادئ ومميز لتلوين كل رقم طلب مكرر بنفس اللون تماماً
  DUP_PALETTE: [
    '#FFF3CD', // أصفر دافئ
    '#D1ECF1', // سماوي فاتح
    '#D4EDDA', // أخضر نعناعي
    '#F8D7DA', // وردي فاتح
    '#E2D9F3', // بنفسجي فاتح
    '#FFE5D0', // مشمشي فاتح
    '#CCE5FF', // أزرق هادئ
    '#E2F0CB', // فستقي فاتح
    '#FDE2E4', // خوخي وردي
    '#CCFBF1', // فيروزي فاتح
    '#F3E8FF', // لافندر
    '#FEF08A'  // ليموني
  ],

  state: {
    hbHeaders: [],
    hbRawRows: [],
    hbSheetName: 'install',
    hbLocalFile: null,

    msHeaders: [],
    msRawRows: [],
    msSheetName: 'Sheet1',
    msLocalFile: null,

    financePendingRows: [],
    lightSet: null,

    // مخرجات الحساب الأخيرة
    report: null,
    selectedRepKey: null,
    filter: 'all',
    sortBy: 'combined',
    activeSubtab: 'overview',
    suggestedPairs: [],
    customAliases: {} // { normalizedFrom: canonicalDisplay }
  },

  init() {
    if (!document.getElementById('view-combo-accounts')) return;

    this.loadAliases();

    // ربط القوائم المنسدلة مع خيار الاسم المخصص
    HB.bindSelectWithCustom('combo-hb-sheet', 'combo-hb-sheet-custom', () => this.autoLabelPeriod());
    HB.bindSelectWithCustom('combo-ms-sheet', 'combo-ms-sheet-custom', () => this.autoLabelPeriod());

    // رفع ملفات محلية اختيارية (تتجاوز السحب الحي عند رفعها)
    HB.bindUploadBox('box-combo-hb-file', 'combo-hb-file', 'lbl-combo-hb-file', async (file) => {
      if (!file) {
        this.state.hbLocalFile = null;
        return;
      }
      try {
        const wb = await HB.readSpreadsheetFile(file);
        const obj = HB.matrixToObjects(HB.sheetToMatrix(wb.Sheets[wb.SheetNames[0]]));
        this.state.hbLocalFile = { name: file.name, headers: obj.headers, rows: obj.rows, sheetName: wb.SheetNames[0] };
        HB.toast(`تم تحميل ملف هوية بيتك المحلي: ${file.name} (${obj.rows.length} صف)`, 'success');
      } catch (e) {
        HB.toast('تعذّر قراءة ملف هوية بيتك المحلي.', 'error');
      }
    });

    HB.bindUploadBox('box-combo-ms-file', 'combo-ms-file', 'lbl-combo-ms-file', async (file) => {
      if (!file) {
        this.state.msLocalFile = null;
        return;
      }
      try {
        const wb = await HB.readSpreadsheetFile(file);
        const obj = HB.matrixToObjects(HB.sheetToMatrix(wb.Sheets[wb.SheetNames[0]]));
        this.state.msLocalFile = { name: file.name, headers: obj.headers, rows: obj.rows, sheetName: wb.SheetNames[0] };
        HB.toast(`تم تحميل ملف منشر المحلي: ${file.name} (${obj.rows.length} صف)`, 'success');
      } catch (e) {
        HB.toast('تعذّر قراءة ملف منشر المحلي.', 'error');
      }
    });

    // الأزرار الرئيسية
    document.getElementById('btn-combo-load-tabs')?.addEventListener('click', () => this.refreshTabs(true));
    document.getElementById('btn-combo-run')?.addEventListener('click', () => this.runLiveAndCalculate(false));
    document.getElementById('btn-combo-all-in-one')?.addEventListener('click', () => this.runAllInOneCombo());

    // أزرار التصدير الفردي
    document.getElementById('btn-combo-dl-excel')?.addEventListener('click', () => this.downloadMasterExcel());
    document.getElementById('btn-combo-dl-pdf')?.addEventListener('click', () => this.downloadMasterPdf());
    document.getElementById('btn-combo-dl-zip')?.addEventListener('click', () => this.downloadDelegatesPdfZip());
    document.getElementById('btn-combo-print')?.addEventListener('click', () => this.openMasterPrintWindow());

    // أزرار كشف المندوب الفردي
    document.getElementById('combo-rep-select')?.addEventListener('change', (e) => {
      this.state.selectedRepKey = e.target.value;
      this.renderDelegateDossier();
    });
    document.getElementById('btn-combo-rep-prev')?.addEventListener('click', () => this.stepDelegate(-1));
    document.getElementById('btn-combo-rep-next')?.addEventListener('click', () => this.stepDelegate(1));
    document.getElementById('btn-combo-rep-excel')?.addEventListener('click', () => this.downloadSingleDelegateExcel());
    document.getElementById('btn-combo-rep-pdf')?.addEventListener('click', () => this.downloadSingleDelegatePdf());
    document.getElementById('btn-combo-rep-print')?.addEventListener('click', () => this.openSingleDelegatePrintWindow());

    // التابات الفرعية
    document.querySelectorAll('#combo-subtabs .subtab-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        this.switchSubtab(btn.dataset.comboSubtab);
      });
    });

    // الفلترة والبحث والترتيب
    document.getElementById('combo-search')?.addEventListener('input', () => this.renderOverviewTable());
    document.getElementById('combo-sort')?.addEventListener('change', (e) => {
      this.state.sortBy = e.target.value;
      this.renderOverviewTable();
    });
    document.querySelectorAll('#combo-filter-chips .chip').forEach(ch => {
      ch.addEventListener('click', () => {
        document.querySelectorAll('#combo-filter-chips .chip').forEach(x => x.classList.remove('active'));
        ch.classList.add('active');
        this.state.filter = ch.dataset.filter;
        this.renderOverviewTable();
      });
    });

    // إعادة الحساب عند تغيير خيارات الخصم أو التوحيد بعد وجود نتائج
    ['combo-deduct-finance', 'combo-normalize-names'].forEach(id => {
      document.getElementById(id)?.addEventListener('change', () => {
        if (this.state.hbRawRows.length || this.state.msRawRows.length) {
          this.computeFromState();
          this.renderAll();
        }
      });
    });

    // زر إضافة ربط اسم يدوي
    document.getElementById('btn-combo-add-alias')?.addEventListener('click', () => this.addManualAlias());
    document.getElementById('btn-combo-clear-aliases')?.addEventListener('click', () => {
      this.state.customAliases = {};
      this.saveAliases();
      this.renderAliasesPanel();
      if (this.state.hbRawRows.length || this.state.msRawRows.length) {
        this.computeFromState();
        this.renderAll();
      }
      HB.toast('تم مسح قواعد توحيد الأسماء اليدوية.', 'info');
    });

    // مسح الملفات المحلية
    document.getElementById('btn-combo-clear-local')?.addEventListener('click', () => {
      this.state.hbLocalFile = null;
      this.state.msLocalFile = null;
      const f1 = document.getElementById('combo-hb-file');
      const f2 = document.getElementById('combo-ms-file');
      if (f1) f1.value = '';
      if (f2) f2.value = '';
      document.getElementById('box-combo-hb-file')?.classList.remove('has-file');
      document.getElementById('box-combo-ms-file')?.classList.remove('has-file');
      const l1 = document.getElementById('lbl-combo-hb-file');
      const l2 = document.getElementById('lbl-combo-ms-file');
      if (l1) l1.textContent = 'اسحبي ملف هوية بيتك (.xlsx/.csv)';
      if (l2) l2.textContent = 'اسحبي ملف منشر (.xlsx/.csv)';
      HB.toast('تم الرجوع للوضع الحي التلقائي (Google Sheets).', 'info');
    });

    this.autoLabelPeriod();
    this.renderAliasesPanel();
  },

  // ==================== أدوات مساعدة وتوحيد الأسماء ====================
  loadAliases() {
    try {
      const raw = localStorage.getItem(this.ALIAS_KEY);
      this.state.customAliases = raw ? JSON.parse(raw) : {};
    } catch (e) {
      this.state.customAliases = {};
    }
  },

  saveAliases() {
    try {
      localStorage.setItem(this.ALIAS_KEY, JSON.stringify(this.state.customAliases || {}));
    } catch (e) { /* ignore */ }
  },

  autoLabelPeriod() {
    const inp = document.getElementById('combo-period-label');
    if (!inp || inp.dataset.userEdited === '1') return;
    const hb = HB.getSelectValue('combo-hb-sheet', 'combo-hb-sheet-custom') || 'install';
    const ms = HB.getSelectValue('combo-ms-sheet', 'combo-ms-sheet-custom') || 'Sheet1';
    if (hb === ms) inp.value = `${hb} — ${new Date().getFullYear()}`;
    else inp.value = `هوية بيتك (${hb}) + منشر (${ms})`;
  },

  normalizeArabicBase(name) {
    let s = String(name || '').trim();
    if (!s) return '';
    s = s.replace(/^المندوب\s+/i, '').replace(/^مندوب\s+/i, '');
    s = s.replace(/[أإآٱ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').replace(/ؤ/g, 'و').replace(/ئ/g, 'ي');
    s = s.replace(/[\u064B-\u065F\u0670\u0640]/g, ''); // إزالة التشكيل والتطويل
    s = s.replace(/\s+/g, ' ').trim().toLowerCase();
    return s;
  },

  resolveCanonicalRep(rawName) {
    const clean = String(rawName || '').trim();
    if (!clean) return { key: '', display: '' };
    const useNorm = document.getElementById('combo-normalize-names')?.checked !== false;
    const base = this.normalizeArabicBase(clean);
    if (this.state.customAliases[base]) {
      const targetDisplay = this.state.customAliases[base];
      return { key: this.normalizeArabicBase(targetDisplay), display: targetDisplay };
    }
    if (useNorm) return { key: base, display: clean };
    return { key: clean.toLowerCase(), display: clean };
  },

  editDistance(a, b) {
    const m = a.length, n = b.length;
    if (!m) return n;
    if (!n) return m;
    const dp = Array.from({ length: m + 1 }, () => Array(n + 1).fill(0));
    for (let i = 0; i <= m; i++) dp[i][0] = i;
    for (let j = 0; j <= n; j++) dp[0][j] = j;
    for (let i = 1; i <= m; i++) {
      for (let j = 1; j <= n; j++) {
        dp[i][j] = Math.min(
          dp[i - 1][j] + 1,
          dp[i][j - 1] + 1,
          dp[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)
        );
      }
    }
    return dp[m][n];
  },

  detectSimilarRepPairs(hbRawNames, msRawNames) {
    const pairs = [];
    const seen = new Set();
    hbRawNames.forEach(a => {
      const na = this.normalizeArabicBase(a);
      if (!na) return;
      msRawNames.forEach(b => {
        const nb = this.normalizeArabicBase(b);
        if (!nb || na === nb) return;
        const alreadyMerged = (this.state.customAliases[na] && this.normalizeArabicBase(this.state.customAliases[na]) === nb)
          || (this.state.customAliases[nb] && this.normalizeArabicBase(this.state.customAliases[nb]) === na)
          || (this.state.customAliases[na] && this.state.customAliases[na] === this.state.customAliases[nb]);
        if (alreadyMerged) return;

        const key = `${na}||${nb}`;
        if (seen.has(key)) return;

        const tokA = na.split(' ');
        const tokB = nb.split(' ');
        const dist = this.editDistance(na, nb);
        const sameLast = tokA.length >= 2 && tokB.length >= 2 && tokA[tokA.length - 1] === tokB[tokB.length - 1];
        const firstClose = tokA[0] && tokB[0] && this.editDistance(tokA[0], tokB[0]) <= 1;
        const shareToken = tokA.some(t => t.length >= 3 && tokB.includes(t));

        if (dist <= 2 || (sameLast && firstClose) || (tokA.length === 1 && shareToken) || (tokB.length === 1 && shareToken)) {
          seen.add(key);
          pairs.push({ hbName: a, msName: b, dist, reason: dist <= 2 ? 'تشابه إملائي قريب' : 'اسم مشترك بين الشركتين' });
        }
      });
    });
    return pairs.slice(0, 12);
  },

  isTruthy(val) {
    if (val === true) return true;
    const s = String(val == null ? '' : val).trim().toLowerCase();
    return s === 'true' || s === '1' || s === '1.0' || s === 'yes';
  },

  getColVal(row, aliases) {
    const keys = Object.keys(row);
    for (const a of aliases) {
      const target = a.trim().toLowerCase();
      const found = keys.find(k => k.trim().toLowerCase() === target);
      if (found) return row[found];
    }
    return '';
  },

  parseNum(val) {
    if (val == null || val === '') return 0;
    const n = parseFloat(String(val).replace(/,/g, '').trim());
    return Number.isNaN(n) ? 0 : n;
  },

  safeFilename(name) {
    return String(name || 'report').replace(/[\\/:*?"<>|]/g, '_').replace(/\s+/g, '_').slice(0, 60);
  },

  uniqueExcelSheetName(usedSet, rawName) {
    let base = String(rawName || 'Sheet').replace(/[\\/?*[\]:]/g, '-').trim();
    if (!base) base = 'Sheet';
    base = base.slice(0, 31);
    let candidate = base;
    let i = 2;
    while (usedSet.has(candidate.toLowerCase())) {
      const suffix = `_${i}`;
      candidate = base.slice(0, 31 - suffix.length) + suffix;
      i++;
    }
    usedSet.add(candidate.toLowerCase());
    return candidate;
  },

  formatMoney(n) {
    const num = Number(n) || 0;
    return num.toLocaleString('en-US', { maximumFractionDigits: 2 });
  },

  switchSubtab(name) {
    this.state.activeSubtab = name;
    document.querySelectorAll('#combo-subtabs .subtab-btn').forEach(b => {
      b.classList.toggle('active', b.dataset.comboSubtab === name);
    });
    document.querySelectorAll('#view-combo-accounts .subtab-panel').forEach(p => {
      p.classList.toggle('active', p.id === `combo-subtab-${name}`);
    });
    if (name === 'delegate') this.renderDelegateDossier();
    if (name === 'duplicates') this.renderDuplicatesAudit();
    if (name === 'aliases') this.renderAliasesPanel();
  },

  // ==================== مزامنة التابات الحية ====================
  async refreshTabs(showFeedback = true) {
    const excludeHb = new Set(['باسورد', 'password', 'تباديل', 'نواقص']);
    const excludeMs = new Set(['باسورد', 'password', 'نواقص', 'account_exports', 'account_exports_data', 'تقرير التركيبات', 'الطلبات_الإضافية', 'sheet11']);
    try {
      const [hbTabs, msTabs] = await Promise.all([
        HB.Bridge.listSheets('install').catch(() => null),
        HB.Bridge.listSheets('mansharDis').catch(() => null)
      ]);
      if (hbTabs && hbTabs.length) HB.populateTabSelect('combo-hb-sheet', hbTabs, excludeHb);
      if (msTabs && msTabs.length) HB.populateTabSelect('combo-ms-sheet', msTabs, excludeMs);
      this.autoLabelPeriod();
      if (showFeedback) {
        HB.toast('تم تحديث تابات هوية بيتك (install) ومنشر (dis) لايف ✅', 'success');
      }
    } catch (e) {
      if (showFeedback) HB.toast('تعذّر تحديث التابات.', 'error');
    }
  },

  // ==================== جلب البيانات الحية وتشغيل الحساب الكامل ====================
  async runLiveAndCalculate(quiet = false) {
    const hbSheet = HB.getSelectValue('combo-hb-sheet', 'combo-hb-sheet-custom') || 'install';
    const msSheet = HB.getSelectValue('combo-ms-sheet', 'combo-ms-sheet-custom') || 'Sheet1';
    const includeDailyLight = document.getElementById('combo-include-daily-light')?.checked !== false;
    const includeFinance = document.getElementById('combo-fetch-finance')?.checked !== false;

    HB.setLoading('combo-loading', 'combo-loading-text', true, 'جاري سحب البيانات الحية من هوية بيتك ومنشر معاً (بالتوازي)...');
    try {
      const tasks = [];

      // 1. هوية بيتك (ملف محلي أو شيت حي)
      if (this.state.hbLocalFile) {
        tasks.push(Promise.resolve({ headers: this.state.hbLocalFile.headers, rows: this.state.hbLocalFile.rows, local: true, name: this.state.hbLocalFile.name }));
      } else {
        tasks.push(HB.Bridge.readSheet('install', hbSheet).then(d => {
          const obj = HB.matrixToObjects([d.headers, ...d.rows]);
          return { headers: obj.headers, rows: obj.rows, local: false, name: hbSheet };
        }));
      }

      // 2. إضاءة هوية بيتك من المصنع
      tasks.push(HB.Bridge.readLightOrders(includeDailyLight).catch(() => new Set()));

      // 3. منشر dis (ملف محلي أو شيت حي)
      if (this.state.msLocalFile) {
        tasks.push(Promise.resolve({ headers: this.state.msLocalFile.headers, rows: this.state.msLocalFile.rows, local: true, name: this.state.msLocalFile.name }));
      } else {
        tasks.push(HB.Bridge.readSheet('mansharDis', msSheet).then(d => {
          const obj = HB.matrixToObjects([d.headers, ...d.rows]);
          return { headers: obj.headers, rows: obj.rows, local: false, name: msSheet };
        }));
      }

      // 4. معلّقات مراجعة_المالية في منشر
      if (includeFinance) {
        tasks.push(HB.Bridge.readSheet('mansharInstallLog', 'مراجعة_المالية').then(d => {
          const obj = HB.matrixToObjects([d.headers, ...d.rows]);
          return obj.rows.filter(r => !this.isTruthy(r['تم من شهد'])).map(r => ({
            id: String(r['id'] || '').trim(),
            date: String(r['التاريخ'] || '').trim(),
            orderNumber: HB.cleanOrderNum(r['رقم_الطلب']),
            repRaw: String(r['المندوب'] || '').trim(),
            amount: this.parseNum(r['المبلغ']),
            payMethod: String(r['طريقة_الدفع'] || r['الطريقة'] || '').trim(),
            type: String(r['النوع'] || '').trim(),
            sortStatus: String(r['حالة_الفرز'] || '').trim(),
            factoryStatus: String(r['حالة_المصنع'] || '').trim()
          })).filter(r => r.repRaw || r.amount > 0);
        }).catch(() => []));
      } else {
        tasks.push(Promise.resolve([]));
      }

      const [hbRes, lightSet, msRes, finRows] = await Promise.all(tasks);

      this.state.hbHeaders = hbRes.headers;
      this.state.hbRawRows = hbRes.rows;
      this.state.hbSheetName = hbRes.name;
      this.state.lightSet = lightSet;

      this.state.msHeaders = msRes.headers;
      this.state.msRawRows = msRes.rows;
      this.state.msSheetName = msRes.name;
      this.state.financePendingRows = finRows;

      this.computeFromState();
      this.renderAll();

      // إظهار لوحة النتائج وتفعيل أزرار التحميل
      document.getElementById('combo-results')?.classList.remove('hidden');
      ['btn-combo-dl-excel', 'btn-combo-dl-pdf', 'btn-combo-dl-zip', 'btn-combo-print'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.disabled = !this.state.report.delegates.length;
      });

      const { totals, delegates } = this.state.report;
      const srcInfo = document.getElementById('combo-loaded-info');
      if (srcInfo) {
        srcInfo.innerHTML = `<div class="alert alert-success" style="margin-bottom:0;">
          <strong>تم التحميل والحساب لايف بنجاح:</strong>
          هوية بيتك <code>${HB.escapeHtml(hbRes.name)}</code> (${hbRes.rows.length} صف، إضاءة: ${lightSet.size})
          · منشر <code>${HB.escapeHtml(msRes.name)}</code> (${msRes.rows.length} صف)
          · معلّقات مراجعة_المالية: ${finRows.length} صف
          · آخر تحديث: <strong>${new Date().toTimeString().slice(0, 8)}</strong>
        </div>`;
      }

      if (!quiet) {
        HB.toast(`تم حساب ${delegates.length} مندوب بإجمالي مجمّع ${this.formatMoney(totals.combinedGrand)} ر.س ✅`, 'success', 4800);
      }
      return true;
    } catch (err) {
      console.error(err);
      HB.toast(err.message || 'تعذّر سحب البيانات أو الحساب.', 'error', 5000);
      return false;
    } finally {
      HB.setLoading('combo-loading', 'combo-loading-text', false);
    }
  },

  async runAllInOneCombo() {
    const ok = await this.runLiveAndCalculate(true);
    if (!ok || !this.state.report?.delegates?.length) return;
    HB.toast('جاري تجهيز الباقة الكاملة: Excel الشامل + PDF الشامل + ZIP لكل مندوب...', 'info', 4000);
    await this.downloadMasterExcel();
    await new Promise(r => setTimeout(r, 350));
    await this.downloadMasterPdf();
    await new Promise(r => setTimeout(r, 350));
    await this.downloadDelegatesPdfZip();
    HB.toast('تم استخراج الباقة الكومبو الكاملة بنجاح (3 ملفات) 🚀', 'success', 5500);
  },

  // ==================== محرك الحساب المزدوج وتلوين المكررات ====================
  assignDuplicateMeta(items) {
    // تجميع حسب order_number لاكتشاف كل طلب مكرر (نفس الدفعة أو دفعة مختلفة)
    const groups = {};
    items.forEach(it => {
      if (!it.orderNumber) return;
      if (!groups[it.orderNumber]) groups[it.orderNumber] = { count: 0, batches: new Set() };
      groups[it.orderNumber].count += 1;
      groups[it.orderNumber].batches.add(it.nOrder || '');
    });

    const colorMap = {};
    let colorIdx = 0;
    let dupGroupCount = 0;
    let dupRowCount = 0;
    let diffBatchOrderCount = 0;

    Object.keys(groups).forEach(ord => {
      const g = groups[ord];
      if (g.count > 1) {
        colorMap[ord] = this.DUP_PALETTE[colorIdx % this.DUP_PALETTE.length];
        colorIdx++;
        dupGroupCount++;
        dupRowCount += g.count;
        if (g.batches.size > 1) diffBatchOrderCount++;
      }
    });

    items.forEach(it => {
      const g = it.orderNumber ? groups[it.orderNumber] : null;
      if (g && g.count > 1) {
        it.dupCount = g.count;
        it.dupColor = colorMap[it.orderNumber];
        it.isDiffBatchDup = g.batches.size > 1;
        it.dupType = g.batches.size > 1 ? 'diff_batch' : 'same_batch';
        it.dupLabel = g.batches.size > 1
          ? `مكرر — دفعة مختلفة (${g.count})`
          : `مكرر — نفس الدفعة (${g.count})`;
      } else {
        it.dupCount = 1;
        it.dupColor = '';
        it.isDiffBatchDup = false;
        it.dupType = 'unique';
        it.dupLabel = 'فريد';
      }
    });

    return { dupGroupCount, dupRowCount, diffBatchOrderCount };
  },

  computeHawiya(limitDate, startDate, endDate, syncDone, includeNotDone) {
    const hdrs = this.state.hbHeaders;
    const colPName = hdrs[15] || 'Column 1';
    const lightSet = this.state.lightSet || new Set();

    // المرحلة 1: المزامنة حسب order_number (مطابق للـ Apps Script)
    const completedOrders = {};
    const parsed = this.state.hbRawRows.map(r => {
      const orderNumber = HB.cleanOrderNum(this.getColVal(r, ['order_number']));
      const isDone = this.isTruthy(this.getColVal(r, ['done']));
      const installDateObj = HB.parseFlexibleDate(this.getColVal(r, ['data_of_install', 'date_of_install']));
      const disDateObj = HB.parseFlexibleDate(this.getColVal(r, ['data_of_dis']));
      const personRaw = String(this.getColVal(r, ['person']) || '').trim();
      const nOrder = String(this.getColVal(r, ['n_order']) || '').trim();
      const qtyRaw = this.getColVal(r, ['amount', 'count']);
      const qtyParsed = parseInt(qtyRaw, 10);
      const qty = !Number.isNaN(qtyParsed) && qtyParsed >= 1 ? qtyParsed : 1;
      const address = String(this.getColVal(r, ['address']) || '').trim();
      const design = String(this.getColVal(r, ['design']) || '').trim();
      const type = String(this.getColVal(r, ['type']) || '').trim();
      const sheetCostRaw = this.getColVal(r, ['cost']);
      const hasSheetCost = String(sheetCostRaw ?? '').trim() !== '';
      const sheetCost = hasSheetCost ? this.parseNum(sheetCostRaw) : null;
      const colPVal = r[colPName] !== undefined ? r[colPName] : this.getColVal(r, ['is_lighting', 'اضاءة']);
      const colPTrue = this.isTruthy(colPVal);

      if (syncDone && isDone && orderNumber && !completedOrders[orderNumber]) {
        completedOrders[orderNumber] = { date: installDateObj, person: personRaw };
      }

      return {
        rowIndex: r.__rowIndex,
        orderNumber, isDone, installDateObj, disDateObj, personRaw, nOrder, qty,
        address, design, type, sheetCost, hasSheetCost, colPTrue
      };
    });

    // المرحلة 2: تطبيق المزامنة والفلترة الزمنية وحساب السعر والكميات بدقة
    const seenKeys = new Set();
    const rows = [];
    const notDoneRows = [];

    for (const item of parsed) {
      if (!item.orderNumber) continue;
      let { isDone, installDateObj, personRaw } = item;
      if (syncDone && completedOrders[item.orderNumber]) {
        isDone = true;
        if (completedOrders[item.orderNumber].date) installDateObj = completedOrders[item.orderNumber].date;
        if (completedOrders[item.orderNumber].person) personRaw = completedOrders[item.orderNumber].person;
      }

      if (!isDone) {
        if (includeNotDone && personRaw) {
          notDoneRows.push({
            company: 'hb',
            companyLabel: 'هوية بيتك',
            rowIndex: item.rowIndex,
            orderNumber: item.orderNumber,
            nOrder: item.nOrder,
            disDate: item.disDateObj ? HB.formatDateISO(item.disDateObj) : '',
            installDate: installDateObj ? HB.formatDateISO(installDateObj) : '',
            address: item.address,
            design: item.design,
            type: item.type,
            qty: item.qty,
            personRaw,
            calcCost: 0,
            sheetCost: item.sheetCost,
            costDiff: 0,
            done: false
          });
        }
        continue;
      }

      // فلترة اختيارية بنطاق تاريخ التركيب
      if (startDate && (!installDateObj || installDateObj < startDate)) continue;
      if (endDate && (!installDateObj || installDateObj > endDate)) continue;
      if (!personRaw) continue;

      const isAfterLimit = Boolean(installDateObj && installDateObj > limitDate);
      const isLight = (lightSet.has(item.orderNumber) || item.colPTrue) && isAfterLimit;
      const key = `${item.orderNumber}_${item.nOrder}`;
      const isRepeatSameBatch = seenKeys.has(key);

      let sn = 0, rn = 0, sl = 0, rl = 0, calcCost = 0, rateLabel = '', formula = '';
      if (!isRepeatSameBatch) {
        seenKeys.add(key);
        if (isLight) {
          sl = 1;
          rl = Math.max(0, item.qty - 1);
          calcCost = 25 + rl * 20;
          rateLabel = 'إضاءة (أول + إضافي)';
          formula = rl > 0 ? `25 + (${rl} × 20) = ${calcCost}` : `25 × 1 = 25`;
        } else {
          sn = 1;
          rn = Math.max(0, item.qty - 1);
          calcCost = 20 + rn * 10;
          rateLabel = 'عادي (أول + إضافي)';
          formula = rn > 0 ? `20 + (${rn} × 10) = ${calcCost}` : `20 × 1 = 20`;
        }
      } else {
        if (isLight) {
          rl = item.qty;
          calcCost = rl * 20;
          rateLabel = 'إضاءة (مكرر)';
          formula = `${rl} × 20 = ${calcCost}`;
        } else {
          rn = item.qty;
          calcCost = rn * 10;
          rateLabel = 'عادي (مكرر)';
          formula = `${rn} × 10 = ${calcCost}`;
        }
      }

      const costDiff = item.hasSheetCost ? Number((calcCost - item.sheetCost).toFixed(2)) : 0;

      rows.push({
        company: 'hb',
        companyLabel: 'هوية بيتك',
        rowIndex: item.rowIndex,
        orderNumber: item.orderNumber,
        nOrder: item.nOrder,
        disDate: item.disDateObj ? HB.formatDateISO(item.disDateObj) : '',
        installDate: installDateObj ? HB.formatDateISO(installDateObj) : '',
        address: item.address,
        design: item.design,
        type: item.type,
        qty: item.qty,
        personRaw,
        isLight,
        rateLabel,
        formula,
        sn, rn, sl, rl,
        calcCost,
        sheetCost: item.sheetCost,
        hasSheetCost: item.hasSheetCost,
        costDiff,
        hasMismatch: item.hasSheetCost && Math.abs(costDiff) > 0.01,
        done: true
      });
    }

    const dupStats = this.assignDuplicateMeta(rows);
    const mismatchCount = rows.filter(r => r.hasMismatch).length;
    return { rows, notDoneRows, dupStats, mismatchCount };
  },

  computeManshar(limitDate, startDate, endDate, syncDone, includeNotDone) {
    const completedOrders = {};
    const parsed = this.state.msRawRows.map(r => {
      const orderNumber = HB.cleanOrderNum(this.getColVal(r, ['order_number', 'رقم الطلب']));
      const isDone = this.isTruthy(this.getColVal(r, ['done']));
      const installDateObj = HB.parseFlexibleDate(this.getColVal(r, ['data_of_install', 'date_of_install']));
      const disDateObj = HB.parseFlexibleDate(this.getColVal(r, ['data_of_dis']));
      const personRaw = String(this.getColVal(r, ['person', 'المندوب']) || '').trim();
      const nOrder = String(this.getColVal(r, ['n_order']) || '').trim();
      const qtyRaw = this.getColVal(r, ['amount', 'count', 'الكمية']);
      const qtyParsed = parseInt(qtyRaw, 10);
      const qty = !Number.isNaN(qtyParsed) && qtyParsed >= 1 ? qtyParsed : 1;
      const address = String(this.getColVal(r, ['address']) || '').trim();
      const design = String(this.getColVal(r, ['design']) || '').trim();
      const type = String(this.getColVal(r, ['type']) || '').trim();
      const payMethod = String(this.getColVal(r, ['pay_method']) || '').trim();
      const doneMoney = this.isTruthy(this.getColVal(r, ['done_money']));
      const sheetCostRaw = this.getColVal(r, ['cost']);
      const hasSheetCost = String(sheetCostRaw ?? '').trim() !== '';
      const sheetCost = hasSheetCost ? this.parseNum(sheetCostRaw) : null;

      if (syncDone && isDone && orderNumber && !completedOrders[orderNumber]) {
        completedOrders[orderNumber] = { date: installDateObj, person: personRaw };
      }

      return {
        rowIndex: r.__rowIndex,
        orderNumber, isDone, installDateObj, disDateObj, personRaw, nOrder, qty,
        address, design, type, payMethod, doneMoney, sheetCost, hasSheetCost
      };
    });

    const seenKeys = new Set();
    const rows = [];
    const notDoneRows = [];

    for (const item of parsed) {
      if (!item.orderNumber) continue;
      let { isDone, installDateObj, personRaw } = item;
      if (syncDone && completedOrders[item.orderNumber]) {
        isDone = true;
        if (completedOrders[item.orderNumber].date) installDateObj = completedOrders[item.orderNumber].date;
        if (completedOrders[item.orderNumber].person) personRaw = completedOrders[item.orderNumber].person;
      }

      if (!isDone) {
        if (includeNotDone && personRaw) {
          notDoneRows.push({
            company: 'ms',
            companyLabel: 'منشر',
            rowIndex: item.rowIndex,
            orderNumber: item.orderNumber,
            nOrder: item.nOrder,
            disDate: item.disDateObj ? HB.formatDateISO(item.disDateObj) : '',
            installDate: installDateObj ? HB.formatDateISO(installDateObj) : '',
            address: item.address,
            design: item.design,
            type: item.type,
            qty: item.qty,
            payMethod: item.payMethod,
            doneMoney: item.doneMoney,
            personRaw,
            calcCost: 0,
            sheetCost: item.sheetCost,
            costDiff: 0,
            done: false
          });
        }
        continue;
      }

      if (startDate && (!installDateObj || installDateObj < startDate)) continue;
      if (endDate && (!installDateObj || installDateObj > endDate)) continue;
      if (!personRaw) continue;

      const dLower = item.design.toLowerCase();
      const isSandooq = dLower.includes('2') || dLower.includes('صندوق') || dLower.includes('ذكي');
      const isHadidi = !isSandooq;
      const designLabel = isSandooq ? 'صندوق (الذكي)' : 'حديدي (المطور)';
      const isAfterLimit = Boolean(installDateObj && installDateObj > limitDate);
      const key = `${item.orderNumber}_${item.nOrder}`;
      const isRepeatSameBatch = seenKeys.has(key);

      let hFirst = 0, hRep = 0, sandooq = 0, oldCnt = 0, calcCost = 0, rateLabel = '', formula = '';
      if (!isAfterLimit) {
        oldCnt = item.qty;
        calcCost = oldCnt * 20;
        seenKeys.add(key);
        rateLabel = 'قبل تاريخ التعديل (20)';
        formula = `${oldCnt} × 20 = ${calcCost}`;
      } else if (!isRepeatSameBatch) {
        seenKeys.add(key);
        if (isHadidi) {
          hFirst = 1;
          hRep = Math.max(0, item.qty - 1);
          calcCost = 30 + hRep * 20;
          rateLabel = 'حديدي (أساسي + مكرر)';
          formula = hRep > 0 ? `30 + (${hRep} × 20) = ${calcCost}` : `30 × 1 = 30`;
        } else {
          sandooq = item.qty;
          calcCost = sandooq * 20;
          rateLabel = 'صندوق (20)';
          formula = `${sandooq} × 20 = ${calcCost}`;
        }
      } else {
        if (isHadidi) {
          hRep = item.qty;
          calcCost = hRep * 20;
          rateLabel = 'حديدي (مكرر 20)';
          formula = `${hRep} × 20 = ${calcCost}`;
        } else {
          sandooq = item.qty;
          calcCost = sandooq * 20;
          rateLabel = 'صندوق (مكرر 20)';
          formula = `${sandooq} × 20 = ${calcCost}`;
        }
      }

      const costDiff = item.hasSheetCost ? Number((calcCost - item.sheetCost).toFixed(2)) : 0;

      rows.push({
        company: 'ms',
        companyLabel: 'منشر',
        rowIndex: item.rowIndex,
        orderNumber: item.orderNumber,
        nOrder: item.nOrder,
        disDate: item.disDateObj ? HB.formatDateISO(item.disDateObj) : '',
        installDate: installDateObj ? HB.formatDateISO(installDateObj) : '',
        address: item.address,
        design: item.design,
        designLabel,
        type: item.type,
        payMethod: item.payMethod,
        doneMoney: item.doneMoney,
        qty: item.qty,
        personRaw,
        rateLabel,
        formula,
        hFirst, hRep, sandooq, oldCnt,
        calcCost,
        sheetCost: item.sheetCost,
        hasSheetCost: item.hasSheetCost,
        costDiff,
        hasMismatch: item.hasSheetCost && Math.abs(costDiff) > 0.01,
        done: true
      });
    }

    const dupStats = this.assignDuplicateMeta(rows);
    const mismatchCount = rows.filter(r => r.hasMismatch).length;
    return { rows, notDoneRows, dupStats, mismatchCount };
  },

  computeFromState() {
    const limitStr = document.getElementById('combo-limit-date')?.value || '2026-07-20';
    const limitDate = new Date(`${limitStr}T00:00:00`);
    const startStr = document.getElementById('combo-date-start')?.value || '';
    const endStr = document.getElementById('combo-date-end')?.value || '';
    const startDate = startStr ? new Date(`${startStr}T00:00:00`) : null;
    const endDate = endStr ? new Date(`${endStr}T23:59:59`) : null;
    const syncDone = document.getElementById('combo-sync-done')?.checked !== false;
    const includeNotDone = document.getElementById('combo-include-not-done')?.checked === true;
    const deductFinance = document.getElementById('combo-deduct-finance')?.checked === true;
    const periodLabel = document.getElementById('combo-period-label')?.value.trim() || `فترة ${HB.todayISO()}`;

    const hb = this.computeHawiya(limitDate, startDate, endDate, syncDone, includeNotDone);
    const ms = this.computeManshar(limitDate, startDate, endDate, syncDone, includeNotDone);

    // اكتشاف الأسماء المتشابهة لاقتراح ربطها يدوياً للمستخدمة
    const hbRawNames = [...new Set(hb.rows.map(r => r.personRaw))];
    const msRawNames = [...new Set(ms.rows.map(r => r.personRaw))];
    this.state.suggestedPairs = this.detectSimilarRepPairs(hbRawNames, msRawNames);

    // تجميع كل مندوب عبر الشركتين
    const map = {};
    const ensure = (rawName) => {
      const { key, display } = this.resolveCanonicalRep(rawName);
      if (!key) return null;
      if (!map[key]) {
        map[key] = {
          key,
          name: display,
          hbRawNames: new Set(),
          msRawNames: new Set(),
          hb: { rows: [], notDoneRows: [], sn: 0, rn: 0, sl: 0, rl: 0, snTot: 0, rnTot: 0, slTot: 0, rlTot: 0, qty: 0, total: 0, sheetTotal: 0, dupRows: 0, mismatches: 0, activeDays: new Set() },
          ms: { rows: [], notDoneRows: [], hFirst: 0, hRep: 0, sandooq: 0, oldCnt: 0, hFirstTot: 0, hRepTot: 0, sandooqTot: 0, oldTot: 0, qty: 0, total: 0, sheetTotal: 0, dupRows: 0, mismatches: 0, activeDays: new Set() },
          financeRows: [],
          financePendingAmt: 0,
          financePendingCnt: 0,
          financeDeductionApplied: 0,
          combinedGross: 0,
          combinedNet: 0,
          totalQty: 0,
          totalRows: 0,
          totalDupRows: 0,
          totalMismatches: 0
        };
      }
      return map[key];
    };

    hb.rows.forEach(r => {
      const d = ensure(r.personRaw);
      if (!d) return;
      d.hbRawNames.add(r.personRaw);
      d.hb.rows.push(r);
      d.hb.sn += r.sn; d.hb.rn += r.rn; d.hb.sl += r.sl; d.hb.rl += r.rl;
      d.hb.qty += r.qty;
      d.hb.total += r.calcCost;
      if (r.hasSheetCost) d.hb.sheetTotal += r.sheetCost;
      if (r.dupCount > 1) d.hb.dupRows += 1;
      if (r.hasMismatch) d.hb.mismatches += 1;
      if (r.installDate) d.hb.activeDays.add(r.installDate);
    });
    hb.notDoneRows.forEach(r => {
      const d = ensure(r.personRaw);
      if (d) d.hb.notDoneRows.push(r);
    });

    ms.rows.forEach(r => {
      const d = ensure(r.personRaw);
      if (!d) return;
      d.msRawNames.add(r.personRaw);
      d.ms.rows.push(r);
      d.ms.hFirst += r.hFirst; d.ms.hRep += r.hRep; d.ms.sandooq += r.sandooq; d.ms.oldCnt += r.oldCnt;
      d.ms.qty += r.qty;
      d.ms.total += r.calcCost;
      if (r.hasSheetCost) d.ms.sheetTotal += r.sheetCost;
      if (r.dupCount > 1) d.ms.dupRows += 1;
      if (r.hasMismatch) d.ms.mismatches += 1;
      if (r.installDate) d.ms.activeDays.add(r.installDate);
    });
    ms.notDoneRows.forEach(r => {
      const d = ensure(r.personRaw);
      if (d) d.ms.notDoneRows.push(r);
    });

    // ربط معلّقات مراجعة_المالية بكل مندوب (دون إضافتها كمندوب جديد إن لم يكن لديه تركيبات إلا لو وُجد)
    this.state.financePendingRows.forEach(fr => {
      const { key } = this.resolveCanonicalRep(fr.repRaw);
      if (!key || !map[key]) return;
      map[key].financeRows.push(fr);
      map[key].financePendingAmt += fr.amount;
      map[key].financePendingCnt += 1;
    });

    const delegates = Object.values(map).map(d => {
      d.hb.snTot = d.hb.sn * 20;
      d.hb.rnTot = d.hb.rn * 10;
      d.hb.slTot = d.hb.sl * 25;
      d.hb.rlTot = d.hb.rl * 20;
      d.hb.total = d.hb.snTot + d.hb.rnTot + d.hb.slTot + d.hb.rlTot;

      d.ms.hFirstTot = d.ms.hFirst * 30;
      d.ms.hRepTot = d.ms.hRep * 20;
      d.ms.sandooqTot = d.ms.sandooq * 20;
      d.ms.oldTot = d.ms.oldCnt * 20;
      d.ms.total = d.ms.hFirstTot + d.ms.hRepTot + d.ms.sandooqTot + d.ms.oldTot;

      // ترتيب الطلبات داخل كل شركة بالتاريخ ثم رقم الطلب لتتجمع المكررات بجانب بعض
      const sortRows = (arr) => arr.sort((a, b) => {
        const da = a.installDate || '9999-99-99';
        const db = b.installDate || '9999-99-99';
        if (da !== db) return da.localeCompare(db);
        return a.orderNumber.localeCompare(b.orderNumber);
      });
      sortRows(d.hb.rows);
      sortRows(d.ms.rows);

      d.hbRawList = [...d.hbRawNames];
      d.msRawList = [...d.msRawNames];
      d.inBoth = d.hb.rows.length > 0 && d.ms.rows.length > 0;
      d.combinedGross = d.hb.total + d.ms.total;
      d.financeDeductionApplied = deductFinance ? d.financePendingAmt : 0;
      d.combinedNet = d.combinedGross - d.financeDeductionApplied;
      d.totalQty = d.hb.qty + d.ms.qty;
      d.totalRows = d.hb.rows.length + d.ms.rows.length;
      d.totalDupRows = d.hb.dupRows + d.ms.dupRows;
      d.totalMismatches = d.hb.mismatches + d.ms.mismatches;
      d.hbSheetDiff = d.hb.rows.filter(r => r.hasSheetCost).reduce((s, r) => s + r.costDiff, 0);
      d.msSheetDiff = d.ms.rows.filter(r => r.hasSheetCost).reduce((s, r) => s + r.costDiff, 0);
      return d;
    }).filter(d => d.totalRows > 0 || d.hb.notDoneRows.length > 0 || d.ms.notDoneRows.length > 0)
      .sort((a, b) => b.combinedGross - a.combinedGross);

    const totals = delegates.reduce((t, d) => {
      t.hbRows += d.hb.rows.length;
      t.hbQty += d.hb.qty;
      t.hbSn += d.hb.sn; t.hbSnTot += d.hb.snTot;
      t.hbRn += d.hb.rn; t.hbRnTot += d.hb.rnTot;
      t.hbSl += d.hb.sl; t.hbSlTot += d.hb.slTot;
      t.hbRl += d.hb.rl; t.hbRlTot += d.hb.rlTot;
      t.hbGrand += d.hb.total;

      t.msRows += d.ms.rows.length;
      t.msQty += d.ms.qty;
      t.msHFirst += d.ms.hFirst; t.msHFirstTot += d.ms.hFirstTot;
      t.msHRep += d.ms.hRep; t.msHRepTot += d.ms.hRepTot;
      t.msSandooq += d.ms.sandooq; t.msSandooqTot += d.ms.sandooqTot;
      t.msOld += d.ms.oldCnt; t.msOldTot += d.ms.oldTot;
      t.msGrand += d.ms.total;

      t.combinedGrand += d.combinedGross;
      t.combinedNet += d.combinedNet;
      t.financeMatchedAmt += d.financePendingAmt;
      t.financeMatchedCnt += d.financePendingCnt;
      t.deductionApplied += d.financeDeductionApplied;
      t.dupRows += d.totalDupRows;
      t.mismatches += d.totalMismatches;
      if (d.inBoth) t.inBothCount += 1;
      return t;
    }, {
      hbRows: 0, hbQty: 0, hbSn: 0, hbSnTot: 0, hbRn: 0, hbRnTot: 0, hbSl: 0, hbSlTot: 0, hbRl: 0, hbRlTot: 0, hbGrand: 0,
      msRows: 0, msQty: 0, msHFirst: 0, msHFirstTot: 0, msHRep: 0, msHRepTot: 0, msSandooq: 0, msSandooqTot: 0, msOld: 0, msOldTot: 0, msGrand: 0,
      combinedGrand: 0, combinedNet: 0, financeMatchedAmt: 0, financeMatchedCnt: 0, deductionApplied: 0, dupRows: 0, mismatches: 0, inBothCount: 0
    });

    const financeAllAmt = this.state.financePendingRows.reduce((s, r) => s + r.amount, 0);

    this.state.report = {
      generatedAt: new Date(),
      periodLabel,
      limitDateStr: limitStr,
      startDateStr: startStr,
      endDateStr: endStr,
      hbSheetName: this.state.hbSheetName,
      msSheetName: this.state.msSheetName,
      deductFinance,
      includeNotDone,
      hb,
      ms,
      delegates,
      totals,
      financePendingRows: this.state.financePendingRows,
      financeAllAmt
    };

    if (!this.state.selectedRepKey || !delegates.some(d => d.key === this.state.selectedRepKey)) {
      this.state.selectedRepKey = delegates[0]?.key || null;
    }
  },

  // ==================== العرض التفاعلي داخل الصفحة ====================
  renderAll() {
    const rep = this.state.report;
    if (!rep) return;

    const finUnmatched = Math.max(0, rep.financeAllAmt - rep.totals.financeMatchedAmt);
    const kpis = [
      { label: 'إجمالي هوية بيتك', value: `${this.formatMoney(rep.totals.hbGrand)} ر.س`, variant: 'navy' },
      { label: 'إجمالي منشر', value: `${this.formatMoney(rep.totals.msGrand)} ر.س`, variant: 'espresso' },
      { label: rep.deductFinance ? 'الإجمالي قبل الخصم' : 'الإجمالي الكلي للشركتين', value: `${this.formatMoney(rep.totals.combinedGrand)} ر.س`, variant: 'gold' },
      { label: 'المناديب (مشتركين)', value: `${rep.delegates.length} (${rep.totals.inBothCount})`, variant: 'success' },
      { label: 'صفوف مكررة', value: `${rep.totals.dupRows}`, variant: rep.totals.dupRows ? 'warning' : 'success' },
      { label: 'فروقات الشيت', value: `${rep.totals.mismatches}`, variant: rep.totals.mismatches ? 'danger' : 'success' },
      { label: finUnmatched > 0 ? 'معلّق (مطابق / الكل)' : 'معلّق مراجعة_المالية', value: finUnmatched > 0 ? `${this.formatMoney(rep.totals.financeMatchedAmt)} / ${this.formatMoney(rep.financeAllAmt)}` : `${this.formatMoney(rep.financeAllAmt)} ر.س`, variant: rep.financeAllAmt ? 'warning' : 'success' }
    ];
    if (rep.deductFinance) {
      kpis.splice(3, 0, { label: 'الصافي بعد خصم المعلّقات', value: `${this.formatMoney(rep.totals.combinedNet)} ر.س`, variant: 'success' });
    }
    HB.renderKpis('combo-kpis', kpis);

    // تعبئة قائمة اختيار المندوب
    const repSel = document.getElementById('combo-rep-select');
    if (repSel) {
      repSel.innerHTML = rep.delegates.map(d => {
        const tag = d.inBoth ? '⇄ الشركتين' : (d.hb.rows.length ? 'هوية بيتك' : 'منشر');
        return `<option value="${HB.escapeHtml(d.key)}">${HB.escapeHtml(d.name)} — ${tag} (${this.formatMoney(d.combinedGross)} ر.س)</option>`;
      }).join('');
      if (this.state.selectedRepKey) repSel.value = this.state.selectedRepKey;
    }

    this.renderOverviewTable();
    this.renderDelegateDossier();
    this.renderDuplicatesAudit();
    this.renderAliasesPanel();
  },

  getFilteredDelegates() {
    const rep = this.state.report;
    if (!rep) return [];
    const q = (document.getElementById('combo-search')?.value || '').trim().toLowerCase();
    const f = this.state.filter;

    let list = rep.delegates.filter(d => {
      if (f === 'both' && !d.inBoth) return false;
      if (f === 'hb' && !(d.hb.rows.length > 0 && d.ms.rows.length === 0)) return false;
      if (f === 'ms' && !(d.ms.rows.length > 0 && d.hb.rows.length === 0)) return false;
      if (f === 'dups' && d.totalDupRows === 0) return false;
      if (f === 'mismatch' && d.totalMismatches === 0) return false;
      if (q) {
        const hay = `${d.name} ${d.hbRawList.join(' ')} ${d.msRawList.join(' ')}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    const s = this.state.sortBy;
    list = [...list].sort((a, b) => {
      if (s === 'hb') return b.hb.total - a.hb.total;
      if (s === 'ms') return b.ms.total - a.ms.total;
      if (s === 'qty') return b.totalQty - a.totalQty;
      if (s === 'name') return a.name.localeCompare(b.name, 'ar');
      return b.combinedGross - a.combinedGross;
    });
    return list;
  },

  renderOverviewTable() {
    const tbl = document.getElementById('combo-overview-table');
    if (!tbl || !this.state.report) return;
    const rows = this.getFilteredDelegates();
    const rep = this.state.report;

    const cols = [
      {
        label: 'المندوب',
        render: d => {
          const badges = [];
          if (d.inBoth) badges.push('<span class="badge badge-gold">⇄ الشركتين</span>');
          else if (d.hb.rows.length) badges.push('<span class="badge badge-hb">هوية بيتك</span>');
          else badges.push('<span class="badge badge-ms">منشر</span>');
          const rawDiff = [...new Set([...d.hbRawList, ...d.msRawList])];
          const sub = rawDiff.length > 1 ? `<div style="font-size:11px;color:var(--text-muted);margin-top:2px;">مدمج: ${HB.escapeHtml(rawDiff.join(' + '))}</div>` : '';
          return `<strong>${HB.escapeHtml(d.name)}</strong> ${badges.join(' ')}${sub}`;
        }
      },
      { label: 'هوية عادي', render: d => d.hb.rows.length ? `${d.hb.sn}/${d.hb.rn}` : '—' },
      { label: 'هوية إضاءة', render: d => d.hb.rows.length ? `${d.hb.sl}/${d.hb.rl}` : '—' },
      { label: 'إجمالي هوية', render: d => d.hb.rows.length ? `<strong style="color:#1C2B45;">${this.formatMoney(d.hb.total)}</strong><div style="font-size:10.5px;color:var(--text-muted);">${d.hb.qty} ق</div>` : '—' },
      { label: 'منشر حديدي', render: d => d.ms.rows.length ? `${d.ms.hFirst}/${d.ms.hRep}` : '—' },
      { label: 'صندوق/قديم', render: d => d.ms.rows.length ? `${d.ms.sandooq}/${d.ms.oldCnt}` : '—' },
      { label: 'إجمالي منشر', render: d => d.ms.rows.length ? `<strong style="color:#3D2314;">${this.formatMoney(d.ms.total)}</strong><div style="font-size:10.5px;color:var(--text-muted);">${d.ms.qty} ق</div>` : '—' },
      {
        label: rep.deductFinance ? 'قبل الخصم' : 'المجمّع',
        render: d => `<strong style="font-size:13px;color:var(--gold-text);">${this.formatMoney(d.combinedGross)}</strong>`
      },
      {
        label: rep.deductFinance ? 'مخصوم' : 'معلّق مالية',
        render: d => d.financePendingAmt > 0
          ? `<span class="badge badge-warning">${this.formatMoney(d.financePendingAmt)} (${d.financePendingCnt})</span>`
          : '—'
      }
    ];
    if (rep.deductFinance) {
      cols.push({
        label: 'الصافي',
        render: d => `<strong style="color:var(--success);font-size:13px;">${this.formatMoney(d.combinedNet)}</strong>`
      });
    }
    cols.push(
      {
        label: 'مكرر/فرق',
        render: d => {
          const parts = [];
          if (d.totalDupRows) parts.push(`<span class="badge badge-warning">${d.totalDupRows}</span>`);
          if (d.totalMismatches) parts.push(`<span class="badge badge-danger">${d.totalMismatches}</span>`);
          return parts.length ? parts.join(' ') : '<span class="badge badge-success">✓</span>';
        }
      },
      {
        label: 'الكشف',
        render: d => `<button type="button" class="btn btn-secondary btn-sm" data-open-rep="${HB.escapeHtml(d.key)}">تفاصيل ←</button>`
      }
    );

    const t = rep.totals;
    const sumRow = rows.reduce((acc, d) => {
      acc.hbGrand += d.hb.total; acc.msGrand += d.ms.total;
      acc.combined += d.combinedGross; acc.fin += d.financePendingAmt;
      acc.net += d.combinedNet; acc.dups += d.totalDupRows; acc.mis += d.totalMismatches;
      return acc;
    }, { hbGrand: 0, msGrand: 0, combined: 0, fin: 0, net: 0, dups: 0, mis: 0 });

    const totalRowHtml = `<tr style="background:#FAF4EA;color:#1C2B45;font-weight:800;">
      <td>الإجمالي (${rows.length} مندوب)</td>
      <td>${t.hbSn}/${t.hbRn}</td>
      <td>${t.hbSl}/${t.hbRl}</td>
      <td>${this.formatMoney(sumRow.hbGrand)} ر.س</td>
      <td>${t.msHFirst}/${t.msHRep}</td>
      <td>${t.msSandooq}/${t.msOld}</td>
      <td>${this.formatMoney(sumRow.msGrand)} ر.س</td>
      <td style="color:#856125;font-size:14.5px;">${this.formatMoney(sumRow.combined)} ر.س</td>
      <td>${sumRow.fin ? `${this.formatMoney(sumRow.fin)} ر.س` : '—'}</td>
      ${rep.deductFinance ? `<td style="color:#0F6E56;font-size:14.5px;">${this.formatMoney(sumRow.net)} ر.س</td>` : ''}
      <td>${sumRow.dups} / ${sumRow.mis}</td>
      <td></td>
    </tr>`;

    HB.renderTable(tbl, cols, rows, { totalRowHtml, maxRows: 1000 });

    tbl.querySelectorAll('[data-open-rep]').forEach(btn => {
      btn.addEventListener('click', () => {
        this.state.selectedRepKey = btn.dataset.openRep;
        const sel = document.getElementById('combo-rep-select');
        if (sel) sel.value = this.state.selectedRepKey;
        this.switchSubtab('delegate');
      });
    });
  },

  stepDelegate(delta) {
    const rep = this.state.report;
    if (!rep || !rep.delegates.length) return;
    const idx = rep.delegates.findIndex(d => d.key === this.state.selectedRepKey);
    const nextIdx = (idx + delta + rep.delegates.length) % rep.delegates.length;
    this.state.selectedRepKey = rep.delegates[nextIdx].key;
    const sel = document.getElementById('combo-rep-select');
    if (sel) sel.value = this.state.selectedRepKey;
    this.renderDelegateDossier();
  },

  getSelectedDelegate() {
    const rep = this.state.report;
    if (!rep || !rep.delegates.length) return null;
    return rep.delegates.find(d => d.key === this.state.selectedRepKey) || rep.delegates[0];
  },

  renderDelegateDossier() {
    const container = document.getElementById('combo-delegate-dossier');
    if (!container) return;
    const d = this.getSelectedDelegate();
    const rep = this.state.report;
    if (!d || !rep) {
      container.innerHTML = '<div class="alert alert-info">لا توجد بيانات مندوب للعرض.</div>';
      return;
    }

    const hbRowsHtml = d.hb.rows.map((r, i) => `
      <tr style="${r.dupColor ? `background:${r.dupColor};` : ''}" class="${r.isDiffBatchDup ? 'row-dup-diff-batch' : ''}">
        <td>${i + 1}</td>
        <td style="font-weight:700;direction:ltr;">${HB.escapeHtml(r.orderNumber)}</td>
        <td>${HB.escapeHtml(r.nOrder)}</td>
        <td>${HB.escapeHtml(r.installDate)}</td>
        <td style="text-align:right;max-width:210px;">${HB.escapeHtml(r.address)}</td>
        <td>${HB.escapeHtml(r.design || '—')} ${r.type ? `/ ${HB.escapeHtml(r.type)}` : ''}</td>
        <td><strong>${r.qty}</strong></td>
        <td>${r.isLight ? '<span class="badge badge-success">إضاءة</span>' : '<span class="badge badge-gray">عادي</span>'} ${HB.escapeHtml(r.rateLabel)}</td>
        <td>${r.dupCount > 1 ? `<span class="badge badge-warning">${HB.escapeHtml(r.dupLabel)}</span>` : 'فريد'}</td>
        <td style="direction:ltr;font-size:11.5px;">${HB.escapeHtml(r.formula)}</td>
        <td><strong>${this.formatMoney(r.calcCost)}</strong></td>
        <td>${r.hasSheetCost ? this.formatMoney(r.sheetCost) : '—'}</td>
        <td>${r.hasMismatch ? `<span class="badge badge-danger">${r.costDiff > 0 ? '+' : ''}${this.formatMoney(r.costDiff)}</span>` : (r.hasSheetCost ? '✓' : '—')}</td>
      </tr>
    `).join('');

    const msRowsHtml = d.ms.rows.map((r, i) => `
      <tr style="${r.dupColor ? `background:${r.dupColor};` : ''}" class="${r.isDiffBatchDup ? 'row-dup-diff-batch' : ''}">
        <td>${i + 1}</td>
        <td style="font-weight:700;direction:ltr;">${HB.escapeHtml(r.orderNumber)}</td>
        <td>${HB.escapeHtml(r.nOrder)}</td>
        <td>${HB.escapeHtml(r.installDate)}</td>
        <td style="text-align:right;max-width:210px;">${HB.escapeHtml(r.address)}</td>
        <td>${HB.escapeHtml(r.designLabel)} ${r.type ? `/ ${HB.escapeHtml(r.type)}` : ''}</td>
        <td><strong>${r.qty}</strong></td>
        <td>${HB.escapeHtml(r.rateLabel)} ${r.payMethod ? `<div style="font-size:10px;color:#8c5627;">${HB.escapeHtml(r.payMethod)}</div>` : ''}</td>
        <td>${r.dupCount > 1 ? `<span class="badge badge-warning">${HB.escapeHtml(r.dupLabel)}</span>` : 'فريد'}</td>
        <td style="direction:ltr;font-size:11.5px;">${HB.escapeHtml(r.formula)}</td>
        <td><strong>${this.formatMoney(r.calcCost)}</strong></td>
        <td>${r.hasSheetCost ? this.formatMoney(r.sheetCost) : '—'}</td>
        <td>${r.hasMismatch ? `<span class="badge badge-danger">${r.costDiff > 0 ? '+' : ''}${this.formatMoney(r.costDiff)}</span>` : (r.hasSheetCost ? '✓' : '—')}</td>
      </tr>
    `).join('');

    const finHtml = d.financeRows.length ? `
      <div class="combo-section-card" style="border-color:#F59E0B;">
        <div class="combo-section-head" style="background:#FEF3C7;color:#92400E;">
          <strong>معلّقات مراجعة_المالية — منشر (تم من شهد = FALSE)</strong>
          <span>${d.financePendingCnt} عملية · ${this.formatMoney(d.financePendingAmt)} ر.س ${rep.deductFinance ? '(مخصومة من الصافي)' : '(للمعاينة فقط — غير مخصومة)'}</span>
        </div>
        <div class="table-wrap">
          <table class="data-table">
            <thead><tr><th>id</th><th>التاريخ</th><th>رقم الطلب</th><th>النوع</th><th>طريقة الدفع</th><th>المبلغ (ر.س)</th></tr></thead>
            <tbody>
              ${d.financeRows.map(fr => `<tr>
                <td>${HB.escapeHtml(fr.id)}</td>
                <td>${HB.escapeHtml(fr.date)}</td>
                <td>${HB.escapeHtml(fr.orderNumber)}</td>
                <td>${HB.escapeHtml(fr.type)}</td>
                <td>${HB.escapeHtml(fr.payMethod)}</td>
                <td><strong style="color:#B42318;">${this.formatMoney(fr.amount)} ر.س</strong></td>
              </tr>`).join('')}
            </tbody>
          </table>
        </div>
      </div>` : '';

    container.innerHTML = `
      <div class="dossier-hero">
        <div>
          <h3>${HB.escapeHtml(d.name)}</h3>
          <div style="font-size:13px;opacity:0.9;">
            الفترة: <strong>${HB.escapeHtml(rep.periodLabel)}</strong>
            ${d.hbRawList.length > 1 || d.msRawList.length > 1 ? ` · الأسماء في الشيتات: ${HB.escapeHtml([...new Set([...d.hbRawList, ...d.msRawList])].join(' | '))}` : ''}
          </div>
        </div>
        <div class="dossier-grand-box">
          <span>${rep.deductFinance ? 'الصافي المستحق (الشركتين)' : 'الإجمالي المجمّع (الشركتين)'}</span>
          <strong>${this.formatMoney(rep.deductFinance ? d.combinedNet : d.combinedGross)} ر.س</strong>
          ${rep.deductFinance && d.financeDeductionApplied > 0 ? `<small>قبل الخصم: ${this.formatMoney(d.combinedGross)} — خصم: ${this.formatMoney(d.financeDeductionApplied)}</small>` : `<small>${d.totalRows} صف منجز · ${d.totalQty} قطعة · ${d.totalDupRows} صف مكرر</small>`}
        </div>
      </div>

      <div class="combo-split-summary">
        <div class="combo-mini-card hb-card">
          <h4>ملخص هوية بيتك <span>${this.formatMoney(d.hb.total)} ر.س</span></h4>
          ${d.hb.rows.length ? `
          <table class="mini-stat-table">
            <thead><tr><th>البند</th><th>السعر</th><th>العدد</th><th>الإجمالي</th></tr></thead>
            <tbody>
              <tr><td>عادي (فردي)</td><td>20</td><td>${d.hb.sn}</td><td>${this.formatMoney(d.hb.snTot)}</td></tr>
              <tr><td>عادي (مكرر)</td><td>10</td><td>${d.hb.rn}</td><td>${this.formatMoney(d.hb.rnTot)}</td></tr>
              <tr><td>إضاءة (فردي)</td><td>25</td><td>${d.hb.sl}</td><td>${this.formatMoney(d.hb.slTot)}</td></tr>
              <tr><td>إضاءة (مكرر)</td><td>20</td><td>${d.hb.rl}</td><td>${this.formatMoney(d.hb.rlTot)}</td></tr>
              <tr class="mini-total"><td colspan="2">الإجمالي (${d.hb.qty} قطعة / ${d.hb.activeDays.size} يوم)</td><td>${d.hb.rows.length} صف</td><td>${this.formatMoney(d.hb.total)} ر.س</td></tr>
            </tbody>
          </table>` : '<p class="muted-empty">لا توجد تركيبات في هوية بيتك خلال هذه الفترة.</p>'}
        </div>

        <div class="combo-mini-card ms-card">
          <h4>ملخص منشر <span>${this.formatMoney(d.ms.total)} ر.س</span></h4>
          ${d.ms.rows.length ? `
          <table class="mini-stat-table">
            <thead><tr><th>البند</th><th>السعر</th><th>العدد</th><th>الإجمالي</th></tr></thead>
            <tbody>
              <tr><td>الحديدي (أساسي)</td><td>30</td><td>${d.ms.hFirst}</td><td>${this.formatMoney(d.ms.hFirstTot)}</td></tr>
              <tr><td>الحديدي (مكرر)</td><td>20</td><td>${d.ms.hRep}</td><td>${this.formatMoney(d.ms.hRepTot)}</td></tr>
              <tr><td>الصندوق (فردي/مكرر)</td><td>20</td><td>${d.ms.sandooq}</td><td>${this.formatMoney(d.ms.sandooqTot)}</td></tr>
              <tr><td>قبل تاريخ التعديل</td><td>20</td><td>${d.ms.oldCnt}</td><td>${this.formatMoney(d.ms.oldTot)}</td></tr>
              <tr class="mini-total"><td colspan="2">الإجمالي (${d.ms.qty} قطعة / ${d.ms.activeDays.size} يوم)</td><td>${d.ms.rows.length} صف</td><td>${this.formatMoney(d.ms.total)} ر.س</td></tr>
            </tbody>
          </table>` : '<p class="muted-empty">لا توجد تركيبات في منشر خلال هذه الفترة.</p>'}
        </div>
      </div>

      ${finHtml}

      ${d.hb.rows.length ? `
      <div class="combo-section-card">
        <div class="combo-section-head hb-head">
          <strong>تفاصيل طلبات هوية بيتك (${d.hb.rows.length} صف · ${d.hb.qty} قطعة)</strong>
          <span>كل رقم طلب مكرر ملوّن بلون واحد · الإجمالي: ${this.formatMoney(d.hb.total)} ر.س</span>
        </div>
        <div class="table-wrap">
          <table class="data-table combo-detail-tbl">
            <thead><tr><th>م</th><th>رقم الطلب</th><th>الدفعة</th><th>تاريخ التركيب</th><th>العنوان</th><th>التصميم/اللون</th><th>الكمية</th><th>التسعيرة</th><th>حالة التكرار</th><th>تفاصيل الحسبة</th><th>المحسوب</th><th>بالشيت</th><th>فرق</th></tr></thead>
            <tbody>${hbRowsHtml}
              <tr class="total-row"><td colspan="6">إجمالي هوية بيتك</td><td>${d.hb.qty}</td><td colspan="3"></td><td>${this.formatMoney(d.hb.total)}</td><td>${this.formatMoney(d.hb.sheetTotal)}</td><td>${Math.abs(d.hbSheetDiff) > 0.01 ? this.formatMoney(d.hbSheetDiff) : '0'}</td></tr>
            </tbody>
          </table>
        </div>
      </div>` : ''}

      ${d.ms.rows.length ? `
      <div class="combo-section-card">
        <div class="combo-section-head ms-head">
          <strong>تفاصيل طلبات منشر (${d.ms.rows.length} صف · ${d.ms.qty} قطعة)</strong>
          <span>كل رقم طلب مكرر ملوّن بلون واحد · الإجمالي: ${this.formatMoney(d.ms.total)} ر.س</span>
        </div>
        <div class="table-wrap">
          <table class="data-table combo-detail-tbl">
            <thead><tr><th>م</th><th>رقم الطلب</th><th>الدفعة</th><th>تاريخ التركيب</th><th>العنوان</th><th>النوع/اللون</th><th>الكمية</th><th>التسعيرة</th><th>حالة التكرار</th><th>تفاصيل الحسبة</th><th>المحسوب</th><th>بالشيت</th><th>فرق</th></tr></thead>
            <tbody>${msRowsHtml}
              <tr class="total-row"><td colspan="6">إجمالي منشر</td><td>${d.ms.qty}</td><td colspan="3"></td><td>${this.formatMoney(d.ms.total)}</td><td>${this.formatMoney(d.ms.sheetTotal)}</td><td>${Math.abs(d.msSheetDiff) > 0.01 ? this.formatMoney(d.msSheetDiff) : '0'}</td></tr>
            </tbody>
          </table>
        </div>
      </div>` : ''}
    `;
  },

  renderDuplicatesAudit() {
    const rep = this.state.report;
    const dupTbl = document.getElementById('combo-dup-table');
    const misTbl = document.getElementById('combo-mismatch-table');
    if (!rep || !dupTbl || !misTbl) return;

    const allDups = [
      ...rep.hb.rows.filter(r => r.dupCount > 1),
      ...rep.ms.rows.filter(r => r.dupCount > 1)
    ].sort((a, b) => {
      if (a.company !== b.company) return a.company.localeCompare(b.company);
      if (a.orderNumber !== b.orderNumber) return a.orderNumber.localeCompare(b.orderNumber);
      return (a.installDate || '').localeCompare(b.installDate || '');
    });

    HB.renderTable(dupTbl, [
      { label: 'الشركة', render: r => r.company === 'hb' ? '<span class="badge badge-hb">هوية بيتك</span>' : '<span class="badge badge-ms">منشر</span>' },
      { label: 'رقم الطلب', key: 'orderNumber', cellStyle: () => 'font-weight:700;direction:ltr;' },
      { label: 'الدفعة', key: 'nOrder' },
      { label: 'المندوب', key: 'personRaw' },
      { label: 'تاريخ التركيب', key: 'installDate' },
      { label: 'الكمية', key: 'qty' },
      { label: 'حالة التكرار', key: 'dupLabel' },
      { label: 'تفاصيل الحسبة', key: 'formula', cellStyle: () => 'direction:ltr;font-size:11.5px;' },
      { label: 'التكلفة المحسوبة', render: r => `<strong>${this.formatMoney(r.calcCost)} ر.س</strong>` }
    ], allDups, {
      rowBg: r => r.dupColor || '',
      rowClass: r => r.isDiffBatchDup ? 'row-dup-diff-batch' : '',
      maxRows: 800
    });

    const allMis = [
      ...rep.hb.rows.filter(r => r.hasMismatch),
      ...rep.ms.rows.filter(r => r.hasMismatch)
    ].sort((a, b) => Math.abs(b.costDiff) - Math.abs(a.costDiff));

    HB.renderTable(misTbl, [
      { label: 'الشركة', render: r => r.company === 'hb' ? '<span class="badge badge-hb">هوية بيتك</span>' : '<span class="badge badge-ms">منشر</span>' },
      { label: 'رقم الطلب', key: 'orderNumber', cellStyle: () => 'font-weight:700;direction:ltr;' },
      { label: 'المندوب', key: 'personRaw' },
      { label: 'تاريخ التركيب', key: 'installDate' },
      { label: 'الكمية', key: 'qty' },
      { label: 'تفاصيل الحسبة', key: 'formula', cellStyle: () => 'direction:ltr;font-size:11.5px;' },
      { label: 'المحسوب', render: r => `<strong>${this.formatMoney(r.calcCost)}</strong>` },
      { label: 'بالشيت', render: r => this.formatMoney(r.sheetCost) },
      { label: 'الفرق', render: r => `<span class="badge badge-danger">${r.costDiff > 0 ? '+' : ''}${this.formatMoney(r.costDiff)} ر.س</span>` }
    ], allMis, { maxRows: 800 });

    const cDup = document.getElementById('combo-dup-summary');
    if (cDup) {
      cDup.innerHTML = `<div class="alert ${allDups.length ? 'alert-warning' : 'alert-success'}" style="margin-bottom:12px;">
        <strong>هوية بيتك:</strong> ${rep.hb.dupStats.dupGroupCount} طلب مكرر (${rep.hb.dupStats.dupRowCount} صف، منها ${rep.hb.dupStats.diffBatchOrderCount} عبر دفعات مختلفة)
        · <strong>منشر:</strong> ${rep.ms.dupStats.dupGroupCount} طلب مكرر (${rep.ms.dupStats.dupRowCount} صف، منها ${rep.ms.dupStats.diffBatchOrderCount} عبر دفعات مختلفة)
        · <strong>فروقات السعر عن الشيت:</strong> ${allMis.length} صف.
      </div>`;
    }
  },

  renderAliasesPanel() {
    const sugBox = document.getElementById('combo-suggested-aliases');
    const curBox = document.getElementById('combo-current-aliases');
    if (sugBox) {
      if (!this.state.suggestedPairs.length) {
        sugBox.innerHTML = '<p style="color:var(--text-muted);margin:0;">لا توجد أسماء متشابهة غير مرتبطة حالياً.</p>';
      } else {
        sugBox.innerHTML = this.state.suggestedPairs.map((p, idx) => `
          <div class="alias-row">
            <div>
              <span class="badge badge-hb">${HB.escapeHtml(p.hbName)}</span>
              <strong> ⇄ </strong>
              <span class="badge badge-ms">${HB.escapeHtml(p.msName)}</span>
              <span style="font-size:11.5px;color:var(--text-muted);margin-right:6px;">(${HB.escapeHtml(p.reason)})</span>
            </div>
            <button type="button" class="btn btn-success btn-sm" data-merge-idx="${idx}">دمج كشخص واحد</button>
          </div>
        `).join('');
        sugBox.querySelectorAll('[data-merge-idx]').forEach(btn => {
          btn.addEventListener('click', () => {
            const p = this.state.suggestedPairs[Number(btn.dataset.mergeIdx)];
            if (!p) return;
            const canonical = p.hbName;
            this.state.customAliases[this.normalizeArabicBase(p.hbName)] = canonical;
            this.state.customAliases[this.normalizeArabicBase(p.msName)] = canonical;
            this.saveAliases();
            this.computeFromState();
            this.renderAll();
            HB.toast(`تم دمج "${p.hbName}" مع "${p.msName}" تحت "${canonical}" ✅`, 'success');
          });
        });
      }
    }

    if (curBox) {
      const entries = Object.entries(this.state.customAliases);
      if (!entries.length) {
        curBox.innerHTML = '<p style="color:var(--text-muted);margin:0;">لم تتم إضافة أي قواعد دمج يدوية بعد.</p>';
      } else {
        curBox.innerHTML = entries.map(([k, v]) => `
          <div class="alias-row">
            <div><code>${HB.escapeHtml(k)}</code> ← <strong>${HB.escapeHtml(v)}</strong></div>
            <button type="button" class="btn btn-danger btn-sm" data-del-alias="${HB.escapeHtml(k)}">إزالة</button>
          </div>
        `).join('');
        curBox.querySelectorAll('[data-del-alias]').forEach(btn => {
          btn.addEventListener('click', () => {
            delete this.state.customAliases[btn.dataset.delAlias];
            this.saveAliases();
            if (this.state.hbRawRows.length || this.state.msRawRows.length) {
              this.computeFromState();
              this.renderAll();
            } else {
              this.renderAliasesPanel();
            }
          });
        });
      }
    }
  },

  addManualAlias() {
    const fromVal = (document.getElementById('combo-alias-from')?.value || '').trim();
    const toVal = (document.getElementById('combo-alias-to')?.value || '').trim();
    if (!fromVal || !toVal) {
      HB.toast('أدخلي الاسم البديل والاسم الموحّد.', 'warning');
      return;
    }
    this.state.customAliases[this.normalizeArabicBase(fromVal)] = toVal;
    this.saveAliases();
    document.getElementById('combo-alias-from').value = '';
    document.getElementById('combo-alias-to').value = '';
    if (this.state.hbRawRows.length || this.state.msRawRows.length) {
      this.computeFromState();
      this.renderAll();
    } else {
      this.renderAliasesPanel();
    }
    HB.toast(`تم ربط "${fromVal}" بالاسم "${toVal}" ✅`, 'success');
  },

  // ==================== تصدير Excel الشامل (تابات كاملة + تلوين المكررات) ====================
  styleCell(cell, opts = {}) {
    cell.font = {
      name: 'Cairo',
      size: opts.size || 10.5,
      bold: Boolean(opts.bold),
      color: { argb: HB.hexToArgb(opts.color || '#18202F') }
    };
    if (opts.bg) {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HB.hexToArgb(opts.bg) } };
    }
    cell.alignment = { wrapText: true, vertical: 'middle', horizontal: opts.align || 'center' };
    const bStyle = opts.borderStyle || 'thin';
    const bColor = HB.hexToArgb(opts.borderColor || '#CBD5E1');
    cell.border = {
      top: { style: opts.topBorderStyle || bStyle, color: { argb: HB.hexToArgb(opts.topBorderColor || opts.borderColor || '#CBD5E1') } },
      bottom: { style: opts.bottomBorderStyle || bStyle, color: { argb: HB.hexToArgb(opts.bottomBorderColor || opts.borderColor || '#CBD5E1') } },
      left: { style: bStyle, color: { argb: bColor } },
      right: { style: bStyle, color: { argb: bColor } }
    };
    if (opts.numFmt) cell.numFmt = opts.numFmt;
  },

  appendDetailTableToSheet(ws, title, bgColor, company, rows, startRow) {
    let r = startRow;
    const isMs = company === 'ms';
    const headers = isMs
      ? ['م', 'رقم الطلب', 'الدفعة', 'تاريخ الصرف', 'تاريخ التركيب', 'العنوان', 'النوع', 'اللون', 'الكمية', 'طريقة الدفع', 'التسعيرة', 'حالة التكرار', 'تفاصيل الحسبة', 'المحسوب (ر.س)', 'بالشيت (ر.س)', 'الفرق']
      : ['م', 'رقم الطلب', 'الدفعة', 'تاريخ الصرف', 'تاريخ التركيب', 'العنوان', 'التصميم', 'اللون', 'الكمية', 'إضاءة؟', 'التسعيرة', 'حالة التكرار', 'تفاصيل الحسبة', 'المحسوب (ر.س)', 'بالشيت (ر.س)', 'الفرق'];

    ws.mergeCells(r, 1, r, headers.length);
    const tCell = ws.getCell(r, 1);
    tCell.value = title;
    this.styleCell(tCell, { bold: true, size: 12, color: '#FFFFFF', bg: bgColor });
    ws.getRow(r).height = 28;
    r++;

    const hRow = ws.getRow(r);
    hRow.height = 26;
    headers.forEach((h, i) => {
      const c = ws.getCell(r, i + 1);
      c.value = h;
      this.styleCell(c, { bold: true, size: 10, color: '#FFFFFF', bg: isMs ? '#5A3825' : '#2E4369' });
    });
    r++;

    let sumQty = 0, sumCalc = 0, sumSheet = 0;
    rows.forEach((it, idx) => {
      sumQty += it.qty;
      sumCalc += it.calcCost;
      if (it.hasSheetCost) sumSheet += it.sheetCost;
      const vals = isMs
        ? [idx + 1, it.orderNumber, it.nOrder, it.disDate, it.installDate, it.address, it.designLabel, it.type, it.qty, it.payMethod, it.rateLabel, it.dupLabel, it.formula, it.calcCost, it.hasSheetCost ? it.sheetCost : '', it.hasSheetCost ? it.costDiff : '']
        : [idx + 1, it.orderNumber, it.nOrder, it.disDate, it.installDate, it.address, it.design, it.type, it.qty, it.isLight ? 'نعم' : 'لا', it.rateLabel, it.dupLabel, it.formula, it.calcCost, it.hasSheetCost ? it.sheetCost : '', it.hasSheetCost ? it.costDiff : ''];

      vals.forEach((v, cIdx) => {
        const cell = ws.getCell(r, cIdx + 1);
        cell.value = v;
        this.styleCell(cell, {
          bg: it.dupColor || (idx % 2 === 1 ? '#F8FAFC' : '#FFFFFF'),
          size: 9.5,
          bold: cIdx === 1 || cIdx === 13,
          color: cIdx === 15 && it.hasMismatch ? '#B42318' : '#18202F',
          numFmt: cIdx === 1 || cIdx === 2 ? '@' : (cIdx >= 13 ? '#,##0.##' : undefined),
          topBorderStyle: it.isDiffBatchDup ? 'medium' : 'thin',
          bottomBorderStyle: it.isDiffBatchDup ? 'medium' : 'thin',
          topBorderColor: it.isDiffBatchDup ? '#D97706' : '#CBD5E1',
          bottomBorderColor: it.isDiffBatchDup ? '#D97706' : '#CBD5E1'
        });
      });
      r++;
    });

    // صف الإجمالي
    const totVals = Array(headers.length).fill('');
    totVals[0] = 'الإجمالي';
    totVals[8] = sumQty;
    totVals[13] = sumCalc;
    totVals[14] = sumSheet;
    totVals[15] = Number((sumCalc - sumSheet).toFixed(2));
    totVals.forEach((v, cIdx) => {
      const cell = ws.getCell(r, cIdx + 1);
      cell.value = v;
      this.styleCell(cell, {
        bold: true, size: 10.5, bg: '#FAF4EA', color: cIdx === 13 ? '#856125' : '#1C2B45',
        numFmt: cIdx === 8 || cIdx >= 13 ? '#,##0.##' : undefined
      });
    });
    ws.getRow(r).height = 24;
    return r + 2;
  },

  async buildExcelWorkbook(delegatesSubset, isSingle = false) {
    const rep = this.state.report;
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Hawiya Baytak & Manshar Operations Hub';
    wb.created = new Date();
    const usedNames = new Set();

    if (!isSingle) {
      // 1. تاب الملخص العام
      const ws = wb.addWorksheet(this.uniqueExcelSheetName(usedNames, 'الملخص_العام'), { views: [{ rightToLeft: true }] });
      ws.mergeCells('A1:P1');
      const b = ws.getCell('A1');
      b.value = `التقرير المجمّع لحسابات المناديب — هوية بيتك + منشر (${rep.periodLabel})`;
      this.styleCell(b, { bold: true, size: 15, color: '#FFFFFF', bg: '#1C2B45' });
      ws.getRow(1).height = 36;

      ws.mergeCells('A2:P2');
      const sub = ws.getCell('A2');
      sub.value = `هوية بيتك: ${rep.hbSheetName} | منشر: ${rep.msSheetName} | تاريخ القطع: ${rep.limitDateStr} | وقت التصدير: ${new Date().toLocaleString('ar-EG')}`;
      this.styleCell(sub, { size: 10, color: '#4D596D', bg: '#FAF4EA' });
      ws.getRow(2).height = 22;

      const sHeaders = [
        'اسم المندوب', 'النطاق',
        'هوية: عادي فردي', 'هوية: عادي مكرر', 'هوية: إضاءة فردي', 'هوية: إضاءة مكرر', 'هوية: القطع', 'إجمالي هوية بيتك',
        'منشر: حديدي أساسي', 'منشر: حديدي مكرر', 'منشر: صندوق', 'منشر: قديم', 'منشر: القطع', 'إجمالي منشر',
        'الإجمالي المجمّع (ر.س)', 'معلّق مراجعة_المالية'
      ];
      if (rep.deductFinance) sHeaders.push('الصافي بعد الخصم');
      sHeaders.push('صفوف مكررة', 'فروقات عن الشيت');

      const hRow = 4;
      ws.getRow(hRow).height = 30;
      sHeaders.forEach((h, i) => {
        let bg = '#1C2B45';
        if (i >= 8 && i <= 13) bg = '#3D2314';
        else if (i === 14) bg = '#856125';
        else if (i >= 15) bg = '#0F6E56';
        const c = ws.getCell(hRow, i + 1);
        c.value = h;
        this.styleCell(c, { bold: true, size: 10, color: '#FFFFFF', bg });
      });

      let rIdx = 5;
      delegatesSubset.forEach((d, i) => {
        const vals = [
          d.name, d.inBoth ? 'الشركتين' : (d.hb.rows.length ? 'هوية بيتك' : 'منشر'),
          d.hb.sn, d.hb.rn, d.hb.sl, d.hb.rl, d.hb.qty, d.hb.total,
          d.ms.hFirst, d.ms.hRep, d.ms.sandooq, d.ms.oldCnt, d.ms.qty, d.ms.total,
          d.combinedGross, d.financePendingAmt
        ];
        if (rep.deductFinance) vals.push(d.combinedNet);
        vals.push(d.totalDupRows, d.totalMismatches);

        vals.forEach((v, cIdx) => {
          const cell = ws.getCell(rIdx, cIdx + 1);
          cell.value = v;
          this.styleCell(cell, {
            bg: cIdx === 14 ? '#FAF4EA' : (i % 2 === 1 ? '#F8FAFC' : '#FFFFFF'),
            bold: cIdx === 0 || cIdx === 7 || cIdx === 13 || cIdx === 14 || (rep.deductFinance && cIdx === 16),
            color: cIdx === 14 ? '#856125' : (cIdx === 15 && v > 0 ? '#A16207' : '#18202F'),
            numFmt: cIdx >= 2 ? '#,##0.##' : undefined
          });
        });
        rIdx++;
      });

      const t = rep.totals;
      const totVals = [
        'الإجمالي الكلي', `${t.inBothCount} مشترك`,
        t.hbSn, t.hbRn, t.hbSl, t.hbRl, t.hbQty, t.hbGrand,
        t.msHFirst, t.msHRep, t.msSandooq, t.msOld, t.msQty, t.msGrand,
        t.combinedGrand, t.financeMatchedAmt
      ];
      if (rep.deductFinance) totVals.push(t.combinedNet);
      totVals.push(t.dupRows, t.mismatches);

      totVals.forEach((v, cIdx) => {
        const cell = ws.getCell(rIdx, cIdx + 1);
        cell.value = v;
        this.styleCell(cell, {
          bold: true, size: 11, bg: '#BFDBFE', color: '#1E3A8A',
          numFmt: cIdx >= 2 ? '#,##0.##' : undefined
        });
      });
      ws.getRow(rIdx).height = 28;

      // دليل الأسعار أسفل الملخص
      const pRow = rIdx + 2;
      ws.mergeCells(pRow, 1, pRow, 4);
      this.styleCell(ws.getCell(pRow, 1), { bold: true, color: '#FFFFFF', bg: '#1C2B45' });
      ws.getCell(pRow, 1).value = 'دليل تسعير هوية بيتك (ر.س)';
      ws.mergeCells(pRow, 6, pRow, 9);
      this.styleCell(ws.getCell(pRow, 6), { bold: true, color: '#FFFFFF', bg: '#3D2314' });
      ws.getCell(pRow, 6).value = 'دليل تسعير منشر (ر.س)';

      [['عادي (فردي)', 20], ['عادي (مكرر)', 10], ['إضاءة (فردي)', 25], ['إضاءة (مكرر)', 20]].forEach((p, idx) => {
        ws.mergeCells(pRow + 1 + idx, 1, pRow + 1 + idx, 2);
        ws.mergeCells(pRow + 1 + idx, 3, pRow + 1 + idx, 4);
        ws.getCell(pRow + 1 + idx, 1).value = p[0];
        ws.getCell(pRow + 1 + idx, 3).value = p[1];
        this.styleCell(ws.getCell(pRow + 1 + idx, 1), { bg: '#EEF2F7', bold: true });
        this.styleCell(ws.getCell(pRow + 1 + idx, 3), { bg: '#FFFFFF' });
      });
      [['الحديدي (أساسي)', 30], ['الحديدي (مكرر)', 20], ['الصندوق (فردي أو مكرر)', 20], ['قبل تاريخ التعديل', 20]].forEach((p, idx) => {
        ws.mergeCells(pRow + 1 + idx, 6, pRow + 1 + idx, 7);
        ws.mergeCells(pRow + 1 + idx, 8, pRow + 1 + idx, 9);
        ws.getCell(pRow + 1 + idx, 6).value = p[0];
        ws.getCell(pRow + 1 + idx, 8).value = p[1];
        this.styleCell(ws.getCell(pRow + 1 + idx, 6), { bg: '#F6EFEA', bold: true });
        this.styleCell(ws.getCell(pRow + 1 + idx, 8), { bg: '#FFFFFF' });
      });

      HB.autoFitWorksheet(ws, 30);
      ws.getColumn(1).width = 24;

      // 2. تاب تفاصيل هوية بيتك
      if (rep.hb.rows.length) {
        const wsHb = wb.addWorksheet(this.uniqueExcelSheetName(usedNames, 'تفاصيل_هوية_بيتك'), { views: [{ rightToLeft: true }] });
        const hbAll = [...rep.hb.rows].sort((a, b) => a.personRaw.localeCompare(b.personRaw, 'ar') || a.orderNumber.localeCompare(b.orderNumber));
        this.appendDetailTableToSheet(wsHb, `تفاصيل كل طلبات هوية بيتك المنجزة — ${rep.periodLabel}`, '#1C2B45', 'hb', hbAll, 1);
        HB.autoFitWorksheet(wsHb, 34);
      }

      // 3. تاب تفاصيل منشر
      if (rep.ms.rows.length) {
        const wsMs = wb.addWorksheet(this.uniqueExcelSheetName(usedNames, 'تفاصيل_منشر'), { views: [{ rightToLeft: true }] });
        const msAll = [...rep.ms.rows].sort((a, b) => a.personRaw.localeCompare(b.personRaw, 'ar') || a.orderNumber.localeCompare(b.orderNumber));
        this.appendDetailTableToSheet(wsMs, `تفاصيل كل طلبات منشر المنجزة — ${rep.periodLabel}`, '#3D2314', 'ms', msAll, 1);
        HB.autoFitWorksheet(wsMs, 34);
      }

      // 4. تاب المكررات والفروقات
      const wsDup = wb.addWorksheet(this.uniqueExcelSheetName(usedNames, 'المكررات_والفروقات'), { views: [{ rightToLeft: true }] });
      let nextR = 1;
      const hbDups = rep.hb.rows.filter(r => r.dupCount > 1).sort((a, b) => a.orderNumber.localeCompare(b.orderNumber));
      const msDups = rep.ms.rows.filter(r => r.dupCount > 1).sort((a, b) => a.orderNumber.localeCompare(b.orderNumber));
      if (hbDups.length) nextR = this.appendDetailTableToSheet(wsDup, `الطلبات المكررة في هوية بيتك (${hbDups.length} صف — كل رقم طلب بلون واحد)`, '#1C2B45', 'hb', hbDups, nextR);
      if (msDups.length) nextR = this.appendDetailTableToSheet(wsDup, `الطلبات المكررة في منشر (${msDups.length} صف — كل رقم طلب بلون واحد)`, '#3D2314', 'ms', msDups, nextR);
      const hbMis = rep.hb.rows.filter(r => r.hasMismatch);
      const msMis = rep.ms.rows.filter(r => r.hasMismatch);
      if (hbMis.length) nextR = this.appendDetailTableToSheet(wsDup, `فروقات السعر عن الشيت — هوية بيتك (${hbMis.length} صف)`, '#B42318', 'hb', hbMis, nextR);
      if (msMis.length) this.appendDetailTableToSheet(wsDup, `فروقات السعر عن الشيت — منشر (${msMis.length} صف)`, '#B42318', 'ms', msMis, nextR);
      HB.autoFitWorksheet(wsDup, 32);

      // 5. تاب معلّقات مراجعة_المالية
      if (rep.financePendingRows.length) {
        const wsFin = wb.addWorksheet(this.uniqueExcelSheetName(usedNames, 'مراجعة_المالية_معلّق'), { views: [{ rightToLeft: true }] });
        const fHdr = ['id', 'التاريخ', 'رقم الطلب', 'المندوب', 'النوع', 'طريقة الدفع', 'المبلغ (ر.س)', 'حالة الفرز', 'حالة المصنع'];
        wsFin.addRow(fHdr);
        wsFin.getRow(1).eachCell(c => this.styleCell(c, { bold: true, color: '#FFFFFF', bg: '#A16207' }));
        rep.financePendingRows.forEach(fr => {
          const added = wsFin.addRow([fr.id, fr.date, fr.orderNumber, fr.repRaw, fr.type, fr.payMethod, fr.amount, fr.sortStatus, fr.factoryStatus]);
          added.eachCell(c => this.styleCell(c, { bg: '#FEF7E6' }));
        });
        const ft = wsFin.addRow(['الإجمالي', '', '', '', '', '', rep.financeAllAmt, '', '']);
        ft.eachCell(c => this.styleCell(c, { bold: true, bg: '#FDE68A', color: '#92400E' }));
        HB.autoFitWorksheet(wsFin, 28);
      }
    }

    // 6. تاب خاص بكل مندوب بالتفصيل التفصيلي (ملخص الشركتين + كل الطلبات الملوّنة)
    for (const d of delegatesSubset) {
      const ws = wb.addWorksheet(this.uniqueExcelSheetName(usedNames, d.name), { views: [{ rightToLeft: true }] });

      ws.mergeCells('A1:P1');
      const hdr = ws.getCell('A1');
      hdr.value = `كشف الحساب التفصيلي للمندوب: ${d.name} — ${rep.periodLabel}`;
      this.styleCell(hdr, { bold: true, size: 14, color: '#FFFFFF', bg: d.inBoth ? '#1C2B45' : (d.hb.rows.length ? '#1C2B45' : '#3D2314') });
      ws.getRow(1).height = 34;

      // ملخص الشركتين جنباً إلى جنب
      ws.mergeCells('A3:E3');
      ws.getCell('A3').value = 'ملخص هوية بيتك';
      this.styleCell(ws.getCell('A3'), { bold: true, color: '#FFFFFF', bg: '#1C2B45' });

      ws.mergeCells('G3:K3');
      ws.getCell('G3').value = 'ملخص منشر';
      this.styleCell(ws.getCell('G3'), { bold: true, color: '#FFFFFF', bg: '#3D2314' });

      ws.mergeCells('M3:P3');
      ws.getCell('M3').value = 'الخلاصة المجمّعة (الشركتين)';
      this.styleCell(ws.getCell('M3'), { bold: true, color: '#FFFFFF', bg: '#856125' });

      const hbSum = [
        ['عادي (فردي × 20)', d.hb.sn, d.hb.snTot],
        ['عادي (مكرر × 10)', d.hb.rn, d.hb.rnTot],
        ['إضاءة (فردي × 25)', d.hb.sl, d.hb.slTot],
        ['إضاءة (مكرر × 20)', d.hb.rl, d.hb.rlTot],
        ['إجمالي هوية بيتك', d.hb.qty, d.hb.total]
      ];
      const msSum = [
        ['حديدي (أساسي × 30)', d.ms.hFirst, d.ms.hFirstTot],
        ['حديدي (مكرر × 20)', d.ms.hRep, d.ms.hRepTot],
        ['صندوق (فردي/مكرر × 20)', d.ms.sandooq, d.ms.sandooqTot],
        ['قبل تاريخ التعديل (× 20)', d.ms.oldCnt, d.ms.oldTot],
        ['إجمالي منشر', d.ms.qty, d.ms.total]
      ];
      const combSum = [
        ['إجمالي هوية بيتك', d.hb.total],
        ['إجمالي منشر', d.ms.total],
        ['الإجمالي المجمّع', d.combinedGross],
        ['معلّق مراجعة_المالية', d.financePendingAmt],
        [rep.deductFinance ? 'الصافي بعد الخصم' : 'الصافي (بدون خصم تلقائي)', d.combinedNet]
      ];

      for (let i = 0; i < 5; i++) {
        const rr = 4 + i;
        const isTot = i === 4;

        ws.mergeCells(rr, 1, rr, 3);
        ws.getCell(rr, 1).value = hbSum[i][0];
        ws.getCell(rr, 4).value = hbSum[i][1];
        ws.getCell(rr, 5).value = hbSum[i][2];
        this.styleCell(ws.getCell(rr, 1), { bold: isTot, bg: isTot ? '#EEF2F7' : '#FFFFFF' });
        this.styleCell(ws.getCell(rr, 4), { bold: isTot, bg: isTot ? '#EEF2F7' : '#FFFFFF', numFmt: '#,##0' });
        this.styleCell(ws.getCell(rr, 5), { bold: isTot, bg: isTot ? '#EEF2F7' : '#FFFFFF', numFmt: '#,##0.##' });

        ws.mergeCells(rr, 7, rr, 9);
        ws.getCell(rr, 7).value = msSum[i][0];
        ws.getCell(rr, 10).value = msSum[i][1];
        ws.getCell(rr, 11).value = msSum[i][2];
        this.styleCell(ws.getCell(rr, 7), { bold: isTot, bg: isTot ? '#F6EFEA' : '#FFFFFF' });
        this.styleCell(ws.getCell(rr, 10), { bold: isTot, bg: isTot ? '#F6EFEA' : '#FFFFFF', numFmt: '#,##0' });
        this.styleCell(ws.getCell(rr, 11), { bold: isTot, bg: isTot ? '#F6EFEA' : '#FFFFFF', numFmt: '#,##0.##' });

        ws.mergeCells(rr, 13, rr, 14);
        ws.mergeCells(rr, 15, rr, 16);
        ws.getCell(rr, 13).value = combSum[i][0];
        ws.getCell(rr, 15).value = combSum[i][1];
        this.styleCell(ws.getCell(rr, 13), { bold: isTot || i === 2, bg: isTot ? '#FAF4EA' : '#FFFFFF' });
        this.styleCell(ws.getCell(rr, 15), { bold: isTot || i === 2, bg: isTot ? '#FAF4EA' : '#FFFFFF', color: isTot ? '#856125' : '#18202F', numFmt: '#,##0.##' });
      }

      let curRow = 10;
      if (d.hb.rows.length) {
        curRow = this.appendDetailTableToSheet(ws, `تفاصيل طلبات هوية بيتك — ${d.name} (${d.hb.rows.length} صف)`, '#1C2B45', 'hb', d.hb.rows, curRow);
      }
      if (d.ms.rows.length) {
        curRow = this.appendDetailTableToSheet(ws, `تفاصيل طلبات منشر — ${d.name} (${d.ms.rows.length} صف)`, '#3D2314', 'ms', d.ms.rows, curRow);
      }
      if (d.financeRows.length) {
        ws.mergeCells(curRow, 1, curRow, 6);
        ws.getCell(curRow, 1).value = `معلّقات مراجعة_المالية — تم من شهد = FALSE (${d.financePendingCnt} عملية)`;
        this.styleCell(ws.getCell(curRow, 1), { bold: true, color: '#92400E', bg: '#FDE68A' });
        curRow++;
        ['id', 'التاريخ', 'رقم الطلب', 'النوع', 'طريقة الدفع', 'المبلغ (ر.س)'].forEach((h, i) => {
          ws.getCell(curRow, i + 1).value = h;
          this.styleCell(ws.getCell(curRow, i + 1), { bold: true, bg: '#FEF3C7', color: '#92400E' });
        });
        curRow++;
        d.financeRows.forEach(fr => {
          [fr.id, fr.date, fr.orderNumber, fr.type, fr.payMethod, fr.amount].forEach((v, i) => {
            ws.getCell(curRow, i + 1).value = v;
            this.styleCell(ws.getCell(curRow, i + 1), { bg: '#FFFBEB', numFmt: i === 5 ? '#,##0.##' : undefined });
          });
          curRow++;
        });
      }

      HB.autoFitWorksheet(ws, 30);
    }

    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  },

  async downloadMasterExcel() {
    if (!this.state.report?.delegates?.length) return;
    HB.setLoading('combo-loading', 'combo-loading-text', true, 'جاري إنشاء ملف Excel الشامل (كل الشركتين + تاب لكل مندوب)...');
    try {
      const blob = await this.buildExcelWorkbook(this.state.report.delegates, false);
      HB.downloadBlob(blob, `تقرير_الحسابات_المجمعة_${this.safeFilename(this.state.report.periodLabel)}_${HB.todayISO()}.xlsx`);
      HB.toast('تم تحميل ملف Excel الشامل ✅', 'success');
    } catch (err) {
      console.error(err);
      HB.toast('حدث خطأ أثناء إنشاء ملف Excel.', 'error');
    } finally {
      HB.setLoading('combo-loading', 'combo-loading-text', false);
    }
  },

  async downloadSingleDelegateExcel() {
    const d = this.getSelectedDelegate();
    if (!d) return;
    try {
      const blob = await this.buildExcelWorkbook([d], true);
      HB.downloadBlob(blob, `حساب_${this.safeFilename(d.name)}_${HB.todayISO()}.xlsx`);
      HB.toast(`تم تحميل Excel للمندوب ${d.name} ✅`, 'success');
    } catch (err) {
      HB.toast('تعذّر تحميل Excel المندوب.', 'error');
    }
  },

  // ==================== توليد PDF احترافي A4 Landscape بدون قطع صفوف ====================
  async renderPageToPdf(pdf, html, isFirstPage) {
    const stage = document.getElementById('render-stage');
    stage.style.width = '1122px';
    stage.innerHTML = html;
    await document.fonts.ready;
    await new Promise(r => setTimeout(r, 80));
    const canvas = await html2canvas(stage, {
      scale: 1.65,
      useCORS: true,
      backgroundColor: '#FFFFFF',
      width: 1122,
      windowWidth: 1122
    });
    stage.innerHTML = '';

    if (!isFirstPage) pdf.addPage('a4', 'landscape');
    const pageW = pdf.internal.pageSize.getWidth();
    const pageH = pdf.internal.pageSize.getHeight();
    const imgData = canvas.toDataURL('image/jpeg', 0.90);
    const ratio = Math.min((pageW - 8) / canvas.width, (pageH - 8) / canvas.height);
    const w = canvas.width * ratio;
    const h = canvas.height * ratio;
    pdf.addImage(imgData, 'JPEG', (pageW - w) / 2, 4, w, h);
  },

  pdfPageShell(bodyHtml, title, sub, logos, footerLeft, footerRight) {
    const hbLogoHtml = logos.hb ? `<img src="${logos.hb}" style="height:44px;object-fit:contain;">` : '';
    const msLogoHtml = logos.ms ? `<img src="${logos.ms}" style="height:44px;object-fit:contain;">` : '';
    return `
      <div style="width:1122px;min-height:775px;background:#fff;font-family:'Cairo',sans-serif;direction:rtl;color:#18202F;padding:18px 24px 16px;box-sizing:border-box;display:flex;flex-direction:column;justify-content:space-between;">
        <div>
          <div style="display:flex;justify-content:space-between;align-items:center;border-bottom:3px solid #1C2B45;padding-bottom:10px;margin-bottom:12px;">
            <div style="display:flex;align-items:center;gap:10px;">${hbLogoHtml}${msLogoHtml}</div>
            <div style="text-align:center;">
              <div style="font-size:19px;font-weight:800;color:#1C2B45;">${HB.escapeHtml(title)}</div>
              <div style="font-size:11.5px;color:#4D596D;">${HB.escapeHtml(sub)}</div>
            </div>
            <div style="text-align:left;font-size:10.5px;color:#4D596D;line-height:1.5;">
              <div><strong>هوية بيتك</strong> · <strong>منشر</strong></div>
              <div>تاريخ الإصدار: ${HB.todayISO()}</div>
            </div>
          </div>
          ${bodyHtml}
        </div>
        <div style="display:flex;justify-content:space-between;align-items:center;border-top:1.5px solid #CBD5E1;padding-top:7px;margin-top:10px;font-size:10px;color:#64748B;">
          <div>${HB.escapeHtml(footerLeft || 'منصة أتمتة هوية بيتك ومنشر — كشف حساب مالي تفصيلي')}</div>
          <div>${HB.escapeHtml(footerRight || '')}</div>
        </div>
      </div>`;
  },

  buildOverviewPagesHtml(rep, logos) {
    const pages = [];
    const chunkSize = 14;
    const chunks = [];
    for (let i = 0; i < rep.delegates.length; i += chunkSize) {
      chunks.push(rep.delegates.slice(i, i + chunkSize));
    }
    if (!chunks.length) chunks.push([]);

    chunks.forEach((chunk, ci) => {
      const kpiBar = ci === 0 ? `
        <div style="display:grid;grid-template-columns:repeat(5,1fr);gap:8px;margin-bottom:12px;">
          <div style="border:1px solid #CBD5E1;border-top:3px solid #1C2B45;border-radius:8px;padding:8px;text-align:center;background:#EEF2F7;">
            <div style="font-size:10px;color:#4D596D;">إجمالي هوية بيتك</div>
            <div style="font-size:16px;font-weight:800;color:#1C2B45;">${this.formatMoney(rep.totals.hbGrand)} ر.س</div>
          </div>
          <div style="border:1px solid #CBD5E1;border-top:3px solid #3D2314;border-radius:8px;padding:8px;text-align:center;background:#F6EFEA;">
            <div style="font-size:10px;color:#4D596D;">إجمالي منشر</div>
            <div style="font-size:16px;font-weight:800;color:#3D2314;">${this.formatMoney(rep.totals.msGrand)} ر.س</div>
          </div>
          <div style="border:1px solid #B88A44;border-top:3px solid #B88A44;border-radius:8px;padding:8px;text-align:center;background:#FAF4EA;">
            <div style="font-size:10px;color:#856125;">الإجمالي المجمّع</div>
            <div style="font-size:16.5px;font-weight:800;color:#856125;">${this.formatMoney(rep.totals.combinedGrand)} ر.س</div>
          </div>
          <div style="border:1px solid #CBD5E1;border-top:3px solid #0F6E56;border-radius:8px;padding:8px;text-align:center;background:#EAF6F2;">
            <div style="font-size:10px;color:#4D596D;">عدد المناديب / المشتركين</div>
            <div style="font-size:16px;font-weight:800;color:#0F6E56;">${rep.delegates.length} / ${rep.totals.inBothCount}</div>
          </div>
          <div style="border:1px solid #CBD5E1;border-top:3px solid #A16207;border-radius:8px;padding:8px;text-align:center;background:#FEF7E6;">
            <div style="font-size:10px;color:#92400E;">مكررات / معلّق مالية</div>
            <div style="font-size:14px;font-weight:800;color:#92400E;">${rep.totals.dupRows} / ${this.formatMoney(rep.financeAllAmt)}</div>
          </div>
        </div>` : '';

      const tdS = 'border:1px solid #CBD5E1;padding:5px 4px;';
      const rowsHtml = chunk.map((d, i) => `
        <tr style="background:${i % 2 === 1 ? '#F8FAFC' : '#FFFFFF'};">
          <td style="${tdS}font-weight:700;text-align:right;">${HB.escapeHtml(d.name)}</td>
          <td style="${tdS}">${d.inBoth ? 'الشركتين' : (d.hb.rows.length ? 'هوية بيتك' : 'منشر')}</td>
          <td style="${tdS}">${d.hb.sn}/${d.hb.rn}</td>
          <td style="${tdS}">${d.hb.sl}/${d.hb.rl}</td>
          <td style="${tdS}font-weight:700;color:#1C2B45;">${this.formatMoney(d.hb.total)}</td>
          <td style="${tdS}">${d.ms.hFirst}/${d.ms.hRep}</td>
          <td style="${tdS}">${d.ms.sandooq}/${d.ms.oldCnt}</td>
          <td style="${tdS}font-weight:700;color:#3D2314;">${this.formatMoney(d.ms.total)}</td>
          <td style="${tdS}font-weight:800;background:#FAF4EA;color:#856125;">${this.formatMoney(d.combinedGross)}</td>
          <td style="${tdS}">${d.financePendingAmt > 0 ? this.formatMoney(d.financePendingAmt) : '—'}</td>
          ${rep.deductFinance ? `<td style="${tdS}font-weight:800;color:#0F6E56;">${this.formatMoney(d.combinedNet)}</td>` : ''}
          <td style="${tdS}">${d.totalDupRows}</td>
        </tr>`).join('');

      const t = rep.totals;
      const totHtml = ci === chunks.length - 1 ? `
        <tr style="background:#BFDBFE;color:#1E3A8A;font-weight:800;">
          <td colspan="2" style="${tdS}">الإجمالي الكلي (${rep.delegates.length} مندوب)</td>
          <td style="${tdS}">${t.hbSn}/${t.hbRn}</td>
          <td style="${tdS}">${t.hbSl}/${t.hbRl}</td>
          <td style="${tdS}">${this.formatMoney(t.hbGrand)}</td>
          <td style="${tdS}">${t.msHFirst}/${t.msHRep}</td>
          <td style="${tdS}">${t.msSandooq}/${t.msOld}</td>
          <td style="${tdS}">${this.formatMoney(t.msGrand)}</td>
          <td style="${tdS}">${this.formatMoney(t.combinedGrand)}</td>
          <td style="${tdS}">${this.formatMoney(t.financeMatchedAmt)}</td>
          ${rep.deductFinance ? `<td style="${tdS}">${this.formatMoney(t.combinedNet)}</td>` : ''}
          <td style="${tdS}">${t.dupRows}</td>
        </tr>` : '';

      const tableHtml = `
        <table style="width:100%;border-collapse:collapse;font-size:10.5px;text-align:center;">
          <thead>
            <tr>
              <th style="background:#1C2B45;color:#fff;padding:6px;border:1px solid #334155;">المندوب</th>
              <th style="background:#1C2B45;color:#fff;padding:6px;border:1px solid #334155;">النطاق</th>
              <th style="background:#1C2B45;color:#fff;padding:6px;border:1px solid #334155;">هوية عادي (ف/م)</th>
              <th style="background:#1C2B45;color:#fff;padding:6px;border:1px solid #334155;">هوية إضاءة (ف/م)</th>
              <th style="background:#1C2B45;color:#fff;padding:6px;border:1px solid #334155;">إجمالي هوية</th>
              <th style="background:#3D2314;color:#fff;padding:6px;border:1px solid #334155;">منشر حديدي (أ/م)</th>
              <th style="background:#3D2314;color:#fff;padding:6px;border:1px solid #334155;">صندوق/قديم</th>
              <th style="background:#3D2314;color:#fff;padding:6px;border:1px solid #334155;">إجمالي منشر</th>
              <th style="background:#856125;color:#fff;padding:6px;border:1px solid #334155;">المجمّع (ر.س)</th>
              <th style="background:#0F6E56;color:#fff;padding:6px;border:1px solid #334155;">معلّق مالية</th>
              ${rep.deductFinance ? '<th style="background:#0F6E56;color:#fff;padding:6px;border:1px solid #334155;">الصافي</th>' : ''}
              <th style="background:#A16207;color:#fff;padding:6px;border:1px solid #334155;">مكررات</th>
            </tr>
          </thead>
          <tbody>${rowsHtml}${totHtml}</tbody>
        </table>`;

      pages.push(this.pdfPageShell(
        kpiBar + tableHtml,
        'الملخص المجمّع لحسابات المناديب (هوية بيتك + منشر)',
        `الفترة: ${rep.periodLabel} · هوية بيتك: ${rep.hbSheetName} · منشر: ${rep.msSheetName}`,
        logos,
        'دليل الأسعار — هوية بيتك: عادي 20/10 · إضاءة 25/20 | منشر: حديدي 30/20 · صندوق 20 · قديم 20',
        `ملخص صفحة ${ci + 1} من ${chunks.length}`
      ));
    });
    return pages;
  },

  buildDelegatePagesHtml(d, rep, logos) {
    const pages = [];
    const perPage = 16;

    // صفحة الغلاف/الملخص الأولى للمندوب (ملخص الشركتين + بداية أول جدول)
    const summaryBlock = `
      <div style="display:grid;grid-template-columns:1fr 1fr 0.9fr;gap:10px;margin-bottom:12px;">
        <div style="border:1.5px solid #1C2B45;border-radius:8px;overflow:hidden;">
          <div style="background:#1C2B45;color:#fff;padding:5px 10px;font-weight:700;font-size:11.5px;display:flex;justify-content:space-between;">
            <span>ملخص هوية بيتك</span><span>${this.formatMoney(d.hb.total)} ر.س</span>
          </div>
          <table style="width:100%;border-collapse:collapse;font-size:10px;text-align:center;">
            <tr style="background:#EEF2F7;font-weight:700;"><td style="border:1px solid #CBD5E1;padding:3px;">البند</td><td style="border:1px solid #CBD5E1;padding:3px;">عدد</td><td style="border:1px solid #CBD5E1;padding:3px;">إجمالي</td></tr>
            <tr><td style="border:1px solid #CBD5E1;padding:3px;">عادي فردي (20)</td><td style="border:1px solid #CBD5E1;padding:3px;">${d.hb.sn}</td><td style="border:1px solid #CBD5E1;padding:3px;">${this.formatMoney(d.hb.snTot)}</td></tr>
            <tr><td style="border:1px solid #CBD5E1;padding:3px;">عادي مكرر (10)</td><td style="border:1px solid #CBD5E1;padding:3px;">${d.hb.rn}</td><td style="border:1px solid #CBD5E1;padding:3px;">${this.formatMoney(d.hb.rnTot)}</td></tr>
            <tr><td style="border:1px solid #CBD5E1;padding:3px;">إضاءة فردي (25)</td><td style="border:1px solid #CBD5E1;padding:3px;">${d.hb.sl}</td><td style="border:1px solid #CBD5E1;padding:3px;">${this.formatMoney(d.hb.slTot)}</td></tr>
            <tr><td style="border:1px solid #CBD5E1;padding:3px;">إضاءة مكرر (20)</td><td style="border:1px solid #CBD5E1;padding:3px;">${d.hb.rl}</td><td style="border:1px solid #CBD5E1;padding:3px;">${this.formatMoney(d.hb.rlTot)}</td></tr>
          </table>
        </div>

        <div style="border:1.5px solid #3D2314;border-radius:8px;overflow:hidden;">
          <div style="background:#3D2314;color:#fff;padding:5px 10px;font-weight:700;font-size:11.5px;display:flex;justify-content:space-between;">
            <span>ملخص منشر</span><span>${this.formatMoney(d.ms.total)} ر.س</span>
          </div>
          <table style="width:100%;border-collapse:collapse;font-size:10px;text-align:center;">
            <tr style="background:#F6EFEA;font-weight:700;"><td style="border:1px solid #CBD5E1;padding:3px;">البند</td><td style="border:1px solid #CBD5E1;padding:3px;">عدد</td><td style="border:1px solid #CBD5E1;padding:3px;">إجمالي</td></tr>
            <tr><td style="border:1px solid #CBD5E1;padding:3px;">حديدي أساسي (30)</td><td style="border:1px solid #CBD5E1;padding:3px;">${d.ms.hFirst}</td><td style="border:1px solid #CBD5E1;padding:3px;">${this.formatMoney(d.ms.hFirstTot)}</td></tr>
            <tr><td style="border:1px solid #CBD5E1;padding:3px;">حديدي مكرر (20)</td><td style="border:1px solid #CBD5E1;padding:3px;">${d.ms.hRep}</td><td style="border:1px solid #CBD5E1;padding:3px;">${this.formatMoney(d.ms.hRepTot)}</td></tr>
            <tr><td style="border:1px solid #CBD5E1;padding:3px;">صندوق (20)</td><td style="border:1px solid #CBD5E1;padding:3px;">${d.ms.sandooq}</td><td style="border:1px solid #CBD5E1;padding:3px;">${this.formatMoney(d.ms.sandooqTot)}</td></tr>
            <tr><td style="border:1px solid #CBD5E1;padding:3px;">قبل 21/7 (20)</td><td style="border:1px solid #CBD5E1;padding:3px;">${d.ms.oldCnt}</td><td style="border:1px solid #CBD5E1;padding:3px;">${this.formatMoney(d.ms.oldTot)}</td></tr>
          </table>
        </div>

        <div style="border:2px solid #B88A44;border-radius:8px;background:#FAF4EA;padding:10px;display:flex;flex-direction:column;justify-content:center;text-align:center;">
          <div style="font-size:11px;color:#856125;font-weight:700;">${rep.deductFinance ? 'الصافي المستحق للشركتين' : 'الإجمالي المجمّع للشركتين'}</div>
          <div style="font-size:24px;font-weight:800;color:#1C2B45;margin:4px 0;">${this.formatMoney(rep.deductFinance ? d.combinedNet : d.combinedGross)} ر.س</div>
          <div style="font-size:10px;color:#4D596D;">${d.totalRows} طلب · ${d.totalQty} قطعة · ${d.totalDupRows} صف مكرر</div>
          ${d.financePendingAmt > 0 ? `<div style="margin-top:5px;font-size:10px;color:#92400E;background:#FEF3C7;border-radius:4px;padding:2px 6px;">معلّق مراجعة_المالية: ${this.formatMoney(d.financePendingAmt)} ر.س ${rep.deductFinance ? '(مخصوم)' : '(معاينة)'}</div>` : ''}
        </div>
      </div>`;

    const makeOrderTable = (company, list, offset) => {
      const isMs = company === 'ms';
      const headBg = isMs ? '#3D2314' : '#1C2B45';
      const rHtml = list.map((r, idx) => `
        <tr style="background:${r.dupColor || (idx % 2 === 1 ? '#F8FAFC' : '#fff')};">
          <td style="border:1px solid #64748B;padding:3.5px;">${offset + idx + 1}</td>
          <td style="border:1px solid #64748B;padding:3.5px;font-weight:700;direction:ltr;">${HB.escapeHtml(r.orderNumber)}</td>
          <td style="border:1px solid #64748B;padding:3.5px;">${HB.escapeHtml(r.nOrder)}</td>
          <td style="border:1px solid #64748B;padding:3.5px;">${HB.escapeHtml(r.installDate)}</td>
          <td style="border:1px solid #64748B;padding:3.5px;text-align:right;max-width:190px;overflow:hidden;">${HB.escapeHtml(r.address).slice(0, 48)}</td>
          <td style="border:1px solid #64748B;padding:3.5px;">${HB.escapeHtml(isMs ? r.designLabel : (r.design || '—'))}</td>
          <td style="border:1px solid #64748B;padding:3.5px;font-weight:700;">${r.qty}</td>
          <td style="border:1px solid #64748B;padding:3.5px;">${HB.escapeHtml(r.rateLabel)}</td>
          <td style="border:1px solid #64748B;padding:3.5px;${r.isDiffBatchDup ? 'font-weight:800;color:#92400E;' : ''}">${HB.escapeHtml(r.dupLabel)}</td>
          <td style="border:1px solid #64748B;padding:3.5px;direction:ltr;font-size:9px;">${HB.escapeHtml(r.formula)}</td>
          <td style="border:1px solid #64748B;padding:3.5px;font-weight:800;">${this.formatMoney(r.calcCost)}</td>
        </tr>`).join('');

      return `
        <div style="font-weight:800;font-size:11.5px;color:${headBg};margin:4px 0;">
          ${isMs ? 'طلبات منشر' : 'طلبات هوية بيتك'} (${offset + 1} - ${offset + list.length}) — المكررات ملوّنة بلون واحد لكل رقم طلب
        </div>
        <table style="width:100%;border-collapse:collapse;font-size:9.3px;text-align:center;">
          <thead>
            <tr>
              <th style="background:${headBg};color:#fff;padding:4px;border:1px solid #334155;">م</th>
              <th style="background:${headBg};color:#fff;padding:4px;border:1px solid #334155;">رقم الطلب</th>
              <th style="background:${headBg};color:#fff;padding:4px;border:1px solid #334155;">الدفعة</th>
              <th style="background:${headBg};color:#fff;padding:4px;border:1px solid #334155;">تاريخ التركيب</th>
              <th style="background:${headBg};color:#fff;padding:4px;border:1px solid #334155;">العنوان</th>
              <th style="background:${headBg};color:#fff;padding:4px;border:1px solid #334155;">النوع</th>
              <th style="background:${headBg};color:#fff;padding:4px;border:1px solid #334155;">كمية</th>
              <th style="background:${headBg};color:#fff;padding:4px;border:1px solid #334155;">التسعيرة</th>
              <th style="background:${headBg};color:#fff;padding:4px;border:1px solid #334155;">حالة التكرار</th>
              <th style="background:${headBg};color:#fff;padding:4px;border:1px solid #334155;">تفاصيل الحسبة</th>
              <th style="background:${headBg};color:#fff;padding:4px;border:1px solid #334155;">المبلغ</th>
            </tr>
          </thead>
          <tbody>${rHtml}</tbody>
        </table>`;
    };

    // تجهيز قائمة الأجزاء المرتبة (هوية بيتك ثم منشر)
    const sections = [];
    if (d.hb.rows.length) sections.push({ company: 'hb', rows: d.hb.rows });
    if (d.ms.rows.length) sections.push({ company: 'ms', rows: d.ms.rows });

    if (!sections.length) {
      pages.push(this.pdfPageShell(summaryBlock + '<div style="text-align:center;padding:40px;color:#64748B;">لا توجد طلبات منجزة.</div>', `كشف حساب المندوب: ${d.name}`, rep.periodLabel, logos, '', ''));
      return pages;
    }

    let firstPageUsed = false;
    sections.forEach((sec) => {
      let idx = 0;
      while (idx < sec.rows.length) {
        const cap = !firstPageUsed ? 11 : perPage;
        const slice = sec.rows.slice(idx, idx + cap);
        const isLastSection = sec === sections[sections.length - 1];
        const isLastSlice = idx + cap >= sec.rows.length;
        const sigBlock = isLastSection && isLastSlice ? `
          <div style="display:flex;justify-content:space-around;margin-top:16px;font-size:11px;font-weight:700;color:#1C2B45;">
            <div style="text-align:center;"><div>توقيع المندوب (${HB.escapeHtml(d.name)})</div><div style="margin-top:18px;border-top:1px dashed #64748B;width:180px;"></div></div>
            <div style="text-align:center;"><div>المراجعة المالية</div><div style="margin-top:18px;border-top:1px dashed #64748B;width:180px;"></div></div>
            <div style="text-align:center;"><div>اعتماد الإدارة</div><div style="margin-top:18px;border-top:1px dashed #64748B;width:180px;"></div></div>
          </div>` : '';

        const body = (!firstPageUsed ? summaryBlock : '') + makeOrderTable(sec.company, slice, idx) + sigBlock;
        pages.push({
          body,
          title: `كشف حساب المندوب: ${d.name}`,
          sub: `${rep.periodLabel} · هوية بيتك (${this.formatMoney(d.hb.total)}) + منشر (${this.formatMoney(d.ms.total)}) = ${this.formatMoney(d.combinedGross)} ر.س`
        });
        firstPageUsed = true;
        idx += cap;
      }
    });

    return pages.map((p, i) => this.pdfPageShell(
      p.body,
      p.title,
      p.sub,
      logos,
      `المندوب: ${d.name} — الصفوف الملوّنة بنفس اللون تعني طلب مكرر لنفس الرقم`,
      `صفحة ${i + 1} من ${pages.length}`
    ));
  },

  async buildPdfBlob(delegatesSubset, includeOverview = true, onProgress = null) {
    const rep = this.state.report;
    const [hbLogo, msLogo] = await Promise.all([
      HB.loadLogoDataUrl().catch(() => ''),
      HB.loadMansharLogoDataUrl().catch(() => '')
    ]);
    const logos = { hb: hbLogo, ms: msLogo };

    const allHtmlPages = [];
    if (includeOverview) {
      allHtmlPages.push(...this.buildOverviewPagesHtml(rep, logos));
    }
    delegatesSubset.forEach(d => {
      allHtmlPages.push(...this.buildDelegatePagesHtml(d, rep, logos));
    });

    const { jsPDF } = window.jspdf;
    const pdf = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
    for (let i = 0; i < allHtmlPages.length; i++) {
      if (onProgress) onProgress(i + 1, allHtmlPages.length);
      await this.renderPageToPdf(pdf, allHtmlPages[i], i === 0);
    }
    return pdf.output('blob');
  },

  async downloadMasterPdf() {
    const rep = this.state.report;
    if (!rep?.delegates?.length) return;
    HB.setLoading('combo-loading', 'combo-loading-text', true, 'جاري إنشاء ملف PDF الشامل (الملخص + كل المناديب)...');
    try {
      const blob = await this.buildPdfBlob(rep.delegates, true, (cur, tot) => {
        const txt = document.getElementById('combo-loading-text');
        if (txt) txt.textContent = `جاري رسم صفحات PDF الشامل: ${cur} من ${tot}...`;
      });
      HB.downloadBlob(blob, `كشف_الحسابات_المجمعة_الشامل_${this.safeFilename(rep.periodLabel)}_${HB.todayISO()}.pdf`);
      HB.toast('تم تحميل ملف PDF الشامل بنجاح ✅', 'success');
    } catch (err) {
      console.error(err);
      HB.toast('حدث خطأ أثناء إنشاء PDF الشامل.', 'error');
    } finally {
      HB.setLoading('combo-loading', 'combo-loading-text', false);
    }
  },

  async downloadSingleDelegatePdf() {
    const d = this.getSelectedDelegate();
    if (!d) return;
    HB.setLoading('combo-loading', 'combo-loading-text', true, `جاري إنشاء PDF تفصيلي للمندوب ${d.name}...`);
    try {
      const blob = await this.buildPdfBlob([d], false);
      HB.downloadBlob(blob, `حساب_${this.safeFilename(d.name)}_${HB.todayISO()}.pdf`);
      HB.toast(`تم تحميل PDF المندوب ${d.name} ✅`, 'success');
    } catch (err) {
      HB.toast('تعذّر إنشاء PDF المندوب.', 'error');
    } finally {
      HB.setLoading('combo-loading', 'combo-loading-text', false);
    }
  },

  async downloadDelegatesPdfZip() {
    const rep = this.state.report;
    if (!rep?.delegates?.length) return;
    HB.setLoading('combo-loading', 'combo-loading-text', true, 'جاري تجهيز ملف ZIP يحتوي على PDF منفصل لكل مندوب...');
    try {
      const filesList = [];
      const txt = document.getElementById('combo-loading-text');
      if (txt) txt.textContent = 'جاري إنشاء ملف الملخص التنفيذي...';
      const ovBlob = await this.buildPdfBlob([], true);
      filesList.push({ name: '00_الملخص_التنفيذي_للشركتين.pdf', blob: ovBlob });

      for (let i = 0; i < rep.delegates.length; i++) {
        const d = rep.delegates[i];
        if (txt) txt.textContent = `جاري إنشاء PDF (${i + 1}/${rep.delegates.length}): ${d.name}...`;
        const b = await this.buildPdfBlob([d], false);
        const num = String(i + 1).padStart(2, '0');
        filesList.push({ name: `${num}_${this.safeFilename(d.name)}_حساب_مفصل.pdf`, blob: b });
      }
      await HB.downloadZip(filesList, `تقارير_المناديب_PDF_${this.safeFilename(rep.periodLabel)}_${HB.todayISO()}.zip`);
      HB.toast(`تم تحميل ZIP يحتوي على ${filesList.length} ملف PDF ✅`, 'success');
    } catch (err) {
      console.error(err);
      HB.toast('تعذّر إنشاء ملف ZIP.', 'error');
    } finally {
      HB.setLoading('combo-loading', 'combo-loading-text', false);
    }
  },

  // ==================== طباعة / PDF أصلي Vector عبر المتصفح ====================
  buildPrintHtmlForDelegate(d, rep) {
    const makeRows = (rows, isMs) => rows.map((r, i) => `
      <tr style="background:${r.dupColor || '#fff'};break-inside:avoid;">
        <td>${i + 1}</td>
        <td style="direction:ltr;font-weight:700;">${HB.escapeHtml(r.orderNumber)}</td>
        <td>${HB.escapeHtml(r.nOrder)}</td>
        <td>${HB.escapeHtml(r.installDate)}</td>
        <td style="text-align:right;">${HB.escapeHtml(r.address)}</td>
        <td>${HB.escapeHtml(isMs ? r.designLabel : (r.design || '—'))}</td>
        <td><strong>${r.qty}</strong></td>
        <td>${HB.escapeHtml(r.rateLabel)}</td>
        <td>${HB.escapeHtml(r.dupLabel)}</td>
        <td style="direction:ltr;">${HB.escapeHtml(r.formula)}</td>
        <td><strong>${this.formatMoney(r.calcCost)}</strong></td>
      </tr>`).join('');

    return `
      <div style="page-break-after:always;margin-bottom:18px;">
        <div style="display:flex;justify-content:space-between;border-bottom:3px solid #1C2B45;padding-bottom:6px;margin-bottom:10px;">
          <div><h2 style="margin:0;color:#1C2B45;">كشف حساب: ${HB.escapeHtml(d.name)}</h2><small>${HB.escapeHtml(rep.periodLabel)}</small></div>
          <div style="text-align:left;">
            <div>هوية بيتك: <strong>${this.formatMoney(d.hb.total)} ر.س</strong> | منشر: <strong>${this.formatMoney(d.ms.total)} ر.س</strong></div>
            <div style="font-size:15px;color:#856125;font-weight:800;">الإجمالي المجمّع: ${this.formatMoney(d.combinedGross)} ر.س ${rep.deductFinance ? `| الصافي: ${this.formatMoney(d.combinedNet)} ر.س` : ''}</div>
          </div>
        </div>
        ${d.hb.rows.length ? `<h4 style="margin:8px 0 4px;color:#1C2B45;">هوية بيتك (${d.hb.rows.length} صف · ${d.hb.qty} قطعة)</h4>
          <table><thead><tr><th>م</th><th>رقم الطلب</th><th>الدفعة</th><th>تاريخ التركيب</th><th>العنوان</th><th>التصميم</th><th>كمية</th><th>التسعيرة</th><th>التكرار</th><th>الحسبة</th><th>المبلغ</th></tr></thead><tbody>${makeRows(d.hb.rows, false)}</tbody></table>` : ''}
        ${d.ms.rows.length ? `<h4 style="margin:12px 0 4px;color:#3D2314;">منشر (${d.ms.rows.length} صف · ${d.ms.qty} قطعة)</h4>
          <table><thead><tr><th style="background:#3D2314;">م</th><th style="background:#3D2314;">رقم الطلب</th><th style="background:#3D2314;">الدفعة</th><th style="background:#3D2314;">تاريخ التركيب</th><th style="background:#3D2314;">العنوان</th><th style="background:#3D2314;">النوع</th><th style="background:#3D2314;">كمية</th><th style="background:#3D2314;">التسعيرة</th><th style="background:#3D2314;">التكرار</th><th style="background:#3D2314;">الحسبة</th><th style="background:#3D2314;">المبلغ</th></tr></thead><tbody>${makeRows(d.ms.rows, true)}</tbody></table>` : ''}
      </div>`;
  },

  openMasterPrintWindow() {
    const rep = this.state.report;
    if (!rep?.delegates?.length) return;
    const html = rep.delegates.map(d => this.buildPrintHtmlForDelegate(d, rep)).join('');
    HB.openPrintWindow(`الحسابات المجمّعة — ${rep.periodLabel}`, html, true);
  },

  openSingleDelegatePrintWindow() {
    const d = this.getSelectedDelegate();
    if (!d) return;
    HB.openPrintWindow(`حساب المندوب — ${d.name}`, this.buildPrintHtmlForDelegate(d, this.state.report), true);
  }
};
