/* ==========================================================================
   جسر الاتصال الحي مع Google Sheets (قراءة لايف تلقائية + كتابة عبر Apps Script)
   ========================================================================== */

window.HB = window.HB || {};

HB.Bridge = {
  isConfigured() {
    const cfg = HB.getSettings();
    return Boolean(cfg.bridgeUrl && cfg.bridgeUrl.trim().startsWith('http'));
  },

  getSheetIdByTarget(target) {
    const cfg = HB.getSettings();
    if (target === 'factory') return cfg.factoryId;
    if (target === 'install') return cfg.installId;
    if (target === 'repsLog') return cfg.repsLogId;
    if (target === 'mansharAllData') return cfg.mansharAllDataId;
    if (target === 'mansharDis') return cfg.mansharDisId;
    if (target === 'mansharUpload') return cfg.mansharUploadId;
    if (target === 'mansharInstallLog') return cfg.mansharInstallLogId;
    return target;
  },

  async get(action, params = {}) {
    const cfg = HB.getSettings();
    if (!cfg.bridgeUrl) throw new Error('لم يتم ضبط رابط جسر Google Sheets في صفحة الإعدادات بعد.');
    const url = new URL(cfg.bridgeUrl.trim());
    url.searchParams.set('action', action);
    if (cfg.secret) url.searchParams.set('secret', cfg.secret);
    url.searchParams.set('factoryId', cfg.factoryId);
    url.searchParams.set('installId', cfg.installId);
    url.searchParams.set('repsLogId', cfg.repsLogId);
    url.searchParams.set('mansharAllDataId', cfg.mansharAllDataId);
    url.searchParams.set('mansharDisId', cfg.mansharDisId);
    url.searchParams.set('mansharUploadId', cfg.mansharUploadId);
    url.searchParams.set('mansharInstallLogId', cfg.mansharInstallLogId);
    url.searchParams.set('_t', String(Date.now()));
    Object.entries(params).forEach(([k, v]) => {
      if (v !== undefined && v !== null) url.searchParams.set(k, String(v));
    });
    const res = await fetch(url.toString(), { method: 'GET', cache: 'no-store' });
    const json = await res.json();
    if (!json.ok) throw new Error(json.error || 'فشل الاتصال بالجسر');
    return json;
  },

  async post(action, payload = {}) {
    const cfg = HB.getSettings();
    if (!cfg.bridgeUrl) throw new Error('لم يتم ضبط رابط جسر Google Sheets في صفحة الإعدادات أولاً.');
    const body = {
      action,
      secret: cfg.secret || '',
      ids: {
        factoryId: cfg.factoryId,
        installId: cfg.installId,
        repsLogId: cfg.repsLogId,
        mansharAllDataId: cfg.mansharAllDataId,
        mansharDisId: cfg.mansharDisId,
        mansharUploadId: cfg.mansharUploadId,
        mansharInstallLogId: cfg.mansharInstallLogId
      },
      ...payload
    };
    // استخدام text/plain لتفادي طلب OPTIONS Preflight مع Google Apps Script
    const res = await fetch(cfg.bridgeUrl.trim(), {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(body)
    });
    const json = await res.json();
    if (!json.ok) throw new Error(json.error || 'فشلت العملية على Google Sheets');
    return json;
  },

  // اكتشاف أسماء كل التابات الحية تلقائياً من صفحة htmlview بدون أي إعداد
  async listPublicSheets(spreadsheetId) {
    const url = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(spreadsheetId)}/htmlview?_t=${Date.now()}`;
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) throw new Error('تعذّر قراءة قائمة التابات الحية من Google Sheets.');
    const html = await res.text();
    const regex = /items\.push\(\{name:\s*"((?:\\.|[^"\\])*)"/g;
    const names = [];
    let match;
    while ((match = regex.exec(html)) !== null) {
      let decoded = match[1];
      try {
        decoded = JSON.parse(`"${match[1]}"`);
      } catch (e) {
        // fallback as-is
      }
      if (decoded && !names.includes(decoded)) names.push(decoded);
    }
    if (!names.length) throw new Error('لم يتم العثور على أسماء تابات داخل الشيت.');
    return names.map(name => ({ name, rows: null }));
  },

  // قراءة مباشرة لأي تاب عام من رابط Google Sheet مع منع الكاش
  async readPublicSheetCsv(spreadsheetId, sheetName) {
    const url = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(spreadsheetId)}/gviz/tq?tqx=out:csv&sheet=${encodeURIComponent(sheetName)}&_t=${Date.now()}`;
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) throw new Error(`تعذّر قراءة التاب "${sheetName}" من Google Sheets.`);
    const text = await res.text();
    const wb = XLSX.read(text, { type: 'string', raw: true });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const matrix = HB.sheetToMatrix(ws);
    return { headers: matrix[0] || [], rows: matrix.slice(1) };
  },

  async listSheets(target) {
    if (this.isConfigured()) {
      try {
        const res = await this.get('listSheets', { target });
        return res.sheets || [];
      } catch (e) {
        // fallback للقراءة الحية المباشرة لو تعذّر الجسر مؤقتاً
      }
    }
    const id = this.getSheetIdByTarget(target);
    return await this.listPublicSheets(id);
  },

  async readSheet(target, sheetName) {
    if (this.isConfigured()) {
      try {
        const res = await this.get('readSheet', { target, sheet: sheetName });
        return res.data;
      } catch (e) {
        // fallback للقراءة الحية المباشرة
      }
    }
    const id = this.getSheetIdByTarget(target);
    const data = await this.readPublicSheetCsv(id, sheetName);
    return { sheetName, headers: data.headers, rows: data.rows };
  },

  async readLightOrders(includeDaily = true) {
    if (this.isConfigured()) {
      try {
        const res = await this.get('readLightOrders', { includeDaily: includeDaily ? 'true' : 'false' });
        return new Set((res.orders || []).map(HB.cleanOrderNum));
      } catch (e) {
        // fallback للقراءة الحية المباشرة
      }
    }
    const factoryId = this.getSheetIdByTarget('factory');
    let tabNames = ['all'];
    if (includeDaily) {
      try {
        const liveTabs = await this.listPublicSheets(factoryId);
        tabNames = liveTabs.map(t => t.name);
      } catch (e) {
        tabNames = ['all'];
      }
    }
    const set = new Set();
    await Promise.all(tabNames.map(async (tName) => {
      try {
        const data = await this.readPublicSheetCsv(factoryId, tName);
        for (const r of data.rows) {
          const ord = HB.cleanOrderNum(r[1]);
          const k = String(r[10] || '').trim().toUpperCase();
          if (ord && (k === 'TRUE' || k === '1')) set.add(ord);
        }
      } catch (e) {
        // تجاهل أي تاب فارغ/معطّل
      }
    }));
    return set;
  }
};
