/* ==========================================================================
   جسر الاتصال الحي مع Google Sheets (Apps Script Web App + Public CSV Read)
   ========================================================================== */

window.HB = window.HB || {};

HB.Bridge = {
  isConfigured() {
    const cfg = HB.getSettings();
    return Boolean(cfg.bridgeUrl && cfg.bridgeUrl.trim().startsWith('http'));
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
    Object.entries(params).forEach(([k, v]) => {
      if (v !== undefined && v !== null) url.searchParams.set(k, String(v));
    });
    const res = await fetch(url.toString(), { method: 'GET' });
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
        repsLogId: cfg.repsLogId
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

  // قراءة مباشرة لأي تاب عام من رابط Google Sheet (fallback لو الجسر مش متفعّل)
  async readPublicSheetCsv(spreadsheetId, sheetName) {
    const url = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(spreadsheetId)}/gviz/tq?tqx=out:csv&sheet=${encodeURIComponent(sheetName)}`;
    const res = await fetch(url);
    if (!res.ok) throw new Error(`تعذّر قراءة التاب "${sheetName}" من Google Sheets (تأكّد من الاسم وصلاحية المشاركة أو اربط الجسر).`);
    const text = await res.text();
    const wb = XLSX.read(text, { type: 'string', raw: true });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const matrix = HB.sheetToMatrix(ws);
    return { headers: matrix[0] || [], rows: matrix.slice(1) };
  },

  async listSheets(target) {
    const res = await this.get('listSheets', { target });
    return res.sheets || [];
  },

  async readSheet(target, sheetName) {
    const cfg = HB.getSettings();
    if (this.isConfigured()) {
      const res = await this.get('readSheet', { target, sheet: sheetName });
      return res.data;
    }
    const id = target === 'factory' ? cfg.factoryId : (target === 'install' ? cfg.installId : cfg.repsLogId);
    const data = await this.readPublicSheetCsv(id, sheetName);
    return { sheetName, headers: data.headers, rows: data.rows };
  },

  async readLightOrders(includeDaily = true) {
    if (this.isConfigured()) {
      const res = await this.get('readLightOrders', { includeDaily: includeDaily ? 'true' : 'false' });
      return new Set((res.orders || []).map(HB.cleanOrderNum));
    }
    // fallback: read 'all' tab via public gviz CSV
    const cfg = HB.getSettings();
    const data = await this.readPublicSheetCsv(cfg.factoryId, 'all');
    const set = new Set();
    for (const r of data.rows) {
      const ord = HB.cleanOrderNum(r[1]);
      const k = String(r[10] || '').trim().toUpperCase();
      if (ord && (k === 'TRUE' || k === '1')) set.add(ord);
    }
    return set;
  }
};
