/* ==========================================================================
   الإعدادات المشتركة والأدوات المساعدة — هوية بيتك
   ========================================================================== */

window.HB = window.HB || {};

HB.DEFAULTS = {
  bridgeUrl: '',
  secret: '',
  factoryId: '15jzhnQ3jv5U90C_rr6jkB7pG2dV8AHufyzOKJvAQ3Zg',
  installId: '1JlEVifmJnsiDvieYlsfgJKO9nDJRq5CXjhBgRXFZRBM',
  repsLogId: '1XTJG0o99BLEe-Njcync4NXiU77Fhrv41yfSO-X8wLBc',
  mansharAllDataId: '1iLGsq5wLwhp6R6hzDnwpBtS5cC7Pe2obCwRa4sNgab4',
  mansharDisId: '15hbK2BOumyrd_1ZvI0Bew8q2gAR3fpVOHgC0rcisNrE',
  mansharUploadId: '1Z85U8FipdiE3cGHkcLEOwgRkfWtjh93jV5wZpl4p6Uk',
  mansharInstallLogId: '1LBr9OE9u6wQp-_bKUjZPHcU-dWwroJZ_g2DY2WYOQkM'
};

HB.STORAGE_KEY = 'hawiya_baytak_hub_settings_v1';

// ألوان تمييز الطلبات المتعددة الصفوف (أكثر من منتج في نفس الطلب)
HB.MULTI_ROW_PALETTE = [
  '#FFF2CC', // صفّين - أصفر فاتح
  '#DDEBF7', // 3 صفوف - أزرق سماوي فاتح
  '#E2EFDA', // 4 صفوف - أخضر فاتح
  '#FCE4D6', // 5 صفوف - مشمشي فاتح
  '#E8DFF5'  // أكثر - بنفسجي باهت
];

HB.COMPANY = {
  name: 'مؤسسة هوية بيتك',
  country: 'المملكة العربية السعودية، الرياض',
  address: 'المعيقلية، الديرة، SA',
  vat: 'الرقم الضريبي: 310236446600003',
  email: 'hwytbytk@gmail.com',
  phone: '+966 54 478 2301'
};

HB.getSettings = function () {
  try {
    const raw = localStorage.getItem(HB.STORAGE_KEY);
    if (!raw) return { ...HB.DEFAULTS };
    const parsed = JSON.parse(raw);
    return { ...HB.DEFAULTS, ...parsed };
  } catch (e) {
    return { ...HB.DEFAULTS };
  }
};

HB.saveSettings = function (cfg) {
  const merged = { ...HB.DEFAULTS, ...cfg };
  localStorage.setItem(HB.STORAGE_KEY, JSON.stringify(merged));
  HB.updateBridgeStatusUI();
  return merged;
};

HB.updateBridgeStatusUI = function () {
  const cfg = HB.getSettings();
  const dot = document.getElementById('bridge-dot');
  const lbl = document.getElementById('bridge-label');
  if (!dot || !lbl) return;
  dot.classList.add('online');
  if (cfg.bridgeUrl && cfg.bridgeUrl.startsWith('http')) {
    lbl.textContent = 'متصل لايف (قراءة + كتابة)';
  } else {
    lbl.textContent = HB._lastSyncTime
      ? `قراءة لايف · ${HB._lastSyncTime}`
      : 'قراءة لايف تلقائية';
  }
};

HB.toast = function (message, type = 'info', duration = 3800) {
  const container = document.getElementById('toast-container');
  if (!container) return;
  const el = document.createElement('div');
  el.className = `toast ${type}`;
  el.textContent = message;
  container.appendChild(el);
  setTimeout(() => {
    el.style.opacity = '0';
    el.style.transition = 'opacity 0.25s ease';
    setTimeout(() => el.remove(), 260);
  }, duration);
};

HB.setLoading = function (barId, textId, active, msg) {
  const bar = document.getElementById(barId);
  const txt = document.getElementById(textId);
  if (bar) bar.classList.toggle('active', Boolean(active));
  if (txt && msg) txt.textContent = msg;
};

HB.escapeHtml = function (str) {
  return String(str == null ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
};

HB.cleanOrderNum = function (val) {
  if (val == null) return '';
  let s = String(val).trim();
  if (!s || s.toLowerCase() === 'nan' || s.toLowerCase() === 'none') return '';
  // معالجة الصيغة العلمية أو .0
  if (/^\d+(\.\d+)?[eE]\+?\d+$/.test(s)) {
    const n = Number(s);
    if (!Number.isNaN(n) && Number.isFinite(n)) return String(Math.round(n));
  }
  return s.replace(/\.0+$/, '');
};

HB.formatPhone = function (val) {
  if (val == null) return '';
  let s = String(val).trim();
  if (!s || s.toLowerCase() === 'nan' || s.toLowerCase() === 'none') return '';
  if (/^\d+(\.\d+)?[eE]\+?\d+$/.test(s)) {
    const n = Number(s);
    if (!Number.isNaN(n)) s = String(Math.round(n));
  }
  s = s.replace(/\.0+$/, '').replace(/[^\d+]/g, '');
  s = s.replace(/^\+?966/, '');
  if (s.startsWith('5')) s = '966' + s;
  else if (s.startsWith('05')) s = '966' + s.slice(1);
  return s;
};

HB.normalizeColor = function (fVal, cVal) {
  const f = String(fVal || '').toLowerCase();
  const c = String(cVal || '').toLowerCase();
  if (f.includes('فضي') || f.includes('silver')) return 'silver';
  if (f.includes('ذهبي') || f.includes('gold')) return 'gold';
  if (f.includes('اسود') || f.includes('أسود') || f.includes('black')) return 'black';
  if (c.includes('فضي') || c.includes('silver')) return 'silver';
  if (c.includes('ذهبي') || c.includes('gold')) return 'gold';
  if (c.includes('اسود') || c.includes('أسود') || c.includes('black')) return 'black';
  return '';
};

HB.hasNoteOrCustomDesign = function (text) {
  const s = String(text || '');
  return /تصميم خاص|ارسال التصميم|إرسال التصميم|اعتماد|ملاحظ|مقاس|واتس|custom|تعديل|تغيير|بديل|المقاس/.test(s);
};

HB.todayISO = function () {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
};

HB.parseFlexibleDate = function (val) {
  if (!val) return null;
  if (val instanceof Date && !Number.isNaN(val.getTime())) return val;
  if (typeof val === 'number' && val > 40000 && val < 60000) {
    // Excel serial date
    const utcMs = Math.round((val - 25569) * 86400 * 1000);
    return new Date(utcMs);
  }
  const s = String(val).trim();
  if (!s || s.toLowerCase() === 'late') return null;
  const d = new Date(s);
  if (!Number.isNaN(d.getTime())) return d;
  // Try YYYY/MM/DD or DD/MM/YYYY
  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  return null;
};

HB.formatDateISO = function (d) {
  if (!d || Number.isNaN(d.getTime())) return '';
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
};

HB.readSpreadsheetFile = function (file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: 'array', raw: true, cellDates: false });
        resolve(wb);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
};

HB.readTextFile = function (file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => resolve(String(e.target.result || ''));
    reader.onerror = reject;
    reader.readAsText(file, 'utf-8');
  });
};

HB.sheetToMatrix = function (ws) {
  return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
};

HB.matrixToObjects = function (matrix) {
  if (!matrix || matrix.length < 1) return { headers: [], rows: [] };
  const headers = matrix[0].map((h, i) => {
    const s = String(h == null ? '' : h).trim();
    return s || `COL_${i}`;
  });
  const rows = [];
  for (let i = 1; i < matrix.length; i++) {
    const r = matrix[i];
    if (!r || r.every(v => v === '' || v == null)) continue;
    const obj = { __rowIndex: i + 1 };
    headers.forEach((h, idx) => {
      obj[h] = r[idx] != null ? r[idx] : '';
    });
    rows.push(obj);
  }
  return { headers, rows };
};

HB.loadLogoDataUrl = async function () {
  if (HB._logoDataUrl) return HB._logoDataUrl;
  try {
    const res = await fetch('assets/logo1.png');
    if (!res.ok) return '';
    const blob = await res.blob();
    return await new Promise((resolve) => {
      const fr = new FileReader();
      fr.onload = () => {
        HB._logoDataUrl = fr.result;
        resolve(fr.result);
      };
      fr.onerror = () => resolve('');
      fr.readAsDataURL(blob);
    });
  } catch (e) {
    return '';
  }
};

HB.loadMansharLogoDataUrl = async function () {
  if (HB._mansharLogoDataUrl) return HB._mansharLogoDataUrl;
  try {
    const res = await fetch('assets/manshar-logo1.png');
    if (!res.ok) return '';
    const blob = await res.blob();
    return await new Promise((resolve) => {
      const fr = new FileReader();
      fr.onload = () => {
        HB._mansharLogoDataUrl = fr.result;
        resolve(fr.result);
      };
      fr.onerror = () => resolve('');
      fr.readAsDataURL(blob);
    });
  } catch (e) {
    return '';
  }
};

HB.bindUploadBox = function (boxId, inputId, labelId, onPick) {
  const box = document.getElementById(boxId);
  const input = document.getElementById(inputId);
  const label = document.getElementById(labelId);
  if (!box || !input) return;

  const updateUI = (file) => {
    if (file) {
      box.classList.add('has-file');
      if (label) label.textContent = `✓ ${file.name}`;
    } else {
      box.classList.remove('has-file');
    }
  };

  input.addEventListener('change', () => {
    const file = input.files[0] || null;
    updateUI(file);
    if (onPick) onPick(file);
  });

  ['dragenter', 'dragover'].forEach(ev => {
    box.addEventListener(ev, (e) => {
      e.preventDefault();
      box.classList.add('dragover');
    });
  });
  ['dragleave', 'drop'].forEach(ev => {
    box.addEventListener(ev, (e) => {
      e.preventDefault();
      box.classList.remove('dragover');
    });
  });
  box.addEventListener('drop', (e) => {
    const file = e.dataTransfer?.files?.[0];
    if (file) {
      const dt = new DataTransfer();
      dt.items.add(file);
      input.files = dt.files;
      updateUI(file);
      if (onPick) onPick(file);
    }
  });
};

HB.renderTable = function (tableEl, columns, rows, opts = {}) {
  if (!tableEl) return;
  const thead = tableEl.querySelector('thead');
  const tbody = tableEl.querySelector('tbody');
  thead.innerHTML = '<tr>' + columns.map(c => `<th>${HB.escapeHtml(c.label)}</th>`).join('') + '</tr>';

  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="${columns.length}" style="padding:24px;color:var(--text-muted);">لا توجد بيانات للعرض</td></tr>`;
    return;
  }

  const maxRows = opts.maxRows || 500;
  const sliced = rows.slice(0, maxRows);
  let html = '';
  for (const r of sliced) {
    const cls = opts.rowClass ? (opts.rowClass(r) || '') : '';
    const bg = opts.rowBg ? opts.rowBg(r) : '';
    const styleAttr = bg ? ` style="background:${bg};"` : '';
    html += `<tr class="${cls}"${styleAttr}>` + columns.map(c => {
      const val = c.render ? c.render(r) : HB.escapeHtml(r[c.key] != null ? r[c.key] : '');
      const tdStyle = c.cellStyle ? ` style="${c.cellStyle(r)}"` : '';
      return `<td${tdStyle}>${val}</td>`;
    }).join('') + '</tr>';
  }
  if (rows.length > maxRows) {
    html += `<tr><td colspan="${columns.length}" style="background:#F8FAFC;color:var(--text-muted);font-weight:700;">تم عرض أول ${maxRows} صف من أصل ${rows.length} (الملف المُصدّر يحتوي على كل الصفوف)</td></tr>`;
  }
  if (opts.totalRowHtml) {
    html += opts.totalRowHtml;
  }
  tbody.innerHTML = html;
};

HB.renderKpis = function (containerId, items) {
  const el = document.getElementById(containerId);
  if (!el) return;
  el.innerHTML = items.map(it => `
    <div class="kpi ${it.variant || ''}">
      <div class="kpi-label">${HB.escapeHtml(it.label)}</div>
      <div class="kpi-value">${HB.escapeHtml(it.value)}</div>
    </div>
  `).join('');
};

HB.bindSelectWithCustom = function (selectId, customId, onChange) {
  const sel = document.getElementById(selectId);
  const custom = document.getElementById(customId);
  if (!sel) return;
  sel.addEventListener('change', () => {
    if (custom) {
      if (sel.value === '__custom__') {
        custom.classList.remove('hidden');
        custom.focus();
      } else {
        custom.classList.add('hidden');
      }
    }
    if (onChange) onChange(HB.getSelectValue(selectId, customId));
  });
  if (custom && onChange) {
    custom.addEventListener('input', () => onChange(custom.value.trim()));
  }
};

HB.getSelectValue = function (selectId, customId) {
  const sel = document.getElementById(selectId);
  if (!sel) return '';
  if (sel.value === '__custom__') {
    const custom = document.getElementById(customId);
    return custom ? custom.value.trim() : '';
  }
  return sel.value.trim();
};

HB.populateTabSelect = function (selectId, sheets, excludeSet = null) {
  const sel = document.getElementById(selectId);
  if (!sel) return 0;
  const prev = sel.value;
  const filtered = excludeSet
    ? sheets.filter(s => !excludeSet.has(String(s.name).trim().toLowerCase()))
    : sheets;

  sel.innerHTML = filtered.map(s => {
    const label = s.rows != null ? `${s.name} (${s.rows} صف)` : s.name;
    return `<option value="${HB.escapeHtml(s.name)}">${HB.escapeHtml(label)}</option>`;
  }).join('') + '<option value="__custom__">+ تاب جديد / اسم آخر...</option>';

  if (prev && filtered.some(s => s.name === prev)) sel.value = prev;
  else if (filtered.length) sel.value = filtered[0].name;
  sel.dispatchEvent(new Event('change'));
  return filtered.length;
};

HB.syncAllLiveTabs = async function (showToast = false) {
  if (HB._syncInFlight) return;
  HB._syncInFlight = true;
  try {
    const excludeInstall = new Set(['باسورد', 'password', 'تباديل', 'نواقص']);
    const excludeMansharDis = new Set(['باسورد', 'password', 'نواقص', 'account_exports', 'account_exports_data', 'تقرير التركيبات', 'الطلبات_الإضافية', 'sheet11']);
    const [facSheets, instSheets, msAllSheets, msDisSheets, msLogSheets] = await Promise.all([
      HB.Bridge.listSheets('factory').catch(() => null),
      HB.Bridge.listSheets('install').catch(() => null),
      HB.Bridge.listSheets('mansharAllData').catch(() => null),
      HB.Bridge.listSheets('mansharDis').catch(() => null),
      HB.Bridge.listSheets('mansharInstallLog').catch(() => null)
    ]);

    if (facSheets && facSheets.length) {
      // عرض أحدث تاب أولاً (مثل 22، 21.. ثم all) لسهولة الاختيار
      const orderedFac = [...facSheets].sort((a, b) => {
        if (a.name === 'all') return 1;
        if (b.name === 'all') return -1;
        const na = Number(a.name), nb = Number(b.name);
        if (!Number.isNaN(na) && !Number.isNaN(nb)) return nb - na;
        return 0;
      });
      HB.populateTabSelect('sort-sheet-name', orderedFac);
    }

    if (instSheets && instSheets.length) {
      HB.populateTabSelect('acc-sheet-name', instSheets, excludeInstall);
      HB.populateTabSelect('qual-sheet-name', instSheets, excludeInstall);
      HB.populateTabSelect('hb-rate-sheet-name', instSheets, excludeInstall);
      HB.populateTabSelect('combo-hb-sheet', instSheets, excludeInstall);
    }

    if (msAllSheets && msAllSheets.length) {
      HB.populateTabSelect('ms-sort-sheet-name', msAllSheets);
    }

    if (msDisSheets && msDisSheets.length) {
      HB.populateTabSelect('ms-acc-sheet-name', msDisSheets, excludeMansharDis);
      HB.populateTabSelect('combo-ms-sheet', msDisSheets, excludeMansharDis);
      if (document.getElementById('ms-rate-source')?.value === 'dis') {
        HB.populateTabSelect('ms-rate-sheet-name', msDisSheets, excludeMansharDis);
      }
    }

    if (msLogSheets && msLogSheets.length) {
      const finTabs = msLogSheets.filter(s => ['مراجعة_المالية', 'Sheet7', 'التحصيل'].includes(s.name));
      HB.populateTabSelect('ms-fin-sheet-name', finTabs.length ? finTabs : msLogSheets, new Set(['المستخدمين']));
      if (document.getElementById('ms-rate-source')?.value !== 'dis') {
        const rateTabs = msLogSheets.filter(s => ['Sheet1', 'Sheet2'].includes(s.name));
        HB.populateTabSelect('ms-rate-sheet-name', rateTabs.length ? rateTabs : msLogSheets, new Set(['المستخدمين']));
      }
    }

    if (facSheets || instSheets || msAllSheets || msDisSheets || msLogSheets) {
      const now = new Date();
      HB._lastSyncTime = now.toTimeString().slice(0, 8);
      HB.updateBridgeStatusUI();
      if (showToast) {
        HB.toast('تم تحديث قوائم كل الشيتات (هوية بيتك + منشر) لايف ✅', 'success');
      }
    }
  } finally {
    HB._syncInFlight = false;
  }
};
