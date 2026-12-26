/* ==========================================================================
   التحكم الرئيسي والتنقل وإعدادات الربط — منصة هوية بيتك ومنشر
   ========================================================================== */

window.HB = window.HB || {};

HB.STORE_KEY = 'hub_active_store_v1';

HB.VIEW_TITLES = {
  home: 'منصة أتمتة هوية بيتك',
  orders: 'تجهيز الطلبيات وملفات المصنع',
  sorting: 'الفرز ومتابعة التركيب',
  accounts: 'حسابات المناديب وإقفال الشهر',
  quality: 'تقرير الجودة',
  'daily-rate': 'هوية بيتك — معدل التركيب اليومي لكل مندوب',
  documents: 'إصدار المستندات الرسمية',
  'manshar-home': 'منصة أتمتة منشر',
  'manshar-orders': 'منشر — الطلبيات وسحب upload',
  'manshar-sorting': 'منشر — الفرز و Master COD',
  'manshar-accounts': 'منشر — الرواتب وإقفال الشهر',
  'manshar-finance': 'منشر — المراجعة المالية (الخصومات)',
  'manshar-daily-rate': 'منشر — معدل التركيب اليومي لكل مندوب',
  'manshar-documents': 'منشر — إصدار المستندات الرسمية (debits)',
  'combo-accounts': 'الحسابات المجمّعة (هوية بيتك + منشر)',
  settings: 'الإعدادات وربط Google Sheets'
};

HB.getActiveStore = function () {
  try {
    return localStorage.getItem(HB.STORE_KEY) === 'manshar' ? 'manshar' : 'hawiya';
  } catch (e) {
    return 'hawiya';
  }
};

HB.applyStoreUI = function (store) {
  const isManshar = store === 'manshar';
  document.body.classList.toggle('theme-manshar', isManshar);
  document.getElementById('store-btn-hawiya')?.classList.toggle('active', !isManshar);
  document.getElementById('store-btn-manshar')?.classList.toggle('active', isManshar);
  document.getElementById('nav-group-hawiya')?.classList.toggle('hidden', isManshar);
  document.getElementById('nav-group-manshar')?.classList.toggle('hidden', !isManshar);
  document.getElementById('topbar-links-hawiya')?.classList.toggle('hidden', isManshar);
  document.getElementById('topbar-links-manshar')?.classList.toggle('hidden', !isManshar);

  const logo = document.getElementById('sidebar-logo');
  const title = document.getElementById('sidebar-brand-title');
  const sub = document.getElementById('sidebar-brand-sub');
  if (logo) logo.src = isManshar ? 'assets/manshar-logo1.png' : 'assets/logo1.png';
  if (title) title.textContent = isManshar ? 'منشر' : 'هوية بيتك';
  if (sub) sub.textContent = isManshar ? 'مناشر الغسيل — الأتمتة' : 'منصة التشغيل والأتمتة';
};

HB.setStore = function (store, navigateHome = true) {
  const target = store === 'manshar' ? 'manshar' : 'hawiya';
  try { localStorage.setItem(HB.STORE_KEY, target); } catch (e) { /* ignore */ }
  HB.applyStoreUI(target);
  if (navigateHome) {
    HB.navigate(target === 'manshar' ? 'manshar-home' : 'home');
  }
};

HB.loadDocumentFrame = function (frameId, src) {
  const frame = document.getElementById(frameId);
  if (!frame || !src) return;
  if (frame.getAttribute('data-loaded-src') === src) return;
  frame.setAttribute('data-loaded-src', src);
  frame.src = src;
};

HB.initDocumentsFor = function (subtabsSelector, frameId) {
  const frame = document.getElementById(frameId);
  const btns = document.querySelectorAll(`${subtabsSelector} .subtab-btn[data-doc-src]`);
  if (!frame || !btns.length) return;

  frame.addEventListener('load', () => {
    try {
      const doc = frame.contentDocument || frame.contentWindow?.document;
      if (!doc) return;
      doc.querySelectorAll('a[href="index.html"]').forEach(el => {
        el.style.display = 'none';
      });
      if (doc.body) {
        doc.body.style.paddingTop = '10px';
      }
      const adjustHeight = () => {
        const h = Math.max(doc.documentElement?.scrollHeight || 0, doc.body?.scrollHeight || 0, 760);
        frame.style.height = `${Math.min(h + 32, 3400)}px`;
      };
      adjustHeight();
      setTimeout(adjustHeight, 300);
      setTimeout(adjustHeight, 1000);
      setTimeout(adjustHeight, 2000);
      if (window.ResizeObserver && doc.body) {
        if (frame._ro) frame._ro.disconnect();
        frame._ro = new ResizeObserver(adjustHeight);
        frame._ro.observe(doc.body);
      }
    } catch (e) {
      // تجاهل أي خطأ متصفح
    }
  });

  btns.forEach(btn => {
    btn.addEventListener('click', () => {
      btns.forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      HB.loadDocumentFrame(frameId, btn.dataset.docSrc);
    });
  });
};

HB.navigate = function (viewId) {
  if (!HB.VIEW_TITLES[viewId]) viewId = HB.getActiveStore() === 'manshar' ? 'manshar-home' : 'home';

  if (viewId.startsWith('manshar-')) {
    try { localStorage.setItem(HB.STORE_KEY, 'manshar'); } catch (e) { /* ignore */ }
    HB.applyStoreUI('manshar');
  } else if (viewId !== 'settings' && viewId !== 'combo-accounts') {
    try { localStorage.setItem(HB.STORE_KEY, 'hawiya'); } catch (e) { /* ignore */ }
    HB.applyStoreUI('hawiya');
  }

  document.querySelectorAll('.view-panel').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.nav-btn').forEach(b => b.classList.remove('active'));

  const panel = document.getElementById(`view-${viewId}`);
  const navBtn = document.getElementById(`nav-${viewId}`);
  if (panel) panel.classList.add('active');
  if (navBtn) navBtn.classList.add('active');

  document.getElementById('topbar-title').textContent = HB.VIEW_TITLES[viewId];
  history.replaceState(null, '', `#${viewId}`);

  if (viewId === 'documents') {
    const activeBtn = document.querySelector('#doc-subtabs .subtab-btn.active') || document.querySelector('#doc-subtabs .subtab-btn');
    if (activeBtn) HB.loadDocumentFrame('doc-frame', activeBtn.dataset.docSrc);
  }
  if (viewId === 'manshar-documents') {
    const activeBtn = document.querySelector('#ms-doc-subtabs .subtab-btn.active') || document.querySelector('#ms-doc-subtabs .subtab-btn');
    if (activeBtn) HB.loadDocumentFrame('ms-doc-frame', activeBtn.dataset.docSrc);
  }

  if (viewId === 'sorting' || viewId === 'accounts' || viewId === 'quality' || viewId === 'daily-rate' || viewId === 'manshar-sorting' || viewId === 'manshar-accounts' || viewId === 'manshar-finance' || viewId === 'manshar-daily-rate' || viewId === 'combo-accounts') {
    HB.syncAllLiveTabs(false);
  }
  if (viewId === 'manshar-orders' && HB.MansharOrders && !HB.MansharOrders.state.pendingUploadRows.length) {
    HB.MansharOrders.fetchPendingUpload(false);
  }

  document.getElementById('sidebar').classList.remove('open');
  document.getElementById('sidebar-backdrop').classList.remove('open');
};

HB.initSettings = async function () {
  const populate = () => {
    const cfg = HB.getSettings();
    document.getElementById('cfg-bridge-url').value = cfg.bridgeUrl || '';
    document.getElementById('cfg-secret').value = cfg.secret || '';
    document.getElementById('cfg-factory-id').value = cfg.factoryId || '';
    document.getElementById('cfg-install-id').value = cfg.installId || '';
    document.getElementById('cfg-reps-id').value = cfg.repsLogId || '';
    document.getElementById('cfg-ms-alldata-id').value = cfg.mansharAllDataId || '';
    document.getElementById('cfg-ms-dis-id').value = cfg.mansharDisId || '';
    document.getElementById('cfg-ms-upload-id').value = cfg.mansharUploadId || '';
    document.getElementById('cfg-ms-installlog-id').value = cfg.mansharInstallLogId || '';
  };
  const readForm = () => ({
    bridgeUrl: document.getElementById('cfg-bridge-url').value.trim(),
    secret: document.getElementById('cfg-secret').value,
    factoryId: document.getElementById('cfg-factory-id').value.trim() || HB.DEFAULTS.factoryId,
    installId: document.getElementById('cfg-install-id').value.trim() || HB.DEFAULTS.installId,
    repsLogId: document.getElementById('cfg-reps-id').value.trim() || HB.DEFAULTS.repsLogId,
    mansharAllDataId: document.getElementById('cfg-ms-alldata-id').value.trim() || HB.DEFAULTS.mansharAllDataId,
    mansharDisId: document.getElementById('cfg-ms-dis-id').value.trim() || HB.DEFAULTS.mansharDisId,
    mansharUploadId: document.getElementById('cfg-ms-upload-id').value.trim() || HB.DEFAULTS.mansharUploadId,
    mansharInstallLogId: document.getElementById('cfg-ms-installlog-id').value.trim() || HB.DEFAULTS.mansharInstallLogId
  });
  populate();

  document.getElementById('btn-cfg-save').addEventListener('click', () => {
    HB.saveSettings(readForm());
    HB.syncAllLiveTabs(true);
    HB.toast('تم حفظ الإعدادات محلياً في متصفحك ✅', 'success');
  });

  document.getElementById('btn-cfg-reset').addEventListener('click', () => {
    localStorage.removeItem(HB.STORAGE_KEY);
    populate();
    HB.updateBridgeStatusUI();
    HB.syncAllLiveTabs(false);
    HB.toast('تمت استعادة الإعدادات الافتراضية.', 'info');
  });

  document.getElementById('btn-cfg-test').addEventListener('click', async () => {
    HB.saveSettings(readForm());
    const out = document.getElementById('cfg-test-result');
    out.innerHTML = '<div class="alert alert-info">جاري اختبار الاتصال بجسر Google Sheets (هوية بيتك + منشر)...</div>';
    try {
      const ping = await HB.Bridge.get('ping');
      const [fac, inst, msAll, msDis, msUp, msLog] = await Promise.all([
        HB.Bridge.listSheets('factory'),
        HB.Bridge.listSheets('install'),
        HB.Bridge.listSheets('mansharAllData'),
        HB.Bridge.listSheets('mansharDis'),
        HB.Bridge.listSheets('mansharUpload'),
        HB.Bridge.listSheets('mansharInstallLog')
      ]);
      out.innerHTML = `<div class="alert alert-success">
        <strong>${HB.escapeHtml(ping.message)}</strong>
        <ul>
          <li>هوية بيتك — المصنع: متصل (${fac.length} تابات)</li>
          <li>هوية بيتك — الحسابات: متصل (${inst.length} تابات)</li>
          <li>منشر — all data: متصل (${msAll.length} تابات)</li>
          <li>منشر — dis: متصل (${msDis.length} تابات)</li>
          <li>منشر — upload: متصل (${msUp.length} تابات)</li>
          <li>منشر — شيت التركيب: متصل (${msLog.length} تابات)</li>
        </ul>
      </div>`;
      HB.syncAllLiveTabs(false);
      HB.toast('الاتصال بكل شيتات هوية بيتك ومنشر يعمل بنجاح ✅', 'success');
    } catch (err) {
      out.innerHTML = `<div class="alert alert-danger"><strong>تعذّر الاتصال:</strong> ${HB.escapeHtml(err.message)}</div>`;
    }
  });

  try {
    const res = await fetch('bridge/Code.gs');
    if (res.ok) {
      const code = await res.text();
      document.getElementById('bridge-code-preview').textContent = code;
      document.getElementById('btn-copy-bridge').addEventListener('click', async () => {
        try {
          await navigator.clipboard.writeText(code);
          HB.toast('تم نسخ كود Bridge.gs بالكامل ✅', 'success');
        } catch (e) {
          HB.toast('حدّدي الكود يدوياً للنسخ.', 'warning');
        }
      });
    }
  } catch (e) {
    document.getElementById('bridge-code-preview').textContent = 'افتح ملف bridge/Code.gs من المستودع على GitHub.';
  }
};

document.addEventListener('DOMContentLoaded', () => {
  // Store switcher
  document.querySelectorAll('.store-btn[data-store]').forEach(btn => {
    btn.addEventListener('click', () => HB.setStore(btn.dataset.store, true));
  });

  // Navigation
  document.querySelectorAll('.nav-btn[data-view]').forEach(btn => {
    btn.addEventListener('click', () => HB.navigate(btn.dataset.view));
  });
  document.querySelectorAll('[data-goto]').forEach(el => {
    el.addEventListener('click', () => HB.navigate(el.dataset.goto));
  });
  document.getElementById('bridge-status-btn').addEventListener('click', () => HB.navigate('settings'));

  // Mobile sidebar
  const sidebar = document.getElementById('sidebar');
  const backdrop = document.getElementById('sidebar-backdrop');
  document.getElementById('menu-toggle').addEventListener('click', () => {
    sidebar.classList.toggle('open');
    backdrop.classList.toggle('open');
  });
  backdrop.addEventListener('click', () => {
    sidebar.classList.remove('open');
    backdrop.classList.remove('open');
  });

  HB.updateBridgeStatusUI();
  HB.initSettings();
  HB.initDocumentsFor('#doc-subtabs', 'doc-frame');
  HB.initDocumentsFor('#ms-doc-subtabs', 'ms-doc-frame');
  HB.OrdersModule.init();
  HB.SortingModule.init();
  HB.AccountsModule.init();
  HB.QualityModule.init();
  HB.DailyRateHawiya.init();
  HB.MansharOrders.init();
  HB.MansharSorting.init();
  HB.MansharAccounts.init();
  HB.MansharFinance.init();
  HB.DailyRateManshar.init();
  HB.ComboAccounts.init();

  // Route from URL hash or last active store
  const hash = (location.hash || '').replace('#', '');
  if (hash && HB.VIEW_TITLES[hash]) {
    HB.navigate(hash);
  } else {
    HB.applyStoreUI(HB.getActiveStore());
    if (HB.getActiveStore() === 'manshar') HB.navigate('manshar-home');
  }

  // مزامنة تلقائية أول ما الصفحة تفتح + كل 60 ثانية + عند الرجوع لتبويب المتصفح
  HB.syncAllLiveTabs(false);
  setInterval(() => {
    if (document.visibilityState === 'visible') HB.syncAllLiveTabs(false);
  }, 60000);
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'visible') HB.syncAllLiveTabs(false);
  });
});
