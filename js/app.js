/* ==========================================================================
   التحكم الرئيسي والتنقل وإعدادات الربط — منصة هوية بيتك
   ========================================================================== */

window.HB = window.HB || {};

HB.VIEW_TITLES = {
  home: 'منصة أتمتة هوية بيتك',
  orders: 'تجهيز الطلبيات وملفات المصنع',
  sorting: 'الفرز ومتابعة التركيب',
  accounts: 'حسابات المناديب وإقفال الشهر',
  quality: 'تقرير الجودة',
  documents: 'إصدار المستندات الرسمية',
  settings: 'الإعدادات وربط Google Sheets'
};

HB.loadDocumentFrame = function (src) {
  const frame = document.getElementById('doc-frame');
  if (!frame || !src) return;
  if (frame.getAttribute('data-loaded-src') === src) return;
  frame.setAttribute('data-loaded-src', src);
  frame.src = src;
};

HB.initDocuments = function () {
  const frame = document.getElementById('doc-frame');
  const btns = document.querySelectorAll('#doc-subtabs .subtab-btn[data-doc-src]');
  if (!frame || !btns.length) return;

  frame.addEventListener('load', () => {
    try {
      const doc = frame.contentDocument || frame.contentWindow?.document;
      if (!doc) return;
      // إخفاء زر "العودة للرئيسية" الداخلي حتى يبدو المستند جزءاً أصيلاً من المنصة
      doc.querySelectorAll('a[href="index.html"]').forEach(el => {
        el.style.display = 'none';
      });
      // إزالة الهوامش الخارجية الزائدة مع إبقاء خلفية المعاينة لوضوح حدود ورقة A4
      if (doc.body) {
        doc.body.style.paddingTop = '10px';
      }
      // ضبط الارتفاع ليناسب المحتوى بسلاسة باستخدام ResizeObserver لكل المستندات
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
      HB.loadDocumentFrame(btn.dataset.docSrc);
    });
  });
};

HB.navigate = function (viewId) {
  if (!HB.VIEW_TITLES[viewId]) viewId = 'home';

  document.querySelectorAll('.view-panel').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.nav-btn').forEach(b => b.classList.remove('active'));

  const panel = document.getElementById(`view-${viewId}`);
  const navBtn = document.getElementById(`nav-${viewId}`);
  if (panel) panel.classList.add('active');
  if (navBtn) navBtn.classList.add('active');

  document.getElementById('topbar-title').textContent = HB.VIEW_TITLES[viewId];
  history.replaceState(null, '', `#${viewId}`);

  // تحميل أول مستند تلقائياً عند فتح قسم المستندات داخل المنصة
  if (viewId === 'documents') {
    const activeBtn = document.querySelector('#doc-subtabs .subtab-btn.active') || document.querySelector('#doc-subtabs .subtab-btn');
    if (activeBtn) HB.loadDocumentFrame(activeBtn.dataset.docSrc);
  }

  // مزامنة قوائم التابات لايف عند الدخول لأي شاشة مرتبطة بالشيتات
  if (viewId === 'sorting' || viewId === 'accounts' || viewId === 'quality') {
    HB.syncAllLiveTabs(false);
  }

  // Close mobile sidebar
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
  };
  populate();

  document.getElementById('btn-cfg-save').addEventListener('click', () => {
    HB.saveSettings({
      bridgeUrl: document.getElementById('cfg-bridge-url').value.trim(),
      secret: document.getElementById('cfg-secret').value,
      factoryId: document.getElementById('cfg-factory-id').value.trim() || HB.DEFAULTS.factoryId,
      installId: document.getElementById('cfg-install-id').value.trim() || HB.DEFAULTS.installId,
      repsLogId: document.getElementById('cfg-reps-id').value.trim() || HB.DEFAULTS.repsLogId
    });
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
    HB.saveSettings({
      bridgeUrl: document.getElementById('cfg-bridge-url').value.trim(),
      secret: document.getElementById('cfg-secret').value,
      factoryId: document.getElementById('cfg-factory-id').value.trim() || HB.DEFAULTS.factoryId,
      installId: document.getElementById('cfg-install-id').value.trim() || HB.DEFAULTS.installId,
      repsLogId: document.getElementById('cfg-reps-id').value.trim() || HB.DEFAULTS.repsLogId
    });
    const out = document.getElementById('cfg-test-result');
    out.innerHTML = '<div class="alert alert-info">جاري اختبار الاتصال بجسر Google Sheets...</div>';
    try {
      const ping = await HB.Bridge.get('ping');
      const fac = await HB.Bridge.listSheets('factory');
      const inst = await HB.Bridge.listSheets('install');
      out.innerHTML = `<div class="alert alert-success">
        <strong>${HB.escapeHtml(ping.message)}</strong>
        <ul>
          <li>شيت المصنع: متصل (${fac.length} تابات)</li>
          <li>شيت المتابعة والحسابات: متصل (${inst.length} تابات)</li>
        </ul>
      </div>`;
      HB.syncAllLiveTabs(false);
      HB.toast('الاتصال بجسر Google Sheets يعمل بنجاح ✅', 'success');
    } catch (err) {
      out.innerHTML = `<div class="alert alert-danger"><strong>تعذّر الاتصال:</strong> ${HB.escapeHtml(err.message)}</div>`;
    }
  });

  // Load bridge/Code.gs preview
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
  HB.initDocuments();
  HB.OrdersModule.init();
  HB.SortingModule.init();
  HB.AccountsModule.init();
  HB.QualityModule.init();

  // Route from URL hash
  const hash = (location.hash || '').replace('#', '');
  if (hash && HB.VIEW_TITLES[hash]) HB.navigate(hash);

  // مزامنة تلقائية أول ما الصفحة تفتح + كل 60 ثانية + عند الرجوع لتبويب المتصفح
  HB.syncAllLiveTabs(false);
  setInterval(() => {
    if (document.visibilityState === 'visible') HB.syncAllLiveTabs(false);
  }, 60000);
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'visible') HB.syncAllLiveTabs(false);
  });
});
