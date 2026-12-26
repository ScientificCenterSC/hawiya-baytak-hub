/* ==========================================================================
   تقرير معدل التركيب اليومي + الرسم البياني الخطي (Line Chart)
   قابل لإعادة الاستخدام لهوية بيتك ومنشر
   ========================================================================== */

window.HB = window.HB || {};

HB.CHART_PALETTE = [
  '#1C2B45', '#B88A44', '#0F6E56', '#B42318', '#2563EB',
  '#7C3AED', '#D97706', '#0D9488', '#DB2777', '#4F46E5',
  '#65A30D', '#0891B2', '#9333EA', '#EA580C', '#475569'
];

HB.createDailyRateInstance = function (opts) {
  const {
    prefix,         // 'hb-rate' | 'ms-rate'
    target,         // default target: 'install' | 'mansharInstallLog'
    sources,        // optional map: { key: { target, defaultSheet, requireDone, label, excludeSet } }
    defaultSheet,   // 'install' | 'Sheet1'
    companyLabel,   // 'هوية بيتك' | 'منشر'
    unitLabel,      // 'لوحة' | 'منشر'
    themeColor,     // '#1C2B45' | '#3D2314'
    excludeSet,     // Set of lowercase excluded tab names
    logoLoader      // HB.loadLogoDataUrl | HB.loadMansharLogoDataUrl
  } = opts;

  const state = {
    sourceKey: sources ? Object.keys(sources)[0] : 'default',
    sheetName: defaultSheet,
    rawRows: [],
    selectedRep: '__all__',
    metric: 'units',
    lastReport: null,
    chart: null
  };

  const el = (suffix) => document.getElementById(`${prefix}-${suffix}`);

  function activeSource() {
    if (sources && sources[state.sourceKey]) return sources[state.sourceKey];
    return { target, defaultSheet, requireDone: true, label: companyLabel, excludeSet };
  }

  function getColVal(row, aliases) {
    const keys = Object.keys(row);
    for (const a of aliases) {
      const found = keys.find(k => k.trim().toLowerCase() === a.toLowerCase());
      if (found) return row[found];
    }
    return '';
  }

  function detectRequireDone(rows) {
    if (!rows.length) return true;
    const keys = Object.keys(rows[0]).map(k => k.trim().toLowerCase());
    return keys.includes('done');
  }

  function populateRepFilter(rows) {
    const hasDone = detectRequireDone(rows);
    const repSet = new Set();
    for (const r of rows) {
      if (hasDone) {
        const isDone = String(getColVal(r, ['done']) ?? '').trim().toUpperCase();
        if (isDone !== 'TRUE' && isDone !== '1') continue;
      }
      const p = String(getColVal(r, ['person', 'اسم المندوب', 'المندوب']) || '').trim();
      if (p) repSet.add(p);
    }
    const sel = el('rep-filter');
    if (!sel) return;
    const prev = sel.value;
    const reps = [...repSet].sort((a, b) => a.localeCompare(b, 'ar'));
    sel.innerHTML = `<option value="__all__">كل المناديب (${reps.length})</option>` +
      reps.map(name => `<option value="${HB.escapeHtml(name)}">${HB.escapeHtml(name)}</option>`).join('');
    if (prev && (prev === '__all__' || repSet.has(prev))) sel.value = prev;
    else sel.value = '__all__';
    state.selectedRep = sel.value;
  }

  function computeReport() {
    const startStr = el('start').value;
    const endStr = el('end').value;
    const startDate = startStr ? new Date(`${startStr}T00:00:00`) : null;
    const endDate = endStr ? new Date(`${endStr}T23:59:59`) : null;
    const metric = el('metric').value || 'units';
    const repFilter = el('rep-filter').value || '__all__';
    state.metric = metric;
    state.selectedRep = repFilter;

    const hasDone = detectRequireDone(state.rawRows);
    const byDateRep = {};
    const byDateOrders = {};
    const repTotals = {};
    let skippedNoDate = 0;

    for (const r of state.rawRows) {
      if (hasDone) {
        const doneRaw = String(getColVal(r, ['done']) ?? '').trim().toUpperCase();
        if (doneRaw !== 'TRUE' && doneRaw !== '1') continue;
      }

      const rep = String(getColVal(r, ['person', 'اسم المندوب', 'المندوب']) || '').trim();
      if (!rep) continue;
      if (repFilter !== '__all__' && rep !== repFilter) continue;

      const dRaw = getColVal(r, ['data_of_install', 'date_of_install', 'التاريخ', 'تاريخ التركيب']);
      const dObj = HB.parseFlexibleDate(dRaw);
      if (!dObj) {
        skippedNoDate++;
        continue;
      }
      if (startDate && dObj < startDate) continue;
      if (endDate && dObj > endDate) continue;

      const dateKey = HB.formatDateISO(dObj);
      const orderNum = HB.cleanOrderNum(getColVal(r, ['order_number', 'رقم الطلب', 'رقم_الطلب']));
      const qtyRaw = getColVal(r, ['amount', 'count', 'العدد', 'الكمية']);
      const qtyNum = parseFloat(qtyRaw);
      if (metric === 'units' && (Number.isNaN(qtyNum) || qtyNum <= 0 || qtyNum > 500)) continue;
      const qty = !Number.isNaN(qtyNum) && qtyNum > 0 ? Math.round(qtyNum) : 1;

      if (!byDateRep[dateKey]) byDateRep[dateKey] = {};
      if (!byDateOrders[dateKey]) byDateOrders[dateKey] = {};
      if (!byDateOrders[dateKey][rep]) byDateOrders[dateKey][rep] = new Set();

      if (metric === 'units') {
        byDateRep[dateKey][rep] = (byDateRep[dateKey][rep] || 0) + qty;
      } else if (metric === 'rows') {
        byDateRep[dateKey][rep] = (byDateRep[dateKey][rep] || 0) + 1;
      } else if (metric === 'orders') {
        const key = orderNum || `__row_${r.__rowIndex}`;
        byDateOrders[dateKey][rep].add(key);
        byDateRep[dateKey][rep] = byDateOrders[dateKey][rep].size;
      }

      if (!repTotals[rep]) {
        repTotals[rep] = { rep, days: new Set(), orders: new Set(), lastDate: dateKey };
      }
      repTotals[rep].days.add(dateKey);
      if (orderNum) repTotals[rep].orders.add(orderNum);
      if (dateKey > repTotals[rep].lastDate) repTotals[rep].lastDate = dateKey;
    }

    const dates = Object.keys(byDateRep).sort();
    const reps = Object.keys(repTotals).sort((a, b) => {
      const ta = dates.reduce((s, d) => s + (byDateRep[d][a] || 0), 0);
      const tb = dates.reduce((s, d) => s + (byDateRep[d][b] || 0), 0);
      return tb - ta;
    });

    const grandTotal = dates.reduce((sum, d) => sum + reps.reduce((rs, rep) => rs + (byDateRep[d][rep] || 0), 0), 0);
    let bestDay = { date: '—', val: 0 };
    let maxCellVal = 0;

    const matrixRows = dates.map(d => {
      let dayTotal = 0;
      const cells = {};
      for (const rep of reps) {
        const v = byDateRep[d][rep] || 0;
        cells[rep] = v;
        dayTotal += v;
        if (v > maxCellVal) maxCellVal = v;
      }
      if (dayTotal > bestDay.val) bestDay = { date: d, val: dayTotal };
      return { date: d, cells, dayTotal };
    });

    const repSummary = reps.map(rep => {
      let total = 0;
      let bestDate = '—';
      let bestVal = 0;
      let activeDays = 0;
      for (const mr of matrixRows) {
        const v = mr.cells[rep] || 0;
        if (v > 0) {
          activeDays++;
          total += v;
          if (v > bestVal) { bestVal = v; bestDate = mr.date; }
        }
      }
      const dailyRate = activeDays > 0 ? total / activeDays : 0;
      const share = grandTotal > 0 ? (total / grandTotal) * 100 : 0;
      return { rep, total, activeDays, dailyRate, bestDate, bestVal, share, lastDate: repTotals[rep].lastDate };
    });

    const companyDailyRate = dates.length > 0 ? grandTotal / dates.length : 0;
    const metricUnit = metric === 'units' ? unitLabel : (metric === 'orders' ? 'طلب' : 'سطر');

    const report = {
      sourceLabel: activeSource().label,
      sheetName: state.sheetName,
      metric,
      metricUnit,
      dates,
      reps,
      matrixRows,
      repSummary,
      grandTotal,
      companyDailyRate,
      bestDay,
      maxCellVal,
      skippedNoDate,
      topRep: repSummary[0] || null
    };
    state.lastReport = report;
    renderReport(report);
  }

  function renderChart(rep) {
    const canvas = el('chart');
    if (!canvas || typeof Chart === 'undefined') return;
    if (state.chart) {
      state.chart.destroy();
      state.chart = null;
    }
    const labels = rep.dates;
    const datasets = rep.reps.map((name, idx) => {
      const color = HB.CHART_PALETTE[idx % HB.CHART_PALETTE.length];
      return {
        label: name,
        data: rep.matrixRows.map(mr => mr.cells[name] || 0),
        borderColor: color,
        backgroundColor: color,
        borderWidth: 2.2,
        pointRadius: labels.length > 45 ? 1.5 : 3,
        pointHoverRadius: 5,
        tension: 0.35, // منحنى انسيابي مثل curveType: 'function'
        fill: false
      };
    });

    state.chart = new Chart(canvas.getContext('2d'), {
      type: 'line',
      data: { labels, datasets },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        plugins: {
          legend: {
            position: 'right',
            rtl: true,
            labels: {
              font: { family: 'Cairo', size: 12, weight: '600' },
              boxWidth: 14,
              padding: 10
            }
          },
          tooltip: {
            rtl: true,
            titleFont: { family: 'Cairo', weight: '700' },
            bodyFont: { family: 'Cairo' }
          }
        },
        scales: {
          x: {
            title: { display: true, text: 'التاريخ', font: { family: 'Cairo', weight: '700' } },
            ticks: { maxRotation: 45, autoSkip: true, maxTicksLimit: 24, font: { family: 'Cairo', size: 11 } }
          },
          y: {
            beginAtZero: true,
            title: { display: true, text: `عدد (${rep.metricUnit})`, font: { family: 'Cairo', weight: '700' } },
            ticks: { precision: 0, font: { family: 'Cairo', size: 11 } }
          }
        }
      }
    });
  }

  function heatBg(val, maxVal) {
    if (!val || !maxVal) return '';
    const ratio = val / maxVal;
    if (ratio >= 0.75) return opts.heatHigh || 'rgba(15, 110, 86, 0.28)';
    if (ratio >= 0.45) return opts.heatMid || 'rgba(15, 110, 86, 0.16)';
    if (ratio >= 0.2) return opts.heatLow || 'rgba(15, 110, 86, 0.08)';
    return '';
  }

  function renderReport(rep) {
    const results = el('results');
    if (results) results.classList.remove('hidden');

    const metaEl = el('meta');
    if (metaEl) {
      metaEl.innerHTML = `<div class="alert alert-info" style="margin-bottom:14px;">
        <strong>المصدر:</strong> ${HB.escapeHtml(rep.sourceLabel)} → تاب <code>${HB.escapeHtml(rep.sheetName)}</code> · المعيار: <strong>${HB.escapeHtml(rep.metricUnit)}</strong>
        ${rep.dates.length ? ` · الفترة: <code>${rep.dates[0]}</code> ← <code>${rep.dates[rep.dates.length - 1]}</code>` : ''}
        ${rep.skippedNoDate ? ` · <span style="color:var(--warning);font-weight:700;">تم تجاهل ${rep.skippedNoDate} صف بدون تاريخ صالح</span>` : ''}
      </div>`;
    }

    HB.renderKpis(`${prefix}-kpis`, [
      { label: `إجمالي التركيبات (${rep.metricUnit})`, value: rep.grandTotal.toLocaleString(), variant: 'navy' },
      { label: 'عدد المناديب النشطين', value: rep.reps.length },
      { label: 'عدد أيام التركيب', value: rep.dates.length },
      { label: 'متوسط إجمالي اليوم للشركة', value: `${rep.companyDailyRate.toFixed(1)} ${rep.metricUnit}/يوم`, variant: 'success' },
      { label: 'أعلى يوم', value: rep.bestDay.val ? `${rep.bestDay.val} (${rep.bestDay.date})` : '—', variant: 'gold' },
      { label: 'أعلى مندوب', value: rep.topRep ? `${rep.topRep.rep} (${rep.topRep.dailyRate.toFixed(1)}/يوم)` : '—' }
    ]);

    renderChart(rep);

    const maxRate = rep.repSummary.reduce((m, r) => Math.max(m, r.dailyRate), 0) || 1;
    const sumTable = el('summary-table');
    const sumTotalRow = rep.repSummary.length ? `<tr style="background:var(--navy-soft);color:var(--navy);font-weight:800;">
      <td>الإجمالي / المعدل العام</td>
      <td>${rep.grandTotal.toLocaleString()}</td>
      <td>${rep.dates.length}</td>
      <td>${rep.companyDailyRate.toFixed(1)} / يوم</td>
      <td>${rep.bestDay.val ? `${rep.bestDay.val} (${rep.bestDay.date})` : '—'}</td>
      <td>100%</td>
      <td>${rep.dates.length ? rep.dates[rep.dates.length - 1] : '—'}</td>
    </tr>` : '';

    HB.renderTable(sumTable, [
      { key: 'rep', label: 'المندوب', render: r => `<strong>${HB.escapeHtml(r.rep)}</strong>` },
      { key: 'total', label: `الإجمالي (${rep.metricUnit})`, render: r => `<strong>${r.total.toLocaleString()}</strong>` },
      { key: 'activeDays', label: 'أيام العمل الفعلي' },
      {
        key: 'dailyRate',
        label: 'المعدل اليومي',
        render: r => {
          const pct = Math.round((r.dailyRate / maxRate) * 100);
          return `<div class="rate-cell">
            <span class="rate-val">${r.dailyRate.toFixed(1)}</span>
            <div class="rate-bar-track"><div class="rate-bar-fill" style="width:${pct}%;"></div></div>
          </div>`;
        }
      },
      { key: 'bestVal', label: 'أعلى يوم', render: r => r.bestVal ? `${r.bestVal} <span style="color:var(--text-muted);font-size:12px;">(${r.bestDate})</span>` : '—' },
      { key: 'share', label: 'النسبة %', render: r => `${r.share.toFixed(1)}%` },
      { key: 'lastDate', label: 'آخر تركيب' }
    ], rep.repSummary, { totalRowHtml: sumTotalRow });

    const matTable = el('matrix-table');
    const columns = [
      { key: 'date', label: 'التاريخ', render: mr => `<code>${mr.date}</code>` },
      ...rep.reps.map(name => ({
        key: `rep_${name}`,
        label: name,
        render: mr => {
          const v = mr.cells[name] || 0;
          return v > 0 ? `<strong>${v}</strong>` : '<span style="color:#CBD5E1;">0</span>';
        },
        cellStyle: mr => {
          const bg = heatBg(mr.cells[name] || 0, rep.maxCellVal);
          return bg ? `background:${bg};` : '';
        }
      })),
      { key: 'dayTotal', label: 'إجمالي اليوم', render: mr => `<strong style="color:var(--navy);">${mr.dayTotal}</strong>` }
    ];

    const footerTotals = `<tr style="background:var(--navy-soft);color:var(--navy);font-weight:800;">
      <td>الإجمالي</td>
      ${rep.repSummary.map(r => `<td>${r.total}</td>`).join('')}
      <td>${rep.grandTotal}</td>
    </tr>
    <tr style="background:var(--gold-soft);color:var(--gold-text);font-weight:800;">
      <td>المعدل اليومي (÷ أيام العمل)</td>
      ${rep.repSummary.map(r => `<td>${r.dailyRate.toFixed(1)}</td>`).join('')}
      <td>${rep.companyDailyRate.toFixed(1)}</td>
    </tr>`;

    HB.renderTable(matTable, columns, rep.matrixRows, {
      maxRows: 400,
      totalRowHtml: rep.matrixRows.length ? footerTotals : ''
    });

    ['excel', 'pdf', 'push'].forEach(id => {
      const btn = el(id);
      if (btn) btn.disabled = !rep.matrixRows.length;
    });
  }

  async function loadTabs(showFeedback = true) {
    try {
      const src = activeSource();
      const sheets = await HB.Bridge.listSheets(src.target);
      const count = HB.populateTabSelect(`${prefix}-sheet-name`, sheets, src.excludeSet);
      if (showFeedback) HB.toast(`تم تحديث القائمة لايف: ${count} تاب من ${src.label} ✅`, 'success');
    } catch (err) {
      if (showFeedback) HB.toast(err.message || 'تعذّر تحديث التابات.', 'error');
    }
  }

  async function fetchAndRun() {
    const src = activeSource();
    const sheetName = HB.getSelectValue(`${prefix}-sheet-name`, `${prefix}-sheet-custom`) || src.defaultSheet;
    state.sheetName = sheetName;
    HB.setLoading(`${prefix}-loading`, `${prefix}-loading-text`, true, `جاري سحب "${sheetName}" من ${src.label} وحساب المعدل اليومي...`);
    try {
      const data = await HB.Bridge.readSheet(src.target, sheetName);
      const obj = HB.matrixToObjects([data.headers, ...data.rows]);
      state.rawRows = obj.rows;
      populateRepFilter(obj.rows);
      computeReport();
      HB.toast(`تم حساب معدل التركيب اليومي من "${sheetName}" (${state.lastReport.reps.length} مندوب) ✅`, 'success');
    } catch (err) {
      HB.toast(err.message || 'فشل جلب التاب.', 'error', 5000);
    } finally {
      HB.setLoading(`${prefix}-loading`, `${prefix}-loading-text`, false);
    }
  }

  async function exportExcel() {
    const rep = state.lastReport;
    if (!rep || !rep.matrixRows.length) return;
    const matHeaders = ['التاريخ', ...rep.reps, 'إجمالي اليوم'];
    const matRows = rep.matrixRows.map(mr => [mr.date, ...rep.reps.map(name => mr.cells[name] || 0), mr.dayTotal]);
    matRows.push(['الإجمالي', ...rep.repSummary.map(r => r.total), rep.grandTotal]);
    matRows.push(['المعدل اليومي (÷ أيام العمل)', ...rep.repSummary.map(r => Number(r.dailyRate.toFixed(1))), Number(rep.companyDailyRate.toFixed(1))]);

    const sumHeaders = ['المندوب', `الإجمالي (${rep.metricUnit})`, 'أيام العمل الفعلي', 'المعدل اليومي', 'أعلى يوم', 'تاريخ أعلى يوم', 'نسبة المساهمة %', 'آخر تاريخ تركيب'];
    const sumRows = rep.repSummary.map(r => [r.rep, r.total, r.activeDays, Number(r.dailyRate.toFixed(1)), r.bestVal, r.bestDate, `${r.share.toFixed(1)}%`, r.lastDate]);

    const blob = await HB.buildGenericStyledWorkbook([
      { name: 'معدل التركيب اليومي', headerColor: themeColor, headers: matHeaders, rows: matRows },
      { name: 'ملخص معدل المناديب', headerColor: themeColor, headers: sumHeaders, rows: sumRows, totalRow: ['الإجمالي / المعدل العام', rep.grandTotal, rep.dates.length, Number(rep.companyDailyRate.toFixed(1)), rep.bestDay.val, rep.bestDay.date, '100%', rep.dates[rep.dates.length - 1] || ''] }
    ]);
    HB.downloadBlob(blob, `معدل_التركيب_اليومي_${companyLabel.replace(/\s+/g, '_')}_${rep.sheetName}_${HB.todayISO()}.xlsx`);
    HB.toast('تم تحميل ملف Excel لمعدل التركيب اليومي ✅', 'success');
  }

  async function printPdf() {
    const rep = state.lastReport;
    if (!rep || !rep.matrixRows.length) return;
    const logo = logoLoader ? await logoLoader() : '';
    const canvas = el('chart');
    const chartImg = canvas ? canvas.toDataURL('image/png') : '';

    const sumHtml = rep.repSummary.map(r => `<tr>
      <td style="font-weight:700;">${HB.escapeHtml(r.rep)}</td>
      <td>${r.total}</td>
      <td>${r.activeDays}</td>
      <td style="font-weight:800;color:${themeColor};">${r.dailyRate.toFixed(1)}</td>
      <td>${r.bestVal} (${r.bestDate})</td>
      <td>${r.share.toFixed(1)}%</td>
      <td>${r.lastDate}</td>
    </tr>`).join('');

    const matHtml = rep.matrixRows.map(mr => `<tr>
      <td style="white-space:nowrap;font-weight:700;">${mr.date}</td>
      ${rep.reps.map(name => `<td>${mr.cells[name] || 0}</td>`).join('')}
      <td style="font-weight:800;background:#F3F4F6;">${mr.dayTotal}</td>
    </tr>`).join('');

    const win = window.open('', '_blank');
    win.document.write(`<!DOCTYPE html><html lang="ar" dir="rtl"><head><meta charset="utf-8">
      <title>معدل التركيب اليومي — ${HB.escapeHtml(companyLabel)}</title>
      <link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap" rel="stylesheet">
      <style>
        @page { size: A4 landscape; margin: 10mm; }
        body { font-family: 'Cairo', sans-serif; color: #111; margin: 0; }
        .hdr { display:flex; justify-content:space-between; align-items:center; border-bottom:3px solid ${themeColor}; padding-bottom:10px; margin-bottom:14px; }
        h1 { margin:0; font-size:20px; color:${themeColor}; }
        h3 { margin:14px 0 6px; font-size:14px; color:${themeColor}; page-break-after:avoid; }
        .chart-img { width:100%; max-height:280px; object-fit:contain; border:1px solid #ddd; border-radius:6px; margin-bottom:12px; }
        table { width:100%; border-collapse:collapse; font-size:10px; text-align:center; margin-bottom:12px; }
        th, td { border:1px solid #999; padding:4px 3px; }
        th { background:${themeColor}; color:#fff; font-weight:700; }
        .tot { background:#EEF2F7; font-weight:800; color:${themeColor}; }
      </style></head><body>
      <div class="hdr">
        <div>
          <h1>معدل التركيب اليومي لكل مندوب — ${HB.escapeHtml(companyLabel)}</h1>
          <div style="font-size:12px;color:#555;">المصدر: ${HB.escapeHtml(rep.sourceLabel)} / ${HB.escapeHtml(rep.sheetName)} | المعيار: ${HB.escapeHtml(rep.metricUnit)} | الإجمالي: ${rep.grandTotal} | متوسط اليوم: ${rep.companyDailyRate.toFixed(1)}</div>
        </div>
        ${logo ? `<img src="${logo}" style="height:52px;object-fit:contain;">` : ''}
      </div>
      ${chartImg ? `<img src="${chartImg}" class="chart-img" alt="Line Chart">` : ''}
      <h3>ملخص معدل المناديب</h3>
      <table>
        <thead><tr><th>المندوب</th><th>الإجمالي</th><th>أيام العمل</th><th>المعدل اليومي</th><th>أعلى يوم</th><th>النسبة %</th><th>آخر تركيب</th></tr></thead>
        <tbody>${sumHtml}
          <tr class="tot"><td>الإجمالي / المعدل العام</td><td>${rep.grandTotal}</td><td>${rep.dates.length}</td><td>${rep.companyDailyRate.toFixed(1)}</td><td>${rep.bestDay.val} (${rep.bestDay.date})</td><td>100%</td><td>${rep.dates[rep.dates.length - 1] || ''}</td></tr>
        </tbody>
      </table>
      <h3>المصفوفة اليومية (التاريخ × المناديب)</h3>
      <table>
        <thead><tr><th>التاريخ</th>${rep.reps.map(n => `<th>${HB.escapeHtml(n)}</th>`).join('')}<th>إجمالي اليوم</th></tr></thead>
        <tbody>${matHtml}
          <tr class="tot"><td>الإجمالي</td>${rep.repSummary.map(r => `<td>${r.total}</td>`).join('')}<td>${rep.grandTotal}</td></tr>
          <tr class="tot" style="background:#FAF4EA;"><td>المعدل اليومي</td>${rep.repSummary.map(r => `<td>${r.dailyRate.toFixed(1)}</td>`).join('')}<td>${rep.companyDailyRate.toFixed(1)}</td></tr>
        </tbody>
      </table>
      <script>window.onload=()=>setTimeout(()=>window.print(),450);<\/script>
    </body></html>`);
    win.document.close();
  }

  async function pushToSheet() {
    const rep = state.lastReport;
    if (!rep || !rep.matrixRows.length) return;
    if (!HB.Bridge.isConfigured()) {
      HB.toast('للحفظ المباشر في Google Sheets ضعي رابط الجسر في الإعدادات أولاً.', 'warning', 5000);
      HB.navigate('settings');
      return;
    }
    const src = activeSource();
    const targetTabName = 'معدل التركيب اليومي';
    if (!confirm(`سيتم تحديث/إنشاء تاب «${targetTabName}» + الرسم البياني الخطي داخل ${src.label} (${rep.dates.length} يوم × ${rep.reps.length} مندوب). متابعة؟`)) return;
    HB.setLoading(`${prefix}-loading`, `${prefix}-loading-text`, true, `جاري حفظ «${targetTabName}» والرسم البياني في Google Sheets...`);
    try {
      const headers = ['التاريخ', ...rep.reps, 'إجمالي اليوم'];
      const rows = rep.matrixRows.map(mr => [mr.date, ...rep.reps.map(name => mr.cells[name] || 0), mr.dayTotal]);
      rows.push(['الإجمالي', ...rep.repSummary.map(r => r.total), rep.grandTotal]);
      rows.push(['المعدل اليومي', ...rep.repSummary.map(r => Number(r.dailyRate.toFixed(1))), Number(rep.companyDailyRate.toFixed(1))]);
      const rangeTitle = (el('start').value || el('end').value)
        ? `معدل تركيب المناديب — ${companyLabel} (من ${el('start').value || 'البداية'} إلى ${el('end').value || 'الآن'})`
        : `معدل تركيب المناديب — ${companyLabel}`;
      const res = await HB.Bridge.post('saveDailyRateSheet', {
        target: src.target,
        sheetName: targetTabName,
        headers,
        rows,
        headerColor: themeColor,
        chartTitle: rangeTitle,
        yAxisTitle: `عدد (${rep.metricUnit})`
      });
      HB.toast(`تم حفظ ${res.writtenRows} صف + الرسم البياني الخطي داخل «${res.sheetName}» بنجاح ✅`, 'success', 5500);
    } catch (err) {
      HB.toast(err.message || 'فشل الحفظ في الشيت.', 'error');
    } finally {
      HB.setLoading(`${prefix}-loading`, `${prefix}-loading-text`, false);
    }
  }

  return {
    state,
    init() {
      if (!el('fetch')) return;
      HB.bindSelectWithCustom(`${prefix}-sheet-name`, `${prefix}-sheet-custom`);

      const sourceSel = el('source');
      if (sourceSel && sources) {
        sourceSel.addEventListener('change', () => {
          state.sourceKey = sourceSel.value;
          loadTabs(false);
        });
      }

      HB.bindUploadBox(`box-${prefix}-file`, `${prefix}-excel-file`, `lbl-${prefix}-file`, async (file) => {
        if (!file) return;
        try {
          const wb = await HB.readSpreadsheetFile(file);
          const obj = HB.matrixToObjects(HB.sheetToMatrix(wb.Sheets[wb.SheetNames[0]]));
          state.rawRows = obj.rows;
          state.sheetName = `${file.name} (${wb.SheetNames[0]})`;
          populateRepFilter(obj.rows);
          computeReport();
          HB.toast(`تم تحميل ${obj.rows.length} صف وحساب المعدل اليومي ✅`, 'success');
        } catch (err) {
          HB.toast('تعذّر قراءة ملف Excel/CSV.', 'error');
        }
      });

      el('load-tabs').addEventListener('click', () => loadTabs(true));
      el('fetch').addEventListener('click', () => fetchAndRun());
      el('excel').addEventListener('click', () => exportExcel());
      el('pdf').addEventListener('click', () => printPdf());
      el('push').addEventListener('click', () => pushToSheet());

      const btnAll = el('chart-all');
      const btnNone = el('chart-none');
      if (btnAll) btnAll.addEventListener('click', () => {
        if (!state.chart) return;
        state.chart.data.datasets.forEach((_, i) => state.chart.setDatasetVisibility(i, true));
        state.chart.update();
      });
      if (btnNone) btnNone.addEventListener('click', () => {
        if (!state.chart) return;
        state.chart.data.datasets.forEach((_, i) => state.chart.setDatasetVisibility(i, false));
        state.chart.update();
      });

      ['start', 'end', 'metric', 'rep-filter'].forEach(id => {
        const node = el(id);
        if (node) node.addEventListener('change', () => {
          if (state.rawRows.length) computeReport();
        });
      });
    },
    loadTabs
  };
};

HB.DailyRateHawiya = HB.createDailyRateInstance({
  prefix: 'hb-rate',
  target: 'install',
  defaultSheet: 'install',
  companyLabel: 'هوية بيتك',
  unitLabel: 'لوحة',
  themeColor: '#1C2B45',
  excludeSet: new Set(['باسورد', 'password', 'تباديل', 'نواقص', 'معدل التركيب اليومي']),
  logoLoader: () => HB.loadLogoDataUrl(),
  heatLow: 'rgba(28, 43, 69, 0.08)',
  heatMid: 'rgba(28, 43, 69, 0.16)',
  heatHigh: 'rgba(28, 43, 69, 0.28)'
});

HB.DailyRateManshar = HB.createDailyRateInstance({
  prefix: 'ms-rate',
  sources: {
    installLog: {
      target: 'mansharInstallLog',
      defaultSheet: 'Sheet1',
      label: 'منشر شيت التركيب',
      excludeSet: new Set(['المستخدمين', 'معدل التركيب اليومي', 'أرشيف_حركة_المخزون', 'المناطق', 'مناطق_العهد', 'مناطق_النظام', 'المناديب', 'calc_data', 'dashboard', 'حركة_المخزون', 'عهدة_المنطقة', 'الاحتياجات', 'سجل_الأخطاء', 'الطلبات_غير_المركبة', 'مراجعة_المالية', 'sheet7', 'التحصيل'])
    },
    dis: {
      target: 'mansharDis',
      defaultSheet: 'Sheet1',
      label: 'شيت dis',
      excludeSet: new Set(['باسورد', 'password', 'نواقص', 'account_exports', 'account_exports_data', 'تقرير التركيبات', 'الطلبات_الإضافية', 'sheet11', 'معدل التركيب اليومي'])
    }
  },
  defaultSheet: 'Sheet1',
  companyLabel: 'منشر',
  unitLabel: 'منشر',
  themeColor: '#3D2314',
  logoLoader: () => HB.loadMansharLogoDataUrl(),
  heatLow: 'rgba(169, 113, 66, 0.10)',
  heatMid: 'rgba(169, 113, 66, 0.22)',
  heatHigh: 'rgba(169, 113, 66, 0.36)'
});
