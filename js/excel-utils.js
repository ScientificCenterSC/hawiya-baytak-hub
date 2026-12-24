/* ==========================================================================
   أدوات تصدير Excel المنسّق (ExcelJS) + PNG + PDF + ZIP
   ========================================================================== */

window.HB = window.HB || {};

HB.downloadBlob = function (blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    a.remove();
    URL.revokeObjectURL(url);
  }, 500);
};

HB.downloadZip = async function (filesList, zipFilename) {
  const zip = new JSZip();
  for (const f of filesList) {
    zip.file(f.name, f.blob);
  }
  const blob = await zip.generateAsync({ type: 'blob' });
  HB.downloadBlob(blob, zipFilename);
};

HB.downloadFilesSequentially = async function (filesList) {
  for (let i = 0; i < filesList.length; i++) {
    HB.downloadBlob(filesList[i].blob, filesList[i].name);
    await new Promise(r => setTimeout(r, 280));
  }
};

/**
 * تطبيق Border أحمر واضح حول الصف بالكامل للملاحظات وطلبات التصميم قبل التنفيذ
 */
HB.applyRedRowBorder = function (row, colCount) {
  const thickRed = { style: 'medium', color: { argb: 'FFCC0000' } };
  const thinGray = { style: 'thin', color: { argb: 'FFCCCCCC' } };
  for (let c = 1; c <= colCount; c++) {
    row.getCell(c).border = {
      top: thickRed,
      bottom: thickRed,
      left: c === 1 ? thickRed : thinGray,
      right: c === colCount ? thickRed : thinGray
    };
  }
};

HB.applyStandardBorders = function (row, colCount) {
  const thin = { style: 'thin', color: { argb: 'FFD0D5DD' } };
  for (let c = 1; c <= colCount; c++) {
    row.getCell(c).border = { top: thin, bottom: thin, left: thin, right: thin };
  }
};

HB.autoFitWorksheet = function (ws, maxColWidth = 40) {
  ws.columns.forEach((col) => {
    let maxLen = 8;
    col.eachCell({ includeEmpty: true }, (cell) => {
      const val = cell.value != null ? String(cell.value) : '';
      const lines = val.split('\n');
      for (const ln of lines) {
        if (ln.length > maxLen) maxLen = ln.length;
      }
    });
    col.width = Math.min(maxLen + 4, maxColWidth);
  });
};

HB.hexToArgb = function (hex) {
  const clean = String(hex || '#FFFFFF').replace('#', '').toUpperCase();
  return 'FF' + (clean.length === 3 ? clean.split('').map(x => x + x).join('') : clean);
};

/**
 * بناء ملف إكسيل للمصنع أو التصنيفات الستة بنفس تنسيق الدليل:
 * - Wrap text + توسيط أفقي وعمودي
 * - Auto-fit بحد أقصى 40
 * - تلوين الصفوف المتعددة (حسب حجم مجموعة رقم الطلب)
 * - إطار أحمر حول صفوف الملاحظات والتصميم الخاص
 * - صف إجمالي باللون الأحمر العريض #CC0000 وخلفية #F2F2F2
 */
HB.buildStyledFactoryWorkbook = async function (sheetsSpec) {
  const wb = new ExcelJS.Workbook();
  const cols = [
    { header: 'n', key: 'n' },
    { header: 'order_number', key: 'order_number' },
    { header: 'address', key: 'address' },
    { header: 'design', key: 'design' },
    { header: 'count', key: 'count' },
    { header: 'type', key: 'type' },
    { header: 'n_order', key: 'n_order' },
    { header: 'city', key: 'city' },
    { header: 'phone', key: 'phone' },
    { header: 'اضاءه', key: 'light' }
  ];

  for (const spec of sheetsSpec) {
    const safeName = String(spec.name).replace(/[\\/?*[\]:]/g, '-').slice(0, 31);
    const ws = wb.addWorksheet(safeName, { views: [{ rightToLeft: true }] });
    ws.columns = cols.map(c => ({ header: c.header, key: c.key }));

    // Header style
    const hdrRow = ws.getRow(1);
    hdrRow.height = 26;
    hdrRow.eachCell((cell) => {
      cell.font = { name: 'Cairo', bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1C2B45' } };
      cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF1C2B45' } },
        bottom: { style: 'thin', color: { argb: 'FF1C2B45' } },
        left: { style: 'thin', color: { argb: 'FF334766' } },
        right: { style: 'thin', color: { argb: 'FF334766' } }
      };
    });

    let totalSum = 0;
    for (const r of spec.rows) {
      totalSum += Number(r.count || 0);
      const added = ws.addRow({
        n: r.n != null ? r.n : '',
        order_number: r.order_number != null ? String(r.order_number) : '',
        address: r.address || '',
        design: r.design != null ? r.design : '',
        count: Number(r.count || 0),
        type: r.type || '',
        n_order: r.n_order || '',
        city: r.city || '',
        phone: r.phone ? String(r.phone) : '',
        light: r.light === true ? true : ''
      });

      // الحفاظ على رقم الجوال ورقم الطلب كنص لمنع الصيغة العلمية
      added.getCell(2).numFmt = '@';
      added.getCell(9).numFmt = '@';

      added.eachCell({ includeEmpty: true }, (cell) => {
        cell.font = { name: 'Cairo', size: 10.5 };
        cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
        if (r.__multiColor) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HB.hexToArgb(r.__multiColor) } };
        }
      });

      if (r.__hasNote) HB.applyRedRowBorder(added, cols.length);
      else HB.applyStandardBorders(added, cols.length);
    }

    if (spec.includeTotal !== false && spec.rows.length > 0) {
      const totalRow = ws.addRow({
        n: 'الإجمالي العام للوحات',
        count: `(${totalSum})`
      });
      totalRow.height = 24;
      for (let c = 1; c <= cols.length; c++) {
        const cell = totalRow.getCell(c);
        cell.font = { name: 'Cairo', bold: true, color: { argb: 'FFCC0000' }, size: 12 };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
        cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
      }
      HB.applyStandardBorders(totalRow, cols.length);
    }

    HB.autoFitWorksheet(ws, 40);
  }

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
};

/**
 * بناء ملف Excel بسيط ومنسّق لجدول عام (مثل الفرز / تقرير الجودة / الأجور / إقفال الشهر)
 */
HB.buildGenericStyledWorkbook = async function (sheetsSpec) {
  const wb = new ExcelJS.Workbook();
  for (const spec of sheetsSpec) {
    const safeName = String(spec.name).replace(/[\\/?*[\]:]/g, '-').slice(0, 31);
    const ws = wb.addWorksheet(safeName, { views: [{ rightToLeft: spec.rtl !== false }] });
    const hdrs = spec.headers || [];
    ws.addRow(hdrs);

    const hdrBg = HB.hexToArgb(spec.headerColor || '#1C2B45');
    const hRow = ws.getRow(1);
    hRow.height = 26;
    hRow.eachCell((cell) => {
      cell.font = { name: 'Cairo', bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: hdrBg } };
      cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
    });
    HB.applyStandardBorders(hRow, hdrs.length);

    spec.rows.forEach((r, idx) => {
      const added = ws.addRow(r);
      added.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        cell.font = { name: 'Cairo', size: 10.5 };
        cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
        if (spec.textCols && spec.textCols.includes(colNumber)) cell.numFmt = '@';
        const cellBg = spec.cellBgFn ? spec.cellBgFn(idx, colNumber) : null;
        if (cellBg) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HB.hexToArgb(cellBg) } };
        }
      });
      HB.applyStandardBorders(added, hdrs.length);
    });

    if (spec.totalRow) {
      const tRow = ws.addRow(spec.totalRow);
      tRow.height = 24;
      for (let c = 1; c <= hdrs.length; c++) {
        const cell = tRow.getCell(c);
        cell.font = { name: 'Cairo', bold: true, color: { argb: HB.hexToArgb(spec.totalTextColor || '#CC0000') }, size: 11.5 };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HB.hexToArgb(spec.totalBg || '#F2F2F2') } };
        cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
      }
      HB.applyStandardBorders(tRow, hdrs.length);
    }

    HB.autoFitWorksheet(ws, 40);
  }
  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
};

/**
 * تصدير HTML داخل المسرح المخفي إلى صورة PNG عبر html2canvas
 */
HB.htmlToPngBlob = async function (html, widthPx = 1122) {
  const stage = document.getElementById('render-stage');
  stage.style.width = `${widthPx}px`;
  stage.innerHTML = html;
  await document.fonts.ready;
  await new Promise(r => setTimeout(r, 120));
  const canvas = await html2canvas(stage, {
    scale: 2,
    useCORS: true,
    backgroundColor: '#FFFFFF',
    width: widthPx,
    windowWidth: widthPx
  });
  stage.innerHTML = '';
  const blob = await new Promise(resolve => canvas.toBlob(resolve, 'image/png'));
  return { blob, dataUrl: canvas.toDataURL('image/png'), width: canvas.width, height: canvas.height };
};

/**
 * تحويل HTML إلى PDF حقيقي متعدد الصفحات (A4 Landscape / Portrait) لتنزيله مباشرة داخل ZIP
 */
HB.htmlToPdfBlob = async function (html, orientation = 'landscape', widthPx = 1122) {
  const stage = document.getElementById('render-stage');
  stage.style.width = `${widthPx}px`;
  stage.innerHTML = html;
  await document.fonts.ready;
  await new Promise(r => setTimeout(r, 120));
  const canvas = await html2canvas(stage, {
    scale: 1.8,
    useCORS: true,
    backgroundColor: '#FFFFFF',
    width: widthPx,
    windowWidth: widthPx
  });
  stage.innerHTML = '';

  const { jsPDF } = window.jspdf;
  const pdf = new jsPDF({ orientation, unit: 'mm', format: 'a4' });
  const pageW = pdf.internal.pageSize.getWidth() - 12;
  const pageH = pdf.internal.pageSize.getHeight() - 12;
  const imgW = pageW;
  const imgH = (canvas.height * imgW) / canvas.width;
  const imgData = canvas.toDataURL('image/jpeg', 0.92);

  let heightLeft = imgH;
  let position = 6;
  pdf.addImage(imgData, 'JPEG', 6, position, imgW, imgH);
  heightLeft -= pageH;

  while (heightLeft > 5) {
    position = heightLeft - imgH + 6;
    pdf.addPage();
    pdf.addImage(imgData, 'JPEG', 6, position, imgW, imgH);
    heightLeft -= pageH;
  }
  return pdf.output('blob');
};

/**
 * فتح نافذة معاينة للطباعة وحفظ PDF أصلي بدقة Vector عالية
 */
HB.openPrintWindow = function (title, bodyHtml, landscape = true) {
  const win = window.open('', '_blank', 'width=1100,height=780');
  if (!win) {
    HB.toast('المتصفح حجب النافذة المنبثقة — اسمح بالـ Pop-ups للطباعة.', 'warning');
    return;
  }
  win.document.write(`<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
  <meta charset="utf-8">
  <title>${HB.escapeHtml(title)}</title>
  <link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap" rel="stylesheet">
  <style>
    @page { size: A4 ${landscape ? 'landscape' : 'portrait'}; margin: 10mm; }
    body { font-family: 'Cairo', sans-serif; direction: rtl; color: #18202F; margin: 0; padding: 12px; }
    table { width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 11px; }
    th, td { border: 1px solid #444; padding: 6px 8px; text-align: center; word-break: break-word; }
    th { background: #1C2B45; color: #FFFFFF; font-weight: 700; }
    tr.note-row td { border-top: 2px solid #CC0000; border-bottom: 2px solid #CC0000; }
    tr.total-row td { background: #F2F2F2; color: #CC0000; font-weight: 800; font-size: 12.5px; }
    .no-print { text-align: center; margin-bottom: 14px; }
    .no-print button { padding: 8px 20px; background: #1C2B45; color: #fff; border: none; border-radius: 6px; cursor: pointer; font-family: inherit; font-weight: 700; }
    @media print { .no-print { display: none; } body { padding: 0; } }
  </style>
</head>
<body>
  <div class="no-print"><button onclick="window.print()">طباعة / حفظ PDF</button></div>
  ${bodyHtml}
</body>
</html>`);
  win.document.close();
};
