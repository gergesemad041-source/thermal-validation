/* ============================================================================
   app-pdf-studio.js — TQSoft Live Preview, Drag & Drop Template Editor,
   2D Full & Zoomed Charts, Stats Page (File 1 Mean), Data List & jsPDF Export
   ============================================================================ */

const DEFAULT_PDF_TEMPLATE = {
  labName: 'EESS',
  footerText: '',
  logoDataUrl: null,
  showSignatures: true,
  competentPerson: 'Calibration Engineer',
  approvedBy: 'Technical Manager',
  sigStatus: 'VALID ESIG',
  approvalDate: '',
  positions: {
    warehouse: { x: 0.02, y: 0.14, visible: true, fontSize: 13 },
    cycleNo:   { x: 0.02, y: 0.42, visible: true, fontSize: 12 },
    serialNo:  { x: 0.02, y: 0.70, visible: true, fontSize: 12 },
    labName:   { x: 0.46, y: 0.14, visible: true, fontSize: 14 },
    logo:      { x: 0.72, y: 0.10, visible: true, fontSize: 12 },
    studyDate: { x: 0.88, y: 0.42, visible: true, fontSize: 12 },
    pageNum:   { x: 0.88, y: 0.14, visible: true, fontSize: 12 },
    footer:    { x: 0.02, y: 0.86, visible: true, fontSize: 10 },
    sigBox:    { x: 0.02, y: 0.55, visible: true, fontSize: 11 }
  }
};

const TQSOFT_PALETTE = [
  '#800000', '#000080', '#008000', '#800080', '#008080',
  '#808000', '#0000FF', '#FF0000', '#00A859', '#FF00FF',
  '#D97706', '#0284C7', '#4F46E5', '#BE123C', '#15803D',
  '#06B6D4', '#1E3A8A', '#111827', '#7C2D12', '#6D28D9',
  '#A16207', '#9CA3AF', '#EA580C', '#0D9488', '#4338CA',
  '#B91C1C', '#047857', '#9333EA', '#2563EB', '#4B5563'
];

function getTraceColor(idx) {
  if (idx < TQSOFT_PALETTE.length) return TQSOFT_PALETTE[idx];
  const hue = (idx * 137.508) % 360;
  return `hsl(${Math.round(hue)}, 72%, 38%)`;
}

let pdfStudioState = {
  meta: {
    warehouse: '',
    cycleNo: '',
    serialNo: '',
    startDateStr: ''
  },
  channels: [],
  rows: [],
  workingTemplate: null,
  plan: [],
  currentPreviewPage: 0,
  totalPages: 1,
  startRowIdx: 0,
  endRowIdx: 0
};

// ==================== بناء بيانات التقرير الموحدة من currentStats ====================
function buildPdfDatasetFromCurrentStudy() {
  if (!currentStats || !mergedData) return false;

  const {
    startIdx, endIdx, trimEndIdx, includeTests,
    timestamps, loggerTemps, loggerRhs,
    testLabels, testTypes, loggerStats
  } = currentStats;

  const channels = [];
  let colorIdx = 0;

  // 1. قنوات الحرارة أولاً
  loggerStats.forEach((lg) => {
    channels.push({
      id: `T ${lg.dl_code}`,
      dl_code: lg.dl_code,
      serial: lg.serial,
      level: lg.level,
      type: 'T',
      unit: '°C',
      color: getTraceColor(colorIdx++)
    });
  });

  // 2. قنوات الرطوبة (إن وجدت)
  const hasRH = Boolean(mergedData.hasRH);
  if (hasRH) {
    loggerStats.forEach((lg, idx) => {
      if (loggerRhs[idx]) {
        channels.push({
          id: `RH ${lg.dl_code}`,
          dl_code: lg.dl_code,
          serial: lg.serial,
          level: lg.level,
          type: 'RH',
          unit: '%RH',
          color: getTraceColor(colorIdx++)
        });
      }
    });
  }

  const dayFirst = detectDayFirstFormat(timestamps);
  const stepMs = inferStepMilliseconds(timestamps);
  let fallbackBaseMs = Date.now();

  const rows = [];
  for (let i = 0; i <= trimEndIdx; i++) {
    const rawTs = timestamps[i];
    let ms = parseTimestampToMs(rawTs, dayFirst);
    if (isNaN(ms)) {
      ms = fallbackBaseMs + i * stepMs;
    } else if (i === 0) {
      fallbackBaseMs = ms;
    }

    const dt = new Date(ms);
    const dd = String(dt.getDate()).padStart(2, '0');
    const mm = String(dt.getMonth() + 1).padStart(2, '0');
    const yyyy = dt.getFullYear();
    const yy = String(yyyy).slice(-2);
    const hh = String(dt.getHours()).padStart(2, '0');
    const min = String(dt.getMinutes()).padStart(2, '0');
    const ss = String(dt.getSeconds()).padStart(2, '0');

    const values = [];
    loggerStats.forEach((_, idx) => {
      const v = loggerTemps[idx][i];
      values.push(v !== null && v !== undefined && !isNaN(v) ? Number(Number(v).toFixed(1)) : null);
    });
    if (hasRH) {
      loggerStats.forEach((_, idx) => {
        if (loggerRhs[idx]) {
          const v = loggerRhs[idx][i];
          values.push(v !== null && v !== undefined && !isNaN(v) ? Number(Number(v).toFixed(1)) : null);
        }
      });
    }

    let eventType = null;
    let eventLabel = '';
    if (i === startIdx) {
      eventType = 'stab_start';
      eventLabel = 'Stabilization Start';
    } else if (i === endIdx) {
      eventType = 'stab_end';
      eventLabel = 'Stabilization End';
    } else if (includeTests && testLabels[i]) {
      eventType = testTypes[i] || 'test';
      eventLabel = testLabels[i];
    } else if (i === 0) {
      eventType = 'cycle_start';
      eventLabel = 'Cycle Started';
    }

    rows.push({
      rowNum: i + 1,
      timestamp: dt,
      dateStr: `${dd}/${mm}/${yy}`,
      fullDateStr: `${dd}/${mm}/${yyyy}`,
      timeStr: `${hh}:${min}:${ss}`,
      values,
      eventType,
      eventLabel
    });
  }

  pdfStudioState.channels = channels;
  pdfStudioState.rows = rows;
  pdfStudioState.meta = {
    warehouse: (currentProject?.client_name || currentProject?.project_name || 'Warehouse').trim(),
    cycleNo: (currentProject?.project_name || 'Thermal Validation Study').trim(),
    serialNo: (currentProject?.client_name || currentProject?.project_name || '-').trim(),
    startDateStr: rows[0]?.fullDateStr || new Date().toLocaleDateString('en-GB')
  };

  return rows.length > 0 && channels.length > 0;
}

// ==================== فتح وإغلاق استوديو TQSoft PDF ====================
function handleOpenPdfStudioClick() {
  const perms = getEffectivePermissions();
  if (!perms.pdfReports) {
    openLockedModal(
      'إصدار تقارير TQSoft (PDF) مقفول في الباقة الحالية',
      'خاصية معاينة وتصدير تقارير الـ PDF والرسومات 2D غير مفعّلة في باقة شركتك الحالية. برجاء التواصل مع الإدارة لتفعيلها.'
    );
    return;
  }

  if (!currentStats || !mergedData) {
    return alert('من فضلك قم بتحميل ودمج ملفات الدراسة أولاً قبل فتح استوديو الـ PDF.');
  }

  if (!buildPdfDatasetFromCurrentStudy()) {
    return alert('لا توجد بيانات كافية لإنشاء التقرير.');
  }

  // استنساخ قالب الشركة المحفوظ على السحابة أو القالب الافتراضي
  const baseTpl = currentCompanyPdfTemplate
    ? mergeTemplateWithDefaults(currentCompanyPdfTemplate)
    : JSON.parse(JSON.stringify(DEFAULT_PDF_TEMPLATE));

  if (!baseTpl.footerText) {
    baseTpl.footerText = `C:\\LOGSYS\\${pdfStudioState.meta.warehouse}\\data\\${pdfStudioState.meta.cycleNo}.mbf`;
  }
  if (!baseTpl.approvalDate) {
    const now = new Date();
    baseTpl.approvalDate = `${String(now.getDate()).padStart(2, '0')}/${String(now.getMonth() + 1).padStart(2, '0')}/${now.getFullYear()}  ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}:${String(now.getSeconds()).padStart(2, '0')}`;
  }
  if (!currentCompanyPdfTemplate && currentCompany?.company_name) {
    baseTpl.labName = currentCompany.company_name;
  }

  pdfStudioState.workingTemplate = baseTpl;

  // تحميل صورة اللوجو إن وجدت في القالب المحفوظ
  if (baseTpl.logoDataUrl) {
    const img = new Image();
    img.onload = () => {
      if (pdfStudioState.workingTemplate) {
        pdfStudioState.workingTemplate._logoImg = img;
        renderLivePreview();
      }
    };
    img.src = baseTpl.logoDataUrl;
  }

  // مزامنة الحقول مع واجهة الاستوديو
  document.getElementById('pdfMetaWarehouse').value = pdfStudioState.meta.warehouse;
  document.getElementById('pdfMetaCycleNo').value = pdfStudioState.meta.cycleNo;
  document.getElementById('pdfMetaSerialNo').value = pdfStudioState.meta.serialNo;

  document.getElementById('tplLabName').value = baseTpl.labName || '';
  document.getElementById('tplFooterText').value = baseTpl.footerText || '';
  document.getElementById('tplShowSignatures').checked = baseTpl.showSignatures !== false;
  document.getElementById('signaturesInputsBox').classList.toggle('opacity-40', baseTpl.showSignatures === false);
  document.getElementById('tplCompetentPerson').value = baseTpl.competentPerson || '';
  document.getElementById('tplApprovedBy').value = baseTpl.approvedBy || '';
  document.getElementById('tplSigStatus').value = baseTpl.sigStatus || 'VALID ESIG';
  document.getElementById('tplApprovalDate').value = baseTpl.approvalDate || '';

  // تطبيق صلاحية تعديل Y-Axis يدوياً
  const yBadge = document.getElementById('yAxisPermBadge');
  const autoCheck = document.getElementById('pdfAutoScaleCheck');
  if (perms.manualYAxis) {
    yBadge.textContent = '🔓 متاح التعديل';
    yBadge.className = 'text-[10px] px-2 py-0.5 rounded font-bold bg-emerald-100 text-emerald-800';
    autoCheck.disabled = false;
  } else {
    yBadge.textContent = '🔒 تلقائي فقط (حسب الباقة)';
    yBadge.className = 'text-[10px] px-2 py-0.5 rounded font-bold bg-amber-100 text-amber-800';
    autoCheck.checked = true;
    autoCheck.disabled = true;
  }

  // ضبط نطاق صفوف Data List
  const totalRows = pdfStudioState.rows.length;
  pdfStudioState.startRowIdx = 0;
  pdfStudioState.endRowIdx = totalRows - 1;
  document.getElementById('pdfStartRowInput').value = 1;
  document.getElementById('pdfStartRowInput').max = totalRows;
  document.getElementById('pdfEndRowInput').value = totalRows;
  document.getElementById('pdfEndRowInput').max = totalRows;

  // إظهار/إخفاء زر زووم الاختبارات بناءً على وجود الاختبارات
  const hasTests = pdfStudioState.rows.some(r =>
    ['door_open', 'door_close', 'power_cutoff', 'power_switchon', 'cycle_complete'].includes(r.eventType)
  );
  document.getElementById('previewZoomTabBtn').classList.toggle('hidden', !hasTests);

  resetSmartYScale(false);
  initHeaderDragAndDropStage();
  recalculatePdfPageStructure();
  pdfStudioState.currentPreviewPage = 0;

  document.getElementById('pdfStudioModal').classList.remove('hidden');
  renderLivePreview();
}

function mergeTemplateWithDefaults(saved) {
  const def = JSON.parse(JSON.stringify(DEFAULT_PDF_TEMPLATE));
  const merged = Object.assign({}, def, saved);
  merged.positions = Object.assign({}, def.positions, saved.positions || {});
  return merged;
}

function closePdfStudio() {
  document.getElementById('pdfStudioModal').classList.add('hidden');
}

function syncPdfStudyMeta() {
  pdfStudioState.meta.warehouse = document.getElementById('pdfMetaWarehouse').value;
  pdfStudioState.meta.cycleNo = document.getElementById('pdfMetaCycleNo').value;
  pdfStudioState.meta.serialNo = document.getElementById('pdfMetaSerialNo').value;
  initHeaderDragAndDropStage();
  renderLivePreview();
}

// ==================== مقياس الرسم الذكي وحدود القبول ====================
function resetSmartYScale(shouldRender = true) {
  const stats = currentStats?.loggerStats || [];
  let smartTMin = 0, smartTMax = 50;

  if (stats.length) {
    const rawMin = Math.min(...stats.map(s => s.tMin));
    const rawMax = Math.max(...stats.map(s => s.tMax));
    if (rawMin < 0) {
      smartTMin = Math.floor((rawMin - 5) / 10) * 10;
      smartTMax = Math.max(10, Math.ceil((rawMax + 5) / 10) * 10);
    } else if (rawMax <= 15) {
      smartTMin = 0;
      smartTMax = 25;
    } else if (rawMax <= 32) {
      smartTMin = 0;
      smartTMax = 50;
    } else {
      smartTMin = 0;
      smartTMax = Math.ceil((rawMax + 10) / 10) * 10;
    }
  }

  document.getElementById('pdfTempMin').value = smartTMin;
  document.getElementById('pdfTempMax').value = smartTMax;
  document.getElementById('pdfRhMin').value = 0;
  document.getElementById('pdfRhMax').value = 100;
  toggleAutoYScale(shouldRender);
}

function toggleAutoYScale(shouldRender = true) {
  const perms = getEffectivePermissions();
  const autoCheck = document.getElementById('pdfAutoScaleCheck');
  if (!perms.manualYAxis) {
    autoCheck.checked = true;
    autoCheck.disabled = true;
  }
  const isAuto = autoCheck.checked;
  ['pdfTempMin', 'pdfTempMax', 'pdfRhMin', 'pdfRhMax'].forEach(id => {
    document.getElementById(id).disabled = isAuto;
  });
  if (shouldRender) renderLivePreview();
}

function toggleLimitsInputs() {
  const show = document.getElementById('pdfShowLimitsCheck').checked;
  document.getElementById('limitsInputsRow').classList.toggle('hidden', !show);
  renderLivePreview();
}

function onZoomHoursChange() {
  const hasTests = !document.getElementById('previewZoomTabBtn').classList.contains('hidden');
  if (hasTests) pdfStudioState.currentPreviewPage = 1;
  renderLivePreview();
}

function onDataListRangeChange() {
  const total = pdfStudioState.rows.length;
  let s = parseInt(document.getElementById('pdfStartRowInput').value, 10) || 1;
  let e = parseInt(document.getElementById('pdfEndRowInput').value, 10) || total;
  s = Math.max(1, Math.min(total, s));
  e = Math.max(s, Math.min(total, e));
  pdfStudioState.startRowIdx = s - 1;
  pdfStudioState.endRowIdx = e - 1;
  recalculatePdfPageStructure();
  renderLivePreview();
}

function resetDataListRange() {
  const total = pdfStudioState.rows.length;
  document.getElementById('pdfStartRowInput').value = 1;
  document.getElementById('pdfEndRowInput').value = total;
  onDataListRangeChange();
}

function onReportStructureChange() {
  recalculatePdfPageStructure();
  renderLivePreview();
}

// ==================== محرر السحب والإفلات (بدون تسريب مستمعي الأحداث) ====================
let activeDragContext = null;

window.addEventListener('mousemove', (e) => {
  if (!activeDragContext) return;
  const { el, stage, key, startX, startY, origLeft, origTop } = activeDragContext;
  const dx = e.clientX - startX;
  const dy = e.clientY - startY;
  const maxW = Math.max(1, stage.clientWidth - el.offsetWidth);
  const maxH = Math.max(1, stage.clientHeight - el.offsetHeight);
  const newLeft = Math.max(0, Math.min(maxW, origLeft + dx));
  const newTop = Math.max(0, Math.min(maxH, origTop + dy));

  el.style.left = `${newLeft}px`;
  el.style.top = `${newTop}px`;
  if (pdfStudioState.workingTemplate?.positions?.[key]) {
    pdfStudioState.workingTemplate.positions[key].x = Number((newLeft / stage.clientWidth).toFixed(3));
    pdfStudioState.workingTemplate.positions[key].y = Number((newTop / stage.clientHeight).toFixed(3));
  }
});

window.addEventListener('mouseup', () => {
  if (!activeDragContext) return;
  activeDragContext.el.classList.remove('selected');
  activeDragContext = null;
  renderLivePreview();
});

function initHeaderDragAndDropStage() {
  const stage = document.getElementById('headerDndStage');
  const tpl = pdfStudioState.workingTemplate;
  if (!stage || !tpl) return;
  stage.innerHTML = '';

  const items = [
    { key: 'warehouse', label: pdfStudioState.meta.warehouse || 'Warehouse' },
    { key: 'cycleNo',   label: `Cycle: ${(pdfStudioState.meta.cycleNo || '').slice(0, 22)}...` },
    { key: 'serialNo',  label: `Serial: ${pdfStudioState.meta.serialNo || '-'}` },
    { key: 'labName',   label: tpl.labName || 'LAB' },
    { key: 'logo',      label: tpl.logoDataUrl ? '[LOGO]' : '🖼️ Logo' },
    { key: 'pageNum',   label: 'Page 1 of N' },
    { key: 'studyDate', label: pdfStudioState.meta.startDateStr || '' },
    { key: 'sigBox',    label: `✍️ ${tpl.competentPerson || ''} / ${tpl.approvedBy || ''}` },
    { key: 'footer',    label: 'Footer / File Path' }
  ];

  items.forEach(item => {
    const pos = tpl.positions[item.key] || { x: 0.05, y: 0.1, visible: true };
    const el = document.createElement('div');
    el.className = 'dnd-item text-[10px] font-en font-bold text-slate-800 bg-white/90 shadow-sm';
    el.style.left = `${pos.x * 100}%`;
    el.style.top = `${pos.y * 100}%`;
    el.textContent = item.label;
    el.title = 'اسحب بالماوس لتحريك العنصر';

    el.addEventListener('mousedown', (e) => {
      e.preventDefault();
      el.classList.add('selected');
      activeDragContext = {
        el,
        stage,
        key: item.key,
        startX: e.clientX,
        startY: e.clientY,
        origLeft: el.offsetLeft,
        origTop: el.offsetTop
      };
    });

    stage.appendChild(el);
  });
}

function updateTemplateText(field, val) {
  if (!pdfStudioState.workingTemplate) return;
  pdfStudioState.workingTemplate[field] = val;
  initHeaderDragAndDropStage();
  renderLivePreview();
}

function toggleSignaturesBlock(checked) {
  if (!pdfStudioState.workingTemplate) return;
  pdfStudioState.workingTemplate.showSignatures = checked;
  document.getElementById('signaturesInputsBox').classList.toggle('opacity-40', !checked);
  renderLivePreview();
}

function handleLogoUpload(event) {
  const file = event.target.files?.[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = (e) => {
    const img = new Image();
    img.onload = () => {
      // تصغير اللوجو قبل حفظه لضمان خفة الحجم على السحابة
      const c = document.createElement('canvas');
      const maxW = 280;
      const scale = Math.min(1, maxW / img.width);
      c.width = Math.round(img.width * scale);
      c.height = Math.round(img.height * scale);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      const compactDataUrl = c.toDataURL('image/png');

      pdfStudioState.workingTemplate.logoDataUrl = compactDataUrl;
      pdfStudioState.workingTemplate._logoImg = img;
      initHeaderDragAndDropStage();
      renderLivePreview();
    };
    img.src = e.target.result;
  };
  reader.readAsDataURL(file);
  event.target.value = '';
}

async function saveCompanyTemplate() {
  if (!pdfStudioState.workingTemplate) return;
  const cleanTpl = JSON.parse(JSON.stringify(pdfStudioState.workingTemplate));
  delete cleanTpl._logoImg;

  currentCompanyPdfTemplate = cleanTpl;

  if (isAdminDemoMode || !currentCompany) {
    return alert('تم حفظ القالب مؤقتاً لوضع التجربة (للحفظ الدائم للشركة افتح أي شركة من لوحة الأدمن).');
  }

  try {
    const { error } = await sb.from('app_settings').upsert({
      key: `pdf_template_${currentCompany.id}`,
      value: JSON.stringify(cleanTpl),
      updated_at: new Date().toISOString()
    });
    if (error) throw error;
    alert(`تم تثبيت القالب والتصميم كقالب رسمي لشركة (${currentCompany.company_name}) على السحابة بنجاح!`);
  } catch (err) {
    alert('حدث خطأ أثناء حفظ القالب على السحابة: ' + err.message);
  }
}

async function resetCompanyTemplate() {
  if (!confirm('هل تريد استعادة التصميم الافتراضي للهيدر والفوتر والتوقيعات؟')) return;
  currentCompanyPdfTemplate = null;
  if (currentCompany && !isAdminDemoMode) {
    try {
      await sb.from('app_settings').delete().eq('key', `pdf_template_${currentCompany.id}`);
    } catch (e) {}
  }
  handleOpenPdfStudioClick();
}

// ==================== تخطيط الصفحات والتنقل في المعاينة ====================
function buildPdfPagePlan() {
  const rows = pdfStudioState.rows.slice(pdfStudioState.startRowIdx, pdfStudioState.endRowIdx + 1);
  const channels = pdfStudioState.channels;
  const hasTests = rows.some(r =>
    ['door_open', 'door_close', 'power_cutoff', 'power_switchon', 'cycle_complete'].includes(r.eventType)
  );
  const includeStats = document.getElementById('pdfIncludeStatsPage').checked;

  const pages = [];
  pages.push({ type: 'full_chart' });
  if (hasTests) {
    pages.push({ type: 'zoom_chart' });
  }
  if (includeStats) {
    // تقسيم جدول الإحصائيات على أكثر من صفحة لو عدد اللوجرز كبير جداً (مثلاً > 56 جهاز)
    const statsPerPage = 56;
    const totalLoggers = (currentStats?.loggerStats || []).length;
    const statsPagesCount = Math.max(1, Math.ceil(totalLoggers / statsPerPage));
    for (let sp = 0; sp < statsPagesCount; sp++) {
      pages.push({
        type: 'stats_summary',
        statsStart: sp * statsPerPage,
        statsEnd: (sp + 1) * statsPerPage,
        statsPageNum: sp + 1,
        statsTotalPages: statsPagesCount
      });
    }
  }

  // تقسيم صفحات Data List (حد أقصى 19 قناة في الصف الفرعي مطابق لـ TQSoft)
  const colsPerSubRow = 19;
  const subRowsPerTimestamp = Math.max(1, Math.ceil(channels.length / colsPerSubRow));
  const timestampsPerPage = subRowsPerTimestamp === 1 ? 30 : Math.max(8, Math.floor(30 / subRowsPerTimestamp));

  const dataListChunks = [];
  for (let i = 0; i < rows.length; i += timestampsPerPage) {
    dataListChunks.push(rows.slice(i, i + timestampsPerPage));
  }
  if (!dataListChunks.length) dataListChunks.push([]);

  dataListChunks.forEach((chunk, idx) => {
    pages.push({
      type: 'data_list',
      dataListPageNum: idx + 1,
      dataListTotalPages: dataListChunks.length,
      rowsChunk: chunk
    });
  });

  return pages;
}

function recalculatePdfPageStructure() {
  const plan = buildPdfPagePlan();
  pdfStudioState.plan = plan;
  pdfStudioState.totalPages = plan.length;
  if (pdfStudioState.currentPreviewPage >= plan.length) {
    pdfStudioState.currentPreviewPage = 0;
  }
}

function changePreviewPage(delta) {
  const next = pdfStudioState.currentPreviewPage + delta;
  if (next >= 0 && next < pdfStudioState.totalPages) {
    pdfStudioState.currentPreviewPage = next;
    renderLivePreview();
  }
}

function goToPreviewPage(idx) {
  if (idx >= 0 && idx < pdfStudioState.totalPages) {
    pdfStudioState.currentPreviewPage = idx;
    renderLivePreview();
  }
}

function goToFirstDataListPreview() {
  const idx = pdfStudioState.plan.findIndex(p => p.type === 'data_list');
  if (idx >= 0) goToPreviewPage(idx);
}

function goToLastDataListPreview() {
  for (let i = pdfStudioState.plan.length - 1; i >= 0; i--) {
    if (pdfStudioState.plan[i].type === 'data_list') {
      goToPreviewPage(i);
      break;
    }
  }
}

function renderLivePreview() {
  const canvas = document.getElementById('pdfPreviewCanvas');
  if (!canvas || !pdfStudioState.workingTemplate) return;
  const plan = pdfStudioState.plan.length ? pdfStudioState.plan : buildPdfPagePlan();
  const pageSpec = plan[pdfStudioState.currentPreviewPage] || plan[0];

  document.getElementById('previewPageIndicator').textContent =
    `Page ${pdfStudioState.currentPreviewPage + 1} of ${plan.length}`;

  renderPageToCanvas(canvas, pageSpec, pdfStudioState.currentPreviewPage + 1, plan.length);
}

// ==================== محرك الرسم عالي الدقة (TQSoft 2D Chart + Stats + Data List) ====================
function renderPageToCanvas(canvas, pageSpec, globalPageNum, globalTotalPages) {
  const W = canvas.width;  // 1584 (2x 792pt)
  const H = canvas.height; // 1224 (2x 612pt)
  const ctx = canvas.getContext('2d');
  const tpl = pdfStudioState.workingTemplate;
  const lang = document.getElementById('pdfLangSelect').value;

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, W, H);

  drawTqSoftHeaderAndFooter(ctx, W, H, tpl, pageSpec, globalPageNum, globalTotalPages, lang);

  if (pageSpec.type === 'full_chart' || pageSpec.type === 'zoom_chart') {
    drawTqSoft2DChart(ctx, W, H, pageSpec.type === 'zoom_chart', lang);
  } else if (pageSpec.type === 'stats_summary') {
    drawStatisticalSummaryPage(ctx, W, H, pageSpec, lang);
  } else if (pageSpec.type === 'data_list') {
    drawTqSoftDataListPage(ctx, W, H, pageSpec, tpl, lang);
  }
}

function drawTqSoftHeaderAndFooter(ctx, W, H, tpl, pageSpec, globalPageNum, globalTotalPages, lang) {
  const headerH = 112;
  const pos = tpl.positions;

  ctx.fillStyle = '#000000';
  ctx.textBaseline = 'top';
  ctx.textAlign = 'left';

  if (pos.warehouse?.visible) {
    ctx.font = 'bold 21px Inter, Cairo, Arial, sans-serif';
    ctx.fillText(pdfStudioState.meta.warehouse, pos.warehouse.x * W, pos.warehouse.y * headerH);
  }

  if (pos.cycleNo?.visible) {
    ctx.font = 'bold 19px Inter, Cairo, Arial, sans-serif';
    const label = lang === 'ar'
      ? `رقم الدراسة: ${pdfStudioState.meta.cycleNo}`
      : `Cycle No.   ${pdfStudioState.meta.cycleNo}`;
    ctx.fillText(label, pos.cycleNo.x * W, pos.cycleNo.y * headerH);
  }

  if (pos.serialNo?.visible) {
    ctx.font = 'bold 19px Inter, Cairo, Arial, sans-serif';
    const label = lang === 'ar'
      ? `السيريال: ${pdfStudioState.meta.serialNo}`
      : `Serial No.   ${pdfStudioState.meta.serialNo}`;
    ctx.fillText(label, pos.serialNo.x * W, pos.serialNo.y * headerH);
  }

  if (pos.labName?.visible && tpl.labName) {
    ctx.font = 'bold 23px Inter, Cairo, Arial, sans-serif';
    ctx.fillText(tpl.labName, pos.labName.x * W, pos.labName.y * headerH);
  }

  if (pos.logo?.visible && tpl._logoImg) {
    ctx.drawImage(tpl._logoImg, pos.logo.x * W, pos.logo.y * headerH, 110, 52);
  }

  if (pos.pageNum?.visible) {
    ctx.font = 'bold 19px Inter, Arial, sans-serif';
    const pTxt = pageSpec.type === 'data_list'
      ? `Page ${pageSpec.dataListPageNum} of ${pageSpec.dataListTotalPages}`
      : `Page ${globalPageNum} of ${globalTotalPages}`;
    ctx.fillText(pTxt, pos.pageNum.x * W, pos.pageNum.y * headerH);
  }

  if (pos.studyDate?.visible) {
    ctx.font = 'bold 19px Inter, Arial, sans-serif';
    ctx.fillText(pdfStudioState.meta.startDateStr, pos.studyDate.x * W, pos.studyDate.y * headerH);
  }

  if (pos.footer?.visible && tpl.footerText) {
    ctx.font = '15px Inter, Cairo, Arial, sans-serif';
    ctx.fillStyle = '#1e293b';
    ctx.fillText(tpl.footerText, pos.footer.x * W, H - 24);
  }
}

function drawTqSoft2DChart(ctx, W, H, isZoom, lang) {
  const allRows = pdfStudioState.rows.slice(pdfStudioState.startRowIdx, pdfStudioState.endRowIdx + 1);
  const channels = pdfStudioState.channels;
  if (!allRows.length || !channels.length) return;

  let plotRows = allRows;
  if (isZoom) {
    const zoomHours = parseInt(document.getElementById('pdfZoomHours').value, 10) || 6;
    const endMs = allRows[allRows.length - 1].timestamp.getTime();
    const cutoffMs = endMs - zoomHours * 3600 * 1000;
    const zoomed = allRows.filter(r => r.timestamp.getTime() >= cutoffMs);
    if (zoomed.length >= 2) plotRows = zoomed;
  }

  const plotLeft = 82;
  const plotRight = W - 82;
  const plotTop = 148;

  // صندوق Legend يتوسع تلقائياً ليستوعب 50–100+ داتا لوجر في نفس الصفحة
  const legendCols = channels.length <= 30 ? 5 : channels.length <= 60 ? 8 : 11;
  const legendRowsCount = Math.ceil(channels.length / legendCols);
  const legendRowH = channels.length <= 40 ? 22 : channels.length <= 80 ? 17 : 14;
  const legendBoxH = Math.max(96, Math.min(240, legendRowsCount * legendRowH + 14));
  const plotBottom = H - (legendBoxH + 86);
  const plotW = plotRight - plotLeft;
  const plotH = plotBottom - plotTop;

  const tMin = parseFloat(document.getElementById('pdfTempMin').value);
  const tMax = parseFloat(document.getElementById('pdfTempMax').value);
  const rhMin = parseFloat(document.getElementById('pdfRhMin').value);
  const rhMax = parseFloat(document.getElementById('pdfRhMax').value);
  const safeTMin = isNaN(tMin) ? 0 : tMin;
  const safeTMax = isNaN(tMax) || tMax <= safeTMin ? safeTMin + 50 : tMax;
  const safeRhMin = isNaN(rhMin) ? 0 : rhMin;
  const safeRhMax = isNaN(rhMax) || rhMax <= safeRhMin ? safeRhMin + 100 : rhMax;

  ctx.fillStyle = '#000000';
  ctx.font = 'bold 19px Inter, Cairo, Arial, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText(lang === 'ar' ? 'درجة الحرارة °C' : 'Temperature °C', plotLeft, plotTop - 28);

  const firstRhCh = channels.find(c => c.type === 'RH');
  if (firstRhCh) {
    ctx.textAlign = 'right';
    ctx.fillText(`${firstRhCh.id} %RH`, plotRight, plotTop - 28);
  }

  // شبكة TQSoft القياسية: 25 تقسيمة أفقية
  const stepsY = 25;
  ctx.lineWidth = 1;
  ctx.font = '16px Inter, Arial, sans-serif';

  for (let i = 0; i <= stepsY; i++) {
    const frac = i / stepsY;
    const y = plotBottom - frac * plotH;

    ctx.strokeStyle = (i === 0 || i === stepsY) ? '#000000' : '#94a3b8';
    ctx.beginPath();
    ctx.moveTo(plotLeft, y);
    ctx.lineTo(plotRight, y);
    ctx.stroke();

    const tVal = safeTMin + frac * (safeTMax - safeTMin);
    ctx.fillStyle = '#000000';
    ctx.textAlign = 'right';
    ctx.fillText(tVal.toFixed(1), plotLeft - 8, y - 8);

    if (firstRhCh) {
      const rhVal = safeRhMin + frac * (safeRhMax - safeRhMin);
      ctx.textAlign = 'left';
      ctx.fillText(rhVal.toFixed(1), plotRight + 8, y - 8);
    }
  }

  // الخطوط الرأسية وتدريج المحور الزمني X
  const numXTicks = isZoom ? Math.min(20, plotRows.length - 1) : Math.min(8, Math.max(4, Math.floor(plotRows.length / 80)));
  for (let i = 0; i <= numXTicks; i++) {
    const frac = numXTicks > 0 ? i / numXTicks : 0;
    const x = plotLeft + frac * plotW;

    ctx.strokeStyle = (i === 0 || i === numXTicks) ? '#000000' : '#94a3b8';
    ctx.beginPath();
    ctx.moveTo(x, plotTop);
    ctx.lineTo(x, plotBottom);
    ctx.stroke();

    const rIdx = Math.min(plotRows.length - 1, Math.round(frac * (plotRows.length - 1)));
    const tickRow = plotRows[rIdx];
    if (tickRow) {
      ctx.save();
      ctx.translate(x, plotBottom + 10);
      ctx.rotate(-Math.PI / 4);
      ctx.fillStyle = '#000000';
      ctx.font = '15px Inter, Arial, sans-serif';
      ctx.textAlign = 'right';
      ctx.fillText(isZoom ? tickRow.timeStr : tickRow.fullDateStr, 0, 0);
      ctx.restore();
    }
  }

  ctx.fillStyle = '#000000';
  ctx.font = 'bold 19px Inter, Cairo, Arial, sans-serif';
  ctx.textAlign = 'right';
  ctx.fillText(lang === 'ar' ? 'الزمن' : 'Time', plotRight, plotBottom + 54);

  // خطوط الحدود المسموح بها (اختيارية)
  if (document.getElementById('pdfShowLimitsCheck').checked) {
    const limLow = parseFloat(document.getElementById('pdfLimitLow').value);
    const limHigh = parseFloat(document.getElementById('pdfLimitHigh').value);
    ctx.save();
    ctx.setLineDash([8, 6]);
    ctx.lineWidth = 2;
    ctx.strokeStyle = '#DC2626';
    [limLow, limHigh].forEach(lim => {
      if (!isNaN(lim) && lim >= safeTMin && lim <= safeTMax) {
        const yLim = plotBottom - ((lim - safeTMin) / (safeTMax - safeTMin)) * plotH;
        ctx.beginPath();
        ctx.moveTo(plotLeft, yLim);
        ctx.lineTo(plotRight, yLim);
        ctx.stroke();
        ctx.fillStyle = '#DC2626';
        ctx.font = 'bold 14px Inter, Arial, sans-serif';
        ctx.textAlign = 'left';
        ctx.fillText(`Limit ${lim.toFixed(1)}°C`, plotLeft + 10, yLim - 18);
      }
    });
    ctx.restore();
  }

  // رسم منحنيات القنوات (بدون MKT)
  ctx.save();
  ctx.beginPath();
  ctx.rect(plotLeft, plotTop, plotW, plotH);
  ctx.clip();

  channels.forEach((ch, cIdx) => {
    ctx.strokeStyle = ch.color;
    ctx.lineWidth = 1.6;
    ctx.beginPath();
    let started = false;

    plotRows.forEach((r, rIdx) => {
      const val = r.values[cIdx];
      if (val === null || val === undefined || isNaN(val)) return;
      const x = plotLeft + (rIdx / Math.max(1, plotRows.length - 1)) * plotW;
      const yMin = ch.type === 'RH' ? safeRhMin : safeTMin;
      const yMax = ch.type === 'RH' ? safeRhMax : safeTMax;
      const y = plotBottom - ((val - yMin) / Math.max(0.001, yMax - yMin)) * plotH;
      if (!started) { ctx.moveTo(x, y); started = true; }
      else { ctx.lineTo(x, y); }
    });
    ctx.stroke();
  });

  // خطوط الأحداث الرأسية المتقطعة
  const studyDays = String(currentProject?.duration_days || 7).padStart(2, '0');
  plotRows.forEach((r, rIdx) => {
    if (!r.eventLabel) return;
    const x = plotLeft + (rIdx / Math.max(1, plotRows.length - 1)) * plotW;

    ctx.save();
    ctx.setLineDash([4, 4]);
    ctx.strokeStyle = '#000000';
    ctx.lineWidth = 1.5;
    ctx.beginPath();
    ctx.moveTo(x, plotTop);
    ctx.lineTo(x, plotBottom);
    ctx.stroke();
    ctx.restore();

    const isEndOrTest = ['stab_end', 'door_open', 'door_close', 'power_cutoff', 'power_switchon', 'cycle_complete'].includes(r.eventType);
    const timeFormatted = isEndOrTest ? `${studyDays}:${r.timeStr}` : r.timeStr;
    const fullLabel = `${r.eventLabel} ${timeFormatted}`;

    ctx.save();
    ctx.translate(x + 4, plotBottom - 8);
    ctx.rotate(-Math.PI / 2);
    ctx.fillStyle = '#000000';
    ctx.font = '14px Inter, Arial, sans-serif';
    ctx.textAlign = 'left';
    ctx.fillText(fullLabel, 0, 0);
    ctx.restore();
  });

  ctx.restore();

  // صندوق Trace Identification في نفس الصفحة
  const legendTop = plotBottom + 56;
  const legendW = Math.min(plotW, Math.max(760, legendCols * 145));
  ctx.fillStyle = '#000000';
  ctx.font = 'italic bold 16px Inter, Arial, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText('Trace Identification', plotLeft, legendTop - 20);

  ctx.strokeStyle = '#000000';
  ctx.lineWidth = 1.5;
  ctx.strokeRect(plotLeft, legendTop, legendW, legendBoxH);

  const colW = legendW / legendCols;
  const fontSize = channels.length <= 40 ? 15 : channels.length <= 80 ? 13 : 11;
  ctx.font = `${fontSize}px Inter, Arial, sans-serif`;

  channels.forEach((ch, idx) => {
    const col = Math.floor(idx / legendRowsCount);
    const row = idx % legendRowsCount;
    const cx = plotLeft + col * colW + 8;
    const cy = legendTop + 7 + row * legendRowH;
    if (cy + fontSize > legendTop + legendBoxH) return;

    ctx.strokeStyle = ch.color;
    ctx.lineWidth = 2.5;
    ctx.beginPath();
    ctx.moveTo(cx, cy + fontSize * 0.55);
    ctx.lineTo(cx + 22, cy + fontSize * 0.55);
    ctx.stroke();

    ctx.fillStyle = '#000000';
    ctx.textAlign = 'left';
    ctx.fillText(`${idx + 1} ${ch.id}`, cx + 26, cy);
  });
}

// ==================== صفحة الملخص الإحصائي (بمعادلة الملف الأول Mean=(Min+Max)/2 و Hot/Cold Spot المختار) ====================
function drawStatisticalSummaryPage(ctx, W, H, pageSpec, lang) {
  const loggerStats = currentStats?.loggerStats || [];
  const hasRH = Boolean(mergedData?.hasRH);
  const startY = 135;

  ctx.fillStyle = '#0f172a';
  ctx.font = 'bold 23px Inter, Cairo, Arial, sans-serif';
  ctx.textAlign = 'left';
  const title = lang === 'ar'
    ? `ملخص التحليل الإحصائي — Mean = (Min + Max) / 2  (${pageSpec.statsPageNum}/${pageSpec.statsTotalPages})`
    : `Statistical Summary — Mean = (Min + Max) / 2  (${pageSpec.statsPageNum}/${pageSpec.statsTotalPages})`;
  ctx.fillText(title, 54, startY);

  // استخراج Hot/Cold Spot المعتمدين من قائمة التعديل اليدوي في الملف الأول
  const hotSerial = document.getElementById('hotSpotSelect')?.value;
  const coldSerial = document.getElementById('coldSpotSelect')?.value;
  const hotLg = loggerStats.find(l => l.serial === hotSerial) || loggerStats[0];
  const coldLg = loggerStats.find(l => l.serial === coldSerial) || loggerStats[0];

  // شريط ملخص الدراسة العلوي
  ctx.fillStyle = '#f8fafc';
  ctx.strokeStyle = '#94a3b8';
  ctx.lineWidth = 1.5;
  ctx.fillRect(54, startY + 36, W - 108, 66);
  ctx.strokeRect(54, startY + 36, W - 108, 66);

  ctx.font = 'bold 16px Inter, Arial, sans-serif';
  ctx.fillStyle = '#1d4ed8';
  ctx.fillText(`Overall Temp Avg: ${currentStats.overallTempAvg.toFixed(2)} °C`, 74, startY + 48);
  ctx.fillStyle = '#0f766e';
  const rhAvgTxt = currentStats.overallRhAvg !== null ? `${currentStats.overallRhAvg.toFixed(2)} %RH` : 'N/A';
  ctx.fillText(`Overall RH Avg: ${rhAvgTxt}`, 74, startY + 74);

  ctx.fillStyle = '#be123c';
  ctx.fillText(
    hotLg ? `Hot Spot: ${hotLg.dl_code} (${hotLg.level}) — ${hotLg.serial}  [Mean: ${hotLg.tMean.toFixed(1)}°C | Max: ${hotLg.tMax.toFixed(1)}°C]` : 'Hot Spot: -',
    520,
    startY + 48
  );
  ctx.fillStyle = '#0369a1';
  ctx.fillText(
    coldLg ? `Cold Spot: ${coldLg.dl_code} (${coldLg.level}) — ${coldLg.serial}  [Mean: ${coldLg.tMean.toFixed(1)}°C | Min: ${coldLg.tMin.toFixed(1)}°C]` : 'Cold Spot: -',
    520,
    startY + 74
  );

  // جدول الإحصائيات مقسم إلى عمودين جانبيين (حتى 28 جهاز في كل عمود = 56 جهاز في الصفحة الواحدة)
  const slice = loggerStats.slice(pageSpec.statsStart, pageSpec.statsEnd);
  const half = Math.ceil(slice.length / 2);
  const leftList = slice.slice(0, Math.min(28, half));
  const rightList = slice.slice(leftList.length);

  const tableTop = startY + 118;
  const rowH = 26;

  const drawSubTable = (items, originX) => {
    if (!items.length) return;
    const headers = hasRH
      ? ['Code', 'Serial', 'T.Min', 'T.Max', 'T.Mean', 'T.SD', 'RH.Min', 'RH.Max', 'RH.Mean', 'RH.SD']
      : ['Code', 'Level', 'Serial', 'T.Min', 'T.Max', 'T.Mean', 'T.Stdev'];
    const colWidths = hasRH
      ? [66, 118, 62, 62, 68, 60, 66, 66, 72, 62]
      : [85, 85, 160, 95, 95, 100, 95];
    const totalW = colWidths.reduce((a, b) => a + b, 0);

    ctx.fillStyle = '#1e293b';
    ctx.fillRect(originX, tableTop, totalW, rowH);
    ctx.fillStyle = '#ffffff';
    ctx.font = 'bold 13px Inter, Arial, sans-serif';
    ctx.textAlign = 'center';

    let cx = originX;
    headers.forEach((h, i) => {
      ctx.fillText(h, cx + colWidths[i] / 2, tableTop + 6);
      cx += colWidths[i];
    });

    items.forEach((lg, rIdx) => {
      const y = tableTop + (rIdx + 1) * rowH;
      ctx.fillStyle = rIdx % 2 === 0 ? '#ffffff' : '#f1f5f9';
      ctx.fillRect(originX, y, totalW, rowH);
      ctx.strokeStyle = '#cbd5e1';
      ctx.lineWidth = 1;
      ctx.strokeRect(originX, y, totalW, rowH);

      const vals = hasRH
        ? [
            lg.dl_code, lg.serial,
            lg.tMin.toFixed(1), lg.tMax.toFixed(1), lg.tMean.toFixed(1), lg.tStdev.toFixed(1),
            lg.rMin !== null ? lg.rMin.toFixed(1) : '-',
            lg.rMax !== null ? lg.rMax.toFixed(1) : '-',
            lg.rMean !== null ? lg.rMean.toFixed(1) : '-',
            lg.rStdev !== null ? lg.rStdev.toFixed(1) : '-'
          ]
        : [
            lg.dl_code, lg.level, lg.serial,
            lg.tMin.toFixed(1), lg.tMax.toFixed(1), lg.tMean.toFixed(1), lg.tStdev.toFixed(1)
          ];

      ctx.fillStyle = '#0f172a';
      ctx.font = '13px Inter, Arial, sans-serif';
      let vx = originX;
      vals.forEach((v, i) => {
        ctx.fillText(String(v), vx + colWidths[i] / 2, y + 6);
        vx += colWidths[i];
      });
    });
  };

  drawSubTable(leftList, 54);
  if (rightList.length) {
    drawSubTable(rightList, W / 2 + 12);
  }
}

// ==================== صفحات Data List (مطابقة لتنسيق TQSoft) ====================
function drawTqSoftDataListPage(ctx, W, H, pageSpec, tpl, lang) {
  const channels = pdfStudioState.channels;
  const rowsChunk = pageSpec.rowsChunk || [];
  let cursorY = 128;

  if (pageSpec.dataListPageNum === 1 && tpl.showSignatures !== false) {
    const sigX = (tpl.positions.sigBox?.x || 0.02) * W;
    ctx.fillStyle = '#000000';
    ctx.font = 'bold 16px Inter, Arial, sans-serif';
    ctx.textAlign = 'left';

    ctx.fillText(`Competent Person:  ${tpl.competentPerson || ''}`, sigX, cursorY);
    ctx.fillText(`Approved:  ${tpl.approvedBy || ''}`, sigX + 440, cursorY);
    ctx.fillText(`Sign:  ${tpl.sigStatus || 'VALID ESIG'}`, sigX + 860, cursorY);
    ctx.fillText(`Date/Time:  ${tpl.approvalDate || ''}`, sigX + 1140, cursorY);

    cursorY += 34;
  }

  const leftX = 48;
  const rightX = W - 48;
  const tableW = rightX - leftX;
  const timeColW = 135;
  const colsPerSubRow = 19;
  const subRowCount = Math.max(1, Math.ceil(channels.length / colsPerSubRow));
  const dataColW = (tableW - timeColW) / Math.min(colsPerSubRow, Math.max(1, channels.length));

  ctx.strokeStyle = '#000000';
  ctx.lineWidth = 1.5;
  ctx.beginPath();
  ctx.moveTo(leftX, cursorY);
  ctx.lineTo(rightX, cursorY);
  ctx.stroke();

  cursorY += 6;
  ctx.fillStyle = '#000000';
  ctx.font = 'bold 15px Inter, Arial, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText(lang === 'ar' ? 'الوقت' : 'Time', leftX + 6, cursorY);

  for (let sr = 0; sr < subRowCount; sr++) {
    const startC = sr * colsPerSubRow;
    const endC = Math.min(channels.length, startC + colsPerSubRow);
    for (let c = startC; c < endC; c++) {
      const colSlot = c - startC;
      const cx = leftX + timeColW + colSlot * dataColW + dataColW / 2;
      ctx.textAlign = 'center';
      ctx.font = 'bold 14px Inter, Arial, sans-serif';
      ctx.fillText(channels[c].id, cx, cursorY + sr * 20);
    }
  }
  cursorY += subRowCount * 20 + 4;

  const firstDateInChunk = rowsChunk[0]?.dateStr || '';
  ctx.textAlign = 'left';
  ctx.font = 'bold 15px Inter, Arial, sans-serif';
  ctx.fillText(firstDateInChunk, leftX + 6, cursorY);

  for (let sr = 0; sr < subRowCount; sr++) {
    const startC = sr * colsPerSubRow;
    const endC = Math.min(channels.length, startC + colsPerSubRow);
    for (let c = startC; c < endC; c++) {
      const colSlot = c - startC;
      const cx = leftX + timeColW + colSlot * dataColW + dataColW / 2;
      ctx.textAlign = 'center';
      ctx.font = '14px Inter, Arial, sans-serif';
      ctx.fillText(channels[c].unit, cx, cursorY + sr * 18);
    }
  }
  cursorY += subRowCount * 18 + 6;

  ctx.beginPath();
  ctx.moveTo(leftX, cursorY);
  ctx.lineTo(rightX, cursorY);
  ctx.stroke();
  cursorY += 8;

  let lastPrintedDate = firstDateInChunk;
  const lineStep = subRowCount * 18 + 6;

  rowsChunk.forEach(r => {
    if (cursorY > H - 70) return;

    if (r.dateStr && r.dateStr !== lastPrintedDate) {
      ctx.fillStyle = '#000000';
      ctx.font = 'bold 15px Inter, Arial, sans-serif';
      ctx.textAlign = 'left';
      ctx.fillText(r.dateStr, leftX + 6, cursorY);
      lastPrintedDate = r.dateStr;
      cursorY += 20;
    }

    if (r.eventLabel) {
      ctx.fillStyle = '#000000';
      ctx.font = 'bold 15px Inter, Arial, sans-serif';
      ctx.textAlign = 'left';
      ctx.fillText(r.timeStr, leftX + 6, cursorY);
      ctx.textAlign = 'center';
      ctx.fillText(r.eventLabel, leftX + tableW / 2, cursorY);
      cursorY += 20;
    }

    ctx.fillStyle = '#000000';
    ctx.font = '15px Inter, Arial, sans-serif';
    ctx.textAlign = 'left';
    ctx.fillText(r.timeStr, leftX + 6, cursorY);

    for (let sr = 0; sr < subRowCount; sr++) {
      const startC = sr * colsPerSubRow;
      const endC = Math.min(channels.length, startC + colsPerSubRow);
      for (let c = startC; c < endC; c++) {
        const colSlot = c - startC;
        const cx = leftX + timeColW + colSlot * dataColW + dataColW / 2;
        const v = r.values[c];
        ctx.textAlign = 'center';
        ctx.fillText(v !== null && v !== undefined ? Number(v).toFixed(1) : '', cx, cursorY + sr * 18);
      }
    }

    cursorY += lineStep;
  });
}

// ==================== توليد وتنزيل ملف الـ PDF الكامل ====================
async function generateAndDownloadFullPDF() {
  const btn = document.getElementById('downloadFullPdfBtn');
  const label = document.getElementById('downloadPdfBtnLabel');
  btn.disabled = true;

  try {
    const plan = buildPdfPagePlan();
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF({ orientation: 'landscape', unit: 'pt', format: [792, 612] });

    const offCanvas = document.createElement('canvas');
    offCanvas.width = 1584;
    offCanvas.height = 1224;

    for (let i = 0; i < plan.length; i++) {
      label.textContent = `جاري تجهيز صفحة ${i + 1} من ${plan.length}...`;
      await new Promise(r => setTimeout(r, 8));

      renderPageToCanvas(offCanvas, plan[i], i + 1, plan.length);
      const imgData = offCanvas.toDataURL('image/jpeg', 0.92);

      if (i > 0) doc.addPage([792, 612], 'landscape');
      doc.addImage(imgData, 'JPEG', 0, 0, 792, 612);
    }

    const safeName = (pdfStudioState.meta.warehouse || currentProject?.project_name || 'Study').replace(/[\\/:*?"<>|]/g, '_');
    doc.save(`${safeName}_TQSoft_Report.pdf`);
  } catch (err) {
    alert('حدث خطأ أثناء إنشاء ملف الـ PDF: ' + err.message);
  } finally {
    label.textContent = 'تنزيل التقرير الكامل (PDF)';
    btn.disabled = false;
  }
}
