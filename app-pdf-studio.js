/* ============================================================================
   app-pdf-studio.js — Pixel-Faithful TQSoft Report Engine (Charts + Full Grid Data List)
   ============================================================================ */

const DEFAULT_PDF_TEMPLATE = {
  labName: 'EESS',
  footerText: '',
  logoDataUrl: null,
  showSignatures: true,
  competentPerson: 'Maro Emad',
  approvedBy: 'Samuel Kerollus',
  sigStatus: 'VALID ESIG',
  approvalDate: '',
  positions: {
    warehouse: { x: 0.012, y: 0.10, visible: true, fontSize: 13 },
    cycleNo:   { x: 0.012, y: 0.40, visible: true, fontSize: 12 },
    serialNo:  { x: 0.012, y: 0.70, visible: true, fontSize: 12 },
    labName:   { x: 0.46,  y: 0.10, visible: true, fontSize: 14 },
    logo:      { x: 0.72,  y: 0.10, visible: true, fontSize: 12 },
    pageNum:   { x: 0.87,  y: 0.10, visible: true, fontSize: 12 },
    studyDate: { x: 0.87,  y: 0.40, visible: true, fontSize: 12 },
    footer:    { x: 0.34,  y: 0.72, visible: true, fontSize: 10 },
    sigBox:    { x: 0.01,  y: 0.55, visible: true, fontSize: 11 }
  }
};

const TQSOFT_PALETTE = [
  '#800000', '#000080', '#008000', '#800080', '#008080',
  '#808000', '#0000FF', '#FF0000', '#00A859', '#FF00FF',
  '#D97706', '#0284C7', '#4F46E5', '#BE123C', '#15803D',
  '#06B6D4', '#1E3A8A', '#111827', '#7C2D12', '#6D28D9',
  '#A16207', '#64748B', '#EA580C', '#0D9488', '#4338CA',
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
    startDateStr: '',
    startTimeStr: '09:11:05'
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
    startDateStr: rows[0]?.fullDateStr || new Date().toLocaleDateString('en-GB'),
    startTimeStr: rows[0]?.timeStr || '09:11:05'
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

  const totalRows = pdfStudioState.rows.length;
  pdfStudioState.startRowIdx = 0;
  pdfStudioState.endRowIdx = totalRows - 1;
  document.getElementById('pdfStartRowInput').value = 1;
  document.getElementById('pdfStartRowInput').max = totalRows;
  document.getElementById('pdfEndRowInput').value = totalRows;
  document.getElementById('pdfEndRowInput').max = totalRows;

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

// ==================== محرر السحب والإفلات ====================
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
    { key: 'cycleNo',   label: `Cycle: ${(pdfStudioState.meta.cycleNo || '').slice(0, 20)}...` },
    { key: 'serialNo',  label: `Serial: ${pdfStudioState.meta.serialNo || '-'}` },
    { key: 'labName',   label: tpl.labName || 'LAB' },
    { key: 'logo',      label: tpl.logoDataUrl ? '[LOGO]' : '🖼️ Logo' },
    { key: 'pageNum',   label: 'Page 1 of N' },
    { key: 'studyDate', label: pdfStudioState.meta.startDateStr || '' },
    { key: 'footer',    label: 'File Path / Footer' }
  ];

  items.forEach(item => {
    const pos = tpl.positions[item.key] || { x: 0.05, y: 0.1, visible: true };
    const el = document.createElement('div');
    el.className = 'dnd-item text-[10px] font-en font-bold text-slate-800 bg-white/90 shadow-sm';
    el.dir = 'ltr';
    el.style.left = `${pos.x * 100}%`;
    el.style.top = `${pos.y * 100}%`;
    el.textContent = item.label;
    el.title = 'اسحب بالماوس لتحريك العنصر داخل برواز الهيدر';

    el.addEventListener('mousedown', (e) => {
      e.preventDefault();
      el.classList.add('selected');
      activeDragContext = {
        el, stage, key: item.key,
        startX: e.clientX, startY: e.clientY,
        origLeft: el.offsetLeft, origTop: el.offsetTop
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
  recalculatePdfPageStructure();
  renderLivePreview();
}

function handleLogoUpload(event) {
  const file = event.target.files?.[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = (e) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement('canvas');
      const maxW = 280;
      const scale = Math.min(1, maxW / img.width);
      c.width = Math.round(img.width * scale);
      c.height = Math.round(img.height * scale);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      pdfStudioState.workingTemplate.logoDataUrl = c.toDataURL('image/png');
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
    try { await sb.from('app_settings').delete().eq('key', `pdf_template_${currentCompany.id}`); } catch (e) {}
  }
  handleOpenPdfStudioClick();
}

// ==================== تخطيط الصفحات الديناميكي (بدون قص أو تداخل) ====================
function getDataListRowMetrics(channelsCount) {
  const colsPerSubRow = 19;
  const subRowCount = Math.max(1, Math.ceil(channelsCount / colsPerSubRow));
  const subLineH = subRowCount <= 2 ? 23 : 19;
  const dataRowH = subRowCount * subLineH + 6; // ارتفاع صف القراءة الواحد
  const eventRowH = 28;                        // ارتفاع صف الحدث (Cycle Started / Door Open...)
  const dateRowH = 26;                         // ارتفاع صف تغير التاريخ
  const headerRowsH = (subRowCount * 22 + 8) + (subRowCount * 20 + 8);
  return { colsPerSubRow, subRowCount, subLineH, dataRowH, eventRowH, dateRowH, headerRowsH };
}

function buildPdfPagePlan() {
  const rows = pdfStudioState.rows.slice(pdfStudioState.startRowIdx, pdfStudioState.endRowIdx + 1);
  const channels = pdfStudioState.channels;
  const tpl = pdfStudioState.workingTemplate || DEFAULT_PDF_TEMPLATE;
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

  // تقسيم صفحات Data List بحساب الارتفاع الفعلي بالملي (مطابق لـ TQSoft)
  const metrics = getDataListRowMetrics(channels.length);
  const maxPageY = 1178; // أسفل الصفحة عند 1224
  const dataListChunks = [];
  let cursor = 0;
  let dlPageIdx = 0;

  while (cursor < rows.length) {
    const isFirstDl = dlPageIdx === 0;
    const headerBottomY = isFirstDl ? 164 : 122;
    const sigBlockH = (isFirstDl && tpl.showSignatures !== false) ? 74 : 0;
    let curY = headerBottomY + sigBlockH + 14 + metrics.headerRowsH;

    const chunk = [];
    let lastDate = rows[cursor]?.dateStr || '';

    while (cursor < rows.length) {
      const r = rows[cursor];
      let neededH = metrics.dataRowH;
      if (chunk.length > 0 && r.dateStr && r.dateStr !== lastDate) neededH += metrics.dateRowH;
      if (r.eventLabel) neededH += metrics.eventRowH;

      if (chunk.length > 0 && (curY + neededH > maxPageY)) break;

      chunk.push(r);
      if (r.dateStr) lastDate = r.dateStr;
      curY += neededH;
      cursor++;
    }

    dataListChunks.push(chunk);
    dlPageIdx++;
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

// ==================== محرك الرسم المطابق لـ TQSoft ====================
function renderPageToCanvas(canvas, pageSpec, globalPageNum, globalTotalPages) {
  const W = canvas.width;  // 1584 (2x 792pt)
  const H = canvas.height; // 1224 (2x 612pt)
  const ctx = canvas.getContext('2d');
  const tpl = pdfStudioState.workingTemplate;
  const lang = document.getElementById('pdfLangSelect').value;

  ctx.save();
  // إجبار اتجاه الرسم LTR منعاً لانعكاس النصوص الإنجليزية بسبب dir="rtl" في الصفحة
  ctx.direction = 'ltr';
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, W, H);

  drawTqSoftHeaderBox(ctx, W, H, tpl, pageSpec, globalPageNum, globalTotalPages, lang);

  if (pageSpec.type === 'full_chart' || pageSpec.type === 'zoom_chart') {
    drawTqSoft2DChart(ctx, W, H, pageSpec.type === 'zoom_chart', lang);
  } else if (pageSpec.type === 'stats_summary') {
    drawStatisticalSummaryPage(ctx, W, H, pageSpec, lang);
  } else if (pageSpec.type === 'data_list') {
    drawTqSoftDataListPage(ctx, W, H, pageSpec, tpl, lang);
  }

  ctx.restore();
}

// ==================== 1. برواز الهيدر العلوي المطابق لـ TQSoft ====================
function drawTqSoftHeaderBox(ctx, W, H, tpl, pageSpec, globalPageNum, globalTotalPages, lang) {
  const isDataList = pageSpec.type === 'data_list';
  const isCompactHeader = isDataList && pageSpec.dataListPageNum > 1;

  const boxX = isDataList ? 104 : 128;
  const boxW = isDataList ? (W - 156) : (W - 224);
  const boxY = 34;
  const boxH = isCompactHeader ? 88 : 130;

  // البرواز المستطيل الأسود المطابق لتقرير TQSoft
  ctx.strokeStyle = '#000000';
  ctx.lineWidth = 1.6;
  ctx.strokeRect(boxX, boxY, boxW, boxH);

  const pos = tpl.positions || DEFAULT_PDF_TEMPLATE.positions;
  ctx.fillStyle = '#000000';
  ctx.textBaseline = 'top';
  ctx.textAlign = 'left';

  // Warehouse
  if (pos.warehouse?.visible) {
    ctx.font = 'bold 20px Inter, Cairo, Arial, sans-serif';
    ctx.fillText(pdfStudioState.meta.warehouse, boxX + pos.warehouse.x * boxW, boxY + pos.warehouse.y * boxH);
  }

  // Cycle No.
  if (pos.cycleNo?.visible) {
    ctx.font = 'bold 17px Inter, Cairo, Arial, sans-serif';
    const label = lang === 'ar'
      ? `Cycle No.  ${pdfStudioState.meta.cycleNo}`
      : `Cycle No.   ${pdfStudioState.meta.cycleNo}`;
    ctx.fillText(label, boxX + pos.cycleNo.x * boxW, boxY + pos.cycleNo.y * boxH);
  }

  // Serial No. (يظهر على الرسومات وأول صفحة Data List)
  if (!isCompactHeader && pos.serialNo?.visible) {
    ctx.font = 'bold 17px Inter, Cairo, Arial, sans-serif';
    ctx.fillText(`Serial No.   ${pdfStudioState.meta.serialNo}`, boxX + pos.serialNo.x * boxW, boxY + pos.serialNo.y * boxH);
  }

  // Lab Name (EESS)
  if (pos.labName?.visible && tpl.labName) {
    ctx.font = 'bold 21px Inter, Cairo, Arial, sans-serif';
    ctx.fillText(tpl.labName, boxX + pos.labName.x * boxW, boxY + pos.labName.y * boxH);
  }

  // Logo Image
  if (pos.logo?.visible && tpl._logoImg) {
    ctx.drawImage(tpl._logoImg, boxX + pos.logo.x * boxW, boxY + pos.logo.y * boxH, 96, 46);
  }

  // Page Number (يظهر على صفحات Data List وملخص الإحصائيات)
  if (pos.pageNum?.visible && (isDataList || pageSpec.type === 'stats_summary')) {
    ctx.font = 'bold 18px Inter, Arial, sans-serif';
    const pTxt = isDataList
      ? `Page ${pageSpec.dataListPageNum} of ${pageSpec.dataListTotalPages}`
      : `Page ${globalPageNum} of ${globalTotalPages}`;
    ctx.fillText(pTxt, boxX + pos.pageNum.x * boxW, boxY + pos.pageNum.y * boxH);
  }

  // Study Start Date
  if (pos.studyDate?.visible) {
    ctx.font = 'bold 18px Inter, Arial, sans-serif';
    ctx.fillText(pdfStudioState.meta.startDateStr, boxX + pos.studyDate.x * boxW, boxY + pos.studyDate.y * boxH);
  }

  // File Path / Footer (داخل الهيدر في الصفحة الأولى والرسومات، أو حسب موضع السحب)
  if (!isCompactHeader && pos.footer?.visible && tpl.footerText) {
    ctx.font = '15px Inter, Cairo, Arial, sans-serif';
    ctx.fillStyle = '#0f172a';
    const fX = boxX + pos.footer.x * boxW;
    const fY = boxY + Math.min(0.80, pos.footer.y) * boxH;
    const maxW = boxX + boxW - fX - 10;
    ctx.fillText(tpl.footerText, fX, fY, Math.max(200, maxW));
  }
}

// ==================== 2. الرسم البياني 2D المطابق لـ TQSoft (كامل + زووم) ====================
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

  const plotLeft = 128;
  const plotRight = W - 96; // مساحة كافية يمين الرسم لتدريج %RH ونصوص الاختبارات
  const plotTop = 198;

  // صندوق Legend بمسافة آمنة تماماً أسفل التواريخ المائلة
  const legendCols = channels.length <= 30 ? 5 : channels.length <= 60 ? 8 : 11;
  const legendRowsCount = Math.ceil(channels.length / legendCols);
  const legendRowH = channels.length <= 40 ? 21 : channels.length <= 80 ? 16 : 13;
  const legendBoxH = Math.max(92, Math.min(200, legendRowsCount * legendRowH + 12));
  const xTickGap = 96; // مسافة كافية تماماً بين أسفل الرسم وعنوان Trace Identification
  const plotBottom = H - legendBoxH - xTickGap - 34;
  const plotW = plotRight - plotLeft;
  const plotH = plotBottom - plotTop;

  const tMinRaw = parseFloat(document.getElementById('pdfTempMin').value);
  const tMaxRaw = parseFloat(document.getElementById('pdfTempMax').value);
  const rhMinRaw = parseFloat(document.getElementById('pdfRhMin').value);
  const rhMaxRaw = parseFloat(document.getElementById('pdfRhMax').value);
  const safeTMin = isNaN(tMinRaw) ? 0 : tMinRaw;
  const safeTMax = isNaN(tMaxRaw) || tMaxRaw <= safeTMin ? safeTMin + 50 : tMaxRaw;
  const safeRhMin = isNaN(rhMinRaw) ? 0 : rhMinRaw;
  const safeRhMax = isNaN(rhMaxRaw) || rhMaxRaw <= safeRhMin ? safeRhMin + 100 : rhMaxRaw;

  const startMs = plotRows[0].timestamp.getTime();
  const endMs = plotRows[plotRows.length - 1].timestamp.getTime();
  const totalSpanMs = Math.max(1000, endMs - startMs);
  const msToX = (ms) => plotLeft + ((ms - startMs) / totalSpanMs) * plotW;

  // عناوين المحاور العليا
  ctx.fillStyle = '#000000';
  ctx.font = 'bold 17px Inter, Cairo, Arial, sans-serif';
  ctx.textBaseline = 'bottom';
  ctx.textAlign = 'left';
  ctx.fillText(lang === 'ar' ? 'Temperature °C — درجة الحرارة' : 'Temperature °C', plotLeft, plotTop - 6);

  const firstRhCh = channels.find(c => c.type === 'RH');
  if (firstRhCh) {
    ctx.textAlign = 'right';
    ctx.fillText(`${firstRhCh.id} %RH`, plotRight, plotTop - 6);
  }

  // 25 تقسيمة أفقية مطابقة لـ TQSoft
  const stepsY = 25;
  ctx.textBaseline = 'middle';
  ctx.font = '15px Inter, Arial, sans-serif';

  for (let i = 0; i <= stepsY; i++) {
    const frac = i / stepsY;
    const y = plotBottom - frac * plotH;

    ctx.strokeStyle = (i === 0 || i === stepsY) ? '#000000' : '#9ca3af';
    ctx.lineWidth = (i === 0 || i === stepsY) ? 1.5 : 0.8;
    ctx.beginPath();
    ctx.moveTo(plotLeft, y);
    ctx.lineTo(plotRight, y);
    ctx.stroke();

    const tVal = safeTMin + frac * (safeTMax - safeTMin);
    ctx.fillStyle = '#000000';
    ctx.textAlign = 'right';
    ctx.fillText(tVal.toFixed(1), plotLeft - 8, y);

    if (firstRhCh) {
      const rhVal = safeRhMin + frac * (safeRhMax - safeRhMin);
      ctx.textAlign = 'left';
      ctx.fillText(rhVal.toFixed(1), plotRight + 8, y);
    }
  }

  // المحور الزمني X: خطوط رأسية على بدايات الأيام الحقيقية (00:00) في الكامل، أو كل 20 دقيقة في الزووم
  const xTicks = [];
  if (!isZoom && totalSpanMs >= 36 * 3600 * 1000) {
    // كل 12 ساعة، وتكتب التسمية عند منتصف الليل 00:00 (مطابق لـ TQSoft Page 1)
    const firstDate = new Date(startMs);
    const firstMid = new Date(firstDate.getFullYear(), firstDate.getMonth(), firstDate.getDate(), 0, 0, 0).getTime();
    for (let t = firstMid; t <= endMs + 12 * 3600 * 1000; t += 12 * 3600 * 1000) {
      if (t < startMs || t > endMs) continue;
      const d = new Date(t);
      const isMidnight = d.getHours() === 0 && d.getMinutes() === 0;
      const lbl = isMidnight
        ? `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`
        : '';
      xTicks.push({ ms: t, label: lbl, major: isMidnight });
    }
  } else {
    // زووم أو دراسة قصيرة: خطوط كل 20 دقيقة (أو 15/30 حسب المدة)
    const stepMins = totalSpanMs <= 4 * 3600 * 1000 ? 15 : totalSpanMs <= 8 * 3600 * 1000 ? 20 : 30;
    const stepMsGrid = stepMins * 60 * 1000;
    const firstTick = Math.ceil(startMs / stepMsGrid) * stepMsGrid;
    for (let t = firstTick; t <= endMs; t += stepMsGrid) {
      const d = new Date(t);
      const lbl = `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}:00`;
      xTicks.push({ ms: t, label: lbl, major: true });
    }
  }

  // رسم الخطوط الرأسية والتواريخ المائلة بمسافة مريحة تحت الرسم
  xTicks.forEach(tk => {
    const x = msToX(tk.ms);
    ctx.strokeStyle = tk.major ? '#9ca3af' : '#d1d5db';
    ctx.lineWidth = tk.major ? 0.9 : 0.6;
    ctx.beginPath();
    ctx.moveTo(x, plotTop);
    ctx.lineTo(x, plotBottom);
    ctx.stroke();

    if (tk.label) {
      ctx.save();
      ctx.translate(x, plotBottom + 8);
      ctx.rotate(-Math.PI / 4);
      ctx.fillStyle = '#000000';
      ctx.font = '14px Inter, Arial, sans-serif';
      ctx.textAlign = 'right';
      ctx.textBaseline = 'top';
      ctx.fillText(tk.label, 0, 0);
      ctx.restore();
    }
  });

  // حدود البرواز اليسار واليمين للرسم
  ctx.strokeStyle = '#000000';
  ctx.lineWidth = 1.5;
  ctx.strokeRect(plotLeft, plotTop, plotW, plotH);

  // عنوان Time أسفل اليمين
  ctx.fillStyle = '#000000';
  ctx.font = 'bold 17px Inter, Cairo, Arial, sans-serif';
  ctx.textBaseline = 'top';
  ctx.textAlign = 'right';
  ctx.fillText(lang === 'ar' ? 'الزمن (Time)' : 'Time', plotRight, plotBottom + 66);

  // خطوط حدود القبول الاختيارية
  if (document.getElementById('pdfShowLimitsCheck').checked) {
    const limLow = parseFloat(document.getElementById('pdfLimitLow').value);
    const limHigh = parseFloat(document.getElementById('pdfLimitHigh').value);
    ctx.save();
    ctx.setLineDash([8, 6]);
    ctx.lineWidth = 1.8;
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
        ctx.textBaseline = 'bottom';
        ctx.fillText(`Limit ${lim.toFixed(1)}°C`, plotLeft + 10, yLim - 4);
      }
    });
    ctx.restore();
  }

  // رسم منحنيات القنوات بخط رفيع وحاد مطابق لـ TQSoft
  ctx.save();
  ctx.beginPath();
  ctx.rect(plotLeft, plotTop, plotW, plotH);
  ctx.clip();

  channels.forEach((ch, cIdx) => {
    ctx.strokeStyle = ch.color;
    ctx.lineWidth = 1.0;
    ctx.beginPath();
    let started = false;

    plotRows.forEach((r) => {
      const val = r.values[cIdx];
      if (val === null || val === undefined || isNaN(val)) return;
      const x = msToX(r.timestamp.getTime());
      const yMin = ch.type === 'RH' ? safeRhMin : safeTMin;
      const yMax = ch.type === 'RH' ? safeRhMax : safeTMax;
      const y = plotBottom - ((val - yMin) / Math.max(0.001, yMax - yMin)) * plotH;
      if (!started) { ctx.moveTo(x, y); started = true; }
      else { ctx.lineTo(x, y); }
    });
    ctx.stroke();
  });

  // الخطوط الرأسية المتقطعة للأحداث داخل منطقة الرسم
  const studyDays = String(currentProject?.duration_days || 7).padStart(2, '0');
  const eventDrawQueue = [];
  plotRows.forEach((r) => {
    if (!r.eventLabel) return;
    const x = msToX(r.timestamp.getTime());

    ctx.save();
    ctx.setLineDash([4, 4]);
    ctx.strokeStyle = '#000000';
    ctx.lineWidth = 1.1;
    ctx.beginPath();
    ctx.moveTo(x, plotTop);
    ctx.lineTo(x, plotBottom);
    ctx.stroke();
    ctx.restore();

    const isEndOrTest = ['stab_end', 'door_open', 'door_close', 'power_cutoff', 'power_switchon', 'cycle_complete'].includes(r.eventType);
    const timeFormatted = isEndOrTest ? `${studyDays}:${r.timeStr}` : r.timeStr;
    eventDrawQueue.push({ x, text: `${r.eventLabel} ${timeFormatted}`, isEndOrTest });
  });

  ctx.restore(); // إنهاء الـ clip قبل رسم النصوص عشان مفيش نص يتقص عند الحافة

  // رسم نصوص الأحداث الرأسية بتوزيع ذكي يمنع التداخل تماماً
  let lastLabelX = -999;
  eventDrawQueue.forEach((ev) => {
    let drawX = ev.x + 4;
    if (drawX - lastLabelX < 18) {
      drawX = lastLabelX + 18;
    }
    // في الرسم الكامل، لو وصلت النصوص لحافة اليمين نعرضها بوضوح بجانب المحور الأيمن مثل TQSoft
    if (drawX > plotRight - 6 && !isZoom) {
      drawX = Math.max(plotRight + 52, lastLabelX + 16);
    } else if (drawX > plotRight - 10 && isZoom) {
      drawX = plotRight - 10;
    }
    lastLabelX = drawX;

    ctx.save();
    ctx.translate(drawX, plotBottom - 8);
    ctx.rotate(-Math.PI / 2);
    ctx.fillStyle = '#000000';
    ctx.font = '13px Inter, Arial, sans-serif';
    ctx.textAlign = 'left';
    ctx.textBaseline = 'top';
    ctx.fillText(ev.text, 0, 0);
    ctx.restore();
  });

  // صندوق Trace Identification أسفل التواريخ بمسافة نظيفة تماماً
  const legendTop = plotBottom + xTickGap;
  const legendW = Math.min(plotW, Math.max(760, legendCols * 150));

  ctx.fillStyle = '#000000';
  ctx.font = 'italic bold 16px Inter, Arial, sans-serif';
  ctx.textAlign = 'left';
  ctx.textBaseline = 'bottom';
  ctx.fillText('Trace Identification', plotLeft, legendTop - 4);

  ctx.strokeStyle = '#000000';
  ctx.lineWidth = 1.4;
  ctx.strokeRect(plotLeft, legendTop, legendW, legendBoxH);

  const colW = legendW / legendCols;
  const fontSize = channels.length <= 40 ? 14 : channels.length <= 80 ? 12 : 10;
  ctx.font = `${fontSize}px Inter, Arial, sans-serif`;
  ctx.textBaseline = 'middle';

  channels.forEach((ch, idx) => {
    const col = Math.floor(idx / legendRowsCount);
    const row = idx % legendRowsCount;
    const cx = plotLeft + col * colW + 8;
    const cy = legendTop + 12 + row * legendRowH;
    if (cy + fontSize / 2 > legendTop + legendBoxH) return;

    ctx.strokeStyle = ch.color;
    ctx.lineWidth = 2.0;
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.lineTo(cx + 20, cy);
    ctx.stroke();

    ctx.fillStyle = '#000000';
    ctx.textAlign = 'left';
    ctx.fillText(`${idx + 1} ${ch.id}`, cx + 25, cy);
  });
}

// ==================== 3. صفحة الملخص الإحصائي (Mean = (Min+Max)/2) ====================
function drawStatisticalSummaryPage(ctx, W, H, pageSpec, lang) {
  const loggerStats = currentStats?.loggerStats || [];
  const hasRH = Boolean(mergedData?.hasRH);
  const startY = 180;

  ctx.fillStyle = '#0f172a';
  ctx.font = 'bold 22px Inter, Cairo, Arial, sans-serif';
  ctx.textAlign = 'left';
  ctx.textBaseline = 'top';
  const title = lang === 'ar'
    ? `Statistical Summary — Mean = (Min + Max) / 2  (${pageSpec.statsPageNum}/${pageSpec.statsTotalPages})`
    : `Statistical Summary — Mean = (Min + Max) / 2  (${pageSpec.statsPageNum}/${pageSpec.statsTotalPages})`;
  ctx.fillText(title, 104, startY);

  const hotSerial = document.getElementById('hotSpotSelect')?.value;
  const coldSerial = document.getElementById('coldSpotSelect')?.value;
  const hotLg = loggerStats.find(l => l.serial === hotSerial) || loggerStats[0];
  const coldLg = loggerStats.find(l => l.serial === coldSerial) || loggerStats[0];

  ctx.fillStyle = '#f8fafc';
  ctx.strokeStyle = '#64748b';
  ctx.lineWidth = 1.4;
  ctx.fillRect(104, startY + 34, W - 156, 62);
  ctx.strokeRect(104, startY + 34, W - 156, 62);

  ctx.font = 'bold 16px Inter, Arial, sans-serif';
  ctx.fillStyle = '#1d4ed8';
  ctx.fillText(`Overall Temp Avg: ${currentStats.overallTempAvg.toFixed(2)} °C`, 124, startY + 44);
  ctx.fillStyle = '#0f766e';
  const rhAvgTxt = currentStats.overallRhAvg !== null ? `${currentStats.overallRhAvg.toFixed(2)} %RH` : 'N/A';
  ctx.fillText(`Overall RH Avg: ${rhAvgTxt}`, 124, startY + 69);

  ctx.fillStyle = '#be123c';
  ctx.fillText(
    hotLg ? `Hot Spot: ${hotLg.dl_code} (${hotLg.level}) — ${hotLg.serial}  [Mean: ${hotLg.tMean.toFixed(1)}°C | Max: ${hotLg.tMax.toFixed(1)}°C]` : 'Hot Spot: -',
    540,
    startY + 44
  );
  ctx.fillStyle = '#0369a1';
  ctx.fillText(
    coldLg ? `Cold Spot: ${coldLg.dl_code} (${coldLg.level}) — ${coldLg.serial}  [Mean: ${coldLg.tMean.toFixed(1)}°C | Min: ${coldLg.tMin.toFixed(1)}°C]` : 'Cold Spot: -',
    540,
    startY + 69
  );

  const slice = loggerStats.slice(pageSpec.statsStart, pageSpec.statsEnd);
  const half = Math.ceil(slice.length / 2);
  const leftList = slice.slice(0, Math.min(28, half));
  const rightList = slice.slice(leftList.length);

  const tableTop = startY + 112;
  const rowH = 26;

  const drawSubTable = (items, originX) => {
    if (!items.length) return;
    const headers = hasRH
      ? ['Code', 'Serial', 'T.Min', 'T.Max', 'T.Mean', 'T.SD', 'RH.Min', 'RH.Max', 'RH.Mean', 'RH.SD']
      : ['Code', 'Level', 'Serial', 'T.Min', 'T.Max', 'T.Mean', 'T.Stdev'];
    const colWidths = hasRH
      ? [64, 114, 60, 60, 66, 58, 64, 64, 68, 60]
      : [84, 84, 155, 92, 92, 96, 92];
    const totalW = colWidths.reduce((a, b) => a + b, 0);

    ctx.fillStyle = '#1e293b';
    ctx.fillRect(originX, tableTop, totalW, rowH);
    ctx.fillStyle = '#ffffff';
    ctx.font = 'bold 13px Inter, Arial, sans-serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';

    let cx = originX;
    headers.forEach((h, i) => {
      ctx.fillText(h, cx + colWidths[i] / 2, tableTop + rowH / 2);
      cx += colWidths[i];
    });

    items.forEach((lg, rIdx) => {
      const y = tableTop + (rIdx + 1) * rowH;
      ctx.fillStyle = rIdx % 2 === 0 ? '#ffffff' : '#f1f5f9';
      ctx.fillRect(originX, y, totalW, rowH);
      ctx.strokeStyle = '#94a3b8';
      ctx.lineWidth = 0.9;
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
        ctx.fillText(String(v), vx + colWidths[i] / 2, y + rowH / 2);
        vx += colWidths[i];
      });
    });
  };

  drawSubTable(leftList, 104);
  if (rightList.length) {
    drawSubTable(rightList, W / 2 + 24);
  }
}

// ==================== 4. صفحات Data List بسطور وجدول TQSoft الكامل + توقيع على سطرين ====================
function drawTqSoftDataListPage(ctx, W, H, pageSpec, tpl, lang) {
  const channels = pdfStudioState.channels;
  const rowsChunk = pageSpec.rowsChunk || [];
  const isFirstDl = pageSpec.dataListPageNum === 1;

  const leftX = 104;
  const rightX = W - 52;
  const tableW = rightX - leftX;

  let cursorY = isFirstDl ? 164 : 122;

  // شريط التوقيع والاعتماد على سطرين (في أول صفحة Data List فقط — مطابق لـ TQSoft)
  if (isFirstDl && tpl.showSignatures !== false) {
    cursorY += 12;
    const appParts = String(tpl.approvalDate || '').trim().split(/\s+/);
    const appDate = appParts[0] || pdfStudioState.meta.startDateStr;
    const appTime = appParts[1] || '09:14:24';

    ctx.fillStyle = '#000000';
    ctx.font = 'bold 18px Inter, Arial, sans-serif';
    ctx.textAlign = 'left';
    ctx.textBaseline = 'top';

    // سطر 1: Competent Person
    ctx.fillText('Competent Person', leftX, cursorY);
    ctx.fillText(tpl.competentPerson || '', leftX + 240, cursorY);
    ctx.fillText('Sign', leftX + 590, cursorY);
    ctx.fillText(tpl.sigStatus || 'VALID ESIG', leftX + 700, cursorY);
    ctx.fillText(`Date   ${pdfStudioState.meta.startDateStr}`, leftX + 980, cursorY);
    ctx.fillText(`Time   ${pdfStudioState.meta.startTimeStr}`, leftX + 1230, cursorY);

    cursorY += 32;

    // سطر 2: Approved
    ctx.fillText('Approved', leftX, cursorY);
    ctx.fillText(tpl.approvedBy || '', leftX + 240, cursorY);
    ctx.fillText('Sign', leftX + 590, cursorY);
    ctx.fillText(tpl.sigStatus || 'VALID ESIG', leftX + 700, cursorY);
    ctx.fillText(`Date   ${appDate}`, leftX + 980, cursorY);
    ctx.fillText(`Time   ${appTime}`, leftX + 1230, cursorY);

    cursorY += 30;
  } else {
    cursorY += 14;
  }

  // إعدادات أعمدة جدول TQSoft (عمود Time + حتى 19 عمود قراءات)
  const metrics = getDataListRowMetrics(channels.length);
  const { colsPerSubRow, subRowCount, subLineH, dataRowH, eventRowH, dateRowH } = metrics;
  const visibleDataCols = Math.min(colsPerSubRow, Math.max(1, channels.length));
  const timeColW = 104;
  const dataColW = (tableW - timeColW) / visibleDataCols;

  // دالة مساعدة لرسم خطوط رأسية لكل الأعمدة بين y1 و y2
  const drawColumnDividers = (y1, y2, includeDataCols = true) => {
    ctx.strokeStyle = '#000000';
    ctx.lineWidth = 0.9;
    // خط يسار الجدول ويمينه
    ctx.beginPath();
    ctx.moveTo(leftX, y1); ctx.lineTo(leftX, y2);
    ctx.moveTo(leftX + timeColW, y1); ctx.lineTo(leftX + timeColW, y2);
    ctx.moveTo(rightX, y1); ctx.lineTo(rightX, y2);
    if (includeDataCols) {
      for (let col = 1; col < visibleDataCols; col++) {
        const vx = leftX + timeColW + col * dataColW;
        ctx.moveTo(vx, y1);
        ctx.lineTo(vx, y2);
      }
    }
    ctx.stroke();
  };

  const drawHLine = (y, weight = 0.9) => {
    ctx.strokeStyle = '#000000';
    ctx.lineWidth = weight;
    ctx.beginPath();
    ctx.moveTo(leftX, y);
    ctx.lineTo(rightX, y);
    ctx.stroke();
  };

  // ==================== رأس الجدول (أسماء القنوات) ====================
  const nameHeaderH = subRowCount * 22 + 8;
  drawHLine(cursorY, 1.3);
  drawColumnDividers(cursorY, cursorY + nameHeaderH, true);

  ctx.fillStyle = '#000000';
  ctx.font = 'bold 14px Inter, Arial, sans-serif';
  ctx.textBaseline = 'middle';
  ctx.textAlign = 'center';
  ctx.fillText(lang === 'ar' ? 'الوقت' : 'Time', leftX + timeColW / 2, cursorY + 14);

  for (let sr = 0; sr < subRowCount; sr++) {
    const startC = sr * colsPerSubRow;
    const endC = Math.min(channels.length, startC + colsPerSubRow);
    for (let c = startC; c < endC; c++) {
      const colSlot = c - startC;
      const cx = leftX + timeColW + colSlot * dataColW + dataColW / 2;
      const cy = cursorY + 14 + sr * 22;
      ctx.font = 'bold 13px Inter, Arial, sans-serif';
      ctx.fillText(channels[c].id, cx, cy, dataColW - 4);
    }
  }
  cursorY += nameHeaderH;

  // ==================== صف التاريخ والوحدات (°C / %RH) ====================
  const unitHeaderH = subRowCount * 20 + 8;
  drawHLine(cursorY, 1.0);
  drawColumnDividers(cursorY, cursorY + unitHeaderH, true);

  const firstDateInChunk = rowsChunk[0]?.dateStr || '';
  ctx.fillStyle = '#000000';
  ctx.font = 'bold 14px Inter, Arial, sans-serif';
  ctx.textAlign = 'center';
  ctx.fillText(firstDateInChunk, leftX + timeColW / 2, cursorY + 13);

  for (let sr = 0; sr < subRowCount; sr++) {
    const startC = sr * colsPerSubRow;
    const endC = Math.min(channels.length, startC + colsPerSubRow);
    for (let c = startC; c < endC; c++) {
      const colSlot = c - startC;
      const cx = leftX + timeColW + colSlot * dataColW + dataColW / 2;
      const cy = cursorY + 13 + sr * 20;
      ctx.font = '13px Inter, Arial, sans-serif';
      ctx.fillText(channels[c].unit, cx, cy);
    }
  }
  cursorY += unitHeaderH;
  drawHLine(cursorY, 1.2);

  // ==================== صفوف البيانات والأحداث بحدود وجدول كامل ====================
  let lastPrintedDate = firstDateInChunk;

  rowsChunk.forEach((r, idx) => {
    // 1. صف تغيّر التاريخ عند منتصف الليل
    if (idx > 0 && r.dateStr && r.dateStr !== lastPrintedDate) {
      drawColumnDividers(cursorY, cursorY + dateRowH, false);
      ctx.fillStyle = '#000000';
      ctx.font = 'bold 14px Inter, Arial, sans-serif';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(r.dateStr, leftX + timeColW / 2, cursorY + dateRowH / 2);
      cursorY += dateRowH;
      drawHLine(cursorY, 0.9);
      lastPrintedDate = r.dateStr;
    }

    // 2. صف الحدث المدمج (Cycle Started / Stabilization Start / Door Open / Cycle Complete...)
    if (r.eventLabel) {
      drawColumnDividers(cursorY, cursorY + eventRowH, false);
      ctx.fillStyle = '#000000';
      ctx.font = 'bold 14px Inter, Arial, sans-serif';
      ctx.textBaseline = 'middle';
      ctx.textAlign = 'center';
      ctx.fillText(r.timeStr, leftX + timeColW / 2, cursorY + eventRowH / 2);
      ctx.fillText(r.eventLabel, leftX + timeColW + (tableW - timeColW) / 2, cursorY + eventRowH / 2);
      cursorY += eventRowH;
      drawHLine(cursorY, 0.9);
    }

    // 3. صف القراءة الزمنية بكامل أعمدته المحددة بالسطور الرأسية والأفقية
    drawColumnDividers(cursorY, cursorY + dataRowH, true);
    ctx.fillStyle = '#000000';
    ctx.textBaseline = 'middle';

    // الوقت داخل عمود Time
    ctx.font = '14px Inter, Arial, sans-serif';
    ctx.textAlign = 'center';
    ctx.fillText(r.timeStr, leftX + timeColW / 2, cursorY + 14);

    // قيم القنوات (السطر الفرعي الأول + الثاني... داخل نفس صف الوقت)
    for (let sr = 0; sr < subRowCount; sr++) {
      const startC = sr * colsPerSubRow;
      const endC = Math.min(channels.length, startC + colsPerSubRow);
      for (let c = startC; c < endC; c++) {
        const colSlot = c - startC;
        const cx = leftX + timeColW + colSlot * dataColW + dataColW / 2;
        const cy = cursorY + 14 + sr * subLineH;
        const v = r.values[c];
        ctx.font = '14px Inter, Arial, sans-serif';
        ctx.textAlign = 'center';
        ctx.fillText(v !== null && v !== undefined ? Number(v).toFixed(1) : '', cx, cy);
      }
    }

    cursorY += dataRowH;
    drawHLine(cursorY, 0.9);
  });
}

// ==================== 5. توليد وتنزيل ملف الـ PDF الكامل ====================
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
      const imgData = offCanvas.toDataURL('image/jpeg', 0.94);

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
