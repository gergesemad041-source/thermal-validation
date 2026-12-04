/* ============================================================================
   app-prepost-studio.js — TQSoft Pre & Post Calibration Report Studio + 2-Point Cal Bridge
   Supports any logger count (5..200+), Temp-only or Temp+RH, Drag & Drop Header,
   Smart Realistic Value Generator, Searchable Value Editor, Admin Subscription Locks,
   and Optional 2-Point Linear Calibration Correction Bridge for Real-Cal Labs.
   ============================================================================ */

const DEFAULT_PREPOST_TEMPLATE = {
  jobRef: 'Warehouse',
  calFile: 'Thermal Mapping',
  competentPerson: 'Maro Emad',
  approvedBy: 'Samuel Kerollus',
  sigStatus: 'VALID ESIG',
  preDate: '',
  preTimeStart: '13:37:06',
  preTimeComp: '16:32:32',
  preTimeApp: '16:35:15',
  preRhTimeStart: '14:20:06',
  preRhTimeComp: '16:25:32',
  preRhTimeApp: '16:35:15',
  postDate: '',
  postTimeStart: '13:50:06',
  postTimeComp: '13:53:50',
  postTimeApp: '14:35:15',
  postRhTimeStart: '16:25:06',
  postRhTimeComp: '16:30:32',
  postRhTimeApp: '16:35:15',
  tempEquip: {
    instrument: 'Temp. Ref. Unit',
    manufacturer: 'GREISINGER',
    model: 'GMH 3710',
    serialNo: '32403068',
    testHouse: '',
    certNo: '',
    renewDate: '',
    uncertainty: ''
  },
  rhEquip: {
    instrument: 'Logger / Recorder',
    manufacturer: 'rotronic',
    model: '',
    serialNo: 'A19051560',
    testHouse: '',
    certNo: '',
    renewDate: '',
    uncertainty: ''
  },
  tempSetup: {
    stabRate: 0.5,
    stabMins: 2,
    refStab: 0.5,
    refMins: 1,
    allowedDev: 0.5,
    lowProg: 10,
    lowRef: 10.10,
    highProg: 40,
    highRef: 40.10,
    chkProg: 15,
    chkRef: 15.10,
    postChkProg: 15.0,
    postChkRef: 15.00
  },
  rhSetup: {
    stabRate: 1.0,
    stabMins: 2,
    refStab: 1.0,
    refMins: 1,
    allowedDev: 1.0,
    lowProg: 40,
    lowRef: 40.00,
    highProg: 80,
    highRef: 80.50,
    chkProg: 65,
    chkRef: 65.00,
    postChkProg: 65,
    postChkRef: 65.10
  },
  positions: {
    title:     { x: 0.35,  y: 0.00 },
    pageNum:   { x: 0.87,  y: 0.00 },
    jobRef:    { x: 0.00,  y: 0.06 },
    competent: { x: 0.00,  y: 0.48 },
    approved:  { x: 0.00,  y: 0.76 },
    sign:      { x: 0.38,  y: 0.48 },
    calFile:   { x: 0.70,  y: 0.06 },
    dates:     { x: 0.70,  y: 0.36 }
  }
};

let prePostState = {
  template: null,
  hasRH: true,
  includePost: true,
  includeRH: true,
  tempChannels: [],
  rhChannels: [],
  pages: [],
  currentPage: 0,
  canEditValues: true,
  activeEditorTab: 'temp',
  serialCalMap: {}
};

let activePrePostDrag = null;

// ==================== محرك التصحيح الخطي (2-Point Linear Bridge للشركات المعتمدة) ====================
window.prePostCalBridge = {
  enabled: false,
  mode: 'channel', // 'channel' | 'serial'

  isEnabled() {
    return Boolean(this.enabled);
  },

  getMode() {
    return this.mode;
  },

  setConfig(enabled, mode) {
    this.enabled = Boolean(enabled);
    if (mode === 'channel' || mode === 'serial') this.mode = mode;
  },

  applyLinear(rawVal, lowMeas, lowRef, highMeas, highRef) {
    if (rawVal === null || rawVal === undefined || isNaN(rawVal)) return rawVal;
    const lm = parseFloat(lowMeas), lr = parseFloat(lowRef);
    const hm = parseFloat(highMeas), hr = parseFloat(highRef);
    if (isNaN(lm) || isNaN(lr) || isNaN(hm) || isNaN(hr) || Math.abs(hm - lm) < 1e-6) {
      return rawVal;
    }
    const corrected = lr + ((rawVal - lm) * (hr - lr)) / (hm - lm);
    return Number(corrected.toFixed(1));
  },

  applyTemp(rawVal, channelIdx, serial) {
    if (!this.enabled || rawVal === null || rawVal === undefined || isNaN(rawVal)) return rawVal;
    if (this.mode === 'serial' && serial) {
      const rec = prePostState.serialCalMap[String(serial).trim().toUpperCase()];
      if (rec) return this.applyLinear(rawVal, rec.tLowMeas, rec.tLowRef, rec.tHighMeas, rec.tHighRef);
      return rawVal;
    }
    const ch = prePostState.tempChannels[channelIdx];
    const s = prePostState.template?.tempSetup;
    if (ch && s) return this.applyLinear(rawVal, ch.lowMeas, s.lowRef, ch.highMeas, s.highRef);
    return rawVal;
  },

  applyRh(rawVal, channelIdx, serial) {
    if (!this.enabled || rawVal === null || rawVal === undefined || isNaN(rawVal)) return rawVal;
    if (this.mode === 'serial' && serial) {
      const rec = prePostState.serialCalMap[String(serial).trim().toUpperCase()];
      if (rec) return this.applyLinear(rawVal, rec.rLowMeas, rec.rLowRef, rec.rHighMeas, rec.rHighRef);
      return rawVal;
    }
    const ch = prePostState.rhChannels[channelIdx];
    const s = prePostState.template?.rhSetup;
    if (ch && s) return this.applyLinear(rawVal, ch.lowMeas, s.lowRef, ch.highMeas, s.highRef);
    return rawVal;
  },

  getSerialCalCount() {
    return Object.keys(prePostState.serialCalMap || {}).length;
  },

  setSerialCalMap(mapObj) {
    prePostState.serialCalMap = mapObj || {};
  }
};

// ==================== حقن واجهة نافذة الاستوديو تلقائياً بدون إثقال index.html ====================
function ensurePrePostModalInjected() {
  if (document.getElementById('prePostStudioModal')) return;

  const modalHtml = `
  <div id="prePostStudioModal" class="fixed inset-0 z-50 hidden bg-slate-950/80 backdrop-blur-sm flex items-center justify-center p-2 md:p-4" dir="rtl">
    <div class="bg-slate-100 rounded-2xl shadow-2xl w-full max-w-[1520px] h-[95vh] flex flex-col overflow-hidden border border-slate-700">
      <div class="bg-slate-900 text-white px-4 py-3 flex flex-wrap items-center justify-between gap-3 border-b border-slate-700">
        <div>
          <h3 class="font-bold text-base md:text-lg flex items-center gap-2">
            <span>📋 استوديو تقرير المعايرة المسبقة واللاحقة (Pre &amp; Post Calibration Report)</span>
          </h3>
          <p class="text-[11px] text-slate-300">مطابق لتصميم TQSoft الرسمي (Portrait) — يتكيف تلقائياً مع عدد الحساسات ونوع الدراسة</p>
        </div>
        <div class="flex items-center gap-2">
          <button id="downloadPrePostPdfBtn" onclick="generateAndDownloadPrePostPDF()" class="bg-emerald-600 hover:bg-emerald-500 text-white font-bold px-4 py-2 rounded-xl text-sm flex items-center gap-2 shadow-lg transition">
            <span>⬇️</span>
            <span id="downloadPrePostPdfLabel">تنزيل تقرير Pre &amp; Post (PDF)</span>
          </button>
          <button onclick="closePrePostStudio()" class="bg-slate-700 hover:bg-rose-600 text-white font-bold px-3.5 py-2 rounded-xl text-sm transition">✕ إغلاق</button>
        </div>
      </div>

      <div class="flex-1 flex flex-col lg:flex-row overflow-hidden">
        <div class="w-full lg:w-[480px] xl:w-[520px] bg-slate-50 border-l border-slate-200 overflow-y-auto p-3.5 space-y-3.5 text-xs">

          <div class="bg-white p-3.5 rounded-xl border border-slate-200 space-y-2.5 shadow-sm">
            <div class="flex items-center justify-between border-b border-slate-100 pb-1.5">
              <span class="font-bold text-slate-800 text-sm">1. بيانات التقرير والتوقيعات</span>
              <span id="ppLoggerCountBadge" class="text-[10px] px-2 py-0.5 rounded font-bold bg-sky-100 text-sky-800">15 حساس</span>
            </div>
            <div class="grid grid-cols-2 gap-2">
              <div>
                <label class="block text-[11px] font-bold text-slate-600 mb-0.5">Job Ref. (اسم المخزن/المشروع)</label>
                <input id="ppJobRef" type="text" oninput="onPrePostMetaChange()" class="w-full border border-slate-300 rounded-lg px-2 py-1 font-en font-bold" />
              </div>
              <div>
                <label class="block text-[11px] font-bold text-slate-600 mb-0.5">Calibration File</label>
                <input id="ppCalFile" type="text" oninput="onPrePostMetaChange()" class="w-full border border-slate-300 rounded-lg px-2 py-1 font-en font-bold" />
              </div>
              <div>
                <label class="block text-[11px] font-bold text-slate-600 mb-0.5">Competent Person</label>
                <input id="ppCompetent" type="text" oninput="onPrePostMetaChange()" class="w-full border border-slate-300 rounded-lg px-2 py-1 font-en font-bold" />
              </div>
              <div>
                <label class="block text-[11px] font-bold text-slate-600 mb-0.5">Approved By</label>
                <input id="ppApproved" type="text" oninput="onPrePostMetaChange()" class="w-full border border-slate-300 rounded-lg px-2 py-1 font-en font-bold" />
              </div>
              <div>
                <label class="block text-[11px] font-bold text-slate-600 mb-0.5">Sign Status</label>
                <input id="ppSigStatus" type="text" oninput="onPrePostMetaChange()" class="w-full border border-slate-300 rounded-lg px-2 py-1 font-en font-bold" />
              </div>
              <div class="flex flex-col justify-end gap-1">
                <label class="flex items-center gap-1.5 cursor-pointer font-bold text-slate-700">
                  <input id="ppIncludePost" type="checkbox" checked onchange="onPrePostStructureChange()" class="w-3.5 h-3.5 rounded text-emerald-600" />
                  <span>تضمين تقرير Post-Cal Check</span>
                </label>
                <label id="ppIncludeRhWrap" class="flex items-center gap-1.5 cursor-pointer font-bold text-slate-700">
                  <input id="ppIncludeRH" type="checkbox" checked onchange="onPrePostStructureChange()" class="w-3.5 h-3.5 rounded text-emerald-600" />
                  <span>تضمين صفحات الرطوبة (%RH)</span>
                </label>
              </div>
            </div>

            <div class="grid grid-cols-2 gap-2 pt-1 border-t border-slate-100">
              <div>
                <label class="block text-[11px] font-bold text-slate-600 mb-0.5">تاريخ Pre-Cal (DD/MM/YYYY)</label>
                <input id="ppPreDate" type="text" oninput="onPrePostMetaChange()" class="w-full border border-slate-300 rounded-lg px-2 py-1 font-en font-bold" />
              </div>
              <div>
                <label class="block text-[11px] font-bold text-slate-600 mb-0.5">تاريخ Post-Cal (DD/MM/YYYY)</label>
                <input id="ppPostDate" type="text" oninput="onPrePostMetaChange()" class="w-full border border-slate-300 rounded-lg px-2 py-1 font-en font-bold" />
              </div>
            </div>
          </div>

          <div class="bg-white p-3.5 rounded-xl border border-slate-200 space-y-2 shadow-sm">
            <div class="flex items-center justify-between border-b border-slate-100 pb-1.5">
              <span class="font-bold text-slate-800 text-sm">2. تحريك عناصر الهيدر بالماوس (Drag &amp; Drop)</span>
              <div class="flex items-center gap-1.5">
                <button onclick="savePrePostCompanyTemplate()" class="bg-slate-800 hover:bg-slate-700 text-white px-2.5 py-1 rounded-lg text-[10px] font-bold">💾 تثبيت قالب الشركة</button>
                <button onclick="resetPrePostCompanyTemplate()" class="bg-slate-200 hover:bg-slate-300 text-slate-700 px-2 py-1 rounded-lg text-[10px] font-bold">استعادة</button>
              </div>
            </div>
            <div id="ppHeaderDndStage" dir="ltr" class="relative w-full h-24 bg-slate-50 border-2 border-dashed border-slate-300 rounded-lg overflow-hidden select-none"></div>
          </div>

          <div class="bg-white p-3.5 rounded-xl border border-slate-200 space-y-2.5 shadow-sm">
            <div class="flex items-center justify-between border-b border-slate-100 pb-1.5">
              <span class="font-bold text-slate-800 text-sm">3. أجهزة المرجع (Equipment) ونقاط الضبط</span>
              <select id="ppEquipTabSelect" onchange="switchPrePostSetupTab()" class="border border-slate-300 rounded px-2 py-0.5 text-[11px] font-bold bg-slate-50">
                <option value="temp">إعدادات الحرارة (°C)</option>
                <option value="rh">إعدادات الرطوبة (%RH)</option>
              </select>
            </div>

            <div id="ppTempSetupBox" class="space-y-2">
              <div class="grid grid-cols-2 gap-2">
                <div><label class="block text-[10px] text-slate-500 font-bold">Instrument</label><input id="ppTempInst" type="text" oninput="onPrePostMetaChange()" class="w-full border rounded px-2 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Manufacturer</label><input id="ppTempMfg" type="text" oninput="onPrePostMetaChange()" class="w-full border rounded px-2 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Model</label><input id="ppTempModel" type="text" oninput="onPrePostMetaChange()" class="w-full border rounded px-2 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Serial No.</label><input id="ppTempSerial" type="text" oninput="onPrePostMetaChange()" class="w-full border rounded px-2 py-1 font-en font-bold" /></div>
              </div>
              <div class="grid grid-cols-4 gap-1.5 pt-1 border-t border-slate-100">
                <div><label class="block text-[10px] text-slate-500 font-bold">Low Ref</label><input id="ppTLowRef" type="number" step="0.01" oninput="onPrePostSetpointChange('temp')" class="w-full border rounded px-1.5 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">High Ref</label><input id="ppTHighRef" type="number" step="0.01" oninput="onPrePostSetpointChange('temp')" class="w-full border rounded px-1.5 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Pre Chk</label><input id="ppTChkRef" type="number" step="0.01" oninput="onPrePostSetpointChange('temp')" class="w-full border rounded px-1.5 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Post Chk</label><input id="ppTPostRef" type="number" step="0.01" oninput="onPrePostSetpointChange('temp')" class="w-full border rounded px-1.5 py-1 font-en font-bold" /></div>
              </div>
              <div class="grid grid-cols-3 gap-1.5">
                <div><label class="block text-[10px] text-slate-500 font-bold">Allowed Dev (±°C)</label><input id="ppTAllowed" type="number" step="0.1" oninput="onPrePostMetaChange()" class="w-full border rounded px-1.5 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Cert. No.</label><input id="ppTCert" type="text" oninput="onPrePostMetaChange()" class="w-full border rounded px-1.5 py-1 font-en" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Uncertainty</label><input id="ppTUnc" type="text" oninput="onPrePostMetaChange()" class="w-full border rounded px-1.5 py-1 font-en" /></div>
              </div>
            </div>

            <div id="ppRhSetupBox" class="space-y-2 hidden">
              <div class="grid grid-cols-2 gap-2">
                <div><label class="block text-[10px] text-slate-500 font-bold">Instrument</label><input id="ppRhInst" type="text" oninput="onPrePostMetaChange()" class="w-full border rounded px-2 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Manufacturer</label><input id="ppRhMfg" type="text" oninput="onPrePostMetaChange()" class="w-full border rounded px-2 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Model</label><input id="ppRhModel" type="text" oninput="onPrePostMetaChange()" class="w-full border rounded px-2 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Serial No.</label><input id="ppRhSerial" type="text" oninput="onPrePostMetaChange()" class="w-full border rounded px-2 py-1 font-en font-bold" /></div>
              </div>
              <div class="grid grid-cols-4 gap-1.5 pt-1 border-t border-slate-100">
                <div><label class="block text-[10px] text-slate-500 font-bold">Low Ref</label><input id="ppRLowRef" type="number" step="0.01" oninput="onPrePostSetpointChange('rh')" class="w-full border rounded px-1.5 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">High Ref</label><input id="ppRHighRef" type="number" step="0.01" oninput="onPrePostSetpointChange('rh')" class="w-full border rounded px-1.5 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Pre Chk</label><input id="ppRChkRef" type="number" step="0.01" oninput="onPrePostSetpointChange('rh')" class="w-full border rounded px-1.5 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Post Chk</label><input id="ppRPostRef" type="number" step="0.01" oninput="onPrePostSetpointChange('rh')" class="w-full border rounded px-1.5 py-1 font-en font-bold" /></div>
              </div>
              <div class="grid grid-cols-3 gap-1.5">
                <div><label class="block text-[10px] text-slate-500 font-bold">Allowed Dev (±%)</label><input id="ppRAllowed" type="number" step="0.1" oninput="onPrePostMetaChange()" class="w-full border rounded px-1.5 py-1 font-en font-bold" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Cert. No.</label><input id="ppRCert" type="text" oninput="onPrePostMetaChange()" class="w-full border rounded px-1.5 py-1 font-en" /></div>
                <div><label class="block text-[10px] text-slate-500 font-bold">Uncertainty</label><input id="ppRUnc" type="text" oninput="onPrePostMetaChange()" class="w-full border rounded px-1.5 py-1 font-en" /></div>
              </div>
            </div>
          </div>

          <div class="bg-white p-3.5 rounded-xl border border-slate-200 space-y-2.5 shadow-sm">
            <div class="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-1.5">
              <div class="flex items-center gap-1.5">
                <span class="font-bold text-slate-800 text-sm">4. درجات الحساسات (Pre &amp; Post)</span>
                <span id="ppEditValuesBadge" class="text-[10px] px-2 py-0.5 rounded font-bold bg-emerald-100 text-emerald-800">🔓 متاح التعديل</span>
              </div>
              <button id="ppRegenerateBtn" onclick="regeneratePrePostMockValues()" class="bg-indigo-600 hover:bg-indigo-500 text-white px-2.5 py-1 rounded-lg text-[11px] font-bold transition">🔄 توليد أرقام جديدة</button>
            </div>

            <div class="flex items-center gap-2">
              <div class="flex rounded-lg overflow-hidden border border-slate-300 text-[11px] font-bold">
                <button id="ppTabTempBtn" onclick="switchPrePostEditorTab('temp')" class="px-3 py-1 bg-slate-800 text-white">حرارة (°C)</button>
                <button id="ppTabRhBtn" onclick="switchPrePostEditorTab('rh')" class="px-3 py-1 bg-white text-slate-700">رطوبة (%RH)</button>
              </div>
              <input id="ppChannelSearch" type="text" placeholder="🔍 بحث برقم القناة أو السيريال..." oninput="renderPrePostEditorTable()" class="flex-1 border border-slate-300 rounded-lg px-2 py-1 text-[11px]" />
            </div>

            <div class="max-h-64 overflow-y-auto border border-slate-200 rounded-lg">
              <table class="w-full text-[11px] text-center border-collapse font-en" dir="ltr">
                <thead class="bg-slate-800 text-white sticky top-0 z-10">
                  <tr>
                    <th class="p-1.5 border border-slate-700">Ch</th>
                    <th class="p-1.5 border border-slate-700">Low</th>
                    <th class="p-1.5 border border-slate-700">High</th>
                    <th class="p-1.5 border border-slate-700">Pre Chk</th>
                    <th class="p-1.5 border border-slate-700">Post Chk</th>
                    <th class="p-1.5 border border-slate-700">Status</th>
                  </tr>
                </thead>
                <tbody id="ppEditorTableBody" class="divide-y divide-slate-200 bg-white"></tbody>
              </table>
            </div>
          </div>

        </div>

        <div class="flex-1 bg-slate-200/90 flex flex-col overflow-hidden">
          <div class="bg-white border-b border-slate-300 px-3 py-2 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div class="flex flex-wrap items-center gap-1.5">
              <button onclick="jumpPrePostSection('pre_temp')" class="px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 font-bold text-slate-700">Pre-Cal Temp</button>
              <button id="ppJumpPreRhBtn" onclick="jumpPrePostSection('pre_rh')" class="px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 font-bold text-slate-700">Pre-Cal RH</button>
              <button id="ppJumpPostTempBtn" onclick="jumpPrePostSection('post_temp')" class="px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 font-bold text-slate-700">Post-Cal Temp</button>
              <button id="ppJumpPostRhBtn" onclick="jumpPrePostSection('post_rh')" class="px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 font-bold text-slate-700">Post-Cal RH</button>
            </div>
            <div class="flex items-center gap-2">
              <button onclick="changePrePostPreviewPage(-1)" class="px-3 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 text-white font-bold">السابق</button>
              <span id="ppPreviewPageIndicator" class="font-en font-bold text-slate-800 min-w-[95px] text-center">Page 1 of 10</span>
              <button onclick="changePrePostPreviewPage(1)" class="px-3 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 text-white font-bold">التالي</button>
            </div>
          </div>
          <div class="flex-1 overflow-auto p-4 flex justify-center items-start">
            <canvas id="prePostPreviewCanvas" width="1224" height="1584" class="bg-white shadow-2xl border border-slate-300 max-w-full h-auto" style="max-height: 82vh; width: auto;"></canvas>
          </div>
        </div>
      </div>
    </div>
  </div>`;

  document.body.insertAdjacentHTML('beforeend', modalHtml);
}

// ==================== فتح وإغلاق الاستوديو ====================
async function handleOpenPrePostStudioClick() {
  const perms = typeof getEffectivePermissions === 'function' ? getEffectivePermissions() : {};
  if (!isAdminDemoMode && perms.prePostReport === false) {
    if (typeof openLockedModal === 'function') {
      openLockedModal(
        'تقرير Pre & Post Calibration مقفول في الباقة الحالية',
        'خاصية إنشاء وتصدير تقارير المعايرة المسبقة واللاحقة (Pre & Post Calibration PDF) غير مفعّلة في باقة شركتك الحالية. برجاء التواصل مع الإدارة لتفعيلها.'
      );
    } else {
      alert('هذه الخاصية مقفولة في الباقة الحالية.');
    }
    return;
  }

  if (!currentStats || !mergedData) {
    return alert('من فضلك قم بتحميل ودمج ملفات الدراسة أولاً قبل فتح استوديو Pre & Post Calibration.');
  }

  ensurePrePostModalInjected();

  const canEdit = isAdminDemoMode || perms.editPrePostValues !== false;
  prePostState.canEditValues = canEdit;
  prePostState.hasRH = Boolean(mergedData.hasRH);

  let savedTpl = null;
  if (currentCompany && !isAdminDemoMode && typeof sb !== 'undefined') {
    try {
      const { data } = await sb.from('app_settings').select('value').eq('key', `prepost_template_${currentCompany.id}`).maybeSingle();
      if (data?.value) savedTpl = JSON.parse(data.value);
    } catch (e) {}
  }

  const tpl = mergePrePostTemplateWithDefaults(savedTpl);

  const timestamps = currentStats.timestamps || [];
  const startDt = parsePrePostDateSafe(timestamps[0]);
  const endDt = parsePrePostDateSafe(timestamps[timestamps.length - 1]);
  const preDt = new Date(startDt.getTime() - 2 * 86400000);
  const postDt = new Date(endDt.getTime() + 2 * 86400000);

  if (!savedTpl?.jobRef) {
    tpl.jobRef = (currentProject?.client_name || currentProject?.project_name || 'Warehouse').trim();
  }
  tpl.preDate = formatDDMMYYYY(preDt);
  tpl.postDate = formatDDMMYYYY(postDt);

  const lStats = currentStats.loggerStats || [];
  if (lStats.length && !savedTpl?.tempSetup) {
    const rawMin = Math.min(...lStats.map(s => s.tMin));
    const rawMax = Math.max(...lStats.map(s => s.tMax));
    if (rawMin < 0) {
      tpl.tempSetup.lowProg = -25; tpl.tempSetup.lowRef = -25.10;
      tpl.tempSetup.highProg = -10; tpl.tempSetup.highRef = -10.10;
      tpl.tempSetup.chkProg = -20; tpl.tempSetup.chkRef = -20.10;
      tpl.tempSetup.postChkProg = -20.0; tpl.tempSetup.postChkRef = -20.00;
    } else if (rawMax <= 12) {
      tpl.tempSetup.lowProg = 2; tpl.tempSetup.lowRef = 2.10;
      tpl.tempSetup.highProg = 8; tpl.tempSetup.highRef = 8.10;
      tpl.tempSetup.chkProg = 5; tpl.tempSetup.chkRef = 5.10;
      tpl.tempSetup.postChkProg = 5.0; tpl.tempSetup.postChkRef = 5.00;
    }
  }

  prePostState.template = tpl;
  prePostState.includePost = true;
  prePostState.includeRH = prePostState.hasRH;

  const count = lStats.length;
  if (prePostState.tempChannels.length !== count) {
    buildPrePostChannelsFromStudy(lStats, true);
  } else {
    lStats.forEach((lg, idx) => {
      prePostState.tempChannels[idx].serial = lg.serial || '';
      if (prePostState.rhChannels[idx]) prePostState.rhChannels[idx].serial = lg.serial || '';
    });
  }

  syncPrePostInputsFromState();
  initPrePostDragStage();
  rebuildPrePostPages();
  prePostState.currentPage = 0;

  document.getElementById('prePostStudioModal').classList.remove('hidden');
  renderPrePostEditorTable();
  renderPrePostPreview();
}

function closePrePostStudio() {
  document.getElementById('prePostStudioModal')?.classList.add('hidden');
}

function mergePrePostTemplateWithDefaults(saved) {
  const def = JSON.parse(JSON.stringify(DEFAULT_PREPOST_TEMPLATE));
  if (!saved) return def;
  const merged = Object.assign({}, def, saved);
  merged.tempEquip = Object.assign({}, def.tempEquip, saved.tempEquip || {});
  merged.rhEquip = Object.assign({}, def.rhEquip, saved.rhEquip || {});
  merged.tempSetup = Object.assign({}, def.tempSetup, saved.tempSetup || {});
  merged.rhSetup = Object.assign({}, def.rhSetup, saved.rhSetup || {});
  merged.positions = Object.assign({}, def.positions, saved.positions || {});
  return merged;
}

function parsePrePostDateSafe(tsVal) {
  if (typeof parseTimestampToMs === 'function' && currentStats?.timestamps) {
    const dayFirst = typeof detectDayFirstFormat === 'function' ? detectDayFirstFormat(currentStats.timestamps) : false;
    const ms = parseTimestampToMs(tsVal, dayFirst);
    if (!isNaN(ms)) return new Date(ms);
  }
  const d = new Date(tsVal);
  return isNaN(d.getTime()) ? new Date() : d;
}

function formatDDMMYYYY(dt) {
  return `${String(dt.getDate()).padStart(2, '0')}/${String(dt.getMonth() + 1).padStart(2, '0')}/${dt.getFullYear()}`;
}

// ==================== توليد أرقام معايرة وهمية واقعية ومتزنة ====================
function pickRandomFrom(arr) {
  return arr[Math.floor(Math.random() * arr.length)];
}

function buildPrePostChannelsFromStudy(loggerStats, generateFresh = true) {
  const tS = prePostState.template.tempSetup;
  const rS = prePostState.template.rhSetup;

  const tDevLowHigh = [-0.1, 0.0, 0.0, 0.1, 0.1];
  const tDevPreChk = [-0.1, 0.0, 0.1, 0.1, 0.2];
  const tDevPostChk = [0.0, 0.1, 0.1, 0.2, 0.3];

  const rDevLowHigh = [0.5, 0.6, 0.7, 0.7, 0.8];
  const rDevPreChk = [-0.7, -0.6, -0.5, -0.4, -0.4, -0.2];
  const rDevPostChk = [-0.8, -0.7, -0.6, -0.5, -0.4];

  prePostState.tempChannels = loggerStats.map((lg, i) => ({
    idx: i + 1,
    name: `Tmp${i + 1}`,
    dl_code: lg.dl_code || `DL-${String(i + 1).padStart(2, '0')}`,
    serial: lg.serial || '',
    lowMeas: Number((tS.lowRef + pickRandomFrom(tDevLowHigh)).toFixed(1)),
    highMeas: Number((tS.highRef + pickRandomFrom(tDevLowHigh)).toFixed(1)),
    preChkMeas: Number((tS.chkRef + pickRandomFrom(tDevPreChk)).toFixed(1)),
    postChkMeas: Number((tS.postChkRef + pickRandomFrom(tDevPostChk)).toFixed(1)),
    chgLow: 0.3,
    chgHigh: 0.3,
    chgPre: 0.3,
    chgPost: 0.3
  }));

  prePostState.rhChannels = loggerStats.map((lg, i) => ({
    idx: i + 1,
    name: `CH ${String(i + 1).padStart(3, '0')}`,
    dl_code: lg.dl_code || `DL-${String(i + 1).padStart(2, '0')}`,
    serial: lg.serial || '',
    lowMeas: Number((rS.lowRef + pickRandomFrom(rDevLowHigh)).toFixed(1)),
    highMeas: Number((rS.highRef + pickRandomFrom(rDevLowHigh)).toFixed(1)),
    preChkMeas: Number((rS.chkRef + pickRandomFrom(rDevPreChk)).toFixed(1)),
    postChkMeas: Number((rS.postChkRef + pickRandomFrom(rDevPostChk)).toFixed(1)),
    chgLow: 0.3,
    chgHigh: Math.random() < 0.15 ? 0.2 : 0.3,
    chgPre: Math.random() < 0.45 ? 0.2 : 0.3,
    chgPost: 0.3
  }));
}

function regeneratePrePostMockValues() {
  if (!prePostState.canEditValues) {
    if (typeof openLockedModal === 'function') {
      openLockedModal(
        'تحرير درجات Pre & Post مقفول في الباقة الحالية',
        'صلاحية تعديل أو إعادة توليد درجات الحساسات مقفولة في باقة شركتك الحالية.'
      );
    }
    return;
  }
  const lStats = currentStats?.loggerStats || [];
  buildPrePostChannelsFromStudy(lStats, true);
  renderPrePostEditorTable();
  renderPrePostPreview();
}

// ==================== مزامنة حقول الواجهة ====================
function syncPrePostInputsFromState() {
  const tpl = prePostState.template;
  document.getElementById('ppLoggerCountBadge').textContent =
    `${prePostState.tempChannels.length} حساس ${prePostState.hasRH ? '(حرارة + رطوبة)' : '(حرارة فقط)'}`;

  document.getElementById('ppJobRef').value = tpl.jobRef;
  document.getElementById('ppCalFile').value = tpl.calFile;
  document.getElementById('ppCompetent').value = tpl.competentPerson;
  document.getElementById('ppApproved').value = tpl.approvedBy;
  document.getElementById('ppSigStatus').value = tpl.sigStatus;
  document.getElementById('ppPreDate').value = tpl.preDate;
  document.getElementById('ppPostDate').value = tpl.postDate;

  document.getElementById('ppIncludePost').checked = prePostState.includePost;
  const rhWrap = document.getElementById('ppIncludeRhWrap');
  const rhChk = document.getElementById('ppIncludeRH');
  rhWrap.classList.toggle('hidden', !prePostState.hasRH);
  rhChk.checked = prePostState.includeRH;

  document.getElementById('ppTempInst').value = tpl.tempEquip.instrument;
  document.getElementById('ppTempMfg').value = tpl.tempEquip.manufacturer;
  document.getElementById('ppTempModel').value = tpl.tempEquip.model;
  document.getElementById('ppTempSerial').value = tpl.tempEquip.serialNo;
  document.getElementById('ppTCert').value = tpl.tempEquip.certNo || '';
  document.getElementById('ppTUnc').value = tpl.tempEquip.uncertainty || '';
  document.getElementById('ppTLowRef').value = tpl.tempSetup.lowRef;
  document.getElementById('ppTHighRef').value = tpl.tempSetup.highRef;
  document.getElementById('ppTChkRef').value = tpl.tempSetup.chkRef;
  document.getElementById('ppTPostRef').value = tpl.tempSetup.postChkRef;
  document.getElementById('ppTAllowed').value = tpl.tempSetup.allowedDev;

  document.getElementById('ppRhInst').value = tpl.rhEquip.instrument;
  document.getElementById('ppRhMfg').value = tpl.rhEquip.manufacturer;
  document.getElementById('ppRhModel').value = tpl.rhEquip.model;
  document.getElementById('ppRhSerial').value = tpl.rhEquip.serialNo;
  document.getElementById('ppRCert').value = tpl.rhEquip.certNo || '';
  document.getElementById('ppRUnc').value = tpl.rhEquip.uncertainty || '';
  document.getElementById('ppRLowRef').value = tpl.rhSetup.lowRef;
  document.getElementById('ppRHighRef').value = tpl.rhSetup.highRef;
  document.getElementById('ppRChkRef').value = tpl.rhSetup.chkRef;
  document.getElementById('ppRPostRef').value = tpl.rhSetup.postChkRef;
  document.getElementById('ppRAllowed').value = tpl.rhSetup.allowedDev;

  const editBadge = document.getElementById('ppEditValuesBadge');
  const regenBtn = document.getElementById('ppRegenerateBtn');
  if (prePostState.canEditValues) {
    editBadge.textContent = '🔓 متاح التعديل';
    editBadge.className = 'text-[10px] px-2 py-0.5 rounded font-bold bg-emerald-100 text-emerald-800';
    regenBtn.classList.remove('opacity-40');
  } else {
    editBadge.textContent = '🔒 للعرض فقط (حسب الباقة)';
    editBadge.className = 'text-[10px] px-2 py-0.5 rounded font-bold bg-amber-100 text-amber-800';
    regenBtn.classList.add('opacity-40');
  }

  document.getElementById('ppTabRhBtn').classList.toggle('hidden', !prePostState.hasRH);
  document.getElementById('ppJumpPreRhBtn').classList.toggle('hidden', !(prePostState.hasRH && prePostState.includeRH));
  document.getElementById('ppJumpPostTempBtn').classList.toggle('hidden', !prePostState.includePost);
  document.getElementById('ppJumpPostRhBtn').classList.toggle('hidden', !(prePostState.hasRH && prePostState.includeRH && prePostState.includePost));
}

function onPrePostMetaChange() {
  const tpl = prePostState.template;
  tpl.jobRef = document.getElementById('ppJobRef').value;
  tpl.calFile = document.getElementById('ppCalFile').value;
  tpl.competentPerson = document.getElementById('ppCompetent').value;
  tpl.approvedBy = document.getElementById('ppApproved').value;
  tpl.sigStatus = document.getElementById('ppSigStatus').value;
  tpl.preDate = document.getElementById('ppPreDate').value;
  tpl.postDate = document.getElementById('ppPostDate').value;

  tpl.tempEquip.instrument = document.getElementById('ppTempInst').value;
  tpl.tempEquip.manufacturer = document.getElementById('ppTempMfg').value;
  tpl.tempEquip.model = document.getElementById('ppTempModel').value;
  tpl.tempEquip.serialNo = document.getElementById('ppTempSerial').value;
  tpl.tempEquip.certNo = document.getElementById('ppTCert').value;
  tpl.tempEquip.uncertainty = document.getElementById('ppTUnc').value;
  tpl.tempSetup.allowedDev = parseFloat(document.getElementById('ppTAllowed').value) || 0.5;

  tpl.rhEquip.instrument = document.getElementById('ppRhInst').value;
  tpl.rhEquip.manufacturer = document.getElementById('ppRhMfg').value;
  tpl.rhEquip.model = document.getElementById('ppRhModel').value;
  tpl.rhEquip.serialNo = document.getElementById('ppRhSerial').value;
  tpl.rhEquip.certNo = document.getElementById('ppRCert').value;
  tpl.rhEquip.uncertainty = document.getElementById('ppRUnc').value;
  tpl.rhSetup.allowedDev = parseFloat(document.getElementById('ppRAllowed').value) || 1.0;

  initPrePostDragStage();
  renderPrePostEditorTable();
  renderPrePostPreview();
}

function onPrePostSetpointChange(kind) {
  const tpl = prePostState.template;
  if (kind === 'temp') {
    const newLow = parseFloat(document.getElementById('ppTLowRef').value);
    const newHigh = parseFloat(document.getElementById('ppTHighRef').value);
    const newChk = parseFloat(document.getElementById('ppTChkRef').value);
    const newPost = parseFloat(document.getElementById('ppTPostRef').value);
    const dLow = isNaN(newLow) ? 0 : (newLow - tpl.tempSetup.lowRef);
    const dHigh = isNaN(newHigh) ? 0 : (newHigh - tpl.tempSetup.highRef);
    const dChk = isNaN(newChk) ? 0 : (newChk - tpl.tempSetup.chkRef);
    const dPost = isNaN(newPost) ? 0 : (newPost - tpl.tempSetup.postChkRef);

    if (!isNaN(newLow)) { tpl.tempSetup.lowRef = newLow; tpl.tempSetup.lowProg = Math.round(newLow); }
    if (!isNaN(newHigh)) { tpl.tempSetup.highRef = newHigh; tpl.tempSetup.highProg = Math.round(newHigh); }
    if (!isNaN(newChk)) { tpl.tempSetup.chkRef = newChk; tpl.tempSetup.chkProg = Math.round(newChk); }
    if (!isNaN(newPost)) { tpl.tempSetup.postChkRef = newPost; tpl.tempSetup.postChkProg = Number(newPost.toFixed(1)); }

    prePostState.tempChannels.forEach(c => {
      c.lowMeas = Number((c.lowMeas + dLow).toFixed(1));
      c.highMeas = Number((c.highMeas + dHigh).toFixed(1));
      c.preChkMeas = Number((c.preChkMeas + dChk).toFixed(1));
      c.postChkMeas = Number((c.postChkMeas + dPost).toFixed(1));
    });
  } else {
    const newLow = parseFloat(document.getElementById('ppRLowRef').value);
    const newHigh = parseFloat(document.getElementById('ppRHighRef').value);
    const newChk = parseFloat(document.getElementById('ppRChkRef').value);
    const newPost = parseFloat(document.getElementById('ppRPostRef').value);
    const dLow = isNaN(newLow) ? 0 : (newLow - tpl.rhSetup.lowRef);
    const dHigh = isNaN(newHigh) ? 0 : (newHigh - tpl.rhSetup.highRef);
    const dChk = isNaN(newChk) ? 0 : (newChk - tpl.rhSetup.chkRef);
    const dPost = isNaN(newPost) ? 0 : (newPost - tpl.rhSetup.postChkRef);

    if (!isNaN(newLow)) { tpl.rhSetup.lowRef = newLow; tpl.rhSetup.lowProg = Math.round(newLow); }
    if (!isNaN(newHigh)) { tpl.rhSetup.highRef = newHigh; tpl.rhSetup.highProg = Math.round(newHigh); }
    if (!isNaN(newChk)) { tpl.rhSetup.chkRef = newChk; tpl.rhSetup.chkProg = Math.round(newChk); }
    if (!isNaN(newPost)) { tpl.rhSetup.postChkRef = newPost; tpl.rhSetup.postChkProg = Math.round(newPost); }

    prePostState.rhChannels.forEach(c => {
      c.lowMeas = Number((c.lowMeas + dLow).toFixed(1));
      c.highMeas = Number((c.highMeas + dHigh).toFixed(1));
      c.preChkMeas = Number((c.preChkMeas + dChk).toFixed(1));
      c.postChkMeas = Number((c.postChkMeas + dPost).toFixed(1));
    });
  }
  renderPrePostEditorTable();
  renderPrePostPreview();
}

function switchPrePostSetupTab() {
  const v = document.getElementById('ppEquipTabSelect').value;
  document.getElementById('ppTempSetupBox').classList.toggle('hidden', v !== 'temp');
  document.getElementById('ppRhSetupBox').classList.toggle('hidden', v !== 'rh');
}

function onPrePostStructureChange() {
  prePostState.includePost = document.getElementById('ppIncludePost').checked;
  prePostState.includeRH = prePostState.hasRH && document.getElementById('ppIncludeRH').checked;
  syncPrePostInputsFromState();
  rebuildPrePostPages();
  renderPrePostPreview();
}

// ==================== محرر السحب والإفلات لهيدر التقرير ====================
window.addEventListener('mousemove', (e) => {
  if (!activePrePostDrag) return;
  const { el, stage, key, startX, startY, origLeft, origTop } = activePrePostDrag;
  const dx = e.clientX - startX;
  const dy = e.clientY - startY;
  const maxW = Math.max(1, stage.clientWidth - el.offsetWidth);
  const maxH = Math.max(1, stage.clientHeight - el.offsetHeight);
  const newLeft = Math.max(0, Math.min(maxW, origLeft + dx));
  const newTop = Math.max(0, Math.min(maxH, origTop + dy));
  el.style.left = `${newLeft}px`;
  el.style.top = `${newTop}px`;
  if (prePostState.template?.positions?.[key]) {
    prePostState.template.positions[key].x = Number((newLeft / stage.clientWidth).toFixed(3));
    prePostState.template.positions[key].y = Number((newTop / stage.clientHeight).toFixed(3));
  }
});

window.addEventListener('mouseup', () => {
  if (!activePrePostDrag) return;
  activePrePostDrag.el.classList.remove('ring-2', 'ring-sky-500');
  activePrePostDrag = null;
  renderPrePostPreview();
});

function initPrePostDragStage() {
  const stage = document.getElementById('ppHeaderDndStage');
  const tpl = prePostState.template;
  if (!stage || !tpl) return;
  stage.innerHTML = '';

  const items = [
    { key: 'jobRef',    label: `Job: ${(tpl.jobRef || '').slice(0, 14)}` },
    { key: 'competent', label: `Comp: ${(tpl.competentPerson || '').slice(0, 12)}` },
    { key: 'approved',  label: `App: ${(tpl.approvedBy || '').slice(0, 12)}` },
    { key: 'sign',      label: `Sign: ${tpl.sigStatus || 'VALID'}` },
    { key: 'calFile',   label: `File: ${(tpl.calFile || '').slice(0, 12)}` },
    { key: 'dates',     label: `Date/Time` }
  ];

  items.forEach(item => {
    const pos = tpl.positions[item.key] || { x: 0.05, y: 0.1 };
    const el = document.createElement('div');
    el.className = 'absolute cursor-move px-1.5 py-0.5 rounded border border-slate-300 bg-white/95 text-[10px] font-en font-bold text-slate-800 shadow-sm hover:border-sky-500';
    el.style.left = `${pos.x * 100}%`;
    el.style.top = `${pos.y * 100}%`;
    el.textContent = item.label;
    el.addEventListener('mousedown', (e) => {
      e.preventDefault();
      el.classList.add('ring-2', 'ring-sky-500');
      activePrePostDrag = {
        el, stage, key: item.key,
        startX: e.clientX, startY: e.clientY,
        origLeft: el.offsetLeft, origTop: el.offsetTop
      };
    });
    stage.appendChild(el);
  });
}

async function savePrePostCompanyTemplate() {
  if (!prePostState.template) return;
  if (isAdminDemoMode || !currentCompany) {
    return alert('تم حفظ القالب مؤقتاً لوضع التجربة.');
  }
  try {
    const { error } = await sb.from('app_settings').upsert({
      key: `prepost_template_${currentCompany.id}`,
      value: JSON.stringify(prePostState.template),
      updated_at: new Date().toISOString()
    });
    if (error) throw error;
    alert(`تم تثبيت قالب Pre & Post لشركة (${currentCompany.company_name}) على السحابة بنجاح!`);
  } catch (err) {
    alert('خطأ أثناء حفظ القالب: ' + err.message);
  }
}

async function resetPrePostCompanyTemplate() {
  if (!confirm('هل تريد استعادة القالب الافتراضي لتقرير Pre & Post Calibration؟')) return;
  if (currentCompany && !isAdminDemoMode) {
    try { await sb.from('app_settings').delete().eq('key', `prepost_template_${currentCompany.id}`); } catch (e) {}
  }
  prePostState.template = JSON.parse(JSON.stringify(DEFAULT_PREPOST_TEMPLATE));
  handleOpenPrePostStudioClick();
}

// ==================== جدول تحرير درجات الحساسات (100+ حساس مع بحث) ====================
function switchPrePostEditorTab(tab) {
  prePostState.activeEditorTab = tab;
  const tBtn = document.getElementById('ppTabTempBtn');
  const rBtn = document.getElementById('ppTabRhBtn');
  if (tab === 'temp') {
    tBtn.className = 'px-3 py-1 bg-slate-800 text-white';
    rBtn.className = 'px-3 py-1 bg-white text-slate-700';
  } else {
    rBtn.className = 'px-3 py-1 bg-slate-800 text-white';
    tBtn.className = 'px-3 py-1 bg-white text-slate-700';
  }
  renderPrePostEditorTable();
}

function getChannelSpecStatus(ch, setup, checkType = 'cal') {
  const tol = Number(setup.allowedDev) || 0.5;
  if (checkType === 'pre_chk') {
    return Math.abs(ch.preChkMeas - setup.chkRef) <= tol + 1e-6 ? 'IN SPEC.' : 'OUT OF SPEC.';
  }
  if (checkType === 'post_chk') {
    return Math.abs(ch.postChkMeas - setup.postChkRef) <= tol + 1e-6 ? 'IN SPEC.' : 'OUT OF SPEC.';
  }
  const okLow = Math.abs(ch.lowMeas - setup.lowRef) <= tol + 1e-6;
  const okHigh = Math.abs(ch.highMeas - setup.highRef) <= tol + 1e-6;
  return (okLow && okHigh) ? 'IN SPEC.' : 'OUT OF SPEC.';
}

function renderPrePostEditorTable() {
  const tbody = document.getElementById('ppEditorTableBody');
  if (!tbody) return;
  const isTemp = prePostState.activeEditorTab === 'temp';
  const list = isTemp ? prePostState.tempChannels : prePostState.rhChannels;
  const setup = isTemp ? prePostState.template.tempSetup : prePostState.template.rhSetup;
  const q = (document.getElementById('ppChannelSearch')?.value || '').trim().toLowerCase();
  const disabledAttr = prePostState.canEditValues ? '' : 'disabled';
  const inputCls = prePostState.canEditValues
    ? 'w-14 border border-slate-300 rounded px-1 py-0.5 text-center font-bold bg-white focus:border-sky-500'
    : 'w-14 border border-slate-200 rounded px-1 py-0.5 text-center font-bold bg-slate-100 text-slate-500 cursor-not-allowed';

  const rowsHtml = [];
  list.forEach((ch, idx) => {
    const searchStr = `${ch.name} ${ch.dl_code} ${ch.serial}`.toLowerCase();
    if (q && !searchStr.includes(q)) return;

    const okAll =
      getChannelSpecStatus(ch, setup, 'cal') === 'IN SPEC.' &&
      getChannelSpecStatus(ch, setup, 'pre_chk') === 'IN SPEC.' &&
      getChannelSpecStatus(ch, setup, 'post_chk') === 'IN SPEC.';

    const badge = okAll
      ? '<span class="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 font-bold text-[10px]">IN SPEC.</span>'
      : '<span class="px-1.5 py-0.5 rounded bg-rose-100 text-rose-800 font-bold text-[10px]">OUT</span>';

    rowsHtml.push(`
      <tr class="hover:bg-slate-50">
        <td class="p-1 font-bold text-slate-800 border-r border-slate-200" title="${ch.serial}">${ch.name}</td>
        <td class="p-1"><input type="number" step="0.1" value="${ch.lowMeas.toFixed(1)}" ${disabledAttr} onchange="updatePrePostChannelVal('${isTemp ? 'temp' : 'rh'}', ${idx}, 'lowMeas', this.value)" class="${inputCls}" /></td>
        <td class="p-1"><input type="number" step="0.1" value="${ch.highMeas.toFixed(1)}" ${disabledAttr} onchange="updatePrePostChannelVal('${isTemp ? 'temp' : 'rh'}', ${idx}, 'highMeas', this.value)" class="${inputCls}" /></td>
        <td class="p-1"><input type="number" step="0.1" value="${ch.preChkMeas.toFixed(1)}" ${disabledAttr} onchange="updatePrePostChannelVal('${isTemp ? 'temp' : 'rh'}', ${idx}, 'preChkMeas', this.value)" class="${inputCls}" /></td>
        <td class="p-1"><input type="number" step="0.1" value="${ch.postChkMeas.toFixed(1)}" ${disabledAttr} onchange="updatePrePostChannelVal('${isTemp ? 'temp' : 'rh'}', ${idx}, 'postChkMeas', this.value)" class="${inputCls}" /></td>
        <td class="p-1">${badge}</td>
      </tr>
    `);
  });

  tbody.innerHTML = rowsHtml.join('') || '<tr><td colspan="6" class="p-3 text-slate-400">لا توجد قنوات مطابقة للبحث</td></tr>';
}

function updatePrePostChannelVal(kind, idx, field, valStr) {
  if (!prePostState.canEditValues) return;
  const num = parseFloat(valStr);
  if (isNaN(num)) return;
  const list = kind === 'temp' ? prePostState.tempChannels : prePostState.rhChannels;
  if (list[idx]) {
    list[idx][field] = Number(num.toFixed(1));
    renderPrePostEditorTable();
    renderPrePostPreview();
  }
}

// ==================== بناء خطة الصفحات الديناميكية (Portrait 612x792pt) ====================
function buildSectionBlocks(sectionKind) {
  const tpl = prePostState.template;
  const isTemp = sectionKind === 'pre_temp' || sectionKind === 'post_temp';
  const isPost = sectionKind === 'post_temp' || sectionKind === 'post_rh';
  const channels = isTemp ? prePostState.tempChannels : prePostState.rhChannels;
  const equip = isTemp ? tpl.tempEquip : tpl.rhEquip;
  const setup = isTemp ? tpl.tempSetup : tpl.rhSetup;
  const unit = isTemp ? '°C' : '%RH';
  const unitLabel = isTemp ? '(°C)' : '(%RH)';
  const chunks12 = [];
  for (let i = 0; i < channels.length; i += 12) chunks12.push(channels.slice(i, i + 12));

  const blocks = [];

  blocks.push({ type: 'equipment', equip, height: 222 });
  blocks.push({ type: 'stability_setup', setup, isPost, isTemp, unit, height: isPost ? 172 : 214 });

  if (!isPost) {
    blocks.push({
      type: 'point_stability',
      title: `LOW Point ${setup.lowRef.toFixed(2)} ${unit}   STABILITY REPORT`,
      startTime: isTemp ? '13:38:16' : '14:21:45',
      metTime: isTemp ? '13:41:26' : '14:23:47',
      elapsed: isTemp ? '00:03:11' : '00:02:03',
      refChange: isTemp ? `0.10 ${unit}` : `0.00 ${unit}`,
      maxChange: `0.3 ${unit}`,
      unitLabel,
      field: 'chgLow',
      chunks12,
      height: 112 + chunks12.length * 46
    });

    blocks.push({
      type: 'point_qualification',
      title: `LOW Point ${setup.lowRef.toFixed(2)} ${unit}   QUALIFICATION REPORT`,
      time: isTemp ? '13:41:26' : '14:23:47',
      refVal: setup.lowRef,
      unitLabel,
      field: 'lowMeas',
      chunks12,
      height: 44 + chunks12.length * 70
    });

    blocks.push({
      type: 'point_stability',
      title: `HIGH Point ${setup.highRef.toFixed(2)} ${unit}   STABILITY REPORT`,
      startTime: isTemp ? '13:41:30' : '14:23:52',
      metTime: isTemp ? '14:43:24' : '15:25:10',
      elapsed: isTemp ? '01:01:54' : '01:01:19',
      refChange: isTemp ? `0.10 ${unit}` : `0.50 ${unit}`,
      maxChange: `0.3 ${unit}`,
      unitLabel,
      field: 'chgHigh',
      chunks12,
      height: 112 + chunks12.length * 46
    });

    blocks.push({
      type: 'point_qualification',
      title: `HIGH Point ${setup.highRef.toFixed(2)} ${unit}   QUALIFICATION REPORT`,
      time: isTemp ? '14:43:24' : '15:25:10',
      refVal: setup.highRef,
      unitLabel,
      field: 'highMeas',
      chunks12,
      height: 44 + chunks12.length * 70
    });

    const calChunkSize = 22;
    for (let i = 0; i < channels.length; i += calChunkSize) {
      const slice = channels.slice(i, i + calChunkSize);
      blocks.push({
        type: 'cal_results',
        isContinuation: i > 0,
        slice,
        setup,
        unit,
        height: 76 + slice.length * 25
      });
    }

    blocks.push({
      type: 'point_stability',
      title: `FIRST CALIBRATION CHECK Point ${setup.chkRef.toFixed(2)} ${unit}   STABILITY REPORT`,
      startTime: isTemp ? '14:43:27' : '15:25:14',
      metTime: isTemp ? '15:48:53' : '16:25:54',
      elapsed: isTemp ? '01:05:26' : '01:00:41',
      refChange: `0.00 ${unit}`,
      maxChange: `0.3 ${unit}`,
      unitLabel,
      field: 'chgPre',
      chunks12,
      height: 112 + chunks12.length * 46
    });

    blocks.push({
      type: 'point_qualification',
      title: `FIRST CALIBRATION CHECK Point ${setup.chkRef.toFixed(2)} ${unit}   QUALIFICATION REPORT`,
      time: isTemp ? '15:48:53' : '16:25:54',
      refVal: setup.chkRef,
      unitLabel,
      field: 'preChkMeas',
      chunks12,
      height: 44 + chunks12.length * 70
    });

    const sumChunkSize = 30;
    for (let i = 0; i < channels.length; i += sumChunkSize) {
      const slice = channels.slice(i, i + sumChunkSize);
      blocks.push({
        type: 'check_summary',
        isContinuation: i > 0,
        slice,
        setup,
        checkType: 'pre_chk',
        height: 76 + slice.length * 25
      });
    }
  } else {
    blocks.push({
      type: 'point_stability',
      title: `FIRST CALIBRATION CHECK Point ${setup.postChkRef.toFixed(2)} ${unit}   STABILITY REPORT`,
      startTime: isTemp ? '13:51:12' : '16:26:39',
      metTime: isTemp ? '13:53:15' : '16:29:51',
      elapsed: isTemp ? '00:02:04' : '00:03:12',
      refChange: `0.00 ${unit}`,
      maxChange: `0.3 ${unit}`,
      unitLabel,
      field: 'chgPost',
      chunks12,
      height: 112 + chunks12.length * 46
    });

    blocks.push({
      type: 'point_qualification',
      title: `FIRST CALIBRATION CHECK Point ${setup.postChkRef.toFixed(2)} ${unit}   QUALIFICATION REPORT`,
      time: isTemp ? '13:53:15' : '16:29:51',
      refVal: setup.postChkRef,
      unitLabel,
      field: 'postChkMeas',
      chunks12,
      height: 44 + chunks12.length * 70
    });

    const sumChunkSize = 30;
    for (let i = 0; i < channels.length; i += sumChunkSize) {
      const slice = channels.slice(i, i + sumChunkSize);
      blocks.push({
        type: 'check_summary',
        isContinuation: i > 0,
        slice,
        setup,
        checkType: 'post_chk',
        height: 76 + slice.length * 25
      });
    }
  }

  return blocks;
}

function paginateSection(sectionKind, startPageNum) {
  const blocks = buildSectionBlocks(sectionKind);
  const topY = 232;
  const maxY = 1495;
  const pages = [];
  let currentBlocks = [];
  let curY = topY;

  blocks.forEach((blk) => {
    const gap = currentBlocks.length ? 22 : 0;
    if (currentBlocks.length > 0 && (curY + gap + blk.height > maxY)) {
      pages.push({ sectionKind, sectionPageNum: startPageNum + pages.length, blocks: currentBlocks });
      currentBlocks = [blk];
      curY = topY + blk.height;
    } else {
      currentBlocks.push(blk);
      curY += gap + blk.height;
    }
  });
  if (currentBlocks.length) {
    pages.push({ sectionKind, sectionPageNum: startPageNum + pages.length, blocks: currentBlocks });
  }
  return pages;
}

function rebuildPrePostPages() {
  const allPages = [];
  const preTempPages = paginateSection('pre_temp', 1);
  allPages.push(...preTempPages);
  if (prePostState.hasRH && prePostState.includeRH) {
    const preRhPages = paginateSection('pre_rh', preTempPages.length + 1);
    allPages.push(...preRhPages);
  }

  if (prePostState.includePost) {
    const postTempPages = paginateSection('post_temp', 1);
    allPages.push(...postTempPages);
    if (prePostState.hasRH && prePostState.includeRH) {
      const postRhPages = paginateSection('post_rh', postTempPages.length + 1);
      allPages.push(...postRhPages);
    }
  }

  prePostState.pages = allPages;
  if (prePostState.currentPage >= allPages.length) prePostState.currentPage = 0;
}

function changePrePostPreviewPage(delta) {
  const next = prePostState.currentPage + delta;
  if (next >= 0 && next < prePostState.pages.length) {
    prePostState.currentPage = next;
    renderPrePostPreview();
  }
}

function jumpPrePostSection(sectionKind) {
  const idx = prePostState.pages.findIndex(p => p.sectionKind === sectionKind);
  if (idx >= 0) {
    prePostState.currentPage = idx;
    renderPrePostPreview();
  }
}

function renderPrePostPreview() {
  const canvas = document.getElementById('prePostPreviewCanvas');
  if (!canvas || !prePostState.pages.length) return;
  const spec = prePostState.pages[prePostState.currentPage] || prePostState.pages[0];
  document.getElementById('ppPreviewPageIndicator').textContent =
    `Page ${prePostState.currentPage + 1} of ${prePostState.pages.length}`;
  renderPrePostPageToCanvas(canvas, spec);
}

// ==================== محرك رسم صفحات TQSoft Calibration Report (1224 x 1584) ====================
function renderPrePostPageToCanvas(canvas, pageSpec) {
  const W = canvas.width;  // 1224 (2x 612pt)
  const H = canvas.height; // 1584 (2x 792pt)
  const ctx = canvas.getContext('2d');
  const tpl = prePostState.template;
  const leftX = 136;
  const rightX = 1170;
  const contentW = rightX - leftX;

  ctx.save();
  ctx.direction = 'ltr';
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, W, H);

  const isPost = pageSpec.sectionKind === 'post_temp' || pageSpec.sectionKind === 'post_rh';
  const isRH = pageSpec.sectionKind === 'pre_rh' || pageSpec.sectionKind === 'post_rh';
  const pos = tpl.positions || DEFAULT_PREPOST_TEMPLATE.positions;

  ctx.fillStyle = '#000000';
  ctx.textBaseline = 'top';
  ctx.textAlign = 'center';
  ctx.font = 'bold 31px Inter, Arial, sans-serif';
  ctx.fillText(isPost ? 'Calibration Check Report' : 'Calibration Report', W / 2 + 25, 82);

  ctx.font = 'bold 19px Inter, Arial, sans-serif';
  ctx.textAlign = 'right';
  ctx.fillText(`Page ${pageSpec.sectionPageNum}`, rightX - 42, 84);

  const hTop = 122;
  const hBot = 210;
  const hH = hBot - hTop;
  drawRule(ctx, leftX, rightX, hTop, 1.4);
  drawRule(ctx, leftX, rightX, hBot, 1.4);

  ctx.fillStyle = '#000000';
  ctx.textAlign = 'left';
  ctx.textBaseline = 'top';
  ctx.font = 'bold 18px Inter, Arial, sans-serif';

  ctx.fillText(`Job Ref.:   ${tpl.jobRef || ''}`, leftX + pos.jobRef.x * contentW, hTop + pos.jobRef.y * hH);
  ctx.fillText(`Competent Person   ${tpl.competentPerson || ''}`, leftX + pos.competent.x * contentW, hTop + pos.competent.y * hH);
  ctx.fillText(`Approved   ${tpl.approvedBy || ''}`, leftX + pos.approved.x * contentW, hTop + pos.approved.y * hH);

  const sigX = leftX + pos.sign.x * contentW;
  ctx.fillText(`Sign: ${tpl.sigStatus || 'VALID ESIG'}`, sigX, hTop + pos.sign.y * hH);
  ctx.fillText(`Sign: ${tpl.sigStatus || 'VALID ESIG'}`, sigX, hTop + Math.min(0.78, pos.sign.y + 0.28) * hH);

  const cfX = leftX + pos.calFile.x * contentW;
  ctx.font = '17px Inter, Arial, sans-serif';
  ctx.fillText(`Calibration File:  ${tpl.calFile || ''}`, cfX, hTop + pos.calFile.y * hH);

  const dX = leftX + pos.dates.x * contentW;
  const dY0 = hTop + pos.dates.y * hH;
  const dateStr = isPost ? tpl.postDate : tpl.preDate;
  const t1 = isPost ? (isRH ? tpl.postRhTimeStart : tpl.postTimeStart) : (isRH ? tpl.preRhTimeStart : tpl.preTimeStart);
  const t2 = isPost ? (isRH ? tpl.postRhTimeComp : tpl.postTimeComp) : (isRH ? tpl.preRhTimeComp : tpl.preTimeComp);
  const t3 = isPost ? (isRH ? tpl.postRhTimeApp : tpl.postTimeApp) : (isRH ? tpl.preRhTimeApp : tpl.preTimeApp);

  ctx.font = '16px Inter, Arial, sans-serif';
  ctx.fillText(`Date: ${dateStr}   Time: ${t1}`, dX, dY0);
  ctx.fillText(`Date: ${dateStr}   Time: ${t2}`, dX, dY0 + 18);
  ctx.fillText(`Date: ${dateStr}   Time: ${t3}`, dX, dY0 + 36);

  let curY = 232;
  pageSpec.blocks.forEach((blk) => {
    curY = drawPrePostBlock(ctx, leftX, rightX, curY, blk);
    curY += 22;
  });

  ctx.restore();
}

function drawRule(ctx, x1, x2, y, w = 1.2) {
  ctx.strokeStyle = '#000000';
  ctx.lineWidth = w;
  ctx.beginPath();
  ctx.moveTo(x1, y);
  ctx.lineTo(x2, y);
  ctx.stroke();
}

function drawPrePostBlock(ctx, leftX, rightX, y, blk) {
  ctx.fillStyle = '#000000';
  ctx.textBaseline = 'top';
  ctx.textAlign = 'left';

  if (blk.type === 'equipment') {
    drawRule(ctx, leftX, rightX, y, 1.3);
    ctx.font = 'bold 18px Inter, Arial, sans-serif';
    ctx.fillText('EQUIPMENT', leftX, y + 4);
    drawRule(ctx, leftX, rightX, y + 24, 1.3);

    const rows = [
      ['Instrument', blk.equip.instrument],
      ['Manufacturer', blk.equip.manufacturer],
      ['Model', blk.equip.model],
      ['Serial No.', blk.equip.serialNo],
      ['Test House', blk.equip.testHouse],
      ['Cert. No.', blk.equip.certNo],
      ['Renew Date', blk.equip.renewDate],
      ['Uncertainty', blk.equip.uncertainty]
    ];
    let ry = y + 30;
    rows.forEach(([k, v]) => {
      ctx.font = 'bold 16px Inter, Arial, sans-serif';
      ctx.fillText(k, leftX, ry);
      ctx.font = '16px Inter, Arial, sans-serif';
      ctx.fillText(v || '', leftX + 145, ry);
      ry += 22;
    });
    drawRule(ctx, leftX, rightX, ry + 6, 1.3);
    return ry + 8;
  }

  if (blk.type === 'stability_setup') {
    const s = blk.setup;
    drawRule(ctx, leftX, rightX, y, 1.3);
    ctx.font = 'bold 18px Inter, Arial, sans-serif';
    ctx.fillText('STABILITY SET-UP', leftX, y + 4);
    drawRule(ctx, leftX, rightX, y + 24, 1.3);

    ctx.font = '16px Inter, Arial, sans-serif';
    let ry = y + 30;
    ctx.fillText(`${Number(s.stabRate).toFixed(1)} Degrees per minute for ${s.stabMins} minutes.`, leftX, ry);
    if (!blk.isPost) {
      ctx.fillText(`Report after stability for ${s.stabMins} minutes every 10 seconds.`, leftX + 630, ry);
    }
    ry += 21;
    ctx.fillText(`Reference stability criteria ${s.refStab} degrees for ${s.refMins} minute.`, leftX, ry);
    if (!blk.isPost) {
      ctx.fillText(`Report max deviation allowed ${s.allowedDev} ${blk.unit}`, leftX + 630, ry);
    }
    ry += 21;
    ctx.fillText(`Allowed deviation from Reference ${s.allowedDev} degrees.`, leftX, ry);
    ry += 24;

    ctx.font = 'bold 16px Inter, Arial, sans-serif';
    ctx.fillText('Programmed', leftX + 295, ry);
    ctx.fillText('Reference', leftX + 435, ry);
    if (blk.isPost) {
      ctx.fillText('Report max deviation allowed', leftX + 585, ry);
    }
    ry += 22;
    ctx.font = '16px Inter, Arial, sans-serif';
    ctx.fillText('Setpoints', leftX, ry);

    if (!blk.isPost) {
      ctx.fillText('Low', leftX + 190, ry);
      ctx.fillText(`${s.lowProg} ${blk.unit}`, leftX + 295, ry);
      ctx.fillText(`${s.lowRef.toFixed(2)} ${blk.unit}`, leftX + 435, ry);
      ry += 21;
      ctx.fillText('High', leftX + 190, ry);
      ctx.fillText(`${s.highProg} ${blk.unit}`, leftX + 295, ry);
      ctx.fillText(`${s.highRef.toFixed(2)} ${blk.unit}`, leftX + 435, ry);
      ry += 21;
      ctx.fillText('1st Check', leftX + 190, ry);
      ctx.fillText(`${s.chkProg} ${blk.unit}`, leftX + 295, ry);
      ctx.fillText(`${s.chkRef.toFixed(2)} ${blk.unit}`, leftX + 435, ry);
      ry += 24;
    } else {
      ctx.fillText('1st Check', leftX + 190, ry);
      ctx.fillText(`${s.postChkProg} ${blk.unit}`, leftX + 295, ry);
      ctx.fillText(`${s.postChkRef.toFixed(2)} ${blk.unit}`, leftX + 435, ry);
      ctx.fillText(`${Number(s.allowedDev).toFixed(1)} ${blk.unit}`, leftX + 585, ry);
      ry += 24;
    }
    return ry;
  }

  if (blk.type === 'point_stability') {
    drawRule(ctx, leftX, rightX, y, 1.3);
    ctx.font = 'bold 18px Inter, Arial, sans-serif';
    ctx.fillText(blk.title, leftX, y + 4);
    drawRule(ctx, leftX, rightX, y + 24, 1.3);

    ctx.font = '16px Inter, Arial, sans-serif';
    let ry = y + 30;
    ctx.fillText(`Start Time: ${blk.startTime}`, leftX, ry);
    ctx.fillText(`Time when stability requirements met: ${blk.metTime}`, leftX + 245, ry);
    ctx.fillText(`Elapsed time: ${blk.elapsed}`, leftX + 635, ry);
    ry += 22;
    ctx.fillText(`Reference change: ${blk.refChange}`, leftX, ry);
    ctx.fillText(`Maximum sensor change over last minute: ${blk.maxChange}`, leftX + 635, ry);
    ry += 28;

    const colStart = leftX + 188;
    const colW = (rightX - colStart) / 12;

    blk.chunks12.forEach((grp, gIdx) => {
      if (gIdx === 0) {
        ctx.font = 'bold 15px Inter, Arial, sans-serif';
        ctx.textAlign = 'left';
        ctx.fillText(`Change ${blk.unitLabel}`, leftX, ry + 20);
      }
      ctx.textAlign = 'center';
      grp.forEach((ch, cIdx) => {
        const cx = colStart + cIdx * colW + colW / 2;
        ctx.font = 'bold 15px Inter, Arial, sans-serif';
        ctx.fillText(ch.name, cx, ry);
        ctx.font = '15px Inter, Arial, sans-serif';
        ctx.fillText(Number(ch[blk.field] ?? 0.3).toFixed(1), cx, ry + 20);
      });
      ry += 44;
    });
    ctx.textAlign = 'left';
    return ry;
  }

  if (blk.type === 'point_qualification') {
    drawRule(ctx, leftX, rightX, y, 1.3);
    ctx.font = 'bold 18px Inter, Arial, sans-serif';
    ctx.fillText(blk.title, leftX, y + 4);
    drawRule(ctx, leftX, rightX, y + 24, 1.3);

    let ry = y + 30;
    const colStart = leftX + 188;
    const colW = (rightX - colStart) / 12;

    blk.chunks12.forEach((grp, gIdx) => {
      ctx.textAlign = 'left';
      if (gIdx === 0) {
        ctx.font = 'bold 15px Inter, Arial, sans-serif';
        ctx.fillText('Time', leftX, ry);
        ctx.fillText(`Ref. ${blk.unitLabel}`, leftX + 86, ry);
        ctx.font = '15px Inter, Arial, sans-serif';
        ctx.fillText(blk.time, leftX, ry + 21);
        ctx.fillText(blk.refVal.toFixed(2), leftX + 92, ry + 21);
        ctx.font = 'bold 15px Inter, Arial, sans-serif';
        ctx.fillText(`Deviation ${blk.unitLabel}`, leftX, ry + 42);
      }
      ctx.textAlign = 'center';
      grp.forEach((ch, cIdx) => {
        const cx = colStart + cIdx * colW + colW / 2;
        const meas = Number(ch[blk.field]);
        const dev = Number((meas - blk.refVal).toFixed(1));
        ctx.font = 'bold 15px Inter, Arial, sans-serif';
        ctx.fillText(ch.name, cx, ry);
        ctx.font = '15px Inter, Arial, sans-serif';
        ctx.fillText(meas.toFixed(1), cx, ry + 21);
        ctx.fillText(dev.toFixed(1), cx, ry + 42);
      });
      ry += 68;
    });
    ctx.textAlign = 'left';
    return ry;
  }

  if (blk.type === 'cal_results') {
    drawRule(ctx, leftX, rightX, y, 1.3);
    ctx.font = 'bold 18px Inter, Arial, sans-serif';
    ctx.fillText(blk.isContinuation ? 'CALIBRATION RESULTS (Cont.)' : 'CALIBRATION RESULTS', leftX, y + 4);
    drawRule(ctx, leftX, rightX, y + 24, 1.3);

    let ry = y + 30;
    ctx.font = 'bold 15px Inter, Arial, sans-serif';
    ctx.fillText('Channel', leftX, ry);
    ctx.fillText('Number', leftX, ry + 18);
    ctx.fillText('Status', leftX + 130, ry + 9);
    ctx.fillText('High', leftX + 250, ry);
    ctx.fillText('Ref.', leftX + 250, ry + 18);
    ctx.fillText('High', leftX + 370, ry);
    ctx.fillText('Measured', leftX + 370, ry + 18);
    ctx.fillText('Low', leftX + 510, ry);
    ctx.fillText('Ref.', leftX + 510, ry + 18);
    ctx.fillText('Low', leftX + 630, ry);
    ctx.fillText('Measured', leftX + 630, ry + 18);
    drawRule(ctx, leftX, rightX, ry + 38, 1.1);

    ry += 44;
    ctx.font = '15px Inter, Arial, sans-serif';
    blk.slice.forEach((ch) => {
      const status = getChannelSpecStatus(ch, blk.setup, 'cal');
      ctx.fillStyle = '#000000';
      ctx.fillText(`${ch.idx} (${ch.name})`, leftX, ry);
      ctx.fillStyle = status === 'IN SPEC.' ? '#000000' : '#b91c1c';
      ctx.fillText(status, leftX + 130, ry);
      ctx.fillStyle = '#000000';
      ctx.fillText(`${blk.setup.highRef.toFixed(2)} ${blk.unit}`, leftX + 250, ry);
      ctx.fillText(`${ch.highMeas.toFixed(1)} ${blk.unit}`, leftX + 370, ry);
      ctx.fillText(`${blk.setup.lowRef.toFixed(2)} ${blk.unit}`, leftX + 510, ry);
      ctx.fillText(`${ch.lowMeas.toFixed(1)} ${blk.unit}`, leftX + 630, ry);
      ry += 25;
    });
    return ry;
  }

  if (blk.type === 'check_summary') {
    drawRule(ctx, leftX, rightX, y, 1.3);
    ctx.font = 'bold 18px Inter, Arial, sans-serif';
    ctx.fillText(blk.isContinuation ? 'Calibration Check Summary Report (Cont.)' : 'Calibration Check Summary Report', leftX, y + 4);
    drawRule(ctx, leftX, rightX, y + 24, 1.3);

    let ry = y + 30;
    ctx.font = 'bold 15px Inter, Arial, sans-serif';
    ctx.fillText('Channel', leftX, ry);
    ctx.fillText('Number', leftX, ry + 18);
    ctx.fillText('Status', leftX + 150, ry + 9);
    drawRule(ctx, leftX, rightX, ry + 38, 1.1);

    ry += 44;
    ctx.font = '15px Inter, Arial, sans-serif';
    blk.slice.forEach((ch) => {
      const status = getChannelSpecStatus(ch, blk.setup, blk.checkType);
      ctx.fillStyle = '#000000';
      ctx.fillText(`${ch.idx} (${ch.name})`, leftX, ry);
      ctx.fillStyle = status === 'IN SPEC.' ? '#000000' : '#b91c1c';
      ctx.fillText(status, leftX + 150, ry);
      ry += 25;
    });
    ctx.fillStyle = '#000000';
    drawRule(ctx, leftX, rightX, ry + 6, 1.3);
    return ry + 8;
  }

  return y;
}

// ==================== توليد وتنزيل ملف الـ PDF (Portrait 612 x 792 pt) ====================
async function generateAndDownloadPrePostPDF() {
  const btn = document.getElementById('downloadPrePostPdfBtn');
  const label = document.getElementById('downloadPrePostPdfLabel');
  btn.disabled = true;

  try {
    rebuildPrePostPages();
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF({ orientation: 'portrait', unit: 'pt', format: [612, 792] });

    const offCanvas = document.createElement('canvas');
    offCanvas.width = 1224;
    offCanvas.height = 1584;

    for (let i = 0; i < prePostState.pages.length; i++) {
      label.textContent = `جاري تجهيز صفحة ${i + 1} من ${prePostState.pages.length}...`;
      await new Promise(r => setTimeout(r, 8));

      renderPrePostPageToCanvas(offCanvas, prePostState.pages[i]);
      const imgData = offCanvas.toDataURL('image/jpeg', 0.94);

      if (i > 0) doc.addPage([612, 792], 'portrait');
      doc.addImage(imgData, 'JPEG', 0, 0, 612, 792);
    }

    const cnt = prePostState.tempChannels.length;
    const suffix = (prePostState.hasRH && prePostState.includeRH) ? `${cnt} Temp & ${cnt} RH` : `${cnt} Temp`;
    const safeName = (prePostState.template.jobRef || 'Study').replace(/[\\/:*?"<>|]/g, '_');
    doc.save(`Pre_Post_${safeName}_${suffix}.pdf`);
  } catch (err) {
    alert('حدث خطأ أثناء إنشاء تقرير Pre & Post PDF: ' + err.message);
  } finally {
    label.textContent = 'تنزيل تقرير Pre & Post (PDF)';
    btn.disabled = false;
  }
}

// ==================== استيراد ملف Excel/CSV لمعايرة السيريالات (للشركات المعتمدة) ====================
async function handleImportSerialPreCalFile(event) {
  const file = event.target.files?.[0];
  if (!file || typeof XLSX === 'undefined') return;
  try {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    const map = {};
    rows.forEach((r) => {
      const norm = {};
      Object.keys(r).forEach(k => { norm[k.trim().toLowerCase()] = r[k]; });
      const serial = String(norm['serial'] || norm['serial number'] || norm['serial_no'] || '').trim().toUpperCase();
      if (!serial) return;
      map[serial] = {
        tLowRef: parseFloat(norm['t_low_ref'] ?? norm['t low ref']),
        tLowMeas: parseFloat(norm['t_low_meas'] ?? norm['t low meas']),
        tHighRef: parseFloat(norm['t_high_ref'] ?? norm['t high ref']),
        tHighMeas: parseFloat(norm['t_high_meas'] ?? norm['t high meas']),
        rLowRef: parseFloat(norm['rh_low_ref'] ?? norm['rh low ref']),
        rLowMeas: parseFloat(norm['rh_low_meas'] ?? norm['rh low meas']),
        rHighRef: parseFloat(norm['rh_high_ref'] ?? norm['rh high ref']),
        rHighMeas: parseFloat(norm['rh_high_meas'] ?? norm['rh high meas'])
      };
    });
    window.prePostCalBridge.setSerialCalMap(map);
    const count = Object.keys(map).length;
    alert(`تم استيراد معاملات المعايرة لـ ${count} داتا لوجر بنجاح!`);
    if (typeof recalculateCurrentStudyWithPreCal === 'function') recalculateCurrentStudyWithPreCal();
  } catch (err) {
    alert('تعذّر قراءة ملف معايرة السيريالات: ' + err.message);
  } finally {
    event.target.value = '';
  }
}
