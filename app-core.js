/* ============================================================================
   app-core.js — Supabase, Auth, Admin RBAC, Dashboard, Master Sheet, Datasheet
   ============================================================================ */

const SUPABASE_URL = "https://qgwnhzxvainrfecdyeit.supabase.co";
const SUPABASE_ANON_KEY = "sb_publishable_8EXwaWHREJjNDLIhtgjWvQ_xqI4ai5y";
const DEFAULT_ADMIN_CODE = "Gg01009914658";
const RETENTION_DAYS = 30;

const sb = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

if ('serviceWorker' in navigator) {
  navigator.serviceWorker.register('./sw.js').catch(() => {});
}

// ==================== الحالة العامة المشتركة بين الملفات ====================
let isAdminSession = false;
let isAdminDemoMode = false;
let adminCompaniesList = [];
let adminRbacMap = {}; // { [companyId]: { plan, features: { pdfReports, manualYAxis, reuploadExcel } } }
let dashboardProjectsList = [];
let projectStatusFallbackMap = {};
let companyStudyIndex = {};
let activeProjectFilter = 'working';
let currentCompany = null;
let currentCompanyRbac = getDefaultRbacForPlan('Basic');
let currentCompanyPdfTemplate = null;

let masterDevices = [];
let masterCustomMeta = { columns: [], values: {} };
let currentProject = null;
let isLocalArchiveMode = false;
let datasheetRows = [];

// متغيرات مشتركة مع app-analysis.js و app-pdf-studio.js
let rawUploadedWorkbooks = [];
let uploadedFilesMap = {};
let unmatchedFiles = [];
let companySavedLoggerProfiles = [];
let lastDetectedLoggerProfile = null;
let mergedData = null;
let originalMergedData = null;
let isModifiedSheetActive = false;
let modifiedSheetFileName = '';
let currentStats = null;

// ==================== صلاحيات الباقات الافتراضية (Basic افتراضياً) ====================
function getDefaultRbacForPlan(planName) {
  if (planName === 'Full Pro') {
    return {
      plan: 'Full Pro',
      features: { pdfReports: true, manualYAxis: true, reuploadExcel: true, prePostReport: true, editPrePostValues: true }
    };
  }
  if (planName === 'Standard') {
    return {
      plan: 'Standard',
      features: { pdfReports: true, manualYAxis: false, reuploadExcel: false, prePostReport: true, editPrePostValues: false }
    };
  }
  return {
    plan: 'Basic',
    features: { pdfReports: false, manualYAxis: false, reuploadExcel: false, prePostReport: false, editPrePostValues: false }
  };
}

function normalizeRbacObject(raw) {
  if (!raw || typeof raw !== 'object') return getDefaultRbacForPlan('Basic');
  const f = raw.features || {};
  const features = {
    pdfReports: Boolean(f.pdfReports),
    manualYAxis: Boolean(f.manualYAxis),
    reuploadExcel: Boolean(f.reuploadExcel),
    prePostReport: Boolean(f.prePostReport),
    editPrePostValues: Boolean(f.editPrePostValues)
  };
  let plan = raw.plan || 'Basic';
  if (!['Basic', 'Standard', 'Full Pro', 'Custom'].includes(plan)) plan = 'Basic';
  return { plan, features };
}

function getEffectivePermissions() {
  if (isAdminDemoMode) {
    return { pdfReports: true, manualYAxis: true, reuploadExcel: true, prePostReport: true, editPrePostValues: true };
  }
  return (currentCompanyRbac && currentCompanyRbac.features)
    ? currentCompanyRbac.features
    : { pdfReports: false, manualYAxis: false, reuploadExcel: false, prePostReport: false, editPrePostValues: false };
}

function applyCompanyPermissionsToProjectUI() {
  const perms = getEffectivePermissions();

  const pdfBtn = document.getElementById('openPdfStudioBtn');
  const pdfIcon = document.getElementById('pdfStudioBtnIcon');
  if (pdfBtn && pdfIcon) {
    if (perms.pdfReports) {
      pdfBtn.className = 'bg-sky-600 hover:bg-sky-700 text-white font-extrabold text-xs px-5 py-2.5 rounded-xl shadow-lg transition flex items-center gap-2';
      pdfIcon.textContent = '📑';
    } else {
      pdfBtn.className = 'bg-slate-200 hover:bg-slate-300 text-slate-600 font-extrabold text-xs px-5 py-2.5 rounded-xl border border-slate-300 transition flex items-center gap-2';
      pdfIcon.textContent = '🔒';
    }
  }

  const ppBtn = document.getElementById('openPrePostStudioBtn');
  const ppIcon = document.getElementById('prePostBtnIcon');
  if (ppBtn && ppIcon) {
    if (perms.prePostReport) {
      ppBtn.className = 'bg-indigo-600 hover:bg-indigo-700 text-white font-extrabold text-xs px-4 py-2.5 rounded-xl shadow-lg transition flex items-center gap-2';
      ppIcon.textContent = '📋';
    } else {
      ppBtn.className = 'bg-slate-200 hover:bg-slate-300 text-slate-600 font-extrabold text-xs px-4 py-2.5 rounded-xl border border-slate-300 transition flex items-center gap-2';
      ppIcon.textContent = '🔒';
    }
  }

  const reBtn = document.getElementById('reuploadExcelBtn');
  const reIcon = document.getElementById('reuploadExcelIcon');
  if (reBtn && reIcon) {
    if (perms.reuploadExcel) {
      reBtn.className = 'bg-white hover:bg-slate-50 text-slate-800 border-slate-300 font-bold text-xs px-3.5 py-2.5 rounded-xl shadow-sm transition flex items-center gap-1.5 border';
      reIcon.textContent = '📤';
    } else {
      reBtn.className = 'bg-slate-100 hover:bg-slate-200 text-slate-500 border-slate-300 font-bold text-xs px-3.5 py-2.5 rounded-xl transition flex items-center gap-1.5 border';
      reIcon.textContent = '🔒';
    }
  }
}

function openLockedModal(title, desc) {
  document.getElementById('lockedFeatureTitle').textContent = title || 'ميزة مقفولة في الباقة الحالية';
  document.getElementById('lockedFeatureDesc').textContent = desc || 'هذه الخاصية غير مفعّلة لحساب شركتك حالياً. برجاء التواصل مع الإدارة لترقية الباقة.';
  document.getElementById('lockedFeatureModal').classList.remove('hidden');
}

function closeLockedModal() {
  document.getElementById('lockedFeatureModal').classList.add('hidden');
}

// ==================== أدوات مساعدة عامة + الضغط Gzip ====================
function colToLetter(col) {
  let letter = '';
  while (col > 0) {
    const mod = (col - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    col = Math.floor((col - mod) / 26);
  }
  return letter;
}

async function compressJsonToBase64(obj) {
  const jsonStr = JSON.stringify(obj);
  if (typeof CompressionStream !== 'undefined') {
    const stream = new Blob([jsonStr]).stream().pipeThrough(new CompressionStream('gzip'));
    const buf = await new Response(stream).arrayBuffer();
    const bytes = new Uint8Array(buf);
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return 'GZ:' + btoa(bin);
  }
  return 'RAW:' + btoa(unescape(encodeURIComponent(jsonStr)));
}

async function decompressBase64ToJson(encodedStr) {
  if (!encodedStr) return null;
  if (encodedStr.startsWith('GZ:') && typeof DecompressionStream !== 'undefined') {
    const bin = atob(encodedStr.slice(3));
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'));
    const text = await new Response(stream).text();
    return JSON.parse(text);
  }
  if (encodedStr.startsWith('RAW:')) {
    return JSON.parse(decodeURIComponent(escape(atob(encodedStr.slice(4)))));
  }
  return JSON.parse(encodedStr);
}

function formatBytes(bytes) {
  if (!bytes) return '0 KB';
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

// ==================== 1. تسجيل الدخول ====================
document.getElementById('companyCodeInput').addEventListener('keydown', (e) => {
  if (e.key === 'Enter') handleLogin();
});

async function getActiveAdminCode() {
  try {
    const { data, error } = await sb.from('app_settings').select('value').eq('key', 'admin_code').maybeSingle();
    if (!error && data && data.value) return data.value;
  } catch (e) {}
  return DEFAULT_ADMIN_CODE;
}

async function handleLogin() {
  const rawCode = document.getElementById('companyCodeInput').value.trim();
  const errEl = document.getElementById('loginError');
  const btn = document.getElementById('loginBtn');
  errEl.classList.add('hidden');

  if (!rawCode) return showLoginError("من فضلك أدخل رمز الدخول.");

  btn.disabled = true;
  btn.textContent = "جاري التحقق...";

  try {
    const activeAdminCode = await getActiveAdminCode();
    if (rawCode === activeAdminCode) {
      isAdminSession = true;
      isAdminDemoMode = false;
      document.getElementById('companyCodeInput').value = '';
      document.getElementById('loginView').classList.add('hidden');
      document.getElementById('adminView').classList.remove('hidden');
      await loadAdminCompanies();
      return;
    }

    const codeUpper = rawCode.toUpperCase();
    const { data, error } = await sb.from('companies').select('*').eq('company_code', codeUpper).single();
    if (error || !data) return showLoginError("رمز الدخول غير صحيح.");
    if (!data.is_active) return showLoginError("تم إيقاف اشتراك هذه الشركة. تواصل مع الدعم الفني.");
    if (data.expires_at && new Date() > new Date(data.expires_at + "T23:59:59")) {
      return showLoginError(`انتهى اشتراك الشركة بتاريخ ${data.expires_at}.`);
    }

    isAdminSession = false;
    isAdminDemoMode = false;
    currentCompany = data;
    localStorage.setItem('tv_company_code', codeUpper);
    await enterCompanyDashboard();
  } catch (e) {
    showLoginError("تعذر الاتصال بالسحابة. تأكد من الإنترنت.");
  } finally {
    btn.disabled = false;
    btn.textContent = "دخول للنظام";
  }
}

async function enterCompanyDashboard() {
  isAdminDemoMode = false;
  document.getElementById('loginView').classList.add('hidden');
  document.getElementById('adminView').classList.add('hidden');
  document.getElementById('projectView').classList.add('hidden');
  document.getElementById('dashboardView').classList.remove('hidden');
  document.getElementById('backToAdminBtn').classList.toggle('hidden', !isAdminSession);
  document.getElementById('companyHeaderInfo').textContent = `${currentCompany.company_name} (${currentCompany.company_code})`;

  // تحميل صلاحيات الباقة من السحابة (الافتراضي Basic)
  currentCompanyRbac = getDefaultRbacForPlan('Basic');
  try {
    const { data: rbacRow } = await sb.from('app_settings').select('value').eq('key', `company_rbac_${currentCompany.id}`).maybeSingle();
    if (rbacRow && rbacRow.value) {
      currentCompanyRbac = normalizeRbacObject(JSON.parse(rbacRow.value));
    }
  } catch (e) {}

  updateDashboardPlanBadge();

  // تحميل قالب تقارير TQSoft PDF الخاص بالشركة من السحابة
  currentCompanyPdfTemplate = null;
  try {
    const { data: tplRow } = await sb.from('app_settings').select('value').eq('key', `pdf_template_${currentCompany.id}`).maybeSingle();
    if (tplRow && tplRow.value) {
      currentCompanyPdfTemplate = JSON.parse(tplRow.value);
    }
  } catch (e) {}

  // تحميل قوالب أعمدة ملفات الداتا لوجرز
  companySavedLoggerProfiles = [];
  try {
    const { data } = await sb.from('app_settings').select('value').eq('key', `logger_profiles_${currentCompany.id}`).maybeSingle();
    if (data && data.value) {
      const parsed = JSON.parse(data.value);
      companySavedLoggerProfiles = Array.isArray(parsed) ? parsed : [parsed];
    } else {
      const { data: oldData } = await sb.from('app_settings').select('value').eq('key', `logger_profile_${currentCompany.id}`).maybeSingle();
      if (oldData && oldData.value) companySavedLoggerProfiles = [JSON.parse(oldData.value)];
    }
  } catch (e) {}

  await loadDashboardData();
}

function updateDashboardPlanBadge() {
  const badge = document.getElementById('companyPlanBadge');
  if (!badge) return;
  const plan = currentCompanyRbac?.plan || 'Basic';
  badge.textContent = plan;
  if (plan === 'Full Pro') {
    badge.className = 'text-[11px] font-extrabold px-2.5 py-0.5 rounded-full bg-emerald-500/20 text-emerald-300 border border-emerald-500/30';
  } else if (plan === 'Standard') {
    badge.className = 'text-[11px] font-extrabold px-2.5 py-0.5 rounded-full bg-sky-500/20 text-sky-300 border border-sky-500/30';
  } else if (plan === 'Custom') {
    badge.className = 'text-[11px] font-extrabold px-2.5 py-0.5 rounded-full bg-amber-500/20 text-amber-300 border border-amber-500/30';
  } else {
    badge.className = 'text-[11px] font-extrabold px-2.5 py-0.5 rounded-full bg-slate-700 text-slate-200';
  }
}

function backToAdminPanel() {
  isAdminDemoMode = false;
  currentCompany = null;
  document.getElementById('dashboardView').classList.add('hidden');
  document.getElementById('projectView').classList.add('hidden');
  document.getElementById('adminView').classList.remove('hidden');
  loadAdminCompanies();
}

function showLoginError(msg) {
  const errEl = document.getElementById('loginError');
  errEl.textContent = msg;
  errEl.classList.remove('hidden');
}

function logout() {
  localStorage.removeItem('tv_company_code');
  isAdminSession = false;
  isAdminDemoMode = false;
  currentCompany = null;
  document.getElementById('adminView').classList.add('hidden');
  document.getElementById('dashboardView').classList.add('hidden');
  document.getElementById('projectView').classList.add('hidden');
  document.getElementById('loginView').classList.remove('hidden');
  document.getElementById('companyCodeInput').value = '';
}

// ==================== 1.5 لوحة تحكم الأدمن + الصلاحيات + التجربة ====================
async function saveCompanyRbacToCloud(compId, rbacObj) {
  adminRbacMap[compId] = rbacObj;
  const { error } = await sb.from('app_settings').upsert({
    key: `company_rbac_${compId}`,
    value: JSON.stringify(rbacObj),
    updated_at: new Date().toISOString()
  });
  if (error) alert("خطأ أثناء حفظ صلاحيات الشركة: " + error.message);
}

async function loadAdminCompanies() {
  const { data, error } = await sb.from('companies').select('*').order('created_at', { ascending: false });
  if (error) return alert("خطأ في تحميل الشركات: " + error.message);
  adminCompaniesList = data || [];

  const storageMap = {};
  adminRbacMap = {};
  try {
    const [{ data: idxRows }, { data: rbacRows }] = await Promise.all([
      sb.from('app_settings').select('key,value').like('key', 'study_index_%'),
      sb.from('app_settings').select('key,value').like('key', 'company_rbac_%')
    ]);

    (idxRows || []).forEach(r => {
      const compId = r.key.replace('study_index_', '');
      try {
        const idxObj = JSON.parse(r.value || '{}');
        let total = 0, cnt = 0;
        Object.values(idxObj).forEach(entry => {
          if (!entry.archived && entry.sizeBytes) { total += entry.sizeBytes; cnt++; }
        });
        storageMap[compId] = { total, cnt };
      } catch (e) {}
    });

    (rbacRows || []).forEach(r => {
      const compId = r.key.replace('company_rbac_', '');
      try {
        adminRbacMap[compId] = normalizeRbacObject(JSON.parse(r.value || '{}'));
      } catch (e) {}
    });
  } catch (e) {}

  const tbody = document.getElementById('adminCompaniesBody');
  tbody.innerHTML = '';

  if (!adminCompaniesList.length) {
    tbody.innerHTML = `<tr><td colspan="12" class="p-6 text-center text-slate-400">لا توجد شركات مسجلة حالياً.</td></tr>`;
    return;
  }

  adminCompaniesList.forEach((c, idx) => {
    const stInfo = storageMap[c.id] || { total: 0, cnt: 0 };
    const rbac = adminRbacMap[c.id] || getDefaultRbacForPlan('Basic');
    adminRbacMap[c.id] = rbac;

    const tr = document.createElement('tr');
    tr.className = "hover:bg-slate-50";
    tr.innerHTML = `
      <td class="p-3 font-bold text-slate-900">${c.company_name}</td>
      <td class="p-3 font-mono font-bold text-blue-700">${c.company_code}</td>
      <td class="p-3 text-slate-600">${c.expires_at || 'مفتوح'}</td>
      <td class="p-3 font-bold text-slate-700 whitespace-nowrap">${formatBytes(stInfo.total)} (${stInfo.cnt})</td>
      <td class="p-3">
        <select onchange="adminChangeCompanyPlan('${c.id}', this.value)" class="border border-slate-300 rounded-lg px-2 py-1 text-xs font-bold bg-white">
          <option value="Basic" ${rbac.plan === 'Basic' ? 'selected' : ''}>Basic</option>
          <option value="Standard" ${rbac.plan === 'Standard' ? 'selected' : ''}>Standard</option>
          <option value="Full Pro" ${rbac.plan === 'Full Pro' ? 'selected' : ''}>Full Pro</option>
          ${rbac.plan === 'Custom' ? '<option value="Custom" selected>Custom</option>' : ''}
        </select>
      </td>
      <td class="p-3 text-center">
        <input type="checkbox" ${rbac.features.pdfReports ? 'checked' : ''} onchange="adminToggleCompanyFeature('${c.id}', 'pdfReports', this.checked)" class="w-4 h-4 accent-sky-600 cursor-pointer" />
      </td>
      <td class="p-3 text-center">
        <input type="checkbox" ${rbac.features.manualYAxis ? 'checked' : ''} onchange="adminToggleCompanyFeature('${c.id}', 'manualYAxis', this.checked)" class="w-4 h-4 accent-sky-600 cursor-pointer" />
      </td>
      <td class="p-3 text-center">
        <input type="checkbox" ${rbac.features.reuploadExcel ? 'checked' : ''} onchange="adminToggleCompanyFeature('${c.id}', 'reuploadExcel', this.checked)" class="w-4 h-4 accent-sky-600 cursor-pointer" />
      </td>
      <td class="p-3 text-center">
        <input type="checkbox" ${rbac.features.prePostReport ? 'checked' : ''} onchange="adminToggleCompanyFeature('${c.id}', 'prePostReport', this.checked)" class="w-4 h-4 accent-indigo-600 cursor-pointer" />
      </td>
      <td class="p-3 text-center">
        <input type="checkbox" ${rbac.features.editPrePostValues ? 'checked' : ''} onchange="adminToggleCompanyFeature('${c.id}', 'editPrePostValues', this.checked)" class="w-4 h-4 accent-indigo-600 cursor-pointer" />
      </td>
      <td class="p-3">
        ${c.is_active
          ? '<span class="bg-emerald-100 text-emerald-800 text-[11px] font-bold px-2 py-0.5 rounded-full">نشطة</span>'
          : '<span class="bg-red-100 text-red-800 text-[11px] font-bold px-2 py-0.5 rounded-full">موقوفة</span>'}
      </td>
      <td class="p-3 flex items-center justify-center gap-1 flex-wrap">
        <button onclick="adminPreviewCompany(${idx})" class="bg-slate-800 hover:bg-slate-700 text-white text-[11px] font-bold px-2 py-1.5 rounded-lg">دخول</button>
        <button onclick="openEditCompanyModal(${idx})" class="bg-blue-600 hover:bg-blue-700 text-white text-[11px] font-bold px-2 py-1.5 rounded-lg">تعديل</button>
        <button onclick="adminPurgeCompletedCloud('${c.id}', '${String(c.company_name).replace(/'/g, "\\'")}')" class="bg-indigo-600 hover:bg-indigo-700 text-white text-[11px] font-bold px-2 py-1.5 rounded-lg">تنظيف</button>
        <button onclick="adminToggleCompany('${c.id}', ${c.is_active})" class="${c.is_active ? 'bg-amber-500 hover:bg-amber-600 text-slate-950' : 'bg-emerald-600 hover:bg-emerald-700 text-white'} text-[11px] font-bold px-2 py-1.5 rounded-lg">
          ${c.is_active ? 'إيقاف' : 'تفعيل'}
        </button>
        <button onclick="adminDeleteCompany('${c.id}', '${String(c.company_name).replace(/'/g, "\\'")}')" class="bg-red-600 hover:bg-red-700 text-white text-[11px] font-bold px-2 py-1.5 rounded-lg">حذف</button>
      </td>
    `;
    tbody.appendChild(tr);
  });
}

async function adminChangeCompanyPlan(compId, planName) {
  if (planName === 'Custom') return;
  const newRbac = getDefaultRbacForPlan(planName);
  await saveCompanyRbacToCloud(compId, newRbac);
  await loadAdminCompanies();
}

async function adminToggleCompanyFeature(compId, featKey, val) {
  const rbac = adminRbacMap[compId] ? JSON.parse(JSON.stringify(adminRbacMap[compId])) : getDefaultRbacForPlan('Basic');
  rbac.features[featKey] = val;
  const { pdfReports, manualYAxis, reuploadExcel, prePostReport, editPrePostValues } = rbac.features;
  if (pdfReports && manualYAxis && reuploadExcel && prePostReport && editPrePostValues) rbac.plan = 'Full Pro';
  else if (!pdfReports && !manualYAxis && !reuploadExcel && !prePostReport && !editPrePostValues) rbac.plan = 'Basic';
  else if (pdfReports && prePostReport && !manualYAxis && !reuploadExcel && !editPrePostValues) rbac.plan = 'Standard';
  else rbac.plan = 'Custom';

  await saveCompanyRbacToCloud(compId, rbac);
  await loadAdminCompanies();
}

async function adminOpenFalconDemo() {
  if (!isAdminSession) return;
  if (typeof loadFalconSampleStudyForAdmin !== 'function') {
    return alert("تأكد من تحميل ملف app-analysis.js في نفس المجلد.");
  }
  loadFalconSampleStudyForAdmin();
}

async function adminPurgeCompletedCloud(compId, compName) {
  if (!confirm(`هل تريد تفريغ البيانات السحابية الثقيلة للمشاريع المنتهية لشركة "${compName}"؟ (تظل كروت المشاريع محفوظة)`)) return;
  try {
    const { data: idxRow } = await sb.from('app_settings').select('value').eq('key', `study_index_${compId}`).maybeSingle();
    const idxObj = idxRow && idxRow.value ? JSON.parse(idxRow.value) : {};
    let count = 0;
    for (const [pid, meta] of Object.entries(idxObj)) {
      if (meta.completedAt && !meta.archived) {
        await sb.from('app_settings').delete().eq('key', `study_data_${pid}`);
        meta.archived = true;
        meta.sizeBytes = 0;
        count++;
      }
    }
    await sb.from('app_settings').upsert({
      key: `study_index_${compId}`,
      value: JSON.stringify(idxObj),
      updated_at: new Date().toISOString()
    });
    alert(`تم تنظيف بيانات ${count} دراسة منتهية بنجاح.`);
    loadAdminCompanies();
  } catch (e) {
    alert("خطأ أثناء التنظيف: " + e.message);
  }
}

async function adminAddCompany() {
  const name = document.getElementById('adminNewCompName').value.trim();
  const code = document.getElementById('adminNewCompCode').value.trim().toUpperCase();
  const plan = document.getElementById('adminNewCompPlan').value || 'Basic';
  const exp = document.getElementById('adminNewCompExp').value || null;
  if (!name || !code) return alert("أدخل اسم الشركة وكود الدخول.");

  const { data, error } = await sb.from('companies').insert({
    company_name: name, company_code: code, expires_at: exp, is_active: true
  }).select().single();
  if (error) return alert("فشل الإضافة (ربما الكود مستخدم من قبل): " + error.message);

  if (data && data.id) {
    await saveCompanyRbacToCloud(data.id, getDefaultRbacForPlan(plan));
  }

  document.getElementById('adminNewCompName').value = '';
  document.getElementById('adminNewCompCode').value = '';
  document.getElementById('adminNewCompPlan').value = 'Basic';
  document.getElementById('adminNewCompExp').value = '';
  alert(`تمت إضافة "${name}" بكود (${code}) وباقة (${plan}) بنجاح!`);
  await loadAdminCompanies();
}

function openEditCompanyModal(idx) {
  const c = adminCompaniesList[idx];
  const rbac = adminRbacMap[c.id] || getDefaultRbacForPlan('Basic');
  document.getElementById('editCompId').value = c.id;
  document.getElementById('editCompName').value = c.company_name;
  document.getElementById('editCompCode').value = c.company_code;
  document.getElementById('editCompPlan').value = ['Basic', 'Standard', 'Full Pro'].includes(rbac.plan) ? rbac.plan : 'Basic';
  document.getElementById('editCompExp').value = c.expires_at || '';
  document.getElementById('editCompanyModal').classList.remove('hidden');
}

async function saveEditedCompany() {
  const id = document.getElementById('editCompId').value;
  const name = document.getElementById('editCompName').value.trim();
  const code = document.getElementById('editCompCode').value.trim().toUpperCase();
  const plan = document.getElementById('editCompPlan').value || 'Basic';
  const exp = document.getElementById('editCompExp').value || null;
  if (!name || !code) return alert("الاسم والكود مطلوبان.");

  const { error } = await sb.from('companies').update({ company_name: name, company_code: code, expires_at: exp }).eq('id', id);
  if (error) return alert("خطأ أثناء التعديل: " + error.message);

  const curPlan = adminRbacMap[id]?.plan;
  if (curPlan !== plan) {
    await saveCompanyRbacToCloud(id, getDefaultRbacForPlan(plan));
  }
  document.getElementById('editCompanyModal').classList.add('hidden');
  await loadAdminCompanies();
}

async function adminToggleCompany(id, currentState) {
  const { error } = await sb.from('companies').update({ is_active: !currentState }).eq('id', id);
  if (error) return alert("خطأ: " + error.message);
  await loadAdminCompanies();
}

async function adminDeleteCompany(id, name) {
  if (!confirm(`هل أنت متأكد من حذف شركة "${name}" وكل مشاريعها نهائياً؟`)) return;
  const { error } = await sb.from('companies').delete().eq('id', id);
  if (error) return alert("خطأ: " + error.message);
  try {
    await sb.from('app_settings').delete().eq('key', `company_rbac_${id}`);
    await sb.from('app_settings').delete().eq('key', `pdf_template_${id}`);
    await sb.from('app_settings').delete().eq('key', `prepost_template_${id}`);
  } catch (e) {}
  await loadAdminCompanies();
}

function adminPreviewCompany(idx) {
  currentCompany = adminCompaniesList[idx];
  enterCompanyDashboard();
}

function openChangeAdminPassModal() {
  document.getElementById('newAdminPass1').value = '';
  document.getElementById('newAdminPass2').value = '';
  document.getElementById('changeAdminPassModal').classList.remove('hidden');
}

async function saveNewAdminPassword() {
  const p1 = document.getElementById('newAdminPass1').value.trim();
  const p2 = document.getElementById('newAdminPass2').value.trim();
  if (!p1 || p1.length < 4) return alert("أدخل باسورد جديد لا يقل عن 4 أحرف/أرقام.");
  if (p1 !== p2) return alert("الباسورد وتأكيده غير متطابقين.");

  const { error } = await sb.from('app_settings').upsert({
    key: 'admin_code', value: p1, updated_at: new Date().toISOString()
  });
  if (error) return alert("تأكد أولاً من وجود جدول app_settings.\n" + error.message);

  document.getElementById('changeAdminPassModal').classList.add('hidden');
  alert("تم تغيير باسورد الأدمن بنجاح وحفظه على السحابة!");
}

// ==================== 2. لوحة التحكم + التنظيف التلقائي 30 يوم ====================
function normalizeProjectStatus(proj) {
  const raw = (proj.status || projectStatusFallbackMap[proj.id] || 'working').toLowerCase();
  if (raw === 'closed' || raw === 'completed' || raw === 'finished') return 'completed';
  if (raw === 'deleted' || raw === 'trash') return 'deleted';
  return 'working';
}

function setProjectFilter(filterKey) {
  activeProjectFilter = filterKey;
  ['working', 'completed', 'deleted'].forEach(k => {
    const btn = document.getElementById(`filterBtn-${k}`);
    if (k === filterKey) {
      const bg = k === 'working' ? 'bg-blue-600' : k === 'completed' ? 'bg-emerald-600' : 'bg-red-600';
      btn.className = `w-full flex items-center justify-between px-3.5 py-2.5 rounded-xl text-sm font-bold ${bg} text-white transition`;
    } else {
      btn.className = "w-full flex items-center justify-between px-3.5 py-2.5 rounded-xl text-sm font-bold text-slate-700 hover:bg-slate-100 transition";
    }
  });
  renderProjectsList();
}

async function loadDashboardData() {
  if (!currentCompany) return;
  const { data: devs } = await sb.from('master_devices').select('*').eq('company_id', currentCompany.id).order('serial_number', { ascending: true });
  masterDevices = devs || [];
  document.getElementById('masterCountBadge').textContent = `الأجهزة بالـ Master: ${masterDevices.length}`;

  try {
    const { data: cmRow } = await sb.from('app_settings').select('value').eq('key', `master_custom_cols_${currentCompany.id}`).maybeSingle();
    masterCustomMeta = (cmRow && cmRow.value) ? JSON.parse(cmRow.value) : { columns: [], values: {} };
    if (!Array.isArray(masterCustomMeta.columns)) masterCustomMeta.columns = [];
    if (!masterCustomMeta.values || typeof masterCustomMeta.values !== 'object') masterCustomMeta.values = {};
  } catch (e) {
    masterCustomMeta = { columns: [], values: {} };
  }

  try {
    const { data: stRow } = await sb.from('app_settings').select('value').eq('key', `project_statuses_${currentCompany.id}`).maybeSingle();
    projectStatusFallbackMap = stRow && stRow.value ? JSON.parse(stRow.value) : {};
  } catch (e) {}

  try {
    const { data: idxRow } = await sb.from('app_settings').select('value').eq('key', `study_index_${currentCompany.id}`).maybeSingle();
    companyStudyIndex = idxRow && idxRow.value ? JSON.parse(idxRow.value) : {};
  } catch (e) {
    companyStudyIndex = {};
  }

  const { data: projs } = await sb.from('projects').select('*').eq('company_id', currentCompany.id).order('created_at', { ascending: false });
  dashboardProjectsList = projs || [];

  await runAutoRetentionCleanup();
  renderRetentionNotifications();
  renderProjectsList();
}

async function saveStudyIndexToCloud() {
  if (!currentCompany) return;
  try {
    await sb.from('app_settings').upsert({
      key: `study_index_${currentCompany.id}`,
      value: JSON.stringify(companyStudyIndex),
      updated_at: new Date().toISOString()
    });
  } catch (e) {}
}

async function runAutoRetentionCleanup() {
  const now = Date.now();
  let changed = false;
  for (const p of dashboardProjectsList) {
    const meta = companyStudyIndex[p.id];
    if (!meta || meta.archived) continue;
    const st = normalizeProjectStatus(p);
    if (st === 'completed' && meta.expiresAt && now > new Date(meta.expiresAt).getTime()) {
      try {
        await sb.from('app_settings').delete().eq('key', `study_data_${p.id}`);
        meta.archived = true;
        meta.sizeBytes = 0;
        changed = true;
      } catch (e) {}
    }
  }
  if (changed) await saveStudyIndexToCloud();
}

function getDaysRemaining(expiresAtIso) {
  if (!expiresAtIso) return null;
  const diffMs = new Date(expiresAtIso).getTime() - Date.now();
  return Math.max(0, Math.ceil(diffMs / (24 * 3600 * 1000)));
}

function renderRetentionNotifications() {
  const banner = document.getElementById('cloudRetentionBanner');
  const listEl = document.getElementById('cloudRetentionList');
  const alerts = [];

  dashboardProjectsList.forEach(p => {
    if (normalizeProjectStatus(p) !== 'completed') return;
    const meta = companyStudyIndex[p.id];
    if (!meta || meta.archived || !meta.expiresAt) return;
    const daysLeft = getDaysRemaining(meta.expiresAt);
    const expDateStr = new Date(meta.expiresAt).toLocaleDateString('ar-EG');
    alerts.push({ id: p.id, name: p.project_name, daysLeft, expDateStr, isUrgent: daysLeft <= 7 });
  });

  if (!alerts.length) {
    banner.classList.add('hidden');
    return;
  }

  alerts.sort((a, b) => a.daysLeft - b.daysLeft);
  listEl.innerHTML = alerts.map(a => `
    <div class="flex flex-wrap items-center justify-between gap-2 ${a.isUrgent ? 'bg-red-100/80 text-red-900 border-red-200' : 'bg-white/70 text-amber-950 border-amber-200'} border rounded-lg px-3 py-1.5">
      <span>
        ${a.isUrgent ? '⚠️' : '⏳'} مشروع <strong>${a.name}</strong>: سيتم حذف بيانات القراءات من السحابة تلقائياً بتاريخ <strong>${a.expDateStr}</strong> (متبقي <strong>${a.daysLeft} يوم</strong>).
      </span>
      <button onclick="downloadProjectArchiveFromCard('${a.id}')" class="bg-amber-500 hover:bg-amber-600 text-slate-950 font-extrabold px-2.5 py-1 rounded text-[11px]">
        حفظ أرشيف (.tvpro) الآن 💾
      </button>
    </div>
  `).join('');
  banner.classList.remove('hidden');
}

function renderProjectsList() {
  const workingList = dashboardProjectsList.filter(p => normalizeProjectStatus(p) === 'working');
  const completedList = dashboardProjectsList.filter(p => normalizeProjectStatus(p) === 'completed');
  const deletedList = dashboardProjectsList.filter(p => normalizeProjectStatus(p) === 'deleted');

  document.getElementById('countWorkingBadge').textContent = workingList.length;
  document.getElementById('countCompletedBadge').textContent = completedList.length;
  document.getElementById('countDeletedBadge').textContent = deletedList.length;

  const emptyTrashBtn = document.getElementById('emptyTrashBtn');
  emptyTrashBtn.classList.toggle('hidden', !(activeProjectFilter === 'deleted' && deletedList.length > 0));

  let visible = workingList;
  let titleText = "1. مشاريع العمل الجارية";
  if (activeProjectFilter === 'completed') {
    visible = completedList;
    titleText = "2. المشاريع المنتهية (تُحفظ 30 يوم احتياطي على السحابة)";
  } else if (activeProjectFilter === 'deleted') {
    visible = deletedList;
    titleText = "3. المحذوفات";
  }
  document.getElementById('projectsSectionTitle').textContent = titleText;

  const listEl = document.getElementById('projectsList');
  listEl.innerHTML = '';

  if (!visible.length) {
    const emptyMsg = activeProjectFilter === 'working'
      ? "لا توجد مشاريع قيد العمل حالياً. اضغط (+ مشروع جديد) للبدء."
      : activeProjectFilter === 'completed'
      ? "لا توجد مشاريع منتهية بعد."
      : "سلة المحذوفات فارغة.";
    listEl.innerHTML = `<div class="col-span-full bg-white rounded-xl border border-slate-200 text-center py-16 text-slate-400 font-bold">${emptyMsg}</div>`;
    return;
  }

  visible.forEach((p) => {
    const realIdx = dashboardProjectsList.findIndex(item => item.id === p.id);
    const st = normalizeProjectStatus(p);
    const meta = companyStudyIndex[p.id];
    const hasCloudStudy = meta && !meta.archived && meta.sizeBytes > 0;
    const daysLeft = (st === 'completed' && hasCloudStudy && meta.expiresAt) ? getDaysRemaining(meta.expiresAt) : null;

    let cloudBadgeHtml = '';
    if (hasCloudStudy) {
      if (st === 'completed' && daysLeft !== null) {
        const expDateStr = new Date(meta.expiresAt).toLocaleDateString('ar-EG');
        cloudBadgeHtml = `<p class="text-[11px] font-bold mt-1.5 ${daysLeft <= 7 ? 'text-red-600' : 'text-amber-700'}">⏳ متبقي ${daysLeft} يوم على السحابة (يحذف في ${expDateStr})</p>`;
      } else {
        cloudBadgeHtml = `<p class="text-[11px] font-bold text-emerald-700 mt-1.5">☁ النتائج محفوظة على السحابة (${formatBytes(meta.sizeBytes)})</p>`;
      }
    } else if (meta && meta.archived) {
      cloudBadgeHtml = `<p class="text-[11px] font-bold text-slate-500 mt-1.5">📦 مؤرشف (تم تفريغ السحابة — افتح ملف .tvpro للمراجعة)</p>`;
    }

    let actionButtonsHtml = '';
    if (st === 'working') {
      actionButtonsHtml = `
        <div class="flex items-center gap-1.5 flex-wrap">
          <button onclick="openProjectByIndex(${realIdx})"
            class="flex-1 bg-slate-900 hover:bg-slate-800 text-white text-xs font-bold py-2 px-3 rounded-lg transition">
            فتح واستكمال ←
          </button>
          ${hasCloudStudy ? `<button onclick="downloadProjectArchiveFromCard('${p.id}')" title="حفظ أرشيف .tvpro"
            class="bg-amber-100 hover:bg-amber-500 text-amber-900 hover:text-slate-950 font-extrabold px-2.5 py-2 rounded-lg text-xs transition">💾</button>` : ''}
          <button onclick="changeProjectStatus('${p.id}', 'completed')" title="إنهاء المشروع"
            class="bg-emerald-100 hover:bg-emerald-600 text-emerald-800 hover:text-white font-extrabold px-3 py-2 rounded-lg text-sm transition">✓</button>
          <button onclick="changeProjectStatus('${p.id}', 'deleted')" title="نقل للمحذوفات"
            class="bg-red-100 hover:bg-red-600 text-red-700 hover:text-white font-extrabold px-3 py-2 rounded-lg text-sm transition">🗑</button>
        </div>
      `;
    } else if (st === 'completed') {
      actionButtonsHtml = `
        <div class="flex items-center gap-1.5 flex-wrap">
          <button onclick="openProjectByIndex(${realIdx})"
            class="flex-1 bg-slate-800 hover:bg-slate-700 text-white text-xs font-bold py-2 px-3 rounded-lg transition">
            مراجعة / تعديل ←
          </button>
          ${hasCloudStudy ? `<button onclick="downloadProjectArchiveFromCard('${p.id}')" title="حفظ أرشيف .tvpro"
            class="bg-amber-400 hover:bg-amber-500 text-slate-950 font-extrabold px-3 py-2 rounded-lg text-xs transition">💾 أرشيف</button>` : ''}
          <button onclick="changeProjectStatus('${p.id}', 'working')"
            class="bg-blue-100 hover:bg-blue-600 text-blue-800 hover:text-white font-bold px-2.5 py-2 rounded-lg text-xs transition">للعمل</button>
          <button onclick="changeProjectStatus('${p.id}', 'deleted')"
            class="bg-red-100 hover:bg-red-600 text-red-700 hover:text-white font-extrabold px-2.5 py-2 rounded-lg text-sm transition">🗑</button>
        </div>
      `;
    } else {
      actionButtonsHtml = `
        <div class="flex items-center gap-2">
          <button onclick="changeProjectStatus('${p.id}', 'working')"
            class="flex-1 bg-blue-600 hover:bg-blue-700 text-white text-xs font-bold py-2 rounded-lg transition">استعادة للعمل ↩</button>
          <button onclick="permanentlyDeleteProject('${p.id}', '${String(p.project_name).replace(/'/g, "\\'")}')"
            class="bg-red-600 hover:bg-red-700 text-white text-xs font-extrabold px-3.5 py-2 rounded-lg transition">حذف نهائي ✕</button>
        </div>
      `;
    }

    const card = document.createElement('div');
    card.className = "bg-white p-5 rounded-xl shadow-sm border border-slate-200 flex flex-col justify-between gap-4 hover:shadow-md transition";
    card.innerHTML = `
      <div>
        <div class="flex justify-between items-start gap-2">
          <h3 class="font-extrabold text-slate-900 text-base">${p.project_name}</h3>
          <span class="text-[11px] font-bold px-2 py-0.5 rounded bg-blue-100 text-blue-800 shrink-0">${p.study_type}</span>
        </div>
        <p class="text-xs text-slate-500 mt-1">العميل: ${p.client_name || '-'}</p>
        <p class="text-[11px] text-slate-400 mt-1">تاريخ الإنشاء: ${new Date(p.created_at).toLocaleDateString('ar-EG')}</p>
        ${cloudBadgeHtml}
      </div>
      ${actionButtonsHtml}
    `;
    listEl.appendChild(card);
  });
}

async function changeProjectStatus(projectId, newStatus) {
  projectStatusFallbackMap[projectId] = newStatus;
  const target = dashboardProjectsList.find(p => p.id === projectId);
  if (target) target.status = newStatus;
  if (currentProject && currentProject.id === projectId) {
    currentProject.status = newStatus;
    updateProjectHeaderStatusUI();
  }

  if (newStatus === 'completed' && companyStudyIndex[projectId] && !companyStudyIndex[projectId].archived) {
    const now = new Date();
    const exp = new Date(now.getTime() + RETENTION_DAYS * 24 * 3600 * 1000);
    companyStudyIndex[projectId].completedAt = now.toISOString();
    companyStudyIndex[projectId].expiresAt = exp.toISOString();
    await saveStudyIndexToCloud();
  } else if (newStatus === 'working' && companyStudyIndex[projectId]) {
    companyStudyIndex[projectId].completedAt = null;
    companyStudyIndex[projectId].expiresAt = null;
    await saveStudyIndexToCloud();
  }

  renderRetentionNotifications();
  renderProjectsList();

  try { await sb.from('projects').update({ status: newStatus }).eq('id', projectId); } catch (e) {}
  try {
    await sb.from('app_settings').upsert({
      key: `project_statuses_${currentCompany.id}`,
      value: JSON.stringify(projectStatusFallbackMap),
      updated_at: new Date().toISOString()
    });
  } catch (e) {}
}

async function permanentlyDeleteProject(projectId, projectName) {
  if (!confirm(`تحذير: سيتم حذف مشروع "${projectName}" وبياناته نهائياً ولن يمكن استرجاعه. هل أنت متأكد؟`)) return;
  try {
    await sb.from('project_datasheet').delete().eq('project_id', projectId);
    await sb.from('app_settings').delete().eq('key', `study_data_${projectId}`);
    const { error } = await sb.from('projects').delete().eq('id', projectId);
    if (error) throw error;
    delete projectStatusFallbackMap[projectId];
    delete companyStudyIndex[projectId];
    await saveStudyIndexToCloud();
    await sb.from('app_settings').upsert({
      key: `project_statuses_${currentCompany.id}`,
      value: JSON.stringify(projectStatusFallbackMap),
      updated_at: new Date().toISOString()
    });
    await loadDashboardData();
  } catch (err) {
    alert("حدث خطأ أثناء الحذف النهائي: " + err.message);
  }
}

async function permanentlyDeleteAllTrash() {
  const deletedList = dashboardProjectsList.filter(p => normalizeProjectStatus(p) === 'deleted');
  if (!deletedList.length) return;
  if (!confirm(`تحذير: سيتم حذف جميع المشاريع في المحذوفات (${deletedList.length} مشروع) نهائياً. هل أنت متأكد؟`)) return;

  try {
    for (const p of deletedList) {
      await sb.from('project_datasheet').delete().eq('project_id', p.id);
      await sb.from('app_settings').delete().eq('key', `study_data_${p.id}`);
      await sb.from('projects').delete().eq('id', p.id);
      delete projectStatusFallbackMap[p.id];
      delete companyStudyIndex[p.id];
    }
    await saveStudyIndexToCloud();
    await sb.from('app_settings').upsert({
      key: `project_statuses_${currentCompany.id}`,
      value: JSON.stringify(projectStatusFallbackMap),
      updated_at: new Date().toISOString()
    });
    await loadDashboardData();
    alert("تم تفريغ المحذوفات نهائياً.");
  } catch (err) {
    alert("حدث خطأ أثناء تفريغ المحذوفات: " + err.message);
  }
}

function updateProjectHeaderStatusUI() {
  if (!currentProject) return;
  document.getElementById('projArchiveModeBadge').classList.toggle('hidden', !isLocalArchiveMode);
  document.getElementById('projDemoModeBadge').classList.toggle('hidden', !isAdminDemoMode);
  document.getElementById('projBackBtn').textContent = isAdminDemoMode ? '→ لوحة الأدمن' : '→ المشاريع';

  const st = normalizeProjectStatus(currentProject);
  const badge = document.getElementById('projStatusBadge');
  const btn = document.getElementById('headerCompleteBtn');
  btn.classList.toggle('hidden', isLocalArchiveMode || isAdminDemoMode);
  if (st === 'completed') {
    badge.textContent = 'منتهي';
    badge.className = "text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-emerald-500/20 text-emerald-300";
    btn.textContent = '↩ إعادة للعمل';
    btn.className = "px-3.5 py-2 rounded-lg text-xs font-extrabold bg-blue-600 hover:bg-blue-500 text-white transition";
  } else {
    badge.textContent = 'العمل';
    badge.className = "text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-blue-500/20 text-blue-300";
    btn.textContent = '✓ إنهاء الدراسة';
    btn.className = "px-3.5 py-2 rounded-lg text-xs font-extrabold bg-emerald-600 hover:bg-emerald-500 text-white transition";
  }
}

async function toggleCurrentProjectComplete() {
  if (!currentProject || isLocalArchiveMode || isAdminDemoMode) return;
  const st = normalizeProjectStatus(currentProject);
  if (st !== 'completed' && mergedData && typeof saveStudyAnalysisToCloud === 'function') {
    await saveStudyAnalysisToCloud(false);
  }
  await changeProjectStatus(currentProject.id, st === 'completed' ? 'working' : 'completed');
  if (normalizeProjectStatus(currentProject) === 'completed') {
    alert(`تم نقل المشروع إلى "منتهي". ستبقى بيانات الدراسة محفوظة على السحابة لمدة ${RETENTION_DAYS} يوماً احتياطياً، ويمكنك الآن حفظ نسخة أرشيف (.tvpro) على جهازك.`);
  }
}

// ==================== 2.5 إدارة واستيراد الـ Master Sheet والأعمدة المرنة ====================
let pendingMasterWorkbook = null;
let pendingMasterAoa = [];
let pendingMasterColOptions = [];

async function saveMasterCustomMetaToCloud() {
  if (!currentCompany) return;
  await sb.from('app_settings').upsert({
    key: `master_custom_cols_${currentCompany.id}`,
    value: JSON.stringify(masterCustomMeta),
    updated_at: new Date().toISOString()
  });
}

async function handleUploadMasterSheet(e) {
  const file = e.target.files[0];
  if (!file) return;
  try {
    const buf = await file.arrayBuffer();
    pendingMasterWorkbook = XLSX.read(buf, { type: 'array' });

    const sheetSel = document.getElementById('impMasterSheetSel');
    sheetSel.innerHTML = '';
    pendingMasterWorkbook.SheetNames.forEach(s => sheetSel.add(new Option(s, s)));

    document.getElementById('impMasterReplaceCheck').checked = false;
    document.getElementById('masterImportMapperModal').classList.remove('hidden');
    onMasterImportSheetChange();
  } catch (err) {
    alert("حدث خطأ أثناء قراءة الملف: " + err.message);
  } finally {
    e.target.value = '';
  }
}

function closeMasterImportMapper() {
  document.getElementById('masterImportMapperModal').classList.add('hidden');
  pendingMasterWorkbook = null;
  pendingMasterAoa = [];
  pendingMasterColOptions = [];
}

function onMasterImportSheetChange() {
  const sheetName = document.getElementById('impMasterSheetSel').value;
  const sheet = pendingMasterWorkbook.Sheets[sheetName];
  pendingMasterAoa = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, defval: '' });

  let bestHeaderIdx = 0;
  for (let r = 0; r < Math.min(15, pendingMasterAoa.length); r++) {
    const rowStr = pendingMasterAoa[r].join(' ').toLowerCase();
    if (/serial|s\.?n\.?|\bsn\b|سيريال|device|code|كود|رقم/.test(rowStr)) {
      bestHeaderIdx = r;
      break;
    }
  }

  const headerRowSel = document.getElementById('impMasterHeaderRowSel');
  headerRowSel.innerHTML = '';
  headerRowSel.add(new Option("بدون صف عناوين (البيانات من أول صف)", "-1"));
  for (let r = 0; r < Math.min(15, pendingMasterAoa.length); r++) {
    const preview = pendingMasterAoa[r].filter(Boolean).slice(0, 4).join(' | ') || '(صف فارغ)';
    headerRowSel.add(new Option(`صف ${r + 1}: ${preview.slice(0, 45)}`, String(r)));
  }
  headerRowSel.value = String(bestHeaderIdx);
  refreshMasterImportColumns();
}

function refreshMasterImportColumns() {
  const headerIdx = parseInt(document.getElementById('impMasterHeaderRowSel').value);
  const dataStartIdx = headerIdx >= 0 ? headerIdx + 1 : 0;
  const maxCols = Math.max(...pendingMasterAoa.slice(0, 20).map(r => r.length), 1);

  pendingMasterColOptions = [];
  for (let c = 0; c < maxCols; c++) {
    const letter = colToLetter(c + 1);
    const headerLabel = headerIdx >= 0 && pendingMasterAoa[headerIdx]?.[c] ? String(pendingMasterAoa[headerIdx][c]).trim() : `عمود ${letter}`;
    const sampleVal = pendingMasterAoa[dataStartIdx]?.[c] ? String(pendingMasterAoa[dataStartIdx][c]).trim() : '';
    const title = `عمود ${letter} (${headerLabel})${sampleVal ? ` — مثال: ${sampleVal}` : ''}`;
    pendingMasterColOptions.push({ idx: c, letter, headerLabel, sampleVal, title });
  }

  const serialSel = document.getElementById('impMasterSerialColSel');
  const nameSel = document.getElementById('impMasterNameColSel');
  const descSel = document.getElementById('impMasterDescColSel');
  const idSel = document.getElementById('impMasterIdColSel');

  serialSel.innerHTML = '';
  nameSel.innerHTML = '<option value="-1">افتراضي (TempRetrieverRH)</option>';
  descSel.innerHTML = '<option value="-1">افتراضي (Temperature and Humidity Recorder)</option>';
  idSel.innerHTML = '<option value="-1">افتراضي (RHTemp)</option>';

  pendingMasterColOptions.forEach(o => {
    serialSel.add(new Option(o.title, String(o.idx)));
    nameSel.add(new Option(o.title, String(o.idx)));
    descSel.add(new Option(o.title, String(o.idx)));
    idSel.add(new Option(o.title, String(o.idx)));
  });

  let guessedSerial = pendingMasterColOptions.find(o => /serial|s\/n|s\.n\.?|\bsn\b|سيريال|logger/i.test(o.headerLabel));
  if (!guessedSerial) {
    guessedSerial = pendingMasterColOptions.find(o => {
      const vals = pendingMasterAoa.slice(dataStartIdx, dataStartIdx + 10).map(r => String(r[o.idx] || '').trim()).filter(Boolean);
      if (!vals.length) return false;
      const isSeqNumbers = vals.every((v, i) => v === String(i + 1));
      return !isSeqNumbers && vals.some(v => v.length >= 4);
    }) || pendingMasterColOptions[0];
  }
  if (guessedSerial) serialSel.value = String(guessedSerial.idx);

  const guessedName = pendingMasterColOptions.find(o => /^device$|device\s*name|\bname\b|اسم/i.test(o.headerLabel) && o.idx !== Number(serialSel.value));
  if (guessedName) nameSel.value = String(guessedName.idx);

  const guessedDesc = pendingMasterColOptions.find(o => /desc|وصف/i.test(o.headerLabel));
  if (guessedDesc) descSel.value = String(guessedDesc.idx);

  const guessedId = pendingMasterColOptions.find(o => /device\s*id|\bid\b/i.test(o.headerLabel) && o.idx !== Number(serialSel.value));
  if (guessedId) idSel.value = String(guessedId.idx);

  renderMasterImportExtraCheckboxes();
  renderMasterImportPreview();
}

function renderMasterImportExtraCheckboxes() {
  const used = new Set([
    parseInt(document.getElementById('impMasterSerialColSel').value),
    parseInt(document.getElementById('impMasterNameColSel').value),
    parseInt(document.getElementById('impMasterDescColSel').value),
    parseInt(document.getElementById('impMasterIdColSel').value)
  ]);

  const box = document.getElementById('impMasterExtraColsBox');
  const extras = pendingMasterColOptions.filter(o => !used.has(o.idx));
  if (!extras.length) {
    box.innerHTML = `<span class="text-xs text-slate-500">لا توجد أعمدة إضافية غير مختارة.</span>`;
    return;
  }

  box.innerHTML = extras.map(o => {
    const isSeqCol = /^(#|no\.?|م|رقم|تسلسل)$/i.test(o.headerLabel.trim());
    return `
      <label class="inline-flex items-center gap-1.5 bg-white border border-indigo-200 px-2.5 py-1.5 rounded-lg text-xs font-bold cursor-pointer hover:bg-indigo-50">
        <input type="checkbox" class="imp-extra-col-chk" data-col-idx="${o.idx}" data-col-name="${o.headerLabel.replace(/"/g, '&quot;')}" ${isSeqCol ? '' : 'checked'} onchange="renderMasterImportPreview()" />
        <span>${o.headerLabel}</span>
      </label>
    `;
  }).join('');
}

function toggleAllMasterExtraCols() {
  const chks = Array.from(document.querySelectorAll('.imp-extra-col-chk'));
  const allChecked = chks.every(c => c.checked);
  chks.forEach(c => c.checked = !allChecked);
  renderMasterImportPreview();
}

function getSelectedExtraImportCols() {
  return Array.from(document.querySelectorAll('.imp-extra-col-chk:checked')).map(el => ({
    idx: parseInt(el.dataset.colIdx),
    name: el.dataset.colName
  }));
}

function extractMasterRecordsFromMapper() {
  const headerIdx = parseInt(document.getElementById('impMasterHeaderRowSel').value);
  const dataStartIdx = headerIdx >= 0 ? headerIdx + 1 : 0;
  const serialCol = parseInt(document.getElementById('impMasterSerialColSel').value);
  const nameCol = parseInt(document.getElementById('impMasterNameColSel').value);
  const descCol = parseInt(document.getElementById('impMasterDescColSel').value);
  const idCol = parseInt(document.getElementById('impMasterIdColSel').value);
  const extraCols = getSelectedExtraImportCols();

  const map = new Map();
  const extraValuesBySerial = {};

  for (let r = dataStartIdx; r < pendingMasterAoa.length; r++) {
    const row = pendingMasterAoa[r] || [];
    const s = String(row[serialCol] || '').trim();
    if (!s || map.has(s)) continue;
    map.set(s, {
      company_id: currentCompany.id,
      serial_number: s,
      short_code: s.length >= 4 ? s.slice(-4) : s,
      device_name: nameCol >= 0 && row[nameCol] ? String(row[nameCol]).trim() : 'TempRetrieverRH',
      device_description: descCol >= 0 && row[descCol] ? String(row[descCol]).trim() : 'Temperature and Humidity Recorder',
      device_id_label: idCol >= 0 && row[idCol] ? String(row[idCol]).trim() : 'RHTemp'
    });
    if (extraCols.length) {
      extraValuesBySerial[s] = {};
      extraCols.forEach(ec => {
        extraValuesBySerial[s][ec.name] = row[ec.idx] !== undefined ? String(row[ec.idx]).trim() : '';
      });
    }
  }
  return { records: Array.from(map.values()), extraCols, extraValuesBySerial };
}

function renderMasterImportPreview() {
  const { records, extraCols, extraValuesBySerial } = extractMasterRecordsFromMapper();
  document.getElementById('impMasterPreviewSummary').textContent = `تم اكتشاف ${records.length} سيريال فريد + ${extraCols.length} عمود إضافي جاهز للحفظ`;

  document.getElementById('impMasterPreviewHead').innerHTML = `
    <tr>
      <th class="p-2">#</th>
      <th class="p-2 text-blue-800">السيريال الكامل</th>
      <th class="p-2 text-emerald-700">آخر 4 أرقام</th>
      <th class="p-2">Device Name</th>
      ${extraCols.map(ec => `<th class="p-2 text-indigo-800 bg-indigo-50">${ec.name}</th>`).join('')}
    </tr>
  `;

  const tbody = document.getElementById('impMasterPreviewBody');
  tbody.innerHTML = records.slice(0, 8).map((r, i) => `
    <tr>
      <td class="p-2 text-slate-400 font-bold">${i + 1}</td>
      <td class="p-2 font-mono font-extrabold text-blue-900">${r.serial_number}</td>
      <td class="p-2 font-mono font-bold text-emerald-700">${r.short_code}</td>
      <td class="p-2">${r.device_name}</td>
      ${extraCols.map(ec => `<td class="p-2 bg-indigo-50/40">${(extraValuesBySerial[r.serial_number]?.[ec.name]) || '-'}</td>`).join('')}
    </tr>
  `).join('') || `<tr><td colspan="${4 + extraCols.length}" class="p-4 text-center text-red-600 font-bold">لم يتم العثور على سيريالات في العمود المختار</td></tr>`;
}

async function confirmSaveMasterImport() {
  const { records, extraCols, extraValuesBySerial } = extractMasterRecordsFromMapper();
  if (!records.length) return alert("لا توجد سيريالات صالحة للحفظ.");

  const btn = document.getElementById('confirmMasterImportBtn');
  btn.disabled = true;
  btn.textContent = "جاري الحفظ...";

  try {
    const replaceAll = document.getElementById('impMasterReplaceCheck').checked;
    if (replaceAll) {
      await sb.from('master_devices').delete().eq('company_id', currentCompany.id);
      masterCustomMeta = { columns: [], values: {} };
    }
    const { error } = await sb.from('master_devices').upsert(records, { onConflict: 'company_id,serial_number' });
    if (error) throw error;

    extraCols.forEach(ec => {
      if (!masterCustomMeta.columns.includes(ec.name)) masterCustomMeta.columns.push(ec.name);
    });
    Object.entries(extraValuesBySerial).forEach(([serial, obj]) => {
      masterCustomMeta.values[serial] = { ...(masterCustomMeta.values[serial] || {}), ...obj };
    });
    await saveMasterCustomMetaToCloud();

    closeMasterImportMapper();
    alert(`تم حفظ ${records.length} جهاز مع ${extraCols.length} عمود إضافي على سحابة الشركة بنجاح!`);
    await loadDashboardData();
  } catch (err) {
    alert("حدث خطأ أثناء الحفظ: " + err.message);
  } finally {
    btn.disabled = false;
    btn.textContent = "اعتماد وحفظ الأجهزة والأعمدة على السحابة";
  }
}

function openMasterSheetModal() {
  document.getElementById('masterSearchInput').value = '';
  document.getElementById('masterSheetModal').classList.remove('hidden');
  renderMasterCustomColsUI();
  renderMasterModalTable();
}

function closeMasterSheetModal() {
  document.getElementById('masterSheetModal').classList.add('hidden');
}

function renderMasterCustomColsUI() {
  const cols = masterCustomMeta.columns || [];
  const bar = document.getElementById('masterCustomColsBar');
  const chips = document.getElementById('masterCustomColsChips');

  if (cols.length) {
    bar.classList.remove('hidden');
    chips.innerHTML = cols.map((c, i) => `
      <span class="inline-flex items-center gap-1.5 bg-white border border-indigo-300 text-indigo-900 font-bold px-2.5 py-1 rounded-lg">
        <span>${c}</span>
        <button onclick="deleteCustomMasterColumn(${i})" title="حذف العمود" class="text-red-500 hover:text-red-700 font-extrabold">✕</button>
      </span>
    `).join('');
  } else {
    bar.classList.add('hidden');
  }

  const grid = document.getElementById('addMasterDeviceFieldsGrid');
  grid.innerHTML = `
    <div>
      <label class="block text-[11px] font-bold text-slate-600 mb-1">السيريال كامل (Serial Number)*</label>
      <input id="newDevSerial" type="text" placeholder="مثال: C241576633" class="w-full px-3 py-2 border rounded-lg text-xs font-mono font-bold bg-white" />
    </div>
    <div>
      <label class="block text-[11px] font-bold text-slate-600 mb-1">Device Name</label>
      <input id="newDevName" type="text" value="TempRetrieverRH" class="w-full px-3 py-2 border rounded-lg text-xs bg-white" />
    </div>
    <div>
      <label class="block text-[11px] font-bold text-slate-600 mb-1">Description</label>
      <input id="newDevDesc" type="text" value="Temperature and Humidity Recorder" class="w-full px-3 py-2 border rounded-lg text-xs bg-white" />
    </div>
    <div>
      <label class="block text-[11px] font-bold text-slate-600 mb-1">Device ID</label>
      <input id="newDevIdLabel" type="text" value="RHTemp" class="w-full px-3 py-2 border rounded-lg text-xs bg-white" />
    </div>
    ${cols.map((c, i) => `
      <div>
        <label class="block text-[11px] font-bold text-indigo-800 mb-1">${c}</label>
        <input id="newDevCustom_${i}" type="text" placeholder="أدخل ${c}..." class="w-full px-3 py-2 border border-indigo-200 rounded-lg text-xs bg-white" />
      </div>
    `).join('')}
  `;
}

async function addNewCustomMasterColumn() {
  const colName = prompt("اكتب اسم العمود الجديد (مثال: Battery Changed أو تاريخ المعايرة أو رقم الشهادة):");
  if (!colName) return;
  const clean = colName.trim();
  if (!clean) return;
  if (masterCustomMeta.columns.includes(clean)) return alert("هذا العمود موجود بالفعل.");

  masterCustomMeta.columns.push(clean);
  await saveMasterCustomMetaToCloud();
  renderMasterCustomColsUI();
  renderMasterModalTable();
}

async function deleteCustomMasterColumn(colIdx) {
  const colName = masterCustomMeta.columns[colIdx];
  if (!confirm(`هل أنت متأكد من حذف العمود المخصص "${colName}" وبياناته؟`)) return;
  masterCustomMeta.columns.splice(colIdx, 1);
  Object.values(masterCustomMeta.values).forEach(obj => { delete obj[colName]; });
  await saveMasterCustomMetaToCloud();
  renderMasterCustomColsUI();
  renderMasterModalTable();
}

function renderMasterModalTable() {
  const cols = masterCustomMeta.columns || [];
  const q = (document.getElementById('masterSearchInput').value || '').trim().toLowerCase();

  const filtered = masterDevices.filter(d => {
    if (!q) return true;
    const customVals = Object.values(masterCustomMeta.values[d.serial_number] || {}).join(' ').toLowerCase();
    return (d.serial_number || '').toLowerCase().includes(q) ||
      (d.short_code || '').toLowerCase().includes(q) ||
      (d.device_name || '').toLowerCase().includes(q) ||
      customVals.includes(q);
  });

  document.getElementById('masterModalCount').textContent = `المعروض: ${filtered.length} من إجمالي ${masterDevices.length} جهاز`;

  document.getElementById('masterModalHead').innerHTML = `
    <tr>
      <th class="p-2.5 w-10">#</th>
      <th class="p-2.5">السيريال كامل</th>
      <th class="p-2.5 w-20">آخر 4</th>
      <th class="p-2.5">Device Name</th>
      <th class="p-2.5">Description</th>
      <th class="p-2.5">Device ID</th>
      ${cols.map(c => `<th class="p-2.5 bg-indigo-50 text-indigo-900">${c}</th>`).join('')}
      <th class="p-2.5 text-center w-28">تحكم</th>
    </tr>
  `;

  const tbody = document.getElementById('masterModalBody');
  tbody.innerHTML = '';

  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="${7 + cols.length}" class="p-8 text-center text-slate-400 font-bold">لا توجد أجهزة مسجلة.</td></tr>`;
    return;
  }

  filtered.forEach((d, idx) => {
    const cVals = masterCustomMeta.values[d.serial_number] || {};
    const tr = document.createElement('tr');
    tr.className = "hover:bg-slate-50";
    tr.innerHTML = `
      <td class="p-2.5 text-slate-400 font-bold">${idx + 1}</td>
      <td class="p-2.5 font-mono font-bold text-slate-900">${d.serial_number}</td>
      <td class="p-2.5 font-mono font-bold text-blue-700">${d.short_code || ''}</td>
      <td class="p-2.5">${d.device_name || '-'}</td>
      <td class="p-2.5 text-slate-600">${d.device_description || '-'}</td>
      <td class="p-2.5">${d.device_id_label || '-'}</td>
      ${cols.map(c => `<td class="p-2.5 bg-indigo-50/30 font-semibold">${cVals[c] || '-'}</td>`).join('')}
      <td class="p-2.5 text-center space-x-1 space-x-reverse whitespace-nowrap">
        <button onclick="openEditMasterDeviceModal('${d.id}')" class="bg-blue-50 hover:bg-blue-100 text-blue-700 font-bold px-2 py-1 rounded">تعديل</button>
        <button onclick="deleteMasterDevice('${d.id}', '${String(d.serial_number).replace(/'/g, "\\'")}')" class="bg-red-50 hover:bg-red-100 text-red-700 font-bold px-2 py-1 rounded">حذف</button>
      </td>
    `;
    tbody.appendChild(tr);
  });
}

async function addSingleMasterDevice() {
  const serial = document.getElementById('newDevSerial').value.trim();
  const name = document.getElementById('newDevName').value.trim() || 'TempRetrieverRH';
  const desc = document.getElementById('newDevDesc').value.trim() || 'Temperature and Humidity Recorder';
  const idLabel = document.getElementById('newDevIdLabel').value.trim() || 'RHTemp';
  if (!serial) return alert("من فضلك اكتب السيريال كامل أولاً.");

  const record = {
    company_id: currentCompany.id,
    serial_number: serial,
    short_code: serial.length >= 4 ? serial.slice(-4) : serial,
    device_name: name,
    device_description: desc,
    device_id_label: idLabel
  };

  const { error } = await sb.from('master_devices').upsert(record, { onConflict: 'company_id,serial_number' });
  if (error) return alert("حدث خطأ أثناء الإضافة: " + error.message);

  const cols = masterCustomMeta.columns || [];
  if (cols.length) {
    const obj = {};
    cols.forEach((c, i) => {
      const el = document.getElementById(`newDevCustom_${i}`);
      obj[c] = el ? el.value.trim() : '';
      if (el) el.value = '';
    });
    masterCustomMeta.values[serial] = obj;
    await saveMasterCustomMetaToCloud();
  }

  document.getElementById('newDevSerial').value = '';
  await loadDashboardData();
  renderMasterCustomColsUI();
  renderMasterModalTable();
  alert(`تمت إضافة الجهاز (${serial}) للـ Master Sheet بنجاح!`);
}

let editingMasterDeviceId = null;
let editingMasterOldSerial = null;

function openEditMasterDeviceModal(deviceId) {
  const dev = masterDevices.find(d => d.id === deviceId);
  if (!dev) return;
  editingMasterDeviceId = deviceId;
  editingMasterOldSerial = dev.serial_number;

  const cols = masterCustomMeta.columns || [];
  const cVals = masterCustomMeta.values[dev.serial_number] || {};
  const box = document.getElementById('editMasterDeviceFields');
  box.innerHTML = `
    <div>
      <label class="block text-xs font-bold text-slate-600 mb-1">السيريال كامل*</label>
      <input id="editDevSerial" type="text" value="${dev.serial_number}" class="w-full px-3 py-2 border rounded-lg text-xs font-mono font-bold" />
    </div>
    <div>
      <label class="block text-xs font-bold text-slate-600 mb-1">Device Name</label>
      <input id="editDevName" type="text" value="${dev.device_name || ''}" class="w-full px-3 py-2 border rounded-lg text-xs" />
    </div>
    <div>
      <label class="block text-xs font-bold text-slate-600 mb-1">Description</label>
      <input id="editDevDesc" type="text" value="${dev.device_description || ''}" class="w-full px-3 py-2 border rounded-lg text-xs" />
    </div>
    <div>
      <label class="block text-xs font-bold text-slate-600 mb-1">Device ID</label>
      <input id="editDevIdLabel" type="text" value="${dev.device_id_label || ''}" class="w-full px-3 py-2 border rounded-lg text-xs" />
    </div>
    ${cols.map((c, i) => `
      <div>
        <label class="block text-xs font-bold text-indigo-800 mb-1">${c}</label>
        <input id="editDevCustom_${i}" type="text" value="${String(cVals[c] || '').replace(/"/g, '&quot;')}" class="w-full px-3 py-2 border border-indigo-200 rounded-lg text-xs" />
      </div>
    `).join('')}
  `;
  document.getElementById('editMasterDeviceModal').classList.remove('hidden');
}

async function saveEditedMasterDevice() {
  const cleanSerial = document.getElementById('editDevSerial').value.trim();
  if (!cleanSerial) return alert("السيريال لا يمكن أن يكون فارغاً.");

  const { error } = await sb.from('master_devices').update({
    serial_number: cleanSerial,
    short_code: cleanSerial.length >= 4 ? cleanSerial.slice(-4) : cleanSerial,
    device_name: document.getElementById('editDevName').value.trim() || 'TempRetrieverRH',
    device_description: document.getElementById('editDevDesc').value.trim() || 'Temperature and Humidity Recorder',
    device_id_label: document.getElementById('editDevIdLabel').value.trim() || 'RHTemp'
  }).eq('id', editingMasterDeviceId);

  if (error) return alert("خطأ أثناء التعديل: " + error.message);

  const cols = masterCustomMeta.columns || [];
  if (cols.length) {
    if (editingMasterOldSerial && editingMasterOldSerial !== cleanSerial) {
      delete masterCustomMeta.values[editingMasterOldSerial];
    }
    const obj = {};
    cols.forEach((c, i) => {
      const el = document.getElementById(`editDevCustom_${i}`);
      obj[c] = el ? el.value.trim() : '';
    });
    masterCustomMeta.values[cleanSerial] = obj;
    await saveMasterCustomMetaToCloud();
  }

  document.getElementById('editMasterDeviceModal').classList.add('hidden');
  await loadDashboardData();
  renderMasterModalTable();
}

async function deleteMasterDevice(deviceId, serial) {
  if (!confirm(`هل أنت متأكد من حذف الجهاز (${serial}) من الشيت المجمع؟`)) return;
  const { error } = await sb.from('master_devices').delete().eq('id', deviceId);
  if (error) return alert("خطأ أثناء الحذف: " + error.message);
  if (masterCustomMeta.values[serial]) {
    delete masterCustomMeta.values[serial];
    await saveMasterCustomMetaToCloud();
  }
  await loadDashboardData();
  renderMasterModalTable();
}

async function clearAllMasterDevices() {
  if (!masterDevices.length) return alert("الجدول فارغ بالفعل.");
  if (!confirm(`تحذير: سيتم مسح كل الأجهزة المسجلة (${masterDevices.length} جهاز) لهذه الشركة. هل تريد المتابعة؟`)) return;
  const { error } = await sb.from('master_devices').delete().eq('company_id', currentCompany.id);
  if (error) return alert("خطأ أثناء المسح: " + error.message);
  masterCustomMeta.values = {};
  await saveMasterCustomMetaToCloud();
  await loadDashboardData();
  renderMasterModalTable();
  alert("تم مسح كل الأجهزة بنجاح.");
}

function downloadMasterSheetExcel() {
  if (!masterDevices.length) return alert("لا توجد أجهزة مسجلة في الـ Master Sheet حالياً.");
  const cols = masterCustomMeta.columns || [];
  const exportRows = masterDevices.map((d, i) => {
    const row = {
      "#": i + 1,
      "Serial Number": d.serial_number,
      "Short Code (Last 4)": d.short_code || '',
      "Device Name": d.device_name || '',
      "Device Description": d.device_description || '',
      "Device ID": d.device_id_label || ''
    };
    const cVals = masterCustomMeta.values[d.serial_number] || {};
    cols.forEach(c => { row[c] = cVals[c] || ''; });
    return row;
  });
  const ws = XLSX.utils.json_to_sheet(exportRows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Master_Devices");
  const safeCode = (currentCompany.company_code || 'Company').replace(/[\\/:*?"<>|]/g, '_');
  XLSX.writeFile(wb, `${safeCode}_Master_Sheet.xlsx`);
}

function openNewProjectModal() { document.getElementById('newProjectModal').classList.remove('hidden'); }
function closeNewProjectModal() { document.getElementById('newProjectModal').classList.add('hidden'); }

async function createNewProject() {
  const name = document.getElementById('newProjName').value.trim();
  const client = document.getElementById('newProjClient').value.trim();
  const [studyType, daysStr] = document.getElementById('newProjType').value.split('|');
  if (!name) return alert("أدخل اسم المشروع.");

  const { error } = await sb.from('projects').insert({
    company_id: currentCompany.id,
    project_name: name,
    client_name: client,
    study_type: studyType,
    duration_days: parseInt(daysStr)
  });
  if (error) return alert("خطأ: " + error.message);
  closeNewProjectModal();
  document.getElementById('newProjName').value = '';
  document.getElementById('newProjClient').value = '';
  setProjectFilter('working');
  await loadDashboardData();
}

// ==================== 3. فتح المشروع + الداتا شيت ====================
function setDistPickersFromString(str) {
  let dateVal = '', timeVal = '';
  if (str && typeof str === 'string') {
    const m = str.trim().match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
    if (m) {
      dateVal = `${m[1]}-${m[2].padStart(2,'0')}-${m[3].padStart(2,'0')}`;
      if (m[4]) timeVal = `${m[4].padStart(2,'0')}:${m[5]}:${(m[6] || '00').padStart(2,'0')}`;
    }
  }
  document.getElementById('distEndDateInput').value = dateVal;
  document.getElementById('distEndTimePicker').value = timeVal;
  document.getElementById('anDistDateInput').value = dateVal;
  document.getElementById('anDistTimeInput').value = timeVal;
}

function getDistDateTimeString() {
  const d = document.getElementById('distEndDateInput').value;
  const t = document.getElementById('distEndTimePicker').value;
  if (!d) return '';
  const timeNormalized = t ? (t.length === 5 ? `${t}:00` : t) : '00:00:00';
  return `${d.replace(/-/g, '/')} ${timeNormalized}`;
}

function syncDistDateTime(source) {
  if (source === 'datasheet') {
    document.getElementById('anDistDateInput').value = document.getElementById('distEndDateInput').value;
    document.getElementById('anDistTimeInput').value = document.getElementById('distEndTimePicker').value;
  } else {
    document.getElementById('distEndDateInput').value = document.getElementById('anDistDateInput').value;
    document.getElementById('distEndTimePicker').value = document.getElementById('anDistTimeInput').value;
  }
}

function openProjectByIndex(idx) {
  openProject(dashboardProjectsList[idx], false, null);
}

async function openProject(project, localArchiveMode = false, archivePayload = null) {
  currentProject = project;
  isLocalArchiveMode = localArchiveMode;
  isAdminDemoMode = false;
  rawUploadedWorkbooks = [];
  uploadedFilesMap = {};
  unmatchedFiles = [];
  mergedData = null;
  originalMergedData = null;
  isModifiedSheetActive = false;
  modifiedSheetFileName = '';
  currentStats = null;

  document.getElementById('dashboardView').classList.add('hidden');
  document.getElementById('adminView').classList.add('hidden');
  document.getElementById('projectView').classList.remove('hidden');
  document.getElementById('modifiedSheetBanner').classList.add('hidden');
  if (typeof resetPreCalBridgeUI === 'function') resetPreCalBridgeUI();

  document.getElementById('projTitleHeader').textContent = project.project_name;
  document.getElementById('projMetaHeader').textContent = `العميل: ${project.client_name || '-'} | ${project.study_type} (${project.duration_days} يوم)`;
  setDistPickersFromString(project.distribution_end_time || '');
  document.getElementById('includeTestsCheck').checked = (project.study_type || '').includes('مخزن');
  document.getElementById('loggerAutoDetectBanner').classList.add('hidden');
  document.getElementById('editLoggerMappingBtn').classList.add('hidden');
  document.getElementById('startDetectStatusMsg').classList.add('hidden');
  document.getElementById('saveDatasheetBtn').classList.toggle('hidden', isLocalArchiveMode);
  document.getElementById('saveCloudStudyBtn').classList.toggle('hidden', isLocalArchiveMode);
  updateProjectHeaderStatusUI();
  applyCompanyPermissionsToProjectUI();

  const cloudBanner = document.getElementById('projectCloudStateBanner');
  cloudBanner.classList.add('hidden');

  if (isLocalArchiveMode && archivePayload) {
    datasheetRows = archivePayload.datasheetRows || [];
    renderDatasheetTable();
    hydrateSavedStudyPayload(archivePayload);
    cloudBanner.className = "p-3.5 rounded-xl border bg-amber-50 border-amber-300 text-amber-950 text-xs font-bold flex flex-wrap items-center justify-between gap-2";
    cloudBanner.innerHTML = `<span>📦 تم فتح هذا المشروع من ملف الأرشيف المحلي (.tvpro) — يمكنك المراجعة والتعديل وتصدير الإكسيل والـ PDF مباشرة.</span>`;
    cloudBanner.classList.remove('hidden');
    return;
  }

  const { data } = await sb.from('project_datasheet').select('*').eq('project_id', project.id).order('point_order', { ascending: true });
  datasheetRows = (data || []).map(r => ({
    point_order: r.point_order,
    dl_code: r.dl_code,
    level: r.level || '-',
    serial_number: r.serial_number
  }));
  renderDatasheetTable();

  try {
    const { data: savedRow } = await sb.from('app_settings').select('value').eq('key', `study_data_${project.id}`).maybeSingle();
    if (savedRow && savedRow.value) {
      const payload = await decompressBase64ToJson(savedRow.value);
      if (payload && payload.mergedData) {
        hydrateSavedStudyPayload(payload);
        const meta = companyStudyIndex[project.id];
        const daysLeft = (normalizeProjectStatus(project) === 'completed' && meta?.expiresAt) ? getDaysRemaining(meta.expiresAt) : null;
        cloudBanner.className = "p-3.5 rounded-xl border bg-emerald-50 border-emerald-200 text-emerald-900 text-xs font-bold flex flex-wrap items-center justify-between gap-2";
        cloudBanner.innerHTML = `
          <span>☁ تم تحميل نتائج الدراسة المحفوظة من السحابة تلقائياً للمراجعة والتعديل المباشر.${daysLeft !== null ? ` (متبقي ${daysLeft} يوم قبل الحذف التلقائي)` : ''}</span>
          <button onclick="exportCurrentProjectAsTvpro()" class="bg-amber-400 hover:bg-amber-500 text-slate-950 font-extrabold px-3 py-1 rounded-lg">حفظ أرشيف (.tvpro) 💾</button>
        `;
        cloudBanner.classList.remove('hidden');
        return;
      }
    } else if (companyStudyIndex[project.id]?.archived) {
      cloudBanner.className = "p-3.5 rounded-xl border bg-slate-200 border-slate-300 text-slate-800 text-xs font-bold flex flex-wrap items-center justify-between gap-2";
      cloudBanner.innerHTML = `<span>📦 تم تفريغ بيانات القراءات من السحابة بعد مرور ${RETENTION_DAYS} يوماً — لفتح التقرير استخدم "فتح أرشيف (.tvpro)".</span>`;
      cloudBanner.classList.remove('hidden');
    }
  } catch (e) {}

  switchTab('datasheet');
}

function hydrateSavedStudyPayload(payload) {
  mergedData = payload.mergedData;
  originalMergedData = payload.originalMergedData || null;
  isModifiedSheetActive = Boolean(payload.isModifiedSheetActive);
  modifiedSheetFileName = payload.modifiedSheetFileName || '';

  const modBanner = document.getElementById('modifiedSheetBanner');
  if (isModifiedSheetActive) {
    document.getElementById('modifiedSheetMeta').textContent = modifiedSheetFileName ? `(${modifiedSheetFileName})` : '';
    modBanner.classList.remove('hidden');
  } else {
    modBanner.classList.add('hidden');
  }

  const s = payload.settings || {};
  if (s.distEnd) setDistPickersFromString(s.distEnd);
  if (s.startMode) {
    document.getElementById('startDetectModeSel').value = s.startMode;
    if (typeof onStartDetectModeChange === 'function') onStartDetectModeChange();
  }
  if (s.deltaThreshold) document.getElementById('smartDeltaInput').value = s.deltaThreshold;
  if (s.bufferMins) document.getElementById('fixedBufferMinsSel').value = String(s.bufferMins);
  if (typeof s.includeTests === 'boolean') document.getElementById('includeTestsCheck').checked = s.includeTests;

  populateStartEndSelects();
  if (typeof s.startIdx === 'number' && s.startIdx < mergedData.timestamps.length) {
    document.getElementById('startRowSelect').value = String(s.startIdx);
  }
  if (typeof s.endIdx === 'number' && s.endIdx < mergedData.timestamps.length) {
    document.getElementById('endRowSelect').value = String(s.endIdx);
  }
  recalculateStats(s.hotSerial, s.coldSerial);

  ['datasheet', 'upload', 'analysis'].forEach(t => {
    document.getElementById(`tab-${t}`).classList.toggle('hidden', t !== 'analysis');
    const btn = document.getElementById(`tabBtn-${t}`);
    btn.className = t === 'analysis'
      ? 'px-4 py-2 rounded-lg text-sm font-bold bg-blue-600'
      : 'px-4 py-2 rounded-lg text-sm font-bold bg-slate-700 hover:bg-slate-600';
  });
}

function backToDashboard() {
  if (isAdminDemoMode) {
    isAdminDemoMode = false;
    document.getElementById('projectView').classList.add('hidden');
    document.getElementById('adminView').classList.remove('hidden');
    loadAdminCompanies();
    return;
  }
  isLocalArchiveMode = false;
  document.getElementById('projectView').classList.add('hidden');
  document.getElementById('dashboardView').classList.remove('hidden');
  loadDashboardData();
}

function switchTab(tabName) {
  if (tabName === 'analysis') {
    if (!mergedData) {
      const activeRows = datasheetRows.filter(r => r.serial_number && uploadedFilesMap[r.serial_number]);
      if (!activeRows.length) {
        alert("من فضلك ارفع وطابق ملفات الإكسيل أولاً في التبويب رقم 2.");
        tabName = 'upload';
      } else {
        return processAndGoToAnalysis();
      }
    }
  }

  ['datasheet', 'upload', 'analysis'].forEach(t => {
    document.getElementById(`tab-${t}`).classList.toggle('hidden', t !== tabName);
    const btn = document.getElementById(`tabBtn-${t}`);
    btn.className = t === tabName
      ? 'px-4 py-2 rounded-lg text-sm font-bold bg-blue-600'
      : 'px-4 py-2 rounded-lg text-sm font-bold bg-slate-700 hover:bg-slate-600';
  });
  if (tabName === 'upload' && typeof renderMatchingUI === 'function') renderMatchingUI();
}

function generateDatasheetRows() {
  const count = parseInt(document.getElementById('genCount').value) || 1;
  const pat = document.getElementById('genPattern').value;
  const levels = pat === 'HML' ? ['High', 'Mid', 'Low'] : pat === 'LMH' ? ['Low', 'Mid', 'High'] : pat === 'HL' ? ['High', 'Low'] : ['-'];

  datasheetRows = [];
  for (let i = 0; i < count; i++) {
    const num = String(i + 1).padStart(2, '0');
    datasheetRows.push({
      point_order: i + 1,
      dl_code: `DL-${num}`,
      level: levels[i % levels.length],
      serial_number: ''
    });
  }
  renderDatasheetTable();
}

function addSingleRow() {
  const next = datasheetRows.length + 1;
  datasheetRows.push({
    point_order: next,
    dl_code: `DL-${String(next).padStart(2, '0')}`,
    level: '-',
    serial_number: ''
  });
  renderDatasheetTable();
}

function renderDatasheetTable() {
  const tbody = document.getElementById('datasheetBody');
  tbody.innerHTML = '';
  datasheetRows.forEach((row, idx) => {
    const isMaster = masterDevices.some(d => d.serial_number === row.serial_number);
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td class="p-2.5 font-bold text-slate-500">${idx + 1}</td>
      <td class="p-2.5 font-extrabold text-slate-800">${row.dl_code}</td>
      <td class="p-2.5">
        <select onchange="datasheetRows[${idx}].level=this.value" class="border rounded px-2 py-1 text-xs font-bold">
          ${['High', 'Mid', 'Low', '-'].map(l => `<option value="${l}" ${row.level === l ? 'selected' : ''}>${l}</option>`).join('')}
        </select>
      </td>
      <td class="p-2.5">
        <input id="serial-in-${idx}" type="text" value="${row.serial_number}" placeholder="آخر 4 أرقام + Enter"
          onkeydown="handleSerialKeydown(event, ${idx})"
          onblur="resolveSerialInput(${idx}, false)"
          class="w-full px-3 py-1.5 border rounded-lg font-mono text-sm focus:ring-2 focus:ring-blue-500 outline-none" />
      </td>
      <td id="serial-full-${idx}" class="p-2.5 font-mono font-bold text-blue-800">${row.serial_number || '—'}</td>
      <td id="serial-status-${idx}" class="p-2.5 text-xs font-bold">
        ${!row.serial_number ? '<span class="text-slate-400">فارغ</span>' : isMaster ? '<span class="text-emerald-600">✓ مطابق</span>' : '<span class="text-amber-600">يدوي</span>'}
      </td>
      <td class="p-2.5"><button onclick="datasheetRows.splice(${idx},1); reindexDatasheet(); renderDatasheetTable();" class="text-red-500 font-bold">✕</button></td>
    `;
    tbody.appendChild(tr);
  });
}

function reindexDatasheet() {
  datasheetRows.forEach((r, i) => {
    r.point_order = i + 1;
    r.dl_code = `DL-${String(i + 1).padStart(2, '0')}`;
  });
}

function handleSerialKeydown(e, idx) {
  if (e.key === 'Enter') {
    e.preventDefault();
    resolveSerialInput(idx, true);
  }
}

function resolveSerialInput(idx, moveNext) {
  const input = document.getElementById(`serial-in-${idx}`);
  const val = input.value.trim();
  if (!val) {
    datasheetRows[idx].serial_number = '';
    return;
  }

  const valLow = val.toLowerCase();
  const valNoZeros = valLow.replace(/^0+/, '');
  const exact = masterDevices.find(d => d.serial_number.toLowerCase() === valLow);
  const byShort = masterDevices.filter(d => {
    const s = d.serial_number.toLowerCase();
    const sc = (d.short_code || '').toLowerCase();
    return sc === valLow || s.endsWith(valLow) || (valNoZeros && s.replace(/^0+/, '') === valNoZeros);
  });

  let resolved = val;
  let statusHtml = '<span class="text-amber-600">يدوي (غير مسجل بالـ Master)</span>';

  if (exact) {
    resolved = exact.serial_number;
    statusHtml = '<span class="text-emerald-600">✓ مطابق</span>';
  } else if (byShort.length === 1) {
    resolved = byShort[0].serial_number;
    statusHtml = '<span class="text-emerald-600">✓ إكمال تلقائي</span>';
  } else if (byShort.length > 1) {
    const choice = prompt("يوجد أكثر من جهاز بنفس الأرقام (" + val + "). اختر الرقم:\n" + byShort.map((d, i) => `${i + 1}) ${d.serial_number}`).join("\n"), "1");
    const chosen = byShort[(parseInt(choice) || 1) - 1] || byShort[0];
    resolved = chosen.serial_number;
    statusHtml = '<span class="text-emerald-600">✓ تم الاختيار</span>';
  }

  datasheetRows[idx].serial_number = resolved;
  input.value = resolved;
  document.getElementById(`serial-full-${idx}`).textContent = resolved;
  document.getElementById(`serial-status-${idx}`).innerHTML = statusHtml;

  if (moveNext) {
    const nextInput = document.getElementById(`serial-in-${idx + 1}`);
    if (nextInput) { nextInput.focus(); nextInput.select(); }
  }
}

async function saveDatasheetToCloud() {
  if (isLocalArchiveMode || isAdminDemoMode) return;
  const validRows = datasheetRows.filter(r => r.serial_number.trim() !== '');
  if (!validRows.length) return alert("أدخل سيريال واحد على الأقل قبل الحفظ.");

  const distTime = getDistDateTimeString();
  currentProject.distribution_end_time = distTime;
  await sb.from('projects').update({ distribution_end_time: distTime }).eq('id', currentProject.id);
  await sb.from('project_datasheet').delete().eq('project_id', currentProject.id);

  const payload = validRows.map((r, i) => ({
    project_id: currentProject.id,
    point_order: i + 1,
    dl_code: `DL-${String(i + 1).padStart(2, '0')}`,
    level: r.level,
    serial_number: r.serial_number.trim()
  }));

  const { error } = await sb.from('project_datasheet').insert(payload);
  if (error) return alert("خطأ أثناء الحفظ: " + error.message);
  alert(`تم حفظ ${payload.length} جهاز في الداتا شيت على السحابة بنجاح!`);
}

// ==================== التشغيل التلقائي عند فتح الصفحة ====================
window.addEventListener('DOMContentLoaded', () => {
  const saved = localStorage.getItem('tv_company_code');
  if (saved) {
    document.getElementById('companyCodeInput').value = saved;
    handleLogin();
  }
});
