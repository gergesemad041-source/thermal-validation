/* ============================================================================
   app-analysis.js — Logger Parser, Smart Stabilization, 6 Test Events,
   Stats, Master Excel Export, Modified Sheet Re-Upload, Cloud/Archive & Demo
   ============================================================================ */

// ==================== 4. القارئ الذكي الشامل (مع تجاهل Pre-Cal) ====================
function parseNumericCell(val) {
  if (val === null || val === undefined || val === '') return NaN;
  if (typeof val === 'number') return val;
  const cleaned = String(val).replace(/,/g, '.').replace(/[^0-9.+-]/g, '');
  if (!cleaned || cleaned === '.' || cleaned === '-' || cleaned === '+') return NaN;
  return parseFloat(cleaned);
}

function isPreCalHeader(headerStr) {
  const s = String(headerStr || '').toLowerCase();
  return /\bpre[\s_-]*cal\b|precal|\boffset\b|cal[\s_-]*point|reference[\s_-]*cal/.test(s);
}

function formatExcelTimestamp(dateCell, timeCell, fallbackRowNum) {
  let datePart = '';
  if (dateCell !== null && dateCell !== undefined && dateCell !== '') {
    if (typeof dateCell === 'number' && dateCell > 20000 && dateCell < 90000) {
      const d = XLSX.SSF.parse_date_code(dateCell);
      if (d) {
        datePart = `${d.y}/${String(d.m).padStart(2, '0')}/${String(d.d).padStart(2, '0')}`;
        if (d.H || d.M || d.S) {
          datePart += ` ${String(d.H).padStart(2, '0')}:${String(d.M).padStart(2, '0')}:${String(Math.floor(d.S)).padStart(2, '0')}`;
        }
      }
    } else {
      datePart = String(dateCell).trim();
    }
  }

  let timePart = '';
  if (timeCell !== null && timeCell !== undefined && timeCell !== '') {
    if (typeof timeCell === 'number' && timeCell >= 0 && timeCell < 1.5) {
      const totalSec = Math.round((timeCell % 1) * 86400);
      const hh = Math.floor(totalSec / 3600);
      const mm = Math.floor((totalSec % 3600) / 60);
      const ss = totalSec % 60;
      timePart = `${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}:${String(ss).padStart(2, '0')}`;
    } else {
      timePart = String(timeCell).trim();
    }
  }

  if (datePart && timePart) {
    return datePart.includes(timePart) ? datePart : `${datePart} ${timePart}`.trim();
  }
  if (datePart) return datePart;
  if (timePart) return timePart;
  return `Sample #${fallbackRowNum}`;
}

function extractLoggerSeriesWithProfile(aoa, profile) {
  const startRow = (profile.headerIdx ?? 0) + 1;
  const timestamps = [], temps = [], rhs = [];

  for (let r = startRow; r < aoa.length; r++) {
    const row = aoa[r];
    if (!row) continue;
    const tVal = parseNumericCell(row[profile.tempCol]);
    if (isNaN(tVal)) continue;

    const dateVal = (profile.dateCol !== undefined && profile.dateCol >= 0) ? row[profile.dateCol] : null;
    const timeVal = (profile.timeCol !== undefined && profile.timeCol >= 0) ? row[profile.timeCol] : null;
    if ((profile.dateCol >= 0 || profile.timeCol >= 0) && (dateVal === '' || dateVal === undefined) && (timeVal === '' || timeVal === undefined)) {
      continue;
    }

    const ts = formatExcelTimestamp(dateVal, timeVal, timestamps.length + 1);
    timestamps.push(ts);
    temps.push(Number(tVal.toFixed(2)));
    if (profile.rhCol !== undefined && profile.rhCol >= 0) {
      const rhVal = parseNumericCell(row[profile.rhCol]);
      rhs.push(isNaN(rhVal) ? null : Number(rhVal.toFixed(2)));
    }
  }
  return { timestamps, temps, rhs: (profile.rhCol !== undefined && profile.rhCol >= 0) ? rhs : null };
}

function autoDetectLoggerLayout(wb, savedProfilesList = []) {
  for (const prof of savedProfilesList) {
    if (!prof) continue;
    const sName = wb.SheetNames.includes(prof.sheetName) ? prof.sheetName : wb.SheetNames[0];
    const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sName], { header: 1, raw: true, defval: '' });
    if (prof.headerSignature && prof.headerIdx >= 0 && aoa[prof.headerIdx]) {
      const sig = aoa[prof.headerIdx].map(c => String(c || '').trim().toLowerCase()).join('|');
      if (sig === prof.headerSignature) {
        const test = extractLoggerSeriesWithProfile(aoa, { ...prof, sheetName: sName });
        if (test.timestamps.length >= 2) return { ...prof, sheetName: sName };
      }
    }
  }
  for (const prof of savedProfilesList) {
    if (!prof) continue;
    const sName = wb.SheetNames.includes(prof.sheetName) ? prof.sheetName : wb.SheetNames[0];
    const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sName], { header: 1, raw: true, defval: '' });
    const test = extractLoggerSeriesWithProfile(aoa, { ...prof, sheetName: sName });
    if (test.timestamps.length >= 5) return { ...prof, sheetName: sName };
  }

  let bestCandidate = null;
  let bestScore = -1;

  for (const sName of wb.SheetNames) {
    const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sName], { header: 1, raw: true, defval: '' });
    if (!aoa || aoa.length < 3) continue;

    for (let r = 0; r < Math.min(60, aoa.length); r++) {
      const row = (aoa[r] || []).map(c => String(c || '').trim().toLowerCase());
      const dateIdx = row.findIndex(c => /date|تاريخ|timestamp/.test(c) && !isPreCalHeader(c));
      const pureTimeIdx = row.findIndex((c, idx) => idx !== dateIdx && !isPreCalHeader(c) && (/^time$|وقت|الوقت|time\s*\(/.test(c) && !/date|temp|humid/.test(c)));
      const combinedIdx = dateIdx !== -1 ? dateIdx : pureTimeIdx;

      const tempIdx = row.findIndex((c, idx) =>
        idx !== dateIdx &&
        idx !== pureTimeIdx &&
        !isPreCalHeader(c) &&
        (/temp|°c|درجة|حرارة|\bt\b/.test(c) && !/time|date|humid|rh|dew|point|limit|alarm/.test(c))
      );

      if ((combinedIdx !== -1 || pureTimeIdx !== -1) && tempIdx !== -1) {
        const effectiveDateCol = dateIdx !== -1 ? dateIdx : -1;
        const effectiveTimeCol = pureTimeIdx;
        const rhIdx = row.findIndex((c, idx) =>
          idx !== dateIdx &&
          idx !== pureTimeIdx &&
          idx !== tempIdx &&
          !isPreCalHeader(c) &&
          /humid|%rh|\brh\b|رطوبة/.test(c)
        );
        const profile = { sheetName: sName, headerIdx: r, dateCol: effectiveDateCol, timeCol: effectiveTimeCol, tempCol: tempIdx, rhCol: rhIdx };
        const extracted = extractLoggerSeriesWithProfile(aoa, profile);
        const score = extracted.timestamps.length * 10 + (rhIdx !== -1 ? 5 : 0);
        if (extracted.timestamps.length >= 2 && score > bestScore) {
          bestScore = score;
          bestCandidate = profile;
        }
      }
    }

    if (!bestCandidate || bestScore < 20) {
      for (let r = 0; r < Math.min(60, aoa.length - 3); r++) {
        const sampleRows = aoa.slice(r, r + 5);
        const headerRow = r > 0 ? (aoa[r - 1] || []) : [];
        const maxCols = Math.max(...sampleRows.map(rw => rw.length));
        let dateCol = -1, timeCol = -1, tempCol = -1, rhCol = -1;

        for (let c = 0; c < maxCols; c++) {
          if (isPreCalHeader(headerRow[c])) continue;
          const vals = sampleRows.map(rw => rw[c]);
          const looksLikeDate = vals.every(v => (typeof v === 'number' && v > 30000 && v < 80000) || (typeof v === 'string' && /\d{1,4}[\/-]\d{1,2}[\/-]\d{1,4}/.test(v)));
          const looksLikeTimeOnly = vals.every(v => (typeof v === 'number' && v > 0 && v < 1) || (typeof v === 'string' && /^\d{1,2}:\d{2}(:\d{2})?/.test(v.trim())));
          const nums = vals.map(parseNumericCell);
          const isSeqIndex = nums.every((n, i) => i === 0 || n === nums[i - 1] + 1);
          const looksLikeTemp = !looksLikeDate && !looksLikeTimeOnly && !isSeqIndex && nums.every(n => !isNaN(n) && n >= -90 && n <= 150);

          if (looksLikeDate && dateCol === -1) dateCol = c;
          else if (looksLikeTimeOnly && timeCol === -1) timeCol = c;
          else if (looksLikeTemp && tempCol === -1) tempCol = c;
          else if (looksLikeTemp && tempCol !== -1 && rhCol === -1) rhCol = c;
        }

        if ((dateCol !== -1 || timeCol !== -1) && tempCol !== -1) {
          const profile = { sheetName: sName, headerIdx: r - 1, dateCol, timeCol, tempCol, rhCol };
          const extracted = extractLoggerSeriesWithProfile(aoa, profile);
          if (extracted.timestamps.length >= 2 && extracted.timestamps.length > bestScore) {
            bestScore = extracted.timestamps.length;
            bestCandidate = profile;
          }
          break;
        }
      }
    }
  }

  return bestCandidate || { sheetName: wb.SheetNames[0], headerIdx: 0, dateCol: 1, timeCol: -1, tempCol: 2, rhCol: -1 };
}

async function handleLoggerFilesUpload(e) {
  const files = Array.from(e.target.files);
  if (!files.length) return;
  if (!datasheetRows.some(r => r.serial_number)) {
    alert("من فضلك سجّل الداتا شيت أولاً في التبويب رقم 1.");
    e.target.value = '';
    return;
  }

  const progWrap = document.getElementById('uploadProgressWrap');
  const progBar = document.getElementById('uploadProgressBar');
  const progPct = document.getElementById('uploadProgressPct');
  const progText = document.getElementById('uploadProgressText');
  progWrap.classList.remove('hidden');

  rawUploadedWorkbooks = [];
  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    const pct = Math.round(((i + 1) / files.length) * 100);
    progBar.style.width = `${pct}%`;
    progPct.textContent = `${pct}%`;
    progText.textContent = `جاري قراءة (${i + 1} / ${files.length}): ${file.name}`;

    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array', cellDates: false });
      rawUploadedWorkbooks.push({ fileName: file.name, wb, customProfile: null });
    } catch (err) {
      console.error("فشل قراءة الملف:", file.name, err);
    }
  }

  parseAllWorkbooksSmart();
  progText.textContent = `تمت قراءة ${rawUploadedWorkbooks.length} ملف بنجاح!`;
  e.target.value = '';
}

function parseAllWorkbooksSmart(forceAllProfile = null) {
  uploadedFilesMap = {};
  unmatchedFiles = [];
  mergedData = null;
  originalMergedData = null;
  isModifiedSheetActive = false;
  modifiedSheetFileName = '';
  document.getElementById('modifiedSheetBanner').classList.add('hidden');

  if (!rawUploadedWorkbooks.length) return;

  const usedProfilesSummary = new Set();

  rawUploadedWorkbooks.forEach((item, wbIdx) => {
    if (forceAllProfile) item.customProfile = forceAllProfile;
    const profileToUse = item.customProfile || autoDetectLoggerLayout(item.wb, companySavedLoggerProfiles);
    if (wbIdx === 0) lastDetectedLoggerProfile = profileToUse;

    const sName = item.wb.SheetNames.includes(profileToUse.sheetName) ? profileToUse.sheetName : item.wb.SheetNames[0];
    const aoa = XLSX.utils.sheet_to_json(item.wb.Sheets[sName], { header: 1, raw: true, defval: '' });
    const parsed = extractLoggerSeriesWithProfile(aoa, profileToUse);

    const dLbl = profileToUse.dateCol >= 0 ? colToLetter(profileToUse.dateCol + 1) : 'بدون';
    const tLbl = profileToUse.timeCol >= 0 ? colToLetter(profileToUse.timeCol + 1) : 'مدمج';
    usedProfilesSummary.add(`${sName} [تاريخ:${dLbl} | وقت:${tLbl} | حرارة:${colToLetter(profileToUse.tempCol + 1)}]`);

    const baseName = item.fileName.replace(/\.[^/.]+$/, '').trim().toLowerCase();
    const matchedRow = datasheetRows.find(r => {
      if (!r.serial_number) return false;
      const s = r.serial_number.toLowerCase();
      const short4 = s.slice(-4);
      return baseName === s || baseName === short4 || baseName.includes(s) || (short4.length === 4 && baseName.endsWith(short4));
    });

    if (matchedRow) {
      uploadedFilesMap[matchedRow.serial_number] = { fileName: item.fileName, wbIdx, ...parsed };
    } else {
      unmatchedFiles.push({ fileName: item.fileName, wbIdx, ...parsed });
    }
  });

  const banner = document.getElementById('loggerAutoDetectBanner');
  const infoEl = document.getElementById('loggerAutoDetectInfo');
  infoEl.textContent = `التعرف التلقائي لكل ملف (مع تجاهل Pre-Cal): ${Array.from(usedProfilesSummary).join('  +  ')}`;
  banner.classList.remove('hidden');
  document.getElementById('editLoggerMappingBtn').classList.remove('hidden');

  renderMatchingUI();
}

// ==================== 4.5 مودال ضبط أعمدة اللوجرز ====================
let modalTargetWbIndex = 0;

function openLoggerMapperModal(specificWbIdx = null) {
  if (!rawUploadedWorkbooks.length) return alert("ارفع ملفات اللوجرز أولاً.");
  modalTargetWbIndex = specificWbIdx !== null ? specificWbIdx : 0;

  const fileSel = document.getElementById('lgMapSampleFileSel');
  fileSel.innerHTML = '';
  rawUploadedWorkbooks.forEach((item, idx) => {
    fileSel.add(new Option(`${idx + 1}) ${item.fileName}`, String(idx)));
  });
  fileSel.value = String(modalTargetWbIndex);

  document.getElementById('savedProfilesCountBadge').textContent = `القوالب المحفوظة: ${companySavedLoggerProfiles.length}`;
  document.getElementById('loggerMapperModal').classList.remove('hidden');
  onLoggerMapSampleFileChange();
}

function closeLoggerMapperModal() {
  document.getElementById('loggerMapperModal').classList.add('hidden');
}

function onLoggerMapSampleFileChange() {
  modalTargetWbIndex = parseInt(document.getElementById('lgMapSampleFileSel').value) || 0;
  const item = rawUploadedWorkbooks[modalTargetWbIndex];
  const sampleWb = item.wb;
  const activeProf = item.customProfile || autoDetectLoggerLayout(sampleWb, companySavedLoggerProfiles);
  lastDetectedLoggerProfile = activeProf;

  const sheetSel = document.getElementById('lgMapSheetSel');
  sheetSel.innerHTML = '';
  sampleWb.SheetNames.forEach(s => sheetSel.add(new Option(s, s)));
  if (activeProf && sampleWb.SheetNames.includes(activeProf.sheetName)) {
    sheetSel.value = activeProf.sheetName;
  }
  onLoggerMapSheetChange(true);
}

function onLoggerMapSheetChange(useDetected = false) {
  const sampleWb = rawUploadedWorkbooks[modalTargetWbIndex].wb;
  const sName = document.getElementById('lgMapSheetSel').value;
  const aoa = XLSX.utils.sheet_to_json(sampleWb.Sheets[sName], { header: 1, raw: true, defval: '' });

  const headerSel = document.getElementById('lgMapHeaderSel');
  headerSel.innerHTML = '';
  headerSel.add(new Option("بدون صف عناوين (من أول صف)", "-1"));
  for (let r = 0; r < Math.min(55, aoa.length); r++) {
    const preview = (aoa[r] || []).filter(Boolean).slice(0, 4).join(' | ') || '(فارغ)';
    headerSel.add(new Option(`صف ${r + 1}: ${preview.slice(0, 45)}`, String(r)));
  }

  if (useDetected && lastDetectedLoggerProfile) {
    headerSel.value = String(lastDetectedLoggerProfile.headerIdx);
  }
  refreshLoggerMapColumns(useDetected);
}

function refreshLoggerMapColumns(useDetected = false) {
  const sampleWb = rawUploadedWorkbooks[modalTargetWbIndex].wb;
  const sName = document.getElementById('lgMapSheetSel').value;
  const aoa = XLSX.utils.sheet_to_json(sampleWb.Sheets[sName], { header: 1, raw: true, defval: '' });
  const headerIdx = parseInt(document.getElementById('lgMapHeaderSel').value);
  const dataRowIdx = headerIdx + 1;
  const maxCols = Math.max(...aoa.slice(Math.max(0, headerIdx), dataRowIdx + 5).map(r => r.length), 1);

  const dateSel = document.getElementById('lgMapDateColSel');
  const timeSel = document.getElementById('lgMapTimeColSel');
  const tempSel = document.getElementById('lgMapTempColSel');
  const rhSel = document.getElementById('lgMapRhColSel');

  dateSel.innerHTML = '<option value="-1">لا يوجد (الاعتماد على عمود الوقت فقط)</option>';
  timeSel.innerHTML = '<option value="-1">لا يوجد (الوقت مدمج في عمود التاريخ)</option>';
  tempSel.innerHTML = '';
  rhSel.innerHTML = '<option value="-1">لا يوجد (دراسة حرارة فقط)</option>';

  for (let c = 0; c < maxCols; c++) {
    const letter = colToLetter(c + 1);
    const hTxt = headerIdx >= 0 && aoa[headerIdx]?.[c] ? String(aoa[headerIdx][c]).trim() : '';
    const vTxt = aoa[dataRowIdx]?.[c] !== undefined ? String(aoa[dataRowIdx][c]).trim() : '';
    const title = `عمود ${letter}${hTxt ? ` (${hTxt})` : ''}${vTxt ? ` — مثال: ${vTxt}` : ''}`;

    dateSel.add(new Option(title, String(c)));
    timeSel.add(new Option(title, String(c)));
    tempSel.add(new Option(title, String(c)));
    rhSel.add(new Option(title, String(c)));
  }

  if (useDetected && lastDetectedLoggerProfile) {
    dateSel.value = String(lastDetectedLoggerProfile.dateCol ?? -1);
    timeSel.value = String(lastDetectedLoggerProfile.timeCol ?? -1);
    tempSel.value = String(lastDetectedLoggerProfile.tempCol ?? 0);
    rhSel.value = String(lastDetectedLoggerProfile.rhCol ?? -1);
  }
  renderLoggerMapPreview();
}

function getLoggerProfileFromModal() {
  const sampleWb = rawUploadedWorkbooks[modalTargetWbIndex].wb;
  const sName = document.getElementById('lgMapSheetSel').value;
  const headerIdx = parseInt(document.getElementById('lgMapHeaderSel').value);
  const aoa = XLSX.utils.sheet_to_json(sampleWb.Sheets[sName], { header: 1, raw: true, defval: '' });
  const headerSignature = (headerIdx >= 0 && aoa[headerIdx])
    ? aoa[headerIdx].map(c => String(c || '').trim().toLowerCase()).join('|')
    : '';

  return {
    sheetName: sName,
    headerIdx,
    headerSignature,
    dateCol: parseInt(document.getElementById('lgMapDateColSel').value),
    timeCol: parseInt(document.getElementById('lgMapTimeColSel').value),
    tempCol: parseInt(document.getElementById('lgMapTempColSel').value),
    rhCol: parseInt(document.getElementById('lgMapRhColSel').value)
  };
}

function renderLoggerMapPreview() {
  const sampleWb = rawUploadedWorkbooks[modalTargetWbIndex].wb;
  const profile = getLoggerProfileFromModal();
  const aoa = XLSX.utils.sheet_to_json(sampleWb.Sheets[profile.sheetName], { header: 1, raw: true, defval: '' });
  const extracted = extractLoggerSeriesWithProfile(aoa, profile);

  document.getElementById('lgMapPreviewSummary').textContent = `عدد القراءات المقروءة بنجاح من هذا الملف: ${extracted.timestamps.length} قراءة`;
  const tbody = document.getElementById('lgMapPreviewBody');
  tbody.innerHTML = extracted.timestamps.slice(0, 6).map((ts, i) => `
    <tr>
      <td class="p-2">${i + 1}</td>
      <td class="p-2 font-mono font-bold">${ts}</td>
      <td class="p-2 font-bold text-orange-700">${extracted.temps[i]}</td>
      <td class="p-2 font-bold text-emerald-700">${extracted.rhs ? (extracted.rhs[i] ?? '-') : '-'}</td>
    </tr>
  `).join('') || `<tr><td colspan="4" class="p-4 text-red-600 font-bold">لم يتم العثور على قراءات صالحة بالأعمدة المختارة</td></tr>`;
}

async function applyLoggerMappingToTarget(applyToAllFiles) {
  const profile = getLoggerProfileFromModal();
  if (profile.dateCol === -1 && profile.timeCol === -1) {
    if (!confirm("لم تختر عمود التاريخ ولا عمود الوقت — سيتم ترقيم القراءات تلقائياً (Sample #1, #2...). هل تريد المتابعة؟")) return;
  }

  const keyStr = `${profile.sheetName}|${profile.headerIdx}|${profile.dateCol}|${profile.timeCol}|${profile.tempCol}|${profile.rhCol}`;
  companySavedLoggerProfiles = companySavedLoggerProfiles.filter(p =>
    `${p.sheetName}|${p.headerIdx}|${p.dateCol}|${p.timeCol}|${p.tempCol}|${p.rhCol}` !== keyStr
  );
  companySavedLoggerProfiles.unshift(profile);

  if (currentCompany) {
    try {
      await sb.from('app_settings').upsert({
        key: `logger_profiles_${currentCompany.id}`,
        value: JSON.stringify(companySavedLoggerProfiles),
        updated_at: new Date().toISOString()
      });
    } catch (e) {}
  }

  if (applyToAllFiles) {
    parseAllWorkbooksSmart(profile);
  } else {
    rawUploadedWorkbooks[modalTargetWbIndex].customProfile = profile;
    parseAllWorkbooksSmart(null);
  }
  closeLoggerMapperModal();
}

async function clearSavedLoggerProfiles() {
  companySavedLoggerProfiles = [];
  rawUploadedWorkbooks.forEach(item => item.customProfile = null);
  if (currentCompany) {
    try {
      await sb.from('app_settings').delete().eq('key', `logger_profiles_${currentCompany.id}`);
    } catch (e) {}
  }
  document.getElementById('savedProfilesCountBadge').textContent = `القوالب المحفوظة: 0`;
  parseAllWorkbooksSmart(null);
  alert("تم مسح القوالب المحفوظة والعودة للتعرف التلقائي.");
}

function renderMatchingUI() {
  const validRows = datasheetRows.filter(r => r.serial_number);
  let matched = 0, missing = 0;

  const tbody = document.getElementById('matchTableBody');
  tbody.innerHTML = '';

  validRows.forEach(r => {
    const f = uploadedFilesMap[r.serial_number];
    if (f) matched++; else missing++;
    const rowsCount = f ? f.timestamps.length : 0;
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td class="p-2 font-bold">${r.dl_code}</td>
      <td class="p-2 font-mono">${r.serial_number}</td>
      <td class="p-2 text-slate-600">${f ? f.fileName : '—'}</td>
      <td class="p-2 font-bold">${f ? rowsCount : '—'}</td>
      <td class="p-2 font-bold">${!f ? '<span class="text-red-600">✕ ناقص</span>' : rowsCount > 0 ? '<span class="text-emerald-600">✓ جاهز</span>' : '<span class="text-amber-600">⚠ 0 قراءات</span>'}</td>
      <td class="p-2">${f ? `<button onclick="openLoggerMapperModal(${f.wbIdx})" class="bg-slate-100 hover:bg-indigo-100 text-indigo-700 font-bold px-2 py-1 rounded">أعمدة</button>` : '—'}</td>
    `;
    tbody.appendChild(tr);
  });

  document.getElementById('matchSummaryCards').classList.remove('hidden');
  document.getElementById('cntMatched').textContent = matched;
  document.getElementById('cntMissing').textContent = missing;
  document.getElementById('cntUnmatched').textContent = unmatchedFiles.length;
  document.getElementById('proceedAnalysisBtn').classList.toggle('hidden', matched === 0);

  const missingSerials = validRows.filter(r => !uploadedFilesMap[r.serial_number]);
  const unBox = document.getElementById('unmatchedFilesBox');
  if (!unmatchedFiles.length) {
    unBox.innerHTML = `<p class="text-xs text-slate-400 text-center py-8">كل الملفات المرفوعة متطابقة بنجاح</p>`;
  } else {
    unBox.innerHTML = '';
    unmatchedFiles.forEach((uf, idx) => {
      const div = document.createElement('div');
      div.className = "flex items-center justify-between gap-2 bg-amber-50 p-2 rounded-lg border border-amber-200 text-xs";
      div.innerHTML = `
        <span class="font-bold truncate">${uf.fileName}</span>
        <div class="flex items-center gap-1">
          <select id="manual-link-${idx}" class="border rounded px-2 py-1 text-xs">
            ${missingSerials.map(ms => `<option value="${ms.serial_number}">${ms.dl_code} (${ms.serial_number})</option>`).join('')}
          </select>
          <button onclick="assignUnmatched(${idx})" class="bg-slate-800 text-white px-2.5 py-1 rounded font-bold">ربط</button>
        </div>
      `;
      unBox.appendChild(div);
    });
  }
}

function assignUnmatched(idx) {
  const sel = document.getElementById(`manual-link-${idx}`);
  if (!sel || !sel.value) return;
  const uf = unmatchedFiles.splice(idx, 1)[0];
  uploadedFilesMap[sel.value] = uf;
  renderMatchingUI();
}

// ==================== 5. التواريخ + الاستقرار الذكي (مع إصلاح الرقم العشري) + الحسابات ====================
function detectDayFirstFormat(timestamps) {
  let dmyVotes = 0, mdyVotes = 0;
  for (let i = 0; i < Math.min(timestamps.length, 200); i++) {
    const m = String(timestamps[i]).trim().match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2,4})/);
    if (!m) continue;
    const a = parseInt(m[1]), b = parseInt(m[2]);
    if (a > 12) dmyVotes++;
    if (b > 12) mdyVotes++;
  }
  if (mdyVotes > dmyVotes) return false;
  return true;
}

function parseTimestampToMs(tsStr, dayFirst = true) {
  if (!tsStr) return NaN;
  const s = String(tsStr).trim();

  let m = s.match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?)?/i);
  if (m) {
    let y = parseInt(m[1]), mo = parseInt(m[2]) - 1, d = parseInt(m[3]);
    let hh = m[4] ? parseInt(m[4]) : 0, mm = m[5] ? parseInt(m[5]) : 0, ss = m[6] ? parseInt(m[6]) : 0;
    if (m[7]) {
      const ap = m[7].toUpperCase();
      if (ap === 'PM' && hh < 12) hh += 12;
      if (ap === 'AM' && hh === 12) hh = 0;
    }
    return new Date(y, mo, d, hh, mm, ss).getTime();
  }

  m = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2,4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?)?/i);
  if (m) {
    let a = parseInt(m[1]), b = parseInt(m[2]), y = parseInt(m[3]);
    if (y < 100) y += 2000;
    let d = dayFirst ? a : b;
    let mo = (dayFirst ? b : a) - 1;
    let hh = m[4] ? parseInt(m[4]) : 0, mm = m[5] ? parseInt(m[5]) : 0, ss = m[6] ? parseInt(m[6]) : 0;
    if (m[7]) {
      const ap = m[7].toUpperCase();
      if (ap === 'PM' && hh < 12) hh += 12;
      if (ap === 'AM' && hh === 12) hh = 0;
    }
    return new Date(y, mo, d, hh, mm, ss).getTime();
  }

  return new Date(s.replace(/\//g, '-')).getTime();
}

function inferStepMilliseconds(timestamps) {
  if (timestamps.length < 2) return 15 * 60 * 1000;
  const dayFirst = detectDayFirstFormat(timestamps);
  const t1 = parseTimestampToMs(timestamps[0], dayFirst);
  const t2 = parseTimestampToMs(timestamps[1], dayFirst);
  const diff = t2 - t1;
  return (!isNaN(diff) && diff > 0 && diff <= 24 * 3600 * 1000) ? diff : 15 * 60 * 1000;
}

function formatDateObj(d) {
  return `${d.getFullYear()}/${String(d.getMonth() + 1).padStart(2, '0')}/${String(d.getDate()).padStart(2, '0')} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}:${String(d.getSeconds()).padStart(2, '0')}`;
}

function onStartDetectModeChange() {
  const mode = document.getElementById('startDetectModeSel').value;
  document.getElementById('smartDeltaWrap').classList.toggle('hidden', mode !== 'smart');
  document.getElementById('fixedBufferWrap').classList.toggle('hidden', mode !== 'fixed');
}

function showStartDetectBanner(type, htmlMsg) {
  const el = document.getElementById('startDetectStatusMsg');
  el.classList.remove('hidden');
  if (type === 'warn') {
    el.className = "text-xs font-bold px-3 py-2 rounded-lg border bg-amber-50 border-amber-300 text-amber-900";
  } else if (type === 'ok') {
    el.className = "text-xs font-bold px-3 py-2 rounded-lg border bg-emerald-50 border-emerald-300 text-emerald-900";
  } else {
    el.className = "text-xs font-bold px-3 py-2 rounded-lg border bg-blue-50 border-blue-200 text-blue-900";
  }
  el.innerHTML = htmlMsg;
}

function applySmartStartDetection(userTriggered = false) {
  if (!mergedData || !mergedData.timestamps.length) return;
  const tsArr = mergedData.timestamps;
  const dayFirst = detectDayFirstFormat(tsArr);
  const tsMsArr = tsArr.map(t => parseTimestampToMs(t, dayFirst));

  const distStr = getDistDateTimeString();
  let distIdx = 0;

  if (distStr) {
    const distMs = parseTimestampToMs(distStr, false);
    const firstValidMs = tsMsArr.find(v => !isNaN(v));
    const lastValidMs = [...tsMsArr].reverse().find(v => !isNaN(v));

    if (!isNaN(distMs) && !isNaN(firstValidMs) && !isNaN(lastValidMs)) {
      if (distMs < firstValidMs || distMs > lastValidMs) {
        showStartDetectBanner('warn',
          `⚠️ تنبيه: وقت انتهاء التوزيع المدخل (${distStr}) خارج نطاق تواريخ ملفات الداتا لوجر (من <strong>${tsArr[0]}</strong> إلى <strong>${tsArr[tsArr.length - 1]}</strong>). برجاء مراجعة التاريخ والوقت.`);
        if (userTriggered) return;
      } else {
        const foundIdx = tsMsArr.findIndex(v => !isNaN(v) && v >= distMs);
        distIdx = foundIdx !== -1 ? foundIdx : 0;
      }
    }
  } else {
    distIdx = 0;
  }

  const mode = document.getElementById('startDetectModeSel').value;
  let chosenStartIdx = distIdx;

  if (mode === 'fixed') {
    const bufferMins = parseInt(document.getElementById('fixedBufferMinsSel').value) || 30;
    const baseMs = tsMsArr[distIdx];
    if (!isNaN(baseMs)) {
      const targetMs = baseMs + bufferMins * 60 * 1000;
      const idxAfterBuf = tsMsArr.findIndex((v, i) => i >= distIdx && !isNaN(v) && v >= targetMs);
      chosenStartIdx = idxAfterBuf !== -1 ? idxAfterBuf : Math.min(distIdx + 2, tsArr.length - 2);
    } else {
      chosenStartIdx = Math.min(distIdx + 2, tsArr.length - 2);
    }
    showStartDetectBanner('ok',
      `✓ تم تحديد البداية بعد فترة استقرار ثابتة (${bufferMins} دقيقة) ${distStr ? `من وقت انتهاء التوزيع (${distStr})` : ''} ← صف البداية المقترح: <strong>#${chosenStartIdx + 1} (${tsArr[chosenStartIdx]})</strong>.`);
  } else {
    // إصلاح خطأ الفاصلة العشرية في JavaScript بتقريب الفرق والعتبة لـ 4 أرقام عشرية
    const rawThreshold = parseFloat(document.getElementById('smartDeltaInput').value) || 0.3;
    const threshold = Math.round(rawThreshold * 10000) / 10000;
    const loggers = mergedData.loggers;
    let foundStableIdx = -1;
    let bestFallbackIdx = Math.min(distIdx + 1, tsArr.length - 2);
    let bestFallbackMaxDelta = Infinity;

    const maxDeltaAt = (idx) => {
      let maxD = 0;
      for (const lg of loggers) {
        const cur = lg.temps[idx];
        const prev = lg.temps[idx - 1];
        if (cur === null || prev === null || isNaN(cur) || isNaN(prev)) continue;
        const d = Math.round(Math.abs(cur - prev) * 10000) / 10000;
        if (d > maxD) maxD = d;
      }
      return maxD;
    };

    const searchStart = Math.max(1, distIdx + 1);
    for (let i = searchStart; i < tsArr.length - 2; i++) {
      const d1 = maxDeltaAt(i);
      const d2 = maxDeltaAt(i + 1);
      const pairMax = Math.max(d1, d2);
      if (pairMax < bestFallbackMaxDelta) {
        bestFallbackMaxDelta = pairMax;
        bestFallbackIdx = i;
      }
      if (d1 <= threshold && d2 <= threshold) {
        foundStableIdx = i;
        break;
      }
    }

    if (foundStableIdx !== -1) {
      chosenStartIdx = foundStableIdx;
      showStartDetectBanner('ok',
        `✓ استقرت جميع الداتا لوجرز (${loggers.length} جهاز) بتغير ≤ ${threshold}°C لقراءتين متتاليتين ${distStr ? `بعد انتهاء التوزيع (${distStr})` : ''} ← تم تحديد صف البداية: <strong>#${chosenStartIdx + 1} (${tsArr[chosenStartIdx]})</strong>.`);
    } else {
      chosenStartIdx = bestFallbackIdx;
      showStartDetectBanner('warn',
        `⚠️ لم يتحقق شرط التغير ≤ ${threshold}°C لكل الأجهزة معاً (أقل تذبذب مشترك كان ${bestFallbackMaxDelta.toFixed(2)}°C) — تم اقتراح أقرب نقطة استقرار: <strong>#${chosenStartIdx + 1} (${tsArr[chosenStartIdx]})</strong>، ويمكنك تعديلها يدوياً.`);
    }
  }

  chosenStartIdx = Math.max(0, Math.min(chosenStartIdx, tsArr.length - 2));
  document.getElementById('startRowSelect').value = String(chosenStartIdx);
  onStartRowChanged();
}

function populateStartEndSelects() {
  const startSel = document.getElementById('startRowSelect');
  const endSel = document.getElementById('endRowSelect');
  startSel.innerHTML = '';
  endSel.innerHTML = '';

  mergedData.timestamps.forEach((ts, i) => {
    const optText = `#${i + 1} — ${ts}`;
    startSel.add(new Option(optText, i));
    endSel.add(new Option(optText, i));
  });
}

async function processAndGoToAnalysis() {
  const activeRows = datasheetRows.filter(r => r.serial_number && uploadedFilesMap[r.serial_number]);
  if (!activeRows.length) return alert("لا توجد ملفات مطابقة.");

  const emptyFiles = activeRows.filter(r => !uploadedFilesMap[r.serial_number].timestamps.length);
  if (emptyFiles.length) {
    alert(`تنبيه: لم يتمكن البرنامج من قراءة صفوف البيانات في ${emptyFiles.length} ملف (مثال: ${uploadedFilesMap[emptyFiles[0].serial_number].fileName}).\nسيتم فتح شاشة تحديد الأعمدة.`);
    openLoggerMapperModal(uploadedFilesMap[emptyFiles[0].serial_number].wbIdx);
    return;
  }

  const minLen = Math.min(...activeRows.map(r => uploadedFilesMap[r.serial_number].timestamps.length));
  if (minLen < 2) {
    return alert("عدد القراءات في الملفات أقل من قراءتين، تأكد من اختيار ورقة القراءات الصحيحة.");
  }

  const baseTimestamps = uploadedFilesMap[activeRows[0].serial_number].timestamps.slice(0, minLen);
  const hasRH = activeRows.some(r => uploadedFilesMap[r.serial_number].rhs && uploadedFilesMap[r.serial_number].rhs.length > 0);

  const loggers = activeRows.map(r => {
    const f = uploadedFilesMap[r.serial_number];
    const meta = masterDevices.find(d => d.serial_number === r.serial_number) || {
      device_name: 'TempRetrieverRH',
      device_description: 'Temperature and Humidity Recorder',
      device_id_label: 'RHTemp'
    };
    return {
      dl_code: r.dl_code, level: r.level, serial: r.serial_number, meta,
      temps: f.temps.slice(0, minLen), rhs: f.rhs ? f.rhs.slice(0, minLen) : null
    };
  });

  mergedData = { timestamps: baseTimestamps, loggers, hasRH };
  originalMergedData = null;
  isModifiedSheetActive = false;
  modifiedSheetFileName = '';
  document.getElementById('modifiedSheetBanner').classList.add('hidden');

  populateStartEndSelects();
  applySmartStartDetection(false);

  ['datasheet', 'upload', 'analysis'].forEach(t => {
    document.getElementById(`tab-${t}`).classList.toggle('hidden', t !== 'analysis');
    const btn = document.getElementById(`tabBtn-${t}`);
    btn.className = t === 'analysis'
      ? 'px-4 py-2 rounded-lg text-sm font-bold bg-blue-600'
      : 'px-4 py-2 rounded-lg text-sm font-bold bg-slate-700 hover:bg-slate-600';
  });

  applyCompanyPermissionsToProjectUI();

  if (!isLocalArchiveMode && !isAdminDemoMode) {
    saveStudyAnalysisToCloud(false);
  }
}

function onStartRowChanged() {
  const startIdx = parseInt(document.getElementById('startRowSelect').value) || 0;
  const stepMs = inferStepMilliseconds(mergedData.timestamps);
  const intervalsPerDay = Math.max(1, Math.round((24 * 3600 * 1000) / stepMs));
  const durationDays = currentProject?.duration_days || 7;
  const includeTests = document.getElementById('includeTestsCheck').checked;

  let targetEnd = Math.min(startIdx + (durationDays * intervalsPerDay), mergedData.timestamps.length - 1);
  if (includeTests && targetEnd > mergedData.timestamps.length - 7 && mergedData.timestamps.length > startIdx + 12) {
    const exact7d = startIdx + (durationDays * intervalsPerDay);
    if (exact7d >= mergedData.timestamps.length - 6) {
      targetEnd = Math.min(exact7d, mergedData.timestamps.length - 1);
    }
  }
  document.getElementById('endRowSelect').value = Math.max(targetEnd, startIdx + 1);
  recalculateStats();
}

function calcStdev(arr) {
  if (arr.length < 2) return 0;
  const avg = arr.reduce((a, b) => a + b, 0) / arr.length;
  const variance = arr.reduce((sum, v) => sum + Math.pow(v - avg, 2), 0) / (arr.length - 1);
  return Math.sqrt(variance);
}

// ==================== بناء السلسلة المصدرة (نظام الـ 6 صفوف بعد النهاية) ====================
function buildExportSeries() {
  const startIdx = parseInt(document.getElementById('startRowSelect').value) || 0;
  const endIdx = parseInt(document.getElementById('endRowSelect').value) || 0;
  const includeTests = document.getElementById('includeTestsCheck').checked;
  // عند تفعيل الاختبارات: 6 صفوف بعد النهاية (4 لبني + صف فاصل عادي + Cycle Complete بدون تلوين)
  // عند عدم تفعيل الاختبارات: يقف عند صف النهاية الأصفر مباشرة
  const desiredLastIdx = includeTests ? (endIdx + 6) : endIdx;

  const timestamps = [];
  const loggerTemps = mergedData.loggers.map(() => []);
  const loggerRhs = mergedData.loggers.map(lg => lg.rhs ? [] : null);

  const usePreCal = Boolean(window.prePostCalBridge && window.prePostCalBridge.isEnabled());
  const existingLimit = Math.min(desiredLastIdx, mergedData.timestamps.length - 1);
  for (let i = 0; i <= existingLimit; i++) {
    timestamps.push(mergedData.timestamps[i]);
    mergedData.loggers.forEach((lg, idx) => {
      const rawT = lg.temps[i];
      const finalT = (usePreCal && rawT !== null && rawT !== undefined && !isNaN(rawT))
        ? window.prePostCalBridge.applyTemp(rawT, idx, lg.serial)
        : rawT;
      loggerTemps[idx].push(finalT);

      if (loggerRhs[idx]) {
        const rawR = lg.rhs[i];
        const finalR = (usePreCal && rawR !== null && rawR !== undefined && !isNaN(rawR))
          ? window.prePostCalBridge.applyRh(rawR, idx, lg.serial)
          : rawR;
        loggerRhs[idx].push(finalR);
      }
    });
  }

  if (includeTests && desiredLastIdx > existingLimit) {
    const stepMs = inferStepMilliseconds(mergedData.timestamps);
    const dayFirst = detectDayFirstFormat(mergedData.timestamps);
    const lastMs = parseTimestampToMs(timestamps[timestamps.length - 1], dayFirst);
    const validDate = !isNaN(lastMs);

    for (let i = existingLimit + 1; i <= desiredLastIdx; i++) {
      const extraStep = i - existingLimit;
      const newTs = validDate
        ? formatDateObj(new Date(lastMs + extraStep * stepMs))
        : `${timestamps[timestamps.length - 1]} (+${extraStep})`;
      timestamps.push(newTs);
      mergedData.loggers.forEach((lg, idx) => {
        loggerTemps[idx].push(null);
        if (loggerRhs[idx]) loggerRhs[idx].push(null);
      });
    }
  }

  // تعريف أحداث الاختبارات ونهاية الدورة بالضبط كما في الملف التاني
  const testLabels = {};
  const testHighlights = {}; // 'lightblue' | 'none'
  const testTypes = {};
  if (includeTests) {
    testLabels[endIdx + 1] = 'Door Open';
    testHighlights[endIdx + 1] = 'lightblue';
    testTypes[endIdx + 1] = 'door_open';

    testLabels[endIdx + 2] = 'Door Close';
    testHighlights[endIdx + 2] = 'lightblue';
    testTypes[endIdx + 2] = 'door_close';

    // endIdx + 3: صف قراءة عادي فاصل بدون تلوين أو عنوان

    testLabels[endIdx + 4] = 'Power Cutoff';
    testHighlights[endIdx + 4] = 'lightblue';
    testTypes[endIdx + 4] = 'power_cutoff';

    testLabels[endIdx + 5] = 'Power Switchon';
    testHighlights[endIdx + 5] = 'lightblue';
    testTypes[endIdx + 5] = 'power_switchon';

    // الصف السادس والأخير: Cycle Complete عادي بدون تلوين
    testLabels[endIdx + 6] = 'Cycle Complete';
    testHighlights[endIdx + 6] = 'none';
    testTypes[endIdx + 6] = 'cycle_complete';
  }

  return { startIdx, endIdx, trimEndIdx: timestamps.length - 1, includeTests, timestamps, loggerTemps, loggerRhs, testLabels, testHighlights, testTypes };
}

function recalculateStats(preferredHotSerial = null, preferredColdSerial = null) {
  if (!mergedData) return;
  const startIdx = parseInt(document.getElementById('startRowSelect').value) || 0;
  const endIdx = parseInt(document.getElementById('endRowSelect').value) || 0;
  if (endIdx <= startIdx) return;

  const series = buildExportSeries();

  let allTemps = [];
  let allRhs = [];

  const loggerStats = mergedData.loggers.map((lg, idx) => {
    const tSource = series.loggerTemps[idx] || lg.temps;
    const tSlice = tSource.slice(startIdx, endIdx + 1).filter(v => v !== null && v !== undefined && !isNaN(v));
    allTemps.push(...tSlice);
    const tMin = tSlice.length ? Math.min(...tSlice) : 0;
    const tMax = tSlice.length ? Math.max(...tSlice) : 0;
    // معادلة الملف الأول: Mean = (Min + Max) / 2
    const tMean = (tMin + tMax) / 2;
    const tStdev = calcStdev(tSlice);

    let rMin = null, rMax = null, rMean = null, rStdev = null;
    const rSource = series.loggerRhs[idx] || lg.rhs;
    if (rSource) {
      const rSlice = rSource.slice(startIdx, endIdx + 1).filter(v => v !== null && v !== undefined && !isNaN(v));
      if (rSlice.length) {
        allRhs.push(...rSlice);
        rMin = Math.min(...rSlice);
        rMax = Math.max(...rSlice);
        rMean = (rMin + rMax) / 2;
        rStdev = calcStdev(rSlice);
      }
    }
    return { ...lg, tMin, tMax, tMean, tStdev, rMin, rMax, rMean, rStdev };
  });

  const overallTempAvg = allTemps.length ? (allTemps.reduce((a, b) => a + b, 0) / allTemps.length) : 0;
  const overallRhAvg = allRhs.length ? (allRhs.reduce((a, b) => a + b, 0) / allRhs.length) : null;

  // نظام الملف الأول: ترتيب حسب الـ Mean مع إمكانية التعديل اليدوي من القائمة
  const sortedHot = [...loggerStats].sort((a, b) => b.tMean - a.tMean);
  const sortedCold = [...loggerStats].sort((a, b) => a.tMean - b.tMean);

  currentStats = { ...series, loggerStats, overallTempAvg, overallRhAvg };

  document.getElementById('cardAvgTemp').textContent = `${overallTempAvg.toFixed(2)} °C`;
  document.getElementById('cardAvgRh').textContent = overallRhAvg !== null ? `${overallRhAvg.toFixed(2)} %` : 'غير متاح';

  const hotSel = document.getElementById('hotSpotSelect');
  const coldSel = document.getElementById('coldSpotSelect');
  const prevHot = preferredHotSerial || hotSel.value;
  const prevCold = preferredColdSerial || coldSel.value;

  hotSel.innerHTML = sortedHot.map((l, i) => `<option value="${l.serial}">${i < 3 ? '★ ' : ''}${l.dl_code} (${l.level}) — ${l.serial} [Mean: ${l.tMean.toFixed(1)}°C]</option>`).join('');
  coldSel.innerHTML = sortedCold.map((l, i) => `<option value="${l.serial}">${i < 3 ? '★ ' : ''}${l.dl_code} (${l.level}) — ${l.serial} [Mean: ${l.tMean.toFixed(1)}°C]</option>`).join('');

  if (prevHot && sortedHot.some(l => l.serial === prevHot)) hotSel.value = prevHot;
  if (prevCold && sortedCold.some(l => l.serial === prevCold)) coldSel.value = prevCold;

  const updateSpotDetails = () => {
    const h = loggerStats.find(l => l.serial === hotSel.value);
    const c = loggerStats.find(l => l.serial === coldSel.value);
    if (h) document.getElementById('hotSpotDetail').textContent = `Max: ${h.tMax.toFixed(1)}°C | Min: ${h.tMin.toFixed(1)}°C | Mean: ${h.tMean.toFixed(1)}°C`;
    if (c) document.getElementById('coldSpotDetail').textContent = `Min: ${c.tMin.toFixed(1)}°C | Max: ${c.tMax.toFixed(1)}°C | Mean: ${c.tMean.toFixed(1)}°C`;
  };
  hotSel.onchange = updateSpotDetails;
  coldSel.onchange = updateSpotDetails;
  updateSpotDetails();

  const sBody = document.getElementById('summaryTableBody');
  sBody.innerHTML = loggerStats.map(l => `
    <tr class="hover:bg-slate-50">
      <td class="p-2 font-bold">${l.dl_code}</td>
      <td class="p-2">${l.level}</td>
      <td class="p-2 font-mono font-bold">${l.serial}</td>
      <td class="p-2 bg-orange-50/40">${l.tMin.toFixed(1)}</td>
      <td class="p-2 bg-orange-50/40">${l.tMax.toFixed(1)}</td>
      <td class="p-2 bg-orange-50/40 font-bold">${l.tMean.toFixed(1)}</td>
      <td class="p-2 bg-orange-50/40">${l.tStdev.toFixed(1)}</td>
      <td class="p-2 bg-emerald-50/40">${l.rMin !== null ? l.rMin.toFixed(1) : '-'}</td>
      <td class="p-2 bg-emerald-50/40">${l.rMax !== null ? l.rMax.toFixed(1) : '-'}</td>
      <td class="p-2 bg-emerald-50/40 font-bold">${l.rMean !== null ? l.rMean.toFixed(1) : '-'}</td>
      <td class="p-2 bg-emerald-50/40">${l.rStdev !== null ? l.rStdev.toFixed(1) : '-'}</td>
    </tr>
  `).join('');

  renderPreviewTable();
}

function renderPreviewTable() {
  const { startIdx, endIdx, trimEndIdx, timestamps, loggerTemps, testLabels, testHighlights } = currentStats;
  const maxPreviewLoggers = Math.min(8, mergedData.loggers.length);
  const trimmedCount = Math.max(0, mergedData.timestamps.length - 1 - trimEndIdx);
  document.getElementById('previewRowsInfo').textContent = `إجمالي الصفوف المصدرة: ${trimEndIdx + 1} صف (تم قص ${trimmedCount} صف زائد)`;

  document.getElementById('previewHead').innerHTML = `
    <tr>
      <th class="p-2">#</th>
      <th class="p-2">التاريخ والوقت</th>
      <th class="p-2">علامة / اختبار</th>
      ${mergedData.loggers.slice(0, maxPreviewLoggers).map(l => `<th class="p-2">T ${l.dl_code}</th>`).join('')}
    </tr>
  `;

  const indicesToShow = new Set();
  for (let i = 0; i <= Math.min(startIdx + 5, trimEndIdx); i++) indicesToShow.add(i);
  for (let i = Math.max(0, endIdx - 3); i <= trimEndIdx; i++) indicesToShow.add(i);

  const sortedIndices = Array.from(indicesToShow).sort((a, b) => a - b);
  let html = '';
  let prev = -1;
  sortedIndices.forEach(i => {
    if (prev !== -1 && i > prev + 1) {
      html += `<tr class="bg-slate-100 text-slate-400"><td colspan="${3 + maxPreviewLoggers}" class="p-1.5">... (${i - prev - 1} صف في منتصف الدراسة) ...</td></tr>`;
    }
    const isYellow = (i === startIdx || i === endIdx);
    const label = i === startIdx ? 'Stabilization Start (أصفر)' : i === endIdx ? 'Stabilization End (أصفر)' : (testLabels[i] || '');
    let rowClass = '';
    if (isYellow) rowClass = 'yellow-row';
    else if (testHighlights[i] === 'lightblue') rowClass = 'test-row';
    else if (testHighlights[i] === 'none') rowClass = 'cycle-complete-row';

    html += `
      <tr class="${rowClass}">
        <td class="p-1.5">${i + 1}</td>
        <td class="p-1.5 font-mono">${timestamps[i]}</td>
        <td class="p-1.5">${label}</td>
        ${mergedData.loggers.slice(0, maxPreviewLoggers).map((_, idx) => {
          const v = loggerTemps[idx][i];
          return `<td class="p-1.5">${v !== null && v !== undefined ? v.toFixed(1) : '—'}</td>`;
        }).join('')}
      </tr>
    `;
    prev = i;
  });
  document.getElementById('previewBody').innerHTML = html;
}

// ==================== 5.5 إعادة رفع الشيت المجمّع المعدّل (RBAC Controlled) ====================
function handleReuploadModifiedClick() {
  const perms = getEffectivePermissions();
  if (!perms.reuploadExcel) {
    openLockedModal(
      'ميزة إعادة رفع الشيت المجمّع المعدّل مقفولة',
      'هذه الخاصية غير مفعّلة في باقة شركتك الحالية. برجاء التواصل مع الإدارة لتفعيلها.'
    );
    return;
  }
  document.getElementById('modifiedExcelInput').click();
}

async function handleModifiedConsolidatedUpload(event) {
  const file = event.target.files?.[0];
  if (!file) return;
  try {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array', cellDates: false });
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: '' });
    if (aoa.length < 4) throw new Error("الملف المرفوع فارغ أو لا يحتوي على بيانات كافية.");

    // اكتشاف نوع الشيت: (أ) شيت الملف الأول المجمع الاحترافي (6 صفوف هيدر) أو (ب) جدول مبسط
    let sampleHeaderRowIdx = -1;
    for (let r = 0; r < Math.min(12, aoa.length); r++) {
      const c0 = String(aoa[r]?.[0] || '').trim().toLowerCase();
      const c1 = String(aoa[r]?.[1] || '').trim().toLowerCase();
      if (c0.includes('sample') && c1.includes('date')) {
        sampleHeaderRowIdx = r;
        break;
      }
    }

    let parsedTimestamps = [];
    let parsedLoggers = [];
    let parsedHasRH = false;
    let detectedStartIdx = -1;
    let detectedEndIdx = -1;
    let detectedHasTests = false;

    if (sampleHeaderRowIdx >= 1) {
      // === الصيغة الاحترافية للملف الأول ===
      const nameRow = aoa[Math.max(0, sampleHeaderRowIdx - 5)] || [];
      const descRow = aoa[Math.max(0, sampleHeaderRowIdx - 4)] || [];
      const serialRow = aoa[Math.max(0, sampleHeaderRowIdx - 3)] || [];
      const idRow = aoa[Math.max(0, sampleHeaderRowIdx - 2)] || [];
      const codeRow = aoa[Math.max(0, sampleHeaderRowIdx - 1)] || [];
      const unitRow = aoa[sampleHeaderRowIdx] || [];

      const tempCols = [];
      const rhCols = [];
      for (let c = 2; c < Math.max(codeRow.length, unitRow.length); c++) {
        const uStr = String(unitRow[c] || '').trim().toLowerCase();
        const codeStr = String(codeRow[c] || '').trim();
        if (!uStr && !codeStr) continue;
        if (uStr.includes('rh') || uStr.includes('humid') || /^rh\b/i.test(codeStr)) {
          rhCols.push({ c, code: codeStr.replace(/^rh\s*/i, '').trim() || `DL-${rhCols.length + 1}`, serial: String(serialRow[c] || '').trim() });
        } else if (uStr.includes('temp') || uStr.includes('°c') || /^t\b/i.test(codeStr)) {
          tempCols.push({
            c,
            code: codeStr.replace(/^t\s*/i, '').trim() || `DL-${String(tempCols.length + 1).padStart(2, '0')}`,
            serial: String(serialRow[c] || '').trim() || `MOD-${tempCols.length + 1}`,
            meta: {
              device_name: String(nameRow[c] || 'TempRetrieverRH').trim(),
              device_description: String(descRow[c] || 'Temperature and Humidity Recorder').trim(),
              device_id_label: String(idRow[c] || 'RHTemp').trim()
            }
          });
        }
      }

      if (!tempCols.length) throw new Error("لم يتم العثور على أعمدة حرارة داخل الشيت المجمّع.");
      parsedHasRH = rhCols.length > 0;
      const noteColIdx = Math.max(...tempCols.map(x => x.c), ...(rhCols.length ? rhCols.map(x => x.c) : [0])) + 1;

      parsedLoggers = tempCols.map((tc, i) => {
        const existingLg = (mergedData?.loggers || []).find(l => l.serial === tc.serial || l.dl_code === tc.code);
        return {
          dl_code: tc.code,
          level: existingLg ? existingLg.level : '-',
          serial: tc.serial,
          meta: tc.meta,
          temps: [],
          rhs: parsedHasRH ? [] : null
        };
      });

      for (let r = sampleHeaderRowIdx + 1; r < aoa.length; r++) {
        const row = aoa[r] || [];
        const tsRaw = row[1];
        const tsStr = String(tsRaw || '').trim();
        // إيقاف القراءة عند الوصول لصفوف الإحصائيات (Min / Max / Serial Number)
        if (!tsStr || /^(min|max|mean|stdev|serial number)$/i.test(tsStr)) break;

        const formattedTs = typeof tsRaw === 'number' ? formatExcelTimestamp(tsRaw, null, parsedTimestamps.length + 1) : tsStr;
        const rowIndex = parsedTimestamps.length;
        parsedTimestamps.push(formattedTs);

        tempCols.forEach((tc, i) => {
          const v = parseNumericCell(row[tc.c]);
          parsedLoggers[i].temps.push(isNaN(v) ? null : v);
        });
        if (parsedHasRH) {
          tempCols.forEach((tc, i) => {
            const matchedRh = rhCols.find(rc => rc.serial && rc.serial === tc.serial) || rhCols[i];
            const v = matchedRh ? parseNumericCell(row[matchedRh.c]) : NaN;
            parsedLoggers[i].rhs.push(isNaN(v) ? null : v);
          });
        }

        const noteStr = String(row[noteColIdx] || '').trim().toLowerCase();
        if (noteStr.includes('door open')) {
          detectedHasTests = true;
          if (detectedEndIdx === -1 && rowIndex > 0) detectedEndIdx = rowIndex - 1;
        } else if (noteStr.includes('cycle complete') || noteStr.includes('power cutoff')) {
          detectedHasTests = true;
        }
      }
    } else {
      // === الصيغة المبسطة: Date, Time, Event, Ch1, Ch2... ===
      const headers = (aoa[0] || []).map(h => String(h || '').trim());
      const tempCols = [];
      const rhCols = [];
      for (let c = 3; c < headers.length; c++) {
        const h = headers[c];
        if (!h) continue;
        const cleanId = h.replace(/\s*\([^)]*\)/g, '').trim();
        if (h.toLowerCase().includes('rh') || h.includes('%')) {
          rhCols.push({ c, code: cleanId.replace(/^rh\s*/i, '').trim() });
        } else {
          tempCols.push({ c, code: cleanId.replace(/^t\s*/i, '').trim() });
        }
      }
      if (!tempCols.length) throw new Error("تنسيق ملف الإكسيل غير مدعوم.");
      parsedHasRH = rhCols.length > 0;
      parsedLoggers = tempCols.map((tc, i) => {
        const existingLg = (mergedData?.loggers || []).find(l => l.dl_code === tc.code);
        return {
          dl_code: tc.code,
          level: existingLg ? existingLg.level : '-',
          serial: existingLg ? existingLg.serial : tc.code,
          meta: existingLg ? existingLg.meta : { device_name: 'TempRetrieverRH', device_description: 'Temperature and Humidity Recorder', device_id_label: 'RHTemp' },
          temps: [],
          rhs: parsedHasRH ? [] : null
        };
      });

      for (let r = 1; r < aoa.length; r++) {
        const row = aoa[r] || [];
        if (!row[0] && !row[1]) continue;
        const ts = formatExcelTimestamp(row[0], row[1], parsedTimestamps.length + 1);
        const rowIdx = parsedTimestamps.length;
        parsedTimestamps.push(ts);

        const ev = String(row[2] || '').trim().toLowerCase();
        if (ev.includes('stabilization start')) detectedStartIdx = rowIdx;
        if (ev.includes('stabilization end')) detectedEndIdx = rowIdx;
        if (ev.includes('door open') || ev.includes('power cutoff') || ev.includes('cycle complete')) detectedHasTests = true;

        tempCols.forEach((tc, i) => {
          const v = parseNumericCell(row[tc.c]);
          parsedLoggers[i].temps.push(isNaN(v) ? null : v);
        });
        if (parsedHasRH) {
          tempCols.forEach((tc, i) => {
            const rc = rhCols[i];
            const v = rc ? parseNumericCell(row[rc.c]) : NaN;
            parsedLoggers[i].rhs.push(isNaN(v) ? null : v);
          });
        }
      }
    }

    if (parsedTimestamps.length < 2) throw new Error("لم يتم استخراج قراءات صالحة من الملف المعدّل.");

    // الاحتفاظ بالنسخة الأصلية للرجوع إليها في أي وقت
    if (!isModifiedSheetActive && mergedData) {
      originalMergedData = JSON.parse(JSON.stringify(mergedData));
    }

    const prevStart = parseInt(document.getElementById('startRowSelect').value) || 0;
    const prevEnd = parseInt(document.getElementById('endRowSelect').value) || (parsedTimestamps.length - 1);

    mergedData = { timestamps: parsedTimestamps, loggers: parsedLoggers, hasRH: parsedHasRH };
    isModifiedSheetActive = true;
    modifiedSheetFileName = file.name;

    document.getElementById('modifiedSheetMeta').textContent = `(${file.name} — ${parsedTimestamps.length} صف)`;
    document.getElementById('modifiedSheetBanner').classList.remove('hidden');

    populateStartEndSelects();
    if (detectedHasTests) document.getElementById('includeTestsCheck').checked = true;

    const finalStart = detectedStartIdx >= 0 ? detectedStartIdx : Math.min(prevStart, parsedTimestamps.length - 2);
    const finalEnd = detectedEndIdx > finalStart
      ? Math.min(detectedEndIdx, parsedTimestamps.length - 1)
      : Math.min(Math.max(prevEnd, finalStart + 1), parsedTimestamps.length - 1);

    document.getElementById('startRowSelect').value = String(finalStart);
    document.getElementById('endRowSelect').value = String(finalEnd);
    recalculateStats();

    alert(`تم اعتماد الشيت المجمّع المعدّل (${file.name}) بنجاح — سيُبنى عليه الإكسيل وتقرير الـ PDF!`);
  } catch (err) {
    alert("تعذر قراءة الشيت المجمّع المعدّل: " + err.message);
  } finally {
    event.target.value = '';
  }
}

function revertToOriginalLoggers() {
  if (!originalMergedData) {
    return alert("لا توجد بيانات أصلية مخزنة في هذه الجلسة للرجوع إليها.");
  }
  mergedData = JSON.parse(JSON.stringify(originalMergedData));
  originalMergedData = null;
  isModifiedSheetActive = false;
  modifiedSheetFileName = '';
  document.getElementById('modifiedSheetBanner').classList.add('hidden');
  populateStartEndSelects();
  applySmartStartDetection(false);
}

// ==================== 5.6 الحفظ السحابي المضغوط + الأرشيف المحلي (.tvpro) ====================
function buildCurrentStudyPayload() {
  return {
    version: 3,
    exportedAt: new Date().toISOString(),
    project: {
      id: currentProject.id,
      project_name: currentProject.project_name,
      client_name: currentProject.client_name,
      study_type: currentProject.study_type,
      duration_days: currentProject.duration_days,
      distribution_end_time: getDistDateTimeString(),
      created_at: currentProject.created_at
    },
    datasheetRows,
    mergedData,
    originalMergedData,
    isModifiedSheetActive,
    modifiedSheetFileName,
    settings: {
      distEnd: getDistDateTimeString(),
      startMode: document.getElementById('startDetectModeSel').value,
      deltaThreshold: parseFloat(document.getElementById('smartDeltaInput').value) || 0.3,
      bufferMins: parseInt(document.getElementById('fixedBufferMinsSel').value) || 30,
      startIdx: parseInt(document.getElementById('startRowSelect').value) || 0,
      endIdx: parseInt(document.getElementById('endRowSelect').value) || 0,
      includeTests: document.getElementById('includeTestsCheck').checked,
      hotSerial: document.getElementById('hotSpotSelect').value,
      coldSerial: document.getElementById('coldSpotSelect').value
    }
  };
}

async function saveStudyAnalysisToCloud(showAlert = true) {
  if (!mergedData || !currentProject || isLocalArchiveMode || isAdminDemoMode) return;
  try {
    const payload = buildCurrentStudyPayload();
    const encoded = await compressJsonToBase64(payload);
    const sizeBytes = encoded.length;

    const { error } = await sb.from('app_settings').upsert({
      key: `study_data_${currentProject.id}`,
      value: encoded,
      updated_at: new Date().toISOString()
    });
    if (error) throw error;

    const existingMeta = companyStudyIndex[currentProject.id] || {};
    const st = normalizeProjectStatus(currentProject);
    const now = new Date();
    const completedAt = st === 'completed' ? (existingMeta.completedAt || now.toISOString()) : null;
    const expiresAt = completedAt ? new Date(new Date(completedAt).getTime() + RETENTION_DAYS * 24 * 3600 * 1000).toISOString() : null;

    companyStudyIndex[currentProject.id] = {
      savedAt: now.toISOString(),
      completedAt,
      expiresAt,
      sizeBytes,
      archived: false
    };
    await saveStudyIndexToCloud();

    const distTime = getDistDateTimeString();
    await sb.from('projects').update({ distribution_end_time: distTime }).eq('id', currentProject.id);

    if (showAlert) {
      alert(`تم حفظ نتائج الدراسة مضغوطة على السحابة بنجاح (${formatBytes(sizeBytes)}) — جاهزة للمراجعة والتعديل من أي جهاز!`);
    }
  } catch (err) {
    if (showAlert) alert("تعذر الحفظ على السحابة: " + err.message);
  }
}

async function saveBlobWithLocationPicker(blob, suggestedName) {
  if (typeof window.showSaveFilePicker === 'function') {
    try {
      const handle = await window.showSaveFilePicker({
        suggestedName,
        types: [{
          description: 'Thermal Validation Pro Archive',
          accept: { 'application/octet-stream': ['.tvpro'] }
        }]
      });
      const writable = await handle.createWritable();
      await writable.write(blob);
      await writable.close();
      return true;
    } catch (e) {
      if (e.name === 'AbortError') return false;
    }
  }
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = suggestedName;
  a.click();
  URL.revokeObjectURL(url);
  return true;
}

async function exportCurrentProjectAsTvpro() {
  if (!mergedData || !currentProject) return alert("لا توجد بيانات تحليل لحفظها كأرشيف.");
  const payload = buildCurrentStudyPayload();
  const encoded = await compressJsonToBase64(payload);
  const blob = new Blob([encoded], { type: 'application/octet-stream' });
  const safeName = `${currentProject.project_name.replace(/[\\/:*?"<>|]/g, '_')}.tvpro`;
  const saved = await saveBlobWithLocationPicker(blob, safeName);
  if (saved) alert(`تم حفظ ملف الأرشيف (${safeName}) بنجاح!`);
}

async function downloadProjectArchiveFromCard(projectId) {
  try {
    const proj = dashboardProjectsList.find(p => p.id === projectId);
    const { data: savedRow } = await sb.from('app_settings').select('value').eq('key', `study_data_${projectId}`).maybeSingle();
    if (!savedRow || !savedRow.value) {
      return alert("لا توجد بيانات تحليل محفوظة لهذا المشروع على السحابة.");
    }
    const blob = new Blob([savedRow.value], { type: 'application/octet-stream' });
    const safeName = `${(proj?.project_name || 'Study').replace(/[\\/:*?"<>|]/g, '_')}.tvpro`;
    const saved = await saveBlobWithLocationPicker(blob, safeName);
    if (saved) alert(`تم حفظ ملف الأرشيف (${safeName}) بنجاح!`);
  } catch (err) {
    alert("حدث خطأ أثناء تنزيل الأرشيف: " + err.message);
  }
}

async function handleOpenTvproArchive(e) {
  const file = e.target.files[0];
  if (!file) return;
  try {
    const text = await file.text();
    const payload = await decompressBase64ToJson(text.trim());
    if (!payload || !payload.project || !payload.mergedData) {
      throw new Error("ملف الأرشيف غير صالح أو تالف.");
    }
    openProject(payload.project, true, payload);
  } catch (err) {
    alert("تعذر فتح ملف الأرشيف: " + err.message);
  } finally {
    e.target.value = '';
  }
}

// ==================== 6. تصدير الشيت المجمع (ستايل ومعادلات الملف الأول + 6 صفوف الاختبارات) ====================
async function exportMasterExcel() {
  if (!currentStats) return;
  const { startIdx, endIdx, trimEndIdx, timestamps, loggerTemps, loggerRhs, testLabels, testHighlights, loggerStats } = currentStats;
  const n = loggerStats.length;
  const hasRH = mergedData.hasRH;

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');

  ws.getCell('A1').value = 'Device Name:';
  ws.getCell('A2').value = 'Device Description:';
  ws.getCell('A3').value = 'Serial Number:';
  ws.getCell('A4').value = 'Device ID:';
  ws.getCell('A5').value = 'C';
  ws.getCell('A6').value = 'Sample Number';
  ws.getCell('B6').value = 'Date and Time (UTC+02:00)';

  loggerStats.forEach((lg, i) => {
    const col = 3 + i;
    ws.getCell(1, col).value = lg.meta.device_name;
    ws.getCell(2, col).value = lg.meta.device_description;
    ws.getCell(3, col).value = lg.serial;
    ws.getCell(4, col).value = lg.meta.device_id_label;
    ws.getCell(5, col).value = `T ${lg.dl_code}`;
    ws.getCell(6, col).value = 'Temperature (°C)';
  });

  const rhStartCol = 3 + n;
  if (hasRH) {
    loggerStats.forEach((lg, i) => {
      const col = rhStartCol + i;
      ws.getCell(1, col).value = lg.meta.device_name;
      ws.getCell(2, col).value = lg.meta.device_description;
      ws.getCell(3, col).value = lg.serial;
      ws.getCell(4, col).value = lg.meta.device_id_label;
      ws.getCell(5, col).value = `RH ${lg.dl_code}`;
      ws.getCell(6, col).value = 'Humidity (%RH)';
    });
  }

  for (let r = 1; r <= 6; r++) {
    const row = ws.getRow(r);
    row.font = { name: 'Calibri', size: 11, bold: (r === 1 || r === 3 || r === 5 || r === 6) };
    if (r === 6) {
      row.eachCell(c => { c.border = { bottom: { style: 'medium' } }; c.alignment = { horizontal: 'center' }; });
    }
  }

  const firstDataExcelRow = 7;
  const excelStartRow = firstDataExcelRow + startIdx;
  const excelEndRow = firstDataExcelRow + endIdx;
  const lastDataExcelRow = firstDataExcelRow + trimEndIdx;
  const noteCol = hasRH ? (rhStartCol + n) : (3 + n);

  for (let i = 0; i <= trimEndIdx; i++) {
    const excelRow = firstDataExcelRow + i;
    const rowObj = ws.getRow(excelRow);
    rowObj.getCell(1).value = i + 1;
    rowObj.getCell(2).value = timestamps[i];

    loggerStats.forEach((lg, idx) => {
      const tVal = loggerTemps[idx][i];
      if (tVal !== null && tVal !== undefined) {
        const cT = rowObj.getCell(3 + idx);
        cT.value = tVal;
        cT.numFmt = '0.0';
      }

      if (hasRH && loggerRhs[idx]) {
        const rVal = loggerRhs[idx][i];
        if (rVal !== null && rVal !== undefined) {
          const cR = rowObj.getCell(rhStartCol + idx);
          cR.value = rVal;
          cR.numFmt = '0.0';
        }
      }
    });

    // تلوين صف البداية والنهاية بالكامل باللون الأصفر
    if (i === startIdx || i === endIdx) {
      for (let c = 1; c <= noteCol; c++) {
        const cell = rowObj.getCell(c);
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
        if (c <= 2) cell.font = { name: 'Calibri', size: 11, bold: true };
      }
    }

    // صفوف الاختبارات ونهاية الدورة: 4 صفوف لبني + Cycle Complete بدون تلوين
    if (testLabels[i]) {
      rowObj.getCell(noteCol).value = testLabels[i];
      if (testHighlights[i] === 'lightblue') {
        for (let c = 1; c <= noteCol; c++) {
          const cell = rowObj.getCell(c);
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFBAE6FD' } };
          cell.font = { name: 'Calibri', size: 11, bold: (c <= 2 || c === noteCol), color: { argb: 'FF0C4A6E' } };
        }
      } else {
        // Cycle Complete: صف عادي بدون تلوين
        rowObj.getCell(1).font = { name: 'Calibri', size: 11, bold: true };
        rowObj.getCell(2).font = { name: 'Calibri', size: 11, bold: true };
        rowObj.getCell(noteCol).font = { name: 'Calibri', size: 11, bold: true };
      }
    }
  }

  const lastTempLetter = colToLetter(2 + n);
  ws.addConditionalFormatting({
    ref: `C${firstDataExcelRow}:${lastTempLetter}${excelEndRow}`,
    rules: [{
      type: 'colorScale',
      cfvo: [{ type: 'min' }, { type: 'percentile', value: 50 }, { type: 'max' }],
      color: [{ argb: 'FFFFEB9C' }, { argb: 'FFF4B084' }, { argb: 'FFE06666' }]
    }]
  });

  if (hasRH) {
    const firstRhLetter = colToLetter(rhStartCol);
    const lastRhLetter = colToLetter(rhStartCol + n - 1);
    ws.addConditionalFormatting({
      ref: `${firstRhLetter}${firstDataExcelRow}:${lastRhLetter}${excelEndRow}`,
      rules: [{
        type: 'colorScale',
        cfvo: [{ type: 'min' }, { type: 'percentile', value: 50 }, { type: 'max' }],
        color: [{ argb: 'FFE2EFDA' }, { argb: 'FFA9D08E' }, { argb: 'FF70AD47' }]
      }]
    });
  }

  const statStartRow = lastDataExcelRow + 3;
  const rMin = statStartRow, rMax = statStartRow + 1, rMean = statStartRow + 2, rStdev = statStartRow + 3;

  ws.getCell(rMin, 2).value = 'Min';
  ws.getCell(rMax, 2).value = 'Max';
  ws.getCell(rMean, 2).value = 'Mean';
  ws.getCell(rStdev, 2).value = 'Stdev';
  [rMin, rMax, rMean, rStdev].forEach(r => ws.getCell(r, 2).font = { bold: true });

  const totalDataCols = hasRH ? (n * 2) : n;
  for (let i = 0; i < totalDataCols; i++) {
    const colIdx = 3 + i;
    const colL = colToLetter(colIdx);
    const range = `${colL}${excelStartRow}:${colL}${excelEndRow}`;

    ws.getCell(rMin, colIdx).value = { formula: `MIN(${range})` };
    ws.getCell(rMax, colIdx).value = { formula: `MAX(${range})` };
    ws.getCell(rMean, colIdx).value = { formula: `(${colL}${rMin}+${colL}${rMax})/2` };
    ws.getCell(rStdev, colIdx).value = { formula: `STDEV(${range})` };

    [rMin, rMax, rMean, rStdev].forEach(r => { ws.getCell(r, colIdx).numFmt = '0.0'; });
  }

  const vertHeaderRow = rStdev + 4;
  ws.getCell(vertHeaderRow, 2).value = 'Serial Number';
  ws.getCell(vertHeaderRow, 3).value = 'Min';
  ws.getCell(vertHeaderRow, 4).value = 'Max';
  ws.getCell(vertHeaderRow, 5).value = 'Mean';
  ws.getCell(vertHeaderRow, 6).value = 'Stdev';
  if (hasRH) {
    ws.getCell(vertHeaderRow, 7).value = 'RH Min';
    ws.getCell(vertHeaderRow, 8).value = 'RH Max';
    ws.getCell(vertHeaderRow, 9).value = 'RH Mean';
    ws.getCell(vertHeaderRow, 10).value = 'RH Stdev';
  }
  ws.getRow(vertHeaderRow).font = { bold: true };

  loggerStats.forEach((lg, i) => {
    const r = vertHeaderRow + 1 + i;
    const tColL = colToLetter(3 + i);
    ws.getCell(r, 2).value = lg.serial;
    ws.getCell(r, 3).value = { formula: `${tColL}${rMin}` };
    ws.getCell(r, 4).value = { formula: `${tColL}${rMax}` };
    ws.getCell(r, 5).value = { formula: `${tColL}${rMean}` };
    ws.getCell(r, 6).value = { formula: `${tColL}${rStdev}` };
    [3, 4, 5, 6].forEach(c => ws.getCell(r, c).numFmt = '0.0');

    if (hasRH) {
      const rhColL = colToLetter(rhStartCol + i);
      ws.getCell(r, 7).value = { formula: `${rhColL}${rMin}` };
      ws.getCell(r, 8).value = { formula: `${rhColL}${rMax}` };
      ws.getCell(r, 9).value = { formula: `${rhColL}${rMean}` };
      ws.getCell(r, 10).value = { formula: `${rhColL}${rStdev}` };
      [7, 8, 9, 10].forEach(c => ws.getCell(r, c).numFmt = '0.0');
    }
  });

  const boxStartRow = vertHeaderRow + 1;
  const boxCol = hasRH ? 12 : 8;
  ws.getCell(vertHeaderRow, boxCol).value = 'Study Summary';
  ws.getCell(vertHeaderRow, boxCol).font = { bold: true };

  ws.getCell(boxStartRow, boxCol).value = 'Overall Temp Average (°C)';
  ws.getCell(boxStartRow, boxCol + 1).value = { formula: `AVERAGE(C${excelStartRow}:${lastTempLetter}${excelEndRow})` };
  ws.getCell(boxStartRow, boxCol + 1).numFmt = '0.00';

  if (hasRH) {
    const firstRhLetter = colToLetter(rhStartCol);
    const lastRhLetter = colToLetter(rhStartCol + n - 1);
    ws.getCell(boxStartRow + 1, boxCol).value = 'Overall RH Average (%RH)';
    ws.getCell(boxStartRow + 1, boxCol + 1).value = { formula: `AVERAGE(${firstRhLetter}${excelStartRow}:${lastRhLetter}${excelEndRow})` };
    ws.getCell(boxStartRow + 1, boxCol + 1).numFmt = '0.00';
  }

  const hotSerial = document.getElementById('hotSpotSelect').value;
  const coldSerial = document.getElementById('coldSpotSelect').value;
  const hotLg = loggerStats.find(l => l.serial === hotSerial);
  const coldLg = loggerStats.find(l => l.serial === coldSerial);

  ws.getCell(boxStartRow + 2, boxCol).value = 'Hot Spot';
  ws.getCell(boxStartRow + 2, boxCol + 1).value = hotLg ? `${hotLg.dl_code} (${hotLg.level}) - ${hotLg.serial}` : '-';

  ws.getCell(boxStartRow + 3, boxCol).value = 'Cold Spot';
  ws.getCell(boxStartRow + 3, boxCol + 1).value = coldLg ? `${coldLg.dl_code} (${coldLg.level}) - ${coldLg.serial}` : '-';

  for (let rr = boxStartRow; rr <= boxStartRow + 3; rr++) {
    ws.getCell(rr, boxCol).font = { bold: true };
  }

  ws.getColumn(1).width = 16;
  ws.getColumn(2).width = 24;
  ws.getColumn(noteCol).width = 18;
  ws.getColumn(boxCol).width = 26;
  ws.getColumn(boxCol + 1).width = 28;

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${currentProject.project_name.replace(/[\\/:*?"<>|]/g, '_')}_Master_Sheet.xlsx`;
  a.click();
  URL.revokeObjectURL(url);
}

// ==================== 7. دراسة Falcon Warehouse التجريبية (للأدمن فقط) ====================
function loadFalconSampleStudyForAdmin() {
  if (!isAdminSession) return;
  isAdminDemoMode = true;
  isLocalArchiveMode = false;

  currentProject = {
    id: 'demo_falcon',
    project_name: '7 Days Full Cycle Winter Heat study Main Warehouse',
    client_name: 'Falcon Warehouse',
    study_type: 'مخزن (7 أيام)',
    duration_days: 7,
    distribution_end_time: '2026/01/22 12:00:03',
    status: 'working',
    created_at: new Date().toISOString()
  };

  const levels = ['High', 'Mid', 'Low'];
  datasheetRows = [];
  for (let i = 1; i <= 15; i++) {
    const num = String(i).padStart(2, '0');
    datasheetRows.push({
      point_order: i,
      dl_code: `DL-${num}`,
      level: levels[(i - 1) % 3],
      serial_number: `C2415766${num}`
    });
  }

  // 683 قراءة كل 15 دقيقة: 4 صفوف قبل الاستقرار + 672 صف (7 أيام كاملة) + 6 صفوف اختبارات ونهاية دورة
  const startMs = new Date(2026, 0, 22, 12, 0, 3).getTime();
  const totalSteps = 683;
  const timestamps = [];
  const loggers = datasheetRows.map(r => ({
    dl_code: r.dl_code,
    level: r.level,
    serial: r.serial_number,
    meta: {
      device_name: 'TempRetrieverRH',
      device_description: 'Temperature and Humidity Recorder',
      device_id_label: 'RHTemp'
    },
    temps: [],
    rhs: []
  }));

  for (let s = 0; s < totalSteps; s++) {
    const dt = new Date(startMs + s * 15 * 60 * 1000);
    timestamps.push(formatDateObj(dt));
    const dayFloat = s / 96;
    // هبوط حراري تدريجي في أول 4 قراءات قبل الاستقرار
    const initialRamp = s < 4 ? (4 - s) * 0.65 : 0;
    const testBump = s >= 677 ? (s - 676) * 0.25 : 0;

    loggers.forEach((lg, c) => {
      const base = 17.3 + (c % 5) * 0.22 + Math.sin(dayFloat * Math.PI * 2 - 1.2) * 0.55;
      const noise = Math.sin(s * 0.22 + c) * 0.08;
      lg.temps.push(Number((base + noise + initialRamp + testBump).toFixed(1)));

      const wave1 = Math.sin(dayFloat * Math.PI * 1.6 + 0.4) * 9.5;
      const wave2 = Math.cos(dayFloat * Math.PI * 3.1) * 4.2;
      const baseRh = 48.5 + wave1 + wave2 + (c % 6) * 0.45 + Math.sin(s * 0.2 + c) * 0.5;
      lg.rhs.push(Number(Math.max(28, Math.min(68, baseRh)).toFixed(1)));
    });
  }

  mergedData = { timestamps, loggers, hasRH: true };
  originalMergedData = null;
  isModifiedSheetActive = false;
  modifiedSheetFileName = '';

  document.getElementById('adminView').classList.add('hidden');
  document.getElementById('dashboardView').classList.add('hidden');
  document.getElementById('projectView').classList.remove('hidden');
  document.getElementById('modifiedSheetBanner').classList.add('hidden');

  resetPreCalBridgeUI();
  document.getElementById('projTitleHeader').textContent = currentProject.project_name;
  document.getElementById('projMetaHeader').textContent = `العميل: ${currentProject.client_name} | ${currentProject.study_type} (15 لوجر تجريبي)`;
  setDistPickersFromString(currentProject.distribution_end_time);
  document.getElementById('includeTestsCheck').checked = true;
  document.getElementById('saveDatasheetBtn').classList.add('hidden');
  document.getElementById('saveCloudStudyBtn').classList.add('hidden');

  const cloudBanner = document.getElementById('projectCloudStateBanner');
  cloudBanner.className = "p-3.5 rounded-xl border bg-sky-50 border-sky-300 text-sky-950 text-xs font-bold flex flex-wrap items-center justify-between gap-2";
  cloudBanner.innerHTML = `<span>🧪 وضع التجربة للأدمن (Falcon Warehouse — 15 داتا لوجر / 7 أيام) — جميع مميزات الـ PDF وإعادة الرفع و Y-Axis مفتوحة للتجربة.</span>`;
  cloudBanner.classList.remove('hidden');

  updateProjectHeaderStatusUI();
  applyCompanyPermissionsToProjectUI();
  renderDatasheetTable();
  populateStartEndSelects();
  applySmartStartDetection(false);

  ['datasheet', 'upload', 'analysis'].forEach(t => {
    document.getElementById(`tab-${t}`).classList.toggle('hidden', t !== 'analysis');
    const btn = document.getElementById(`tabBtn-${t}`);
    btn.className = t === 'analysis'
      ? 'px-4 py-2 rounded-lg text-sm font-bold bg-blue-600'
      : 'px-4 py-2 rounded-lg text-sm font-bold bg-slate-700 hover:bg-slate-600';
  });
}


// ==================== 8. جسر تصحيح المعايرة الفعلي (Pre-Cal Linear Bridge) ====================
function resetPreCalBridgeUI() {
  const chk = document.getElementById('applyPreCalCheck');
  const controls = document.getElementById('preCalBridgeControls');
  const serialTools = document.getElementById('preCalSerialTools');
  const modeSel = document.getElementById('preCalModeSelect');
  if (chk) chk.checked = false;
  if (controls) controls.classList.add('hidden');
  if (serialTools) serialTools.classList.add('hidden');
  if (modeSel) modeSel.value = 'channel';
  if (window.prePostCalBridge) window.prePostCalBridge.setConfig(false, 'channel');
}

function onPreCalBridgeChange() {
  const chk = document.getElementById('applyPreCalCheck');
  const modeSel = document.getElementById('preCalModeSelect');
  const controls = document.getElementById('preCalBridgeControls');
  const serialTools = document.getElementById('preCalSerialTools');
  const openTblBtn = document.getElementById('preCalOpenTableBtn');
  const badge = document.getElementById('preCalActiveStatusBadge');
  const cntBadge = document.getElementById('preCalSerialCountBadge');

  const enabled = Boolean(chk && chk.checked);
  const mode = modeSel ? modeSel.value : 'channel';

  if (controls) controls.classList.toggle('hidden', !enabled);
  if (serialTools) serialTools.classList.toggle('hidden', mode !== 'serial');
  if (openTblBtn) openTblBtn.classList.toggle('hidden', mode !== 'channel');

  if (enabled && mode === 'channel' && typeof prePostState !== 'undefined' && mergedData?.loggers?.length) {
    if (!prePostState.template && typeof mergePrePostTemplateWithDefaults === 'function') {
      prePostState.template = mergePrePostTemplateWithDefaults(null);
    }
    if (prePostState.tempChannels.length !== mergedData.loggers.length && typeof buildPrePostChannelsFromStudy === 'function') {
      buildPrePostChannelsFromStudy(mergedData.loggers.map(l => ({ dl_code: l.dl_code, serial: l.serial })), true);
    }
  }

  if (window.prePostCalBridge) {
    window.prePostCalBridge.setConfig(enabled, mode);
    const sc = window.prePostCalBridge.getSerialCalCount();
    if (cntBadge) cntBadge.textContent = `${sc} جهاز محمّل`;
    if (badge) {
      if (mode === 'serial' && sc === 0) {
        badge.textContent = '⚠ ارفع شيت السيريالات';
        badge.className = 'bg-amber-100 text-amber-800 font-extrabold px-2.5 py-0.5 rounded-full';
      } else {
        badge.textContent = mode === 'serial' ? '✓ تصحيح بالسيريال مفعّل' : '✓ تصحيح بالقناة مفعّل';
        badge.className = 'bg-emerald-100 text-emerald-800 font-extrabold px-2.5 py-0.5 rounded-full';
      }
    }
  }

  if (mergedData) recalculateStats();
}

function recalculateCurrentStudyWithPreCal() {
  onPreCalBridgeChange();
}

function downloadSerialPreCalTemplate() {
  const sourceList = (mergedData?.loggers?.length)
    ? mergedData.loggers.map(l => l.serial)
    : (masterDevices?.length ? masterDevices.map(d => d.serial_number) : ['C241576601', 'C241576602', 'C241576603']);

  const rows = sourceList.map((serial) => ({
    Serial: serial,
    t_low_ref: 10.10,
    t_low_meas: 10.0,
    t_high_ref: 40.10,
    t_high_meas: 40.1,
    rh_low_ref: 40.00,
    rh_low_meas: 40.5,
    rh_high_ref: 80.50,
    rh_high_meas: 81.2
  }));

  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'PreCal_Serials');
  XLSX.writeFile(wb, 'Serial_PreCal_Template.xlsx');
}

// تحديث الحسابات تلقائياً عند إغلاق استوديو Pre & Post إذا كان التصحيح مفعّلاً
window.addEventListener('load', () => {
  if (typeof window.closePrePostStudio === 'function') {
    const origClose = window.closePrePostStudio;
    window.closePrePostStudio = function() {
      origClose();
      if (window.prePostCalBridge && window.prePostCalBridge.isEnabled() && mergedData) {
        recalculateStats();
      }
    };
  }
});
