/**
 * MAIO Office — KPI Mẫu 2
 * - Kỳ Tháng: Cán bộ Ban + Chỉ huy trưởng (Phiếu KPI cá nhân + Tổng hợp bộ phận)
 * - Kỳ Tuần: Chỉ huy trưởng (Phiếu KPI cá nhân + Tổng hợp bộ phận)
 * - Hỗ trợ nhập file KPI thô (.xlsx) chỉ gồm Mục I, II, III để gán vào cán bộ đang chọn
 * - Hỗ trợ xuất Excel (.xlsx) và Xuất PDF kèm Thành phần ký + Sticky Note giống KPI Mẫu 1
 */

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function pad2(n) {
  return String(n).padStart(2, '0');
}

function todayIso() {
  const d = new Date();
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

function currentMonthIso() {
  return todayIso().slice(0, 7);
}

function getDaysInMonth(ym) {
  const [y, m] = String(ym || currentMonthIso()).split('-').map(Number);
  if (!y || !m) return 30;
  return new Date(y, m, 0).getDate();
}

function fmtDateVN(iso) {
  if (!iso) return '';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : String(iso);
}

function formatExcelDateVN(val) {
  if (val == null || val === '') return '';
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return `${pad2(val.getDate())}/${pad2(val.getMonth() + 1)}/${val.getFullYear()}`;
  }
  const s = String(val).trim();
  if (!s) return '';
  const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (iso) return `${pad2(iso[3])}/${pad2(iso[2])}/${iso[1]}`;
  const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (dmy) return `${pad2(dmy[1])}/${pad2(dmy[2])}/${dmy[3]}`;
  if (/^\d{5}(\.\d+)?$/.test(s)) {
    const num = Number(s);
    if (num >= 30000 && num <= 70000) {
      const d = new Date(Math.round((num - 25569) * 86400 * 1000));
      if (!Number.isNaN(d.getTime())) {
        return `${pad2(d.getUTCDate())}/${pad2(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}`;
      }
    }
  }
  return s;
}

function getWeekMondayIso(refIso = todayIso()) {
  const d = new Date(`${refIso}T00:00:00`);
  if (Number.isNaN(d.getTime())) return refIso;
  const day = d.getDay();
  const diff = day === 0 ? -6 : 1 - day;
  d.setDate(d.getDate() + diff);
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

function addDaysIso(iso, days) {
  const d = new Date(`${iso}T00:00:00`);
  if (Number.isNaN(d.getTime())) return iso;
  d.setDate(d.getDate() + Number(days || 0));
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

function normStr(s) {
  return String(s ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .toLowerCase()
    .trim();
}

export function isCommanderEmp(emp) {
  if (!emp) return false;
  if (emp.id === 'EMP-01') return true;
  const r = normStr(emp.role || '');
  return r.includes('chi huy truong') || r.includes('truong ban') || r.includes('cht');
}

export function getKpiV2Grade(score, isSubmitted = true) {
  if (!isSubmitted) return 'Chưa nộp';
  const s = Number(score || 0);
  if (s >= 95) return 'AA';
  if (s >= 80) return 'A';
  if (s >= 70) return 'B';
  if (s >= 50) return 'C';
  return 'D';
}

export function getKpiV2GradeBadgeStyle(grade) {
  if (grade === 'AA') return 'background:#dcfce7; color:#15803d; border:1px solid #86efac;';
  if (grade === 'A') return 'background:#dbeafe; color:#1d4ed8; border:1px solid #93c5fd;';
  if (grade === 'B') return 'background:#fef3c7; color:#b45309; border:1px solid #fcd34d;';
  if (grade === 'C') return 'background:#ffedd5; color:#c2410c; border:1px solid #fdba74;';
  if (grade === 'D') return 'background:#fee2e2; color:#b91c1c; border:1px solid #fca5a5;';
  return 'background:#f1f5f9; color:#64748b; border:1px solid #cbd5e1;';
}

export function computeKpiV2FormStats(form) {
  const items = Array.isArray(form?.items) ? form.items : [];
  let totalWeight = 0;
  let completionScore = 0;
  let lateCount = 0;

  const computedRows = items.map((it) => {
    const plan = Number(it.plan) || 0;
    const actual = Number(it.actual) || 0;
    const weight = Number(it.weight) || 0;
    const hasTask = Boolean(String(it.title || '').trim()) && plan > 0;
    const pct = hasTask ? Math.min(actual / plan, 1) : 0;
    const score = hasTask ? (weight / 100) * pct * 100 : 0;
    totalWeight += weight;
    completionScore += score;
    if (String(it.late || '').trim().toLowerCase() === 'có') lateCount += 1;
    return {
      ...it,
      pct: Math.round(pct * 10000) / 100,
      score: Math.round(score * 100) / 100,
    };
  });

  const errorsCount = Math.max(0, Number(form?.errorsCount) || 0);
  const absentCount = Math.max(0, Number(form?.absentCount) || 0);
  const rawAdj = Number(form?.managerAdj) || 0;
  const managerAdj = Math.max(-10, Math.min(10, rawAdj));

  const completionRounded = Math.round(completionScore * 100) / 100;
  const formulaScore = Math.max(0, Math.min(100, Math.round((completionRounded - 2 * lateCount - 5 * errorsCount - 2 * absentCount) * 100) / 100));
  const officialScore = Math.max(0, Math.min(100, Math.round((formulaScore + managerAdj) * 100) / 100));
  const isWeightValid = Math.abs(totalWeight - 100) < 0.05;
  const isSubmitted = Boolean(form?.submitted) || items.some((x) => String(x.title || '').trim() !== '');
  const grade = getKpiV2Grade(officialScore, isSubmitted);

  const nextPlan = Array.isArray(form?.nextPlan) ? form.nextPlan : [];
  const nextPlanWeight = nextPlan.reduce((s, r) => s + (Number(r.weight) || 0), 0);

  return {
    computedRows,
    totalWeight: Math.round(totalWeight * 10) / 10,
    isWeightValid,
    completionScore: completionRounded,
    lateCount,
    errorsCount,
    absentCount,
    formulaScore,
    managerAdj,
    officialScore,
    isSubmitted,
    grade,
    nextPlanWeight: Math.round(nextPlanWeight * 10) / 10,
  };
}

async function prepareTightSignatureImage(dataUrl, maxW, maxH) {
  if (!dataUrl || !String(dataUrl).startsWith('data:image/')) return { dataUrl, width: maxW, height: maxH, ext: 'png' };
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const nw = img.naturalWidth || maxW;
      const nh = img.naturalHeight || maxH;
      try {
        const canvas = document.createElement('canvas');
        canvas.width = nw;
        canvas.height = nh;
        const ctx = canvas.getContext('2d');
        ctx.drawImage(img, 0, 0);
        const { data } = ctx.getImageData(0, 0, nw, nh);
        let minX = nw, minY = nh, maxX = -1, maxY = -1;
        for (let y = 0; y < nh; y++) {
          for (let x = 0; x < nw; x++) {
            const idx = (y * nw + x) * 4;
            const r = data[idx], g = data[idx + 1], b = data[idx + 2], a = data[idx + 3];
            if (a > 15 && (r < 245 || g < 245 || b < 245)) {
              if (x < minX) minX = x;
              if (x > maxX) maxX = x;
              if (y < minY) minY = y;
              if (y > maxY) maxY = y;
            }
          }
        }
        if (maxX >= minX && maxY >= minY) {
          const pad = 2;
          const sx = Math.max(0, minX - pad);
          const sy = Math.max(0, minY - pad);
          const sw = Math.min(nw - sx, (maxX - minX + 1) + pad * 2);
          const sh = Math.min(nh - sy, (maxY - minY + 1) + pad * 2);
          const outCanvas = document.createElement('canvas');
          outCanvas.width = sw;
          outCanvas.height = sh;
          outCanvas.getContext('2d').drawImage(canvas, sx, sy, sw, sh, 0, 0, sw, sh);
          const scale = Math.min(maxW / sw, maxH / sh);
          resolve({
            dataUrl: outCanvas.toDataURL('image/png'),
            width: Math.max(10, Math.round(sw * scale)),
            height: Math.max(10, Math.round(sh * scale)),
            ext: 'png',
          });
          return;
        }
      } catch (_) {}
      const scale = Math.min(maxW / nw, maxH / nh);
      resolve({
        dataUrl,
        width: Math.max(10, Math.round(nw * scale)),
        height: Math.max(10, Math.round(nh * scale)),
        ext: dataUrl.includes('image/png') ? 'png' : 'jpeg',
      });
    };
    img.onerror = () => resolve({ dataUrl, width: maxW, height: maxH, ext: 'png' });
    img.src = dataUrl;
  });
}

async function fitImageSizeFromDataUrl(dataUrl, maxW, maxH) {
  if (!dataUrl || !String(dataUrl).startsWith('data:image/')) return { width: maxW, height: maxH };
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const nw = img.naturalWidth || maxW;
      const nh = img.naturalHeight || maxH;
      const scale = Math.min(maxW / nw, maxH / nh);
      resolve({ width: Math.max(10, Math.round(nw * scale)), height: Math.max(10, Math.round(nh * scale)) });
    };
    img.onerror = () => resolve({ width: maxW, height: maxH });
    img.src = dataUrl;
  });
}

function getCompanyLogoDataUrl(mgr) {
  const sLogo = String(mgr?.data?.settings?.companyLogo || '').trim();
  if (sLogo.startsWith('data:image/')) return sLogo;
  try {
    const qCfg = window.qaqcManager?.data?.projectSettings;
    if (qCfg?.generalContractorLogo && String(qCfg.generalContractorLogo).startsWith('data:image/')) {
      return qCfg.generalContractorLogo;
    }
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && k.startsWith('maio_qaqc_data_')) {
        const parsed = JSON.parse(localStorage.getItem(k) || 'null');
        const gcLogo = parsed?.projectSettings?.generalContractorLogo;
        if (gcLogo && String(gcLogo).startsWith('data:image/')) return gcLogo;
        const firstProjLogo = Object.values(parsed?.projectsById || {}).find((p) => p?.generalContractorLogo && String(p.generalContractorLogo).startsWith('data:image/'))?.generalContractorLogo;
        if (firstProjLogo) return firstProjLogo;
      }
    }
    const csAssets = JSON.parse(localStorage.getItem('maio_cpms_comment_assets_v1') || 'null');
    if (csAssets?.rightLogo && String(csAssets.rightLogo).startsWith('data:image/')) return csAssets.rightLogo;
  } catch (_) {}
  return '';
}

function resolveKpiV2DirectManager(emp, form, periodObj, signers = {}) {
  const isCmd = isCommanderEmp(emp);
  const deptHead = periodObj?.directManager || signers?.deptHeadName || 'Trịnh Thái Toàn';
  const commander = periodObj?.deptLead || signers?.directorName || 'Nguyễn Hiếu Thảo';
  const raw = String(form?.directManager || '').trim();
  if (isCmd) return raw || deptHead;
  if (!raw || raw === deptHead || raw === (signers?.deptHeadName || 'Trịnh Thái Toàn')) {
    return commander;
  }
  return raw;
}

function getPrevKpiV2Period(periodsMap, currentKey) {
  if (!periodsMap || !currentKey) return null;
  const prevKey = Object.keys(periodsMap).filter((k) => k < currentKey).sort().reverse()[0];
  return prevKey ? periodsMap[prevKey] : null;
}

function mapPrevNextPlanToItems(prevForm) {
  const npList = Array.isArray(prevForm?.nextPlan) ? prevForm.nextPlan : [];
  return npList
    .filter((np) => String(np?.title || '').trim())
    .map((np) => ({
      title: String(np.title || '').trim(),
      category: np.category || 'Chính',
      unit: np.unit || '',
      plan: Number(np.plan) || 0,
      actual: 0,
      weight: Number(np.weight) || 0,
      late: 'Không',
      attachment: '',
      note: np.note || '',
    }));
}

function autoRandomKpiV2GradeA(form, periodObj, emp, signers = {}) {
  const validItems = (form.items || []).filter((r) => String(r?.title || '').trim());
  if (validItems.length === 0) return null;

  form.submitted = true;
  form.errorsCount = 0;
  form.absentCount = 0;
  form.managerAdj = 0;

  const isOutputRow = (r) => normStr(r.title).includes('san luong');
  const isIpcRow = (r) => normStr(r.title).includes('ipc');

  // Bước 1: Chấm Sản lượng (80%-120%) và IPC (= dự kiến)
  form.items.forEach((r) => {
    r.late = 'Không';
    const plan = Number(r.plan) || 0;
    if (!String(r.title || '').trim()) return;
    if (isOutputRow(r)) {
      const ratio = 0.8 + Math.random() * 0.4;
      r.actual = Math.round(plan * ratio * 100) / 100;
    } else if (isIpcRow(r)) {
      r.actual = plan;
    }
  });

  // Bước 2: Random các công việc khác (số nguyên) sao cho tổng điểm đạt loại A (80 - 94.9)
  const otherRows = form.items.filter((r) => String(r.title || '').trim() && !isOutputRow(r) && !isIpcRow(r));
  let bestSnapshot = otherRows.map((r) => r.actual);
  let bestDiff = Infinity;

  for (let attempt = 0; attempt < 60; attempt++) {
    otherRows.forEach((r) => {
      const planInt = Math.max(0, Math.round(Number(r.plan) || 0));
      if (planInt <= 0) {
        r.actual = 0;
      } else {
        const minInt = Math.max(0, Math.floor(planInt * 0.65));
        r.actual = minInt + Math.floor(Math.random() * (planInt - minInt + 1));
      }
    });
    const st = computeKpiV2FormStats(form);
    const diff = Math.abs(st.officialScore - 88);
    if (st.grade === 'A' && diff < bestDiff) {
      bestDiff = diff;
      bestSnapshot = otherRows.map((r) => r.actual);
      if (st.officialScore >= 84 && st.officialScore <= 93) break;
    } else if (bestDiff === Infinity) {
      bestSnapshot = otherRows.map((r) => r.actual);
    }
  }
  otherRows.forEach((r, idx) => { r.actual = bestSnapshot[idx]; });

  // Tinh chỉnh xác định nếu vẫn chưa rơi vào khoảng [80, 94.9]
  let st = computeKpiV2FormStats(form);
  if (st.officialScore >= 95) {
    const sorted = [...otherRows].sort((a, b) => (Number(a.weight) || 0) - (Number(b.weight) || 0));
    for (const r of sorted) {
      while (st.officialScore >= 95 && (Number(r.actual) || 0) > 0) {
        r.actual = Math.max(0, Math.round(r.actual) - 1);
        st = computeKpiV2FormStats(form);
      }
      if (st.grade === 'A') break;
    }
  } else if (st.officialScore < 80) {
    otherRows.forEach((r) => {
      r.actual = Math.max(0, Math.round(Number(r.plan) || 0));
    });
    st = computeKpiV2FormStats(form);
    if (st.officialScore < 80) {
      form.items.filter((r) => String(r.title || '').trim() && isOutputRow(r)).forEach((r) => {
        const plan = Number(r.plan) || 0;
        r.actual = Math.round(plan * (0.95 + Math.random() * 0.25) * 100) / 100;
      });
      st = computeKpiV2FormStats(form);
    }
  }

  // Bước 3: Tự nhập kế hoạch KPI tuần/tháng tiếp theo (Mục III)
  let nextDeadlineIso = addDaysIso(form.toDate || periodObj.toDate || todayIso(), 7);
  if (periodObj.periodType === 'Tháng') {
    const baseYm = String(form.fromDate || periodObj.fromDate || todayIso()).slice(0, 7);
    const [yy, mm] = baseYm.split('-').map(Number);
    const nextDate = new Date(yy, mm, 1); // mm là 1-12 nên new Date(yy, mm, 1) là tháng kế tiếp
    const nextYm = `${nextDate.getFullYear()}-${pad2(nextDate.getMonth() + 1)}`;
    nextDeadlineIso = `${nextYm}-${pad2(getDaysInMonth(nextYm))}`;
  }
  const nextDeadlineVN = fmtDateVN(nextDeadlineIso);
  const mgrName = resolveKpiV2DirectManager(emp, form, periodObj, signers);

  form.nextPlan = validItems.map((r) => {
    const planNum = Number(r.plan) || 0;
    let nextPlanVal = Math.max(1, Math.round(planNum));
    if (isOutputRow(r)) {
      nextPlanVal = Math.round((planNum * (0.95 + Math.random() * 0.15)) * 100) / 100;
    } else if (isIpcRow(r)) {
      nextPlanVal = planNum > 0 ? planNum : 1;
    }
    return {
      title: r.title || '',
      category: r.category || 'Chính',
      unit: r.unit || '',
      plan: nextPlanVal,
      weight: Number(r.weight) || 0,
      deadline: nextDeadlineVN,
      assigner: mgrName,
      note: r.note || '',
    };
  });

  return computeKpiV2FormStats(form);
}

function createEmptyPersonalForm(emp, period) {
  const isCmd = isCommanderEmp(emp);
  return {
    submitted: false,
    reportDate: period.toDate || todayIso(),
    fromDate: period.fromDate || todayIso(),
    toDate: period.toDate || todayIso(),
    projectCode: period.projectCode || 'CHC1',
    directManager: isCmd
      ? (period.directManager || 'Trịnh Thái Toàn')
      : (period.deptLead || 'Nguyễn Hiếu Thảo'),
    errorsCount: 0,
    absentCount: 0,
    managerAdj: 0,
    managerAdjReason: '',
    deptHeadNote: '',
    items: [
      {
        title: '',
        category: 'Chính',
        unit: '',
        plan: 1,
        actual: 1,
        weight: 100,
        late: 'Không',
        attachment: '',
        note: '',
      },
    ],
    issues: [{ issue: '', cause: '', proposal: '' }],
    nextPlan: [
      {
        title: '',
        category: 'Chính',
        unit: '',
        plan: 1,
        weight: 100,
        deadline: '',
        assigner: '',
        note: '',
      },
    ],
  };
}

function parseExcelNumber(val, isPercent = false) {
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return 0;
    if (isPercent && val > 0 && val <= 1.0001) return Math.round(val * 1000) / 10;
    return val;
  }
  const s = String(val ?? '').trim();
  if (!s) return 0;
  const hasPct = s.includes('%');
  const cleaned = s.replace(/%/g, '').replace(/\s+/g, '').replace(/,/g, '.');
  const n = parseFloat(cleaned);
  if (!Number.isFinite(n)) return 0;
  if (isPercent && !hasPct && n > 0 && n <= 1.0001) return Math.round(n * 1000) / 10;
  return n;
}

/**
 * Đọc file KPI thô (.xlsx / .xls) chỉ gồm Mục I, II, III (hoặc cả phiếu mẫu)
 * và trả về { items, issues, nextPlan }
 */
function parseKpiV2SheetRows(rows) {
  let section = ''; // 'I' | 'II' | 'III'
  let colMap = {};
  const items = [];
  const issues = [];
  const nextPlan = [];
  const meta = { empName: '', empCode: '' };

  for (let rIdx = 0; rIdx < rows.length; rIdx++) {
    const r = rows[rIdx] || [];
    const nonEmpty = r.map((c) => String(c ?? '').trim()).filter(Boolean);
    if (nonEmpty.length === 0) continue;
    const joined = normStr(nonEmpty.join(' '));

    if (!section && rIdx < 16) {
      for (let cIdx = 0; cIdx < r.length; cIdx++) {
        const rawCell = String(r[cIdx] ?? '').trim();
        if (!rawCell) continue;
        const cNorm = normStr(rawCell);
        const nextVal = String(r[cIdx + 1] ?? '').trim();
        const mName = rawCell.match(/(?:họ\s*và\s*tên|họ\s*tên|cán\s*bộ|nhân\s*viên)\s*:\s*(.+)/i);
        if (mName && mName[1].trim()) meta.empName = mName[1].trim();
        else if (!meta.empName && /^(ho va ten|ho ten|can bo)$/.test(cNorm.replace(/:/g, '').trim()) && nextVal) {
          meta.empName = nextVal;
        }
        const mCode = rawCell.match(/(?:mã\s*nv|mã\s*nhân\s*viên)\s*:\s*(.+)/i);
        if (mCode && mCode[1].trim()) meta.empCode = mCode[1].trim();
        else if (!meta.empCode && /^(ma nv|ma nhan vien)$/.test(cNorm.replace(/:/g, '').trim()) && nextVal) {
          meta.empCode = nextVal;
        }
      }
    }

    if (/^i\.\s*cong viec/.test(joined) || joined.includes('i. cong viec, nhiem vu')) {
      section = 'I';
      colMap = {};
      continue;
    }
    if (/^ii\.\s*kho khan/.test(joined) || joined.includes('ii. kho khan, vuong mac')) {
      section = 'II';
      colMap = {};
      continue;
    }
    if (/^iii\.\s*ke hoach/.test(joined) || joined.includes('iii. ke hoach cong viec')) {
      section = 'III';
      colMap = {};
      continue;
    }
    if (joined.includes('phong nhan su') || joined.includes('nguoi lap') || joined.includes('truong ban dau tu')) {
      break;
    }

    if (!section && joined.includes('cong viec') && (joined.includes('trong so') || joined.includes('ke hoach'))) {
      section = 'I';
    }

    if (section === 'I' && !colMap.detected && joined.includes('cong viec') && (joined.includes('ke hoach') || joined.includes('trong so'))) {
      r.forEach((cell, cIdx) => {
        const h = normStr(cell);
        if (!h) return;
        if (h.includes('cong viec') || h.includes('chi tieu')) colMap.title = cIdx;
        else if (h === 'loai' || h.includes('loai')) colMap.category = cIdx;
        else if (h.includes('don vi') || h === 'dvt') colMap.unit = cIdx;
        else if (h.includes('ke hoach')) colMap.plan = cIdx;
        else if (h.includes('thuc hien')) colMap.actual = cIdx;
        else if (h.includes('trong so')) colMap.weight = cIdx;
        else if (h.includes('tre han')) colMap.late = cIdx;
        else if (h.includes('dinh kem') || h.includes('file')) colMap.attachment = cIdx;
        else if (h.includes('ghi chu') || h.includes('nguyen nhan')) colMap.note = cIdx;
      });
      colMap.detected = true;
      continue;
    }

    if (section === 'II' && !colMap.detected && (joined.includes('kho khan') || joined.includes('kien nghi'))) {
      r.forEach((cell, cIdx) => {
        const h = normStr(cell);
        if (!h) return;
        if (h.includes('kho khan') || h.includes('vuong mac')) colMap.issue = cIdx;
        else if (h.includes('nguyen nhan')) colMap.cause = cIdx;
        else if (h.includes('kien nghi') || h.includes('de xuat')) colMap.proposal = cIdx;
      });
      colMap.detected = true;
      continue;
    }

    if (section === 'III' && !colMap.detected && joined.includes('cong viec') && (joined.includes('ke hoach') || joined.includes('trong so'))) {
      r.forEach((cell, cIdx) => {
        const h = normStr(cell);
        if (!h) return;
        if (h.includes('cong viec') || h.includes('chi tieu')) colMap.title = cIdx;
        else if (h === 'loai' || h.includes('loai')) colMap.category = cIdx;
        else if (h.includes('dvt') || h.includes('don vi')) colMap.unit = cIdx;
        else if (h.includes('ke hoach')) colMap.plan = cIdx;
        else if (h.includes('trong so')) colMap.weight = cIdx;
        else if (h.includes('thoi han')) colMap.deadline = cIdx;
        else if (h.includes('nguoi giao') || h.includes('phoi hop')) colMap.assigner = cIdx;
        else if (h.includes('ghi chu')) colMap.note = cIdx;
      });
      colMap.detected = true;
      continue;
    }

    if (joined.startsWith('cong') || joined.includes('cong trong so')) {
      section = '';
      colMap = {};
      continue;
    }

    if (section === 'I' && colMap.detected) {
      const title = String(r[colMap.title ?? 1] ?? '').trim();
      if (!title || normStr(title) === 'cong') continue;
      const catRaw = String(r[colMap.category] ?? 'Chính').trim();
      const catNorm = normStr(catRaw);
      const category = catNorm.includes('phat sinh') ? 'Phát sinh' : (catNorm.includes('phu') ? 'Phụ' : 'Chính');
      const lateRaw = normStr(r[colMap.late]);
      items.push({
        title,
        category,
        unit: String(r[colMap.unit] ?? '').trim(),
        plan: parseExcelNumber(r[colMap.plan]),
        actual: parseExcelNumber(r[colMap.actual]),
        weight: parseExcelNumber(r[colMap.weight], true),
        late: lateRaw === 'co' ? 'Có' : 'Không',
        attachment: String(r[colMap.attachment] ?? '').trim(),
        note: String(r[colMap.note] ?? '').trim(),
      });
    } else if (section === 'II' && colMap.detected) {
      const issue = String(r[colMap.issue ?? 1] ?? '').trim();
      const cause = String(r[colMap.cause ?? 3] ?? '').trim();
      const proposal = String(r[colMap.proposal ?? 9] ?? '').trim();
      if (issue || cause || proposal) {
        issues.push({ issue, cause, proposal });
      }
    } else if (section === 'III' && colMap.detected) {
      const title = String(r[colMap.title ?? 1] ?? '').trim();
      if (!title || normStr(title).startsWith('cong')) continue;
      const catRaw = String(r[colMap.category] ?? 'Chính').trim();
      const catNorm = normStr(catRaw);
      const category = catNorm.includes('phat sinh') ? 'Phát sinh' : (catNorm.includes('phu') ? 'Phụ' : 'Chính');
      nextPlan.push({
        title,
        category,
        unit: String(r[colMap.unit] ?? '').trim(),
        plan: parseExcelNumber(r[colMap.plan]),
        weight: parseExcelNumber(r[colMap.weight], true),
        deadline: formatExcelDateVN(r[colMap.deadline]),
        assigner: String(r[colMap.assigner] ?? '').trim(),
        note: String(r[colMap.note] ?? '').trim(),
      });
    }
  }

  return { items, issues, nextPlan, meta };
}

export async function parseRawKpiV2Excel(file) {
  if (!window.XLSX) throw new Error('Thư viện SheetJS (XLSX) chưa sẵn sàng.');
  const buf = await file.arrayBuffer();
  const wb = window.XLSX.read(buf, { type: 'array' });
  const hasSection1 = (name) => {
    const arr = window.XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '' });
    return arr.slice(0, 45).some((row) => {
      const txt = normStr((row || []).join(' '));
      return /^i\.\s*cong viec/.test(txt) || txt.includes('i. cong viec, nhiem vu');
    });
  };
  const sheetName =
    wb.SheetNames.find((n) => normStr(n).includes('phieu kpi')) ||
    wb.SheetNames.find((n) => {
      const nn = normStr(n);
      return !nn.includes('tong hop') && !nn.includes('huong dan') && !nn.includes('thu vien') && hasSection1(n);
    }) ||
    wb.SheetNames[0];
  const rows = window.XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '' });

  let section = ''; // 'I' | 'II' | 'III'
  let colMap = {};
  const items = [];
  const issues = [];
  const nextPlan = [];

  for (let rIdx = 0; rIdx < rows.length; rIdx++) {
    const r = rows[rIdx] || [];
    const nonEmpty = r.map((c) => String(c ?? '').trim()).filter(Boolean);
    if (nonEmpty.length === 0) continue;
    const joined = normStr(nonEmpty.join(' '));

    // Phát hiện tiêu đề mục
    if (/^i\.\s*cong viec/.test(joined) || joined.includes('i. cong viec, nhiem vu')) {
      section = 'I';
      colMap = {};
      continue;
    }
    if (/^ii\.\s*kho khan/.test(joined) || joined.includes('ii. kho khan, vuong mac')) {
      section = 'II';
      colMap = {};
      continue;
    }
    if (/^iii\.\s*ke hoach/.test(joined) || joined.includes('iii. ke hoach cong viec')) {
      section = 'III';
      colMap = {};
      continue;
    }
    if (joined.includes('phong nhan su') || joined.includes('nguoi lap') || joined.includes('truong ban dau tu')) {
      break;
    }

    // Nếu file thô không có dòng "I. ...", tự nhận diện header bảng
    if (!section && joined.includes('cong viec') && (joined.includes('trong so') || joined.includes('ke hoach'))) {
      section = 'I';
    }

    // Nhận diện dòng tiêu đề cột của từng mục
    if (section === 'I' && !colMap.detected && joined.includes('cong viec') && (joined.includes('ke hoach') || joined.includes('trong so'))) {
      r.forEach((cell, cIdx) => {
        const h = normStr(cell);
        if (!h) return;
        if (h.includes('cong viec') || h.includes('chi tieu')) colMap.title = cIdx;
        else if (h === 'loai' || h.includes('loai')) colMap.category = cIdx;
        else if (h.includes('don vi') || h === 'dvt') colMap.unit = cIdx;
        else if (h.includes('ke hoach')) colMap.plan = cIdx;
        else if (h.includes('thuc hien')) colMap.actual = cIdx;
        else if (h.includes('trong so')) colMap.weight = cIdx;
        else if (h.includes('tre han')) colMap.late = cIdx;
        else if (h.includes('dinh kem') || h.includes('file')) colMap.attachment = cIdx;
        else if (h.includes('ghi chu') || h.includes('nguyen nhan')) colMap.note = cIdx;
      });
      colMap.detected = true;
      continue;
    }

    if (section === 'II' && !colMap.detected && (joined.includes('kho khan') || joined.includes('kien nghi'))) {
      r.forEach((cell, cIdx) => {
        const h = normStr(cell);
        if (!h) return;
        if (h.includes('kho khan') || h.includes('vuong mac')) colMap.issue = cIdx;
        else if (h.includes('nguyen nhan')) colMap.cause = cIdx;
        else if (h.includes('kien nghi') || h.includes('de xuat')) colMap.proposal = cIdx;
      });
      colMap.detected = true;
      continue;
    }

    if (section === 'III' && !colMap.detected && joined.includes('cong viec') && (joined.includes('ke hoach') || joined.includes('trong so'))) {
      r.forEach((cell, cIdx) => {
        const h = normStr(cell);
        if (!h) return;
        if (h.includes('cong viec') || h.includes('chi tieu')) colMap.title = cIdx;
        else if (h === 'loai' || h.includes('loai')) colMap.category = cIdx;
        else if (h === 'dvt' || h.includes('don vi')) colMap.unit = cIdx;
        else if (h.includes('ke hoach')) colMap.plan = cIdx;
        else if (h.includes('trong so')) colMap.weight = cIdx;
        else if (h.includes('thoi han')) colMap.deadline = cIdx;
        else if (h.includes('nguoi giao') || h.includes('phoi hop')) colMap.assigner = cIdx;
        else if (h.includes('ghi chu')) colMap.note = cIdx;
      });
      colMap.detected = true;
      continue;
    }

    // Dừng đọc section khi gặp dòng Cộng
    if (joined.startsWith('cong') || joined.includes('cong trong so')) {
      section = '';
      colMap = {};
      continue;
    }

    if (section === 'I' && colMap.detected) {
      const title = String(r[colMap.title ?? 1] ?? '').trim();
      if (!title || normStr(title) === 'cong') continue;
      const catRaw = String(r[colMap.category] ?? 'Chính').trim();
      const catNorm = normStr(catRaw);
      const category = catNorm.includes('phat sinh') ? 'Phát sinh' : (catNorm.includes('phu') ? 'Phụ' : 'Chính');
      const lateRaw = normStr(r[colMap.late]);
      items.push({
        title,
        category,
        unit: String(r[colMap.unit] ?? '').trim(),
        plan: parseExcelNumber(r[colMap.plan]),
        actual: parseExcelNumber(r[colMap.actual]),
        weight: parseExcelNumber(r[colMap.weight], true),
        late: lateRaw === 'co' ? 'Có' : 'Không',
        attachment: String(r[colMap.attachment] ?? '').trim(),
        note: String(r[colMap.note] ?? '').trim(),
      });
    } else if (section === 'II' && colMap.detected) {
      const issue = String(r[colMap.issue ?? 1] ?? '').trim();
      const cause = String(r[colMap.cause ?? 3] ?? '').trim();
      const proposal = String(r[colMap.proposal ?? 9] ?? '').trim();
      if (issue || cause || proposal) {
        issues.push({ issue, cause, proposal });
      }
    } else if (section === 'III' && colMap.detected) {
      const title = String(r[colMap.title ?? 1] ?? '').trim();
      if (!title || normStr(title).startsWith('cong')) continue;
      const catRaw = String(r[colMap.category] ?? 'Chính').trim();
      const catNorm = normStr(catRaw);
      const category = catNorm.includes('phat sinh') ? 'Phát sinh' : (catNorm.includes('phu') ? 'Phụ' : 'Chính');
      nextPlan.push({
        title,
        category,
        unit: String(r[colMap.unit] ?? '').trim(),
        plan: parseExcelNumber(r[colMap.plan]),
        weight: parseExcelNumber(r[colMap.weight], true),
        deadline: formatExcelDateVN(r[colMap.deadline]),
        assigner: String(r[colMap.assigner] ?? '').trim(),
        note: String(r[colMap.note] ?? '').trim(),
      });
    }
  }

  return { items, issues, nextPlan };
}

/**
 * Nhập file Excel tổng hợp KPI Mẫu 2027 (nhiều thành viên cùng lúc, định dạng giống file xuất ra)
 */
export async function importBulkKpiV2Excel(file, periodObj, targetEmployees) {
  if (!window.XLSX) throw new Error('Thư viện SheetJS (XLSX) chưa sẵn sàng.');
  const buf = await file.arrayBuffer();
  const wb = window.XLSX.read(buf, { type: 'array' });

  // 1. Đọc nhận xét từ sheet TỔNG HỢP BỘ PHẬN (nếu có)
  const summaryComments = new Map();
  const sumSheetName = wb.SheetNames.find((n) => normStr(n).includes('tong hop'));
  if (sumSheetName) {
    const sumRows = window.XLSX.utils.sheet_to_json(wb.Sheets[sumSheetName], { header: 1, defval: '' });
    let sumCol = null;
    for (let rIdx = 0; rIdx < sumRows.length; rIdx++) {
      const r = sumRows[rIdx] || [];
      const joined = normStr(r.join(' '));
      if (!sumCol && joined.includes('ho va ten') && (joined.includes('chuc danh') || joined.includes('diem'))) {
        sumCol = {};
        r.forEach((cell, cIdx) => {
          const h = normStr(cell);
          if (!h) return;
          if (h.includes('ho va ten') || h === 'ho ten') sumCol.name = cIdx;
          else if (h.includes('ma nv')) sumCol.code = cIdx;
          else if (h.includes('nhan xet')) sumCol.comment = cIdx;
        });
        continue;
      }
      if (sumCol) {
        if (joined.startsWith('diem binh quan') || joined.startsWith('tong cong')) break;
        const nameVal = String(r[sumCol.name ?? 1] ?? '').trim();
        const codeVal = sumCol.code !== undefined ? String(r[sumCol.code] ?? '').trim() : '';
        const commentVal = sumCol.comment !== undefined ? String(r[sumCol.comment] ?? '').trim() : '';
        if (nameVal && commentVal) summaryComments.set(normStr(nameVal), commentVal);
        if (codeVal && commentVal) summaryComments.set(`CODE:${normStr(codeVal)}`, commentVal);
      }
    }
  }

  // 2. Khớp từng sheet cá nhân với nhân viên trong targetEmployees
  const matchedIds = new Set();
  const findMatchingEmployee = (sheetName, meta) => {
    const cleanSheet = String(sheetName || '').replace(/\s*\(\d+\)\s*$/, '').trim();
    const sNorm = normStr(cleanSheet);
    const metaNameNorm = normStr(meta?.empName || '');
    const metaCodeNorm = normStr(meta?.empCode || '');

    if (metaCodeNorm) {
      const byCode = targetEmployees.find((e) => !matchedIds.has(e.id) && normStr(e.code || '') === metaCodeNorm);
      if (byCode) return byCode;
    }
    if (metaNameNorm) {
      const byMetaName = targetEmployees.find((e) => !matchedIds.has(e.id) && normStr(e.name || '') === metaNameNorm);
      if (byMetaName) return byMetaName;
    }
    const byExactSheet = targetEmployees.find((e) => !matchedIds.has(e.id) && normStr(e.name || '') === sNorm);
    if (byExactSheet) return byExactSheet;

    const byPrefix = targetEmployees.find((e) => {
      if (matchedIds.has(e.id)) return false;
      const eNorm = normStr(e.name || '');
      return eNorm && sNorm.length >= 10 && (eNorm.startsWith(sNorm) || sNorm.startsWith(eNorm));
    });
    return byPrefix || null;
  };

  const importedRows = [];
  const unmatchedSheets = [];
  const emptySheets = [];

  for (const sName of wb.SheetNames) {
    const sNorm = normStr(sName);
    if (sNorm.includes('tong hop') || sNorm.includes('huong dan') || sNorm.includes('thu vien')) {
      continue;
    }
    const rows = window.XLSX.utils.sheet_to_json(wb.Sheets[sName], { header: 1, defval: '' });
    const parsed = parseKpiV2SheetRows(rows);
    const hasData = parsed.items.length > 0 || parsed.issues.length > 0 || parsed.nextPlan.length > 0;
    const emp = findMatchingEmployee(sName, parsed.meta);

    if (!emp) {
      if (hasData) unmatchedSheets.push(sName);
      continue;
    }
    if (!hasData) {
      emptySheets.push({ sheetName: sName, empName: emp.name });
      continue;
    }

    matchedIds.add(emp.id);
    const form = periodObj.personalForms[emp.id];
    if (parsed.items.length > 0) form.items = parsed.items;
    if (parsed.issues.length > 0) form.issues = parsed.issues;
    if (parsed.nextPlan.length > 0) form.nextPlan = parsed.nextPlan;
    form.submitted = true;

    const mgrComment =
      (emp.code ? summaryComments.get(`CODE:${normStr(emp.code)}`) : '') ||
      summaryComments.get(normStr(emp.name)) ||
      '';
    if (mgrComment) form.managerComment = mgrComment;

    const st = computeKpiV2FormStats(form);
    const hasZeroWeight = [...(form.items || []), ...(form.nextPlan || [])].some((x) => (Number(x.weight) || 0) <= 0);
    importedRows.push({
      empId: emp.id,
      empName: emp.name,
      role: emp.role || '',
      sheetName: sName,
      itemsCount: parsed.items.length,
      issuesCount: parsed.issues.length,
      nextPlanCount: parsed.nextPlan.length,
      totalWeight: st.totalWeight,
      lateCount: st.lateCount,
      score: st.officialScore,
      rank: st.grade || 'CN',
      hasZeroWeight,
    });
  }

  const missingEmployees = targetEmployees
    .filter((e) => !matchedIds.has(e.id))
    .map((e) => ({ empId: e.id, empName: e.name, role: e.role || '' }));

  return {
    fileName: file.name,
    totalEmployees: targetEmployees.length,
    importedRows,
    unmatchedSheets,
    emptySheets,
    missingEmployees,
  };
}

/**
 * Hiển thị Modal bảng thống kê chi tiết sau khi nhập file Excel tổng hợp KPI Mẫu 2027
 */
function openKpiV2ImportSummaryModal(result) {
  document.getElementById('modal-kpiv2-import-summary')?.remove();

  const rows = result.importedRows || [];
  const totalImp = rows.length;
  const totalTasksI = rows.reduce((s, r) => s + r.itemsCount, 0);
  const totalTasksIII = rows.reduce((s, r) => s + r.nextPlanCount, 0);
  const totalLate = rows.reduce((s, r) => s + r.lateCount, 0);
  const avgScore = totalImp > 0 ? Math.round((rows.reduce((s, r) => s + r.score, 0) / totalImp) * 100) / 100 : 0;
  const avgRank = totalImp > 0 ? getKpiV2Grade(avgScore, true) : '—';
  const warnCount = rows.filter((r) => r.hasZeroWeight || Math.abs(r.totalWeight - 100) > 0.5).length;

  const modal = document.createElement('div');
  modal.id = 'modal-kpiv2-import-summary';
  modal.className = 'modal-overlay';
  modal.style.cssText = 'position:fixed; inset:0; background:rgba(15,23,42,0.55); z-index:9999; display:flex; align-items:center; justify-content:center; padding:16px;';

  modal.innerHTML = `
    <div class="office-card" style="width:min(980px, 100%); max-height:90vh; display:flex; flex-direction:column; padding:0; overflow:hidden; box-shadow:0 20px 50px rgba(0,0,0,0.25);">
      <div style="display:flex; justify-content:space-between; align-items:center; padding:14px 18px; border-bottom:1px solid var(--border-color); background:var(--bg-card-subtle);">
        <div>
          <div style="font-weight:800; font-size:1rem; color:var(--text-main);">
            <i class="fa-solid fa-chart-column" style="color:#059669;"></i> Thống kê kết quả nhập Excel KPI tổng hợp
          </div>
          <div style="font-size:0.78rem; color:var(--text-muted); margin-top:2px;">
            Tệp: <strong>${escapeHtml(result.fileName)}</strong>
          </div>
        </div>
        <button type="button" id="btn-close-kpiv2-import-modal" class="button button-outline button-sm">
          <i class="fa-solid fa-xmark"></i> Đóng
        </button>
      </div>

      <div style="padding:16px 18px; overflow-y:auto; flex:1; display:flex; flex-direction:column; gap:14px;">
        <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(180px, 1fr)); gap:10px;">
          <div style="padding:10px 12px; border-radius:8px; border:1px solid var(--border-color); background:var(--bg-card-subtle);">
            <div style="font-size:0.74rem; color:var(--text-muted); font-weight:600;">Đã cập nhật</div>
            <div style="font-size:1.15rem; font-weight:800; color:#059669; margin-top:2px;">
              ${totalImp} / ${result.totalEmployees} <span style="font-size:0.8rem; font-weight:600;">thành viên</span>
            </div>
          </div>
          <div style="padding:10px 12px; border-radius:8px; border:1px solid var(--border-color); background:var(--bg-card-subtle);">
            <div style="font-size:0.74rem; color:var(--text-muted); font-weight:600;">Điểm BQ nhóm đã nhập</div>
            <div style="font-size:1.15rem; font-weight:800; color:#2563eb; margin-top:2px;">
              ${avgScore.toFixed(2)} <span class="badge badge-info" style="font-size:0.75rem;">${escapeHtml(avgRank)}</span>
            </div>
          </div>
          <div style="padding:10px 12px; border-radius:8px; border:1px solid var(--border-color); background:var(--bg-card-subtle);">
            <div style="font-size:0.74rem; color:var(--text-muted); font-weight:600;">Tổng việc đã nạp</div>
            <div style="font-size:1.15rem; font-weight:800; color:var(--text-main); margin-top:2px;">
              ${totalTasksI} <span style="font-size:0.76rem; font-weight:500; color:var(--text-muted);">Mục I</span> • ${totalTasksIII} <span style="font-size:0.76rem; font-weight:500; color:var(--text-muted);">Mục III</span>
            </div>
          </div>
          <div style="padding:10px 12px; border-radius:8px; border:1px solid var(--border-color); background:var(--bg-card-subtle);">
            <div style="font-size:0.74rem; color:var(--text-muted); font-weight:600;">Trễ hạn / Cảnh báo TS</div>
            <div style="font-size:1.15rem; font-weight:800; color:${totalLate > 0 || warnCount > 0 ? '#dc2626' : '#059669'}; margin-top:2px;">
              ${totalLate} trễ hạn • ${warnCount} cảnh báo
            </div>
          </div>
        </div>

        <div class="att-table-wrap">
          <table class="kpi-table">
            <thead>
              <tr>
                <th style="width:42px; text-align:center;">STT</th>
                <th>Họ và tên</th>
                <th>Sheet nguồn</th>
                <th style="text-align:center;">Mục I</th>
                <th style="text-align:center;">Tổng TS</th>
                <th style="text-align:center;">Mục II</th>
                <th style="text-align:center;">Mục III</th>
                <th style="text-align:center;">Điểm CT</th>
                <th style="text-align:center;">Xếp loại</th>
                <th style="text-align:center;">Trễ hạn</th>
                <th>Kiểm tra</th>
              </tr>
            </thead>
            <tbody>
              ${rows.length === 0
                ? `<tr><td colspan="11" style="text-align:center; padding:20px; color:var(--text-muted);">Không có thành viên nào được nạp dữ liệu từ file Excel.</td></tr>`
                : rows.map((r, idx) => {
                    const weightBad = Math.abs(r.totalWeight - 100) > 0.5;
                    const notes = [];
                    if (weightBad) notes.push(`Tổng TS ${r.totalWeight}% ≠ 100%`);
                    if (r.hasZeroWeight) notes.push('Có việc TS = 0%');
                    const statusHtml = notes.length > 0
                      ? `<span style="color:#d97706; font-weight:600; font-size:0.76rem;"><i class="fa-solid fa-triangle-exclamation"></i> ${escapeHtml(notes.join('; '))}</span>`
                      : `<span style="color:#059669; font-weight:600; font-size:0.76rem;"><i class="fa-solid fa-circle-check"></i> Hợp lệ</span>`;
                    return `
                      <tr>
                        <td style="text-align:center;">${idx + 1}</td>
                        <td><strong>${escapeHtml(r.empName)}</strong></td>
                        <td style="font-size:0.78rem; color:var(--text-muted);">${escapeHtml(r.sheetName)}</td>
                        <td style="text-align:center;">${r.itemsCount}</td>
                        <td style="text-align:center; font-weight:700; color:${weightBad ? '#d97706' : '#059669'};">${r.totalWeight}%</td>
                        <td style="text-align:center;">${r.issuesCount}</td>
                        <td style="text-align:center;">${r.nextPlanCount}</td>
                        <td style="text-align:center; font-weight:800; color:#2563eb;">${r.score.toFixed(2)}</td>
                        <td style="text-align:center;"><span class="badge ${r.rank === 'AA' || r.rank === 'A' ? 'badge-info' : (r.rank === 'B' ? 'badge-warning' : 'badge-danger')}">${escapeHtml(r.rank)}</span></td>
                        <td style="text-align:center; font-weight:700; color:${r.lateCount > 0 ? '#dc2626' : 'var(--text-muted)'};">${r.lateCount}</td>
                        <td>${statusHtml}</td>
                      </tr>
                    `;
                  }).join('')}
            </tbody>
          </table>
        </div>

        ${(result.missingEmployees?.length > 0 || result.unmatchedSheets?.length > 0 || result.emptySheets?.length > 0) ? `
          <div style="padding:10px 12px; border-radius:8px; border:1px solid #fde68a; background:#fffbeb; color:#92400e; font-size:0.78rem; display:flex; flex-direction:column; gap:4px;">
            ${result.missingEmployees?.length > 0 ? `<div><strong>Chưa có dữ liệu trong file (${result.missingEmployees.length} người):</strong> ${escapeHtml(result.missingEmployees.map((e) => e.empName).join(', '))}</div>` : ''}
            ${result.emptySheets?.length > 0 ? `<div><strong>Sheet khớp tên nhưng không có việc Mục I/II/III (${result.emptySheets.length}):</strong> ${escapeHtml(result.emptySheets.map((s) => s.sheetName).join(', '))}</div>` : ''}
            ${result.unmatchedSheets?.length > 0 ? `<div><strong>Sheet không khớp nhân sự trong kỳ (${result.unmatchedSheets.length}):</strong> ${escapeHtml(result.unmatchedSheets.join(', '))}</div>` : ''}
          </div>
        ` : ''}
      </div>
    </div>
  `;

  document.body.appendChild(modal);
  const close = () => modal.remove();
  modal.querySelector('#btn-close-kpiv2-import-modal')?.addEventListener('click', close);
  modal.addEventListener('click', (e) => {
    if (e.target === modal) close();
  });
}

export function renderKpiV2Tab(mgr, container) {
  if (!mgr.data.kpiV2) mgr.data.kpiV2 = { monthPeriods: {}, weekPeriods: {} };
  if (!mgr.data.kpiV2.monthPeriods) mgr.data.kpiV2.monthPeriods = {};
  if (!mgr.data.kpiV2.weekPeriods) mgr.data.kpiV2.weekPeriods = {};

  const mode = mgr.kpiV2Mode === 'week' ? 'week' : 'month'; // 'month' (Cán bộ Ban + CHT) | 'week' (Chỉ huy trưởng)
  const fSettings = mgr.data.settings || {};

  let periodKey = '';
  let periodObj = null;
  let allEmployees = [];
  let targetEmployees = [];

  if (mode === 'month') {
    const ym = mgr.selectedKpiV2Month || mgr.selectedKpiMonth || currentMonthIso();
    mgr.selectedKpiV2Month = ym;
    periodKey = ym;
    const daysCount = getDaysInMonth(ym);
    allEmployees = mgr.getEmployeesForMonth(ym);
    targetEmployees = allEmployees;
    if (!mgr.data.kpiV2.monthPeriods[ym]) {
      mgr.data.kpiV2.monthPeriods[ym] = {
        periodType: 'Tháng',
        reportDate: `${ym}-${pad2(daysCount)}`,
        fromDate: `${ym}-01`,
        toDate: `${ym}-${pad2(daysCount)}`,
        projectCode: 'CHC1',
        deptName: fSettings.department || 'Ban ĐHDA Westlake Residential',
        deptLead: fSettings.signers?.directorName || 'Nguyễn Hiếu Thảo',
        directManager: fSettings.signers?.deptHeadName || 'Trịnh Thái Toàn',
        status: 'draft',
        deptIssues: [{ issue: '', proposal: '' }],
        personalForms: {},
      };
    }
    periodObj = mgr.data.kpiV2.monthPeriods[ym];
  } else {
    const weekStart = mgr.selectedKpiV2WeekStart || getWeekMondayIso(todayIso());
    mgr.selectedKpiV2WeekStart = weekStart;
    periodKey = weekStart;
    const weekEnd = addDaysIso(weekStart, 6);
    const ym = weekStart.slice(0, 7);
    allEmployees = mgr.getEmployeesForMonth(ym);
    const commanders = allEmployees.filter((e) => isCommanderEmp(e));
    targetEmployees = commanders.length > 0 ? commanders : allEmployees.slice(0, 1);
    if (!mgr.data.kpiV2.weekPeriods[weekStart]) {
      mgr.data.kpiV2.weekPeriods[weekStart] = {
        periodType: 'Tuần',
        reportDate: weekEnd,
        fromDate: weekStart,
        toDate: weekEnd,
        projectCode: 'CHC1',
        deptName: fSettings.department || 'Ban ĐHDA Westlake Residential',
        deptLead: fSettings.signers?.directorName || 'Nguyễn Hiếu Thảo',
        directManager: fSettings.signers?.deptHeadName || 'Trịnh Thái Toàn',
        status: 'draft',
        deptIssues: [{ issue: '', proposal: '' }],
        personalForms: {},
      };
    }
    periodObj = mgr.data.kpiV2.weekPeriods[weekStart];
  }

  if (!periodObj.personalForms) periodObj.personalForms = {};
  if (!Array.isArray(periodObj.deptIssues) || periodObj.deptIssues.length === 0) {
    periodObj.deptIssues = [{ issue: '', proposal: '' }];
  }
  const periodsMap = mode === 'month' ? mgr.data.kpiV2.monthPeriods : mgr.data.kpiV2.weekPeriods;
  const prevPeriod = getPrevKpiV2Period(periodsMap, periodKey);
  targetEmployees.forEach((emp) => {
    const prevItems = mapPrevNextPlanToItems(prevPeriod?.personalForms?.[emp.id]);
    if (!periodObj.personalForms[emp.id]) {
      const newForm = createEmptyPersonalForm(emp, periodObj);
      if (prevItems.length > 0) newForm.items = prevItems;
      periodObj.personalForms[emp.id] = newForm;
    } else {
      const curForm = periodObj.personalForms[emp.id];
      const isBlankDefault = !curForm.submitted && (!Array.isArray(curForm.items) || curForm.items.length === 0 || (curForm.items.length === 1 && !String(curForm.items[0]?.title || '').trim()));
      if (isBlankDefault && prevItems.length > 0) {
        curForm.items = prevItems;
      }
    }
  });

  const activeEmp = targetEmployees.find((e) => e.id === mgr.selectedKpiV2EmpId) || targetEmployees[0] || null;
  if (activeEmp) mgr.selectedKpiV2EmpId = activeEmp.id;
  const activeForm = activeEmp ? periodObj.personalForms[activeEmp.id] : null;
  const activeStats = activeForm ? computeKpiV2FormStats(activeForm) : null;

  const savedMonthKeys = Object.keys(mgr.data.kpiV2.monthPeriods).sort().reverse();
  const savedWeekKeys = Object.keys(mgr.data.kpiV2.weekPeriods).sort().reverse();

  // Tổng hợp bộ phận
  const empSummaries = targetEmployees.map((emp, idx) => {
    const form = periodObj.personalForms[emp.id];
    const st = computeKpiV2FormStats(form);
    return { idx: idx + 1, emp, form, st };
  });
  const totalCount = empSummaries.length;
  const submittedSummaries = empSummaries.filter((x) => x.st.isSubmitted);
  const notSubmittedCount = totalCount - submittedSummaries.length;
  const avgDeptScore = submittedSummaries.length > 0
    ? Math.round((submittedSummaries.reduce((s, x) => s + x.st.officialScore, 0) / submittedSummaries.length) * 100) / 100
    : 0;
  const deptGrade = submittedSummaries.length > 0 ? getKpiV2Grade(avgDeptScore, true) : '—';
  const totalLateTasks = empSummaries.reduce((s, x) => s + x.st.lateCount, 0);
  const dist = { AA: 0, A: 0, B: 0, C: 0, D: 0, 'Chưa nộp': 0 };
  empSummaries.forEach((x) => { dist[x.st.grade] = (dist[x.st.grade] || 0) + 1; });

  if (!mgr.kpiV2EditingKeys) mgr.kpiV2EditingKeys = {};
  const editScopeKey = `${mode}_${periodKey}`;
  const isSaved = periodObj.status === 'saved';
  const isLocked = isSaved && !mgr.kpiV2EditingKeys[editScopeKey];

  container.innerHTML = `
    <div class="office-card">
      <!-- Toolbar chọn loại kỳ (Tháng: Cán bộ Ban | Tuần: Chỉ huy trưởng) -->
      <div class="office-toolbar" style="border-bottom: 1px solid var(--border-color); padding-bottom: 12px; margin-bottom: 12px;">
        <div class="office-toolbar-group">
          <div style="display: inline-flex; background: var(--bg-card-subtle); padding: 3px; border-radius: 8px; border: 1px solid var(--border-color); gap: 4px;">
            <button type="button" class="button button-sm ${mode === 'month' ? 'button-primary' : 'button-outline'}" id="btn-kpiv2-mode-month" style="border:none;">
              <i class="fa-solid fa-users"></i> KPI Tháng (Cán bộ Ban)
            </button>
            <button type="button" class="button button-sm ${mode === 'week' ? 'button-primary' : 'button-outline'}" id="btn-kpiv2-mode-week" style="border:none;">
              <i class="fa-solid fa-user-tie"></i> KPI Tuần (Chỉ huy trưởng)
            </button>
          </div>
          ${mode === 'month'
            ? mgr.renderMonthPickerHtml('kpiv2-month-picker', periodKey, savedMonthKeys)
            : `
              <div style="display: inline-flex; align-items: center; gap: 6px;">
                <label style="font-size:0.78rem; font-weight:700;">Tuần từ:</label>
                <input type="date" id="inp-kpiv2-week-start" value="${escapeHtml(periodObj.fromDate)}" style="padding:4px 8px; border:1px solid var(--border-color); border-radius:6px;">
                <span style="font-size:0.78rem;">→ ${escapeHtml(fmtDateVN(periodObj.toDate))}</span>
              </div>
            `}
          <span class="badge ${isLocked ? 'badge-success' : 'badge-warning'}" style="font-size:0.74rem;">
            ${isLocked ? 'Đã lưu kỳ' : (isSaved ? 'Đang chỉnh sửa' : 'Đang nhập')}
          </span>
        </div>

        <div class="office-toolbar-group">
          ${isLocked
            ? `<button type="button" id="btn-kpiv2-unlock-edit" class="button button-outline button-sm" style="color:#2563eb; border-color:#93c5fd;">
                <i class="fa-solid fa-pen-to-square"></i> Chỉnh sửa
              </button>`
            : `<button type="button" id="btn-kpiv2-save-period" class="button button-primary button-sm">
                <i class="fa-solid fa-floppy-disk"></i> ${isSaved ? 'Lưu &amp; Khóa' : 'Lưu kỳ KPI'}
              </button>`}
          <input type="file" id="inp-kpiv2-bulk-excel" accept=".xlsx,.xlsm,.xls" style="display: none;">
          <button type="button" id="btn-kpiv2-import-excel" class="button button-outline button-sm" style="color:#0284c7; border-color:#7dd3fc;" title="Nhập file Excel tổng hợp nhiều thành viên (cùng định dạng file xuất ra)">
            <i class="fa-solid fa-file-import"></i> Nhập file Excel
          </button>
          <button type="button" id="btn-kpiv2-export-excel" class="button button-sm" style="background:#059669; color:#fff;">
            <i class="fa-solid fa-file-excel"></i> Xuất file Excel
          </button>
          <button type="button" id="btn-kpiv2-export-pdf" class="button button-sm" style="background:#dc2626; color:#fff;">
            <i class="fa-solid fa-file-pdf"></i> Xuất PDF (${totalCount})
          </button>
        </div>
      </div>

      <!-- Lịch sử kỳ nhanh -->
      ${(mode === 'month' ? savedMonthKeys : savedWeekKeys).length > 0 ? `
        <div style="display:flex; align-items:center; flex-wrap:wrap; gap:6px; margin-bottom:12px;">
          <span style="font-size:0.76rem; color:var(--text-muted); font-weight:600;">Các kỳ đã tạo:</span>
          ${(mode === 'month' ? savedMonthKeys : savedWeekKeys).slice(0, 8).map((k) => {
            const p = mode === 'month' ? mgr.data.kpiV2.monthPeriods[k] : mgr.data.kpiV2.weekPeriods[k];
            const label = mode === 'month' ? `Tháng ${k.split('-')[1]}/${k.split('-')[0]}` : `${fmtDateVN(p?.fromDate)} - ${fmtDateVN(p?.toDate)}`;
            const active = k === periodKey;
            return `<button type="button" class="button button-sm ${active ? 'button-primary' : 'button-outline'} btn-kpiv2-pick-period" data-pkey="${escapeHtml(k)}" style="padding:2px 9px; font-size:0.74rem;">${escapeHtml(label)}</button>`;
          }).join('')}
        </div>
      ` : ''}

      <!-- PHẦN 1: BẢNG TỔNG HỢP BỘ PHẬN -->
      <div style="text-align: center; margin-bottom: 10px;">
        <div style="font-weight: 800; font-size: 0.98rem; color: var(--text-main);">BẢNG TỔNG HỢP VÀ ĐÁNH GIÁ KPI BỘ PHẬN / KHỐI (MẪU 2027)</div>
        <div style="font-size: 0.8rem; color: var(--text-muted);">
          Loại kỳ: <strong>${escapeHtml(periodObj.periodType)}</strong> • Kỳ đánh giá: Từ ngày <strong>${escapeHtml(fmtDateVN(periodObj.fromDate))}</strong> đến ngày <strong>${escapeHtml(fmtDateVN(periodObj.toDate))}</strong>
        </div>
      </div>

      <div class="office-grid-2" style="margin-bottom: 12px; padding: 10px 12px; background: var(--bg-card-subtle); border-radius: 8px;">
        <div class="office-field-group">
          <label>Tên Bộ phận / Khối</label>
          <input type="text" id="inp-kpiv2-dept-name" value="${escapeHtml(periodObj.deptName || '')}">
        </div>
        <div class="office-field-group">
          <label>Chỉ huy trưởng</label>
          <input type="text" id="inp-kpiv2-dept-lead" value="${escapeHtml(periodObj.deptLead || '')}">
        </div>
        <div class="office-field-group">
          <label>Kỳ đánh giá (Từ ngày – Đến ngày)</label>
          <div style="display:grid; grid-template-columns:1fr 1fr; gap:6px;">
            <input type="date" id="inp-kpiv2-from" value="${escapeHtml(periodObj.fromDate)}">
            <input type="date" id="inp-kpiv2-to" value="${escapeHtml(periodObj.toDate)}">
          </div>
        </div>
        <div style="display:grid; grid-template-columns:110px 1fr; gap:8px;">
          <div class="office-field-group">
            <label>Mã Dự án</label>
            <input type="text" id="inp-kpiv2-prj" value="${escapeHtml(periodObj.projectCode || 'CHC1')}" placeholder="CHC1">
          </div>
          <div class="office-field-group">
            <label>Trưởng Ban đầu tư và QLDA</label>
            <input type="text" id="inp-kpiv2-mgr" value="${escapeHtml(periodObj.directManager || '')}" placeholder="Trưởng Ban đầu tư và QLDA">
          </div>
        </div>
      </div>

      <div class="att-table-wrap" style="margin-bottom: 12px;">
        <table class="kpi-table">
          <thead>
            <tr>
              <th style="width: 44px;">STT</th>
              <th>Họ và tên</th>
              <th>Chức danh</th>
              <th style="width: 90px;">Mã NV</th>
              <th style="width: 110px;">Dự án</th>
              <th style="width: 110px;">Điểm CT</th>
              <th style="width: 96px;">Xếp loại</th>
              <th style="width: 90px;">Trễ hạn</th>
              <th>Nhận xét của Trưởng bộ phận</th>
            </tr>
          </thead>
          <tbody>
            ${empSummaries.map(({ idx, emp, form, st }) => {
              const isSel = emp.id === activeEmp?.id;
              return `
                <tr class="kpiv2-emp-row" data-emp-id="${escapeHtml(emp.id)}" style="cursor: pointer; ${isSel ? 'background: rgba(37,99,235,0.09);' : ''}">
                  <td style="text-align: center; font-weight: 700;">${idx}</td>
                  <td><strong>${escapeHtml(emp.name)}</strong></td>
                  <td>${escapeHtml(emp.role || '')}</td>
                  <td style="text-align: center;">${escapeHtml(emp.empCode || '')}</td>
                  <td style="text-align: center;">${escapeHtml(form.projectCode || periodObj.projectCode || 'CHC1')}</td>
                  <td style="text-align: center; font-weight: 800; color: var(--primary);">${st.isSubmitted ? st.officialScore.toFixed(2) : '—'}</td>
                  <td style="text-align: center;"><span class="badge" style="${getKpiV2GradeBadgeStyle(st.grade)}">${escapeHtml(st.grade)}</span></td>
                  <td style="text-align: center; color:${st.lateCount > 0 ? '#dc2626' : 'inherit'}; font-weight:700;">${st.lateCount}</td>
                  <td><input type="text" class="kpi-input-inline kpiv2-dept-note" data-emp-id="${escapeHtml(emp.id)}" value="${escapeHtml(form.deptHeadNote || '')}" placeholder="Nhận xét..."></td>
                </tr>
              `;
            }).join('')}
          </tbody>
        </table>
      </div>

      <!-- Thống kê cấp Bộ phận (Mục II Tổng hợp) -->
      <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 8px; margin-bottom: 12px;">
        <div style="padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card-subtle);">
          <div style="font-size: 0.72rem; color: var(--text-muted);">Tổng nhân sự / Chưa nộp</div>
          <div style="font-size: 0.96rem; font-weight: 800;">${totalCount} người <span style="color:#dc2626; font-size:0.8rem;">(${notSubmittedCount} chưa nộp)</span></div>
        </div>
        <div style="padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card-subtle);">
          <div style="font-size: 0.72rem; color: var(--text-muted);">Điểm BQ Bộ phận (${submittedSummaries.length} đã nộp)</div>
          <div style="font-size: 0.96rem; font-weight: 800; color: var(--primary);">${submittedSummaries.length > 0 ? avgDeptScore.toFixed(2) : '—'} <span class="badge" style="${getKpiV2GradeBadgeStyle(deptGrade)}">${deptGrade}</span></div>
        </div>
        <div style="padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card-subtle);">
          <div style="font-size: 0.72rem; color: var(--text-muted);">Tổng việc tồn / trễ hạn</div>
          <div style="font-size: 0.96rem; font-weight: 800; color: ${totalLateTasks > 0 ? '#dc2626' : '#059669'};">${totalLateTasks} việc</div>
        </div>
        <div style="padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card-subtle);">
          <div style="font-size: 0.72rem; color: var(--text-muted);">Phân bổ xếp loại</div>
          <div style="font-size: 0.76rem; font-weight: 700;">AA:${dist.AA} | A:${dist.A} | B:${dist.B} | C:${dist.C} | D:${dist.D} | CN:${dist['Chưa nộp']}</div>
        </div>
      </div>
    </div>

    <!-- PHẦN 2: PHIẾU KPI CÁ NHÂN -->
    ${activeEmp && activeForm && activeStats ? `
      <div class="office-card" style="margin-top: 14px;">
        <div class="office-toolbar" style="border-bottom: 1px solid var(--border-color); padding-bottom: 10px; margin-bottom: 12px;">
          <div>
            <h3 style="margin: 0; font-size: 0.98rem;">PHIẾU ĐÁNH GIÁ VÀ BÁO CÁO KPI CÁ NHÂN (${escapeHtml(periodObj.periodType.toUpperCase())})</h3>
            <div style="font-size: 0.78rem; color: var(--text-muted);">
              Cán bộ: <strong>${escapeHtml(activeEmp.name)}</strong> (${escapeHtml(activeEmp.role || '')}) • Kỳ: <strong>${escapeHtml(fmtDateVN(activeForm.fromDate))} – ${escapeHtml(fmtDateVN(activeForm.toDate))}</strong>
            </div>
          </div>
          <div class="office-toolbar-group">
            <label style="font-size: 0.78rem; font-weight: 600;">Cán bộ:</label>
            <select id="sel-kpiv2-emp" style="padding: 5px 10px; border: 1px solid var(--border-color); border-radius: 7px; background: var(--bg-card); color: var(--text-main);">
              ${targetEmployees.map((e) => `<option value="${escapeHtml(e.id)}" ${e.id === activeEmp.id ? 'selected' : ''}>${escapeHtml(e.name)} (${escapeHtml(e.role || '')})</option>`).join('')}
            </select>
            <button type="button" id="btn-kpiv2-random-a" class="button button-outline button-sm" style="color: #7c3aed; border-color: #c4b5fd;" title="Tự động chấm điểm đạt loại A (Sản lượng 80-120%, IPC = dự kiến, việc khác số nguyên) và lập kế hoạch kỳ tiếp theo">
              <i class="fa-solid fa-wand-magic-sparkles"></i> Random A
            </button>
            <input type="file" id="inp-kpiv2-raw-excel" accept=".xlsx,.xlsm,.xls" style="display: none;">
            <button type="button" id="btn-kpiv2-import-raw" class="button button-outline button-sm" style="color: #0284c7; border-color: #7dd3fc;" title="Upload file Excel KPI thô (.xlsx, .xlsm, .xls - gồm Mục I, II, III) để gán cho cán bộ đang chọn">
              <i class="fa-solid fa-file-import"></i> Nhập KPI thô (.xlsx/.xlsm)
            </button>
          </div>
        </div>

        <!-- Thông tin đầu phiếu & Bảng tính điểm chuẩn Mẫu 2 -->
        <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 10px; margin-bottom: 12px;">
          <div style="border: 1px solid var(--border-color); border-radius: 8px; padding: 10px; font-size: 0.8rem; display: grid; grid-template-columns: 1fr 1fr; gap: 6px;">
            <div>
              <label style="font-size:0.72rem; color:var(--text-muted);">Ngày báo cáo</label>
              <input type="date" class="form-control kpiv2-pfield" data-pfield="reportDate" value="${escapeHtml(activeForm.reportDate)}">
            </div>
            <div>
              <label style="font-size:0.72rem; color:var(--text-muted);">QL trực tiếp</label>
              <input type="text" class="form-control kpiv2-pfield" data-pfield="directManager" value="${escapeHtml(resolveKpiV2DirectManager(activeEmp, activeForm, periodObj, mgr.data.settings?.signers))}">
            </div>
            <div>
              <label style="font-size:0.72rem; color:var(--text-muted);">Từ ngày</label>
              <input type="date" class="form-control kpiv2-pfield" data-pfield="fromDate" value="${escapeHtml(activeForm.fromDate)}">
            </div>
            <div>
              <label style="font-size:0.72rem; color:var(--text-muted);">Đến ngày</label>
              <input type="date" class="form-control kpiv2-pfield" data-pfield="toDate" value="${escapeHtml(activeForm.toDate)}">
            </div>
            <div style="grid-column: 1 / -1; display:flex; align-items:center; justify-content:space-between; padding-top:4px;">
              <label style="display:inline-flex; align-items:center; gap:6px; cursor:pointer; font-weight:600;">
                <input type="checkbox" id="chk-kpiv2-submitted" ${activeStats.isSubmitted ? 'checked' : ''}> Đã nộp phiếu KPI
              </label>
              <span style="font-weight:700; color:${activeStats.isWeightValid ? '#059669' : '#dc2626'};">
                Tổng trọng số: ${activeStats.totalWeight}% (${activeStats.isWeightValid ? 'Đủ 100%' : 'Phải đủ 100%'})
                ${(() => {
                  const zCnt = activeStats.computedRows.filter((r) => (Number(r.weight) || 0) <= 0).length;
                  return zCnt > 0 ? `<span style="color:#d97706; margin-left:8px;"><i class="fa-solid fa-triangle-exclamation"></i> Có ${zCnt} việc trọng số = 0%</span>` : '';
                })()}
              </span>
            </div>
          </div>

          <div style="border: 1px solid var(--border-color); border-radius: 8px; padding: 10px; font-size: 0.79rem; display: grid; grid-template-columns: 1fr 90px; gap: 5px 10px; align-items: center;">
            <span>Điểm hoàn thành (Σ trọng số × % TH):</span>
            <strong style="text-align:right;">${activeStats.completionScore.toFixed(2)}</strong>
            <span>Số việc trễ hạn (−2đ/việc):</span>
            <strong style="text-align:right; color:${activeStats.lateCount > 0 ? '#dc2626' : 'inherit'};">${activeStats.lateCount} (−${activeStats.lateCount * 2}đ)</strong>
            <span>Số lỗi chưa đạt (−5đ/lỗi):</span>
            <input type="number" min="0" class="form-control kpiv2-pnum" data-pfield="errorsCount" value="${activeStats.errorsCount}" style="height:26px; text-align:right;">
            <span>Vắng giao ban (−2đ/lần):</span>
            <input type="number" min="0" class="form-control kpiv2-pnum" data-pfield="absentCount" value="${activeStats.absentCount}" style="height:26px; text-align:right;">
            <span>Quản lý điều chỉnh (±10đ):</span>
            <input type="number" min="-10" max="10" step="0.5" class="form-control kpiv2-pnum" data-pfield="managerAdj" value="${activeStats.managerAdj}" style="height:26px; text-align:right;">
            <strong style="color:var(--primary);">ĐIỂM CHÍNH THỨC / XẾP LOẠI:</strong>
            <div style="text-align:right; font-weight:800; font-size:0.92rem; color:var(--primary);">
              ${activeStats.officialScore.toFixed(2)} <span class="badge" style="${getKpiV2GradeBadgeStyle(activeStats.grade)}">${activeStats.grade}</span>
            </div>
          </div>
        </div>

        <!-- MỤC I -->
        <div style="display:flex; justify-content:space-between; align-items:center; margin:10px 0 6px 0; flex-wrap:wrap; gap:6px;">
          <strong style="font-size:0.86rem; color:var(--primary);">I. CÔNG VIỆC, NHIỆM VỤ ĐÃ THỰC HIỆN TRONG KỲ (được chấm điểm)</strong>
          <div style="display:flex; gap:6px; align-items:center;">
            ${prevPeriod ? `<button type="button" id="btn-kpiv2-pull-prev" class="button button-outline button-sm" style="padding:2px 9px; font-size:0.74rem;" title="Lấy lại các công việc dự kiến (Mục III) từ kỳ trước"><i class="fa-solid fa-clock-rotate-left"></i> Lấy từ KH kỳ trước</button>` : ''}
            <button type="button" id="btn-kpiv2-add-item" class="button button-outline button-sm" style="padding:2px 9px; font-size:0.74rem;"><i class="fa-solid fa-plus"></i> Thêm dòng</button>
          </div>
        </div>
        <div class="att-table-wrap" style="margin-bottom: 12px;">
          <table class="kpi-table" style="min-width: 960px;">
            <thead>
              <tr>
                <th style="width:38px;">STT</th>
                <th>Công việc / chỉ tiêu</th>
                <th style="width:92px;">Loại</th>
                <th style="width:82px;">ĐVT</th>
                <th style="width:78px;">Kế hoạch</th>
                <th style="width:78px;">Thực hiện</th>
                <th style="width:78px;">Trọng số %</th>
                <th style="width:72px;">% TH</th>
                <th style="width:64px;">Điểm</th>
                <th style="width:78px;">Trễ hạn</th>
                <th style="width:140px;">Ghi chú</th>
                <th style="width:42px;">Xóa</th>
              </tr>
            </thead>
            <tbody id="kpiv2-sec1-tbody">
              ${activeStats.computedRows.map((row, idx) => `
                <tr data-drag-idx="${idx}">
                  <td class="kpiv2-drag-handle" title="${isLocked ? '' : 'Kéo thả để sắp xếp thứ tự'}" style="text-align:center; ${isLocked ? '' : 'cursor:grab; user-select:none;'}">${!isLocked ? '<i class="fa-solid fa-grip-vertical" style="color:#94a3b8; margin-right:4px; font-size:0.72rem;"></i>' : ''}${idx + 1}</td>
                  <td><input type="text" class="kpi-input-inline kpiv2-item-inp" data-idx="${idx}" data-field="title" value="${escapeHtml(row.title || '')}" placeholder="Nhập tên công việc..."></td>
                  <td>
                    <select class="kpi-input-inline kpiv2-item-inp" data-idx="${idx}" data-field="category">
                      <option value="Chính" ${row.category === 'Chính' ? 'selected' : ''}>Chính</option>
                      <option value="Phụ" ${row.category === 'Phụ' ? 'selected' : ''}>Phụ</option>
                      <option value="Phát sinh" ${row.category === 'Phát sinh' ? 'selected' : ''}>Phát sinh</option>
                    </select>
                  </td>
                  <td><input type="text" class="kpi-input-inline kpiv2-item-inp" data-idx="${idx}" data-field="unit" value="${escapeHtml(row.unit || '')}"></td>
                  <td><input type="number" step="${(normStr(row.title || '').includes('san luong') || normStr(row.title || '').includes('ipc')) ? '0.01' : '1'}" class="kpi-input-inline kpi-input-num kpiv2-item-num" data-idx="${idx}" data-field="plan" value="${Number(row.plan) || 0}"></td>
                  <td><input type="number" step="${(normStr(row.title || '').includes('san luong') || normStr(row.title || '').includes('ipc')) ? '0.01' : '1'}" class="kpi-input-inline kpi-input-num kpiv2-item-num" data-idx="${idx}" data-field="actual" value="${Number(row.actual) || 0}"></td>
                  <td><input type="number" step="${(normStr(row.title || '').includes('san luong') || normStr(row.title || '').includes('ipc')) ? '0.5' : '1'}" class="kpi-input-inline kpi-input-num kpiv2-item-num" data-idx="${idx}" data-field="weight" value="${Number(row.weight) || 0}" ${(Number(row.weight) || 0) <= 0 ? 'style="border:1.5px solid #dc2626; background:#fef2f2; color:#dc2626; font-weight:700;" title="Cảnh báo: Trọng số đang bằng 0%"' : ''}></td>
                  <td style="text-align:center; font-weight:600;">${row.pct.toFixed(1)}%</td>
                  <td style="text-align:center; font-weight:700; color:var(--primary);">${row.score.toFixed(2)}</td>
                  <td>
                    <select class="kpi-input-inline kpiv2-item-inp" data-idx="${idx}" data-field="late">
                      <option value="Không" ${row.late !== 'Có' ? 'selected' : ''}>Không</option>
                      <option value="Có" ${row.late === 'Có' ? 'selected' : ''}>Có</option>
                    </select>
                  </td>
                  <td><textarea rows="${Math.max(1, String(row.note || '').split('\n').length)}" class="kpi-input-inline kpiv2-item-inp" data-idx="${idx}" data-field="note" style="resize:vertical; min-height:28px; line-height:1.35; padding:4px 6px; font-family:inherit;" oninput="this.style.height='auto';this.style.height=this.scrollHeight+'px'">${escapeHtml(row.note || '')}</textarea></td>
                  <td style="text-align:center;"><button type="button" class="button button-outline button-sm kpiv2-del-item" data-idx="${idx}" style="padding:2px 6px; color:#dc2626;"><i class="fa-solid fa-trash-can"></i></button></td>
                </tr>
              `).join('')}
            </tbody>
            <tfoot>
              <tr style="background:var(--bg-card-subtle); font-weight:700;">
                <td colspan="6" style="text-align:right;">Tổng trọng số / Chênh lệch so với 100%:</td>
                <td style="text-align:center;">
                  ${(() => {
                    const diff = Math.round((100 - activeStats.totalWeight) * 10) / 10;
                    if (Math.abs(diff) < 0.01) return `<span style="color:#059669;">100%</span><div style="font-size:0.7rem; color:#059669;">Đủ 100%</div>`;
                    return `<span style="color:#dc2626;">${activeStats.totalWeight}%</span><div style="font-size:0.7rem; color:#dc2626;">${diff > 0 ? `Thiếu ${diff}%` : `Thừa ${Math.abs(diff)}%`}</div>`;
                  })()}
                </td>
                <td></td>
                <td style="text-align:center; color:var(--primary);">${activeStats.completionScore.toFixed(2)}</td>
                <td style="text-align:center; color:${activeStats.lateCount > 0 ? '#dc2626' : 'inherit'};">${activeStats.lateCount}</td>
                <td colspan="2"></td>
              </tr>
            </tfoot>
          </table>
        </div>

        <!-- MỤC II -->
        <div style="display:flex; justify-content:space-between; align-items:center; margin:10px 0 6px 0;">
          <strong style="font-size:0.86rem; color:var(--primary);">II. KHÓ KHĂN, VƯỚNG MẮC; ĐỀ XUẤT KIẾN NGHỊ</strong>
          <button type="button" id="btn-kpiv2-add-issue" class="button button-outline button-sm" style="padding:2px 9px; font-size:0.74rem;"><i class="fa-solid fa-plus"></i> Thêm dòng</button>
        </div>
        <div class="att-table-wrap" style="margin-bottom: 12px;">
          <table class="kpi-table">
            <thead>
              <tr>
                <th style="width:42px;">STT</th>
                <th>Khó khăn, vướng mắc phát sinh</th>
                <th>Nguyên nhân tồn tại vướng mắc</th>
                <th>Kiến nghị</th>
                <th style="width:42px;">Xóa</th>
              </tr>
            </thead>
            <tbody>
              ${(activeForm.issues || []).map((iss, idx) => `
                <tr>
                  <td style="text-align:center;">${idx + 1}</td>
                  <td><input type="text" class="kpi-input-inline kpiv2-issue-inp" data-idx="${idx}" data-field="issue" value="${escapeHtml(iss.issue || '')}"></td>
                  <td><input type="text" class="kpi-input-inline kpiv2-issue-inp" data-idx="${idx}" data-field="cause" value="${escapeHtml(iss.cause || '')}"></td>
                  <td><input type="text" class="kpi-input-inline kpiv2-issue-inp" data-idx="${idx}" data-field="proposal" value="${escapeHtml(iss.proposal || '')}"></td>
                  <td style="text-align:center;"><button type="button" class="button button-outline button-sm kpiv2-del-issue" data-idx="${idx}" style="padding:2px 6px; color:#dc2626;"><i class="fa-solid fa-trash-can"></i></button></td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>

        <!-- MỤC III -->
        <div style="display:flex; justify-content:space-between; align-items:center; margin:10px 0 6px 0;">
          <strong style="font-size:0.86rem; color:var(--primary);">III. KẾ HOẠCH CÔNG VIỆC KỲ TIẾP THEO (Tổng trọng số dự kiến: ${activeStats.nextPlanWeight}%)
            ${(() => {
              const zNext = (activeForm.nextPlan || []).filter((np) => (Number(np.weight) || 0) <= 0).length;
              return zNext > 0 ? `<span style="color:#d97706; font-size:0.78rem; margin-left:8px;"><i class="fa-solid fa-triangle-exclamation"></i> Có ${zNext} việc trọng số = 0%</span>` : '';
            })()}
          </strong>
          <button type="button" id="btn-kpiv2-add-next" class="button button-outline button-sm" style="padding:2px 9px; font-size:0.74rem;"><i class="fa-solid fa-plus"></i> Thêm dòng</button>
        </div>
        <div class="att-table-wrap">
          <table class="kpi-table" style="min-width: 860px;">
            <thead>
              <tr>
                <th style="width:38px;">STT</th>
                <th>Công việc / chỉ tiêu</th>
                <th style="width:92px;">Loại</th>
                <th style="width:82px;">ĐVT</th>
                <th style="width:78px;">Kế hoạch</th>
                <th style="width:86px;">Trọng số %</th>
                <th style="width:110px;">Thời hạn</th>
                <th style="width:120px;">Người giao / PH</th>
                <th>Ghi chú</th>
                <th style="width:42px;">Xóa</th>
              </tr>
            </thead>
            <tbody id="kpiv2-sec3-tbody">
              ${(activeForm.nextPlan || []).map((np, idx) => `
                <tr data-drag-idx="${idx}">
                  <td class="kpiv2-drag-handle" title="${isLocked ? '' : 'Kéo thả để sắp xếp thứ tự'}" style="text-align:center; ${isLocked ? '' : 'cursor:grab; user-select:none;'}">${!isLocked ? '<i class="fa-solid fa-grip-vertical" style="color:#94a3b8; margin-right:4px; font-size:0.72rem;"></i>' : ''}${idx + 1}</td>
                  <td><input type="text" class="kpi-input-inline kpiv2-next-inp" data-idx="${idx}" data-field="title" value="${escapeHtml(np.title || '')}"></td>
                  <td>
                    <select class="kpi-input-inline kpiv2-next-inp" data-idx="${idx}" data-field="category">
                      <option value="Chính" ${np.category === 'Chính' ? 'selected' : ''}>Chính</option>
                      <option value="Phụ" ${np.category === 'Phụ' ? 'selected' : ''}>Phụ</option>
                      <option value="Phát sinh" ${np.category === 'Phát sinh' ? 'selected' : ''}>Phát sinh</option>
                    </select>
                  </td>
                  <td><input type="text" class="kpi-input-inline kpiv2-next-inp" data-idx="${idx}" data-field="unit" value="${escapeHtml(np.unit || '')}"></td>
                  <td><input type="number" step="${(normStr(np.title || '').includes('san luong') || normStr(np.title || '').includes('ipc')) ? '0.01' : '1'}" class="kpi-input-inline kpi-input-num kpiv2-next-num" data-idx="${idx}" data-field="plan" value="${Number(np.plan) || 0}"></td>
                  <td><input type="number" step="${(normStr(np.title || '').includes('san luong') || normStr(np.title || '').includes('ipc')) ? '0.5' : '1'}" class="kpi-input-inline kpi-input-num kpiv2-next-num" data-idx="${idx}" data-field="weight" value="${Number(np.weight) || 0}" ${(Number(np.weight) || 0) <= 0 ? 'style="border:1.5px solid #dc2626; background:#fef2f2; color:#dc2626; font-weight:700;" title="Cảnh báo: Trọng số đang bằng 0%"' : ''}></td>
                  <td><input type="text" class="kpi-input-inline kpiv2-next-inp" data-idx="${idx}" data-field="deadline" value="${escapeHtml(formatExcelDateVN(np.deadline))}"></td>
                  <td><input type="text" class="kpi-input-inline kpiv2-next-inp" data-idx="${idx}" data-field="assigner" value="${escapeHtml(np.assigner || '')}"></td>
                  <td><textarea rows="${Math.max(1, String(np.note || '').split('\n').length)}" class="kpi-input-inline kpiv2-next-inp" data-idx="${idx}" data-field="note" style="resize:vertical; min-height:28px; line-height:1.35; padding:4px 6px; font-family:inherit;" oninput="this.style.height='auto';this.style.height=this.scrollHeight+'px'">${escapeHtml(np.note || '')}</textarea></td>
                  <td style="text-align:center;"><button type="button" class="button button-outline button-sm kpiv2-del-next" data-idx="${idx}" style="padding:2px 6px; color:#dc2626;"><i class="fa-solid fa-trash-can"></i></button></td>
                </tr>
              `).join('')}
            </tbody>
            <tfoot>
              <tr style="background:var(--bg-card-subtle); font-weight:700;">
                <td colspan="5" style="text-align:right;">Tổng trọng số dự kiến / Chênh lệch 100%:</td>
                <td style="text-align:center;">
                  ${(() => {
                    const diff = Math.round((100 - activeStats.nextPlanWeight) * 10) / 10;
                    if (Math.abs(diff) < 0.01) return `<span style="color:#059669;">100%</span><div style="font-size:0.7rem; color:#059669;">Đủ 100%</div>`;
                    return `<span style="color:#dc2626;">${activeStats.nextPlanWeight}%</span><div style="font-size:0.7rem; color:#dc2626;">${diff > 0 ? `Thiếu ${diff}%` : `Thừa ${Math.abs(diff)}%`}</div>`;
                  })()}
                </td>
                <td colspan="4"></td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    ` : ''}
  `;

  // Khóa toàn bộ input/select/nút chỉnh sửa nếu kỳ đã lưu và chưa bấm "Chỉnh sửa"
  if (isLocked) {
    container.querySelectorAll('input, select, textarea').forEach((el) => {
      if (el.id === 'inp-kpiv2-week-start' || el.id === 'sel-kpiv2-emp') return;
      el.disabled = true;
    });
    ['#btn-kpiv2-random-a', '#btn-kpiv2-import-raw', '#btn-kpiv2-pull-prev', '#btn-kpiv2-add-item', '#btn-kpiv2-add-issue', '#btn-kpiv2-add-next'].forEach((sel) => {
      const btn = container.querySelector(sel);
      if (btn) btn.style.display = 'none';
    });
    container.querySelectorAll('.kpiv2-del-item, .kpiv2-del-issue, .kpiv2-del-next').forEach((btn) => {
      btn.style.display = 'none';
    });
  }

  // Bind events
  const rerender = () => renderKpiV2Tab(mgr, container);
  container.querySelector('#btn-kpiv2-mode-month')?.addEventListener('click', () => {
    mgr.kpiV2Mode = 'month';
    rerender();
  });
  container.querySelector('#btn-kpiv2-mode-week')?.addEventListener('click', () => {
    mgr.kpiV2Mode = 'week';
    rerender();
  });
  if (mode === 'month') {
    mgr.bindMonthPickerEvents(container, 'kpiv2-month-picker', savedMonthKeys, (newYm) => {
      mgr.selectedKpiV2Month = newYm;
      rerender();
    });
  } else {
    container.querySelector('#inp-kpiv2-week-start')?.addEventListener('change', (e) => {
      const val = e.target.value;
      if (val) {
        mgr.selectedKpiV2WeekStart = val;
        rerender();
      }
    });
  }

  container.querySelectorAll('.btn-kpiv2-pick-period').forEach((btn) => {
    btn.addEventListener('click', () => {
      const pk = btn.getAttribute('data-pkey');
      if (mode === 'month') mgr.selectedKpiV2Month = pk;
      else mgr.selectedKpiV2WeekStart = pk;
      rerender();
    });
  });

  const bindPeriodField = (sel, field) => {
    container.querySelector(sel)?.addEventListener('change', (e) => {
      periodObj[field] = e.target.value;
      mgr.saveLocal();
      rerender();
    });
  };
  bindPeriodField('#inp-kpiv2-dept-name', 'deptName');
  bindPeriodField('#inp-kpiv2-dept-lead', 'deptLead');
  bindPeriodField('#inp-kpiv2-from', 'fromDate');
  bindPeriodField('#inp-kpiv2-to', 'toDate');
  bindPeriodField('#inp-kpiv2-prj', 'projectCode');
  bindPeriodField('#inp-kpiv2-mgr', 'directManager');

  container.querySelectorAll('.kpiv2-dept-note').forEach((inp) => {
    inp.addEventListener('click', (e) => e.stopPropagation());
    inp.addEventListener('change', (e) => {
      const eid = inp.getAttribute('data-emp-id');
      if (eid && periodObj.personalForms[eid]) {
        periodObj.personalForms[eid].deptHeadNote = e.target.value;
        mgr.saveLocal();
      }
    });
  });

  container.querySelectorAll('.kpiv2-emp-row').forEach((tr) => {
    tr.addEventListener('click', () => {
      mgr.selectedKpiV2EmpId = tr.getAttribute('data-emp-id');
      rerender();
    });
  });

  container.querySelector('#sel-kpiv2-emp')?.addEventListener('change', (e) => {
    mgr.selectedKpiV2EmpId = e.target.value;
    rerender();
  });

  container.querySelector('#btn-kpiv2-unlock-edit')?.addEventListener('click', () => {
    mgr.kpiV2EditingKeys[editScopeKey] = true;
    mgr.showToast('Đã mở khóa chỉnh sửa kỳ KPI này.', 'info');
    if (typeof window.refreshGlobalTodoPanel === 'function') window.refreshGlobalTodoPanel();
    rerender();
  });

  container.querySelector('#btn-kpiv2-save-period')?.addEventListener('click', () => {
    periodObj.status = 'saved';
    mgr.kpiV2EditingKeys[editScopeKey] = false;
    mgr.saveLocal();
    mgr.showToast('Đã lưu và khóa kỳ KPI Mẫu 2027!', 'success');
    if (typeof window.refreshGlobalTodoPanel === 'function') window.refreshGlobalTodoPanel();
    rerender();
  });

  container.querySelector('#btn-kpiv2-random-a')?.addEventListener('click', () => {
    if (!activeForm || !activeEmp) return;
    const st = autoRandomKpiV2GradeA(activeForm, periodObj, activeEmp, mgr.data.settings?.signers);
    if (!st) {
      mgr.showToast('Chưa có công việc nào ở Mục I để chấm điểm Random A.', 'warning');
      return;
    }
    mgr.saveLocal();
    mgr.showToast(`Đã tự chấm KPI cho ${activeEmp.name}: ${st.officialScore.toFixed(2)} (${st.grade}) & lập kế hoạch kỳ tiếp theo!`, 'success');
    rerender();
  });

  // Upload file KPI thô (.xlsx)
  const rawInput = container.querySelector('#inp-kpiv2-raw-excel');
  container.querySelector('#btn-kpiv2-import-raw')?.addEventListener('click', () => rawInput?.click());
  rawInput?.addEventListener('change', async (e) => {
    const f = e.target.files?.[0];
    if (!f || !activeForm) return;
    try {
      const parsed = await parseRawKpiV2Excel(f);
      if (parsed.items.length === 0 && parsed.issues.length === 0 && parsed.nextPlan.length === 0) {
        mgr.showToast('Không tìm thấy dữ liệu Mục I, II, III trong file Excel.', 'warning');
        return;
      }
      if (parsed.items.length > 0) activeForm.items = parsed.items;
      if (parsed.issues.length > 0) activeForm.issues = parsed.issues;
      if (parsed.nextPlan.length > 0) activeForm.nextPlan = parsed.nextPlan;
      activeForm.submitted = true;
      mgr.saveLocal();
      const hasZeroW = [...(activeForm.items || []), ...(activeForm.nextPlan || [])].some((x) => (Number(x.weight) || 0) <= 0);
      mgr.showToast(`Đã nạp KPI thô cho ${activeEmp.name} (${parsed.items.length} việc Mục I, ${parsed.nextPlan.length} việc Mục III)!`, 'success');
      if (hasZeroW) {
        setTimeout(() => mgr.showToast('Cảnh báo: Có công việc đang có trọng số bằng 0%!', 'warning'), 350);
      }
      rerender();
    } catch (err) {
      mgr.showToast(`Lỗi đọc file KPI thô: ${err.message}`, 'error');
    } finally {
      e.target.value = '';
    }
  });

  if (activeForm) {
    container.querySelector('#chk-kpiv2-submitted')?.addEventListener('change', (e) => {
      activeForm.submitted = Boolean(e.target.checked);
      mgr.saveLocal();
      rerender();
    });
    container.querySelectorAll('.kpiv2-pfield').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const f = inp.getAttribute('data-pfield');
        if (f) {
          activeForm[f] = e.target.value;
          mgr.saveLocal();
          rerender();
        }
      });
    });
    container.querySelectorAll('.kpiv2-pnum').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const f = inp.getAttribute('data-pfield');
        if (f) {
          activeForm[f] = Number(e.target.value) || 0;
          mgr.saveLocal();
          rerender();
        }
      });
    });

    container.querySelector('#btn-kpiv2-add-item')?.addEventListener('click', () => {
      activeForm.items.push({ title: '', category: 'Chính', unit: '', plan: 1, actual: 1, weight: 0, late: 'Không', attachment: '', note: '' });
      activeForm.submitted = true;
      mgr.saveLocal();
      rerender();
    });
    container.querySelectorAll('.kpiv2-item-inp').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const idx = Number(inp.getAttribute('data-idx'));
        const f = inp.getAttribute('data-field');
        if (activeForm.items[idx] && f) {
          activeForm.items[idx][f] = e.target.value;
          activeForm.submitted = true;
          mgr.saveLocal();
          if (f === 'late') rerender();
        }
      });
    });
    container.querySelectorAll('.kpiv2-item-num').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const idx = Number(inp.getAttribute('data-idx'));
        const f = inp.getAttribute('data-field');
        if (activeForm.items[idx] && f) {
          const val = Number(e.target.value) || 0;
          activeForm.items[idx][f] = val;
          activeForm.submitted = true;
          mgr.saveLocal();
          if (f === 'weight' && val <= 0) {
            mgr.showToast('Cảnh báo: Trọng số công việc đang bằng 0%!', 'warning');
          }
          rerender();
        }
      });
    });
    container.querySelector('#btn-kpiv2-pull-prev')?.addEventListener('click', () => {
      if (!prevPeriod || !activeEmp) return;
      const prevItems = mapPrevNextPlanToItems(prevPeriod.personalForms?.[activeEmp.id]);
      if (prevItems.length === 0) {
        mgr.showToast('Kỳ trước chưa có công việc dự kiến nào ở Mục III cho cán bộ này.', 'warning');
        return;
      }
      activeForm.items = prevItems;
      mgr.saveLocal();
      mgr.showToast(`Đã lấy ${prevItems.length} công việc từ Mục III kỳ trước!`, 'success');
      rerender();
    });
    container.querySelectorAll('.kpiv2-del-item').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-idx'));
        activeForm.items.splice(idx, 1);
        mgr.saveLocal();
        rerender();
      });
    });

    container.querySelector('#btn-kpiv2-add-issue')?.addEventListener('click', () => {
      if (!Array.isArray(activeForm.issues)) activeForm.issues = [];
      activeForm.issues.push({ issue: '', cause: '', proposal: '' });
      mgr.saveLocal();
      rerender();
    });
    container.querySelectorAll('.kpiv2-issue-inp').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const idx = Number(inp.getAttribute('data-idx'));
        const f = inp.getAttribute('data-field');
        if (activeForm.issues[idx] && f) {
          activeForm.issues[idx][f] = e.target.value;
          mgr.saveLocal();
        }
      });
    });
    container.querySelectorAll('.kpiv2-del-issue').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-idx'));
        activeForm.issues.splice(idx, 1);
        mgr.saveLocal();
        rerender();
      });
    });

    container.querySelector('#btn-kpiv2-add-next')?.addEventListener('click', () => {
      if (!Array.isArray(activeForm.nextPlan)) activeForm.nextPlan = [];
      activeForm.nextPlan.push({ title: '', category: 'Chính', unit: '', plan: 1, weight: 0, deadline: '', assigner: '', note: '' });
      mgr.saveLocal();
      rerender();
    });
    container.querySelectorAll('.kpiv2-next-inp').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const idx = Number(inp.getAttribute('data-idx'));
        const f = inp.getAttribute('data-field');
        if (activeForm.nextPlan[idx] && f) {
          activeForm.nextPlan[idx][f] = e.target.value;
          mgr.saveLocal();
        }
      });
    });
    container.querySelectorAll('.kpiv2-next-num').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const idx = Number(inp.getAttribute('data-idx'));
        const f = inp.getAttribute('data-field');
        if (activeForm.nextPlan[idx] && f) {
          activeForm.nextPlan[idx][f] = Number(e.target.value) || 0;
          mgr.saveLocal();
          rerender();
        }
      });
    });
    container.querySelectorAll('.kpiv2-del-next').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-idx'));
        activeForm.nextPlan.splice(idx, 1);
        mgr.saveLocal();
        rerender();
      });
    });

    if (!isLocked) {
      const bindRowDragSort = (tbodySel, list) => {
        const tbody = container.querySelector(tbodySel);
        if (!tbody || !Array.isArray(list)) return;
        let dragFromIdx = null;
        const clearIndicators = () => {
          tbody.querySelectorAll('tr').forEach((r) => {
            r.style.opacity = '';
            r.style.borderTop = '';
            r.style.borderBottom = '';
          });
        };
        tbody.querySelectorAll('tr[data-drag-idx]').forEach((tr) => {
          const handle = tr.querySelector('.kpiv2-drag-handle');
          if (handle) {
            handle.addEventListener('mousedown', () => { tr.draggable = true; });
            handle.addEventListener('mouseup', () => { tr.draggable = false; });
          }
          tr.addEventListener('dragstart', (e) => {
            dragFromIdx = Number(tr.getAttribute('data-drag-idx'));
            tr.style.opacity = '0.45';
            if (e.dataTransfer) {
              e.dataTransfer.effectAllowed = 'move';
              e.dataTransfer.setData('text/plain', String(dragFromIdx));
            }
          });
          tr.addEventListener('dragend', () => {
            tr.draggable = false;
            dragFromIdx = null;
            clearIndicators();
          });
          tr.addEventListener('dragover', (e) => {
            if (dragFromIdx === null) return;
            e.preventDefault();
            const targetIdx = Number(tr.getAttribute('data-drag-idx'));
            tbody.querySelectorAll('tr').forEach((r) => { r.style.borderTop = ''; r.style.borderBottom = ''; });
            if (targetIdx < dragFromIdx) tr.style.borderTop = '2.5px solid #2563eb';
            else if (targetIdx > dragFromIdx) tr.style.borderBottom = '2.5px solid #2563eb';
          });
          tr.addEventListener('drop', (e) => {
            e.preventDefault();
            const toIdx = Number(tr.getAttribute('data-drag-idx'));
            if (dragFromIdx === null || Number.isNaN(toIdx) || dragFromIdx === toIdx) {
              clearIndicators();
              return;
            }
            const [moved] = list.splice(dragFromIdx, 1);
            list.splice(toIdx, 0, moved);
            mgr.saveLocal();
            rerender();
          });
        });
      };
      bindRowDragSort('#kpiv2-sec1-tbody', activeForm.items);
      bindRowDragSort('#kpiv2-sec3-tbody', activeForm.nextPlan);
    }
  }

  const bulkInput = container.querySelector('#inp-kpiv2-bulk-excel');
  container.querySelector('#btn-kpiv2-import-excel')?.addEventListener('click', () => {
    if (isLocked) {
      mgr.showToast('Kỳ KPI đang khóa. Vui lòng bấm "Chỉnh sửa" trước khi nhập file Excel.', 'warning');
      return;
    }
    bulkInput?.click();
  });
  bulkInput?.addEventListener('change', async (e) => {
    const f = e.target.files?.[0];
    if (!f) return;
    try {
      const result = await importBulkKpiV2Excel(f, periodObj, targetEmployees);
      if (result.importedRows.length === 0) {
        mgr.showToast('Không nạp được dữ liệu thành viên nào từ file Excel.', 'warning');
        openKpiV2ImportSummaryModal(result);
        return;
      }
      mgr.saveLocal();
      mgr.showToast(`Đã nhập KPI cho ${result.importedRows.length}/${result.totalEmployees} thành viên!`, 'success');
      rerender();
      openKpiV2ImportSummaryModal(result);
    } catch (err) {
      mgr.showToast(`Lỗi nhập file Excel tổng hợp: ${err.message}`, 'error');
    } finally {
      e.target.value = '';
    }
  });

  container.querySelector('#btn-kpiv2-export-excel')?.addEventListener('click', () => {
    exportKpiV2Excel(mgr, periodObj, targetEmployees);
  });
  container.querySelector('#btn-kpiv2-export-pdf')?.addEventListener('click', () => {
    openKpiV2PdfModal(mgr, periodObj, targetEmployees);
  });
}

export async function exportKpiV2Excel(mgr, periodObj, employees) {
  if (!window.ExcelJS) {
    mgr.showToast('Thư viện ExcelJS chưa sẵn sàng.', 'error');
    return;
  }
  try {
  const wb = new window.ExcelJS.Workbook();
  const thin = { style: 'thin', color: { argb: 'FF334155' } };
  const borderAll = { top: thin, left: thin, bottom: thin, right: thin };
  const fillHdr = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDEEBF7' } };
  const fillSec = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFBDD7EE' } };
  const fillLightWarn = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF9DCA4' } };
  const fillLightGreen = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } };

  const calcCenterAnchor = (widths, fromCol1, toCol1, imgWidthPx, startRow0, areaHeightPx, imgHeightPx) => {
    const colPx = (w) => Math.round((w || 10) * 7 + 5);
    let totalPx = 0;
    for (let c = fromCol1; c <= toCol1; c++) totalPx += colPx(widths[c - 1]);
    let leftPx = Math.max(0, (totalPx - imgWidthPx) / 2);
    let nativeCol = fromCol1 - 1;
    let nativeColOff = 0;
    for (let c = fromCol1; c <= toCol1; c++) {
      const wPx = colPx(widths[c - 1]);
      if (leftPx <= wPx || c === toCol1) {
        nativeCol = c - 1;
        nativeColOff = Math.round(Math.max(0, leftPx) * 9525);
        break;
      }
      leftPx -= wPx;
    }
    const topPx = Math.max(2, Math.round((areaHeightPx - imgHeightPx) / 2));
    return {
      nativeCol,
      nativeColOff,
      nativeRow: startRow0,
      nativeRowOff: Math.round(topPx * 9525),
    };
  };

  const companyLogo = getCompanyLogoDataUrl(mgr);
  let companyLogoImgId = null;
  let companyLogoDim = { width: 130, height: 42 };
  if (companyLogo && companyLogo.startsWith('data:image/')) {
    try {
      const ext = companyLogo.includes('image/png') ? 'png' : 'jpeg';
      companyLogoImgId = wb.addImage({ base64: companyLogo, extension: ext });
      companyLogoDim = await fitImageSizeFromDataUrl(companyLogo, 140, 44);
    } catch (_) {}
  }

  // Tạo map tên sheet duy nhất (tối đa 31 ký tự, không trùng) cho từng nhân viên
  const empSheetNames = new Map();
  const usedSheetNames = new Set(['TỔNG HỢP BỘ PHẬN']);
  employees.forEach((emp, idx) => {
    const base = String(emp.name || `NV_${idx + 1}`).replace(/[:\\/?*\[\]]/g, '').trim() || `NV_${idx + 1}`;
    let candidate = base.slice(0, 31);
    let suffix = 2;
    while (usedSheetNames.has(candidate)) {
      const s = ` (${suffix++})`;
      candidate = base.slice(0, 31 - s.length) + s;
    }
    usedSheetNames.add(candidate);
    empSheetNames.set(emp.id, candidate);
  });

  const sig = mgr.data.settings?.signers || {};
  const isWeekSummary = periodObj.periodType === 'Tuần';
  const sumLeadName = isWeekSummary
    ? (periodObj.directManager || sig.deptHeadName || 'Trịnh Thái Toàn')
    : (periodObj.deptLead || sig.directorName || 'Nguyễn Hiếu Thảo');
  const sumLeadSig = isWeekSummary ? (sig.deptHeadSig || '') : (sig.directorSig || '');

  // Sheet 1: TỔNG HỢP BỘ PHẬN
  const wsSum = wb.addWorksheet('TỔNG HỢP BỘ PHẬN');
  const sumColWidths = [6, 24, 20, 12, 14, 14, 12, 14, 30];
  wsSum.columns = sumColWidths.map((w) => ({ width: w }));
  wsSum.getRow(1).height = 22;
  wsSum.getRow(2).height = 20;
  wsSum.mergeCells('A1:D1');
  wsSum.getCell('A1').value = 'CÔNG TY CP VNCN E&C';
  wsSum.getCell('A1').font = { name: 'Times New Roman', size: 11, bold: true };
  wsSum.getCell('A1').alignment = { vertical: 'middle' };
  if (companyLogoImgId !== null) {
    wsSum.addImage(companyLogoImgId, { tl: { col: 8.35, row: 0.1 }, ext: companyLogoDim });
  }
  wsSum.mergeCells('A3:I3');
  wsSum.getCell('A3').value = 'BẢNG TỔNG HỢP VÀ ĐÁNH GIÁ KPI BỘ PHẬN / KHỐI';
  wsSum.getCell('A3').font = { name: 'Times New Roman', size: 13, bold: true };
  wsSum.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle' };

  wsSum.getCell('B5').value = `Tên Bộ phận / Khối: ${periodObj.deptName || ''}`;
  wsSum.getCell('F5').value = `Loại kỳ: ${periodObj.periodType || 'Tháng'}`;
  wsSum.getCell('B6').value = `Lãnh đạo phụ trách: ${periodObj.directManager || sig.deptHeadName || 'Trịnh Thái Toàn'}`;
  wsSum.getCell('F6').value = `Tổng số nhân sự: ${employees.length}`;
  wsSum.getCell('B7').value = `Kỳ đánh giá: ${fmtDateVN(periodObj.fromDate)} - ${fmtDateVN(periodObj.toDate)}`;

  wsSum.mergeCells('A9:I9');
  wsSum.getCell('A9').value = 'I. BẢNG TỔNG HỢP KẾT QUẢ ĐÁNH GIÁ KPI CÁC CÁ NHÂN TRONG BỘ PHẬN';
  for (let c = 1; c <= 9; c++) {
    const cell = wsSum.getCell(9, c);
    cell.fill = fillSec;
    cell.border = borderAll;
    cell.font = { name: 'Times New Roman', size: 11, bold: true };
  }

  const sumHeaders = ['STT', 'Họ và tên', 'Chức danh', 'Mã NV', 'Phụ trách / Dự án', 'Điểm chính thức', 'Xếp loại', 'Số việc tồn / chậm', 'Nhận xét của Trưởng bộ phận'];
  const rHdr = wsSum.addRow(sumHeaders);
  rHdr.eachCell((c) => {
    c.fill = fillHdr;
    c.border = borderAll;
    c.font = { name: 'Times New Roman', size: 10, bold: true };
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

  const sumStartRow = rHdr.number + 1;
  employees.forEach((emp, i) => {
    const form = periodObj.personalForms[emp.id];
    const st = computeKpiV2FormStats(form);
    const sName = empSheetNames.get(emp.id).replace(/'/g, "''");
    const rowNo = sumStartRow + i;
    const r = wsSum.addRow([
      i + 1,
      emp.name,
      emp.role || '',
      emp.empCode || '',
      form.projectCode || periodObj.projectCode || 'CHC1',
      st.isSubmitted ? { formula: `'${sName}'!C15`, result: st.officialScore } : '',
      { formula: `IF(F${rowNo}="","Chưa nộp",LOOKUP(F${rowNo},{0,50,70,80,95},{"D","C","B","A","AA"}))`, result: st.grade },
      { formula: `'${sName}'!C10`, result: st.lateCount },
      form.deptHeadNote || '',
    ]);
    r.eachCell((c, col) => {
      c.border = borderAll;
      c.font = { name: 'Times New Roman', size: 10 };
      c.alignment = { horizontal: [2, 3, 9].includes(col) ? 'left' : 'center', vertical: 'middle', wrapText: true };
      if (col === 6) c.numFmt = '0.00';
    });
  });
  const sumEndRow = sumStartRow + Math.max(0, employees.length - 1);

  // Bổ sung Mục II & III vào Sheet TỔNG HỢP BỘ PHẬN
  const submittedCount = employees.filter((e) => computeKpiV2FormStats(periodObj.personalForms[e.id]).isSubmitted).length;
  const notSubCount = employees.length - submittedCount;
  const avgDept = submittedCount > 0
    ? Math.round((employees.reduce((s, e) => {
        const st = computeKpiV2FormStats(periodObj.personalForms[e.id]);
        return s + (st.isSubmitted ? st.officialScore : 0);
      }, 0) / submittedCount) * 100) / 100
    : 0;
  const deptGrade = submittedCount > 0 ? getKpiV2Grade(avgDept, true) : 'Chưa nộp';
  const totalLate = employees.reduce((s, e) => s + computeKpiV2FormStats(periodObj.personalForms[e.id]).lateCount, 0);

  wsSum.addRow([]);
  const sec2Sum = wsSum.addRow(['II. THỐNG KÊ VÀ CHỈ SỐ TỔNG HỢP CẤP BỘ PHẬN']);
  wsSum.mergeCells(sec2Sum.number, 1, sec2Sum.number, 9);
  for (let c = 1; c <= 9; c++) {
    const cell = wsSum.getCell(sec2Sum.number, c);
    cell.fill = fillSec;
    cell.border = borderAll;
    cell.font = { name: 'Times New Roman', size: 11, bold: true };
  }

  const avgRowNo = sec2Sum.number + 3;
  [
    ['Tổng số nhân sự trong Bộ phận được đánh giá:', employees.length > 0 ? { formula: `COUNTA(B${sumStartRow}:B${sumEndRow})`, result: employees.length } : 0, '0'],
    ['Số người chưa nộp:', employees.length > 0 ? { formula: `COUNTIF(G${sumStartRow}:G${sumEndRow},"Chưa nộp")`, result: notSubCount } : 0, '0'],
    ['Điểm KPI bình quân toàn Bộ phận (trên số người đã nộp):', employees.length > 0 ? { formula: `IF(COUNTA(F${sumStartRow}:F${sumEndRow})>0,AVERAGE(F${sumStartRow}:F${sumEndRow}),"")`, result: submittedCount > 0 ? avgDept : '' } : '', '0.00'],
    ['Xếp loại chung của Bộ phận:', { formula: `IF(E${avgRowNo}="","Chưa nộp",LOOKUP(E${avgRowNo},{0,50,70,80,95},{"D","C","B","A","AA"}))`, result: deptGrade }, null],
    ['Tổng số lượt công việc tồn / chậm tiến độ:', employees.length > 0 ? { formula: `SUM(H${sumStartRow}:H${sumEndRow})`, result: totalLate } : 0, '0'],
  ].forEach(([lbl, val, fmt]) => {
    const r = wsSum.addRow([lbl, '', '', '', val]);
    wsSum.mergeCells(r.number, 1, r.number, 4);
    for (let c = 1; c <= 5; c++) {
      const cell = r.getCell(c);
      cell.border = borderAll;
      cell.font = { name: 'Times New Roman', size: 10, bold: c === 5 };
      cell.alignment = { horizontal: c === 5 ? 'center' : 'left', vertical: 'middle' };
      if (c === 5) cell.fill = fillLightGreen;
    }
    if (fmt) r.getCell(5).numFmt = fmt;
  });

  // Bảng Thống kê phân bổ xếp loại nhân sự
  wsSum.addRow([]);
  const distTitle = wsSum.addRow(['', 'Thống kê phân bổ xếp loại nhân sự:']);
  distTitle.getCell(2).font = { name: 'Times New Roman', size: 10, bold: true };
  const distHdr = wsSum.addRow(['', 'AA (95-100)', 'A (80-94)', 'B (70-79)', 'C (50-69)', 'D (<50)', 'Chưa nộp']);
  for (let c = 2; c <= 7; c++) {
    const cell = distHdr.getCell(c);
    cell.fill = fillSec;
    cell.border = borderAll;
    cell.font = { name: 'Times New Roman', size: 10, bold: true };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  }
  const gradeKeys = ['AA', 'A', 'B', 'C', 'D', 'Chưa nộp'];
  const gradeCounts = gradeKeys.map((gk) => employees.filter((e) => computeKpiV2FormStats(periodObj.personalForms[e.id]).grade === gk).length);
  const distValRow = wsSum.addRow([
    '',
    ...gradeKeys.map((gk, idx) => (employees.length > 0 ? { formula: `COUNTIF(G${sumStartRow}:G${sumEndRow},"${gk}")`, result: gradeCounts[idx] } : 0)),
  ]);
  for (let c = 2; c <= 7; c++) {
    const cell = distValRow.getCell(c);
    cell.border = borderAll;
    cell.font = { name: 'Times New Roman', size: 10, bold: true };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.numFmt = '0';
  }

  // Mục III trên Sheet TỔNG HỢP BỘ PHẬN
  wsSum.addRow([]);
  const sec3Sum = wsSum.addRow(['III. TỔNG HỢP VƯỚNG MẮC TRỌNG YẾU & ĐỀ XUẤT GỬI BAN TỔNG GIÁM ĐỐC']);
  wsSum.mergeCells(sec3Sum.number, 1, sec3Sum.number, 9);
  for (let c = 1; c <= 9; c++) {
    const cell = wsSum.getCell(sec3Sum.number, c);
    cell.fill = fillSec;
    cell.border = borderAll;
    cell.font = { name: 'Times New Roman', size: 11, bold: true };
  }
  const sec3Hdr = wsSum.addRow(['STT', 'Nội dung khó khăn, vướng mắc trọng yếu', '', '', '', 'Đề xuất kiến nghị giải quyết với Ban TGĐ', '', '', '']);
  wsSum.mergeCells(sec3Hdr.number, 2, sec3Hdr.number, 5);
  wsSum.mergeCells(sec3Hdr.number, 6, sec3Hdr.number, 9);
  for (let c = 1; c <= 9; c++) {
    const cell = sec3Hdr.getCell(c);
    cell.fill = fillHdr;
    cell.border = borderAll;
    cell.font = { name: 'Times New Roman', size: 10, bold: true };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  }
  const deptIssues = [];
  employees.forEach((emp) => {
    const form = periodObj.personalForms[emp.id];
    (form?.issues || []).forEach((iss) => {
      const txtIss = String(iss.issue || '').trim();
      const txtProp = String(iss.proposal || '').trim();
      if (txtIss || txtProp) {
        deptIssues.push({
          issue: txtIss ? `[${emp.name}] ${txtIss}` : '',
          proposal: txtProp,
        });
      }
    });
  });
  const issuesToWrite = deptIssues.length > 0 ? deptIssues : [{ issue: '', proposal: '' }];
  issuesToWrite.forEach((di, idx) => {
    const r = wsSum.addRow([deptIssues.length > 0 ? idx + 1 : '', di.issue, '', '', '', di.proposal, '', '', '']);
    wsSum.mergeCells(r.number, 2, r.number, 5);
    wsSum.mergeCells(r.number, 6, r.number, 9);
    for (let c = 1; c <= 9; c++) {
      const cell = r.getCell(c);
      cell.border = borderAll;
      cell.font = { name: 'Times New Roman', size: 10 };
      cell.alignment = { horizontal: c === 1 ? 'center' : 'left', vertical: 'middle', wrapText: true };
    }
  });

  wsSum.addRow([]);
  const sigSum = wsSum.addRow([
    'PHÒNG NHÂN SỰ & QHCC', '', '',
    'TRƯỞNG BAN ĐT & QLDA', '', '',
    'TRƯỞNG BỘ PHẬN LẬP BÁO CÁO', '', '',
  ]);
  wsSum.mergeCells(sigSum.number, 1, sigSum.number, 3);
  wsSum.mergeCells(sigSum.number, 4, sigSum.number, 6);
  wsSum.mergeCells(sigSum.number, 7, sigSum.number, 9);
  [1, 4, 7].forEach((colIdx) => {
    sigSum.getCell(colIdx).font = { name: 'Times New Roman', size: 10, bold: true };
    sigSum.getCell(colIdx).alignment = { horizontal: 'center', vertical: 'middle' };
  });

  const sumSigBlocks = [
    { from: 1, to: 3, sigData: sig.hrSig || '', name: sig.hrName || 'Đoàn Thu Thủy' },
    { from: 4, to: 6, sigData: sig.deptHeadSig || '', name: periodObj.directManager || sig.deptHeadName || 'Trịnh Thái Toàn' },
    { from: 7, to: 9, sigData: sumLeadSig || '', name: sumLeadName },
  ];
  const sumAreaH = 4 * Math.round(16 * (96 / 72));
  for (const blk of sumSigBlocks) {
    if (blk.sigData && String(blk.sigData).startsWith('data:image/')) {
      try {
        const tightSig = await prepareTightSignatureImage(blk.sigData, 120, 56);
        const imgId = wb.addImage({ base64: tightSig.dataUrl, extension: tightSig.ext });
        const tl = calcCenterAnchor(sumColWidths, blk.from, blk.to, tightSig.width, sigSum.number, sumAreaH, tightSig.height);
        wsSum.addImage(imgId, { tl, ext: { width: tightSig.width, height: tightSig.height } });
      } catch (_) {}
    }
  }
  for (let r = 0; r < 4; r++) wsSum.addRow([]).height = 16;
  const sigSumName = wsSum.addRow([
    sumSigBlocks[0].name, '', '',
    sumSigBlocks[1].name, '', '',
    sumSigBlocks[2].name, '', '',
  ]);
  wsSum.mergeCells(sigSumName.number, 1, sigSumName.number, 3);
  wsSum.mergeCells(sigSumName.number, 4, sigSumName.number, 6);
  wsSum.mergeCells(sigSumName.number, 7, sigSumName.number, 9);
  [1, 4, 7].forEach((colIdx) => {
    sigSumName.getCell(colIdx).font = { name: 'Times New Roman', size: 10, bold: true };
    sigSumName.getCell(colIdx).alignment = { horizontal: 'center', vertical: 'middle' };
  });

  // Các sheet cá nhân (theo đúng mẫu PHIẾU KPI CÁ NHÂN)
  const sigSizeCache = new Map();
  const uniqueSigs = new Set([sig.hrSig, sig.deptHeadSig, sig.directorSig]);
  employees.forEach((emp) => {
    if (typeof mgr.getEmployeeSignature === 'function') uniqueSigs.add(mgr.getEmployeeSignature(emp));
  });
  await Promise.all([...uniqueSigs].filter((s) => s && String(s).startsWith('data:image/')).map(async (s) => {
    sigSizeCache.set(s, await prepareTightSignatureImage(s, 120, 56));
  }));

  employees.forEach((emp) => {
    const form = periodObj.personalForms[emp.id];
    const st = computeKpiV2FormStats(form);
    const isCmd = isCommanderEmp(emp);
    const safeName = empSheetNames.get(emp.id);
    const ws = wb.addWorksheet(safeName);
    ws.columns = [
      { width: 5 },  // A: STT
      { width: 32 }, // B: Công việc / chỉ tiêu
      { width: 10 }, // C: Loại
      { width: 11 }, // D: ĐVT
      { width: 10 }, // E: Kế hoạch
      { width: 10 }, // F: Thực hiện
      { width: 10 }, // G: Trọng số
      { width: 11 }, // H: % hoàn thành
      { width: 9 },  // I: Điểm
      { width: 10 }, // J: Trễ hạn
      { width: 14 }, // K: File đính kèm
      { width: 22 }, // L: Ghi chú
    ];

    ws.getRow(1).height = 22;
    ws.getRow(2).height = 20;
    ws.mergeCells('A1:D1');
    ws.getCell('A1').value = 'CÔNG TY CP VNCN E&C';
    ws.getCell('A1').font = { name: 'Times New Roman', size: 11, bold: true };
    ws.getCell('A1').alignment = { vertical: 'middle' };
    if (companyLogoImgId !== null) {
      ws.addImage(companyLogoImgId, {
        tl: { col: 11.15, row: 0.1 },
        ext: companyLogoDim,
      });
    }

    ws.mergeCells('A3:L3');
    ws.getCell('A3').value = 'PHIẾU ĐÁNH GIÁ VÀ BÁO CÁO KPI CÁ NHÂN (NGÀY / TUẦN / THÁNG)';
    ws.getCell('A3').font = { name: 'Times New Roman', size: 13, bold: true };
    ws.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle' };

    const parseIsoDateUtc = (iso) => {
      const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
      return m ? new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]))) : fmtDateVN(iso);
    };
    const pType = periodObj.periodType || 'Tháng';
    const fromParts = String(form.fromDate || periodObj.fromDate || todayIso()).split('-');
    const baseYear = Number(fromParts[0]) || new Date().getFullYear();
    const defaultPeriodCode = pType === 'Tuần'
      ? `${fromParts[1] || '01'}${fromParts[2] || '01'}`
      : `${String(baseYear).slice(-2)}${fromParts[1] || '01'}`;

    // Khu vực cột phụ ngoài vùng in (N:Q): chọn Năm (O3) & Mã kỳ (O4), danh sách Mã kỳ Tuần (P) & Mã kỳ Tháng (Q)
    ws.getColumn(14).width = 10;
    ws.getColumn(15).width = 12;
    ws.getColumn(16).width = 13;
    ws.getColumn(17).width = 13;

    ws.getCell('N3').value = 'Năm:';
    ws.getCell('N3').font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell('N3').border = borderAll;
    ws.getCell('O3').value = baseYear;
    ws.getCell('O3').font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell('O3').alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getCell('O3').fill = fillHdr;
    ws.getCell('O3').border = borderAll;
    ws.getCell('O3').dataValidation = {
      type: 'list',
      allowBlank: false,
      formulae: ['"2025,2026,2027,2028,2029,2030"'],
    };

    ws.getCell('N4').value = 'Mã kỳ:';
    ws.getCell('N4').font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell('N4').border = borderAll;
    ws.getCell('O4').value = defaultPeriodCode;
    ws.getCell('O4').numFmt = '@';
    ws.getCell('O4').font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell('O4').alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getCell('O4').fill = fillHdr;
    ws.getCell('O4').border = borderAll;
    ws.getCell('O4').dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['=IF(G4="Tuần",$P$2:$P$55,$Q$2:$Q$13)'],
    };

    const nextCodeDefault = (() => {
      const nextBaseIso = pType === 'Tuần'
        ? addDaysIso(form.fromDate || periodObj.fromDate || todayIso(), 7)
        : (() => {
            const yr = Number(fromParts[0]) || new Date().getFullYear();
            const mo = Number(fromParts[1]) || 1;
            const d = new Date(yr, mo, 1);
            return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-01`;
          })();
      const np = nextBaseIso.split('-');
      return pType === 'Tuần' ? `${np[1]}${np[2]}` : `${np[0].slice(-2)}${np[1]}`;
    })();
    ws.getCell('N5').value = 'Mã kỳ tiếp:';
    ws.getCell('N5').font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell('N5').border = borderAll;
    ws.getCell('O5').value = {
      formula: 'IF(G4="Tuần",TEXT(C4-WEEKDAY(C4,2)+8,"mmdd"),IF(G4="Tháng",TEXT(EOMONTH(C4,0)+1,"yymm"),TEXT(C4+1,"mmdd")))',
      result: nextCodeDefault,
    };
    ws.getCell('O5').numFmt = '@';
    ws.getCell('O5').font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell('O5').alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getCell('O5').fill = fillLightGreen;
    ws.getCell('O5').border = borderAll;

    ws.getCell('P1').value = 'Mã kỳ Tuần';
    ws.getCell('P1').font = { name: 'Times New Roman', size: 9, bold: true, color: { argb: 'FF64748B' } };
    ws.getCell('P1').alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getCell('Q1').value = 'Mã kỳ Tháng';
    ws.getCell('Q1').font = { name: 'Times New Roman', size: 9, bold: true, color: { argb: 'FF64748B' } };
    ws.getCell('Q1').alignment = { horizontal: 'center', vertical: 'middle' };

    let curMonIso = getWeekMondayIso(`${baseYear}-01-01`);
    for (let w = 0; w < 54; w++) {
      const wRow = 2 + w;
      const monParts = curMonIso.split('-');
      const cCode = ws.getCell(wRow, 16);
      cCode.value = {
        formula: `TEXT(DATE($O$3,1,1)-WEEKDAY(DATE($O$3,1,1),2)+1+7*(ROW()-2),"mmdd")`,
        result: `${monParts[1]}${monParts[2]}`,
      };
      cCode.numFmt = '@';
      cCode.font = { name: 'Times New Roman', size: 9, color: { argb: 'FF64748B' } };
      cCode.alignment = { horizontal: 'center' };
      curMonIso = addDaysIso(curMonIso, 7);
    }

    for (let mIdx = 0; mIdx < 12; mIdx++) {
      const mRow = 2 + mIdx;
      const cCode = ws.getCell(mRow, 17);
      cCode.value = {
        formula: `RIGHT($O$3,2)&TEXT(ROW()-1,"00")`,
        result: `${String(baseYear).slice(-2)}${pad2(mIdx + 1)}`,
      };
      cCode.numFmt = '@';
      cCode.font = { name: 'Times New Roman', size: 9, color: { argb: 'FF64748B' } };
      cCode.alignment = { horizontal: 'center' };
    }

    const reportDateFormula = 'IF(G4="Tuần",IFERROR(DATE(O3,VALUE(LEFT(TEXT(O4,"0000"),2)),VALUE(RIGHT(TEXT(O4,"0000"),2)))+6,TODAY()),IF(G4="Tháng",IFERROR(EOMONTH(DATE(2000+VALUE(LEFT(TEXT(O4,"0000"),2)),VALUE(RIGHT(TEXT(O4,"0000"),2)),1),0),EOMONTH(TODAY(),0)),TODAY()))';
    const evalPeriodFormula = 'IF(G4="Ngày",TEXT(C4,"dd/mm/yyyy")&" - "&TEXT(C4,"dd/mm/yyyy"),IF(G4="Tuần",TEXT(C4-WEEKDAY(C4,2)+1,"dd/mm/yyyy")&" - "&TEXT(C4-WEEKDAY(C4,2)+7,"dd/mm/yyyy"),TEXT(DATE(YEAR(C4),MONTH(C4),1),"dd/mm/yyyy")&" - "&TEXT(EOMONTH(C4,0),"dd/mm/yyyy")))';

    const infoRows = [
      ['Ngày báo cáo:', { formula: reportDateFormula, result: parseIsoDateUtc(form.reportDate) }, 'Loại kỳ:', pType],
      ['Họ và tên:', emp.name, 'Dự án:', form.projectCode || periodObj.projectCode || 'CHC1'],
      ['Chức danh:', emp.role || '', 'QL trực tiếp:', resolveKpiV2DirectManager(emp, form, periodObj, sig)],
      ['Kỳ đánh giá (từ ngày – đến ngày):', { formula: evalPeriodFormula, result: `${fmtDateVN(form.fromDate)} - ${fmtDateVN(form.toDate)}` }, '', ''],
    ];
    infoRows.forEach((ir, idx) => {
      const rNo = 4 + idx;
      ws.mergeCells(rNo, 1, rNo, 2);
      ws.getCell(rNo, 1).value = ir[0];
      ws.mergeCells(rNo, 3, rNo, 5);
      ws.getCell(rNo, 3).value = ir[1];
      ws.getCell(rNo, 6).value = ir[2] || '';
      ws.mergeCells(rNo, 7, rNo, 12);
      ws.getCell(rNo, 7).value = ir[3] || '';
      for (let c = 1; c <= 12; c++) {
        const cell = ws.getCell(rNo, c);
        cell.border = borderAll;
        cell.font = { name: 'Times New Roman', size: 10, bold: c <= 2 || c === 6 };
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    });
    ws.getCell('C4').numFmt = 'dd/mm/yyyy';
    ws.getCell('G4').dataValidation = {
      type: 'list',
      allowBlank: false,
      formulae: ['"Ngày,Tuần,Tháng"'],
    };

    const itemStartRow = 19;
    const itemCount = Math.max(1, st.computedRows.length);
    const itemEndRow = itemStartRow + itemCount - 1;

    const summaryRows = [
      ['Tổng trọng số', { formula: `SUM(G${itemStartRow}:G${itemEndRow})`, result: st.totalWeight / 100 }, { formula: 'IF(ROUND(C8,4)=1,"Đủ 100%","Phải đảm bảo 100%")', result: st.isWeightValid ? 'Đủ 100%' : 'Phải đảm bảo 100%' }, '0%'],
      ['Điểm hoàn thành (Σ trọng số × % hoàn thành)', { formula: `SUM(I${itemStartRow}:I${itemEndRow})`, result: st.completionScore }, '', '0.00'],
      ['Số việc trễ hạn (−2 điểm/việc, chọn "Có" ở cột Trễ hạn)', { formula: `COUNTIF(J${itemStartRow}:J${itemEndRow},"Có")`, result: st.lateCount }, '', '0'],
      ['Số lỗi chưa đạt yêu cầu (−5 điểm/lỗi)', st.errorsCount, 'Nhập tay', '0'],
      ['Số lần vắng giao ban không lý do (−2 điểm/lần)', st.absentCount, 'Nhập tay', '0'],
      ['Điểm theo công thức', { formula: 'MAX(0,MIN(100,C9-2*C10-5*C11-2*C12))', result: st.formulaScore }, '', '0.00'],
      ['Quản lý điều chỉnh (tối đa ±10 điểm)', st.managerAdj, form.managerAdjReason || '(lý do)', '0.00'],
      ['ĐIỂM CHÍNH THỨC / XẾP LOẠI', { formula: 'MAX(0,MIN(100,C13+MAX(-10,MIN(10,C14))))', result: st.officialScore }, { formula: 'LOOKUP(C15,{0,50,70,80,95},{"D","C","B","A","AA"})', result: st.grade }, '0.00'],
    ];
    summaryRows.forEach((sr, idx) => {
      const rNo = 8 + idx;
      ws.mergeCells(rNo, 1, rNo, 2);
      ws.getCell(rNo, 1).value = sr[0];
      ws.getCell(rNo, 3).value = sr[1];
      ws.getCell(rNo, 3).numFmt = sr[3];
      ws.mergeCells(rNo, 4, rNo, 5);
      ws.getCell(rNo, 4).value = sr[2] || '';
      for (let c = 1; c <= 5; c++) {
        const cell = ws.getCell(rNo, c);
        cell.border = borderAll;
        const isMutedHint = c >= 4 && (idx === 0 || idx === 3 || idx === 4 || (idx === 6 && !form.managerAdjReason));
        cell.font = {
          name: 'Times New Roman',
          size: 10,
          bold: idx === 7 || (idx === 0 && c === 3),
          italic: isMutedHint,
          color: idx === 7
            ? { argb: 'FFFF0000' }
            : (isMutedHint ? { argb: 'FF808080' } : undefined),
        };
        cell.alignment = { horizontal: c >= 3 ? 'center' : 'left', vertical: 'middle' };
        if (idx === 7) cell.fill = fillSec;
        if ((idx === 3 || idx === 4) && c === 3) cell.fill = fillLightWarn;
        if (idx === 6 && c >= 3) cell.fill = fillLightWarn;
      }
    });

    // MỤC I
    const sec1Row = 17;
    ws.mergeCells(sec1Row, 1, sec1Row, 12);
    ws.getCell(sec1Row, 1).value = 'I. CÔNG VIỆC, NHIỆM VỤ ĐÃ THỰC HIỆN TRONG KỲ (được chấm điểm)';
    for (let c = 1; c <= 12; c++) {
      const cell = ws.getCell(sec1Row, c);
      cell.fill = fillSec;
      cell.border = borderAll;
      cell.font = { name: 'Times New Roman', size: 10, bold: true };
    }

    const h1Row = ws.getRow(18);
    ['STT', 'Công việc / chỉ tiêu', 'Loại', 'ĐVT', 'Kế hoạch', 'Thực hiện', 'Trọng số', '% hoàn thành', 'Điểm', 'Trễ hạn', 'File đính kèm (nếu có)', 'Ghi chú / nguyên nhân chưa đạt'].forEach((h, i) => {
      const cell = h1Row.getCell(i + 1);
      cell.value = h;
      cell.fill = fillHdr;
      cell.border = borderAll;
      cell.font = { name: 'Times New Roman', size: 10, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });

    const rowsToWrite = st.computedRows.length > 0 ? st.computedRows : [{ title: '', category: 'Chính', unit: '', plan: 0, actual: 0, weight: 0, pct: 0, score: 0, late: 'Không', attachment: '', note: '' }];
    rowsToWrite.forEach((row, idx) => {
      const rNo = itemStartRow + idx;
      const r = ws.getRow(rNo);
      r.getCell(1).value = idx + 1;
      r.getCell(2).value = row.title || '';
      r.getCell(3).value = row.category || 'Chính';
      r.getCell(4).value = row.unit || '';
      r.getCell(5).value = Number(row.plan) || 0;
      r.getCell(5).numFmt = '#,##0.00';
      r.getCell(6).value = Number(row.actual) || 0;
      r.getCell(6).numFmt = '#,##0.00';
      r.getCell(7).value = (Number(row.weight) || 0) / 100;
      r.getCell(7).numFmt = '0%';
      r.getCell(8).value = { formula: `IF(OR(B${rNo}="",E${rNo}="",E${rNo}=0),"",MIN(N(F${rNo})/E${rNo},1))`, result: (row.pct || 0) / 100 };
      r.getCell(8).numFmt = '0.0%';
      r.getCell(9).value = { formula: `IF(H${rNo}="","",G${rNo}*H${rNo}*100)`, result: row.score || 0 };
      r.getCell(9).numFmt = '0.00';
      r.getCell(10).value = row.late || 'Không';
      r.getCell(11).value = row.attachment || '';
      r.getCell(12).value = row.note || '';
      for (let c = 1; c <= 12; c++) {
        const cell = r.getCell(c);
        cell.border = borderAll;
        cell.font = { name: 'Times New Roman', size: 10 };
        cell.alignment = { horizontal: [2, 11, 12].includes(c) ? 'left' : 'center', vertical: 'middle', wrapText: true };
      }
    });

    const sumRowNo = itemEndRow + 1;
    const rCong = ws.getRow(sumRowNo);
    ws.mergeCells(sumRowNo, 1, sumRowNo, 6);
    rCong.getCell(1).value = 'Cộng';
    rCong.getCell(7).value = { formula: `SUM(G${itemStartRow}:G${itemEndRow})`, result: st.totalWeight / 100 };
    rCong.getCell(7).numFmt = '0%';
    rCong.getCell(9).value = { formula: `SUM(I${itemStartRow}:I${itemEndRow})`, result: st.completionScore };
    rCong.getCell(9).numFmt = '0.00';
    rCong.getCell(10).value = { formula: `COUNTIF(J${itemStartRow}:J${itemEndRow},"Có")`, result: st.lateCount };
    for (let c = 1; c <= 12; c++) {
      const cell = rCong.getCell(c);
      cell.fill = fillHdr;
      cell.border = borderAll;
      cell.font = { name: 'Times New Roman', size: 10, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    }

    // MỤC II
    let curRow = sumRowNo + 2;
    ws.mergeCells(curRow, 1, curRow, 12);
    ws.getCell(curRow, 1).value = 'II. KHÓ KHĂN, VƯỚNG MẮC; ĐỀ XUẤT KIẾN NGHỊ';
    for (let c = 1; c <= 12; c++) {
      const cell = ws.getCell(curRow, c);
      cell.fill = fillSec;
      cell.border = borderAll;
      cell.font = { name: 'Times New Roman', size: 10, bold: true };
    }
    curRow += 1;

    ws.mergeCells(curRow, 1, curRow, 3);
    ws.getCell(curRow, 1).value = 'Khó khăn, vướng mắc phát sinh';
    ws.mergeCells(curRow, 4, curRow, 9);
    ws.getCell(curRow, 4).value = 'Nguyên nhân tồn tại vướng mắc';
    ws.mergeCells(curRow, 10, curRow, 12);
    ws.getCell(curRow, 10).value = 'Kiến nghị';
    for (let c = 1; c <= 12; c++) {
      const cell = ws.getCell(curRow, c);
      cell.fill = fillHdr;
      cell.border = borderAll;
      cell.font = { name: 'Times New Roman', size: 10, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    }
    curRow += 1;

    const issueRows = Array.isArray(form.issues) && form.issues.length > 0 ? form.issues : [{ issue: '', cause: '', proposal: '' }];
    issueRows.forEach((iss) => {
      ws.mergeCells(curRow, 1, curRow, 3);
      ws.getCell(curRow, 1).value = iss.issue || '';
      ws.mergeCells(curRow, 4, curRow, 9);
      ws.getCell(curRow, 4).value = iss.cause || '';
      ws.mergeCells(curRow, 10, curRow, 12);
      ws.getCell(curRow, 10).value = iss.proposal || '';
      for (let c = 1; c <= 12; c++) {
        const cell = ws.getCell(curRow, c);
        cell.border = borderAll;
        cell.font = { name: 'Times New Roman', size: 10 };
        cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      }
      curRow += 1;
    });

    // MỤC III
    curRow += 1;
    ws.mergeCells(curRow, 1, curRow, 12);
    ws.getCell(curRow, 1).value = 'III. KẾ HOẠCH CÔNG VIỆC KỲ TIẾP THEO (không chấm điểm – là căn cứ để chấm kỳ sau)';
    for (let c = 1; c <= 12; c++) {
      const cell = ws.getCell(curRow, c);
      cell.fill = fillSec;
      cell.border = borderAll;
      cell.font = { name: 'Times New Roman', size: 10, bold: true };
    }
    curRow += 1;

    const h3Row = ws.getRow(curRow);
    h3Row.getCell(1).value = 'STT';
    h3Row.getCell(2).value = 'Công việc / chỉ tiêu';
    h3Row.getCell(3).value = 'Loại';
    h3Row.getCell(4).value = 'ĐVT';
    h3Row.getCell(5).value = 'Kế hoạch';
    h3Row.getCell(6).value = 'Trọng số dự kiến';
    ws.mergeCells(curRow, 7, curRow, 8);
    h3Row.getCell(7).value = 'Thời hạn hoàn thành';
    ws.mergeCells(curRow, 9, curRow, 10);
    h3Row.getCell(9).value = 'Người giao / phối hợp';
    ws.mergeCells(curRow, 11, curRow, 12);
    h3Row.getCell(11).value = 'Ghi chú';
    for (let c = 1; c <= 12; c++) {
      const cell = h3Row.getCell(c);
      cell.fill = fillHdr;
      cell.border = borderAll;
      cell.font = { name: 'Times New Roman', size: 10, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    }
    curRow += 1;

    const nextRows = Array.isArray(form.nextPlan) && form.nextPlan.length > 0 ? form.nextPlan : [{ title: '', category: 'Chính', unit: '', plan: 0, weight: 0, deadline: '', assigner: '', note: '' }];
    const nextStart = curRow;
    nextRows.forEach((np, idx) => {
      const r = ws.getRow(curRow);
      r.getCell(1).value = idx + 1;
      r.getCell(2).value = np.title || '';
      r.getCell(3).value = np.category || 'Chính';
      r.getCell(4).value = np.unit || '';
      r.getCell(5).value = Number(np.plan) || 0;
      r.getCell(5).numFmt = '#,##0.00';
      r.getCell(6).value = (Number(np.weight) || 0) / 100;
      r.getCell(6).numFmt = '0%';
      ws.mergeCells(curRow, 7, curRow, 8);
      r.getCell(7).value = formatExcelDateVN(np.deadline);
      r.getCell(7).numFmt = '@';
      ws.mergeCells(curRow, 9, curRow, 10);
      r.getCell(9).value = np.assigner || '';
      ws.mergeCells(curRow, 11, curRow, 12);
      r.getCell(11).value = np.note || '';
      for (let c = 1; c <= 12; c++) {
        const cell = r.getCell(c);
        cell.border = borderAll;
        cell.font = { name: 'Times New Roman', size: 10 };
        cell.alignment = { horizontal: [2, 11].includes(c) ? 'left' : 'center', vertical: 'middle', wrapText: true };
      }
      curRow += 1;
    });
    const nextEnd = curRow - 1;
    ws.mergeCells(curRow, 1, curRow, 5);
    ws.getCell(curRow, 1).value = 'Cộng trọng số dự kiến';
    ws.getCell(curRow, 6).value = { formula: `SUM(F${nextStart}:F${nextEnd})`, result: st.nextPlanWeight / 100 };
    ws.getCell(curRow, 6).numFmt = '0%';
    ws.mergeCells(curRow, 7, curRow, 12);
    for (let c = 1; c <= 12; c++) {
      const cell = ws.getCell(curRow, c);
      cell.fill = fillHdr;
      cell.border = borderAll;
      cell.font = { name: 'Times New Roman', size: 10, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    }

    // THÀNH PHẦN KÝ (merge rộng để không bị cắt tên; 4 dòng trống để chữ ký gọn và căn giữa chính xác theo độ rộng cột)
    curRow += 2;
    const colWidths = [5, 32, 10, 11, 10, 10, 10, 11, 9, 10, 14, 22];

    const cmdName = periodObj.deptLead || sig.directorName || 'Nguyễn Hiếu Thảo';
    const empSigImg = typeof mgr.getEmployeeSignature === 'function' ? mgr.getEmployeeSignature(emp) : '';
    const signerCols = isCmd
      ? [
          { from: 1, to: 4, role: 'Phòng Nhân sự và Quan hệ công chúng', name: sig.hrName || 'Đoàn Thu Thủy', img: sig.hrSig || '' },
          { from: 5, to: 8, role: 'Trưởng ban Đầu tư và Quản lý dự án', name: sig.deptHeadName || 'Trịnh Thái Toàn', img: sig.deptHeadSig || '' },
          { from: 9, to: 12, role: 'Người lập', name: emp.name, img: empSigImg || '' },
        ]
      : [
          { from: 1, to: 3, role: 'Phòng Nhân sự và Quan hệ công chúng', name: sig.hrName || 'Đoàn Thu Thủy', img: sig.hrSig || '' },
          { from: 4, to: 6, role: 'Trưởng ban Đầu tư và Quản lý dự án', name: sig.deptHeadName || 'Trịnh Thái Toàn', img: sig.deptHeadSig || '' },
          { from: 7, to: 9, role: 'Quản lý trực tiếp', name: resolveKpiV2DirectManager(emp, form, periodObj, sig), img: sig.directorSig || '' },
          { from: 10, to: 12, role: 'Người lập', name: emp.name, img: empSigImg || '' },
        ];

    ws.getRow(curRow).height = 28;
    for (let r = 1; r <= 4; r++) ws.getRow(curRow + r).height = 16;
    ws.getRow(curRow + 5).height = 22;
    const rowHpx = 16 * (96 / 72);
    signerCols.forEach((sc) => {
      ws.mergeCells(curRow, sc.from, curRow, sc.to);
      const rCell = ws.getCell(curRow, sc.from);
      rCell.value = sc.role;
      rCell.font = { name: 'Times New Roman', size: 10, bold: true };
      rCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

      if (sc.img && String(sc.img).startsWith('data:image/')) {
        try {
          const tight = sigSizeCache.get(sc.img) || { dataUrl: sc.img, width: 110, height: 52, ext: sc.img.includes('image/png') ? 'png' : 'jpeg' };
          const imgId = wb.addImage({ base64: tight.dataUrl, extension: tight.ext });
          const tl = calcCenterAnchor(colWidths, sc.from, sc.to, tight.width, curRow, 4 * rowHpx, tight.height);
          ws.addImage(imgId, {
            tl,
            ext: { width: tight.width, height: tight.height },
          });
        } catch (_) {}
      }

      ws.mergeCells(curRow + 5, sc.from, curRow + 5, sc.to);
      const nCell = ws.getCell(curRow + 5, sc.from);
      nCell.value = sc.name;
      nCell.font = { name: 'Times New Roman', size: 10, bold: true };
      nCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });

    ws.pageSetup = {
      paperSize: 9,
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      printArea: `A1:L${curRow + 5}`,
    };
  });

  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  const prjCode = String(periodObj.projectCode || mgr.data?.settings?.projectCode || 'CHC1').trim().replace(/[\\/:*?"<>|]/g, '_') || 'CHC1';
  const [fYear, fMonth] = String(periodObj.fromDate || '').split('-');
  const excelFileName = periodObj.periodType === 'Tháng' && fYear && fMonth
    ? `[${prjCode}] KPI tháng ${fMonth}-${fYear}.xlsx`
    : `[${prjCode}] KPI_${periodObj.periodType}_${periodObj.fromDate}.xlsx`;
  a.download = excelFileName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  } catch (err) {
    console.error('exportKpiV2Excel error:', err);
    mgr.showToast(`Lỗi xuất Excel: ${err.message}`, 'error');
  }
}

export function openKpiV2PdfModal(mgr, periodObj, employees) {
  const sig = mgr.data.settings?.signers || {};
  const isWeekSummary = periodObj.periodType === 'Tuần';
  const sumLeadName = isWeekSummary
    ? (periodObj.directManager || sig.deptHeadName || 'Trịnh Thái Toàn')
    : (periodObj.deptLead || sig.directorName || 'Nguyễn Hiếu Thảo');
  const sumLeadSig = isWeekSummary ? (sig.deptHeadSig || '') : (sig.directorSig || '');
  const hasDirectorSig = Boolean(sig.directorSig);
  const hasAllEmpSig = employees.length > 0 && employees.every((e) => Boolean(mgr.getEmployeeSignature?.(e)));

  const fromParts = String(periodObj.fromDate || todayIso()).split('-');
  const y = fromParts[0] || String(new Date().getFullYear());
  const m = fromParts[1] || pad2(new Date().getMonth() + 1);
  const yy = y.slice(-2);
  const sampleName = employees[0]?.name || 'Nguyen_Van_A';

  const signerNoteRows = [
    {
      label: `Phòng NS & QHCC (${sig.hrName || 'Đoàn Thu Thủy'})`,
      mainKey: 'hr',
      mainHasSig: false,
      mainDefaultOn: true,
      mainDefaultText: '3',
      initKey: 'hrInitial',
      initDefaultOn: true,
      initDefaultText: '2',
    },
    {
      label: `Trưởng ban ĐT & QLDA (${sig.deptHeadName || 'Trịnh Thái Toàn'})`,
      mainKey: 'deptHead',
      mainHasSig: false,
      mainDefaultOn: true,
      mainDefaultText: '1',
      initKey: 'deptHeadInitial',
      initDefaultOn: false,
      initDefaultText: '',
    },
    {
      label: `Quản lý trực tiếp / CHT (${periodObj.deptLead || sig.directorName || 'Nguyễn Hiếu Thảo'})`,
      mainKey: 'director',
      mainHasSig: hasDirectorSig,
      mainDefaultOn: !hasDirectorSig,
      mainDefaultText: '',
      initKey: 'directorInitial',
      initDefaultOn: false,
      initDefaultText: '',
    },
    {
      label: 'CBNV / Người lập',
      mainKey: 'employee',
      mainHasSig: hasAllEmpSig,
      mainDefaultOn: false,
      mainDefaultText: '',
      initKey: 'employeeInitial',
      initDefaultOn: false,
      initDefaultText: '',
    },
  ];

  document.getElementById('kpiv2-pdf-modal')?.remove();
  const modal = document.createElement('div');
  modal.id = 'kpiv2-pdf-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '11500';
  modal.innerHTML = `
    <div class="modal-content" style="max-width:600px; width:95%; padding:0; overflow:hidden; background:#fff; color:#0f172a; border-radius:12px;">
      <div style="padding:14px 18px; background:#f8fafc; border-bottom:1px solid #e2e8f0; display:flex; justify-content:space-between; align-items:center;">
        <h3 style="margin:0; font-size:1rem; font-weight:700; display:flex; align-items:center; gap:8px;">
          <i class="fa-solid fa-file-pdf" style="color:#dc2626;"></i> Tùy chọn Xuất PDF KPI Mẫu 2027 (${employees.length} cán bộ)
        </h3>
        <button type="button" class="btn-close-kv2pdf" style="border:none; background:transparent; color:#64748b; width:28px; height:28px; border-radius:6px; cursor:pointer; font-size:1.15rem;">&times;</button>
      </div>

      <div style="padding:16px 18px; background:#ffffff; display:flex; flex-direction:column; gap:12px; font-size:0.85rem; max-height:80vh; overflow-y:auto;">
        <label class="kv2-pdf-mode-card" data-mode="merged" style="display:flex; gap:10px; align-items:flex-start; padding:11px 14px; background:#eff6ff; border:1.5px solid #3b82f6; border-radius:8px; cursor:pointer;">
          <input type="radio" name="kv2-pdf-mode" value="merged" checked style="margin-top:3px; accent-color:#2563eb;">
          <div>
            <div style="font-weight:700; color:#0f172a;">Xuất gộp 1 file PDF tổng hợp (Tải về máy)</div>
            <div style="font-size:0.78rem; color:#475569; margin-top:2px;">Gồm Bảng tổng hợp bộ phận + Phiếu KPI cá nhân của ${employees.length} cán bộ.</div>
          </div>
        </label>

        <label class="kv2-pdf-mode-card" data-mode="separate" style="display:flex; gap:10px; align-items:flex-start; padding:11px 14px; background:#ffffff; border:1.5px solid #cbd5e1; border-radius:8px; cursor:pointer;">
          <input type="radio" name="kv2-pdf-mode" value="separate" style="margin-top:3px; accent-color:#2563eb;">
          <div style="flex:1; min-width:0;">
            <div style="font-weight:700; color:#0f172a;">Xuất lẻ file PDF từng người (Tự động tải về máy)</div>
            <div style="font-size:0.78rem; color:#475569; margin-top:2px;">Đặt tên tự động theo định dạng <code style="background:#f1f5f9; padding:1px 5px; border-radius:4px;">YYMM Họ và tên.pdf</code>:</div>
            <div id="kv2-pdf-sep-opts" style="margin-top:8px; padding:9px 11px; background:#f8fafc; border:1px solid #e2e8f0; border-radius:6px; display:flex; flex-direction:column; gap:6px; opacity:0.55; pointer-events:none;">
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;">
                <input type="checkbox" id="chk-kv2-sep-emp" checked style="accent-color:#2563eb;">
                <span>Phiếu KPI cá nhân: <code style="background:#eef2ff; color:#1e40af; padding:1px 5px; border-radius:4px;">${yy}${m} ${escapeHtml(sampleName)}.pdf</code></span>
              </label>
              <label style="display:flex; align-items:center; gap:7px; cursor:pointer;">
                <input type="checkbox" id="chk-kv2-sep-sum" style="accent-color:#2563eb;">
                <span>Kèm Bảng tổng hợp: <code style="background:#f1f5f9; color:#334155; padding:1px 5px; border-radius:4px;">${yy}${m} Bảng tổng hợp KPI.pdf</code></span>
              </label>
            </div>
          </div>
        </label>

        <div style="padding:10px 12px; background:#fffbeb; border:1px solid #fde68a; border-radius:8px; display:flex; flex-direction:column; gap:8px;">
          <label style="display:flex; align-items:center; gap:8px; cursor:pointer; font-size:0.82rem; color:#92400e; font-weight:700;">
            <input type="checkbox" id="chk-kv2-add-pdf-notes" checked style="accent-color:#d97706;">
            <span><i class="fa-solid fa-note-sticky"></i> Gắn Note vào các vị trí ký chính &amp; ký nháy trên file PDF</span>
          </label>
          <div style="font-size:0.75rem; color:#92400e;">Lưu ý: Chữ ký Phòng NS &amp; Trưởng ban ĐT&amp;QLDA không chèn ảnh trên PDF để ký trực tiếp.</div>
          <div id="kv2-pdf-note-cfg-box" style="padding-top:6px; border-top:1px dashed #fcd34d; font-size:0.77rem; color:#78350f;">
            <table style="width:100%; border-collapse:collapse;">
              <thead>
                <tr style="color:#92400e; font-weight:700; text-align:left;">
                  <th style="padding:3px 4px;">Thành phần ký</th>
                  <th style="padding:3px 4px; width:140px;">Ký chính</th>
                  <th style="padding:3px 4px; width:130px;">Ký nháy</th>
                </tr>
              </thead>
              <tbody>
                ${signerNoteRows.map((row) => `
                  <tr style="border-top:1px solid rgba(252,211,77,0.35);">
                    <td style="padding:5px 4px; font-weight:600;">${escapeHtml(row.label)}</td>
                    <td style="padding:5px 4px;">
                      ${row.mainHasSig
                        ? `<label style="display:inline-flex; align-items:center; gap:5px; opacity:0.55; cursor:not-allowed;" title="Đã có ảnh chữ ký trên PDF">
                            <input type="checkbox" class="chk-kv2-note-pos" data-note-key="${row.mainKey}" disabled>
                            <span style="font-size:0.72rem;">Đã có chữ ký</span>
                          </label>`
                        : `<div style="display:inline-flex; align-items:center; gap:5px;">
                            <input type="checkbox" class="chk-kv2-note-pos" data-note-key="${row.mainKey}" ${row.mainDefaultOn ? 'checked' : ''} style="accent-color:#d97706;">
                            <input type="text" class="inp-kv2-note-text" data-note-key="${row.mainKey}" value="${escapeHtml(row.mainDefaultText)}" placeholder="Note..." style="width:88px; padding:2px 6px; border:1px solid #fcd34d; border-radius:4px; background:#fff; font-size:0.76rem;">
                          </div>`
                      }
                    </td>
                    <td style="padding:5px 4px;">
                      <div style="display:inline-flex; align-items:center; gap:5px;">
                        <input type="checkbox" class="chk-kv2-note-pos" data-note-key="${row.initKey}" ${row.initDefaultOn ? 'checked' : ''} style="accent-color:#d97706;">
                        <input type="text" class="inp-kv2-note-text" data-note-key="${row.initKey}" value="${escapeHtml(row.initDefaultText)}" placeholder="Note..." style="width:88px; padding:2px 6px; border:1px solid #fcd34d; border-radius:4px; background:#fff; font-size:0.76rem;">
                      </div>
                    </td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </div>

        <div id="kv2-pdf-export-progress" style="display:none; padding:9px 12px; border-radius:6px; background:#eff6ff; border:1px solid #bfdbfe; color:#1d4ed8; font-size:0.8rem; font-weight:600;"></div>
      </div>

      <div style="padding:12px 18px; border-top:1px solid #e2e8f0; background:#f8fafc; display:flex; justify-content:flex-end; gap:8px;">
        <button type="button" class="button button-outline button-sm btn-close-kv2pdf">Hủy</button>
        <button type="button" id="kv2-btn-print-now" class="button button-primary button-sm" style="background:#dc2626; border-color:#dc2626;">
          <i class="fa-solid fa-file-pdf"></i> Tiến hành xuất PDF
        </button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);

  const closeModal = () => modal.remove();
  modal.querySelectorAll('.btn-close-kv2pdf').forEach((b) => b.addEventListener('click', closeModal));
  modal.addEventListener('click', (e) => { if (e.target === modal) closeModal(); });

  const sepBox = modal.querySelector('#kv2-pdf-sep-opts');
  modal.querySelectorAll('input[name="kv2-pdf-mode"]').forEach((r) => {
    r.addEventListener('change', () => {
      const mode = modal.querySelector('input[name="kv2-pdf-mode"]:checked')?.value || 'merged';
      const isSep = mode === 'separate';
      modal.querySelectorAll('.kv2-pdf-mode-card').forEach((card) => {
        const active = card.getAttribute('data-mode') === mode;
        card.style.background = active ? '#eff6ff' : '#ffffff';
        card.style.borderColor = active ? '#3b82f6' : '#cbd5e1';
      });
      if (sepBox) {
        sepBox.style.opacity = isSep ? '1' : '0.55';
        sepBox.style.pointerEvents = isSep ? 'auto' : 'none';
      }
    });
  });

  const noteCfgBox = modal.querySelector('#kv2-pdf-note-cfg-box');
  modal.querySelector('#chk-kv2-add-pdf-notes')?.addEventListener('change', (e) => {
    if (noteCfgBox) {
      noteCfgBox.style.opacity = e.target.checked ? '1' : '0.45';
      noteCfgBox.style.pointerEvents = e.target.checked ? 'auto' : 'none';
    }
  });

  const readNoteConfig = () => {
    const cfg = {};
    modal.querySelectorAll('.chk-kv2-note-pos').forEach((chk) => {
      const k = chk.getAttribute('data-note-key');
      const txt = modal.querySelector(`.inp-kv2-note-text[data-note-key="${k}"]`)?.value ?? '';
      cfg[k] = { enabled: Boolean(chk.checked), text: txt };
    });
    return cfg;
  };

  const cssText = `
    .pdf-page { width: 297mm; padding: 5.5mm 7mm; box-sizing: border-box; font-family: 'Times New Roman', serif; font-size: 10.5pt; line-height: 1.32; color: #111; background: #fff; }
    .pdf-page table { width: 100%; border-collapse: separate; border-spacing: 0; margin-top: 5px; border-top: 1px solid #334155; border-left: 1px solid #334155; }
    .pdf-page th, .pdf-page td { border-right: 1px solid #334155; border-bottom: 1px solid #334155; padding: 3.5px 5px; vertical-align: middle; word-break: break-word; white-space: normal; }
    .pdf-page th:first-child { padding-left: 2px; padding-right: 2px; text-align: center; white-space: nowrap; }
    .pdf-page thead th, .pdf-page tr.pdf-hdr td, .pdf-page tr.pdf-hdr th { background: #deebf7; font-weight: 700; text-align: center; }
    .pdf-page tr.pdf-sec-row td { background: #bdd7ee; font-weight: 700; text-align: left; font-size: 10.8pt; padding: 4px 6px; }
    .pdf-page table.kv2-sum-tbl { width: 45.10%; margin-top: 0; border-top: none; }
  `;

  const companyLogo = getCompanyLogoDataUrl(mgr);
  const logoHtml = companyLogo ? `<img src="${companyLogo}" alt="Logo" style="max-height:36px; max-width:125px; object-fit:contain;">` : '';
  const col12Group = `
    <colgroup>
      <col style="width:4.2%;"><col style="width:20.78%;"><col style="width:6.49%;"><col style="width:7.14%;">
      <col style="width:6.49%;"><col style="width:6.49%;"><col style="width:6.49%;"><col style="width:7.14%;">
      <col style="width:5.84%;"><col style="width:6.49%;"><col style="width:9.09%;"><col style="width:13.36%;">
    </colgroup>
  `;

  const fmtNumVN = (v, dec = 2) => (Number(v) || 0).toLocaleString('vi-VN', { minimumFractionDigits: dec, maximumFractionDigits: dec });

  const buildSummaryPageHtml = () => {
    const submittedCnt = employees.filter((e) => computeKpiV2FormStats(periodObj.personalForms[e.id]).isSubmitted).length;
    const notSubCnt = employees.length - submittedCnt;
    const avgDept = submittedCnt > 0
      ? employees.reduce((s, e) => {
          const st = computeKpiV2FormStats(periodObj.personalForms[e.id]);
          return s + (st.isSubmitted ? st.officialScore : 0);
        }, 0) / submittedCnt
      : 0;
    const deptGrade = submittedCnt > 0 ? getKpiV2Grade(avgDept, true) : 'Chưa nộp';
    const totalLate = employees.reduce((s, e) => s + computeKpiV2FormStats(periodObj.personalForms[e.id]).lateCount, 0);
    const gKeys = ['AA', 'A', 'B', 'C', 'D', 'Chưa nộp'];
    const gCounts = gKeys.map((gk) => employees.filter((e) => computeKpiV2FormStats(periodObj.personalForms[e.id]).grade === gk).length);
    const deptIssues = [];
    employees.forEach((emp) => {
      (periodObj.personalForms[emp.id]?.issues || []).forEach((iss) => {
        const t1 = String(iss.issue || '').trim();
        const t2 = String(iss.proposal || '').trim();
        if (t1 || t2) deptIssues.push({ issue: t1 ? `[${emp.name}] ${t1}` : '', proposal: t2 });
      });
    });
    const issRows = deptIssues.length > 0 ? deptIssues : [{ issue: '', proposal: '' }];

    const sumHeaderHtml = `
      <div style="display:flex; justify-content:space-between; align-items:center;">
        <div style="font-weight:bold; font-size:11.5pt;">CÔNG TY CP VNCN E&amp;C</div>
        ${logoHtml}
      </div>
      <h3 style="text-align:center; margin:2px 0; font-size:13.5pt;">BẢNG TỔNG HỢP VÀ ĐÁNH GIÁ KPI BỘ PHẬN / KHỐI</h3>
      <div style="display:grid; grid-template-columns:44% 56%; font-size:10pt; margin:4px 0;">
        <div style="text-align:left;">
          <div>Tên Bộ phận / Khối: <strong>${escapeHtml(periodObj.deptName || '')}</strong></div>
          <div>Lãnh đạo phụ trách: <strong>${escapeHtml(periodObj.directManager || sig.deptHeadName || 'Trịnh Thái Toàn')}</strong></div>
          <div>Kỳ đánh giá: ${escapeHtml(fmtDateVN(periodObj.fromDate))} – ${escapeHtml(fmtDateVN(periodObj.toDate))}</div>
        </div>
        <div style="text-align:left;">
          <div>Loại kỳ: <strong>${escapeHtml(periodObj.periodType || 'Tháng')}</strong></div>
          <div>Tổng số nhân sự: <strong>${employees.length}</strong></div>
        </div>
      </div>
    `;

    const sec1HeadColsHtml = `
      <tr>
        <th style="width:40px; white-space:nowrap;">STT</th>
        <th>Họ và tên</th>
        <th>Chức danh</th>
        <th style="width:66px;">Mã NV</th>
        <th style="width:58px;">Dự án</th>
        <th style="width:68px;">Điểm CT</th>
        <th style="width:62px;">Xếp loại</th>
        <th style="width:62px;">Trễ hạn</th>
        <th>Nhận xét của Trưởng bộ phận</th>
      </tr>
    `;
    const sumSec1HeadHtml = `<thead><tr class="pdf-sec-row"><td colspan="9">I. BẢNG TỔNG HỢP KẾT QUẢ ĐÁNH GIÁ KPI CÁC CÁ NHÂN TRONG BỘ PHẬN</td></tr>${sec1HeadColsHtml}</thead>`;
    const sumSec1ContHeadHtml = `<thead><tr class="pdf-sec-row"><td colspan="9">I. BẢNG TỔNG HỢP KẾT QUẢ ĐÁNH GIÁ KPI (TIẾP THEO)</td></tr>${sec1HeadColsHtml}</thead>`;

    const sumSec1RowHtmls = employees.map((emp, idx) => {
      const form = periodObj.personalForms[emp.id];
      const st = computeKpiV2FormStats(form);
      return `
        <tr>
          <td style="text-align:center;">${idx + 1}</td>
          <td>${escapeHtml(emp.name)}</td>
          <td>${escapeHtml(emp.role || '')}</td>
          <td style="text-align:center;">${escapeHtml(emp.empCode || '')}</td>
          <td style="text-align:center;">${escapeHtml(form.projectCode || periodObj.projectCode || 'CHC1')}</td>
          <td style="text-align:center; font-weight:bold;">${st.isSubmitted ? fmtNumVN(st.officialScore, 2) : ''}</td>
          <td style="text-align:center;">${escapeHtml(st.grade)}</td>
          <td style="text-align:center;">${st.lateCount}</td>
          <td>${escapeHtml(form.deptHeadNote || '')}</td>
        </tr>
      `;
    });

    const sumSec2Html = `
      <table style="font-size:10pt;">
        <tbody>
          <tr class="pdf-sec-row"><td colspan="6">II. THỐNG KÊ VÀ CHỈ SỐ TỔNG HỢP CẤP BỘ PHẬN</td></tr>
          <tr><td colspan="4">Tổng số nhân sự trong Bộ phận được đánh giá:</td><td colspan="2" style="text-align:center; font-weight:bold; background:#e2efda;">${employees.length}</td></tr>
          <tr><td colspan="4">Số người chưa nộp:</td><td colspan="2" style="text-align:center; font-weight:bold; background:#e2efda;">${notSubCnt}</td></tr>
          <tr><td colspan="4">Điểm KPI bình quân toàn Bộ phận (trên số người đã nộp):</td><td colspan="2" style="text-align:center; font-weight:bold; background:#e2efda;">${submittedCnt > 0 ? fmtNumVN(avgDept, 2) : ''}</td></tr>
          <tr><td colspan="4">Xếp loại chung của Bộ phận:</td><td colspan="2" style="text-align:center; font-weight:bold; background:#e2efda;">${escapeHtml(deptGrade)}</td></tr>
          <tr><td colspan="4">Tổng số lượt công việc tồn / chậm tiến độ:</td><td colspan="2" style="text-align:center; font-weight:bold; background:#e2efda;">${totalLate}</td></tr>
          <tr class="pdf-hdr"><td>AA (95-100)</td><td>A (80-94)</td><td>B (70-79)</td><td>C (50-69)</td><td>D (&lt;50)</td><td>Chưa nộp</td></tr>
          <tr>${gCounts.map((c) => `<td style="text-align:center; font-weight:bold;">${c}</td>`).join('')}</tr>
        </tbody>
      </table>
    `;

    const sumSec3Html = `
      <table style="font-size:10pt;">
        <thead>
          <tr class="pdf-sec-row"><td colspan="3">III. TỔNG HỢP VƯỚNG MẮC TRỌNG YẾU &amp; ĐỀ XUẤT GỬI BAN TỔNG GIÁM ĐỐC</td></tr>
          <tr><th style="width:40px; white-space:nowrap;">STT</th><th>Nội dung khó khăn, vướng mắc trọng yếu</th><th>Đề xuất kiến nghị giải quyết với Ban TGĐ</th></tr>
        </thead>
        <tbody>
          ${issRows.map((di, idx) => `
            <tr>
              <td style="text-align:center;">${deptIssues.length > 0 ? idx + 1 : '&nbsp;'}</td>
              <td>${escapeHtml(di.issue || '')}</td>
              <td>${escapeHtml(di.proposal || '')}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    `;

    const sumSigHtml = `
      <div style="display:grid; grid-template-columns:repeat(3, 1fr); gap:12px; margin-top:14px; text-align:center; font-size:10pt; page-break-inside:avoid;">
        <div>
          <div style="font-weight:bold;">PHÒNG NHÂN SỰ &amp; QHCC <span data-pdf-note-key="hrInitial" style="display:inline-block; width:10px; height:10px;"></span></div>
          <div data-pdf-note-key="hr" style="height:76px; display:flex; align-items:center; justify-content:center;">
            ${sig.hrSig ? `<img src="${sig.hrSig}" style="max-height:70px; max-width:165px; object-fit:contain;">` : ''}
          </div>
          <div style="font-weight:bold;">${escapeHtml(sig.hrName || 'Đoàn Thu Thủy')}</div>
        </div>
        <div>
          <div style="font-weight:bold;">TRƯỞNG BAN ĐT &amp; QLDA <span data-pdf-note-key="deptHeadInitial" style="display:inline-block; width:10px; height:10px;"></span></div>
          <div data-pdf-note-key="deptHead" style="height:76px; display:flex; align-items:center; justify-content:center;">
            ${sig.deptHeadSig ? `<img src="${sig.deptHeadSig}" style="max-height:70px; max-width:165px; object-fit:contain;">` : ''}
          </div>
          <div style="font-weight:bold;">${escapeHtml(periodObj.directManager || sig.deptHeadName || 'Trịnh Thái Toàn')}</div>
        </div>
        <div>
          <div style="font-weight:bold;">TRƯỞNG BỘ PHẬN LẬP BÁO CÁO <span data-pdf-note-key="directorInitial" style="display:inline-block; width:10px; height:10px;"></span></div>
          <div data-pdf-note-key="director" style="height:76px; display:flex; align-items:center; justify-content:center;">
            ${(periodObj.periodType === 'Tuần' ? sig.deptHeadSig : sig.directorSig) ? `<img src="${periodObj.periodType === 'Tuần' ? sig.deptHeadSig : sig.directorSig}" style="max-height:70px; max-width:165px; object-fit:contain;">` : ''}
          </div>
          <div style="font-weight:bold;">${escapeHtml(periodObj.periodType === 'Tuần' ? (periodObj.directManager || sig.deptHeadName || 'Trịnh Thái Toàn') : (periodObj.deptLead || sig.directorName || ''))}</div>
        </div>
      </div>
    `;

    return { sumHeaderHtml, sumSec1HeadHtml, sumSec1ContHeadHtml, sumSec1RowHtmls, sumSec2Html, sumSec3Html, sumSigHtml };
  };

  const paginateSummaryPagesSmart = (slotEl) => {
    const {
      sumHeaderHtml, sumSec1HeadHtml, sumSec1ContHeadHtml, sumSec1RowHtmls,
      sumSec2Html, sumSec3Html, sumSigHtml,
    } = buildSummaryPageHtml();

    const buildSumSec1 = (headHtml, rowsHtml) =>
      `<table style="font-size:9.8pt;">${headHtml}<tbody>${rowsHtml}</tbody></table>`;

    const fullSec1Html = buildSumSec1(sumSec1HeadHtml, sumSec1RowHtmls.join(''));
    const singleHtml = `<div class="pdf-page">${sumHeaderHtml}${fullSec1Html}${sumSec2Html}${sumSec3Html}${sumSigHtml}</div>`;

    slotEl.innerHTML = singleHtml;
    const pEl = slotEl.querySelector('.pdf-page');
    const paperH = (pEl.getBoundingClientRect().width * 210) / 297 || 793;
    if (pEl.scrollHeight <= paperH - 14) {
      return [singleHtml];
    }

    const measureH = (bodyHtml) => {
      slotEl.innerHTML = `<div class="pdf-page">${bodyHtml}</div>`;
      return slotEl.querySelector('.pdf-page').scrollHeight;
    };

    const stretchSumPage = (bodyHtml, clsName) => {
      slotEl.innerHTML = `<div class="pdf-page">${bodyHtml}</div>`;
      const mEl = slotEl.querySelector('.pdf-page');
      const rows = mEl.querySelectorAll('table tr').length || 10;
      const remainPx = Math.max(0, (paperH - 20) - mEl.scrollHeight);
      const maxPad = Math.min(8, Math.max(0, Math.floor(remainPx / (rows * 2))));
      for (let pad = maxPad; pad >= 1; pad--) {
        const styleTag = `<style>.${clsName} th, .${clsName} td { padding-top: ${3.5 + pad}px !important; padding-bottom: ${3.5 + pad}px !important; }</style>`;
        const candidate = `${styleTag}<div class="pdf-page ${clsName}">${bodyHtml}</div>`;
        slotEl.innerHTML = candidate;
        if (slotEl.querySelector('.pdf-page').scrollHeight <= paperH - 14) {
          return candidate;
        }
      }
      return `<div class="pdf-page">${bodyHtml}</div>`;
    };

    const pageChunks = [];
    let curBlocks = [sumHeaderHtml];

    // 1. Phân trang thông minh Bảng I nếu dài quá 1 trang
    if (measureH(`${curBlocks.join('')}${fullSec1Html}`) <= paperH - 16) {
      curBlocks.push(fullSec1Html);
    } else {
      let splitIdx = 0;
      for (let k = sumSec1RowHtmls.length - 1; k >= 1; k--) {
        const part = buildSumSec1(sumSec1HeadHtml, sumSec1RowHtmls.slice(0, k).join(''));
        if (measureH(`${curBlocks.join('')}${part}`) <= paperH - 16) {
          splitIdx = k;
          break;
        }
      }
      if (splitIdx > 0) {
        curBlocks.push(buildSumSec1(sumSec1HeadHtml, sumSec1RowHtmls.slice(0, splitIdx).join('')));
        pageChunks.push(curBlocks);
        curBlocks = [buildSumSec1(sumSec1ContHeadHtml, sumSec1RowHtmls.slice(splitIdx).join(''))];
      } else {
        pageChunks.push(curBlocks);
        curBlocks = [fullSec1Html];
      }
    }

    // 2. Ghép tuần tự Mục II, Mục III và Khối chữ ký — tràn thì tự sang trang mới
    [sumSec2Html, sumSec3Html, sumSigHtml].forEach((blockHtml) => {
      if (measureH(`${curBlocks.join('')}${blockHtml}`) <= paperH - 14) {
        curBlocks.push(blockHtml);
      } else {
        if (curBlocks.length > 0) pageChunks.push(curBlocks);
        curBlocks = [blockHtml];
      }
    });
    if (curBlocks.length > 0) pageChunks.push(curBlocks);

    // 3. Không bao giờ để trang cuối chỉ có mỗi khối chữ ký đứng trơ trọi:
    // Kéo block nội dung ngay trước đó (vd: Bảng III) sang đi cùng khối chữ ký
    if (pageChunks.length >= 2) {
      const lastChunk = pageChunks[pageChunks.length - 1];
      const prevChunk = pageChunks[pageChunks.length - 2];
      if (lastChunk.length === 1 && lastChunk[0] === sumSigHtml && prevChunk.length > 1) {
        const movedBlock = prevChunk.pop();
        lastChunk.unshift(movedBlock);
      }
    }

    return pageChunks.map((blocks, idx) => {
      const bodyHtml = blocks.join('');
      if (idx < pageChunks.length - 1) {
        return stretchSumPage(bodyHtml, `kv2-sum-p${idx}-stretch`);
      }
      return `<div class="pdf-page">${bodyHtml}</div>`;
    });
  };

  const buildEmpPageHtml = (emp) => {
    const form = periodObj.personalForms[emp.id];
    const st = computeKpiV2FormStats(form);
    const isCmd = isCommanderEmp(emp);
    const empSig = typeof mgr.getEmployeeSignature === 'function' ? mgr.getEmployeeSignature(emp) : '';
    const itemRows = st.computedRows.length > 0 ? st.computedRows : [{ title: '', category: 'Chính', unit: '', plan: 0, actual: 0, weight: 0, pct: 0, score: 0, late: 'Không', attachment: '', note: '' }];
    const issueRows = Array.isArray(form.issues) && form.issues.length > 0 ? form.issues : [{ issue: '', cause: '', proposal: '' }];
    const nextRows = Array.isArray(form.nextPlan) && form.nextPlan.length > 0 ? form.nextPlan : [{ title: '', category: 'Chính', unit: '', plan: 0, weight: 0, deadline: '', assigner: '', note: '' }];

    const headerTopHtml = `
      <div style="display:flex; justify-content:space-between; align-items:center;">
        <div style="font-weight:bold; font-size:11.5pt;">CÔNG TY CP VNCN E&amp;C</div>
        ${logoHtml}
      </div>
      <h3 style="text-align:center; margin:2px 0 4px 0; font-size:13.5pt;">PHIẾU ĐÁNH GIÁ VÀ BÁO CÁO KPI CÁ NHÂN (NGÀY / TUẦN / THÁNG)</h3>
      <table style="font-size:10pt; margin-top:2px; table-layout:fixed;">
        ${col12Group}
        <tbody>
          <tr>
            <td colspan="2" style="font-weight:bold;">Ngày báo cáo:</td>
            <td colspan="3">${escapeHtml(fmtDateVN(form.reportDate))}</td>
            <td style="font-weight:bold;">Loại kỳ:</td>
            <td colspan="6">${escapeHtml(periodObj.periodType || 'Tháng')}</td>
          </tr>
          <tr>
            <td colspan="2" style="font-weight:bold;">Họ và tên:</td>
            <td colspan="3">${escapeHtml(emp.name)}</td>
            <td style="font-weight:bold;">Dự án:</td>
            <td colspan="6">${escapeHtml(form.projectCode || periodObj.projectCode || 'CHC1')}</td>
          </tr>
          <tr>
            <td colspan="2" style="font-weight:bold;">Chức danh:</td>
            <td colspan="3">${escapeHtml(emp.role || '')}</td>
            <td style="font-weight:bold;">QL trực tiếp:</td>
            <td colspan="6">${escapeHtml(resolveKpiV2DirectManager(emp, form, periodObj, sig))}</td>
          </tr>
          <tr>
            <td colspan="2" style="font-weight:bold;">Kỳ đánh giá (từ ngày – đến ngày):</td>
            <td colspan="3">${escapeHtml(fmtDateVN(form.fromDate))} - ${escapeHtml(fmtDateVN(form.toDate))}</td>
            <td></td>
            <td colspan="6"></td>
          </tr>
        </tbody>
      </table>
      <table class="kv2-sum-tbl" style="font-size:10pt; table-layout:fixed;">
        <colgroup><col style="width:55.39%;"><col style="width:14.39%;"><col style="width:30.22%;"></colgroup>
        <tbody>
          <tr><td>Tổng trọng số</td><td style="text-align:center; font-weight:bold;">${st.totalWeight}%</td><td></td></tr>
          <tr><td>Điểm hoàn thành (Σ trọng số × % hoàn thành)</td><td style="text-align:center;">${fmtNumVN(st.completionScore, 2)}</td><td></td></tr>
          <tr><td>Số việc trễ hạn (−2 điểm/việc, chọn "Có" ở cột Trễ hạn)</td><td style="text-align:center;">${st.lateCount}</td><td></td></tr>
          <tr><td>Số lỗi chưa đạt yêu cầu (−5 điểm/lỗi)</td><td style="text-align:center; background:#f9dca4;">${st.errorsCount}</td><td></td></tr>
          <tr><td>Số lần vắng giao ban không lý do (−2 điểm/lần)</td><td style="text-align:center; background:#f9dca4;">${st.absentCount}</td><td></td></tr>
          <tr><td>Điểm theo công thức</td><td style="text-align:center;">${fmtNumVN(st.formulaScore, 2)}</td><td></td></tr>
          <tr><td>Quản lý điều chỉnh (tối đa ±10 điểm)</td><td style="text-align:center; background:#f9dca4;">${fmtNumVN(st.managerAdj, 2)}</td><td style="text-align:center; background:#f9dca4;">${escapeHtml(form.managerAdjReason || '')}</td></tr>
          <tr style="background:#bdd7ee; color:#dc2626; font-weight:bold;"><td>ĐIỂM CHÍNH THỨC / XẾP LOẠI</td><td style="text-align:center;">${fmtNumVN(st.officialScore, 2)}</td><td style="text-align:center;">${escapeHtml(st.grade)}</td></tr>
        </tbody>
      </table>
    `;

    const sec1TitleRowHtml = `<tr class="pdf-sec-row"><td colspan="12">I. CÔNG VIỆC, NHIỆM VỤ ĐÃ THỰC HIỆN TRONG KỲ (được chấm điểm)</td></tr>`;
    const sec1ColHeadHtml = `
      <tr>
        <th>STT</th><th>Công việc / chỉ tiêu</th><th>Loại</th><th>ĐVT</th>
        <th>Kế hoạch</th><th>Thực hiện</th><th>Trọng số</th>
        <th>% hoàn thành</th><th>Điểm</th><th>Trễ hạn</th>
        <th>File đính kèm (nếu có)</th><th>Ghi chú / nguyên nhân chưa đạt</th>
      </tr>
    `;
    const sec1HeadHtml = `<thead>${sec1TitleRowHtml}${sec1ColHeadHtml}</thead>`;
    const sec1ContHeadHtml = `<thead>${sec1ColHeadHtml}</thead>`;
    const sec1RowHtmls = itemRows.map((r, i) => `
      <tr>
        <td style="text-align:center;">${i + 1}</td>
        <td>${escapeHtml(r.title || '')}</td>
        <td style="text-align:center;">${escapeHtml(r.category || 'Chính')}</td>
        <td style="text-align:center;">${escapeHtml(r.unit || '')}</td>
        <td style="text-align:center;">${fmtNumVN(r.plan, 2)}</td>
        <td style="text-align:center;">${fmtNumVN(r.actual, 2)}</td>
        <td style="text-align:center;">${Number(r.weight) || 0}%</td>
        <td style="text-align:center;">${fmtNumVN(r.pct, 1)}%</td>
        <td style="text-align:center; font-weight:bold;">${fmtNumVN(r.score, 2)}</td>
        <td style="text-align:center;">${escapeHtml(r.late || 'Không')}</td>
        <td>${escapeHtml(r.attachment || '')}</td>
        <td style="white-space:pre-line;">${escapeHtml(r.note || '')}</td>
      </tr>
    `);
    const sec1TotalRowHtml = `
      <tr class="pdf-hdr">
        <td colspan="6">Cộng</td>
        <td>${st.totalWeight}%</td><td></td><td>${fmtNumVN(st.completionScore, 2)}</td><td>${st.lateCount}</td><td colspan="2"></td>
      </tr>
    `;

    const sec2Html = `
      <table class="kv2-sec2-tbl" style="font-size:10pt; table-layout:fixed;">
        ${col12Group}
        <thead>
          <tr class="pdf-sec-row"><td colspan="12">II. KHÓ KHĂN, VƯỚNG MẮC; ĐỀ XUẤT KIẾN NGHỊ</td></tr>
          <tr><th colspan="3">Khó khăn, vướng mắc phát sinh</th><th colspan="6">Nguyên nhân tồn tại vướng mắc</th><th colspan="3">Kiến nghị</th></tr>
        </thead>
        <tbody>
          ${issueRows.map((iss) => `
            <tr><td colspan="3">${escapeHtml(iss.issue || '')}&nbsp;</td><td colspan="6">${escapeHtml(iss.cause || '')}</td><td colspan="3">${escapeHtml(iss.proposal || '')}</td></tr>
          `).join('')}
        </tbody>
      </table>
    `;

    const sec3TitleRowHtml = `<tr class="pdf-sec-row"><td colspan="12">III. KẾ HOẠCH CÔNG VIỆC KỲ TIẾP THEO (không chấm điểm – là căn cứ để chấm kỳ sau)</td></tr>`;
    const sec3ColHeadHtml = `
      <tr>
        <th>STT</th><th>Công việc / chỉ tiêu</th><th>Loại</th><th>ĐVT</th>
        <th>Kế hoạch</th><th>Trọng số dự kiến</th><th colspan="2">Thời hạn hoàn thành</th>
        <th colspan="2">Người giao / phối hợp</th><th colspan="2">Ghi chú</th>
      </tr>
    `;
    const sec3HeadHtml = `<thead>${sec3TitleRowHtml}${sec3ColHeadHtml}</thead>`;
    const sec3ContHeadHtml = `<thead>${sec3ColHeadHtml}</thead>`;
    const nextRowHtmls = nextRows.map((np, i) => `
      <tr>
        <td style="text-align:center;">${i + 1}</td>
        <td>${escapeHtml(np.title || '')}</td>
        <td style="text-align:center;">${escapeHtml(np.category || 'Chính')}</td>
        <td style="text-align:center;">${escapeHtml(np.unit || '')}</td>
        <td style="text-align:center;">${fmtNumVN(np.plan, 2)}</td>
        <td style="text-align:center;">${Number(np.weight) || 0}%</td>
        <td colspan="2" style="text-align:center;">${escapeHtml(formatExcelDateVN(np.deadline))}</td>
        <td colspan="2" style="text-align:center;">${escapeHtml(np.assigner || '')}</td>
        <td colspan="2" style="white-space:pre-line;">${escapeHtml(np.note || '')}</td>
      </tr>
    `);
    const sec3TotalRowHtml = `
      <tr class="pdf-hdr">
        <td colspan="5">Cộng trọng số dự kiến</td><td>${st.nextPlanWeight}%</td><td colspan="6"></td>
      </tr>
    `;

    const sigBlockHtml = `
      <div style="display:grid; grid-template-columns:${isCmd ? '1fr 1fr 1fr' : '1fr 1fr 1fr 1fr'}; gap:8px; text-align:center; margin-top:14px; font-size:10pt; page-break-inside:avoid;">
        <div>
          <div style="font-weight:bold;">Phòng Nhân sự &amp; QHCC <span data-pdf-note-key="hrInitial" style="display:inline-block; width:10px; height:10px; vertical-align:middle;"></span></div>
          <div data-pdf-note-key="hr" style="height:76px; display:flex; align-items:center; justify-content:center;"></div>
          <div style="font-weight:bold;">${escapeHtml(sig.hrName || 'Đoàn Thu Thủy')}</div>
        </div>
        <div>
          <div style="font-weight:bold;">Trưởng ban ĐT &amp; QLDA <span data-pdf-note-key="deptHeadInitial" style="display:inline-block; width:10px; height:10px; vertical-align:middle;"></span></div>
          <div data-pdf-note-key="deptHead" style="height:76px; display:flex; align-items:center; justify-content:center;"></div>
          <div style="font-weight:bold;">${escapeHtml(sig.deptHeadName || 'Trịnh Thái Toàn')}</div>
        </div>
        ${!isCmd ? `
          <div>
            <div style="font-weight:bold;">Quản lý trực tiếp <span data-pdf-note-key="directorInitial" style="display:inline-block; width:10px; height:10px; vertical-align:middle;"></span></div>
            <div data-pdf-note-key="director" style="height:76px; display:flex; align-items:center; justify-content:center;">
              ${sig.directorSig ? `<img src="${sig.directorSig}" style="max-height:70px; max-width:165px; object-fit:contain;">` : ''}
            </div>
            <div style="font-weight:bold;">${escapeHtml(resolveKpiV2DirectManager(emp, form, periodObj, sig))}</div>
          </div>
        ` : ''}
        <div>
          <div style="font-weight:bold;">Người lập <span data-pdf-note-key="employeeInitial" style="display:inline-block; width:10px; height:10px; vertical-align:middle;"></span></div>
          <div data-pdf-note-key="employee" style="height:76px; display:flex; align-items:center; justify-content:center;">
            ${empSig ? `<img src="${empSig}" style="max-height:70px; max-width:165px; object-fit:contain;">` : ''}
          </div>
          <div style="font-weight:bold;">${escapeHtml(emp.name)}</div>
        </div>
      </div>
    `;

    return { headerTopHtml, sec1HeadHtml, sec1ContHeadHtml, sec1RowHtmls, sec1TotalRowHtml, sec2Html, sec3HeadHtml, sec3ContHeadHtml, nextRowHtmls, sec3TotalRowHtml, sigBlockHtml };
  };

  const paginateEmpPagesSmart = (slotEl, emp) => {
    const {
      headerTopHtml, sec1HeadHtml, sec1ContHeadHtml, sec1RowHtmls, sec1TotalRowHtml,
      sec2Html, sec3HeadHtml, sec3ContHeadHtml, nextRowHtmls, sec3TotalRowHtml, sigBlockHtml,
    } = buildEmpPageHtml(emp);

    const buildSec1Table = (headHtml, rowsHtml, includeTotal) =>
      `<table class="kv2-sec1-tbl" style="font-size:10pt; table-layout:fixed;">${col12Group}${headHtml}<tbody>${rowsHtml}${includeTotal ? sec1TotalRowHtml : ''}</tbody></table>`;
    const buildSec3Table = (headHtml, rowsHtml, includeTotal) =>
      `<table class="kv2-sec3-tbl" style="font-size:10pt; table-layout:fixed;">${col12Group}${headHtml}<tbody>${rowsHtml}${includeTotal ? sec3TotalRowHtml : ''}</tbody></table>`;

    const fullSec1Html = buildSec1Table(sec1HeadHtml, sec1RowHtmls.join(''), true);
    const fullSec3Html = buildSec3Table(sec3HeadHtml, nextRowHtmls.join(''), true);
    const singleHtml = `<div class="pdf-page">${headerTopHtml}${fullSec1Html}${sec2Html}${fullSec3Html}${sigBlockHtml}</div>`;

    slotEl.innerHTML = singleHtml;
    const pEl = slotEl.querySelector('.pdf-page');
    const paperH = (pEl.getBoundingClientRect().width * 210) / 297 || 793;
    if (pEl.scrollHeight <= paperH - 14) {
      return [singleHtml];
    }

    const measureH = (bodyHtml) => {
      slotEl.innerHTML = `<div class="pdf-page">${bodyHtml}</div>`;
      return slotEl.querySelector('.pdf-page').scrollHeight;
    };

    const stretchPage = (bodyHtml, clsName) => {
      slotEl.innerHTML = `<div class="pdf-page">${bodyHtml}</div>`;
      const mEl = slotEl.querySelector('.pdf-page');
      const rows = mEl.querySelectorAll('table tr').length || 10;
      const remainPx = Math.max(0, (paperH - 22) - mEl.scrollHeight);
      const maxPad = Math.min(6, Math.max(0, Math.floor(remainPx / (rows * 2))));
      for (let pad = maxPad; pad >= 1; pad--) {
        const styleTag = `<style>.${clsName} th, .${clsName} td { padding-top: ${2.5 + pad}px !important; padding-bottom: ${2.5 + pad}px !important; }</style>`;
        const candidate = `${styleTag}<div class="pdf-page ${clsName}">${bodyHtml}</div>`;
        slotEl.innerHTML = candidate;
        if (slotEl.querySelector('.pdf-page').scrollHeight <= paperH - 14) {
          return candidate;
        }
      }
      return `<div class="pdf-page">${bodyHtml}</div>`;
    };

    // Kiểm tra xem phần đầu + toàn bộ Bảng I có vừa trang 1 không
    if (measureH(`${headerTopHtml}${fullSec1Html}`) > paperH - 16) {
      // Bảng I bị tràn quá trang 1: tách Bảng I để giữ ít nhất 1 dòng dữ liệu + dòng Cộng sang trang 2
      let split1 = 0;
      for (let k = Math.max(0, sec1RowHtmls.length - 1); k >= 1; k--) {
        const part1 = buildSec1Table(sec1HeadHtml, sec1RowHtmls.slice(0, k).join(''), false);
        if (measureH(`${headerTopHtml}${part1}`) <= paperH - 16) {
          split1 = k;
          break;
        }
      }
      const p1Body = split1 > 0
        ? `${headerTopHtml}${buildSec1Table(sec1HeadHtml, sec1RowHtmls.slice(0, split1).join(''), false)}`
        : headerTopHtml;
      const page1Html = stretchPage(p1Body, 'kv2-p1-stretch');

      const sec1Rest = buildSec1Table(
        split1 > 0 ? sec1ContHeadHtml : sec1HeadHtml,
        sec1RowHtmls.slice(split1).join(''),
        true
      );
      const p2FullBody = `${sec1Rest}${sec2Html}${fullSec3Html}${sigBlockHtml}`;
      if (measureH(p2FullBody) <= paperH - 14) {
        return [page1Html, `<div class="pdf-page">${p2FullBody}</div>`];
      }

      // Nếu phần còn lại vẫn vượt quá trang 2: tách tiếp Bảng III (hoặc Bảng II + III) sang trang 3
      let split3 = nextRowHtmls.length;
      for (let k = nextRowHtmls.length - 1; k >= 0; k--) {
        const p3Part = k > 0 ? buildSec3Table(sec3HeadHtml, nextRowHtmls.slice(0, k).join(''), false) : '';
        if (measureH(`${sec1Rest}${sec2Html}${p3Part}`) <= paperH - 16) {
          split3 = k;
          break;
        }
        split3 = k;
      }
      if (split3 >= nextRowHtmls.length && nextRowHtmls.length > 0) {
        split3 = nextRowHtmls.length - 1;
      }

      let p2Body = '';
      let p3Prefix = '';
      if (split3 === 0) {
        if (measureH(`${sec1Rest}${sec2Html}`) <= paperH - 16) {
          p2Body = `${sec1Rest}${sec2Html}`;
          p3Prefix = '';
        } else {
          p2Body = sec1Rest;
          p3Prefix = sec2Html;
        }
      } else {
        p2Body = `${sec1Rest}${sec2Html}${buildSec3Table(sec3HeadHtml, nextRowHtmls.slice(0, split3).join(''), false)}`;
        p3Prefix = '';
      }
      const page2Html = stretchPage(p2Body, 'kv2-p2-stretch');
      const p3Sec3 = buildSec3Table(
        split3 > 0 ? sec3ContHeadHtml : sec3HeadHtml,
        nextRowHtmls.slice(split3).join(''),
        true
      );
      return [page1Html, page2Html, `<div class="pdf-page">${p3Prefix}${p3Sec3}${sigBlockHtml}</div>`];
    }

    // Trường hợp Bảng I vừa trọn trong trang 1: thử đặt Bảng II và đầu Bảng III vào trang 1
    let splitNextIdx = nextRowHtmls.length;
    for (let k = nextRowHtmls.length - 1; k >= 0; k--) {
      const part3 = k > 0 ? buildSec3Table(sec3HeadHtml, nextRowHtmls.slice(0, k).join(''), false) : '';
      if (measureH(`${headerTopHtml}${fullSec1Html}${sec2Html}${part3}`) <= paperH - 16) {
        splitNextIdx = k;
        break;
      }
      splitNextIdx = k;
    }
    if (splitNextIdx >= nextRowHtmls.length && nextRowHtmls.length > 0) {
      splitNextIdx = nextRowHtmls.length - 1;
    }

    let p1BodyBase = '';
    let p2Prefix = '';
    if (splitNextIdx === 0) {
      if (measureH(`${headerTopHtml}${fullSec1Html}${sec2Html}`) <= paperH - 16) {
        p1BodyBase = `${headerTopHtml}${fullSec1Html}${sec2Html}`;
        p2Prefix = '';
      } else {
        p1BodyBase = `${headerTopHtml}${fullSec1Html}`;
        p2Prefix = sec2Html;
      }
    } else {
      p1BodyBase = `${headerTopHtml}${fullSec1Html}${sec2Html}${buildSec3Table(sec3HeadHtml, nextRowHtmls.slice(0, splitNextIdx).join(''), false)}`;
      p2Prefix = '';
    }

    const page1Html = stretchPage(p1BodyBase, 'kv2-p1-stretch');
    const p2Sec3Head = splitNextIdx > 0 ? sec3ContHeadHtml : sec3HeadHtml;
    const p2Sec3 = buildSec3Table(p2Sec3Head, nextRowHtmls.slice(splitNextIdx).join(''), true);

    return [
      page1Html,
      `<div class="pdf-page">${p2Prefix}${p2Sec3}${sigBlockHtml}</div>`,
    ];
  };

  modal.querySelector('#kv2-btn-print-now')?.addEventListener('click', async () => {
    const mode = modal.querySelector('input[name="kv2-pdf-mode"]:checked')?.value || 'merged';
    const addPdfNotes = Boolean(modal.querySelector('#chk-kv2-add-pdf-notes')?.checked);
    const noteConfig = addPdfNotes ? readNoteConfig() : null;
    const confirmBtn = modal.querySelector('#kv2-btn-print-now');
    const progEl = modal.querySelector('#kv2-pdf-export-progress');

    const includeEmp = mode === 'merged' || Boolean(modal.querySelector('#chk-kv2-sep-emp')?.checked);
    const includeSum = mode === 'merged' || Boolean(modal.querySelector('#chk-kv2-sep-sum')?.checked);
    if (!includeEmp && !includeSum) {
      mgr.showToast('Vui lòng chọn ít nhất 1 loại file cần xuất!', 'warning');
      return;
    }

    if (confirmBtn) confirmBtn.disabled = true;
    const { host, slot } = mgr.createPdfRenderHost(cssText);
    try {
      const html2pdfLib = await mgr.ensureHtml2Pdf();
      const { PDFDocument } = await mgr.ensurePdfLib();

      const downloadBlob = (blob, fileName) => {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = fileName;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1500);
      };

      if (mode === 'merged') {
        const jobs = [];
        paginateSummaryPagesSmart(slot).forEach((pHtml, pIdx, arr) => {
          jobs.push({ label: arr.length > 1 ? `Bảng tổng hợp KPI (Trang ${pIdx + 1})` : 'Bảng tổng hợp KPI', html: pHtml });
        });
        employees.forEach((emp) => {
          paginateEmpPagesSmart(slot, emp).forEach((pHtml, pIdx, arr) => {
            jobs.push({ label: arr.length > 1 ? `${emp.name} (Trang ${pIdx + 1})` : emp.name, html: pHtml });
          });
        });
        const mergedDoc = await PDFDocument.create();
        for (let i = 0; i < jobs.length; i++) {
          if (progEl) {
            progEl.style.display = 'block';
            progEl.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Đang tạo file PDF tổng hợp (${i + 1}/${jobs.length}): <strong>${escapeHtml(jobs[i].label)}</strong>`;
          }
          const { blob, notes } = await mgr.renderSingleKpiPageToPdfBlob(html2pdfLib, slot, jobs[i].html, noteConfig, addPdfNotes);
          const srcDoc = await PDFDocument.load(await blob.arrayBuffer());
          const copiedPages = await mergedDoc.copyPages(srcDoc, srcDoc.getPageIndices());
          copiedPages.forEach((cp, pIdx) => {
            const added = mergedDoc.addPage(cp);
            if (addPdfNotes && pIdx === 0) mgr.appendNotesToPdfPage(mergedDoc, added, notes);
          });
        }
        const outBytes = await mergedDoc.save();
        const fileName = `${yy}${m} KPI_${periodObj.periodType || 'Thang'}.pdf`;
        downloadBlob(new Blob([outBytes], { type: 'application/pdf' }), fileName);
        mgr.showToast(`Đã xuất file ${fileName}!`, 'success');
      } else {
        const sepJobs = [];
        if (includeSum) sepJobs.push({ fileName: `${yy}${m} Bảng tổng hợp KPI.pdf`, pages: paginateSummaryPagesSmart(slot) });
        if (includeEmp) {
          employees.forEach((emp) => sepJobs.push({ fileName: `${yy}${m} ${emp.name}.pdf`, pages: paginateEmpPagesSmart(slot, emp) }));
        }
        for (let i = 0; i < sepJobs.length; i++) {
          if (progEl) {
            progEl.style.display = 'block';
            progEl.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Đang tạo & tải file ${i + 1}/${sepJobs.length}: <strong>${escapeHtml(sepJobs[i].fileName)}</strong>`;
          }
          const empDoc = await PDFDocument.create();
          for (const pHtml of sepJobs[i].pages) {
            const { blob, notes } = await mgr.renderSingleKpiPageToPdfBlob(html2pdfLib, slot, pHtml, noteConfig, addPdfNotes);
            const srcDoc = await PDFDocument.load(await blob.arrayBuffer());
            const copiedPages = await empDoc.copyPages(srcDoc, srcDoc.getPageIndices());
            copiedPages.forEach((cp, pIdx) => {
              const added = empDoc.addPage(cp);
              if (addPdfNotes && pIdx === 0) mgr.appendNotesToPdfPage(empDoc, added, notes);
            });
          }
          const bytes = await empDoc.save();
          downloadBlob(new Blob([bytes], { type: 'application/pdf' }), sepJobs[i].fileName);
          await new Promise((r) => setTimeout(r, 180));
        }
        mgr.showToast(`Đã xuất ${sepJobs.length} file PDF lẻ!`, 'success');
      }
      closeModal();
    } catch (err) {
      console.error('Lỗi xuất PDF KPI Mẫu 2:', err);
      mgr.showToast(`Lỗi xuất PDF: ${err.message || err}`, 'error');
      if (confirmBtn) confirmBtn.disabled = false;
    } finally {
      host.remove();
    }
  });
}
