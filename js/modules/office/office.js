/**
 * MAIO — Phân hệ Quản lý Văn phòng
 * Chức năng:
 *  - 01. Chấm công & Chấm ăn ca theo tháng (lưu lịch sử & xuất Excel theo mẫu kèm ảnh chữ ký)
 *  - 02. KPI Tuần (Bảng tổng hợp + Đánh giá chi tiết từng nhân sự & xuất Excel theo mẫu)
 *  - 03. KPI Tháng (Bảng tổng hợp xếp loại + Bảng đánh giá chi tiết từng nhân sự & xuất Excel)
 *  - 04. Thiết lập & Dữ liệu đầu vào (Công ty, Dự án, Địa điểm, Nhân sự, STK, Ngân hàng, Người ký & Chữ ký)
 *  - Tự động lưu LocalStorage theo tài khoản & đồng bộ lên MAIO_Data/02_QuanLy_VanPhong/office_data.json
 */

import { gdrive } from '../../core/gdrive.js?v=6.9';
import { renderKpiV2Tab } from './kpi-v2.js?v=5.17';

const ATT_CODES = [
  { code: 'x', label: 'x — Đi làm (1 công)', short: 'x' },
  { code: '/', label: '/ — Làm nửa ngày (0.5)', short: '/' },
  { code: 'P', label: 'P — Nghỉ có phép', short: 'P' },
  { code: 'N', label: 'N — Nghỉ cả ngày', short: 'N' },
  { code: 'NL', label: 'NL — Nghỉ lễ, tết', short: 'NL' },
  { code: 'NH', label: 'NH — Nghỉ hè công ty', short: 'NH' },
  { code: '', label: 'Trống — CN / Không ăn ca', short: 'Xóa' },
];

const WEEKDAY_LABELS = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];

const DEFAULT_KPI_GRADING_SCALE = [
  { label: 'AA', minScore: 95, desc: 'Xuất sắc (95 ÷ 100)' },
  { label: 'A', minScore: 80, desc: 'Hoàn thành tốt (80 ÷ 94)' },
  { label: 'B', minScore: 70, desc: 'Hoàn thành (70 ÷ 79)' },
  { label: 'C', minScore: 50, desc: 'Cần cố gắng (50 ÷ 69)' },
  { label: 'D', minScore: 0, desc: 'Không đạt (< 50)' },
];

const DEFAULT_KPI_EVAL_CONFIG = {
  qtyMax: 35,
  qualMax: 35,
  timeMax: 10,
  ruleMax: 10,
  coopMax: 10,
  skipGradeForDirector: false,
};

function todayIso() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function currentMonthIso() {
  return todayIso().slice(0, 7);
}

function pad2(n) {
  return String(n).padStart(2, '0');
}

function colLetter(colNumber) {
  let n = Number(colNumber);
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function getDaysInMonth(ym) {
  const [y, m] = String(ym || currentMonthIso()).split('-').map(Number);
  if (!y || !m) return 30;
  return new Date(y, m, 0).getDate();
}

function getDayOfWeekLabel(ym, day) {
  const [y, m] = String(ym).split('-').map(Number);
  const dow = new Date(y, m - 1, day).getDay();
  return { dow, label: WEEKDAY_LABELS[dow], isSunday: dow === 0 };
}

function formatDateVN(iso) {
  if (!iso) return '—';
  const [y, m, d] = String(iso).slice(0, 10).split('-');
  if (!y || !m || !d) return iso;
  return `${d}/${m}/${y}`;
}

function formatMoney(val) {
  return `${Math.round(Number(val) || 0).toLocaleString('vi-VN')} đ`;
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

const DEFAULT_KPI_TASKS = [
  { title: 'Giám sát tiến độ, kiểm tra nghiệm thu công tác thi công', weight: 0.6 },
  { title: 'Kiểm tra hồ sơ đệ trình phê duyệt, bản vẽ shopdrawing, BPTC', weight: 0.1 },
  { title: 'Kiểm tra ký duyệt hồ sơ chất lượng, vật liệu đầu vào', weight: 0.25 },
  { title: 'Các công việc khác theo phân công', weight: 0.05 },
];

export class OfficeManager {
  constructor() {
    this.isInitialized = false;
    this.currentTab = 'attendance'; // attendance | kpi | setup
    try {
      this.kpiTemplate = localStorage.getItem('maio_office_kpi_tpl') === 'v2' ? 'v2' : 'v1';
    } catch (_) {
      this.kpiTemplate = 'v1';
    }
    this.kpiV1Mode = 'month';
    this.kpiV2Mode = 'month';
    this.attMode = 'work'; // work | meal
    this.selectedMonth = currentMonthIso();
    this.selectedKpiMonth = currentMonthIso();
    this.selectedSetupEmpMonth = currentMonthIso();
    this.selectedWeekId = '';
    this.selectedKpiEmpId = 'EMP-01';
    this.activeAttCode = 'x';
    this.selectedAttCells = new Set();
    this.attSelectionAnchor = null;
    this._attSelectionMonth = null;
    this.editingAttendanceMonth = null;
    this.editingKpiMonth = null;
    this.data = null;
    this._autoSyncTimer = null;
  }

  renderMonthPickerHtml(pickerId, ym, savedKeys = []) {
    const [yStr, mStr] = String(ym || currentMonthIso()).split('-');
    const savedSet = new Set(savedKeys || []);
    const months = Array.from({ length: 12 }, (_, i) => i + 1);
    return `
      <div class="maio-month-picker" id="${pickerId}" data-ym="${ym}" data-view-year="${yStr}" style="position: relative; display: inline-block;">
        <button type="button" class="button button-outline button-sm mp-trigger" style="min-width: 142px; justify-content: space-between; font-weight: 700; background: var(--bg-card);">
          <span><i class="fa-regular fa-calendar" style="color: var(--primary); margin-right: 5px;"></i>Tháng ${mStr}/${yStr}</span>
          <i class="fa-solid fa-chevron-down" style="font-size: 0.68rem; color: var(--text-muted); margin-left: 6px;"></i>
        </button>
        <div class="mp-popover" style="display: none; position: absolute; top: calc(100% + 4px); left: 0; z-index: 1200; width: 236px; background: var(--bg-card); border: 1px solid var(--border-color); border-radius: 10px; box-shadow: 0 12px 28px rgba(15,23,42,0.18); padding: 10px;">
          <div style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 8px; padding-bottom: 6px; border-bottom: 1px solid var(--border-color);">
            <button type="button" class="button button-outline button-sm mp-prev-year" title="Năm trước" style="padding: 3px 9px;"><i class="fa-solid fa-chevron-left"></i></button>
            <strong class="mp-year-label" style="font-size: 0.94rem; color: var(--text-main);">${yStr}</strong>
            <button type="button" class="button button-outline button-sm mp-next-year" title="Năm sau" style="padding: 3px 9px;"><i class="fa-solid fa-chevron-right"></i></button>
          </div>
          <div class="mp-grid" style="display: grid; grid-template-columns: repeat(4, 1fr); gap: 5px;">
            ${months.map((m) => {
              const mm = pad2(m);
              const key = `${yStr}-${mm}`;
              const isActive = key === ym;
              const hasData = savedSet.has(key);
              return `
                <button type="button" class="mp-month-btn" data-mp-month="${mm}" style="position:relative; padding: 6px 2px; border-radius: 6px; border: 1px solid ${isActive ? 'var(--primary)' : 'var(--border-color)'}; background: ${isActive ? 'var(--primary)' : 'var(--bg-main)'}; color: ${isActive ? '#fff' : 'var(--text-main)'}; font-size: 0.78rem; font-weight: ${isActive ? '700' : '600'}; cursor: pointer;">
                  Th ${m}
                  ${hasData && !isActive ? '<span style="position:absolute; top:2px; right:3px; width:5px; height:5px; border-radius:50%; background:#16a34a;"></span>' : ''}
                </button>
              `;
            }).join('')}
          </div>
          <div style="display:flex; justify-content: flex-end; margin-top: 8px; padding-top: 6px; border-top: 1px solid var(--border-color);">
            <button type="button" class="mp-this-month" style="background:none; border:none; color:var(--primary); font-size:0.76rem; font-weight:700; cursor:pointer;">Tháng hiện tại</button>
          </div>
        </div>
      </div>
    `;
  }

  bindMonthPickerEvents(container, pickerId, savedKeys, onSelect) {
    const rootEl = container.querySelector(`#${pickerId}`);
    if (!rootEl) return;
    const trigger = rootEl.querySelector('.mp-trigger');
    const popover = rootEl.querySelector('.mp-popover');
    const yearLabel = rootEl.querySelector('.mp-year-label');
    const savedSet = new Set(savedKeys || []);
    const activeYm = rootEl.getAttribute('data-ym') || currentMonthIso();
    let viewYear = Number(rootEl.getAttribute('data-view-year') || activeYm.split('-')[0]);

    const refreshGrid = () => {
      if (yearLabel) yearLabel.textContent = String(viewYear);
      rootEl.querySelectorAll('.mp-month-btn').forEach((btn) => {
        const mm = btn.getAttribute('data-mp-month');
        const key = `${viewYear}-${mm}`;
        const isActive = key === activeYm;
        const hasData = savedSet.has(key);
        btn.style.borderColor = isActive ? 'var(--primary)' : 'var(--border-color)';
        btn.style.background = isActive ? 'var(--primary)' : 'var(--bg-main)';
        btn.style.color = isActive ? '#fff' : 'var(--text-main)';
        btn.style.fontWeight = isActive ? '700' : '600';
        const oldDot = btn.querySelector('span');
        if (oldDot) oldDot.remove();
        if (hasData && !isActive) {
          btn.insertAdjacentHTML('beforeend', '<span style="position:absolute; top:2px; right:3px; width:5px; height:5px; border-radius:50%; background:#16a34a;"></span>');
        }
      });
    };

    trigger?.addEventListener('click', (e) => {
      e.stopPropagation();
      const isOpen = popover.style.display === 'block';
      document.querySelectorAll('.mp-popover').forEach((p) => { p.style.display = 'none'; });
      popover.style.display = isOpen ? 'none' : 'block';
    });

    popover?.addEventListener('click', (e) => e.stopPropagation());

    rootEl.querySelector('.mp-prev-year')?.addEventListener('click', () => {
      viewYear -= 1;
      refreshGrid();
    });

    rootEl.querySelector('.mp-next-year')?.addEventListener('click', () => {
      viewYear += 1;
      refreshGrid();
    });

    rootEl.querySelectorAll('.mp-month-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        const mm = btn.getAttribute('data-mp-month');
        popover.style.display = 'none';
        onSelect(`${viewYear}-${mm}`);
      });
    });

    rootEl.querySelector('.mp-this-month')?.addEventListener('click', () => {
      popover.style.display = 'none';
      onSelect(currentMonthIso());
    });

    const onDocClick = (e) => {
      if (!document.body.contains(rootEl)) {
        document.removeEventListener('click', onDocClick);
        return;
      }
      if (!rootEl.contains(e.target)) {
        popover.style.display = 'none';
      }
    };
    document.addEventListener('click', onDocClick);
  }

  getStorageKeys() {
    const email = (gdrive?.currentUser?.email || 'local').toLowerCase().replace(/[^a-z0-9]/g, '_');
    return {
      data: `maio_office_data_${email}`,
      pendingSync: `maio_office_pending_sync_${email}`,
    };
  }

  createDefaultData() {
    return {
      updatedAt: '',
      settings: {
        companyName: '',
        projectName: '',
        location: '',
        mealPrice: 50000,
        mealNote: '',
        signers: {
          preparerRole: 'Người chấm công',
          preparerName: '',
          preparerSig: '',
          directorRole: 'Trưởng BĐH Dự Án',
          directorName: '',
          directorSig: '',
          hrRole: 'Phòng Nhân sự & QHCC',
          hrName: '',
          hrSig: '',
          deptHeadRole: 'Trưởng ban Đầu tư và Quản lý dự án',
          deptHeadName: '',
          deptHeadSig: '',
        },
        kpiGradingScale: DEFAULT_KPI_GRADING_SCALE.map((g) => ({ ...g })),
        kpiEvalConfig: { ...DEFAULT_KPI_EVAL_CONFIG },
      },
      employees: [],
      employeesByMonth: {},
      attendanceByMonth: {},
      weeklyKpis: [],
      monthlyKpis: {},
      kpiV2: { monthPeriods: {}, weekPeriods: {} },
      empSignatures: {},
    };
  }

  normalizeData(raw) {
    const def = this.createDefaultData();
    if (!raw || typeof raw !== 'object') return def;
    return {
      updatedAt: raw.updatedAt || '',
      settings: {
        ...def.settings,
        ...(raw.settings || {}),
        signers: {
          ...def.settings.signers,
          ...(raw.settings?.signers || {}),
        },
        kpiGradingScale: Array.isArray(raw.settings?.kpiGradingScale) && raw.settings.kpiGradingScale.length > 0
          ? raw.settings.kpiGradingScale.map((g) => ({ ...g }))
          : DEFAULT_KPI_GRADING_SCALE.map((g) => ({ ...g })),
        kpiEvalConfig: {
          ...DEFAULT_KPI_EVAL_CONFIG,
          ...(raw.settings?.kpiEvalConfig || {}),
        },
      },
      employees: Array.isArray(raw.employees) && raw.employees.length > 0 ? raw.employees : def.employees,
      employeesByMonth: raw.employeesByMonth && typeof raw.employeesByMonth === 'object' ? raw.employeesByMonth : {},
      attendanceByMonth: raw.attendanceByMonth && typeof raw.attendanceByMonth === 'object' ? raw.attendanceByMonth : {},
      weeklyKpis: Array.isArray(raw.weeklyKpis) ? raw.weeklyKpis : [],
      monthlyKpis: raw.monthlyKpis && typeof raw.monthlyKpis === 'object' ? raw.monthlyKpis : {},
      kpiV2: raw.kpiV2 && typeof raw.kpiV2 === 'object' ? raw.kpiV2 : { monthPeriods: {}, weekPeriods: {} },
      jul2026SeedApplied: Boolean(raw.jul2026SeedApplied),
      aug2026SeedApplied: Boolean(raw.aug2026SeedApplied),
      sep2026SeedApplied: Boolean(raw.sep2026SeedApplied),
      oct2026SeedApplied: Boolean(raw.oct2026SeedApplied),
      nov2026SeedApplied: Boolean(raw.nov2026SeedApplied),
      dec2026CleanupApplied: Boolean(raw.dec2026CleanupApplied),
      empSignatures: raw.empSignatures && typeof raw.empSignatures === 'object' ? raw.empSignatures : {},
    };
  }

  loadFromLocal() {
    const keys = this.getStorageKeys();
    try {
      const raw = localStorage.getItem(keys.data);
      this.data = raw ? this.normalizeData(JSON.parse(raw)) : this.createDefaultData();
    } catch (_) {
      this.data = this.createDefaultData();
    }
    this.ensureNov2026Seed();
  }

  ensureNov2026Seed() {
    // Dữ liệu thực tế luôn được đọc từ LocalStorage / Google Drive (MAIO_Data/02_QuanLy_VanPhong/office_data.json)
  }

  saveLocal(skipAutoSync = false) {
    if (!this.data) return;
    const keys = this.getStorageKeys();
    if (!skipAutoSync) {
      this.data.updatedAt = new Date().toISOString();
    }
    try {
      localStorage.setItem(keys.data, JSON.stringify(this.data));
      if (!skipAutoSync) localStorage.setItem(keys.pendingSync, '1');
    } catch (err) {
      console.warn('Office saveLocal error:', err);
    }
    if (!skipAutoSync) this.scheduleAutoDriveSync();
  }

  scheduleAutoDriveSync() {
    if (!gdrive || !gdrive.currentUser || gdrive.currentUser.isOffline) return;
    clearTimeout(this._autoSyncTimer);
    this._autoSyncTimer = setTimeout(() => {
      this.syncToDrive({ silent: true }).catch((e) => console.warn('Office auto sync warning:', e));
    }, 1500);
  }

  async syncToDrive(opts = {}) {
    const silent = Boolean(opts.silent);
    if (!gdrive || gdrive.currentUser?.isOffline) return false;
    if (!gdrive.isSignedIn()) {
      const refreshed = await gdrive.trySilentRefreshToken();
      if (!refreshed || !gdrive.isSignedIn()) {
        if (!silent) this.showToast('Phiên Google Drive đã hết hạn — vui lòng đăng nhập lại để đồng bộ.', 'warning');
        return false;
      }
    }
    try {
      const folderId = await gdrive.ensureFolderPath(['02_QuanLy_VanPhong']);
      const nowIso = new Date().toISOString();
      this.data.updatedAt = nowIso;
      await gdrive.saveJsonFile(
        'office_data.json',
        { schema: 'maio_office_v1', ...this.data },
        folderId
      );
      const keys = this.getStorageKeys();
      localStorage.setItem(keys.data, JSON.stringify(this.data));
      localStorage.removeItem(keys.pendingSync);
      if (!silent) this.showToast('Đã đồng bộ dữ liệu Văn phòng lên Drive!', 'success');
      return true;
    } catch (err) {
      console.warn('Office Drive sync error:', err);
      if (!silent) this.showToast(`Lỗi đồng bộ Drive: ${err.message}`, 'error');
      return false;
    }
  }

  async loadFromDrive(opts = {}) {
    const silent = Boolean(opts.silent);
    if (!gdrive || !gdrive.isSignedIn() || gdrive.currentUser?.isOffline) return;
    try {
      const folderId = await gdrive.ensureFolderPath(['02_QuanLy_VanPhong']);
      const files = await gdrive.listProjectFiles(folderId);
      const file = (files || []).find((f) => f.name === 'office_data.json');
      const keys = this.getStorageKeys();
      const hasPending = localStorage.getItem(keys.pendingSync) === '1';

      if (!file) {
        if (hasPending || (this.data && (Object.keys(this.data.attendanceByMonth || {}).length > 0 || (this.data.weeklyKpis || []).length > 0))) {
          await this.syncToDrive({ silent: true });
        }
        return;
      }

      const remoteJson = await gdrive.readJsonFile(file.id);
      if (remoteJson) {
        const remoteUpdatedAt = Date.parse(remoteJson.updatedAt || '') || 0;
        const localUpdatedAt = Date.parse(this.data?.updatedAt || '') || 0;
        if (!opts.force && hasPending && localUpdatedAt >= remoteUpdatedAt) {
          await this.syncToDrive({ silent: true });
          return;
        }
        // Drive mới hơn hoặc không có pending local -> cập nhật từ Drive về Local
        this.data = this.normalizeData(remoteJson);
        this.ensureNov2026Seed();
        this.saveLocal(true);
        localStorage.removeItem(keys.pendingSync);
        if (this.isInitialized) this.render();
      }
      if (!silent) this.showToast('Đã tải dữ liệu Văn phòng từ Drive!', 'success');
    } catch (err) {
      console.warn('Office Drive load warning:', err);
    }
  }

  async init() {
    this.loadFromLocal();
    this.isInitialized = true;
    this.render();
    this.loadFromDrive({ silent: true }).catch(() => {});
  }

  showToast(msg, type = 'info') {
    if (typeof window.showToast === 'function') {
      window.showToast(msg, type);
      return;
    }
    const existing = document.getElementById('maio-office-toast');
    if (existing) existing.remove();
    const div = document.createElement('div');
    div.id = 'maio-office-toast';
    const bg = type === 'success' ? '#059669' : type === 'error' ? '#dc2626' : type === 'warning' ? '#d97706' : '#0284c7';
    div.style.cssText = `position:fixed;bottom:24px;right:24px;z-index:99999;background:${bg};color:#fff;padding:10px 16px;border-radius:8px;font-size:0.84rem;font-weight:600;box-shadow:0 8px 20px rgba(0,0,0,0.2);`;
    div.textContent = msg;
    document.body.appendChild(div);
    setTimeout(() => div.remove(), 3000);
  }

  // ==================== NHÂN SỰ THEO THÁNG ====================
  cloneEmployeesList(list) {
    return (list || []).map((e) => ({
      ...e,
      kpiTasks: Array.isArray(e.kpiTasks) ? e.kpiTasks.map((t) => ({ ...t })) : [],
    }));
  }

  getEmployeesForMonth(ym, { attendanceOnly = false, activeOnly = true } = {}) {
    const map = this.data.employeesByMonth || (this.data.employeesByMonth = {});
    let list = map[ym];
    if (!Array.isArray(list)) {
      // Tìm tháng gần nhất trước đó để kế thừa nhân sự nếu tháng mới chưa cấu hình riêng
      const prevKeys = Object.keys(map).filter((k) => k < ym && Array.isArray(map[k]) && map[k].length > 0).sort();
      const sourceList = prevKeys.length > 0 ? map[prevKeys[prevKeys.length - 1]] : (this.data.employees || []);
      list = this.cloneEmployeesList(sourceList);
    }
    return list.filter((e) => {
      if (activeOnly && e.active === false) return false;
      if (attendanceOnly && e.includeAttendance === false) return false;
      return true;
    });
  }

  ensureMonthEmployeesWritable(ym) {
    const map = this.data.employeesByMonth || (this.data.employeesByMonth = {});
    if (!Array.isArray(map[ym])) {
      map[ym] = this.cloneEmployeesList(this.getEmployeesForMonth(ym, { activeOnly: false }));
    }
    return map[ym];
  }

  // ==================== CHẤM CÔNG & ĂN CA ====================
  getOrCreateMonthAttendance(ym, opts = {}) {
    if (!this.data.attendanceByMonth[ym]) {
      const daysCount = getDaysInMonth(ym);
      const records = {};
      this.getEmployeesForMonth(ym, { attendanceOnly: true, activeOnly: true }).forEach((emp) => {
        const workDays = {};
        const mealDays = {};
        for (let d = 1; d <= daysCount; d++) {
          const k = pad2(d);
          const { isSunday } = getDayOfWeekLabel(ym, d);
          workDays[k] = isSunday ? '' : 'x';
          mealDays[k] = 'x';
        }
        records[emp.id] = { workDays, mealDays };
      });
      this.data.attendanceByMonth[ym] = {
        month: ym,
        mealPrice: Number(this.data.settings.mealPrice || 50000),
        records,
        leaveForms: [],
        status: opts.status || 'draft',
        updatedAt: new Date().toISOString(),
      };
      this.saveLocal();
    }
    return this.data.attendanceByMonth[ym];
  }

  calcWorkDaysTotal(daysObj = {}, daysCount = 30) {
    let total = 0;
    for (let d = 1; d <= daysCount; d++) {
      const code = String(daysObj[pad2(d)] || '').trim().toUpperCase();
      if (code === 'X' || code === 'NL' || code === 'P') total += 1;
      else if (code === '/') total += 0.5;
    }
    return total;
  }

  calcMealDaysTotal(daysObj = {}, daysCount = 30) {
    let total = 0;
    for (let d = 1; d <= daysCount; d++) {
      const code = String(daysObj[pad2(d)] || '').trim().toUpperCase();
      if (code === 'X' || code === 'P') total += 1;
      else if (code === '/') total += 0.5;
    }
    return total;
  }

  // ==================== KPI CALCULATION ====================
  getDefaultKpiEvalForEmp(emp, periodUnit = 'Ngày', periodTarget = 7) {
    const tasks = Array.isArray(emp?.kpiTasks) && emp.kpiTasks.length > 0
      ? emp.kpiTasks
      : DEFAULT_KPI_TASKS;

    const makeRows = (defaultVal) =>
      tasks.map((t, i) => ({
        title: t.title || `Công việc ${i + 1}`,
        weight: Number(t.weight ?? 0),
        plan: defaultVal,
        actual: defaultVal,
      }));

    return {
      outputPlan: 0,
      outputActual: 0,
      ipcPlan: 0,
      ipcActual: 0,
      qtyRows: makeRows(1),
      qualRows: makeRows(1),
      timeRows: makeRows(periodTarget),
      ruleRows: [
        { title: 'Đi làm đúng giờ', weight: 0.25, unit: 'Ngày', plan: periodTarget, actual: periodTarget },
        { title: 'Vệ sinh nơi làm việc đúng quy định', weight: 0.25, unit: 'Ngày', plan: periodTarget, actual: periodTarget },
        { title: 'Đồng phục đúng nội quy', weight: 0.25, unit: 'Ngày', plan: periodTarget, actual: periodTarget },
        { title: 'Thái độ làm việc', weight: 0.25, unit: periodUnit, plan: 'Tốt', actual: 'Tốt' },
      ],
      coopRow: { weight: 1, unit: periodUnit, plan: 'Tốt', actual: 'Tốt' },
    };
  }

  calcKpiRowRatio(plan, actual) {
    const pStr = String(plan ?? '').trim().toLowerCase();
    const aStr = String(actual ?? '').trim().toLowerCase();
    if (aStr === 'tốt' || aStr === 'tot') return 1;
    if (pStr === 'tốt' || pStr === 'tot') {
      const n = Number(actual);
      return Number.isFinite(n) && n > 0 ? Math.min(1.2, n) : 0;
    }
    const pNum = Number(plan);
    const aNum = Number(actual);
    if (!pNum || Number.isNaN(pNum) || Number.isNaN(aNum)) return 0;
    return Math.max(0, aNum / pNum);
  }

  getKpiGradingScale() {
    const raw = this.data?.settings?.kpiGradingScale;
    const list = Array.isArray(raw) && raw.length > 0 ? raw : DEFAULT_KPI_GRADING_SCALE;
    return [...list].sort((a, b) => Number(b.minScore || 0) - Number(a.minScore || 0));
  }

  getKpiEvalConfig() {
    return {
      ...DEFAULT_KPI_EVAL_CONFIG,
      ...(this.data?.settings?.kpiEvalConfig || {}),
    };
  }

  getEvalSectionMaxScores(ev = null) {
    const cfg = this.getKpiEvalConfig();
    const s = ev?.sectionMaxScores || {};
    return {
      qtyMax: Number(s.qtyMax ?? cfg.qtyMax ?? 35),
      qualMax: Number(s.qualMax ?? cfg.qualMax ?? 35),
      timeMax: Number(s.timeMax ?? cfg.timeMax ?? 10),
      ruleMax: Number(s.ruleMax ?? cfg.ruleMax ?? 10),
      coopMax: Number(s.coopMax ?? cfg.coopMax ?? 10),
    };
  }

  rebalanceWeightsTo100(rows, changedIdx, newPctVal) {
    if (!Array.isArray(rows) || rows.length === 0) return;
    if (rows.length === 1) {
      rows[0].weight = 1;
      return;
    }
    const clampedPct = Math.max(0, Math.min(100, Number(newPctVal) || 0));
    const remPct = Math.max(0, 100 - clampedPct);
    const otherIndices = rows.map((_, i) => i).filter((i) => i !== changedIdx);
    const otherOldPcts = otherIndices.map((i) => Math.max(0, (Number(rows[i].weight) || 0) * 100));
    const otherSum = otherOldPcts.reduce((a, b) => a + b, 0);

    const newPcts = {};
    newPcts[changedIdx] = Math.round(clampedPct * 10) / 10;

    let allocSum = 0;
    otherIndices.forEach((i, pos) => {
      const share = otherSum > 0
        ? (remPct * otherOldPcts[pos]) / otherSum
        : remPct / otherIndices.length;
      const rounded = Math.round(share * 10) / 10;
      newPcts[i] = rounded;
      allocSum += rounded;
    });

    const diffPct = Math.round((remPct - allocSum) * 10) / 10;
    if (Math.abs(diffPct) > 0 && otherIndices.length > 0) {
      const targetIdx = otherIndices.reduce((best, i) => (newPcts[i] > newPcts[best] ? i : best), otherIndices[0]);
      newPcts[targetIdx] = Math.max(0, Math.round((newPcts[targetIdx] + diffPct) * 10) / 10);
    }

    rows.forEach((r, i) => {
      r.weight = Number(((newPcts[i] || 0) / 100).toFixed(4));
    });
  }

  rebalanceSectionMaxScores(ev, changedKey, newMaxVal) {
    const cur = this.getEvalSectionMaxScores(ev);
    const keys = ['qtyMax', 'qualMax', 'timeMax', 'ruleMax', 'coopMax'];
    const totalTarget = keys.reduce((s, k) => s + (Number(cur[k]) || 0), 0) || 100;
    const clamped = Math.max(0, Math.min(totalTarget, Number(newMaxVal) || 0));
    const rem = Math.max(0, totalTarget - clamped);
    const otherKeys = keys.filter((k) => k !== changedKey);
    const otherSum = otherKeys.reduce((s, k) => s + Math.max(0, Number(cur[k]) || 0), 0);

    const next = { ...cur, [changedKey]: Math.round(clamped * 10) / 10 };
    let allocSum = 0;
    otherKeys.forEach((k) => {
      const share = otherSum > 0
        ? (rem * Math.max(0, Number(cur[k]) || 0)) / otherSum
        : rem / otherKeys.length;
      const rounded = Math.round(share * 10) / 10;
      next[k] = rounded;
      allocSum += rounded;
    });

    const diff = Math.round((rem - allocSum) * 10) / 10;
    if (Math.abs(diff) > 0 && otherKeys.length > 0) {
      const targetKey = otherKeys.reduce((best, k) => (next[k] > next[best] ? k : best), otherKeys[0]);
      next[targetKey] = Math.max(0, Math.round((next[targetKey] + diff) * 10) / 10);
    }
    ev.sectionMaxScores = next;
  }

  computeKpiScores(ev) {
    if (!ev) return { qtyScore: 0, qualScore: 0, timeScore: 0, ruleScore: 0, coopScore: 0, totalScore: 0 };
    const cfg = this.getEvalSectionMaxScores(ev);
    const sumSection = (rows, maxPts) =>
      (rows || []).reduce((acc, r) => acc + maxPts * (Number(r.weight) || 0) * this.calcKpiRowRatio(r.plan, r.actual), 0);

    const qtyScore = sumSection(ev.qtyRows, Number(cfg.qtyMax) || 0);
    const qualScore = sumSection(ev.qualRows, Number(cfg.qualMax) || 0);
    const timeScore = sumSection(ev.timeRows, Number(cfg.timeMax) || 0);
    const ruleScore = sumSection(ev.ruleRows, Number(cfg.ruleMax) || 0);
    const coopScore = (Number(cfg.coopMax) || 0) * (Number(ev.coopRow?.weight) ?? 1) * this.calcKpiRowRatio(ev.coopRow?.plan, ev.coopRow?.actual);
    const totalScore = qtyScore + qualScore + timeScore + ruleScore + coopScore;
    return { qtyScore, qualScore, timeScore, ruleScore, coopScore, totalScore };
  }

  getGradeFromScore(score, emp = null) {
    const cfg = this.getKpiEvalConfig();
    if (cfg.skipGradeForDirector && emp && (emp.id === 'EMP-01' || String(emp.role || '').toLowerCase().includes('trưởng ban'))) {
      return '';
    }
    const n = Math.round((Number(score) || 0) * 100) / 100;
    const scale = this.getKpiGradingScale();
    for (const item of scale) {
      if (n >= Number(item.minScore ?? 0)) return item.label;
    }
    return scale[scale.length - 1]?.label || 'D';
  }

  getGradeBadgeStyle(grade) {
    if (grade === 'AA') return 'background:#f3e8ff; color:#7e22ce; border:1px solid #d8b4fe; font-weight:800;';
    if (grade === 'A') return 'background:#dcfce7; color:#15803d; border:1px solid #bbf7d0; font-weight:700;';
    if (grade === 'B') return 'background:#dbeafe; color:#1d4ed8; border:1px solid #bfdbfe; font-weight:700;';
    if (grade === 'C') return 'background:#fef3c7; color:#b45309; border:1px solid #fde68a; font-weight:700;';
    if (grade === 'D') return 'background:#fee2e2; color:#b91c1c; border:1px solid #fecaca; font-weight:700;';
    return '';
  }

  buildExcelGradeFormula(colLetter, rowIdx) {
    const scale = this.getKpiGradingScale();
    if (scale.length === 0) return '""';
    let expr = `"${scale[scale.length - 1].label}"`;
    for (let i = scale.length - 2; i >= 0; i--) {
      const item = scale[i];
      expr = `IF(${colLetter}${rowIdx}>=${Number(item.minScore || 0)},"${item.label}",${expr})`;
    }
    return expr;
  }

  // ==================== RENDER CHÍNH ====================
  render() {
    const root = document.getElementById('office-module-root');
    if (!root) return;
    if (!this.data) this.loadFromLocal();

    if (this.currentTab === 'kpi-week' || this.currentTab === 'kpi-month') {
      this.kpiTemplate = 'v1';
      this.kpiV1Mode = this.currentTab === 'kpi-week' ? 'week' : 'month';
      this.currentTab = 'kpi';
    } else if (this.currentTab === 'kpi-v1') {
      this.kpiTemplate = 'v1';
      this.currentTab = 'kpi';
    } else if (this.currentTab === 'kpi-v2') {
      this.kpiTemplate = 'v2';
      this.currentTab = 'kpi';
    }

    document.querySelectorAll('#office-subnav-bar [data-otab]').forEach((btn) => {
      btn.classList.toggle('active', btn.getAttribute('data-otab') === this.currentTab);
    });

    if (!this._subnavBound) {
      this._subnavBound = true;
      document.querySelectorAll('#office-subnav-bar [data-otab]').forEach((btn) => {
        btn.addEventListener('click', () => {
          this.currentTab = btn.getAttribute('data-otab') || 'attendance';
          this.render();
        });
      });

      document.getElementById('btn-office-sync-drive')?.addEventListener('click', async (e) => {
        const btn = e.currentTarget;
        if (btn) {
          btn.disabled = true;
          btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> <span>Đang đồng bộ...</span>';
        }
        try {
          await this.syncToDrive({ silent: false });
        } finally {
          if (btn && document.body.contains(btn)) {
            btn.disabled = false;
            btn.innerHTML = '<i class="fa-brands fa-google-drive" style="color: #2563eb;"></i> <span>Đồng bộ</span>';
          }
        }
      });
    }

    root.innerHTML = `
      <div class="office-shell">
        <div id="office-tab-body"></div>
      </div>
    `;

    const body = root.querySelector('#office-tab-body');
    if (this.currentTab === 'attendance') {
      this.renderAttendanceTab(body);
    } else if (this.currentTab === 'kpi') {
      const tpl = this.kpiTemplate === 'v2' ? 'v2' : 'v1';
      const mode = this.kpiV1Mode === 'week' ? 'week' : 'month';
      body.innerHTML = `
        <div class="office-card" style="padding: 8px 14px; margin-bottom: 10px; display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:10px;">
          <div style="display:inline-flex; gap:6px; align-items:center;">
            <span style="font-size:0.8rem; font-weight:700; color:var(--text-muted); margin-right:2px;">Biểu mẫu KPI:</span>
            <button type="button" class="button button-sm ${tpl === 'v1' ? 'button-primary' : 'button-outline'}" id="btn-kpi-tpl-v1">
              <i class="fa-solid fa-table-list"></i> Mẫu 2026
            </button>
            <button type="button" class="button button-sm ${tpl === 'v2' ? 'button-primary' : 'button-outline'}" id="btn-kpi-tpl-v2">
              <i class="fa-solid fa-file-invoice"></i> Mẫu 2027
            </button>
          </div>
          ${tpl === 'v1' ? `
            <div style="display:inline-flex; gap:6px; align-items:center;">
              <button type="button" class="button button-sm ${mode === 'week' ? 'button-primary' : 'button-outline'}" id="btn-kpiv1-week">
                <i class="fa-solid fa-chart-line"></i> KPI Tuần
              </button>
              <button type="button" class="button button-sm ${mode === 'month' ? 'button-primary' : 'button-outline'}" id="btn-kpiv1-month">
                <i class="fa-solid fa-award"></i> KPI Tháng
              </button>
            </div>
          ` : ''}
        </div>
        <div id="office-kpi-content-body"></div>
      `;
      const kpiBody = body.querySelector('#office-kpi-content-body');
      if (tpl === 'v2') {
        renderKpiV2Tab(this, kpiBody);
      } else if (mode === 'week') {
        this.renderKpiWeekTab(kpiBody);
      } else {
        this.renderKpiMonthTab(kpiBody);
      }
      body.querySelector('#btn-kpi-tpl-v1')?.addEventListener('click', () => {
        this.kpiTemplate = 'v1';
        try { localStorage.setItem('maio_office_kpi_tpl', 'v1'); } catch (_) {}
        this.render();
      });
      body.querySelector('#btn-kpi-tpl-v2')?.addEventListener('click', () => {
        this.kpiTemplate = 'v2';
        try { localStorage.setItem('maio_office_kpi_tpl', 'v2'); } catch (_) {}
        this.render();
      });
      body.querySelector('#btn-kpiv1-week')?.addEventListener('click', () => {
        this.kpiV1Mode = 'week';
        this.render();
      });
      body.querySelector('#btn-kpiv1-month')?.addEventListener('click', () => {
        this.kpiV1Mode = 'month';
        this.render();
      });
    } else if (this.currentTab === 'setup') {
      this.renderSetupTab(body);
    }
  }

  // ==================== TAB 1: CHẤM CÔNG & ĂN CA ====================
  renderAttendanceTab(container) {
    const ym = this.selectedMonth || currentMonthIso();
    if (this._attSelectionMonth !== ym) {
      this.selectedAttCells.clear();
      this.attSelectionAnchor = null;
      this._attSelectionMonth = ym;
    }
    const monthObj = this.data.attendanceByMonth?.[ym] || null;
    const daysCount = getDaysInMonth(ym);
    const [yearStr, monthStr] = ym.split('-');
    const employees = this.getEmployeesForMonth(ym, { attendanceOnly: true, activeOnly: true });
    const allMonthKeys = Object.keys(this.data.attendanceByMonth || {}).sort().reverse();
    const savedMonths = allMonthKeys.filter((m) => this.data.attendanceByMonth[m]?.status !== 'draft');
    const draftMonths = allMonthKeys.filter((m) => this.data.attendanceByMonth[m]?.status === 'draft');
    const isDraft = monthObj?.status === 'draft';
    const isAttEditable = isDraft || this.editingAttendanceMonth === ym;
    const isMeal = this.attMode === 'meal';
    const mealPrice = Number(monthObj?.mealPrice ?? this.data.settings.mealPrice ?? 50000);
    const sig = this.data.settings.signers || {};

    const dayHeaders = [];
    for (let d = 1; d <= daysCount; d++) {
      dayHeaders.push({ d, key: pad2(d), ...getDayOfWeekLabel(ym, d) });
    }

    let grandMealDays = 0;
    let grandMealMoney = 0;

    const historyYears = Array.from(new Set(allMonthKeys.map((m) => m.split('-')[0]))).sort((a, b) => b.localeCompare(a));
    if (this.attHistoryYearFilter && this.attHistoryYearFilter !== 'all' && !historyYears.includes(this.attHistoryYearFilter)) {
      this.attHistoryYearFilter = 'all';
    }
    const activeYearFilter = this.attHistoryYearFilter || 'all';
    const visibleHistoryMonths = activeYearFilter === 'all'
      ? allMonthKeys
      : allMonthKeys.filter((m) => m.startsWith(`${activeYearFilter}-`));

    container.innerHTML = `
      <div class="office-card">
        <div class="office-toolbar">
          <div class="office-toolbar-group">
            ${this.renderMonthPickerHtml('att-month-picker', ym, allMonthKeys)}
            ${monthObj ? `
              <div class="office-mode-pills">
                <button type="button" class="office-mode-pill ${!isMeal ? 'active' : ''}" data-att-mode="work">
                  <i class="fa-solid fa-user-check"></i> Bảng Chấm Công
                </button>
                <button type="button" class="office-mode-pill ${isMeal ? 'active' : ''}" data-att-mode="meal">
                  <i class="fa-solid fa-utensils"></i> Bảng Chấm Ăn Ca
                </button>
              </div>
            ` : ''}
          </div>

          ${monthObj ? `
            <div class="office-toolbar-group">
              <button type="button" id="btn-att-leave-forms" class="button button-outline button-sm" style="color: #7c3aed; border-color: #ddd6fe; background: #f5f3ff;" title="Quản lý & upload đơn xin nghỉ phép của nhân viên lên Drive">
                <i class="fa-solid fa-file-medical"></i> Đơn xin nghỉ phép (${Array.isArray(monthObj.leaveForms) ? monthObj.leaveForms.length : 0})
              </button>
              ${isAttEditable ? `
                <button type="button" id="btn-att-fill-defaults" class="button button-outline button-sm" title="Điền mặc định x cho các ngày làm việc trong tháng">
                  <i class="fa-solid fa-wand-magic-sparkles"></i> Điền mặc định
                </button>
                <button type="button" id="btn-att-sync-work-meal" class="button button-outline button-sm" title="Sao chép trạng thái nghỉ (P, N, /) từ Chấm công sang Ăn ca">
                  <i class="fa-solid fa-arrows-rotate"></i> Đồng bộ Công → Ăn ca
                </button>
                <button type="button" id="btn-att-save-history" class="button button-primary button-sm" style="background: ${isDraft ? '#2563eb' : '#0284c7'}; border-color: ${isDraft ? '#2563eb' : '#0284c7'};" title="Lưu & chốt bảng chấm công tháng ${monthStr}/${yearStr} vào lịch sử">
                  <i class="fa-solid fa-floppy-disk"></i> ${isDraft ? 'Lưu & Chốt lịch sử' : 'Lưu thay đổi'}
                </button>
              ` : `
                <button type="button" id="btn-att-edit-mode" class="button button-outline button-sm" style="color: #2563eb; border-color: #bfdbfe; background: #eff6ff;" title="Mở khóa để chỉnh sửa bảng chấm công tháng đã lưu">
                  <i class="fa-solid fa-pen-to-square"></i> Chỉnh sửa
                </button>
              `}
              <button type="button" id="btn-att-export-excel" class="button button-primary button-sm" style="background: #059669; border-color: #059669;">
                <i class="fa-solid fa-file-excel"></i> Xuất Excel
              </button>
              <button type="button" id="btn-att-export-pdf" class="button button-primary button-sm" style="background: #dc2626; border-color: #dc2626;" title="Xuất PDF chuẩn mẫu">
                <i class="fa-solid fa-file-pdf"></i> Xuất PDF
              </button>
              <button type="button" id="btn-att-delete-month" class="button button-outline button-sm" style="color: #dc2626; border-color: #fecaca;" title="Xóa bảng chấm công tháng ${monthStr}/${yearStr}">
                <i class="fa-solid fa-trash"></i>
              </button>
            </div>
          ` : ''}
        </div>

        ${allMonthKeys.length > 0 ? `
          <div class="office-history-bar">
            ${historyYears.length > 1 ? `
              <select id="att-history-year-filter" class="office-history-year-select" title="Lọc danh sách tháng theo năm">
                <option value="all" ${activeYearFilter === 'all' ? 'selected' : ''}>Tất cả (${allMonthKeys.length})</option>
                ${historyYears.map((y) => `<option value="${y}" ${activeYearFilter === y ? 'selected' : ''}>Năm ${y}</option>`).join('')}
              </select>
            ` : ''}
            <div class="office-history-pills" id="att-history-pills-scroll">
              ${visibleHistoryMonths.map((m) => {
                const mStatus = this.data.attendanceByMonth[m]?.status === 'draft' ? 'draft' : 'saved';
                const [yy, mm] = m.split('-');
                return `
                  <button type="button" class="office-history-pill ${mStatus === 'draft' ? 'is-draft' : 'is-saved'} ${m === ym ? 'active' : ''}" data-hist-month="${m}" title="${mStatus === 'draft' ? 'Bản nháp (chưa chốt)' : 'Đã lưu lịch sử'}">
                    <i class="fa-solid ${mStatus === 'draft' ? 'fa-pen' : 'fa-check'}" style="font-size: 0.66rem;"></i> Tháng ${mm}/${yy}
                  </button>
                `;
              }).join('')}
            </div>
          </div>
        ` : ''}

        ${!monthObj ? `
          <div style="margin-top: 18px; padding: 42px 24px; text-align: center; border: 2px dashed var(--border-color); border-radius: 14px; background: var(--bg-main);">
            <div style="font-size: 2.2rem; color: #94a3b8; margin-bottom: 10px;"><i class="fa-regular fa-calendar-plus"></i></div>
            <div style="font-size: 1rem; font-weight: 700; color: var(--text-main); margin-bottom: 6px;">
              Tháng ${monthStr}/${yearStr} chưa có bảng chấm công &amp; ăn ca
            </div>
            <div style="font-size: 0.84rem; color: var(--text-muted); margin-bottom: 18px;">
              Nhấn nút bên dưới để khởi tạo bảng chấm công mới cho tháng ${monthStr}/${yearStr} (${employees.length} nhân sự), sau đó chấm công và bấm <strong>Lưu &amp; Chốt lịch sử</strong> khi hoàn tất.
            </div>
            <button type="button" id="btn-att-create-month" class="button button-primary" style="padding: 9px 20px; font-weight: 700;">
              <i class="fa-solid fa-plus"></i> Tạo bảng chấm công tháng ${monthStr}/${yearStr}
            </button>
          </div>
        ` : `
          <div class="att-palette">
          ${ATT_CODES.map((c) => `
            <button type="button" class="att-code-chip" data-pick-code="${c.code}">
              <strong>${c.short}</strong> <span>${c.label.includes('—') ? c.label.split('—')[1].trim() : ''}</span>
            </button>
          `).join('')}
          <span id="att-selection-actions" style="margin-left: auto; display: ${this.selectedAttCells.size ? 'inline-flex' : 'none'}; align-items: center; gap: 6px; white-space: nowrap; flex-shrink: 0;">
            <span id="att-selection-badge" style="font-size: 0.76rem; font-weight: 700; color: var(--primary); background: rgba(37,99,235,0.1); padding: 3px 9px; border-radius: 999px;">
              Đang chọn ${this.selectedAttCells.size} ô
            </span>
            <button type="button" id="btn-att-clear-selection" class="button button-outline button-sm" style="padding: 3px 9px; font-size: 0.74rem; white-space: nowrap;">
              <i class="fa-solid fa-xmark"></i> Bỏ chọn
            </button>
          </span>
        </div>

        <div class="att-sheet-header">
          <div class="att-sheet-company">${escapeHtml(this.data.settings.companyName)}</div>
          <div class="att-sheet-project">${escapeHtml(this.data.settings.projectName)}${this.data.settings.location ? ` - ${escapeHtml(this.data.settings.location)}` : ''}</div>
          <div class="att-sheet-title">${isMeal ? 'BẢNG CHẤM ĂN CA' : 'BẢNG CHẤM CÔNG'}</div>
          <div class="att-sheet-month">Tháng ${monthStr}/${yearStr}</div>
        </div>

        <div class="att-table-wrap">
          <table class="att-table">
            <thead>
              <tr>
                <th rowspan="3" class="sticky-col-1">TT</th>
                <th rowspan="3" class="sticky-col-2">Họ và tên</th>
                <th colspan="${daysCount}">Ngày trong tháng ${monthStr}/${yearStr}</th>
                ${isMeal ? `
                  <th rowspan="3">Ngày ở CT</th>
                  <th rowspan="3">Thành tiền</th>
                  <th rowspan="3">STK</th>
                  <th rowspan="3">Ngân hàng</th>
                ` : `
                  <th rowspan="3">Tổng số công</th>
                `}
              </tr>
              <tr>
                ${dayHeaders.map((h, colIdx) => `<th class="${h.isSunday ? 'is-sunday' : ''}" data-select-col="${colIdx}" title="Bấm để chọn cả cột ngày ${h.key}/${monthStr}">${h.label}</th>`).join('')}
              </tr>
              <tr>
                ${dayHeaders.map((h, colIdx) => `<th class="${h.isSunday ? 'is-sunday' : ''}" data-select-col="${colIdx}" title="Bấm để chọn cả cột ngày ${h.key}/${monthStr}">${h.key}</th>`).join('')}
              </tr>
            </thead>
            <tbody>
              ${employees.map((emp, idx) => {
                if (!monthObj.records[emp.id]) {
                  monthObj.records[emp.id] = { workDays: {}, mealDays: {} };
                }
                const rec = monthObj.records[emp.id];
                const dayMap = isMeal ? (rec.mealDays || {}) : (rec.workDays || {});
                const totalDays = isMeal
                  ? this.calcMealDaysTotal(dayMap, daysCount)
                  : this.calcWorkDaysTotal(dayMap, daysCount);
                const money = totalDays * mealPrice;
                if (isMeal) {
                  grandMealDays += totalDays;
                  grandMealMoney += money;
                }
                return `
                  <tr>
                    <td class="sticky-col-1">${idx + 1}</td>
                    <td class="sticky-col-2" data-select-row="${idx}" title="Bấm để chọn cả hàng của ${escapeHtml(emp.name)}">${escapeHtml(emp.name)}</td>
                    ${dayHeaders.map((h, colIdx) => {
                      const rawVal = dayMap[h.key] ?? '';
                      const val = rawVal === 'X' ? 'x' : rawVal;
                      const selKey = `${emp.id}|${h.key}`;
                      const isSel = this.selectedAttCells.has(selKey);
                      return `<td class="att-day-cell ${h.isSunday ? 'is-sunday' : ''} ${isSel ? 'is-selected' : ''}" data-emp-id="${emp.id}" data-day="${h.key}" data-row-idx="${idx}" data-col-idx="${colIdx}" data-code="${escapeHtml(val)}" title="${escapeHtml(emp.name)} — Ngày ${h.key}/${monthStr}">${escapeHtml(val)}</td>`;
                    }).join('')}
                    ${isMeal ? `
                      <td><strong>${totalDays}</strong></td>
                      <td style="text-align: right; padding: 4px 6px;"><strong>${Math.round(money).toLocaleString('vi-VN')}</strong></td>
                      <td>${escapeHtml(emp.bankAccount || '')}</td>
                      <td>${escapeHtml(emp.bankName || '')}</td>
                    ` : `
                      <td><strong>${totalDays}</strong></td>
                    `}
                  </tr>
                `;
              }).join('')}
              ${isMeal ? `
                <tr>
                  <td colspan="${2 + daysCount}" style="font-weight: 800; text-align: center;">Tổng số (a)</td>
                  <td><strong>${grandMealDays} (a)</strong></td>
                  <td style="text-align: right; padding: 4px 6px;"><strong>${Math.round(grandMealMoney).toLocaleString('vi-VN')}</strong></td>
                  <td colspan="2"></td>
                </tr>
              ` : ''}
            </tbody>
          </table>
        </div>

        ${isMeal ? `
          <div style="margin-top: 10px; font-size: 0.8rem; color: var(--text-secondary); display: flex; flex-wrap: wrap; gap: 18px;">
            <div>- Tiền ăn ca cho các cán bộ/ nhân viên là: <strong>${mealPrice.toLocaleString('vi-VN')} đồng/người/ngày (b)</strong></div>
            <div>- Thành tiền (axb): <strong>${Math.round(grandMealMoney).toLocaleString('vi-VN')} VNĐ</strong></div>
          </div>
        ` : ''}

        <div class="att-sign-grid">
          <div class="att-sign-box">
            <div class="att-sign-role">${escapeHtml(sig.preparerRole || 'Người chấm công')}</div>
            ${sig.preparerSig ? `<img src="${sig.preparerSig}" class="att-sign-img" alt="Chữ ký người lập">` : '<div style="height:54px; display:flex; align-items:center; color:var(--text-muted); font-size:0.75rem;">(Chưa tải ảnh chữ ký)</div>'}
            <div class="att-sign-name">${escapeHtml(sig.preparerName || '')}</div>
          </div>
          <div class="att-sign-box">
            <div class="att-sign-role">${escapeHtml(sig.directorRole || 'Trưởng BĐH Dự Án')}</div>
            ${sig.directorSig ? `<img src="${sig.directorSig}" class="att-sign-img" alt="Chữ ký trưởng BĐH">` : '<div style="height:54px; display:flex; align-items:center; color:var(--text-muted); font-size:0.75rem;">(Chưa tải ảnh chữ ký)</div>'}
            <div class="att-sign-name">${escapeHtml(sig.directorName || '')}</div>
          </div>
          <div class="att-sign-box">
            <div class="att-sign-role">${escapeHtml(sig.hrRole || 'Phòng Nhân sự & QHCC')}</div>
            ${sig.hrSig ? `<img src="${sig.hrSig}" class="att-sign-img" alt="Chữ ký NS">` : '<div style="height:54px;"></div>'}
            <div class="att-sign-name">${escapeHtml(sig.hrName || '')}</div>
          </div>
        </div>
        `}
      </div>
    `;

    this.bindMonthPickerEvents(container, 'att-month-picker', allMonthKeys, (newYm) => {
      this.selectedMonth = newYm;
      this.renderAttendanceTab(container);
    });

    container.querySelector('#att-history-year-filter')?.addEventListener('change', (e) => {
      this.attHistoryYearFilter = e.target.value || 'all';
      this.renderAttendanceTab(container);
    });

    const histScrollEl = container.querySelector('#att-history-pills-scroll');
    if (histScrollEl) {
      histScrollEl.addEventListener('wheel', (e) => {
        if (Math.abs(e.deltaY) > Math.abs(e.deltaX) && histScrollEl.scrollWidth > histScrollEl.clientWidth) {
          e.preventDefault();
          histScrollEl.scrollLeft += e.deltaY;
        }
      }, { passive: false });
      const activePill = histScrollEl.querySelector('.office-history-pill.active');
      activePill?.scrollIntoView({ inline: 'nearest', block: 'nearest' });
    }

    container.querySelectorAll('[data-hist-month]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.selectedMonth = btn.getAttribute('data-hist-month');
        this.renderAttendanceTab(container);
      });
    });

    container.querySelector('#btn-att-create-month')?.addEventListener('click', () => {
      this.getOrCreateMonthAttendance(ym, { status: 'draft' });
      this.renderAttendanceTab(container);
      this.showToast(`Đã tạo bảng chấm công nháp cho tháng ${monthStr}/${yearStr}. Nhớ bấm "Lưu & Chốt lịch sử" sau khi chấm xong!`, 'info');
    });

    if (!monthObj) return;

    container.querySelector('#btn-att-edit-mode')?.addEventListener('click', () => {
      this.editingAttendanceMonth = ym;
      this.renderAttendanceTab(container);
      this.showToast(`Đã mở khóa chỉnh sửa bảng chấm công tháng ${monthStr}/${yearStr}. Bấm "Lưu thay đổi" khi xong!`, 'info');
    });

    container.querySelectorAll('[data-att-mode]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.attMode = btn.getAttribute('data-att-mode') || 'work';
        this.renderAttendanceTab(container);
      });
    });

    const syncSelectionUI = () => {
      container.querySelectorAll('.att-day-cell').forEach((cell) => {
        const key = `${cell.getAttribute('data-emp-id')}|${cell.getAttribute('data-day')}`;
        cell.classList.toggle('is-selected', this.selectedAttCells.has(key));
      });
      const actions = container.querySelector('#att-selection-actions');
      const badge = container.querySelector('#att-selection-badge');
      const count = this.selectedAttCells.size;
      if (badge) badge.textContent = `Đang chọn ${count} ô`;
      if (actions) actions.style.display = count > 0 ? 'inline-flex' : 'none';
    };

    const selectRect = (r1, c1, r2, c2, additive = false) => {
      if (!additive) this.selectedAttCells.clear();
      const minR = Math.max(0, Math.min(r1, r2));
      const maxR = Math.min(employees.length - 1, Math.max(r1, r2));
      const minC = Math.max(0, Math.min(c1, c2));
      const maxC = Math.min(dayHeaders.length - 1, Math.max(c1, c2));
      for (let r = minR; r <= maxR; r++) {
        const emp = employees[r];
        if (!emp) continue;
        for (let c = minC; c <= maxC; c++) {
          const dayH = dayHeaders[c];
          if (!dayH) continue;
          this.selectedAttCells.add(`${emp.id}|${dayH.key}`);
        }
      }
    };

    let isDraggingSelection = false;
    if (this._attMouseUpHandler) {
      document.removeEventListener('mouseup', this._attMouseUpHandler);
    }
    this._attMouseUpHandler = () => {
      isDraggingSelection = false;
    };
    document.addEventListener('mouseup', this._attMouseUpHandler);

    container.querySelectorAll('.att-day-cell').forEach((cell) => {
      cell.addEventListener('mousedown', (e) => {
        if (e.button !== 0) return;
        e.preventDefault();
        const row = Number(cell.getAttribute('data-row-idx'));
        const col = Number(cell.getAttribute('data-col-idx'));
        const empId = cell.getAttribute('data-emp-id');
        const dayKey = cell.getAttribute('data-day');
        if (Number.isNaN(row) || Number.isNaN(col) || !empId || !dayKey) return;

        if (e.shiftKey && this.attSelectionAnchor) {
          selectRect(this.attSelectionAnchor.row, this.attSelectionAnchor.col, row, col, e.ctrlKey || e.metaKey);
        } else if (e.ctrlKey || e.metaKey) {
          const k = `${empId}|${dayKey}`;
          if (this.selectedAttCells.has(k)) this.selectedAttCells.delete(k);
          else this.selectedAttCells.add(k);
          this.attSelectionAnchor = { row, col };
        } else {
          isDraggingSelection = true;
          this.attSelectionAnchor = { row, col };
          selectRect(row, col, row, col, false);
        }
        syncSelectionUI();
      });

      cell.addEventListener('mouseenter', () => {
        if (!isDraggingSelection || !this.attSelectionAnchor) return;
        const row = Number(cell.getAttribute('data-row-idx'));
        const col = Number(cell.getAttribute('data-col-idx'));
        if (Number.isNaN(row) || Number.isNaN(col)) return;
        selectRect(this.attSelectionAnchor.row, this.attSelectionAnchor.col, row, col, false);
        syncSelectionUI();
      });
    });

    container.querySelectorAll('th[data-select-col]').forEach((th) => {
      th.addEventListener('click', (e) => {
        const col = Number(th.getAttribute('data-select-col'));
        if (Number.isNaN(col) || !employees.length) return;
        if (e.shiftKey && this.attSelectionAnchor) {
          selectRect(0, this.attSelectionAnchor.col, employees.length - 1, col, e.ctrlKey || e.metaKey);
        } else {
          this.attSelectionAnchor = { row: 0, col };
          selectRect(0, col, employees.length - 1, col, e.ctrlKey || e.metaKey);
        }
        syncSelectionUI();
      });
    });

    container.querySelectorAll('td[data-select-row]').forEach((td) => {
      td.addEventListener('click', (e) => {
        const row = Number(td.getAttribute('data-select-row'));
        if (Number.isNaN(row) || !dayHeaders.length) return;
        if (e.shiftKey && this.attSelectionAnchor) {
          selectRect(this.attSelectionAnchor.row, 0, row, dayHeaders.length - 1, e.ctrlKey || e.metaKey);
        } else {
          this.attSelectionAnchor = { row, col: 0 };
          selectRect(row, 0, row, dayHeaders.length - 1, e.ctrlKey || e.metaKey);
        }
        syncSelectionUI();
      });
    });

    container.querySelector('#btn-att-clear-selection')?.addEventListener('click', () => {
      this.selectedAttCells.clear();
      this.attSelectionAnchor = null;
      syncSelectionUI();
    });

    container.querySelectorAll('[data-pick-code]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const code = btn.getAttribute('data-pick-code') ?? '';
        if (!this.selectedAttCells.size) {
          this.showToast('Hãy click hoặc kéo chọn vùng ô ngày trên bảng trước rồi bấm ký hiệu để chấm!', 'info');
          return;
        }
        if (!isAttEditable) {
          this.showToast('Tháng này đã lưu lịch sử. Hãy bấm nút "Chỉnh sửa" ở trên để sửa đổi!', 'warning');
          return;
        }
        this.selectedAttCells.forEach((cellKey) => {
          const [empId, dayKey] = cellKey.split('|');
          if (!empId || !dayKey) return;
          const rec = monthObj.records[empId] || (monthObj.records[empId] = { workDays: {}, mealDays: {} });
          const targetMap = isMeal ? (rec.mealDays || (rec.mealDays = {})) : (rec.workDays || (rec.workDays = {}));
          targetMap[dayKey] = code;
        });
        monthObj.updatedAt = new Date().toISOString();
        this.saveLocal();
        this.renderAttendanceTab(container);
      });
    });

    container.querySelector('#btn-att-fill-defaults')?.addEventListener('click', () => {
      employees.forEach((emp) => {
        const rec = monthObj.records[emp.id] || (monthObj.records[emp.id] = { workDays: {}, mealDays: {} });
        for (let d = 1; d <= daysCount; d++) {
          const k = pad2(d);
          const { isSunday } = getDayOfWeekLabel(ym, d);
          if (isMeal) rec.mealDays[k] = 'x';
          else rec.workDays[k] = isSunday ? '' : 'x';
        }
      });
      monthObj.updatedAt = new Date().toISOString();
      this.saveLocal();
      this.renderAttendanceTab(container);
      this.showToast(`Đã điền mặc định cho tháng ${monthStr}/${yearStr}`, 'success');
    });

    container.querySelector('#btn-att-sync-work-meal')?.addEventListener('click', () => {
      employees.forEach((emp) => {
        const rec = monthObj.records[emp.id] || (monthObj.records[emp.id] = { workDays: {}, mealDays: {} });
        for (let d = 1; d <= daysCount; d++) {
          const k = pad2(d);
          const { isSunday } = getDayOfWeekLabel(ym, d);
          const wRaw = String(rec.workDays[k] || '').trim();
          const w = wRaw.toUpperCase();
          if (isSunday) {
            rec.mealDays[k] = w === 'X' ? 'x' : (wRaw || 'x');
          } else {
            rec.mealDays[k] = w === 'P' || w === 'N' || w === 'NL' || w === 'NH' ? w : (w === 'X' || !wRaw ? 'x' : wRaw);
          }
        }
      });
      monthObj.updatedAt = new Date().toISOString();
      this.saveLocal();
      this.renderAttendanceTab(container);
      this.showToast('Đã đồng bộ ký hiệu từ Bảng Chấm Công sang Bảng Ăn Ca!', 'success');
    });

    container.querySelector('#btn-att-leave-forms')?.addEventListener('click', () => {
      this.openLeaveFormsModal(ym, container);
    });

    container.querySelector('#btn-att-save-history')?.addEventListener('click', () => {
      monthObj.status = 'saved';
      monthObj.savedAt = new Date().toISOString();
      monthObj.updatedAt = new Date().toISOString();
      if (this.editingAttendanceMonth === ym) this.editingAttendanceMonth = null;
      this.saveLocal(false);
      this.renderAttendanceTab(container);
      this.showToast(`Đã lưu & chốt bảng chấm công tháng ${monthStr}/${yearStr} vào lịch sử!`, 'success');
    });

    const askAttendanceExportScope = (formatLabel, btnColor, onConfirm) => {
      document.getElementById('off-att-export-scope-modal')?.remove();
      const dlg = document.createElement('div');
      dlg.id = 'off-att-export-scope-modal';
      dlg.className = 'modal-overlay';
      dlg.innerHTML = `
        <div class="modal-container" style="max-width: 400px; width: 92vw;">
          <div class="modal-header" style="padding: 12px 16px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
            <h3 style="margin: 0; font-size: 0.95rem;">Chọn nội dung Xuất ${escapeHtml(formatLabel)}</h3>
            <button type="button" class="btn-close-exp-scope" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
          </div>
          <div class="modal-body" style="padding: 14px 16px; display: flex; flex-direction: column; gap: 10px;">
            <label style="display: flex; align-items: center; gap: 8px; padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 8px; cursor: pointer; font-size: 0.85rem; font-weight: 600;">
              <input type="radio" name="att-exp-scope" value="both" checked>
              <span>Cả 2 bảng (Chấm công &amp; Ăn ca)</span>
            </label>
            <label style="display: flex; align-items: center; gap: 8px; padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 8px; cursor: pointer; font-size: 0.85rem;">
              <input type="radio" name="att-exp-scope" value="work">
              <span>Chỉ Bảng Chấm Công</span>
            </label>
            <label style="display: flex; align-items: center; gap: 8px; padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 8px; cursor: pointer; font-size: 0.85rem;">
              <input type="radio" name="att-exp-scope" value="meal">
              <span>Chỉ Bảng Chấm Ăn Ca</span>
            </label>
          </div>
          <div class="modal-footer" style="padding: 10px 16px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end; gap: 8px;">
            <button type="button" class="button button-outline button-sm btn-close-exp-scope">Hủy</button>
            <button type="button" id="btn-confirm-att-export" class="button button-primary button-sm" style="background: ${btnColor}; border-color: ${btnColor};">Xuất ${escapeHtml(formatLabel)}</button>
          </div>
        </div>
      `;
      document.body.appendChild(dlg);
      const closeDlg = () => dlg.remove();
      dlg.querySelectorAll('.btn-close-exp-scope').forEach((b) => b.addEventListener('click', closeDlg));
      dlg.addEventListener('click', (e) => { if (e.target === dlg) closeDlg(); });
      dlg.querySelector('#btn-confirm-att-export')?.addEventListener('click', () => {
        const scope = dlg.querySelector('input[name="att-exp-scope"]:checked')?.value || 'both';
        closeDlg();
        onConfirm(scope);
      });
    };

    container.querySelector('#btn-att-export-excel')?.addEventListener('click', () => {
      askAttendanceExportScope('Excel', '#059669', (scope) => {
        this.exportAttendanceExcel(ym, scope);
      });
    });

    container.querySelector('#btn-att-export-pdf')?.addEventListener('click', () => {
      askAttendanceExportScope('PDF', '#dc2626', (scope) => {
        this.exportAttendancePdf(ym, scope);
      });
    });

    container.querySelector('#btn-att-delete-month')?.addEventListener('click', () => {
      if (!confirm(`Xóa bảng chấm công tháng ${monthStr}/${yearStr}?`)) return;
      delete this.data.attendanceByMonth[ym];
      this.saveLocal(false);
      this.renderAttendanceTab(container);
      this.showToast(`Đã xóa bảng chấm công tháng ${monthStr}/${yearStr}.`, 'info');
    });
  }

  openLeaveFormsModal(ym, tabContainer) {
    const getMonthObj = () => {
      const m = this.getOrCreateMonthAttendance(ym);
      if (!Array.isArray(m.leaveForms)) m.leaveForms = [];
      return m;
    };
    getMonthObj();
    const [yearStr, monthStr] = ym.split('-');
    const employees = this.getEmployeesForMonth(ym, { attendanceOnly: true, activeOnly: true });

    document.getElementById('off-leave-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'off-leave-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 720px; width: 94vw; max-height: 88vh; display: flex; flex-direction: column;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <div>
            <h3 style="margin: 0; font-size: 1rem;"><i class="fa-solid fa-file-medical" style="color: #7c3aed;"></i> Đơn xin nghỉ phép — Tháng ${monthStr}/${yearStr}</h3>
            <div style="font-size: 0.76rem; color: var(--text-muted); margin-top: 2px;">Upload ảnh/PDF đơn xin nghỉ phép lên Drive (<code>MAIO_Data/02_QuanLy_VanPhong/DonXinNghiPhep/${ym}</code>)</div>
          </div>
          <button type="button" class="btn-close-leave-modal" style="background: none; border: none; font-size: 1.4rem; cursor: pointer;">&times;</button>
        </div>

        <div class="modal-body" style="padding: 14px 18px; overflow-y: auto; display: flex; flex-direction: column; gap: 12px;">
          <div id="leave-list-view" style="display: flex; flex-direction: column; gap: 10px;">
            <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; padding-bottom: 6px; border-bottom: 1px solid var(--border-color);">
              <div id="leave-list-title" style="font-weight: 700; font-size: 0.88rem; color: var(--text-main);">
                <i class="fa-solid fa-list-ul" style="color: #7c3aed; margin-right: 4px;"></i> Danh sách đơn xin nghỉ phép
              </div>
              <button type="button" id="btn-open-create-leave" class="button button-primary button-sm" style="background: #7c3aed; border-color: #7c3aed;">
                <i class="fa-solid fa-plus"></i> Tạo mới đơn xin nghỉ phép
              </button>
            </div>
            <div id="off-leave-list" style="display: flex; flex-direction: column; gap: 8px;"></div>
          </div>

          <div id="leave-form-view" style="display: none; flex-direction: column; gap: 10px;">
            <div id="leave-form-banner" style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; padding: 10px 12px; border-radius: 8px; background: #f5f3ff; border: 1px solid #ddd6fe;">
              <div id="leave-form-mode-title" style="font-weight: 700; font-size: 0.9rem; color: #6d28d9;">
                <i class="fa-solid fa-file-circle-plus"></i> Tạo mới đơn xin nghỉ phép
              </div>
              <button type="button" id="btn-back-leave-list" class="button button-outline button-sm">
                <i class="fa-solid fa-arrow-left"></i> Quay lại danh sách
              </button>
            </div>

            <form id="form-off-add-leave" style="background: var(--bg-card-subtle); border: 1px solid var(--border-color); border-radius: 10px; padding: 12px; display: flex; flex-direction: column; gap: 10px;">
              <div class="office-grid-3">
                <div class="office-field-group">
                  <label>Nhân viên *</label>
                  <select id="sel-leave-emp" required>
                    ${employees.map((e) => `<option value="${e.id}">${escapeHtml(e.name)}</option>`).join('')}
                  </select>
                </div>
                <div class="office-field-group">
                  <label>Từ ngày *</label>
                  <input type="date" id="inp-leave-from" value="${ym}-01" required>
                </div>
                <div class="office-field-group">
                  <label>Đến ngày *</label>
                  <input type="date" id="inp-leave-to" value="${ym}-01" required>
                </div>
              </div>
              <div class="office-grid-2">
                <div class="office-field-group">
                  <label>Lý do / Ghi chú</label>
                  <input type="text" id="inp-leave-note" placeholder="VD: Nghỉ phép năm...">
                </div>
                <div class="office-field-group">
                  <label>File đơn xin nghỉ phép (Ảnh / PDF)</label>
                  <input type="file" id="inp-leave-file" accept="image/*,.pdf" required style="padding: 4px;">
                  <div id="leave-file-edit-hint" style="display: none; font-size: 0.72rem; color: var(--text-muted); margin-top: 3px;"></div>
                </div>
              </div>
              <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px;">
                <label style="display: inline-flex; align-items: center; gap: 6px; font-size: 0.78rem; cursor: pointer;">
                  <input type="checkbox" id="chk-leave-auto-p" checked>
                  <span>Tự động đánh dấu <strong>P</strong> trên Bảng Chấm công & Ăn ca</span>
                </label>
                <div style="display: flex; gap: 6px; align-items: center;">
                  <button type="button" id="btn-cancel-edit-leave" class="button button-outline button-sm">Hủy</button>
                  <button type="submit" id="btn-submit-leave" class="button button-primary button-sm" style="background: #7c3aed; border-color: #7c3aed;">
                    <i class="fa-solid fa-cloud-arrow-up"></i> Tải lên & Lưu đơn mới
                  </button>
                </div>
              </div>
            </form>
          </div>
        </div>

        <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end;">
          <button type="button" class="button button-outline btn-close-leave-modal">Đóng</button>
        </div>
      </div>
    `;
    document.body.appendChild(modal);

    let editingLeaveId = null;
    const listViewEl = modal.querySelector('#leave-list-view');
    const listTitleEl = modal.querySelector('#leave-list-title');
    const formViewEl = modal.querySelector('#leave-form-view');
    const formBannerEl = modal.querySelector('#leave-form-banner');
    const formModeTitleEl = modal.querySelector('#leave-form-mode-title');
    const formEl = modal.querySelector('#form-off-add-leave');
    const empSel = modal.querySelector('#sel-leave-emp');
    const fromInp = modal.querySelector('#inp-leave-from');
    const toInp = modal.querySelector('#inp-leave-to');
    const noteInp = modal.querySelector('#inp-leave-note');
    const fileInp = modal.querySelector('#inp-leave-file');
    const fileHintEl = modal.querySelector('#leave-file-edit-hint');
    const autoPChk = modal.querySelector('#chk-leave-auto-p');
    const submitBtn = modal.querySelector('#btn-submit-leave');
    const cancelEditBtn = modal.querySelector('#btn-cancel-edit-leave');
    const backListBtn = modal.querySelector('#btn-back-leave-list');
    const openCreateBtn = modal.querySelector('#btn-open-create-leave');
    const listEl = modal.querySelector('#off-leave-list');

    const ensureEmpOption = (empId, empName) => {
      if (!empSel) return;
      const byId = Array.from(empSel.options).find((o) => o.value === empId);
      if (byId) {
        empSel.value = byId.value;
        return;
      }
      const byName = empName
        ? Array.from(empSel.options).find((o) => o.textContent.trim().toLowerCase() === empName.trim().toLowerCase())
        : null;
      if (byName) {
        empSel.value = byName.value;
        return;
      }
      if (empId || empName) {
        const opt = document.createElement('option');
        opt.value = empId || empName;
        opt.textContent = empName || empId;
        opt.dataset.tempExtra = '1';
        empSel.appendChild(opt);
        empSel.value = opt.value;
      }
    };

    const showListView = () => {
      editingLeaveId = null;
      if (listViewEl) listViewEl.style.display = 'flex';
      if (formViewEl) formViewEl.style.display = 'none';
    };

    const showCreateFormView = () => {
      editingLeaveId = null;
      formEl?.reset();
      Array.from(empSel?.options || []).forEach((o) => { if (o.dataset.tempExtra) o.remove(); });
      if (fromInp) fromInp.value = `${ym}-01`;
      if (toInp) toInp.value = `${ym}-01`;
      if (autoPChk) autoPChk.checked = true;
      if (fileInp) fileInp.required = true;
      if (fileHintEl) {
        fileHintEl.style.display = 'none';
        fileHintEl.textContent = '';
      }
      if (formBannerEl) {
        formBannerEl.style.background = '#f5f3ff';
        formBannerEl.style.borderColor = '#ddd6fe';
      }
      if (formModeTitleEl) {
        formModeTitleEl.style.color = '#6d28d9';
        formModeTitleEl.innerHTML = '<i class="fa-solid fa-file-circle-plus"></i> Tạo mới đơn xin nghỉ phép';
      }
      if (submitBtn) {
        submitBtn.style.background = '#7c3aed';
        submitBtn.style.borderColor = '#7c3aed';
        submitBtn.innerHTML = '<i class="fa-solid fa-cloud-arrow-up"></i> Tải lên & Lưu đơn mới';
      }
      if (listViewEl) listViewEl.style.display = 'none';
      if (formViewEl) formViewEl.style.display = 'flex';
    };

    const showEditFormView = (item) => {
      editingLeaveId = item.id;
      Array.from(empSel?.options || []).forEach((o) => { if (o.dataset.tempExtra) o.remove(); });
      ensureEmpOption(item.empId, item.empName);
      if (fromInp) fromInp.value = item.fromDate || `${ym}-01`;
      if (toInp) toInp.value = item.toDate || `${ym}-01`;
      if (noteInp) noteInp.value = item.note || '';
      if (fileInp) {
        fileInp.value = '';
        fileInp.required = false;
      }
      if (fileHintEl) {
        fileHintEl.style.display = 'block';
        fileHintEl.textContent = item.fileName
          ? `Để trống nếu giữ nguyên file: ${item.fileName}`
          : 'Chọn file mới nếu cần thay đổi.';
      }
      if (formBannerEl) {
        formBannerEl.style.background = '#fffbeb';
        formBannerEl.style.borderColor = '#fde68a';
      }
      if (formModeTitleEl) {
        formModeTitleEl.style.color = '#b45309';
        formModeTitleEl.innerHTML = `<i class="fa-solid fa-pen-to-square"></i> Chỉnh sửa đơn: ${escapeHtml(item.empName || '')}`;
      }
      if (submitBtn) {
        submitBtn.style.background = '#d97706';
        submitBtn.style.borderColor = '#d97706';
        submitBtn.innerHTML = '<i class="fa-solid fa-floppy-disk"></i> Lưu thay đổi';
      }
      if (listViewEl) listViewEl.style.display = 'none';
      if (formViewEl) formViewEl.style.display = 'flex';
    };

    const resetLeaveForm = () => {
      showListView();
    };

    openCreateBtn?.addEventListener('click', showCreateFormView);
    backListBtn?.addEventListener('click', showListView);
    cancelEditBtn?.addEventListener('click', showListView);

    const applyLeaveMarks = (targetEmpId, fromDate, toDate, mode = 'set') => {
      if (!targetEmpId || !fromDate || !toDate) return;
      const m = getMonthObj();
      const rec = m.records[targetEmpId] || (m.records[targetEmpId] = { workDays: {}, mealDays: {} });
      const daysCount = getDaysInMonth(ym);
      for (let d = 1; d <= daysCount; d++) {
        const key = pad2(d);
        const iso = `${ym}-${key}`;
        if (iso >= fromDate && iso <= toDate) {
          if (mode === 'clear') {
            if (rec.workDays[key] === 'P') rec.workDays[key] = '';
            if (rec.mealDays[key] === 'P') rec.mealDays[key] = '';
          } else {
            const { isSunday } = getDayOfWeekLabel(ym, d);
            rec.workDays[key] = isSunday ? '' : 'P';
            rec.mealDays[key] = 'P';
          }
        }
      }
    };

    const updateOuterLeaveCount = () => {
      const outerBtn = document.getElementById('btn-att-leave-forms');
      if (outerBtn) {
        const cnt = getMonthObj().leaveForms.length;
        outerBtn.innerHTML = `<i class="fa-solid fa-file-medical"></i> Đơn xin nghỉ phép (${cnt})`;
      }
    };

    const renderList = () => {
      const items = getMonthObj().leaveForms || [];
      if (listTitleEl) {
        listTitleEl.innerHTML = `<i class="fa-solid fa-list-ul" style="color: #7c3aed; margin-right: 4px;"></i> Danh sách đơn đã lưu (${items.length})`;
      }
      if (items.length === 0) {
        listEl.innerHTML = `<div style="text-align: center; padding: 24px; color: var(--text-muted); font-size: 0.82rem; border: 1px dashed var(--border-color); border-radius: 8px;">Chưa có đơn xin nghỉ phép nào trong tháng ${monthStr}/${yearStr}. Nhấn <strong>"Tạo mới đơn xin nghỉ phép"</strong> để thêm.</div>`;
        return;
      }
      listEl.innerHTML = items.map((item) => `
        <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; padding: 10px 12px; border: 1px solid ${item.id === editingLeaveId ? '#7c3aed' : 'var(--border-color)'}; border-radius: 8px; background: var(--bg-card);">
          <div>
            <div style="font-weight: 700; font-size: 0.85rem;">${escapeHtml(item.empName)} <span style="font-weight: 500; color: var(--text-muted);">(${formatDateVN(item.fromDate)} → ${formatDateVN(item.toDate)})</span></div>
            <div style="font-size: 0.76rem; color: var(--text-muted); margin-top: 2px;">${escapeHtml(item.note || '')} • <i class="fa-regular fa-file"></i> ${escapeHtml(item.fileName || '')}</div>
          </div>
          <div style="display: flex; gap: 6px; align-items: center;">
            ${item.webViewLink ? `<a href="${escapeHtml(item.webViewLink)}" target="_blank" rel="noopener noreferrer" class="button button-outline button-sm"><i class="fa-brands fa-google-drive"></i> Xem Drive</a>` : ''}
            ${item.localDataUrl ? `<button type="button" class="button button-outline button-sm btn-preview-leave" data-lid="${item.id}"><i class="fa-solid fa-eye"></i> Xem</button>` : ''}
            <button type="button" class="button button-outline button-sm btn-edit-leave" data-lid="${item.id}" title="Sửa đơn xin nghỉ phép"><i class="fa-solid fa-pen"></i></button>
            <button type="button" class="button button-outline button-sm btn-del-leave" data-lid="${item.id}" style="color: var(--danger); border-color: #fecaca;" title="Xóa đơn xin nghỉ phép"><i class="fa-solid fa-trash"></i></button>
          </div>
        </div>
      `).join('');

      listEl.querySelectorAll('.btn-preview-leave').forEach((btn) => {
        btn.addEventListener('click', () => {
          const item = items.find((i) => i.id === btn.getAttribute('data-lid'));
          if (item?.localDataUrl) window.open(item.localDataUrl, '_blank');
        });
      });

      listEl.querySelectorAll('.btn-edit-leave').forEach((btn) => {
        btn.addEventListener('click', () => {
          const item = items.find((i) => i.id === btn.getAttribute('data-lid'));
          if (!item) return;
          showEditFormView(item);
        });
      });

      listEl.querySelectorAll('.btn-del-leave').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const lid = btn.getAttribute('data-lid');
          if (!confirm('Xóa đơn xin nghỉ phép này?')) return;
          const curMonth = getMonthObj();
          curMonth.leaveForms = curMonth.leaveForms.filter((i) => i.id !== lid);
          curMonth.updatedAt = new Date().toISOString();
          if (editingLeaveId === lid) resetLeaveForm();
          this.saveLocal();
          clearTimeout(this._autoSyncTimer);
          await this.syncToDrive({ silent: true });
          updateOuterLeaveCount();
          renderList();
        });
      });
    };

    formEl?.addEventListener('submit', async (e) => {
      e.preventDefault();
      const empId = empSel?.value;
      const emp = employees.find((x) => x.id === empId) || (empId ? {
        id: empId,
        name: empSel?.options?.[empSel.selectedIndex]?.textContent?.trim() || empId,
      } : null);
      const fromDate = fromInp?.value;
      const toDate = toInp?.value;
      const note = noteInp?.value?.trim() || '';
      const file = fileInp?.files?.[0];
      const autoP = autoPChk?.checked;
      const isEditing = Boolean(editingLeaveId);
      const curMonthBefore = getMonthObj();
      const existingBefore = isEditing ? curMonthBefore.leaveForms.find((i) => i.id === editingLeaveId) : null;
      if (!emp || (!isEditing && !file)) return;
      if (fromDate && toDate && fromDate > toDate) {
        alert('Ngày kết thúc phải lớn hơn hoặc bằng ngày bắt đầu.');
        return;
      }

      submitBtn.disabled = true;
      submitBtn.innerHTML = file
        ? '<i class="fa-solid fa-spinner fa-spin"></i> Đang tải lên...'
        : '<i class="fa-solid fa-spinner fa-spin"></i> Đang lưu...';

      try {
        let driveFileId = existingBefore?.driveFileId || '';
        let webViewLink = existingBefore?.webViewLink || '';
        let localDataUrl = existingBefore?.localDataUrl || '';
        let fileName = existingBefore?.fileName || '';
        let mimeType = existingBefore?.mimeType || '';

        if (file) {
          driveFileId = '';
          webViewLink = '';
          localDataUrl = '';
          fileName = file.name;
          mimeType = file.type;

          if (gdrive && gdrive.isSignedIn() && !gdrive.currentUser?.isOffline) {
            const folderId = await gdrive.ensureFolderPath(['02_QuanLy_VanPhong', 'DonXinNghiPhep', ym]);
            const preloaded = await gdrive.listProjectFiles(folderId);
            const safeName = `${emp.name.replace(/[^\w.\-() ]+/g, '_')}_${Date.now()}_${file.name.replace(/[^\w.\-() ]+/g, '_')}`;
            const res = await gdrive.uploadBinaryFile(safeName, file, file.type || 'application/octet-stream', folderId, preloaded);
            if (res?.id) {
              driveFileId = res.id;
              webViewLink = res.webViewLink || `https://drive.google.com/file/d/${res.id}/view`;
            }
          }

          if (!driveFileId && file.type.startsWith('image/')) {
            localDataUrl = await new Promise((resolve) => {
              const r = new FileReader();
              r.onload = () => resolve(r.result);
              r.readAsDataURL(file);
            });
          }
        }

        const curMonth = getMonthObj();
        const existingItem = isEditing ? curMonth.leaveForms.find((i) => i.id === editingLeaveId) : null;
        if (isEditing && existingItem) {
          if (autoP) {
            applyLeaveMarks(existingItem.empId, existingItem.fromDate, existingItem.toDate, 'clear');
            applyLeaveMarks(emp.id, fromDate, toDate, 'set');
          }
          Object.assign(existingItem, {
            empId: emp.id,
            empName: emp.name,
            fromDate,
            toDate,
            note,
            fileName,
            mimeType,
            driveFileId,
            webViewLink,
            localDataUrl,
            updatedAt: new Date().toISOString(),
          });
        } else {
          curMonth.leaveForms.push({
            id: `LEAVE-${Date.now()}`,
            empId: emp.id,
            empName: emp.name,
            fromDate,
            toDate,
            note,
            fileName,
            mimeType,
            driveFileId,
            webViewLink,
            localDataUrl,
            uploadedAt: new Date().toISOString(),
          });

          if (autoP) {
            applyLeaveMarks(emp.id, fromDate, toDate, 'set');
          }
        }

        curMonth.updatedAt = new Date().toISOString();
        this.saveLocal();
        clearTimeout(this._autoSyncTimer);
        await this.syncToDrive({ silent: true });
        resetLeaveForm();
        updateOuterLeaveCount();
        renderList();
        this.showToast(
          isEditing ? `Đã cập nhật đơn xin nghỉ phép của ${emp.name}!` : `Đã lưu đơn xin nghỉ phép của ${emp.name}!`,
          'success'
        );
      } catch (err) {
        alert(`Lỗi tải đơn xin nghỉ phép: ${err.message}`);
      } finally {
        submitBtn.disabled = false;
        submitBtn.innerHTML = editingLeaveId
          ? '<i class="fa-solid fa-floppy-disk"></i> Lưu thay đổi'
          : '<i class="fa-solid fa-cloud-arrow-up"></i> Tải lên & Lưu đơn';
      }
    });

    const closeModal = () => {
      modal.remove();
      this.renderAttendanceTab(tabContainer);
    };
    modal.querySelectorAll('.btn-close-leave-modal').forEach((b) => b.addEventListener('click', closeModal));
    modal.addEventListener('click', (e) => { if (e.target === modal) closeModal(); });
    renderList();
  }

  exportAttendancePdf(ym, scope = 'both') {
    const monthObj = this.data.attendanceByMonth?.[ym];
    if (!monthObj) {
      alert('Tháng này chưa được tạo bảng chấm công.');
      return;
    }
    const daysCount = getDaysInMonth(ym);
    const [yearStr, monthStr] = ym.split('-');
    const employees = this.getEmployeesForMonth(ym, { attendanceOnly: true, activeOnly: true });
    const mealPrice = Number(monthObj.mealPrice ?? this.data.settings.mealPrice ?? 50000);
    const sig = this.data.settings.signers || {};

    const dayHeaders = [];
    for (let d = 1; d <= daysCount; d++) {
      dayHeaders.push({ d, key: pad2(d), ...getDayOfWeekLabel(ym, d) });
    }

    const buildPageHtml = (isMeal) => {
      let grandMealDays = 0;
      let grandMealMoney = 0;
      const rowsHtml = employees.map((emp, idx) => {
        const rec = monthObj.records[emp.id] || {};
        const dayMap = isMeal ? (rec.mealDays || {}) : (rec.workDays || {});
        const totalDays = isMeal
          ? this.calcMealDaysTotal(dayMap, daysCount)
          : this.calcWorkDaysTotal(dayMap, daysCount);
        const money = totalDays * mealPrice;
        if (isMeal) {
          grandMealDays += totalDays;
          grandMealMoney += money;
        }
        return `
          <tr>
            <td class="c-stt">${idx + 1}</td>
            <td class="c-name">${escapeHtml(emp.name)}</td>
            ${dayHeaders.map((h) => {
              const rawVal = dayMap[h.key] ?? '';
              const val = rawVal === 'X' ? 'x' : rawVal;
              return `<td class="c-day ${h.isSunday ? 'sun' : ''}">${escapeHtml(val)}</td>`;
            }).join('')}
            ${isMeal ? `
              <td class="c-tot">${totalDays}</td>
              <td class="c-money">${Math.round(money).toLocaleString('vi-VN')}</td>
              <td class="c-stk">${escapeHtml(emp.bankAccount || '')}</td>
              <td class="c-bank">${escapeHtml(emp.bankName || '')}</td>
            ` : `
              <td class="c-tot">${totalDays}</td>
            `}
          </tr>
        `;
      }).join('');

      return `
        <div class="pdf-page ${isMeal ? 'page-break' : ''}">
          <div class="hdr-company">${escapeHtml(this.data.settings.companyName || '')}</div>
          <div class="hdr-project">${escapeHtml(this.data.settings.projectName || '')}${this.data.settings.location ? ` - ${escapeHtml(this.data.settings.location)}` : ''}</div>
          <div class="hdr-title">${isMeal ? 'BẢNG CHẤM ĂN CA' : 'BẢNG CHẤM CÔNG'}</div>
          <div class="hdr-month">Tháng ${monthStr}/${yearStr}</div>

          <table>
            <thead>
              <tr>
                <th rowspan="3" class="c-stt">TT</th>
                <th rowspan="3" class="c-name-th">Họ và tên</th>
                <th colspan="${daysCount}">Ngày trong tháng ${monthStr}/${yearStr}</th>
                ${isMeal ? `
                  <th rowspan="3" class="c-tot">Ngày ở CT</th>
                  <th rowspan="3" class="c-money-th">Thành tiền</th>
                  <th rowspan="3" class="c-stk">STK</th>
                  <th rowspan="3" class="c-bank">Ngân hàng</th>
                ` : `
                  <th rowspan="3" class="c-tot-wide">Tổng số công</th>
                `}
              </tr>
              <tr>
                ${dayHeaders.map((h) => `<th class="c-day ${h.isSunday ? 'sun' : ''}">${h.label}</th>`).join('')}
              </tr>
              <tr>
                ${dayHeaders.map((h) => `<th class="c-day ${h.isSunday ? 'sun' : ''}">${h.key}</th>`).join('')}
              </tr>
            </thead>
            <tbody>
              ${rowsHtml}
              ${isMeal ? `
                <tr class="row-sum">
                  <td colspan="${2 + daysCount}" style="text-align:center; font-weight:bold;">Tổng số (a)</td>
                  <td class="c-tot"><strong>${grandMealDays} (a)</strong></td>
                  <td class="c-money"><strong>${Math.round(grandMealMoney).toLocaleString('vi-VN')}</strong></td>
                  <td colspan="2"></td>
                </tr>
              ` : ''}
            </tbody>
          </table>

          <div class="footer-wrap">
            <div class="legend-box">
              <div class="legend-title">Chú thích:</div>
              <table>
                <tr><td class="lg-k">NL</td><td>Nghỉ lễ, tết</td></tr>
                <tr><td class="lg-k">CN</td><td>Chủ nhật</td></tr>
                <tr><td class="lg-k">X</td><td>Đi làm</td></tr>
                <tr><td class="lg-k">/</td><td>Làm nửa ngày</td></tr>
                <tr><td class="lg-k">N</td><td>Nghỉ cả ngày</td></tr>
                <tr><td class="lg-k">NH</td><td>Nghỉ hè cùng công ty</td></tr>
                <tr><td class="lg-k">P</td><td>Nghỉ có phép</td></tr>
              </table>
            </div>
            <div class="right-footer">
              ${isMeal ? `
                <div class="meal-summary">
                  <div>- &nbsp; Tiền ăn ca cho các cán bộ/ nhân viên là: ${mealPrice.toLocaleString('vi-VN')} đồng/người/ngày (b)</div>
                  <div>- &nbsp; Thành tiền (axb): &nbsp;&nbsp; <strong>${Math.round(grandMealMoney).toLocaleString('vi-VN')} &nbsp; VNĐ</strong></div>
                </div>
              ` : '<div style="height: 16px;"></div>'}
              <div class="sig-grid">
                <div class="sig-col">
                  <div class="sig-role">${escapeHtml(sig.preparerRole || 'Người chấm công')}</div>
                  <div class="sig-img-wrap">${sig.preparerSig ? `<img src="${sig.preparerSig}" alt="">` : ''}</div>
                  <div class="sig-name">${escapeHtml(sig.preparerName || '')}</div>
                </div>
                <div class="sig-col">
                  <div class="sig-role">${escapeHtml(sig.directorRole || 'Trưởng BĐH Dự Án')}</div>
                  <div class="sig-img-wrap">${sig.directorSig ? `<img src="${sig.directorSig}" alt="">` : ''}</div>
                  <div class="sig-name">${escapeHtml(sig.directorName || '')}</div>
                </div>
                <div class="sig-col">
                  <div class="sig-role">${escapeHtml(sig.hrRole || 'Phòng Nhân sự & QHCC')}</div>
                  <div class="sig-img-wrap">${sig.hrSig ? `<img src="${sig.hrSig}" alt="">` : ''}</div>
                  <div class="sig-name">${escapeHtml(sig.hrName || '')}</div>
                </div>
              </div>
            </div>
          </div>
        </div>
      `;
    };

    const includeWork = scope === 'both' || scope === 'work';
    const includeMeal = scope === 'both' || scope === 'meal';
    const pdfTitlePrefix = scope === 'work' ? 'Bang_Cham_Cong' : scope === 'meal' ? 'Bang_Cham_An_Ca' : 'Bang_Cham_Cong_An_Ca';

    const html = `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8">
  <title>${pdfTitlePrefix}_${monthStr}_${yearStr}</title>
  <style>
    @page { size: A4 landscape; margin: 0; }
    * { box-sizing: border-box; }
    body { margin: 0; font-family: "Times New Roman", Times, serif; color: #000; background: #fff; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .pdf-page { width: 100%; padding: 8mm 9mm; }
    .page-break { page-break-before: always; }
    .hdr-company { font-size: 9.5pt; text-transform: uppercase; line-height: 1.3; }
    .hdr-project { font-size: 9.5pt; font-weight: bold; line-height: 1.3; margin-bottom: 4px; }
    .hdr-title { text-align: center; font-size: 13pt; font-weight: bold; margin-top: 2px; }
    .hdr-month { text-align: center; font-size: 10.5pt; font-style: italic; color: #b91c1c; margin-bottom: 6px; }
    table { width: 100%; border-collapse: collapse; font-size: 8.5pt; table-layout: fixed; }
    th, td { border: 1px solid #000; padding: 2px 2px; text-align: center; vertical-align: middle; line-height: 1.25; }
    thead th { font-weight: bold; }
    .c-stt { width: 22px; }
    .c-name-th { width: 118px; text-align: center; }
    .c-name { width: 118px; text-align: left; padding-left: 5px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    .c-day { width: 18px; font-size: 8pt; }
    .c-tot { width: 44px; }
    .c-tot-wide { width: 64px; }
    .c-money-th { width: 62px; }
    .c-money { width: 62px; text-align: right; padding-right: 4px; }
    .c-stk { width: 66px; font-size: 8pt; }
    .c-bank { width: 38px; font-size: 8pt; }
    .sun { background: #ffff00 !important; }
    .row-sum td { height: 22px; }
    .footer-wrap { display: flex; justify-content: space-between; align-items: flex-start; margin-top: 10px; gap: 16px; }
    .legend-box { width: 175px; font-size: 8.5pt; }
    .legend-title { font-weight: bold; font-style: italic; margin-bottom: 3px; }
    .legend-box table { width: 100%; border: none; font-size: 8.5pt; }
    .legend-box td { border: none; text-align: left; padding: 1px 2px; }
    .lg-k { width: 26px; font-weight: normal; }
    .right-footer { flex: 1; }
    .meal-summary { font-size: 9pt; line-height: 1.45; margin-bottom: 10px; padding-left: 24px; }
    .sig-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 12px; text-align: center; margin-top: 6px; }
    .sig-role { font-size: 9.5pt; font-weight: bold; }
    .sig-img-wrap { height: 84px; display: flex; align-items: center; justify-content: center; margin: 4px 0; }
    .sig-img-wrap img { max-height: 78px; max-width: 190px; object-fit: contain; }
    .sig-name { font-size: 9.5pt; font-weight: bold; }
  </style>
</head>
<body>
  ${includeWork ? buildPageHtml(false) : ''}
  ${includeMeal ? (includeWork ? buildPageHtml(true) : buildPageHtml(true).replace('page-break', '')) : ''}
  <script>
    window.onload = function () {
      setTimeout(function () { window.print(); }, 250);
    };
  <\/script>
</body>
</html>`;

    const win = window.open('', '_blank', 'width=1200,height=820');
    if (!win) {
      alert('Trình duyệt đang chặn cửa sổ bật lên (pop-up). Vui lòng cho phép pop-up để xuất PDF.');
      return;
    }
    win.document.open();
    win.document.write(html);
    win.document.close();
  }

  async exportAttendanceExcel(ym, scope = 'both') {
    if (!window.ExcelJS) {
      alert('Thư viện ExcelJS chưa sẵn sàng. Vui lòng tải lại trang.');
      return;
    }
    const monthObj = this.getOrCreateMonthAttendance(ym);
    const daysCount = getDaysInMonth(ym);
    const [yearStr, monthStr] = ym.split('-');
    const employees = this.getEmployeesForMonth(ym, { attendanceOnly: true, activeOnly: true });
    const mealPrice = Number(monthObj.mealPrice ?? this.data.settings.mealPrice ?? 50000);
    const sig = this.data.settings.signers || {};

    const wb = new window.ExcelJS.Workbook();
    const borderThin = {
      top: { style: 'thin', color: { argb: 'FF000000' } },
      left: { style: 'thin', color: { argb: 'FF000000' } },
      bottom: { style: 'thin', color: { argb: 'FF000000' } },
      right: { style: 'thin', color: { argb: 'FF000000' } },
    };
    const yellowFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };

    const addSigImage = (ws, dataUrl, colStart, rowStart) => {
      if (!dataUrl || !String(dataUrl).startsWith('data:image/')) return;
      const extMatch = dataUrl.match(/^data:image\/(png|jpeg|jpg|webp)/i);
      const ext = extMatch ? (extMatch[1].toLowerCase() === 'jpg' ? 'jpeg' : extMatch[1].toLowerCase()) : 'png';
      if (ext === 'webp') return;
      try {
        const imgId = wb.addImage({ base64: dataUrl, extension: ext });
        ws.addImage(imgId, {
          tl: { col: colStart, row: rowStart },
          ext: { width: 120, height: 48 },
        });
      } catch (_) {}
    };

    const buildSheet = (sheetName, isMeal) => {
      const ws = wb.addWorksheet(sheetName);
      const totalCols = 2 + daysCount + (isMeal ? 4 : 1);

      ws.getCell('A1').value = this.data.settings.companyName;
      ws.getCell('A1').font = { name: 'Times New Roman', size: 11, bold: true };
      ws.getCell('A2').value = `${this.data.settings.projectName}${this.data.settings.location ? ` - ${this.data.settings.location}` : ''}`;
      ws.getCell('A2').font = { name: 'Times New Roman', size: 11, bold: true };

      ws.mergeCells(4, 1, 4, totalCols);
      const titleCell = ws.getCell(4, 1);
      titleCell.value = isMeal ? 'BẢNG CHẤM ĂN CA' : 'BẢNG CHẤM CÔNG';
      titleCell.font = { name: 'Times New Roman', size: 14, bold: true };
      titleCell.alignment = { horizontal: 'center', vertical: 'middle' };

      ws.mergeCells(5, 1, 5, totalCols);
      const subCell = ws.getCell(5, 1);
      subCell.value = `Tháng ${monthStr}/${yearStr}`;
      subCell.font = { name: 'Times New Roman', size: 11, italic: true, color: { argb: 'FFDC2626' } };
      subCell.alignment = { horizontal: 'center', vertical: 'middle' };

      const hRow1 = 7;
      const hRow2 = 8;
      const hRow3 = 9;

      ws.mergeCells(hRow1, 1, hRow3, 1);
      ws.getCell(hRow1, 1).value = 'TT';
      ws.mergeCells(hRow1, 2, hRow3, 2);
      ws.getCell(hRow1, 2).value = 'Họ và tên';
      ws.mergeCells(hRow1, 3, hRow1, 2 + daysCount);
      ws.getCell(hRow1, 3).value = `Ngày trong tháng ${monthStr}/${yearStr}`;

      if (isMeal) {
        const extraLabels = ['Ngày ở CT', 'Thành tiền', 'STK', 'Ngân hàng'];
        extraLabels.forEach((lbl, i) => {
          const col = 3 + daysCount + i;
          ws.mergeCells(hRow1, col, hRow3, col);
          ws.getCell(hRow1, col).value = lbl;
        });
      } else {
        const col = 3 + daysCount;
        ws.mergeCells(hRow1, col, hRow3, col);
        ws.getCell(hRow1, col).value = 'Tổng số công';
      }

      for (let d = 1; d <= daysCount; d++) {
        const col = 2 + d;
        const { label, isSunday } = getDayOfWeekLabel(ym, d);
        ws.getCell(hRow2, col).value = label;
        ws.getCell(hRow3, col).value = pad2(d);
        if (isSunday) {
          ws.getCell(hRow2, col).fill = yellowFill;
          ws.getCell(hRow3, col).fill = yellowFill;
        }
      }

      for (let r = hRow1; r <= hRow3; r++) {
        for (let c = 1; c <= totalCols; c++) {
          const cell = ws.getCell(r, c);
          cell.font = { name: 'Times New Roman', size: 10, bold: true };
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
          cell.border = borderThin;
        }
      }

      const firstEmpRow = hRow3 + 1;
      const lastEmpRow = firstEmpRow + Math.max(0, employees.length - 1);
      const lastDayCol = colLetter(2 + daysCount);
      const countColIdx = 3 + daysCount;
      const countCol = colLetter(countColIdx);
      const moneyColIdx = 4 + daysCount;
      const moneyCol = colLetter(moneyColIdx);
      const sumRowIdx = lastEmpRow + 1;
      const mealPriceRow = isMeal ? sumRowIdx + 2 : 0;
      const mealPriceCol = 'L';

      let rowIdx = firstEmpRow;
      let sumMealDays = 0;
      let sumMealMoney = 0;

      employees.forEach((emp, idx) => {
        const rec = monthObj.records[emp.id] || {};
        const dayMap = isMeal ? (rec.mealDays || {}) : (rec.workDays || {});
        const totalDays = isMeal
          ? this.calcMealDaysTotal(dayMap, daysCount)
          : this.calcWorkDaysTotal(dayMap, daysCount);
        const money = totalDays * mealPrice;
        sumMealDays += totalDays;
        sumMealMoney += money;

        ws.getCell(rowIdx, 1).value = idx + 1;
        ws.getCell(rowIdx, 2).value = emp.name;
        for (let d = 1; d <= daysCount; d++) {
          const col = 2 + d;
          const { isSunday } = getDayOfWeekLabel(ym, d);
          const cell = ws.getCell(rowIdx, col);
          const cellVal = dayMap[pad2(d)] || '';
          cell.value = cellVal === 'X' ? 'x' : cellVal;
          if (isSunday) cell.fill = yellowFill;
        }

        if (isMeal) {
          ws.getCell(rowIdx, countColIdx).value = {
            formula: `COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"X")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"x")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"P")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"p")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"/")*0.5`,
            result: totalDays,
          };
          const mCell = ws.getCell(rowIdx, moneyColIdx);
          mCell.value = {
            formula: `${countCol}${rowIdx}*$${mealPriceCol}$${mealPriceRow}`,
            result: Math.round(money),
          };
          mCell.numFmt = '#,##0';
          ws.getCell(rowIdx, 5 + daysCount).value = emp.bankAccount || '';
          ws.getCell(rowIdx, 6 + daysCount).value = emp.bankName || '';
        } else {
          ws.getCell(rowIdx, countColIdx).value = {
            formula: `COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"X")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"x")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"NL")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"P")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"p")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"/")*0.5`,
            result: totalDays,
          };
        }

        for (let c = 1; c <= totalCols; c++) {
          const cell = ws.getCell(rowIdx, c);
          cell.font = { name: 'Times New Roman', size: 10 };
          cell.border = borderThin;
          cell.alignment = {
            horizontal: c === 2 ? 'left' : (isMeal && c === moneyColIdx ? 'right' : 'center'),
            vertical: 'middle',
          };
        }
        ws.getRow(rowIdx).height = 20;
        rowIdx++;
      });

      if (isMeal) {
        ws.mergeCells(rowIdx, 1, rowIdx, 2 + daysCount);
        ws.getCell(rowIdx, 1).value = 'Tổng số (a)';
        const totDaysCell = ws.getCell(rowIdx, countColIdx);
        totDaysCell.value = employees.length > 0
          ? { formula: `SUM(${countCol}${firstEmpRow}:${countCol}${lastEmpRow})`, result: sumMealDays }
          : 0;
        totDaysCell.numFmt = '0" (a)"';

        const totMoneyCell = ws.getCell(rowIdx, moneyColIdx);
        totMoneyCell.value = employees.length > 0
          ? { formula: `SUM(${moneyCol}${firstEmpRow}:${moneyCol}${lastEmpRow})`, result: Math.round(sumMealMoney) }
          : 0;
        totMoneyCell.numFmt = '#,##0';
        for (let c = 1; c <= totalCols; c++) {
          const cell = ws.getCell(rowIdx, c);
          cell.font = { name: 'Times New Roman', size: 10, bold: true };
          cell.border = borderThin;
          cell.alignment = { horizontal: c === moneyColIdx ? 'right' : 'center', vertical: 'middle' };
        }
        rowIdx += 2;

        ws.getCell(rowIdx, 6).value = '- Tiền ăn ca cho các cán bộ/ nhân viên là:';
        ws.getCell(rowIdx, 6).font = { name: 'Times New Roman', size: 10 };
        const priceCell = ws.getCell(`${mealPriceCol}${rowIdx}`);
        priceCell.value = mealPrice;
        priceCell.numFmt = '#,##0" đồng/người/ngày (b)"';
        priceCell.font = { name: 'Times New Roman', size: 10, bold: true };

        ws.getCell(rowIdx + 1, 6).value = '- Thành tiền (axb):';
        ws.getCell(rowIdx + 1, 6).font = { name: 'Times New Roman', size: 10 };
        const axbCell = ws.getCell(`${mealPriceCol}${rowIdx + 1}`);
        axbCell.value = {
          formula: `${countCol}${sumRowIdx}*${mealPriceCol}${rowIdx}`,
          result: Math.round(sumMealMoney),
        };
        axbCell.numFmt = '#,##0" VNĐ"';
        axbCell.font = { name: 'Times New Roman', size: 10, bold: true };
      } else {
        rowIdx += 1;
      }

      // Bảng chú thích bên trái
      const legendStart = rowIdx;
      const legends = [
        ['Chú thích:', ''],
        ['NL', 'Nghỉ lễ, tết'],
        ['CN', 'Chủ nhật'],
        ['X', 'Đi làm'],
        ['/', 'Làm nửa ngày'],
        ['N', 'Nghỉ cả ngày'],
        ['NH', 'Nghỉ hè cùng công ty'],
        ['P', 'Nghỉ có phép'],
      ];
      legends.forEach(([k, v], i) => {
        ws.getCell(legendStart + i, 1).value = k;
        ws.getCell(legendStart + i, 2).value = v;
        ws.getCell(legendStart + i, 1).font = { name: 'Times New Roman', size: 9, bold: i === 0 };
        ws.getCell(legendStart + i, 2).font = { name: 'Times New Roman', size: 9, bold: i === 0 };
      });

      // Khu vực chữ ký
      const sigRow = isMeal ? legendStart + 3 : legendStart + 1;
      const colPrep = 7;
      const colDir = Math.max(15, Math.floor(daysCount / 2) + 2);
      const colHr = Math.max(24, daysCount - 2);

      ws.getCell(sigRow, colPrep).value = sig.preparerRole || 'Người chấm công';
      ws.getCell(sigRow, colDir).value = sig.directorRole || 'Trưởng BĐH Dự Án';
      ws.getCell(sigRow, colHr).value = sig.hrRole || 'Phòng Nhân sự & QHCC';
      [colPrep, colDir, colHr].forEach((c) => {
        ws.getCell(sigRow, c).font = { name: 'Times New Roman', size: 10, bold: true };
        ws.getCell(sigRow, c).alignment = { horizontal: 'center' };
      });

      addSigImage(ws, sig.preparerSig, colPrep - 1, sigRow);
      addSigImage(ws, sig.directorSig, colDir - 1, sigRow);
      addSigImage(ws, sig.hrSig, colHr - 1, sigRow);

      const nameRow = sigRow + 4;
      ws.getCell(nameRow, colPrep).value = sig.preparerName || '';
      ws.getCell(nameRow, colDir).value = sig.directorName || '';
      ws.getCell(nameRow, colHr).value = sig.hrName || '';
      [colPrep, colDir, colHr].forEach((c) => {
        ws.getCell(nameRow, c).font = { name: 'Times New Roman', size: 10, bold: true };
        ws.getCell(nameRow, c).alignment = { horizontal: 'center' };
      });

      ws.getColumn(1).width = 5;
      ws.getColumn(2).width = 24;
      for (let d = 1; d <= daysCount; d++) ws.getColumn(2 + d).width = 3.6;
      if (isMeal) {
        ws.getColumn(3 + daysCount).width = 11;
        ws.getColumn(4 + daysCount).width = 14;
        ws.getColumn(5 + daysCount).width = 15;
        ws.getColumn(6 + daysCount).width = 11;
      } else {
        ws.getColumn(3 + daysCount).width = 13;
      }

      ws.pageSetup = {
        paperSize: 9,
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 1,
        margins: { left: 0.25, right: 0.25, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 },
      };
    };

    if (scope === 'both' || scope === 'work') buildSheet('Cham Cong', false);
    if (scope === 'both' || scope === 'meal') buildSheet('Cham An Ca', true);

    const filePrefix = scope === 'work' ? 'Bang_Cham_Cong' : scope === 'meal' ? 'Bang_Cham_An_Ca' : 'Bang_Cham_Cong_An_Ca';
    const scopeLabel = scope === 'work' ? 'Chấm công' : scope === 'meal' ? 'Chấm ăn ca' : 'Chấm công & Ăn ca';

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${filePrefix}_${monthStr}_${yearStr}.xlsx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    this.showToast(`Đã xuất file Excel ${scopeLabel} tháng ${monthStr}/${yearStr}!`, 'success');
  }

  // ==================== TAB 2: KPI TUẦN ====================
  renderKpiWeekTab(container) {
    const weeks = this.data.weeklyKpis || [];
    if (!this.selectedWeekId && weeks.length > 0) {
      this.selectedWeekId = weeks[weeks.length - 1].id;
    }
    const activeWeek = weeks.find((w) => w.id === this.selectedWeekId) || null;
    const weekYm = activeWeek?.month || activeWeek?.startDate?.slice(0, 7) || currentMonthIso();
    const employees = this.getEmployeesForMonth(weekYm, { activeOnly: true });
    if (!employees.some((e) => e.id === this.selectedKpiEmpId) && employees[0]) {
      this.selectedKpiEmpId = employees[0].id;
    }
    const activeEmp = employees.find((e) => e.id === this.selectedKpiEmpId) || employees[0];

    let activeEval = null;
    if (activeWeek && activeEmp) {
      if (!activeWeek.evaluations) activeWeek.evaluations = {};
      if (!activeWeek.evaluations[activeEmp.id]) {
        activeWeek.evaluations[activeEmp.id] = this.getDefaultKpiEvalForEmp(activeEmp, 'Tuần', 7);
      }
      activeEval = activeWeek.evaluations[activeEmp.id];
    }

    container.innerHTML = `
      <div class="office-card" style="margin-bottom: 12px;">
        <div class="office-toolbar">
          <div>
            <h3 style="margin: 0; font-size: 0.98rem;"><i class="fa-solid fa-table-list" style="color: var(--primary);"></i> BẢNG TỔNG HỢP KPI TUẦN</h3>
            <div style="font-size: 0.78rem; color: var(--text-muted);">${escapeHtml(this.data.settings.projectName)} • ${escapeHtml(this.data.settings.location)}</div>
          </div>
          <div class="office-toolbar-group">
            <button type="button" id="btn-kpi-add-week" class="button button-primary button-sm">
              <i class="fa-solid fa-plus"></i> Thêm tuần mới
            </button>
            <button type="button" id="btn-kpi-export-week" class="button button-outline button-sm" style="color: #059669; border-color: #6ee7b7;" ${weeks.length === 0 ? 'disabled' : ''}>
              <i class="fa-solid fa-file-excel"></i> Xuất Excel KPI Tuần
            </button>
          </div>
        </div>

        <div class="att-table-wrap">
          <table class="kpi-table">
            <thead>
              <tr>
                <th rowspan="2">TT</th>
                <th rowspan="2">Tuần</th>
                <th rowspan="2">Từ ngày</th>
                <th rowspan="2">Đến ngày</th>
                <th colspan="3">Sản lượng (Triệu đồng)</th>
                <th colspan="3">IPC (Triệu đồng)</th>
                <th rowspan="2">Điểm KPI TB</th>
                <th rowspan="2">Thao tác</th>
              </tr>
              <tr>
                <th>Kế hoạch</th>
                <th>Kết quả</th>
                <th>Tỷ lệ</th>
                <th>Kế hoạch</th>
                <th>Kết quả</th>
                <th>Tỷ lệ</th>
              </tr>
            </thead>
            <tbody>
              ${weeks.length === 0 ? `
                <tr><td colspan="12" style="text-align: center; padding: 24px; color: var(--text-muted);">Chưa có tuần KPI nào. Bấm <strong>+ Thêm tuần mới</strong> để bắt đầu theo dõi.</td></tr>
              ` : weeks.map((w, idx) => {
                const outRatio = w.outputPlan > 0 ? `${((w.outputActual / w.outputPlan) * 100).toFixed(1)}%` : '—';
                const ipcRatio = w.ipcPlan > 0 ? `${((w.ipcActual / w.ipcPlan) * 100).toFixed(1)}%` : '—';
                const evalList = Object.values(w.evaluations || {});
                const avgKpi = evalList.length > 0
                  ? (evalList.reduce((acc, ev) => acc + this.computeKpiScores(ev).totalScore, 0) / evalList.length).toFixed(2)
                  : '—';
                const isSel = w.id === this.selectedWeekId;
                return `
                  <tr data-week-row="${w.id}" style="cursor: pointer; ${isSel ? 'background: rgba(37,99,235,0.08);' : ''}">
                    <td style="text-align: center;">${idx + 1}</td>
                    <td style="text-align: center;"><strong>${escapeHtml(w.weekCode)}</strong></td>
                    <td style="text-align: center;">${formatDateVN(w.startDate)}</td>
                    <td style="text-align: center;">${formatDateVN(w.endDate)}</td>
                    <td style="text-align: right;">${Number(w.outputPlan || 0).toLocaleString('vi-VN', { maximumFractionDigits: 2 })}</td>
                    <td style="text-align: right;">${Number(w.outputActual || 0).toLocaleString('vi-VN', { maximumFractionDigits: 2 })}</td>
                    <td style="text-align: center;">${outRatio}</td>
                    <td style="text-align: right;">${Number(w.ipcPlan || 0).toLocaleString('vi-VN', { maximumFractionDigits: 2 })}</td>
                    <td style="text-align: right;">${Number(w.ipcActual || 0).toLocaleString('vi-VN', { maximumFractionDigits: 2 })}</td>
                    <td style="text-align: center;">${ipcRatio}</td>
                    <td style="text-align: center;"><strong>${avgKpi}</strong></td>
                    <td style="text-align: center;">
                      <button type="button" class="button button-outline button-sm btn-del-kpi-week" data-week-id="${w.id}" style="color: var(--danger); border-color: #fecaca; padding: 2px 7px;" title="Xóa tuần">
                        <i class="fa-solid fa-trash"></i>
                      </button>
                    </td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </div>

      ${activeWeek && activeEmp && activeEval ? this.buildKpiDetailCardHtml({
        mode: 'week',
        title: `BẢNG ĐÁNH GIÁ KPI TUẦN (${formatDateVN(activeWeek.startDate)} - ${formatDateVN(activeWeek.endDate)})`,
        week: activeWeek,
        employees,
        activeEmp,
        ev: activeEval,
      }) : ''}
    `;

    container.querySelector('#btn-kpi-add-week')?.addEventListener('click', () => {
      const lastWeek = weeks[weeks.length - 1];
      let startIso = todayIso();
      if (lastWeek?.endDate) {
        const d = new Date(lastWeek.endDate);
        d.setDate(d.getDate() + 1);
        startIso = `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
      }
      const endD = new Date(startIso);
      endD.setDate(endD.getDate() + 6);
      const endIso = `${endD.getFullYear()}-${pad2(endD.getMonth() + 1)}-${pad2(endD.getDate())}`;
      const weekCode = `${startIso.slice(8, 10)}${startIso.slice(5, 7)}`;
      const newW = {
        id: `W-${Date.now()}`,
        month: startIso.slice(0, 7),
        weekCode,
        startDate: startIso,
        endDate: endIso,
        outputPlan: 0,
        outputActual: 0,
        ipcPlan: 0,
        ipcActual: 0,
        evaluations: {},
      };
      this.data.weeklyKpis.push(newW);
      this.selectedWeekId = newW.id;
      this.saveLocal();
      this.renderKpiWeekTab(container);
    });

    container.querySelectorAll('[data-week-row]').forEach((tr) => {
      tr.addEventListener('click', (e) => {
        if (e.target.closest('.btn-del-kpi-week')) return;
        this.selectedWeekId = tr.getAttribute('data-week-row');
        this.renderKpiWeekTab(container);
      });
    });

    container.querySelectorAll('.btn-del-kpi-week').forEach((btn) => {
      btn.addEventListener('click', () => {
        const wid = btn.getAttribute('data-week-id');
        if (!confirm('Xóa tuần KPI này?')) return;
        this.data.weeklyKpis = (this.data.weeklyKpis || []).filter((w) => w.id !== wid);
        if (this.selectedWeekId === wid) this.selectedWeekId = this.data.weeklyKpis[0]?.id || '';
        this.saveLocal();
        this.renderKpiWeekTab(container);
      });
    });

    container.querySelector('#btn-kpi-export-week')?.addEventListener('click', () => {
      this.exportKpiWeekExcel();
    });

    if (activeWeek && activeEmp && activeEval) {
      this.bindKpiDetailEvents(container, {
        mode: 'week',
        week: activeWeek,
        activeEmp,
        ev: activeEval,
        rerender: () => this.renderKpiWeekTab(container),
      });
    }
  }

  // ==================== TAB 3: KPI THÁNG ====================
  renderKpiMonthTab(container) {
    const ym = this.selectedKpiMonth || currentMonthIso();
    const [yearStr, monthStr] = ym.split('-');
    const daysCount = getDaysInMonth(ym);
    const monthKpi = this.data.monthlyKpis?.[ym] || null;
    const allKpiKeys = Object.keys(this.data.monthlyKpis || {}).sort().reverse();
    const savedKpiMonths = allKpiKeys.filter((m) => this.data.monthlyKpis[m]?.status !== 'draft');
    const draftKpiMonths = allKpiKeys.filter((m) => this.data.monthlyKpis[m]?.status === 'draft');
    const isDraft = monthKpi?.status === 'draft';
    const isKpiEditable = Boolean(monthKpi) && (isDraft || this.editingKpiMonth === ym);
    const employees = this.getEmployeesForMonth(ym, { activeOnly: true });

    if (!employees.some((e) => e.id === this.selectedKpiEmpId) && employees[0]) {
      this.selectedKpiEmpId = employees[0].id;
    }

    if (monthKpi) {
      employees.forEach((emp) => {
        if (!monthKpi.evaluations[emp.id]) {
          monthKpi.evaluations[emp.id] = this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
        }
      });
    }

    const activeEmp = employees.find((e) => e.id === this.selectedKpiEmpId) || employees[0];
    const activeEval = monthKpi && activeEmp ? monthKpi.evaluations[activeEmp.id] : null;

    container.innerHTML = `
      <div class="office-card" style="margin-bottom: 12px;">
        <div class="office-toolbar">
          <div class="office-toolbar-group">
            <label style="font-size: 0.82rem; font-weight: 600;">Tháng KPI:</label>
            ${this.renderMonthPickerHtml('kpi-month-picker', ym, allKpiKeys)}
            ${monthKpi ? `
              <span style="display:inline-flex; align-items:center; gap:5px; padding:3px 9px; border-radius:999px; font-size:0.74rem; font-weight:700; ${isDraft ? 'background:#fef3c7; color:#b45309; border:1px solid #fde68a;' : 'background:#dcfce7; color:#15803d; border:1px solid #bbf7d0;'}">
                <i class="fa-solid ${isDraft ? 'fa-pen-to-square' : 'fa-circle-check'}"></i>
                ${isDraft ? 'Bản nháp (chưa chốt)' : (isKpiEditable ? 'Đang chỉnh sửa' : 'Đã lưu lịch sử')}
              </span>
            ` : ''}
            <button type="button" id="btn-kpi-open-settings" class="button button-outline button-sm" title="Thiết lập thang xếp loại KPI (AA, A, B, C, D) và quy tắc đánh giá">
              <i class="fa-solid fa-sliders"></i> Cài đặt xếp loại
            </button>
            ${monthKpi && isKpiEditable ? `
              <button type="button" id="btn-kpi-random-a" class="button button-outline button-sm" style="color: #059669; border-color: #a7f3d0; background: #ecfdf5;" title="Chấm điểm ngẫu nhiên xếp loại A cho các thành viên đang chọn và tự chia ngược xuống bảng KPI">
                <i class="fa-solid fa-dice"></i> Random A
              </button>
            ` : ''}
          </div>
          ${monthKpi ? `
            <div class="office-toolbar-group">
              ${isKpiEditable ? `
                <button type="button" id="btn-kpi-save-history" class="button button-primary button-sm" style="background: ${isDraft ? '#2563eb' : '#0284c7'}; border-color: ${isDraft ? '#2563eb' : '#0284c7'};" title="Lưu & chốt KPI tháng ${monthStr}/${yearStr} vào lịch sử">
                  <i class="fa-solid fa-floppy-disk"></i> ${isDraft ? 'Lưu & Chốt KPI' : 'Lưu thay đổi'}
                </button>
              ` : `
                <button type="button" id="btn-kpi-edit-mode" class="button button-outline button-sm" style="color: #2563eb; border-color: #bfdbfe; background: #eff6ff;" title="Mở khóa để chỉnh sửa KPI tháng đã lưu">
                  <i class="fa-solid fa-pen-to-square"></i> Chỉnh sửa
                </button>
              `}
              <button type="button" id="btn-kpi-export-month" class="button button-primary button-sm" style="background: #059669; border-color: #059669;">
                <i class="fa-solid fa-file-excel"></i> Xuất Excel KPI Tháng
              </button>
              <button type="button" id="btn-kpi-export-pdf" class="button button-primary button-sm" style="background: #dc2626; border-color: #dc2626;" title="Xuất PDF Bảng tổng hợp & Bảng đánh giá KPI của các thành viên được chọn">
                <i class="fa-solid fa-file-pdf"></i> Xuất PDF (<span id="kpi-pdf-count">${employees.filter((e) => !this.selectedKpiPdfEmpIds || this.selectedKpiPdfEmpIds.has(e.id)).length}</span>)
              </button>
              <button type="button" id="btn-kpi-delete-month" class="button button-outline button-sm" style="color: #dc2626; border-color: #fecaca;" title="Xóa KPI tháng ${monthStr}/${yearStr}">
                <i class="fa-solid fa-trash"></i>
              </button>
            </div>
          ` : ''}
        </div>

        ${savedKpiMonths.length > 0 ? `
          <div class="office-history-pills">
            <span style="font-size: 0.76rem; color: #15803d; font-weight: 700;"><i class="fa-solid fa-box-archive"></i> Lịch sử KPI đã lưu (${savedKpiMonths.length}):</span>
            ${savedKpiMonths.map((m) => `
              <button type="button" class="office-history-pill ${m === ym ? 'active' : ''}" data-kpi-hist-month="${m}">
                <i class="fa-solid fa-check" style="font-size: 0.68rem;"></i> Tháng ${m.split('-')[1]}/${m.split('-')[0]}
              </button>
            `).join('')}
          </div>
        ` : ''}

        ${draftKpiMonths.length > 0 ? `
          <div class="office-history-pills" style="margin-top: 6px;">
            <span style="font-size: 0.76rem; color: #b45309; font-weight: 700;"><i class="fa-solid fa-pen-ruler"></i> Bản nháp chưa chốt (${draftKpiMonths.length}):</span>
            ${draftKpiMonths.map((m) => `
              <button type="button" class="office-history-pill ${m === ym ? 'active' : ''}" data-kpi-hist-month="${m}" style="border-color: #fcd34d; background: ${m === ym ? '#d97706' : '#fffbeb'}; color: ${m === ym ? '#fff' : '#b45309'};">
                Tháng ${m.split('-')[1]}/${m.split('-')[0]} (Nháp)
              </button>
            `).join('')}
          </div>
        ` : ''}

        ${!monthKpi ? `
          <div style="margin-top: 18px; padding: 42px 24px; text-align: center; border: 2px dashed var(--border-color); border-radius: 14px; background: var(--bg-main);">
            <div style="font-size: 2.2rem; color: #94a3b8; margin-bottom: 10px;"><i class="fa-solid fa-award"></i></div>
            <div style="font-size: 1rem; font-weight: 700; color: var(--text-main); margin-bottom: 6px;">
              Tháng ${monthStr}/${yearStr} chưa có bảng đánh giá KPI
            </div>
            <div style="font-size: 0.84rem; color: var(--text-muted); margin-bottom: 18px;">
              Nhấn nút bên dưới để khởi tạo bảng KPI tháng ${monthStr}/${yearStr} (${employees.length} nhân sự), chấm điểm hoặc Random A rồi bấm <strong>Lưu &amp; Chốt KPI</strong> khi hoàn tất.
            </div>
            <button type="button" id="btn-kpi-create-month" class="button button-primary" style="padding: 9px 20px; font-weight: 700;">
              <i class="fa-solid fa-plus"></i> Tạo KPI tháng ${monthStr}/${yearStr}
            </button>
          </div>
        ` : `
          <div style="text-align: center; margin: 10px 0;">
            <div style="font-weight: 800; font-size: 0.96rem;">BẢNG TỔNG HỢP ĐÁNH GIÁ KẾT QUẢ HOÀN THÀNH CÔNG VIỆC TRONG THÁNG</div>
            <div style="font-size: 0.8rem; color: var(--text-muted);">Kỳ đánh giá: Từ ngày 01/${monthStr}/${yearStr} đến ngày ${pad2(daysCount)}/${monthStr}/${yearStr}</div>
          </div>

          <div class="att-table-wrap">
            <table class="kpi-table">
              <thead>
                <tr>
                  <th style="width: 38px;"><input type="checkbox" id="chk-kpi-pdf-all" title="Chọn / bỏ chọn tất cả thành viên khi xuất PDF" ${employees.every((e) => !this.selectedKpiPdfEmpIds || this.selectedKpiPdfEmpIds.has(e.id)) ? 'checked' : ''}></th>
                  <th style="width: 48px;">STT</th>
                  <th>Họ và tên</th>
                  <th>Chức danh</th>
                  <th style="width: 170px;">Tổng điểm hoàn thành CV</th>
                  <th style="width: 140px;">Xếp loại</th>
                </tr>
              </thead>
              <tbody>
                ${employees.map((emp, idx) => {
                  const ev = monthKpi.evaluations[emp.id];
                  const total = this.computeKpiScores(ev).totalScore;
                  const grade = this.getGradeFromScore(total, emp);
                  const isSel = emp.id === activeEmp?.id;
                  const isChecked = !this.selectedKpiPdfEmpIds || this.selectedKpiPdfEmpIds.has(emp.id);
                  return `
                    <tr data-kpi-emp-row="${emp.id}" style="cursor: pointer; ${isSel ? 'background: rgba(37,99,235,0.08);' : ''}">
                      <td style="text-align: center;"><input type="checkbox" class="chk-kpi-pdf-emp" data-emp-id="${emp.id}" ${isChecked ? 'checked' : ''}></td>
                      <td style="text-align: center;">${idx + 1}</td>
                      <td><strong>${escapeHtml(emp.name)}</strong></td>
                      <td>${escapeHtml(emp.role || '')}</td>
                      <td style="text-align: center;">
                        <input type="number" step="0.01" min="0" max="100" class="kpi-input-inline kpi-input-num" data-kpi-target-emp="${emp.id}" value="${total.toFixed(2)}" ${isKpiEditable ? '' : 'disabled'} title="${isKpiEditable ? 'Nhập điểm kết tổng để tự chia ngược ra bảng KPI bên dưới' : 'Bấm nút Chỉnh sửa ở trên để sửa điểm'}" style="font-weight: 800; text-align: center; width: 92px; ${isKpiEditable ? '' : 'opacity:0.85; cursor:not-allowed;'}">
                      </td>
                      <td style="text-align: center;">${grade ? `<span class="badge" style="${this.getGradeBadgeStyle(grade)}">${grade}</span>` : '<span style="color:var(--text-muted);">—</span>'}</td>
                    </tr>
                  `;
                }).join('')}
              </tbody>
            </table>
          </div>
        `}
      </div>

      ${monthKpi && activeEmp && activeEval ? this.buildKpiDetailCardHtml({
        mode: 'month',
        title: `BẢNG ĐÁNH GIÁ KPI THÁNG (${monthStr}/${yearStr})`,
        monthYm: ym,
        employees,
        activeEmp,
        ev: activeEval,
      }) : ''}
    `;

    this.bindMonthPickerEvents(container, 'kpi-month-picker', allKpiKeys, (newYm) => {
      this.selectedKpiMonth = newYm;
      this.renderKpiMonthTab(container);
    });

    container.querySelectorAll('[data-kpi-hist-month]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.selectedKpiMonth = btn.getAttribute('data-kpi-hist-month');
        this.renderKpiMonthTab(container);
      });
    });

    container.querySelector('#btn-kpi-open-settings')?.addEventListener('click', () => {
      this.currentTab = 'setup';
      this.render();
      setTimeout(() => {
        document.getElementById('off-kpi-settings-card')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }, 60);
    });

    container.querySelector('#btn-kpi-create-month')?.addEventListener('click', () => {
      const evals = {};
      employees.forEach((emp) => {
        evals[emp.id] = this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
      });
      this.data.monthlyKpis[ym] = {
        month: ym,
        evalDate: `${ym}-${pad2(daysCount)}`,
        status: 'draft',
        evaluations: evals,
        updatedAt: new Date().toISOString(),
      };
      this.editingKpiMonth = ym;
      this.saveLocal();
      this.renderKpiMonthTab(container);
      this.showToast(`Đã tạo bản nháp KPI tháng ${monthStr}/${yearStr}. Hãy chấm điểm rồi bấm "Lưu & Chốt KPI"!`, 'info');
    });

    if (!monthKpi) return;

    container.querySelector('#btn-kpi-edit-mode')?.addEventListener('click', () => {
      this.editingKpiMonth = ym;
      this.renderKpiMonthTab(container);
      this.showToast(`Đã mở khóa chỉnh sửa KPI tháng ${monthStr}/${yearStr}. Bấm "Lưu thay đổi" khi xong!`, 'info');
    });

    container.querySelector('#btn-kpi-save-history')?.addEventListener('click', () => {
      monthKpi.status = 'saved';
      monthKpi.savedAt = new Date().toISOString();
      monthKpi.updatedAt = new Date().toISOString();
      if (this.editingKpiMonth === ym) this.editingKpiMonth = null;
      this.saveLocal(false);
      this.renderKpiMonthTab(container);
      this.showToast(`Đã lưu & chốt KPI tháng ${monthStr}/${yearStr} vào lịch sử!`, 'success');
    });

    container.querySelector('#btn-kpi-delete-month')?.addEventListener('click', () => {
      if (!confirm(`Xóa bảng đánh giá KPI tháng ${monthStr}/${yearStr}?`)) return;
      delete this.data.monthlyKpis[ym];
      if (this.editingKpiMonth === ym) this.editingKpiMonth = null;
      this.saveLocal(false);
      this.renderKpiMonthTab(container);
      this.showToast(`Đã xóa KPI tháng ${monthStr}/${yearStr}.`, 'info');
    });

    container.querySelector('#btn-kpi-random-a')?.addEventListener('click', () => {
      const scale = this.getKpiGradingScale();
      const idxA = scale.findIndex((g) => String(g.label).trim().toUpperCase() === 'A');
      const minA = idxA >= 0 ? Number(scale[idxA].minScore ?? 80) : 80;
      const upperA = idxA > 0 ? Number(scale[idxA - 1].minScore ?? 95) - 0.15 : 94.5;
      const lowBound = Math.min(upperA - 0.5, Math.max(minA + 1, upperA - 3.6));
      const highBound = Math.max(lowBound + 0.5, upperA);

      const checkedIds = Array.from(container.querySelectorAll('.chk-kpi-pdf-emp:checked')).map((c) => c.getAttribute('data-emp-id'));
      const targetEmps = checkedIds.length > 0
        ? employees.filter((e) => checkedIds.includes(e.id))
        : employees;

      targetEmps.forEach((emp) => {
        const ev = monthKpi.evaluations[emp.id];
        if (!ev) return;
        const raw = lowBound + Math.random() * (highBound - lowBound);
        const target = Math.round(raw * 100) / 100;
        this.distributeKpiFromTargetScore(ev, target, daysCount);
      });

      this.saveLocal();
      this.renderKpiMonthTab(container);
      this.showToast(`Đã chấm ngẫu nhiên loại A (${lowBound.toFixed(1)}–${highBound.toFixed(1)} điểm) cho ${targetEmps.length} thành viên!`, 'success');
    });

    container.querySelectorAll('[data-kpi-emp-row]').forEach((tr) => {
      tr.addEventListener('click', (e) => {
        if (e.target && (e.target.closest('[data-kpi-target-emp]') || e.target.closest('.chk-kpi-pdf-emp'))) return;
        this.selectedKpiEmpId = tr.getAttribute('data-kpi-emp-row');
        this.renderKpiMonthTab(container);
      });
    });

    const updatePdfSelectionState = () => {
      const checkedIds = Array.from(container.querySelectorAll('.chk-kpi-pdf-emp:checked')).map((c) => c.getAttribute('data-emp-id'));
      this.selectedKpiPdfEmpIds = new Set(checkedIds);
      const countEl = container.querySelector('#kpi-pdf-count');
      if (countEl) countEl.textContent = String(checkedIds.length);
      const allChk = container.querySelector('#chk-kpi-pdf-all');
      if (allChk) allChk.checked = checkedIds.length === employees.length && employees.length > 0;
    };

    container.querySelector('#chk-kpi-pdf-all')?.addEventListener('change', (e) => {
      const checked = Boolean(e.target.checked);
      container.querySelectorAll('.chk-kpi-pdf-emp').forEach((c) => { c.checked = checked; });
      updatePdfSelectionState();
    });

    container.querySelectorAll('.chk-kpi-pdf-emp').forEach((chk) => {
      chk.addEventListener('click', (e) => e.stopPropagation());
      chk.addEventListener('change', updatePdfSelectionState);
    });

    container.querySelectorAll('[data-kpi-target-emp]').forEach((inp) => {
      inp.addEventListener('click', (e) => e.stopPropagation());
      inp.addEventListener('change', (e) => {
        const empId = inp.getAttribute('data-kpi-target-emp');
        const target = Math.max(0, Math.min(100, Number(e.target.value) || 0));
        const ev = monthKpi.evaluations[empId];
        if (!ev) return;
        this.distributeKpiFromTargetScore(ev, target, daysCount);
        this.selectedKpiEmpId = empId;
        this.saveLocal();
        this.renderKpiMonthTab(container);
        const empName = employees.find((x) => x.id === empId)?.name || '';
        this.showToast(`Đã chia ngược điểm ${target.toFixed(2)} vào bảng KPI của ${empName}!`, 'success');
      });
    });

    container.querySelector('#btn-kpi-export-month')?.addEventListener('click', () => {
      this.exportKpiMonthExcel(ym);
    });

    container.querySelector('#btn-kpi-export-pdf')?.addEventListener('click', () => {
      const selectedIds = Array.from(container.querySelectorAll('.chk-kpi-pdf-emp:checked')).map((c) => c.getAttribute('data-emp-id'));
      if (selectedIds.length === 0) {
        this.showToast('Vui lòng chọn ít nhất 1 thành viên để xuất PDF!', 'warning');
        return;
      }
      this.openKpiPdfExportModal(ym, selectedIds);
    });

    if (activeEmp && activeEval) {
      this.bindKpiDetailEvents(container, {
        mode: 'month',
        activeEmp,
        ev: activeEval,
        rerender: () => this.renderKpiMonthTab(container),
      });
      if (!isKpiEditable) {
        container.querySelectorAll('[data-kpi-sec], [data-kpi-coop], [data-kpi-sec-max], [data-kpi-task-idx], #btn-kpi-add-task, .btn-kpi-del-task').forEach((inp) => {
          inp.disabled = true;
          inp.style.opacity = '0.85';
          inp.style.cursor = 'not-allowed';
        });
      }
    }
  }

  distributeKpiFromTargetScore(ev, targetScore, daysCount = 30) {
    if (!ev) return;
    const clamp = (v, min, max) => Math.max(min, Math.min(max, v));
    const t = clamp(Number(targetScore) || 0, 0, 100);
    const dCount = Math.max(1, Number(daysCount) || 30);

    // 1. Tính mục 6 (Tính hợp tác - 10đ) & mục 5 (Nội quy - 10đ)
    if (t >= 85) {
      ev.coopRow = { weight: 1, unit: 'Tháng', plan: 'Tốt', actual: 'Tốt' };
      (ev.ruleRows || []).forEach((r, idx) => {
        if (idx < 3) { r.plan = dCount; r.actual = dCount; }
        else { r.plan = 'Tốt'; r.actual = 'Tốt'; }
      });
    } else if (t >= 70) {
      ev.coopRow = { weight: 1, unit: 'Tháng', plan: 'Tốt', actual: 'Tốt' };
      const ruleDays = Math.max(1, dCount - 2);
      (ev.ruleRows || []).forEach((r, idx) => {
        if (idx < 3) { r.plan = dCount; r.actual = ruleDays; }
        else { r.plan = 'Tốt'; r.actual = 'Tốt'; }
      });
    } else {
      const coopR = clamp(t / 100, 0.4, 1);
      ev.coopRow = { weight: 1, unit: 'Tháng', plan: 1, actual: Number(coopR.toFixed(2)) };
      const ruleDays = Math.max(1, Math.round(dCount * clamp(t / 100, 0.5, 1)));
      (ev.ruleRows || []).forEach((r, idx) => {
        if (idx < 3) { r.plan = dCount; r.actual = ruleDays; }
        else { r.plan = 'Tốt'; r.actual = 'Tốt'; }
      });
    }

    // 2. Tính mục 4 (Thời gian - 10đ)
    const timeRatioTarget = t >= 90 ? 0.96 : (t >= 75 ? 0.93 : clamp(t / 100, 0.5, 0.95));
    (ev.timeRows || []).forEach((r, idx) => {
      r.plan = dCount;
      const offset = (idx % 2 === 0 ? 0 : -1);
      r.actual = clamp(Math.round(dCount * timeRatioTarget) + offset, 0, dCount);
    });

    // 3. Tính phần điểm còn lại cần phân bổ cho Mục 2 (35đ) & Mục 3 (35đ)
    const preScores = this.computeKpiScores(ev);
    const fixedPts = preScores.timeScore + preScores.ruleScore + preScores.coopScore;
    let rem70 = clamp(t - fixedPts, 0, 70);

    // Nếu t > 70 + fixedPts (vượt 100% ở mục 2 & 3), tăng thêm mục 4 lên tối đa dCount
    if (t - fixedPts > 70) {
      (ev.timeRows || []).forEach((r) => { r.actual = dCount; });
      const s2 = this.computeKpiScores(ev);
      rem70 = clamp(t - (s2.timeScore + s2.ruleScore + s2.coopScore), 0, 70);
    }

    const baseR = rem70 / 70;
    const offsets = [0.01, -0.01, 0, -0.01, -0.01, 0.01, 0, 0.01];
    const applySection = (rows, offsetStart) => {
      (rows || []).forEach((r, i) => {
        r.plan = 1;
        const w = Number(r.weight) || 0;
        if (w <= 0) { r.actual = 0; return; }
        const val = clamp(baseR + offsets[(offsetStart + i) % offsets.length], 0, 1);
        r.actual = Number(val.toFixed(2));
      });
    };
    applySection(ev.qtyRows, 0);
    applySection(ev.qualRows, 4);

    // 4. Hiệu chỉnh sai số vào dòng có trọng số lớn nhất để tổng điểm khớp chính xác targetScore
    const nowScores = this.computeKpiScores(ev);
    const diff = t - nowScores.totalScore;
    const qtyWeightSum = (ev.qtyRows || []).reduce((a, r) => a + (Number(r.weight) || 0), 0);
    if (Math.abs(diff) > 0.0001 && qtyWeightSum > 0) {
      let bestRow = null;
      let bestMaxPts = 0;
      (ev.qtyRows || []).forEach((r) => {
        if ((Number(r.weight) || 0) > bestMaxPts) { bestMaxPts = Number(r.weight) || 0; bestRow = r; }
      });
      if (bestRow && bestMaxPts > 0) {
        const deltaRatio = diff / (35 * bestMaxPts);
        bestRow.actual = Number(clamp((Number(bestRow.actual) || 0) + deltaRatio, 0, 1).toFixed(4));
      }
    }
  }

  buildKpiDetailCardHtml({ mode, title, week, employees, activeEmp, ev }) {
    const scores = this.computeKpiScores(ev);
    const secMax = this.getEvalSectionMaxScores(ev);
    const totalMaxScore = Math.round((secMax.qtyMax + secMax.qualMax + secMax.timeMax + secMax.ruleMax + secMax.coopMax) * 10) / 10;
    const isMaxScoreMismatch = Math.abs(totalMaxScore - 100) > 0.05;
    const fmtPctInput = (v) => {
      const n = Number(v);
      if (!Number.isFinite(n)) return 0;
      return Math.round(n * 1000) / 10;
    };
    const sumWeightPct = (rows) =>
      Math.round((rows || []).reduce((acc, r) => acc + (Number(r.weight) || 0) * 100, 0) * 10) / 10;
    const weightWarningHtml = (pct) => {
      if (Math.abs(pct - 100) <= 0.05) return '';
      return `<span style="margin-left:8px;padding:1px 7px;border-radius:999px;background:#fef2f2;border:1px solid #fecaca;color:#dc2626;font-size:0.72rem;font-weight:700;"><i class="fa-solid fa-triangle-exclamation"></i> Tổng trọng số: ${pct}% (cần 100%)</span>`;
    };
    const secMaxBorderStyle = isMaxScoreMismatch ? 'border-color:#dc2626;background:#fef2f2;color:#b91c1c;' : '';
    const taskList = (ev.qtyRows && ev.qtyRows.length > 0)
      ? ev.qtyRows.map((r, i) => ({
          title: (Array.isArray(activeEmp?.kpiTasks) && activeEmp.kpiTasks[i]?.title) ? activeEmp.kpiTasks[i].title : r.title,
          weight: Number(r.weight ?? 0),
        }))
      : (Array.isArray(activeEmp?.kpiTasks) && activeEmp.kpiTasks.length > 0 ? activeEmp.kpiTasks : DEFAULT_KPI_TASKS);

    const renderSectionRows = (secKey, rows, maxPts, unitLabel) =>
      (rows || []).map((r, i) => {
        const ratio = this.calcKpiRowRatio(r.plan, r.actual);
        const pts = maxPts * (Number(r.weight) || 0) * ratio;
        const isPctSection = secKey === 'qtyRows' || secKey === 'qualRows';
        return `
          <tr>
            <td style="text-align: center;">${secKey === 'qtyRows' ? `2.${i + 1}` : secKey === 'qualRows' ? `3.${i + 1}` : secKey === 'timeRows' ? `4.${i + 1}` : `5.${i + 1}`}</td>
            <td><input type="text" class="kpi-input-inline" data-kpi-sec="${secKey}" data-idx="${i}" data-field="title" value="${escapeHtml(r.title)}"></td>
            <td>
              <div style="display:inline-flex;align-items:center;gap:2px;">
                <input type="text" inputmode="decimal" class="kpi-input-inline kpi-input-num" data-kpi-sec="${secKey}" data-idx="${i}" data-field="weight" data-is-pct="1" value="${fmtPctInput(r.weight)}" style="width:56px;padding:3px 4px;text-align:center;">
                <span style="font-size:0.74rem;color:var(--text-muted);">%</span>
              </div>
            </td>
            <td style="text-align: center;">${escapeHtml(r.unit || unitLabel)}</td>
            <td style="text-align: center;">
              ${isPctSection
                ? `<div style="display:inline-flex;align-items:center;gap:2px;"><input type="number" step="0.1" min="0" max="200" class="kpi-input-inline kpi-input-num" data-kpi-sec="${secKey}" data-idx="${i}" data-field="plan" data-is-pct="1" value="${fmtPctInput(r.plan)}" style="width:52px;text-align:center;"><span style="font-size:0.74rem;color:var(--text-muted);">%</span></div>`
                : `<input type="text" class="kpi-input-inline kpi-input-num" data-kpi-sec="${secKey}" data-idx="${i}" data-field="plan" value="${escapeHtml(r.plan)}" style="text-align:center;">`
              }
            </td>
            <td style="text-align: center;">
              ${isPctSection
                ? `<div style="display:inline-flex;align-items:center;gap:2px;"><input type="number" step="0.1" min="0" max="200" class="kpi-input-inline kpi-input-num" data-kpi-sec="${secKey}" data-idx="${i}" data-field="actual" data-is-pct="1" value="${fmtPctInput(r.actual)}" style="width:52px;text-align:center;"><span style="font-size:0.74rem;color:var(--text-muted);">%</span></div>`
                : `<input type="text" class="kpi-input-inline kpi-input-num" data-kpi-sec="${secKey}" data-idx="${i}" data-field="actual" value="${escapeHtml(r.actual)}" style="text-align:center;">`
              }
            </td>
            <td style="text-align: center;">${(ratio * 100).toFixed(1)}%</td>
            <td style="text-align: right;"><strong>${pts.toFixed(2)}</strong></td>
          </tr>
        `;
      }).join('');

    return `
      <div class="office-card">
        <div class="office-toolbar">
          <div>
            <h3 style="margin: 0; font-size: 0.96rem;">${escapeHtml(title)}</h3>
            <div style="font-size: 0.78rem; color: var(--text-muted);">Nhân sự: <strong>${escapeHtml(activeEmp.name)}</strong> — ${escapeHtml(activeEmp.role || '')}</div>
          </div>
          <div class="office-toolbar-group">
            <label style="font-size: 0.78rem; font-weight: 600;">Chọn nhân sự:</label>
            <select id="sel-kpi-employee" style="padding: 5px 10px; border: 1px solid var(--border-color); border-radius: 7px; background: var(--bg-card); color: var(--text-main);">
              ${employees.map((e) => `<option value="${e.id}" ${e.id === activeEmp.id ? 'selected' : ''}>${escapeHtml(e.name)} (${escapeHtml(e.role || '')})</option>`).join('')}
            </select>
          </div>
        </div>

        ${mode === 'week' && week ? `
          <div class="office-grid-2" style="margin-bottom: 12px; padding: 10px; background: var(--bg-card-subtle); border-radius: 8px;">
            <div class="office-field-group">
              <label>Sản lượng tuần (Triệu đồng) — Kế hoạch / Kết quả</label>
              <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 6px;">
                <input type="number" step="0.01" id="inp-week-out-plan" value="${Number(week.outputPlan || 0)}" placeholder="Kế hoạch">
                <input type="number" step="0.01" id="inp-week-out-actual" value="${Number(week.outputActual || 0)}" placeholder="Kết quả">
              </div>
            </div>
            <div class="office-field-group">
              <label>IPC tuần (Triệu đồng) — Kế hoạch / Kết quả</label>
              <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 6px;">
                <input type="number" step="0.01" id="inp-week-ipc-plan" value="${Number(week.ipcPlan || 0)}" placeholder="Kế hoạch">
                <input type="number" step="0.01" id="inp-week-ipc-actual" value="${Number(week.ipcActual || 0)}" placeholder="Kết quả">
              </div>
            </div>
          </div>
        ` : ''}

        <div class="att-table-wrap">
          <table class="kpi-table">
            <thead>
              <tr>
                <th style="width: 52px;">STT</th>
                <th>Nội dung</th>
                <th style="width: 96px;">Trọng số</th>
                <th style="width: 105px;">Đơn vị tính</th>
                <th style="width: 90px;">Đầu kỳ</th>
                <th style="width: 90px;">Cuối kỳ</th>
                <th style="width: 82px;">% TH</th>
                <th style="width: 86px;">Điểm KPI</th>
              </tr>
            </thead>
            <tbody>
              <tr class="kpi-group-row">
                <td style="text-align: center;">1</td>
                <td colspan="7">
                  <div style="display: flex; align-items: center; justify-content: space-between; gap: 8px;">
                    <span>Công việc chuyên môn đảm nhiệm</span>
                    <button type="button" id="btn-kpi-add-task" class="button button-outline button-sm" style="padding: 2px 9px; font-size: 0.74rem; background: #fff; color: #0f172a; border-color: #cbd5e1;" title="Thêm công việc chuyên môn mới (tự động thêm vào mục 2, 3, 4)">
                      <i class="fa-solid fa-plus"></i> Thêm công việc
                    </button>
                  </div>
                </td>
              </tr>
              ${taskList.map((t, i) => `
                <tr>
                  <td style="text-align: center;">1.${i + 1}</td>
                  <td colspan="6"><input type="text" class="kpi-input-inline" data-kpi-task-idx="${i}" value="${escapeHtml(t.title || '')}" placeholder="Nhập công việc chuyên môn..."></td>
                  <td style="text-align: center;">
                    <button type="button" class="button button-outline button-sm btn-kpi-del-task" data-kpi-del-idx="${i}" style="padding: 2px 7px; font-size: 0.72rem; color: #dc2626; border-color: #fecaca;" title="Xóa công việc này (đồng bộ xóa ở mục 2, 3, 4)">
                      <i class="fa-solid fa-trash-can"></i>
                    </button>
                  </td>
                </tr>
              `).join('')}

              <tr class="kpi-group-row">
                <td style="text-align: center;">2</td>
                <td colspan="6">Khối lượng công việc hoàn thành (<input type="text" inputmode="decimal" class="kpi-input-inline kpi-input-num" data-kpi-sec-max="qtyMax" value="${secMax.qtyMax}" style="width:44px;font-weight:700;text-align:center;${secMaxBorderStyle}"> điểm)${weightWarningHtml(sumWeightPct(ev.qtyRows))}</td>
                <td style="text-align: right;">${scores.qtyScore.toFixed(2)}</td>
              </tr>
              ${renderSectionRows('qtyRows', ev.qtyRows, secMax.qtyMax, '% (Hoàn thành)')}

              <tr class="kpi-group-row">
                <td style="text-align: center;">3</td>
                <td colspan="6">Chất lượng công việc hoàn thành (<input type="text" inputmode="decimal" class="kpi-input-inline kpi-input-num" data-kpi-sec-max="qualMax" value="${secMax.qualMax}" style="width:44px;font-weight:700;text-align:center;${secMaxBorderStyle}"> điểm)${weightWarningHtml(sumWeightPct(ev.qualRows))}</td>
                <td style="text-align: right;">${scores.qualScore.toFixed(2)}</td>
              </tr>
              ${renderSectionRows('qualRows', ev.qualRows, secMax.qualMax, '% (Đạt yêu cầu)')}

              <tr class="kpi-group-row">
                <td style="text-align: center;">4</td>
                <td colspan="6">Thời gian hoàn thành công việc (<input type="text" inputmode="decimal" class="kpi-input-inline kpi-input-num" data-kpi-sec-max="timeMax" value="${secMax.timeMax}" style="width:44px;font-weight:700;text-align:center;${secMaxBorderStyle}"> điểm)${weightWarningHtml(sumWeightPct(ev.timeRows))}</td>
                <td style="text-align: right;">${scores.timeScore.toFixed(2)}</td>
              </tr>
              ${renderSectionRows('timeRows', ev.timeRows, secMax.timeMax, 'Ngày')}

              <tr class="kpi-group-row">
                <td style="text-align: center;">5</td>
                <td colspan="6">Tuân thủ nội quy lao động và thời gian làm việc (<input type="text" inputmode="decimal" class="kpi-input-inline kpi-input-num" data-kpi-sec-max="ruleMax" value="${secMax.ruleMax}" style="width:44px;font-weight:700;text-align:center;${secMaxBorderStyle}"> điểm)${weightWarningHtml(sumWeightPct(ev.ruleRows))}</td>
                <td style="text-align: right;">${scores.ruleScore.toFixed(2)}</td>
              </tr>
              ${renderSectionRows('ruleRows', ev.ruleRows, secMax.ruleMax, 'Ngày')}

              <tr class="kpi-group-row">
                <td style="text-align: center;">6</td>
                <td colspan="6">Tính hợp tác trong công việc (<input type="text" inputmode="decimal" class="kpi-input-inline kpi-input-num" data-kpi-sec-max="coopMax" value="${secMax.coopMax}" style="width:44px;font-weight:700;text-align:center;${secMaxBorderStyle}"> điểm)${weightWarningHtml(fmtPctInput(ev.coopRow?.weight ?? 1))}</td>
                <td style="text-align: right;">${scores.coopScore.toFixed(2)}</td>
              </tr>
              <tr>
                <td style="text-align: center;">6.1</td>
                <td>Đánh giá mức độ hợp tác phối hợp công việc</td>
                <td>
                  <div style="display:inline-flex;align-items:center;gap:2px;">
                    <input type="text" inputmode="decimal" class="kpi-input-inline kpi-input-num" data-kpi-coop="weight" data-is-pct="1" value="${fmtPctInput(ev.coopRow?.weight ?? 1)}" style="width:56px;padding:3px 4px;text-align:center;">
                    <span style="font-size:0.74rem;color:var(--text-muted);">%</span>
                  </div>
                </td>
                <td style="text-align: center;">${escapeHtml(ev.coopRow?.unit || 'Tháng')}</td>
                <td style="text-align: center;"><input type="text" class="kpi-input-inline kpi-input-num" data-kpi-coop="plan" value="${escapeHtml(ev.coopRow?.plan || 'Tốt')}" style="text-align:center;"></td>
                <td style="text-align: center;"><input type="text" class="kpi-input-inline kpi-input-num" data-kpi-coop="actual" value="${escapeHtml(ev.coopRow?.actual || 'Tốt')}" style="text-align:center;"></td>
                <td style="text-align: center;">${(this.calcKpiRowRatio(ev.coopRow?.plan, ev.coopRow?.actual) * 100).toFixed(0)}%</td>
                <td style="text-align: right;"><strong>${scores.coopScore.toFixed(2)}</strong></td>
              </tr>

              <tr class="kpi-total-row">
                <td colspan="7" style="text-align: right;">
                  ${isMaxScoreMismatch ? `<span style="margin-right:10px;padding:2px 8px;border-radius:999px;background:#fef2f2;border:1px solid #fecaca;color:#dc2626;font-size:0.76rem;font-weight:700;"><i class="fa-solid fa-triangle-exclamation"></i> Tổng điểm tối đa đang là ${totalMaxScore}/100 điểm</span>` : ''}
                  TỔNG CỘNG ĐIỂM KPI (Tối đa ${totalMaxScore} điểm) — Xếp loại ${this.getGradeFromScore(scores.totalScore)}:
                </td>
                <td style="text-align: right;">${scores.totalScore.toFixed(2)}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>
    `;
  }

  bindKpiDetailEvents(container, { mode, week, activeEmp, ev, rerender }) {
    container.querySelector('#sel-kpi-employee')?.addEventListener('change', (e) => {
      this.selectedKpiEmpId = e.target.value;
      rerender();
    });

    const syncEmpKpiTasksFromEv = () => {
      if (!activeEmp) return;
      activeEmp.kpiTasks = (ev.qtyRows || []).map((r) => ({
        title: r.title || '',
        weight: Number(r.weight ?? 0),
      }));
      const empInMaster = (this.data.employees || []).find((x) => x.id === activeEmp.id);
      if (empInMaster && empInMaster !== activeEmp) {
        empInMaster.kpiTasks = activeEmp.kpiTasks.map((t) => ({ ...t }));
      }
    };

    container.querySelectorAll('[data-kpi-task-idx]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const idx = Number(inp.getAttribute('data-kpi-task-idx'));
        const nextTitle = e.target.value;
        ['qtyRows', 'qualRows', 'timeRows'].forEach((sec) => {
          if (ev[sec]?.[idx]) ev[sec][idx].title = nextTitle;
        });
        syncEmpKpiTasksFromEv();
        this.saveLocal();
        rerender();
      });
    });

    container.querySelector('#btn-kpi-add-task')?.addEventListener('click', () => {
      const targetDays = ev.timeRows?.[0]?.plan ?? (mode === 'week' ? 7 : 30);
      const newTitle = `Công việc chuyên môn ${(ev.qtyRows?.length || 0) + 1}`;
      if (!Array.isArray(ev.qtyRows)) ev.qtyRows = [];
      if (!Array.isArray(ev.qualRows)) ev.qualRows = [];
      if (!Array.isArray(ev.timeRows)) ev.timeRows = [];
      ev.qtyRows.push({ title: newTitle, weight: 0, plan: 1, actual: 1 });
      ev.qualRows.push({ title: newTitle, weight: 0, plan: 1, actual: 1 });
      ev.timeRows.push({ title: newTitle, weight: 0, plan: targetDays, actual: targetDays });
      syncEmpKpiTasksFromEv();
      this.saveLocal();
      rerender();
    });

    container.querySelectorAll('.btn-kpi-del-task').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-kpi-del-idx'));
        if ((ev.qtyRows?.length || 0) <= 1) {
          this.showToast('Phải giữ lại ít nhất 1 công việc chuyên môn!', 'warning');
          return;
        }
        ['qtyRows', 'qualRows', 'timeRows'].forEach((sec) => {
          if (Array.isArray(ev[sec]) && idx >= 0 && idx < ev[sec].length) {
            ev[sec].splice(idx, 1);
          }
        });
        syncEmpKpiTasksFromEv();
        this.saveLocal();
        rerender();
      });
    });

    if (mode === 'week' && week) {
      const bindW = (sel, field) => {
        container.querySelector(sel)?.addEventListener('change', (e) => {
          week[field] = Number(e.target.value) || 0;
          this.saveLocal();
          rerender();
        });
      };
      bindW('#inp-week-out-plan', 'outputPlan');
      bindW('#inp-week-out-actual', 'outputActual');
      bindW('#inp-week-ipc-plan', 'ipcPlan');
      bindW('#inp-week-ipc-actual', 'ipcActual');
    }

    const parseDec = (val) => {
      const n = Number(String(val ?? '').replace(',', '.').trim());
      return Number.isFinite(n) ? Math.max(0, n) : 0;
    };

    container.querySelectorAll('[data-kpi-sec-max]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const key = inp.getAttribute('data-kpi-sec-max');
        const cur = this.getEvalSectionMaxScores(ev);
        cur[key] = parseDec(e.target.value);
        ev.sectionMaxScores = cur;
        const sumMax = Math.round((cur.qtyMax + cur.qualMax + cur.timeMax + cur.ruleMax + cur.coopMax) * 10) / 10;
        if (Math.abs(sumMax - 100) > 0.05) {
          this.showToast(`Cảnh báo: Tổng điểm tối đa các mục đang là ${sumMax} điểm (cần bằng 100 điểm)!`, 'warning');
        }
        this.saveLocal();
        rerender();
      });
    });

    container.querySelectorAll('[data-kpi-sec]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const sec = inp.getAttribute('data-kpi-sec');
        const idx = Number(inp.getAttribute('data-idx'));
        const field = inp.getAttribute('data-field');
        const isPct = inp.getAttribute('data-is-pct') === '1';
        const row = ev[sec]?.[idx];
        if (!row) return;
        if (field === 'weight') {
          const pctVal = isPct ? parseDec(e.target.value) : (parseDec(e.target.value) * 100);
          row.weight = Number((pctVal / 100).toFixed(4));
          if (sec === 'qtyRows') syncEmpKpiTasksFromEv();
          const sumPct = Math.round((ev[sec] || []).reduce((acc, r) => acc + (Number(r.weight) || 0) * 100, 0) * 10) / 10;
          if (Math.abs(sumPct - 100) > 0.05) {
            this.showToast(`Cảnh báo: Tổng trọng số của mục này đang là ${sumPct}% (cần bằng 100%)!`, 'warning');
          }
        } else if (isPct) {
          row[field] = (Number(e.target.value) || 0) / 100;
        } else {
          row[field] = e.target.value;
          if (field === 'title' && (sec === 'qtyRows' || sec === 'qualRows' || sec === 'timeRows')) {
            ['qtyRows', 'qualRows', 'timeRows'].forEach((sKey) => {
              if (ev[sKey]?.[idx]) ev[sKey][idx].title = e.target.value;
            });
            syncEmpKpiTasksFromEv();
          }
        }
        this.saveLocal();
        rerender();
      });
    });

    container.querySelectorAll('[data-kpi-coop]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const field = inp.getAttribute('data-kpi-coop');
        if (!ev.coopRow) ev.coopRow = { weight: 1, unit: 'Tháng', plan: 'Tốt', actual: 'Tốt' };
        if (field === 'weight') {
          const pctVal = parseDec(e.target.value);
          ev.coopRow.weight = Number((pctVal / 100).toFixed(4));
          if (Math.abs(pctVal - 100) > 0.05) {
            this.showToast(`Cảnh báo: Tổng trọng số mục 6 đang là ${pctVal}% (cần bằng 100%)!`, 'warning');
          }
        } else {
          ev.coopRow[field] = e.target.value;
        }
        this.saveLocal();
        rerender();
      });
    });
  }

  async exportKpiWeekExcel() {
    if (!window.ExcelJS) { alert('Chưa có ExcelJS'); return; }
    const wb = new window.ExcelJS.Workbook();
    const borderThin = {
      top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' },
    };

    const wsSum = wb.addWorksheet('TONG HOP');
    wsSum.getCell('A1').value = this.data.settings.projectName;
    wsSum.getCell('A1').font = { name: 'Times New Roman', size: 11, bold: true };
    wsSum.getCell('A2').value = this.data.settings.location;
    wsSum.mergeCells('A3:L3');
    wsSum.getCell('A3').value = 'BẢNG TỔNG HỢP KPI TUẦN';
    wsSum.getCell('A3').font = { name: 'Times New Roman', size: 13, bold: true };
    wsSum.getCell('A3').alignment = { horizontal: 'center' };

    const headers = ['TT', 'Tháng', 'Tuần', 'Từ ngày', 'Đến ngày', 'SL Kế hoạch', 'SL Kết quả', 'Tỷ lệ SL', 'IPC Kế hoạch', 'IPC Kết quả', 'Tỷ lệ IPC', 'Điểm KPI TB'];
    headers.forEach((h, i) => {
      const c = wsSum.getCell(5, i + 1);
      c.value = h;
      c.font = { name: 'Times New Roman', size: 10, bold: true };
      c.alignment = { horizontal: 'center', vertical: 'middle' };
      c.border = borderThin;
    });

    (this.data.weeklyKpis || []).forEach((w, idx) => {
      const r = 6 + idx;
      const evs = Object.values(w.evaluations || {});
      const avg = evs.length ? evs.reduce((a, e) => a + this.computeKpiScores(e).totalScore, 0) / evs.length : 0;
      const outPlan = Number(w.outputPlan || 0);
      const outAct = Number(w.outputActual || 0);
      const ipcPlan = Number(w.ipcPlan || 0);
      const ipcAct = Number(w.ipcActual || 0);

      wsSum.getCell(r, 1).value = idx === 0 ? 1 : { formula: `A${r - 1}+1`, result: idx + 1 };
      wsSum.getCell(r, 2).value = w.month;
      wsSum.getCell(r, 3).value = w.weekCode;
      wsSum.getCell(r, 4).value = formatDateVN(w.startDate);
      wsSum.getCell(r, 5).value = formatDateVN(w.endDate);
      wsSum.getCell(r, 6).value = outPlan;
      wsSum.getCell(r, 7).value = outAct;
      wsSum.getCell(r, 8).value = {
        formula: `IF(F${r}<>0,G${r}/F${r},0)`,
        result: outPlan > 0 ? outAct / outPlan : 0,
      };
      wsSum.getCell(r, 9).value = ipcPlan;
      wsSum.getCell(r, 10).value = ipcAct;
      wsSum.getCell(r, 11).value = {
        formula: `IF(I${r}<>0,J${r}/I${r},0)`,
        result: ipcPlan > 0 ? ipcAct / ipcPlan : 0,
      };
      wsSum.getCell(r, 12).value = Number(avg.toFixed(2));

      for (let i = 1; i <= 12; i++) {
        const c = wsSum.getCell(r, i);
        c.border = borderThin;
        c.font = { name: 'Times New Roman', size: 10 };
        if (i === 8 || i === 11) c.numFmt = '0.0%';
        if (i === 12) c.numFmt = '0.00';
      }
    });

    const activeWeek = (this.data.weeklyKpis || []).find((w) => w.id === this.selectedWeekId);
    if (activeWeek) {
      const weekYm = activeWeek.month || activeWeek.startDate?.slice(0, 7) || currentMonthIso();
      const emp = this.getEmployeesForMonth(weekYm, { activeOnly: true }).find((e) => e.id === this.selectedKpiEmpId);
      const ev = activeWeek.evaluations?.[emp?.id];
      if (emp && ev) {
        const dgSheetName = `DG ${activeWeek.weekCode}`;
        const totalRow = this.writeKpiEvalSheet(wb, dgSheetName, `Tuần: ${formatDateVN(activeWeek.startDate)} - ${formatDateVN(activeWeek.endDate)}`, emp, ev, borderThin);
        const activeIdx = (this.data.weeklyKpis || []).findIndex((w) => w.id === activeWeek.id);
        if (activeIdx >= 0) {
          const rSum = 6 + activeIdx;
          const avgRes = Number(wsSum.getCell(rSum, 12).value || 0);
          wsSum.getCell(rSum, 12).value = { formula: `'${dgSheetName}'!H${totalRow}`, result: avgRes };
        }
      }
    }

    const buf = await wb.xlsx.writeBuffer();
    this.downloadBlob(buf, `KPI_Tuan_${todayIso()}.xlsx`);
  }

  async exportKpiMonthExcel(ym) {
    if (!window.ExcelJS) { alert('Chưa có ExcelJS'); return; }
    const wb = new window.ExcelJS.Workbook();
    const borderThin = {
      top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' },
    };
    const [y, m] = ym.split('-');
    const daysCount = getDaysInMonth(ym);
    const monthKpi = this.data.monthlyKpis[ym] || { evaluations: {} };
    const employees = this.getEmployeesForMonth(ym, { activeOnly: true });

    const ws = wb.addWorksheet('Tong hop danh gia');
    ws.getCell('A1').value = this.data.settings.companyName;
    ws.getCell('A1').font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell('A2').value = `Đơn vị: ${this.data.settings.projectName} - ${this.data.settings.location}`;
    ws.getCell('A2').font = { name: 'Times New Roman', size: 10 };
    ws.mergeCells('A3:E3');
    ws.getCell('A3').value = 'BẢNG TỔNG HỢP ĐÁNH GIÁ KẾT QUẢ HOÀN THÀNH CÔNG VIỆC TRONG THÁNG CỦA ĐƠN VỊ';
    ws.getCell('A3').font = { name: 'Times New Roman', size: 12, bold: true };
    ws.getCell('A3').alignment = { horizontal: 'center', wrapText: true };
    ws.getRow(3).height = 28;
    ws.mergeCells('A4:E4');
    ws.getCell('A4').value = `Từ ngày 01 tháng ${m} năm ${y} đến ngày ${pad2(daysCount)} tháng ${m} năm ${y}`;
    ws.getCell('A4').font = { name: 'Times New Roman', size: 10, italic: true };
    ws.getCell('A4').alignment = { horizontal: 'center' };

    ['STT', 'Họ và tên', 'Chức danh', 'Tổng điểm hoàn thành CV', 'Xếp loại'].forEach((h, i) => {
      const c = ws.getCell(6, i + 1);
      c.value = h;
      c.font = { name: 'Times New Roman', size: 10, bold: true };
      c.border = borderThin;
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });

    const [yyNum, mmNum] = ym.split('-').map(Number);
    const nextDate = new Date(yyNum, mmNum, 1);
    const nextY = String(nextDate.getFullYear());
    const nextM = String(nextDate.getMonth() + 1).padStart(2, '0');
    const nextDays = getDaysInMonth(`${nextY}-${nextM}`);

    const empSheets = [];
    employees.forEach((emp, idx) => {
      const ev = monthKpi.evaluations?.[emp.id] || this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
      const safeName = `${idx + 1}_${emp.name.split(' ').slice(-2).join(' ')}`.slice(0, 28);
      const totalRow = this.writeKpiEvalSheet(wb, safeName, `Từ ngày 01/${m}/${y} đến ngày ${pad2(daysCount)}/${m}/${y}`, emp, ev, borderThin);
      empSheets.push({ emp, ev, safeName, totalRow });
    });

    // Thêm các sheet Kế hoạch KPI tháng tiếp theo
    employees.forEach((emp, idx) => {
      const ev = monthKpi.evaluations?.[emp.id] || this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
      const planSheetName = `KH_${idx + 1}_${emp.name.split(' ').slice(-2).join(' ')}`.slice(0, 28);
      this.writeKpiEvalSheet(wb, planSheetName, `(Tháng ${nextM}/${nextY})`, emp, ev, borderThin, { isPlan: true, planDays: nextDays });
    });

    empSheets.forEach(({ emp, ev, safeName, totalRow }, idx) => {
      const total = this.computeKpiScores(ev).totalScore;
      const r = 7 + idx;
      ws.getCell(r, 1).value = idx + 1;
      ws.getCell(r, 2).value = emp.name;
      ws.getCell(r, 3).value = emp.role || '';
      ws.getCell(r, 4).value = {
        formula: `'${safeName}'!H${totalRow}`,
        result: Number(total.toFixed(2)),
      };
      ws.getCell(r, 4).numFmt = '0.00';
      const gradeRes = this.getGradeFromScore(total, emp);
      ws.getCell(r, 5).value = gradeRes
        ? { formula: this.buildExcelGradeFormula('D', r), result: gradeRes }
        : '';
      for (let i = 1; i <= 5; i++) {
        const c = ws.getCell(r, i);
        c.border = borderThin;
        c.font = { name: 'Times New Roman', size: 10 };
        c.alignment = { horizontal: i === 2 || i === 3 ? 'left' : 'center', vertical: 'middle' };
      }
    });

    const sigRowSum = 9 + empSheets.length;
    ws.getCell(sigRowSum, 2).value = 'Trưởng Ban ĐHDA';
    ws.getCell(sigRowSum, 2).font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell(sigRowSum, 2).alignment = { horizontal: 'center' };
    ws.getCell(sigRowSum, 4).value = 'Ban Đầu Tư & Quản Lý Dự Án';
    ws.getCell(sigRowSum, 4).font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell(sigRowSum, 4).alignment = { horizontal: 'center' };
    ws.getCell(sigRowSum + 4, 2).value = this.data.settings.signers?.directorName || 'Nguyễn Hiếu Thảo';
    ws.getCell(sigRowSum + 4, 2).font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell(sigRowSum + 4, 2).alignment = { horizontal: 'center' };

    ws.getColumn(1).width = 6;
    ws.getColumn(2).width = 24;
    ws.getColumn(3).width = 22;
    ws.getColumn(4).width = 24;
    ws.getColumn(5).width = 14;
    ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1 };

    const buf = await wb.xlsx.writeBuffer();
    this.downloadBlob(buf, `KPI_Thang_${m}_${y}.xlsx`);
  }

  writeKpiEvalSheet(wb, sheetName, periodText, emp, ev, borderThin, opts = {}) {
    const isPlan = Boolean(opts.isPlan);
    const planDays = Number(opts.planDays || 30);
    const ws = wb.addWorksheet(sheetName);
    const scores = this.computeKpiScores(ev);
    ws.getCell('A1').value = this.data.settings.companyName;
    ws.getCell('A1').font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell('A2').value = this.data.settings.projectName;
    ws.mergeCells('A4:H4');
    ws.getCell('A4').value = isPlan ? 'BẢNG KẾ HOẠCH KPI' : 'BẢNG ĐÁNH GIÁ KPI';
    ws.getCell('A4').font = { name: 'Times New Roman', size: 13, bold: true };
    ws.getCell('A4').alignment = { horizontal: 'center' };
    ws.mergeCells('A5:H5');
    ws.getCell('A5').value = periodText;
    ws.getCell('A5').alignment = { horizontal: 'center' };
    ws.getCell('B6').value = `Họ và tên: ${emp.name}`;
    ws.getCell('F6').value = `Chức danh: ${emp.role || ''}`;

    ['STT', 'Nội dung', 'Trọng số', 'Đơn vị tính', 'Đầu kỳ', 'Cuối kỳ', '% thực hiện', 'Điểm KPI'].forEach((h, i) => {
      const c = ws.getCell(8, i + 1);
      c.value = h;
      c.font = { name: 'Times New Roman', size: 10, bold: true };
      c.border = borderThin;
      c.alignment = { horizontal: 'center' };
    });

    let r = 9;
    // Mục 1: Công việc chuyên môn đảm nhiệm (theo mẫu PDF/XLSM)
    ws.getCell(r, 1).value = 1;
    ws.getCell(r, 2).value = 'Công việc chuyên môn đảm nhiệm';
    for (let c = 1; c <= 8; c++) {
      ws.getCell(r, c).font = { name: 'Times New Roman', size: 10, bold: true };
      ws.getCell(r, c).border = borderThin;
    }
    r++;
    const tasks = Array.isArray(emp.kpiTasks) && emp.kpiTasks.length
      ? emp.kpiTasks
      : ['Thực hiện công việc chuyên môn theo phân công của Trưởng ban'];
    tasks.forEach((t, idx) => {
      ws.getCell(r, 1).value = `1.${idx + 1}`;
      ws.getCell(r, 2).value = typeof t === 'object' ? (t.title || '') : t;
      for (let c = 1; c <= 8; c++) {
        const cell = ws.getCell(r, c);
        cell.border = borderThin;
        cell.font = { name: 'Times New Roman', size: 10 };
        cell.alignment = { horizontal: c === 2 ? 'left' : 'center', vertical: 'middle', wrapText: true };
      }
      r++;
    });

    const groupRows = [];
    const writeGroup = (stt, label, score, rows, maxPts, isTextRule = false) => {
      const headerRow = r;
      groupRows.push(headerRow);
      ws.getCell(r, 1).value = stt;
      ws.getCell(r, 2).value = label;
      const firstChild = r + 1;
      const lastChild = r + (rows || []).length;
      if (!isPlan) {
        ws.getCell(r, 8).value = (rows || []).length > 0
          ? { formula: `SUM(H${firstChild}:H${lastChild})`, result: Number(score.toFixed(2)) }
          : 0;
        ws.getCell(r, 8).numFmt = '0.00';
      }
      for (let c = 1; c <= 8; c++) {
        ws.getCell(r, c).font = { name: 'Times New Roman', size: 10, bold: true };
        ws.getCell(r, c).border = borderThin;
      }
      r++;
      (rows || []).forEach((row, idx) => {
        const ratio = this.calcKpiRowRatio(row.plan, row.actual);
        const pts = maxPts * (Number(row.weight) || 0) * ratio;
        ws.getCell(r, 1).value = `${stt}.${idx + 1}`;
        ws.getCell(r, 2).value = row.title;
        ws.getCell(r, 3).value = Number(row.weight || 0);
        ws.getCell(r, 4).value = row.unit || '';
        const planVal = isPlan
          ? ((stt === 2 || stt === 3) ? 1 : ((stt === 4 || (stt === 5 && idx < 3)) ? planDays : 'tốt'))
          : (Number.isFinite(Number(row.plan)) && String(row.plan).trim() !== '' ? Number(row.plan) : row.plan);
        ws.getCell(r, 5).value = planVal;
        if (!isPlan) {
          ws.getCell(r, 6).value = Number.isFinite(Number(row.actual)) && String(row.actual).trim() !== '' ? Number(row.actual) : row.actual;
          ws.getCell(r, 7).value = {
            formula: isTextRule
              ? `IF(OR(F${r}="Tốt",F${r}="tốt"),1,IF(E${r}<>0,F${r}/E${r},0))`
              : `IF(E${r}<>0,F${r}/E${r},0)`,
            result: ratio,
          };
          ws.getCell(r, 8).value = {
            formula: `${maxPts}*C${r}*G${r}`,
            result: Number(pts.toFixed(2)),
          };
        }
        for (let i = 1; i <= 8; i++) {
          const cell = ws.getCell(r, i);
          cell.border = borderThin;
          cell.font = { name: 'Times New Roman', size: 10 };
          if ((stt === 2 || stt === 3) && (i === 5 || i === 6)) cell.numFmt = '0%';
          if (i === 7) cell.numFmt = '0.0%';
          if (i === 8) cell.numFmt = '0.00';
        }
        r++;
      });
    };

    writeGroup(2, 'Khối lượng công việc hoàn thành (35 điểm)', scores.qtyScore, ev.qtyRows, 35, false);
    writeGroup(3, 'Chất lượng công việc hoàn thành (35 điểm)', scores.qualScore, ev.qualRows, 35, false);
    writeGroup(4, 'Thời gian hoàn thành công việc (10 điểm)', scores.timeScore, ev.timeRows, 10, false);
    writeGroup(5, 'Tuân thủ nội quy lao động và thời gian làm việc (10 điểm)', scores.ruleScore, ev.ruleRows, 10, true);

    const coopRowIdx = r;
    groupRows.push(coopRowIdx);
    const coopRatio = this.calcKpiRowRatio(ev.coopRow?.plan, ev.coopRow?.actual);
    ws.getCell(r, 1).value = 6;
    ws.getCell(r, 2).value = 'Tính hợp tác trong công việc (10 điểm)';
    ws.getCell(r, 3).value = Number(ev.coopRow?.weight ?? 1);
    ws.getCell(r, 4).value = ev.coopRow?.unit || 'Tháng';
    ws.getCell(r, 5).value = isPlan ? 'tốt' : (ev.coopRow?.plan || 'Tốt');
    if (!isPlan) {
      ws.getCell(r, 6).value = ev.coopRow?.actual || 'Tốt';
      ws.getCell(r, 7).value = {
        formula: `IF(OR(F${r}="Tốt",F${r}="tốt"),1,IF(E${r}<>0,F${r}/E${r},0))`,
        result: coopRatio,
      };
      ws.getCell(r, 7).numFmt = '0.0%';
      ws.getCell(r, 8).value = {
        formula: `10*C${r}*G${r}`,
        result: Number(scores.coopScore.toFixed(2)),
      };
      ws.getCell(r, 8).numFmt = '0.00';
    }
    for (let c = 1; c <= 8; c++) ws.getCell(r, c).border = borderThin;
    r++;

    const totalRowIdx = r;
    ws.getCell(r, 2).value = 'TỔNG CỘNG';
    if (!isPlan) {
      ws.getCell(r, 8).value = {
        formula: groupRows.map((gr) => `H${gr}`).join('+'),
        result: Number(scores.totalScore.toFixed(2)),
      };
      ws.getCell(r, 8).numFmt = '0.00';
    }
    for (let c = 1; c <= 8; c++) {
      ws.getCell(r, c).font = { name: 'Times New Roman', size: 11, bold: true };
      ws.getCell(r, c).border = borderThin;
    }

    // Khu vực chữ ký cuối trang (theo mẫu PDF)
    const sig = this.data.settings.signers || {};
    const sigR = r + 2;
    const sigCols = [
      { col: 2, title: 'Cán bộ nhân viên', name: emp.name, img: this.getEmployeeSignature(emp) },
      { col: 4, title: 'Trưởng ban ĐH dự án', name: sig.directorName || 'Nguyễn Hiếu Thảo', img: sig.directorSig },
      { col: 6, title: 'Trưởng ban ĐT & QLDA', name: sig.deptHeadName || '', img: sig.deptHeadSig },
      { col: 8, title: 'Phòng NS & QHCC', name: sig.hrName || 'Đoàn Thu Thủy', img: sig.hrSig },
    ];
    sigCols.forEach((sc) => {
      ws.getCell(sigR, sc.col).value = sc.title;
      ws.getCell(sigR, sc.col).font = { name: 'Times New Roman', size: 10, bold: true };
      ws.getCell(sigR, sc.col).alignment = { horizontal: 'center' };
      if (sc.img && String(sc.img).startsWith('data:image/')) {
        try {
          const ext = sc.img.includes('image/png') ? 'png' : 'jpeg';
          const imgId = wb.addImage({ base64: sc.img, extension: ext });
          ws.addImage(imgId, {
            tl: { col: sc.col - 1, row: sigR },
            ext: { width: 105, height: 48 },
          });
        } catch (_) {}
      }
      ws.getCell(sigR + 4, sc.col).value = sc.name;
      ws.getCell(sigR + 4, sc.col).font = { name: 'Times New Roman', size: 10, bold: true };
      ws.getCell(sigR + 4, sc.col).alignment = { horizontal: 'center' };
    });

    ws.getColumn(1).width = 7;
    ws.getColumn(2).width = 48;
    ws.getColumn(3).width = 10;
    ws.getColumn(4).width = 14;
    ws.getColumn(5).width = 10;
    ws.getColumn(6).width = 10;
    ws.getColumn(7).width = 12;
    ws.getColumn(8).width = 12;
    ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1 };
    return totalRowIdx;
  }

  getEmployeeSignature(emp) {
    if (!emp) return '';
    return emp.signature || this.data?.empSignatures?.[emp.id] || '';
  }

  getEmployeeSigScale(emp) {
    if (!emp) return 100;
    const v = Number(emp.sigScale ?? this.data?.empSigScales?.[emp.id] ?? 100);
    return Number.isFinite(v) ? Math.max(40, Math.min(180, v)) : 100;
  }

  getSignerSigScale(key) {
    const v = Number(this.data?.settings?.signers?.[`${key}SigScale`] ?? 100);
    return Number.isFinite(v) ? Math.max(40, Math.min(180, v)) : 100;
  }

  async trimSignatureImageDataUrl(dataUrl) {
    if (!dataUrl || typeof dataUrl !== 'string') return dataUrl;
    return new Promise((resolve) => {
      const img = new Image();
      img.onload = () => {
        try {
          const w = img.naturalWidth || img.width;
          const h = img.naturalHeight || img.height;
          if (!w || !h) { resolve(dataUrl); return; }
          const c = document.createElement('canvas');
          c.width = w;
          c.height = h;
          const ctx = c.getContext('2d');
          ctx.drawImage(img, 0, 0);
          const { data } = ctx.getImageData(0, 0, w, h);
          let minX = w;
          let minY = h;
          let maxX = -1;
          let maxY = -1;
          for (let y = 0; y < h; y += 1) {
            for (let x = 0; x < w; x += 1) {
              const i = (y * w + x) * 4;
              const r = data[i];
              const g = data[i + 1];
              const b = data[i + 2];
              const a = data[i + 3];
              const isInk = a > 25 && (r < 232 || g < 232 || b < 232);
              if (isInk) {
                if (x < minX) minX = x;
                if (x > maxX) maxX = x;
                if (y < minY) minY = y;
                if (y > maxY) maxY = y;
              }
            }
          }
          if (maxX < minX || maxY < minY) { resolve(dataUrl); return; }
          const pad = 4;
          minX = Math.max(0, minX - pad);
          minY = Math.max(0, minY - pad);
          maxX = Math.min(w - 1, maxX + pad);
          maxY = Math.min(h - 1, maxY + pad);
          const cw = maxX - minX + 1;
          const ch = maxY - minY + 1;
          const out = document.createElement('canvas');
          out.width = cw;
          out.height = ch;
          const octx = out.getContext('2d');
          octx.drawImage(c, minX, minY, cw, ch, 0, 0, cw, ch);
          resolve(out.toDataURL('image/png'));
        } catch (_) {
          resolve(dataUrl);
        }
      };
      img.onerror = () => resolve(dataUrl);
      img.src = dataUrl;
    });
  }

  async ensurePdfLib() {
    const getLib = () => window.PDFLib || window.PDFLIB;
    if (getLib()) return getLib();
    await new Promise((resolve, reject) => {
      const existing = document.querySelector('script[data-pdf-lib="pdflib"], script[data-lib="pdflib"]');
      if (existing) {
        if (getLib()) { resolve(); return; }
        existing.addEventListener('load', () => resolve(), { once: true });
        existing.addEventListener('error', () => reject(new Error('Không tải được pdf-lib')), { once: true });
        return;
      }
      const s = document.createElement('script');
      s.src = 'https://cdnjs.cloudflare.com/ajax/libs/pdf-lib/1.17.1/pdf-lib.min.js';
      s.async = true;
      s.setAttribute('data-pdf-lib', 'pdflib');
      s.onload = () => resolve();
      s.onerror = () => reject(new Error('Không tải được pdf-lib từ CDN'));
      document.head.appendChild(s);
    });
    const lib = getLib();
    if (!lib) throw new Error('Không khởi tạo được thư viện pdf-lib');
    return lib;
  }

  collectPdfNotesFromElement(pageEl, noteConfig = null) {
    if (!pageEl) return [];
    const pRect = pageEl.getBoundingClientRect();
    if (!pRect.width || !pRect.height) return [];
    // Khổ A4 ngang có tỷ lệ chiều cao/rộng = 210 / 297; dùng làm mẫu số chuẩn để khớp 100% với trang PDF xuất ra
    const paperPxHeight = Math.max(pRect.height, (pRect.width * 210) / 297);
    return Array.from(pageEl.querySelectorAll('[data-pdf-note-key]')).map((el) => {
      const key = el.getAttribute('data-pdf-note-key') || '';
      const cfg = noteConfig?.[key];
      const text = cfg ? (cfg.enabled ? String(cfg.text || '').trim() : '') : (el.getAttribute('data-pdf-note') || '');
      if (!text) return null;
      const r = el.getBoundingClientRect();
      const isInit = key.endsWith('Initial');
      return {
        text,
        isInitial: isInit,
        xPct: Math.max(0, Math.min(0.95, (r.left - pRect.left + r.width * (isInit ? 0.15 : 0.45)) / pRect.width)),
        yPct: Math.max(0, Math.min(0.96, (r.top - pRect.top + (isInit ? 0 : r.height * 0.25)) / paperPxHeight)),
      };
    }).filter(Boolean);
  }

  appendNotesToPdfPage(doc, page, notes) {
    const lib = window.PDFLib || window.PDFLIB;
    if (!lib) return;
    const { PDFName, PDFArray, PDFHexString } = lib;
    const { width, height } = page.getSize();
    let annots = page.node.lookupMaybe(PDFName.of('Annots'), PDFArray);
    if (!annots) {
      annots = doc.context.obj([]);
      page.node.set(PDFName.of('Annots'), annots);
    }
    (notes || []).forEach((n) => {
      const x = Math.max(12, Math.min(width - 28, n.xPct * width));
      const y = Math.max(14, Math.min(height - 28, height - n.yPct * height + (n.isInitial ? 2 : -10)));
      const annotRef = doc.context.register(
        doc.context.obj({
          Type: PDFName.of('Annot'),
          Subtype: PDFName.of('Text'),
          Rect: [x, y, x + 20, y + 20],
          Contents: PDFHexString.fromText(String(n.text || '')),
          T: PDFHexString.fromText('MAIO'),
          Name: PDFName.of('Note'),
          C: [1, 1, 0],
          F: 28,
          Open: false,
          P: page.ref,
        })
      );
      annots.push(annotRef);
    });
  }

  async ensureHtml2Pdf() {
    if (window.html2pdf) return window.html2pdf;
    await new Promise((resolve, reject) => {
      const existing = document.querySelector('script[data-lib="html2pdf"]');
      if (existing) {
        existing.addEventListener('load', () => resolve(), { once: true });
        existing.addEventListener('error', () => reject(new Error('Không tải được thư viện html2pdf')), { once: true });
        return;
      }
      const s = document.createElement('script');
      s.src = 'https://cdnjs.cloudflare.com/ajax/libs/html2pdf.js/0.10.1/html2pdf.bundle.min.js';
      s.async = true;
      s.setAttribute('data-lib', 'html2pdf');
      s.onload = () => resolve();
      s.onerror = () => reject(new Error('Không tải được thư viện html2pdf từ CDN'));
      document.head.appendChild(s);
    });
    return window.html2pdf;
  }

  buildKpiPdfAssets(ym, selectedIds = null) {
    const [y, m] = ym.split('-');
    const yy = y.slice(-2);
    const daysCount = getDaysInMonth(ym);
    const monthKpi = this.data.monthlyKpis[ym] || { evaluations: {} };
    const allEmployees = this.getEmployeesForMonth(ym, { activeOnly: true });
    const employees = Array.isArray(selectedIds) && selectedIds.length > 0
      ? allEmployees.filter((e) => selectedIds.includes(e.id))
      : allEmployees;
    const sig = this.data.settings.signers || {};

    const sumRowsHtml = employees.map((emp, idx) => {
      const ev = monthKpi.evaluations?.[emp.id] || this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
      const total = this.computeKpiScores(ev).totalScore;
      const grade = this.getGradeFromScore(total, emp);
      return `
        <tr>
          <td class="tc">${idx + 1}</td>
          <td class="tl">${escapeHtml(emp.name)}</td>
          <td class="tl">${escapeHtml(emp.role || '')}</td>
          <td class="tc">${total.toFixed(2).replace('.', ',')}</td>
          <td class="tc">${grade}</td>
        </tr>
      `;
    }).join('');

    const [yyNum, mmNum] = ym.split('-').map(Number);
    const nextDate = new Date(yyNum, mmNum, 1);
    const nextY = String(nextDate.getFullYear());
    const nextYy = nextY.slice(-2);
    const nextM = String(nextDate.getMonth() + 1).padStart(2, '0');
    const nextDays = getDaysInMonth(`${nextY}-${nextM}`);

    const buildEmpKpiPages = (emp, isPlan, withPageBreak = true) => {
      const ev = monthKpi.evaluations?.[emp.id] || this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
      const scores = this.computeKpiScores(ev);
      const secMax = this.getEvalSectionMaxScores(ev);
      const tasks = Array.isArray(emp.kpiTasks) && emp.kpiTasks.length
        ? emp.kpiTasks
        : (ev.qtyRows || []).map((x) => ({ title: x.title }));
      const empSig = this.getEmployeeSignature(emp);

      const renderRowsArr = (stt, rows, maxPts, unitDef, isPct, isTextRule) =>
        (rows || []).map((row, idx) => {
          const ratio = this.calcKpiRowRatio(row.plan, row.actual);
          const pts = maxPts * (Number(row.weight) || 0) * ratio;
          const fmtPlan = isPlan
            ? (isPct ? '100%' : ((stt === 4 || (stt === 5 && idx < 3)) ? nextDays : 'tốt'))
            : (isPct ? `${Math.round(Number(row.plan || 0) * 100)}%` : escapeHtml(row.plan));
          const fmtAct = isPlan ? '' : (isPct ? `${Math.round(Number(row.actual || 0) * 100)}%` : escapeHtml(row.actual));
          const judgeVal = isPlan ? '' : (isTextRule && (String(row.actual).toLowerCase() === 'tốt' || String(row.actual).toLowerCase() === 'tot')
            ? '100'
            : (ratio * 100).toFixed(2).replace(/\.00$/, '').replace('.', ','));
          return `
            <tr>
              <td class="tc">${stt},${idx + 1}</td>
              <td class="tl">${escapeHtml(row.title)}</td>
              <td class="tc">${Math.round((Number(row.weight) || 0) * 100)}%</td>
              <td class="tc">${escapeHtml(row.unit || unitDef)}</td>
              <td class="tc">${fmtPlan}</td>
              <td class="tc">${fmtAct}</td>
              <td class="tc">${isPlan ? '' : `${Math.round(ratio * 100)}%`}</td>
              <td class="tc">${judgeVal}</td>
              <td class="tc"></td>
              <td class="tr">${isPlan ? '' : pts.toFixed(2).replace('.', ',')}</td>
            </tr>
          `;
        });

      const coopRatio = this.calcKpiRowRatio(ev.coopRow?.plan, ev.coopRow?.actual);
      const tableHeadHtml = `
        <thead>
          <tr>
            <th rowspan="2" style="width:36px;">STT</th>
            <th rowspan="2" style="width:32%;">Nội dung</th>
            <th rowspan="2" style="width:72px;">Trọng số (%)</th>
            <th rowspan="2" style="width:105px;">Đơn vị tính</th>
            <th colspan="2" style="width:152px;">KPI</th>
            <th rowspan="2" style="width:78px;">% thực hiện</th>
            <th colspan="2" style="width:168px;">Điểm đánh giá</th>
            <th rowspan="2" style="width:76px;">Điểm KPI</th>
          </tr>
          <tr>
            <th style="width:76px;">Đầu tháng</th>
            <th style="width:76px;">Cuối tháng</th>
            <th style="width:84px;">Người đánh giá 1</th>
            <th style="width:84px;">Người đánh giá 2</th>
          </tr>
        </thead>
      `;

      const bodyRows = [
        `<tr class="grp-peach"><td class="tc"><strong>1</strong></td><td colspan="9"><strong>Công việc chuyên môn đảm nhiệm</strong></td></tr>`,
        ...tasks.map((t, i) => `<tr><td class="tc">1,${i + 1}</td><td class="tl" colspan="9">${escapeHtml(t.title || t)}</td></tr>`),
        `<tr class="grp-peach"><td class="tc"><strong>2</strong></td><td colspan="8"><strong>Khối lượng công việc hoàn thành (${secMax.qtyMax} điểm)</strong></td><td class="tr"><strong>${isPlan ? '' : scores.qtyScore.toFixed(2).replace('.', ',')}</strong></td></tr>`,
        ...renderRowsArr(2, ev.qtyRows, secMax.qtyMax, '% (Hoàn thành)', true, false),
        `<tr class="grp-peach"><td class="tc"><strong>3</strong></td><td colspan="8"><strong>Chất lượng công việc hoàn thành (${secMax.qualMax} điểm)</strong></td><td class="tr"><strong>${isPlan ? '' : scores.qualScore.toFixed(2).replace('.', ',')}</strong></td></tr>`,
        ...renderRowsArr(3, ev.qualRows, secMax.qualMax, '% (Đạt yêu cầu)', true, false),
        `<tr class="grp-peach"><td class="tc"><strong>4</strong></td><td colspan="8"><strong>Thời gian hoàn thành công việc (${secMax.timeMax} điểm)</strong></td><td class="tr"><strong>${isPlan ? '' : scores.timeScore.toFixed(2).replace('.', ',')}</strong></td></tr>`,
        ...renderRowsArr(4, ev.timeRows, secMax.timeMax, 'Ngày', false, false),
        `<tr class="grp-peach"><td class="tc"><strong>5</strong></td><td colspan="8"><strong>Tuân thủ nội quy lao động và thời gian làm việc (${secMax.ruleMax} điểm)</strong></td><td class="tr"><strong>${isPlan ? '' : scores.ruleScore.toFixed(2).replace('.', ',')}</strong></td></tr>`,
        ...renderRowsArr(5, ev.ruleRows, secMax.ruleMax, 'Ngày', false, true),
        `<tr class="grp-peach"><td class="tc"><strong>6</strong></td><td colspan="8"><strong>Tính hợp tác trong công việc (${secMax.coopMax} điểm)</strong></td><td class="tr"><strong>${isPlan ? '' : scores.coopScore.toFixed(2).replace('.', ',')}</strong></td></tr>`,
        `<tr>
          <td class="tc"></td>
          <td class="tl"></td>
          <td class="tc">${Math.round((Number(ev.coopRow?.weight) || 1) * 100)}%</td>
          <td class="tc">${escapeHtml(ev.coopRow?.unit || 'Tháng')}</td>
          <td class="tc">${isPlan ? 'tốt' : escapeHtml(ev.coopRow?.plan || 'tốt')}</td>
          <td class="tc">${isPlan ? '' : escapeHtml(ev.coopRow?.actual || 'tốt')}</td>
          <td class="tc">${isPlan ? '' : `${Math.round(coopRatio * 100)}%`}</td>
          <td class="tc">${isPlan ? '' : Math.round(coopRatio * 100)}</td>
          <td class="tc"></td>
          <td class="tr">${isPlan ? '' : scores.coopScore.toFixed(2).replace('.', ',')}</td>
        </tr>`,
        `<tr><td colspan="9" class="tl"><strong>TỔNG CỘNG</strong></td><td class="tr"><strong>${isPlan ? '' : scores.totalScore.toFixed(2).replace('.', ',')}</strong></td></tr>`,
      ];

      const headerBlockHtml = `
        <div class="kpi-top-hdr">
          <div><strong>${escapeHtml(this.data.settings.companyName || '')}</strong></div>
          <div><strong>${escapeHtml((this.data.settings.projectName || '').toUpperCase())} (CHC1)</strong></div>
        </div>
        <div class="kpi-main-title">${isPlan ? 'BẢNG KẾ HOẠCH KPI' : 'BẢNG ĐÁNH GIÁ KPI'}</div>
        <div class="kpi-sub-month">(Tháng ${isPlan ? `${nextM}/${nextY}` : `${m}/${y}`})</div>
        <div class="kpi-emp-meta">
          <div>Họ và tên: <strong>${escapeHtml(emp.name)}</strong></div>
          <div>Chức danh: <strong>${escapeHtml(emp.role || '')}</strong></div>
        </div>
      `;

      const sigImgStyle = (scalePct, baseH = 70, baseW = 195) => {
        const ratio = Math.max(40, Math.min(200, Number(scalePct) || 100)) / 100;
        const h = Math.round(baseH * ratio);
        const w = Math.round(baseW * ratio);
        return `height:${h}px; max-height:${h}px; max-width:${w}px; width:auto; object-fit:contain;`;
      };
      const hrScale = this.getSignerSigScale('hr');
      const deptHeadScale = this.getSignerSigScale('deptHead');
      const directorScale = this.getSignerSigScale('director');
      const empScale = this.getEmployeeSigScale(emp);

      const footerSigHtml = `
        <div class="kpi-date-right">Hà Nội, ngày ${pad2(daysCount)} tháng ${m} năm ${y}</div>
        <div class="sig-grid-4">
          <div class="sig-col">
            <div class="sig-role">Phòng Nhân sự và Quan hệ công <span data-pdf-note-key="hrInitial" data-pdf-note="2">chúng</span></div>
            <div class="sig-img-wrap" data-pdf-note-key="hr" data-pdf-note="3">${sig.hrSig ? `<img src="${sig.hrSig}" style="${sigImgStyle(hrScale)}" alt="">` : ''}</div>
            <div class="sig-name">${escapeHtml(sig.hrName || 'Đoàn Thu Thủy')}</div>
          </div>
          <div class="sig-col">
            <div class="sig-role">Trưởng ban Đầu tư và Quản lý dự <span data-pdf-note-key="deptHeadInitial" data-pdf-note="">án</span></div>
            <div class="sig-img-wrap" data-pdf-note-key="deptHead" data-pdf-note="1">${sig.deptHeadSig ? `<img src="${sig.deptHeadSig}" style="${sigImgStyle(deptHeadScale)}" alt="">` : ''}</div>
            <div class="sig-name">${escapeHtml(sig.deptHeadName || 'Trịnh Thái Toàn')}</div>
          </div>
          <div class="sig-col">
            <div class="sig-role">Trưởng ban ĐH dự <span data-pdf-note-key="directorInitial" data-pdf-note="">án</span></div>
            <div class="sig-img-wrap" data-pdf-note-key="director" data-pdf-note="">${sig.directorSig ? `<img src="${sig.directorSig}" style="${sigImgStyle(directorScale)}" alt="">` : ''}</div>
            <div class="sig-name">${escapeHtml(sig.directorName || 'Nguyễn Hiếu Thảo')}</div>
          </div>
          <div class="sig-col">
            <div class="sig-role">${isPlan ? 'Người <span data-pdf-note-key="employeeInitial" data-pdf-note="">lập</span>' : 'Cán bộ nhân <span data-pdf-note-key="employeeInitial" data-pdf-note="">viên</span>'}</div>
            <div class="sig-img-wrap" data-pdf-note-key="employee" data-pdf-note="">${empSig ? `<img src="${empSig}" style="${sigImgStyle(empScale)}" alt="">` : ''}</div>
            <div class="sig-name">${escapeHtml(emp.name)}</div>
          </div>
        </div>
      `;

      // Nếu người ít công việc (<= 21 dòng), xuất gọn 1 trang; nếu nhiều công việc, tách 2 trang (hoặc đo DOM thực tế khi xuất PDF)
      if (bodyRows.length > 21) {
        const splitIdx = Math.min(bodyRows.length - 6, 18);
        const page1Html = `
          <div class="pdf-page${withPageBreak ? ' page-break' : ''}">
            ${headerBlockHtml}
            <table class="kpi-detail-tbl">${tableHeadHtml}<tbody>${bodyRows.slice(0, splitIdx).join('')}</tbody></table>
          </div>
        `;
        const page2Html = `
          <div class="pdf-page${withPageBreak ? ' page-break' : ''}">
            <table class="kpi-detail-tbl" style="margin-top: 6px;">${tableHeadHtml}<tbody>${bodyRows.slice(splitIdx).join('')}</tbody></table>
            ${footerSigHtml}
          </div>
        `;
        return [page1Html, page2Html];
      }

      return [`
        <div class="pdf-page${withPageBreak ? ' page-break' : ''}">
          ${headerBlockHtml}
          <table class="kpi-detail-tbl">${tableHeadHtml}<tbody>${bodyRows.join('')}</tbody></table>
          ${footerSigHtml}
        </div>
      `];
    };

    const getEmpKpiParts = (emp, isPlan) => {
      const ev = monthKpi.evaluations?.[emp.id] || this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
      const scores = this.computeKpiScores(ev);
      const secMax = this.getEvalSectionMaxScores(ev);
      const tasks = Array.isArray(emp.kpiTasks) && emp.kpiTasks.length
        ? emp.kpiTasks
        : (ev.qtyRows || []).map((x) => ({ title: x.title }));
      const empSig = this.getEmployeeSignature(emp);
      const renderRowsArr = (stt, rows, maxPts, unitDef, isPct, isTextRule) =>
        (rows || []).map((row, idx) => {
          const ratio = this.calcKpiRowRatio(row.plan, row.actual);
          const pts = maxPts * (Number(row.weight) || 0) * ratio;
          const fmtPlan = isPlan
            ? (isPct ? '100%' : ((stt === 4 || (stt === 5 && idx < 3)) ? nextDays : 'tốt'))
            : (isPct ? `${Math.round(Number(row.plan || 0) * 100)}%` : escapeHtml(row.plan));
          const fmtAct = isPlan ? '' : (isPct ? `${Math.round(Number(row.actual || 0) * 100)}%` : escapeHtml(row.actual));
          const judgeVal = isPlan ? '' : (isTextRule && (String(row.actual).toLowerCase() === 'tốt' || String(row.actual).toLowerCase() === 'tot')
            ? '100'
            : (ratio * 100).toFixed(2).replace(/\.00$/, '').replace('.', ','));
          return `
            <tr>
              <td class="tc">${stt},${idx + 1}</td>
              <td class="tl">${escapeHtml(row.title)}</td>
              <td class="tc">${Math.round((Number(row.weight) || 0) * 100)}%</td>
              <td class="tc">${escapeHtml(row.unit || unitDef)}</td>
              <td class="tc">${fmtPlan}</td>
              <td class="tc">${fmtAct}</td>
              <td class="tc">${isPlan ? '' : `${Math.round(ratio * 100)}%`}</td>
              <td class="tc">${judgeVal}</td>
              <td class="tc"></td>
              <td class="tr">${isPlan ? '' : pts.toFixed(2).replace('.', ',')}</td>
            </tr>
          `;
        });
      const coopRatio = this.calcKpiRowRatio(ev.coopRow?.plan, ev.coopRow?.actual);
      const tableHeadHtml = `
        <thead>
          <tr>
            <th rowspan="2" style="width:36px;">STT</th>
            <th rowspan="2" style="width:32%;">Nội dung</th>
            <th rowspan="2" style="width:72px;">Trọng số (%)</th>
            <th rowspan="2" style="width:105px;">Đơn vị tính</th>
            <th colspan="2" style="width:152px;">KPI</th>
            <th rowspan="2" style="width:78px;">% thực hiện</th>
            <th colspan="2" style="width:168px;">Điểm đánh giá</th>
            <th rowspan="2" style="width:76px;">Điểm KPI</th>
          </tr>
          <tr>
            <th style="width:76px;">Đầu tháng</th>
            <th style="width:76px;">Cuối tháng</th>
            <th style="width:84px;">Người đánh giá 1</th>
            <th style="width:84px;">Người đánh giá 2</th>
          </tr>
        </thead>
      `;
      const bodyRows = [
        `<tr class="grp-peach"><td class="tc"><strong>1</strong></td><td colspan="9"><strong>Công việc chuyên môn đảm nhiệm</strong></td></tr>`,
        ...tasks.map((t, i) => `<tr><td class="tc">1,${i + 1}</td><td class="tl" colspan="9">${escapeHtml(t.title || t)}</td></tr>`),
        `<tr class="grp-peach"><td class="tc"><strong>2</strong></td><td colspan="8"><strong>Khối lượng công việc hoàn thành (${secMax.qtyMax} điểm)</strong></td><td class="tr"><strong>${isPlan ? '' : scores.qtyScore.toFixed(2).replace('.', ',')}</strong></td></tr>`,
        ...renderRowsArr(2, ev.qtyRows, secMax.qtyMax, '% (Hoàn thành)', true, false),
        `<tr class="grp-peach"><td class="tc"><strong>3</strong></td><td colspan="8"><strong>Chất lượng công việc hoàn thành (${secMax.qualMax} điểm)</strong></td><td class="tr"><strong>${isPlan ? '' : scores.qualScore.toFixed(2).replace('.', ',')}</strong></td></tr>`,
        ...renderRowsArr(3, ev.qualRows, secMax.qualMax, '% (Đạt yêu cầu)', true, false),
        `<tr class="grp-peach"><td class="tc"><strong>4</strong></td><td colspan="8"><strong>Thời gian hoàn thành công việc (${secMax.timeMax} điểm)</strong></td><td class="tr"><strong>${isPlan ? '' : scores.timeScore.toFixed(2).replace('.', ',')}</strong></td></tr>`,
        ...renderRowsArr(4, ev.timeRows, secMax.timeMax, 'Ngày', false, false),
        `<tr class="grp-peach"><td class="tc"><strong>5</strong></td><td colspan="8"><strong>Tuân thủ nội quy lao động và thời gian làm việc (${secMax.ruleMax} điểm)</strong></td><td class="tr"><strong>${isPlan ? '' : scores.ruleScore.toFixed(2).replace('.', ',')}</strong></td></tr>`,
        ...renderRowsArr(5, ev.ruleRows, secMax.ruleMax, 'Ngày', false, true),
        `<tr class="grp-peach"><td class="tc"><strong>6</strong></td><td colspan="8"><strong>Tính hợp tác trong công việc (${secMax.coopMax} điểm)</strong></td><td class="tr"><strong>${isPlan ? '' : scores.coopScore.toFixed(2).replace('.', ',')}</strong></td></tr>`,
        `<tr>
          <td class="tc"></td>
          <td class="tl"></td>
          <td class="tc">${Math.round((Number(ev.coopRow?.weight) || 1) * 100)}%</td>
          <td class="tc">${escapeHtml(ev.coopRow?.unit || 'Tháng')}</td>
          <td class="tc">${isPlan ? 'tốt' : escapeHtml(ev.coopRow?.plan || 'tốt')}</td>
          <td class="tc">${isPlan ? '' : escapeHtml(ev.coopRow?.actual || 'tốt')}</td>
          <td class="tc">${isPlan ? '' : `${Math.round(coopRatio * 100)}%`}</td>
          <td class="tc">${isPlan ? '' : Math.round(coopRatio * 100)}</td>
          <td class="tc"></td>
          <td class="tr">${isPlan ? '' : scores.coopScore.toFixed(2).replace('.', ',')}</td>
        </tr>`,
        `<tr><td colspan="9" class="tl"><strong>TỔNG CỘNG</strong></td><td class="tr"><strong>${isPlan ? '' : scores.totalScore.toFixed(2).replace('.', ',')}</strong></td></tr>`,
      ];
      const headerBlockHtml = `
        <div class="kpi-top-hdr">
          <div><strong>${escapeHtml(this.data.settings.companyName || '')}</strong></div>
          <div><strong>${escapeHtml((this.data.settings.projectName || '').toUpperCase())} (CHC1)</strong></div>
        </div>
        <div class="kpi-main-title">${isPlan ? 'BẢNG KẾ HOẠCH KPI' : 'BẢNG ĐÁNH GIÁ KPI'}</div>
        <div class="kpi-sub-month">(Tháng ${isPlan ? `${nextM}/${nextY}` : `${m}/${y}`})</div>
        <div class="kpi-emp-meta">
          <div>Họ và tên: <strong>${escapeHtml(emp.name)}</strong></div>
          <div>Chức danh: <strong>${escapeHtml(emp.role || '')}</strong></div>
        </div>
      `;
      const sigImgStyle = (scalePct, baseH = 70, baseW = 195) => {
        const ratio = Math.max(40, Math.min(200, Number(scalePct) || 100)) / 100;
        const h = Math.round(baseH * ratio);
        const w = Math.round(baseW * ratio);
        return `height:${h}px; max-height:${h}px; max-width:${w}px; width:auto; object-fit:contain;`;
      };
      const hrScale = this.getSignerSigScale('hr');
      const deptHeadScale = this.getSignerSigScale('deptHead');
      const directorScale = this.getSignerSigScale('director');
      const empScale = this.getEmployeeSigScale(emp);

      const footerSigHtml = `
        <div class="kpi-date-right">Hà Nội, ngày ${pad2(daysCount)} tháng ${m} năm ${y}</div>
        <div class="sig-grid-4">
          <div class="sig-col">
            <div class="sig-role">Phòng Nhân sự và Quan hệ công <span data-pdf-note-key="hrInitial" data-pdf-note="2">chúng</span></div>
            <div class="sig-img-wrap" data-pdf-note-key="hr" data-pdf-note="3">${sig.hrSig ? `<img src="${sig.hrSig}" style="${sigImgStyle(hrScale)}" alt="">` : ''}</div>
            <div class="sig-name">${escapeHtml(sig.hrName || 'Đoàn Thu Thủy')}</div>
          </div>
          <div class="sig-col">
            <div class="sig-role">Trưởng ban Đầu tư và Quản lý dự <span data-pdf-note-key="deptHeadInitial" data-pdf-note="">án</span></div>
            <div class="sig-img-wrap" data-pdf-note-key="deptHead" data-pdf-note="1">${sig.deptHeadSig ? `<img src="${sig.deptHeadSig}" style="${sigImgStyle(deptHeadScale)}" alt="">` : ''}</div>
            <div class="sig-name">${escapeHtml(sig.deptHeadName || 'Trịnh Thái Toàn')}</div>
          </div>
          <div class="sig-col">
            <div class="sig-role">Trưởng ban ĐH dự <span data-pdf-note-key="directorInitial" data-pdf-note="">án</span></div>
            <div class="sig-img-wrap" data-pdf-note-key="director" data-pdf-note="">${sig.directorSig ? `<img src="${sig.directorSig}" style="${sigImgStyle(directorScale)}" alt="">` : ''}</div>
            <div class="sig-name">${escapeHtml(sig.directorName || 'Nguyễn Hiếu Thảo')}</div>
          </div>
          <div class="sig-col">
            <div class="sig-role">${isPlan ? 'Người <span data-pdf-note-key="employeeInitial" data-pdf-note="">lập</span>' : 'Cán bộ nhân <span data-pdf-note-key="employeeInitial" data-pdf-note="">viên</span>'}</div>
            <div class="sig-img-wrap" data-pdf-note-key="employee" data-pdf-note="">${empSig ? `<img src="${empSig}" style="${sigImgStyle(empScale)}" alt="">` : ''}</div>
            <div class="sig-name">${escapeHtml(emp.name)}</div>
          </div>
        </div>
      `;
      return { headerBlockHtml, tableHeadHtml, bodyRows, footerSigHtml };
    };

    const buildEmpKpiPageHtml = (emp, isPlan, withPageBreak = true) => buildEmpKpiPages(emp, isPlan, withPageBreak).join('');

    const summaryPageHtml = `
      <div class="pdf-page">
        <div class="sum-title">BẢNG TỔNG HỢP ĐÁNH GIÁ KẾT QUẢ HOÀN THÀNH CÔNG VIỆC TRONG<br>THÁNG CỦA ĐƠN VỊ</div>
        <div class="sum-meta">
          <div>Đơn vị : <strong>${escapeHtml(this.data.settings.projectName || '')}${this.data.settings.location ? ` - ${escapeHtml(this.data.settings.location)}` : ''}</strong></div>
          <div>Kỳ đánh giá: Từ ngày 01 tháng ${m} năm ${y} đến ngày ${pad2(daysCount)} tháng ${m} năm ${y}</div>
        </div>
        <table class="sum-tbl">
          <thead>
            <tr>
              <th style="width: 42px;">STT</th>
              <th>Họ và tên</th>
              <th>Chức danh</th>
              <th style="width: 130px;">Tổng điểm hoàn thành CV</th>
              <th style="width: 120px;">Xếp loại hoàn thành công việc</th>
            </tr>
          </thead>
          <tbody>${sumRowsHtml}</tbody>
        </table>
        <div class="sum-sig-grid">
          <div>
            <div style="font-style:italic; margin-bottom:4px;">Ngày ${pad2(daysCount)} tháng ${m} năm ${y}</div>
            <div style="font-weight:bold;">Trưởng Ban <span data-pdf-note-key="directorInitial" data-pdf-note="">ĐHDA</span></div>
            <div class="sig-img-wrap" data-pdf-note-key="director" data-pdf-note="">${sig.directorSig ? `<img src="${sig.directorSig}" style="height:${Math.round(74 * this.getSignerSigScale('director') / 100)}px; max-height:${Math.round(74 * this.getSignerSigScale('director') / 100)}px; max-width:${Math.round(210 * this.getSignerSigScale('director') / 100)}px; width:auto; object-fit:contain;" alt="">` : ''}</div>
            <div style="font-weight:bold;">${escapeHtml(sig.directorName || 'Nguyễn Hiếu Thảo')}</div>
          </div>
          <div>
            <div style="font-style:italic; margin-bottom:4px;">Ngày …… tháng …… năm ${y}</div>
            <div style="font-weight:bold;">Ban Đầu Tư &amp; Quản Lý Dự <span data-pdf-note-key="deptHeadInitial" data-pdf-note="">Án</span></div>
            <div class="sig-img-wrap" data-pdf-note-key="deptHead" data-pdf-note="1">${sig.deptHeadSig ? `<img src="${sig.deptHeadSig}" style="height:${Math.round(74 * this.getSignerSigScale('deptHead') / 100)}px; max-height:${Math.round(74 * this.getSignerSigScale('deptHead') / 100)}px; max-width:${Math.round(210 * this.getSignerSigScale('deptHead') / 100)}px; width:auto; object-fit:contain;" alt="">` : ''}</div>
            <div style="font-weight:bold;">${escapeHtml(sig.deptHeadName || 'Trịnh Thái Toàn')}</div>
          </div>
        </div>
      </div>
    `;

    const cssText = `
      @page { size: A4 landscape; margin: 0; }
      * { box-sizing: border-box; }
      body { margin: 0; font-family: "Times New Roman", Times, serif; color: #000; background: #fff; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
      .pdf-page { width: 297mm; padding: 8mm 12mm; font-family: "Times New Roman", Times, serif; color: #000; background: #fff; }
      .page-break { page-break-before: always; }
      .sum-title { text-align: center; font-size: 13.5pt; font-weight: bold; line-height: 1.35; margin: 6px 0 12px; }
      .sum-meta { font-size: 10.5pt; line-height: 1.5; margin-bottom: 12px; }
      .pdf-page table { width: 100%; border-collapse: separate; border-spacing: 0; border-top: 1px solid #334155; border-left: 1px solid #334155; }
      .pdf-page th, .pdf-page td { border: none; border-right: 1px solid #334155; border-bottom: 1px solid #334155; padding: 3.2px 5px; vertical-align: middle; }
      .sum-tbl { font-size: 10.5pt; }
      .sum-tbl th { font-weight: bold; text-align: center; padding: 5px; }
      .sum-sig-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 24px; margin-top: 20px; text-align: center; font-size: 10.5pt; }
      .kpi-top-hdr { font-size: 10pt; line-height: 1.3; margin-bottom: 4px; }
      .kpi-main-title { text-align: center; font-size: 12.5pt; font-weight: bold; }
      .kpi-sub-month { text-align: center; font-size: 10pt; font-style: italic; color: #b91c1c; margin-bottom: 4px; }
      .kpi-emp-meta { display: flex; justify-content: space-between; font-size: 9.8pt; margin-bottom: 5px; padding: 0 36px; }
      .kpi-detail-tbl { font-size: 8.8pt; line-height: 1.24; }
      .kpi-detail-tbl th { font-weight: bold; text-align: center; background: #f8fafc; }
      .grp-peach td { background: #fde9d9 !important; font-style: italic; }
      .tc { text-align: center; }
      .tl { text-align: left; }
      .tr { text-align: right; }
      .kpi-date-right { text-align: right; font-size: 9.5pt; font-style: italic; margin-top: 6px; padding-right: 24px; }
      .sig-grid-4 { display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; text-align: center; margin-top: 2px; }
      .sig-role { font-size: 9.5pt; font-weight: bold; min-height: 20px; }
      .sig-img-wrap { height: 80px; display: flex; align-items: center; justify-content: center; margin: 4px 0; }
      .sig-img-wrap img { max-height: 76px; max-width: 215px; object-fit: contain; }
      .sum-sig-grid .sig-img-wrap { height: 86px; }
      .sum-sig-grid .sig-img-wrap img { max-height: 82px; max-width: 225px; }
      .sig-name { font-size: 9.5pt; font-weight: bold; }
    `;

    return { y, m, yy, nextY, nextM, nextYy, employees, cssText, summaryPageHtml, buildEmpKpiPageHtml, buildEmpKpiPages, getEmpKpiParts };
  }

  openKpiPdfExportModal(ym, selectedIds = null) {
    const assets = this.buildKpiPdfAssets(ym, selectedIds);
    const { m, y, yy, nextM, nextY, nextYy, employees } = assets;
    const sampleName = employees[0]?.name || 'Nguyễn Văn A';
    const sig = this.data.settings?.signers || {};
    const hasHrSig = Boolean(sig.hrSig);
    const hasDeptHeadSig = Boolean(sig.deptHeadSig);
    const hasDirectorSig = Boolean(sig.directorSig);
    const hasAllEmpSig = employees.length > 0 && employees.every((e) => Boolean(this.getEmployeeSignature(e)));

    const signerNoteRows = [
      {
        label: `Phòng NS & QHCC (${sig.hrName || 'Đoàn Thu Thủy'})`,
        mainKey: 'hr',
        mainHasSig: hasHrSig,
        mainDefaultOn: !hasHrSig,
        mainDefaultText: !hasHrSig ? '3' : '',
        initKey: 'hrInitial',
        initDefaultOn: true,
        initDefaultText: '2',
      },
      {
        label: `Trưởng ban ĐT & QLDA (${sig.deptHeadName || 'Trịnh Thái Toàn'})`,
        mainKey: 'deptHead',
        mainHasSig: hasDeptHeadSig,
        mainDefaultOn: !hasDeptHeadSig,
        mainDefaultText: !hasDeptHeadSig ? '1' : '',
        initKey: 'deptHeadInitial',
        initDefaultOn: false,
        initDefaultText: '',
      },
      {
        label: `Trưởng ban ĐHDA (${sig.directorName || 'Nguyễn Hiếu Thảo'})`,
        mainKey: 'director',
        mainHasSig: hasDirectorSig,
        mainDefaultOn: false,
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

    document.getElementById('kpi-pdf-export-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'kpi-pdf-export-modal';
    modal.className = 'modal-overlay';
    modal.style.zIndex = '11500';
    modal.innerHTML = `
      <div class="modal-content" style="max-width: 620px; width: 95%; padding: 0; overflow: hidden; background: #ffffff; color: #0f172a; border-radius: 12px; border: 1px solid #e2e8f0; box-shadow: 0 24px 48px rgba(15, 23, 42, 0.28);">
        <div class="modal-header" style="padding: 14px 18px; background: #f8fafc; border-bottom: 1px solid #e2e8f0; display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700; color: #0f172a; display: flex; align-items: center; gap: 8px;">
            <i class="fa-solid fa-file-pdf" style="color: #dc2626;"></i> Tùy chọn Xuất PDF KPI (${employees.length} thành viên)
          </h3>
          <button type="button" id="kpi-pdf-modal-close" style="border: none; background: transparent; color: #64748b; width: 28px; height: 28px; border-radius: 6px; cursor: pointer; display: inline-flex; align-items: center; justify-content: center; font-size: 1.05rem;" title="Đóng"><i class="fa-solid fa-xmark"></i></button>
        </div>

        <div style="padding: 16px 18px; background: #ffffff; display: flex; flex-direction: column; gap: 12px; font-size: 0.86rem;">
          <label class="kpi-pdf-mode-card" data-mode="merged" style="display: flex; gap: 10px; align-items: flex-start; padding: 12px 14px; background: #eff6ff; border: 1.5px solid #3b82f6; border-radius: 8px; cursor: pointer; transition: all 0.15s ease;">
            <input type="radio" name="kpi-pdf-mode" value="merged" checked style="margin-top: 3px; accent-color: #2563eb;">
            <div>
              <div style="font-weight: 700; color: #0f172a;">Xuất gộp 1 file PDF tổng hợp (Mở hộp thoại In / Lưu PDF)</div>
              <div style="font-size: 0.78rem; color: #475569; margin-top: 3px;">Gồm Bảng tổng hợp + Đánh giá T${m}/${y} + Kế hoạch T${nextM}/${nextY} của ${employees.length} người.</div>
            </div>
          </label>

          <label class="kpi-pdf-mode-card" data-mode="separate" style="display: flex; gap: 10px; align-items: flex-start; padding: 12px 14px; background: #ffffff; border: 1.5px solid #cbd5e1; border-radius: 8px; cursor: pointer; transition: all 0.15s ease;">
            <input type="radio" name="kpi-pdf-mode" value="separate" style="margin-top: 3px; accent-color: #2563eb;">
            <div style="flex: 1; min-width: 0;">
              <div style="font-weight: 700; color: #0f172a;">Xuất lẻ file PDF từng người (Tự động tải về máy)</div>
              <div style="font-size: 0.78rem; color: #475569; margin-top: 3px;">Đặt tên tự động theo định dạng <code style="background: #f1f5f9; color: #0f172a; padding: 1px 5px; border-radius: 4px; border: 1px solid #e2e8f0;">YYMM Họ và tên.pdf</code>:</div>
              <div id="kpi-pdf-separate-opts" style="margin-top: 9px; padding: 10px 12px; background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 6px; display: flex; flex-direction: column; gap: 7px; opacity: 0.55; pointer-events: none;">
                <label style="display: flex; align-items: center; gap: 7px; cursor: pointer; color: #1e293b;">
                  <input type="checkbox" id="chk-kpi-sep-eval" checked style="accent-color: #2563eb;">
                  <span>Đánh giá T${m}/${y}: <code style="background: #eef2ff; color: #1e40af; padding: 1px 5px; border-radius: 4px;">${yy}${m} ${escapeHtml(sampleName)}.pdf</code></span>
                </label>
                <label style="display: flex; align-items: center; gap: 7px; cursor: pointer; color: #1e293b;">
                  <input type="checkbox" id="chk-kpi-sep-plan" checked style="accent-color: #2563eb;">
                  <span>Kế hoạch T${nextM}/${nextY}: <code style="background: #eef2ff; color: #1e40af; padding: 1px 5px; border-radius: 4px;">${nextYy}${nextM} ${escapeHtml(sampleName)}.pdf</code></span>
                </label>
                <label style="display: flex; align-items: center; gap: 7px; cursor: pointer; color: #1e293b;">
                  <input type="checkbox" id="chk-kpi-sep-summary" style="accent-color: #2563eb;">
                  <span>Kèm Bảng tổng hợp: <code style="background: #f1f5f9; color: #334155; padding: 1px 5px; border-radius: 4px;">${yy}${m} Bảng tổng hợp KPI.pdf</code></span>
                </label>
              </div>
            </div>
          </label>

          <div style="padding: 10px 12px; background: #fffbeb; border: 1px solid #fde68a; border-radius: 8px; display: flex; flex-direction: column; gap: 8px;">
            <label style="display: flex; align-items: center; gap: 8px; cursor: pointer; font-size: 0.82rem; color: #92400e; font-weight: 700;">
              <input type="checkbox" id="chk-kpi-add-pdf-notes" checked style="accent-color: #d97706;">
              <span><i class="fa-solid fa-note-sticky"></i> Gắn Note vào các vị trí ký chính &amp; ký nháy trên file PDF</span>
            </label>
            <div id="kpi-pdf-note-config-box" style="padding-top: 6px; border-top: 1px dashed #fcd34d; font-size: 0.77rem; color: #78350f;">
              <table style="width: 100%; border-collapse: collapse;">
                <thead>
                  <tr style="color: #92400e; font-weight: 700; text-align: left;">
                    <th style="padding: 3px 4px;">Thành phần ký</th>
                    <th style="padding: 3px 4px; width: 145px;">Ký chính</th>
                    <th style="padding: 3px 4px; width: 130px;">Ký nháy</th>
                  </tr>
                </thead>
                <tbody>
                  ${signerNoteRows.map((row) => `
                    <tr style="border-top: 1px solid rgba(252, 211, 77, 0.35);">
                      <td style="padding: 5px 4px; font-weight: 600;">${escapeHtml(row.label)}</td>
                      <td style="padding: 5px 4px;">
                        ${row.mainHasSig
                          ? `<label style="display: inline-flex; align-items: center; gap: 5px; opacity: 0.55; cursor: not-allowed;" title="Thành phần này đã có ảnh chữ ký trên file PDF">
                              <input type="checkbox" class="chk-kpi-note-pos" data-note-key="${row.mainKey}" disabled>
                              <span style="font-size: 0.72rem;">Đã có chữ ký</span>
                            </label>`
                          : `<div style="display: inline-flex; align-items: center; gap: 5px;">
                              <input type="checkbox" class="chk-kpi-note-pos" data-note-key="${row.mainKey}" ${row.mainDefaultOn ? 'checked' : ''} style="accent-color: #d97706;">
                              <input type="text" class="inp-kpi-note-text" data-note-key="${row.mainKey}" value="${escapeHtml(row.mainDefaultText)}" placeholder="Note..." style="width: 90px; padding: 2px 6px; border: 1px solid #fcd34d; border-radius: 4px; background: #fff; font-size: 0.76rem;">
                            </div>`
                        }
                      </td>
                      <td style="padding: 5px 4px;">
                        <div style="display: inline-flex; align-items: center; gap: 5px;">
                          <input type="checkbox" class="chk-kpi-note-pos" data-note-key="${row.initKey}" ${row.initDefaultOn ? 'checked' : ''} style="accent-color: #d97706;">
                          <input type="text" class="inp-kpi-note-text" data-note-key="${row.initKey}" value="${escapeHtml(row.initDefaultText)}" placeholder="Note..." style="width: 90px; padding: 2px 6px; border: 1px solid #fcd34d; border-radius: 4px; background: #fff; font-size: 0.76rem;">
                        </div>
                      </td>
                    </tr>
                  `).join('')}
                </tbody>
              </table>
            </div>
          </div>

          <div id="kpi-pdf-export-progress" style="display: none; padding: 9px 12px; border-radius: 6px; background: #eff6ff; border: 1px solid #bfdbfe; color: #1d4ed8; font-size: 0.8rem; font-weight: 600;"></div>
        </div>

        <div style="padding: 12px 18px; border-top: 1px solid #e2e8f0; background: #f8fafc; display: flex; justify-content: flex-end; gap: 8px;">
          <button type="button" id="kpi-pdf-modal-cancel" class="button button-outline button-sm">Hủy</button>
          <button type="button" id="kpi-pdf-modal-confirm" class="button button-primary button-sm" style="background: #dc2626; border-color: #dc2626;">
            <i class="fa-solid fa-file-pdf"></i> Tiến hành xuất PDF
          </button>
        </div>
      </div>
    `;

    document.body.appendChild(modal);

    const closeModal = () => modal.remove();
    modal.querySelector('#kpi-pdf-modal-close')?.addEventListener('click', closeModal);
    modal.querySelector('#kpi-pdf-modal-cancel')?.addEventListener('click', closeModal);
    modal.addEventListener('click', (e) => {
      if (e.target === modal) closeModal();
    });

    const sepBox = modal.querySelector('#kpi-pdf-separate-opts');
    modal.querySelectorAll('input[name="kpi-pdf-mode"]').forEach((r) => {
      r.addEventListener('change', () => {
        const mode = modal.querySelector('input[name="kpi-pdf-mode"]:checked')?.value || 'merged';
        const isSep = mode === 'separate';
        modal.querySelectorAll('.kpi-pdf-mode-card').forEach((card) => {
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

    const noteCfgBox = modal.querySelector('#kpi-pdf-note-config-box');
    modal.querySelector('#chk-kpi-add-pdf-notes')?.addEventListener('change', (e) => {
      if (noteCfgBox) {
        noteCfgBox.style.opacity = e.target.checked ? '1' : '0.45';
        noteCfgBox.style.pointerEvents = e.target.checked ? 'auto' : 'none';
      }
    });

    const readNoteConfig = () => {
      const cfg = {};
      modal.querySelectorAll('.chk-kpi-note-pos').forEach((chk) => {
        const k = chk.getAttribute('data-note-key');
        const txt = modal.querySelector(`.inp-kpi-note-text[data-note-key="${k}"]`)?.value ?? '';
        cfg[k] = { enabled: Boolean(chk.checked), text: txt };
      });
      return cfg;
    };

    modal.querySelector('#kpi-pdf-modal-confirm')?.addEventListener('click', async () => {
      const mode = modal.querySelector('input[name="kpi-pdf-mode"]:checked')?.value || 'merged';
      const addPdfNotes = Boolean(modal.querySelector('#chk-kpi-add-pdf-notes')?.checked);
      const noteConfig = addPdfNotes ? readNoteConfig() : null;
      const confirmBtn = modal.querySelector('#kpi-pdf-modal-confirm');
      const cancelBtn = modal.querySelector('#kpi-pdf-modal-cancel');
      const progEl = modal.querySelector('#kpi-pdf-export-progress');

      if (mode === 'merged') {
        if (!addPdfNotes) {
          closeModal();
          this.exportKpiMonthPdf(ym, selectedIds);
          return;
        }
        if (confirmBtn) confirmBtn.disabled = true;
        if (cancelBtn) cancelBtn.disabled = true;
        try {
          await this.exportKpiMonthMergedWithNotes(assets, noteConfig, (done, total, label) => {
            if (progEl) {
              progEl.style.display = 'block';
              progEl.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Đang tạo file PDF tổng hợp (${done}/${total}): <strong>${escapeHtml(label)}</strong>`;
            }
          });
          closeModal();
        } catch (err) {
          console.error('Lỗi xuất PDF tổng hợp có Note:', err);
          this.showToast(`Lỗi xuất PDF: ${err.message || err}`, 'error');
          if (confirmBtn) confirmBtn.disabled = false;
          if (cancelBtn) cancelBtn.disabled = false;
        }
        return;
      }

      const includeEval = Boolean(modal.querySelector('#chk-kpi-sep-eval')?.checked);
      const includePlan = Boolean(modal.querySelector('#chk-kpi-sep-plan')?.checked);
      const includeSummary = Boolean(modal.querySelector('#chk-kpi-sep-summary')?.checked);
      if (!includeEval && !includePlan && !includeSummary) {
        this.showToast('Vui lòng chọn ít nhất 1 loại file cần xuất!', 'warning');
        return;
      }

      if (confirmBtn) confirmBtn.disabled = true;
      if (cancelBtn) cancelBtn.disabled = true;

      try {
        await this.exportKpiMonthSeparatePdfs(assets, { includeEval, includePlan, includeSummary, addPdfNotes, noteConfig }, (done, total, fileName) => {
          if (progEl) {
            progEl.style.display = 'block';
            progEl.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Đang tạo & tải file ${done}/${total}: <strong>${escapeHtml(fileName)}</strong>`;
          }
        });
        closeModal();
      } catch (err) {
        console.error('Lỗi xuất lẻ PDF KPI:', err);
        this.showToast(`Lỗi xuất lẻ PDF: ${err.message || err}`, 'error');
        if (confirmBtn) confirmBtn.disabled = false;
        if (cancelBtn) cancelBtn.disabled = false;
      }
    });
  }

  createPdfRenderHost(cssText) {
    const host = document.createElement('div');
    host.style.cssText = 'position: fixed; left: 200vw; top: 0; width: 297mm; background: #fff; pointer-events: none; z-index: -1;';
    host.innerHTML = `<style>${cssText}</style><div id="kpi-pdf-single-slot"></div>`;
    document.body.appendChild(host);
    return { host, slot: host.querySelector('#kpi-pdf-single-slot') };
  }

  async renderSingleKpiPageToPdfBlob(html2pdfLib, slot, html, noteConfig = null, collectNotes = false) {
    slot.innerHTML = html;
    const pageEl = slot.querySelector('.pdf-page') || slot;
    const notes = collectNotes ? this.collectPdfNotesFromElement(pageEl, noteConfig) : [];
    const blob = await html2pdfLib()
      .set({
        margin: 0,
        image: { type: 'jpeg', quality: 0.96 },
        html2canvas: {
          scale: 2,
          useCORS: true,
          logging: false,
          scrollX: 0,
          scrollY: 0,
        },
        jsPDF: { unit: 'mm', format: 'a4', orientation: 'landscape' },
      })
      .from(pageEl)
      .outputPdf('blob');
    return { blob, notes };
  }

  paginateEmpKpiHtmlWithDom(slot, parts) {
    const { headerBlockHtml, tableHeadHtml, bodyRows, footerSigHtml } = parts;
    const singleHtml = `
      <div class="pdf-page">
        ${headerBlockHtml}
        <table class="kpi-detail-tbl">${tableHeadHtml}<tbody>${bodyRows.join('')}</tbody></table>
        ${footerSigHtml}
      </div>
    `;
    slot.innerHTML = singleHtml;
    const fullPage = slot.querySelector('.pdf-page');
    const paperHeightPx = (fullPage.getBoundingClientRect().width * 210) / 297 || 793;
    if (fullPage.scrollHeight <= paperHeightPx - 14) {
      return [singleHtml];
    }

    slot.innerHTML = `
      <div class="pdf-page">
        ${headerBlockHtml}
        <table class="kpi-detail-tbl">${tableHeadHtml}<tbody>${bodyRows.join('')}</tbody></table>
      </div>
    `;
    const p1El = slot.querySelector('.pdf-page');
    const p1Top = p1El.getBoundingClientRect().top;
    const trs = Array.from(p1El.querySelectorAll('tbody tr'));
    const maxBottomPx = paperHeightPx - 28;
    let splitIdx = 1;
    for (let i = 0; i < trs.length; i += 1) {
      const bottom = trs[i].getBoundingClientRect().bottom - p1Top;
      if (bottom <= maxBottomPx) {
        splitIdx = i + 1;
      } else {
        break;
      }
    }
    splitIdx = Math.max(4, Math.min(bodyRows.length - 4, splitIdx));
    return [
      `<div class="pdf-page">${headerBlockHtml}<table class="kpi-detail-tbl">${tableHeadHtml}<tbody>${bodyRows.slice(0, splitIdx).join('')}</tbody></table></div>`,
      `<div class="pdf-page"><table class="kpi-detail-tbl" style="margin-top: 6px;">${tableHeadHtml}<tbody>${bodyRows.slice(splitIdx).join('')}</tbody></table>${footerSigHtml}</div>`,
    ];
  }

  async exportKpiMonthMergedWithNotes(assets, noteConfig, onProgress) {
    const html2pdfLib = await this.ensureHtml2Pdf();
    const { PDFDocument } = await this.ensurePdfLib();
    const { m, y, yy, employees, cssText, summaryPageHtml, getEmpKpiParts } = assets;

    const { host, slot } = this.createPdfRenderHost(cssText);
    const jobs = [{ label: 'Bảng tổng hợp KPI', html: summaryPageHtml }];
    employees.forEach((emp) => {
      this.paginateEmpKpiHtmlWithDom(slot, getEmpKpiParts(emp, false)).forEach((pHtml, idx) => {
        jobs.push({ label: `Đánh giá ${emp.name} (T${idx + 1})`, html: pHtml });
      });
    });
    employees.forEach((emp) => {
      this.paginateEmpKpiHtmlWithDom(slot, getEmpKpiParts(emp, true)).forEach((pHtml, idx) => {
        jobs.push({ label: `Kế hoạch ${emp.name} (T${idx + 1})`, html: pHtml });
      });
    });

    try {
      const mergedDoc = await PDFDocument.create();
      for (let i = 0; i < jobs.length; i += 1) {
        const job = jobs[i];
        onProgress?.(i + 1, jobs.length, job.label);
        const { blob, notes } = await this.renderSingleKpiPageToPdfBlob(html2pdfLib, slot, job.html, noteConfig, true);

        const srcDoc = await PDFDocument.load(await blob.arrayBuffer());
        const [copiedPage] = await mergedDoc.copyPages(srcDoc, [0]);
        const addedPage = mergedDoc.addPage(copiedPage);
        this.appendNotesToPdfPage(mergedDoc, addedPage, notes);
      }

      const outBytes = await mergedDoc.save();
      const outBlob = new Blob([outBytes], { type: 'application/pdf' });
      const fileName = `${yy}${m} Danh_gia_KPI_thang_${m}_${y}.pdf`;
      const url = URL.createObjectURL(outBlob);
      const a = document.createElement('a');
      a.href = url;
      a.download = fileName;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1500);
      this.showToast(`Đã xuất file ${fileName} (kèm Note vị trí ký & ký nháy)!`, 'success');
    } finally {
      host.remove();
    }
  }

  async exportKpiMonthSeparatePdfs(assets, opts, onProgress) {
    const html2pdfLib = await this.ensureHtml2Pdf();
    const { PDFDocument } = await this.ensurePdfLib();
    const { yy, m, nextYy, nextM, employees, cssText, summaryPageHtml, getEmpKpiParts } = assets;

    const { host, slot } = this.createPdfRenderHost(cssText);
    const jobs = [];
    if (opts.includeSummary) {
      jobs.push({
        fileName: `${yy}${m} Bảng tổng hợp KPI.pdf`,
        pagesHtml: [summaryPageHtml],
      });
    }
    employees.forEach((emp) => {
      const cleanName = String(emp.name || 'Nhan_vien').replace(/[\\/:*?"<>|]/g, '').trim();
      if (opts.includeEval) {
        jobs.push({
          fileName: `${yy}${m} ${cleanName}.pdf`,
          pagesHtml: this.paginateEmpKpiHtmlWithDom(slot, getEmpKpiParts(emp, false)),
        });
      }
      if (opts.includePlan) {
        jobs.push({
          fileName: `${nextYy}${nextM} ${cleanName}.pdf`,
          pagesHtml: this.paginateEmpKpiHtmlWithDom(slot, getEmpKpiParts(emp, true)),
        });
      }
    });

    try {
      for (let i = 0; i < jobs.length; i += 1) {
        const job = jobs[i];
        onProgress?.(i + 1, jobs.length, job.fileName);
        const outDoc = await PDFDocument.create();
        for (const pageHtml of job.pagesHtml) {
          const { blob, notes } = await this.renderSingleKpiPageToPdfBlob(html2pdfLib, slot, pageHtml, opts.noteConfig, Boolean(opts.addPdfNotes));
          const srcDoc = await PDFDocument.load(await blob.arrayBuffer());
          const [copiedPage] = await outDoc.copyPages(srcDoc, [0]);
          const addedPage = outDoc.addPage(copiedPage);
          if (opts.addPdfNotes && notes.length > 0) {
            this.appendNotesToPdfPage(outDoc, addedPage, notes);
          }
        }
        const outBytes = await outDoc.save();
        const blob = new Blob([outBytes], { type: 'application/pdf' });

        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = job.fileName;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1500);

        await new Promise((r) => setTimeout(r, 260));
      }
      this.showToast(`Đã xuất xong ${jobs.length} file PDF lẻ!`, 'success');
    } finally {
      host.remove();
    }
  }

  exportKpiMonthPdf(ym, selectedIds = null) {
    const { m, y, employees, cssText, summaryPageHtml, buildEmpKpiPageHtml } = this.buildKpiPdfAssets(ym, selectedIds);
    const evalPagesHtml = employees.map((emp) => buildEmpKpiPageHtml(emp, false, true)).join('');
    const planPagesHtml = employees.map((emp) => buildEmpKpiPageHtml(emp, true, true)).join('');

    const html = `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8">
  <title>Danh_gia_KPI_thang_${m}_${y}</title>
  <style>${cssText}</style>
</head>
<body>
  ${summaryPageHtml}
  ${evalPagesHtml}
  ${planPagesHtml}
  <script>
    window.onload = function () {
      setTimeout(function () { window.print(); }, 300);
    };
  <\/script>
</body>
</html>`;

    const win = window.open('', '_blank', 'width=1050,height=850');
    if (!win) {
      alert('Trình duyệt đang chặn cửa sổ bật lên (pop-up). Vui lòng cho phép pop-up để xuất PDF.');
      return;
    }
    win.document.open();
    win.document.write(html);
    win.document.close();
  }

  downloadBlob(buf, fileName) {
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    this.showToast(`Đã xuất file ${fileName}`, 'success');
  }

  // ==================== TAB 4: THIẾT LẬP & DỮ LIỆU ĐẦU VÀO ====================
  renderSetupTab(container) {
    const s = this.data.settings;
    const sig = s.signers || {};
    const empYm = this.selectedSetupEmpMonth || currentMonthIso();
    const [empYear, empMon] = empYm.split('-');
    const employees = this.getEmployeesForMonth(empYm, { activeOnly: false });
    const configuredMonths = Object.keys(this.data.employeesByMonth || {}).sort().reverse();
    const isCustomMonth = Array.isArray(this.data.employeesByMonth?.[empYm]);

    const sigBlock = (keyPrefix, title, roleVal, nameVal, sigVal) => `
      <div class="office-card" style="padding: 12px;">
        <div style="font-weight: 700; font-size: 0.85rem; margin-bottom: 8px;">${title}</div>
        <div class="office-field-group" style="margin-bottom: 8px;">
          <label>Chức danh hiển thị trên phiếu</label>
          <input type="text" data-sig-field="${keyPrefix}Role" value="${escapeHtml(roleVal || '')}">
        </div>
        <div class="office-field-group" style="margin-bottom: 8px;">
          <label>Họ và tên người ký</label>
          <input type="text" data-sig-field="${keyPrefix}Name" value="${escapeHtml(nameVal || '')}">
        </div>
        <div class="sig-preview-box" style="margin-bottom: 8px;">
          ${sigVal ? `<img src="${sigVal}" style="max-height:${Math.round(54 * this.getSignerSigScale(keyPrefix) / 100)}px; max-width:${Math.round(160 * this.getSignerSigScale(keyPrefix) / 100)}px; object-fit:contain;" alt="Chữ ký">` : '<span style="font-size: 0.75rem; color: var(--text-muted);">Chưa có ảnh chữ ký</span>'}
        </div>
        ${sigVal ? `
          <div style="display: flex; align-items: center; gap: 6px; margin-bottom: 8px; font-size: 0.75rem;">
            <span style="color: var(--text-muted); white-space: nowrap;">Cỡ: <strong id="lbl-sig-scale-${keyPrefix}">${this.getSignerSigScale(keyPrefix)}%</strong></span>
            <input type="range" min="50" max="150" step="5" class="inp-sig-scale" data-sig-key="${keyPrefix}" value="${this.getSignerSigScale(keyPrefix)}" style="flex: 1; accent-color: #2563eb;">
            <button type="button" class="button button-outline button-sm btn-trim-sig" data-sig-key="${keyPrefix}" title="Tự động cắt viền trắng thừa quanh chữ ký" style="padding: 2px 7px; font-size: 0.72rem;">
              <i class="fa-solid fa-crop-simple"></i> Cắt viền
            </button>
          </div>
        ` : ''}
        <div style="display: flex; gap: 6px;">
          <input type="file" id="inp-sig-file-${keyPrefix}" accept="image/png,image/jpeg,image/jpg" style="display: none;">
          <button type="button" class="button button-outline button-sm btn-upload-sig" data-sig-key="${keyPrefix}" style="flex: 1;">
            <i class="fa-solid fa-signature"></i> Tải ảnh chữ ký
          </button>
          ${sigVal ? `
            <button type="button" class="button button-outline button-sm btn-clear-sig" data-sig-key="${keyPrefix}" style="color: var(--danger); border-color: #fecaca;">
              <i class="fa-solid fa-trash"></i>
            </button>
          ` : ''}
        </div>
      </div>
    `;

    container.innerHTML = `
      <div class="office-card" style="margin-bottom: 12px;">
        <h3 style="margin: 0 0 12px 0; font-size: 0.96rem;"><i class="fa-solid fa-building" style="color: var(--primary);"></i> Thông tin Dự án & Chấm ăn ca</h3>
        <div class="office-grid-2">
          <div class="office-field-group">
            <label>Tên Công ty</label>
            <input type="text" id="inp-off-company" value="${escapeHtml(s.companyName || '')}">
          </div>
          <div class="office-field-group">
            <label>Tên Dự án / Ban ĐHDA</label>
            <input type="text" id="inp-off-project" value="${escapeHtml(s.projectName || '')}">
          </div>
          <div class="office-field-group">
            <label>Địa điểm</label>
            <input type="text" id="inp-off-location" value="${escapeHtml(s.location || '')}">
          </div>
          <div class="office-field-group">
            <label>Đơn giá tiền ăn ca (VNĐ/ngày)</label>
            <input type="number" id="inp-off-meal-price" value="${Number(s.mealPrice || 50000)}">
          </div>
        </div>
      </div>

      <div class="office-card" style="margin-bottom: 12px;" id="off-kpi-settings-card">
        <div class="office-toolbar" style="margin-bottom: 10px;">
          <h3 style="margin: 0; font-size: 0.96rem;"><i class="fa-solid fa-award" style="color: var(--primary);"></i> Cài đặt Xếp loại KPI &amp; Đánh giá KPI</h3>
          <button type="button" id="btn-kpi-reset-settings" class="button button-outline button-sm" title="Khôi phục thang xếp loại & điểm tối đa mặc định theo quy chuẩn công ty">
            <i class="fa-solid fa-rotate-left"></i> Khôi phục mặc định
          </button>
        </div>
        <div class="office-grid-2" style="gap: 16px;">
          <div>
            <div style="font-weight: 700; font-size: 0.84rem; margin-bottom: 6px;">1. Thang xếp loại KPI (AA, A, B, C, D)</div>
            <div class="att-table-wrap">
              <table class="kpi-table">
                <thead>
                  <tr>
                    <th style="width: 76px;">Xếp loại</th>
                    <th style="width: 110px;">Điểm từ (≥)</th>
                    <th>Ghi chú / Mức hoàn thành</th>
                  </tr>
                </thead>
                <tbody>
                  ${(Array.isArray(s.kpiGradingScale) && s.kpiGradingScale.length ? s.kpiGradingScale : DEFAULT_KPI_GRADING_SCALE).map((g, gi) => `
                    <tr>
                      <td><input type="text" class="kpi-input-inline" data-grade-idx="${gi}" data-grade-field="label" value="${escapeHtml(g.label)}" style="text-align: center; font-weight: 800;"></td>
                      <td><input type="number" step="0.5" min="0" max="100" class="kpi-input-inline kpi-input-num" data-grade-idx="${gi}" data-grade-field="minScore" value="${Number(g.minScore ?? 0)}"></td>
                      <td><input type="text" class="kpi-input-inline" data-grade-idx="${gi}" data-grade-field="desc" value="${escapeHtml(g.desc || '')}"></td>
                    </tr>
                  `).join('')}
                </tbody>
              </table>
            </div>
          </div>

          <div>
            <div style="font-weight: 700; font-size: 0.84rem; margin-bottom: 6px;">2. Cơ cấu điểm đánh giá KPI (Tổng: ${(Number(s.kpiEvalConfig?.qtyMax ?? 35) + Number(s.kpiEvalConfig?.qualMax ?? 35) + Number(s.kpiEvalConfig?.timeMax ?? 10) + Number(s.kpiEvalConfig?.ruleMax ?? 10) + Number(s.kpiEvalConfig?.coopMax ?? 10))} điểm)</div>
            <div class="office-grid-2" style="gap: 8px;">
              <div class="office-field-group">
                <label>Khối lượng công việc (tối đa)</label>
                <input type="number" min="0" max="100" data-kpi-cfg="qtyMax" value="${Number(s.kpiEvalConfig?.qtyMax ?? 35)}">
              </div>
              <div class="office-field-group">
                <label>Chất lượng công việc (tối đa)</label>
                <input type="number" min="0" max="100" data-kpi-cfg="qualMax" value="${Number(s.kpiEvalConfig?.qualMax ?? 35)}">
              </div>
              <div class="office-field-group">
                <label>Thời gian hoàn thành (tối đa)</label>
                <input type="number" min="0" max="100" data-kpi-cfg="timeMax" value="${Number(s.kpiEvalConfig?.timeMax ?? 10)}">
              </div>
              <div class="office-field-group">
                <label>Tuân thủ nội quy (tối đa)</label>
                <input type="number" min="0" max="100" data-kpi-cfg="ruleMax" value="${Number(s.kpiEvalConfig?.ruleMax ?? 10)}">
              </div>
              <div class="office-field-group">
                <label>Tính hợp tác (tối đa)</label>
                <input type="number" min="0" max="100" data-kpi-cfg="coopMax" value="${Number(s.kpiEvalConfig?.coopMax ?? 10)}">
              </div>
              <div class="office-field-group" style="display:flex; align-items:flex-end; padding-bottom: 6px;">
                <label style="display:flex; align-items:center; gap:6px; cursor:pointer; font-weight:600;">
                  <input type="checkbox" id="chk-kpi-skip-director-grade" ${s.kpiEvalConfig?.skipGradeForDirector ? 'checked' : ''}>
                  Không xếp loại Trưởng ban ĐHDA
                </label>
              </div>
            </div>
          </div>
        </div>
      </div>

      <div class="office-card" style="margin-bottom: 12px;">
        <h3 style="margin: 0 0 12px 0; font-size: 0.96rem;"><i class="fa-solid fa-pen-nib" style="color: var(--primary);"></i> Người lập & Ảnh chữ ký (nhúng trực tiếp khi xuất Excel)</h3>
        <div class="office-grid-3">
          ${sigBlock('preparer', '1. Người chấm công / Người lập', sig.preparerRole, sig.preparerName, sig.preparerSig)}
          ${sigBlock('director', '2. Trưởng BĐH Dự Án', sig.directorRole, sig.directorName, sig.directorSig)}
          ${sigBlock('hr', '3. Phòng Nhân sự & QHCC', sig.hrRole, sig.hrName, sig.hrSig)}
        </div>
      </div>

      <div class="office-card">
        <div class="office-toolbar">
          <div>
            <h3 style="margin: 0; font-size: 0.96rem;"><i class="fa-solid fa-users" style="color: var(--primary);"></i> Danh sách Nhân sự — Tháng ${empMon}/${empYear} (${employees.length} người)</h3>
            <div style="font-size: 0.76rem; color: var(--text-muted); margin-top: 2px;">
              ${isCustomMonth ? 'Đang dùng danh sách riêng của tháng này.' : 'Đang kế thừa danh sách mặc định / tháng trước (chỉnh sửa sẽ tự lưu riêng cho tháng này).'}
            </div>
          </div>
          <div class="office-toolbar-group">
            <label style="font-size: 0.78rem; font-weight: 600;">Tháng/Năm:</label>
            ${this.renderMonthPickerHtml('setup-emp-month-picker', empYm, configuredMonths)}
            <button type="button" id="btn-off-copy-prev-emp" class="button button-outline button-sm" title="Sao chép danh sách nhân sự từ tháng gần nhất trước đó">
              <i class="fa-solid fa-copy"></i> Sao chép tháng trước
            </button>
            <button type="button" id="btn-off-add-emp" class="button button-primary button-sm">
              <i class="fa-solid fa-plus"></i> Thêm nhân viên
            </button>
          </div>
        </div>

        ${configuredMonths.length > 0 ? `
          <div class="office-history-pills">
            <span style="font-size: 0.76rem; color: var(--text-muted); font-weight: 600;"><i class="fa-solid fa-calendar-days"></i> Các tháng đã lưu riêng:</span>
            ${configuredMonths.map((m) => `
              <button type="button" class="office-history-pill ${m === empYm ? 'active' : ''}" data-setup-emp-month="${m}">
                Tháng ${m.split('-')[1]}/${m.split('-')[0]} (${(this.data.employeesByMonth[m] || []).length})
              </button>
            `).join('')}
          </div>
        ` : ''}

        <div class="att-table-wrap">
          <table class="kpi-table">
            <thead>
              <tr>
                <th style="width: 44px;">STT</th>
                <th style="width: 90px;">Mã NV</th>
                <th>Họ và tên</th>
                <th>Chức danh</th>
                <th>Số TK ngân hàng</th>
                <th style="width: 110px;">Ngân hàng</th>
                <th style="width: 140px;">Chữ ký</th>
                <th style="width: 82px;">Chấm công</th>
                <th style="width: 82px;">Hoạt động</th>
                <th style="width: 64px;">Xóa</th>
              </tr>
            </thead>
            <tbody>
              ${employees.map((emp, idx) => {
                const empSig = this.getEmployeeSignature(emp);
                return `
                <tr>
                  <td style="text-align: center;">${idx + 1}</td>
                  <td><input type="text" class="kpi-input-inline" data-emp-idx="${idx}" data-emp-field="empCode" value="${escapeHtml(emp.empCode || '')}" placeholder="Mã NV..."></td>
                  <td><input type="text" class="kpi-input-inline" data-emp-idx="${idx}" data-emp-field="name" value="${escapeHtml(emp.name)}"></td>
                  <td><input type="text" class="kpi-input-inline" data-emp-idx="${idx}" data-emp-field="role" value="${escapeHtml(emp.role || '')}"></td>
                  <td><input type="text" class="kpi-input-inline" data-emp-idx="${idx}" data-emp-field="bankAccount" value="${escapeHtml(emp.bankAccount || '')}"></td>
                  <td><input type="text" class="kpi-input-inline" data-emp-idx="${idx}" data-emp-field="bankName" value="${escapeHtml(emp.bankName || '')}"></td>
                  <td style="text-align: center;">
                    <div style="display:flex; align-items:center; justify-content:center; gap:4px;">
                      <input type="file" id="inp-emp-sig-${idx}" accept="image/png,image/jpeg,image/jpg" style="display:none;" data-emp-sig-file="${idx}">
                      ${empSig
                        ? `<img src="${empSig}" alt="Chữ ký" style="max-height:26px; max-width:68px; object-fit:contain; border:1px solid var(--border-color); border-radius:4px; background:#fff; padding:1px;">
                           <button type="button" class="button button-outline button-sm btn-emp-sig-trim" data-emp-idx="${idx}" title="Cắt viền trắng thừa quanh chữ ký" style="padding:2px 5px; font-size:0.7rem;"><i class="fa-solid fa-crop-simple"></i></button>
                           <input type="number" min="50" max="150" step="5" class="kpi-input-inline kpi-input-num inp-emp-sig-scale" data-emp-idx="${idx}" value="${this.getEmployeeSigScale(emp)}" title="Tỷ lệ kích thước chữ ký khi xuất PDF (%)" style="width:44px; padding:2px 3px; text-align:center; font-size:0.72rem;">%
                           <button type="button" class="button button-outline button-sm btn-emp-sig-upload" data-emp-idx="${idx}" title="Đổi ảnh chữ ký" style="padding:2px 6px;"><i class="fa-solid fa-pen"></i></button>
                           <button type="button" class="button button-outline button-sm btn-emp-sig-clear" data-emp-idx="${idx}" title="Xóa chữ ký" style="color:var(--danger); border-color:#fecaca; padding:2px 6px;"><i class="fa-solid fa-xmark"></i></button>`
                        : `<button type="button" class="button button-outline button-sm btn-emp-sig-upload" data-emp-idx="${idx}" style="font-size:0.72rem; padding:2px 7px;"><i class="fa-solid fa-signature"></i> Tải</button>`
                      }
                    </div>
                  </td>
                  <td style="text-align: center;">
                    <input type="checkbox" data-emp-idx="${idx}" data-emp-field="includeAttendance" ${emp.includeAttendance !== false ? 'checked' : ''}>
                  </td>
                  <td style="text-align: center;">
                    <input type="checkbox" data-emp-idx="${idx}" data-emp-field="active" ${emp.active !== false ? 'checked' : ''}>
                  </td>
                  <td style="text-align: center;">
                    <button type="button" class="button button-outline button-sm btn-del-emp" data-emp-idx="${idx}" style="color: var(--danger); border-color: #fecaca; padding: 2px 7px;">
                      <i class="fa-solid fa-trash"></i>
                    </button>
                  </td>
                </tr>
              `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    const bindSetting = (id, key, isNum = false) => {
      container.querySelector(id)?.addEventListener('change', (e) => {
        s[key] = isNum ? Number(e.target.value) || 0 : e.target.value;
        this.saveLocal();
        this.showToast('Đã lưu thiết lập văn phòng', 'success');
      });
    };
    bindSetting('#inp-off-company', 'companyName');
    bindSetting('#inp-off-project', 'projectName');
    bindSetting('#inp-off-location', 'location');
    bindSetting('#inp-off-meal-price', 'mealPrice', true);
    bindSetting('#inp-off-meal-note', 'mealNote');

    container.querySelectorAll('[data-grade-idx]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const gi = Number(inp.getAttribute('data-grade-idx'));
        const field = inp.getAttribute('data-grade-field');
        if (!Array.isArray(s.kpiGradingScale)) {
          s.kpiGradingScale = DEFAULT_KPI_GRADING_SCALE.map((g) => ({ ...g }));
        }
        const row = s.kpiGradingScale[gi];
        if (!row) return;
        row[field] = field === 'minScore' ? Number(e.target.value) || 0 : e.target.value;
        this.saveLocal();
        this.showToast('Đã lưu thang xếp loại KPI!', 'success');
      });
    });

    container.querySelectorAll('[data-kpi-cfg]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const field = inp.getAttribute('data-kpi-cfg');
        if (!s.kpiEvalConfig || typeof s.kpiEvalConfig !== 'object') {
          s.kpiEvalConfig = { ...DEFAULT_KPI_EVAL_CONFIG };
        }
        s.kpiEvalConfig[field] = Number(e.target.value) || 0;
        this.saveLocal();
        this.renderSetupTab(container);
        this.showToast('Đã lưu cơ cấu điểm đánh giá KPI!', 'success');
      });
    });

    container.querySelector('#chk-kpi-skip-director-grade')?.addEventListener('change', (e) => {
      if (!s.kpiEvalConfig || typeof s.kpiEvalConfig !== 'object') {
        s.kpiEvalConfig = { ...DEFAULT_KPI_EVAL_CONFIG };
      }
      s.kpiEvalConfig.skipGradeForDirector = Boolean(e.target.checked);
      this.saveLocal();
      this.showToast('Đã cập nhật quy tắc xếp loại Trưởng ban ĐHDA!', 'success');
    });

    container.querySelector('#btn-kpi-reset-settings')?.addEventListener('click', () => {
      s.kpiGradingScale = DEFAULT_KPI_GRADING_SCALE.map((g) => ({ ...g }));
      s.kpiEvalConfig = { ...DEFAULT_KPI_EVAL_CONFIG };
      this.saveLocal();
      this.renderSetupTab(container);
      this.showToast('Đã khôi phục thang xếp loại & đánh giá KPI mặc định (AA/A/B/C/D)!', 'success');
    });

    container.querySelectorAll('[data-sig-field]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const f = inp.getAttribute('data-sig-field');
        s.signers[f] = e.target.value;
        this.saveLocal();
        this.showToast('Đã lưu thông tin người ký', 'success');
      });
    });

    container.querySelectorAll('.btn-upload-sig').forEach((btn) => {
      btn.addEventListener('click', () => {
        const key = btn.getAttribute('data-sig-key');
        container.querySelector(`#inp-sig-file-${key}`)?.click();
      });
    });

    container.querySelectorAll('input[id^="inp-sig-file-"]').forEach((inp) => {
      inp.addEventListener('change', async (e) => {
        const file = e.target.files?.[0];
        if (!file) return;
        const key = inp.id.replace('inp-sig-file-', '');
        const reader = new FileReader();
        reader.onload = async () => {
          s.signers[`${key}Sig`] = await this.trimSignatureImageDataUrl(reader.result);
          this.saveLocal();
          this.renderSetupTab(container);
          this.showToast('Đã tải ảnh chữ ký, tự động cắt viền & lưu đồng bộ!', 'success');
        };
        reader.readAsDataURL(file);
      });
    });

    container.querySelectorAll('.inp-sig-scale').forEach((rng) => {
      rng.addEventListener('input', (e) => {
        const key = rng.getAttribute('data-sig-key');
        const val = Math.max(50, Math.min(150, Number(e.target.value) || 100));
        s.signers[`${key}SigScale`] = val;
        const lbl = container.querySelector(`#lbl-sig-scale-${key}`);
        if (lbl) lbl.textContent = `${val}%`;
        const img = rng.closest('.office-card')?.querySelector('.sig-preview-box img');
        if (img) {
          img.style.maxHeight = `${Math.round(54 * val / 100)}px`;
          img.style.maxWidth = `${Math.round(160 * val / 100)}px`;
        }
      });
      rng.addEventListener('change', () => {
        this.saveLocal();
      });
    });

    container.querySelectorAll('.btn-trim-sig').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const key = btn.getAttribute('data-sig-key');
        if (!s.signers[`${key}Sig`]) return;
        s.signers[`${key}Sig`] = await this.trimSignatureImageDataUrl(s.signers[`${key}Sig`]);
        this.saveLocal();
        this.renderSetupTab(container);
        this.showToast('Đã cắt viền trắng thừa của chữ ký!', 'success');
      });
    });

    container.querySelectorAll('.btn-clear-sig').forEach((btn) => {
      btn.addEventListener('click', () => {
        const key = btn.getAttribute('data-sig-key');
        s.signers[`${key}Sig`] = '';
        this.saveLocal();
        this.renderSetupTab(container);
      });
    });

    this.bindMonthPickerEvents(container, 'setup-emp-month-picker', configuredMonths, (newYm) => {
      this.selectedSetupEmpMonth = newYm;
      this.renderSetupTab(container);
    });

    container.querySelectorAll('[data-setup-emp-month]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.selectedSetupEmpMonth = btn.getAttribute('data-setup-emp-month');
        this.renderSetupTab(container);
      });
    });

    container.querySelector('#btn-off-copy-prev-emp')?.addEventListener('click', () => {
      const map = this.data.employeesByMonth || (this.data.employeesByMonth = {});
      const prevKeys = Object.keys(map).filter((k) => k < empYm && Array.isArray(map[k]) && map[k].length > 0).sort();
      const sourceList = prevKeys.length > 0 ? map[prevKeys[prevKeys.length - 1]] : (this.data.employees || []);
      map[empYm] = this.cloneEmployeesList(sourceList);
      this.saveLocal();
      this.renderSetupTab(container);
      this.showToast(`Đã sao chép ${map[empYm].length} nhân sự sang tháng ${empMon}/${empYear}!`, 'success');
    });

    container.querySelectorAll('[data-emp-idx]').forEach((el) => {
      el.addEventListener('change', (e) => {
        const idx = Number(el.getAttribute('data-emp-idx'));
        const field = el.getAttribute('data-emp-field');
        const monthList = this.ensureMonthEmployeesWritable(empYm);
        const emp = monthList[idx];
        if (!emp) return;
        emp[field] = el.type === 'checkbox' ? Boolean(e.target.checked) : e.target.value;
        this.saveLocal();
      });
    });

    const syncEmpSigAcrossMonths = (empId, dataUrl) => {
      if (!this.data.empSignatures || typeof this.data.empSignatures !== 'object') {
        this.data.empSignatures = {};
      }
      this.data.empSignatures[empId] = dataUrl;
      (this.data.employees || []).forEach((e) => {
        if (e.id === empId) e.signature = dataUrl;
      });
      Object.values(this.data.employeesByMonth || {}).forEach((list) => {
        if (Array.isArray(list)) {
          list.forEach((e) => {
            if (e.id === empId) e.signature = dataUrl;
          });
        }
      });
    };

    container.querySelectorAll('.btn-emp-sig-upload').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = btn.getAttribute('data-emp-idx');
        container.querySelector(`#inp-emp-sig-${idx}`)?.click();
      });
    });

    container.querySelectorAll('[data-emp-sig-file]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const file = e.target.files?.[0];
        if (!file) return;
        const idx = Number(inp.getAttribute('data-emp-sig-file'));
        const monthList = this.ensureMonthEmployeesWritable(empYm);
        const emp = monthList[idx];
        if (!emp) return;
        const reader = new FileReader();
        reader.onload = async () => {
          const trimmed = await this.trimSignatureImageDataUrl(reader.result);
          syncEmpSigAcrossMonths(emp.id, trimmed);
          this.saveLocal();
          this.renderSetupTab(container);
          this.showToast(`Đã lưu chữ ký cho ${emp.name} (đã cắt viền thừa)!`, 'success');
        };
        reader.readAsDataURL(file);
      });
    });

    container.querySelectorAll('.btn-emp-sig-trim').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const idx = Number(btn.getAttribute('data-emp-idx'));
        const monthList = this.ensureMonthEmployeesWritable(empYm);
        const emp = monthList[idx];
        if (!emp) return;
        const curSig = this.getEmployeeSignature(emp);
        if (!curSig) return;
        const trimmed = await this.trimSignatureImageDataUrl(curSig);
        syncEmpSigAcrossMonths(emp.id, trimmed);
        this.saveLocal();
        this.renderSetupTab(container);
        this.showToast(`Đã cắt viền trắng chữ ký cho ${emp.name}!`, 'success');
      });
    });

    container.querySelectorAll('.inp-emp-sig-scale').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const idx = Number(inp.getAttribute('data-emp-idx'));
        const monthList = this.ensureMonthEmployeesWritable(empYm);
        const emp = monthList[idx];
        if (!emp) return;
        const val = Math.max(50, Math.min(150, Number(e.target.value) || 100));
        if (!this.data.empSigScales || typeof this.data.empSigScales !== 'object') {
          this.data.empSigScales = {};
        }
        this.data.empSigScales[emp.id] = val;
        emp.sigScale = val;
        (this.data.employees || []).forEach((x) => { if (x.id === emp.id) x.sigScale = val; });
        Object.values(this.data.employeesByMonth || {}).forEach((list) => {
          if (Array.isArray(list)) list.forEach((x) => { if (x.id === emp.id) x.sigScale = val; });
        });
        this.saveLocal();
      });
    });

    container.querySelectorAll('.btn-emp-sig-clear').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-emp-idx'));
        const monthList = this.ensureMonthEmployeesWritable(empYm);
        const emp = monthList[idx];
        if (!emp) return;
        syncEmpSigAcrossMonths(emp.id, '');
        this.saveLocal();
        this.renderSetupTab(container);
        this.showToast(`Đã xóa chữ ký của ${emp.name}.`, 'info');
      });
    });

    container.querySelector('#btn-off-add-emp')?.addEventListener('click', () => {
      const monthList = this.ensureMonthEmployeesWritable(empYm);
      monthList.push({
        id: `EMP-${Date.now()}`,
        name: 'Nhân viên mới',
        role: 'Kỹ sư hiện trường',
        bankAccount: '',
        bankName: 'BIDV',
        includeAttendance: true,
        active: true,
        kpiTasks: DEFAULT_KPI_TASKS.map((t) => ({ ...t })),
      });
      this.saveLocal();
      this.renderSetupTab(container);
    });

    container.querySelectorAll('.btn-del-emp').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-emp-idx'));
        const monthList = this.ensureMonthEmployeesWritable(empYm);
        const emp = monthList[idx];
        if (!emp || !confirm(`Xóa nhân viên "${emp.name}" khỏi danh sách tháng ${empMon}/${empYear}?`)) return;
        monthList.splice(idx, 1);
        this.saveLocal();
        this.renderSetupTab(container);
      });
    });
  }
}

export const officeManager = new OfficeManager();
window.officeManager = officeManager;
