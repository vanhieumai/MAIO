/**
 * MAIO — Phân hệ Quản lý Chất lượng (QA/QC)
 * Chức năng:
 *  - 01. Nghiệm thu & Checklist
 *  - 02. Vật liệu & Thí nghiệm
 *  - 03. NCR & Khắc phục
 *  - 04. Cài đặt Dự án (lấy thông tin từ Quản lý Dự án: tên dự án, địa điểm, CĐT, TVGS, tổng thầu, các nhà thầu...)
 *  - Tự động lưu LocalStorage theo tài khoản & đồng bộ lên MAIO_Data/05_QuanLy_ChatLuong/qaqc_data.json
 */

import { db } from '../../core/db.js?v=5.4';
import { gdrive } from '../../core/gdrive.js?v=7.0';
import {
  compressEvidenceImage,
  parseChecklistTextOrHtml,
  parseChecklistExcelFile,
  exportChecklistToWord,
  exportChecklistToExcel,
  exportChecklistToPdf,
} from './checklist-io.js?v=1.0';
import {
  DEFAULT_ROLE_MATRIX,
  DEFAULT_SHARED_WORKS,
  HSCL_SIDEBAR_GROUPS,
} from './hscl-defaults.js?v=1.0';
import {
  renderHsclShell,
  renderHsclOverview,
  renderHsclSettings,
  openSummaryReportModal,
  openGlobalSearchModal,
  openRoleModulesPicker,
} from './hscl-views.js?v=1.2';
import {
  renderMyTasks,
  bindMyTasks,
  renderSubmissions,
  bindSubmissions,
  renderMaterials,
  bindMaterials,
  renderAcceptance,
  bindAcceptance,
  renderMinutesIndex,
  bindMinutesIndex,
  renderTests,
  bindTests,
  renderNcr,
  bindNcr,
} from './hscl-quality.js?v=1.0';
import {
  renderSchedule,
  bindSchedule,
  renderDrawings,
  bindDrawings,
  renderSiteTeam,
  bindSiteTeam,
  renderDailyLog,
  bindDailyLog,
  renderStandards,
  bindStandards,
  renderTemplates,
  bindTemplates,
  renderAuditLog,
  bindAuditLog,
} from './hscl-construction.js?v=1.0';

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function normalizeSignersList(list) {
  if (!Array.isArray(list)) return [];
  return list.map((s) => ({
    name: String(s?.name || ''),
    title: String(s?.title || ''),
  }));
}

function compressLogoFile(file, maxW = 240, maxH = 120) {
  return new Promise((resolve, reject) => {
    if (!file) return reject(new Error('Chưa chọn tệp ảnh'));
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        let w = img.width || maxW;
        let h = img.height || maxH;
        const ratio = Math.min(maxW / w, maxH / h, 1);
        w = Math.max(1, Math.round(w * ratio));
        h = Math.max(1, Math.round(h * ratio));
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, w, h);
        ctx.drawImage(img, 0, 0, w, h);
        resolve(canvas.toDataURL('image/png'));
      };
      img.onerror = () => reject(new Error('Không thể đọc tệp ảnh logo'));
      img.src = reader.result;
    };
    reader.onerror = () => reject(new Error('Lỗi đọc file ảnh'));
    reader.readAsDataURL(file);
  });
}

function createEmptyProjectConfig() {
  return {
    sourceProjectId: '',
    projectCode: '',
    projectName: '',
    projectScope: '',
    location: '',
    startDate: '',
    endDate: '',
    investor: '',
    investorLogo: '',
    investorSigners: [],
    supervisionConsultant: '',
    tvgsLogo: '',
    tvgsSigners: [],
    generalContractor: '',
    generalContractorLogo: '',
    generalContractorSigners: [],
    managementBoard: '',
    qaqcLead: '',
    contractors: [],
    updatedAt: '',
  };
}

export class QaqcManager {
  constructor() {
    this.isInitialized = false;
    this.activeTab = 'overview'; // overview | my-tasks | submissions | materials | acceptance | ... | settings
    this.settingsSubTab = 'project'; // project | print | areas | shared | permissions | backup
    this.sidebarCollapsed = false;
    this.sharedWorkSearch = '';
    this.data = this.createDefaultData();
    this.cpmsProjects = [];
    this.cpmsContractsSummary = [];
    this.draftConfig = null;
    this._autoSyncTimer = null;
  }

  createDefaultData() {
    return {
      updatedAt: '',
      activeProjectId: '',
      projectSettings: createEmptyProjectConfig(),
      projectsById: {},
      activeChecklistId: '',
      checklists: [],
      areas: [],
      printSettings: {
        companyHeader: '',
        subHeader: '',
        cityName: 'Hà Nội',
        docPrefix: 'BBNT-',
        preparerName: '',
        tvgsName: '',
        directorName: '',
        showLogos: true,
      },
      sharedWorks: JSON.parse(JSON.stringify(DEFAULT_SHARED_WORKS)),
      permissions: JSON.parse(JSON.stringify(DEFAULT_ROLE_MATRIX)),
      accessUsers: [],
      submissions: [],
      materials: [],
      acceptances: [],
      tests: [],
      ncrs: [],
      scheduleTasks: [],
      drawings: [],
      staff: [],
      dailyLogs: [],
      standards: [],
      templates: [],
      auditLogs: [],
      lastBackupAt: '',
    };
  }

  getActiveProjectConfig() {
    return this.normalizeProjectConfig(this.data?.projectSettings);
  }

  addAuditLog(action, detail = '') {
    if (!this.data) return;
    if (!Array.isArray(this.data.auditLogs)) this.data.auditLogs = [];
    this.data.auditLogs.unshift({
      at: new Date().toISOString().slice(0, 10),
      action,
      detail,
    });
    if (this.data.auditLogs.length > 80) this.data.auditLogs.length = 80;
  }

  getStorageKeys() {
    const email = (gdrive?.currentUser?.email || 'local').toLowerCase().replace(/[^a-z0-9]/g, '_');
    return {
      data: `maio_qaqc_data_${email}`,
      pendingSync: `maio_qaqc_pending_sync_${email}`,
    };
  }

  normalizeProjectConfig(raw) {
    const def = createEmptyProjectConfig();
    if (!raw || typeof raw !== 'object') return def;
    return {
      ...def,
      ...raw,
      investorLogo: String(raw.investorLogo || ''),
      tvgsLogo: String(raw.tvgsLogo || ''),
      generalContractorLogo: String(raw.generalContractorLogo || ''),
      investorSigners: normalizeSignersList(raw.investorSigners),
      tvgsSigners: normalizeSignersList(raw.tvgsSigners),
      generalContractorSigners: normalizeSignersList(raw.generalContractorSigners),
      contractors: Array.isArray(raw.contractors)
        ? raw.contractors.map((c, idx) => ({
            id: c.id || `CTR-${Date.now()}-${idx}`,
            name: String(c.name || ''),
            contractNo: String(c.contractNo || ''),
            scope: String(c.scope || ''),
            logo: String(c.logo || ''),
            signers: normalizeSignersList(c.signers),
          }))
        : [],
    };
  }

  normalizeData(raw) {
    const def = this.createDefaultData();
    if (!raw || typeof raw !== 'object') return def;
    const projectsById = {};
    if (raw.projectsById && typeof raw.projectsById === 'object') {
      Object.entries(raw.projectsById).forEach(([k, v]) => {
        projectsById[k] = this.normalizeProjectConfig(v);
      });
    }
    return {
      ...def,
      updatedAt: raw.updatedAt || '',
      activeProjectId: raw.activeProjectId || '',
      projectSettings: this.normalizeProjectConfig(raw.projectSettings),
      projectsById,
      activeChecklistId: raw.activeChecklistId || '',
      checklists: Array.isArray(raw.checklists) ? raw.checklists : [],
      areas: Array.isArray(raw.areas) ? raw.areas : [],
      printSettings: { ...def.printSettings, ...(raw.printSettings || {}) },
      sharedWorks: Array.isArray(raw.sharedWorks) && raw.sharedWorks.length ? raw.sharedWorks : def.sharedWorks,
      permissions: Array.isArray(raw.permissions) && raw.permissions.length ? raw.permissions : def.permissions,
      accessUsers: Array.isArray(raw.accessUsers) ? raw.accessUsers : [],
      submissions: Array.isArray(raw.submissions) ? raw.submissions : [],
      materials: Array.isArray(raw.materials) ? raw.materials : [],
      acceptances: Array.isArray(raw.acceptances) ? raw.acceptances : [],
      tests: Array.isArray(raw.tests) ? raw.tests : [],
      ncrs: Array.isArray(raw.ncrs) ? raw.ncrs : [],
      scheduleTasks: Array.isArray(raw.scheduleTasks) ? raw.scheduleTasks : [],
      drawings: Array.isArray(raw.drawings) ? raw.drawings : [],
      staff: Array.isArray(raw.staff) ? raw.staff : [],
      dailyLogs: Array.isArray(raw.dailyLogs) ? raw.dailyLogs : [],
      standards: Array.isArray(raw.standards) ? raw.standards : [],
      templates: Array.isArray(raw.templates) ? raw.templates : [],
      auditLogs: Array.isArray(raw.auditLogs) ? raw.auditLogs : [],
      lastBackupAt: raw.lastBackupAt || '',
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
    this.draftConfig = this.normalizeProjectConfig(this.data.projectSettings);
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
      console.warn('QA/QC saveLocal error:', err);
    }
    if (!skipAutoSync) this.scheduleAutoDriveSync();
  }

  scheduleAutoDriveSync() {
    if (!gdrive || !gdrive.currentUser || gdrive.currentUser.isOffline) return;
    clearTimeout(this._autoSyncTimer);
    this._autoSyncTimer = setTimeout(() => {
      this.syncToDrive({ silent: true }).catch((e) => console.warn('QA/QC auto sync warning:', e));
    }, 1200);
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
      const folderId = await gdrive.ensureFolderPath(['05_QuanLy_ChatLuong']);
      const nowIso = new Date().toISOString();
      this.data.updatedAt = nowIso;
      await gdrive.saveJsonFile(
        'qaqc_data.json',
        { schema: 'maio_qaqc_v1', ...this.data },
        folderId
      );
      const keys = this.getStorageKeys();
      localStorage.setItem(keys.data, JSON.stringify(this.data));
      localStorage.removeItem(keys.pendingSync);
      if (!silent) this.showToast('Đã đồng bộ dữ liệu Quản lý Chất lượng lên Drive!', 'success');
      return true;
    } catch (err) {
      console.warn('QA/QC Drive sync error:', err);
      if (!silent) this.showToast(`Lỗi đồng bộ Drive: ${err.message}`, 'error');
      return false;
    }
  }

  async loadFromDrive(opts = {}) {
    const silent = Boolean(opts.silent);
    if (!gdrive || !gdrive.isSignedIn() || gdrive.currentUser?.isOffline) return;
    try {
      const folderId = await gdrive.ensureFolderPath(['05_QuanLy_ChatLuong']);
      const files = await gdrive.listProjectFiles(folderId);
      const file = (files || []).find((f) => f.name === 'qaqc_data.json');
      const keys = this.getStorageKeys();
      const hasPending = localStorage.getItem(keys.pendingSync) === '1';

      if (!file) {
        if (hasPending || this.data?.projectSettings?.projectName) {
          await this.syncToDrive({ silent: true });
        }
        return;
      }

      const remoteJson = await gdrive.readJsonFile(file.id);
      if (remoteJson) {
        this.data = this.normalizeData(remoteJson);
        this.draftConfig = this.normalizeProjectConfig(this.data.projectSettings);
        this.saveLocal(true);
        localStorage.removeItem(keys.pendingSync);
        if (this.isInitialized) this.render();
      }
      if (!silent) this.showToast('Đã tải dữ liệu Quản lý Chất lượng từ Drive!', 'success');
    } catch (err) {
      console.warn('QA/QC Drive load warning:', err);
    }
  }

  async loadCpmsProjectsList() {
    try {
      const fromDb = await db.getAll('projects');
      if (Array.isArray(fromDb) && fromDb.length > 0) {
        this.cpmsProjects = fromDb;
        return this.cpmsProjects;
      }
    } catch (_) {}
    const fromMgr = window.__MAIO_CONTRACTS__?.projects;
    this.cpmsProjects = Array.isArray(fromMgr) ? fromMgr : [];
    return this.cpmsProjects;
  }

  async extractProjectInfoFromCpms(projectId) {
    if (!projectId) return null;
    await this.loadCpmsProjectsList();
    const project = this.cpmsProjects.find((p) => p.id === projectId);
    if (!project) return null;

    let allContracts = [];
    try {
      allContracts = await db.getAll('contracts');
    } catch (_) {
      allContracts = window.__MAIO_CONTRACTS__?.contracts || [];
    }
    const prjContracts = (allContracts || []).filter((c) => {
      if (c.project_id !== projectId) return false;
      const st = String(c.status || '').trim().toLowerCase();
      return st !== 'canceled' && st !== 'cancelled' && st !== 'đã hủy';
    });
    const groupARoots = prjContracts.filter((c) => c.group === 'A' && !c.parent_id && !c.is_cpb && c.contract_type !== 'CPB');
    const firstGroupA = groupARoots.find((c) => c.company_a || c.company_b) || prjContracts.find((c) => c.group === 'A' && (c.company_a || c.company_b));

    // Tìm TVGS từ hợp đồng tư vấn giám sát (nếu có)
    const tvgsContract = prjContracts.find((c) => {
      const text = `${c.scope_of_work || ''} ${c.scope || ''} ${c.category || ''} ${c.company_b || ''} ${c.contract_no || ''}`.toLowerCase();
      return (
        text.includes('giám sát') ||
        text.includes('tvgs') ||
        text.includes('tư vấn giám sát') ||
        (String(c.category || '').toLowerCase() === 'consultancy' && text.includes('supervis'))
      );
    });

    // Gom danh sách các nhà thầu (Bên B của hợp đồng Nhóm B)
    const contractorMap = new Map();
    const groupBRoots = prjContracts.filter((c) => c.group === 'B' && !c.is_cpb && c.contract_type !== 'CPB' && !c.parent_id);
    const fallbackGroupB = groupBRoots.length > 0
      ? groupBRoots
      : prjContracts.filter((c) => c.group === 'B' && !c.is_cpb && c.contract_type !== 'CPB');

    const prevByName = new Map(
      (this.draftConfig?.contractors || [])
        .filter((c) => c.name)
        .map((c) => [c.name.trim().toLowerCase(), {
          signers: Array.isArray(c.signers) ? normalizeSignersList(c.signers) : [],
          logo: String(c.logo || ''),
        }])
    );

    fallbackGroupB.forEach((c, idx) => {
      const name = String(c.company_b || c.party_b || '').trim();
      if (!name) return;
      const key = name.toLowerCase();
      const contractNo = String(c.contract_no || '').trim();
      const scope = String(c.scope_of_work || c.scope || '').trim();
      const prev = prevByName.get(key);
      if (!contractorMap.has(key)) {
        contractorMap.set(key, {
          id: `CTR-${Date.now()}-${idx}`,
          name,
          contractNo,
          scope,
          logo: prev?.logo || '',
          signers: prev?.signers || [],
        });
      } else {
        const existing = contractorMap.get(key);
        if (contractNo && !existing.contractNo.includes(contractNo)) {
          existing.contractNo = existing.contractNo ? `${existing.contractNo}; ${contractNo}` : contractNo;
        }
        if (scope && !existing.scope.includes(scope)) {
          existing.scope = existing.scope ? `${existing.scope}; ${scope}` : scope;
        }
      }
    });

    // Chủ đầu tư = Bên A của hợp đồng Nhóm A; Tổng thầu = Bên B của hợp đồng Nhóm A
    const investor = String(firstGroupA?.company_a || firstGroupA?.party_a || project.client || '').trim();
    const generalContractor = String(firstGroupA?.company_b || firstGroupA?.party_b || project.contractor || '').trim();
    const projectScope = String(firstGroupA?.scope || project.description || '').trim();
    const startDate = String(project.start_date || firstGroupA?.start_date || '').slice(0, 10);
    const endDate = String(project.end_date || firstGroupA?.end_date || '').slice(0, 10);

    this.cpmsContractsSummary = projectContracts.map((c) => ({
      contractNo: c.contract_no || c.contractNo || c.id || '',
      partyB: c.company_b || c.party_b || '',
      scope: c.scope || '',
    }));

    return {
      sourceProjectId: project.id,
      projectCode: String(project.code || project.id || '').trim(),
      projectName: String(project.name || project.id || '').trim(),
      projectScope,
      location: String(project.location || '').trim(),
      startDate,
      endDate,
      investor,
      supervisionConsultant: String(tvgsContract?.company_b || tvgsContract?.party_b || '').trim(),
      generalContractor,
      managementBoard: this.draftConfig?.managementBoard || '',
      qaqcLead: this.draftConfig?.qaqcLead || '',
      contractors: Array.from(contractorMap.values()),
    };
  }

  async init(opts = {}) {
    this.loadFromLocal();
    await this.loadCpmsProjectsList();
    this.isInitialized = true;
    if (!opts?.skipRender) {
      this.render();
    }
    this.loadFromDrive({ silent: true }).catch(() => {});
  }

  showToast(msg, type = 'info') {
    if (typeof window.showToast === 'function') {
      window.showToast(msg, type);
      return;
    }
    const existing = document.getElementById('maio-qaqc-toast');
    if (existing) existing.remove();
    const div = document.createElement('div');
    div.id = 'maio-qaqc-toast';
    const bg = type === 'success' ? '#059669' : type === 'error' ? '#dc2626' : type === 'warning' ? '#d97706' : '#0284c7';
    div.style.cssText = `position:fixed;bottom:24px;right:24px;z-index:99999;background:${bg};color:#fff;padding:10px 16px;border-radius:8px;font-size:0.84rem;font-weight:600;box-shadow:0 8px 20px rgba(0,0,0,0.2);`;
    div.textContent = msg;
    document.body.appendChild(div);
    setTimeout(() => div.remove(), 3000);
  }

  buildProjectBannerHtml() {
    const cfg = this.data?.projectSettings;
    if (!cfg || !cfg.projectName) {
      return `
        <div class="card" style="padding: 14px 18px; margin-bottom: 16px; border-left: 4px solid #f59e0b; display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:12px;">
          <div style="font-size:0.88rem; color:var(--text-main);">
            <i class="fa-solid fa-circle-info" style="color:#f59e0b; margin-right:6px;"></i>
            Chưa thiết lập thông tin dự án cho Quản lý Chất lượng. Vào mục <strong>04. Cài đặt Dự án</strong> để lấy thông tin từ Quản lý Dự án.
          </div>
          <button type="button" class="button button-primary qaqc-go-settings-btn" style="padding:6px 14px; font-size:0.82rem;">
            <i class="fa-solid fa-gear"></i> Cài đặt Dự án
          </button>
        </div>
      `;
    }

    const contractorCount = Array.isArray(cfg.contractors) ? cfg.contractors.length : 0;
    return `
      <div class="card" style="padding: 14px 18px; margin-bottom: 16px; border-left: 4px solid var(--primary);">
        <div style="display:flex; justify-content:space-between; align-items:flex-start; flex-wrap:wrap; gap:10px;">
          <div>
            <div style="font-size:0.75rem; font-weight:700; color:var(--primary); text-transform:uppercase; letter-spacing:0.03em;">
              Dự án áp dụng QA/QC ${cfg.projectCode ? `(${escapeHtml(cfg.projectCode)})` : ''}
            </div>
            <div style="font-size:1.02rem; font-weight:700; color:var(--text-main); margin-top:2px;">
              ${escapeHtml(cfg.projectName)}
            </div>
            ${cfg.location ? `<div style="font-size:0.82rem; color:var(--text-muted); margin-top:2px;"><i class="fa-solid fa-location-dot" style="margin-right:5px;"></i>${escapeHtml(cfg.location)}</div>` : ''}
          </div>
          <button type="button" class="button button-outline qaqc-go-settings-btn" style="padding:5px 12px; font-size:0.8rem;">
            <i class="fa-solid fa-pen-to-square"></i> Sửa cài đặt
          </button>
        </div>
        <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap:10px; margin-top:12px; padding-top:10px; border-top:1px solid var(--border); font-size:0.82rem;">
          <div><span style="color:var(--text-muted);">Chủ đầu tư:</span> <strong>${escapeHtml(cfg.investor || '—')}</strong></div>
          <div><span style="color:var(--text-muted);">Tư vấn giám sát:</span> <strong>${escapeHtml(cfg.supervisionConsultant || '—')}</strong></div>
          <div><span style="color:var(--text-muted);">Tổng thầu:</span> <strong>${escapeHtml(cfg.generalContractor || '—')}</strong></div>
          <div><span style="color:var(--text-muted);">Nhà thầu tham gia:</span> <strong>${contractorCount} đơn vị</strong></div>
        </div>
      </div>
    `;
  }

  renderPlaceholderTab(icon, title, desc) {
    return `
      ${this.buildProjectBannerHtml()}
      <div class="card" style="text-align: center; padding: 48px;">
        <i class="fa-solid ${icon}" style="font-size: 3rem; color: var(--primary); margin-bottom: 16px;"></i>
        <h2 style="font-size: 1.3rem; font-weight: 700; margin-bottom: 8px;">${escapeHtml(title)}</h2>
        <p style="color: var(--text-muted); max-width: 600px; margin: 0 auto 20px;">
          ${desc}
        </p>
      </div>
    `;
  }

  getActiveChecklist() {
    const list = Array.isArray(this.data.checklists) ? this.data.checklists : [];
    if (list.length === 0) return null;
    const found = list.find((c) => c.id === this.data.activeChecklistId);
    if (found) return found;
    this.data.activeChecklistId = list[0].id;
    return list[0];
  }

  createChecklistFromParsed(parsed) {
    const cfg = this.data?.projectSettings || createEmptyProjectConfig();
    const firstTvgsSigner = cfg.tvgsSigners?.[0] || cfg.investorSigners?.[0] || { name: '', title: '' };
    const firstTtSigner = cfg.generalContractorSigners?.[0] || { name: '', title: '' };
    return {
      id: `CHK-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`,
      title: parsed?.title || 'BIÊN BẢN KIỂM TRA (CHECKLIST)',
      inspectionDate: parsed?.inspectionDate || new Date().toISOString().slice(0, 10),
      workItem: parsed?.workItem || '',
      location: parsed?.location || '',
      reportNo: parsed?.reportNo || '',
      drawings: parsed?.drawings || '',
      attachments: parsed?.attachments || '',
      basis: parsed?.basis || '',
      tvgsSource: cfg.supervisionConsultant ? 'tvgs' : 'investor',
      tvgsUnitName: cfg.supervisionConsultant || cfg.investor || '',
      tvgsLogo: cfg.tvgsLogo || cfg.investorLogo || '',
      tvgsSignerName: firstTvgsSigner.name || '',
      tvgsSignerTitle: firstTvgsSigner.title || '',
      generalContractorUnitName: cfg.generalContractor || '',
      generalContractorLogo: cfg.generalContractorLogo || '',
      generalContractorSignerName: firstTtSigner.name || '',
      generalContractorSignerTitle: firstTtSigner.title || '',
      contractorId: '',
      contractorUnitName: '',
      contractorLogo: '',
      contractorSignerName: '',
      contractorSignerTitle: '',
      conclusion: parsed?.conclusion || '',
      sections: Array.isArray(parsed?.sections) ? parsed.sections : [],
      updatedAt: new Date().toISOString(),
    };
  }

  renderChecklistsTab() {
    const list = Array.isArray(this.data.checklists) ? this.data.checklists : [];
    const active = this.getActiveChecklist();
    const cfg = this.data?.projectSettings || createEmptyProjectConfig();

    const headerBarHtml = `
      <div class="card" style="padding: 14px 18px; margin-bottom: 16px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
        <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
          <button type="button" id="qaqc-btn-add-checklist" class="button button-primary">
            <i class="fa-solid fa-plus"></i> Thêm Checklist
          </button>
          ${list.length > 0 ? `
            <select id="qaqc-chk-selector" class="form-control" style="min-width:260px; max-width:440px;">
              ${list.map((c, idx) => `
                <option value="${escapeHtml(c.id)}" ${active?.id === c.id ? 'selected' : ''}>
                  #${idx + 1}: ${escapeHtml(c.reportNo ? `${c.reportNo} — ` : '')}${escapeHtml(c.title || 'Checklist')}
                </option>
              `).join('')}
            </select>
            <button type="button" id="qaqc-btn-del-checklist" class="button button-outline" title="Xóa checklist đang chọn" style="color:#dc2626; border-color:#fecaca; padding:7px 10px;">
              <i class="fa-solid fa-trash"></i>
            </button>
          ` : ''}
        </div>
        ${active ? `
          <div style="display:flex; gap:8px; flex-wrap:wrap;">
            <button type="button" id="qaqc-btn-save-checklist" class="button button-outline" style="border-color:var(--primary); color:var(--primary);">
              <i class="fa-solid fa-floppy-disk"></i> Lưu Checklist
            </button>
            <button type="button" id="qaqc-btn-export-word" class="button button-outline">
              <i class="fa-solid fa-file-word" style="color:#2563eb;"></i> Xuất Word (.doc)
            </button>
            <button type="button" id="qaqc-btn-export-excel" class="button button-outline">
              <i class="fa-solid fa-file-excel" style="color:#16a34a;"></i> Xuất Excel (.xlsx)
            </button>
            <button type="button" id="qaqc-btn-export-pdf" class="button button-primary">
              <i class="fa-solid fa-file-pdf"></i> Xuất PDF / In
            </button>
          </div>
        ` : ''}
      </div>
    `;

    if (!active) {
      return `
        ${this.buildProjectBannerHtml()}
        ${headerBarHtml}
        <div class="card" style="text-align: center; padding: 48px;">
          <i class="fa-solid fa-clipboard-check" style="font-size: 3rem; color: var(--primary); margin-bottom: 16px;"></i>
          <h2 style="font-size: 1.25rem; font-weight: 700; margin-bottom: 8px;">Chưa có Biên bản kiểm tra (Checklist) nào</h2>
          <p style="color: var(--text-muted); max-width: 580px; margin: 0 auto 20px;">
            Bấm nút <strong>+ Thêm Checklist</strong> để dán bảng checklist (từ Word/Excel/Chat), nhập từ file Excel, hoặc tạo mới và đính kèm hình ảnh hiện trường cho từng mục.
          </p>
        </div>
      `;
    }

    const tvgsPool = active.tvgsSource === 'investor' ? (cfg.investorSigners || []) : (cfg.tvgsSigners || []);
    const ttPool = cfg.generalContractorSigners || [];
    const contractorsList = cfg.contractors || [];
    const selectedCtr = contractorsList.find((c) => c.id === active.contractorId || (active.contractorUnitName && c.name === active.contractorUnitName));
    const ntcPool = selectedCtr?.signers || [];

    const totalItems = (active.sections || []).reduce((s, sec) => s + (sec.items?.length || 0), 0);
    let runningStt = 0;

    return `
      ${this.buildProjectBannerHtml()}
      ${headerBarHtml}

      <div class="card" style="padding: 18px 20px; margin-bottom: 16px;">
        <h3 style="font-size: 1rem; font-weight: 700; margin: 0 0 12px;">Thông tin chung Biên bản kiểm tra</h3>
        <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 12px;">
          <div class="form-group" style="grid-column: span 2;">
            <label class="form-label" style="font-size:0.8rem; font-weight:600;">Tên biên bản (Checklist)</label>
            <input type="text" id="qaqc-chk-title" class="form-control" value="${escapeHtml(active.title)}">
          </div>
          <div class="form-group">
            <label class="form-label" style="font-size:0.8rem; font-weight:600;">Ngày kiểm tra</label>
            <input type="date" id="qaqc-chk-date" class="form-control" value="${escapeHtml(active.inspectionDate)}">
          </div>
          <div class="form-group">
            <label class="form-label" style="font-size:0.8rem; font-weight:600;">Số biên bản</label>
            <input type="text" id="qaqc-chk-report-no" class="form-control" value="${escapeHtml(active.reportNo)}" placeholder="VD: CHC1/EC.CTC/NT/PM/...">
          </div>
          <div class="form-group" style="grid-column: span 2;">
            <label class="form-label" style="font-size:0.8rem; font-weight:600;">Hạng mục công việc</label>
            <input type="text" id="qaqc-chk-work-item" class="form-control" value="${escapeHtml(active.workItem)}">
          </div>
          <div class="form-group" style="grid-column: 1 / -1;">
            <label class="form-label" style="font-size:0.8rem; font-weight:600;">Vị trí</label>
            <input type="text" id="qaqc-chk-location" class="form-control" value="${escapeHtml(active.location)}">
          </div>
          <div class="form-group" style="grid-column: 1 / -1;">
            <label class="form-label" style="font-size:0.8rem; font-weight:600;">Theo các bản vẽ</label>
            <input type="text" id="qaqc-chk-drawings" class="form-control" value="${escapeHtml(active.drawings)}">
          </div>
          <div class="form-group" style="grid-column: 1 / -1;">
            <label class="form-label" style="font-size:0.8rem; font-weight:600;">Đính kèm</label>
            <input type="text" id="qaqc-chk-attachments" class="form-control" value="${escapeHtml(active.attachments)}">
          </div>
          <div class="form-group" style="grid-column: 1 / -1;">
            <label class="form-label" style="font-size:0.8rem; font-weight:600;">Căn cứ</label>
            <input type="text" id="qaqc-chk-basis" class="form-control" value="${escapeHtml(active.basis)}">
          </div>
        </div>
      </div>

      <div class="card" style="padding: 18px 20px; margin-bottom: 16px;">
        <h3 style="font-size: 1rem; font-weight: 700; margin: 0 0 12px;">
          <i class="fa-solid fa-users-gear" style="color:var(--primary); margin-right:6px;"></i>
          Lựa chọn Tên các đơn vị & Người ký biên bản
        </h3>
        <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); gap: 14px;">
          <!-- TVGS / CĐT -->
          <div style="border:1px solid var(--border); border-radius:8px; padding:12px;">
            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
              <span style="font-weight:700; font-size:0.86rem;">Tư vấn giám sát / CĐT</span>
              ${active.tvgsLogo ? `<img src="${active.tvgsLogo}" style="height:24px; max-width:75px; object-fit:contain;">` : ''}
            </div>
            <div class="form-group" style="margin-bottom:8px;">
              <label class="form-label" style="font-size:0.76rem;">Chọn từ Cài đặt</label>
              <select id="qaqc-chk-tvgs-source" class="form-control" style="font-size:0.82rem; padding:6px 8px;">
                <option value="tvgs" ${active.tvgsSource !== 'investor' ? 'selected' : ''}>TVGS: ${escapeHtml(cfg.supervisionConsultant || '(Chưa cài đặt)')}</option>
                <option value="investor" ${active.tvgsSource === 'investor' ? 'selected' : ''}>Chủ đầu tư: ${escapeHtml(cfg.investor || '(Chưa cài đặt)')}</option>
              </select>
            </div>
            <div class="form-group" style="margin-bottom:8px;">
              <label class="form-label" style="font-size:0.76rem;">Tên đơn vị hiển thị</label>
              <input type="text" id="qaqc-chk-tvgs-unit" class="form-control" value="${escapeHtml(active.tvgsUnitName)}" placeholder="VD: TVGS Artelia" style="font-size:0.82rem; padding:6px 8px;">
            </div>
            <div class="form-group" style="margin-bottom:8px;">
              <label class="form-label" style="font-size:0.76rem;">Chọn nhanh người ký</label>
              <select id="qaqc-chk-tvgs-signer-pick" class="form-control" style="font-size:0.82rem; padding:6px 8px;">
                <option value="">-- Chọn từ danh sách đã cài đặt --</option>
                ${tvgsPool.map((s, idx) => `<option value="${idx}" ${active.tvgsSignerName === s.name ? 'selected' : ''}>${escapeHtml(s.name)}${s.title ? ` (${escapeHtml(s.title)})` : ''}</option>`).join('')}
              </select>
            </div>
            <div style="display:flex; gap:6px;">
              <input type="text" id="qaqc-chk-tvgs-signer-name" class="form-control" value="${escapeHtml(active.tvgsSignerName)}" placeholder="Họ tên người ký" style="flex:1.1; font-size:0.82rem; padding:6px 8px;">
              <input type="text" id="qaqc-chk-tvgs-signer-title" class="form-control" value="${escapeHtml(active.tvgsSignerTitle)}" placeholder="Chức danh" style="flex:1; font-size:0.82rem; padding:6px 8px;">
            </div>
          </div>

          <!-- Tổng thầu -->
          <div style="border:1px solid var(--border); border-radius:8px; padding:12px;">
            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
              <span style="font-weight:700; font-size:0.86rem;">Tổng thầu</span>
              ${active.generalContractorLogo ? `<img src="${active.generalContractorLogo}" style="height:24px; max-width:75px; object-fit:contain;">` : ''}
            </div>
            <div class="form-group" style="margin-bottom:8px;">
              <label class="form-label" style="font-size:0.76rem;">Tên đơn vị Tổng thầu</label>
              <input type="text" id="qaqc-chk-tt-unit" class="form-control" value="${escapeHtml(active.generalContractorUnitName)}" placeholder="VD: Tổng thầu VNCN E&C" style="font-size:0.82rem; padding:6px 8px;">
            </div>
            <div class="form-group" style="margin-bottom:8px;">
              <label class="form-label" style="font-size:0.76rem;">Chọn nhanh người ký</label>
              <select id="qaqc-chk-tt-signer-pick" class="form-control" style="font-size:0.82rem; padding:6px 8px;">
                <option value="">-- Chọn từ danh sách đã cài đặt --</option>
                ${ttPool.map((s, idx) => `<option value="${idx}" ${active.generalContractorSignerName === s.name ? 'selected' : ''}>${escapeHtml(s.name)}${s.title ? ` (${escapeHtml(s.title)})` : ''}</option>`).join('')}
              </select>
            </div>
            <div style="display:flex; gap:6px;">
              <input type="text" id="qaqc-chk-tt-signer-name" class="form-control" value="${escapeHtml(active.generalContractorSignerName)}" placeholder="Họ tên người ký" style="flex:1.1; font-size:0.82rem; padding:6px 8px;">
              <input type="text" id="qaqc-chk-tt-signer-title" class="form-control" value="${escapeHtml(active.generalContractorSignerTitle)}" placeholder="Chức danh" style="flex:1; font-size:0.82rem; padding:6px 8px;">
            </div>
          </div>

          <!-- Nhà thầu -->
          <div style="border:1px solid var(--border); border-radius:8px; padding:12px;">
            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
              <span style="font-weight:700; font-size:0.86rem;">Nhà thầu thực hiện</span>
              ${active.contractorLogo ? `<img src="${active.contractorLogo}" style="height:24px; max-width:75px; object-fit:contain;">` : ''}
            </div>
            <div class="form-group" style="margin-bottom:8px;">
              <label class="form-label" style="font-size:0.76rem;">Chọn Nhà thầu từ Cài đặt</label>
              <select id="qaqc-chk-ntc-pick" class="form-control" style="font-size:0.82rem; padding:6px 8px;">
                <option value="">-- Chọn nhà thầu --</option>
                ${contractorsList.map((c) => `<option value="${escapeHtml(c.id)}" ${selectedCtr?.id === c.id ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('')}
              </select>
            </div>
            <div class="form-group" style="margin-bottom:8px;">
              <label class="form-label" style="font-size:0.76rem;">Tên đơn vị hiển thị</label>
              <input type="text" id="qaqc-chk-ntc-unit" class="form-control" value="${escapeHtml(active.contractorUnitName)}" placeholder="VD: Nhà thầu TTTC" style="font-size:0.82rem; padding:6px 8px;">
            </div>
            <div class="form-group" style="margin-bottom:8px;">
              <label class="form-label" style="font-size:0.76rem;">Chọn nhanh người ký</label>
              <select id="qaqc-chk-ntc-signer-pick" class="form-control" style="font-size:0.82rem; padding:6px 8px;">
                <option value="">-- Chọn từ danh sách của nhà thầu --</option>
                ${ntcPool.map((s, idx) => `<option value="${idx}" ${active.contractorSignerName === s.name ? 'selected' : ''}>${escapeHtml(s.name)}${s.title ? ` (${escapeHtml(s.title)})` : ''}</option>`).join('')}
              </select>
            </div>
            <div style="display:flex; gap:6px;">
              <input type="text" id="qaqc-chk-ntc-signer-name" class="form-control" value="${escapeHtml(active.contractorSignerName)}" placeholder="Họ tên người ký" style="flex:1.1; font-size:0.82rem; padding:6px 8px;">
              <input type="text" id="qaqc-chk-ntc-signer-title" class="form-control" value="${escapeHtml(active.contractorSignerTitle)}" placeholder="Chức danh" style="flex:1; font-size:0.82rem; padding:6px 8px;">
            </div>
          </div>
        </div>
      </div>

      <div class="card" style="padding: 18px 20px; margin-bottom: 16px;">
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom: 12px;">
          <div>
            <h3 style="font-size: 1rem; font-weight: 700; margin: 0;">Nội dung kiểm tra & Hình ảnh hiện trường (${totalItems} mục)</h3>
            <div style="font-size:0.78rem; color:var(--text-muted);">P: Đạt | NC: Không đạt | N: Không kiểm tra | NA: Không áp dụng</div>
          </div>
          <button type="button" id="qaqc-btn-add-section" class="button button-outline" style="padding:5px 12px; font-size:0.8rem;">
            <i class="fa-solid fa-folder-plus"></i> Thêm khu vực
          </button>
        </div>

        ${(active.sections || []).map((sec, secIdx) => {
          const items = sec.items || [];
          return `
            <div class="qaqc-chk-section" data-sec-idx="${secIdx}" style="border:1px solid var(--border); border-radius:8px; margin-bottom:14px; overflow:hidden;">
              <div style="background:var(--bg-body, #f1f5f9); padding:8px 12px; display:flex; justify-content:space-between; align-items:center; gap:8px; border-bottom:1px solid var(--border);">
                <input type="text" class="form-control qaqc-chk-sec-title" value="${escapeHtml(sec.title)}" style="font-weight:700; font-size:0.88rem; max-width:520px; padding:5px 8px;">
                <div style="display:flex; gap:6px; align-items:center;">
                  <span style="font-size:0.78rem; color:var(--text-muted);">${items.length} mục</span>
                  <button type="button" class="button button-outline qaqc-btn-add-chk-item" data-sec-idx="${secIdx}" style="padding:4px 9px; font-size:0.76rem;">
                    <i class="fa-solid fa-plus"></i> Thêm mục
                  </button>
                  <button type="button" class="button button-outline qaqc-btn-del-chk-sec" data-sec-idx="${secIdx}" title="Xóa khu vực" style="padding:4px 8px; font-size:0.76rem; color:#dc2626; border-color:#fecaca;">
                    <i class="fa-solid fa-trash"></i>
                  </button>
                </div>
              </div>
              <div style="padding: 10px 12px; display:flex; flex-direction:column; gap:10px;">
                ${items.length === 0 ? `<div style="font-size:0.82rem; color:var(--text-muted);">Chưa có mục nào trong khu vực này.</div>` : items.map((it, itIdx) => {
                  runningStt += 1;
                  const imgs = Array.isArray(it.images) ? it.images : [];
                  return `
                    <div class="qaqc-chk-item" data-sec-idx="${secIdx}" data-item-idx="${itIdx}" style="border:1px solid var(--border); border-radius:6px; padding:10px; background:var(--bg-card, #fff);">
                      <div style="display:grid; grid-template-columns: 52px minmax(220px, 1.8fr) minmax(140px, 1fr) 72px 72px 72px 38px; gap:8px; align-items:center;">
                        <input type="text" class="form-control qaqc-chk-item-stt" value="${escapeHtml(it.stt || String(runningStt))}" style="text-align:center; font-weight:700; font-size:0.82rem; padding:6px 4px;">
                        <input type="text" class="form-control qaqc-chk-item-content" value="${escapeHtml(it.content)}" placeholder="Nội dung mục nghiệm thu" style="font-size:0.83rem; padding:6px 8px;">
                        <input type="text" class="form-control qaqc-chk-item-opinion" value="${escapeHtml(it.opinion)}" placeholder="Ý kiến (VD: Chưa xử lý)" style="font-size:0.82rem; padding:6px 8px;">
                        ${['tvgsStatus', 'ttStatus', 'ntcStatus'].map((field, fIdx) => {
                          const lbl = ['TVGS', 'TT', 'NTC'][fIdx];
                          const val = it[field] || 'NC';
                          return `
                            <select class="form-control qaqc-chk-item-status" data-field="${field}" title="${lbl}" style="font-size:0.8rem; padding:6px 4px; font-weight:700;">
                              ${['P', 'NC', 'N', 'NA'].map((opt) => `<option value="${opt}" ${val === opt ? 'selected' : ''}>${opt}</option>`).join('')}
                            </select>
                          `;
                        }).join('')}
                        <button type="button" class="button button-outline qaqc-btn-del-chk-item" data-sec-idx="${secIdx}" data-item-idx="${itIdx}" title="Xóa mục" style="padding:5px 8px; color:#dc2626; border-color:#fecaca;">
                          <i class="fa-solid fa-xmark"></i>
                        </button>
                      </div>
                      <div style="margin-top:8px; padding-top:8px; border-top:1px dashed var(--border); display:flex; align-items:flex-start; flex-wrap:wrap; gap:8px;">
                        <label class="button button-outline" style="padding:4px 10px; font-size:0.76rem; cursor:pointer; margin:0; white-space:nowrap;">
                          <i class="fa-solid fa-camera"></i> Thêm hình ảnh (${imgs.length})
                          <input type="file" accept="image/*" multiple class="qaqc-chk-item-img-input" data-sec-idx="${secIdx}" data-item-idx="${itIdx}" style="display:none;">
                        </label>
                        <button type="button" class="button button-outline qaqc-btn-paste-chk-img" data-sec-idx="${secIdx}" data-item-idx="${itIdx}" title="Đọc ảnh trực tiếp từ Clipboard" style="padding:4px 10px; font-size:0.76rem; white-space:nowrap;">
                          <i class="fa-solid fa-paste"></i> Dán ảnh (Clipboard)
                        </button>
                        <div class="qaqc-paste-zone" tabindex="0" data-sec-idx="${secIdx}" data-item-idx="${itIdx}" title="Bấm vào đây rồi nhấn Ctrl+V để dán ảnh chụp màn hình" style="padding:4px 10px; font-size:0.74rem; color:var(--text-muted); border:1px dashed var(--border); border-radius:6px; cursor:pointer; user-select:none; background:var(--bg-body, #f8fafc);">
                          <i class="fa-regular fa-keyboard"></i> Bấm đây &amp; Ctrl+V
                        </div>
                        ${imgs.map((imgSrc, imgIdx) => `
                          <div style="position:relative; display:inline-block; border:1px solid var(--border); border-radius:6px; overflow:hidden; background:#f8fafc;">
                            <img src="${imgSrc}" style="height:82px; max-width:140px; object-fit:cover; display:block;">
                            <button type="button" class="qaqc-btn-del-chk-img" data-sec-idx="${secIdx}" data-item-idx="${itIdx}" data-img-idx="${imgIdx}" title="Xóa ảnh" style="position:absolute; top:2px; right:2px; width:20px; height:20px; border-radius:50%; border:none; background:rgba(220,38,38,0.9); color:#fff; font-size:0.7rem; cursor:pointer; display:flex; align-items:center; justify-content:center;">
                              <i class="fa-solid fa-xmark"></i>
                            </button>
                          </div>
                        `).join('')}
                      </div>
                    </div>
                  `;
                }).join('')}
              </div>
            </div>
          `;
        }).join('')}

        <div style="margin-top: 14px;">
          <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:6px;">
            <label class="form-label" style="font-size:0.84rem; font-weight:700; margin:0;">Ý kiến nhận xét / Kết luận nghiệm thu</label>
            <button type="button" id="qaqc-btn-auto-conclusion" class="button button-outline" style="padding:4px 10px; font-size:0.76rem;">
              <i class="fa-solid fa-wand-magic-sparkles"></i> Tự động tổng hợp kết luận
            </button>
          </div>
          <textarea id="qaqc-chk-conclusion" class="form-control" rows="4" style="font-size:0.84rem;">${escapeHtml(active.conclusion)}</textarea>
        </div>
      </div>
    `;
  }

  collectActiveChecklistFromDom() {
    const active = this.getActiveChecklist();
    if (!active) return;
    const val = (id) => {
      const el = document.getElementById(id);
      return el ? el.value : undefined;
    };
    const title = val('qaqc-chk-title');
    if (title !== undefined) active.title = title.trim();
    const date = val('qaqc-chk-date');
    if (date !== undefined) active.inspectionDate = date;
    const reportNo = val('qaqc-chk-report-no');
    if (reportNo !== undefined) active.reportNo = reportNo.trim();
    const workItem = val('qaqc-chk-work-item');
    if (workItem !== undefined) active.workItem = workItem.trim();
    const location = val('qaqc-chk-location');
    if (location !== undefined) active.location = location.trim();
    const drawings = val('qaqc-chk-drawings');
    if (drawings !== undefined) active.drawings = drawings.trim();
    const attachments = val('qaqc-chk-attachments');
    if (attachments !== undefined) active.attachments = attachments.trim();
    const basis = val('qaqc-chk-basis');
    if (basis !== undefined) active.basis = basis.trim();
    const conclusion = val('qaqc-chk-conclusion');
    if (conclusion !== undefined) active.conclusion = conclusion.trim();

    const tvgsUnit = val('qaqc-chk-tvgs-unit');
    if (tvgsUnit !== undefined) active.tvgsUnitName = tvgsUnit.trim();
    const tvgsSignerName = val('qaqc-chk-tvgs-signer-name');
    if (tvgsSignerName !== undefined) active.tvgsSignerName = tvgsSignerName.trim();
    const tvgsSignerTitle = val('qaqc-chk-tvgs-signer-title');
    if (tvgsSignerTitle !== undefined) active.tvgsSignerTitle = tvgsSignerTitle.trim();

    const ttUnit = val('qaqc-chk-tt-unit');
    if (ttUnit !== undefined) active.generalContractorUnitName = ttUnit.trim();
    const ttSignerName = val('qaqc-chk-tt-signer-name');
    if (ttSignerName !== undefined) active.generalContractorSignerName = ttSignerName.trim();
    const ttSignerTitle = val('qaqc-chk-tt-signer-title');
    if (ttSignerTitle !== undefined) active.generalContractorSignerTitle = ttSignerTitle.trim();

    const ntcUnit = val('qaqc-chk-ntc-unit');
    if (ntcUnit !== undefined) active.contractorUnitName = ntcUnit.trim();
    const ntcSignerName = val('qaqc-chk-ntc-signer-name');
    if (ntcSignerName !== undefined) active.contractorSignerName = ntcSignerName.trim();
    const ntcSignerTitle = val('qaqc-chk-ntc-signer-title');
    if (ntcSignerTitle !== undefined) active.contractorSignerTitle = ntcSignerTitle.trim();

    document.querySelectorAll('#qaqc-module-root .qaqc-chk-section').forEach((secEl) => {
      const sIdx = Number(secEl.getAttribute('data-sec-idx'));
      const sec = active.sections?.[sIdx];
      if (!sec) return;
      const secTitle = secEl.querySelector('.qaqc-chk-sec-title')?.value;
      if (secTitle !== undefined) sec.title = secTitle.trim();

      secEl.querySelectorAll('.qaqc-chk-item').forEach((itEl) => {
        const iIdx = Number(itEl.getAttribute('data-item-idx'));
        const item = sec.items?.[iIdx];
        if (!item) return;
        item.stt = itEl.querySelector('.qaqc-chk-item-stt')?.value?.trim() || item.stt;
        item.content = itEl.querySelector('.qaqc-chk-item-content')?.value ?? item.content;
        item.opinion = itEl.querySelector('.qaqc-chk-item-opinion')?.value ?? item.opinion;
        itEl.querySelectorAll('.qaqc-chk-item-status').forEach((sel) => {
          const f = sel.getAttribute('data-field');
          if (f) item[f] = sel.value;
        });
      });
    });

    active.updatedAt = new Date().toISOString();
  }

  openAddChecklistModal() {
    document.getElementById('qaqc-add-checklist-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'qaqc-add-checklist-modal';
    modal.style.cssText = 'position:fixed; inset:0; z-index:9999; background:rgba(15,23,42,0.55); display:flex; align-items:center; justify-content:center; padding:16px;';
    modal.innerHTML = `
      <div class="card" style="width:100%; max-width:760px; max-height:90vh; overflow:auto; padding:20px;">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px; padding-bottom:10px; border-bottom:1px solid var(--border);">
          <h3 style="margin:0; font-size:1.05rem; font-weight:700;">Thêm Biên bản kiểm tra (Checklist)</h3>
          <button type="button" id="qaqc-close-add-chk" class="button button-outline" style="padding:4px 10px;"><i class="fa-solid fa-xmark"></i></button>
        </div>

        <div style="margin-bottom:14px;">
          <label class="form-label" style="font-size:0.84rem; font-weight:600;">Cách 1: Tải lên từ file Excel (.xlsx, .xls)</label>
          <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
            <input type="file" id="qaqc-chk-excel-file" accept=".xlsx,.xls" class="form-control" style="flex:1;">
          </div>
        </div>

        <div style="margin-bottom:14px;">
          <label class="form-label" style="font-size:0.84rem; font-weight:600;">Cách 2: Dán nội dung bảng Checklist (từ Word, Excel hoặc Markdown)</label>
          <textarea id="qaqc-chk-paste-input" class="form-control" rows="10" placeholder="Dán bảng checklist vào đây... Hệ thống sẽ tự động tách tên biên bản, hạng mục, các khu vực (I, II, III...), từng mục nghiệm thu và tạo nút thêm hình ảnh cho mỗi mục."></textarea>
        </div>

        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
          <button type="button" id="qaqc-chk-create-blank" class="button button-outline">
            <i class="fa-solid fa-file"></i> Tạo Checklist trống
          </button>
          <div style="display:flex; gap:8px;">
            <button type="button" id="qaqc-cancel-add-chk" class="button button-outline">Hủy</button>
            <button type="button" id="qaqc-confirm-add-chk" class="button button-primary">
              <i class="fa-solid fa-check"></i> Đọc & Tạo Checklist
            </button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);

    const close = () => modal.remove();
    modal.querySelector('#qaqc-close-add-chk').onclick = close;
    modal.querySelector('#qaqc-cancel-add-chk').onclick = close;

    const addAndActivate = (parsed) => {
      const next = this.createChecklistFromParsed(parsed);
      if (!Array.isArray(this.data.checklists)) this.data.checklists = [];
      this.data.checklists.unshift(next);
      this.data.activeChecklistId = next.id;
      this.saveLocal();
      close();
      this.render();
      const count = (next.sections || []).reduce((s, sec) => s + (sec.items?.length || 0), 0);
      this.showToast(`Đã tạo Checklist "${next.title}" (${count} mục).`, 'success');
    };

    modal.querySelector('#qaqc-chk-create-blank').onclick = () => {
      addAndActivate({
        title: 'BIÊN BẢN KIỂM TRA (CHECKLIST)',
        sections: [{ id: `SEC-${Date.now()}`, title: 'I. Danh mục kiểm tra', items: [] }],
      });
    };

    modal.querySelector('#qaqc-chk-excel-file').onchange = async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      try {
        const parsed = await parseChecklistExcelFile(file);
        addAndActivate(parsed);
      } catch (err) {
        this.showToast(`Lỗi đọc file Excel: ${err.message}`, 'error');
      }
    };

    modal.querySelector('#qaqc-confirm-add-chk').onclick = () => {
      const rawText = modal.querySelector('#qaqc-chk-paste-input').value;
      if (!rawText.trim()) {
        this.showToast('Vui lòng dán nội dung checklist hoặc chọn file Excel.', 'warning');
        return;
      }
      const parsed = parseChecklistTextOrHtml(rawText);
      addAndActivate(parsed);
    };
  }

  bindChecklistEvents(root) {
    root.querySelector('#qaqc-btn-add-checklist')?.addEventListener('click', () => {
      this.openAddChecklistModal();
    });

    root.querySelector('#qaqc-chk-selector')?.addEventListener('change', (e) => {
      this.collectActiveChecklistFromDom();
      this.data.activeChecklistId = e.target.value;
      this.saveLocal();
      this.render();
    });

    root.querySelector('#qaqc-btn-del-checklist')?.addEventListener('click', () => {
      const active = this.getActiveChecklist();
      if (!active) return;
      if (!confirm(`Xóa biên bản checklist "${active.title}"?`)) return;
      this.data.checklists = (this.data.checklists || []).filter((c) => c.id !== active.id);
      this.data.activeChecklistId = this.data.checklists[0]?.id || '';
      this.saveLocal();
      this.render();
      this.showToast('Đã xóa checklist.', 'info');
    });

    const active = this.getActiveChecklist();
    if (!active) return;

    const cfg = this.data?.projectSettings || createEmptyProjectConfig();

    root.querySelector('#qaqc-chk-tvgs-source')?.addEventListener('change', (e) => {
      this.collectActiveChecklistFromDom();
      const src = e.target.value;
      active.tvgsSource = src;
      if (src === 'investor') {
        active.tvgsUnitName = cfg.investor || '';
        active.tvgsLogo = cfg.investorLogo || '';
        const first = cfg.investorSigners?.[0];
        active.tvgsSignerName = first?.name || '';
        active.tvgsSignerTitle = first?.title || '';
      } else {
        active.tvgsUnitName = cfg.supervisionConsultant || '';
        active.tvgsLogo = cfg.tvgsLogo || '';
        const first = cfg.tvgsSigners?.[0];
        active.tvgsSignerName = first?.name || '';
        active.tvgsSignerTitle = first?.title || '';
      }
      this.saveLocal();
      this.render();
    });

    root.querySelector('#qaqc-chk-tvgs-signer-pick')?.addEventListener('change', (e) => {
      this.collectActiveChecklistFromDom();
      const pool = active.tvgsSource === 'investor' ? (cfg.investorSigners || []) : (cfg.tvgsSigners || []);
      const s = pool[Number(e.target.value)];
      if (s) {
        active.tvgsSignerName = s.name || '';
        active.tvgsSignerTitle = s.title || '';
        this.saveLocal();
        this.render();
      }
    });

    root.querySelector('#qaqc-chk-tt-signer-pick')?.addEventListener('change', (e) => {
      this.collectActiveChecklistFromDom();
      const s = (cfg.generalContractorSigners || [])[Number(e.target.value)];
      if (s) {
        active.generalContractorSignerName = s.name || '';
        active.generalContractorSignerTitle = s.title || '';
        this.saveLocal();
        this.render();
      }
    });

    root.querySelector('#qaqc-chk-ntc-pick')?.addEventListener('change', (e) => {
      this.collectActiveChecklistFromDom();
      const ctr = (cfg.contractors || []).find((c) => c.id === e.target.value);
      if (ctr) {
        active.contractorId = ctr.id;
        active.contractorUnitName = ctr.name || '';
        active.contractorLogo = ctr.logo || '';
        const first = ctr.signers?.[0];
        active.contractorSignerName = first?.name || '';
        active.contractorSignerTitle = first?.title || '';
        this.saveLocal();
        this.render();
      }
    });

    root.querySelector('#qaqc-chk-ntc-signer-pick')?.addEventListener('change', (e) => {
      this.collectActiveChecklistFromDom();
      const ctr = (cfg.contractors || []).find((c) => c.id === active.contractorId || (active.contractorUnitName && c.name === active.contractorUnitName));
      const s = (ctr?.signers || [])[Number(e.target.value)];
      if (s) {
        active.contractorSignerName = s.name || '';
        active.contractorSignerTitle = s.title || '';
        this.saveLocal();
        this.render();
      }
    });

    root.querySelector('#qaqc-btn-add-section')?.addEventListener('click', () => {
      this.collectActiveChecklistFromDom();
      if (!Array.isArray(active.sections)) active.sections = [];
      active.sections.push({
        id: `SEC-${Date.now()}`,
        title: `Khu vực ${active.sections.length + 1}`,
        items: [],
      });
      this.saveLocal();
      this.render();
    });

    root.querySelectorAll('.qaqc-btn-del-chk-sec').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.collectActiveChecklistFromDom();
        const sIdx = Number(btn.getAttribute('data-sec-idx'));
        if (!Number.isNaN(sIdx)) {
          active.sections.splice(sIdx, 1);
          this.saveLocal();
          this.render();
        }
      });
    });

    root.querySelectorAll('.qaqc-btn-add-chk-item').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.collectActiveChecklistFromDom();
        const sIdx = Number(btn.getAttribute('data-sec-idx'));
        const sec = active.sections?.[sIdx];
        if (!sec) return;
        const total = (active.sections || []).reduce((s, x) => s + (x.items?.length || 0), 0);
        sec.items.push({
          id: `ITEM-${Date.now()}`,
          stt: String(total + 1),
          content: '',
          opinion: 'Chưa xử lý',
          tvgsStatus: 'NC',
          ttStatus: 'NC',
          ntcStatus: 'NC',
          images: [],
        });
        this.saveLocal();
        this.render();
      });
    });

    root.querySelectorAll('.qaqc-btn-del-chk-item').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.collectActiveChecklistFromDom();
        const sIdx = Number(btn.getAttribute('data-sec-idx'));
        const iIdx = Number(btn.getAttribute('data-item-idx'));
        const sec = active.sections?.[sIdx];
        if (sec && !Number.isNaN(iIdx)) {
          sec.items.splice(iIdx, 1);
          this.saveLocal();
          this.render();
        }
      });
    });

    const addImagesToItem = async (sIdx, iIdx, files) => {
      const list = Array.from(files || []).filter(Boolean);
      if (list.length === 0) return;
      this.collectActiveChecklistFromDom();
      const item = active.sections?.[sIdx]?.items?.[iIdx];
      if (!item) return;
      if (!Array.isArray(item.images)) item.images = [];
      const scrollY = window.scrollY;
      const mainContainer = document.querySelector('.main-content');
      const mainScrollTop = mainContainer ? mainContainer.scrollTop : 0;
      try {
        for (const f of list) {
          const compressed = await compressEvidenceImage(f);
          item.images.push(compressed);
        }
        this.saveLocal();
        this.render();
        window.scrollTo(0, scrollY);
        if (mainContainer) mainContainer.scrollTop = mainScrollTop;
        this.showToast(`Đã thêm ${list.length} hình ảnh cho mục #${item.stt}.`, 'success');
      } catch (err) {
        this.showToast(err.message || 'Lỗi tải hình ảnh.', 'error');
      }
    };

    root.querySelectorAll('.qaqc-chk-item-img-input').forEach((inp) => {
      inp.addEventListener('change', async (e) => {
        const sIdx = Number(inp.getAttribute('data-sec-idx'));
        const iIdx = Number(inp.getAttribute('data-item-idx'));
        await addImagesToItem(sIdx, iIdx, e.target.files);
      });
    });

    root.querySelectorAll('.qaqc-btn-paste-chk-img').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const sIdx = Number(btn.getAttribute('data-sec-idx'));
        const iIdx = Number(btn.getAttribute('data-item-idx'));
        if (!navigator.clipboard || typeof navigator.clipboard.read !== 'function') {
          this.showToast('Trình duyệt không hỗ trợ đọc Clipboard bằng nút bấm. Hãy bấm ô "Bấm đây & Ctrl+V" rồi nhấn Ctrl+V.', 'warning');
          return;
        }
        try {
          const clipItems = await navigator.clipboard.read();
          const imageBlobs = [];
          for (const ci of clipItems) {
            const imgType = (ci.types || []).find((t) => t.startsWith('image/'));
            if (imgType) {
              imageBlobs.push(await ci.getType(imgType));
            }
          }
          if (imageBlobs.length === 0) {
            this.showToast('Không thấy hình ảnh nào trong Clipboard. Hãy copy ảnh hoặc chụp màn hình trước.', 'warning');
            return;
          }
          await addImagesToItem(sIdx, iIdx, imageBlobs);
        } catch (_) {
          this.showToast('Trình duyệt chưa cấp quyền đọc Clipboard. Hãy bấm vào ô "Bấm đây & Ctrl+V" rồi nhấn Ctrl+V.', 'warning');
        }
      });
    });

    root.querySelectorAll('.qaqc-chk-item').forEach((itemEl) => {
      itemEl.addEventListener('paste', async (e) => {
        const items = Array.from(e.clipboardData?.items || []);
        const imageFiles = items
          .filter((it) => it.type && it.type.startsWith('image/'))
          .map((it) => it.getAsFile())
          .filter(Boolean);
        if (imageFiles.length === 0) return;
        e.preventDefault();
        const sIdx = Number(itemEl.getAttribute('data-sec-idx'));
        const iIdx = Number(itemEl.getAttribute('data-item-idx'));
        await addImagesToItem(sIdx, iIdx, imageFiles);
      });
    });

    root.querySelectorAll('.qaqc-btn-del-chk-img').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.collectActiveChecklistFromDom();
        const sIdx = Number(btn.getAttribute('data-sec-idx'));
        const iIdx = Number(btn.getAttribute('data-item-idx'));
        const imgIdx = Number(btn.getAttribute('data-img-idx'));
        const item = active.sections?.[sIdx]?.items?.[iIdx];
        if (item && Array.isArray(item.images) && !Number.isNaN(imgIdx)) {
          const scrollY = window.scrollY;
          const mainContainer = document.querySelector('.main-content');
          const mainScrollTop = mainContainer ? mainContainer.scrollTop : 0;
          item.images.splice(imgIdx, 1);
          this.saveLocal();
          this.render();
          window.scrollTo(0, scrollY);
          if (mainContainer) mainContainer.scrollTop = mainScrollTop;
        }
      });
    });

    root.querySelector('#qaqc-btn-auto-conclusion')?.addEventListener('click', () => {
      this.collectActiveChecklistFromDom();
      const secs = active.sections || [];
      let total = 0;
      let ncCount = 0;
      let pCount = 0;
      const areaSummaries = secs.map((s) => {
        const len = s.items?.length || 0;
        total += len;
        (s.items || []).forEach((it) => {
          if (it.tvgsStatus === 'NC' || it.ttStatus === 'NC') ncCount += 1;
          else if (it.tvgsStatus === 'P' && it.ttStatus === 'P') pCount += 1;
        });
        return `${s.title} (${len} mục)`;
      });
      active.conclusion = `- Tổng cộng kiểm tra ${total} mục tại ${secs.length} khu vực: ${areaSummaries.join(', ')}.\n- Tình trạng: ${pCount} mục Đạt (P), ${ncCount} mục Không đạt / Cần khắc phục (NC).\n- Kết luận: ${ncCount > 0 ? 'Chưa đủ điều kiện nghiệm thu. Yêu cầu Nhà thầu khẩn trương khắc phục các tồn tại nêu trên và mời nghiệm thu lại.' : 'Đủ điều kiện nghiệm thu.'}`;
      this.saveLocal();
      this.render();
    });

    root.querySelector('#qaqc-btn-save-checklist')?.addEventListener('click', () => {
      this.collectActiveChecklistFromDom();
      this.saveLocal();
      this.showToast('Đã lưu Checklist & đồng bộ Drive!', 'success');
    });

    root.querySelector('#qaqc-btn-export-word')?.addEventListener('click', () => {
      this.collectActiveChecklistFromDom();
      this.saveLocal();
      exportChecklistToWord(active, cfg);
      this.showToast('Đã xuất file Word (.doc)!', 'success');
    });

    root.querySelector('#qaqc-btn-export-excel')?.addEventListener('click', async () => {
      this.collectActiveChecklistFromDom();
      this.saveLocal();
      try {
        await exportChecklistToExcel(active, cfg);
        this.showToast('Đã xuất file Excel (.xlsx)!', 'success');
      } catch (err) {
        this.showToast(`Lỗi xuất Excel: ${err.message}`, 'error');
      }
    });

    root.querySelector('#qaqc-btn-export-pdf')?.addEventListener('click', () => {
      this.collectActiveChecklistFromDom();
      this.saveLocal();
      try {
        exportChecklistToPdf(active, cfg);
      } catch (err) {
        this.showToast(err.message, 'warning');
      }
    });
  }

  renderPartySignersBoxHtml(groupKey, logoKey, label, logoUrl = '', signers = []) {
    const list = Array.isArray(signers) ? signers : [];
    return `
      <div style="border:1px solid var(--border); border-radius:8px; padding:10px 12px; background:var(--bg-body, rgba(0,0,0,0.015));">
        <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; margin-bottom:8px;">
          <span style="font-size:0.8rem; font-weight:700; color:var(--text-main);">${escapeHtml(label)}</span>
          <button type="button" class="button button-outline qaqc-btn-add-party-signer" data-party-group="${groupKey}" style="padding:3px 8px; font-size:0.74rem;">
            <i class="fa-solid fa-plus"></i> Thêm đại diện
          </button>
        </div>
        <div style="display:flex; align-items:center; gap:8px; margin-bottom:8px; padding:6px 8px; border:1px dashed var(--border); border-radius:6px; background:var(--bg-card, #fff);">
          ${logoUrl
            ? `<img src="${logoUrl}" alt="Logo" style="height:30px; max-width:90px; object-fit:contain; border-radius:4px;">`
            : `<span style="font-size:0.74rem; color:var(--text-muted);">Chưa có logo</span>`
          }
          <div style="margin-left:auto; display:flex; gap:4px;">
            <label class="button button-outline" style="padding:3px 8px; font-size:0.72rem; cursor:pointer; margin:0;">
              <i class="fa-solid fa-image"></i> ${logoUrl ? 'Đổi logo' : 'Thêm logo'}
              <input type="file" accept="image/*" class="qaqc-party-logo-input" data-logo-key="${logoKey}" style="display:none;">
            </label>
            ${logoUrl ? `
              <button type="button" class="button button-outline qaqc-btn-del-party-logo" data-logo-key="${logoKey}" title="Xóa logo" style="padding:3px 7px; font-size:0.72rem; color:#dc2626; border-color:#fecaca;">
                <i class="fa-solid fa-xmark"></i>
              </button>
            ` : ''}
          </div>
        </div>
        ${list.length === 0 ? `
          <div style="font-size:0.76rem; color:var(--text-muted); padding:4px 0;">Chưa có đại diện ký hồ sơ.</div>
        ` : list.map((s, sIdx) => `
          <div class="qaqc-party-signer-row" data-party-group="${groupKey}" data-signer-idx="${sIdx}" style="display:flex; gap:6px; align-items:center; margin-bottom:6px;">
            <input type="text" class="form-control qaqc-party-signer-name" value="${escapeHtml(s.name)}" placeholder="Họ tên đại diện" style="flex:1.2; font-size:0.8rem; padding:5px 7px;">
            <input type="text" class="form-control qaqc-party-signer-title" value="${escapeHtml(s.title)}" placeholder="Chức danh" style="flex:1; font-size:0.8rem; padding:5px 7px;">
            <button type="button" class="button button-outline qaqc-btn-del-party-signer" data-party-group="${groupKey}" data-signer-idx="${sIdx}" title="Xóa đại diện" style="padding:4px 7px; color:#dc2626; border-color:#fecaca;">
              <i class="fa-solid fa-xmark"></i>
            </button>
          </div>
        `).join('')}
      </div>
    `;
  }

  renderProjectAndPartiesSettings() {
    return this.renderSettingsTab();
  }

  renderSettingsTab() {
    const cfg = this.draftConfig || this.normalizeProjectConfig(this.data.projectSettings);
    const cpmsList = this.cpmsProjects || [];
    const savedList = Object.values(this.data.projectsById || {}).filter((p) => p && p.projectName);
    const selectedCpmsId = cfg.sourceProjectId || '';

    const contractorRowsHtml = (cfg.contractors || []).length === 0
      ? `<tr><td colspan="7" style="text-align:center; padding:18px; color:var(--text-muted); font-size:0.84rem;">Chưa có nhà thầu nào. Chọn dự án từ Quản lý Dự án để tự động lấy danh sách hoặc bấm "+ Thêm nhà thầu".</td></tr>`
      : cfg.contractors.map((c, idx) => {
        const signers = Array.isArray(c.signers) ? c.signers : [];
        return `
        <tr data-ctr-idx="${idx}">
          <td style="text-align:center; font-weight:600; vertical-align:top; padding-top:10px;">${idx + 1}</td>
          <td style="vertical-align:top;"><input type="text" class="form-control qaqc-ctr-input" data-field="name" value="${escapeHtml(c.name)}" placeholder="Tên nhà thầu" style="font-size:0.83rem; padding:6px 8px;"></td>
          <td style="vertical-align:top; text-align:center;">
            <div style="display:flex; flex-direction:column; align-items:center; gap:4px;">
              ${c.logo ? `<img src="${c.logo}" alt="Logo" style="height:28px; max-width:84px; object-fit:contain; border-radius:4px; border:1px solid var(--border); padding:2px; background:#fff;">` : ''}
              <div style="display:flex; gap:4px; align-items:center;">
                <label class="button button-outline" style="padding:3px 7px; font-size:0.72rem; cursor:pointer; margin:0; white-space:nowrap;">
                  <i class="fa-solid fa-image"></i> ${c.logo ? 'Đổi' : 'Logo'}
                  <input type="file" accept="image/*" class="qaqc-ctr-logo-input" data-ctr-idx="${idx}" style="display:none;">
                </label>
                ${c.logo ? `
                  <button type="button" class="button button-outline qaqc-btn-del-ctr-logo" data-ctr-idx="${idx}" title="Xóa logo" style="padding:3px 6px; font-size:0.72rem; color:#dc2626; border-color:#fecaca;">
                    <i class="fa-solid fa-xmark"></i>
                  </button>
                ` : ''}
              </div>
            </div>
          </td>
          <td style="vertical-align:top;"><input type="text" class="form-control qaqc-ctr-input" data-field="contractNo" value="${escapeHtml(c.contractNo)}" placeholder="Số HĐ" style="font-size:0.83rem; padding:6px 8px;"></td>
          <td style="vertical-align:top;"><input type="text" class="form-control qaqc-ctr-input" data-field="scope" value="${escapeHtml(c.scope)}" placeholder="Gói thầu / Hạng mục" style="font-size:0.83rem; padding:6px 8px;"></td>
          <td style="vertical-align:top;">
            <div style="display:flex; flex-direction:column; gap:5px;">
              ${signers.map((s, sIdx) => `
                <div class="qaqc-ctr-signer-row" data-signer-idx="${sIdx}" style="display:flex; gap:5px; align-items:center;">
                  <input type="text" class="form-control qaqc-ctr-signer-name" value="${escapeHtml(s.name)}" placeholder="Họ tên đại diện" style="flex:1.1; font-size:0.8rem; padding:5px 7px;">
                  <input type="text" class="form-control qaqc-ctr-signer-title" value="${escapeHtml(s.title)}" placeholder="Chức danh" style="flex:1; font-size:0.8rem; padding:5px 7px;">
                  <button type="button" class="button button-outline qaqc-btn-del-ctr-signer" data-ctr-idx="${idx}" data-signer-idx="${sIdx}" title="Xóa đại diện" style="padding:4px 7px; color:#dc2626; border-color:#fecaca;">
                    <i class="fa-solid fa-xmark"></i>
                  </button>
                </div>
              `).join('')}
              <div>
                <button type="button" class="button button-outline qaqc-btn-add-ctr-signer" data-ctr-idx="${idx}" style="padding:3px 8px; font-size:0.74rem;">
                  <i class="fa-solid fa-plus"></i> Thêm đại diện
                </button>
              </div>
            </div>
          </td>
          <td style="text-align:center; vertical-align:top; padding-top:8px;">
            <button type="button" class="button button-outline qaqc-btn-del-ctr" data-idx="${idx}" title="Xóa nhà thầu" style="padding:4px 8px; color:#dc2626; border-color:#fecaca;">
              <i class="fa-solid fa-trash"></i>
            </button>
          </td>
        </tr>
      `;
      }).join('');

    return `
      <div class="card" style="padding: 18px 20px; margin-bottom: 16px; border-left: 4px solid var(--primary);">
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom: 12px;">
          <div>
            <h3 style="font-size: 1rem; font-weight: 700; margin: 0; color: var(--text-main);">
              <i class="fa-solid fa-diagram-project" style="color: var(--primary); margin-right: 6px;"></i>
              Lấy thông tin dự án từ Quản lý Dự án
            </h3>
            <p style="font-size: 0.8rem; color: var(--text-muted); margin: 3px 0 0;">
              Chọn một dự án trong phân hệ Quản lý Dự án để tự động nạp Tên dự án, Địa điểm, Chủ đầu tư, TVGS, Tổng thầu và danh sách các nhà thầu.
            </p>
          </div>
          <button type="button" id="qaqc-btn-reload-cpms" class="button button-outline" style="padding: 6px 12px; font-size: 0.8rem;">
            <i class="fa-solid fa-rotate"></i> Tải lại DS dự án (${cpmsList.length})
          </button>
        </div>

        <div style="display:flex; gap:10px; flex-wrap:wrap; align-items:center;">
          <select id="qaqc-cpms-project-select" class="form-control" style="flex:1; min-width:260px;">
            <option value="">-- Chọn dự án từ Quản lý Dự án --</option>
            ${cpmsList.map((p) => `
              <option value="${escapeHtml(p.id)}" ${selectedCpmsId === p.id ? 'selected' : ''}>
                ${escapeHtml((p.code || p.id) + ' — ' + (p.name || p.id))}
              </option>
            `).join('')}
          </select>
          <button type="button" id="qaqc-btn-import-cpms" class="button button-primary" style="white-space:nowrap;">
            <i class="fa-solid fa-download"></i> Lấy thông tin từ Quản lý Dự án
          </button>
        </div>
      </div>

      ${savedList.length > 0 ? `
        <div class="card" style="padding: 12px 18px; margin-bottom: 16px;">
          <div style="display:flex; align-items:center; flex-wrap:wrap; gap:8px;">
            <span style="font-size:0.8rem; font-weight:600; color:var(--text-muted);">Dự án QA/QC đã lưu:</span>
            ${savedList.map((sp) => {
              const key = sp.sourceProjectId || sp.projectCode || sp.projectName;
              const isActive = (this.data.activeProjectId && this.data.activeProjectId === key)
                || (this.data.projectSettings?.projectName === sp.projectName && this.data.projectSettings?.projectCode === sp.projectCode);
              return `
                <button type="button" class="button ${isActive ? 'button-primary' : 'button-outline'} qaqc-saved-prj-pill" data-prj-key="${escapeHtml(key)}" style="padding:4px 10px; font-size:0.78rem;">
                  ${isActive ? '<i class="fa-solid fa-check"></i> ' : ''}${escapeHtml(sp.projectCode || sp.projectName)}
                </button>
              `;
            }).join('')}
          </div>
        </div>
      ` : ''}

      <div class="card" style="padding: 20px;">
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom: 16px; padding-bottom: 10px; border-bottom: 1px solid var(--border);">
          <div>
            <h3 style="font-size: 1.05rem; font-weight: 700; margin: 0;">Thông tin Dự án & Các bên tham gia</h3>
            <div style="font-size: 0.78rem; color: var(--text-muted); margin-top: 2px;">
              Dữ liệu này được dùng chung cho biên bản nghiệm thu, checklist và hồ sơ chất lượng.
              ${cfg.updatedAt ? `Cập nhật lần cuối: ${new Date(cfg.updatedAt).toLocaleString('vi-VN')}` : ''}
            </div>
          </div>
          <button type="button" id="qaqc-btn-save-settings" class="button button-primary">
            <i class="fa-solid fa-floppy-disk"></i> Lưu cài đặt dự án
          </button>
        </div>

        <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 14px;">
          <div class="form-group">
            <label class="form-label" style="font-size:0.82rem; font-weight:600;">Mã dự án</label>
            <input type="text" id="qaqc-cfg-code" class="form-control" value="${escapeHtml(cfg.projectCode)}" placeholder="VD: CHC1">
          </div>
          <div class="form-group">
            <label class="form-label" style="font-size:0.82rem; font-weight:600;">Tên dự án <span style="color:var(--danger);">*</span></label>
            <input type="text" id="qaqc-cfg-name" class="form-control" value="${escapeHtml(cfg.projectName)}" placeholder="Nhập tên dự án">
          </div>
          <div class="form-group">
            <label class="form-label" style="font-size:0.82rem; font-weight:600;">Phạm vi / Hạng mục chính</label>
            <input type="text" id="qaqc-cfg-scope" class="form-control" value="${escapeHtml(cfg.projectScope)}" placeholder="VD: Cung cấp, lắp đặt nội thất...">
          </div>
          <div class="form-group">
            <label class="form-label" style="font-size:0.82rem; font-weight:600;">Ngày bắt đầu thi công</label>
            <input type="date" id="qaqc-cfg-start-date" class="form-control" value="${escapeHtml(cfg.startDate)}">
          </div>
          <div class="form-group">
            <label class="form-label" style="font-size:0.82rem; font-weight:600;">Ngày kết thúc dự kiến</label>
            <input type="date" id="qaqc-cfg-end-date" class="form-control" value="${escapeHtml(cfg.endDate)}">
          </div>
          <div class="form-group" style="grid-column: 1 / -1;">
            <label class="form-label" style="font-size:0.82rem; font-weight:600;">Địa điểm xây dựng</label>
            <input type="text" id="qaqc-cfg-location" class="form-control" value="${escapeHtml(cfg.location)}" placeholder="Địa chỉ / Khu đất thực hiện dự án">
          </div>
          <div class="form-group">
            <label class="form-label" style="font-size:0.82rem; font-weight:600;">Chủ đầu tư</label>
            <input type="text" id="qaqc-cfg-investor" class="form-control" value="${escapeHtml(cfg.investor)}" placeholder="Tên Chủ đầu tư">
          </div>
          <div class="form-group">
            <label class="form-label" style="font-size:0.82rem; font-weight:600;">Tư vấn giám sát (TVGS)</label>
            <input type="text" id="qaqc-cfg-tvgs" class="form-control" value="${escapeHtml(cfg.supervisionConsultant)}" placeholder="Tên đơn vị Tư vấn giám sát">
          </div>
          <div class="form-group">
            <label class="form-label" style="font-size:0.82rem; font-weight:600;">Tổng thầu / Đơn vị thực hiện</label>
            <input type="text" id="qaqc-cfg-general-contractor" class="form-control" value="${escapeHtml(cfg.generalContractor)}" placeholder="Tên Tổng thầu">
          </div>
          <div class="form-group">
            <label class="form-label" style="font-size:0.82rem; font-weight:600;">Ban ĐHDA / Đơn vị quản lý</label>
            <input type="text" id="qaqc-cfg-board" class="form-control" value="${escapeHtml(cfg.managementBoard)}" placeholder="VD: Ban ĐHDA Westlake Residential">
          </div>
          <div class="form-group">
            <label class="form-label" style="font-size:0.82rem; font-weight:600;">Phụ trách QA/QC dự án</label>
            <input type="text" id="qaqc-cfg-lead" class="form-control" value="${escapeHtml(cfg.qaqcLead)}" placeholder="Họ tên phụ trách chất lượng">
          </div>
        </div>

        <div style="margin-top: 16px; padding-top: 14px; border-top: 1px dashed var(--border);">
          <div style="font-size:0.86rem; font-weight:700; margin-bottom:10px; color:var(--text-main);">
            <i class="fa-solid fa-signature" style="color:var(--primary); margin-right:6px;"></i>
            Logo & Thành phần ký hồ sơ của Chủ đầu tư, TVGS & Tổng thầu
          </div>
          <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); gap:12px;">
            ${this.renderPartySignersBoxHtml('investorSigners', 'investorLogo', 'Đại diện Chủ đầu tư', cfg.investorLogo, cfg.investorSigners)}
            ${this.renderPartySignersBoxHtml('tvgsSigners', 'tvgsLogo', 'Đại diện Tư vấn giám sát (TVGS)', cfg.tvgsLogo, cfg.tvgsSigners)}
            ${this.renderPartySignersBoxHtml('generalContractorSigners', 'generalContractorLogo', 'Đại diện Tổng thầu', cfg.generalContractorLogo, cfg.generalContractorSigners)}
          </div>
        </div>

        <div style="margin-top: 22px; padding-top: 16px; border-top: 1px solid var(--border);">
          <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom: 10px;">
            <div>
              <h4 style="font-size: 0.95rem; font-weight: 700; margin: 0;">Danh sách Các nhà thầu tham gia (${(cfg.contractors || []).length})</h4>
              <div style="font-size: 0.78rem; color: var(--text-muted);">Tự động trích xuất từ hợp đồng Nhóm B trong Quản lý Dự án hoặc thêm/chỉnh sửa thủ công.</div>
            </div>
            <div style="display:flex; gap:8px; flex-wrap:wrap;">
              ${selectedCpmsId ? `
                <button type="button" id="qaqc-btn-refresh-contractors" class="button button-outline" style="padding:5px 10px; font-size:0.8rem;">
                  <i class="fa-solid fa-arrows-rotate"></i> Nạp lại nhà thầu từ CPMS
                </button>
              ` : ''}
              <button type="button" id="qaqc-btn-add-contractor" class="button button-outline" style="padding:5px 12px; font-size:0.8rem;">
                <i class="fa-solid fa-plus"></i> Thêm nhà thầu
              </button>
            </div>
          </div>

          <div style="overflow-x:auto;">
            <table class="data-table" style="width:100%; border-collapse:collapse;">
              <thead>
                <tr>
                  <th style="width:46px; text-align:center;">STT</th>
                  <th style="min-width:200px;">Tên nhà thầu</th>
                  <th style="width:115px; text-align:center;">Logo</th>
                  <th style="min-width:160px;">Số hợp đồng</th>
                  <th style="min-width:200px;">Gói thầu / Phạm vi công việc</th>
                  <th style="min-width:290px;">Đại diện ký hồ sơ & Chức danh</th>
                  <th style="width:54px; text-align:center;">Xóa</th>
                </tr>
              </thead>
              <tbody>
                ${contractorRowsHtml}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    `;
  }

  collectDraftFromDom() {
    if (!this.draftConfig) {
      this.draftConfig = this.normalizeProjectConfig(this.data.projectSettings);
    }
    const val = (id) => {
      const el = document.getElementById(id);
      return el ? el.value.trim() : undefined;
    };
    const code = val('qaqc-cfg-code');
    const name = val('qaqc-cfg-name');
    const scope = val('qaqc-cfg-scope');
    const startDate = val('qaqc-cfg-start-date');
    const endDate = val('qaqc-cfg-end-date');
    const location = val('qaqc-cfg-location');
    const investor = val('qaqc-cfg-investor');
    const tvgs = val('qaqc-cfg-tvgs');
    const generalContractor = val('qaqc-cfg-general-contractor');
    const managementBoard = val('qaqc-cfg-board');
    const qaqcLead = val('qaqc-cfg-lead');

    if (code !== undefined) this.draftConfig.projectCode = code;
    if (name !== undefined) this.draftConfig.projectName = name;
    if (scope !== undefined) this.draftConfig.projectScope = scope;
    if (startDate !== undefined) this.draftConfig.startDate = startDate;
    if (endDate !== undefined) this.draftConfig.endDate = endDate;
    if (location !== undefined) this.draftConfig.location = location;
    if (investor !== undefined) this.draftConfig.investor = investor;
    if (tvgs !== undefined) this.draftConfig.supervisionConsultant = tvgs;
    if (generalContractor !== undefined) this.draftConfig.generalContractor = generalContractor;
    if (managementBoard !== undefined) this.draftConfig.managementBoard = managementBoard;
    if (qaqcLead !== undefined) this.draftConfig.qaqcLead = qaqcLead;

    ['investorSigners', 'tvgsSigners', 'generalContractorSigners'].forEach((groupKey) => {
      const partyRows = document.querySelectorAll(`#qaqc-module-root .qaqc-party-signer-row[data-party-group="${groupKey}"]`);
      if (partyRows.length > 0 || document.querySelector(`#qaqc-module-root .qaqc-btn-add-party-signer[data-party-group="${groupKey}"]`)) {
        const nextList = [];
        partyRows.forEach((row) => {
          const sName = row.querySelector('.qaqc-party-signer-name')?.value ?? '';
          const sTitle = row.querySelector('.qaqc-party-signer-title')?.value ?? '';
          nextList.push({ name: sName, title: sTitle });
        });
        this.draftConfig[groupKey] = nextList;
      }
    });

    const rows = document.querySelectorAll('#qaqc-module-root tr[data-ctr-idx]');
    if (rows.length > 0) {
      rows.forEach((tr) => {
        const idx = Number(tr.getAttribute('data-ctr-idx'));
        const item = this.draftConfig.contractors[idx];
        if (!item) return;
        tr.querySelectorAll('.qaqc-ctr-input').forEach((inp) => {
          const f = inp.getAttribute('data-field');
          if (f) item[f] = inp.value;
        });
        const signerRows = tr.querySelectorAll('.qaqc-ctr-signer-row');
        const nextSigners = [];
        signerRows.forEach((sr) => {
          nextSigners.push({
            name: sr.querySelector('.qaqc-ctr-signer-name')?.value ?? '',
            title: sr.querySelector('.qaqc-ctr-signer-title')?.value ?? '',
          });
        });
        item.signers = nextSigners;
      });
    }
  }

  collectPrintSettingsFromDom() {
    if (!this.data.printSettings) this.data.printSettings = {};
    const val = (id) => document.getElementById(id)?.value;
    if (val('hscl-ps-company') !== undefined) this.data.printSettings.companyHeader = val('hscl-ps-company').trim();
    if (val('hscl-ps-sub') !== undefined) this.data.printSettings.subHeader = val('hscl-ps-sub').trim();
    if (val('hscl-ps-city') !== undefined) this.data.printSettings.cityName = val('hscl-ps-city').trim();
    if (val('hscl-ps-prefix') !== undefined) this.data.printSettings.docPrefix = val('hscl-ps-prefix').trim();
    if (val('hscl-ps-preparer') !== undefined) this.data.printSettings.preparerName = val('hscl-ps-preparer').trim();
    if (val('hscl-ps-tvgs') !== undefined) this.data.printSettings.tvgsName = val('hscl-ps-tvgs').trim();
    if (val('hscl-ps-director') !== undefined) this.data.printSettings.directorName = val('hscl-ps-director').trim();
    const logoChk = document.getElementById('hscl-ps-logos');
    if (logoChk) this.data.printSettings.showLogos = !!logoChk.checked;
  }

  render() {
    const root = document.getElementById('qaqc-module-root');
    if (!root) return;

    const prevNav = root.querySelector('.hscl-nav-scroll');
    if (prevNav) this.navScrollLeft = prevNav.scrollLeft;
    const prevSetNav = root.querySelector('.hscl-settings-nav');
    if (prevSetNav) this.settingsNavScrollLeft = prevSetNav.scrollLeft;

    const flatTabs = HSCL_SIDEBAR_GROUPS.flatMap((g) => g.items);
    const currentItem = flatTabs.find((x) => x.id === this.activeTab);

    let contentHtml = '';
    if (this.activeTab === 'overview') {
      contentHtml = renderHsclOverview(this);
    } else if (this.activeTab === 'my-tasks') {
      contentHtml = renderMyTasks(this);
    } else if (this.activeTab === 'submissions') {
      contentHtml = renderSubmissions(this);
    } else if (this.activeTab === 'materials') {
      contentHtml = renderMaterials(this);
    } else if (this.activeTab === 'acceptance') {
      contentHtml = renderAcceptance(this);
    } else if (this.activeTab === 'minutes-index') {
      contentHtml = renderMinutesIndex(this);
    } else if (this.activeTab === 'tests') {
      contentHtml = renderTests(this);
    } else if (this.activeTab === 'ncr') {
      contentHtml = renderNcr(this);
    } else if (this.activeTab === 'schedule') {
      contentHtml = renderSchedule(this);
    } else if (this.activeTab === 'drawings') {
      contentHtml = renderDrawings(this, false);
    } else if (this.activeTab === 'drawings-index') {
      contentHtml = renderDrawings(this, true);
    } else if (this.activeTab === 'site-team') {
      contentHtml = renderSiteTeam(this);
    } else if (this.activeTab === 'daily-log') {
      contentHtml = renderDailyLog(this);
    } else if (this.activeTab === 'standards') {
      contentHtml = renderStandards(this);
    } else if (this.activeTab === 'templates') {
      contentHtml = renderTemplates(this);
    } else if (this.activeTab === 'audit-log') {
      contentHtml = renderAuditLog(this);
    } else if (this.activeTab === 'settings') {
      contentHtml = renderHsclSettings(this);
    } else {
      contentHtml = renderHsclOverview(this);
    }

    root.innerHTML = renderHsclShell(this, contentHtml);
    const nextNav = root.querySelector('.hscl-nav-scroll');
    if (nextNav && this.navScrollLeft) nextNav.scrollLeft = this.navScrollLeft;
    const nextSetNav = root.querySelector('.hscl-settings-nav');
    if (nextSetNav && this.settingsNavScrollLeft) nextSetNav.scrollLeft = this.settingsNavScrollLeft;
    this.bindEvents(root);
  }

  bindEvents(root) {
    if (!this._globalShortcutsBound) {
      this._globalShortcutsBound = true;
      document.addEventListener('keydown', (e) => {
        const qaqcView = document.getElementById('view-qaqc');
        if (!qaqcView || qaqcView.classList.contains('hidden')) return;
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
          e.preventDefault();
          openGlobalSearchModal(this);
        }
      });
    }

    // Toggle sidebar drawer của MAIO
    root.querySelectorAll('.btn-side-menu-toggle').forEach((btn) => {
      btn.addEventListener('click', () => {
        document.getElementById('mobile-menu-drawer')?.classList.toggle('hidden');
      });
    });

    // Thu gọn / mở rộng sidebar Sổ HSCL
    root.querySelector('#hscl-btn-collapse-sidebar')?.addEventListener('click', () => {
      this.sidebarCollapsed = !this.sidebarCollapsed;
      root.querySelector('#hscl-shell')?.classList.toggle('sidebar-collapsed', this.sidebarCollapsed);
    });

    // Nút chuyển theme Sáng / Tối bên trong topbar Sổ HSCL
    root.querySelectorAll('.js-theme-toggle').forEach((btn) => {
      btn.addEventListener('click', () => {
        window.app?.toggleTheme?.();
        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        root.querySelectorAll('.js-theme-toggle-icon').forEach((ic) => {
          ic.className = `fa-solid ${isDark ? 'fa-sun' : 'fa-moon'} js-theme-toggle-icon`;
        });
        root.querySelectorAll('.js-theme-toggle-label').forEach((lb) => {
          lb.textContent = isDark ? 'Sáng' : 'Tối';
        });
      });
    });

    // Đồng bộ Drive
    root.querySelector('#hscl-btn-sync-drive')?.addEventListener('click', async () => {
      await this.syncToDrive({ silent: false });
    });

    // Tìm kiếm nhanh Ctrl+K
    root.querySelector('#hscl-btn-global-search')?.addEventListener('click', () => {
      openGlobalSearchModal(this);
    });

    // Ghi nhớ vị trí cuộn ngang tab bar & hỗ trợ kéo chuột / lăn chuột / nút mũi tên
    const navEl = root.querySelector('.hscl-nav-scroll');
    let suppressTabClick = false;
    if (navEl) {
      navEl.addEventListener('scroll', () => {
        this.navScrollLeft = navEl.scrollLeft;
      }, { passive: true });

      navEl.addEventListener('wheel', (e) => {
        if (Math.abs(e.deltaY) > Math.abs(e.deltaX)) {
          e.preventDefault();
          navEl.scrollLeft += e.deltaY;
        }
      }, { passive: false });

      let isDown = false;
      let startX = 0;
      let startScrollLeft = 0;
      let movedDist = 0;
      navEl.addEventListener('mousedown', (e) => {
        if (e.button !== 0) return;
        isDown = true;
        movedDist = 0;
        startX = e.pageX;
        startScrollLeft = navEl.scrollLeft;
        navEl.classList.add('is-dragging');
      });
      const onMouseMove = (e) => {
        if (!isDown) return;
        const dx = e.pageX - startX;
        movedDist = Math.abs(dx);
        if (movedDist > 4) navEl.scrollLeft = startScrollLeft - dx;
      };
      const onMouseUp = () => {
        if (!isDown) return;
        isDown = false;
        navEl.classList.remove('is-dragging');
        if (movedDist > 5) {
          suppressTabClick = true;
          setTimeout(() => { suppressTabClick = false; }, 60);
        }
      };
      if (this._navDragMove) window.removeEventListener('mousemove', this._navDragMove);
      if (this._navDragUp) window.removeEventListener('mouseup', this._navDragUp);
      this._navDragMove = onMouseMove;
      this._navDragUp = onMouseUp;
      window.addEventListener('mousemove', onMouseMove);
      window.addEventListener('mouseup', onMouseUp);
    }

    root.querySelector('#hscl-nav-prev')?.addEventListener('click', () => {
      navEl?.scrollBy({ left: -240, behavior: 'smooth' });
    });
    root.querySelector('#hscl-nav-next')?.addEventListener('click', () => {
      navEl?.scrollBy({ left: 240, behavior: 'smooth' });
    });

    const setNavEl = root.querySelector('.hscl-settings-nav');
    setNavEl?.addEventListener('scroll', () => {
      this.settingsNavScrollLeft = setNavEl.scrollLeft;
    }, { passive: true });

    // Chuyển tab sidebar Sổ HSCL
    root.querySelectorAll('[data-hscl-tab]').forEach((btn) => {
      btn.addEventListener('click', () => {
        if (suppressTabClick) return;
        if (navEl) this.navScrollLeft = navEl.scrollLeft;
        if (this.activeTab === 'settings') {
          if (this.settingsSubTab === 'project') this.collectDraftFromDom();
          if (this.settingsSubTab === 'print') this.collectPrintSettingsFromDom();
        }
        this.activeTab = btn.getAttribute('data-hscl-tab') || 'overview';
        this.render();
      });
    });

    // Đổi dự án trên topbar
    root.querySelector('#hscl-topbar-project-select')?.addEventListener('change', async (e) => {
      const val = e.target.value;
      if (!val) return;
      if (val.startsWith('cpms:')) {
        const pid = val.slice(5);
        const extracted = await this.extractProjectInfoFromCpms(pid);
        if (!extracted) return;
        const cfg = this.normalizeProjectConfig(extracted);
        this.data.activeProjectId = pid;
        this.data.projectSettings = cfg;
        this.draftConfig = this.normalizeProjectConfig(cfg);
        if (!this.data.projectsById) this.data.projectsById = {};
        this.data.projectsById[pid] = this.normalizeProjectConfig(cfg);
        this.addAuditLog('Nạp dự án từ CPMS', cfg.projectName);
        this.saveLocal();
        this.render();
        this.showToast(`Đã nạp dự án "${cfg.projectName}" từ Quản lý Dự án.`, 'success');
      } else {
        const saved = this.data.projectsById?.[val];
        if (!saved) return;
        this.data.activeProjectId = val;
        this.data.projectSettings = this.normalizeProjectConfig(saved);
        this.draftConfig = this.normalizeProjectConfig(saved);
        this.saveLocal();
        this.render();
        this.showToast(`Đã chuyển sang dự án "${saved.projectName}".`, 'success');
      }
    });

    // Nút + Dự án mới trên topbar -> mở Cài đặt Dự án & các bên với form trống
    root.querySelector('#hscl-btn-new-project')?.addEventListener('click', () => {
      this.draftConfig = createEmptyProjectConfig();
      this.activeTab = 'settings';
      this.settingsSubTab = 'project';
      this.render();
      this.showToast('Nhập thông tin dự án mới hoặc chọn từ Quản lý Dự án bên dưới.', 'info');
    });

    // Mở Báo cáo tổng hợp từ Tổng quan
    root.querySelector('#hscl-btn-open-report')?.addEventListener('click', () => {
      openSummaryReportModal(this);
    });

    root.querySelectorAll('.qaqc-go-settings-btn').forEach((btn) => {
      btn.addEventListener('click', async () => {
        await this.loadCpmsProjectsList();
        this.activeTab = 'settings';
        this.settingsSubTab = 'project';
        this.render();
      });
    });

    if (this.activeTab === 'my-tasks') bindMyTasks(this, root);
    else if (this.activeTab === 'submissions') bindSubmissions(this, root);
    else if (this.activeTab === 'materials') bindMaterials(this, root);
    else if (this.activeTab === 'acceptance') bindAcceptance(this, root);
    else if (this.activeTab === 'minutes-index') bindMinutesIndex(this, root);
    else if (this.activeTab === 'tests') bindTests(this, root);
    else if (this.activeTab === 'ncr') bindNcr(this, root);
    else if (this.activeTab === 'schedule') bindSchedule(this, root);
    else if (this.activeTab === 'drawings' || this.activeTab === 'drawings-index') bindDrawings(this, root);
    else if (this.activeTab === 'site-team') bindSiteTeam(this, root);
    else if (this.activeTab === 'daily-log') bindDailyLog(this, root);
    else if (this.activeTab === 'standards') bindStandards(this, root);
    else if (this.activeTab === 'templates') bindTemplates(this, root);
    else if (this.activeTab === 'audit-log') bindAuditLog(this, root);

    if (this.activeTab !== 'settings') return;

    // Chuyển sub-tab trong Cài đặt
    root.querySelectorAll('[data-hscl-settings-tab]').forEach((btn) => {
      btn.addEventListener('click', () => {
        if (this.settingsSubTab === 'project') this.collectDraftFromDom();
        if (this.settingsSubTab === 'print') this.collectPrintSettingsFromDom();
        this.settingsSubTab = btn.getAttribute('data-hscl-settings-tab') || 'project';
        this.render();
      });
    });

    // Sub-tab Khu vực / hạng mục
    root.querySelector('#hscl-btn-add-area')?.addEventListener('click', () => {
      const inp = root.querySelector('#hscl-new-area-name');
      const name = String(inp?.value || '').trim();
      if (!name) {
        this.showToast('Vui lòng nhập tên khu vực / hạng mục.', 'warning');
        return;
      }
      if (!Array.isArray(this.data.areas)) this.data.areas = [];
      this.data.areas.push({ id: `AREA-${Date.now()}`, name, note: '' });
      this.addAuditLog('Thêm khu vực', name);
      this.saveLocal();
      this.render();
    });
    root.querySelectorAll('.hscl-area-name-inp').forEach((inp) => {
      inp.addEventListener('change', () => {
        const idx = Number(inp.getAttribute('data-area-idx'));
        if (this.data.areas?.[idx]) {
          this.data.areas[idx].name = inp.value.trim();
          this.saveLocal();
        }
      });
    });
    root.querySelectorAll('.hscl-area-note-inp').forEach((inp) => {
      inp.addEventListener('change', () => {
        const idx = Number(inp.getAttribute('data-area-idx'));
        if (this.data.areas?.[idx]) {
          this.data.areas[idx].note = inp.value.trim();
          this.saveLocal();
        }
      });
    });
    root.querySelectorAll('.hscl-btn-del-area').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-area-idx'));
        if (!Number.isNaN(idx)) {
          this.data.areas.splice(idx, 1);
          this.saveLocal();
          this.render();
        }
      });
    });

    // Sub-tab Dữ liệu dùng chung (Công tác & mẫu kiểm tra)
    root.querySelector('#hscl-shared-search')?.addEventListener('input', (e) => {
      this.sharedWorkSearch = e.target.value;
      this.render();
      const el = document.getElementById('hscl-shared-search');
      if (el) { el.focus(); el.setSelectionRange(el.value.length, el.value.length); }
    });
    root.querySelector('#hscl-btn-shared-all')?.addEventListener('click', () => {
      (this.data.sharedWorks || []).forEach((w) => { w.enabled = true; });
      this.saveLocal();
      this.render();
    });
    root.querySelector('#hscl-btn-shared-none')?.addEventListener('click', () => {
      (this.data.sharedWorks || []).forEach((w) => { w.enabled = false; });
      this.saveLocal();
      this.render();
    });
    root.querySelector('#hscl-btn-add-shared-work')?.addEventListener('click', () => {
      const name = prompt('Nhập tên công tác mới:');
      if (!name || !name.trim()) return;
      const itemsRaw = prompt('Nhập các nội dung kiểm tra (cách nhau bởi dấu chấm phẩy ;):', 'Kiểm tra vật liệu đầu vào; Kiểm tra kích thước lắp đặt');
      const items = String(itemsRaw || '').split(';').map((s) => s.trim()).filter(Boolean);
      if (!Array.isArray(this.data.sharedWorks)) this.data.sharedWorks = [];
      this.data.sharedWorks.unshift({ id: `WRK-${Date.now()}`, name: name.trim(), enabled: true, items });
      this.saveLocal();
      this.render();
    });
    root.querySelectorAll('.hscl-shared-chk').forEach((chk) => {
      chk.addEventListener('change', () => {
        const idx = Number(chk.getAttribute('data-work-idx'));
        if (this.data.sharedWorks?.[idx]) {
          this.data.sharedWorks[idx].enabled = !!chk.checked;
          this.saveLocal();
          this.render();
        }
      });
    });
    root.querySelectorAll('.hscl-btn-edit-shared-work').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-work-idx'));
        const w = this.data.sharedWorks?.[idx];
        if (!w) return;
        const nextName = prompt('Tên công tác:', w.name);
        if (nextName === null) return;
        const nextItems = prompt('Nội dung kiểm tra (cách nhau bởi dấu ;):', (w.items || []).join('; '));
        if (nextName.trim()) w.name = nextName.trim();
        if (nextItems !== null) w.items = nextItems.split(';').map((s) => s.trim()).filter(Boolean);
        this.saveLocal();
        this.render();
      });
    });
    root.querySelectorAll('.hscl-btn-del-shared-work').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-work-idx'));
        if (!Number.isNaN(idx) && confirm('Xóa công tác này khỏi thư viện dùng chung?')) {
          this.data.sharedWorks.splice(idx, 1);
          this.saveLocal();
          this.render();
        }
      });
    });

    // Sub-tab Phân quyền
    root.querySelectorAll('.hscl-perm-chk').forEach((chk) => {
      chk.addEventListener('change', () => {
        const rIdx = Number(chk.getAttribute('data-role-idx'));
        const key = chk.getAttribute('data-perm-key');
        if (this.data.permissions?.[rIdx] && key) {
          this.data.permissions[rIdx][key] = !!chk.checked;
          this.saveLocal();
        }
      });
    });
    root.querySelectorAll('.hscl-btn-pick-role-modules').forEach((btn) => {
      btn.addEventListener('click', () => {
        openRoleModulesPicker(this, Number(btn.getAttribute('data-role-idx')));
      });
    });
    root.querySelector('#hscl-btn-add-access-user')?.addEventListener('click', () => {
      const name = String(root.querySelector('#hscl-new-user-name')?.value || '').trim();
      if (!name) return;
      if (!Array.isArray(this.data.accessUsers)) this.data.accessUsers = [];
      this.data.accessUsers.push({ id: `USR-${Date.now()}`, name, roleId: 'site_cmd', status: 'Đã duyệt' });
      this.saveLocal();
      this.render();
    });
    root.querySelectorAll('.hscl-user-role-sel').forEach((sel) => {
      sel.addEventListener('change', () => {
        const idx = Number(sel.getAttribute('data-user-idx'));
        if (this.data.accessUsers?.[idx]) {
          this.data.accessUsers[idx].roleId = sel.value;
          this.saveLocal();
        }
      });
    });
    root.querySelectorAll('.hscl-btn-del-access-user').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-user-idx'));
        if (!Number.isNaN(idx)) {
          this.data.accessUsers.splice(idx, 1);
          this.saveLocal();
          this.render();
        }
      });
    });

    // Sub-tab Sao lưu & Khôi phục + Bảo trì dữ liệu
    root.querySelector('#hscl-btn-export-backup')?.addEventListener('click', () => {
      this.data.lastBackupAt = new Date().toISOString().slice(0, 10);
      this.saveLocal();
      const blob = new Blob([JSON.stringify(this.data, null, 2)], { type: 'application/json' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = `MAIO_HSCL_Backup_${new Date().toISOString().slice(0, 10)}.json`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 1500);
      this.render();
      this.showToast('Đã tải bản sao lưu dữ liệu Sổ HSCL (JSON).', 'success');
    });
    root.querySelector('#hscl-inp-restore-backup')?.addEventListener('change', async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      try {
        const text = await file.text();
        const parsed = JSON.parse(text);
        this.data = this.normalizeData(parsed);
        this.draftConfig = this.normalizeProjectConfig(this.data.projectSettings);
        this.addAuditLog('Khôi phục dữ liệu từ file JSON', file.name);
        this.saveLocal();
        this.render();
        this.showToast('Đã khôi phục dữ liệu Sổ HSCL thành công!', 'success');
      } catch (err) {
        this.showToast(`File sao lưu không hợp lệ: ${err.message}`, 'error');
      }
    });
    root.querySelectorAll('.hscl-btn-maint').forEach((btn) => {
      btn.addEventListener('click', () => {
        const mode = btn.getAttribute('data-maint');
        this.addAuditLog('Bảo trì dữ liệu', mode || '');
        this.saveLocal();
        this.showToast('Đã kiểm tra & chuẩn hóa dữ liệu thành công.', 'success');
      });
    });

    root.querySelector('#qaqc-btn-reload-cpms')?.addEventListener('click', async () => {
      this.collectDraftFromDom();
      await this.loadCpmsProjectsList();
      this.render();
      this.showToast(`Đã tải danh sách ${this.cpmsProjects.length} dự án từ Quản lý Dự án.`, 'info');
    });

    const handleImportFromCpms = async () => {
      const sel = root.querySelector('#qaqc-cpms-project-select');
      const pid = sel?.value;
      if (!pid) {
        this.showToast('Vui lòng chọn một dự án trong danh sách.', 'warning');
        return;
      }
      this.collectDraftFromDom();
      const extracted = await this.extractProjectInfoFromCpms(pid);
      if (!extracted) {
        this.showToast('Không tìm thấy thông tin dự án đã chọn.', 'error');
        return;
      }
      this.draftConfig = this.normalizeProjectConfig({
        ...this.draftConfig,
        ...extracted,
      });
      this.render();
      this.showToast(`Đã lấy thông tin dự án "${extracted.projectName}" (${extracted.contractors.length} nhà thầu). Hãy kiểm tra và bấm Lưu cài đặt.`, 'success');
    };

    root.querySelector('#qaqc-btn-import-cpms')?.addEventListener('click', handleImportFromCpms);
    root.querySelector('#qaqc-cpms-project-select')?.addEventListener('change', async (e) => {
      if (e.target.value) await handleImportFromCpms();
    });

    root.querySelector('#qaqc-btn-refresh-contractors')?.addEventListener('click', async () => {
      this.collectDraftFromDom();
      const pid = this.draftConfig?.sourceProjectId;
      if (!pid) return;
      const extracted = await this.extractProjectInfoFromCpms(pid);
      if (!extracted) return;
      this.draftConfig.contractors = extracted.contractors;
      this.render();
      this.showToast(`Đã nạp lại ${extracted.contractors.length} nhà thầu từ Quản lý Dự án.`, 'info');
    });

    root.querySelectorAll('.qaqc-btn-add-party-signer').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.collectDraftFromDom();
        const groupKey = btn.getAttribute('data-party-group');
        if (!groupKey) return;
        if (!Array.isArray(this.draftConfig[groupKey])) this.draftConfig[groupKey] = [];
        this.draftConfig[groupKey].push({ name: '', title: '' });
        this.render();
      });
    });

    root.querySelectorAll('.qaqc-btn-del-party-signer').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.collectDraftFromDom();
        const groupKey = btn.getAttribute('data-party-group');
        const sIdx = Number(btn.getAttribute('data-signer-idx'));
        if (groupKey && Array.isArray(this.draftConfig[groupKey]) && !Number.isNaN(sIdx)) {
          this.draftConfig[groupKey].splice(sIdx, 1);
          this.render();
        }
      });
    });

    root.querySelectorAll('.qaqc-party-logo-input').forEach((inp) => {
      inp.addEventListener('change', async (e) => {
        const file = e.target.files?.[0];
        const logoKey = inp.getAttribute('data-logo-key');
        if (!file || !logoKey) return;
        this.collectDraftFromDom();
        try {
          this.draftConfig[logoKey] = await compressLogoFile(file);
          this.render();
          this.showToast('Đã tải lên logo công ty.', 'success');
        } catch (err) {
          this.showToast(err.message || 'Không thể tải ảnh logo.', 'error');
        }
      });
    });

    root.querySelectorAll('.qaqc-btn-del-party-logo').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.collectDraftFromDom();
        const logoKey = btn.getAttribute('data-logo-key');
        if (logoKey) {
          this.draftConfig[logoKey] = '';
          this.render();
        }
      });
    });

    root.querySelectorAll('.qaqc-ctr-logo-input').forEach((inp) => {
      inp.addEventListener('change', async (e) => {
        const file = e.target.files?.[0];
        const ctrIdx = Number(inp.getAttribute('data-ctr-idx'));
        const item = this.draftConfig.contractors?.[ctrIdx];
        if (!file || !item) return;
        this.collectDraftFromDom();
        try {
          this.draftConfig.contractors[ctrIdx].logo = await compressLogoFile(file);
          this.render();
          this.showToast('Đã tải lên logo nhà thầu.', 'success');
        } catch (err) {
          this.showToast(err.message || 'Không thể tải ảnh logo.', 'error');
        }
      });
    });

    root.querySelectorAll('.qaqc-btn-del-ctr-logo').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.collectDraftFromDom();
        const ctrIdx = Number(btn.getAttribute('data-ctr-idx'));
        if (this.draftConfig.contractors?.[ctrIdx]) {
          this.draftConfig.contractors[ctrIdx].logo = '';
          this.render();
        }
      });
    });

    root.querySelector('#qaqc-btn-add-contractor')?.addEventListener('click', () => {
      this.collectDraftFromDom();
      this.draftConfig.contractors.push({
        id: `CTR-${Date.now()}`,
        name: '',
        contractNo: '',
        scope: '',
        logo: '',
        signers: [],
      });
      this.render();
    });

    root.querySelectorAll('.qaqc-btn-add-ctr-signer').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.collectDraftFromDom();
        const ctrIdx = Number(btn.getAttribute('data-ctr-idx'));
        const item = this.draftConfig.contractors[ctrIdx];
        if (!item) return;
        if (!Array.isArray(item.signers)) item.signers = [];
        item.signers.push({ name: '', title: '' });
        this.render();
      });
    });

    root.querySelectorAll('.qaqc-btn-del-ctr-signer').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.collectDraftFromDom();
        const ctrIdx = Number(btn.getAttribute('data-ctr-idx'));
        const sIdx = Number(btn.getAttribute('data-signer-idx'));
        const item = this.draftConfig.contractors[ctrIdx];
        if (item && Array.isArray(item.signers) && !Number.isNaN(sIdx)) {
          item.signers.splice(sIdx, 1);
          this.render();
        }
      });
    });

    root.querySelectorAll('.qaqc-btn-del-ctr').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.collectDraftFromDom();
        const idx = Number(btn.getAttribute('data-idx'));
        if (!Number.isNaN(idx)) {
          this.draftConfig.contractors.splice(idx, 1);
          this.render();
        }
      });
    });

    root.querySelectorAll('.qaqc-saved-prj-pill').forEach((btn) => {
      btn.addEventListener('click', () => {
        const key = btn.getAttribute('data-prj-key');
        const saved = this.data.projectsById?.[key];
        if (!saved) return;
        this.data.activeProjectId = key;
        this.data.projectSettings = this.normalizeProjectConfig(saved);
        this.draftConfig = this.normalizeProjectConfig(saved);
        this.saveLocal();
        this.render();
        this.showToast(`Đã chuyển sang dự án QA/QC "${saved.projectName}".`, 'success');
      });
    });

    root.querySelector('#qaqc-btn-save-settings')?.addEventListener('click', async () => {
      if (this.settingsSubTab === 'print') {
        this.collectPrintSettingsFromDom();
        this.addAuditLog('Cập nhật thông tin in biểu mẫu', this.data.printSettings?.companyHeader || '');
        this.saveLocal();
        this.render();
        this.showToast('Đã lưu thông tin in biểu mẫu!', 'success');
        return;
      }
      if (this.settingsSubTab !== 'project') {
        this.addAuditLog('Lưu cài đặt Sổ HSCL', this.settingsSubTab);
        this.saveLocal();
        this.render();
        this.showToast('Đã lưu cài đặt thành công!', 'success');
        return;
      }
      this.collectDraftFromDom();
      if (!this.draftConfig.projectName) {
        this.showToast('Vui lòng nhập Tên dự án trước khi lưu.', 'warning');
        return;
      }
      const cleanSigners = (arr) => (arr || [])
        .map((s) => ({ name: String(s?.name || '').trim(), title: String(s?.title || '').trim() }))
        .filter((s) => s.name || s.title);
      this.draftConfig.investorSigners = cleanSigners(this.draftConfig.investorSigners);
      this.draftConfig.tvgsSigners = cleanSigners(this.draftConfig.tvgsSigners);
      this.draftConfig.generalContractorSigners = cleanSigners(this.draftConfig.generalContractorSigners);
      this.draftConfig.contractors = (this.draftConfig.contractors || [])
        .filter((c) => c.name.trim() || c.scope.trim() || c.contractNo.trim())
        .map((c) => ({ ...c, signers: cleanSigners(c.signers) }));
      this.draftConfig.updatedAt = new Date().toISOString();

      const key = this.draftConfig.sourceProjectId || this.draftConfig.projectCode || this.draftConfig.projectName;
      this.data.activeProjectId = key;
      this.data.projectSettings = this.normalizeProjectConfig(this.draftConfig);
      if (!this.data.projectsById || typeof this.data.projectsById !== 'object') {
        this.data.projectsById = {};
      }
      this.data.projectsById[key] = this.normalizeProjectConfig(this.draftConfig);

      this.addAuditLog('Lưu cài đặt dự án', this.draftConfig.projectName);
      this.saveLocal();
      this.render();
      this.showToast('Đã lưu cài đặt dự án cho Quản lý Chất lượng!', 'success');
    });
  }
}

export const qaqcManager = new QaqcManager();
window.__MAIO_QAQC__ = qaqcManager;
