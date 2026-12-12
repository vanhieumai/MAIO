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
    location: '',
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
    this.activeTab = 'checklists'; // checklists | materials | ncr | settings
    this.data = this.createDefaultData();
    this.cpmsProjects = [];
    this.draftConfig = null;
    this._autoSyncTimer = null;
  }

  createDefaultData() {
    return {
      updatedAt: '',
      activeProjectId: '',
      projectSettings: createEmptyProjectConfig(),
      projectsById: {},
    };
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
      updatedAt: raw.updatedAt || '',
      activeProjectId: raw.activeProjectId || '',
      projectSettings: this.normalizeProjectConfig(raw.projectSettings),
      projectsById,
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

    return {
      sourceProjectId: project.id,
      projectCode: String(project.code || project.id || '').trim(),
      projectName: String(project.name || project.id || '').trim(),
      location: String(project.location || '').trim(),
      investor,
      supervisionConsultant: String(tvgsContract?.company_b || tvgsContract?.party_b || '').trim(),
      generalContractor,
      managementBoard: this.draftConfig?.managementBoard || '',
      qaqcLead: this.draftConfig?.qaqcLead || '',
      contractors: Array.from(contractorMap.values()),
    };
  }

  async init() {
    this.loadFromLocal();
    await this.loadCpmsProjectsList();
    this.isInitialized = true;
    this.render();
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
          <div class="form-group" style="grid-column: span 2;">
            <label class="form-label" style="font-size:0.82rem; font-weight:600;">Tên dự án <span style="color:var(--danger);">*</span></label>
            <input type="text" id="qaqc-cfg-name" class="form-control" value="${escapeHtml(cfg.projectName)}" placeholder="Nhập tên dự án">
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
    const location = val('qaqc-cfg-location');
    const investor = val('qaqc-cfg-investor');
    const tvgs = val('qaqc-cfg-tvgs');
    const generalContractor = val('qaqc-cfg-general-contractor');
    const managementBoard = val('qaqc-cfg-board');
    const qaqcLead = val('qaqc-cfg-lead');

    if (code !== undefined) this.draftConfig.projectCode = code;
    if (name !== undefined) this.draftConfig.projectName = name;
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

  render() {
    const root = document.getElementById('qaqc-module-root');
    if (!root) return;

    const tabs = [
      { key: 'checklists', icon: 'fa-list-check', label: '01. Nghiệm thu & Checklist' },
      { key: 'materials', icon: 'fa-vial-circle-check', label: '02. Vật liệu & Thí nghiệm' },
      { key: 'ncr', icon: 'fa-triangle-exclamation', label: '03. NCR & Khắc phục' },
      { key: 'settings', icon: 'fa-gear', label: '04. Cài đặt Dự án' },
    ];

    let contentHtml = '';
    if (this.activeTab === 'checklists') {
      contentHtml = this.renderPlaceholderTab(
        'fa-clipboard-check',
        '01. Nghiệm thu & Checklist',
        'Không gian theo dõi công tác QA/QC, biên bản nghiệm thu và checklist kiểm tra chất lượng. Dự kiến đồng bộ dữ liệu tại <code>MAIO_Data/05_QuanLy_ChatLuong/</code>.'
      );
    } else if (this.activeTab === 'materials') {
      contentHtml = this.renderPlaceholderTab(
        'fa-vial-circle-check',
        '02. Vật liệu & Thí nghiệm',
        'Theo dõi phê duyệt vật liệu đầu vào, chứng chỉ CO/CQ và kết quả thí nghiệm nén mẫu, kéo thép.'
      );
    } else if (this.activeTab === 'ncr') {
      contentHtml = this.renderPlaceholderTab(
        'fa-triangle-exclamation',
        '03. NCR & Khắc phục',
        'Quản lý báo cáo lỗi không phù hợp (NCR), hình ảnh hiện trường và tiến độ khắc phục của các nhà thầu.'
      );
    } else {
      contentHtml = this.renderSettingsTab();
    }

    root.innerHTML = `
      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom: 14px;">
        <div class="tab-nav" style="margin-bottom:0;">
          ${tabs.map((t) => `
            <button type="button" class="tab-btn ${this.activeTab === t.key ? 'active' : ''}" data-qaqc-tab="${t.key}">
              <i class="fa-solid ${t.icon}"></i> ${t.label}
            </button>
          `).join('')}
        </div>
        <button type="button" id="qaqc-btn-sync-drive" class="button button-outline" style="padding: 6px 12px; font-size: 0.82rem;">
          <i class="fa-brands fa-google-drive"></i> Đồng bộ Drive
        </button>
      </div>
      <div id="qaqc-tab-content">${contentHtml}</div>
    `;

    this.bindEvents(root);
  }

  bindEvents(root) {
    root.querySelectorAll('[data-qaqc-tab]').forEach((btn) => {
      btn.addEventListener('click', () => {
        if (this.activeTab === 'settings') this.collectDraftFromDom();
        this.activeTab = btn.getAttribute('data-qaqc-tab');
        this.render();
      });
    });

    root.querySelectorAll('.qaqc-go-settings-btn').forEach((btn) => {
      btn.addEventListener('click', async () => {
        await this.loadCpmsProjectsList();
        this.activeTab = 'settings';
        this.render();
      });
    });

    root.querySelector('#qaqc-btn-sync-drive')?.addEventListener('click', async () => {
      await this.syncToDrive({ silent: false });
    });

    if (this.activeTab !== 'settings') return;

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

      this.saveLocal();
      this.render();
      this.showToast('Đã lưu cài đặt dự án cho Quản lý Chất lượng!', 'success');
    });
  }
}

export const qaqcManager = new QaqcManager();
window.__MAIO_QAQC__ = qaqcManager;
