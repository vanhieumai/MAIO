/**
 * MAIO CPMS Contracts & Payments Module
 * Hỗ trợ phân cấp chuẩn xác:
 * - Hợp đồng gốc (Root, Level 0)
 *   - Phụ lục cấp 1 (Level 1, vd: APP-05, APP-06...)
 *     - Gói con cấp 2 (Level 2, vd: PKG-02, PKG-03 thuộc APP-06)
 *
 * QUY TẮC TÍNH TOÁN NGHIÊM NGẶT (CHỐNG DOUBLE COUNTING):
 * 1. Giá trị ký kết: Chỉ cộng dồn các nhánh trực tiếp (Direct Children), không cộng lặp các gói con cấp 2 đã nằm trong phụ lục cha.
 * 2. Giải ngân & Thanh toán: CHỈ cộng các dòng giao dịch thực tế (is_header !== true), tuyệt đối không cộng dòng Header tổng hợp.
 */

import { db } from '../../core/db.js?v=5.4';
import { maioOpen } from '../../core/maio-open.js?v=1.1';
import { CPMSImporterExporter } from '../../core/cpms-importer.js?v=7.3';
import { openCommentSheetModal, openCommentSheetManagerModal } from './comment-sheet.js?v=3.0';
import { openTransmittalModal, openTransmittalManagerModal } from './transmittal-sheet.js?v=3.0';

export class ContractsManager {
  constructor() {
    this.currentProjectId = 'CHC1';
    this.projects = [];
    this.currentGroup = 'A';
    this.searchQuery = '';
    this.categoryFilter = 'ALL';
    this.repAFilter = 'ALL';
    this.disburseRepAFilter = 'ALL';
    this.contracts = [];
    this.payments = [];
    this.documents = [];
    this.selectedContract = null;
    this.expandedContracts = new Set();
    this.activeFileHandle = null;
    this._toastTimer = null;
    this.disburseGroup = 'A';
    this.selectedDisburseContractId = null;
    this.disburseContractSearchTerm = '';
    this.disburseEventsBound = false;
    this.reminderShowCompleted = false;
    this.reminderOnlyUnassigned = false;
    this.reminderDocType = 'ALL';
    this.reminderCategory = 'ALL';
    this.reminderSearchTerm = '';
    this.selectedReminderDocId = null;
    this.reminderEventsBound = false;
    this.overviewCompanyQuery = '';
    this.overviewSelectedCompanies = new Set();
    this.overviewSelectedContractIds = new Set();
    this.overviewFilterGroup = 'ALL'; // 'ALL' | 'A' | 'B'
    this.overviewFilterCategory = 'ALL'; // 'ALL' | category name
    this.overviewCompanyEventsBound = false;
    this._driveAutoSaveTimer = null;
    this._driveFolderCache = new Map();
    this._lastKnownFileModified = 0;
    this._isSyncingLocalFile = false;
    this._isCheckingFileChange = false;
    this._localFileWatcherStarted = false;
    window.maioConfirm = (opts) => this.confirmAsync(opts);
    window.maioAlert = (opts) => this.alertAsync(opts);
    window.alert = (msg) => window.maioAlert(msg);
  }

  showLocalSaveStatus(message, isError = false) {
    let toast = document.getElementById('maio-local-toast');
    if (!toast) {
      toast = document.createElement('div');
      toast.id = 'maio-local-toast';
      toast.style.cssText = `
        position: fixed;
        bottom: 24px;
        right: 24px;
        z-index: 999999;
        padding: 10px 18px;
        border-radius: 8px;
        font-size: 0.85rem;
        font-weight: 600;
        box-shadow: 0 10px 25px -5px rgba(0,0,0,0.2);
        display: flex;
        align-items: center;
        gap: 8px;
        pointer-events: none;
        transition: all 0.3s cubic-bezier(0.16, 1, 0.3, 1);
        opacity: 0;
        transform: translateY(10px);
      `;
      document.body.appendChild(toast);
    }
    toast.style.background = isError ? '#fef2f2' : '#f0fdf4';
    toast.style.color = isError ? '#dc2626' : '#15803d';
    toast.style.border = `1px solid ${isError ? '#fecaca' : '#bbf7d0'}`;
    toast.innerHTML = `<i class="fa-solid ${isError ? 'fa-triangle-exclamation' : 'fa-circle-check'}"></i> ${message}`;
    toast.style.opacity = '1';
    toast.style.transform = 'translateY(0)';

    clearTimeout(this._toastTimer);
    this._toastTimer = setTimeout(() => {
      toast.style.opacity = '0';
      toast.style.transform = 'translateY(10px)';
    }, 3500);
  }

  /**
   * Tạo binary buffer file .cpms/.xlsx từ dữ liệu dự án hiện tại trong IndexedDB
   */
  async buildProjectCPMSBuffer(projectId = this.currentProjectId) {
    return await CPMSImporterExporter.buildCPMSBinaryBuffer(projectId);
  }

  /**
   * Lên lịch tự động lưu file .cpms và snapshot JSON lên Google Drive mỗi khi có thay đổi
   */
  scheduleAutoSaveToDrive(immediate = false) {
    const gdriveSvc = window.__MAIO_GDRIVE_SERVICE__;
    if (!gdriveSvc || !gdriveSvc.isSignedIn()) return;

    clearTimeout(this._driveAutoSaveTimer);
    this._driveAutoSaveTimer = setTimeout(() => {
      this.saveProjectCPMSOnline().catch((err) => {
        console.warn('Lỗi tự động lưu file CPMS lên Google Drive:', err);
      });
    }, immediate ? 50 : 800);
  }

  /**
   * Tự động lưu file .cpms nhị phân và snapshot JSON vào CPMS_Data trên Google Drive
   */
  async saveProjectCPMSOnline() {
    const gdriveSvc = window.__MAIO_GDRIVE_SERVICE__;
    if (!gdriveSvc || !gdriveSvc.isSignedIn() || !this.currentProjectId) return false;

    const curPrjId = this.currentProjectId;
    const curPrj = (this.projects || []).find((p) => p.id === curPrjId);
    const safePrjId = String(curPrjId).replace(/[\/\\?%*:|"<>]/g, '_');
    const defaultFolderName = `DuAn_${safePrjId}`;

    let cached = this._driveFolderCache.get(curPrjId);
    if (!cached) {
      let projectFolderId = curPrj?.drive_folder_id || '';
      if (!projectFolderId) {
        const quanLyDuAnId = await gdriveSvc.ensureFolderPath(['01_QuanLy_DuAn']);
        const existingFolders = await gdriveSvc.findFoldersInParent(quanLyDuAnId);
        const prjNameLower = String(curPrj?.name || '').trim().toLowerCase();
        const nameTokens = prjNameLower
          .replace(/dự án|nhà ở|chung cư|cao tầng|khu đô thị/gi, '')
          .trim()
          .split(/\s+/)
          .filter((w) => w.length >= 3);

        let matched = existingFolders.find((f) => {
          const fname = String(f.name || '').toLowerCase();
          if (fname === defaultFolderName.toLowerCase() || fname.includes(safePrjId.toLowerCase())) return true;
          if (prjNameLower && fname.includes(prjNameLower)) return true;
          if (nameTokens.length >= 2 && nameTokens.every((t) => fname.includes(t))) return true;
          return false;
        });
        if (!matched && existingFolders.length === 1 && prjNameLower.includes('westlake') && existingFolders[0].name === 'DuAn_CHC1') {
          matched = existingFolders[0];
        }

        projectFolderId = matched
          ? matched.id
          : await gdriveSvc.createFolder(defaultFolderName, quanLyDuAnId);
      }
      const cpmsFolderId = await gdriveSvc.ensureFolderPath(['CPMS_Data'], projectFolderId);

      cached = { projectFolderId, cpmsFolderId };
      this._driveFolderCache.set(curPrjId, cached);
    }

    await db.syncToGoogleDrive({
      projectId: curPrjId,
      targetProjectFolderId: cached.projectFolderId,
      cpmsFolderId: cached.cpmsFolderId,
    });

    const cpmsBuffer = await this.buildProjectCPMSBuffer(curPrjId);
    const cpmsFileName = this.activeFileHandle?.name || curPrj?.source_filename || `MAIO_Data_${safePrjId}.cpms`;
    await gdriveSvc.uploadBinaryFile(cpmsFileName, cpmsBuffer, 'application/octet-stream', cached.cpmsFolderId);

    if (curPrj) {
      curPrj.drive_synced = true;
      curPrj.pending_drive_sync = false;
      curPrj.drive_folder_id = cached.projectFolderId;
      curPrj.updated_at = new Date().toISOString();
      await db.put('projects', curPrj);
    }

    if (typeof window.__MAIO_APP__?.refreshOnlineDriveProjects === 'function') {
      const onlineList = await window.__MAIO_APP__.refreshOnlineDriveProjects();
      const matched = (onlineList || []).find((o) => o.projectId === curPrjId || o.parentFolderId === cached.cpmsFolderId);
      if (curPrj && matched?.modifiedTime) {
        curPrj.drive_synced_at = matched.modifiedTime;
        curPrj.updated_at = matched.modifiedTime;
        curPrj.pending_drive_sync = false;
        curPrj.sync_schema_version = '7.1';
        await db.put('projects', curPrj);
      }
      this.updateProjectSelectorUI();
    }

    this.showLocalSaveStatus(`Đã tự động lưu thay đổi lên Google Drive (${cpmsFileName})!`);
    return true;
  }

  /**
   * Tự động lưu mọi thay đổi trực tiếp vào file máy tính đã liên kết (và Google Drive nếu đang Online)
   */
  async syncToLocalFile(isManual = false, options = {}) {
    const skipDriveUpload = Boolean(options?.skipDriveUpload);
    if (!skipDriveUpload && this.currentProjectId) {
      const curPrj = (this.projects || []).find((p) => p.id === this.currentProjectId);
      if (curPrj) {
        curPrj.pending_drive_sync = true;
        curPrj.updated_at = new Date().toISOString();
        await db.put('projects', curPrj).catch(() => {});
      }
    }
    const gdriveSvc = window.__MAIO_GDRIVE_SERVICE__;
    if (!skipDriveUpload && gdriveSvc && !gdriveSvc.isSignedIn() && gdriveSvc.currentUser && !gdriveSvc.currentUser.isOffline && typeof gdriveSvc.trySilentRefreshToken === 'function') {
      await gdriveSvc.trySilentRefreshToken();
    }
    const isDriveOnline = Boolean(gdriveSvc && gdriveSvc.isSignedIn());

    if (isDriveOnline && !skipDriveUpload) {
      if (options?.debounceDriveSync) {
        this.scheduleAutoSaveToDrive(isManual || Boolean(options?.immediateDriveSync));
      } else {
        clearTimeout(this._driveAutoSaveTimer);
        try {
          await this.saveProjectCPMSOnline();
        } catch (err) {
          console.warn('Lỗi lưu Online lên Google Drive trước khi lưu Local:', err);
          this.showLocalSaveStatus(`Lỗi lưu Online lên Drive: ${err.message || err}`, true);
        }
      }
    }

    if (!this.activeFileHandle && this.currentProjectId) {
      const savedHandle = await db.getProjectFileHandle(this.currentProjectId);
      if (savedHandle) {
        this.activeFileHandle = savedHandle;
      }
    }

    if (!this.activeFileHandle) {
      if (isManual && !isDriveOnline) {
        alert('Chưa có liên kết tệp trực tiếp trên máy tính. Hãy bấm "Nhập dữ liệu CPMS (Dẫn file Local)" để chọn tệp trên máy tính trước.');
      }
      return isDriveOnline;
    }

    try {
      if (typeof this.activeFileHandle.queryPermission === 'function') {
        let perm = await this.activeFileHandle.queryPermission({ mode: 'readwrite' });
        if (perm !== 'granted') {
          try {
            perm = await this.activeFileHandle.requestPermission({ mode: 'readwrite' });
          } catch (_) {}
        }
        if (perm !== 'granted') {
          this.showLocalSaveStatus(`Chờ cấp quyền ghi vào file "${this.activeFileHandle.name}"...`, true);
          if (!this._pendingLocalFileWrite) {
            this._pendingLocalFileWrite = true;
            const retryWriteOnGesture = async () => {
              this._pendingLocalFileWrite = false;
              await this.syncToLocalFile(false, { skipDriveUpload: true });
            };
            window.addEventListener('pointerdown', retryWriteOnGesture, { once: true });
          }
          return false;
        }
      }

      this._isSyncingLocalFile = true;
      const buffer = await CPMSImporterExporter.buildCPMSBinaryBuffer(this.currentProjectId);
      const writable = await this.activeFileHandle.createWritable();
      await writable.write(buffer);
      await writable.close();

      try {
        const updatedFile = await this.activeFileHandle.getFile();
        this._lastKnownFileModified = updatedFile.lastModified || Date.now();
      } catch (_) {
        this._lastKnownFileModified = Date.now();
      }

      const curPrj = this.projects.find((p) => p.id === this.currentProjectId);
      if (curPrj) {
        curPrj.source_file_updated = new Date().toISOString();
        await db.put('projects', curPrj);
      }

      this.showLocalSaveStatus(`Đã tự động lưu thay đổi vào file "${this.activeFileHandle.name}"!`);
      return true;
    } catch (err) {
      console.warn('Lỗi lưu file local:', err);
      this.showLocalSaveStatus(`Không thể ghi file "${this.activeFileHandle.name}": ${err.message}`, true);
      return false;
    } finally {
      this._isSyncingLocalFile = false;
    }
  }

  /**
   * Theo dõi sự thay đổi của file .cpms trên máy tính (khi sửa từ trình duyệt khác hoặc Excel/CPMS Plus)
   */
  startLocalFileWatcher() {
    if (this._localFileWatcherStarted) return;
    this._localFileWatcherStarted = true;

    window.addEventListener('focus', () => {
      this.checkExternalLocalFileUpdate();
    });
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') {
        this.checkExternalLocalFileUpdate();
      }
    });
    setInterval(() => {
      this.checkExternalLocalFileUpdate();
    }, 4000);
  }

  async checkExternalLocalFileUpdate() {
    if (!this.activeFileHandle || this._isSyncingLocalFile || this._isCheckingFileChange) return;
    this._isCheckingFileChange = true;
    try {
      if (typeof this.activeFileHandle.queryPermission === 'function') {
        const perm = await this.activeFileHandle.queryPermission({ mode: 'read' });
        if (perm !== 'granted') return;
      }
      const file = await this.activeFileHandle.getFile();
      if (!this._lastKnownFileModified) {
        this._lastKnownFileModified = file.lastModified || 0;
        return;
      }
      if (file.lastModified && file.lastModified > this._lastKnownFileModified + 500) {
        this._lastKnownFileModified = file.lastModified;
        const result = await CPMSImporterExporter.importCPMSFile(file);
        this.currentProjectId = result.projectData.id;
        await this.loadData();
        this.render();
        if (typeof window.__MAIO_APP__?.updateDashboardStats === 'function') {
          await window.__MAIO_APP__.updateDashboardStats();
        }
        this.showLocalSaveStatus(`Phát hiện "${file.name}" vừa thay đổi từ bên ngoài — đã tự động cập nhật dữ liệu mới!`);
      }
    } catch (err) {
      console.warn('Lỗi kiểm tra thay đổi file local:', err);
    } finally {
      this._isCheckingFileChange = false;
    }
  }

  /**
   * Mở trực tiếp File Picker của trình duyệt để liên kết file máy tính
   */
  async pickAndLoadLocalCPMSFile() {
    if ('showOpenFilePicker' in window) {
      try {
        const [handle] = await window.showOpenFilePicker({
          types: [
            {
              description: 'Tệp dữ liệu CPMS (*.cpms, *.xlsx, *.xlsb)',
              accept: {
                'application/octet-stream': ['.cpms', '.xlsb'],
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx']
              }
            }
          ],
          multiple: false
        });

        if (handle) {
          this.activeFileHandle = handle;
          const file = await handle.getFile();
          this._lastKnownFileModified = file.lastModified || Date.now();
          this.startLocalFileWatcher();
          const result = await CPMSImporterExporter.importCPMSFile(file);
          const existingPrj = (this.projects || []).find((p) => p.id === result.projectData.id);
          result.projectData.data_origin = 'local';
          if (existingPrj?.drive_synced) result.projectData.drive_synced = true;
          if (existingPrj?.drive_folder_id) result.projectData.drive_folder_id = existingPrj.drive_folder_id;
          await db.put('projects', result.projectData);
          await db.saveProjectFileHandle(result.projectData.id, handle);
          this.currentProjectId = result.projectData.id;
          await this.loadData();
          this.render();
          this.showLocalSaveStatus(`Đã liên kết file "${handle.name}". Mọi chỉnh sửa sẽ tự động lưu vào file này!`);
          // Sau khi dẫn file Local mới, nếu đang online Google Drive -> hỏi liên kết & so sánh với dự án Online
          if (typeof window.__MAIO_APP__?.promptLinkLocalWithOnline === 'function') {
            window.__MAIO_APP__.promptLinkLocalWithOnline(result.projectData);
          }
          return;
        }
      } catch (err) {
        if (err.name === 'AbortError') return;
        console.warn('Không thể mở showOpenFilePicker, chuyển sang modal tải file:', err);
      }
    }
    // Fallback: Mở modal import file
    this.openProjectModal();
  }

  /**
   * Kiểm tra xem dự án hiện tại đã sẵn sàng (đã có dữ liệu thực hoặc đã dẫn link file local) hay chưa
   */
  isProjectReady() {
    if (!this.projects || this.projects.length === 0 || !this.currentProjectId) {
      return false;
    }
    const curPrj = this.projects.find((p) => p.id === this.currentProjectId);
    if (!curPrj) return false;

    // 1. Nếu đang có File Handle trực tiếp trên máy tính
    if (this.activeFileHandle) return true;

    // 2. Nếu có tên file nguồn hợp lệ (không phải rỗng hay "Chưa liên kết")
    const hasSourceFile = Boolean(
      curPrj.source_filename &&
      curPrj.source_filename !== 'Chưa liên kết' &&
      curPrj.source_filename.trim()
    );

    // 3. Nếu đã có hợp đồng thực tế (không phải chỉ CPB mặc định hoặc giá trị > 0)
    const hasRealContracts = Array.isArray(this.contracts) && this.contracts.some(
      (c) => (!c.is_cpb && c.contract_type !== 'CPB') || (c.contract_val && c.contract_val > 0)
    );

    // Dự án rỗng placeholder (PRJ_DEFAULT hoặc tên có chứa "(Chưa có dữ liệu)")
    const isPlaceholderPrj = (
      curPrj.id === 'PRJ_DEFAULT' ||
      (curPrj.name && curPrj.name.includes('(Chưa có dữ liệu)'))
    );

    if (isPlaceholderPrj && !hasSourceFile && !hasRealContracts) {
      return false;
    }

    return hasSourceFile || hasRealContracts;
  }

  /**
   * Cập nhật trạng thái hiển thị giao diện:
   * Khi chưa có dự án và chưa dẫn link local: Ẩn cả 3 tab (Tổng quan, Hợp đồng, Giải ngân), hiển thị Empty State.
   */
  updateEmptyStateUI(currentTab = null) {
    const ready = this.isProjectReady();
    const emptyContainer = document.getElementById('cpms-empty-state-container');
    const overviewPane = document.getElementById('cpms-tab-overview');
    const contractsPane = document.getElementById('cpms-tab-contracts');
    const disbursementsPane = document.getElementById('cpms-tab-disbursements');
    const reminderPane = document.getElementById('cpms-tab-reminder');
    const qslogPane = document.getElementById('cpms-tab-qslog');
    const projectInfoBar = document.getElementById('project-info-bar');

    if (!ready) {
      // Ẩn toàn bộ 4 tab nội dung
      overviewPane?.classList.add('hidden');
      contractsPane?.classList.add('hidden');
      disbursementsPane?.classList.add('hidden');
      reminderPane?.classList.add('hidden');
      qslogPane?.classList.add('hidden');
      if (projectInfoBar) projectInfoBar.style.display = 'none';

      // Hiển thị khung Empty State
      emptyContainer?.classList.remove('hidden');

      // Ẩn các nút thao tác dự án không cần thiết (mở thư mục, xuất file, xóa), chỉ giữ icon dẫn file local
      const btnOpenFolder = document.getElementById('btn-open-cpms-folder');
      const btnExport = document.getElementById('btn-export-cpms');
      const btnDelete = document.getElementById('btn-delete-project');
      if (btnOpenFolder) btnOpenFolder.style.display = 'none';
      if (btnExport) btnExport.style.display = 'none';
      if (btnDelete) btnDelete.style.display = 'none';
    } else {
      // Ẩn khung Empty State
      emptyContainer?.classList.add('hidden');
      if (projectInfoBar) projectInfoBar.style.display = '';

      // Hiển thị tab đang chọn
      const activeTab = currentTab || window.__MAIO_APP__?.currentCpmsTab || window.app?.currentCpmsTab || this.currentCpmsTab || 'overview';
      if (overviewPane) {
        if (activeTab === 'overview') overviewPane.classList.remove('hidden');
        else overviewPane.classList.add('hidden');
      }
      if (contractsPane) {
        if (activeTab === 'contracts') contractsPane.classList.remove('hidden');
        else contractsPane.classList.add('hidden');
      }
      if (disbursementsPane) {
        if (activeTab === 'disbursements') disbursementsPane.classList.remove('hidden');
        else disbursementsPane.classList.add('hidden');
      }
      if (reminderPane) {
        if (activeTab === 'reminder') reminderPane.classList.remove('hidden');
        else reminderPane.classList.add('hidden');
      }

      // Hiện lại các nút thao tác dự án
      const btnOpenFolder = document.getElementById('btn-open-cpms-folder');
      const btnExport = document.getElementById('btn-export-cpms');
      const btnDelete = document.getElementById('btn-delete-project');
      if (btnOpenFolder) btnOpenFolder.style.display = '';
      if (btnExport) btnExport.style.display = '';
      if (btnDelete) btnDelete.style.display = '';
    }
  }

  async init() {
    await this.loadData();
    this.bindEvents();
    this.render();
  }

  async loadData() {
    this.projects = await db.getAll('projects');
    const allContracts = await db.getAll('contracts');

    // Tự động chuẩn hóa Tên và Địa điểm dự án nếu bị lưu nhầm tên file hoặc thiếu địa điểm từ các phiên bản trước
    let updatedAnyProject = false;
    for (const prj of this.projects) {
      const isPlaceholder = !prj.location || !String(prj.location).trim() ||
        prj.location === '—' ||
        prj.name === prj.source_filename?.replace(/\.[^/.]+$/, '') ||
        /^PRJ_\d+/.test(prj.name) ||
        /CHC1_\d+_\d+/.test(prj.name);

      if (isPlaceholder) {
        const prjContracts = allContracts.filter((c) => c.project_id === prj.id);
        const hasCHC1 = prjContracts.some((c) =>
          (c.contract_no && c.contract_no.includes('CHC1')) ||
          (c.id && c.id.includes('CHC1')) ||
          (c.scope_of_work && c.scope_of_work.toLowerCase().includes('tổng thầu'))
        );

        if (hasCHC1) {
          prj.code = prj.code && !prj.code.startsWith('PRJ_') ? prj.code : 'CHC1';
          prj.name = 'Dự án Nhà ở Chung cư Cao tầng Westlake Residential';
          prj.location = 'Ô đất CHC1, Khu D6, Phú Thượng, Tây Hồ, Hà Nội';
          if (!prj.client || prj.client === 'Chủ đầu tư') {
            prj.client = 'Công ty Cổ phần Xây dựng và Kỹ thuật Việt Nam';
          }
          if (!prj.contractor) {
            prj.contractor = 'Công ty Cổ phần Đầu tư Xây dựng và Kỹ thuật VNCN E&C';
          }
          await db.put('projects', prj);
          updatedAnyProject = true;
        }
      }
    }

    if (updatedAnyProject) {
      this.projects = await db.getAll('projects');
    }

    this.updateProjectSelectorUI();

    if (this.currentProjectId && !this.activeFileHandle) {
      const savedFileHandle = await db.getProjectFileHandle(this.currentProjectId);
      if (savedFileHandle) {
        this.activeFileHandle = savedFileHandle;
        if (!this._lastKnownFileModified && typeof savedFileHandle.queryPermission === 'function') {
          try {
            const p = await savedFileHandle.queryPermission({ mode: 'read' });
            if (p === 'granted') {
              const f = await savedFileHandle.getFile();
              this._lastKnownFileModified = f.lastModified || 0;
            }
          } catch (_) {}
        }
      }
    }
    if (this.activeFileHandle) {
      this.startLocalFileWatcher();
    }

    if (!this.currentProjectId) {
      this.contracts = [];
      this.payments = [];
      this.documents = [];
      return;
    }

    const allPayments = await db.getAll('payments');
    const allDocs = await db.getAll('documents');

    // Tự động nhận diện và nạp các mục Chi phí Ban (CPB) từ payments nếu chưa có trong contracts
    const curProject = this.projects.find((p) => p.id === this.currentProjectId) || {};
    const cpbPayments = allPayments.filter(
      (p) => p.project_id === this.currentProjectId && p.contract_id && /^B-CPB/i.test(p.contract_id)
    );
    const uniqueCpbIds = [...new Set(cpbPayments.map((p) => p.contract_id))];

    for (const cpbId of uniqueCpbIds) {
      const exists = allContracts.some(
        (c) => c.project_id === this.currentProjectId && c.id === cpbId
      );
      if (!exists) {
        const headerRow = allPayments.find(
          (p) => p.project_id === this.currentProjectId && p.contract_id === cpbId && p.is_header
        );
        const firstRow = allPayments.find(
          (p) => p.project_id === this.currentProjectId && p.contract_id === cpbId
        );
        const cpbName = (headerRow && headerRow.item_name) || (firstRow && firstRow.contract_no) || 'Chi Phí Ban';

        const newCpbContract = {
          id: cpbId,
          project_id: this.currentProjectId,
          group: 'B',
          parent_id: null,
          level: 0,
          contract_no: cpbId,
          contract_type: 'CPB',
          signing_date: null,
          end_date: null,
          status: 'Active',
          company_a: curProject.client || 'Chủ đầu tư',
          company_b: 'Ban Quản lý / Nội bộ',
          company_b2: '',
          rep_b2: '',
          scope_of_work: cpbName,
          exchange_rate: 1.0,
          estimated_val: 0,
          contract_val: 0,
          rep_a: '',
          rep_b: '',
          category: 'CPB',
          payee: 'Ban QLDA / Nội bộ',
          bank_account: '',
          bank_name: '',
          contact_person_b: '',
          created_at: new Date().toISOString().slice(0, 10),
          display_no: 'CPB',
          sort_order: 9999,
          is_cpb: true,
        };
        await db.put('contracts', newCpbContract);
        allContracts.push(newCpbContract);
      }
    }

    // Lọc theo currentProjectId
    this.contracts = allContracts.filter(
      (c) => c.project_id === this.currentProjectId
    );

    // Tự động nhận diện và cập nhật Mã Code (code_a, code_b, code_b2) cho các hợp đồng đang bị thiếu code từ dữ liệu CPMS local
    for (const c of this.contracts) {
      let changed = false;
      if (!c.code_a && c.company_a) {
        const foundCodeA = this.getCompanyCodeByName(c.company_a, 'A');
        if (foundCodeA) {
          c.code_a = foundCodeA;
          changed = true;
        }
      }
      if (!c.code_b && c.company_b) {
        const foundCodeB = this.getCompanyCodeByName(c.company_b, 'B');
        if (foundCodeB) {
          c.code_b = foundCodeB;
          changed = true;
        }
      }
      if (!c.code_b2 && c.company_b2) {
        const foundCodeB2 = this.getCompanyCodeByName(c.company_b2, 'B');
        if (foundCodeB2) {
          c.code_b2 = foundCodeB2;
          changed = true;
        }
      }
      if (changed) {
        await db.put('contracts', c);
      }
    }

    // Tự động đồng bộ Mã số thuế (tax_code_a, tax_code) giữa các hợp đồng cùng công ty (Bên A hoặc Bên B)
    const normTaxCoName = (name) => String(name || '').trim().replace(/\s+/g, ' ').toLowerCase();
    const taxByCoName = new Map();
    const taxByCoCode = new Map();
    for (const c of this.contracts) {
      const mstA = String(c.tax_code_a || '').trim();
      if (mstA) {
        const kA = normTaxCoName(c.company_a);
        if (kA && !taxByCoName.has(kA)) taxByCoName.set(kA, mstA);
        const cdA = String(c.code_a || '').trim().toUpperCase();
        if (cdA && !taxByCoCode.has(cdA)) taxByCoCode.set(cdA, mstA);
      }
      const mstB = String(c.tax_code || '').trim();
      if (mstB) {
        const kB = normTaxCoName(c.company_b);
        if (kB && !taxByCoName.has(kB)) taxByCoName.set(kB, mstB);
        const cdB = String(c.code_b || '').trim().toUpperCase();
        if (cdB && !taxByCoCode.has(cdB)) taxByCoCode.set(cdB, mstB);
      }
    }
    let anyTaxSynced = false;
    for (const c of this.contracts) {
      let taxChanged = false;
      if (!String(c.tax_code_a || '').trim()) {
        const kA = normTaxCoName(c.company_a);
        const cdA = String(c.code_a || '').trim().toUpperCase();
        const foundA = (kA && taxByCoName.get(kA)) || (cdA && taxByCoCode.get(cdA)) || '';
        if (foundA) {
          c.tax_code_a = foundA;
          taxChanged = true;
        }
      }
      if (!String(c.tax_code || '').trim()) {
        const kB = normTaxCoName(c.company_b);
        const cdB = String(c.code_b || '').trim().toUpperCase();
        const foundB = (kB && taxByCoName.get(kB)) || (cdB && taxByCoCode.get(cdB)) || '';
        if (foundB) {
          c.tax_code = foundB;
          taxChanged = true;
        }
      }
      if (taxChanged) {
        await db.put('contracts', c);
        anyTaxSynced = true;
      }
    }
    if (anyTaxSynced) {
      this.scheduleAutoSaveToDrive(false);
    }
    this.payments = allPayments.filter(
      (p) => p.project_id === this.currentProjectId
    );

    // Dọn sạch các dòng Header (HDR-*) bị trùng lặp cho cùng 1 hợp đồng trong IndexedDB
    const seenHdrByContract = new Map();
    const dupHdrIds = [];
    for (const p of this.payments) {
      const isHdr = Boolean(p.is_header || !p.id || String(p.id).startsWith('HDR-'));
      if (!isHdr || !p.contract_id) continue;
      if (!seenHdrByContract.has(p.contract_id)) {
        seenHdrByContract.set(p.contract_id, p);
      } else {
        const existing = seenHdrByContract.get(p.contract_id);
        const canonicalId = `HDR-${p.contract_id}`;
        if (p.id === canonicalId && existing.id !== canonicalId) {
          dupHdrIds.push(existing.id);
          seenHdrByContract.set(p.contract_id, p);
        } else {
          dupHdrIds.push(p.id);
        }
      }
    }
    if (dupHdrIds.length > 0) {
      const dupSet = new Set(dupHdrIds);
      this.payments = this.payments.filter((p) => !dupSet.has(p.id));
      for (const did of dupHdrIds) {
        if (did) {
          try { await db.delete('payments', did); } catch (_) {}
        }
      }
    }

    // Chuẩn hóa dữ liệu đợt tạm ứng: Khối lượng hoàn thành và KL chấp nhận thanh toán của đợt tạm ứng luôn bằng 0
    // Đồng thời tự động chuẩn hóa và đồng bộ nội dung thanh toán (item_name & payment_ref)
    for (const p of this.payments) {
      if (p.is_header) continue;
      let changed = false;
      const isAdvance = (p.item_name && /tạm\s*ứng/i.test(p.item_name)) ||
                        (p.payment_ref && /tạm\s*ứng/i.test(p.payment_ref));
      if (isAdvance && (p.actual_volume !== 0 || p.accepted_vol !== 0)) {
        p.actual_volume = 0;
        p.accepted_vol = 0;
        changed = true;
      }

      const rawName = (p.item_name !== undefined && p.item_name !== null) ? String(p.item_name).trim() : '';
      const rawRef = (p.payment_ref !== undefined && p.payment_ref !== null) ? String(p.payment_ref).trim() : '';
      const rawNote = (p.note !== undefined && p.note !== null) ? String(p.note).trim() : '';

      if (!rawName && rawRef) {
        p.item_name = rawRef;
        changed = true;
      } else if (!rawRef && rawName) {
        p.payment_ref = rawName;
        changed = true;
      } else if (!rawName && !rawRef && rawNote) {
        p.item_name = rawNote;
        p.payment_ref = rawNote;
        changed = true;
      }

      if (changed) {
        await db.put('payments', p);
      }
    }
    // Tự động khôi phục project_id cho các phiếu (CommentSheet/Transmittal) bị thiếu project_id khi tạo mới trước đây
    const prjContractIds = new Set(this.contracts.map((c) => c.id));
    for (const d of allDocs) {
      if (
        d &&
        !d.project_id &&
        (prjContractIds.has(d.contract_id) ||
          ((!d.contract_id || d.contract_id === 'UNASSIGNED') && (d.commentSheet || d.transmittalSheet)))
      ) {
        d.project_id = this.currentProjectId;
        await db.put('documents', d);
      }
    }
    this._allDocumentIds = new Set(allDocs.map((d) => String(d?.id || '').trim()).filter(Boolean));
    this.documents = allDocs.filter(
      (d) => d.project_id === this.currentProjectId
    );

    // Tự động chuẩn hóa dữ liệu cũ có mã tổng thầu 'VNCN' sang 'EC'
    let migratedVncnToEc = false;
    const replaceVncnToken = (str) => String(str || '').replace(/\.VNCN\./g, '.EC.');
    const curPrjObj = (this.projects || []).find((p) => p.id === this.currentProjectId);
    if (curPrjObj && String(curPrjObj.maincon_code || '').trim().toUpperCase() === 'VNCN') {
      curPrjObj.maincon_code = 'EC';
      await db.put('projects', curPrjObj);
      migratedVncnToEc = true;
    }
    for (const c of this.contracts) {
      let cChanged = false;
      if (String(c.code_a || '').trim().toUpperCase() === 'VNCN') { c.code_a = 'EC'; cChanged = true; }
      if (String(c.code_b || '').trim().toUpperCase() === 'VNCN') { c.code_b = 'EC'; cChanged = true; }
      if (String(c.company_code || '').trim().toUpperCase() === 'VNCN') { c.company_code = 'EC'; cChanged = true; }
      if (cChanged) {
        await db.put('contracts', c);
        migratedVncnToEc = true;
      }
    }
    for (const d of this.documents) {
      let dChanged = false;
      if (typeof d.doc_no === 'string' && d.doc_no.includes('.VNCN.')) { d.doc_no = replaceVncnToken(d.doc_no); dChanged = true; }
      if (typeof d.title === 'string' && d.title.includes('.VNCN.')) { d.title = replaceVncnToken(d.title); dChanged = true; }
      if (typeof d.name === 'string' && d.name.includes('.VNCN.')) { d.name = replaceVncnToken(d.name); dChanged = true; }
      if (d.transmittalSheet && typeof d.transmittalSheet === 'object') {
        const tr = d.transmittalSheet;
        if (String(tr.partyACode || '').trim().toUpperCase() === 'VNCN') { tr.partyACode = 'EC'; dChanged = true; }
        if (String(tr.partyBCode || '').trim().toUpperCase() === 'VNCN') { tr.partyBCode = 'EC'; dChanged = true; }
        if (typeof tr.refNo === 'string' && tr.refNo.includes('.VNCN.')) { tr.refNo = replaceVncnToken(tr.refNo); dChanged = true; }
        if (Array.isArray(tr.items)) {
          tr.items.forEach((it) => {
            if (it && typeof it.refNo === 'string' && it.refNo.includes('.VNCN.')) {
              it.refNo = replaceVncnToken(it.refNo);
              dChanged = true;
            }
          });
        }
      }
      if (d.commentSheet && typeof d.commentSheet === 'object') {
        const cs = d.commentSheet;
        if (String(cs.partyACode || '').trim().toUpperCase() === 'VNCN') { cs.partyACode = 'EC'; dChanged = true; }
        if (String(cs.partyBCode || '').trim().toUpperCase() === 'VNCN') { cs.partyBCode = 'EC'; dChanged = true; }
        if (typeof cs.refNo === 'string' && cs.refNo.includes('.VNCN.')) { cs.refNo = replaceVncnToken(cs.refNo); dChanged = true; }
        if (Array.isArray(cs.submissions)) {
          cs.submissions.forEach((sub) => {
            if (sub && typeof sub.refNo === 'string' && sub.refNo.includes('.VNCN.')) {
              sub.refNo = replaceVncnToken(sub.refNo);
              dChanged = true;
            }
          });
        }
      }
      if (dChanged) {
        await db.put('documents', d);
        migratedVncnToEc = true;
      }
    }
    if (migratedVncnToEc) {
      setTimeout(() => this.syncToLocalFile(false, { skipDriveUpload: true }), 600);
    }

    // Tự động kiểm tra và di chuyển/bổ sung dữ liệu supporting_docs cho các hồ sơ chưa có
    const docsNeedingMigration = this.documents.filter((d) => !String(d.supporting_docs || '').trim());
    if (docsNeedingMigration.length > 0 && window.XLSX) {
      try {
        const docMap = new Map();
        const collectFromWb = (wb) => {
          if (!wb || !wb.SheetNames.includes('DOCUMENT_TRACKER')) return;
          const ws = wb.Sheets['DOCUMENT_TRACKER'];
          const rows = window.XLSX.utils.sheet_to_json(ws, { header: 1 });
          for (let i = 1; i < rows.length; i++) {
            const r = rows[i];
            if (!r || !r[0]) continue;
            const dId = String(r[0]).trim();
            const supStr = String(r[12] || '').trim();
            if (!supStr && docMap.has(dId)) continue;
            docMap.set(dId, {
              supporting_docs: supStr,
              lan_val: r[13] || 1,
              issuer: String(r[16] || ''),
              recipients: String(r[17] || ''),
              sub_type1: String(r[18] || ''),
              sub_type2: String(r[19] || ''),
            });
          }
        };

        if (this.activeFileHandle) {
          try {
            const file = await this.activeFileHandle.getFile();
            const ab = await file.arrayBuffer();
            collectFromWb(window.XLSX.read(ab, { type: 'array' }));
          } catch (handleErr) {
            console.warn('[MAIO Migration] Chưa đọc được activeFileHandle, chuyển sang dữ liệu dự phòng:', handleErr?.message);
          }
        }

        const stillMissing = docsNeedingMigration.some((d) => !docMap.get(d.id)?.supporting_docs);
        if (stillMissing) {
          const resp = await fetch('./js/core/supporting-docs-backup.json?v=1.0');
          if (resp.ok) {
            const backupJson = await resp.json();
            Object.entries(backupJson || {}).forEach(([dId, info]) => {
              if (info && info.supporting_docs && !docMap.get(dId)?.supporting_docs) {
                docMap.set(dId, info);
              }
            });
          }
        }

        let migratedCount = 0;
        for (const d of docsNeedingMigration) {
          const info = docMap.get(d.id);
          if (info && info.supporting_docs) {
            d.supporting_docs = info.supporting_docs;
            if (!d.lan_val) d.lan_val = info.lan_val;
            if (!d.issuer) d.issuer = info.issuer;
            if (!d.recipients) d.recipients = info.recipients;
            if (!d.sub_type1) d.sub_type1 = info.sub_type1;
            if (!d.sub_type2) d.sub_type2 = info.sub_type2;
            await db.put('documents', d);
            migratedCount++;
          }
        }
        if (migratedCount > 0) {
          console.log(`[MAIO Migration] Đã khôi phục supporting_docs cho ${migratedCount} hồ sơ.`);
          this.showToast(`Đã khôi phục dữ liệu hồ sơ đính kèm cho ${migratedCount} hồ sơ!`, 'success');
          if (this.activeFileHandle && typeof this.activeFileHandle.queryPermission === 'function') {
            const perm = await this.activeFileHandle.queryPermission({ mode: 'readwrite' });
            if (perm === 'granted') {
              await this.syncToLocalFile();
            }
          }
        }
      } catch (e) {
        console.warn('[MAIO Migration] Không thể tự động đọc dữ liệu bổ sung cho hồ sơ:', e);
      }
    }

    // Tự động gán ngày nhận và ngày hoàn thành mặc định là ngày ký cho các hồ sơ Contract và APP
    for (const d of this.documents) {
      if (this.isContractOrAppDoc(d)) {
        const targetC = this.contracts.find((c) => c.id === d.contract_id);
        if (targetC && targetC.signing_date) {
          if (d.received_date !== targetC.signing_date || d.return_date !== targetC.signing_date) {
            d.received_date = targetC.signing_date;
            d.return_date = targetC.signing_date;
            await db.put('documents', d);
          }
        } else if ((!d.received_date || String(d.received_date).trim() === '' || d.received_date === '—') && d.start_date) {
          d.received_date = d.start_date;
          if (!d.return_date) d.return_date = d.start_date;
          await db.put('documents', d);
        }
      } else if ((!d.received_date || String(d.received_date).trim() === '' || d.received_date === '—') && d.doc_no) {
        const m = String(d.doc_no).trim().match(/^(\d{2})(\d{2})(\d{2})\./);
        if (m) {
          const yr = Number(m[1]) > 50 ? `19${m[1]}` : `20${m[1]}`;
          d.received_date = `${yr}-${m[2]}-${m[3]}`;
          await db.put('documents', d);
        }
      }
    }

    // Tự động cập nhật số lượng hồ sơ nhắc việc trên thanh tab Reminder
    this.updateReminderBadge();
  }

  getBaseName(path) {
    if (!path) return '';
    const clean = String(path).replace(/[/\\]+$/, '');
    const parts = clean.split(/[/\\]/);
    return parts[parts.length - 1] || clean;
  }

  getFolderPath(filePath) {
    if (!filePath) return '';
    const clean = String(filePath).replace(/[/\\]+$/, '');
    const lastSegment = clean.split(/[/\\]/).pop() || '';
    // Chỉ cắt lấy thư mục cha nếu phần cuối là tên tệp tin có đuôi mở rộng (như .pdf, .xlsx, .docx, .zip...)
    if (/\.[a-zA-Z0-9]{2,5}$/.test(lastSegment)) {
      const idx = Math.max(clean.lastIndexOf('/'), clean.lastIndexOf('\\'));
      if (idx !== -1) {
        return clean.substring(0, idx);
      }
    }
    return clean;
  }

  /**
   * Tìm và mở file trực tiếp trong trình duyệt từ thư mục Local đã cấp quyền (File System Access API)
   */
  async getAuthorizedLocalDirHandle() {
    let dirHandle = window.__MAIO_APP__?.localDirectoryHandle || null;
    if (!dirHandle && this.currentProjectId && typeof db.getProjectDirHandle === 'function') {
      dirHandle = await db.getProjectDirHandle(this.currentProjectId);
      if (dirHandle && window.__MAIO_APP__) {
        window.__MAIO_APP__.localDirectoryHandle = dirHandle;
      }
    }
    if (!dirHandle || typeof dirHandle.queryPermission !== 'function') return null;

    let perm = await dirHandle.queryPermission({ mode: 'read' });
    if (perm === 'prompt' && typeof dirHandle.requestPermission === 'function') {
      perm = await dirHandle.requestPermission({ mode: 'read' });
    }
    if (perm !== 'granted') return null;
    return dirHandle;
  }

  isInlinePreviewableFile(fileName) {
    return /\.(pdf|png|jpe?g|gif|webp|svg|txt|json|xml|html?)$/i.test(String(fileName || ''));
  }

  isExcelPreviewableFile(fileName) {
    return /\.(xlsx|xlsm|xls|xlsb|csv)$/i.test(String(fileName || ''));
  }

  async showExcelPreviewModal(fileObj, doc = null) {
    if (typeof XLSX === 'undefined') {
      this.showToast('Thư viện đọc Excel (SheetJS) chưa sẵn sàng.', 'warning');
      return false;
    }

    const existing = document.getElementById('maio-excel-preview-modal');
    if (existing) existing.remove();

    const buffer = await fileObj.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
    const sheetNames = workbook.SheetNames || [];
    if (!sheetNames.length) {
      this.showToast(`Tệp "${fileObj.name}" không có trang tính nào.`, 'warning');
      return false;
    }

    const esc = (s) => String(s || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');

    const modal = document.createElement('div');
    modal.id = 'maio-excel-preview-modal';
    modal.className = 'modal-overlay';
    modal.style.cssText = 'position:fixed;inset:0;background:rgba(15,23,42,0.6);backdrop-filter:blur(3px);z-index:10000;display:flex;align-items:center;justify-content:center;padding:16px;';

    modal.innerHTML = `
      <div style="background:var(--bg-card);color:var(--text-main);border:1px solid var(--border);border-radius:12px;width:96vw;max-width:1280px;height:88vh;display:flex;flex-direction:column;box-shadow:0 24px 60px rgba(0,0,0,0.3);overflow:hidden;">
        <div style="padding:12px 18px;border-bottom:1px solid var(--border);display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;">
          <div style="display:flex;align-items:center;gap:10px;min-width:0;">
            <i class="fa-solid fa-file-excel" style="color:#10b981;font-size:1.2rem;"></i>
            <span style="font-weight:700;font-size:0.98rem;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${esc(fileObj.name)}</span>
          </div>
          <div style="display:flex;align-items:center;gap:8px;flex-shrink:0;">
            ${doc ? `<button type="button" id="btn-excel-open-folder" class="button button-outline button-sm"><i class="fa-solid fa-folder-open" style="color:#f59e0b;"></i> Mở thư mục</button>` : ''}
            <button type="button" id="btn-excel-download-copy" class="button button-outline button-sm"><i class="fa-solid fa-download"></i> Tải về máy</button>
            <button type="button" id="btn-excel-preview-close" class="button button-outline button-sm"><i class="fa-solid fa-xmark"></i> Đóng</button>
          </div>
        </div>
        <div id="maio-excel-sheet-tabs" style="padding:8px 14px;border-bottom:1px solid var(--border);display:flex;gap:6px;overflow-x:auto;background:var(--bg-app);">
          ${sheetNames.map((name, idx) => `
            <button type="button" class="button button-sm ${idx === 0 ? 'button-primary' : 'button-outline'} maio-excel-tab-btn" data-sheet="${esc(name)}" style="white-space:nowrap;">
              ${esc(name)}
            </button>
          `).join('')}
        </div>
        <div id="maio-excel-sheet-body" style="flex:1;overflow:auto;padding:12px 16px;font-size:0.82rem;"></div>
      </div>
    `;

    const styleId = 'maio-excel-preview-style';
    if (!document.getElementById(styleId)) {
      const style = document.createElement('style');
      style.id = styleId;
      style.textContent = `
        #maio-excel-sheet-body table { border-collapse: collapse; width: max-content; min-width: 100%; }
        #maio-excel-sheet-body td, #maio-excel-sheet-body th {
          border: 1px solid var(--border);
          padding: 5px 8px;
          white-space: pre-wrap;
          vertical-align: middle;
          color: var(--text-main);
        }
        #maio-excel-sheet-body tr:first-child td, #maio-excel-sheet-body th {
          background: var(--bg-app);
          font-weight: 600;
        }
      `;
      document.head.appendChild(style);
    }

    document.body.appendChild(modal);

    const renderSheet = (sheetName) => {
      const ws = workbook.Sheets[sheetName];
      const bodyEl = modal.querySelector('#maio-excel-sheet-body');
      if (!ws || !bodyEl) return;
      bodyEl.innerHTML = XLSX.utils.sheet_to_html(ws, { editable: false });
      modal.querySelectorAll('.maio-excel-tab-btn').forEach(btn => {
        const active = btn.dataset.sheet === sheetName;
        btn.classList.toggle('button-primary', active);
        btn.classList.toggle('button-outline', !active);
      });
    };

    renderSheet(sheetNames[0]);

    modal.querySelectorAll('.maio-excel-tab-btn').forEach(btn => {
      btn.addEventListener('click', () => renderSheet(btn.dataset.sheet));
    });

    const closeModal = () => modal.remove();
    modal.addEventListener('click', (e) => {
      if (e.target === modal) closeModal();
    });
    modal.querySelector('#btn-excel-preview-close')?.addEventListener('click', closeModal);

    modal.querySelector('#btn-excel-open-folder')?.addEventListener('click', async () => {
      closeModal();
      await this.handleOpenDocFolder(doc);
    });

    modal.querySelector('#btn-excel-download-copy')?.addEventListener('click', () => {
      const blobUrl = URL.createObjectURL(fileObj);
      const a = document.createElement('a');
      a.href = blobUrl;
      a.download = fileObj.name;
      a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(blobUrl), 60000);
    });

    return true;
  }

  async openFileObjectDirectly(fileObj, preOpenedWin = null, doc = null) {
    const blobUrl = URL.createObjectURL(fileObj);
    const canPreviewInline = this.isInlinePreviewableFile(fileObj.name);

    // Chỉ mở xem trực tiếp các định dạng trình duyệt hỗ trợ (PDF, ảnh, TXT, HTML...)
    if (canPreviewInline) {
      if (preOpenedWin && !preOpenedWin.closed) {
        preOpenedWin.location.href = blobUrl;
        setTimeout(() => URL.revokeObjectURL(blobUrl), 60000);
        this.showToast(`Đã mở tệp tin trực tiếp: "${fileObj.name}"`, 'success');
        return true;
      }

      const openedWin = window.open(blobUrl, '_blank');
      if (openedWin) {
        setTimeout(() => URL.revokeObjectURL(blobUrl), 60000);
        this.showToast(`Đã mở tệp tin trực tiếp: "${fileObj.name}"`, 'success');
        return true;
      }
    } else if (preOpenedWin && !preOpenedWin.closed) {
      preOpenedWin.close();
    }

    URL.revokeObjectURL(blobUrl);
    if (!canPreviewInline) {
      this.showToast(`Định dạng "${fileObj.name}" không xem trực tiếp trên web. Hãy chuột phải vào file trong cửa sổ thư mục và chọn Open để mở bằng ứng dụng máy tính.`, 'info');
      return false;
    }

    // Chỉ fallback tải xuống nếu là file xem inline nhưng Popup Blocker chặn mở tab mới
    const fallbackBlobUrl = URL.createObjectURL(fileObj);
    const a = document.createElement('a');
    a.href = fallbackBlobUrl;
    a.download = fileObj.name;
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(fallbackBlobUrl), 60000);

    this.showToast(`Trình duyệt chặn mở tab mới, đã tải xuống: "${fileObj.name}"`, 'warning');
    return true;
  }

  async tryOpenFileFromLocalDirHandle(targetPath, preOpenedWin = null, doc = null) {
    try {
      const dirHandle = await this.getAuthorizedLocalDirHandle();
      if (!dirHandle) return false;

      const normTarget = String(targetPath || '').replace(/\\/g, '/').toLowerCase();
      const targetName = this.getBaseName(targetPath).toLowerCase();
      if (!targetName) return false;

      const searchInDir = async (handle, relPrefix = '', depth = 0) => {
        if (depth > 8) return null;
        for await (const [name, entry] of handle.entries()) {
          const entryRel = relPrefix ? `${relPrefix}/${name}` : name;
          if (entry.kind === 'file') {
            if (name.toLowerCase() === targetName) {
              return entry;
            }
          } else if (entry.kind === 'directory') {
            if (normTarget.includes(`/${name.toLowerCase()}/`) || depth < 4) {
              const found = await searchInDir(entry, entryRel, depth + 1);
              if (found) return found;
            }
          }
        }
        return null;
      };

      const fileHandle = await searchInDir(dirHandle);
      if (!fileHandle) return false;

      const fileObj = await fileHandle.getFile();
      return await this.openFileObjectDirectly(fileObj, preOpenedWin, doc);
    } catch (err) {
      console.warn('Không thể đọc file từ thư mục Local đã cấp quyền:', err);
      return false;
    }
  }

  async resolveSubDirHandleByPath(rootHandle, folderPath, targetFileName = '') {
    const segments = String(folderPath || '')
      .replace(/\\/g, '/')
      .split('/')
      .map(s => s.trim())
      .filter(Boolean);
    if (!segments.length) return rootHandle;

    const rootNameLower = String(rootHandle.name || '').toLowerCase();
    const rootIdx = segments.findIndex(s => s.toLowerCase() === rootNameLower);
    let deepestMatchedDir = rootHandle;
    if (rootIdx >= 0) {
      let cur = rootHandle;
      let matchedAll = true;
      for (let i = rootIdx + 1; i < segments.length; i++) {
        const segLower = segments[i].toLowerCase();
        let nextDir = null;
        for await (const [name, entry] of cur.entries()) {
          if (entry.kind === 'directory' && name.toLowerCase() === segLower) {
            nextDir = entry;
            break;
          }
        }
        if (!nextDir) {
          matchedAll = false;
          break;
        }
        cur = nextDir;
      }
      if (matchedAll) return cur;
      deepestMatchedDir = cur;
    }

    // Fallback 1: Nếu biết tên file, tìm chính xác thư mục cha chứa file đó (giới hạn trong nhánh sâu nhất đã khớp nếu có)
    const searchRoot = deepestMatchedDir;
    const fileLower = String(targetFileName || '').trim().toLowerCase();
    const normFolder = `/${String(folderPath || '').replace(/\\/g, '/').toLowerCase()}/`;
    if (fileLower) {
      const findParentOfFile = async (handle, depth = 0) => {
        if (depth > 8) return null;
        for await (const [name, entry] of handle.entries()) {
          if (entry.kind === 'file' && name.toLowerCase() === fileLower) {
            return handle;
          }
        }
        for await (const [name, entry] of handle.entries()) {
          if (entry.kind === 'directory') {
            if (normFolder.includes(`/${name.toLowerCase()}/`) || depth < 4) {
              const found = await findParentOfFile(entry, depth + 1);
              if (found) return found;
            }
          }
        }
        return null;
      };
      const parentByFile = await findParentOfFile(searchRoot);
      if (parentByFile) return parentByFile;
    }

    // Nếu đã khớp được ít nhất một thư mục con theo đường dẫn gốc -> dừng tại nhánh sâu nhất đó, tránh nhảy nhầm sang thư mục cùng tên ở HĐ khác
    if (deepestMatchedDir !== rootHandle) {
      return deepestMatchedDir;
    }

    // Fallback 2: Tìm theo tên thư mục đích cuối cùng trong cây thư mục đã cấp quyền
    const targetFolderName = segments[segments.length - 1].toLowerCase();
    if (targetFolderName === rootNameLower) return rootHandle;

    const findDirByName = async (handle, depth = 0) => {
      if (depth > 8) return null;
      for await (const [name, entry] of handle.entries()) {
        if (entry.kind === 'directory') {
          if (name.toLowerCase() === targetFolderName) return entry;
          if (normFolder.includes(`/${name.toLowerCase()}/`) || depth < 4) {
            const found = await findDirByName(entry, depth + 1);
            if (found) return found;
          }
        }
      }
      return null;
    };

    return (await findDirByName(rootHandle)) || rootHandle;
  }

  async showLocalDirectoryBrowserModal(dirHandle, originalPath = '', parentStack = []) {
    const existing = document.getElementById('maio-local-folder-modal');
    if (existing) existing.remove();

    const dirs = [];
    const files = [];
    for await (const [name, entry] of dirHandle.entries()) {
      if (entry.kind === 'directory') {
        dirs.push({ name, handle: entry });
      } else if (entry.kind === 'file') {
        files.push({ name, handle: entry });
      }
    }
    dirs.sort((a, b) => a.name.localeCompare(b.name, 'vi'));
    files.sort((a, b) => a.name.localeCompare(b.name, 'vi'));

    const modal = document.createElement('div');
    modal.id = 'maio-local-folder-modal';
    modal.className = 'modal-overlay';
    modal.style.cssText = 'position:fixed;inset:0;background:rgba(15,23,42,0.55);backdrop-filter:blur(3px);z-index:9999;display:flex;align-items:center;justify-content:center;padding:16px;';

    const esc = (s) => String(s || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
    const itemsHtml = [
      ...dirs.map((d, idx) => `
        <div class="local-dir-row" data-kind="dir" data-idx="${idx}" style="display:flex;align-items:center;gap:10px;padding:8px 12px;border-bottom:1px solid var(--border);cursor:pointer;border-radius:6px;">
          <i class="fa-solid fa-folder" style="color:#f59e0b;font-size:1.05rem;"></i>
          <span style="flex:1;font-weight:600;color:var(--text-main);word-break:break-word;">${esc(d.name)}</span>
          <span style="font-size:0.75rem;color:var(--text-muted);">Thư mục</span>
        </div>
      `),
      ...files.map((f, idx) => `
        <div class="local-file-row" data-kind="file" data-idx="${idx}" style="display:flex;align-items:center;gap:10px;padding:8px 12px;border-bottom:1px solid var(--border);cursor:pointer;border-radius:6px;">
          <i class="fa-regular fa-file-lines" style="color:#3b82f6;font-size:1.05rem;"></i>
          <span style="flex:1;color:var(--text-main);word-break:break-word;">${esc(f.name)}</span>
          <button type="button" class="button button-outline button-sm" style="pointer-events:none;font-size:0.75rem;">
            <i class="fa-solid fa-arrow-up-right-from-square"></i> Mở
          </button>
        </div>
      `)
    ].join('');

    modal.innerHTML = `
      <div style="background:var(--bg-card);color:var(--text-main);border:1px solid var(--border);border-radius:12px;width:100%;max-width:680px;max-height:82vh;display:flex;flex-direction:column;box-shadow:0 20px 50px rgba(0,0,0,0.25);overflow:hidden;">
        <div style="padding:14px 18px;border-bottom:1px solid var(--border);display:flex;align-items:center;justify-content:space-between;gap:12px;">
          <div style="min-width:0;">
            <div style="font-weight:700;font-size:1rem;display:flex;align-items:center;gap:8px;">
              <i class="fa-solid fa-folder-open" style="color:#f59e0b;"></i>
              <span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${esc(dirHandle.name)}</span>
            </div>
            ${originalPath ? `<div style="font-size:0.76rem;color:var(--text-muted);margin-top:2px;word-break:break-all;">${esc(originalPath)}</div>` : ''}
          </div>
          <div style="display:flex;align-items:center;gap:6px;flex-shrink:0;">
            ${parentStack.length > 0 ? `<button type="button" id="btn-local-dir-back" class="button button-outline button-sm"><i class="fa-solid fa-arrow-left"></i> Lên</button>` : ''}
            <button type="button" id="btn-local-dir-close" class="button button-outline button-sm"><i class="fa-solid fa-xmark"></i></button>
          </div>
        </div>
        <div style="padding:10px 14px;overflow-y:auto;flex:1;">
          ${itemsHtml || '<div style="padding:24px;text-align:center;color:var(--text-muted);">Thư mục này đang trống.</div>'}
        </div>
        <div style="padding:12px 18px;border-top:1px solid var(--border);display:flex;align-items:center;justify-content:space-between;gap:10px;background:var(--bg-app);">
          <span style="font-size:0.78rem;color:var(--text-muted);">${dirs.length} thư mục • ${files.length} tệp tin</span>
          <div style="display:flex;gap:8px;">
            ${originalPath ? `<button type="button" id="btn-local-dir-copy" class="button button-outline button-sm"><i class="fa-regular fa-copy"></i> Copy đường dẫn</button>` : ''}
            <button type="button" id="btn-local-dir-done" class="button button-primary button-sm">Đóng</button>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modal);

    const closeModal = () => modal.remove();
    modal.addEventListener('click', (e) => {
      if (e.target === modal) closeModal();
    });
    modal.querySelector('#btn-local-dir-close')?.addEventListener('click', closeModal);
    modal.querySelector('#btn-local-dir-done')?.addEventListener('click', closeModal);

    modal.querySelector('#btn-local-dir-back')?.addEventListener('click', () => {
      const prev = parentStack[parentStack.length - 1];
      if (prev) {
        this.showLocalDirectoryBrowserModal(prev, originalPath, parentStack.slice(0, -1));
      }
    });

    modal.querySelector('#btn-local-dir-copy')?.addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(originalPath);
        this.showToast('Đã sao chép đường dẫn thư mục vào Clipboard!', 'success');
      } catch (_) {}
    });

    modal.querySelectorAll('.local-dir-row').forEach(row => {
      row.addEventListener('click', () => {
        const idx = Number(row.dataset.idx);
        const target = dirs[idx];
        if (target) {
          this.showLocalDirectoryBrowserModal(target.handle, originalPath, [...parentStack, dirHandle]);
        }
      });
    });

    modal.querySelectorAll('.local-file-row').forEach(row => {
      row.addEventListener('click', async () => {
        const idx = Number(row.dataset.idx);
        const target = files[idx];
        if (!target) return;
        const preWin = this.isInlinePreviewableFile(target.name) ? window.open('', '_blank') : null;
        try {
          const fileObj = await target.handle.getFile();
          await this.openFileObjectDirectly(fileObj, preWin);
        } catch (err) {
          if (preWin && !preWin.closed) preWin.close();
          this.showToast('Không thể đọc tệp tin từ thư mục đã chọn.', 'error');
        }
      });
    });
  }

  buildFilePickerId(keyStr) {
    const raw = String(keyStr || '').trim().toLowerCase();
    if (!raw) return 'maio_root_v2';
    let h = 2166136261;
    for (let i = 0; i < raw.length; i++) {
      h ^= raw.charCodeAt(i);
      h = Math.imul(h, 16777619);
    }
    return `p2_${(h >>> 0).toString(36)}`;
  }

  async tryOpenFolderFromLocalDirHandle(folderPath, targetFileName = '') {
    try {
      const dirHandle = await this.getAuthorizedLocalDirHandle();
      if (!dirHandle) return false;

      const targetDir = await this.resolveSubDirHandleByPath(dirHandle, folderPath, targetFileName);
      if (!targetDir) return false;

      // Mở thẳng cửa sổ File Explorer chuẩn của Windows tại đúng thư mục đã tìm thấy (giống nút mở thư mục CPMS)
      if ('showOpenFilePicker' in window) {
        try {
          const [picked] = await window.showOpenFilePicker({
            id: this.buildFilePickerId(folderPath || targetDir.name),
            startIn: targetDir,
            multiple: false
          });
          if (picked) {
            const fileObj = await picked.getFile();
            const preWin = this.isInlinePreviewableFile(fileObj.name) ? window.open('', '_blank') : null;
            await this.openFileObjectDirectly(fileObj, preWin);
          }
          return true;
        } catch (pickerErr) {
          if (pickerErr.name === 'AbortError') {
            return true;
          }
          console.warn('showOpenFilePicker fallback sang Modal duyệt thư mục:', pickerErr);
        }
      }

      await this.showLocalDirectoryBrowserModal(targetDir, folderPath, []);
      return true;
    } catch (err) {
      console.warn('Không thể mở thư mục từ quyền Local đã cấp:', err);
      return false;
    }
  }

  /**
   * Tìm đường dẫn thư mục gốc thật trên máy tính (VD: D:\OneDrive\_Cong Viec\_Westlake Residential)
   * dựa trên tên thư mục đã cấp quyền (rootName) và các đường dẫn local_link có sẵn trong dự án.
   */
  resolveKnownLocalBasePrefix(rootName = '', currentInput = '') {
    const cleanRoot = String(rootName || window.__MAIO_APP__?.localDirectoryHandle?.name || '').trim();
    const rootLower = cleanRoot.toLowerCase();

    const extractPrefixFromPath = (rawPath) => {
      const p = String(rawPath || '').trim().replace(/\//g, '\\');
      if (!/^[A-Za-z]:\\/.test(p) && !p.startsWith('\\\\')) return '';
      if (!rootLower) return '';
      const pLower = p.toLowerCase();
      const idx = pLower.indexOf(`\\${rootLower}\\`);
      if (idx >= 0) return p.slice(0, idx + 1 + cleanRoot.length);
      if (pLower.endsWith(`\\${rootLower}`)) return p;
      return '';
    };

    const fromCur = extractPrefixFromPath(currentInput);
    if (fromCur) return fromCur;

    if (cleanRoot) {
      // Tìm trong danh sách hồ sơ hiện có của dự án (ưu tiên đường dẫn có nhiều cấp hơn đường dẫn đoán mặc định D:\OneDrive\<root>)
      const defaultGuessed = `d:\\onedrive\\${rootLower}`;
      let bestMatch = '';
      for (const d of (this.documents || [])) {
        const cand = extractPrefixFromPath(d.local_link || d.file_link);
        if (cand) {
          if (cand.toLowerCase() !== defaultGuessed) return cand;
          if (!bestMatch) bestMatch = cand;
        }
      }
      if (bestMatch) return bestMatch;

      try {
        const cached = localStorage.getItem(`maio_local_root_prefix_${this.currentProjectId || 'default'}`);
        if (cached && cached.toLowerCase().endsWith(`\\${rootLower}`)) return cached;
      } catch (_) {}

      return `D:\\OneDrive\\${cleanRoot}`;
    }

    return `D:\\OneDrive\\DuAn_${this.currentProjectId || 'CHC1'}`;
  }

  /**
   * Chuẩn hóa đường dẫn cục bộ trước khi mở bằng MAIO-Open (tự sửa nếu bị lưu thiếu thư mục cha của rootName)
   */
  normalizeLocalPathForOpen(targetPath) {
    const raw = String(targetPath || '').trim().replace(/\//g, '\\');
    if (!raw) return raw;

    let cleanRoot = String(window.__MAIO_APP__?.localDirectoryHandle?.name || '').trim();
    if (!cleanRoot) {
      try {
        cleanRoot = String(localStorage.getItem(`maio_local_root_name_${this.currentProjectId || 'default'}`) || '').trim();
      } catch (_) {}
    }

    // Nếu vẫn chưa có cleanRoot (do chưa chọn thư mục trong phiên hiện tại), thử suy ra từ chính đường dẫn dạng D:\OneDrive\<RootFolder>\...
    if (!cleanRoot) {
      const mOneDrive = raw.match(/^[A-Za-z]:\\OneDrive\\([^\\]+)\\/i);
      if (mOneDrive && mOneDrive[1]) {
        cleanRoot = mOneDrive[1].trim();
      }
    }
    if (!cleanRoot) return raw;

    try {
      localStorage.setItem(`maio_local_root_name_${this.currentProjectId || 'default'}`, cleanRoot);
    } catch (_) {}

    const knownBase = this.resolveKnownLocalBasePrefix(cleanRoot);
    if (!knownBase) return raw;

    try {
      localStorage.setItem(`maio_local_root_prefix_${this.currentProjectId || 'default'}`, knownBase);
    } catch (_) {}

    const rawLower = raw.toLowerCase();
    const rootToken = `\\${cleanRoot.toLowerCase()}\\`;
    const idx = rawLower.indexOf(rootToken);
    if (idx >= 0) {
      const currentBase = raw.slice(0, idx + 1 + cleanRoot.length);
      if (currentBase.toLowerCase() !== knownBase.toLowerCase()) {
        return `${knownBase}${raw.slice(idx + 1 + cleanRoot.length)}`;
      }
    }
    return raw;
  }

  async openLocalPath(targetPath, isFolder = false, action = 'open', preOpenedWin = null, targetFileName = '', doc = null) {
    if (!targetPath || !String(targetPath).trim()) {
      if (preOpenedWin && !preOpenedWin.closed) preOpenedWin.close();
      this.showToast('Chưa có thông tin đường dẫn cục bộ trên máy tính!', 'warning');
      return false;
    }
    const cleanPath = this.normalizeLocalPathForOpen(String(targetPath).trim());
    const protocolAction = isFolder ? 'folder' : (action === 'select' ? 'select' : 'open');

    // Nếu là Windows Desktop:
    // - Khi ĐÃ cài MAIO-Open ('installed'): cả Mở file và Mở thư mục đều mở trực tiếp trên Windows (File Explorer)
    // - Khi CHƯA cài MAIO-Open: Mở thư mục giữ nguyên luồng showOpenFilePicker để chuột phải mở file; Mở file sẽ nhắc cài 1 lần
    if (maioOpen.isWindowsDesktop()) {
      const maioOpenStatus = maioOpen.getStatus();
      if (maioOpenStatus === 'installed') {
        if (preOpenedWin && !preOpenedWin.closed) preOpenedWin.close();
        const targetForProtocol = isFolder && doc && (doc.local_link || (!String(doc.file_link || '').startsWith('http') && doc.file_link))
          ? this.normalizeLocalPathForOpen(String(doc.local_link || doc.file_link).trim())
          : cleanPath;
        maioOpen.openViaProtocol(protocolAction, targetForProtocol);
        this.showToast(
          isFolder
            ? `Đang mở thư mục trên máy tính qua MAIO-Open: "${this.getBaseName(cleanPath)}"`
            : `Đang mở trực tiếp trên máy tính qua MAIO-Open: "${this.getBaseName(cleanPath)}"`,
          'success'
        );
        return true;
      }

      if (!isFolder && !maioOpenStatus) {
        if (preOpenedWin && !preOpenedWin.closed) preOpenedWin.close();
        const choice = await maioOpen.promptInstallModal({
          actionLabel: 'Mở file',
        });
        if (choice === 'installed') {
          maioOpen.openViaProtocol(protocolAction, cleanPath);
          this.showToast(`Đang mở trực tiếp trên máy tính qua MAIO-Open: "${this.getBaseName(cleanPath)}"`, 'success');
          return true;
        }
        if (choice === 'cancel') {
          return false;
        }
        if (choice === 'browser_only') {
          if (!this.isInlinePreviewableFile(cleanPath)) {
            const folderPath = this.getFolderPath(cleanPath) || cleanPath;
            const openedFolder = await this.tryOpenFolderFromLocalDirHandle(folderPath, this.getBaseName(cleanPath));
            if (openedFolder) return true;
          }
        }
      }
    }

    // Sử dụng trực tiếp quyền thư mục Local đã cấp trên trình duyệt (chế độ trình duyệt)
    if (!isFolder) {
      const openedDirect = await this.tryOpenFileFromLocalDirHandle(cleanPath, preOpenedWin, doc);
      if (openedDirect) return true;
    } else {
      const openedFolderDirect = await this.tryOpenFolderFromLocalDirHandle(cleanPath, targetFileName);
      if (openedFolderDirect) return true;
    }

    if (preOpenedWin && !preOpenedWin.closed) {
      preOpenedWin.close();
    }

    // Fallback nếu chưa cấp quyền thư mục Local hoặc trình duyệt không hỗ trợ File System Access API
    let copied = false;
    try {
      await navigator.clipboard.writeText(cleanPath);
      copied = true;
    } catch (_) {}

    await this.alertAsync({
      title: copied
        ? `Đã sao chép đường dẫn ${isFolder ? 'thư mục' : 'tệp tin'}`
        : `Đường dẫn ${isFolder ? 'thư mục' : 'tệp tin'} trên máy tính`,
      type: copied ? 'success' : 'info',
      message: copied
        ? `Đường dẫn đã được sao chép vào Clipboard:\n\n${cleanPath}\n\nHãy vào Cài đặt -> Chọn thư mục máy tính gốc để cấp quyền mở trực tiếp trên trình duyệt, hoặc nhấn [Windows + R] / dán (Ctrl+V) vào File Explorer.`
        : `Vui lòng sao chép đường dẫn dưới đây để mở trên File Explorer:\n\n${cleanPath}`,
    });
    return false;
  }

  async handleOpenDocFile(doc) {
    if (!doc) return;
    const link = doc.local_link || doc.file_link || doc.drive_link;
    if (!link || !String(link).trim()) {
      await this.alertAsync({
        title: 'Chưa có đường dẫn tệp tin',
        type: 'warning',
        message: 'Hồ sơ này chưa có đường dẫn tệp tin (File Link)!\n\nVui lòng bấm nút Chỉnh sửa (hình cây bút) để cập nhật đường dẫn tệp tin lưu trữ.',
      });
      return;
    }
    const cleanLink = String(link).trim();
    if (cleanLink.startsWith('http://') || cleanLink.startsWith('https://')) {
      window.open(cleanLink, '_blank');
      return;
    }

    const canInline = this.isInlinePreviewableFile(cleanLink);
    const isWinDesktop = maioOpen.isWindowsDesktop();
    const maioStatus = maioOpen.getStatus();

    // Nếu là Windows Desktop và đã cài (hoặc chưa chọn bỏ qua) MAIO-Open: ưu tiên mở thẳng file gốc hoặc nhắc cài 1 lần
    if (isWinDesktop && maioStatus !== 'browser_only') {
      await this.openLocalPath(cleanLink, false, 'open', null, '', doc);
      return;
    }

    // Với các file không xem trực tiếp được trên trình duyệt (Excel, Word, zip, dwg...), chuyển thẳng sang mở thư mục chứa file đó để chuột phải -> Open làm việc trực tiếp
    if (!canInline) {
      await this.handleOpenDocFolder(doc);
      return;
    }

    // Mở trước tab trống đồng bộ nếu là file xem trực tiếp (PDF/ảnh/txt) để tránh bị Popup Blocker chặn
    const hasDirHandle = Boolean(window.__MAIO_APP__?.localDirectoryHandle);
    const preOpenedWin = hasDirHandle ? window.open('', '_blank') : null;

    await this.openLocalPath(cleanLink, false, 'open', preOpenedWin, '', doc);
  }

  async handleOpenDocFolder(doc, contract = null) {
    if (!doc) return;
    const rawLink = doc.local_link || doc.file_link || '';
    let folderPath = '';
    if (rawLink && !rawLink.startsWith('http')) {
      folderPath = this.getFolderPath(rawLink);
    }

    if (!folderPath && doc.drive_link && doc.drive_link.startsWith('http')) {
      window.open(doc.drive_link, '_blank');
      return;
    }

    if (!folderPath && contract) {
      folderPath = this.getDriveDocPathForContract(contract);
    }

    if (!folderPath) {
      await this.alertAsync({
        title: 'Chưa có thư mục lưu trữ',
        type: 'warning',
        message: 'Chưa có thông tin thư mục lưu trữ cho hồ sơ này.',
      });
      return;
    }

    // Gửi lệnh mở File Explorer (nếu đã cài MAIO-Open) hoặc hiển thị cửa sổ duyệt thư mục đã cấp quyền (để chuột phải mở file)
    const targetFileName = (rawLink && !rawLink.startsWith('http')) ? this.getBaseName(rawLink) : '';
    await this.openLocalPath(folderPath, true, 'open', null, targetFileName, doc);
  }

  /**
   * Kiểm tra hồ sơ có phải loại Contract (CON) hoặc Appendix (APP / Phụ lục) không
   */
  isContractOrAppDoc(doc) {
    if (!doc) return false;
    const cat = String(doc.category || '').trim().toUpperCase();
    const sub1 = String(doc.sub_type1 || '').trim().toUpperCase();
    const title = String(doc.title || '').toLowerCase();
    return (
      cat === 'CON' || cat === 'CONTRACT' || cat === 'HỢP ĐỒNG' || cat === 'HD' ||
      cat === 'APP' || cat === 'APPENDIX' || cat === 'PHỤ LỤC' || cat === 'PLHD' || cat === 'PL' ||
      sub1 === 'APP' ||
      title.includes('contract') || title.includes('hợp đồng') || title.includes('phụ lục') || title.includes('appendix')
    );
  }

  /**
   * Lấy ngày nhận của hồ sơ (riêng Contract và APP thì ngày nhận chính là ngày ký)
   */
  getDocReceivedDate(doc, fallbackContract = null) {
    if (!doc) return null;
    if (this.isContractOrAppDoc(doc)) {
      const targetC = (this.contracts || []).find((c) => c.id === doc.contract_id) || fallbackContract;
      if (targetC && targetC.signing_date) {
        return targetC.signing_date;
      }
      return doc.received_date || doc.start_date || null;
    }
    let recDate = doc.received_date;
    if (!recDate || String(recDate).trim() === '' || recDate === '—') {
      if (doc.start_date && String(doc.start_date).trim() !== '' && doc.start_date !== '—') {
        recDate = doc.start_date;
      } else if (doc.doc_no && /^(\d{2})(\d{2})(\d{2})\./.test(String(doc.doc_no).trim())) {
        const m = String(doc.doc_no).trim().match(/^(\d{2})(\d{2})(\d{2})\./);
        if (m) {
          const yr = Number(m[1]) > 50 ? `19${m[1]}` : `20${m[1]}`;
          recDate = `${yr}-${m[2]}-${m[3]}`;
        }
      }
    }
    return recDate;
  }

  /**
   * Parse chuỗi ngày linh hoạt (hỗ trợ dd/mm, dd-mm, dd.mm, ddmm, dd/mm/yy, dd/mm/yyyy, yyyy-mm-dd).
   * Nếu người dùng không nhập năm thì mặc định dùng năm hiện tại. Trả về ISO 'yyyy-mm-dd' hoặc ''.
   */
  parseFlexibleDateInput(rawVal) {
    const s = String(rawVal || '').trim();
    if (!s || s === '—') return '';

    const buildValidIso = (y, m, d) => {
      if (y < 1900 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return '';
      const dt = new Date(y, m - 1, d);
      if (dt.getFullYear() !== y || dt.getMonth() !== m - 1 || dt.getDate() !== d) return '';
      return `${String(y).padStart(4, '0')}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    };

    const curYear = new Date().getFullYear();

    // 1. ISO yyyy-mm-dd
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (m) return buildValidIso(Number(m[1]), Number(m[2]), Number(m[3]));

    // 2. dd/mm/yyyy hoặc dd/mm/yy (dấu phân cách /, -, .)
    m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
    if (m) {
      let yr = Number(m[3]);
      if (m[3].length === 2) yr += 2000;
      return buildValidIso(yr, Number(m[2]), Number(m[1]));
    }

    // 3. Chỉ nhập ngày/tháng: dd/mm, dd-mm, dd.mm -> mặc định năm hiện tại
    m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})$/);
    if (m) return buildValidIso(curYear, Number(m[2]), Number(m[1]));

    // 4. Nhập số liền: ddmm, ddmmyy, ddmmyyyy
    if (/^\d{4}$/.test(s)) {
      return buildValidIso(curYear, Number(s.slice(2, 4)), Number(s.slice(0, 2)));
    }
    if (/^\d{6}$/.test(s)) {
      return buildValidIso(2000 + Number(s.slice(4, 6)), Number(s.slice(2, 4)), Number(s.slice(0, 2)));
    }
    if (/^\d{8}$/.test(s)) {
      return buildValidIso(Number(s.slice(4, 8)), Number(s.slice(2, 4)), Number(s.slice(0, 2)));
    }

    return '';
  }

  /**
   * Lấy ngày hoàn thành của hồ sơ (riêng Contract và APP thì ngày hoàn thành chính là ngày ký)
   */
  getDocCompletedDate(doc, fallbackContract = null) {
    if (!doc) return null;
    if (this.isContractOrAppDoc(doc)) {
      const targetC = (this.contracts || []).find((c) => c.id === doc.contract_id) || fallbackContract;
      if (targetC && targetC.signing_date) {
        return targetC.signing_date;
      }
      return doc.return_date || doc.due_date || doc.received_date || doc.start_date || null;
    }
    const rawDone = doc.return_date || doc.due_date;
    if (rawDone && String(rawDone).trim() !== '' && rawDone !== '—') {
      return rawDone;
    }
    if (this.isDocCompleted(doc)) {
      return this.getDocReceivedDate(doc, fallbackContract) || null;
    }
    return null;
  }

  removeAccents(str) {
    if (!str || typeof str !== 'string') return '';
    return str
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .toLowerCase();
  }

  getCompanyCodeColor(code) {
    const s = String(code || '').trim().toUpperCase();
    if (!s) return 'var(--text-muted)';
    // Bảng 24 màu độ tương phản cao, sắp xen kẽ nóng - lạnh để các mã đứng cạnh không trùng màu
    const palette = [
      '#1d4ed8', '#dc2626', '#059669', '#d97706', '#7c3aed', '#0891b2',
      '#db2777', '#65a30d', '#ea580c', '#4338ca', '#0d9488', '#be123c',
      '#0284c7', '#b45309', '#9333ea', '#15803d', '#e11d48', '#0f766e',
      '#c2410c', '#6d28d9', '#0369a1', '#a21caf', '#4d7c0f', '#991b1b',
    ];
    const uniqueCodes = Array.from(new Set(
      (this.contracts || [])
        .flatMap((c) => [c?.code_b, c?.code_a, c?.company_code])
        .map((v) => String(v || '').trim().toUpperCase())
        .filter(Boolean)
    )).sort();
    const idx = uniqueCodes.indexOf(s);
    if (idx >= 0) {
      if (idx < palette.length) return palette[idx];
      const hue = Math.round((idx * 137.508) % 360);
      return `hsl(${hue}, 76%, 36%)`;
    }
    let hash = 0;
    for (let i = 0; i < s.length; i++) {
      hash = ((hash << 5) - hash) + s.charCodeAt(i);
      hash |= 0;
    }
    return palette[Math.abs(hash) % palette.length];
  }

  getCompanyCodeByName(name, group = 'B') {
    if (!name || typeof name !== 'string') return '';
    const n = name.trim();
    if (!n) return '';

    const upper = n.toUpperCase();
    const knownShortCodes = [
      'CLI', 'VEC', 'VNCN', 'CTC', 'KD', 'NSH', 'TID', 'HHG', 'HD', 'EC',
      'EC-KD', 'EC-TG', 'EC-PHC', 'EC-NSH', 'HTC', 'HTCONS', 'VTIC', 'VNCC',
      'ACIT', 'DPA', 'DP', 'ICE', 'TG', 'HDAT', 'HADU', 'CVL', 'PADO', 'MKD',
      'PCV', 'MN', 'SHVN', 'MS', 'TTT', 'KTM', 'KKVL', 'GLX', 'LKH', 'HIWIN',
      'ATVN', 'HISUNG', 'TP', 'GOOD', 'TPHAT', 'AUSTDOOR', 'PL', 'TT', 'PENTA',
      'GTS', 'HH', 'ABUSS', 'TA', 'TM', 'HA', 'VIETA', 'DK', 'DKE', 'HTTL'
    ];
    if (knownShortCodes.includes(upper)) return upper;

    const lower = n.toLowerCase();

    // Bên A (Chủ đầu tư / Tổng thầu)
    if (group === 'A' || lower.includes('chủ đầu tư') || lower.includes('vietnam investment') || lower.includes('cli')) {
      if (lower.includes('việt nam') || lower.includes('vina') || lower.includes('kỹ thuật việt nam') || lower.includes('vec')) return 'VEC';
      return 'CLI';
    }

    // Mapping từ điển chuẩn CPMS Plus cho các nhà thầu / đối tác Bên B
    if (lower.includes('vncn') || lower.includes('xây dựng và kỹ thuật vncn')) return 'EC';
    if (lower.includes('coteccons') || lower.includes('ctc')) return 'CTC';
    if (lower.includes('khang đạt') || lower.includes('kd')) return 'KD';
    if (lower.includes('nam sông hồng') || lower.includes('nsh')) return 'NSH';
    if (lower.includes('tường kính tid') || lower.includes('tid')) return 'TID';
    if (lower.includes('hhg') || lower.includes('hồng hà')) return 'HHG';
    if (lower.includes('htcons') || lower.includes('h&t') || lower.includes('ht cons')) return 'HTCONS';
    if (lower.includes('vtic')) return 'VTIC';
    if (lower.includes('vncc')) return 'VNCC';
    if (lower.includes('acit') || lower.includes('á châu')) return 'ACIT';
    if (lower.includes('dp architect') || lower.includes('kiến trúc dp')) return 'DP';
    if (lower.includes('indochine') || lower.includes('ice')) return 'ICE';
    if (lower.includes('thời gian') || lower.includes('ec-tg')) return 'TG';
    if (lower.includes('huy dương') || lower.includes('hà nội')) return 'HD';
    if (lower.includes('hoàng đạt')) return 'HDAT';
    if (lower.includes('hà dung')) return 'HADU';
    if (lower.includes('cát vạn lợi')) return 'CVL';
    if (lower.includes('việt á')) return 'VIETA';
    if (lower.includes('eusteel')) return 'EUS';
    if (lower.includes('pado')) return 'PADO';
    if (lower.includes('mikado')) return 'MKD';
    if (lower.includes('poong cheon')) return 'PCV';
    if (lower.includes('minh nghĩa')) return 'MN';
    if (lower.includes('sh vn') || lower.includes('shvn')) return 'SHVN';
    if (lower.includes('ms plus')) return 'MS';
    if (lower.includes('ttt')) return 'TTT';
    if (lower.includes('ktm')) return 'KTM';
    if (lower.includes('kim khí vật liệu')) return 'KKVL';
    if (lower.includes('galaxy')) return 'GLX';
    if (lower.includes('lim kim hai')) return 'LKH';
    if (lower.includes('hiwin')) return 'HIWIN';
    if (lower.includes('an toàn việt nam') || lower.includes('atvn')) return 'ATVN';
    if (lower.includes('hisung')) return 'HISUNG';
    if (lower.includes('thuận phát')) return 'TP';
    if (lower.includes('good')) return 'GOOD';
    if (lower.includes('trường phát')) return 'TPHAT';
    if (lower.includes('austdoor')) return 'AUSTDOOR';
    if (lower.includes('phương linh') || lower.includes('phc')) return 'PL';
    if (lower.includes('thanh tâm')) return 'TT';
    if (lower.includes('penta')) return 'PENTA';
    if (lower.includes('thủy sanh')) return 'GTS';
    if (lower.includes('huế hậu')) return 'HH';
    if (lower.includes('abuss')) return 'ABUSS';
    if (lower.includes('tuấn anh')) return 'TA';
    if (lower.includes('tân mỹ')) return 'TM';
    if (lower.includes('hà an')) return 'HA';
    if (lower.includes('dk engineering')) return 'DK';
    if (lower.includes('hoàng thành thăng long')) return 'HTTL';

    // Tra cứu trong các hợp đồng đã có cùng tên công ty trong dự án
    if (this.contracts) {
      const existing = this.contracts.find((c) =>
        (c.company_b && c.company_b.trim().toLowerCase() === lower && c.code_b) ||
        (c.company_a && c.company_a.trim().toLowerCase() === lower && c.code_a)
      );
      if (existing) {
        if (existing.company_b && existing.company_b.trim().toLowerCase() === lower && existing.code_b) return existing.code_b;
        if (existing.company_a && existing.company_a.trim().toLowerCase() === lower && existing.code_a) return existing.code_a;
      }
    }

    return '';
  }

  /**
   * Xác định nguồn của dự án ('local' hoặc 'online') để hiển thị rõ trong danh sách & cạnh tên dự án
   */
  getProjectOriginMode(project) {
    if (!project) return 'local';
    if (project.id === this.currentProjectId && this.activeFileHandle) {
      return 'local';
    }
    if (project.data_origin === 'local') return 'local';
    if (project.data_origin === 'online' || project.source === 'drive_sync') return 'online';

    const gdriveSvc = window.__MAIO_GDRIVE_SERVICE__;
    if (gdriveSvc && typeof gdriveSvc.isSignedIn === 'function' && gdriveSvc.isSignedIn()) {
      return 'online';
    }
    return 'local';
  }

  /**
   * Format tên hiển thị của dự án trong dropdown danh sách dự án với nhãn [Local] / [Online] ở phía trước
   */
  formatProjectOptionLabel(project) {
    if (!project) return '';
    const mode = this.getProjectOriginMode(project);
    const onlineList = window.__MAIO_APP__?.onlineDriveProjects || [];
    const hasOnline = !project.online_unlinked && Boolean(
      project.drive_synced ||
        mode === 'online' ||
        onlineList.some((o) => o.projectId === project.id)
    );
    const linkedLocal =
      (project.id === this.currentProjectId ? this.activeFileHandle?.name : '') ||
      project.source_filename ||
      '';

    if (hasOnline && linkedLocal) {
      return `☁️💻 [Online ↔ Local: ${linkedLocal}] ${project.name || project.id}`;
    }
    if (hasOnline) {
      return `☁️ [Online] ${project.name || project.id}`;
    }
    return `💻 [Local] ${project.name || project.id}`;
  }

  updateProjectSelectorUI() {
    const selector = document.getElementById('project-selector');
    if (!selector) return;

    const onlineList = window.__MAIO_APP__?.onlineDriveProjects || [];

    if (!this.projects || this.projects.length === 0) {
      this.currentProjectId = null;
      this.activeFileHandle = null;
      this._lastKnownFileModified = 0;

      let emptyOptionsHtml = '';
      if (onlineList.length > 0) {
        emptyOptionsHtml += `<option value="" disabled selected>-- Chọn dự án Online trên Google Drive (${onlineList.length}) --</option>`;
        onlineList.forEach((item) => {
          emptyOptionsHtml += `<option value="DRIVE_ONLINE:${item.fileId}" data-drive-prj-id="${item.projectId}">☁️ [Online] Dự án ${item.projectId}</option>`;
        });
      } else {
        emptyOptionsHtml += `<option value="" disabled selected>-- Chưa có dự án nào --</option>`;
      }
      selector.innerHTML = emptyOptionsHtml;

      const activePrjName = document.getElementById('active-project-name');
      if (activePrjName) activePrjName.textContent = 'Chưa có dự án nào';
      const topProjName = document.getElementById('top-project-name');
      if (topProjName) topProjName.textContent = onlineList.length > 0 ? 'Chọn dự án Online từ Google Drive' : 'Chưa có dự án nào';
      const topProjLoc = document.getElementById('top-project-location');
      if (topProjLoc) topProjLoc.textContent = '—';
      if (typeof window.__MAIO_APP__?.updateProjectSourceBadge === 'function') {
        window.__MAIO_APP__.updateProjectSourceBadge();
      }
      return;
    }

    let optionsHtml = '';
    // Đảm bảo currentProjectId hợp lệ
    if (!this.projects.some((p) => p.id === this.currentProjectId)) {
      this.currentProjectId = this.projects[0].id;
    }

    this.projects.forEach((p) => {
      const isSel = p.id === this.currentProjectId ? 'selected' : '';
      optionsHtml += `<option value="${p.id}" ${isSel}>${this.formatProjectOptionLabel(p)}</option>`;
    });

    // Bổ sung các dự án Online trên Google Drive chưa có bản local trên máy này (hoặc đã bị ngắt liên kết)
    const activeLinkedProjects = this.projects.filter((p) => !p.online_unlinked);
    const localIds = new Set(activeLinkedProjects.map((p) => p.id));
    const linkedOnlineIds = new Set(
      activeLinkedProjects.flatMap((p) => [
        ...(Array.isArray(p.linked_online_file_ids) ? p.linked_online_file_ids : []),
        p.linked_online_file_id || '',
      ]).filter(Boolean)
    );
    const localFileNames = new Set(
      activeLinkedProjects
        .flatMap((p) => [
          p.source_filename,
          p.id === this.currentProjectId ? this.activeFileHandle?.name : '',
        ])
        .filter(Boolean)
        .map((n) => String(n).trim().toLowerCase())
    );
    const hasSinglePureOnlineOpen =
      onlineList.length === 1 &&
      activeLinkedProjects.some((p) => (p.data_origin === 'online' || p.source === 'drive_sync') && !(p.id === this.currentProjectId ? this.activeFileHandle?.name : p.source_filename));

    onlineList.forEach((item) => {
      if (hasSinglePureOnlineOpen) return;
      const itemFileLower = String(item.fileName || '').trim().toLowerCase();
      const itemIdAsCpmsLower = `${String(item.projectId || '').trim().toLowerCase()}.cpms`;
      if (
        localIds.has(item.projectId) ||
        linkedOnlineIds.has(item.fileId) ||
        linkedOnlineIds.has(item.projectId) ||
        (itemFileLower && localFileNames.has(itemFileLower)) ||
        localFileNames.has(itemIdAsCpmsLower)
      ) {
        return;
      }
      optionsHtml += `<option value="DRIVE_ONLINE:${item.fileId}" data-drive-prj-id="${item.projectId}">☁️ [Online] Dự án ${item.projectId}</option>`;
    });

    selector.innerHTML = optionsHtml;
    selector.value = this.currentProjectId;

    const curPrj = this.projects.find((p) => p.id === this.currentProjectId);
    const topProjLoc = document.getElementById('top-project-location');
    if (topProjLoc) {
      topProjLoc.textContent = (curPrj && curPrj.location && String(curPrj.location).trim()) ? String(curPrj.location).trim() : '—';
    }
    const topProjName = document.getElementById('top-project-name');
    if (topProjName) {
      topProjName.textContent = curPrj ? (curPrj.name || curPrj.id) : 'Chưa có dự án nào';
    }

    // Cập nhật tên dự án trên Dashboard nếu có
    const activePrjName = document.getElementById('active-project-name');
    if (activePrjName) {
      if (curPrj) activePrjName.textContent = curPrj.name || curPrj.id;
    }

    if (typeof window.__MAIO_APP__?.updateProjectSourceBadge === 'function') {
      window.__MAIO_APP__.updateProjectSourceBadge();
    }
  }

  bindEvents() {
    if (this.eventsBound) return;
    this.eventsBound = true;

    const tabBtns = document.querySelectorAll('.group-tab-btn');
    tabBtns.forEach((btn) => {
      btn.addEventListener('click', () => {
        tabBtns.forEach((b) => b.classList.remove('active'));
        btn.classList.add('active');
        this.currentGroup = btn.getAttribute('data-group');
        this.categoryFilter = 'ALL';
        this.render();
      });
    });

    const searchInput = document.getElementById('contract-search-input');
    const clearContractSearchBtn = document.getElementById('btn-clear-contract-search');
    searchInput?.addEventListener('input', (e) => {
      this.searchQuery = e.target.value.trim();
      if (clearContractSearchBtn) {
        clearContractSearchBtn.classList.toggle('hidden', !e.target.value);
      }
      this.render();
    });

    clearContractSearchBtn?.addEventListener('click', () => {
      if (searchInput) {
        searchInput.value = '';
        searchInput.focus();
      }
      this.searchQuery = '';
      clearContractSearchBtn.classList.add('hidden');
      this.render();
    });

    const catFilter = document.getElementById('contract-category-filter');
    catFilter?.addEventListener('change', (e) => {
      this.categoryFilter = e.target.value;
      this.render();
    });

    const repAFilterEl = document.getElementById('contract-repa-filter');
    repAFilterEl?.addEventListener('change', (e) => {
      this.repAFilter = e.target.value || 'ALL';
      this.render();
    });

    document.getElementById('btn-reset-contract-filters')?.addEventListener('click', () => {
      this.searchQuery = '';
      this.categoryFilter = 'ALL';
      this.repAFilter = 'ALL';
      if (searchInput) searchInput.value = '';
      if (clearContractSearchBtn) clearContractSearchBtn.classList.add('hidden');
      if (catFilter) catFilter.value = 'ALL';
      if (repAFilterEl) repAFilterEl.value = 'ALL';
      this.render();
    });

    document.getElementById('btn-add-contract')?.addEventListener('click', () => {
      this.openContractFormModal();
    });

    document.getElementById('btn-add-cpb')?.addEventListener('click', () => {
      this.openCreateCPBModal();
    });

    // Lắng nghe chọn dự án
    const projectSelector = document.getElementById('project-selector');
    projectSelector?.addEventListener('change', async (e) => {
      const val = e.target.value;
      if (val === 'CREATE_NEW') {
        projectSelector.value = this.currentProjectId || '';
        this.openCreateProjectModal();
      } else if (val === 'MANAGE_ONLINE') {
        projectSelector.value = this.currentProjectId || '';
        window.__MAIO_APP__?.openOnlineProjectManagerModal?.();
      } else if (val === 'IMPORT_NEW') {
        // Trả lại giá trị trước đó trên UI
        projectSelector.value = this.currentProjectId;
        this.pickAndLoadLocalCPMSFile();
      } else if (String(val).startsWith('DRIVE_ONLINE:')) {
        const fileId = val.slice('DRIVE_ONLINE:'.length);
        const selOpt = projectSelector.selectedOptions?.[0];
        const drivePrjId = selOpt?.getAttribute('data-drive-prj-id') || '';
        if (typeof window.__MAIO_APP__?.openOnlineDriveProject === 'function') {
          await window.__MAIO_APP__.openOnlineDriveProject(fileId, drivePrjId);
        }
      } else {
        this.activeFileHandle = null;
        this._lastKnownFileModified = 0;
        this.currentProjectId = val;
        await this.loadData();
        this.render();
        if (typeof window.__MAIO_APP__?.checkDriveProjectUpdates === 'function') {
          window.__MAIO_APP__.checkDriveProjectUpdates(val);
        }
      }
    });

    // Nút Quản lý dự án trên thanh dự án (mở popup tổng hợp)
    document.getElementById('btn-open-project-manager')?.addEventListener('click', () => {
      window.__MAIO_APP__?.openUnifiedProjectManagerModal?.();
    });

    // Nút Tạo dự án mới (nếu còn dùng ở khu vực khác)
    document.getElementById('btn-create-project')?.addEventListener('click', () => {
      this.openCreateProjectModal();
    });

    // Nút Chỉnh sửa thông tin dự án trên thanh dự án (luôn hiện ở cả 4 tab)
    document.getElementById('btn-top-edit-project')?.addEventListener('click', () => {
      const curPrj = this.projects.find((p) => p.id === this.currentProjectId);
      if (!curPrj) {
        this.showToast('Vui lòng chọn hoặc tạo dự án trước khi chỉnh sửa!', 'warning');
        return;
      }
      this.openEditProjectModal(curPrj);
    });

    // Nút Import .cpms (Dẫn file Local trực tiếp)
    document.getElementById('btn-import-project')?.addEventListener('click', () => {
      this.pickAndLoadLocalCPMSFile();
    });

    // Lắng nghe sự kiện chuyển nhanh đến Hợp đồng liên kết
    document.addEventListener('click', (e) => {
      const jumpBtn = e.target.closest('.btn-jump-linked-contract');
      if (jumpBtn) {
        e.preventDefault();
        e.stopPropagation();
        const targetId = jumpBtn.getAttribute('data-jump-id');
        this.jumpToContract(targetId);
      }
    });

    // Nút Mở thư mục chứa file CPMS đang liên kết
    document.getElementById('btn-open-cpms-folder')?.addEventListener('click', async () => {
      if (!this.activeFileHandle && this.currentProjectId) {
        const saved = await db.getProjectFileHandle(this.currentProjectId);
        if (saved) this.activeFileHandle = saved;
      }
      const curPrj = this.projects.find((p) => p.id === this.currentProjectId);
      const fullPath = curPrj?.source_full_path || '';

      if (fullPath) {
        await this.openLocalPath(fullPath, false, 'select');
        return;
      }

      if (this.activeFileHandle && 'showOpenFilePicker' in window) {
        try {
          const [picked] = await window.showOpenFilePicker({
            startIn: this.activeFileHandle,
            types: [
              {
                description: 'Tệp dữ liệu CPMS (*.cpms, *.xlsx, *.xlsb)',
                accept: {
                  'application/octet-stream': ['.cpms', '.xlsb'],
                  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
                },
              },
            ],
            multiple: false,
          });
          if (picked && picked.name !== this.activeFileHandle.name) {
            this.activeFileHandle = picked;
            const file = await picked.getFile();
            this._lastKnownFileModified = file.lastModified || Date.now();
            const result = await CPMSImporterExporter.importCPMSFile(file);
            result.projectData.data_origin = 'local';
            await db.put('projects', result.projectData);
            await db.saveProjectFileHandle(result.projectData.id, picked);
            this.currentProjectId = result.projectData.id;
            await this.loadData();
            this.render();
          }
          return;
        } catch (e) {
          if (e.name === 'AbortError') return;
        }
      }

      alert('Chưa có file CPMS Local nào đang được liên kết cho dự án này. Vui lòng bấm "Dẫn file Local từ máy tính" trước.');
    });

    // Nút Xuất CPMS (Lưu file .cpms vào thư mục đang được gắn link)
    document.getElementById('btn-export-cpms')?.addEventListener('click', async () => {
      const btn = document.getElementById('btn-export-cpms');
      const origText = btn ? btn.innerHTML : '';
      try {
        if (btn) {
          btn.disabled = true;
          btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i>';
        }

        if (!this.activeFileHandle && this.currentProjectId) {
          const saved = await db.getProjectFileHandle(this.currentProjectId);
          if (saved) this.activeFileHandle = saved;
        }

        const curPrj = this.projects.find((p) => p.id === this.currentProjectId);
        const now = new Date();
        const pad = (n) => String(n).padStart(2, '0');
        const ts = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
        const prjCode = String(curPrj?.code || this.currentProjectId || 'MAIO').replace(/[\/\\?%*:|"<>]/g, '_');
        const suggestedName = `${prjCode}_${ts}.cpms`;

        if ('showSaveFilePicker' in window) {
          try {
            const saveHandle = await window.showSaveFilePicker({
              suggestedName,
              startIn: this.activeFileHandle || 'documents',
              types: [
                {
                  description: 'Tệp dữ liệu CPMS (*.cpms)',
                  accept: { 'application/octet-stream': ['.cpms'] },
                },
              ],
            });
            const buffer = await CPMSImporterExporter.buildCPMSBinaryBuffer(this.currentProjectId);
            const writable = await saveHandle.createWritable();
            await writable.write(buffer);
            await writable.close();
            this.showLocalSaveStatus(`Đã xuất file "${saveHandle.name}" thành công!`);
            return;
          } catch (pickerErr) {
            if (pickerErr.name === 'AbortError') return;
            console.warn('Fallback sang tải xuống trình duyệt:', pickerErr);
          }
        }

        const exportedFile = await CPMSImporterExporter.exportToCPMSFormat(this.currentProjectId, 'cpms');
        this.showLocalSaveStatus(`Đã xuất file "${exportedFile}" thành công!`);
      } catch (err) {
        alert('Lỗi xuất file CPMS: ' + err.message);
      } finally {
        if (btn) {
          btn.disabled = false;
          btn.innerHTML = origText;
        }
      }
    });

    // Nút Xóa Dự án
    document.getElementById('btn-delete-project')?.addEventListener('click', () => {
      this.deleteCurrentProject();
    });

    // Nút Khởi tạo dự án & Dẫn file trong khung Empty State
    document.getElementById('btn-empty-create-proj')?.addEventListener('click', () => {
      this.openCreateProjectModal();
    });
    document.getElementById('btn-empty-pick-file')?.addEventListener('click', () => {
      this.pickAndLoadLocalCPMSFile();
    });
  }

  async deleteCurrentProject() {
    if (this.isDeletingProject) return;
    this.isDeletingProject = true;

    try {
      const curProject = this.projects.find((p) => p.id === this.currentProjectId) || { id: this.currentProjectId, name: this.currentProjectId };
      const prjName = curProject.name || curProject.id;

      const confirmed = await this.confirmAsync({
        title: 'Ngắt liên kết Local / Gỡ dự án khỏi MAIO',
        message: `Bạn có muốn ngắt liên kết file Local và gỡ dự án "${prjName}" (Mã: ${this.currentProjectId}) khỏi trình duyệt không?`,
        subMessage:
          'Thao tác này CHỈ gỡ dự án và liên kết file .cpms khỏi trình duyệt (để bạn chọn liên kết lại với file Local khác). File .cpms gốc trên máy tính và dữ liệu trên Google Drive vẫn được giữ nguyên!',
        confirmText: 'Ngắt link & Gỡ khỏi MAIO',
        cancelText: 'Hủy bỏ',
        confirmType: 'danger',
      });

      if (!confirmed) return;

      const deletedPrjId = this.currentProjectId;
      if (typeof db.deleteProjectCascade === 'function') {
        await db.deleteProjectCascade(deletedPrjId);
      } else {
        // Fallback an toàn nếu trình duyệt chưa reload module db.js
        await db.delete('projects', deletedPrjId);
        const allContracts = await db.getAll('contracts');
        for (const c of allContracts) {
          if (c.project_id === deletedPrjId) await db.delete('contracts', c.id);
        }
        const allPayments = await db.getAll('payments');
        for (const p of allPayments) {
          if (p.project_id === deletedPrjId) await db.delete('payments', p.id);
        }
        const allDocs = await db.getAll('documents');
        for (const d of allDocs) {
          if (d.project_id === deletedPrjId) await db.delete('documents', d.id);
        }
      }

      if (typeof db.deleteProjectFileHandle === 'function') {
        await db.deleteProjectFileHandle(deletedPrjId);
      }
      this.activeFileHandle = null;
      this._lastKnownFileModified = 0;

      // Cập nhật lại danh sách dự án
      this.projects = await db.getAll('projects');
      if (this.projects.length > 0) {
        this.currentProjectId = this.projects[0].id;
      } else {
        // Nếu không còn dự án nào, đặt rỗng hoàn toàn
        this.currentProjectId = null;
      }

      await this.loadData();
      this.render();
      this.updateEmptyStateUI();
      if (typeof window.__MAIO_APP__?.updateProjectSourceBadge === 'function') {
        window.__MAIO_APP__.updateProjectSourceBadge();
      }
      if (window.app) {
        await window.app.updateDashboardStats();
      }

      // Cập nhật lại số liệu Dashboard nếu đang mở
      const statContractsCount = document.getElementById('stat-contracts-count');
      const statPaymentsCount = document.getElementById('stat-payments-count');
      const statDocsCount = document.getElementById('stat-docs-count');
      const statContractsVal = document.getElementById('stat-contracts-val');
      if (statContractsCount) statContractsCount.textContent = this.contracts.length;
      if (statPaymentsCount) statPaymentsCount.textContent = this.payments.filter((p) => !p.is_header).length;
      if (statDocsCount) statDocsCount.textContent = this.documents.length;
      if (statContractsVal) statContractsVal.textContent = this.formatCurrency(0);

      alert(`Đã xóa thành công toàn bộ dữ liệu của dự án "${prjName}"!`);
    } catch (err) {
      alert('Lỗi khi xóa dự án: ' + err.message);
    } finally {
      this.isDeletingProject = false;
    }
  }

  /**
   * Cập nhật lại đường dẫn local cho toàn bộ hồ sơ của dự án khi đồng bộ từ Drive về thư mục máy tính mới
   */
  async updateDocumentLocalPaths(newBaseDir, projectId = null) {
    const prjId = projectId || this.currentProjectId;
    if (!prjId || !newBaseDir) return 0;

    const allDocs = await db.getAll('documents');
    const prjDocs = allDocs.filter((d) => d.project_id === prjId);
    let count = 0;

    const cleanBase = newBaseDir.replace(/\\/g, '/').replace(/\/+$/, '');

    for (const d of prjDocs) {
      const origLink = d.local_link || d.file_link || '';
      let fileName = '';
      if (origLink && !origLink.startsWith('http')) {
        const parts = origLink.replace(/\\/g, '/').split('/');
        fileName = parts[parts.length - 1];
      }
      if (!fileName) {
        fileName = `${d.doc_no || d.id || 'HoSo'}.pdf`;
      }

      // Phân nhóm thư mục con chuẩn CPMS
      let subFolder = 'Doc';
      const cat = (d.category || '').toLowerCase();
      if (cat.includes('hợp đồng') || cat.includes('phụ lục') || cat.includes('contract')) {
        subFolder = 'HopDong_PhuLuc';
      } else if (cat.includes('thanh toán') || cat.includes('nghiệm thu') || cat.includes('payment')) {
        subFolder = 'ThanhToan';
      }

      const newLocalPath = `${cleanBase}/01_QuanLy_DuAn/DuAn_${prjId}/${subFolder}/${fileName}`;
      d.local_link = newLocalPath;
      d.file_link = newLocalPath; // Cập nhật lại link chính trong file CPMS
      await db.put('documents', d);
      count++;
    }

    // Tự động ghi đè cập nhật vào file local nếu đang mở file handle
    if (this.activeFileHandle) {
      try {
        await this.saveDirectlyToLocalFile();
      } catch (e) {
        console.warn('Lỗi ghi đè file local khi cập nhật đường dẫn hồ sơ:', e);
      }
    }

    await this.loadData();
    this.render();
    return count;
  }

  formatCurrency(amount) {
    if (!amount && amount !== 0) return '0 ₫';
    return new Intl.NumberFormat('vi-VN', { style: 'currency', currency: 'VND' }).format(amount);
  }

  formatDate(val) {
    if (!val) return '—';
    let d = null;
    if (val instanceof Date) {
      d = val;
    } else if (typeof val === 'number') {
      const utcD = new Date(Math.round((val - 25569) * 86400 * 1000));
      if (!isNaN(utcD.getTime())) {
        d = new Date(utcD.getUTCFullYear(), utcD.getUTCMonth(), utcD.getUTCDate());
      }
    } else if (typeof val === 'string') {
      const trimmed = val.trim();
      // Nếu là định dạng DD/MM/YYYY hoặc D/M/YYYY
      const dmY = trimmed.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (dmY) {
        return `${String(dmY[1]).padStart(2, '0')}/${String(dmY[2]).padStart(2, '0')}/${dmY[3]}`;
      }
      // Nếu là định dạng YYYY-MM-DD
      if (/^\d{4}-\d{2}-\d{2}/.test(trimmed)) {
        const parts = trimmed.slice(0, 10).split('-');
        return `${parts[2]}/${parts[1]}/${parts[0]}`;
      }
      // Thử parse qua Date (như "Mon Aug 01 2022 00:00:00 GMT+0700 (Indochina Time)")
      const parsed = new Date(trimmed);
      if (!isNaN(parsed.getTime())) {
        d = parsed;
      }
    }

    if (d && !isNaN(d.getTime())) {
      const day = String(d.getDate()).padStart(2, '0');
      const month = String(d.getMonth() + 1).padStart(2, '0');
      const year = d.getFullYear();
      return `${day}/${month}/${year}`;
    }

    return String(val).split(' ')[0] || String(val);
  }

  formatDateForInput(val) {
    if (!val) return '';
    let d = null;
    if (val instanceof Date) {
      d = val;
    } else if (typeof val === 'number') {
      const utcD = new Date(Math.round((val - 25569) * 86400 * 1000));
      if (!isNaN(utcD.getTime())) {
        d = new Date(utcD.getUTCFullYear(), utcD.getUTCMonth(), utcD.getUTCDate());
      }
    } else if (typeof val === 'string') {
      const trimmed = val.trim();
      if (/^\d{4}-\d{2}-\d{2}/.test(trimmed)) {
        return trimmed.slice(0, 10);
      }
      const dmY = trimmed.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (dmY) {
        return `${dmY[3]}-${String(dmY[2]).padStart(2, '0')}-${String(dmY[1]).padStart(2, '0')}`;
      }
      const parsed = new Date(trimmed);
      if (!isNaN(parsed.getTime())) {
        d = parsed;
      }
    }

    if (d && !isNaN(d.getTime())) {
      const year = d.getFullYear();
      const month = String(d.getMonth() + 1).padStart(2, '0');
      const day = String(d.getDate()).padStart(2, '0');
      return `${year}-${month}-${day}`;
    }

    return '';
  }

  formatDnNo(no) {
    if (no === undefined || no === null || String(no).trim() === '') return '—';
    const s = String(no).trim();
    if (/^IPC[-_\s]*/i.test(s)) {
      return s.replace(/^IPC[-_\s]*/i, 'ĐN-');
    }
    if (/^(ĐN|DN)[-_\s]*/i.test(s)) {
      return s;
    }
    return `ĐN-${s}`;
  }

  isContractCanceled(c) {
    const s = String(c?.status || '').trim().toLowerCase();
    return s === 'cancel' || s === 'cancelled' || s === 'canceled' || s === 'hủy' || s === 'terminated';
  }

  isContractCompleted(c) {
    const s = String(c?.status || '').trim().toLowerCase();
    return s === 'completed' || s === 'closed' || s === 'done' || s === 'hoàn thành' || s === 'đã quyết toán';
  }

  isContractOrAncestorCanceled(c) {
    if (!c) return false;
    if (this.isContractCanceled(c)) return true;
    let cur = c;
    let guard = 0;
    while (cur && cur.parent_id && guard < 10) {
      const parent = this.contracts.find((item) => item.id === cur.parent_id);
      if (!parent) break;
      if (this.isContractCanceled(parent)) return true;
      cur = parent;
      guard++;
    }
    return false;
  }

  getContractStatusBadgeHtml(status, compact = false) {
    const raw = String(status || 'Active').trim();
    const s = raw.toLowerCase();
    const style = compact ? ' style="font-size: 0.66rem; padding: 1px 5px; margin-left: 5px;"' : '';
    if (s === 'cancel' || s === 'cancelled' || s === 'canceled' || s === 'hủy' || s === 'terminated') {
      return `<span class="badge badge-status-cancel"${style}><i class="fa-solid fa-ban"></i> ${raw}</span>`;
    }
    if (s === 'completed' || s === 'closed' || s === 'done' || s === 'hoàn thành' || s === 'đã quyết toán') {
      return `<span class="badge badge-status-completed"${style}><i class="fa-solid fa-circle-check"></i> ${raw}</span>`;
    }
    if (s === 'suspended' || s === 'pending' || s === 'tạm ngưng' || s === 'tạm dừng') {
      return `<span class="badge badge-warning"${style}>${raw}</span>`;
    }
    return `<span class="badge badge-success"${style}>${raw}</span>`;
  }

  isDocCanceledOrReturned(doc) {
    if (!doc) return false;
    const s = String(doc.status || '').trim().toLowerCase();
    return (
      s.startsWith('cancel') ||
      s === 'hủy' ||
      s === 'đã hủy' ||
      s === 'rejected' ||
      s === 'reject' ||
      s === 'từ chối' ||
      s === 'returned' ||
      s === 'return' ||
      s === 'trả lại' ||
      s === 'yêu cầu sửa'
    );
  }

  getDocumentStatusBadgeHtml(status) {
    const raw = String(status || 'Completed').trim();
    const s = raw.toLowerCase();
    if (s === 'completed' || s === 'hoàn thành' || s === 'closed' || s === 'done') {
      return `<span class="badge-doc-status badge-doc-completed" title="Hồ sơ đã hoàn thành"><i class="fa-solid fa-circle-check"></i> ${raw}</span>`;
    }
    if (s === 'accepted' || s === 'approved' || s === 'phê duyệt' || s === 'chấp thuận') {
      return `<span class="badge-doc-status badge-doc-approved" title="Hồ sơ đã phê duyệt"><i class="fa-solid fa-check-double"></i> ${raw}</span>`;
    }
    if (s.startsWith('cancel') || s === 'hủy' || s === 'đã hủy' || s === 'rejected' || s === 'từ chối') {
      return `<span class="badge-doc-status badge-doc-canceled" title="Hồ sơ bị hủy / Canceled"><i class="fa-solid fa-ban"></i> ${raw}</span>`;
    }
    if (s.startsWith('process') || s === 'đang xử lý' || s === 'in progress' || s === 'đang thực hiện') {
      return `<span class="badge-doc-status badge-doc-processing" title="Hồ sơ đang xử lý / Processing"><i class="fa-solid fa-rotate"></i> ${raw}</span>`;
    }
    if (s === 'returned' || s === 'trả lại' || s === 'yêu cầu sửa') {
      return `<span class="badge-doc-status badge-doc-returned" title="Hồ sơ bị trả lại"><i class="fa-solid fa-arrow-rotate-left"></i> ${raw}</span>`;
    }
    if (s === 'checking' || s === 'underreview' || s === 'đang kiểm tra' || s === 'kiểm tra' || s === 'rà soát') {
      return `<span class="badge-doc-status badge-doc-checking" title="Đang kiểm tra / Rà soát"><i class="fa-solid fa-magnifying-glass"></i> ${raw}</span>`;
    }
    if (s === 'pending' || s === 'chờ xử lý' || s === 'submitted' || s === 'đã nộp') {
      return `<span class="badge-doc-status badge-doc-pending" title="Chờ xử lý"><i class="fa-regular fa-clock"></i> ${raw}</span>`;
    }
    if (s === 'draft' || s === 'dự thảo') {
      return `<span class="badge-doc-status badge-doc-draft" title="Hồ sơ dự thảo"><i class="fa-regular fa-file-lines"></i> ${raw}</span>`;
    }
    return `<span class="badge-doc-status badge-doc-default"><i class="fa-solid fa-file"></i> ${raw}</span>`;
  }

  /**
   * Lấy badge phân loại hồ sơ có màu sắc riêng biệt cho từng loại (IPC, VO, CON, APP, TT, RFA...)
   */
  getDocumentCategoryBadgeHtml(category) {
    const raw = String(category || 'IPC').trim();
    const cat = raw.toUpperCase();

    // 1. IPC - Interim Payment Certificate
    if (cat.includes('IPC')) {
      return `<span class="badge-doc-type badge-type-ipc" title="Interim Payment Certificate - Hồ sơ thanh toán đợt">IPC</span>`;
    }
    // 2. VO - Variation Orders (Phát sinh / Thay đổi)
    if (cat.includes('VO') || cat.includes('PHÁT SINH') || cat.includes('VARIATION')) {
      return `<span class="badge-doc-type badge-type-vo" title="Variation Orders - Hồ sơ phát sinh / Bổ sung">VO</span>`;
    }
    // 3. CON / CONTRACT / HỢP ĐỒNG GỐC
    if (cat === 'CON' || cat.includes('CONTRACT') || cat.includes('HỢP ĐỒNG') || cat === 'HD') {
      return `<span class="badge-doc-type badge-type-con" title="Contract - Hợp đồng chính">CON</span>`;
    }
    // 4. APP / PHỤ LỤC / APPENDIX
    if (cat === 'APP' || cat.includes('PHỤ LỤC') || cat.includes('APPENDIX') || cat === 'PLHD' || cat === 'PL') {
      return `<span class="badge-doc-type badge-type-app" title="Appendix - Phụ lục hợp đồng">${raw}</span>`;
    }
    // 5. TT / THANH TOÁN KHỐI LƯỢNG / TẠM ỨNG
    if (cat === 'TT' || cat.includes('THANH TOÁN') || cat.includes('PAYMENT')) {
      return `<span class="badge-doc-type badge-type-tt" title="Thanh toán / Đề nghị thanh toán">${raw}</span>`;
    }
    // 6. RFA / RFI / ĐỆ TRÌNH DUYỆT
    if (cat.includes('RFA') || cat.includes('RFI') || cat.includes('TRÌNH') || cat.includes('SUBMIT')) {
      return `<span class="badge-doc-type badge-type-rfa" title="Request for Approval - Đệ trình phê duyệt">${raw}</span>`;
    }
    // 7. BB / BBNT / BIÊN BẢN NGHIỆM THU
    if (cat.includes('BB') || cat.includes('NGHIỆM THU') || cat.includes('ACCEPTANCE')) {
      return `<span class="badge-doc-type badge-type-bb" title="Biên bản nghiệm thu / Bàn giao">${raw}</span>`;
    }
    // 8. TK / BẢN VẼ / THIẾT KẾ
    if (cat.includes('TK') || cat.includes('DESIGN') || cat.includes('BẢN VẼ')) {
      return `<span class="badge-doc-type badge-type-tk" title="Hồ sơ thiết kế / Bản vẽ kỹ thuật">${raw}</span>`;
    }
    // 9. CV / CÔNG VĂN / THƯ TỪ
    if (cat === 'CV' || cat.includes('CÔNG VĂN') || cat.includes('LETTER') || cat.includes('OFFICIAL')) {
      return `<span class="badge-doc-type badge-type-cv" title="Công văn / Thư từ">${raw}</span>`;
    }
    // 10. NOTE / GHI CHÚ / MEMO
    if (cat === 'NOTE' || cat.includes('GHI CHÚ') || cat.includes('MEMO')) {
      return `<span class="badge-doc-type badge-type-note" title="Ghi chú / Thông báo nội bộ">${raw}</span>`;
    }
    // 11. CMT / Ý KIẾN / BÌNH LUẬN
    if (cat === 'CMT' || cat.includes('COMMENT') || cat.includes('Ý KIẾN')) {
      return `<span class="badge-doc-type badge-type-cmt" title="Ý kiến góp ý / Review comment">${raw}</span>`;
    }
    // 12. TRN / TRANSMITTAL / PHIẾU CHUYỂN
    if (cat === 'TRN' || cat.includes('TRANSMITTAL') || cat.includes('CHUYỂN')) {
      return `<span class="badge-doc-type badge-type-trn" title="Phiếu chuyển tài liệu / Transmittal">${raw}</span>`;
    }
    // 13. OTHER / Khác
    return `<span class="badge-doc-type badge-type-other" title="${raw}">${raw}</span>`;
  }

  getPaymentRate(p) {
    const r = parseFloat(p?.exchange_rate);
    return !isNaN(r) && r > 0 ? r : 1.0;
  }

  getPaymentVnd(p, field, fallbackField = null) {
    const rate = this.getPaymentRate(p);
    let raw = Number(p?.[field]);
    if (isNaN(raw)) raw = 0;
    if (raw === 0 && fallbackField) {
      const fb = Number(p?.[fallbackField]);
      if (!isNaN(fb)) raw = fb;
    }
    return Math.round(raw * rate);
  }

  formatMoneyPlain(val) {
    const num = Math.round(Number(val) || 0);
    return new Intl.NumberFormat('vi-VN').format(num);
  }

  parsePaymentDateObj(val) {
    if (!val) return null;
    if (val instanceof Date && !isNaN(val.getTime())) return val;
    if (typeof val === 'number' && val > 20000) {
      // Excel serial date -> chuyển sang Local Date đúng ngày
      const ms = Math.round((val - 25569) * 86400 * 1000);
      const utcD = new Date(ms);
      if (isNaN(utcD.getTime())) return null;
      return new Date(utcD.getUTCFullYear(), utcD.getUTCMonth(), utcD.getUTCDate());
    }
    const s = String(val).trim();
    if (!s) return null;
    // DD/MM/YYYY
    const mDmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
    if (mDmy) {
      const d = new Date(Number(mDmy[3]), Number(mDmy[2]) - 1, Number(mDmy[1]));
      return isNaN(d.getTime()) ? null : d;
    }
    // YYYY-MM-DD
    const mYmd = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (mYmd) {
      const d = new Date(Number(mYmd[1]), Number(mYmd[2]) - 1, Number(mYmd[3]));
      return isNaN(d.getTime()) ? null : d;
    }
    const d = new Date(s);
    return isNaN(d.getTime()) ? null : d;
  }

  matchesDnSearch(p, searchTerm) {
    if (!searchTerm) return true;
    const rawNo = String(p?.payment_no || '').trim().toLowerCase();
    const formattedNo = String(this.formatDnNo(p?.payment_no || '')).trim().toLowerCase();
    const normTerm = searchTerm.replace(/^đn[-\s]?|^dn[-\s]?/i, '').trim();
    if (!normTerm) return true;
    if (rawNo.includes(searchTerm) || formattedNo.includes(searchTerm)) return true;
    if (rawNo.includes(normTerm) || formattedNo.includes(normTerm)) return true;
    // Khớp theo giá trị số nếu cả 2 là số (vd gõ '5' khớp '05')
    if (/^\d+$/.test(normTerm) && /^\d+$/.test(rawNo)) {
      return Number(rawNo) === Number(normTerm);
    }
    return false;
  }

  formatNumberWithDots(val) {
    if (val === undefined || val === null || val === '') return '0';
    if (typeof val === 'number') {
      if (isNaN(val)) return '0';
      return new Intl.NumberFormat('vi-VN', { maximumFractionDigits: 2 }).format(val);
    }
    const str = String(val).trim();
    if (str === '-') return '-';
    const isNegative = str.startsWith('-');
    const unsigned = isNegative ? str.slice(1) : str;

    // Tách phần nguyên và phần thập phân (theo dấu phẩy ',' chuẩn vi-VN)
    const parts = unsigned.split(',');
    const intDigits = parts[0].replace(/\D/g, '');
    const decDigits = parts.length > 1 ? parts[1].replace(/\D/g, '').slice(0, 2) : null;

    if (!intDigits && !decDigits) return isNegative ? '-' : '0';

    let formattedInt = '0';
    if (intDigits) {
      try {
        formattedInt = new Intl.NumberFormat('vi-VN').format(BigInt(intDigits));
      } catch (e) {
        formattedInt = intDigits;
      }
    }
    const sign = isNegative && (formattedInt !== '0' || (decDigits && decDigits.length > 0)) ? '-' : '';
    return decDigits !== null ? `${sign}${formattedInt},${decDigits}` : `${sign}${formattedInt}`;
  }

  parseNumberFromDots(val) {
    if (!val && val !== 0) return 0;
    if (typeof val === 'number') return isNaN(val) ? 0 : val;
    const str = String(val).trim();
    if (!str || str === '-') return 0;
    const isNegative = str.startsWith('-');
    const unsigned = isNegative ? str.slice(1) : str;
    // Bỏ dấu chấm phân cách nghìn, đổi dấu phẩy thập phân sang dấu chấm JS
    const cleanStr = unsigned.replace(/\./g, '').replace(',', '.').replace(/[^\d.]/g, '');
    const num = parseFloat(cleanStr);
    if (isNaN(num)) return 0;
    return isNegative ? -num : num;
  }

  setupCurrencyInputListeners(container = document) {
    container.querySelectorAll('.currency-input').forEach((input) => {
      input.type = 'text';
      input.setAttribute('inputmode', 'decimal');

      if (input.value !== undefined && input.value !== '') {
        input.value = this.formatNumberWithDots(input.value);
      }

      input.addEventListener('input', () => {
        const cursorPosition = input.selectionStart || 0;
        const originalLength = input.value.length;
        const rawVal = input.value;
        const trimmed = rawVal.trim();

        if (!trimmed) {
          input.value = '';
          return;
        }
        if (trimmed === '-') {
          input.value = '-';
          return;
        }

        const isNegative = trimmed.startsWith('-');
        const unsigned = isNegative ? trimmed.slice(1) : trimmed;
        const hasComma = unsigned.includes(',');
        const parts = unsigned.split(',');
        const intDigits = parts[0].replace(/\D/g, '');
        const decDigits = hasComma ? parts[1].replace(/\D/g, '').slice(0, 2) : null;

        if (!intDigits && !hasComma) {
          input.value = isNegative ? '-' : '';
          return;
        }

        let formattedInt = '0';
        if (intDigits) {
          try {
            formattedInt = new Intl.NumberFormat('vi-VN').format(BigInt(intDigits));
          } catch (e) {
            formattedInt = intDigits;
          }
        }
        const sign = isNegative ? '-' : '';
        const formatted = hasComma ? `${sign}${formattedInt},${decDigits}` : `${sign}${formattedInt}`;
        input.value = formatted;

        const newLength = formatted.length;
        const newCursorPosition = Math.max(0, cursorPosition + (newLength - originalLength));
        try {
          input.setSelectionRange(newCursorPosition, newCursorPosition);
        } catch (err) {}
      });

      input.addEventListener('blur', () => {
        const v = input.value.trim();
        if (!v || v === '-' || v === '-,' || v === ',') {
          input.value = '0';
        } else {
          input.value = this.formatNumberWithDots(this.parseNumberFromDots(v));
        }
      });

      input.addEventListener('focus', () => {
        input.select();
      });
    });
  }

  getDrivePathForContract(contract) {
    const curPrjId = this.currentProjectId || 'CHC1';
    const isMain = !contract.parent_id;
    const parent = !isMain ? this.contracts.find((c) => c.id === contract.parent_id) : null;
    const cleanNo = (no) => String(no || '').replace(/[\/\\?%*:|"<>]/g, '_');

    const groupFolder = contract.group === 'A' ? '01_Nhom_A_ChuDauTu' : '02_Nhom_B_ThauPhu_NCC';

    if (contract.group === 'A') {
      if (isMain) {
        return `📁 MAIO_Data / 01_QuanLy_DuAn / DuAn_${curPrjId} / ${groupFolder} / ${cleanNo(contract.contract_no)} / HopDong_PhuLuc / HopDong_Goc /`;
      } else {
        const parentNo = parent ? cleanNo(parent.contract_no) : cleanNo(contract.parent_id);
        return `📁 MAIO_Data / 01_QuanLy_DuAn / DuAn_${curPrjId} / ${groupFolder} / ${parentNo} / HopDong_PhuLuc / PhuLuc_${cleanNo(contract.contract_no)} /`;
      }
    } else {
      // Nhóm B: Phân theo 8 nhóm (Construction, Procurement, Consultancy, Design, Equipment, Service, Maintenance, Rental)
      const validCategories = [
        'Construction', 'Procurement', 'Consultancy', 'Design',
        'Equipment', 'Service', 'Maintenance', 'Rental'
      ];
      let cat = contract.category || 'Construction';
      const matched = validCategories.find((c) => c.toLowerCase() === cat.toLowerCase());
      cat = matched || 'Construction';

      if (isMain) {
        const partnerName = cleanNo(contract.company_b || 'NCC');
        return `📁 MAIO_Data / 01_QuanLy_DuAn / DuAn_${curPrjId} / ${groupFolder} / ${cat} / ${cleanNo(contract.contract_no)}_${partnerName} / HopDong_PhuLuc / HopDong_Goc /`;
      } else {
        const rootMain = parent && parent.parent_id ? this.contracts.find((c) => c.id === parent.parent_id) || parent : parent;
        const parentNo = rootMain ? cleanNo(rootMain.contract_no) : cleanNo(contract.parent_id);
        return `📁 MAIO_Data / 01_QuanLy_DuAn / DuAn_${curPrjId} / ${groupFolder} / ${cat} / ${parentNo} / HopDong_PhuLuc / PhuLuc_${cleanNo(contract.contract_no)} /`;
      }
    }
  }

  /**
   * Xác định thư mục con chuẩn trên Google Drive cho một hồ sơ:
   * - HopDong_PL: Hợp đồng, Phụ lục (CON, APP, PL...)
   * - ThanhToan: Hồ sơ thanh toán, tạm ứng (IPC, TT, ADV, Dong tien...)
   * - HoSo: Các hồ sơ còn lại (VO, RFA, BB, TK, CV, NOTE, CMT, TRN, OTHER...)
   */
  getDriveSubfolderKeyForDoc(doc) {
    if (!doc) return 'HoSo';
    const cat = String(doc.category || '').trim().toUpperCase();
    const title = String(doc.title || doc.name || '').toLowerCase();
    const docNo = String(doc.doc_no || '').toUpperCase();
    const filePath = String(doc.local_link || doc.file_link || '').toLowerCase();

    const isIpcByText =
      /(^|[.\-_/\s])ipc([.\-_/\s]|$)/i.test(docNo) ||
      /(^|[.\-_/\s])ipc([.\-_/\s]|$)/i.test(filePath) ||
      title.includes('interim payment') ||
      title.includes('thanh toán') ||
      title.includes('tạm ứng') ||
      filePath.includes('thanh toan') ||
      filePath.includes('dong tien');

    if (['IPC', 'TT', 'ADV', 'PAY'].includes(cat) || isIpcByText) {
      return 'ThanhToan';
    }

    const hsclCats = [
      'SPT', 'ITP', 'MOM', 'LTR', 'CMT', 'SR', 'MOH',
      'RFA', 'SI', 'RFC', 'NCR', 'RFI', 'CAR', 'TRN',
      'AD', 'ABD', 'SD', 'VL', 'VLDV', 'NT', 'NTCV',
    ];
    if (doc.hscl_folder || hsclCats.includes(cat)) {
      return 'HSCL';
    }

    if (
      ['CON', 'APP', 'PL', 'HD', 'HĐ'].includes(cat) ||
      title.includes('hợp đồng') ||
      title.includes('phụ lục') ||
      title.includes('contract') ||
      title.includes('appendix')
    ) {
      return 'HopDong_PL';
    }

    return 'HoSo';
  }

  /**
   * Trả về mảng các thư mục con (tương đối bên trong DuAn_<MaDA>) theo cây 3 trụ cột chuẩn của MAIO:
   * - Nhóm A: 01_Nhom_A_ChuDauTu / {SoHieuHD} / {HopDong_PhuLuc/... | ThanhToan/[PhuLuc_{SoPL}/]{ThuMucIPC} | HoSo}
   * - Nhóm B: 02_Nhom_B_ThauPhu_NCC / {8 nhom CPMS} / {SoHieuHD}_{TenNhaThau} / {HopDong_PhuLuc/... | ThanhToan/[PhuLuc_{SoPL}/]{ThuMucIPC} | HoSo}
   * - Hồ sơ chưa gắn HĐ: 00_Chua_Gan_HopDong
   */
  getDrivePathSegmentsForDoc(doc) {
    if (!doc) return ['00_Chua_Gan_HopDong'];
    const rawCid = String(doc.contract_id || '').trim();
    if (!rawCid || rawCid.toUpperCase() === 'UNASSIGNED') {
      return ['00_Chua_Gan_HopDong'];
    }
    const cidLower = rawCid.toLowerCase();
    const allContracts = this.contracts || [];
    const contract =
      allContracts.find((c) => String(c.id || '').trim().toLowerCase() === cidLower) ||
      allContracts.find((c) => String(c.contract_no || '').trim().toLowerCase() === cidLower) ||
      allContracts.find((c) => String(c.display_no || '').trim().toLowerCase() === cidLower);
    if (!contract) return ['00_Chua_Gan_HopDong'];

    const cleanName = (str, maxLen = 70) => {
      const cleaned = String(str || '')
        .replace(/[\/\\?%*:|"<>]/g, '_')
        .replace(/\s+/g, ' ')
        .trim();
      return (cleaned.length > maxLen ? cleaned.slice(0, maxLen).trim() : cleaned) || 'Khong_Ten';
    };

    // Tìm Hợp đồng gốc (Root Level 0)
    let rootMain = contract;
    if (contract.parent_id) {
      const parent = allContracts.find((c) => c.id === contract.parent_id);
      if (parent) {
        if (parent.parent_id) {
          rootMain = allContracts.find((c) => c.id === parent.parent_id) || parent;
        } else {
          rootMain = parent;
        }
      }
    }

    const group = contract.group || rootMain.group || 'B';
    let baseSegments = [];

    if (group === 'A') {
      const mainNo = cleanName(rootMain.contract_no || rootMain.id, 60);
      baseSegments = ['01_Nhom_A_ChuDauTu', mainNo];
    } else {
      const validCategories = [
        'Construction', 'Procurement', 'Consultancy', 'Design',
        'Equipment', 'Service', 'Maintenance', 'Rental'
      ];
      const rawCat = contract.category || rootMain.category || 'Construction';
      const matchedCat = validCategories.find((c) => c.toLowerCase() === String(rawCat).toLowerCase()) || 'Construction';
      const mainNo = cleanName(rootMain.contract_no || rootMain.id, 35);
      const partner = cleanName(rootMain.company_b || 'NCC', 45);
      baseSegments = ['02_Nhom_B_ThauPhu_NCC', matchedCat, `${mainNo}_${partner}`];
    }

    const subKey = this.getDriveSubfolderKeyForDoc(doc);
    if (subKey === 'HopDong_PL') {
      if (!contract.parent_id) {
        return [...baseSegments, 'HopDong_PhuLuc', 'HopDong_Goc'];
      }
      const plNo = cleanName(contract.contract_no || contract.id, 45);
      return [...baseSegments, 'HopDong_PhuLuc', `PhuLuc_${plNo}`];
    }

    if (subKey === 'ThanhToan') {
      let plFolder = '';
      if (contract.parent_id) {
        plFolder = `PhuLuc_${cleanName(contract.contract_no || contract.id, 45)}`;
      } else {
        // Nếu gắn ở HĐ gốc nhưng tên/mã hồ sơ có chỉ rõ phụ lục con (vd: IPC-APP10, IPC-PKG03...)
        const haystack = `${doc.doc_no || ''} ${doc.local_link || ''} ${doc.title || ''}`
          .toUpperCase()
          .replace(/[^A-Z0-9]/g, '');
        const subContracts = allContracts.filter(
          (c) => c.parent_id && (c.parent_id === rootMain.id || allContracts.some((p) => p.id === c.parent_id && p.parent_id === rootMain.id))
        );
        const matchedSub = subContracts.find((sub) => {
          const token = String(sub.contract_no || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
          return token.length >= 3 && haystack.includes(token);
        });
        if (matchedSub) {
          plFolder = `PhuLuc_${cleanName(matchedSub.contract_no || matchedSub.id, 45)}`;
        }
      }

      const rawIpc =
        String(doc.doc_no || '').trim() ||
        String(doc.title || doc.name || doc.id || 'IPC').trim();
      const cleanedIpc = cleanName(rawIpc, 55);
      const ipcFolder = /ipc/i.test(cleanedIpc) ? cleanedIpc : `IPC_${cleanedIpc}`;

      return plFolder
        ? [...baseSegments, 'ThanhToan', plFolder, ipcFolder]
        : [...baseSegments, 'ThanhToan', ipcFolder];
    }

    if (subKey === 'HSCL') {
      const cat = String(doc.category || '').trim().toUpperCase();
      if (doc.hscl_folder) {
        return [...baseSegments, 'HSCL', ...String(doc.hscl_folder).split('/').filter(Boolean)];
      }
      if (['VL', 'VLDV'].includes(cat)) return [...baseSegments, 'HSCL', 'VatLieuDauVao'];
      if (['NT', 'NTCV'].includes(cat)) return [...baseSegments, 'HSCL', 'NghiemThuCongViec'];
      if (['SPT', 'ITP'].includes(cat)) return [...baseSegments, 'HSCL', 'Submission_Planning', cat];
      if (['MOM', 'LTR', 'CMT', 'SR', 'MOH'].includes(cat)) return [...baseSegments, 'HSCL', 'Correspondence', cat];
      if (['RFA', 'SI', 'RFC', 'NCR', 'RFI', 'CAR', 'TRN'].includes(cat)) return [...baseSegments, 'HSCL', 'Technical', cat];
      if (['AD', 'ABD', 'SD'].includes(cat)) return [...baseSegments, 'HSCL', 'Drawings', cat];
      return [...baseSegments, 'HSCL'];
    }

    return [...baseSegments, 'HoSo'];
  }

  getHsclSubfolderCatalog() {
    return [
      ['VatLieuDauVao'],
      ['NghiemThuCongViec'],
      ['Submission_Planning', 'SPT'],
      ['Submission_Planning', 'ITP'],
      ['Correspondence', 'MOM'],
      ['Correspondence', 'LTR'],
      ['Correspondence', 'CMT'],
      ['Correspondence', 'SR'],
      ['Correspondence', 'MOH'],
      ['Technical', 'RFA'],
      ['Technical', 'SI'],
      ['Technical', 'RFC'],
      ['Technical', 'NCR'],
      ['Technical', 'RFI'],
      ['Technical', 'CAR'],
      ['Technical', 'TRN'],
      ['Drawings', 'AD'],
      ['Drawings', 'ABD'],
      ['Drawings', 'SD'],
    ];
  }

  async ensureContractHsclDriveFolders(contract) {
    const gdriveSvc = window.__MAIO_GDRIVE_SERVICE__;
    if (!gdriveSvc || !gdriveSvc.isSignedIn()) {
      throw new Error('Vui lòng đăng nhập Google Drive trước khi tạo thư mục HSCL.');
    }
    const curPrjId = this.currentProjectId || 'CHC1';
    const safePrjId = String(curPrjId).replace(/[\/\\?%*:|"<>]/g, '_');
    const baseDocSegs = this.getDrivePathSegmentsForDoc({ contract_id: contract?.id, category: 'DOC' });
    const contractRootSegs = baseDocSegs.slice(0, -1); // bỏ 'HoSo'
    const prjSegs = ['01_QuanLy_DuAn', `DuAn_${safePrjId}`, ...contractRootSegs, 'HSCL'];
    const catalog = this.getHsclSubfolderCatalog();
    for (const subSegs of catalog) {
      await gdriveSvc.ensureFolderPath([...prjSegs, ...subSegs]);
    }
    return `MAIO_Data / ${prjSegs.join(' / ')}`;
  }

  async uploadCommentSheetToDrive({ contract, fileName, wordHtml, blob: customBlob, mimeType, category = 'CMT', hscl_folder = 'Correspondence/CMT' }) {
    const gdriveSvc = window.__MAIO_GDRIVE_SERVICE__;
    if (!gdriveSvc || !gdriveSvc.isSignedIn()) return { uploaded: false, reason: 'not_signed_in' };
    const curPrjId = this.currentProjectId || 'CHC1';
    const safePrjId = String(curPrjId).replace(/[\/\\?%*:|"<>]/g, '_');
    const segs = this.getDrivePathSegmentsForDoc({
      contract_id: contract?.id || 'UNASSIGNED',
      category,
      hscl_folder,
    });
    const folderId = await gdriveSvc.ensureFolderPath(['01_QuanLy_DuAn', `DuAn_${safePrjId}`, ...segs]);
    if (!folderId) return { uploaded: false, reason: 'no_folder' };
    const uploadMime = mimeType || customBlob?.type || 'application/msword';
    const blob = customBlob || new Blob(['\ufeff', wordHtml], { type: 'application/msword' });
    const uploadedFile = await gdriveSvc.uploadBinaryFile(fileName, blob, uploadMime, folderId);
    const webViewLink = uploadedFile?.id ? `https://drive.google.com/file/d/${uploadedFile.id}/view` : '';
    return {
      uploaded: true,
      fileId: uploadedFile?.id || '',
      webViewLink,
      drivePath: `MAIO_Data / 01_QuanLy_DuAn / DuAn_${safePrjId} / ${segs.join(' / ')} / ${fileName}`,
    };
  }

  getDriveDocPathForContract(contract) {
    const curPrjId = this.currentProjectId || 'CHC1';
    const safePrjId = String(curPrjId).replace(/[\/\\?%*:|"<>]/g, '_');
    if (!contract) {
      return `MAIO_Data / 01_QuanLy_DuAn / DuAn_${safePrjId} /`;
    }
    const segs = this.getDrivePathSegmentsForDoc({ contract_id: contract.id, category: 'DOC' });
    return `MAIO_Data / 01_QuanLy_DuAn / DuAn_${safePrjId} / ${segs.join(' / ')} /`;
  }

  renderProjectInfo() {
    const infoContainer = document.getElementById('project-info-bar');
    if (!infoContainer) return;

    if (!this.projects || this.projects.length === 0) {
      const topProjName = document.getElementById('top-project-name');
      const topProjLoc = document.getElementById('top-project-location');
      if (topProjName) topProjName.textContent = 'Chưa có dự án nào';
      if (topProjLoc) topProjLoc.textContent = '—';

      infoContainer.innerHTML = '';
      infoContainer.style.display = 'none';
      return;
    }

    infoContainer.style.display = '';

    const curPrj = this.projects.find((p) => p.id === this.currentProjectId) || this.projects[0];
    if (!curPrj) return;

    // Địa điểm đọc chính xác từ dữ liệu dự án trong file CPMS (thuộc tính location)
    const location = curPrj.location && String(curPrj.location).trim() ? String(curPrj.location).trim() : '—';
    const sampleContract = this.contracts[0] || {};
    const clientName = curPrj.client || sampleContract.company_a || 'Chủ đầu tư';

    // 1. Cập nhật thông tin cơ bản trên Top Banner (Vùng hiển thị cơ bản phía trên)
    const projectSelector = document.getElementById('project-selector');
    if (projectSelector && projectSelector.value !== curPrj.id) {
      projectSelector.value = curPrj.id;
    }
    const topProjName = document.getElementById('top-project-name');
    const topProjLoc = document.getElementById('top-project-location');
    if (topProjName) topProjName.textContent = curPrj.name || curPrj.id;
    if (topProjLoc) topProjLoc.textContent = location;

    if (typeof window.__MAIO_APP__?.updateProjectSourceBadge === 'function') {
      window.__MAIO_APP__.updateProjectSourceBadge();
    }

    // Cập nhật text trong dropdown dự án nếu cần
    const selOpt = document.querySelector(`#project-selector option[value="${curPrj.id}"]`);
    if (selOpt) {
      selOpt.textContent = this.formatProjectOptionLabel(curPrj);
    }

    // 2. Thống kê chi tiết Hợp đồng & Phụ lục nhóm A (loại trừ hợp đồng Cancel)
    const mainA = this.contracts.filter((c) => !c.parent_id && c.group === 'A' && !this.isContractCanceled(c));
    const appA = this.contracts.filter((c) => c.parent_id && c.group === 'A' && !this.isContractOrAncestorCanceled(c));
    let totalSignedA = 0;
    let totalPaidA = 0;
    mainA.forEach((c) => {
      const st = this.calculateTotals(c);
      totalSignedA += st.totalSigned;
      totalPaidA += st.totalPaid;
    });

    // 3. Thống kê chi tiết Hợp đồng & Phụ lục nhóm B (loại trừ hợp đồng Cancel)
    const mainB = this.contracts.filter((c) => !c.parent_id && c.group === 'B' && !this.isContractCanceled(c));
    const appB = this.contracts.filter((c) => c.parent_id && c.group === 'B' && !this.isContractOrAncestorCanceled(c));
    let totalSignedB = 0;
    let totalPaidB = 0;
    mainB.forEach((c) => {
      const st = this.calculateTotals(c);
      totalSignedB += st.totalSigned;
      totalPaidB += st.totalPaid;
    });

    const activeFileName = this.activeFileHandle?.name || curPrj.source_filename || null;

    // 4. Render thanh Project Info Bar chi tiết bên dưới
    infoContainer.innerHTML = `
      <div class="project-info-meta">
        <span class="proj-meta-item">
          <i class="fa-solid fa-hashtag" style="color: var(--primary);"></i> Mã DA: <strong>${curPrj.code || curPrj.id}</strong>
        </span>
        <span class="proj-meta-divider">|</span>
        <span class="proj-meta-item">
          <i class="fa-solid fa-file-contract" style="color: #2563eb;"></i> HĐ với A: <strong>${mainA.length} Hợp đồng${appA.length > 0 ? ` (${appA.length} PL)` : ''}</strong> — <span style="color: var(--primary); font-weight: 700;">${this.formatCurrency(totalSignedA)}</span>
        </span>
        <span class="proj-meta-divider">|</span>
        <span class="proj-meta-item">
          <i class="fa-solid fa-handshake" style="color: #6366f1;"></i> HĐ với B: <strong>${mainB.length} Hợp đồng${appB.length > 0 ? ` (${appB.length} PL)` : ''}</strong> — <span style="color: #4f46e5; font-weight: 700;">${this.formatCurrency(totalSignedB)}</span>
        </span>
        <span class="proj-meta-divider">|</span>
        <span class="proj-meta-item">
          <i class="fa-solid fa-circle-down" style="color: #10b981;"></i> Bên A giải ngân: <strong style="color: var(--success);">${this.formatCurrency(totalPaidA)}</strong>
        </span>
        <span class="proj-meta-divider">|</span>
        <span class="proj-meta-item">
          <i class="fa-solid fa-circle-up" style="color: #06b6d4;"></i> Giải ngân cho bên B: <strong style="color: #0891b2;">${this.formatCurrency(totalPaidB)}</strong>
        </span>
        <span class="proj-meta-divider">|</span>
        <span class="proj-meta-item" title="${this.activeFileHandle ? `File máy tính: ${this.activeFileHandle.name} (Tự động lưu khi sửa đổi)` : (activeFileName ? `File data local: ${activeFileName}` : 'Chưa liên kết file data CPMS local')}">
          <i class="fa-solid fa-laptop-file" style="color: #6366f1;"></i> File Data Local: <strong style="color: ${this.activeFileHandle ? '#10b981' : (activeFileName ? 'var(--primary)' : 'var(--text-muted)')};">${activeFileName || 'Chưa liên kết'}</strong>
          ${this.activeFileHandle ? '<span class="badge badge-success" style="font-size: 0.68rem; margin-left: 4px; padding: 1px 5px;"><i class="fa-solid fa-bolt"></i> Tự động lưu</span>' : ''}
        </span>
      </div>
      <div style="flex-shrink: 0; margin-left: auto; display: flex; gap: 6px;">
        ${this.activeFileHandle ? `
          <button id="btn-manual-sync-file" class="button button-outline" style="font-size: 0.75rem; padding: 4px 10px; height: 28px; color: #0284c7; border-color: #bae6fd;" title="Ghi đè thủ công ngay vào file máy tính">
            <i class="fa-solid fa-floppy-disk"></i> Lưu file
          </button>
        ` : ''}
        <button id="btn-edit-project-info" class="button button-outline" style="font-size: 0.75rem; padding: 4px 10px; height: 28px;" title="Chỉnh sửa thông tin dự án">
          <i class="fa-solid fa-pen-to-square"></i> Sửa thông tin
        </button>
      </div>
    `;

    document.getElementById('btn-manual-sync-file')?.addEventListener('click', () => {
      this.syncToLocalFile(true);
    });

    document.getElementById('btn-edit-project-info')?.addEventListener('click', () => {
      this.openEditProjectModal(curPrj);
    });

    this.renderOverviewPaymentDashboards();
  }

  /**
   * Nhận diện đợt Tạm ứng / Chưa nghiệm thu KL chuẩn CPMS Plus:
   * Mọi đợt đã chi/thu (paid_amount != 0) nhưng chưa có khối lượng nghiệm thu (accepted_vol == 0)
   */
  isAdvancePayment(p) {
    if (!p) return false;
    const accVol = Math.abs(Number(p.accepted_vol) || 0);
    return accVol === 0;
  }

  /**
   * Tính toán các chỉ số Dashboard thanh toán cho một tập hợp đồng (tự tránh cộng trùng cha-con)
   */
  computePaymentDashboardMetrics(contractsList = []) {
    const validList = (contractsList || []).filter((c) => c && !this.isContractOrAncestorCanceled(c));
    const idSet = new Set(validList.map((c) => c.id));
    const rootList = validList.filter((c) => !c.parent_id || !idSet.has(c.parent_id));

    let totalSigned = 0;
    let totalAccepted = 0;
    let totalRequested = 0;
    let totalPaid = 0;
    let totalAdvance = 0;
    let ipcCount = 0;

    rootList.forEach((c) => {
      const st = this.calculateTotals(c);
      totalSigned += st.totalSigned;
      totalAccepted += st.totalAccepted;
      totalRequested += st.totalRequested;
      totalPaid += st.totalPaid;
      ipcCount += st.ipcCount;

      const familyIdSet = new Set(
        this.getAllDescendantIds(c.id).filter((fid) => {
          const fc = this.contracts.find((x) => x.id === fid);
          return !fc || !this.isContractOrAncestorCanceled(fc);
        })
      );
      this.payments.forEach((p) => {
        if (!p.is_header && familyIdSet.has(p.contract_id) && this.isAdvancePayment(p)) {
          totalAdvance += this.getPaymentVnd(p, 'paid_amount');
        }
      });
    });

    const baseTarget = totalSigned > 0
      ? totalSigned
      : (totalAccepted > 0 ? totalAccepted : (totalPaid > 0 ? totalPaid : 0));
    const paidVolume = Math.max(0, totalPaid - totalAdvance);
    const remaining = totalRequested - totalPaid;

    const calcRate = (val) => (baseTarget > 0 ? Math.min(100, Math.round((val / baseTarget) * 1000) / 10) : 0);
    return {
      count: validList.length,
      rootCount: rootList.length,
      ipcCount,
      totalSigned,
      baseTarget,
      totalAdvance,
      paidVolume,
      totalAccepted,
      totalRequested,
      totalPaid,
      remaining,
      advanceRate: calcRate(totalAdvance),
      payVolumeRate: calcRate(paidVolume),
      paidRate: calcRate(totalPaid),
      acceptedRate: calcRate(totalAccepted),
      remainingRate: baseTarget > 0 ? Math.max(0, Math.round((remaining / baseTarget) * 1000) / 10) : 0,
    };
  }

  /**
   * Render 1 thẻ Dashboard tiến độ thanh toán (dùng chung cho All A, All B và các hợp đồng lọc được)
   */
  renderPaymentDashboardCardHtml({ title, badgeHtml = '', metrics, borderLeftColor = '#3b82f6' }) {
    const m = metrics;
    return `
      <div class="card" style="margin-bottom: 0; border-left: 4px solid ${borderLeftColor}; padding: 14px 16px;">
        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px; flex-wrap: wrap; gap: 8px;">
          <div style="display: flex; align-items: center; gap: 8px; flex-wrap: wrap;">
            ${badgeHtml}
            <h3 class="card-title" style="margin-bottom: 0; font-size: 0.94rem;">${title}</h3>
          </div>
          <div style="font-size: 0.78rem; display: flex; gap: 10px; align-items: center; flex-wrap: wrap;">
            <span>Tạm ứng: <strong style="color: #d97706;">${m.advanceRate}%</strong></span>
            <span>TT KL: <strong style="color: #059669;">${m.payVolumeRate}%</strong></span>
            <span>Giải ngân: <strong style="color: #2563eb; font-size: 0.92rem;">${m.paidRate}%</strong></span>
            <span>Nghiệm thu: <strong style="color: #ea580c;">${m.acceptedRate}%</strong></span>
          </div>
        </div>

        <div class="dashboard-progress-container" style="margin: 26px 0 16px 0;">
          <div class="dashboard-progress-track">
            ${m.advanceRate > 0 ? `
              <div class="dashboard-progress-advance" style="width: ${m.advanceRate}%;" title="Đã tạm ứng: ${this.formatCurrency(m.totalAdvance)} (${m.advanceRate}%)">
                ${m.advanceRate >= 10 ? `<span class="progress-bar-label">Tạm ứng ${m.advanceRate}%</span>` : ''}
              </div>
            ` : ''}
            ${m.payVolumeRate > 0 ? `
              <div class="dashboard-progress-volume" style="width: ${m.payVolumeRate}%; ${m.advanceRate === 0 ? 'border-radius: 9999px 0 0 9999px;' : ''}" title="Thanh toán khối lượng: ${this.formatCurrency(m.paidVolume)} (${m.payVolumeRate}%)">
                ${m.payVolumeRate >= 10 ? `<span class="progress-bar-label">TT KL ${m.payVolumeRate}%</span>` : ''}
              </div>
            ` : ''}
            <div class="dashboard-progress-marker-accepted" style="left: ${Math.min(100, m.acceptedRate)}%;" title="Mốc nghiệm thu: ${this.formatCurrency(m.totalAccepted)} (${m.acceptedRate}%)">
              <div class="dashboard-marker-pin">
                <i class="fa-solid fa-location-pin"></i> NT: ${m.acceptedRate}%
              </div>
            </div>
          </div>
        </div>

        <div class="dashboard-kpi-grid-6">
          <div class="stat-box" style="padding: 8px 10px; background: #f8fafc; border: 1px solid #e2e8f0; min-width: 0;">
            <div class="stat-label" style="font-size: 0.7rem;"><i class="fa-solid fa-file-contract"></i> Giá trị HĐ / Ký kết</div>
            <div class="dashboard-kpi-val" style="color: #1e293b;">${this.formatCurrency(m.baseTarget)}</div>
          </div>
          <div class="stat-box" style="padding: 8px 10px; background: #fffbeb; border: 1px solid #fde68a; min-width: 0;">
            <div class="stat-label" style="font-size: 0.7rem; color: #b45309;"><i class="fa-solid fa-coins"></i> Giá trị Tạm ứng</div>
            <div class="dashboard-kpi-val" style="color: #d97706;">${this.formatCurrency(m.totalAdvance)}</div>
            <div class="stat-note" style="font-size: 0.72rem; font-weight: 700; color: #b45309;">${m.advanceRate}%</div>
          </div>
          <div class="stat-box" style="padding: 8px 10px; background: #f0fdf4; border: 1px solid #bbf7d0; min-width: 0;">
            <div class="stat-label" style="font-size: 0.7rem; color: #166534;"><i class="fa-solid fa-file-invoice-dollar"></i> Thanh toán KL</div>
            <div class="dashboard-kpi-val" style="color: #15803d;">${this.formatCurrency(m.paidVolume)}</div>
            <div class="stat-note" style="font-size: 0.72rem; font-weight: 700; color: #166534;">${m.payVolumeRate}%</div>
          </div>
          <div class="stat-box" style="padding: 8px 10px; background: #fff7ed; border: 1px solid #fed7aa; min-width: 0;">
            <div class="stat-label" style="font-size: 0.7rem; color: #c2410c;"><i class="fa-solid fa-clipboard-check"></i> Tổng Nghiệm thu</div>
            <div class="dashboard-kpi-val" style="color: #ea580c;">${this.formatCurrency(m.totalAccepted)}</div>
            <div class="stat-note" style="font-size: 0.72rem; font-weight: 700; color: #c2410c;">${m.acceptedRate}%</div>
          </div>
          <div class="stat-box" style="padding: 8px 10px; background: #eff6ff; border: 1px solid #bfdbfe; min-width: 0;">
            <div class="stat-label" style="font-size: 0.7rem; color: #1e40af;"><i class="fa-solid fa-money-bill-transfer"></i> Tổng Đã giải ngân</div>
            <div class="dashboard-kpi-val" style="color: #2563eb;">${this.formatCurrency(m.totalPaid)}</div>
            <div class="stat-note" style="font-size: 0.72rem; font-weight: 700; color: #1e40af;">${m.paidRate}%</div>
          </div>
          <div class="stat-box" style="padding: 8px 10px; background: ${m.remaining > 0 ? '#fef2f2' : '#f8fafc'}; border: 1px solid ${m.remaining > 0 ? '#fecaca' : '#e2e8f0'}; min-width: 0;">
            <div class="stat-label" style="font-size: 0.7rem; color: ${m.remaining > 0 ? '#b91c1c' : '#64748b'};"><i class="fa-solid fa-clock-rotate-left"></i> Công nợ tồn / Còn lại</div>
            <div class="dashboard-kpi-val" style="color: ${m.remaining > 0 ? 'var(--danger)' : '#64748b'};">${this.formatCurrency(m.remaining)}</div>
            <div class="stat-note" style="font-size: 0.72rem; font-weight: 700; color: ${m.remaining > 0 ? '#b91c1c' : '#64748b'};">${m.remainingRate}%</div>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * Render Dashboard thanh toán mặc định cho All A và All B trên Tab Tổng quan
   */
  renderOverviewPaymentDashboards() {
    const container = document.getElementById('overview-ab-payment-dashboard');
    if (!container) return;

    const mainA = (this.contracts || []).filter((c) => !c.parent_id && c.group === 'A' && !this.isContractCanceled(c));
    const mainB = (this.contracts || []).filter((c) => !c.parent_id && c.group === 'B' && !this.isContractCanceled(c));

    const metricsA = this.computePaymentDashboardMetrics(mainA);
    const metricsB = this.computePaymentDashboardMetrics(mainB);

    container.innerHTML = [
      this.renderPaymentDashboardCardHtml({
        title: `Dashboard Thanh toán — All A (${mainA.length} HĐ)`,
        badgeHtml: `<span class="badge badge-primary"><i class="fa-solid fa-landmark"></i> ALL A</span>`,
        metrics: metricsA,
        borderLeftColor: '#2563eb',
      }),
      this.renderPaymentDashboardCardHtml({
        title: `Dashboard Thanh toán — All B (${mainB.length} HĐ)`,
        badgeHtml: `<span class="badge badge-warning"><i class="fa-solid fa-handshake"></i> ALL B</span>`,
        metrics: metricsB,
        borderLeftColor: '#d97706',
      }),
    ].join('');
  }

  openEditProjectModal(project) {
    let modal = document.getElementById('project-edit-modal');
    if (!modal) {
      modal = document.createElement('div');
      modal.id = 'project-edit-modal';
      modal.className = 'modal-overlay';
      document.body.appendChild(modal);
    }

    modal.innerHTML = `
      <div class="modal-container" style="max-width: 520px;">
        <div class="modal-header">
          <h2 style="font-size: 1.15rem; font-weight: 700;">
            <i class="fa-solid fa-pen-to-square" style="color: var(--primary);"></i> Chỉnh sửa thông tin dự án
          </h2>
          <button id="btn-close-edit-prj" class="button button-outline" style="padding: 4px 10px;"><i class="fa-solid fa-xmark"></i></button>
        </div>
        <div class="modal-body" style="padding: 16px 20px;">
          <form id="form-edit-project">
            <div class="form-group" style="margin-bottom: 12px;">
              <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Mã dự án (PROJ) <span style="color: var(--danger);">*</span></label>
              <input type="text" class="form-control" name="project_code" value="${project.code || project.id}" required style="font-weight: 600; text-transform: uppercase;">
              <div style="font-size: 0.72rem; color: var(--text-muted); margin-top: 3px;">Lưu vào trường <code>PROJ</code> trong sheet <code>PROJECT_SETTINGS</code> của file <code>.cpms</code> local (ID nội bộ: <code>${project.id}</code>).</div>
            </div>
            <div class="form-group" style="margin-bottom: 12px;">
              <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Tên dự án <span style="color: var(--danger);">*</span></label>
              <input type="text" class="form-control" name="project_name" value="${project.name || project.id}" required>
            </div>
            <div class="form-group" style="margin-bottom: 12px;">
              <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Chủ đầu tư (Bên A)</label>
              <input type="text" class="form-control" name="client" value="${project.client || ''}">
            </div>
            <div class="form-group" style="margin-bottom: 12px;">
              <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Địa điểm xây dựng / Địa chỉ</label>
              <input type="text" class="form-control" name="location" value="${project.location || ''}">
            </div>
            <div class="form-group" style="margin-bottom: 16px;">
              <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Tổng thầu / Đơn vị thực hiện (Bên B)</label>
              <input type="text" class="form-control" name="contractor" value="${project.contractor || ''}">
            </div>
            <div style="display: flex; justify-content: flex-end; gap: 8px;">
              <button type="button" id="btn-cancel-edit-prj" class="button button-outline">Hủy</button>
              <button type="submit" class="button button-primary"><i class="fa-solid fa-check"></i> Lưu thay đổi</button>
            </div>
          </form>
        </div>
      </div>
    `;

    const closeModal = () => modal.remove();
    modal.querySelector('#btn-close-edit-prj').onclick = closeModal;
    modal.querySelector('#btn-cancel-edit-prj').onclick = closeModal;

    modal.querySelector('#form-edit-project').onsubmit = async (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const rawNewCode = String(fd.get('project_code') || project.code || project.id).trim().toUpperCase().replace(/[^A-Z0-9_-]/g, '_');
      const newCode = rawNewCode || project.code || project.id;

      const wasOnlineLinked = Boolean(
        project.drive_synced ||
        project.data_origin === 'online' ||
        (window.__MAIO_APP__?.onlineDriveProjects || []).some((o) => o.projectId === project.id)
      );

      const updatedPrj = {
        ...project,
        code: newCode,
        name: fd.get('project_name').trim(),
        client: fd.get('client').trim(),
        location: fd.get('location').trim(),
        contractor: fd.get('contractor').trim(),
        ...(wasOnlineLinked ? { drive_synced: true } : {}),
        updated_at: new Date().toISOString(),
      };

      await db.put('projects', updatedPrj);
      await this.loadData();
      closeModal();
      this.render();
      if (typeof window.__MAIO_APP__?.updateDashboardStats === 'function') {
        await window.__MAIO_APP__.updateDashboardStats();
      }
      await this.syncToLocalFile(true);
      this.showToast('Đã cập nhật thông tin dự án và đồng bộ!', 'success');
    };
  }

  openCloneProjectModal() {
    const curProject = this.projects.find((p) => p.id === this.currentProjectId) || {
      id: this.currentProjectId,
      name: this.currentProjectId,
    };

    let modal = document.getElementById('project-clone-modal');
    if (!modal) {
      modal = document.createElement('div');
      modal.id = 'project-clone-modal';
      modal.className = 'modal-overlay';
      document.body.appendChild(modal);
    }

    const defaultNewId = `${curProject.id}_COPY`;
    const defaultNewName = `${curProject.name || curProject.id} (Bản sao)`;

    const totalContracts = this.contracts.length;
    const totalPayments = this.payments.length;
    const totalDocs = this.documents.length;

    modal.innerHTML = `
      <div class="modal-container" style="max-width: 540px;">
        <div class="modal-header">
          <h2 style="font-size: 1.15rem; font-weight: 700;">
            <i class="fa-solid fa-copy" style="color: #6366f1;"></i> Sao chép (Clone) Dự án
          </h2>
          <button id="btn-close-clone-prj" class="button button-outline" style="padding: 4px 10px;"><i class="fa-solid fa-xmark"></i></button>
        </div>
        <div class="modal-body" style="padding: 16px 20px;">
          <div style="background: #f8fafc; border: 1px solid var(--border-color); border-radius: var(--radius-sm); padding: 10px 14px; margin-bottom: 14px; font-size: 0.8rem;">
            <div><strong>Dự án nguồn:</strong> ${curProject.name || curProject.id} (Mã: <code>${curProject.id}</code>)</div>
            <div style="color: var(--text-muted); margin-top: 4px;">
              Quy mô dữ liệu: <strong>${totalContracts}</strong> Hợp đồng/Phụ lục | <strong>${totalPayments}</strong> Đợt thanh toán | <strong>${totalDocs}</strong> Hồ sơ
            </div>
          </div>

          <form id="form-clone-project">
            <div class="form-group" style="margin-bottom: 12px;">
              <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Mã dự án mới <span style="color: var(--danger);">*</span></label>
              <input type="text" class="form-control" name="new_project_id" value="${defaultNewId}" required placeholder="Ví dụ: PRJ_2026_01">
              <small style="color: var(--text-muted); font-size: 0.75rem;">Mã dự án viết liền, không dấu, không trùng lặp.</small>
            </div>
            <div class="form-group" style="margin-bottom: 12px;">
              <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Tên dự án mới <span style="color: var(--danger);">*</span></label>
              <input type="text" class="form-control" name="new_project_name" value="${defaultNewName}" required>
            </div>
            <div class="form-group" style="margin-bottom: 12px;">
              <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Chủ đầu tư</label>
              <input type="text" class="form-control" name="client" value="${curProject.client || ''}">
            </div>
            <div class="form-group" style="margin-bottom: 14px;">
              <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Địa điểm</label>
              <input type="text" class="form-control" name="location" value="${curProject.location || ''}">
            </div>

            <div style="background: #eff6ff; border: 1px solid #bfdbfe; border-radius: var(--radius-sm); padding: 10px 12px; margin-bottom: 16px;">
              <div style="font-weight: 600; font-size: 0.8rem; margin-bottom: 6px; color: #1e40af;">Tùy chọn sao chép dữ liệu:</div>
              <label style="display: flex; align-items: center; gap: 8px; font-size: 0.8rem; margin-bottom: 4px; cursor: pointer;">
                <input type="checkbox" name="copy_contracts" checked disabled>
                <span>Sao chép toàn bộ danh mục Hợp đồng & Phụ lục con (${totalContracts} bản ghi)</span>
              </label>
              <label style="display: flex; align-items: center; gap: 8px; font-size: 0.8rem; margin-bottom: 4px; cursor: pointer;">
                <input type="checkbox" name="copy_payments" checked>
                <span>Sao chép toàn bộ Sổ theo dõi thanh toán IPC (${totalPayments} đợt)</span>
              </label>
              <label style="display: flex; align-items: center; gap: 8px; font-size: 0.8rem; cursor: pointer;">
                <input type="checkbox" name="copy_docs" checked>
                <span>Sao chép toàn bộ Hồ sơ & Công văn (${totalDocs} tài liệu)</span>
              </label>
            </div>

            <div style="display: flex; justify-content: flex-end; gap: 8px;">
              <button type="button" id="btn-cancel-clone-prj" class="button button-outline">Hủy</button>
              <button type="submit" class="button button-primary" style="background: #6366f1; border-color: #6366f1;">
                <i class="fa-solid fa-copy"></i> Tiến hành Sao chép
              </button>
            </div>
          </form>
        </div>
      </div>
    `;

    const closeModal = () => modal.remove();
    modal.querySelector('#btn-close-clone-prj').onclick = closeModal;
    modal.querySelector('#btn-cancel-clone-prj').onclick = closeModal;

    modal.querySelector('#form-clone-project').onsubmit = async (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const newId = fd.get('new_project_id').trim();
      const newName = fd.get('new_project_name').trim();
      const client = fd.get('client').trim();
      const location = fd.get('location').trim();
      const copyPayments = fd.get('copy_payments') === 'on';
      const copyDocs = fd.get('copy_docs') === 'on';

      if (!newId || !newName) {
        alert('Vui lòng nhập đầy đủ Mã dự án và Tên dự án mới!');
        return;
      }

      if (this.projects.some((p) => p.id === newId)) {
        alert(`Mã dự án "${newId}" đã tồn tại. Vui lòng chọn một mã khác!`);
        return;
      }

      try {
        const newProject = {
          id: newId,
          code: newId,
          name: newName,
          client: client || curProject.client || '',
          location: location || curProject.location || '',
          contractor: curProject.contractor || '',
          created_at: new Date().toISOString(),
          cloned_from: curProject.id,
        };
        await db.put('projects', newProject);

        const contractIdMap = {};
        for (const c of this.contracts) {
          const newCId = `${newId}__${c.id}`;
          contractIdMap[c.id] = newCId;
        }

        for (const c of this.contracts) {
          const clonedC = {
            ...c,
            id: contractIdMap[c.id],
            project_id: newId,
            parent_id: c.parent_id ? (contractIdMap[c.parent_id] || c.parent_id) : null,
          };
          await db.put('contracts', clonedC);
        }

        if (copyPayments) {
          for (const p of this.payments) {
            const clonedP = {
              ...p,
              id: `${newId}__${p.id}`,
              project_id: newId,
              contract_id: contractIdMap[p.contract_id] || p.contract_id,
            };
            await db.put('payments', clonedP);
          }
        }

        if (copyDocs) {
          for (const d of this.documents) {
            const clonedD = {
              ...d,
              id: `${newId}__${d.id}`,
              project_id: newId,
              contract_id: contractIdMap[d.contract_id] || d.contract_id,
            };
            await db.put('documents', clonedD);
          }
        }

        closeModal();
        this.currentProjectId = newId;
        await this.loadData();
        this.render();

        alert(`🎉 Sao chép dự án thành công!\n\nĐã tạo dự án mới: "${newName}" (Mã: ${newId}).`);
      } catch (err) {
        alert('Lỗi sao chép dự án: ' + err.message);
      }
    };
  }

  openMoveContractModal(contractId) {
    const sourceContract = this.contracts.find((c) => c.id === contractId);
    if (!sourceContract) return;
    if (sourceContract.is_cpb || sourceContract.contract_type === 'CPB') {
      this.showToast('Không áp dụng di chuyển cho mục Chi phí Ban (CPB).', 'warning');
      return;
    }

    const excludedIds = new Set(this.getAllDescendantIds(sourceContract.id));
    const descendantCount = Math.max(0, excludedIds.size - 1);
    const currentParent = sourceContract.parent_id
      ? this.contracts.find((c) => c.id === sourceContract.parent_id)
      : null;

    // Xây dựng danh sách cây hợp đồng/phụ lục khả dụng làm đích
    const validTargets = [];
    const nonCpbContracts = (this.contracts || []).filter(
      (c) => !c.is_cpb && c.contract_type !== 'CPB' && !excludedIds.has(c.id)
    );
    const walkTree = (parentId, depth) => {
      const children = nonCpbContracts
        .filter((c) => (c.parent_id || null) === parentId)
        .sort((a, b) => {
          const gCmp = String(a.group || '').localeCompare(String(b.group || ''));
          if (gCmp !== 0) return gCmp;
          return String(a.contract_no || a.id).localeCompare(String(b.contract_no || b.id), 'vi', { numeric: true });
        });
      children.forEach((c) => {
        validTargets.push({ contract: c, depth });
        walkTree(c.id, depth + 1);
      });
    };
    walkTree(null, 0);
    // Bổ sung các node mồ côi (nếu có) chưa đi qua
    nonCpbContracts.forEach((c) => {
      if (!validTargets.some((t) => t.contract.id === c.id)) {
        validTargets.push({ contract: c, depth: Number(c.level) || 0 });
      }
    });

    document.getElementById('contract-move-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'contract-move-modal';
    modal.className = 'modal-overlay';
    modal.style.zIndex = '10020';

    let selectedTargetId = sourceContract.parent_id || '';
    const buildTargetListHtml = (q = '') => {
      const qNorm = this.removeAccents(q.trim());
      const items = validTargets.filter(({ contract: c }) => {
        if (!qNorm) return true;
        const hay = this.removeAccents(
          [c.contract_no, c.id, c.company_b, c.company_a, c.scope_of_work].filter(Boolean).join(' ')
        );
        return hay.includes(qNorm);
      });
      if (items.length === 0) {
        return `<div style="padding: 20px; text-align: center; color: var(--text-muted); font-size: 0.82rem;">Không tìm thấy hợp đồng / phụ lục phù hợp.</div>`;
      }
      return items
        .map(({ contract: c, depth }) => {
          const isSelected = selectedTargetId === c.id;
          const isCurParent = sourceContract.parent_id === c.id;
          const comp = c.company_b || c.company_a || '';
          const canceledTag = this.isContractOrAncestorCanceled(c)
            ? '<span style="font-size: 0.68rem; color: #dc2626; font-weight: 600; margin-left: 4px;">[Đã hủy]</span>'
            : '';
          const curTag = isCurParent
            ? '<span style="font-size: 0.68rem; background: #e0f2fe; color: #0369a1; padding: 1px 6px; border-radius: 4px; margin-left: 6px; font-weight: 600;">Hiện tại</span>'
            : '';
          const grpBadge =
            (c.group || 'B') === 'A'
              ? '<span style="font-size: 0.68rem; font-weight: 700; padding: 1px 6px; border-radius: 4px; background: rgba(37,99,235,0.12); color: #2563eb; flex-shrink: 0;">Nhóm A</span>'
              : '<span style="font-size: 0.68rem; font-weight: 700; padding: 1px 6px; border-radius: 4px; background: rgba(217,119,6,0.12); color: #d97706; flex-shrink: 0;">Nhóm B</span>';

          return `
            <div class="move-target-item" data-target-id="${c.id}" style="padding: 8px 12px; padding-left: ${12 + depth * 18}px; border-bottom: 1px solid var(--border-color); cursor: pointer; display: flex; align-items: center; justify-content: space-between; gap: 10px; background: ${isSelected ? 'rgba(37,99,235,0.12)' : 'transparent'}; transition: background 0.12s ease;">
              <div style="min-width: 0; flex: 1;">
                <div style="display: flex; align-items: center; gap: 6px; flex-wrap: wrap;">
                  ${depth > 0 ? '<span style="color: var(--primary); font-weight: 700;">↳</span>' : ''}
                  ${grpBadge}
                  <strong style="font-size: 0.84rem; color: ${isSelected ? 'var(--primary)' : 'var(--text-main)'};">${c.contract_no || c.id}</strong>
                  ${canceledTag}${curTag}
                </div>
                <div style="font-size: 0.76rem; color: var(--text-muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; margin-top: 2px;">
                  ${comp || '—'}${c.scope_of_work ? ` • ${c.scope_of_work}` : ''}
                </div>
              </div>
              <i class="fa-solid ${isSelected ? 'fa-circle-check' : 'fa-regular fa-circle'}" style="color: ${isSelected ? 'var(--primary)' : 'var(--text-muted)'}; font-size: 0.95rem; flex-shrink: 0;"></i>
            </div>
          `;
        })
        .join('');
    };

    const defaultMode = sourceContract.parent_id ? 'child' : 'child';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 720px; width: 95%; background: var(--bg-card); color: var(--text-main); border: 1px solid var(--border-color); border-radius: 12px; box-shadow: 0 20px 50px rgba(0,0,0,0.28); display: flex; flex-direction: column; overflow: hidden;">
        <div class="modal-header" style="padding: 14px 20px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center; background: var(--bg-card-subtle);">
          <h3 style="margin: 0; font-size: 1rem; color: var(--text-main); display: flex; align-items: center; gap: 8px;">
            <i class="fa-solid fa-folder-tree" style="color: #0ea5e9;"></i>
            Di chuyển Hợp đồng / Phụ lục
          </h3>
          <button type="button" class="button button-outline btn-close-move-modal" style="padding: 4px 10px;">&times;</button>
        </div>

        <div class="modal-body" style="padding: 16px 20px; background: var(--bg-card); display: flex; flex-direction: column; gap: 14px;">
          <div style="padding: 12px 14px; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card-subtle); font-size: 0.84rem;">
            <div style="display: flex; align-items: center; gap: 8px; flex-wrap: wrap;">
              <strong>Đối tượng:</strong>
              <span style="color: var(--primary); font-weight: 700;">${sourceContract.contract_no || sourceContract.id}</span>
              <span class="badge ${sourceContract.group === 'A' ? 'badge-primary' : 'badge-warning'}">Nhóm ${sourceContract.group || 'B'}</span>
            </div>
            <div style="color: var(--text-muted); margin-top: 4px; line-height: 1.4;">${sourceContract.company_b || sourceContract.company_a || '—'} • ${sourceContract.scope_of_work || '—'}</div>
            <div style="margin-top: 6px; font-size: 0.78rem; color: var(--text-muted);">
              Vị trí hiện tại: <strong style="color: var(--text-main);">${currentParent ? `Phụ lục cấp ${sourceContract.level || 1} thuộc ${currentParent.contract_no || currentParent.id}` : 'Hợp đồng gốc (Cấp 0)'}</strong>
              ${descendantCount > 0 ? ` • <span style="color: #d97706; font-weight: 600;">Có ${descendantCount} mục con đi kèm sẽ tự động cập nhật cấp bậc theo.</span>` : ''}
            </div>
          </div>

          <div style="display: flex; flex-direction: column; gap: 8px;">
            <label style="display: flex; align-items: center; gap: 8px; cursor: ${sourceContract.parent_id ? 'pointer' : 'not-allowed'}; font-weight: 600; font-size: 0.88rem; color: ${sourceContract.parent_id ? 'var(--text-main)' : 'var(--text-muted)'};">
              <input type="radio" name="move-target-mode" value="root" ${!sourceContract.parent_id ? 'disabled' : ''}>
              <span>Tách thành Hợp đồng gốc độc lập (Cấp 0)</span>
            </label>
            <div id="move-root-group-wrap" style="display: none; padding-left: 24px; align-items: center; gap: 10px; font-size: 0.82rem; color: var(--text-main);">
              <span>Thuộc nhóm:</span>
              <select id="move-root-group-select" class="form-control" style="width: 170px; height: 34px; padding: 4px 10px;">
                <option value="A" ${sourceContract.group === 'A' ? 'selected' : ''}>Nhóm A (Thu)</option>
                <option value="B" ${sourceContract.group !== 'A' ? 'selected' : ''}>Nhóm B (Chi)</option>
              </select>
            </div>

            <label style="display: flex; align-items: center; gap: 8px; cursor: pointer; font-weight: 600; font-size: 0.88rem; color: var(--text-main); margin-top: 2px;">
              <input type="radio" name="move-target-mode" value="child" checked>
              <span>Chuyển thành Phụ lục / Gói con của Hợp đồng hoặc Phụ lục khác</span>
            </label>
          </div>

          <div id="move-child-picker-wrap" style="display: flex; flex-direction: column; gap: 8px;">
            <div class="search-input-wrap" style="flex: none;">
              <i class="fa-solid fa-magnifying-glass search-icon"></i>
              <input type="text" id="move-target-search" class="search-input" placeholder="Tìm nhanh số HĐ, phụ lục, tên đối tác đích...">
            </div>
            <div id="move-target-list" style="max-height: 250px; overflow-y: auto; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card);">
              ${buildTargetListHtml('')}
            </div>
            <small style="color: var(--text-muted); font-size: 0.76rem; line-height: 1.4;">
              <i class="fa-solid fa-circle-info"></i> Lưu ý: Nếu chuyển sang Hợp đồng thuộc nhóm khác (A ↔ B), đối tượng và các mục con sẽ tự động chuyển nhóm theo Hợp đồng đích.
            </small>
          </div>
        </div>

        <div class="modal-footer" style="padding: 12px 20px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end; gap: 10px; background: var(--bg-card-subtle);">
          <button type="button" class="button button-outline btn-close-move-modal">Hủy</button>
          <button type="button" id="btn-confirm-move-contract" class="button button-primary" style="font-weight: 700;">
            <i class="fa-solid fa-check"></i> Xác nhận di chuyển
          </button>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    const closeModal = () => modal.remove();
    modal.querySelectorAll('.btn-close-move-modal').forEach((b) => b.addEventListener('click', closeModal));
    modal.addEventListener('click', (e) => {
      if (e.target === modal) closeModal();
    });

    const modeRadios = modal.querySelectorAll('input[name="move-target-mode"]');
    const rootGroupWrap = modal.querySelector('#move-root-group-wrap');
    const childPickerWrap = modal.querySelector('#move-child-picker-wrap');
    const targetSearchInp = modal.querySelector('#move-target-search');
    const targetListEl = modal.querySelector('#move-target-list');

    const bindTargetClicks = () => {
      targetListEl?.querySelectorAll('.move-target-item').forEach((el) => {
        el.addEventListener('click', () => {
          selectedTargetId = el.getAttribute('data-target-id') || '';
          if (targetListEl) {
            targetListEl.innerHTML = buildTargetListHtml(targetSearchInp?.value || '');
            bindTargetClicks();
          }
        });
      });
    };
    bindTargetClicks();

    const updateModeUI = () => {
      const mode = modal.querySelector('input[name="move-target-mode"]:checked')?.value || defaultMode;
      if (rootGroupWrap) rootGroupWrap.style.display = mode === 'root' ? 'flex' : 'none';
      if (childPickerWrap) childPickerWrap.style.display = mode === 'child' ? 'flex' : 'none';
    };
    modeRadios.forEach((r) => r.addEventListener('change', updateModeUI));
    updateModeUI();

    targetSearchInp?.addEventListener('input', (e) => {
      if (targetListEl) {
        targetListEl.innerHTML = buildTargetListHtml(e.target.value || '');
        bindTargetClicks();
      }
    });

    modal.querySelector('#btn-confirm-move-contract')?.addEventListener('click', async () => {
      const mode = modal.querySelector('input[name="move-target-mode"]:checked')?.value || 'child';
      let newParentId = null;
      let newGroup = sourceContract.group || 'B';
      let newLevel = 0;

      if (mode === 'root') {
        if (!sourceContract.parent_id) {
          this.showToast('Hợp đồng này đã là Hợp đồng gốc (Cấp 0).', 'info');
          return;
        }
        newParentId = null;
        newGroup = modal.querySelector('#move-root-group-select')?.value || sourceContract.group || 'B';
        newLevel = 0;
      } else {
        const pickedTargetId = selectedTargetId || '';
        if (!pickedTargetId) {
          this.showToast('Vui lòng chọn Hợp đồng / Phụ lục đích để di chuyển vào.', 'warning');
          return;
        }
        if (pickedTargetId === sourceContract.parent_id) {
          this.showToast('Đối tượng đã nằm trực thuộc mục này rồi.', 'info');
          return;
        }
        const targetParent = this.contracts.find((c) => c.id === pickedTargetId);
        if (!targetParent || excludedIds.has(pickedTargetId)) {
          this.showToast('Hợp đồng đích không hợp lệ.', 'error');
          return;
        }
        newParentId = targetParent.id;
        newGroup = targetParent.group || sourceContract.group || 'B';
        newLevel = (Number(targetParent.level) || 0) + 1;
      }

      const nowIso = new Date().toISOString();
      sourceContract.parent_id = newParentId;
      sourceContract.group = newGroup;
      sourceContract.level = newLevel;
      sourceContract.updated_at = nowIso;
      await db.put('contracts', sourceContract);

      // Cập nhật đệ quy level & group cho các con/cháu đi kèm
      const updateChildrenRecursive = async (pid, pLevel) => {
        const subs = (this.contracts || []).filter((c) => c.parent_id === pid);
        for (const sub of subs) {
          sub.level = pLevel + 1;
          sub.group = newGroup;
          sub.updated_at = nowIso;
          await db.put('contracts', sub);
          await updateChildrenRecursive(sub.id, sub.level);
        }
      };
      await updateChildrenRecursive(sourceContract.id, newLevel);

      // Cập nhật dòng Header trong payments (PAYMENT_LEDGER) cho khớp cấu trúc cha-con
      const hdrPayments = (this.payments || []).filter(
        (p) => p.contract_id === sourceContract.id && (p.is_header || !p.id || String(p.id).startsWith('HDR-'))
      );
      const ledgerParentId = newParentId || (newGroup === 'A' ? 'GROUP-A' : 'GROUP-B');
      for (const hdr of hdrPayments) {
        hdr.parent_id = ledgerParentId;
        await db.put('payments', hdr);
      }

      closeModal();
      await this.loadData();
      this.currentGroup = newGroup;
      this.render();
      if (typeof window.__MAIO_APP__?.updateDashboardStats === 'function') {
        await window.__MAIO_APP__.updateDashboardStats();
      }
      await this.syncToLocalFile();

      // Nếu modal chi tiết đang hiển thị -> làm mới lại modal chi tiết của chính đối tượng vừa di chuyển
      this.refreshContractDetailIfOpen(sourceContract.id);
      this.showToast(`Đã di chuyển "${sourceContract.contract_no || sourceContract.id}" thành công!`, 'success');
    });
  }

  /**
   * Làm mới modal chi tiết hợp đồng chỉ khi modal đang thực sự mở (tránh tự bật lại khi người dùng đã đóng trong lúc chờ lưu Online).
   */
  refreshContractDetailIfOpen(contractId, afterOpen = null) {
    if (!contractId) return false;
    const detailModal = document.getElementById('contract-detail-modal');
    if (!detailModal || detailModal.classList.contains('hidden')) return false;
    this.openContractDetail(contractId);
    if (typeof afterOpen === 'function') afterOpen();
    return true;
  }

  openCloneContractModal(sourceContractId) {
    const sourceContract = this.contracts.find((c) => c.id === sourceContractId);
    if (!sourceContract) return;

    const isMain = !sourceContract.parent_id;
    const directChildren = this.getDirectChildren(sourceContract.id);
    const allDescendantIds = this.getAllDescendantIds(sourceContract.id).filter((id) => id !== sourceContract.id);

    let modal = document.getElementById('contract-clone-modal');
    if (!modal) {
      modal = document.createElement('div');
      modal.id = 'contract-clone-modal';
      modal.className = 'modal-overlay';
      document.body.appendChild(modal);
    }

    const nextContractId = isMain
      ? CPMSImporterExporter.generateNextContractID(null, this.contracts, sourceContract.group)
      : CPMSImporterExporter.generateNextContractID(
          this.contracts.find((c) => c.id === sourceContract.parent_id) || sourceContract,
          this.contracts,
          sourceContract.group
        );

    const defaultContractNo = `${sourceContract.contract_no || sourceContract.id} (Bản sao)`;
    const defaultScope = `${sourceContract.scope_of_work || ''} (Sao chép)`;

    modal.innerHTML = `
      <div class="modal-container" style="max-width: 540px;">
        <div class="modal-header">
          <h2 style="font-size: 1.15rem; font-weight: 700;">
            <i class="fa-solid fa-copy" style="color: #6366f1;"></i> Sao chép (Clone) ${isMain ? 'Hợp đồng' : 'Phụ lục'}
          </h2>
          <button id="btn-close-clone-ctr" class="button button-outline" style="padding: 4px 10px;"><i class="fa-solid fa-xmark"></i></button>
        </div>
        <div class="modal-body" style="padding: 16px 20px;">
          <div style="background: #f8fafc; border: 1px solid var(--border-color); border-radius: var(--radius-sm); padding: 10px 14px; margin-bottom: 14px; font-size: 0.8rem;">
            <div><strong>Hợp đồng nguồn:</strong> ${sourceContract.contract_no || sourceContract.id} (Nhóm ${sourceContract.group})</div>
            <div style="color: var(--text-muted); margin-top: 2px;">Nội dung: ${sourceContract.scope_of_work || '—'}</div>
            <div style="color: var(--text-muted); margin-top: 2px;">Giá trị: <strong>${this.formatCurrency(sourceContract.contract_val)}</strong></div>
            ${directChildren.length > 0 ? `<div style="color: var(--primary); font-weight: 600; margin-top: 4px;">Có ${directChildren.length} phụ lục con trực tiếp (${allDescendantIds.length} mục con cháu)</div>` : ''}
          </div>

          <form id="form-clone-contract">
            <div class="form-group" style="margin-bottom: 12px;">
              <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Mã định danh hệ thống (ID) <span style="color: var(--danger);">*</span></label>
              <input type="text" class="form-control" name="new_contract_id" value="${nextContractId}" required>
              <small style="color: var(--text-muted); font-size: 0.75rem;">Mã phân cấp hệ thống chuẩn CPMS (vd: A-2026-02).</small>
            </div>
            <div class="form-group" style="margin-bottom: 12px;">
              <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Số hiệu Hợp đồng / Phụ lục mới <span style="color: var(--danger);">*</span></label>
              <input type="text" class="form-control" name="new_contract_no" value="${defaultContractNo}" required>
            </div>
            <div class="form-group" style="margin-bottom: 12px;">
              <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Nội dung / Phạm vi công việc <span style="color: var(--danger);">*</span></label>
              <input type="text" class="form-control" name="new_scope" value="${defaultScope}" required>
            </div>
            <div class="form-row" style="display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-bottom: 12px;">
              <div class="form-group">
                <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Giá trị hợp đồng (VNĐ)</label>
                <input type="text" inputmode="numeric" class="form-control currency-input" name="contract_val" value="${this.formatNumberWithDots(sourceContract.contract_val || 0)}">
              </div>
              <div class="form-group">
                <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Ngày ký</label>
                <input type="date" class="form-control" name="signing_date" value="${this.formatDateForInput(new Date())}">
              </div>
            </div>

            ${
              directChildren.length > 0
                ? `
              <div style="background: #eff6ff; border: 1px solid #bfdbfe; border-radius: var(--radius-sm); padding: 10px 12px; margin-bottom: 16px;">
                <label style="display: flex; align-items: center; gap: 8px; font-size: 0.8rem; cursor: pointer;">
                  <input type="checkbox" name="copy_appendix" checked>
                  <span><strong>Sao chép kèm theo ${directChildren.length} Phụ lục con</strong> (sẽ tự động tạo các mã con tương ứng dưới HĐ mới)</span>
                </label>
              </div>
            `
                : ''
            }

            <div style="display: flex; justify-content: flex-end; gap: 8px;">
              <button type="button" id="btn-cancel-clone-ctr" class="button button-outline">Hủy</button>
              <button type="submit" class="button button-primary" style="background: #6366f1; border-color: #6366f1;">
                <i class="fa-solid fa-copy"></i> Tiến hành Sao chép
              </button>
            </div>
          </form>
        </div>
      </div>
    `;

    this.setupCurrencyInputListeners(modal);

    const closeModal = () => modal.remove();
    modal.querySelector('#btn-close-clone-ctr').onclick = closeModal;
    modal.querySelector('#btn-cancel-clone-ctr').onclick = closeModal;

    modal.querySelector('#form-clone-contract').onsubmit = async (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const newId = fd.get('new_contract_id').trim();
      const newNo = fd.get('new_contract_no').trim();
      const newScope = fd.get('new_scope').trim();
      const val = this.parseNumberFromDots(fd.get('contract_val'));
      const sDate = fd.get('signing_date');
      const copyAppendix = fd.get('copy_appendix') === 'on';

      if (!newId || !newNo) {
        alert('Vui lòng nhập đầy đủ Mã định danh và Số hiệu HĐ!');
        return;
      }

      if (this.contracts.some((c) => c.id === newId)) {
        alert(`Mã hợp đồng "${newId}" đã tồn tại. Vui lòng chọn mã khác!`);
        return;
      }

      try {
        const newContract = {
          ...sourceContract,
          id: newId,
          contract_no: newNo,
          scope_of_work: newScope,
          contract_val: val,
          signing_date: sDate,
          project_id: this.currentProjectId,
          parent_id: isMain ? null : sourceContract.parent_id,
          created_at: new Date().toISOString(),
        };
        await db.put('contracts', newContract);

        if (copyAppendix && directChildren.length > 0) {
          const cloneSubTree = async (oldParentId, newParentObj) => {
            const subs = this.getDirectChildren(oldParentId);
            for (let i = 0; i < subs.length; i++) {
              const sub = subs[i];
              const subId = `${newParentObj.id}-${String(i + 1).padStart(2, '0')}`;
              const subContract = {
                ...sub,
                id: subId,
                parent_id: newParentObj.id,
                project_id: this.currentProjectId,
                created_at: new Date().toISOString(),
              };
              await db.put('contracts', subContract);
              await cloneSubTree(sub.id, subContract);
            }
          };

          await cloneSubTree(sourceContract.id, newContract);
        }

        closeModal();
        await this.loadData();
        this.render();
        await this.syncToLocalFile();

        alert(`🎉 Sao chép Hợp đồng thành công!\n\nĐã tạo "${newNo}" (Mã: ${newId}).`);
        this.openContractDetail(newContract.id);
      } catch (err) {
        alert('Lỗi sao chép Hợp đồng: ' + err.message);
      }
    };
  }

  removeVietnameseTones(str) {
    if (!str && str !== 0) return '';
    let s = String(str);
    s = s.replace(/à|á|ạ|ả|ã|â|ầ|ấ|ậ|ẩ|ẫ|ă|ằ|ắ|ặ|ẳ|ẵ/g, 'a');
    s = s.replace(/è|é|ẹ|ẻ|ẽ|ê|ề|ế|ệ|ể|ễ/g, 'e');
    s = s.replace(/ì|í|ị|ỉ|ĩ/g, 'i');
    s = s.replace(/ò|ó|ỏ|õ|ô|ồ|ố|ộ|ổ|ỗ|ơ|ờ|ớ|ợ|ở|ỡ/g, 'o');
    s = s.replace(/ù|ú|ụ|ủ|ũ|ư|ừ|ứ|ự|ử|ữ/g, 'u');
    s = s.replace(/ỳ|ý|ỵ|ỷ|ỹ/g, 'y');
    s = s.replace(/đ/g, 'd');
    s = s.replace(/À|Á|Ạ|Ả|Ã|Â|Ầ|Ấ|Ậ|Ẩ|Ẫ|Ă|Ằ|Ắ|Ặ|Ẳ|Ẵ/g, 'a');
    s = s.replace(/È|É|Ẹ|Ẻ|Ẽ|Ê|Ề|Ế|Ệ|Ể|Ễ/g, 'e');
    s = s.replace(/Ì|Í|Ị|Ỉ|Ĩ/g, 'i');
    s = s.replace(/Ò|Ó|Ọ|Ỏ|Õ|Ô|Ồ|Ố|Ộ|Ổ|Ỗ|Ơ|Ờ|Ớ|Ợ|Ở|Ỡ/g, 'o');
    s = s.replace(/Ù|Ú|Ụ|Ủ|Ũ|Ư|Ừ|Ứ|Ự|Ử|Ữ/g, 'u');
    s = s.replace(/Ỳ|Ý|Ỵ|Ỷ|Ỹ/g, 'y');
    s = s.replace(/Đ/g, 'd');
    try {
      s = s.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    } catch (e) {}
    return s.toLowerCase().trim();
  }

  isContractMatched(contract, query) {
    if (!query) return true;
    const qRaw = query.toLowerCase().trim();
    const qNoTone = this.removeVietnameseTones(query);

    const checkMatch = (val) => {
      if (!val && val !== 0) return false;
      const s = String(val).toLowerCase();
      if (s.includes(qRaw)) return true;
      const sNoTone = this.removeVietnameseTones(s);
      return sNoTone.includes(qNoTone);
    };

    // 1. Kiểm tra trực tiếp trên các thông tin của Hợp đồng chính
    if (
      checkMatch(contract.contract_no) ||
      checkMatch(contract.scope_of_work) ||
      checkMatch(contract.company_a) ||
      checkMatch(contract.company_b) ||
      checkMatch(contract.id) ||
      checkMatch(contract.rep_a) ||
      checkMatch(contract.rep_b) ||
      checkMatch(contract.category) ||
      checkMatch(contract.payee) ||
      checkMatch(contract.bank_account) ||
      checkMatch(contract.bank_name)
    ) {
      return true;
    }

    // Lấy toàn bộ ID con cháu (HĐ và tất cả phụ lục con)
    const allFamilyIds = this.getAllDescendantIds(contract.id);

    // 2. Kiểm tra trên tất cả Phụ lục con cháu
    const descendants = this.contracts.filter((c) => c.id !== contract.id && allFamilyIds.includes(c.id));
    for (const app of descendants) {
      if (
        checkMatch(app.contract_no) ||
        checkMatch(app.scope_of_work) ||
        checkMatch(app.company_b) ||
        checkMatch(app.id) ||
        checkMatch(app.category)
      ) {
        return true;
      }
    }

    // 3. Kiểm tra trong tất cả các đợt thanh toán / giải ngân (ĐẶC BIỆT LÀ GHI CHÚ)
    const payments = this.payments.filter((p) => allFamilyIds.includes(p.contract_id) || allFamilyIds.includes(p.parent_id));
    for (const p of payments) {
      if (
        checkMatch(p.note) ||            // Ghi chú đợt thanh toán
        checkMatch(p.item_name) ||       // Nội dung diễn giải thanh toán
        checkMatch(p.payment_no) ||      // Số ĐN
        checkMatch(p.invoice_ref) ||     // Số hóa đơn VAT
        checkMatch(p.payment_ref)        // Tham chiếu thanh toán
      ) {
        return true;
      }
    }

    // 4. Kiểm tra trong tất cả các hồ sơ / tài liệu (Document Tracker)
    const docs = this.documents.filter((d) => allFamilyIds.includes(d.contract_id));
    for (const d of docs) {
      if (
        checkMatch(d.notes) ||           // Ghi chú hồ sơ
        checkMatch(d.title) ||           // Tiêu đề tài liệu
        checkMatch(d.doc_no) ||          // Số công văn / hồ sơ
        checkMatch(d.id) ||
        checkMatch(d.category)
      ) {
        return true;
      }
    }

    return false;
  }

  updateCategoryFilterUI() {
    const select = document.getElementById('contract-category-filter');
    if (!select) return;

    // Lấy tất cả HĐ gốc của nhóm hiện tại
    const groupContracts = this.contracts.filter(
      (c) => c.group === this.currentGroup && !c.parent_id
    );

    // Danh sách 8 nhóm tiêu chuẩn
    const standardCategories = [
      { key: 'Construction', name: 'Thi công / Xây lắp' },
      { key: 'Procurement', name: 'Mua sắm vật tư' },
      { key: 'Consultancy', name: 'Tư vấn giám sát / Thẩm tra' },
      { key: 'Design', name: 'Thiết kế / Khảo sát' },
      { key: 'Equipment', name: 'Thiết bị MEP / Cơ điện' },
      { key: 'Service', name: 'Dịch vụ / Vệ sinh / Bảo vệ' },
      { key: 'Maintenance', name: 'Bảo trì / Vận hành' },
      { key: 'Rental', name: 'Thuê thiết bị / Nhân công' },
      { key: 'Design & Build', name: 'Tổng thầu EPC / D&B' },
      { key: 'CPB', name: 'Chi phí Ban / Quản lý' },
    ];

    const catCounts = {};
    let otherCount = 0;

    groupContracts.forEach((c) => {
      const cCat = (c.category || '').trim();
      if (!cCat) {
        otherCount++;
        return;
      }

      const matched = standardCategories.find(
        (sc) => sc.key.toLowerCase() === cCat.toLowerCase()
      );
      if (matched) {
        catCounts[matched.key] = (catCounts[matched.key] || 0) + 1;
      } else {
        catCounts[cCat] = (catCounts[cCat] || 0) + 1;
      }
    });

    let optionsHtml = `<option value="ALL">📁 Tất cả loại hợp đồng (${groupContracts.length})</option>`;

    // Render các standard categories có trong dữ liệu trước
    standardCategories.forEach((sc) => {
      const count = catCounts[sc.key] || 0;
      if (count > 0) {
        optionsHtml += `<option value="${sc.key}">🏷️ ${sc.key} - ${sc.name} (${count})</option>`;
      }
    });

    // Các category đặc thù khác (nếu có ngoài standard)
    Object.keys(catCounts).forEach((catKey) => {
      const isStd = standardCategories.some(
        (sc) => sc.key.toLowerCase() === catKey.toLowerCase()
      );
      if (!isStd) {
        optionsHtml += `<option value="${catKey}">🏷️ ${catKey} (${catCounts[catKey]})</option>`;
      }
    });

    // Các standard categories còn lại nếu có count = 0 (để người dùng biết đầy đủ các nhóm nghiệp vụ)
    standardCategories.forEach((sc) => {
      const count = catCounts[sc.key] || 0;
      if (count === 0 && this.currentGroup === 'B') {
        optionsHtml += `<option value="${sc.key}">🏷️ ${sc.key} - ${sc.name} (0)</option>`;
      }
    });

    if (otherCount > 0) {
      optionsHtml += `<option value="OTHER">📁 Khác / Chưa phân loại (${otherCount})</option>`;
    }

    select.innerHTML = optionsHtml;

    // Giữ lựa chọn hiện tại nếu có, ngược lại về ALL
    const exists = Array.from(select.options).some((opt) => opt.value === this.categoryFilter);
    if (exists) {
      select.value = this.categoryFilter;
    } else {
      this.categoryFilter = 'ALL';
      select.value = 'ALL';
    }

    const repASel = document.getElementById('contract-repa-filter');
    const scopedContracts = this.categoryFilter && this.categoryFilter !== 'ALL'
      ? groupContracts.filter((c) => this.matchesCategoryValue(c, this.categoryFilter))
      : groupContracts;
    this.repAFilter = this.updateRepAFilterDropdown(repASel, scopedContracts, this.repAFilter, '👤 Tất cả người ký A');
  }

  matchesCategoryValue(c, catFilter) {
    if (!catFilter || catFilter === 'ALL') return true;
    const effCat = this.getEffectiveCategory(c);
    if (catFilter === 'OTHER') {
      const standardCats = ['construction', 'procurement', 'consultancy', 'design', 'equipment', 'service', 'maintenance', 'rental', 'design & build'];
      const low = effCat.toLowerCase().trim();
      return !low || !standardCats.includes(low);
    }
    return effCat.toLowerCase().trim() === catFilter.toLowerCase().trim();
  }

  getEffectiveRepA(contract) {
    if (!contract) return '';
    const direct = String(contract.rep_a || '').trim();
    if (direct) return direct;
    let cur = contract;
    let guard = 0;
    while (cur && cur.parent_id && guard < 10) {
      const parent = (this.contracts || []).find((item) => item.id === cur.parent_id);
      if (!parent) break;
      const pRep = String(parent.rep_a || '').trim();
      if (pRep) return pRep;
      cur = parent;
      guard++;
    }
    return '';
  }

  updateRepAFilterDropdown(selectEl, contractsList, currentValue = 'ALL', allLabel = '👤 Người ký A') {
    if (!selectEl) return 'ALL';
    const repCounts = new Map();
    let emptyCount = 0;
    (contractsList || []).forEach((c) => {
      const rep = this.getEffectiveRepA(c);
      if (!rep) {
        emptyCount += 1;
        return;
      }
      const key = rep.toLowerCase();
      if (!repCounts.has(key)) {
        repCounts.set(key, { label: rep, count: 0 });
      }
      repCounts.get(key).count += 1;
    });

    // Chỉ hiển thị bộ lọc người ký Bên A nếu có sự khác nhau (>= 2 người ký hoặc có cả người ký & chưa có)
    const distinctNamed = repCounts.size;
    const hasDifference = distinctNamed >= 2 || (distinctNamed === 1 && emptyCount > 0);
    if (!hasDifference) {
      selectEl.classList.add('hidden');
      selectEl.innerHTML = `<option value="ALL">${allLabel}</option>`;
      return 'ALL';
    }

    selectEl.classList.remove('hidden');
    const sorted = Array.from(repCounts.values()).sort((a, b) => a.label.localeCompare(b.label, 'vi'));
    let html = `<option value="ALL">${allLabel} (${(contractsList || []).length})</option>`;
    sorted.forEach((item) => {
      const esc = item.label.replace(/"/g, '&quot;');
      html += `<option value="${esc}">👤 ${item.label} (${item.count})</option>`;
    });
    if (emptyCount > 0) {
      html += `<option value="__EMPTY__">👤 Chưa ghi người ký A (${emptyCount})</option>`;
    }
    selectEl.innerHTML = html;

    const cur = currentValue || 'ALL';
    const exists = Array.from(selectEl.options).some((opt) => opt.value.toLowerCase() === cur.toLowerCase());
    if (exists) {
      const matchedOpt = Array.from(selectEl.options).find((opt) => opt.value.toLowerCase() === cur.toLowerCase());
      selectEl.value = matchedOpt ? matchedOpt.value : 'ALL';
      return selectEl.value;
    }
    selectEl.value = 'ALL';
    return 'ALL';
  }

  getEffectiveCategory(contract) {
    if (!contract) return '';
    if (contract.is_cpb || contract.contract_type === 'CPB' || (contract.id && contract.id.startsWith('B-CPB-'))) {
      return 'CPB';
    }
    let cat = (contract.category || '').trim();
    if (cat) return cat;
    // Kế thừa từ hợp đồng cha nếu là phụ lục con
    let cur = contract;
    let guard = 0;
    while (cur && cur.parent_id && guard < 10) {
      const parent = this.contracts.find((item) => item.id === cur.parent_id);
      if (!parent) break;
      if (parent.is_cpb || parent.contract_type === 'CPB') return 'CPB';
      if ((parent.category || '').trim()) return parent.category.trim();
      cur = parent;
      guard++;
    }
    return '';
  }

  updateDisburseCategoryFilterUI() {
    const select = document.getElementById('disburse-category-filter');
    if (!select) return;

    const groupContracts = this.contracts.filter((c) => c.group === this.disburseGroup);
    const standardCategories = [
      { key: 'Construction', name: 'Thi công / Xây lắp' },
      { key: 'Procurement', name: 'Mua sắm vật tư' },
      { key: 'Consultancy', name: 'Tư vấn giám sát / Thẩm tra' },
      { key: 'Design', name: 'Thiết kế / Khảo sát' },
      { key: 'Equipment', name: 'Thiết bị MEP / Cơ điện' },
      { key: 'Service', name: 'Dịch vụ / Vệ sinh / Bảo vệ' },
      { key: 'Maintenance', name: 'Bảo trì / Vận hành' },
      { key: 'Rental', name: 'Thuê thiết bị / Nhân công' },
      { key: 'Design & Build', name: 'Tổng thầu EPC / D&B' },
      { key: 'CPB', name: 'Chi phí Ban / Quản lý' },
    ];

    const catCounts = {};
    let otherCount = 0;

    groupContracts.forEach((c) => {
      const cCat = this.getEffectiveCategory(c);
      if (!cCat) {
        otherCount++;
        return;
      }
      const matched = standardCategories.find(
        (sc) => sc.key.toLowerCase() === cCat.toLowerCase()
      );
      if (matched) {
        catCounts[matched.key] = (catCounts[matched.key] || 0) + 1;
      } else {
        catCounts[cCat] = (catCounts[cCat] || 0) + 1;
      }
    });

    let optionsHtml = `<option value="ALL">📁 Tất cả loại hợp đồng (${groupContracts.length})</option>`;

    standardCategories.forEach((sc) => {
      const count = catCounts[sc.key] || 0;
      if (count > 0) {
        optionsHtml += `<option value="${sc.key}">🏷️ ${sc.key} - ${sc.name} (${count})</option>`;
      }
    });

    Object.keys(catCounts).forEach((catKey) => {
      const isStd = standardCategories.some(
        (sc) => sc.key.toLowerCase() === catKey.toLowerCase()
      );
      if (!isStd) {
        optionsHtml += `<option value="${catKey}">🏷️ ${catKey} (${catCounts[catKey]})</option>`;
      }
    });

    if (otherCount > 0) {
      optionsHtml += `<option value="OTHER">📁 Khác / Chưa phân loại (${otherCount})</option>`;
    }

    select.innerHTML = optionsHtml;

    const curFilter = this.disburseCategoryFilter || 'ALL';
    const exists = Array.from(select.options).some((opt) => opt.value === curFilter);
    if (exists) {
      select.value = curFilter;
    } else {
      this.disburseCategoryFilter = 'ALL';
      select.value = 'ALL';
    }

    const repASel = document.getElementById('disburse-repa-filter');
    const scopedContracts = this.disburseCategoryFilter && this.disburseCategoryFilter !== 'ALL'
      ? groupContracts.filter((c) => this.matchesCategoryValue(c, this.disburseCategoryFilter))
      : groupContracts;
    this.disburseRepAFilter = this.updateRepAFilterDropdown(repASel, scopedContracts, this.disburseRepAFilter, '👤 Người ký A');
  }

  getMainContracts() {
    const list = this.contracts.filter((c) => {
      const matchGroup = c.group === this.currentGroup;
      const isMain = !c.parent_id;
      if (!matchGroup || !isMain) return false;

      const matchSearch = this.isContractMatched(c, this.searchQuery);
      if (!matchSearch) return false;

      if (this.repAFilter && this.repAFilter !== 'ALL') {
        const rep = this.getEffectiveRepA(c);
        const matchRep = this.repAFilter === '__EMPTY__'
          ? !rep
          : rep.toLowerCase() === this.repAFilter.toLowerCase();
        if (!matchRep) return false;
      }

      if (!this.categoryFilter || this.categoryFilter === 'ALL') {
        return true;
      }

      if (this.categoryFilter === 'OTHER') {
        const standardCats = ['construction', 'procurement', 'consultancy', 'design', 'equipment', 'service', 'maintenance', 'rental', 'design & build'];
        const cat = (c.category || '').toLowerCase().trim();
        return !cat || !standardCats.includes(cat);
      }

      const target = this.categoryFilter.toLowerCase().trim();
      const cCat = (c.category || '').toLowerCase().trim();
      if (cCat === target) return true;

      // Kiểm tra xem có phụ lục / con cháu nào có category trùng không
      const familyIds = this.getAllDescendantIds(c.id);
      return this.contracts.some((ch) => familyIds.includes(ch.id) && (ch.category || '').toLowerCase().trim() === target);
    });

    // Sắp xếp danh sách hợp đồng theo ngày ký hợp đồng từ sớm nhất đến muộn nhất (CPB xếp cuối)
    list.sort((a, b) => {
      const isCpbA = Boolean(a.is_cpb || a.contract_type === 'CPB' || (a.id && String(a.id).startsWith('B-CPB-')));
      const isCpbB = Boolean(b.is_cpb || b.contract_type === 'CPB' || (b.id && String(b.id).startsWith('B-CPB-')));
      if (isCpbA !== isCpbB) return isCpbA ? 1 : -1;

      const dateA = this.parsePaymentDateObj(a.signing_date || a.created_at);
      const dateB = this.parsePaymentDateObj(b.signing_date || b.created_at);
      const timeA = dateA ? dateA.getTime() : 0;
      const timeB = dateB ? dateB.getTime() : 0;

      if (timeA && timeB) {
        if (timeA !== timeB) return timeA - timeB;
      } else if (timeA && !timeB) {
        return -1;
      } else if (!timeA && timeB) {
        return 1;
      }

      const codeA = String(a.display_no || a.id || '').trim();
      const codeB = String(b.display_no || b.id || '').trim();
      return codeA.localeCompare(codeB, 'vi', { numeric: true, sensitivity: 'base' });
    });

    return list;
  }

  // Lấy các con trực tiếp (Level 1 dưới HĐ gốc, hoặc Level 2 dưới Phụ lục)
  getDirectChildren(contractId) {
    return this.contracts.filter((c) => c.parent_id === contractId);
  }

  // Lấy toàn bộ cây con cháu (để tra cứu thanh toán / hồ sơ)
  getAllDescendantIds(contractId) {
    const ids = [contractId];
    const queue = [contractId];
    while (queue.length > 0) {
      const curr = queue.shift();
      const children = this.contracts.filter((c) => c.parent_id === curr);
      for (const ch of children) {
        ids.push(ch.id);
        queue.push(ch.id);
      }
    }
    return ids;
  }

  // Lấy các thanh toán thực tế (loại bỏ hoàn toàn dòng header tổng hợp)
  getRealPayments(contractId) {
    const familyIds = this.getAllDescendantIds(contractId);
    return this.payments.filter((p) => {
      const matchFamily = familyIds.includes(p.contract_id);
      const isRealTransaction = !p.is_header; // Chỉ lấy giao dịch thực tế
      return matchFamily && isRealTransaction;
    });
  }

  // Lấy hồ sơ tài liệu
  getDocuments(contractId) {
    const familyIds = this.getAllDescendantIds(contractId);
    return this.documents.filter((d) => familyIds.includes(d.contract_id));
  }

  isParentProvisionalForAppendix(parentContract) {
    if (!parentContract) return false;
    const pProv = parentContract.is_provisional_val === true || parentContract.is_provisional_val === 1 || parentContract.is_provisional_val === '1';
    const pBase = Math.round((Number(parentContract.contract_val) || 0) * (Number(parentContract.exchange_rate) || 1.0));
    return pProv || pBase <= 0;
  }

  isAppendixCountedInParent(child, parentContract = null) {
    const p = parentContract || (child?.parent_id ? (this.contracts || []).find((x) => x.id === child.parent_id) : null);
    if (this.isParentProvisionalForAppendix(p)) return true;
    return child?.is_additive === true || child?.is_additive === 1 || child?.is_additive === '1';
  }

  getAppendixAdditiveBadgeHtml(child, parentContract = null) {
    const p = parentContract || (child?.parent_id ? (this.contracts || []).find((x) => x.id === child.parent_id) : null);
    const parentProv = this.isParentProvisionalForAppendix(p);
    const counted = parentProv || child?.is_additive === true || child?.is_additive === 1 || child?.is_additive === '1';
    if (counted) {
      const tip = parentProv
        ? 'Hợp đồng gốc đang ở chế độ Tạm tính — phụ lục mặc định cộng dồn vào giá trị HĐ'
        : 'Cộng dồn vào HĐ gốc';
      return `<span class="badge badge-success" style="font-size: 0.65rem; margin-left: 4px;" title="${tip}">+ Cộng dồn</span>`;
    }
    return '<span class="badge" style="font-size: 0.65rem; margin-left: 4px; background: #f1f5f9; color: #64748b;" title="Không cộng dồn vào HĐ gốc">Không cộng</span>';
  }

  parseLinkedContractIds(raw) {
    if (!raw) return [];
    const arr = Array.isArray(raw) ? raw : String(raw).split(/[,;\n]+/);
    return Array.from(new Set(arr.map((x) => String(x || '').trim()).filter(Boolean)));
  }

  serializeLinkedContractIds(ids) {
    return this.parseLinkedContractIds(ids).join(', ');
  }

  renderLinkedContractButtonsHtml(contract, { compact = false, withPrefix = false } = {}) {
    const ids = this.parseLinkedContractIds(contract?.linked_contract_id);
    if (ids.length === 0) {
      return compact ? '<span style="color: #94a3b8; font-size: 0.75rem;">—</span>' : '';
    }
    return ids.map((lid) => {
      const target = (this.contracts || []).find((tc) => tc.id === lid);
      const label = target?.contract_no || lid;
      const tip = target
        ? `Mở ${label}${target.company_b ? ` — ${target.company_b}` : ''}`
        : `Mở ${lid}`;
      if (compact) {
        return `<button type="button" class="btn-jump-linked-contract" data-jump-id="${lid}" title="${tip}" style="border: 1px solid #c7d2fe; background: #eef2ff; color: #4338ca; border-radius: 4px; padding: 2px 7px; font-size: 0.72rem; font-weight: 600; cursor: pointer; display: inline-flex; align-items: center; gap: 4px; max-width: 210px; margin: 1px 2px;">
          <i class="fa-solid fa-link" style="flex-shrink:0;"></i>
          <span style="overflow:hidden; text-overflow:ellipsis; white-space:nowrap;">${label}</span>
        </button>`;
      }
      return `<button type="button" class="btn-jump-linked-contract" data-jump-id="${lid}" title="Nhấp để chuyển nhanh đến hợp đồng liên kết" style="border: 1px solid #c7d2fe; background: #eef2ff; color: #4338ca; border-radius: 4px; padding: 2px 8px; font-size: 0.75rem; font-weight: 600; cursor: pointer; display: inline-flex; align-items: center; gap: 5px; margin: 1px 2px;">
        <i class="fa-solid fa-link"></i> ${withPrefix ? 'HĐ liên kết: ' : ''}<strong>${label}</strong> <i class="fa-solid fa-arrow-up-right-from-square" style="font-size: 0.68rem;"></i>
      </button>`;
    }).join('');
  }

  /**
   * TÍNH TOÁN TÀI CHÍNH CHUẨN XÁC:
   * - Đối với Giá trị HĐ:
   *   Nếu Hợp đồng gốc đã có giá trị tạm tính (vd: 1.200 tỷ ₫), giá trị hợp đồng là 1.200 tỷ ₫.
   *   TUYỆT ĐỐI KHÔNG CỘNG LẪN giá trị các phụ lục vào HĐ gốc vì phụ lục là các hạng mục chi tiết thuộc phạm vi HĐ này.
   *   (Tổng phụ lục được tính riêng để theo dõi, không cộng dồn làm đội giá trị HĐ).
   * - Đối với Giải ngân:
   *   Chỉ cộng các dòng thanh toán thực tế (is_header === false), không bao giờ cộng dòng Header.
   */
  calculateTotals(contract, depth = 0) {
    const directChildren = depth < 10 ? this.getDirectChildren(contract.id) : [];

    const exchangeRate = Number(contract.exchange_rate) || 1.0;
    const baseValRaw = contract.contract_val || 0;
    const baseVal = Math.round(baseValRaw * exchangeRate);

    // Tính tổng phụ lục con đệ quy (hỗ trợ cả phụ lục có phụ lục con tạm tính, loại trừ Cancel)
    let appendixSum = 0;
    let additiveAppendixSum = 0;

    directChildren.forEach((ch) => {
      if (this.isContractCanceled(ch)) return;
      const chStats = this.calculateTotals(ch, depth + 1);
      const chVal = chStats.totalSigned;
      appendixSum += chVal;

      const isAdditive = ch.is_additive === true || ch.is_additive === 1 || ch.is_additive === '1';
      if (isAdditive) {
        additiveAppendixSum += chVal;
      }
    });

    // Giá trị hợp đồng / phụ lục chuẩn xác (VNĐ):
    // 1. Nếu HĐ chủ hoặc Phụ lục được đánh dấu là tạm tính (is_provisional_val = true):
    //    KHÔNG cộng giá trị baseVal của chính nó, mà tổng hợp bằng tổng giá trị các phụ lục con trực tiếp (không bị Cancel).
    // 2. Nếu có giá trị gốc (baseVal > 0): Tổng = baseVal + các phụ lục con ĐƯỢC TÍCH CHỌN CỘNG DỒN.
    // 3. Nếu giá trị gốc = 0: Tổng = appendixSum (tổng các gói/phụ lục con).
    const isProvisional = contract.is_provisional_val === true || contract.is_provisional_val === 1 || contract.is_provisional_val === '1';
    let totalSigned = 0;
    if (isProvisional) {
      totalSigned = appendixSum;
    } else if (baseVal > 0) {
      totalSigned = baseVal + additiveAppendixSum;
    } else {
      totalSigned = appendixSum;
    }

    // Lấy thanh toán thực tế (nhân tỷ giá thời điểm thanh toán của từng đợt)
    const realPayments = this.getRealPayments(contract.id);
    const totalAccepted = realPayments.reduce((sum, p) => sum + this.getPaymentVnd(p, 'accepted_vol'), 0);
    const totalRequested = realPayments.reduce((sum, p) => sum + this.getPaymentVnd(p, 'request_amount'), 0);
    const totalPaid = realPayments.reduce((sum, p) => sum + this.getPaymentVnd(p, 'paid_amount'), 0);
    const remaining = totalRequested - totalPaid;
    const paymentRate = totalSigned > 0 ? (totalPaid / totalSigned) * 100 : 0;

    const allDescendantIds = this.getAllDescendantIds(contract.id).filter((id) => id !== contract.id);
    const totalAppendixNoPkgCount = allDescendantIds.reduce((cnt, id) => {
      const item = this.contracts.find((x) => x.id === id);
      if (!item) return cnt;
      const cNo = String(item.contract_no || '').trim();
      const cat = String(item.category || '').trim().toUpperCase();
      if (/^pkg\b/i.test(cNo) || cat === 'PKG') return cnt;
      return cnt + 1;
    }, 0);

    return {
      baseVal,
      baseValRaw,
      exchangeRate,
      appendixSum,
      additiveAppendixSum,
      isProvisional,
      totalSigned,
      totalAccepted,
      totalRequested,
      totalPaid,
      remaining,
      paymentRate: Math.min(100, Math.round(paymentRate * 10) / 10),
      directChildrenCount: directChildren.length,
      totalAppendixNoPkgCount,
      allDescendantsCount: allDescendantIds.length,
      ipcCount: realPayments.length,
    };
  }

  render() {
    const activeTab = window.__MAIO_APP__?.currentCpmsTab || window.app?.currentCpmsTab || this.currentCpmsTab || 'contracts';
    this.updateEmptyStateUI(activeTab);
    if (!this.isProjectReady()) return;

    this.renderProjectInfo();
    this.updateCategoryFilterUI();
    this.renderOverviewCompanyReport();

    // Ẩn / hiện nút Thêm Chi phí Ban (CPB) theo nhóm đang chọn (Chỉ hiện ở Nhóm B)
    const btnAddCpb = document.getElementById('btn-add-cpb');
    if (btnAddCpb) {
      if (this.currentGroup === 'B') {
        btnAddCpb.classList.remove('hidden');
      } else {
        btnAddCpb.classList.add('hidden');
      }
    }

    const container = document.getElementById('contracts-list-container');
    if (!container) return;

    // Nếu tài khoản mới chưa có dự án nào
    if (!this.projects || this.projects.length === 0) {
      container.innerHTML = `
        <div style="text-align: center; padding: 48px 24px; background: #fff; border-radius: var(--radius-md); border: 1px dashed var(--border-color); max-width: 650px; margin: 20px auto;">
          <div style="width: 64px; height: 64px; border-radius: 50%; background: #eff6ff; color: var(--primary); display: flex; align-items: center; justify-content: center; font-size: 1.8rem; margin: 0 auto 16px;">
            <i class="fa-solid fa-folder-plus"></i>
          </div>
          <h2 style="font-size: 1.25rem; font-weight: 700; color: #0f172a; margin-bottom: 8px;">Tài khoản của bạn chưa có dự án nào</h2>
          <p style="color: var(--text-muted); font-size: 0.9rem; margin-bottom: 24px; line-height: 1.5;">
            Hệ thống MAIO quản lý dữ liệu độc lập theo từng tài khoản Google cá nhân. Hãy bắt đầu bằng cách thêm dự án mới hoặc tải file dữ liệu dự án của bạn lên.
          </p>
          <div style="display: flex; justify-content: center; gap: 12px; flex-wrap: wrap;">
            <button id="btn-empty-add-proj" class="button button-primary">
              <i class="fa-solid fa-plus"></i> Thêm Dự án mới
            </button>
            <button id="btn-empty-import" class="button button-outline">
              <i class="fa-solid fa-laptop-file" style="color: var(--primary);"></i> Dẫn file CPMS Local
            </button>
          </div>
        </div>
      `;
      document.getElementById('btn-empty-add-proj')?.addEventListener('click', () => {
        this.openCreateProjectModal();
      });
      document.getElementById('btn-empty-import')?.addEventListener('click', () => {
        this.pickAndLoadLocalCPMSFile();
      });
      return;
    }

    const mainContracts = this.getMainContracts();

    if (mainContracts.length === 0) {
      const isFiltered = this.categoryFilter && this.categoryFilter !== 'ALL';
      container.innerHTML = `
        <div style="text-align: center; padding: 48px; background: #fff; border-radius: var(--radius-md); border: 1px dashed var(--border-color);">
          <i class="fa-solid fa-folder-open" style="font-size: 2.5rem; color: var(--text-light); margin-bottom: 12px;"></i>
          <p style="color: var(--text-muted); font-weight: 500;">
            ${isFiltered 
              ? `Không tìm thấy hợp đồng nào thuộc loại "<strong>${this.categoryFilter}</strong>" trong Nhóm ${this.currentGroup}.`
              : `Không tìm thấy hợp đồng nào phù hợp trong Nhóm ${this.currentGroup}.`}
          </p>
          ${isFiltered ? `
            <button id="btn-reset-category-filter" class="button button-outline" style="margin-top: 12px; font-size: 0.825rem;">
              <i class="fa-solid fa-rotate-left"></i> Xem tất cả loại hợp đồng
            </button>
          ` : ''}
        </div>
      `;
      document.getElementById('btn-reset-category-filter')?.addEventListener('click', () => {
        this.categoryFilter = 'ALL';
        this.render();
      });
      return;
    }

    container.innerHTML = mainContracts
      .map((c, index) => {
        const stats = this.calculateTotals(c);
        const directChildren = this.getDirectChildren(c.id);
        const realPayments = this.getRealPayments(c.id);
        const isExpanded = this.expandedContracts.has(c.id) || Boolean(this.searchQuery);
        const isCpb = c.is_cpb || c.contract_type === 'CPB' || (c.id && c.id.startsWith('B-CPB-'));

        // THẺ ĐẶC THÙ DÀNH CHO CHI PHÍ BAN (CPB - CHI PHÍ QUẢN LÝ DỰ ÁN KHÔNG CÓ HỢP ĐỒNG)
        if (isCpb) {
          return `
            <div class="contract-group-wrapper cpb-group-wrapper" data-contract-id="${c.id}" style="border: 1.5px solid #f59e0b; border-radius: var(--radius-md); background: #fffcf5; margin-bottom: 16px; box-shadow: 0 1px 3px rgba(245, 158, 11, 0.08);">
              <!-- Card CPB -->
              <div class="contract-card-main cpb-card-main" data-open-detail="${c.id}" style="cursor: pointer; padding: 16px 20px;">
                <div class="contract-header" style="display: flex; justify-content: space-between; align-items: flex-start; gap: 12px; margin-bottom: 12px;">
                  <div class="contract-header-left" style="flex: 1;">
                    <div class="contract-no" style="display: flex; align-items: center; gap: 8px; flex-wrap: wrap;">
                      <span class="badge badge-contract-stt" style="background: #fef3c7; color: #b45309; border: 1px solid #fde68a; font-weight: 700; font-size: 0.8rem; padding: 2px 7px; border-radius: 4px;" title="Số thứ tự hợp đồng">#${index + 1}</span>
                      <i class="fa-solid fa-receipt" style="color: #d97706; font-size: 1.15rem;"></i>
                      <span class="contract-no-text" style="font-size: 1.05rem; font-weight: 800; color: #92400e;">${c.contract_no || c.id}</span>
                      <span class="badge" style="background: #fef3c7; color: #b45309; border: 1px solid #fde68a; font-weight: 700;">
                        <i class="fa-solid fa-calculator"></i> Chi phí Quản lý (CPB)
                      </span>
                      <span class="badge badge-success">${c.status || 'Active'}</span>
                    </div>
                    <div class="contract-title" style="font-size: 1.05rem; font-weight: 700; color: #1e293b; margin-top: 5px;">
                      ${c.scope_of_work || 'Chi Phí Ban (Chi phí quản lý dự án)'}
                    </div>
                  </div>

                  <div class="contract-header-right" style="display: flex; align-items: center; gap: 8px;">
                    <button class="button button-primary button-sm btn-add-cpb-payment" data-cpb-id="${c.id}" style="background: #d97706; border-color: #b45309; font-weight: 600; font-size: 0.8rem; padding: 5px 12px; height: 32px;" title="Thêm đợt chi / phiếu chi cho khoản này">
                      <i class="fa-solid fa-plus"></i> Đợt chi
                    </button>
                    <button class="button button-outline btn-edit-cpb-action" data-cpb-id="${c.id}" style="padding: 5px 10px; height: 32px; color: #b45309; border-color: #fde68a;" title="Chỉnh sửa thông tin Chi phí Ban">
                      <i class="fa-solid fa-pen"></i>
                    </button>
                    <button class="button button-outline btn-delete-cpb-action" data-cpb-id="${c.id}" style="padding: 5px 10px; height: 32px; color: var(--danger); border-color: #fca5a5;" title="Xóa khoản Chi phí Ban này">
                      <i class="fa-solid fa-trash-can"></i>
                    </button>
                    <div class="contract-val-block" style="text-align: right; min-width: 150px; margin-left: 6px;">
                      <span class="contract-val-label" style="color: #b45309; font-weight: 600;">Tổng tiền thực chi</span>
                      <div class="contract-val-amount" style="color: #b45309; font-size: 1.25rem; font-weight: 800;">
                        ${this.formatCurrency(stats.totalPaid)}
                      </div>
                      <div class="contract-val-sub" style="font-size: 0.75rem; color: #78716c;">
                        ${c.contract_val > 0 ? `Dự toán: ${this.formatCurrency(c.contract_val)}` : '(Chi phí quản lý không có HĐ)'}
                      </div>
                    </div>
                  </div>
                </div>

                <div class="contract-meta" style="display: flex; gap: 16px; flex-wrap: wrap; font-size: 0.825rem; color: #475569; border-top: 1px dashed #fde68a; padding-top: 10px; margin-top: 8px;">
                  <span><i class="fa-solid fa-building-user" style="color: #d97706;"></i> Đơn vị phụ trách: <strong>${c.company_b || 'Ban Quản lý / Nội bộ'}</strong></span>
                  ${c.payee ? `<span><i class="fa-solid fa-user-check" style="color: #d97706;"></i> Đối tượng nhận: <strong>${c.payee}</strong></span>` : ''}
                  ${c.signing_date || c.created_at ? `<span><i class="fa-solid fa-calendar-day" style="color: #d97706;"></i> Ngày tạo: ${this.formatDate(c.signing_date || c.created_at)}</span>` : ''}
                  <span><i class="fa-solid fa-receipt" style="color: #d97706;"></i> Đã giải ngân: <strong>${realPayments.length} đợt / phiếu chi</strong></span>
                </div>
              </div>

              <!-- Accordion Xem danh sách các đợt chi của CPB -->
              <div class="accordion-toggle-bar cpb-accordion-toggle" data-toggle-appendix="${c.id}" style="background: #fef3c7; border-top: 1px solid #fde68a; color: #92400e; padding: 10px 16px; font-weight: 600; cursor: pointer; display: flex; justify-content: space-between; align-items: center;">
                <span>
                  <i class="fa-solid ${isExpanded ? 'fa-folder-open' : 'fa-folder'}"></i>
                  <span>${isExpanded ? 'Thu gọn danh sách đợt chi' : 'Xem danh sách'} <strong>${realPayments.length} đợt chi</strong> (Chi tiết phiếu chi, số tiền, ngày chi)</span>
                </span>
                <i class="fa-solid ${isExpanded ? 'fa-chevron-up' : 'fa-chevron-down'}"></i>
              </div>

              ${isExpanded ? `
                <div class="appendix-table-container" style="background: #fff; padding: 12px 16px; border-bottom-left-radius: var(--radius-md); border-bottom-right-radius: var(--radius-md);">
                  ${realPayments.length === 0 ? `
                    <div style="text-align: center; padding: 24px; color: #94a3b8; font-size: 0.875rem;">
                      <i class="fa-solid fa-receipt" style="font-size: 1.5rem; margin-bottom: 6px; display: block; color: #d97706;"></i>
                      Chưa có đợt chi nào. Bấm nút <strong>"+ Đợt chi"</strong> ở trên để thêm đợt chi cho khoản này.
                    </div>
                  ` : `
                    <table class="appendix-grid-table" style="width: 100%; border-collapse: collapse;">
                      <thead>
                        <tr style="background: #fffbeb; border-bottom: 1px solid #fde68a;">
                          <th style="width: 90px; padding: 8px 12px; font-size: 0.8rem; color: #92400e; text-align: left;">Đợt / Phiếu</th>
                          <th style="width: 110px; padding: 8px 12px; font-size: 0.8rem; color: #92400e; text-align: left;">Ngày chi</th>
                          <th style="padding: 8px 12px; font-size: 0.8rem; color: #92400e; text-align: left;">Nội dung chi</th>
                          <th style="width: 150px; padding: 8px 12px; font-size: 0.8rem; color: #92400e; text-align: right;">Số tiền thực chi</th>
                          <th style="padding: 8px 12px; font-size: 0.8rem; color: #92400e; text-align: left;">Ghi chú / Chứng từ</th>
                          <th style="width: 100px; padding: 8px 12px; font-size: 0.8rem; color: #92400e; text-align: center;">Thao tác</th>
                        </tr>
                      </thead>
                      <tbody>
                        ${realPayments.map((p, pIdx) => `
                          <tr style="border-bottom: 1px solid #f1f5f9;">
                            <td style="padding: 8px 12px; font-weight: 700; color: #b45309;">
                              ${this.formatDnNo(p.payment_no || String(pIdx + 1))}
                            </td>
                            <td style="padding: 8px 12px; font-size: 0.825rem; color: #475569;">
                              ${this.formatDate(p.payment_date)}
                            </td>
                            <td style="padding: 8px 12px; font-weight: 600; color: #1e293b;">
                              ${p.item_name || 'Chi phí quản lý'}
                            </td>
                            <td style="padding: 8px 12px; text-align: right; font-weight: 700; color: #d97706;">
                              ${this.formatCurrency(p.paid_amount || p.request_amount)}
                            </td>
                            <td style="padding: 8px 12px; font-size: 0.8rem; color: #64748b;">
                              ${p.note || (p.invoice_ref ? `Chứng từ: ${p.invoice_ref}` : '—')}
                            </td>
                            <td style="padding: 8px 12px; text-align: center;">
                              <div style="display: flex; gap: 4px; justify-content: center;">
                                <button class="button button-outline btn-edit-cpb-payment" data-pay-id="${p.id}" data-contract-id="${c.id}" style="padding: 2px 7px; height: 26px; font-size: 0.75rem; color: #d97706; border-color: #fde68a;" title="Sửa đợt chi">
                                  <i class="fa-solid fa-pen"></i>
                                </button>
                                <button class="button button-outline btn-delete-cpb-payment" data-pay-id="${p.id}" data-contract-id="${c.id}" style="padding: 2px 7px; height: 26px; font-size: 0.75rem; color: var(--danger); border-color: #fca5a5;" title="Xóa đợt chi">
                                  <i class="fa-solid fa-trash-can"></i>
                                </button>
                              </div>
                            </td>
                          </tr>
                        `).join('')}
                      </tbody>
                    </table>
                  `}
                </div>
              ` : ''}
            </div>
          `;
        }

        const cardStatusClass = this.isContractCanceled(c)
          ? ' card-status-cancel'
          : this.isContractCompleted(c)
          ? ' card-status-completed'
          : '';

        return `
          <div class="contract-group-wrapper${cardStatusClass}" data-contract-id="${c.id}">
            <!-- Card Hợp đồng -->
            <div class="contract-card-main" data-open-detail="${c.id}">
              <div class="contract-header">
                <div class="contract-header-left">
                  <div class="contract-no">
                    <span class="badge badge-contract-stt" style="background: #f1f5f9; color: #475569; border: 1px solid #cbd5e1; font-weight: 700; font-size: 0.8rem; padding: 2px 7px; border-radius: 4px;" title="Số thứ tự hợp đồng">#${index + 1}</span>
                    <span class="badge" style="background: #f8fafc; color: #334155; border: 1px solid #cbd5e1; font-weight: 600; font-size: 0.78rem; padding: 2px 7px; border-radius: 4px;" title="Ngày ký hợp đồng"><i class="fa-solid fa-calendar-check" style="color: #0284c7; margin-right: 4px;"></i>${this.formatDate(c.signing_date)}</span>
                    ${c.category ? `<span class="badge" style="background: #eef2ff; color: #4338ca; border: 1px solid #c7d2fe; font-weight: 600;"><i class="fa-solid fa-tag"></i> ${c.category}</span>` : ''}
                    <i class="fa-solid fa-file-signature"></i>
                    <span class="contract-no-text">${c.contract_no || c.id}</span>
                    ${this.getContractStatusBadgeHtml(c.status)}
                  </div>
                  <div class="contract-title">${c.scope_of_work || 'Hợp đồng thực hiện dự án'}</div>
                </div>

                <div class="contract-header-right">
                  <button class="button button-outline btn-move-contract-action" data-move-cid="${c.id}" title="Di chuyển thành Phụ lục / Hợp đồng con">
                    <i class="fa-solid fa-folder-tree" style="color: #0ea5e9;"></i>
                  </button>
                  <button class="button button-outline btn-clone-contract-action" data-clone-cid="${c.id}" title="Sao chép Hợp đồng này">
                    <i class="fa-solid fa-copy" style="color: #6366f1;"></i>
                  </button>
                  <button class="button button-outline btn-delete-contract-action" data-del-cid="${c.id}" title="Xóa Hợp đồng này">
                    <i class="fa-solid fa-trash-can"></i>
                  </button>
                  <div class="contract-val-block">
                    <span class="contract-val-label">Giá trị Hợp đồng</span>
                    <div class="contract-val-amount">
                      ${this.formatCurrency(stats.totalSigned)}
                    </div>
                    ${directChildren.length > 0 ? `<div class="contract-val-sub">(Đã giao ${directChildren.length} PL: ${this.formatCurrency(stats.appendixSum)})</div>` : ''}
                    ${stats.additiveAppendixSum > 0 ? `<div class="contract-val-sub" style="color: #059669; font-weight: 600;">(+${this.formatCurrency(stats.additiveAppendixSum)} PL phát sinh)</div>` : ''}
                    ${c.exchange_rate && c.exchange_rate !== 1 ? `<div class="contract-val-sub" style="color: #64748b;">${this.formatNumberWithDots(c.contract_val)} nguyên tệ (TG: ${c.exchange_rate})</div>` : ''}
                  </div>
                </div>
              </div>

              <div class="contract-meta" style="display: flex; flex-direction: column; gap: 4px; align-items: flex-start;">
                <div>
                  <i class="fa-solid fa-handshake"></i> Bên A:
                  ${c.tax_code_a ? ` <span class="badge" style="font-size: 0.72rem; background: #f0fdf4; color: #15803d; border: 1px solid #bbf7d0; padding: 1px 5px;"><i class="fa-solid fa-barcode"></i> MST: ${c.tax_code_a}</span>` : ''}
                  <strong>${c.company_a || 'Chủ đầu tư'}</strong>
                  ${c.code_a ? ` <span class="badge" style="font-size: 0.68rem; background: #e0f2fe; color: #0369a1; padding: 1px 5px; font-family: monospace;">${c.code_a}</span>` : ''}
                </div>
                <div style="display: flex; flex-wrap: wrap; align-items: center; gap: 4px;">
                  <span>
                    <i class="fa-solid fa-building"></i> Bên B:
                    ${c.tax_code ? ` <span class="badge" style="font-size: 0.72rem; background: #ecfdf5; color: #047857; border: 1px solid #a7f3d0; padding: 1px 5px;"><i class="fa-solid fa-barcode"></i> MST: ${c.tax_code}</span>` : ''}
                    <strong>${c.company_b || 'Đơn vị thực hiện'}</strong>
                    ${c.code_b || c.company_code ? ` <span class="badge" style="font-size: 0.68rem; background: #f1f5f9; color: #475569; padding: 1px 5px; font-family: monospace;">${c.code_b || c.company_code}</span>` : ''}
                    ${c.company_b2 ? ` & ${c.tax_code_b2 ? `<span class="badge" style="font-size: 0.72rem; background: #ecfdf5; color: #047857; border: 1px solid #a7f3d0; margin-right: 4px; padding: 1px 5px;"><i class="fa-solid fa-barcode"></i> MST: ${c.tax_code_b2}</span>` : ''}<strong>${c.company_b2}</strong>${c.code_b2 ? ` <span class="badge" style="font-size: 0.68rem; background: #f1f5f9; color: #475569; padding: 1px 5px; font-family: monospace;">${c.code_b2}</span>` : ''} <span class="badge" style="font-size: 0.68rem; background: #e0e7ff; color: #4338ca; padding: 1px 5px; vertical-align: middle;">Liên danh</span>` : ''}
                  </span>
                  ${this.renderLinkedContractButtonsHtml(c, { withPrefix: true })}
                </div>
              </div>

              <div class="contract-stats">
                <div class="contract-stat-item">
                  <span class="contract-stat-label">Tổng số phụ lục</span>
                  <span class="contract-stat-val" style="color: var(--primary);">${stats.totalAppendixNoPkgCount} phụ lục</span>
                </div>
                <div class="contract-stat-item">
                  <span class="contract-stat-label">Đợt giải ngân (ĐN)</span>
                  <span class="contract-stat-val">${stats.ipcCount} đợt</span>
                </div>
                <div class="contract-stat-item">
                  <span class="contract-stat-label">Đã giải ngân (${stats.paymentRate}%)</span>
                  <span class="contract-stat-val" style="color: var(--success);">${this.formatCurrency(stats.totalPaid)}</span>
                </div>
                <div class="contract-stat-item">
                  <span class="contract-stat-label">Chênh lệch / Công nợ</span>
                  <span class="contract-stat-val" style="color: ${stats.remaining > 0 ? 'var(--danger)' : 'var(--text-main)'};">
                    ${this.formatCurrency(stats.remaining)}
                  </span>
                </div>
              </div>
            </div>

            <!-- Thanh Accordion Cây Phụ lục -->
            ${
              directChildren.length > 0
                ? `
              <div class="accordion-toggle-bar" data-toggle-appendix="${c.id}">
                <span>
                  <i class="fa-solid ${isExpanded ? 'fa-folder-open' : 'fa-folder'}"></i>
                  <span>${isExpanded ? 'Thu gọn' : 'Xem danh sách'} <strong>${directChildren.length} Phụ lục Hợp đồng</strong></span>
                </span>
                <i class="fa-solid ${isExpanded ? 'fa-chevron-up' : 'fa-chevron-down'}"></i>
              </div>

              ${
                isExpanded
                  ? `
                <div class="appendix-table-container">
                  <table class="appendix-grid-table">
                    <thead>
                      <tr>
                        <th class="col-app-no">Số hiệu PL</th>
                        <th class="col-app-scope">Nội dung / Phạm vi công việc</th>
                        <th class="col-app-status">Tình trạng</th>
                        <th class="col-app-val">Giá trị ký kết</th>
                        <th class="col-app-paid">Đã giải ngân</th>
                        <th class="col-app-linked" style="min-width: 150px;">HĐ liên kết</th>
                      </tr>
                    </thead>
                    <tbody>
                      ${this.renderAppendixRowsHierarchical(c.id)}
                    </tbody>
                  </table>
                </div>
              `
                  : ''
              }
            `
                : ''
            }
          </div>
        `;
      })
      .join('');

    // Bắt sự kiện Toggle Cây phụ lục / Danh sách đợt chi CPB
    container.querySelectorAll('[data-toggle-appendix]').forEach((toggleBar) => {
      toggleBar.addEventListener('click', (e) => {
        e.stopPropagation();
        const cid = toggleBar.getAttribute('data-toggle-appendix');
        if (this.expandedContracts.has(cid)) {
          this.expandedContracts.delete(cid);
        } else {
          this.expandedContracts.add(cid);
        }
        this.render();
      });
    });

    // Bắt sự kiện Click vào nút Di chuyển Hợp đồng / Phụ lục
    container.querySelectorAll('.btn-move-contract-action').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const cid = btn.getAttribute('data-move-cid');
        if (cid) this.openMoveContractModal(cid);
      });
    });

    // Bắt sự kiện Click vào nút Sao chép HĐ
    container.querySelectorAll('.btn-clone-contract-action').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const cid = btn.getAttribute('data-clone-cid');
        this.openCloneContractModal(cid);
      });
    });

    // Bắt sự kiện Click vào nút Xóa Hợp đồng
    container.querySelectorAll('.btn-delete-contract-action').forEach((btn) => {
      btn.addEventListener('click', async (e) => {
        e.stopPropagation();
        const cid = btn.getAttribute('data-del-cid');
        if (cid) await this.deleteContract(cid);
      });
    });

    // Bắt sự kiện Thêm Đợt chi cho CPB
    container.querySelectorAll('.btn-add-cpb-payment').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const cid = btn.getAttribute('data-cpb-id');
        const cpbContract = this.contracts.find((c) => c.id === cid);
        if (cpbContract) this.openPaymentEntryModal(cpbContract);
      });
    });

    // Bắt sự kiện Sửa thông tin Chi phí Ban (CPB)
    container.querySelectorAll('.btn-edit-cpb-action').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const cid = btn.getAttribute('data-cpb-id');
        const cpbContract = this.contracts.find((c) => c.id === cid);
        if (cpbContract) this.openCreateCPBModal(cpbContract);
      });
    });

    // Bắt sự kiện Xóa Chi phí Ban (CPB)
    container.querySelectorAll('.btn-delete-cpb-action').forEach((btn) => {
      btn.addEventListener('click', async (e) => {
        e.stopPropagation();
        const cid = btn.getAttribute('data-cpb-id');
        await this.deleteCPB(cid);
      });
    });

    // Bắt sự kiện Sửa Đợt chi của CPB
    container.querySelectorAll('.btn-edit-cpb-payment').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const payId = btn.getAttribute('data-pay-id');
        const cid = btn.getAttribute('data-contract-id');
        const payment = this.payments.find((p) => p.id === payId);
        const cpbContract = this.contracts.find((c) => c.id === cid);
        if (payment && cpbContract) this.openEditPaymentModal(payment, cpbContract);
      });
    });

    // Bắt sự kiện Xóa Đợt chi của CPB
    container.querySelectorAll('.btn-delete-cpb-payment').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const payId = btn.getAttribute('data-pay-id');
        const payment = this.payments.find((p) => p.id === payId);
        if (!payment) return;

        this.showConfirmDialog({
          title: 'Xóa đợt chi?',
          message: `Bạn có chắc chắn muốn xóa đợt chi <strong>"${payment.item_name || payment.payment_no}"</strong> (${this.formatCurrency(payment.paid_amount || payment.request_amount)}) không?`,
          confirmText: 'Xóa vĩnh viễn',
          confirmType: 'danger',
          onConfirm: async () => {
            await this.deletePaymentSafe(payId);
            await this.loadData();
            this.render();
            await this.syncToLocalFile();
            this.showToast('Đã xóa đợt chi thành công!', 'success');
          },
        });
      });
    });

    // Bắt sự kiện Click vào HĐ gốc hoặc Phụ lục
    container.querySelectorAll('[data-open-detail]').forEach((el) => {
      el.addEventListener('click', (e) => {
        if (
          e.target.closest('[data-toggle-appendix]') ||
          e.target.closest('.btn-move-contract-action') ||
          e.target.closest('.btn-clone-contract-action') ||
          e.target.closest('.btn-delete-contract-action') ||
          e.target.closest('.btn-jump-linked-contract') ||
          e.target.closest('.btn-add-cpb-payment') ||
          e.target.closest('.btn-edit-cpb-action') ||
          e.target.closest('.btn-delete-cpb-action') ||
          e.target.closest('.btn-edit-cpb-payment') ||
          e.target.closest('.btn-delete-cpb-payment')
        ) return;
        const targetId = el.getAttribute('data-open-detail');
        this.openContractDetail(targetId);
      });
    });
  }

  /**
   * Render các dòng phụ lục theo cấp bậc phân tầng rõ ràng:
   * Level 1: APP-05, APP-06...
   * Level 2 (Con của APP-06): PKG-02, PKG-03 thụt lề có icon rõ ràng
   */
  renderAppendixRowsHierarchical(parentId, indentLevel = 0) {
    const children = this.getDirectChildren(parentId);
    if (children.length === 0) return '';

    // Sắp xếp phụ lục con theo ngày ký từ sớm đến muộn
    children.sort((a, b) => {
      const dateA = this.parsePaymentDateObj(a.signing_date || a.created_at);
      const dateB = this.parsePaymentDateObj(b.signing_date || b.created_at);
      const timeA = dateA ? dateA.getTime() : 0;
      const timeB = dateB ? dateB.getTime() : 0;

      if (timeA && timeB) {
        if (timeA !== timeB) return timeA - timeB;
      } else if (timeA && !timeB) {
        return -1;
      } else if (!timeA && timeB) {
        return 1;
      }

      const codeA = String(a.display_no || a.id || '').trim();
      const codeB = String(b.display_no || b.id || '').trim();
      return codeA.localeCompare(codeB, 'vi', { numeric: true, sensitivity: 'base' });
    });

    return children
      .map((child) => {
        const childStats = this.calculateTotals(child);
        const subChildren = this.getDirectChildren(child.id);
        const hasSub = subChildren.length > 0;
        const indentPx = indentLevel * 20;

        const linkedHtml = this.renderLinkedContractButtonsHtml(child, { compact: true });

        let rowHtml = `
          <tr class="appendix-row-clickable" data-open-detail="${child.id}" title="Bấm để vào quản lý riêng ${child.contract_no}">
            <td class="col-app-no" style="padding-left: ${14 + indentPx}px;">
              ${indentLevel > 0 ? '<span style="color: var(--primary); margin-right: 4px;">↳</span>' : '<span style="color: var(--text-muted); margin-right: 4px;">↳</span>'}
              <strong>${child.contract_no}</strong>
            </td>
            <td class="col-app-scope">
              ${hasSub ? '<strong>' + child.scope_of_work + '</strong>' : child.scope_of_work || 'Phụ lục hợp đồng'}
            </td>
            <td class="col-app-status">
              ${this.getContractStatusBadgeHtml(child.status)}
            </td>
            <td class="col-app-val">
              ${this.formatCurrency(this.calculateTotals(child).totalSigned)}
              ${this.getAppendixAdditiveBadgeHtml(child)}
            </td>
            <td class="col-app-paid">${this.formatCurrency(childStats.totalPaid)}</td>
            <td class="col-app-linked">${linkedHtml}</td>
          </tr>
        `;

        // Nếu mục này có các gói con (như APP-06 có PKG-02, PKG-03) thì đệ quy render ngay bên dưới
        if (hasSub) {
          rowHtml += this.renderAppendixRowsHierarchical(child.id, indentLevel + 1);
        }

        return rowHtml;
      })
      .join('');
  }

  /**
   * Lấy nội dung diễn giải thanh toán thông minh từ dữ liệu CPMS Plus:
   * Ưu tiên cột 15 (PaymentRef) chuẩn CPMS, kế tiếp là cột 6 (ItemName),
   * tiếp đến là Ghi chú (Note) và số đợt nếu cả hai đều rỗng.
   */
  getPaymentContent(p) {
    if (!p) return '';
    const ref = (p.payment_ref !== undefined && p.payment_ref !== null) ? String(p.payment_ref).trim() : '';
    const name = (p.item_name !== undefined && p.item_name !== null) ? String(p.item_name).trim() : '';
    const note = (p.note !== undefined && p.note !== null) ? String(p.note).trim() : '';

    if (ref && !/^đợt\s*thanh\s*toán$/i.test(ref)) return ref;
    if (name && !/^đợt\s*thanh\s*toán$/i.test(name)) return name;
    if (ref) return ref;
    if (name) return name;
    if (note) return note;

    const noStr = String(p.payment_no || p.item_index || '').trim().replace(/^ĐN[-_\s]*/i, '').replace(/^DN[-_\s]*/i, '');
    return noStr ? `Đợt thanh toán số ${noStr}` : 'Đợt thanh toán';
  }

  // ==========================================
  // CHI TIẾT HỢP ĐỒNG HOẶC PHỤ LỤC (4 PHÂN KHU)
  // ==========================================
  openContractDetail(contractId) {
    const contract = this.contracts.find((c) => c.id === contractId);
    if (!contract) return;

    this.selectedContract = contract;
    const isMain = !contract.parent_id;
    const parentContract = !isMain ? this.contracts.find((c) => c.id === contract.parent_id) : null;

    const stats = this.calculateTotals(contract);
    const directChildren = this.getDirectChildren(contract.id);
    const realPayments = this.getRealPayments(contract.id);
    const docs = this.getDocuments(contract.id);

    // Chuẩn hóa ngày nhận & ngày hoàn thành: Riêng Contract và APP thì ngày nhận và ngày hoàn thành là ngày ký
    docs.forEach((d) => {
      d.received_date = this.getDocReceivedDate(d, contract);
    });

    // Sắp xếp thứ tự hồ sơ theo ngày hoàn thành (hồ sơ chưa HT xếp theo ngày nhận ở cuối)
    docs.sort((a, b) => {
      const doneA = this.parsePaymentDateObj(this.getDocCompletedDate(a, contract))?.getTime() || 0;
      const doneB = this.parsePaymentDateObj(this.getDocCompletedDate(b, contract))?.getTime() || 0;
      if (doneA && doneB) {
        if (doneA !== doneB) return doneA - doneB;
      } else if (doneA && !doneB) {
        return -1;
      } else if (!doneA && doneB) {
        return 1;
      } else {
        const recA = this.parsePaymentDateObj(a.received_date || a.start_date)?.getTime() || 0;
        const recB = this.parsePaymentDateObj(b.received_date || b.start_date)?.getTime() || 0;
        if (recA !== recB) return recA - recB;
      }
      return String(a.id || '').localeCompare(String(b.id || ''));
    });

    // Sắp xếp các đợt giải ngân theo ngày thanh toán hoặc item_index
    realPayments.sort((a, b) => {
      const dateA = this.parsePaymentDateObj(a.payment_date)?.getTime() || 0;
      const dateB = this.parsePaymentDateObj(b.payment_date)?.getTime() || 0;
      return dateA - dateB;
    });

    // 1. Tính tổng các cột cho Bảng thu chi (Tab 3)
    let dnTotalActual = 0;
    let dnTotalAccepted = 0;
    let dnTotalRequested = 0;
    let dnTotalPaid = 0;
    let totalAdvance = 0;
    let advanceCount = 0;

    realPayments.forEach((p) => {
      dnTotalActual += this.getPaymentVnd(p, 'actual_volume');
      dnTotalAccepted += this.getPaymentVnd(p, 'accepted_vol');
      dnTotalRequested += this.getPaymentVnd(p, 'request_amount');
      dnTotalPaid += this.getPaymentVnd(p, 'paid_amount');
    });

    // Tính tổng Tạm ứng trên toàn bộ cây hợp đồng + phụ lục con (khớp với stats.totalPaid, không cộng lặp)
    const activeFamilySet = new Set(
      this.getAllDescendantIds(contract.id).filter((fid) => {
        const fc = this.contracts.find((x) => x.id === fid);
        return !fc || !this.isContractOrAncestorCanceled(fc);
      })
    );
    this.payments.forEach((p) => {
      if (!p.is_header && activeFamilySet.has(p.contract_id) && this.isAdvancePayment(p)) {
        totalAdvance += this.getPaymentVnd(p, 'paid_amount');
        advanceCount++;
      }
    });
    const dnTotalRemaining = dnTotalRequested - dnTotalPaid;

    // 2. Căn cứ vẽ Dashboard (Tab 4): Với những HĐ không có giá trị (totalSigned = 0), lấy Giá trị nghiệm thu để làm căn cứ
    const hasSignedVal = stats.totalSigned > 0;
    const baseTarget = hasSignedVal 
      ? stats.totalSigned 
      : (stats.totalAccepted > 0 ? stats.totalAccepted : (stats.totalPaid > 0 ? stats.totalPaid : 0));
    const isZeroContract = !hasSignedVal && stats.totalAccepted > 0;

    const paidVolume = Math.max(0, stats.totalPaid - totalAdvance);
    const paidRate = baseTarget > 0 ? Math.min(100, Math.round((stats.totalPaid / baseTarget) * 1000) / 10) : 0;
    const advanceRate = baseTarget > 0 ? Math.min(100, Math.round((totalAdvance / baseTarget) * 1000) / 10) : 0;
    const payVolumeRate = baseTarget > 0 ? Math.min(100, Math.round((paidVolume / baseTarget) * 1000) / 10) : 0;
    const acceptedRate = baseTarget > 0 ? Math.min(100, Math.round((stats.totalAccepted / baseTarget) * 1000) / 10) : 0;
    const remainingRate = baseTarget > 0 ? Math.round((Math.max(0, stats.remaining) / baseTarget) * 1000) / 10 : 0;

    // Danh sách phân loại hồ sơ duy nhất để lọc
    const docCategories = [...new Set(docs.map((d) => (d.category || 'Hồ sơ').trim()).filter(Boolean))].sort();
    const docCatCount = {};
    docs.forEach((d) => {
      const cat = (d.category || 'Hồ sơ').trim();
      docCatCount[cat] = (docCatCount[cat] || 0) + 1;
    });

    let modal = document.getElementById('contract-detail-modal');
    if (!modal) {
      modal = document.createElement('div');
      modal.id = 'contract-detail-modal';
      modal.className = 'modal-overlay';
      document.body.appendChild(modal);
    }
    modal.dataset.currentContractId = contract.id;

    modal.innerHTML = `
      <div class="modal-container contract-detail-dialog" style="height: 88vh; max-height: 88vh; display: flex; flex-direction: column;">
        <!-- Modal Header kèm Breadcrumb -->
        <div class="modal-header contract-detail-header" style="flex-shrink: 0; display: flex; justify-content: space-between; align-items: flex-start; gap: 12px 16px; padding: 12px 16px;">
          <div class="contract-detail-header-info" style="flex: 1 1 0%; min-width: 0;">
            ${
              !isMain && parentContract
                ? `
              <div class="modal-breadcrumb" style="margin-bottom: 4px;">
                <span class="breadcrumb-link" id="btn-back-to-parent" data-parent-id="${parentContract.id}">
                  <i class="fa-solid fa-arrow-left"></i> ${parentContract.contract_no || parentContract.id} (${parentContract.parent_id ? 'Phụ lục cha' : 'Hợp đồng gốc'})
                </span>
                <span>/</span>
                <span><strong>${contract.contract_no}</strong></span>
              </div>
            `
                : ''
            }
            <div style="display: flex; align-items: center; gap: 8px; flex-wrap: wrap;">
              <h2 style="font-size: 1.25rem; font-weight: 800; margin: 0; color: #0f172a;">
                ${isMain ? '' : '<span style="color: var(--primary);">[' + (directChildren.length > 0 ? 'Phụ lục cha' : 'Phụ lục / Gói con') + ']</span> '}
                ${contract.contract_no || contract.id}
              </h2>
              <span class="badge ${contract.group === 'A' ? 'badge-primary' : 'badge-warning'}">Nhóm ${contract.group}</span>
              ${contract.category ? `<span class="badge" style="background: #eef2ff; color: #4f46e5; border: 1px solid #c7d2fe; font-weight: 600;"><i class="fa-solid fa-tag"></i> ${contract.category}</span>` : ''}
              ${this.getContractStatusBadgeHtml(contract.status)}
            </div>
            ${contract.scope_of_work ? `<p style="font-size: 0.94rem; font-weight: 700; color: var(--primary); background: rgba(37, 99, 235, 0.08); border-left: 3px solid var(--primary); padding: 5px 10px; border-radius: 6px; margin: 6px 0 0 0; line-height: 1.45; word-break: break-word;">${contract.scope_of_work}</p>` : ''}
          </div>
          <div class="contract-detail-header-actions" style="flex: 0 0 auto; display: flex; align-items: center; gap: 6px; flex-wrap: wrap; justify-content: flex-end; margin-left: auto; margin-top: 2px;">
            <button id="btn-move-current-contract" class="button button-outline" style="font-size: 0.85rem; padding: 6px 10px; display: inline-flex; align-items: center; gap: 5px;" title="Di chuyển thành Hợp đồng gốc hoặc Phụ lục / Gói con">
              <i class="fa-solid fa-folder-tree" style="color: #0ea5e9;"></i> Di chuyển
            </button>
            <button id="btn-clone-current-contract" class="button button-outline" style="font-size: 0.85rem; padding: 6px 10px;" title="Sao chép hợp đồng này">
              <i class="fa-solid fa-copy" style="color: #6366f1;"></i>
            </button>
            <button id="btn-edit-contract-info" class="button button-outline" style="font-size: 0.8rem; padding: 6px 12px; display: inline-flex; align-items: center; gap: 5px;">
              <i class="fa-solid fa-pen-to-square"></i> Sửa thông tin
            </button>
            <button id="btn-delete-current-contract" class="button button-outline btn-delete-contract-action" title="Xóa Hợp đồng này" style="padding: 6px 10px;">
              <i class="fa-solid fa-trash-can"></i>
            </button>
            <button id="btn-close-modal" class="button button-outline" style="padding: 6px 12px;" title="Đóng popup"><i class="fa-solid fa-xmark"></i></button>
          </div>
        </div>

        <!-- 4 TABS NGHIỆP VỤ & BỘ LỌC PHÂN LOẠI HỒ SƠ -->
        <div class="modal-nav-wrap" style="flex-shrink: 0; padding: 0 16px; background: #fff; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 6px 12px;">
          <div class="tab-nav" style="margin-bottom: 0; display: flex; flex-wrap: nowrap; overflow-x: auto; max-width: 100%; scrollbar-width: none; flex: 1 1 auto; min-width: 0;">
            <button class="tab-btn active modal-tab-btn" data-target="m-tab-info">
              <i class="fa-solid fa-circle-info"></i> 1. Thông tin ${isMain ? 'Hợp đồng' : 'Phụ lục'}
            </button>
            <button class="tab-btn modal-tab-btn" data-target="m-tab-docs">
              <i class="fa-solid fa-folder-closed"></i> 2. Hồ sơ <span class="modal-tab-badge" id="modal-tab-docs-count">${docs.length}</span>
            </button>
            <button class="tab-btn modal-tab-btn" data-target="m-tab-ipc">
              <i class="fa-solid fa-money-bill-wave"></i> 3. Giải ngân <span class="modal-tab-badge">${realPayments.length} đợt</span>
            </button>
            <button class="tab-btn modal-tab-btn" data-target="m-tab-dash">
              <i class="fa-solid fa-chart-pie"></i> 4. Dashboard & Báo cáo
            </button>
          </div>
          <!-- Bộ lọc phân loại hồ sơ (Hiển thị ngay vị trí user yêu cầu khi vào tab Hồ sơ) -->
          <div id="docs-category-filter-wrap" style="display: none; align-items: center; gap: 6px; flex-shrink: 0; padding: 4px 0;">
            <label for="select-doc-category-filter" style="font-size: 0.78rem; font-weight: 600; color: #64748b; margin: 0; white-space: nowrap; display: flex; align-items: center; gap: 4px;">
              <i class="fa-solid fa-filter" style="color: var(--primary);"></i> Phân loại:
            </label>
            <select id="select-doc-category-filter" class="form-control" style="font-size: 0.78rem; padding: 2px 8px; height: 30px; border-radius: 6px; min-width: 170px; background: #fff; cursor: pointer; border-color: #cbd5e1;">
              <option value="">Tất cả phân loại (${docs.length})</option>
              ${docCategories.map((cat) => `<option value="${cat}">${cat} (${docCatCount[cat] || 0})</option>`).join('')}
            </select>
          </div>
        </div>

        <div class="modal-body" style="flex: 1 1 0; min-height: 0; overflow-y: auto; padding: 20px;">
          <!-- PHÂN KHU 1: THÔNG TIN -->
          <div id="m-tab-info" class="modal-tab-pane">
            <div class="card" style="margin-bottom: 16px; padding: 14px 16px;">
              <h3 class="card-title" style="font-size: 0.9rem; margin-bottom: 10px;"><i class="fa-solid fa-file-contract"></i> Thông tin ${isMain ? 'Hợp đồng' : 'Phụ lục'}</h3>

              <!-- Hàng 1: Thông tin chung & Giá trị (lưới 3 cột cân đối) -->
              <div style="display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 10px 16px; font-size: 0.8rem; padding-bottom: 10px; border-bottom: 1px dashed var(--border-color);">
                <div>
                  <div style="font-size: 0.72rem; font-weight: 600; color: var(--text-muted); margin-bottom: 2px;">Số hiệu chính thức</div>
                  <div style="font-weight: 700; color: var(--primary); word-break: break-word;">${contract.contract_no}</div>
                </div>
                <div>
                  <div style="font-size: 0.72rem; font-weight: 600; color: var(--text-muted); margin-bottom: 2px;">Loại hợp đồng</div>
                  <div><span class="badge" style="background: #eef2ff; color: #4f46e5; border: 1px solid #c7d2fe; font-weight: 600; font-size: 0.72rem;"><i class="fa-solid fa-tag"></i> ${contract.category || 'Chưa phân loại'}</span></div>
                </div>
                <div>
                  <div style="font-size: 0.72rem; font-weight: 600; color: var(--text-muted); margin-bottom: 2px;">Tình trạng</div>
                  <div>${this.getContractStatusBadgeHtml(contract.status)}</div>
                </div>

                <div>
                  <div style="font-size: 0.72rem; font-weight: 600; color: var(--text-muted); margin-bottom: 2px;">Ngày ký kết</div>
                  <div style="font-weight: 600; color: var(--text-main);">${this.formatDate(contract.signing_date)}</div>
                </div>
                <div>
                  <div style="font-size: 0.72rem; font-weight: 600; color: var(--text-muted); margin-bottom: 2px;">Thời hạn kết thúc</div>
                  <div style="font-weight: 600; color: var(--text-main);">${contract.end_date ? this.formatDate(contract.end_date) : '—'}</div>
                </div>
                <div>
                  <div style="font-size: 0.72rem; font-weight: 600; color: var(--text-muted); margin-bottom: 2px;">Giá trị ký kết Hợp đồng</div>
                  <div style="font-weight: 700; color: var(--primary);">
                    ${this.formatCurrency(stats.baseVal)}
                    ${contract.exchange_rate && contract.exchange_rate !== 1 ? `<small style="font-weight: normal; color: var(--text-muted); display: block; font-size: 0.72rem;">(${this.formatNumberWithDots(contract.contract_val)} nguyên tệ × Tỷ giá ${contract.exchange_rate})</small>` : ''}
                    ${!isMain ? (this.isAppendixCountedInParent(contract, parentContract) ? `<span class="badge badge-success" style="font-size: 0.68rem; margin-top: 2px; display: inline-block;"><i class="fa-solid fa-plus-circle"></i> Có cộng dồn vào HĐ gốc</span>` : `<span class="badge" style="font-size: 0.68rem; margin-top: 2px; display: inline-block; background: #f1f5f9; color: #64748b;"><i class="fa-solid fa-circle-info"></i> Không cộng dồn vào HĐ gốc</span>`) : ''}
                  </div>
                </div>
                ${
                  isMain && directChildren.length > 0
                    ? `<div>
                        <div style="font-size: 0.72rem; font-weight: 600; color: var(--text-muted); margin-bottom: 2px;">Tổng giá trị Phụ lục đã giao</div>
                        <div style="font-weight: 700; color: #0284c7;">${this.formatCurrency(stats.appendixSum)}</div>
                      </div>`
                    : ''
                }
                ${
                  contract.linked_contract_id
                    ? `<div style="grid-column: 1 / -1;">
                        <div style="font-size: 0.72rem; font-weight: 600; color: var(--text-muted); margin-bottom: 3px;">Hợp đồng liên kết tương tự</div>
                        <div style="display: flex; flex-wrap: wrap; gap: 4px;">
                          ${this.renderLinkedContractButtonsHtml(contract)}
                        </div>
                      </div>`
                    : ''
                }
              </div>

              <!-- Hàng 2: Các bên ký kết hợp đồng (Bên A liệt kê xuống -> Bên B liệt kê xuống) -->
              <div style="display: flex; flex-direction: column; gap: 10px; font-size: 0.8rem; padding-top: 12px;">
                <!-- KHỐI BÊN A -->
                <div style="background: rgba(37, 99, 235, 0.06); border: 1px solid rgba(37, 99, 235, 0.24); border-left: 4px solid #2563eb; border-radius: 8px; padding: 10px 14px;">
                  <div style="font-weight: 700; font-size: 0.82rem; color: #1d4ed8; margin-bottom: 8px; display: flex; align-items: center; gap: 6px;">
                    <i class="fa-solid fa-building"></i> Bên A (Chủ đầu tư / Tổng thầu)
                  </div>
                  <div style="display: flex; flex-direction: column; gap: 5px;">
                    <div style="display: flex; gap: 8px; align-items: baseline;">
                      <span style="min-width: 130px; font-size: 0.74rem; font-weight: 600; color: var(--text-muted); flex-shrink: 0;">Đơn vị:</span>
                      <span style="color: var(--text-main); font-weight: 600;">${contract.company_a || '—'} ${contract.code_a ? `<span class="badge" style="background: #dbeafe; color: #1e40af; font-size: 0.7rem; margin-left: 4px;">${contract.code_a}</span>` : ''}</span>
                    </div>
                    <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 6px 16px;">
                      <div><span style="font-size: 0.74rem; font-weight: 600; color: var(--text-muted);">Mã số thuế:</span> <span style="color: var(--text-main); font-weight: 500;">${contract.tax_code_a || '—'}</span></div>
                      <div><span style="font-size: 0.74rem; font-weight: 600; color: var(--text-muted);">Người đại diện:</span> <span style="color: var(--text-main); font-weight: 500;">${contract.rep_a || '—'}</span></div>
                      <div><span style="font-size: 0.74rem; font-weight: 600; color: var(--text-muted);">Người liên hệ:</span> <span style="color: var(--text-main); font-weight: 500;">${contract.contact_person_a || '—'}</span></div>
                    </div>
                  </div>
                </div>

                <!-- KHỐI BÊN B -->
                <div style="background: rgba(245, 158, 11, 0.07); border: 1px solid rgba(245, 158, 11, 0.28); border-left: 4px solid #d97706; border-radius: 8px; padding: 10px 14px;">
                  <div style="font-weight: 700; font-size: 0.82rem; color: #b45309; margin-bottom: 8px; display: flex; align-items: center; gap: 6px;">
                    <i class="fa-solid fa-users-gear"></i> Bên B (${contract.group === 'A' ? 'Tổng thầu / Đơn vị thực hiện' : 'Nhà thầu phụ / Nhà cung cấp'})
                  </div>
                  <div style="display: flex; flex-direction: column; gap: 5px;">
                    <div style="display: flex; gap: 8px; align-items: baseline;">
                      <span style="min-width: 130px; font-size: 0.74rem; font-weight: 600; color: var(--text-muted); flex-shrink: 0;">${contract.company_b2 ? 'Nhà thầu B1 (Chính):' : 'Đơn vị:'}</span>
                      <span style="color: var(--text-main); font-weight: 600;">${contract.company_b || '—'} ${contract.code_b || contract.company_code ? `<span class="badge" style="background: #fef3c7; color: #92400e; font-size: 0.7rem; margin-left: 4px;">${contract.code_b || contract.company_code}</span>` : ''}</span>
                    </div>
                    <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 6px 16px;">
                      <div><span style="font-size: 0.74rem; font-weight: 600; color: var(--text-muted);">Mã số thuế:</span> <span style="color: var(--text-main); font-weight: 500;">${contract.tax_code || '—'}</span></div>
                      <div><span style="font-size: 0.74rem; font-weight: 600; color: var(--text-muted);">Người đại diện:</span> <span style="color: var(--text-main); font-weight: 500;">${contract.rep_b || '—'}</span></div>
                      <div><span style="font-size: 0.74rem; font-weight: 600; color: var(--text-muted);">Người liên hệ:</span> <span style="color: var(--text-main); font-weight: 500;">${contract.contact_person_b || '—'}</span></div>
                    </div>
                    ${
                      contract.company_b2
                        ? `<div style="margin-top: 6px; padding-top: 6px; border-top: 1px dashed rgba(217, 119, 6, 0.35); display: flex; flex-direction: column; gap: 5px;">
                            <div style="display: flex; gap: 8px; align-items: baseline;">
                              <span style="min-width: 130px; font-size: 0.74rem; font-weight: 600; color: var(--text-muted); flex-shrink: 0;">Nhà thầu B2 (Liên danh):</span>
                              <span style="color: var(--text-main); font-weight: 600;">${contract.company_b2} ${contract.code_b2 ? `<span class="badge" style="background: #fef3c7; color: #92400e; font-size: 0.7rem; margin-left: 4px;">${contract.code_b2}</span>` : ''}</span>
                            </div>
                            <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 6px 16px;">
                              <div><span style="font-size: 0.74rem; font-weight: 600; color: var(--text-muted);">Mã số thuế B2:</span> <span style="color: var(--text-main); font-weight: 500;">${contract.tax_code_b2 || '—'}</span></div>
                              <div><span style="font-size: 0.74rem; font-weight: 600; color: var(--text-muted);">Người đại diện B2:</span> <span style="color: var(--text-main); font-weight: 500;">${contract.rep_b2 || '—'}</span></div>
                              <div><span style="font-size: 0.74rem; font-weight: 600; color: var(--text-muted);">Người liên hệ B2:</span> <span style="color: var(--text-main); font-weight: 500;">${contract.contact_person_b2 || '—'}</span></div>
                            </div>
                          </div>`
                        : ''
                    }
                    <div style="margin-top: 6px; padding-top: 6px; border-top: 1px dashed rgba(217, 119, 6, 0.35); display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 6px 16px;">
                      <div><span style="font-size: 0.74rem; font-weight: 600; color: var(--text-muted);">Đơn vị thụ hưởng:</span> <span style="color: var(--text-main); font-weight: 500;">${contract.payee || contract.company_b || '—'}</span></div>
                      <div><span style="font-size: 0.74rem; font-weight: 600; color: var(--text-muted);">Tài khoản ngân hàng:</span> <span style="color: var(--text-main); font-weight: 500;">${contract.bank_account || '—'} ${contract.bank_name ? `<span style="color: var(--text-muted); font-size: 0.74rem;">(${contract.bank_name})</span>` : ''}</span></div>
                    </div>
                  </div>
                </div>
              </div>
            </div>

            <!-- Danh sách phụ lục / gói con trực tiếp -->
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; flex-wrap: wrap; gap: 8px;">
              <h3 style="font-size: 0.95rem; font-weight: 700;">
                <i class="fa-solid fa-layer-group"></i> ${isMain ? 'Danh sách Phụ lục trực tiếp' : 'Các Gói con trực thuộc'} (${directChildren.length})
              </h3>
              <button id="btn-add-appendix" class="button button-primary button-sm">
                <i class="fa-solid fa-plus"></i> ${isMain ? 'Thêm Phụ lục mới' : 'Thêm Gói con mới'}
              </button>
            </div>

            ${
              directChildren.length > 0
                ? `
              <div class="data-table-wrap" style="border: 1px solid #e2e8f0; border-radius: 6px; overflow-x: auto; background: #ffffff;">
                <table class="data-table" style="width: 100%; margin: 0;">
                  <thead>
                    <tr>
                      <th style="width: 120px; text-align: center;">Số hiệu</th>
                      <th style="text-align: center;">Nội dung / Phạm vi công việc</th>
                      <th style="width: 110px; text-align: center;">Tình trạng</th>
                      <th style="width: 160px; text-align: center;">Giá trị ký kết</th>
                      <th style="width: 120px; text-align: center;">Ngày ký</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${directChildren
                      .map(
                        (a) => `
                        <tr class="clickable-appendix-row" data-sub-id="${a.id}" style="cursor: pointer;" title="Bấm để vào quản lý riêng ${a.contract_no}">
                          <td><strong style="color: var(--primary);">${a.contract_no}</strong></td>
                          <td>${a.scope_of_work || '—'}</td>
                          <td style="text-align: center;">${this.getContractStatusBadgeHtml(a.status)}</td>
                          <td class="num-col" style="color: var(--primary); font-weight: 700;">
                            ${this.formatCurrency(this.calculateTotals(a).totalSigned)}
                            ${this.getAppendixAdditiveBadgeHtml(a, contract)}
                          </td>
                          <td style="text-align: center;">${this.formatDate(a.signing_date)}</td>
                        </tr>
                      `
                      )
                      .join('')}
                  </tbody>
                </table>
              </div>
            `
                : `
              <div style="text-align: center; padding: 22px; background: #f8fafc; border: 1px dashed var(--border-color); border-radius: var(--radius-md); color: var(--text-muted); font-size: 0.85rem;">
                <i class="fa-solid fa-file-circle-plus" style="font-size: 1.5rem; color: #94a3b8; margin-bottom: 6px; display: block;"></i>
                Chưa có ${isMain ? 'phụ lục' : 'gói con'} nào cho hợp đồng này.
                <div style="margin-top: 8px;">
                  <button id="btn-add-appendix-empty" class="button button-outline" style="font-size: 0.8rem; padding: 4px 12px;">
                    <i class="fa-solid fa-plus"></i> ${isMain ? 'Thêm Phụ lục ngay' : 'Thêm Gói con ngay'}
                  </button>
                </div>
              </div>
            `
            }
          </div>

          <!-- PHÂN KHU 2: HỒ SƠ RIÊNG -->
          <div id="m-tab-docs" class="modal-tab-pane hidden">
            <!-- Toolbar gọn gàng, bỏ vùng cây thư mục lớn -->
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; gap: 10px; flex-wrap: wrap;">
              <h3 style="font-size: 0.95rem; font-weight: 700; margin: 0; display: flex; align-items: center; gap: 8px;">
                <i class="fa-solid fa-list-check" style="color: var(--primary);"></i> Danh mục Hồ sơ & Chứng từ (<span id="doc-list-heading-count">${docs.length}</span>)
              </h3>
              <div style="display: flex; gap: 8px; align-items: center;">
                <button id="btn-add-document" class="button button-primary" style="font-size: 0.8rem; padding: 5px 12px; display: inline-flex; align-items: center; gap: 6px;">
                  <i class="fa-solid fa-plus"></i> Thêm Hồ sơ mới
                </button>
              </div>
            </div>

            <div class="data-table-wrap modal-sticky-table-wrap" style="border: 1px solid #e2e8f0; border-radius: 6px; overflow-x: auto; overflow-y: auto; max-height: calc(88vh - 175px); position: relative; background: #ffffff;">
              <table class="data-table" style="width: 100%; min-width: 880px; table-layout: fixed; margin: 0; font-size: 0.78rem;">
                <thead>
                  <tr>
                    <th style="width: 60px; padding: 7px 4px; text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Loại</th>
                    <th style="width: 130px; padding: 7px 5px; white-space: nowrap; text-align: center; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Số</th>
                    <th style="padding: 7px 8px; text-align: center; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Tiêu đề tài liệu</th>
                    <th style="width: 195px; padding: 7px 5px; text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Attachments</th>
                    <th id="th-sort-doc-date" style="width: 82px; padding: 7px 4px; text-align: center; white-space: nowrap; cursor: pointer; user-select: none; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);" title="Sắp xếp theo ngày hoàn thành (bấm để đảo chiều)">Ngày HT <i class="fa-solid fa-arrow-down-short-wide" style="font-size: 0.68rem; margin-left: 2px; color: var(--primary);"></i></th>
                    <th style="width: 108px; padding: 7px 5px; text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Tình trạng</th>
                    <th style="width: 150px; padding: 7px 6px; white-space: nowrap; text-align: center; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Tệp tin</th>
                    <th style="width: 98px; padding: 7px 4px; text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Thao tác</th>
                  </tr>
                </thead>
                <tbody>
                  ${
                    docs.length === 0
                      ? '<tr><td colspan="8" style="text-align:center; padding: 20px;">Chưa có hồ sơ nào. Bấm "+ Thêm Hồ sơ mới" để tạo.</td></tr>'
                      : docs
                          .map((d) => {
                            const cleanNote = String(d.notes || '').trim();
                            const escAttr = (s) => String(s || '').replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
                            const rowTitle = cleanNote
                              ? `Ghi chú: ${escAttr(cleanNote)}&#10;(Nhấp đúp để mở sửa hồ sơ)`
                              : 'Nhấp đúp để mở popup sửa hồ sơ';
                            const rawCompleted = this.getDocCompletedDate(d, contract);
                            const completedTime = this.parsePaymentDateObj(rawCompleted)?.getTime() || 0;
                            const displayDate = rawCompleted ? this.formatDate(rawCompleted) : '—';
                            const dateCellTitle = rawCompleted
                              ? `Ngày hoàn thành: ${this.formatDate(rawCompleted)}${d.received_date ? ` (Ngày nhận: ${this.formatDate(d.received_date)})` : ''}`
                              : `Chưa hoàn thành${d.received_date ? ` (Ngày nhận: ${this.formatDate(d.received_date)})` : ''}`;
                            const formatShortDocNo = (docNo, cat) => {
                              const raw = String(docNo || '').trim();
                              if (!raw) return '—';
                              if (String(cat || '').trim().toUpperCase() === 'CON') return raw;
                              if (raw.includes('.')) {
                                const parts = raw.split('.').filter(Boolean);
                                if (parts.length >= 2) {
                                  const last = parts[parts.length - 1];
                                  if (/^([A-Za-z]{1,2}|rev\d*|r\d+|v\d+)$/i.test(last)) {
                                    return `${parts[parts.length - 2]}.${last}`;
                                  }
                                  return last;
                                }
                              }
                              return raw;
                            };
                            const shortDocNo = formatShortDocNo(d.doc_no, d.category);
                            const isFullContractNo = String(d.category || '').trim().toUpperCase() === 'CON';
                            return `
                        <tr class="doc-item-row" data-doc-id="${d.id}" data-doc-category="${(d.category || 'Hồ sơ').trim()}" data-received-time="${completedTime}" style="cursor: pointer;" title="${rowTitle}">
                          <td style="padding: 6px 4px; text-align: center; white-space: nowrap; vertical-align: middle;"><div style="display: flex; justify-content: center; align-items: center;">${this.getDocumentCategoryBadgeHtml(d.category)}</div></td>
                          <td style="padding: 6px 5px; white-space: normal; word-break: break-word; line-height: 1.3; font-size: 0.76rem; color: var(--text-main); text-align: center; font-weight: ${isFullContractNo ? '500' : '700'};" title="${escAttr(d.doc_no || '—')}">${escAttr(shortDocNo)}</td>
                          <td style="padding: 6px 8px; vertical-align: middle;" title="${escAttr((d.title || '—') + (cleanNote ? '\nGhi chú: ' + cleanNote : ''))}">
                            <div style="display: flex; align-items: flex-start; gap: 6px;">
                              <div style="flex: 1; min-width: 0; display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; overflow: hidden; white-space: normal; line-height: 1.35; color: var(--text-main);">${d.title || '—'}</div>
                              ${cleanNote ? `<span style="flex-shrink: 0; margin-top: 1px; padding: 1px 5px; border-radius: 4px; background: rgba(245, 158, 11, 0.14); border: 1px solid rgba(245, 158, 11, 0.45); color: #f59e0b; font-size: 0.68rem; font-weight: 600;" title="Ghi chú: ${escAttr(cleanNote)}"><i class="fa-regular fa-note-sticky"></i></span>` : ''}
                            </div>
                          </td>
                          <td style="padding: 4px 5px; overflow: hidden;" title="${escAttr(d.supporting_docs || '')}">${this.formatAttachmentsHtml(d.supporting_docs, true)}</td>
                          <td style="padding: 5px 3px; text-align: center; white-space: nowrap;" title="${escAttr(dateCellTitle)}">${displayDate}</td>
                          <td style="padding: 5px 3px; text-align: center; white-space: nowrap;">${this.getDocumentStatusBadgeHtml(d.status)}</td>
                          <td style="padding: 4px 4px; overflow: hidden;">
                            <div style="display: flex; flex-direction: column; gap: 3px;">
                              <!-- Link Local thu gọn -->
                              ${(d.local_link || (!String(d.file_link || '').startsWith('http') && d.file_link)) ? `
                                <div style="display: flex; align-items: center; gap: 3px; font-size: 0.7rem;" title="${escAttr(d.local_link || d.file_link)}">
                                  <i class="fa-solid fa-file" style="color: var(--text-muted); font-size: 0.68rem; flex-shrink: 0;"></i>
                                  <span style="overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-family: monospace; font-size: 0.7rem; color: var(--text-main); flex: 1; min-width: 0;">
                                    ${this.getBaseName(d.local_link || d.file_link)}
                                  </span>
                                  <button class="button button-outline btn-copy-doc-local" data-path="${encodeURIComponent(d.local_link || d.file_link)}" style="padding: 0 3px; font-size: 0.62rem; border-color: var(--border-color); height: 17px; line-height: 1; flex-shrink: 0;" title="Sao chép đường dẫn file">
                                    <i class="fa-regular fa-copy"></i>
                                  </button>
                                </div>
                              ` : ''}
                              <!-- Link Drive Online thu gọn -->
                              ${(d.drive_link || (String(d.file_link || '').startsWith('http') && d.file_link)) ? `
                                <div>
                                  <a href="${d.drive_link || d.file_link}" target="_blank" style="padding: 1px 5px; font-size: 0.66rem; color: #0ea5e9; background: rgba(14, 165, 233, 0.14); border: 1px solid rgba(14, 165, 233, 0.4); border-radius: 3px; display: inline-flex; align-items: center; gap: 3px; text-decoration: none; height: 17px; line-height: 1;">
                                    <i class="fa-brands fa-google-drive" style="font-size: 0.66rem;"></i> Drive
                                  </a>
                                </div>
                              ` : ''}
                              ${(!d.local_link && !d.drive_link && !d.file_link) ? '<span style="color: #94a3b8; font-size: 0.72rem;">—</span>' : ''}
                            </div>
                          </td>
                          <td style="white-space: nowrap; text-align: center; padding: 4px 6px;">
                            <div style="display: flex; gap: 6px; align-items: center; justify-content: center;">
                              <!-- Mở tệp tin -->
                              <button class="button button-outline btn-open-doc-file" data-doc-id="${d.id}" style="padding: 5px 10px; min-width: 34px; height: 30px; font-size: 0.9rem; color: #0ea5e9; border-color: rgba(14, 165, 233, 0.45); background: rgba(14, 165, 233, 0.12); display: inline-flex; align-items: center; justify-content: center;" title="Mở file tài liệu này">
                                <i class="fa-solid fa-file-arrow-up"></i>
                              </button>
                              <!-- Mở thư mục -->
                              <button class="button button-outline btn-open-doc-folder" data-doc-id="${d.id}" style="padding: 5px 10px; min-width: 34px; height: 30px; font-size: 0.9rem; color: #f59e0b; border-color: rgba(245, 158, 11, 0.45); background: rgba(245, 158, 11, 0.12); display: inline-flex; align-items: center; justify-content: center;" title="Mở thư mục chứa file">
                                <i class="fa-solid fa-folder-open"></i>
                              </button>
                            </div>
                          </td>
                        </tr>
                      `;
                          })
                          .join('')
                  }
                </tbody>
              </table>
            </div>
          </div>

          <!-- PHÂN KHU 3: THANH TOÁN (PAYMENT LEDGER / IPC) ĐỒNG BỘ BẢNG THU CHI -->
          <div id="m-tab-ipc" class="modal-tab-pane hidden">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; flex-wrap: wrap; gap: 10px;">
              <div style="font-size: 0.82rem; color: var(--text-muted); display: flex; gap: 14px; flex-wrap: wrap; align-items: center;">
                <span><i class="fa-solid fa-building"></i> ${contract.group === 'A' ? 'Bên A' : 'Bên B'}: <strong>${contract.group === 'A' ? (contract.company_a || 'Chủ đầu tư') : (contract.company_b || 'Ban QLDA / Thầu phụ')}</strong></span>
                <span><i class="fa-solid fa-file-contract"></i> Giá trị HĐ: <strong>${this.formatMoneyPlain(stats.totalSigned)}</strong></span>
                <span><i class="fa-solid fa-circle-check" style="color: var(--success);"></i> Đã ${contract.group === 'A' ? 'thu' : 'thanh toán'}: <strong style="color: ${contract.group === 'A' ? 'var(--success)' : '#0891b2'};">${this.formatMoneyPlain(dnTotalPaid)}</strong></span>
                <span><i class="fa-solid fa-clock-rotate-left"></i> Còn lại: <strong style="color: ${dnTotalRemaining > 0 ? 'var(--danger)' : '#64748b'};">${this.formatMoneyPlain(dnTotalRemaining)}</strong></span>
              </div>
              <button id="btn-add-payment-entry" class="button button-primary" style="font-size: 0.8rem; padding: 5px 12px;">
                <i class="fa-solid fa-plus"></i> Thêm đợt TT
              </button>
            </div>

            <div class="data-table-wrap modal-sticky-table-wrap" style="border: 1px solid #e2e8f0; border-radius: 6px; overflow-x: auto; overflow-y: auto; max-height: calc(88vh - 175px); position: relative; background: #ffffff;">
              <table class="data-table disburse-detail-table" style="min-width: 1060px; width: 100%; margin: 0;">
                <thead>
                  <tr>
                    <th style="width: 55px; min-width: 55px; text-align: center; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Đợt TT</th>
                    <th style="width: 85px; min-width: 85px; text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Ngày TT</th>
                    <th style="width: 170px; max-width: 200px; min-width: 130px; text-align: center; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Nội dung thanh toán</th>
                    <th style="width: 140px; min-width: 135px; text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">KL hoàn thành</th>
                    <th style="width: 140px; min-width: 135px; text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">KL chấp nhận TT</th>
                    <th style="width: 140px; min-width: 135px; text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Đề nghị TT</th>
                    <th style="width: 140px; min-width: 135px; text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Đã ${contract.group === 'A' ? 'thu' : 'thanh toán'}</th>
                    <th style="width: 130px; min-width: 125px; text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Còn lại</th>
                    <th style="width: 70px; min-width: 70px; text-align: center; position: sticky; top: 0; z-index: 10; background: #f8fafc; box-shadow: 0 1px 2px rgba(0,0,0,0.06);">Thao tác</th>
                  </tr>
                </thead>
                <tbody>
                  ${
                    realPayments.length === 0
                      ? '<tr><td colspan="9" style="text-align:center; padding: 25px; color: #94a3b8;"><i class="fa-regular fa-folder-open" style="font-size: 1.5rem; display: block; margin-bottom: 6px;"></i>Chưa có đợt thanh toán nào. Bấm "+ Thêm đợt TT" để tạo mới.</td></tr>'
                      : realPayments
                          .map((p, idx) => {
                            const pRate = this.getPaymentRate(p);
                            const pActRaw = Number(p.actual_volume) || 0;
                            const pAccRaw = Number(p.accepted_vol) || 0;
                            const pReqRaw = Number(p.request_amount) || 0;
                            const pPaidRaw = Number(p.paid_amount) || 0;
                            const pActVnd = Math.round(pActRaw * pRate);
                            const pAccVnd = Math.round(pAccRaw * pRate);
                            const pReqVnd = Math.round(pReqRaw * pRate);
                            const pPaidVnd = Math.round(pPaidRaw * pRate);
                            const pRemVnd = pReqVnd - pPaidVnd;
                            const rawNo = String(p.payment_no || (idx + 1)).trim();
                            const cleanNo = rawNo.replace(/^ĐN[-_\s]*/i, '').replace(/^DN[-_\s]*/i, '') || String(idx + 1);
                            const safeContent = this.getPaymentContent(p);

                            return `
                        <tr class="payment-item-row" data-pay-id="${p.id}" style="cursor: pointer;" title="Nhấp đúp để chỉnh sửa đợt thanh toán">
                          <td style="text-align: center; font-weight: 700;">
                            <span style="background: #e0f2fe; color: #0369a1; padding: 2px 7px; border-radius: 4px; font-size: 0.74rem;">
                              ${cleanNo}
                            </span>
                          </td>
                          <td style="text-align: center; color: #475569; white-space: nowrap;">
                            ${this.formatDate(p.payment_date)}
                          </td>
                          <td style="max-width: 200px; word-break: break-word; line-height: 1.35; padding: 5px 8px;">
                            <span style="font-weight: 600; color: #1e293b;">${safeContent}</span>
                            ${p.invoice_ref ? `<span class="badge badge-primary" style="font-size: 0.68rem; margin-left: 4px; padding: 1px 5px;">HĐ: ${p.invoice_ref}</span>` : ''}
                            ${p.note ? `<div style="font-size: 0.72rem; color: #64748b; margin-top: 1px;"><i class="fa-regular fa-note-sticky"></i> ${p.note}</div>` : ''}
                            ${pRate !== 1 ? `<div style="font-size: 0.68rem; color: #64748b;">Tỷ giá TT: ${pRate}</div>` : ''}
                          </td>
                          <td style="text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; font-size: 0.77rem; padding: 5px 8px;">
                            ${this.formatMoneyPlain(pActVnd)}
                          </td>
                          <td style="text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; font-size: 0.77rem; padding: 5px 8px;">
                            ${this.formatMoneyPlain(pAccVnd)}
                          </td>
                          <td style="text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; font-weight: 600; font-size: 0.77rem; padding: 5px 8px;">
                            ${this.formatMoneyPlain(pReqVnd)}
                          </td>
                          <td style="text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; font-weight: 700; font-size: 0.77rem; padding: 5px 8px; color: ${pPaidVnd < 0 ? 'var(--danger)' : (contract.group === 'A' ? 'var(--success)' : '#0891b2')};">
                            ${this.formatMoneyPlain(pPaidVnd)}
                          </td>
                          <td style="text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; font-size: 0.77rem; padding: 5px 8px; color: ${pRemVnd > 0 ? 'var(--danger)' : '#64748b'};">
                            ${this.formatMoneyPlain(pRemVnd)}
                          </td>
                          <td style="text-align: center; white-space: nowrap;">
                            <button class="button button-outline btn-edit-payment" data-pay-id="${p.id}" style="padding: 2px 6px; font-size: 0.73rem; color: var(--primary); margin-right: 3px;" title="Chỉnh sửa đợt thanh toán">
                              <i class="fa-solid fa-pen-to-square"></i>
                            </button>
                            <button class="button button-outline btn-delete-payment" data-pay-id="${p.id}" style="padding: 2px 5px; font-size: 0.73rem; color: var(--danger);" title="Xóa đợt thanh toán">
                              <i class="fa-solid fa-trash"></i>
                            </button>
                          </td>
                        </tr>
                      `;
                          })
                          .join('')
                  }
                </tbody>
                <tfoot>
                  <tr style="background: #f8fafc; font-weight: 700; border-top: 2px solid #cbd5e1;">
                    <td colspan="3" style="padding: 6px 8px; color: #1e293b; text-align: left; font-size: 0.77rem;">
                      TỔNG CỘNG (${realPayments.length} đợt ${contract.group === 'A' ? 'thu' : 'chi'})
                    </td>
                    <td style="text-align: right; padding: 6px 8px; font-size: 0.77rem; white-space: nowrap; font-variant-numeric: tabular-nums;">${this.formatMoneyPlain(dnTotalActual)}</td>
                    <td style="text-align: right; padding: 6px 8px; font-size: 0.77rem; white-space: nowrap; font-variant-numeric: tabular-nums;">${this.formatMoneyPlain(dnTotalAccepted)}</td>
                    <td style="text-align: right; padding: 6px 8px; font-size: 0.77rem; white-space: nowrap; font-variant-numeric: tabular-nums;">${this.formatMoneyPlain(dnTotalRequested)}</td>
                    <td style="text-align: right; padding: 6px 8px; font-size: 0.77rem; white-space: nowrap; font-variant-numeric: tabular-nums; color: ${contract.group === 'A' ? 'var(--success)' : '#0891b2'};">${this.formatMoneyPlain(dnTotalPaid)}</td>
                    <td style="text-align: right; padding: 6px 8px; font-size: 0.77rem; white-space: nowrap; font-variant-numeric: tabular-nums; color: ${dnTotalRemaining > 0 ? 'var(--danger)' : '#64748b'};">${this.formatMoneyPlain(dnTotalRemaining)}</td>
                    <td></td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>

          <!-- PHÂN KHU 4: DASHBOARD TIẾN ĐỘ & XUẤT BÁO CÁO -->
          <div id="m-tab-dash" class="modal-tab-pane hidden">
            <div class="card" style="margin-bottom: 20px;">
              <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px; flex-wrap: wrap; gap: 8px;">
                <h3 class="card-title" style="margin-bottom: 0;">
                  <i class="fa-solid fa-chart-line" style="color: var(--primary);"></i> Tiến độ Thực hiện & Giải ngân
                </h3>
                <div style="font-size: 0.85rem; display: flex; gap: 14px; align-items: center; flex-wrap: wrap;">
                  <span>Tạm ứng: <strong style="color: #d97706; font-size: 1.05rem;">${advanceRate}%</strong></span>
                  <span>Thanh toán KL: <strong style="color: #059669; font-size: 1.05rem;">${payVolumeRate}%</strong></span>
                  <span>Tổng Giải ngân: <strong style="color: #2563eb; font-size: 1.15rem;">${paidRate}%</strong></span>
                  <span>Nghiệm thu: <strong style="color: #ea580c; font-size: 1.05rem;">${acceptedRate}%</strong></span>
                </div>
              </div>

              <!-- Thanh tiến độ có phân biệt màu riêng cho Tạm ứng và Thanh toán khối lượng -->
              <div class="dashboard-progress-container">
                <div class="dashboard-progress-track">
                  <!-- Phân đoạn 1: Tạm ứng (Màu vàng hổ phách) -->
                  ${advanceRate > 0 ? `
                    <div class="dashboard-progress-advance" style="width: ${advanceRate}%;" title="Đã tạm ứng: ${this.formatCurrency(totalAdvance)} (${advanceRate}%)">
                      ${advanceRate >= 8 ? `<span class="progress-bar-label">Tạm ứng ${advanceRate}%</span>` : ''}
                    </div>
                  ` : ''}

                  <!-- Phân đoạn 2: Thanh toán khối lượng (Màu xanh lục) -->
                  ${payVolumeRate > 0 ? `
                    <div class="dashboard-progress-volume" style="width: ${payVolumeRate}%; ${advanceRate === 0 ? 'border-radius: 9999px 0 0 9999px;' : ''}" title="Thanh toán khối lượng: ${this.formatCurrency(paidVolume)} (${payVolumeRate}%)">
                      ${payVolumeRate >= 8 ? `<span class="progress-bar-label">TT KL ${payVolumeRate}%</span>` : ''}
                    </div>
                  ` : ''}

                  <!-- Vạch đánh dấu giá trị nghiệm thu (Màu cam) -->
                  <div class="dashboard-progress-marker-accepted" style="left: ${Math.min(100, acceptedRate)}%;" title="Mốc nghiệm thu: ${this.formatCurrency(stats.totalAccepted)} (${acceptedRate}%)">
                    <div class="dashboard-marker-pin">
                      <i class="fa-solid fa-location-pin"></i> Nghiệm thu: ${acceptedRate}%
                    </div>
                  </div>
                </div>
              </div>

              <!-- Lưới 6 Thẻ Thống kê chỉ số phân định chuẩn xác 2 hàng x 3 cột -->
              <div style="margin-top: 24px; display: grid; grid-template-columns: repeat(3, 1fr); gap: 12px;">
                <!-- HÀNG 1: Căn cứ HĐ, Tạm ứng & Thanh toán khối lượng -->
                <div class="stat-box" style="padding: 12px 14px; background: #f8fafc; border: 1px solid #e2e8f0;">
                  <div class="stat-label"><i class="fa-solid fa-file-contract"></i> Giá trị HĐ / Tạm tính</div>
                  <div style="font-weight: 700; font-size: 1.05rem; color: #1e293b;">${this.formatCurrency(baseTarget)}</div>
                  <div class="stat-note" style="font-size: 0.82rem; font-weight: 700; color: #64748b;">100%</div>
                </div>
                <div class="stat-box" style="padding: 12px 14px; background: #fffbeb; border: 1px solid #fde68a;">
                  <div class="stat-label" style="color: #b45309;"><i class="fa-solid fa-coins"></i> Giá trị Tạm ứng</div>
                  <div style="font-weight: 700; font-size: 1.05rem; color: #d97706;">${this.formatCurrency(totalAdvance)}</div>
                  <div class="stat-note" style="font-size: 0.82rem; font-weight: 700; color: #b45309;">${advanceRate}%</div>
                </div>
                <div class="stat-box" style="padding: 12px 14px; background: #f0fdf4; border: 1px solid #bbf7d0;">
                  <div class="stat-label" style="color: #166534;"><i class="fa-solid fa-file-invoice-dollar"></i> Thanh toán Khối lượng</div>
                  <div style="font-weight: 700; font-size: 1.05rem; color: #15803d;">${this.formatCurrency(paidVolume)}</div>
                  <div class="stat-note" style="font-size: 0.82rem; font-weight: 700; color: #166534;">${payVolumeRate}%</div>
                </div>

                <!-- HÀNG 2: Tổng nghiệm thu, Tổng đã giải ngân & Công nợ tồn -->
                <div class="stat-box" style="padding: 12px 14px; background: #fff7ed; border: 1px solid #fed7aa;">
                  <div class="stat-label" style="color: #c2410c;"><i class="fa-solid fa-clipboard-check"></i> Tổng Nghiệm thu</div>
                  <div style="font-weight: 700; font-size: 1.05rem; color: #ea580c;">${this.formatCurrency(stats.totalAccepted)}</div>
                  <div class="stat-note" style="font-size: 0.82rem; font-weight: 700; color: #c2410c;">${acceptedRate}%</div>
                </div>
                <div class="stat-box" style="padding: 12px 14px; background: #eff6ff; border: 1px solid #bfdbfe;">
                  <div class="stat-label" style="color: #1e40af;"><i class="fa-solid fa-money-bill-transfer"></i> Tổng Đã giải ngân</div>
                  <div style="font-weight: 700; font-size: 1.05rem; color: #2563eb;">${this.formatCurrency(stats.totalPaid)}</div>
                  <div class="stat-note" style="font-size: 0.82rem; font-weight: 700; color: #1e40af;">${paidRate}%</div>
                </div>
                <div class="stat-box" style="padding: 12px 14px; background: ${stats.remaining > 0 ? '#fef2f2' : '#f8fafc'}; border: 1px solid ${stats.remaining > 0 ? '#fecaca' : '#e2e8f0'};">
                  <div class="stat-label" style="color: ${stats.remaining > 0 ? '#b91c1c' : '#64748b'};"><i class="fa-solid fa-clock-rotate-left"></i> Công nợ tồn / Còn lại</div>
                  <div style="font-weight: 700; font-size: 1.05rem; color: ${stats.remaining > 0 ? 'var(--danger)' : '#64748b'};">${this.formatCurrency(stats.remaining)}</div>
                  <div class="stat-note" style="font-size: 0.82rem; font-weight: 700; color: ${stats.remaining > 0 ? '#b91c1c' : '#64748b'};">${remainingRate}%</div>
                </div>
              </div>
            </div>

            <!-- Xuất Báo cáo theo mẫu CPMS -->
            <div class="card">
              <h3 class="card-title"><i class="fa-solid fa-file-excel" style="color: #10b981;"></i> Xuất Báo cáo Dữ liệu theo Mẫu</h3>
              <p class="card-desc">Tùy chọn các nội dung muốn xuất ra bảng tính Excel để in hoặc lưu trữ báo cáo:</p>
              
              <div style="display: flex; flex-direction: column; gap: 10px; margin-bottom: 20px;">
                <label style="display: flex; align-items: center; gap: 8px; font-size: 0.9rem; cursor: pointer;">
                  <input type="checkbox" id="chk-exp-info" checked>
                  <strong>1. Thông tin chi tiết ${isMain ? 'Hợp đồng & Phụ lục' : 'Phụ lục này'}</strong>
                </label>
                <label style="display: flex; align-items: center; gap: 8px; font-size: 0.9rem; cursor: pointer;">
                  <input type="checkbox" id="chk-exp-pay" checked>
                  <strong>2. Bảng kê Dòng tiền & Các đợt Thanh toán (Payment Ledger)</strong>
                </label>
                <label style="display: flex; align-items: center; gap: 8px; font-size: 0.9rem; cursor: pointer;">
                  <input type="checkbox" id="chk-exp-docs" checked>
                  <strong>3. Danh mục Hồ sơ, Công văn theo dõi (Document Tracker)</strong>
                </label>
              </div>

              <div style="display: flex; gap: 12px; align-items: center;">
                <button id="btn-export-excel-report" class="button button-primary">
                  <i class="fa-solid fa-download"></i> Tải về File Báo cáo (.CSV / Excel)
                </button>
                <span id="export-msg" style="font-size: 0.85rem; color: var(--success);"></span>
              </div>
            </div>
          </div>
        </div>
      </div>
    `;

    const handleKeydown = (e) => {
      if (e.key === 'Escape' && !modal.classList.contains('hidden')) {
        closeModal();
      }
    };

    const closeModal = () => {
      modal.classList.add('hidden');
      document.removeEventListener('keydown', handleKeydown);
    };

    document.getElementById('btn-close-modal')?.addEventListener('click', closeModal);
    this.bindModalOutsideClick(modal, closeModal);
    document.addEventListener('keydown', handleKeydown);
    modal.classList.remove('hidden');

    // Sự kiện Breadcrumb
    document.getElementById('btn-back-to-parent')?.addEventListener('click', (e) => {
      const pid = e.currentTarget.getAttribute('data-parent-id');
      this.openContractDetail(pid);
    });

    // Sự kiện Click vào từng phụ lục trong Tab 1
    modal.querySelectorAll('.clickable-appendix-row').forEach((el) => {
      el.addEventListener('click', (e) => {
        e.stopPropagation();
        const subId = el.getAttribute('data-sub-id');
        this.openContractDetail(subId);
      });
    });

    // Chuyển tab trong modal
    const modalTabBtns = modal.querySelectorAll('.modal-tab-btn');
    const docFilterWrap = modal.querySelector('#docs-category-filter-wrap');
    modalTabBtns.forEach((btn) => {
      btn.addEventListener('click', () => {
        modalTabBtns.forEach((b) => b.classList.remove('active'));
        btn.classList.add('active');
        const targetId = btn.getAttribute('data-target');
        modal.querySelectorAll('.modal-tab-pane').forEach((pane) => {
          if (pane.id === targetId) pane.classList.remove('hidden');
          else pane.classList.add('hidden');
        });
        if (docFilterWrap) {
          docFilterWrap.style.display = (targetId === 'm-tab-docs') ? 'flex' : 'none';
        }
      });
    });

    // Lắng nghe bộ lọc phân loại hồ sơ (Tab 2)
    const categorySelect = modal.querySelector('#select-doc-category-filter');
    if (categorySelect) {
      categorySelect.addEventListener('change', () => {
        const selectedCat = (categorySelect.value || '').trim().toLowerCase();
        const tbody = modal.querySelector('#m-tab-docs tbody');
        if (!tbody) return;
        const rows = tbody.querySelectorAll('tr.doc-item-row');
        let visibleCount = 0;
        rows.forEach((row) => {
          const rowCat = (row.getAttribute('data-doc-category') || '').trim().toLowerCase();
          if (!selectedCat || rowCat === selectedCat) {
            row.style.display = '';
            visibleCount++;
          } else {
            row.style.display = 'none';
          }
        });

        let emptyRow = tbody.querySelector('.doc-empty-filter-row');
        if (visibleCount === 0 && rows.length > 0) {
          if (!emptyRow) {
            emptyRow = document.createElement('tr');
            emptyRow.className = 'doc-empty-filter-row';
            tbody.appendChild(emptyRow);
          }
          emptyRow.style.display = '';
          emptyRow.innerHTML = `<td colspan="9" style="text-align: center; padding: 25px; color: #94a3b8;"><i class="fa-regular fa-folder-open" style="font-size: 1.5rem; display: block; margin-bottom: 6px;"></i>Không có hồ sơ nào thuộc phân loại "${categorySelect.value}".</td>`;
        } else if (emptyRow) {
          emptyRow.style.display = 'none';
        }

        const docCountHeader = modal.querySelector('#doc-list-heading-count');
        if (docCountHeader) {
          docCountHeader.textContent = selectedCat ? `${visibleCount}/${docs.length}` : `${docs.length}`;
        }
      });
    }

    // Đảo chiều sắp xếp thứ tự hồ sơ theo ngày nhận khi click Header cột Ngày nhận
    let docSortAsc = true;
    const thSortDocDate = modal.querySelector('#th-sort-doc-date');
    if (thSortDocDate) {
      thSortDocDate.addEventListener('click', () => {
        const tbody = modal.querySelector('#m-tab-docs tbody');
        if (!tbody) return;
        docSortAsc = !docSortAsc;
        const rows = Array.from(tbody.querySelectorAll('tr.doc-item-row'));
        rows.sort((rowA, rowB) => {
          const timeA = Number(rowA.getAttribute('data-received-time')) || 0;
          const timeB = Number(rowB.getAttribute('data-received-time')) || 0;
          if (timeA && timeB) {
            return docSortAsc ? (timeA - timeB) : (timeB - timeA);
          } else if (timeA && !timeB) {
            return docSortAsc ? -1 : 1;
          } else if (!timeA && timeB) {
            return docSortAsc ? 1 : -1;
          }
          return 0;
        });
        rows.forEach((r) => tbody.appendChild(r));
        const icon = thSortDocDate.querySelector('i');
        if (icon) {
          icon.className = docSortAsc ? 'fa-solid fa-arrow-down-short-wide' : 'fa-solid fa-arrow-up-wide-short';
        }
      });
    }

    // Di chuyển Hợp đồng / Phụ lục
    document.getElementById('btn-move-current-contract')?.addEventListener('click', () => {
      this.openMoveContractModal(contract.id);
    });

    // Sao chép Hợp đồng
    document.getElementById('btn-clone-current-contract')?.addEventListener('click', () => {
      this.openCloneContractModal(contract.id);
    });

    // Sửa thông tin
    document.getElementById('btn-edit-contract-info')?.addEventListener('click', () => {
      this.openContractFormModal(contract);
    });

    // Xóa hợp đồng hiện tại
    document.getElementById('btn-delete-current-contract')?.addEventListener('click', async () => {
      await this.deleteContract(contract.id);
    });

    // Thêm phụ lục mới
    document.getElementById('btn-add-appendix')?.addEventListener('click', () => {
      this.openAppendixFormModal(contract);
    });
    document.getElementById('btn-add-appendix-empty')?.addEventListener('click', () => {
      this.openAppendixFormModal(contract);
    });

    // Thêm hồ sơ mới
    document.getElementById('btn-add-document')?.addEventListener('click', () => {
      this.openDocumentFormModal(contract);
    });

    // Nhập đợt thanh toán
    document.getElementById('btn-add-payment-entry')?.addEventListener('click', () => {
      this.openPaymentEntryModal(contract);
    });

    // Thao tác với hồ sơ: Mở file, Mở thư mục, Chỉnh sửa, Xóa
    modal.querySelectorAll('.btn-open-doc-file').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const docId = btn.getAttribute('data-doc-id');
        const doc = (this.documents || []).find((d) => d.id === docId);
        if (doc) this.handleOpenDocFile(doc);
      });
    });

    modal.querySelectorAll('.btn-open-doc-folder').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const docId = btn.getAttribute('data-doc-id');
        const doc = (this.documents || []).find((d) => d.id === docId);
        if (doc) this.handleOpenDocFolder(doc, contract);
      });
    });

    modal.querySelectorAll('.btn-edit-doc').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const docId = btn.getAttribute('data-doc-id');
        const doc = (this.documents || []).find((d) => d.id === docId);
        if (doc) this.openDocumentFormModal(contract, doc);
      });
    });

    // Nhấp đúp dòng hồ sơ để mở popup sửa hồ sơ
    modal.querySelectorAll('tr.doc-item-row').forEach((row) => {
      row.addEventListener('dblclick', (e) => {
        if (e.target.closest('button, a')) return;
        const docId = row.getAttribute('data-doc-id');
        const doc = (this.documents || []).find((d) => d.id === docId);
        if (doc) this.openDocumentFormModal(contract, doc);
      });
    });

    // Xóa hồ sơ
    modal.querySelectorAll('.btn-delete-doc').forEach((btn) => {
      btn.addEventListener('click', async (e) => {
        const docId = btn.getAttribute('data-doc-id');
        const ok = await this.confirmAsync({
          title: 'Xác nhận xóa hồ sơ',
          message: `Bạn có chắc muốn xóa hồ sơ "${docId}" không?`,
          confirmText: 'Xóa hồ sơ',
          cancelText: 'Hủy bỏ',
          confirmType: 'danger',
        });
        if (ok) {
          await db.delete('documents', docId);
          if (this.selectedReminderDocId === docId) this.selectedReminderDocId = null;
          await this.loadData();
          this.updateReminderBadge();
          this.renderRemindersTab?.();
          this.renderOverviewPaymentDashboards?.();
          window.app?.renderGlobalTodoPanel?.();
          this.refreshContractDetailIfOpen(contract.id);
          await this.syncToLocalFile().catch(() => {});
        }
      });
    });

    // Sao chép đường dẫn file local của hồ sơ
    modal.querySelectorAll('.btn-copy-doc-local').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const p = decodeURIComponent(btn.getAttribute('data-path') || '');
        if (p) {
          navigator.clipboard.writeText(p).then(() => {
            const orig = btn.innerHTML;
            btn.innerHTML = '<i class="fa-solid fa-check" style="color: var(--success);"></i>';
            setTimeout(() => { btn.innerHTML = orig; }, 1500);
          }).catch(() => {
            prompt('Đường dẫn file trên máy tính (sao chép Ctrl+C):', p);
          });
        }
      });
    });

    // Sửa đợt giải ngân (ĐN)
    modal.querySelectorAll('.btn-edit-payment').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        const payId = btn.getAttribute('data-pay-id');
        const payment = this.payments.find((p) => p.id === payId);
        if (payment) {
          this.openEditPaymentModal(payment, contract);
        }
      });
    });

    // Click đúp dòng đợt thanh toán để mở chỉnh sửa
    modal.querySelectorAll('.payment-item-row').forEach((row) => {
      row.addEventListener('dblclick', (e) => {
        if (e.target && e.target.closest('button, a, input')) return;
        const payId = row.getAttribute('data-pay-id');
        const payment = this.payments.find((p) => p.id === payId);
        if (payment) {
          this.openEditPaymentModal(payment, contract);
        }
      });
    });

    // Xóa thanh toán
    modal.querySelectorAll('.btn-delete-payment').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        const payId = btn.getAttribute('data-pay-id');
        const payment = this.payments.find((p) => p.id === payId);
        const label = payment ? `"${payment.item_name || payment.payment_no}"` : 'này';
        this.showConfirmDialog({
          title: 'Xác nhận xóa đợt thanh toán?',
          message: `Bạn có chắc muốn xóa đợt thanh toán ${label} không?`,
          confirmText: 'Xóa vĩnh viễn',
          confirmType: 'danger',
          onConfirm: async () => {
            await this.deletePaymentSafe(payId);
            await this.loadData();
            await this.syncToLocalFile();
            this.refreshContractDetailIfOpen(contract.id, () => {
              const tabIpcBtn = document.querySelector('#contract-detail-modal [data-target="m-tab-ipc"]');
              tabIpcBtn?.click();
            });
            this.showToast('Đã xóa đợt thanh toán thành công!', 'success');
          },
        });
      });
    });

    // Xuất báo cáo theo mẫu
    document.getElementById('btn-export-excel-report')?.addEventListener('click', () => {
      this.exportContractReport(contract, isMain);
    });
  }

  /**
   * Chuyển nhanh (Jump Navigation) đến Hợp đồng liên kết
   */
  jumpToContract(targetId) {
    if (!targetId) return;
    const target = (this.contracts || []).find((c) => c.id === targetId);
    if (!target) {
      alert(`Không tìm thấy Hợp đồng liên kết "${targetId}" trong dự án hiện tại.`);
      return;
    }

    // Đóng bất kỳ modal nào đang mở
    document.querySelectorAll('.modal-overlay').forEach((m) => m.remove());

    // Nếu tab Quản lý Hợp đồng chưa được chọn, chuyển sang tab Hợp đồng
    const subtabHD = document.getElementById('subtab-contracts');
    if (subtabHD && !subtabHD.classList.contains('active')) {
      subtabHD.click();
    }

    // Nếu khác nhóm A/B hiện tại, tự động chuyển tab nhóm
    const targetGroup = target.group || (target.id.startsWith('B') ? 'B' : 'A');
    if (this.currentGroup !== targetGroup) {
      this.currentGroup = targetGroup;
      const tabBtns = document.querySelectorAll('.group-tab-btn');
      tabBtns.forEach((b) => {
        if (b.getAttribute('data-group') === targetGroup) {
          b.classList.add('active');
        } else {
          b.classList.remove('active');
        }
      });
      this.render();
    }

    // Cuộn tới phần tử và kích hoạt animation phát sáng
    setTimeout(() => {
      const el =
        document.getElementById(`contract-card-${target.id}`) ||
        document.querySelector(`[data-cid="${target.id}"]`) ||
        document.querySelector(`[data-clone-cid="${target.id}"]`)?.closest('.contract-item');
      if (el) {
        el.scrollIntoView({ behavior: 'smooth', block: 'center' });
        el.classList.add('pulse-highlight');
        setTimeout(() => el.classList.remove('pulse-highlight'), 3000);
      }
      // Mở modal chi tiết của HĐ đích
      this.openContractDetail(target.id);
    }, 150);
  }

  // ==========================================
  // MODAL KHỞI TẠO DỰ ÁN MỚI 2 BƯỚC (QUY TRÌNH CHUẨN MAIO & CPMS PLUS)
  // BƯỚC 1: Chọn nơi lưu file CPMS trên máy tính
  // BƯỚC 2: Nhập thông tin cơ bản của dự án
  // ==========================================
  openCreateProjectModal() {
    const modal = document.createElement('div');
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 620px; padding: 0; overflow: hidden; border-radius: var(--radius-lg); box-shadow: 0 20px 40px rgba(0,0,0,0.2);">
        <!-- Modal Header -->
        <div class="modal-header" style="background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%); color: #fff; padding: 20px 24px; border-bottom: none;">
          <div>
            <h3 style="font-size: 1.2rem; font-weight: 700; color: #fff; margin: 0 0 4px 0; display: flex; align-items: center; gap: 10px;">
              <i class="fa-solid fa-folder-plus" style="color: #60a5fa;"></i> Khởi tạo Dự án Mới (2 Bước)
            </h3>
            <p style="font-size: 0.825rem; color: #94a3b8; margin: 0;">Khởi tạo tệp CPMS cá nhân lưu trên máy tính và thiết lập thông tin ban đầu</p>
          </div>
          <button class="button button-outline btn-close-wizard" style="color: #cbd5e1; border-color: #475569; padding: 4px 8px;"><i class="fa-solid fa-xmark"></i></button>
        </div>

        <!-- Stepper Indicator -->
        <div style="background: #f8fafc; padding: 14px 24px; border-bottom: 1px solid var(--border-color); display: flex; align-items: center; justify-content: space-between;">
          <div id="step-indicator-1" class="wizard-step" style="display: flex; align-items: center; gap: 8px; font-size: 0.85rem; font-weight: 700; color: var(--primary);">
            <span id="step-badge-1" style="width: 24px; height: 24px; border-radius: 50%; background: var(--primary); color: #fff; display: inline-flex; align-items: center; justify-content: center; font-size: 0.75rem;">1</span>
            <span>Chọn nơi lưu file .cpms</span>
          </div>
          <div style="flex: 1; height: 2px; background: #e2e8f0; margin: 0 12px;"></div>
          <div id="step-indicator-2" class="wizard-step" style="display: flex; align-items: center; gap: 8px; font-size: 0.85rem; font-weight: 600; color: #94a3b8;">
            <span id="step-badge-2" style="width: 24px; height: 24px; border-radius: 50%; background: #e2e8f0; color: #64748b; display: inline-flex; align-items: center; justify-content: center; font-size: 0.75rem;">2</span>
            <span>Nhập thông tin dự án</span>
          </div>
        </div>

        <div class="modal-body" style="padding: 24px;">
          <!-- BƯỚC 1: CHỌN NƠI LƯU TỆP CPMS MÁY TÍNH -->
          <div id="wizard-step-1" class="wizard-step-pane">
            <div style="text-align: center; padding: 10px 0 18px;">
              <div style="width: 56px; height: 56px; border-radius: 50%; background: #eff6ff; color: var(--primary); display: flex; align-items: center; justify-content: center; font-size: 1.6rem; margin: 0 auto 12px;">
                <i class="fa-solid fa-hard-drive"></i>
              </div>
              <h4 style="font-size: 1.05rem; font-weight: 700; color: #0f172a; margin-bottom: 6px;">Bước 1: Chọn nơi lưu tệp dữ liệu trên máy tính</h4>
              <p style="font-size: 0.85rem; color: var(--text-muted); line-height: 1.5; max-width: 480px; margin: 0 auto;">
                Hệ thống MAIO quản lý dữ liệu an toàn dựa trên tệp cá nhân (<code>.cpms</code>) lưu trực tiếp trên máy tính của bạn. Dữ liệu này sẽ tự động khởi tạo theo chuẩn tương thích CPMS Plus.
              </p>
            </div>

            <!-- Khung chọn vị trí lưu file -->
            <div style="background: #f8fafc; border: 1.5px dashed #cbd5e1; border-radius: var(--radius-md); padding: 24px; text-align: center;">
              <button type="button" id="btn-wizard-pick-file" class="button button-primary button-lg" style="font-weight: 700; padding: 12px 24px; margin-bottom: 8px;">
                <i class="fa-solid fa-folder-arrow-up"></i> Chọn nơi lưu tệp (.cpms) trên máy tính...
              </button>
              <p style="font-size: 0.8rem; color: #64748b; margin: 0;">Trình duyệt sẽ mở hộp thoại Lưu tệp để bạn chọn thư mục và đặt tên</p>
              <div style="margin-top: 12px;">
                <button type="button" id="btn-wizard-manual-fallback" class="button button-outline button-sm" style="font-size: 0.8rem; border-color: transparent; color: var(--primary); text-decoration: underline; background: transparent;">
                  Hoặc tự đặt tên tệp để tải về máy sau khi tạo
                </button>
              </div>
            </div>

            <!-- Vùng hiển thị tệp đã chọn -->
            <div id="wizard-file-selected-box" class="hidden" style="margin-top: 16px; background: #ecfdf5; border: 1px solid #a7f3d0; border-radius: var(--radius-md); padding: 14px 18px; display: flex; align-items: center; gap: 12px;">
              <i class="fa-solid fa-circle-check" style="color: #10b981; font-size: 1.4rem;"></i>
              <div style="flex: 1;">
                <div style="font-size: 0.75rem; text-transform: uppercase; font-weight: 700; color: #047857;">Tệp khởi tạo sẽ lưu tại:</div>
                <strong id="wizard-file-name-label" style="font-size: 0.95rem; color: #065f46;">chua_chon.cpms</strong>
              </div>
              <button type="button" id="btn-wizard-repick-file" class="button button-outline button-sm" style="font-size: 0.8rem; background: #fff;">Đổi tệp</button>
            </div>

            <!-- Fallback nhập tên file nếu trình duyệt không hỗ trợ File System Access API -->
            <div id="wizard-fallback-filename-box" class="hidden" style="margin-top: 16px;">
              <label class="form-label" style="font-weight: 600; font-size: 0.85rem;">Tên tệp dữ liệu khởi tạo (.cpms):</label>
              <input type="text" id="wizard-fallback-filename" class="form-control" placeholder="MAIO_Project_New.cpms">
            </div>

            <div style="display: flex; justify-content: flex-end; gap: 10px; margin-top: 24px; border-top: 1px solid #f1f5f9; padding-top: 16px;">
              <button type="button" class="button button-outline btn-close-wizard">Hủy</button>
              <button type="button" id="btn-wizard-next-step" class="button button-primary" disabled>
                Tiếp tục: Nhập thông tin dự án <i class="fa-solid fa-arrow-right" style="margin-left: 6px;"></i>
              </button>
            </div>
          </div>

          <!-- BƯỚC 2: NHẬP THÔNG TIN CƠ BẢN CỦA DỰ ÁN -->
          <div id="wizard-step-2" class="wizard-step-pane hidden">
            <form id="form-wizard-create-project">
              <div style="margin-bottom: 16px; padding: 10px 14px; background: #f0fdf4; border: 1px solid #bbf7d0; border-radius: var(--radius-sm); font-size: 0.85rem; color: #166534; display: flex; align-items: center; gap: 8px;">
                <i class="fa-solid fa-file-contract"></i>
                <span>Tệp lưu liên kết: <strong id="step2-file-preview">...</strong></span>
              </div>

              <div class="form-group" style="margin-bottom: 14px;">
                <label class="form-label" style="font-weight: 700; font-size: 0.875rem;">Mã dự án (Project Code / ID) <span style="color: var(--danger);">*</span></label>
                <input type="text" class="form-control" name="project_id" id="wizard-input-pid" placeholder="Vd: CHC1, MT2, DA_01..." required style="font-weight: 600;">
                <small style="color: var(--text-muted); font-size: 0.775rem;">Mã viết liền không dấu, dùng để định danh dữ liệu và các hợp đồng</small>
              </div>

              <div class="form-group" style="margin-bottom: 14px;">
                <label class="form-label" style="font-weight: 700; font-size: 0.875rem;">Tên dự án đầy đủ <span style="color: var(--danger);">*</span></label>
                <input type="text" class="form-control" name="project_name" placeholder="Vd: Dự án Xây dựng Cầu Mỹ Thuận 2..." required>
              </div>

              <div class="form-group" style="margin-bottom: 14px;">
                <label class="form-label" style="font-weight: 700; font-size: 0.875rem;">Địa điểm xây dựng</label>
                <input type="text" class="form-control" name="location" placeholder="Vd: Quận Tây Hồ, TP. Hà Nội">
              </div>

              <div class="form-grid-2" style="gap: 14px; margin-bottom: 18px;">
                <div class="form-group">
                  <label class="form-label" style="font-weight: 700; font-size: 0.875rem;">Chủ đầu tư (Bên A)</label>
                  <input type="text" class="form-control" name="client" placeholder="Vd: Ban Quản lý Dự án..." value="Chủ đầu tư Bên A">
                </div>
                <div class="form-group">
                  <label class="form-label" style="font-weight: 700; font-size: 0.875rem;">Đơn vị thi công / Nhà thầu (Bên B)</label>
                  <input type="text" class="form-control" name="contractor" placeholder="Vd: Công ty Cổ phần Xây dựng..." value="Nhà thầu Bên B">
                </div>
              </div>

              <div style="display: flex; justify-content: space-between; gap: 10px; margin-top: 24px; border-top: 1px solid #f1f5f9; padding-top: 16px;">
                <button type="button" id="btn-wizard-prev-step" class="button button-outline">
                  <i class="fa-solid fa-arrow-left"></i> Quay lại Bước 1
                </button>
                <div style="display: flex; gap: 10px;">
                  <button type="button" class="button button-outline btn-close-wizard">Hủy</button>
                  <button type="submit" id="btn-wizard-final-submit" class="button button-primary" style="font-weight: 700; padding: 10px 20px;">
                    <i class="fa-solid fa-check"></i> Hoàn tất Khởi tạo Dự án
                  </button>
                </div>
              </div>
            </form>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modal);

    const closeWizard = () => modal.remove();
    modal.querySelectorAll('.btn-close-wizard').forEach((btn) => btn.addEventListener('click', closeWizard));

    const stepPane1 = modal.querySelector('#wizard-step-1');
    const stepPane2 = modal.querySelector('#wizard-step-2');
    const stepIndicator1 = modal.querySelector('#step-indicator-1');
    const stepIndicator2 = modal.querySelector('#step-indicator-2');
    const stepBadge1 = modal.querySelector('#step-badge-1');
    const stepBadge2 = modal.querySelector('#step-badge-2');
    const btnNextStep = modal.querySelector('#btn-wizard-next-step');
    const btnPrevStep = modal.querySelector('#btn-wizard-prev-step');
    const fileSelectedBox = modal.querySelector('#wizard-file-selected-box');
    const fileNameLabel = modal.querySelector('#wizard-file-name-label');
    const step2FilePreview = modal.querySelector('#step2-file-preview');
    const inputPid = modal.querySelector('#wizard-input-pid');
    const fallbackBox = modal.querySelector('#wizard-fallback-filename-box');
    const fallbackInput = modal.querySelector('#wizard-fallback-filename');

    let chosenFileHandle = null;
    let chosenFileName = '';

    const goToStep = (stepNumber) => {
      if (stepNumber === 1) {
        stepPane1.classList.remove('hidden');
        stepPane2.classList.add('hidden');
        stepIndicator1.style.color = 'var(--primary)';
        stepIndicator1.style.fontWeight = '700';
        stepBadge1.style.background = 'var(--primary)';
        stepBadge1.style.color = '#fff';
        stepIndicator2.style.color = '#94a3b8';
        stepIndicator2.style.fontWeight = '600';
        stepBadge2.style.background = '#e2e8f0';
        stepBadge2.style.color = '#64748b';
      } else if (stepNumber === 2) {
        stepPane1.classList.add('hidden');
        stepPane2.classList.remove('hidden');
        stepIndicator1.style.color = '#10b981';
        stepIndicator1.style.fontWeight = '600';
        stepBadge1.style.background = '#10b981';
        stepBadge1.style.color = '#fff';
        stepIndicator2.style.color = 'var(--primary)';
        stepIndicator2.style.fontWeight = '700';
        stepBadge2.style.background = 'var(--primary)';
        stepBadge2.style.color = '#fff';

        step2FilePreview.textContent = chosenFileName || 'MAIO_Project_New.cpms';
      }
    };

    const pickSaveFile = async () => {
      if ('showSaveFilePicker' in window) {
        try {
          const nowStr = new Date().toISOString().slice(0, 10).replace(/-/g, '');
          const handle = await window.showSaveFilePicker({
            suggestedName: `MAIO_Project_${nowStr}.cpms`,
            types: [
              {
                description: 'Tệp dữ liệu CPMS (*.cpms)',
                accept: { 'application/octet-stream': ['.cpms'] }
              }
            ]
          });

          if (handle) {
            chosenFileHandle = handle;
            chosenFileName = handle.name;
            fileNameLabel.textContent = chosenFileName;
            fileSelectedBox.classList.remove('hidden');
            fallbackBox.classList.add('hidden');
            btnNextStep.disabled = false;

            // Gợi ý mã dự án tự động từ tên tệp nếu người dùng chưa nhập
            const rawCode = chosenFileName.replace(/\.[^/.]+$/, '').replace(/[^a-zA-Z0-9_]/g, '_').toUpperCase();
            if (inputPid && !inputPid.value) {
              inputPid.value = rawCode;
            }

            // Tự động chuyển tiếp sang bước 2 để trải nghiệm mượt mà
            goToStep(2);
          }
        } catch (err) {
          if (err.name === 'AbortError') return;
          console.warn('Không thể mở showSaveFilePicker, chuyển sang nhập tên file thủ công:', err);
          setupFallbackFile();
        }
      } else {
        setupFallbackFile();
      }
    };

    const setupFallbackFile = () => {
      fallbackBox.classList.remove('hidden');
      const nowStr = new Date().toISOString().slice(0, 10).replace(/-/g, '');
      fallbackInput.value = `MAIO_Project_${nowStr}.cpms`;
      chosenFileName = fallbackInput.value;
      btnNextStep.disabled = false;
      fallbackInput.addEventListener('input', () => {
        chosenFileName = fallbackInput.value.trim() || `MAIO_Project_${nowStr}.cpms`;
        btnNextStep.disabled = !chosenFileName;
      });
    };

    modal.querySelector('#btn-wizard-pick-file')?.addEventListener('click', pickSaveFile);
    modal.querySelector('#btn-wizard-repick-file')?.addEventListener('click', pickSaveFile);
    modal.querySelector('#btn-wizard-manual-fallback')?.addEventListener('click', () => {
      setupFallbackFile();
      goToStep(2);
    });

    btnNextStep.addEventListener('click', () => {
      if (!chosenFileName) {
        alert('Vui lòng chọn nơi lưu tệp .cpms trên máy tính trước.');
        return;
      }
      goToStep(2);
    });

    btnPrevStep.addEventListener('click', () => {
      goToStep(1);
    });

    // SUBMIT BƯỚC 2: KHỞI TẠO TOÀN BỘ DỮ LIỆU DỰ ÁN & GHI TỆP LOCAL
    modal.querySelector('#form-wizard-create-project').addEventListener('submit', async (e) => {
      e.preventDefault();
      const submitBtn = modal.querySelector('#btn-wizard-final-submit');
      submitBtn.disabled = true;
      submitBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Đang khởi tạo...';

      try {
        const fd = new FormData(e.target);
        const newId = fd.get('project_id').trim().toUpperCase().replace(/[^A-Z0-9_-]/g, '_');
        const newName = fd.get('project_name').trim();
        const client = fd.get('client')?.trim() || 'Chủ đầu tư Bên A';
        const contractor = fd.get('contractor')?.trim() || 'Nhà thầu Bên B';
        const location = fd.get('location')?.trim() || '';

        const finalFileName = chosenFileName || `${newId}.cpms`;

        // 1. Lưu project vào IndexedDB
        const newProj = {
          id: newId,
          code: newId,
          name: newName,
          client: client,
          contractor: contractor,
          location: location,
          source_filename: finalFileName,
          created_at: new Date().toISOString(),
          source_file_updated: new Date().toISOString()
        };
        await db.put('projects', newProj);

        // 2. Khởi tạo sẵn mục Chi phí Ban (CPB) mặc định cho dự án mới
        const defaultCpbId = 'B-CPB-001';
        const defaultCpbContract = {
          id: defaultCpbId,
          project_id: newId,
          group: 'B',
          parent_id: null,
          level: 0,
          contract_no: defaultCpbId,
          contract_type: 'CPB',
          signing_date: new Date().toISOString().slice(0, 10),
          end_date: null,
          status: 'Active',
          company_a: newProj.client,
          company_b: 'Ban Quản lý / Nội bộ',
          company_b2: '',
          rep_b2: '',
          scope_of_work: 'Chi Phí Ban (Chi phí quản lý dự án)',
          exchange_rate: 1.0,
          estimated_val: 0,
          contract_val: 0,
          rep_a: '',
          rep_b: '',
          category: 'CPB',
          payee: 'Ban QLDA / Nội bộ',
          bank_account: '',
          bank_name: '',
          contact_person_b: '',
          created_at: new Date().toISOString().slice(0, 10),
          display_no: 'CPB',
          sort_order: 9999,
          is_cpb: true,
        };
        await db.put('contracts', defaultCpbContract);

        const defaultCpbHeader = {
          id: `HDR-${defaultCpbId}`,
          is_header: true,
          project_id: newId,
          parent_id: 'GROUP-B',
          contract_id: defaultCpbId,
          contract_no: defaultCpbId,
          item_name: 'Chi Phí Ban (Chi phí quản lý dự án)',
          exchange_rate: 1.0,
          contract_val: 0,
          actual_volume: 0,
          accepted_vol: 0,
          request_amount: 0,
          paid_amount: 0,
          remaining: 0,
        };
        await db.put('payments', defaultCpbHeader);

        // 3. Nếu có File Handle đã chọn từ showSaveFilePicker: Ghi dữ liệu ban đầu trực tiếp vào tệp máy tính
        if (chosenFileHandle) {
          this.activeFileHandle = chosenFileHandle;
          const buffer = await CPMSImporterExporter.buildCPMSBinaryBuffer(newId);
          const writable = await chosenFileHandle.createWritable();
          await writable.write(buffer);
          await writable.close();
        } else {
          // Tự động tải file CPMS khởi tạo về máy tính cho người dùng nếu không dùng File System API
          try {
            await CPMSImporterExporter.exportToCPMSFormat(newId, 'cpms');
          } catch (e) {
            console.warn('Lỗi xuất file tải về:', e);
          }
        }

        // 4. Đổi sang dự án vừa tạo & cập nhật toàn bộ hệ thống
        this.currentProjectId = newId;
        await this.loadData();
        this.render();
        if (window.app) {
          await window.app.updateDashboardStats();
        }
        this.updateEmptyStateUI();

        if (this.activeFileHandle) {
          this.showLocalSaveStatus(`Đã liên kết tệp "${finalFileName}". Mọi chỉnh sửa sẽ tự động lưu vào tệp này!`);
        }

        closeWizard();
        alert(`Đã khởi tạo thành công dự án "${newName}"!\nDữ liệu ban đầu đã được thiết lập vào tệp "${finalFileName}".`);
      } catch (err) {
        console.error('Lỗi khởi tạo dự án:', err);
        alert('Lỗi khởi tạo dự án: ' + err.message);
        submitBtn.disabled = false;
        submitBtn.innerHTML = '<i class="fa-solid fa-check"></i> Hoàn tất Khởi tạo Dự án';
      }
    });
  }

  // ==========================================
  // MODAL QUẢN LÝ DỰ ÁN (TẠO MỚI HOẶC IMPORT .CPMS)
  // ==========================================
  openProjectModal() {
    const modal = document.createElement('div');
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 650px;">
        <div class="modal-header">
          <h3 style="font-size: 1.15rem; font-weight: 700;">
            <i class="fa-solid fa-laptop-file" style="color: var(--primary);"></i> Dẫn link & Nhập file Data CPMS từ máy tính
          </h3>
          <button class="button button-outline btn-close-submodal" style="padding: 4px 8px;"><i class="fa-solid fa-xmark"></i></button>
        </div>

        <div style="padding: 0 20px; background: #fff; border-bottom: 1px solid var(--border-color);">
          <div class="tab-nav" style="margin-bottom: 0;">
            <button class="tab-btn active prj-tab-btn" data-target="tab-import-cpms">
              <i class="fa-solid fa-file-import"></i> 1. Dẫn file CPMS Local (.cpms / .xlsx)
            </button>
            <button class="tab-btn prj-tab-btn" data-target="tab-create-manual">
              <i class="fa-solid fa-pen-nib"></i> 2. Tạo dự án mới thủ công
            </button>
          </div>
        </div>

        <div class="modal-body">
          <!-- TAB 1: IMPORT FILE .CPMS -->
          <div id="tab-import-cpms" class="prj-tab-pane">
            <p style="font-size: 0.9rem; color: var(--text-muted); margin-bottom: 16px;">
              Chọn file dữ liệu dự án trên máy tính của bạn (định dạng <code>.cpms</code>, <code>.xlsb</code>, hoặc <code>.xlsx</code> được xuất từ CPMS Plus). Dữ liệu chỉ hiển thị trong tài khoản của bạn, an toàn và bảo mật.
            </p>

            <div class="upload-dropzone" id="dropzone-cpms">
              <i class="fa-solid fa-cloud-arrow-up upload-icon"></i>
              <h4 style="font-size: 1.05rem; font-weight: 700; margin-bottom: 6px;">Kéo thả file .cpms vào đây</h4>
              <p style="color: var(--text-muted); font-size: 0.85rem; margin-bottom: 14px;">hoặc bấm vào khung để chọn file từ máy tính của bạn</p>
              <input type="file" id="file-input-cpms" accept=".cpms,.xlsb,.xlsx" style="display: none;">
              <button type="button" class="button button-outline" id="btn-browse-cpms">
                <i class="fa-solid fa-folder-open"></i> Chọn file từ máy tính
              </button>
            </div>

            <!-- Vùng hiển thị file đã chọn -->
            <div id="selected-file-info" class="hidden" style="margin-top: 16px; background: var(--bg-card-subtle); padding: 14px; border-radius: var(--radius-sm); border: 1px solid var(--border-color);">
              <div style="display: flex; justify-content: space-between; align-items: center;">
                <div>
                  <strong id="file-name-label" style="color: var(--primary);">tên_file.cpms</strong>
                  <div id="file-size-label" style="font-size: 0.8rem; color: var(--text-muted);">0 KB</div>
                </div>
                <button type="button" id="btn-clear-file" class="button button-outline" style="padding: 4px 8px; font-size: 0.8rem;">
                  <i class="fa-solid fa-xmark"></i>
                </button>
              </div>
            </div>

            <div id="import-status-msg" style="margin-top: 14px; font-size: 0.9rem; display: none;"></div>

            <div style="display: flex; justify-content: flex-end; gap: 10px; margin-top: 20px;">
              <button type="button" class="button button-outline btn-close-submodal">Hủy</button>
              <button type="button" class="button button-primary" id="btn-start-import" disabled>
                <i class="fa-solid fa-upload"></i> Bắt đầu Nạp dữ liệu
              </button>
            </div>
          </div>

          <!-- TAB 2: TẠO THỦ CÔNG -->
          <div id="tab-create-manual" class="prj-tab-pane hidden">
            <form id="form-create-project">
              <div class="form-group">
                <label class="form-label">Mã dự án (Project Code / ID)</label>
                <input type="text" class="form-control" name="project_id" placeholder="Vd: CHC1, MT2, VEC..." required>
              </div>
              <div class="form-group">
                <label class="form-label">Tên dự án đầy đủ</label>
                <input type="text" class="form-control" name="project_name" placeholder="Vd: Dự án Xây dựng Cầu Mỹ Thuận 2..." required>
              </div>
              <div class="form-grid-2">
                <div class="form-group">
                  <label class="form-label">Chủ đầu tư / Khách hàng</label>
                  <input type="text" class="form-control" name="client" placeholder="Vd: Ban QLDA 7 - Bộ GTVT">
                </div>
                <div class="form-group">
                  <label class="form-label">Địa điểm xây dựng</label>
                  <input type="text" class="form-control" name="location" placeholder="Vd: Tiền Giang - Vĩnh Long">
                </div>
              </div>
              <div style="display: flex; justify-content: flex-end; gap: 10px; margin-top: 16px;">
                <button type="button" class="button button-outline btn-close-submodal">Hủy</button>
                <button type="submit" class="button button-primary">Tạo Dự án</button>
              </div>
            </form>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    const closeSubModal = () => modal.remove();
    modal.querySelectorAll('.btn-close-submodal').forEach((b) => b.addEventListener('click', closeSubModal));

    // Chuyển tab trong modal
    const tabBtns = modal.querySelectorAll('.prj-tab-btn');
    tabBtns.forEach((btn) => {
      btn.addEventListener('click', () => {
        tabBtns.forEach((b) => b.classList.remove('active'));
        btn.classList.add('active');
        const targetId = btn.getAttribute('data-target');
        modal.querySelectorAll('.prj-tab-pane').forEach((pane) => {
          if (pane.id === targetId) pane.classList.remove('hidden');
          else pane.classList.add('hidden');
        });
      });
    });

    // Xử lý kéo thả / chọn file .cpms
    const dropzone = modal.querySelector('#dropzone-cpms');
    const fileInput = modal.querySelector('#file-input-cpms');
    const btnBrowse = modal.querySelector('#btn-browse-cpms');
    const fileInfoBox = modal.querySelector('#selected-file-info');
    const fileNameLabel = modal.querySelector('#file-name-label');
    const fileSizeLabel = modal.querySelector('#file-size-label');
    const btnClear = modal.querySelector('#btn-clear-file');
    const btnStartImport = modal.querySelector('#btn-start-import');
    const statusMsg = modal.querySelector('#import-status-msg');

    let selectedFile = null;

    const handleFile = (file) => {
      if (!file) return;
      selectedFile = file;
      fileNameLabel.textContent = file.name;
      fileSizeLabel.textContent = `${(file.size / 1024).toFixed(1)} KB — Định dạng CPMS`;
      fileInfoBox.classList.remove('hidden');
      btnStartImport.disabled = false;
      statusMsg.style.display = 'none';
    };

    btnBrowse.addEventListener('click', async () => {
      if ('showOpenFilePicker' in window) {
        try {
          const [handle] = await window.showOpenFilePicker({
            types: [
              {
                description: 'File dữ liệu CPMS (*.cpms, *.xlsx, *.xlsb)',
                accept: {
                  'application/octet-stream': ['.cpms', '.xlsb'],
                  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx']
                }
              }
            ],
            multiple: false
          });
          if (handle) {
            this.activeFileHandle = handle;
            const file = await handle.getFile();
            handleFile(file);
            return;
          }
        } catch (err) {
          if (err.name === 'AbortError') return;
        }
      }
      fileInput.click();
    });
    dropzone.addEventListener('click', (e) => {
      if (e.target !== btnBrowse && !btnBrowse.contains(e.target)) {
        fileInput.click();
      }
    });

    dropzone.addEventListener('dragover', (e) => {
      e.preventDefault();
      dropzone.classList.add('dragover');
    });
    dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));
    dropzone.addEventListener('drop', (e) => {
      e.preventDefault();
      dropzone.classList.remove('dragover');
      if (e.dataTransfer.files && e.dataTransfer.files[0]) {
        handleFile(e.dataTransfer.files[0]);
      }
    });

    fileInput.addEventListener('change', (e) => {
      if (e.target.files && e.target.files[0]) {
        handleFile(e.target.files[0]);
      }
    });

    btnClear.addEventListener('click', () => {
      selectedFile = null;
      fileInput.value = '';
      fileInfoBox.classList.add('hidden');
      btnStartImport.disabled = true;
    });

    // Thực hiện Import file .cpms
    btnStartImport.addEventListener('click', async () => {
      if (!selectedFile) return;

      btnStartImport.disabled = true;
      btnStartImport.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Đang đọc file CPMS...';
      statusMsg.style.display = 'block';
      statusMsg.className = 'badge badge-warning';
      statusMsg.innerHTML = 'Đang phân tích cấu trúc Hợp đồng, Payment Ledger và Hồ sơ...';

      try {
        const result = await CPMSImporterExporter.importCPMSFile(selectedFile);
        statusMsg.className = 'badge badge-success';
        statusMsg.innerHTML = `Đã nạp thành công: ${result.contractsCount} HĐ/PL, ${result.paymentsCount} Đợt thanh toán, ${result.docsCount} Hồ sơ!`;

        // Đổi sang dự án vừa import
        this.currentProjectId = result.projectData.id;
        await this.loadData();
        this.render();

        if (this.activeFileHandle) {
          this.showLocalSaveStatus(`Đã liên kết tệp "${this.activeFileHandle.name}". Mọi chỉnh sửa sẽ tự động lưu vào tệp này!`);
        }

        setTimeout(() => {
          closeSubModal();
          alert(`Đã nạp thành công dự án "${result.projectData.name}"!\nBao gồm:\n- ${result.contractsCount} Hợp đồng & Phụ lục\n- ${result.paymentsCount} Đợt thanh toán (IPC)\n- ${result.docsCount} Hồ sơ theo dõi.`);
        }, 500);
      } catch (err) {
        console.error('Lỗi import:', err);
        statusMsg.className = 'badge badge-danger';
        statusMsg.innerHTML = 'Lỗi nạp file: ' + err.message;
        btnStartImport.disabled = false;
        btnStartImport.innerHTML = '<i class="fa-solid fa-upload"></i> Thử lại';
      }
    });

    // Thực hiện Tạo thủ công
    modal.querySelector('#form-create-project').addEventListener('submit', async (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const newId = fd.get('project_id').trim();
      const newName = fd.get('project_name').trim();

      const newProj = {
        id: newId,
        code: newId,
        name: newName,
        client: fd.get('client')?.trim() || 'Chủ đầu tư',
        location: fd.get('location')?.trim() || '',
        created_at: new Date().toISOString(),
      };

      await db.put('projects', newProj);

      // Tự động khởi tạo sẵn mục Chi phí Ban (CPB) mặc định cho dự án mới
      const defaultCpbId = 'B-CPB-001';
      const defaultCpbContract = {
        id: defaultCpbId,
        project_id: newId,
        group: 'B',
        parent_id: null,
        level: 0,
        contract_no: defaultCpbId,
        contract_type: 'CPB',
        signing_date: new Date().toISOString().slice(0, 10),
        end_date: null,
        status: 'Active',
        company_a: newProj.client || 'Chủ đầu tư',
        company_b: 'Ban Quản lý / Nội bộ',
        company_b2: '',
        rep_b2: '',
        scope_of_work: 'Chi Phí Ban (Chi phí quản lý dự án)',
        exchange_rate: 1.0,
        estimated_val: 0,
        contract_val: 0,
        rep_a: '',
        rep_b: '',
        category: 'CPB',
        payee: 'Ban QLDA / Nội bộ',
        bank_account: '',
        bank_name: '',
        contact_person_b: '',
        created_at: new Date().toISOString().slice(0, 10),
        display_no: 'CPB',
        sort_order: 9999,
        is_cpb: true,
      };
      await db.put('contracts', defaultCpbContract);

      const defaultCpbHeader = {
        id: `HDR-${defaultCpbId}`,
        is_header: true,
        project_id: newId,
        parent_id: 'GROUP-B',
        contract_id: defaultCpbId,
        contract_no: defaultCpbId,
        item_name: 'Chi Phí Ban (Chi phí quản lý dự án)',
        exchange_rate: 1.0,
        contract_val: 0,
        actual_volume: 0,
        accepted_vol: 0,
        request_amount: 0,
        paid_amount: 0,
        remaining: 0,
      };
      await db.put('payments', defaultCpbHeader);

      this.currentProjectId = newId;
      await this.loadData();
      this.render();
      this.updateEmptyStateUI();
      const appInst = window.__MAIO_APP__ || window.app;
      if (appInst) {
        await appInst.updateDashboardStats();
      }
      closeSubModal();
      alert(`Đã tạo thành công dự án "${newName}" kèm mục Chi phí Ban (CPB) quản lý nội bộ!`);
    });
  }

  // ==========================================
  // MODAL THÊM / CHỈNH SỬA CHI PHÍ BAN (CPB)
  // ==========================================
  openCreateCPBModal(editCpb = null) {
    const isEdit = !!editCpb;
    const curPrj = this.projects.find((p) => p.id === this.currentProjectId) || {};

    // Sinh mã tự động B-CPB-001, B-CPB-002... nếu tạo mới
    let formId = '';
    if (isEdit) {
      formId = editCpb.id;
    } else {
      const cpbContracts = this.contracts.filter(
        (c) => c.is_cpb || c.contract_type === 'CPB' || (c.id && c.id.startsWith('B-CPB-'))
      );
      let maxNum = 0;
      cpbContracts.forEach((c) => {
        const m = (c.id || '').match(/B-CPB-(\d+)/i);
        if (m) {
          const num = parseInt(m[1], 10);
          if (num > maxNum) maxNum = num;
        }
      });
      formId = `B-CPB-${String(maxNum + 1).padStart(3, '0')}`;
    }

    const modal = document.createElement('div');
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 620px;">
        <div class="modal-header" style="border-bottom: 1px solid var(--border-color); padding: 14px 20px;">
          <div>
            <div style="font-size: 0.8rem; color: #b45309; font-weight: 700; text-transform: uppercase;">
              <i class="fa-solid fa-calculator"></i> Chi phí Quản lý Dự án (Nhóm B)
            </div>
            <h3 style="font-size: 1.15rem; font-weight: 800; margin-top: 2px; color: #1e293b;">
              ${isEdit ? `Chỉnh sửa Chi phí Ban: ${editCpb.contract_no || editCpb.id}` : '+ Thêm mới Chi phí Ban (CPB)'}
            </h3>
          </div>
          <button class="button button-outline btn-close-submodal" style="padding: 4px 8px;"><i class="fa-solid fa-xmark"></i></button>
        </div>

        <div class="modal-body" style="padding: 20px;">
          <form id="form-cpb">
            <div class="form-grid-2">
              <div class="form-group">
                <label class="form-label" style="display: flex; justify-content: space-between;">
                  <span>Mã khoản chi phí (CPB ID) *</span>
                  <span style="font-weight: normal; color: var(--danger); font-size: 0.75rem;"><i class="fa-solid fa-lock"></i> Tự động</span>
                </label>
                <input type="text" class="form-control" name="id" value="${formId}" readonly style="background: #f1f5f9; color: #334155; font-weight: 700; font-family: monospace; cursor: not-allowed;" required>
              </div>

              <div class="form-group">
                <label class="form-label">Tình trạng *</label>
                <select class="form-control" name="status">
                  <option value="Active" ${!isEdit || editCpb?.status === 'Active' ? 'selected' : ''}>Active (Đang thực hiện)</option>
                  <option value="Completed" ${editCpb?.status === 'Completed' ? 'selected' : ''}>Completed (Đã quyết toán)</option>
                  <option value="Suspended" ${editCpb?.status === 'Suspended' ? 'selected' : ''}>Suspended (Tạm dừng)</option>
                </select>
              </div>
            </div>

            <div class="form-group">
              <label class="form-label">Tên khoản chi phí quản lý (Nội dung) *</label>
              <input type="text" class="form-control" name="scope_of_work" value="${editCpb?.scope_of_work || 'Chi Phí Ban (Chi phí quản lý dự án)'}" placeholder="Vd: Chi Phí Ban, Chi phí văn phòng điều hành công trường..." required>
            </div>

            <div class="form-grid-2">
              <div class="form-group">
                <label class="form-label">Đơn vị / Ban phụ trách</label>
                <input type="text" class="form-control" name="company_b" value="${editCpb?.company_b || 'Ban Quản lý / Nội bộ'}" placeholder="Ban Điều hành / Quản lý dự án">
              </div>

              <div class="form-group">
                <label class="form-label">Đối tượng thụ hưởng / Người nhận</label>
                <input type="text" class="form-control" name="payee" value="${editCpb?.payee || 'Ban QLDA / Nội bộ'}" placeholder="Cán bộ phụ trách / Nội bộ">
              </div>
            </div>

            <div class="form-grid-2">
              <div class="form-group">
                <label class="form-label">Dự toán / Ngân sách dự kiến (VNĐ)</label>
                <input type="text" inputmode="numeric" class="form-control currency-input" name="contract_val" value="${this.formatNumberWithDots(editCpb?.contract_val || 0)}" placeholder="0 (Nếu không khống chế ngân sách)">
                <small style="color: var(--text-muted); font-size: 0.72rem;">Để 0 nếu là khoản chi linh hoạt theo thực tế phát sinh</small>
              </div>

              <div class="form-group">
                <label class="form-label">Ngày khởi tạo</label>
                <input type="date" class="form-control" name="signing_date" value="${this.formatDateForInput(editCpb?.signing_date || editCpb?.created_at) || new Date().toISOString().slice(0, 10)}">
              </div>
            </div>

            <div class="form-group">
              <label class="form-label">Ghi chú diễn giải</label>
              <textarea class="form-control" name="note" rows="2" placeholder="Ghi chú về mục đích sử dụng quỹ chi phí ban...">${editCpb?.note || ''}</textarea>
            </div>

            <div style="display: flex; justify-content: flex-end; gap: 10px; margin-top: 16px; border-top: 1px solid var(--border-color); padding-top: 14px;">
              <button type="submit" class="button button-primary" style="background: #d97706; border-color: #b45309; font-weight: 600; padding: 6px 16px;">
                <i class="fa-solid fa-floppy-disk"></i> ${isEdit ? 'Lưu thay đổi' : 'Tạo khoản Chi phí Ban'}
              </button>
            </div>
          </form>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    this.setupCurrencyInputListeners(modal);

    const closeSubModal = () => modal.remove();
    modal.querySelectorAll('.btn-close-submodal').forEach((b) => b.addEventListener('click', closeSubModal));

    // Bấm ra ngoài vùng modal-container thì đóng
    this.bindModalOutsideClick(modal, closeSubModal);

    modal.querySelector('#form-cpb').addEventListener('submit', async (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const cpbId = fd.get('id').trim();
      const scopeWork = fd.get('scope_of_work').trim();
      const contractVal = this.parseNumberFromDots(fd.get('contract_val'));

      const cpbData = {
        id: cpbId,
        project_id: this.currentProjectId,
        group: 'B',
        parent_id: null,
        level: 0,
        contract_no: cpbId,
        contract_type: 'CPB',
        signing_date: fd.get('signing_date') || new Date().toISOString().slice(0, 10),
        end_date: null,
        status: fd.get('status') || 'Active',
        company_a: curPrj.client || 'Chủ đầu tư',
        company_b: fd.get('company_b')?.trim() || 'Ban Quản lý / Nội bộ',
        company_b2: '',
        rep_b2: '',
        scope_of_work: scopeWork,
        exchange_rate: 1.0,
        estimated_val: contractVal,
        contract_val: contractVal,
        rep_a: '',
        rep_b: '',
        category: 'CPB',
        payee: fd.get('payee')?.trim() || 'Ban QLDA / Nội bộ',
        bank_account: '',
        bank_name: '',
        contact_person_b: '',
        created_at: editCpb?.created_at || new Date().toISOString().slice(0, 10),
        display_no: 'CPB',
        sort_order: 9999,
        is_cpb: true,
        note: fd.get('note')?.trim() || '',
      };

      await db.put('contracts', cpbData);

      // Đảm bảo dòng Header trong bảng payments luôn tồn tại
      const headerId = `HDR-${cpbId}`;
      const existingHeader = this.payments.find((p) => p.id === headerId || (p.contract_id === cpbId && p.is_header));
      const headerRow = {
        id: headerId,
        is_header: true,
        project_id: this.currentProjectId,
        parent_id: 'GROUP-B',
        contract_id: cpbId,
        contract_no: cpbId,
        item_name: scopeWork,
        exchange_rate: 1.0,
        contract_val: contractVal,
        actual_volume: existingHeader?.actual_volume || 0,
        accepted_vol: existingHeader?.accepted_vol || 0,
        request_amount: existingHeader?.request_amount || 0,
        paid_amount: existingHeader?.paid_amount || 0,
        remaining: existingHeader?.remaining || 0,
      };
      await db.put('payments', headerRow);

      await this.loadData();
      closeSubModal();
      this.render();
      await this.syncToLocalFile();
      this.showToast(`Đã lưu thành công khoản Chi phí Ban "${scopeWork}" (${cpbId})!`, 'success');
    });
  }

  // ==========================================
  // XÓA KHOẢN CHI PHÍ BAN (CPB)
  // ==========================================
  async deleteCPB(cpbId) {
    const cpb = this.contracts.find((c) => c.id === cpbId);
    if (!cpb) return;

    const realPayments = this.getRealPayments(cpbId);
    const totalPaid = realPayments.reduce((s, p) => s + (p.paid_amount || p.request_amount || 0), 0);

    const title = 'Xác nhận xóa Chi phí Ban?';
    const message = `Bạn có chắc chắn muốn xóa khoản Chi phí Ban <strong>"${cpb.scope_of_work || cpb.id}"</strong> (${cpbId}) không?`;
    const subMessage = realPayments.length > 0
      ? `⚠️ Khoản này đang có ${realPayments.length} đợt chi (${this.formatCurrency(totalPaid)}). Khi xóa, toàn bộ ${realPayments.length} đợt chi này sẽ bị xóa khỏi hệ thống!`
      : '';

    this.showConfirmDialog({
      title,
      message,
      subMessage,
      confirmText: 'Xóa Chi phí Ban',
      cancelText: 'Hủy bỏ',
      confirmType: 'danger',
      onConfirm: async () => {
        // Xóa hợp đồng CPB
        await db.delete('contracts', cpbId);

        // Xóa Header và toàn bộ đợt thanh toán con của CPB này
        const allPayments = await db.getAll('payments');
        for (const p of allPayments) {
          if (p.contract_id === cpbId || p.parent_id === cpbId || p.id === `HDR-${cpbId}`) {
            await db.delete('payments', p.id);
          }
        }

        // Xóa các tài liệu liên quan nếu có
        const allDocs = await db.getAll('documents');
        for (const d of allDocs) {
          if (d.contract_id === cpbId) {
            await db.delete('documents', d.id);
          }
        }

        await this.loadData();
        this.render();
        await this.syncToLocalFile();
        this.showToast(`Đã xóa thành công khoản Chi phí Ban "${cpb.scope_of_work || cpbId}"!`, 'success');
      },
    });
  }

  // ==========================================
  // XÓA HỢP ĐỒNG (KÈM PHỤ LỤC, ĐỢT THANH TOÁN & HỒ SƠ LIÊN QUAN)
  // ==========================================
  getAllDescendantContractIds(parentId) {
    const result = [];
    const children = (this.contracts || []).filter((c) => c.parent_id === parentId);
    for (const child of children) {
      result.push(child.id);
      result.push(...this.getAllDescendantContractIds(child.id));
    }
    return result;
  }

  /**
   * Đánh lại số thứ tự (item_index = 1, 2, 3...) liên tục cho các đợt thanh toán của một hợp đồng (chuẩn VBA CPMS Plus)
   */
  async reindexPaymentsForContract(contractId) {
    if (!contractId) return;
    const allPayments = await db.getAll('payments');
    const items = allPayments
      .filter((p) => p.project_id === this.currentProjectId && p.contract_id === contractId && !p.is_header && !String(p.id || '').startsWith('HDR-'))
      .sort((a, b) => {
        const idxDiff = (Number(a.item_index) || 0) - (Number(b.item_index) || 0);
        if (idxDiff !== 0) return idxDiff;
        return String(a.created_at || '').localeCompare(String(b.created_at || ''));
      });
    for (let i = 0; i < items.length; i++) {
      const nextIdx = i + 1;
      if (Number(items[i].item_index) !== nextIdx) {
        items[i].item_index = nextIdx;
        await db.put('payments', items[i]);
      }
    }
  }

  /**
   * Đánh lại SortOrder (1, 2, 3...) liên tục cho các hợp đồng còn lại sau khi xóa (chuẩn VBA CPMS Plus)
   */
  async reindexContractsSortOrder() {
    const raw = (await db.getAll('contracts'))
      .filter((c) => c.project_id === this.currentProjectId && !c.is_cpb && c.contract_type !== 'CPB');

    const parseDateMs = (val) => {
      if (!val) return Number.MAX_SAFE_INTEGER;
      const s = String(val).trim();
      const isoMatch = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
      if (isoMatch) return new Date(Number(isoMatch[1]), Number(isoMatch[2]) - 1, Number(isoMatch[3])).getTime();
      const vnMatch = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
      if (vnMatch) return new Date(Number(vnMatch[3]), Number(vnMatch[2]) - 1, Number(vnMatch[1])).getTime();
      const t = new Date(s).getTime();
      return Number.isNaN(t) ? Number.MAX_SAFE_INTEGER : t;
    };
    const cmp = (a, b) => {
      const da = parseDateMs(a.signing_date);
      const dbMs = parseDateMs(b.signing_date);
      if (da !== dbMs) return da - dbMs;
      const sa = Number(a.sort_order) || 0;
      const sb = Number(b.sort_order) || 0;
      if (sa !== sb) return sa - sb;
      return String(a.id || '').localeCompare(String(b.id || ''), undefined, { numeric: true, sensitivity: 'base' });
    };

    const sortGroup = (items) => {
      const idSet = new Set(items.map((x) => x.id));
      const childrenByParent = new Map();
      const roots = [];
      items.forEach((c) => {
        if (c.parent_id && idSet.has(c.parent_id)) {
          if (!childrenByParent.has(c.parent_id)) childrenByParent.set(c.parent_id, []);
          childrenByParent.get(c.parent_id).push(c);
        } else {
          roots.push(c);
        }
      });
      roots.sort(cmp);
      const ordered = [];
      const visited = new Set();
      const walk = (node) => {
        if (!node || visited.has(node.id)) return;
        visited.add(node.id);
        ordered.push(node);
        (childrenByParent.get(node.id) || []).slice().sort(cmp).forEach(walk);
      };
      roots.forEach(walk);
      items.forEach((c) => { if (!visited.has(c.id)) ordered.push(c); });
      return ordered;
    };

    for (const grpItems of [sortGroup(raw.filter((c) => c.group === 'A')), sortGroup(raw.filter((c) => c.group !== 'A'))]) {
      for (let i = 0; i < grpItems.length; i++) {
        const nextOrder = i + 1;
        if (Number(grpItems[i].sort_order) !== nextOrder) {
          grpItems[i].sort_order = nextOrder;
          await db.put('contracts', grpItems[i]);
        }
      }
    }
  }

  /**
   * Xóa đợt thanh toán an toàn và đánh lại số thứ tự các đợt còn lại của hợp đồng
   */
  async deletePaymentSafe(paymentId) {
    if (!paymentId) return;
    const target = (this.payments || []).find((p) => p.id === paymentId) || await db.get('payments', paymentId);
    const contractId = target?.contract_id;
    await db.delete('payments', paymentId);
    if (contractId) {
      await this.reindexPaymentsForContract(contractId);
    }
  }

  async deleteContract(contractId) {
    const contract = (this.contracts || []).find((c) => c.id === contractId);
    if (!contract) return;

    const descendantIds = this.getAllDescendantContractIds(contractId);
    const allIds = [contractId, ...descendantIds];

    const delPayments = (this.payments || []).filter((p) => allIds.includes(p.contract_id) || allIds.includes(p.parent_id));
    const delDocs = (this.documents || []).filter((d) => allIds.includes(d.contract_id));

    const okDelete = await this.confirmAsync({
      title: 'Xác nhận xóa Hợp đồng',
      message: `Bạn có chắc chắn muốn xóa Hợp đồng "${contract.contract_no || contract.id}" không?`,
      subMessage:
        descendantIds.length > 0 || delPayments.length > 0 || delDocs.length > 0
          ? `Sẽ xóa theo: ${descendantIds.length} Phụ lục/Gói con, ${delPayments.length} đợt thanh toán và ${delDocs.length} hồ sơ liên quan. Hành động này không thể hoàn tác!`
          : 'Dữ liệu sẽ được tự động đồng bộ sang file CPMS. Hành động này không thể hoàn tác!',
      confirmText: 'Xóa hợp đồng',
      cancelText: 'Hủy bỏ',
      confirmType: 'danger',
    });
    if (!okDelete) return;

    try {
      // Gỡ liên kết ở các hợp đồng khác đang trỏ tới hợp đồng bị xóa
      for (const other of (this.contracts || [])) {
        if (!allIds.includes(other.id) && allIds.includes(other.linked_contract_id)) {
          other.linked_contract_id = '';
          await db.put('contracts', other);
        }
      }

      for (const cid of allIds) {
        await db.delete('contracts', cid);
      }
      for (const p of delPayments) {
        await db.delete('payments', p.id);
      }
      for (const d of delDocs) {
        await db.delete('documents', d.id);
      }

      await this.reindexContractsSortOrder();
      await this.loadData();
      await this.syncToLocalFile();

      // Đóng modal chi tiết nếu đang mở
      document.getElementById('contract-detail-modal')?.remove();
      document.querySelectorAll('.modal-overlay').forEach((m) => m.remove());

      const activeCpmsTab = window.app?.currentCpmsTab || 'contracts';
      this.render();
      if (window.app) {
        await window.app.updateDashboardStats();
      }

      // Giữ nguyên giao diện ở tab hiện tại (không bị nhảy về Tổng quan)
      if (window.app && window.app.switchCpmsTab) {
        window.app.switchCpmsTab(activeCpmsTab);
      } else {
        this.updateEmptyStateUI(activeCpmsTab);
      }

      alert(`Đã xóa thành công Hợp đồng "${contract.contract_no || contract.id}"!`);
    } catch (err) {
      console.error('Lỗi khi xóa hợp đồng:', err);
      alert('Không thể xóa hợp đồng: ' + (err.message || err));
    }
  }

  // ==========================================
  // FORM NHẬP / SỬA HỢP ĐỒNG HOẶC PHỤ LỤC (CHUẨN CPMS PLUS)
  // ==========================================
  openContractFormModal(editContract = null, parentContract = null) {
    const isEdit = !!editContract;
    const isAddingAppendix = !isEdit && !!parentContract;
    const targetParent = isEdit ? (editContract.parent_id ? this.contracts.find((c) => c.id === editContract.parent_id) : null) : parentContract;
    const isAppendix = (isEdit && !!editContract.parent_id) || isAddingAppendix;
    const isRootLevel = !isAddingAppendix && (!editContract || !editContract.parent_id || editContract.level === 0);

    let currentSelectGroup = editContract
      ? editContract.group
      : parentContract
      ? parentContract.group
      : this.currentGroup;

    // Sinh mã tự động chuẩn CPMS phân cấp đa tầng (disabled không cho sửa tay)
    let formId = '';
    if (isEdit) {
      formId = editContract.id;
    } else if (isAddingAppendix) {
      formId = CPMSImporterExporter.generateNextContractID(parentContract, this.contracts, parentContract.group);
    } else {
      formId = CPMSImporterExporter.generateNextContractID(null, this.contracts, currentSelectGroup);
    }

    // Giá trị ban đầu (nếu thêm phụ lục thì kế thừa từ hợp đồng cha)
    const baseSource = editContract || parentContract || {};
    const defaultContractType = isAddingAppendix
      ? (parentContract.parent_id ? 'Sub-Package' : 'Appendix')
      : isEdit
      ? (editContract.contract_type || (isAppendix ? 'Appendix' : 'MAIN'))
      : 'MAIN';

    const effectiveParentForAdditive = parentContract || (editContract?.parent_id ? (this.contracts || []).find((x) => x.id === editContract.parent_id) : null);
    const parentIsProvisional = this.isParentProvisionalForAppendix(effectiveParentForAdditive);
    const isAdditive = parentIsProvisional
      ? true
      : editContract
      ? (editContract.is_additive === true || editContract.is_additive === 1 || editContract.is_additive === '1')
      : false; // Mặc định phụ lục mới của HĐ cố định là Không cộng dồn

    const curPrj = this.projects.find((p) => p.id === this.currentProjectId) || {};

    // Sửa giá trị mặc định Bên A: Không để mặc định là CLI
    let defaultCompanyA = editContract?.company_a || baseSource.company_a || '';
    if (!defaultCompanyA) {
      if (curPrj.client && curPrj.client.trim().toUpperCase() !== 'CLI' && curPrj.client.trim() !== 'Chủ đầu tư') {
        defaultCompanyA = curPrj.client.trim();
      } else {
        const foundA = (this.contracts || []).find((c) => c.group === 'A' && c.company_a && c.company_a.trim().toUpperCase() !== 'CLI');
        if (foundA) defaultCompanyA = foundA.company_a.trim();
      }
    }

    let defaultCompanyB = editContract?.company_b || baseSource.company_b || '';
    let defaultCompanyB2 = editContract?.company_b2 || baseSource.company_b2 || '';

    // Tự động suy luận Mã Code nếu chưa có
    let defaultCodeA = editContract?.code_a || baseSource.code_a || '';
    if (!defaultCodeA && defaultCompanyA) {
      defaultCodeA = this.getCompanyCodeByName(defaultCompanyA, 'A');
    }

    let defaultCodeB = editContract?.code_b || editContract?.company_code || baseSource.code_b || baseSource.company_code || '';
    if (!defaultCodeB && defaultCompanyB) {
      defaultCodeB = this.getCompanyCodeByName(defaultCompanyB, 'B');
    }

    let defaultCodeB2 = editContract?.code_b2 || baseSource.code_b2 || '';
    if (!defaultCodeB2 && defaultCompanyB2) {
      defaultCodeB2 = this.getCompanyCodeByName(defaultCompanyB2, 'B');
    }

    const hasJointVentureB2 = Boolean(
      (isEdit || isAddingAppendix) && (
        String(defaultCompanyB2 || '').trim() ||
        String(defaultCodeB2 || '').trim() ||
        String(editContract?.tax_code_b2 || baseSource?.tax_code_b2 || '').trim() ||
        String(editContract?.rep_b2 || baseSource?.rep_b2 || '').trim() ||
        String(editContract?.contact_person_b2 || baseSource?.contact_person_b2 || '').trim()
      )
    );

    const currentLinkedId = editContract?.linked_contract_id || baseSource.linked_contract_id || '';

    // Thu thập danh sách gợi ý dữ liệu đã có trong dự án
    const getUnique = (prop) => {
      const set = new Set();
      (this.contracts || []).forEach((c) => {
        const val = c[prop];
        if (val && String(val).trim()) set.add(String(val).trim());
      });
      return Array.from(set);
    };

    const companiesA = getUnique('company_a');
    const codesA = Array.from(new Set([...getUnique('code_a'), 'CLI', 'VEC', 'CHUDT', 'CDT', 'PMU'].filter(Boolean)));
    const taxCodesA = getUnique('tax_code_a');
    const repsA = getUnique('rep_a');
    const contactsA = getUnique('contact_person_a');

    const companiesB = getUnique('company_b');
    const codesB = Array.from(new Set([...getUnique('code_b'), ...getUnique('company_code'), 'CTC', 'VNCN', 'NSH', 'KD', 'TID', 'HHG', 'HD', 'EC-KD', 'EC-PHC', 'EC-TG', 'EC-NSH'].filter(Boolean)));
    const repsB = getUnique('rep_b');
    const taxCodesB1 = getUnique('tax_code');
    const contactsB = getUnique('contact_person_b');

    const companiesB2 = getUnique('company_b2');
    const codesB2 = Array.from(new Set([...getUnique('code_b2'), 'CTC', 'VNCN', 'NSH', 'KD', 'TID', 'HHG', 'EC-KD'].filter(Boolean)));
    const repsB2 = getUnique('rep_b2');
    const taxCodesB2 = getUnique('tax_code_b2');
    const contactsB2 = getUnique('contact_person_b2');

    const payees = getUnique('payee');
    const bankAccounts = getUnique('bank_account');
    const bankNames = getUnique('bank_name');

    // Danh sách hợp đồng mẫu & HĐ liên kết
    const sampleContracts = (this.contracts || []).filter((c) => !c.is_cpb && c.contract_type !== 'CPB');
    const contractsA = (this.contracts || []).filter((c) => c.group === 'A' && !c.is_cpb);
    const contractsB = (this.contracts || []).filter((c) => c.group === 'B' && !c.is_cpb);

    let formTitle = 'Thêm Hợp đồng mới';
    if (isEdit) {
      formTitle = isAppendix ? `Chỉnh sửa Phụ lục: ${editContract.contract_no || editContract.id}` : `Chỉnh sửa Hợp đồng: ${editContract.contract_no || editContract.id}`;
    } else if (isAddingAppendix) {
      formTitle = `Thêm Phụ lục cho Hợp đồng: ${parentContract.contract_no || parentContract.id}`;
    }

    const modal = document.createElement('div');
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 860px; max-height: 92vh; display: flex; flex-direction: column;">
        <div class="modal-header" style="flex-shrink: 0; border-bottom: 1px solid var(--border-color); padding: 14px 20px;">
          <div>
            <div style="font-size: 0.8rem; color: var(--primary); font-weight: 700; text-transform: uppercase; letter-spacing: 0.5px;">
              <i class="fa-solid fa-folder-open"></i> ${curPrj.name || 'Dự án CPMS'}
            </div>
            <h3 style="font-size: 1.15rem; font-weight: 800; margin-top: 2px;">
              ${formTitle}
            </h3>
          </div>
          <button class="button button-outline btn-close-submodal" style="padding: 4px 8px;"><i class="fa-solid fa-xmark"></i></button>
        </div>

        <div class="modal-body" style="overflow-y: auto; overflow-x: hidden; padding: 20px; box-sizing: border-box; width: 100%;">
          <form id="form-contract" style="width: 100%; box-sizing: border-box;">
            ${
              !isEdit && sampleContracts.length > 0
                ? `
                <div style="background: #eff6ff; border: 1px solid #bfdbfe; border-radius: var(--radius-sm); padding: 10px 14px; margin-bottom: 16px;">
                  <label class="form-label" style="font-size: 0.82rem; font-weight: 700; color: #1e40af; margin-bottom: 4px; display: flex; align-items: center; gap: 6px;">
                    <i class="fa-solid fa-copy"></i> Sao chép từ Hợp đồng mẫu đã có (Tự động điền nhanh):
                  </label>
                  <select id="contract-template-picker" class="form-control" style="font-size: 0.85rem; background: #fff;">
                    <option value="">-- Chọn một hợp đồng trong dự án để sao chép thông tin --</option>
                    ${sampleContracts.map((sc) => `<option value="${sc.id}">[Nhóm ${sc.group}] ${sc.id} — ${sc.contract_no} (${sc.company_b || sc.company_a || 'Chưa rõ đối tác'})</option>`).join('')}
                  </select>
                  <small style="color: #64748b; font-size: 0.73rem;">Khi chọn, hệ thống tự động điền: Bên A, Bên B, Mã Code, Mã số thuế, Người đại diện, Tài khoản ngân hàng... Bạn chỉ cần nhập số HĐ mới, ngày ký và giá trị.</small>
                </div>
              `
                : ''
            }

            <!-- 1. THÔNG TIN HỢP ĐỒNG & PHÂN CẤP -->
            <div style="font-weight: 700; font-size: 0.95rem; color: var(--primary); margin-bottom: 12px; display: flex; align-items: center; gap: 8px; border-bottom: 2px solid #e2e8f0; padding-bottom: 6px;">
              <i class="fa-solid fa-file-invoice"></i> Thông tin Hợp đồng & Phân cấp
            </div>

            <div class="form-grid-2">
              <div class="form-group">
                <label class="form-label" style="display: flex; justify-content: space-between;">
                  <span>Mã hợp đồng *</span>
                  <span style="font-weight: normal; color: var(--danger); font-size: 0.75rem;"><i class="fa-solid fa-lock"></i> Tự động</span>
                </label>
                <input type="text" class="form-control" id="contract-input-id" name="id" value="${formId}" readonly style="background: #f1f5f9; color: #334155; font-weight: 700; font-family: monospace; cursor: not-allowed;" required>
              </div>

              <div class="form-group">
                <label class="form-label">Phân nhóm *</label>
                <select class="form-control" id="contract-select-group" name="group" ${isAppendix || isEdit ? 'disabled' : ''} style="${isAppendix || isEdit ? 'background: #f1f5f9; cursor: not-allowed;' : ''}">
                  <option value="A" ${currentSelectGroup === 'A' ? 'selected' : ''}>Nhóm A: Chủ đầu tư / Tổng thầu (Dòng tiền thu)</option>
                  <option value="B" ${currentSelectGroup === 'B' ? 'selected' : ''}>Nhóm B: Nhà thầu phụ / Nhà cung cấp (Dòng tiền chi)</option>
                </select>
                ${isAppendix || isEdit ? `<input type="hidden" name="group" value="${currentSelectGroup}">` : ''}
              </div>
            </div>

            <div class="form-grid-3">
              <div class="form-group">
                <label class="form-label">Số hiệu hợp đồng / Phụ lục *</label>
                <input type="text" class="form-control" name="contract_no" id="input-contract-no" value="${editContract?.contract_no || (isAddingAppendix ? `APP-${String((this.getDirectChildren(parentContract.id).length || 0) + 1).padStart(2, '0')}` : '')}" placeholder="Vd: 114/2023/HĐXD/VINAE&C-CTC hoặc APP-08" required>
              </div>

              <div class="form-group">
                <label class="form-label">Loại hợp đồng *</label>
                <select class="form-control" name="contract_type" id="select-contract-type">
                  ${
                    isRootLevel
                      ? `<option value="MAIN" selected>Hợp đồng chính (MAIN)</option>`
                      : `
                        <option value="Appendix" ${defaultContractType === 'Appendix' ? 'selected' : ''}>Phụ lục hợp đồng (Appendix)</option>
                        <option value="Sub-Package" ${defaultContractType === 'Sub-Package' ? 'selected' : ''}>Gói thầu con (Sub-Package)</option>
                      `
                  }
                </select>
              </div>

              <div class="form-group">
                <label class="form-label">Phân loại hợp đồng</label>
                <select class="form-control" name="category" id="select-category">
                  <option value="Construction" ${(editContract?.category || baseSource.category) === 'Construction' ? 'selected' : ''}>Thi công / Xây lắp (Construction)</option>
                  <option value="Procurement" ${(editContract?.category || baseSource.category) === 'Procurement' ? 'selected' : ''}>Mua sắm vật tư (Procurement)</option>
                  <option value="Consultancy" ${(editContract?.category || baseSource.category) === 'Consultancy' ? 'selected' : ''}>Tư vấn giám sát / Thẩm tra (Consultancy)</option>
                  <option value="Design" ${(editContract?.category || baseSource.category) === 'Design' ? 'selected' : ''}>Thiết kế / Khảo sát (Design)</option>
                  <option value="Equipment" ${(editContract?.category || baseSource.category) === 'Equipment' ? 'selected' : ''}>Thiết bị MEP / Cơ điện (Equipment)</option>
                  <option value="Service" ${(editContract?.category || baseSource.category) === 'Service' ? 'selected' : ''}>Dịch vụ thí nghiệm / Vệ sinh (Service)</option>
                  <option value="Maintenance" ${(editContract?.category || baseSource.category) === 'Maintenance' ? 'selected' : ''}>Bảo trì / Vận hành (Maintenance)</option>
                  <option value="Rental" ${(editContract?.category || baseSource.category) === 'Rental' ? 'selected' : ''}>Thuê thiết bị / Nhân công (Rental)</option>
                  <option value="Design & Build" ${(editContract?.category || baseSource.category) === 'Design & Build' ? 'selected' : ''}>Tổng thầu EPC / D&B (Design & Build)</option>
                  <option value="Khác" ${(editContract?.category || baseSource.category) === 'Khác' || !(editContract?.category || baseSource.category) ? 'selected' : ''}>Khác / Chưa phân loại</option>
                </select>
              </div>
            </div>

            <!-- NỘI DUNG / PHẠM VI CÔNG VIỆC -->
            <div class="form-group">
              <label class="form-label">Nội dung / Phạm vi công việc</label>
              <textarea class="form-control" name="scope_of_work" id="input-scope-of-work" rows="2" placeholder="Tên hạng mục thi công, mua sắm thiết bị, tư vấn...">${editContract?.scope_of_work || (isAddingAppendix ? `Phụ lục bổ sung khối lượng cho ${parentContract.contract_no}` : '')}</textarea>
            </div>

            <div class="form-grid-3">
              <div class="form-group">
                <label class="form-label">Ngày ký *</label>
                <input type="date" class="form-control" name="signing_date" id="input-signing-date" value="${this.formatDateForInput(editContract?.signing_date) || new Date().toISOString().slice(0, 10)}" required>
              </div>

              <div class="form-group">
                <label class="form-label">Ngày kết thúc</label>
                <input type="date" class="form-control" name="end_date" id="input-end-date" value="${this.formatDateForInput(editContract?.end_date)}">
              </div>

              <div class="form-group">
                <label class="form-label">Tình trạng</label>
                <select class="form-control" name="status" id="select-status">
                  <option value="Active" ${editContract?.status === 'Active' || !editContract ? 'selected' : ''}>Đang thực hiện (Active)</option>
                  <option value="Completed" ${this.isContractCompleted(editContract) ? 'selected' : ''}>Đã quyết toán (Completed)</option>
                  <option value="Suspended" ${editContract?.status === 'Suspended' ? 'selected' : ''}>Tạm ngưng (Suspended)</option>
                  <option value="Cancel" ${this.isContractCanceled(editContract) ? 'selected' : ''}>Đã hủy (Cancel)</option>
                </select>
              </div>
            </div>

            <!-- HỢP ĐỒNG LIÊN KẾT TƯƠNG TỰ (TÌM KIẾM & ĐỒNG BỘ 2 CHIỀU) -->
            <div class="form-group" style="background: #f8fafc; border: 1px dashed #cbd5e1; border-radius: var(--radius-sm); padding: 12px; margin-top: 4px; position: relative;">
              <input type="hidden" name="linked_contract_id" id="input-linked-contract-id" value="${currentLinkedId}">
              <label class="form-label" style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px;">
                <span style="font-weight: 700; color: #4338ca;"><i class="fa-solid fa-link" style="color: #6366f1;"></i> Hợp đồng liên kết tương tự</span>
                <small style="color: var(--text-muted); font-size: 0.75rem;">Liên kết HĐ nhóm A-B</small>
              </label>

              <!-- Box hiển thị trạng thái hợp đồng đã liên kết -->
              <div id="linked-contract-display-container"></div>

              <!-- Dropdown Tìm kiếm Hợp đồng Liên kết -->
              <div id="linked-contract-search-panel" class="hidden" style="margin-top: 8px; background: #ffffff; border: 1px solid #c7d2fe; border-radius: 6px; box-shadow: 0 4px 14px rgba(0,0,0,0.08); padding: 10px;">
                <div style="display: flex; gap: 8px; margin-bottom: 8px; align-items: center;">
                  <div style="position: relative; flex: 1;">
                    <i class="fa-solid fa-magnifying-glass" style="position: absolute; left: 10px; top: 10px; color: #94a3b8; font-size: 0.85rem;"></i>
                    <input type="text" id="input-search-linked-term" class="form-control" style="padding-left: 32px; font-size: 0.85rem;" placeholder="Tìm theo số hiệu HĐ, đối tác, nội dung gói thầu (gõ không dấu)...">
                  </div>
                  <label style="display: inline-flex; align-items: center; gap: 5px; font-size: 0.8rem; font-weight: 600; color: #334155; cursor: pointer; white-space: nowrap; user-select: none;">
                    <input type="checkbox" id="chk-linked-show-all" style="cursor: pointer;">
                    <span>Tất cả</span>
                  </label>
                  <button type="button" class="button button-outline" id="btn-close-linked-search" style="padding: 4px 10px; font-size: 0.8rem;">Đóng</button>
                </div>
                <div id="linked-contracts-list" style="max-height: 220px; overflow-y: auto; display: flex; flex-direction: column; gap: 4px;">
                  <!-- Render động các lựa chọn hợp đồng -->
                </div>
              </div>
            </div>

            <!-- 2. ĐỐI TÁC & THÔNG TIN GÓI THẦU -->
            <div style="font-weight: 700; font-size: 0.95rem; color: #4f46e5; margin: 18px 0 12px; display: flex; align-items: center; gap: 8px; border-bottom: 2px solid #e2e8f0; padding-bottom: 6px;">
              <i class="fa-solid fa-handshake"></i> Đối tác & Thông tin gói thầu
            </div>

            <!-- KHỐI BÊN A (CHỦ ĐẦU TƯ / TỔNG THẦU) -->
            <div class="partner-card-block" style="background: rgba(37, 99, 235, 0.06); border: 1px solid rgba(37, 99, 235, 0.28); border-left: 4px solid #2563eb;">
              <div style="font-weight: 700; font-size: 0.88rem; color: #1d4ed8; margin-bottom: 10px; display: flex; align-items: center; gap: 6px;">
                <i class="fa-solid fa-building" style="color: #2563eb;"></i> Bên A (Chủ đầu tư / Tổng thầu)
              </div>

              <!-- Hàng 1: Tên Bên A & Mã Code A -->
              <div class="form-grid-pair">
                <div class="form-group">
                  <label class="form-label">Tên công ty Bên A</label>
                  <div class="custom-autocomplete-wrap">
                    <input type="text" class="form-control" name="company_a" id="input-company-a" autocomplete="off" value="${defaultCompanyA}" placeholder="Vd: Công ty Cổ phần Xây dựng và Kỹ thuật Việt Nam">
                    <div class="autocomplete-dropdown hidden"></div>
                  </div>
                </div>

                <div class="form-group">
                  <label class="form-label">Mã Code A</label>
                  <div class="custom-autocomplete-wrap">
                    <input type="text" class="form-control" name="code_a" id="input-code-a" autocomplete="off" value="${defaultCodeA}" placeholder="Vd: CLI, VEC" style="text-transform: uppercase; font-family: monospace; font-weight: 600;">
                    <div class="autocomplete-dropdown hidden"></div>
                  </div>
                </div>
              </div>

              <!-- Hàng 2: Mã số thuế Bên A, Người đại diện Bên A, Người liên hệ Bên A -->
              <div class="form-grid-3">
                <div class="form-group">
                  <label class="form-label"><i class="fa-solid fa-barcode" style="color: #059669;"></i> Mã số thuế Bên A</label>
                  <div class="custom-autocomplete-wrap">
                    <input type="text" class="form-control" name="tax_code_a" id="input-tax-code-a" autocomplete="off" value="${editContract?.tax_code_a || baseSource.tax_code_a || ''}" placeholder="Vd: 0101234567">
                    <div class="autocomplete-dropdown hidden"></div>
                  </div>
                </div>

                <div class="form-group">
                  <label class="form-label">Người đại diện Bên A</label>
                  <div class="custom-autocomplete-wrap">
                    <input type="text" class="form-control" name="rep_a" id="input-rep-a" autocomplete="off" value="${editContract?.rep_a || baseSource.rep_a || ''}" placeholder="Họ tên người đại diện pháp luật">
                    <div class="autocomplete-dropdown hidden"></div>
                  </div>
                </div>

                <div class="form-group">
                  <label class="form-label">Người liên hệ Bên A</label>
                  <div class="custom-autocomplete-wrap">
                    <input type="text" class="form-control" name="contact_person_a" id="input-contact-a" autocomplete="off" value="${editContract?.contact_person_a || baseSource.contact_person_a || ''}" placeholder="Họ tên & số điện thoại liên hệ">
                    <div class="autocomplete-dropdown hidden"></div>
                  </div>
                </div>
              </div>
            </div>

            <!-- KHỐI BÊN B (NHÀ THẦU PHỤ / NHÀ CUNG CẤP) -->
            <div class="partner-card-block" style="background: rgba(245, 158, 11, 0.07); border: 1px solid rgba(245, 158, 11, 0.32); border-left: 4px solid #d97706;">
              <div style="font-weight: 700; font-size: 0.88rem; color: #b45309; margin-bottom: 10px; display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap;">
                <span style="display: flex; align-items: center; gap: 6px;">
                  <i class="fa-solid fa-users-gear" style="color: #d97706;"></i> Liên danh Nhà thầu Bên B (Nhà thầu phụ / Nhà cung cấp)
                </span>
                <button type="button" id="btn-toggle-add-b2" class="button button-outline button-sm ${hasJointVentureB2 ? 'hidden' : ''}" style="font-size: 0.76rem; padding: 3px 10px;">
                  <i class="fa-solid fa-plus"></i> Thêm nhà thầu liên danh
                </button>
              </div>
              
              <!-- NHÀ THẦU B1 (CHÍNH) -->
              <div style="padding-bottom: 4px;">
                <div class="form-grid-pair">
                  <div class="form-group">
                    <label class="form-label">Nhà thầu B1 (Chính) *</label>
                    <div class="custom-autocomplete-wrap">
                      <input type="text" class="form-control" name="company_b" id="input-company-b" autocomplete="off" value="${defaultCompanyB}" placeholder="Tên công ty đứng đầu liên danh / Nhà thầu chính" required>
                      <div class="autocomplete-dropdown hidden"></div>
                    </div>
                  </div>

                  <div class="form-group">
                    <label class="form-label">Mã Code B1 *</label>
                    <div class="custom-autocomplete-wrap">
                      <input type="text" class="form-control" name="code_b" id="input-code-b" autocomplete="off" value="${defaultCodeB}" placeholder="Vd: CTC, VNCN" style="text-transform: uppercase; font-family: monospace; font-weight: 600;">
                      <div class="autocomplete-dropdown hidden"></div>
                    </div>
                  </div>
                </div>

                <div class="form-grid-3">
                  <div class="form-group">
                    <label class="form-label"><i class="fa-solid fa-barcode" style="color: #059669;"></i> Mã số thuế B1</label>
                    <div class="custom-autocomplete-wrap">
                      <input type="text" class="form-control" name="tax_code" id="input-tax-code-b" autocomplete="off" value="${editContract?.tax_code || baseSource.tax_code || ''}" placeholder="Vd: 0101234567">
                      <div class="autocomplete-dropdown hidden"></div>
                    </div>
                  </div>

                  <div class="form-group">
                    <label class="form-label">Người đại diện B1</label>
                    <div class="custom-autocomplete-wrap">
                      <input type="text" class="form-control" name="rep_b" id="input-rep-b" autocomplete="off" value="${editContract?.rep_b || baseSource.rep_b || ''}" placeholder="Họ tên đại diện Bên B1">
                      <div class="autocomplete-dropdown hidden"></div>
                    </div>
                  </div>

                  <div class="form-group">
                    <label class="form-label">Người liên hệ B1</label>
                    <div class="custom-autocomplete-wrap">
                      <input type="text" class="form-control" name="contact_person_b" id="input-contact-b" autocomplete="off" value="${editContract?.contact_person_b || baseSource.contact_person_b || ''}" placeholder="Họ tên & số ĐT liên hệ">
                      <div class="autocomplete-dropdown hidden"></div>
                    </div>
                  </div>
                </div>
              </div>

              <!-- NHÀ THẦU B2 (LIÊN DANH) -->
              <div id="contract-b2-joint-wrap" class="${hasJointVentureB2 ? '' : 'hidden'}" style="border-top: 1px dashed #cbd5e1; padding-top: 12px; margin-top: 10px;">
                <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px;">
                  <span style="font-size: 0.78rem; font-weight: 700; color: #475569;">Nhà thầu liên danh (B2)</span>
                  <button type="button" id="btn-remove-b2-joint" class="button button-outline button-sm" style="font-size: 0.72rem; padding: 2px 8px; color: #dc2626; border-color: #fecaca;">
                    <i class="fa-solid fa-xmark"></i> Bỏ liên danh B2
                  </button>
                </div>
                <div class="form-grid-pair">
                  <div class="form-group">
                    <label class="form-label">Nhà thầu B2 (Liên danh nếu có)</label>
                    <div class="custom-autocomplete-wrap">
                      <input type="text" class="form-control" name="company_b2" id="input-company-b2" autocomplete="off" value="${defaultCompanyB2}" placeholder="Tên công ty liên danh B2 (để trống nếu không có)">
                      <div class="autocomplete-dropdown hidden"></div>
                    </div>
                  </div>

                  <div class="form-group">
                    <label class="form-label">Mã Code B2</label>
                    <div class="custom-autocomplete-wrap">
                      <input type="text" class="form-control" name="code_b2" id="input-code-b2" autocomplete="off" value="${defaultCodeB2}" placeholder="Vd: EC-KD" style="text-transform: uppercase; font-family: monospace; font-weight: 600;">
                      <div class="autocomplete-dropdown hidden"></div>
                    </div>
                  </div>
                </div>

                <div class="form-grid-3">
                  <div class="form-group">
                    <label class="form-label"><i class="fa-solid fa-barcode" style="color: #059669;"></i> Mã số thuế B2</label>
                    <div class="custom-autocomplete-wrap">
                      <input type="text" class="form-control" name="tax_code_b2" id="input-tax-code-b2" autocomplete="off" value="${editContract?.tax_code_b2 || baseSource.tax_code_b2 || ''}" placeholder="Vd: 0108765432">
                      <div class="autocomplete-dropdown hidden"></div>
                    </div>
                  </div>

                  <div class="form-group">
                    <label class="form-label">Người đại diện B2</label>
                    <div class="custom-autocomplete-wrap">
                      <input type="text" class="form-control" name="rep_b2" id="input-rep-b2" autocomplete="off" value="${editContract?.rep_b2 || baseSource.rep_b2 || ''}" placeholder="Họ tên đại diện Bên B2">
                      <div class="autocomplete-dropdown hidden"></div>
                    </div>
                  </div>

                  <div class="form-group">
                    <label class="form-label">Người liên hệ B2</label>
                    <div class="custom-autocomplete-wrap">
                      <input type="text" class="form-control" name="contact_person_b2" id="input-contact-b2" autocomplete="off" value="${editContract?.contact_person_b2 || baseSource.contact_person_b2 || ''}" placeholder="Họ tên & số ĐT liên hệ">
                      <div class="autocomplete-dropdown hidden"></div>
                    </div>
                  </div>
                </div>
              </div>
            </div>

            <!-- KHỐI GIÁ TRỊ HỢP ĐỒNG, TỶ GIÁ & PHÂN LOẠI -->
            <div style="background: #f8fafc; border: 1px solid #e2e8f0; border-radius: var(--radius-sm); padding: 14px; margin-bottom: 14px;">
              <div style="font-weight: 700; font-size: 0.88rem; color: #1e40af; margin-bottom: 10px; display: flex; align-items: center; justify-content: space-between;">
                <span><i class="fa-solid fa-coins" style="color: #eab308;"></i> Giá trị hợp đồng & Tỷ giá quy đổi</span>
                <span id="converted-vnd-badge" style="font-size: 0.78rem; font-weight: 600; color: #15803d; background: #dcfce7; padding: 2px 10px; border-radius: 12px; border: 1px solid #bbf7d0;">
                  Quy đổi: <strong id="converted-vnd-text">0 đ</strong>
                </span>
              </div>

              <div class="form-grid-3">
                <div class="form-group">
                  <label class="form-label">Giá trị ký kết (Nguyên tệ) *</label>
                  <input type="text" inputmode="numeric" class="form-control currency-input" name="contract_val" id="input-contract-val" value="${this.formatNumberWithDots(editContract?.contract_val || 0)}" required style="font-weight: 700; color: var(--primary);">
                  <small style="color: #64748b; font-size: 0.72rem;">Số tiền nguyên tệ trong HĐ (VND, USD...)</small>
                </div>

                <div class="form-group">
                  <label class="form-label">Tỷ giá (Exchange Rate)</label>
                  <input type="number" step="any" class="form-control" name="exchange_rate" id="input-exchange-rate" value="${editContract?.exchange_rate || baseSource.exchange_rate || 1}" style="font-weight: 600;">
                  <small style="color: #64748b; font-size: 0.72rem;">Mặc định là 1 nếu ký tiền VNĐ</small>
                </div>

                <div class="form-group">
                  <label class="form-label"><i class="fa-solid fa-money-bill-wave" style="color: #16a34a;"></i> Giá trị quy đổi (VNĐ)</label>
                  <input type="text" class="form-control" id="input-converted-vnd" readonly style="background: #f0fdf4; border-color: #86efac; color: #15803d; font-weight: 800; font-family: monospace; cursor: not-allowed;" value="0 đ">
                  <small style="color: #16a34a; font-size: 0.72rem;">= Giá trị ký kết × Tỷ giá</small>
                </div>
              </div>

              ${
                isAppendix
                  ? `
                <!-- TÙY CHỌN TÍNH TOÁN GIÁ TRỊ PHỤ LỤC -->
                <div style="background: #ffffff; border: 1px dashed #cbd5e1; border-radius: var(--radius-sm); padding: 12px 14px; margin-top: 14px;">
                  <label class="form-label" style="font-weight: 700; color: #1e40af; margin-bottom: 8px; display: flex; align-items: center; gap: 6px;">
                    <i class="fa-solid fa-calculator" style="color: #3b82f6;"></i> Tùy chọn cộng dồn vào Giá trị Hợp đồng chính:
                  </label>
                  <div style="display: flex; flex-direction: column; gap: 8px; font-size: 0.85rem;">
                    <label style="display: flex; align-items: flex-start; gap: 8px; cursor: pointer; color: #334155;">
                      <input type="radio" name="is_additive" value="0" ${!isAdditive ? 'checked' : ''} style="margin-top: 3px;">
                      <div>
                        <strong>Không cộng dồn vào Hợp đồng chính</strong> <span class="badge" style="background: #f1f5f9; color: #475569; font-size: 0.7rem;">Mặc định chuẩn CPMS</span>
                        <div style="font-size: 0.75rem; color: #64748b; margin-top: 2px;">
                          Giá trị dùng để theo dõi giải ngân riêng của phụ lục này; <u>KHÔNG</u> làm tăng giá trị HĐ chính & Tổng nhóm giải ngân (tránh cộng dồn trùng lặp).
                        </div>
                      </div>
                    </label>
                    <label style="display: flex; align-items: flex-start; gap: 8px; cursor: pointer; color: #334155;">
                      <input type="radio" name="is_additive" value="1" ${isAdditive ? 'checked' : ''} style="margin-top: 3px;">
                      <div>
                        <strong style="color: #059669;"><i class="fa-solid fa-plus-circle"></i> Cộng thêm vào Giá trị Hợp đồng chính (Phụ lục phát sinh / bổ sung)</strong>
                        <div style="font-size: 0.75rem; color: #64748b; margin-top: 2px;">
                          Giá trị quy đổi VNĐ của phụ lục này sẽ được cộng thêm vào tổng giá trị của Hợp đồng chính và Tổng nhóm trong Báo cáo Giải ngân.
                        </div>
                      </div>
                    </label>
                  </div>
                </div>
              `
                  : ''
              }

              <!-- TÙY CHỌN GIÁ TRỊ TẠM TÍNH (ÁP DỤNG CHO CẢ HỢP ĐỒNG CHỦ VÀ PHỤ LỤC) -->
              <div style="background: #fffbeb; border: 1px dashed #fcd34d; border-radius: var(--radius-sm); padding: 10px 14px; margin-top: 12px;">
                <label style="display: flex; align-items: flex-start; gap: 8px; cursor: pointer; color: #92400e; font-size: 0.84rem; margin: 0;">
                  <input type="checkbox" name="is_provisional_val" id="chk-provisional-val" value="1" ${editContract?.is_provisional_val === true || editContract?.is_provisional_val === 1 || editContract?.is_provisional_val === '1' ? 'checked' : ''} style="margin-top: 3px; width: 15px; height: 15px; cursor: pointer; accent-color: #d97706;">
                  <div>
                    <strong>${isAppendix ? 'Giá trị phụ lục này là tạm tính' : 'Giá trị hợp đồng là tạm tính'}</strong>
                    <div style="font-size: 0.75rem; color: #b45309; margin-top: 2px;">
                      Khi tích chọn, giá trị ${isAppendix ? 'phụ lục này' : 'hợp đồng'} sẽ <strong>không tính</strong> vào tổng hợp; hệ thống sẽ tự động lấy <strong>tổng giá trị các phụ lục con</strong> trực thuộc ${isAppendix ? 'phụ lục này' : 'hợp đồng này'} để tổng hợp.
                    </div>
                  </div>
                </label>
              </div>
            </div>

            <!-- 3. THÔNG TIN THỤ HƯỞNG & THANH TOÁN -->
            <div style="font-weight: 700; font-size: 0.95rem; color: #0891b2; margin: 18px 0 12px; display: flex; align-items: center; gap: 8px; border-bottom: 2px solid #e2e8f0; padding-bottom: 6px;">
              <i class="fa-solid fa-building-columns"></i> Thông tin thụ hưởng & Thanh toán
            </div>

            <div class="form-grid-3">
              <div class="form-group">
                <label class="form-label">Đơn vị thụ hưởng</label>
                <div class="custom-autocomplete-wrap">
                  <input type="text" class="form-control" name="payee" id="input-payee" autocomplete="off" value="${editContract?.payee || baseSource.payee || editContract?.company_b || baseSource.company_b || ''}" placeholder="Tên đơn vị thụ hưởng thanh toán">
                  <div class="autocomplete-dropdown hidden"></div>
                </div>
              </div>

              <div class="form-group">
                <label class="form-label">Số tài khoản ngân hàng</label>
                <div class="custom-autocomplete-wrap">
                  <input type="text" class="form-control" name="bank_account" id="input-bank-account" autocomplete="off" value="${editContract?.bank_account || baseSource.bank_account || ''}" placeholder="Vd: 1221 0000 7136 52">
                  <div class="autocomplete-dropdown hidden"></div>
                </div>
              </div>

              <div class="form-group">
                <label class="form-label">Ngân hàng & Chi nhánh</label>
                <div class="custom-autocomplete-wrap">
                  <input type="text" class="form-control" name="bank_name" id="input-bank-name" autocomplete="off" value="${editContract?.bank_name || baseSource.bank_name || ''}" placeholder="Vd: BIDV - Chi nhánh Hà Thành">
                  <div class="autocomplete-dropdown hidden"></div>
                </div>
              </div>
            </div>

            <div style="display: flex; justify-content: flex-end; gap: 10px; margin-top: 20px; padding-top: 14px; border-top: 1px solid var(--border-color);">
              <button type="submit" class="button button-primary" style="font-weight: 600; padding: 6px 16px;">
                <i class="fa-solid fa-floppy-disk"></i> ${isEdit ? 'Lưu thay đổi Hợp đồng' : (isAddingAppendix ? 'Lưu Phụ lục' : 'Lưu Hợp đồng mới')}
              </button>
            </div>
          </form>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    this.setupCurrencyInputListeners(modal);

    const closeSubModal = () => modal.remove();
    modal.querySelectorAll('.btn-close-submodal').forEach((b) => b.addEventListener('click', closeSubModal));

    // Bấm ra ngoài vùng modal-container thì đóng
    this.bindModalOutsideClick(modal, closeSubModal);

    // Khởi tạo Custom Autocomplete Dropdown ngay bên dưới ô nhập
    const setupCustomAutocomplete = (inputEl, items, onSelect = null) => {
      if (!inputEl) return;
      const wrap = inputEl.closest('.custom-autocomplete-wrap');
      if (!wrap) return;
      const dropdown = wrap.querySelector('.autocomplete-dropdown');
      if (!dropdown) return;

      const renderItems = (query = '') => {
        const q = String(query).trim().toLowerCase();
        const filtered = items.filter((it) => {
          if (!it) return false;
          if (!q) return true;
          return String(it).toLowerCase().includes(q);
        });

        if (filtered.length === 0) {
          dropdown.innerHTML = '<div style="padding: 8px 12px; font-size: 0.8rem; color: #94a3b8; text-align: center;">Không có gợi ý phù hợp</div>';
          dropdown.classList.remove('hidden');
          return;
        }

        dropdown.innerHTML = filtered
          .slice(0, 15)
          .map((it) => `<div class="autocomplete-item" data-val="${String(it).replace(/"/g, '&quot;')}">${it}</div>`)
          .join('');

        dropdown.querySelectorAll('.autocomplete-item').forEach((itemEl) => {
          itemEl.addEventListener('mousedown', (e) => {
            e.preventDefault();
            const val = itemEl.getAttribute('data-val');
            inputEl.value = val;
            dropdown.classList.add('hidden');
            inputEl.dispatchEvent(new Event('input', { bubbles: true }));
            inputEl.dispatchEvent(new Event('change', { bubbles: true }));
            if (onSelect) onSelect(val);
          });
        });

        dropdown.classList.remove('hidden');
      };

      inputEl.addEventListener('focus', () => {
        renderItems(inputEl.value);
      });

      inputEl.addEventListener('input', () => {
        renderItems(inputEl.value);
      });

      inputEl.addEventListener('blur', () => {
        setTimeout(() => {
          dropdown.classList.add('hidden');
        }, 220);
      });
    };

    // Thiết lập ẩn/hiện Nhà thầu liên danh B2
    const b2Wrap = modal.querySelector('#contract-b2-joint-wrap');
    const btnAddB2 = modal.querySelector('#btn-toggle-add-b2');
    const btnRemB2 = modal.querySelector('#btn-remove-b2-joint');
    btnAddB2?.addEventListener('click', () => {
      b2Wrap?.classList.remove('hidden');
      btnAddB2.classList.add('hidden');
      modal.querySelector('#input-company-b2')?.focus();
    });
    btnRemB2?.addEventListener('click', () => {
      ['#input-company-b2', '#input-code-b2', '#input-tax-code-b2', '#input-rep-b2', '#input-contact-b2'].forEach((sel) => {
        const el = modal.querySelector(sel);
        if (el) el.value = '';
      });
      b2Wrap?.classList.add('hidden');
      btnAddB2?.classList.remove('hidden');
    });

    // Thiết lập autocomplete cho các trường Bên A
    setupCustomAutocomplete(modal.querySelector('#input-company-a'), companiesA, (selectedName) => {
      const matched = (this.contracts || []).find((c) => c.company_a && c.company_a.trim().toLowerCase() === selectedName.trim().toLowerCase());
      const fillIfEmpty = (sel, newVal) => {
        const el = modal.querySelector(sel);
        if (el && (!el.value || el.value.trim() === '') && newVal) el.value = newVal;
      };
      if (matched) {
        fillIfEmpty('#input-code-a', matched.code_a || this.getCompanyCodeByName(selectedName, 'A'));
        fillIfEmpty('#input-tax-code-a', matched.tax_code_a);
        fillIfEmpty('#input-rep-a', matched.rep_a);
        fillIfEmpty('#input-contact-a', matched.contact_person_a);
      } else {
        fillIfEmpty('#input-code-a', this.getCompanyCodeByName(selectedName, 'A'));
      }
    });
    setupCustomAutocomplete(modal.querySelector('#input-code-a'), codesA);
    setupCustomAutocomplete(modal.querySelector('#input-tax-code-a'), taxCodesA);
    setupCustomAutocomplete(modal.querySelector('#input-rep-a'), repsA);
    setupCustomAutocomplete(modal.querySelector('#input-contact-a'), contactsA);

    // Tự động gợi ý mã code khi người dùng gõ tên công ty Bên A
    const inputCompA = modal.querySelector('#input-company-a');
    const inputCodeA = modal.querySelector('#input-code-a');
    inputCompA?.addEventListener('input', (e) => {
      const autoCode = this.getCompanyCodeByName(e.target.value, 'A');
      if (autoCode && inputCodeA && (!inputCodeA.value || inputCodeA.value.trim() === '')) {
        inputCodeA.value = autoCode;
      }
    });

    // Thiết lập autocomplete cho các trường Bên B1
    setupCustomAutocomplete(modal.querySelector('#input-company-b'), companiesB, (selectedName) => {
      const matched = (this.contracts || []).find((c) => c.company_b && c.company_b.trim().toLowerCase() === selectedName.trim().toLowerCase());
      const fillIfEmpty = (sel, newVal) => {
        const el = modal.querySelector(sel);
        if (el && (!el.value || el.value.trim() === '') && newVal) el.value = newVal;
      };
      if (matched) {
        fillIfEmpty('#input-code-b', matched.code_b || matched.company_code || this.getCompanyCodeByName(selectedName, 'B'));
        fillIfEmpty('#input-tax-code-b', matched.tax_code);
        fillIfEmpty('#input-rep-b', matched.rep_b);
        fillIfEmpty('#input-contact-b', matched.contact_person_b);
        fillIfEmpty('#input-payee', matched.payee || matched.company_b);
        fillIfEmpty('#input-bank-account', matched.bank_account);
        fillIfEmpty('#input-bank-name', matched.bank_name);
      } else {
        fillIfEmpty('#input-code-b', this.getCompanyCodeByName(selectedName, 'B'));
      }
    });
    setupCustomAutocomplete(modal.querySelector('#input-code-b'), codesB);
    setupCustomAutocomplete(modal.querySelector('#input-tax-code-b'), taxCodesB1);
    setupCustomAutocomplete(modal.querySelector('#input-rep-b'), repsB);
    setupCustomAutocomplete(modal.querySelector('#input-contact-b'), contactsB);

    // Tự động gợi ý mã code khi người dùng gõ tên công ty Bên B1
    const inputCompB = modal.querySelector('#input-company-b');
    const inputCodeB = modal.querySelector('#input-code-b');
    inputCompB?.addEventListener('input', (e) => {
      const autoCode = this.getCompanyCodeByName(e.target.value, 'B');
      if (autoCode && inputCodeB && (!inputCodeB.value || inputCodeB.value.trim() === '')) {
        inputCodeB.value = autoCode;
      }
    });

    // Thiết lập autocomplete cho các trường Bên B2
    setupCustomAutocomplete(modal.querySelector('#input-company-b2'), companiesB2, (selectedName) => {
      const matched = (this.contracts || []).find((c) => c.company_b2 && c.company_b2.trim().toLowerCase() === selectedName.trim().toLowerCase());
      const fillIfEmpty = (sel, newVal) => {
        const el = modal.querySelector(sel);
        if (el && (!el.value || el.value.trim() === '') && newVal) el.value = newVal;
      };
      if (matched) {
        fillIfEmpty('#input-code-b2', matched.code_b2 || this.getCompanyCodeByName(selectedName, 'B'));
        fillIfEmpty('#input-tax-code-b2', matched.tax_code_b2);
        fillIfEmpty('#input-rep-b2', matched.rep_b2);
        fillIfEmpty('#input-contact-b2', matched.contact_person_b2);
      } else {
        fillIfEmpty('#input-code-b2', this.getCompanyCodeByName(selectedName, 'B'));
      }
    });
    setupCustomAutocomplete(modal.querySelector('#input-code-b2'), codesB2);
    setupCustomAutocomplete(modal.querySelector('#input-tax-code-b2'), taxCodesB2);
    setupCustomAutocomplete(modal.querySelector('#input-rep-b2'), repsB2);
    setupCustomAutocomplete(modal.querySelector('#input-contact-b2'), contactsB2);

    // Tự động gợi ý mã code khi người dùng gõ tên công ty Bên B2
    const inputCompB2 = modal.querySelector('#input-company-b2');
    const inputCodeB2 = modal.querySelector('#input-code-b2');
    inputCompB2?.addEventListener('input', (e) => {
      const autoCode = this.getCompanyCodeByName(e.target.value, 'B');
      if (autoCode && inputCodeB2 && (!inputCodeB2.value || inputCodeB2.value.trim() === '')) {
        inputCodeB2.value = autoCode;
      }
    });

    // Autocomplete thụ hưởng & Ngân hàng
    setupCustomAutocomplete(modal.querySelector('#input-payee'), payees);
    setupCustomAutocomplete(modal.querySelector('#input-bank-account'), bankAccounts);
    setupCustomAutocomplete(modal.querySelector('#input-bank-name'), bankNames);

    // Component Tìm kiếm & Lựa chọn Hợp đồng liên kết tương tự
    const linkedInput = modal.querySelector('#input-linked-contract-id');
    const linkedDisplay = modal.querySelector('#linked-contract-display-container');
    const linkedSearchPanel = modal.querySelector('#linked-contract-search-panel');
    const linkedSearchTerm = modal.querySelector('#input-search-linked-term');
    const linkedList = modal.querySelector('#linked-contracts-list');
    const btnCloseLinked = modal.querySelector('#btn-close-linked-search');

    const candidateContracts = (this.contracts || []).filter(
      (c) => !c.is_cpb && c.contract_type !== 'CPB' && c.id !== (editContract?.id || '')
    );

    const renderLinkedContractDisplay = (selectedRaw) => {
      if (!linkedDisplay) return;
      const selectedIds = this.parseLinkedContractIds(selectedRaw);
      const cardsHtml = selectedIds.map((sid) => {
        const found = (this.contracts || []).find((c) => c.id === sid);
        if (!found) {
          return `
            <div style="display: flex; align-items: center; justify-content: space-between; background: #fff1f2; border: 1px solid #fecdd3; border-radius: 6px; padding: 7px 10px; margin-bottom: 6px;">
              <div style="font-size: 0.82rem; color: #be123c;">HĐ liên kết: <strong>${sid}</strong> (Không tồn tại trong dự án)</div>
              <button type="button" class="button button-outline btn-remove-linked-item" data-remove-id="${sid}" style="padding: 3px 8px; font-size: 0.74rem; color: #dc2626;">Gỡ</button>
            </div>
          `;
        }
        const isGrpA = found.group === 'A';
        const foundVal = this.formatCurrency(this.calculateTotals(found).totalSigned);
        return `
          <div style="display: flex; align-items: center; justify-content: space-between; background: #ffffff; border: 1px solid #818cf8; border-radius: 6px; padding: 7px 10px; gap: 8px; margin-bottom: 6px;">
            <div style="display: flex; align-items: center; gap: 8px; overflow: hidden;">
              <span class="badge" style="background: ${isGrpA ? '#dbeafe' : '#fef3c7'}; color: ${isGrpA ? '#1e40af' : '#92400e'}; font-weight: 700; flex-shrink: 0;">
                Nhóm ${found.group}
              </span>
              <div style="overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">
                <div style="font-weight: 700; color: #1e1b4b; font-size: 0.86rem;">
                  ${found.contract_no || found.id} <span style="font-size: 0.74rem; color: #64748b; font-weight: normal;">(${found.id})</span>
                  <span style="font-size: 0.78rem; color: #2563eb; font-weight: 700; margin-left: 6px;">• ${foundVal}</span>
                </div>
                <div style="font-size: 0.74rem; color: #475569; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">
                  ${found.company_b || found.company_a || 'Chưa rõ đối tác'} ${found.scope_of_work ? `• ${found.scope_of_work}` : ''}
                </div>
              </div>
            </div>
            <button type="button" class="button button-outline btn-remove-linked-item" data-remove-id="${sid}" style="padding: 3px 8px; font-size: 0.74rem; color: #dc2626; border-color: #fca5a5; flex-shrink: 0;">
              <i class="fa-solid fa-xmark"></i> Gỡ
            </button>
          </div>
        `;
      }).join('');

      linkedDisplay.innerHTML = `
        ${cardsHtml}
        <button type="button" class="button button-outline" id="btn-open-linked-search" style="width: 100%; border-style: dashed; border-color: #cbd5e1; justify-content: center; gap: 8px; padding: 8px 10px; font-size: 0.83rem; color: #4338ca; background: #fff;">
          <i class="fa-solid fa-plus"></i> ${selectedIds.length > 0 ? 'Thêm HĐ liên kết' : 'Chọn hợp đồng liên kết tương tự (Tìm kiếm theo số hiệu, đối tác...)'}
        </button>
      `;
      linkedDisplay.querySelector('#btn-open-linked-search')?.addEventListener('click', () => {
        openLinkedSearch();
      });
      linkedDisplay.querySelectorAll('.btn-remove-linked-item').forEach((btn) => {
        btn.addEventListener('click', () => {
          const rid = btn.getAttribute('data-remove-id') || '';
          const nextIds = this.parseLinkedContractIds(linkedInput?.value).filter((x) => x !== rid);
          const nextVal = this.serializeLinkedContractIds(nextIds);
          if (linkedInput) linkedInput.value = nextVal;
          renderLinkedContractDisplay(nextVal);
        });
      });
    };

    const renderLinkedOptions = (filterTerm = '') => {
      if (!linkedList) return;
      const cleanTerm = this.removeAccents(filterTerm).toLowerCase();
      const selectedSet = new Set(this.parseLinkedContractIds(linkedInput?.value));
      const showAllGroups = Boolean(modal.querySelector('#chk-linked-show-all')?.checked);
      const activeGroup = modal.querySelector('#contract-select-group')?.value || currentSelectGroup || 'B';
      const oppositeGroup = activeGroup === 'A' ? 'B' : 'A';

      const matchedContracts = candidateContracts.filter((c) => {
        if (selectedSet.has(c.id)) return false;
        if (!showAllGroups && (c.group || 'B') !== oppositeGroup) return false;
        if (!cleanTerm) return true;
        const searchTarget = this.removeAccents(
          `${c.id} ${c.contract_no || ''} ${c.company_a || ''} ${c.company_b || ''} ${c.scope_of_work || ''} ${c.code_a || ''} ${c.code_b || ''}`
        ).toLowerCase();
        return searchTarget.includes(cleanTerm);
      });

      if (matchedContracts.length === 0) {
        linkedList.innerHTML = `<div style="padding: 12px; font-size: 0.82rem; color: #94a3b8; text-align: center;">Không tìm thấy hợp đồng nào phù hợp</div>`;
        return;
      }

      const candA = matchedContracts.filter((c) => c.group === 'A');
      const candB = matchedContracts.filter((c) => c.group === 'B');

      const renderCandidateRow = (c, isGroupA) => {
        const valText = this.formatCurrency(this.calculateTotals(c).totalSigned);
        const partner = isGroupA ? (c.company_a || c.company_b || '') : (c.company_b || '');
        return `
          <div class="linked-candidate-item" data-id="${c.id}" style="padding: 8px 10px; border-bottom: 1px solid #f1f5f9; cursor: pointer; border-radius: 4px; transition: background 0.15s;" onmouseover="this.style.background='#f8fafc'" onmouseout="this.style.background='transparent'">
            <div style="display: flex; justify-content: space-between; align-items: center; gap: 8px;">
              <span style="font-weight: 700; color: #1e293b; font-size: 0.85rem;">${c.contract_no || c.id}</span>
              <span style="display: inline-flex; align-items: center; gap: 8px; flex-shrink: 0;">
                <span style="font-size: 0.8rem; font-weight: 700; color: #2563eb;">${valText}</span>
                <span style="font-size: 0.72rem; color: #64748b; font-family: monospace;">${c.id}</span>
              </span>
            </div>
            <div style="font-size: 0.75rem; color: #64748b; margin-top: 2px;">
              ${partner} ${c.scope_of_work ? `• ${c.scope_of_work}` : ''}
            </div>
          </div>
        `;
      };

      let html = '';
      if (candA.length > 0) {
        html += `<div style="font-size: 0.75rem; font-weight: 700; color: #1e40af; background: #eff6ff; padding: 4px 8px; border-radius: 4px; margin-top: 4px;">NHÓM A: CHỦ ĐẦU TƯ / TỔNG THẦU (${candA.length})</div>`;
        html += candA.map((c) => renderCandidateRow(c, true)).join('');
      }

      if (candB.length > 0) {
        html += `<div style="font-size: 0.75rem; font-weight: 700; color: #92400e; background: #fef3c7; padding: 4px 8px; border-radius: 4px; margin-top: 6px;">NHÓM B: NHÀ THẦU PHỤ / NHÀ CUNG CẤP (${candB.length})</div>`;
        html += candB.map((c) => renderCandidateRow(c, false)).join('');
      }

      linkedList.innerHTML = html;

      linkedList.querySelectorAll('.linked-candidate-item').forEach((item) => {
        item.addEventListener('click', () => {
          const cid = item.getAttribute('data-id');
          const nextIds = this.parseLinkedContractIds([...this.parseLinkedContractIds(linkedInput?.value), cid]);
          const nextVal = this.serializeLinkedContractIds(nextIds);
          if (linkedInput) linkedInput.value = nextVal;
          renderLinkedContractDisplay(nextVal);
          if (linkedSearchPanel) linkedSearchPanel.classList.add('hidden');
        });
      });
    };

    const openLinkedSearch = () => {
      if (!linkedSearchPanel) return;
      linkedSearchPanel.classList.remove('hidden');
      if (linkedSearchTerm) {
        linkedSearchTerm.value = '';
        linkedSearchTerm.focus();
      }
      renderLinkedOptions('');
    };

    btnCloseLinked?.addEventListener('click', () => {
      if (linkedSearchPanel) linkedSearchPanel.classList.add('hidden');
    });

    linkedSearchTerm?.addEventListener('input', (e) => {
      renderLinkedOptions(e.target.value);
    });

    modal.querySelector('#chk-linked-show-all')?.addEventListener('change', () => {
      renderLinkedOptions(linkedSearchTerm?.value || '');
    });

    modal.querySelector('#contract-select-group')?.addEventListener('change', () => {
      if (linkedSearchPanel && !linkedSearchPanel.classList.contains('hidden')) {
        renderLinkedOptions(linkedSearchTerm?.value || '');
      }
    });

    // Khởi tạo hiển thị ban đầu cho Hợp đồng liên kết
    renderLinkedContractDisplay(currentLinkedId);

    // Live update Thành tiền quy đổi VNĐ tự động theo thời gian thực
    const inputVal = modal.querySelector('#input-contract-val');
    const inputRate = modal.querySelector('#input-exchange-rate');
    const inputVnd = modal.querySelector('#input-converted-vnd');
    const badgeVndText = modal.querySelector('#converted-vnd-text');

    const updateConvertedVnd = () => {
      const rawVal = this.parseNumberFromDots(inputVal?.value || '0');
      const rate = parseFloat(inputRate?.value) || 1.0;
      const vndVal = Math.round(rawVal * rate);
      const formattedVnd = this.formatCurrency(vndVal);
      if (inputVnd) inputVnd.value = formattedVnd;
      if (badgeVndText) badgeVndText.textContent = formattedVnd;
    };

    if (inputVal && inputRate) {
      inputVal.addEventListener('input', updateConvertedVnd);
      inputRate.addEventListener('input', updateConvertedVnd);
      updateConvertedVnd();
    }

    // Nếu tạo mới Hợp đồng cấp 0 và thay đổi nhóm A/B thì tự sinh lại ContractID tương ứng
    if (!isEdit && !isAddingAppendix) {
      const grpSelect = modal.querySelector('#contract-select-group');
      const idInput = modal.querySelector('#contract-input-id');
      grpSelect?.addEventListener('change', (e) => {
        const nextId = CPMSImporterExporter.generateNextContractID(null, this.contracts, e.target.value);
        idInput.value = nextId;
      });
    }

    // Tự động điền dữ liệu khi chọn Hợp đồng mẫu
    const tplPicker = modal.querySelector('#contract-template-picker');
    tplPicker?.addEventListener('change', (e) => {
      const selectedId = e.target.value;
      if (!selectedId) return;
      const tpl = (this.contracts || []).find((c) => c.id === selectedId);
      if (!tpl) return;

      const setVal = (sel, val) => {
        const el = modal.querySelector(sel);
        if (el && val !== undefined && val !== null) el.value = val;
      };

      setVal('#input-company-a', tpl.company_a || '');
      setVal('#input-code-a', tpl.code_a || this.getCompanyCodeByName(tpl.company_a, 'A'));
      setVal('#input-tax-code-a', tpl.tax_code_a || '');
      setVal('#input-rep-a', tpl.rep_a || '');
      setVal('#input-contact-a', tpl.contact_person_a || '');
      setVal('#input-company-b', tpl.company_b || '');
      setVal('#input-code-b', tpl.code_b || tpl.company_code || this.getCompanyCodeByName(tpl.company_b, 'B'));
      setVal('#input-tax-code-b', tpl.tax_code || '');
      setVal('#input-rep-b', tpl.rep_b || '');
      setVal('#input-contact-b', tpl.contact_person_b || '');
      setVal('#input-company-b2', tpl.company_b2 || '');
      setVal('#input-code-b2', tpl.code_b2 || this.getCompanyCodeByName(tpl.company_b2, 'B'));
      setVal('#input-tax-code-b2', tpl.tax_code_b2 || '');
      setVal('#input-rep-b2', tpl.rep_b2 || '');
      setVal('#input-contact-b2', tpl.contact_person_b2 || '');
      setVal('#input-scope-of-work', tpl.scope_of_work || '');
      setVal('#select-category', tpl.category || 'Construction');
      setVal('#input-payee', tpl.payee || tpl.company_b || '');
      setVal('#input-bank-account', tpl.bank_account || '');
      setVal('#input-bank-name', tpl.bank_name || '');
      setVal('#input-contract-val', this.formatNumberWithDots(tpl.contract_val || 0));
      setVal('#input-exchange-rate', tpl.exchange_rate || 1);
      if (tpl.linked_contract_id) {
        if (linkedInput) linkedInput.value = tpl.linked_contract_id;
        renderLinkedContractDisplay(tpl.linked_contract_id);
      }
      updateConvertedVnd();
    });

    modal.querySelector('#form-contract').addEventListener('submit', async (e) => {
      e.preventDefault();
      const formData = new FormData(e.target);

      const targetGroupId = isAddingAppendix
        ? parentContract.group
        : isEdit
        ? editContract.group
        : formData.get('group') || currentSelectGroup;

      const targetParentId = isAddingAppendix
        ? parentContract.id
        : isEdit
        ? editContract.parent_id || null
        : null;

      const targetLevel = isAddingAppendix
        ? (parentContract.level || 0) + 1
        : isEdit
        ? editContract.level || 0
        : 0;

      const compA = (formData.get('company_a') || '').trim();
      const compB = (formData.get('company_b') || '').trim();
      const compB2 = (formData.get('company_b2') || '').trim();

      const codeA = (formData.get('code_a') || '').trim().toUpperCase() || this.getCompanyCodeByName(compA, 'A');
      const codeB = (formData.get('code_b') || '').trim().toUpperCase() || this.getCompanyCodeByName(compB, 'B');
      const codeB2 = (formData.get('code_b2') || '').trim().toUpperCase() || this.getCompanyCodeByName(compB2, 'B');

      const oldLinkedId = editContract ? (editContract.linked_contract_id || '') : '';
      const newLinkedId = (formData.get('linked_contract_id') || '').trim();

      const updatedData = {
        ...(editContract || {}),
        id: formData.get('id'),
        display_no: (editContract && editContract.display_no) || formData.get('id'),
        project_id: (editContract && editContract.project_id) || (parentContract && parentContract.project_id) || this.currentProjectId,
        group: targetGroupId,
        level: targetLevel,
        parent_id: targetParentId,
        contract_no: formData.get('contract_no'),
        contract_type: formData.get('contract_type') || (targetLevel === 0 ? 'MAIN' : 'Appendix'),
        signing_date: formData.get('signing_date') || null,
        end_date: formData.get('end_date') || null,
        status: formData.get('status') || 'Active',
        company_a: compA,
        code_a: codeA,
        tax_code_a: (formData.get('tax_code_a') || '').trim(),
        rep_a: (formData.get('rep_a') || '').trim(),
        contact_person_a: (formData.get('contact_person_a') || '').trim(),
        company_b: compB,
        code_b: codeB,
        tax_code: (formData.get('tax_code') || '').trim(),
        rep_b: (formData.get('rep_b') || '').trim(),
        contact_person_b: (formData.get('contact_person_b') || '').trim(),
        company_b2: compB2,
        code_b2: codeB2,
        tax_code_b2: (formData.get('tax_code_b2') || '').trim(),
        rep_b2: (formData.get('rep_b2') || '').trim(),
        contact_person_b2: (formData.get('contact_person_b2') || '').trim(),
        company_code: codeB || codeA || '',
        scope_of_work: (formData.get('scope_of_work') || '').trim(),
        contract_val: this.parseNumberFromDots(formData.get('contract_val')),
        exchange_rate: parseFloat(formData.get('exchange_rate')) || 1.0,
        is_additive: isAppendix ? (formData.get('is_additive') === '1') : true,
        is_provisional_val: formData.get('is_provisional_val') === '1',
        category: formData.get('category') || 'Construction',
        payee: (formData.get('payee') || compB || '').trim(),
        bank_account: (formData.get('bank_account') || '').trim(),
        bank_name: (formData.get('bank_name') || '').trim(),
        linked_contract_id: newLinkedId,
      };

      // 1. Lưu hợp đồng hiện tại
      await db.put('contracts', updatedData);

      // 2. Đồng bộ 2 chiều (Bidirectional multi-link sync)
      const oldLinkedIds = this.parseLinkedContractIds(oldLinkedId);
      const newLinkedIds = this.parseLinkedContractIds(newLinkedId);
      updatedData.linked_contract_id = this.serializeLinkedContractIds(newLinkedIds);
      await db.put('contracts', updatedData);

      for (const remId of oldLinkedIds) {
        if (!newLinkedIds.includes(remId)) {
          const targetC = (this.contracts || []).find((c) => c.id === remId);
          if (targetC) {
            const nextTargets = this.parseLinkedContractIds(targetC.linked_contract_id).filter((x) => x !== updatedData.id);
            targetC.linked_contract_id = this.serializeLinkedContractIds(nextTargets);
            await db.put('contracts', targetC);
          }
        }
      }
      for (const addId of newLinkedIds) {
        const targetC = (this.contracts || []).find((c) => c.id === addId);
        if (targetC) {
          const curTargets = this.parseLinkedContractIds(targetC.linked_contract_id);
          if (!curTargets.includes(updatedData.id)) {
            targetC.linked_contract_id = this.serializeLinkedContractIds([...curTargets, updatedData.id]);
            await db.put('contracts', targetC);
          }
        }
      }

      await db.put('contracts', updatedData);

      // 3. Tự động tạo / cập nhật dòng Header trong PAYMENT_LEDGER (chuẩn VBA CPMS Plus)
      if (!updatedData.is_cpb && updatedData.contract_type !== 'CPB') {
        const allPays = await db.getAll('payments');
        const existingHdr = allPays.find((p) =>
          p.project_id === updatedData.project_id &&
          (p.id === `HDR-${updatedData.id}` || ((p.is_header || !p.id || String(p.id).startsWith('HDR-')) && p.contract_id === updatedData.id))
        );
        const hdrObj = {
          ...(existingHdr || {}),
          id: existingHdr?.id || `HDR-${updatedData.id}`,
          is_header: true,
          project_id: updatedData.project_id,
          parent_id: updatedData.parent_id || (updatedData.group === 'A' ? 'GROUP-A' : 'GROUP-B'),
          contract_id: updatedData.id,
          contract_no: updatedData.contract_no || updatedData.id,
          item_name: updatedData.scope_of_work || updatedData.contract_no || updatedData.id,
          exchange_rate: updatedData.exchange_rate || 1.0,
          estimated_val: updatedData.estimated_val || 0,
          contract_val: updatedData.contract_val || 0,
          actual_volume: existingHdr?.actual_volume || 0,
          accepted_vol: existingHdr?.accepted_vol || 0,
          request_amount: existingHdr?.request_amount || 0,
          paid_amount: existingHdr?.paid_amount || 0,
          remaining: existingHdr?.remaining || 0,
          created_at: existingHdr?.created_at || new Date().toISOString(),
        };
        await db.put('payments', hdrObj);
      }

      await this.reindexContractsSortOrder();
      await this.loadData();
      this.render();
      this.updateEmptyStateUI();
      const appInst = window.__MAIO_APP__ || window.app;
      if (appInst) {
        await appInst.updateDashboardStats();
      }
      closeSubModal();
      this.refreshContractDetailIfOpen(updatedData.id);
      await this.syncToLocalFile();
      this.showToast('Đã lưu dữ liệu Hợp đồng thành công!', 'success');
      this.refreshContractDetailIfOpen(updatedData.id);
    });
  }

  // ==========================================
  // THÊM PHỤ LỤC MỚI (TỰ ĐỘNG CHUYỂN SANG FORM CHUẨN CPMS)
  // ==========================================
  openAppendixFormModal(parentContract) {
    this.openContractFormModal(null, parentContract);
  }

  // ==========================================
  // FORM THÊM / CHỈNH SỬA HỒ SƠ (CHUẨN frmDocumentEdit CPMS PLUS)
  // ==========================================
  getContractPartyCodes(contract) {
    const curPrj = (this.projects || []).find((p) => p.id === (contract?.project_id || this.currentProjectId));
    const rawMainconRaw = String(curPrj?.maincon_code || '').trim().toUpperCase();
    const rawMaincon = rawMainconRaw === 'VNCN' ? 'EC' : rawMainconRaw;
    const contractorText = String(curPrj?.contractor || '').trim().toUpperCase();
    const mainconCode = rawMaincon || (/^[A-Z0-9_-]{2,12}$/.test(contractorText) ? contractorText : 'EC');
    const clientCode = String(curPrj?.client_code || 'CLI').trim().toUpperCase();
    const group = String(contract?.group || 'B').toUpperCase();
    const rawA = (
      String(contract?.code_a || '').trim().toUpperCase() ||
      String(this.getCompanyCodeByName(contract?.company_a, 'A') || '').trim().toUpperCase()
    );
    const rawB = (
      String(contract?.code_b || contract?.company_code || '').trim().toUpperCase() ||
      String(this.getCompanyCodeByName(contract?.company_b, 'B') || '').trim().toUpperCase()
    );

    if (group === 'A') {
      return {
        codeA: rawA || clientCode || 'CLI',
        codeB: rawB || mainconCode || 'EC',
      };
    }

    // Hợp đồng Nhóm B: Bên A là Tổng thầu (EC / MAINCON), trừ khi hợp đồng có code_a riêng khác mã Chủ đầu tư
    const resolvedA = (rawA && rawA !== clientCode) ? rawA : (mainconCode || rawA || 'EC');
    return {
      codeA: resolvedA,
      codeB: rawB,
    };
  }

  generateUniqueDocId() {
    const now = new Date();
    const yyyy = now.getFullYear();
    const mm = String(now.getMonth() + 1).padStart(2, '0');
    const dd = String(now.getDate()).padStart(2, '0');
    const prefix = `DOC-${yyyy}${mm}${dd}-`;

    const existingIds = new Set(this._allDocumentIds || []);
    (this.documents || []).forEach((d) => {
      if (d?.id) existingIds.add(String(d.id).trim());
    });

    let maxSeq = 0;
    existingIds.forEach((id) => {
      if (id.startsWith(prefix)) {
        const seq = parseInt(id.slice(prefix.length), 10);
        if (!Number.isNaN(seq) && seq > maxSeq) {
          maxSeq = seq;
        }
      }
    });

    let nextSeq = maxSeq + 1;
    let candidate = `${prefix}${String(nextSeq).padStart(3, '0')}`;
    while (existingIds.has(candidate)) {
      nextSeq += 1;
      candidate = `${prefix}${String(nextSeq).padStart(3, '0')}`;
    }
    return candidate;
  }

  openDocumentFormModal(targetContract, editDoc = null, options = {}) {
    const isEdit = !!editDoc;
    const projectContracts = (this.contracts || []).filter(
      (c) => (!c.project_id || c.project_id === this.currentProjectId) && !c.is_cpb && c.contract_type !== 'CPB'
    );
    let activeContract = targetContract || projectContracts[0] || this.contracts[0] || null;
    if (!activeContract) {
      this.showToast('Chưa có hợp đồng nào trong dự án để tạo hồ sơ!', 'warning');
      return;
    }

    const allowContractSelect = !isEdit && (Boolean(options?.allowContractSelect) || !targetContract);
    const docId = isEdit
      ? editDoc.id
      : this.generateUniqueDocId();

    const partyCodes = this.getContractPartyCodes(activeContract);

    // Thu thập danh sách mã đối tác trong dự án để gợi ý Issuer / Recipient
    const curPrjForCodes = (this.projects || []).find((p) => p.id === (activeContract.project_id || this.currentProjectId));
    const companyCodes = Array.from(new Set([
      partyCodes.codeA,
      partyCodes.codeB,
      activeContract.code_b2,
      curPrjForCodes?.supcon_code,
      'EC', 'CLI', 'VEC', 'VNCN', 'ART', 'CTC', 'KD', 'NSH', 'TID', 'HHG', 'HD', 'EC-KD', 'PMU'
    ].filter(Boolean)));

    let initialIssuer = String(editDoc?.issuer || '').trim().toUpperCase();
    let initialRecipients = String(editDoc?.recipients || '').trim().toUpperCase();
    if (!isEdit) {
      initialIssuer = partyCodes.codeB || '';
      initialRecipients = partyCodes.codeA || '';
    } else {
      if (!initialIssuer) initialIssuer = partyCodes.codeB || '';
      if (!initialRecipients) initialRecipients = partyCodes.codeA || '';
      if (
        initialIssuer &&
        initialRecipients &&
        initialIssuer === initialRecipients &&
        partyCodes.codeA &&
        partyCodes.codeB &&
        partyCodes.codeA !== partyCodes.codeB
      ) {
        if (initialIssuer === partyCodes.codeA) {
          initialIssuer = partyCodes.codeB;
        } else {
          initialRecipients = partyCodes.codeA;
        }
      }
    }

    // Parse supporting docs nếu là chế độ chỉnh sửa (dạng GTTT:10|THKL:10|NTVL:1|HSK:1|NOTE:Bộ CO CQ gốc x1)
    const supportingObj = {};
    let supportingNote = '';
    if (editDoc && editDoc.supporting_docs) {
      String(editDoc.supporting_docs).split(/[|;]+/).forEach((part) => {
        if (!part) return;
        const sepIdx = part.indexOf(':') > 0 ? part.indexOf(':') : part.indexOf('=');
        if (sepIdx > 0) {
          const code = part.slice(0, sepIdx).trim().toUpperCase();
          const val = part.slice(sepIdx + 1).trim();
          if (code === 'NOTE') {
            supportingNote = val;
          } else {
            let normalizedCode = code;
            if (code === 'ASB' || code === 'HC') normalizedCode = 'HC';
            if (code === 'NTTVL' || code === 'NTVL') normalizedCode = 'NTVL';
            if (code === 'HSKHAC' || code === 'OTHER' || code === 'HSK') normalizedCode = 'HSK';
            supportingObj[normalizedCode] = parseInt(val, 10) || 1;
          }
        }
      });
    }

    const renderQtySelect = (code, currentVal) => {
      const val = parseInt(currentVal, 10) || 0;
      let opts = '';
      for (let i = 0; i <= 10; i++) {
        opts += `<option value="${i}" ${val === i ? 'selected' : ''}>${i}</option>`;
      }
      if (val > 10) {
        opts += `<option value="${val}" selected>${val}</option>`;
      }
      const isActive = val > 0;
      return `
        <select class="select-supporting-qty" data-code="${code}" style="width: 52px !important; min-width: 52px !important; max-width: 52px !important; flex: 0 0 52px !important; height: 26px; padding: 2px 4px; font-size: 0.82rem; font-weight: 700; text-align: center; border-radius: 4px; cursor: pointer; outline: none; box-sizing: border-box; background-color: ${isActive ? 'rgba(59, 130, 246, 0.14)' : 'var(--bg-card)'}; border: 1px solid ${isActive ? 'var(--primary)' : 'var(--border-color)'}; color: ${isActive ? 'var(--primary)' : 'var(--text-muted)'};">
          ${opts}
        </select>
      `;
    };

    const defaultCategory = editDoc ? (editDoc.category || 'Other') : 'Other';
    const isGroupA = activeContract?.group === 'A' || String(activeContract?.id || '').startsWith('A-');
    const defaultDocStatus = isGroupA ? 'Processing' : 'Checking';
    const completedDocStatus = isGroupA ? 'Completed' : 'Approved';
    const rawDocStatus = String(editDoc?.status || defaultDocStatus || '').trim();
    const rawDocStatusLower = rawDocStatus.toLowerCase();
    const selectedDocStatus = rawDocStatusLower.startsWith('cancel')
      ? 'Canceled'
      : (rawDocStatusLower === 'return' || rawDocStatusLower === 'returned')
      ? 'Returned'
      : rawDocStatus;
    const isEditContractOrApp = editDoc ? this.isContractOrAppDoc(editDoc) : false;
    const contractSignInputDate = this.formatDateForInput(activeContract?.signing_date);
    const initialProcessedDate = isEditContractOrApp && contractSignInputDate
      ? contractSignInputDate
      : (this.formatDateForInput(this.getDocReceivedDate(editDoc, activeContract) || editDoc?.start_date) || new Date().toISOString().slice(0, 10));
    const initialCompletedDate = isEditContractOrApp && contractSignInputDate
      ? contractSignInputDate
      : (this.formatDateForInput(this.getDocCompletedDate(editDoc, activeContract)) || '');
    const initialProcessedDisplay = initialProcessedDate ? this.formatDate(initialProcessedDate) : '';
    const initialCompletedDisplay = initialCompletedDate ? this.formatDate(initialCompletedDate) : '';

    const modal = document.createElement('div');
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 950px; max-height: 88vh; display: flex; flex-direction: column; overflow: hidden;">
        <!-- Header -->
        <div class="modal-header" style="flex-shrink: 0; border-bottom: 1px solid var(--border-color); padding: 12px 20px; display: flex; justify-content: space-between; align-items: center; background: var(--bg-card-subtle); flex-wrap: nowrap !important; gap: 14px;">
          <div style="flex: 1; min-width: 0;">
            <div style="display: flex; gap: 8px; align-items: center; flex-wrap: nowrap; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">
              <span id="doc-modal-hdr-no" style="font-size: 0.88rem; font-weight: 700; color: var(--primary); display: inline-flex; align-items: center; gap: 6px; flex-shrink: 0;">
                <i class="fa-solid fa-file-invoice"></i> ${activeContract.contract_no || activeContract.id}
              </span>
              <span style="color: var(--border-color); flex-shrink: 0;">|</span>
              <span id="doc-modal-hdr-company" style="color: var(--text-main); font-weight: 600; font-size: 0.82rem; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; max-width: 260px;" title="${activeContract.company_b || activeContract.company_a || '—'}">
                ${activeContract.company_b || activeContract.company_a || '—'}
              </span>
              <span style="color: var(--border-color); flex-shrink: 0;">|</span>
              <span id="doc-modal-hdr-val" style="color: var(--success); font-weight: 700; font-size: 0.85rem; flex-shrink: 0;">
                ${this.formatCurrency(activeContract.contract_val || 0)}
              </span>
              <span id="doc-modal-hdr-date-wrap" style="${activeContract.signing_date ? '' : 'display:none;'}"><span style="color: var(--border-color); flex-shrink: 0;">|</span> <span id="doc-modal-hdr-date" style="color: var(--text-muted); font-size: 0.78rem; flex-shrink: 0;"><i class="fa-regular fa-calendar-check" style="margin-right: 3px;"></i>${activeContract.signing_date ? this.formatDate(activeContract.signing_date) : ''}</span></span>
            </div>
            <div id="doc-modal-hdr-scope" style="font-size: 0.78rem; color: var(--text-muted); margin-top: 3px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;" title="${activeContract.scope_of_work || ''}">
              ${activeContract.scope_of_work || 'Hồ sơ tài liệu chứng từ theo dõi (Document Tracker)'}
            </div>
          </div>

          <div style="display: flex; gap: 8px; align-items: center; flex-shrink: 0;">
            <button type="button" class="button button-outline" id="btn-doc-edit-open-file" style="padding: 5px 12px; font-size: 0.8rem; color: #0284c7; border-color: #38bdf8; background: var(--bg-card); font-weight: 600; display: inline-flex; align-items: center; gap: 6px;">
              <i class="fa-solid fa-file-arrow-up"></i> Mở file
            </button>
            <button type="button" class="button button-outline" id="btn-doc-edit-open-folder" style="padding: 5px 12px; font-size: 0.8rem; color: #d97706; border-color: #fbbf24; background: var(--bg-card); font-weight: 600; display: inline-flex; align-items: center; gap: 6px;">
              <i class="fa-solid fa-folder-open"></i> Mở thư mục
            </button>
            <button class="button button-outline btn-close-submodal" style="padding: 4px 8px; margin-left: 4px;" title="Đóng"><i class="fa-solid fa-xmark"></i></button>
          </div>
        </div>

        <!-- Body -->
        <div class="modal-body" style="flex: 1; min-height: 0; overflow-y: auto; padding: 16px 20px 0 20px; box-sizing: border-box;">
          <form id="form-doc-edit">
            <input type="hidden" name="id" value="${docId}">
            <input type="hidden" name="contract_id" value="${activeContract.id}">
            <input type="file" id="doc-file-hidden-picker" style="display: none;">

            ${allowContractSelect ? `
              <div style="background: var(--bg-card-subtle); border: 1px solid var(--border-color); border-radius: 8px; padding: 10px 14px; margin-bottom: 14px;">
                <label class="form-label" style="font-weight: 700; color: var(--text-main); margin-bottom: 6px; display: flex; align-items: center; gap: 6px; font-size: 0.84rem;">
                  <i class="fa-solid fa-magnifying-glass" style="color: var(--primary);"></i> Tìm kiếm & Chọn Hợp đồng / Công ty cho hồ sơ mới <span style="color: var(--danger);">*</span>
                </label>
                <div style="display: grid; grid-template-columns: 1fr 1.6fr; gap: 8px;">
                  <input type="text" id="doc-contract-search" class="form-control" placeholder="Tìm số hiệu HĐ, tên công ty, phạm vi..." style="font-size: 0.84rem;">
                  <select id="doc-contract-select" class="form-control" style="font-size: 0.84rem; font-weight: 600;">
                    ${projectContracts.map((c) => {
                      const party = c.company_b || c.company_a || 'Chưa rõ công ty';
                      const scope = c.scope_of_work ? ` — ${c.scope_of_work}` : '';
                      return `<option value="${c.id}" ${c.id === activeContract.id ? 'selected' : ''}>[Nhóm ${c.group}] ${c.contract_no || c.id} | ${party}${scope}</option>`;
                    }).join('')}
                  </select>
                </div>
              </div>
            ` : ''}

            <div style="display: grid; grid-template-columns: 1.25fr 1fr; gap: 18px; align-items: start;">
              <!-- CỘT TRÁI: THÔNG TIN HỒ SƠ VÀ LƯU TRỮ -->
              <div>
                <!-- 1. Document Type (Phân loại hồ sơ) -->
                <div class="form-group" style="margin-bottom: 14px;">
                  <label class="form-label" style="font-weight: 700; color: var(--text-main); display: flex; justify-content: space-between;">
                    <span><i class="fa-solid fa-folder"></i> Document (Phân loại hồ sơ)</span>
                    <span style="font-size: 0.75rem; color: var(--text-muted); font-family: monospace;">Mã: ${docId}</span>
                  </label>
                  <div style="display: flex; gap: 16px; background: var(--bg-card-subtle); border: 1px solid var(--border-color); border-radius: var(--radius-sm); padding: 8px 12px; font-size: 0.85rem; color: var(--text-main);">
                    <label style="display: flex; align-items: center; gap: 6px; cursor: pointer; color: var(--text-main);">
                      <input type="radio" name="category" value="Contract" ${defaultCategory.includes('Contract') || defaultCategory.includes('Hợp đồng') || defaultCategory === 'CON' ? 'checked' : ''}>
                      <strong>Contract</strong> <span style="font-size: 0.72rem; color: var(--text-muted);">(HĐ / Phụ lục)</span>
                    </label>
                    <label style="display: flex; align-items: center; gap: 6px; cursor: pointer; color: var(--text-main);">
                      <input type="radio" name="category" value="IPC" ${defaultCategory.includes('IPC') || defaultCategory.includes('thanh toán') ? 'checked' : ''}>
                      <strong>IPC</strong> <span style="font-size: 0.72rem; color: var(--text-muted);">(Thanh toán)</span>
                    </label>
                    <label style="display: flex; align-items: center; gap: 6px; cursor: pointer; color: var(--text-main);">
                      <input type="radio" name="category" value="Other" ${!defaultCategory.includes('Contract') && !defaultCategory.includes('Hợp đồng') && !defaultCategory.includes('CON') && !defaultCategory.includes('IPC') && !defaultCategory.includes('thanh toán') ? 'checked' : ''}>
                      <strong>Other</strong> <span style="font-size: 0.72rem; color: var(--text-muted);">(Công văn / Khác)</span>
                    </label>
                  </div>

                  <!-- Khối DocType, SubType 1, SubType 2 dành riêng cho Option Other (Chuẩn frmDocumentEdit) -->
                  <div id="other-doctype-container" style="${defaultCategory === 'Other' || (!defaultCategory.includes('Contract') && !defaultCategory.includes('Hợp đồng') && !defaultCategory.includes('CON') && !defaultCategory.includes('IPC') && !defaultCategory.includes('thanh toán')) ? 'display: block;' : 'display: none;'} margin-top: 10px; padding: 10px 12px; background: var(--bg-card-subtle); border-radius: var(--radius-sm); border: 1px dashed var(--border-color);">
                    <div style="display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 8px;">
                      <div>
                        <label style="font-size: 0.75rem; font-weight: 700; color: var(--text-main); margin-bottom: 3px; display: block; white-space: nowrap;">Mã hồ sơ</label>
                        <input type="text" class="form-control" name="other_doctype" id="cboDocType" list="list-other-doctypes" value="${editDoc?.category && editDoc.category !== 'Contract' && editDoc.category !== 'CON' && editDoc.category !== 'IPC' ? editDoc.category : (editDoc?.sub_type1 || 'RFA')}" placeholder="VD: RFA, LTR..." style="text-transform: uppercase; font-family: monospace; font-size: 0.82rem; font-weight: 700; height: 32px; padding: 4px 8px;">
                        <datalist id="list-other-doctypes">
                          <option value="RFA">RFA (Request For Approval)</option>
                          <option value="LTR">LTR (Official Letter / Công văn)</option>
                          <option value="MOM">MOM (Minutes of Meeting)</option>
                          <option value="VO">VO (Variation Order)</option>
                          <option value="APP">APP (Appendix / Phụ lục)</option>
                          <option value="PKG">PKG (Package / Gói thầu)</option>
                          <option value="ITP">ITP (Inspection & Test Plan)</option>
                          <option value="RFC">RFC (Request For Change)</option>
                          <option value="RFI">RFI (Request For Information)</option>
                          <option value="SI">SI (Site Instruction)</option>
                          <option value="NCR">NCR (Non-Conformance Report)</option>
                          <option value="CAR">CAR (Corrective Action Report)</option>
                          <option value="TRN">TRN (Transmittal)</option>
                          <option value="CMT">CMT (Comment)</option>
                          <option value="SR">SR (Site Report)</option>
                          <option value="AD">AD (Architectural Drawing)</option>
                          <option value="SD">SD (Shop Drawing)</option>
                          <option value="ABD">ABD (As-Built Drawing)</option>
                          <option value="MOH">MOH (Method of Handover)</option>
                          <option value="SPT">SPT (Submittal)</option>
                        </datalist>
                      </div>
                      <div>
                        <label style="font-size: 0.75rem; font-weight: 700; color: #334155; margin-bottom: 3px; display: block; white-space: nowrap;">Phân nhánh 1</label>
                        <select class="form-control" name="sub_type1" id="cboSubType1" style="font-size: 0.82rem; font-weight: 600; height: 32px; padding: 4px 8px; white-space: nowrap;">
                          <option value="">-- Nhánh 1 --</option>
                        </select>
                      </div>
                      <div>
                        <label style="font-size: 0.75rem; font-weight: 700; color: #334155; margin-bottom: 3px; display: block; white-space: nowrap;">Phân nhánh 2</label>
                        <select class="form-control" name="sub_type2" id="cboSubType2" style="font-size: 0.82rem; font-weight: 600; height: 32px; padding: 4px 8px; white-space: nowrap;">
                          <option value="">-- Nhánh 2 --</option>
                        </select>
                      </div>
                    </div>
                  </div>
                </div>

                <!-- 2. Name (Tiêu đề tài liệu) -->
                <div class="form-group" style="margin-bottom: 14px;">
                  <label class="form-label">Name (Tiêu đề hồ sơ / Tên chứng từ) <span style="color: var(--danger);">*</span></label>
                  <input type="text" class="form-control" name="title" id="input-doc-title" value="${editDoc?.title || ''}" placeholder="Vd: Interim Payment Certificate - Thi công kết cấu... hoặc Bản vẽ nghiệm thu" required style="font-weight: 600;">
                </div>

                <!-- 3. Issuer & Recipient -->
                <div style="display: grid; grid-template-columns: 1fr auto 1fr; gap: 8px; align-items: flex-end; margin-bottom: 14px;">
                  <div class="form-group" style="margin-bottom: 0;">
                    <label class="form-label">Issuer (Bên gửi / Ban hành)</label>
                    <input type="text" class="form-control" name="issuer" id="input-doc-issuer" list="list-doc-issuers" value="${initialIssuer}" placeholder="Vd: VNCN, CTC..." style="text-transform: uppercase; font-family: monospace; font-weight: 600;">
                    <datalist id="list-doc-issuers">
                      ${companyCodes.map(c => `<option value="${c}"></option>`).join('')}
                    </datalist>
                  </div>

                  <div style="padding-bottom: 2px;">
                    <button type="button" class="button button-outline" id="btn-swap-doc-parties" style="padding: 7px 10px;" title="Hoán đổi Bên gửi <=> Bên nhận">
                      <i class="fa-solid fa-right-left"></i>
                    </button>
                  </div>

                  <div class="form-group" style="margin-bottom: 0;">
                    <label class="form-label">Recipient (Bên nhận)</label>
                    <input type="text" class="form-control" name="recipients" id="input-doc-recipients" list="list-doc-recipients" value="${initialRecipients}" placeholder="Vd: EC, VEC, CLI..." style="text-transform: uppercase; font-family: monospace; font-weight: 600;">
                    <datalist id="list-doc-recipients">
                      ${companyCodes.map(c => `<option value="${c}"></option>`).join('')}
                    </datalist>
                  </div>
                </div>

                <!-- 4. Number (Số hiệu hồ sơ / Số công văn) -->
                <div class="form-group" style="margin-bottom: 14px;">
                  <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 4px;">
                    <label class="form-label" style="margin-bottom: 0;">Number (Số công văn / Số hiệu hồ sơ) <span style="color: var(--danger);">*</span></label>
                    <div style="display: flex; gap: 10px; align-items: center;">
                      <label style="display: inline-flex; align-items: center; gap: 5px; font-size: 0.75rem; color: #475569; cursor: pointer; user-select: none; white-space: nowrap;" title="Tick chọn để tạo số mới tăng dần (+1). Bỏ tick để sinh số bản sửa đổi / Revision (.A, .B...)">
                        <input type="checkbox" id="chkNewDoc" checked>
                        <span>Tạo số mới</span>
                      </label>
                      <button type="button" id="btn-auto-gen-docno" class="button button-outline" style="padding: 2px 8px; font-size: 0.72rem; color: #4338ca; border-color: #c7d2fe; background: #eef2ff;">
                        <i class="fa-solid fa-wand-magic-sparkles"></i> Sinh số chuẩn
                      </button>
                    </div>
                  </div>
                  <input type="text" class="form-control" name="doc_no" id="input-doc-no" value="${editDoc?.doc_no || ''}" placeholder="Vd: 260715.CHC1.NSH.IPC.EC.001 hoặc 125/CV-CHC1" required style="font-family: monospace; font-weight: 700; font-size: 0.88rem;">
                </div>

                <!-- 5. Link (Đường dẫn tệp tin trên máy tính / OneDrive / Mạng) -->
                <div class="form-group" style="margin-bottom: 14px;">
                  <label class="form-label" style="display: flex; justify-content: space-between; align-items: center;">
                    <span><i class="fa-solid fa-laptop"></i> Link (Đường dẫn tệp tin trên máy tính / Local / OneDrive)</span>
                    <button type="button" id="btn-browse-doc-file" class="button button-outline" style="padding: 2px 8px; font-size: 0.73rem; color: #0284c7; border-color: #bae6fd;">
                      <i class="fa-solid fa-folder-open"></i> Duyệt file...
                    </button>
                  </label>
                  <div style="display: flex; gap: 6px;">
                    <input type="text" class="form-control" name="local_link" id="input-doc-local-link" value="${editDoc?.local_link || (!String(editDoc?.file_link || '').startsWith('http') ? editDoc?.file_link : '') || ''}" placeholder="Vd: D:\\OneDrive\\DuAn_CHC1\\ThanhToan\\IPC03.xlsx" style="font-size: 0.85rem; font-family: monospace;">
                    <button type="button" id="btn-copy-doc-input-link" class="button button-outline" style="padding: 6px 10px;" title="Sao chép đường dẫn">
                      <i class="fa-regular fa-copy"></i>
                    </button>
                  </div>
                  <small style="color: #64748b; font-size: 0.72rem;">Đường dẫn file thực tế trên ổ đĩa máy tính hoặc thư mục dùng chung của dự án.</small>
                </div>

                <!-- 6. Link Drive Online -->
                <div class="form-group" style="margin-bottom: 14px;">
                  <label class="form-label" style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 4px; gap: 6px; flex-wrap: wrap;">
                    <span><i class="fa-brands fa-google-drive" style="color: #0284c7;"></i> Google Drive Link (Xem trực tuyến Online URL)</span>
                    <span style="display: inline-flex; gap: 6px; align-items: center;">
                      <button type="button" id="btn-doc-edit-open-drive-file" class="button button-outline" style="padding: 2px 8px; font-size: 0.73rem; color: #0284c7; border-color: #bae6fd; background: #f0f9ff;" title="Mở file trên Google Drive">
                        <i class="fa-solid fa-up-right-from-square"></i> Mở file
                      </button>
                      <button type="button" id="btn-doc-edit-open-drive-folder" class="button button-outline" style="padding: 2px 8px; font-size: 0.73rem; color: #0369a1; border-color: #bae6fd; background: #f0f9ff;" title="Mở thư mục chứa hồ sơ trên Google Drive">
                        <i class="fa-brands fa-google-drive"></i> Mở thư mục Drive
                      </button>
                    </span>
                  </label>
                  <input type="url" class="form-control" name="drive_link" id="input-doc-drive-link" value="${editDoc?.drive_link || (String(editDoc?.file_link || '').startsWith('http') ? editDoc?.file_link : '') || ''}" placeholder="https://drive.google.com/file/d/..." style="font-size: 0.85rem;">
                  <div id="doc-form-sync-status" style="margin-top: 6px; font-size: 0.76rem;"></div>
                </div>

                <!-- 7. Ngày xử lý & Ngày hoàn thành -->
                <div class="form-grid-2" style="margin-bottom: 14px;">
                  <div class="form-group" style="margin-bottom: 0;">
                    <label class="form-label" style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 4px; gap: 6px;">
                      <span style="font-size: 0.82rem; font-weight: 600; color: #334155; white-space: nowrap;">Ngày xử lý</span>
                      <button type="button" class="btn-set-today" data-target="input-doc-start-date" style="border: 1px solid #bfdbfe; background: #eff6ff; color: #1d4ed8; font-size: 0.72rem; font-weight: 600; padding: 2px 7px; border-radius: 4px; cursor: pointer; display: inline-flex; align-items: center; gap: 4px; white-space: nowrap; flex-shrink: 0;">
                        <i class="fa-regular fa-calendar-days" style="font-size: 0.68rem;"></i> Hôm nay
                      </button>
                    </label>
                    <div style="position: relative; display: flex; align-items: center;">
                      <input type="text" class="form-control doc-flex-date-input" name="start_date" id="input-doc-start-date" value="${initialProcessedDisplay}" placeholder="dd/mm hoặc dd/mm/yyyy" style="padding-right: 34px;">
                      <input type="date" id="picker-doc-start-date" value="${initialProcessedDate}" tabindex="-1" style="position: absolute; right: 6px; width: 22px; height: 22px; opacity: 0; pointer-events: none;">
                      <button type="button" class="btn-open-date-picker" data-picker="picker-doc-start-date" data-target="input-doc-start-date" title="Chọn từ lịch" style="position: absolute; right: 6px; border: none; background: transparent; color: #64748b; cursor: pointer; padding: 4px; display: inline-flex; align-items: center; justify-content: center;">
                        <i class="fa-regular fa-calendar"></i>
                      </button>
                    </div>
                  </div>

                  <div class="form-group" style="margin-bottom: 0;">
                    <label class="form-label" style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 4px; gap: 6px;">
                      <span style="font-size: 0.82rem; font-weight: 600; color: #334155; white-space: nowrap;">Ngày hoàn thành</span>
                      <button type="button" class="btn-set-today" data-target="input-doc-due-date" style="border: 1px solid #bfdbfe; background: #eff6ff; color: #1d4ed8; font-size: 0.72rem; font-weight: 600; padding: 2px 7px; border-radius: 4px; cursor: pointer; display: inline-flex; align-items: center; gap: 4px; white-space: nowrap; flex-shrink: 0;">
                        <i class="fa-regular fa-calendar-days" style="font-size: 0.68rem;"></i> Hôm nay
                      </button>
                    </label>
                    <div style="position: relative; display: flex; align-items: center;">
                      <input type="text" class="form-control doc-flex-date-input" name="due_date" id="input-doc-due-date" value="${initialCompletedDisplay}" placeholder="dd/mm hoặc dd/mm/yyyy" style="padding-right: 34px;">
                      <input type="date" id="picker-doc-due-date" value="${initialCompletedDate}" tabindex="-1" style="position: absolute; right: 6px; width: 22px; height: 22px; opacity: 0; pointer-events: none;">
                      <button type="button" class="btn-open-date-picker" data-picker="picker-doc-due-date" data-target="input-doc-due-date" title="Chọn từ lịch" style="position: absolute; right: 6px; border: none; background: transparent; color: #64748b; cursor: pointer; padding: 4px; display: inline-flex; align-items: center; justify-content: center;">
                        <i class="fa-regular fa-calendar"></i>
                      </button>
                    </div>
                  </div>
                </div>

                <!-- 8. Send To & Status -->
                <div class="form-grid-2" style="margin-bottom: 14px;">
                  <div class="form-group" style="margin-bottom: 0;">
                    <label class="form-label">Người nhận lại / Phụ trách</label>
                    <input type="text" class="form-control" name="recipient" id="input-doc-recipient" value="${editDoc?.recipient || ''}" placeholder="Vd: Đạt QS KD hoặc Ban QLDA">
                  </div>

                  <div class="form-group" style="margin-bottom: 0;">
                    <label class="form-label">Tình trạng hồ sơ</label>
                    <select class="form-control" name="status" id="select-doc-status">
                      <option value="Processing" ${selectedDocStatus === 'Processing' ? 'selected' : ''}>Đang xử lý (Processing)</option>
                      <option value="Checking" ${selectedDocStatus === 'Checking' ? 'selected' : ''}>Đang kiểm tra / Rà soát (Checking)</option>
                      <option value="Completed" ${selectedDocStatus === 'Completed' ? 'selected' : ''}>Đã hoàn thành (Completed)</option>
                      <option value="Accepted" ${selectedDocStatus === 'Accepted' ? 'selected' : ''}>Đã phê duyệt (Accepted)</option>
                      <option value="Approved" ${selectedDocStatus === 'Approved' ? 'selected' : ''}>Đã chấp thuận (Approved)</option>
                      <option value="Pending" ${selectedDocStatus === 'Pending' ? 'selected' : ''}>Chờ xử lý (Pending)</option>
                      <option value="UnderReview" ${selectedDocStatus === 'UnderReview' ? 'selected' : ''}>Đang xem xét (UnderReview)</option>
                      <option value="Draft" ${selectedDocStatus === 'Draft' ? 'selected' : ''}>Dự thảo (Draft)</option>
                      <option value="Returned" ${selectedDocStatus === 'Returned' ? 'selected' : ''}>Đã trả lại (Returned)</option>
                      <option value="Canceled" ${selectedDocStatus === 'Canceled' ? 'selected' : ''}>Đã hủy (Canceled)</option>
                    </select>
                  </div>
                </div>

                <!-- 9. Note (Ghi chú) -->
                <div class="form-group" style="margin-bottom: 0;">
                  <label class="form-label">Ghi chú diễn biến hồ sơ</label>
                  <textarea class="form-control" name="notes" id="input-doc-notes" rows="2" placeholder="Nhập ghi chú chi tiết về tình trạng bàn giao, xử lý hồ sơ...">${editDoc?.notes || editDoc?.note || ''}</textarea>
                </div>
              </div>

              <!-- CỘT PHẢI: SUPPORTING DOCUMENTS (HỒ SƠ KÈM THEO CHUẨN CPMS PLUS) -->
              <div style="background: var(--bg-card); border: 1px solid var(--border-color); border-radius: var(--radius-sm); padding: 14px; box-shadow: 0 1px 3px rgba(0,0,0,0.05);">
                <div style="font-weight: 700; font-size: 0.9rem; color: var(--text-main); margin-bottom: 12px; display: flex; align-items: center; justify-content: space-between; border-bottom: 1px solid var(--border-color); padding: 0 4px 8px 4px;">
                  <span><i class="fa-solid fa-layer-group" style="color: #6366f1;"></i> Supporting Documents</span>
                  <span style="font-size: 0.75rem; color: var(--text-muted); font-weight: 600; white-space: nowrap;">Số lượng</span>
                </div>

                <div style="display: flex; flex-direction: column; gap: 6px; font-size: 0.82rem;">
                  <!-- 1. GTTT -->
                  <div style="display: flex; align-items: center; justify-content: space-between; padding: 5px 8px; border-radius: 4px; background: var(--bg-card-subtle); gap: 8px;">
                    <label style="display: flex; align-items: center; gap: 8px; cursor: pointer; flex: 1; margin: 0; user-select: none; min-width: 0; white-space: nowrap;">
                      <input type="checkbox" class="chk-supporting" data-code="GTTT" ${supportingObj['GTTT'] ? 'checked' : ''}>
                      <span style="font-size: 0.82rem; font-weight: 500; color: var(--text-main);">Payment Certificate (GTTT)</span>
                    </label>
                    ${renderQtySelect('GTTT', supportingObj['GTTT'] || 0)}
                  </div>

                  <!-- 2. THKL -->
                  <div style="display: flex; align-items: center; justify-content: space-between; padding: 5px 8px; border-radius: 4px; background: var(--bg-card-subtle); gap: 8px;">
                    <label style="display: flex; align-items: center; gap: 8px; cursor: pointer; flex: 1; margin: 0; user-select: none; min-width: 0; white-space: nowrap;">
                      <input type="checkbox" class="chk-supporting" data-code="THKL" ${supportingObj['THKL'] ? 'checked' : ''}>
                      <span style="font-size: 0.82rem; font-weight: 500; color: var(--text-main);">Quantity Summary (THKL)</span>
                    </label>
                    ${renderQtySelect('THKL', supportingObj['THKL'] || 0)}
                  </div>

                  <!-- 3. DGKL -->
                  <div style="display: flex; align-items: center; justify-content: space-between; padding: 5px 8px; border-radius: 4px; background: var(--bg-card-subtle); gap: 8px;">
                    <label style="display: flex; align-items: center; gap: 8px; cursor: pointer; flex: 1; margin: 0; user-select: none; min-width: 0; white-space: nowrap;">
                      <input type="checkbox" class="chk-supporting" data-code="DGKL" ${supportingObj['DGKL'] ? 'checked' : ''}>
                      <span style="font-size: 0.82rem; font-weight: 500; color: var(--text-main);">Quantity Breakdown (DGKL)</span>
                    </label>
                    ${renderQtySelect('DGKL', supportingObj['DGKL'] || 0)}
                  </div>

                  <!-- 4. NTCL -->
                  <div style="display: flex; align-items: center; justify-content: space-between; padding: 5px 8px; border-radius: 4px; background: var(--bg-card-subtle); gap: 8px;">
                    <label style="display: flex; align-items: center; gap: 8px; cursor: pointer; flex: 1; margin: 0; user-select: none; min-width: 0; white-space: nowrap;">
                      <input type="checkbox" class="chk-supporting" data-code="NTCL" ${supportingObj['NTCL'] ? 'checked' : ''}>
                      <span style="font-size: 0.82rem; font-weight: 500; color: var(--text-main);">Quality Acceptance (NTCL)</span>
                    </label>
                    ${renderQtySelect('NTCL', supportingObj['NTCL'] || 0)}
                  </div>

                  <!-- 5. NTVL -->
                  <div style="display: flex; align-items: center; justify-content: space-between; padding: 5px 8px; border-radius: 4px; background: var(--bg-card-subtle); gap: 8px;">
                    <label style="display: flex; align-items: center; gap: 8px; cursor: pointer; flex: 1; margin: 0; user-select: none; min-width: 0; white-space: nowrap;">
                      <input type="checkbox" class="chk-supporting" data-code="NTVL" ${supportingObj['NTVL'] ? 'checked' : ''}>
                      <span style="font-size: 0.82rem; font-weight: 500; color: var(--text-main);">Material Acceptance (NTVL)</span>
                    </label>
                    ${renderQtySelect('NTVL', supportingObj['NTVL'] || 0)}
                  </div>

                  <!-- 6. HC (As-Built / Hoàn công) -->
                  <div style="display: flex; align-items: center; justify-content: space-between; padding: 5px 8px; border-radius: 4px; background: var(--bg-card-subtle); gap: 8px;">
                    <label style="display: flex; align-items: center; gap: 8px; cursor: pointer; flex: 1; margin: 0; user-select: none; min-width: 0; white-space: nowrap;">
                      <input type="checkbox" class="chk-supporting" data-code="HC" ${supportingObj['HC'] ? 'checked' : ''}>
                      <span style="font-size: 0.82rem; font-weight: 500; color: var(--text-main);">As-Built Documents (HC)</span>
                    </label>
                    ${renderQtySelect('HC', supportingObj['HC'] || 0)}
                  </div>

                  <!-- 7. HSK (Hồ sơ khác) -->
                  <div style="display: flex; align-items: center; justify-content: space-between; padding: 5px 8px; border-radius: 4px; background: var(--bg-card-subtle); gap: 8px;">
                    <label style="display: flex; align-items: center; gap: 8px; cursor: pointer; flex: 1; margin: 0; user-select: none; min-width: 0; white-space: nowrap;">
                      <input type="checkbox" class="chk-supporting" data-code="HSK" ${supportingObj['HSK'] ? 'checked' : ''}>
                      <span style="font-size: 0.82rem; font-weight: 500; color: var(--text-main);">Other Documents (HSK)</span>
                    </label>
                    ${renderQtySelect('HSK', supportingObj['HSK'] || 0)}
                  </div>

                  <!-- Ghi chú hồ sơ kèm theo (txtHoSoKemNote chuẩn VBA) -->
                  <div style="margin-top: 6px;">
                    <label class="form-label" style="font-size: 0.78rem; font-weight: 600; color: var(--text-muted); margin-bottom: 4px;">
                      Ghi chú hồ sơ kèm theo (HoSoKem Note)
                    </label>
                    <input type="text" class="form-control" id="input-supporting-note" value="${supportingNote}" placeholder="Vd: Bộ CO CQ gốc x1 hoặc Báo cáo tiến độ x5" style="font-size: 0.8rem;">
                  </div>
                </div>

                <div style="margin-top: 10px; padding-top: 8px; border-top: 1px dashed var(--border-color); font-size: 0.72rem; color: var(--text-muted);">
                  Mã hóa tự động chuẩn CPMS Plus: Lưu chuỗi cấu trúc hồ sơ đính kèm vào sheet <code>DOCUMENT_TRACKER</code>.
                </div>
              </div>
            </div>

            <!-- Footer Buttons (Sticky luôn hiển thị ở đáy popup) -->
            <div style="position: sticky; bottom: 0; z-index: 15; background: var(--bg-card); display: flex; justify-content: ${isEdit ? 'space-between' : 'flex-end'}; align-items: center; gap: 10px; margin: 14px -20px 0 -20px; padding: 12px 20px; border-top: 1px solid var(--border-color); box-shadow: 0 -4px 12px rgba(15, 23, 42, 0.06); flex-wrap: wrap;">
              ${
                isEdit
                  ? `<button type="button" id="btn-doc-edit-delete" class="button button-outline" style="color: var(--danger); border-color: #fca5a5; font-weight: 600;">
                      <i class="fa-solid fa-trash-can"></i> Xóa hồ sơ
                    </button>`
                  : ''
              }
              <div style="display: flex; gap: 10px; align-items: center; margin-left: auto;">
                <button type="button" class="button button-outline btn-close-submodal">Hủy</button>
                <button type="submit" class="button button-primary" style="padding: 8px 20px; font-weight: 700;">
                  <i class="fa-solid fa-floppy-disk"></i> ${isEdit ? 'Lưu thay đổi Hồ sơ' : 'Lưu Hồ sơ mới'}
                </button>
              </div>
            </div>
          </form>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    const closeSubModal = () => modal.remove();
    modal.querySelectorAll('.btn-close-submodal').forEach((b) => b.addEventListener('click', closeSubModal));

    // Nút Open File trên Header của form
    modal.querySelector('#btn-doc-edit-open-file')?.addEventListener('click', () => {
      const locLink = modal.querySelector('#input-doc-local-link')?.value || '';
      const drvLink = modal.querySelector('#input-doc-drive-link')?.value || '';
      this.handleOpenDocFile({ local_link: locLink, drive_link: drvLink, file_link: drvLink || locLink });
    });

    // Nút Open Folder trên Header của form
    modal.querySelector('#btn-doc-edit-open-folder')?.addEventListener('click', () => {
      const locLink = modal.querySelector('#input-doc-local-link')?.value || '';
      const drvLink = modal.querySelector('#input-doc-drive-link')?.value || '';
      this.handleOpenDocFolder({ local_link: locLink, drive_link: drvLink, file_link: drvLink || locLink }, targetContract);
    });

    // Nút Mở file Drive ở dòng Google Drive Link
    modal.querySelector('#btn-doc-edit-open-drive-file')?.addEventListener('click', () => {
      const drvLink = (modal.querySelector('#input-doc-drive-link')?.value || '').trim();
      if (drvLink && drvLink.startsWith('http')) {
        window.open(drvLink, '_blank');
      } else {
        this.showAppAlert?.('Hồ sơ này chưa có Google Drive Link.');
      }
    });

    // Nút Mở thư mục Drive ở dòng Google Drive Link
    modal.querySelector('#btn-doc-edit-open-drive-folder')?.addEventListener('click', async () => {
      const gdriveSvc = window.__MAIO_GDRIVE_SERVICE__;
      if (gdriveSvc && gdriveSvc.isSignedIn()) {
        try {
          const curPrjId = this.currentProjectId || 'CHC1';
          const safePrjId = String(curPrjId).replace(/[\/\\?%*:|"<>]/g, '_');
          const prjFolderId = await gdriveSvc.ensureFolderPath(['01_QuanLy_DuAn', `DuAn_${safePrjId}`]);
          const docNoVal = modal.querySelector('#txtSoCV')?.value || editDoc?.doc_no || '';
          const titleVal = modal.querySelector('input[name="title"]')?.value || editDoc?.title || '';
          const locVal = modal.querySelector('#input-doc-local-link')?.value || editDoc?.local_link || '';
          const catRadio = modal.querySelector('input[name="category"]:checked')?.value || editDoc?.category || 'OTHER';
          const resolvedCat = catRadio === 'Other' ? (modal.querySelector('#cboDocType')?.value || 'OTHER') : (catRadio === 'Contract' ? 'CON' : 'IPC');
          const segs = this.getDrivePathSegmentsForDoc({
            contract_id: targetContract.id,
            category: resolvedCat,
            doc_no: docNoVal,
            title: titleVal,
            local_link: locVal,
          });
          const targetFolderId = await gdriveSvc.ensureFolderPath(segs, prjFolderId);
          window.open(`https://drive.google.com/drive/folders/${targetFolderId}`, '_blank');
          return;
        } catch (err) {
          console.warn('Không mở được thư mục Drive trực tiếp:', err);
        }
      }
      window.open('https://drive.google.com/', '_blank');
    });

    // Nút Xóa hồ sơ ngay trong popup sửa hồ sơ
    modal.querySelector('#btn-doc-edit-delete')?.addEventListener('click', async () => {
      if (!editDoc) return;
      const ok = await this.confirmAsync({
        title: 'Xác nhận xóa hồ sơ',
        message: `Bạn có chắc muốn xóa hồ sơ "${editDoc.doc_no || editDoc.id}" không?`,
        confirmText: 'Xóa hồ sơ',
        cancelText: 'Hủy bỏ',
        confirmType: 'danger',
      });
      if (!ok) return;
      await db.delete('documents', editDoc.id);
      if (this.selectedReminderDocId === editDoc.id) this.selectedReminderDocId = null;
      closeSubModal();
      await this.loadData();
      this.updateReminderBadge();
      this.renderRemindersTab?.();
      this.renderOverviewPaymentDashboards?.();
      window.app?.renderGlobalTodoPanel?.();
      if (targetContract?.id) {
        this.refreshContractDetailIfOpen(targetContract.id, () => {
          setTimeout(() => {
            document.querySelector('.modal-tab-btn[data-target="m-tab-docs"]')?.click();
          }, 60);
        });
      }
      this.showLocalSaveStatus(`Đã xóa hồ sơ "${editDoc.doc_no || editDoc.id}"!`);
      this.syncToLocalFile().catch(() => {});
    });

    // Nút Hoán đổi Bên gửi <=> Bên nhận
    modal.querySelector('#btn-swap-doc-parties')?.addEventListener('click', () => {
      const inputIssuer = modal.querySelector('#input-doc-issuer');
      const inputRecip = modal.querySelector('#input-doc-recipients');
      if (inputIssuer && inputRecip) {
        const tmp = inputIssuer.value;
        inputIssuer.value = inputRecip.value;
        inputRecip.value = tmp;
      }
    });

    // Chuẩn hóa ngày linh hoạt (cho phép nhập dd/mm tự mặc định năm hiện tại) + đồng bộ date picker ẩn
    const normalizeDocDateField = (textEl, pickerId) => {
      if (!textEl) return '';
      const iso = this.parseFlexibleDateInput(textEl.value);
      if (iso) {
        textEl.value = this.formatDate(iso);
        const pickerEl = modal.querySelector(`#${pickerId}`);
        if (pickerEl) pickerEl.value = iso;
      }
      return iso;
    };

    modal.querySelectorAll('.btn-open-date-picker').forEach((btn) => {
      btn.addEventListener('click', () => {
        const pickerId = btn.getAttribute('data-picker');
        const targetId = btn.getAttribute('data-target');
        const pickerEl = modal.querySelector(`#${pickerId}`);
        const textEl = modal.querySelector(`#${targetId}`);
        if (!pickerEl) return;
        const curIso = this.parseFlexibleDateInput(textEl?.value);
        if (curIso) pickerEl.value = curIso;
        if (typeof pickerEl.showPicker === 'function') {
          pickerEl.showPicker();
        } else {
          pickerEl.click();
        }
      });
    });

    [
      { textId: 'input-doc-start-date', pickerId: 'picker-doc-start-date' },
      { textId: 'input-doc-due-date', pickerId: 'picker-doc-due-date' },
    ].forEach(({ textId, pickerId }) => {
      const textEl = modal.querySelector(`#${textId}`);
      const pickerEl = modal.querySelector(`#${pickerId}`);
      textEl?.addEventListener('blur', () => {
        const iso = normalizeDocDateField(textEl, pickerId);
        if (textId === 'input-doc-due-date' && iso) {
          const statusSel = modal.querySelector('#select-doc-status');
          if (statusSel) statusSel.value = completedDocStatus;
        }
      });
      textEl?.addEventListener('change', () => {
        const iso = normalizeDocDateField(textEl, pickerId);
        if (textId === 'input-doc-due-date' && iso) {
          const statusSel = modal.querySelector('#select-doc-status');
          if (statusSel) statusSel.value = completedDocStatus;
        }
      });
      pickerEl?.addEventListener('change', () => {
        if (pickerEl.value && textEl) {
          textEl.value = this.formatDate(pickerEl.value);
          textEl.dispatchEvent(new Event('change'));
        }
      });
    });

    // Nút Thiết lập ngày hôm nay (today)
    modal.querySelectorAll('.btn-set-today').forEach((btn) => {
      btn.addEventListener('click', () => {
        const targetInputId = btn.getAttribute('data-target');
        const inputEl = modal.querySelector(`#${targetInputId}`);
        if (inputEl) {
          const todayIso = new Date().toISOString().slice(0, 10);
          inputEl.value = this.formatDate(todayIso);
          inputEl.dispatchEvent(new Event('change'));
        }
      });
    });

    // Nút Duyệt file... (Browse file vào đúng thư mục dự án trên máy tính)
    const hiddenFileInput = modal.querySelector('#doc-file-hidden-picker');
    const localLinkInput = modal.querySelector('#input-doc-local-link');
    const titleInput = modal.querySelector('#input-doc-title');
    let pickedLocalFileObj = null;

    const applyPickedFile = (file, resolvedRelSegments = null) => {
      if (!file) return;
      pickedLocalFileObj = file;
      const curVal = String(localLinkInput?.value || '').trim();
      let suggestedPath = '';

      if (Array.isArray(resolvedRelSegments) && resolvedRelSegments.length > 0) {
        const relJoined = resolvedRelSegments.join('\\');
        const rootName = window.__MAIO_APP__?.localDirectoryHandle?.name || '';
        const basePrefix = this.resolveKnownLocalBasePrefix(rootName, curVal);
        suggestedPath = `${basePrefix.replace(/[\\/]+$/, '')}\\${relJoined}`;
      } else if (curVal && (curVal.includes('\\') || curVal.includes('/'))) {
        const lastSep = Math.max(curVal.lastIndexOf('\\'), curVal.lastIndexOf('/'));
        suggestedPath = curVal.slice(0, lastSep + 1) + file.name;
      } else {
        const basePrefix = this.resolveKnownLocalBasePrefix('', curVal);
        suggestedPath = `${basePrefix.replace(/[\\/]+$/, '')}\\${file.name}`;
      }

      if (localLinkInput) {
        localLinkInput.value = suggestedPath;
      }
      if (titleInput) {
        const lastDot = file.name.lastIndexOf('.');
        const nameWithoutExt = lastDot > 0 ? file.name.substring(0, lastDot) : file.name;
        titleInput.value = nameWithoutExt;
      }
    };

    modal.querySelector('#btn-browse-doc-file')?.addEventListener('click', async () => {
      if ('showOpenFilePicker' in window) {
        try {
          let dirHandle = await this.getAuthorizedLocalDirHandle();
          const curLocalPath = String(localLinkInput?.value || '').trim();
          const siblingDocPath = (!curLocalPath || curLocalPath.startsWith('http'))
            ? (this.documents || []).find(
                (d) => d.contract_id === activeContract?.id && d.local_link && !String(d.local_link).startsWith('http')
              )?.local_link || ''
            : '';
          const refPath = (curLocalPath && !curLocalPath.startsWith('http')) ? curLocalPath : siblingDocPath;

          if (!dirHandle && refPath && 'showDirectoryPicker' in window) {
            const wantGrant = await this.confirmAsync({
              title: 'Cấp quyền thư mục dự án trên trình duyệt',
              message:
                'Trình duyệt chưa được cấp quyền truy cập thư mục gốc dự án nên nút Duyệt file sẽ mở thư mục mặc định.\n\nBạn có muốn chọn thư mục gốc dự án (VD: _Westlake Residential) 1 lần ngay bây giờ để mở thẳng vào đúng thư mục hồ sơ không?',
              confirmText: 'Chọn thư mục gốc ngay',
              cancelText: 'Mở mặc định',
              type: 'info',
            });
            if (wantGrant) {
              try {
                const pickedRoot = await window.showDirectoryPicker({ mode: 'read' });
                if (pickedRoot) {
                  dirHandle = pickedRoot;
                  if (window.__MAIO_APP__) window.__MAIO_APP__.localDirectoryHandle = pickedRoot;
                  if (this.currentProjectId && typeof db.saveProjectDirHandle === 'function') {
                    await db.saveProjectDirHandle(this.currentProjectId, pickedRoot);
                  }
                  window.__MAIO_APP__?.updateLocalFolderSettingsLabel?.();
                }
              } catch (_) {}
            }
          }

          let startInHandle = dirHandle || this.activeFileHandle || undefined;
          let pickerId = null;
          if (dirHandle) {
            pickerId = this.buildFilePickerId(dirHandle.name);
            if (refPath) {
              try {
                const normRef = this.normalizeLocalPathForOpen(refPath);
                const folderPath = this.getFolderPath(normRef) || normRef;
                const targetFileName = this.getBaseName(normRef);
                const subDir = await this.resolveSubDirHandleByPath(dirHandle, folderPath, targetFileName);
                if (subDir) {
                  startInHandle = subDir;
                  pickerId = this.buildFilePickerId(folderPath);
                }
              } catch (_) {}
            }
          }

          const [fileHandle] = await window.showOpenFilePicker({
            ...(pickerId ? { id: pickerId } : {}),
            ...(startInHandle ? { startIn: startInHandle } : {}),
            multiple: false,
          });
          if (fileHandle) {
            const file = await fileHandle.getFile();
            let relSegs = null;
            if (dirHandle && typeof dirHandle.resolve === 'function') {
              try {
                relSegs = await dirHandle.resolve(fileHandle);
              } catch (_) {}
            }
            applyPickedFile(file, relSegs);
            return;
          }
        } catch (err) {
          if (err?.name === 'AbortError') return;
        }
      }
      hiddenFileInput?.click();
    });

    hiddenFileInput?.addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) {
        applyPickedFile(file, null);
      }
    });

    // Nút sao chép đường dẫn ô Link
    modal.querySelector('#btn-copy-doc-input-link')?.addEventListener('click', () => {
      const val = localLinkInput?.value || '';
      if (val) {
        navigator.clipboard.writeText(val).then(() => {
          alert(`Đã sao chép đường dẫn: ${val}`);
        });
      }
    });

    // Xử lý chọn số lượng Supporting Documents qua dropdown combobox (0..10)
    modal.querySelectorAll('.select-supporting-qty').forEach((sel) => {
      sel.addEventListener('change', () => {
        const code = sel.getAttribute('data-code');
        const chk = modal.querySelector(`.chk-supporting[data-code="${code}"]`);
        const val = parseInt(sel.value, 10) || 0;
        if (chk) {
          chk.checked = val > 0;
        }
        if (val > 0) {
          sel.style.backgroundColor = '#eff6ff';
          sel.style.borderColor = '#93c5fd';
          sel.style.color = '#1d4ed8';
        } else {
          sel.style.backgroundColor = '#f8fafc';
          sel.style.borderColor = '#cbd5e1';
          sel.style.color = '#64748b';
        }
      });
    });

    // Khi người dùng tick checkbox: nếu đang là 0 thì chuyển thành 1. Khi bỏ tick: chuyển về 0
    modal.querySelectorAll('.chk-supporting').forEach((chk) => {
      chk.addEventListener('change', () => {
        const code = chk.getAttribute('data-code');
        const sel = modal.querySelector(`.select-supporting-qty[data-code="${code}"]`);
        if (sel) {
          if (chk.checked) {
            if (sel.value === '0') sel.value = '1';
            sel.style.backgroundColor = '#eff6ff';
            sel.style.borderColor = '#93c5fd';
            sel.style.color = '#1d4ed8';
          } else {
            sel.value = '0';
            sel.style.backgroundColor = '#f8fafc';
            sel.style.borderColor = '#cbd5e1';
            sel.style.color = '#64748b';
          }
        }
      });
    });

    // Cấu trúc phân nhánh SubType 1 và SubType 2 theo mã nguồn VBA frmDocumentEdit
    const subType1Map = {
      RFA: ['ITP', 'MSA', 'HSE', 'SCH', 'GEN', 'MS', 'SD'],
      MOM: ['HSE', 'MEP', 'KOM'],
    };

    const subType2Map = {
      GEN: ['FS', 'E'],
      MSA: ['HVAC', 'E', 'FS', 'PL', 'FF'],
      ITP: ['HVAC', 'E', 'PL', 'FF'],
      SCH: ['E'],
      MS: ['HVAC', 'E', 'PL', 'FF'],
      SD: ['HVAC', 'E', 'ELV', 'FA', 'PL', 'FF'],
    };

    const updateSubType1 = (dt) => {
      const cbo1 = modal.querySelector('#cboSubType1');
      if (!cbo1) return;
      const upperDt = String(dt || '').trim().toUpperCase();
      const list = subType1Map[upperDt] || [];
      const curVal = cbo1.value;
      cbo1.innerHTML = '<option value="">-- Nhánh 1 --</option>' + list.map((s) => `<option value="${s}" ${curVal === s ? 'selected' : ''}>${s}</option>`).join('');
      cbo1.disabled = list.length === 0;
      if (list.length === 0) {
        cbo1.value = '';
        updateSubType2('');
      } else {
        updateSubType2(cbo1.value);
      }
    };

    const updateSubType2 = (st1) => {
      const cbo2 = modal.querySelector('#cboSubType2');
      if (!cbo2) return;
      const upperSt1 = String(st1 || '').trim().toUpperCase();
      const list = subType2Map[upperSt1] || [];
      const curVal = cbo2.value;
      cbo2.innerHTML = '<option value="">-- Nhánh 2 --</option>' + list.map((s) => `<option value="${s}" ${curVal === s ? 'selected' : ''}>${s}</option>`).join('');
      cbo2.disabled = list.length === 0;
      if (list.length === 0) {
        cbo2.value = '';
      }
    };

    // Hàm sinh số chuẩn CPMS Plus (TryGenerateDocNumber chuẩn 100% VBA)
    const tryGenerateDocNumber = (isManualClick = false) => {
      const catRadio = modal.querySelector('input[name="category"]:checked')?.value || 'Other';
      const docNoInput = modal.querySelector('#input-doc-no');
      const chkNew = modal.querySelector('#chkNewDoc');
      if (!docNoInput) return;

      const cboDocTypeVal = (modal.querySelector('#cboDocType')?.value || '').trim().toUpperCase();
      const isContractType = catRadio === 'Contract' || (catRadio === 'Other' && ['CON', 'CONTRACT'].includes(cboDocTypeVal));
      if (isContractType) {
        docNoInput.value = activeContract.contract_no || activeContract.id;
        if (chkNew) {
          chkNew.checked = true;
          chkNew.disabled = true;
        }
        return;
      }

      // Khi tạo APP, PKG thì không tự sinh số mà để người dùng tự nhập số
      const isManualAppOrPkg = catRadio === 'Other' && ['APP', 'APPENDIX', 'PL', 'PLHD', 'PKG'].includes(cboDocTypeVal);
      if (isManualAppOrPkg && !isManualClick) {
        if (chkNew) chkNew.disabled = false;
        if (!isEdit) {
          docNoInput.value = '';
          docNoInput.placeholder = 'Nhập số phụ lục / gói thầu (vd: APP-10, PKG-03, 01/PLHD...)';
        }
        return;
      }

      const issuerInput = modal.querySelector('#input-doc-issuer');
      const recipInput = modal.querySelector('#input-doc-recipients');
      let issuer = (issuerInput?.value || '').trim().toUpperCase();
      let recip = (recipInput?.value || '').trim().toUpperCase();
      if (isManualClick) {
        const curParty = this.getContractPartyCodes(activeContract);
        if (!issuer && curParty.codeB) {
          issuer = curParty.codeB;
          if (issuerInput) issuerInput.value = issuer;
        }
        if (!recip && curParty.codeA) {
          recip = curParty.codeA;
          if (recipInput) recipInput.value = recip;
        }
        if (issuer && recip && issuer === recip && curParty.codeA && curParty.codeB && curParty.codeA !== curParty.codeB) {
          if (issuer === curParty.codeA) {
            issuer = curParty.codeB;
            if (issuerInput) issuerInput.value = issuer;
          } else {
            recip = curParty.codeA;
            if (recipInput) recipInput.value = recip;
          }
        }
      }
      if (!issuer || !recip) return;

      let docTypeCode = '';
      if (catRadio === 'IPC') {
        docTypeCode = 'IPC';
      } else {
        const cboDocType = modal.querySelector('#cboDocType');
        docTypeCode = (cboDocType?.value || '').trim().toUpperCase() || 'RFA';
      }

      // Ghép APP/PKG suffix nếu là Phụ lục / Gói con (Chuẩn CPMS Plus)
      let fullDocType = docTypeCode;
      const cno = String(targetContract.contract_no || '').trim().toUpperCase();
      if (cno.startsWith('APP-') || cno.startsWith('PKG-')) {
        fullDocType = fullDocType + '-' + cno.replace(/-/g, '');
      }

      // Ghép SubType1 và SubType2 nếu có (dành cho RFA, MOM...)
      if (catRadio === 'Other') {
        const st1 = modal.querySelector('#cboSubType1')?.value?.trim().toUpperCase();
        const st2 = modal.querySelector('#cboSubType2')?.value?.trim().toUpperCase();
        if (st1) fullDocType += '-' + st1;
        if (st2) fullDocType += '-' + st2;
      }

      // Ngày YYMMDD & Mã dự án (ưu tiên PROJ ngắn như CHC1)
      const dateVal = this.parseFlexibleDateInput(modal.querySelector('#input-doc-start-date')?.value) || new Date().toISOString().slice(0, 10);
      const yymmdd = dateVal.slice(2, 4) + dateVal.slice(5, 7) + dateVal.slice(8, 10);
      const curPrj = (this.projects || []).find((p) => p.id === (activeContract.project_id || this.currentProjectId));
      const projCode = curPrj?.code || this.currentProjectId || 'CHC1';

      // Tính serial lớn nhất theo đúng hợp đồng và loại hồ sơ (bỏ qua các hồ sơ Cancel / Returned / Rejected)
      const allDocs = this.documents || [];
      let maxSerial = 0;
      let latestDocNo = '';
      allDocs.forEach((d) => {
        if (d.contract_id !== activeContract.id) return;
        if (this.isDocCanceledOrReturned(d)) return;

        let dCat = String(d.category || '').trim().toUpperCase();
        if (dCat === 'CONTRACT') dCat = 'CON';
        const dNo = String(d.doc_no || '').trim();
        if (dCat === 'IPC' || docTypeCode === 'IPC') {
          if (dCat !== docTypeCode) return;
        } else if (dCat !== docTypeCode) {
          const dOtherType = String(d.other_doctype || d.sub_type1 || '').trim().toUpperCase();
          const docNoHasType = dNo.toUpperCase().includes(`.${docTypeCode}.`) || dNo.toUpperCase().includes(`.${docTypeCode}-`);
          if (dOtherType !== docTypeCode && !docNoHasType) {
            if (dCat !== 'OTHER' || dOtherType) return;
          }
        }

        if (!dNo) return;
        const parts = dNo.split('.');
        for (const p of parts) {
          if (/^\d{3}$/.test(p)) {
            const sn = parseInt(p, 10);
            if (sn >= maxSerial) {
              maxSerial = sn;
              latestDocNo = dNo;
            }
            break;
          }
        }
      });

      if (maxSerial === 0) {
        if (chkNew) {
          chkNew.disabled = false;
        }
        const isNew = chkNew ? chkNew.checked : true;
        docNoInput.value = isNew
          ? `${yymmdd}.${projCode}.${issuer}.${fullDocType}.${recip}.001`
          : `${yymmdd}.${projCode}.${issuer}.${fullDocType}.${recip}.001.A`;
      } else {
        if (chkNew) chkNew.disabled = false;
        const isNew = chkNew ? chkNew.checked : true;
        if (isNew) {
          const nextSerial = String(maxSerial + 1).padStart(3, '0');
          docNoInput.value = `${yymmdd}.${projCode}.${issuer}.${fullDocType}.${recip}.${nextSerial}`;
        } else {
          // Bỏ check Tạo số mới: dùng số cũ gần nhất và thêm mã A, B, C... cho các lần tiếp theo
          const serialStr = String(maxSerial).padStart(3, '0');
          const usedSuffixes = new Set();
          allDocs.forEach((d) => {
            if (d.contract_id !== activeContract.id) return;
            if (this.isDocCanceledOrReturned(d)) return;
            const parts = String(d.doc_no || '').split('.');
            const sIdx = parts.findIndex((p) => p === serialStr);
            if (sIdx !== -1 && sIdx + 1 < parts.length) {
              const suf = parts[sIdx + 1].trim().toUpperCase();
              if (/^[A-Z]$/.test(suf)) usedSuffixes.add(suf);
            }
          });

          let verSuffix = 'A';
          for (let i = 0; i < 26; i++) {
            const ch = String.fromCharCode(65 + i);
            if (!usedSuffixes.has(ch)) {
              verSuffix = ch;
              break;
            }
          }

          let baseLatest = latestDocNo || `${yymmdd}.${projCode}.${issuer}.${fullDocType}.${recip}.${serialStr}`;
          const latestParts = baseLatest.split('.');
          const latestSerialIdx = latestParts.findIndex((p) => p === serialStr);
          if (latestSerialIdx !== -1) {
            baseLatest = latestParts.slice(0, latestSerialIdx + 1).join('.');
          }
          docNoInput.value = `${baseLatest}.${verSuffix}`;
        }
      }
    };

    // Tự động đồng bộ ngày nhận & ngày hoàn thành = ngày ký khi chọn loại Contract hoặc APP
    const syncDatesForContractOrApp = () => {
      if (!activeContract?.signing_date) return;
      const signStr = this.formatDateForInput(activeContract.signing_date);
      if (!signStr) return;
      const catRadio = modal.querySelector('input[name="category"]:checked')?.value || '';
      const dtVal = (modal.querySelector('#cboDocType')?.value || '').trim().toUpperCase();
      const isConOrApp = catRadio === 'Contract' ||
        (catRadio === 'Other' && ['APP', 'APPENDIX', 'PL', 'PLHD', 'CON', 'CONTRACT'].includes(dtVal));
      if (!isConOrApp) return;
      const startInput = modal.querySelector('#input-doc-start-date');
      const dueInput = modal.querySelector('#input-doc-due-date');
      if (startInput) {
        startInput.value = this.formatDate(signStr);
        const startPicker = modal.querySelector('#picker-doc-start-date');
        if (startPicker) startPicker.value = signStr;
      }
      if (dueInput) {
        dueInput.value = this.formatDate(signStr);
        const duePicker = modal.querySelector('#picker-doc-due-date');
        if (duePicker) duePicker.value = signStr;
      }
    };

    // Sự kiện chuyển đổi Document Type (Contract / IPC / Other)
    modal.querySelectorAll('input[name="category"]').forEach((r) => {
      r.addEventListener('change', () => {
        const val = r.value;
        const otherContainer = modal.querySelector('#other-doctype-container');
        if (otherContainer) {
          otherContainer.style.display = val === 'Other' ? 'block' : 'none';
        }
        if (val === 'Other') {
          const dtVal = modal.querySelector('#cboDocType')?.value || 'RFA';
          updateSubType1(dtVal);
        }
        syncDatesForContractOrApp();
        tryGenerateDocNumber();
      });
    });

    // Sự kiện khi thay đổi cboDocType, cboSubType1, cboSubType2
    modal.querySelector('#cboDocType')?.addEventListener('input', (e) => {
      updateSubType1(e.target.value);
      syncDatesForContractOrApp();
      tryGenerateDocNumber();
    });
    modal.querySelector('#cboDocType')?.addEventListener('change', (e) => {
      updateSubType1(e.target.value);
      syncDatesForContractOrApp();
      tryGenerateDocNumber();
    });
    modal.querySelector('#cboSubType1')?.addEventListener('change', (e) => {
      updateSubType2(e.target.value);
      if (!isEdit) tryGenerateDocNumber();
    });
    modal.querySelector('#cboSubType2')?.addEventListener('change', () => {
      if (!isEdit) tryGenerateDocNumber();
    });

    // Sự kiện tick / bỏ tick chkNewDoc
    modal.querySelector('#chkNewDoc')?.addEventListener('change', () => {
      if (!isEdit) tryGenerateDocNumber();
    });

    // Nút Sinh số chuẩn (luôn cho phép sinh lại khi người dùng chủ động bấm)
    modal.querySelector('#btn-auto-gen-docno')?.addEventListener('click', () => {
      tryGenerateDocNumber(true);
    });

    // Khi thay đổi ngày nhận hoặc đối tác -> chỉ tự động cập nhật số khi đang Tạo mới (không ghi đè mã số khi Sửa)
    modal.querySelector('#input-doc-start-date')?.addEventListener('change', () => {
      if (!isEdit) tryGenerateDocNumber();
    });
    modal.querySelector('#input-doc-issuer')?.addEventListener('change', () => {
      if (!isEdit) tryGenerateDocNumber();
    });
    modal.querySelector('#input-doc-recipients')?.addEventListener('change', () => {
      if (!isEdit) tryGenerateDocNumber();
    });

    // Khởi tạo trạng thái ban đầu của cboSubType1 và cboSubType2
    const initialDt = modal.querySelector('#cboDocType')?.value || 'RFA';
    updateSubType1(initialDt);
    if (editDoc?.sub_type1) {
      const c1 = modal.querySelector('#cboSubType1');
      if (c1) {
        c1.value = editDoc.sub_type1;
        updateSubType2(editDoc.sub_type1);
        if (editDoc.sub_type2) {
          const c2 = modal.querySelector('#cboSubType2');
          if (c2) c2.value = editDoc.sub_type2;
        }
      }
    }

    // Khi tạo mới hồ sơ: tự động nhảy số thứ tự tiếp theo ngay khi mở popup
    if (!isEdit) {
      tryGenerateDocNumber();
    }

    // Xử lý lưu hồ sơ
    modal.querySelector('#form-doc-edit').addEventListener('submit', async (e) => {
      e.preventDefault();
      const formData = new FormData(e.target);

      // Mã hóa supporting docs chuẩn CPMS Plus VBA: GTTT:10|THKL:10|NTVL:1|HSK:1|NOTE:...
      const supportingArr = [];
      ['GTTT', 'THKL', 'DGKL', 'NTCL', 'NTVL', 'HC', 'HSK'].forEach((code) => {
        const chk = modal.querySelector(`.chk-supporting[data-code="${code}"]`);
        const sel = modal.querySelector(`.select-supporting-qty[data-code="${code}"]`);
        const qty = parseInt(sel?.value, 10) || 0;
        if (chk && chk.checked && qty > 0) {
          supportingArr.push(`${code}:${qty}`);
        }
      });
      const noteVal = modal.querySelector('#input-supporting-note')?.value?.trim();
      if (noteVal) {
        supportingArr.push(`NOTE:${noteVal}`);
      }
      const supportingDocsStr = supportingArr.join('|');

      const rawCat = formData.get('category') || 'Other';
      let finalCategory = rawCat;
      const otherDocType = (formData.get('other_doctype') || '').trim().toUpperCase();
      if (rawCat === 'Other' && otherDocType) {
        finalCategory = otherDocType;
      }

      const localLink = formData.get('local_link')?.trim() || '';
      const driveLink = formData.get('drive_link')?.trim() || '';

      const parsedStartDate = this.parseFlexibleDateInput(formData.get('start_date')) || null;
      const parsedDueDate = this.parseFlexibleDateInput(formData.get('due_date')) || null;

      let finalDocId = String(formData.get('id') || '').trim();
      if (!isEdit) {
        const allDbDocs = await db.getAll('documents');
        this._allDocumentIds = new Set(allDbDocs.map((d) => String(d?.id || '').trim()).filter(Boolean));
        if (!finalDocId || this._allDocumentIds.has(finalDocId)) {
          finalDocId = this.generateUniqueDocId();
        }
      }

      const docData = {
        ...(editDoc || {}),
        id: finalDocId,
        project_id: activeContract.project_id || this.currentProjectId,
        contract_id: activeContract.id,
        category: finalCategory,
        other_doctype: otherDocType,
        sub_type1: (formData.get('sub_type1') || '').trim().toUpperCase(),
        sub_type2: (formData.get('sub_type2') || '').trim().toUpperCase(),
        title: (formData.get('title') || '').trim(),
        doc_no: (formData.get('doc_no') || '').trim(),
        issuer: (formData.get('issuer') || '').trim().toUpperCase(),
        recipients: (formData.get('recipients') || '').trim().toUpperCase(),
        local_link: localLink,
        drive_link: driveLink,
        file_link: driveLink || localLink || '',
        start_date: parsedStartDate,
        due_date: parsedDueDate,
        received_date: parsedStartDate,
        return_date: parsedDueDate,
        recipient: (formData.get('recipient') || '').trim(),
        status: formData.get('status') || (parsedDueDate ? completedDocStatus : defaultDocStatus),
        notes: (formData.get('notes') || '').trim(),
        supporting_docs: supportingDocsStr,
        quantity: 1,
        lan_val: editDoc?.lan_val || 1,
      };

      const prevRecipient = String(editDoc?.recipient || '').trim();
      const nextRecipient = docData.recipient;
      const shouldSyncRecipient = (nextRecipient && (nextRecipient !== prevRecipient)) || (nextRecipient === '' && prevRecipient !== '');
      const syncTrRecipient = (trObj) => {
        if (!trObj || typeof trObj !== 'object') return false;
        if (shouldSyncRecipient || (nextRecipient && !String(trObj.recipientName || '').trim())) {
          trObj.recipientName = nextRecipient;
          trObj.receiverSignName = nextRecipient;
          trObj.receiveDate = nextRecipient
            ? (trObj.receiveDate || parsedDueDate || trObj.issueDate || new Date().toISOString().slice(0, 10))
            : '';
          trObj.updatedAt = new Date().toISOString();
          return true;
        }
        return false;
      };
      syncTrRecipient(docData.transmittalSheet);

      await db.put('documents', docData);
      for (const linkedDoc of (this.documents || [])) {
        if (
          linkedDoc &&
          linkedDoc.id !== docData.id &&
          linkedDoc.transmittalSheet &&
          (linkedDoc.transmittalSheet.sourceDocId === docData.id || linkedDoc.source_doc_id === docData.id)
        ) {
          if (syncTrRecipient(linkedDoc.transmittalSheet)) {
            await db.put('documents', linkedDoc);
          }
        }
      }
      this._allDocumentIds?.add(docData.id);
      closeSubModal();

      // Cập nhật dữ liệu & giao diện ngay lập tức sau khi đóng popup (không bắt người dùng chờ Drive/Local sync)
      await this.loadData();
      this.updateReminderBadge();
      const refreshDocViews = () => {
        const contractModal = document.getElementById('contract-detail-modal');
        const isContractModalOpen = Boolean(contractModal && !contractModal.classList.contains('hidden'));
        if (isContractModalOpen) {
          const openDetailId = contractModal.dataset.currentContractId || activeContract.id;
          this.openContractDetail(openDetailId);
          document.querySelector('#contract-detail-modal .modal-tab-btn[data-target="m-tab-docs"]')?.click();
          const newRow = document.querySelector(`#m-tab-docs tr[data-doc-id="${docData.id}"]`);
          if (newRow) {
            newRow.scrollIntoView({ behavior: 'smooth', block: 'center' });
            newRow.style.backgroundColor = '#eff6ff';
          }
        }
        if (this.currentCpmsTab === 'reminder' || document.getElementById('reminder-table-tbody')) {
          this.selectedReminderDocId = docData.id;
          this.refreshReminderListAndDetail();
          const remRow = document.querySelector(`#reminder-table-tbody tr[data-doc-id="${docData.id}"]`);
          if (remRow) {
            remRow.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
          }
        } else {
          this.render();
        }
      };
      refreshDocViews();
      this.showToast(`Đã lưu thành công Hồ sơ "${docData.doc_no || docData.id}"!`, 'success');

      // Tự động kiểm tra sai khác & upload file lên Google Drive + đồng bộ file local ở nền
      try {
        if (typeof window.__MAIO_APP__?.syncSingleDocumentToDrive === 'function') {
          await window.__MAIO_APP__.syncSingleDocumentToDrive(docData, pickedLocalFileObj);
          await this.loadData();
          refreshDocViews();
        }
      } catch (e) {
        console.warn('Lỗi đồng bộ hồ sơ lên Drive:', e);
      }
      await this.syncToLocalFile();
    });

    // Kiểm tra trạng thái đồng bộ Local <-> Drive ngay khi mở xem/sửa hồ sơ
    if (editDoc) {
      this.runLiveDocSyncCheck(editDoc, modal.querySelector('#doc-form-sync-status'), modal.querySelector('#input-doc-drive-link'));
    }

    // Tìm kiếm & chuyển nhanh Hợp đồng / Công ty khi tạo mới hồ sơ
    if (allowContractSelect) {
      const searchEl = modal.querySelector('#doc-contract-search');
      const selectEl = modal.querySelector('#doc-contract-select');

      const updateActiveContractUI = (c) => {
        if (!c) return;
        activeContract = c;
        targetContract = c;
        const hiddenContractInput = modal.querySelector('input[name="contract_id"]');
        if (hiddenContractInput) hiddenContractInput.value = c.id;

        const hdrNo = modal.querySelector('#doc-modal-hdr-no');
        const hdrCompany = modal.querySelector('#doc-modal-hdr-company');
        const hdrVal = modal.querySelector('#doc-modal-hdr-val');
        const hdrDateWrap = modal.querySelector('#doc-modal-hdr-date-wrap');
        const hdrDate = modal.querySelector('#doc-modal-hdr-date');
        const hdrScope = modal.querySelector('#doc-modal-hdr-scope');
        if (hdrNo) hdrNo.innerHTML = `<i class="fa-solid fa-file-invoice"></i> ${c.contract_no || c.id}`;
        if (hdrCompany) {
          hdrCompany.textContent = c.company_b || c.company_a || '—';
          hdrCompany.title = c.company_b || c.company_a || '—';
        }
        if (hdrVal) hdrVal.textContent = this.formatCurrency(c.contract_val || 0);
        if (hdrDateWrap && hdrDate) {
          if (c.signing_date) {
            hdrDateWrap.style.display = '';
            hdrDate.innerHTML = `<i class="fa-regular fa-calendar-check" style="margin-right: 3px;"></i>${this.formatDate(c.signing_date)}`;
          } else {
            hdrDateWrap.style.display = 'none';
          }
        }
        if (hdrScope) {
          hdrScope.textContent = c.scope_of_work || 'Hồ sơ tài liệu chứng từ theo dõi (Document Tracker)';
          hdrScope.title = c.scope_of_work || '';
        }

        const newDocId = this.generateUniqueDocId();
        const idInput = modal.querySelector('input[name="id"]');
        if (idInput) idInput.value = newDocId;

        const newPartyCodes = this.getContractPartyCodes(c);
        const issuerInput = modal.querySelector('input[name="issuer"]');
        const recipInput = modal.querySelector('input[name="recipients"]');
        if (issuerInput && !issuerInput.dataset.userEdited) {
          issuerInput.value = newPartyCodes.codeB || '';
        }
        if (recipInput && !recipInput.dataset.userEdited) {
          recipInput.value = newPartyCodes.codeA || 'EC';
        }
        if (!isEdit) {
          tryGenerateDocNumber();
        }
      };

      searchEl?.addEventListener('input', (ev) => {
        const q = String(ev.target.value || '').trim().toLowerCase();
        const filtered = q
          ? projectContracts.filter((c) => {
              const hay = `${c.contract_no || ''} ${c.company_b || ''} ${c.company_a || ''} ${c.code_b || ''} ${c.code_a || ''} ${c.scope_of_work || ''}`.toLowerCase();
              return hay.includes(q);
            })
          : projectContracts;

        selectEl.innerHTML = filtered.length
          ? filtered
              .map((c) => {
                const party = c.company_b || c.company_a || 'Chưa rõ công ty';
                const scope = c.scope_of_work ? ` — ${c.scope_of_work}` : '';
                return `<option value="${c.id}" ${c.id === activeContract.id ? 'selected' : ''}>[Nhóm ${c.group}] ${c.contract_no || c.id} | ${party}${scope}</option>`;
              })
              .join('')
          : '<option value="" disabled>Không tìm thấy hợp đồng phù hợp</option>';

        if (filtered.length && !filtered.some((c) => c.id === activeContract.id)) {
          selectEl.value = filtered[0].id;
          updateActiveContractUI(filtered[0]);
        }
      });

      selectEl?.addEventListener('change', (ev) => {
        const picked = projectContracts.find((c) => c.id === ev.target.value);
        if (picked) updateActiveContractUI(picked);
      });
    }
  }

  // ==========================================
  // FORM NHẬP THANH TOÁN (PAYMENT ENTRY) & ĐỢT CHI CPB
  // ==========================================
  openPaymentEntryModal(targetContract = null) {
    // Nếu chưa truyền targetContract, ưu tiên chọn HĐ đang chọn trong tab giải ngân hoặc HĐ đầu tiên của nhóm
    if (!targetContract) {
      if (this.selectedDisburseContractId) {
        targetContract = this.contracts.find((c) => c.id === this.selectedDisburseContractId);
      }
      if (!targetContract) {
        const groupContracts = this.contracts.filter((c) => c.group === (this.disburseGroup || 'A'));
        targetContract = groupContracts[0] || this.contracts[0];
      }
    }

    if (!targetContract) {
      alert('Chưa có hợp đồng nào trong dự án để thêm đợt thanh toán. Vui lòng tạo hợp đồng trước!');
      return;
    }

    const isCpb = targetContract.is_cpb || targetContract.contract_type === 'CPB' || (targetContract.id && targetContract.id.startsWith('B-CPB-'));
    const realPayments = this.getRealPayments(targetContract.id);
    const nextIdx = realPayments.length + 1;
    const ledgerId = `LG-${Date.now()}`;

    // Lọc danh sách hợp đồng khả dụng để người dùng có thể đổi HĐ ngay trong form
    const availableContracts = this.contracts.filter(c => c.project_id === (targetContract.project_id || this.currentProjectId));
    const defaultPayRate = Number(targetContract.exchange_rate) || 1;

    const modal = document.createElement('div');
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 700px;">
        <div class="modal-header">
          <h3 id="payment-modal-title" style="font-size: 1.05rem; font-weight: 700; color: ${isCpb ? '#92400e' : 'inherit'};">
            ${isCpb ? `<i class="fa-solid fa-receipt" style="color: #d97706;"></i> Nhập đợt Chi phí cho ${targetContract.scope_of_work || targetContract.contract_no}` : `Nhập đợt Giải ngân cho ${targetContract.contract_no}`}
          </h3>
          <button class="button button-outline btn-close-submodal" style="padding: 4px 8px;"><i class="fa-solid fa-xmark"></i></button>
        </div>
        <div class="modal-body">
          <form id="form-payment">
            <div class="form-group" style="margin-bottom: 12px;">
              <label class="form-label">Chọn Hợp đồng / Khoản chi phí cần giải ngân <span style="color: var(--danger);">*</span></label>
              <select class="form-control" name="contract_id" id="payment-select-contract" required>
                ${availableContracts.map((c) => {
                  const isC = c.id === targetContract.id;
                  const cType = c.is_cpb || c.contract_type === 'CPB' ? 'CPB' : `Nhóm ${c.group}`;
                  return `<option value="${c.id}" ${isC ? 'selected' : ''}>[${cType}] ${c.contract_no || c.id} — ${c.scope_of_work || (c.is_cpb ? 'Chi phí Ban' : 'Hợp đồng')}</option>`;
                }).join('')}
              </select>
            </div>

            <div class="form-grid-3">
              <div class="form-group">
                <label class="form-label" id="lbl-payment-no">${isCpb ? 'Số Phiếu chi / Đợt chi' : 'Số ĐN thanh toán'}</label>
                <input type="text" class="form-control" name="payment_no" value="${String(nextIdx).padStart(2, '0')}" placeholder="Vd: 01 hoặc PC-01" required>
              </div>
              <div class="form-group">
                <label class="form-label" id="lbl-payment-date">${isCpb ? 'Ngày chi tiền' : 'Ngày thanh toán'}</label>
                <input type="date" class="form-control" name="payment_date" value="${new Date().toISOString().slice(0, 10)}" required>
              </div>
              <div class="form-group">
                <label class="form-label">Tỷ giá thời điểm TT</label>
                <input type="number" step="any" min="0" class="form-control" id="pay-exchange-rate" name="exchange_rate" value="${defaultPayRate}" placeholder="Vd: 1 hoặc 25450.5" style="font-weight: 600;">
              </div>
            </div>

            <div class="form-group">
              <label class="form-label" id="lbl-item-name">${isCpb ? 'Nội dung khoản chi' : 'Diễn giải nội dung đợt thanh toán'}</label>
              <input type="text" class="form-control" name="item_name" placeholder="${isCpb ? 'Vd: Chi tiếp khách bàn giao hồ sơ, Chi tiền nước văn phòng...' : 'Vd: Tạm ứng đợt 1 / Nghiệm thu giai đoạn 2'}" required>
            </div>

            <div class="form-grid-2">
              <div class="form-group" id="grp-actual-vol">
                <label class="form-label">Khối lượng hoàn thành</label>
                <input type="text" inputmode="decimal" class="form-control currency-input" id="pay-actual" name="actual_volume" value="0">
              </div>
              <div class="form-group" id="grp-accepted-vol">
                <label class="form-label">Khối lượng chấp nhận TT</label>
                <input type="text" inputmode="decimal" class="form-control currency-input" id="pay-accepted" name="accepted_vol" value="0">
              </div>
              <div class="form-group">
                <label class="form-label" id="lbl-request-amount">${isCpb ? 'Số tiền đề nghị chi' : 'Đề nghị thanh toán'}</label>
                <input type="text" inputmode="decimal" class="form-control currency-input" id="pay-requested" name="request_amount" value="0" required>
              </div>
              <div class="form-group">
                <label class="form-label" id="lbl-paid-amount">${isCpb ? 'Số tiền thực tế đã chi' : 'Đã thanh toán'}</label>
                <input type="text" inputmode="decimal" class="form-control currency-input" id="pay-paid" name="paid_amount" value="0" required>
              </div>
            </div>
            <div class="form-group">
              <label class="form-label" id="lbl-invoice-ref">${isCpb ? 'Số Chứng từ / Phiếu chi / Hóa đơn' : 'Số Hóa đơn VAT / Tham chiếu'}</label>
              <input type="text" class="form-control" name="invoice_ref" placeholder="Vd: PC-001 hoặc HD-1234">
            </div>

            <div id="pay-vnd-preview" style="background: #f0f9ff; border: 1px solid #bae6fd; border-radius: var(--radius-sm); padding: 8px 12px; margin-bottom: 12px; font-size: 0.8rem; color: #0369a1; display: ${defaultPayRate !== 1 ? 'flex' : 'none'}; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px;">
              <span><i class="fa-solid fa-coins"></i> Quy đổi VNĐ (× Tỷ giá <strong id="preview-rate-val">${defaultPayRate}</strong>):</span>
              <span>Thực thanh toán: <strong id="preview-paid-vnd" style="font-size: 0.88rem; color: #0f172a;">0 ₫</strong></span>
            </div>

            <div style="font-size: 0.75rem; color: #64748b; margin-bottom: 10px;">
              <i class="fa-solid fa-circle-info"></i> Cho phép nhập <strong>số âm (-)</strong> để ghi nhận dòng tiền trả về / điều chỉnh giảm, và tỷ giá <strong>số thập phân</strong> (vd: 25450.5).
            </div>

            <div class="form-group">
              <label class="form-label">Ghi chú diễn giải</label>
              <textarea class="form-control" name="note" rows="2" placeholder="Ghi chú người nhận tiền, số UNC hoặc mục đích chi..."></textarea>
            </div>

            <div style="display: flex; justify-content: flex-end; gap: 10px; margin-top: 14px;">
              <button type="submit" id="btn-submit-payment" class="button button-primary button-sm" style="${isCpb ? 'background: #d97706; border-color: #b45309;' : ''}; font-weight: 600; padding: 6px 16px;">
                ${isCpb ? '<i class="fa-solid fa-receipt"></i> Ghi sổ Chi phí' : '<i class="fa-solid fa-floppy-disk"></i> Ghi sổ Thanh toán'}
              </button>
            </div>
          </form>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    this.setupCurrencyInputListeners(modal);

    const closeSubModal = () => modal.remove();
    modal.querySelectorAll('.btn-close-submodal').forEach((b) => b.addEventListener('click', closeSubModal));

    // Bấm ra ngoài vùng modal-container thì đóng
    this.bindModalOutsideClick(modal, closeSubModal);

    // Cập nhật realtime preview quy đổi VNĐ
    const rateInput = modal.querySelector('#pay-exchange-rate');
    const paidInput = modal.querySelector('#pay-paid');
    const vndPreviewBox = modal.querySelector('#pay-vnd-preview');
    const previewRateVal = modal.querySelector('#preview-rate-val');
    const previewPaidVnd = modal.querySelector('#preview-paid-vnd');

    const updatePayVndPreview = () => {
      const rate = parseFloat(rateInput?.value) || 1;
      const paid = this.parseNumberFromDots(paidInput?.value || '0');
      if (vndPreviewBox) {
        vndPreviewBox.style.display = rate !== 1 ? 'flex' : 'none';
      }
      if (previewRateVal) previewRateVal.textContent = rate;
      if (previewPaidVnd) {
        const vnd = Math.round(paid * rate);
        previewPaidVnd.textContent = this.formatCurrency(vnd);
        previewPaidVnd.style.color = vnd < 0 ? 'var(--danger)' : '#0f172a';
      }
    };
    rateInput?.addEventListener('input', updatePayVndPreview);
    paidInput?.addEventListener('input', updatePayVndPreview);

    // Lắng nghe thay đổi dropdown Hợp đồng
    const contractSelect = modal.querySelector('#payment-select-contract');
    contractSelect?.addEventListener('change', (e) => {
      const selectedId = e.target.value;
      const foundContract = this.contracts.find((c) => c.id === selectedId);
      if (foundContract) {
        const isCurrentCpb = foundContract.is_cpb || foundContract.contract_type === 'CPB' || (foundContract.id && foundContract.id.startsWith('B-CPB-'));
        const titleEl = modal.querySelector('#payment-modal-title');
        const submitBtn = modal.querySelector('#btn-submit-payment');
        const actualGrp = modal.querySelector('#grp-actual-vol');
        const acceptedGrp = modal.querySelector('#grp-accepted-vol');
        
        if (titleEl) {
          titleEl.style.color = isCurrentCpb ? '#92400e' : 'inherit';
          titleEl.innerHTML = isCurrentCpb
            ? `<i class="fa-solid fa-receipt" style="color: #d97706;"></i> Nhập đợt Chi phí cho ${foundContract.scope_of_work || foundContract.contract_no}`
            : `Nhập đợt Giải ngân cho ${foundContract.contract_no}`;
        }
        if (submitBtn) {
          submitBtn.style.background = isCurrentCpb ? '#d97706' : '';
          submitBtn.style.borderColor = isCurrentCpb ? '#b45309' : '';
          submitBtn.innerHTML = isCurrentCpb ? '<i class="fa-solid fa-receipt"></i> Ghi sổ Chi phí' : '<i class="fa-solid fa-floppy-disk"></i> Ghi sổ Thanh toán';
        }
        if (rateInput) {
          rateInput.value = Number(foundContract.exchange_rate) || 1;
          updatePayVndPreview();
        }
      }
    });

    modal.querySelector('#form-payment').addEventListener('submit', async (e) => {
      e.preventDefault();
      const formData = new FormData(e.target);
      const chosenContractId = formData.get('contract_id') || targetContract.id;
      const actualContract = this.contracts.find((c) => c.id === chosenContractId) || targetContract;

      const exRate = parseFloat(formData.get('exchange_rate'));
      const validRate = !isNaN(exRate) && exRate > 0 ? exRate : 1.0;
      const reqAmt = this.parseNumberFromDots(formData.get('request_amount'));
      const paidAmt = this.parseNumberFromDots(formData.get('paid_amount'));

      const paymentData = {
        id: ledgerId,
        is_header: false, // Dòng giao dịch thực tế
        project_id: actualContract.project_id || this.currentProjectId,
        contract_id: actualContract.id,
        parent_id: actualContract.parent_id || actualContract.id,
        payment_no: formData.get('payment_no'),
        item_index: nextIdx,
        item_name: formData.get('item_name'),
        payment_ref: formData.get('item_name'),
        exchange_rate: validRate,
        payment_date: formData.get('payment_date'),
        actual_volume: this.parseNumberFromDots(formData.get('actual_volume')),
        accepted_vol: this.parseNumberFromDots(formData.get('accepted_vol')),
        request_amount: reqAmt,
        paid_amount: paidAmt,
        remaining: reqAmt - paidAmt,
        invoice_ref: formData.get('invoice_ref'),
        note: formData.get('note'),
      };

      await db.put('payments', paymentData);
      await this.loadData();
      closeSubModal();
      this.selectedDisburseContractId = actualContract.id;
      this.render();
      this.renderDisbursementsTab();
      await this.syncToLocalFile();
      this.refreshContractDetailIfOpen(actualContract.id, () => {
        const tabIpcBtn = document.querySelector('#contract-detail-modal [data-target="m-tab-ipc"]');
        tabIpcBtn?.click();
      });
      this.showToast(isActualCpb ? 'Đã ghi sổ thành công đợt Chi phí Ban!' : 'Đã ghi sổ thành công đợt Giải ngân!', 'success');
    });
  }

  // ==========================================
  // FORM CHỈNH SỬA ĐỢT GIẢI NGÂN (SỬA ĐN) & ĐỢT CHI CPB
  // ==========================================
  escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  openEditPaymentModal(payment, targetContract) {
    const existingEditModal = document.getElementById('edit-payment-modal');
    if (existingEditModal) existingEditModal.remove();
    const isCpb = targetContract.is_cpb || targetContract.contract_type === 'CPB' || (targetContract.id && targetContract.id.startsWith('B-CPB-'));
    const currentPayRate = this.getPaymentRate(payment);
    const initialPaidVnd = Math.round((Number(payment.paid_amount) || 0) * currentPayRate);
    const activeContracts = (this.contracts || []).filter((c) => !this.isContractOrAncestorCanceled(c));
    const groupAContracts = activeContracts.filter((c) => c.group === 'A' && !(c.is_cpb || c.contract_type === 'CPB' || String(c.id || '').startsWith('B-CPB-')));
    const groupBContracts = activeContracts.filter((c) => c.group !== 'A' && !(c.is_cpb || c.contract_type === 'CPB' || String(c.id || '').startsWith('B-CPB-')));
    const cpbContracts = activeContracts.filter((c) => c.is_cpb || c.contract_type === 'CPB' || String(c.id || '').startsWith('B-CPB-'));
    const formatOpt = (c) => {
      const partner = c.group === 'A' ? (c.company_a || c.company_b || '') : (c.company_b || c.company_a || '');
      const label = `${c.contract_no || c.id}${partner ? ` — ${partner}` : ''}`;
      return `<option value="${c.id}" ${c.id === targetContract.id ? 'selected' : ''}>${this.escapeHtml(label.slice(0, 88))}</option>`;
    };
    const hasTargetInActive = activeContracts.some((c) => c.id === targetContract.id);

    const modal = document.createElement('div');
    modal.id = 'edit-payment-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 700px;">
        <div class="modal-header">
          <h3 style="font-size: 1.05rem; font-weight: 700; color: ${isCpb ? '#92400e' : 'inherit'};">
            <i class="fa-solid fa-pen-to-square" style="color: ${isCpb ? '#d97706' : 'var(--primary)'};"></i>
            ${isCpb ? `Chỉnh sửa Đợt Chi phí: ${this.formatDnNo(payment.payment_no)}` : `Chỉnh sửa Đợt Giải ngân: ${this.formatDnNo(payment.payment_no)}`}
          </h3>
          <button class="button button-outline btn-close-submodal" style="padding: 4px 8px;"><i class="fa-solid fa-xmark"></i></button>
        </div>
        <div class="modal-body">
          <form id="form-edit-payment">
            <div class="form-group" style="background: #f8fafc; border: 1px solid var(--border-color); border-radius: var(--radius-sm); padding: 10px 12px; margin-bottom: 12px;">
              <label class="form-label" style="display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 6px;">
                <span><i class="fa-solid fa-right-left" style="color: var(--primary);"></i> Thuộc Hợp đồng / Phụ lục</span>
                <span style="font-size: 0.72rem; font-weight: 500; color: var(--text-muted);">Chọn HĐ khác để chuyển ĐN sang</span>
              </label>
              <select class="form-control" name="contract_id" id="edit-pay-contract-id" style="font-weight: 600;">
                ${!hasTargetInActive ? `<option value="${targetContract.id}" selected>[Hiện tại] ${this.escapeHtml(targetContract.contract_no || targetContract.id)}</option>` : ''}
                ${groupAContracts.length ? `<optgroup label="Hợp đồng Thu (Nhóm A)">${groupAContracts.map(formatOpt).join('')}</optgroup>` : ''}
                ${groupBContracts.length ? `<optgroup label="Hợp đồng Chi (Nhóm B)">${groupBContracts.map(formatOpt).join('')}</optgroup>` : ''}
                ${cpbContracts.length ? `<optgroup label="Chi phí ban (CPB)">${cpbContracts.map(formatOpt).join('')}</optgroup>` : ''}
              </select>
              <div id="edit-pay-move-notice" style="display: none; margin-top: 6px; font-size: 0.75rem; color: #b45309; font-weight: 600;">
                <i class="fa-solid fa-triangle-exclamation"></i> ĐN này sẽ được chuyển khỏi <strong>${this.escapeHtml(targetContract.contract_no || targetContract.id)}</strong> và tự động cập nhật lại Payment Ledger CPMS Plus.
              </div>
            </div>

            <div class="form-grid-3">
              <div class="form-group">
                <label class="form-label">${isCpb ? 'Số Phiếu chi / Đợt chi' : 'Số ĐN thanh toán'} <span style="color: var(--danger);">*</span></label>
                <input type="text" class="form-control" name="payment_no" value="${payment.payment_no || ''}" placeholder="Vd: 01 hoặc PC-01" required>
              </div>
              <div class="form-group">
                <label class="form-label">${isCpb ? 'Ngày chi tiền' : 'Ngày thanh toán'}</label>
                <input type="date" class="form-control" name="payment_date" value="${this.formatDateForInput(payment.payment_date)}" required>
              </div>
              <div class="form-group">
                <label class="form-label">Tỷ giá thời điểm TT</label>
                <input type="number" step="any" min="0" class="form-control" id="edit-pay-exchange-rate" name="exchange_rate" value="${currentPayRate}" placeholder="Vd: 1 hoặc 25450.5" style="font-weight: 600;">
              </div>
            </div>

            <div class="form-group">
              <label class="form-label">${isCpb ? 'Nội dung khoản chi' : 'Diễn giải nội dung đợt thanh toán'}</label>
              <input type="text" class="form-control" name="item_name" value="${payment.item_name || ''}" placeholder="${isCpb ? 'Vd: Chi tiếp khách, chi văn phòng...' : 'Vd: Tạm ứng đợt 1 / Nghiệm thu giai đoạn 2'}" required>
            </div>

            <div class="form-grid-2">
              <div class="form-group">
                <label class="form-label">Khối lượng hoàn thành</label>
                <input type="text" inputmode="decimal" class="form-control currency-input" id="edit-pay-actual" name="actual_volume" value="${this.formatNumberWithDots(payment.actual_volume || 0)}">
              </div>
              <div class="form-group">
                <label class="form-label">Khối lượng chấp nhận TT</label>
                <input type="text" inputmode="decimal" class="form-control currency-input" id="edit-pay-accepted" name="accepted_vol" value="${this.formatNumberWithDots(payment.accepted_vol || 0)}">
              </div>
              <div class="form-group">
                <label class="form-label">${isCpb ? 'Số tiền đề nghị chi' : 'Đề nghị thanh toán'}</label>
                <input type="text" inputmode="decimal" class="form-control currency-input" id="edit-pay-requested" name="request_amount" value="${this.formatNumberWithDots(payment.request_amount || 0)}" required>
              </div>
              <div class="form-group">
                <label class="form-label">${isCpb ? 'Số tiền thực tế đã chi' : 'Đã thanh toán'}</label>
                <input type="text" inputmode="decimal" class="form-control currency-input" id="edit-pay-paid" name="paid_amount" value="${this.formatNumberWithDots(payment.paid_amount || 0)}" required>
              </div>
            </div>
            <div class="form-group">
              <label class="form-label">${isCpb ? 'Số Chứng từ / Phiếu chi / Hóa đơn' : 'Số Hóa đơn VAT / Tham chiếu'}</label>
              <input type="text" class="form-control" name="invoice_ref" value="${payment.invoice_ref || ''}" placeholder="Vd: PC-001 hoặc HD-1234">
            </div>

            <div id="edit-pay-vnd-preview" style="background: #f0f9ff; border: 1px solid #bae6fd; border-radius: var(--radius-sm); padding: 8px 12px; margin-bottom: 12px; font-size: 0.8rem; color: #0369a1; display: ${currentPayRate !== 1 ? 'flex' : 'none'}; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px;">
              <span><i class="fa-solid fa-coins"></i> Quy đổi VNĐ (× Tỷ giá <strong id="edit-preview-rate-val">${currentPayRate}</strong>):</span>
              <span>Thực thanh toán: <strong id="edit-preview-paid-vnd" style="font-size: 0.88rem; color: ${initialPaidVnd < 0 ? 'var(--danger)' : '#0f172a'};">${this.formatCurrency(initialPaidVnd)}</strong></span>
            </div>

            <div style="font-size: 0.75rem; color: #64748b; margin-bottom: 10px;">
              <i class="fa-solid fa-circle-info"></i> Cho phép nhập <strong>số âm (-)</strong> để ghi nhận dòng tiền trả về / điều chỉnh giảm, và tỷ giá <strong>số thập phân</strong> (vd: 25450.5).
            </div>

            <div class="form-group">
              <label class="form-label">Ghi chú diễn giải</label>
              <textarea class="form-control" name="note" rows="2" placeholder="Ghi chú người nhận tiền, số UNC...">${payment.note || ''}</textarea>
            </div>

            <div style="display: flex; justify-content: space-between; align-items: center; margin-top: 16px; border-top: 1px solid var(--border-color); padding-top: 14px;">
              <button type="button" class="button button-sm btn-delete-payment-in-modal" style="background: #fef2f2; color: #dc2626; border: 1px solid #fecaca; font-weight: 600; padding: 6px 12px;" title="Xóa đợt thanh toán này khỏi hệ thống">
                <i class="fa-solid fa-trash-can"></i> Xóa đợt này
              </button>
              <button type="submit" class="button button-primary button-sm" style="${isCpb ? 'background: #d97706; border-color: #b45309;' : ''}; font-weight: 600; padding: 6px 16px;">
                <i class="fa-solid fa-floppy-disk"></i> Lưu thay đổi
              </button>
            </div>
          </form>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    this.setupCurrencyInputListeners(modal);

    const closeSubModal = () => modal.remove();
    modal.querySelectorAll('.btn-close-submodal').forEach((b) => b.addEventListener('click', closeSubModal));

    // Bấm ra ngoài vùng modal-container thì đóng
    this.bindModalOutsideClick(modal, closeSubModal);

    // Nút xóa đợt thanh toán ngay trong modal chỉnh sửa
    modal.querySelector('.btn-delete-payment-in-modal')?.addEventListener('click', () => {
      const dnLabel = this.formatDnNo(payment.payment_no || '');
      const amtLabel = this.formatCurrency(payment.paid_amount || payment.request_amount);
      this.showConfirmDialog({
        title: 'Xác nhận xóa đợt thanh toán?',
        message: `Bạn có chắc chắn muốn xóa đợt thanh toán <strong>"${payment.item_name || dnLabel}"</strong> (${amtLabel}) không?`,
        subMessage: 'Sau khi xóa, dữ liệu sẽ được loại bỏ khỏi sổ theo dõi và tự động đồng bộ ngay lập tức.',
        confirmText: 'Xóa vĩnh viễn',
        cancelText: 'Hủy bỏ',
        confirmType: 'danger',
        onConfirm: async () => {
          await this.deletePaymentSafe(payment.id);
          await this.loadData();
          closeSubModal();
          this.render();
          this.renderDisbursementsTab();
          await this.syncToLocalFile();
          this.refreshContractDetailIfOpen(targetContract.id, () => {
            const tabIpcBtn = document.querySelector('#contract-detail-modal [data-target="m-tab-ipc"]');
            tabIpcBtn?.click();
          });
          this.showToast(`Đã xóa thành công đợt thanh toán ${dnLabel}!`, 'success');
        },
      });
    });

    const editRateInput = modal.querySelector('#edit-pay-exchange-rate');
    const editPaidInput = modal.querySelector('#edit-pay-paid');
    const editVndBox = modal.querySelector('#edit-pay-vnd-preview');
    const editPreviewRate = modal.querySelector('#edit-preview-rate-val');
    const editPreviewPaidVnd = modal.querySelector('#edit-preview-paid-vnd');

    const updateEditVndPreview = () => {
      const rate = parseFloat(editRateInput?.value) || 1;
      const paid = this.parseNumberFromDots(editPaidInput?.value || '0');
      if (editVndBox) editVndBox.style.display = rate !== 1 ? 'flex' : 'none';
      if (editPreviewRate) editPreviewRate.textContent = rate;
      if (editPreviewPaidVnd) {
        const vnd = Math.round(paid * rate);
        editPreviewPaidVnd.textContent = this.formatCurrency(vnd);
        editPreviewPaidVnd.style.color = vnd < 0 ? 'var(--danger)' : '#0f172a';
      }
    };
    editRateInput?.addEventListener('input', updateEditVndPreview);
    editPaidInput?.addEventListener('input', updateEditVndPreview);

    const editContractSelect = modal.querySelector('#edit-pay-contract-id');
    const editMoveNotice = modal.querySelector('#edit-pay-move-notice');
    editContractSelect?.addEventListener('change', () => {
      if (editMoveNotice) {
        editMoveNotice.style.display = editContractSelect.value !== targetContract.id ? 'block' : 'none';
      }
    });

    modal.querySelector('#form-edit-payment').addEventListener('submit', async (e) => {
      e.preventDefault();
      const formData = new FormData(e.target);
      const chosenContractId = formData.get('contract_id') || targetContract.id;
      const destContract = (this.contracts || []).find((c) => c.id === chosenContractId) || targetContract;
      const isMovedContract = destContract.id !== targetContract.id;

      const exRate = parseFloat(formData.get('exchange_rate'));
      const validRate = !isNaN(exRate) && exRate > 0 ? exRate : 1.0;
      const reqAmt = this.parseNumberFromDots(formData.get('request_amount'));
      const paidAmt = this.parseNumberFromDots(formData.get('paid_amount'));

      payment.is_header = false;
      payment.project_id = destContract.project_id || payment.project_id || this.currentProjectId;
      payment.contract_id = destContract.id;
      payment.parent_id = destContract.parent_id || destContract.id;
      payment.contract_no = destContract.contract_no || destContract.id;
      payment.contract_val = destContract.contract_val || 0;
      payment.payment_no = formData.get('payment_no');
      payment.payment_date = formData.get('payment_date');
      payment.item_name = formData.get('item_name');
      payment.payment_ref = formData.get('item_name');
      payment.exchange_rate = validRate;
      payment.actual_volume = this.parseNumberFromDots(formData.get('actual_volume'));
      payment.accepted_vol = this.parseNumberFromDots(formData.get('accepted_vol'));
      payment.request_amount = reqAmt;
      payment.paid_amount = paidAmt;
      payment.remaining = reqAmt - paidAmt;
      payment.invoice_ref = formData.get('invoice_ref');
      payment.note = formData.get('note');

      if (isMovedContract) {
        // Đảm bảo hợp đồng đích có dòng Header chuẩn trong PAYMENT_LEDGER trước khi ghi
        const destHasHeader = (this.payments || []).some(
          (p) => p.contract_id === destContract.id && (p.is_header || !p.id || String(p.id).startsWith('HDR-'))
        );
        if (!destHasHeader) {
          await db.put('payments', {
            id: `HDR-${destContract.id}`,
            is_header: true,
            project_id: destContract.project_id || this.currentProjectId,
            parent_id: destContract.parent_id || (destContract.group === 'A' ? 'GROUP-A' : 'GROUP-B'),
            contract_id: destContract.id,
            contract_no: destContract.contract_no || destContract.id,
            item_name: destContract.scope_of_work || destContract.contract_no || destContract.id,
            exchange_rate: destContract.exchange_rate || 1.0,
            estimated_val: destContract.estimated_val || 0,
            contract_val: destContract.contract_val || 0,
            actual_volume: 0,
            accepted_vol: 0,
            request_amount: 0,
            paid_amount: 0,
            remaining: 0,
          });
        }

        // Gán item_index cuối cùng tạm thời cho dòng vừa chuyển
        const destExistingPays = this.getRealPayments(destContract.id).filter((p) => p.id !== payment.id);
        payment.item_index = destExistingPays.length + 1;
      }

      await db.put('payments', payment);

      if (isMovedContract) {
        // Đánh lại item_index tuần tự 1..N cho cả HĐ cũ & HĐ mới để Data_Ledger CPMS Plus luôn khớp
        const allProjPays = (await db.getAll('payments')).filter(
          (p) => !p.is_header && p.id && !String(p.id).startsWith('HDR-') && (!p.project_id || p.project_id === payment.project_id)
        );
        for (const cid of [targetContract.id, destContract.id]) {
          const rows = allProjPays
            .filter((p) => p.contract_id === cid)
            .sort((a, b) => {
              const idxDiff = (Number(a.item_index) || 0) - (Number(b.item_index) || 0);
              if (idxDiff !== 0) return idxDiff;
              return String(a.payment_date || '').localeCompare(String(b.payment_date || ''));
            });
          for (let i = 0; i < rows.length; i++) {
            if (rows[i].item_index !== i + 1) {
              rows[i].item_index = i + 1;
              await db.put('payments', rows[i]);
            }
          }
        }
        this.selectedDisburseContractId = destContract.id;
      }

      await this.loadData();
      closeSubModal();
      this.render();
      this.renderDisbursementsTab();
      await this.syncToLocalFile();
      this.refreshContractDetailIfOpen(destContract.id, () => {
        const tabIpcBtn = document.querySelector('#contract-detail-modal [data-target="m-tab-ipc"]');
        tabIpcBtn?.click();
      });
      this.showToast(
        isMovedContract
          ? `Đã chuyển ${this.formatDnNo(payment.payment_no)} sang HĐ ${destContract.contract_no || destContract.id} và đồng bộ Data Ledger!`
          : `Đã cập nhật thành công đợt Giải ngân ${this.formatDnNo(payment.payment_no)}!`,
        'success'
      );
    });
  }

  // ==========================================
  // XUẤT BÁO CÁO THEO MẪU CPMS
  // ==========================================
  exportContractReport(contract, isMain = true) {
    const stats = this.calculateTotals(contract);
    const directChildren = this.getDirectChildren(contract.id);
    const realPayments = this.getRealPayments(contract.id);
    const docs = this.getDocuments(contract.id);

    const prj = this.projects.find((p) => p.id === (contract.project_id || this.currentProjectId));
    const prjName = prj ? (prj.name || prj.id) : (contract.project_id || this.currentProjectId);

    let csvContent = '\uFEFF';
    csvContent += `BÁO CÁO QUẢN LÝ ${isMain ? 'HỢP ĐỒNG' : 'PHỤ LỤC'} & GIẢI NGÂN (CPMS)\r\n`;
    csvContent += `Dự án: ${prjName}\r\n`;
    csvContent += `Số hiệu: ${contract.contract_no} - ${contract.scope_of_work}\r\n`;
    csvContent += `Giá trị ký kết: ${stats.totalSigned}\r\n`;
    csvContent += `Tổng thực thanh toán: ${stats.totalPaid} | Công nợ còn lại: ${stats.remaining}\r\n\r\n`;

    if (directChildren.length > 0) {
      csvContent += `--- DANH SÁCH PHỤ LỤC TRỰC THUỘC ---\r\n`;
      csvContent += `Mã PL,Số hiệu PL,Nội dung công việc,Giá trị ký kết,Ngày ký,Trạng thái\r\n`;
      directChildren.forEach((a) => {
        csvContent += `"${a.id}","${a.contract_no}","${(a.scope_of_work || '').replace(/"/g, '""')}",${a.contract_val},"${this.formatDate(a.signing_date)}","${a.status}"\r\n`;
      });
      csvContent += `\r\n`;
    }

    csvContent += `--- BẢNG KÊ CÁC ĐỢT GIẢI NGÂN (ĐỀ NGHỊ THANH TOÁN - ĐN) ---\r\n`;
    csvContent += `ĐN,Nội dung thanh toán,Ngày thanh toán,Giá trị nghiệm thu,Đề nghị thanh toán,Thực trả,Chênh lệch,Hóa đơn VAT,Ghi chú\r\n`;
    realPayments.forEach((p) => {
      const pAcc = this.getPaymentVnd(p, 'accepted_vol');
      const pReq = this.getPaymentVnd(p, 'request_amount');
      const pPaid = this.getPaymentVnd(p, 'paid_amount');
      const pRem = pReq - pPaid;
      csvContent += `"${this.formatDnNo(p.payment_no || p.item_index)}","${(this.getPaymentContent(p) || '').replace(/"/g, '""')}","${this.formatDate(p.payment_date)}",${pAcc},${pReq},${pPaid},${pRem},"${p.invoice_ref || ''}","${(p.note || '').replace(/"/g, '""')}"\r\n`;
    });
    csvContent += `\r\n`;

    csvContent += `--- DANH MỤC HỒ SƠ TÀI LIỆU (DOCUMENT TRACKER) ---\r\n`;
    csvContent += `Mã hồ sơ,Số công văn,Phân loại,Tiêu đề,Ngày nhận,Tình trạng\r\n`;
    docs.forEach((d) => {
      csvContent += `"${d.id}","${d.doc_no || ''}","${d.category || ''}","${(d.title || '').replace(/"/g, '""')}","${this.formatDate(d.received_date)}","${d.status || ''}"\r\n`;
    });

    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `BaoCao_CPMS_${contract.id}_${new Date().toISOString().slice(0, 10)}.csv`;
    link.click();
    URL.revokeObjectURL(url);

    const msg = document.getElementById('export-msg');
    if (msg) {
      msg.textContent = 'Đã xuất file báo cáo thành công!';
      setTimeout(() => (msg.textContent = ''), 3000);
    }
  }

  // ==========================================
  // HỆ THỐNG DIALOG & THÔNG BÁO TÙY CHỈNH (CUSTOM CONFIRM & TOAST)
  // ==========================================
  bindModalOutsideClick(modal, closeFn) {
    if (!modal || typeof closeFn !== 'function') return;
    modal.addEventListener('click', (e) => {
      if (e.target === modal) {
        closeFn();
      }
    });
  }

  showConfirmDialog({
    title = 'Xác nhận hành động',
    message = 'Bạn có chắc chắn muốn thực hiện hành động này không?',
    subMessage = '',
    confirmText = 'Xác nhận',
    cancelText = 'Hủy bỏ',
    confirmType = 'danger',
    onConfirm = null,
  }) {
    const isDanger = confirmType === 'danger';
    const modal = document.createElement('div');
    modal.className = 'modal-overlay custom-confirm-overlay';
    modal.style.zIndex = '999999';
    modal.innerHTML = `
      <div class="modal-container custom-confirm-container" style="max-width: 440px; border-radius: 14px; box-shadow: 0 20px 25px -5px rgba(0,0,0,0.2), 0 10px 10px -5px rgba(0,0,0,0.1); overflow: hidden; background: #ffffff;">
        <div style="padding: 24px 24px 18px; text-align: center;">
          <div style="width: 52px; height: 52px; border-radius: 50%; background: ${isDanger ? '#fee2e2' : '#e0f2fe'}; color: ${isDanger ? '#dc2626' : '#0284c7'}; display: inline-flex; align-items: center; justify-content: center; font-size: 1.5rem; margin-bottom: 14px;">
            <i class="fa-solid ${isDanger ? 'fa-triangle-exclamation' : 'fa-circle-question'}"></i>
          </div>
          <h4 style="margin: 0 0 8px; font-size: 1.1rem; font-weight: 800; color: #1e293b;">${title}</h4>
          <p style="margin: 0; font-size: 0.88rem; color: #475569; line-height: 1.5;">${message}</p>
          ${subMessage ? `<div style="margin-top: 10px; font-size: 0.78rem; color: #94a3b8; line-height: 1.4;">${subMessage}</div>` : ''}
        </div>
        <div style="padding: 14px 24px; background: #f8fafc; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end; gap: 10px;">
          <button type="button" class="button button-outline button-sm btn-confirm-cancel" style="padding: 6px 14px;">${cancelText}</button>
          <button type="button" class="button button-sm btn-confirm-ok" style="${isDanger ? 'background: #dc2626; color: #fff; border-color: #b91c1c;' : 'background: var(--primary); color: #fff;'}; font-weight: 600; padding: 6px 16px;">
            ${confirmText}
          </button>
        </div>
      </div>
    `;

    document.body.appendChild(modal);

    const closeModal = () => modal.remove();

    // Click ra ngoài modal-container thì đóng
    modal.addEventListener('click', (e) => {
      if (e.target === modal) closeModal();
    });

    modal.querySelector('.btn-confirm-cancel')?.addEventListener('click', closeModal);

    modal.querySelector('.btn-confirm-ok')?.addEventListener('click', async () => {
      closeModal();
      if (typeof onConfirm === 'function') {
        await onConfirm();
      }
    });
  }

  /**
   * Hiển thị hộp thoại xác nhận đồng bộ giao diện MAIO và trả về Promise<boolean>
   */
  confirmAsync(optionsOrMessage) {
    const opts =
      typeof optionsOrMessage === 'string'
        ? { message: optionsOrMessage, confirmType: 'primary' }
        : optionsOrMessage || {};
    const {
      title = 'Xác nhận thao tác',
      message = 'Bạn có chắc chắn muốn thực hiện thao tác này không?',
      subMessage = '',
      confirmText = 'Xác nhận',
      cancelText = 'Hủy bỏ',
      confirmType = 'primary',
    } = opts;

    return new Promise((resolve) => {
      const isDanger = confirmType === 'danger';
      const formattedMsg = String(message).replace(/\n/g, '<br>');
      const modal = document.createElement('div');
      modal.className = 'modal-overlay custom-confirm-overlay';
      modal.style.zIndex = '999999';
      modal.innerHTML = `
        <div class="modal-container custom-confirm-container" style="max-width: 440px; border-radius: 14px; box-shadow: 0 20px 25px -5px rgba(0,0,0,0.2), 0 10px 10px -5px rgba(0,0,0,0.1); overflow: hidden; background: #ffffff;">
          <div style="padding: 24px 24px 18px; text-align: center;">
            <div style="width: 52px; height: 52px; border-radius: 50%; background: ${isDanger ? '#fee2e2' : '#e0f2fe'}; color: ${isDanger ? '#dc2626' : '#0284c7'}; display: inline-flex; align-items: center; justify-content: center; font-size: 1.5rem; margin-bottom: 14px;">
              <i class="fa-solid ${isDanger ? 'fa-triangle-exclamation' : 'fa-circle-question'}"></i>
            </div>
            <h4 style="margin: 0 0 8px; font-size: 1.1rem; font-weight: 800; color: #1e293b;">${title}</h4>
            <p style="margin: 0; font-size: 0.88rem; color: #475569; line-height: 1.5;">${formattedMsg}</p>
            ${subMessage ? `<div style="margin-top: 10px; font-size: 0.78rem; color: #94a3b8; line-height: 1.4;">${subMessage}</div>` : ''}
          </div>
          <div style="padding: 14px 24px; background: #f8fafc; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end; gap: 10px;">
            <button type="button" class="button button-outline button-sm btn-confirm-cancel" style="padding: 6px 14px;">${cancelText}</button>
            <button type="button" class="button button-sm btn-confirm-ok" style="${isDanger ? 'background: #dc2626; color: #fff; border-color: #b91c1c;' : 'background: var(--primary); color: #fff;'}; font-weight: 600; padding: 6px 16px;">
              ${confirmText}
            </button>
          </div>
        </div>
      `;

      document.body.appendChild(modal);
      let settled = false;
      const finish = (val) => {
        if (settled) return;
        settled = true;
        document.removeEventListener('keydown', onKey);
        modal.remove();
        resolve(val);
      };
      const onKey = (e) => {
        if (e.key === 'Escape') finish(false);
      };
      document.addEventListener('keydown', onKey);
      modal.addEventListener('click', (e) => {
        if (e.target === modal) finish(false);
      });
      modal.querySelector('.btn-confirm-cancel')?.addEventListener('click', () => finish(false));
      modal.querySelector('.btn-confirm-ok')?.addEventListener('click', () => finish(true));
    });
  }

  /**
   * Hiển thị hộp thoại thông báo đồng bộ giao diện MAIO (thay thế window.alert mặc định)
   */
  alertAsync(optionsOrMessage) {
    const opts =
      typeof optionsOrMessage === 'string'
        ? { message: optionsOrMessage }
        : optionsOrMessage || {};

    const rawMsg = String(opts.message ?? '');
    const lower = rawMsg.toLowerCase();

    let autoType = 'info';
    if (lower.includes('lỗi') || lower.includes('không thể') || lower.includes('chưa thể') || lower.includes('cảnh báo')) {
      autoType = 'danger';
    } else if (lower.includes('thành công') || lower.includes('đã sao chép') || lower.includes('đã xóa') || lower.includes('đã lưu') || lower.includes('đã tạo') || lower.includes('đã cập nhật') || lower.includes('đã nạp') || lower.includes('đã xuất') || lower.includes('đã đồng bộ')) {
      autoType = 'success';
    } else if (lower.includes('chưa ') || lower.includes('vui lòng') || lower.includes('lưu ý')) {
      autoType = 'warning';
    }

    const type = opts.type || autoType;
    const defaultTitle =
      type === 'danger' ? 'Thông báo lỗi' : type === 'success' ? 'Thành công' : type === 'warning' ? 'Lưu ý' : 'Thông báo';
    const title = opts.title || defaultTitle;
    const okText = opts.okText || 'Đã hiểu';

    const iconMap = {
      danger: { bg: '#fee2e2', color: '#dc2626', icon: 'fa-circle-exclamation' },
      success: { bg: '#dcfce7', color: '#16a34a', icon: 'fa-circle-check' },
      warning: { bg: '#fef3c7', color: '#d97706', icon: 'fa-triangle-exclamation' },
      info: { bg: '#e0f2fe', color: '#0284c7', icon: 'fa-circle-info' },
    };
    const palette = iconMap[type] || iconMap.info;

    return new Promise((resolve) => {
      const formattedMsg = rawMsg
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/\n/g, '<br>');

      const modal = document.createElement('div');
      modal.className = 'modal-overlay custom-confirm-overlay';
      modal.style.zIndex = '999999';
      modal.innerHTML = `
        <div class="modal-container custom-confirm-container" style="max-width: 440px; border-radius: 14px; box-shadow: 0 20px 25px -5px rgba(0,0,0,0.2), 0 10px 10px -5px rgba(0,0,0,0.1); overflow: hidden; background: #ffffff;">
          <div style="padding: 24px 24px 18px; text-align: center;">
            <div style="width: 52px; height: 52px; border-radius: 50%; background: ${palette.bg}; color: ${palette.color}; display: inline-flex; align-items: center; justify-content: center; font-size: 1.5rem; margin-bottom: 14px;">
              <i class="fa-solid ${palette.icon}"></i>
            </div>
            <h4 style="margin: 0 0 8px; font-size: 1.1rem; font-weight: 800; color: #1e293b;">${title}</h4>
            <p style="margin: 0; font-size: 0.88rem; color: #475569; line-height: 1.5; word-break: break-word;">${formattedMsg}</p>
          </div>
          <div style="padding: 12px 24px; background: #f8fafc; border-top: 1px solid var(--border-color); display: flex; justify-content: center;">
            <button type="button" class="button button-primary button-sm btn-alert-ok" style="min-width: 110px; font-weight: 600; padding: 7px 20px;">
              ${okText}
            </button>
          </div>
        </div>
      `;

      document.body.appendChild(modal);
      let settled = false;
      const finish = () => {
        if (settled) return;
        settled = true;
        document.removeEventListener('keydown', onKey);
        modal.remove();
        resolve(true);
      };
      const onKey = (e) => {
        if (e.key === 'Escape' || e.key === 'Enter') finish();
      };
      document.addEventListener('keydown', onKey);
      modal.addEventListener('click', (e) => {
        if (e.target === modal) finish();
      });
      modal.querySelector('.btn-alert-ok')?.addEventListener('click', finish);
      modal.querySelector('.btn-alert-ok')?.focus();
    });
  }

  showToast(message, type = 'info') {
    let container = document.getElementById('maio-toast-container');
    if (!container) {
      container = document.createElement('div');
      container.id = 'maio-toast-container';
      container.style.cssText = 'position: fixed; bottom: 24px; right: 24px; z-index: 999999; display: flex; flex-direction: column; gap: 8px; pointer-events: none;';
      document.body.appendChild(container);
    }

    const toast = document.createElement('div');
    toast.className = `maio-toast maio-toast-${type}`;
    const bg = type === 'success' ? '#059669' : (type === 'danger' ? '#dc2626' : '#2563eb');
    const icon = type === 'success' ? 'fa-circle-check' : (type === 'danger' ? 'fa-circle-exclamation' : 'fa-circle-info');
    toast.style.cssText = `background: ${bg}; color: #ffffff; padding: 10px 16px; border-radius: 8px; font-size: 0.85rem; font-weight: 600; box-shadow: 0 10px 15px -3px rgba(0,0,0,0.15); display: flex; align-items: center; gap: 8px; pointer-events: auto; animation: toastSlideIn 0.2s ease-out;`;
    toast.innerHTML = `<i class="fa-solid ${icon}"></i> <span>${message}</span>`;
    container.appendChild(toast);

    setTimeout(() => {
      toast.style.opacity = '0';
      toast.style.transform = 'translateY(8px)';
      toast.style.transition = 'all 0.25s ease';
      setTimeout(() => toast.remove(), 260);
    }, 3000);
  }

  // Lọc các đợt thanh toán thực tế của Tab Giải ngân theo các bộ lọc đang kích hoạt
  getFilteredDisbursePayments() {
    const realPayments = this.payments.filter((p) => !p.is_header);
    const searchTerm = (this.disburseContractSearchTerm || '').trim().toLowerCase();
    const dnOnly = Boolean(this.disburseSearchDnOnly);
    const yearFilter = this.disburseFilterYear || '';
    const monthFilter = this.disburseFilterMonth || '';
    const dateFrom = this.disburseFilterDateFrom || '';
    const dateTo = this.disburseFilterDateTo || '';

    const hasDateFilter = Boolean(yearFilter || monthFilter || dateFrom || dateTo);
    const hasDnFilter = Boolean(dnOnly && searchTerm);

    const fromDateObj = dateFrom ? this.parsePaymentDateObj(dateFrom) : null;
    const toDateObj = dateTo ? this.parsePaymentDateObj(dateTo) : null;
    if (fromDateObj) fromDateObj.setHours(0, 0, 0, 0);
    if (toDateObj) toDateObj.setHours(23, 59, 59, 999);

    return realPayments.filter((p) => {
      if (hasDateFilter) {
        const pd = this.parsePaymentDateObj(p.payment_date);
        if (!pd) return false;
        if (yearFilter && pd.getFullYear() !== Number(yearFilter)) return false;
        if (monthFilter && pd.getMonth() + 1 !== Number(monthFilter)) return false;
        if (fromDateObj && pd.getTime() < fromDateObj.getTime()) return false;
        if (toDateObj && pd.getTime() > toDateObj.getTime()) return false;
      }
      if (hasDnFilter) {
        if (!this.matchesDnSearch(p, searchTerm)) return false;
      }
      return true;
    });
  }

  // Render bảng chi tiết các đợt giải ngân (DN / IPC) của Hợp đồng đang chọn (không render lại bảng danh sách HĐ)
  renderDisburseDetailTable(contractId = this.selectedDisburseContractId) {
    const detailContainer = document.getElementById('disburse-detail-container');
    if (!detailContainer) return;

    if (contractId) {
      this.selectedDisburseContractId = contractId;
    }

    const selectedContract = this.contracts.find((c) => c.id === this.selectedDisburseContractId);
    if (!selectedContract) {
      detailContainer.innerHTML = `
        <div style="text-align: center; padding: 40px 20px; color: var(--text-muted);">
          <i class="fa-solid fa-arrow-pointer" style="font-size: 2rem; color: #cbd5e1; margin-bottom: 8px;"></i>
          <p style="margin: 0;">Vui lòng chọn một hợp đồng ở bảng trên để xem chi tiết các đợt giải ngân (DN / IPC).</p>
        </div>
      `;
      return;
    }

    const filteredRealPayments = this.getFilteredDisbursePayments();
    const hasAnyFilter = Boolean(
      this.disburseFilterYear ||
      this.disburseFilterMonth ||
      this.disburseFilterDateFrom ||
      this.disburseFilterDateTo ||
      this.disburseContractSearchTerm ||
      (this.disburseCategoryFilter && this.disburseCategoryFilter !== 'ALL')
    );

    const isSelectedCpb = selectedContract.is_cpb || selectedContract.contract_type === 'CPB' || (selectedContract.id && selectedContract.id.startsWith('B-CPB-'));
    const selectedFamilyIds = this.getAllDescendantIds(selectedContract.id);
    const isSelectedCanceled = this.isContractOrAncestorCanceled(selectedContract);
    const selectedTargetIds = isSelectedCanceled
      ? selectedFamilyIds
      : selectedFamilyIds.filter((fid) => {
          const fc = this.contracts.find((x) => x.id === fid);
          return !fc || !this.isContractOrAncestorCanceled(fc);
        });

    // Lấy các đợt thanh toán của hợp đồng / phụ lục đang chọn (khớp theo bộ lọc hiện tại)
    const contractPayments = filteredRealPayments.filter((p) => selectedTargetIds.includes(p.contract_id));

    // Sắp xếp các đợt giải ngân theo ngày thanh toán hoặc item_index
    contractPayments.sort((a, b) => {
      const dateA = this.parsePaymentDateObj(a.payment_date)?.getTime() || 0;
      const dateB = this.parsePaymentDateObj(b.payment_date)?.getTime() || 0;
      return dateA - dateB;
    });

    // Tính tổng kết Total của hợp đồng này (đã quy đổi VNĐ theo tỷ giá thời điểm thanh toán)
    let dnTotalActual = 0;
    let dnTotalAccepted = 0;
    let dnTotalRequested = 0;
    let dnTotalPaid = 0;
    contractPayments.forEach((p) => {
      dnTotalActual += this.getPaymentVnd(p, 'actual_volume');
      dnTotalAccepted += this.getPaymentVnd(p, 'accepted_vol');
      dnTotalRequested += this.getPaymentVnd(p, 'request_amount');
      dnTotalPaid += this.getPaymentVnd(p, 'paid_amount');
    });
    const dnTotalRemaining = dnTotalRequested - dnTotalPaid;

    const MIN_DETAIL_ROWS = 5;
    let detailRowsHtml = '';
    if (contractPayments.length === 0) {
      detailRowsHtml += `
        <tr class="disburse-empty-row">
          <td style="text-align: center; color: #94a3b8; font-size: 0.74rem;">-</td>
          <td style="text-align: center; color: #94a3b8; font-size: 0.76rem;">-</td>
          <td style="color: #94a3b8; font-style: italic; font-size: 0.78rem; padding: 3px 6px !important;">
            ${hasAnyFilter ? 'Không có đợt thanh toán nào khớp với bộ lọc' : '(Hợp đồng chưa phát sinh đợt thanh toán nào)'}
          </td>
          <td style="text-align: right; color: #cbd5e1;">-</td>
          <td style="text-align: right; color: #cbd5e1;">-</td>
          <td style="text-align: right; color: #cbd5e1;">-</td>
          <td style="text-align: right; color: #cbd5e1;">-</td>
          <td style="text-align: right; color: #cbd5e1;">-</td>
        </tr>
      `;
      for (let r = 1; r < MIN_DETAIL_ROWS; r++) {
        detailRowsHtml += `
          <tr class="disburse-empty-row">
            <td style="text-align: center; color: #cbd5e1; font-size: 0.74rem;">-</td>
            <td style="text-align: center; color: #cbd5e1; font-size: 0.76rem;">-</td>
            <td>&nbsp;</td>
            <td style="text-align: right; color: #cbd5e1;">-</td>
            <td style="text-align: right; color: #cbd5e1;">-</td>
            <td style="text-align: right; color: #cbd5e1;">-</td>
            <td style="text-align: right; color: #cbd5e1;">-</td>
            <td style="text-align: right; color: #cbd5e1;">-</td>
          </tr>
        `;
      }
    } else {
      contractPayments.forEach((p, idx) => {
        const pRate = this.getPaymentRate(p);
        const pActRaw = Number(p.actual_volume) || 0;
        const pAccRaw = Number(p.accepted_vol) || 0;
        const pReqRaw = Number(p.request_amount) || 0;
        const pPaidRaw = Number(p.paid_amount) || 0;
        const pActVnd = Math.round(pActRaw * pRate);
        const pAccVnd = Math.round(pAccRaw * pRate);
        const pReqVnd = Math.round(pReqRaw * pRate);
        const pPaidVnd = Math.round(pPaidRaw * pRate);
        const pRemVnd = pReqVnd - pPaidVnd;
        const rawNo = String(p.payment_no || (idx + 1)).trim();
        const cleanNo = rawNo.replace(/^ĐN[-_\s]*/i, '').replace(/^DN[-_\s]*/i, '') || String(idx + 1);

        const tooltipParts = [];
        if (p.invoice_ref && String(p.invoice_ref).trim()) {
          tooltipParts.push(`Chứng từ / HĐ: ${String(p.invoice_ref).trim()}`);
        }
        if (p.note && String(p.note).trim()) {
          tooltipParts.push(`Ghi chú: ${String(p.note).trim()}`);
        }
        const hasNoteInfo = tooltipParts.length > 0;
        const safeTooltipAttr = tooltipParts
          .join('\n')
          .replace(/&/g, '&amp;')
          .replace(/"/g, '&quot;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;');
        const safeItemName = this.getPaymentContent(p)
          .replace(/&/g, '&amp;')
          .replace(/"/g, '&quot;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;');

        detailRowsHtml += `
          <tr class="disburse-dn-row${hasNoteInfo ? ' has-dn-note' : ''}" data-pay-id="${p.id}" data-dn-note="${safeTooltipAttr}" title="Bấm để xem & chỉnh sửa đợt thanh toán này${hasNoteInfo ? '\n' + safeTooltipAttr : ''}">
            <td style="font-weight: 700; white-space: nowrap; text-align: center;">
              <span style="background: #e0f2fe; color: #0369a1; padding: 2px 7px; border-radius: 4px; font-size: 0.74rem;">
                ${cleanNo}
              </span>
            </td>
            <td style="white-space: nowrap; font-size: 0.76rem; color: #475569; text-align: center;">
              ${this.formatDate(p.payment_date)}
            </td>
            <td style="overflow: hidden; text-overflow: ellipsis; white-space: nowrap;" title="${safeItemName}">
              <span style="font-weight: 600; color: #1e293b; font-size: 0.78rem;">${safeItemName}</span>${hasNoteInfo ? ' <i class="fa-regular fa-comment-dots" style="color: #6366f1; margin-left: 3px; font-size: 0.72rem;" title="Rê chuột để xem chứng từ / ghi chú"></i>' : ''}${pRate !== 1 ? ` <span style="font-size: 0.68rem; color: #64748b; font-weight: normal;">(TG: ${pRate})</span>` : ''}
            </td>
            <td style="text-align: right; white-space: nowrap;">
              ${this.formatMoneyPlain(pActVnd)}
            </td>
            <td style="text-align: right; white-space: nowrap;">
              ${this.formatMoneyPlain(pAccVnd)}
            </td>
            <td style="text-align: right; white-space: nowrap; font-weight: 600;">
              ${this.formatMoneyPlain(pReqVnd)}
            </td>
            <td style="text-align: right; white-space: nowrap; font-weight: 700; color: ${pPaidVnd < 0 ? 'var(--danger)' : (this.disburseGroup === 'A' ? 'var(--success)' : '#0891b2')};">
              ${this.formatMoneyPlain(pPaidVnd)}
            </td>
            <td style="text-align: right; white-space: nowrap; color: ${pRemVnd > 0 ? 'var(--danger)' : '#64748b'};">
              ${this.formatMoneyPlain(pRemVnd)}
            </td>
          </tr>
        `;
      });

      // Nếu số dòng thanh toán thực tế ít hơn 5 dòng, render thêm các dòng placeholder để cố định đủ 5 dòng
      if (contractPayments.length < MIN_DETAIL_ROWS) {
        for (let r = contractPayments.length; r < MIN_DETAIL_ROWS; r++) {
          detailRowsHtml += `
            <tr class="disburse-empty-row">
              <td style="text-align: center; color: #cbd5e1; font-size: 0.74rem;">-</td>
              <td style="text-align: center; color: #cbd5e1; font-size: 0.76rem;">-</td>
              <td>&nbsp;</td>
              <td style="text-align: right; color: #cbd5e1;">-</td>
              <td style="text-align: right; color: #cbd5e1;">-</td>
              <td style="text-align: right; color: #cbd5e1;">-</td>
              <td style="text-align: right; color: #cbd5e1;">-</td>
              <td style="text-align: right; color: #cbd5e1;">-</td>
            </tr>
          `;
        }
      }
    }

    const partnerLabel = this.disburseGroup === 'A' ? (selectedContract.company_a || 'Chủ đầu tư') : (selectedContract.company_b || 'Ban QLDA / Thầu phụ');
    const partnerRole = this.disburseGroup === 'A' ? 'Bên A' : 'Bên B';
    const selStats = this.calculateTotals(selectedContract);
    const selRate = Number(selectedContract.exchange_rate) || 1.0;
    const selValVnd = selStats.totalSigned;

    detailContainer.innerHTML = `
      <div class="disburse-detail-header">
        <div style="width: 100%; overflow: hidden;">
          <div style="display: flex; align-items: center; gap: 8px; flex-wrap: nowrap; overflow: hidden;">
            <span class="badge ${this.disburseGroup === 'A' ? 'badge-primary' : 'badge-warning'}" style="font-size: 0.73rem; padding: 1.5px 6px; flex-shrink: 0;">
              <i class="fa-solid ${this.disburseGroup === 'A' ? 'fa-arrow-down-long' : 'fa-arrow-up-long'}"></i> 
              ${this.disburseGroup === 'A' ? 'BẢNG THEO DÕI THU TIỀN (NHÓM A)' : 'BẢNG THEO DÕI CHI TIỀN (NHÓM B)'}
            </span>
            <strong style="font-size: 0.88rem; color: #1e293b; white-space: nowrap; flex-shrink: 0;">
              ${selectedContract.contract_no || selectedContract.id}
            </strong>
            <span style="color: var(--text-muted); font-size: 0.77rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; min-width: 0;" title="${String(selectedContract.scope_of_work || 'Hợp đồng thực hiện dự án').replace(/"/g, '&quot;')}">— ${selectedContract.scope_of_work || 'Hợp đồng thực hiện dự án'}</span>
          </div>
          <div style="font-size: 0.74rem; color: var(--text-muted); margin-top: 2px; display: flex; gap: 12px; flex-wrap: nowrap; overflow: hidden; text-overflow: ellipsis;">
            <span style="white-space: nowrap; flex-shrink: 0;"><i class="fa-solid fa-building"></i> ${partnerRole}: <strong>${partnerLabel}</strong></span>
            <span style="white-space: nowrap; flex-shrink: 0;"><i class="fa-solid fa-file-contract"></i> Giá trị HĐ: <strong>${this.formatMoneyPlain(selValVnd)}</strong>${selRate !== 1 ? ` <small style="font-weight: normal; color: #64748b;">(${this.formatNumberWithDots(selectedContract.contract_val)} nguyên tệ × TG ${selRate})</small>` : ''}</span>
            <span style="white-space: nowrap; flex-shrink: 0;"><i class="fa-solid fa-circle-check" style="color: var(--success);"></i> Đã ${this.disburseGroup === 'A' ? 'thu' : 'thanh toán'}: <strong style="color: ${this.disburseGroup === 'A' ? 'var(--success)' : '#0891b2'};">${this.formatMoneyPlain(dnTotalPaid)}</strong></span>
            <span style="white-space: nowrap; flex-shrink: 0;"><i class="fa-solid fa-clock-rotate-left"></i> Còn lại: <strong style="color: ${dnTotalRemaining > 0 ? 'var(--danger)' : '#64748b'};">${this.formatMoneyPlain(dnTotalRemaining)}</strong></span>
          </div>
        </div>
      </div>

      <div class="disburse-scroll-container disburse-scroll-detail-5">
        <table class="disburse-compact-table disburse-summary-table disburse-detail-table" style="min-width: 1040px; width: 100%;">
          <thead>
            <tr style="background: #f8fafc;">
              <th style="width: 60px; min-width: 60px; padding: 4px 4px !important; text-align: center !important;">Đợt TT</th>
              <th style="width: 85px; min-width: 85px; padding: 4px 4px !important; text-align: center !important; white-space: nowrap;">Ngày TT</th>
              <th style="width: 170px; max-width: 210px; min-width: 120px; padding: 4px 6px !important; text-align: center !important;">Nội dung thanh toán</th>
              <th style="width: 135px; min-width: 130px; padding: 4px 6px !important; text-align: center !important; white-space: nowrap;">KL hoàn thành</th>
              <th style="width: 135px; min-width: 130px; padding: 4px 6px !important; text-align: center !important; white-space: nowrap;">KL chấp nhận TT</th>
              <th style="width: 135px; min-width: 130px; padding: 4px 6px !important; text-align: center !important; white-space: nowrap;">Đề nghị TT</th>
              <th style="width: 135px; min-width: 130px; padding: 4px 6px !important; text-align: center !important; white-space: nowrap;">Đã ${this.disburseGroup === 'A' ? 'thu' : 'thanh toán'}</th>
              <th style="width: 125px; min-width: 120px; padding: 4px 6px !important; text-align: center !important; white-space: nowrap;">Còn lại</th>
            </tr>
          </thead>
          <tbody>
            ${detailRowsHtml}
          </tbody>
          <tfoot>
            <tr style="background: #f8fafc; font-weight: 700;">
              <td colspan="3" style="padding: 4px 6px; color: #1e293b; text-align: left; font-size: 0.77rem;">
                TỔNG CỘNG (${contractPayments.length} đợt ${this.disburseGroup === 'A' ? 'thu' : 'chi'})
              </td>
              <td style="text-align: right; padding: 4px 6px; font-size: 0.77rem;">${this.formatMoneyPlain(dnTotalActual)}</td>
              <td style="text-align: right; padding: 4px 6px; font-size: 0.77rem;">${this.formatMoneyPlain(dnTotalAccepted)}</td>
              <td style="text-align: right; padding: 4px 6px; font-size: 0.77rem;">${this.formatMoneyPlain(dnTotalRequested)}</td>
              <td style="text-align: right; padding: 4px 6px; font-size: 0.77rem; color: ${this.disburseGroup === 'A' ? 'var(--success)' : '#0891b2'};">${this.formatMoneyPlain(dnTotalPaid)}</td>
              <td style="text-align: right; padding: 4px 6px; font-size: 0.77rem; color: ${dnTotalRemaining > 0 ? 'var(--danger)' : '#64748b'};">${this.formatMoneyPlain(dnTotalRemaining)}</td>
            </tr>
          </tfoot>
        </table>
      </div>
    `;

    // Tooltip nổi tức thì khi rê chuột vào dòng ĐN có chứng từ / ghi chú
    let noteTooltip = document.getElementById('maio-dn-note-tooltip');
    if (!noteTooltip) {
      noteTooltip = document.createElement('div');
      noteTooltip.id = 'maio-dn-note-tooltip';
      noteTooltip.style.cssText = 'position: fixed; z-index: 99999; max-width: 420px; background: #1e293b; color: #f8fafc; padding: 8px 12px; border-radius: 6px; font-size: 0.78rem; line-height: 1.45; box-shadow: 0 10px 25px rgba(15, 23, 42, 0.25); pointer-events: none; display: none; white-space: pre-wrap; word-break: break-word;';
      document.body.appendChild(noteTooltip);
    }
    detailContainer.querySelectorAll('.disburse-dn-row.has-dn-note').forEach((row) => {
      row.addEventListener('mouseenter', (e) => {
        const text = row.getAttribute('data-dn-note');
        if (!text) return;
        noteTooltip.textContent = text;
        noteTooltip.style.display = 'block';
        const x = Math.min(window.innerWidth - noteTooltip.offsetWidth - 16, e.clientX + 14);
        const y = Math.min(window.innerHeight - noteTooltip.offsetHeight - 16, e.clientY + 14);
        noteTooltip.style.left = `${Math.max(12, x)}px`;
        noteTooltip.style.top = `${Math.max(12, y)}px`;
      });
      row.addEventListener('mousemove', (e) => {
        if (noteTooltip.style.display !== 'block') return;
        const x = Math.min(window.innerWidth - noteTooltip.offsetWidth - 16, e.clientX + 14);
        const y = Math.min(window.innerHeight - noteTooltip.offsetHeight - 16, e.clientY + 14);
        noteTooltip.style.left = `${Math.max(12, x)}px`;
        noteTooltip.style.top = `${Math.max(12, y)}px`;
      });
      row.addEventListener('mouseleave', () => {
        noteTooltip.style.display = 'none';
      });
    });

    // Bấm hoặc nhấp đúp vào bất kỳ dòng đợt thanh toán nào để mở modal chỉnh sửa (kèm chuyển hợp đồng & xóa)
    detailContainer.querySelectorAll('.disburse-dn-row').forEach((row) => {
      row.style.cursor = 'pointer';
      const openRowEdit = () => {
        const payId = row.getAttribute('data-pay-id');
        const pay = this.payments.find((p) => p.id === payId);
        if (pay) {
          const c = this.contracts.find((item) => item.id === pay.contract_id) || selectedContract;
          this.openEditPaymentModal(pay, c);
        }
      };
      row.addEventListener('click', openRowEdit);
      row.addEventListener('dblclick', openRowEdit);
    });
  }

  // ==========================================
  // SỔ THEO DÕI GIẢI NGÂN TOÀN DỰ ÁN (DISBURSEMENTS TAB & FINANCIAL SUMMARY)
  // ==========================================
  renderDisbursementsTab() {
    this.updateEmptyStateUI('disbursements');
    if (!this.isProjectReady()) return;

    const summaryContainer = document.getElementById('disburse-summary-container');
    const contractsTableContainer = document.getElementById('disburse-contracts-table-container');
    const detailContainer = document.getElementById('disburse-detail-container');
    if (!summaryContainer || !contractsTableContainer || !detailContainer) return;

    const curPrj = this.projects.find((p) => p.id === this.currentProjectId) || {};
    const prjName = curPrj.name || curPrj.id || 'Dự án';

    // 1. TÍNH TOÁN BỘ LỌC & BẢNG TỔNG HỢP SUMMARY (FINANCIAL SUMMARY)
    const realPayments = this.payments.filter((p) => !p.is_header);

    // Populate dropdown Năm thanh toán tự động từ dữ liệu thực tế
    const yearSelect = document.getElementById('disburse-filter-year');
    if (yearSelect) {
      const yearsSet = new Set();
      realPayments.forEach((p) => {
        const d = this.parsePaymentDateObj(p.payment_date);
        if (d) yearsSet.add(d.getFullYear());
      });
      const sortedYears = Array.from(yearsSet).sort((a, b) => b - a);
      const curYearVal = this.disburseFilterYear || '';
      yearSelect.innerHTML = `<option value="">Tất cả năm</option>` + sortedYears.map((y) => `<option value="${y}">${y}</option>`).join('');
      yearSelect.value = sortedYears.includes(Number(curYearVal)) ? String(curYearVal) : '';
      if (yearSelect.value !== curYearVal) this.disburseFilterYear = yearSelect.value;
    }

    const catFilter = this.disburseCategoryFilter || 'ALL';
    const repAFilter = this.disburseRepAFilter || 'ALL';
    const searchTerm = (this.disburseContractSearchTerm || '').trim().toLowerCase();
    const dnOnly = Boolean(this.disburseSearchDnOnly);
    const yearFilter = this.disburseFilterYear || '';
    const monthFilter = this.disburseFilterMonth || '';
    const dateFrom = this.disburseFilterDateFrom || '';
    const dateTo = this.disburseFilterDateTo || '';

    const hasDateFilter = Boolean(yearFilter || monthFilter || dateFrom || dateTo);
    const hasDnFilter = Boolean(dnOnly && searchTerm);
    const hasContractTextFilter = Boolean(!dnOnly && searchTerm);
    const hasCatFilter = catFilter !== 'ALL';
    const hasRepAFilter = repAFilter !== 'ALL';
    const hasAnyFilter = hasDateFilter || hasDnFilter || hasContractTextFilter || hasCatFilter || hasRepAFilter;

    // Luôn hiển thị nút Reset; làm nổi bật màu đỏ nhẹ khi đang có bộ lọc hoạt động
    const resetFiltersBtn = document.getElementById('btn-reset-disburse-filters');
    if (resetFiltersBtn) {
      resetFiltersBtn.classList.remove('hidden');
      resetFiltersBtn.style.color = hasAnyFilter ? 'var(--danger)' : '';
      resetFiltersBtn.style.borderColor = hasAnyFilter ? '#fca5a5' : '';
      resetFiltersBtn.style.background = hasAnyFilter ? '#fef2f2' : '';
    }

    // Lọc các đợt thanh toán theo Ngày / Tháng / Năm và Checkbox ĐN
    const filteredRealPayments = this.getFilteredDisbursePayments();

    // Helper kiểm tra 1 hợp đồng có thỏa mãn bộ lọc Loại HĐ / Tìm kiếm / ĐN / Ngày không
    const matchedPaymentContractIds = new Set(filteredRealPayments.map((p) => p.contract_id));
    const matchesContractFilters = (c) => {
      if (hasCatFilter) {
        const effCat = this.getEffectiveCategory(c);
        if (catFilter === 'OTHER') {
          if (effCat) return false;
        } else if (effCat.toLowerCase() !== catFilter.toLowerCase()) {
          return false;
        }
      }
      if (hasRepAFilter) {
        const effRep = this.getEffectiveRepA(c);
        if (repAFilter === '__EMPTY__') {
          if (effRep) return false;
        } else if (effRep.toLowerCase() !== repAFilter.toLowerCase()) {
          return false;
        }
      }
      if (hasContractTextFilter) {
        const cNo = String(c.contract_no || c.id || '').toLowerCase();
        const cDisplay = String(c.display_no || '').toLowerCase();
        const cScope = String(c.scope_of_work || '').toLowerCase();
        const cPartA = String(c.company_a || '').toLowerCase();
        const cPartB = String(c.company_b || '').toLowerCase();
        if (!(cNo.includes(searchTerm) || cDisplay.includes(searchTerm) || cScope.includes(searchTerm) || cPartA.includes(searchTerm) || cPartB.includes(searchTerm))) {
          return false;
        }
      }
      if (hasDnFilter || hasDateFilter) {
        const famIds = this.getAllDescendantIds(c.id);
        const hasMatchPay = famIds.some((fid) => matchedPaymentContractIds.has(fid));
        if (!hasMatchPay) return false;
      }
      return true;
    };

    // Hàm tính tổng hợp 1 nhóm (A hoặc B) theo bộ lọc hiện tại (loại trừ hoàn toàn hợp đồng Cancel)
    const calcGroupSummary = (groupCode) => {
      const groupActiveContracts = this.contracts.filter((c) => c.group === groupCode && !this.isContractOrAncestorCanceled(c));
      const matchedContracts = hasAnyFilter
        ? groupActiveContracts.filter((c) => matchesContractFilters(c))
        : groupActiveContracts;

      // Tập ID hợp đồng khớp (tránh cộng trùng cha-con khi tính Giá trị HĐ)
      const matchedIds = new Set(matchedContracts.map((c) => c.id));
      const topMatched = matchedContracts.filter((c) => !c.parent_id || !matchedIds.has(c.parent_id));

      const summary = {
        contractVal: 0,
        actualVol: 0,
        acceptedVol: 0,
        requestedAmt: 0,
        paidAmt: 0,
        remaining: 0,
      };
      topMatched.forEach((c) => {
        const st = this.calculateTotals(c);
        summary.contractVal += st.totalSigned;
      });

      // Tập ID dùng để gom thanh toán (bao gồm toàn bộ con cháu không Cancel của topMatched)
      const payScopeIds = new Set();
      topMatched.forEach((c) => {
        this.getAllDescendantIds(c.id).forEach((fid) => {
          const fc = this.contracts.find((x) => x.id === fid);
          if (!fc || !this.isContractOrAncestorCanceled(fc)) {
            payScopeIds.add(fid);
          }
        });
      });

      filteredRealPayments.forEach((p) => {
        if (payScopeIds.has(p.contract_id)) {
          summary.actualVol += this.getPaymentVnd(p, 'actual_volume');
          summary.acceptedVol += this.getPaymentVnd(p, 'accepted_vol');
          summary.requestedAmt += this.getPaymentVnd(p, 'request_amount');
          summary.paidAmt += this.getPaymentVnd(p, 'paid_amount');
        }
      });
      summary.remaining = summary.requestedAmt - summary.paidAmt;
      return summary;
    };

    const summaryA = calcGroupSummary('A');
    const summaryB = calcGroupSummary('B');

    // Cân đối dòng tiền A - B
    const balance = summaryA.paidAmt - summaryB.paidAmt;

    // 1.1 RENDER BẢNG SUMMARY CHUẨN CPMS PLUS (Bỏ đơn vị đ, tổng hợp theo bộ lọc)
    summaryContainer.innerHTML = `
      <div class="disburse-summary-header">
        <div style="font-weight: 800; font-size: 0.9rem; color: #1e293b; display: flex; align-items: center; gap: 8px;">
          <i class="fa-solid fa-chart-pie" style="color: var(--primary);"></i>
          <span>BẢNG TỔNG HỢP TÀI CHÍNH & GIẢI NGÂN</span>
          ${hasAnyFilter ? `<span class="badge badge-primary" style="font-size: 0.72rem; padding: 2px 7px;"><i class="fa-solid fa-filter"></i> Đang lọc</span>` : ''}
        </div>
        <span style="font-size: 0.76rem; color: var(--text-muted); font-weight: 500;">Đơn vị: VNĐ</span>
      </div>
      <div style="overflow-x: auto;">
        <table class="disburse-summary-table">
          <thead>
            <tr>
              <th style="width: 110px; text-align: center;">Phân nhóm</th>
              <th style="text-align: center;">Giá trị hợp đồng</th>
              <th style="text-align: center;">Khối lượng hoàn thành</th>
              <th style="text-align: center;">Khối lượng chấp nhận TT</th>
              <th style="text-align: center;">Đề nghị thanh toán</th>
              <th style="text-align: center;">Đã thanh toán</th>
              <th style="text-align: center;">Còn lại</th>
            </tr>
          </thead>
          <tbody>
            <tr style="background: #f8fafc; font-weight: 600;">
              <td style="text-align: center;">
                <span class="badge badge-primary" style="font-size: 0.76rem; padding: 3px 8px; display: inline-flex; align-items: center; gap: 5px;"><i class="fa-solid fa-landmark"></i> Nhóm A</span>
              </td>
              <td style="text-align: right; font-weight: 700; color: var(--primary);">${this.formatMoneyPlain(summaryA.contractVal)}</td>
              <td style="text-align: right;">${this.formatMoneyPlain(summaryA.actualVol)}</td>
              <td style="text-align: right;">${this.formatMoneyPlain(summaryA.acceptedVol)}</td>
              <td style="text-align: right;">${this.formatMoneyPlain(summaryA.requestedAmt)}</td>
              <td style="text-align: right; font-weight: 700; color: var(--success);">${this.formatMoneyPlain(summaryA.paidAmt)}</td>
              <td style="text-align: right; color: ${summaryA.remaining > 0 ? 'var(--danger)' : '#64748b'};">${this.formatMoneyPlain(summaryA.remaining)}</td>
            </tr>

            <tr style="background: #ffffff; font-weight: 600;">
              <td style="text-align: center;">
                <span class="badge badge-warning" style="font-size: 0.76rem; padding: 3px 8px; display: inline-flex; align-items: center; gap: 5px;"><i class="fa-solid fa-handshake"></i> Nhóm B</span>
              </td>
              <td style="text-align: right; font-weight: 700; color: #4f46e5;">${this.formatMoneyPlain(summaryB.contractVal)}</td>
              <td style="text-align: right;">${this.formatMoneyPlain(summaryB.actualVol)}</td>
              <td style="text-align: right;">${this.formatMoneyPlain(summaryB.acceptedVol)}</td>
              <td style="text-align: right;">${this.formatMoneyPlain(summaryB.requestedAmt)}</td>
              <td style="text-align: right; font-weight: 700; color: #0891b2;">${this.formatMoneyPlain(summaryB.paidAmt)}</td>
              <td style="text-align: right; color: ${summaryB.remaining > 0 ? 'var(--danger)' : '#64748b'};">${this.formatMoneyPlain(summaryB.remaining)}</td>
            </tr>

            <tr style="background: #f0fdf4; border-top: 2px solid #86efac; font-weight: 700;">
              <td colspan="5" style="color: #166534; font-size: 0.85rem;">
                <i class="fa-solid fa-scale-balanced" style="color: #16a34a; margin-right: 6px;"></i> A - B
              </td>
              <td style="text-align: right; font-size: 0.92rem; color: ${balance >= 0 ? 'var(--success)' : 'var(--danger)'};">
                ${balance >= 0 ? '+' : ''}${this.formatMoneyPlain(balance)}
              </td>
              <td></td>
            </tr>
          </tbody>
        </table>
      </div>
    `;

    // 2. CẬP NHẬT THANH TOOLBAR & TAB BUTTONS
    const groupBtns = document.querySelectorAll('.disburse-group-btn');
    groupBtns.forEach((btn) => {
      const g = btn.getAttribute('data-disburse-group');
      if (g === this.disburseGroup) {
        btn.classList.add('active');
      } else {
        btn.classList.remove('active');
      }
    });

    const btnDisburseAddCpb = document.getElementById('btn-disburse-add-cpb');
    if (btnDisburseAddCpb) {
      if (this.disburseGroup === 'B') {
        btnDisburseAddCpb.classList.remove('hidden');
      } else {
        btnDisburseAddCpb.classList.add('hidden');
      }
    }

    // Cập nhật dropdown bộ lọc Loại hợp đồng cho Tab Giải ngân
    this.updateDisburseCategoryFilterUI();

    // 3. LẤY DANH SÁCH HỢP ĐỒNG THUỘC NHÓM ĐANG CHỌN (KÈM CPB TRONG NHÓM B)
    const curGroupContracts = this.contracts.filter((c) => c.group === this.disburseGroup);
    
    // Lọc theo Loại hợp đồng, Từ khóa, Checkbox ĐN và Ngày/Tháng/Năm
    const filteredContracts = curGroupContracts.filter((c) => matchesContractFilters(c));

    // 3.1 XÂY DỰNG DANH SÁCH CÓ THỨ BẬC CÂY & ĐÁNH SỐ THỨ TỰ (STT) RIÊNG CHO PHỤ LỤC CỦA TỪNG HĐ
    const isCpbFn = (c) => Boolean(c.is_cpb || c.contract_type === 'CPB' || (c.id && String(c.id).startsWith('B-CPB-')));

    const sortByDate = (a, b) => {
      const isA = isCpbFn(a);
      const isB = isCpbFn(b);
      if (isA !== isB) return isA ? 1 : -1;

      const dateA = this.parsePaymentDateObj(a.signing_date || a.created_at);
      const dateB = this.parsePaymentDateObj(b.signing_date || b.created_at);
      const timeA = dateA ? dateA.getTime() : 0;
      const timeB = dateB ? dateB.getTime() : 0;

      if (timeA && timeB) {
        if (timeA !== timeB) return timeA - timeB;
      } else if (timeA && !timeB) {
        return -1;
      } else if (!timeA && timeB) {
        return 1;
      }

      const codeA = String(a.display_no || a.id || '').trim();
      const codeB = String(b.display_no || b.id || '').trim();
      return codeA.localeCompare(codeB, 'vi', { numeric: true, sensitivity: 'base' });
    };

    // Phân loại HĐ chính (root), phụ lục mồ côi (khi filter chỉ khớp con mà không khớp cha) và CPB
    const filteredIdSet = new Set(filteredContracts.map((c) => c.id));
    const rootContracts = [];
    const orphanAppendices = [];
    const cpbList = [];

    filteredContracts.forEach((c) => {
      if (isCpbFn(c)) {
        cpbList.push(c);
      } else if (!c.parent_id) {
        rootContracts.push(c);
      } else {
        if (!filteredIdSet.has(c.parent_id)) {
          orphanAppendices.push(c);
        }
      }
    });

    rootContracts.sort(sortByDate);
    cpbList.sort(sortByDate);
    orphanAppendices.sort(sortByDate);

    // Xây dựng danh sách hiển thị có cấu trúc thứ bậc cây và gán STT (HĐ: 1, 2, ... 11; PL: 11.1, 11.2; HĐ tiếp: 12)
    const displayContracts = [];
    const sttMap = new Map();

    const appendSubTree = (parentId, parentStt) => {
      const children = filteredContracts.filter((c) => c.parent_id === parentId);
      children.sort(sortByDate);
      children.forEach((child, chIdx) => {
        const childStt = `${parentStt}.${chIdx + 1}`;
        sttMap.set(child.id, childStt);
        displayContracts.push(child);
        appendSubTree(child.id, childStt);
      });
    };

    rootContracts.forEach((root, rIdx) => {
      const rootStt = String(rIdx + 1);
      sttMap.set(root.id, rootStt);
      displayContracts.push(root);
      appendSubTree(root.id, rootStt);
    });

    // Các phụ lục mồ côi (khi tìm kiếm chỉ khớp phụ lục, cha bị ẩn)
    orphanAppendices.forEach((orph, oIdx) => {
      if (!displayContracts.some((x) => x.id === orph.id)) {
        const parentContract = this.contracts.find((x) => x.id === orph.parent_id);
        const parentDisplay = parentContract ? (parentContract.contract_no || parentContract.display_no || 'PL') : 'PL';
        const orphStt = `${parentDisplay}.${oIdx + 1}`;
        sttMap.set(orph.id, orphStt);
        displayContracts.push(orph);
        appendSubTree(orph.id, orphStt);
      }
    });

    // Cuối cùng là các khoản Chi phí Ban (CPB)
    cpbList.forEach((cpb) => {
      sttMap.set(cpb.id, 'CPB');
      displayContracts.push(cpb);
    });

    // Xác định mục đang chọn (nếu chưa có hoặc không nằm trong nhóm thì chọn mục đầu tiên)
    const existsSelected = displayContracts.some((c) => c.id === this.selectedDisburseContractId);
    if (!existsSelected && displayContracts.length > 0) {
      // Ưu tiên chọn mục đã có thanh toán
      const firstWithPay = displayContracts.find((c) => realPayments.some((p) => p.contract_id === c.id));
      this.selectedDisburseContractId = firstWithPay ? firstWithPay.id : displayContracts[0].id;
    } else if (displayContracts.length === 0) {
      this.selectedDisburseContractId = null;
    }

    // 3.2 RENDER BẢNG DANH SÁCH CÁC HỢP ĐỒNG CỦA NHÓM ĐANG CHỌN
    if (displayContracts.length === 0) {
      contractsTableContainer.innerHTML = `
        <div style="text-align: center; padding: 36px 20px; color: var(--text-muted);">
          <i class="fa-solid fa-folder-open" style="font-size: 2rem; color: #cbd5e1; margin-bottom: 8px;"></i>
          <p style="margin: 0; font-size: 0.85rem;">Không tìm thấy hợp đồng nào phù hợp trong Nhóm ${this.disburseGroup}.</p>
        </div>
      `;
    } else {
      let contractRowsHtml = '';
      displayContracts.forEach((c) => {
        const isSelected = c.id === this.selectedDisburseContractId;
        const isCpb = isCpbFn(c);
        const isAppendix = Boolean(c.parent_id);
        const itemStt = sttMap.get(c.id) || '';
        const sttDepth = itemStt ? Math.max(0, String(itemStt).split('.').length - 1) : (isAppendix ? 1 : 0);
        
        // Tính tổng hợp tài chính của mục này (bao gồm cả các gói con / phụ lục con trực thuộc, loại trừ gói con Cancel)
        // Lưu ý: chỉ dùng để hiển thị trên dòng này, KHÔNG cộng lặp vào bảng Tổng hợp Tài chính phía trên
        const familyIds = this.getAllDescendantIds(c.id);
        const isSelfOrParentCanceled = this.isContractOrAncestorCanceled(c);
        const targetFamilyIds = isSelfOrParentCanceled
          ? familyIds
          : familyIds.filter((fid) => {
              const fc = this.contracts.find((x) => x.id === fid);
              return !fc || !this.isContractOrAncestorCanceled(fc);
            });
        const cPayments = filteredRealPayments.filter((p) => targetFamilyIds.includes(p.contract_id));
        
        let cActual = 0;
        let cAccepted = 0;
        let cRequested = 0;
        let cPaid = 0;
        cPayments.forEach((p) => {
          cActual += this.getPaymentVnd(p, 'actual_volume');
          cAccepted += this.getPaymentVnd(p, 'accepted_vol');
          cRequested += this.getPaymentVnd(p, 'request_amount');
          cPaid += this.getPaymentVnd(p, 'paid_amount');
        });

        const st = this.calculateTotals(c);
        const exRate = Number(c.exchange_rate) || 1.0;
        const cVal = st.totalSigned;
        const cRemaining = cRequested - cPaid;
        const cRate = cVal > 0 ? ((cPaid / cVal) * 100).toFixed(1) : (cRequested > 0 ? ((cPaid / cRequested) * 100).toFixed(1) : 0);

        const partnerName = this.disburseGroup === 'A' ? (c.company_a || 'Chủ đầu tư') : (c.company_b || 'Ban QLDA / Thầu phụ');
        const isCanceledRow = this.isContractOrAncestorCanceled(c);
        const isCompletedRow = !isCanceledRow && this.isContractCompleted(c);
        const rowStatusClass = isCanceledRow
          ? ' row-status-cancel'
          : isCompletedRow
          ? ' row-status-completed'
          : '';
        const statusMiniBadge = (isCanceledRow || isCompletedRow)
          ? this.getContractStatusBadgeHtml(c.status, true)
          : '';

        contractRowsHtml += `
          <tr class="disburse-contract-row ${isSelected ? 'selected-contract-row' : ''}${rowStatusClass}" data-disburse-cid="${c.id}" title="${c.display_no ? `[${c.display_no}] ` : ''}${(c.scope_of_work || 'Hợp đồng thực hiện dự án')} | ${partnerName} (${c.status || 'Active'}) — Nhấp đúp vào ô STT để mở popup HĐ, hoặc nhấp đúp vào dòng để mở Tổng thể bảng thu chi">
            <td class="col-disburse-stt" style="white-space: nowrap; font-weight: 700; padding: 3px 6px; text-align: center; color: #475569; font-size: 0.77rem; cursor: pointer; user-select: none;" title="Nhấp đúp để mở popup chi tiết Hợp đồng / Phụ lục này (giống bên tab Hợp đồng)">
              ${isCpb 
                ? `<span class="badge" style="background: #fef3c7; color: #b45309; border: 1px solid #fde68a; font-size: 0.68rem; padding: 1.5px 4px;"><i class="fa-solid fa-receipt"></i> CPB</span>` 
                : `<span style="${isAppendix ? 'color: #0369a1; font-weight: 600;' : ''}">${itemStt}</span>`}
            </td>
            <td style="font-weight: 700; color: #1e293b; padding: 3px 6px; white-space: nowrap; font-size: 0.77rem; ${sttDepth > 0 ? `padding-left: ${sttDepth * 18}px !important;` : ''}">
              ${sttDepth > 0 ? '<span style="color: #94a3b8; font-weight: normal; margin-right: 4px;">↳</span>' : ''}<span>${c.contract_no || c.id}</span>${statusMiniBadge}
            </td>
            <td style="text-align: right; font-weight: 700; color: #1e293b; padding: 3px 6px; white-space: nowrap; font-size: 0.77rem;">
              ${this.formatMoneyPlain(cVal)}
              ${exRate !== 1 ? `<div style="font-size: 0.66rem; color: #64748b; font-weight: normal;">${this.formatNumberWithDots(c.contract_val)} nt</div>` : ''}
            </td>
            <td style="text-align: right; padding: 3px 6px; white-space: nowrap; font-size: 0.77rem;">
              ${this.formatMoneyPlain(cActual)}
            </td>
            <td style="text-align: right; padding: 3px 6px; white-space: nowrap; font-size: 0.77rem;">
              ${this.formatMoneyPlain(cAccepted)}
            </td>
            <td style="text-align: right; padding: 3px 6px; white-space: nowrap; font-size: 0.77rem;">
              ${this.formatMoneyPlain(cRequested)}
            </td>
            <td style="text-align: right; font-weight: 700; color: ${this.disburseGroup === 'A' ? 'var(--success)' : '#0891b2'}; padding: 3px 6px; white-space: nowrap; font-size: 0.77rem;">
              ${this.formatMoneyPlain(cPaid)}
            </td>
            <td style="text-align: right; color: ${cRemaining > 0 ? 'var(--danger)' : '#64748b'}; padding: 3px 6px; white-space: nowrap; font-size: 0.77rem;">
              ${this.formatMoneyPlain(cRemaining)}
            </td>
            <td style="text-align: center; padding: 3px 6px; white-space: nowrap;">
              <span class="badge ${Number(cRate) >= 100 ? 'badge-success' : 'badge-primary'}" style="font-size: 0.68rem; padding: 1.5px 5px;">
                ${cRate}%
              </span>
            </td>
          </tr>
        `;
      });

      const mainContractCount = displayContracts.filter((c) => !c.parent_id && !isCpbFn(c)).length;
      const appendixCount = displayContracts.filter((c) => Boolean(c.parent_id)).length;
      const cpbCount = displayContracts.filter((c) => isCpbFn(c)).length;

      const countParts = [];
      countParts.push(`<strong>${mainContractCount}</strong> hợp đồng`);
      if (appendixCount > 0) {
        countParts.push(`<strong>${appendixCount}</strong> phụ lục`);
      }
      if (cpbCount > 0) {
        countParts.push(`<strong>${cpbCount}</strong> CPB`);
      }
      const summaryCountHtml = countParts.join(' • ');

      contractsTableContainer.innerHTML = `
        <div class="disburse-contracts-card-header">
          <span style="font-weight: 700; color: #1e293b;">
            <i class="fa-solid fa-list-check" style="color: var(--primary); margin-right: 4px;"></i> DANH SÁCH HỢP ĐỒNG & GIÁ TRỊ (NHÓM ${this.disburseGroup})
          </span>
          <span style="color: var(--text-muted); font-size: 0.75rem; font-weight: 600;">
            ${summaryCountHtml}
          </span>
        </div>
        <div class="disburse-scroll-container disburse-scroll-contract-list">
          <table class="disburse-compact-table disburse-contract-list-table" style="width: 100%; border-collapse: separate !important; border-spacing: 0 !important;">
            <thead>
              <tr>
                <th style="width: 50px; padding: 4px 6px !important; text-align: center !important;">STT</th>
                <th style="min-width: 140px; padding: 4px 6px !important; text-align: center !important;">Số hiệu HĐ / Phụ lục</th>
                <th style="width: 136px; padding: 4px 6px !important; text-align: center !important;">Giá trị HĐ</th>
                <th style="width: 136px; padding: 4px 6px !important; text-align: center !important;">KL hoàn thành</th>
                <th style="width: 136px; padding: 4px 6px !important; text-align: center !important;">KL chấp nhận TT</th>
                <th style="width: 136px; padding: 4px 6px !important; text-align: center !important;">Đề nghị TT</th>
                <th style="width: 136px; padding: 4px 6px !important; text-align: center !important;">Đã thanh toán</th>
                <th style="width: 126px; padding: 4px 6px !important; text-align: center !important;">Còn lại</th>
                <th style="width: 64px; padding: 4px 6px !important; text-align: center !important;">Tỷ lệ (%)</th>
              </tr>
            </thead>
            <tbody>
              ${contractRowsHtml}
            </tbody>
          </table>
        </div>
      `;

      // Gắn sự kiện click chọn dòng hợp đồng: KHÔNG load lại bảng HĐ mà CHỈ đổi class và render bảng chi tiết
      contractsTableContainer.querySelectorAll('.disburse-contract-row').forEach((row) => {
        row.addEventListener('click', () => {
          const cid = row.getAttribute('data-disburse-cid');
          if (this.selectedDisburseContractId === cid) return;
          this.selectedDisburseContractId = cid;

          // Cập nhật class active trực tiếp trên DOM
          contractsTableContainer.querySelectorAll('.disburse-contract-row').forEach((r) => {
            r.classList.remove('selected-contract-row');
          });
          row.classList.add('selected-contract-row');

          // Chỉ nạp lại bảng theo dõi thu chi bên dưới
          this.renderDisburseDetailTable(cid);
        });

        // Click đúp (dblclick) vào cột thứ tự (ô STT) để mở popup xem chi tiết hợp đồng (giống bên tab Hợp đồng)
        const sttCell = row.querySelector('.col-disburse-stt');
        sttCell?.addEventListener('dblclick', (e) => {
          e.stopPropagation();
          const cid = row.getAttribute('data-disburse-cid');
          if (cid) {
            this.openContractDetail(cid);
          }
        });

        // Click đúp (dblclick) vào hợp đồng (ngoài ô STT) để mở popup tổng thể bảng thu chi
        row.addEventListener('dblclick', () => {
          const cid = row.getAttribute('data-disburse-cid');
          const c = this.contracts.find((item) => item.id === cid);
          if (c) {
            this.openContractDisbursementsOverviewModal(c);
          }
        });
      });
    }

    // 4. RENDER BẢNG CHI TIẾT CÁC ĐỢT GIẢI NGÂN (DN / IPC) CỦA HỢP ĐỒNG ĐANG CHỌN
    this.renderDisburseDetailTable();

    // Lắng nghe sự kiện Toolbar giải ngân 1 lần duy nhất
    if (!this.disburseEventsBound) {
      this.disburseEventsBound = true;

      // Chuyển tab Nhóm A Thu / Nhóm B Chi
      document.querySelectorAll('.disburse-group-btn').forEach((btn) => {
        btn.addEventListener('click', () => {
          this.disburseGroup = btn.getAttribute('data-disburse-group');
          this.selectedDisburseContractId = null;
          this.disburseCategoryFilter = 'ALL';
        this.disburseRepAFilter = 'ALL';
          this.renderDisbursementsTab();
        });
      });

      // Nút Thêm Chi phí Ban (CPB) trong tab Giải ngân
      document.getElementById('btn-disburse-add-cpb')?.addEventListener('click', () => {
        this.openCreateCPBModal();
      });

      // Nút Thêm Thanh toán mới trong tab Giải ngân
      document.getElementById('btn-disburse-add-payment')?.addEventListener('click', () => {
        const curContract = this.contracts.find((c) => c.id === this.selectedDisburseContractId);
        this.openPaymentEntryModal(curContract);
      });

      // Tìm kiếm hợp đồng giải ngân & nút Clear Search
      const disburseSearchInput = document.getElementById('disburse-contract-search');
      const clearDisburseSearchBtn = document.getElementById('btn-clear-disburse-search');
      disburseSearchInput?.addEventListener('input', (e) => {
        this.disburseContractSearchTerm = e.target.value.trim().toLowerCase();
        if (clearDisburseSearchBtn) {
          clearDisburseSearchBtn.classList.toggle('hidden', !e.target.value);
        }
        this.renderDisbursementsTab();
      });

      clearDisburseSearchBtn?.addEventListener('click', () => {
        if (disburseSearchInput) {
          disburseSearchInput.value = '';
          disburseSearchInput.focus();
        }
        this.disburseContractSearchTerm = '';
        clearDisburseSearchBtn.classList.add('hidden');
        this.renderDisbursementsTab();
      });

      // Lọc theo Loại hợp đồng trong tab Giải ngân
      document.getElementById('disburse-category-filter')?.addEventListener('change', (e) => {
        this.disburseCategoryFilter = e.target.value;
        this.selectedDisburseContractId = null;
        this.renderDisbursementsTab();
      });

      // Lọc theo Tên người ký Bên A trong tab Giải ngân
      document.getElementById('disburse-repa-filter')?.addEventListener('change', (e) => {
        this.disburseRepAFilter = e.target.value || 'ALL';
        this.selectedDisburseContractId = null;
        this.renderDisbursementsTab();
      });

      // Checkbox Chỉ tìm theo số ĐN
      document.getElementById('disburse-search-dn-only')?.addEventListener('change', (e) => {
        this.disburseSearchDnOnly = e.target.checked;
        if (disburseSearchInput) {
          disburseSearchInput.placeholder = this.disburseSearchDnOnly
            ? 'Nhập số ĐN (vd: 14, ĐN-14, 05)...'
            : 'Tìm HĐ, đối tác hoặc ĐN...';
        }
        this.selectedDisburseContractId = null;
        this.renderDisbursementsTab();
      });

      // Lọc theo Năm / Tháng / Khoảng ngày thanh toán
      const yearEl = document.getElementById('disburse-filter-year');
      const monthEl = document.getElementById('disburse-filter-month');
      const dateFromEl = document.getElementById('disburse-filter-date-from');
      const dateToEl = document.getElementById('disburse-filter-date-to');

      yearEl?.addEventListener('change', (e) => {
        this.disburseFilterYear = e.target.value;
        this.selectedDisburseContractId = null;
        this.renderDisbursementsTab();
      });

      monthEl?.addEventListener('change', (e) => {
        this.disburseFilterMonth = e.target.value;
        this.selectedDisburseContractId = null;
        this.renderDisbursementsTab();
      });

      dateFromEl?.addEventListener('change', (e) => {
        this.disburseFilterDateFrom = e.target.value;
        this.selectedDisburseContractId = null;
        this.renderDisbursementsTab();
      });

      dateToEl?.addEventListener('change', (e) => {
        this.disburseFilterDateTo = e.target.value;
        this.selectedDisburseContractId = null;
        this.renderDisbursementsTab();
      });

      // Nút Xóa tất cả bộ lọc giải ngân
      document.getElementById('btn-reset-disburse-filters')?.addEventListener('click', () => {
        this.disburseContractSearchTerm = '';
        this.disburseSearchDnOnly = false;
        this.disburseCategoryFilter = 'ALL';
        this.disburseRepAFilter = 'ALL';
        this.disburseFilterYear = '';
        this.disburseFilterMonth = '';
        this.disburseFilterDateFrom = '';
        this.disburseFilterDateTo = '';
        this.selectedDisburseContractId = null;

        if (disburseSearchInput) {
          disburseSearchInput.value = '';
          disburseSearchInput.placeholder = 'Tìm HĐ, đối tác hoặc ĐN...';
        }
        clearDisburseSearchBtn?.classList.add('hidden');
        const dnChk = document.getElementById('disburse-search-dn-only');
        if (dnChk) dnChk.checked = false;
        if (yearEl) yearEl.value = '';
        if (monthEl) monthEl.value = '';
        if (dateFromEl) dateFromEl.value = '';
        if (dateToEl) dateToEl.value = '';
        const catEl = document.getElementById('disburse-category-filter');
        if (catEl) catEl.value = 'ALL';
        const repAEl = document.getElementById('disburse-repa-filter');
        if (repAEl) repAEl.value = 'ALL';

        this.renderDisbursementsTab();
      });

      // Icon Lịch bên trong 2 ô ngày tháng: Click mở bộ chọn ngày, nhấp đúp hoặc chuột phải mở popup Lịch tháng
      document.querySelectorAll('.disburse-date-input-wrap .disburse-date-icon').forEach((icon) => {
        icon.addEventListener('click', () => {
          const input = icon.parentElement?.querySelector('input.disburse-filter-date');
          if (input) {
            try {
              if (typeof input.showPicker === 'function') {
                input.showPicker();
              } else {
                input.focus();
              }
            } catch (err) {
              input.focus();
            }
          }
        });
        icon.addEventListener('dblclick', (e) => {
          e.stopPropagation();
          this.openDisburseMonthCalendarModal();
        });
        icon.addEventListener('contextmenu', (e) => {
          e.preventDefault();
          this.openDisburseMonthCalendarModal();
        });
      });

      // Xuất Excel giải ngân
      document.getElementById('btn-export-disbursements-excel')?.addEventListener('click', () => {
        this.exportAllDisbursementsToExcel();
      });

      // Nhập & đối chiếu giải ngân theo số ĐN từ file (sheet NK thanh toan)
      document.getElementById('btn-disburse-import-dn')?.addEventListener('click', () => {
        this.openImportDnLedgerModal();
      });
    }
  }

  exportAllDisbursementsToExcel() {
    const realPayments = this.payments.filter((p) => !p.is_header);
    const prj = this.projects.find((p) => p.id === this.currentProjectId);
    const prjName = prj ? (prj.name || prj.id) : (this.currentProjectId || 'DuAn');

    const contractMap = new Map();
    this.contracts.forEach((c) => contractMap.set(c.id, c));

    let csvContent = '\uFEFF';
    csvContent += `SỔ THEO DÕI GIẢI NGÂN & THANH TOÁN (PAYMENT LEDGER / IPC)\r\n`;
    csvContent += `Dự án: ${prjName}\r\n`;
    csvContent += `Thời điểm xuất: ${new Date().toLocaleString('vi-VN')}\r\n\r\n`;
    csvContent += `STT,Số ĐN,Nhóm,Mã HĐ,Số hiệu HĐ,Đối tác,Nội dung thanh toán,Ngày TT,Đề nghị TT (VNĐ),Thực trả (VNĐ),Hóa đơn VAT,Ghi chú\r\n`;

    realPayments.forEach((p, idx) => {
      const c = contractMap.get(p.contract_id);
      const isGroupA = c ? c.group === 'A' : (String(p.contract_id).startsWith('A-') || String(p.id).startsWith('PAY-A-'));
      const groupName = isGroupA ? 'Nhóm A (Chủ đầu tư)' : 'Nhóm B (Thầu phụ / NCC)';
      const cNo = c ? (c.contract_no || '') : '';
      const partner = c ? (isGroupA ? (c.company_a || '') : (c.company_b || '')) : '';

      const pReqVnd = this.getPaymentVnd(p, 'request_amount');
      const pPaidVnd = this.getPaymentVnd(p, 'paid_amount');
      csvContent += `"${idx + 1}","${this.formatDnNo(p.payment_no || p.item_index)}","${groupName}","${p.contract_id || ''}","${cNo.replace(/"/g, '""')}","${partner.replace(/"/g, '""')}","${(this.getPaymentContent(p) || '').replace(/"/g, '""')}","${this.formatDate(p.payment_date)}",${pReqVnd},${pPaidVnd},"${p.invoice_ref || ''}","${(p.note || '').replace(/"/g, '""')}"\r\n`;
    });

    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `So_Giai_Ngan_${prjName}_${new Date().toISOString().slice(0, 10)}.csv`;
    link.click();
    URL.revokeObjectURL(url);
  }

  openDisburseMonthCalendarModal() {
    let activeYear = parseInt(this.disburseFilterYear, 10) || new Date().getFullYear();

    const modal = document.createElement('div');
    modal.className = 'modal-overlay';
    modal.style.zIndex = '10005';

    const renderCalendarContent = () => {
      const curGroupContracts = this.contracts.filter((c) => {
        if (this.disburseGroup === 'A') return c.group === 'A' || c.id?.startsWith('A-');
        return c.group === 'B' || c.id?.startsWith('B-') || c.is_cpb || c.contract_type === 'CPB';
      });
      const validCids = new Set(curGroupContracts.map((c) => c.id));

      const monthStats = {};
      for (let m = 1; m <= 12; m++) {
        monthStats[m] = { count: 0, amount: 0 };
      }

      this.payments.forEach((p) => {
        if (p.is_header) return;
        if (!validCids.has(p.contract_id)) return;
        const d = this.parsePaymentDateObj(p.payment_date);
        if (!d) return;
        if (d.getFullYear() === activeYear) {
          const m = d.getMonth() + 1;
          if (monthStats[m]) {
            monthStats[m].count += 1;
            monthStats[m].amount += this.getPaymentVnd(p, 'paid_amount');
          }
        }
      });

      let cellsHtml = '';
      for (let m = 1; m <= 12; m++) {
        const stat = monthStats[m];
        const isCurrentActive = String(this.disburseFilterYear) === String(activeYear) && String(this.disburseFilterMonth) === String(m);
        const hasData = stat.count > 0;

        cellsHtml += `
          <div class="month-cell ${isCurrentActive ? 'active-month' : ''} ${hasData ? 'has-payments' : ''}" data-month="${m}">
            <div class="month-title">Tháng ${m}</div>
            ${hasData ? `
              <div class="month-stat-count">${stat.count} đợt TT</div>
              <div class="month-stat-amount">${this.formatMoneyPlain(stat.amount)}</div>
            ` : `
              <div style="font-size: 0.7rem; color: #94a3b8;">Chưa có TT</div>
            `}
          </div>
        `;
      }

      modal.innerHTML = `
        <div class="modal-container" style="max-width: 480px; width: 92vw; background: #ffffff; border-radius: 12px; box-shadow: 0 20px 30px rgba(0,0,0,0.2); overflow: hidden; cursor: default;">
          <div class="modal-header">
            <div style="display: flex; align-items: center; gap: 8px;">
              <i class="fa-solid fa-calendar-days" style="color: #2563eb; font-size: 1.1rem;"></i>
              <h3 class="modal-title" style="font-size: 1.05rem; margin: 0;">Lịch Tháng Giải Ngân</h3>
            </div>
            <button class="button button-outline btn-close-submodal" style="padding: 4px 8px;"><i class="fa-solid fa-xmark"></i></button>
          </div>

          <div class="modal-body" style="padding: 16px;">
            <!-- Year Navigator -->
            <div class="month-calendar-header">
              <button type="button" class="button button-outline button-sm btn-prev-year" style="padding: 3px 8px;">
                <i class="fa-solid fa-chevron-left"></i>
              </button>
              <div style="font-weight: 700; font-size: 1rem; color: #1e293b; display: flex; align-items: center; gap: 6px;">
                <span>Năm</span>
                <span class="active-year-label" style="color: #2563eb; font-size: 1.15rem;">${activeYear}</span>
              </div>
              <button type="button" class="button button-outline button-sm btn-next-year" style="padding: 3px 8px;">
                <i class="fa-solid fa-chevron-right"></i>
              </button>
            </div>

            <!-- 12 Months Grid -->
            <div class="month-calendar-grid">
              ${cellsHtml}
            </div>

            <!-- Action buttons -->
            <div style="display: flex; justify-content: space-between; align-items: center; gap: 8px; border-top: 1px solid var(--border-color); padding-top: 12px; margin-top: 4px;">
              <button type="button" class="button button-outline button-sm btn-clear-all-month-filter" style="font-size: 0.78rem;">
                <i class="fa-solid fa-rotate-left"></i> Bỏ lọc thời gian
              </button>
              <button type="button" class="button button-primary button-sm btn-select-full-year" style="font-size: 0.78rem;">
                <i class="fa-solid fa-calendar-check"></i> Chọn cả năm ${activeYear}
              </button>
            </div>
          </div>
        </div>
      `;

      // Gắn sự kiện
      modal.querySelector('.btn-close-submodal').addEventListener('click', closeModal);
      this.bindModalOutsideClick(modal, closeModal);

      modal.querySelector('.btn-prev-year').addEventListener('click', () => {
        activeYear -= 1;
        renderCalendarContent();
      });

      modal.querySelector('.btn-next-year').addEventListener('click', () => {
        activeYear += 1;
        renderCalendarContent();
      });

      modal.querySelectorAll('.month-cell').forEach((cell) => {
        cell.addEventListener('click', () => {
          const selectedMonth = cell.getAttribute('data-month');
          this.disburseFilterYear = String(activeYear);
          this.disburseFilterMonth = String(selectedMonth);
          this.disburseFilterDateFrom = '';
          this.disburseFilterDateTo = '';
          this.selectedDisburseContractId = null;

          const yEl = document.getElementById('disburse-filter-year');
          const mEl = document.getElementById('disburse-filter-month');
          const dfEl = document.getElementById('disburse-filter-date-from');
          const dtEl = document.getElementById('disburse-filter-date-to');
          if (yEl) yEl.value = this.disburseFilterYear;
          if (mEl) mEl.value = this.disburseFilterMonth;
          if (dfEl) dfEl.value = '';
          if (dtEl) dtEl.value = '';

          closeModal();
          this.renderDisbursementsTab();
        });
      });

      modal.querySelector('.btn-select-full-year').addEventListener('click', () => {
        this.disburseFilterYear = String(activeYear);
        this.disburseFilterMonth = '';
        this.disburseFilterDateFrom = '';
        this.disburseFilterDateTo = '';
        this.selectedDisburseContractId = null;

        const yEl = document.getElementById('disburse-filter-year');
        const mEl = document.getElementById('disburse-filter-month');
        const dfEl = document.getElementById('disburse-filter-date-from');
        const dtEl = document.getElementById('disburse-filter-date-to');
        if (yEl) yEl.value = this.disburseFilterYear;
        if (mEl) mEl.value = '';
        if (dfEl) dfEl.value = '';
        if (dtEl) dtEl.value = '';

        closeModal();
        this.renderDisbursementsTab();
      });

      modal.querySelector('.btn-clear-all-month-filter').addEventListener('click', () => {
        this.disburseFilterYear = '';
        this.disburseFilterMonth = '';
        this.disburseFilterDateFrom = '';
        this.disburseFilterDateTo = '';
        this.selectedDisburseContractId = null;

        const yEl = document.getElementById('disburse-filter-year');
        const mEl = document.getElementById('disburse-filter-month');
        const dfEl = document.getElementById('disburse-filter-date-from');
        const dtEl = document.getElementById('disburse-filter-date-to');
        if (yEl) yEl.value = '';
        if (mEl) mEl.value = '';
        if (dfEl) dfEl.value = '';
        if (dtEl) dtEl.value = '';

        closeModal();
        this.renderDisbursementsTab();
      });
    };

    const closeModal = () => {
      document.removeEventListener('keydown', handleEsc);
      modal.remove();
    };

    const handleEsc = (e) => {
      if (e.key === 'Escape') closeModal();
    };
    document.addEventListener('keydown', handleEsc);

    renderCalendarContent();
    document.body.appendChild(modal);
  }

  openContractDisbursementsOverviewModal(contract) {
    if (!contract) return;
    const isCpb = contract.is_cpb || contract.contract_type === 'CPB' || (contract.id && contract.id.startsWith('B-CPB-'));
    const isGroupA = contract.group === 'A' || contract.id?.startsWith('A-');
    const partnerRole = isGroupA ? 'Chủ đầu tư (Bên A)' : 'Đối tác / Thầu phụ (Bên B)';
    const partnerName = isGroupA ? (contract.company_a || 'Chủ đầu tư') : (contract.company_b || 'Ban QLDA / Thầu phụ');

    const familyIds = this.getAllDescendantIds(contract.id);
    const contractPayments = this.payments.filter((p) => !p.is_header && familyIds.includes(p.contract_id));

    contractPayments.sort((a, b) => {
      const dateA = this.parsePaymentDateObj(a.payment_date)?.getTime() || 0;
      const dateB = this.parsePaymentDateObj(b.payment_date)?.getTime() || 0;
      return dateA - dateB;
    });

    const cStats = this.calculateTotals(contract);
    const cRate = Number(contract.exchange_rate) || 1.0;
    const cValVnd = cStats.totalSigned;

    let totalAct = 0;
    let totalAcc = 0;
    let totalReq = 0;
    let totalPaid = 0;
    contractPayments.forEach((p) => {
      totalAct += this.getPaymentVnd(p, 'actual_volume');
      totalAcc += this.getPaymentVnd(p, 'accepted_vol');
      totalReq += this.getPaymentVnd(p, 'request_amount');
      totalPaid += this.getPaymentVnd(p, 'paid_amount');
    });
    const totalRemaining = totalReq - totalPaid;
    const disbursePercent = cValVnd > 0 ? ((totalPaid / cValVnd) * 100).toFixed(1) : '0.0';

    let rowsHtml = '';
    if (contractPayments.length === 0) {
      rowsHtml = `
        <tr>
          <td colspan="10" style="text-align: center; padding: 30px; color: #94a3b8;">
            <i class="fa-regular fa-folder-open" style="font-size: 1.8rem; margin-bottom: 8px; display: block;"></i>
            Hợp đồng này chưa có đợt thanh toán / giải ngân nào.
          </td>
        </tr>
      `;
    } else {
      contractPayments.forEach((p, idx) => {
        const pRate = this.getPaymentRate(p);
        const pActRaw = Number(p.actual_volume) || 0;
        const pAccRaw = Number(p.accepted_vol) || 0;
        const pReqRaw = Number(p.request_amount) || 0;
        const pPaidRaw = Number(p.paid_amount) || 0;
        const pActVnd = Math.round(pActRaw * pRate);
        const pAccVnd = Math.round(pAccRaw * pRate);
        const pReqVnd = Math.round(pReqRaw * pRate);
        const pPaidVnd = Math.round(pPaidRaw * pRate);
        const pRemVnd = pReqVnd - pPaidVnd;

        const rawNo = String(p.payment_no || (idx + 1)).trim();
        const cleanNo = rawNo.replace(/^ĐN[-_\s]*/i, '').replace(/^DN[-_\s]*/i, '') || String(idx + 1);

        const safeItemName = this.getPaymentContent(p)
          .replace(/&/g, '&amp;')
          .replace(/"/g, '&quot;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;');

        rowsHtml += `
          <tr class="disburse-dn-row" data-pay-id="${p.id}" style="cursor: pointer;" title="Nhấp để chỉnh sửa đợt thanh toán này">
            <td style="text-align: center; color: #64748b; font-size: 0.76rem;">${idx + 1}</td>
            <td style="text-align: center; font-weight: 700;">
              <span style="background: #e0f2fe; color: #0369a1; padding: 2px 7px; border-radius: 4px; font-size: 0.74rem;">
                ${cleanNo}
              </span>
            </td>
            <td style="text-align: center; font-size: 0.76rem; color: #475569; white-space: nowrap;">
              ${this.formatDate(p.payment_date)}
            </td>
            <td style="font-weight: 600; color: #1e293b;" title="${safeItemName}">
              ${safeItemName}
              ${pRate !== 1 ? `<span style="font-size: 0.68rem; color: #64748b; font-weight: normal;">(TG: ${pRate})</span>` : ''}
              ${p.invoice_ref ? `<div style="font-size: 0.68rem; color: #6366f1; font-weight: normal;"><i class="fa-solid fa-receipt"></i> HĐ: ${p.invoice_ref}</div>` : ''}
            </td>
            <td style="text-align: right; white-space: nowrap;">${this.formatMoneyPlain(pActVnd)}</td>
            <td style="text-align: right; white-space: nowrap;">${this.formatMoneyPlain(pAccVnd)}</td>
            <td style="text-align: right; white-space: nowrap; font-weight: 600;">${this.formatMoneyPlain(pReqVnd)}</td>
            <td style="text-align: right; white-space: nowrap; font-weight: 700; color: ${pPaidVnd < 0 ? 'var(--danger)' : (isGroupA ? 'var(--success)' : '#0891b2')};">
              ${this.formatMoneyPlain(pPaidVnd)}
            </td>
            <td style="text-align: right; white-space: nowrap; color: ${pRemVnd > 0 ? 'var(--danger)' : '#64748b'};">
              ${this.formatMoneyPlain(pRemVnd)}
            </td>
            <td style="text-align: center; white-space: nowrap;">
              <button class="button button-outline btn-edit-dn-in-overview" data-pay-id="${p.id}" title="Sửa đợt này" style="padding: 2px 6px; font-size: 0.72rem; margin-right: 4px;">
                <i class="fa-solid fa-pen"></i>
              </button>
              <button class="button button-outline btn-delete-dn-in-overview" data-pay-id="${p.id}" title="Xóa đợt này" style="padding: 2px 6px; font-size: 0.72rem; color: var(--danger); border-color: #fca5a5;">
                <i class="fa-solid fa-trash-can"></i>
              </button>
            </td>
          </tr>
        `;
      });
    }

    const modal = document.createElement('div');
    modal.className = 'modal-overlay';
    modal.style.zIndex = '10005';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 1100px; width: 95vw; background: var(--bg-card); border-radius: 12px; box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.25); overflow: hidden; cursor: default; display: flex; flex-direction: column; height: 88vh; max-height: 88vh;">
        <div class="modal-header" style="flex-shrink: 0; background: var(--bg-card-subtle); border-bottom: 1px solid var(--border-color); padding: 12px 18px;">
          <div style="display: flex; align-items: center; gap: 8px;">
            <i class="fa-solid fa-table-list" style="color: var(--primary); font-size: 1.1rem;"></i>
            <h3 class="modal-title" style="font-size: 1.05rem; margin: 0; color: var(--text-main);">
              Tổng thể Bảng thu chi: <span style="color: var(--primary);">${contract.contract_no || contract.id}</span>
              ${contract.scope_of_work ? `<small style="font-size: 0.82rem; color: var(--text-muted); font-weight: normal; margin-left: 6px;">— ${contract.scope_of_work}</small>` : ''}
            </h3>
          </div>
          <button class="button button-outline btn-close-submodal" style="padding: 4px 8px;"><i class="fa-solid fa-xmark"></i></button>
        </div>

        <div class="modal-body" style="padding: 16px 20px; background: var(--bg-card); flex: 1 1 0; min-height: 0; display: flex; flex-direction: column; overflow: hidden;">
          <!-- Banner đối tác & Thông tin Hợp đồng -->
          <div style="flex-shrink: 0; background: var(--bg-card-subtle); padding: 8px 12px; border-radius: 6px; border: 1px solid var(--border-color); margin-bottom: 12px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px;">
            <div style="display: flex; align-items: center; gap: 8px; min-width: 0;">
              <i class="fa-solid fa-building" style="color: var(--text-muted); font-size: 0.95rem;"></i>
              <span style="font-size: 0.78rem; color: var(--text-muted); font-weight: 600;">${partnerRole}:</span>
              <strong style="font-size: 0.88rem; color: var(--text-main); white-space: nowrap; overflow: hidden; text-overflow: ellipsis;" title="${partnerName}">${partnerName}</strong>
            </div>
            <div style="display: flex; align-items: center; gap: 12px; font-size: 0.78rem; color: var(--text-muted);">
              ${contract.signing_date ? `<span><i class="fa-regular fa-calendar" style="margin-right: 4px;"></i> Ngày ký: <strong style="color: var(--text-main);">${this.formatDate(contract.signing_date)}</strong></span>` : ''}
              <span class="badge ${contract.status === 'Completed' ? 'badge-success' : (contract.status === 'Cancel' ? 'badge-danger' : 'badge-primary')}" style="font-size: 0.72rem; padding: 2px 7px;">
                ${contract.status || 'Active'}
              </span>
            </div>
          </div>

          <!-- Lưới 7 thẻ chỉ số KPI tài chính đồng đều -->
          <div class="overview-modal-kpi-grid" style="flex-shrink: 0;">
            <div class="overview-kpi-card">
              <span class="overview-kpi-label">Giá trị HĐ</span>
              <span class="overview-kpi-value">${this.formatMoneyPlain(cValVnd)}</span>
            </div>
            <div class="overview-kpi-card">
              <span class="overview-kpi-label">KL hoàn thành</span>
              <span class="overview-kpi-value">${this.formatMoneyPlain(totalAct)}</span>
            </div>
            <div class="overview-kpi-card">
              <span class="overview-kpi-label">KL chấp nhận TT</span>
              <span class="overview-kpi-value">${this.formatMoneyPlain(totalAcc)}</span>
            </div>
            <div class="overview-kpi-card">
              <span class="overview-kpi-label">Đề nghị TT</span>
              <span class="overview-kpi-value">${this.formatMoneyPlain(totalReq)}</span>
            </div>
            <div class="overview-kpi-card" style="background: #f0fdf4; border-color: #bbf7d0;">
              <span class="overview-kpi-label" style="color: #166534;">Đã ${isGroupA ? 'thu' : 'thanh toán'}</span>
              <span class="overview-kpi-value" style="color: ${isGroupA ? '#15803d' : '#0891b2'};">${this.formatMoneyPlain(totalPaid)}</span>
            </div>
            <div class="overview-kpi-card" style="background: ${totalRemaining > 0 ? '#fef2f2' : '#f8fafc'}; border-color: ${totalRemaining > 0 ? '#fecaca' : '#e2e8f0'};">
              <span class="overview-kpi-label" style="color: ${totalRemaining > 0 ? '#b91c1c' : '#64748b'};">Còn lại</span>
              <span class="overview-kpi-value" style="color: ${totalRemaining > 0 ? '#dc2626' : '#64748b'};">${this.formatMoneyPlain(totalRemaining)}</span>
            </div>
            <div class="overview-kpi-card" style="background: #eff6ff; border-color: #bfdbfe;">
              <span class="overview-kpi-label" style="color: #1e40af;">Tỷ lệ giải ngân</span>
              <span class="overview-kpi-value" style="color: #2563eb;">${disbursePercent}%</span>
            </div>
          </div>

          <!-- Toolbar bên trên bảng -->
          <div style="flex-shrink: 0; display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px;">
            <div style="font-size: 0.85rem; font-weight: 700; color: #1e293b;">
              <i class="fa-solid fa-list-check" style="color: #3b82f6; margin-right: 4px;"></i> Chi tiết tất cả các đợt giải ngân (${contractPayments.length} đợt)
            </div>
            <div style="display: flex; gap: 8px;">
              <button type="button" class="button button-outline button-sm btn-export-contract-ledger" style="font-size: 0.78rem;">
                <i class="fa-solid fa-file-excel" style="color: #16a34a;"></i> Xuất Excel HĐ này
              </button>
              <button type="button" class="button button-primary button-sm btn-add-dn-in-overview" style="font-size: 0.78rem;">
                <i class="fa-solid fa-plus"></i> Thêm đợt TT
              </button>
            </div>
          </div>

          <!-- Bảng cuộn chi tiết -->
          <div class="overview-detail-table-wrap" style="flex: 1 1 0; min-height: 0; max-height: none; overflow-y: auto;">
            <table class="overview-detail-table">
              <thead>
                <tr>
                  <th style="width: 44px; text-align: center;">STT</th>
                  <th style="width: 76px; text-align: center;">Đợt TT</th>
                  <th style="width: 96px; text-align: center;">Ngày TT</th>
                  <th style="min-width: 150px; text-align: center;">Nội dung thanh toán</th>
                  <th style="width: 110px; text-align: center;">KL hoàn thành</th>
                  <th style="width: 110px; text-align: center;">KL chấp nhận TT</th>
                  <th style="width: 115px; text-align: center;">Đề nghị TT</th>
                  <th style="width: 115px; text-align: center;">Đã ${isGroupA ? 'thu' : 'thanh toán'}</th>
                  <th style="width: 105px; text-align: center;">Còn lại</th>
                  <th style="width: 76px; text-align: center;">Thao tác</th>
                </tr>
              </thead>
              <tbody>
                ${rowsHtml}
              </tbody>
              <tfoot>
                <tr style="background: #f8fafc; font-weight: 700;">
                  <td colspan="4" style="padding: 6px 8px; text-align: left; font-size: 0.78rem; color: #1e293b;">
                    TỔNG CỘNG (${contractPayments.length} đợt)
                  </td>
                  <td style="text-align: right; padding: 6px 8px;">${this.formatMoneyPlain(totalAct)}</td>
                  <td style="text-align: right; padding: 6px 8px;">${this.formatMoneyPlain(totalAcc)}</td>
                  <td style="text-align: right; padding: 6px 8px;">${this.formatMoneyPlain(totalReq)}</td>
                  <td style="text-align: right; padding: 6px 8px; color: ${isGroupA ? 'var(--success)' : '#0891b2'};">${this.formatMoneyPlain(totalPaid)}</td>
                  <td style="text-align: right; padding: 6px 8px; color: ${totalRemaining > 0 ? 'var(--danger)' : '#64748b'};">${this.formatMoneyPlain(totalRemaining)}</td>
                  <td></td>
                </tr>
              </tfoot>
            </table>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modal);

    const closeModal = () => {
      document.removeEventListener('keydown', handleEsc);
      modal.remove();
    };

    const handleEsc = (e) => {
      if (e.key === 'Escape') closeModal();
    };
    document.addEventListener('keydown', handleEsc);

    modal.querySelector('.btn-close-submodal').addEventListener('click', closeModal);
    this.bindModalOutsideClick(modal, closeModal);

    // Nút Thêm đợt TT trong overview modal
    modal.querySelector('.btn-add-dn-in-overview')?.addEventListener('click', () => {
      closeModal();
      this.openPaymentEntryModal(contract);
    });

    // Nút Xuất Excel riêng cho hợp đồng này
    modal.querySelector('.btn-export-contract-ledger')?.addEventListener('click', () => {
      this.exportSingleContractDisbursementsToExcel(contract, contractPayments);
    });

    // Click vào dòng hoặc nút sửa đợt thanh toán
    modal.querySelectorAll('.disburse-dn-row').forEach((row) => {
      row.addEventListener('click', (e) => {
        if (e.target.closest('.btn-delete-dn-in-overview') || e.target.closest('.btn-edit-dn-in-overview')) return;
        const payId = row.getAttribute('data-pay-id');
        const pay = this.payments.find((p) => p.id === payId);
        if (pay) {
          closeModal();
          this.openEditPaymentModal(pay, contract);
        }
      });
    });

    modal.querySelectorAll('.btn-edit-dn-in-overview').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const payId = btn.getAttribute('data-pay-id');
        const pay = this.payments.find((p) => p.id === payId);
        if (pay) {
          closeModal();
          this.openEditPaymentModal(pay, contract);
        }
      });
    });

    // Nút xóa đợt thanh toán
    modal.querySelectorAll('.btn-delete-dn-in-overview').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const payId = btn.getAttribute('data-pay-id');
        const pay = this.payments.find((p) => p.id === payId);
        if (!pay) return;
        const dnLabel = this.formatDnNo(pay.payment_no || '');
        const amtLabel = this.formatCurrency(pay.paid_amount || pay.request_amount);
        this.showConfirmDialog({
          title: 'Xác nhận xóa đợt thanh toán?',
          message: `Bạn có chắc chắn muốn xóa đợt thanh toán <strong>"${pay.item_name || dnLabel}"</strong> (${amtLabel}) không?`,
          subMessage: 'Sau khi xóa, dữ liệu sẽ được loại bỏ khỏi sổ theo dõi và tự động đồng bộ ngay lập tức.',
          confirmText: 'Xóa đợt thanh toán',
          confirmVariant: 'danger',
          onConfirm: async () => {
            this.payments = this.payments.filter((p) => p.id !== pay.id);
            await this.saveData();
            closeModal();
            this.showToast('Đã xóa đợt thanh toán thành công!', 'success');
            this.renderDisbursementsTab();
          }
        });
      });
    });
  }

  exportSingleContractDisbursementsToExcel(contract, paymentsList) {
    const prj = this.projects.find((p) => p.id === this.currentProjectId);
    const prjName = prj ? (prj.name || prj.id) : (this.currentProjectId || 'DuAn');
    const isGroupA = contract.group === 'A' || contract.id?.startsWith('A-');
    const partner = isGroupA ? (contract.company_a || '') : (contract.company_b || '');

    let csvContent = '\uFEFF';
    csvContent += `BẢNG THEO DÕI THU CHI HỢP ĐỒNG: ${contract.contract_no || contract.id}\r\n`;
    csvContent += `Dự án: ${prjName}\r\n`;
    csvContent += `Đối tác: ${partner}\r\n`;
    csvContent += `Thời điểm xuất: ${new Date().toLocaleString('vi-VN')}\r\n\r\n`;
    csvContent += `STT,Số ĐN,Nội dung thanh toán,Ngày TT,KL hoàn thành (VNĐ),KL chấp nhận TT (VNĐ),Đề nghị TT (VNĐ),Đã TT (VNĐ),Còn lại (VNĐ),Hóa đơn VAT,Ghi chú\r\n`;

    paymentsList.forEach((p, idx) => {
      const pRate = this.getPaymentRate(p);
      const pActVnd = Math.round((Number(p.actual_volume) || 0) * pRate);
      const pAccVnd = Math.round((Number(p.accepted_vol) || 0) * pRate);
      const pReqVnd = Math.round((Number(p.request_amount) || 0) * pRate);
      const pPaidVnd = Math.round((Number(p.paid_amount) || 0) * pRate);
      const pRemVnd = pReqVnd - pPaidVnd;
      const rawNo = String(p.payment_no || (idx + 1)).trim();
      const cleanNo = rawNo.replace(/^ĐN[-_\s]*/i, '').replace(/^DN[-_\s]*/i, '') || String(idx + 1);

      csvContent += `"${idx + 1}","${cleanNo}","${(this.getPaymentContent(p) || '').replace(/"/g, '""')}","${this.formatDate(p.payment_date)}",${pActVnd},${pAccVnd},${pReqVnd},${pPaidVnd},${pRemVnd},"${p.invoice_ref || ''}","${(p.note || '').replace(/"/g, '""')}"\r\n`;
    });

    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `Bang_Thu_Chi_${contract.contract_no || contract.id}_${new Date().toISOString().slice(0, 10)}.csv`;
    link.click();
    URL.revokeObjectURL(url);
  }

  // ==========================================
  // PHÂN HỆ NHẮC VIỆC & THEO DÕI HỒ SƠ (REMINDERS - CPMS PLUS)
  // ==========================================

  /**
   * Kiểm tra hồ sơ đã hoàn thành / kết thúc hay chưa (gồm cả Canceled, Returned)
   */
  isDocCompleted(doc) {
    if (!doc) return false;
    const raw = String(doc.status || '').trim().toLowerCase();
    const completedList = [
      'completed',
      'hoàn thành',
      'closed',
      'done',
      'accepted',
      'approved',
      'phê duyệt',
      'chấp thuận',
      'canceled',
      'cancelled',
      'hủy',
      'đã hủy',
      'returned',
      'trả lại'
    ];
    return completedList.includes(raw);
  }

  /**
   * Cập nhật số đếm badge nhắc việc trên thanh tab Reminders
   */
  updateReminderBadge() {
    const badge = document.getElementById('reminder-tab-badge');
    if (!this.documents || this.documents.length === 0) {
      if (badge) {
        badge.textContent = '0';
        badge.style.display = 'none';
      }
      return 0;
    }
    const pendingDocs = this.documents.filter((d) => !this.isDocCompleted(d));
    const count = pendingDocs.length;
    if (badge) {
      badge.textContent = count;
      badge.style.display = count > 0 ? 'inline-flex' : 'none';
    }
    window.refreshGlobalTodoPanel?.();
    return count;
  }

  /**
   * Lấy số hiệu hoặc số đợt rút gọn cho hồ sơ (chỉ hiển thị số thứ tự ngắn gọn).
   * Riêng CON của Hợp đồng chính để '—'; chỉ khi gắn với APP hoặc PKG mới hiển thị số phụ lục / gói thầu.
   */
  getDocShortSequence(doc, fallbackContract = null) {
    if (!doc) return '—';
    const cat = String(doc.category || '').trim().toUpperCase();
    const isCon = cat === 'CON' || cat === 'CONTRACT' || cat === 'HỢP ĐỒNG' || cat === 'HD';
    const targetC = fallbackContract || (this.contracts || []).find((c) => c.id === doc.contract_id);
    const contractNo = String(targetC?.contract_no || '').trim();
    const docNo = String(doc.doc_no || '').trim();
    const title = String(doc.title || '').trim();

    if (isCon) {
      const mPkg = contractNo.match(/(?:PKG|APP|PL)[.\-_ ]?(\d{1,3})$/i);
      if (mPkg) return mPkg[1].padStart(2, '0');
      const mDocPkg = docNo.match(/(?:gói\s*(?:thầu\s*)?(?:số\s*)?|phụ\s*lục\s*(?:số\s*)?|PKG|APP|PL)[.\-_ ]?(\d{1,3})/i);
      if (mDocPkg) return mDocPkg[1].padStart(2, '0');
      return '—';
    }

    // 0. Nếu là APP gắn với hợp đồng có mã dạng PKG-02, APP-07...
    if ((cat === 'APP' || cat.includes('PHỤ LỤC') || cat.includes('APPENDIX') || cat === 'PL' || cat === 'PLHD') && contractNo) {
      const mPkg = contractNo.match(/(?:PKG|APP|PL)[.\-_ ]?(\d{1,3})$/i);
      if (mPkg && !docNo) return mPkg[1].padStart(2, '0');
    }

    // 1. Nếu docNo là số thứ tự thuần hoặc kèm revision (vd: "4", "5", "001.A", "2.B") -> chuẩn hóa 3 chữ số
    const matchPureWithRev = docNo.match(/^(\d{1,4})(?:\.([A-Z]{1,2}))?$/i);
    if (matchPureWithRev) {
      const num = matchPureWithRev[1].padStart(3, '0');
      return matchPureWithRev[2] ? `${num}.${matchPureWithRev[2].toUpperCase()}` : num;
    }

    // 1b. Nếu docNo có cụm "Gói thầu số 3..." hoặc "Gói số 2..." -> trả về 03, 02
    const matchPkgNo = docNo.match(/gói\s*(?:thầu\s*)?(?:số\s*)?(\d{1,3})/i);
    if (matchPkgNo) return matchPkgNo[1].padStart(2, '0');

    // 2. Nếu là số công văn có dấu '/' ở đầu (vd: 125/CV-CHC1)
    const matchSlashHead = docNo.match(/^(\d{1,4}[A-Z]?)\//i);
    if (matchSlashHead) return matchSlashHead[1].toUpperCase();

    // 3. Số đợt ở cuối mã chuẩn CPMS hoặc mã gạch ngang (vd: ...IPC.EC.001, ...002.B, ...001.A, APP-07, PKG-02)
    const matchTail = docNo.match(/(?:\.|-)(\d{1,4})(?:[.\-]?([A-Z]{1,3}|rev\d{1,2}|R\d{1,2}))?$/i);
    if (matchTail) {
      return matchTail[2] ? `${matchTail[1]}.${matchTail[2].toUpperCase()}` : matchTail[1];
    }

    // 4. Tìm số đợt dạng .001, -001, .002.B trong chuỗi (tránh bắt nhầm năm 4 chữ số như 2024-)
    const matchNo = docNo.match(/(?:\.|-)(\d{2,3})(?:\.([A-Z]{1,2}))?(?:[^\d]|$)/i);
    if (matchNo) {
      return matchNo[2] ? `${matchNo[1]}.${matchNo[2].toUpperCase()}` : matchNo[1];
    }

    // 5. Tìm số trong tiêu đề (ví dụ: đợt 01, IPC 02, số 5)
    const matchTitle = title.match(/(?:đợt|ipc|dn|số|no\.?)\s*(\d+)/i);
    if (matchTitle) return matchTitle[1].padStart(3, '0');

    if (doc.version) return String(doc.version);
    return '—';
  }

  /**
   * Lọc danh sách hồ sơ cho Tab Reminder theo bộ lọc hiện tại
   */
  getFilteredReminderDocs() {
    if (!this.documents) return [];

    let list = [...this.documents];

    // 1. Chuẩn hóa ngày nhận cho tất cả hồ sơ nếu chưa có
    list.forEach((d) => {
      if (!d.received_date || String(d.received_date).trim() === '' || d.received_date === '—') {
        d.received_date = this.getDocReceivedDate(d);
      }
    });

    // 2. Lọc theo checkbox Show Completed
    if (!this.reminderShowCompleted) {
      list = list.filter((d) => !this.isDocCompleted(d));
    }

    // 2b. Lọc theo checkbox Chưa gán HĐ
    if (this.reminderOnlyUnassigned) {
      const contractIdSet = new Set((this.contracts || []).map((c) => c.id));
      list = list.filter((d) => {
        const cid = String(d.contract_id || '').trim();
        return !cid || cid.toUpperCase() === 'UNASSIGNED' || !contractIdSet.has(cid);
      });
    }

    // 3. Lọc theo Radio Type: ALL / IPC / OTHER
    if (this.reminderDocType === 'IPC') {
      list = list.filter((d) => {
        const cat = String(d.category || '').toUpperCase();
        const title = String(d.title || '').toUpperCase();
        const docNo = String(d.doc_no || '').toUpperCase();
        return cat.includes('IPC') || title.includes('IPC') || docNo.includes('IPC');
      });
    } else if (this.reminderDocType === 'OTHER') {
      list = list.filter((d) => {
        const cat = String(d.category || '').toUpperCase();
        const title = String(d.title || '').toUpperCase();
        const docNo = String(d.doc_no || '').toUpperCase();
        return !cat.includes('IPC') && !title.includes('IPC') && !docNo.includes('IPC');
      });
    }

    // 4. Lọc theo Category dropdown cụ thể (nếu !== 'ALL')
    if (this.reminderCategory && this.reminderCategory !== 'ALL') {
      const targetCat = this.reminderCategory.toUpperCase();
      list = list.filter((d) => String(d.category || '').toUpperCase() === targetCat);
    }

    // 5. Tìm kiếm (Search term - hỗ trợ tiếng Việt không dấu & tên công ty, kèm mở rộng hồ sơ của HĐ / APP liên kết)
    if (this.reminderSearchTerm && this.reminderSearchTerm.trim()) {
      const q = this.removeAccents(this.reminderSearchTerm.trim());
      const allContractsList = this.contracts || [];
      const contractMap = new Map(allContractsList.map((c) => [c.id, c]));

      const isDocMatchingSearch = (d) => {
        const targetC = contractMap.get(d.contract_id);
        const haystack = this.removeAccents([
          targetC?.company_b,
          targetC?.company_a,
          targetC?.company_b2,
          targetC?.code_b,
          targetC?.code_a,
          targetC?.contract_no,
          targetC?.scope_of_work,
          d.doc_no,
          d.title,
          d.status,
          d.category,
          d.issuer,
          d.recipients,
          d.notes,
          d.id,
        ].filter(Boolean).join(' '));
        return haystack.includes(q);
      };

      const directMatches = list.filter(isDocMatchingSearch);
      const directIds = new Set(directMatches.map((d) => d.id));
      const relatedContractIds = new Set();

      const addDescendants = (rootCid) => {
        const qDown = [rootCid];
        while (qDown.length > 0) {
          const cid = qDown.shift();
          if (!cid || !contractMap.has(cid)) continue;
          relatedContractIds.add(cid);
          for (const other of allContractsList) {
            if (other.parent_id === cid && !relatedContractIds.has(other.id)) {
              relatedContractIds.add(other.id);
              qDown.push(other.id);
            }
          }
        }
      };

      const expandContractRelation = (cid) => {
        if (!cid || !contractMap.has(cid)) return;
        addDescendants(cid);
        const curC = contractMap.get(cid);
        if (curC?.parent_id && contractMap.has(curC.parent_id)) {
          relatedContractIds.add(curC.parent_id);
          // Nếu là Nhóm B (thầu phụ/NCC), hiển thị luôn các phụ lục anh em cùng HĐ; Nhóm A không lan sang toàn bộ APP khác
          const parentC = contractMap.get(curC.parent_id);
          if ((parentC?.group || 'B').toUpperCase() !== 'A') {
            addDescendants(curC.parent_id);
          }
        }
      };

      // 1) Mở rộng từ tất cả HĐ/APP khớp trực tiếp từ khóa (kể cả khi HĐ đó chưa có hồ sơ hoặc các hồ sơ đều đã Completed)
      allContractsList.forEach((c) => {
        const cHaystack = this.removeAccents([
          c.company_b,
          c.company_a,
          c.company_b2,
          c.code_b,
          c.code_a,
          c.contract_no,
          c.scope_of_work,
        ].filter(Boolean).join(' '));
        if (cHaystack.includes(q)) {
          expandContractRelation(c.id);
        }
      });

      // 2) Mở rộng theo cây của các hồ sơ khớp trực tiếp (trên toàn bộ this.documents để không bị mất liên kết khi ẩn Completed)
      (this.documents || []).forEach((d) => {
        if (d.contract_id && contractMap.has(d.contract_id) && isDocMatchingSearch(d)) {
          expandContractRelation(d.contract_id);
        }
      });

      // 3) Lấy các HĐ/APP liên kết chéo trực tiếp (linked_contract_id) + con trực thuộc của chúng (không đi ngược lên cha)
      const baseIds = Array.from(relatedContractIds);
      baseIds.forEach((cid) => {
        const curC = contractMap.get(cid);
        if (curC?.linked_contract_id && contractMap.has(curC.linked_contract_id)) {
          addDescendants(curC.linked_contract_id);
        }
        for (const other of allContractsList) {
          if (other.linked_contract_id === cid) {
            addDescendants(other.id);
          }
        }
      });

      list = list.filter((d) => directIds.has(d.id) || (d.contract_id && relatedContractIds.has(d.contract_id)));
    }

    // 6. Sắp xếp: Hồ sơ chưa hoàn thành xếp lên đầu theo thời gian xử lý (received_date || start_date) mới nhất;
    // hồ sơ đã hoàn thành xếp bên dưới theo ngày hoàn thành (hoặc ngày xử lý) mới nhất
    list.sort((a, b) => {
      const compA = this.isDocCompleted(a);
      const compB = this.isDocCompleted(b);
      if (compA !== compB) return compA ? 1 : -1;

      const dateA = compA
        ? (this.getDocCompletedDate(a) || a.received_date || a.start_date)
        : (a.received_date || a.start_date);
      const dateB = compB
        ? (this.getDocCompletedDate(b) || b.received_date || b.start_date)
        : (b.received_date || b.start_date);

      const tA = this.parsePaymentDateObj(dateA)?.getTime() || 0;
      const tB = this.parsePaymentDateObj(dateB)?.getTime() || 0;
      if (tA && tB) {
        if (tA !== tB) return tB - tA;
      } else if (tA && !tB) {
        return -1;
      } else if (!tA && tB) {
        return 1;
      }
      return String(b.id || '').localeCompare(String(a.id || ''));
    });

    return list;
  }

  /**
   * Render giao diện Tab Reminders (Nhắc việc & Theo dõi hồ sơ - chuẩn CPMS Plus)
   */
  renderRemindersTab() {
    this.updateEmptyStateUI('reminder');
    if (!this.isProjectReady()) return;

    const container = document.getElementById('reminder-layout-container');
    if (!container) return;

    // Cập nhật số đếm badge
    this.updateReminderBadge();

    const allDocs = this.documents || [];
    const pendingDocs = allDocs.filter((d) => !this.isDocCompleted(d));
    const totalPending = pendingDocs.length;

    // Lấy danh mục categories duy nhất từ toàn bộ documents
    const catSet = new Set();
    allDocs.forEach((d) => {
      const c = String(d.category || '').trim().toUpperCase();
      if (c) catSet.add(c);
    });
    const categories = Array.from(catSet).sort();

    const categoriesOptionsHtml = categories
      .map(
        (c) => `<option value="${c}" ${this.reminderCategory === c ? 'selected' : ''}>${c}</option>`
      )
      .join('');

    const filteredDocs = this.getFilteredReminderDocs();

    // Xác định hồ sơ đang được chọn
    if (!this.selectedReminderDocId || !filteredDocs.some((d) => d.id === this.selectedReminderDocId)) {
      this.selectedReminderDocId = filteredDocs[0]?.id || null;
    }

    const selectedDoc = (allDocs.find((d) => d.id === this.selectedReminderDocId)) || filteredDocs[0] || null;
    const targetContract = selectedDoc ? this.contracts.find((c) => c.id === selectedDoc.contract_id) : null;
    const isOrphanDoc = Boolean(selectedDoc && !targetContract);

    // Render danh sách các dòng hồ sơ (Cột trái)
    const rowsHtml = this.buildReminderRowsHtml(filteredDocs);

    // Chuẩn bị đường link Local & link Drive cho cột chi tiết
    let locLink = '';
    let drvLink = '';
    let driveDocPath = '';

    if (selectedDoc) {
      locLink = selectedDoc.local_link || (!String(selectedDoc.file_link || '').startsWith('http') && selectedDoc.file_link) || '';
      drvLink = selectedDoc.drive_link || (String(selectedDoc.file_link || '').startsWith('http') && selectedDoc.file_link) || '';
      driveDocPath = targetContract ? this.getDriveDocPathForContract(targetContract) : '';
    }

    // 1. HTML cho Link Local + nút mở file/thư mục Local inline (ẩn text dài, hover mới hiện)
    const localLinkHtml = this.buildLocalLinkRowHtml(locLink);

    // 2. HTML cho Link Drive + nút mở file/thư mục Drive inline (ẩn text dài, hover mới hiện)
    const driveLinkHtml = this.buildDriveLinkRowHtml(selectedDoc, locLink, drvLink, driveDocPath);

    // Render toàn bộ layout 2 cột
    container.innerHTML = `
      <div class="reminder-main-grid">
        <!-- CỘT TRÁI: DANH SÁCH HỒ SƠ & BỘ LỌC -->
        <div class="reminder-left-col">
          <!-- BỘ LỌC (FILTER CARD) GỌN GÀNG, CÂN ĐỐI -->
          <div class="card reminder-filter-card">
            <div class="reminder-filter-inner">
              <!-- 1. Ô tìm kiếm bên TRÁI -->
              <div class="search-input-wrap reminder-search-wrap">
                <i class="fa-solid fa-magnifying-glass search-icon"></i>
                <input type="text" id="reminder-search-input" class="search-input" placeholder="Tìm kiếm..." value="${this.reminderSearchTerm || ''}">
                <button type="button" id="btn-clear-reminder-search" class="btn-clear-search ${this.reminderSearchTerm ? '' : 'hidden'}" title="Xóa từ khóa">
                  <i class="fa-solid fa-xmark"></i>
                </button>
              </div>

              <span class="reminder-filter-vdivider"></span>

              <!-- 2. Checkbox Show Completed -->
              <label class="reminder-checkbox-wrap" title="Tích chọn để hiển thị cả các hồ sơ đã hoàn tất / kết thúc (Approved, Accepted, Completed, Canceled, Returned)">
                <input type="checkbox" id="reminder-filter-show-completed" ${this.reminderShowCompleted ? 'checked' : ''}>
                <span>Show Completed</span>
              </label>

              <span class="reminder-filter-vdivider"></span>

              <!-- 2b. Checkbox Chưa gán HĐ -->
              <label class="reminder-checkbox-wrap" title="Chỉ hiển thị các hồ sơ chưa gán vào Hợp đồng / Phụ lục nào">
                <input type="checkbox" id="reminder-filter-unassigned" ${this.reminderOnlyUnassigned ? 'checked' : ''}>
                <span>Chưa gán HĐ</span>
              </label>

              <span class="reminder-filter-vdivider"></span>

              <!-- 3. Radio Buttons -->
              <div class="reminder-radio-group">
                <label class="reminder-radio-label" title="Tất cả hồ sơ (All Documents)">
                  <input type="radio" name="reminder-doc-type-radio" value="ALL" ${this.reminderDocType === 'ALL' ? 'checked' : ''}>
                  <span>Tất cả</span>
                </label>
                <label class="reminder-radio-label" title="Chỉ hồ sơ thanh toán đợt (Interim Payment Certificate)">
                  <input type="radio" name="reminder-doc-type-radio" value="IPC" ${this.reminderDocType === 'IPC' ? 'checked' : ''}>
                  <span>IPC</span>
                </label>
                <label class="reminder-radio-label" title="Các loại tài liệu khác (Other Documents)">
                  <input type="radio" name="reminder-doc-type-radio" value="OTHER" ${this.reminderDocType === 'OTHER' ? 'checked' : ''}>
                  <span>Khác</span>
                </label>
              </div>

              <span class="reminder-filter-vdivider"></span>

              <!-- 4. Dropdown chọn Loại bên PHẢI -->
              <select id="reminder-filter-category" class="form-control reminder-category-select" title="Lọc theo loại hồ sơ">
                <option value="ALL">Tất cả loại</option>
                ${categoriesOptionsHtml}
              </select>

              <button type="button" id="btn-reset-reminder-filters" class="button button-outline button-sm btn-reset-filters reminder-reset-btn" title="Đặt lại bộ lọc Reminder về mặc định">
                <i class="fa-solid fa-rotate-left"></i> Reset
              </button>
            </div>
          </div>

          <!-- BẢNG DANH SÁCH (TABLE CARD) -->
          <div class="card reminder-table-card">
            <div class="reminder-table-scroll-wrap">
              <table class="data-table reminder-data-table">
                <thead>
                  <tr>
                    <th style="text-align: center; width: 42px;">STT</th>
                    <th style="text-align: left; width: 190px; max-width: 205px;">HĐ / Đối tác</th>
                    <th style="text-align: center; width: 58px;">Type</th>
                    <th style="text-align: center; width: 84px;">Số đợt/hiệu</th>
                    <th style="text-align: center; width: 86px;">Ngày nhận</th>
                    <th style="text-align: center; width: 86px;">Ngày HT</th>
                    <th style="text-align: center; width: 98px;">Tình trạng</th>
                  </tr>
                </thead>
                <tbody id="reminder-table-tbody">
                  ${rowsHtml}
                </tbody>
              </table>
            </div>

            <!-- FOOTER DANH SÁCH -->
            <div class="reminder-list-footer">
              <div class="reminder-pending-count-text">
                ${this.buildReminderFooterCountHtml(totalPending, filteredDocs, allDocs)}
              </div>
              <div class="reminder-footer-hint">
                <i class="fa-solid fa-circle-info"></i> Nhấp đúp vào dòng để mở chi tiết hợp đồng
              </div>
            </div>
          </div>
        </div>

        <!-- CỘT PHẢI: KHUNG CHI TIẾT HỒ SƠ (REMINDER DETAIL CARD - CPMS PLUS) -->
        <div class="reminder-right-col" id="reminder-right-col">
          <div class="card reminder-detail-card">
            <!-- HEADER CHI TIẾT -->
            <div class="reminder-detail-header">
              <div class="reminder-detail-title-box">
                ${
                  isOrphanDoc
                    ? `<span class="badge" style="background: #fee2e2; color: #b91c1c; border: 1px solid #fecaca;">CHƯA GÁN HĐ</span>`
                    : `<span class="badge ${targetContract?.group === 'B' ? 'badge-warning' : 'badge-primary'}">GROUP ${targetContract?.group || 'A'}</span>`
                }
                <span class="reminder-detail-contract-no">
                  ${
                    targetContract?.contract_no ||
                    (selectedDoc
                      ? selectedDoc.contract_id
                        ? `Mã tham chiếu: ${selectedDoc.contract_id}`
                        : 'Chưa gắn hợp đồng / phụ lục'
                      : 'Chưa chọn hồ sơ')
                  }
                </span>
              </div>
              <div>${selectedDoc ? this.getDocumentStatusBadgeHtml(selectedDoc.status) : ''}</div>
            </div>

            <!-- NỘI DUNG CHI TIẾT -->
            ${
              selectedDoc
                ? `
              <div class="reminder-detail-fields">
                <div class="reminder-field-row">
                  <div class="reminder-field-label">Party B</div>
                  <div class="reminder-field-value"><strong>${targetContract?.company_b || targetContract?.company_a || '—'}</strong></div>
                </div>

                <div class="reminder-field-row">
                  <div class="reminder-field-label">Scope</div>
                  <div class="reminder-field-value">${targetContract?.scope_of_work || '—'}</div>
                </div>

                <div class="reminder-field-row">
                  <div class="reminder-field-label">Type</div>
                  <div class="reminder-field-value">
                    ${this.getDocumentCategoryBadgeHtml(selectedDoc.category)}
                  </div>
                </div>

                <div class="reminder-field-row">
                  <div class="reminder-field-label">Name</div>
                  <div class="reminder-field-value reminder-field-name"><strong>${selectedDoc.title || selectedDoc.name || '—'}</strong></div>
                </div>

                <div class="reminder-field-row">
                  <div class="reminder-field-label">Document Number</div>
                  <div class="reminder-field-value font-mono"><strong>${selectedDoc.doc_no || selectedDoc.id || '—'}</strong></div>
                </div>

                <div class="reminder-field-row">
                  <div class="reminder-field-label">Status</div>
                  <div class="reminder-field-value">${this.getDocumentStatusBadgeHtml(selectedDoc.status)}</div>
                </div>

                <div class="reminder-field-row">
                  <div class="reminder-field-label">Processed Date</div>
                  <div class="reminder-field-value">${this.formatDate(this.getDocReceivedDate(selectedDoc, targetContract))}</div>
                </div>

                <div class="reminder-field-row">
                  <div class="reminder-field-label">Attachments</div>
                  <div class="reminder-field-value">${this.formatAttachmentsHtml(selectedDoc.supporting_docs, false)}</div>
                </div>

                <div class="reminder-field-row">
                  <div class="reminder-field-label">Version</div>
                  <div class="reminder-field-value">${selectedDoc.version || '1'}</div>
                </div>

                <div class="reminder-field-row">
                  <div class="reminder-field-label">Note</div>
                  <div class="reminder-field-value reminder-field-note">${selectedDoc.notes || selectedDoc.note || '—'}</div>
                </div>

                <!-- LINK LOCAL (MÁY TÍNH) -->
                <div class="reminder-field-row">
                  <div class="reminder-field-label">
                    <i class="fa-solid fa-laptop" style="color: #475569; margin-right: 2px;"></i> Link Local
                  </div>
                  <div class="reminder-field-value reminder-field-link">${localLinkHtml}</div>
                </div>

                <!-- LINK GOOGLE DRIVE -->
                <div class="reminder-field-row">
                  <div class="reminder-field-label">
                    <i class="fa-brands fa-google-drive" style="color: #0284c7; margin-right: 2px;"></i> Link Drive
                  </div>
                  <div class="reminder-field-value reminder-field-link">${driveLinkHtml}</div>
                </div>

                <!-- PHIẾU KIỂM TRA HS & PHIẾU GIAO NHẬN CỦA HỒ SƠ ĐANG CHỌN -->
                <div class="reminder-field-row">
                  <div class="reminder-field-label">
                    <i class="fa-solid fa-file-signature" style="color: #059669; margin-right: 2px;"></i> Phiếu đính kèm
                  </div>
                  <div class="reminder-field-value">${this.buildSelectedDocSheetsHtml(selectedDoc)}</div>
                </div>
              </div>

              <!-- FOOTER THAO TÁC (ACTIONS) -->
              <div class="reminder-detail-actions ${isOrphanDoc ? 'is-orphan-actions' : ''}" style="display: grid; grid-template-columns: repeat(${isOrphanDoc ? 3 : 4}, minmax(0, 1fr)); gap: 8px; width: 100%;">
                <button type="button" id="btn-reminder-goto" class="button button-primary" ${isOrphanDoc ? 'disabled style="opacity: 0.5; cursor: not-allowed; justify-content: center; white-space: nowrap; padding: 7px 6px;"' : 'style="justify-content: center; white-space: nowrap; padding: 7px 6px;"'} title="${isOrphanDoc ? 'Tài liệu chưa gắn hợp đồng, vui lòng gán hợp đồng trước' : 'Mở chi tiết Hợp đồng và trỏ đến hồ sơ này'}">
                  <i class="fa-solid fa-arrow-up-right-from-square"></i> Mở HS
                </button>
                <button type="button" id="btn-reminder-edit-doc" class="button button-outline" style="color: #4f46e5; border-color: #c7d2fe; background: #eef2ff; justify-content: center; white-space: nowrap; padding: 7px 6px;" title="Sửa trực tiếp thông tin hồ sơ này">
                  <i class="fa-solid fa-pen-to-square"></i> Sửa HS
                </button>
                <button type="button" id="btn-reminder-comment-sheet" class="button button-outline" style="color: #059669; border-color: #a7f3d0; background: #ecfdf5; justify-content: center; white-space: nowrap; padding: 7px 6px;" title="Lập Phiếu kiểm tra hồ sơ (Bản nhận xét / Comment Sheet)">
                  <i class="fa-solid fa-file-circle-check"></i> P. KTra HS
                </button>
                <button type="button" id="btn-reminder-transmittal" class="button button-outline" style="color: #0284c7; border-color: #bae6fd; background: #f0f9ff; justify-content: center; white-space: nowrap; padding: 7px 6px;" title="Lập & quản lý Phiếu giao nhận (Biên bản chuyển giao hồ sơ)">
                  <i class="fa-solid fa-paper-plane"></i> P. Giao Nhận
                </button>
                ${
                  isOrphanDoc
                    ? `
                  <button type="button" id="btn-reminder-assign-contract" class="button button-outline btn-reminder-assign-contract" style="justify-content: center; white-space: nowrap; padding: 7px 6px;" title="Gán tài liệu này vào một Hợp đồng hoặc Phụ lục hiện có">
                    <i class="fa-solid fa-link"></i> Gán HĐ
                  </button>
                  <button type="button" id="btn-reminder-delete-orphan" class="button button-outline btn-reminder-delete-orphan" style="justify-content: center; white-space: nowrap; padding: 7px 6px;" title="Xóa vĩnh viễn tài liệu chưa gắn hợp đồng này">
                    <i class="fa-solid fa-trash-can"></i> Xóa
                  </button>
                `
                    : ''
                }
              </div>
            `
                : `
              <div style="text-align: center; padding: 60px 20px; color: var(--text-muted);">
                <i class="fa-regular fa-folder-open" style="font-size: 2.5rem; color: #cbd5e1; margin-bottom: 12px; display: block;"></i>
                Chọn một hồ sơ trong danh sách bên trái để xem chi tiết.
              </div>
            `
            }
          </div>
          ${selectedDoc ? this.buildReminderHistoryCardHtml(selectedDoc) : ''}
        </div>
      </div>
    `;

    // Gắn sự kiện cho các thành phần điều khiển
    this.bindReminderEvents(filteredDocs, selectedDoc, targetContract, locLink, drvLink, driveDocPath);
  }

  /**
   * Gắn sự kiện tương tác cho Tab Reminders
   */
  bindReminderEvents(filteredDocs, selectedDoc, targetContract, locLink = '', drvLink = '', driveDocPath = '') {
    const container = document.getElementById('reminder-layout-container');
    if (!container) return;

    this.bindReminderRowEvents(container);
    this.bindReminderDetailEvents(selectedDoc, targetContract, locLink, drvLink, driveDocPath);
    this.bindReminderFilterEvents(container);
    if (this._scrollReminderToSelected) {
      this._scrollReminderToSelected = false;
      requestAnimationFrame(() => {
        const selRow = container.querySelector('.reminder-table-row.selected');
        if (selRow) selRow.scrollIntoView({ behavior: 'smooth', block: 'center' });
      });
    }
  }

  bindReminderRowEvents(container = document.getElementById('reminder-layout-container')) {
    if (!container) return;
    container.querySelectorAll('.reminder-table-row').forEach((row) => {
      row.addEventListener('click', () => {
        const docId = row.getAttribute('data-doc-id');
        if (docId && docId !== this.selectedReminderDocId) {
          container.querySelectorAll('.reminder-table-row.selected').forEach((r) => r.classList.remove('selected'));
          row.classList.add('selected');
          this.selectedReminderDocId = docId;
          this.updateReminderDetailOnly();
        }
      });

      row.addEventListener('dblclick', () => {
        const docId = row.getAttribute('data-doc-id');
        const doc = (this.documents || []).find((d) => d.id === docId);
        if (doc) {
          this.handleReminderGoTo(doc);
        }
      });
    });
  }

  updateReminderDetailOnly() {
    const rightCol = document.getElementById('reminder-right-col');
    if (!rightCol) return;

    const allDocs = this.documents || [];
    const filteredDocs = this.getFilteredReminderDocs();
    const selectedDoc = allDocs.find((d) => d.id === this.selectedReminderDocId) || filteredDocs[0] || null;
    const targetContract = selectedDoc ? this.contracts.find((c) => c.id === selectedDoc.contract_id) : null;
    const isOrphanDoc = Boolean(selectedDoc && !targetContract);

    let locLink = '';
    let drvLink = '';
    let driveDocPath = '';
    if (selectedDoc) {
      locLink = selectedDoc.local_link || (!String(selectedDoc.file_link || '').startsWith('http') && selectedDoc.file_link) || '';
      drvLink = selectedDoc.drive_link || (String(selectedDoc.file_link || '').startsWith('http') && selectedDoc.file_link) || '';
      driveDocPath = targetContract ? this.getDriveDocPathForContract(targetContract) : '';
    }

    const localLinkHtml = this.buildLocalLinkRowHtml(locLink);

    const driveLinkHtml = this.buildDriveLinkRowHtml(selectedDoc, locLink, drvLink, driveDocPath);

    rightCol.innerHTML = `
      <div class="card reminder-detail-card">
        <div class="reminder-detail-header">
          <div class="reminder-detail-title-box">
            ${
              isOrphanDoc
                ? `<span class="badge" style="background: #fee2e2; color: #b91c1c; border: 1px solid #fecaca;">CHƯA GÁN HĐ</span>`
                : `<span class="badge ${targetContract?.group === 'B' ? 'badge-warning' : 'badge-primary'}">GROUP ${targetContract?.group || 'A'}</span>`
            }
            <span class="reminder-detail-contract-no">
              ${
                targetContract?.contract_no ||
                (selectedDoc
                  ? selectedDoc.contract_id
                    ? `Mã tham chiếu: ${selectedDoc.contract_id}`
                    : 'Chưa gắn hợp đồng / phụ lục'
                  : 'Chưa chọn hồ sơ')
              }
            </span>
          </div>
          <div>${selectedDoc ? this.getDocumentStatusBadgeHtml(selectedDoc.status) : ''}</div>
        </div>
        ${
          selectedDoc
            ? `
          <div class="reminder-detail-fields">
            <div class="reminder-field-row">
              <div class="reminder-field-label">Party B</div>
              <div class="reminder-field-value"><strong>${targetContract?.company_b || targetContract?.company_a || '—'}</strong></div>
            </div>
            <div class="reminder-field-row">
              <div class="reminder-field-label">Scope</div>
              <div class="reminder-field-value">${targetContract?.scope_of_work || '—'}</div>
            </div>
            <div class="reminder-field-row">
              <div class="reminder-field-label">Type</div>
              <div class="reminder-field-value">${this.getDocumentCategoryBadgeHtml(selectedDoc.category)}</div>
            </div>
            <div class="reminder-field-row">
              <div class="reminder-field-label">Name</div>
              <div class="reminder-field-value reminder-field-name"><strong>${selectedDoc.title || selectedDoc.name || '—'}</strong></div>
            </div>
            <div class="reminder-field-row">
              <div class="reminder-field-label">Document Number</div>
              <div class="reminder-field-value font-mono"><strong>${selectedDoc.doc_no || selectedDoc.id || '—'}</strong></div>
            </div>
            <div class="reminder-field-row">
              <div class="reminder-field-label">Status</div>
              <div class="reminder-field-value">${this.getDocumentStatusBadgeHtml(selectedDoc.status)}</div>
            </div>
            <div class="reminder-field-row">
              <div class="reminder-field-label">Processed Date</div>
              <div class="reminder-field-value">${this.formatDate(this.getDocReceivedDate(selectedDoc, targetContract))}</div>
            </div>
            <div class="reminder-field-row">
              <div class="reminder-field-label">Attachments</div>
              <div class="reminder-field-value">${this.formatAttachmentsHtml(selectedDoc.supporting_docs, false)}</div>
            </div>
            <div class="reminder-field-row">
              <div class="reminder-field-label">Version</div>
              <div class="reminder-field-value">${selectedDoc.version || '1'}</div>
            </div>
            <div class="reminder-field-row">
              <div class="reminder-field-label">Note</div>
              <div class="reminder-field-value reminder-field-note">${selectedDoc.notes || selectedDoc.note || '—'}</div>
            </div>
            <div class="reminder-field-row">
              <div class="reminder-field-label"><i class="fa-solid fa-laptop" style="color: #475569; margin-right: 2px;"></i> Link Local</div>
              <div class="reminder-field-value reminder-field-link">${localLinkHtml}</div>
            </div>
            <div class="reminder-field-row">
              <div class="reminder-field-label"><i class="fa-brands fa-google-drive" style="color: #0284c7; margin-right: 2px;"></i> Link Drive</div>
              <div class="reminder-field-value reminder-field-link">${driveLinkHtml}</div>
            </div>
            <div class="reminder-field-row">
              <div class="reminder-field-label"><i class="fa-solid fa-file-signature" style="color: #059669; margin-right: 2px;"></i> Phiếu đính kèm</div>
              <div class="reminder-field-value">${this.buildSelectedDocSheetsHtml(selectedDoc)}</div>
            </div>
          </div>
          <div class="reminder-detail-actions ${isOrphanDoc ? 'is-orphan-actions' : ''}" style="display: grid; grid-template-columns: repeat(${isOrphanDoc ? 3 : 4}, minmax(0, 1fr)); gap: 8px; width: 100%;">
            <button type="button" id="btn-reminder-goto" class="button button-primary" ${isOrphanDoc ? 'disabled style="opacity: 0.5; cursor: not-allowed; justify-content: center; white-space: nowrap; padding: 7px 6px;"' : 'style="justify-content: center; white-space: nowrap; padding: 7px 6px;"'} title="${isOrphanDoc ? 'Tài liệu chưa gắn hợp đồng, vui lòng gán hợp đồng trước' : 'Mở chi tiết Hợp đồng và trỏ đến hồ sơ này'}">
              <i class="fa-solid fa-arrow-up-right-from-square"></i> Mở HS
            </button>
            <button type="button" id="btn-reminder-edit-doc" class="button button-outline" style="color: #4f46e5; border-color: #c7d2fe; background: #eef2ff; justify-content: center; white-space: nowrap; padding: 7px 6px;" title="Sửa trực tiếp thông tin hồ sơ này">
              <i class="fa-solid fa-pen-to-square"></i> Sửa HS
            </button>
            <button type="button" id="btn-reminder-comment-sheet" class="button button-outline" style="color: #059669; border-color: #a7f3d0; background: #ecfdf5; justify-content: center; white-space: nowrap; padding: 7px 6px;" title="Lập Phiếu kiểm tra hồ sơ (Bản nhận xét / Comment Sheet)">
              <i class="fa-solid fa-file-circle-check"></i> P. KTra HS
            </button>
            <button type="button" id="btn-reminder-transmittal" class="button button-outline" style="color: #0284c7; border-color: #bae6fd; background: #f0f9ff; justify-content: center; white-space: nowrap; padding: 7px 6px;" title="Lập & quản lý Phiếu giao nhận (Biên bản chuyển giao hồ sơ)">
              <i class="fa-solid fa-paper-plane"></i> P. Giao Nhận
            </button>
            ${
              isOrphanDoc
                ? `
              <button type="button" id="btn-reminder-assign-contract" class="button button-outline btn-reminder-assign-contract" style="justify-content: center; white-space: nowrap; padding: 7px 6px;" title="Gán tài liệu này vào một Hợp đồng hoặc Phụ lục hiện có">
                <i class="fa-solid fa-link"></i> Gán HĐ
              </button>
              <button type="button" id="btn-reminder-delete-orphan" class="button button-outline btn-reminder-delete-orphan" style="justify-content: center; white-space: nowrap; padding: 7px 6px;" title="Xóa vĩnh viễn tài liệu chưa gắn hợp đồng này">
                <i class="fa-solid fa-trash-can"></i> Xóa
              </button>
            `
                : ''
            }
          </div>
        `
            : `
          <div style="text-align: center; padding: 60px 20px; color: var(--text-muted);">
            <i class="fa-regular fa-folder-open" style="font-size: 2.5rem; color: #cbd5e1; margin-bottom: 12px; display: block;"></i>
            Chọn một hồ sơ trong danh sách bên trái để xem chi tiết.
          </div>
        `
        }
      </div>
      ${selectedDoc ? this.buildReminderHistoryCardHtml(selectedDoc) : ''}
    `;

    this.bindReminderDetailEvents(selectedDoc, targetContract, locLink, drvLink, driveDocPath);
  }

  getDocProcessSteps() {
    return [
      { key: 'soft_received', label: 'Nhận file mềm', icon: 'fa-file-arrow-down', color: '#0284c7' },
      { key: 'hard_received', label: 'Nhận bản cứng', icon: 'fa-file-signature', color: '#7c3aed' },
      { key: 'checking_qty', label: 'Đang KT KL', icon: 'fa-calculator', color: '#6366f1' },
      { key: 'request_revision', label: 'Đang YC sửa', icon: 'fa-rotate-left', color: '#e11d48' },
      { key: 'sent_tb', label: 'Chuyển trưởng ban', icon: 'fa-user-tie', color: '#d97706' },
      { key: 'sent_tvgs', label: 'Chuyển TVGS', icon: 'fa-paper-plane', color: '#0891b2' },
      { key: 'bdh_confirmed', label: 'BĐH đã xác nhận', icon: 'fa-circle-check', color: '#16a34a' },
      { key: 'tvgs_confirmed', label: 'TVGS đã xác nhận', icon: 'fa-stamp', color: '#059669' },
      { key: 'transferred_next_step', label: 'Chuyển/Trả HS chuyển bước', icon: 'fa-share-from-square', color: '#2563eb' },
    ];
  }

  formatHistoryTimestamp(isoStr) {
    if (!isoStr) return '—';
    const d = new Date(isoStr);
    if (Number.isNaN(d.getTime())) return String(isoStr);
    const hh = String(d.getHours()).padStart(2, '0');
    const mi = String(d.getMinutes()).padStart(2, '0');
    const dd = String(d.getDate()).padStart(2, '0');
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    const yyyy = d.getFullYear();
    return `${hh}:${mi} — ${dd}/${mm}/${yyyy}`;
  }

  toDateTimeLocalInput(isoStr) {
    const d = isoStr ? new Date(isoStr) : new Date();
    if (Number.isNaN(d.getTime())) return '';
    const yyyy = d.getFullYear();
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    const dd = String(d.getDate()).padStart(2, '0');
    const hh = String(d.getHours()).padStart(2, '0');
    const mi = String(d.getMinutes()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}T${hh}:${mi}`;
  }

  buildReminderHistoryCardHtml(doc) {
    const steps = this.getDocProcessSteps();
    const stepMap = new Map(steps.map((s) => [s.key, s]));
    const history = Array.isArray(doc?.process_history) ? [...doc.process_history] : [];
    history.sort((a, b) => new Date(b.timestamp || 0).getTime() - new Date(a.timestamp || 0).getTime());
    const latestKey = history[0]?.key || '';

    return `
      <div class="reminder-history-card" id="reminder-history-card">
        <div class="reminder-history-header">
          <div class="reminder-history-title">
            <i class="fa-solid fa-clock-rotate-left" style="color: var(--primary);"></i>
            <span>Tiến độ & Lịch sử hồ sơ</span>
          </div>
          <span class="reminder-history-count">${history.length} mốc</span>
        </div>

        <div class="reminder-step-grid">
          ${steps.map((step) => {
            const isCurrent = step.key === latestKey;
            return `
              <button
                type="button"
                class="reminder-step-btn ${isCurrent ? 'is-done' : ''}"
                data-step-key="${step.key}"
                style="--step-color: ${step.color};"
                title="Ghi nhận mốc: ${step.label}"
              >
                <i class="fa-solid ${isCurrent ? 'fa-check' : step.icon}"></i>
                <span>${step.label}</span>
              </button>
            `;
          }).join('')}
        </div>

        <div class="reminder-history-list" id="reminder-history-list">
          ${
            history.length === 0
              ? `<div class="reminder-history-empty">Chưa có lịch sử xử lý. Bấm các bước phía trên để lưu mốc ngày giờ.</div>`
              : history.map((item) => {
                  const meta = stepMap.get(item.key);
                  const color = meta?.color || '#64748b';
                  const icon = meta?.icon || 'fa-circle-dot';
                  return `
                    <div class="reminder-history-item" data-history-id="${item.id}">
                      <div class="reminder-history-dot" style="background: ${color};"></div>
                      <div class="reminder-history-info">
                        <div class="reminder-history-label">
                          <i class="fa-solid ${icon}" style="color: ${color}; font-size: 0.72rem;"></i>
                          <span>${this.escapeHtml(item.label || meta?.label || item.key)}</span>
                        </div>
                        <div class="reminder-history-time" data-time-display="${item.id}">${this.formatHistoryTimestamp(item.timestamp)}</div>
                      </div>
                      <div class="reminder-history-item-actions">
                        <button type="button" class="btn-hist-icon btn-edit-doc-history" data-history-id="${item.id}" title="Chỉnh sửa ngày giờ">
                          <i class="fa-solid fa-pen"></i>
                        </button>
                        <button type="button" class="btn-hist-icon btn-del-doc-history" data-history-id="${item.id}" title="Xóa mốc này">
                          <i class="fa-solid fa-xmark"></i>
                        </button>
                      </div>
                    </div>
                  `;
                }).join('')
          }
        </div>
      </div>
    `;
  }

  buildSelectedDocSheetsHtml(selectedDoc) {
    if (!selectedDoc) return '—';
    const docNoNorm = String(selectedDoc.doc_no || '').trim().toLowerCase();
    const matchText = (val) => docNoNorm && String(val || '').toLowerCase().includes(docNoNorm);

    const csMatches = (this.documents || []).filter((d) => {
      if (!d || !d.commentSheet || typeof d.commentSheet !== 'object') return false;
      if (d.id === selectedDoc.id) return true;
      if (d.commentSheet.sourceDocId === selectedDoc.id || d.source_doc_id === selectedDoc.id) return true;
      if (d.contract_id === selectedDoc.contract_id && docNoNorm) {
        const subs = Array.isArray(d.commentSheet.submissions) ? d.commentSheet.submissions : [];
        if (subs.some((s) => matchText(s?.refNo) || matchText(s?.title))) return true;
      }
      return false;
    });

    const trMatches = (this.documents || []).filter((d) => {
      if (!d || !d.transmittalSheet || typeof d.transmittalSheet !== 'object') return false;
      if (d.id === selectedDoc.id) return true;
      if (d.transmittalSheet.sourceDocId === selectedDoc.id || d.source_doc_id === selectedDoc.id) return true;
      if (d.contract_id === selectedDoc.contract_id && docNoNorm) {
        const items = Array.isArray(d.transmittalSheet.items) ? d.transmittalSheet.items : [];
        if (items.some((it) => matchText(it?.refNo) || matchText(it?.description))) return true;
      }
      return false;
    });

    if (csMatches.length === 0 && trMatches.length === 0) {
      return '<span style="color: var(--text-muted); font-size: 0.79rem;">Chưa có phiếu kiểm tra / giao nhận cho hồ sơ này</span>';
    }

    const pills = [];
    csMatches.forEach((d) => {
      const cs = d.commentSheet;
      const dt = cs.issueDate ? this.formatDate(cs.issueDate) : '';
      const scanBadge = cs.scanFile?.name ? ' · <span style="color:#047857;">✓ Scan</span>' : '';
      pills.push(`
        <button type="button" class="reminder-doc-cs-pill" data-doc-id="${d.id}" title="Bấm để mở Phiếu kiểm tra hồ sơ (${cs.refNo || ''})"
          style="display:inline-flex; align-items:center; gap:5px; padding:3px 9px; border-radius:6px; border:1px solid #a7f3d0; background:#ecfdf5; color:#065f46; font-size:0.76rem; font-weight:600; cursor:pointer;">
          <i class="fa-solid fa-file-circle-check" style="color:#059669;"></i>
          <span>P.KTra:</span>
          <span class="font-mono" style="font-weight:700;">${cs.refNo || 'Chưa có số'}</span>
          ${dt ? `<span style="opacity:0.78;">(${dt})</span>` : ''}
          ${scanBadge}
        </button>
      `);
    });

    trMatches.forEach((d) => {
      const tr = d.transmittalSheet;
      const dt = tr.issueDate ? this.formatDate(tr.issueDate) : '';
      const partner = tr.partyBCode ? `[${tr.partyBCode}] ` : '';
      const scanBadge = tr.scanFile?.name ? ' · <span style="color:#0369a1;">✓ Scan</span>' : '';
      pills.push(`
        <button type="button" class="reminder-doc-tr-pill" data-doc-id="${d.id}" title="Bấm để mở Phiếu giao nhận (${tr.refNo || ''} — ${tr.toCompany || ''})"
          style="display:inline-flex; align-items:center; gap:5px; padding:3px 9px; border-radius:6px; border:1px solid #bae6fd; background:#f0f9ff; color:#075985; font-size:0.76rem; font-weight:600; cursor:pointer;">
          <i class="fa-solid fa-paper-plane" style="color:#0284c7;"></i>
          <span>P.Giao nhận:</span>
          <span class="font-mono" style="font-weight:700;">${partner}${tr.refNo || 'Chưa có số'}</span>
          ${dt ? `<span style="opacity:0.78;">(${dt})</span>` : ''}
          ${scanBadge}
        </button>
      `);
    });

    return `<div style="display:flex; flex-wrap:wrap; gap:6px; align-items:center;">${pills.join('')}</div>`;
  }

  buildReminderRowsHtml(filteredDocs) {
    if (!filteredDocs || filteredDocs.length === 0) {
      return `<tr><td colspan="7" style="text-align: center; padding: 40px 16px; color: var(--text-muted);">
          <i class="fa-solid fa-clipboard-check" style="font-size: 2rem; color: #10b981; margin-bottom: 8px; display: block;"></i>
          Không có hồ sơ nào cần xử lý trong bộ lọc hiện tại.
        </td></tr>`;
    }
    return filteredDocs
      .map((d, idx) => {
        const c = this.contracts.find((item) => item.id === d.contract_id);
        const isRowOrphan = !c;
        const partyBText = c?.company_b || c?.company_a || '[Chưa gắn hợp đồng]';
        const isGroupA = c ? (c.group === 'A' || String(c.id || '').startsWith('A-')) : false;
        const partyCode = c
          ? (isGroupA
            ? (c.code_b || c.code_a || c.company_code || this.getCompanyCodeByName(partyBText, 'A'))
            : (c.code_b || c.company_code || this.getCompanyCodeByName(partyBText, 'B')))
          : '';
        const partyBHtml = isRowOrphan
          ? `<span style="color: #dc2626; font-weight: 600;">[Chưa gắn hợp đồng]</span>`
          : (partyCode
            ? `<span style="color: ${this.getCompanyCodeColor(partyCode)}; font-weight: 800; letter-spacing: 0.02em;">${partyCode}</span>`
            : partyBText);
        const contractSub = c?.contract_no || (d.contract_id ? `Mã cũ: ${d.contract_id}` : 'Không có mã HĐ');
        const shortSeq = this.getDocShortSequence(d, c);
        const recDate = this.formatDate(this.getDocReceivedDate(d, c));
        const rawCompleted = this.getDocCompletedDate(d, c);
        const completedDate = rawCompleted ? this.formatDate(rawCompleted) : '—';
        const isSelected = d.id === this.selectedReminderDocId;
        const groupClass = isRowOrphan ? '' : (isGroupA ? 'is-group-a' : 'is-group-b');

        return `
          <tr class="reminder-table-row ${groupClass} ${isSelected ? 'selected' : ''}" data-doc-id="${d.id}" style="cursor: pointer;">
            <td style="text-align: center; font-weight: 600; color: var(--text-muted); font-size: 0.8rem;">${idx + 1}</td>
            <td class="reminder-col-party" style="max-width: 205px;" title="${contractSub} — ${partyBText}">
              <div class="reminder-party-cell" style="max-width: 195px;">
                <span class="reminder-contract-sub">${contractSub}</span>
                <span class="reminder-party-name">${partyBHtml}</span>
              </div>
            </td>
            <td style="text-align: center; white-space: nowrap;">
              ${this.getDocumentCategoryBadgeHtml(d.category)}
            </td>
            <td style="text-align: center; white-space: nowrap;">
              ${shortSeq === '—'
                ? '<span style="color: #94a3b8;">—</span>'
                : (() => {
                    const parts = String(shortSeq).split('.');
                    const mainPart = parts[0];
                    const revPart = parts.slice(1).join('.');
                    return `<span style="display: inline-flex; align-items: center; padding: 2px 8px; border-radius: 6px; background: #eff6ff; border: 1px solid #bfdbfe; color: #1d4ed8; font-family: var(--font-mono, monospace); font-size: 0.84rem; font-weight: 800; letter-spacing: 0.02em;">${mainPart}${revPart ? `<span style="color: #d97706;">.${revPart}</span>` : ''}</span>`;
                  })()}
            </td>
            <td style="text-align: center; white-space: nowrap; font-size: 0.8rem; color: #475569;">
              ${recDate}
            </td>
            <td style="text-align: center; white-space: nowrap; font-size: 0.8rem; color: ${rawCompleted ? '#0f766e' : '#94a3b8'}; font-weight: ${rawCompleted ? '600' : '400'};">
              ${completedDate}
            </td>
            <td style="text-align: center; white-space: nowrap;">
              ${this.getDocumentStatusBadgeHtml(d.status)}
            </td>
          </tr>
        `;
      })
      .join('');
  }

  buildReminderFooterCountHtml(totalPending, filteredDocs, allDocs) {
    let extraHtml = '';
    if (this.reminderShowCompleted) {
      const completedInFiltered = filteredDocs.filter((d) => this.isDocCompleted(d)).length;
      extraHtml = `<span style="font-size: 0.8rem; color: var(--text-muted); margin-left: 8px;">(Hoàn thành: <strong style="color: var(--success);">${completedInFiltered} / ${filteredDocs.length}</strong> hồ sơ)</span>`;
    } else if (this.reminderOnlyUnassigned) {
      extraHtml = `<span style="font-size: 0.8rem; color: var(--text-muted); margin-left: 8px;">(Đang hiện ${filteredDocs.length} / ${allDocs.length} hồ sơ)</span>`;
    }
    return `
      Pending [All]: <strong id="reminder-pending-number" class="text-primary" style="font-size: 1.05rem;">${totalPending}</strong> document(s)
      ${extraHtml}
    `;
  }

  /**
   * Chỉ cập nhật lại tbody bảng và cột chi tiết khi tìm kiếm/lọc (giữ nguyên ô input tìm kiếm & focus)
   */
  refreshReminderListAndDetail() {
    const tbody = document.getElementById('reminder-table-tbody');
    if (!tbody) {
      this.renderRemindersTab();
      return;
    }

    const allDocs = this.documents || [];
    const totalPending = allDocs.filter((d) => !this.isDocCompleted(d)).length;
    const filteredDocs = this.getFilteredReminderDocs();

    if (!this.selectedReminderDocId || !filteredDocs.some((d) => d.id === this.selectedReminderDocId)) {
      this.selectedReminderDocId = filteredDocs[0]?.id || null;
    }

    tbody.innerHTML = this.buildReminderRowsHtml(filteredDocs);

    const countEl = document.querySelector('.reminder-pending-count-text');
    if (countEl) {
      countEl.innerHTML = this.buildReminderFooterCountHtml(totalPending, filteredDocs, allDocs);
    }

    this.bindReminderRowEvents();
    this.updateReminderDetailOnly();
  }

  formatAttachmentsHtml(rawStr, compact = false) {
    const raw = String(rawStr || '').trim();
    if (!raw) return '<span style="color: #94a3b8;">—</span>';
    const parts = raw.split(/[|;]+/).map((s) => s.trim()).filter(Boolean);
    if (parts.length === 0) return '<span style="color: #94a3b8;">—</span>';
    const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    if (compact) {
      return `<div style="display:flex;flex-wrap:wrap;gap:3px;">${parts
        .map((p) => `<span style="display:inline-block;padding:1px 5px;border-radius:4px;background:var(--bg-card-subtle);border:1px solid var(--border-color);color:var(--text-main);font-size:0.71rem;font-weight:600;white-space:nowrap;">${esc(p)}</span>`)
        .join('')}</div>`;
    }
    return `<div style="display:flex;flex-wrap:wrap;gap:4px;align-items:center;">${parts
      .map((p) => `<span style="display:inline-block;padding:2px 7px;border-radius:5px;background:rgba(16,185,129,0.14);border:1px solid rgba(16,185,129,0.38);color:#10b981;font-size:0.76rem;font-weight:600;white-space:nowrap;">${esc(p)}</span>`)
      .join('')}</div>`;
  }

  buildLocalLinkRowHtml(locLink = '') {
    const cleanLoc = String(locLink || '').trim();
    const escapedLoc = this.escapeHtml ? this.escapeHtml(cleanLoc) : cleanLoc.replace(/"/g, '&quot;');
    return `
      <div class="reminder-link-compact-wrap" ${cleanLoc ? `data-hover-link="${escapedLoc}"` : ''} style="display: flex; align-items: center; gap: 6px; flex-wrap: wrap;">
        ${cleanLoc
          ? `<button type="button" class="button button-outline btn-reminder-inline-icon btn-copy-doc-local" data-path="${encodeURIComponent(cleanLoc)}" title="Sao chép đường dẫn máy tính">
               <i class="fa-regular fa-copy"></i>
             </button>`
          : '<span style="color: #94a3b8; font-size: 0.78rem; margin-right: 4px;">—</span>'}
        <button type="button" id="btn-reminder-open-file-local" class="button button-outline btn-reminder-inline-icon btn-action-local" title="Mở file trên máy tính">
          <i class="fa-solid fa-file-lines"></i>
        </button>
        <button type="button" id="btn-reminder-open-folder-local" class="button button-outline btn-reminder-inline-icon btn-action-local-folder" title="Mở thư mục trên máy tính">
          <i class="fa-solid fa-folder-open"></i>
        </button>
      </div>
    `;
  }

  buildDriveLinkRowHtml(doc, locLink = '', drvLink = '', driveDocPath = '') {
    const cleanDrv = String(drvLink || '').trim();
    const hasActualDrive = Boolean(cleanDrv && /https?:\/\/(drive|docs)\.google\.com\//i.test(cleanDrv));
    if (!hasActualDrive) {
      return `
        <div class="reminder-link-compact-wrap" style="display: flex; align-items: center; gap: 6px;">
          <span style="color: #94a3b8; font-style: italic; font-size: 0.78rem;">Chưa tải lên Drive</span>
        </div>
        <div id="reminder-drive-sync-badge" style="margin-top: 4px; font-size: 0.74rem;"></div>
      `;
    }
    const fileName = this.getBaseName(locLink) || doc?.doc_no || doc?.title || 'Tệp tin';
    const fullDriveDisplay = driveDocPath ? `${driveDocPath}${fileName}` : (fileName || cleanDrv);
    const hoverText = `${fullDriveDisplay}\n${cleanDrv}`.replace(/"/g, '&quot;');
    return `
      <div class="reminder-link-compact-wrap" data-hover-link="${hoverText}" style="display: flex; align-items: center; gap: 6px; flex-wrap: wrap;">
        <button type="button" class="button button-outline btn-reminder-inline-icon btn-copy-doc-drive" data-url="${encodeURIComponent(cleanDrv)}" title="Sao chép link Google Drive">
          <i class="fa-regular fa-copy"></i>
        </button>
        <button type="button" id="btn-reminder-open-file-drive" class="button button-outline btn-reminder-inline-icon btn-action-drive-file" title="Mở file trên Google Drive">
          <i class="fa-solid fa-file-lines"></i>
        </button>
        <button type="button" id="btn-reminder-open-folder-drive" class="button button-outline btn-reminder-inline-icon btn-action-drive-folder" title="Mở thư mục trên Google Drive">
          <i class="fa-solid fa-folder-open"></i>
        </button>
      </div>
      <div id="reminder-drive-sync-badge" style="margin-top: 4px; font-size: 0.74rem;"></div>
    `;
  }

  async openDriveParentFolderForDoc(doc, contract = null) {
    if (!doc) return;
    const drvLink = String(doc.drive_link || '').trim();
    if (drvLink && drvLink.includes('/folders/')) {
      window.open(drvLink, '_blank');
      return;
    }

    const preWin = window.open('', '_blank');
    const gdriveSvc = window.__MAIO_GDRIVE_SERVICE__;
    if (gdriveSvc && !gdriveSvc.isSignedIn() && typeof gdriveSvc.trySilentRefreshToken === 'function') {
      await gdriveSvc.trySilentRefreshToken();
    }

    // 1. Ưu tiên lấy parent folder ID trực tiếp từ file ID trên Google Drive
    let fileId = doc.drive_file_id || '';
    if (!fileId && drvLink) {
      const m1 = drvLink.match(/\/file\/d\/([a-zA-Z0-9_-]+)/);
      const m2 = drvLink.match(/[?&]id=([a-zA-Z0-9_-]+)/);
      fileId = (m1 && m1[1]) || (m2 && m2[1]) || '';
    }

    if (fileId && gdriveSvc?.isSignedIn() && gdriveSvc.accessToken) {
      try {
        const res = await fetch(`https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?fields=parents`, {
          headers: { Authorization: `Bearer ${gdriveSvc.accessToken}` }
        });
        if (res.ok) {
          const data = await res.json();
          const parentId = Array.isArray(data?.parents) ? data.parents[0] : '';
          if (parentId) {
            const folderUrl = `https://drive.google.com/drive/folders/${parentId}`;
            if (preWin && !preWin.closed) preWin.location.href = folderUrl;
            else window.open(folderUrl, '_blank');
            return;
          }
        }
      } catch (err) {
        console.warn('Không lấy được thư mục cha của file Drive:', err);
      }
    }

    // 2. Fallback: Định vị thư mục theo cây đường dẫn của hồ sơ trên Drive
    if (gdriveSvc?.isSignedIn()) {
      try {
        const curPrj = (this.projects || []).find((p) => p.id === (doc.project_id || this.currentProjectId));
        const safePrjId = String(doc.project_id || this.currentProjectId || 'CHC1').replace(/[\/\\?%*:|"<>]/g, '_');
        const prjFolderId = curPrj?.drive_folder_id || await gdriveSvc.ensureFolderPath(['01_QuanLy_DuAn', `DuAn_${safePrjId}`]);
        const pathSegs = this.getDrivePathSegmentsForDoc(doc);
        const folderId = await gdriveSvc.ensureFolderPath(pathSegs, prjFolderId);
        if (folderId) {
          const folderUrl = `https://drive.google.com/drive/folders/${folderId}`;
          if (preWin && !preWin.closed) preWin.location.href = folderUrl;
          else window.open(folderUrl, '_blank');
          return;
        }
      } catch (err) {
        console.warn('Không định vị được thư mục hồ sơ trên Drive:', err);
      }
    }

    // 3. Fallback cuối: mở tìm kiếm theo tên file/số hồ sơ trên Google Drive
    const searchQuery = this.getBaseName(doc.local_link || doc.file_link) || doc.doc_no || doc.title || '';
    const fallbackUrl = searchQuery
      ? `https://drive.google.com/drive/search?q=${encodeURIComponent(searchQuery)}`
      : 'https://drive.google.com';
    if (preWin && !preWin.closed) preWin.location.href = fallbackUrl;
    else window.open(fallbackUrl, '_blank');
  }

  bindReminderDetailEvents(selectedDoc, targetContract, locLink = '', drvLink = '', driveDocPath = '') {
    const rightCol = document.getElementById('reminder-right-col');
    if (!rightCol) return;

    document.getElementById('btn-reminder-create-doc')?.addEventListener('click', () => {
      const defaultContract = targetContract || (this.contracts || []).find((c) => !c.is_cpb && c.contract_type !== 'CPB') || this.contracts[0];
      this.openDocumentFormModal(defaultContract, null, { allowContractSelect: true });
    });

    document.getElementById('btn-reminder-goto')?.addEventListener('click', () => {
      if (selectedDoc && targetContract) {
        this.handleReminderGoTo(selectedDoc);
      }
    });

    document.getElementById('btn-reminder-edit-doc')?.addEventListener('click', () => {
      if (!selectedDoc) return;
      const defaultContract = targetContract || (this.contracts || []).find((c) => !c.is_cpb && c.contract_type !== 'CPB') || this.contracts[0];
      if (!defaultContract) {
        this.showToast('Chưa có hợp đồng nào trong dự án để sửa hồ sơ.', 'warning');
        return;
      }
      this.openDocumentFormModal(defaultContract, selectedDoc, { allowContractSelect: !targetContract });
    });

    document.getElementById('btn-reminder-comment-sheet')?.addEventListener('click', () => {
      const project = (this.projects || []).find((p) => p.id === this.currentProjectId) || null;
      openCommentSheetManagerModal({
        selectedDoc,
        selectedContract: targetContract,
        project,
        allDocs: this.documents || [],
        contracts: this.contracts || [],
        getReceivedDate: (d, c) => this.getDocReceivedDate(d, c),
        onSaveDoc: async (docObj, isNewDoc) => {
          if (!docObj.project_id) docObj.project_id = this.currentProjectId;
          if (isNewDoc) {
            await db.put('documents', docObj);
            if (!this.documents.some((x) => x.id === docObj.id)) this.documents.unshift(docObj);
          } else {
            await db.put('documents', docObj);
          }
          await this.syncToLocalFile(false);
          this.renderReminder();
        },
        onDeleteCommentSheet: async (docObj) => {
          delete docObj.commentSheet;
          await db.put('documents', docObj);
          await this.syncToLocalFile(false);
          this.showToast('Đã xóa Phiếu kiểm tra HS và đồng bộ dữ liệu.', 'info');
          this.renderReminder();
        },
        onEnsureHsclFolders: (contract) => this.ensureContractHsclDriveFolders(contract),
        onUploadToDrive: ({ contract, fileName, wordHtml, blob, mimeType }) =>
          this.uploadCommentSheetToDrive({ contract, fileName, wordHtml, blob, mimeType, category: 'CMT', hscl_folder: 'Correspondence/CMT' }),
        onSyncTvgsCode: async (newCode) => {
          if (project && newCode && String(project.supcon_code || '').toUpperCase() !== newCode) {
            project.supcon_code = newCode;
            await db.put('projects', project);
            await this.syncToLocalFile(false);
          }
        },
      });
    });

    document.getElementById('btn-reminder-transmittal')?.addEventListener('click', () => {
      const project = (this.projects || []).find((p) => p.id === this.currentProjectId) || null;
      openTransmittalManagerModal({
        selectedDoc,
        selectedContract: targetContract,
        project,
        allDocs: this.documents || [],
        contracts: this.contracts || [],
        onSaveDoc: async (docObj, isNewDoc) => {
          if (!docObj.project_id) docObj.project_id = this.currentProjectId;
          if (isNewDoc) {
            await db.put('documents', docObj);
            if (!this.documents.some((x) => x.id === docObj.id)) this.documents.unshift(docObj);
          } else {
            await db.put('documents', docObj);
          }
          await this.syncToLocalFile(false);
          this.renderReminder();
        },
        onDeleteTransmittal: async (docObj) => {
          delete docObj.transmittalSheet;
          await db.put('documents', docObj);
          await this.syncToLocalFile(false);
          this.showToast('Đã xóa Phiếu giao nhận và đồng bộ dữ liệu.', 'info');
          this.renderReminder();
        },
        onEnsureHsclFolders: (contract) => this.ensureContractHsclDriveFolders(contract),
        onUploadToDrive: ({ contract, fileName, wordHtml, blob, mimeType }) =>
          this.uploadCommentSheetToDrive({ contract, fileName, wordHtml, blob, mimeType, category: 'TRN', hscl_folder: 'Correspondence/TRN' }),
        onSyncTvgsCode: async (newCode) => {
          if (project && newCode && String(project.supcon_code || '').toUpperCase() !== newCode) {
            project.supcon_code = newCode;
            await db.put('projects', project);
            await this.syncToLocalFile(false);
          }
        },
      });
    });

    document.querySelectorAll('.reminder-doc-cs-pill').forEach((btn) => {
      btn.addEventListener('click', () => {
        const docId = btn.getAttribute('data-doc-id');
        const targetDocObj = (this.documents || []).find((d) => d.id === docId);
        if (!targetDocObj?.commentSheet) return;
        const cObj = (this.contracts || []).find((c) => c.id === targetDocObj.contract_id) || targetContract;
        const project = (this.projects || []).find((p) => p.id === this.currentProjectId) || null;
        openCommentSheetModal({
          doc: targetDocObj,
          contract: cObj,
          project,
          receivedDate: this.getDocReceivedDate(targetDocObj, cObj),
          allDocs: this.documents || [],
          contracts: this.contracts || [],
          onSaveDoc: async (csData) => {
            targetDocObj.commentSheet = csData;
            if (!targetDocObj.project_id) targetDocObj.project_id = this.currentProjectId;
            await db.put('documents', targetDocObj);
            await this.syncToLocalFile(false);
            this.showToast('Đã lưu Phiếu kiểm tra HS!', 'success');
            this.renderReminder();
          },
        });
      });
    });

    document.querySelectorAll('.reminder-doc-tr-pill').forEach((btn) => {
      btn.addEventListener('click', () => {
        const docId = btn.getAttribute('data-doc-id');
        const targetDocObj = (this.documents || []).find((d) => d.id === docId);
        if (!targetDocObj?.transmittalSheet) return;
        const cObj = (this.contracts || []).find((c) => c.id === targetDocObj.contract_id) || targetContract;
        const project = (this.projects || []).find((p) => p.id === this.currentProjectId) || null;
        openTransmittalModal({
          doc: targetDocObj,
          contract: cObj,
          project,
          allDocs: this.documents || [],
          contracts: this.contracts || [],
          onSave: async (savedTr, savedDoc) => {
            if (!savedDoc.project_id) savedDoc.project_id = this.currentProjectId;
            await db.put('documents', savedDoc);
            await this.syncToLocalFile(false);
            this.renderReminder();
          },
          onUploadToDrive: ({ contract, fileName, wordHtml, blob, mimeType }) =>
            this.uploadCommentSheetToDrive({ contract, fileName, wordHtml, blob, mimeType, category: 'TRN', hscl_folder: 'Correspondence/TRN' }),
          onSyncTvgsCode: async (newCode) => {
            if (project && newCode && String(project.supcon_code || '').toUpperCase() !== newCode) {
              project.supcon_code = newCode;
              await db.put('projects', project);
              await this.syncToLocalFile(false);
            }
          },
        });
      });
    });

    document.getElementById('btn-reminder-assign-contract')?.addEventListener('click', () => {
      if (selectedDoc) {
        this.openAssignContractModal(selectedDoc);
      }
    });

    document.getElementById('btn-reminder-delete-orphan')?.addEventListener('click', async () => {
      if (!selectedDoc) return;
      const docLabel = selectedDoc.doc_no || selectedDoc.title || selectedDoc.name || selectedDoc.id;
      const ok = await this.confirmAsync({
        title: 'Xóa tài liệu chưa gắn hợp đồng',
        message: `Bạn có chắc chắn muốn xóa vĩnh viễn tài liệu "${docLabel}" không?`,
        subMessage: `Mã nội bộ: ${selectedDoc.id}. Thao tác này không thể hoàn tác!`,
        confirmText: 'Xóa tài liệu',
        cancelText: 'Hủy bỏ',
        confirmType: 'danger',
      });
      if (!ok) return;

      await db.delete('documents', selectedDoc.id);
      this.selectedReminderDocId = null;
      await this.loadData();
      await this.syncToLocalFile();
      this.updateReminderBadge();
      this.refreshReminderListAndDetail();
      this.showLocalSaveStatus('Đã xóa tài liệu chưa gắn hợp đồng!');
    });

    document.getElementById('btn-reminder-open-file-local')?.addEventListener('click', () => {
      if (selectedDoc) this.handleOpenDocFile(selectedDoc);
    });

    document.getElementById('btn-reminder-open-folder-local')?.addEventListener('click', () => {
      if (selectedDoc) this.handleOpenDocFolder(selectedDoc, targetContract);
    });

    document.getElementById('btn-reminder-open-file-drive')?.addEventListener('click', () => {
      if (drvLink) {
        window.open(drvLink, '_blank');
      } else if (selectedDoc?.drive_link) {
        window.open(selectedDoc.drive_link, '_blank');
      } else {
        const q = selectedDoc?.doc_no || selectedDoc?.title || selectedDoc?.id || '';
        window.open(`https://drive.google.com/drive/search?q=${encodeURIComponent(q)}`, '_blank');
      }
    });

    document.getElementById('btn-reminder-open-folder-drive')?.addEventListener('click', async () => {
      if (selectedDoc) {
        await this.openDriveParentFolderForDoc(selectedDoc, targetContract);
      }
    });

    rightCol.querySelectorAll('.btn-copy-doc-local').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const p = decodeURIComponent(btn.getAttribute('data-path') || '');
        if (p) {
          navigator.clipboard
            .writeText(p)
            .then(() => {
              const orig = btn.innerHTML;
              btn.innerHTML = '<i class="fa-solid fa-check" style="color: var(--success);"></i>';
              setTimeout(() => {
                btn.innerHTML = orig;
              }, 1500);
            })
            .catch(() => {
              prompt('Đường dẫn file trên máy tính (sao chép Ctrl+C):', p);
            });
        }
      });
    });

    rightCol.querySelectorAll('.btn-copy-doc-drive').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const url = decodeURIComponent(btn.getAttribute('data-url') || '');
        if (url) {
          navigator.clipboard
            .writeText(url)
            .then(() => {
              const orig = btn.innerHTML;
              btn.innerHTML = '<i class="fa-solid fa-check" style="color: var(--success);"></i>';
              this.showToast('Đã sao chép link Google Drive!', 'success');
              setTimeout(() => {
                btn.innerHTML = orig;
              }, 1500);
            })
            .catch(() => {
              prompt('Link Google Drive (sao chép Ctrl+C):', url);
            });
        }
      });
    });

    let remLinkTooltip = document.getElementById('maio-rem-link-tooltip');
    if (!remLinkTooltip) {
      remLinkTooltip = document.createElement('div');
      remLinkTooltip.id = 'maio-rem-link-tooltip';
      remLinkTooltip.style.cssText = 'position:fixed;z-index:99999;display:none;max-width:460px;padding:8px 11px;border-radius:8px;background:#1e293b;color:#f8fafc;font-family:monospace;font-size:0.75rem;line-height:1.45;box-shadow:0 8px 24px rgba(15,23,42,0.28);pointer-events:none;white-space:pre-wrap;word-break:break-all;';
      document.body.appendChild(remLinkTooltip);
    }
    const positionRemLinkTooltip = (e) => {
      const offset = 12;
      const rect = remLinkTooltip.getBoundingClientRect();
      let left = e.clientX + offset;
      let top = e.clientY + offset;
      if (left + rect.width > window.innerWidth - 10) {
        left = Math.max(10, window.innerWidth - rect.width - 10);
      }
      if (top + rect.height > window.innerHeight - 10) {
        top = Math.max(10, e.clientY - rect.height - offset);
      }
      remLinkTooltip.style.left = `${left}px`;
      remLinkTooltip.style.top = `${top}px`;
    };
    rightCol.querySelectorAll('.reminder-link-compact-wrap[data-hover-link]').forEach((wrap) => {
      wrap.addEventListener('mouseenter', (e) => {
        const text = wrap.getAttribute('data-hover-link') || '';
        if (!text) return;
        remLinkTooltip.textContent = text;
        remLinkTooltip.style.display = 'block';
        positionRemLinkTooltip(e);
      });
      wrap.addEventListener('mousemove', (e) => {
        if (remLinkTooltip.style.display === 'block') positionRemLinkTooltip(e);
      });
      wrap.addEventListener('mouseleave', () => {
        remLinkTooltip.style.display = 'none';
      });
    });

    // Ghi nhận nhanh mốc tiến độ & lịch sử xử lý hồ sơ
    if (selectedDoc) {
      const stepsMap = new Map(this.getDocProcessSteps().map((s) => [s.key, s]));

      const bindHistoryCardEvents = () => {
        const histCard = document.getElementById('reminder-history-card');
        if (!histCard) return;

        const persistHistoryUpdate = async (toastMsg = '') => {
          selectedDoc.updated_at = new Date().toISOString();
          const idx = (this.documents || []).findIndex((d) => d.id === selectedDoc.id);
          if (idx >= 0) this.documents[idx] = selectedDoc;
          this.selectedReminderDocId = selectedDoc.id;

          // Cập nhật ngay lập tức thẻ Tiến độ & Lịch sử (0ms, không chớp, không gọi lại Drive check)
          const curCard = document.getElementById('reminder-history-card');
          if (curCard) {
            curCard.outerHTML = this.buildReminderHistoryCardHtml(selectedDoc);
            bindHistoryCardEvents();
          } else {
            this.updateReminderDetailOnly();
          }

          if (toastMsg) this.showToast(toastMsg, 'success');
          await db.put('documents', selectedDoc);
          await this.syncToLocalFile(false, { immediateDriveSync: true });
        };

        histCard.querySelectorAll('.reminder-step-btn').forEach((btn) => {
          btn.addEventListener('click', async () => {
            const key = btn.getAttribute('data-step-key');
            const step = stepsMap.get(key);
            if (!step) return;
            if (!Array.isArray(selectedDoc.process_history)) {
              selectedDoc.process_history = [];
            }
            selectedDoc.process_history.push({
              id: `HIST-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
              key: step.key,
              label: step.label,
              timestamp: new Date().toISOString(),
            });
            await persistHistoryUpdate(`Đã lưu mốc "${step.label}"`);
          });
        });

        histCard.querySelectorAll('.btn-del-doc-history').forEach((btn) => {
          btn.addEventListener('click', async (e) => {
            e.stopPropagation();
            const histId = btn.getAttribute('data-history-id');
            if (!histId || !Array.isArray(selectedDoc.process_history)) return;
            selectedDoc.process_history = selectedDoc.process_history.filter((h) => h.id !== histId);
            await persistHistoryUpdate('Đã xóa mốc lịch sử');
          });
        });

        histCard.querySelectorAll('.btn-edit-doc-history').forEach((btn) => {
          btn.addEventListener('click', (e) => {
            e.stopPropagation();
            const histId = btn.getAttribute('data-history-id');
            if (!histId || !Array.isArray(selectedDoc.process_history)) return;
            const entry = selectedDoc.process_history.find((h) => h.id === histId);
            const itemEl = histCard.querySelector(`.reminder-history-item[data-history-id="${histId}"]`);
            const timeEl = itemEl?.querySelector(`[data-time-display="${histId}"]`);
            if (!entry || !timeEl) return;

            if (itemEl.querySelector('.reminder-history-time-edit')) return;
            const val = this.toDateTimeLocalInput(entry.timestamp);
            timeEl.innerHTML = `
              <span class="reminder-history-time-edit">
                <input type="datetime-local" class="inp-hist-dt" value="${val}">
                <button type="button" class="btn-hist-save" title="Lưu thời gian"><i class="fa-solid fa-check"></i></button>
                <button type="button" class="btn-hist-cancel" title="Hủy"><i class="fa-solid fa-xmark"></i></button>
              </span>
            `;
            const dtInput = timeEl.querySelector('.inp-hist-dt');
            dtInput?.focus();
            timeEl.querySelector('.btn-hist-cancel')?.addEventListener('click', () => {
              const curCard = document.getElementById('reminder-history-card');
              if (curCard) {
                curCard.outerHTML = this.buildReminderHistoryCardHtml(selectedDoc);
                bindHistoryCardEvents();
              }
            });
            timeEl.querySelector('.btn-hist-save')?.addEventListener('click', async () => {
              const newVal = dtInput?.value;
              if (!newVal) return;
              const parsed = new Date(newVal);
              if (Number.isNaN(parsed.getTime())) return;
              entry.timestamp = parsed.toISOString();
              await persistHistoryUpdate('Đã cập nhật thời gian lịch sử');
            });
          });
        });
      };

      bindHistoryCardEvents();
    }

    // Kiểm tra trạng thái đồng bộ Local <-> Drive ngay khi click xem hồ sơ
    if (selectedDoc) {
      this.runLiveDocSyncCheck(selectedDoc, document.getElementById('reminder-drive-sync-badge'));
    }
  }

  async runLiveDocSyncCheck(doc, statusEl, driveInputEl = null) {
    if (!doc || !statusEl || typeof window.__MAIO_APP__?.checkSingleDocumentSyncStatus !== 'function') return;
    const reqToken = `${doc.id}_${Date.now()}`;
    statusEl.dataset.checkToken = reqToken;
    statusEl.innerHTML = `<span style="color: #64748b;"><i class="fa-solid fa-spinner fa-spin"></i> Đang kiểm tra đồng bộ Local ↔ Drive...</span>`;

    try {
      const res = await window.__MAIO_APP__.checkSingleDocumentSyncStatus(doc);
      if (statusEl.dataset.checkToken !== reqToken) return;

      if (res.recovered && driveInputEl && doc.drive_link) {
        driveInputEl.value = doc.drive_link;
      }

      if (res.status === 'synced') {
        statusEl.innerHTML = `<span style="color: #15803d; font-weight: 600;"><i class="fa-solid fa-circle-check"></i> ${res.message}</span>`;
      } else if (res.status === 'local_newer' || res.status === 'missing_on_drive') {
        statusEl.innerHTML = `
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
            <span style="color: #b45309; font-weight: 600;"><i class="fa-solid fa-triangle-exclamation"></i> ${res.message}</span>
            <button type="button" class="button button-outline btn-quick-sync-doc" style="padding: 1px 7px; font-size: 0.71rem; color: #0369a1; border-color: #7dd3fc; background: #f0f9ff;">
              <i class="fa-solid fa-cloud-arrow-up"></i> Cập nhật lên Drive
            </button>
          </div>
        `;
        statusEl.querySelector('.btn-quick-sync-doc')?.addEventListener('click', async () => {
          statusEl.innerHTML = `<span style="color: #0369a1;"><i class="fa-solid fa-spinner fa-spin"></i> Đang tải bản mới lên Drive...</span>`;
          const syncRes = await window.__MAIO_APP__.syncSingleDocumentToDrive(doc, res.localFile || null);
          if (syncRes?.docData?.drive_link && driveInputEl) {
            driveInputEl.value = syncRes.docData.drive_link;
          }
          await this.loadData();
          await this.syncToLocalFile();
          this.runLiveDocSyncCheck(doc, statusEl, driveInputEl);
        });
      } else if (res.status === 'drive_newer') {
        statusEl.innerHTML = `<span style="color: #1d4ed8; font-weight: 600;"><i class="fa-solid fa-cloud-arrow-down"></i> ${res.message}</span>`;
      } else if (res.status === 'drive_only' || res.status === 'recovered_drive') {
        statusEl.innerHTML = `<span style="color: #0284c7;"><i class="fa-brands fa-google-drive"></i> ${res.message}</span>`;
      } else {
        statusEl.innerHTML = '';
      }
    } catch (_) {
      if (statusEl.dataset.checkToken === reqToken) statusEl.innerHTML = '';
    }
  }

  bindReminderFilterEvents(container = document.getElementById('reminder-layout-container')) {
    if (!container) return;

    document.getElementById('reminder-filter-show-completed')?.addEventListener('change', (e) => {
      this.reminderShowCompleted = e.target.checked;
      this.refreshReminderListAndDetail();
    });

    document.getElementById('reminder-filter-unassigned')?.addEventListener('change', (e) => {
      this.reminderOnlyUnassigned = e.target.checked;
      this.refreshReminderListAndDetail();
    });

    container.querySelectorAll('input[name="reminder-doc-type-radio"]').forEach((radio) => {
      radio.addEventListener('change', (e) => {
        this.reminderDocType = e.target.value;
        this.refreshReminderListAndDetail();
      });
    });

    document.getElementById('reminder-filter-category')?.addEventListener('change', (e) => {
      this.reminderCategory = e.target.value;
      this.refreshReminderListAndDetail();
    });

    const searchInput = document.getElementById('reminder-search-input');
    const clearBtn = document.getElementById('btn-clear-reminder-search');

    searchInput?.addEventListener('input', (e) => {
      this.reminderSearchTerm = e.target.value;
      if (clearBtn) {
        if (this.reminderSearchTerm) clearBtn.classList.remove('hidden');
        else clearBtn.classList.add('hidden');
      }
      this.refreshReminderListAndDetail();
    });

    clearBtn?.addEventListener('click', () => {
      this.reminderSearchTerm = '';
      if (searchInput) {
        searchInput.value = '';
        searchInput.focus();
      }
      clearBtn.classList.add('hidden');
      this.refreshReminderListAndDetail();
    });

    document.getElementById('btn-reset-reminder-filters')?.addEventListener('click', () => {
      this.reminderSearchTerm = '';
      this.reminderShowCompleted = false;
      this.reminderOnlyUnassigned = false;
      this.reminderDocType = 'ALL';
      this.reminderCategory = 'ALL';

      if (searchInput) searchInput.value = '';
      if (clearBtn) clearBtn.classList.add('hidden');
      const chkCompleted = document.getElementById('reminder-filter-show-completed');
      if (chkCompleted) chkCompleted.checked = false;
      const chkUnassigned = document.getElementById('reminder-filter-unassigned');
      if (chkUnassigned) chkUnassigned.checked = false;
      const radioAll = document.querySelector('input[name="reminder-doc-type-radio"][value="ALL"]');
      if (radioAll) radioAll.checked = true;
      const catSel = document.getElementById('reminder-filter-category');
      if (catSel) catSel.value = 'ALL';

      this.refreshReminderListAndDetail();
    });
  }

  /**
   * Mở modal cho phép gán một tài liệu chưa gắn hợp đồng (orphan) vào Hợp đồng hoặc Phụ lục hiện có
   */
  openAssignContractModal(doc) {
    if (!doc) return;
    document.getElementById('reminder-assign-contract-modal')?.remove();

    const projectContracts = (this.contracts || []).filter(
      (c) => !this.currentProjectId || c.project_id === this.currentProjectId
    );

    // Sắp xếp: Nhóm A trước -> Nhóm B, Hợp đồng cha trước -> Phụ lục con
    const parents = projectContracts.filter((c) => !c.parent_id);
    const orderedContracts = [];
    parents.sort((a, b) => {
      const gCmp = String(a.group || '').localeCompare(String(b.group || ''));
      if (gCmp !== 0) return gCmp;
      return String(a.contract_no || '').localeCompare(String(b.contract_no || ''));
    });

    parents.forEach((p) => {
      orderedContracts.push({ contract: p, isChild: false });
      const children = projectContracts
        .filter((c) => c.parent_id === p.id)
        .sort((a, b) => String(a.contract_no || '').localeCompare(String(b.contract_no || '')));
      children.forEach((ch) => orderedContracts.push({ contract: ch, isChild: true }));
    });

    // Thêm các phụ lục mồ côi cha (nếu có)
    const addedIds = new Set(orderedContracts.map((item) => item.contract.id));
    projectContracts.forEach((c) => {
      if (!addedIds.has(c.id)) {
        orderedContracts.push({ contract: c, isChild: Boolean(c.parent_id) });
      }
    });

    const buildOptionsHtml = (keyword = '') => {
      const q = keyword.trim().toLowerCase();
      const matched = orderedContracts.filter(({ contract }) => {
        if (!q) return true;
        const text = `${contract.group || ''} ${contract.contract_no || ''} ${contract.company_b || ''} ${contract.company_a || ''} ${contract.scope_of_work || ''}`.toLowerCase();
        return text.includes(q);
      });

      if (matched.length === 0) {
        return '<option value="" disabled>Không tìm thấy hợp đồng / phụ lục phù hợp</option>';
      }

      return matched
        .map(({ contract, isChild }) => {
          const prefix = isChild ? '↳ [Phụ lục] ' : `[Nhóm ${contract.group || 'A'}] `;
          const partner = contract.company_b || contract.company_a || '';
          const scope = contract.scope_of_work ? ` — ${contract.scope_of_work}` : '';
          const label = `${prefix}${contract.contract_no || contract.id}${partner ? ` | ${partner}` : ''}${scope}`;
          return `<option value="${contract.id}">${label}</option>`;
        })
        .join('');
    };

    const modal = document.createElement('div');
    modal.id = 'reminder-assign-contract-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 580px;">
        <div class="modal-header">
          <h2 style="font-size: 1.08rem; font-weight: 700; display: flex; align-items: center; gap: 8px;">
            <i class="fa-solid fa-link" style="color: #4338ca;"></i>
            Gán tài liệu vào Hợp đồng / Phụ lục
          </h2>
          <button type="button" id="btn-close-assign-contract" class="button button-outline" style="padding: 4px 10px;">
            <i class="fa-solid fa-xmark"></i>
          </button>
        </div>
        <div class="modal-body" style="padding: 16px 20px;">
          <div style="background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 10px 12px; margin-bottom: 14px; font-size: 0.82rem;">
            <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 4px;">
              ${this.getDocumentCategoryBadgeHtml(doc.category)}
              <strong style="color: #0f172a;">${doc.doc_no || doc.id}</strong>
            </div>
            <div style="color: #334155;">${doc.title || doc.name || '—'}</div>
            ${doc.contract_id ? `<div style="color: #dc2626; font-size: 0.76rem; margin-top: 4px;">Mã HĐ cũ không tồn tại: <code>${doc.contract_id}</code></div>` : ''}
          </div>

          <div class="form-group" style="margin-bottom: 10px;">
            <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Tìm nhanh Hợp đồng / Phụ lục</label>
            <input type="text" id="assign-contract-search" class="form-control" placeholder="Nhập số hợp đồng, tên đối tác, phạm vi...">
          </div>

          <div class="form-group" style="margin-bottom: 16px;">
            <label class="form-label" style="font-size: 0.8rem; font-weight: 600;">Chọn Hợp đồng / Phụ lục đích <span style="color: var(--danger);">*</span></label>
            <select id="assign-contract-select" class="form-control" size="8" style="height: auto !important; padding: 6px !important; font-size: 0.82rem;">
              ${buildOptionsHtml()}
            </select>
          </div>

          <div style="display: flex; justify-content: flex-end; gap: 8px;">
            <button type="button" id="btn-cancel-assign-contract" class="button button-outline">Hủy</button>
            <button type="button" id="btn-confirm-assign-contract" class="button button-primary">
              <i class="fa-solid fa-check"></i> Xác nhận gán
            </button>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modal);

    const closeModal = () => modal.remove();
    modal.querySelector('#btn-close-assign-contract')?.addEventListener('click', closeModal);
    modal.querySelector('#btn-cancel-assign-contract')?.addEventListener('click', closeModal);
    modal.addEventListener('click', (e) => {
      if (e.target === modal) closeModal();
    });

    const searchInput = modal.querySelector('#assign-contract-search');
    const selectEl = modal.querySelector('#assign-contract-select');

    searchInput?.addEventListener('input', (e) => {
      if (selectEl) {
        selectEl.innerHTML = buildOptionsHtml(e.target.value);
        if (selectEl.options.length > 0 && !selectEl.options[0].disabled) {
          selectEl.selectedIndex = 0;
        }
      }
    });

    if (selectEl && selectEl.options.length > 0 && !selectEl.options[0].disabled) {
      selectEl.selectedIndex = 0;
    }

    const doAssign = async () => {
      const targetId = selectEl?.value;
      if (!targetId) {
        alert('Vui lòng chọn một Hợp đồng hoặc Phụ lục để gán!');
        return;
      }

      const updatedDoc = {
        ...doc,
        contract_id: targetId,
        project_id: doc.project_id || this.currentProjectId,
        updated_at: new Date().toISOString()
      };

      await db.put('documents', updatedDoc);
      closeModal();
      this.selectedReminderDocId = updatedDoc.id;
      await this.loadData();
      await this.syncToLocalFile();
      this.updateReminderBadge();
      this.renderRemindersTab();
      this.showLocalSaveStatus('Đã gán tài liệu vào hợp đồng thành công!');
    };

    modal.querySelector('#btn-confirm-assign-contract')?.addEventListener('click', doAssign);
    selectEl?.addEventListener('dblclick', doAssign);
  }

  /**
   * Điều hướng trực tiếp đến Hợp đồng/Phụ lục chứa hồ sơ và trỏ vào Tab 2 Hồ sơ
   */
  handleReminderGoTo(doc) {
    if (!doc || !doc.contract_id) return;
    this.openContractDetail(doc.contract_id);

    // Mở Tab 2 (m-tab-docs) trong modal hợp đồng
    setTimeout(() => {
      const docsTabBtn = document.querySelector('.modal-tab-btn[data-target="m-tab-docs"]');
      if (docsTabBtn) {
        docsTabBtn.click();
      }

      // Cuộn và highlight dòng hồ sơ
      setTimeout(() => {
        const row =
          document.querySelector(`.doc-item-row[data-doc-id="${doc.id}"]`) ||
          Array.from(document.querySelectorAll('.doc-item-row')).find(
            (r) => r.textContent.includes(doc.id) || (doc.doc_no && r.textContent.includes(doc.doc_no))
          );

        if (row) {
          row.scrollIntoView({ behavior: 'smooth', block: 'center' });
          row.classList.add('row-highlight-active');
          setTimeout(() => {
            row.classList.remove('row-highlight-active');
          }, 3500);
        }
      }, 150);
    }, 100);
  }

  // =========================================================================
  // TRA CỨU CÔNG TY, CHỌN HỢP ĐỒNG, TỔNG HỢP DÒNG TIỀN & XUẤT BÁO CÁO (OVERVIEW)
  // =========================================================================

  /**
   * Lấy danh sách tất cả công ty/đối tác (Nhóm A & Nhóm B) trong dự án hiện tại
   */
  getProjectCompanies() {
    const map = new Map();
    (this.contracts || []).forEach((c) => {
      if (c.is_cpb) return;
      const names = new Set();
      const compA = String(c.company_a || '').trim();
      const compB = String(c.company_b || '').trim();
      if (compA) names.add(compA);
      if (compB) names.add(compB);

      names.forEach((name) => {
        if (!map.has(name)) {
          map.set(name, { name, count: 0, groups: new Set(), scopes: new Set() });
        }
        const entry = map.get(name);
        entry.count += 1;
        if (c.group) entry.groups.add(c.group);
        if (c.scope_of_work) entry.scopes.add(String(c.scope_of_work).trim());
        if (c.contract_no) entry.scopes.add(String(c.contract_no).trim());
        if (c.category) entry.scopes.add(String(c.category).trim());
      });
    });

    return Array.from(map.values())
      .map((entry) => ({
        ...entry,
        searchBlob: this.removeAccents([entry.name, ...entry.scopes].join(' ')),
      }))
      .sort((a, b) => a.name.localeCompare(b.name, 'vi'));
  }

  /**
   * Lọc danh sách công ty theo tên công ty hoặc hạng mục/phạm vi công việc (hỗ trợ tiếng Việt không dấu)
   */
  filterProjectCompaniesByQuery(companies, query) {
    const qNorm = this.removeAccents(String(query || '').trim());
    if (!qNorm) return companies || [];
    return (companies || []).filter((c) => {
      const blob = c.searchBlob || this.removeAccents(c.name || '');
      return blob.includes(qNorm);
    });
  }

  /**
   * Sắp xếp và phân cấp danh sách hợp đồng/phụ lục theo thời gian ký tăng dần ở từng cấp
   */
  buildCompanyContractTreeRows(contractsList) {
    const list = Array.isArray(contractsList) ? contractsList : [];
    const idSet = new Set(list.map((c) => c.id));

    const compareBySignDate = (a, b) => {
      if ((a.group || '') !== (b.group || '')) {
        return (a.group || '').localeCompare(b.group || '');
      }
      const dA = this.parsePaymentDateObj(a.signing_date || a.created_at)?.getTime();
      const dB = this.parsePaymentDateObj(b.signing_date || b.created_at)?.getTime();
      const tA = Number.isFinite(dA) ? dA : Number.MAX_SAFE_INTEGER;
      const tB = Number.isFinite(dB) ? dB : Number.MAX_SAFE_INTEGER;
      if (tA !== tB) return tA - tB;
      return String(a.contract_no || '').localeCompare(String(b.contract_no || ''), 'vi');
    };

    const childrenMap = new Map();
    const roots = [];

    list.forEach((c) => {
      if (c.parent_id && idSet.has(c.parent_id)) {
        if (!childrenMap.has(c.parent_id)) childrenMap.set(c.parent_id, []);
        childrenMap.get(c.parent_id).push(c);
      } else {
        roots.push(c);
      }
    });

    roots.sort(compareBySignDate);
    childrenMap.forEach((arr) => arr.sort(compareBySignDate));

    const result = [];
    const traverse = (node, level, prefixNo) => {
      result.push({
        contract: node,
        level,
        treeNo: prefixNo,
        isSub: !!node.parent_id,
      });
      const children = childrenMap.get(node.id) || [];
      children.forEach((ch, idx) => {
        traverse(ch, level + 1, `${prefixNo}.${idx + 1}`);
      });
    };

    roots.forEach((r, idx) => traverse(r, 0, String(idx + 1)));
    return result;
  }

  /**
   * Lấy toàn bộ hợp đồng (gồm cả HĐ chính & phụ lục) liên quan tới một công ty, đã sắp xếp theo cây & ngày ký
   */
  getContractsByCompany(companyName) {
    const target = String(companyName || '').trim().toLowerCase();
    if (!target) return [];
    const matched = (this.contracts || []).filter((c) => {
      if (c.is_cpb) return false;
      const a = String(c.company_a || '').trim().toLowerCase();
      const b = String(c.company_b || '').trim().toLowerCase();
      return a === target || b === target;
    });
    return this.buildCompanyContractTreeRows(matched).map((item) => item.contract);
  }

  /**
   * Lấy toàn bộ hợp đồng (gồm cả HĐ chính & phụ lục) liên quan tới nhiều công ty, loại bỏ trùng lặp và sắp xếp theo cây & ngày ký
   */
  getContractsByCompanies(companyNames) {
    const targets = new Set(
      Array.from(companyNames || [])
        .map((n) => String(n || '').trim().toLowerCase())
        .filter(Boolean)
    );
    if (targets.size === 0) return [];
    const matched = (this.contracts || []).filter((c) => {
      if (c.is_cpb) return false;
      const a = String(c.company_a || '').trim().toLowerCase();
      const b = String(c.company_b || '').trim().toLowerCase();
      return targets.has(a) || targets.has(b);
    });
    return this.buildCompanyContractTreeRows(matched).map((item) => item.contract);
  }

  getFilteredOverviewContracts(companyNames = null) {
    const hasCompanySet = companyNames && companyNames.size > 0;
    const targets = hasCompanySet
      ? new Set(
          Array.from(companyNames)
            .map((n) => String(n || '').trim().toLowerCase())
            .filter(Boolean)
        )
      : null;

    const grpFilter = this.overviewFilterGroup || 'ALL';
    const catFilter = this.overviewFilterCategory || 'ALL';

    const matched = (this.contracts || []).filter((c) => {
      if (c.is_cpb) return false;
      if (grpFilter !== 'ALL') {
        const g = (c.group || 'B').toUpperCase();
        if (g !== grpFilter) return false;
      }
      if (catFilter !== 'ALL') {
        const cat = String(c.category || 'Chưa phân loại').trim();
        if (cat !== catFilter) return false;
      }
      if (targets) {
        const a = String(c.company_a || '').trim().toLowerCase();
        const b = String(c.company_b || '').trim().toLowerCase();
        if (!targets.has(a) && !targets.has(b)) return false;
      }
      return true;
    });
    return this.buildCompanyContractTreeRows(matched).map((item) => item.contract);
  }

  /**
   * Gắn sự kiện 1 lần cho bộ lọc nhiều công ty ở Tab Tổng quan (giữ nguyên focus input khi gõ)
   */
  bindOverviewCompanyEvents() {
    if (this.overviewCompanyEventsBound) return;
    const searchInput = document.getElementById('overview-company-search');
    const clearBtn = document.getElementById('btn-clear-overview-company-search');
    const selectEl = document.getElementById('overview-company-select');
    const selectAllCompBtn = document.getElementById('btn-overview-select-all-companies');
    const unselectAllCompBtn = document.getElementById('btn-overview-unselect-all-companies');
    const categorySelect = document.getElementById('overview-filter-category');
    const exportBtn = document.getElementById('btn-export-company-report');
    const allocExportBtn = document.getElementById('btn-export-alloc-contract-val');
    const bodyEl = document.getElementById('overview-company-report-body');

    if (!searchInput || !selectEl || !bodyEl) return;
    this.overviewCompanyEventsBound = true;

    const autoSelectMatchedCompaniesAndContracts = () => {
      const matched = this.getFilteredOverviewContracts(null);
      this.overviewSelectedCompanies.clear();
      this.overviewSelectedContractIds.clear();
      matched.forEach((c) => {
        if (c.group === 'A' && c.company_a) this.overviewSelectedCompanies.add(String(c.company_a).trim());
        else if (c.company_b) this.overviewSelectedCompanies.add(String(c.company_b).trim());
        else if (c.company_a) this.overviewSelectedCompanies.add(String(c.company_a).trim());
        this.overviewSelectedContractIds.add(c.id);
      });
    };

    document.querySelectorAll('.btn-overview-group-filter').forEach((btn) => {
      btn.addEventListener('click', () => {
        const grp = btn.getAttribute('data-group') || 'ALL';
        this.overviewFilterGroup = grp;
        if (grp !== 'ALL') {
          autoSelectMatchedCompaniesAndContracts();
        } else if (this.overviewFilterCategory === 'ALL') {
          // Khi quay về "Tất cả" từ All A/B, giữ lại danh sách nếu đang có hoặc cập nhật theo bộ lọc hiện tại
          const filtered = this.getFilteredOverviewContracts(this.overviewSelectedCompanies);
          this.overviewSelectedContractIds = new Set(filtered.map((c) => c.id));
        } else {
          autoSelectMatchedCompaniesAndContracts();
        }
        this.renderOverviewCompanyReport(true);
      });
    });

    if (categorySelect) {
      categorySelect.addEventListener('change', (e) => {
        this.overviewFilterCategory = e.target.value || 'ALL';
        if (this.overviewSelectedCompanies.size === 0 || this.overviewFilterCategory !== 'ALL') {
          autoSelectMatchedCompaniesAndContracts();
        } else {
          const filtered = this.getFilteredOverviewContracts(this.overviewSelectedCompanies);
          this.overviewSelectedContractIds = new Set(filtered.map((c) => c.id));
        }
        this.renderOverviewCompanyReport(true);
      });
    }

    const addCompany = (companyName) => {
      const name = String(companyName || '').trim();
      if (!name) return;
      this.overviewSelectedCompanies.add(name);
      this.getContractsByCompany(name).forEach((c) => this.overviewSelectedContractIds.add(c.id));
      this.renderOverviewCompanyReport(true);
    };

    const removeCompany = (companyName) => {
      const name = String(companyName || '').trim();
      if (!name || !this.overviewSelectedCompanies.has(name)) return;
      this.overviewSelectedCompanies.delete(name);
      const stillCoveredIds = new Set(
        this.getContractsByCompanies(this.overviewSelectedCompanies).map((c) => c.id)
      );
      this.getContractsByCompany(name).forEach((c) => {
        if (!stillCoveredIds.has(c.id)) {
          this.overviewSelectedContractIds.delete(c.id);
        }
      });
      this.renderOverviewCompanyReport(true);
    };

    const toggleCompany = (companyName) => {
      if (this.overviewSelectedCompanies.has(companyName)) {
        removeCompany(companyName);
      } else {
        addCompany(companyName);
      }
    };

    searchInput.addEventListener('input', (e) => {
      this.overviewCompanyQuery = e.target.value || '';
      if (clearBtn) {
        clearBtn.classList.toggle('hidden', !this.overviewCompanyQuery.trim());
      }
      this.renderOverviewCompanyReport(true);
    });

    if (clearBtn) {
      clearBtn.addEventListener('click', () => {
        this.overviewCompanyQuery = '';
        searchInput.value = '';
        clearBtn.classList.add('hidden');
        this.renderOverviewCompanyReport(true);
        searchInput.focus();
      });
    }

    selectEl.addEventListener('change', (e) => {
      if (e.target.value) {
        addCompany(e.target.value);
        e.target.value = '';
      }
    });

    if (selectAllCompBtn) {
      selectAllCompBtn.addEventListener('click', () => {
        const companies = this.getProjectCompanies();
        const matched = this.filterProjectCompaniesByQuery(companies, this.overviewCompanyQuery);
        matched.forEach((c) => this.overviewSelectedCompanies.add(c.name));
        this.getContractsByCompanies(this.overviewSelectedCompanies).forEach((c) =>
          this.overviewSelectedContractIds.add(c.id)
        );
        this.renderOverviewCompanyReport(true);
      });
    }

    if (unselectAllCompBtn) {
      unselectAllCompBtn.addEventListener('click', () => {
        this.overviewSelectedCompanies.clear();
        this.overviewSelectedContractIds.clear();
        this.renderOverviewCompanyReport(true);
      });
    }

    document.getElementById('btn-reset-overview-filters')?.addEventListener('click', () => {
      this.overviewCompanyQuery = '';
      this.overviewFilterGroup = 'ALL';
      this.overviewFilterCategory = 'ALL';
      this.overviewSelectedCompanies.clear();
      this.overviewSelectedContractIds.clear();
      if (searchInput) searchInput.value = '';
      if (clearBtn) clearBtn.classList.add('hidden');
      if (categorySelect) categorySelect.value = 'ALL';
      this.renderOverviewCompanyReport(true);
    });

    if (exportBtn) {
      exportBtn.addEventListener('click', () => {
        this.openCpmsExportModal();
      });
    }
    if (allocExportBtn) {
      allocExportBtn.addEventListener('click', () => {
        this.openContractAllocationExportModal();
      });
    }

    bodyEl.addEventListener('click', (e) => {
      const removeChipBtn = e.target.closest('.btn-remove-selected-company');
      if (removeChipBtn) {
        removeCompany(removeChipBtn.dataset.company || '');
        return;
      }
      const chipBtn = e.target.closest('.overview-company-chip');
      if (chipBtn) {
        toggleCompany(chipBtn.dataset.company || '');
        return;
      }
      if (e.target.closest('#btn-overview-select-all-contracts')) {
        const related = this.getFilteredOverviewContracts(this.overviewSelectedCompanies);
        this.overviewSelectedContractIds = new Set(related.map((c) => c.id));
        this.renderOverviewCompanyReport(true);
        return;
      }
      if (e.target.closest('#btn-overview-unselect-all-contracts')) {
        this.overviewSelectedContractIds = new Set();
        this.renderOverviewCompanyReport(true);
        return;
      }
    });

    bodyEl.addEventListener('change', (e) => {
      const cb = e.target.closest('.overview-contract-checkbox');
      if (!cb) return;
      const cid = cb.dataset.contractId;
      if (!cid) return;
      if (cb.checked) {
        this.overviewSelectedContractIds.add(cid);
      } else {
        this.overviewSelectedContractIds.delete(cid);
      }
      this.renderOverviewCompanyReport(true);
    });

    bodyEl.addEventListener('dblclick', (e) => {
      if (e.target.closest('input[type="checkbox"]')) return;
      const row = e.target.closest('.overview-cashflow-contract-row, .overview-contract-check-item');
      const cid = row?.dataset?.contractId;
      if (cid) {
        this.openContractDetail(cid);
      }
    });
  }

  /**
   * Render khu vực Tra cứu Công ty & Tổng hợp Dòng tiền trên Tab Tổng quan
   */
  renderOverviewCompanyReport(skipInputSync = false) {
    this.bindOverviewCompanyEvents();

    const searchInput = document.getElementById('overview-company-search');
    const clearBtn = document.getElementById('btn-clear-overview-company-search');
    const selectEl = document.getElementById('overview-company-select');
    const categorySelect = document.getElementById('overview-filter-category');
    const exportBtn = document.getElementById('btn-export-company-report');
    const allocExportBtn = document.getElementById('btn-export-alloc-contract-val');
    const bodyEl = document.getElementById('overview-company-report-body');
    if (!bodyEl || !selectEl) return;

    // Cập nhật trạng thái nút All A / All B / Tất cả (tương phản rõ cả Light & Dark mode)
    document.querySelectorAll('.btn-overview-group-filter').forEach((btn) => {
      const grp = btn.getAttribute('data-group') || 'ALL';
      const isActive = grp === (this.overviewFilterGroup || 'ALL');
      btn.classList.toggle('active', isActive);
      btn.style.backgroundColor = isActive ? 'var(--primary)' : 'transparent';
      btn.style.color = isActive ? '#ffffff' : 'var(--text-main)';
      btn.style.fontWeight = isActive ? '700' : '600';
      btn.style.opacity = isActive ? '1' : '0.82';
    });

    // Cập nhật danh sách Loại hợp đồng
    if (categorySelect) {
      const catCounts = new Map();
      (this.contracts || []).forEach((c) => {
        if (c.is_cpb) return;
        if (this.overviewFilterGroup !== 'ALL' && (c.group || 'B').toUpperCase() !== this.overviewFilterGroup) return;
        const cat = String(c.category || 'Chưa phân loại').trim();
        catCounts.set(cat, (catCounts.get(cat) || 0) + 1);
      });
      const sortedCats = Array.from(catCounts.keys()).sort((a, b) => a.localeCompare(b, 'vi'));
      if (this.overviewFilterCategory !== 'ALL' && !catCounts.has(this.overviewFilterCategory)) {
        this.overviewFilterCategory = 'ALL';
      }
      categorySelect.innerHTML =
        `<option value="ALL">Tất cả loại HĐ (${Array.from(catCounts.values()).reduce((s, v) => s + v, 0)})</option>` +
        sortedCats
          .map((cat) => `<option value="${cat.replace(/"/g, '&quot;')}">${cat} (${catCounts.get(cat)})</option>`)
          .join('');
      categorySelect.value = this.overviewFilterCategory || 'ALL';
    }

    const companies = this.getProjectCompanies();
    const companyNameSet = new Set(companies.map((c) => c.name));

    // Loại bỏ các công ty không còn tồn tại nếu đổi dự án
    let removedAny = false;
    Array.from(this.overviewSelectedCompanies).forEach((name) => {
      if (!companyNameSet.has(name)) {
        this.overviewSelectedCompanies.delete(name);
        removedAny = true;
      }
    });
    if (removedAny) {
      const validIds = new Set(this.getContractsByCompanies(this.overviewSelectedCompanies).map((c) => c.id));
      this.overviewSelectedContractIds = new Set(
        Array.from(this.overviewSelectedContractIds).filter((id) => validIds.has(id))
      );
    }

    if (!skipInputSync && searchInput) {
      searchInput.value = this.overviewCompanyQuery || '';
      if (clearBtn) {
        clearBtn.classList.toggle('hidden', !(this.overviewCompanyQuery || '').trim());
      }
    }

    const qRaw = (this.overviewCompanyQuery || '').trim();
    const matchedCompanies = this.filterProjectCompaniesByQuery(companies, qRaw);

    // Cập nhật dropdown thêm nhanh công ty
    selectEl.innerHTML =
      `<option value="">-- Thêm công ty vào danh sách (${matchedCompanies.length}) --</option>` +
      matchedCompanies
        .map((c) => {
          const isChosen = this.overviewSelectedCompanies.has(c.name);
          return `<option value="${c.name.replace(/"/g, '&quot;')}">${isChosen ? '✓ ' : ''}${c.name} (${c.count} HĐ)</option>`;
        })
        .join('');

    let html = '';
    if (this.overviewSelectedCompanies.size === 0) {
      html = matchedCompanies.length === 0 && qRaw
        ? `
          <div class="overview-company-empty">
            <i class="fa-solid fa-magnifying-glass-minus"></i>
            <span>Không tìm thấy công ty hoặc hạng mục nào khớp với "<strong>${qRaw}</strong>".</span>
          </div>
        `
        : `
          <div class="overview-company-empty">
            <i class="fa-solid fa-building-user"></i>
            <span>Tìm kiếm hoặc chọn công ty từ danh sách, hoặc bấm <strong>"Chọn tất cả"</strong> để xem hợp đồng và tổng hợp dòng tiền.</span>
          </div>
        `;
      bodyEl.innerHTML = html;
      if (exportBtn) exportBtn.disabled = true;
      if (allocExportBtn) allocExportBtn.disabled = true;
      return;
    }

    const selectedCompanyList = Array.from(this.overviewSelectedCompanies);
    const companyContracts = this.getFilteredOverviewContracts(this.overviewSelectedCompanies);
    const selectedContracts = companyContracts.filter((c) => this.overviewSelectedContractIds.has(c.id));
    const isMultiCompany = selectedCompanyList.length > 1;

    if (exportBtn) {
      exportBtn.disabled = selectedContracts.length === 0;
    }
    if (allocExportBtn) {
      allocExportBtn.disabled = selectedContracts.length === 0;
    }

    // Banner các công ty đang chọn & danh sách hợp đồng có checkbox
    html += `
      <div class="overview-selected-company-panel">
        <div class="overview-selected-company-top">
          <div class="overview-selected-company-title">
            <i class="fa-solid fa-building" style="color: var(--primary);"></i>
            <strong>${isMultiCompany ? `Đã chọn ${selectedCompanyList.length} công ty` : selectedCompanyList[0]}</strong>
            <span class="badge badge-primary">${companyContracts.length} Hợp đồng / Phụ lục</span>
            <span class="badge badge-success">Đã chọn: ${selectedContracts.length}</span>
          </div>
          <div style="display: flex; gap: 6px; flex-wrap: wrap;">
            <button type="button" id="btn-overview-select-all-contracts" class="button button-outline button-sm">
              <i class="fa-solid fa-check-double"></i> Chọn tất cả HĐ
            </button>
            <button type="button" id="btn-overview-unselect-all-contracts" class="button button-outline button-sm">
              <i class="fa-regular fa-square"></i> Bỏ chọn HĐ
            </button>
          </div>
        </div>

        ${
          isMultiCompany
            ? `<div style="display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 10px;">
                ${selectedCompanyList
                  .map(
                    (name) => `
                  <span class="badge badge-primary" style="display: inline-flex; align-items: center; gap: 5px; font-size: 0.74rem; padding: 3px 8px;">
                    ${name}
                    <button type="button" class="btn-remove-selected-company" data-company="${name.replace(/"/g, '&quot;')}" style="background: none; border: none; color: inherit; cursor: pointer; padding: 0; font-size: 0.82rem; line-height: 1;" title="Bỏ chọn công ty này">&times;</button>
                  </span>
                `
                  )
                  .join('')}
              </div>`
            : ''
        }

        ${(() => {
          const compA = companyContracts.filter((c) => (c.group || 'B') === 'A');
          const compB = companyContracts.filter((c) => (c.group || 'B') !== 'A');
          const hasBothGroups = compA.length > 0 && compB.length > 0;
          const renderChecklistItems = (list) =>
            this.buildCompanyContractTreeRows(list)
              .map(({ contract: c, level, treeNo, isSub }) => {
                const checked = this.overviewSelectedContractIds.has(c.id) ? 'checked' : '';
                const st = this.calculateTotals(c);
                const signDateStr = c.signing_date ? this.formatDate(c.signing_date) : '—';
                return `
                  <label class="overview-contract-check-item ${checked ? 'is-checked' : ''}" data-contract-id="${c.id}" title="Nhấp đúp để mở popup chi tiết hợp đồng" style="${level > 0 ? `border-left: 3px solid var(--primary);` : ''}">
                    <input type="checkbox" class="overview-contract-checkbox" data-contract-id="${c.id}" ${checked}>
                    <div class="overview-contract-check-info">
                      <div class="overview-contract-check-row1">
                        <span class="badge" style="font-size: 0.66rem; background: rgba(59,130,246,0.12); color: var(--primary);">${treeNo}</span>
                        <span class="badge ${c.group === 'A' ? 'badge-primary' : 'badge-warning'}" style="font-size: 0.68rem;">Nhóm ${c.group || 'B'}</span>
                        <strong class="overview-contract-no">${level > 0 ? '↳ ' : ''}${c.contract_no || c.id}</strong>
                        ${isSub ? '<span class="badge" style="font-size: 0.65rem; background: #e2e8f0; color: #475569;">Phụ lục</span>' : ''}
                        <span class="overview-contract-val">${this.formatCurrency(st.totalSigned)}</span>
                      </div>
                      <div class="overview-contract-scope">${c.signing_date ? `[${signDateStr}] ` : ''}${c.scope_of_work || '—'}</div>
                    </div>
                  </label>
                `;
              })
              .join('');

          if (!hasBothGroups) {
            return `<div class="overview-contract-checklist">${renderChecklistItems(companyContracts)}</div>`;
          }
          return `
            <div style="margin-bottom: 10px;">
              <div style="font-size: 0.78rem; font-weight: 700; color: var(--primary); margin-bottom: 6px; display: flex; align-items: center; gap: 6px;">
                <span class="badge badge-primary" style="font-size: 0.68rem;"><i class="fa-solid fa-landmark"></i> NHÓM A — THU (${compA.length})</span>
              </div>
              <div class="overview-contract-checklist">${renderChecklistItems(compA)}</div>
            </div>
            <div>
              <div style="font-size: 0.78rem; font-weight: 700; color: #d97706; margin-bottom: 6px; display: flex; align-items: center; gap: 6px;">
                <span class="badge badge-warning" style="font-size: 0.68rem;"><i class="fa-solid fa-handshake"></i> NHÓM B — CHI (${compB.length})</span>
              </div>
              <div class="overview-contract-checklist">${renderChecklistItems(compB)}</div>
            </div>
          `;
        })()}
      </div>
    `;

    // Bảng tổng hợp thông tin dòng tiền cho các hợp đồng đã chọn (phân tách rõ Nhóm A & Nhóm B)
    if (selectedContracts.length === 0) {
      html += `
        <div class="overview-company-empty" style="margin-top: 10px;">
          <i class="fa-regular fa-square-check"></i>
          <span>Vui lòng tích chọn ít nhất 1 hợp đồng ở trên để xem tổng hợp dòng tiền và xuất báo cáo.</span>
        </div>
      `;
    } else {
      const selectedA = selectedContracts.filter((c) => (c.group || 'B') === 'A');
      const selectedB = selectedContracts.filter((c) => (c.group || 'B') !== 'A');
      const hasBothSelected = selectedA.length > 0 && selectedB.length > 0;

      const buildGroupBlock = (groupContracts) => {
        const totals = { signed: 0, actual: 0, accepted: 0, requested: 0, paid: 0, remaining: 0, ipc: 0, count: groupContracts.length };
        const treeRows = this.buildCompanyContractTreeRows(groupContracts);
        const rowsHtml = treeRows
          .map(({ contract: c, level, treeNo, isSub }) => {
            const st = this.calculateTotals(c);
            const realPayments = this.getRealPayments(c.id);
            const actualVnd = realPayments.reduce((s, p) => s + this.getPaymentVnd(p, 'actual_volume', 'actual_vol'), 0);

            // Chỉ cộng dồn vào tổng nhóm đối với hợp đồng gốc (level === 0) không bị hủy để tránh cộng trùng cha - con
            if (level === 0 && !this.isContractOrAncestorCanceled(c)) {
              totals.signed += st.totalSigned;
              totals.actual += actualVnd;
              totals.accepted += st.totalAccepted;
              totals.requested += st.totalRequested;
              totals.paid += st.totalPaid;
              totals.remaining += st.remaining;
              totals.ipc += st.ipcCount;
            }

            const signDateText = c.signing_date ? ` • Ký: ${this.formatDate(c.signing_date)}` : '';
            const partnerTag = isMultiCompany ? ` • ${c.group === 'A' ? c.company_a : c.company_b || c.company_a || ''}` : '';
            const indentPx = level * 18;

            return `
              <tr class="overview-cashflow-contract-row ${level === 0 ? 'overview-tree-parent-row' : 'overview-tree-child-row'}" data-contract-id="${c.id}" style="cursor: pointer;" title="Nhấp đúp để mở popup chi tiết & chỉnh sửa hợp đồng">
                <td style="text-align: center; font-weight: ${level === 0 ? '700' : '600'}; white-space: nowrap;">${treeNo}</td>
                <td style="padding-left: ${10 + indentPx}px;">
                  <div style="font-weight: 700; color: var(--primary); display: flex; align-items: center; gap: 6px; flex-wrap: wrap;">
                    ${level > 0 ? '<span style="color: var(--text-muted); font-weight: 400;">↳</span>' : ''}
                    <span>${c.contract_no || c.id}</span>
                    ${isSub ? '<span class="badge" style="font-size: 0.65rem; background: #e2e8f0; color: #475569;">Phụ lục</span>' : ''}
                    ${signDateText ? `<span style="font-size: 0.72rem; font-weight: 500; color: var(--text-muted);">${signDateText}</span>` : ''}
                  </div>
                  <div style="font-size: 0.74rem; color: var(--text-muted);">${c.scope_of_work || '—'}${partnerTag}</div>
                </td>
                <td style="text-align: center;">
                  <span class="badge ${c.group === 'A' ? 'badge-primary' : 'badge-warning'}" style="font-size: 0.68rem;">Nhóm ${c.group || 'B'}</span>
                </td>
                <td style="text-align: right; font-weight: 600;">${this.formatMoneyPlain(st.totalSigned)}</td>
                <td style="text-align: right;">${this.formatMoneyPlain(actualVnd)}</td>
                <td style="text-align: right;">${this.formatMoneyPlain(st.totalAccepted)}</td>
                <td style="text-align: right;">${this.formatMoneyPlain(st.totalRequested)}</td>
                <td style="text-align: right; font-weight: 700; color: var(--success);">${this.formatMoneyPlain(st.totalPaid)}</td>
                <td style="text-align: right; color: ${st.remaining > 0 ? 'var(--danger)' : 'var(--text-muted)'}; font-weight: 600;">${this.formatMoneyPlain(st.remaining)}</td>
                <td style="text-align: center;">${st.ipcCount} đợt</td>
              </tr>
            `;
          })
          .join('');
        return { rowsHtml, totals };
      };

      const blockA = selectedA.length > 0 ? buildGroupBlock(selectedA) : null;
      const blockB = selectedB.length > 0 ? buildGroupBlock(selectedB) : null;

      let tbodyHtml = '';
      let tfootHtml = '';

      if (hasBothSelected && blockA && blockB) {
        const formatSubtotalRow = (label, badgeClass, tot) => `
          <tr class="overview-group-subtotal-row" style="background: rgba(59, 130, 246, 0.06); font-weight: 700;">
            <td colspan="3" style="font-weight: 700;">
              <span class="badge ${badgeClass}" style="font-size: 0.72rem;">${label}</span>
            </td>
            <td style="text-align: right; font-weight: 700;">${this.formatMoneyPlain(tot.signed)}</td>
            <td style="text-align: right; font-weight: 700;">${this.formatMoneyPlain(tot.actual)}</td>
            <td style="text-align: right; font-weight: 700;">${this.formatMoneyPlain(tot.accepted)}</td>
            <td style="text-align: right; font-weight: 700;">${this.formatMoneyPlain(tot.requested)}</td>
            <td style="text-align: right; font-weight: 700; color: var(--success);">${this.formatMoneyPlain(tot.paid)}</td>
            <td style="text-align: right; font-weight: 700; color: ${tot.remaining > 0 ? 'var(--danger)' : 'inherit'};">${this.formatMoneyPlain(tot.remaining)}</td>
            <td style="text-align: center; font-weight: 700;">${tot.ipc} đợt</td>
          </tr>
        `;

        tbodyHtml = `
          <tr class="overview-group-banner-row" style="background: rgba(37, 99, 235, 0.08);">
            <td colspan="10" style="font-weight: 700; color: var(--primary); font-size: 0.8rem;">
              <i class="fa-solid fa-landmark"></i> NHÓM A — HỢP ĐỒNG CHỦ ĐẦU TƯ / THU (${selectedA.length} hợp đồng)
            </td>
          </tr>
          ${blockA.rowsHtml}
          ${formatSubtotalRow(`TỔNG NHÓM A — THU (${selectedA.length} HĐ)`, 'badge-primary', blockA.totals)}
          <tr class="overview-group-banner-row" style="background: rgba(245, 158, 11, 0.09);">
            <td colspan="10" style="font-weight: 700; color: #d97706; font-size: 0.8rem;">
              <i class="fa-solid fa-handshake"></i> NHÓM B — HỢP ĐỒNG THẦU PHỤ / NCC / CHI (${selectedB.length} hợp đồng)
            </td>
          </tr>
          ${blockB.rowsHtml}
          ${formatSubtotalRow(`TỔNG NHÓM B — CHI (${selectedB.length} HĐ)`, 'badge-warning', blockB.totals)}
        `;

        const diffSigned = blockA.totals.signed - blockB.totals.signed;
        const diffActual = blockA.totals.actual - blockB.totals.actual;
        const diffAccepted = blockA.totals.accepted - blockB.totals.accepted;
        const diffRequested = blockA.totals.requested - blockB.totals.requested;
        const diffPaid = blockA.totals.paid - blockB.totals.paid;
        const diffRemaining = blockA.totals.remaining - blockB.totals.remaining;
        const fmtDiff = (v) => `${v > 0 ? '+' : ''}${this.formatMoneyPlain(v)}`;

        tfootHtml = `
          <tr>
            <td colspan="3" style="font-weight: 700;">
              <i class="fa-solid fa-scale-balanced" style="color: var(--success); margin-right: 4px;"></i>
              CHÊNH LỆCH DÒNG TIỀN (THU A - CHI B)
            </td>
            <td style="text-align: right; font-weight: 700; color: ${diffSigned >= 0 ? 'var(--success)' : 'var(--danger)'};">${fmtDiff(diffSigned)}</td>
            <td style="text-align: right; font-weight: 700;">${fmtDiff(diffActual)}</td>
            <td style="text-align: right; font-weight: 700;">${fmtDiff(diffAccepted)}</td>
            <td style="text-align: right; font-weight: 700;">${fmtDiff(diffRequested)}</td>
            <td style="text-align: right; font-weight: 700; color: ${diffPaid >= 0 ? 'var(--success)' : 'var(--danger)'};">${fmtDiff(diffPaid)}</td>
            <td style="text-align: right; font-weight: 700;">${fmtDiff(diffRemaining)}</td>
            <td style="text-align: center; font-weight: 700;">${blockA.totals.ipc + blockB.totals.ipc} đợt</td>
          </tr>
        `;
      } else {
        const activeBlock = blockA || blockB;
        const groupTitle = blockA ? `NHÓM A — THU (${selectedA.length} hợp đồng)` : `NHÓM B — CHI (${selectedB.length} hợp đồng)`;
        tbodyHtml = activeBlock.rowsHtml;
        tfootHtml = `
          <tr>
            <td colspan="3" style="font-weight: 700;">TỔNG CỘNG ${groupTitle}</td>
            <td style="text-align: right; font-weight: 700;">${this.formatMoneyPlain(activeBlock.totals.signed)}</td>
            <td style="text-align: right; font-weight: 700;">${this.formatMoneyPlain(activeBlock.totals.actual)}</td>
            <td style="text-align: right; font-weight: 700;">${this.formatMoneyPlain(activeBlock.totals.accepted)}</td>
            <td style="text-align: right; font-weight: 700;">${this.formatMoneyPlain(activeBlock.totals.requested)}</td>
            <td style="text-align: right; font-weight: 700; color: var(--success);">${this.formatMoneyPlain(activeBlock.totals.paid)}</td>
            <td style="text-align: right; font-weight: 700; color: ${activeBlock.totals.remaining > 0 ? 'var(--danger)' : 'inherit'};">${this.formatMoneyPlain(activeBlock.totals.remaining)}</td>
            <td style="text-align: center; font-weight: 700;">${activeBlock.totals.ipc} đợt</td>
          </tr>
        `;
      }

      const filteredDashCards = [];
      if (selectedA.length > 0) {
        filteredDashCards.push(
          this.renderPaymentDashboardCardHtml({
            title: `Dashboard Thanh toán — Nhóm A đã lọc (${selectedA.length} HĐ)`,
            badgeHtml: `<span class="badge badge-primary"><i class="fa-solid fa-filter"></i> LỌC NHÓM A</span>`,
            metrics: this.computePaymentDashboardMetrics(selectedA),
            borderLeftColor: '#2563eb',
          })
        );
      }
      if (selectedB.length > 0) {
        filteredDashCards.push(
          this.renderPaymentDashboardCardHtml({
            title: `Dashboard Thanh toán — Nhóm B đã lọc (${selectedB.length} HĐ)`,
            badgeHtml: `<span class="badge badge-warning"><i class="fa-solid fa-filter"></i> LỌC NHÓM B</span>`,
            metrics: this.computePaymentDashboardMetrics(selectedB),
            borderLeftColor: '#d97706',
          })
        );
      }
      if (filteredDashCards.length > 0) {
        html += `
          <div id="overview-filtered-payment-dashboard" style="display: grid; grid-template-columns: repeat(auto-fit, minmax(460px, 1fr)); gap: 14px; margin: 12px 0 16px 0;">
            ${filteredDashCards.join('')}
          </div>
        `;
      }

      html += `
        <div class="overview-cashflow-summary-wrap">
          <div class="overview-cashflow-summary-title">
            <span><i class="fa-solid fa-money-bill-trend-up" style="color: var(--success);"></i> TỔNG HỢP THÔNG TIN DÒNG TIỀN (${selectedContracts.length} hợp đồng đã chọn)</span>
            <span style="font-size: 0.76rem; color: var(--text-muted);">Đvt: VNĐ</span>
          </div>
          <div class="data-table-wrap" style="overflow-x: auto;">
            <table class="data-table overview-cashflow-table" style="width: 100%; margin: 0;">
              <thead>
                <tr>
                  <th style="width: 44px; text-align: center;">TT</th>
                  <th style="min-width: 220px;">Số hiệu HĐ & Nội dung</th>
                  <th style="width: 80px; text-align: center;">Nhóm</th>
                  <th style="text-align: right;">Giá trị Hợp đồng</th>
                  <th style="text-align: right;">KL hoàn thành</th>
                  <th style="text-align: right;">KL nghiệm thu</th>
                  <th style="text-align: right;">Đề nghị TT</th>
                  <th style="text-align: right;">Đã thanh toán / Tạm ứng</th>
                  <th style="text-align: right;">Còn lại / Chênh lệch</th>
                  <th style="width: 80px; text-align: center;">Số đợt</th>
                </tr>
              </thead>
              <tbody>
                ${tbodyHtml}
              </tbody>
              <tfoot>
                ${tfootHtml}
              </tfoot>
            </table>
          </div>
        </div>
      `;
    }

    bodyEl.innerHTML = html;
  }

  /**
   * Mở Modal tùy chọn xuất báo cáo theo 4 mẫu chuẩn CPMS Plus
   */
  openCpmsExportModal() {
    if (!this.overviewSelectedCompanies || this.overviewSelectedCompanies.size === 0) return;
    const companyContracts = this.getFilteredOverviewContracts(this.overviewSelectedCompanies);
    const selectedContracts = companyContracts.filter((c) => this.overviewSelectedContractIds.has(c.id));
    if (selectedContracts.length === 0) {
      this.showAppAlert?.('Vui lòng chọn ít nhất 1 hợp đồng để xuất báo cáo.');
      return;
    }

    const existing = document.getElementById('cpms-export-modal');
    if (existing) existing.remove();

    const now = new Date();
    const curYear = now.getFullYear();
    const curMonth = now.getMonth() + 1;
    const grpLabel = this.overviewFilterGroup === 'A' ? 'All A' : this.overviewFilterGroup === 'B' ? 'All B' : 'Tất cả nhóm';
    const catLabel = this.overviewFilterCategory && this.overviewFilterCategory !== 'ALL' ? this.overviewFilterCategory : 'Tất cả loại HĐ';

    const modal = document.createElement('div');
    modal.id = 'cpms-export-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 620px; display: flex; flex-direction: column; overflow: hidden;">
        <div class="modal-header" style="padding: 14px 20px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700; display: flex; align-items: center; gap: 8px;">
            <i class="fa-solid fa-file-excel" style="color: #10b981;"></i> Xuất Báo cáo Chuẩn CPMS Plus (4 Mẫu)
          </h3>
          <button type="button" class="btn-close-export-modal" style="background: none; border: none; font-size: 1.2rem; cursor: pointer; color: var(--text-muted);">&times;</button>
        </div>

        <div class="modal-body" style="padding: 16px 20px; display: flex; flex-direction: column; gap: 14px; font-size: 0.85rem;">
          <!-- Tóm tắt phạm vi -->
          <div style="background: rgba(59, 130, 246, 0.08); border: 1px solid rgba(59, 130, 246, 0.25); border-radius: 6px; padding: 10px 12px; display: flex; flex-wrap: wrap; gap: 8px 16px; align-items: center;">
            <span><strong>Phạm vi:</strong> ${selectedContracts.length} Hợp đồng / Phụ lục</span>
            <span><strong>Nhóm:</strong> ${grpLabel}</span>
            <span><strong>Loại HĐ:</strong> ${catLabel}</span>
          </div>

          <!-- Tùy chọn lọc bổ sung & thời gian (giống CPMS Plus) -->
          <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 12px; padding: 10px 12px; border: 1px solid var(--border-color); border-radius: 6px;">
            <div style="display: flex; flex-direction: column; gap: 8px;">
              <div style="font-weight: 700; font-size: 0.78rem; color: var(--text-muted); text-transform: uppercase;">Tùy chọn Hợp đồng</div>
              <label style="display: flex; align-items: center; gap: 7px; cursor: pointer; margin: 0;">
                <input type="checkbox" id="chk-cpms-exp-canceled">
                <span>Bao gồm HĐ đã hủy (Include Cancel)</span>
              </label>
            </div>
            <div style="display: flex; flex-direction: column; gap: 6px;">
              <div style="font-weight: 700; font-size: 0.78rem; color: var(--text-muted); text-transform: uppercase;">Thời gian (Period)</div>
              <div style="display: flex; gap: 10px; flex-wrap: wrap;">
                <label style="display: inline-flex; align-items: center; gap: 4px; cursor: pointer;"><input type="radio" name="cpms_exp_period" value="all" checked> All Time</label>
                <label style="display: inline-flex; align-items: center; gap: 4px; cursor: pointer;"><input type="radio" name="cpms_exp_period" value="year"> Yearly</label>
                <label style="display: inline-flex; align-items: center; gap: 4px; cursor: pointer;"><input type="radio" name="cpms_exp_period" value="month"> Monthly</label>
              </div>
              <div id="cpms-exp-period-inputs" style="display: none; gap: 6px; align-items: center; margin-top: 2px;">
                <select id="cpms-exp-month" class="form-control" style="height: 28px; padding: 2px 6px; font-size: 0.8rem; width: 92px; display: none;">
                  ${Array.from({ length: 12 }, (_, i) => `<option value="${i + 1}" ${i + 1 === curMonth ? 'selected' : ''}>Tháng ${i + 1}</option>`).join('')}
                </select>
                <input type="number" id="cpms-exp-year" class="form-control" value="${curYear}" min="2000" max="2100" style="height: 28px; padding: 2px 6px; font-size: 0.8rem; width: 84px;">
              </div>
            </div>
          </div>

          <!-- 4 Mẫu Báo cáo (Report Table) -->
          <div style="border: 1px solid var(--border-color); border-radius: 6px; padding: 12px;">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px;">
              <strong style="font-size: 0.86rem;">Report Table (Chọn mẫu xuất thành các Sheet Excel)</strong>
              <button type="button" id="btn-cpms-exp-toggle-all" class="button button-outline button-sm" style="padding: 2px 8px; font-size: 0.74rem;">Chọn / Bỏ tất cả</button>
            </div>
            <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 10px;">
              <label style="display: flex; align-items: flex-start; gap: 8px; padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 6px; cursor: pointer;">
                <input type="checkbox" class="chk-cpms-report-table" value="contract_info" checked style="margin-top: 3px;">
                <div>
                  <div style="font-weight: 700;">1. Contract Information</div>
                  <div style="font-size: 0.74rem; color: var(--text-muted);">Thông tin chi tiết HĐ & Phụ lục</div>
                </div>
              </label>
              <label style="display: flex; align-items: flex-start; gap: 8px; padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 6px; cursor: pointer;">
                <input type="checkbox" class="chk-cpms-report-table" value="doc_tracking" checked style="margin-top: 3px;">
                <div>
                  <div style="font-weight: 700;">2. Document Tracking</div>
                  <div style="font-size: 0.74rem; color: var(--text-muted);">Danh mục theo dõi hồ sơ, công văn</div>
                </div>
              </label>
              <label style="display: flex; align-items: flex-start; gap: 8px; padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 6px; cursor: pointer;">
                <input type="checkbox" class="chk-cpms-report-table" value="payment_report" checked style="margin-top: 3px;">
                <div>
                  <div style="font-weight: 700;">3. Payment Report</div>
                  <div style="font-size: 0.74rem; color: var(--text-muted);">Chi tiết các đợt thanh toán / tạm ứng</div>
                </div>
              </label>
              <label style="display: flex; align-items: flex-start; gap: 8px; padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 6px; cursor: pointer;">
                <input type="checkbox" class="chk-cpms-report-table" value="consolidated" checked style="margin-top: 3px;">
                <div>
                  <div style="font-weight: 700;">4. Consolidated Contract Report</div>
                  <div style="font-size: 0.74rem; color: var(--text-muted);">Bảng tổng hợp theo từng Hợp đồng</div>
                </div>
              </label>
            </div>
          </div>
        </div>

        <div class="modal-footer" style="padding: 12px 20px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end; gap: 10px;">
          <button type="button" class="button button-outline btn-close-export-modal">Hủy</button>
          <button type="button" id="btn-confirm-cpms-export" class="button button-primary" style="font-weight: 700;">
            <i class="fa-solid fa-download"></i> Xuất Excel (.xlsx)
          </button>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    const closeModal = () => modal.remove();
    modal.querySelectorAll('.btn-close-export-modal').forEach((b) => b.addEventListener('click', closeModal));
    modal.addEventListener('click', (e) => {
      if (e.target === modal) closeModal();
    });

    modal.querySelectorAll('input[name="cpms_exp_period"]').forEach((r) => {
      r.addEventListener('change', () => {
        const mode = r.value;
        const wrap = modal.querySelector('#cpms-exp-period-inputs');
        const monthSel = modal.querySelector('#cpms-exp-month');
        if (wrap) wrap.style.display = mode === 'all' ? 'none' : 'flex';
        if (monthSel) monthSel.style.display = mode === 'month' ? 'block' : 'none';
      });
    });

    modal.querySelector('#btn-cpms-exp-toggle-all')?.addEventListener('click', () => {
      const boxes = Array.from(modal.querySelectorAll('.chk-cpms-report-table'));
      const allChecked = boxes.every((b) => b.checked);
      boxes.forEach((b) => { b.checked = !allChecked; });
    });

    modal.querySelector('#btn-confirm-cpms-export')?.addEventListener('click', async () => {
      const tables = Array.from(modal.querySelectorAll('.chk-cpms-report-table:checked')).map((b) => b.value);
      if (tables.length === 0) {
        this.showAppAlert?.('Vui lòng chọn ít nhất 1 mẫu báo cáo trong mục Report Table.');
        return;
      }
      const includeCanceled = Boolean(modal.querySelector('#chk-cpms-exp-canceled')?.checked);
      const periodMode = modal.querySelector('input[name="cpms_exp_period"]:checked')?.value || 'all';
      const periodYear = Number(modal.querySelector('#cpms-exp-year')?.value) || curYear;
      const periodMonth = Number(modal.querySelector('#cpms-exp-month')?.value) || curMonth;
      closeModal();
      await this.exportCpmsPlusReports({
        selectedContracts,
        includeCanceled,
        periodMode,
        periodYear,
        periodMonth,
        tables,
      });
    });
  }

  /**
   * Xuất file Excel (.xlsx) gồm tối đa 4 sheet tương ứng 4 mẫu của CPMS Plus
   */
  async exportCpmsPlusReports({
    selectedContracts,
    includeCanceled = false,
    periodMode = 'all',
    periodYear = new Date().getFullYear(),
    periodMonth = new Date().getMonth() + 1,
    tables = ['contract_info', 'doc_tracking', 'payment_report', 'consolidated'],
  }) {
    if (!window.ExcelJS) {
      this.showAppAlert?.('Thư viện xuất báo cáo Excel (ExcelJS) chưa sẵn sàng. Vui lòng tải lại trang.');
      return;
    }

    const contractsToExport = includeCanceled
      ? selectedContracts
      : selectedContracts.filter((c) => !this.isContractOrAncestorCanceled(c));

    if (contractsToExport.length === 0) {
      this.showAppAlert?.('Không có hợp đồng hợp lệ nào để xuất báo cáo.');
      return;
    }

    const matchPeriod = (rawDate) => {
      if (periodMode === 'all') return true;
      const d = this.parsePaymentDateObj(rawDate);
      if (!d) return false;
      if (d.getFullYear() !== periodYear) return false;
      if (periodMode === 'month' && d.getMonth() + 1 !== periodMonth) return false;
      return true;
    };

    const curPrj = this.projects.find((p) => p.id === this.currentProjectId);
    const rawPrjName = String(curPrj?.name || this.currentProjectId || 'DỰ ÁN').trim();
    const prjUpper = rawPrjName.toUpperCase();
    const prjTitle = prjUpper.startsWith('DỰ ÁN') ? prjUpper : `DỰ ÁN ${prjUpper}`;
    const periodText = periodMode === 'all'
      ? 'TOÀN BỘ THỜI GIAN'
      : periodMode === 'year'
      ? `NĂM ${periodYear}`
      : `THÁNG ${String(periodMonth).padStart(2, '0')}/${periodYear}`;

    const wb = new window.ExcelJS.Workbook();
    wb.creator = 'MAIO CPMS';
    wb.created = new Date();

    const baseFont = { name: 'Times New Roman', size: 11 };
    const thinBorder = {
      top: { style: 'thin', color: { argb: 'FF94A3B8' } },
      left: { style: 'thin', color: { argb: 'FF94A3B8' } },
      bottom: { style: 'thin', color: { argb: 'FF94A3B8' } },
      right: { style: 'thin', color: { argb: 'FF94A3B8' } },
    };
    const styleHeaderRow = (row) => {
      row.height = 34;
      row.eachCell((cell) => {
        cell.font = { ...baseFont, size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.border = thinBorder;
      });
    };
    const calcWrappedRowHeight = (ws, values, minHeight = 24, lineHeight = 15.5) => {
      let maxLines = 1;
      (values || []).forEach((val, idx) => {
        const text = String(val ?? '').trim();
        if (!text) return;
        const colW = Number(ws.columns?.[idx]?.width) || 20;
        const charsPerLine = Math.max(8, Math.floor((colW - 2) * 0.92));
        let lines = 0;
        text.split(/\r?\n/).forEach((para) => {
          lines += Math.max(1, Math.ceil(para.length / charsPerLine));
        });
        if (lines > maxLines) maxLines = lines;
      });
      return Math.max(minHeight, maxLines * lineHeight + 8);
    };

    const treeRowsAll = this.buildCompanyContractTreeRows(contractsToExport);
    const contractByIdMap = new Map((this.contracts || []).map((c) => [c.id, c]));

    // MẪU 1: Contract Information
    if (tables.includes('contract_info')) {
      const ws = wb.addWorksheet('1_Contract_Info', {
        pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
      });
      ws.columns = [
        { width: 7 }, { width: 28 }, { width: 10 }, { width: 15 }, { width: 40 },
        { width: 32 }, { width: 22 }, { width: 16 }, { width: 32 }, { width: 22 }, { width: 16 },
        { width: 13 }, { width: 13 }, { width: 20 }, { width: 13 }, { width: 24 },
      ];
      const r1 = ws.addRow([`DANH MỤC THÔNG TIN HỢP ĐỒNG & PHỤ LỤC - ${prjTitle}`]);
      ws.mergeCells('A1:P1');
      r1.height = 28;
      r1.getCell(1).font = { ...baseFont, size: 13, bold: true };
      r1.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };

      const hRow = ws.addRow([
        'TT', 'Số hiệu HĐ / Phụ lục', 'Nhóm', 'Loại HĐ', 'Phạm vi công việc',
        'Bên A (Chủ đầu tư / Tổng thầu)', 'Người đại diện Bên A', 'MST Bên A',
        'Bên B (Nhà thầu / NCC)', 'Người đại diện Bên B', 'MST Bên B',
        'Ngày ký', 'Hết hạn', 'Giá trị ký kết (VNĐ)', 'Tình trạng', 'Tài khoản ngân hàng',
      ]);
      styleHeaderRow(hRow);

      treeRowsAll.forEach(({ contract: c, level, treeNo }) => {
        const st = this.calculateTotals(c);
        const parentC = c.parent_id ? contractByIdMap.get(c.parent_id) : null;
        const repA = c.rep_a || parentC?.rep_a || '';
        const mstA = c.tax_code_a || parentC?.tax_code_a || '';
        const repB = [c.rep_b || parentC?.rep_b, c.rep_b2 || parentC?.rep_b2].filter(Boolean).join(' / ');
        const mstB = c.tax_code || parentC?.tax_code || '';
        const rowValues = [
          treeNo,
          `${level > 0 ? '  ↳ ' : ''}${c.contract_no || c.id}`,
          `Nhóm ${c.group || 'B'}`,
          c.category || '',
          c.scope_of_work || '',
          c.company_a || '',
          repA,
          mstA,
          [c.company_b, c.company_b2].filter(Boolean).join(' / '),
          repB,
          mstB,
          c.signing_date ? this.formatDate(c.signing_date) : '',
          c.end_date ? this.formatDate(c.end_date) : '',
          st.baseVal || 0,
          c.status || '',
          [c.bank_account, c.bank_name].filter(Boolean).join(' - '),
        ];
        const row = ws.addRow(rowValues);
        row.height = calcWrappedRowHeight(ws, rowValues, 24, 15.5);
        for (let col = 1; col <= 16; col++) {
          const cell = row.getCell(col);
          cell.font = { ...baseFont, size: 10.5, bold: level === 0 };
          cell.border = thinBorder;
          if ([1, 3, 8, 11, 12, 13, 15].includes(col)) {
            cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
          } else if (col === 14) {
            cell.alignment = { horizontal: 'right', vertical: 'middle' };
            cell.numFmt = '#,##0';
          } else {
            cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
          }
        }
      });
    }

    // MẪU 2: Document Tracking
    if (tables.includes('doc_tracking')) {
      const ws = wb.addWorksheet('2_Document_Tracking', {
        pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
      });
      ws.columns = [
        { width: 7 }, { width: 24 }, { width: 24 }, { width: 10 },
        { width: 38 }, { width: 10 }, { width: 10 }, { width: 13 }, { width: 13 }, { width: 13 }, { width: 26 }, { width: 26 },
      ];
      const r1 = ws.addRow([`THEO DÕI HỒ SƠ & CHỨNG TỪ (${periodText}) - ${prjTitle}`]);
      ws.mergeCells('A1:L1');
      r1.height = 28;
      r1.getCell(1).font = { ...baseFont, size: 13, bold: true };
      r1.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };

      const hRow = ws.addRow([
        'TT', 'Số hiệu HĐ', 'Số công văn / HS', 'Loại',
        'Tiêu đề tài liệu', 'Bên gửi', 'Bên nhận', 'Ngày nhận', 'Ngày HT', 'Tình trạng', 'Hồ sơ kèm theo', 'Ghi chú',
      ]);
      styleHeaderRow(hRow);

      let docSeq = 0;
      const contractMap = new Map(contractsToExport.map((c) => [c.id, c]));
      const docsMatched = (this.documents || []).filter((d) => {
        if (!contractMap.has(d.contract_id)) return false;
        const c = contractMap.get(d.contract_id);
        const rec = this.getDocReceivedDate(d, c);
        const comp = this.getDocCompletedDate(d, c);
        return matchPeriod(comp || rec);
      });

      docsMatched.forEach((d) => {
        docSeq += 1;
        const c = contractMap.get(d.contract_id);
        const rec = this.getDocReceivedDate(d, c);
        const comp = this.getDocCompletedDate(d, c);
        const rowValues = [
          docSeq,
          c?.contract_no || d.contract_id || '',
          d.doc_no || '',
          d.category || '',
          d.title || '',
          d.issuer || '',
          d.recipients || '',
          rec ? this.formatDate(rec) : '',
          comp ? this.formatDate(comp) : '',
          d.status || '',
          d.supporting_docs || '',
          d.notes || d.note || '',
        ];
        const row = ws.addRow(rowValues);
        row.height = calcWrappedRowHeight(ws, rowValues, 24, 15);
        for (let col = 1; col <= 12; col++) {
          const cell = row.getCell(col);
          cell.font = { ...baseFont, size: 10 };
          cell.border = thinBorder;
          cell.alignment = {
            horizontal: [1, 4, 6, 7, 8, 9, 10].includes(col) ? 'center' : 'left',
            vertical: 'middle',
            wrapText: true,
          };
        }
      });
    }

    // MẪU 3: Payment Report (giữ nguyên chuẩn mẫu Báo cáo dòng tiền)
    if (tables.includes('payment_report')) {
      this.appendPaymentReportSheet(wb, contractsToExport, { prjTitle, periodText, matchPeriod });
    }

    // MẪU 4: Consolidated Contract Report
    if (tables.includes('consolidated')) {
      const ws = wb.addWorksheet('4_Consolidated_Report', {
        pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
      });
      ws.columns = [
        { width: 7 }, { width: 28 }, { width: 28 }, { width: 10 }, { width: 14 },
        { width: 20 }, { width: 20 }, { width: 20 }, { width: 20 }, { width: 20 }, { width: 20 }, { width: 12 }, { width: 10 },
      ];
      const r1 = ws.addRow([`BÁO CÁO TỔNG HỢP HỢP ĐỒNG (${periodText}) - ${prjTitle}`]);
      ws.mergeCells('A1:M1');
      r1.height = 28;
      r1.getCell(1).font = { ...baseFont, size: 13, bold: true };
      r1.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };

      const hRow = ws.addRow([
        'TT', 'Số hiệu HĐ / Phụ lục', 'Đối tác', 'Nhóm', 'Loại HĐ',
        'Giá trị Hợp đồng', 'KL hoàn thành', 'KL nghiệm thu', 'Đề nghị TT',
        'Đã thanh toán / Tạm ứng', 'Còn lại / Chênh lệch', 'Tỷ lệ (%)', 'Số đợt',
      ]);
      styleHeaderRow(hRow);

      let sumSigned = 0; let sumAct = 0; let sumAcc = 0; let sumReq = 0; let sumPaid = 0; let sumRem = 0; let sumIpc = 0;
      treeRowsAll.forEach(({ contract: c, level, treeNo }) => {
        const st = this.calculateTotals(c);
        const realPayments = this.getRealPayments(c.id).filter((p) => matchPeriod(p.payment_date));
        const actVnd = realPayments.reduce((s, p) => s + this.getPaymentVnd(p, 'actual_volume', 'actual_vol'), 0);
        const accVnd = periodMode === 'all' ? st.totalAccepted : realPayments.reduce((s, p) => s + this.getPaymentVnd(p, 'accepted_vol'), 0);
        const reqVnd = periodMode === 'all' ? st.totalRequested : realPayments.reduce((s, p) => s + this.getPaymentVnd(p, 'request_amount'), 0);
        const paidVnd = periodMode === 'all' ? st.totalPaid : realPayments.reduce((s, p) => s + this.getPaymentVnd(p, 'paid_amount'), 0);
        const remVnd = reqVnd - paidVnd;
        const rate = st.totalSigned > 0 ? Math.round((paidVnd / st.totalSigned) * 1000) / 10 : 0;

        if (level === 0) {
          sumSigned += st.totalSigned;
          sumAct += actVnd;
          sumAcc += accVnd;
          sumReq += reqVnd;
          sumPaid += paidVnd;
          sumRem += remVnd;
          sumIpc += realPayments.length;
        }

        const partner = (c.group === 'A' ? c.company_a : c.company_b || c.company_a) || '';
        const rowValues = [
          treeNo,
          `${level > 0 ? '  ↳ ' : ''}${c.contract_no || c.id}`,
          partner,
          `Nhóm ${c.group || 'B'}`,
          c.category || '',
          st.totalSigned,
          actVnd,
          accVnd,
          reqVnd,
          paidVnd,
          remVnd,
          `${rate}%`,
          `${realPayments.length} đợt`,
        ];
        const row = ws.addRow(rowValues);
        row.height = calcWrappedRowHeight(ws, rowValues, 24, 15.5);
        for (let col = 1; col <= 13; col++) {
          const cell = row.getCell(col);
          cell.font = { ...baseFont, size: 10.5, bold: level === 0 };
          cell.border = thinBorder;
          if ([1, 4, 12, 13].includes(col)) {
            cell.alignment = { horizontal: 'center', vertical: 'middle' };
          } else if (col >= 6 && col <= 11) {
            cell.alignment = { horizontal: 'right', vertical: 'middle' };
            cell.numFmt = '#,##0';
          } else {
            cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
          }
        }
      });

      const totRow = ws.addRow([
        '', 'TỔNG CỘNG (CÁC HỢP ĐỒNG GỐC)', '', '', '',
        sumSigned, sumAct, sumAcc, sumReq, sumPaid, sumRem,
        sumSigned > 0 ? `${Math.round((sumPaid / sumSigned) * 1000) / 10}%` : '0%',
        `${sumIpc} đợt`,
      ]);
      totRow.height = 24;
      for (let col = 1; col <= 13; col++) {
        const cell = totRow.getCell(col);
        cell.font = { ...baseFont, size: 11, bold: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
        cell.border = thinBorder;
        if (col >= 6 && col <= 11) {
          cell.alignment = { horizontal: 'right', vertical: 'middle' };
          cell.numFmt = '#,##0';
        } else {
          cell.alignment = { horizontal: col === 2 ? 'left' : 'center', vertical: 'middle' };
        }
      }
    }

    const today = new Date().toISOString().slice(0, 10);
    const grpTag = this.overviewFilterGroup === 'A' ? 'AllA' : this.overviewFilterGroup === 'B' ? 'AllB' : 'TongHop';
    const fileName = `CPMS_Report_${grpTag}_${today}.xlsx`;

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 5000);

    this.showLocalSaveStatus(`Đã xuất báo cáo CPMS Plus "${fileName}" (${tables.length} mẫu / ${contractsToExport.length} HĐ)!`);
  }

  appendPaymentReportSheet(wb, selectedContracts, { prjTitle, periodText, matchPeriod }) {
    const ws = wb.addWorksheet('3_Payment_Report', {
      pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
    });
    ws.columns = [
      { key: 'tt', width: 8 },
      { key: 'content', width: 56 },
      { key: 'contract_val', width: 20 },
      { key: 'actual_vol', width: 20 },
      { key: 'accepted_vol', width: 20 },
      { key: 'request_amt', width: 20 },
      { key: 'paid_amt', width: 20 },
      { key: 'remaining', width: 20 },
      { key: 'invoice', width: 16 },
      { key: 'note', width: 26 },
    ];
    const baseFont = { name: 'Times New Roman', size: 11 };
    const thinBorder = {
      top: { style: 'thin', color: { argb: 'FF94A3B8' } },
      left: { style: 'thin', color: { argb: 'FF94A3B8' } },
      bottom: { style: 'thin', color: { argb: 'FF94A3B8' } },
      right: { style: 'thin', color: { argb: 'FF94A3B8' } },
    };
    const titleRow = ws.addRow([
      `BÁO CÁO TÌNH HÌNH THỰC HIỆN HỢP ĐỒNG VÀ THANH TOÁN (${periodText}) - ${prjTitle}`,
    ]);
    ws.mergeCells('A1:J1');
    titleRow.height = 32;
    titleRow.getCell(1).font = { ...baseFont, size: 13, bold: true, color: { argb: 'FF0F172A' } };
    titleRow.getCell(1).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

    const unitRow = ws.addRow(['', '', '', '', '', '', '', '', '', 'Đvt: VNĐ']);
    unitRow.height = 18;
    unitRow.getCell(10).font = { ...baseFont, size: 10, italic: true };
    unitRow.getCell(10).alignment = { horizontal: 'right', vertical: 'middle' };

    const headers = [
      'TT', 'Nội dung', 'Giá trị Hợp đồng\n(đã bao gồm VAT)', 'Giá trị sản lượng thực hiện\n(đã bao gồm VAT)',
      'Giá trị sản lượng đã được nghiệm thu\n(đã bao gồm VAT)', 'Giá trị đề nghị thanh toán / tạm ứng\n(đã bao gồm VAT)',
      'Giá trị đã được thanh toán / tạm ứng\n(đã bao gồm VAT)', 'Chênh lệch sau khi giải ngân\n(VNĐ - đã bao gồm VAT)',
      'Số hóa đơn VAT', 'Ghi chú',
    ];
    const headerRow = ws.addRow(headers);
    headerRow.height = 44;
    headerRow.eachCell((cell) => {
      cell.font = { ...baseFont, size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cell.border = thinBorder;
    });

    const estimateRowHeight = (text, colChars = 50, minH = 20) => {
      const s = String(text || '');
      const lines = Math.max(1, Math.ceil(s.length / colChars));
      return Math.max(minH, lines * 15 + 6);
    };
    const styleDataRow = (row, { isContract = false, isRoot = false, isTotal = false } = {}) => {
      const contentLen = String(row.getCell(2).value || '').length;
      row.height = isTotal ? 24 : estimateRowHeight(row.getCell(2).value, 50, isContract ? 24 : 20);
      for (let c = 1; c <= 10; c++) {
        const cell = row.getCell(c);
        cell.font = { ...baseFont, size: isTotal ? 11 : 10.5, bold: isTotal || isContract, color: { argb: isRoot ? 'FF1E3A8A' : 'FF0F172A' } };
        if (isTotal) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
        else if (isRoot) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } };
        else if (isContract) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
        cell.border = thinBorder;
        if (c === 1) cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        else if (c >= 3 && c <= 8) {
          cell.alignment = { horizontal: 'right', vertical: 'middle' };
          if (typeof cell.value === 'number') cell.numFmt = '#,##0';
        } else if (c === 9) cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        else {
          cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
          if (c === 10 && contentLen > 0) row.height = Math.max(row.height, estimateRowHeight(cell.value, 24, 20));
        }
      }
    };

    const selectedA = selectedContracts.filter((c) => (c.group || 'B') === 'A');
    const selectedB = selectedContracts.filter((c) => (c.group || 'B') !== 'A');
    const hasBothGroups = selectedA.length > 0 && selectedB.length > 0;
    const selectedIdSet = new Set(selectedContracts.map((item) => item.id));
    const isMultiCompany = this.overviewSelectedCompanies.size > 1;

    const writeGroupSection = (groupContracts, sectionTitle, totalLabel) => {
      let gSigned = 0; let gActual = 0; let gAccepted = 0; let gRequested = 0; let gPaid = 0; let gRemaining = 0; let gRootCount = 0;
      if (sectionTitle) {
        const secRow = ws.addRow(['', sectionTitle]);
        ws.mergeCells(`B${secRow.number}:J${secRow.number}`);
        styleDataRow(secRow, { isContract: true, isRoot: true });
      }
      this.buildCompanyContractTreeRows(groupContracts).forEach(({ contract: c, level, treeNo }) => {
        if (level === 0) gRootCount += 1;
        const st = this.calculateTotals(c);
        const realPayments = this.getRealPayments(c.id).filter((p) => matchPeriod(p.payment_date));
        const actualVnd = realPayments.reduce((s, p) => s + this.getPaymentVnd(p, 'actual_volume', 'actual_vol'), 0);
        const displayPayments = realPayments.filter((p) => p.contract_id === c.id || !selectedIdSet.has(p.contract_id));

        if (level === 0 && !this.isContractOrAncestorCanceled(c)) {
          gSigned += st.totalSigned;
          gActual += actualVnd;
          gAccepted += st.totalAccepted;
          gRequested += st.totalRequested;
          gPaid += st.totalPaid;
          gRemaining += st.remaining;
        }

        const signDateStr = c.signing_date ? ` ký ngày ${this.formatDate(c.signing_date)}` : '';
        const indentPrefix = level > 0 ? `${'  '.repeat(level)}↳ ` : '';
        const kindLabel = level > 0 ? 'Phụ lục số' : 'Hợp đồng số';
        const partnerSuffix = isMultiCompany ? ` [${c.group === 'A' ? c.company_a : c.company_b || c.company_a || ''}]` : '';
        const contractTitle = `${indentPrefix}${kindLabel}: ${c.contract_no || c.id}${signDateStr}${partnerSuffix}${c.scope_of_work ? ' - ' + c.scope_of_work : ''}`;

        const contractRow = ws.addRow([treeNo, contractTitle, st.totalSigned, actualVnd, st.totalAccepted, st.totalRequested, st.totalPaid, st.remaining, '', c.status || '']);
        styleDataRow(contractRow, { isContract: true, isRoot: level === 0 });

        displayPayments.forEach((p, pIdx) => {
          const pAct = this.getPaymentVnd(p, 'actual_volume', 'actual_vol');
          const pAcc = this.getPaymentVnd(p, 'accepted_vol');
          const pReq = this.getPaymentVnd(p, 'request_amount');
          const pPaid = this.getPaymentVnd(p, 'paid_amount');
          const pRem = pReq - pPaid;
          const pLabel = this.getPaymentContent(p) || `Đợt thanh toán ${pIdx + 1}`;
          const pDateStr = p.payment_date ? ` (${this.formatDate(p.payment_date)})` : '';
          const payRow = ws.addRow([
            `${treeNo}.${pIdx + 1}`, `${'  '.repeat(level + 1)}${pLabel}${pDateStr}`,
            null, pAct || null, pAcc || null, pReq || null, pPaid || null, pRem || null, p.invoice_ref || '', p.note || '',
          ]);
          styleDataRow(payRow);
        });
      });

      const groupTotalRow = ws.addRow([gRootCount + 1, totalLabel, gSigned, gActual, gAccepted, gRequested, gPaid, gRemaining, '', '']);
      styleDataRow(groupTotalRow, { isTotal: true });
      return { gSigned, gActual, gAccepted, gRequested, gPaid, gRemaining };
    };

    if (hasBothGroups) {
      const totA = writeGroupSection(selectedA, 'NHÓM A — HỢP ĐỒNG CHỦ ĐẦU TƯ (THU)', 'Tổng cộng Nhóm A (Thu)');
      const totB = writeGroupSection(selectedB, 'NHÓM B — HỢP ĐỒNG THẦU PHỤ / NCC (CHI)', 'Tổng cộng Nhóm B (Chi)');
      const diffRow = ws.addRow([
        '', 'Chênh lệch dòng tiền (Thu A - Chi B)',
        totA.gSigned - totB.gSigned, totA.gActual - totB.gActual, totA.gAccepted - totB.gAccepted,
        totA.gRequested - totB.gRequested, totA.gPaid - totB.gPaid, totA.gRemaining - totB.gRemaining, '', '',
      ]);
      styleDataRow(diffRow, { isTotal: true });
    } else if (selectedA.length > 0) {
      writeGroupSection(selectedA, '', 'Tổng cộng Nhóm A (Thu)');
    } else {
      writeGroupSection(selectedB, '', 'Tổng cộng Nhóm B (Chi)');
    }
  }

  /**
   * Xuất Báo cáo Tình hình Thực hiện Hợp đồng và Thanh toán theo mẫu Excel (.xlsx) định dạng chuẩn đẹp
   */
  async exportCompanyCashflowReportCsv() {
    if (!this.overviewSelectedCompanies || this.overviewSelectedCompanies.size === 0) return;
    const selectedCompanyList = Array.from(this.overviewSelectedCompanies);
    const companyContracts = this.getFilteredOverviewContracts(this.overviewSelectedCompanies);
    const selectedContracts = companyContracts.filter((c) => this.overviewSelectedContractIds.has(c.id));
    if (selectedContracts.length === 0) return;

    if (!window.ExcelJS) {
      this.showAppAlert?.('Thư viện xuất báo cáo Excel (ExcelJS) chưa sẵn sàng. Vui lòng tải lại trang.');
      return;
    }

    const curPrj = this.projects.find((p) => p.id === this.currentProjectId);
    const rawPrjName = String(curPrj?.name || this.currentProjectId || 'DỰ ÁN').trim();
    const prjUpper = rawPrjName.toUpperCase();
    const prjTitle = prjUpper.startsWith('DỰ ÁN') ? prjUpper : `DỰ ÁN ${prjUpper}`;
    const isMultiCompany = selectedCompanyList.length > 1;
    const allCompaniesCount = this.getProjectCompanies().length;
    const isAllCompanies = selectedCompanyList.length >= allCompaniesCount && allCompaniesCount > 1;
    const partnerLabel = !isMultiCompany
      ? `ĐỐI TÁC ${selectedCompanyList[0].trim().toUpperCase()}`
      : isAllCompanies
      ? `TẤT CẢ ĐỐI TÁC (${selectedCompanyList.length} CÔNG TY)`
      : `TỔNG HỢP ${selectedCompanyList.length} ĐỐI TÁC (${selectedCompanyList.slice(0, 3).map((n) => n.trim().toUpperCase()).join(', ')}${selectedCompanyList.length > 3 ? ', ...' : ''})`;

    const wb = new window.ExcelJS.Workbook();
    wb.creator = 'MAIO CPMS';
    wb.created = new Date();

    const ws = wb.addWorksheet('BaoCao_DongTien', {
      pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
    });

    ws.columns = [
      { key: 'tt', width: 8 },
      { key: 'content', width: 56 },
      { key: 'contract_val', width: 20 },
      { key: 'actual_vol', width: 20 },
      { key: 'accepted_vol', width: 20 },
      { key: 'request_amt', width: 20 },
      { key: 'paid_amt', width: 20 },
      { key: 'remaining', width: 20 },
      { key: 'invoice', width: 16 },
      { key: 'note', width: 26 },
    ];

    const baseFont = { name: 'Times New Roman', size: 11 };
    const thinBorder = {
      top: { style: 'thin', color: { argb: 'FF94A3B8' } },
      left: { style: 'thin', color: { argb: 'FF94A3B8' } },
      bottom: { style: 'thin', color: { argb: 'FF94A3B8' } },
      right: { style: 'thin', color: { argb: 'FF94A3B8' } },
    };

    // Dòng 1: Tiêu đề báo cáo
    const titleRow = ws.addRow([
      `BÁO CÁO TÌNH HÌNH THỰC HIỆN HỢP ĐỒNG VÀ THANH TOÁN CỦA ${prjTitle} - ${partnerLabel}`,
    ]);
    ws.mergeCells('A1:J1');
    titleRow.height = 32;
    titleRow.getCell(1).font = { ...baseFont, size: 13, bold: true, color: { argb: 'FF0F172A' } };
    titleRow.getCell(1).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

    // Dòng 2: Đơn vị tính
    const unitRow = ws.addRow(['', '', '', '', '', '', '', '', '', 'Đvt: VNĐ']);
    unitRow.height = 18;
    unitRow.getCell(10).font = { ...baseFont, size: 10, italic: true };
    unitRow.getCell(10).alignment = { horizontal: 'right', vertical: 'middle' };

    // Dòng 3: Header bảng
    const headers = [
      'TT',
      'Nội dung',
      'Giá trị Hợp đồng\n(đã bao gồm VAT)',
      'Giá trị sản lượng thực hiện\n(đã bao gồm VAT)',
      'Giá trị sản lượng đã được nghiệm thu\n(đã bao gồm VAT)',
      'Giá trị đề nghị thanh toán / tạm ứng\n(đã bao gồm VAT)',
      'Giá trị đã được thanh toán / tạm ứng\n(đã bao gồm VAT)',
      'Chênh lệch sau khi giải ngân\n(VNĐ - đã bao gồm VAT)',
      'Số hóa đơn VAT',
      'Ghi chú',
    ];
    const headerRow = ws.addRow(headers);
    headerRow.height = 44;
    headerRow.eachCell((cell) => {
      cell.font = { ...baseFont, size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cell.border = thinBorder;
    });

    const estimateRowHeight = (text, colChars = 50, minH = 20) => {
      const s = String(text || '');
      const lines = Math.max(1, Math.ceil(s.length / colChars));
      return Math.max(minH, lines * 15 + 6);
    };

    const styleDataRow = (row, { isContract = false, isRoot = false, isTotal = false } = {}) => {
      const contentLen = String(row.getCell(2).value || '').length;
      row.height = isTotal ? 24 : estimateRowHeight(row.getCell(2).value, 50, isContract ? 24 : 20);
      for (let c = 1; c <= 10; c++) {
        const cell = row.getCell(c);
        cell.font = {
          ...baseFont,
          size: isTotal ? 11 : 10.5,
          bold: isTotal || isContract,
          color: { argb: isRoot ? 'FF1E3A8A' : 'FF0F172A' },
        };
        if (isTotal) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
        } else if (isRoot) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } };
        } else if (isContract) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
        }
        cell.border = thinBorder;

        if (c === 1) {
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        } else if (c >= 3 && c <= 8) {
          cell.alignment = { horizontal: 'right', vertical: 'middle' };
          if (typeof cell.value === 'number') {
            cell.numFmt = '#,##0';
          }
        } else if (c === 9) {
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        } else {
          cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
          if (c === 10 && contentLen > 0) {
            row.height = Math.max(row.height, estimateRowHeight(cell.value, 24, 20));
          }
        }
      }
    };

    const selectedA = selectedContracts.filter((c) => (c.group || 'B') === 'A');
    const selectedB = selectedContracts.filter((c) => (c.group || 'B') !== 'A');
    const hasBothGroups = selectedA.length > 0 && selectedB.length > 0;
    const selectedIdSet = new Set(selectedContracts.map((item) => item.id));

    const writeGroupSection = (groupContracts, sectionTitle, totalLabel) => {
      let gSigned = 0;
      let gActual = 0;
      let gAccepted = 0;
      let gRequested = 0;
      let gPaid = 0;
      let gRemaining = 0;
      let gRootCount = 0;

      if (sectionTitle) {
        const secRow = ws.addRow(['', sectionTitle]);
        ws.mergeCells(`B${secRow.number}:J${secRow.number}`);
        styleDataRow(secRow, { isContract: true, isRoot: true });
      }

      const treeRows = this.buildCompanyContractTreeRows(groupContracts);
      treeRows.forEach(({ contract: c, level, treeNo }) => {
        if (level === 0) gRootCount += 1;
        const st = this.calculateTotals(c);
        const realPayments = this.getRealPayments(c.id);
        const actualVnd = realPayments.reduce((s, p) => s + this.getPaymentVnd(p, 'actual_volume', 'actual_vol'), 0);
        const displayPayments = realPayments.filter(
          (p) => p.contract_id === c.id || !selectedIdSet.has(p.contract_id)
        );

        if (level === 0 && !this.isContractOrAncestorCanceled(c)) {
          gSigned += st.totalSigned;
          gActual += actualVnd;
          gAccepted += st.totalAccepted;
          gRequested += st.totalRequested;
          gPaid += st.totalPaid;
          gRemaining += st.remaining;
        }

        const signDateStr = c.signing_date ? ` ký ngày ${this.formatDate(c.signing_date)}` : '';
        const indentPrefix = level > 0 ? `${'  '.repeat(level)}↳ ` : '';
        const kindLabel = level > 0 ? 'Phụ lục số' : 'Hợp đồng số';
        const partnerSuffix = isMultiCompany ? ` [${c.group === 'A' ? c.company_a : c.company_b || c.company_a || ''}]` : '';
        const contractTitle = `${indentPrefix}${kindLabel}: ${c.contract_no || c.id}${signDateStr}${partnerSuffix}${c.scope_of_work ? ' - ' + c.scope_of_work : ''}`;

        const contractRow = ws.addRow([
          treeNo,
          contractTitle,
          st.totalSigned,
          actualVnd,
          st.totalAccepted,
          st.totalRequested,
          st.totalPaid,
          st.remaining,
          '',
          c.status || '',
        ]);
        styleDataRow(contractRow, { isContract: true, isRoot: level === 0 });

        displayPayments.forEach((p, pIdx) => {
          const pAct = this.getPaymentVnd(p, 'actual_volume', 'actual_vol');
          const pAcc = this.getPaymentVnd(p, 'accepted_vol');
          const pReq = this.getPaymentVnd(p, 'request_amount');
          const pPaid = this.getPaymentVnd(p, 'paid_amount');
          const pRem = pReq - pPaid;
          const pLabel = this.getPaymentContent(p) || `Đợt thanh toán ${pIdx + 1}`;
          const pDateStr = p.payment_date ? ` (${this.formatDate(p.payment_date)})` : '';

          const payRow = ws.addRow([
            `${treeNo}.${pIdx + 1}`,
            `${'  '.repeat(level + 1)}${pLabel}${pDateStr}`,
            null,
            pAct || null,
            pAcc || null,
            pReq || null,
            pPaid || null,
            pRem || null,
            p.invoice_ref || '',
            p.note || '',
          ]);
          styleDataRow(payRow);
        });
      });

      const groupTotalRow = ws.addRow([
        gRootCount + 1,
        totalLabel,
        gSigned,
        gActual,
        gAccepted,
        gRequested,
        gPaid,
        gRemaining,
        '',
        '',
      ]);
      styleDataRow(groupTotalRow, { isTotal: true });

      return { gSigned, gActual, gAccepted, gRequested, gPaid, gRemaining };
    };

    if (hasBothGroups) {
      const totA = writeGroupSection(selectedA, 'NHÓM A — HỢP ĐỒNG CHỦ ĐẦU TƯ (THU)', 'Tổng cộng Nhóm A (Thu)');
      const totB = writeGroupSection(selectedB, 'NHÓM B — HỢP ĐỒNG THẦU PHỤ / NCC (CHI)', 'Tổng cộng Nhóm B (Chi)');
      const diffRow = ws.addRow([
        '',
        'Chênh lệch dòng tiền (Thu A - Chi B)',
        totA.gSigned - totB.gSigned,
        totA.gActual - totB.gActual,
        totA.gAccepted - totB.gAccepted,
        totA.gRequested - totB.gRequested,
        totA.gPaid - totB.gPaid,
        totA.gRemaining - totB.gRemaining,
        '',
        '',
      ]);
      styleDataRow(diffRow, { isTotal: true });
    } else if (selectedA.length > 0) {
      writeGroupSection(selectedA, '', 'Tổng cộng Nhóm A (Thu)');
    } else {
      writeGroupSection(selectedB, '', 'Tổng cộng Nhóm B (Chi)');
    }

    ws.addRow([]);
    const signRow = ws.addRow([
      '',
      '',
      'LÃNH ĐẠO PHÊ DUYỆT',
      '',
      '',
      'BAN ĐẦU TƯ VÀ QUẢN LÝ DỰ ÁN',
      '',
      '',
      '',
      'Người đề nghị',
    ]);
    const signRowIdx = signRow.number;
    ws.mergeCells(`C${signRowIdx}:D${signRowIdx}`);
    ws.mergeCells(`F${signRowIdx}:G${signRowIdx}`);
    signRow.height = 24;
    [3, 6, 10].forEach((colIdx) => {
      const cell = signRow.getCell(colIdx);
      cell.font = { ...baseFont, size: 11, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    });

    const asciiComp = !isMultiCompany
      ? selectedCompanyList[0]
          .normalize('NFD')
          .replace(/[\u0300-\u036f]/g, '')
          .replace(/đ/g, 'd')
          .replace(/Đ/g, 'D')
          .replace(/[^a-zA-Z0-9]+/g, '_')
          .replace(/^_+|_+$/g, '')
          .slice(0, 36) || 'DoiTac'
      : isAllCompanies
      ? 'TatCa_DoiTac'
      : `${selectedCompanyList.length}_DoiTac`;
    const today = new Date().toISOString().slice(0, 10);
    const fileName = `BaoCao_DongTien_${asciiComp}_${today}.xlsx`;

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 5000);

    this.showLocalSaveStatus(`Đã xuất báo cáo Excel "${fileName}" (${selectedContracts.length} hợp đồng)!`);
  }

  /**
   * Parse ngày linh hoạt từ cột M của sheet NK thanh toan (Excel serial, yyyy-mm-dd, dd/mm/yyyy, kể cả lỗi gõ như 07/10//2022, 23/042024)
   */
  parseNkDateCell(rawVal, swapDateSerial = false) {
    if (rawVal === null || rawVal === undefined || rawVal === '') return '';
    const swapIfValid = (y, m, d) => {
      if (swapDateSerial && d >= 1 && d <= 12 && m >= 1 && m <= 12) {
        return `${String(y).padStart(4, '0')}-${String(d).padStart(2, '0')}-${String(m).padStart(2, '0')}`;
      }
      return `${String(y).padStart(4, '0')}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    };

    if (typeof rawVal === 'number' && Number.isFinite(rawVal) && rawVal > 20000 && rawVal < 80000) {
      if (window.XLSX?.SSF?.parse_date_code) {
        const d = window.XLSX.SSF.parse_date_code(rawVal);
        if (d && d.y && d.m && d.d) {
          return swapIfValid(d.y, d.m, d.d);
        }
      }
      const epoch = new Date(Math.round((rawVal - 25569) * 86400 * 1000));
      if (!isNaN(epoch.getTime())) {
        return swapIfValid(epoch.getUTCFullYear(), epoch.getUTCMonth() + 1, epoch.getUTCDate());
      }
    }

    let s = String(rawVal).trim().replace(/\/{2,}/g, '/');
    if (!s) return '';
    // Nếu là chuỗi ISO yyyy-mm-dd (từ Date Excel xuất sang CSV) -> áp dụng swapDateSerial nếu được bật
    const mIso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (mIso) {
      return swapIfValid(Number(mIso[1]), Number(mIso[2]), Number(mIso[3]));
    }
    // Trường hợp dính số kiểu 23/042024 hoặc 26/082026
    const mJoined = s.match(/^(\d{1,2})\/(\d{2})(\d{4})$/);
    if (mJoined) {
      s = `${mJoined[1]}/${mJoined[2]}/${mJoined[3]}`;
    }
    return this.parseFlexibleDateInput(s) || '';
  }

  /**
   * Khớp ngữ cảnh hợp đồng từ sheet NK thanh toan với danh sách hợp đồng trong dự án
   */
  matchContractFromNkContext(mainLabel, subLabel, groupHint = '') {
    const subNorm = this.removeAccents(String(subLabel || ''));
    const mainNorm = this.removeAccents(String(mainLabel || ''));
    const combined = `${subNorm} ${mainNorm}`.trim();
    if (!combined) return null;

    // 1. Nếu là Chi phí Ban điều hành
    if (combined.includes('chi phi ban') || combined.includes('ban dieu hanh')) {
      const cpb = (this.contracts || []).find((c) => c.is_cpb || c.contract_type === 'CPB');
      if (cpb) return cpb;
    }

    // 2. Ưu tiên khớp theo số hợp đồng (vd 67/2025-HĐKT/EC-HHG, 2310/2024-HĐXD/EC-KD, 01042026/...)
    const allValid = (this.contracts || []).filter((c) => !c.is_cpb);
    const preferredPool = groupHint
      ? [
          ...allValid.filter((c) => (c.group || 'B') === groupHint),
          ...allValid.filter((c) => (c.group || 'B') !== groupHint),
        ]
      : allValid;
    const validContracts = preferredPool;

    for (const c of validContracts) {
      const cNo = this.removeAccents(String(c.contract_no || ''));
      if (cNo.length >= 6 && combined.includes(cNo)) {
        return c;
      }
    }

    // 3. Khớp đặc biệt cho gói con PKG-02 / PKG-03 (hỗ trợ cả "gói 2", "gói thầu 02", "gói 03", "gói thầu 03")
    const pkgPool = groupHint ? allValid.filter((c) => (c.group || 'B') === groupHint) : allValid;
    const searchPkgPool = pkgPool.length > 0 ? pkgPool : allValid;
    if (/\bgoi(?:\s*thau)?\s*0*2\b/.test(subNorm) || subNorm.includes('coc dai tra')) {
      const pkg2 =
        searchPkgPool.find((c) => this.removeAccents(c.contract_no || '') === 'pkg-02') ||
        allValid.find((c) => this.removeAccents(c.contract_no || '') === 'pkg-02');
      if (pkg2) return pkg2;
    }
    if (/\bgoi(?:\s*thau)?\s*0*3\b/.test(subNorm) || subNorm.includes('phan than')) {
      const pkg3 =
        searchPkgPool.find((c) => this.removeAccents(c.contract_no || '') === 'pkg-03') ||
        allValid.find((c) => this.removeAccents(c.contract_no || '') === 'pkg-03');
      if (pkg3) return pkg3;
    }

    // 3b. Khớp Phụ lục Hợp đồng Nhóm A: PLHĐ 21 / Phụ lục 21 / PL 21 -> APP-21 (hoặc APP-05)
    const groupAContracts = validContracts.filter((c) => c.group === 'A');
    const extractPlNum = (txt) => {
      const m = String(txt || '').match(/(?:plhd|phu\s*luc|app|pl)\s*(?:so|no)?[\s\-.:]*0*(\d+)\b/i);
      return m ? parseInt(m[1], 10) : null;
    };
    const plNum = extractPlNum(subNorm) ?? extractPlNum(mainNorm);
    if (plNum !== null && !isNaN(plNum)) {
      const appMatch = groupAContracts.find((c) => {
        const cNoNorm = this.removeAccents(String(c.contract_no || ''));
        const mApp = cNoNorm.match(/^app[-\s]*0*(\d+)$/i) || cNoNorm.match(/(?:pl|app)[-\s]*0*(\d+)\b/i);
        return mApp && parseInt(mApp[1], 10) === plNum;
      });
      if (appMatch) return appMatch;
    }

    // 3c. Khớp Hợp đồng Tổng thầu / Hợp đồng chính Nhóm A
    if (
      combined.includes('tong thau') ||
      combined.includes('hop dong chinh') ||
      combined.includes('68/2022')
    ) {
      const mainA = groupAContracts.find((c) => !c.parent_id) || groupAContracts[0];
      if (mainA) return mainA;
    }

    // 3d. Khớp theo scope_of_work cho các phụ lục Nhóm A (khi file chỉ ghi tên hạng mục)
    if (groupAContracts.length > 0) {
      let bestScopeA = null;
      let bestScopeScore = 0;
      for (const c of groupAContracts) {
        const scopeNorm = this.removeAccents(String(c.scope_of_work || ''));
        if (scopeNorm.length < 8) continue;
        const words = scopeNorm.split(/\s+/).filter((w) => w.length >= 3);
        if (words.length < 3) continue;
        const hits = words.filter((w) => combined.includes(w)).length;
        const ratio = hits / words.length;
        if (hits >= 4 && ratio >= 0.7 && ratio > bestScopeScore) {
          bestScopeScore = ratio;
          bestScopeA = c;
        }
      }
      if (bestScopeA) return bestScopeA;
    }

    // 4. Khớp theo tên công ty (company_b hoặc company_a)
    let bestContract = null;
    let bestScore = 0;
    for (const c of validContracts) {
      const compName = this.removeAccents(String(c.company_b || c.company_a || ''));
      if (!compName) continue;
      // Bỏ tiền tố công ty chung để so khớp lõi tên
      const core = compName
        .replace(/cong ty|co phan|tnhh|mtv|dich vu|xay dung|thuong mai|ky thuat|dau tu|san xuat|thiet bi/g, ' ')
        .trim()
        .split(/\s+/)
        .filter((w) => w.length >= 2);
      if (core.length === 0) continue;
      const hit = core.filter((w) => combined.includes(w)).length;
      const ratio = hit / core.length;
      const hasStrongWord = core.some((w) => w.length >= 3 && combined.includes(w));
      const score = ratio * 10 + hit * 0.5;
      if (hit >= 1 && (hit >= 2 || hasStrongWord) && ratio >= 0.6 && score > bestScore) {
        bestScore = score;
        bestContract = c;
      }
    }
    return bestContract;
  }

  /**
   * Đọc file Excel/CSV (sheet NK thanh toan, cột L = số ĐN, cột M = ngày ĐN) và đối chiếu với tab Giải ngân
   */
  async parseNkThanhToanFile(file, { swapDateSerial = false, autoDetectUsDates = false, sheetName = '', colMap = null, startRow = null } = {}) {
    if (!window.XLSX) {
      throw new Error('Thư viện đọc Excel (SheetJS) chưa sẵn sàng.');
    }
    const buf = await file.arrayBuffer();
    const wb = window.XLSX.read(buf, { type: 'array' });
    const targetSheetName =
      (sheetName && wb.SheetNames.includes(sheetName) ? sheetName : '') ||
      wb.SheetNames.find((n) => this.removeAccents(n).includes('nk thanh toan')) ||
      wb.SheetNames.find((n) => this.removeAccents(n).includes('thanh toan')) ||
      wb.SheetNames[0];

    const ws = wb.Sheets[targetSheetName];
    const rows = window.XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });

    const map = {
      stt: 0,
      content: 1,
      contractCol: -1, // -1 = tự nhận theo dòng cha trong NK thanh toan
      actual: 5,
      accepted: 6,
      request: 7,
      paid: 8,
      note: 10,
      dnNo: 11,
      dnDate: 12,
      exRate: 13,
      ...(colMap || {}),
    };
    const isStandardLayout = !colMap || (map.dnNo === 11 && map.dnDate === 12 && map.contractCol === -1);

    const swapIsoDayMonth = (iso) => {
      const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
      if (!m) return '';
      const mm = Number(m[2]);
      const dd = Number(m[3]);
      if (dd >= 1 && dd <= 12 && mm >= 1 && mm <= 12 && mm !== dd) {
        return `${m[1]}-${m[3]}-${m[2]}`;
      }
      return '';
    };

    const parseNum = (v) => {
      if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
      let s = String(v || '').trim();
      if (!s || s === '-' || s === '—') return 0;
      s = s.replace(/\s+/g, '');
      // Định dạng VN: 1.000.000 hoặc 1.000.000,50
      if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) {
        s = s.replace(/\./g, '').replace(',', '.');
      } else if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) {
        // Định dạng US: 1,000,000 hoặc 1,000,000.50
        s = s.replace(/,/g, '');
      } else if (/^-?\d+,\d{1,2}$/.test(s)) {
        s = s.replace(',', '.');
      } else {
        s = s.replace(/,/g, '');
      }
      const n = parseFloat(s);
      return Number.isFinite(n) ? n : 0;
    };

    const normalizeDn = (v) =>
      String(v || '')
        .trim()
        .replace(/^ĐN[-_\s]*/i, '')
        .replace(/^DN[-_\s]*/i, '')
        .replace(/^0+(?=\d)/, '')
        .toLowerCase();

    // Tìm dòng bắt đầu phần NK thanh toan (nếu là file tổng hợp nhiều phần)
    let startIdx = Number.isInteger(startRow) && startRow >= 1 ? startRow - 1 : -1;
    if (startIdx < 0) {
      startIdx = rows.findIndex((r) =>
        r.some((cell) => this.removeAccents(String(cell || '')).includes('bang theo doi thanh toan'))
      );
      if (startIdx < 0) startIdx = 0;
    }

    // Lấy gợi ý tên các cột từ dòng tiêu đề đầu tiên tìm thấy
    const maxCols = Math.max(16, ...rows.slice(0, 40).map((r) => (r ? r.length : 0)));
    const colHeaders = Array.from({ length: maxCols }, (_, idx) => {
      const sampleRow = rows.slice(startIdx, startIdx + 15).find((r) => {
        const v = String(r?.[idx] ?? '').trim();
        return v && !/^\d+$/.test(v);
      });
      return sampleRow ? String(sampleRow[idx] ?? '').trim().replace(/\s+/g, ' ').slice(0, 28) : '';
    });

    let currentMainLabel = '';
    let currentSubLabel = '';
    let inSubSection = false;
    const parsedItems = [];
    const contractSummaries = [];
    const usedDbPayIds = new Set();
    let usSwappedOldMatches = 0;
    let directOldMatches = 0;
    const realPays = (this.payments || []).filter((p) => !p.is_header);
    const allContractMap = new Map((this.contracts || []).map((c) => [c.id, c]));
    const activeContractMap = new Map(
      (this.contracts || [])
        .filter((c) => !this.isContractOrAncestorCanceled(c))
        .map((c) => [c.id, c])
    );
    const eqMoney = (a, b) => Math.abs((Number(a) || 0) - (Number(b) || 0)) <= 2;

    for (let i = startIdx; i < rows.length; i++) {
      const r = rows[i] || [];
      const colA = map.stt >= 0 ? String(r[map.stt] ?? '').trim() : '';
      const colB = map.content >= 0 ? String(r[map.content] ?? '').trim() : '';
      const colL = map.dnNo >= 0 ? String(r[map.dnNo] ?? '').trim() : '';
      const colM = map.dnDate >= 0 ? r[map.dnDate] : '';

      if (!colA && !colB && !colL) continue;
      if (/^stt$/i.test(colA) || /^đntt số$/i.test(colL) || /^số đn$/i.test(colL) || /^ref\.?$/i.test(colL)) continue;
      if (isStandardLayout) {
        const colANorm = this.removeAccents(colA);
        const colBNorm = this.removeAccents(colB);
        if (colANorm.includes('ho so phap ly') || colANorm.includes('bao cao gia tri') || colANorm.includes('bang tong hop')) {
          break;
        }
        if (colA === 'A' || colBNorm.startsWith('hop dong voi chu dau tu')) {
          inSubSection = false;
        }
        if (colA === 'B' || colBNorm.startsWith('hop dong vncn e&c - thau phu')) {
          inSubSection = true;
        }
        if (colB && !colL) {
          const isMainHeader = /^\d+$/.test(colA) || /^[IVX]+$/i.test(colA);
          const isSubSection3Plus = /^\d+\.\d+\.\d+/.test(colA); // VD: 2.1.1 (Tạm ứng), 2.1.2 (TT khối lượng hoàn thành)
          const isSubHeader =
            !isMainHeader &&
            !isSubSection3Plus &&
            (/^\d+\.\d+$/.test(colA) || /^(Gói|Phụ lục|PLHĐ|PL\d|Hợp đồng chính)/i.test(colB));

          // Các dòng nhóm con cấp 3 (2.1.1, 2.1.2...) chỉ là tiêu đề phân nhóm bên trong Gói thầu -> bỏ qua, KHÔNG ghi đè currentSubLabel và KHÔNG cộng vào summary
          if (isSubSection3Plus) {
            continue;
          }

          if (isMainHeader || isSubHeader) {
            if (isMainHeader) {
              currentMainLabel = colB;
              currentSubLabel = '';
            } else {
              currentSubLabel = colB;
            }
            // Đọc luôn giá trị tổng hợp trên dòng tiêu đề Hợp đồng / Phụ lục / Gói thầu trong Excel (nếu có)
            const sumActual = map.actual >= 0 ? parseNum(r[map.actual]) : 0;
            const sumAccepted = map.accepted >= 0 ? parseNum(r[map.accepted]) : 0;
            const sumReq = map.request >= 0 ? parseNum(r[map.request]) : 0;
            const sumPaid = map.paid >= 0 ? parseNum(r[map.paid]) : 0;
            if (sumActual !== 0 || sumAccepted !== 0 || sumReq !== 0 || sumPaid !== 0) {
              const matchedSumC = this.matchContractFromNkContext(currentMainLabel, currentSubLabel, inSubSection ? 'B' : 'A');
              if (matchedSumC) {
                contractSummaries.push({
                  rowIndex: i + 1,
                  contract_id: matchedSumC.id,
                  label: currentSubLabel || currentMainLabel,
                  actual_volume: sumActual,
                  accepted_vol: sumAccepted,
                  request_amount: sumReq,
                  paid_amount: sumPaid,
                });
              }
            }
            continue;
          }
        }
      }

      const actualVol = map.actual >= 0 ? parseNum(r[map.actual]) : 0;
      const acceptedVol = map.accepted >= 0 ? parseNum(r[map.accepted]) : 0;
      const reqAmt = map.request >= 0 ? parseNum(r[map.request]) : 0;
      const paidAmt = map.paid >= 0 ? parseNum(r[map.paid]) : 0;
      const hasAnyAmount = actualVol !== 0 || acceptedVol !== 0 || reqAmt !== 0 || paidAmt !== 0;

      // Dòng có số ĐN ở cột đã cấu hình, HOẶC dòng đợt thanh toán Nhóm A (Chủ đầu tư / PLHĐ) chưa có số ĐN nhưng có nội dung & số tiền
      let isNoDnGroupA = false;
      let effectiveDnNo = colL;
      if (!colL) {
        const colBNorm = this.removeAccents(colB);
        const isGroupSummaryOrNoise =
          !colB ||
          /^(tong|cong|don vi|stt|noi dung|hop dong voi chu dau tu|hop dong vncn|bang theo doi|gia tri hop dong)/.test(colBNorm);
        if (!inSubSection && !isGroupSummaryOrNoise && (hasAnyAmount || Boolean(String(colM ?? '').trim()))) {
          isNoDnGroupA = true;
          effectiveDnNo = '00';
        } else {
          continue;
        }
      } else {
        if (/^tỷ giá$/i.test(colL) || /^ref/i.test(colL)) continue;
        if (!/^[A-Za-z0-9.\-_\/]+$/.test(colL)) continue;
      }

      let dnDate = this.parseNkDateCell(colM, swapDateSerial);
      const rawDateNoSwap = swapDateSerial ? this.parseNkDateCell(colM, false) : dnDate;
      const isExcelDateSerialOrIso =
        (typeof colM === 'number' && Number.isFinite(colM) && colM > 20000 && colM < 80000) ||
        /^\d{4}-\d{1,2}-\d{1,2}$/.test(String(colM || '').trim());
      const note = map.note >= 0 ? String(r[map.note] ?? '').trim() : '';
      const exRateRaw = map.exRate >= 0 ? parseNum(r[map.exRate]) : 1;
      const exRate = exRateRaw > 1 ? exRateRaw : 1.0;

      // Bỏ qua các dòng rác không có cả nội dung lẫn số tiền
      if (!colB && !hasAnyAmount) continue;

      const explicitContractText = map.contractCol >= 0 ? String(r[map.contractCol] ?? '').trim() : '';
      let matchedContract = explicitContractText
        ? this.matchContractFromNkContext(explicitContractText, explicitContractText, inSubSection ? 'B' : 'A')
        : this.matchContractFromNkContext(currentMainLabel, currentSubLabel || colB, inSubSection ? 'B' : 'A');
      const dnNorm = normalizeDn(effectiveDnNo);

      // Đối chiếu với dữ liệu hiện có trong this.payments:
      let existingPay = null;
      if (matchedContract && (isNoDnGroupA || dnNorm === '0' || dnNorm === '00' || dnNorm === '000')) {
        // Nhóm A thường không có số ĐN (hoặc cùng mang số 00 / 000): đối chiếu theo nội dung + số tiền trong hợp đồng đã khớp
        const candidatesA = realPays.filter(
          (p) => p.contract_id === matchedContract.id && !usedDbPayIds.has(p.id)
        );
        const itemNorm = this.removeAccents(colB);
        const nameMatches = (p) => {
          const pNorm = this.removeAccents(this.getPaymentContent(p));
          if (!pNorm || !itemNorm) return false;
          if (pNorm === itemNorm || pNorm.includes(itemNorm) || itemNorm.includes(pNorm)) return true;
          const words = itemNorm.split(/\s+/).filter((w) => w.length >= 2);
          if (words.length === 0) return false;
          const hits = words.filter((w) => pNorm.includes(w)).length;
          return hits / words.length >= 0.6;
        };

        existingPay =
          candidatesA.find((p) => nameMatches(p) && eqMoney(p.request_amount, reqAmt) && eqMoney(p.paid_amount, paidAmt)) ||
          candidatesA.find(
            (p) =>
              eqMoney(p.actual_volume, actualVol) &&
              eqMoney(p.accepted_vol, acceptedVol) &&
              eqMoney(p.request_amount, reqAmt) &&
              eqMoney(p.paid_amount, paidAmt)
          ) ||
          candidatesA.find((p) => (reqAmt > 0 || paidAmt > 0) && eqMoney(p.request_amount, reqAmt) && eqMoney(p.paid_amount, paidAmt)) ||
          candidatesA.find((p) => nameMatches(p) && normalizeDn(p.payment_no) === dnNorm) ||
          candidatesA.find((p) => nameMatches(p)) ||
          null;
      } else if (matchedContract) {
        const candidates = realPays.filter(
          (p) => p.contract_id === matchedContract.id && normalizeDn(p.payment_no) === dnNorm && !usedDbPayIds.has(p.id)
        );

        if (candidates.length === 1) {
          existingPay = candidates[0];
        } else if (candidates.length > 1) {
          const itemNorm = this.removeAccents(colB);
          existingPay =
            candidates.find((p) => eqMoney(p.request_amount, reqAmt) && eqMoney(p.paid_amount, paidAmt)) ||
            candidates.find((p) => this.removeAccents(this.getPaymentContent(p)) === itemNorm) ||
            candidates[0];
        }

        // Nếu khớp tạm theo tên công ty nhưng số tiền ĐNTT/Đã TT của existingPay lệch hoàn toàn,
        // kiểm tra xem có hợp đồng khác trong DB khớp chính xác (Số ĐN + 4 giá trị tiền) hay không để tránh ghép nhầm HĐ
        if (
          existingPay &&
          !eqMoney(existingPay.request_amount, reqAmt) &&
          !eqMoney(existingPay.paid_amount, paidAmt) &&
          (actualVol > 0 || acceptedVol > 0 || reqAmt > 0 || paidAmt > 0)
        ) {
          const crossExact = realPays.filter(
            (p) =>
              !usedDbPayIds.has(p.id) &&
              p.contract_id !== matchedContract.id &&
              allContractMap.has(p.contract_id) &&
              normalizeDn(p.payment_no) === dnNorm &&
              eqMoney(p.actual_volume, actualVol) &&
              eqMoney(p.accepted_vol, acceptedVol) &&
              eqMoney(p.request_amount, reqAmt) &&
              eqMoney(p.paid_amount, paidAmt)
          );
          const crossIds = new Set(crossExact.map((p) => p.contract_id));
          if (crossIds.size === 1) {
            existingPay = crossExact[0];
            matchedContract = allContractMap.get(existingPay.contract_id) || matchedContract;
          }
        }
      }

      if (!existingPay && dnNorm && !isNoDnGroupA) {
        const hasPositiveMoney = actualVol > 0 || acceptedVol > 0 || reqAmt > 0 || paidAmt > 0;
        const itemNorm = this.removeAccents(colB);
        const swappedRaw = isExcelDateSerialOrIso ? swapIsoDayMonth(rawDateNoSwap) : '';
        const narrowCandidates = (list) => {
          let res = list;
          if (res.length > 1) {
            const byDate = res.filter((p) => {
              const oldDate = this.formatDateForInput(p.payment_date) || '';
              return oldDate && ((rawDateNoSwap && oldDate === rawDateNoSwap) || (swappedRaw && oldDate === swappedRaw));
            });
            if (byDate.length > 0) res = byDate;
          }
          if (res.length > 1 && itemNorm) {
            const byName = res.filter((p) => this.removeAccents(this.getPaymentContent(p)) === itemNorm);
            if (byName.length > 0) res = byName;
          }
          if (res.length > 1) {
            const byVol = res.filter((p) => eqMoney(p.accepted_vol, acceptedVol) || eqMoney(p.actual_volume, actualVol));
            if (byVol.length > 0) res = byVol;
          }
          return res;
        };

        // Tầng 2A: Khớp Số ĐN + cả 4 giá trị tiền
        let exactCandidates = realPays.filter(
          (p) =>
            allContractMap.has(p.contract_id) &&
            normalizeDn(p.payment_no) === dnNorm &&
            eqMoney(p.actual_volume, actualVol) &&
            eqMoney(p.accepted_vol, acceptedVol) &&
            eqMoney(p.request_amount, reqAmt) &&
            eqMoney(p.paid_amount, paidAmt) &&
            (hasPositiveMoney || (itemNorm && this.removeAccents(this.getPaymentContent(p)) === itemNorm))
        );
        exactCandidates = narrowCandidates(exactCandidates);
        let distinctContractIds = new Set(exactCandidates.map((p) => p.contract_id));

        // Tầng 2B: Nếu Tầng 2A chưa khớp (vd: chỉ thay đổi KL TH hoặc KL NT), khớp theo Số ĐN + Đề nghị TT + Đã thanh toán (> 0)
        if (distinctContractIds.size !== 1 && (reqAmt > 0 || paidAmt > 0)) {
          let payMoneyCandidates = realPays.filter(
            (p) =>
              allContractMap.has(p.contract_id) &&
              normalizeDn(p.payment_no) === dnNorm &&
              eqMoney(p.request_amount, reqAmt) &&
              eqMoney(p.paid_amount, paidAmt)
          );
          payMoneyCandidates = narrowCandidates(payMoneyCandidates);
          const payDistinctIds = new Set(payMoneyCandidates.map((p) => p.contract_id));
          if (payDistinctIds.size === 1) {
            exactCandidates = payMoneyCandidates;
            distinctContractIds = payDistinctIds;
          }
        }

        // Tầng 2C: Nếu cột Đã thanh toán trong file khác DB, khớp theo Số ĐN + Đề nghị TT (> 0) duy nhất 1 HĐ
        if (distinctContractIds.size !== 1 && reqAmt > 0) {
          let reqOnlyCandidates = realPays.filter(
            (p) =>
              allContractMap.has(p.contract_id) &&
              normalizeDn(p.payment_no) === dnNorm &&
              eqMoney(p.request_amount, reqAmt)
          );
          reqOnlyCandidates = narrowCandidates(reqOnlyCandidates);
          const reqDistinctIds = new Set(reqOnlyCandidates.map((p) => p.contract_id));
          if (reqDistinctIds.size === 1) {
            exactCandidates = reqOnlyCandidates;
            distinctContractIds = reqDistinctIds;
          }
        }

        if (distinctContractIds.size === 1) {
          existingPay = exactCandidates[0];
          matchedContract = allContractMap.get(existingPay.contract_id) || null;
        }
      }

      let statusType = 'new';
      const diffs = [];
      if (existingPay) {
        usedDbPayIds.add(existingPay.id);
        const oldDate = this.formatDateForInput(existingPay.payment_date) || '';
        const swappedRaw = isExcelDateSerialOrIso ? swapIsoDayMonth(rawDateNoSwap) : '';
        if (oldDate && rawDateNoSwap && rawDateNoSwap === oldDate) {
          directOldMatches += 1;
        } else if (oldDate && swappedRaw && swappedRaw === oldDate) {
          usSwappedOldMatches += 1;
          // Nếu ngày trong file bị ngược (<= 12) nhưng khớp đúng ngày trong CPMS khi đảo lại -> giữ ngày chuẩn CPMS, không báo sai khác
          dnDate = oldDate;
        }

        if (dnDate && oldDate && dnDate !== oldDate) diffs.push(`Ngày: ${this.formatDate(oldDate)} → ${this.formatDate(dnDate)}`);
        if (!dnDate && oldDate) {
          // Không ghi đè nếu file thiếu ngày mà DB đã có
        } else if (dnDate && !oldDate) {
          diffs.push(`Ngày: Trống → ${this.formatDate(dnDate)}`);
        }
        if (!eqMoney(existingPay.actual_volume, actualVol)) diffs.push(`KL TH: ${this.formatMoneyPlain(existingPay.actual_volume || 0)} → ${this.formatMoneyPlain(actualVol)}`);
        if (!eqMoney(existingPay.accepted_vol, acceptedVol)) diffs.push(`KL NT: ${this.formatMoneyPlain(existingPay.accepted_vol || 0)} → ${this.formatMoneyPlain(acceptedVol)}`);
        if (!eqMoney(existingPay.request_amount, reqAmt)) diffs.push(`ĐNTT: ${this.formatMoneyPlain(existingPay.request_amount || 0)} → ${this.formatMoneyPlain(reqAmt)}`);
        if (!eqMoney(existingPay.paid_amount, paidAmt)) diffs.push(`Đã TT: ${this.formatMoneyPlain(existingPay.paid_amount || 0)} → ${this.formatMoneyPlain(paidAmt)}`);
        statusType = diffs.length > 0 ? 'changed' : 'unchanged';
      }

      parsedItems.push({
        uid: `nk_${i}_${effectiveDnNo}`,
        rowIndex: i + 1,
        sectionContext: [currentMainLabel, currentSubLabel].filter(Boolean).join(' › ') || (inSubSection ? 'Nhóm B' : 'Nhóm A'),
        contract_id: existingPay?.contract_id || matchedContract?.id || '',
        dn_no: effectiveDnNo,
        dn_date: dnDate || (existingPay ? this.formatDateForInput(existingPay.payment_date) : ''),
        raw_col_m: colM,
        is_serial_or_iso_date: isExcelDateSerialOrIso,
        item_name: colB || `Đợt thanh toán ĐN ${effectiveDnNo}`,
        actual_volume: actualVol,
        accepted_vol: acceptedVol,
        request_amount: reqAmt,
        paid_amount: paidAmt,
        exchange_rate: exRate,
        note,
        statusType,
        diffs,
        existingPayId: existingPay?.id || null,
        selected: statusType === 'new' && Boolean(matchedContract),
      });
    }

    // Tự động nhận diện file nguồn US (bị ngược ngày <= 12): nếu số ĐN cũ khớp sau khi đảo >= 2 dòng và nhiều hơn khớp trực tiếp -> tự đảo cho cả các ĐN mới
    let autoSwapped = false;
    if (autoDetectUsDates && !swapDateSerial && usSwappedOldMatches >= 2 && usSwappedOldMatches >= directOldMatches) {
      autoSwapped = true;
      parsedItems.forEach((it) => {
        if (it.statusType === 'new' && it.is_serial_or_iso_date && it.dn_date) {
          const swapped = swapIsoDayMonth(it.dn_date);
          if (swapped) it.dn_date = swapped;
        }
      });
    }

    return {
      sheetName: targetSheetName,
      sheetNames: wb.SheetNames,
      colHeaders,
      rawRows: rows,
      usedColMap: map,
      items: parsedItems,
      contractSummaries,
      autoSwapped,
      usSwappedOldMatches,
    };
  }

  /**
   * Tải xuống file Excel mẫu chuẩn (Sheet NK thanh toan) để người dùng nhập liệu theo đúng cấu trúc
   */
  async downloadDnImportTemplate() {
    if (window.ExcelJS) {
      const wb = new window.ExcelJS.Workbook();
      const ws = wb.addWorksheet('NK thanh toan');
      ws.columns = [
        { width: 8 }, { width: 42 }, { width: 10 }, { width: 10 }, { width: 18 },
        { width: 18 }, { width: 18 }, { width: 18 }, { width: 18 }, { width: 16 },
        { width: 22 }, { width: 12 }, { width: 14 }, { width: 10 },
      ];
      ws.addRow(['Công ty CP Đầu tư XD và KT VNCN E&C']);
      ws.addRow(['BẢNG THEO DÕI THANH TOÁN (MẪU CHUẨN NHẬP ĐN)']);
      const hdr = ws.addRow([
        'STT', 'Nội dung', '', 'Tỷ lệ', 'Giá trị HĐ (đã gồm VAT)',
        'KL hoàn thành thực tế', 'KL được nghiệm thu', 'Đề nghị thanh toán',
        'Đã thanh toán (VAT)', 'Còn lại', 'Ghi chú', 'ĐNTT số', 'Ngày ĐN', 'Tỷ giá',
      ]);
      hdr.eachCell((cell) => {
        cell.font = { bold: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      });
      ws.addRow(['1', 'Tên Công ty / Số hợp đồng (Dòng tiêu đề hợp đồng - Cột L để trống)']);
      ws.addRow(['', 'Thanh toán đợt 1 (Ví dụ)', '', '', '', 500000000, 500000000, 450000000, 450000000, 0, 'Ghi chú mẫu', '199', '30/11/2026', 1]);
      ws.addRow(['', 'Thanh toán đợt 2 (Ví dụ)', '', '', '', 300000000, 300000000, 270000000, 0, 270000000, 'Chờ giải ngân', '200', '02/12/2026', 1]);

      const buffer = await wb.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Mau_Nhap_Giai_Ngan_DN_Chuan.xlsx';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 5000);
      return;
    }
    this.showAppAlert?.('Thư viện ExcelJS chưa sẵn sàng để tạo file mẫu.');
  }

  /**
   * Lấy danh sách lịch sử các lần upload/cập nhật ĐN theo dự án hiện tại
   */
  getDnImportHistory() {
    try {
      const pid = this.currentProjectId || 'default';
      const raw = localStorage.getItem(`maio_dn_import_history_${pid}`);
      const list = raw ? JSON.parse(raw) : [];
      return Array.isArray(list) ? list : [];
    } catch (e) {
      return [];
    }
  }

  /**
   * Lưu 1 mốc lịch sử sau khi cập nhật ĐN vào Tab Giải ngân (kèm snapshot DB tại thời điểm đó)
   */
  saveDnImportHistoryBatch({ fileName = '', sheetName = '', appliedCount = 0, addedCount = 0, updatedCount = 0 } = {}) {
    try {
      const pid = this.currentProjectId || 'default';
      const key = `maio_dn_import_history_${pid}`;
      const history = this.getDnImportHistory();
      const dbSnapshot = (this.payments || [])
        .filter((p) => !p.is_header && (!p.project_id || p.project_id === pid || !this.currentProjectId))
        .map((p) => ({
          id: p.id,
          contract_id: p.contract_id || '',
          payment_no: String(p.payment_no || '').trim(),
          payment_date: p.payment_date || '',
          item_name: String(p.item_name || p.payment_ref || '').trim(),
          actual_volume: Number(p.actual_volume) || 0,
          accepted_vol: Number(p.accepted_vol) || 0,
          request_amount: Number(p.request_amount) || 0,
          paid_amount: Number(p.paid_amount) || 0,
        }));

      const batch = {
        id: `DN-BATCH-${Date.now()}`,
        timestamp: new Date().toISOString(),
        fileName: fileName || 'Không rõ tên file',
        sheetName: sheetName || 'NK thanh toan',
        appliedCount: Number(appliedCount) || 0,
        addedCount: Number(addedCount) || 0,
        updatedCount: Number(updatedCount) || 0,
        totalDbPayments: dbSnapshot.length,
        dbSnapshot,
      };

      const next = [batch, ...history].slice(0, 25);
      while (next.length > 0) {
        try {
          localStorage.setItem(key, JSON.stringify(next));
          return batch;
        } catch (err) {
          if (next.length <= 1) break;
          next.pop();
        }
      }
      return batch;
    } catch (e) {
      console.warn('saveDnImportHistoryBatch error:', e);
      return null;
    }
  }

  /**
   * Tính toán toàn bộ thay đổi từ một snapshot ĐN tại mốc lịch sử đến dữ liệu DB mới nhất hiện tại
   */
  computeDnChangesSinceSnapshot(snapshotPayments = []) {
    const pid = this.currentProjectId || 'default';
    const currentPayments = (this.payments || []).filter(
      (p) => !p.is_header && (!p.project_id || p.project_id === pid || !this.currentProjectId)
    );

    const oldMap = new Map();
    (snapshotPayments || []).forEach((p) => {
      if (p?.id) oldMap.set(p.id, p);
    });

    const curMap = new Map();
    currentPayments.forEach((p) => {
      if (p?.id) curMap.set(p.id, p);
    });

    const contractById = new Map((this.contracts || []).map((c) => [c.id, c]));
    const changes = [];

    const toSnapshotShape = (p) => ({
      id: p.id,
      contract_id: p.contract_id || '',
      payment_no: String(p.payment_no || '').trim(),
      payment_date: String(p.payment_date || '').trim(),
      item_name: String(p.item_name || p.payment_ref || '').trim(),
      actual_volume: Number(p.actual_volume) || 0,
      accepted_vol: Number(p.accepted_vol) || 0,
      request_amount: Number(p.request_amount) || 0,
      paid_amount: Number(p.paid_amount) || 0,
    });

    const pushChange = (changeType, oldRec, curRec) => {
      const ref = curRec || oldRec;
      const c = contractById.get(ref.contract_id);
      const oldActual = oldRec ? oldRec.actual_volume : 0;
      const curActual = curRec ? curRec.actual_volume : 0;
      const oldAccepted = oldRec ? oldRec.accepted_vol : 0;
      const curAccepted = curRec ? curRec.accepted_vol : 0;
      const oldReq = oldRec ? oldRec.request_amount : 0;
      const curReq = curRec ? curRec.request_amount : 0;
      const oldPaid = oldRec ? oldRec.paid_amount : 0;
      const curPaid = curRec ? curRec.paid_amount : 0;

      changes.push({
        changeType, // 'added' | 'updated' | 'deleted'
        id: ref.id,
        contract_id: ref.contract_id,
        contract_no: c?.contract_no || ref.contract_id || '—',
        company_name: c?.group === 'A' ? c?.company_a || '' : c?.company_b || c?.company_a || '',
        group: c?.group || 'B',
        payment_no: curRec?.payment_no || oldRec?.payment_no || '',
        payment_date: curRec?.payment_date || oldRec?.payment_date || '',
        old_payment_date: oldRec?.payment_date || '',
        item_name: curRec?.item_name || oldRec?.item_name || '',
        old_actual: oldActual,
        cur_actual: curActual,
        delta_actual: curActual - oldActual,
        old_accepted: oldAccepted,
        cur_accepted: curAccepted,
        delta_accepted: curAccepted - oldAccepted,
        old_request: oldReq,
        cur_request: curReq,
        delta_request: curReq - oldReq,
        old_paid: oldPaid,
        cur_paid: curPaid,
        delta_paid: curPaid - oldPaid,
      });
    };

    currentPayments.forEach((p) => {
      const cur = toSnapshotShape(p);
      const old = oldMap.get(cur.id);
      if (!old) {
        pushChange('added', null, cur);
      } else {
        const diffActual = Math.abs(cur.actual_volume - (Number(old.actual_volume) || 0)) > 0.5;
        const diffAccepted = Math.abs(cur.accepted_vol - (Number(old.accepted_vol) || 0)) > 0.5;
        const diffReq = Math.abs(cur.request_amount - (Number(old.request_amount) || 0)) > 0.5;
        const diffPaid = Math.abs(cur.paid_amount - (Number(old.paid_amount) || 0)) > 0.5;
        const diffNo = cur.payment_no !== String(old.payment_no || '').trim();
        const diffDate = cur.payment_date !== String(old.payment_date || '').trim();
        const diffName = cur.item_name !== String(old.item_name || '').trim();
        if (diffActual || diffAccepted || diffReq || diffPaid || diffNo || diffDate || diffName) {
          pushChange('updated', old, cur);
        }
      }
    });

    (snapshotPayments || []).forEach((old) => {
      if (old?.id && !curMap.has(old.id)) {
        pushChange('deleted', old, null);
      }
    });

    const summaryMap = new Map();
    changes.forEach((ch) => {
      const cid = ch.contract_id || '__unassigned__';
      if (!summaryMap.has(cid)) {
        summaryMap.set(cid, {
          contract_id: cid,
          contract_no: ch.contract_no,
          company_name: ch.company_name,
          group: ch.group,
          addedCount: 0,
          updatedCount: 0,
          deletedCount: 0,
          delta_actual: 0,
          delta_accepted: 0,
          delta_request: 0,
          delta_paid: 0,
        });
      }
      const s = summaryMap.get(cid);
      if (ch.changeType === 'added') s.addedCount += 1;
      else if (ch.changeType === 'updated') s.updatedCount += 1;
      else if (ch.changeType === 'deleted') s.deletedCount += 1;
      s.delta_actual += ch.delta_actual;
      s.delta_accepted += ch.delta_accepted;
      s.delta_request += ch.delta_request;
      s.delta_paid += ch.delta_paid;
    });

    const contractSummaries = Array.from(summaryMap.values()).sort(
      (a, b) => Math.abs(b.delta_request) + Math.abs(b.delta_paid) - (Math.abs(a.delta_request) + Math.abs(a.delta_paid))
    );

    return { changes, contractSummaries };
  }

  /**
   * Xuất file Excel báo cáo những thay đổi ĐN từ một mốc lịch sử đến dữ liệu mới nhất hiện tại
   */
  async exportDnChangesToExcel({ batchLabel = '', fileName = '', changes = [], contractSummaries = [] } = {}) {
    if (!window.ExcelJS) {
      this.showAppAlert?.('Thư viện ExcelJS chưa sẵn sàng để xuất file.');
      return;
    }
    if (!changes || changes.length === 0) {
      this.showToast?.('Không có thay đổi nào từ mốc thời điểm đã chọn đến hiện tại.', 'info');
      return;
    }

    const wb = new window.ExcelJS.Workbook();
    const wsSum = wb.addWorksheet('Tong hop theo HD');
    wsSum.columns = [
      { width: 6 },
      { width: 10 },
      { width: 28 },
      { width: 34 },
      { width: 11 },
      { width: 11 },
      { width: 11 },
      { width: 18 },
      { width: 18 },
      { width: 18 },
      { width: 18 },
    ];
    wsSum.addRow(['BÁO CÁO TỔNG HỢP THAY ĐỔI GIẢI NGÂN THEO HỢP ĐỒNG']);
    wsSum.addRow([`Mốc so sánh: ${batchLabel} | Nguồn file: ${fileName || '—'} | Xuất lúc: ${new Date().toLocaleString('vi-VN')}`]);
    wsSum.addRow([]);
    const sumHeader = wsSum.addRow([
      'STT',
      'Nhóm',
      'Số hiệu Hợp đồng',
      'Đối tác',
      'ĐN mới',
      'ĐN sửa',
      'ĐN xóa',
      'Chênh lệch KL HT',
      'Chênh lệch KL NT',
      'Chênh lệch Đề nghị TT',
      'Chênh lệch Đã TT',
    ]);
    sumHeader.eachCell((cell) => {
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0284C7' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });

    let totAdded = 0;
    let totUpdated = 0;
    let totDeleted = 0;
    let totDAct = 0;
    let totDAcc = 0;
    let totDReq = 0;
    let totDPaid = 0;

    contractSummaries.forEach((s, idx) => {
      totAdded += s.addedCount;
      totUpdated += s.updatedCount;
      totDeleted += s.deletedCount;
      totDAct += s.delta_actual;
      totDAcc += s.delta_accepted;
      totDReq += s.delta_request;
      totDPaid += s.delta_paid;
      const r = wsSum.addRow([
        idx + 1,
        `Nhóm ${s.group || 'B'}`,
        s.contract_no,
        s.company_name,
        s.addedCount,
        s.updatedCount,
        s.deletedCount,
        s.delta_actual,
        s.delta_accepted,
        s.delta_request,
        s.delta_paid,
      ]);
      [8, 9, 10, 11].forEach((ci) => {
        r.getCell(ci).numFmt = '#,##0;-#,##0;0';
      });
    });

    const totRow = wsSum.addRow([
      '',
      '',
      'TỔNG CỘNG',
      `${contractSummaries.length} hợp đồng`,
      totAdded,
      totUpdated,
      totDeleted,
      totDAct,
      totDAcc,
      totDReq,
      totDPaid,
    ]);
    totRow.font = { bold: true };
    [8, 9, 10, 11].forEach((ci) => {
      totRow.getCell(ci).numFmt = '#,##0;-#,##0;0';
    });

    const wsDet = wb.addWorksheet('Chi tiet thay doi DN');
    wsDet.columns = [
      { width: 6 },
      { width: 14 },
      { width: 10 },
      { width: 26 },
      { width: 30 },
      { width: 12 },
      { width: 14 },
      { width: 34 },
      { width: 18 },
      { width: 18 },
      { width: 18 },
      { width: 18 },
      { width: 18 },
      { width: 18 },
    ];
    wsDet.addRow(['CHI TIẾT CÁC ĐỀ NGHỊ THANH TOÁN THAY ĐỔI SO VỚI MỐC ĐÃ CHỌN']);
    wsDet.addRow([`Mốc so sánh: ${batchLabel} | Xuất lúc: ${new Date().toLocaleString('vi-VN')}`]);
    wsDet.addRow([]);
    const detHeader = wsDet.addRow([
      'STT',
      'Trạng thái',
      'Nhóm',
      'Số hiệu Hợp đồng',
      'Đối tác',
      'Số ĐN',
      'Ngày ĐN',
      'Nội dung thanh toán',
      'Đề nghị TT (Mốc cũ)',
      'Đề nghị TT (Hiện tại)',
      'Chênh lệch Đề nghị TT',
      'Đã TT (Mốc cũ)',
      'Đã TT (Hiện tại)',
      'Chênh lệch Đã TT',
    ]);
    detHeader.eachCell((cell) => {
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });

    const typeLabel = { added: 'ĐN mới thêm', updated: 'ĐN thay đổi', deleted: 'ĐN đã xóa' };
    changes.forEach((ch, idx) => {
      const r = wsDet.addRow([
        idx + 1,
        typeLabel[ch.changeType] || ch.changeType,
        `Nhóm ${ch.group || 'B'}`,
        ch.contract_no,
        ch.company_name,
        ch.payment_no,
        this.formatDate ? this.formatDate(ch.payment_date) : ch.payment_date,
        ch.item_name,
        ch.old_request,
        ch.cur_request,
        ch.delta_request,
        ch.old_paid,
        ch.cur_paid,
        ch.delta_paid,
      ]);
      [9, 10, 11, 12, 13, 14].forEach((ci) => {
        r.getCell(ci).numFmt = '#,##0;-#,##0;0';
      });
    });

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    const stamp = new Date().toISOString().slice(0, 16).replace(/[:T]/g, '-');
    a.download = `Bao_cao_thay_doi_DN_${stamp}.xlsx`;
    a.click();
    URL.revokeObjectURL(url);
    this.showToast?.(`Đã xuất ${changes.length} dòng ĐN thay đổi ra file Excel!`, 'success');
  }

  /**
   * Mở Modal Lịch sử các lần upload ĐN & Tính toán/Xuất thay đổi từ mốc đã chọn đến hiện tại
   */
  openDnHistoryExportModal() {
    const existing = document.getElementById('dn-history-export-modal');
    if (existing) existing.remove();

    let history = this.getDnImportHistory();
    let selectedBatchId = history[0]?.id || '';
    let filterType = 'all'; // 'all' | 'added' | 'updated' | 'deleted'
    let searchText = '';

    const modal = document.createElement('div');
    modal.id = 'dn-history-export-modal';
    modal.className = 'modal-overlay';
    modal.style.zIndex = '1060';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 1180px; width: 94vw; height: 86vh; max-height: 86vh; display: flex; flex-direction: column; overflow: hidden;">
        <div class="modal-header" style="padding: 12px 16px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center; background: var(--bg-card-subtle);">
          <h3 style="margin: 0; font-size: 0.96rem; font-weight: 700; display: flex; align-items: center; gap: 8px;">
            <i class="fa-solid fa-clock-rotate-left" style="color: #0284c7;"></i>
            Lịch sử Upload ĐN & Xuất thay đổi đến hiện tại
          </h3>
          <button type="button" class="btn-close-dn-hist" style="background: none; border: none; font-size: 1.25rem; cursor: pointer; color: var(--text-muted);">&times;</button>
        </div>
        <div class="modal-body" style="flex: 1; min-height: 0; display: flex; gap: 12px; padding: 12px 16px; overflow: hidden;">
          <!-- Cột trái: Danh sách các mốc thời điểm upload -->
          <div style="width: 310px; flex-shrink: 0; display: flex; flex-direction: column; border: 1px solid var(--border-color); border-radius: 8px; overflow: hidden; background: var(--bg-card);">
            <div style="padding: 8px 10px; border-bottom: 1px solid var(--border-color); background: var(--bg-card-subtle); display: flex; justify-content: space-between; align-items: center;">
              <span style="font-size: 0.78rem; font-weight: 700;">Các lần cập nhật ĐN (<span id="dn-hist-count">${history.length}</span>)</span>
              <button type="button" id="btn-dn-hist-clear" class="button button-outline button-sm" style="padding: 2px 7px; font-size: 0.7rem; color: #ef4444; border-color: #fecaca;">Xóa hết</button>
            </div>
            <div id="dn-hist-list" style="flex: 1; overflow-y: auto; padding: 6px; display: flex; flex-direction: column; gap: 6px;"></div>
          </div>

          <!-- Cột phải: Thống kê & chi tiết thay đổi từ mốc chọn -> hiện tại -->
          <div style="flex: 1; min-width: 0; display: flex; flex-direction: column; gap: 8px; overflow: hidden;">
            <div id="dn-hist-summary" style="padding: 10px 12px; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card-subtle); font-size: 0.8rem;"></div>
            <div style="display: flex; gap: 8px; align-items: center; flex-wrap: wrap;">
              <input type="text" id="dn-hist-search" class="form-control" placeholder="Tìm theo HĐ, Số ĐN, nội dung..." style="width: 240px; height: 28px; font-size: 0.76rem; padding: 2px 8px;">
              <select id="dn-hist-filter-type" class="form-control" style="width: 170px; height: 28px; font-size: 0.76rem; padding: 2px 6px;">
                <option value="all">Tất cả thay đổi</option>
                <option value="added">Chỉ ĐN mới thêm</option>
                <option value="updated">Chỉ ĐN thay đổi</option>
                <option value="deleted">Chỉ ĐN đã xóa</option>
              </select>
              <span id="dn-hist-showing-count" style="margin-left: auto; font-size: 0.75rem; color: var(--text-muted); font-weight: 600;"></span>
            </div>
            <div id="dn-hist-table-wrap" style="flex: 1; min-height: 0; overflow: auto; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card);"></div>
          </div>
        </div>
        <div class="modal-footer" style="padding: 10px 16px; border-top: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center; background: var(--bg-card);">
          <span style="font-size: 0.75rem; color: var(--text-muted);">
            <i class="fa-solid fa-circle-info"></i> Chọn một mốc thời điểm bên trái để tính toán toàn bộ biến động đến dữ liệu mới nhất hiện tại.
          </span>
          <div style="display: flex; gap: 8px; align-items: center;">
            <button type="button" class="button button-outline btn-close-dn-hist">Đóng</button>
            <button type="button" id="btn-dn-hist-export-excel" class="button button-primary" style="font-weight: 700; background: #059669; border-color: #059669;">
              <i class="fa-solid fa-file-excel"></i> Xuất Excel thay đổi
            </button>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    const closeHist = () => modal.remove();
    modal.querySelectorAll('.btn-close-dn-hist').forEach((b) => b.addEventListener('click', closeHist));

    let lastComputed = { changes: [], contractSummaries: [], batch: null, batchLabel: '' };

    const renderHistView = () => {
      const countEl = modal.querySelector('#dn-hist-count');
      if (countEl) countEl.textContent = String(history.length);

      const listEl = modal.querySelector('#dn-hist-list');
      const sumEl = modal.querySelector('#dn-hist-summary');
      const tblWrap = modal.querySelector('#dn-hist-table-wrap');
      const exportBtn = modal.querySelector('#btn-dn-hist-export-excel');
      const showingEl = modal.querySelector('#dn-hist-showing-count');

      if (history.length === 0) {
        if (listEl) {
          listEl.innerHTML = `<div style="padding: 24px 10px; text-align: center; color: var(--text-muted); font-size: 0.78rem;">Chưa có lịch sử cập nhật ĐN nào cho dự án này.<br>Mỗi lần bấm <strong>Cập nhật vào Tab Giải ngân</strong>, hệ thống sẽ tự động lưu mốc thời gian tại đây.</div>`;
        }
        if (sumEl) sumEl.innerHTML = `<span style="color: var(--text-muted);">Chưa có dữ liệu mốc thời điểm để so sánh.</span>`;
        if (tblWrap) tblWrap.innerHTML = '';
        if (exportBtn) exportBtn.disabled = true;
        if (showingEl) showingEl.textContent = '';
        return;
      }

      if (!history.some((h) => h.id === selectedBatchId)) {
        selectedBatchId = history[0].id;
      }

      if (listEl) {
        listEl.innerHTML = history
          .map((h) => {
            const active = h.id === selectedBatchId;
            const dt = h.timestamp ? new Date(h.timestamp).toLocaleString('vi-VN') : '';
            return `
              <div class="dn-hist-batch-item" data-id="${h.id}" style="padding: 8px 10px; border-radius: 6px; cursor: pointer; border: 1px solid ${active ? '#0284c7' : 'var(--border-color)'}; background: ${active ? 'rgba(2, 132, 199, 0.08)' : 'var(--bg-card)'};">
                <div style="display: flex; justify-content: space-between; align-items: center; gap: 6px;">
                  <strong style="font-size: 0.77rem; color: ${active ? '#0284c7' : 'var(--text-main)'};">${this.escapeHtml(dt)}</strong>
                  <span style="font-size: 0.68rem; padding: 1px 6px; border-radius: 10px; background: #e0f2fe; color: #0369a1; font-weight: 700;">+${h.addedCount || 0} / ~${h.updatedCount || 0}</span>
                </div>
                <div style="font-size: 0.72rem; color: var(--text-muted); margin-top: 3px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;" title="${this.escapeHtml(h.fileName || '')}">
                  <i class="fa-solid fa-file-excel" style="color: #10b981;"></i> ${this.escapeHtml(h.fileName || '')}
                </div>
                <div style="font-size: 0.69rem; color: var(--text-muted); margin-top: 2px;">
                  Tổng ĐN tại mốc: <strong>${h.totalDbPayments ?? h.dbSnapshot?.length ?? 0}</strong>
                </div>
              </div>
            `;
          })
          .join('');
        listEl.querySelectorAll('.dn-hist-batch-item').forEach((el) => {
          el.addEventListener('click', () => {
            selectedBatchId = el.getAttribute('data-id') || '';
            renderHistView();
          });
        });
      }

      const batch = history.find((h) => h.id === selectedBatchId);
      const batchLabel = batch?.timestamp ? new Date(batch.timestamp).toLocaleString('vi-VN') : '';
      const { changes, contractSummaries } = this.computeDnChangesSinceSnapshot(batch?.dbSnapshot || []);
      lastComputed = { changes, contractSummaries, batch, batchLabel };

      const addedN = changes.filter((c) => c.changeType === 'added').length;
      const updatedN = changes.filter((c) => c.changeType === 'updated').length;
      const deletedN = changes.filter((c) => c.changeType === 'deleted').length;
      const totDReq = changes.reduce((s, c) => s + c.delta_request, 0);
      const totDPaid = changes.reduce((s, c) => s + c.delta_paid, 0);

      const fmtDelta = (v) => {
        const sign = v > 0 ? '+' : '';
        const color = v > 0 ? '#059669' : v < 0 ? '#dc2626' : 'var(--text-muted)';
        return `<strong style="color: ${color};">${sign}${this.formatNumberWithDots(Math.round(v))}</strong>`;
      };

      if (sumEl) {
        sumEl.innerHTML = `
          <div style="display: flex; flex-wrap: wrap; gap: 14px; align-items: center; justify-content: space-between;">
            <div>
              <div style="font-weight: 700; color: var(--text-main);">So sánh từ mốc: <span style="color: #0284c7;">${this.escapeHtml(batchLabel)}</span> &rarr; Hiện tại</div>
              <div style="font-size: 0.74rem; color: var(--text-muted); margin-top: 2px;">File mốc: ${this.escapeHtml(batch?.fileName || '—')} • Ảnh hưởng <strong>${contractSummaries.length}</strong> hợp đồng</div>
            </div>
            <div style="display: flex; gap: 12px; flex-wrap: wrap; align-items: center;">
              <span>ĐN mới: <strong style="color: #059669;">${addedN}</strong></span>
              <span>ĐN sửa: <strong style="color: #d97706;">${updatedN}</strong></span>
              <span>ĐN xóa: <strong style="color: #dc2626;">${deletedN}</strong></span>
              <span>&Delta; Đề nghị TT: ${fmtDelta(totDReq)}</span>
              <span>&Delta; Đã TT: ${fmtDelta(totDPaid)}</span>
            </div>
          </div>
        `;
      }

      if (exportBtn) exportBtn.disabled = changes.length === 0;

      const qNorm = this.removeAccents(searchText.trim());
      const filtered = changes.filter((ch) => {
        if (filterType !== 'all' && ch.changeType !== filterType) return false;
        if (qNorm) {
          const hay = this.removeAccents(`${ch.contract_no} ${ch.company_name} ${ch.payment_no} ${ch.item_name}`);
          if (!hay.includes(qNorm)) return false;
        }
        return true;
      });
      if (showingEl) showingEl.textContent = `Đang hiện: ${filtered.length} / ${changes.length} thay đổi`;

      if (tblWrap) {
        if (filtered.length === 0) {
          tblWrap.innerHTML = `<div style="padding: 40px 16px; text-align: center; color: var(--text-muted); font-size: 0.82rem;">Không có ĐN nào thay đổi từ mốc thời điểm này đến hiện tại${filterType !== 'all' || qNorm ? ' (theo bộ lọc đang chọn)' : ''}.</div>`;
        } else {
          const badge = (t) => {
            if (t === 'added') return `<span style="padding: 2px 7px; border-radius: 10px; font-size: 0.7rem; font-weight: 700; background: #dcfce7; color: #166534;">ĐN mới</span>`;
            if (t === 'updated') return `<span style="padding: 2px 7px; border-radius: 10px; font-size: 0.7rem; font-weight: 700; background: #fef3c7; color: #92400e;">Thay đổi</span>`;
            return `<span style="padding: 2px 7px; border-radius: 10px; font-size: 0.7rem; font-weight: 700; background: #fee2e2; color: #991b1b;">Đã xóa</span>`;
          };
          tblWrap.innerHTML = `
            <table style="width: 100%; border-collapse: collapse; font-size: 0.75rem;">
              <thead style="position: sticky; top: 0; background: var(--bg-card-subtle); z-index: 2;">
                <tr>
                  <th style="padding: 7px 8px; border-bottom: 1px solid var(--border-color); text-align: left;">Trạng thái</th>
                  <th style="padding: 7px 8px; border-bottom: 1px solid var(--border-color); text-align: left;">Hợp đồng</th>
                  <th style="padding: 7px 8px; border-bottom: 1px solid var(--border-color); text-align: center;">Số ĐN</th>
                  <th style="padding: 7px 8px; border-bottom: 1px solid var(--border-color); text-align: center;">Ngày ĐN</th>
                  <th style="padding: 7px 8px; border-bottom: 1px solid var(--border-color); text-align: left;">Nội dung</th>
                  <th style="padding: 7px 8px; border-bottom: 1px solid var(--border-color); text-align: right;">&Delta; Đề nghị TT</th>
                  <th style="padding: 7px 8px; border-bottom: 1px solid var(--border-color); text-align: right;">&Delta; Đã TT</th>
                </tr>
              </thead>
              <tbody>
                ${filtered
                  .map(
                    (ch) => `
                  <tr style="border-bottom: 1px solid var(--border-color);">
                    <td style="padding: 6px 8px; white-space: nowrap;">${badge(ch.changeType)}</td>
                    <td style="padding: 6px 8px;">
                      <div style="font-weight: 700;">${this.escapeHtml(ch.contract_no)}</div>
                      <div style="font-size: 0.69rem; color: var(--text-muted); max-width: 220px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">${this.escapeHtml(ch.company_name)}</div>
                    </td>
                    <td style="padding: 6px 8px; text-align: center; font-weight: 700;">${this.escapeHtml(ch.payment_no || '—')}</td>
                    <td style="padding: 6px 8px; text-align: center; white-space: nowrap;">${this.escapeHtml(this.formatDate ? this.formatDate(ch.payment_date) : ch.payment_date)}</td>
                    <td style="padding: 6px 8px; max-width: 260px;">${this.escapeHtml(ch.item_name || '—')}</td>
                    <td style="padding: 6px 8px; text-align: right; white-space: nowrap;">${fmtDelta(ch.delta_request)}</td>
                    <td style="padding: 6px 8px; text-align: right; white-space: nowrap;">${fmtDelta(ch.delta_paid)}</td>
                  </tr>`
                  )
                  .join('')}
              </tbody>
            </table>
          `;
        }
      }
    };

    modal.querySelector('#dn-hist-search')?.addEventListener('input', (e) => {
      searchText = e.target.value || '';
      renderHistView();
    });
    modal.querySelector('#dn-hist-filter-type')?.addEventListener('change', (e) => {
      filterType = e.target.value || 'all';
      renderHistView();
    });
    modal.querySelector('#btn-dn-hist-clear')?.addEventListener('click', () => {
      if (history.length === 0) return;
      if (!confirm('Xóa toàn bộ lịch sử các mốc upload ĐN của dự án này?')) return;
      const pid = this.currentProjectId || 'default';
      localStorage.removeItem(`maio_dn_import_history_${pid}`);
      history = [];
      selectedBatchId = '';
      renderHistView();
    });
    modal.querySelector('#btn-dn-hist-export-excel')?.addEventListener('click', () => {
      this.exportDnChangesToExcel({
        batchLabel: lastComputed.batchLabel,
        fileName: lastComputed.batch?.fileName || '',
        changes: lastComputed.changes,
        contractSummaries: lastComputed.contractSummaries,
      });
    });

    renderHistView();
  }

  /**
   * Chuyển đổi văn bản TSV copy từ Excel (Clipboard) thành virtual Excel file để parseNkThanhToanFile đọc chuẩn
   */
  buildExcelFileFromClipboardText(tsvText) {
    if (!window.XLSX) {
      throw new Error('Thư viện SheetJS chưa sẵn sàng.');
    }
    const text = String(tsvText || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    const rows = [];
    let row = [];
    let cell = '';
    let inQuotes = false;

    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === '"') {
          if (text[i + 1] === '"') {
            cell += '"';
            i += 1;
          } else {
            inQuotes = false;
          }
        } else {
          cell += ch;
        }
      } else {
        if (ch === '"' && cell.length === 0) {
          inQuotes = true;
        } else if (ch === '\t') {
          row.push(cell);
          cell = '';
        } else if (ch === '\n') {
          row.push(cell);
          rows.push(row);
          row = [];
          cell = '';
        } else {
          cell += ch;
        }
      }
    }
    if (cell.length > 0 || row.length > 0) {
      row.push(cell);
      rows.push(row);
    }

    const nonEmptyRows = rows.filter((r) => r.some((c) => String(c || '').trim() !== ''));
    if (nonEmptyRows.length < 2 || !nonEmptyRows.some((r) => r.length >= 2)) {
      return null;
    }

    // Tự động nhận diện vị trí các cột từ dòng tiêu đề (tránh lệch cột khi Excel ẩn cột C hoặc copy thiếu cột đầu)
    let hdrIdx = nonEmptyRows.findIndex((r) => {
      const joined = this.removeAccents(r.join(' '));
      return joined.includes('noi dung') && (joined.includes('dntt so') || joined.includes('so dn') || joined.includes('de nghi') || joined.includes('thanh toan'));
    });

    let normalizedRows = nonEmptyRows;
    if (hdrIdx >= 0) {
      const hdrRow = nonEmptyRows[hdrIdx];
      const findCol = (pred) => hdrRow.findIndex((cell) => pred(this.removeAccents(String(cell || '').trim())));
      const cStt = findCol((h) => h === 'stt');
      const cContent = findCol((h) => h.includes('noi dung'));
      const cActual = findCol((h) => h.includes('hoan thanh') && !h.includes('nghiem thu'));
      const cAccepted = findCol((h) => h.includes('nghiem thu'));
      const cRequest = findCol((h) => h.includes('de nghi') || (h.includes('duoc thanh toan') && !h.includes('da thanh toan')));
      const cPaid = findCol((h) => h.includes('da thanh toan') || (h.includes('gia tri thanh toan') && !h.includes('con lai')));
      const cNote = findCol((h) => h.includes('ghi chu'));
      const cDnNo = findCol((h) => h.includes('dntt so') || h.includes('so dn'));
      let cDnDate = findCol((h) => h.includes('ngay dn') || h === 'ngay');
      if (cDnDate < 0 && cDnNo >= 0) {
        // Thường cột Ngày ĐN nằm ngay bên phải cột ĐNTT số
        cDnDate = cDnNo + 1;
      }
      const cExRate = findCol((h) => h.includes('ty gia'));

      // Nếu phát hiện bất kỳ cột chuẩn nào bị dịch so với layout A..N mặc định (0,1,5,6,7,8,10,11,12)
      const needsRemap =
        (cDnNo >= 0 && cDnNo !== 11) ||
        (cDnDate >= 0 && cDnDate !== 12) ||
        (cContent >= 0 && cContent !== 1) ||
        (cActual >= 0 && cActual !== 5);

      if (needsRemap) {
        normalizedRows = nonEmptyRows.map((r, rIdx) => {
          if (rIdx < hdrIdx) return r;
          const out = new Array(14).fill('');
          if (cStt >= 0) out[0] = r[cStt] ?? '';
          if (cContent >= 0) out[1] = r[cContent] ?? '';
          if (cActual >= 0) out[5] = r[cActual] ?? '';
          if (cAccepted >= 0) out[6] = r[cAccepted] ?? '';
          if (cRequest >= 0) out[7] = r[cRequest] ?? '';
          if (cPaid >= 0) out[8] = r[cPaid] ?? '';
          if (cNote >= 0) out[10] = r[cNote] ?? '';
          if (cDnNo >= 0) out[11] = r[cDnNo] ?? '';
          if (cDnDate >= 0) out[12] = r[cDnDate] ?? '';
          if (cExRate >= 0) out[13] = r[cExRate] ?? '';
          return out;
        });
      }
    } else {
      // Fallback khi người dùng copy chỉ phần dữ liệu (không có dòng tiêu đề):
      // Kiểm tra nếu cột 11 chứa ngày (dd/mm/yyyy) và cột 10 chứa số ĐN ngắn -> dịch từ cột 2.. trở đi sang phải 1 cột
      const looksShiftedLeft1 = nonEmptyRows.filter((r) => {
        const c10 = String(r[10] ?? '').trim();
        const c11 = String(r[11] ?? '').trim();
        const c12 = String(r[12] ?? '').trim();
        return /^[A-Za-z0-9.\-_\/]{1,12}$/.test(c10) && /^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(c11) && !c12;
      }).length;
      if (looksShiftedLeft1 >= 2) {
        normalizedRows = nonEmptyRows.map((r) => [r[0] ?? '', r[1] ?? '', '', ...r.slice(2)]);
      }
    }

    const wb = window.XLSX.utils.book_new();
    const ws = window.XLSX.utils.aoa_to_sheet(normalizedRows);
    window.XLSX.utils.book_append_sheet(wb, ws, 'NK thanh toan');
    const outArr = window.XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
    const timeLabel = new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' });
    return {
      name: `Clipboard_Excel_${timeLabel}.xlsx`,
      arrayBuffer: async () => (outArr instanceof ArrayBuffer ? outArr : outArr.buffer.slice(outArr.byteOffset, outArr.byteOffset + outArr.byteLength)),
    };
  }

  /**
   * Mở Modal đọc file NK thanh toan, lọc danh sách ĐN, cho phép sửa trực tiếp và cập nhật vào Tab Giải ngân
   */
  openImportDnLedgerModal() {
    const existing = document.getElementById('disburse-import-dn-modal');
    if (existing) existing.remove();

    let parsedItems = [];
    let parsedContractSummaries = [];
    let currentSheetName = '';
    let availableSheets = [];
    let colHeaders = [];
    let rawSheetRows = [];
    let activeColMap = {};
    let customColMap = null;
    let customStartRow = null;
    let lastPickedFile = null;
    let swapDateSerial = false;
    let userToggledSwap = false;
    let filterMode = 'actionable'; // 'actionable' (new + changed) | 'new' | 'changed' | 'all'
    let includeUnchanged = false;
    let searchQuery = '';
    let dnFrom = '';
    let dnTo = '';
    let showContractDiffPanel = false;
    let diffOnlyContracts = true;
    let selectedDiffContractId = '';

    const modal = document.createElement('div');
    modal.id = 'disburse-import-dn-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 1320px; width: 96vw; height: 92vh; max-height: 92vh; display: flex; flex-direction: column; overflow: hidden;">
        <div class="modal-header" style="padding: 10px 16px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center; gap: 12px; background: var(--bg-card-subtle);">
          <div style="display: flex; align-items: center; gap: 10px; min-width: 0; flex: 1;">
            <h3 style="margin: 0; font-size: 0.96rem; font-weight: 700; display: flex; align-items: center; gap: 8px; white-space: nowrap;">
              <i class="fa-solid fa-file-import" style="color: #0284c7;"></i>
              Nhập & Đối chiếu Dữ liệu Giải ngân theo Số ĐN
            </h3>
            <span id="dn-import-file-label" style="font-size: 0.76rem; color: var(--text-muted); font-weight: 600; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">Chưa chọn file (cột L = Số ĐN, cột M = Ngày ĐN)</span>
          </div>
          <button type="button" class="btn-close-dn-import" style="background: none; border: none; font-size: 1.25rem; cursor: pointer; color: var(--text-muted);">&times;</button>
        </div>

        <div class="modal-body" style="flex: 1; min-height: 0; display: flex; flex-direction: column; padding: 10px 16px; gap: 8px; overflow: hidden;">
          <!-- Thanh bộ lọc bên trái + các nút chọn file bên phải (gọn 1 hàng) -->
          <div style="display: flex; flex-wrap: nowrap; gap: 6px; align-items: center; padding: 6px 10px; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card-subtle); overflow-x: auto; flex-shrink: 0;">
            <div style="display: flex; gap: 6px; align-items: center; flex-wrap: nowrap; flex-shrink: 0;">
              <input type="text" id="dn-import-search" class="form-control" placeholder="Tìm ĐN, HĐ, nội dung..." style="width: 175px !important; height: 28px; font-size: 0.76rem; padding: 2px 7px;">
              <input type="number" id="dn-import-from" class="form-control" placeholder="Từ ĐN" style="width: 64px !important; height: 28px; font-size: 0.76rem; padding: 2px 5px;" title="Lọc từ số ĐN">
              <input type="number" id="dn-import-to" class="form-control" placeholder="Đến ĐN" style="width: 64px !important; height: 28px; font-size: 0.76rem; padding: 2px 5px;" title="Lọc đến số ĐN">
              <select id="dn-import-filter-mode" class="form-control" style="width: 150px !important; height: 28px; font-size: 0.76rem; padding: 2px 6px;">
                <option value="actionable">Cần xử lý (Mới + Đổi)</option>
                <option value="new">Chỉ ĐN mới chưa có</option>
                <option value="changed">Chỉ ĐN cũ thay đổi</option>
                <option value="all">Tất cả ĐN trong file</option>
              </select>
              <label style="display: inline-flex; align-items: center; gap: 4px; font-size: 0.75rem; cursor: pointer; white-space: nowrap;" title="Kiểm tra cả ĐN cũ">
                <input type="checkbox" id="chk-dn-include-old">
                <span>Cả ĐN cũ</span>
              </label>
              <label style="display: inline-flex; align-items: center; gap: 4px; font-size: 0.75rem; cursor: pointer; white-space: nowrap; color: #0284c7; font-weight: 600;" title="Dùng khi file Excel được lập trên máy hệ US (MM/DD/YYYY) khiến các ngày <= 12 bị đảo ngược ngày và tháng">
                <input type="checkbox" id="chk-dn-swap-date">
                <span>⇄ Đảo US</span>
              </label>
            </div>

            <div style="margin-left: auto; display: flex; gap: 6px; align-items: center; flex-wrap: nowrap; flex-shrink: 0;">
              <input type="file" id="dn-import-file-input" accept=".xlsx,.xls,.xlsb,.xlsm,.csv" style="display: none;">
              <button type="button" id="btn-toggle-dn-col-mapping" class="button button-outline button-sm" style="white-space: nowrap; height: 28px; padding: 0 8px; font-size: 0.76rem;" title="Tùy chọn Sheet và ánh xạ các cột nếu file Excel không theo mẫu chuẩn">
                <i class="fa-solid fa-table-columns"></i> Chọn cột
              </button>
              <button type="button" id="btn-download-dn-template" class="button button-outline button-sm" style="white-space: nowrap; height: 28px; padding: 0 8px; font-size: 0.76rem; color: #10b981; border-color: #6ee7b7;" title="Tải file Excel mẫu chuẩn (Sheet NK thanh toan)">
                <i class="fa-solid fa-download"></i> Mẫu chuẩn
              </button>
              <button type="button" id="btn-dn-paste-clipboard" class="button button-outline button-sm" style="white-space: nowrap; height: 28px; padding: 0 8px; font-size: 0.76rem; color: #0284c7; border-color: #7dd3fc;" title="Dán dữ liệu đã copy từ Excel (Ctrl+C) — dùng được cả khi file Excel đang mở!">
                <i class="fa-solid fa-paste"></i> Dán Excel
              </button>
              <button type="button" id="btn-pick-dn-file" class="button button-primary button-sm" style="white-space: nowrap; height: 28px; padding: 0 9px; font-size: 0.76rem;" title="Chọn file Excel / CSV...">
                <i class="fa-solid fa-folder-open"></i> Chọn file...
              </button>
            </div>
          </div>

          <!-- Bảng cấu hình ánh xạ cột (ẩn mặc định, tự mở nếu file không khớp chuẩn hoặc khi user bấm Chọn cột) -->
          <div id="dn-column-mapping-panel" style="display: none; padding: 10px 12px; border: 1px dashed var(--primary); border-radius: 8px; background: var(--bg-card); gap: 8px; flex-direction: column; font-size: 0.78rem;">
            <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px;">
              <strong style="color: var(--primary);"><i class="fa-solid fa-sliders"></i> Ánh xạ cột theo chuẩn (nếu file Excel không theo mẫu NK thanh toan mặc định)</strong>
              <div style="display: flex; gap: 6px; align-items: center;">
                <button type="button" id="btn-dn-reset-mapping" class="button button-outline button-sm" style="padding: 2px 8px; font-size: 0.74rem;">Mặc định chuẩn</button>
                <button type="button" id="btn-dn-apply-mapping" class="button button-primary button-sm" style="padding: 2px 10px; font-size: 0.74rem;">Áp dụng & Đọc lại</button>
              </div>
            </div>
            <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 8px;">
              <div><label style="font-size: 0.7rem; color: var(--text-muted); display: block;">Sheet dữ liệu</label><select id="map-dn-sheet" class="form-control" style="height: 28px; font-size: 0.75rem; padding: 2px 6px;"></select></div>
              <div><label style="font-size: 0.7rem; color: var(--text-muted); display: block;">Dòng bắt đầu đọc</label><input type="number" id="map-dn-start-row" class="form-control" min="1" placeholder="Tự động" style="height: 28px; font-size: 0.75rem; padding: 2px 6px;"></div>
              <div><label style="font-size: 0.7rem; color: var(--text-muted); display: block;">Cột Số ĐN *</label><select id="map-col-dnNo" class="form-control map-col-select" style="height: 28px; font-size: 0.75rem; padding: 2px 6px;"></select></div>
              <div><label style="font-size: 0.7rem; color: var(--text-muted); display: block;">Cột Ngày ĐN</label><select id="map-col-dnDate" class="form-control map-col-select" style="height: 28px; font-size: 0.75rem; padding: 2px 6px;"></select></div>
              <div><label style="font-size: 0.7rem; color: var(--text-muted); display: block;">Cột Hợp đồng / Đối tác</label><select id="map-col-contractCol" class="form-control map-col-select" style="height: 28px; font-size: 0.75rem; padding: 2px 6px;"></select></div>
              <div><label style="font-size: 0.7rem; color: var(--text-muted); display: block;">Cột Nội dung</label><select id="map-col-content" class="form-control map-col-select" style="height: 28px; font-size: 0.75rem; padding: 2px 6px;"></select></div>
              <div><label style="font-size: 0.7rem; color: var(--text-muted); display: block;">Cột KL hoàn thành</label><select id="map-col-actual" class="form-control map-col-select" style="height: 28px; font-size: 0.75rem; padding: 2px 6px;"></select></div>
              <div><label style="font-size: 0.7rem; color: var(--text-muted); display: block;">Cột KL nghiệm thu</label><select id="map-col-accepted" class="form-control map-col-select" style="height: 28px; font-size: 0.75rem; padding: 2px 6px;"></select></div>
              <div><label style="font-size: 0.7rem; color: var(--text-muted); display: block;">Cột Đề nghị TT</label><select id="map-col-request" class="form-control map-col-select" style="height: 28px; font-size: 0.75rem; padding: 2px 6px;"></select></div>
              <div><label style="font-size: 0.7rem; color: var(--text-muted); display: block;">Cột Đã thanh toán</label><select id="map-col-paid" class="form-control map-col-select" style="height: 28px; font-size: 0.75rem; padding: 2px 6px;"></select></div>
              <div><label style="font-size: 0.7rem; color: var(--text-muted); display: block;">Cột Ghi chú</label><select id="map-col-note" class="form-control map-col-select" style="height: 28px; font-size: 0.75rem; padding: 2px 6px;"></select></div>
            </div>
          </div>

          <!-- Thống kê nhanh -->
          <div id="dn-import-stats-bar" style="display: none; gap: 10px; align-items: center; flex-wrap: wrap; font-size: 0.8rem;"></div>

          <!-- Bảng so sánh tổng giá trị theo Hợp đồng (Đề nghị TT & Đã thanh toán) -->
          <div id="dn-contract-diff-panel" style="display: none; max-height: 280px; flex-direction: column; overflow: hidden; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card); flex-shrink: 0;"></div>

          <!-- Bảng danh sách ĐN xem trước & chỉnh sửa -->
          <div id="dn-import-table-wrap" style="flex: 1; min-height: 0; overflow: auto; border: 1px solid var(--border-color); border-radius: 8px;">
            <div style="padding: 46px 20px; text-align: center; color: var(--text-muted); line-height: 1.7;">
              <i class="fa-solid fa-file-excel" style="font-size: 2.4rem; color: #10b981; margin-bottom: 10px; display: block;"></i>
              <div>Hãy chọn file Excel / CSV chứa sheet <strong>NK thanh toan</strong> hoặc <strong>Kéo & thả file vào đây</strong>.</div>
              <div style="font-size: 0.82rem; margin-top: 6px; color: #0284c7;">
                <i class="fa-solid fa-lightbulb"></i> <strong>Mẹo khi file Excel đang mở:</strong> Trong Excel bấm <code>Ctrl + A</code> → <code>Ctrl + C</code>, rồi quay lại đây bấm <code>Ctrl + V</code> (hoặc nút <strong>Dán Excel</strong>) — không cần tắt file!
              </div>
            </div>
          </div>
        </div>

        <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center; gap: 10px; background: var(--bg-card);">
          <div style="display: flex; gap: 8px; align-items: center;">
            <button type="button" id="btn-dn-select-all-visible" class="button button-outline button-sm" disabled>Chọn tất cả đang hiện</button>
            <button type="button" id="btn-dn-unselect-all" class="button button-outline button-sm" disabled>Bỏ chọn</button>
            <button type="button" id="btn-dn-history-export" class="button button-outline button-sm" style="color: #0284c7; border-color: #7dd3fc;">
              <i class="fa-solid fa-clock-rotate-left"></i> Lịch sử & Xuất thay đổi (${this.getDnImportHistory().length})
            </button>
          </div>
          <div style="display: flex; gap: 10px; align-items: center;">
            <button type="button" class="button button-outline btn-close-dn-import">Đóng</button>
            <button type="button" id="btn-dn-apply-import" class="button button-primary" disabled style="font-weight: 700;">
              <i class="fa-solid fa-check"></i> Cập nhật vào Tab Giải ngân (0)
            </button>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    const closeModal = () => modal.remove();
    modal.querySelectorAll('.btn-close-dn-import').forEach((b) => b.addEventListener('click', closeModal));
    modal.querySelector('#btn-dn-history-export')?.addEventListener('click', () => {
      this.openDnHistoryExportModal();
    });

    const validContracts = (this.contracts || []).filter((c) => !this.isContractOrAncestorCanceled(c));
    const contractOptionsHtml = (selectedCid) => {
      const hasSelectedInValid = validContracts.some((c) => c.id === selectedCid);
      const extraCanceledContract =
        selectedCid && !hasSelectedInValid ? (this.contracts || []).find((c) => c.id === selectedCid) : null;
      const extraOpt = extraCanceledContract
        ? `<option value="${extraCanceledContract.id}" selected>${`[Đã hủy] [Nhóm ${extraCanceledContract.group || 'B'}] ${extraCanceledContract.contract_no || extraCanceledContract.id} — ${extraCanceledContract.company_b || extraCanceledContract.company_a || ''}`.slice(0, 75)}</option>`
        : '';
      return (
        `<option value="">-- Chưa khớp HĐ (chọn thủ công) --</option>` +
        extraOpt +
        validContracts
          .map((c) => {
            const label = `[Nhóm ${c.group || 'B'}] ${c.contract_no || c.id} — ${c.company_b || c.company_a || ''}`;
            return `<option value="${c.id}" ${c.id === selectedCid ? 'selected' : ''}>${label.slice(0, 75)}</option>`;
          })
          .join('')
      );
    };

    const getVisibleItems = () => {
      const qNorm = this.removeAccents(searchQuery.trim());
      const fromNum = dnFrom !== '' ? Number(dnFrom) : null;
      const toNum = dnTo !== '' ? Number(dnTo) : null;

      return parsedItems.filter((it) => {
        if (selectedDiffContractId && it.contract_id !== selectedDiffContractId) return false;
        if (!includeUnchanged && filterMode !== 'all' && it.statusType === 'unchanged') return false;
        if (filterMode === 'new' && it.statusType !== 'new') return false;
        if (filterMode === 'changed' && it.statusType !== 'changed') return false;
        if (filterMode === 'actionable' && !includeUnchanged && it.statusType === 'unchanged') return false;

        const dnNum = parseInt(String(it.dn_no).replace(/[^\d]/g, ''), 10);
        if (fromNum !== null && !isNaN(fromNum) && (isNaN(dnNum) || dnNum < fromNum)) return false;
        if (toNum !== null && !isNaN(toNum) && (isNaN(dnNum) || dnNum > toNum)) return false;

        if (qNorm) {
          const cObj = (this.contracts || []).find((c) => c.id === it.contract_id);
          const hay = this.removeAccents([it.dn_no, it.item_name, it.sectionContext, cObj?.contract_no, cObj?.company_b, it.note].filter(Boolean).join(' '));
          if (!hay.includes(qNorm)) return false;
        }
        return true;
      });
    };

    const updateApplyButtonCount = () => {
      const chosenCount = parsedItems.filter((it) => it.selected && it.contract_id).length;
      const applyBtn = modal.querySelector('#btn-dn-apply-import');
      if (applyBtn) {
        applyBtn.disabled = chosenCount === 0;
        applyBtn.innerHTML = `<i class="fa-solid fa-check"></i> Cập nhật vào Tab Giải ngân (${chosenCount})`;
      }
    };

    const computeContractTotalsCompare = () => {
      const realDbPays = (this.payments || []).filter((p) => !p.is_header);
      const allCMap = new Map((this.contracts || []).map((c) => [c.id, c]));
      const groups = new Map();

      const ensureGroup = (cid) => {
        const key = cid || '__UNASSIGNED__';
        if (!groups.has(key)) {
          const cObj = cid ? allCMap.get(cid) : null;
          groups.set(key, {
            key,
            contractId: cid || '',
            contractNo: cObj ? (cObj.contract_no || cObj.id) : '[Chưa gán hợp đồng]',
            company: cObj ? (cObj.company_b || cObj.company_a || '') : '',
            group: cObj ? (cObj.group || 'B') : '',
            excelReq: 0,
            excelPaid: 0,
            excelCount: 0,
            summaryReq: 0,
            summaryPaid: 0,
            hasSummary: false,
            summaryRowIndex: 0,
            dbReq: 0,
            dbPaid: 0,
            dbCount: 0,
            items: [],
          });
        }
        return groups.get(key);
      };

      parsedItems.forEach((it) => {
        const g = ensureGroup(it.contract_id);
        const cObj = it.contract_id ? allCMap.get(it.contract_id) : null;
        const rate = cObj && Number(cObj.exchange_rate) > 1 ? Number(cObj.exchange_rate) : 1;
        g.excelReq += (Number(it.request_amount) || 0) * rate;
        g.excelPaid += (Number(it.paid_amount) || 0) * rate;
        g.excelCount += 1;
        g.items.push(it);
      });

      (parsedContractSummaries || []).forEach((sumObj) => {
        if (!sumObj?.contract_id) return;
        const g = ensureGroup(sumObj.contract_id);
        if (g.hasSummary) return; // Mỗi hợp đồng/gói thầu chỉ lấy 1 dòng tổng hợp tiêu đề đầu tiên
        const cObj = allCMap.get(sumObj.contract_id);
        const rate = cObj && Number(cObj.exchange_rate) > 1 ? Number(cObj.exchange_rate) : 1;
        g.hasSummary = true;
        g.summaryRowIndex = sumObj.rowIndex || g.summaryRowIndex;
        g.summaryReq = (Number(sumObj.request_amount) || 0) * rate;
        g.summaryPaid = (Number(sumObj.paid_amount) || 0) * rate;
      });

      groups.forEach((g) => {
        if (!g.contractId) return;
        const dbPays = realDbPays.filter((p) => p.contract_id === g.contractId);
        g.dbCount = dbPays.length;
        dbPays.forEach((p) => {
          g.dbReq += this.getPaymentVnd(p, 'request_amount');
          g.dbPaid += this.getPaymentVnd(p, 'paid_amount');
        });
      });

      const list = Array.from(groups.values()).map((g) => {
        const diffReq = g.excelReq - g.dbReq;
        const diffPaid = g.excelPaid - g.dbPaid;
        const summaryDiffDbReq = g.hasSummary ? g.summaryReq - g.dbReq : 0;
        const summaryDiffDbPaid = g.hasSummary ? g.summaryPaid - g.dbPaid : 0;
        const summaryVsDetailGapReq = g.hasSummary ? g.summaryReq - g.excelReq : 0;
        const summaryVsDetailGapPaid = g.hasSummary ? g.summaryPaid - g.excelPaid : 0;
        const hasSummaryGap = g.hasSummary && (Math.abs(summaryVsDetailGapReq) > 2 || Math.abs(summaryVsDetailGapPaid) > 2);
        const hasDiff =
          Math.abs(diffReq) > 2 ||
          Math.abs(diffPaid) > 2 ||
          (g.hasSummary && (Math.abs(summaryDiffDbReq) > 2 || Math.abs(summaryDiffDbPaid) > 2));

        // Tự động tìm các ĐN dẫn đến sự khác biệt giữa File và DB
        const causes = [];
        if (hasDiff) {
          g.items
            .filter((it) => it.statusType === 'new')
            .forEach((it) => {
              causes.push({
                kind: 'new',
                label: `Mới: ĐN ${it.dn_no || '00'} (ĐNTT ${this.formatMoneyPlain(it.request_amount)}, Đã TT ${this.formatMoneyPlain(it.paid_amount)})`,
              });
            });

          g.items
            .filter((it) => it.statusType === 'changed')
            .forEach((it) => {
              causes.push({
                kind: 'changed',
                label: `Sửa: ĐN ${it.dn_no || '00'} (${(it.diffs || []).join(', ')})`,
              });
            });

          if (g.contractId) {
            const matchedDbIds = new Set(g.items.map((it) => it.existingPayId).filter(Boolean));
            const dbPays = realDbPays.filter((p) => p.contract_id === g.contractId);
            dbPays
              .filter((p) => !matchedDbIds.has(p.id))
              .forEach((p) => {
                const reqVnd = this.getPaymentVnd(p, 'request_amount');
                const paidVnd = this.getPaymentVnd(p, 'paid_amount');
                causes.push({
                  kind: 'missing_in_file',
                  label: `Chỉ có ở DB (thiếu ở File): ĐN ${p.payment_no || '00'} • ${this.getPaymentContent(p).slice(0, 32)} (ĐNTT ${this.formatMoneyPlain(reqVnd)}, Đã TT ${this.formatMoneyPlain(paidVnd)})`,
                });
              });
          }

          if (hasSummaryGap) {
            causes.push({
              kind: 'summary_gap',
              label: `Tổng dòng tiêu đề Excel (dòng ${g.summaryRowIndex}) ≠ Tổng ĐN con đọc được (chênh ĐNTT ${this.formatMoneyPlain(summaryVsDetailGapReq)}, Đã TT ${this.formatMoneyPlain(summaryVsDetailGapPaid)})`,
            });
          }
        }

        return { ...g, diffReq, diffPaid, hasSummaryGap, hasDiff, causes };
      });

      list.sort((a, b) => {
        if (a.hasDiff !== b.hasDiff) return a.hasDiff ? -1 : 1;
        const maxDiffA = Math.max(Math.abs(a.diffReq), Math.abs(a.diffPaid));
        const maxDiffB = Math.max(Math.abs(b.diffReq), Math.abs(b.diffPaid));
        if (maxDiffA !== maxDiffB) return maxDiffB - maxDiffA;
        return String(a.contractNo).localeCompare(String(b.contractNo), 'vi', { numeric: true });
      });

      const totalExcelReq = list.reduce((s, x) => s + x.excelReq, 0);
      const totalDbReq = list.reduce((s, x) => s + x.dbReq, 0);
      const totalExcelPaid = list.reduce((s, x) => s + x.excelPaid, 0);
      const totalDbPaid = list.reduce((s, x) => s + x.dbPaid, 0);
      const diffCount = list.filter((x) => x.hasDiff).length;

      return { list, diffCount, totalExcelReq, totalDbReq, totalExcelPaid, totalDbPaid };
    };

    const renderContractDiffPanel = () => {
      const panel = modal.querySelector('#dn-contract-diff-panel');
      if (!panel) return;
      if (!showContractDiffPanel || (parsedItems.length === 0 && parsedContractSummaries.length === 0)) {
        panel.style.display = 'none';
        return;
      }

      const cmp = computeContractTotalsCompare();
      const rowsToShow = diffOnlyContracts ? cmp.list.filter((x) => x.hasDiff) : cmp.list;
      const fmtDiff = (val) => {
        if (Math.abs(val) <= 2) return `<span style="color: #10b981; font-weight: 600;">Khớp</span>`;
        const sign = val > 0 ? '+' : '';
        const color = val > 0 ? '#0284c7' : '#dc2626';
        return `<span style="color: ${color}; font-weight: 700;">${sign}${this.formatMoneyPlain(val)}</span>`;
      };

      const prevDiffScrollEl = panel.querySelector('#dn-diff-scroll-wrap');
      const prevDiffScrollTop = prevDiffScrollEl ? prevDiffScrollEl.scrollTop : 0;
      const prevDiffScrollLeft = prevDiffScrollEl ? prevDiffScrollEl.scrollLeft : 0;

      panel.style.display = 'flex';
      panel.innerHTML = `
        <div style="flex-shrink: 0; padding: 8px 12px; border-bottom: 1px solid var(--border-color); background: var(--bg-card-subtle); display: flex; flex-wrap: wrap; gap: 12px; align-items: center; justify-content: space-between; font-size: 0.78rem;">
          <div style="display: flex; flex-wrap: wrap; gap: 14px; align-items: center;">
            <strong><i class="fa-solid fa-scale-balanced" style="color: var(--primary);"></i> Đối chiếu tổng theo Hợp đồng:</strong>
            <span>Đề nghị TT: File <strong>${this.formatMoneyPlain(cmp.totalExcelReq)}</strong> vs DB <strong>${this.formatMoneyPlain(cmp.totalDbReq)}</strong></span>
            <span>Đã TT: File <strong>${this.formatMoneyPlain(cmp.totalExcelPaid)}</strong> vs DB <strong>${this.formatMoneyPlain(cmp.totalDbPaid)}</strong></span>
          </div>
          <label style="display: inline-flex; align-items: center; gap: 5px; cursor: pointer; font-weight: 600;">
            <input type="checkbox" id="chk-dn-diff-only" ${diffOnlyContracts ? 'checked' : ''}>
            <span>Chỉ hiện HĐ có chênh lệch (${cmp.diffCount})</span>
          </label>
        </div>
        ${
          rowsToShow.length === 0
            ? `<div style="padding: 20px; text-align: center; color: #10b981; font-size: 0.82rem; font-weight: 600;">
                <i class="fa-solid fa-circle-check"></i> Tổng Đề nghị TT & Đã thanh toán của tất cả hợp đồng trong file đều khớp với dữ liệu hiện tại!
               </div>`
            : `<div id="dn-diff-scroll-wrap" style="flex: 1; min-height: 0; overflow: auto;">
                <table class="data-table" style="width: 100%; font-size: 0.75rem; margin: 0;">
                  <thead style="position: sticky; top: 0; z-index: 5; background: var(--bg-card-subtle);">
                    <tr>
                      <th style="text-align: left; background: var(--bg-card-subtle);">Hợp đồng / Phụ lục & ĐN gây chênh lệch</th>
                      <th style="text-align: right; background: var(--bg-card-subtle);">Đề nghị TT (File)</th>
                      <th style="text-align: right; background: var(--bg-card-subtle);">Đề nghị TT (DB)</th>
                      <th style="text-align: right; background: var(--bg-card-subtle);">Đã thanh toán (File)</th>
                      <th style="text-align: right; background: var(--bg-card-subtle);">Đã thanh toán (DB)</th>
                      <th style="width: 76px; text-align: center; background: var(--bg-card-subtle);">Chi tiết</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${rowsToShow
                      .map((g) => {
                        const isSelRow = selectedDiffContractId && selectedDiffContractId === g.contractId;
                        const reqDiff = Math.abs(g.diffReq) > 2;
                        const paidDiff = Math.abs(g.diffPaid) > 2;
                        const causeBadgeStyle = (kind) => {
                          if (kind === 'new') return 'background: #dcfce7; color: #166534;';
                          if (kind === 'changed') return 'background: #fef3c7; color: #92400e;';
                          if (kind === 'missing_in_file') return 'background: #fee2e2; color: #991b1b;';
                          return 'background: #e0f2fe; color: #0369a1;';
                        };
                        const causesHtml =
                          g.causes && g.causes.length > 0
                            ? `<div style="display: flex; flex-wrap: wrap; gap: 4px; margin-top: 4px;">
                                ${g.causes
                                  .slice(0, 6)
                                  .map(
                                    (c) =>
                                      `<span style="font-size: 0.67rem; padding: 1px 6px; border-radius: 6px; font-weight: 600; ${causeBadgeStyle(c.kind)}">${this.escapeHtml(c.label)}</span>`
                                  )
                                  .join('')}
                                ${g.causes.length > 6 ? `<span style="font-size: 0.67rem; color: var(--text-muted);">+${g.causes.length - 6} ĐN khác...</span>` : ''}
                               </div>`
                            : '';
                        return `
                        <tr class="dn-diff-contract-row" data-contract-id="${g.contractId || ''}" style="cursor: ${g.contractId ? 'pointer' : 'default'}; background: ${isSelRow ? 'rgba(37,99,235,0.12)' : ''};">
                          <td>
                            <div style="font-weight: 700; color: ${!g.contractId ? '#dc2626' : (isSelRow ? 'var(--primary)' : 'var(--text-main)')};">
                              ${g.group ? `<span class="badge ${g.group === 'A' ? 'badge-primary' : 'badge-warning'}" style="font-size: 0.65rem; padding: 1px 4px; margin-right: 4px;">${g.group}</span>` : ''}${g.contractNo}
                            </div>
                            <div style="font-size: 0.68rem; color: var(--text-muted);">${g.company ? `${g.company} • ` : ''}File: ${g.excelCount} ĐN | DB: ${g.dbCount} ĐN</div>
                            ${causesHtml}
                          </td>
                          <td style="text-align: right; font-variant-numeric: tabular-nums; ${reqDiff ? 'color: #d97706; font-weight: 700;' : ''}">
                            ${this.formatMoneyPlain(g.excelReq)}
                            ${g.hasSummaryGap ? `<div style="font-size: 0.66rem; color: #0284c7;">Tiêu đề: ${this.formatMoneyPlain(g.summaryReq)}</div>` : ''}
                          </td>
                          <td style="text-align: right; font-variant-numeric: tabular-nums; color: var(--text-muted);">${this.formatMoneyPlain(g.dbReq)}</td>
                          <td style="text-align: right; font-variant-numeric: tabular-nums; ${paidDiff ? 'color: #0284c7; font-weight: 700;' : 'font-weight: 600;'}">
                            ${this.formatMoneyPlain(g.excelPaid)}
                            ${g.hasSummaryGap ? `<div style="font-size: 0.66rem; color: #0284c7;">Tiêu đề: ${this.formatMoneyPlain(g.summaryPaid)}</div>` : ''}
                          </td>
                          <td style="text-align: right; font-variant-numeric: tabular-nums; color: var(--text-muted);">${this.formatMoneyPlain(g.dbPaid)}</td>
                          <td style="text-align: center;">
                            ${
                              g.contractId
                                ? `<button type="button" class="button ${isSelRow ? 'button-primary' : 'button-outline'} button-sm btn-dn-filter-contract" data-contract-id="${g.contractId}" style="padding: 2px 7px; font-size: 0.7rem;" title="Xem các ĐN sai khác và ĐN thiếu của hợp đồng này">${isSelRow ? 'Đang xem' : 'Xem ĐN'}</button>`
                                : '—'
                            }
                          </td>
                        </tr>
                      `;
                      })
                      .join('')}
                  </tbody>
                </table>
              </div>`
        }
      `;

      const newDiffScrollEl = panel.querySelector('#dn-diff-scroll-wrap');
      if (newDiffScrollEl && (prevDiffScrollTop > 0 || prevDiffScrollLeft > 0)) {
        newDiffScrollEl.scrollTop = prevDiffScrollTop;
        newDiffScrollEl.scrollLeft = prevDiffScrollLeft;
      }

      panel.querySelector('#chk-dn-diff-only')?.addEventListener('change', (e) => {
        diffOnlyContracts = e.target.checked;
        renderContractDiffPanel();
      });
      const selectContractFromDiff = (cid) => {
        if (!cid) return;
        selectedDiffContractId = selectedDiffContractId === cid ? '' : cid;
        if (selectedDiffContractId) {
          filterMode = 'actionable';
          includeUnchanged = false;
          searchQuery = '';
          const sInp = modal.querySelector('#dn-import-search');
          const fSel = modal.querySelector('#dn-import-filter-mode');
          const chkOld = modal.querySelector('#chk-dn-include-old');
          if (sInp) sInp.value = '';
          if (fSel) fSel.value = 'actionable';
          if (chkOld) chkOld.checked = false;
        }
        renderTable();
      };
      panel.querySelectorAll('.dn-diff-contract-row').forEach((tr) => {
        tr.addEventListener('click', (e) => {
          if (e.target.closest('.btn-dn-filter-contract')) return;
          selectContractFromDiff(tr.getAttribute('data-contract-id') || '');
        });
      });
      panel.querySelectorAll('.btn-dn-filter-contract').forEach((btn) => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          selectContractFromDiff(btn.getAttribute('data-contract-id') || '');
        });
      });
    };

    const renderTable = () => {
      const statsBar = modal.querySelector('#dn-import-stats-bar');
      const wrap = modal.querySelector('#dn-import-table-wrap');
      const selAllBtn = modal.querySelector('#btn-dn-select-all-visible');
      const unselBtn = modal.querySelector('#btn-dn-unselect-all');
      if (!wrap) return;

      const countNew = parsedItems.filter((i) => i.statusType === 'new').length;
      const countChanged = parsedItems.filter((i) => i.statusType === 'changed').length;
      const countSame = parsedItems.filter((i) => i.statusType === 'unchanged').length;
      const visible = getVisibleItems();
      const cmp = computeContractTotalsCompare();

      // Tìm các ĐN có trong DB nhưng bị thiếu trong File Excel cho hợp đồng đang chọn đối chiếu
      let missingInFilePays = [];
      if (selectedDiffContractId) {
        const matchedPayIds = new Set(parsedItems.map((it) => it.existingPayId).filter(Boolean));
        const matchedDnSet = new Set(
          parsedItems
            .filter((it) => it.contract_id === selectedDiffContractId)
            .map((it) => String(it.dn_no || '').trim().replace(/^ĐN[-_\s]*/i, '').replace(/^DN[-_\s]*/i, '').replace(/^0+(?=\d)/, '').toLowerCase())
            .filter(Boolean)
        );
        missingInFilePays = (this.payments || []).filter((p) => {
          if (p.is_header || p.contract_id !== selectedDiffContractId) return false;
          if (matchedPayIds.has(p.id)) return false;
          const pDn = String(p.payment_no || '').trim().replace(/^ĐN[-_\s]*/i, '').replace(/^DN[-_\s]*/i, '').replace(/^0+(?=\d)/, '').toLowerCase();
          if (pDn && matchedDnSet.has(pDn)) return false;
          return true;
        });
      }

      if (statsBar) {
        statsBar.style.display = parsedItems.length > 0 ? 'flex' : 'none';
        const getDiffBtnStyle = () => {
          if (cmp.diffCount > 0) {
            return showContractDiffPanel
              ? 'background: #d97706; color: #ffffff; border-color: #b45309; font-weight: 700; box-shadow: 0 0 0 2px rgba(217,119,6,0.22);'
              : 'background: #fef3c7; color: #b45309; border-color: #f59e0b; font-weight: 700;';
          }
          return showContractDiffPanel
            ? 'background: #16a34a; color: #ffffff; border-color: #15803d; font-weight: 700; box-shadow: 0 0 0 2px rgba(22,163,74,0.22);'
            : 'background: #dcfce7; color: #15803d; border-color: #86efac; font-weight: 700;';
        };
        const selContractObj = selectedDiffContractId ? (this.contracts || []).find((c) => c.id === selectedDiffContractId) : null;
        const selectedContractChip = selContractObj
          ? `<button type="button" id="btn-clear-diff-contract-filter" class="button button-outline button-sm" style="padding: 2px 8px; font-size: 0.74rem; background: #eff6ff; color: #1d4ed8; border-color: #93c5fd; font-weight: 600;" title="Bỏ lọc theo hợp đồng này">
               HĐ: ${selContractObj.contract_no || selContractObj.id} &times;
             </button>`
          : '';
        statsBar.innerHTML = `
          <span class="badge badge-primary">Sheet: ${currentSheetName} (${parsedItems.length} dòng ĐN)</span>
          <span class="badge badge-success">Mới: ${countNew}</span>
          <span class="badge badge-warning">ĐN cũ thay đổi: ${countChanged}</span>
          <span class="badge" style="background: var(--bg-card-subtle); color: var(--text-muted); border: 1px solid var(--border-color);">Khớp cũ: ${countSame}</span>
          <button type="button" id="btn-toggle-dn-contract-diff" class="button button-outline button-sm" style="padding: 2px 10px; font-size: 0.76rem; ${getDiffBtnStyle()}" title="Bấm để mở / đóng bảng so sánh tổng theo Hợp đồng">
            <i class="fa-solid fa-scale-balanced"></i> So sánh tổng HĐ (${cmp.diffCount > 0 ? `${cmp.diffCount} HĐ lệch` : 'Khớp 100%'}) ${showContractDiffPanel ? '▾' : '▸'}
          </button>
          ${selectedContractChip}
          <span style="margin-left: auto; color: var(--text-muted);">Đang hiển thị: <strong>${visible.length + missingInFilePays.length}</strong> dòng</span>
        `;
        statsBar.querySelector('#btn-toggle-dn-contract-diff')?.addEventListener('click', () => {
          showContractDiffPanel = !showContractDiffPanel;
          const btn = statsBar.querySelector('#btn-toggle-dn-contract-diff');
          if (btn) {
            btn.setAttribute('style', `padding: 2px 10px; font-size: 0.76rem; ${getDiffBtnStyle()}`);
            btn.innerHTML = `<i class="fa-solid fa-scale-balanced"></i> So sánh tổng HĐ (${cmp.diffCount > 0 ? `${cmp.diffCount} HĐ lệch` : 'Khớp 100%'}) ${showContractDiffPanel ? '▾' : '▸'}`;
          }
          renderContractDiffPanel();
        });
        statsBar.querySelector('#btn-clear-diff-contract-filter')?.addEventListener('click', () => {
          selectedDiffContractId = '';
          renderTable();
        });
      }
      renderContractDiffPanel();
      if (selAllBtn) selAllBtn.disabled = visible.length === 0;
      if (unselBtn) unselBtn.disabled = parsedItems.length === 0;

      if (visible.length === 0 && missingInFilePays.length === 0) {
        wrap.innerHTML = `<div style="padding: 40px 20px; text-align: center; color: var(--text-muted);">Không có dòng ĐN nào khớp bộ lọc hiện tại.</div>`;
        updateApplyButtonCount();
        return;
      }

      const missingRowsHtml = missingInFilePays
        .map((p) => {
          const cObj = (this.contracts || []).find((c) => c.id === p.contract_id);
          const pDate = this.formatDate(p.payment_date);
          return `
            <tr style="background: rgba(239, 68, 68, 0.06);">
              <td style="text-align: center;">
                <button type="button" class="button button-outline button-sm btn-delete-missing-db-pay" data-pay-id="${p.id}" title="Xóa ĐN này khỏi DB nếu không còn tồn tại trên file chuẩn" style="padding: 2px 6px; font-size: 0.68rem; color: #dc2626; border-color: #fca5a5;">Xóa DB</button>
              </td>
              <td style="text-align: center;">
                <span class="badge" style="font-size: 0.66rem; background: #fee2e2; color: #b91c1c; border: 1px solid #fecaca;">Thiếu trong File</span>
                <div style="font-size: 0.64rem; color: #b91c1c; margin-top: 2px;">Chỉ có ở DB</div>
              </td>
              <td style="text-align: center; font-weight: 700; color: #b91c1c;">${p.payment_no || '—'}</td>
              <td style="text-align: center; font-size: 0.75rem;">${pDate}</td>
              <td style="font-size: 0.73rem; font-weight: 600;">${cObj ? (cObj.contract_no || cObj.id) : p.contract_id}</td>
              <td style="font-size: 0.75rem;">${this.getPaymentContent(p)}</td>
              <td style="text-align: right; font-variant-numeric: tabular-nums;">${this.formatMoneyPlain(p.actual_volume || 0)}</td>
              <td style="text-align: right; font-variant-numeric: tabular-nums;">${this.formatMoneyPlain(p.accepted_vol || 0)}</td>
              <td style="text-align: right; font-variant-numeric: tabular-nums; font-weight: 600;">${this.formatMoneyPlain(p.request_amount || 0)}</td>
              <td style="text-align: right; font-variant-numeric: tabular-nums; font-weight: 700; color: #b91c1c;">${this.formatMoneyPlain(p.paid_amount || 0)}</td>
              <td style="font-size: 0.73rem; color: var(--text-muted);">${p.note || 'Đang có ở Tab Giải ngân nhưng không có trong file upload'}</td>
            </tr>
          `;
        })
        .join('');

      wrap.innerHTML = `
        <table class="data-table" style="width: 100%; font-size: 0.78rem; margin: 0;">
          <thead style="position: sticky; top: 0; z-index: 5;">
            <tr>
              <th style="width: 34px; text-align: center;">Chọn</th>
              <th style="width: 92px; text-align: center;">Trạng thái</th>
              <th style="width: 102px; min-width: 98px; text-align: center;">Số ĐN</th>
              <th style="width: 124px; min-width: 124px; max-width: 128px; text-align: center;">Ngày ĐN</th>
              <th style="width: 175px; min-width: 165px; max-width: 185px;">Hợp đồng gán</th>
              <th style="width: 160px; min-width: 145px; max-width: 175px;">Nội dung đợt thanh toán</th>
              <th style="width: 122px; min-width: 115px; text-align: right;">KL hoàn thành</th>
              <th style="width: 122px; min-width: 115px; text-align: right;">KL nghiệm thu</th>
              <th style="width: 122px; min-width: 115px; text-align: right;">Đề nghị TT</th>
              <th style="width: 122px; min-width: 115px; text-align: right;">Đã thanh toán</th>
              <th style="min-width: 110px;">Ghi chú</th>
            </tr>
          </thead>
          <tbody>
            ${missingRowsHtml}
            ${visible
              .map((it) => {
                const badge =
                  it.statusType === 'new'
                    ? `<span class="badge badge-success" style="font-size: 0.68rem;">Mới</span>`
                    : it.statusType === 'changed'
                    ? `<span class="badge badge-warning" style="font-size: 0.68rem;" title="${it.diffs.join('\n').replace(/"/g, '&quot;')}">Thay đổi</span>`
                    : `<span class="badge" style="font-size: 0.68rem; background: var(--bg-card-subtle); color: var(--text-muted);">Khớp</span>`;

                return `
                  <tr data-uid="${it.uid}">
                    <td style="text-align: center;">
                      <input type="checkbox" class="chk-dn-row" data-uid="${it.uid}" ${it.selected ? 'checked' : ''}>
                    </td>
                    <td style="text-align: center;" title="${it.diffs.join(' | ').replace(/"/g, '&quot;')}">
                      ${badge}
                      ${it.diffs.length > 0 ? `<div style="font-size: 0.66rem; color: #d97706; margin-top: 2px; max-width: 92px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">${it.diffs[0]}</div>` : ''}
                    </td>
                    <td style="min-width: 98px;">
                      <div style="display: flex; align-items: center; gap: 3px;">
                        <input type="text" class="form-control dn-edit-field" data-uid="${it.uid}" data-field="dn_no" value="${String(it.dn_no).replace(/"/g, '&quot;')}" style="height: 26px; padding: 2px 4px; font-size: 0.76rem; text-align: center; font-weight: 700; flex: 1; min-width: 48px;">
                        <button type="button" class="button button-outline btn-dn-view-excel-row" data-row-index="${it.rowIndex}" data-dn-no="${String(it.dn_no).replace(/"/g, '&quot;')}" title="Xem dòng ${it.rowIndex} trong file Excel" style="height: 26px; width: 22px; padding: 0; font-size: 0.68rem; flex-shrink: 0; color: #10b981; border-color: #6ee7b7; display: inline-flex; align-items: center; justify-content: center;"><i class="fa-solid fa-file-excel"></i></button>
                      </div>
                    </td>
                    <td style="width: 124px; min-width: 124px; max-width: 128px; padding: 4px 5px !important; box-sizing: border-box;">
                      <div style="display: flex; align-items: center; gap: 3px; width: 100%;">
                        <input type="date" class="form-control dn-edit-field" data-uid="${it.uid}" data-field="dn_date" value="${it.dn_date || ''}" style="height: 26px; padding: 2px 2px; font-size: 0.71rem; flex: 1; min-width: 0;">
                        <button type="button" class="button button-outline btn-dn-swap-row-date" data-uid="${it.uid}" title="Đảo ngày ↔ tháng dòng này" style="height: 26px; width: 22px; padding: 0; font-size: 0.68rem; flex-shrink: 0; display: inline-flex; align-items: center; justify-content: center;">⇄</button>
                      </div>
                    </td>
                    <td style="width: 175px; max-width: 185px;">
                      <select class="form-control dn-edit-field" data-uid="${it.uid}" data-field="contract_id" style="height: 26px; padding: 2px 4px; font-size: 0.73rem; width: 100%;" title="${it.sectionContext.replace(/"/g, '&quot;')}">
                        ${contractOptionsHtml(it.contract_id)}
                      </select>
                      <div style="font-size: 0.65rem; color: var(--text-muted); margin-top: 2px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; max-width: 172px;" title="${it.sectionContext.replace(/"/g, '&quot;')}">${it.sectionContext}</div>
                    </td>
                    <td style="width: 160px; max-width: 175px;"><input type="text" class="form-control dn-edit-field" data-uid="${it.uid}" data-field="item_name" value="${String(it.item_name).replace(/"/g, '&quot;')}" style="height: 26px; padding: 2px 6px; font-size: 0.75rem; width: 100%;" title="${String(it.item_name).replace(/"/g, '&quot;')}"></td>
                    <td><input type="text" class="form-control dn-edit-field dn-money-input" data-uid="${it.uid}" data-field="actual_volume" value="${this.formatNumberWithDots(Math.round(it.actual_volume || 0))}" style="height: 26px; padding: 2px 6px; font-size: 0.75rem; text-align: right; font-variant-numeric: tabular-nums;"></td>
                    <td><input type="text" class="form-control dn-edit-field dn-money-input" data-uid="${it.uid}" data-field="accepted_vol" value="${this.formatNumberWithDots(Math.round(it.accepted_vol || 0))}" style="height: 26px; padding: 2px 6px; font-size: 0.75rem; text-align: right; font-variant-numeric: tabular-nums;"></td>
                    <td><input type="text" class="form-control dn-edit-field dn-money-input" data-uid="${it.uid}" data-field="request_amount" value="${this.formatNumberWithDots(Math.round(it.request_amount || 0))}" style="height: 26px; padding: 2px 6px; font-size: 0.75rem; text-align: right; font-variant-numeric: tabular-nums;"></td>
                    <td><input type="text" class="form-control dn-edit-field dn-money-input" data-uid="${it.uid}" data-field="paid_amount" value="${this.formatNumberWithDots(Math.round(it.paid_amount || 0))}" style="height: 26px; padding: 2px 6px; font-size: 0.75rem; text-align: right; font-weight: 700; font-variant-numeric: tabular-nums;"></td>
                    <td><input type="text" class="form-control dn-edit-field" data-uid="${it.uid}" data-field="note" value="${String(it.note || '').replace(/"/g, '&quot;')}" style="height: 26px; padding: 2px 6px; font-size: 0.74rem;"></td>
                  </tr>
                `;
              })
              .join('')}
          </tbody>
        </table>
      `;

      wrap.querySelectorAll('.btn-delete-missing-db-pay').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const pid = btn.getAttribute('data-pay-id');
          if (!pid) return;
          const ok = await this.confirmAsync({
            title: 'Xóa đợt thanh toán khỏi DB?',
            message: 'Đợt thanh toán này đang có trong DB nhưng không có trong file upload. Bạn có chắc chắn muốn xóa khỏi Tab Giải ngân không?',
            confirmText: 'Xóa khỏi DB',
            cancelText: 'Giữ lại',
            type: 'warning',
          });
          if (!ok) return;
          await this.deletePaymentSafe(pid);
          await this.loadData();
          this.render();
          await this.syncToLocalFile();
          renderTable();
          this.showToast('Đã xóa đợt thanh toán dư khỏi Tab Giải ngân.', 'success');
        });
      });

      wrap.querySelectorAll('.btn-dn-view-excel-row').forEach((btn) => {
        btn.addEventListener('click', () => {
          const rowIdx = parseInt(btn.getAttribute('data-row-index') || '0', 10);
          const dnNo = btn.getAttribute('data-dn-no') || '';
          openExcelRowPreviewModal(rowIdx, dnNo);
        });
      });

      wrap.querySelectorAll('.chk-dn-row').forEach((chk) => {
        chk.addEventListener('change', () => {
          const item = parsedItems.find((x) => x.uid === chk.dataset.uid);
          if (item) item.selected = chk.checked;
          updateApplyButtonCount();
          if (showContractDiffPanel) renderContractDiffPanel();
        });
      });

      wrap.querySelectorAll('.dn-edit-field').forEach((el) => {
        el.addEventListener('change', () => {
          const item = parsedItems.find((x) => x.uid === el.dataset.uid);
          if (!item) return;
          const field = el.dataset.field;
          if (['actual_volume', 'accepted_vol', 'request_amount', 'paid_amount'].includes(field)) {
            const parsedVal = this.parseNumberFromDots(el.value) || 0;
            item[field] = parsedVal;
            el.value = this.formatNumberWithDots(Math.round(parsedVal));
          } else {
            item[field] = el.value;
          }
          if (field === 'contract_id' && item.contract_id) {
            item.selected = true;
            const rowChk = wrap.querySelector(`.chk-dn-row[data-uid="${item.uid}"]`);
            if (rowChk) rowChk.checked = true;
          }
          updateApplyButtonCount();
          if (showContractDiffPanel) renderContractDiffPanel();
        });
      });

      wrap.querySelectorAll('.btn-dn-swap-row-date').forEach((btn) => {
        btn.addEventListener('click', () => {
          const item = parsedItems.find((x) => x.uid === btn.dataset.uid);
          if (!item || !item.dn_date) return;
          const m = String(item.dn_date).match(/^(\d{4})-(\d{2})-(\d{2})$/);
          if (!m) return;
          const mm = Number(m[2]);
          const dd = Number(m[3]);
          if (dd >= 1 && dd <= 12 && mm >= 1 && mm <= 12) {
            item.dn_date = `${m[1]}-${m[3]}-${m[2]}`;
            const dateInp = wrap.querySelector(`.dn-edit-field[data-uid="${item.uid}"][data-field="dn_date"]`);
            if (dateInp) dateInp.value = item.dn_date;
          } else {
            this.showToast('Không thể đảo vì ngày lớn hơn 12!', 'warning');
          }
        });
      });

      updateApplyButtonCount();
    };

    const populateMappingUI = () => {
      const sheetSel = modal.querySelector('#map-dn-sheet');
      if (sheetSel) {
        sheetSel.innerHTML = (availableSheets || []).map((s) => `<option value="${s.replace(/"/g, '&quot;')}" ${s === currentSheetName ? 'selected' : ''}>${s}</option>`).join('');
      }
      const defaults = { dnNo: 11, dnDate: 12, contractCol: -1, content: 1, actual: 5, accepted: 6, request: 7, paid: 8, note: 10 };
      const curMap = customColMap || defaults;
      const colLetter = (i) => {
        let s = ''; let n = i;
        while (n >= 0) { s = String.fromCharCode((n % 26) + 65) + s; n = Math.floor(n / 26) - 1; }
        return s;
      };
      const maxC = Math.max(16, colHeaders.length || 16);
      Object.keys(defaults).forEach((key) => {
        const sel = modal.querySelector(`#map-col-${key}`);
        if (!sel) return;
        const noneLabel = key === 'contractCol' ? '-- Tự nhận theo dòng cha (Chuẩn) --' : '-- Bỏ qua --';
        let opts = `<option value="-1" ${curMap[key] === -1 ? 'selected' : ''}>${noneLabel}</option>`;
        for (let i = 0; i < maxC; i++) {
          const hint = colHeaders[i] ? ` (${colHeaders[i]})` : '';
          opts += `<option value="${i}" ${curMap[key] === i ? 'selected' : ''}>Cột ${colLetter(i)}${hint}</option>`;
        }
        sel.innerHTML = opts;
      });
    };

    const openExcelRowPreviewModal = (targetRowIndex, dnNo) => {
      if (!rawSheetRows || rawSheetRows.length === 0) {
        this.showToast('Chưa có dữ liệu sheet Excel để hiển thị.', 'warning');
        return;
      }
      document.getElementById('dn-excel-row-preview-modal')?.remove();
      const previewModal = document.createElement('div');
      previewModal.id = 'dn-excel-row-preview-modal';
      previewModal.className = 'modal-overlay';
      previewModal.style.zIndex = '10030';

      const maxCols = Math.max(14, ...rawSheetRows.slice(0, 100).map((r) => (r ? r.length : 0)));
      const colLetter = (idx) => {
        let s = '';
        let n = idx;
        while (n >= 0) {
          s = String.fromCharCode((n % 26) + 65) + s;
          n = Math.floor(n / 26) - 1;
        }
        return s;
      };

      let showAllRows = false;
      const renderPreviewBody = () => {
        const startR = showAllRows ? 0 : Math.max(0, targetRowIndex - 20);
        const endR = showAllRows ? rawSheetRows.length : Math.min(rawSheetRows.length, targetRowIndex + 18);
        const dnColIdx = Number.isInteger(activeColMap.dnNo) ? activeColMap.dnNo : 11;
        const dateColIdx = Number.isInteger(activeColMap.dnDate) ? activeColMap.dnDate : 12;

        let theadCols = '<th style="width: 48px; text-align: center; background: var(--bg-card-subtle); position: sticky; left: 0; z-index: 6;">Dòng</th>';
        for (let c = 0; c < maxCols; c++) {
          const isHighlightCol = c === dnColIdx || c === dateColIdx;
          theadCols += `<th style="text-align: center; min-width: ${c === 1 ? '220px' : '85px'}; background: ${isHighlightCol ? '#dbeafe' : 'var(--bg-card-subtle)'}; color: ${isHighlightCol ? '#1d4ed8' : 'var(--text-main)'};">${colLetter(c)}</th>`;
        }

        const bodyRows = [];
        for (let rIdx = startR; rIdx < endR; rIdx++) {
          const rowNum = rIdx + 1;
          const isTarget = rowNum === targetRowIndex;
          const r = rawSheetRows[rIdx] || [];
          let cells = `<td style="text-align: center; font-weight: 700; background: ${isTarget ? '#fef08a' : 'var(--bg-card-subtle)'}; color: ${isTarget ? '#b45309' : 'var(--text-muted)'}; position: sticky; left: 0; z-index: 4;">${rowNum}</td>`;
          for (let c = 0; c < maxCols; c++) {
            let val = r[c];
            if (val === undefined || val === null) val = '';
            let display = String(val);
            let align = 'left';
            if (c === dateColIdx && val !== '') {
              const parsedD = this.parseNkDateCell(val, swapDateSerial);
              if (parsedD) display = this.formatDate(parsedD);
              align = 'center';
            } else if (typeof val === 'number' && Number.isFinite(val)) {
              if (c >= 4 && c <= 9) {
                display = this.formatNumberWithDots(Math.round(val));
                align = 'right';
              } else if (c === dnColIdx) {
                align = 'center';
              }
            } else if (c === dnColIdx) {
              align = 'center';
            }
            const isTargetCell = isTarget && (c === dnColIdx || c === dateColIdx);
            cells += `<td style="text-align: ${align}; white-space: nowrap; max-width: 280px; overflow: hidden; text-overflow: ellipsis; ${isTargetCell ? 'font-weight: 800; color: #b45309; background: #fde047;' : ''}" title="${display.replace(/"/g, '&quot;')}">${display}</td>`;
          }
          bodyRows.push(`<tr id="${isTarget ? 'dn-excel-target-row' : ''}" style="background: ${isTarget ? '#fef9c3' : ''};">${cells}</tr>`);
        }

        previewModal.innerHTML = `
          <div class="modal-container" style="max-width: 1180px; width: 94vw; height: 80vh; display: flex; flex-direction: column; overflow: hidden; background: var(--bg-card); color: var(--text-main); border-radius: 10px;">
            <div class="modal-header" style="padding: 10px 16px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center; background: var(--bg-card-subtle);">
              <div style="display: flex; align-items: center; gap: 10px;">
                <i class="fa-solid fa-file-excel" style="color: #10b981; font-size: 1.1rem;"></i>
                <strong style="font-size: 0.94rem;">Xem trong File Excel — Sheet "${currentSheetName}" • Dòng ${targetRowIndex} (ĐN: ${dnNo || '—'})</strong>
              </div>
              <div style="display: flex; align-items: center; gap: 8px;">
                <button type="button" id="btn-toggle-excel-all-rows" class="button button-outline button-sm" style="font-size: 0.76rem;">
                  ${showAllRows ? `Thu gọn (±20 dòng quanh dòng ${targetRowIndex})` : `Xem toàn bộ sheet (${rawSheetRows.length} dòng)`}
                </button>
                <button type="button" class="button button-outline button-sm btn-close-excel-preview">&times;</button>
              </div>
            </div>
            <div id="dn-excel-preview-scroll" style="flex: 1; min-height: 0; overflow: auto;">
              <table class="data-table" style="width: 100%; font-size: 0.75rem; margin: 0; border-collapse: collapse;">
                <thead style="position: sticky; top: 0; z-index: 5;">
                  <tr>${theadCols}</tr>
                </thead>
                <tbody>${bodyRows.join('')}</tbody>
              </table>
            </div>
          </div>
        `;

        previewModal.querySelectorAll('.btn-close-excel-preview').forEach((b) => b.addEventListener('click', () => previewModal.remove()));
        previewModal.querySelector('#btn-toggle-excel-all-rows')?.addEventListener('click', () => {
          showAllRows = !showAllRows;
          renderPreviewBody();
        });
        setTimeout(() => {
          previewModal.querySelector('#dn-excel-target-row')?.scrollIntoView({ block: 'center', behavior: 'instant' });
        }, 30);
      };

      previewModal.addEventListener('click', (e) => {
        if (e.target === previewModal) previewModal.remove();
      });
      document.body.appendChild(previewModal);
      renderPreviewBody();
    };

    const loadFileWithCurrentOptions = async (fileObj) => {
      if (!fileObj) return;
      lastPickedFile = fileObj;
      modal.querySelector('#dn-import-file-label').textContent = `Đang đọc "${fileObj.name}"...`;
      const res = await this.parseNkThanhToanFile(fileObj, {
        swapDateSerial,
        autoDetectUsDates: !userToggledSwap,
        sheetName: currentSheetName,
        colMap: customColMap,
        startRow: customStartRow,
      });
      parsedItems = res.items;
      parsedContractSummaries = res.contractSummaries || [];
      currentSheetName = res.sheetName;
      availableSheets = res.sheetNames || [currentSheetName];
      colHeaders = res.colHeaders || [];
      rawSheetRows = res.rawRows || [];
      activeColMap = res.usedColMap || {};
      populateMappingUI();
      if (parsedItems.length === 0) {
        const mapPanel = modal.querySelector('#dn-column-mapping-panel');
        if (mapPanel) mapPanel.style.display = 'flex';
      }
      if (res.autoSwapped) {
        swapDateSerial = true;
        const swapChk = modal.querySelector('#chk-dn-swap-date');
        if (swapChk) swapChk.checked = true;
        modal.querySelector('#dn-import-file-label').textContent = `Đã đọc: ${fileObj.name} (Đã tự đảo ngày<=12 theo dữ liệu CPMS)`;
      } else {
        modal.querySelector('#dn-import-file-label').textContent = `Đã đọc: ${fileObj.name} (Sheet: ${currentSheetName})`;
      }
      renderTable();
    };

    modal.querySelector('#btn-download-dn-template')?.addEventListener('click', () => {
      this.downloadDnImportTemplate();
    });

    modal.querySelector('#btn-toggle-dn-col-mapping')?.addEventListener('click', () => {
      const mapPanel = modal.querySelector('#dn-column-mapping-panel');
      if (mapPanel) {
        mapPanel.style.display = mapPanel.style.display === 'none' ? 'flex' : 'none';
      }
    });

    modal.querySelector('#btn-dn-reset-mapping')?.addEventListener('click', async () => {
      customColMap = null;
      customStartRow = null;
      const startInp = modal.querySelector('#map-dn-start-row');
      if (startInp) startInp.value = '';
      populateMappingUI();
      if (lastPickedFile) await loadFileWithCurrentOptions(lastPickedFile);
    });

    modal.querySelector('#btn-dn-apply-mapping')?.addEventListener('click', async () => {
      const sheetSel = modal.querySelector('#map-dn-sheet');
      if (sheetSel && sheetSel.value) currentSheetName = sheetSel.value;
      const startVal = parseInt(modal.querySelector('#map-dn-start-row')?.value || '', 10);
      customStartRow = Number.isInteger(startVal) && startVal >= 1 ? startVal : null;
      customColMap = {
        dnNo: parseInt(modal.querySelector('#map-col-dnNo')?.value ?? '11', 10),
        dnDate: parseInt(modal.querySelector('#map-col-dnDate')?.value ?? '12', 10),
        contractCol: parseInt(modal.querySelector('#map-col-contractCol')?.value ?? '-1', 10),
        content: parseInt(modal.querySelector('#map-col-content')?.value ?? '1', 10),
        actual: parseInt(modal.querySelector('#map-col-actual')?.value ?? '5', 10),
        accepted: parseInt(modal.querySelector('#map-col-accepted')?.value ?? '6', 10),
        request: parseInt(modal.querySelector('#map-col-request')?.value ?? '7', 10),
        paid: parseInt(modal.querySelector('#map-col-paid')?.value ?? '8', 10),
        note: parseInt(modal.querySelector('#map-col-note')?.value ?? '10', 10),
      };
      if (lastPickedFile) await loadFileWithCurrentOptions(lastPickedFile);
    });

    const fileInput = modal.querySelector('#dn-import-file-input');
    modal.querySelector('#btn-pick-dn-file')?.addEventListener('click', () => fileInput?.click());

    const processPickedOrPastedFile = async (f) => {
      if (!f) return;
      userToggledSwap = false;
      swapDateSerial = false;
      const swapChk = modal.querySelector('#chk-dn-swap-date');
      if (swapChk) swapChk.checked = false;
      try {
        await loadFileWithCurrentOptions(f);
      } catch (err) {
        this.showAppAlert?.(`Lỗi đọc dữ liệu giải ngân: ${err.message}`);
      }
    };

    fileInput?.addEventListener('change', async (e) => {
      const f = e.target.files?.[0];
      await processPickedOrPastedFile(f);
    });

    const loadClipboardText = async (tsvText) => {
      const virtualFile = this.buildExcelFileFromClipboardText(tsvText);
      if (!virtualFile) {
        this.showAppAlert?.('Clipboard chưa có dữ liệu bảng Excel hợp lệ. Trong Excel, hãy bôi đen bảng (hoặc bấm Ctrl+A) rồi bấm Ctrl+C trước khi dán.');
        return;
      }
      await processPickedOrPastedFile(virtualFile);
      this.showToast?.('Đã đọc dữ liệu trực tiếp từ Clipboard Excel!', 'success');
    };

    modal.querySelector('#btn-dn-paste-clipboard')?.addEventListener('click', async () => {
      try {
        if (!navigator.clipboard?.readText) {
          this.showAppAlert?.('Trình duyệt không hỗ trợ đọc Clipboard qua nút bấm. Bạn hãy bấm trực tiếp Ctrl + V trên bàn phím để dán dữ liệu từ Excel!');
          return;
        }
        const text = await navigator.clipboard.readText();
        await loadClipboardText(text);
      } catch (err) {
        this.showAppAlert?.('Trình duyệt chưa cấp quyền đọc Clipboard. Bạn hãy bấm trực tiếp tổ hợp phím Ctrl + V trên bàn phím khi đang mở cửa sổ này!');
      }
    });

    const handleModalPaste = async (e) => {
      if (!document.body.contains(modal)) {
        document.removeEventListener('paste', handleModalPaste);
        return;
      }
      const text = e.clipboardData?.getData('text/plain') || '';
      const activeTag = document.activeElement?.tagName || '';
      const isTypingInInput = activeTag === 'INPUT' || activeTag === 'TEXTAREA';
      // Nếu đang gõ vào ô tìm kiếm nhưng dán text không có tab (chỉ dán chữ tìm kiếm) thì giữ nguyên hành vi mặc định
      if (isTypingInInput && !text.includes('\t')) return;
      if (!text.includes('\t') && !text.includes('\n')) return;
      e.preventDefault();
      await loadClipboardText(text);
    };
    document.addEventListener('paste', handleModalPaste);
    modal.querySelectorAll('.btn-close-dn-import').forEach((b) =>
      b.addEventListener('click', () => document.removeEventListener('paste', handleModalPaste))
    );

    const dropZone = modal.querySelector('#dn-import-table-wrap');
    if (dropZone) {
      dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.style.outline = '2px dashed #0284c7';
        dropZone.style.background = 'rgba(2, 132, 199, 0.04)';
      });
      dropZone.addEventListener('dragleave', () => {
        dropZone.style.outline = '';
        dropZone.style.background = '';
      });
      dropZone.addEventListener('drop', async (e) => {
        e.preventDefault();
        dropZone.style.outline = '';
        dropZone.style.background = '';
        const f = e.dataTransfer?.files?.[0];
        if (f) await processPickedOrPastedFile(f);
      });
    }

    modal.querySelector('#chk-dn-swap-date')?.addEventListener('change', async (e) => {
      userToggledSwap = true;
      swapDateSerial = Boolean(e.target.checked);
      if (lastPickedFile) {
        await loadFileWithCurrentOptions(lastPickedFile);
      }
    });

    modal.querySelector('#dn-import-search')?.addEventListener('input', (e) => {
      searchQuery = e.target.value || '';
      renderTable();
    });
    modal.querySelector('#dn-import-from')?.addEventListener('input', (e) => {
      dnFrom = e.target.value || '';
      renderTable();
    });
    modal.querySelector('#dn-import-to')?.addEventListener('input', (e) => {
      dnTo = e.target.value || '';
      renderTable();
    });
    modal.querySelector('#dn-import-filter-mode')?.addEventListener('change', (e) => {
      filterMode = e.target.value || 'actionable';
      renderTable();
    });
    modal.querySelector('#chk-dn-include-old')?.addEventListener('change', (e) => {
      includeUnchanged = Boolean(e.target.checked);
      if (includeUnchanged && filterMode === 'actionable') {
        filterMode = 'all';
        const sel = modal.querySelector('#dn-import-filter-mode');
        if (sel) sel.value = 'all';
      }
      renderTable();
    });

    modal.querySelector('#btn-dn-select-all-visible')?.addEventListener('click', () => {
      getVisibleItems().forEach((it) => { it.selected = true; });
      renderTable();
    });
    modal.querySelector('#btn-dn-unselect-all')?.addEventListener('click', () => {
      parsedItems.forEach((it) => { it.selected = false; });
      renderTable();
    });

    modal.querySelector('#btn-dn-apply-import')?.addEventListener('click', async () => {
      const toApply = parsedItems.filter((it) => it.selected && it.contract_id);
      if (toApply.length === 0) {
        this.showAppAlert?.('Vui lòng chọn ít nhất 1 dòng ĐN đã gán Hợp đồng.');
        return;
      }

      let addedCount = 0;
      let updatedCount = 0;
      for (const it of toApply) {
        const targetC = (this.contracts || []).find((c) => c.id === it.contract_id);
        if (!targetC) continue;
        const existing = it.existingPayId ? (this.payments || []).find((p) => p.id === it.existingPayId) : null;
        const contractPays = this.getRealPayments(targetC.id);
        const nextIdx = existing?.item_index || (contractPays.length + 1);
        const payId = existing?.id || `PAY-${targetC.id}-${Date.now()}-${Math.floor(Math.random() * 1000)}`;

        const payObj = {
          ...(existing || {}),
          id: payId,
          is_header: false,
          project_id: targetC.project_id || this.currentProjectId,
          contract_id: targetC.id,
          parent_id: targetC.parent_id || targetC.id,
          payment_no: String(it.dn_no || '').trim(),
          item_index: nextIdx,
          item_name: String(it.item_name || '').trim(),
          payment_ref: String(it.item_name || '').trim(),
          exchange_rate: it.exchange_rate || existing?.exchange_rate || 1.0,
          payment_date: it.dn_date || existing?.payment_date || '',
          actual_volume: Number(it.actual_volume) || 0,
          accepted_vol: Number(it.accepted_vol) || 0,
          request_amount: Number(it.request_amount) || 0,
          paid_amount: Number(it.paid_amount) || 0,
          remaining: (Number(it.request_amount) || 0) - (Number(it.paid_amount) || 0),
          note: String(it.note || '').trim(),
        };
        await db.put('payments', payObj);
        if (existing) updatedCount += 1;
        else addedCount += 1;
      }

      await this.loadData();
      this.saveDnImportHistoryBatch({
        fileName: lastPickedFile?.name || 'File Excel',
        sheetName: currentSheetName,
        appliedCount: addedCount + updatedCount,
        addedCount,
        updatedCount,
      });
      closeModal();
      this.render();
      this.renderDisbursementsTab();
      await this.syncToLocalFile();
      this.showToast(`Đã cập nhật Tab Giải ngân: ${addedCount} ĐN mới, ${updatedCount} ĐN cập nhật!`, 'success');
    });
  }

  openContractAllocationExportModal() {
    const allContracts = (this.contracts || []).filter((c) => !c.is_cpb && !this.isContractCanceled(c));
    const activeSelectedIds = new Set(
      this.getFilteredOverviewContracts(this.overviewSelectedCompanies)
        .filter((c) => this.overviewSelectedContractIds.has(c.id))
        .map((c) => c.id)
    );
    if (allContracts.length === 0) {
      this.showToast('Chưa có Hợp đồng / Phụ lục nào trong dự án.', 'warning');
      return;
    }

    // Gom toàn bộ đơn vị & HĐ/Phụ lục theo bộ lọc hiện tại
    const byCompany = new Map();
    allContracts.forEach((c) => {
      const compName = (c.group === 'A' ? (c.company_a || c.company_b) : (c.company_b || c.company_a)) || 'Khác';
      const key = String(compName).trim();
      if (!byCompany.has(key)) {
        byCompany.set(key, { company: key, contracts: [] });
      }
      byCompany.get(key).contracts.push(c);
    });

    const companyEntries = Array.from(byCompany.values());
    // Trạng thái đang chọn trong modal (mặc định khớp lựa chọn hiện tại; nếu chưa chọn gì thì không chọn)
    const modalSelectedIds = new Set(activeSelectedIds);
    const visibleCompanies = new Set();
    companyEntries.forEach((entry) => {
      if (entry.contracts.some((c) => modalSelectedIds.has(c.id))) {
        visibleCompanies.add(entry.company);
      }
    });
    if (visibleCompanies.size === 0) {
      companyEntries.forEach((e) => visibleCompanies.add(e.company));
    }

    const computeRowContractValue = (contractsOfCompany) => {
      const chosen = contractsOfCompany.filter((c) => modalSelectedIds.has(c.id));
      const chosenSet = new Set(chosen.map((c) => c.id));
      return chosen.reduce((sum, c) => {
        const rate = Number(c.exchange_rate) || 1.0;
        const baseVal = Math.round((Number(c.contract_val) || 0) * rate);
        const isProv = c.is_provisional_val === true || c.is_provisional_val === 1 || c.is_provisional_val === '1';
        const children = this.getDirectChildren(c.id);
        const hasSelectedChild = children.some((ch) => chosenSet.has(ch.id));
        if ((isProv || baseVal === 0) && !hasSelectedChild) {
          return sum + this.calculateTotals(c).totalSigned;
        }
        if (isProv && hasSelectedChild) return sum;
        return sum + baseVal;
      }, 0);
    };

    const getSingleContractDisplayVal = (c) => {
      const rate = Number(c.exchange_rate) || 1.0;
      const baseVal = Math.round((Number(c.contract_val) || 0) * rate);
      return baseVal > 0 ? baseVal : this.calculateTotals(c).totalSigned;
    };

    document.getElementById('cpms-alloc-export-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'cpms-alloc-export-modal';
    modal.className = 'modal-overlay';
    modal.style.zIndex = '9998';
    const fmtNum = (n) => (Number(n) || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
    const parseNum = (s) => Number(String(s || '').replace(/[^\d\-]/g, '')) || 0;
    const escAttr = (s) => String(s || '').replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');

    modal.innerHTML = `
      <div class="modal-container" style="max-width: 960px; width: 96vw; max-height: 90vh; display: flex; flex-direction: column; padding: 18px;">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
          <h3 style="margin:0; font-size:1.02rem;"><i class="fa-solid fa-table" style="color:#059669; margin-right:6px;"></i>Xuất Giá trị Hợp đồng</h3>
          <button type="button" class="btn-close-cpms-alloc" style="background:none; border:none; font-size:1.35rem; cursor:pointer; color:var(--text-muted);">&times;</button>
        </div>
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; margin-bottom:6px;">
          <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap; flex:1;">
            <input type="text" id="cae-search-company" class="form-control" placeholder="Tìm đơn vị / số HĐ khác để thêm..." style="max-width:230px; padding:5px 9px; font-size:0.8rem;">
            <select id="cae-add-company" class="form-control" style="max-width:270px; padding:5px 8px; font-size:0.8rem;">
              <option value="">+ Thêm đơn vị vào bảng phân bổ...</option>
            </select>
            <button type="button" id="cae-btn-show-all" class="button button-outline button-sm">Hiện tất cả</button>
          </div>
          <div id="cae-summary-info" style="font-size:0.78rem; color:var(--text-muted);"></div>
        </div>
        <div id="cae-search-results" style="display:none; flex-wrap:wrap; gap:5px; margin-bottom:8px; padding:6px 8px; border-radius:6px; background:var(--bg-card-subtle); border:1px dashed var(--border-color);"></div>
        <div style="border:1px solid var(--border-color); border-radius:8px; overflow:auto; flex:1;">
          <table style="width:100%; border-collapse:collapse; font-size:0.8rem;">
            <thead style="position:sticky; top:0; background:var(--bg-card-subtle); z-index:2;">
              <tr>
                <th style="padding:7px 6px; border-bottom:1px solid var(--border-color); width:36px; text-align:center;">
                  <input type="checkbox" id="cae-check-all" style="cursor:pointer;" title="Chọn / bỏ chọn tất cả">
                </th>
                <th style="padding:7px 6px; border-bottom:1px solid var(--border-color); width:40px; text-align:center;">STT</th>
                <th style="padding:7px 8px; border-bottom:1px solid var(--border-color); min-width:190px; text-align:left;">Đơn vị thi công</th>
                <th style="padding:7px 8px; border-bottom:1px solid var(--border-color); text-align:left;">Chọn Hợp đồng / Phụ lục tính Giá trị HĐ</th>
                <th style="padding:7px 10px; border-bottom:1px solid var(--border-color); width:155px; text-align:right;">Giá trị HĐ (VNĐ)</th>
              </tr>
            </thead>
            <tbody id="cae-tbody"></tbody>
          </table>
        </div>
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; margin-top:12px; padding-top:10px; border-top:1px solid var(--border-color);">
          <div style="font-size:0.84rem;">Tổng Giá trị HĐ đã chọn: <strong id="cae-sum-val" style="color:var(--primary);">0 đ</strong></div>
          <div style="display:flex; gap:8px;">
            <button type="button" class="button button-outline button-sm btn-close-cpms-alloc">Hủy</button>
            <button type="button" id="cae-btn-export" class="button button-primary button-sm" style="background:#059669; border-color:#059669;">
              <i class="fa-solid fa-file-excel"></i> Xuất Excel (.xlsx)
            </button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-cpms-alloc').forEach((b) => b.addEventListener('click', close));
    modal.addEventListener('click', (e) => { if (e.target === modal) close(); });

    const totalCostInp = modal.querySelector('#cae-total-cost');
    totalCostInp?.addEventListener('input', () => {
      const d = totalCostInp.value.replace(/[^\d]/g, '');
      totalCostInp.value = d ? fmtNum(d) : '';
    });

    const searchInp = modal.querySelector('#cae-search-company');
    const searchResEl = modal.querySelector('#cae-search-results');
    const addSel = modal.querySelector('#cae-add-company');
    const tbody = modal.querySelector('#cae-tbody');
    const sumValEl = modal.querySelector('#cae-sum-val');
    const infoEl = modal.querySelector('#cae-summary-info');
    const checkAllEl = modal.querySelector('#cae-check-all');
    const normSearch = (s) => (typeof this.removeAccents === 'function' ? this.removeAccents(String(s || '')) : String(s || '').toLowerCase());

    const renderAddControls = () => {
      const q = normSearch(searchInp?.value || '').trim();
      const hiddenEntries = companyEntries.filter((e) => !visibleCompanies.has(e.company));
      const matchedHidden = q
        ? hiddenEntries.filter((e) => {
          if (normSearch(e.company).includes(q)) return true;
          return e.contracts.some((c) => normSearch(c.contract_no || c.id || '').includes(q));
        })
        : hiddenEntries;

      if (addSel) {
        addSel.innerHTML = `<option value="">+ Thêm đơn vị (${matchedHidden.length} đơn vị chưa hiện)...</option>` +
          matchedHidden.map((e) => `<option value="${escAttr(e.company)}">${escAttr(e.company)} (${e.contracts.length} HĐ/PL)</option>`).join('');
      }
      if (searchResEl) {
        if (q && matchedHidden.length > 0) {
          searchResEl.style.display = 'flex';
          searchResEl.innerHTML = '<span style="font-size:0.74rem; color:var(--text-muted); align-self:center;">Bấm để thêm nhanh:</span>' +
            matchedHidden.slice(0, 12).map((e) => `<button type="button" class="button button-outline button-sm cae-quick-add" data-company="${escAttr(e.company)}" style="padding:2px 8px; font-size:0.74rem; color:#059669; border-color:#6ee7b7;"><i class="fa-solid fa-plus"></i> ${escAttr(e.company)} (${e.contracts.length})</button>`).join('');
        } else if (q && matchedHidden.length === 0) {
          searchResEl.style.display = 'flex';
          searchResEl.innerHTML = '<span style="font-size:0.74rem; color:var(--text-muted);">Không tìm thấy đơn vị nào khác khớp từ khóa (hoặc đã có trong bảng).</span>';
        } else {
          searchResEl.style.display = 'none';
          searchResEl.innerHTML = '';
        }
      }
    };

    const renderTable = () => {
      const shownEntries = companyEntries.filter((e) => visibleCompanies.has(e.company));
      renderAddControls();

      let grandTotal = 0;
      let activeCompCount = 0;
      let activeContractCount = 0;
      let allShownChecked = shownEntries.length > 0;

      tbody.innerHTML = shownEntries.map((entry, idx) => {
        const chosenCount = entry.contracts.filter((c) => modalSelectedIds.has(c.id)).length;
        const compChecked = chosenCount > 0 && chosenCount === entry.contracts.length;
        const compIndet = chosenCount > 0 && chosenCount < entry.contracts.length;
        if (!compChecked) allShownChecked = false;
        const rowVal = computeRowContractValue(entry.contracts);
        if (chosenCount > 0) {
          grandTotal += rowVal;
          activeCompCount += 1;
          activeContractCount += chosenCount;
        }
        return `
          <tr style="border-bottom:1px solid var(--border-color); ${chosenCount === 0 ? 'opacity:0.55;' : ''}">
            <td style="padding:6px; text-align:center;">
              <input type="checkbox" class="cae-comp-chk" data-company="${escAttr(entry.company)}" ${compChecked ? 'checked' : ''} data-indet="${compIndet ? '1' : '0'}" style="cursor:pointer;">
            </td>
            <td style="padding:6px; text-align:center; font-weight:700;">${idx + 1}</td>
            <td style="padding:6px 8px; font-weight:700; color:var(--text-main);">
              <div style="display:flex; align-items:center; justify-content:space-between; gap:6px;">
                <span>${escAttr(entry.company)}</span>
                <button type="button" class="cae-remove-comp" data-company="${escAttr(entry.company)}" title="Bỏ đơn vị này khỏi danh sách" style="background:none; border:none; color:var(--text-muted); cursor:pointer; font-size:0.9rem; padding:0 2px;">&times;</button>
              </div>
            </td>
            <td style="padding:6px 8px;">
              <div style="display:flex; flex-wrap:wrap; gap:5px;">
                ${entry.contracts.map((c) => {
                  const isChk = modalSelectedIds.has(c.id);
                  const singleVal = getSingleContractDisplayVal(c);
                  return `
                    <label style="display:inline-flex; align-items:center; gap:4px; padding:2px 6px; border-radius:5px; border:1px solid ${isChk ? 'var(--primary)' : 'var(--border-color)'}; background:${isChk ? 'rgba(59,130,246,0.08)' : 'var(--bg-card-subtle)'}; cursor:pointer; font-size:0.74rem;" title="${escAttr(c.scope_of_work || '')} (${fmtNum(singleVal)} đ)">
                      <input type="checkbox" class="cae-ct-chk" data-id="${escAttr(c.id)}" ${isChk ? 'checked' : ''} style="cursor:pointer;">
                      <span>${c.parent_id ? 'PL: ' : ''}${escAttr(c.contract_no || c.id)}</span>
                      <span style="color:var(--text-muted);">(${fmtNum(singleVal)})</span>
                    </label>
                  `;
                }).join('')}
              </div>
            </td>
            <td style="padding:6px 10px; text-align:right; font-weight:700; color:${chosenCount > 0 ? 'var(--primary)' : 'var(--text-muted)'}; white-space:nowrap;">
              ${fmtNum(rowVal)}
            </td>
          </tr>
        `;
      }).join('');

      tbody.querySelectorAll('.cae-comp-chk').forEach((chk) => {
        chk.indeterminate = chk.getAttribute('data-indet') === '1';
      });
      if (checkAllEl) {
        checkAllEl.checked = allShownChecked;
        checkAllEl.indeterminate = !allShownChecked && activeCompCount > 0;
      }
      if (sumValEl) sumValEl.textContent = `${fmtNum(grandTotal)} đ`;
      if (infoEl) infoEl.innerHTML = `Đang chọn <strong>${activeCompCount}</strong> đơn vị • <strong>${activeContractCount}</strong> HĐ/Phụ lục`;
    };

    renderTable();

    searchInp?.addEventListener('input', renderAddControls);

    searchResEl?.addEventListener('click', (e) => {
      const btn = e.target.closest('.cae-quick-add');
      if (!btn) return;
      const comp = btn.getAttribute('data-company');
      if (!comp) return;
      visibleCompanies.add(comp);
      const entry = companyEntries.find((x) => x.company === comp);
      if (entry) entry.contracts.forEach((c) => modalSelectedIds.add(c.id));
      if (searchInp) searchInp.value = '';
      renderTable();
    });

    addSel?.addEventListener('change', () => {
      const comp = addSel.value;
      if (!comp) return;
      visibleCompanies.add(comp);
      const entry = companyEntries.find((e) => e.company === comp);
      if (entry) entry.contracts.forEach((c) => modalSelectedIds.add(c.id));
      renderTable();
    });

    modal.querySelector('#cae-btn-show-all')?.addEventListener('click', () => {
      companyEntries.forEach((e) => visibleCompanies.add(e.company));
      renderTable();
    });

    checkAllEl?.addEventListener('change', () => {
      const shown = companyEntries.filter((e) => visibleCompanies.has(e.company));
      shown.forEach((entry) => {
        entry.contracts.forEach((c) => {
          if (checkAllEl.checked) modalSelectedIds.add(c.id);
          else modalSelectedIds.delete(c.id);
        });
      });
      renderTable();
    });

    tbody?.addEventListener('change', (e) => {
      const compChk = e.target.closest('.cae-comp-chk');
      if (compChk) {
        const comp = compChk.getAttribute('data-company');
        const entry = companyEntries.find((x) => x.company === comp);
        if (entry) {
          entry.contracts.forEach((c) => {
            if (compChk.checked) modalSelectedIds.add(c.id);
            else modalSelectedIds.delete(c.id);
          });
        }
        renderTable();
        return;
      }
      const ctChk = e.target.closest('.cae-ct-chk');
      if (ctChk) {
        const cid = ctChk.getAttribute('data-id');
        if (ctChk.checked) modalSelectedIds.add(cid);
        else modalSelectedIds.delete(cid);
        renderTable();
      }
    });

    tbody?.addEventListener('click', (e) => {
      const rmBtn = e.target.closest('.cae-remove-comp');
      if (!rmBtn) return;
      const comp = rmBtn.getAttribute('data-company');
      visibleCompanies.delete(comp);
      const entry = companyEntries.find((x) => x.company === comp);
      if (entry) entry.contracts.forEach((c) => modalSelectedIds.delete(c.id));
      renderTable();
    });

    modal.querySelector('#cae-btn-export')?.addEventListener('click', async () => {
      const exportItems = companyEntries
        .filter((entry) => visibleCompanies.has(entry.company) && entry.contracts.some((c) => modalSelectedIds.has(c.id)))
        .map((entry) => {
          const chosenCts = entry.contracts.filter((c) => modalSelectedIds.has(c.id));
          const grp = chosenCts[0]?.group || 'B';
          let code = '';
          for (const ct of chosenCts) {
            const raw = grp === 'A' ? ct.code_a : (ct.code_b || ct.company_code);
            if (raw && String(raw).trim()) { code = String(raw).trim().toUpperCase(); break; }
          }
          if (!code) code = this.getCompanyCodeByName(entry.company, grp) || '';
          const noteLines = chosenCts.map((ct) => {
            const label = `${ct.parent_id ? 'PL: ' : ''}${ct.contract_no || ct.id}`;
            const val = getSingleContractDisplayVal(ct);
            return `${label}: ${fmtNum(val)}`;
          });
          return {
            company: entry.company,
            companyCode: code,
            contractVal: computeRowContractValue(entry.contracts),
            months: '',
            workers: '',
            note: noteLines.join('\n'),
          };
        });
      if (exportItems.length === 0) {
        this.showToast('Vui lòng chọn ít nhất 1 đơn vị và Hợp đồng / Phụ lục.', 'warning');
        return;
      }
      await this.exportContractAllocationExcel({ title: 'BẢNG PHÂN BỔ CHI PHÍ TIỆN ÍCH', totalCost: 0, creator: '', items: exportItems });
      close();
    });
  }

  async exportContractAllocationExcel({ title, totalCost = 0, creator = '', items = [] }) {
    if (!window.ExcelJS) {
      this.showToast('Thư viện ExcelJS chưa sẵn sàng.', 'error');
      return;
    }
    const wb = new window.ExcelJS.Workbook();
    const ws = wb.addWorksheet('Phân bổ tiện ích');
    const baseFont = { name: 'Times New Roman', size: 10 };
    const thinSide = { style: 'thin', color: { argb: 'FF000000' } };
    const dottedSide = { style: 'dotted', color: { argb: 'FF475569' } };
    const headerBorder = { top: thinSide, left: thinSide, bottom: thinSide, right: thinSide };
    const dataBorder = { top: dottedSide, left: thinSide, bottom: dottedSide, right: thinSide };

    ws.getRow(1).height = 10;
    ws.mergeCells('A2:M2');
    ws.getRow(2).height = 24;
    const cTitle = ws.getCell('A2');
    cTitle.value = title;
    cTitle.font = { name: 'Times New Roman', size: 13, bold: true };
    cTitle.alignment = { horizontal: 'center', vertical: 'middle' };

    ws.getRow(3).height = 8;

    // Header 2 tầng (rows 4-5)
    ws.getRow(4).height = 22;
    ws.getRow(5).height = 34;
    ws.mergeCells('A4:A5');
    ws.mergeCells('B4:B5');
    ws.mergeCells('C4:C5');
    ws.mergeCells('D4:E4');
    ws.mergeCells('F4:H4');
    ws.mergeCells('I4:J4');
    ws.mergeCells('K4:K5');
    ws.mergeCells('L4:L5');
    ws.mergeCells('M4:M5');

    ws.getCell('A4').value = 'STT';
    ws.getCell('B4').value = 'Đơn vị thi công';
    ws.getCell('C4').value = 'Mã công ty';
    ws.getCell('D4').value = 'Theo tỷ lệ Hợp đồng';
    ws.getCell('D5').value = 'Giá trị HĐ';
    ws.getCell('E5').value = 'Tỷ lệ';
    ws.getCell('F4').value = 'Theo tỷ lệ thời gian sử dụng';
    ws.getCell('F5').value = 'TG thi công dự kiến của các đv (tháng)';
    ws.getCell('G5').value = 'Hệ số theo tháng';
    ws.getCell('H5').value = 'Tỷ lệ';
    ws.getCell('I4').value = 'Số lượng công nhân';
    ws.getCell('I5').value = 'Số lượng';
    ws.getCell('J5').value = 'Tỷ lệ';
    ws.getCell('K4').value = 'Tỷ lệ phân bổ trung bình';
    ws.getCell('L4').value = 'Thành tiền';
    ws.getCell('M4').value = 'Ghi chú';

    for (let r = 4; r <= 5; r++) {
      for (let c = 1; c <= 13; c++) {
        const cell = ws.getCell(r, c);
        cell.font = { ...baseFont, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.border = headerBorder;
      }
    }

    const startRow = 6;
    const endRow = startRow + items.length - 1;
    const totRow = endRow + 1;

    items.forEach((it, idx) => {
      const r = startRow + idx;
      const lineCount = it.note ? String(it.note).split(/\r?\n/).length : 1;
      ws.getRow(r).height = Math.max(20, lineCount * 14 + 6);
      const mVal = it.months !== '' && !Number.isNaN(Number(it.months)) ? Number(it.months) : null;
      const wVal = it.workers !== '' && !Number.isNaN(Number(it.workers)) ? Number(it.workers) : null;

      ws.getCell(r, 1).value = idx + 1;
      ws.getCell(r, 2).value = it.company;
      ws.getCell(r, 3).value = it.companyCode || '';
      ws.getCell(r, 4).value = it.contractVal || 0;
      ws.getCell(r, 5).value = { formula: `IF($D$${totRow}>0,D${r}/$D$${totRow},0)` };
      ws.getCell(r, 6).value = mVal;
      ws.getCell(r, 7).value = { formula: `IF(F${r}="","",IF($F$${totRow}>0,F${r}/$F$${totRow},0))` };
      ws.getCell(r, 8).value = { formula: `IF(G${r}="","",IF($G$${totRow}>0,G${r}/$G$${totRow},0))` };
      ws.getCell(r, 9).value = wVal;
      ws.getCell(r, 10).value = { formula: `IF(I${r}="","",IF($I$${totRow}>0,I${r}/$I$${totRow},0))` };
      ws.getCell(r, 11).value = { formula: `(E${r}+N(H${r})+N(J${r}))/(1+COUNT(H${r})+COUNT(J${r}))` };
      ws.getCell(r, 12).value = { formula: `K${r}*$L$${totRow}` };
      ws.getCell(r, 13).value = it.note || '';

      for (let c = 1; c <= 13; c++) {
        const cell = ws.getCell(r, c);
        cell.font = c === 12 ? { ...baseFont, bold: true } : baseFont;
        cell.border = dataBorder;
        if (c === 2 || c === 13) {
          cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
        } else if (c === 4 || c === 12) {
          cell.alignment = { horizontal: 'right', vertical: 'middle' };
          cell.numFmt = '#,##0';
        } else {
          cell.alignment = { horizontal: 'center', vertical: 'middle' };
        }
        if (c === 5 || c === 7 || c === 8 || c === 10 || c === 11) {
          cell.numFmt = '0.000';
        }
      }
    });

    // Dòng Tổng cộng
    ws.getRow(totRow).height = 22;
    ws.getCell(totRow, 2).value = 'Tổng cộng';
    ws.getCell(totRow, 4).value = { formula: `SUM(D${startRow}:D${endRow})` };
    ws.getCell(totRow, 5).value = { formula: `SUM(E${startRow}:E${endRow})` };
    ws.getCell(totRow, 6).value = { formula: `MAX(F${startRow}:F${endRow})` };
    ws.getCell(totRow, 7).value = { formula: `SUM(G${startRow}:G${endRow})` };
    ws.getCell(totRow, 8).value = { formula: `SUM(H${startRow}:H${endRow})` };
    ws.getCell(totRow, 9).value = { formula: `SUM(I${startRow}:I${endRow})` };
    ws.getCell(totRow, 10).value = { formula: `SUM(J${startRow}:J${endRow})` };
    ws.getCell(totRow, 11).value = { formula: `SUM(K${startRow}:K${endRow})` };
    ws.getCell(totRow, 12).value = totalCost > 0 ? totalCost : { formula: `SUM(L${startRow}:L${endRow})` };

    for (let c = 1; c <= 13; c++) {
      const cell = ws.getCell(totRow, c);
      cell.font = { ...baseFont, bold: true };
      cell.border = headerBorder;
      if (c === 4 || c === 12) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
        cell.numFmt = '#,##0';
      } else if (c === 5 || c === 7 || c === 8 || c === 10 || c === 11) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        cell.numFmt = '0.000';
      } else {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      }
    }

    // Phần ký cuối bảng
    if (creator) {
      const sigRow = totRow + 2;
      ws.mergeCells(`I${sigRow}:K${sigRow}`);
      ws.getCell(`I${sigRow}`).value = 'Người lập';
      ws.getCell(`I${sigRow}`).font = { ...baseFont, bold: true };
      ws.getCell(`I${sigRow}`).alignment = { horizontal: 'center', vertical: 'middle' };

      const nameRow = sigRow + 5;
      ws.mergeCells(`I${nameRow}:K${nameRow}`);
      ws.getCell(`I${nameRow}`).value = creator;
      ws.getCell(`I${nameRow}`).font = { ...baseFont, bold: true };
      ws.getCell(`I${nameRow}`).alignment = { horizontal: 'center', vertical: 'middle' };
    }

    const widths = [5, 36, 12, 17, 9, 16, 12, 9, 11, 9, 14, 16, 46];
    widths.forEach((w, idx) => { ws.getColumn(idx + 1).width = w; });

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Bang_Phan_Bo_Chi_Phi_HD_${new Date().toISOString().slice(0, 10)}.xlsx`;
    a.click();
    URL.revokeObjectURL(url);
    this.showToast(`Đã xuất Bảng phân bổ chi phí cho ${items.length} đơn vị!`, 'success');
  }
}

if (!window.__MAIO_CONTRACTS_MANAGER__) {
  window.__MAIO_CONTRACTS_MANAGER__ = new ContractsManager();
}
export const contractsManager = window.__MAIO_CONTRACTS_MANAGER__;
