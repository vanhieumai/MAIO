/**
 * MAIO Application Entry Point
 * Quản lý khởi tạo IndexedDB, nạp dữ liệu hạt giống CHC1, điều hướng phân hệ và kết nối đồng bộ.
 */

import { gdrive } from './core/gdrive.js?v=7.1';
import { db } from './core/db.js?v=5.4';
import { maioOpen } from './core/maio-open.js?v=1.1';
import { contractsManager } from './modules/cpms/contracts.js?v=34.4';
import { renderQsWorkLogTab } from './modules/cpms/qs-log.js?v=3.8';
import { financeManager } from './modules/finance/finance.js?v=8.4';
import { officeManager } from './modules/office/office.js?v=11.7';
import { qaqcManager } from './modules/qaqc/qaqc.js?v=8.8';
import { libraryManager } from './modules/qaqc/library.js?v=7.3';

window.officeManager = officeManager;

class App {
  constructor() {
    this.currentView = 'cpms';
    this.currentCpmsTab = 'overview';
    this.localDirectoryHandle = null;
    if (typeof window.showToast !== 'function') {
      window.showToast = (msg, type = 'info') => contractsManager.showToast(msg, type);
    }
  }

  async init() {
    console.log('Khởi động MAIO Application...');

    // 0. Khởi tạo Giao diện Sáng / Tối
    this.initTheme();
    this.initTopControlsToggle();
    this.initGlobalTodoPanel();

    // 1. Thiết lập điều hướng (Navigation)
    this.bindNavigation();

    // 2. Thiết lập dịch vụ Google Drive & Cổng Đăng nhập Auth Gate
    this.setupGoogleDrive();

    // 3. Thiết lập chọn thư mục máy tính (Local Folder)
    this.setupLocalDirectoryPicker();

    // 4. Cập nhật cấu hình lên màn hình Settings
    this.renderSettingsInfo();
  }

  /**
   * Khởi tạo & chuyển đổi giao diện Sáng / Tối (Light / Dark Mode)
   */
  toggleTheme() {
    const current = document.documentElement.getAttribute('data-theme') === 'dark' ? 'dark' : 'light';
    const next = current === 'dark' ? 'light' : 'dark';
    this.applyTheme(next);
    try {
      localStorage.setItem('maio_theme', next);
    } catch (_) {}
    this.scheduleSystemSettingsSync();
  }

  initTheme() {
    let saved = 'light';
    try {
      saved = localStorage.getItem('maio_theme') || 'light';
    } catch (_) {}
    this.applyTheme(saved);

    const handleToggle = () => this.toggleTheme();
    document.getElementById('btn-theme-toggle')?.addEventListener('click', handleToggle);
    document.querySelectorAll('.js-theme-toggle').forEach((btn) => {
      btn.addEventListener('click', handleToggle);
    });
  }

  applyTheme(theme) {
    const isDark = theme === 'dark';
    if (isDark) {
      document.documentElement.setAttribute('data-theme', 'dark');
    } else {
      document.documentElement.removeAttribute('data-theme');
    }

    const icon = document.getElementById('theme-toggle-icon');
    const label = document.getElementById('theme-toggle-label');
    if (icon) icon.className = isDark ? 'fa-solid fa-sun' : 'fa-solid fa-moon';
    if (label) label.textContent = isDark ? 'Sáng' : 'Tối';

    document.querySelectorAll('.js-theme-toggle-icon').forEach((el) => {
      el.className = `${isDark ? 'fa-solid fa-sun' : 'fa-solid fa-moon'} js-theme-toggle-icon`;
    });
    document.querySelectorAll('.js-theme-toggle-label').forEach((el) => {
      el.textContent = isDark ? 'Sáng' : 'Tối';
    });
  }

  /**
   * Ẩn / Hiện các khu vực thanh dự án, bảng tổng hợp và bộ lọc trên cùng
   */
  initTopControlsToggle() {
    let saved = false;
    try {
      saved = localStorage.getItem('maio_compact_header') === '1';
    } catch (_) {}
    this.applyTopControlsCompact(saved);

    document.getElementById('btn-toggle-top-controls')?.addEventListener('click', () => {
      const isCompact = document.documentElement.getAttribute('data-compact-header') === 'true';
      const next = !isCompact;
      this.applyTopControlsCompact(next);
      try {
        localStorage.setItem('maio_compact_header', next ? '1' : '0');
      } catch (_) {}
      this.scheduleSystemSettingsSync();
    });
  }

  applyTopControlsCompact(isCompact) {
    if (isCompact) {
      document.documentElement.setAttribute('data-compact-header', 'true');
    } else {
      document.documentElement.removeAttribute('data-compact-header');
    }

    const btn = document.getElementById('btn-toggle-top-controls');
    const icon = document.getElementById('top-controls-toggle-icon');
    const label = document.getElementById('top-controls-toggle-label');
    if (btn) btn.classList.toggle('is-compact', isCompact);
    if (icon) icon.className = isCompact ? 'fa-solid fa-eye' : 'fa-solid fa-eye-slash';
    if (label) label.textContent = isCompact ? 'Hiện' : 'Ẩn';
  }

  getSystemSettingsStorageKey(email) {
    const safe = String(email || 'default').toLowerCase().replace(/[^a-z0-9]/g, '_');
    return `maio_app_settings_${safe}`;
  }

  getCurrentSystemSettings() {
    const theme = document.documentElement.getAttribute('data-theme') === 'dark' ? 'dark' : 'light';
    const compactHeader = document.documentElement.getAttribute('data-compact-header') === 'true';
    const maioOpenMode = localStorage.getItem('maio_open_mode') || '';
    return {
      schema: 'maio_app_settings_v1',
      updatedAt: new Date().toISOString(),
      theme,
      compactHeader,
      maioOpenMode,
    };
  }

  applySystemSettings(settings) {
    if (!settings || typeof settings !== 'object') return;
    if (settings.theme === 'dark' || settings.theme === 'light') {
      this.applyTheme(settings.theme);
      try { localStorage.setItem('maio_theme', settings.theme); } catch (_) {}
    }
    if (typeof settings.compactHeader === 'boolean') {
      this.applyTopControlsCompact(settings.compactHeader);
      try { localStorage.setItem('maio_compact_header', settings.compactHeader ? '1' : '0'); } catch (_) {}
    }
    if (settings.maioOpenMode) {
      try { localStorage.setItem('maio_open_mode', settings.maioOpenMode); } catch (_) {}
    }
  }

  applyCachedSystemSettings(email) {
    if (!email) return;
    try {
      const cachedRaw = localStorage.getItem(this.getSystemSettingsStorageKey(email));
      if (cachedRaw) this.applySystemSettings(JSON.parse(cachedRaw));
    } catch (_) {}
  }

  async syncSystemSettingsFromDrive(email) {
    if (!email || !gdrive.isSignedIn() || gdrive.currentUser?.isOffline) return;
    const localKey = this.getSystemSettingsStorageKey(email);
    this.applyCachedSystemSettings(email);

    try {
      const sysFolderId = await gdrive.ensureFolderPath(['00_HeThong']);
      const files = await gdrive.listProjectFiles(sysFolderId);
      const setFile = (files || []).find((f) => f.name === 'app_settings.json');
      if (setFile) {
        const remoteSettings = await gdrive.readJsonFile(setFile.id);
        if (remoteSettings && typeof remoteSettings === 'object') {
          localStorage.setItem(localKey, JSON.stringify(remoteSettings));
          this.applySystemSettings(remoteSettings);
        }
      } else {
        const current = this.getCurrentSystemSettings();
        localStorage.setItem(localKey, JSON.stringify(current));
        await gdrive.saveJsonFile('app_settings.json', current, sysFolderId);
      }
    } catch (err) {
      console.warn('Không thể đồng bộ cài đặt hệ thống từ Drive:', err);
    }
  }

  scheduleSystemSettingsSync() {
    const email = gdrive.currentUser?.email;
    if (!email || gdrive.currentUser?.isOffline || !gdrive.isSignedIn()) return;
    const localKey = this.getSystemSettingsStorageKey(email);
    const current = this.getCurrentSystemSettings();
    try {
      localStorage.setItem(localKey, JSON.stringify(current));
    } catch (_) {}

    if (this._sysSettingsSyncTimer) clearTimeout(this._sysSettingsSyncTimer);
    this._sysSettingsSyncTimer = setTimeout(async () => {
      this._sysSettingsSyncTimer = null;
      try {
        const sysFolderId = await gdrive.ensureFolderPath(['00_HeThong']);
        await gdrive.saveJsonFile('app_settings.json', this.getCurrentSystemSettings(), sysFolderId);
      } catch (err) {
        console.warn('Lưu cài đặt hệ thống lên Drive thất bại:', err);
      }
    }, 1200);
  }

  async handleUserAuthChange(user) {
    const authGate = document.getElementById('auth-gate');
    const mainContent = document.querySelector('.main-content');
    const headerNav = document.querySelector('.header-nav');

    if (user && user.email && !user.isOffline) {
      console.log('Đã đăng nhập người dùng Google Drive:', user.email);
      authGate?.classList.add('hidden');
      if (mainContent) mainContent.style.display = '';
      if (headerNav) headerNav.style.pointerEvents = '';

      // Lưu lại dự án & file handle đang mở ở phiên trước để không bị mất khi chuyển sang Google Drive
      const prevProjectId = contractsManager?.currentProjectId || null;
      const prevFileHandle = contractsManager?.activeFileHandle || null;

      // 1. Áp dụng ngay cài đặt hệ thống từ cache local (0ms)
      this.applyCachedSystemSettings(user.email);

      // 2. Chuyển đổi IndexedDB sang cơ sở dữ liệu riêng của tài khoản này
      await db.switchUser(user.email);

      // Hợp nhất dữ liệu cục bộ (nếu có từ trước khi bắt buộc đăng nhập) sang tài khoản Google khi DB tài khoản chưa có
      await db.copyLocalDataIfEmpty(user.email, prevProjectId);

      // 3. Nạp ngay dữ liệu từ Local để hiển thị giao diện tức thì (không bắt chờ mạng Drive)
      try {
        await contractsManager.init();
        if (prevFileHandle) {
          contractsManager.activeFileHandle = prevFileHandle;
        }
        if (prevProjectId && (contractsManager.projects || []).some((p) => p.id === prevProjectId)) {
          contractsManager.currentProjectId = prevProjectId;
          await contractsManager.loadData();
          contractsManager.render();
        }
      } catch (e) {
        console.warn('Lỗi khởi tạo CPMS Manager:', e);
      }

      // Cập nhật số liệu Dashboard & UI ngay lập tức từ dữ liệu local
      await this.updateDashboardStats();
      this.updateGoogleDriveUI(user);
      this.updateProjectSourceBadge();
      this.updateProfileView(user);

      // 4. Chạy đồng bộ Google Drive (Cài đặt, Dự án CPMS, Tài chính) SONG SONG ở nền
      Promise.allSettled([
        this.syncSystemSettingsFromDrive(user.email),
        (async () => {
          const onlineList = await this.refreshOnlineDriveProjects(true);
          contractsManager.updateProjectSelectorUI();
          if (onlineList.length > 0 && !this.pendingSyncAction) {
            const curId = contractsManager.currentProjectId || contractsManager.projects?.[0]?.id || '';
            const curPrjObj = (contractsManager.projects || []).find((p) => p.id === curId);
            const curCode = String(curPrjObj?.code || '').trim().toUpperCase();
            const matchedOnline = onlineList.find((item) =>
              item.projectId === curId ||
              (curPrjObj?.linked_online_file_id && (item.fileId === curPrjObj.linked_online_file_id || item.cpmsFileId === curPrjObj.linked_online_file_id)) ||
              (curCode && String(item.projectCode || '').trim().toUpperCase() === curCode)
            );
            if (!contractsManager.projects || contractsManager.projects.length === 0 || !matchedOnline) {
              await this.openOnlineDriveProject(onlineList[0].cpmsFileId || onlineList[0].fileId, onlineList[0].projectId);
            } else {
              await this.checkDriveProjectUpdates(curId, {
                force: true,
                allowPopupRefresh: true,
                forcePull: true,
              });
            }
          }
        })(),
        financeManager.syncOnSignIn(user),
        officeManager.init(),
        qaqcManager.init(),
      ]).catch((err) => {
        console.warn('Lỗi đồng bộ nền từ Drive:', err);
      });

      // Nếu có hành động đồng bộ đang chờ sau khi đăng nhập Google Drive thành công
      if (this.pendingSyncAction === 'to-drive') {
        this.pendingSyncAction = null;
        setTimeout(() => this.handleSyncToDrive(), 600);
      } else if (this.pendingSyncAction === 'from-drive') {
        this.pendingSyncAction = null;
        setTimeout(() => this.handleSyncFromDrive(), 600);
      }
    } else {
      console.log('Chưa đăng nhập Google Drive - Hiển thị Auth Gate');
      authGate?.classList.remove('hidden');
      if (mainContent) mainContent.style.display = 'none';
      if (headerNav) headerNav.style.pointerEvents = 'none';

      // Đóng database
      db.close();

      // Cập nhật giao diện Header & Cloud về trạng thái chưa đăng nhập
      this.updateGoogleDriveUI(null);
      this.resetDashboardStats();
    }
  }

  resetDashboardStats() {
    const el = (id) => document.getElementById(id);
    if (el('top-project-name')) el('top-project-name').textContent = 'Chưa có dự án nào';
    if (el('top-project-location')) el('top-project-location').textContent = '—';
    if (el('active-project-name')) el('active-project-name').textContent = 'Chưa có dự án nào';
    if (el('stat-group-a-count')) el('stat-group-a-count').textContent = '0 Hợp đồng';
    if (el('stat-group-a-val')) el('stat-group-a-val').textContent = '0 ₫';
    if (el('stat-group-a-paid')) el('stat-group-a-paid').textContent = '0 ₫';
    if (el('stat-group-a-rate')) el('stat-group-a-rate').textContent = 'Đạt 0%';
    if (el('stat-group-a-ipc')) el('stat-group-a-ipc').textContent = '0 đợt';
    if (el('stat-group-b-count')) el('stat-group-b-count').textContent = '0 Hợp đồng';
    if (el('stat-group-b-val')) el('stat-group-b-val').textContent = '0 ₫';
    if (el('stat-group-b-paid')) el('stat-group-b-paid').textContent = '0 ₫';
    if (el('stat-group-b-rate')) el('stat-group-b-rate').textContent = 'Đạt 0%';
    if (el('stat-group-b-ipc')) el('stat-group-b-ipc').textContent = '0 đợt';
    if (el('stat-cash-in')) el('stat-cash-in').textContent = '0 ₫';
    if (el('stat-cash-out')) el('stat-cash-out').textContent = '0 ₫';
    if (el('stat-cash-balance')) el('stat-cash-balance').textContent = '0 ₫';
  }

  async updateDashboardStats() {
    if (!contractsManager) return;
    await contractsManager.loadData();

    // Kiểm tra tính sẵn sàng của dự án và cập nhật Empty State UI (giữ nguyên tab hiện tại)
    contractsManager.updateEmptyStateUI(this.currentCpmsTab || 'overview');
    if (!contractsManager.isProjectReady()) {
      return;
    }

    const curPrjId = contractsManager.currentProjectId;
    const curPrj = contractsManager.projects.find((p) => p.id === curPrjId);

    // Cập nhật tên và địa điểm dự án hiện tại trên Banner và Dashboard
    const activePrjName = document.getElementById('active-project-name');
    const topProjName = document.getElementById('top-project-name');
    const topProjLoc = document.getElementById('top-project-location');

    if (curPrj) {
      if (activePrjName) activePrjName.textContent = curPrj.name || curPrj.id;
      if (topProjName) topProjName.textContent = curPrj.name || curPrj.id;
      if (topProjLoc) topProjLoc.textContent = curPrj.location ? String(curPrj.location).trim() : '—';
    } else {
      if (activePrjName) activePrjName.textContent = 'Chưa có dự án nào';
      if (topProjName) topProjName.textContent = 'Chưa có dự án nào';
      if (topProjLoc) topProjLoc.textContent = '—';
    }

    const contracts = contractsManager.contracts;
    const realPayments = contractsManager.payments.filter((p) => !p.is_header);
    const docs = contractsManager.documents;

    // 1. Nhóm A (Chủ đầu tư / Tổng thầu - loại trừ hợp đồng Cancel)
    const mainA = contracts.filter((c) => !c.parent_id && c.group === 'A' && !contractsManager.isContractCanceled(c));
    const appA = contracts.filter((c) => c.parent_id && c.group === 'A' && !contractsManager.isContractOrAncestorCanceled(c));
    let totalSignedA = 0;
    let totalPaidA = 0;
    mainA.forEach((c) => {
      const st = contractsManager.calculateTotals(c);
      totalSignedA += st.totalSigned;
      totalPaidA += st.totalPaid;
    });

    const familyAIds = new Set();
    contracts
      .filter((c) => c.group === 'A' && !contractsManager.isContractOrAncestorCanceled(c))
      .forEach((c) => familyAIds.add(c.id));
    const paymentsA = realPayments.filter((p) => familyAIds.has(p.contract_id));

    // 2. Nhóm B (Nhà thầu phụ / Nhà cung cấp - loại trừ hợp đồng Cancel)
    const mainB = contracts.filter((c) => !c.parent_id && c.group === 'B' && !contractsManager.isContractCanceled(c));
    const appB = contracts.filter((c) => c.parent_id && c.group === 'B' && !contractsManager.isContractOrAncestorCanceled(c));
    let totalSignedB = 0;
    let totalPaidB = 0;
    mainB.forEach((c) => {
      const st = contractsManager.calculateTotals(c);
      totalSignedB += st.totalSigned;
      totalPaidB += st.totalPaid;
    });

    const familyBIds = new Set();
    contracts
      .filter((c) => c.group === 'B' && !contractsManager.isContractOrAncestorCanceled(c))
      .forEach((c) => familyBIds.add(c.id));
    const paymentsB = realPayments.filter((p) => familyBIds.has(p.contract_id));

    // 3. Gán lên giao diện Dashboard
    const el = (id) => document.getElementById(id);

    if (el('stat-group-a-count')) {
      el('stat-group-a-count').textContent = `${mainA.length} Hợp đồng (${appA.length} PL)`;
    }
    if (el('stat-group-a-val')) {
      el('stat-group-a-val').textContent = contractsManager.formatCurrency(totalSignedA);
    }
    if (el('stat-group-a-paid')) {
      el('stat-group-a-paid').textContent = contractsManager.formatCurrency(totalPaidA);
    }
    if (el('stat-group-a-rate')) {
      const rateA = totalSignedA > 0 ? ((totalPaidA / totalSignedA) * 100).toFixed(1) : 0;
      el('stat-group-a-rate').textContent = `Đạt ${rateA}%`;
    }
    if (el('stat-group-a-ipc')) {
      el('stat-group-a-ipc').textContent = `${paymentsA.length} đợt`;
    }

    if (el('stat-group-b-count')) {
      el('stat-group-b-count').textContent = `${mainB.length} Hợp đồng (${appB.length} PL)`;
    }
    if (el('stat-group-b-val')) {
      el('stat-group-b-val').textContent = contractsManager.formatCurrency(totalSignedB);
    }
    if (el('stat-group-b-paid')) {
      el('stat-group-b-paid').textContent = contractsManager.formatCurrency(totalPaidB);
    }
    if (el('stat-group-b-rate')) {
      const rateB = totalSignedB > 0 ? ((totalPaidB / totalSignedB) * 100).toFixed(1) : 0;
      el('stat-group-b-rate').textContent = `Đạt ${rateB}%`;
    }
    if (el('stat-group-b-ipc')) {
      el('stat-group-b-ipc').textContent = `${paymentsB.length} đợt`;
    }

    // Cân đối dòng tiền
    const cashDiff = totalPaidA - totalPaidB;
    if (el('stat-cashflow-diff')) {
      const diffFormatted = contractsManager.formatCurrency(Math.abs(cashDiff));
      el('stat-cashflow-diff').textContent = (cashDiff >= 0 ? '+' : '-') + diffFormatted;
      el('stat-cashflow-diff').style.color = cashDiff >= 0 ? 'var(--success)' : 'var(--danger)';
    }

    if (el('stat-docs-count')) el('stat-docs-count').textContent = docs.length;
    if (el('stat-payments-count')) el('stat-payments-count').textContent = `${realPayments.length} đợt`;

    // Cập nhật số đếm badge nhắc việc
    contractsManager.updateReminderBadge?.();
  }

  bindNavigation() {
    const navPills = document.querySelectorAll('.nav-pill');
    navPills.forEach((pill) => {
      pill.addEventListener('click', () => {
        const targetView = pill.getAttribute('data-view');
        this.switchView(targetView);
      });
    });

    document.getElementById('brand-link')?.addEventListener('click', (e) => {
      e.preventDefault();
      this.switchView('cpms');
      this.switchCpmsTab('overview');
    });

    // Subnav tabs bên trong Quản lý Dự án (Tổng quan, Hợp đồng, Giải ngân)
    document.querySelectorAll('.cpms-subtab-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        const targetTab = btn.getAttribute('data-cpms-tab');
        this.switchCpmsTab(targetTab);
      });
    });

    // Left Side Menu Drawer (Ẩn / Hiện Menu phân hệ & tài khoản bên trái)
    const mobileDrawer = document.getElementById('mobile-menu-drawer');
    const openMenuBtn = document.getElementById('btn-mobile-menu');
    const closeMenuBtn = document.getElementById('btn-close-mobile-menu');

    const toggleSideMenu = () => {
      mobileDrawer?.classList.toggle('hidden');
    };

    openMenuBtn?.addEventListener('click', toggleSideMenu);
    document.querySelectorAll('.btn-side-menu-toggle').forEach((btn) => {
      btn.addEventListener('click', toggleSideMenu);
    });

    closeMenuBtn?.addEventListener('click', () => {
      mobileDrawer?.classList.add('hidden');
    });

    mobileDrawer?.addEventListener('click', (e) => {
      if (e.target === mobileDrawer) {
        mobileDrawer.classList.add('hidden');
      }
    });

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && mobileDrawer && !mobileDrawer.classList.contains('hidden')) {
        mobileDrawer.classList.add('hidden');
      }
    });

    // Click chuyển phân hệ từ Drawer Menu & Left Icon Rail
    document.querySelectorAll('.mobile-nav-item, .left-rail-item').forEach((item) => {
      item.addEventListener('click', () => {
        const targetView = item.getAttribute('data-view');
        this.switchView(targetView);
        mobileDrawer?.classList.add('hidden');
      });
    });

    // Ấn vào tên tài khoản ở chân menu -> mở thẳng Hồ sơ cá nhân
    document.getElementById('mobile-drawer-auth-badge')?.addEventListener('click', () => {
      mobileDrawer?.classList.add('hidden');
      this.switchView('profile');
    });

    document.getElementById('btn-mobile-drawer-logout')?.addEventListener('click', () => {
      mobileDrawer?.classList.add('hidden');
      this.handleLogout();
    });

    // Sự kiện nút đăng nhập / thoát ở Header
    document.getElementById('btn-header-login')?.addEventListener('click', () => {
      try {
        gdrive.signIn();
      } catch (err) {
        alert(err.message || 'Chưa thể kết nối Google Drive.');
      }
    });

    document.getElementById('btn-header-logout')?.addEventListener('click', () => {
      this.handleLogout();
    });

    // Sự kiện trong trang Profile
    document.getElementById('btn-profile-login-gdrive')?.addEventListener('click', () => {
      try {
        gdrive.signIn();
      } catch (err) {
        alert(err.message || 'Chưa thể kết nối Google Drive.');
      }
    });

    document.getElementById('btn-profile-logout')?.addEventListener('click', () => {
      this.handleLogout();
    });

    document.getElementById('btn-profile-clear-cache')?.addEventListener('click', async () => {
      const ok = await (window.maioConfirm
        ? window.maioConfirm({
            title: 'Xóa bộ nhớ tạm trình duyệt',
            message: 'Thao tác này sẽ xóa sạch dữ liệu IndexedDB lưu tạm trên trình duyệt của tài khoản này.',
            subMessage: 'Nếu bạn đã sao lưu lên file .cpms hoặc Google Drive, dữ liệu vẫn an toàn.',
            confirmText: 'Xóa bộ nhớ tạm',
            cancelText: 'Hủy bỏ',
            confirmType: 'danger',
          })
        : Promise.resolve(confirm('Bạn có chắc chắn muốn xóa bộ nhớ tạm trình duyệt không?')));
      if (ok) {
        await db.clear();
        await (window.maioAlert ? window.maioAlert('Đã xóa bộ nhớ tạm trình duyệt. Trang sẽ được tải lại.') : Promise.resolve());
        window.location.reload();
      }
    });
  }

  async handleLogout() {
    const ok = await (window.maioConfirm
      ? window.maioConfirm({
          title: 'Thoát phiên làm việc',
          message: 'Bạn có chắc muốn thoát phiên làm việc hiện tại không?',
          confirmText: 'Đăng xuất',
          cancelText: 'Ở lại',
          confirmType: 'primary',
        })
      : Promise.resolve(confirm('Bạn có chắc muốn thoát phiên làm việc hiện tại không?')));
    if (ok) {
      gdrive.signOut();
      window.location.reload();
    }
  }

  openReminderForDoc(docId) {
    if (!docId) return;
    const doc = (contractsManager.documents || []).find((d) => d.id === docId);
    if (doc && (contractsManager.isDocCompleted(doc) || contractsManager.isDocCanceledOrReturned?.(doc))) {
      contractsManager.reminderShowCompleted = true;
    }
    contractsManager.reminderOnlyUnassigned = false;
    contractsManager.reminderDocType = 'ALL';
    contractsManager.reminderCategory = 'ALL';
    contractsManager.reminderSearchTerm = '';
    contractsManager.selectedReminderDocId = docId;
    contractsManager._scrollReminderToSelected = true;
    if (this.currentView !== 'cpms') this.switchView('cpms');
    this.switchCpmsTab('reminder');
  }

  switchView(viewName) {
    if (viewName === 'profile' || viewName === 'settings') {
      this.openPopupView(viewName);
      return;
    }

    this.currentView = viewName;

    // Đóng popup nếu đang mở
    document.getElementById('view-profile')?.classList.add('hidden');
    document.getElementById('view-settings')?.classList.add('hidden');

    // Cập nhật active pill trên Header & Drawer
    document.querySelectorAll('.nav-pill').forEach((pill) => {
      if (pill.getAttribute('data-view') === viewName) {
        pill.classList.add('active');
      } else {
        pill.classList.remove('active');
      }
    });

    document.querySelectorAll('.mobile-nav-item, .left-rail-item').forEach((item) => {
      if (item.getAttribute('data-view') === viewName) {
        item.classList.add('active');
      } else {
        item.classList.remove('active');
      }
    });

    // Ẩn tất cả views nền
    const allViews = ['cpms', 'qaqc', 'office', 'finance', 'library'];
    allViews.forEach((v) => {
      const el = document.getElementById(`view-${v}`);
      if (v === viewName) {
        el?.classList.remove('hidden');
      } else {
        el?.classList.add('hidden');
      }
    });

    // Phân hệ Quản lý dự án (CPMS) quản lý riêng các sub-tab và banner dự án
    if (viewName === 'cpms') {
      this.switchCpmsTab(this.currentCpmsTab || 'overview');
    } else if (viewName === 'qaqc') {
      if (!qaqcManager.isInitialized) {
        qaqcManager.init();
      } else {
        qaqcManager.loadCpmsProjectsList().then(() => qaqcManager.render());
      }
    } else if (viewName === 'office') {
      if (!officeManager.isInitialized) {
        officeManager.init();
      } else {
        officeManager.render();
      }
    } else if (viewName === 'finance') {
      if (!financeManager.isInitialized) {
        financeManager.init();
      } else {
        financeManager.render();
      }
    } else if (viewName === 'library') {
      libraryManager.init();
    }
    this.renderGlobalTodoPanel();
  }

  openPopupView(viewName) {
    const targetId = viewName === 'profile' ? 'view-profile' : 'view-settings';
    const otherId = viewName === 'profile' ? 'view-settings' : 'view-profile';
    document.getElementById(otherId)?.classList.add('hidden');
    const modalEl = document.getElementById(targetId);
    if (!modalEl) return;
    modalEl.classList.remove('hidden');

    if (viewName === 'profile') {
      this.updateProfileView();
    } else if (viewName === 'settings') {
      this.renderSettingsInfo();
    }

    if (!this._popupViewBound) {
      this._popupViewBound = true;
      document.querySelectorAll('.btn-close-popup-view').forEach((btn) => {
        btn.addEventListener('click', () => {
          const pid = btn.getAttribute('data-popup-id');
          if (pid) document.getElementById(pid)?.classList.add('hidden');
        });
      });
      ['view-profile', 'view-settings'].forEach((id) => {
        const el = document.getElementById(id);
        el?.addEventListener('click', (e) => {
          if (e.target === el) el.classList.add('hidden');
        });
      });
      document.addEventListener('keydown', (e) => {
        if (e.key === 'Escape') {
          document.getElementById('view-profile')?.classList.add('hidden');
          document.getElementById('view-settings')?.classList.add('hidden');
        }
      });
    }
  }

  switchCpmsTab(tabName) {
    this.currentCpmsTab = tabName || 'overview';

    // Cập nhật active subtab button
    document.querySelectorAll('.cpms-subtab-btn').forEach((btn) => {
      if (btn.getAttribute('data-cpms-tab') === this.currentCpmsTab) {
        btn.classList.add('active');
      } else {
        btn.classList.remove('active');
      }
    });

    // Kiểm tra trạng thái dự án: Nếu chưa có dự án, ẩn toàn bộ 3 tab và hiển thị Empty State
    const isReady = contractsManager?.isProjectReady();
    contractsManager?.updateEmptyStateUI(this.currentCpmsTab);

    if (!isReady) {
      return;
    }

    // Ẩn/hiện các tab pane trong CPMS khi dự án đã sẵn sàng
    const panes = ['overview', 'contracts', 'disbursements', 'reminder', 'qslog'];
    panes.forEach((p) => {
      const paneEl = document.getElementById(`cpms-tab-${p}`);
      if (p === this.currentCpmsTab) {
        paneEl?.classList.remove('hidden');
      } else {
        paneEl?.classList.add('hidden');
      }
    });

    // Cập nhật badge số lượng nhắc việc
    contractsManager?.updateReminderBadge?.();

    // Thực hiện render dữ liệu cho tab tương ứng
    if (this.currentCpmsTab === 'overview') {
      this.updateDashboardStats();
    } else if (this.currentCpmsTab === 'contracts') {
      contractsManager.loadData().then(() => contractsManager.render());
    } else if (this.currentCpmsTab === 'disbursements') {
      contractsManager.loadData().then(() => contractsManager.renderDisbursementsTab());
    } else if (this.currentCpmsTab === 'reminder') {
      contractsManager.loadData().then(() => contractsManager.renderRemindersTab());
    } else if (this.currentCpmsTab === 'qslog') {
      contractsManager.loadData().then(() => renderQsWorkLogTab(contractsManager, document.getElementById('qslog-container')));
    }
  }

  setupMaioOpenSettings() {
    maioOpen.updateSettingsUI();

    document.getElementById('btn-download-maio-open')?.addEventListener('click', async () => {
      maioOpen.downloadInstaller();
      if (typeof window.maioAlert === 'function') {
        await window.maioAlert({
          title: 'Đã tải bộ cài install-maio-open.bat',
          type: 'info',
          message: 'Hãy mở file install-maio-open.bat vừa tải về để cài đặt 1 lần duy nhất (không cần quyền Admin).\n\nSau khi cài xong, bấm nút "Đã cài xong / Kích hoạt" ngay bên cạnh.'
        });
      }
    });

    document.getElementById('btn-verify-maio-open')?.addEventListener('click', async () => {
      maioOpen.triggerUri('maio-open://ping');
      maioOpen.setStatus('installed');
      if (typeof window.maioAlert === 'function') {
        await window.maioAlert({
          title: 'Đã kích hoạt MAIO-Open',
          type: 'success',
          message: 'Nếu trình duyệt hiện hộp thoại hỏi mở ứng dụng, hãy tick "Always allow" rồi bấm Open.\n\nTừ giờ khi bấm Mở file hoặc Mở thư mục, MAIO sẽ mở thẳng bằng ứng dụng Windows trên máy tính!'
        });
      }
    });

    document.getElementById('btn-reset-maio-open')?.addEventListener('click', () => {
      maioOpen.setStatus('');
    });
  }

  setupLocalDirectoryPicker() {
    this.setupMaioOpenSettings();
    const pickBtn = document.getElementById('btn-pick-local-folder');
    const pathLabel = document.getElementById('local-folder-path');

    pickBtn?.addEventListener('click', async () => {
      if (!('showDirectoryPicker' in window)) {
        if (typeof window.maioAlert === 'function') {
          await window.maioAlert({
            title: 'Trình duyệt chưa hỗ trợ',
            type: 'warning',
            message: 'Trình duyệt của bạn chưa hỗ trợ File System Access API. Vui lòng sử dụng Chrome hoặc Edge trên máy tính.'
          });
        } else {
          alert('Trình duyệt của bạn chưa hỗ trợ File System Access API. Vui lòng sử dụng Chrome hoặc Edge trên máy tính.');
        }
        return;
      }

      try {
        this.localDirectoryHandle = await window.showDirectoryPicker({ mode: 'read' });
        if (this.localDirectoryHandle && contractsManager?.currentProjectId && typeof db.saveProjectDirHandle === 'function') {
          await db.saveProjectDirHandle(contractsManager.currentProjectId, this.localDirectoryHandle);
        }
        if (pathLabel && this.localDirectoryHandle) {
          pathLabel.textContent = `Thư mục đã chọn: ${this.localDirectoryHandle.name} (Đã cấp quyền đọc trực tiếp)`;
          pathLabel.style.color = 'var(--success)';
        }
        if (typeof window.maioAlert === 'function') {
          await window.maioAlert({
            title: 'Đã liên kết thư mục máy tính',
            type: 'success',
            message: `Đã cấp quyền đọc thư mục "${this.localDirectoryHandle.name}". Từ giờ bạn có thể mở file và duyệt thư mục trực tiếp trên MAIO.`
          });
        } else {
          alert(`Đã liên kết thành công với thư mục máy tính: ${this.localDirectoryHandle.name}`);
        }
      } catch (err) {
        if (err.name !== 'AbortError') {
          console.error('Lỗi chọn thư mục:', err);
        }
      }
    });
  }

  setupGoogleDrive() {
    const loginBtn = document.getElementById('btn-gdrive-login');
    const logoutBtn = document.getElementById('btn-gdrive-logout');
    const settingsLoginBtn = document.getElementById('btn-settings-login');
    const gateLoginBtn = document.getElementById('btn-login-gate');
    const testSyncBtn = document.getElementById('btn-test-sync');
    const syncNowBtn = document.getElementById('btn-sync-now');

    const handleLogin = async () => {
      try {
        await gdrive.signIn();
      } catch (err) {
        alert(err.message || 'Chưa thể kết nối Google Drive. Vui lòng kiểm tra Client ID.');
      }
    };

    loginBtn?.addEventListener('click', handleLogin);
    settingsLoginBtn?.addEventListener('click', handleLogin);
    gateLoginBtn?.addEventListener('click', handleLogin);

    // Nút Đăng nhập Google Drive ở footer menu bên trái (khi đang ở chế độ Local)
    document.getElementById('btn-mobile-drawer-login-gdrive')?.addEventListener('click', () => {
      document.getElementById('mobile-menu-drawer')?.classList.add('hidden');
      handleLogin();
    });

    logoutBtn?.addEventListener('click', async () => {
      const ok = await (window.maioConfirm
        ? window.maioConfirm({
            title: 'Thoát phiên làm việc',
            message: 'Bạn có chắc muốn thoát phiên làm việc này không?',
            confirmText: 'Đăng xuất',
            cancelText: 'Ở lại',
            confirmType: 'primary',
          })
        : Promise.resolve(confirm('Bạn có chắc muốn thoát phiên làm việc này không?')));
      if (ok) {
        gdrive.signOut();
        window.location.reload();
      }
    });

    // Lắng nghe thay đổi trạng thái đăng nhập Google (mỗi tài khoản gắn với DB riêng)
    gdrive.onAuthStateChanged(async (user) => {
      await this.handleUserAuthChange(user);
    });

    // Đồng bộ trạng thái Đăng xuất / Đổi tài khoản Google giữa các tab đang mở cùng lúc
    const syncAuthAcrossTabs = () => {
      const curUser = gdrive.currentUser;
      const isCurrentlyGoogle = Boolean(curUser && !curUser.isOffline);
      let storedUser = null;
      try {
        storedUser = JSON.parse(localStorage.getItem('maio_gdrive_user') || 'null');
      } catch (_) {}
      const storedIsGoogle = Boolean(storedUser && !storedUser.isOffline && storedUser.email);

      if (isCurrentlyGoogle && (!storedIsGoogle || storedUser.email !== curUser.email)) {
        sessionStorage.removeItem('maio_gdrive_token');
        sessionStorage.removeItem('maio_gdrive_token_exp');
        window.location.reload();
      } else if (!isCurrentlyGoogle && storedIsGoogle) {
        window.location.reload();
      }
    };

    window.addEventListener('storage', (e) => {
      if (e.key === 'maio_auth_logout_at' || e.key === 'maio_gdrive_user' || e.key === 'maio_gdrive_token') {
        syncAuthAcrossTabs();
      }
    });
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') {
        syncAuthAcrossTabs();
      }
    });

    // Khởi tạo dịch vụ Google Drive
    gdrive.init().catch((err) => {
      console.warn('Google Drive Service chưa sẵn sàng:', err);
    });

    // Tự động kiểm tra bản cập nhật mới nhất từ Google Drive khi mở lại tab / quay lại ứng dụng trên điện thoại
    const triggerResumeSync = () => {
      if (document.visibilityState === 'hidden') return;
      if (!gdrive.currentUser || gdrive.currentUser.isOffline) return;
      if (!contractsManager?.currentProjectId) return;
      this.checkDriveProjectUpdates(contractsManager.currentProjectId);
    };
    document.addEventListener('visibilitychange', triggerResumeSync);
    window.addEventListener('focus', triggerResumeSync);

    // 0. Nút Quản lý & So sánh Dự án Online <-> Local
    document.getElementById('btn-manage-online-projects')?.addEventListener('click', () => {
      this.openOnlineProjectManagerModal();
    });

    // 1. Nút Đồng bộ lên Drive (Local -> Drive)
    const syncToDriveBtn = document.getElementById('btn-sync-to-drive');
    syncToDriveBtn?.addEventListener('click', async () => {
      if (gdrive.currentUser?.isOffline || !gdrive.isSignedIn()) {
        const wantLogin = await (window.maioConfirm
          ? window.maioConfirm({
              title: 'Kết nối Google Drive',
              message: 'Bạn đang ở chế độ làm việc Cục bộ (Offline). Để sao lưu dữ liệu lên Google Drive, bạn cần đăng nhập tài khoản Google Drive của mình.',
              confirmText: 'Đăng nhập Google',
              cancelText: 'Để sau',
              confirmType: 'primary',
            })
          : Promise.resolve(confirm('Bạn có muốn đăng nhập Google Drive ngay bây giờ không?')));
        if (wantLogin) {
          this.pendingSyncAction = 'to-drive';
          handleLogin();
        }
        return;
      }
      await this.handleSyncToDrive();
    });

    // 2. Nút Đồng bộ về máy (Drive -> Local)
    const syncFromDriveBtn = document.getElementById('btn-sync-from-drive');
    syncFromDriveBtn?.addEventListener('click', async () => {
      if (gdrive.currentUser?.isOffline || !gdrive.isSignedIn()) {
        const wantLogin = await (window.maioConfirm
          ? window.maioConfirm({
              title: 'Kết nối Google Drive',
              message: 'Bạn đang ở chế độ làm việc Cục bộ (Offline). Để đồng bộ dữ liệu từ Google Drive về máy tính, bạn cần đăng nhập tài khoản Google Drive của mình.',
              confirmText: 'Đăng nhập Google',
              cancelText: 'Để sau',
              confirmType: 'primary',
            })
          : Promise.resolve(confirm('Bạn có muốn đăng nhập Google Drive ngay bây giờ không?')));
        if (wantLogin) {
          this.pendingSyncAction = 'from-drive';
          handleLogin();
        }
        return;
      }
      await this.handleSyncFromDrive();
    });

    testSyncBtn?.addEventListener('click', async () => {
      try {
        testSyncBtn.disabled = true;
        testSyncBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Đang tải lên...';
        const res = await gdrive.saveJsonFile('MAIO_Test_Connection.json', {
          test: true,
          timestamp: new Date().toISOString(),
          message: 'Kết nối Google Drive thành công từ hệ thống MAIO!',
        });
        alert(`Tải file lên Google Drive thành công! File ID: ${res.id}`);
      } catch (err) {
        alert('Lỗi kiểm tra tải file: ' + err.message);
      } finally {
        testSyncBtn.disabled = false;
        testSyncBtn.innerHTML = '<i class="fa-solid fa-cloud-arrow-up"></i> Kiểm tra Tải file lên Drive';
      }
    });
  }

  /**
   * Lập chỉ mục các file trong thư mục Local (FileSystemDirectoryHandle) để đối chiếu nhanh theo tên/đường dẫn
   */
  async indexLocalFiles(dirHandle, currentRelPath = '', fileIndex = null) {
    const index = fileIndex || { byRelPath: new Map(), byFileName: new Map() };
    try {
      for await (const [name, handle] of dirHandle.entries()) {
        const relPath = currentRelPath ? `${currentRelPath}/${name}` : name;
        if (handle.kind === 'file') {
          const normRel = relPath.replace(/\\/g, '/').toLowerCase();
          index.byRelPath.set(normRel, handle);
          const lowerName = name.toLowerCase();
          if (!index.byFileName.has(lowerName)) {
            index.byFileName.set(lowerName, []);
          }
          index.byFileName.get(lowerName).push({ relPath: normRel, handle });
        } else if (handle.kind === 'directory') {
          await this.indexLocalFiles(handle, relPath, index);
        }
      }
    } catch (e) {
      console.warn('Lỗi duyệt thư mục local:', e);
    }
    return index;
  }

  /**
   * Tìm FileHandle khớp với đường dẫn local_link trong chỉ mục đã quét
   */
  matchLocalFileHandle(localLink, index) {
    if (!localLink || !index) return null;
    const normLink = String(localLink).replace(/\\/g, '/').trim().toLowerCase();
    const parts = normLink.split('/').filter(Boolean);
    const fileName = parts[parts.length - 1];
    if (!fileName) return null;

    // 1. Ưu tiên khớp phần đuôi đường dẫn tương đối dài nhất
    const candidates = index.byFileName.get(fileName) || [];
    if (candidates.length === 1) return candidates[0].handle;
    if (candidates.length > 1) {
      let bestMatch = candidates[0].handle;
      let bestScore = 0;
      for (const cand of candidates) {
        const candParts = cand.relPath.split('/');
        let score = 0;
        let i = parts.length - 1;
        let j = candParts.length - 1;
        while (i >= 0 && j >= 0 && parts[i] === candParts[j]) {
          score++;
          i--;
          j--;
        }
        if (score > bestScore) {
          bestScore = score;
          bestMatch = cand.handle;
        }
      }
      return bestMatch;
    }
    return null;
  }

  /**
   * Cập nhật badge hiển thị rõ nguồn dữ liệu dự án đang mở (Local vs Online) ngay bên cạnh tên dự án
   */
  updateProjectSourceBadge() {
    const badge = document.getElementById('top-project-source-badge');
    if (!badge) return;

    const curPrj = (contractsManager?.projects || []).find((p) => p.id === contractsManager?.currentProjectId);
    if (!curPrj) {
      badge.style.display = 'none';
      return;
    }
    badge.style.display = 'inline-flex';

    const mode = contractsManager?.getProjectOriginMode ? contractsManager.getProjectOriginMode(curPrj) : 'local';
    const localFileName = contractsManager?.activeFileHandle?.name || '';
    const linkedLocalName = localFileName || curPrj.source_filename || '';
    const isDriveOnline = Boolean(gdrive.isSignedIn() && !gdrive.currentUser?.isOffline);
    const onlineList = this.onlineDriveProjects || [];
    const isUnlinked = Boolean(curPrj.online_unlinked);
    const matchedOnline = !isUnlinked ? onlineList.find((o) => o.projectId === curPrj.id) : null;
    const hasOnlineData = Boolean(matchedOnline || (!isUnlinked && (curPrj.drive_synced || mode === 'online')));
    const driveFolderLabel = curPrj.drive_folder_name || `DuAn_${curPrj.id}`;

    badge.classList.remove('source-local', 'source-drive', 'source-hybrid', 'source-browser');

    if (hasOnlineData && linkedLocalName) {
      badge.classList.add('source-hybrid');
      badge.innerHTML = `<i class="fa-brands fa-google-drive"></i> Online <span style="opacity:0.7;margin:0 2px;">↔</span> <i class="fa-solid fa-laptop-file"></i> ${linkedLocalName}`;
      badge.title = `Đã có dữ liệu Online trên Drive (${driveFolderLabel}) — Đang liên kết với file Local: ${linkedLocalName}`;
    } else if (hasOnlineData) {
      badge.classList.add('source-drive');
      badge.innerHTML = `<i class="fa-brands fa-google-drive"></i> Online`;
      badge.title = isDriveOnline
        ? `Đang làm việc với dữ liệu Online trên Google Drive (${driveFolderLabel} · ${gdrive.currentUser?.email || ''})`
        : `Dự án đồng bộ từ Google Drive Online (${driveFolderLabel})`;
    } else {
      badge.classList.add('source-local');
      badge.innerHTML = linkedLocalName
        ? `<i class="fa-solid fa-laptop-file"></i> Local (${linkedLocalName})`
        : `<i class="fa-solid fa-laptop-file"></i> Local`;
      badge.title = linkedLocalName
        ? `Đang làm việc với file CPMS Local trên máy tính: ${linkedLocalName}`
        : 'Đang làm việc với dữ liệu Local trên máy tính';
    }
  }

  /**
   * Lập chỉ mục các file từ danh sách FileList (<input webkitdirectory>)
   */
  indexFileList(fileList) {
    const index = { byRelPath: new Map(), byFileName: new Map() };
    Array.from(fileList || []).forEach((file) => {
      const rel = String(file.webkitRelativePath || file.name).replace(/\\/g, '/').toLowerCase();
      index.byRelPath.set(rel, file);
      const lowerName = file.name.toLowerCase();
      if (!index.byFileName.has(lowerName)) {
        index.byFileName.set(lowerName, []);
      }
      index.byFileName.get(lowerName).push({ relPath: rel, file });
    });
    return index;
  }

  /**
   * Tìm FileHandle hoặc File object khớp với đường dẫn local_link
   */
  matchLocalFileEntry(localLink, index) {
    if (!localLink || !index) return null;
    const normLink = String(localLink).replace(/\\/g, '/').trim().toLowerCase();
    const parts = normLink.split('/').filter(Boolean);
    const fileName = parts[parts.length - 1];
    if (!fileName) return null;

    const candidates = index.byFileName.get(fileName) || [];
    if (candidates.length === 1) return candidates[0].handle || candidates[0].file || null;
    if (candidates.length > 1) {
      let bestItem = candidates[0];
      let bestScore = -1;
      for (const cand of candidates) {
        const candParts = cand.relPath.split('/');
        let score = 0;
        let i = parts.length - 1;
        let j = candParts.length - 1;
        while (i >= 0 && j >= 0 && parts[i] === candParts[j]) {
          score++;
          i--;
          j--;
        }
        if (score > bestScore) {
          bestScore = score;
          bestItem = cand;
        }
      }
      return bestItem.handle || bestItem.file || null;
    }
    return null;
  }

  /**
   * Tìm đường dẫn gốc chung từ danh sách local_link trong data CPMS để gợi ý cho người dùng
   */
  detectCommonLocalRoot(docs) {
    const paths = (docs || [])
      .map((d) => String(d.local_link || '').trim())
      .filter((p) => p && !p.startsWith('http'));
    if (paths.length === 0) return '';
    const splitPaths = paths.map((p) => p.replace(/\\/g, '/').split('/').slice(0, -1));
    let common = splitPaths[0] || [];
    for (let i = 1; i < splitPaths.length; i++) {
      const cur = splitPaths[i];
      let j = 0;
      while (j < common.length && j < cur.length && common[j].toLowerCase() === cur[j].toLowerCase()) {
        j++;
      }
      common = common.slice(0, j);
      if (common.length === 0) break;
    }
    return common.join('\\');
  }

  /**
   * Mở Modal Đồng bộ lên Google Drive:
   * - Tự động dùng lại quyền thư mục gốc đã lưu theo dự án (chỉ cấp quyền 1 lần duy nhất)
   * - Kiểm tra trùng thư mục theo cả mã & tên dự án để hỏi ghi đè
   * - Upload file từ Link Local vào HoSo / HopDong_PL / ThanhToan & cập nhật drive_link + file .cpms
   */
  async handleSyncToDrive() {
    const curPrjId = contractsManager.currentProjectId || db.activeProjectId || 'CHC1';
    db.activeProjectId = curPrjId;
    const curPrj = (contractsManager.projects || []).find((p) => p.id === curPrjId);
    if (!curPrj) {
      alert('Chưa có dự án nào đang mở để đồng bộ lên Google Drive.');
      return;
    }

    const safePrjId = String(curPrjId).replace(/[\/\\?%*:|"<>]/g, '_');
    const defaultFolderName = `DuAn_${safePrjId}`;
    const projectDocs = (contractsManager.documents || []).filter(
      (d) => (!d.project_id || d.project_id === curPrjId) && d.local_link && !String(d.local_link).startsWith('http')
    );
    const commonRootHint = this.detectCommonLocalRoot(projectDocs);

    // Khôi phục dirHandle đã lưu của dự án nếu trong phiên hiện tại chưa có
    if (!this.localDirectoryHandle && projectDocs.length > 0) {
      const savedHandle = await db.getProjectDirHandle(curPrjId);
      if (savedHandle) {
        this.localDirectoryHandle = savedHandle;
      }
    }

    document.getElementById('drive-sync-upload-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'drive-sync-upload-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 600px;">
        <div class="modal-header">
          <h2 style="font-size: 1.08rem; font-weight: 700; display: flex; align-items: center; gap: 8px;">
            <i class="fa-brands fa-google-drive" style="color: #2563eb;"></i>
            Đồng bộ Dự án lên Google Drive
          </h2>
          <button type="button" id="btn-close-drive-sync-modal" class="button button-outline" style="padding: 4px 10px;">
            <i class="fa-solid fa-xmark"></i>
          </button>
        </div>
        <div class="modal-body" style="padding: 16px 20px; font-size: 0.86rem;">
          <div style="background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 10px 14px; margin-bottom: 14px;">
            <div><strong>Dự án:</strong> ${curPrj.name || curPrjId} (<code>${curPrjId}</code>)</div>
            <div style="color: #64748b; font-size: 0.78rem; margin-top: 3px;">
              Cấu trúc Drive: <code>MAIO_Data / 01_QuanLy_DuAn / &lt;Thư mục dự án&gt; / { CPMS_Data, 01_Nhom_A_ChuDauTu, 02_Nhom_B_ThauPhu_NCC }</code>
            </div>
          </div>

      <!-- BƯỚC 1: KIỂM TRA TRÙNG THƯ MỤC TRÊN DRIVE -->
          <div style="margin-bottom: 14px;">
            <div style="font-weight: 600; margin-bottom: 6px; color: #0f172a;">1. Thư mục Dự án trên Google Drive</div>
            <div id="drive-folder-check-status" style="padding: 8px 12px; background: #eff6ff; border: 1px solid #bfdbfe; border-radius: 6px; color: #1e40af; font-size: 0.82rem;">
              <i class="fa-solid fa-spinner fa-spin"></i> Đang kiểm tra thư mục dự án hiện có trên Google Drive...
            </div>
          </div>

          <!-- BƯỚC 2: TRẠNG THÁI TÀI LIỆU TỪ DATA CPMS -->
          <div style="margin-bottom: 14px;">
            <div style="font-weight: 600; margin-bottom: 6px; color: #0f172a;">
              2. Tài liệu hồ sơ theo Link Local trong CPMS (${projectDocs.length} hồ sơ)
            </div>
            ${
              commonRootHint
                ? `<div style="font-size: 0.76rem; color: #475569; margin-bottom: 6px;">Thư mục gốc trong CPMS: <code class="font-mono">${commonRootHint}</code></div>`
                : ''
            }
            <div style="display: flex; align-items: center; gap: 6px; flex-wrap: wrap;">
              <span id="sync-local-dir-match-info" style="font-size: 0.8rem; color: #475569; flex: 1; min-width: 180px;">
                ${
                  this.localDirectoryHandle
                    ? `<span style="color: #166534; font-weight: 600;"><i class="fa-solid fa-circle-check"></i> Đã liên kết thư mục gốc: "${this.localDirectoryHandle.name}"</span>`
                    : projectDocs.length > 0
                      ? 'Trình duyệt cần cấp quyền thư mục gốc 1 lần để đọc file từ máy tính.'
                      : 'Không có hồ sơ đính kèm Local nào cần tải lên.'
                }
              </span>
              <button type="button" id="btn-pick-sync-local-dir" class="button button-outline button-sm" ${projectDocs.length === 0 ? 'disabled' : ''}>
                <i class="fa-solid fa-folder-open" style="color: #d97706;"></i> ${this.localDirectoryHandle ? 'Đổi thư mục gốc' : 'Cấp quyền thư mục gốc (1 lần)'}
              </button>
              <button type="button" id="btn-add-sync-local-dir" class="button button-outline button-sm" title="Quét gộp thêm thư mục khác nếu có file lưu rải rác" ${projectDocs.length === 0 ? 'disabled' : ''}>
                <i class="fa-solid fa-folder-plus" style="color: #2563eb;"></i> Quét thêm thư mục
              </button>
              <input type="file" id="input-fallback-local-dir" webkitdirectory multiple style="display: none;">
            </div>

            <div id="sync-missing-docs-preview" style="display: none;"></div>

            <label style="display: flex; align-items: center; gap: 6px; margin-top: 10px; font-size: 0.8rem; color: #334155; cursor: pointer;">
              <input type="checkbox" id="chk-skip-existing-drive-link" checked>
              <span>Bỏ qua các hồ sơ đã có Link Drive (tiếp tục tải các hồ sơ còn thiếu)</span>
            </label>
          </div>

          <div style="display: flex; justify-content: flex-end; gap: 8px; padding-top: 8px; border-top: 1px solid #e2e8f0;">
            <button type="button" id="btn-cancel-drive-sync" class="button button-outline">Đóng</button>
            <button type="button" id="btn-start-drive-sync" class="button button-primary">
              <i class="fa-solid fa-cloud-arrow-up"></i> Bắt đầu Đồng bộ ngầm lên Drive
            </button>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modal);

    const closeModal = () => modal.remove();
    modal.querySelector('#btn-close-drive-sync-modal')?.addEventListener('click', closeModal);
    modal.querySelector('#btn-cancel-drive-sync')?.addEventListener('click', closeModal);

    let quanLyDuAnId = null;
    let matchedFolder = null;
    let activeLocalIndex = null;
    const manualPickedFiles = new Map(); // docId -> FileSystemFileHandle | File

    const renderMissingDocsPreview = (missingDocs) => {
      const box = modal.querySelector('#sync-missing-docs-preview');
      if (!box) return;
      if (!missingDocs || missingDocs.length === 0) {
        box.style.display = 'none';
        box.innerHTML = '';
        return;
      }
      box.style.display = 'block';
      box.innerHTML = `
        <div style="font-size: 0.78rem; font-weight: 600; color: #b45309; margin-top: 8px;">
          <i class="fa-solid fa-triangle-exclamation"></i> Còn ${missingDocs.length} hồ sơ chưa tìm thấy file (bạn có thể bấm "Quét thêm thư mục" hoặc "Chọn file lẻ"):
        </div>
        <div class="missing-doc-list">
          ${missingDocs
            .slice(0, 20)
            .map(
              (d) => `
            <div class="missing-doc-item">
              <div class="missing-doc-info">
                <div><strong>${d.doc_no || d.id}</strong> — ${d.title || d.name || ''}</div>
                <div class="missing-doc-path">${d.local_link}</div>
              </div>
              <button type="button" class="button button-outline button-sm btn-pick-single-missing" data-doc-id="${d.id}" style="flex-shrink: 0; font-size: 0.72rem; padding: 3px 8px;">
                <i class="fa-solid fa-file-arrow-up"></i> Chọn file lẻ
              </button>
            </div>
          `
            )
            .join('')}
          ${missingDocs.length > 20 ? `<div style="font-size: 0.74rem; color: #64748b;">...và ${missingDocs.length - 20} hồ sơ khác.</div>` : ''}
        </div>
      `;

      box.querySelectorAll('.btn-pick-single-missing').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const docId = btn.getAttribute('data-doc-id');
          if ('showOpenFilePicker' in window) {
            try {
              const [fh] = await window.showOpenFilePicker({ multiple: false });
              if (fh) {
                manualPickedFiles.set(docId, fh);
                await refreshMatchInfo(false);
              }
            } catch (e) {
              if (e.name !== 'AbortError') console.warn(e);
            }
          }
        });
      });
    };

    const refreshMatchInfo = async (allowPromptPermission = false) => {
      const infoEl = modal.querySelector('#sync-local-dir-match-info');
      if (!infoEl) return;

      if (!activeLocalIndex && this.localDirectoryHandle) {
        try {
          let perm = await this.localDirectoryHandle.queryPermission({ mode: 'read' });
          if (perm !== 'granted' && allowPromptPermission) {
            perm = await this.localDirectoryHandle.requestPermission({ mode: 'read' });
          }
          if (perm === 'granted') {
            infoEl.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Đang quét thư mục "${this.localDirectoryHandle.name}"...`;
            activeLocalIndex = await this.indexLocalFiles(this.localDirectoryHandle);
          } else {
            infoEl.innerHTML = `<span style="color: #b45309;"><i class="fa-solid fa-lock"></i> Đã nhớ thư mục "${this.localDirectoryHandle.name}" (sẽ xin quyền đọc khi bấm Bắt đầu)</span>`;
            return;
          }
        } catch (err) {
          console.warn('Lỗi kiểm tra quyền thư mục đã lưu:', err);
          return;
        }
      }

      if (activeLocalIndex) {
        let matched = 0;
        const missingDocs = [];
        for (const d of projectDocs) {
          if (manualPickedFiles.has(d.id) || this.matchLocalFileEntry(d.local_link, activeLocalIndex)) {
            matched++;
          } else {
            missingDocs.push(d);
          }
        }
        const dirLabel = this.localDirectoryHandle?.name || 'Thư mục đã chọn';
        infoEl.innerHTML = `<span style="color: #166534; font-weight: 600;"><i class="fa-solid fa-circle-check"></i> "${dirLabel}": Tìm thấy ${matched}/${projectDocs.length} file khớp</span>`;
        renderMissingDocsPreview(missingDocs);
      }
    };

    // Nếu đã có sẵn localDirectoryHandle từ trước -> tự động quét nếu đã có quyền
    if (this.localDirectoryHandle && projectDocs.length > 0) {
      refreshMatchInfo(false);
    }

    // Kiểm tra trùng thư mục dự án trên Google Drive (theo cả Mã dự án, Tên dự án và từ khóa chính)
    (async () => {
      const statusBox = modal.querySelector('#drive-folder-check-status');
      try {
        quanLyDuAnId = await gdrive.ensureFolderPath(['01_QuanLy_DuAn']);
        const existingFolders = await gdrive.findFoldersInParent(quanLyDuAnId);
        const prjNameLower = String(curPrj?.name || '').trim().toLowerCase();
        const nameTokens = prjNameLower
          .replace(/dự án|nhà ở|chung cư|cao tầng|khu đô thị/gi, '')
          .trim()
          .split(/\s+/)
          .filter((w) => w.length >= 3);

        matchedFolder = existingFolders.find((f) => {
          const fname = String(f.name || '').toLowerCase();
          if (fname === defaultFolderName.toLowerCase() || fname.includes(safePrjId.toLowerCase())) return true;
          if (prjNameLower && fname.includes(prjNameLower)) return true;
          if (nameTokens.length >= 2 && nameTokens.every((t) => fname.includes(t))) return true;
          return false;
        });

        // Nếu chỉ có đúng 1 thư mục dự án trên Drive và chưa khớp tên -> vẫn gợi ý kiểm tra nếu tên là DuAn_CHC1 cho Westlake
        if (!matchedFolder && existingFolders.length === 1 && prjNameLower.includes('westlake') && existingFolders[0].name === 'DuAn_CHC1') {
          matchedFolder = existingFolders[0];
        }

        if (statusBox) {
          if (matchedFolder) {
            statusBox.innerHTML = `
              <div style="margin-bottom: 6px; font-weight: 600; color: #b45309;">
                <i class="fa-solid fa-triangle-exclamation"></i> Dự án đã tồn tại trên Drive: <code>${matchedFolder.name}</code>
              </div>
              <label style="display: flex; align-items: center; gap: 6px; cursor: pointer; margin-bottom: 4px;">
                <input type="radio" name="drive-folder-mode" value="overwrite" checked>
                <span><strong>Ghi đè / Cập nhật</strong> vào thư mục <code>${matchedFolder.name}</code> (Khuyên dùng)</span>
              </label>
              <label style="display: flex; align-items: center; gap: 6px; cursor: pointer;">
                <input type="radio" name="drive-folder-mode" value="create_new">
                <span>Tạo thư mục bản sao mới (<code>${defaultFolderName}_${new Date().toISOString().slice(0, 10)}</code>)</span>
              </label>
            `;
            statusBox.style.background = '#fffbeb';
            statusBox.style.borderColor = '#fde68a';
            statusBox.style.color = '#92400e';
          } else {
            statusBox.innerHTML = `<i class="fa-solid fa-folder-plus"></i> Sẽ tạo mới 1 thư mục dự án: <code>${defaultFolderName}</code>`;
            statusBox.style.background = '#f0fdf4';
            statusBox.style.borderColor = '#bbf7d0';
            statusBox.style.color = '#166534';
          }
        }
      } catch (e) {
        if (statusBox) {
          const msg = String(e?.message || '');
          if (msg.includes('[401]')) {
            gdrive.accessToken = null;
            sessionStorage.removeItem('maio_gdrive_token');
            sessionStorage.removeItem('maio_gdrive_token_exp');
            statusBox.innerHTML = `
              <div style="color: #dc2626; margin-bottom: 6px;">
                <i class="fa-solid fa-circle-xmark"></i> Phiên đăng nhập Google Drive đã hết hạn (401).
              </div>
              <button type="button" id="btn-reauth-drive-in-modal" class="button button-primary button-sm">
                <i class="fa-brands fa-google"></i> Đăng nhập lại Google Drive
              </button>
            `;
            statusBox.querySelector('#btn-reauth-drive-in-modal')?.addEventListener('click', () => {
              closeModal();
              this.pendingSyncAction = 'to-drive';
              gdrive.signIn();
            });
          } else {
            statusBox.innerHTML = `<span style="color: #dc2626;"><i class="fa-solid fa-circle-xmark"></i> Lỗi kiểm tra Drive: ${msg}</span>`;
          }
        }
      }
    })();

    // Nút cấp quyền / đổi thư mục gốc Local & Quét thêm thư mục
    const pickLocalBtn = modal.querySelector('#btn-pick-sync-local-dir');
    const addLocalBtn = modal.querySelector('#btn-add-sync-local-dir');
    const fallbackInput = modal.querySelector('#input-fallback-local-dir');

    pickLocalBtn?.addEventListener('click', async () => {
      if ('showDirectoryPicker' in window) {
        try {
          const handle = await window.showDirectoryPicker();
          this.localDirectoryHandle = handle;
          await db.saveProjectDirHandle(curPrjId, handle);
          activeLocalIndex = null;
          pickLocalBtn.innerHTML = '<i class="fa-solid fa-folder-open" style="color: #d97706;"></i> Đổi thư mục gốc';
          await refreshMatchInfo(true);
        } catch (e) {
          if (e.name !== 'AbortError') {
            alert('Không thể mở thư mục máy tính: ' + e.message);
          }
        }
      } else {
        fallbackInput?.click();
      }
    });

    addLocalBtn?.addEventListener('click', async () => {
      if ('showDirectoryPicker' in window) {
        try {
          const extraHandle = await window.showDirectoryPicker();
          if (extraHandle) {
            const infoEl = modal.querySelector('#sync-local-dir-match-info');
            if (infoEl) infoEl.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Đang quét gộp thêm "${extraHandle.name}"...`;
            activeLocalIndex = await this.indexLocalFiles(extraHandle, extraHandle.name, activeLocalIndex);
            await refreshMatchInfo(false);
          }
        } catch (e) {
          if (e.name !== 'AbortError') alert('Không thể mở thư mục bổ sung: ' + e.message);
        }
      } else {
        fallbackInput?.click();
      }
    });

    fallbackInput?.addEventListener('change', async (e) => {
      if (e.target.files && e.target.files.length > 0) {
        const extraIdx = this.indexFileList(e.target.files);
        if (!activeLocalIndex) {
          activeLocalIndex = extraIdx;
        } else {
          for (const [k, v] of extraIdx.byRelPath.entries()) activeLocalIndex.byRelPath.set(k, v);
          for (const [k, list] of extraIdx.byFileName.entries()) {
            const cur = activeLocalIndex.byFileName.get(k) || [];
            activeLocalIndex.byFileName.set(k, cur.concat(list));
          }
        }
        await refreshMatchInfo(false);
      }
    });

    // Nút Bắt đầu đồng bộ ngầm
    const startBtn = modal.querySelector('#btn-start-drive-sync');
    startBtn?.addEventListener('click', async () => {
      if (!activeLocalIndex && this.localDirectoryHandle && projectDocs.length > 0) {
        await refreshMatchInfo(true);
      }

      const mode = modal.querySelector('input[name="drive-folder-mode"]:checked')?.value || 'overwrite';
      const skipExisting = Boolean(modal.querySelector('#chk-skip-existing-drive-link')?.checked);

      closeModal();
      this.runBackgroundDriveSync({
        curPrjId,
        curPrj,
        safePrjId,
        defaultFolderName,
        quanLyDuAnId,
        matchedFolder,
        mode,
        skipExisting,
        projectDocs,
        activeLocalIndex,
        manualPickedFiles,
      });
    });
  }

  /**
   * Thực thi đồng bộ lên Google Drive ở chế độ chạy ngầm (concurrency = 3),
   * phân loại đúng cây thư mục 3 trụ cột và hiển thị Báo cáo khi hoàn tất
   */
  async runBackgroundDriveSync(ctx) {
    const {
      curPrjId,
      curPrj,
      safePrjId,
      defaultFolderName,
      matchedFolder,
      mode,
      skipExisting,
      projectDocs,
      activeLocalIndex,
      manualPickedFiles,
    } = ctx;

    document.getElementById('drive-bg-sync-toast')?.remove();
    const toast = document.createElement('div');
    toast.id = 'drive-bg-sync-toast';
    toast.className = 'drive-bg-sync-toast';
    toast.innerHTML = `
      <div class="drive-bg-sync-header">
        <span><i class="fa-solid fa-cloud-arrow-up fa-beat-fade" style="color: #2563eb;"></i> Đang đồng bộ lên Drive</span>
        <span id="bg-sync-pct" style="font-size: 0.78rem; color: #2563eb;">0%</span>
      </div>
      <div id="bg-sync-sub" class="drive-bg-sync-sub">Đang chuẩn bị cấu trúc thư mục...</div>
      <div class="drive-sync-progress-wrap" style="margin: 2px 0 0;">
        <div id="bg-sync-bar" class="drive-sync-progress-bar"></div>
      </div>
    `;
    document.body.appendChild(toast);

    const setBgProgress = (pct, text) => {
      const pctEl = document.getElementById('bg-sync-pct');
      const subEl = document.getElementById('bg-sync-sub');
      const barEl = document.getElementById('bg-sync-bar');
      if (pctEl) pctEl.textContent = `${Math.min(100, Math.max(0, Math.round(pct)))}%`;
      if (subEl) subEl.textContent = text;
      if (barEl) barEl.style.width = `${Math.min(100, Math.max(0, pct))}%`;
    };

    try {
      let quanLyDuAnId = ctx.quanLyDuAnId || (await gdrive.ensureFolderPath(['01_QuanLy_DuAn']));
      let targetProjectFolderId = null;
      let targetFolderName = defaultFolderName;

      if (matchedFolder && mode === 'overwrite') {
        targetProjectFolderId = matchedFolder.id;
        targetFolderName = matchedFolder.name;
      } else if (matchedFolder && mode === 'create_new') {
        targetFolderName = `${defaultFolderName}_${new Date().toISOString().slice(0, 10)}`;
        targetProjectFolderId = await gdrive.createFolder(targetFolderName, quanLyDuAnId);
      } else {
        targetProjectFolderId = await gdrive.createFolder(defaultFolderName, quanLyDuAnId);
      }

      const pathCache = new Map();
      const inFlightMap = new Map();
      const folderFilesCache = new Map();

      setBgProgress(5, 'Đang chuẩn bị thư mục CPMS_Data...');
      const cpmsFolderId = await gdrive.ensureFolderPath(['CPMS_Data'], targetProjectFolderId, pathCache, inFlightMap);

      let uploadedDocsCount = 0;
      let skippedAlreadySynced = 0;
      const missingDocs = [];
      const failedDocs = [];
      let authExpiredDuringSync = false;

      const docsToUpload = [];
      for (const doc of projectDocs) {
        const entry =
          (manualPickedFiles && manualPickedFiles.get(doc.id)) ||
          (activeLocalIndex ? this.matchLocalFileEntry(doc.local_link, activeLocalIndex) : null);

        if (skipExisting && doc.drive_link && /https?:\/\/(drive|docs)\.google\.com\//i.test(String(doc.drive_link))) {
          if (!entry) {
            skippedAlreadySynced++;
            continue;
          }
          const fileObj = typeof entry.getFile === 'function' ? await entry.getFile() : entry;
          const hasSyncedMeta = doc.local_synced_size !== undefined && doc.local_synced_mtime !== undefined;
          const isUnchangedLocal = hasSyncedMeta &&
            Number(fileObj.size || 0) === Number(doc.local_synced_size) &&
            Math.abs(Number(fileObj.lastModified || 0) - Number(doc.local_synced_mtime)) <= 2000;
          if (isUnchangedLocal) {
            skippedAlreadySynced++;
            continue;
          }
          // Nếu chưa có local_synced_* hoặc file trên máy vừa sửa -> đưa vào danh sách kiểm tra/cập nhật
          docsToUpload.push({ doc, entry, fileObj });
          continue;
        }

        if (!entry) {
          missingDocs.push(doc);
        } else {
          docsToUpload.push({ doc, entry });
        }
      }

      const totalToUpload = docsToUpload.length;
      let processedCount = 0;
      let nextIdx = 0;
      const CONCURRENCY = 3;

      const getCachedFolderFiles = async (folderId) => {
        if (!folderFilesCache.has(folderId)) {
          const files = await gdrive.listProjectFiles(folderId);
          folderFilesCache.set(folderId, files);
        }
        return folderFilesCache.get(folderId);
      };

      const worker = async () => {
        while (nextIdx < totalToUpload && !authExpiredDuringSync) {
          const currentIndex = nextIdx++;
          const { doc, entry, fileObj: preloadedFileObj } = docsToUpload[currentIndex];
          try {
            const fileObj = preloadedFileObj || (typeof entry.getFile === 'function' ? await entry.getFile() : entry);
            const pathSegs = contractsManager.getDrivePathSegmentsForDoc(doc);
            const targetFolderId = await gdrive.ensureFolderPath(pathSegs, targetProjectFolderId, pathCache, inFlightMap);
            const preloadedFiles = await getCachedFolderFiles(targetFolderId);

            // Kiểm tra trên Drive xem file cùng tên có thay đổi (size hoặc thời gian sửa) không để tránh upload lại file không đổi
            const existingDriveFile = (preloadedFiles || []).find((f) => f.name === fileObj.name);
            if (existingDriveFile && Number(existingDriveFile.size || -1) === Number(fileObj.size || 0)) {
              const driveMs = new Date(existingDriveFile.modifiedTime || 0).getTime();
              const localMs = Number(fileObj.lastModified || 0);
              if (driveMs >= localMs - 2000) {
                doc.local_synced_size = fileObj.size || 0;
                doc.local_synced_mtime = localMs;
                doc.drive_synced_size = Number(existingDriveFile.size || fileObj.size || 0);
                doc.drive_synced_mtime = driveMs || localMs;
                if (existingDriveFile.md5Checksum) doc.drive_synced_md5 = existingDriveFile.md5Checksum;
                if (!doc.drive_file_id) doc.drive_file_id = existingDriveFile.id;
                await db.put('documents', doc);
                skippedAlreadySynced++;
                continue;
              }
            }

            const uploaded = await gdrive.uploadBinaryFile(
              fileObj.name,
              fileObj,
              fileObj.type || 'application/octet-stream',
              targetFolderId,
              preloadedFiles
            );

            if (uploaded && uploaded.webViewLink) {
              doc.drive_link = uploaded.webViewLink;
              doc.drive_file_id = uploaded.id;
              doc.local_synced_size = fileObj.size || 0;
              doc.local_synced_mtime = Number(fileObj.lastModified || 0);
              doc.drive_synced_size = Number(uploaded.size || fileObj.size || 0);
              doc.drive_synced_mtime = uploaded.modifiedTime ? new Date(uploaded.modifiedTime).getTime() : Date.now();
              if (uploaded.md5Checksum) doc.drive_synced_md5 = uploaded.md5Checksum;
              doc.updated_at = new Date().toISOString();
              await db.put('documents', doc);
              uploadedDocsCount++;
            }
          } catch (uploadErr) {
            const msg = String(uploadErr?.message || '');
            if (msg.includes('[401]')) {
              authExpiredDuringSync = true;
              gdrive.accessToken = null;
              sessionStorage.removeItem('maio_gdrive_token');
              sessionStorage.removeItem('maio_gdrive_token_exp');
            }
            failedDocs.push({ doc, error: msg });
          } finally {
            processedCount++;
            const pct = 8 + Math.round((processedCount / Math.max(1, totalToUpload)) * 78);
            setBgProgress(pct, `Đã xử lý ${processedCount}/${totalToUpload}: ${doc.doc_no || doc.title || doc.id}`);
          }
        }
      };

      if (totalToUpload > 0) {
        const workers = Array.from({ length: Math.min(CONCURRENCY, totalToUpload) }, () => worker());
        await Promise.all(workers);
      }

      if (uploadedDocsCount > 0) {
        setBgProgress(88, 'Đang cập nhật Link Drive vào Tab Hồ sơ & file CPMS...');
        await contractsManager.loadData();
        contractsManager.updateReminderBadge();
        if (this.currentView === 'cpms') {
          if (this.currentCpmsTab === 'reminder') {
            contractsManager.refreshReminderListAndDetail();
          } else if (this.currentCpmsTab === 'disbursements') {
            contractsManager.renderDisbursementsTab();
          } else if (this.currentCpmsTab === 'overview') {
            await this.updateDashboardStats();
          } else {
            contractsManager.render();
          }
        }
        await contractsManager.syncToLocalFile(false, { skipDriveUpload: true });
      }

      let cpmsSavedOnline = false;
      if (!authExpiredDuringSync && gdrive.isSignedIn()) {
        setBgProgress(94, 'Đang lưu MAIO_CPMS_Snapshot và file .cpms lên CPMS_Data...');
        try {
          await db.syncToGoogleDrive({
            projectId: curPrjId,
            targetProjectFolderId,
            cpmsFolderId,
          });
          const cpmsBuffer = await contractsManager.buildProjectCPMSBuffer(curPrjId);
          const cpmsFileName = contractsManager.activeFileHandle?.name || `MAIO_Data_${safePrjId}.cpms`;
          await gdrive.uploadBinaryFile(cpmsFileName, cpmsBuffer, 'application/octet-stream', cpmsFolderId);
          cpmsSavedOnline = true;
          if (curPrj) {
            curPrj.drive_synced = true;
            curPrj.drive_folder_name = targetFolderName;
            curPrj.drive_folder_id = targetProjectFolderId;
            curPrj.drive_synced_at = new Date().toISOString();
            await db.put('projects', curPrj);
          }
        } catch (cpmsErr) {
          console.warn('Lỗi lưu CPMS_Data lên Drive:', cpmsErr);
        }
      }

      if (!authExpiredDuringSync) {
        await this.refreshOnlineDriveProjects();
      }
      setBgProgress(100, authExpiredDuringSync ? 'Tạm dừng do hết phiên đăng nhập Drive!' : 'Đồng bộ hoàn tất!');
      contractsManager.updateProjectSelectorUI();
      contractsManager.renderProjectInfo();
      this.updateProjectSourceBadge();
      setTimeout(() => toast.remove(), 1200);

      const mergedFromOnline = this._pendingSyncReportExtra?.mergedFromOnline || 0;
      this._pendingSyncReportExtra = null;

      this.openDriveSyncReportModal({
        curPrjId,
        curPrj,
        targetFolderName,
        targetProjectFolderId,
        uploadedDocsCount,
        skippedAlreadySynced,
        missingDocs,
        failedDocs,
        cpmsSavedOnline,
        authExpiredDuringSync,
        pathCache,
        folderFilesCache,
        cpmsFolderId,
        mergedFromOnline,
      });
    } catch (err) {
      toast.remove();
      alert('Lỗi đồng bộ lên Google Drive: ' + err.message);
    }
  }

  /**
   * Đồng bộ & kiểm tra sai khác một hồ sơ đơn lẻ lên Google Drive ngay khi lưu form
   */
  async syncSingleDocumentToDrive(docData, explicitFileObj = null) {
    if (!docData || !gdrive.currentUser || gdrive.currentUser.isOffline) {
      return { status: 'offline' };
    }
    if (!gdrive.isSignedIn()) {
      const refreshed = await gdrive.trySilentRefreshToken();
      if (!refreshed || !gdrive.isSignedIn()) {
        contractsManager.showToast('Đã lưu hồ sơ ở Local. Phiên Google Drive đã hết hạn — hãy đăng nhập/đồng bộ lại để tải tệp lên Drive.', 'warning');
        return { status: 'offline' };
      }
    }

    let fileObj = explicitFileObj;
    const rawLocalPath = docData.local_link || (!String(docData.file_link || '').startsWith('http') ? docData.file_link : '');

    if (!fileObj && rawLocalPath) {
      if (!this.localDirectoryHandle && typeof db.getProjectDirHandle === 'function') {
        try {
          const savedDir = await db.getProjectDirHandle(docData.project_id || contractsManager.currentProjectId);
          if (savedDir) this.localDirectoryHandle = savedDir;
        } catch (_) {}
      }
      if (this.localDirectoryHandle) {
        try {
          let perm = typeof this.localDirectoryHandle.queryPermission === 'function'
            ? await this.localDirectoryHandle.queryPermission({ mode: 'read' })
            : 'granted';
          if (perm === 'prompt' && typeof this.localDirectoryHandle.requestPermission === 'function') {
            perm = await this.localDirectoryHandle.requestPermission({ mode: 'read' });
          }
          if (perm === 'granted') {
            const localIndex = await this.indexLocalFiles(this.localDirectoryHandle);
            const entry = this.matchLocalFileEntry(rawLocalPath, localIndex);
            if (entry) {
              fileObj = typeof entry.getFile === 'function' ? await entry.getFile() : entry;
            }
          }
        } catch (errIdx) {
          console.warn('Lỗi đọc file từ localDirectoryHandle:', errIdx);
        }
      }
    }

    try {
      const curPrjId = docData.project_id || contractsManager.currentProjectId || 'CHC1';
      const curPrj = (contractsManager.projects || []).find((p) => p.id === curPrjId);
      const safePrjId = String(curPrjId).replace(/[\/\\?%*:|"<>]/g, '_');
      const targetProjectFolderId =
        (await gdrive.findProjectFolderId(curPrj || { id: curPrjId })) ||
        (await gdrive.ensureFolderPath(['01_QuanLy_DuAn', `DuAn_${safePrjId}`]));
      const pathSegs = contractsManager.getDrivePathSegmentsForDoc(docData);
      const targetFolderId = await gdrive.ensureFolderPath(pathSegs, targetProjectFolderId);

      if (!fileObj) {
        if (rawLocalPath) {
          contractsManager.showToast('Đã tạo thư mục hồ sơ trên Drive. Hãy dùng nút "Duyệt file..." hoặc bấm Đồng bộ Drive để tải tệp lên!', 'info');
        }
        return { status: 'folder_only_no_local_file', targetFolderId };
      }

      contractsManager.showLocalSaveStatus(`Đang kiểm tra & đồng bộ "${fileObj.name}" lên Google Drive...`);
      const folderFiles = await gdrive.listFolderContents(targetFolderId);

      const existingDriveFile = (folderFiles || []).find(
        (f) => f.name === fileObj.name || (docData.drive_file_id && f.id === docData.drive_file_id)
      );
      const localSize = Number(fileObj.size || 0);
      const localMs = Number(fileObj.lastModified || 0);

      if (existingDriveFile) {
        const driveSize = Number(existingDriveFile.size || -1);
        const driveMs = existingDriveFile.modifiedTime ? new Date(existingDriveFile.modifiedTime).getTime() : 0;
        const isIdentical =
          driveSize === localSize &&
          (
            Math.abs(driveMs - localMs) <= 5000 ||
            (docData.local_synced_size === localSize && Math.abs(Number(docData.local_synced_mtime || 0) - localMs) <= 5000)
          );

        if (isIdentical) {
          docData.drive_link = existingDriveFile.webViewLink || `https://drive.google.com/file/d/${existingDriveFile.id}/view`;
          docData.drive_file_id = existingDriveFile.id;
          docData.local_synced_size = localSize;
          docData.local_synced_mtime = localMs;
          docData.drive_synced_size = driveSize;
          docData.drive_synced_mtime = driveMs;
          if (existingDriveFile.md5Checksum) docData.drive_synced_md5 = existingDriveFile.md5Checksum;
          await db.put('documents', docData);
          contractsManager.showLocalSaveStatus(`File "${fileObj.name}" đã khớp với Google Drive.`);
          return { status: 'unchanged', docData };
        }

        // Nếu file trên Drive mới hơn và thực sự có thay đổi (khác md5 / khác size / mới hơn mốc đã sync) -> hỏi xác nhận
        const driveChangedSinceSync = Boolean(
          (docData.drive_synced_md5 && existingDriveFile.md5Checksum && existingDriveFile.md5Checksum !== docData.drive_synced_md5) ||
          (docData.drive_synced_mtime && driveMs > Number(docData.drive_synced_mtime) + 5000) ||
          driveSize !== localSize
        );
        if (driveChangedSinceSync && driveMs > localMs + 5000 && typeof window.maioConfirm === 'function') {
          const wantOverwrite = await window.maioConfirm({
            title: 'Phát hiện sai khác giữa Local và Google Drive',
            message: `File "${fileObj.name}" trên Google Drive (cập nhật ${new Date(driveMs).toLocaleString('vi-VN')}) đang mới hơn file Local (${new Date(localMs).toLocaleString('vi-VN')}).`,
            subMessage: 'Bạn có muốn dùng file Local này để cập nhật đè lên Google Drive không?',
            confirmText: 'Cập nhật lên Drive',
            cancelText: 'Giữ bản Drive',
            confirmType: 'primary',
          });
          if (!wantOverwrite) {
            docData.drive_link = existingDriveFile.webViewLink || `https://drive.google.com/file/d/${existingDriveFile.id}/view`;
            docData.drive_file_id = existingDriveFile.id;
            await db.put('documents', docData);
            return { status: 'kept_drive', docData };
          }
        }
      }

      const uploaded = await gdrive.uploadBinaryFile(
        fileObj.name,
        fileObj,
        fileObj.type || 'application/octet-stream',
        targetFolderId,
        folderFiles
      );

      if (uploaded && uploaded.webViewLink) {
        docData.drive_link = uploaded.webViewLink;
        docData.drive_file_id = uploaded.id;
        docData.local_synced_size = localSize;
        docData.local_synced_mtime = localMs;
        docData.drive_synced_size = Number(uploaded.size || localSize);
        docData.drive_synced_mtime = uploaded.modifiedTime ? new Date(uploaded.modifiedTime).getTime() : Date.now();
        if (uploaded.md5Checksum) docData.drive_synced_md5 = uploaded.md5Checksum;
        docData.updated_at = new Date().toISOString();
        await db.put('documents', docData);
        await contractsManager.loadData();
        contractsManager.updateReminderBadge();
        if (this.currentView === 'cpms') {
          if (this.currentCpmsTab === 'reminder') {
            contractsManager.refreshReminderListAndDetail();
          } else if (this.currentCpmsTab === 'disbursements') {
            contractsManager.renderDisbursementsTab();
          } else if (this.currentCpmsTab === 'overview') {
            await this.updateDashboardStats();
          } else {
            contractsManager.render();
          }
        }
        await contractsManager.syncToLocalFile(false, { skipDriveUpload: true });
        contractsManager.showToast(`Đã tải lên & đồng bộ "${fileObj.name}" lên Google Drive!`, 'success');
        return { status: existingDriveFile ? 'updated' : 'uploaded', docData };
      }
      return { status: 'failed' };
    } catch (err) {
      console.warn('Lỗi đồng bộ hồ sơ đơn lẻ lên Drive:', err);
      contractsManager.showToast(`Đã lưu hồ sơ ở Local, nhưng chưa tải lên Drive được: ${err.message}`, 'warning');
      return { status: 'error', error: err.message };
    }
  }

  /**
   * Kiểm tra nhanh trạng thái đồng bộ giữa file Local và file Google Drive khi người dùng vào xem 1 hồ sơ
   */
  async checkSingleDocumentSyncStatus(doc) {
    if (!doc) return { status: 'no_files', message: '' };
    if (!gdrive.currentUser || gdrive.currentUser.isOffline || !gdrive.isSignedIn()) {
      return { status: 'offline', message: 'Chưa kết nối Google Drive để kiểm tra đồng bộ' };
    }

    const rawLocalPath = doc.local_link || (!String(doc.file_link || '').startsWith('http') ? doc.file_link : '');
    const rawDriveUrl = String(doc.drive_link || (String(doc.file_link || '').startsWith('http') ? doc.file_link : '')).trim();
    const isDriveUrl = /https?:\/\/(drive|docs)\.google\.com\//i.test(rawDriveUrl);

    const extractDriveId = (u) => {
      const m1 = String(u || '').match(/\/d\/([a-zA-Z0-9_-]+)/);
      if (m1) return m1[1];
      const m2 = String(u || '').match(/[?&]id=([a-zA-Z0-9_-]+)/);
      return m2 ? m2[1] : '';
    };
    const driveId = doc.drive_file_id || (isDriveUrl ? extractDriveId(rawDriveUrl) : '');
    if (!rawLocalPath && !driveId) {
      return { status: 'no_files', message: 'Hồ sơ chưa gắn tệp Local hay Drive' };
    }

    // 1. Lấy file Local (chỉ đọc ngầm nếu đã có quyền read, không bật popup hỏi)
    let localFile = null;
    if (rawLocalPath) {
      try {
        if (!this.localDirectoryHandle && typeof db.getProjectDirHandle === 'function') {
          const savedDir = await db.getProjectDirHandle(doc.project_id || contractsManager.currentProjectId);
          if (savedDir) this.localDirectoryHandle = savedDir;
        }
        if (this.localDirectoryHandle) {
          const perm = typeof this.localDirectoryHandle.queryPermission === 'function'
            ? await this.localDirectoryHandle.queryPermission({ mode: 'read' })
            : 'granted';
          if (perm === 'granted') {
            const now = Date.now();
            const useCache = this._localIndexCache &&
              this._localIndexCache.dir === this.localDirectoryHandle &&
              now - this._localIndexCache.at < 20000;
            const localIndex = useCache
              ? this._localIndexCache.index
              : await this.indexLocalFiles(this.localDirectoryHandle).then((idx) => {
                  this._localIndexCache = { dir: this.localDirectoryHandle, index: idx, at: Date.now() };
                  return idx;
                });
            const entry = this.matchLocalFileEntry(rawLocalPath, localIndex);
            if (entry) {
              localFile = typeof entry.getFile === 'function' ? await entry.getFile() : entry;
            }
          }
        }
      } catch (_) {}
    }

    // 2. Lấy metadata file trên Drive
    let driveFile = driveId ? await gdrive.getFileMeta(driveId) : null;
    let recovered = false;
    if (!driveFile && rawLocalPath) {
      const baseName = contractsManager.getBaseName(rawLocalPath).trim();
      if (baseName) {
        const found = await gdrive.findFilesByNames([baseName]);
        if (found && found.length > 0) {
          driveFile = found[0];
          const resolvedLink = driveFile.webViewLink || `https://drive.google.com/file/d/${driveFile.id}/view`;
          doc.drive_link = resolvedLink;
          doc.drive_file_id = driveFile.id;
          await db.put('documents', doc);
          recovered = true;
        }
      }
    }

    if (!driveFile && rawLocalPath) {
      return {
        status: 'missing_on_drive',
        message: 'Chưa có tệp trên Google Drive (cần tải lên)',
        localFile,
      };
    }

    if (driveFile && !localFile) {
      return {
        status: recovered ? 'recovered_drive' : 'drive_only',
        message: recovered
          ? `Đã tìm thấy & khôi phục Link Drive (${new Date(driveFile.modifiedTime).toLocaleString('vi-VN')})`
          : `Đã có trên Drive (${new Date(driveFile.modifiedTime).toLocaleString('vi-VN')})`,
        driveFile,
        recovered,
      };
    }

    if (driveFile && localFile) {
      const localSize = Number(localFile.size || 0);
      const localMs = Number(localFile.lastModified || 0);
      const driveSize = Number(driveFile.size || -1);
      const driveMs = driveFile.modifiedTime ? new Date(driveFile.modifiedTime).getTime() : 0;
      const driveMd5 = driveFile.md5Checksum || '';

      const localUnchangedSinceSync = Boolean(
        doc.local_synced_size !== undefined &&
        doc.local_synced_mtime !== undefined &&
        Number(doc.local_synced_size) === localSize &&
        Math.abs(Number(doc.local_synced_mtime) - localMs) <= 5000
      );
      const driveUnchangedSinceSync = Boolean(
        (doc.drive_synced_md5 && driveMd5 && doc.drive_synced_md5 === driveMd5) ||
        (doc.drive_synced_mtime && Math.abs(Number(doc.drive_synced_mtime) - driveMs) <= 5000 && Number(doc.drive_synced_size || driveSize) === driveSize)
      );

      // 1. Nếu cả Local và Drive đều không đổi kể từ lần đồng bộ gần nhất (hoặc cùng size + cùng md5/mtime) -> Đã đồng bộ
      if (
        (localUnchangedSinceSync && (driveUnchangedSinceSync || driveSize === localSize)) ||
        (driveSize === localSize && Math.abs(driveMs - localMs) <= 5000)
      ) {
        return {
          status: 'synced',
          message: `Đã đồng bộ Local ↔ Drive (${(localSize / 1024).toFixed(0)} KB)`,
          driveFile,
          localFile,
          recovered,
        };
      }

      // 2. Nếu file Local bị sửa sau lần đồng bộ (hoặc mới hơn Drive)
      if (
        (doc.local_synced_mtime && (localMs > Number(doc.local_synced_mtime) + 5000 || localSize !== Number(doc.local_synced_size))) ||
        localMs > driveMs + 5000
      ) {
        return {
          status: 'local_newer',
          message: `File Local mới hơn / đã chỉnh sửa (${new Date(localMs).toLocaleString('vi-VN')})`,
          driveFile,
          localFile,
          recovered,
        };
      }

      // 3. Nếu file trên Drive thực sự thay đổi (khác md5 / khác size / mới hơn mốc drive_synced_mtime)
      if (
        driveSize !== localSize ||
        (doc.drive_synced_md5 && driveMd5 && driveMd5 !== doc.drive_synced_md5) ||
        (doc.drive_synced_mtime && driveMs > Number(doc.drive_synced_mtime) + 5000)
      ) {
        return {
          status: 'drive_newer',
          message: `File trên Drive mới hơn Local (${new Date(driveMs).toLocaleString('vi-VN')})`,
          driveFile,
          localFile,
          recovered,
        };
      }

      // 4. Trường hợp file cũ chưa từng lưu mốc sync nhưng cùng dung lượng -> coi như khớp dung lượng
      return {
        status: 'synced',
        message: `Đã khớp dung lượng Local ↔ Drive (${(localSize / 1024).toFixed(0)} KB)`,
        driveFile,
        localFile,
        recovered,
      };
    }

    return { status: 'no_files', message: '' };
  }

  /**
   * Hiển thị Modal Báo cáo Kết quả Đồng bộ & cho phép tải bù ngay các file thiếu
   */
  openDriveSyncReportModal(report) {
    document.getElementById('drive-sync-report-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'drive-sync-report-modal';
    modal.className = 'modal-overlay';

    const {
      curPrjId,
      curPrj,
      targetFolderName,
      targetProjectFolderId,
      uploadedDocsCount,
      skippedAlreadySynced,
      missingDocs,
      failedDocs,
      cpmsSavedOnline,
      authExpiredDuringSync,
      cpmsFolderId,
      mergedFromOnline = 0,
    } = report;

    modal.innerHTML = `
      <div class="modal-container" style="max-width: 620px;">
        <div class="modal-header">
          <h2 style="font-size: 1.08rem; font-weight: 700; display: flex; align-items: center; gap: 8px;">
            <i class="fa-solid ${authExpiredDuringSync ? 'fa-triangle-exclamation' : 'fa-circle-check'}" style="color: ${authExpiredDuringSync ? '#d97706' : '#16a34a'};"></i>
            Báo cáo Kết quả Đồng bộ Google Drive
          </h2>
          <button type="button" id="btn-close-sync-report" class="button button-outline" style="padding: 4px 10px;">
            <i class="fa-solid fa-xmark"></i>
          </button>
        </div>
        <div class="modal-body" style="padding: 16px 20px; font-size: 0.85rem;">
          <div style="background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 10px 14px; margin-bottom: 12px;">
            <div><strong>Dự án:</strong> ${curPrj?.name || curPrjId}</div>
            <div><strong>Thư mục Drive:</strong> <code>MAIO_Data / 01_QuanLy_DuAn / ${targetFolderName}</code></div>
            <div><strong>Dữ liệu CPMS_Data:</strong> ${cpmsSavedOnline ? '<span style="color: #166534; font-weight: 600;">Đã cập nhật Snapshot & .cpms</span>' : '<span style="color: #dc2626;">Chưa cập nhật được do gián đoạn kết nối</span>'}</div>
          </div>

          <div style="display: grid; grid-template-columns: repeat(${mergedFromOnline > 0 ? 4 : 3}, 1fr); gap: 8px; margin-bottom: 12px; text-align: center;">
            ${mergedFromOnline > 0 ? `
            <div style="background: #f5f3ff; border: 1px solid #ddd6fe; border-radius: 6px; padding: 8px;">
              <div style="font-size: 1.15rem; font-weight: 800; color: #6d28d9;">${mergedFromOnline}</div>
              <div style="font-size: 0.74rem; color: #5b21b6;">Gộp từ Online</div>
            </div>
            ` : ''}
            <div style="background: #f0fdf4; border: 1px solid #bbf7d0; border-radius: 6px; padding: 8px;">
              <div style="font-size: 1.15rem; font-weight: 800; color: #15803d;">${uploadedDocsCount}</div>
              <div style="font-size: 0.74rem; color: #166534;">Đã tải lên mới</div>
            </div>
            <div style="background: #eff6ff; border: 1px solid #bfdbfe; border-radius: 6px; padding: 8px;">
              <div style="font-size: 1.15rem; font-weight: 800; color: #1d4ed8;">${skippedAlreadySynced}</div>
              <div style="font-size: 0.74rem; color: #1e40af;">Đã có sẵn Link</div>
            </div>
            <div style="background: #fffbeb; border: 1px solid #fde68a; border-radius: 6px; padding: 8px;">
              <div style="font-size: 1.15rem; font-weight: 800; color: #b45309;">${missingDocs.length + failedDocs.length}</div>
              <div style="font-size: 0.74rem; color: #92400e;">Chưa tìm thấy / Lỗi</div>
            </div>
          </div>

          ${
            authExpiredDuringSync
              ? `<div style="background: #fef2f2; border: 1px solid #fecaca; color: #b91c1c; border-radius: 6px; padding: 10px 12px; margin-bottom: 12px;">
                  <strong>Phiên đăng nhập Google Drive đã hết hạn giữa chừng!</strong> Tiến độ ${uploadedDocsCount} hồ sơ vừa tải lên đã được lưu. Hãy bấm <strong>Đăng nhập lại Google Drive</strong> và bấm Đồng bộ lại để tải tiếp phần còn lại.
                </div>`
              : ''
          }

          ${
            missingDocs.length > 0
              ? `<div>
                  <div style="font-weight: 600; color: #b45309; margin-bottom: 4px;">
                    Danh sách ${missingDocs.length} hồ sơ chưa tìm thấy file trên máy tính (có thể tải bù từng file):
                  </div>
                  <div class="missing-doc-list">
                    ${missingDocs
                      .map(
                        (d) => `
                      <div class="missing-doc-item" data-missing-row="${d.id}">
                        <div class="missing-doc-info">
                          <div><strong>${d.doc_no || d.id}</strong> — ${d.title || d.name || ''}</div>
                          <div class="missing-doc-path">${d.local_link}</div>
                        </div>
                        <button type="button" class="button button-outline button-sm btn-upload-missing-single" data-doc-id="${d.id}" style="flex-shrink: 0; font-size: 0.72rem; padding: 3px 8px;">
                          <i class="fa-solid fa-upload"></i> Tải bù
                        </button>
                      </div>
                    `
                      )
                      .join('')}
                  </div>
                </div>`
              : ''
          }

          ${
            failedDocs.length > 0
              ? `<div style="margin-top: 10px; font-size: 0.78rem; color: #dc2626;">
                  <strong>${failedDocs.length} hồ sơ gặp lỗi khi upload:</strong> ${failedDocs[0]?.error || ''}
                </div>`
              : ''
          }

          <div style="display: flex; justify-content: flex-end; gap: 8px; padding-top: 12px; margin-top: 12px; border-top: 1px solid #e2e8f0;">
            ${
              authExpiredDuringSync
                ? `<button type="button" id="btn-report-reauth-drive" class="button button-primary"><i class="fa-brands fa-google"></i> Đăng nhập lại & Chạy tiếp</button>`
                : ''
            }
            <button type="button" id="btn-ok-sync-report" class="button button-outline">Đóng</button>
          </div>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelector('#btn-close-sync-report')?.addEventListener('click', close);
    modal.querySelector('#btn-ok-sync-report')?.addEventListener('click', close);

    modal.querySelector('#btn-report-reauth-drive')?.addEventListener('click', () => {
      close();
      this.pendingSyncAction = 'to-drive';
      gdrive.signIn();
    });

    modal.querySelectorAll('.btn-upload-missing-single').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const docId = btn.getAttribute('data-doc-id');
        const doc = missingDocs.find((d) => d.id === docId);
        if (!doc || !('showOpenFilePicker' in window)) return;
        try {
          const [fh] = await window.showOpenFilePicker({ multiple: false });
          if (!fh) return;
          btn.disabled = true;
          btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i>';
          const fileObj = await fh.getFile();
          const pathSegs = contractsManager.getDrivePathSegmentsForDoc(doc);
          const folderId = await gdrive.ensureFolderPath(pathSegs, targetProjectFolderId);
          const uploaded = await gdrive.uploadBinaryFile(fileObj.name, fileObj, fileObj.type || 'application/octet-stream', folderId);
          if (uploaded && uploaded.webViewLink) {
            doc.drive_link = uploaded.webViewLink;
            doc.drive_file_id = uploaded.id;
            doc.updated_at = new Date().toISOString();
            await db.put('documents', doc);
            await contractsManager.loadData();
            contractsManager.render();
            await contractsManager.syncToLocalFile(false, { skipDriveUpload: true });
            await db.syncToGoogleDrive({ projectId: curPrjId, targetProjectFolderId, cpmsFolderId });
            const cpmsBuffer = await contractsManager.buildProjectCPMSBuffer(curPrjId);
            await gdrive.uploadBinaryFile(contractsManager.activeFileHandle?.name || `MAIO_Data_${curPrjId}.cpms`, cpmsBuffer, 'application/octet-stream', cpmsFolderId);
            btn.outerHTML = '<span style="color: #16a34a; font-weight: 600;"><i class="fa-solid fa-check"></i> Đã tải</span>';
          }
        } catch (e) {
          if (e.name !== 'AbortError') {
            alert('Lỗi tải bù file: ' + e.message);
            btn.disabled = false;
            btn.innerHTML = '<i class="fa-solid fa-upload"></i> Tải bù';
          }
        }
      });
    });
  }

  /**
   * Đồng bộ dữ liệu từ Google Drive về máy tính & Cập nhật lại đường dẫn hồ sơ local
   */
  async handleSyncFromDrive() {
    const btn = document.getElementById('btn-sync-from-drive');
    const origHtml = btn ? btn.innerHTML : '';
    try {
      if (btn) {
        btn.disabled = true;
        btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Đang tải về...';
      }

      // 1. Quét tìm các snapshot trên Drive
      const snapshots = await gdrive.listProjectSnapshots();
      if (!snapshots || snapshots.length === 0) {
        alert('Chưa tìm thấy bản sao lưu dự án (MAIO_CPMS_Snapshot_*.json) nào trên Google Drive của bạn.');
        return;
      }

      // 2. Xác định snapshot cần nạp
      let targetFile = snapshots[0];
      const curPrjId = contractsManager.currentProjectId;
      if (curPrjId) {
        const matched = snapshots.find((s) => s.name.includes(`_${curPrjId}.json`));
        if (matched) targetFile = matched;
      }

      if (snapshots.length > 1) {
        const optionsList = snapshots.map((s, idx) => `${idx + 1}. ${s.name}`).join('\n');
        const chosen = prompt(`Tìm thấy ${snapshots.length} bản sao lưu trên Drive:\n\n${optionsList}\n\nNhập số thứ tự file bạn muốn đồng bộ về máy:`, '1');
        if (!chosen) return;
        const idx = parseInt(chosen, 10) - 1;
        if (snapshots[idx]) targetFile = snapshots[idx];
      }

      // 3. Cho phép chọn thư mục máy tính để lưu hồ sơ tài liệu
      let selectedDirHandle = this.localDirectoryHandle;
      let selectedDirName = selectedDirHandle ? selectedDirHandle.name : '';

      if ('showDirectoryPicker' in window) {
        const confirmPickDir = await (window.maioConfirm
          ? window.maioConfirm({
              title: 'Chọn thư mục lưu trữ trên máy tính',
              message: 'Bạn có muốn chọn thư mục trên máy tính để tải cây thư mục hồ sơ từ Drive về và cập nhật lại đường dẫn Local trong CPMS không?',
              confirmText: 'Chọn thư mục',
              cancelText: 'Bỏ qua',
              confirmType: 'primary',
            })
          : Promise.resolve(confirm('Bạn có muốn chọn thư mục trên máy tính để đồng bộ cây thư mục hồ sơ về không?')));
        if (confirmPickDir) {
          try {
            selectedDirHandle = await window.showDirectoryPicker();
            this.localDirectoryHandle = selectedDirHandle;
            selectedDirName = selectedDirHandle.name;
          } catch (e) {
            if (e.name !== 'AbortError') console.warn('Lỗi chọn thư mục:', e);
          }
        }
      }

      // 4. Đọc nội dung snapshot từ Drive và import vào DB
      const snapshotData = await gdrive.readJsonFile(targetFile.id);
      await db.importSnapshot(snapshotData);

      // 5. Cập nhật lại đường dẫn local cho các hồ sơ tài liệu theo thư mục đã chọn
      const prjId = snapshotData.projects?.[0]?.id || curPrjId || 'CHC1';
      let updatedDocCount = 0;
      if (selectedDirName) {
        updatedDocCount = await contractsManager.updateDocumentLocalPaths(selectedDirName, prjId);
      }

      // 6. Tải cây hồ sơ trên Drive về local nếu có thư mục local đã chọn
      if (selectedDirHandle) {
        try {
          const prjFolderId = await gdrive.ensureFolderPath(['01_QuanLy_DuAn', `DuAn_${prjId}`]);
          if (prjFolderId) {
            const prjSubHandle = await selectedDirHandle.getDirectoryHandle(`DuAn_${prjId}`, { create: true });
            await gdrive.downloadDriveFolderToLocal(prjFolderId, prjSubHandle);
          }
        } catch (e) {
          console.warn('Lỗi tải cây thư mục từ Drive về máy:', e);
        }
      }

      // 7. Reload lại dữ liệu CPMS & Dashboard
      await contractsManager.loadData();
      contractsManager.render();
      await this.updateDashboardStats();

      const dirMsg = selectedDirName
        ? `\n- Thư mục lưu trữ: ${selectedDirName}\n- Đã cập nhật lại đường dẫn ${updatedDocCount} hồ sơ tài liệu theo thư mục mới.`
        : '';
      alert(`Đã đồng bộ thành công dữ liệu dự án từ Google Drive về máy!${dirMsg}`);
    } catch (err) {
      alert('Lỗi đồng bộ từ Google Drive về máy: ' + err.message);
    } finally {
      if (btn) {
        btn.disabled = false;
        btn.innerHTML = origHtml;
      }
    }
  }

  updateGoogleDriveUI(user) {
    const headerLoginBtn = document.getElementById('btn-header-login');
    const headerUserStatus = document.getElementById('header-user-status');
    const headerUserAvatarIcon = document.getElementById('header-user-avatar-icon');
    const headerUserName = document.getElementById('header-user-name');
    const testSyncBtn = document.getElementById('btn-test-sync');

    const mobileDrawerLoginBtn = document.getElementById('btn-mobile-drawer-login-gdrive');
    const mobileDrawerAuthBadge = document.getElementById('mobile-drawer-auth-badge');
    const mobileDrawerLogoutBtn = document.getElementById('btn-mobile-drawer-logout');
    const mobileDrawerAuthIcon = document.getElementById('mobile-drawer-auth-icon');
    const mobileDrawerAuthText = document.getElementById('mobile-drawer-auth-text');

    if (user && !user.isOffline) {
      // Đã kết nối Google Drive: Ẩn nút Đăng nhập, hiện Email + nút Đăng xuất
      headerLoginBtn?.classList.add('hidden');
      headerUserStatus?.classList.remove('hidden');
      mobileDrawerLoginBtn?.classList.add('hidden');
      mobileDrawerAuthBadge?.classList.remove('hidden');
      mobileDrawerLogoutBtn?.classList.remove('hidden');

      if (headerUserAvatarIcon) headerUserAvatarIcon.className = 'fa-brands fa-google';
      if (headerUserName) headerUserName.textContent = user.email || user.name || 'Drive';
      if (mobileDrawerAuthIcon) mobileDrawerAuthIcon.className = 'fa-brands fa-google';
      if (mobileDrawerAuthText) mobileDrawerAuthText.textContent = user.email || user.name || 'Drive';
      if (testSyncBtn) testSyncBtn.disabled = false;
    } else {
      // Chế độ làm việc Local mặc định: Hiện nút Đăng nhập Google Drive, bỏ nút Thoát
      headerLoginBtn?.classList.remove('hidden');
      headerUserStatus?.classList.add('hidden');
      mobileDrawerLoginBtn?.classList.remove('hidden');
      mobileDrawerAuthBadge?.classList.add('hidden');
      mobileDrawerLogoutBtn?.classList.add('hidden');
      if (testSyncBtn) testSyncBtn.disabled = true;
    }

    this.updateProjectSourceBadge();
    this.updateProfileView(user);
  }

  /**
   * Lấy danh sách dự án Online trên Google Drive để hiển thị chung trong danh sách dự án
   */
  async refreshOnlineDriveProjects(allowSilentPopup = false) {
    const email = gdrive.currentUser?.email || '';
    const cacheKey = email ? `maio_online_projects_cache_${email}` : '';

    if (!gdrive.currentUser || gdrive.currentUser.isOffline) {
      this.onlineDriveProjects = [];
      return [];
    }

    if (!gdrive.isSignedIn()) {
      const refreshed = allowSilentPopup ? await gdrive.trySilentRefreshToken() : false;
      if (!refreshed || !gdrive.isSignedIn()) {
        // Giữ lại danh sách dự án Online đã biết của tài khoản Google này khi token vừa hết hạn sau reload
        if (cacheKey) {
          try {
            const cached = JSON.parse(localStorage.getItem(cacheKey) || '[]');
            if (Array.isArray(cached) && cached.length > 0) {
              this.onlineDriveProjects = cached;
              return this.onlineDriveProjects;
            }
          } catch (_) {}
        }
        this.onlineDriveProjects = [];
        return [];
      }
    }
    try {
      this.onlineDriveProjects = await gdrive.listOnlineProjects();
      if (cacheKey && Array.isArray(this.onlineDriveProjects)) {
        try {
          localStorage.setItem(cacheKey, JSON.stringify(this.onlineDriveProjects));
        } catch (_) {}
      }
      return this.onlineDriveProjects;
    } catch (e) {
      console.warn('Lỗi lấy danh sách dự án Online trên Drive:', e);
      if (cacheKey) {
        try {
          const cached = JSON.parse(localStorage.getItem(cacheKey) || '[]');
          if (Array.isArray(cached)) {
            this.onlineDriveProjects = cached;
            return this.onlineDriveProjects;
          }
        } catch (_) {}
      }
      return [];
    }
  }

  /**
   * Mở một dự án Online từ Google Drive (tải snapshot hoặc .cpms về IndexedDB & giữ local_root_path riêng của máy)
   */
  async openOnlineDriveProject(fileId, projectId) {
    if (!fileId) return;
    if (!gdrive.isSignedIn()) {
      const refreshed = await gdrive.trySilentRefreshToken();
      if (!refreshed) return;
    }
    try {
      contractsManager.showLocalSaveStatus('Đang tải dữ liệu dự án từ Google Drive...');
      const matchedItem = (this.onlineDriveProjects || []).find((o) => o.fileId === fileId || o.cpmsFileId === fileId || (projectId && o.projectId === projectId));
      let targetId = projectId;
      const preferCpms = Boolean(matchedItem?.cpmsFileId || matchedItem?.sourceType === 'cpms');

      if (preferCpms) {
        const blob = await gdrive.downloadBlobFile(matchedItem.cpmsFileId || fileId);
        const fileObj = new File([blob], matchedItem.cpmsFileName || matchedItem.fileName || `${projectId}.cpms`);
        const { CPMSImporterExporter } = await import('./core/cpms-importer.js?v=7.3');
        const result = await CPMSImporterExporter.importCPMSFile(fileObj);
        result.projectData.data_origin = 'online';
        result.projectData.source = 'drive_sync';
        result.projectData.drive_synced = true;
        result.projectData.sync_schema_version = '7.1';
        result.projectData.drive_synced_at = matchedItem?.modifiedTime || '';
        result.projectData.drive_cpms_synced_at = matchedItem?.cpmsModifiedTime || matchedItem?.modifiedTime || '';
        result.projectData.linked_online_file_id = matchedItem?.cpmsFileId || fileId;
        const prevDocsBeforeOpen = await db.getAll('documents');
        const prevHistOpenMap = new Map(
          (prevDocsBeforeOpen || [])
            .filter((pd) => Array.isArray(pd.process_history) && pd.process_history.length > 0)
            .map((pd) => [pd.id, pd.process_history])
        );
        const prevCsOpenMap = new Map(
          (prevDocsBeforeOpen || [])
            .filter((pd) => pd.commentSheet && typeof pd.commentSheet === 'object')
            .map((pd) => [pd.id, pd.commentSheet])
        );
        const prevTrOpenMap = new Map(
          (prevDocsBeforeOpen || [])
            .filter((pd) => pd.transmittalSheet && typeof pd.transmittalSheet === 'object')
            .map((pd) => [pd.id, pd.transmittalSheet])
        );
        await db.put('projects', result.projectData);
        for (const c of (result.contracts || [])) await db.put('contracts', c);
        for (const p of (result.payments || [])) await db.put('payments', p);
        for (const d of (result.documents || [])) {
          if ((!Array.isArray(d.process_history) || d.process_history.length === 0) && prevHistOpenMap.has(d.id)) {
            d.process_history = prevHistOpenMap.get(d.id);
          }
          if (!d.commentSheet && prevCsOpenMap.has(d.id)) {
            d.commentSheet = prevCsOpenMap.get(d.id);
          }
          if (!d.transmittalSheet && prevTrOpenMap.has(d.id)) {
            d.transmittalSheet = prevTrOpenMap.get(d.id);
          }
          await db.put('documents', d);
        }
        targetId = result.projectData.id;
      } else {
        const snapshotData = await gdrive.readJsonFile(fileId);
        await db.importSnapshot(snapshotData);
        targetId = projectId || snapshotData.active_project || snapshotData.data?.projects?.[0]?.id;
      }

      let restoredHandle = null;
      if (targetId) {
        const allPrjs = await db.getAll('projects');
        const prj = allPrjs.find((p) => p.id === targetId);
        restoredHandle = typeof db.getProjectFileHandle === 'function'
          ? await db.getProjectFileHandle(targetId)
          : null;
        if (prj) {
          prj.data_origin = 'online';
          prj.source = 'drive_sync';
          prj.drive_synced = true;
          prj.online_unlinked = false;
          prj.sync_schema_version = '7.1';
          if (matchedItem?.modifiedTime) prj.drive_synced_at = matchedItem.modifiedTime;
          prj.linked_online_file_id = fileId;
          const prevLinked = Array.isArray(prj.linked_online_file_ids) ? prj.linked_online_file_ids : [];
          prj.linked_online_file_ids = Array.from(new Set([...prevLinked, fileId, projectId].filter(Boolean)));
          if (!restoredHandle) {
            prj.source_filename = '';
          }
          await db.put('projects', prj);
        }
        contractsManager.currentProjectId = targetId;
      }
      contractsManager.activeFileHandle = restoredHandle || null;
      await contractsManager.loadData();
      contractsManager.render();
      if (contractsManager.activeFileHandle) {
        await contractsManager.syncToLocalFile(false, { skipDriveUpload: true });
      }
      await this.updateDashboardStats();
      this.updateProjectSourceBadge();
      contractsManager.showLocalSaveStatus('Đã mở dự án từ Google Drive Online!');
    } catch (err) {
      window.maioAlert?.(`Không thể mở dự án từ Google Drive: ${err.message}`);
    }
  }

  /**
   * Kiểm tra xem trên Google Drive có bản cập nhật mới hơn bản trên máy tính không
   */
  /**
   * Tự động ưu tiên kiểm tra và đồng bộ dữ liệu Online mới nhất từ Google Drive về máy (và đồng bộ file .cpms local nếu có)
   */
  async checkDriveProjectUpdates(projectId, { force = false, allowPopupRefresh = false, forcePull = false } = {}) {
    if (!projectId || !gdrive.currentUser || gdrive.currentUser.isOffline || this._isCheckingDriveUpdate) return;
    const now = Date.now();
    if (!force && this._lastDriveCheckAt && now - this._lastDriveCheckAt < 15000) return;
    this._lastDriveCheckAt = now;
    this._isCheckingDriveUpdate = true;

    try {
      // Không tự gọi GIS requestAccessToken({ prompt: '' }) khi quay lại tab vì sẽ làm chớp popup Google OAuth2
      if (!gdrive.isSignedIn()) {
        if (!allowPopupRefresh) return;
        const refreshed = await gdrive.trySilentRefreshToken();
        if (!refreshed || !gdrive.isSignedIn()) {
          contractsManager.showToast?.('Phiên Google Drive đã hết hạn, vui lòng đăng nhập lại để đồng bộ dữ liệu Online mới nhất.', 'warning');
          return;
        }
      }

      const onlineList = await this.refreshOnlineDriveProjects(allowPopupRefresh);
      const curPrj = (contractsManager.projects || []).find((p) => p.id === projectId);
      if (!curPrj) return;

      const linkedIds = new Set([
        projectId,
        curPrj.linked_online_file_id,
        ...(Array.isArray(curPrj.linked_online_file_ids) ? curPrj.linked_online_file_ids : []),
      ].filter(Boolean));
      const curCode = String(curPrj.code || '').trim().toUpperCase();
      let matched = onlineList.find((item) => linkedIds.has(item.projectId) || linkedIds.has(item.fileId) || linkedIds.has(item.cpmsFileId));
      if (!matched && curCode) {
        matched = onlineList.find((item) => String(item.projectCode || '').trim().toUpperCase() === curCode);
      }
      if (!matched && onlineList.length === 1 && (contractsManager.projects || []).length === 1) {
        matched = onlineList[0];
      }

      const driveMs = matched?.modifiedTime ? new Date(matched.modifiedTime).getTime() : 0;
      const cpmsMs = matched?.cpmsModifiedTime ? new Date(matched.cpmsModifiedTime).getTime() : driveMs;
      const effectiveDriveMs = Math.max(driveMs, cpmsMs);
      const localMs = new Date(curPrj.updated_at || curPrj.source_file_updated || curPrj.created_at || 0).getTime();
      const driveAppearsNewer = Boolean(
        matched && (
          effectiveDriveMs > localMs + 1000 ||
          (curPrj.drive_synced_at && matched.modifiedTime && curPrj.drive_synced_at !== matched.modifiedTime && effectiveDriveMs >= localMs)
        )
      );

      if (curPrj.pending_drive_sync && !driveAppearsNewer && !forcePull) {
        try {
          await contractsManager.saveProjectCPMSOnline();
          return;
        } catch (pushErr) {
          console.warn('Không thể đẩy thay đổi Local đang chờ lên Drive:', pushErr);
        }
      }

      if (!matched || !matched.modifiedTime) return;

      // Drive (.cpms) luôn là nguồn dữ liệu online mặc định khi đã đăng nhập Google Drive
      const needsSchemaUpgrade = curPrj.sync_schema_version !== '7.1';
      const needsOnlineSwitch = curPrj.data_origin !== 'online';
      const cpmsStampChanged = Boolean(matched.cpmsFileId && curPrj.drive_cpms_synced_at !== (matched.cpmsModifiedTime || matched.modifiedTime));
      const shouldPullFromDrive = forcePull
        ? (needsSchemaUpgrade || needsOnlineSwitch || cpmsStampChanged || effectiveDriveMs > localMs + 1000 || curPrj.drive_synced_at !== matched.modifiedTime)
        : (needsSchemaUpgrade || needsOnlineSwitch || cpmsStampChanged || effectiveDriveMs > localMs + 3000);

      if (shouldPullFromDrive) {
        if (matched.cpmsFileId) {
          const blob = await gdrive.downloadBlobFile(matched.cpmsFileId);
          const fileObj = new File([blob], matched.cpmsFileName || matched.fileName || `${projectId}.cpms`);
          const { CPMSImporterExporter } = await import('./core/cpms-importer.js?v=7.3');
          const result = await CPMSImporterExporter.importCPMSFile(fileObj);
          const [prevContracts, prevPayments, prevDocs] = await Promise.all([
            db.getAll('contracts'),
            db.getAll('payments'),
            db.getAll('documents'),
          ]);
          const prevHistMap = new Map(
            (prevDocs || [])
              .filter((pd) => Array.isArray(pd.process_history) && pd.process_history.length > 0)
              .map((pd) => [pd.id, pd.process_history])
          );
          const prevCsMap = new Map(
            (prevDocs || [])
              .filter((pd) => pd.commentSheet && typeof pd.commentSheet === 'object')
              .map((pd) => [pd.id, pd.commentSheet])
          );
          const prevTrMap = new Map(
            (prevDocs || [])
              .filter((pd) => pd.transmittalSheet && typeof pd.transmittalSheet === 'object')
              .map((pd) => [pd.id, pd.transmittalSheet])
          );
          result.projectData.data_origin = 'online';
          result.projectData.source = 'drive_sync';
          result.projectData.drive_synced = true;
          result.projectData.pending_drive_sync = false;
          result.projectData.sync_schema_version = '7.1';
          result.projectData.drive_synced_at = matched.modifiedTime;
          result.projectData.drive_cpms_synced_at = matched.cpmsModifiedTime || matched.modifiedTime;
          result.projectData.linked_online_file_id = matched.cpmsFileId || matched.fileId;
          result.projectData.updated_at = matched.modifiedTime;
          await db.put('projects', result.projectData);
          if (result.projectData.id) contractsManager.currentProjectId = result.projectData.id;

          // Xóa các bản ghi thuộc dự án này đã bị xóa trên Drive để đồng bộ chính xác giữa các thiết bị
          const newContractIds = new Set((result.contracts || []).map((c) => c.id));
          const newPaymentIds = new Set((result.payments || []).map((p) => p.id));
          const newDocIds = new Set((result.documents || []).map((d) => d.id));
          for (const oc of (prevContracts || [])) {
            if (oc.project_id === projectId && !newContractIds.has(oc.id)) await db.delete('contracts', oc.id);
          }
          for (const op of (prevPayments || [])) {
            if (op.project_id === projectId && !newPaymentIds.has(op.id)) await db.delete('payments', op.id);
          }
          for (const od of (prevDocs || [])) {
            if (od.project_id === projectId && !newDocIds.has(od.id)) await db.delete('documents', od.id);
          }

          for (const c of (result.contracts || [])) await db.put('contracts', c);
          for (const p of (result.payments || [])) await db.put('payments', p);
          for (const d of (result.documents || [])) {
            if ((!Array.isArray(d.process_history) || d.process_history.length === 0) && prevHistMap.has(d.id)) {
              d.process_history = prevHistMap.get(d.id);
            }
            if (!d.commentSheet && prevCsMap.has(d.id)) {
              d.commentSheet = prevCsMap.get(d.id);
            }
            if (!d.transmittalSheet && prevTrMap.has(d.id)) {
              d.transmittalSheet = prevTrMap.get(d.id);
            }
            await db.put('documents', d);
          }
        } else {
          const snapshotData = await gdrive.readJsonFile(matched.fileId);
          await db.importSnapshot(snapshotData);
          const allPrjs = await db.getAll('projects');
          const updatedPrj = allPrjs.find((p) => p.id === projectId);
          if (updatedPrj) {
            updatedPrj.updated_at = matched.modifiedTime;
            updatedPrj.drive_synced_at = matched.modifiedTime;
            updatedPrj.pending_drive_sync = false;
            updatedPrj.drive_synced = true;
            updatedPrj.sync_schema_version = '7.1';
            updatedPrj.data_origin = 'online';
            await db.put('projects', updatedPrj);
          }
        }

        await contractsManager.loadData();
        contractsManager.updateReminderBadge();
        if (this.currentView === 'cpms') {
          if (this.currentCpmsTab === 'reminder') {
            contractsManager.refreshReminderListAndDetail();
          } else if (this.currentCpmsTab === 'disbursements') {
            contractsManager.renderDisbursementsTab();
          } else if (this.currentCpmsTab === 'overview') {
            await this.updateDashboardStats();
          } else {
            contractsManager.render();
          }
        }
        await contractsManager.syncToLocalFile(false, { skipDriveUpload: true });
        await this.updateDashboardStats();
        this.renderGlobalTodoPanel();
        this.updateProjectSourceBadge();
        contractsManager.showLocalSaveStatus('Đã tự động cập nhật dữ liệu mới nhất từ Google Drive Online!');
      }
    } catch (e) {
      console.warn('Lỗi kiểm tra cập nhật trên Drive:', e);
    } finally {
      this._isCheckingDriveUpdate = false;
    }
  }

  async updateProfileView(user = gdrive.currentUser) {
    const pName = document.getElementById('profile-user-name');
    const pEmail = document.getElementById('profile-user-email');
    const pBadge = document.getElementById('profile-status-badge');
    const pImg = document.getElementById('profile-avatar-img');
    const pIcon = document.getElementById('profile-avatar-icon');
    const pLoginBtn = document.getElementById('btn-profile-login-gdrive');
    const pLoginText = document.getElementById('btn-profile-login-text');
    const pLogoutBtn = document.getElementById('btn-profile-logout');
    const statProjects = document.getElementById('profile-stat-projects');
    const statStorage = document.getElementById('profile-stat-storage');

    if (user) {
      if (user.isOffline) {
        if (pName) pName.textContent = 'Chế độ Cục bộ (Offline)';
        if (pEmail) pEmail.textContent = 'Lưu trữ trực tiếp trên máy tính qua file CPMS & IndexedDB';
        if (pBadge) {
          pBadge.className = 'badge badge-warning';
          pBadge.textContent = 'Cục bộ (Offline)';
        }
        if (pImg) pImg.classList.add('hidden');
        if (pIcon) pIcon.classList.remove('hidden');
        if (pLoginBtn) pLoginBtn.classList.remove('hidden');
        if (pLoginText) pLoginText.textContent = 'Đăng nhập Google Drive để Đồng bộ Online';
        if (pLogoutBtn) pLogoutBtn.classList.add('hidden');
      } else {
        if (pName) pName.textContent = user.name || 'Người dùng Google';
        if (pEmail) pEmail.textContent = user.email || '—';
        if (pBadge) {
          pBadge.className = 'badge badge-success';
          pBadge.textContent = 'Đã kết nối Google Drive';
        }
        if (pImg && user.picture) {
          pImg.src = user.picture;
          pImg.classList.remove('hidden');
        }
        if (pIcon) pIcon.classList.add('hidden');
        if (pLoginBtn) pLoginBtn.classList.remove('hidden');
        if (pLoginText) pLoginText.textContent = 'Đổi / Đăng nhập tài khoản Google khác';
        if (pLogoutBtn) pLogoutBtn.classList.remove('hidden');
      }
    } else {
      if (pName) pName.textContent = 'Chưa đăng nhập';
      if (pEmail) pEmail.textContent = '—';
      if (pBadge) {
        pBadge.className = 'badge badge-warning';
        pBadge.textContent = 'Chưa đăng nhập';
      }
    }

    if (statProjects && contractsManager) {
      statProjects.textContent = `${contractsManager.projects?.length || 0} dự án`;
    }

    if (statStorage) {
      if (navigator.storage && navigator.storage.estimate) {
        try {
          const estimate = await navigator.storage.estimate();
          const usedMB = (estimate.usage / (1024 * 1024)).toFixed(2);
          statStorage.textContent = `~${usedMB} MB`;
        } catch {
          statStorage.textContent = 'Đang hoạt động';
        }
      } else {
        statStorage.textContent = 'Đang hoạt động';
      }
    }
  }

  renderSettingsInfo() {
    const cfgClientId = document.getElementById('cfg-client-id');
    const accLabel = document.getElementById('settings-drive-account');
    const config = window.MAIO_GDRIVE_CONFIG || {};

    if (accLabel) {
      accLabel.textContent = gdrive.currentUser?.email || 'Chưa đăng nhập Google';
    }
    if (cfgClientId) {
      cfgClientId.textContent = config.clientId
        ? 'Đã cấu hình bảo mật (Google OAuth 2.0)'
        : 'Đang dùng cấu hình mặc định hệ thống';
    }
    this.updateLocalFolderSettingsLabel();

    if (!this._globalSyncBtnsBound) {
      this._globalSyncBtnsBound = true;
      document.getElementById('btn-global-sync-push')?.addEventListener('click', async () => {
        if (gdrive.currentUser?.isOffline || !gdrive.isSignedIn()) {
          window.showToast?.('Vui lòng đăng nhập Google Drive trước khi đồng bộ.', 'warning');
          return;
        }
        try {
          if (typeof this.handleSyncToDrive === 'function') await this.handleSyncToDrive();
          if (officeManager?.isInitialized) await officeManager.syncToDrive({ silent: true });
          if (financeManager?.isInitialized) await financeManager.syncToDrive({ silent: true });
          if (qaqcManager?.isInitialized) await qaqcManager.syncToDrive({ silent: true });
          window.showToast?.('Đã đồng bộ dữ liệu toàn hệ thống lên Google Drive!', 'success');
        } catch (err) {
          window.showToast?.(`Lỗi đồng bộ: ${err.message}`, 'error');
        }
      });

      document.getElementById('btn-global-sync-pull')?.addEventListener('click', async () => {
        if (gdrive.currentUser?.isOffline || !gdrive.isSignedIn()) {
          window.showToast?.('Vui lòng đăng nhập Google Drive trước khi tải dữ liệu.', 'warning');
          return;
        }
        try {
          if (typeof this.handleSyncFromDrive === 'function') await this.handleSyncFromDrive();
          if (officeManager?.isInitialized) await officeManager.loadFromDrive({ silent: true });
          if (financeManager?.isInitialized) await financeManager.loadFromDrive({ silent: true });
          if (qaqcManager?.isInitialized) await qaqcManager.loadFromDrive({ silent: true });
          window.showToast?.('Đã tải dữ liệu mới nhất từ Google Drive!', 'success');
        } catch (err) {
          window.showToast?.(`Lỗi tải dữ liệu: ${err.message}`, 'error');
        }
      });
    }
  }

  async updateLocalFolderSettingsLabel() {
    const pathLabel = document.getElementById('local-folder-path');
    if (!pathLabel) return;

    try {
      let dirHandle = this.localDirectoryHandle || null;
      const projectId = contractsManager?.currentProjectId;
      if (!dirHandle && projectId && typeof db.getProjectDirHandle === 'function') {
        dirHandle = await db.getProjectDirHandle(projectId);
        if (dirHandle) this.localDirectoryHandle = dirHandle;
      }

      if (dirHandle) {
        let perm = 'granted';
        if (typeof dirHandle.queryPermission === 'function') {
          perm = await dirHandle.queryPermission({ mode: 'read' });
        }
        if (perm === 'granted') {
          pathLabel.textContent = `Thư mục đã chọn: ${dirHandle.name} (Đã cấp quyền đọc trực tiếp)`;
          pathLabel.style.color = 'var(--success)';
        } else {
          pathLabel.textContent = `Thư mục đã lưu: ${dirHandle.name} (Nhấn Duyệt file hoặc Chọn lại để kích hoạt quyền đọc)`;
          pathLabel.style.color = 'var(--warning, #d97706)';
        }
      } else {
        pathLabel.textContent = 'Chưa chọn thư mục';
        pathLabel.style.color = '';
      }
    } catch (_) {}
  }

  /**
   * Mở Popup Quản lý Dự án tổng hợp (Danh sách dự án Local + Online và toàn bộ nút chức năng dự án)
   */
  async openUnifiedProjectManagerModal() {
    const existing = document.getElementById('maio-unified-project-manager-modal');
    if (existing) existing.remove();

    const modal = document.createElement('div');
    modal.id = 'maio-unified-project-manager-modal';
    modal.className = 'modal-overlay';
    modal.style.cssText = 'position:fixed;inset:0;background:rgba(15,23,42,0.55);backdrop-filter:blur(3px);z-index:9999;display:flex;align-items:center;justify-content:center;padding:16px;';
    document.body.appendChild(modal);

    const renderManager = async (refreshDrive = false) => {
      const isDriveSignedIn = Boolean(!gdrive.currentUser?.isOffline && (gdrive.isSignedIn() || (refreshDrive && await gdrive.trySilentRefreshToken())));
      const onlineList = isDriveSignedIn
        ? (refreshDrive ? await this.refreshOnlineDriveProjects() : (this.onlineDriveProjects || []))
        : [];
      const localProjects = contractsManager.projects || [];
      const curId = contractsManager.currentProjectId;

      const linkedOnlineSet = new Set(
        localProjects
          .filter((p) => !p.online_unlinked)
          .flatMap((p) => [
            p.id,
            p.linked_online_file_id || '',
            ...(Array.isArray(p.linked_online_file_ids) ? p.linked_online_file_ids : []),
          ])
          .filter(Boolean)
      );

      const hasSinglePureOnlineOpen =
        onlineList.length === 1 &&
        localProjects.some((p) => !p.online_unlinked && (p.data_origin === 'online' || p.source === 'drive_sync') && !(p.id === curId ? contractsManager.activeFileHandle?.name : p.source_filename));

      const unlinkedOnline = onlineList.filter((item) => {
        if (hasSinglePureOnlineOpen) return false;
        const fLower = String(item.fileName || '').toLowerCase();
        const hasSameFile = localProjects.some((p) => {
          if (p.online_unlinked) return false;
          const lf = (p.id === curId ? contractsManager.activeFileHandle?.name : '') || p.source_filename || '';
          return lf && lf.toLowerCase() === fLower;
        });
        return !linkedOnlineSet.has(item.projectId) && !linkedOnlineSet.has(item.fileId) && !hasSameFile;
      });

      const localCardsHtml = localProjects.length === 0
        ? `<div style="padding:18px;text-align:center;color:var(--text-muted);border:1px dashed var(--border);border-radius:8px;">Chưa có dự án Local nào trên máy. Hãy bấm <strong>Tạo dự án mới</strong> hoặc <strong>Dẫn file .cpms</strong> ở trên.</div>`
        : localProjects.map((p) => {
            const isActive = p.id === curId;
            const fileName = (isActive ? contractsManager.activeFileHandle?.name : '') || p.source_filename || '';
            const hasLocalFile = Boolean(fileName && fileName !== 'Chưa liên kết');
            const isOnlinePure = !hasLocalFile && (p.data_origin === 'online' || p.source === 'drive_sync');
            const isOnlineLinked = hasLocalFile && !p.online_unlinked && Boolean(p.drive_synced || onlineList.some((o) => o.projectId === p.id || o.fileId === p.linked_online_file_id));
            const badgeHtml = isOnlineLinked
              ? `<span class="badge badge-success" style="font-size:0.72rem;"><i class="fa-brands fa-google-drive"></i> Online ↔ Local</span>`
              : isOnlinePure
                ? `<span class="badge" style="font-size:0.72rem;background:#eff6ff;color:#1d4ed8;border:1px solid #bfdbfe;"><i class="fa-brands fa-google-drive"></i> Online</span>`
                : `<span class="badge" style="font-size:0.72rem;background:var(--bg-card-subtle);color:var(--text-main);border:1px solid var(--border);"><i class="fa-solid fa-laptop-file"></i> Local</span>`;
            const matchedOnline = onlineList.find((o) => o.projectId === p.id || o.fileId === p.linked_online_file_id) || onlineList[0] || null;

            return `
              <div style="border:1.5px solid ${isActive ? 'var(--primary)' : 'var(--border)'};border-radius:10px;padding:12px 14px;margin-bottom:10px;background:${isActive ? 'var(--bg-card-subtle)' : 'var(--bg-app)'};">
                <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:10px;flex-wrap:wrap;">
                  <div style="min-width:220px;flex:1;">
                    <div style="font-weight:700;font-size:0.96rem;display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
                      <span>${p.name || p.id}</span>
                      ${badgeHtml}
                      ${isActive ? '<span class="badge badge-primary" style="font-size:0.7rem;">Đang mở</span>' : ''}
                    </div>
                    <div style="font-size:0.78rem;color:var(--text-muted);margin-top:4px;display:flex;gap:12px;flex-wrap:wrap;">
                      <span>Mã DA: <code>${p.code || p.id}</code></span>
                      <span>Địa điểm: ${p.location || '—'}</span>
                      ${fileName ? `<span>File: <code>${fileName}</code></span>` : ''}
                    </div>
                  </div>
                </div>
                <div style="display:flex;flex-wrap:wrap;align-items:center;gap:6px;margin-top:10px;padding-top:10px;border-top:1px solid var(--border);">
                  ${!isActive ? `<button type="button" class="button button-primary button-sm btn-pm-switch" data-id="${p.id}" style="padding:5px 10px;font-size:0.78rem;white-space:nowrap;"><i class="fa-solid fa-check"></i> Mở dự án</button>` : ''}
                  <button type="button" class="button button-outline button-sm btn-pm-edit" data-id="${p.id}" style="padding:5px 10px;font-size:0.78rem;white-space:nowrap;"><i class="fa-solid fa-pen-to-square" style="color:#6366f1;"></i> Sửa thông tin</button>
                  <button type="button" class="button button-outline button-sm btn-pm-open-folder" data-id="${p.id}" style="padding:5px 10px;font-size:0.78rem;white-space:nowrap;"><i class="fa-solid fa-folder-open" style="color:#d97706;"></i> Mở thư mục CPMS</button>
                  <button type="button" class="button button-outline button-sm btn-pm-export" data-id="${p.id}" style="padding:5px 10px;font-size:0.78rem;white-space:nowrap;"><i class="fa-solid fa-file-excel" style="color:#10b981;"></i> Xuất .cpms</button>
                  ${isDriveSignedIn && matchedOnline && isOnlineLinked ? `<button type="button" class="button button-outline button-sm btn-pm-compare" data-id="${p.id}" style="padding:5px 10px;font-size:0.78rem;white-space:nowrap;"><i class="fa-solid fa-code-compare" style="color:#2563eb;"></i> So sánh Online</button>` : ''}
                  <button type="button" class="button button-outline button-sm btn-pm-pick-local" data-id="${p.id}" style="color:#0369a1;border-color:#7dd3fc;margin-left:auto;padding:5px 10px;font-size:0.78rem;white-space:nowrap;" title="Chọn file .cpms mới trên máy tính để so sánh và cập nhật cho dự án này"><i class="fa-solid fa-file-import"></i> Chọn data Local mới</button>
                  <button type="button" class="button button-outline button-sm btn-pm-delete" data-id="${p.id}" style="color:var(--danger);border-color:#fca5a5;padding:5px 9px;font-size:0.78rem;" title="Gỡ dự án khỏi trình duyệt (không xóa file gốc)"><i class="fa-solid fa-trash-can"></i></button>
                </div>
              </div>
            `;
          }).join('');

      const onlineSectionHtml = isDriveSignedIn ? `
        <div style="margin-top:16px;">
          <div style="font-weight:700;font-size:0.88rem;margin-bottom:8px;display:flex;align-items:center;justify-content:space-between;">
            <span><i class="fa-brands fa-google-drive" style="color:#2563eb;"></i> Dự án Online trên Google Drive (${onlineList.length})</span>
            <button type="button" id="btn-pm-manage-online-detail" class="button button-outline button-sm" style="font-size:0.75rem;"><i class="fa-solid fa-list-check"></i> Quản lý chi tiết Drive</button>
          </div>
          ${unlinkedOnline.length === 0
            ? `<div style="font-size:0.8rem;color:var(--text-muted);padding:8px 12px;background:var(--bg-app);border-radius:8px;border:1px solid var(--border);">Tất cả dự án Online trên Drive đều đã được liên kết với danh sách Local ở trên.</div>`
            : unlinkedOnline.map((item, idx) => `
              <div style="border:1px solid var(--border);border-radius:8px;padding:10px 12px;margin-bottom:8px;background:var(--bg-app);display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;">
                <div style="font-size:0.84rem;">
                  <strong>${item.fileName || item.projectId}</strong>
                  <span style="color:var(--text-muted);margin-left:8px;">(${item.sourceType === 'cpms' ? 'File .cpms' : 'Snapshot JSON'})</span>
                </div>
                <div style="display:flex;gap:6px;">
                  <button type="button" class="button button-primary button-sm btn-pm-open-online" data-idx="${idx}"><i class="fa-solid fa-cloud-arrow-down"></i> Tải & Mở</button>
                  <button type="button" class="button button-outline button-sm btn-pm-trash-online" data-idx="${idx}" style="color:var(--danger);border-color:#fca5a5;"><i class="fa-solid fa-trash-can"></i></button>
                </div>
              </div>
            `).join('')}
        </div>
      ` : '';

      modal.innerHTML = `
        <div style="background:var(--bg-card);color:var(--text-main);border:1px solid var(--border);border-radius:12px;width:100%;max-width:980px;max-height:88vh;display:flex;flex-direction:column;box-shadow:0 20px 50px rgba(0,0,0,0.25);overflow:hidden;">
          <div style="padding:14px 18px;border-bottom:1px solid var(--border);display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;">
            <div style="font-weight:700;font-size:1.04rem;display:flex;align-items:center;gap:8px;">
              <i class="fa-solid fa-sliders" style="color:var(--primary);"></i>
              <span>Quản lý Dự án</span>
            </div>
            <button type="button" id="btn-pm-close" class="button button-outline button-sm"><i class="fa-solid fa-xmark"></i></button>
          </div>
          <div style="padding:12px 18px;border-bottom:1px solid var(--border);background:var(--bg-app);display:flex;flex-wrap:wrap;gap:8px;">
            <button type="button" id="btn-pm-create" class="button button-primary button-sm"><i class="fa-solid fa-folder-plus"></i> Tạo dự án mới</button>
            <button type="button" id="btn-pm-import" class="button button-outline button-sm"><i class="fa-solid fa-laptop-file" style="color:var(--primary);"></i> Dẫn file .cpms từ máy tính</button>
            ${isDriveSignedIn ? `<button type="button" id="btn-pm-refresh-drive" class="button button-outline button-sm"><i class="fa-solid fa-rotate-right"></i> Quét lại Drive</button>` : ''}
          </div>
          <div style="padding:14px 18px;overflow-y:auto;flex:1;">
            ${localCardsHtml}
            ${onlineSectionHtml}
          </div>
        </div>
      `;

      const close = () => modal.remove();
      modal.addEventListener('click', (e) => { if (e.target === modal) close(); });
      modal.querySelector('#btn-pm-close')?.addEventListener('click', close);

      modal.querySelector('#btn-pm-create')?.addEventListener('click', () => {
        close();
        contractsManager.openCreateProjectModal();
      });

      modal.querySelector('#btn-pm-import')?.addEventListener('click', () => {
        close();
        contractsManager.pickAndLoadLocalCPMSFile();
      });

      modal.querySelector('#btn-pm-refresh-drive')?.addEventListener('click', () => renderManager(true));
      modal.querySelector('#btn-pm-manage-online-detail')?.addEventListener('click', () => {
        close();
        this.openOnlineProjectManagerModal();
      });

      const switchToProject = async (id) => {
        if (contractsManager.currentProjectId !== id) {
          contractsManager.activeFileHandle = null;
          contractsManager._lastKnownFileModified = 0;
          contractsManager.currentProjectId = id;
          await contractsManager.loadData();
          contractsManager.render();
          await this.updateDashboardStats();
          this.updateProjectSourceBadge();
        }
      };

      modal.querySelectorAll('.btn-pm-switch').forEach((btn) => {
        btn.addEventListener('click', async () => {
          await switchToProject(btn.dataset.id);
          close();
        });
      });

      modal.querySelectorAll('.btn-pm-edit').forEach((btn) => {
        btn.addEventListener('click', async () => {
          await switchToProject(btn.dataset.id);
          const prj = (contractsManager.projects || []).find((x) => x.id === btn.dataset.id);
          if (prj) {
            close();
            contractsManager.openEditProjectModal(prj);
          }
        });
      });

      modal.querySelectorAll('.btn-pm-open-folder').forEach((btn) => {
        btn.addEventListener('click', async () => {
          await switchToProject(btn.dataset.id);
          document.getElementById('btn-open-cpms-folder')?.click();
          // Nếu nút cũ không còn trên DOM, gọi trực tiếp showOpenFilePicker qua activeFileHandle
          if (!document.getElementById('btn-open-cpms-folder')) {
            if (!contractsManager.activeFileHandle) {
              contractsManager.activeFileHandle = await db.getProjectFileHandle(btn.dataset.id);
            }
            if (contractsManager.activeFileHandle && 'showOpenFilePicker' in window) {
              try {
                await window.showOpenFilePicker({ startIn: contractsManager.activeFileHandle, multiple: false });
              } catch (_) {}
            } else {
              const curP = (contractsManager.projects || []).find((x) => x.id === btn.dataset.id);
              if (curP?.source_full_path) {
                await contractsManager.openLocalPath(curP.source_full_path, false, 'select');
              } else {
                contractsManager.showToast('Chưa có file CPMS Local liên kết cho dự án này.', 'warning');
              }
            }
          }
        });
      });

      modal.querySelectorAll('.btn-pm-export').forEach((btn) => {
        btn.addEventListener('click', async () => {
          await switchToProject(btn.dataset.id);
          const { CPMSImporterExporter } = await import('./core/cpms-importer.js?v=7.3');
          const fileName = await CPMSImporterExporter.exportToCPMSFormat(btn.dataset.id, 'cpms');
          contractsManager.showToast(`Đã xuất file "${fileName}" thành công!`, 'success');
        });
      });

      modal.querySelectorAll('.btn-pm-compare').forEach((btn) => {
        btn.addEventListener('click', async () => {
          await switchToProject(btn.dataset.id);
          const prj = (contractsManager.projects || []).find((x) => x.id === btn.dataset.id);
          const matched = onlineList.find((o) => o.projectId === prj.id || o.fileId === prj.linked_online_file_id) || onlineList[0];
          if (prj && matched) {
            close();
            await this.openCompareSyncProjectModal(prj, matched);
          }
        });
      });

      modal.querySelectorAll('.btn-pm-pick-local').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const prj = (contractsManager.projects || []).find((x) => x.id === btn.dataset.id);
          if (!prj) return;
          close();
          await this.pickNewLocalDataAndCompare(prj);
        });
      });

      modal.querySelectorAll('.btn-pm-delete').forEach((btn) => {
        btn.addEventListener('click', async () => {
          await switchToProject(btn.dataset.id);
          close();
          await contractsManager.deleteCurrentProject();
        });
      });

      modal.querySelectorAll('.btn-pm-open-online').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const item = unlinkedOnline[Number(btn.dataset.idx)];
          if (item) {
            close();
            await this.openOnlineDriveProject(item.fileId, item.projectId);
          }
        });
      });

      modal.querySelectorAll('.btn-pm-trash-online').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const item = unlinkedOnline[Number(btn.dataset.idx)];
          if (!item) return;
          try {
            await gdrive.trashFile(item.fileId);
            await this.refreshOnlineDriveProjects();
            contractsManager.updateProjectSelectorUI();
            renderManager(false);
          } catch (err) {
            window.maioAlert?.(`Không thể xóa file trên Drive: ${err.message}`);
          }
        });
      });
    };

    renderManager(false);
  }

  /**
   * Chọn file data Local mới (.cpms/.xlsx/.xlsb) cho một dự án cụ thể rồi mở so sánh để cập nhật
   */
  async pickNewLocalDataAndCompare(targetProject) {
    if (!targetProject) return;
    if (!('showOpenFilePicker' in window)) {
      contractsManager.showToast('Trình duyệt không hỗ trợ chọn file trực tiếp (File System Access API).', 'warning');
      return;
    }

    try {
      const [handle] = await window.showOpenFilePicker({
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
      if (!handle) return;

      const file = await handle.getFile();
      contractsManager.showLocalSaveStatus(`Đang đọc dữ liệu từ "${handle.name}" để so sánh...`);
      const { CPMSImporterExporter } = await import('./core/cpms-importer.js?v=7.3');
      const parsedLocal = await CPMSImporterExporter.importCPMSFile(file, { dryRun: true });
      contractsManager.showLocalSaveStatus('');

      await this.openCompareNewLocalModal(targetProject, parsedLocal, handle, file);
    } catch (err) {
      if (err?.name === 'AbortError') return;
      window.maioAlert?.(`Không thể đọc file Local mới: ${err.message}`);
    }
  }

  /**
   * Modal so sánh dữ liệu giữa File Local mới chọn và dữ liệu hiện tại của dự án
   */
  async openCompareNewLocalModal(targetProject, parsedLocal, newFileHandle, newFile) {
    document.getElementById('modal-compare-new-local')?.remove();

    const [allC, allP, allD] = await Promise.all([
      db.getAll('contracts'),
      db.getAll('payments'),
      db.getAll('documents'),
    ]);

    const curC = allC.filter((c) => c.project_id === targetProject.id);
    const curP = allP.filter((p) => p.project_id === targetProject.id && !p.is_header);
    const curD = allD.filter((d) => d.project_id === targetProject.id);

    const newC = parsedLocal.contracts || [];
    const newP = (parsedLocal.payments || []).filter((p) => !p.is_header);
    const newD = parsedLocal.documents || [];

    const sumGrp = (arr, grp) =>
      arr.filter((c) => c.group === grp && !c.parent_id && !c.is_cpb).reduce((s, c) => s + (Number(c.contract_val) || 0), 0);
    const fmtMoney = (v) => `${Number(v || 0).toLocaleString('vi-VN')} đ`;
    const fmtTime = (val) => {
      if (!val) return '—';
      try { return new Date(val).toLocaleString('vi-VN'); } catch (_) { return String(val); }
    };
    const escHtml = (s) => String(s || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');

    const newFileTime = newFile?.lastModified ? fmtTime(newFile.lastModified) : fmtTime(parsedLocal.projectData?.source_file_updated);
    const curTime = fmtTime(targetProject.updated_at || targetProject.source_file_updated || targetProject.created_at);
    const curSourceLabel = targetProject.source_filename || (targetProject.drive_synced ? 'Dữ liệu Online (Drive)' : 'Dữ liệu trình duyệt');

    const modal = document.createElement('div');
    modal.id = 'modal-compare-new-local';
    modal.style.cssText = 'position:fixed;inset:0;z-index:10025;background:rgba(15,23,42,0.62);display:flex;align-items:center;justify-content:center;padding:16px;';
    modal.innerHTML = `
      <div style="background:var(--bg-card);color:var(--text-main);border:1px solid var(--border);border-radius:12px;width:100%;max-width:780px;max-height:90vh;display:flex;flex-direction:column;box-shadow:0 22px 55px rgba(0,0,0,0.28);overflow:hidden;">
        <div style="padding:14px 18px;border-bottom:1px solid var(--border);display:flex;align-items:center;justify-content:space-between;gap:10px;">
          <div style="font-weight:700;font-size:1.02rem;display:flex;align-items:center;gap:8px;">
            <i class="fa-solid fa-file-import" style="color:#0369a1;"></i>
            <span>So sánh Data Local mới ↔ Dự án hiện tại</span>
          </div>
          <button type="button" id="btn-close-cmp-new-local" class="button button-outline button-sm"><i class="fa-solid fa-xmark"></i></button>
        </div>

        <div style="padding:16px 18px;overflow-y:auto;flex:1;">
          <div style="margin-bottom:12px;padding:10px 12px;border-radius:8px;background:#f0f9ff;border:1px solid #bae6fd;color:#0c4a6e;font-size:0.84rem;">
            Đang đối chiếu file <strong>${escHtml(newFileHandle.name)}</strong> với dự án <strong>${escHtml(targetProject.name || targetProject.id)}</strong>. Bạn có thể chọn cập nhật dữ liệu hoặc chỉ gắn liên kết file mới.
          </div>

          <table style="width:100%;border-collapse:collapse;font-size:0.86rem;">
            <thead>
              <tr style="background:var(--bg-app);border-bottom:1px solid var(--border);">
                <th style="text-align:left;padding:10px 12px;width:28%;">Thông số đối chiếu</th>
                <th style="text-align:left;padding:10px 12px;width:36%;color:#0369a1;"><i class="fa-solid fa-file-excel"></i> File Local mới chọn</th>
                <th style="text-align:left;padding:10px 12px;width:36%;color:#059669;"><i class="fa-solid fa-database"></i> Dự án hiện tại</th>
              </tr>
            </thead>
            <tbody>
              <tr style="border-bottom:1px solid var(--border);">
                <td style="padding:10px 12px;font-weight:600;">Tên / Nguồn dữ liệu</td>
                <td style="padding:10px 12px;">
                  <div>${escHtml(parsedLocal.projectData?.name || targetProject.name)}</div>
                  <div style="font-size:0.75rem;color:var(--text-muted);margin-top:2px;"><code>${escHtml(newFileHandle.name)}</code></div>
                </td>
                <td style="padding:10px 12px;">
                  <div>${escHtml(targetProject.name || targetProject.id)}</div>
                  <div style="font-size:0.75rem;color:var(--text-muted);margin-top:2px;"><code>${escHtml(curSourceLabel)}</code></div>
                </td>
              </tr>
              <tr style="border-bottom:1px solid var(--border);">
                <td style="padding:10px 12px;font-weight:600;">Thời gian cập nhật</td>
                <td style="padding:10px 12px;">${newFileTime}</td>
                <td style="padding:10px 12px;">${curTime}</td>
              </tr>
              <tr style="border-bottom:1px solid var(--border);">
                <td style="padding:10px 12px;font-weight:600;">Số Hợp đồng & Phụ lục</td>
                <td style="padding:10px 12px;font-weight:700;">${newC.length}</td>
                <td style="padding:10px 12px;font-weight:700;">${curC.length}</td>
              </tr>
              <tr style="border-bottom:1px solid var(--border);">
                <td style="padding:10px 12px;font-weight:600;">Số Đợt thanh toán (ĐN)</td>
                <td style="padding:10px 12px;font-weight:700;">${newP.length}</td>
                <td style="padding:10px 12px;font-weight:700;">${curP.length}</td>
              </tr>
              <tr style="border-bottom:1px solid var(--border);">
                <td style="padding:10px 12px;font-weight:600;">Số Hồ sơ & Công văn</td>
                <td style="padding:10px 12px;font-weight:700;">${newD.length}</td>
                <td style="padding:10px 12px;font-weight:700;">${curD.length}</td>
              </tr>
              <tr>
                <td style="padding:10px 12px;font-weight:600;">Tổng giá trị HĐ (Nhóm A / B)</td>
                <td style="padding:10px 12px;font-size:0.82rem;">
                  <div>A: ${fmtMoney(sumGrp(newC, 'A'))}</div>
                  <div>B: ${fmtMoney(sumGrp(newC, 'B'))}</div>
                </td>
                <td style="padding:10px 12px;font-size:0.82rem;">
                  <div>A: ${fmtMoney(sumGrp(curC, 'A'))}</div>
                  <div>B: ${fmtMoney(sumGrp(curC, 'B'))}</div>
                </td>
              </tr>
            </tbody>
          </table>
        </div>

        <div style="padding:12px 18px;border-top:1px solid var(--border);background:var(--bg-app);display:flex;flex-wrap:wrap;justify-content:flex-end;gap:8px;">
          <button type="button" id="btn-cmp-new-cancel" class="button button-outline button-sm">Hủy</button>
          <button type="button" id="btn-cmp-new-link-only" class="button button-primary button-sm"><i class="fa-solid fa-link"></i> Kết nối</button>
        </div>
      </div>
    `;
    document.body.appendChild(modal);

    const close = () => modal.remove();
    modal.addEventListener('click', (e) => { if (e.target === modal) close(); });
    modal.querySelector('#btn-close-cmp-new-local')?.addEventListener('click', close);
    modal.querySelector('#btn-cmp-new-cancel')?.addEventListener('click', close);

    const attachHandleToTarget = async (updateMetaFromParsed = false) => {
      await db.saveProjectFileHandle(targetProject.id, newFileHandle);
      const allPrjs = await db.getAll('projects');
      const prj = allPrjs.find((p) => p.id === targetProject.id) || { ...targetProject };
      if (updateMetaFromParsed && parsedLocal.projectData) {
        prj.name = parsedLocal.projectData.name || prj.name;
        prj.code = parsedLocal.projectData.code || prj.code;
        prj.client = parsedLocal.projectData.client || prj.client;
        prj.location = parsedLocal.projectData.location || prj.location;
        prj.contractor = parsedLocal.projectData.contractor || prj.contractor;
        prj.total_contracts = newC.length;
        prj.total_payments = newP.length;
        prj.total_docs = newD.length;
      }
      prj.source_filename = newFileHandle.name;
      prj.source_file_updated = newFile?.lastModified ? new Date(newFile.lastModified).toISOString() : new Date().toISOString();
      prj.updated_at = new Date().toISOString();
      prj.data_origin = prj.drive_synced ? 'hybrid' : 'local';
      await db.put('projects', prj);

      contractsManager.currentProjectId = targetProject.id;
      contractsManager.activeFileHandle = newFileHandle;
      contractsManager._lastKnownFileModified = newFile?.lastModified || Date.now();
      contractsManager.startLocalFileWatcher();
    };

    modal.querySelector('#btn-cmp-new-link-only')?.addEventListener('click', async () => {
      await attachHandleToTarget(false);
      await contractsManager.loadData();
      contractsManager.render();
      await this.updateDashboardStats();
      this.updateProjectSourceBadge();
      close();
      contractsManager.showToast(`Đã kết nối file Local "${newFileHandle.name}" cho dự án.`, 'success');

      // Check ngầm xem có hồ sơ mới / chưa có link Drive cần tải lên Drive Online không
      try {
        const isDriveUrl = (u) => /https?:\/\/(drive|docs)\.google\.com\//i.test(String(u || '').trim());
        const latestDocs = (await db.getAll('documents')).filter((d) => d.project_id === targetProject.id);
        const latestDocIds = new Set(latestDocs.map((d) => d.id));
        const docsMissingDrive = latestDocs.filter((d) => {
          const hasLocal = Boolean(d.local_link || (d.file_link && !String(d.file_link).startsWith('http')));
          return hasLocal && !isDriveUrl(d.drive_link);
        });
        const newDocsInLocalFile = (newD || []).filter((d) => d?.id && !latestDocIds.has(d.id));
        const totalNeedAttention = docsMissingDrive.length + newDocsInLocalFile.length;

        if (totalNeedAttention > 0) {
          const detailParts = [];
          if (docsMissingDrive.length > 0) detailParts.push(`${docsMissingDrive.length} hồ sơ có tệp Local nhưng chưa tải lên Google Drive`);
          if (newDocsInLocalFile.length > 0) detailParts.push(`${newDocsInLocalFile.length} hồ sơ mới trong file Local`);
          const msg = `Phát hiện ${detailParts.join(' và ')}.`;

          if (gdrive.isSignedIn() && !gdrive.currentUser?.isOffline && typeof window.maioConfirm === 'function') {
            const wantSync = await window.maioConfirm({
              title: 'Nhắc nhở Đồng bộ lên Google Drive',
              message: msg,
              subMessage: 'Hãy đồng bộ dữ liệu lên Google Drive để lưu trữ an toàn và đồng nhất giữa Local ↔ Online.',
              confirmText: 'Đồng bộ lên Drive ngay',
              cancelText: 'Để sau',
              confirmType: 'primary',
            });
            if (wantSync) {
              await this.handleSyncToDrive();
            }
          } else {
            contractsManager.showToast(`${msg} Hãy đồng bộ dữ liệu lên Drive!`, 'warning');
          }
        }
      } catch (bgErr) {
        console.warn('Lỗi kiểm tra ngầm hồ sơ cần đồng bộ Drive:', bgErr);
      }
    });

    modal.querySelector('#btn-cmp-new-apply')?.addEventListener('click', async () => {
      const prevDocById = new Map(curD.map((d) => [d.id, d]));
      let driveTreeByRel = new Map();
      let driveTreeByName = new Map();
      const normPathKey = (p) => String(p || '').replace(/\\/g, '/').replace(/\s+/g, ' ').trim().toLowerCase();
      if (gdrive.isSignedIn() && !gdrive.currentUser?.isOffline) {
        try {
          const prjFolderId = await gdrive.findProjectFolderId(targetProject);
          if (prjFolderId) {
            const treeFiles = await gdrive.listProjectTreeFiles(prjFolderId);
            treeFiles.forEach((f) => {
              const rk = normPathKey(f.relativePath);
              if (rk) {
                if (!driveTreeByRel.has(rk)) driveTreeByRel.set(rk, []);
                driveTreeByRel.get(rk).push(f);
              }
              const nk = String(f.name || '').trim().toLowerCase();
              if (nk) {
                if (!driveTreeByName.has(nk)) driveTreeByName.set(nk, []);
                driveTreeByName.get(nk).push(f);
              }
            });
          }
        } catch (_) {}
      }

      for (const c of curC) await db.delete('contracts', c.id);
      for (const p of allP.filter((x) => x.project_id === targetProject.id)) await db.delete('payments', p.id);
      for (const d of curD) await db.delete('documents', d.id);

      for (const c of (parsedLocal.contracts || [])) {
        await db.put('contracts', { ...c, project_id: targetProject.id });
      }
      for (const p of (parsedLocal.payments || [])) {
        await db.put('payments', { ...p, project_id: targetProject.id });
      }
      for (const d of (parsedLocal.documents || [])) {
        const nextDoc = { ...d, project_id: targetProject.id };
        const prevDoc = prevDocById.get(d.id);
        if ((!Array.isArray(nextDoc.process_history) || nextDoc.process_history.length === 0) && Array.isArray(prevDoc?.process_history) && prevDoc.process_history.length > 0) {
          nextDoc.process_history = prevDoc.process_history;
        }
        if (!nextDoc.commentSheet && prevDoc?.commentSheet && typeof prevDoc.commentSheet === 'object') {
          nextDoc.commentSheet = prevDoc.commentSheet;
        }
        if (!nextDoc.transmittalSheet && prevDoc?.transmittalSheet && typeof prevDoc.transmittalSheet === 'object') {
          nextDoc.transmittalSheet = prevDoc.transmittalSheet;
        }
        if (!nextDoc.drive_link && prevDoc?.drive_link) {
          nextDoc.drive_link = prevDoc.drive_link;
          if (prevDoc.drive_file_id) nextDoc.drive_file_id = prevDoc.drive_file_id;
        }
        if (!nextDoc.drive_link && (driveTreeByRel.size > 0 || driveTreeByName.size > 0)) {
          const baseName = contractsManager.getBaseName(nextDoc.local_link || nextDoc.file_link || '').trim().toLowerCase();
          let matchedDrive = null;
          if (typeof contractsManager.getDrivePathSegmentsForDoc === 'function') {
            const segs = contractsManager.getDrivePathSegmentsForDoc(nextDoc);
            const expectedRel = normPathKey(segs.join('/'));
            const folderFiles = driveTreeByRel.get(expectedRel) || [];
            if (baseName) {
              matchedDrive = folderFiles.find((f) => String(f.name || '').trim().toLowerCase() === baseName) || null;
            }
            if (!matchedDrive && expectedRel.includes('/thanhtoan/') && folderFiles.length === 1) {
              matchedDrive = folderFiles[0];
            }
          }
          if (!matchedDrive && baseName) {
            const byName = driveTreeByName.get(baseName);
            if (byName && byName.length > 0) matchedDrive = byName[0];
          }
          if (matchedDrive) {
            nextDoc.drive_link = matchedDrive.webViewLink || `https://drive.google.com/file/d/${matchedDrive.id}/view`;
            nextDoc.drive_file_id = matchedDrive.id;
          }
        }
        await db.put('documents', nextDoc);
      }

      await attachHandleToTarget(true);
      await contractsManager.loadData();
      contractsManager.render();
      await this.updateDashboardStats();
      this.updateProjectSourceBadge();
      close();
      contractsManager.showToast(`Đã cập nhật dữ liệu từ "${newFileHandle.name}" vào dự án!`, 'success');
    });
  }

  /**
   * Mở Modal Quản lý Dự án Online (Google Drive) để liên kết, so sánh hoặc dọn bản thừa
   */
  async openOnlineProjectManagerModal() {
    if (gdrive.currentUser?.isOffline || (!gdrive.isSignedIn() && !(await gdrive.trySilentRefreshToken()))) {
      window.maioAlert?.({
        title: 'Chưa kết nối Google Drive',
        type: 'warning',
        message: 'Vui lòng đăng nhập Google Drive ở góc trên bên phải để xem và quản lý danh sách dự án Online.'
      });
      return;
    }

    const existing = document.getElementById('maio-online-manager-modal');
    if (existing) existing.remove();

    const modal = document.createElement('div');
    modal.id = 'maio-online-manager-modal';
    modal.className = 'modal-overlay';
    modal.style.cssText = 'position:fixed;inset:0;background:rgba(15,23,42,0.55);backdrop-filter:blur(3px);z-index:9999;display:flex;align-items:center;justify-content:center;padding:16px;';
    document.body.appendChild(modal);

    const renderList = async (forceRefresh = false) => {
      modal.innerHTML = `
        <div style="background:var(--bg-card);color:var(--text-main);border:1px solid var(--border);border-radius:12px;width:100%;max-width:780px;max-height:86vh;display:flex;flex-direction:column;box-shadow:0 20px 50px rgba(0,0,0,0.25);overflow:hidden;">
          <div style="padding:14px 18px;border-bottom:1px solid var(--border);display:flex;align-items:center;justify-content:space-between;">
            <div style="font-weight:700;font-size:1.02rem;display:flex;align-items:center;gap:8px;">
              <i class="fa-brands fa-google-drive" style="color:#2563eb;"></i>
              <span>Quản lý Dự án Online & Liên kết Local</span>
            </div>
            <button type="button" id="btn-close-online-mgr" class="button button-outline button-sm"><i class="fa-solid fa-xmark"></i></button>
          </div>
          <div style="padding:28px;text-align:center;color:var(--text-muted);">
            <i class="fa-solid fa-spinner fa-spin"></i> Đang tải danh sách dữ liệu trên Google Drive...
          </div>
        </div>
      `;
      modal.querySelector('#btn-close-online-mgr')?.addEventListener('click', () => modal.remove());

      const list = forceRefresh ? await this.refreshOnlineDriveProjects() : (this.onlineDriveProjects?.length ? this.onlineDriveProjects : await this.refreshOnlineDriveProjects());
      const curPrj = (contractsManager.projects || []).find((p) => p.id === contractsManager.currentProjectId) || contractsManager.projects?.[0] || null;
      const curLocalFile = curPrj ? (contractsManager.activeFileHandle?.name || curPrj.source_filename || '') : '';
      const hasCurLocalFile = Boolean(curPrj && curLocalFile && curLocalFile !== 'Chưa liên kết');
      const isCurUnlinked = Boolean(curPrj?.online_unlinked);
      const hasLocalOfProject = (p) => {
        const fname = (p.id === curPrj?.id ? contractsManager.activeFileHandle?.name : '') || p.source_filename || '';
        return Boolean(fname && fname !== 'Chưa liên kết');
      };
      const collectKeys = (p) => [
        p.id,
        ...(Array.isArray(p.linked_online_file_ids) ? p.linked_online_file_ids : []),
        p.linked_online_file_id || ''
      ].filter(Boolean);

      const linkedLocalSet = new Set(
        (contractsManager.projects || [])
          .filter((p) => !p.online_unlinked && hasLocalOfProject(p))
          .flatMap(collectKeys)
      );
      const openedOnMaioSet = new Set(
        (contractsManager.projects || [])
          .filter((p) => !p.online_unlinked && !hasLocalOfProject(p))
          .flatMap(collectKeys)
      );

      const fmtDate = (iso) => {
        if (!iso) return '—';
        try {
          return new Date(iso).toLocaleString('vi-VN');
        } catch (_) {
          return iso;
        }
      };

      const rowsHtml = list.length === 0
        ? `<div style="padding:28px;text-align:center;color:var(--text-muted);">Chưa tìm thấy dự án Online nào trên Google Drive của tài khoản này.</div>`
        : list.map((item, idx) => {
            const isLinkedLocal = linkedLocalSet.has(item.projectId) || linkedLocalSet.has(item.fileId);
            const isOpenedOnMaio = !isLinkedLocal && (
              openedOnMaioSet.has(item.projectId) ||
              openedOnMaioSet.has(item.fileId) ||
              Boolean(curPrj && !hasCurLocalFile && !isCurUnlinked && list.length === 1)
            );
            const typeBadge = item.sourceType === 'cpms'
              ? '<span class="badge" style="background:#ecfdf5;color:#047857;border:1px solid #a7f3d0;">File .cpms</span>'
              : '<span class="badge" style="background:#eff6ff;color:#1d4ed8;border:1px solid #bfdbfe;">Snapshot JSON</span>';
            const statusBadge = isLinkedLocal
              ? '<span class="badge badge-success">Đang liên kết Local</span>'
              : isOpenedOnMaio
                ? '<span class="badge" style="background:#eff6ff;color:#1d4ed8;border:1px solid #bfdbfe;">Đang mở trên MAIO (Chưa liên kết Local)</span>'
                : '';
            return `
              <div style="border:1px solid var(--border);border-radius:8px;padding:12px 14px;margin-bottom:10px;background:var(--bg-app);display:flex;flex-wrap:wrap;gap:12px;align-items:center;justify-content:space-between;">
                <div style="min-width:220px;flex:1;">
                  <div style="font-weight:700;font-size:0.92rem;display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
                    <span>${item.fileName || item.projectId}</span>
                    ${typeBadge}
                    ${statusBadge}
                  </div>
                  <div style="font-size:0.78rem;color:var(--text-muted);margin-top:4px;">
                    Mã: <code>${item.projectId}</code>${item.cpmsFileName && item.sourceType === 'snapshot' ? ` · Kèm file: <code>${item.cpmsFileName}</code>` : ''} • Cập nhật trên Drive: <strong>${fmtDate(item.modifiedTime)}</strong>
                  </div>
                </div>
                <div style="display:flex;gap:6px;flex-wrap:wrap;">
                  ${hasCurLocalFile && !isCurUnlinked ? `<button type="button" class="button button-primary button-sm btn-compare-online-item" data-idx="${idx}" title="So sánh thông số và chọn liên kết / đồng bộ với dự án Local hiện tại"><i class="fa-solid fa-code-compare"></i> So sánh & Liên kết</button>` : ''}
                  ${hasCurLocalFile && isCurUnlinked ? `<button type="button" class="button button-outline button-sm btn-compare-online-item" data-idx="${idx}" title="Liên kết lại dự án Local với bản Online này"><i class="fa-solid fa-link"></i> Liên kết lại</button>` : ''}
                  <button type="button" class="button button-outline button-sm btn-open-online-item" data-idx="${idx}" title="Tải và mở dự án Online này"><i class="fa-solid fa-cloud-arrow-down"></i> Mở</button>
                  <button type="button" class="button button-outline button-sm btn-trash-online-item" data-idx="${idx}" style="color:var(--danger);border-color:#fca5a5;" title="Đưa bản này vào thùng rác Google Drive"><i class="fa-solid fa-trash-can"></i></button>
                </div>
              </div>
            `;
          }).join('');

      modal.innerHTML = `
        <div style="background:var(--bg-card);color:var(--text-main);border:1px solid var(--border);border-radius:12px;width:100%;max-width:780px;max-height:86vh;display:flex;flex-direction:column;box-shadow:0 20px 50px rgba(0,0,0,0.25);overflow:hidden;">
          <div style="padding:14px 18px;border-bottom:1px solid var(--border);display:flex;align-items:center;justify-content:space-between;gap:10px;">
            <div style="font-weight:700;font-size:1.02rem;display:flex;align-items:center;gap:8px;">
              <i class="fa-brands fa-google-drive" style="color:#2563eb;"></i>
              <span>Quản lý Dự án Online (${list.length})</span>
            </div>
            <div style="display:flex;gap:8px;">
              <button type="button" id="btn-refresh-online-mgr" class="button button-outline button-sm"><i class="fa-solid fa-rotate-right"></i> Quét lại Drive</button>
              <button type="button" id="btn-close-online-mgr" class="button button-outline button-sm"><i class="fa-solid fa-xmark"></i></button>
            </div>
          </div>
          <div style="padding:14px 18px;overflow-y:auto;flex:1;">
            ${curPrj ? `<div style="margin-bottom:12px;padding:10px 12px;border-radius:8px;background:var(--bg-card-subtle);font-size:0.84rem;">${hasCurLocalFile ? `Dự án Local đang mở: <strong>${curPrj.name || curPrj.id}</strong> (<code>${curPrj.code || curPrj.id}</code> · File: <code>${curLocalFile}</code>${isCurUnlinked ? ' · <span style="color:#d97706;">Đã ngắt liên kết Online</span>' : ''})` : `Đang mở dữ liệu Online / Trình duyệt: <strong>${curPrj.name || curPrj.id}</strong> (<code>${curPrj.code || curPrj.id}</code> · <em>Chưa gắn file Local .cpms</em>)`}</div>` : ''}
            ${rowsHtml}
          </div>
        </div>
      `;

      modal.addEventListener('click', (e) => {
        if (e.target === modal) modal.remove();
      });
      modal.querySelector('#btn-close-online-mgr')?.addEventListener('click', () => modal.remove());
      modal.querySelector('#btn-refresh-online-mgr')?.addEventListener('click', () => renderList(true));

      modal.querySelectorAll('.btn-compare-online-item').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const item = list[Number(btn.dataset.idx)];
          if (item && curPrj) {
            modal.remove();
            await this.openCompareSyncProjectModal(curPrj, item);
          }
        });
      });

      modal.querySelectorAll('.btn-open-online-item').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const item = list[Number(btn.dataset.idx)];
          if (item) {
            modal.remove();
            await this.openOnlineDriveProject(item.fileId, item.projectId);
          }
        });
      });

      modal.querySelectorAll('.btn-trash-online-item').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const item = list[Number(btn.dataset.idx)];
          if (!item) return;
          const ok = await (window.maioConfirm
            ? window.maioConfirm({
                title: 'Xóa bản dữ liệu Online trên Drive',
                message: `Bạn muốn chuyển file "${item.fileName || item.projectId}" vào Thùng rác Google Drive?`,
                confirmText: 'Xóa khỏi Drive',
                cancelText: 'Hủy',
                confirmType: 'danger',
              })
            : Promise.resolve(confirm(`Chuyển "${item.fileName || item.projectId}" vào Thùng rác Google Drive?`)));
          if (!ok) return;
          try {
            await gdrive.trashFile(item.fileId);
            await this.refreshOnlineDriveProjects();
            contractsManager.updateProjectSelectorUI();
            renderList(true);
          } catch (err) {
            window.maioAlert?.(`Không thể xóa file trên Drive: ${err.message}`);
          }
        });
      });
    };

    renderList(true);
  }

  /**
   * Hỏi người dùng có muốn so sánh & liên kết dự án Local vừa chọn với dự án Online không
   */
  async promptLinkLocalWithOnline(localPrj) {
    if (!localPrj || gdrive.currentUser?.isOffline || !gdrive.isSignedIn()) return;
    const onlineList = this.onlineDriveProjects?.length ? this.onlineDriveProjects : await this.refreshOnlineDriveProjects();
    if (!onlineList || onlineList.length === 0) return;

    const matched =
      onlineList.find((o) => o.projectId === localPrj.id || o.projectId === localPrj.code) ||
      onlineList[0];
    if (!matched) return;

    await this.openCompareSyncProjectModal(localPrj, matched);
  }

  /**
   * Modal So sánh thông số giữa Dự án Local và Dự án Online để chọn liên kết & cập nhật
   */
  async openCompareSyncProjectModal(localPrj, onlineItem) {
    if (!localPrj || !onlineItem) return;
    const existing = document.getElementById('maio-compare-sync-modal');
    if (existing) existing.remove();

    const modal = document.createElement('div');
    modal.id = 'maio-compare-sync-modal';
    modal.className = 'modal-overlay';
    modal.style.cssText = 'position:fixed;inset:0;background:rgba(15,23,42,0.55);backdrop-filter:blur(3px);z-index:10000;display:flex;align-items:center;justify-content:center;padding:16px;';
    modal.innerHTML = `
      <div style="background:var(--bg-card);color:var(--text-main);border:1px solid var(--border);border-radius:12px;width:100%;max-width:760px;padding:28px;text-align:center;">
        <i class="fa-solid fa-spinner fa-spin" style="font-size:1.5rem;color:var(--primary);"></i>
        <div style="margin-top:10px;">Đang đọc thông số dự án Online từ Google Drive để so sánh...</div>
      </div>
    `;
    document.body.appendChild(modal);

    try {
      const [allC, allP, allD, onlineSummary, recentDriveFiles] = await Promise.all([
        db.getAll('contracts'),
        db.getAll('payments'),
        db.getAll('documents'),
        gdrive.readOnlineProjectSummary(onlineItem),
        gdrive.isSignedIn() ? gdrive.listRecentDriveFiles(200) : Promise.resolve([]),
      ]);

      const recentDriveById = new Map();
      (recentDriveFiles || []).forEach((f) => {
        if (f?.id) recentDriveById.set(f.id, f);
      });

      const localC = allC.filter((c) => c.project_id === localPrj.id);
      const localP = allP.filter((p) => p.project_id === localPrj.id && !p.is_header);
      const localD = allD.filter((d) => d.project_id === localPrj.id);
      const onlineDocs = Array.isArray(onlineSummary?.documents) ? onlineSummary.documents : [];
      const localDocMap = new Map(localD.map((d) => [d.id, d]));
      const onlineDocMap = new Map(onlineDocs.map((d) => [d.id, d]));
      const allDocIds = Array.from(new Set([...localDocMap.keys(), ...onlineDocMap.keys()]));

      const isGoogleDriveUrl = (u) => /https?:\/\/(drive|docs)\.google\.com\//i.test(String(u || '').trim());
      const missingLinkDocs = allDocIds.filter((docId) => {
        const ld = localDocMap.get(docId);
        const od = onlineDocMap.get(docId);
        return !isGoogleDriveUrl(ld?.drive_link) || !isGoogleDriveUrl(od?.drive_link);
      });

      let projectTreeFiles = [];
      let realDriveFiles = [];
      if (gdrive.isSignedIn() && missingLinkDocs.length > 0) {
        if (missingLinkDocs.length <= 20) {
          const missingNames = missingLinkDocs
            .map((docId) => {
              const targetDoc = localDocMap.get(docId) || onlineDocMap.get(docId);
              return contractsManager.getBaseName(targetDoc?.local_link || targetDoc?.file_link || '').trim();
            })
            .filter(Boolean);
          realDriveFiles = await gdrive.findFilesByNames(missingNames);
        } else {
          const projectFolderId = await gdrive.findProjectFolderId(localPrj);
          const nowTreeMs = Date.now();
          const useCachedTree = Boolean(
            projectFolderId &&
            this._driveTreeCache &&
            this._driveTreeCache.folderId === projectFolderId &&
            nowTreeMs - this._driveTreeCache.fetchedAt < 45000
          );
          if (projectFolderId) {
            projectTreeFiles = useCachedTree
              ? this._driveTreeCache.files
              : await gdrive.listProjectTreeFiles(projectFolderId).then((files) => {
                  this._driveTreeCache = { folderId: projectFolderId, files, fetchedAt: Date.now() };
                  return files;
                });
          } else {
            realDriveFiles = await gdrive.listAllDriveFiles();
          }
        }
      }

      // Lập chỉ mục các file theo đúng cây thư mục dự án trên Drive (relativePath & tên file)
      const normPathKey = (p) => String(p || '').replace(/\\/g, '/').replace(/\s+/g, ' ').trim().toLowerCase();
      const treeByRelPath = new Map();
      const treeByName = new Map();
      (projectTreeFiles || []).forEach((f) => {
        const relKey = normPathKey(f.relativePath);
        if (relKey) {
          if (!treeByRelPath.has(relKey)) treeByRelPath.set(relKey, []);
          treeByRelPath.get(relKey).push(f);
        }
        const nameKey = String(f.name || '').trim().toLowerCase();
        if (nameKey) {
          if (!treeByName.has(nameKey)) treeByName.set(nameKey, []);
          treeByName.get(nameKey).push(f);
        }
      });

      // Fallback: chỉ mục các file trên toàn Drive theo tên file (lowercase)
      const realDriveByName = new Map();
      [...(recentDriveFiles || []), ...(realDriveFiles || [])].forEach((f) => {
        const key = String(f.name || '').trim().toLowerCase();
        if (!key) return;
        if (!realDriveByName.has(key)) realDriveByName.set(key, []);
        if (!realDriveByName.get(key).some((x) => x.id === f.id)) {
          realDriveByName.get(key).push(f);
        }
      });
      const sumGrp = (arr, grp) =>
        arr.filter((c) => c.group === grp && !c.parent_id && !c.is_cpb).reduce((s, c) => s + (Number(c.contract_val) || 0), 0);

      const fmtMoney = (v) => `${Number(v || 0).toLocaleString('vi-VN')} đ`;
      const fmtTime = (iso) => {
        if (!iso) return '—';
        try { return new Date(iso).toLocaleString('vi-VN'); } catch (_) { return iso; }
      };

      const localTime = localPrj.updated_at || localPrj.source_file_updated || localPrj.created_at;
      const onlineTime = onlineSummary?.modifiedTime;
      const linkedIds = Array.isArray(localPrj.linked_online_file_ids) ? localPrj.linked_online_file_ids : [];
      const isAlreadyLinked = Boolean(
        !localPrj.online_unlinked &&
        localPrj.drive_synced &&
        (
          localPrj.linked_online_file_id === onlineItem.fileId ||
          linkedIds.includes(onlineItem.fileId) ||
          linkedIds.includes(onlineItem.projectId) ||
          onlineItem.projectId === localPrj.id ||
          onlineItem.projectId === localPrj.code
        )
      );

      // Đối chiếu từng hồ sơ giữa Local và Online
      const onlyLocalDocs = [];
      const onlyOnlineDocs = [];
      const diffDocs = [];
      const syncedDocs = [];
      let recoveredDriveLinksCount = 0;

      const findRealDriveMatch = (doc) => {
        if (!doc) return null;
        const baseName = contractsManager.getBaseName(doc.local_link || doc.file_link || '').trim().toLowerCase();

        // 1. Kiểm tra theo đúng quy tắc đường dẫn thư mục Drive của hồ sơ
        if (typeof contractsManager.getDrivePathSegmentsForDoc === 'function') {
          const segs = contractsManager.getDrivePathSegmentsForDoc(doc);
          const expectedRel = normPathKey(segs.join('/'));
          const folderFiles = treeByRelPath.get(expectedRel) || [];
          if (folderFiles.length > 0) {
            if (baseName) {
              const exact = folderFiles.find((f) => String(f.name || '').trim().toLowerCase() === baseName);
              if (exact) return exact;
            }
            // Nếu là thư mục riêng của chính đợt thanh toán và chỉ có 1 file trong thư mục đó
            if (expectedRel.includes('/thanhtoan/') && folderFiles.length === 1) {
              return folderFiles[0];
            }
          }
        }

        // 2. Kiểm tra theo tên file trong toàn cây thư mục dự án DuAn_<MaDA> trên Drive
        if (baseName) {
          const inTree = treeByName.get(baseName);
          if (inTree && inTree.length > 0) return inTree[0];

          // 3. Fallback toàn Drive
          const candidates = realDriveByName.get(baseName);
          if (candidates && candidates.length > 0) return candidates[0];
        }
        return null;
      };

      const docsToPersist = [];

      for (const docId of allDocIds) {
        const ld = localDocMap.get(docId);
        const od = onlineDocMap.get(docId);

        // Tự động khớp lại file thực tế đã tồn tại trên Google Drive nếu bản Local/Online bị thiếu drive_link
        const targetDoc = ld || od;
        const needLookup = !isGoogleDriveUrl(ld?.drive_link) || !isGoogleDriveUrl(od?.drive_link);
        const realMatch = needLookup ? findRealDriveMatch(targetDoc) : null;
        const resolvedLink = realMatch ? (realMatch.webViewLink || (realMatch.id ? `https://drive.google.com/file/d/${realMatch.id}/view` : '')) : '';
        if (realMatch && resolvedLink) {
          if (ld && !isGoogleDriveUrl(ld.drive_link)) {
            ld.drive_link = resolvedLink;
            ld.drive_file_id = realMatch.id;
            docsToPersist.push(ld);
            recoveredDriveLinksCount++;
          }
          if (od && !isGoogleDriveUrl(od.drive_link)) {
            od.drive_link = resolvedLink;
            od.drive_file_id = realMatch.id;
          }
        }
        const driveMetaInfo = realMatch
          ? `Drive: ${fmtTime(realMatch.modifiedTime)}${realMatch.size ? ` · ${(Number(realMatch.size) / 1024).toFixed(0)} KB` : ''}`
          : '';

        if (ld && !od) {
          onlyLocalDocs.push({ id: docId, local: ld, online: null, reason: 'Chưa có trên Online', driveMetaInfo });
        } else if (!ld && od) {
          onlyOnlineDocs.push({ id: docId, local: null, online: od, reason: 'Chưa có ở Local', driveMetaInfo });
        } else if (ld && od) {
          const extractDriveFileId = (u) => {
            const s = String(u || '').trim();
            const m1 = s.match(/\/d\/([a-zA-Z0-9_-]+)/);
            if (m1) return m1[1];
            const m2 = s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
            return m2 ? m2[1] : s;
          };
          const lHasDrive = isGoogleDriveUrl(ld.drive_link);
          const oHasDrive = isGoogleDriveUrl(od.drive_link);
          const lHasLocal = Boolean(ld.local_link || (ld.file_link && !String(ld.file_link).startsWith('http')));
          const statusDiff = String(ld.status || '') !== String(od.status || '');
          const supDiff = String(ld.supporting_docs || '') !== String(od.supporting_docs || '');
          const lDriveId = lHasDrive ? extractDriveFileId(ld.drive_link) : '';
          const oDriveId = oHasDrive ? extractDriveFileId(od.drive_link) : '';
          const driveLinkDiff = (lHasDrive && oHasDrive) ? (lDriveId !== oDriveId) : (String(ld.drive_link || '') !== String(od.drive_link || ''));
          const recentDriveFile = lDriveId ? recentDriveById.get(lDriveId) : null;
          const knownSyncMs = Number(ld.drive_synced_mtime || ld.local_synced_mtime || 0);
          const recentDriveMs = recentDriveFile?.modifiedTime ? new Date(recentDriveFile.modifiedTime).getTime() : 0;
          const driveFileUpdated = Boolean(
            recentDriveFile &&
            knownSyncMs > 0 &&
            (
              recentDriveMs > knownSyncMs + 5000 ||
              (ld.drive_synced_size !== undefined && Number(recentDriveFile.size || 0) !== Number(ld.drive_synced_size))
            )
          );

          if (!lHasDrive && !oHasDrive && lHasLocal) {
            onlyLocalDocs.push({ id: docId, local: ld, online: od, reason: 'Chưa tải file lên Drive', driveMetaInfo });
          } else if (statusDiff || supDiff || driveLinkDiff || driveFileUpdated || (!lHasDrive && oHasDrive)) {
            const reasons = [];
            if (!lHasDrive && oHasDrive) reasons.push('Local thiếu Link Drive');
            else if (driveLinkDiff) reasons.push(`Khác file Drive (Local ID: ...${lDriveId.slice(-6)} vs Online ID: ...${oDriveId.slice(-6)})`);
            if (driveFileUpdated) {
              const sizeKb = recentDriveFile.size ? ` · ${(Number(recentDriveFile.size) / 1024).toFixed(0)} KB` : '';
              reasons.push(`File trên Drive mới cập nhật (${fmtTime(recentDriveFile.modifiedTime)}${sizeKb})`);
            }
            if (statusDiff) reasons.push(`Tình trạng: ${ld.status || '—'} vs ${od.status || '—'}`);
            if (supDiff) reasons.push('Khác HS đính kèm');
            if (driveMetaInfo) reasons.push(driveMetaInfo);
            diffDocs.push({ id: docId, local: ld, online: od, reason: reasons.join(' · '), driveLinkDiff });
          } else {
            syncedDocs.push({ id: docId, local: ld, online: od, reason: driveMetaInfo ? `Đã khớp (${driveMetaInfo})` : 'Đã khớp' });
          }
        }
      }

      if (docsToPersist.length > 0) {
        await Promise.all(docsToPersist.map((d) => db.put('documents', d)));
      }
      if (recoveredDriveLinksCount > 0) {
        await contractsManager.loadData();
        if (contractsManager.currentCpmsTab === 'reminder') {
          contractsManager.refreshReminderListAndDetail();
        }
      }

      const escHtml = (s) => String(s || '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

      const renderDocCompareList = (items, emptyText) => {
        if (!items.length) {
          return `<div style="padding:14px;text-align:center;color:var(--text-muted);font-size:0.82rem;">${emptyText}</div>`;
        }
        return items.slice(0, 80).map((it, idx) => {
          const d = it.local || it.online;
          const docNo = d.doc_no || d.title || d.id;
          const catBadge = contractsManager.getDocumentCategoryBadgeHtml
            ? contractsManager.getDocumentCategoryBadgeHtml(d.category)
            : `<span class="badge">${escHtml(d.category || 'HS')}</span>`;
          const fullLocalLink = it.local?.local_link || (it.local?.file_link && !String(it.local.file_link).startsWith('http') ? it.local.file_link : '') || it.online?.local_link || '';
          const hasDrive = isGoogleDriveUrl(it.local?.drive_link) || isGoogleDriveUrl(it.online?.drive_link);
          const driveLink = it.online?.drive_link || it.local?.drive_link || '';
          return `
            <div style="display:flex;align-items:flex-start;justify-content:space-between;gap:10px;padding:8px 12px;border-bottom:1px solid var(--border);font-size:0.8rem;flex-wrap:wrap;">
              <div style="min-width:240px;flex:1;">
                <div style="font-weight:700;color:var(--text-main);word-break:break-word;display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
                  ${catBadge}
                  <span>${escHtml(docNo)}</span>
                </div>
                <div style="color:var(--text-muted);font-size:0.74rem;margin-top:3px;">
                  <span>${escHtml(it.reason)}</span>
                </div>
                ${fullLocalLink ? `<div style="font-size:0.73rem;color:var(--text-muted);margin-top:2px;word-break:break-all;font-family:monospace;"><i class="fa-solid fa-laptop-file" style="color:#0f766e;"></i> ${escHtml(fullLocalLink)}</div>` : ''}
              </div>
              <div style="display:flex;align-items:center;gap:6px;flex-shrink:0;padding-top:2px;">
                ${fullLocalLink ? `<button type="button" class="button button-outline button-sm btn-cmp-open-local-folder" data-doc-id="${escHtml(d.id)}" style="font-size:0.72rem;padding:2px 8px;" title="Mở thư mục chứa file Local"><i class="fa-solid fa-folder-open" style="color:#d97706;"></i></button>` : ''}
                ${it.driveLinkDiff && isGoogleDriveUrl(it.local?.drive_link) && isGoogleDriveUrl(it.online?.drive_link)
                  ? `<a href="${escHtml(it.local.drive_link)}" target="_blank" class="button button-outline button-sm" style="font-size:0.72rem;padding:2px 8px;" title="Mở file Drive đang lưu ở Local"><i class="fa-brands fa-google-drive" style="color:#059669;"></i> Local</a>
                     <a href="${escHtml(it.online.drive_link)}" target="_blank" class="button button-outline button-sm" style="font-size:0.72rem;padding:2px 8px;" title="Mở file Drive đang lưu ở Online"><i class="fa-brands fa-google-drive" style="color:#2563eb;"></i> Online</a>`
                  : (hasDrive ? `<a href="${escHtml(driveLink)}" target="_blank" class="button button-outline button-sm" style="font-size:0.72rem;padding:2px 8px;"><i class="fa-brands fa-google-drive" style="color:#2563eb;"></i> Drive</a>` : '<span style="font-size:0.72rem;color:#d97706;">Chưa có Drive</span>')}
              </div>
            </div>
          `;
        }).join('') + (items.length > 80 ? `<div style="padding:8px;text-align:center;font-size:0.75rem;color:var(--text-muted);">...và ${items.length - 80} hồ sơ khác</div>` : '');
      };

      modal.innerHTML = `
        <div style="background:var(--bg-card);color:var(--text-main);border:1px solid var(--border);border-radius:12px;width:100%;max-width:920px;max-height:90vh;display:flex;flex-direction:column;box-shadow:0 20px 50px rgba(0,0,0,0.25);overflow:hidden;">
          <div style="padding:14px 18px;border-bottom:1px solid var(--border);display:flex;align-items:center;justify-content:space-between;gap:10px;">
            <div style="font-weight:700;font-size:1.02rem;display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
              <i class="fa-solid fa-code-compare" style="color:#6366f1;"></i>
              <span>So sánh & Liên kết Dự án Local ↔ Online</span>
              ${isAlreadyLinked
                ? '<span class="badge badge-success" style="font-size:0.74rem;"><i class="fa-solid fa-link"></i> Đang liên kết</span>'
                : '<span class="badge" style="font-size:0.74rem;background:var(--bg-app);color:var(--text-muted);border:1px solid var(--border);">Chưa liên kết</span>'}
            </div>
            <button type="button" id="btn-close-compare" class="button button-outline button-sm"><i class="fa-solid fa-xmark"></i></button>
          </div>
          <div style="padding:16px 18px;overflow-y:auto;">
            ${isAlreadyLinked
              ? `<div style="margin-bottom:12px;padding:9px 12px;border-radius:8px;background:#ecfdf5;border:1px solid #a7f3d0;color:#065f46;font-size:0.84rem;display:flex;align-items:center;gap:8px;">
                   <i class="fa-solid fa-circle-check"></i>
                   <span>File Online này <strong>đang được liên kết</strong> với dự án Local hiện tại. Bạn có thể xem đối chiếu dữ liệu & file hồ sơ bên dưới để đồng bộ cả 2 nơi.</span>
                 </div>`
              : ''}
            ${recoveredDriveLinksCount > 0
              ? `<div style="margin-bottom:12px;padding:9px 12px;border-radius:8px;background:#eff6ff;border:1px solid #bfdbfe;color:#1e40af;font-size:0.84rem;display:flex;align-items:center;gap:8px;">
                   <i class="fa-solid fa-wand-magic-sparkles"></i>
                   <span>Đã tự động tìm thấy và khôi phục Link Drive thực tế cho <strong>${recoveredDriveLinksCount}</strong> hồ sơ đang có sẵn tệp trên Google Drive.</span>
                 </div>`
              : ''}
            <table style="width:100%;border-collapse:collapse;font-size:0.85rem;">
              <thead>
                <tr style="background:var(--bg-app);">
                  <th style="padding:9px 10px;text-align:left;border:1px solid var(--border);">Thông số đối chiếu</th>
                  <th style="padding:9px 10px;text-align:left;border:1px solid var(--border);color:#0f766e;"><i class="fa-solid fa-laptop-file"></i> Dữ liệu Local</th>
                  <th style="padding:9px 10px;text-align:left;border:1px solid var(--border);color:#1d4ed8;"><i class="fa-brands fa-google-drive"></i> Dữ liệu Online (Drive)</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td style="padding:8px 10px;border:1px solid var(--border);font-weight:600;">Tên / Nguồn dữ liệu</td>
                  <td style="padding:8px 10px;border:1px solid var(--border);">${localPrj.name || localPrj.id}<br><small style="color:var(--text-muted);">${contractsManager.activeFileHandle?.name || localPrj.source_filename || localPrj.id}</small></td>
                  <td style="padding:8px 10px;border:1px solid var(--border);">${onlineSummary?.project?.name || onlineItem.projectId}<br><small style="color:var(--text-muted);">${onlineItem.fileName}</small></td>
                </tr>
                <tr>
                  <td style="padding:8px 10px;border:1px solid var(--border);font-weight:600;">Thời gian cập nhật</td>
                  <td style="padding:8px 10px;border:1px solid var(--border);">${fmtTime(localTime)}</td>
                  <td style="padding:8px 10px;border:1px solid var(--border);">${fmtTime(onlineTime)}</td>
                </tr>
                <tr>
                  <td style="padding:8px 10px;border:1px solid var(--border);font-weight:600;">Số Hợp đồng & Phụ lục</td>
                  <td style="padding:8px 10px;border:1px solid var(--border);font-weight:700;">${localC.filter((c) => !c.is_cpb).length}</td>
                  <td style="padding:8px 10px;border:1px solid var(--border);font-weight:700;">${onlineSummary?.contractsCount ?? 0}</td>
                </tr>
                <tr>
                  <td style="padding:8px 10px;border:1px solid var(--border);font-weight:600;">Số Đợt thanh toán (ĐN)</td>
                  <td style="padding:8px 10px;border:1px solid var(--border);font-weight:700;">${localP.length}</td>
                  <td style="padding:8px 10px;border:1px solid var(--border);font-weight:700;">${onlineSummary?.paymentsCount ?? 0}</td>
                </tr>
                <tr>
                  <td style="padding:8px 10px;border:1px solid var(--border);font-weight:600;">Số Hồ sơ & Công văn</td>
                  <td style="padding:8px 10px;border:1px solid var(--border);font-weight:700;">${localD.length}</td>
                  <td style="padding:8px 10px;border:1px solid var(--border);font-weight:700;">${onlineSummary?.docsCount ?? 0}</td>
                </tr>
                <tr>
                  <td style="padding:8px 10px;border:1px solid var(--border);font-weight:600;">Tổng giá trị HĐ (Nhóm A / B)</td>
                  <td style="padding:8px 10px;border:1px solid var(--border);">A: ${fmtMoney(sumGrp(localC, 'A'))}<br>B: ${fmtMoney(sumGrp(localC, 'B'))}</td>
                  <td style="padding:8px 10px;border:1px solid var(--border);">A: ${fmtMoney(onlineSummary?.totalValA)}<br>B: ${fmtMoney(onlineSummary?.totalValB)}</td>
                </tr>
              </tbody>
            </table>

            <!-- KHỐI ĐỐI CHIẾU CHI TIẾT FILE HỒ SƠ (LOCAL <-> GOOGLE DRIVE) -->
            <div style="margin-top:16px;border:1px solid var(--border);border-radius:10px;overflow:hidden;">
              <div style="padding:10px 14px;background:var(--bg-app);border-bottom:1px solid var(--border);display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px;">
                <span style="font-weight:700;font-size:0.88rem;"><i class="fa-solid fa-folder-tree" style="color:var(--primary);"></i> Đối chiếu File Hồ sơ (Local ↔ Drive)</span>
                <div style="display:flex;gap:6px;flex-wrap:wrap;">
                  <button type="button" class="button button-primary button-sm cmp-doc-tab" data-tab="onlyLocal" style="font-size:0.75rem;">Chỉ ở Local / Chưa up Drive (${onlyLocalDocs.length})</button>
                  <button type="button" class="button button-outline button-sm cmp-doc-tab" data-tab="onlyOnline" style="font-size:0.75rem;">Chỉ ở Drive (${onlyOnlineDocs.length})</button>
                  <button type="button" class="button button-outline button-sm cmp-doc-tab" data-tab="diff" style="font-size:0.75rem;">Sai khác (${diffDocs.length})</button>
                  <button type="button" class="button button-outline button-sm cmp-doc-tab" data-tab="synced" style="font-size:0.75rem;">Đã khớp (${syncedDocs.length})</button>
                </div>
              </div>
              <div id="cmp-doc-list-panel" style="max-height:220px;overflow-y:auto;background:var(--bg-card);">
                ${renderDocCompareList(onlyLocalDocs, 'Tất cả hồ sơ Local đều đã có trên Drive.')}
              </div>
            </div>
          </div>
          <div style="padding:14px 18px;border-top:1px solid var(--border);background:var(--bg-app);display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:8px;width:100%;box-sizing:border-box;">
            <button type="button" id="btn-cmp-pull" class="button button-outline button-sm" style="border-color:#2563eb;color:#1d4ed8;justify-content:center;white-space:nowrap;"><i class="fa-solid fa-cloud-arrow-down"></i> Online → Local</button>
            <button type="button" id="btn-cmp-push" class="button button-outline button-sm" style="border-color:#0f766e;color:#0f766e;justify-content:center;white-space:nowrap;"><i class="fa-solid fa-cloud-arrow-up"></i> Local → Online</button>
            <button type="button" id="btn-cmp-sync-both" class="button button-primary button-sm" style="justify-content:center;white-space:nowrap;" title="Gộp hồ sơ mới từ Online về Local và đẩy file mới/sửa đổi lên Drive"><i class="fa-solid fa-arrows-rotate"></i> Đồng bộ 2 nơi</button>
          </div>
        </div>
      `;

      const tabData = {
        onlyLocal: { items: onlyLocalDocs, empty: 'Tất cả hồ sơ Local đều đã có trên Drive.' },
        onlyOnline: { items: onlyOnlineDocs, empty: 'Không có hồ sơ nào chỉ tồn tại trên Drive.' },
        diff: { items: diffDocs, empty: 'Không có hồ sơ nào sai khác thông tin.' },
        synced: { items: syncedDocs, empty: 'Chưa có hồ sơ nào khớp cả 2 nơi.' },
      };
      const bindCompareDocRowButtons = () => {
        modal.querySelectorAll('.btn-cmp-open-local-folder').forEach((btn) => {
          btn.addEventListener('click', () => {
            const dId = btn.dataset.docId;
            const d = localDocMap.get(dId) || onlineDocMap.get(dId);
            if (d) contractsManager.handleOpenDocFolder(d);
          });
        });
      };
      bindCompareDocRowButtons();

      modal.querySelectorAll('.cmp-doc-tab').forEach((btn) => {
        btn.addEventListener('click', () => {
          modal.querySelectorAll('.cmp-doc-tab').forEach((b) => {
            b.classList.remove('button-primary');
            b.classList.add('button-outline');
          });
          btn.classList.remove('button-outline');
          btn.classList.add('button-primary');
          const key = btn.dataset.tab;
          const panel = modal.querySelector('#cmp-doc-list-panel');
          if (panel && tabData[key]) {
            panel.innerHTML = renderDocCompareList(tabData[key].items, tabData[key].empty);
            bindCompareDocRowButtons();
          }
        });
      });

      const linkMetadataToLocal = async () => {
        const allPrjs = await db.getAll('projects');
        const p = allPrjs.find((x) => x.id === localPrj.id);
        if (p) {
          p.drive_synced = true;
          p.online_unlinked = false;
          p.linked_online_file_id = onlineItem.fileId;
          const prevList = Array.isArray(p.linked_online_file_ids) ? p.linked_online_file_ids : [];
          p.linked_online_file_ids = Array.from(new Set([...prevList, onlineItem.fileId, onlineItem.projectId]));
          await db.put('projects', p);
        }
      };

      modal.addEventListener('click', (e) => { if (e.target === modal) modal.remove(); });
      modal.querySelector('#btn-close-compare')?.addEventListener('click', () => modal.remove());
      modal.querySelector('#btn-cmp-unlink')?.addEventListener('click', async () => {
        if (isAlreadyLinked) {
          const allPrjs = await db.getAll('projects');
          const p = allPrjs.find((x) => x.id === localPrj.id);
          if (p) {
            p.drive_synced = false;
            p.online_unlinked = true;
            p.linked_online_file_id = '';
            p.linked_online_file_ids = [];
            await db.put('projects', p);
          }
          await contractsManager.loadData();
          contractsManager.render();
          contractsManager.updateProjectSelectorUI();
          this.updateProjectSourceBadge();
          contractsManager.showToast('Đã ngắt liên kết dự án Local với bản Online.', 'info');
        }
        modal.remove();
      });

      modal.querySelector('#btn-cmp-link-only')?.addEventListener('click', async () => {
        await linkMetadataToLocal();
        await contractsManager.loadData();
        contractsManager.render();
        this.updateProjectSourceBadge();
        modal.remove();
        contractsManager.showToast('Đã liên kết dự án Local ↔ Online!', 'success');
      });

      const showQuickSyncStatsModal = async (directionLabel, extraNotes = '') => {
        const [cAll, pAll, dAll] = await Promise.all([
          db.getAll('contracts'),
          db.getAll('payments'),
          db.getAll('documents'),
        ]);
        const cCount = cAll.filter((c) => c.project_id === localPrj.id && !c.is_cpb).length;
        const pCount = pAll.filter((p) => p.project_id === localPrj.id && !p.is_header).length;
        const dCount = dAll.filter((d) => d.project_id === localPrj.id).length;

        document.getElementById('maio-quick-sync-stats')?.remove();
        const rModal = document.createElement('div');
        rModal.id = 'maio-quick-sync-stats';
        rModal.className = 'modal-overlay';
        rModal.style.cssText = 'position:fixed;inset:0;background:rgba(15,23,42,0.55);backdrop-filter:blur(2px);z-index:10010;display:flex;align-items:center;justify-content:center;padding:16px;';
        rModal.innerHTML = `
          <div style="background:var(--bg-card);color:var(--text-main);border:1px solid var(--border);border-radius:12px;width:100%;max-width:520px;box-shadow:0 20px 50px rgba(0,0,0,0.25);overflow:hidden;">
            <div style="padding:14px 18px;border-bottom:1px solid var(--border);display:flex;align-items:center;justify-content:space-between;">
              <div style="font-weight:700;font-size:1.02rem;display:flex;align-items:center;gap:8px;">
                <i class="fa-solid fa-circle-check" style="color:#16a34a;"></i>
                <span>Thống kê Kết quả Đồng bộ</span>
              </div>
              <button type="button" id="btn-close-qstats" class="button button-outline button-sm"><i class="fa-solid fa-xmark"></i></button>
            </div>
            <div style="padding:16px 18px;font-size:0.86rem;">
              <div style="background:var(--bg-app);border:1px solid var(--border);border-radius:8px;padding:10px 12px;margin-bottom:12px;">
                <div><strong>Dự án:</strong> ${escHtml(localPrj.name || localPrj.id)}</div>
                <div><strong>Chiều đồng bộ:</strong> ${escHtml(directionLabel)}</div>
                <div><strong>Thời gian:</strong> ${new Date().toLocaleString('vi-VN')}</div>
                ${extraNotes ? `<div style="margin-top:4px;color:#0f766e;">${extraNotes}</div>` : ''}
              </div>
              <div style="display:grid;grid-template-columns:repeat(3,1fr);gap:8px;text-align:center;">
                <div style="background:#eff6ff;border:1px solid #bfdbfe;border-radius:8px;padding:10px 8px;">
                  <div style="font-size:1.2rem;font-weight:800;color:#1d4ed8;">${cCount}</div>
                  <div style="font-size:0.75rem;color:#1e40af;">Hợp đồng & PL</div>
                </div>
                <div style="background:#f0fdf4;border:1px solid #bbf7d0;border-radius:8px;padding:10px 8px;">
                  <div style="font-size:1.2rem;font-weight:800;color:#15803d;">${pCount}</div>
                  <div style="font-size:0.75rem;color:#166534;">Đợt thanh toán</div>
                </div>
                <div style="background:#fefce8;border:1px solid #fde68a;border-radius:8px;padding:10px 8px;">
                  <div style="font-size:1.2rem;font-weight:800;color:#b45309;">${dCount}</div>
                  <div style="font-size:0.75rem;color:#92400e;">Hồ sơ & CV</div>
                </div>
              </div>
            </div>
            <div style="padding:10px 18px;border-top:1px solid var(--border);background:var(--bg-app);text-align:right;">
              <button type="button" id="btn-ok-qstats" class="button button-primary button-sm">Đóng</button>
            </div>
          </div>
        `;
        document.body.appendChild(rModal);
        const closeR = () => rModal.remove();
        rModal.addEventListener('click', (e) => { if (e.target === rModal) closeR(); });
        rModal.querySelector('#btn-close-qstats')?.addEventListener('click', closeR);
        rModal.querySelector('#btn-ok-qstats')?.addEventListener('click', closeR);
      };

      modal.querySelector('#btn-cmp-push')?.addEventListener('click', async () => {
        await linkMetadataToLocal();
        await contractsManager.loadData();
        modal.remove();
        await contractsManager.saveProjectCPMSOnline();
        this.updateProjectSourceBadge();
        await showQuickSyncStatsModal('Local → Online (Đẩy dữ liệu & file .cpms lên Drive)');
      });

      modal.querySelector('#btn-cmp-pull')?.addEventListener('click', async () => {
        modal.remove();
        await this.openOnlineDriveProject(onlineItem.fileId, onlineItem.projectId);
        await linkMetadataToLocal();
        let savedLocalMsg = '';
        const localSaved = await contractsManager.syncToLocalFile(false, { skipDriveUpload: true });
        if (localSaved && contractsManager.activeFileHandle) {
          savedLocalMsg = `Đã lưu cập nhật vào file Local: <code>${escHtml(contractsManager.activeFileHandle.name)}</code>`;
        }
        await contractsManager.loadData();
        contractsManager.render();
        this.updateProjectSourceBadge();
        await showQuickSyncStatsModal('Online → Local (Cập nhật dữ liệu từ Drive về máy)', savedLocalMsg);
      });

      modal.querySelector('#btn-cmp-sync-both')?.addEventListener('click', async () => {
        modal.remove();
        await linkMetadataToLocal();
        // 1. Gộp các hồ sơ chỉ có trên Online hoặc thiếu Link Drive ở Local vào IndexedDB
        let mergedFromOnline = 0;
        for (const it of onlyOnlineDocs) {
          if (it.online) {
            const cloned = { ...it.online, project_id: localPrj.id };
            await db.put('documents', cloned);
            mergedFromOnline++;
          }
        }
        for (const it of diffDocs) {
          if (it.local && it.online) {
            let changed = false;
            const updatedDoc = { ...it.local };
            if (!updatedDoc.drive_link && it.online.drive_link) {
              updatedDoc.drive_link = it.online.drive_link;
              updatedDoc.drive_file_id = it.online.drive_file_id || updatedDoc.drive_file_id;
              changed = true;
            }
            if (!updatedDoc.supporting_docs && it.online.supporting_docs) {
              updatedDoc.supporting_docs = it.online.supporting_docs;
              changed = true;
            }
            if (changed) {
              await db.put('documents', updatedDoc);
              mergedFromOnline++;
            }
          }
        }
        await contractsManager.loadData();
        contractsManager.updateReminderBadge();
        if (this.currentView === 'cpms') {
          if (this.currentCpmsTab === 'reminder') {
            contractsManager.refreshReminderListAndDetail();
          } else if (this.currentCpmsTab === 'disbursements') {
            contractsManager.renderDisbursementsTab();
          } else if (this.currentCpmsTab === 'overview') {
            await this.updateDashboardStats();
          } else {
            contractsManager.render();
          }
        }
        await contractsManager.syncToLocalFile(false, { skipDriveUpload: true });
        if (mergedFromOnline > 0) {
          contractsManager.showToast(`Đã gộp ${mergedFromOnline} hồ sơ từ Drive về Local. Đang đồng bộ các file mới lên Drive...`, 'info');
        }
        this._pendingSyncReportExtra = { mergedFromOnline };
        // 2. Mở luồng đồng bộ các file Local mới/sửa đổi lên Google Drive + cập nhật Snapshot & .cpms Online
        await this.handleSyncToDrive();
        this.updateProjectSourceBadge();
      });
    } catch (err) {
      modal.remove();
      window.maioAlert?.(`Không thể đọc dữ liệu so sánh từ Drive: ${err.message}`);
    }
  }

  // ==================== BẢNG THÔNG BÁO CÔNG VIỆC TỒN ĐỌNG TOÀN HỆ THỐNG ====================
  initGlobalTodoPanel() {
    this.globalTodoFilter = 'all';
    window.refreshGlobalTodoPanel = () => this.renderGlobalTodoPanel();

    const sidebar = document.getElementById('global-todo-sidebar');
    const backdrop = document.getElementById('global-todo-backdrop');
    const fab = document.getElementById('btn-global-todo-fab');

    const closeDrawer = () => {
      sidebar?.classList.remove('is-drawer-open');
      backdrop?.classList.add('hidden');
    };
    const openDrawer = () => {
      sidebar?.classList.add('is-drawer-open');
      backdrop?.classList.remove('hidden');
      try {
        this.renderGlobalTodoPanel();
      } catch (err) {
        console.error('Lỗi renderGlobalTodoPanel:', err);
      }
    };
    this._closeGlobalTodoDrawer = closeDrawer;

    fab?.addEventListener('click', () => {
      if (sidebar?.classList.contains('is-drawer-open')) closeDrawer();
      else openDrawer();
    });
    backdrop?.addEventListener('click', closeDrawer);

    // Tự động cập nhật nhẹ sau các thao tác click/change trong app
    let refreshTimer = null;
    const scheduleRefresh = () => {
      if (refreshTimer) clearTimeout(refreshTimer);
      refreshTimer = setTimeout(() => this.renderGlobalTodoPanel(), 450);
    };
    document.addEventListener('click', (e) => {
      if (e.target.closest('#global-todo-sidebar') || e.target.closest('#btn-global-todo-fab')) return;
      scheduleRefresh();
    });
    document.addEventListener('change', scheduleRefresh);
    window.addEventListener('storage', scheduleRefresh);

    this.renderGlobalTodoPanel();
  }

  collectGlobalPendingItems() {
    const items = [];
    const todayIso = new Date().toISOString().slice(0, 10);

    try {
      if (!qaqcManager.isInitialized && !qaqcManager._preloadedLocal) {
        qaqcManager.loadFromLocal();
        qaqcManager._preloadedLocal = true;
      }
    } catch (_) {}
    try {
      if (!officeManager.isInitialized && !officeManager._preloadedLocal) {
        officeManager.loadFromLocal();
        officeManager._preloadedLocal = true;
      }
    } catch (_) {}
    try {
      if (!financeManager.isInitialized && !financeManager._preloadedLocal) {
        financeManager.loadFromLocal();
        financeManager._preloadedLocal = true;
      }
    } catch (_) {}

    // 1. Quản lý dự án (CPMS): Hồ sơ tồn đọng (Reminder)
    const contractMap = new Map((contractsManager.contracts || []).map((c) => [c.id, c]));
    const pendingDocs = (contractsManager.documents || [])
      .filter((d) => !contractsManager.isDocCompleted(d))
      .slice()
      .sort((a, b) => String(b.start_date || '').localeCompare(String(a.start_date || '')));
    const escInline = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    const formatShortDocTitle = (doc, ctr, partyCode, isGrpA) => {
      const rawCode = String(doc.doc_no || doc.title || doc.name || '').trim();
      const codeUp = rawCode.toUpperCase();
      const tokens = codeUp.split(/[.\-_\/\s]+/).filter(Boolean);
      const hasTok = (kw) => tokens.some((t) => t === kw || new RegExp(`^${kw}\\d+$`).test(t));

      let dtype = String(doc.category || doc.doc_type || doc.type || '').toUpperCase().trim();
      if (hasTok('FS')) dtype = 'FS';
      else if (hasTok('TT')) dtype = 'TT';
      else if (hasTok('VT')) dtype = 'VT';
      else if (hasTok('VO')) dtype = 'VO';
      else if (hasTok('NOTE')) dtype = 'NOTE';
      else if (hasTok('CV')) dtype = 'CV';
      else if (hasTok('IPC') || codeUp.includes('IPC')) dtype = 'IPC';
      else if (!dtype || dtype === 'OTHER') dtype = 'HS';

      const srcText = `${ctr?.contract_no || ''} ${rawCode}`;
      let appLabel = '';
      const appMatch = srcText.match(/\b(?:APP|PLHD|PLHĐ|PHỤ\s*LỤC|PHU\s*LUC)[\s\-_.:]*(\d{1,3})\b/i);
      if (appMatch) appLabel = `PLHD ${appMatch[1].padStart(2, '0')}`;
      else {
        const pkgMatch = srcText.match(/\bPKG[\s\-_.:]*(\d{1,3})\b/i);
        if (pkgMatch) appLabel = `PKG ${pkgMatch[1].padStart(2, '0')}`;
      }

      const seqMatch = rawCode.match(/(\d+)\s*$/);
      const seqStr = seqMatch ? String(Number(seqMatch[1])).padStart(2, '0') : '';
      const docLabel = seqStr ? `${dtype} ${seqStr}` : (rawCode || dtype);

      const prefixParts = [];
      if (!isGrpA && partyCode) prefixParts.push(partyCode);
      if (appLabel) prefixParts.push(appLabel);
      const bracketText = prefixParts.length ? `[${prefixParts.join(' - ')}]` : '';
      return {
        plain: bracketText ? `${bracketText} ${docLabel}` : docLabel,
        bracketText,
        docLabel,
      };
    };

    pendingDocs.forEach((d) => {
      const c = contractMap.get(d.contract_id);
      const isGrpA = c ? (c.group === 'A' || String(c.id || '').startsWith('A-')) : false;
      const partyName = c?.company_b || c?.company_a || '';
      const partyCode = c
        ? (isGrpA
          ? (c.code_b || c.code_a || c.company_code || contractsManager.getCompanyCodeByName(partyName, 'A'))
          : (c.code_b || c.company_code || contractsManager.getCompanyCodeByName(partyName, 'B')))
        : '';
      const codeColor = partyCode ? contractsManager.getCompanyCodeColor(partyCode) : 'var(--primary)';
      const fmt = formatShortDocTitle(d, c, partyCode, isGrpA);
      const titleHtml = fmt.bracketText
        ? `<span style="color: ${codeColor}; font-weight: 800;">${escInline(fmt.bracketText)}</span> <span>${escInline(fmt.docLabel)}</span>`
        : escInline(fmt.docLabel);
      const contractNoText = c?.contract_no || (d.contract_id ? `Mã cũ: ${d.contract_id}` : 'Chưa gắn hợp đồng');
      items.push({
        id: `cpms-${d.id}`,
        module: 'cpms',
        moduleLabel: 'Dự án',
        title: fmt.plain,
        titleHtml,
        subtitle: contractNoText,
        subtitleHtml: escInline(contractNoText),
        statusText: d.status || 'Pending',
        searchText: [
          d.doc_no, d.title, d.name, d.category, d.other_doctype, d.sub_type1, d.sub_type2,
          d.issuer, d.recipients, d.note, d.status, d.start_date,
          c?.contract_no, c?.company_a, c?.company_b, c?.company_b2,
          c?.code_a, c?.code_b, c?.code_b2, c?.scope_of_work,
        ].filter(Boolean).join(' '),
        action: { type: 'cpms-doc', docId: d.id, contractId: d.contract_id },
      });
    });

    // 2. Quản lý chất lượng (QA/QC): Công việc tiến độ đang thực hiện / quá hạn
    const qData = qaqcManager.data || {};
    const schedules = [
      { id: 'hscl', name: qData.hsclScheduleName || 'Tiến độ HSCL', tasks: qData.scheduleTasks || [] },
      ...((Array.isArray(qData.standaloneSchedules) ? qData.standaloneSchedules : []).map((s) => ({
        id: s.id,
        name: s.name || 'Tiến độ thi công',
        tasks: s.tasks || [],
      }))),
    ];
    schedules.forEach((sch) => {
      (sch.tasks || []).forEach((t) => {
        if (!t || t.type === 'group' || t.type === 'section') return;
        const prog = Number(t.progress ?? 0);
        if (prog >= 100) return;
        const isOverdue = Boolean(t.end && t.end < todayIso);
        const isActive = prog > 0 || (t.start && t.start <= todayIso);
        if (!isOverdue && !isActive) return;
        items.push({
          id: `qaqc-${sch.id}-${t.id || t.name}`,
          module: 'qaqc',
          moduleLabel: 'Chất lượng',
          title: t.name || t.title || 'Công việc tiến độ',
          subtitle: `${sch.name}${t.end ? ` • Hạn ${t.end.split('-').reverse().join('/')}` : ''}`,
          statusText: isOverdue ? `Quá hạn (${prog}%)` : `Đang làm (${prog}%)`,
          searchText: [t.name, t.title, t.code, t.note, t.start, t.end, sch.name].filter(Boolean).join(' '),
          action: { type: 'qaqc-schedule', scheduleId: sch.id },
        });
      });
    });

    // 3. Quản lý văn phòng (Office): Chấm công & KPI chưa chốt
    const oData = officeManager.data || {};
    Object.entries(oData.attendanceByMonth || {}).forEach(([ym, rec]) => {
      if (rec?.status === 'draft') {
        const [y, m] = ym.split('-');
        items.push({
          id: `office-att-${ym}`,
          module: 'office',
          moduleLabel: 'Văn phòng',
          title: `Bảng chấm công Tháng ${m}/${y}`,
          subtitle: 'Chưa chốt bảng công & ăn ca',
          statusText: 'Nháp',
          action: { type: 'office-att', ym },
        });
      }
    });
    (oData.weeklyKpis || []).forEach((w) => {
      if (w?.status === 'draft') {
        items.push({
          id: `office-kw-${w.id}`,
          module: 'office',
          moduleLabel: 'Văn phòng',
          title: `KPI Tuần ${w.label || w.weekStart || w.id}`,
          subtitle: 'Đánh giá KPI tuần chưa hoàn thành',
          statusText: 'Đang làm',
          action: { type: 'office-kpi-week', weekId: w.id },
        });
      }
    });
    Object.entries(oData.monthlyKpis || {}).forEach(([ym, mRec]) => {
      if (mRec?.status === 'draft') {
        const [y, m] = ym.split('-');
        items.push({
          id: `office-km-${ym}`,
          module: 'office',
          moduleLabel: 'Văn phòng',
          title: `KPI Tháng ${m}/${y}`,
          subtitle: 'Đánh giá KPI Mẫu 2026 chưa hoàn thành',
          statusText: 'Đang làm',
          action: { type: 'office-kpi-month', ym },
        });
      }
    });
    const kv2 = oData.kpiV2 || {};
    const kv2Editing = officeManager?.kpiV2EditingKeys || {};
    Object.entries(kv2.monthPeriods || {}).forEach(([ym, pRec]) => {
      const isEditing = Boolean(kv2Editing[`month_${ym}`]);
      if (pRec?.status === 'draft' || isEditing) {
        const [y, m] = ym.split('-');
        const forms = Object.values(pRec.personalForms || {});
        const doneCount = forms.filter((f) => Boolean(f?.submitted) || (f?.items || []).some((x) => String(x?.title || '').trim() !== '')).length;
        items.push({
          id: `office-kv2m-${ym}`,
          module: 'office',
          moduleLabel: 'Văn phòng',
          title: `KPI Tháng ${m}/${y} (Mẫu 2027)`,
          subtitle: `Đã nộp ${doneCount}/${forms.length || 0} cán bộ • ${pRec.deptName || 'Ban ĐHDA'}`,
          statusText: isEditing && pRec?.status === 'saved' ? 'Đang chỉnh sửa' : 'Đang nhập',
          searchText: `${pRec.deptName || ''} ${pRec.deptLead || ''} KPI Thang ${m}/${y} Mau 2`,
          action: { type: 'office-kpiv2-month', ym },
        });
      }
    });
    Object.entries(kv2.weekPeriods || {}).forEach(([wk, pRec]) => {
      const isEditing = Boolean(kv2Editing[`week_${wk}`]);
      if (pRec?.status === 'draft' || isEditing) {
        const fromVn = pRec.fromDate ? pRec.fromDate.split('-').reverse().join('/') : wk;
        const toVn = pRec.toDate ? pRec.toDate.split('-').reverse().join('/') : '';
        items.push({
          id: `office-kv2w-${wk}`,
          module: 'office',
          moduleLabel: 'Văn phòng',
          title: `KPI Tuần ${fromVn}${toVn ? ` - ${toVn}` : ''} (Mẫu 2027)`,
          subtitle: `Chỉ huy trưởng • ${pRec.deptLead || pRec.deptName || ''}`,
          statusText: isEditing && pRec?.status === 'saved' ? 'Đang chỉnh sửa' : 'Đang nhập',
          searchText: `${pRec.deptName || ''} ${pRec.deptLead || ''} KPI Tuan ${fromVn} ${toVn} Mau 2`,
          action: { type: 'office-kpiv2-week', weekStart: wk },
        });
      }
    });

    // 4. Quản lý tài chính (Finance): Đợt thu phí / quỹ chưa thu đủ 100%
    if (typeof financeManager.getSortedCampaignEntries === 'function') {
      const openCampaigns = financeManager.getSortedCampaignEntries().filter((e) => !e.isDone);
      openCampaigns.forEach(({ cmp, stats }) => {
        const remTxt = typeof financeManager.formatMoney === 'function' ? financeManager.formatMoney(stats.remaining) : `${stats.remaining} đ`;
        items.push({
          id: `fin-cmp-${cmp.id}`,
          module: 'finance',
          moduleLabel: 'Tài chính',
          title: cmp.name || 'Đợt thu phí / Quỹ',
          subtitle: `Còn phải thu: ${remTxt}${cmp.dueDate ? ` • Hạn ${cmp.dueDate.split('-').reverse().join('/')}` : ''}`,
          statusText: `${stats.pct}%`,
          searchText: [
            cmp.name, cmp.projectName, cmp.description, cmp.dueDate,
            ...((cmp.items || []).map((x) => `${x.unitName || ''} ${x.signer || ''} ${x.note || ''}`)),
          ].filter(Boolean).join(' '),
          action: { type: 'finance-campaign', campaignId: cmp.id },
        });
      });
    }

    return items;
  }

  navigateToGlobalPendingItem(item) {
    if (!item?.action) return;
    this.selectedGlobalTodoId = item.id;
    this._closeGlobalTodoDrawer?.();
    const act = item.action;
    if (act.type === 'cpms-doc') {
      contractsManager.reminderSearchQuery = '';
      contractsManager.reminderTypeFilter = 'ALL';
      contractsManager.reminderGroupFilter = 'ALL';
      contractsManager.reminderOrphanOnly = false;
      contractsManager.selectedReminderDocId = act.docId;
      this.currentCpmsTab = 'reminder';
      this.switchView('cpms');
      requestAnimationFrame(() => {
        setTimeout(() => {
          const row = document.querySelector(`#reminder-table-tbody tr[data-doc-id="${act.docId}"]`);
          row?.scrollIntoView({ block: 'center', behavior: 'smooth' });
        }, 40);
      });
    } else if (act.type === 'qaqc-schedule') {
      qaqcManager.activeTab = 'schedule';
      qaqcManager.activeScheduleId = act.scheduleId || 'hscl';
      this.switchView('qaqc');
    } else if (act.type === 'office-att') {
      officeManager.currentTab = 'attendance';
      officeManager.selectedMonth = act.ym;
      this.switchView('office');
    } else if (act.type === 'office-kpi-week') {
      officeManager.currentTab = 'kpi';
      officeManager.kpiTemplate = 'v1';
      officeManager.kpiV1Mode = 'week';
      officeManager.selectedWeekId = act.weekId;
      this.switchView('office');
    } else if (act.type === 'office-kpi-month') {
      officeManager.currentTab = 'kpi';
      officeManager.kpiTemplate = 'v1';
      officeManager.kpiV1Mode = 'month';
      officeManager.selectedKpiMonth = act.ym;
      this.switchView('office');
    } else if (act.type === 'office-kpiv2-month') {
      officeManager.currentTab = 'kpi';
      officeManager.kpiTemplate = 'v2';
      officeManager.kpiV2Mode = 'month';
      officeManager.selectedKpiV2Month = act.ym;
      this.switchView('office');
    } else if (act.type === 'office-kpiv2-week') {
      officeManager.currentTab = 'kpi';
      officeManager.kpiTemplate = 'v2';
      officeManager.kpiV2Mode = 'week';
      officeManager.selectedKpiV2WeekStart = act.weekStart;
      this.switchView('office');
    } else if (act.type === 'finance-campaign') {
      financeManager.activeMainTab = 'fund';
      financeManager.activeFundArea = 'campaigns';
      financeManager.selectedCampaignId = act.campaignId;
      this.switchView('finance');
      requestAnimationFrame(() => {
        setTimeout(() => {
          document.querySelector('.fund-campaign-card.active')?.scrollIntoView({ block: 'center', behavior: 'smooth' });
        }, 40);
      });
    }
    this.renderGlobalTodoPanel({ scrollToActive: true });
  }

  renderGlobalTodoPanel(opts = {}) {
    const sidebar = document.getElementById('global-todo-sidebar');
    if (!sidebar) return;

    const prevListEl = sidebar.querySelector('#global-todo-list-body');
    const prevScrollTop = prevListEl ? prevListEl.scrollTop : 0;

    const wasSearchFocused = document.activeElement?.id === 'global-todo-search';
    const selStart = wasSearchFocused ? document.activeElement.selectionStart : null;
    const selEnd = wasSearchFocused ? document.activeElement.selectionEnd : null;

    const allItems = this.collectGlobalPendingItems();
    const counts = {
      all: allItems.length,
      cpms: allItems.filter((x) => x.module === 'cpms').length,
      qaqc: allItems.filter((x) => x.module === 'qaqc').length,
      office: allItems.filter((x) => x.module === 'office').length,
      finance: allItems.filter((x) => x.module === 'finance').length,
    };

    const fabBadge = document.getElementById('global-todo-fab-badge');
    if (fabBadge) {
      fabBadge.textContent = String(counts.all);
      fabBadge.style.display = counts.all > 0 ? 'inline-flex' : 'none';
    }

    const activeFilter = this.globalTodoFilter || 'all';
    const searchQuery = String(this.globalTodoSearch || '').trim();
    const normTxt = (s) => String(s ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').toLowerCase();
    const esc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

    const getVisibleItems = () => {
      const byMod = activeFilter === 'all' ? allItems : allItems.filter((x) => x.module === activeFilter);
      const qNorm = normTxt(this.globalTodoSearch || '').trim();
      if (!qNorm) return byMod;
      const tokens = qNorm.split(/\s+/).filter(Boolean);
      return byMod.filter((it) => {
        const hay = normTxt(`${it.title} ${it.subtitle} ${it.moduleLabel} ${it.statusText} ${it.searchText || ''}`);
        return tokens.every((tk) => hay.includes(tk));
      });
    };

    const filters = [
      { key: 'all', label: 'Tất cả', count: counts.all },
      { key: 'cpms', label: 'Dự án', count: counts.cpms },
      { key: 'qaqc', label: 'Chất lượng', count: counts.qaqc },
      { key: 'office', label: 'Văn phòng', count: counts.office },
      { key: 'finance', label: 'Tài chính', count: counts.finance },
    ];

    sidebar.innerHTML = `
      <div class="global-todo-header">
        <h3 class="global-todo-title" style="flex-shrink: 0; white-space: nowrap;">
          <i class="fa-solid fa-bell" style="color: var(--primary);"></i>
          <span>Việc tồn đọng</span>
          <span class="global-todo-count-badge">${counts.all}</span>
        </h3>
        <input type="text" id="global-todo-search" class="form-control" value="${esc(searchQuery)}" placeholder="Tìm..." title="Tìm nhanh công việc tồn đọng" style="flex: 1 1 70px; min-width: 60px; height: 26px; font-size: 0.74rem; padding: 2px 7px; border-radius: 6px;">
        <div style="display: flex; align-items: center; gap: 4px; flex-shrink: 0;">
          <button type="button" id="btn-refresh-global-todo" class="button button-outline button-sm" style="padding: 3px 7px; font-size: 0.72rem;" title="Làm mới danh sách">
            <i class="fa-solid fa-rotate"></i>
          </button>
          <button type="button" class="btn-close-global-todo" id="btn-close-global-todo" aria-label="Đóng">
            <i class="fa-solid fa-xmark"></i>
          </button>
        </div>
      </div>

      <div class="global-todo-filters">
        ${filters.map((f) => `
          <button type="button" class="global-todo-filter-btn ${activeFilter === f.key ? 'active' : ''}" data-todo-filter="${f.key}">
            <span>${f.label}</span>
            <span>(${f.count})</span>
          </button>
        `).join('')}
      </div>

      <div class="global-todo-list" id="global-todo-list-body"></div>
    `;

    const renderListBody = () => {
      const listEl = sidebar.querySelector('#global-todo-list-body');
      if (!listEl) return;
      const visibleItems = getVisibleItems();
      listEl.innerHTML = visibleItems.length === 0 ? `
        <div class="global-todo-empty">
          <i class="fa-regular fa-circle-check" style="font-size: 1.8rem; color: #10b981; display: block; margin-bottom: 8px;"></i>
          Không tìm thấy công việc tồn đọng nào phù hợp.
        </div>
      ` : visibleItems.map((it, idx) => `
        <button type="button" class="global-todo-item ${it.id === this.selectedGlobalTodoId ? 'is-active' : ''}" data-mod="${it.module}" data-todo-idx="${idx}" title="Bấm để đi đến nơi làm việc">
          <div class="global-todo-item-top">
            <span class="global-todo-mod-tag mod-${it.module}">${esc(it.moduleLabel)}</span>
            <span class="global-todo-status">${esc(it.statusText)}</span>
          </div>
          <div class="global-todo-item-title">${it.titleHtml || esc(it.title)}</div>
          <div class="global-todo-item-sub">${it.subtitleHtml || esc(it.subtitle)}</div>
        </button>
      `).join('');

      listEl.querySelectorAll('.global-todo-item').forEach((btn) => {
        btn.addEventListener('click', () => {
          const idx = Number(btn.getAttribute('data-todo-idx'));
          if (visibleItems[idx]) this.navigateToGlobalPendingItem(visibleItems[idx]);
        });
      });

      if (opts.scrollToActive) {
        const activeBtn = listEl.querySelector('.global-todo-item.is-active');
        activeBtn?.scrollIntoView({ block: 'nearest' });
      } else if (prevScrollTop > 0) {
        listEl.scrollTop = prevScrollTop;
      }
    };

    renderListBody();

    const searchInput = sidebar.querySelector('#global-todo-search');
    searchInput?.addEventListener('input', (e) => {
      this.globalTodoSearch = e.target.value;
      renderListBody();
    });
    if (wasSearchFocused && searchInput) {
      searchInput.focus();
      if (selStart !== null && selEnd !== null) {
        try { searchInput.setSelectionRange(selStart, selEnd); } catch (_) {}
      }
    }

    sidebar.querySelector('#btn-refresh-global-todo')?.addEventListener('click', () => {
      this.globalTodoSearch = '';
      this.renderGlobalTodoPanel();
    });
    sidebar.querySelector('#btn-close-global-todo')?.addEventListener('click', () => this._closeGlobalTodoDrawer?.());
    sidebar.querySelectorAll('[data-todo-filter]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.globalTodoFilter = btn.getAttribute('data-todo-filter') || 'all';
        this.renderGlobalTodoPanel();
      });
    });
  }
}

function initSubnavHorizontalScroll() {
  document.querySelectorAll('.subnav-scroll-track').forEach((track) => {
    if (track.dataset.scrollBound === '1') return;
    track.dataset.scrollBound = '1';

    track.addEventListener('wheel', (e) => {
      if (Math.abs(e.deltaY) > Math.abs(e.deltaX)) {
        e.preventDefault();
        track.scrollLeft += e.deltaY;
      }
    }, { passive: false });

    let isDown = false;
    let startX = 0;
    let startScrollLeft = 0;
    let movedDist = 0;
    let suppressClick = false;

    track.addEventListener('mousedown', (e) => {
      if (e.button !== 0) return;
      isDown = true;
      movedDist = 0;
      startX = e.pageX;
      startScrollLeft = track.scrollLeft;
      track.classList.add('is-dragging');
    });

    window.addEventListener('mousemove', (e) => {
      if (!isDown) return;
      const dx = e.pageX - startX;
      movedDist = Math.abs(dx);
      if (movedDist > 4) track.scrollLeft = startScrollLeft - dx;
    });

    window.addEventListener('mouseup', () => {
      if (!isDown) return;
      isDown = false;
      track.classList.remove('is-dragging');
      if (movedDist > 5) {
        suppressClick = true;
        setTimeout(() => { suppressClick = false; }, 60);
      }
    });

    track.addEventListener('click', (e) => {
      if (suppressClick) {
        e.preventDefault();
        e.stopPropagation();
        return;
      }
      const btn = e.target.closest('.cpms-subtab-btn');
      if (btn) {
        btn.scrollIntoView({ behavior: 'smooth', inline: 'nearest', block: 'nearest' });
      }
    }, true);
  });
}

// Khởi chạy khi DOM sẵn sàng
document.addEventListener('DOMContentLoaded', () => {
  initSubnavHorizontalScroll();
  const app = new App();
  window.__MAIO_APP__ = app;
  window.app = app;
  app.init();
});
