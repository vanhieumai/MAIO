/**
 * MAIO — Phân hệ Thư viện (Quy chuẩn, Biểu mẫu, Tham khảo, Checklist kiểm tra)
 * Tạm thời tiếp nhận công cụ Checklist kiểm tra từ Quản lý Chất lượng,
 * đồng bộ dữ liệu trực tiếp với qaqcManager để không mất dữ liệu đã tạo.
 */

import { qaqcManager } from './qaqc.js?v=8.7';
import { libraryContractsManager } from './library-contracts.js?v=1.3';

class LibraryManager {
  constructor() {
    this.activeTab = 'checklist'; // rules | templates | refs | checklist
    this._subnavBound = false;
  }

  async init(defaultTab = null) {
    if (defaultTab) this.activeTab = defaultTab;
    if (!qaqcManager.isInitialized) {
      await qaqcManager.init({ skipRender: true });
    }
    this.bindSubnav();
    this.render();
  }

  bindSubnav() {
    if (this._subnavBound) return;
    this._subnavBound = true;
    document.querySelectorAll('#library-subnav-bar [data-lib-tab]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        if (this.activeTab === 'checklist') {
          qaqcManager.collectActiveChecklistFromDom?.();
        }
        this.activeTab = btn.getAttribute('data-lib-tab') || 'rules';
        document.querySelectorAll('#library-subnav-bar [data-lib-tab]').forEach((b) => {
          b.classList.toggle('active', b.getAttribute('data-lib-tab') === this.activeTab);
        });
        if (this.activeTab === 'checklist' && !qaqcManager.isInitialized) {
          await qaqcManager.init({ skipRender: true });
        }
        this.render();
      });
    });
  }

  renderPlaceholder(icon, title, desc) {
    return `
      <div class="card" style="text-align: center; padding: 48px 24px; margin-top: 10px;">
        <i class="fa-solid ${icon}" style="font-size: 2.8rem; color: var(--primary); margin-bottom: 14px;"></i>
        <h2 style="font-size: 1.2rem; font-weight: 700; margin-bottom: 8px;">${title}</h2>
        <p style="color: var(--text-muted); max-width: 620px; margin: 0 auto;">${desc}</p>
      </div>
    `;
  }

  render() {
    document.querySelectorAll('#library-subnav-bar [data-lib-tab]').forEach((b) => {
      b.classList.toggle('active', b.getAttribute('data-lib-tab') === this.activeTab);
    });

    const root = document.getElementById('library-module-root');
    if (!root) return;

    if (this.activeTab === 'checklist') {
      root.innerHTML = `<div id="library-checklist-wrap">${qaqcManager.renderChecklistsTab()}</div>`;
      qaqcManager.bindChecklistEvents(root);
      root.querySelectorAll('.qaqc-go-settings-btn').forEach((btn) => {
        btn.addEventListener('click', () => {
          qaqcManager.activeTab = 'settings';
          qaqcManager.settingsSubTab = 'project';
          window.app?.switchView('qaqc');
        });
      });
      return;
    }

    if (this.activeTab === 'contracts') {
      libraryContractsManager.render(root);
      return;
    }

    if (this.activeTab === 'rules') {
      root.innerHTML = this.renderPlaceholder(
        'fa-book',
        'Quy chuẩn & Tiêu chuẩn kỹ thuật',
        'Thư viện TCVN, QCVN, tiêu chuẩn nghiệm thu vật liệu và thi công dùng chung. Dữ liệu dự án kết nối tại thư mục MAIO_Data/04_ThuVien/.'
      );
    } else if (this.activeTab === 'templates') {
      root.innerHTML = this.renderPlaceholder(
        'fa-file-lines',
        'Biểu mẫu dùng chung',
        'Lưu trữ các biểu mẫu biên bản, hồ sơ trình duyệt vật liệu, phiếu kiểm tra chất lượng chuẩn của công ty.'
      );
    } else {
      root.innerHTML = this.renderPlaceholder(
        'fa-folder-tree',
        'Tài liệu tham khảo',
        'Tập hợp hướng dẫn nội bộ, quy trình QA/QC và tài liệu đào tạo nhân sự hiện trường.'
      );
    }
  }
}

export const libraryManager = new LibraryManager();
