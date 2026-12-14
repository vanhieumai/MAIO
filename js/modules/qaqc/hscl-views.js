/**
 * MAIO — Giao diện & sự kiện Sổ HSCL (Đợt 1: Shell, Tổng quan, Báo cáo tổng hợp, Cài đặt 6 mục, Tìm kiếm Ctrl+K)
 */

import {
  HSCL_SIDEBAR_GROUPS,
  PERMISSION_MODULES,
  DEFAULT_ROLE_MATRIX,
  DEFAULT_SHARED_WORKS,
  buildDefaultSummaryReportHtml,
} from './hscl-defaults.js?v=1.0';

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function fmtDateVi(iso) {
  if (!iso) return '—';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return String(iso);
  return `${m[3]}/${m[2]}/${m[1]}`;
}

export function getHsclProjectStats(mgr) {
  const cfg = mgr.getActiveProjectConfig();
  const data = mgr.data || {};
  const submissions = Array.isArray(data.submissions) ? data.submissions : [];
  const materials = Array.isArray(data.materials) ? data.materials : [];
  const acceptances = Array.isArray(data.acceptances) ? data.acceptances : [];
  const tests = Array.isArray(data.tests) ? data.tests : [];
  const ncrs = Array.isArray(data.ncrs) ? data.ncrs : [];

  const subDone = submissions.filter((s) => s.status === 'Hoàn tất' || s.status === 'Đã ký').length;
  const accDone = acceptances.filter((a) => a.status === 'Đã ký').length;
  const matDone = materials.filter((m) => m.status === 'Đã duyệt').length;
  const testPending = tests.filter((t) => t.status === 'Chờ kết quả').length;
  const ncrOpen = ncrs.filter((n) => n.status !== 'Đã đóng').length;

  // Đếm tiến độ điền thông tin Dự án & các bên + Biểu mẫu
  const projectFields = [
    cfg.projectCode, cfg.projectName, cfg.location, cfg.projectScope,
    cfg.startDate, cfg.endDate, cfg.investor, cfg.supervisionConsultant,
    cfg.generalContractor, cfg.managementBoard, cfg.qaqcLead,
  ];
  const filledProject = projectFields.filter((v) => String(v || '').trim()).length
    + (cfg.contractors?.length || 0)
    + (cfg.investorSigners?.length || 0)
    + (cfg.tvgsSigners?.length || 0)
    + (cfg.generalContractorSigners?.length || 0);
  const totalProject = Math.max(15, projectFields.length + 10);

  const ps = data.printSettings || {};
  const printFields = [
    ps.companyHeader, ps.subHeader, ps.cityName, ps.docPrefix,
    ps.preparerName, ps.directorName, ps.tvgsName, ps.showLogos ? '1' : '',
  ];
  const filledPrint = printFields.filter((v) => String(v || '').trim()).length;

  // Tính ngày thi công
  let elapsedDays = 0;
  let totalDays = 0;
  let remainDays = 0;
  if (cfg.startDate && cfg.endDate) {
    const start = new Date(cfg.startDate);
    const end = new Date(cfg.endDate);
    const now = new Date();
    if (!Number.isNaN(start.getTime()) && !Number.isNaN(end.getTime()) && end >= start) {
      totalDays = Math.max(1, Math.round((end - start) / 86400000) + 1);
      elapsedDays = Math.max(0, Math.min(totalDays, Math.round((now - start) / 86400000) + 1));
      remainDays = Math.max(0, Math.round((end - now) / 86400000));
    }
  }

  return {
    subDone, subTotal: submissions.length,
    accDone, accTotal: acceptances.length,
    matDone, matTotal: materials.length,
    testPending, ncrOpen,
    filledProject, totalProject,
    filledPrint, totalPrint: printFields.length,
    elapsedDays, totalDays, remainDays,
    endDateText: fmtDateVi(cfg.endDate),
  };
}

export function renderHsclShell(mgr, bodyHtml) {
  const cfg = mgr.getActiveProjectConfig();
  const stats = getHsclProjectStats(mgr);
  const data = mgr.data || {};
  const badgeValues = {
    submissions: stats.subTotal,
    materials: stats.matTotal,
    acceptance: stats.accTotal,
    tests: stats.testPending,
    ncr: stats.ncrOpen,
    dailyLog: (data.dailyLogs || []).length,
    standards: (data.standards || []).length,
    templates: (data.templates || []).length,
    settingsAlert: Math.max(0, 6 - (cfg.projectName ? 1 : 0) - ((data.areas || []).length ? 1 : 0)),
  };

  const savedProjects = Object.entries(data.projectsById || {});
  const cpmsProjects = mgr.cpmsProjects || [];
  const activeKey = data.activeProjectId || cfg.sourceProjectId || cfg.projectCode || cfg.projectName || '';

  const projectOptions = [];
  const seenKeys = new Set();
  savedProjects.forEach(([k, p]) => {
    seenKeys.add(k);
    projectOptions.push({ key: k, label: p.projectName || k });
  });
  cpmsProjects.forEach((p) => {
    if (!seenKeys.has(p.id)) {
      projectOptions.push({ key: `cpms:${p.id}`, label: `${p.name} (CPMS)` });
    }
  });

  const isDark = document.documentElement.getAttribute('data-theme') === 'dark';

  return `
    <div class="hscl-shell ${mgr.sidebarCollapsed ? 'sidebar-collapsed' : ''}" id="hscl-shell">
      <aside class="hscl-sidebar">
        <div class="hscl-brand">
          <button type="button" class="btn-side-menu-toggle" title="Menu phân hệ MAIO" style="background:none; border:none; color:#94a3b8; cursor:pointer; padding:2px 4px;">
            <i class="fa-solid fa-arrow-left"></i>
          </button>
          <span class="hscl-brand-badge">HS</span>
          <span class="hscl-brand-title">Sổ HSCL</span>
          <span class="hscl-brand-ver">v1.0</span>
        </div>

        <button type="button" class="hscl-sidebar-toggle" id="hscl-btn-collapse-sidebar">
          <i class="fa-solid fa-bars"></i>
          <span class="hscl-nav-label">Thu gọn menu</span>
        </button>

        <button type="button" class="hscl-mobile-menu-btn btn-side-menu-toggle" aria-label="Ẩn/hiện menu phân hệ" title="Ẩn / Hiện menu phân hệ & tài khoản">
          <i class="fa-solid fa-bars"></i>
        </button>

        <nav class="hscl-nav-scroll">
          ${HSCL_SIDEBAR_GROUPS.map((grp) => `
            ${grp.title ? `<div class="hscl-nav-group-title">${grp.title}</div>` : ''}
            ${grp.items.map((item) => {
              const badgeVal = item.badgeKey ? badgeValues[item.badgeKey] : null;
              const showBadge = badgeVal !== null && badgeVal !== undefined && !(item.badgeDanger && badgeVal === 0);
              return `
                <button type="button" class="hscl-nav-item ${mgr.activeTab === item.id ? 'active' : ''}" data-hscl-tab="${item.id}" title="${esc(item.label)}">
                  <i class="fa-solid ${item.icon}"></i>
                  <span class="hscl-nav-label">${esc(item.label)}</span>
                  ${showBadge ? `<span class="hscl-nav-badge ${item.badgeDanger ? 'danger' : ''}">${badgeVal}</span>` : ''}
                </button>
              `;
            }).join('')}
          `).join('')}
        </nav>
      </aside>

      <div class="hscl-main">
        <header class="hscl-topbar">
          <select id="hscl-topbar-project-select" class="hscl-project-select" title="Chọn dự án Sổ HSCL">
            <option value="">-- Chọn / Cấu hình dự án --</option>
            ${projectOptions.map((o) => `<option value="${esc(o.key)}" ${o.key === activeKey ? 'selected' : ''}>${esc(o.label)}</option>`).join('')}
          </select>

          <button type="button" id="hscl-btn-new-project" class="hscl-btn-accent">
            <i class="fa-solid fa-plus"></i> Dự án mới
          </button>

          <button type="button" id="hscl-btn-global-search" class="hscl-search-trigger" title="Tìm kiếm nhanh (Ctrl+K)">
            <i class="fa-solid fa-magnifying-glass"></i>
            <span>Tìm kiếm...</span>
            <span class="hscl-kbd">Ctrl K</span>
          </button>

          <div class="hscl-top-stats">
            <button type="button" id="hscl-btn-sync-drive" class="btn-theme-toggle" title="Đồng bộ dữ liệu Chất lượng lên Google Drive">
              <i class="fa-brands fa-google-drive" style="color: #2563eb;"></i>
              <span>Đồng bộ</span>
            </button>
            <button type="button" class="btn-theme-toggle js-theme-toggle" title="Chuyển giao diện Sáng / Tối">
              <i class="fa-solid ${isDark ? 'fa-sun' : 'fa-moon'} js-theme-toggle-icon"></i>
              <span class="js-theme-toggle-label">${isDark ? 'Sáng' : 'Tối'}</span>
            </button>
            <div class="hscl-duration-pill">
              <div class="hscl-duration-col">
                <span>Ngày thi công</span>
                <strong>${stats.totalDays ? `${stats.elapsedDays} / ${stats.totalDays}` : '—'}</strong>
              </div>
              <div class="hscl-duration-col">
                <span>Kết thúc</span>
                <strong>${stats.endDateText}</strong>
              </div>
              <div class="hscl-duration-col">
                <span>Còn</span>
                <strong>${stats.totalDays ? `${stats.remainDays} ngày` : '—'}</strong>
              </div>
            </div>
          </div>
        </header>

        <div class="hscl-content">
          ${bodyHtml}
        </div>
      </div>
    </div>
  `;
}

export function renderHsclOverview(mgr) {
  const cfg = mgr.getActiveProjectConfig();
  const data = mgr.data || {};
  const stats = getHsclProjectStats(mgr);

  const pct = (done, total) => (total > 0 ? Math.round((done / total) * 100) : 0);
  const subPct = pct(stats.subDone, stats.subTotal);
  const accPct = pct(stats.accDone, stats.accTotal);
  const matPct = pct(stats.matDone, stats.matTotal);

  const upcomingItems = [
    ...(data.acceptances || []).map((a) => ({ date: a.acceptDate || a.requestDate || '', title: a.name, sub: `Nghiệm thu • ${a.area || ''}` })),
    ...(data.submissions || []).map((s) => ({ date: s.dueDate || '', title: s.name, sub: `Hồ sơ trình ký • ${s.status || ''}` })),
  ].filter((x) => x.date).slice(0, 7);

  const recentLogs = (data.auditLogs || []).slice(0, 8);
  const cpmsContracts = (mgr.cpmsContractsSummary || []).slice(0, 6);

  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Tổng quan</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Tổng quan</h1>
        <p class="hscl-page-subtitle">
          ${cfg.projectName ? `${esc(cfg.projectName)}${cfg.projectScope ? ` · ${esc(cfg.projectScope)}` : ''}` : 'Chưa chọn dự án — bấm "+ Dự án mới" hoặc vào Cài đặt để nạp thông tin từ Quản lý Dự án.'}
        </p>
      </div>
      <button type="button" id="hscl-btn-open-report" class="hscl-btn-accent">
        <i class="fa-solid fa-file-lines"></i> Báo cáo tổng hợp
      </button>
    </div>

    <div class="hscl-kpi-grid">
      <div class="hscl-kpi-card">
        <div class="hscl-kpi-label">Hồ sơ hoàn tất ký</div>
        <div class="hscl-kpi-value">${stats.subDone}/${stats.subTotal}</div>
        <div class="hscl-kpi-bar"><div class="hscl-kpi-bar-fill" style="width:${subPct}%;"></div></div>
        <div class="hscl-kpi-pct">${subPct}%</div>
      </div>
      <div class="hscl-kpi-card">
        <div class="hscl-kpi-label">Biên bản nghiệm thu đã ký</div>
        <div class="hscl-kpi-value">${stats.accDone}/${stats.accTotal}</div>
        <div class="hscl-kpi-bar"><div class="hscl-kpi-bar-fill" style="width:${accPct}%;"></div></div>
        <div class="hscl-kpi-pct">${accPct}%</div>
      </div>
      <div class="hscl-kpi-card">
        <div class="hscl-kpi-label">Vật liệu được duyệt</div>
        <div class="hscl-kpi-value">${stats.matDone}/${stats.matTotal}</div>
        <div class="hscl-kpi-bar"><div class="hscl-kpi-bar-fill" style="width:${matPct}%;"></div></div>
        <div class="hscl-kpi-pct">${matPct}%</div>
      </div>
      <div class="hscl-kpi-card">
        <div class="hscl-kpi-label">Mẫu chờ kết quả</div>
        <div class="hscl-kpi-value">${stats.testPending}</div>
        <div class="hscl-kpi-pct" style="margin-top:auto;">Thí nghiệm</div>
      </div>
      <div class="hscl-kpi-card">
        <div class="hscl-kpi-label">NCR/RFI đang mở</div>
        <div class="hscl-kpi-value">${stats.ncrOpen}</div>
        <div class="hscl-kpi-pct" style="margin-top:auto;">Cần xử lý</div>
      </div>
    </div>

    <div class="hscl-dash-grid">
      <div class="hscl-panel">
        <div class="hscl-panel-head">
          <h3 class="hscl-panel-title">Sắp đến hạn</h3>
          <span class="hscl-panel-sub">14 ngày tới</span>
        </div>
        ${upcomingItems.length ? upcomingItems.map((it) => `
          <div class="hscl-list-item">
            <span class="hscl-list-date">${fmtDateVi(it.date)}</span>
            <div>
              <div style="font-weight:600;">${esc(it.title)}</div>
              <div style="font-size:0.74rem; color:var(--text-muted);">${esc(it.sub)}</div>
            </div>
          </div>
        `).join('') : `
          <div style="color:var(--text-muted); font-size:0.82rem; padding:18px 0;">
            Chưa có đầu việc sắp đến hạn. Dữ liệu sẽ tự tổng hợp khi bổ sung Hồ sơ trình ký và Nghiệm thu ở Đợt 2.
          </div>
        `}
      </div>

      <div class="hscl-panel">
        <div class="hscl-panel-head">
          <h3 class="hscl-panel-title">Hợp đồng &amp; BOQ</h3>
        </div>
        ${cpmsContracts.length ? cpmsContracts.map((c) => `
          <div class="hscl-list-item">
            <div style="flex:1; min-width:0;">
              <div style="font-weight:700;">${esc(c.contractNo || 'HĐ')} — ${esc(c.partyB || '')}</div>
              <div style="font-size:0.74rem; color:var(--text-muted);">${esc(c.scope || '')}</div>
            </div>
          </div>
        `).join('') : `
          <div style="color:var(--text-muted); font-size:0.82rem; padding:18px 0;">
            Chưa có hợp đồng liên kết. Chọn dự án từ Quản lý Dự án trong mục <strong>Cài đặt &rsaquo; Dự án &amp; các bên</strong> để đồng bộ.
          </div>
        `}
      </div>

      <div class="hscl-panel">
        <div class="hscl-panel-head">
          <h3 class="hscl-panel-title">Hoạt động gần đây</h3>
        </div>
        ${recentLogs.length ? recentLogs.map((l) => `
          <div class="hscl-list-item">
            <span class="hscl-list-date">${fmtDateVi(l.at)}</span>
            <div>
              <div style="font-weight:600;">${esc(l.action)}</div>
              <div style="font-size:0.74rem; color:var(--text-muted);">${esc(l.detail || '')}</div>
            </div>
          </div>
        `).join('') : `
          <div style="color:var(--text-muted); font-size:0.82rem; padding:18px 0;">
            Chưa có hoạt động nào được ghi nhận.
          </div>
        `}
      </div>
    </div>
  `;
}

export function renderHsclSettings(mgr) {
  const stats = getHsclProjectStats(mgr);
  const sub = mgr.settingsSubTab || 'project';
  const data = mgr.data || {};
  const ps = data.printSettings || {};
  const areas = Array.isArray(data.areas) ? data.areas : [];
  const sharedWorks = Array.isArray(data.sharedWorks) && data.sharedWorks.length ? data.sharedWorks : DEFAULT_SHARED_WORKS;
  const permissions = Array.isArray(data.permissions) && data.permissions.length ? data.permissions : DEFAULT_ROLE_MATRIX;
  const accessUsers = Array.isArray(data.accessUsers) ? data.accessUsers : [];

  const subTabs = [
    { id: 'project', label: 'Dự án & các bên', icon: 'fa-building', count: `${stats.filledProject}/${stats.totalProject}` },
    { id: 'print', label: 'Thông tin in biểu mẫu', icon: 'fa-print', count: `${stats.filledPrint}/${stats.totalPrint}` },
    { id: 'areas', label: 'Khu vực / hạng mục', icon: 'fa-location-dot', count: areas.length || '' },
    { id: 'shared', label: 'Dữ liệu dùng chung', icon: 'fa-folder-open', count: '' },
    { id: 'permissions', label: 'Phân quyền', icon: 'fa-lock', count: '' },
    { id: 'backup', label: 'Sao lưu & khôi phục', icon: 'fa-floppy-disk', count: '' },
  ];

  let panelHtml = '';
  if (sub === 'project') {
    panelHtml = mgr.renderProjectAndPartiesSettings();
  } else if (sub === 'print') {
    panelHtml = `
      <div class="hscl-settings-card">
        <h3 style="margin:0 0 6px; font-size:1.05rem;">Thông tin in biểu mẫu</h3>
        <p style="margin:0 0 14px; font-size:0.82rem; color:var(--text-muted);">Cấu hình tiêu đề trang in, tiền tố số biên bản và chữ ký mặc định khi xuất biểu mẫu / báo cáo.</p>
        <div class="qaqc-form-grid-2">
          <div class="qaqc-field">
            <label>Tiêu đề đơn vị (dòng 1)</label>
            <input type="text" id="hscl-ps-company" value="${esc(ps.companyHeader || '')}" placeholder="VD: CÔNG TY CỔ PHẦN ĐẦU TƯ XÂY DỰNG...">
          </div>
          <div class="qaqc-field">
            <label>Đơn vị trực thuộc / Ban ĐHDA (dòng 2)</label>
            <input type="text" id="hscl-ps-sub" value="${esc(ps.subHeader || '')}" placeholder="VD: Ban ĐHDA Westlake Residential">
          </div>
          <div class="qaqc-field">
            <label>Địa danh ký (VD: Hà Nội)</label>
            <input type="text" id="hscl-ps-city" value="${esc(ps.cityName || 'Hà Nội')}">
          </div>
          <div class="qaqc-field">
            <label>Tiền tố số biên bản</label>
            <input type="text" id="hscl-ps-prefix" value="${esc(ps.docPrefix || 'BBNT-')}" placeholder="VD: BBNT-">
          </div>
          <div class="qaqc-field">
            <label>Người lập biểu mẫu mặc định</label>
            <input type="text" id="hscl-ps-preparer" value="${esc(ps.preparerName || '')}">
          </div>
          <div class="qaqc-field">
            <label>Đại diện TVGS mặc định</label>
            <input type="text" id="hscl-ps-tvgs" value="${esc(ps.tvgsName || '')}">
          </div>
          <div class="qaqc-field">
            <label>Trưởng Ban ĐHDA mặc định</label>
            <input type="text" id="hscl-ps-director" value="${esc(ps.directorName || '')}">
          </div>
          <div class="qaqc-field" style="justify-content:flex-end;">
            <label style="display:flex; align-items:center; gap:8px; cursor:pointer; font-weight:600;">
              <input type="checkbox" id="hscl-ps-logos" ${ps.showLogos !== false ? 'checked' : ''}>
              Tự động chèn logo CĐT / TVGS / Tổng thầu khi in
            </label>
          </div>
        </div>
      </div>
    `;
  } else if (sub === 'areas') {
    panelHtml = `
      <div class="hscl-settings-card">
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:12px;">
          <div>
            <h3 style="margin:0 0 4px; font-size:1.05rem;">Khu vực / hạng mục</h3>
            <p style="margin:0; font-size:0.82rem; color:var(--text-muted);">Khai báo các khu vực, tầng, phòng hoặc gói hạng mục để phân nhóm Biên bản nghiệm thu và Tiến độ.</p>
          </div>
          <div style="display:flex; gap:8px;">
            <input type="text" id="hscl-new-area-name" placeholder="Tên khu vực mới (VD: PHÒNG GR1 - KING 1)" style="min-width:240px; padding:7px 10px; border:1px solid var(--border-color); border-radius:8px; background:var(--bg-card); color:var(--text-main);">
            <button type="button" id="hscl-btn-add-area" class="hscl-btn-accent"><i class="fa-solid fa-plus"></i> Thêm khu vực</button>
          </div>
        </div>
        ${areas.length ? `
          <table class="hscl-table">
            <thead>
              <tr><th style="width:50px;">STT</th><th>Tên khu vực / hạng mục</th><th>Ghi chú</th><th style="width:90px; text-align:right;">Thao tác</th></tr>
            </thead>
            <tbody>
              ${areas.map((a, idx) => `
                <tr>
                  <td>${idx + 1}</td>
                  <td><input type="text" class="hscl-area-name-inp" data-area-idx="${idx}" value="${esc(a.name)}" style="width:100%; padding:5px 8px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main);"></td>
                  <td><input type="text" class="hscl-area-note-inp" data-area-idx="${idx}" value="${esc(a.note || '')}" placeholder="Tầng / khối..." style="width:100%; padding:5px 8px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main);"></td>
                  <td style="text-align:right;">
                    <button type="button" class="button button-outline button-sm hscl-btn-del-area" data-area-idx="${idx}" style="color:var(--danger);"><i class="fa-solid fa-trash"></i></button>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        ` : `<div style="padding:24px; text-align:center; color:var(--text-muted); border:1px dashed var(--border-color); border-radius:10px;">Chưa có khu vực / hạng mục nào. Hãy thêm ở ô phía trên.</div>`}
      </div>
    `;
  } else if (sub === 'shared') {
    const enabledCount = sharedWorks.filter((w) => w.enabled !== false).length;
    const filterQ = (mgr.sharedWorkSearch || '').toLowerCase();
    const visibleWorks = sharedWorks.filter((w) => !filterQ || w.name.toLowerCase().includes(filterQ));
    panelHtml = `
      <div class="hscl-settings-card">
        <h3 style="margin:0 0 6px; font-size:1.05rem;">Dữ liệu dùng chung</h3>
        <p style="margin:0 0 12px; font-size:0.82rem; color:var(--text-muted);">
          Tick = đang dùng; bỏ tick để ẩn tạm. Chọn Công tác ở Nghiệm thu thì nội dung kiểm tra tương ứng tự nạp vào biên bản.
        </p>
        <div style="display:flex; gap:10px; flex-wrap:wrap; margin-bottom:12px;">
          <div style="flex:1; min-width:200px; padding:10px 14px; border:2px solid var(--hscl-accent); border-radius:10px; display:flex; justify-content:space-between; font-weight:700;">
            <span>Công tác ở Nghiệm thu</span>
            <span>${enabledCount}/${sharedWorks.length}</span>
          </div>
          <div style="flex:1; min-width:200px; padding:10px 14px; border:1px solid var(--border-color); border-radius:10px; display:flex; justify-content:space-between; font-weight:700;">
            <span>Nội dung kiểm tra</span>
            <span>${sharedWorks.reduce((s, w) => s + (w.items?.length || 0), 0)} mục</span>
          </div>
        </div>

        <div style="display:flex; gap:8px; flex-wrap:wrap; margin-bottom:12px;">
          <input type="text" id="hscl-shared-search" value="${esc(mgr.sharedWorkSearch || '')}" placeholder="Tìm theo tên công tác..." style="flex:1; min-width:180px; padding:7px 10px; border:1px solid var(--border-color); border-radius:8px; background:var(--bg-card); color:var(--text-main);">
          <button type="button" id="hscl-btn-add-shared-work" class="hscl-btn-accent"><i class="fa-solid fa-plus"></i> Tạo mới</button>
          <button type="button" id="hscl-btn-shared-all" class="hscl-btn-accent">Chọn tất cả</button>
          <button type="button" id="hscl-btn-shared-none" class="hscl-btn-accent">Bỏ chọn tất cả</button>
        </div>

        <div style="display:flex; flex-direction:column; gap:8px; max-height:420px; overflow-y:auto;">
          ${visibleWorks.map((w) => {
            const realIdx = sharedWorks.findIndex((x) => x.id === w.id);
            return `
              <div class="hscl-maint-row">
                <label style="display:flex; align-items:center; gap:10px; cursor:pointer; font-weight:700; flex:1;">
                  <input type="checkbox" class="hscl-shared-chk" data-work-idx="${realIdx}" ${w.enabled !== false ? 'checked' : ''}>
                  <span>${esc(w.name)}</span>
                </label>
                <span style="font-size:0.78rem; color:var(--text-muted);">${(w.items || []).length} nội dung kiểm tra</span>
                <button type="button" class="hscl-btn-accent hscl-btn-edit-shared-work" data-work-idx="${realIdx}" style="padding:5px 9px;"><i class="fa-solid fa-pen"></i></button>
                <button type="button" class="hscl-btn-accent hscl-btn-del-shared-work" data-work-idx="${realIdx}" style="padding:5px 9px; background:#ef4444;"><i class="fa-solid fa-trash"></i></button>
              </div>
            `;
          }).join('')}
        </div>
      </div>
    `;
  } else if (sub === 'permissions') {
    panelHtml = `
      <div class="hscl-settings-card" style="margin-bottom:14px;">
        <h3 style="margin:0 0 6px; font-size:1.05rem;">Ma trận quyền theo phòng ban</h3>
        <p style="margin:0 0 12px; font-size:0.82rem; color:var(--text-muted);">
          Xem: người được cấp quyền đều xem được. Lập: thêm/sửa theo từng mục dữ liệu. Duyệt, Ký, Xóa, Xác nhận AI áp dụng cho từng phòng ban.
        </p>
        <div style="overflow-x:auto;">
          <table class="hscl-table">
            <thead>
              <tr>
                <th>Phòng ban</th>
                <th style="text-align:center;">Xem</th>
                <th>Lập (Thêm/Sửa)</th>
                <th style="text-align:center;">Duyệt</th>
                <th style="text-align:center;">Ký</th>
                <th style="text-align:center;">Xóa</th>
                <th style="text-align:center;">Xác nhận AI</th>
              </tr>
            </thead>
            <tbody>
              ${permissions.map((role, rIdx) => `
                <tr>
                  <td><strong>${esc(role.name)}</strong></td>
                  <td style="text-align:center;"><input type="checkbox" class="hscl-perm-chk" data-role-idx="${rIdx}" data-perm-key="view" ${role.view ? 'checked' : ''}></td>
                  <td>
                    <div style="font-size:0.74rem; color:var(--text-muted); margin-bottom:4px;">
                      ${role.modules?.length ? `${role.modules.length} mục: ${esc(role.modules.slice(0, 3).join(', '))}${role.modules.length > 3 ? '...' : ''}` : 'Không mục nào'}
                    </div>
                    <button type="button" class="hscl-btn-accent hscl-btn-pick-role-modules" data-role-idx="${rIdx}" style="padding:4px 10px; font-size:0.74rem;">Chọn mục</button>
                  </td>
                  <td style="text-align:center;"><input type="checkbox" class="hscl-perm-chk" data-role-idx="${rIdx}" data-perm-key="approve" ${role.approve ? 'checked' : ''}></td>
                  <td style="text-align:center;"><input type="checkbox" class="hscl-perm-chk" data-role-idx="${rIdx}" data-perm-key="sign" ${role.sign ? 'checked' : ''}></td>
                  <td style="text-align:center;"><input type="checkbox" class="hscl-perm-chk" data-role-idx="${rIdx}" data-perm-key="remove" ${role.remove ? 'checked' : ''}></td>
                  <td style="text-align:center;"><input type="checkbox" class="hscl-perm-chk" data-role-idx="${rIdx}" data-perm-key="aiConfirm" ${role.aiConfirm ? 'checked' : ''}></td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>

      <div class="hscl-settings-card">
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:10px;">
          <div>
            <h3 style="margin:0 0 4px; font-size:1.05rem;">Vai trò &amp; phân quyền tài khoản</h3>
            <p style="margin:0; font-size:0.82rem; color:var(--text-muted);">Gán vai trò cho từng người dùng tham gia dự án.</p>
          </div>
          <div style="display:flex; gap:6px;">
            <input type="text" id="hscl-new-user-name" placeholder="Tên hoặc email người dùng..." style="padding:6px 10px; border:1px solid var(--border-color); border-radius:8px; background:var(--bg-card); color:var(--text-main);">
            <button type="button" id="hscl-btn-add-access-user" class="hscl-btn-accent"><i class="fa-solid fa-user-plus"></i> Thêm</button>
          </div>
        </div>
        ${accessUsers.length ? accessUsers.map((u, uIdx) => `
          <div class="hscl-maint-row" style="margin-bottom:8px;">
            <div>
              <strong>${esc(u.name)}</strong>
              <div style="font-size:0.74rem; color:var(--text-muted);">${esc(u.status || 'Đã duyệt')}</div>
            </div>
            <div style="display:flex; align-items:center; gap:8px;">
              <select class="hscl-user-role-sel" data-user-idx="${uIdx}" style="padding:5px 8px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main);">
                ${permissions.map((r) => `<option value="${esc(r.id)}" ${u.roleId === r.id ? 'selected' : ''}>${esc(r.name)}</option>`).join('')}
              </select>
              <button type="button" class="button button-outline button-sm hscl-btn-del-access-user" data-user-idx="${uIdx}" style="color:var(--danger);"><i class="fa-solid fa-trash"></i></button>
            </div>
          </div>
        `).join('') : `<div style="color:var(--text-muted); font-size:0.82rem;">Chưa có tài khoản phụ nào được thêm. Tài khoản hiện tại luôn là Quản trị (Chủ trang).</div>`}
      </div>
    `;
  } else if (sub === 'backup') {
    const lastBackup = data.lastBackupAt ? fmtDateVi(data.lastBackupAt) : 'Chưa sao lưu';
    panelHtml = `
      <div class="hscl-settings-card">
        <h3 style="margin:0 0 6px; font-size:1.05rem;">Sao lưu &amp; khôi phục</h3>
        <p style="margin:0 0 12px; font-size:0.82rem; color:var(--text-muted);">Tải toàn bộ dữ liệu dự án về máy (JSON) hoặc khôi phục từ file.</p>

        <div style="display:inline-block; padding:12px 18px; border:1.5px solid #d97706; border-radius:10px; background:rgba(245,158,11,0.08); margin-bottom:14px;">
          <div style="font-size:1.05rem; font-weight:800;">${lastBackup}</div>
          <div style="font-size:0.74rem; color:var(--text-muted);">Lần sao lưu gần nhất</div>
        </div>

        <div style="display:flex; gap:10px; flex-wrap:wrap; margin-bottom:18px;">
          <button type="button" id="hscl-btn-export-backup" class="hscl-btn-accent"><i class="fa-solid fa-download"></i> Tải bản sao lưu</button>
          <label class="hscl-btn-accent" style="cursor:pointer;">
            <i class="fa-solid fa-upload"></i> Khôi phục từ file...
            <input type="file" id="hscl-inp-restore-backup" accept=".json,application/json" style="display:none;">
          </label>
        </div>

        <div style="border-top:1px solid var(--border-color); padding-top:14px;">
          <div style="font-size:0.74rem; font-weight:700; color:var(--text-muted); text-transform:uppercase; margin-bottom:10px;">Bảo trì dữ liệu (Chỉ quản trị)</div>
          <div style="display:flex; flex-direction:column; gap:8px;">
            <div class="hscl-maint-row">
              <div><strong>Gộp biên bản vật liệu trùng</strong><div style="font-size:0.76rem; color:var(--text-muted);">Mỗi dòng BOQ / VLM chỉ giữ một biên bản nghiệm thu vật liệu.</div></div>
              <button type="button" class="hscl-btn-accent hscl-btn-maint" data-maint="merge-mat">Thực hiện</button>
            </div>
            <div class="hscl-maint-row">
              <div><strong>Gộp biên bản công việc trùng</strong><div style="font-size:0.76rem; color:var(--text-muted);">Cùng dòng BOQ và cùng khu vực chỉ giữ một biên bản nghiệm thu công việc.</div></div>
              <button type="button" class="hscl-btn-accent hscl-btn-maint" data-maint="merge-work">Thực hiện</button>
            </div>
            <div class="hscl-maint-row">
              <div><strong>Điền ngày biên bản vật liệu</strong><div style="font-size:0.76rem; color:var(--text-muted);">Ngày bắt đầu theo PGH, ngày yêu cầu NT / NT theo thi công. Không ghi đè ngày đã nhập tay.</div></div>
              <button type="button" class="hscl-btn-accent hscl-btn-maint" data-maint="fill-dates">Thực hiện</button>
            </div>
          </div>
        </div>
      </div>
    `;
  }

  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Hệ thống &rsaquo; Cài đặt</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Cài đặt</h1>
        <p class="hscl-page-subtitle">Cài đặt dự án đang mở, thông tin in biểu mẫu, khu vực, dữ liệu dùng chung, phân quyền và sao lưu.</p>
      </div>
    </div>

    <div class="hscl-settings-layout">
      <div class="hscl-settings-nav">
        ${subTabs.map((t) => `
          <button type="button" class="hscl-settings-nav-btn ${sub === t.id ? 'active' : ''}" data-hscl-settings-tab="${t.id}">
            <i class="fa-solid ${t.icon}"></i>
            <span>${t.label}</span>
            ${t.count !== '' ? `<span class="hscl-settings-nav-count">${t.count}</span>` : ''}
          </button>
        `).join('')}
      </div>

      <div>
        ${panelHtml}
        <div class="hscl-settings-footer">
          <span style="font-size:0.78rem; color:var(--text-muted);">Mọi thay đổi ở Cài đặt sẽ được lưu cục bộ và tự đồng bộ lên Drive.</span>
          <button type="button" id="qaqc-btn-save-settings" class="hscl-btn-accent" style="padding:8px 18px;">
            <i class="fa-solid fa-floppy-disk"></i> Lưu cài đặt
          </button>
        </div>
      </div>
    </div>
  `;
}

export function openSummaryReportModal(mgr) {
  document.getElementById('hscl-report-modal')?.remove();
  const cfg = mgr.getActiveProjectConfig();
  const stats = getHsclProjectStats(mgr);
  const initialHtml = buildDefaultSummaryReportHtml({
    projectName: cfg.projectName,
    location: cfg.location,
    investor: cfg.investor,
    generalContractor: cfg.generalContractor,
    subDone: stats.subDone,
    subTotal: stats.subTotal,
    accDone: stats.accDone,
    accTotal: stats.accTotal,
    matDone: stats.matDone,
    matTotal: stats.matTotal,
    testPending: stats.testPending,
    ncrOpen: stats.ncrOpen,
    acceptanceItems: mgr.data?.acceptances || [],
  });

  const modal = document.createElement('div');
  modal.id = 'hscl-report-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9995';
  modal.innerHTML = `
    <div class="modal-container" style="width:96vw; max-width:1180px; height:92vh; display:flex; flex-direction:column; padding:0; overflow:hidden;">
      <div style="padding:10px 16px; border-bottom:1px solid var(--border-color); display:flex; justify-content:space-between; align-items:center; gap:10px; background:var(--bg-card);">
        <strong style="font-size:0.96rem;">Báo cáo tổng hợp hồ sơ</strong>
        <div style="display:flex; gap:8px; align-items:center;">
          <button type="button" id="hscl-rpt-reset" class="hscl-btn-accent" style="background:#475569;">Khôi phục</button>
          <button type="button" id="hscl-rpt-print" class="hscl-btn-accent"><i class="fa-solid fa-print"></i> In / Lưu PDF</button>
          <button type="button" id="hscl-rpt-word" class="hscl-btn-accent"><i class="fa-solid fa-file-word"></i> Tải file Word</button>
          <button type="button" id="hscl-rpt-close" class="button button-outline button-sm">Đóng</button>
        </div>
      </div>

      <div style="padding:8px 16px; border-bottom:1px solid var(--border-color); display:flex; flex-wrap:wrap; gap:6px; align-items:center; background:var(--bg-card-subtle);">
        <button type="button" class="hscl-btn-accent hscl-rpt-cmd" data-cmd="bold"><b>B</b></button>
        <button type="button" class="hscl-btn-accent hscl-rpt-cmd" data-cmd="italic"><i>I</i></button>
        <button type="button" class="hscl-btn-accent hscl-rpt-cmd" data-cmd="underline"><u>U</u></button>
        <button type="button" class="hscl-btn-accent hscl-rpt-cmd" data-cmd="justifyLeft"><i class="fa-solid fa-align-left"></i></button>
        <button type="button" class="hscl-btn-accent hscl-rpt-cmd" data-cmd="justifyCenter"><i class="fa-solid fa-align-center"></i></button>
        <button type="button" class="hscl-btn-accent hscl-rpt-cmd" data-cmd="justifyRight"><i class="fa-solid fa-align-right"></i></button>
        <button type="button" class="hscl-btn-accent hscl-rpt-cmd" data-cmd="insertUnorderedList"><i class="fa-solid fa-list-ul"></i></button>
        <select id="hscl-rpt-insert-field" style="padding:5px 8px; border-radius:6px; border:1px solid var(--border-color); background:var(--bg-card); color:var(--text-main); font-size:0.8rem;">
          <option value="">+ Chèn trường...</option>
          <option value="${esc(cfg.projectName || '')}">Tên dự án</option>
          <option value="${esc(cfg.location || '')}">Địa điểm</option>
          <option value="${esc(cfg.investor || '')}">Chủ đầu tư</option>
          <option value="${esc(cfg.generalContractor || '')}">Tổng thầu</option>
          <option value="${stats.subDone}/${stats.subTotal}">Hồ sơ hoàn tất</option>
          <option value="${stats.accDone}/${stats.accTotal}">Nghiệm thu đã ký</option>
        </select>
        <span style="font-size:0.75rem; color:var(--text-muted); margin-left:auto;">Bấm vào văn bản để sửa trực tiếp trước khi in hoặc tải Word.</span>
      </div>

      <div class="hscl-a4-stage">
        <div id="hscl-rpt-editor" class="hscl-a4-page" contenteditable="true">${initialHtml}</div>
      </div>
    </div>
  `;
  document.body.appendChild(modal);

  const editor = modal.querySelector('#hscl-rpt-editor');
  modal.querySelector('#hscl-rpt-close')?.addEventListener('click', () => modal.remove());
  modal.addEventListener('click', (e) => { if (e.target === modal) modal.remove(); });
  modal.querySelector('#hscl-rpt-reset')?.addEventListener('click', () => {
    editor.innerHTML = initialHtml;
  });
  modal.querySelectorAll('.hscl-rpt-cmd').forEach((btn) => {
    btn.addEventListener('click', () => {
      document.execCommand(btn.getAttribute('data-cmd'), false, null);
      editor.focus();
    });
  });
  modal.querySelector('#hscl-rpt-insert-field')?.addEventListener('change', (e) => {
    const val = e.target.value;
    if (!val) return;
    editor.focus();
    document.execCommand('insertText', false, val);
    e.target.value = '';
  });
  modal.querySelector('#hscl-rpt-print')?.addEventListener('click', () => {
    const w = window.open('', '_blank', 'width=900,height=700');
    if (!w) return;
    w.document.write(`<!DOCTYPE html><html><head><meta charset="utf-8"><title>Báo cáo tổng hợp HSCL</title><style>@page{size:A4;margin:15mm;}body{font-family:"Times New Roman",serif;font-size:13px;line-height:1.45;}table{width:100%;border-collapse:collapse;margin:8px 0;}th,td{border:1px solid #111;padding:5px 7px;font-size:12px;}</style></head><body>${editor.innerHTML}</body></html>`);
    w.document.close();
    w.focus();
    setTimeout(() => w.print(), 250);
  });
  modal.querySelector('#hscl-rpt-word')?.addEventListener('click', () => {
    const html = `<!DOCTYPE html><html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word'><head><meta charset='utf-8'><style>body{font-family:"Times New Roman",serif;font-size:13px;}table{width:100%;border-collapse:collapse;}th,td{border:1px solid #111;padding:5px 7px;font-size:12px;}</style></head><body>${editor.innerHTML}</body></html>`;
    const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `Bao_cao_tong_hop_HSCL_${new Date().toISOString().slice(0, 10)}.doc`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1500);
  });
}

export function openGlobalSearchModal(mgr) {
  document.getElementById('hscl-search-modal')?.remove();
  const data = mgr.data || {};
  const cfg = mgr.getActiveProjectConfig();

  const pool = [
    ...(data.materials || []).map((m) => ({ type: 'VẬT LIỆU', tab: 'materials', title: m.name, sub: `${m.supplier || ''} · ${m.code || ''}` })),
    ...(data.acceptances || []).map((a) => ({ type: 'NGHIỆM THU', tab: 'acceptance', title: a.name, sub: `${a.area || ''} · ${a.status || 'Dự thảo'}` })),
    ...(data.submissions || []).map((s) => ({ type: 'HỒ SƠ', tab: 'submissions', title: s.name, sub: `${s.group || ''} · ${s.status || ''}` })),
    ...(data.areas || []).map((ar) => ({ type: 'KHU VỰC', tab: 'settings', subTab: 'areas', title: ar.name, sub: ar.note || 'Khu vực / hạng mục' })),
    ...(cfg.contractors || []).map((c) => ({ type: 'NHÀ THẦU', tab: 'settings', subTab: 'project', title: c.name, sub: c.scope || c.contractNo || '' })),
  ];

  const modal = document.createElement('div');
  modal.id = 'hscl-search-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9996';
  modal.innerHTML = `
    <div class="modal-container" style="width:94vw; max-width:620px; padding:0; overflow:hidden; margin-top:6vh; align-self:flex-start;">
      <div style="display:flex; align-items:center; gap:10px; padding:12px 16px; border-bottom:1px solid var(--border-color);">
        <i class="fa-solid fa-magnifying-glass" style="color:var(--text-muted);"></i>
        <input type="text" id="hscl-global-search-inp" placeholder="Tìm vật liệu, nghiệm thu, hồ sơ, khu vực, nhà thầu..." style="flex:1; border:none; outline:none; background:transparent; color:var(--text-main); font-size:0.98rem; font-weight:600;">
        <button type="button" id="hscl-global-search-close" style="background:none; border:none; font-size:1.3rem; cursor:pointer; color:var(--text-muted);">&times;</button>
      </div>
      <div id="hscl-global-search-results" style="max-height:380px; overflow-y:auto; padding:6px 0;"></div>
      <div style="padding:8px 16px; border-top:1px solid var(--border-color); display:flex; justify-content:space-between; font-size:0.74rem; color:var(--text-muted); background:var(--bg-card-subtle);">
        <span>Esc đóng · Bấm để chuyển tới mục tương ứng</span>
        <span id="hscl-global-search-count">${pool.length} mục có thể tìm</span>
      </div>
    </div>
  `;
  document.body.appendChild(modal);

  const inp = modal.querySelector('#hscl-global-search-inp');
  const resBox = modal.querySelector('#hscl-global-search-results');
  const countEl = modal.querySelector('#hscl-global-search-count');

  const renderResults = (q) => {
    const kw = String(q || '').trim().toLowerCase();
    const matched = pool.filter((p) => !kw || `${p.title} ${p.sub} ${p.type}`.toLowerCase().includes(kw)).slice(0, 30);
    countEl.textContent = `${matched.length} / ${pool.length} mục`;
    resBox.innerHTML = matched.length ? matched.map((m, idx) => `
      <div class="hscl-search-row" data-idx="${idx}" style="display:flex; gap:12px; align-items:flex-start; padding:9px 16px; cursor:pointer; border-bottom:1px solid var(--border-color);">
        <span style="width:92px; flex-shrink:0; font-size:0.68rem; font-weight:800; color:var(--hscl-accent-text); padding-top:2px;">${esc(m.type)}</span>
        <div style="min-width:0;">
          <div style="font-weight:700; font-size:0.86rem;">${esc(m.title)}</div>
          <div style="font-size:0.75rem; color:var(--text-muted);">${esc(m.sub)}</div>
        </div>
      </div>
    `).join('') : `<div style="padding:24px; text-align:center; color:var(--text-muted); font-size:0.84rem;">Không tìm thấy kết quả phù hợp.</div>`;

    resBox.querySelectorAll('.hscl-search-row').forEach((row) => {
      row.addEventListener('click', () => {
        const item = matched[Number(row.getAttribute('data-idx'))];
        if (!item) return;
        mgr.activeTab = item.tab;
        if (item.subTab) mgr.settingsSubTab = item.subTab;
        modal.remove();
        mgr.render();
      });
    });
  };

  renderResults('');
  inp?.focus();
  inp?.addEventListener('input', (e) => renderResults(e.target.value));
  modal.querySelector('#hscl-global-search-close')?.addEventListener('click', () => modal.remove());
  modal.addEventListener('click', (e) => { if (e.target === modal) modal.remove(); });
}

export function openRoleModulesPicker(mgr, roleIdx) {
  const role = mgr.data.permissions?.[roleIdx];
  if (!role) return;
  document.getElementById('hscl-role-modules-modal')?.remove();
  const selected = new Set(role.modules || []);
  const modal = document.createElement('div');
  modal.id = 'hscl-role-modules-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9997';
  modal.innerHTML = `
    <div class="modal-container" style="max-width:460px; width:92vw; padding:18px;">
      <h3 style="margin:0 0 10px; font-size:1rem;">Chọn mục được Lập — ${esc(role.name)}</h3>
      <div style="display:flex; flex-direction:column; gap:6px; max-height:340px; overflow-y:auto; margin-bottom:14px;">
        ${PERMISSION_MODULES.map((m) => `
          <label style="display:flex; align-items:center; gap:8px; padding:5px 8px; border-radius:6px; background:var(--bg-card-subtle); cursor:pointer; font-size:0.84rem;">
            <input type="checkbox" class="hscl-mod-chk" value="${esc(m)}" ${selected.has(m) ? 'checked' : ''}>
            <span>${esc(m)}</span>
          </label>
        `).join('')}
      </div>
      <div style="display:flex; justify-content:flex-end; gap:8px;">
        <button type="button" id="hscl-mod-cancel" class="button button-outline button-sm">Hủy</button>
        <button type="button" id="hscl-mod-save" class="hscl-btn-accent">Áp dụng</button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);
  modal.querySelector('#hscl-mod-cancel')?.addEventListener('click', () => modal.remove());
  modal.querySelector('#hscl-mod-save')?.addEventListener('click', () => {
    role.modules = Array.from(modal.querySelectorAll('.hscl-mod-chk:checked')).map((c) => c.value);
    mgr.saveLocal();
    modal.remove();
    mgr.render();
  });
}
