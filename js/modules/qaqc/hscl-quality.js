/**
 * MAIO — Sổ HSCL Đợt 2: Lõi Hồ sơ Chất lượng
 * - Việc của tôi (my-tasks)
 * - Hồ sơ trình ký (submissions)
 * - Vật liệu (materials)
 * - Nghiệm thu & Biên bản 2 cột (acceptance)
 * - Danh mục biên bản (minutes-index)
 * - Thí nghiệm (tests)
 * - NCR / RFI (ncr)
 */

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function fmtDate(iso) {
  if (!iso) return '—';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : String(iso);
}

const SUBMISSION_GROUPS = [
  'A • Pháp lý dự án',
  'B • Pháp lý chuẩn bị thi công',
  'C • Chuẩn bị thi công',
  'D • Quản lý chất lượng thi công',
  'E • Hoàn công & bàn giao',
];

const DEFAULT_SUBMISSION_TEMPLATES = [
  { group: 'A • Pháp lý dự án', name: 'Giấy phép thi công, cải tạo', sets: 2, rev: 0 },
  { group: 'A • Pháp lý dự án', name: 'Thư trúng thầu / Quyết định giao thầu', sets: 2, rev: 0 },
  { group: 'A • Pháp lý dự án', name: 'Hợp đồng thi công xây dựng', sets: 2, rev: 0 },
  { group: 'A • Pháp lý dự án', name: 'Thông báo khởi công theo hợp đồng', sets: 2, rev: 0 },
  { group: 'B • Pháp lý chuẩn bị thi công', name: 'Quyết định bổ nhiệm nhân sự Ban chỉ huy, bằng cấp chứng chỉ kèm theo', sets: 2, rev: 0 },
  { group: 'B • Pháp lý chuẩn bị thi công', name: 'Giấy ủy quyền nhân sự (nếu có)', sets: 2, rev: 0 },
  { group: 'C • Chuẩn bị thi công', name: 'Bản vẽ thi công được duyệt', sets: 2, rev: 0 },
  { group: 'C • Chuẩn bị thi công', name: 'Biện pháp thi công được duyệt', sets: 2, rev: 0 },
  { group: 'C • Chuẩn bị thi công', name: 'Tiến độ thi công tổng thể & chi tiết', sets: 2, rev: 0 },
];

function statusBadgeHtml(status) {
  const s = String(status || '').trim();
  if (s === 'Hoàn tất' || s === 'Đã ký' || s === 'Đã duyệt' || s === 'Đạt' || s === 'Đã đóng') {
    return `<span class="hscl-pill success">${esc(s)}</span>`;
  }
  if (s === 'Đang trình' || s === 'Đã trình' || s === 'Chờ kết quả' || s === 'Đang khắc phục' || s === 'Chờ xác nhận') {
    return `<span class="hscl-pill info">${esc(s)}</span>`;
  }
  if (s === 'Không đạt' || s === 'Đang mở' || s === 'Trễ hạn') {
    return `<span class="hscl-pill danger">${esc(s)}</span>`;
  }
  return `<span class="hscl-pill">${esc(s || 'Chưa lập')}</span>`;
}

// ==================== 1. VIỆC CỦA TÔI ====================
export function renderMyTasks(mgr) {
  const d = mgr.data || {};
  const tasks = [];
  (d.submissions || []).filter((s) => s.status !== 'Hoàn tất').forEach((s) => {
    tasks.push({ type: 'Hồ sơ trình ký', tab: 'submissions', title: s.name, sub: `${s.group} · ${s.assignee || 'Chưa giao'}`, due: s.dueDate, status: s.status || 'Chưa lập' });
  });
  (d.materials || []).filter((m) => m.status !== 'Đã duyệt').forEach((m) => {
    tasks.push({ type: 'Vật liệu', tab: 'materials', title: m.name, sub: `${m.supplier || 'Chưa rõ NCC'} · ${m.code || ''}`, due: m.dueDate, status: m.status || 'Chưa trình' });
  });
  (d.acceptances || []).filter((a) => a.status !== 'Đã ký').forEach((a) => {
    tasks.push({ type: 'Nghiệm thu', tab: 'acceptance', title: a.name, sub: a.area || 'Chưa gắn khu vực', due: a.acceptDate || a.requestDate, status: a.status || 'Dự thảo' });
  });
  (d.tests || []).filter((t) => t.status === 'Chờ kết quả' || t.status === 'Không đạt').forEach((t) => {
    tasks.push({ type: 'Thí nghiệm', tab: 'tests', title: t.name, sub: t.lab || '', due: t.resultDate || t.sampleDate, status: t.status });
  });
  (d.ncrs || []).filter((n) => n.status !== 'Đã đóng').forEach((n) => {
    tasks.push({ type: n.kind || 'NCR', tab: 'ncr', title: n.title, sub: `${n.area || ''} · ${n.contractor || ''}`, due: n.dueDate, status: n.status || 'Đang mở' });
  });

  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Việc của tôi</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Việc của tôi</h1>
        <p class="hscl-page-subtitle">Tổng hợp ${tasks.length} đầu việc chưa hoàn tất trên toàn bộ Hồ sơ Chất lượng.</p>
      </div>
    </div>
    <div class="hscl-settings-card">
      ${tasks.length ? `
        <table class="hscl-table">
          <thead>
            <tr>
              <th style="width:130px;">Phân mục</th>
              <th>Nội dung cần xử lý</th>
              <th style="width:110px;">Hạn / Ngày</th>
              <th style="width:120px;">Trạng thái</th>
              <th style="width:90px; text-align:right;">Mở</th>
            </tr>
          </thead>
          <tbody>
            ${tasks.map((t) => `
              <tr>
                <td><span class="hscl-pill info">${esc(t.type)}</span></td>
                <td>
                  <div style="font-weight:700;">${esc(t.title)}</div>
                  <div style="font-size:0.75rem; color:var(--text-muted);">${esc(t.sub)}</div>
                </td>
                <td>${fmtDate(t.due)}</td>
                <td>${statusBadgeHtml(t.status)}</td>
                <td style="text-align:right;">
                  <button type="button" class="hscl-btn-accent hscl-mytask-go" data-go-tab="${t.tab}" style="padding:4px 10px; font-size:0.75rem;">Mở</button>
                </td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      ` : `<div style="padding:36px; text-align:center; color:var(--text-muted);">Tuyệt vời! Hiện không có đầu việc tồn đọng nào.</div>`}
    </div>
  `;
}

export function bindMyTasks(mgr, root) {
  root.querySelectorAll('.hscl-mytask-go').forEach((btn) => {
    btn.addEventListener('click', () => {
      mgr.activeTab = btn.getAttribute('data-go-tab') || 'overview';
      mgr.render();
    });
  });
}

// ==================== 2. HỒ SƠ TRÌNH KÝ ====================
export function renderSubmissions(mgr) {
  const list = Array.isArray(mgr.data.submissions) ? mgr.data.submissions : [];
  const f = mgr.subFilter || { q: '', status: '', group: '' };
  const filtered = list.filter((s) => {
    if (f.q && !`${s.name} ${s.assignee || ''} ${s.group || ''}`.toLowerCase().includes(f.q.toLowerCase())) return false;
    if (f.status && s.status !== f.status) return false;
    if (f.group && s.group !== f.group) return false;
    return true;
  });

  const grouped = new Map();
  SUBMISSION_GROUPS.forEach((g) => grouped.set(g, []));
  filtered.forEach((s) => {
    const g = SUBMISSION_GROUPS.includes(s.group) ? s.group : SUBMISSION_GROUPS[0];
    grouped.get(g).push(s);
  });

  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Hồ sơ chất lượng &rsaquo; Hồ sơ trình ký</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Hồ sơ trình ký</h1>
        <p class="hscl-page-subtitle">Theo dõi bộ hồ sơ pháp lý, chuẩn bị thi công, hoàn công và tiến độ ký duyệt 4 bước.</p>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap;">
        <button type="button" id="hscl-sub-seed" class="button button-outline button-sm"><i class="fa-solid fa-wand-magic-sparkles"></i> Nạp danh mục mẫu</button>
        <button type="button" id="hscl-sub-add" class="hscl-btn-accent"><i class="fa-solid fa-plus"></i> Thêm hồ sơ</button>
      </div>
    </div>

    <div class="hscl-filter-bar">
      <input type="text" id="hscl-sub-q" value="${esc(f.q)}" placeholder="Tìm kiếm tên hồ sơ, người phụ trách...">
      <select id="hscl-sub-status">
        <option value="">Trạng thái: Tất cả</option>
        <option value="Chưa lập" ${f.status === 'Chưa lập' ? 'selected' : ''}>Chưa lập</option>
        <option value="Đang trình" ${f.status === 'Đang trình' ? 'selected' : ''}>Đang trình</option>
        <option value="Hoàn tất" ${f.status === 'Hoàn tất' ? 'selected' : ''}>Hoàn tất</option>
      </select>
      <select id="hscl-sub-group">
        <option value="">Nhóm: Tất cả</option>
        ${SUBMISSION_GROUPS.map((g) => `<option value="${esc(g)}" ${f.group === g ? 'selected' : ''}>${esc(g)}</option>`).join('')}
      </select>
      <span style="margin-left:auto; font-size:0.78rem; color:var(--text-muted); font-weight:600;">${filtered.length} / ${list.length} bản ghi</span>
    </div>

    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table">
        <thead>
          <tr>
            <th>Hồ sơ</th>
            <th style="width:60px; text-align:center;">Bộ</th>
            <th style="width:60px; text-align:center;">Rev</th>
            <th style="width:130px; text-align:center;">Kỳ (4 bước)</th>
            <th style="width:130px; text-align:center;">Trạng thái</th>
            <th style="width:105px;">Hạn</th>
            <th style="width:130px;">Phụ trách</th>
            <th style="width:86px; text-align:right;">Thao tác</th>
          </tr>
        </thead>
        <tbody>
          ${filtered.length === 0 ? `
            <tr><td colspan="8" style="text-align:center; padding:28px; color:var(--text-muted);">Chưa có hồ sơ nào. Bấm <strong>Nạp danh mục mẫu</strong> hoặc <strong>+ Thêm hồ sơ</strong>.</td></tr>
          ` : Array.from(grouped.entries()).filter(([, items]) => items.length > 0).map(([grpName, items]) => `
            <tr class="hscl-group-row"><td colspan="8">${esc(grpName)} (${items.length})</td></tr>
            ${items.map((s) => {
              const steps = Array.isArray(s.steps) && s.steps.length === 4 ? s.steps : [false, false, false, false];
              const isDone = s.status === 'Hoàn tất';
              return `
                <tr>
                  <td><strong>${esc(s.name)}</strong></td>
                  <td style="text-align:center;">${Number(s.sets || 2)}</td>
                  <td style="text-align:center;">${Number(s.rev || 0)}</td>
                  <td style="text-align:center;">
                    <div style="display:inline-flex; gap:4px;">
                      ${steps.map((ok, stIdx) => `
                        <button type="button" class="hscl-step-dot ${ok ? 'done' : ''} hscl-sub-step-btn" data-sub-id="${esc(s.id)}" data-step-idx="${stIdx}" title="Bấm để bật/tắt bước ${stIdx + 1}">${ok ? 'Đ' : '·'}</button>
                      `).join('')}
                    </div>
                  </td>
                  <td style="text-align:center;">
                    <div style="display:flex; flex-direction:column; gap:4px; align-items:center;">
                      ${statusBadgeHtml(s.status || 'Chưa lập')}
                      ${isDone ? `<button type="button" class="button button-outline button-sm hscl-sub-unlock" data-sub-id="${esc(s.id)}" style="padding:1px 6px; font-size:0.68rem;"><i class="fa-solid fa-lock-open"></i> Mở khóa</button>` : ''}
                    </div>
                  </td>
                  <td>${fmtDate(s.dueDate)}</td>
                  <td>${esc(s.assignee || 'Chưa giao')}</td>
                  <td style="text-align:right; white-space:nowrap;">
                    <button type="button" class="button button-outline button-sm hscl-sub-edit" data-sub-id="${esc(s.id)}" title="Sửa"><i class="fa-solid fa-pen"></i></button>
                    <button type="button" class="button button-outline button-sm hscl-sub-del" data-sub-id="${esc(s.id)}" style="color:var(--danger);" title="Xóa"><i class="fa-solid fa-trash"></i></button>
                  </td>
                </tr>
              `;
            }).join('')}
          `).join('')}
        </tbody>
      </table>
    </div>
  `;
}

function openSubmissionModal(mgr, item = null) {
  document.getElementById('hscl-sub-modal')?.remove();
  const isNew = !item;
  const s = item || {
    id: `SUB-${Date.now()}`,
    group: SUBMISSION_GROUPS[0],
    name: '',
    sets: 2,
    rev: 0,
    steps: [false, false, false, false],
    status: 'Chưa lập',
    dueDate: '',
    assignee: '',
    note: '',
  };
  const modal = document.createElement('div');
  modal.id = 'hscl-sub-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9995';
  modal.innerHTML = `
    <div class="modal-container" style="max-width:560px; width:94vw; padding:20px;">
      <h3 style="margin:0 0 12px;">${isNew ? 'Thêm hồ sơ trình ký' : 'Chỉnh sửa hồ sơ trình ký'}</h3>
      <div style="display:flex; flex-direction:column; gap:10px;">
        <div class="qaqc-field">
          <label>Nhóm hồ sơ</label>
          <select id="hscl-ms-group">${SUBMISSION_GROUPS.map((g) => `<option value="${esc(g)}" ${s.group === g ? 'selected' : ''}>${esc(g)}</option>`).join('')}</select>
        </div>
        <div class="qaqc-field">
          <label>Tên hồ sơ *</label>
          <input type="text" id="hscl-ms-name" value="${esc(s.name)}" placeholder="VD: Biện pháp thi công được duyệt">
        </div>
        <div class="qaqc-form-grid-3">
          <div class="qaqc-field"><label>Số bộ</label><input type="number" id="hscl-ms-sets" value="${Number(s.sets || 2)}" min="1"></div>
          <div class="qaqc-field"><label>Rev</label><input type="number" id="hscl-ms-rev" value="${Number(s.rev || 0)}" min="0"></div>
          <div class="qaqc-field">
            <label>Trạng thái</label>
            <select id="hscl-ms-status">
              <option value="Chưa lập" ${s.status === 'Chưa lập' ? 'selected' : ''}>Chưa lập</option>
              <option value="Đang trình" ${s.status === 'Đang trình' ? 'selected' : ''}>Đang trình</option>
              <option value="Hoàn tất" ${s.status === 'Hoàn tất' ? 'selected' : ''}>Hoàn tất</option>
            </select>
          </div>
        </div>
        <div class="qaqc-form-grid-2">
          <div class="qaqc-field"><label>Hạn hoàn thành</label><input type="date" id="hscl-ms-due" value="${esc(s.dueDate || '')}"></div>
          <div class="qaqc-field"><label>Người phụ trách</label><input type="text" id="hscl-ms-assignee" value="${esc(s.assignee || '')}" placeholder="Họ tên"></div>
        </div>
      </div>
      <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:16px;">
        <button type="button" id="hscl-ms-cancel" class="button button-outline button-sm">Hủy</button>
        <button type="button" id="hscl-ms-save" class="hscl-btn-accent">Lưu hồ sơ</button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);
  modal.querySelector('#hscl-ms-cancel')?.addEventListener('click', () => modal.remove());
  modal.querySelector('#hscl-ms-save')?.addEventListener('click', () => {
    const name = modal.querySelector('#hscl-ms-name').value.trim();
    if (!name) { mgr.showToast('Vui lòng nhập tên hồ sơ.', 'warning'); return; }
    s.group = modal.querySelector('#hscl-ms-group').value;
    s.name = name;
    s.sets = Number(modal.querySelector('#hscl-ms-sets').value || 2);
    s.rev = Number(modal.querySelector('#hscl-ms-rev').value || 0);
    s.status = modal.querySelector('#hscl-ms-status').value;
    s.dueDate = modal.querySelector('#hscl-ms-due').value;
    s.assignee = modal.querySelector('#hscl-ms-assignee').value.trim();
    if (isNew) {
      if (!Array.isArray(mgr.data.submissions)) mgr.data.submissions = [];
      mgr.data.submissions.push(s);
      mgr.addAuditLog('Thêm hồ sơ trình ký', s.name);
    } else {
      mgr.addAuditLog('Cập nhật hồ sơ trình ký', s.name);
    }
    mgr.saveLocal();
    modal.remove();
    mgr.render();
  });
}

export function bindSubmissions(mgr, root) {
  if (!mgr.subFilter) mgr.subFilter = { q: '', status: '', group: '' };
  root.querySelector('#hscl-sub-q')?.addEventListener('input', (e) => {
    mgr.subFilter.q = e.target.value;
    mgr.render();
    const el = document.getElementById('hscl-sub-q');
    if (el) { el.focus(); el.setSelectionRange(el.value.length, el.value.length); }
  });
  root.querySelector('#hscl-sub-status')?.addEventListener('change', (e) => { mgr.subFilter.status = e.target.value; mgr.render(); });
  root.querySelector('#hscl-sub-group')?.addEventListener('change', (e) => { mgr.subFilter.group = e.target.value; mgr.render(); });
  root.querySelector('#hscl-sub-add')?.addEventListener('click', () => openSubmissionModal(mgr, null));
  root.querySelector('#hscl-sub-seed')?.addEventListener('click', () => {
    if (!Array.isArray(mgr.data.submissions)) mgr.data.submissions = [];
    const existing = new Set(mgr.data.submissions.map((x) => x.name.toLowerCase()));
    let added = 0;
    DEFAULT_SUBMISSION_TEMPLATES.forEach((tpl, i) => {
      if (!existing.has(tpl.name.toLowerCase())) {
        mgr.data.submissions.push({
          id: `SUB-${Date.now()}-${i}`,
          ...tpl,
          steps: [false, false, false, false],
          status: 'Chưa lập',
          dueDate: '',
          assignee: '',
        });
        added++;
      }
    });
    mgr.addAuditLog('Nạp danh mục hồ sơ mẫu', `${added} hồ sơ`);
    mgr.saveLocal();
    mgr.render();
    mgr.showToast(`Đã nạp ${added} hồ sơ mẫu vào danh sách.`, 'success');
  });
  root.querySelectorAll('.hscl-sub-step-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-sub-id');
      const idx = Number(btn.getAttribute('data-step-idx'));
      const item = mgr.data.submissions?.find((x) => x.id === id);
      if (!item) return;
      if (!Array.isArray(item.steps) || item.steps.length !== 4) item.steps = [false, false, false, false];
      item.steps[idx] = !item.steps[idx];
      if (item.steps.every(Boolean)) item.status = 'Hoàn tất';
      else if (item.steps.some(Boolean)) item.status = 'Đang trình';
      else item.status = 'Chưa lập';
      mgr.saveLocal();
      mgr.render();
    });
  });
  root.querySelectorAll('.hscl-sub-unlock').forEach((btn) => {
    btn.addEventListener('click', () => {
      const item = mgr.data.submissions?.find((x) => x.id === btn.getAttribute('data-sub-id'));
      if (!item) return;
      item.status = 'Đang trình';
      item.steps = [true, true, true, false];
      mgr.saveLocal();
      mgr.render();
    });
  });
  root.querySelectorAll('.hscl-sub-edit').forEach((btn) => {
    btn.addEventListener('click', () => {
      const item = mgr.data.submissions?.find((x) => x.id === btn.getAttribute('data-sub-id'));
      if (item) openSubmissionModal(mgr, item);
    });
  });
  root.querySelectorAll('.hscl-sub-del').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-sub-id');
      if (!confirm('Xóa hồ sơ trình ký này?')) return;
      mgr.data.submissions = (mgr.data.submissions || []).filter((x) => x.id !== id);
      mgr.saveLocal();
      mgr.render();
    });
  });
}

// ==================== 3. VẬT LIỆU ====================
function classifyMaterialIssues(materials) {
  const today = new Date().toISOString().slice(0, 10);
  const unapproved = [];
  const overdue = [];
  const failedTest = [];
  const uncategorized = [];
  (materials || []).forEach((m) => {
    if (m.status !== 'Đã duyệt') unapproved.push(m);
    if (m.status !== 'Đã duyệt' && m.dueDate && m.dueDate < today) overdue.push(m);
    if (m.testStatus === 'Không đạt' || m.testStatus === 'Chưa lấy mẫu') failedTest.push(m);
    if (!m.category || !m.supplier) uncategorized.push(m);
  });
  return { unapproved, overdue, failedTest, uncategorized };
}

export function renderMaterials(mgr) {
  const list = Array.isArray(mgr.data.materials) ? mgr.data.materials : [];
  const f = mgr.matFilter || { q: '', issue: '', cat: '' };
  const issues = classifyMaterialIssues(list);

  let pool = list;
  if (f.issue === 'unapproved') pool = issues.unapproved;
  else if (f.issue === 'overdue') pool = issues.overdue;
  else if (f.issue === 'failedTest') pool = issues.failedTest;
  else if (f.issue === 'uncategorized') pool = issues.uncategorized;

  const filtered = pool.filter((m) => {
    if (f.cat && m.category !== f.cat) return false;
    if (f.q && !`${m.name} ${m.code} ${m.supplier}`.toLowerCase().includes(f.q.toLowerCase())) return false;
    return true;
  });

  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Hồ sơ chất lượng &rsaquo; Vật liệu</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Vật liệu</h1>
        <p class="hscl-page-subtitle">Theo dõi duyệt mẫu, chứng chỉ PGH / CO / CQ, thí nghiệm và vật liệu liên quan trong biên bản.</p>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap;">
        <button type="button" id="hscl-mat-add" class="hscl-btn-accent"><i class="fa-solid fa-plus"></i> Thêm vật liệu</button>
      </div>
    </div>

    <div class="hscl-alert-strip">
      <strong style="color:var(--danger); font-size:0.84rem;"><i class="fa-solid fa-triangle-exclamation"></i> Cần xử lý:</strong>
      <button type="button" class="hscl-alert-pill ${f.issue === 'unapproved' ? 'active' : ''}" data-mat-issue="unapproved">${issues.unapproved.length} chưa trình / chưa duyệt mẫu</button>
      <button type="button" class="hscl-alert-pill ${f.issue === 'overdue' ? 'active' : ''}" data-mat-issue="overdue">${issues.overdue.length} mẫu trễ hạn</button>
      <button type="button" class="hscl-alert-pill ${f.issue === 'failedTest' ? 'active' : ''}" data-mat-issue="failedTest">${issues.failedTest.length} thí nghiệm chưa đạt / chưa lấy mẫu</button>
      <button type="button" class="hscl-alert-pill ${f.issue === 'uncategorized' ? 'active' : ''}" data-mat-issue="uncategorized">${issues.uncategorized.length} thiếu NCC / chưa phân loại</button>
      ${f.issue ? `<button type="button" id="hscl-mat-clear-issue" class="button button-outline button-sm" style="margin-left:auto;">Hiện tất cả</button>` : ''}
    </div>

    <div class="hscl-filter-bar">
      <input type="text" id="hscl-mat-q" value="${esc(f.q)}" placeholder="Tìm tên vật liệu, mã hiệu, nhà cung cấp...">
      <select id="hscl-mat-cat">
        <option value="">Phân loại: Tất cả</option>
        <option value="VLC" ${f.cat === 'VLC' ? 'selected' : ''}>VLC — Vật liệu chính</option>
        <option value="VLP" ${f.cat === 'VLP' ? 'selected' : ''}>VLP — Vật liệu phụ</option>
      </select>
      <span style="margin-left:auto; font-size:0.78rem; color:var(--text-muted); font-weight:600;">${filtered.length} / ${list.length} vật liệu</span>
    </div>

    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table">
        <thead>
          <tr>
            <th style="width:70px;">Loại</th>
            <th>Tên vật liệu &amp; Mã hiệu</th>
            <th>Nhà cung cấp</th>
            <th style="width:90px;">Khối lượng</th>
            <th style="width:185px;">Hồ sơ kèm theo</th>
            <th style="width:110px;">Thí nghiệm</th>
            <th style="width:110px;">Duyệt mẫu</th>
            <th style="width:86px; text-align:right;">Thao tác</th>
          </tr>
        </thead>
        <tbody>
          ${filtered.length === 0 ? `
            <tr><td colspan="8" style="text-align:center; padding:28px; color:var(--text-muted);">Chưa có vật liệu nào phù hợp. Bấm <strong>+ Thêm vật liệu</strong> để khai báo.</td></tr>
          ` : filtered.map((m) => `
            <tr>
              <td><span class="hscl-pill ${m.category === 'VLC' ? 'success' : 'info'}">${esc(m.category || 'VLC')}</span></td>
              <td>
                <div style="font-weight:700;">${esc(m.name)}</div>
                <div style="font-size:0.74rem; color:var(--text-muted);">${esc(m.code || 'Chưa có mã hiệu')}</div>
              </td>
              <td>${esc(m.supplier || '—')}</td>
              <td>${esc(m.quantity || '—')}</td>
              <td>
                <div style="display:flex; flex-wrap:wrap; gap:4px;">
                  ${['PGH', 'CQ', 'Hợp quy', 'Môi trường'].map((doc) => {
                    const has = (m.docs || {})[doc];
                    return `<span class="hscl-doc-tag ${has ? 'ok' : 'miss'}">${doc}</span>`;
                  }).join('')}
                </div>
              </td>
              <td>${statusBadgeHtml(m.testStatus || 'Chưa lấy mẫu')}</td>
              <td>${statusBadgeHtml(m.status || 'Chưa trình')}</td>
              <td style="text-align:right; white-space:nowrap;">
                <button type="button" class="button button-outline button-sm hscl-mat-edit" data-mat-id="${esc(m.id)}"><i class="fa-solid fa-pen"></i></button>
                <button type="button" class="button button-outline button-sm hscl-mat-del" data-mat-id="${esc(m.id)}" style="color:var(--danger);"><i class="fa-solid fa-trash"></i></button>
              </td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    </div>
  `;
}

export function openMaterialModal(mgr, item = null, onCreated = null) {
  document.getElementById('hscl-mat-modal')?.remove();
  const isNew = !item;
  const m = item || {
    id: `MAT-${Date.now()}`,
    category: 'VLC',
    name: '',
    code: '',
    supplier: '',
    quantity: '',
    dueDate: '',
    status: 'Chưa trình',
    testStatus: 'Chưa lấy mẫu',
    docs: { PGH: false, CQ: false, 'Hợp quy': false, 'Môi trường': false },
  };
  const docs = m.docs || {};
  const modal = document.createElement('div');
  modal.id = 'hscl-mat-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9996';
  modal.innerHTML = `
    <div class="modal-container" style="max-width:600px; width:94vw; padding:20px;">
      <h3 style="margin:0 0 12px;">${isNew ? 'Thêm vật liệu' : 'Chi tiết vật liệu'}</h3>
      <div style="display:flex; flex-direction:column; gap:10px;">
        <div class="qaqc-form-grid-3">
          <div class="qaqc-field">
            <label>Phân loại</label>
            <select id="hscl-mm-cat">
              <option value="VLC" ${m.category === 'VLC' ? 'selected' : ''}>VLC (Vật liệu chính)</option>
              <option value="VLP" ${m.category === 'VLP' ? 'selected' : ''}>VLP (Vật liệu phụ)</option>
            </select>
          </div>
          <div class="qaqc-field" style="grid-column: span 2;">
            <label>Tên vật liệu *</label>
            <input type="text" id="hscl-mm-name" value="${esc(m.name)}" placeholder="VD: Thùng tủ MDF chống ẩm phủ Laminate">
          </div>
        </div>
        <div class="qaqc-form-grid-3">
          <div class="qaqc-field"><label>Mã hiệu / Quy cách</label><input type="text" id="hscl-mm-code" value="${esc(m.code || '')}" placeholder="VD: LK006A"></div>
          <div class="qaqc-field"><label>Nhà cung cấp</label><input type="text" id="hscl-mm-supplier" value="${esc(m.supplier || '')}" placeholder="VD: NCC A"></div>
          <div class="qaqc-field"><label>Khối lượng</label><input type="text" id="hscl-mm-qty" value="${esc(m.quantity || '')}" placeholder="VD: 20 m2"></div>
        </div>
        <div class="qaqc-form-grid-3">
          <div class="qaqc-field">
            <label>Duyệt mẫu</label>
            <select id="hscl-mm-status">
              <option value="Chưa trình" ${m.status === 'Chưa trình' ? 'selected' : ''}>Chưa trình</option>
              <option value="Đã trình" ${m.status === 'Đã trình' ? 'selected' : ''}>Đã trình</option>
              <option value="Đã duyệt" ${m.status === 'Đã duyệt' ? 'selected' : ''}>Đã duyệt</option>
            </select>
          </div>
          <div class="qaqc-field">
            <label>Thí nghiệm</label>
            <select id="hscl-mm-test">
              <option value="Chưa lấy mẫu" ${m.testStatus === 'Chưa lấy mẫu' ? 'selected' : ''}>Chưa lấy mẫu</option>
              <option value="Chờ kết quả" ${m.testStatus === 'Chờ kết quả' ? 'selected' : ''}>Chờ kết quả</option>
              <option value="Đạt" ${m.testStatus === 'Đạt' ? 'selected' : ''}>Đạt</option>
              <option value="Không đạt" ${m.testStatus === 'Không đạt' ? 'selected' : ''}>Không đạt</option>
            </select>
          </div>
          <div class="qaqc-field"><label>Hạn trình mẫu</label><input type="date" id="hscl-mm-due" value="${esc(m.dueDate || '')}"></div>
        </div>
        <div class="qaqc-field">
          <label>Chứng từ đính kèm đã có</label>
          <div style="display:flex; gap:14px; flex-wrap:wrap; padding:6px 0;">
            ${['PGH', 'CQ', 'Hợp quy', 'Môi trường'].map((doc) => `
              <label style="display:inline-flex; align-items:center; gap:6px; cursor:pointer; font-weight:600;">
                <input type="checkbox" class="hscl-mm-doc" value="${doc}" ${docs[doc] ? 'checked' : ''}> ${doc}
              </label>
            `).join('')}
          </div>
        </div>
      </div>
      <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:16px;">
        <button type="button" id="hscl-mm-cancel" class="button button-outline button-sm">Hủy</button>
        <button type="button" id="hscl-mm-save" class="hscl-btn-accent">Lưu vật liệu</button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);
  modal.querySelector('#hscl-mm-cancel')?.addEventListener('click', () => modal.remove());
  modal.querySelector('#hscl-mm-save')?.addEventListener('click', () => {
    const name = modal.querySelector('#hscl-mm-name').value.trim();
    if (!name) { mgr.showToast('Vui lòng nhập tên vật liệu.', 'warning'); return; }
    m.category = modal.querySelector('#hscl-mm-cat').value;
    m.name = name;
    m.code = modal.querySelector('#hscl-mm-code').value.trim();
    m.supplier = modal.querySelector('#hscl-mm-supplier').value.trim();
    m.quantity = modal.querySelector('#hscl-mm-qty').value.trim();
    m.status = modal.querySelector('#hscl-mm-status').value;
    m.testStatus = modal.querySelector('#hscl-mm-test').value;
    m.dueDate = modal.querySelector('#hscl-mm-due').value;
    m.docs = {};
    modal.querySelectorAll('.hscl-mm-doc').forEach((c) => { m.docs[c.value] = !!c.checked; });
    if (isNew) {
      if (!Array.isArray(mgr.data.materials)) mgr.data.materials = [];
      mgr.data.materials.unshift(m);
      mgr.addAuditLog('Thêm vật liệu', m.name);
    } else {
      mgr.addAuditLog('Cập nhật vật liệu', m.name);
    }
    mgr.saveLocal();
    modal.remove();
    if (typeof onCreated === 'function') onCreated(m);
    else mgr.render();
  });
}

export function bindMaterials(mgr, root) {
  if (!mgr.matFilter) mgr.matFilter = { q: '', issue: '', cat: '' };
  root.querySelector('#hscl-mat-add')?.addEventListener('click', () => openMaterialModal(mgr, null));
  root.querySelector('#hscl-mat-q')?.addEventListener('input', (e) => {
    mgr.matFilter.q = e.target.value;
    mgr.render();
    const el = document.getElementById('hscl-mat-q');
    if (el) { el.focus(); el.setSelectionRange(el.value.length, el.value.length); }
  });
  root.querySelector('#hscl-mat-cat')?.addEventListener('change', (e) => { mgr.matFilter.cat = e.target.value; mgr.render(); });
  root.querySelectorAll('[data-mat-issue]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const val = btn.getAttribute('data-mat-issue');
      mgr.matFilter.issue = mgr.matFilter.issue === val ? '' : val;
      mgr.render();
    });
  });
  root.querySelector('#hscl-mat-clear-issue')?.addEventListener('click', () => { mgr.matFilter.issue = ''; mgr.render(); });
  root.querySelectorAll('.hscl-mat-edit').forEach((btn) => {
    btn.addEventListener('click', () => {
      const m = mgr.data.materials?.find((x) => x.id === btn.getAttribute('data-mat-id'));
      if (m) openMaterialModal(mgr, m);
    });
  });
  root.querySelectorAll('.hscl-mat-del').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-mat-id');
      if (!confirm('Xóa vật liệu này?')) return;
      mgr.data.materials = (mgr.data.materials || []).filter((x) => x.id !== id);
      mgr.saveLocal();
      mgr.render();
    });
  });
}

// ==================== 4. NGHIỆM THU & BIÊN BẢN 2 CỘT ====================
export function renderAcceptance(mgr) {
  const list = Array.isArray(mgr.data.acceptances) ? mgr.data.acceptances : [];
  const f = mgr.accFilter || { q: '', area: '', status: '' };
  const areas = mgr.data.areas || [];
  const filtered = list.filter((a) => {
    if (f.area && a.area !== f.area) return false;
    if (f.status && a.status !== f.status) return false;
    if (f.q && !`${a.name} ${a.code} ${a.area} ${a.workType}`.toLowerCase().includes(f.q.toLowerCase())) return false;
    return true;
  });

  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Hồ sơ chất lượng &rsaquo; Nghiệm thu</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Nghiệm thu</h1>
        <p class="hscl-page-subtitle">Quản lý biên bản nghiệm thu công việc, vật liệu, cấp số biên bản và liên kết vật liệu / thư viện kiểm tra.</p>
      </div>
      <button type="button" id="hscl-acc-add" class="hscl-btn-accent"><i class="fa-solid fa-plus"></i> Tạo biên bản</button>
    </div>

    <div class="hscl-filter-bar">
      <input type="text" id="hscl-acc-q" value="${esc(f.q)}" placeholder="Tìm nội dung, số biên bản, khu vực...">
      <select id="hscl-acc-area">
        <option value="">Khu vực: Tất cả</option>
        ${areas.map((ar) => `<option value="${esc(ar.name)}" ${f.area === ar.name ? 'selected' : ''}>${esc(ar.name)}</option>`).join('')}
      </select>
      <select id="hscl-acc-status">
        <option value="">Trạng thái: Tất cả</option>
        <option value="Dự thảo" ${f.status === 'Dự thảo' ? 'selected' : ''}>Dự thảo</option>
        <option value="Đã trình" ${f.status === 'Đã trình' ? 'selected' : ''}>Đã trình</option>
        <option value="Đã ký" ${f.status === 'Đã ký' ? 'selected' : ''}>Đã ký</option>
        <option value="Không đạt" ${f.status === 'Không đạt' ? 'selected' : ''}>Không đạt</option>
      </select>
      <span style="margin-left:auto; font-size:0.78rem; color:var(--text-muted); font-weight:600;">${filtered.length} / ${list.length} biên bản</span>
    </div>

    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table">
        <thead>
          <tr>
            <th style="width:120px;">Số biên bản</th>
            <th>Nội dung nghiệm thu</th>
            <th>Khu vực / Hạng mục</th>
            <th style="width:120px;">Công tác</th>
            <th style="width:95px;">Ngày YC</th>
            <th style="width:95px;">Ngày NT</th>
            <th style="width:95px;">Vật liệu</th>
            <th style="width:105px;">Trạng thái</th>
          </tr>
        </thead>
        <tbody>
          ${filtered.length === 0 ? `
            <tr><td colspan="8" style="text-align:center; padding:28px; color:var(--text-muted);">Chưa có biên bản nghiệm thu nào. Bấm <strong>+ Tạo biên bản</strong> để lập biên bản dự thảo.</td></tr>
          ` : filtered.map((a) => `
            <tr class="hscl-acc-row" data-acc-id="${esc(a.id)}" style="cursor:pointer;">
              <td><strong>${esc(a.code || 'Chưa cấp')}</strong></td>
              <td>
                <div style="font-weight:700;">${esc(a.name)}</div>
                <div style="font-size:0.73rem; color:var(--text-muted);">${esc(a.kind || 'Nghiệm thu công việc')}</div>
              </td>
              <td>${esc(a.area || '—')}</td>
              <td>${esc(a.workType || '—')}</td>
              <td>${fmtDate(a.requestDate)}</td>
              <td>${fmtDate(a.acceptDate)}</td>
              <td><span class="hscl-pill">${(a.materialIds || []).length} VL</span></td>
              <td>${statusBadgeHtml(a.status || 'Dự thảo')}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    </div>
  `;
}

function downloadAcceptanceHtml(mgr, acc, linkedMaterials) {
  const cfg = mgr.getActiveProjectConfig();
  const ps = mgr.data.printSettings || {};
  const workObj = (mgr.data.sharedWorks || []).find((w) => w.name === acc.workType);
  const checkItems = workObj?.items || [];
  const html = `<!DOCTYPE html>
<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word'>
<head><meta charset="utf-8"><title>${esc(acc.code || acc.name)}</title>
<style>
  body { font-family: "Times New Roman", serif; font-size: 13px; line-height: 1.45; margin: 20mm; color: #111; }
  table { width: 100%; border-collapse: collapse; margin: 8px 0 12px; }
  th, td { border: 1px solid #111; padding: 5px 8px; font-size: 12px; }
  h2 { text-align: center; text-transform: uppercase; margin: 6px 0; font-size: 15px; }
</style></head>
<body>
  <div style="text-align:center; font-weight:bold;">${esc(ps.companyHeader || cfg.generalContractor || 'CÔNG TY XÂY DỰNG')}</div>
  <div style="text-align:center; font-size:12px; margin-bottom:10px;">${esc(ps.subHeader || cfg.managementBoard || '')}</div>
  <h2>BIÊN BẢN ${esc(acc.kind || 'NGHIỆM THU CÔNG VIỆC').toUpperCase()}</h2>
  <div style="text-align:center; font-style:italic; margin-bottom:12px;">Số: ${esc(acc.code || '........')}</div>
  <p><strong>1. Dự án:</strong> ${esc(cfg.projectName || '')} &nbsp;|&nbsp; <strong>Địa điểm:</strong> ${esc(cfg.location || '')}</p>
  <p><strong>2. Đối tượng nghiệm thu:</strong> ${esc(acc.name)} — <strong>Khu vực:</strong> ${esc(acc.area || '')}</p>
  <p><strong>3. Thời gian:</strong> Bắt đầu ${fmtDate(acc.startDate)} (${acc.days || 1} ngày) &nbsp;|&nbsp; Yêu cầu NT: ${fmtDate(acc.requestDate)} &nbsp;|&nbsp; Nghiệm thu: ${fmtDate(acc.acceptDate)}</p>
  <p><strong>4. Thành phần ký:</strong></p>
  <ul>
    <li>Chủ đầu tư: ${esc(cfg.investor || '—')}</li>
    <li>Tư vấn giám sát: ${esc(cfg.supervisionConsultant || '—')}</li>
    <li>Tổng thầu / Nhà thầu: ${esc(cfg.generalContractor || '—')}</li>
  </ul>
  <p><strong>5. Kết quả kiểm tra (${esc(acc.workType || 'Theo tiêu chuẩn')}):</strong></p>
  <table>
    <thead><tr><th style="width:40px;">STT</th><th>Nội dung kiểm tra</th><th style="width:90px;">Kết quả</th></tr></thead>
    <tbody>
      ${checkItems.length ? checkItems.map((it, i) => `<tr><td style="text-align:center;">${i + 1}</td><td>${esc(it)}</td><td style="text-align:center;">Đạt</td></tr>`).join('') : `<tr><td colspan="3" style="text-align:center;">Đạt yêu cầu kỹ thuật &amp; bản vẽ thiết kế được duyệt</td></tr>`}
    </tbody>
  </table>
  ${linkedMaterials.length ? `
    <p><strong>6. Vật liệu sử dụng liên quan:</strong></p>
    <table>
      <thead><tr><th style="width:40px;">STT</th><th>Tên vật liệu</th><th>Mã hiệu</th><th>Nhà cung cấp</th><th>Trạng thái duyệt</th></tr></thead>
      <tbody>
        ${linkedMaterials.map((m, i) => `<tr><td style="text-align:center;">${i + 1}</td><td>${esc(m.name)}</td><td>${esc(m.code || '')}</td><td>${esc(m.supplier || '')}</td><td style="text-align:center;">${esc(m.status || '')}</td></tr>`).join('')}
      </tbody>
    </table>
  ` : ''}
</body></html>`;
  const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `${(acc.code || 'Bien_ban_NT').replace(/[^a-zA-Z0-9_-]/g, '_')}.doc`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1500);
}

export function openAcceptanceModal(mgr, item = null) {
  document.getElementById('hscl-acc-modal')?.remove();
  const isNew = !item;
  const acc = item ? JSON.parse(JSON.stringify(item)) : {
    id: `ACC-${Date.now()}`,
    kind: 'Nghiệm thu công việc',
    code: '',
    name: '',
    area: (mgr.data.areas?.[0]?.name) || '',
    workType: (mgr.data.sharedWorks?.find((w) => w.enabled !== false)?.name) || '',
    startDate: new Date().toISOString().slice(0, 10),
    days: 1,
    requestDate: '',
    acceptDate: '',
    status: 'Dự thảo',
    materialIds: [],
  };

  const areas = mgr.data.areas || [];
  const works = (mgr.data.sharedWorks || []).filter((w) => w.enabled !== false);

  const modal = document.createElement('div');
  modal.id = 'hscl-acc-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9995';

  const renderModalBody = () => {
    const allMats = mgr.data.materials || [];
    const linked = (acc.materialIds || []).map((id) => allMats.find((m) => m.id === id)).filter(Boolean);
    const unapproved = linked.filter((m) => m.status !== 'Đã duyệt');

    modal.innerHTML = `
      <div class="modal-container" style="width:95vw; max-width:1080px; max-height:92vh; display:flex; flex-direction:column; padding:0; overflow:hidden;">
        <div style="padding:12px 18px; border-bottom:1px solid var(--border-color); display:flex; justify-content:space-between; align-items:center;">
          <strong style="font-size:1rem;">${esc(acc.status || 'Biên bản dự thảo')} ${acc.code ? `· ${esc(acc.code)}` : ''}</strong>
          <button type="button" id="hscl-ma-close" class="button button-outline button-sm">Đóng</button>
        </div>

        <div style="padding:14px 18px; overflow-y:auto; flex:1; display:flex; flex-direction:column; gap:12px;">
          ${unapproved.map((m) => `
            <div style="padding:8px 12px; border:1px solid rgba(239,68,68,0.35); background:rgba(239,68,68,0.08); color:var(--danger); border-radius:8px; font-size:0.82rem; font-weight:600;">
              Vật liệu chưa được duyệt: ${esc(m.name)}${m.code ? ` (${esc(m.code)})` : ''}
            </div>
          `).join('')}

          <div class="hscl-acc-2col">
            <div class="hscl-settings-card">
              <div style="font-size:0.74rem; font-weight:800; color:var(--text-muted); text-transform:uppercase; margin-bottom:10px;">Thông tin biên bản</div>
              <div class="qaqc-form-grid-2">
                <div class="qaqc-field">
                  <label>Loại biên bản</label>
                  <select id="hscl-ma-kind">
                    ${['Nghiệm thu công việc', 'Nghiệm thu vật liệu', 'Nghiệm thu giai đoạn'].map((k) => `<option value="${k}" ${acc.kind === k ? 'selected' : ''}>${k}</option>`).join('')}
                  </select>
                </div>
                <div class="qaqc-field">
                  <label>Số biên bản</label>
                  <input type="text" id="hscl-ma-code" value="${esc(acc.code || '')}" placeholder="Chưa cấp (bấm Cấp số biên bản)">
                </div>
              </div>
              <div class="qaqc-field" style="margin-top:10px;">
                <label>Nội dung nghiệm thu *</label>
                <input type="text" id="hscl-ma-name" value="${esc(acc.name || '')}" placeholder="VD: Lắp đặt tủ đầu giường">
              </div>
              <div class="qaqc-field" style="margin-top:10px;">
                <label>Khu vực / hạng mục</label>
                <input type="text" id="hscl-ma-area" list="hscl-areas-datalist" value="${esc(acc.area || '')}" placeholder="Chọn hoặc nhập khu vực...">
                <datalist id="hscl-areas-datalist">${areas.map((ar) => `<option value="${esc(ar.name)}">`).join('')}</datalist>
              </div>
              <div class="qaqc-field" style="margin-top:10px;">
                <label>Công tác (thư viện checklist)</label>
                <select id="hscl-ma-work">
                  <option value="">-- Chọn công tác --</option>
                  ${works.map((w) => `<option value="${esc(w.name)}" ${acc.workType === w.name ? 'selected' : ''}>${esc(w.name)} (${(w.items || []).length} mục)</option>`).join('')}
                </select>
              </div>
              <div class="qaqc-form-grid-2" style="margin-top:10px;">
                <div class="qaqc-field"><label>Ngày bắt đầu thi công</label><input type="date" id="hscl-ma-start" value="${esc(acc.startDate || '')}"></div>
                <div class="qaqc-field"><label>Số ngày thi công</label><input type="number" id="hscl-ma-days" value="${Number(acc.days || 1)}" min="1"></div>
                <div class="qaqc-field"><label>Ngày yêu cầu NT</label><input type="date" id="hscl-ma-req" value="${esc(acc.requestDate || '')}"></div>
                <div class="qaqc-field"><label>Ngày nghiệm thu</label><input type="date" id="hscl-ma-accdate" value="${esc(acc.acceptDate || '')}"></div>
              </div>
              <div class="qaqc-field" style="margin-top:10px;">
                <label>Trạng thái</label>
                <select id="hscl-ma-status">
                  ${['Dự thảo', 'Đã trình', 'Đã ký', 'Không đạt'].map((st) => `<option value="${st}" ${acc.status === st ? 'selected' : ''}>${st}</option>`).join('')}
                </select>
              </div>
            </div>

            <div class="hscl-settings-card">
              <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; margin-bottom:10px;">
                <div>
                  <strong style="font-size:0.94rem;">Vật liệu liên quan (${linked.length})</strong>
                  <div style="font-size:0.75rem; color:var(--text-muted);">Xanh = đã có chứng từ, Đỏ = chưa có</div>
                </div>
                <div style="display:flex; gap:6px;">
                  <button type="button" id="hscl-ma-pick-mat" class="hscl-btn-accent" style="padding:5px 10px; font-size:0.76rem;"><i class="fa-solid fa-cubes"></i> Chọn từ Kho VL</button>
                  <button type="button" id="hscl-ma-new-mat" class="hscl-btn-accent" style="padding:5px 10px; font-size:0.76rem;"><i class="fa-solid fa-plus"></i> Thêm VL</button>
                </div>
              </div>

              <div id="hscl-ma-mat-picker" style="display:none; margin-bottom:10px; padding:8px; border:1px solid var(--border-color); border-radius:8px; background:var(--bg-card-subtle); max-height:150px; overflow-y:auto;">
                ${allMats.length ? allMats.map((m) => `
                  <label style="display:flex; align-items:center; gap:8px; padding:4px 0; cursor:pointer; font-size:0.8rem;">
                    <input type="checkbox" class="hscl-ma-mat-chk" value="${esc(m.id)}" ${acc.materialIds.includes(m.id) ? 'checked' : ''}>
                    <span><strong>${esc(m.name)}</strong> ${m.code ? `(${esc(m.code)})` : ''} — ${esc(m.status || 'Chưa trình')}</span>
                  </label>
                `).join('') : `<div style="font-size:0.78rem; color:var(--text-muted);">Kho vật liệu đang trống. Bấm "+ Thêm VL" để tạo mới.</div>`}
              </div>

              <div style="display:flex; flex-direction:column; gap:8px;">
                ${linked.length ? linked.map((m) => `
                  <div class="hscl-maint-row" style="align-items:flex-start;">
                    <span class="hscl-pill ${m.category === 'VLC' ? 'success' : 'info'}">${esc(m.category || 'VLC')}</span>
                    <div style="flex:1; min-width:0;">
                      <div style="font-weight:700; font-size:0.84rem;">${esc(m.name)}</div>
                      <div style="font-size:0.74rem; color:var(--text-muted); margin:2px 0 4px;">${esc(m.supplier || 'Chưa rõ NCC')} · ${esc(m.code || 'Chưa có mã hiệu')}</div>
                      <div style="display:flex; flex-wrap:wrap; gap:4px; align-items:center;">
                        ${m.quantity ? `<span style="font-size:0.72rem; font-weight:700;">${esc(m.quantity)}</span>` : ''}
                        ${['PGH', 'CQ', 'Hợp quy', 'Môi trường'].map((doc) => `<span class="hscl-doc-tag ${(m.docs || {})[doc] ? 'ok' : 'miss'}">${doc}</span>`).join('')}
                        ${statusBadgeHtml(m.status || 'Chưa trình')}
                      </div>
                    </div>
                    <button type="button" class="button button-outline button-sm hscl-ma-unlink-mat" data-mat-id="${esc(m.id)}" title="Bỏ liên kết">&times;</button>
                  </div>
                `).join('') : `<div style="padding:22px; text-align:center; color:var(--text-muted); border:1px dashed var(--border-color); border-radius:8px; font-size:0.82rem;">Chưa gắn vật liệu nào cho biên bản này.</div>`}
              </div>
            </div>
          </div>
        </div>

        <div style="padding:10px 18px; border-top:1px solid var(--border-color); display:flex; justify-content:flex-end; flex-wrap:wrap; gap:8px; background:var(--bg-card);">
          <button type="button" id="hscl-ma-save" class="hscl-btn-accent">Lưu</button>
          <button type="button" id="hscl-ma-issue-code" class="hscl-btn-accent">Cấp số biên bản</button>
          ${!isNew ? `<button type="button" id="hscl-ma-del" class="hscl-btn-accent" style="background:#ef4444;">Xóa</button>` : ''}
          <button type="button" id="hscl-ma-download" class="hscl-btn-accent"><i class="fa-solid fa-file-word"></i> Tải biên bản (Word)</button>
        </div>
      </div>
    `;

    const syncAccFields = () => {
      acc.kind = modal.querySelector('#hscl-ma-kind').value;
      acc.code = modal.querySelector('#hscl-ma-code').value.trim();
      acc.name = modal.querySelector('#hscl-ma-name').value.trim();
      acc.area = modal.querySelector('#hscl-ma-area').value.trim();
      acc.workType = modal.querySelector('#hscl-ma-work').value;
      acc.startDate = modal.querySelector('#hscl-ma-start').value;
      acc.days = Number(modal.querySelector('#hscl-ma-days').value || 1);
      acc.requestDate = modal.querySelector('#hscl-ma-req').value;
      acc.acceptDate = modal.querySelector('#hscl-ma-accdate').value;
      acc.status = modal.querySelector('#hscl-ma-status').value;
    };

    modal.querySelector('#hscl-ma-close')?.addEventListener('click', () => modal.remove());
    modal.querySelector('#hscl-ma-pick-mat')?.addEventListener('click', () => {
      const box = modal.querySelector('#hscl-ma-mat-picker');
      if (box) box.style.display = box.style.display === 'none' ? 'block' : 'none';
    });
    modal.querySelectorAll('.hscl-ma-mat-chk').forEach((chk) => {
      chk.addEventListener('change', () => {
        syncAccFields();
        const id = chk.value;
        if (chk.checked && !acc.materialIds.includes(id)) acc.materialIds.push(id);
        if (!chk.checked) acc.materialIds = acc.materialIds.filter((x) => x !== id);
        renderModalBody();
      });
    });
    modal.querySelectorAll('.hscl-ma-unlink-mat').forEach((btn) => {
      btn.addEventListener('click', () => {
        syncAccFields();
        const id = btn.getAttribute('data-mat-id');
        acc.materialIds = acc.materialIds.filter((x) => x !== id);
        renderModalBody();
      });
    });
    modal.querySelector('#hscl-ma-new-mat')?.addEventListener('click', () => {
      syncAccFields();
      openMaterialModal(mgr, null, (created) => {
        if (!acc.materialIds.includes(created.id)) acc.materialIds.push(created.id);
        renderModalBody();
      });
    });
    modal.querySelector('#hscl-ma-issue-code')?.addEventListener('click', () => {
      syncAccFields();
      const prefix = mgr.data.printSettings?.docPrefix || 'BBNT-';
      const nextNo = (mgr.data.acceptances || []).length + (isNew ? 1 : 0);
      acc.code = `${prefix}${String(nextNo).padStart(3, '0')}`;
      if (acc.status === 'Dự thảo') acc.status = 'Đã trình';
      renderModalBody();
    });
    modal.querySelector('#hscl-ma-download')?.addEventListener('click', () => {
      syncAccFields();
      downloadAcceptanceHtml(mgr, acc, linked);
    });
    modal.querySelector('#hscl-ma-del')?.addEventListener('click', () => {
      if (!confirm('Xóa biên bản nghiệm thu này?')) return;
      mgr.data.acceptances = (mgr.data.acceptances || []).filter((x) => x.id !== acc.id);
      mgr.saveLocal();
      modal.remove();
      mgr.render();
    });
    modal.querySelector('#hscl-ma-save')?.addEventListener('click', () => {
      syncAccFields();
      if (!acc.name) { mgr.showToast('Vui lòng nhập nội dung nghiệm thu.', 'warning'); return; }
      if (!Array.isArray(mgr.data.acceptances)) mgr.data.acceptances = [];
      if (isNew) {
        mgr.data.acceptances.unshift(acc);
        mgr.addAuditLog('Tạo biên bản nghiệm thu', acc.name);
      } else {
        const idx = mgr.data.acceptances.findIndex((x) => x.id === acc.id);
        if (idx >= 0) mgr.data.acceptances[idx] = acc;
        mgr.addAuditLog('Cập nhật biên bản nghiệm thu', acc.name);
      }
      mgr.saveLocal();
      modal.remove();
      mgr.render();
    });
  };

  document.body.appendChild(modal);
  renderModalBody();
}

export function bindAcceptance(mgr, root) {
  if (!mgr.accFilter) mgr.accFilter = { q: '', area: '', status: '' };
  root.querySelector('#hscl-acc-add')?.addEventListener('click', () => openAcceptanceModal(mgr, null));
  root.querySelector('#hscl-acc-q')?.addEventListener('input', (e) => {
    mgr.accFilter.q = e.target.value;
    mgr.render();
    const el = document.getElementById('hscl-acc-q');
    if (el) { el.focus(); el.setSelectionRange(el.value.length, el.value.length); }
  });
  root.querySelector('#hscl-acc-area')?.addEventListener('change', (e) => { mgr.accFilter.area = e.target.value; mgr.render(); });
  root.querySelector('#hscl-acc-status')?.addEventListener('change', (e) => { mgr.accFilter.status = e.target.value; mgr.render(); });
  root.querySelectorAll('.hscl-acc-row').forEach((row) => {
    row.addEventListener('click', () => {
      const acc = mgr.data.acceptances?.find((x) => x.id === row.getAttribute('data-acc-id'));
      if (acc) openAcceptanceModal(mgr, acc);
    });
  });
}

// ==================== 5. DANH MỤC BIÊN BẢN ====================
export function renderMinutesIndex(mgr) {
  const list = Array.isArray(mgr.data.acceptances) ? mgr.data.acceptances : [];
  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Hồ sơ chất lượng &rsaquo; Danh mục biên bản</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Danh mục biên bản</h1>
        <p class="hscl-page-subtitle">Bảng tổng hợp toàn bộ biên bản nghiệm thu phục vụ hoàn công (${list.length} biên bản).</p>
      </div>
      <button type="button" id="hscl-idx-export-word" class="hscl-btn-accent"><i class="fa-solid fa-file-word"></i> Xuất danh mục (Word)</button>
    </div>
    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table">
        <thead>
          <tr><th style="width:48px;">STT</th><th style="width:120px;">Số biên bản</th><th>Loại biên bản</th><th>Nội dung nghiệm thu</th><th>Khu vực</th><th style="width:95px;">Ngày YC</th><th style="width:95px;">Ngày NT</th><th style="width:105px;">Trạng thái</th></tr>
        </thead>
        <tbody>
          ${list.length === 0 ? `<tr><td colspan="8" style="text-align:center; padding:28px; color:var(--text-muted);">Chưa có biên bản nào trong danh mục.</td></tr>`
            : list.map((a, i) => `
              <tr>
                <td>${i + 1}</td>
                <td><strong>${esc(a.code || '—')}</strong></td>
                <td>${esc(a.kind || 'Nghiệm thu công việc')}</td>
                <td><strong>${esc(a.name)}</strong></td>
                <td>${esc(a.area || '—')}</td>
                <td>${fmtDate(a.requestDate)}</td>
                <td>${fmtDate(a.acceptDate)}</td>
                <td>${statusBadgeHtml(a.status || 'Dự thảo')}</td>
              </tr>
            `).join('')}
        </tbody>
      </table>
    </div>
  `;
}

export function bindMinutesIndex(mgr, root) {
  root.querySelector('#hscl-idx-export-word')?.addEventListener('click', () => {
    const list = mgr.data.acceptances || [];
    const cfg = mgr.getActiveProjectConfig();
    const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><style>body{font-family:"Times New Roman",serif;font-size:13px;}table{width:100%;border-collapse:collapse;}th,td{border:1px solid #111;padding:5px 7px;font-size:12px;}</style></head><body>
      <h3 style="text-align:center;">DANH MỤC BIÊN BẢN NGHIỆM THU</h3>
      <p><strong>Dự án:</strong> ${esc(cfg.projectName || '')}</p>
      <table><thead><tr><th>STT</th><th>Số BB</th><th>Nội dung</th><th>Khu vực</th><th>Ngày YC</th><th>Ngày NT</th><th>Trạng thái</th></tr></thead>
      <tbody>${list.map((a, i) => `<tr><td style="text-align:center;">${i + 1}</td><td>${esc(a.code || '')}</td><td>${esc(a.name)}</td><td>${esc(a.area || '')}</td><td>${fmtDate(a.requestDate)}</td><td>${fmtDate(a.acceptDate)}</td><td>${esc(a.status || '')}</td></tr>`).join('')}</tbody></table>
    </body></html>`;
    const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `Danh_muc_bien_ban_${new Date().toISOString().slice(0, 10)}.doc`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1500);
  });
}

// ==================== 6. THÍ NGHIỆM ====================
export function renderTests(mgr) {
  const list = Array.isArray(mgr.data.tests) ? mgr.data.tests : [];
  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Hồ sơ chất lượng &rsaquo; Thí nghiệm</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Thí nghiệm</h1>
        <p class="hscl-page-subtitle">Quản lý phiếu lấy mẫu, phòng LAS-XD và kết quả thí nghiệm vật liệu.</p>
      </div>
      <button type="button" id="hscl-test-add" class="hscl-btn-accent"><i class="fa-solid fa-plus"></i> Thêm mẫu thí nghiệm</button>
    </div>
    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table">
        <thead>
          <tr><th style="width:110px;">Mã mẫu</th><th>Tên mẫu / Hạng mục</th><th>Đơn vị thí nghiệm</th><th style="width:105px;">Ngày lấy mẫu</th><th style="width:105px;">Ngày có KQ</th><th style="width:115px;">Kết quả</th><th style="width:86px; text-align:right;">Thao tác</th></tr>
        </thead>
        <tbody>
          ${list.length === 0 ? `<tr><td colspan="7" style="text-align:center; padding:28px; color:var(--text-muted);">Chưa có phiếu thí nghiệm nào.</td></tr>`
            : list.map((t) => `
              <tr>
                <td><strong>${esc(t.code || '—')}</strong></td>
                <td><strong>${esc(t.name)}</strong></td>
                <td>${esc(t.lab || '—')}</td>
                <td>${fmtDate(t.sampleDate)}</td>
                <td>${fmtDate(t.resultDate)}</td>
                <td>${statusBadgeHtml(t.status || 'Chờ kết quả')}</td>
                <td style="text-align:right; white-space:nowrap;">
                  <button type="button" class="button button-outline button-sm hscl-test-edit" data-test-id="${esc(t.id)}"><i class="fa-solid fa-pen"></i></button>
                  <button type="button" class="button button-outline button-sm hscl-test-del" data-test-id="${esc(t.id)}" style="color:var(--danger);"><i class="fa-solid fa-trash"></i></button>
                </td>
              </tr>
            `).join('')}
        </tbody>
      </table>
    </div>
  `;
}

function openTestModal(mgr, item = null) {
  document.getElementById('hscl-test-modal')?.remove();
  const isNew = !item;
  const t = item || { id: `TST-${Date.now()}`, code: '', name: '', lab: '', sampleDate: new Date().toISOString().slice(0, 10), resultDate: '', status: 'Chờ kết quả' };
  const modal = document.createElement('div');
  modal.id = 'hscl-test-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9995';
  modal.innerHTML = `
    <div class="modal-container" style="max-width:520px; width:94vw; padding:20px;">
      <h3 style="margin:0 0 12px;">${isNew ? 'Thêm mẫu thí nghiệm' : 'Cập nhật mẫu thí nghiệm'}</h3>
      <div style="display:flex; flex-direction:column; gap:10px;">
        <div class="qaqc-form-grid-2">
          <div class="qaqc-field"><label>Mã mẫu</label><input type="text" id="hscl-mt-code" value="${esc(t.code)}" placeholder="VD: TN-001"></div>
          <div class="qaqc-field">
            <label>Kết quả</label>
            <select id="hscl-mt-status">
              ${['Chờ kết quả', 'Đạt', 'Không đạt'].map((s) => `<option value="${s}" ${t.status === s ? 'selected' : ''}>${s}</option>`).join('')}
            </select>
          </div>
        </div>
        <div class="qaqc-field"><label>Tên mẫu / Nội dung thí nghiệm *</label><input type="text" id="hscl-mt-name" value="${esc(t.name)}" placeholder="VD: Thí nghiệm phát thải Formaldehyde MDF"></div>
        <div class="qaqc-field"><label>Đơn vị / Phòng thí nghiệm (LAS)</label><input type="text" id="hscl-mt-lab" value="${esc(t.lab || '')}"></div>
        <div class="qaqc-form-grid-2">
          <div class="qaqc-field"><label>Ngày lấy mẫu</label><input type="date" id="hscl-mt-sdate" value="${esc(t.sampleDate || '')}"></div>
          <div class="qaqc-field"><label>Ngày có kết quả</label><input type="date" id="hscl-mt-rdate" value="${esc(t.resultDate || '')}"></div>
        </div>
      </div>
      <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:16px;">
        <button type="button" id="hscl-mt-cancel" class="button button-outline button-sm">Hủy</button>
        <button type="button" id="hscl-mt-save" class="hscl-btn-accent">Lưu</button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);
  modal.querySelector('#hscl-mt-cancel')?.addEventListener('click', () => modal.remove());
  modal.querySelector('#hscl-mt-save')?.addEventListener('click', () => {
    const name = modal.querySelector('#hscl-mt-name').value.trim();
    if (!name) { mgr.showToast('Vui lòng nhập tên mẫu thí nghiệm.', 'warning'); return; }
    t.code = modal.querySelector('#hscl-mt-code').value.trim();
    t.name = name;
    t.lab = modal.querySelector('#hscl-mt-lab').value.trim();
    t.sampleDate = modal.querySelector('#hscl-mt-sdate').value;
    t.resultDate = modal.querySelector('#hscl-mt-rdate').value;
    t.status = modal.querySelector('#hscl-mt-status').value;
    if (isNew) {
      if (!Array.isArray(mgr.data.tests)) mgr.data.tests = [];
      mgr.data.tests.unshift(t);
    }
    mgr.addAuditLog('Cập nhật thí nghiệm', t.name);
    mgr.saveLocal();
    modal.remove();
    mgr.render();
  });
}

export function bindTests(mgr, root) {
  root.querySelector('#hscl-test-add')?.addEventListener('click', () => openTestModal(mgr, null));
  root.querySelectorAll('.hscl-test-edit').forEach((btn) => {
    btn.addEventListener('click', () => {
      const t = mgr.data.tests?.find((x) => x.id === btn.getAttribute('data-test-id'));
      if (t) openTestModal(mgr, t);
    });
  });
  root.querySelectorAll('.hscl-test-del').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-test-id');
      if (!confirm('Xóa mẫu thí nghiệm này?')) return;
      mgr.data.tests = (mgr.data.tests || []).filter((x) => x.id !== id);
      mgr.saveLocal();
      mgr.render();
    });
  });
}

// ==================== 7. NCR / RFI ====================
export function renderNcr(mgr) {
  const list = Array.isArray(mgr.data.ncrs) ? mgr.data.ncrs : [];
  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Hồ sơ chất lượng &rsaquo; NCR / RFI</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">NCR / RFI</h1>
        <p class="hscl-page-subtitle">Theo dõi phiếu không phù hợp (NCR) và yêu cầu làm rõ thông tin (RFI) tại công trường.</p>
      </div>
      <button type="button" id="hscl-ncr-add" class="hscl-btn-accent"><i class="fa-solid fa-plus"></i> Tạo phiếu NCR / RFI</button>
    </div>
    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table">
        <thead>
          <tr><th style="width:75px;">Loại</th><th style="width:105px;">Mã số</th><th>Nội dung vấn đề</th><th>Khu vực</th><th>Nhà thầu</th><th style="width:105px;">Hạn xử lý</th><th style="width:120px;">Trạng thái</th><th style="width:86px; text-align:right;">Thao tác</th></tr>
        </thead>
        <tbody>
          ${list.length === 0 ? `<tr><td colspan="8" style="text-align:center; padding:28px; color:var(--text-muted);">Không có phiếu NCR / RFI nào.</td></tr>`
            : list.map((n) => `
              <tr>
                <td><span class="hscl-pill ${n.kind === 'RFI' ? 'info' : 'danger'}">${esc(n.kind || 'NCR')}</span></td>
                <td><strong>${esc(n.code || '—')}</strong></td>
                <td><strong>${esc(n.title)}</strong></td>
                <td>${esc(n.area || '—')}</td>
                <td>${esc(n.contractor || '—')}</td>
                <td>${fmtDate(n.dueDate)}</td>
                <td>${statusBadgeHtml(n.status || 'Đang mở')}</td>
                <td style="text-align:right; white-space:nowrap;">
                  <button type="button" class="button button-outline button-sm hscl-ncr-edit" data-ncr-id="${esc(n.id)}"><i class="fa-solid fa-pen"></i></button>
                  <button type="button" class="button button-outline button-sm hscl-ncr-del" data-ncr-id="${esc(n.id)}" style="color:var(--danger);"><i class="fa-solid fa-trash"></i></button>
                </td>
              </tr>
            `).join('')}
        </tbody>
      </table>
    </div>
  `;
}

function openNcrModal(mgr, item = null) {
  document.getElementById('hscl-ncr-modal')?.remove();
  const isNew = !item;
  const n = item || { id: `NCR-${Date.now()}`, kind: 'NCR', code: '', title: '', area: '', contractor: '', dueDate: '', status: 'Đang mở', solution: '' };
  const modal = document.createElement('div');
  modal.id = 'hscl-ncr-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9995';
  modal.innerHTML = `
    <div class="modal-container" style="max-width:560px; width:94vw; padding:20px;">
      <h3 style="margin:0 0 12px;">${isNew ? 'Tạo phiếu NCR / RFI' : 'Chi tiết phiếu NCR / RFI'}</h3>
      <div style="display:flex; flex-direction:column; gap:10px;">
        <div class="qaqc-form-grid-3">
          <div class="qaqc-field">
            <label>Loại phiếu</label>
            <select id="hscl-mn-kind"><option value="NCR" ${n.kind === 'NCR' ? 'selected' : ''}>NCR</option><option value="RFI" ${n.kind === 'RFI' ? 'selected' : ''}>RFI</option></select>
          </div>
          <div class="qaqc-field"><label>Mã số</label><input type="text" id="hscl-mn-code" value="${esc(n.code || '')}" placeholder="VD: NCR-001"></div>
          <div class="qaqc-field">
            <label>Trạng thái</label>
            <select id="hscl-mn-status">
              ${['Đang mở', 'Đang khắc phục', 'Chờ xác nhận', 'Đã đóng'].map((s) => `<option value="${s}" ${n.status === s ? 'selected' : ''}>${s}</option>`).join('')}
            </select>
          </div>
        </div>
        <div class="qaqc-field"><label>Nội dung / Tiêu đề *</label><input type="text" id="hscl-mn-title" value="${esc(n.title)}" placeholder="Mô tả vấn đề hoặc câu hỏi kỹ thuật..."></div>
        <div class="qaqc-form-grid-3">
          <div class="qaqc-field"><label>Khu vực</label><input type="text" id="hscl-mn-area" value="${esc(n.area || '')}"></div>
          <div class="qaqc-field"><label>Nhà thầu</label><input type="text" id="hscl-mn-ctr" value="${esc(n.contractor || '')}"></div>
          <div class="qaqc-field"><label>Hạn xử lý</label><input type="date" id="hscl-mn-due" value="${esc(n.dueDate || '')}"></div>
        </div>
        <div class="qaqc-field"><label>Biện pháp khắc phục / Trả lời</label><textarea id="hscl-mn-sol" rows="3">${esc(n.solution || '')}</textarea></div>
      </div>
      <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:16px;">
        <button type="button" id="hscl-mn-cancel" class="button button-outline button-sm">Hủy</button>
        <button type="button" id="hscl-mn-save" class="hscl-btn-accent">Lưu</button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);
  modal.querySelector('#hscl-mn-cancel')?.addEventListener('click', () => modal.remove());
  modal.querySelector('#hscl-mn-save')?.addEventListener('click', () => {
    const title = modal.querySelector('#hscl-mn-title').value.trim();
    if (!title) { mgr.showToast('Vui lòng nhập nội dung phiếu.', 'warning'); return; }
    n.kind = modal.querySelector('#hscl-mn-kind').value;
    n.code = modal.querySelector('#hscl-mn-code').value.trim();
    n.status = modal.querySelector('#hscl-mn-status').value;
    n.title = title;
    n.area = modal.querySelector('#hscl-mn-area').value.trim();
    n.contractor = modal.querySelector('#hscl-mn-ctr').value.trim();
    n.dueDate = modal.querySelector('#hscl-mn-due').value;
    n.solution = modal.querySelector('#hscl-mn-sol').value.trim();
    if (isNew) {
      if (!Array.isArray(mgr.data.ncrs)) mgr.data.ncrs = [];
      mgr.data.ncrs.unshift(n);
    }
    mgr.addAuditLog(`Lưu ${n.kind}`, n.title);
    mgr.saveLocal();
    modal.remove();
    mgr.render();
  });
}

export function bindNcr(mgr, root) {
  root.querySelector('#hscl-ncr-add')?.addEventListener('click', () => openNcrModal(mgr, null));
  root.querySelectorAll('.hscl-ncr-edit').forEach((btn) => {
    btn.addEventListener('click', () => {
      const n = mgr.data.ncrs?.find((x) => x.id === btn.getAttribute('data-ncr-id'));
      if (n) openNcrModal(mgr, n);
    });
  });
  root.querySelectorAll('.hscl-ncr-del').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-ncr-id');
      if (!confirm('Xóa phiếu NCR / RFI này?')) return;
      mgr.data.ncrs = (mgr.data.ncrs || []).filter((x) => x.id !== id);
      mgr.saveLocal();
      mgr.render();
    });
  });
}
