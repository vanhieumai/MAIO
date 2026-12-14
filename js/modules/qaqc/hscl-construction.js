/**
 * MAIO — Sổ HSCL Đợt 3: Quản lý Thi công, Thư viện & Lịch sử thay đổi
 * - Tiến độ (schedule - Gantt Chart + ràng buộc FS/SS/FF)
 * - Bản vẽ (drawings) & Danh mục bản vẽ (drawings-index)
 * - Ban chỉ huy (site-team)
 * - Nhật ký (daily-log)
 * - Căn cứ & tiêu chuẩn (standards) & Biểu mẫu (templates)
 * - Lịch sử thay đổi (audit-log)
 */

import { openAcceptanceModal } from './hscl-quality.js?v=1.0';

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

function addDays(iso, days) {
  if (!iso) return '';
  const d = new Date(`${iso}T00:00:00`);
  if (Number.isNaN(d.getTime())) return '';
  d.setDate(d.getDate() + Number(days || 0));
  return d.toISOString().slice(0, 10);
}

function diffDays(aIso, bIso) {
  const a = new Date(`${aIso}T00:00:00`);
  const b = new Date(`${bIso}T00:00:00`);
  if (Number.isNaN(a.getTime()) || Number.isNaN(b.getTime())) return 0;
  return Math.round((b - a) / 86400000);
}

function parseDepExpr(expr) {
  const m = String(expr || '').trim().toUpperCase().match(/^(\d+)\s*(FS|SS|FF)\s*([+-]\s*\d+)?$/);
  if (!m) return null;
  return {
    stt: Number(m[1]),
    type: m[2],
    lag: m[3] ? Number(m[3].replace(/\s+/g, '')) : 0,
  };
}

// ==================== 1. TIẾN ĐỘ (GANTT CHART) ====================
export function renderSchedule(mgr) {
  const tasks = Array.isArray(mgr.data.scheduleTasks) ? mgr.data.scheduleTasks : [];
  const acceptances = Array.isArray(mgr.data.acceptances) ? mgr.data.acceptances : [];

  // Map mỗi task theo STT tổng (1..N) để kiểm tra phụ thuộc
  const byStt = new Map();
  tasks.forEach((t, idx) => {
    const end = t.endDate || addDays(t.startDate, Math.max(0, Number(t.days || 1) - 1));
    byStt.set(idx + 1, { ...t, stt: idx + 1, endDate: end });
  });

  // Tính khoảng ngày Gantt
  let minDate = '';
  let maxDate = '';
  byStt.forEach((t) => {
    if (t.startDate && (!minDate || t.startDate < minDate)) minDate = t.startDate;
    if (t.endDate && (!maxDate || t.endDate > maxDate)) maxDate = t.endDate;
  });
  const todayIso = new Date().toISOString().slice(0, 10);
  if (!minDate) minDate = todayIso;
  if (!maxDate || maxDate < minDate) maxDate = addDays(minDate, 20);
  const totalSpanDays = Math.max(14, diffDays(minDate, maxDate) + 3);
  const pxPerDay = 16;
  const ganttWidth = totalSpanDays * pxPerDay;
  const todayOffset = diffDays(minDate, todayIso) * pxPerDay;

  // Nhóm theo khu vực
  const groups = new Map();
  tasks.forEach((t, idx) => {
    const area = t.area || 'Chung';
    if (!groups.has(area)) groups.set(area, []);
    groups.get(area).push({ ...byStt.get(idx + 1), rawIdx: idx });
  });

  // Header tuần trên thanh Gantt
  const weekTicks = [];
  for (let d = 0; d < totalSpanDays; d += 7) {
    const dt = addDays(minDate, d);
    const parts = dt.split('-');
    weekTicks.push({ left: d * pxPerDay, label: `${parts[2]}/${parts[1]}` });
  }

  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Quản lý thi công &rsaquo; Tiến độ</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Tiến độ thi công &amp; Nghiệm thu</h1>
        <p class="hscl-page-subtitle">Cột Phụ thuộc hỗ trợ: <code>STT + FS/SS/FF + (+/- ngày)</code>, VD: <code>1FS</code>, <code>2FS+1</code>, <code>3SS</code>.</p>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap;">
        <button type="button" id="hscl-sch-sync-acc" class="button button-outline button-sm" title="Nạp các biên bản nghiệm thu chưa có vào tiến độ">
          <i class="fa-solid fa-arrows-rotate"></i> Đồng bộ từ Nghiệm thu (${acceptances.length})
        </button>
        <button type="button" id="hscl-sch-add" class="hscl-btn-accent"><i class="fa-solid fa-plus"></i> Thêm công việc</button>
      </div>
    </div>

    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table hscl-gantt-table">
        <thead>
          <tr>
            <th style="width:48px; text-align:center;">STT</th>
            <th style="min-width:220px;">Công việc</th>
            <th style="width:105px;">Phụ thuộc</th>
            <th style="width:118px;">Bắt đầu</th>
            <th style="width:62px; text-align:center;">Số ngày</th>
            <th style="width:92px;">Kết thúc</th>
            <th style="min-width:${ganttWidth}px; padding:0; position:relative; height:36px;">
              <div style="position:relative; width:${ganttWidth}px; height:100%;">
                ${weekTicks.map((w) => `<span style="position:absolute; left:${w.left}px; top:9px; font-size:0.7rem; color:var(--text-muted); border-left:1px dashed var(--border-color); padding-left:4px;">${w.label}</span>`).join('')}
              </div>
            </th>
          </tr>
        </thead>
        <tbody>
          ${tasks.length === 0 ? `
            <tr><td colspan="7" style="text-align:center; padding:32px; color:var(--text-muted);">
              Chưa có công việc tiến độ nào. Bấm <strong>Đồng bộ từ Nghiệm thu</strong> hoặc <strong>+ Thêm công việc</strong>.
            </td></tr>
          ` : Array.from(groups.entries()).map(([areaName, items]) => {
            const signedCount = items.filter((it) => it.status === 'Đã ký').length;
            return `
              <tr class="hscl-group-row">
                <td colspan="6">
                  <i class="fa-solid fa-caret-down" style="margin-right:6px;"></i>
                  ${esc(areaName)}
                  <span style="font-weight:500; color:var(--text-muted); margin-left:8px;">${signedCount}/${items.length} đã ký</span>
                </td>
                <td style="padding:0;"></td>
              </tr>
              ${items.map((t, kvIdx) => {
                const dep = parseDepExpr(t.dep);
                let isViolation = false;
                let depDesc = '';
                if (dep && byStt.has(dep.stt)) {
                  const pred = byStt.get(dep.stt);
                  depDesc = `#${dep.stt} ${pred.name}`;
                  if (dep.type === 'FS' && t.startDate && pred.endDate) {
                    const reqStart = addDays(pred.endDate, 1 + dep.lag);
                    if (t.startDate < reqStart) isViolation = true;
                  } else if (dep.type === 'SS' && t.startDate && pred.startDate) {
                    const reqStart = addDays(pred.startDate, dep.lag);
                    if (t.startDate < reqStart) isViolation = true;
                  } else if (dep.type === 'FF' && t.endDate && pred.endDate) {
                    const reqEnd = addDays(pred.endDate, dep.lag);
                    if (t.endDate < reqEnd) isViolation = true;
                  }
                }
                const startOff = t.startDate ? Math.max(0, diffDays(minDate, t.startDate) * pxPerDay) : 0;
                const barW = Math.max(pxPerDay, Number(t.days || 1) * pxPerDay);
                const barClass = t.status === 'Đã ký' ? 'signed' : t.status === 'Đã trình' ? 'submitted' : t.status === 'Không đạt' ? 'failed' : 'draft';
                return `
                  <tr>
                    <td style="text-align:center;">
                      <div style="font-weight:800;">${t.stt}</div>
                      <div style="font-size:0.68rem; color:var(--text-muted);">${kvIdx + 1}</div>
                    </td>
                    <td>
                      <div style="display:flex; justify-content:space-between; align-items:flex-start; gap:6px;">
                        <div>
                          <div class="hscl-sch-open-acc" data-acc-id="${esc(t.acceptanceId || '')}" data-task-idx="${t.rawIdx}" style="font-weight:700; cursor:pointer; color:var(--text-main);">${esc(t.name)}</div>
                          <div style="font-size:0.72rem; color:var(--text-muted);">${esc(t.workType || '')}</div>
                        </div>
                        <button type="button" class="button button-outline button-sm hscl-sch-del" data-task-idx="${t.rawIdx}" style="padding:2px 6px; font-size:0.68rem; color:var(--danger);" title="Xóa">&times;</button>
                      </div>
                    </td>
                    <td>
                      <input type="text" class="hscl-sch-inp ${isViolation ? 'dep-violation' : ''}" data-task-idx="${t.rawIdx}" data-field="dep" value="${esc(t.dep || '')}" placeholder="VD: 1FS" style="width:88px;">
                      ${depDesc ? `<div style="font-size:0.68rem; color:var(--text-muted); max-width:96px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;" title="${esc(depDesc)}">&hookrightarrow; ${esc(depDesc)}</div>` : ''}
                    </td>
                    <td><input type="date" class="hscl-sch-inp" data-task-idx="${t.rawIdx}" data-field="startDate" value="${esc(t.startDate || '')}" style="width:112px;"></td>
                    <td style="text-align:center;"><input type="number" class="hscl-sch-inp" data-task-idx="${t.rawIdx}" data-field="days" value="${Number(t.days || 1)}" min="1" style="width:52px; text-align:center;"></td>
                    <td>${fmtDate(t.endDate)}</td>
                    <td style="padding:0; position:relative; height:42px;">
                      <div style="position:relative; width:${ganttWidth}px; height:100%;">
                        ${todayOffset >= 0 && todayOffset <= ganttWidth ? `<div style="position:absolute; left:${todayOffset}px; top:0; bottom:0; width:1.5px; background:rgba(239,68,68,0.65); z-index:1;"></div>` : ''}
                        <div class="hscl-gantt-bar ${barClass} ${isViolation ? 'dep-violation' : ''}" style="left:${startOff}px; width:${barW}px;" title="${esc(t.name)} (${fmtDate(t.startDate)} → ${fmtDate(t.endDate)})"></div>
                        <div class="hscl-gantt-diamond" style="left:${startOff + barW - 4}px;" title="Mốc nghiệm thu"></div>
                      </div>
                    </td>
                  </tr>
                `;
              }).join('')}
            `;
          }).join('')}
        </tbody>
      </table>
    </div>
    <div style="margin-top:8px; font-size:0.75rem; color:var(--text-muted);">
      Thanh màu: xám = Dự thảo, xanh dương = Đã trình, xanh lá = Đã ký, đỏ = Không đạt. Hình thoi = ngày nghiệm thu. Đường dọc đỏ = hôm nay. Viền đỏ = vi phạm ràng buộc phụ thuộc.
    </div>
  `;
}

export function bindSchedule(mgr, root) {
  root.querySelector('#hscl-sch-sync-acc')?.addEventListener('click', () => {
    if (!Array.isArray(mgr.data.scheduleTasks)) mgr.data.scheduleTasks = [];
    const existingAccIds = new Set(mgr.data.scheduleTasks.map((t) => t.acceptanceId).filter(Boolean));
    let added = 0;
    (mgr.data.acceptances || []).forEach((a) => {
      if (!existingAccIds.has(a.id)) {
        mgr.data.scheduleTasks.push({
          id: `SCH-${Date.now()}-${added}`,
          acceptanceId: a.id,
          name: a.name,
          area: a.area || 'Chung',
          workType: a.workType || '',
          dep: '',
          startDate: a.startDate || new Date().toISOString().slice(0, 10),
          days: Number(a.days || 1),
          status: a.status || 'Dự thảo',
        });
        added++;
      }
    });
    mgr.saveLocal();
    mgr.render();
    mgr.showToast(`Đã đồng bộ ${added} biên bản nghiệm thu sang bảng Tiến độ.`, 'success');
  });

  root.querySelector('#hscl-sch-add')?.addEventListener('click', () => {
    const name = prompt('Tên công việc tiến độ:');
    if (!name || !name.trim()) return;
    const area = prompt('Khu vực / Hạng mục:', mgr.data.areas?.[0]?.name || 'Chung');
    if (!Array.isArray(mgr.data.scheduleTasks)) mgr.data.scheduleTasks = [];
    mgr.data.scheduleTasks.push({
      id: `SCH-${Date.now()}`,
      acceptanceId: '',
      name: name.trim(),
      area: (area || 'Chung').trim(),
      workType: '',
      dep: '',
      startDate: new Date().toISOString().slice(0, 10),
      days: 1,
      status: 'Dự thảo',
    });
    mgr.addAuditLog('Thêm công việc tiến độ', name.trim());
    mgr.saveLocal();
    mgr.render();
  });

  root.querySelectorAll('.hscl-sch-inp').forEach((inp) => {
    inp.addEventListener('change', () => {
      const idx = Number(inp.getAttribute('data-task-idx'));
      const field = inp.getAttribute('data-field');
      const task = mgr.data.scheduleTasks?.[idx];
      if (!task || !field) return;
      task[field] = field === 'days' ? Math.max(1, Number(inp.value || 1)) : inp.value.trim();
      if (task.acceptanceId) {
        const acc = mgr.data.acceptances?.find((a) => a.id === task.acceptanceId);
        if (acc && (field === 'startDate' || field === 'days')) acc[field] = task[field];
      }
      mgr.saveLocal();
      mgr.render();
    });
  });

  root.querySelectorAll('.hscl-sch-del').forEach((btn) => {
    btn.addEventListener('click', () => {
      const idx = Number(btn.getAttribute('data-task-idx'));
      if (!Number.isNaN(idx) && confirm('Xóa công việc này khỏi tiến độ?')) {
        mgr.data.scheduleTasks.splice(idx, 1);
        mgr.saveLocal();
        mgr.render();
      }
    });
  });

  root.querySelectorAll('.hscl-sch-open-acc').forEach((el) => {
    el.addEventListener('click', () => {
      const accId = el.getAttribute('data-acc-id');
      if (!accId) return;
      const acc = mgr.data.acceptances?.find((a) => a.id === accId);
      if (acc) openAcceptanceModal(mgr, acc);
    });
  });
}

// ==================== 2. BẢN VẼ & DANH MỤC BẢN VẼ ====================
export function renderDrawings(mgr, isIndex = false) {
  const list = Array.isArray(mgr.data.drawings) ? mgr.data.drawings : [];
  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Quản lý thi công &rsaquo; ${isIndex ? 'Danh mục bản vẽ' : 'Bản vẽ'}</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">${isIndex ? 'Danh mục bản vẽ' : 'Bản vẽ thi công &amp; Hoàn công'}</h1>
        <p class="hscl-page-subtitle">Theo dõi phiên bản (Rev), tình trạng phê duyệt bản vẽ thi công và bản vẽ hoàn công.</p>
      </div>
      <div style="display:flex; gap:8px;">
        ${isIndex ? `<button type="button" id="hscl-drw-export" class="hscl-btn-accent"><i class="fa-solid fa-file-word"></i> Xuất danh mục (Word)</button>`
          : `<button type="button" id="hscl-drw-add" class="hscl-btn-accent"><i class="fa-solid fa-plus"></i> Thêm bản vẽ</button>`}
      </div>
    </div>
    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table">
        <thead>
          <tr><th style="width:46px;">STT</th><th style="width:120px;">Ký hiệu BV</th><th>Tên bản vẽ</th><th style="width:120px;">Bộ môn</th><th style="width:65px; text-align:center;">Rev</th><th style="width:100px;">Ngày PH</th><th style="width:120px;">Trạng thái</th>${isIndex ? '' : '<th style="width:86px; text-align:right;">Thao tác</th>'}</tr>
        </thead>
        <tbody>
          ${list.length === 0 ? `<tr><td colspan="${isIndex ? 7 : 8}" style="text-align:center; padding:28px; color:var(--text-muted);">Chưa có bản vẽ nào.</td></tr>`
            : list.map((d, i) => `
              <tr>
                <td>${i + 1}</td>
                <td><strong>${esc(d.code)}</strong></td>
                <td>
                  <div style="font-weight:700;">${esc(d.name)}</div>
                  ${d.link ? `<a href="${esc(d.link)}" target="_blank" style="font-size:0.74rem; color:var(--hscl-accent-text);">Mở file bản vẽ</a>` : ''}
                </td>
                <td>${esc(d.discipline || 'Kiến trúc')}</td>
                <td style="text-align:center;">${esc(d.rev || '00')}</td>
                <td>${fmtDate(d.issueDate)}</td>
                <td><span class="hscl-pill ${d.status === 'Đã duyệt' || d.status === 'Hoàn công' ? 'success' : 'info'}">${esc(d.status || 'Đang trình')}</span></td>
                ${isIndex ? '' : `
                  <td style="text-align:right; white-space:nowrap;">
                    <button type="button" class="button button-outline button-sm hscl-drw-edit" data-drw-id="${esc(d.id)}"><i class="fa-solid fa-pen"></i></button>
                    <button type="button" class="button button-outline button-sm hscl-drw-del" data-drw-id="${esc(d.id)}" style="color:var(--danger);"><i class="fa-solid fa-trash"></i></button>
                  </td>
                `}
              </tr>
            `).join('')}
        </tbody>
      </table>
    </div>
  `;
}

function openDrawingModal(mgr, item = null) {
  document.getElementById('hscl-drw-modal')?.remove();
  const isNew = !item;
  const d = item || { id: `DRW-${Date.now()}`, code: '', name: '', discipline: 'Nội thất', rev: '00', issueDate: new Date().toISOString().slice(0, 10), status: 'Đang trình', link: '' };
  const modal = document.createElement('div');
  modal.id = 'hscl-drw-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9995';
  modal.innerHTML = `
    <div class="modal-container" style="max-width:540px; width:94vw; padding:20px;">
      <h3 style="margin:0 0 12px;">${isNew ? 'Thêm bản vẽ' : 'Cập nhật bản vẽ'}</h3>
      <div style="display:flex; flex-direction:column; gap:10px;">
        <div class="qaqc-form-grid-3">
          <div class="qaqc-field"><label>Ký hiệu bản vẽ *</label><input type="text" id="hscl-md-code" value="${esc(d.code)}" placeholder="VD: NT-101"></div>
          <div class="qaqc-field"><label>Bộ môn</label><input type="text" id="hscl-md-disc" value="${esc(d.discipline || '')}"></div>
          <div class="qaqc-field"><label>Rev</label><input type="text" id="hscl-md-rev" value="${esc(d.rev || '00')}"></div>
        </div>
        <div class="qaqc-field"><label>Tên bản vẽ *</label><input type="text" id="hscl-md-name" value="${esc(d.name)}"></div>
        <div class="qaqc-form-grid-2">
          <div class="qaqc-field"><label>Ngày phát hành</label><input type="date" id="hscl-md-date" value="${esc(d.issueDate || '')}"></div>
          <div class="qaqc-field">
            <label>Trạng thái</label>
            <select id="hscl-md-status">
              ${['Đang trình', 'Đã duyệt', 'Hoàn công'].map((s) => `<option value="${s}" ${d.status === s ? 'selected' : ''}>${s}</option>`).join('')}
            </select>
          </div>
        </div>
        <div class="qaqc-field"><label>Link Drive / File bản vẽ</label><input type="text" id="hscl-md-link" value="${esc(d.link || '')}" placeholder="https://..."></div>
      </div>
      <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:16px;">
        <button type="button" id="hscl-md-cancel" class="button button-outline button-sm">Hủy</button>
        <button type="button" id="hscl-md-save" class="hscl-btn-accent">Lưu</button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);
  modal.querySelector('#hscl-md-cancel')?.addEventListener('click', () => modal.remove());
  modal.querySelector('#hscl-md-save')?.addEventListener('click', () => {
    const code = modal.querySelector('#hscl-md-code').value.trim();
    const name = modal.querySelector('#hscl-md-name').value.trim();
    if (!code || !name) { mgr.showToast('Vui lòng nhập ký hiệu và tên bản vẽ.', 'warning'); return; }
    d.code = code;
    d.name = name;
    d.discipline = modal.querySelector('#hscl-md-disc').value.trim();
    d.rev = modal.querySelector('#hscl-md-rev').value.trim();
    d.issueDate = modal.querySelector('#hscl-md-date').value;
    d.status = modal.querySelector('#hscl-md-status').value;
    d.link = modal.querySelector('#hscl-md-link').value.trim();
    if (isNew) {
      if (!Array.isArray(mgr.data.drawings)) mgr.data.drawings = [];
      mgr.data.drawings.push(d);
    }
    mgr.addAuditLog('Cập nhật bản vẽ', `${d.code} - ${d.name}`);
    mgr.saveLocal();
    modal.remove();
    mgr.render();
  });
}

export function bindDrawings(mgr, root) {
  root.querySelector('#hscl-drw-add')?.addEventListener('click', () => openDrawingModal(mgr, null));
  root.querySelectorAll('.hscl-drw-edit').forEach((btn) => {
    btn.addEventListener('click', () => {
      const d = mgr.data.drawings?.find((x) => x.id === btn.getAttribute('data-drw-id'));
      if (d) openDrawingModal(mgr, d);
    });
  });
  root.querySelectorAll('.hscl-drw-del').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-drw-id');
      if (!confirm('Xóa bản vẽ này?')) return;
      mgr.data.drawings = (mgr.data.drawings || []).filter((x) => x.id !== id);
      mgr.saveLocal();
      mgr.render();
    });
  });
  root.querySelector('#hscl-drw-export')?.addEventListener('click', () => {
    const list = mgr.data.drawings || [];
    const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><style>body{font-family:"Times New Roman",serif;font-size:13px;}table{width:100%;border-collapse:collapse;}th,td{border:1px solid #111;padding:5px 7px;font-size:12px;}</style></head><body>
      <h3 style="text-align:center;">DANH MỤC BẢN VẼ THI CÔNG / HOÀN CÔNG</h3>
      <table><thead><tr><th>STT</th><th>Ký hiệu</th><th>Tên bản vẽ</th><th>Bộ môn</th><th>Rev</th><th>Ngày PH</th><th>Trạng thái</th></tr></thead>
      <tbody>${list.map((d, i) => `<tr><td style="text-align:center;">${i + 1}</td><td>${esc(d.code)}</td><td>${esc(d.name)}</td><td>${esc(d.discipline)}</td><td style="text-align:center;">${esc(d.rev)}</td><td>${fmtDate(d.issueDate)}</td><td>${esc(d.status)}</td></tr>`).join('')}</tbody></table>
    </body></html>`;
    const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `Danh_muc_ban_ve_${new Date().toISOString().slice(0, 10)}.doc`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1500);
  });
}

// ==================== 3. BAN CHỈ HUY ====================
export function renderSiteTeam(mgr) {
  const list = Array.isArray(mgr.data.staff) ? mgr.data.staff : [];
  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Quản lý thi công &rsaquo; Ban chỉ huy</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Ban chỉ huy công trường</h1>
        <p class="hscl-page-subtitle">Danh sách nhân sự Ban chỉ huy, QA/QC, chứng chỉ hành nghề phục vụ hồ sơ pháp lý đầu vào.</p>
      </div>
      <button type="button" id="hscl-staff-add" class="hscl-btn-accent"><i class="fa-solid fa-user-plus"></i> Thêm nhân sự</button>
    </div>
    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table">
        <thead>
          <tr><th style="width:46px;">STT</th><th>Họ và tên</th><th>Chức danh công trường</th><th>Liên hệ (SĐT / Email)</th><th>Chứng chỉ hành nghề</th><th style="width:110px;">Trạng thái</th><th style="width:86px; text-align:right;">Thao tác</th></tr>
        </thead>
        <tbody>
          ${list.length === 0 ? `<tr><td colspan="7" style="text-align:center; padding:28px; color:var(--text-muted);">Chưa có nhân sự Ban chỉ huy nào.</td></tr>`
            : list.map((s, i) => `
              <tr>
                <td>${i + 1}</td>
                <td><strong>${esc(s.name)}</strong></td>
                <td>${esc(s.role || '—')}</td>
                <td>${esc(s.contact || '—')}</td>
                <td>${esc(s.cert || '—')}</td>
                <td><span class="hscl-pill ${s.status === 'Đã rút' ? '' : 'success'}">${esc(s.status || 'Đang công tác')}</span></td>
                <td style="text-align:right; white-space:nowrap;">
                  <button type="button" class="button button-outline button-sm hscl-staff-edit" data-staff-id="${esc(s.id)}"><i class="fa-solid fa-pen"></i></button>
                  <button type="button" class="button button-outline button-sm hscl-staff-del" data-staff-id="${esc(s.id)}" style="color:var(--danger);"><i class="fa-solid fa-trash"></i></button>
                </td>
              </tr>
            `).join('')}
        </tbody>
      </table>
    </div>
  `;
}

export function bindSiteTeam(mgr, root) {
  const openModal = (item = null) => {
    document.getElementById('hscl-staff-modal')?.remove();
    const isNew = !item;
    const s = item || { id: `STF-${Date.now()}`, name: '', role: '', contact: '', cert: '', status: 'Đang công tác' };
    const modal = document.createElement('div');
    modal.id = 'hscl-staff-modal';
    modal.className = 'modal-overlay';
    modal.style.zIndex = '9995';
    modal.innerHTML = `
      <div class="modal-container" style="max-width:500px; width:94vw; padding:20px;">
        <h3 style="margin:0 0 12px;">${isNew ? 'Thêm nhân sự Ban chỉ huy' : 'Cập nhật nhân sự'}</h3>
        <div style="display:flex; flex-direction:column; gap:10px;">
          <div class="qaqc-field"><label>Họ và tên *</label><input type="text" id="hscl-msf-name" value="${esc(s.name)}"></div>
          <div class="qaqc-field"><label>Chức danh</label><input type="text" id="hscl-msf-role" value="${esc(s.role)}" placeholder="VD: Chỉ huy trưởng / Kỹ sư QA-QC"></div>
          <div class="qaqc-field"><label>SĐT / Email</label><input type="text" id="hscl-msf-contact" value="${esc(s.contact)}"></div>
          <div class="qaqc-field"><label>Chứng chỉ hành nghề</label><input type="text" id="hscl-msf-cert" value="${esc(s.cert)}"></div>
          <div class="qaqc-field">
            <label>Trạng thái</label>
            <select id="hscl-msf-status"><option value="Đang công tác" ${s.status !== 'Đã rút' ? 'selected' : ''}>Đang công tác</option><option value="Đã rút" ${s.status === 'Đã rút' ? 'selected' : ''}>Đã rút</option></select>
          </div>
        </div>
        <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:16px;">
          <button type="button" id="hscl-msf-cancel" class="button button-outline button-sm">Hủy</button>
          <button type="button" id="hscl-msf-save" class="hscl-btn-accent">Lưu</button>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    modal.querySelector('#hscl-msf-cancel')?.addEventListener('click', () => modal.remove());
    modal.querySelector('#hscl-msf-save')?.addEventListener('click', () => {
      const name = modal.querySelector('#hscl-msf-name').value.trim();
      if (!name) { mgr.showToast('Vui lòng nhập họ tên.', 'warning'); return; }
      s.name = name;
      s.role = modal.querySelector('#hscl-msf-role').value.trim();
      s.contact = modal.querySelector('#hscl-msf-contact').value.trim();
      s.cert = modal.querySelector('#hscl-msf-cert').value.trim();
      s.status = modal.querySelector('#hscl-msf-status').value;
      if (isNew) {
        if (!Array.isArray(mgr.data.staff)) mgr.data.staff = [];
        mgr.data.staff.push(s);
      }
      mgr.addAuditLog('Cập nhật nhân sự BCH', s.name);
      mgr.saveLocal();
      modal.remove();
      mgr.render();
    });
  };
  root.querySelector('#hscl-staff-add')?.addEventListener('click', () => openModal(null));
  root.querySelectorAll('.hscl-staff-edit').forEach((btn) => {
    btn.addEventListener('click', () => {
      const s = mgr.data.staff?.find((x) => x.id === btn.getAttribute('data-staff-id'));
      if (s) openModal(s);
    });
  });
  root.querySelectorAll('.hscl-staff-del').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-staff-id');
      if (!confirm('Xóa nhân sự này?')) return;
      mgr.data.staff = (mgr.data.staff || []).filter((x) => x.id !== id);
      mgr.saveLocal();
      mgr.render();
    });
  });
}

// ==================== 4. NHẬT KÝ THI CÔNG ====================
export function renderDailyLog(mgr) {
  const list = Array.isArray(mgr.data.dailyLogs) ? mgr.data.dailyLogs : [];
  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Quản lý thi công &rsaquo; Nhật ký</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Nhật ký thi công</h1>
        <p class="hscl-page-subtitle">Ghi nhận thời tiết, nhân lực, công việc thực hiện hàng ngày và xuất sổ nhật ký.</p>
      </div>
      <div style="display:flex; gap:8px;">
        <button type="button" id="hscl-log-export" class="button button-outline button-sm"><i class="fa-solid fa-file-word"></i> Xuất Nhật ký (Word)</button>
        <button type="button" id="hscl-log-add" class="hscl-btn-accent"><i class="fa-solid fa-plus"></i> Ghi nhật ký</button>
      </div>
    </div>
    <div style="display:flex; flex-direction:column; gap:10px;">
      ${list.length === 0 ? `<div class="hscl-settings-card" style="text-align:center; padding:32px; color:var(--text-muted);">Chưa có trang nhật ký nào. Bấm <strong>+ Ghi nhật ký</strong> để bắt đầu.</div>`
        : list.map((l) => `
          <div class="hscl-settings-card">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; margin-bottom:8px;">
              <div>
                <strong style="font-size:0.96rem;">Ngày ${fmtDate(l.date)}</strong>
                <span class="hscl-pill info" style="margin-left:8px;">Thời tiết: ${esc(l.weather || 'Nắng')}</span>
                <span class="hscl-pill success" style="margin-left:4px;">Quân số: ${Number(l.workers || 0)} người</span>
              </div>
              <div style="display:flex; gap:6px;">
                <button type="button" class="button button-outline button-sm hscl-log-edit" data-log-id="${esc(l.id)}"><i class="fa-solid fa-pen"></i></button>
                <button type="button" class="button button-outline button-sm hscl-log-del" data-log-id="${esc(l.id)}" style="color:var(--danger);"><i class="fa-solid fa-trash"></i></button>
              </div>
            </div>
            <div style="font-size:0.84rem; white-space:pre-line;">${esc(l.workSummary)}</div>
            ${l.issues ? `<div style="margin-top:6px; font-size:0.8rem; color:var(--danger);"><strong>Vấn đề / Kiến nghị:</strong> ${esc(l.issues)}</div>` : ''}
            <div style="margin-top:6px; font-size:0.74rem; color:var(--text-muted);">Người ghi: ${esc(l.author || '—')}</div>
          </div>
        `).join('')}
    </div>
  `;
}

export function bindDailyLog(mgr, root) {
  const openModal = (item = null) => {
    document.getElementById('hscl-log-modal')?.remove();
    const isNew = !item;
    const l = item || { id: `LOG-${Date.now()}`, date: new Date().toISOString().slice(0, 10), weather: 'Nắng ráo', workers: 15, workSummary: '', issues: '', author: '' };
    const modal = document.createElement('div');
    modal.id = 'hscl-log-modal';
    modal.className = 'modal-overlay';
    modal.style.zIndex = '9995';
    modal.innerHTML = `
      <div class="modal-container" style="max-width:560px; width:94vw; padding:20px;">
        <h3 style="margin:0 0 12px;">${isNew ? 'Ghi nhật ký thi công' : 'Sửa nhật ký thi công'}</h3>
        <div style="display:flex; flex-direction:column; gap:10px;">
          <div class="qaqc-form-grid-3">
            <div class="qaqc-field"><label>Ngày</label><input type="date" id="hscl-ml-date" value="${esc(l.date)}"></div>
            <div class="qaqc-field"><label>Thời tiết</label><input type="text" id="hscl-ml-weather" value="${esc(l.weather)}"></div>
            <div class="qaqc-field"><label>Quân số</label><input type="number" id="hscl-ml-workers" value="${Number(l.workers || 0)}" min="0"></div>
          </div>
          <div class="qaqc-field"><label>Nội dung công việc thi công trong ngày *</label><textarea id="hscl-ml-work" rows="4">${esc(l.workSummary)}</textarea></div>
          <div class="qaqc-field"><label>Vấn đề phát sinh / Kiến nghị</label><textarea id="hscl-ml-issues" rows="2">${esc(l.issues || '')}</textarea></div>
          <div class="qaqc-field"><label>Người ghi nhật ký</label><input type="text" id="hscl-ml-author" value="${esc(l.author || '')}"></div>
        </div>
        <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:16px;">
          <button type="button" id="hscl-ml-cancel" class="button button-outline button-sm">Hủy</button>
          <button type="button" id="hscl-ml-save" class="hscl-btn-accent">Lưu nhật ký</button>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    modal.querySelector('#hscl-ml-cancel')?.addEventListener('click', () => modal.remove());
    modal.querySelector('#hscl-ml-save')?.addEventListener('click', () => {
      const work = modal.querySelector('#hscl-ml-work').value.trim();
      if (!work) { mgr.showToast('Vui lòng nhập nội dung công việc.', 'warning'); return; }
      l.date = modal.querySelector('#hscl-ml-date').value;
      l.weather = modal.querySelector('#hscl-ml-weather').value.trim();
      l.workers = Number(modal.querySelector('#hscl-ml-workers').value || 0);
      l.workSummary = work;
      l.issues = modal.querySelector('#hscl-ml-issues').value.trim();
      l.author = modal.querySelector('#hscl-ml-author').value.trim();
      if (isNew) {
        if (!Array.isArray(mgr.data.dailyLogs)) mgr.data.dailyLogs = [];
        mgr.data.dailyLogs.unshift(l);
      }
      mgr.addAuditLog('Ghi nhật ký thi công', fmtDate(l.date));
      mgr.saveLocal();
      modal.remove();
      mgr.render();
    });
  };

  root.querySelector('#hscl-log-add')?.addEventListener('click', () => openModal(null));
  root.querySelectorAll('.hscl-log-edit').forEach((btn) => {
    btn.addEventListener('click', () => {
      const l = mgr.data.dailyLogs?.find((x) => x.id === btn.getAttribute('data-log-id'));
      if (l) openModal(l);
    });
  });
  root.querySelectorAll('.hscl-log-del').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-log-id');
      if (!confirm('Xóa bản ghi nhật ký này?')) return;
      mgr.data.dailyLogs = (mgr.data.dailyLogs || []).filter((x) => x.id !== id);
      mgr.saveLocal();
      mgr.render();
    });
  });
  root.querySelector('#hscl-log-export')?.addEventListener('click', () => {
    const list = mgr.data.dailyLogs || [];
    const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><style>body{font-family:"Times New Roman",serif;font-size:13px;}table{width:100%;border-collapse:collapse;}th,td{border:1px solid #111;padding:6px 8px;font-size:12px;}</style></head><body>
      <h3 style="text-align:center;">NHẬT KÝ THI CÔNG CÔNG TRÌNH</h3>
      <table><thead><tr><th>Ngày</th><th>Thời tiết</th><th>Quân số</th><th>Nội dung thi công</th><th>Kiến nghị</th></tr></thead>
      <tbody>${list.map((l) => `<tr><td>${fmtDate(l.date)}</td><td>${esc(l.weather)}</td><td style="text-align:center;">${l.workers}</td><td>${esc(l.workSummary)}</td><td>${esc(l.issues)}</td></tr>`).join('')}</tbody></table>
    </body></html>`;
    const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `Nhat_ky_thi_cong_${new Date().toISOString().slice(0, 10)}.doc`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1500);
  });
}

// ==================== 5. CĂN CỨ & TIÊU CHUẨN / BIỂU MẪU / LỊCH SỬ ====================
const SAMPLE_STANDARDS = [
  { code: 'TCVN 4055:2012', name: 'Tổ chức thi công', field: 'Chung' },
  { code: 'TCVN 9377-1:2012', name: 'Công tác hoàn thiện trong xây dựng - Thi công và nghiệm thu - Phần 1: Công tác lát và láng', field: 'Hoàn thiện' },
  { code: 'TCVN 9377-2:2012', name: 'Công tác hoàn thiện trong xây dựng - Phần 2: Công tác trát', field: 'Hoàn thiện' },
  { code: 'TCVN 9377-3:2012', name: 'Công tác hoàn thiện trong xây dựng - Phần 3: Công tác ốp', field: 'Hoàn thiện' },
  { code: 'TCVN 9404:2012', name: 'Sơn xây dựng - Phân loại & Yêu cầu kỹ thuật', field: 'Sơn bả' },
  { code: 'TCVN 7455:2013', name: 'Kính xây dựng - Kính tôi nhiệt an toàn', field: 'Vách kính' },
];

export function renderStandards(mgr) {
  const list = Array.isArray(mgr.data.standards) ? mgr.data.standards : [];
  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Thư viện &rsaquo; Căn cứ &amp; tiêu chuẩn</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Căn cứ &amp; tiêu chuẩn áp dụng</h1>
        <p class="hscl-page-subtitle">Danh mục TCVN, QCVN làm căn cứ pháp lý và kỹ thuật cho biên bản nghiệm thu.</p>
      </div>
      <div style="display:flex; gap:8px;">
        <button type="button" id="hscl-std-seed" class="button button-outline button-sm"><i class="fa-solid fa-wand-magic-sparkles"></i> Nạp TCVN mẫu</button>
        <button type="button" id="hscl-std-add" class="hscl-btn-accent"><i class="fa-solid fa-plus"></i> Thêm tiêu chuẩn</button>
      </div>
    </div>
    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table">
        <thead><tr><th style="width:140px;">Mã tiêu chuẩn</th><th>Tên tiêu chuẩn / Quy chuẩn</th><th style="width:130px;">Lĩnh vực</th><th style="width:60px; text-align:right;">Xóa</th></tr></thead>
        <tbody>
          ${list.length === 0 ? `<tr><td colspan="4" style="text-align:center; padding:28px; color:var(--text-muted);">Chưa có tiêu chuẩn nào. Bấm <strong>Nạp TCVN mẫu</strong> hoặc <strong>+ Thêm tiêu chuẩn</strong>.</td></tr>`
            : list.map((s) => `
              <tr>
                <td><strong>${esc(s.code)}</strong></td>
                <td>${esc(s.name)}</td>
                <td><span class="hscl-pill info">${esc(s.field || 'Chung')}</span></td>
                <td style="text-align:right;"><button type="button" class="button button-outline button-sm hscl-std-del" data-std-id="${esc(s.id)}" style="color:var(--danger);"><i class="fa-solid fa-trash"></i></button></td>
              </tr>
            `).join('')}
        </tbody>
      </table>
    </div>
  `;
}

export function bindStandards(mgr, root) {
  root.querySelector('#hscl-std-seed')?.addEventListener('click', () => {
    if (!Array.isArray(mgr.data.standards)) mgr.data.standards = [];
    const seen = new Set(mgr.data.standards.map((x) => x.code));
    SAMPLE_STANDARDS.forEach((s, i) => {
      if (!seen.has(s.code)) mgr.data.standards.push({ id: `STD-${Date.now()}-${i}`, ...s });
    });
    mgr.saveLocal();
    mgr.render();
  });
  root.querySelector('#hscl-std-add')?.addEventListener('click', () => {
    const code = prompt('Mã tiêu chuẩn (VD: TCVN 4453:1995):');
    if (!code || !code.trim()) return;
    const name = prompt('Tên tiêu chuẩn:') || '';
    const field = prompt('Lĩnh vực:', 'Thi công') || 'Chung';
    if (!Array.isArray(mgr.data.standards)) mgr.data.standards = [];
    mgr.data.standards.unshift({ id: `STD-${Date.now()}`, code: code.trim(), name: name.trim(), field: field.trim() });
    mgr.saveLocal();
    mgr.render();
  });
  root.querySelectorAll('.hscl-std-del').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-std-id');
      mgr.data.standards = (mgr.data.standards || []).filter((x) => x.id !== id);
      mgr.saveLocal();
      mgr.render();
    });
  });
}

export function renderTemplates(mgr) {
  const list = Array.isArray(mgr.data.templates) ? mgr.data.templates : [];
  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Thư viện &rsaquo; Biểu mẫu</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Biểu mẫu hồ sơ chất lượng</h1>
        <p class="hscl-page-subtitle">Quản lý danh mục biểu mẫu chuẩn (Yêu cầu nghiệm thu, Biên bản nghiệm thu, Phiếu kiểm tra...).</p>
      </div>
      <button type="button" id="hscl-tpl-add" class="hscl-btn-accent"><i class="fa-solid fa-plus"></i> Thêm biểu mẫu</button>
    </div>
    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table">
        <thead><tr><th style="width:120px;">Mã BM</th><th>Tên biểu mẫu</th><th>Ghi chú / Link mẫu</th><th style="width:60px; text-align:right;">Xóa</th></tr></thead>
        <tbody>
          ${list.length === 0 ? `<tr><td colspan="4" style="text-align:center; padding:28px; color:var(--text-muted);">Chưa có biểu mẫu nào.</td></tr>`
            : list.map((t) => `
              <tr>
                <td><strong>${esc(t.code)}</strong></td>
                <td><strong>${esc(t.name)}</strong></td>
                <td>${esc(t.note || '—')}</td>
                <td style="text-align:right;"><button type="button" class="button button-outline button-sm hscl-tpl-del" data-tpl-id="${esc(t.id)}" style="color:var(--danger);"><i class="fa-solid fa-trash"></i></button></td>
              </tr>
            `).join('')}
        </tbody>
      </table>
    </div>
  `;
}

export function bindTemplates(mgr, root) {
  root.querySelector('#hscl-tpl-add')?.addEventListener('click', () => {
    const code = prompt('Mã biểu mẫu (VD: BM-01):');
    if (!code || !code.trim()) return;
    const name = prompt('Tên biểu mẫu:') || '';
    const note = prompt('Ghi chú / Đường dẫn file mẫu:') || '';
    if (!Array.isArray(mgr.data.templates)) mgr.data.templates = [];
    mgr.data.templates.unshift({ id: `TPL-${Date.now()}`, code: code.trim(), name: name.trim(), note: note.trim() });
    mgr.saveLocal();
    mgr.render();
  });
  root.querySelectorAll('.hscl-tpl-del').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-tpl-id');
      mgr.data.templates = (mgr.data.templates || []).filter((x) => x.id !== id);
      mgr.saveLocal();
      mgr.render();
    });
  });
}

export function renderAuditLog(mgr) {
  const logs = Array.isArray(mgr.data.auditLogs) ? mgr.data.auditLogs : [];
  return `
    <div class="hscl-breadcrumb">Sổ HSCL &rsaquo; Hệ thống &rsaquo; Lịch sử thay đổi</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Lịch sử thay đổi</h1>
        <p class="hscl-page-subtitle">Ghi nhận các thao tác cập nhật dữ liệu trong Sổ HSCL (${logs.length} sự kiện gần nhất).</p>
      </div>
      ${logs.length ? `<button type="button" id="hscl-audit-clear" class="button button-outline button-sm" style="color:var(--danger);">Xóa lịch sử</button>` : ''}
    </div>
    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table">
        <thead><tr><th style="width:110px;">Ngày</th><th style="width:220px;">Hành động</th><th>Chi tiết</th></tr></thead>
        <tbody>
          ${logs.length === 0 ? `<tr><td colspan="3" style="text-align:center; padding:28px; color:var(--text-muted);">Chưa có lịch sử thay đổi nào.</td></tr>`
            : logs.map((l) => `<tr><td>${fmtDate(l.at)}</td><td><strong>${esc(l.action)}</strong></td><td>${esc(l.detail || '—')}</td></tr>`).join('')}
        </tbody>
      </table>
    </div>
  `;
}

export function bindAuditLog(mgr, root) {
  root.querySelector('#hscl-audit-clear')?.addEventListener('click', () => {
    if (!confirm('Xóa toàn bộ lịch sử thay đổi?')) return;
    mgr.data.auditLogs = [];
    mgr.saveLocal();
    mgr.render();
  });
}
