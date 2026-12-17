/**
 * MAIO — VBA HSCL: Tiến độ (MS Project) & Danh mục Hồ sơ (DMHS) tự động liên kết
 */

import { SAMPLE_VBA_SCHEDULE_ROWS } from './hscl-defaults.js?v=1.1';

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function fmtDate(iso) {
  if (!iso) return '';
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
  return { stt: Number(m[1]), type: m[2], lag: m[3] ? Number(m[3].replace(/\s+/g, '')) : 0 };
}

/**
 * Tự động sinh toàn bộ Danh mục Hồ sơ (DMHS) từ bảng Tiến độ (Project)
 */
export function syncDmhsFromSchedule(mgr) {
  const tasks = Array.isArray(mgr.data.scheduleTasks) ? mgr.data.scheduleTasks : [];
  const existingDmhs = Array.isArray(mgr.data.dmhsRows) ? mgr.data.dmhsRows : [];
  const prevByTaskId = new Map(existingDmhs.map((r) => [r.taskId, r]));
  const docCounters = new Map();

  const nextDmhs = tasks.map((t, idx) => {
    const loc = String(t.locationCode || (t.section === 'A' ? 'VL' : 'CV')).trim().toUpperCase();
    const count = (docCounters.get(loc) || 0) + 1;
    docCounters.set(loc, count);
    const autoNo = t.docNo ? String(t.docNo) : String(count).padStart(2, '0');
    const start = t.startDate || '';
    const days = Math.max(1, Number(t.days || 1));
    const end = t.endDate || (start ? addDays(start, days - 1) : '');
    const isMat = (t.section || 'B') === 'A';
    const hasTest = Boolean(String(t.testContent || '').trim());

    const prev = prevByTaskId.get(t.id);
    const sampleDate = isMat || hasTest ? start : '';
    const resultOffset = loc === 'CP' ? 28 : 1;
    const resultDate = isMat || hasTest ? addDays(start, resultOffset) : '';
    const reqDate = isMat ? (resultDate || end) : end;
    const accDate = isMat ? (resultDate || end) : end;

    return {
      id: prev?.id || `DMHS-${t.id || idx}`,
      taskId: t.id,
      section: t.section || 'B',
      groupCode: t.groupCode || 'I',
      groupTitle: t.groupTitle || (isMat ? 'LẤY MẪU VL ĐẦU VÀO' : 'NGHIỆM THU CÔNG VIỆC'),
      startDate: start,
      endDate: end,
      locationCode: loc,
      docNo: autoNo,
      name: t.name || '',
      testContent: t.testContent || '',
      sampleDate: prev?.manualDates ? prev.sampleDate : sampleDate,
      resultDate: prev?.manualDates ? prev.resultDate : resultDate,
      reqDate: prev?.manualDates ? prev.reqDate : reqDate,
      accDate: prev?.manualDates ? prev.accDate : accDate,
      manualDates: Boolean(prev?.manualDates),
    };
  });

  mgr.data.dmhsRows = nextDmhs;
  return nextDmhs;
}

// ==================== TAB 3: TIẾN ĐỘ (PROJECT) ====================
export function renderVbaSchedule(mgr) {
  const tasks = Array.isArray(mgr.data.scheduleTasks) ? mgr.data.scheduleTasks : [];
  const dmhsCount = (mgr.data.dmhsRows || []).length;

  let minDate = '';
  let maxDate = '';
  const byStt = new Map();
  tasks.forEach((t, idx) => {
    const end = t.endDate || (t.startDate ? addDays(t.startDate, Math.max(0, Number(t.days || 1) - 1)) : '');
    if (t.startDate && (!minDate || t.startDate < minDate)) minDate = t.startDate;
    if (end && (!maxDate || end > maxDate)) maxDate = end;
    byStt.set(idx + 1, { ...t, endDate: end });
  });
  if (!minDate) minDate = new Date().toISOString().slice(0, 10);
  if (!maxDate || maxDate < minDate) maxDate = addDays(minDate, 20);
  const totalSpan = Math.max(14, diffDays(minDate, maxDate) + 3);
  const pxPerDay = 14;
  const ganttW = totalSpan * pxPerDay;

  return `
    <div class="hscl-breadcrumb">Hồ sơ chất lượng &rsaquo; 3. Tiến độ (Project)</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Tiến độ công việc (MS Project)</h1>
        <p class="hscl-page-subtitle">Nhập tiến độ Phần A (Vật liệu đầu vào) &amp; Phần B (Nghiệm thu công việc) để tự động sinh <strong>Danh mục Hồ sơ (DMHS)</strong>.</p>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap;">
        <button type="button" id="vba-sch-seed" class="button button-outline button-sm"><i class="fa-solid fa-wand-magic-sparkles"></i> Nạp tiến độ mẫu</button>
        <input type="file" id="vba-sch-import-inp" accept=".xlsx,.xls" style="display:none;">
        <button type="button" id="vba-sch-import" class="button button-outline button-sm"><i class="fa-solid fa-file-import"></i> Nhập Excel</button>
        <button type="button" id="vba-sch-add" class="button button-outline button-sm"><i class="fa-solid fa-plus"></i> Thêm dòng</button>
        <button type="button" id="vba-sch-sync-dmhs" class="hscl-btn-accent"><i class="fa-solid fa-bolt"></i> Tạo / Cập nhật DMHS (${dmhsCount})</button>
      </div>
    </div>

    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table hscl-gantt-table">
        <thead>
          <tr>
            <th style="width:40px; text-align:center;">TT</th>
            <th style="width:52px; text-align:center;">Phần</th>
            <th style="min-width:140px;">Nhóm / Hạng mục</th>
            <th style="width:58px; text-align:center;">Vị trí</th>
            <th style="width:54px; text-align:center;">Số BB</th>
            <th style="min-width:210px;">Nội dung công việc</th>
            <th style="min-width:130px;">Nội dung TN</th>
            <th style="width:82px;">Phụ thuộc</th>
            <th style="width:118px;">Từ ngày</th>
            <th style="width:58px; text-align:center;">Ngày</th>
            <th style="width:90px;">Đến ngày</th>
            <th style="min-width:${Math.min(360, ganttW)}px;">Biểu đồ Gantt</th>
            <th style="width:46px; text-align:center;">Xóa</th>
          </tr>
        </thead>
        <tbody>
          ${tasks.length === 0 ? `
            <tr><td colspan="13" style="text-align:center; padding:32px; color:var(--text-muted);">
              Chưa có dòng tiến độ nào. Bấm <strong>Nạp tiến độ mẫu</strong>, <strong>Nhập Excel</strong> hoặc <strong>+ Thêm dòng</strong>.
            </td></tr>
          ` : tasks.map((t, idx) => {
            const stt = idx + 1;
            const end = t.endDate || (t.startDate ? addDays(t.startDate, Math.max(0, Number(t.days || 1) - 1)) : '');
            const dep = parseDepExpr(t.dep);
            let isViolation = false;
            if (dep && byStt.has(dep.stt)) {
              const pred = byStt.get(dep.stt);
              if (dep.type === 'FS' && t.startDate && pred.endDate && t.startDate < addDays(pred.endDate, 1 + dep.lag)) isViolation = true;
              if (dep.type === 'SS' && t.startDate && pred.startDate && t.startDate < addDays(pred.startDate, dep.lag)) isViolation = true;
              if (dep.type === 'FF' && end && pred.endDate && end < addDays(pred.endDate, dep.lag)) isViolation = true;
            }
            const startOff = t.startDate ? Math.max(0, diffDays(minDate, t.startDate) * pxPerDay) : 0;
            const barW = Math.max(pxPerDay, Number(t.days || 1) * pxPerDay);
            return `
              <tr>
                <td style="text-align:center; font-weight:700;">${stt}</td>
                <td style="text-align:center;">
                  <select class="hscl-sch-inp" data-idx="${idx}" data-field="section" style="width:48px;">
                    <option value="A" ${(t.section || 'B') === 'A' ? 'selected' : ''}>A</option>
                    <option value="B" ${(t.section || 'B') === 'B' ? 'selected' : ''}>B</option>
                  </select>
                </td>
                <td><input type="text" class="hscl-sch-inp" data-idx="${idx}" data-field="groupTitle" value="${esc(t.groupTitle || '')}" style="width:100%;"></td>
                <td><input type="text" class="hscl-sch-inp" data-idx="${idx}" data-field="locationCode" value="${esc(t.locationCode || '')}" style="width:52px; text-align:center; font-weight:700;"></td>
                <td><input type="text" class="hscl-sch-inp" data-idx="${idx}" data-field="docNo" value="${esc(t.docNo || '')}" placeholder="Auto" style="width:48px; text-align:center;"></td>
                <td><input type="text" class="hscl-sch-inp" data-idx="${idx}" data-field="name" value="${esc(t.name || '')}" style="width:100%; font-weight:600;"></td>
                <td><input type="text" class="hscl-sch-inp" data-idx="${idx}" data-field="testContent" value="${esc(t.testContent || '')}" placeholder="Nếu có TN" style="width:100%;"></td>
                <td><input type="text" class="hscl-sch-inp ${isViolation ? 'dep-violation' : ''}" data-idx="${idx}" data-field="dep" value="${esc(t.dep || '')}" placeholder="1FS" style="width:74px;"></td>
                <td><input type="date" class="hscl-sch-inp" data-idx="${idx}" data-field="startDate" value="${esc(t.startDate || '')}" style="width:112px;"></td>
                <td><input type="number" class="hscl-sch-inp" data-idx="${idx}" data-field="days" value="${Number(t.days || 1)}" min="1" style="width:52px; text-align:center;"></td>
                <td style="white-space:nowrap;">${fmtDate(end)}</td>
                <td style="padding:0; position:relative; height:36px;">
                  <div style="position:relative; width:${ganttW}px; height:100%;">
                    <div class="hscl-gantt-bar ${(t.section || 'B') === 'A' ? 'submitted' : 'signed'} ${isViolation ? 'dep-violation' : ''}" style="left:${startOff}px; width:${barW}px; top:12px;"></div>
                  </div>
                </td>
                <td style="text-align:center;">
                  <button type="button" class="button button-outline button-sm vba-sch-del" data-idx="${idx}" style="padding:3px 6px; color:var(--danger);"><i class="fa-solid fa-trash"></i></button>
                </td>
              </tr>
            `;
          }).join('')}
        </tbody>
      </table>
    </div>
  `;
}

export function bindVbaSchedule(mgr, root) {
  root.querySelector('#vba-sch-seed')?.addEventListener('click', () => {
    mgr.data.scheduleTasks = SAMPLE_VBA_SCHEDULE_ROWS.map((r, i) => ({ id: `SCH-${Date.now()}-${i}`, ...r }));
    syncDmhsFromSchedule(mgr);
    mgr.saveLocal();
    mgr.render();
    mgr.showToast('Đã nạp bảng tiến độ mẫu và tự động tạo Danh mục Hồ sơ (DMHS)!', 'success');
  });

  root.querySelector('#vba-sch-add')?.addEventListener('click', () => {
    if (!Array.isArray(mgr.data.scheduleTasks)) mgr.data.scheduleTasks = [];
    const last = mgr.data.scheduleTasks[mgr.data.scheduleTasks.length - 1];
    const start = last?.endDate || new Date().toISOString().slice(0, 10);
    mgr.data.scheduleTasks.push({
      id: `SCH-${Date.now()}`,
      section: last?.section || 'B',
      groupCode: last?.groupCode || 'I',
      groupTitle: last?.groupTitle || 'PHẦN MÓNG',
      locationCode: last?.locationCode || 'MG',
      docNo: '',
      name: 'Công việc mới',
      testContent: '',
      dep: '',
      startDate: start,
      days: 1,
      endDate: start,
    });
    syncDmhsFromSchedule(mgr);
    mgr.saveLocal();
    mgr.render();
  });

  root.querySelectorAll('.hscl-sch-inp').forEach((inp) => {
    inp.addEventListener('change', () => {
      const idx = Number(inp.getAttribute('data-idx'));
      const field = inp.getAttribute('data-field');
      const task = mgr.data.scheduleTasks?.[idx];
      if (!task || !field) return;
      task[field] = field === 'days' ? Math.max(1, Number(inp.value || 1)) : inp.value.trim();
      if (task.startDate) {
        task.endDate = addDays(task.startDate, Math.max(0, Number(task.days || 1) - 1));
      }
      syncDmhsFromSchedule(mgr);
      mgr.saveLocal();
      mgr.render();
    });
  });

  root.querySelectorAll('.vba-sch-del').forEach((btn) => {
    btn.addEventListener('click', () => {
      const idx = Number(btn.getAttribute('data-idx'));
      mgr.data.scheduleTasks.splice(idx, 1);
      syncDmhsFromSchedule(mgr);
      mgr.saveLocal();
      mgr.render();
    });
  });

  root.querySelector('#vba-sch-sync-dmhs')?.addEventListener('click', () => {
    const rows = syncDmhsFromSchedule(mgr);
    mgr.saveLocal();
    mgr.activeTab = 'dmhs';
    mgr.render();
    mgr.showToast(`Đã đồng bộ ${rows.length} đầu mục sang Danh mục Hồ sơ (DMHS)!`, 'success');
  });

  root.querySelector('#vba-sch-import')?.addEventListener('click', () => {
    root.querySelector('#vba-sch-import-inp')?.click();
  });

  root.querySelector('#vba-sch-import-inp')?.addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file || !window.XLSX) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = window.XLSX.read(buf, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const raw = window.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
      const imported = [];
      let curSection = 'B';
      let curGroupTitle = 'NGHIỆM THU CÔNG VIỆC';
      raw.forEach((r, i) => {
        const c0 = String(r[0] || '').trim();
        const c3 = String(r[3] || '').trim();
        const c5 = String(r[5] || '').trim();
        if (c0 === 'A' || c0 === 'B') { curSection = c0; return; }
        if (/^(I|II|III|IV|V|VI)$/i.test(c0) && c5) { curGroupTitle = c5; return; }
        if (c5 && c3) {
          const toIso = (v) => {
            if (!v) return '';
            if (typeof v === 'number') {
              const dt = new Date(Math.round((v - 25569) * 86400 * 1000));
              return dt.toISOString().slice(0, 10);
            }
            const m = String(v).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
            return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : '';
          };
          const start = toIso(r[1]) || new Date().toISOString().slice(0, 10);
          const end = toIso(r[2]) || start;
          imported.push({
            id: `SCH-${Date.now()}-${i}`,
            section: curSection,
            groupCode: 'I',
            groupTitle: curGroupTitle,
            locationCode: c3,
            docNo: String(r[4] || '').trim(),
            name: c5,
            testContent: String(r[6] || '').trim(),
            startDate: start,
            days: Math.max(1, diffDays(start, end) + 1),
            endDate: end,
            dep: '',
          });
        }
      });
      if (!imported.length) {
        mgr.showToast('Không nhận diện được dòng dữ liệu hợp lệ từ file Excel.', 'warning');
        return;
      }
      mgr.data.scheduleTasks = imported;
      syncDmhsFromSchedule(mgr);
      mgr.saveLocal();
      mgr.render();
      mgr.showToast(`Đã nhập ${imported.length} dòng tiến độ & tự động tạo DMHS!`, 'success');
    } catch (err) {
      mgr.showToast(`Lỗi đọc file Excel: ${err.message}`, 'error');
    }
  });
}

// ==================== TAB 4: DANH MỤC HỒ SƠ (DMHS) ====================
export function renderVbaDmhs(mgr) {
  const cfg = mgr.getActiveProjectConfig();
  const rows = Array.isArray(mgr.data.dmhsRows) ? mgr.data.dmhsRows : [];
  const f = mgr.dmhsFilter || { q: '', section: '' };
  const filtered = rows.filter((r) => {
    if (f.section && r.section !== f.section) return false;
    if (f.q && !`${r.name} ${r.locationCode} ${r.docNo} ${r.groupTitle}`.toLowerCase().includes(f.q.toLowerCase())) return false;
    return true;
  });

  // Gom nhóm theo Phần A / B -> Nhóm I / II ...
  const secMap = new Map([['A', new Map()], ['B', new Map()]]);
  filtered.forEach((r) => {
    const sec = r.section === 'A' ? 'A' : 'B';
    const gKey = `${r.groupCode || 'I'}|||${r.groupTitle || ''}`;
    if (!secMap.get(sec).has(gKey)) secMap.get(sec).set(gKey, []);
    secMap.get(sec).get(gKey).push(r);
  });

  return `
    <div class="hscl-breadcrumb">Hồ sơ chất lượng &rsaquo; 4. Danh mục Hồ sơ (DMHS)</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Danh mục Hồ sơ (DMHS)</h1>
        <p class="hscl-page-subtitle">Tự động liên kết từ Thông tin &amp; Tiến độ. Bấm vào nút In ở mỗi dòng để xuất Biên bản / Phiếu YC tương ứng.</p>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap;">
        <button type="button" id="vba-dmhs-resync" class="button button-outline button-sm"><i class="fa-solid fa-arrows-rotate"></i> Đồng bộ lại từ Tiến độ</button>
        <button type="button" id="vba-dmhs-export-xlsx" class="hscl-btn-accent"><i class="fa-solid fa-file-excel"></i> Xuất Excel (DMHS)</button>
      </div>
    </div>

    <div class="hscl-settings-card" style="margin-bottom:12px; padding:14px 18px;">
      <div style="text-align:center; font-size:1.05rem; font-weight:800; text-transform:uppercase; margin-bottom:8px;">DANH MỤC HỒ SƠ</div>
      <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); gap:4px 18px; font-size:0.81rem;">
        <div><strong>Dự án:</strong> ${esc(cfg.projectName || '—')}</div>
        <div><strong>Công trình / Hạng mục:</strong> ${esc(cfg.projectScope || cfg.projectName || '—')}</div>
        <div><strong>Địa điểm:</strong> ${esc(cfg.location || '—')}</div>
        <div><strong>Tổng thầu EPC:</strong> ${esc(cfg.generalContractor || '—')}</div>
        <div><strong>Tư vấn giám sát:</strong> ${esc(cfg.supervisionConsultant || '—')}</div>
        <div><strong>Đơn vị thi công:</strong> ${esc(cfg.contractors?.[0]?.name || cfg.generalContractor || '—')}</div>
      </div>
    </div>

    <div class="hscl-filter-bar">
      <input type="text" id="vba-dmhs-q" value="${esc(f.q)}" placeholder="Tìm nội dung công việc, vị trí (VL, CP, MG...), số BB...">
      <select id="vba-dmhs-sec">
        <option value="">Tất cả phần (A &amp; B)</option>
        <option value="A" ${f.section === 'A' ? 'selected' : ''}>A — Hồ sơ Vật liệu đầu vào</option>
        <option value="B" ${f.section === 'B' ? 'selected' : ''}>B — Hồ sơ Nghiệm thu công việc</option>
      </select>
      <span style="margin-left:auto; font-size:0.78rem; color:var(--text-muted); font-weight:600;">${filtered.length} / ${rows.length} biên bản</span>
    </div>

    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table hscl-dmhs-table">
        <thead>
          <tr>
            <th rowspan="2" style="width:42px; text-align:center;">TT</th>
            <th colspan="2" style="text-align:center;">Ngày thi công</th>
            <th rowspan="2" style="width:52px; text-align:center;">Vị trí</th>
            <th rowspan="2" style="width:54px; text-align:center;">Số BB</th>
            <th rowspan="2" style="min-width:220px;">Nội dung công việc</th>
            <th rowspan="2" style="min-width:130px;">Nội dung thí nghiệm</th>
            <th rowspan="2" style="width:96px; text-align:center;">BB lấy mẫu thí nghiệm</th>
            <th rowspan="2" style="width:96px; text-align:center;">Kết quả thí nghiệm</th>
            <th rowspan="2" style="width:96px; text-align:center;">Phiếu YC nghiệm thu</th>
            <th rowspan="2" style="width:96px; text-align:center;">Biên bản nghiệm thu</th>
            <th rowspan="2" style="width:74px; text-align:center;">Xuất BB</th>
          </tr>
          <tr>
            <th style="width:88px; text-align:center;">Từ ngày</th>
            <th style="width:88px; text-align:center;">Đến ngày</th>
          </tr>
        </thead>
        <tbody>
          ${filtered.length === 0 ? `
            <tr><td colspan="12" style="text-align:center; padding:28px; color:var(--text-muted);">Chưa có dữ liệu DMHS. Hãy sang tab <strong>3. Tiến độ (Project)</strong> bấm <strong>Nạp tiến độ mẫu</strong> hoặc nhập tiến độ.</td></tr>
          ` : ['A', 'B'].map((secKey) => {
            const gMap = secMap.get(secKey);
            if (!gMap || gMap.size === 0) return '';
            const secTitle = secKey === 'A' ? 'HỒ SƠ VẬT LIỆU ĐẦU VÀO' : 'HỒ SƠ NGHIỆM THU CÔNG VIỆC';
            return `
              <tr class="hscl-dmhs-sec-row">
                <td style="text-align:center; font-weight:800;">${secKey}</td>
                <td colspan="11" style="font-weight:800;">${secTitle}</td>
              </tr>
              ${Array.from(gMap.entries()).map(([gKey, items]) => {
                const [gCode, gTitle] = gKey.split('|||');
                return `
                  <tr class="hscl-dmhs-grp-row">
                    <td style="text-align:center; font-weight:700;">${esc(gCode)}</td>
                    <td colspan="11" style="font-weight:700;">${esc(gTitle)}</td>
                  </tr>
                  ${items.map((r) => `
                    <tr>
                      <td></td>
                      <td style="text-align:center;">${fmtDate(r.startDate)}</td>
                      <td style="text-align:center;">${fmtDate(r.endDate)}</td>
                      <td style="text-align:center; font-weight:700;">${esc(r.locationCode)}</td>
                      <td style="text-align:center; font-weight:700;">${esc(r.docNo)}</td>
                      <td><strong>${esc(r.name)}</strong></td>
                      <td style="font-size:0.76rem;">${esc(r.testContent || '')}</td>
                      <td><input type="date" class="vba-dmhs-date" data-id="${esc(r.id)}" data-f="sampleDate" value="${esc(r.sampleDate || '')}"></td>
                      <td><input type="date" class="vba-dmhs-date" data-id="${esc(r.id)}" data-f="resultDate" value="${esc(r.resultDate || '')}"></td>
                      <td><input type="date" class="vba-dmhs-date" data-id="${esc(r.id)}" data-f="reqDate" value="${esc(r.reqDate || '')}"></td>
                      <td><input type="date" class="vba-dmhs-date" data-id="${esc(r.id)}" data-f="accDate" value="${esc(r.accDate || '')}"></td>
                      <td style="text-align:center;">
                        <button type="button" class="hscl-btn-accent vba-dmhs-print-btn" data-id="${esc(r.id)}" style="padding:4px 8px; font-size:0.72rem;" title="Mở &amp; In biên bản này">
                          <i class="fa-solid fa-print"></i>
                        </button>
                      </td>
                    </tr>
                  `).join('')}
                `;
              }).join('')}
            `;
          }).join('')}
        </tbody>
      </table>
    </div>
  `;
}

export function bindVbaDmhs(mgr, root) {
  if (!mgr.dmhsFilter) mgr.dmhsFilter = { q: '', section: '' };
  root.querySelector('#vba-dmhs-q')?.addEventListener('input', (e) => {
    mgr.dmhsFilter.q = e.target.value;
    mgr.render();
    const el = document.getElementById('vba-dmhs-q');
    if (el) { el.focus(); el.setSelectionRange(el.value.length, el.value.length); }
  });
  root.querySelector('#vba-dmhs-sec')?.addEventListener('change', (e) => {
    mgr.dmhsFilter.section = e.target.value;
    mgr.render();
  });
  root.querySelector('#vba-dmhs-resync')?.addEventListener('click', () => {
    syncDmhsFromSchedule(mgr);
    mgr.saveLocal();
    mgr.render();
    mgr.showToast('Đã đồng bộ lại DMHS từ Tiến độ!', 'success');
  });
  root.querySelectorAll('.vba-dmhs-date').forEach((inp) => {
    inp.addEventListener('change', () => {
      const row = mgr.data.dmhsRows?.find((x) => x.id === inp.getAttribute('data-id'));
      const f = inp.getAttribute('data-f');
      if (row && f) {
        row[f] = inp.value;
        row.manualDates = true;
        mgr.saveLocal();
      }
    });
  });
  root.querySelectorAll('.vba-dmhs-print-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      mgr.selectedMinuteRowId = btn.getAttribute('data-id');
      mgr.activeTab = 'minutes';
      mgr.render();
    });
  });
  root.querySelector('#vba-dmhs-export-xlsx')?.addEventListener('click', () => exportDmhsExcel(mgr));
}

function exportDmhsExcel(mgr) {
  if (!window.XLSX) {
    mgr.showToast('Thư viện SheetJS chưa sẵn sàng.', 'warning');
    return;
  }
  const cfg = mgr.getActiveProjectConfig();
  const rows = mgr.data.dmhsRows || [];
  const aoa = [
    ['DANH MỤC HỒ SƠ'],
    [`Dự án: ${cfg.projectName || ''}`],
    [`Hạng mục: ${cfg.projectScope || ''}`],
    [`Địa điểm: ${cfg.location || ''}`],
    [`Tổng thầu EPC: ${cfg.generalContractor || ''}`],
    [`Tư vấn giám sát: ${cfg.supervisionConsultant || ''}`],
    ['TT', 'Từ ngày', 'Đến ngày', 'Vị trí', 'Số BB', 'Nội dung công việc', 'Nội dung thí nghiệm', 'BB lấy mẫu TN', 'Kết quả TN', 'Phiếu YC NT', 'Biên bản NT'],
  ];
  let lastSec = '';
  let lastGrp = '';
  rows.forEach((r) => {
    if (r.section !== lastSec) {
      lastSec = r.section;
      aoa.push([r.section, '', '', '', '', r.section === 'A' ? 'HỒ SƠ VẬT LIỆU ĐẦU VÀO' : 'HỒ SƠ NGHIỆM THU CÔNG VIỆC']);
      lastGrp = '';
    }
    const gKey = `${r.groupCode}-${r.groupTitle}`;
    if (gKey !== lastGrp) {
      lastGrp = gKey;
      aoa.push([r.groupCode, '', '', '', '', r.groupTitle]);
    }
    aoa.push(['', fmtDate(r.startDate), fmtDate(r.endDate), r.locationCode, r.docNo, r.name, r.testContent, fmtDate(r.sampleDate), fmtDate(r.resultDate), fmtDate(r.reqDate), fmtDate(r.accDate)]);
  });
  const ws = window.XLSX.utils.aoa_to_sheet(aoa);
  const wb = window.XLSX.utils.book_new();
  window.XLSX.utils.book_append_sheet(wb, ws, 'DMHS');
  window.XLSX.writeFile(wb, `DMHS_${(cfg.projectCode || 'HSCL').replace(/[^a-zA-Z0-9_-]/g, '_')}.xlsx`);
}
