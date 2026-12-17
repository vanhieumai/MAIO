/**
 * MAIO — VBA HSCL: Xuất 8 mẫu Biên bản & 3 mẫu Nhật ký tự động từ data (Thông tin + Tiêu chuẩn + DMHS)
 */

import { MINUTE_FORM_TYPES, DIARY_FORM_TYPES } from './hscl-defaults.js?v=1.1';

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function fmtDate(iso) {
  if (!iso) return '..../..../20....';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : String(iso);
}

function fmtDateLong(iso) {
  if (!iso) return 'ngày .... tháng .... năm 20....';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `ngày ${m[3]} tháng ${m[2]} năm ${m[1]}` : String(iso);
}

function buildSignGridHtml(cfg) {
  const invRep = cfg.investorSigners?.[0] || {};
  const tvgsRep = cfg.tvgsSigners?.[0] || {};
  const ctrRep = cfg.generalContractorSigners?.[0] || {};
  return `
    <table style="width:100%; border:none; margin-top:20px;">
      <tr>
        <td style="border:none; text-align:center; width:33%; vertical-align:top;">
          <strong>ĐẠI DIỆN CHỦ ĐẦU TƯ</strong><br>
          <span style="font-size:11px;">${esc(cfg.investor || '')}</span><br><br><br><br>
          <strong>${esc(invRep.name || '....................')}</strong><br>
          <span style="font-size:11px;">${esc(invRep.title || '')}</span>
        </td>
        <td style="border:none; text-align:center; width:34%; vertical-align:top;">
          <strong>TƯ VẤN GIÁM SÁT</strong><br>
          <span style="font-size:11px;">${esc(cfg.supervisionConsultant || '')}</span><br><br><br><br>
          <strong>${esc(tvgsRep.name || '....................')}</strong><br>
          <span style="font-size:11px;">${esc(tvgsRep.title || '')}</span>
        </td>
        <td style="border:none; text-align:center; width:33%; vertical-align:top;">
          <strong>ĐƠN VỊ THI CÔNG</strong><br>
          <span style="font-size:11px;">${esc(cfg.generalContractor || '')}</span><br><br><br><br>
          <strong>${esc(ctrRep.name || '....................')}</strong><br>
          <span style="font-size:11px;">${esc(ctrRep.title || '')}</span>
        </td>
      </tr>
    </table>
  `;
}

export function buildMinuteHtml(mgr, formId, row) {
  const cfg = mgr.getActiveProjectConfig();
  const standards = mgr.data.standards || [];
  const stdText = standards.map((s) => `${s.code}: ${s.name}`).slice(0, 6).join('; ') || 'TCVN hiện hành và hồ sơ thiết kế được duyệt';
  const bbCode = row ? `${row.locationCode || 'HS'}-${row.docNo || '01'}` : '01';
  const city = mgr.data.printSettings?.cityName || 'Hà Nội';

  if (formId === 'cover_hscl') {
    return `
      <div style="border:3px double #111; padding:26px 22px; min-height:250mm; display:flex; flex-direction:column; justify-content:space-between;">
        <div style="text-align:center;">
          <div style="font-size:14px; font-weight:bold; text-transform:uppercase;">${esc(cfg.investor || 'CHỦ ĐẦU TƯ')}</div>
          <div style="font-size:13px; font-weight:bold; margin-top:4px;">${esc(cfg.generalContractor || 'TỔNG THẦU / ĐƠN VỊ THI CÔNG')}</div>
          <hr style="width:180px; margin:14px auto; border:1px solid #111;">
        </div>
        <div style="text-align:center; margin:30px 0;">
          <div style="font-size:24px; font-weight:bold; text-transform:uppercase; letter-spacing:1px;">HỒ SƠ QUẢN LÝ CHẤT LƯỢNG</div>
          <div style="font-size:16px; font-weight:bold; margin-top:10px; text-transform:uppercase;">${esc(cfg.projectName || 'TÊN DỰ ÁN')}</div>
          <div style="font-size:14px; margin-top:6px;">Hạng mục: ${esc(cfg.projectScope || '—')}</div>
          <div style="font-size:13px; margin-top:4px;">Địa điểm: ${esc(cfg.location || '—')}</div>
        </div>
        <div style="font-size:13px;">
          <p><strong>Chủ đầu tư:</strong> ${esc(cfg.investor || '—')}</p>
          <p><strong>Tư vấn giám sát:</strong> ${esc(cfg.supervisionConsultant || '—')}</p>
          <p><strong>Tổng thầu EPC:</strong> ${esc(cfg.generalContractor || '—')}</p>
          <p style="text-align:center; margin-top:26px; font-weight:bold;">${esc(city)}, năm ${new Date().getFullYear()}</p>
        </div>
      </div>
    `;
  }

  const titles = {
    bb_lay_mau_vl: 'BIÊN BẢN LẤY MẪU VẬT LIỆU ĐẦU VÀO',
    phieu_yc_vl: 'PHIẾU YÊU CẦU NGHIỆM THU VẬT LIỆU ĐẦU VÀO',
    bb_nt_vl: 'BIÊN BẢN NGHIỆM THU VẬT LIỆU ĐẦU VÀO',
    bb_lay_mau_ht: 'BIÊN BẢN LẤY MẪU HIỆN TRƯỜNG',
    phieu_yc_cv: 'PHIẾU YÊU CẦU NGHIỆM THU CÔNG VIỆC XÂY DỰNG',
    bb_nt_cv: 'BIÊN BẢN NGHIỆM THU CÔNG VIỆC XÂY DỰNG',
    bb_nt_gd: 'BIÊN BẢN NGHIỆM THU HOÀN THÀNH GIAI ĐOẠN THI CÔNG',
  };

  const docDate = (formId === 'bb_lay_mau_vl' || formId === 'bb_lay_mau_ht')
    ? (row?.sampleDate || row?.startDate)
    : (formId === 'phieu_yc_vl' || formId === 'phieu_yc_cv')
      ? (row?.reqDate || row?.endDate)
      : (row?.accDate || row?.endDate);

  return `
    <div>
      <div style="text-align:center; font-weight:bold; font-size:12px;">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM<br>Độc lập - Tự do - Hạnh phúc</div>
      <hr style="width:140px; margin:6px auto 14px; border:0.5px solid #111;">
      <div style="text-align:right; font-style:italic; font-size:12px;">${esc(city)}, ${fmtDateLong(docDate)}</div>
      <h2 style="text-align:center; font-size:15px; margin:10px 0 4px; text-transform:uppercase;">${titles[formId] || 'BIÊN BẢN NGHIỆM THU'}</h2>
      <div style="text-align:center; font-style:italic; margin-bottom:12px;">Số: ${esc(bbCode)}/${new Date().getFullYear()}/HSCL</div>

      <p style="margin:4px 0;"><strong>Dự án:</strong> ${esc(cfg.projectName || '—')}</p>
      <p style="margin:4px 0;"><strong>Hạng mục:</strong> ${esc(row?.groupTitle || cfg.projectScope || '—')}</p>
      <p style="margin:4px 0;"><strong>Địa điểm:</strong> ${esc(cfg.location || '—')}</p>

      <p style="margin:8px 0 4px;"><strong>1. Đối tượng kiểm tra / nghiệm thu:</strong> ${esc(row?.name || '................')}</p>
      <p style="margin:4px 0;"><strong>2. Vị trí / Ký hiệu:</strong> ${esc(row?.locationCode || '')} — Thời gian thực hiện: Từ ${fmtDate(row?.startDate)} đến ${fmtDate(row?.endDate)}</p>
      ${row?.testContent ? `<p style="margin:4px 0;"><strong>3. Nội dung thí nghiệm:</strong> ${esc(row.testContent)} (BB lấy mẫu: ${fmtDate(row.sampleDate)} — KQ thí nghiệm: ${fmtDate(row.resultDate)})</p>` : ''}
      <p style="margin:4px 0;"><strong>Căn cứ áp dụng:</strong> ${esc(stdText)}</p>

      <p style="margin:10px 0 4px;"><strong>Kết quả kiểm tra &amp; Đánh giá:</strong></p>
      <table>
        <thead><tr><th style="width:40px;">TT</th><th>Nội dung kiểm tra</th><th style="width:110px;">Đánh giá</th></tr></thead>
        <tbody>
          <tr><td style="text-align:center;">1</td><td>Kiểm tra hồ sơ chất lượng, xuất xứ, bản vẽ thiết kế được duyệt</td><td style="text-align:center;">Đạt</td></tr>
          <tr><td style="text-align:center;">2</td><td>Kiểm tra quy cách, kích thước hình học, yêu cầu kỹ thuật thực tế</td><td style="text-align:center;">Đạt</td></tr>
          <tr><td style="text-align:center;">3</td><td>Kết luận: Đồng ý nghiệm thu và cho phép triển khai bước tiếp theo</td><td style="text-align:center;"><strong>Đạt</strong></td></tr>
        </tbody>
      </table>
      ${buildSignGridHtml(cfg)}
    </div>
  `;
}

// ==================== TAB 5: BIÊN BẢN (8 MẪU) ====================
export function renderVbaMinutes(mgr) {
  const rows = Array.isArray(mgr.data.dmhsRows) ? mgr.data.dmhsRows : [];
  const formId = mgr.selectedMinuteFormId || MINUTE_FORM_TYPES[6].id;
  if (!mgr.selectedMinuteRowId && rows.length) mgr.selectedMinuteRowId = rows[0].id;
  const activeRow = rows.find((r) => r.id === mgr.selectedMinuteRowId) || rows[0] || null;
  const previewHtml = buildMinuteHtml(mgr, formId, activeRow);

  return `
    <div class="hscl-breadcrumb">Hồ sơ chất lượng &rsaquo; 5. Biên bản (8 mẫu biểu)</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Xuất Biên bản từ Danh mục Hồ sơ</h1>
        <p class="hscl-page-subtitle">Chọn loại biểu mẫu &amp; đầu mục từ DMHS để xem trước, In/Lưu PDF hoặc tải file Word.</p>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap;">
        <button type="button" id="vba-min-print" class="button button-outline button-sm"><i class="fa-solid fa-print"></i> In / Lưu PDF</button>
        <button type="button" id="vba-min-word" class="hscl-btn-accent"><i class="fa-solid fa-file-word"></i> Tải file Word</button>
      </div>
    </div>

    <div class="hscl-filter-bar">
      <select id="vba-min-form" style="min-width:250px; font-weight:700;">
        ${MINUTE_FORM_TYPES.map((f) => `<option value="${f.id}" ${f.id === formId ? 'selected' : ''}>${esc(f.label)}</option>`).join('')}
      </select>
      <select id="vba-min-row" style="flex:1; min-width:260px;">
        ${rows.length ? rows.map((r) => `<option value="${esc(r.id)}" ${r.id === activeRow?.id ? 'selected' : ''}>[${esc(r.locationCode)}-${esc(r.docNo)}] ${esc(r.name)}</option>`).join('')
          : `<option value="">-- Chưa có dòng nào trong DMHS --</option>`}
      </select>
    </div>

    <div class="hscl-a4-stage" style="border:1px solid var(--border-color); border-radius:12px;">
      <div id="vba-min-preview" class="hscl-a4-page" contenteditable="true">${previewHtml}</div>
    </div>
  `;
}

export function bindVbaMinutes(mgr, root) {
  root.querySelector('#vba-min-form')?.addEventListener('change', (e) => {
    mgr.selectedMinuteFormId = e.target.value;
    mgr.render();
  });
  root.querySelector('#vba-min-row')?.addEventListener('change', (e) => {
    mgr.selectedMinuteRowId = e.target.value;
    mgr.render();
  });
  root.querySelector('#vba-min-print')?.addEventListener('click', () => {
    const html = root.querySelector('#vba-min-preview')?.innerHTML || '';
    printA4Html('Biên bản HSCL', html);
  });
  root.querySelector('#vba-min-word')?.addEventListener('click', () => {
    const html = root.querySelector('#vba-min-preview')?.innerHTML || '';
    downloadWordHtml('Bien_ban_HSCL', html);
  });
}

// ==================== TAB 6: NHẬT KÝ (3 MẪU) ====================
export function renderVbaDiary(mgr) {
  const cfg = mgr.getActiveProjectConfig();
  const formId = mgr.selectedDiaryFormId || 'diary_daily';
  const dmhs = Array.isArray(mgr.data.dmhsRows) ? mgr.data.dmhsRows : [];
  const targetDate = mgr.selectedDiaryDate || dmhs[0]?.startDate || new Date().toISOString().slice(0, 10);
  const logs = Array.isArray(mgr.data.dailyLogs) ? mgr.data.dailyLogs : [];
  const logEntry = logs.find((l) => l.date === targetDate) || { date: targetDate, weather: 'Nắng ráo', workers: 18, note: '' };

  // Tự động lọc các công việc đang thi công trong ngày targetDate từ DMHS / Tiến độ
  const activeJobs = dmhs.filter((r) => r.startDate && r.endDate && targetDate >= r.startDate && targetDate <= r.endDate);
  const autoWorkText = activeJobs.length
    ? activeJobs.map((j, i) => `${i + 1}. [${j.locationCode}-${j.docNo}] ${j.name}`).join('<br>')
    : 'Công tác chuẩn bị, dọn dẹp vệ sinh và kiểm tra an toàn công trường.';

  let previewHtml = '';
  if (formId === 'diary_cover') {
    previewHtml = `
      <div style="border:3px double #111; padding:30px 24px; min-height:250mm; display:flex; flex-direction:column; justify-content:space-between; text-align:center;">
        <div>
          <div style="font-size:15px; font-weight:bold; text-transform:uppercase;">${esc(cfg.generalContractor || 'ĐƠN VỊ THI CÔNG')}</div>
        </div>
        <div>
          <div style="font-size:26px; font-weight:bold; text-transform:uppercase;">NHẬT KÝ THI CÔNG CÔNG TRÌNH</div>
          <div style="font-size:16px; font-weight:bold; margin-top:12px;">DỰ ÁN: ${esc(cfg.projectName || '—')}</div>
          <div style="font-size:14px; margin-top:6px;">Hạng mục: ${esc(cfg.projectScope || '—')}</div>
        </div>
        <div style="font-size:13px;">
          <p>Địa điểm: ${esc(cfg.location || '—')}</p>
          <p>Năm ${new Date().getFullYear()}</p>
        </div>
      </div>
    `;
  } else if (formId === 'diary_info') {
    previewHtml = `
      <div>
        <h2 style="text-align:center; font-size:16px; text-transform:uppercase; margin-bottom:16px;">THÔNG TIN CHUNG NHẬT KÝ THI CÔNG</h2>
        <table>
          <tbody>
            <tr><td style="width:200px; font-weight:bold;">Dự án / Công trình</td><td>${esc(cfg.projectName || '—')}</td></tr>
            <tr><td style="font-weight:bold;">Hạng mục</td><td>${esc(cfg.projectScope || '—')}</td></tr>
            <tr><td style="font-weight:bold;">Địa điểm xây dựng</td><td>${esc(cfg.location || '—')}</td></tr>
            <tr><td style="font-weight:bold;">Chủ đầu tư</td><td>${esc(cfg.investor || '—')}</td></tr>
            <tr><td style="font-weight:bold;">Tư vấn giám sát</td><td>${esc(cfg.supervisionConsultant || '—')}</td></tr>
            <tr><td style="font-weight:bold;">Tổng thầu / Đơn vị thi công</td><td>${esc(cfg.generalContractor || '—')}</td></tr>
            <tr><td style="font-weight:bold;">Thời gian thực hiện</td><td>Từ ${fmtDate(cfg.startDate)} đến ${fmtDate(cfg.endDate)}</td></tr>
          </tbody>
        </table>
      </div>
    `;
  } else {
    previewHtml = `
      <div>
        <h2 style="text-align:center; font-size:15px; text-transform:uppercase; margin-bottom:6px;">NHẬT KÝ THI CÔNG HÀNG NGÀY</h2>
        <div style="text-align:center; font-style:italic; margin-bottom:12px;">Ngày: ${fmtDate(targetDate)}</div>
        <p><strong>Dự án:</strong> ${esc(cfg.projectName || '—')} &nbsp;|&nbsp; <strong>Thời tiết:</strong> ${esc(logEntry.weather)} &nbsp;|&nbsp; <strong>Quân số:</strong> ${Number(logEntry.workers || 0)} người</p>
        <table>
          <thead><tr><th>Nội dung công việc thực hiện trong ngày (tự động từ Tiến độ/DMHS)</th></tr></thead>
          <tbody><tr><td style="min-height:110px;">${autoWorkText}</td></tr></tbody>
        </table>
        <table>
          <thead><tr><th>Ý kiến giám sát / Ghi chú hiện trường</th></tr></thead>
          <tbody><tr><td>${esc(logEntry.note || 'Thi công đảm bảo kỹ thuật, an toàn lao động và vệ sinh môi trường.')}</td></tr></tbody>
        </table>
        ${buildSignGridHtml(cfg)}
      </div>
    `;
  }

  return `
    <div class="hscl-breadcrumb">Hồ sơ chất lượng &rsaquo; 6. Nhật ký (3 mẫu biểu)</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Nhật ký thi công</h1>
        <p class="hscl-page-subtitle">Tự động lấy danh sách công việc theo từng ngày từ Tiến độ &amp; DMHS để xuất 3 mẫu Nhật ký.</p>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap;">
        <button type="button" id="vba-diary-print" class="button button-outline button-sm"><i class="fa-solid fa-print"></i> In / Lưu PDF</button>
        <button type="button" id="vba-diary-word" class="hscl-btn-accent"><i class="fa-solid fa-file-word"></i> Tải file Word</button>
      </div>
    </div>

    <div class="hscl-filter-bar">
      <select id="vba-diary-form" style="min-width:220px; font-weight:700;">
        ${DIARY_FORM_TYPES.map((f) => `<option value="${f.id}" ${f.id === formId ? 'selected' : ''}>${esc(f.label)}</option>`).join('')}
      </select>
      <input type="date" id="vba-diary-date" value="${esc(targetDate)}">
      <input type="text" id="vba-diary-weather" value="${esc(logEntry.weather)}" placeholder="Thời tiết..." style="max-width:130px;">
      <input type="number" id="vba-diary-workers" value="${Number(logEntry.workers || 0)}" placeholder="Quân số" style="max-width:95px;">
      <button type="button" id="vba-diary-save-day" class="button button-outline button-sm">Lưu thông tin ngày</button>
    </div>

    <div class="hscl-a4-stage" style="border:1px solid var(--border-color); border-radius:12px;">
      <div id="vba-diary-preview" class="hscl-a4-page" contenteditable="true">${previewHtml}</div>
    </div>
  `;
}

export function bindVbaDiary(mgr, root) {
  root.querySelector('#vba-diary-form')?.addEventListener('change', (e) => {
    mgr.selectedDiaryFormId = e.target.value;
    mgr.render();
  });
  root.querySelector('#vba-diary-date')?.addEventListener('change', (e) => {
    mgr.selectedDiaryDate = e.target.value;
    mgr.render();
  });
  root.querySelector('#vba-diary-save-day')?.addEventListener('click', () => {
    const date = root.querySelector('#vba-diary-date')?.value;
    const weather = root.querySelector('#vba-diary-weather')?.value.trim() || 'Nắng ráo';
    const workers = Number(root.querySelector('#vba-diary-workers')?.value || 0);
    if (!date) return;
    if (!Array.isArray(mgr.data.dailyLogs)) mgr.data.dailyLogs = [];
    const existing = mgr.data.dailyLogs.find((l) => l.date === date);
    if (existing) { existing.weather = weather; existing.workers = workers; }
    else mgr.data.dailyLogs.push({ id: `LOG-${Date.now()}`, date, weather, workers, note: '' });
    mgr.saveLocal();
    mgr.render();
    mgr.showToast(`Đã lưu nhật ký ngày ${fmtDate(date)}.`, 'success');
  });
  root.querySelector('#vba-diary-print')?.addEventListener('click', () => {
    printA4Html('Nhật ký thi công', root.querySelector('#vba-diary-preview')?.innerHTML || '');
  });
  root.querySelector('#vba-diary-word')?.addEventListener('click', () => {
    downloadWordHtml('Nhat_ky_thi_cong', root.querySelector('#vba-diary-preview')?.innerHTML || '');
  });
}

function printA4Html(title, bodyHtml) {
  const w = window.open('', '_blank', 'width=900,height=700');
  if (!w) return;
  w.document.write(`<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(title)}</title><style>@page{size:A4;margin:15mm;}body{font-family:"Times New Roman",serif;font-size:13px;line-height:1.45;}table{width:100%;border-collapse:collapse;margin:8px 0;}th,td{border:1px solid #111;padding:5px 7px;font-size:12px;}</style></head><body>${bodyHtml}</body></html>`);
  w.document.close();
  w.focus();
  setTimeout(() => w.print(), 250);
}

function downloadWordHtml(fileBase, bodyHtml) {
  const html = `<!DOCTYPE html><html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word'><head><meta charset='utf-8'><style>body{font-family:"Times New Roman",serif;font-size:13px;line-height:1.45;}table{width:100%;border-collapse:collapse;}th,td{border:1px solid #111;padding:5px 7px;font-size:12px;}</style></head><body>${bodyHtml}</body></html>`;
  const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `${fileBase}_${new Date().toISOString().slice(0, 10)}.doc`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1500);
}
