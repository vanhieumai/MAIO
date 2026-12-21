/**
 * MAIO Finance — Tiện ích công trường, Đơn vị thực hiện & Phân bổ chi phí vào Quỹ chung
 * Hỗ trợ nhiều Bảng tiện ích với các công thức tính khác nhau:
 *  - qty_months_30 : SL × Số tháng × 30 ngày × Đơn giá
 *  - qty_months    : SL × Số tháng × Đơn giá
 *  - qty_only      : SL × Đơn giá (mua/lắp đặt 1 lần)
 *  - manual        : Nhập tay Tổng khối lượng & Thành tiền
 */

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function fmtMoney(n) {
  return Math.round(Number(n) || 0).toLocaleString('vi-VN');
}

export const CALC_MODE_LABELS = {
  qty_months_30: 'SL × Tháng × 30',
  qty_months: 'SL × Tháng',
  qty_only: 'SL × 1 lần',
  manual: 'Nhập tay',
};

export function recalcUtilityItem(item, sheetVatRate = 8) {
  const qty = Number(item.qty) || 0;
  const months = Number(item.months) || 0;
  const unitPrice = Number(item.unitPrice) || 0;
  const mode = item.calcMode || 'qty_months';

  if (mode === 'qty_months_30') {
    item.totalQty = qty * months * 30;
    item.amountBeforeVat = Math.round(item.totalQty * unitPrice);
  } else if (mode === 'qty_months') {
    item.totalQty = qty * months;
    item.amountBeforeVat = Math.round(item.totalQty * unitPrice);
  } else if (mode === 'qty_only') {
    item.totalQty = qty;
    item.amountBeforeVat = Math.round(item.totalQty * unitPrice);
  } else {
    item.totalQty = Number(item.totalQty) || 0;
    item.amountBeforeVat = Number(item.amountBeforeVat) || 0;
  }

  const vat = item.vatRate !== null && item.vatRate !== undefined && item.vatRate !== ''
    ? Number(item.vatRate)
    : Number(sheetVatRate ?? 8);
  item.amountAfterVat = Math.round((Number(item.amountBeforeVat) || 0) * (1 + vat / 100));
  return item;
}

export function recalcUtilitySheet(sheet) {
  const vatRate = Number(sheet.vatRate ?? 8);
  let totalBefore = 0;
  let totalAfter = 0;
  (sheet.groups || []).forEach((g) => {
    let gBefore = 0;
    let gAfter = 0;
    (g.items || []).forEach((it) => {
      recalcUtilityItem(it, vatRate);
      gBefore += Number(it.amountBeforeVat) || 0;
      gAfter += Number(it.amountAfterVat) || 0;
    });
    g.totalBeforeVat = gBefore;
    g.totalAfterVat = gAfter;
    totalBefore += gBefore;
    totalAfter += gAfter;
  });
  sheet.totalBeforeVat = totalBefore;
  sheet.totalAfterVat = totalAfter;
  return sheet;
}

export function createSampleUtilitySheet(name = 'Bảng chi tiết tiện ích (Mẫu 6 nhóm)') {
  const mk = (stt, itemName, desc, unit, qty, months, calcMode, unitPrice, note, plan, manualBefore = 0) => {
    const obj = {
      id: `UITM-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      stt: String(stt),
      name: itemName,
      desc,
      unit,
      qty,
      months,
      calcMode,
      totalQty: 0,
      unitPrice,
      amountBeforeVat: manualBefore,
      amountAfterVat: 0,
      vatRate: null,
      note: note || '',
      plan: plan || '',
      vendorId: '',
      allocate: true,
    };
    return obj;
  };

  const sheet = {
    id: `UTIL-${Date.now()}`,
    name,
    projectName: '',
    vatRate: 8,
    createdAt: new Date().toISOString().slice(0, 10),
    groups: [
      {
        id: 'UGRP-1',
        code: 'I',
        title: 'NHÂN CÔNG DUY TRÌ VỆ SINH',
        items: [
          mk(1, 'Công nhân duy trì vệ sinh 04 tầng hầm', 'Mỗi hầm duy trì 01 CN', 'Công', 4, 6, 'qty_months_30', 700000, 'Quét dọn, thu gom rác, phân loại rác và vận chuyển ra Xuồng gom', 'Ký hợp đồng qua HR phân bổ cho các nhà thầu, Tổng thầu trực tiếp quản lý công nhân'),
          mk(2, 'Công nhân duy trì vệ sinh tháp A', 'Mỗi tháp duy trì 03CN', 'Công', 3, 6, 'qty_months_30', 700000, 'Quét dọn, thu gom rác, phân loại rác và vận chuyển ra Xuồng gom', 'Ký hợp đồng qua HR phân bổ cho các nhà thầu, Tổng thầu trực tiếp quản lý công nhân'),
          mk(3, 'Công nhân duy trì vệ sinh tháp B', 'Mỗi tháp duy trì 03CN', 'Công', 3, 6, 'qty_months_30', 700000, 'Quét dọn, thu gom rác, phân loại rác và vận chuyển ra Xuồng gom', 'Ký hợp đồng qua HR phân bổ cho các nhà thầu, Tổng thầu trực tiếp quản lý công nhân'),
          mk(4, 'Bảo hộ lao động', 'Trang bị cho CN (giầy, mũ, quần áo...vv)', 'Bộ', 15, 1, 'qty_months', 550000, 'Định kỳ 6 tháng', 'Ký hợp đồng qua KD phân bổ cho các nhà thầu'),
          mk(5, 'Dụng cụ lao động', 'Trang bị cho CN (chổi, hót rác, xẻng, bao tải ...vv)', 'Bộ', 15, 2, 'qty_months', 950000, 'Định kỳ 3 tháng', 'Ký hợp đồng qua KD phân bổ cho các nhà thầu'),
          mk(6, 'Xe cải tiến', 'Mỗi tháp 2 cái + Hầm 2 cái', 'Cái', 6, 1, 'qty_only', 1850000, 'Mua 1 lần', 'Ký hợp đồng qua KD phân bổ cho các nhà thầu'),
        ],
      },
      {
        id: 'UGRP-2',
        code: 'II',
        title: 'NHÀ WC CHUNG TẦNG 1 & TRỤC ĐỨNG',
        items: [
          mk(1, 'Bảo trì và thay thế vật tư hỏng trục cấp, thoát nước thải theo phương đứng', 'Mỗi tháp 1 người', 'Người', 1, 6, 'qty_months_30', 700000, 'Đề xuất tiếp quản toàn bộ hệ thống hiện tại của CTD, sau khi xong sẽ thu hồi và trả cho CTD.', 'Ký hợp đồng qua KD phân bổ cho các nhà thầu, Tổng thầu trực tiếp quản lý công nhân'),
          mk(2, 'Duy trì dọn vệ sinh nhà WC tầng 1 và trục đứng 2 tháp', 'Công nhân thực hiện', 'Người', 2, 6, 'qty_months_30', 700000, '', 'Ký hợp đồng qua KD phân bổ cho các nhà thầu, Tổng thầu trực tiếp quản lý công nhân'),
          mk(3, 'Vật tư thay thế hệ thống cấp thoát nước trục đứng', 'Vòi, van, ống, mang sông..vv', 'Tháng', 1, 6, 'qty_months', 3000000, '', 'Ký hợp đồng qua KD phân bổ cho các nhà thầu'),
          mk(4, 'Thuê nhà WC tầng 1', 'Thuê Cont WC 40f', 'Cái', 1, 6, 'qty_months', 6000000, 'Cont 40f', 'Ký hợp đồng qua KD phân bổ cho các nhà thầu'),
          mk(5, 'Dụng cụ và vật tư phục vụ WC', 'Giấy vs, cọ, chổi...vv', 'Tháng', 1, 6, 'qty_months', 5000000, '', 'Ký hợp đồng qua KD phân bổ cho các nhà thầu'),
        ],
      },
      {
        id: 'UGRP-3',
        code: 'III',
        title: 'VẬN CHUYỂN RÁC THẢI / HÚT BỂ PHỐT',
        items: [
          mk(1, 'Vận chuyển xử lý rác thải xây dựng', 'Ký HĐ với đơn vị', 'm3', 500, 6, 'qty_months', 700000, '', 'Ký hợp đồng qua KD phân bổ cho các nhà thầu'),
          mk(2, 'Hút bể phốt', 'Ký HĐ với đơn vị', 'm3', 50, 6, 'qty_months', 700000, '', 'Ký hợp đồng qua KD phân bổ cho các nhà thầu'),
        ],
      },
      {
        id: 'UGRP-4',
        code: 'IV',
        title: 'ĐIỆN CHIẾU SÁNG TẦNG HẦM / BƠM HÚT NƯỚC HẦM',
        items: [
          mk(1, 'Đèn chiếu sáng hầm', 'Ký HĐ với đơn vị thi công', 'hệ thống', 1, 1, 'qty_only', 91202436, 'EC thu hồi toàn bộ, lắp đặt 1 lần (cả VAT)', 'Ký hợp đồng KD thực hiện'),
          mk(2, 'Bơm nước hầm', 'Ký HĐ với đơn vị thi công', 'hệ thống', 1, 1, 'qty_only', 284643153, 'EC thu hồi toàn bộ, lắp đặt 1 lần (cả VAT)', 'Ký hợp đồng KD thực hiện'),
          mk(3, 'Vận hành và bảo trì', 'Công nhân thực hiện', 'người/tháng', 1, 6, 'qty_months', 21000000, 'Nhân công có kỹ thuật trực (7-20h hằng ngày, 1 công nhân)', 'Ký hợp đồng KD thực hiện'),
        ],
      },
      {
        id: 'UGRP-5',
        code: 'V',
        title: 'VẬN HÀNH THANG PCCC PHỤC VỤ THI CÔNG',
        items: [
          mk(1, 'Chi phí vận hành', 'NV Kỹ thuật vận hành, điều khiển thang 8 giờ/ ngày/ 1 thang/ 1 tháng', 'Người', 2, 6, 'qty_months', 20000000, 'Theo báo giá của NSH', ''),
          mk(2, 'Chi phí bảo trì', 'Bảo trì bảo dưỡng 1 tuần 1 lần', 'Tháng', 2, 6, 'qty_months', 15000000, 'Theo báo giá của NSH', ''),
          mk(3, 'Chi phí điện', '1 tháng chạy 31 ngày, mỗi ngày 8 tiếng, mỗi tiếng 12 chuyến', 'Tháng', 2, 6, 'qty_months', 2978488, 'Kiên tạm tính', ''),
          mk(4, 'Tăng ca', 'Căn cứ theo biên bản thực tế tăng ca, 150.000 VNĐ/ 1 giờ', 'Giờ', 96, 6, 'qty_months', 150000, 'Theo báo giá của NSH — 2 tiếng/ 1 thang cho 6 ngày mỗi tuần', ''),
        ],
      },
      {
        id: 'UGRP-6',
        code: 'VI',
        title: 'DỊCH VỤ BẢO VỆ, HỆ THỐNG AN NINH AN TOÀN CHUNG',
        items: [
          mk(1, 'Chốt an ninh, bảo vệ, biện pháp đảm bảo an ninh.', 'Bảo vệ khu vực cổng ra vào dự án và hàng rào bao quanh (2 người/1 chốt; 2 chốt 1 tháng)', 'Tháng', 1, 6, 'qty_months', 42000000, '', 'Ký với đơn vị cung cấp'),
        ],
      },
    ],
  };

  return recalcUtilitySheet(sheet);
}

export function normalizeUtilitiesData(raw) {
  const defSheet = createSampleUtilitySheet();
  if (!raw || typeof raw !== 'object') {
    return { activeSheetId: defSheet.id, sheets: [defSheet], vendors: [] };
  }
  const sheets = Array.isArray(raw.sheets) && raw.sheets.length
    ? raw.sheets.map((s) => recalcUtilitySheet({
      id: s.id || `UTIL-${Date.now()}`,
      name: s.name || 'Bảng tiện ích',
      projectName: s.projectName || '',
      vatRate: Number(s.vatRate ?? 8),
      createdAt: s.createdAt || new Date().toISOString().slice(0, 10),
      groups: Array.isArray(s.groups) ? s.groups : [],
    }))
    : [defSheet];
  const activeSheetId = sheets.some((s) => s.id === raw.activeSheetId) ? raw.activeSheetId : sheets[0].id;
  return {
    activeSheetId,
    sheets,
    vendors: Array.isArray(raw.vendors) ? raw.vendors : [],
  };
}

export function renderUtilitiesArea(mgr, bodyEl, tabContainer) {
  if (!mgr.fundData.fund_utilities) {
    mgr.fundData.fund_utilities = normalizeUtilitiesData(null);
  }
  const utilData = mgr.fundData.fund_utilities;
  const sheets = utilData.sheets || [];
  let sheet = sheets.find((s) => s.id === utilData.activeSheetId) || sheets[0];
  if (!sheet) {
    sheet = createSampleUtilitySheet();
    utilData.sheets.push(sheet);
    utilData.activeSheetId = sheet.id;
  }
  recalcUtilitySheet(sheet);
  const vendors = utilData.vendors || [];
  const vendorMap = new Map(vendors.map((v) => [v.id, v]));

  let allocCount = 0;
  let allocBeforeVat = 0;
  let allocAfterVat = 0;
  (sheet.groups || []).forEach((g) => {
    (g.items || []).forEach((it) => {
      if (it.allocate) {
        allocCount++;
        allocBeforeVat += Number(it.amountBeforeVat) || 0;
        allocAfterVat += Number(it.amountAfterVat) || 0;
      }
    });
  });

  bodyEl.innerHTML = `
    <div class="finance-card" style="margin-bottom: 14px;">
      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
        <div style="display:flex; align-items:center; flex-wrap:wrap; gap:8px;">
          <strong style="font-size:0.86rem;"><i class="fa-solid fa-layer-group" style="color:var(--primary);"></i> Bảng tiện ích:</strong>
          <select id="util-sheet-select" class="form-control" style="min-width:260px; max-width:360px; padding:6px 10px; font-weight:700;">
            ${sheets.map((s) => `<option value="${esc(s.id)}" ${s.id === sheet.id ? 'selected' : ''}>${esc(s.name)} (VAT ${s.vatRate}%)</option>`).join('')}
          </select>
          <button type="button" id="util-btn-new-sheet" class="button button-primary button-sm" title="Thêm bảng tiện ích mới"><i class="fa-solid fa-plus"></i> Thêm bảng</button>
          <button type="button" id="util-btn-dup-sheet" class="button button-outline button-sm" title="Nhân bản bảng đang mở"><i class="fa-regular fa-copy"></i> Nhân bản</button>
          <button type="button" id="util-btn-edit-sheet" class="button button-outline button-sm" title="Sửa tên & % VAT của bảng"><i class="fa-solid fa-pen"></i></button>
          ${sheets.length > 1 ? `<button type="button" id="util-btn-del-sheet" class="button button-outline button-sm" style="color:var(--danger);" title="Xóa bảng này"><i class="fa-solid fa-trash"></i></button>` : ''}
        </div>

        <div style="display:flex; align-items:center; flex-wrap:wrap; gap:8px;">
          <button type="button" id="util-btn-vendors" class="button button-outline button-sm" style="color:#7c3aed; border-color:#ddd6fe;">
            <i class="fa-solid fa-building-user"></i> Đơn vị thực hiện (${vendors.length})
          </button>
          <input type="file" id="util-inp-import-xlsx" accept=".xlsx,.xls" style="display:none;">
          <button type="button" id="util-btn-import-xlsx" class="button button-outline button-sm" style="color:#0284c7; border-color:#7dd3fc;">
            <i class="fa-solid fa-file-import"></i> Nhập Excel
          </button>
          <button type="button" id="util-btn-export-xlsx" class="button button-outline button-sm" style="color:#059669; border-color:#6ee7b7;">
            <i class="fa-solid fa-file-excel"></i> Xuất Excel
          </button>
          <button type="button" id="util-btn-export-summary" class="button button-outline button-sm" style="color:#1d4ed8; border-color:#93c5fd; background:#eff6ff;" title="Xuất Bảng tổng hợp giá trị phân bổ cho các nhà thầu theo mẫu">
            <i class="fa-solid fa-table"></i> Xuất TH Phân bổ
          </button>
        </div>
      </div>

      <div class="util-alloc-bar">
        <div class="util-alloc-stats">
          <span>Tổng bảng: <strong>${fmtMoney(sheet.totalBeforeVat)} đ</strong> (Chưa VAT) / <strong style="color:var(--primary);">${fmtMoney(sheet.totalAfterVat)} đ</strong> (Có VAT ${sheet.vatRate}%)</span>
          <span class="util-alloc-divider">|</span>
          <span>Đang chọn phân bổ: <strong>${allocCount} mục</strong> &rarr; <strong>${fmtMoney(allocBeforeVat)} đ</strong> (Chưa VAT) / <strong style="color:#059669;">${fmtMoney(allocAfterVat)} đ</strong> (Có VAT)</span>
        </div>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          <button type="button" id="util-btn-add-group" class="button button-outline button-sm"><i class="fa-solid fa-folder-plus"></i> Thêm nhóm</button>
          <button type="button" id="util-btn-allocate" class="button button-primary button-sm" ${allocCount === 0 ? 'disabled' : ''}>
            <i class="fa-solid fa-share-nodes"></i> Phân bổ nhà thầu &amp; Tạo Đợt thu
          </button>
        </div>
      </div>
    </div>

    <div class="finance-card" style="padding:0; overflow-x:auto;">
      <table class="util-table">
        <thead>
          <tr>
            <th style="width:36px; text-align:center;" title="Chọn tất cả để phân bổ">
              <input type="checkbox" id="util-chk-all" ${allocCount > 0 ? 'checked' : ''}>
            </th>
            <th style="width:44px;">STT</th>
            <th style="min-width:190px;">Nội dung công việc</th>
            <th style="min-width:160px;">Diễn giải</th>
            <th style="width:72px;">Đơn vị</th>
            <th style="width:54px;">SL</th>
            <th style="width:58px;">Tháng</th>
            <th style="width:110px;">Cách tính</th>
            <th style="width:74px;">Tổng KL</th>
            <th style="width:100px;">Đơn giá</th>
            <th style="width:115px;">Thành tiền (Chưa VAT)</th>
            <th style="width:115px;">Thành tiền (Gồm VAT)</th>
            <th style="min-width:140px;">Đơn vị thực hiện</th>
            <th style="min-width:160px;">Phương án &amp; Ghi chú</th>
            <th style="width:74px; text-align:center;">Sửa</th>
          </tr>
        </thead>
        <tbody>
          ${(sheet.groups || []).map((grp, gIdx) => {
            const grpAllChecked = (grp.items || []).length > 0 && grp.items.every((it) => it.allocate);
            return `
              <tr class="util-group-row">
                <td style="text-align:center;">
                  <input type="checkbox" class="util-chk-group" data-g-idx="${gIdx}" ${grpAllChecked ? 'checked' : ''} title="Chọn/bỏ cả nhóm ${esc(grp.code)}">
                </td>
                <td style="font-weight:800; text-align:center;">${esc(grp.code)}</td>
                <td colspan="8" style="font-weight:800;">
                  <div style="display:flex; justify-content:space-between; align-items:center; gap:8px;">
                    <span>${esc(grp.title)}</span>
                    <div style="display:flex; gap:5px;">
                      <button type="button" class="button button-outline button-sm util-btn-add-item" data-g-idx="${gIdx}" style="padding:2px 8px; font-size:0.72rem;"><i class="fa-solid fa-plus"></i> Thêm mục</button>
                      <button type="button" class="button button-outline button-sm util-btn-del-group" data-g-idx="${gIdx}" style="padding:2px 7px; font-size:0.72rem; color:var(--danger);"><i class="fa-solid fa-trash"></i></button>
                    </div>
                  </div>
                </td>
                <td style="text-align:right; font-weight:800;">${fmtMoney(grp.totalBeforeVat)}</td>
                <td style="text-align:right; font-weight:800; color:var(--primary);">${fmtMoney(grp.totalAfterVat)}</td>
                <td colspan="3"></td>
              </tr>
              ${(grp.items || []).map((it, iIdx) => {
                const vObj = it.vendorId ? vendorMap.get(it.vendorId) : null;
                return `
                  <tr>
                    <td style="text-align:center;"><input type="checkbox" class="util-chk-item" data-g-idx="${gIdx}" data-i-idx="${iIdx}" ${it.allocate ? 'checked' : ''}></td>
                    <td style="text-align:center;">${esc(it.stt || (iIdx + 1))}</td>
                    <td><strong>${esc(it.name)}</strong></td>
                    <td style="font-size:0.74rem; color:var(--text-muted);">${esc(it.desc)}</td>
                    <td style="text-align:center;">${esc(it.unit)}</td>
                    <td style="text-align:right;">${it.qty || ''}</td>
                    <td style="text-align:right;">${it.months || ''}</td>
                    <td><span class="util-mode-pill">${esc(CALC_MODE_LABELS[it.calcMode] || 'SL × Tháng')}</span></td>
                    <td style="text-align:right; font-weight:600;">${fmtMoney(it.totalQty)}</td>
                    <td style="text-align:right;">${fmtMoney(it.unitPrice)}</td>
                    <td style="text-align:right; font-weight:700;">${fmtMoney(it.amountBeforeVat)}</td>
                    <td style="text-align:right; font-weight:600; color:var(--primary);">${fmtMoney(it.amountAfterVat)}</td>
                    <td>
                      <select class="util-item-vendor-sel" data-g-idx="${gIdx}" data-i-idx="${iIdx}" style="width:100%; padding:3px 5px; font-size:0.74rem; border-radius:6px; border:1px solid var(--border-color); background:var(--bg-card); color:var(--text-main);">
                        <option value="">-- Tự TH / Chưa chọn --</option>
                        ${vendors.map((v) => `<option value="${esc(v.id)}" ${it.vendorId === v.id ? 'selected' : ''}>${esc(v.name)}</option>`).join('')}
                      </select>
                      ${vObj?.contractNo ? `<div style="font-size:0.68rem; color:var(--text-muted); margin-top:2px;">HĐ: ${esc(vObj.contractNo)}</div>` : ''}
                    </td>
                    <td style="font-size:0.73rem;">
                      ${it.plan ? `<div><strong>PA:</strong> ${esc(it.plan)}</div>` : ''}
                      ${it.note ? `<div style="color:var(--text-muted);"><strong>GC:</strong> ${esc(it.note)}</div>` : ''}
                    </td>
                    <td style="text-align:center; white-space:nowrap;">
                      <button type="button" class="button button-outline button-sm util-btn-edit-item" data-g-idx="${gIdx}" data-i-idx="${iIdx}" style="padding:3px 6px;"><i class="fa-solid fa-pen"></i></button>
                      <button type="button" class="button button-outline button-sm util-btn-del-item" data-g-idx="${gIdx}" data-i-idx="${iIdx}" style="padding:3px 6px; color:var(--danger);"><i class="fa-solid fa-trash"></i></button>
                    </td>
                  </tr>
                `;
              }).join('')}
            `;
          }).join('')}
          <tr class="util-grand-row">
            <td colspan="10" style="text-align:center; font-weight:800;">TỔNG CỘNG TOÀN BẢNG</td>
            <td style="text-align:right; font-weight:800;">${fmtMoney(sheet.totalBeforeVat)}</td>
            <td style="text-align:right; font-weight:800; color:var(--primary);">${fmtMoney(sheet.totalAfterVat)}</td>
            <td colspan="3"></td>
          </tr>
        </tbody>
      </table>
    </div>
  `;

  const saveAndRender = () => {
    recalcUtilitySheet(sheet);
    mgr.saveFundLocal();
    mgr.renderFundTab(tabContainer);
  };

  bodyEl.querySelector('#util-sheet-select')?.addEventListener('change', (e) => {
    utilData.activeSheetId = e.target.value;
    mgr.saveFundLocal();
    mgr.renderFundTab(tabContainer);
  });

  bodyEl.querySelector('#util-btn-new-sheet')?.addEventListener('click', () => {
    const name = prompt('Nhập tên bảng tiện ích mới (VD: Bảng tiện ích Giai đoạn 2):', `Bảng tiện ích ${sheets.length + 1}`);
    if (!name || !name.trim()) return;
    const useSample = confirm('Bấm OK để nạp sẵn 6 nhóm mẫu (I → VI) rồi chỉnh sửa, hoặc Cancel để tạo bảng trống.');
    const next = useSample
      ? createSampleUtilitySheet(name.trim())
      : { id: `UTIL-${Date.now()}`, name: name.trim(), vatRate: 8, createdAt: new Date().toISOString().slice(0, 10), groups: [], totalBeforeVat: 0, totalAfterVat: 0 };
    utilData.sheets.push(next);
    utilData.activeSheetId = next.id;
    mgr.saveFundLocal();
    mgr.renderFundTab(tabContainer);
  });

  bodyEl.querySelector('#util-btn-dup-sheet')?.addEventListener('click', () => {
    const copy = JSON.parse(JSON.stringify(sheet));
    copy.id = `UTIL-${Date.now()}`;
    copy.name = `${sheet.name} (Bản sao)`;
    utilData.sheets.push(copy);
    utilData.activeSheetId = copy.id;
    mgr.saveFundLocal();
    mgr.renderFundTab(tabContainer);
  });

  bodyEl.querySelector('#util-btn-edit-sheet')?.addEventListener('click', () => {
    const nextName = prompt('Tên bảng tiện ích:', sheet.name);
    if (nextName === null) return;
    const nextVat = prompt('Thuế suất VAT mặc định của bảng (%):', String(sheet.vatRate ?? 8));
    if (nextName.trim()) sheet.name = nextName.trim();
    if (nextVat !== null && !Number.isNaN(Number(nextVat))) sheet.vatRate = Number(nextVat);
    saveAndRender();
  });

  bodyEl.querySelector('#util-btn-del-sheet')?.addEventListener('click', () => {
    if (!confirm(`Xóa bảng "${sheet.name}"?`)) return;
    utilData.sheets = sheets.filter((s) => s.id !== sheet.id);
    utilData.activeSheetId = utilData.sheets[0]?.id || '';
    mgr.saveFundLocal();
    mgr.renderFundTab(tabContainer);
  });

  bodyEl.querySelector('#util-chk-all')?.addEventListener('change', (e) => {
    const checked = !!e.target.checked;
    (sheet.groups || []).forEach((g) => (g.items || []).forEach((it) => { it.allocate = checked; }));
    saveAndRender();
  });

  bodyEl.querySelectorAll('.util-chk-group').forEach((chk) => {
    chk.addEventListener('change', () => {
      const g = sheet.groups?.[Number(chk.getAttribute('data-g-idx'))];
      if (!g) return;
      (g.items || []).forEach((it) => { it.allocate = !!chk.checked; });
      saveAndRender();
    });
  });

  bodyEl.querySelectorAll('.util-chk-item').forEach((chk) => {
    chk.addEventListener('change', () => {
      const g = sheet.groups?.[Number(chk.getAttribute('data-g-idx'))];
      const it = g?.items?.[Number(chk.getAttribute('data-i-idx'))];
      if (!it) return;
      it.allocate = !!chk.checked;
      saveAndRender();
    });
  });

  bodyEl.querySelectorAll('.util-item-vendor-sel').forEach((sel) => {
    sel.addEventListener('change', () => {
      const g = sheet.groups?.[Number(sel.getAttribute('data-g-idx'))];
      const it = g?.items?.[Number(sel.getAttribute('data-i-idx'))];
      if (!it) return;
      it.vendorId = sel.value;
      saveAndRender();
    });
  });

  bodyEl.querySelector('#util-btn-add-group')?.addEventListener('click', () => {
    const code = prompt('Số nhóm (VD: VII):', String((sheet.groups || []).length + 1));
    if (code === null) return;
    const title = prompt('Tên nhóm tiện ích:');
    if (!title || !title.trim()) return;
    sheet.groups.push({ id: `UGRP-${Date.now()}`, code: code.trim(), title: title.trim(), items: [] });
    saveAndRender();
  });

  bodyEl.querySelectorAll('.util-btn-del-group').forEach((btn) => {
    btn.addEventListener('click', () => {
      const gIdx = Number(btn.getAttribute('data-g-idx'));
      if (!confirm('Xóa nhóm này và toàn bộ công việc bên trong?')) return;
      sheet.groups.splice(gIdx, 1);
      saveAndRender();
    });
  });

  bodyEl.querySelectorAll('.util-btn-add-item').forEach((btn) => {
    btn.addEventListener('click', () => {
      const gIdx = Number(btn.getAttribute('data-g-idx'));
      openUtilityItemModal(mgr, sheet, gIdx, null, saveAndRender);
    });
  });

  bodyEl.querySelectorAll('.util-btn-edit-item').forEach((btn) => {
    btn.addEventListener('click', () => {
      const gIdx = Number(btn.getAttribute('data-g-idx'));
      const iIdx = Number(btn.getAttribute('data-i-idx'));
      openUtilityItemModal(mgr, sheet, gIdx, iIdx, saveAndRender);
    });
  });

  bodyEl.querySelectorAll('.util-btn-del-item').forEach((btn) => {
    btn.addEventListener('click', () => {
      const gIdx = Number(btn.getAttribute('data-g-idx'));
      const iIdx = Number(btn.getAttribute('data-i-idx'));
      if (!confirm('Xóa công việc tiện ích này?')) return;
      sheet.groups[gIdx].items.splice(iIdx, 1);
      saveAndRender();
    });
  });

  bodyEl.querySelector('#util-btn-vendors')?.addEventListener('click', () => {
    openVendorsModal(mgr, saveAndRender);
  });

  bodyEl.querySelector('#util-btn-allocate')?.addEventListener('click', () => {
    openAllocateModal(mgr, sheet, tabContainer);
  });

  bodyEl.querySelector('#util-btn-export-xlsx')?.addEventListener('click', () => {
    exportUtilityExcel(sheet, vendorMap, mgr);
  });

  bodyEl.querySelector('#util-btn-export-summary')?.addEventListener('click', () => {
    openExportAllocationSummaryModal(mgr);
  });

  bodyEl.querySelector('#util-btn-import-xlsx')?.addEventListener('click', () => {
    bodyEl.querySelector('#util-inp-import-xlsx')?.click();
  });

  bodyEl.querySelector('#util-inp-import-xlsx')?.addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const imported = await importUtilityFromExcel(file);
      utilData.sheets.push(imported);
      utilData.activeSheetId = imported.id;
      mgr.saveFundLocal();
      mgr.renderFundTab(tabContainer);
      mgr.showToast(`Đã nhập bảng tiện ích "${imported.name}" (${imported.groups.length} nhóm).`, 'success');
    } catch (err) {
      mgr.showToast(err.message || 'Không đọc được file Excel.', 'error');
    }
  });
}

function openUtilityItemModal(mgr, sheet, gIdx, iIdx, onSaved) {
  document.getElementById('util-item-modal')?.remove();
  const group = sheet.groups[gIdx];
  const isNew = iIdx === null || iIdx === undefined;
  const it = isNew ? {
    id: `UITM-${Date.now()}`,
    stt: String((group.items || []).length + 1),
    name: '',
    desc: '',
    unit: 'Tháng',
    qty: 1,
    months: 6,
    calcMode: 'qty_months',
    totalQty: 6,
    unitPrice: 0,
    amountBeforeVat: 0,
    vatRate: null,
    note: '',
    plan: '',
    vendorId: '',
    allocate: true,
  } : JSON.parse(JSON.stringify(group.items[iIdx]));
  const vendors = mgr.fundData.fund_utilities?.vendors || [];

  const modal = document.createElement('div');
  modal.id = 'util-item-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9995';
  modal.innerHTML = `
    <div class="modal-container" style="max-width:640px; width:94vw; padding:20px;">
      <h3 style="margin:0 0 12px;">${isNew ? 'Thêm công việc tiện ích' : 'Sửa công việc tiện ích'}</h3>
      <div style="display:grid; grid-template-columns: 80px 1fr; gap:10px; margin-bottom:10px;">
        <div class="form-group"><label class="form-label">STT</label><input type="text" id="um-stt" class="form-control" value="${esc(it.stt)}"></div>
        <div class="form-group"><label class="form-label">Nội dung công việc *</label><input type="text" id="um-name" class="form-control" value="${esc(it.name)}"></div>
      </div>
      <div class="form-group" style="margin-bottom:10px;"><label class="form-label">Diễn giải</label><input type="text" id="um-desc" class="form-control" value="${esc(it.desc)}"></div>
      <div style="display:grid; grid-template-columns: repeat(4, minmax(0,1fr)); gap:10px; margin-bottom:10px;">
        <div class="form-group"><label class="form-label">Đơn vị</label><input type="text" id="um-unit" class="form-control" value="${esc(it.unit)}"></div>
        <div class="form-group"><label class="form-label">Số lượng</label><input type="number" step="any" id="um-qty" class="form-control" value="${it.qty}"></div>
        <div class="form-group"><label class="form-label">Số tháng</label><input type="number" step="any" id="um-months" class="form-control" value="${it.months}"></div>
        <div class="form-group"><label class="form-label">VAT riêng (%)</label><input type="number" step="any" id="um-vat" class="form-control" value="${it.vatRate ?? ''}" placeholder="Mặc định ${sheet.vatRate}%"></div>
      </div>
      <div style="display:grid; grid-template-columns: 1.2fr 1fr 1fr 1.2fr; gap:10px; margin-bottom:10px;">
        <div class="form-group">
          <label class="form-label">Cách tính</label>
          <select id="um-mode" class="form-control">
            ${Object.entries(CALC_MODE_LABELS).map(([k, lb]) => `<option value="${k}" ${it.calcMode === k ? 'selected' : ''}>${lb}</option>`).join('')}
          </select>
        </div>
        <div class="form-group"><label class="form-label">Tổng KL</label><input type="number" step="any" id="um-tqty" class="form-control" value="${it.totalQty}"></div>
        <div class="form-group"><label class="form-label">Đơn giá</label><input type="number" step="any" id="um-price" class="form-control" value="${it.unitPrice}"></div>
        <div class="form-group"><label class="form-label">Thành tiền (Chưa VAT)</label><input type="number" step="any" id="um-amt" class="form-control" value="${it.amountBeforeVat}"></div>
      </div>
      <div style="display:grid; grid-template-columns: 1fr 1fr; gap:10px; margin-bottom:10px;">
        <div class="form-group">
          <label class="form-label">Đơn vị thực hiện</label>
          <select id="um-vendor" class="form-control">
            <option value="">-- Tự thực hiện / Chưa chọn --</option>
            ${vendors.map((v) => `<option value="${esc(v.id)}" ${it.vendorId === v.id ? 'selected' : ''}>${esc(v.name)}</option>`).join('')}
          </select>
        </div>
        <div class="form-group"><label class="form-label">Phương án thực hiện</label><input type="text" id="um-plan" class="form-control" value="${esc(it.plan)}"></div>
      </div>
      <div class="form-group"><label class="form-label">Ghi chú</label><input type="text" id="um-note" class="form-control" value="${esc(it.note)}"></div>
      <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:16px;">
        <button type="button" id="um-cancel" class="button button-outline button-sm">Hủy</button>
        <button type="button" id="um-save" class="button button-primary button-sm">Lưu công việc</button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);

  const previewRecalc = () => {
    const mode = modal.querySelector('#um-mode').value;
    if (mode === 'manual') return;
    const temp = recalcUtilityItem({
      qty: Number(modal.querySelector('#um-qty').value || 0),
      months: Number(modal.querySelector('#um-months').value || 0),
      unitPrice: Number(modal.querySelector('#um-price').value || 0),
      calcMode: mode,
    }, sheet.vatRate);
    modal.querySelector('#um-tqty').value = temp.totalQty;
    modal.querySelector('#um-amt').value = temp.amountBeforeVat;
  };
  ['#um-qty', '#um-months', '#um-price', '#um-mode'].forEach((sel) => {
    modal.querySelector(sel)?.addEventListener('input', previewRecalc);
    modal.querySelector(sel)?.addEventListener('change', previewRecalc);
  });

  modal.querySelector('#um-cancel')?.addEventListener('click', () => modal.remove());
  modal.querySelector('#um-save')?.addEventListener('click', () => {
    const name = modal.querySelector('#um-name').value.trim();
    if (!name) { mgr.showToast('Vui lòng nhập nội dung công việc.', 'warning'); return; }
    it.stt = modal.querySelector('#um-stt').value.trim();
    it.name = name;
    it.desc = modal.querySelector('#um-desc').value.trim();
    it.unit = modal.querySelector('#um-unit').value.trim();
    it.qty = Number(modal.querySelector('#um-qty').value || 0);
    it.months = Number(modal.querySelector('#um-months').value || 0);
    const vatRaw = modal.querySelector('#um-vat').value.trim();
    it.vatRate = vatRaw === '' ? null : Number(vatRaw);
    it.calcMode = modal.querySelector('#um-mode').value;
    it.totalQty = Number(modal.querySelector('#um-tqty').value || 0);
    it.unitPrice = Number(modal.querySelector('#um-price').value || 0);
    it.amountBeforeVat = Number(modal.querySelector('#um-amt').value || 0);
    it.vendorId = modal.querySelector('#um-vendor').value;
    it.plan = modal.querySelector('#um-plan').value.trim();
    it.note = modal.querySelector('#um-note').value.trim();
    recalcUtilityItem(it, sheet.vatRate);
    if (isNew) group.items.push(it);
    else group.items[iIdx] = it;
    modal.remove();
    onSaved();
  });
}

function openVendorsModal(mgr, onDone) {
  document.getElementById('util-vendors-modal')?.remove();
  const utilData = mgr.fundData.fund_utilities;
  if (!Array.isArray(utilData.vendors)) utilData.vendors = [];

  const modal = document.createElement('div');
  modal.id = 'util-vendors-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9995';

  const renderInner = () => {
    const list = utilData.vendors;
    modal.innerHTML = `
      <div class="modal-container" style="max-width:860px; width:95vw; max-height:88vh; display:flex; flex-direction:column; padding:18px;">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px;">
          <h3 style="margin:0;">Thông tin Đơn vị thực hiện tiện ích (${list.length})</h3>
          <div style="display:flex; gap:8px;">
            <button type="button" id="uv-add" class="button button-primary button-sm"><i class="fa-solid fa-plus"></i> Thêm đơn vị</button>
            <button type="button" id="uv-close" class="button button-outline button-sm">Đóng</button>
          </div>
        </div>
        <div style="overflow-y:auto; flex:1; display:flex; flex-direction:column; gap:10px;">
          ${list.length === 0 ? `<div style="padding:28px; text-align:center; color:var(--text-muted); border:1px dashed var(--border-color); border-radius:8px;">Chưa có đơn vị thực hiện nào. Bấm <strong>+ Thêm đơn vị</strong> để khai báo nhà cung cấp / đơn vị thuê ngoài.</div>`
            : list.map((v, idx) => `
              <div style="padding:12px; border:1px solid var(--border-color); border-radius:10px; background:var(--bg-card-subtle);">
                <div style="display:grid; grid-template-columns: 1.5fr 1fr 1fr 1fr auto; gap:8px; margin-bottom:8px;">
                  <input type="text" class="form-control uv-inp" data-idx="${idx}" data-f="name" value="${esc(v.name)}" placeholder="Tên đơn vị thực hiện *">
                  <input type="text" class="form-control uv-inp" data-idx="${idx}" data-f="taxCode" value="${esc(v.taxCode || '')}" placeholder="Mã số thuế">
                  <input type="text" class="form-control uv-inp" data-idx="${idx}" data-f="representative" value="${esc(v.representative || '')}" placeholder="Người đại diện">
                  <input type="text" class="form-control uv-inp" data-idx="${idx}" data-f="phone" value="${esc(v.phone || '')}" placeholder="SĐT liên hệ">
                  <button type="button" class="button button-outline button-sm uv-del" data-idx="${idx}" style="color:var(--danger);"><i class="fa-solid fa-trash"></i></button>
                </div>
                <div style="display:grid; grid-template-columns: 1fr 1.5fr 1fr; gap:8px;">
                  <input type="text" class="form-control uv-inp" data-idx="${idx}" data-f="contractNo" value="${esc(v.contractNo || '')}" placeholder="Số HĐ / Báo giá">
                  <input type="text" class="form-control uv-inp" data-idx="${idx}" data-f="scope" value="${esc(v.scope || '')}" placeholder="Hạng mục đảm nhận">
                  <input type="text" class="form-control uv-inp" data-idx="${idx}" data-f="note" value="${esc(v.note || '')}" placeholder="Ghi chú">
                </div>
              </div>
            `).join('')}
        </div>
      </div>
    `;
    modal.querySelector('#uv-close')?.addEventListener('click', () => { modal.remove(); onDone(); });
    modal.querySelector('#uv-add')?.addEventListener('click', () => {
      utilData.vendors.unshift({ id: `VND-${Date.now()}`, name: 'Đơn vị mới', taxCode: '', representative: '', phone: '', contractNo: '', scope: '', note: '' });
      mgr.saveFundLocal();
      renderInner();
    });
    modal.querySelectorAll('.uv-inp').forEach((inp) => {
      inp.addEventListener('change', () => {
        const v = utilData.vendors[Number(inp.getAttribute('data-idx'))];
        if (v) { v[inp.getAttribute('data-f')] = inp.value.trim(); mgr.saveFundLocal(); }
      });
    });
    modal.querySelectorAll('.uv-del').forEach((btn) => {
      btn.addEventListener('click', () => {
        utilData.vendors.splice(Number(btn.getAttribute('data-idx')), 1);
        mgr.saveFundLocal();
        renderInner();
      });
    });
  };
  document.body.appendChild(modal);
  renderInner();
}

function openAllocateModal(mgr, sheet, tabContainer) {
  document.getElementById('util-alloc-modal')?.remove();
  const selectedItems = [];
  (sheet.groups || []).forEach((g) => {
    (g.items || []).forEach((it) => { if (it.allocate) selectedItems.push(it); });
  });
  if (!selectedItems.length) return;

  const sumBefore = selectedItems.reduce((s, it) => s + (Number(it.amountBeforeVat) || 0), 0);
  const sumAfter = selectedItems.reduce((s, it) => s + (Number(it.amountAfterVat) || 0), 0);

  // Gợi ý danh sách nhà thầu từ các đợt thu hiện có trong Quỹ chung
  const unitSet = new Set();
  (mgr.fundData.fund_campaigns || []).forEach((c) => {
    (c.items || []).forEach((it) => { if (it.unitName) unitSet.add(it.unitName.trim()); });
    (c.members || []).forEach((m) => { if (m) unitSet.add(String(m).trim()); });
  });
  if (unitSet.size === 0) ['CTC', 'KD', 'NSH', 'TID', 'Pado', 'Hisung'].forEach((u) => unitSet.add(u));
  const contractors = Array.from(unitSet).map((name) => ({ name, selected: true, pct: 0, amount: 0 }));

  const modal = document.createElement('div');
  modal.id = 'util-alloc-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9995';
  modal.innerHTML = `
    <div class="modal-container" style="max-width:780px; width:95vw; max-height:90vh; display:flex; flex-direction:column; padding:18px;">
      <h3 style="margin:0 0 10px;">Phân bổ chi phí tiện ích &amp; Tạo Đợt thu vào Quỹ</h3>
      <div style="display:grid; grid-template-columns: 1.5fr 1fr 1fr; gap:10px; margin-bottom:10px;">
        <div class="form-group"><label class="form-label">Tên Đợt thu phí / Quỹ *</label><input type="text" id="ua-cmp-name" class="form-control" value="Phân bổ tiện ích (${esc(sheet.name)})"></div>
        <div class="form-group"><label class="form-label">Hạn thu</label><input type="date" id="ua-due" class="form-control" value="${new Date().toISOString().slice(0, 10)}"></div>
        <div class="form-group"><label class="form-label">Tỷ lệ thu đợt này (%)</label><input type="number" id="ua-batch-pct" class="form-control" value="100" min="1" max="100"></div>
      </div>
      <div style="display:grid; grid-template-columns: 1fr 1fr 1fr; gap:10px; margin-bottom:12px;">
        <div class="form-group">
          <label class="form-label">Giá trị phân bổ</label>
          <select id="ua-vat-mode" class="form-control">
            <option value="after">Bao gồm VAT (${fmtMoney(sumAfter)} đ)</option>
            <option value="before">Chưa VAT (${fmtMoney(sumBefore)} đ)</option>
          </select>
        </div>
        <div class="form-group">
          <label class="form-label">Phương thức chia</label>
          <select id="ua-split-mode" class="form-control">
            <option value="equal">Chia đều các nhà thầu chọn</option>
            <option value="pct">Chia theo tỷ lệ %</option>
            <option value="manual">Nhập tay số tiền từng nhà thầu</option>
          </select>
        </div>
        <div class="form-group">
          <label class="form-label">Thêm nhà thầu mới</label>
          <div style="display:flex; gap:5px;">
            <input type="text" id="ua-new-ctr" class="form-control" placeholder="Tên nhà thầu...">
            <button type="button" id="ua-btn-add-ctr" class="button button-outline button-sm">+</button>
          </div>
        </div>
      </div>

      <div style="padding:8px 12px; background:var(--bg-card-subtle); border-radius:8px; margin-bottom:10px; font-size:0.84rem;">
        Tổng số tiền phân bổ đợt này (<strong id="ua-selected-cnt">${selectedItems.length}</strong> mục): <strong id="ua-total-pool" style="color:var(--primary);">${fmtMoney(sumAfter)} đ</strong>
      </div>

      <div style="overflow-y:auto; flex:1; border:1px solid var(--border-color); border-radius:8px;">
        <table class="util-table" style="margin:0;">
          <thead><tr><th style="width:40px; text-align:center;">Chọn</th><th>Nhà thầu chịu phí</th><th style="width:110px;">Tỷ lệ (%)</th><th style="width:160px;">Số tiền phải thu (VNĐ)</th></tr></thead>
          <tbody id="ua-ctr-tbody"></tbody>
        </table>
      </div>

      <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:14px;">
        <button type="button" id="ua-cancel" class="button button-outline button-sm">Hủy</button>
        <button type="button" id="ua-confirm" class="button button-primary button-sm"><i class="fa-solid fa-check"></i> Tạo Đợt thu vào Quỹ chung</button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);

  const getTotalPool = () => {
    const base = modal.querySelector('#ua-vat-mode').value === 'before' ? sumBefore : sumAfter;
    const pct = Number(modal.querySelector('#ua-batch-pct').value || 100);
    return Math.round(base * (pct / 100));
  };

  const recalcShares = () => {
    const pool = getTotalPool();
    modal.querySelector('#ua-total-pool').textContent = `${fmtMoney(pool)} đ`;
    const splitMode = modal.querySelector('#ua-split-mode').value;
    const chosen = contractors.filter((c) => c.selected);
    if (splitMode === 'equal') {
      const n = chosen.length || 1;
      const each = Math.round(pool / n);
      contractors.forEach((c) => {
        c.pct = c.selected ? Number((100 / n).toFixed(2)) : 0;
        c.amount = c.selected ? each : 0;
      });
    } else if (splitMode === 'pct') {
      contractors.forEach((c) => {
        c.amount = c.selected ? Math.round(pool * ((Number(c.pct) || 0) / 100)) : 0;
      });
    }
    const tbody = modal.querySelector('#ua-ctr-tbody');
    tbody.innerHTML = contractors.map((c, idx) => `
      <tr>
        <td style="text-align:center;"><input type="checkbox" class="ua-chk" data-idx="${idx}" ${c.selected ? 'checked' : ''}></td>
        <td><strong>${esc(c.name)}</strong></td>
        <td><input type="number" step="any" class="form-control ua-pct" data-idx="${idx}" value="${c.pct}" ${splitMode !== 'pct' || !c.selected ? 'disabled' : ''}></td>
        <td><input type="number" step="any" class="form-control ua-amt" data-idx="${idx}" value="${c.amount}" ${splitMode !== 'manual' || !c.selected ? 'disabled' : ''}></td>
      </tr>
    `).join('');

    tbody.querySelectorAll('.ua-chk').forEach((chk) => {
      chk.addEventListener('change', () => { contractors[Number(chk.getAttribute('data-idx'))].selected = !!chk.checked; recalcShares(); });
    });
    tbody.querySelectorAll('.ua-pct').forEach((inp) => {
      inp.addEventListener('change', () => { contractors[Number(inp.getAttribute('data-idx'))].pct = Number(inp.value || 0); recalcShares(); });
    });
    tbody.querySelectorAll('.ua-amt').forEach((inp) => {
      inp.addEventListener('change', () => { contractors[Number(inp.getAttribute('data-idx'))].amount = Number(inp.value || 0); });
    });
  };

  recalcShares();
  ['#ua-vat-mode', '#ua-batch-pct', '#ua-split-mode'].forEach((s) => {
    modal.querySelector(s)?.addEventListener('change', recalcShares);
  });
  modal.querySelector('#ua-btn-add-ctr')?.addEventListener('click', () => {
    const inp = modal.querySelector('#ua-new-ctr');
    const name = String(inp?.value || '').trim();
    if (!name) return;
    contractors.push({ name, selected: true, pct: 0, amount: 0 });
    inp.value = '';
    recalcShares();
  });
  modal.querySelector('#ua-cancel')?.addEventListener('click', () => modal.remove());
  modal.querySelector('#ua-confirm')?.addEventListener('click', () => {
    const cmpName = modal.querySelector('#ua-cmp-name').value.trim();
    const chosen = contractors.filter((c) => c.selected && Number(c.amount) > 0);
    if (!cmpName || chosen.length === 0) {
      mgr.showToast('Vui lòng nhập tên đợt thu và chọn ít nhất 1 nhà thầu có số tiền > 0.', 'warning');
      return;
    }
    const newCmp = {
      id: `CMP-${Date.now()}`,
      name: cmpName,
      projectName: sheet.projectName || mgr.fundData.fund_settings?.projectName || '',
      dueDate: modal.querySelector('#ua-due').value || new Date().toISOString().slice(0, 10),
      sourceUtilitySheetId: sheet.id,
      members: chosen.map((c) => c.name),
      items: chosen.map((c) => ({
        unitName: c.name,
        monthlyFee: Number(c.amount),
        months: 1,
        expectedAmount: Number(c.amount),
        fromDate: '',
        toDate: modal.querySelector('#ua-due').value || '',
        signer: '',
        voucherStatus: 'Đủ số liệu - Chưa ký',
        note: `Phân bổ ${selectedItems.length} hạng mục tiện ích`,
      })),
    };
    if (!Array.isArray(mgr.fundData.fund_campaigns)) mgr.fundData.fund_campaigns = [];
    mgr.fundData.fund_campaigns.unshift(newCmp);
    mgr.selectedCampaignId = newCmp.id;
    mgr.activeFundArea = 'campaigns';
    mgr.saveFundLocal();
    modal.remove();
    mgr.renderFundTab(tabContainer);
    mgr.showToast(`Đã tạo đợt thu "${cmpName}" cho ${chosen.length} nhà thầu trong Quỹ chung!`, 'success');
  });
}

function exportUtilityExcel(sheet, vendorMap, mgr) {
  if (!window.XLSX) {
    mgr.showToast('Thư viện SheetJS chưa sẵn sàng.', 'warning');
    return;
  }
  const rows = [
    ['BẢNG CHI TIẾT TIỆN ÍCH'],
    ['STT', 'Nội dung công việc', 'Diễn giải', 'Đơn vị', 'Số lượng', 'Số tháng', 'Tổng khối lượng', 'Đơn giá', 'Thành tiền (Chưa VAT)', 'Thành tiền (Gồm VAT)', 'Đơn vị thực hiện', 'Ghi chú', 'Phương án thực hiện'],
  ];
  (sheet.groups || []).forEach((g) => {
    rows.push([g.code, g.title, '', '', '', '', '', '', g.totalBeforeVat, g.totalAfterVat, '', '', '']);
    (g.items || []).forEach((it) => {
      const vName = it.vendorId ? (vendorMap.get(it.vendorId)?.name || '') : '';
      rows.push([it.stt, it.name, it.desc, it.unit, it.qty, it.months, it.totalQty, it.unitPrice, it.amountBeforeVat, it.amountAfterVat, vName, it.note, it.plan]);
    });
  });
  rows.push(['', 'TỔNG CỘNG', '', '', '', '', '', '', sheet.totalBeforeVat, sheet.totalAfterVat, '', '', '']);
  const ws = window.XLSX.utils.aoa_to_sheet(rows);
  const wb = window.XLSX.utils.book_new();
  window.XLSX.utils.book_append_sheet(wb, ws, 'ChiTietTienIch');
  window.XLSX.writeFile(wb, `${sheet.name.replace(/[^a-zA-Z0-9_\-\s]/g, '_')}.xlsx`);
}

export function openExportAllocationSummaryModal(mgr, options = {}) {
  document.getElementById('util-export-summary-modal')?.remove();
  const campaigns = Array.isArray(mgr.fundData?.fund_campaigns) ? mgr.fundData.fund_campaigns : [];
  const sheets = Array.isArray(mgr.fundData?.fund_utilities?.sheets) ? mgr.fundData.fund_utilities.sheets : [];

  // Gom danh sách tất cả nhà thầu từ các đợt thu hiện có (ưu tiên thứ tự xuất hiện)
  const unitSet = new Set();
  campaigns.forEach((c) => {
    (c.items || []).forEach((it) => { if (it.unitName) unitSet.add(String(it.unitName).trim()); });
    (c.members || []).forEach((m) => { if (m) unitSet.add(String(m).trim()); });
  });
  const allUnits = Array.from(unitSet);

  // Xây dựng danh sách dòng ứng viên từ các đợt thu phân bổ (và bảng tiện ích chưa tạo đợt thu nếu muốn chọn thêm)
  const usedSheetIds = new Set(campaigns.map((c) => c.sourceUtilitySheetId).filter(Boolean));
  const candidateRows = [
    ...campaigns.map((c, idx) => {
      const amountsByUnit = {};
      (c.items || []).forEach((it) => {
        const u = String(it.unitName || '').trim();
        if (!u) return;
        const val = Number(it.expectedAmount || ((Number(it.monthlyFee) || 0) * (Number(it.months) || 1))) || 0;
        amountsByUnit[u] = (amountsByUnit[u] || 0) + val;
      });
      const totalAmt = Object.values(amountsByUnit).reduce((s, v) => s + v, 0);
      return {
        key: `cmp:${c.id || idx}`,
        label: c.name || `Đợt thu ${idx + 1}`,
        isFromUtility: Boolean(c.sourceUtilitySheetId),
        checked: options.selectAllCampaigns ? true : (Boolean(c.sourceUtilitySheetId) || campaigns.every((x) => !x.sourceUtilitySheetId)),
        totalAmt,
        amountsByUnit,
        campaign: c,
        utilitySheet: c.sourceUtilitySheetId ? (sheets.find((s) => s.id === c.sourceUtilitySheetId) || null) : null,
      };
    }),
    ...sheets.filter((s) => !usedSheetIds.has(s.id)).map((s) => ({
      key: `sheet:${s.id}`,
      label: s.name || 'Bảng tiện ích',
      isFromUtility: true,
      checked: false,
      totalAmt: 0,
      amountsByUnit: {},
      campaign: null,
      utilitySheet: s,
    })),
  ];

  const modal = document.createElement('div');
  modal.id = 'util-export-summary-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9996';
  modal.innerHTML = `
    <div class="modal-container" style="max-width:700px; width:95vw; max-height:90vh; display:flex; flex-direction:column; padding:18px;">
      <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
        <h3 style="margin:0; font-size:1rem;"><i class="fa-solid fa-table" style="color:var(--primary); margin-right:6px;"></i>Xuất Bảng tổng hợp giá trị phân bổ</h3>
        <button type="button" class="btn-close-sum-exp" style="background:none; border:none; font-size:1.35rem; cursor:pointer; color:var(--text-muted);">&times;</button>
      </div>
      <p style="margin:0 0 12px; font-size:0.8rem; color:var(--text-muted);">
        Chọn các nội dung phân bổ và danh sách nhà thầu đưa vào file Excel <strong>BẢNG TỔNG HỢP</strong> (tự động tính công thức Tổng cộng cho từng cột nhà thầu).
      </p>
      <div style="display:flex; flex-direction:column; gap:12px; overflow-y:auto; flex:1; padding-right:4px;">
        <div>
          <label style="display:block; font-size:0.78rem; font-weight:700; margin-bottom:4px;">Tiêu đề bảng Excel</label>
          <input type="text" id="ues-title" class="form-control" value="BẢNG TỔNG HỢP" style="font-weight:700;">
        </div>
        <div>
          <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:6px;">
            <label style="font-size:0.78rem; font-weight:700;">Các dòng nội dung phân bổ (${candidateRows.length})</label>
            <button type="button" id="ues-add-blank-row" class="button button-outline button-sm" style="padding:2px 8px; font-size:0.74rem;"><i class="fa-solid fa-plus"></i> Thêm dòng nội dung trống</button>
          </div>
          <div id="ues-rows-list" style="border:1px solid var(--border-color); border-radius:8px; max-height:220px; overflow-y:auto;">
            ${candidateRows.length === 0 ? `
              <div style="padding:18px; text-align:center; color:var(--text-muted); font-size:0.8rem;">Chưa có đợt phân bổ nào. Bấm "+ Thêm dòng nội dung trống" nếu muốn xuất mẫu trống.</div>
            ` : candidateRows.map((r, i) => `
              <div class="ues-row-item" data-idx="${i}" style="display:flex; align-items:center; gap:8px; padding:6px 10px; border-bottom:1px solid var(--border-color);">
                <input type="checkbox" class="ues-row-chk" data-idx="${i}" ${r.checked ? 'checked' : ''} style="cursor:pointer;">
                <input type="text" class="ues-row-name form-control" data-idx="${i}" value="${esc(r.label)}" style="flex:1; padding:4px 8px; font-size:0.82rem;">
                <span style="font-size:0.75rem; color:var(--text-muted); min-width:95px; text-align:right;">${r.totalAmt > 0 ? `${fmtMoney(r.totalAmt)} đ` : 'Chưa phân bổ'}</span>
              </div>
            `).join('')}
          </div>
        </div>
        <div>
          <label style="display:block; font-size:0.78rem; font-weight:700; margin-bottom:4px;">Danh sách cột nhà thầu (cách nhau bằng dấu phẩy)</label>
          <input type="text" id="ues-units-input" class="form-control" value="${esc(allUnits.join(', '))}" placeholder="VD: KD, PADO, TRP, CTC, AUS, TID, 3T, PL, XH, HIS, NSH, THP, SHVN">
          <small style="color:var(--text-muted); font-size:0.73rem;">Có thể thêm, bớt hoặc sắp xếp lại thứ tự các cột nhà thầu trước khi xuất.</small>
        </div>
      </div>
      <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:14px; padding-top:12px; border-top:1px solid var(--border-color);">
        <button type="button" class="button button-outline button-sm btn-close-sum-exp">Hủy</button>
        <button type="button" id="ues-confirm-export" class="button button-primary button-sm" style="background:#059669; border-color:#059669;">
          <i class="fa-solid fa-file-excel"></i> Xuất Excel (.xlsx)
        </button>
      </div>
    </div>
  `;
  document.body.appendChild(modal);
  modal.querySelectorAll('.btn-close-sum-exp').forEach((b) => b.addEventListener('click', () => modal.remove()));
  modal.addEventListener('click', (e) => { if (e.target === modal) modal.remove(); });

  modal.querySelector('#ues-add-blank-row')?.addEventListener('click', () => {
    const newIdx = candidateRows.length;
    candidateRows.push({
      key: `blank:${Date.now()}`,
      label: '',
      isFromUtility: false,
      checked: true,
      totalAmt: 0,
      amountsByUnit: {},
    });
    const listEl = modal.querySelector('#ues-rows-list');
    if (listEl) {
      if (newIdx === 0) listEl.innerHTML = '';
      const rowDiv = document.createElement('div');
      rowDiv.className = 'ues-row-item';
      rowDiv.setAttribute('data-idx', String(newIdx));
      rowDiv.style.cssText = 'display:flex; align-items:center; gap:8px; padding:6px 10px; border-bottom:1px solid var(--border-color);';
      rowDiv.innerHTML = `
        <input type="checkbox" class="ues-row-chk" data-idx="${newIdx}" checked style="cursor:pointer;">
        <input type="text" class="ues-row-name form-control" data-idx="${newIdx}" value="" placeholder="Nhập tên nội dung chi phí..." style="flex:1; padding:4px 8px; font-size:0.82rem;">
        <span style="font-size:0.75rem; color:var(--text-muted); min-width:95px; text-align:right;">Chưa phân bổ</span>
      `;
      listEl.appendChild(rowDiv);
      rowDiv.querySelector('.ues-row-name')?.focus();
    }
  });

  modal.querySelector('#ues-confirm-export')?.addEventListener('click', async () => {
    const title = modal.querySelector('#ues-title')?.value?.trim() || 'BẢNG TỔNG HỢP';
    const unitsRaw = modal.querySelector('#ues-units-input')?.value || '';
    const unitNames = unitsRaw.split(/[,;|\n]+/).map((s) => s.trim()).filter(Boolean);
    if (unitNames.length === 0) {
      mgr.showToast('Vui lòng nhập ít nhất 1 cột nhà thầu.', 'warning');
      return;
    }
    const selectedRows = [];
    modal.querySelectorAll('.ues-row-chk').forEach((chk) => {
      if (!chk.checked) return;
      const idx = Number(chk.getAttribute('data-idx'));
      const nameInp = modal.querySelector(`.ues-row-name[data-idx="${idx}"]`);
      const rowObj = candidateRows[idx];
      if (!rowObj) return;
      selectedRows.push({
        label: nameInp?.value?.trim() || rowObj.label || '',
        amountsByUnit: rowObj.amountsByUnit || {},
        campaign: rowObj.campaign || null,
        utilitySheet: rowObj.utilitySheet || null,
      });
    });
    if (selectedRows.length === 0) {
      mgr.showToast('Vui lòng chọn ít nhất 1 dòng nội dung để xuất.', 'warning');
      return;
    }
    await exportAllocationSummaryExcel(title, selectedRows, unitNames, mgr);
    modal.remove();
  });
}

async function exportAllocationSummaryExcel(title, selectedRows, unitNames, mgr) {
  if (!window.ExcelJS) {
    mgr.showToast('Thư viện ExcelJS chưa sẵn sàng.', 'warning');
    return;
  }
  const wb = new window.ExcelJS.Workbook();
  const ws = wb.addWorksheet('Bảng tổng hợp');
  const usedSheetNames = new Set(['bảng tổng hợp']);
  const makeSafeSheetName = (rawName, fallbackPrefix = 'Sheet') => {
    let base = String(rawName || fallbackPrefix)
      .replace(/[\\/?*\[\]:]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim() || fallbackPrefix;
    if (base.length > 31) base = base.slice(0, 31).trim();
    let candidate = base;
    let seq = 2;
    while (usedSheetNames.has(candidate.toLowerCase())) {
      const suffix = `_${seq++}`;
      candidate = `${base.slice(0, Math.max(1, 31 - suffix.length)).trim()}${suffix}`;
    }
    usedSheetNames.add(candidate.toLowerCase());
    return candidate;
  };
  const escapeSheetFormulaName = (name) => `'${String(name).replace(/'/g, "''")}'`;

  const totalCols = 2 + unitNames.length;
  const colLetter = (colIdx) => {
    let s = '';
    let n = colIdx;
    while (n > 0) {
      const m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  };
  const lastColLtr = colLetter(totalCols);
  const thinBorder = {
    top: { style: 'thin', color: { argb: 'FF000000' } },
    left: { style: 'thin', color: { argb: 'FF000000' } },
    bottom: { style: 'thin', color: { argb: 'FF000000' } },
    right: { style: 'thin', color: { argb: 'FF000000' } },
  };
  const baseFont = { name: 'Times New Roman', size: 10 };

  // Tạo trước các sheet chi tiết cho từng dòng nội dung để lấy địa chỉ ô link về Bảng tổng hợp
  selectedRows.forEach((rowObj, idx) => {
    const label = rowObj.label || `Nội dung ${idx + 1}`;
    const detailName = makeSafeSheetName(label, `Muc_${idx + 1}`);
    const dWs = wb.addWorksheet(detailName);
    rowObj.detailSheetName = detailName;
    rowObj.unitCellRefMap = {};

    dWs.mergeCells('A1:F1');
    dWs.getRow(1).height = 24;
    const dTitle = dWs.getCell('A1');
    dTitle.value = label.toUpperCase();
    dTitle.font = { name: 'Times New Roman', size: 13, bold: true };
    dTitle.alignment = { horizontal: 'center', vertical: 'middle' };

    dWs.mergeCells('A2:F2');
    dWs.getRow(2).height = 18;
    const dSub = dWs.getCell('A2');
    dSub.value = rowObj.campaign?.dueDate ? `Hạn thu: ${rowObj.campaign.dueDate}` : 'Bảng chi tiết phân bổ theo nhà thầu';
    dSub.font = { ...baseFont, italic: true };
    dSub.alignment = { horizontal: 'center', vertical: 'middle' };

    const headers = ['STT', 'Đơn vị / Nhà thầu', 'Mức phân bổ', 'Hệ số / Tháng', 'Giá trị phân bổ', 'Ghi chú'];
    dWs.getRow(3).height = 22;
    headers.forEach((h, cIdx) => {
      const cell = dWs.getCell(3, cIdx + 1);
      cell.value = h;
      cell.font = { ...baseFont, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cell.border = thinBorder;
    });

    const cmpItemsByUnit = new Map();
    (rowObj.campaign?.items || []).forEach((it) => {
      const u = String(it.unitName || '').trim();
      if (u && !cmpItemsByUnit.has(u)) cmpItemsByUnit.set(u, it);
    });
    const detailUnits = Array.from(new Set([...unitNames, ...Array.from(cmpItemsByUnit.keys())]));
    const dStartRow = 4;
    detailUnits.forEach((u, uIdx) => {
      const rIdx = dStartRow + uIdx;
      dWs.getRow(rIdx).height = 20;
      const it = cmpItemsByUnit.get(u);
      const val = Number(rowObj.amountsByUnit?.[u] || 0);
      const months = it ? (Number(it.months) || 1) : 1;
      const monthly = it ? (Number(it.monthlyFee) || val) : val;

      const c1 = dWs.getCell(rIdx, 1);
      c1.value = uIdx + 1;
      c1.font = baseFont;
      c1.alignment = { horizontal: 'center', vertical: 'middle' };
      c1.border = thinBorder;

      const c2 = dWs.getCell(rIdx, 2);
      c2.value = u;
      c2.font = baseFont;
      c2.alignment = { horizontal: 'left', vertical: 'middle' };
      c2.border = thinBorder;

      const c3 = dWs.getCell(rIdx, 3);
      c3.value = val !== 0 ? monthly : null;
      c3.font = baseFont;
      c3.alignment = { horizontal: 'right', vertical: 'middle' };
      c3.numFmt = '#,##0';
      c3.border = thinBorder;

      const c4 = dWs.getCell(rIdx, 4);
      c4.value = val !== 0 ? months : null;
      c4.font = baseFont;
      c4.alignment = { horizontal: 'center', vertical: 'middle' };
      c4.border = thinBorder;

      const c5 = dWs.getCell(rIdx, 5);
      c5.value = val !== 0 ? val : null;
      c5.font = baseFont;
      c5.alignment = { horizontal: 'right', vertical: 'middle' };
      c5.numFmt = '#,##0';
      c5.border = thinBorder;

      const c6 = dWs.getCell(rIdx, 6);
      c6.value = it?.note || '';
      c6.font = baseFont;
      c6.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      c6.border = thinBorder;

      rowObj.unitCellRefMap[u] = `${escapeSheetFormulaName(detailName)}!E${rIdx}`;
    });

    const dEndRow = dStartRow + detailUnits.length - 1;
    const dTotRow = dEndRow + 1;
    dWs.getRow(dTotRow).height = 22;
    dWs.getCell(dTotRow, 1).border = thinBorder;
    const dTotLbl = dWs.getCell(dTotRow, 2);
    dTotLbl.value = 'Tổng cộng';
    dTotLbl.font = { ...baseFont, bold: true };
    dTotLbl.alignment = { horizontal: 'center', vertical: 'middle' };
    dTotLbl.border = thinBorder;
    [3, 4, 6].forEach((cIdx) => { dWs.getCell(dTotRow, cIdx).border = thinBorder; });
    const dTotVal = dWs.getCell(dTotRow, 5);
    dTotVal.value = { formula: `SUM(E${dStartRow}:E${dEndRow})` };
    dTotVal.font = { ...baseFont, bold: true };
    dTotVal.alignment = { horizontal: 'right', vertical: 'middle' };
    dTotVal.numFmt = '#,##0;(#,##0);"-"';
    dTotVal.border = thinBorder;

    dWs.getColumn(1).width = 6;
    dWs.getColumn(2).width = 22;
    dWs.getColumn(3).width = 16;
    dWs.getColumn(4).width = 14;
    dWs.getColumn(5).width = 18;
    dWs.getColumn(6).width = 28;

    // Nếu đợt thu liên kết bảng tiện ích nguồn, xuất thêm sheet chi tiết hạng mục tiện ích
    if (rowObj.utilitySheet && Array.isArray(rowObj.utilitySheet.groups)) {
      const uName = makeSafeSheetName(`Chi tiết ${label}`, `CT_${idx + 1}`);
      const uWs = wb.addWorksheet(uName);
      uWs.mergeCells('A1:H1');
      uWs.getRow(1).height = 24;
      const uTitle = uWs.getCell('A1');
      uTitle.value = `CHI TIẾT ${(rowObj.utilitySheet.name || label).toUpperCase()}`;
      uTitle.font = { name: 'Times New Roman', size: 13, bold: true };
      uTitle.alignment = { horizontal: 'center', vertical: 'middle' };

      const uHeaders = ['STT', 'Nội dung công việc', 'Đơn vị', 'Tổng KL', 'Đơn giá', 'Thành tiền (Chưa VAT)', 'Thành tiền (Gồm VAT)', 'Ghi chú'];
      uWs.getRow(2).height = 22;
      uHeaders.forEach((h, cIdx) => {
        const cell = uWs.getCell(2, cIdx + 1);
        cell.value = h;
        cell.font = { ...baseFont, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.border = thinBorder;
      });
      let ur = 3;
      const itemRows = [];
      rowObj.utilitySheet.groups.forEach((g) => {
        uWs.getRow(ur).height = 20;
        uWs.getCell(ur, 1).value = g.code || '';
        uWs.getCell(ur, 2).value = g.title || '';
        for (let c = 1; c <= 8; c++) {
          const cell = uWs.getCell(ur, c);
          cell.font = { ...baseFont, bold: true };
          cell.border = thinBorder;
          if (c === 1) cell.alignment = { horizontal: 'center', vertical: 'middle' };
        }
        ur += 1;
        (g.items || []).forEach((it) => {
          uWs.getRow(ur).height = 20;
          uWs.getCell(ur, 1).value = it.stt ?? '';
          uWs.getCell(ur, 2).value = it.name || '';
          uWs.getCell(ur, 3).value = it.unit || '';
          uWs.getCell(ur, 4).value = Number(it.totalQty) || 0;
          uWs.getCell(ur, 5).value = Number(it.unitPrice) || 0;
          uWs.getCell(ur, 6).value = Number(it.amountBeforeVat) || 0;
          uWs.getCell(ur, 7).value = Number(it.amountAfterVat) || 0;
          uWs.getCell(ur, 8).value = it.note || '';
          for (let c = 1; c <= 8; c++) {
            const cell = uWs.getCell(ur, c);
            cell.font = baseFont;
            cell.border = thinBorder;
            if (c === 1 || c === 3) cell.alignment = { horizontal: 'center', vertical: 'middle' };
            else if (c >= 4 && c <= 7) {
              cell.alignment = { horizontal: 'right', vertical: 'middle' };
              cell.numFmt = '#,##0';
            } else cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
          }
          itemRows.push(ur);
          ur += 1;
        });
      });
      uWs.getRow(ur).height = 22;
      uWs.getCell(ur, 2).value = 'Tổng cộng';
      for (let c = 1; c <= 8; c++) {
        const cell = uWs.getCell(ur, c);
        cell.font = { ...baseFont, bold: true };
        cell.border = thinBorder;
      }
      if (itemRows.length > 0) {
        uWs.getCell(ur, 6).value = { formula: `SUM(F3:F${ur - 1})` };
        uWs.getCell(ur, 6).numFmt = '#,##0';
        uWs.getCell(ur, 6).alignment = { horizontal: 'right', vertical: 'middle' };
        uWs.getCell(ur, 7).value = { formula: `SUM(G3:G${ur - 1})` };
        uWs.getCell(ur, 7).numFmt = '#,##0';
        uWs.getCell(ur, 7).alignment = { horizontal: 'right', vertical: 'middle' };
      }
      uWs.getColumn(1).width = 7;
      uWs.getColumn(2).width = 36;
      uWs.getColumn(3).width = 10;
      uWs.getColumn(4).width = 12;
      uWs.getColumn(5).width = 14;
      uWs.getColumn(6).width = 18;
      uWs.getColumn(7).width = 18;
      uWs.getColumn(8).width = 24;
    }
  });

  // Row 1: Tiêu đề Bảng tổng hợp
  ws.mergeCells(`A1:${lastColLtr}1`);
  const r1 = ws.getRow(1);
  r1.height = 24;
  const c1 = ws.getCell('A1');
  c1.value = title;
  c1.font = { name: 'Times New Roman', size: 13, bold: true };
  c1.alignment = { horizontal: 'center', vertical: 'middle' };

  // Row 2-3: Header 2 tầng
  ws.mergeCells('A2:A3');
  ws.mergeCells('B2:B3');
  ws.mergeCells(`C2:${lastColLtr}2`);
  ws.getRow(2).height = 22;
  ws.getRow(3).height = 22;

  ws.getCell('A2').value = 'STT';
  ws.getCell('B2').value = 'Nội dung';
  ws.getCell('C2').value = 'Giá trị phân bổ';
  unitNames.forEach((u, idx) => {
    ws.getCell(3, 3 + idx).value = u;
  });

  for (let r = 2; r <= 3; r++) {
    for (let c = 1; c <= totalCols; c++) {
      const cell = ws.getCell(r, c);
      cell.font = { ...baseFont, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cell.border = thinBorder;
    }
  }

  // Các dòng nội dung phân bổ (từ row 4) — link công thức sang sheet chi tiết
  const startDataRow = 4;
  selectedRows.forEach((rowObj, idx) => {
    const rIdx = startDataRow + idx;
    const row = ws.getRow(rIdx);
    row.height = 22;

    const cStt = ws.getCell(rIdx, 1);
    cStt.value = idx + 1;
    cStt.font = baseFont;
    cStt.alignment = { horizontal: 'center', vertical: 'middle' };
    cStt.border = thinBorder;

    const cName = ws.getCell(rIdx, 2);
    cName.value = rowObj.detailSheetName
      ? { text: rowObj.label || '', hyperlink: `#'${rowObj.detailSheetName}'!A1` }
      : (rowObj.label || '');
    cName.font = baseFont;
    cName.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    cName.border = thinBorder;

    unitNames.forEach((u, uIdx) => {
      const cell = ws.getCell(rIdx, 3 + uIdx);
      const val = Number(rowObj.amountsByUnit?.[u] || 0);
      const refExpr = rowObj.unitCellRefMap?.[u];
      if (refExpr) {
        cell.value = { formula: refExpr, result: val !== 0 ? val : 0 };
        cell.numFmt = '#,##0;(#,##0);""';
      } else {
        cell.value = val !== 0 ? val : null;
        cell.numFmt = '#,##0';
      }
      cell.font = baseFont;
      cell.alignment = { horizontal: 'right', vertical: 'middle' };
      cell.border = thinBorder;
    });
  });

  // Dòng Tổng cộng
  const endDataRow = startDataRow + selectedRows.length - 1;
  const totalRowIdx = endDataRow + 1;
  ws.getRow(totalRowIdx).height = 24;

  const cTotEmpty = ws.getCell(totalRowIdx, 1);
  cTotEmpty.font = { ...baseFont, bold: true };
  cTotEmpty.border = thinBorder;

  const cTotLabel = ws.getCell(totalRowIdx, 2);
  cTotLabel.value = 'Tổng cộng';
  cTotLabel.font = { ...baseFont, bold: true };
  cTotLabel.alignment = { horizontal: 'center', vertical: 'middle' };
  cTotLabel.border = thinBorder;

  unitNames.forEach((_, uIdx) => {
    const colIdx = 3 + uIdx;
    const ltr = colLetter(colIdx);
    const cell = ws.getCell(totalRowIdx, colIdx);
    cell.value = { formula: `SUM(${ltr}${startDataRow}:${ltr}${endDataRow})` };
    cell.font = { ...baseFont, bold: true };
    cell.alignment = { horizontal: 'right', vertical: 'middle' };
    cell.numFmt = '#,##0;(#,##0);"-"';
    cell.border = thinBorder;
  });

  // Độ rộng cột
  ws.getColumn(1).width = 6;
  const maxLabelLen = selectedRows.reduce((m, r) => Math.max(m, String(r.label || '').length), 18);
  ws.getColumn(2).width = Math.min(46, Math.max(26, maxLabelLen + 4));
  unitNames.forEach((_, uIdx) => {
    ws.getColumn(3 + uIdx).width = 14;
  });

  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `Bang_Tong_Hop_Phan_Bo_${new Date().toISOString().slice(0, 10)}.xlsx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
  mgr.showToast('Đã xuất file Excel Bảng tổng hợp phân bổ!', 'success');
}

async function importUtilityFromExcel(file) {
  if (!window.XLSX) throw new Error('Chưa nạp thư viện XLSX.');
  const buf = await file.arrayBuffer();
  const wb = window.XLSX.read(buf, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const raw = window.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  const groups = [];
  let curGroup = null;
  for (const r of raw) {
    const c0 = String(r[0] || '').trim();
    const c1 = String(r[1] || '').trim();
    if (!c0 && !c1) continue;
    if (/^(I|II|III|IV|V|VI|VII|VIII|IX|X)$/i.test(c0) || (c1 && !c0 && c1 === c1.toUpperCase() && c1.length > 6)) {
      curGroup = { id: `UGRP-${Date.now()}-${groups.length}`, code: c0 || String(groups.length + 1), title: c1 || c0, items: [] };
      groups.push(curGroup);
      continue;
    }
    if (/^\d+$/.test(c0) && c1) {
      if (!curGroup) {
        curGroup = { id: `UGRP-${Date.now()}`, code: 'I', title: 'CHI TIẾT TIỆN ÍCH', items: [] };
        groups.push(curGroup);
      }
      const qty = Number(r[4]) || 0;
      const months = Number(r[5]) || 1;
      const tQty = Number(r[6]) || 0;
      const price = Number(r[7]) || 0;
      const amtBefore = Number(r[8]) || 0;
      let calcMode = 'manual';
      if (qty && months && tQty === qty * months * 30) calcMode = 'qty_months_30';
      else if (qty && months && tQty === qty * months) calcMode = 'qty_months';
      else if (qty && tQty === qty) calcMode = 'qty_only';

      curGroup.items.push({
        id: `UITM-${Date.now()}-${curGroup.items.length}`,
        stt: c0,
        name: c1,
        desc: String(r[2] || ''),
        unit: String(r[3] || ''),
        qty,
        months,
        calcMode,
        totalQty: tQty,
        unitPrice: price,
        amountBeforeVat: amtBefore,
        vatRate: null,
        note: String(r[10] || ''),
        plan: String(r[11] || ''),
        vendorId: '',
        allocate: true,
      });
    }
  }
  const sheet = {
    id: `UTIL-${Date.now()}`,
    name: file.name.replace(/\.(xlsx|xls)$/i, ''),
    vatRate: 8,
    createdAt: new Date().toISOString().slice(0, 10),
    groups,
  };
  return recalcUtilitySheet(sheet);
}
