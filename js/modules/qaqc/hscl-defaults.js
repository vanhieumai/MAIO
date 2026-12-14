/**
 * MAIO — Dữ liệu mặc định & cấu trúc danh mục Sổ HSCL (Quản lý Chất lượng)
 */

export const HSCL_SIDEBAR_GROUPS = [
  {
    id: 'core',
    title: '',
    items: [
      { id: 'overview', label: 'Tổng quan', icon: 'fa-house' },
      { id: 'my-tasks', label: 'Việc của tôi', icon: 'fa-square-check' },
    ],
  },
  {
    id: 'quality',
    title: 'HỒ SƠ CHẤT LƯỢNG',
    items: [
      { id: 'submissions', label: 'Hồ sơ trình ký', icon: 'fa-file-signature', badgeKey: 'submissions' },
      { id: 'materials', label: 'Vật liệu', icon: 'fa-cubes', badgeKey: 'materials' },
      { id: 'acceptance', label: 'Nghiệm thu', icon: 'fa-circle-check', badgeKey: 'acceptance' },
      { id: 'minutes-index', label: 'Danh mục biên bản', icon: 'fa-bars-staggered' },
      { id: 'tests', label: 'Thí nghiệm', icon: 'fa-flask', badgeKey: 'tests' },
      { id: 'ncr', label: 'NCR / RFI', icon: 'fa-triangle-exclamation', badgeKey: 'ncr' },
    ],
  },
  {
    id: 'construction',
    title: 'QUẢN LÝ THI CÔNG',
    items: [
      { id: 'schedule', label: 'Tiến độ', icon: 'fa-calendar-days' },
      { id: 'drawings', label: 'Bản vẽ', icon: 'fa-pen-ruler' },
      { id: 'drawings-index', label: 'Danh mục bản vẽ', icon: 'fa-table-list' },
      { id: 'site-team', label: 'Ban chỉ huy', icon: 'fa-users' },
      { id: 'contracts', label: 'Hợp đồng & Thanh toán', icon: 'fa-dollar-sign' },
      { id: 'daily-log', label: 'Nhật ký', icon: 'fa-book', badgeKey: 'dailyLog' },
    ],
  },
  {
    id: 'library',
    title: 'THƯ VIỆN',
    items: [
      { id: 'standards', label: 'Căn cứ & tiêu chuẩn', icon: 'fa-book-open', badgeKey: 'standards' },
      { id: 'templates', label: 'Biểu mẫu', icon: 'fa-file-lines', badgeKey: 'templates' },
    ],
  },
  {
    id: 'system',
    title: 'HỆ THỐNG',
    items: [
      { id: 'audit-log', label: 'Lịch sử thay đổi', icon: 'fa-clock-rotate-left' },
      { id: 'settings', label: 'Cài đặt', icon: 'fa-sliders', badgeKey: 'settingsAlert', badgeDanger: true },
    ],
  },
];

export const PERMISSION_MODULES = [
  'Hồ sơ trình ký',
  'Vật liệu',
  'Nghiệm thu',
  'Checklist kiểm tra',
  'Thí nghiệm',
  'Nhật ký thi công',
  'NCR / RFI',
  'Đề xuất vật tư',
  'Căn cứ phát sinh',
  'Danh mục bản vẽ',
  'Báo cáo BCH',
  'Ghép việc ↔ BOQ',
  'Cây vị trí & phân bổ',
];

export const DEFAULT_ROLE_MATRIX = [
  {
    id: 'board',
    name: 'Ban giám đốc',
    desc: 'Chỉ xem (không lập mục nào). Quyền: Duyệt.',
    view: true,
    modules: [],
    approve: true,
    sign: false,
    remove: false,
    aiConfirm: false,
  },
  {
    id: 'site_cmd',
    name: 'Ban chỉ huy công trường',
    desc: 'Lập 13 mục hiện trường. Quyền: Ký.',
    view: true,
    modules: [...PERMISSION_MODULES],
    approve: false,
    sign: true,
    remove: false,
    aiConfirm: false,
  },
  {
    id: 'supply',
    name: 'Phòng vật tư',
    desc: 'Lập hồ sơ vật tư & đề xuất.',
    view: true,
    modules: ['Hồ sơ trình ký', 'Vật liệu', 'Đề xuất vật tư'],
    approve: true,
    sign: false,
    remove: false,
    aiConfirm: false,
  },
  {
    id: 'design',
    name: 'Phòng thiết kế',
    desc: 'Lập căn cứ, tiêu chuẩn, bản vẽ.',
    view: true,
    modules: ['Nghiệm thu', 'Căn cứ phát sinh', 'Danh mục bản vẽ'],
    approve: false,
    sign: false,
    remove: false,
    aiConfirm: false,
  },
  {
    id: 'qaqc_qs',
    name: 'Thanh toán & QA/QC/QS',
    desc: 'Lập mọi mục dữ liệu. Đủ quyền Duyệt, Ký, Xóa, Xác nhận AI.',
    view: true,
    modules: [...PERMISSION_MODULES],
    approve: true,
    sign: true,
    remove: true,
    aiConfirm: true,
  },
  {
    id: 'owner_tvgs',
    name: 'Chủ đầu tư / giám sát',
    desc: 'Chỉ xem. Quyền: Duyệt, Ký.',
    view: true,
    modules: [],
    approve: true,
    sign: true,
    remove: false,
    aiConfirm: false,
  },
  {
    id: 'subcontractor',
    name: 'Nhà thầu phụ',
    desc: 'Lập 6 mục thi công liên quan.',
    view: true,
    modules: ['Thí nghiệm', 'Nhật ký thi công', 'NCR / RFI', 'Báo cáo BCH', 'Ghép việc ↔ BOQ', 'Cây vị trí & phân bổ'],
    approve: false,
    sign: false,
    remove: false,
    aiConfirm: false,
  },
];

export const DEFAULT_SHARED_WORKS = [
  { id: 'WRK-01', name: 'Tháo Dỡ', enabled: true, items: ['Kiểm tra mặt bằng an toàn trước tháo dỡ', 'Kiểm tra ngắt điện, nước khu vực thi công', 'Kiểm tra thu gom, vận chuyển phế thải'] },
  { id: 'WRK-02', name: 'Vệ Sinh', enabled: true, items: ['Vệ sinh sạch bề mặt sàn, tường trước khi bàn giao', 'Kiểm tra không còn vết keo, sơn bẩn'] },
  { id: 'WRK-03', name: 'Công Tác Chung', enabled: true, items: ['Kiểm tra tim trục, cao độ chuẩn', 'Kiểm tra điều kiện mặt bằng và bảo hộ an toàn'] },
  { id: 'WRK-04', name: 'Xây', enabled: true, items: ['Kiểm tra kích thước hình học, tim trục tường xây', 'Kiểm tra độ thẳng đứng, phẳng mặt bằng thước 2m', 'Kiểm tra mạch vữa no, so le mạch tối thiểu 1/4 viên', 'Kiểm tra thép râu neo cột, giằng tường', 'Kiểm tra lanh tô cửa đi, cửa sổ'] },
  { id: 'WRK-05', name: 'Trát', enabled: true, items: ['Kiểm tra vệ sinh, tưới ẩm bề mặt và đóng lưới mắt cáo vị trí tiếp giáp', 'Kiểm tra mốc ghém, độ dày lớp trát', 'Kiểm tra độ phẳng bề mặt bằng thước 2m', 'Kiểm tra độ vuông góc cạnh tường, góc mở', 'Kiểm tra không bị rộp, nứt chân chim', 'Kiểm tra bảo dưỡng ẩm bề mặt sau trát'] },
  { id: 'WRK-06', name: 'Chống Thấm', enabled: true, items: ['Kiểm tra vệ sinh bề mặt, bo góc chân tường', 'Kiểm tra định mức và số lớp vật liệu chống thấm', 'Kiểm tra thử nước ngâm 24h-48h không thấm dột'] },
  { id: 'WRK-07', name: 'Ốp Lát', enabled: true, items: ['Kiểm tra vật tư gạch đúng mã, cùng lô màu', 'Kiểm tra cao độ, độ dốc thoát nước sàn', 'Kiểm tra độ phẳng, khe ron đều và không bị bộp'] },
  { id: 'WRK-08', name: 'Trần Thạch Cao', enabled: true, items: ['Kiểm tra cao độ trần, hệ khung xương và ty treo', 'Kiểm tra khoảng cách vít bắn tấm và xử lý mối nối'] },
  { id: 'WRK-09', name: 'Sơn Bả', enabled: true, items: ['Kiểm tra độ ẩm tường < 16% trước khi bả', 'Kiểm tra độ phẳng lớp bả matit sau xả nhám', 'Kiểm tra màu sắc, độ phủ đều các lớp sơn lót và sơn phủ'] },
  { id: 'WRK-10', name: 'Nội Thất Gỗ', enabled: true, items: ['Kiểm tra chủng loại gỗ, bề mặt Laminate/Veneer đúng mẫu duyệt', 'Kiểm tra kích thước lắp đặt, khe hở cánh tủ, phụ kiện ray bản lề', 'Kiểm tra độ chắc chắn liên kết tường/sàn và vệ sinh hoàn thiện'] },
  { id: 'WRK-11', name: 'Cơ Điện MEP', enabled: true, items: ['Kiểm tra chủng loại dây, ống bảo ôn đúng vật liệu duyệt', 'Kiểm tra thử áp lực đường ống / đo cách điện Megger', 'Kiểm tra lắp đặt thiết bị, mặt công tắc ổ cắm thẳng hàng'] },
  { id: 'WRK-12', name: 'Vách Kính & Cửa', enabled: true, items: ['Kiểm tra kích thước khung bao, kính cường lực đúng tem kiểm định', 'Kiểm tra keo silicone kín khít, phụ kiện khóa tay nắm vận hành êm'] },
];

export function buildDefaultSummaryReportHtml(ctx) {
  const today = new Date();
  const dateLine = `Ngày lập: ngày ${String(today.getDate()).padStart(2, '0')} tháng ${String(today.getMonth() + 1).padStart(2, '0')} năm ${today.getFullYear()}`;
  const acceptanceRows = (ctx.acceptanceItems || []).slice(0, 15).map((item, i) => `
    <tr>
      <td style="text-align:center;">${i + 1}</td>
      <td>${item.code || ''}</td>
      <td>${item.name || ''}</td>
      <td>${item.area || ''}</td>
      <td style="text-align:center;">${item.requestDate || ''}</td>
      <td style="text-align:center;">${item.acceptDate || ''}</td>
      <td style="text-align:center;">${item.status || 'Dự thảo'}</td>
    </tr>
  `).join('') || `
    <tr>
      <td colspan="7" style="text-align:center; color:#64748b; font-style:italic;">Chưa có biên bản nghiệm thu trong kỳ báo cáo</td>
    </tr>
  `;

  return `
    <div style="text-align:center; margin-bottom:10px;">
      <div style="font-size:15px; font-weight:bold; text-transform:uppercase;">BÁO CÁO TỔNG HỢP HỒ SƠ QUẢN LÝ CHẤT LƯỢNG</div>
      <div style="font-style:italic; font-size:12px;">${dateLine}</div>
    </div>
    <p style="margin:4px 0;"><strong>Dự án:</strong> <span data-field="projectName">${ctx.projectName || '(Chưa cấu hình)'}</span></p>
    <p style="margin:4px 0;"><strong>Địa điểm:</strong> <span data-field="location">${ctx.location || '(Chưa cập nhật)'}</span></p>
    <p style="margin:4px 0;"><strong>Chủ đầu tư:</strong> <span data-field="investor">${ctx.investor || '(Chưa cập nhật)'}</span> &nbsp;|&nbsp; <strong>Tổng thầu / Nhà thầu:</strong> <span data-field="generalContractor">${ctx.generalContractor || '(Chưa cập nhật)'}</span></p>

    <p style="margin:10px 0 4px; font-weight:bold;">I. Tổng hợp tình hình</p>
    <table>
      <tbody>
        <tr><td>Hồ sơ trình ký hoàn tất</td><td style="width:110px; text-align:center; font-weight:bold;">${ctx.subDone} / ${ctx.subTotal}</td></tr>
        <tr><td>Biên bản nghiệm thu đã ký</td><td style="text-align:center; font-weight:bold;">${ctx.accDone} / ${ctx.accTotal}</td></tr>
        <tr><td>Vật liệu được duyệt</td><td style="text-align:center; font-weight:bold;">${ctx.matDone} / ${ctx.matTotal}</td></tr>
        <tr><td>Mẫu thí nghiệm chờ kết quả</td><td style="text-align:center; font-weight:bold;">${ctx.testPending}</td></tr>
        <tr><td>NCR / RFI đang mở</td><td style="text-align:center; font-weight:bold;">${ctx.ncrOpen}</td></tr>
      </tbody>
    </table>

    <p style="margin:10px 0 4px; font-weight:bold;">II. Biên bản nghiệm thu</p>
    <table>
      <thead>
        <tr>
          <th style="width:32px;">TT</th>
          <th style="width:90px;">Số biên bản</th>
          <th>Nội dung nghiệm thu</th>
          <th style="width:110px;">Khu vực</th>
          <th style="width:76px;">Ngày YC</th>
          <th style="width:76px;">Ngày NT</th>
          <th style="width:70px;">Trạng thái</th>
        </tr>
      </thead>
      <tbody>${acceptanceRows}</tbody>
    </table>
  `;
}
